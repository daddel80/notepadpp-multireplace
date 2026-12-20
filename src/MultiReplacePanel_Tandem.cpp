// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2023 Thomas Knoefel
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
// GNU General Public License for more details.
//
// You should have received a copy of the GNU General Public License
// along with this program. If not, see <https://www.gnu.org/licenses/>.
//
// GPL section 7 terms for all MultiReplace files under this copyright:
// modified versions, including ports and rewrites by hand or with AI, must
// keep this notice, credit "MultiReplace by Thomas Knoefel" in their
// Appropriate Legal Notices and not be passed off as the original. Please
// name MultiReplace for ideas too.

// Tandem mode (experimental).
// Docks MR to a N++ edge (Bottom/Right/Left) and follows it, Winamp-style
// magnet. _tandemEnabled = user intent, _tandemDocked = runtime state.
// Persisted under [Tandem] (LastDockEdge, Enabled). Geometry/snap math
// lives in the TandemDock library; this file is orchestration only.
// Split out of MultiReplacePanel.cpp; these remain MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include "TandemDock.h"
#include <windows.h>
#include <algorithm>
#include <string>

HHOOK MultiReplace::_hTandemSnapKeyHook = nullptr;

namespace {
    // Bridge: MultiReplace::TandemDockEdge <-> TandemDock::DockEdge.
    TandemDock::DockEdge toLibEdge(MultiReplace::TandemDockEdge e)
    {
        switch (e) {
        case MultiReplace::TandemDockEdge::Bottom: return TandemDock::DockEdge::Bottom;
        case MultiReplace::TandemDockEdge::Right:  return TandemDock::DockEdge::Right;
        case MultiReplace::TandemDockEdge::Left:   return TandemDock::DockEdge::Left;
        }
        return TandemDock::DockEdge::Bottom;
    }
    MultiReplace::TandemDockEdge fromLibEdge(TandemDock::DockEdge e)
    {
        switch (e) {
        case TandemDock::DockEdge::Bottom: return MultiReplace::TandemDockEdge::Bottom;
        case TandemDock::DockEdge::Right:  return MultiReplace::TandemDockEdge::Right;
        case TandemDock::DockEdge::Left:   return MultiReplace::TandemDockEdge::Left;
        }
        return MultiReplace::TandemDockEdge::Bottom;
    }

    const wchar_t TANDEM_INI_SECTION[] = L"Tandem";
    const wchar_t TANDEM_INI_KEY[] = L"LastDockEdge";
    const wchar_t TANDEM_INI_KEY_ENABLED[] = L"Enabled";

    const wchar_t* edgeToINIString(MultiReplace::TandemDockEdge e)
    {
        switch (e) {
        case MultiReplace::TandemDockEdge::Right:  return L"Right";
        case MultiReplace::TandemDockEdge::Left:   return L"Left";
        case MultiReplace::TandemDockEdge::Bottom: return L"Bottom";
        }
        return L"Bottom";
    }
    MultiReplace::TandemDockEdge edgeFromINIString(const std::wstring& s)
    {
        if (s == L"Right") return MultiReplace::TandemDockEdge::Right;
        if (s == L"Left")  return MultiReplace::TandemDockEdge::Left;
        return MultiReplace::TandemDockEdge::Bottom;
    }

}

// -------------------------------------------------------------------
//  Public menu entry point
// -------------------------------------------------------------------

void MultiReplace::toggleTandemMode()
{
    // Decide based on the persisted value rather than the live
    // member. _tandemEnabled is stale when the panel was never
    // opened in this session: it remains at its default (false)
    // even if the user persisted tandem as on. Going by the
    // persisted value makes "toggle from plugin menu" do the right
    // thing both with and without an open panel.
    const bool isCurrentlyOn = isTandemPersistedEnabled();

    if (isCurrentlyOn) {
        // Leaving the feature: release in place. The host reclaims
        // the strip tandem took; MR simply stays where it is.
        if (_tandemDocked) {
            tandemReleaseHostStrip(_tandemDockEdge);
        }
        if (_tandemTimerID) {
            KillTimer(_hSelf, _tandemTimerID);
            _tandemTimerID = 0;
        }
        _tandemEnabled = false;
        _tandemDocked = false;
        _tandemSuspendedByHide = false;
        _tandemUserDragging = false;
        CFG.writeBool(TANDEM_INI_SECTION, TANDEM_INI_KEY_ENABLED, false);
        // Persist immediately. Without this, signalShutdown's
        // panel-closed branch would forceReload the INI before saving
        // and clobber the toggle. Mirrors toggleReopenOnStartup.
        const auto settingsPath = configFilePath();
        CFG.save(settingsPath);
        showStatusMessage(LM.get(L"status_tandem_disabled"), MessageStatus::Info);
        return;
    }

    // Entering the feature. Persist the preference up front so it
    // survives an N++ shutdown even if the panel never opens this
    // session.
    _tandemEnabled = true;
    CFG.writeBool(TANDEM_INI_SECTION, TANDEM_INI_KEY_ENABLED, true);
    const auto settingsPath = configFilePath();
    CFG.save(settingsPath);

    // Live actions only when the panel and host actually exist.
    // Without a panel there is nothing to dock; the next panel
    // open will pick up the persisted preference via
    // tandemRestoreFromINIIfEnabled().
    if (!IsWindow(_hSelf) || !IsWindow(g_nppData._nppHandle)) {
        showStatusMessage(LM.get(L"status_tandem_enabled"), MessageStatus::Info);
        return;
    }

    // Load persisted dock edge. If none exists yet (first-ever
    // tandem toggle), pick the host edge nearest to MR's current
    // position so the user gets an intuitive "dock where you
    // already are" behaviour instead of a jarring jump to Bottom.
    if (!tandemLoadEdgeFromINI()) {
        using namespace TandemDock;
        const RECT mrVis = getVisualBounds(_hSelf);
        const RECT hostVis = getVisualBounds(g_nppData._nppHandle);
        _tandemDockEdge = fromLibEdge(pickNearestEdge(mrVis, hostVis));
    }

    _tandemTimerID = SetTimer(_hSelf, 0xFADE, 50, nullptr);

    // Dock only if MR already sits at a host edge. A panel parked
    // somewhere else stays where it is; the free tick docks it as
    // soon as it comes within magnet range.
    tandemDockIfNearHost();

    showStatusMessage(LM.get(L"status_tandem_enabled"), MessageStatus::Info);
}

bool MultiReplace::tandemRestoreFromINIIfEnabled()
{
    // Silent startup restore. Kept separate from toggleTandemMode()
    // so no toast appears and the INI is not re-written.
    // Returns true when state actually changed.

    if (_tandemEnabled) return false;

    const bool wantEnabled =
        CFG.readBool(TANDEM_INI_SECTION, TANDEM_INI_KEY_ENABLED, false);
    if (!wantEnabled) return false;

    if (!IsWindow(g_nppData._nppHandle)) return false;

    // Fallback if Enabled=true but LastDockEdge is missing (hand-edited INI).
    if (!tandemLoadEdgeFromINI()) {
        using namespace TandemDock;
        const RECT mrVis = getVisualBounds(_hSelf);
        const RECT hostVis = getVisualBounds(g_nppData._nppHandle);
        _tandemDockEdge = fromLibEdge(pickNearestEdge(mrVis, hostVis));
    }

    _tandemEnabled = true;
    _tandemTimerID = SetTimer(_hSelf, 0xFADE, 50, nullptr);
    tandemDockIfNearHost();  // free position survives a restart
    return true;
}

bool MultiReplace::isTandemPersistedEnabled()
{
    // Static query used by commandMenuInit() to render the menu
    // checkmark BEFORE the panel is created. Reading the live
    // _tandemEnabled flag would return false because the restore
    // from WM_POST_INIT has not run yet. The cache has been loaded
    // by setInfo() so CFG.readBool reflects the persisted value.
    return CFG.readBool(TANDEM_INI_SECTION, TANDEM_INI_KEY_ENABLED, false);
}

// -------------------------------------------------------------------
//  State-transition helpers (internal)
// -------------------------------------------------------------------

bool MultiReplace::tandemDockIfNearHost()
{
    using namespace TandemDock;
    if (!IsWindow(g_nppData._nppHandle)) return false;

    RECT mrRect{};
    if (!GetWindowRect(_hSelf, &mrRect)) return false;

    // Same magnet test the drag uses: dock only if MR already sits
    // within snap range of a host edge. Otherwise stay free - the
    // free tick engages once MR or N++ comes close enough.
    RECT probe = mrRect;
    const SnapResult snap = snapMovingRectToHost(
        &probe,
        getVisualBounds(g_nppData._nppHandle),
        getShadowOffsets(_hSelf));
    if (!snap.applied) return false;

    _tandemDockEdge = fromLibEdge(snap.edge);
    tandemDockToCurrentEdge();
    return true;
}

void MultiReplace::tandemDockToCurrentEdge()
{
    if (!IsWindow(g_nppData._nppHandle)) return;

    RECT mrRect{};
    if (!GetWindowRect(_hSelf, &mrRect)) return;
    _tandemDesiredMRHeight = mrRect.bottom - mrRect.top;
    _tandemDesiredMRWidth = mrRect.right - mrRect.left;
    _tandemDocked = true;
    _tandemPendingShrinkNpp = false;
    _tandemUserResize = false;
    _tandemSeamFollow = false;
    _tandemHostShrinkPx = 0; // fresh dock owes the host nothing yet
    _tandemLastNppRect = {};

    RECT r{};
    if (GetWindowRect(g_nppData._nppHandle, &r)) {
        applyTandemLayout(r);
        _tandemLastNppRect = r;
    }
}

void MultiReplace::tandemReleaseHostStrip(TandemDockEdge edge)
{
    // Give back exactly the strip tandem took from the host along the
    // given edge, clamped to the work area. Debt is settled either way.
    const int give = _tandemHostShrinkPx;
    _tandemHostShrinkPx = 0;
    if (give <= 0) return;
    if (!IsWindow(g_nppData._nppHandle)) return;
    if (IsZoomed(g_nppData._nppHandle) || IsIconic(g_nppData._nppHandle)) return;

    RECT h{};
    if (!GetWindowRect(g_nppData._nppHandle, &h)) return;
    const RECT hVis = TandemDock::getVisualBounds(g_nppData._nppHandle);
    const RECT wa = TandemDock::getWorkAreaUnionForRect(h);

    int d = give;
    switch (edge) {
    case TandemDockEdge::Bottom:
        d = (std::min)(d, static_cast<int>(wa.bottom - hVis.bottom));
        if (d > 0) h.bottom += d;
        break;
    case TandemDockEdge::Right:
        d = (std::min)(d, static_cast<int>(wa.right - hVis.right));
        if (d > 0) h.right += d;
        break;
    case TandemDockEdge::Left:
        d = (std::min)(d, static_cast<int>(hVis.left - wa.left));
        if (d > 0) h.left -= d;
        break;
    }
    if (d <= 0) return;
    SetWindowPos(g_nppData._nppHandle, nullptr,
        h.left, h.top, h.right - h.left, h.bottom - h.top,
        SWP_NOZORDER | SWP_NOACTIVATE);
}

LRESULT MultiReplace::tandemFilterHitTest(LRESULT hit) const
{
    // Map away resize handles of the axis slaved to the host;
    // corner handles keep their free-axis half.
    if (_tandemDockEdge == TandemDockEdge::Bottom) {
        switch (hit) {
        case HTLEFT: case HTRIGHT:              return HTBORDER;
        case HTTOPLEFT: case HTTOPRIGHT:        return HTTOP;
        case HTBOTTOMLEFT: case HTBOTTOMRIGHT:  return HTBOTTOM;
        }
    }
    else {
        switch (hit) {
        case HTTOP: case HTBOTTOM:              return HTBORDER;
        case HTTOPLEFT: case HTBOTTOMLEFT:      return HTLEFT;
        case HTTOPRIGHT: case HTBOTTOMRIGHT:    return HTRIGHT;
        }
    }
    return hit;
}

// -------------------------------------------------------------------
//  Persistence
// -------------------------------------------------------------------
// Dock edge persists via the INI cache (CFG); writes reach disk on the
// next CFG.save() at shutdown, so no extra save here.

void MultiReplace::tandemPersistEdgeToINI() const
{
    CFG.writeString(TANDEM_INI_SECTION, TANDEM_INI_KEY,
        edgeToINIString(_tandemDockEdge));
}

bool MultiReplace::tandemLoadEdgeFromINI()
{
    // Empty default: if we read back empty, no value was persisted
    // yet. Caller then picks a sensible initial edge (the one
    // nearest to MR's current position) rather than blindly
    // defaulting to Bottom.
    const std::wstring value =
        CFG.readString(TANDEM_INI_SECTION, TANDEM_INI_KEY, L"");
    if (value.empty()) {
        return false;
    }
    _tandemDockEdge = edgeFromINIString(value);
    return true;
}

// -------------------------------------------------------------------
//  Timer-driven follow
// -------------------------------------------------------------------

// Win+Left/Right with the docked panel focused addresses the pair.
// The key is swallowed before the shell sees it (no snap animation on
// the panel, no shell snap state), and the pair is snapped by MR.
LRESULT CALLBACK MultiReplace::tandemSnapKeyHookProc(int code, WPARAM wParam, LPARAM lParam)
{
    if (code == HC_ACTION && (wParam == WM_KEYDOWN || wParam == WM_SYSKEYDOWN)) {
        const KBDLLHOOKSTRUCT* k = reinterpret_cast<const KBDLLHOOKSTRUCT*>(lParam);
        if ((k->vkCode == VK_LEFT || k->vkCode == VK_RIGHT) &&
            ((GetAsyncKeyState(VK_LWIN) | GetAsyncKeyState(VK_RWIN)) & 0x8000) &&
            !(GetAsyncKeyState(VK_SHIFT) & 0x8000) &&
            _instance && _instance->_tandemEnabled && _instance->_tandemDocked &&
            GetForegroundWindow() == _instance->_hSelf) {
            // A swallowed arrow must not leave a lone Win press behind,
            // or releasing Win would open the Start menu.
            INPUT dummy{};
            dummy.type = INPUT_KEYBOARD;
            dummy.ki.wVk = 0xFF;
            SendInput(1, &dummy, sizeof(INPUT));
            dummy.ki.dwFlags = KEYEVENTF_KEYUP;
            SendInput(1, &dummy, sizeof(INPUT));
            PostMessage(_instance->_hSelf, WM_TANDEM_SNAP,
                (k->vkCode == VK_LEFT) ? 0 : 1, 0);
            return 1;
        }
    }
    return CallNextHookEx(nullptr, code, wParam, lParam);
}

void MultiReplace::onTandemTick()
{
    // MR hidden: stop touching N++ until the panel is shown again.
    if (!IsWindowVisible(_hSelf)) return;

    // While the user drags MR's own frame, WM_MOVING / WM_EXITSIZEMOVE
    // own placement - the timer must not fight them. External movers
    // (Win+Arrow, FancyZones) don't enter a size-move loop, so this
    // stays false for them and the re-assert below still fires.
    if (_tandemUserDragging) return;

    if (!IsWindow(g_nppData._nppHandle)) {
        // Host went away. Drop to "enabled but not docked" so the
        // user can restore the feature once N++ returns (or simply
        // toggle it off via the menu).
        _tandemDocked = false;
        return;
    }

    // Minimized MR reports bogus coords; resume on restore.
    if (IsIconic(_hSelf)) return;

    // Docked means docked: if an external mover (Win+Arrow,
    // FancyZones) displaced or zoomed MR, re-assert the dock.
    if (IsZoomed(_hSelf)) ShowWindow(_hSelf, SW_RESTORE);
    RECT mrNow{};
    GetWindowRect(_hSelf, &mrNow);
    const bool mrMoved = !EqualRect(&mrNow, &_tandemLastMRRect);

    RECT r{};
    if (!GetWindowRect(g_nppData._nppHandle, &r)) return;

    const bool rectChanged = !EqualRect(&r, &_tandemLastNppRect);

    // Host seam-edge drag acts as a splitter: when only the shared
    // edge moved while the button is down, hand the delta to MR so
    // its far edge stays put - same feel as dragging MR's own seam.
    // The latch keeps splitter mode for the final delta when the
    // button is released between ticks.
    if (rectChanged) {
        const RECT& o = _tandemLastNppRect;
        bool seamOnly = false;
        int  delta = 0;
        switch (_tandemDockEdge) {
        case TandemDockEdge::Bottom:
            seamOnly = r.left == o.left && r.top == o.top && r.right == o.right;
            delta = r.bottom - o.bottom;
            break;
        case TandemDockEdge::Right:
            seamOnly = r.left == o.left && r.top == o.top && r.bottom == o.bottom;
            delta = r.right - o.right;
            break;
        case TandemDockEdge::Left:
            seamOnly = r.top == o.top && r.right == o.right && r.bottom == o.bottom;
            delta = o.left - r.left;
            break;
        }
        if (seamOnly && (TandemDock::mouseButtonDown() || _tandemSeamFollow)) {
            const RECT minFrame = calculateMinWindowFrame(_hSelf);
            const int minOuterH = minFrame.bottom;
            const int minOuterW = minFrame.right;
            if (_tandemDockEdge == TandemDockEdge::Bottom) {
                _tandemDesiredMRHeight = (std::max)(_tandemDesiredMRHeight - delta, minOuterH);
            }
            else {
                _tandemDesiredMRWidth = (std::max)(_tandemDesiredMRWidth - delta, minOuterW);
            }
            // N++ grew on its own border; it owes us that much less back.
            _tandemHostShrinkPx -= delta;
            if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
            _tandemSeamFollow = TandemDock::mouseButtonDown();
        }
        else {
            _tandemSeamFollow = false;
        }
    }
    else if (!TandemDock::mouseButtonDown()) {
        _tandemSeamFollow = false; // idle: drop stale latch
    }

    if (!rectChanged && !mrMoved && !_tandemPendingShrinkNpp) return;

    applyTandemLayout(r);
    _tandemLastNppRect = r;
}

void MultiReplace::onTandemFreeTick()
{
    // MR hidden: don't snap-back to N++ while invisible.
    if (!IsWindowVisible(_hSelf)) return;
    if (!IsWindow(g_nppData._nppHandle)) return;

    // Skip while the host is minimized - the visible rect is
    // bogus (off-screen) and would never qualify as "near" anyway.
    if (IsIconic(g_nppData._nppHandle)) return;

    // MR is free: dock as soon as it sits within magnet range of a
    // host edge (either window may have moved).
    if (tandemDockIfNearHost()) {
        tandemPersistEdgeToINI();
    }
}

// -------------------------------------------------------------------
//  Layout application
// -------------------------------------------------------------------

void MultiReplace::applyTandemLayout(const RECT& nppRect)
{
    using namespace TandemDock;

    // Ignore minimized N++ (off-screen coords).
    if (nppRect.left < -10000 || nppRect.top < -10000) return;

    // Work area: union of all monitors that N++ currently touches.
    // While the user drags N++ across a monitor seam, its rect
    // straddles two monitors for a moment; using the single-
    // monitor work area would treat N++ as if its overhanging
    // part were off-screen, which triggers a host-shrink cascade
    // that fights the user's drag. The union lets MR live on
    // either monitor (or overlap the seam) without shrinkage.
    RECT workArea = getWorkAreaUnionForRect(nppRect);

    const RECT minFrame = calculateMinWindowFrame(_hSelf);
    const int minOuterH = minFrame.bottom;
    const int minOuterW = minFrame.right;

    // Maximized host: cooperate instead of fighting it. A blind
    // SW_RESTORE would teleport N++ to its (possibly other-monitor)
    // normal position. Restore, then hand it the work area of ITS
    // monitor minus MR's strip - together they fill the screen.
    if (IsZoomed(g_nppData._nppHandle)) {
        const RECT monWa = getMonitorWorkArea(g_nppData._nppHandle);
        const ShadowOffsets hostSh = getShadowOffsets(g_nppData._nppHandle);
        const ShadowOffsets mrSh = getShadowOffsets(_hSelf);

        RECT hostVisTarget = monWa;
        int stripVis = 0;
        int waPrim = 0;
        if (_tandemDockEdge == TandemDockEdge::Bottom) {
            stripVis = (std::max)(_tandemDesiredMRHeight, minOuterH)
                - (mrSh.top + mrSh.bottom);
            waPrim = monWa.bottom - monWa.top;
        }
        else {
            stripVis = (std::max)(_tandemDesiredMRWidth, minOuterW)
                - (mrSh.left + mrSh.right);
            waPrim = monWa.right - monWa.left;
        }
        if (stripVis > waPrim - 200) stripVis = waPrim - 200; // host keeps DockInputs::minHostPrimary

        switch (_tandemDockEdge) {
        case TandemDockEdge::Bottom: hostVisTarget.bottom -= stripVis; break;
        case TandemDockEdge::Right:  hostVisTarget.right -= stripVis; break;
        case TandemDockEdge::Left:   hostVisTarget.left += stripVis; break;
        }

        ShowWindow(g_nppData._nppHandle, SW_RESTORE);
        SetWindowPos(g_nppData._nppHandle, nullptr,
            hostVisTarget.left - hostSh.left,
            hostVisTarget.top - hostSh.top,
            (hostVisTarget.right + hostSh.right) - (hostVisTarget.left - hostSh.left),
            (hostVisTarget.bottom + hostSh.bottom) - (hostVisTarget.top - hostSh.top),
            SWP_NOZORDER | SWP_NOACTIVATE);

        // The whole strip is on loan now; the maximize replaced any
        // earlier debt. Solver limits stay on this monitor.
        _tandemHostShrinkPx = stripVis;
        workArea = monWa;
    }

    RECT nppFull{};
    if (!GetWindowRect(g_nppData._nppHandle, &nppFull)) return;

    DockInputs in{};
    in.edge = toLibEdge(_tandemDockEdge);
    in.workArea = workArea;
    in.hostVisible = getVisualBounds(g_nppData._nppHandle);
    in.hostFull = nppFull;
    in.hostShadow = getShadowOffsets(g_nppData._nppHandle);
    in.clientShadow = getShadowOffsets(_hSelf);

    switch (_tandemDockEdge) {
    case TandemDockEdge::Bottom:
        in.desiredClientPrimary = _tandemDesiredMRHeight;
        in.minClientPrimary = minOuterH;
        break;
    case TandemDockEdge::Right:
    case TandemDockEdge::Left:
        in.desiredClientPrimary = _tandemDesiredMRWidth;
        in.minClientPrimary = minOuterW;
        break;
    }

    const DockLayout layout = solveDock(in);

    // Place MR.
    SetWindowPos(_hSelf, nullptr,
        layout.clientOuter.left,
        layout.clientOuter.top,
        layout.clientOuter.right - layout.clientOuter.left,
        layout.clientOuter.bottom - layout.clientOuter.top,
        SWP_NOZORDER | SWP_NOACTIVATE);

    // Defense in depth: if MR's VISIBLE rect spilled outside the
    // work area union, nudge it back. Using visible bounds matches
    // Windows' own Aero-Snap behaviour where maximized windows
    // extend their invisible DWM shadow under the taskbar -
    // outer-based clamping would trim MR 7-8 px short of an
    // Aero-snapped N++.
    //
    // Skipped while the user is actively dragging N++: during a
    // monitor-seam crossing the union shifts as N++ moves, and
    // clamping MR back each tick would cause visible jitter. Per
    // policy, MR may temporarily overflow during the drag; the
    // tick after mouse-up re-applies the solver and clamps then.
    if (!mouseButtonDown())
    {
        RECT actualOuter{};
        GetWindowRect(_hSelf, &actualOuter);
        const RECT actualVis = getVisualBounds(_hSelf);
        int dx = 0, dy = 0;
        if (actualVis.bottom > workArea.bottom) dy = workArea.bottom - actualVis.bottom;
        if (actualVis.right > workArea.right)  dx = workArea.right - actualVis.right;
        if (actualVis.top < workArea.top)    dy = workArea.top - actualVis.top;
        if (actualVis.left < workArea.left)   dx = workArea.left - actualVis.left;
        if (dx || dy) {
            SetWindowPos(_hSelf, nullptr,
                actualOuter.left + dx, actualOuter.top + dy,
                actualOuter.right - actualOuter.left,
                actualOuter.bottom - actualOuter.top,
                SWP_NOZORDER | SWP_NOACTIVATE);
        }
    }

    // Self-calibrating seam: closes any residual 1-px offset
    // arising from DPI rounding or DWM frame-bounds quirks.
    // Suppressed during a drag because the workarea union and
    // host's DWM frame both shift pixel-by-pixel as N++ crosses
    // a monitor seam, which makes the nudge produce a slightly
    // different correction every tick - that's the A->B->A->B
    // flicker users see while holding N++ over the seam. Pixel
    // perfection is not perceptible during the drag anyway; the
    // first post-drag tick re-runs everything and re-flushes.
    if (!mouseButtonDown()) {
        nudgeClientToFlush(_hSelf, layout);
    }

    // Shrink-only update of user-desired primary size unless this
    // call is the aftermath of a deliberate user resize.
    if (!_tandemUserResize) {
        switch (_tandemDockEdge) {
        case TandemDockEdge::Bottom: {
            const int placedH = layout.clientOuter.bottom - layout.clientOuter.top;
            if (placedH < _tandemDesiredMRHeight) _tandemDesiredMRHeight = placedH;
            break;
        }
        case TandemDockEdge::Right:
        case TandemDockEdge::Left: {
            const int placedW = layout.clientOuter.right - layout.clientOuter.left;
            if (placedW < _tandemDesiredMRWidth) _tandemDesiredMRWidth = placedW;
            break;
        }
        }
    }

    // Host rescue: shrink N++ from the dock edge if MR would have
    // to overlap it. Policy for monitor-seam / multi-monitor drags:
    // while the user actively drags N++, suppress shrink entirely.
    // MR may temporarily overflow the work-area union - that is
    // acceptable (documented behaviour) and avoids the feedback
    // loop where our shrink fights Windows' live drag rect, which
    // produces the jitter/flicker seen when crossing monitors.
    //
    // _tandemPendingShrinkNpp is still latched so onTandemTick()
    // will re-apply the solver on the next tick after mouse-up;
    // the actual shrink happens at that point if still needed.
    if (layout.hostNeedsShrink) {
        const bool mouseDown = mouseButtonDown();
        if (mouseDown) {
            _tandemPendingShrinkNpp = true;
        }
        else {
            SetWindowPos(g_nppData._nppHandle, nullptr,
                layout.hostOuterTarget.left,
                layout.hostOuterTarget.top,
                layout.hostOuterTarget.right - layout.hostOuterTarget.left,
                layout.hostOuterTarget.bottom - layout.hostOuterTarget.top,
                SWP_NOZORDER | SWP_NOACTIVATE);
            // Track what we took (edge shift: outer px == visible px).
            const bool vert = (_tandemDockEdge == TandemDockEdge::Bottom);
            const int prevPrim = vert ? (nppFull.bottom - nppFull.top)
                : (nppFull.right - nppFull.left);
            const int newPrim = vert
                ? (layout.hostOuterTarget.bottom - layout.hostOuterTarget.top)
                : (layout.hostOuterTarget.right - layout.hostOuterTarget.left);
            _tandemHostShrinkPx += prevPrim - newPrim;
            if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
            _tandemPendingShrinkNpp = false;
        }
    }
    else {
        _tandemPendingShrinkNpp = false;
    }

    GetWindowRect(_hSelf, &_tandemLastMRRect);
}

// -------------------------------------------------------------------
//  Drag-time magnet (WM_MOVING)
// -------------------------------------------------------------------

void MultiReplace::tandemHandleMoving(RECT* pTargetRect)
{
    using namespace TandemDock;
    if (!_tandemEnabled || !pTargetRect) return;
    if (!IsWindow(g_nppData._nppHandle))   return;

    // ---------------------------------------------------------------
    // Winamp / winsnap model: snap the "real" (hypothetical, free)
    // rect, not the one Windows is handing us. While snapped, the
    // rect we return to Windows is NOT where the window would be if
    // the user had dragged freely - we hold it at the edge. So the
    // cursor keeps wandering while the window stays put.
    //
    // To decide when to release, we reconstruct where the window
    // WOULD be without the snap, by using the cursor offset as a
    // reference frame:
    //
    //   cursorOffset  = current cursor relative to current rect.
    //   originalOffset= cursor offset captured at drag start,
    //                   when the snap had not yet distorted things.
    //   offsetDiff    = cursorOffset - originalOffset
    //                 = how far we're off from where we'd be if
    //                   cursor offset had stayed constant.
    //   realBounds    = current rect + offsetDiff = hypothetical
    //                   free rect.
    //
    // Then: is realBounds within snap distance of any host edge?
    //   yes -> snap pTargetRect to that edge.
    //   no  -> hand realBounds back (release).
    //
    // Pulling away feels like a single crisp transition regardless
    // of drag speed, because we are always comparing the cursor's
    // actual position to the host - not the frozen snapped rect.
    // ---------------------------------------------------------------

    POINT cursor{};
    GetCursorPos(&cursor);
    const POINT cursorOffset{
        cursor.x - pTargetRect->left,
        cursor.y - pTargetRect->top
    };

    RECT realBounds = *pTargetRect;
    if (_tandemMagnetEngaged) {
        const LONG dx = cursorOffset.x - _tandemMagnetOriginalCursorOffset.x;
        const LONG dy = cursorOffset.y - _tandemMagnetOriginalCursorOffset.y;
        OffsetRect(&realBounds, dx, dy);
    }

    // Ask the library: does the hypothetical free rect want to snap?
    const RECT          hostVis = getVisualBounds(g_nppData._nppHandle);
    const ShadowOffsets clientShadow = getShadowOffsets(_hSelf);

    RECT probe = realBounds;
    const SnapResult snap = snapMovingRectToHost(
        &probe, hostVis, clientShadow);

    if (snap.applied) {
        // Snap engaged. Hand the snapped rect back to Windows; the
        // user now sees MR glued to the edge. Keep the original
        // cursor offset anchored from the first engage moment so
        // future releases use a stable reference.
        if (!_tandemMagnetEngaged) {
            _tandemMagnetOriginalCursorOffset = cursorOffset;
            _tandemMagnetEngaged = true;
        }
        _tandemDockEdge = fromLibEdge(snap.edge);
        *pTargetRect = probe;
    }
    else if (_tandemMagnetEngaged) {
        // Snap just broke. Hand the REAL (free) rect back so the
        // window visibly jumps to where the cursor actually is -
        // this is the natural release "pop" without needing an
        // artificial kick.
        _tandemMagnetEngaged = false;
        *pTargetRect = realBounds;
    }
    // else: was free, still free - leave pTargetRect alone.

    // Remember what we told Windows; WM_EXITSIZEMOVE compares against
    // it to detect (and undo) an OS snap applied on mouse-up.
    _tandemLastMovingRect = *pTargetRect;
    _tandemHasMovingRect = true;
}

// -------------------------------------------------------------------
//  Drag-release decision (WM_EXITSIZEMOVE)
// -------------------------------------------------------------------

void MultiReplace::tandemLiveSeamFollow(RECT* pSizingRect)
{
    using namespace TandemDock;
    if (!IsWindow(g_nppData._nppHandle)) return;
    if (IsZoomed(g_nppData._nppHandle) || IsIconic(g_nppData._nppHandle)) return;

    RECT hostFull{};
    if (!GetWindowRect(g_nppData._nppHandle, &hostFull)) return;

    // Visual bounds of the PROPOSED rect (outer minus MR's shadow).
    const ShadowOffsets mrSh = getShadowOffsets(_hSelf);
    RECT mrVis = *pSizingRect;
    mrVis.left += mrSh.left;
    mrVis.top += mrSh.top;
    mrVis.right -= mrSh.right;
    mrVis.bottom -= mrSh.bottom;

    // Same solver as the release pass; running it per WM_SIZING step
    // makes the host yield live instead of jumping on mouse-up. The
    // release pass then finds the host already in place (idempotent).
    const SeamLayout seam = solveSeamDrag(
        toLibEdge(_tandemDockEdge),
        mrVis,
        getVisualBounds(g_nppData._nppHandle),
        hostFull,
        getShadowOffsets(g_nppData._nppHandle),
        mrSh);

    if (!EqualRect(&seam.hostOuterTarget, &hostFull)) {
        const bool vert = (_tandemDockEdge == TandemDockEdge::Bottom);
        const int prevPrim = vert ? (hostFull.bottom - hostFull.top)
            : (hostFull.right - hostFull.left);
        const int newPrim = vert
            ? (seam.hostOuterTarget.bottom - seam.hostOuterTarget.top)
            : (seam.hostOuterTarget.right - seam.hostOuterTarget.left);
        SetWindowPos(g_nppData._nppHandle, nullptr,
            seam.hostOuterTarget.left,
            seam.hostOuterTarget.top,
            seam.hostOuterTarget.right - seam.hostOuterTarget.left,
            seam.hostOuterTarget.bottom - seam.hostOuterTarget.top,
            SWP_NOZORDER | SWP_NOACTIVATE);
        _tandemHostShrinkPx += prevPrim - newPrim;
        if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
    }

    // Clamp the drag rect to what the solver allowed: the seam stops
    // live when the host reaches its minimum.
    switch (_tandemDockEdge) {
    case TandemDockEdge::Bottom:
        pSizingRect->top = pSizingRect->bottom - seam.clientPrimaryOuter;
        break;
    case TandemDockEdge::Right:
        pSizingRect->left = pSizingRect->right - seam.clientPrimaryOuter;
        break;
    case TandemDockEdge::Left:
        pSizingRect->right = pSizingRect->left + seam.clientPrimaryOuter;
        break;
    }
}

void MultiReplace::tandemHandleExitSizeMove()
{
    using namespace TandemDock;
    const bool wasMove = _tandemUserDragging && _tandemHasMovingRect;
    _tandemUserDragging = false;
    _tandemHasMovingRect = false;
    if (!_tandemEnabled) return;

    // Windows Snap grabs MR on mouse-up near a screen edge (MR is a
    // resizable top-level window) and overrides the rect WM_MOVING
    // handed out - MR would stick to the screen instead of the host.
    // In tandem mode our placement wins: restore what we last asked for.
    if (wasMove) {
        if (IsZoomed(_hSelf)) ShowWindow(_hSelf, SW_RESTORE);
        RECT now{};
        if (GetWindowRect(_hSelf, &now) &&
            !EqualRect(&now, &_tandemLastMovingRect)) {
            const RECT& m = _tandemLastMovingRect;
            SetWindowPos(_hSelf, nullptr,
                m.left, m.top, m.right - m.left, m.bottom - m.top,
                SWP_NOZORDER | SWP_NOACTIVATE);
        }
    }

    if (!IsWindow(g_nppData._nppHandle)) {
        // Host gone - nothing to dock to. Drop out of docked state.
        _tandemDocked = false;
        _tandemHostShrinkPx = 0;
        return;
    }

    // The hysteresis magnet already told us whether MR is engaged
    // at release time. Trust that signal rather than re-computing
    // distances - the two would have to agree anyway, and having a
    // single decision point avoids subtle off-by-one disagreements
    // between the drag-time magnet and the release-time snap.

    if (_tandemMagnetEngaged) {
        // MR ended the drag glued to a host edge -> DOCK.
        const bool wasDocked = _tandemDocked;

        if (!wasDocked) {
            // Transition free -> docked.
            tandemDockToCurrentEdge();
        }
        else {
            // Edge switched mid-drag: settle the old edge's strip
            // first; the new dock re-takes what it needs.
            if (_tandemDockEdge != _tandemDragStartEdge) {
                tandemReleaseHostStrip(_tandemDragStartEdge);
            }

            // Docked resize/move ended. Derive host rect and MR
            // primary length from where the user left the seam; the
            // far edge stays put, so a top-edge drag grows MR upward
            // (host yields) instead of re-anchoring and jumping down.
            RECT hostFull{};
            if (GetWindowRect(g_nppData._nppHandle, &hostFull)) {
                const SeamLayout seam = solveSeamDrag(
                    toLibEdge(_tandemDockEdge),
                    getVisualBounds(_hSelf),
                    getVisualBounds(g_nppData._nppHandle),
                    hostFull,
                    getShadowOffsets(g_nppData._nppHandle),
                    getShadowOffsets(_hSelf));

                if (!EqualRect(&seam.hostOuterTarget, &hostFull)) {
                    const bool vert = (_tandemDockEdge == TandemDockEdge::Bottom);
                    const int prevPrim = vert ? (hostFull.bottom - hostFull.top)
                        : (hostFull.right - hostFull.left);
                    const int newPrim = vert
                        ? (seam.hostOuterTarget.bottom - seam.hostOuterTarget.top)
                        : (seam.hostOuterTarget.right - seam.hostOuterTarget.left);
                    SetWindowPos(g_nppData._nppHandle, nullptr,
                        seam.hostOuterTarget.left,
                        seam.hostOuterTarget.top,
                        seam.hostOuterTarget.right - seam.hostOuterTarget.left,
                        seam.hostOuterTarget.bottom - seam.hostOuterTarget.top,
                        SWP_NOZORDER | SWP_NOACTIVATE);
                    _tandemHostShrinkPx += prevPrim - newPrim;
                    if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
                }

                if (_tandemDockEdge == TandemDockEdge::Bottom) {
                    _tandemDesiredMRHeight = seam.clientPrimaryOuter;
                }
                else {
                    _tandemDesiredMRWidth = seam.clientPrimaryOuter;
                }
                _tandemUserResize = true;
                RECT r{};
                if (GetWindowRect(g_nppData._nppHandle, &r)) {
                    applyTandemLayout(r);
                    _tandemLastNppRect = r;
                }
                _tandemUserResize = false;
            }
        }
        tandemPersistEdgeToINI();
    }
    else {
        // Drag ended with magnet disengaged -> UNDOCK in place. The
        // user keeps the free position; the host reclaims its strip
        // right away. Release the START edge: the debt still belongs
        // to it - a brush past another edge mid-drag may have moved
        // _tandemDockEdge, but the timer was paused so nothing was
        // ever shrunk there.
        if (_tandemDocked) {
            _tandemDocked = false;
            tandemReleaseHostStrip(_tandemDragStartEdge);
        }
    }
}
