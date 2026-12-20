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

// FlowTabs: tab-strip UI for the per-tab list model (build, layout,
// scrolling, tooltips, dirty-state, switching) and the tab commands
// (new, duplicate, close, save, reload, rename, move, context menu).
// Split out of MultiReplacePanel.cpp; these remain MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include "FileDialogUtil.h"
#include "TabStripLayout.h"
#include <windows.h>
#include <windowsx.h>
#include <commctrl.h>
#include <shellapi.h>
#include <uxtheme.h>
#include <algorithm>
#include <cstdlib>
#include <cwchar>
#include <filesystem>
#include <memory>
#include <string>
#include <system_error>
#include <utility>
#include <vector>

// Owner pointer used by the global mouse hook installed during inline
// tab rename. Only one rename can be active at a time, so a single
// pointer is enough.
MultiReplace* MultiReplace::_tabRenameHookOwner = nullptr;

namespace {

    // Follows the label of a tab with unsaved changes, in the strip and in the dropdown
    constexpr wchar_t DIRTY_MARKER[] = L" \u25CF";

    // Tab labels and menu entries read "&" as a mnemonic prefix
    std::wstring escapeAmpersands(const std::wstring& text)
    {
        std::wstring escaped;
        escaped.reserve(text.size());
        for (wchar_t c : text) {
            if (c == L'&') escaped += L'&';
            escaped += c;
        }
        return escaped;
    }

    // Tab edges at the natural layout. While narrower than its tabs (inserts, the generic
    // resize pass) the control may have scrolled itself; that is undone before measuring.
    std::vector<TabStripLayout::Edge> tabEdges(HWND hTab)
    {
        const int count = TabCtrl_GetItemCount(hTab);
        RECT rc{};
        bool scrolledBack = false;
        for (int guard = count; guard > 0 && TabCtrl_GetItemRect(hTab, 0, &rc) && rc.left < 0; --guard) {
            SendMessage(hTab, WM_HSCROLL, MAKEWPARAM(SB_THUMBPOSITION, 0), 0);
            scrolledBack = true;
        }
        // The control scrolls without invalidating
        if (scrolledBack) InvalidateRect(hTab, nullptr, TRUE);

        std::vector<TabStripLayout::Edge> edges;
        edges.reserve(count);
        for (int i = 0; i < count && TabCtrl_GetItemRect(hTab, i, &rc); ++i) {
            edges.push_back({ rc.left, rc.right });
        }
        return edges;
    }

    // Show `width` pixels of the control from client x `left` on; a width of 0 shows all of it
    void clipTabControl(HWND hTab, int left, int width)
    {
        RECT box{};
        const int current = GetWindowRgnBox(hTab, &box);
        if (width <= 0) {
            if (current != ERROR) SetWindowRgn(hTab, nullptr, TRUE);
            return;
        }

        // Window regions count from the window corner, item rects from the client area
        RECT window{};
        GetWindowRect(hTab, &window);
        POINT client{ 0, 0 };
        ClientToScreen(hTab, &client);
        const int x = client.x - window.left + left;
        const RECT wanted = { x, 0, x + width, window.bottom - window.top };
        if (current == SIMPLEREGION && EqualRect(&box, &wanted)) return;
        SetWindowRgn(hTab, CreateRectRgnIndirect(&wanted), TRUE);
    }
}

std::wstring MultiReplace::truncateTabName(const std::wstring& name, size_t maxChars)
{
    if (name.length() <= maxChars) return name;
    if (maxChars <= 1) return std::wstring(L"\u2026");
    return name.substr(0, maxChars - 1) + L"\u2026";
}

// Truncated name plus dirty marker, "&" doubled so the tab shows it
std::wstring MultiReplace::buildTabLabel(int tabIndex) const
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return {};
    std::wstring label = escapeAmpersands(truncateTabName(_tabs[tabIndex]->name,
        static_cast<size_t>(_tabMaxLength)));
    if (_tabs[tabIndex]->isDirty) {
        label += DIRTY_MARKER;
    }
    return label;
}

void MultiReplace::rebuildTabControl()
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    // Clicks, double-click rename and drag reordering run through the subclass.
    // Idempotent: SetWindowSubclass with the same id+proc just updates the ref data.
    SetWindowSubclass(hTab, &MultiReplace::tabControlSubclassProc, 1,
        reinterpret_cast<DWORD_PTR>(this));

    TabCtrl_DeleteAllItems(hTab);

    // Compact tabs, scaled like Notepad++ scales its tab padding
    TabCtrl_SetPadding(hTab, sx(6), sy(3));
    TabCtrl_SetMinTabWidth(hTab, sx(40));

    for (size_t i = 0; i < _tabs.size(); ++i) {
        std::wstring label = buildTabLabel(static_cast<int>(i));
        TCITEM item = {};
        item.mask = TCIF_TEXT;
        item.pszText = const_cast<LPWSTR>(label.c_str());
        TabCtrl_InsertItem(hTab, static_cast<int>(i), &item);
    }

    if (!_tabs.empty()) {
        TabCtrl_SetCurSel(hTab, std::clamp(_activeTabIndex, 0, static_cast<int>(_tabs.size()) - 1));
    }

    // Honor collapsed-list state; otherwise SW_SHOW leaves a tab-strip
    // remnant on first open.
    const bool listShown = _useListEnabled || _keepListVisible;
    ShowWindow(hTab, listShown ? SW_SHOW : SW_HIDE);

    // Lays the row out with the active tab in view
    ensureTabVisible(_activeTabIndex);

    if (listShown) {
        InvalidateRect(hTab, nullptr, TRUE);
        UpdateWindow(hTab);
    }
    updateTabTooltip();
}

// Tab row geometry, anchored right to left from the Use List toggle: dropdown, "+", "..." slot, strip
TabStripLayout::Metrics MultiReplace::tabStripMetrics()
{
    RECT client{};
    GetClientRect(_hSelf, &client);
    const int gap = sx(2);
    const int button = sx(22);
    const int indicator = sx(18) + gap;
    const int left = sx(14) - sx(2);
    const int plusMax = client.right - sx(40) - 2 * (gap + button);
    const int maxWidth = std::max(plusMax - indicator - gap - left, sx(60));
    return { left, maxWidth, indicator, gap, gap + indicator, plusMax };
}

// Place the tab control and clip it to the visible strip, then "..." where tabs are
// hidden, "+" and the dropdown. The control holds every tab; scrolling moves it.
void MultiReplace::layoutTabStrip()
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    HWND hPlus = GetDlgItem(_hSelf, IDC_NEW_LIST_BUTTON);
    HWND hDrop = GetDlgItem(_hSelf, IDC_TAB_LIST_DROPDOWN);
    HWND hLeft = GetDlgItem(_hSelf, IDC_TAB_SCROLL_LEFT);
    HWND hRight = GetDlgItem(_hSelf, IDC_TAB_SCROLL_RIGHT);
    if (!hPlus || !hTab || !hDrop || !hLeft || !hRight) return;

    if (!_useListEnabled && !_keepListVisible) return;

    const TabStripLayout::Metrics m = tabStripMetrics();
    const TabStripLayout::Layout lay = TabStripLayout::arrange(tabEdges(hTab), m, _tabFirstVisible);
    _tabFirstVisible = lay.first;

    // Row and height come from the generic layout pass, x and width from the strip
    RECT cur;
    GetWindowRect(hTab, &cur);
    POINT curTL = { cur.left, cur.top };
    ScreenToClient(_hSelf, &curTL);
    const int tabHeight = cur.bottom - cur.top;
    if (curTL.x != lay.controlLeft || cur.right - cur.left != lay.controlWidth) {
        SetWindowPos(hTab, nullptr, lay.controlLeft, curTL.y, lay.controlWidth, tabHeight,
            SWP_NOZORDER | SWP_NOACTIVATE);
    }

    // Holding every tab, the control needs no arrow buttons; "..." and the dropdown replace them
    if (HWND hUpDown = FindWindowExW(hTab, nullptr, UPDOWN_CLASS, nullptr)) {
        ShowWindow(hUpDown, SW_HIDE);
    }
    clipTabControl(hTab, lay.clipLeft, lay.clipped ? lay.viewWidth : 0);

    const int gap = sx(2);
    const int dotW = sx(18);
    const int buttonW = sx(22);
    const int buttonH = sy(22);
    const int yMid = curTL.y + (tabHeight - buttonH) / 2;

    if (lay.hiddenLeft) {
        SetWindowPos(hLeft, HWND_TOP, m.left, yMid, dotW, buttonH, SWP_NOACTIVATE);
        ShowWindow(hLeft, SW_SHOWNA);
    }
    else {
        ShowWindow(hLeft, SW_HIDE);
    }

    if (lay.hiddenRight) {
        SetWindowPos(hRight, HWND_TOP, lay.plusLeft - m.indicator, yMid, dotW, buttonH, SWP_NOACTIVATE);
        ShowWindow(hRight, SW_SHOWNA);
    }
    else {
        ShowWindow(hRight, SW_HIDE);
    }

    SetWindowPos(hPlus, HWND_TOP, lay.plusLeft, yMid, buttonW, buttonH, SWP_NOACTIVATE);

    // The dropdown lists every tab whenever not all of them fit
    if (lay.overflow) {
        SetWindowPos(hDrop, HWND_TOP, m.plusMax + buttonW + gap, yMid, buttonW, buttonH, SWP_NOACTIVATE);
        ShowWindow(hDrop, SW_SHOWNA);
    }
    else {
        ShowWindow(hDrop, SW_HIDE);
    }
}

// New labels for tabs from..to after a rename, move or dirty change; their widths shift the row
void MultiReplace::refreshTabLabels(int from, int to)
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    const int last = std::min(to, TabCtrl_GetItemCount(hTab) - 1);
    for (int i = std::max(from, 0); i <= last; ++i) {
        std::wstring label = buildTabLabel(i);
        TCITEM item = {};
        item.mask = TCIF_TEXT;
        item.pszText = const_cast<LPWSTR>(label.c_str());
        TabCtrl_SetItem(hTab, i, &item);
    }
    // Lays the row out again; a grown label must not push the active tab out of view
    ensureTabVisible(_activeTabIndex);
    updateTabTooltip();
}

// Scroll the strip as little as possible so the tab shows completely
void MultiReplace::ensureTabVisible(int tabIndex)
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    _tabFirstVisible = TabStripLayout::revealing(tabEdges(hTab), tabStripMetrics(), _tabFirstVisible, tabIndex);
    layoutTabStrip();
}

// Scroll the strip by whole tabs (negative left, positive right)
void MultiReplace::scrollTabStrip(int direction)
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    _tabFirstVisible = TabStripLayout::scrolled(tabEdges(hTab), tabStripMetrics(), _tabFirstVisible, direction);
    layoutTabStrip();
}

// Popup listing all tabs (overflow dropdown).
void MultiReplace::showTabListPopup()
{
    if (_tabs.empty()) return;

    HWND hDrop = GetDlgItem(_hSelf, IDC_TAB_LIST_DROPDOWN);
    if (!hDrop) return;

    HMENU hMenu = CreatePopupMenu();
    if (!hMenu) return;

    // Reserve a range comfortably above the rest of the command IDs
    // and high enough to never collide with menu identifiers used
    // elsewhere. Dynamic per-popup; not declared as a permanent ID.
    constexpr UINT BASE_ID = 0xC000;

    const int activeIdx = _activeTabIndex;
    const int count = static_cast<int>(_tabs.size());
    for (int i = 0; i < count; ++i) {
        std::wstring label = escapeAmpersands(_tabs[i]->name);
        if (_tabs[i]->isDirty) label += DIRTY_MARKER;

        UINT flags = MF_STRING;
        if (i == activeIdx) flags |= MF_CHECKED;

        AppendMenuW(hMenu, flags, BASE_ID + static_cast<UINT>(i),
            label.c_str());
    }

    RECT rc{};
    GetWindowRect(hDrop, &rc);
    const POINT anchor = { rc.left, rc.bottom };

    const UINT cmd = TrackPopupMenu(hMenu,
        TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RETURNCMD | TPM_NONOTIFY,
        anchor.x, anchor.y, 0, _hSelf, nullptr);

    DestroyMenu(hMenu);

    if (cmd >= BASE_ID) {
        const int picked = static_cast<int>(cmd - BASE_ID);
        if (picked >= 0 && picked < count && picked != activeIdx) {
            switchToTab(picked);
        }
    }
}

// Dirty-indicator management. markActiveTabDirty diffs the current list
// hash against the saved baseline (so undo back to saved clears it);
// clearTabDirty force-clears after a save. Both relabel only on change.
void MultiReplace::markActiveTabDirty()
{
    if (_activeTabIndex < 0 ||
        _activeTabIndex >= static_cast<int>(_tabs.size())) return;

    TabState& tab = *_tabs[_activeTabIndex];

    // Content-based dirty detection: the tab is dirty iff the current
    // list content differs from what was last saved or loaded. Undoing
    // back to the saved state therefore clears the flag automatically.
    const bool shouldBeDirty = !tab.originalHash.matches(_replaceListData);

    if (shouldBeDirty == tab.isDirty) return;  // no change
    tab.isDirty = shouldBeDirty;

    refreshTabLabels(_activeTabIndex, _activeTabIndex);
}

void MultiReplace::clearTabDirty(int tabIndex)
{
    if (tabIndex < 0 ||
        tabIndex >= static_cast<int>(_tabs.size())) return;

    TabState& tab = *_tabs[tabIndex];
    if (!tab.isDirty) return;  // fast path: already clean

    tab.isDirty = false;

    refreshTabLabels(tabIndex, tabIndex);
}

// Show/hide the tab row together with the rest of the list UI. Hidden, the dropdown
// and "..." go with the strip; shown, the layout decides which of them it needs.
void MultiReplace::setBottomRowVisible(bool visible)
{
    if (!visible) {
        for (int id : { IDC_LIST_TABS, IDC_NEW_LIST_BUTTON, IDC_TAB_LIST_DROPDOWN, IDC_TAB_SCROLL_LEFT, IDC_TAB_SCROLL_RIGHT }) {
            if (HWND h = GetDlgItem(_hSelf, id)) ShowWindow(h, SW_HIDE);
        }
        return;
    }
    for (int id : { IDC_LIST_TABS, IDC_NEW_LIST_BUTTON }) {
        if (HWND h = GetDlgItem(_hSelf, id)) ShowWindow(h, SW_SHOW);
    }
    layoutTabStrip();
}

// One tooltip tool per tab, so the tip re-triggers between tabs; the rects move only with the labels
void MultiReplace::updateTabTooltip()
{
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    // Create the shared tooltip control on first use. This tooltip is
    // informational (shows the tab's file path) rather than explanatory,
    // so it deliberately ignores the tooltipsEnabled option - same
    // rationale as IDC_FILTER_HELP's "(?)" marker which also stays on.
    if (!_hTabTooltip) {
        _hTabTooltip = CreateWindowEx(
            WS_EX_TOPMOST, TOOLTIPS_CLASS, nullptr,
            WS_POPUP | TTS_ALWAYSTIP | TTS_BALLOON | TTS_NOPREFIX,
            CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
            _hSelf, nullptr, (HINSTANCE)GetWindowLongPtr(_hSelf, GWLP_HINSTANCE), nullptr);

        if (_hTabTooltip) {
            // Match the visual style used for the regular control
            // tooltips: dark theme when Notepad++ is in dark mode.
            if (NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle)) {
                SetWindowTheme(_hTabTooltip, L"DarkMode_Explorer", nullptr);
            }
            SendMessage(_hTabTooltip, TTM_SETMAXTIPWIDTH, 0, 600);
        }
    }
    if (!_hTabTooltip) return;

    // Drop every tool of the previous pass, however many tabs it had
    for (LRESULT left = SendMessage(_hTabTooltip, TTM_GETTOOLCOUNT, 0, 0); left > 0; --left) {
        TOOLINFO old = {};
        old.cbSize = sizeof(TOOLINFO);
        if (!SendMessage(_hTabTooltip, TTM_ENUMTOOLS, 0, reinterpret_cast<LPARAM>(&old))) break;
        SendMessage(_hTabTooltip, TTM_DELTOOL, 0, reinterpret_cast<LPARAM>(&old));
    }

    for (size_t i = 0; i < _tabs.size(); ++i) {
        RECT rc = {};
        if (!TabCtrl_GetItemRect(hTab, static_cast<int>(i), &rc)) continue;

        TOOLINFO ti = {};
        ti.cbSize = sizeof(TOOLINFO);
        ti.uFlags = TTF_SUBCLASS;     // let the tooltip track mouse itself
        ti.hwnd = hTab;
        ti.uId = static_cast<UINT_PTR>(i);
        ti.rect = rc;
        ti.lpszText = LPSTR_TEXTCALLBACKW;
        SendMessage(_hTabTooltip, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));
    }
}

// Switch active tab: capture outgoing state, restore incoming into live.
void MultiReplace::switchToTab(int newIndex)
{
    if (newIndex < 0 || newIndex >= static_cast<int>(_tabs.size())) return;
    if (newIndex == _activeTabIndex) return;

    // If a list cell edit is in progress, commit it to the outgoing
    // tab's data first. Otherwise the edit control stays open, hovers
    // over the new tab's content, and the user's change silently
    // lands in the wrong list.
    if (_hwndEdit) {
        closeEditField(true);
    }

    // Capture live state into the outgoing tab.
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    _activeTabIndex = newIndex;
    URM.setActiveTab(_tabs[newIndex]->id);

    // Programmatic switches (e.g. from the overflow dropdown) bypass
    // the tab control's own click handling, so we mirror what a normal
    // click would do: update its selection state, then nudge the
    // strip if the target tab is currently scrolled out of view.
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (hTab) {
        TabCtrl_SetCurSel(hTab, newIndex);
        ensureTabVisible(newIndex);
    }

    // Restore incoming tab into live working state, then rebuild UI.
    // The guard prevents createListViewColumns from reading the old
    // live widths back into the (already correctly restored) globals.
    SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);

    restoreStateFromTab(*_tabs[newIndex]);

    // Rebuild ListView columns with the new tab's widths, visibility
    // and order. Honour the lazy-relayout flag: if the panel was
    // resized while this tab was inactive, its stored widths no
    // longer fit the panel and a Redistribute pass is required;
    // otherwise the stored widths apply directly and the manual
    // sizing survives the switch.
    // Suppress ListView redraws to avoid flicker from the
    // column teardown/rebuild; other controls repaint themselves on
    // normal Win32 messages without visible artifacts.
    if (_replaceListView) {
        const bool needsRelayout = _tabs[newIndex]->needsRelayout;
        const WidthMode mode = needsRelayout
            ? WidthMode::Redistribute : WidthMode::UseStored;

        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(mode);
        autoShowCommentsColumn();
        ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
        SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        _tabs[newIndex]->needsRelayout = false;
    }

    // UI dependent on scope and visibility state.
    setUIElementVisibility();
    updateHeaderSelection();
}

// "Untitled 3" in the UI language, as Notepad++ names its new documents "new 3"
std::wstring MultiReplace::untitledTabName(int number)
{
    return LM.get(L"tab_untitled") + L" " + std::to_wstring(number);
}

void MultiReplace::addNewTab()
{
    // Commit an in-progress list cell edit before we move away.
    if (_hwndEdit) {
        closeEditField(true);
    }

    // Capture the outgoing tab first.
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    // Lowest free number, like Notepad++ numbers its new documents
    std::wstring name;
    for (int n = 1; ; ++n) {
        name = untitledTabName(n);
        if (std::none_of(_tabs.begin(), _tabs.end(), [&](const auto& t) { return t->name == name; })) break;
    }

    auto tab = std::make_unique<TabState>();
    tab->id = _nextTabID++;
    tab->name = name;

    // Engine for a freshly created tab follows the user's preference
    // (last deliberate engine selection). It deliberately does NOT
    // inherit from the active tab below: the engine is treated as a
    // user-style preference rather than a per-tab context property.
    tab->engine = _defaultEngine;

    // Inherit panel state from the outgoing tab so the user keeps
    // their current mode/scope (Regex+CSV etc.) rather than being
    // dropped back to defaults. Only tab identity, data and dirty
    // flag stay fresh.
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        const TabState& src = *_tabs[_activeTabIndex];
        // Search options
        tab->searchMode = src.searchMode;
        tab->wholeWord = src.wholeWord;
        tab->matchCase = src.matchCase;
        tab->formulaSupport = src.formulaSupport;
        tab->wrapAround = src.wrapAround;
        tab->replaceAtMatches = src.replaceAtMatches;
        tab->replaceAtMatchesEdit = src.replaceAtMatchesEdit;
        // One-Pass deliberately NOT inherited: a fresh empty tab has
        // no list nature yet. Duplicate and file load carry it.
        // Scope
        tab->scope = src.scope;
        tab->csvCols = src.csvCols;
        tab->csvDelim = src.csvDelim;
        tab->csvQuote = src.csvQuote;
        // Input fields - user keeps their current search/replace text
        tab->findText = src.findText;
        tab->replaceText = src.replaceText;
        // Files / OpenDocs panel
        tab->filesFilter = src.filesFilter;
        tab->docsFilter = src.docsFilter;
        tab->directory = src.directory;
        tab->inSubfolders = src.inSubfolders;
        tab->inHiddenFolders = src.inHiddenFolders;
        tab->allDocuments = src.allDocuments;
    }

    // Column layout inherited via the shared helper (same path used by
    // loadListFromFileIntoNewTab). Sort order is not inherited by design.
    inheritLayoutFromActiveTab(*tab);

    tab->originalHash = ListHash::baselineOf(tab->data);

    _tabs.push_back(std::move(tab));
    _activeTabIndex = static_cast<int>(_tabs.size()) - 1;

    URM.setActiveTab(_tabs[_activeTabIndex]->id);

    // Guard widths against the outgoing tab's live values, same as in
    // switchToTab.
    SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);

    restoreStateFromTab(*_tabs[_activeTabIndex]);

    // Full UI refresh for the new tab's layout and state. Same pattern
    // as switchToTab: suppress ListView redraws to avoid column-rebuild
    // flicker, then re-sync the dependent controls.
    rebuildTabControl();
    if (_replaceListView) {
        const bool needsRelayout = _tabs[_activeTabIndex]->needsRelayout;
        const WidthMode mode = needsRelayout
            ? WidthMode::Redistribute : WidthMode::UseStored;

        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(mode);
        autoShowCommentsColumn();
        ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
        SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        _tabs[_activeTabIndex]->needsRelayout = false;
    }
    setUIElementVisibility();
    updateHeaderSelection();
}

// Move the tab at fromIdx to toIdx, keeping _activeTabIndex consistent.
void MultiReplace::moveTab(int fromIdx, int toIdx)
{
    const int n = static_cast<int>(_tabs.size());
    if (fromIdx < 0 || fromIdx >= n) return;
    if (toIdx < 0 || toIdx >= n) return;
    if (fromIdx == toIdx) return;

    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    // Remember active tab by id so we can re-find it after the shuffle.
    int activeID = -1;
    if (_activeTabIndex >= 0 && _activeTabIndex < n) {
        activeID = _tabs[_activeTabIndex]->id;
    }

    // Reorder the data vector.
    auto moving = std::move(_tabs[fromIdx]);
    _tabs.erase(_tabs.begin() + fromIdx);
    _tabs.insert(_tabs.begin() + toIdx, std::move(moving));

    // Restore active index by id lookup.
    if (activeID >= 0) {
        for (size_t i = 0; i < _tabs.size(); ++i) {
            if (_tabs[i]->id == activeID) {
                _activeTabIndex = static_cast<int>(i);
                break;
            }
        }
    }

    // Only the labels in [min(from,to), max(from,to)] changed; the
    // selection follows the active tab, which stays in view while dragged.
    TabCtrl_SetCurSel(hTab, _activeTabIndex);
    refreshTabLabels(std::min(fromIdx, toIdx), std::max(fromIdx, toIdx));
}

void MultiReplace::showTabContextMenu(int tabIndex, int screenX, int screenY)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    HMENU hMenu = CreatePopupMenu();
    if (!hMenu) return;

    const TabState& tab = *_tabs[tabIndex];
    const bool canClose = (_tabs.size() > 1);
    const bool hasFile = !tab.filePath.empty();
    // Save is meaningful only when there's a known target file AND
    // pending changes. Without a path, Save As... is the right action;
    // with a clean tab, there's literally nothing to write.
    const bool canSave = hasFile && tab.isDirty;

    // Close as the very first entry mirrors N++'s tab context menu and
    // matches what people reach for most often. Submenu groups the
    // less-frequent destructive variants together.
    AppendMenu(hMenu, MF_STRING | (canClose ? 0 : MF_GRAYED),
        IDM_TAB_CLOSE, LM.get(L"tab_menu_close").c_str());

    HMENU hCloseMultipleMenu = CreatePopupMenu();
    if (hCloseMultipleMenu) {
        AppendMenu(hCloseMultipleMenu, MF_STRING | (canClose ? 0 : MF_GRAYED),
            IDM_TAB_CLOSE_OTHERS, LM.get(L"tab_menu_close_others").c_str());
        AppendMenu(hCloseMultipleMenu, MF_STRING,
            IDM_TAB_CLOSE_ALL, LM.get(L"tab_menu_close_all").c_str());

        AppendMenu(hMenu, MF_POPUP | (canClose ? 0 : MF_GRAYED),
            reinterpret_cast<UINT_PTR>(hCloseMultipleMenu),
            LM.get(L"tab_menu_close_multiple").c_str());
    }

    AppendMenu(hMenu, MF_SEPARATOR, 0, nullptr);

    AppendMenu(hMenu, MF_STRING | (canSave ? 0 : MF_GRAYED),
        IDM_TAB_SAVE, LM.get(L"tab_menu_save").c_str());
    AppendMenu(hMenu, MF_STRING, IDM_TAB_SAVE_AS, LM.get(L"tab_menu_save_as").c_str());
    AppendMenu(hMenu, MF_STRING, IDM_TAB_SAVE_A_COPY, LM.get(L"tab_menu_save_a_copy").c_str());
    AppendMenu(hMenu, MF_STRING, IDM_TAB_DUPLICATE, LM.get(L"tab_menu_duplicate").c_str());
    AppendMenu(hMenu, MF_STRING, IDM_TAB_RENAME, LM.get(L"tab_menu_rename").c_str());
    AppendMenu(hMenu, MF_STRING | (hasFile ? 0 : MF_GRAYED),
        IDM_TAB_RELOAD, LM.get(L"tab_menu_reload").c_str());

    AppendMenu(hMenu, MF_SEPARATOR, 0, nullptr);

    AppendMenu(hMenu, MF_STRING | (hasFile ? 0 : MF_GRAYED),
        IDM_TAB_OPEN_FILE_LOCATION, LM.get(L"tab_menu_open_file_location").c_str());

    AppendMenu(hMenu, MF_SEPARATOR, 0, nullptr);

    const bool canApplyToAll = (_tabs.size() > 1);
    AppendMenu(hMenu, MF_STRING | (canApplyToAll ? 0 : MF_GRAYED),
        IDM_TAB_APPLY_LAYOUT_TO_ALL, LM.get(L"tab_menu_apply_layout_to_all").c_str());

    AppendMenu(hMenu, MF_SEPARATOR, 0, nullptr);

    AppendMenu(hMenu, MF_STRING | (tab.onePass ? MF_CHECKED : 0),
        IDM_TAB_ONE_PASS, LM.get(L"tab_menu_replace_all_one_pass").c_str());

    // Remember which tab the click targeted. Menu commands below use
    // _tabMenuTargetIndex so the context is preserved across the
    // modal popup lifecycle.
    _tabMenuTargetIndex = tabIndex;

    TrackPopupMenu(hMenu, TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RIGHTBUTTON,
        screenX, screenY, 0, _hSelf, nullptr);

    DestroyMenu(hMenu);
}

void MultiReplace::onTabRename(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;
    beginInlineTabRename(tabIndex);
}

void MultiReplace::onTabDuplicate(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    // Commit an in-progress list cell edit before we move away.
    if (_hwndEdit) {
        closeEditField(true);
    }

    // Capture the outgoing tab so any unsaved edits are copied too.
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    const TabState& src = *_tabs[tabIndex];

    // Full clone, then override identity fields so the duplicate is
    // its own tab rather than a second reference to the source file.
    auto copy = std::make_unique<TabState>(src);
    copy->id = _nextTabID++;
    copy->name = src.name + L" " + LM.get(L"tab_duplicate_suffix");
    copy->filePath.clear();
    copy->snapshotPath.clear();
    copy->originalHash = ListHash::baselineOf(copy->data);
    // Fresh AutoCache tab - not inheriting the source's dirty state.
    // Any edits will re-mark dirty through markActiveTabDirty.
    copy->isDirty = false;

    _tabs.push_back(std::move(copy));
    _activeTabIndex = static_cast<int>(_tabs.size()) - 1;

    URM.setActiveTab(_tabs[_activeTabIndex]->id);

    SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);

    restoreStateFromTab(*_tabs[_activeTabIndex]);

    // Full UI refresh for the duplicate, same pattern as switchToTab.
    rebuildTabControl();
    if (_replaceListView) {
        const bool needsRelayout = _tabs[_activeTabIndex]->needsRelayout;
        const WidthMode mode = needsRelayout
            ? WidthMode::Redistribute : WidthMode::UseStored;

        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(mode);
        autoShowCommentsColumn();
        ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
        SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        _tabs[_activeTabIndex]->needsRelayout = false;
    }
    setUIElementVisibility();
    updateHeaderSelection();
}

void MultiReplace::onTabClose(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;
    if (_tabs.size() <= 1) return;  // last tab cannot be closed

    // If the tab being closed has an inline rename active, cancel it
    // first so the edit control doesn't outlive its target.
    if (_hTabRenameEdit && _tabRenameIndex == tabIndex) {
        cancelInlineTabRename();
    }

    // Commit an in-progress list cell edit before we touch tabs.
    if (_hwndEdit) {
        closeEditField(true);
    }

    // Closing a non-active tab: capture live state into the currently-
    // active tab first, otherwise restoreStateFromTab below would pull
    // the stale snapshot over the live edits.
    if (tabIndex != _activeTabIndex &&
        _activeTabIndex >= 0 &&
        _activeTabIndex < static_cast<int>(_tabs.size()))
    {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    // Remember the pre-prompt active tab id. checkForUnsavedChanges may
    // switchToTab() internally (inactive untitled + user picks Save),
    // and we need to put the user back on their original tab afterwards.
    const int origActiveID = (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size()))
        ? _tabs[_activeTabIndex]->id
        : -1;

    // Standard Save / Don't Save / Cancel prompt for unsaved changes.
    TabState* tab = _tabs[tabIndex].get();
    if (checkForUnsavedChanges(tabIndex) == IDCANCEL) return;

    // Restore original active tab if the prompt switched away.
    if (origActiveID >= 0) {
        for (size_t i = 0; i < _tabs.size(); ++i) {
            if (_tabs[i]->id == origActiveID) {
                if (static_cast<int>(i) != _activeTabIndex) {
                    switchToTab(static_cast<int>(i));
                }
                break;
            }
        }
        // Re-resolve tabIndex defensively (no erase has happened yet,
        // but a switch could theoretically reorder in the future).
        for (size_t i = 0; i < _tabs.size(); ++i) {
            if (_tabs[i].get() == tab) {
                tabIndex = static_cast<int>(i);
                break;
            }
        }
    }

    URM.removeTab(tab->id);

    // Delete associated snapshot file (if any) so it doesn't linger.
    if (!tab->snapshotPath.empty()) {
        std::error_code ec;
        std::filesystem::remove(tab->snapshotPath, ec);
    }

    const bool closedActive = (tabIndex == _activeTabIndex);
    _tabs.erase(_tabs.begin() + tabIndex);

    // Adjust _activeTabIndex for the shift:
    //   closed tab before active  -> decrement
    //   closed tab was the active -> stay (slides onto former right
    //                                neighbor) or clamp if last tab
    if (!closedActive) {
        if (tabIndex < _activeTabIndex) {
            --_activeTabIndex;
        }
    }
    else {
        if (_activeTabIndex >= static_cast<int>(_tabs.size())) {
            _activeTabIndex = static_cast<int>(_tabs.size()) - 1;
        }
    }
    if (_activeTabIndex < 0) _activeTabIndex = 0;

    URM.setActiveTab(_tabs[_activeTabIndex]->id);

    // Only reload live state if the active tab actually changed.
    if (closedActive) {
        SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);

        restoreStateFromTab(*_tabs[_activeTabIndex]);
        // Full UI refresh, same pattern as switchToTab.
        if (_replaceListView) {
            const bool needsRelayout = _tabs[_activeTabIndex]->needsRelayout;
            const WidthMode mode = needsRelayout
                ? WidthMode::Redistribute : WidthMode::UseStored;

            SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
            createListViewColumns(mode);
            autoShowCommentsColumn();
            ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
            SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
            InvalidateRect(_replaceListView, nullptr, TRUE);

            _tabs[_activeTabIndex]->needsRelayout = false;
        }
        setUIElementVisibility();
        updateHeaderSelection();
    }

    rebuildTabControl();
}

void MultiReplace::onTabCloseOthers(int keepTabIndex)
{
    if (keepTabIndex < 0 || keepTabIndex >= static_cast<int>(_tabs.size())) return;
    if (_tabs.size() <= 1) return;

    // Remember the kept tab by id, not index, so we can re-resolve the
    // index after each close (other closes shift indices).
    const int keepID = _tabs[keepTabIndex]->id;

    // Iterate from back to front. onTabClose handles its own dirty-tab
    // prompt; if the user picks Cancel we stop early so they aren't
    // forced through every remaining tab.
    int i = static_cast<int>(_tabs.size()) - 1;
    while (i >= 0 && _tabs.size() > 1) {
        if (_tabs[i]->id == keepID) {
            --i;
            continue;
        }

        const size_t sizeBefore = _tabs.size();
        onTabClose(i);

        // If the close was cancelled (size unchanged), bail out so the
        // user doesn't have to keep clicking Cancel.
        if (_tabs.size() == sizeBefore) {
            break;
        }
        --i;
    }
}

void MultiReplace::onTabCloseAll()
{
    // Walk from back to front. onTabClose refuses to close the last
    // remaining tab, so the loop naturally stops with one tab left.
    int i = static_cast<int>(_tabs.size()) - 1;
    while (i >= 0 && _tabs.size() > 1) {
        const size_t sizeBefore = _tabs.size();
        onTabClose(i);
        if (_tabs.size() == sizeBefore) {
            return;  // user cancelled - leave the rest as-is
        }
        --i;
    }

    // Exactly one tab left. Replace it with a fresh empty default by
    // first creating a new tab (which becomes active) and then closing
    // the old one. This delegates init/cleanup to the existing
    // addNewTab + onTabClose pair, avoiding manual TabState resets.
    if (_tabs.size() != 1) return;

    // An untouched untitled list stays, as Notepad++ keeps an untouched "new 1"
    const TabState& last = *_tabs[0];
    const bool emptyList = (_activeTabIndex == 0) ? _replaceListData.empty() : last.data.empty();
    const bool defaultName = last.name.rfind(LM.get(L"tab_untitled") + L" ", 0) == 0;
    if (last.filePath.empty() && !last.isDirty && emptyList && defaultName) return;

    if (checkForUnsavedChanges(0) == IDCANCEL) return;

    // Mark the surviving tab as "no unsaved changes" so the subsequent
    // onTabClose below does not re-prompt the user. We just asked.
    if (_activeTabIndex == 0) {
        _tabs[0]->originalHash = ListHash::baselineOf(_replaceListData);
    }
    else {
        _tabs[0]->originalHash = ListHash::baselineOf(_tabs[0]->data);
    }

    addNewTab();           // creates new tab at index 1, makes it active
    onTabClose(0);         // closes the old (now non-active) tab at index 0
}

// Find an open tab by file path (case-insensitive); -1 if none.
int MultiReplace::findTabByFilePath(const std::wstring& filePath) const
{
    if (filePath.empty()) return -1;

    // Case-insensitive comparison matches Windows filesystem semantics
    // and protects against the file dialog returning a differently-cased
    // path than what the tab was originally loaded with.
    for (size_t i = 0; i < _tabs.size(); ++i) {
        const std::wstring& tabPath = _tabs[i]->filePath;
        if (tabPath.empty()) continue;
        if (_wcsicmp(tabPath.c_str(), filePath.c_str()) == 0) {
            return static_cast<int>(i);
        }
    }
    return -1;
}

// Standard icons set at creation play the system sound; setting the
// icon after creation shows it silently.
static HRESULT CALLBACK silentInfoIconProc(HWND hwnd, UINT msg, WPARAM, LPARAM, LONG_PTR)
{
    if (msg == TDN_CREATED) {
        SendMessage(hwnd, TDM_UPDATE_ICON, TDIE_ICON_MAIN,
            reinterpret_cast<LPARAM>(TD_INFORMATION_ICON));
    }
    return S_OK;
}

void MultiReplace::onTabToggleOnePass(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    TabState& tab = *_tabs[tabIndex];
    tab.onePass = !tab.onePass;

    // One-time intro on first activation. The toggle does not dirty
    // the tab; snapshot and next list save persist it.
    if (tab.onePass && !CFG.readBool(L"Options", L"OnePassIntroShown", false)) {
        const std::wstring title = LM.get(L"msgbox_title_one_pass_intro");
        const std::wstring body = LM.get(L"msgbox_one_pass_intro_body");
        TASKDIALOGCONFIG tdc = { sizeof(TASKDIALOGCONFIG) };
        tdc.hwndParent = _hSelf;
        tdc.dwFlags = TDF_ALLOW_DIALOG_CANCELLATION | TDF_POSITION_RELATIVE_TO_WINDOW | TDF_SIZE_TO_CONTENT;
        tdc.pszWindowTitle = title.c_str();
        tdc.pszContent = body.c_str();
        tdc.pfCallback = silentInfoIconProc;
        tdc.dwCommonButtons = TDCBF_OK_BUTTON;
        TaskDialogIndirect(&tdc, nullptr, nullptr, nullptr);
        CFG.writeBool(L"Options", L"OnePassIntroShown", true);
        CFG.save(configFilePath());   // at once: with the panel closed at exit the INI is read anew before it is saved
    }
}

void MultiReplace::onTabSave(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    TabState& tab = *_tabs[tabIndex];

    // No path on disk yet -> fall through to Save As..., consistent with
    // N++'s Save behavior on an untitled tab. The menu entry's grayed
    // state already prevents this in normal use, but be defensive in
    // case Save was invoked some other way (e.g. accelerator).
    if (tab.filePath.empty()) {
        onTabSaveAs(tabIndex);
        return;
    }

    const bool isActive = (tabIndex == _activeTabIndex);

    // Active tab: live UI state is authoritative. Capture it before
    // serializing so the settings block matches what the user sees.
    if (isActive) {
        captureStateIntoTab(tab);
    }

    const std::vector<ReplaceItemData>& listToSave = isActive
        ? _replaceListData
        : tab.data;

    if (!saveTabToFile(tab.filePath, listToSave, tab)) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    tab.originalHash = ListHash::baselineOf(listToSave);

    if (isActive) {
        _originalListHash = tab.originalHash;
        // Per-item dirty markers cleared on the live list and mirrored
        // onto stored data, same pattern as onTabSaveAs.
        for (auto& item : _replaceListData) item.isDirty = false;
        for (auto& item : tab.data)        item.isDirty = false;
        InvalidateRect(_replaceListView, nullptr, TRUE);
    }
    else {
        for (auto& item : tab.data) item.isDirty = false;
    }

    // Clear tab-level dirty flag and force tab label refresh to drop
    // the bullet indicator. clearTabDirty + rebuild matches the same
    // sequence used in onTabSaveAs.
    clearTabDirty(tabIndex);
    rebuildTabControl();
}

void MultiReplace::onTabSaveAs(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    // For the active tab, the live data is what the user edits. For
    // non-active tabs, the stored data is authoritative.
    const bool isActive = (tabIndex == _activeTabIndex);

    // For the active tab, capture the live UI state so the settings
    // block we write reflects what the user sees right now.
    if (isActive) {
        captureStateIntoTab(*_tabs[tabIndex]);
    }

    const std::vector<ReplaceItemData>& listToSave = isActive
        ? _replaceListData
        : _tabs[tabIndex]->data;

    std::wstring chosen = promptSaveListToFile(_tabs[tabIndex].get());
    if (chosen.empty()) return;

    if (!saveTabToFile(chosen, listToSave, *_tabs[tabIndex])) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    TabState& tab = *_tabs[tabIndex];
    tab.filePath = chosen;
    tab.originalHash = ListHash::baselineOf(listToSave);

    try {
        std::wstring stem = std::filesystem::path(chosen).stem().wstring();
        if (!stem.empty()) tab.name = stem;
    }
    catch (...) {}

    if (isActive) {
        _listFilePath = chosen;
        _originalListHash = tab.originalHash;
        // Clear per-item dirty markers on the live list - the list is
        // now in sync with the file.
        for (auto& item : _replaceListData) item.isDirty = false;
        // And mirror that onto the captured tab data so a later
        // tab-switch capture doesn't reintroduce stale dirty marks.
        for (auto& item : tab.data)        item.isDirty = false;
        InvalidateRect(_replaceListView, nullptr, TRUE);
    }
    else {
        // Non-active tab: clear per-item dirty markers on the stored
        // data directly. No ListView refresh needed - the user isn't
        // looking at it.
        for (auto& item : tab.data) item.isDirty = false;
    }

    // Tab is now in sync with the new file: clear dirty so the
    // bullet indicator disappears. The explicit rebuildTabControl
    // below ensures the tab label updates even when the tab wasn't
    // dirty (fresh untitled tab saved-as without any edits) and
    // clearTabDirty's fast-path would otherwise skip the rebuild.
    clearTabDirty(tabIndex);
    rebuildTabControl();
}

void MultiReplace::onTabSaveACopy(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    // Save a Copy is Save As without the repoint: write the current
    // content to a chosen file, but leave the tab's identity (path, name,
    // hash, dirty markers) untouched. Handy for backups or a one-off CSV
    // export while the tab keeps working on its .mrl.
    const bool isActive = (tabIndex == _activeTabIndex);

    // Refresh the tab snapshot so an .mrl copy's settings block reflects
    // the live UI. This only updates the in-memory snapshot; it does not
    // repoint the tab.
    if (isActive) {
        captureStateIntoTab(*_tabs[tabIndex]);
    }

    const std::vector<ReplaceItemData>& listToSave = isActive
        ? _replaceListData
        : _tabs[tabIndex]->data;

    std::wstring chosen = promptSaveListToFile(_tabs[tabIndex].get());
    if (chosen.empty()) return;

    if (!saveTabToFile(chosen, listToSave, *_tabs[tabIndex])) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    const wchar_t* savedKey = (resolveFormat(chosen).dialect == CSVListFormat::Dialect::MR)
        ? L"status_saved_items_to_mrl"
        : L"status_saved_items_to_csv";
    showStatusMessage(LM.get(savedKey, { std::to_wstring(listToSave.size()) }), MessageStatus::Success);
}

void MultiReplace::onTabReload(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;
    if (_tabs[tabIndex]->filePath.empty()) return;  // nothing on disk to revert to

    // Reload reverts the list to the last saved file. Run it in the active
    // tab so the live list and undo manager refer to the same tab.
    if (tabIndex != _activeTabIndex) {
        switchToTab(tabIndex);
        tabIndex = _activeTabIndex;
    }
    TabState& tab = *_tabs[tabIndex];

    // Confirm before discarding unsaved edits.
    if (tab.isDirty) {
        std::wstring shortPath = getShortenedFilePath(tab.filePath, 500);
        int r = MessageBox(g_nppData._nppHandle,
            LM.get(L"msgbox_reload_discard_prompt", { shortPath }).c_str(),
            LM.get(L"msgbox_title_reload").c_str(),
            MB_YESNO | MB_ICONWARNING | MB_SETFOREGROUND);
        if (r != IDYES) return;
    }

    // Read the saved file. On failure, leave the list untouched.
    std::vector<ReplaceItemData> fileList;
    try {
        loadListFromFileSilent(tab.filePath, fileList, nullptr);
    }
    catch (const ListLoadException& ex) {
        showStatusMessage(Encoding::utf8ToWString(ex.what()), MessageStatus::Error);
        return;
    }

    // Replace the list with the file content; the tab is now in sync and in its file order.
    _replaceListData = fileList;
    for (auto& item : _replaceListData) item.isDirty = false;
    _columnSortOrder.clear();
    _unsortedOrder.clear();
    updateHeaderSortDirection();
    tab.data = _replaceListData;
    tab.originalHash = ListHash::baselineOf(fileList);
    _originalListHash = tab.originalHash;

    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
    updateHeaderSelection();
    clearTabDirty(tabIndex);
    rebuildTabControl();

    // Reload is a hard reset to disk state, like Notepad++: drop the
    // tab's undo/redo history rather than making the reload undoable.
    URM.clear();
}

void MultiReplace::onTabOpenFileLocation(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;
    const std::wstring& path = _tabs[tabIndex]->filePath;
    if (path.empty()) return;

    std::wstring cmdParam = L"/select,\"" + path + L"\"";
    ShellExecute(nullptr, L"open", L"explorer.exe", cmdParam.c_str(), nullptr, SW_SHOWNORMAL);
}

void MultiReplace::onTabApplyLayoutToAll(int sourceTabIndex)
{
    if (sourceTabIndex < 0 || sourceTabIndex >= static_cast<int>(_tabs.size())) return;
    if (_tabs.size() < 2) return;

    // If the source is the active tab, sync live ListView state into
    // its TabState first so the captured widths reflect what the user
    // actually sees on screen, not the last-saved state.
    if (sourceTabIndex == _activeTabIndex) {
        captureStateIntoTab(*_tabs[sourceTabIndex]);
    }

    const TabState& src = *_tabs[sourceTabIndex];
    int targetCount = 0;

    for (size_t i = 0; i < _tabs.size(); ++i) {
        if (static_cast<int>(i) == sourceTabIndex) continue;
        copyLayoutFields(src, *_tabs[i]);
        // Stored widths now match the source layout for the current
        // panel size, so no relayout is needed on next activation.
        _tabs[i]->needsRelayout = false;
        ++targetCount;
    }

    // If the source was an inactive tab, the active tab is among the
    // targets and its globals need to be updated and the ListView
    // rebuilt so the user sees the new layout immediately.
    if (sourceTabIndex != _activeTabIndex && _replaceListView) {
        const TabState& activeTab = *_tabs[_activeTabIndex];
        _findCountColumnWidth = activeTab.findCountWidth;
        _replaceCountColumnWidth = activeTab.replaceCountWidth;
        _findColumnWidth = activeTab.findWidth;
        _replaceColumnWidth = activeTab.replaceWidth;
        _commentsColumnWidth = activeTab.commentsWidth;
        _isFindCountVisible = activeTab.findCountVisible;
        _isReplaceCountVisible = activeTab.replaceCountVisible;
        _isCommentsColumnVisible = activeTab.commentsVisible;
        _isTimestampColumnVisible = activeTab.timestampVisible;
        _isDeleteButtonVisible = activeTab.deleteButtonVisible;
        _findColumnLockedEnabled = activeTab.findLocked;
        _replaceColumnLockedEnabled = activeTab.replaceLocked;
        _commentsColumnLockedEnabled = activeTab.commentsLocked;
        _columnOrder = activeTab.columnOrder;

        // Suppress live-width sync; the globals now hold the source
        // layout but the live ListView still shows the old one until
        // the rebuild below.
        SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);
        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(WidthMode::UseStored);
        ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
        SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
        InvalidateRect(_replaceListView, nullptr, TRUE);
        updateHeaderSelection();
    }

    showStatusMessage(
        LM.get(L"status_layout_applied_to_tabs",
            { std::to_wstring(targetCount) }),
        MessageStatus::Success);
}

void MultiReplace::beginInlineTabRename(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    // Commit any pending inline edit first - covers the case where the
    // user starts a rename on a different tab while one is still open.
    if (_hTabRenameEdit) {
        commitInlineTabRename();
    }

    // Saved tabs are renamed on disk via Save-As + delete; only untitled
    // drafts get the lightweight inline edit.
    if (!_tabs[tabIndex]->filePath.empty()) {
        renameTabFile(tabIndex);
        return;
    }

    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (!hTab) return;

    // The edit covers the tab, so all of the tab has to be in view
    ensureTabVisible(tabIndex);

    RECT rc = {};
    if (!TabCtrl_GetItemRect(hTab, tabIndex, &rc)) return;

    // Map tab-local coords to the panel client area so the edit
    // control sits exactly over the tab.
    POINT tl = { rc.left, rc.top };
    POINT br = { rc.right, rc.bottom };
    MapWindowPoints(hTab, _hSelf, &tl, 1);
    MapWindowPoints(hTab, _hSelf, &br, 1);

    _tabRenameIndex = tabIndex;

    const std::wstring& current = _tabs[tabIndex]->name;

    _hTabRenameEdit = CreateWindowExW(
        WS_EX_CLIENTEDGE,
        L"EDIT", current.c_str(),
        WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL,
        tl.x, tl.y, br.x - tl.x, br.y - tl.y,
        _hSelf, nullptr,
        (HINSTANCE)GetWindowLongPtr(_hSelf, GWLP_HINSTANCE), nullptr);

    if (!_hTabRenameEdit) {
        _tabRenameIndex = -1;
        return;
    }

    // Keep the edit on top of the tab control in the Z-order so it is
    // not covered when the tab control repaints itself.
    SetWindowPos(_hTabRenameEdit, HWND_TOP, 0, 0, 0, 0,
        SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);

    // Apply the panel font so the edit looks consistent.
    HFONT hFont = reinterpret_cast<HFONT>(SendMessage(hTab, WM_GETFONT, 0, 0));
    if (hFont) SendMessage(_hTabRenameEdit, WM_SETFONT, reinterpret_cast<WPARAM>(hFont), TRUE);

    // Subclass so Enter / Escape / focus-lost end the edit cleanly.
    SetWindowSubclass(_hTabRenameEdit, &MultiReplace::tabRenameEditProc, 1,
        reinterpret_cast<DWORD_PTR>(this));

    SendMessage(_hTabRenameEdit, EM_SETSEL, 0, -1);
    SetFocus(_hTabRenameEdit);

    // Mouse hook catches clicks outside the edit control to commit
    // or cancel. WM_KILLFOCUS alone is unreliable: list view body and
    // sibling controls don't steal focus.
    _tabRenameHookOwner = this;
    _hTabRenameMouseHook = SetWindowsHookEx(
        WH_MOUSE, &MultiReplace::tabRenameMouseHookProc,
        nullptr, GetCurrentThreadId());
}

void MultiReplace::commitInlineTabRename()
{
    if (!_hTabRenameEdit) return;

    if (_hTabRenameMouseHook) {
        UnhookWindowsHookEx(_hTabRenameMouseHook);
        _hTabRenameMouseHook = nullptr;
        _tabRenameHookOwner = nullptr;
    }

    wchar_t buf[512] = {};
    GetWindowTextW(_hTabRenameEdit, buf, 512);
    std::wstring newName = buf;
    // A pasted tab or line break would break the label and the dropdown entry
    std::replace_if(newName.begin(), newName.end(), [](wchar_t c) { return c < L' '; }, L' ');

    int idx = _tabRenameIndex;

    // Tear down the edit first so focus/paint stays clean.
    DestroyWindow(_hTabRenameEdit);
    _hTabRenameEdit = nullptr;
    _tabRenameIndex = -1;

    if (idx < 0 || idx >= static_cast<int>(_tabs.size())) return;

    // Empty name is rejected silently - keep the old name. File-backed
    // tabs are routed through renameTabFile and never reach this point,
    // so this only ever updates an untitled tab's draft label.
    if (!newName.empty() && newName != _tabs[idx]->name) {
        _tabs[idx]->name = newName;
        refreshTabLabels(idx, idx);
        ensureTabVisible(idx);
    }
}

void MultiReplace::cancelInlineTabRename()
{
    if (!_hTabRenameEdit) return;

    if (_hTabRenameMouseHook) {
        UnhookWindowsHookEx(_hTabRenameMouseHook);
        _hTabRenameMouseHook = nullptr;
        _tabRenameHookOwner = nullptr;
    }

    DestroyWindow(_hTabRenameEdit);
    _hTabRenameEdit = nullptr;
    _tabRenameIndex = -1;
}

// File-backed tabs rename on disk via Save-As + delete (mrl or csv).
void MultiReplace::renameTabFile(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;

    TabState& tab = *_tabs[tabIndex];
    if (tab.filePath.empty()) return;  // safety - inline path handles untitled

    if (_hwndEdit) {
        closeEditField(true);
    }

    const bool isActive = (tabIndex == _activeTabIndex);
    if (isActive) {
        captureStateIntoTab(tab);
    }

    const std::wstring oldPath = tab.filePath;
    const bool oldIsCSV = (lowerExtension(oldPath) == L"csv");

    FileDialogUtil::Params dlg;
    dlg.owner = _hSelf;
    dlg.title = LM.get(L"panel_save_list");
    dlg.filters = {
        { LM.get(L"filetype_mrl"),       L"*.mrl" },
        { LM.get(L"filetype_csv_excel"), L"*.csv" }
    };
    dlg.defaultPath = oldPath;
    dlg.initialFilterIndex = oldIsCSV ? 1 : 0;
    dlg.defaultExtension = oldIsCSV ? std::wstring(L"csv") : std::wstring(L"mrl");
    dlg.pathMustExist = true;

    FileDialogUtil::Result picked = FileDialogUtil::showSave(dlg);
    if (!picked.ok) return;

    std::wstring chosen = applyExtensionForFilter(picked.path, picked.filterIndex + 1);
    if (_wcsicmp(chosen.c_str(), oldPath.c_str()) == 0) return;  // no change

    // Overwrite-confirm against the final path (after extension swap).
    std::error_code ecExists;
    if (std::filesystem::exists(chosen, ecExists)) {
        std::wstring shortPath = getShortenedFilePath(chosen, 500);
        int answer = MessageBox(g_nppData._nppHandle,
            LM.get(L"msgbox_confirm_overwrite_file", { shortPath }).c_str(),
            LM.get(L"msgbox_title_confirm").c_str(),
            MB_ICONWARNING | MB_YESNO);
        if (answer != IDYES) return;
    }

    const std::vector<ReplaceItemData>& listToSave = isActive ? _replaceListData : tab.data;

    if (!saveTabToFile(chosen, listToSave, tab)) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    // Save succeeded; only now is it safe to drop the old file.
    std::error_code ec;
    std::filesystem::remove(oldPath, ec);

    tab.filePath = chosen;
    tab.originalHash = ListHash::baselineOf(listToSave);
    for (auto& item : tab.data) item.isDirty = false;

    try {
        std::wstring stem = std::filesystem::path(chosen).stem().wstring();
        if (!stem.empty()) tab.name = stem;
    }
    catch (...) {}

    if (isActive) {
        _listFilePath = chosen;
        _originalListHash = tab.originalHash;
        for (auto& item : _replaceListData) item.isDirty = false;
        InvalidateRect(_replaceListView, nullptr, TRUE);
    }

    clearTabDirty(tabIndex);
    rebuildTabControl();
}

LRESULT CALLBACK MultiReplace::tabRenameEditProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp,
    UINT_PTR uIDSubclass, DWORD_PTR dwRefData)
{
    MultiReplace* self = reinterpret_cast<MultiReplace*>(dwRefData);
    if (!self) return DefSubclassProc(hwnd, msg, wp, lp);

    switch (msg) {
    case WM_KEYDOWN:
        if (wp == VK_RETURN) {
            PostMessage(self->_hSelf, WM_TAB_RENAME_COMMIT, 0, 0);
            return 0;
        }
        if (wp == VK_ESCAPE) {
            PostMessage(self->_hSelf, WM_TAB_RENAME_CANCEL, 0, 0);
            return 0;
        }
        break;

    case WM_KILLFOCUS:
        // Focus loss commits. We post the commit so that DestroyWindow
        // runs after the current message dispatch unwinds, otherwise
        // the edit would be destroyed inside its own WM_KILLFOCUS and
        // Windows leaves repaint state inconsistent.
        PostMessage(self->_hSelf, WM_TAB_RENAME_COMMIT, 0, 0);
        break;  // still let the edit handle the focus change

    case WM_GETDLGCODE:
        // Ask for Enter and Escape on top of whatever the default edit
        // control wants. Returning only DLGC_WANTALLKEYS would strip
        // useful defaults like arrow-key handling.
        return DefSubclassProc(hwnd, msg, wp, lp) | DLGC_WANTALLKEYS | DLGC_WANTCHARS;

    case WM_NCDESTROY:
        RemoveWindowSubclass(hwnd, &MultiReplace::tabRenameEditProc, uIDSubclass);
        break;
    }

    return DefSubclassProc(hwnd, msg, wp, lp);
}

LRESULT CALLBACK MultiReplace::tabControlSubclassProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp,
    UINT_PTR uIDSubclass, DWORD_PTR dwRefData)
{
    MultiReplace* self = reinterpret_cast<MultiReplace*>(dwRefData);
    if (!self) return DefSubclassProc(hwnd, msg, wp, lp);

    switch (msg) {
    case WM_LBUTTONDBLCLK: {
        TCHITTESTINFO hti = {};
        hti.pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        if (TabCtrl_HitTest(hwnd, &hti) >= 0) {
            // The first click activated the tab meant, even if showing it moved the strip
            self->beginInlineTabRename(self->_activeTabIndex);
            return 0;
        }
        break;
    }

    case WM_LBUTTONDOWN: {
        // Cancel an in-progress rename first so the user doesn't end
        // up reorder-dragging while an edit is open over the tab.
        if (self->_hTabRenameEdit) {
            self->commitInlineTabRename();
        }

        TCHITTESTINFO hti = {};
        hti.pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };
        const int idx = TabCtrl_HitTest(hwnd, &hti);
        const int firstBefore = self->_tabFirstVisible;

        // The default handling selects the tab and sends TCN_SELCHANGE; a cut tab then shows completely
        const LRESULT result = DefSubclassProc(hwnd, msg, wp, lp);
        if (idx < 0) return result;
        self->ensureTabVisible(idx);

        // Showing the tab moved the strip away from the cursor, so this press starts no drag
        if (self->_tabFirstVisible == firstBefore) {
            self->_tabDragSourceIdx = idx;
            self->_tabDragStartPt = hti.pt;
            self->_tabDragActive = false;   // becomes true after threshold
            SetCapture(hwnd);
        }
        return result;
    }

    case WM_MOUSEMOVE: {
        if (!(wp & MK_LBUTTON) || self->_tabDragSourceIdx < 0) break;

        POINT pt = { GET_X_LPARAM(lp), GET_Y_LPARAM(lp) };

        // Activate drag mode once the mouse has moved far enough from
        // the initial press, using the Windows standard drag threshold.
        if (!self->_tabDragActive) {
            int dx = abs(pt.x - self->_tabDragStartPt.x);
            int dy = abs(pt.y - self->_tabDragStartPt.y);
            int thX = GetSystemMetrics(SM_CXDRAG);
            int thY = GetSystemMetrics(SM_CYDRAG);
            if (dx > thX || dy > thY) {
                self->_tabDragActive = true;
            }
            else {
                break;
            }
        }

        // Midpoint-based swap to avoid flicker. A naive "swap with
        // whatever the mouse is over" rule oscillates when tabs have
        // different widths: after a swap the cursor still hovers the
        // neighbor's new position, triggering an immediate swap back.
        // Swap only once the cursor crosses the neighbor's center.
        const int src = self->_tabDragSourceIdx;
        const int n = static_cast<int>(self->_tabs.size());

        // Try right neighbor first.
        if (src + 1 < n) {
            RECT rcR = {};
            if (TabCtrl_GetItemRect(hwnd, src + 1, &rcR)) {
                int midX = (rcR.left + rcR.right) / 2;
                if (pt.x > midX) {
                    self->moveTab(src, src + 1);
                    self->_tabDragSourceIdx = src + 1;
                    break;
                }
            }
        }
        // Then left neighbor.
        if (src - 1 >= 0) {
            RECT rcL = {};
            if (TabCtrl_GetItemRect(hwnd, src - 1, &rcL)) {
                int midX = (rcL.left + rcL.right) / 2;
                if (pt.x < midX) {
                    self->moveTab(src, src - 1);
                    self->_tabDragSourceIdx = src - 1;
                    break;
                }
            }
        }
        break;
    }

    case WM_LBUTTONUP: {
        if (GetCapture() == hwnd) ReleaseCapture();
        self->_tabDragActive = false;
        self->_tabDragSourceIdx = -1;
        break;
    }

    case WM_CAPTURECHANGED: {
        // Capture can be stolen (alt-tab, menu, modal). Clean up.
        self->_tabDragActive = false;
        self->_tabDragSourceIdx = -1;
        break;
    }

    case WM_SETCURSOR: {
        if (self->_tabDragActive) {
            SetCursor(LoadCursor(nullptr, IDC_SIZEWE));
            return TRUE;
        }
        break;
    }

    case WM_NCDESTROY:
        RemoveWindowSubclass(hwnd, &MultiReplace::tabControlSubclassProc, uIDSubclass);
        break;
    }

    return DefSubclassProc(hwnd, msg, wp, lp);
}

LRESULT CALLBACK MultiReplace::tabRenameMouseHookProc(int code, WPARAM wp, LPARAM lp)
{
    MultiReplace* owner = _tabRenameHookOwner;

    if (code == HC_ACTION && owner && owner->_hTabRenameEdit) {
        // React only to button-down messages. Button-up or move would
        // fire far too often and risk premature commits.
        if (wp == WM_LBUTTONDOWN || wp == WM_RBUTTONDOWN ||
            wp == WM_MBUTTONDOWN || wp == WM_NCLBUTTONDOWN ||
            wp == WM_NCRBUTTONDOWN || wp == WM_NCMBUTTONDOWN)
        {
            MOUSEHOOKSTRUCT* mh = reinterpret_cast<MOUSEHOOKSTRUCT*>(lp);
            if (mh) {
                // If the click is NOT on the edit control itself, commit.
                if (mh->hwnd != owner->_hTabRenameEdit) {
                    PostMessage(owner->_hSelf, WM_TAB_RENAME_COMMIT, 0, 0);
                }
            }
        }
    }

    return CallNextHookEx(nullptr, code, wp, lp);
}
