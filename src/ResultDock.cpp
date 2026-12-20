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

#include "PluginDefinition.h"
#include "Notepad_plus_msgs.h"
#include <windows.h>
#include "Scintilla.h"
#include "StringUtils.h"
#include "StaticDialog/resource.h"
#include "StaticDialog/Docking.h"
#include "StaticDialog/DockingDlgInterface.h"
#include "ResultDock.h"
#include "HitNavigation.h"
#include "EditorIndicators.h"
#include "NppStyleKit.h"
#include "ImageData.h"
#include "LanguageManager.h"
#include <algorithm>
#include <cmath>
#include <string>
#include <utility>
#include <commctrl.h>
#include <functional>
#include "Encoding.h"
#include <unordered_set>
#include <sstream>
#include <windowsx.h> 

extern NppData g_nppData;

namespace {
    LanguageManager& LM = LanguageManager::instance();

    // Case-insensitive UTF-8 path comparison (Windows paths are case-insensitive)
    inline bool pathsEqualUTF8(const std::string& a, const std::string& b) {
        return _stricmp(a.c_str(), b.c_str()) == 0;
    }

    // Jump deferred past Notepad++'s view restore after a tab switch (see switchAndJump)
    struct PendingJump {
        bool active = false;
        std::wstring path;          // document the jump belongs to
        ResultDock::Hit hit;
        bool focusEditor = true;
    };

    static PendingJump g_pending;
    static const UINT TIMER_ID = 1001;

    // F4 or Shift+F4 typed in the dock, retargeted by keyHookProc; wParam 1 steps forward. 0 when unavailable
    static UINT stepMessage()
    {
        static const UINT msg = ::RegisterWindowMessageW(L"MultiReplace.ResultDock.Step");
        return msg;
    }

    // Editor view Notepad++ currently works in
    static HWND activeEditor()
    {
        int view = 0;
        ::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTSCINTILLA, 0, reinterpret_cast<LPARAM>(&view));
        return (view == 0) ? g_nppData._scintillaMainHandle : g_nppData._scintillaSecondHandle;
    }

    // A line of the dock with its line end, as it stands there: a found line may hold NUL characters
    template <typename Send>
    static std::string lineBytes(const Send& send, int line)
    {
        std::string text(static_cast<size_t>(send(SCI_LINELENGTH, static_cast<uptr_t>(line), 0)), '\0');
        send(SCI_GETLINE, static_cast<uptr_t>(line), reinterpret_cast<sptr_t>(text.data()));
        return text;
    }

    // A dock line as HitNavigation sees it: where its matches are shown and where its text ends
    static HitNavigation::Line navLine(HWND hSci, const ResultDock::Hit& hit)
    {
        HitNavigation::Line line;
        line.matches.reserve(hit.matches.size());
        for (const ResultDock::RowMatch& m : hit.matches)
            line.matches.push_back({ m.dispStart, m.dispLen });
        const LRESULT dockLine = ::SendMessage(hSci, SCI_LINEFROMPOSITION, hit.displayLineStart, 0);
        line.textEnd = static_cast<int>(::SendMessage(hSci, SCI_GETLINEENDPOSITION, dockLine, 0) - hit.displayLineStart);
        return line;
    }

    static constexpr uint32_t argb(BYTE a, COLORREF c)
    {
        return (uint32_t(a) << 24) |
            (uint32_t(GetRValue(c)) << 16) |
            (uint32_t(GetGValue(c)) << 8) |
            uint32_t(GetBValue(c));
    }
}

// --------------- Singleton & API methods ------------------

ResultDock& ResultDock::instance()
{
    // g_hInst is set in pluginInit()
    extern HINSTANCE g_hInst;
    static ResultDock s{ g_hInst };
    return s;
}

void ResultDock::ensureCreated(const NppData& npp)
{
    // Create the dock if it doesn't exist yet (but don't show it)
    if (!_hSci)
        create(npp);
}

void ResultDock::ensureCreatedAndVisible(const NppData& npp)
{
    // 1) first-time creation
    if (!_hSci)                // _hSci is initialized in create()
        create(npp);
    else
        applyEditorDisplay();  // Notepad++'s Preferences change it without notifying plugins

    // 2) show – MUST use the client handle!
    if (_hSci) {
        ::SendMessage(npp._nppHandle, NPPM_DMMSHOW, 0, reinterpret_cast<LPARAM>(_hSci));
    }
}

void ResultDock::hide(const NppData& npp)
{
    if (_hSci) {
        ::SendMessage(npp._nppHandle, NPPM_DMMHIDE, 0, reinterpret_cast<LPARAM>(_hSci));

        // Force editor to repaint the area where dock was
        ::InvalidateRect(npp._scintillaMainHandle, nullptr, TRUE);
        ::InvalidateRect(npp._scintillaSecondHandle, nullptr, TRUE);
        ::UpdateWindow(npp._nppHandle);
    }
}

bool ResultDock::hasHitsForFile(const std::string& fullPathUTF8) const
{
    for (const auto& hit : _hits) {
        if (pathsEqualUTF8(hit.fullPathUTF8, fullPathUTF8))
            return true;
    }
    return false;
}

void ResultDock::clear()
{
    // ----- Data structures -------------------------------------------------
    _hits.clear();
    _lineStartToHitIndex.clear();
    _shownStop = {};

    _slotToColor.clear();

    if (!_hSci)
        return;

    // ----- Reset Scintilla buffer completely --------------------------
    send(SCI_SETREADONLY, FALSE);
    send(SCI_CLEARALL);                                      // Text & styles
    send(SCI_SETREADONLY, TRUE);

    // remove all folding levels → BASE
    const int lineCount = static_cast<int>(send(SCI_GETLINECOUNT));
    for (int l = 0; l < lineCount; ++l)
        send(SCI_SETFOLDLEVEL, l, SC_FOLDLEVELBASE);;

    // Clear per-entry background color indicators
    for (int i = 0; i < MAX_ENTRY_COLORS; ++i) {
        send(SCI_SETINDICATORCURRENT, INDIC_ENTRY_BG_BASE + i);
        send(SCI_INDICATORCLEARRANGE, 0, send(SCI_GETLENGTH));
    }

    // reset caret/scroll position
    send(SCI_GOTOPOS, 0);
    send(SCI_SETFIRSTVISIBLELINE, 0);

    // ----- Rebuild Styles & Folding -----------------------------------
    rebuildFolding();
    applyStyling();

    ::RedrawWindow(_hSci, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_ALLCHILDREN);
}

bool ResultDock::hasContentBeyondIndent(HWND hSci, int line)
{
    int lineEnd = static_cast<int>(::SendMessage(hSci, SCI_GETLINEENDPOSITION, line, 0));
    int indentPos = static_cast<int>(::SendMessage(hSci, SCI_GETLINEINDENTPOSITION, line, 0));

    return indentPos < lineEnd; // true if there is content after indentation
}

void ResultDock::rebuildFolding()
{
    if (!_hSci) return;

    const int lineCount = static_cast<int>(send(SCI_GETLINECOUNT));
    if (lineCount <= 0) return;

    // Ensure folding is enabled; harmless if already set
    send(SCI_SETPROPERTY, reinterpret_cast<uptr_t>("fold"), reinterpret_cast<sptr_t>("1"));
    send(SCI_SETPROPERTY, reinterpret_cast<uptr_t>("fold.compact"), reinterpret_cast<sptr_t>("1"));

    const int BASE = SC_FOLDLEVELBASE;

    // Cache indent thresholds and level constants locally to avoid array lookups in the loop
    const int IND_SEARCH = INDENT_SPACES[(int)LineLevel::SearchHdr];
    const int IND_FILE = INDENT_SPACES[(int)LineLevel::FileHdr];
    const int IND_CRIT = INDENT_SPACES[(int)LineLevel::CritHdr];
    const int IND_HIT = INDENT_SPACES[(int)LineLevel::HitLine];

    auto calcLevel = [&](int indent, bool& isHeader) -> int {
        // 1) Headers: exact indent match for clear detection
        if (indent == IND_SEARCH) { isHeader = true;  return BASE + (int)LineLevel::SearchHdr; }
        if (indent == IND_FILE) { isHeader = true;  return BASE + (int)LineLevel::FileHdr; }
        if (indent == IND_CRIT) { isHeader = true;  return BASE + (int)LineLevel::CritHdr; }

        // 2) Non-headers: bucket depth by >= thresholds (restores fine depth levels)
        isHeader = false;
        if (indent >= IND_HIT)    return BASE + (int)LineLevel::HitLine;
        if (indent >= IND_CRIT)   return BASE + (int)LineLevel::CritHdr;
        if (indent >= IND_FILE)   return BASE + (int)LineLevel::FileHdr;
        return BASE + 1; // minimal content depth
        };

    // Batch update to minimize repaints during rebuild
    ::SendMessage(_hSci, WM_SETREDRAW, FALSE, 0);

    for (int l = 0; l < lineCount; ++l)
    {
        const int lineLen = static_cast<int>(send(SCI_LINELENGTH, l));

        // True blank or whitespace-only → BASE (non-foldable)
        if (lineLen == 0 || !hasContentBeyondIndent(_hSci, l)) {
            const int cur = static_cast<int>(send(SCI_GETFOLDLEVEL, l));
            if (cur != BASE) send(SCI_SETFOLDLEVEL, l, BASE);
            continue;
        }

        const int indent = static_cast<int>(send(SCI_GETLINEINDENTATION, l));
        bool isHdr = false;
        const int level = calcLevel(indent, isHdr);
        const int target = isHdr ? (level | SC_FOLDLEVELHEADERFLAG) : level;

        // Only set if value changed to reduce unnecessary messages
        const int cur = static_cast<int>(send(SCI_GETFOLDLEVEL, l));
        if (cur != target) {
            send(SCI_SETFOLDLEVEL, l, target);
        }
    }

    ::SendMessage(_hSci, WM_SETREDRAW, TRUE, 0);
}

void ResultDock::applyStyling() const
{
    if (!_hSci) return;

    // 1) Clear dynamic entry indicators (Range 0 to MAX_ENTRY_COLORS)
    for (int i = 0; i < MAX_ENTRY_COLORS; ++i) {
        send(SCI_SETINDICATORCURRENT, INDIC_ENTRY_BG_BASE + i);
        send(SCI_INDICATORCLEARRANGE, 0, send(SCI_GETLENGTH));
    }

    // 2) Configure Dynamic Indicators based on _slotToColor map
    if (_perEntryColorsEnabled) {
        // Configure only slots that are actually used
        const EditorPalette::Theme theme = contentTheme();
        for (const auto& [slotIdx, rgbColor] : _slotToColor)
            styleEntryIndicator(slotIdx, static_cast<COLORREF>(rgbColor), theme);
    }

    // 3) Styles of the whole text: headers, line numbers, matches
    const Sci_Position length = send(SCI_GETLENGTH);
    const char* text = reinterpret_cast<const char*>(send(SCI_GETCHARACTERPOINTER));
    if (text && length > 0)
        applyStylingRange(0, std::string_view(text, static_cast<size_t>(length)), _hits);
    markAllStyled();
}
void ResultDock::onThemeChanged() {
    applyTheme();
    applyEditorDisplay();
    updateTabIcon();
}

void ResultDock::updateTabIcon() {
    if (!_hSci) return;

    const bool darkMode = (::SendMessage(g_nppData._nppHandle, NPPM_ISDARKMODEENABLED, 0, 0) != 0);

    UINT dpi = 96;
    if (HDC hdc = ::GetDC(g_nppData._nppHandle)) {
        dpi = ::GetDeviceCaps(hdc, LOGPIXELSX);
        ::ReleaseDC(g_nppData._nppHandle, hdc);
    }

    // Cache icons to avoid recreation and memory leaks
    static HICON cachedTabIconLight = nullptr;
    static HICON cachedTabIconDark = nullptr;
    static UINT cachedDPI = 0;

    // Recreate icons only if DPI changed
    if (dpi != cachedDPI) {
        if (cachedTabIconLight) ::DestroyIcon(cachedTabIconLight);
        if (cachedTabIconDark) ::DestroyIcon(cachedTabIconDark);
        cachedTabIconLight = createIconFromImageData(gimp_image_tab_light, dpi);
        cachedTabIconDark = createIconFromImageData(gimp_image_tab_dark, dpi);
        cachedDPI = dpi;
    }

    HICON hNewIcon = darkMode ? cachedTabIconDark : cachedTabIconLight;
    if (!hNewIcon) return;

    // Update our local copy
    _dockData.hIconTab = hNewIcon;

    // Find the docking container and its tab control
    HWND hParent = ::GetParent(_hSci);
    while (hParent) {
        HWND hTab = ::FindWindowEx(hParent, NULL, WC_TABCONTROL, NULL);
        if (hTab) {
            int tabCount = static_cast<int>(::SendMessage(hTab, TCM_GETITEMCOUNT, 0, 0));
            for (int i = 0; i < tabCount; ++i) {
                TCITEM tcItem = {};
                tcItem.mask = TCIF_PARAM;
                if (::SendMessage(hTab, TCM_GETITEM, i, reinterpret_cast<LPARAM>(&tcItem)) && tcItem.lParam) {
                    tTbData* pTbData = reinterpret_cast<tTbData*>(tcItem.lParam);
                    if (pTbData->hClient == _hSci) {
                        pTbData->hIconTab = hNewIcon;
                        ::InvalidateRect(hTab, NULL, TRUE);
                        return;
                    }
                }
            }
        }
        hParent = ::GetParent(hParent);
    }
}

// ------------------- Search Block API ---------------------

// -----------------------------------------------------------
//  1. open a new block
// -----------------------------------------------------------
void ResultDock::startSearchBlock(const std::wstring& header, bool groupView, bool purge)
{
    if (purge) {
        clear();
        _slotToColor.clear();
    }

    _pendingText.clear();
    _pendingHits.clear();
    _groupViewPending = groupView;
    _blockOpen = true;

    // Intro line for the search header; hit/file numbers are patched in closeSearchBlock().
    _pendingText = getIndentStringU8(LineLevel::SearchHdr);
    _pendingText += Encoding::wstringToUTF8(header);
    _pendingText += "\r\n";
}

// -----------------------------------------------------------
//  2. append results for ONE file (can be called many times)
// -----------------------------------------------------------
void ResultDock::appendFileBlock(FileMap& fm, const SciSendFn& sciSend)
{
    if (!_blockOpen) return;

    std::string  partText;
    std::vector<Hit> partHits;

    // build WITHOUT another search header
    buildListText(fm, _groupViewPending, L"", sciSend, partText, partHits);

    shiftHits(partHits, _pendingText.size());      // adjust offsets

    _pendingText += partText;

    _pendingHits.insert(_pendingHits.end(),
        std::make_move_iterator(partHits.begin()),
        std::make_move_iterator(partHits.end()));
}

// -----------------------------------------------------------
//  3. finalise header, insert block, restyle
// -----------------------------------------------------------
void ResultDock::closeSearchBlock(int totalHits, int totalFiles, const std::wstring& scanSuffix)
{
    if (!_blockOpen) return;

    // Replace placeholders in the pending header line ONLY (first line)
    const std::string hitsStr = Encoding::wstringToUTF8(StringUtils::formatNumber(static_cast<size_t>(totalHits)));
    const std::string filesStr = Encoding::wstringToUTF8(StringUtils::formatNumber(static_cast<size_t>(totalFiles)));

    // Limit search to the first header line to avoid matching digits in
    // user search patterns or file content that follows
    const size_t headerEnd = _pendingText.find("\r\n");
    const size_t searchLimit = (headerEnd != std::string::npos) ? headerEnd : _pendingText.size();

    // Search backwards from the end of the header to find the placeholder numbers
    // which are always the last two number sequences before the closing parenthesis.
    // Pattern: "... (0 hits in 0 files)\r\n"
    //                ^hits       ^files
    // Note: digits '0'..'9' are ASCII (single-byte in UTF-8), and UTF-8 continuation
    // bytes never fall into that range, so byte-wise scanning is safe even when the
    // header contains non-ASCII translations.
    size_t p2End = std::string::npos;
    size_t p2Start = std::string::npos;
    {
        size_t pos = searchLimit;
        while (pos > 0) {
            --pos;
            const unsigned char c = static_cast<unsigned char>(_pendingText[pos]);
            if (c >= '0' && c <= '9') {
                p2End = pos + 1;
                while (pos > 0) {
                    const unsigned char p = static_cast<unsigned char>(_pendingText[pos - 1]);
                    if (p < '0' || p > '9') break;
                    --pos;
                }
                p2Start = pos;
                break;
            }
        }
    }

    // Find second-to-last digit sequence (hits count)
    size_t p1Start = std::string::npos;
    size_t p1End = std::string::npos;
    if (p2Start != std::string::npos && p2Start > 0) {
        size_t pos = p2Start;
        while (pos > 0) {
            --pos;
            const unsigned char c = static_cast<unsigned char>(_pendingText[pos]);
            if (c >= '0' && c <= '9') {
                p1End = pos + 1;
                while (pos > 0) {
                    const unsigned char p = static_cast<unsigned char>(_pendingText[pos - 1]);
                    if (p < '0' || p > '9') break;
                    --pos;
                }
                p1Start = pos;
                break;
            }
        }
    }

    // Replace files count first (higher position), then hits count.
    // delta tracked from replace lengths - no re-conversion of the buffer.
    ptrdiff_t deltaBytes = 0;
    if (p2Start != std::string::npos) {
        const ptrdiff_t oldLen = static_cast<ptrdiff_t>(p2End - p2Start);
        const ptrdiff_t newLen = static_cast<ptrdiff_t>(filesStr.size());
        _pendingText.replace(p2Start, p2End - p2Start, filesStr);
        deltaBytes += (newLen - oldLen);
    }
    if (p1Start != std::string::npos) {
        const ptrdiff_t oldLen = static_cast<ptrdiff_t>(p1End - p1Start);
        const ptrdiff_t newLen = static_cast<ptrdiff_t>(hitsStr.size());
        _pendingText.replace(p1Start, p1End - p1Start, hitsStr);
        deltaBytes += (newLen - oldLen);
    }

    // Append scan statistics AFTER the digit patching so the placeholder
    // scan above never picks up numbers from the suffix.
    if (!scanSuffix.empty()) {
        const std::string sufU8 = Encoding::wstringToUTF8(scanSuffix);
        const size_t hdrEnd = _pendingText.find("\r\n");
        const size_t insertAt = (hdrEnd != std::string::npos) ? hdrEnd : _pendingText.size();
        _pendingText.insert(insertAt, sufU8);
        deltaBytes += static_cast<ptrdiff_t>(sufU8.size());
    }

    // Adjust hit offsets if the patched header changed length.
    if (deltaBytes != 0) {
        for (auto& h : _pendingHits)
            h.displayLineStart += static_cast<int>(deltaBytes);
    }

    // Prepend the whole block (with a blank separator line between searches)
    prependBlock(_pendingText, _pendingHits);

    _blockOpen = false;

    ::RedrawWindow(_hSci, nullptr, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_ALLCHILDREN);
}

// ---------------- Construction & Core State ---------------

ResultDock::ResultDock(HINSTANCE hInst)
    : _hInst(hInst)      // member-initialiser-list
    , _hSci(nullptr)
    , _hDock(nullptr)
{
    // no further code needed here – everything else happens in create()
}

// The characters of Notepad++'s View > Show Symbol options, as UTF-8: Show Non-Printing Characters,
// then Show Control Characters & Unicode EOL; the empty key stands for NUL
static constexpr const char* SYMBOL_CHARS[] = {
    "\xC2\xA0", "\xC2\xAD", "\xD8\x9C", "\xDC\x8F", "\xE1\x9A\x80", "\xE1\xA0\x8E",
    "\xE2\x80\x80", "\xE2\x80\x81", "\xE2\x80\x82", "\xE2\x80\x83", "\xE2\x80\x84", "\xE2\x80\x85",
    "\xE2\x80\x86", "\xE2\x80\x87", "\xE2\x80\x88", "\xE2\x80\x89", "\xE2\x80\x8A", "\xE2\x80\x8B",
    "\xE2\x80\x8C", "\xE2\x80\x8D", "\xE2\x80\x8E", "\xE2\x80\x8F", "\xE2\x80\xAA", "\xE2\x80\xAB",
    "\xE2\x80\xAC", "\xE2\x80\xAD", "\xE2\x80\xAE", "\xE2\x80\xAF", "\xE2\x81\x9F", "\xE2\x81\xA0",
    "\xE2\x81\xA1", "\xE2\x81\xA2", "\xE2\x81\xA3", "\xE2\x81\xA4", "\xE2\x81\xA6", "\xE2\x81\xA7",
    "\xE2\x81\xA8", "\xE2\x81\xA9", "\xE2\x81\xAA", "\xE2\x81\xAB", "\xE2\x81\xAC", "\xE2\x81\xAD",
    "\xE2\x81\xAE", "\xE2\x81\xAF", "\xE3\x80\x80", "\xEF\xBB\xBF", "\xEF\xBF\xB9", "\xEF\xBF\xBA",
    "\xEF\xBF\xBB",

    "", "\x01", "\x02", "\x03", "\x04", "\x05", "\x06", "\x07", "\x08", "\x0B", "\x0C", "\x0E", "\x0F",
    "\x10", "\x11", "\x12", "\x13", "\x14", "\x15", "\x16", "\x17", "\x18", "\x19", "\x1A", "\x1B",
    "\x1C", "\x1D", "\x1E", "\x1F", "\x7F",
    "\xC2\x80", "\xC2\x81", "\xC2\x82", "\xC2\x83", "\xC2\x84", "\xC2\x85", "\xC2\x86", "\xC2\x87",
    "\xC2\x88", "\xC2\x89", "\xC2\x8A", "\xC2\x8B", "\xC2\x8C", "\xC2\x8D", "\xC2\x8E", "\xC2\x8F",
    "\xC2\x90", "\xC2\x91", "\xC2\x92", "\xC2\x93", "\xC2\x94", "\xC2\x95", "\xC2\x96", "\xC2\x97",
    "\xC2\x98", "\xC2\x99", "\xC2\x9A", "\xC2\x9B", "\xC2\x9C", "\xC2\x9D", "\xC2\x9E", "\xC2\x9F",
    "\xE2\x80\xA8", "\xE2\x80\xA9"
};

// The text Scintilla shows for a character, empty when it shows the character itself
static std::string representationOf(HWND hSci, const char* key)
{
    const WPARAM k = reinterpret_cast<WPARAM>(key);
    const LRESULT length = ::SendMessage(hSci, SCI_GETREPRESENTATION, k, 0);
    if (length <= 0)
        return {};

    std::string text(static_cast<size_t>(length) + 1, '\0');
    ::SendMessage(hSci, SCI_GETREPRESENTATION, k, reinterpret_cast<LPARAM>(text.data()));
    text.resize(static_cast<size_t>(length));
    return text;
}

// Display only: the editor's tab width and its special characters, taken from the editor's
// representations: a text in a box, a hidden character or, without one, the character itself
void ResultDock::applyEditorDisplay() const
{
    if (!_hSci) return;

    const HWND editor = activeEditor();
    const LRESULT tabWidth = ::SendMessage(editor, SCI_GETTABWIDTH, 0, 0);
    if (tabWidth != ::SendMessage(_hSci, SCI_GETTABWIDTH, 0, 0))
        ::SendMessage(_hSci, SCI_SETTABWIDTH, tabWidth, 0);

    bool changed = false;
    for (const char* key : SYMBOL_CHARS)
    {
        const WPARAM k = reinterpret_cast<WPARAM>(key);
        const std::string text = representationOf(editor, key);
        const LRESULT look = ::SendMessage(editor, SCI_GETREPRESENTATIONAPPEARANCE, k, 0);
        const LRESULT color = ::SendMessage(editor, SCI_GETREPRESENTATIONCOLOUR, k, 0);
        if (text == representationOf(_hSci, key)
            && look == ::SendMessage(_hSci, SCI_GETREPRESENTATIONAPPEARANCE, k, 0)
            && color == ::SendMessage(_hSci, SCI_GETREPRESENTATIONCOLOUR, k, 0))
            continue;

        changed = true;
        if (text.empty())
        {
            ::SendMessage(_hSci, SCI_CLEARREPRESENTATION, k, 0);
            continue;
        }
        ::SendMessage(_hSci, SCI_SETREPRESENTATION, k, reinterpret_cast<LPARAM>(text.c_str()));
        ::SendMessage(_hSci, SCI_SETREPRESENTATIONCOLOUR, k, color);   // also adds the color flag to the look,
        ::SendMessage(_hSci, SCI_SETREPRESENTATIONAPPEARANCE, k, look); // so the look is set last
    }

    // New representations keep the cached layout; setting the EOL view again lays the text out anew, as Notepad++ does
    if (changed)
        ::SendMessage(_hSci, SCI_SETVIEWEOL, ::SendMessage(_hSci, SCI_GETVIEWEOL, 0, 0), 0);
}


void ResultDock::create(const NppData& npp)
{
    // 1) Create the Scintilla window that will become our dock client
    _hSci = ::CreateWindowExW(
        WS_EX_CLIENTEDGE,
        L"Scintilla", L"",
        WS_CHILD | WS_CLIPSIBLINGS,
        0, 0, 100, 100,
        npp._nppHandle, nullptr, _hInst, nullptr);

    if (!_hSci) {
        ::MessageBoxW(npp._nppHandle,
            L"FATAL: Failed to create Scintilla window!",
            L"ResultDock Error",
            MB_OK | MB_ICONERROR);
        return;
    }

    // This ensures colors and transparency match the main editor (DirectWrite vs GDI)
    int tech = static_cast<int>(::SendMessage(npp._scintillaMainHandle, SCI_GETTECHNOLOGY, 0, 0));
    ::SendMessage(_hSci, SCI_SETTECHNOLOGY, tech, 0);

    // Optional: Synchronize bidirectional text settings
    int bidi = static_cast<int>(::SendMessage(npp._scintillaMainHandle, SCI_GETBIDIRECTIONAL, 0, 0));
    ::SendMessage(_hSci, SCI_SETBIDIRECTIONAL, bidi, 0);

    // 2) Subclass Scintilla so we receive double-clicks and other messages
    _prevSciProc = reinterpret_cast<WNDPROC>(
        ::SetWindowLongPtrW(_hSci, GWLP_WNDPROC, reinterpret_cast<LONG_PTR>(sciSubclassProc)));
    if (!_keyHook)
        _keyHook = ::SetWindowsHookExW(WH_GETMESSAGE, keyHookProc, nullptr, ::GetCurrentThreadId());

    // 3) Fast buffer config for huge search results
    ::SendMessageW(_hSci, SCI_SETCODEPAGE, SC_CP_UTF8, 0);
    ::SendMessageW(_hSci, SCI_SETUNDOCOLLECTION, FALSE, 0);   // no undo stack
    ::SendMessageW(_hSci, SCI_SETMODEVENTMASK, 0, 0);         // no mod events
    ::SendMessageW(_hSci, SCI_SETSCROLLWIDTHTRACKING, TRUE, 0);
    // Whitespace only: SC_WRAP_WORD would also break where a match style starts or ends
    ::SendMessageW(_hSci, SCI_SETWRAPMODE, wrapEnabled() ? SC_WRAP_WHITESPACE : SC_WRAP_NONE, 0);

    // 3a) Performance: keep the layout of the whole document cached, draw buffered
    ::SendMessageW(_hSci, SCI_SETBUFFEREDDRAW, TRUE, 0);
    ::SendMessageW(_hSci, SCI_SETLAYOUTCACHE, SC_CACHE_DOCUMENT, 0); // critical for fast fold open on older blocks
    applyEditorDisplay();

    // 3b) DirectFunction (hot path)
    _sciFn = reinterpret_cast<SciFnDirect>(::SendMessage(_hSci, SCI_GETDIRECTFUNCTION, 0, 0));
    _sciPtr = static_cast<sptr_t>(::SendMessage(_hSci, SCI_GETDIRECTPOINTER, 0, 0));

    // 4) Fill docking descriptor
    ::ZeroMemory(&_dockData, sizeof(_dockData));
    _dockData.hClient = _hSci;
    _dockData.pszName = L"MultiReplace – Search results";
    _dockData.dlgID = IDD_MULTIREPLACE_RESULT_DOCK;
    _dockData.uMask = DWS_DF_CONT_BOTTOM | DWS_ICONTAB;
    _dockData.pszAddInfo = L"";
    _dockData.pszModuleName = NPP_PLUGIN_NAME;
    _dockData.iPrevCont = -1;
    _dockData.rcFloat = { 0, 0, 0, 0 };

    const bool darkMode = (::SendMessage(npp._nppHandle, NPPM_ISDARKMODEENABLED, 0, 0) != 0);

    UINT dpi = 96;
    if (HDC hdc = ::GetDC(npp._nppHandle)) {
        dpi = ::GetDeviceCaps(hdc, LOGPIXELSX);
        ::ReleaseDC(npp._nppHandle, hdc);
    }

    // Use monochrome tab icons
    _dockData.hIconTab = darkMode
        ? createIconFromImageData(gimp_image_tab_dark, dpi)
        : createIconFromImageData(gimp_image_tab_light, dpi);

    // 5) Register dock & theme it
    _hDock = reinterpret_cast<HWND>(::SendMessageW(npp._nppHandle, NPPM_DMMREGASDCKDLG, 0, reinterpret_cast<LPARAM>(&_dockData)));
    if (!_hDock) {
        ::MessageBoxW(npp._nppHandle, L"ERROR: Docking registration failed.", L"ResultDock Error", MB_OK | MB_ICONERROR);
        return;
    }

    // Hide immediately after registration to prevent empty panel flash.
    // The caller shows the panel later via ensureCreatedAndVisible().
    ::SendMessage(npp._nppHandle, NPPM_DMMHIDE, 0, reinterpret_cast<LPARAM>(_hSci));

    ::SendMessageW(npp._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME,
        static_cast<WPARAM>(NppDarkMode::dmfInit),
        reinterpret_cast<LPARAM>(_hDock));

    // 6) Initial folding & theme
    initFolding();
    applyTheme();
}

void ResultDock::initFolding() const
{
    if (!_hSci) return;

    // 1) configure margin #2 for folding symbols -----------------
    constexpr int M_FOLD = 2;
    send(SCI_SETMARGINTYPEN, M_FOLD, SC_MARGIN_SYMBOL);
    send(SCI_SETMARGINMASKN, M_FOLD, SC_MASK_FOLDERS);

    // 2) width: 16-px box + 4 px stem so nothing is clipped ------
    const int h = static_cast<int>(send(SCI_TEXTHEIGHT));
    send(SCI_SETMARGINWIDTHN, M_FOLD, h + 4);

    // 3) hide margins 0/1 (line-numbers & bookmarks) -------------
    send(SCI_SETMARGINWIDTHN, 0, 0);
    send(SCI_SETMARGINWIDTHN, 1, 0);

    // 4) header markers
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDER, SC_MARK_BOXPLUS);
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDEROPEN, SC_MARK_BOXMINUS);

    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDEROPENMID, SC_MARK_BOXMINUSCONNECTED);
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDEREND, SC_MARK_BOXPLUSCONNECTED);

    // 5) guide-line markers (│ ├ └) ------------------------------
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDERSUB, SC_MARK_VLINE);
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDERMIDTAIL, SC_MARK_TCORNER);
    send(SCI_MARKERDEFINE, SC_MARKNUM_FOLDERTAIL, SC_MARK_LCORNER);

    // 6) placeholder colour – themed colours set in applyTheme()
    constexpr COLORREF PLACEHOLDER = RGB(200, 200, 200);
    for (int id : {
        SC_MARKNUM_FOLDER,
            SC_MARKNUM_FOLDEROPEN,
            SC_MARKNUM_FOLDERSUB,
            SC_MARKNUM_FOLDERMIDTAIL,
            SC_MARKNUM_FOLDERTAIL,
            SC_MARKNUM_FOLDEREND })
    {
        send(SCI_MARKERSETFORE, id, PLACEHOLDER);
        send(SCI_MARKERSETBACK, id, PLACEHOLDER);
    }

    // 7) enable mouse interaction - but disable auto-fold so we can handle it ourselves
    //    This allows us to control horizontal scroll position after fold toggle
    send(SCI_SETMARGINSENSITIVEN, M_FOLD, TRUE);
    send(SCI_SETAUTOMATICFOLD, 0);  // Disable automatic fold on click - handled in sciSubclassProc

    send(SCI_SETFOLDFLAGS, SC_FOLDFLAG_LINEAFTER_CONTRACTED);

    send(SCI_MARKERENABLEHIGHLIGHT, TRUE);
}

void ResultDock::applyTheme()
{
    // Helper lambda for Scintilla calls
    auto sendMessage = [this](UINT m, WPARAM w = 0, LPARAM l = 0) -> LRESULT {
        return ::SendMessage(_hSci, m, w, l);
        };

    // The editor theme picks the light or dark colors, Notepad++'s dark mode only sets the interface
    const EditorPalette::Theme editor = contentTheme();
    const bool dark = editor.dark;
    const DockThemeColors& theme = currentColors(dark);

    // Base editor colors as the editor paints them
    const COLORREF editorBg = editor.background;
    const COLORREF editorFg = editor.text;

    // Colored labels and glyphs keep their contrast where a theme is close to them
    const auto label = [](COLORREF color, COLORREF back) {
        return static_cast<COLORREF>(EditorPalette::readable(color, back, EditorPalette::MARK_CONTRAST));
        };

    // Reset styles and set default font
    sendMessage(SCI_STYLESETFORE, STYLE_DEFAULT, editorFg);
    sendMessage(SCI_STYLESETBACK, STYLE_DEFAULT, editorBg);
    sendMessage(SCI_STYLECLEARALL);
    sendMessage(SCI_STYLESETFONT, STYLE_DEFAULT, reinterpret_cast<LPARAM>("Consolas"));
    sendMessage(SCI_STYLESETSIZE, STYLE_DEFAULT, 10);

    // Margin colors
    const COLORREF marginBg = dark ? RGB(0, 0, 0) : editorBg;
    const COLORREF marginFg = label(dark ? RGB(200, 200, 200) : RGB(80, 80, 80), marginBg);

    for (int m = 0; m <= 2; ++m)
        sendMessage(SCI_SETMARGINBACKN, m, marginBg);

    sendMessage(SCI_STYLESETBACK, STYLE_LINENUMBER, marginBg);
    sendMessage(SCI_STYLESETFORE, STYLE_LINENUMBER, marginFg);
    sendMessage(SCI_SETFOLDMARGINCOLOUR, TRUE, marginBg);
    sendMessage(SCI_SETFOLDMARGINHICOLOUR, TRUE, marginBg);

    // Selection colors
    const COLORREF selBg = dark ? RGB(96, 96, 96) : RGB(224, 224, 224);
    const COLORREF selFg = EditorPalette::readable(dark ? RGB(255, 255, 255) : editorFg, selBg);

    sendMessage(SCI_SETSELFORE, TRUE, selFg);
    sendMessage(SCI_SETSELBACK, TRUE, selBg);
    sendMessage(SCI_SETSELALPHA, 256, 0);
    sendMessage(SCI_SETELEMENTCOLOUR, SC_ELEMENT_SELECTION_INACTIVE_BACK, argb(0xFF, selBg));
    sendMessage(SCI_SETELEMENTCOLOUR, SC_ELEMENT_SELECTION_INACTIVE_TEXT, argb(0xFF, selFg));
    sendMessage(SCI_SETADDITIONALSELFORE, selFg);
    sendMessage(SCI_SETADDITIONALSELBACK, selBg);
    sendMessage(SCI_SETADDITIONALSELALPHA, 256, 0);

    // Fold markers
    const COLORREF foldGlyph = label(theme.foldGlyph, marginBg);
    const COLORREF foldHighlight = label(theme.foldHighlight, marginBg);
    for (int id : {
        SC_MARKNUM_FOLDER,
            SC_MARKNUM_FOLDEREND,
            SC_MARKNUM_FOLDEROPEN,
            SC_MARKNUM_FOLDEROPENMID,
            SC_MARKNUM_FOLDERSUB,
            SC_MARKNUM_FOLDERMIDTAIL,
            SC_MARKNUM_FOLDERTAIL
    }) {
        sendMessage(SCI_MARKERSETBACK, id, foldGlyph);
        sendMessage(SCI_MARKERSETFORE, id, marginBg);
        sendMessage(SCI_MARKERSETBACKSELECTED, id, foldHighlight);
    }

    // Caret line (always visible, even when dock loses focus after navigation)
    sendMessage(SCI_SETCARETLINEVISIBLEALWAYS, TRUE, 0);
    sendMessage(SCI_SETCARETLINEBACK, theme.caretLineBg, 0);
    sendMessage(SCI_SETCARETLINEBACKALPHA, EditorPalette::fillAlpha(theme.caretLineBg, theme.caretLineAlpha, editor));

    // Line numbers and matches: the default text in their own color
    for (const auto& [style, fore] : { std::pair<int, COLORREF>{ STYLE_HIT_NUMBER, label(theme.lineNr, editorBg) },
                                       std::pair<int, COLORREF>{ STYLE_HIT_MATCH, label(theme.matchFg, editorBg) } }) {
        sendMessage(SCI_STYLESETFONT, style, reinterpret_cast<LPARAM>("Consolas"));
        sendMessage(SCI_STYLESETSIZE, style, 10);
        sendMessage(SCI_STYLESETFORE, style, fore);
        sendMessage(SCI_STYLESETBACK, style, editorBg);
    }

    // Per-entry background color indicators
    // Text color remains standard (matchFg), only background varies per entry, each with the alpha its color allows
    for (int i = 0; i < MAX_ENTRY_COLORS; ++i) {
        const auto slot = _slotToColor.find(i);
        const COLORREF color = slot != _slotToColor.end() ? static_cast<COLORREF>(slot->second)
                                                          : static_cast<COLORREF>(sendMessage(SCI_INDICGETFORE, INDIC_ENTRY_BG_BASE + i));
        styleEntryIndicator(i, color, editor);
    }

    // Header style
    sendMessage(SCI_STYLESETFORE, STYLE_HEADER, EditorPalette::readable(theme.headerFg, theme.headerBg));
    sendMessage(SCI_STYLESETBACK, STYLE_HEADER, theme.headerBg);
    sendMessage(SCI_STYLESETBOLD, STYLE_HEADER, TRUE);
    sendMessage(SCI_STYLESETEOLFILLED, STYLE_HEADER, TRUE);

    // CritHdr style
    sendMessage(SCI_STYLESETFORE, STYLE_CRITHDR, EditorPalette::readable(theme.critHdrFg, theme.critHdrBg));
    sendMessage(SCI_STYLESETBACK, STYLE_CRITHDR, theme.critHdrBg);
    sendMessage(SCI_STYLESETBOLD, STYLE_CRITHDR, TRUE);
    sendMessage(SCI_STYLESETEOLFILLED, STYLE_CRITHDR, TRUE);

    // File path style
    sendMessage(SCI_STYLESETFORE, STYLE_FILEPATH, label(theme.filePathFg, editorBg));
    sendMessage(SCI_STYLESETBACK, STYLE_FILEPATH, editorBg);
    sendMessage(SCI_STYLESETBOLD, STYLE_FILEPATH, TRUE);
    sendMessage(SCI_STYLESETITALIC, STYLE_FILEPATH, TRUE);
    sendMessage(SCI_STYLESETEOLFILLED, STYLE_FILEPATH, TRUE);
}

// -------- Range styling / folding (partial updates) -------

// Styles of text that starts at document position pos0, set in one call: every line by its
// indent as SCI_GETLINEINDENTATION counts it, the line numbers of the hits and, without
// per-entry colors, their matches. Then the per-entry backgrounds of the hits.
void ResultDock::applyStylingRange(Sci_Position pos0, std::string_view text, const std::vector<Hit>& hits) const
{
    if (!_hSci || text.empty()) return;

    const int IND_SRCH = INDENT_SPACES[(int)LineLevel::SearchHdr];
    const int IND_FILE = INDENT_SPACES[(int)LineLevel::FileHdr];
    const int IND_CRIT = INDENT_SPACES[(int)LineLevel::CritHdr];
    const int tabWidth = (std::max)(1, static_cast<int>(send(SCI_GETTABWIDTH)));

    std::string styles(text.size(), static_cast<char>(STYLE_DEFAULT));
    for (size_t lineStart = 0; lineStart < text.size();) {
        const size_t eol = text.find_first_of("\r\n", lineStart);
        const size_t next = (eol == std::string_view::npos) ? text.size()
            : (text[eol] == '\r' && eol + 1 < text.size() && text[eol + 1] == '\n') ? eol + 2 : eol + 1;
        int indent = 0;
        for (size_t i = lineStart; i < text.size() && (text[i] == ' ' || text[i] == '\t'); ++i)
            indent = (text[i] == ' ') ? indent + 1 : (indent / tabWidth + 1) * tabWidth;
        int style = STYLE_DEFAULT;
        if (indent == IND_SRCH) style = STYLE_HEADER;
        else if (indent == IND_CRIT) style = STYLE_CRITHDR;
        else if (indent == IND_FILE) style = STYLE_FILEPATH;
        if (style != STYLE_DEFAULT)
            std::fill(styles.begin() + static_cast<ptrdiff_t>(lineStart), styles.begin() + static_cast<ptrdiff_t>(next), static_cast<char>(style));
        lineStart = next;
    }

    auto paint = [&](Sci_Position docPos, Sci_Position len, int style) {
        const Sci_Position from = docPos - pos0;
        if (from < 0 || len <= 0 || static_cast<size_t>(from) >= styles.size()) return;
        const size_t n = (std::min)(static_cast<size_t>(len), styles.size() - static_cast<size_t>(from));
        std::fill_n(styles.begin() + from, n, static_cast<char>(style));
    };
    for (const Hit& h : hits) {
        if (h.displayLineStart < 0) continue;
        paint(h.displayLineStart + h.numberStart, h.numberLen, STYLE_HIT_NUMBER);
        if (_perEntryColorsEnabled) continue;
        for (const RowMatch& m : h.matches)
            if (m.dispStart >= 0) paint(h.displayLineStart + m.dispStart, m.dispLen, STYLE_HIT_MATCH);
    }

    send(SCI_STARTSTYLING, pos0, 0);
    send(SCI_SETSTYLINGEX, styles.size(), reinterpret_cast<LPARAM>(styles.data()));

    applyHitIndicators(hits);
}

// Per-entry background colors of the hits' matches; without per-entry colors the styles show them
void ResultDock::applyHitIndicators(const std::vector<Hit>& hits) const
{
    if (!_perEntryColorsEnabled) return;
    for (const auto& h : hits) {
        if (h.displayLineStart < 0) continue;
        for (const RowMatch& m : h.matches) {
            if (m.dispStart < 0 || m.dispLen <= 0 || m.colorIndex < 0 || m.colorIndex >= MAX_ENTRY_COLORS) continue;
            send(SCI_SETINDICATORCURRENT, INDIC_ENTRY_BG_BASE + m.colorIndex);
            send(SCI_INDICATORFILLRANGE, h.displayLineStart + m.dispStart, m.dispLen);
        }
    }
}

// Styles are set eagerly, so all text counts as styled: Scintilla then sends no
// SCN_STYLENEEDED, which Notepad++ would relay to every plugin.
void ResultDock::markAllStyled() const
{
    send(SCI_STARTSTYLING, send(SCI_GETLENGTH), 0);
}

void ResultDock::rebuildFoldingRange(int firstLine, int lastLine, const std::string& dockTextU8) const
{
    // Note: dockTextU8 is expected to start at the document position of `firstLine`,
    // i.e. its byte 0 corresponds to the first character of `firstLine`.
    if (!_hSci || lastLine < firstLine || dockTextU8.empty()) return;

    const int BASE = SC_FOLDLEVELBASE;
    const int IND_SRCH = INDENT_SPACES[(int)LineLevel::SearchHdr];
    const int IND_FILE = INDENT_SPACES[(int)LineLevel::FileHdr];
    const int IND_CRIT = INDENT_SPACES[(int)LineLevel::CritHdr];
    const int IND_HIT = INDENT_SPACES[(int)LineLevel::HitLine];

    auto calcLevel = [&](int indent, bool& isHeader) -> int {
        if (indent == IND_SRCH) { isHeader = true; return BASE + (int)LineLevel::SearchHdr; }
        if (indent == IND_FILE) { isHeader = true; return BASE + (int)LineLevel::FileHdr; }
        if (indent == IND_CRIT) { isHeader = true; return BASE + (int)LineLevel::CritHdr; }
        isHeader = false;
        if (indent >= IND_HIT)  return BASE + (int)LineLevel::HitLine;
        if (indent >= IND_CRIT) return BASE + (int)LineLevel::CritHdr;
        if (indent >= IND_FILE) return BASE + (int)LineLevel::FileHdr;
        return BASE + 1;
        };

    ::SendMessage(_hSci, WM_SETREDRAW, FALSE, 0);

    // Walk dockTextU8 ourselves: indent = leading ASCII spaces, line ends at '\n' (or buffer end).
    // hasContent = anything non-space, non-CR, non-LF after indent before the line break.
    // This avoids per-line SCI_LINELENGTH / SCI_GETLINEINDENTPOSITION / SCI_GETLINEENDPOSITION /
    // SCI_GETLINEINDENTATION / SCI_GETFOLDLEVEL round-trips.
    const size_t N = dockTextU8.size();
    size_t pos = 0;
    int line = firstLine;

    while (pos < N && line <= lastLine) {
        // Count leading ASCII spaces
        size_t indent = 0;
        while (pos < N && dockTextU8[pos] == ' ') { ++indent; ++pos; }

        // Determine whether anything beyond indent exists before line end
        bool hasBeyond = (pos < N) && (dockTextU8[pos] != '\r') && (dockTextU8[pos] != '\n');

        // Skip to end of line
        while (pos < N && dockTextU8[pos] != '\n') ++pos;
        if (pos < N) ++pos;  // skip the '\n'

        int target = BASE;
        if (hasBeyond) {
            bool isHdr = false;
            const int lvl = calcLevel((int)indent, isHdr);
            target = isHdr ? (lvl | SC_FOLDLEVELHEADERFLAG) : lvl;
        }

        send(SCI_SETFOLDLEVEL, line, target);

        ++line;
    }

    ::SendMessage(_hSci, WM_SETREDRAW, TRUE, 0);
}

// ---------------- Block building / insertion --------------

void ResultDock::prependBlock(const std::string& dockTextU8, std::vector<Hit>& newHits)
{
    if (!_hSci || dockTextU8.empty())
        return;

    const Sci_Position oldLen = (Sci_Position)send(SCI_GETLENGTH);

    const int sepBytes = (oldLen > 0 ? 2 : 0);
    const int deltaBytes = (int)dockTextU8.size() + sepBytes;

    // Shift existing hits
    for (auto& h : _hits)
        h.displayLineStart += deltaBytes;

    ::SendMessage(_hSci, WM_SETREDRAW, FALSE, 0);
    send(SCI_SETREADONLY, FALSE);
    send(SCI_ALLOCATE, oldLen + (Sci_Position)deltaBytes + 65536, 0);

    // Move cursor to position 0 before inserting to prevent auto-scroll to old cursor position
    send(SCI_SETEMPTYSELECTION, 0, 0);

    // Insert new block at start, by length since found lines may hold NUL; the caret stays at the top
    send(SCI_SETTARGETRANGE, 0, 0);
    send(SCI_REPLACETARGET, dockTextU8.size(), (sptr_t)dockTextU8.data());
    send(SCI_SETEMPTYSELECTION, 0, 0);

    // Defensive: recompute length before inserting separator
    if (sepBytes) {
        const Sci_Position lenAfterBlock = (Sci_Position)send(SCI_GETLENGTH);
        const Sci_Position sepPos = (Sci_Position)dockTextU8.size();
        if (sepPos <= lenAfterBlock) {
            send(SCI_INSERTTEXT, (uptr_t)sepPos, (sptr_t)"\r\n");
        }
        // If that doesn't fit, no insert -> avoids invalid position.
    }


    send(SCI_SETREADONLY, TRUE);

    // Reset horizontal scroll to prevent scrolling to old cursor position on long lines
    send(SCI_SETXOFFSET, 0, 0);

    ::SendMessage(_hSci, WM_SETREDRAW, TRUE, 0);


    int newBlockLines = 0;
    for (char c : dockTextU8) if (c == '\n') ++newBlockLines;
    const int firstLine = 0;
    const int lastLine = (newBlockLines > 0 ? newBlockLines - 1 : 0);

    rebuildFoldingRange(firstLine, lastLine, dockTextU8);

    applyStylingRange(0, dockTextU8, newHits);
    if (sepBytes && send(SCI_GETLENGTH) >= (Sci_Position)dockTextU8.size() + sepBytes) {
        send(SCI_STARTSTYLING, (Sci_Position)dockTextU8.size(), 0);
        send(SCI_SETSTYLING, sepBytes, STYLE_DEFAULT);
    }
    markAllStyled();


    if (oldLen > 0) {
        const int firstLineOfOldBlock = newBlockLines + 1;
        const int level = static_cast<int>(send(SCI_GETFOLDLEVEL, firstLineOfOldBlock));
        if ((level & SC_FOLDLEVELHEADERFLAG) && send(SCI_GETFOLDEXPANDED, firstLineOfOldBlock))
            send(SCI_FOLDLINE, firstLineOfOldBlock, SC_FOLDACTION_CONTRACT);
    }

    _hits.insert(_hits.begin(),
        std::make_move_iterator(newHits.begin()),
        std::make_move_iterator(newHits.end()));

    rebuildHitLineIndex();

    // The new search shows at the top-left with the caret on its header, so F4 begins with its hits
    send(SCI_SETEMPTYSELECTION, 0, 0);
    send(SCI_SETFIRSTVISIBLELINE, 0, 0);
    send(SCI_SETXOFFSET, 0, 0);

}

// ---------------------- Formatting ------------------------

void ResultDock::buildListText(
    FileMap& files,
    bool groupView,
    const std::wstring& header,
    const SciSendFn& sciSend,
    std::string& outTextU8,
    std::vector<Hit>& outHits) const
{
    std::string body;

    auto appendIndented = [&](LineLevel lvl, const std::wstring& txt)
        {
            // Header text comes from translations and is converted once per call.
            const std::string txtU8 = Encoding::wstringToUTF8(txt);
            body.append(getIndentUTF8Length(lvl), ' ');
            body.append(txtU8);
            body.append("\r\n", 2);
        };

    if (header.empty())
    {
        // Called from multi-document search: we do NOT want a second SearchHdr.
        // Simply skip the SearchHdr generation and start with the file loop.
    }
    else
    {
        appendIndented(LineLevel::SearchHdr, header);
    }

    std::vector<SourceHit> source;
    for (auto& [path, f] : files)
    {
        appendIndented(LineLevel::FileHdr, f.wPath + L" " + LM.get(L"dock_hits_suffix", { StringUtils::formatNumber(static_cast<size_t>(f.hitCount)) }));

        if (groupView)
        {
            // grouped: first the file header, then each criterion block
            for (const auto& c : f.crits)
            {
                appendIndented(LineLevel::CritHdr, LM.get(L"dock_crit_header", { c.text, StringUtils::formatNumber(c.hits.size()) }));
                source.clear();
                source.reserve(c.hits.size());
                for (const RawHit& h : c.hits) source.push_back({ &h, &c });
                formatHitsLines(sciSend, path, source, body, outHits);
            }
        }
        else
        {
            // A single criterion is in position order already (sequential forward search).
            // Several: by position, a match found by more than one criterion shown once.
            size_t total = 0;
            for (const auto& c : f.crits) total += c.hits.size();
            source.clear();
            source.reserve(total);
            for (const auto& c : f.crits)
                for (const RawHit& h : c.hits) source.push_back({ &h, &c });
            if (f.crits.size() > 1) {
                std::sort(source.begin(), source.end(),
                    [](const SourceHit& a, const SourceHit& b) {
                        if (a.hit->pos != b.hit->pos) return a.hit->pos < b.hit->pos;
                        if (a.hit->length != b.hit->length) return a.hit->length < b.hit->length;
                        return *a.crit->findTextW < *b.crit->findTextW;
                    });
                source.erase(
                    std::unique(source.begin(), source.end(),
                        [](const SourceHit& a, const SourceHit& b) { return a.hit->pos == b.hit->pos && a.hit->length == b.hit->length; }),
                    source.end());
            }
            formatHitsLines(sciSend, path, source, body, outHits);
        }
    }

    outTextU8 = std::move(body);
}

// One dock line per document line with hits; the hits must be in position order
void ResultDock::formatHitsLines(const SciSendFn& sciSend,
    const std::string& pathUTF8,
    const std::vector<SourceHit>& hits,
    std::string& out,
    std::vector<Hit>& rows) const
{
    const UINT docCp = (UINT)sciSend(SCI_GETCODEPAGE, 0, 0);
    const bool isUTF8Doc = (docCp == SC_CP_UTF8);
    CPINFO cpInfo{};
    const bool isDBCSDoc = !isUTF8Doc && ::GetCPInfo(docCp, &cpInfo) && cpInfo.MaxCharSize == 2;

    const std::string  indentHitU8Str = getIndentStringU8(LineLevel::HitLine);
    const size_t       indentHitU8 = indentHitU8Str.size();

    const std::wstring LINE_W = LM.get(L"dock_line") + L" ";
    const std::string  LINE_U8_STR = Encoding::wstringToUTF8(LINE_W);  // converted once per call
    const size_t       LINE_U8 = LINE_U8_STR.size();
    constexpr size_t    COLON_SPACE_U8 = 2; // ": "

    constexpr size_t MAX_HIT_TEXT_UTF8 = 2048; // cap display text to limit memory/rendering cost on very long lines

    auto capUTF8WithEllipsis = [](std::string& s, size_t maxBytes) {
        if (s.size() <= maxBytes) return;
        if (maxBytes <= 3) { s.assign("..."); return; }
        size_t cut = maxBytes - 3;
        while (cut > 0 && (static_cast<unsigned char>(s[cut]) & 0xC0) == 0x80) --cut;
        s.resize(cut);
        s.append("...");
        };

    std::vector<int> lineNumbers; lineNumbers.reserve(hits.size());
    size_t maxDigits = 0;
    for (const SourceHit& h : hits) {
        const int line0 = (h.hit->docLine >= 0) ? h.hit->docLine
            : static_cast<int>(sciSend(SCI_LINEFROMPOSITION, h.hit->pos, 0));
        const int line1 = line0 + 1;
        lineNumbers.push_back(line1);
        // Count digits without creating temporary string
        int temp = line1;
        size_t digits = 0;
        do { ++digits; temp /= 10; } while (temp > 0);
        if (digits > maxDigits) maxDigits = digits;
    }

    // Helper to count digits in a number (avoids std::to_string allocation)
    auto countDigits = [](int n) -> size_t {
        if (n <= 0) return 1;
        size_t count = 0;
        while (n > 0) { ++count; n /= 10; }
        return count;
        };

    auto appendIntU8 = [](std::string& dst, int n) {
        if (n == 0) { dst.push_back('0'); return; }
        char buf[16];
        int len = 0;
        bool neg = (n < 0);
        unsigned int v = neg ? static_cast<unsigned int>(-(n + 1)) + 1u : static_cast<unsigned int>(n);
        while (v > 0) {
            buf[len++] = static_cast<char>('0' + (v % 10u));
            v /= 10u;
        }
        if (neg) buf[len++] = '-';
        for (int i = 0, j = len - 1; i < j; ++i, --j) std::swap(buf[i], buf[j]);
        dst.append(buf, len);
        };

    int   prevDocLine = -1;
    size_t hitIdx = 0;

    std::string  cachedRaw;
    std::string  cachedRawFiltered;  // Only populated when FlowTabs padding exists
    std::string  origU8Owned;          // populated only for non-UTF-8 docs
    const std::string* origU8Ptr = nullptr; // points at effectiveRaw (UTF-8) or origU8Owned
    std::string  displayU8;
    Sci_Position cachedAbsLineStart = 0;

    // Pointer to the effective raw bytes (either cachedRaw or cachedRawFiltered)
    const std::string* effectiveRaw = &cachedRaw;

    // FlowTabs filtering: mapping from original raw byte index to filtered byte index
    // Only populated when the document actually has FlowTabs padding.
    std::vector<size_t> mapRawToFiltered;

    // FlowTabs filtering: only scan when the document actually has padding.
    const int flowTabsIndicatorID = EditorIndicators::shared().peek(EditorIndicators::Kind::FlowTabs);
    bool docHasFlowTabPadding = false;
    if (flowTabsIndicatorID >= 0) {
        // Quick check: does the document have any indicator at all?
        const Sci_Position docLen = static_cast<Sci_Position>(sciSend(SCI_GETLENGTH, 0, 0));
        if (docLen > 0) {
            const Sci_Position firstEnd = static_cast<Sci_Position>(
                sciSend(SCI_INDICATOREND, static_cast<WPARAM>(flowTabsIndicatorID), 0));
            const int firstVal = static_cast<int>(
                sciSend(SCI_INDICATORVALUEAT, static_cast<WPARAM>(flowTabsIndicatorID), 0));
            // firstVal != 0: padding starts at pos 0.
            // firstEnd check: padding may start after pos 0, so detect any range boundary.
            docHasFlowTabPadding = (firstVal != 0) || (firstEnd > 0 && firstEnd < docLen);
        }
    }

    size_t u8PrefixBytes = 0;   // non-UTF-8 docs: filtered bytes of the line converted so far
    size_t u8PrefixLen = 0;     // and their UTF-8 length

    auto loadLineIfNeeded = [&](int line0)
        {
            if (line0 == prevDocLine)
                return;

            // raw line
            const int rawLen = static_cast<int>(sciSend(SCI_LINELENGTH, line0, 0));
            cachedRaw.resize(rawLen + 1);
            sciSend(SCI_GETLINE, line0, reinterpret_cast<LPARAM>(cachedRaw.data()));
            cachedRaw.resize(rawLen);
            while (!cachedRaw.empty() && (cachedRaw.back() == '\r' || cachedRaw.back() == '\n'))
                cachedRaw.pop_back();

            cachedAbsLineStart = sciSend(SCI_POSITIONFROMLINE, line0, 0);

            // Filter out FlowTabs padding using range-based indicator scan
            mapRawToFiltered.clear();
            if (docHasFlowTabPadding && !cachedRaw.empty()) {
                cachedRawFiltered.clear();
                cachedRawFiltered.reserve(cachedRaw.size());
                mapRawToFiltered.reserve(cachedRaw.size() + 1);

                // Build a set of padding ranges on this line using SCI_INDICATOREND
                // (O(ranges) Scintilla calls instead of O(bytes))
                const Sci_Position lineEndDoc = cachedAbsLineStart + static_cast<Sci_Position>(cachedRaw.size());
                std::vector<std::pair<Sci_Position, Sci_Position>> padRanges;
                {
                    Sci_Position scanPos = cachedAbsLineStart;
                    while (scanPos < lineEndDoc) {
                        const Sci_Position rangeEnd = static_cast<Sci_Position>(
                            sciSend(SCI_INDICATOREND, static_cast<WPARAM>(flowTabsIndicatorID),
                                static_cast<LPARAM>(scanPos)));
                        if (rangeEnd <= scanPos) break;

                        const int val = static_cast<int>(
                            sciSend(SCI_INDICATORVALUEAT, static_cast<WPARAM>(flowTabsIndicatorID),
                                static_cast<LPARAM>(scanPos)));
                        if (val != 0) {
                            // This range [scanPos..rangeEnd) is padding
                            const Sci_Position clampedEnd = (rangeEnd < lineEndDoc) ? rangeEnd : lineEndDoc;
                            padRanges.emplace_back(scanPos, clampedEnd);
                        }
                        scanPos = rangeEnd;
                    }
                }

                if (padRanges.empty()) {
                    // No padding on this line - use cachedRaw directly
                    effectiveRaw = &cachedRaw;
                }
                else {
                    // Filter using ranges (no per-byte Scintilla calls)
                    size_t padIdx = 0;
                    for (size_t i = 0; i < cachedRaw.size(); ++i) {
                        const Sci_Position docPos = cachedAbsLineStart + static_cast<Sci_Position>(i);

                        // Advance past ranges that end before this position
                        while (padIdx < padRanges.size() && padRanges[padIdx].second <= docPos)
                            ++padIdx;

                        const bool isPadding = (padIdx < padRanges.size()
                            && docPos >= padRanges[padIdx].first
                            && docPos < padRanges[padIdx].second);

                        mapRawToFiltered.push_back(cachedRawFiltered.size());
                        if (!isPadding) {
                            cachedRawFiltered.push_back(cachedRaw[i]);
                        }
                    }
                    mapRawToFiltered.push_back(cachedRawFiltered.size());
                    effectiveRaw = &cachedRawFiltered;
                }
            }
            else {
                // No FlowTabs padding - use raw directly, no mapping needed
                effectiveRaw = &cachedRaw;
            }

            // Point origU8Ptr at effectiveRaw (UTF-8 doc) or own a converted copy.
            if (isUTF8Doc) {
                origU8Ptr = effectiveRaw;
            }
            else {
                origU8Owned = Encoding::bytesToUTF8(effectiveRaw->data(), effectiveRaw->size(), docCp);
                origU8Ptr = &origU8Owned;
            }
            const std::string& origU8 = *origU8Ptr;

            // The row holds the line as it is, so its offsets are those of the line and every character
            // shows as in the editor; one byte past the cap marks a cut line.
            displayU8.assign(origU8, 0, MAX_HIT_TEXT_UTF8 + 1);
            capUTF8WithEllipsis(displayU8, MAX_HIT_TEXT_UTF8);

            u8PrefixBytes = 0;
            u8PrefixLen = 0;
            // prevDocLine is set by the caller when the row is actually written
        };

    // Convert raw byte position to filtered byte position
    // When no padding is present (effectiveRaw == &cachedRaw), this is identity.
    auto rawToFilteredPos = [&](size_t rawPos) -> size_t {
        if (effectiveRaw == &cachedRaw)
            return rawPos;  // No padding: identity mapping
        if (rawPos >= mapRawToFiltered.size())
            return mapRawToFiltered.empty() ? 0 : mapRawToFiltered.back();
        return mapRawToFiltered[rawPos];
        };

    // Hits of a line come in position order: only the bytes since the previous hit are converted.
    // A byte-wise regex can start a hit on a DBCS trail byte: the converted part ends before its lead byte.
    auto u8PrefixFromRawBytes = [&](size_t byteCount)->size_t {
        if (isUTF8Doc) return rawToFilteredPos(byteCount); // byte pos == UTF-8 pos
        const size_t filteredByteCount = rawToFilteredPos(byteCount);
        if (filteredByteCount < u8PrefixBytes) {
            u8PrefixBytes = 0;
            u8PrefixLen = 0;
        }
        const char* const raw = effectiveRaw->data();
        size_t charStart = filteredByteCount;
        if (isDBCSDoc) {
            charStart = u8PrefixBytes;
            while (charStart < filteredByteCount) {
                const size_t next = charStart + (::IsDBCSLeadByteEx(docCp, static_cast<BYTE>(raw[charStart])) ? 2 : 1);
                if (next > filteredByteCount) break;
                charStart = next;
            }
        }
        u8PrefixLen += Encoding::bytesToUTF8(raw + u8PrefixBytes, charStart - u8PrefixBytes, docCp).size();
        u8PrefixBytes = charStart;
        if (charStart == filteredByteCount) return u8PrefixLen;
        return u8PrefixLen + Encoding::bytesToUTF8(raw + charStart, filteredByteCount - charStart, docCp).size();
        };

    for (const SourceHit& source : hits) {
        const RawHit& h = *source.hit;
        const CritAgg& crit = *source.crit;
        int line1 = lineNumbers[hitIdx++];
        int line0 = line1 - 1;

        loadLineIfNeeded(line0);


        size_t relBytes = (size_t)(h.pos - cachedAbsLineStart);
        const size_t dispStart = u8PrefixFromRawBytes(relBytes);

        // Calculate hit length in filtered bytes
        const size_t filteredStart = rawToFilteredPos(relBytes);
        const size_t filteredEnd = rawToFilteredPos(relBytes + h.length);
        const size_t filteredLen = (filteredEnd > filteredStart) ? (filteredEnd - filteredStart) : 0;
        const size_t dispLen = isUTF8Doc
            ? filteredLen
            : Encoding::bytesToUTF8(effectiveRaw->data() + filteredStart, filteredLen, docCp).size();

        const size_t prefixU8Len = indentHitU8 + LINE_U8 + maxDigits + COLON_SPACE_U8;
        if (line0 != prevDocLine) {
            const size_t line1Digits = countDigits(line1);
            const size_t padCount = (maxDigits > line1Digits) ? (maxDigits - line1Digits) : 0;

            // out.size() before appending is the UTF-8 byte position where this row starts.
            const size_t rowStartPos = out.size();

            // Build the prefix + body directly into out, no temp strings.
            // Layout: indent + "Line " + (pad spaces) + (digits of line1) + ": " + display + "\r\n"
            out.append(indentHitU8Str);
            out.append(LINE_U8_STR);
            out.append(padCount, ' ');
            appendIntU8(out, line1);
            out.append(": ", 2);
            out.append(displayU8);
            out.append("\r\n", 2);

            // Look ahead: how many subsequent hits share this line1?
            // lineNumbers[] is in pos-order, so the matches of a row are adjacent.
            size_t lineHitCount = 1;
            for (size_t j = hitIdx; j < lineNumbers.size() && lineNumbers[j] == line1; ++j)
                ++lineHitCount;

            Hit& row = rows.emplace_back();
            row.fullPathUTF8 = pathUTF8;
            row.pos = h.pos;
            row.length = h.length;
            row.docLine = h.docLine;
            row.searchFlags = crit.searchFlags;
            row.findTextW = *crit.findTextW;
            row.displayLineStart = (int)rowStartPos;
            row.numberStart = (int)(indentHitU8 + LINE_U8 + maxDigits - line1Digits);
            row.numberLen = (int)line1Digits;
            row.matches.reserve(lineHitCount);

            prevDocLine = line0;
        }

        // The match on the current row, shown when it starts within the displayed text; one of length 0
        // keeps its place there for navigation
        RowMatch& m = rows.back().matches.emplace_back();
        m.findTextW = crit.findTextW;
        m.pos = h.pos;
        m.length = h.length;
        m.searchFlags = crit.searchFlags;
        m.colorIndex = crit.colorIndex;
        if (dispStart < displayU8.size()) {
            m.dispStart = (int)(prefixU8Len + dispStart);
            m.dispLen = (int)(std::min)(dispLen, displayU8.size() - dispStart);
        }
    }
}

// --------------------- Line helpers -----------------------

ResultDock::LineKind ResultDock::classify(const std::string& raw) {
    size_t spaces = 0;
    while (spaces < raw.size() && raw[spaces] == ' ') ++spaces;

    std::string_view trimmed(raw.data() + spaces, raw.size() - spaces);
    if (trimmed.empty()) return LineKind::Blank;

    // Fully qualify level by matching exact indent widths.
    for (int lvl = 0; lvl <= static_cast<int>(ResultDock::LineLevel::HitLine); ++lvl) {
        if ((int)spaces == ResultDock::INDENT_SPACES[lvl]) {
            switch (static_cast<ResultDock::LineLevel>(lvl)) {
            case ResultDock::LineLevel::SearchHdr: return LineKind::SearchHdr;
            case ResultDock::LineLevel::FileHdr:   return LineKind::FileHdr;
            case ResultDock::LineLevel::CritHdr:   return LineKind::CritHdr;
            case ResultDock::LineLevel::HitLine:   return LineKind::HitLine;
            }
        }
    }
    return LineKind::Blank;
}

std::wstring ResultDock::getIndentString(LineLevel lvl) {
    return std::wstring(INDENT_SPACES[static_cast<int>(lvl)], L' ');
}

std::string ResultDock::getIndentStringU8(LineLevel lvl) {
    return std::string(INDENT_SPACES[static_cast<int>(lvl)], ' ');
}

size_t ResultDock::getIndentUTF8Length(ResultDock::LineLevel lvl) {
    // Indent is ASCII spaces only, so the UTF-8 byte count equals the
    // wide-character count - no conversion needed.
    return static_cast<size_t>(INDENT_SPACES[static_cast<int>(lvl)]);
}

void ResultDock::shiftHits(std::vector<ResultDock::Hit>& v, size_t delta)
{
    for (auto& h : v)
        h.displayLineStart += static_cast<int>(delta);
}

std::wstring ResultDock::stripHitPrefix(const std::wstring& w)
{
    const int indentLen = ResultDock::INDENT_SPACES[static_cast<int>(ResultDock::LineLevel::HitLine)];
    size_t i = (std::min)(static_cast<size_t>(indentLen), w.size()); // skip leading indent

    // optional extra padding right after indent
    while (i < w.size() && iswspace(w[i])) ++i;

    // skip the localized token ("Line", "Zeile", …)
    while (i < w.size() && iswalpha(w[i])) ++i;

    // allow *multiple* spaces between token and number
    while (i < w.size() && iswspace(w[i])) ++i;

    // read the line number
    size_t digitStart = i;
    while (i < w.size() && iswdigit(w[i])) ++i;

    // allow *multiple* spaces between number and ':'
    while (i < w.size() && iswspace(w[i])) ++i;

    if (i == digitStart || i >= w.size() || w[i] != L':')
        return w; // not a formatted hit line → return as-is

    ++i; // skip ':'

    // Keep any original leading spaces/tabs of the source line intact.
    if (i < w.size() && w[i] == L' ') ++i;

    // return the original line content (incl. original EOLs), prefix removed
    return w.substr(i);
}

std::wstring ResultDock::pathFromFileHdr(const std::wstring& w)
{
    const int indentLen = ResultDock::INDENT_SPACES[static_cast<int>(ResultDock::LineLevel::FileHdr)];

    // skip exact FileHdr indent
    size_t pos = 0;
    while (pos < w.size() && pos < static_cast<size_t>(indentLen) && w[pos] == L' ')
        ++pos;

    std::wstring s = w.substr(pos);           // path + " (…)"

    // remove trailing " (…)"
    size_t r = s.find_last_of(L')');
    if (r != std::wstring::npos)
    {
        size_t l = s.rfind(L'(', r);
        if (l != std::wstring::npos && l > 0 && s[l - 1] == L' ')
            s.erase(l - 1);                   // also drop preceding space
    }
    return s;
}

int ResultDock::ancestorFileLine(HWND hSci, int startLine) {
    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };

    for (int l = startLine; l >= 0; --l) {
        std::string raw = lineBytes(sendSci, l);
        if (classify(raw) == LineKind::FileHdr) return l;
    }
    return -1;
}

std::wstring ResultDock::getLineW(HWND hSci, int line) {
    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };
    std::string raw = lineBytes(sendSci, line);
    return Encoding::utf8ToWString(raw);
}

int ResultDock::leadingSpaces(const char* line, int len)
{
    int s = 0;
    while (s < len && line[s] == ' ') ++s;
    return s;
}

// -------------------- Path/File helpers -------------------

bool ResultDock::isPseudoPath(const std::wstring& p)
{
    // Pseudo when no drive/dir separators -> e.g. "new 1"
    return (p.find(L'\\') == std::wstring::npos) &&
        (p.find(L'/') == std::wstring::npos) &&
        (p.find(L':') == std::wstring::npos);
}

bool ResultDock::fileExistsW(const std::wstring& fullPath)
{
    const DWORD a = ::GetFileAttributesW(fullPath.c_str());
    return (a != INVALID_FILE_ATTRIBUTES) && !(a & FILE_ATTRIBUTE_DIRECTORY);
}

bool ResultDock::isCurrentDocByFullPath(const std::wstring& fullPath)
{
    wchar_t cur[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETFULLCURRENTPATH, static_cast<WPARAM>(MAX_PATH), reinterpret_cast<LPARAM>(cur));
    return (_wcsicmp(cur, fullPath.c_str()) == 0);
}

void ResultDock::switchToFileIfOpenByFullPath(const std::wstring& fullPath)
{
    // NPP reuses an existing tab if the file is open; otherwise: no effect.
    ::SendMessage(g_nppData._nppHandle, NPPM_SWITCHTOFILE, 0, reinterpret_cast<LPARAM>(fullPath.c_str()));
}

bool ResultDock::ensureFileOpenOrOfferCreate(const std::wstring& desiredPath, std::wstring& outOpenedPath)
{
    extern NppData g_nppData;

    // Try to activate if already open; the full path of an unsaved tab is its title ("new 1")
    if (isCurrentDocByFullPath(desiredPath)) {
        outOpenedPath = desiredPath;
        return true;
    }
    switchToFileIfOpenByFullPath(desiredPath);
    if (isCurrentDocByFullPath(desiredPath)) {
        outOpenedPath = desiredPath;
        return true;
    }

    // An unsaved tab that was closed has no file to open or create
    if (isPseudoPath(desiredPath)) return false;

    // Not currently active: try NPPM_DOOPEN (opens existing file or activates tab).
    if (fileExistsW(desiredPath)) {
        ::SendMessage(g_nppData._nppHandle, NPPM_DOOPEN, 0, reinterpret_cast<LPARAM>(desiredPath.c_str()));
        outOpenedPath = desiredPath;
        // SendMessage is synchronous: the tab is active now unless Notepad++ refused the file.
        return isCurrentDocByFullPath(desiredPath);
    }

    // File doesn't exist: prompt user to create it
    const std::wstring title = LM.get(L"msgbox_title_create_file");
    const std::wstring prompt = LM.get(L"msgbox_prompt_create_file", { desiredPath });

    const int res = ::MessageBoxW(g_nppData._nppHandle, prompt.c_str(), title.c_str(),
        MB_YESNO | MB_ICONQUESTION | MB_APPLMODAL);
    if (res != IDYES) return false;

    // Create the empty file
    HANDLE hFile = ::CreateFileW(desiredPath.c_str(), GENERIC_WRITE, FILE_SHARE_READ, nullptr,
        CREATE_NEW, FILE_ATTRIBUTE_NORMAL, nullptr);
    if (hFile == INVALID_HANDLE_VALUE) {
        const std::wstring err = LM.get(L"msgbox_error_create_file", { desiredPath });
        ::MessageBoxW(g_nppData._nppHandle, err.c_str(), title.c_str(), MB_OK | MB_ICONERROR | MB_APPLMODAL);
        return false;
    }
    ::CloseHandle(hFile);

    // Open the newly created file
    const LRESULT ok = ::SendMessage(g_nppData._nppHandle, NPPM_DOOPEN, 0, reinterpret_cast<LPARAM>(desiredPath.c_str()));
    if (ok) {
        outOpenedPath = desiredPath;
        return isCurrentDocByFullPath(desiredPath);
    }

    // Shouldn't happen, but handle gracefully
    const std::wstring err = LM.get(L"msgbox_error_create_file", { desiredPath });
    ::MessageBoxW(g_nppData._nppHandle, err.c_str(), title.c_str(), MB_OK | MB_ICONERROR | MB_APPLMODAL);
    return false;
}

void ResultDock::jumpSelectCenterActiveEditor(Sci_Position pos, Sci_Position len, bool focusEditor)
{
    // Always use the currently active Scintilla to avoid focusing the wrong view.
    HWND hEd = activeEditor();
    if (!hEd)
        return;

    if (focusEditor) {
        ::SetFocus(hEd);
        ::SendMessage(hEd, SCI_SETFOCUS, TRUE, 0);
    }

    // Normalize match range
    Sci_Position startPos = pos;
    Sci_Position endPos = (len > 0) ? (pos + len) : pos;
    if (endPos < startPos)
        std::swap(startPos, endPos);

    // Make sure target lines are visible (unfold / scroll into view)
    const Sci_Position startLine = (Sci_Position)::SendMessage(hEd, SCI_LINEFROMPOSITION, startPos, 0);
    const Sci_Position endLine = (Sci_Position)::SendMessage(hEd, SCI_LINEFROMPOSITION, endPos, 0);
    ::SendMessage(hEd, SCI_ENSUREVISIBLE, startLine, 0);
    ::SendMessage(hEd, SCI_ENSUREVISIBLE, endLine, 0);

    // Set selection on the match
    ::SendMessage(hEd, SCI_GOTOPOS, startPos, 0);
    ::SendMessage(hEd, SCI_SETSEL, startPos, endPos);

    // Ensure full range is visible horizontally as well
    ::SendMessage(hEd, SCI_SCROLLRANGE, static_cast<WPARAM>(startPos), static_cast<LPARAM>(endPos));

    // --- Vertical centering (wrap-aware) ---
    // Use y-position of the match relative to the current viewport.
    const int yCaret = static_cast<int>(::SendMessage(hEd, SCI_POINTYFROMPOSITION, 0, static_cast<LPARAM>(startPos)));
    int lineHeight = static_cast<int>(::SendMessage(hEd, SCI_TEXTHEIGHT, 0, 0));
    int linesOnScr = static_cast<int>(::SendMessage(hEd, SCI_LINESONSCREEN, 0, 0));

    if (lineHeight <= 0) lineHeight = 1;
    if (linesOnScr <= 0) linesOnScr = 1;

    // Current visible subline index of the match
    const int sublineFromTop = yCaret / lineHeight;
    const int middleSubline = linesOnScr / 2;
    const int deltaSubLines = sublineFromTop - middleSubline;

    if (deltaSubLines != 0)
    {
        // Scroll by sublines; Scintilla treats the second arg as display lines (wrap-aware).
        ::SendMessage(hEd, SCI_LINESCROLL, 0, static_cast<WPARAM>(deltaSubLines));
    }

    // Keep caret selection consistent after scroll
    ::SendMessage(hEd, SCI_GOTOPOS, endPos, 0);
    ::SendMessage(hEd, SCI_SETANCHOR, startPos, 0);
    ::SendMessage(hEd, SCI_CHOOSECARETX, 0, 0);
}

void ResultDock::navigateToHit(const Hit& hit, bool focusEditor)
{
    HWND hEd = activeEditor();
    if (!hEd)
        return;

    // ---- Line-based re-search: find the match closest to stored position ----
    if (hit.docLine < 0) {
        jumpSelectCenterActiveEditor(hit.pos, hit.length, focusEditor);
        return;
    }

    const int lineCount = static_cast<int>(::SendMessage(hEd, SCI_GETLINECOUNT, 0, 0));
    if (hit.docLine >= lineCount) {
        jumpSelectCenterActiveEditor(hit.pos, hit.length, focusEditor);
        return;
    }

    const Sci_Position lineStart = ::SendMessage(hEd, SCI_POSITIONFROMLINE, hit.docLine, 0);
    const Sci_Position lineEnd = ::SendMessage(hEd, SCI_GETLINEENDPOSITION, hit.docLine, 0);

    if (hit.findTextW.empty()) {
        jumpSelectCenterActiveEditor(hit.pos, hit.length, focusEditor);
        return;
    }

    const int docCp = static_cast<int>(::SendMessage(hEd, SCI_GETCODEPAGE, 0, 0));
    const std::string findBytes = Encoding::wstringToBytes(hit.findTextW, docCp);
    if (findBytes.empty()) {
        jumpSelectCenterActiveEditor(hit.pos, hit.length, focusEditor);
        return;
    }

    // Find ALL matches on the line and pick the one closest to stored position
    ::SendMessage(hEd, SCI_SETSEARCHFLAGS, hit.searchFlags, 0);

    Sci_Position bestPos = -1;
    Sci_Position bestLen = 0;
    Sci_Position bestDistance = 0x7FFFFFFF;

    Sci_Position searchFrom = lineStart;
    while (searchFrom < lineEnd) {
        ::SendMessage(hEd, SCI_SETTARGETRANGE, searchFrom, lineEnd);
        const Sci_Position found = ::SendMessage(hEd, SCI_SEARCHINTARGET,
            findBytes.size(), reinterpret_cast<LPARAM>(findBytes.c_str()));

        if (found < 0) break;

        const Sci_Position foundEnd = ::SendMessage(hEd, SCI_GETTARGETEND, 0, 0);
        const Sci_Position foundLen = foundEnd - found;

        Sci_Position distance = (found > hit.pos) ? (found - hit.pos) : (hit.pos - found);
        if (distance < bestDistance) {
            bestDistance = distance;
            bestPos = found;
            bestLen = foundLen;
        }

        searchFrom = foundEnd;
        // For empty matches (length 0), advance one position to avoid an
        // infinite loop, but keep scanning the line so a later non-empty
        // match doesn't get hidden by an earlier empty one. With the new
        // EMPTYMATCH_ALL flag from buildSearchFlags() empty matches are
        // returned for `^`, `\b` etc. and we must not stop on the first one.
        if (searchFrom <= found) searchFrom = found + 1;
    }

    if (bestPos >= 0) {
        jumpSelectCenterActiveEditor(bestPos, bestLen, focusEditor);
    }
    else {
        jumpSelectCenterActiveEditor(hit.pos, hit.length, focusEditor);
    }
}

// ------------------- FlowTab Position Adjustment -----------

void ResultDock::adjustHitPositionsForFlowTab(
    const std::string& filePathUTF8,
    const std::vector<std::pair<Sci_Position, Sci_Position>>& paddingRanges,
    bool added)
{
    if (paddingRanges.empty() || filePathUTF8.empty())
        return;

    // paddingRanges: sorted by position, pairs of (start, end) for each padding region.
    //
    // REMOVAL (added=false):
    //   paddingRanges are in pre-removal coordinates (same as hit.pos).
    //   For each hit, count total padding bytes before hit.pos, then subtract.
    //
    // INSERTION (added=true):
    //   paddingRanges are in post-insertion coordinates.
    //   hit.pos is in pre-insertion coordinates (no pads yet).
    //   We track cumulative delta: a padding at post-pos P corresponds to
    //   original pos (P - cumulativeDeltaSoFar). If that original pos <= hit.pos,
    //   this padding shifts the hit forward.

    auto computeDelta = [&](Sci_Position hitPos) -> Sci_Position {
        Sci_Position delta = 0;
        if (added) {
            // Post-insertion ranges: need to find how many pad bytes map to original positions <= hitPos
            for (const auto& [padStart, padEnd] : paddingRanges)
            {
                const Sci_Position padLen = padEnd - padStart;
                // The original position of this padding (before it was inserted) is padStart - delta
                const Sci_Position origPadPos = padStart - delta;
                if (origPadPos <= hitPos)
                    delta += padLen;
                else
                    break; // Sorted: remaining pads are after hitPos in original coords
            }
        }
        else {
            // Pre-removal ranges: same coordinate system as hitPos
            for (const auto& [padStart, padEnd] : paddingRanges)
            {
                if (padStart < hitPos)
                    delta += (padEnd - padStart);
                else
                    break; // Sorted: remaining pads are at or after hitPos
            }
        }
        return delta;
        };

    const Sci_Position sign = added ? 1 : -1;

    for (auto& hit : _hits)
    {
        if (!pathsEqualUTF8(hit.fullPathUTF8, filePathUTF8))
            continue;

        // Adjust primary position
        Sci_Position d = computeDelta(hit.pos);
        hit.pos += sign * d;
        if (hit.pos < 0) hit.pos = 0;

        // Adjust merged positions (multiple hits on same display row)
        for (RowMatch& m : hit.matches)
        {
            d = computeDelta(m.pos);
            m.pos += sign * d;
            if (m.pos < 0) m.pos = 0;
        }
    }
}

// Opens or activates the hit's document, then selects the hit there
bool ResultDock::switchAndJump(Hit hit, bool focusEditor)
{
    if (hit.fullPathUTF8.empty()) return false;

    // A new jump replaces a deferred one
    HWND hDock = instance()._hSci;
    if (hDock) ::KillTimer(hDock, TIMER_ID);
    g_pending = {};

    std::wstring openedPath;
    if (!ensureFileOpenOrOfferCreate(Encoding::utf8ToWString(hit.fullPathUTF8), openedPath))
        return false;

    // With wrapped lines Notepad++ restores a tab's saved view on the repaint after a tab switch
    // and would undo the jump; WM_TIMER is delivered only after pending WM_PAINT.
    HWND hEd = activeEditor();
    if (hDock && hEd && ::SendMessage(hEd, SCI_GETWRAPMODE, 0, 0) != SC_WRAP_NONE) {
        g_pending = { true, openedPath, std::move(hit), focusEditor };
        ::SetTimer(hDock, TIMER_ID, 1, nullptr);
        return true;
    }

    navigateToHit(hit, focusEditor);
    return true;
}

// Opens the dock line's file and selects one of the line's matches there
bool ResultDock::jumpToMatch(size_t hitIndex, size_t matchIndex, bool focusEditor) const
{
    if (hitIndex >= _hits.size()) return false;
    const Hit& row = _hits[hitIndex];
    const std::wstring wPath = Encoding::utf8ToWString(row.fullPathUTF8);
    if (wPath.empty()) return false;

    // Only what the jump needs, not the line's other matches
    Hit target;
    target.fullPathUTF8 = row.fullPathUTF8;
    target.docLine = row.docLine;
    target.pos = row.pos;
    target.length = row.length;
    target.searchFlags = row.searchFlags;
    target.findTextW = row.findTextW;
    if (matchIndex < row.matches.size()) {
        const RowMatch& m = row.matches[matchIndex];
        target.pos = m.pos;
        target.length = m.length;
        target.searchFlags = m.searchFlags;
        if (m.findTextW) target.findTextW = *m.findTextW;
    }

    if (switchAndJump(std::move(target), focusEditor)) return true;
    if (_statusCallback)
        _statusCallback(LM.get(L"status_tab_not_found", { wPath }), true);
    return false;
}

// Selects a match of a dock line as the current one, the place F4 and Shift+F4 go on from; a match beyond
// the shown text is marked by the caret at the end of the line
void ResultDock::showStop(size_t hitIndex, size_t matchIndex, bool center)
{
    if (!_hSci || hitIndex >= _hits.size() || _hits[hitIndex].displayLineStart < 0)
        return;
    const Hit& hit = _hits[hitIndex];

    // Get the document line from the byte position
    int docLine = static_cast<int>(send(SCI_LINEFROMPOSITION, hit.displayLineStart, 0));

    // Ensure the line is visible (expand any collapsed folds containing this line)
    send(SCI_ENSUREVISIBLE, docLine, 0);

    // Also expand parent folds if necessary
    int parentLine = static_cast<int>(send(SCI_GETFOLDPARENT, docLine, 0));
    while (parentLine >= 0) {
        if (!send(SCI_GETFOLDEXPANDED, parentLine, 0)) {
            send(SCI_SETFOLDEXPANDED, parentLine, TRUE);
            send(SCI_FOLDCHILDREN, parentLine, SC_FOLDACTION_EXPAND);
        }
        parentLine = static_cast<int>(send(SCI_GETFOLDPARENT, parentLine, 0));
    }

    Sci_Position selStart = send(SCI_GETLINEENDPOSITION, docLine, 0);
    Sci_Position selEnd = selStart;
    if (matchIndex < hit.matches.size() && hit.matches[matchIndex].dispStart >= 0) {
        selStart = hit.displayLineStart + hit.matches[matchIndex].dispStart;
        selEnd = selStart + hit.matches[matchIndex].dispLen;
    }

    // Suppress redraw during scroll operations to prevent flicker
    ::SendMessage(_hSci, WM_SETREDRAW, FALSE, 0);

    if (center) {
        // Convert document line to visible (display) line for proper centering
        // This accounts for collapsed folds above the target line
        int visibleLine = static_cast<int>(send(SCI_VISIBLEFROMDOCLINE, docLine, 0));

        // Calculate target scroll position BEFORE setting selection
        // (SCI_SETSEL can trigger auto-scroll which would corrupt our calculation)
        int linesOnScreen = static_cast<int>(send(SCI_LINESONSCREEN, 0, 0));
        int targetFirstLine = visibleLine - (linesOnScreen / 2);
        if (targetFirstLine < 0) targetFirstLine = 0;
        send(SCI_SETFIRSTVISIBLELINE, targetFirstLine, 0);

        // Show the line from its beginning; the selection scrolls on only as far as the match needs
        send(SCI_SETXOFFSET, 0, 0);
    }
    send(SCI_SETSEL, selStart, selEnd);

    // Re-enable redraw and force repaint
    ::SendMessage(_hSci, WM_SETREDRAW, TRUE, 0);
    ::RedrawWindow(_hSci, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW);

    _shownStop = { hitIndex, matchIndex, hit.displayLineStart, selStart, selEnd };
}

// Selects the match at a document position on a dock line, the line's first one when none is there
void ResultDock::showMatch(size_t hitIndex, Sci_Position pos)
{
    if (hitIndex >= _hits.size()) return;
    const std::vector<RowMatch>& matches = _hits[hitIndex].matches;
    size_t matchIndex = 0;
    for (size_t m = 0; m < matches.size(); ++m) {
        if (matches[m].pos == pos) { matchIndex = m; break; }
    }
    showStop(hitIndex, matchIndex, true);
}

// True while the dock still shows the kept match: same line, same selection
bool ResultDock::shownStopValid() const
{
    if (!_hSci || _shownStop.hit >= _hits.size()) return false;
    const Hit& hit = _hits[_shownStop.hit];
    return hit.displayLineStart == _shownStop.lineStart
        && _shownStop.match < (std::max)(size_t{ 1 }, hit.matches.size())
        && send(SCI_GETSELECTIONSTART, 0, 0) == _shownStop.selStart
        && send(SCI_GETSELECTIONEND, 0, 0) == _shownStop.selEnd;
}

// ------------------- Global Shortcut Actions -----------------

void ResultDock::focusDock()
{
    extern NppData g_nppData;
    if (!_hSci) return;

    // Show dock if hidden, then set keyboard focus to the Scintilla control
    ensureCreatedAndVisible(g_nppData);
    ::SetFocus(_hSci);
}

void ResultDock::gotoNextHit()
{
    gotoAdjacentHit(+1);
}

void ResultDock::gotoPrevHit()
{
    gotoAdjacentHit(-1);
}

void ResultDock::gotoAdjacentHit(int direction, bool focusEditor)
{
    if (!_hSci || _hits.empty()) return;

    Sci_Position curPos = send(SCI_GETCURRENTPOS, 0, 0);
    int curLine = static_cast<int>(send(SCI_LINEFROMPOSITION, curPos, 0));

    // Determine search block boundaries (navigate within one block only)
    const int searchHdrLevel = SC_FOLDLEVELBASE + static_cast<int>(LineLevel::SearchHdr);
    int blockStart = curLine;
    {
        int line = curLine;
        for (;;) {
            int level = static_cast<int>(send(SCI_GETFOLDLEVEL, line)) & SC_FOLDLEVELNUMBERMASK;
            if (level <= searchHdrLevel) { blockStart = line; break; }
            int parent = static_cast<int>(send(SCI_GETFOLDPARENT, line, 0));
            if (parent < 0 || parent == line) { blockStart = 0; break; }
            line = parent;
        }
    }
    int blockEnd = static_cast<int>(send(SCI_GETLASTCHILD, blockStart, searchHdrLevel));
    if (blockEnd < blockStart) blockEnd = static_cast<int>(send(SCI_GETLINECOUNT)) - 1;

    // Collect hit indices within this block's line range
    Sci_Position blockStartPos = send(SCI_POSITIONFROMLINE, blockStart, 0);
    Sci_Position blockEndPos = send(SCI_GETLINEENDPOSITION, blockEnd, 0);
    std::vector<size_t> blockHits;
    for (size_t i = 0; i < _hits.size(); ++i) {
        int dls = _hits[i].displayLineStart;
        if (dls >= static_cast<int>(blockStartPos) && dls <= static_cast<int>(blockEndPos))
            blockHits.push_back(i);
    }
    if (blockHits.empty()) return;

    // Every match of the block's lines is a stop, as in Notepad++'s search results
    const size_t n = blockHits.size();
    std::vector<size_t> counts;
    counts.reserve(n);
    for (size_t i : blockHits)
        counts.push_back((std::max)(size_t{ 1 }, _hits[i].matches.size()));
    auto blockLine = [&](size_t hitIndex) -> size_t {
        const auto it = std::lower_bound(blockHits.begin(), blockHits.end(), hitIndex);
        return (it != blockHits.end() && *it == hitIndex) ? static_cast<size_t>(it - blockHits.begin()) : SIZE_MAX;
    };

    // Go on from the match the dock shows, else from the caret or selection on a hit line, else from the
    // nearest hit line in the travel direction
    Sci_Position curLineStart = send(SCI_POSITIONFROMLINE, curLine, 0);
    auto curIt = _lineStartToHitIndex.find(static_cast<int>(curLineStart));
    const size_t shownLine = shownStopValid() ? blockLine(_shownStop.hit) : SIZE_MAX;
    const size_t caretLine = (curIt != _lineStartToHitIndex.end()) ? blockLine(static_cast<size_t>(curIt->second)) : SIZE_MAX;

    HitNavigation::Stop target{ (direction > 0) ? 0 : n - 1, 0 };
    if (shownLine != SIZE_MAX) {
        target = HitNavigation::step(counts, { shownLine, _shownStop.match }, direction);
    }
    else if (caretLine != SIZE_MAX) {
        // A selection is the current place: forward from its end, backward from its start
        Sci_Position from = send(direction > 0 ? SCI_GETSELECTIONEND : SCI_GETSELECTIONSTART, 0, 0);
        if (send(SCI_LINEFROMPOSITION, from, 0) != curLine) from = curPos;
        target = HitNavigation::stepFromCaret(counts, caretLine, navLine(_hSci, _hits[blockHits[caretLine]]),
            static_cast<int>(from - curLineStart), direction);
    }
    else {
        if (direction > 0) {
            for (size_t b = 0; b < n; ++b) {
                if (_hits[blockHits[b]].displayLineStart > static_cast<int>(curLineStart)) {
                    target.line = b;
                    break;
                }
            }
        }
        else {
            for (size_t b = n; b-- > 0;) {
                if (_hits[blockHits[b]].displayLineStart < static_cast<int>(curLineStart)) {
                    target.line = b;
                    break;
                }
            }
        }
        target.match = (direction > 0) ? 0 : counts[target.line] - 1;
    }

    const size_t hitIdx = blockHits[target.line];
    jumpToMatch(hitIdx, target.match, focusEditor);
    showStop(hitIdx, target.match, true);
    if (!focusEditor) ::SetFocus(_hSci);   // a tab switch may have taken it
}

ResultDock::CursorHitInfo ResultDock::getCurrentCursorHitInfo() const {
    CursorHitInfo info;
    if (!_hSci) return info;

    // Get current cursor position and line
    Sci_Position curPos = send(SCI_GETCURRENTPOS, 0, 0);
    int line = static_cast<int>(send(SCI_LINEFROMPOSITION, curPos, 0));
    Sci_Position lineStart = send(SCI_POSITIONFROMLINE, line, 0);

    // Lookup hit index from line start position
    auto it = _lineStartToHitIndex.find(static_cast<int>(lineStart));
    if (it == _lineStartToHitIndex.end()) return info;

    size_t hitIdx = it->second;
    if (hitIdx >= _hits.size()) return info;

    info.valid = true;
    info.hitIndex = hitIdx;

    return info;
}

ResultDock::BlockRange ResultDock::getBlockRangeForHit(size_t hitIndex) const
{
    BlockRange br;
    if (!_hSci || hitIndex >= _hits.size()) return br;

    int dls = _hits[hitIndex].displayLineStart;
    if (dls < 0) return br;

    int curLine = static_cast<int>(send(SCI_LINEFROMPOSITION, dls, 0));

    // Walk up to the SearchHeader via fold parents
    const int searchHdrLevel = SC_FOLDLEVELBASE + static_cast<int>(LineLevel::SearchHdr);
    int blockStartLine = curLine;
    {
        int line = curLine;
        for (;;) {
            int level = static_cast<int>(send(SCI_GETFOLDLEVEL, line)) & SC_FOLDLEVELNUMBERMASK;
            if (level <= searchHdrLevel) { blockStartLine = line; break; }
            int parent = static_cast<int>(send(SCI_GETFOLDPARENT, line, 0));
            if (parent < 0 || parent == line) { blockStartLine = 0; break; }
            line = parent;
        }
    }
    int blockEndLine = static_cast<int>(send(SCI_GETLASTCHILD, blockStartLine, searchHdrLevel));
    if (blockEndLine < blockStartLine)
        blockEndLine = static_cast<int>(send(SCI_GETLINECOUNT)) - 1;

    Sci_Position blockStartPos = send(SCI_POSITIONFROMLINE, blockStartLine, 0);
    Sci_Position blockEndPos = send(SCI_GETLINEENDPOSITION, blockEndLine, 0);

    // Find first and last hit index within this block
    br.first = _hits.size();
    br.last = 0;
    for (size_t i = 0; i < _hits.size(); ++i) {
        int d = _hits[i].displayLineStart;
        if (d >= static_cast<int>(blockStartPos) && d <= static_cast<int>(blockEndPos)) {
            if (i < br.first) br.first = i;
            br.last = i;
        }
    }
    br.valid = (br.first <= br.last);
    return br;
}

size_t ResultDock::getHitIndexAtLineStart(int lineStartPos) const
{
    auto it = _lineStartToHitIndex.find(lineStartPos);
    if (it == _lineStartToHitIndex.end()) return SIZE_MAX;

    size_t hitIdx = it->second;
    if (hitIdx >= _hits.size()) return SIZE_MAX;

    return hitIdx;
}

void ResultDock::rebuildHitLineIndex()
{
    _shownStop = {};   // the hit list changed
    _lineStartToHitIndex.clear();
    _lineStartToHitIndex.reserve(_hits.size());
    for (int i = 0; i < (int)_hits.size(); ++i)
    {
        const int pos = _hits[i].displayLineStart;
        if (pos >= 0) _lineStartToHitIndex[pos] = i;
    }
}

// --------------- Context Menu Command Handlers ------------

void ResultDock::copySelectedLines(HWND hSci) {

    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };

    auto indentOf = [](ResultDock::LineLevel lvl) -> int {
        return ResultDock::INDENT_SPACES[static_cast<int>(lvl)];
        };

    // determine selection range
    Sci_Position a = (Sci_Position)sendSci(SCI_GETSELECTIONNANCHOR);
    Sci_Position c = (Sci_Position)sendSci(SCI_GETCURRENTPOS);
    if (a > c) std::swap(a, c);
    int lineStart = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, a));
    int lineEnd = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, c));
    bool hasSel = (a != c);

    std::vector<std::wstring> out;

    if (hasSel) {                               // ----- selection mode
        for (int l = lineStart; l <= lineEnd; ++l) {
            std::string raw = lineBytes(sendSci, l);
            if (classify(raw) == LineKind::HitLine)
                out.emplace_back(stripHitPrefix(Encoding::utf8ToWString(raw)));
        }
    }
    else {                                    // ----- caret hierarchy walk
        int caretLine = lineStart;
        std::string rawCaret = lineBytes(sendSci, caretLine);
        LineKind kind = classify(rawCaret);

        auto pushHitsBelow = [&](int fromLine, int minIndent) {
            int total = static_cast<int>(sendSci(SCI_GETLINECOUNT));
            for (int l = fromLine; l < total; ++l) {
                std::string raw = lineBytes(sendSci, l);

                // stop when leaving the subtree
                if ((int)ResultDock::leadingSpaces(raw.c_str(), (int)raw.size()) <= minIndent &&
                    classify(raw) != LineKind::HitLine) break;

                if (classify(raw) == LineKind::HitLine)
                    out.emplace_back(stripHitPrefix(Encoding::utf8ToWString(raw)));
            }
            };

        switch (kind) {
        case LineKind::HitLine:
            out.emplace_back(stripHitPrefix(Encoding::utf8ToWString(rawCaret)));
            break;

        case LineKind::CritHdr:
            pushHitsBelow(caretLine + 1, indentOf(LineLevel::CritHdr));
            break;

        case LineKind::FileHdr:
            pushHitsBelow(caretLine + 1, indentOf(LineLevel::FileHdr));
            break;

        case LineKind::SearchHdr:
            pushHitsBelow(caretLine + 1, indentOf(LineLevel::SearchHdr));
            break;
        default: break;
        }
    }

    if (!out.empty()) {
        std::wstring joined;
        for (size_t i = 0; i < out.size(); ++i) {
            joined += out[i];
        }
        copyTextToClipboard(hSci, joined);
    }
}

void ResultDock::copyTextToClipboard(HWND owner, const std::wstring& wText) {
    if (!::OpenClipboard(owner)) return;
    ::EmptyClipboard();
    HGLOBAL hMem = ::GlobalAlloc(GMEM_MOVEABLE, (wText.size() + 1) * sizeof(wchar_t));
    if (hMem) {
        auto* buf = static_cast<wchar_t*>(::GlobalLock(hMem));
        std::copy(wText.c_str(), wText.c_str() + wText.size() + 1, buf);
        std::replace(buf, buf + wText.size(), L'\0', L' ');   // clipboard text would end at a NUL
        ::GlobalUnlock(hMem);
        ::SetClipboardData(CF_UNICODETEXT, hMem);
    }
    ::CloseClipboard();
}

void ResultDock::copySelectedPaths(HWND hSci) {
    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };

    Sci_Position a = (Sci_Position)sendSci(SCI_GETSELECTIONNANCHOR);
    Sci_Position c = (Sci_Position)sendSci(SCI_GETCURRENTPOS);
    if (a > c) std::swap(a, c);
    int lineStart = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, a));
    int lineEnd = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, c));
    bool hasSel = (a != c);

    std::vector<std::wstring> paths;
    std::unordered_set<std::wstring> seen;
    auto addUnique = [&](const std::wstring& p) { if (seen.insert(p).second) paths.push_back(p); };

    auto pushFileHdrsBelow = [&](int fromLine, int minIndent) {
        int total = static_cast<int>(sendSci(SCI_GETLINECOUNT));
        for (int l = fromLine; l < total; ++l) {
            std::string raw = lineBytes(sendSci, l);

            int indent = ResultDock::leadingSpaces(raw.c_str(), (int)raw.size());
            if (indent <= minIndent && classify(raw) != LineKind::HitLine) break;

            if (classify(raw) == LineKind::FileHdr)
                addUnique(pathFromFileHdr(Encoding::utf8ToWString(raw)));
        }
        };

    if (hasSel) {
        for (int l = lineStart; l <= lineEnd; ++l) {
            std::string raw = lineBytes(sendSci, l);
            LineKind k = classify(raw);

            if (k == LineKind::FileHdr)
                addUnique(pathFromFileHdr(Encoding::utf8ToWString(raw)));
            else if (k == LineKind::HitLine || k == LineKind::CritHdr) {
                int fLine = ancestorFileLine(hSci, l);
                if (fLine != -1)
                    addUnique(pathFromFileHdr(getLineW(hSci, fLine)));
            }
        }
    }
    else {
        int caretLine = lineStart;
        std::string raw = lineBytes(sendSci, caretLine);
        LineKind kind = classify(raw);

        switch (kind) {
        case LineKind::HitLine:
        case LineKind::CritHdr: {
            int fLine = ancestorFileLine(hSci, caretLine);
            if (fLine != -1)
                addUnique(pathFromFileHdr(getLineW(hSci, fLine)));
            break;
        }
        case LineKind::FileHdr:
            addUnique(pathFromFileHdr(Encoding::utf8ToWString(raw)));
            break;
        case LineKind::SearchHdr:
            pushFileHdrsBelow(caretLine + 1, 0);
            break;
        default: break;
        }
    }

    if (!paths.empty()) {
        std::wstring joined;
        for (size_t i = 0; i < paths.size(); ++i) {
            if (i) joined += L"\r\n";
            joined += paths[i];
        }
        copyTextToClipboard(hSci, joined);
    }
}

void ResultDock::openSelectedPaths(HWND hSci) {
    copySelectedPaths(hSci);   // copy first (UX)

    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };

    Sci_Position a = (Sci_Position)sendSci(SCI_GETSELECTIONNANCHOR);
    Sci_Position c = (Sci_Position)sendSci(SCI_GETCURRENTPOS);
    if (a > c) std::swap(a, c);
    int lineStart = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, a));
    int lineEnd = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, c));

    std::unordered_set<std::wstring> opened;

    for (int l = lineStart; l <= lineEnd; ++l) {
        std::string raw = lineBytes(sendSci, l);
        LineKind k = classify(raw);

        std::wstring p;
        if (k == LineKind::FileHdr) {
            p = pathFromFileHdr(Encoding::utf8ToWString(raw));
        }
        else if (k == LineKind::HitLine || k == LineKind::CritHdr) {
            int fLine = ancestorFileLine(hSci, l);
            if (fLine != -1)
                p = pathFromFileHdr(getLineW(hSci, fLine));
        }
        if (!p.empty() && opened.insert(p).second) {
            std::wstring openedPath;
            ensureFileOpenOrOfferCreate(p, openedPath);
        }
    }
}

void ResultDock::deleteSelectedItems(HWND hSci)
{
    auto& dock = ResultDock::instance();

    auto fn = (SciFnDirect)::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0);
    auto ptr = (sptr_t)::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0);
    auto sendSci = [&](UINT m, uptr_t w = 0, sptr_t l = 0)->sptr_t {
        return fn ? fn(ptr, m, w, l) : ::SendMessage(hSci, m, w, l);
        };

    // Determine anchor / caret lines
    Sci_Position a = (Sci_Position)sendSci(SCI_GETSELECTIONNANCHOR);
    Sci_Position c = (Sci_Position)sendSci(SCI_GETCURRENTPOS);
    if (a > c) std::swap(a, c);

    int firstLine = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, a));
    int lastLine = static_cast<int>(sendSci(SCI_LINEFROMPOSITION, c));
    bool hasSel = (a != c);

    // Build list of display-line ranges to delete
    struct DelRange { int first; int last; };
    std::vector<DelRange> ranges;

    auto subtreeEnd = [&](int fromLine, int minIndent) -> int {
        int total = static_cast<int>(sendSci(SCI_GETLINECOUNT));
        for (int l = fromLine; l < total; ++l) {
            std::string raw = lineBytes(sendSci, l);

            int indent = ResultDock::leadingSpaces(raw.c_str(), (int)raw.size());
            // stop when same-or-less indent and not a HitLine
            if (indent <= minIndent && classify(raw) != LineKind::HitLine)
                return l - 1;
        }
        return static_cast<int>(sendSci(SCI_GETLINECOUNT) - 1);
        };

    auto pushRange = [&](int f, int l) {
        if (ranges.empty() || f > ranges.back().last + 1)
            ranges.push_back({ f, l });
        else
            ranges.back().last = (std::max)(ranges.back().last, l);
        };

    if (hasSel) {
        for (int l = firstLine; l <= lastLine; ++l) {
            if (!ranges.empty() && l <= ranges.back().last) continue;

            std::string raw = lineBytes(sendSci, l);

            LineKind kind = classify(raw);
            int endLine = l;
            switch (kind) {
            case LineKind::HitLine:   endLine = l; break;
            case LineKind::CritHdr:   endLine = subtreeEnd(l + 1, INDENT_SPACES[(int)LineLevel::CritHdr]);  break;
            case LineKind::FileHdr:   endLine = subtreeEnd(l + 1, INDENT_SPACES[(int)LineLevel::FileHdr]);  break;
            case LineKind::SearchHdr: endLine = subtreeEnd(l + 1, INDENT_SPACES[(int)LineLevel::SearchHdr]); break;
            default:                  continue;
            }
            pushRange(l, endLine);
        }
    }
    else {
        std::string raw = lineBytes(sendSci, firstLine);

        LineKind kind = classify(raw);
        int endLine = firstLine;
        switch (kind) {
        case LineKind::HitLine:   endLine = firstLine; break;
        case LineKind::CritHdr:   endLine = subtreeEnd(firstLine + 1, INDENT_SPACES[(int)LineLevel::CritHdr]);  break;
        case LineKind::FileHdr:   endLine = subtreeEnd(firstLine + 1, INDENT_SPACES[(int)LineLevel::FileHdr]);  break;
        case LineKind::SearchHdr: endLine = subtreeEnd(firstLine + 1, INDENT_SPACES[(int)LineLevel::SearchHdr]); break;
        default: break;
        }
        pushRange(firstLine, endLine);
    }

    if (ranges.empty())
        return;

    // Delete ranges bottom-up so the ranges still to delete keep their line numbers
    std::sort(ranges.begin(), ranges.end(), [](auto& lhs, auto& rhs) {
        return lhs.first != rhs.first ? lhs.first < rhs.first : lhs.last < rhs.last;
        });

    for (auto it = ranges.rbegin(); it != ranges.rend(); ++it) {
        const int l0 = it->first;
        const int l1 = it->last;

        Sci_Position p0 = (Sci_Position)sendSci(SCI_POSITIONFROMLINE, l0);
        Sci_Position p1 = (Sci_Position)sendSci(SCI_GETLINEENDPOSITION, l1);

        // include trailing CRLF if not EOF
        const int totalLines = static_cast<int>(sendSci(SCI_GETLINECOUNT));
        if (l1 < totalLines - 1)
            p1 += 2;

        const int delta = (int)(p1 - p0);

        // remove hits inside [p0, p1)
        dock._hits.erase(
            std::remove_if(dock._hits.begin(), dock._hits.end(),
                [&](const Hit& h) { return h.displayLineStart >= (int)p0 && h.displayLineStart < (int)p1; }),
            dock._hits.end());
        // shift hits at/after p1 back by delta
        for (auto& h : dock._hits)
            if (h.displayLineStart >= (int)p1)
                h.displayLineStart -= delta;

        // per-range redraw/read-only toggling
        ::SendMessage(hSci, WM_SETREDRAW, FALSE, 0);
        sendSci(SCI_SETREADONLY, FALSE);
        sendSci(SCI_DELETERANGE, (uptr_t)p0, (sptr_t)delta);
        sendSci(SCI_SETREADONLY, TRUE);
        ::SendMessage(hSci, WM_SETREDRAW, TRUE, 0);
    }

    // Rebuild dock caches
    dock.rebuildFolding();
    dock.applyStyling();
    dock.rebuildHitLineIndex();

    // Force a synchronous repaint
    ::RedrawWindow(hSci, nullptr, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_ALLCHILDREN);
    ::UpdateWindow(hSci);
}

// -------------------- Callbacks/Subclassing ---------------

// Toggle fold on a header line: move cursor to start, toggle, reset scroll.
void ResultDock::toggleFoldAtLine(HWND hwnd, int line)
{
    const Sci_Position lineStart = (Sci_Position)::SendMessage(hwnd, SCI_POSITIONFROMLINE, line, 0);
    ::SendMessage(hwnd, SCI_SETEMPTYSELECTION, lineStart, 0);
    ::SendMessage(hwnd, SCI_SETXOFFSET, 0, 0);
    ::SendMessage(hwnd, SCI_TOGGLEFOLD, line, 0);
    ::SendMessage(hwnd, SCI_SETXOFFSET, 0, 0);
}

// Fold-margin click carrying Scintilla's native modifier semantics. The dock
// handles margin clicks itself, so Scintilla's own MarginClick never runs and
// the modifiers would otherwise be dropped:
//
//   plain       toggle this header only
//   Ctrl        toggle this header and every level below it
//   Shift       expand this header and every level below it
//   Ctrl+Shift  toggle every fold in the dock
//
// These are the same modifiers Notepad++'s Search results panel offers, where
// Ctrl-clicking a search header and then reopening it is how users fold a
// search down to its bare file list. "Collapse to file list" in the context
// menu does that in one step; this keeps the familiar mouse route working too.
void ResultDock::foldFromMarginClick(HWND hwnd, int line, bool ctrl, bool shift)
{
    const Sci_Position lineStart = (Sci_Position)::SendMessage(hwnd, SCI_POSITIONFROMLINE, line, 0);
    ::SendMessage(hwnd, SCI_SETEMPTYSELECTION, lineStart, 0);
    ::SendMessage(hwnd, SCI_SETXOFFSET, 0, 0);

    if (ctrl && shift) {
        ::SendMessage(hwnd, SCI_FOLDALL, SC_FOLDACTION_TOGGLE, 0);
    }
    else if (ctrl) {
        // SCI_FOLDCHILDREN is asymmetric: expanding propagates to every child
        // header, but contracting only hides the subtree - the child headers
        // keep their expanded flag, so reopening this node brings the whole
        // tree back instead of the next level only. Contract the flags first,
        // which is what makes "collapse, then reopen one level" land on a bare
        // file list the way it does after Fold All.
        if (!::SendMessage(hwnd, SCI_GETFOLDEXPANDED, line, 0)) {
            ::SendMessage(hwnd, SCI_FOLDCHILDREN, line, SC_FOLDACTION_EXPAND);
        }
        else {
            const int lastChild = static_cast<int>(::SendMessage(hwnd, SCI_GETLASTCHILD, line, -1));
            for (int l = lastChild; l > line; --l) {
                const int lv = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, l, 0));
                if ((lv & SC_FOLDLEVELHEADERFLAG) && ::SendMessage(hwnd, SCI_GETFOLDEXPANDED, l, 0))
                    ::SendMessage(hwnd, SCI_SETFOLDEXPANDED, l, FALSE);
            }
            ::SendMessage(hwnd, SCI_FOLDLINE, line, SC_FOLDACTION_CONTRACT);
        }
    }
    else if (shift) {
        ::SendMessage(hwnd, SCI_FOLDCHILDREN, line, SC_FOLDACTION_EXPAND);
    }
    else {
        ::SendMessage(hwnd, SCI_TOGGLEFOLD, line, 0);
    }

    ::SendMessage(hwnd, SCI_SETXOFFSET, 0, 0);
}

// Double-click or Enter on a dock line: jumps to the match at pos, else to the line's first one.
// Returns true if the line was a hit and navigation was initiated.
bool ResultDock::navigateFromDockPos(HWND hwnd, Sci_Position pos)
{
    const int dispLine = static_cast<int>(::SendMessage(hwnd, SCI_LINEFROMPOSITION, pos, 0));
    const int lineLen = static_cast<int>(::SendMessage(hwnd, SCI_LINELENGTH, dispLine, 0));
    if (lineLen <= 0) return false;

    std::string raw(lineLen, '\0');
    ::SendMessage(hwnd, SCI_GETLINE, dispLine, reinterpret_cast<LPARAM>(raw.data()));
    if (classify(raw) != LineKind::HitLine) return false;

    const Sci_Position lineStartPos = (Sci_Position)::SendMessage(hwnd, SCI_POSITIONFROMLINE, dispLine, 0);
    ResultDock& dock = instance();
    const size_t hitIndex = dock.getHitIndexAtLineStart(static_cast<int>(lineStartPos));
    if (hitIndex == SIZE_MAX) return false;

    // The kept match while the dock still shows it on this line, else the one at pos
    const size_t matchIndex = (dock.shownStopValid() && dock._shownStop.hit == hitIndex)
        ? dock._shownStop.match
        : HitNavigation::matchAt(navLine(hwnd, dock._hits[hitIndex]), static_cast<int>(pos - lineStartPos));

    // Preserve dock scroll position across navigation
    const int firstVisible = static_cast<int>(::SendMessage(hwnd, SCI_GETFIRSTVISIBLELINE, 0, 0));
    const bool jumped = dock.jumpToMatch(hitIndex, matchIndex, true);
    ::SendMessage(hwnd, SCI_SETFIRSTVISIBLELINE, firstVisible, 0);
    dock.showStop(hitIndex, matchIndex, false);
    return jumped;
}

LRESULT CALLBACK ResultDock::sciSubclassProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp)
{
    extern NppData g_nppData;

    // F4 or Shift+F4: the next or previous hit, the focus stays here
    if (const UINT step = stepMessage(); step != 0 && msg == step) {
        instance().gotoAdjacentHit(wp ? 1 : -1, false);
        return 0;
    }

    switch (msg) {
    case WM_LBUTTONDOWN: {
        // Check if click is in the fold margin (margin 2)
        int x = GET_X_LPARAM(lp);
        int y = GET_Y_LPARAM(lp);

        int margin0Width = static_cast<int>(::SendMessage(hwnd, SCI_GETMARGINWIDTHN, 0, 0));
        int margin1Width = static_cast<int>(::SendMessage(hwnd, SCI_GETMARGINWIDTHN, 1, 0));
        int margin2Width = static_cast<int>(::SendMessage(hwnd, SCI_GETMARGINWIDTHN, 2, 0));

        int foldMarginStart = margin0Width + margin1Width;
        int foldMarginEnd = foldMarginStart + margin2Width;

        if (x >= foldMarginStart && x < foldMarginEnd) {
            Sci_Position pos = (Sci_Position)::SendMessage(hwnd, SCI_POSITIONFROMPOINT, x, y);
            int line = static_cast<int>(::SendMessage(hwnd, SCI_LINEFROMPOSITION, pos, 0));
            int level = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, line, 0));

            if (level & SC_FOLDLEVELHEADERFLAG) {
                foldFromMarginClick(hwnd, line,
                    (wp & MK_CONTROL) != 0, (wp & MK_SHIFT) != 0);
                return 0;
            }
        }
        break;
    }

    case WM_NOTIFY: {
        NMHDR* hdr = reinterpret_cast<NMHDR*>(lp);
        if (hdr->code == DMN_CLOSE) {
            ::SendMessage(g_nppData._nppHandle, NPPM_DMMHIDE, 0, reinterpret_cast<LPARAM>(hwnd));
            return TRUE;
        }
        break;
    }

    case WM_LBUTTONDBLCLK:
    {
        const int x = LOWORD(lp);
        const int y = HIWORD(lp);
        const Sci_Position posInDock = (Sci_Position)::SendMessage(hwnd, SCI_POSITIONFROMPOINT, x, y);
        if (posInDock < 0) return 0;

        const int dispLine = static_cast<int>(::SendMessage(hwnd, SCI_LINEFROMPOSITION, posInDock, 0));

        const int level = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, dispLine, 0));
        if (level & SC_FOLDLEVELHEADERFLAG) {
            toggleFoldAtLine(hwnd, dispLine);
            return 0;
        }

        // The character under the mouse picks the match
        Sci_Position charPos = (Sci_Position)::SendMessage(hwnd, SCI_CHARPOSITIONFROMPOINT, x, y);
        if (::SendMessage(hwnd, SCI_LINEFROMPOSITION, charPos, 0) != dispLine) charPos = posInDock;
        navigateFromDockPos(hwnd, charPos);
        return 0;
    }

    case WM_TIMER:
    {
        if (wp == TIMER_ID)
        {
            ::KillTimer(hwnd, TIMER_ID);
            // Deferred jump from switchAndJump; dropped if another tab became active meanwhile
            const PendingJump jump = std::exchange(g_pending, PendingJump{});
            if (jump.active && isCurrentDocByFullPath(jump.path))
                navigateToHit(jump.hit, jump.focusEditor);
            return 0;
        }
        break;
    }

    case DMN_CLOSE:
        ::SendMessage(g_nppData._nppHandle, NPPM_DMMHIDE, 0, reinterpret_cast<LPARAM>(ResultDock::instance()._hDock));
        return TRUE;

    case WM_KEYDOWN: {
        if (wp == VK_ESCAPE) {
            // ESC hides the results panel
            ResultDock::instance().hide(g_nppData);
            return 0;
        }
        if (wp == VK_DELETE) {
            deleteSelectedItems(hwnd);
            return 0;
        }

        if (wp == VK_RETURN || wp == VK_SPACE) {
            Sci_Position pos = ::SendMessage(hwnd, SCI_GETCURRENTPOS, 0, 0);
            int line = static_cast<int>(::SendMessage(hwnd, SCI_LINEFROMPOSITION, pos, 0));
            int level = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, line, 0));

            if (level & SC_FOLDLEVELHEADERFLAG) {
                toggleFoldAtLine(hwnd, line);
                return 0;
            }

            // Enter on a hit line navigates to the match in the editor
            if (wp == VK_RETURN) {
                navigateFromDockPos(hwnd, pos);
                return 0;
            }
        }
        break;
    }

    case WM_NCDESTROY:
        if (_keyHook) {
            ::UnhookWindowsHookEx(_keyHook);
            _keyHook = nullptr;
        }
        _prevSciProc = nullptr;
        break;

    case WM_CONTEXTMENU: {
        // ignore clicks on Scintilla margins
        if (wp != reinterpret_cast<WPARAM>(hwnd)) return 0;

        HMENU hMenu = ::CreatePopupMenu();
        if (!hMenu) return 0;

        // helper: append menu entry with localisation
        auto add = [&](UINT id, const wchar_t* langID, UINT flags = MF_STRING) {
            std::wstring txt = LM.get(langID).empty()
                ? std::wstring(langID)
                : LM.get(langID);
            ::AppendMenuW(hMenu, flags, id, txt.c_str());
            };

        const bool hasSel =
            ::SendMessage(hwnd, SCI_GETSELECTIONSTART, 0, 0) !=
            ::SendMessage(hwnd, SCI_GETSELECTIONEND, 0, 0);

        // -------- menu order and separators ----------------

        add(IDM_RD_FOLD_ALL, L"rdmenu_fold_all");
        add(IDM_RD_UNFOLD_ALL, L"rdmenu_unfold_all");
        add(IDM_RD_COLLAPSE_FILES, L"rdmenu_collapse_files");
        ::AppendMenuW(hMenu, MF_SEPARATOR, 0, nullptr);
        UINT copyFlags = MF_STRING | (hasSel ? 0 : MF_GRAYED);
        add(IDM_RD_COPY_STD, L"rdmenu_copy_std", copyFlags);
        add(IDM_RD_COPY_LINES, L"rdmenu_copy_lines");
        add(IDM_RD_COPY_PATHS, L"rdmenu_copy_paths");
        add(IDM_RD_SELECT_ALL, L"rdmenu_select_all");
        add(IDM_RD_CLEAR_ALL, L"rdmenu_clear_all");
        ::AppendMenuW(hMenu, MF_SEPARATOR, 0, nullptr);

        add(IDM_RD_OPEN_PATHS, L"rdmenu_open_paths");
        ::AppendMenuW(hMenu, MF_SEPARATOR, 0, nullptr);

        add(IDM_RD_TOGGLE_WRAP, L"rdmenu_wrap",
            MF_STRING | (ResultDock::_wrapEnabled ? MF_CHECKED : 0));
        add(IDM_RD_TOGGLE_PURGE, L"rdmenu_purge",
            MF_STRING | (ResultDock::_purgeOnNextSearch ? MF_CHECKED : 0));

        // show the popup
        POINT pt{ LOWORD(lp), HIWORD(lp) };
        ::TrackPopupMenu(hMenu, TPM_LEFTALIGN | TPM_RIGHTBUTTON, pt.x, pt.y, 0, hwnd, nullptr);
        ::DestroyMenu(hMenu);
        return 0;
    }

    case WM_COMMAND:
    {
        switch (LOWORD(wp))
        {
            // ── fold / unfold ─────────────────────────────
        case IDM_RD_FOLD_ALL:
        {
            const int lineCount = static_cast<int>(::SendMessage(hwnd, SCI_GETLINECOUNT, 0, 0));

            for (int line = lineCount - 1; line >= 0; --line)
            {
                const int level = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, line, 0));
                if (level & SC_FOLDLEVELHEADERFLAG)
                {
                    if (::SendMessage(hwnd, SCI_GETFOLDEXPANDED, line, 0))
                    {
                        ::SendMessage(hwnd, SCI_SETFOLDEXPANDED, line, FALSE);
                        ::SendMessage(hwnd, SCI_FOLDLINE, line, SC_FOLDACTION_CONTRACT);
                    }
                }
            }
            return 0;
        }

        case IDM_RD_UNFOLD_ALL:
            ::SendMessage(hwnd, SCI_FOLDALL, SC_FOLDACTION_EXPAND, 0);
            return 0;

        case IDM_RD_COLLAPSE_FILES:
        {
            // File list view: collapse everything below the file names, so a
            // search block shows only its file headers with their hit counts.
            //
            // Search headers are deliberately left alone: with purge off the
            // dock stacks several blocks and prependBlock() collapses the
            // previous one, so expanding them here would resurrect older
            // blocks the user never asked to reopen. A collapsed block simply
            // stays collapsed - one click on its "+" then shows the file list,
            // because its inner headers are already contracted.
            const int lineCount = static_cast<int>(::SendMessage(hwnd, SCI_GETLINECOUNT, 0, 0));
            const int BASE = SC_FOLDLEVELBASE;

            for (int line = lineCount - 1; line >= 0; --line)
            {
                const int level = static_cast<int>(::SendMessage(hwnd, SCI_GETFOLDLEVEL, line, 0));
                if (!(level & SC_FOLDLEVELHEADERFLAG)) continue;

                const int depth = (level & SC_FOLDLEVELNUMBERMASK) - BASE;
                if (depth <= static_cast<int>(ResultDock::LineLevel::SearchHdr)) continue;

                if (::SendMessage(hwnd, SCI_GETFOLDEXPANDED, line, 0)) {
                    ::SendMessage(hwnd, SCI_SETFOLDEXPANDED, line, FALSE);
                    ::SendMessage(hwnd, SCI_FOLDLINE, line, SC_FOLDACTION_CONTRACT);
                }
            }
            return 0;
        }

            // ── copy ──────────────────────────────────────
        case IDM_RD_COPY_STD:
            ::SendMessage(hwnd, SCI_COPY, 0, 0);
            return 0;

        case IDM_RD_COPY_LINES:
            copySelectedLines(hwnd);
            return 0;

        case IDM_RD_COPY_PATHS:
            copySelectedPaths(hwnd);
            return 0;

            // ── select / clear ────────────────────────────
        case IDM_RD_SELECT_ALL:
            ::SendMessage(hwnd, SCI_SELECTALL, 0, 0);
            return 0;

        case IDM_RD_CLEAR_ALL:
            ResultDock::instance().clear();
            return 0;

            // ── open paths ─────────────────────────
        case IDM_RD_OPEN_PATHS:
            openSelectedPaths(hwnd);
            return 0;

            // ── toggle word-wrap ──────────────────────────
        case IDM_RD_TOGGLE_WRAP:
            ResultDock::_wrapEnabled = !ResultDock::_wrapEnabled;
            ::SendMessage(hwnd, SCI_SETWRAPMODE,
                ResultDock::_wrapEnabled ? SC_WRAP_WHITESPACE : SC_WRAP_NONE, 0);
            return 0;

            // ── toggle purge-flag ─────────────────────────
        case IDM_RD_TOGGLE_PURGE:
            ResultDock::_purgeOnNextSearch = !ResultDock::_purgeOnNextSearch;
            return 0;
        }

        // Unknown command: not ours → let Scintilla / default proc handle it.
        break;
    }

    }

    return _prevSciProc
        ? ::CallWindowProc(_prevSciProc, hwnd, msg, wp, lp)
        : ::DefWindowProc(hwnd, msg, wp, lp);
}

// F4 and Shift+F4 typed in the dock would run Notepad++'s own shortcut: they become a step message for
// the dock before Notepad++ translates them
LRESULT CALLBACK ResultDock::keyHookProc(int code, WPARAM wParam, LPARAM lParam)
{
    MSG* msg = reinterpret_cast<MSG*>(lParam);
    if (code == HC_ACTION && wParam == PM_REMOVE && msg && msg->message == WM_KEYDOWN && msg->wParam == VK_F4
        && msg->hwnd && msg->hwnd == instance()._hSci && stepMessage() != 0 && !(::GetKeyState(VK_CONTROL) & 0x8000)) {
        msg->message = stepMessage();
        msg->wParam = (::GetKeyState(VK_SHIFT) & 0x8000) ? 0 : 1;
        msg->lParam = 0;
    }
    return ::CallNextHookEx(_keyHook, code, wParam, lParam);
}

// ------------------- Color Utilities ----------------------

COLORREF ResultDock::hslToRGB(double hue01, double s, double l)
{
    // Clamp saturation and lightness
    s = (std::max)(TUNE_SAT_MIN, (std::min)(TUNE_SAT_MAX, s));
    l = (std::max)(TUNE_LIT_MIN, (std::min)(TUNE_LIT_MAX, l));

    auto hueToRGB = [](double p, double q, double t) -> double {
        if (t < 0.0) t += 1.0;
        if (t > 1.0) t -= 1.0;
        if (t < 1.0 / 6.0) return p + (q - p) * 6.0 * t;
        if (t < 1.0 / 2.0) return q;
        if (t < 2.0 / 3.0) return p + (q - p) * (2.0 / 3.0 - t) * 6.0;
        return p;
        };

    double r, g, b;
    if (s < 0.001) {
        r = g = b = l;
    }
    else {
        double q = l < 0.5 ? l * (1.0 + s) : l + s - l * s;
        double p = 2.0 * l - q;
        r = hueToRGB(p, q, hue01 + 1.0 / 3.0);
        g = hueToRGB(p, q, hue01);
        b = hueToRGB(p, q, hue01 - 1.0 / 3.0);
    }

    return RGB(
        static_cast<BYTE>(r * 255.0 + 0.5),
        static_cast<BYTE>(g * 255.0 + 0.5),
        static_cast<BYTE>(b * 255.0 + 0.5)
    );
}

COLORREF ResultDock::generateColorFromText(const std::wstring& text, bool darkMode)
{
    // MurmurHash3-inspired mixing for excellent bit distribution
    unsigned long h = 0;
    for (wchar_t c : text) {
        h ^= static_cast<unsigned long>(c);
        h *= 0x5bd1e995UL;
        h ^= h >> 15;
    }
    // Final mixing
    h ^= h >> 16;
    h *= 0x85ebca6bUL;
    h ^= h >> 13;
    h *= 0xc2b2ae35UL;
    h ^= h >> 16;

    // Golden Ratio for optimal hue distribution
    // This guarantees that consecutive hashes produce well-spaced hues
    constexpr double GOLDEN_RATIO = 0.618033988749895;
    double hue01 = fmod(h * GOLDEN_RATIO, 1.0);

    // Base saturation and lightness
    double saturation = darkMode ? TUNE_SAT_DARK : TUNE_SAT_LIGHT;
    double lightness = darkMode ? TUNE_LIT_DARK : TUNE_LIT_LIGHT;

    // Add slight variation based on different hash bits (makes colors more unique)
    double satVar = (((h >> 8) & 0xFF) / 255.0 - 0.5) * 2.0 * TUNE_SAT_VAR;
    double litVar = (((h >> 16) & 0xFF) / 255.0 - 0.5) * 2.0 * TUNE_LIT_VAR;

    saturation += satVar;
    lightness += litVar;

    // ── Perceptual lightness correction per hue region ──
    // Human vision perceives equal HSL lightness very differently across hues:
    // Yellow/Green appears too bright, Blue/Violet appears too dark,
    // Red appears aggressive. Correct to achieve uniform perceived brightness.
    const double hueDeg = hue01 * 360.0;

    if (hueDeg >= 40.0 && hueDeg < 110.0) {
        // Yellow–Green zone: reduce lightness (perceptually too bright)
        double t = (hueDeg - 40.0) / 70.0;                 // 0..1 across zone
        double peak = 1.0 - (2.0 * t - 1.0) * (2.0 * t - 1.0);  // bell: 0 at edges, 1 at center
        lightness -= 0.07 * peak;
        // Yellow core (50-70°): also desaturate slightly to avoid neon effect
        if (hueDeg >= 50.0 && hueDeg < 70.0) {
            double yt = 1.0 - fabs(hueDeg - 60.0) / 10.0;  // peak at 60°
            saturation -= 0.08 * yt;
        }
    }
    else if (hueDeg >= 210.0 && hueDeg < 280.0) {
        // Blue–Violet zone: increase lightness (perceptually too dark)
        double t = (hueDeg - 210.0) / 70.0;
        double peak = 1.0 - (2.0 * t - 1.0) * (2.0 * t - 1.0);  // bell: 0 at edges, 1 at center
        lightness += 0.06 * peak;
    }
    else if (hueDeg >= 330.0 || hueDeg < 15.0) {
        // Red zone: slightly desaturate (perceptually aggressive)
        double t = (hueDeg >= 330.0) ? (hueDeg - 330.0) / 30.0
            : (hueDeg + 30.0) / 45.0;
        double peak = 1.0 - (2.0 * t - 1.0) * (2.0 * t - 1.0);
        saturation -= 0.06 * peak;
    }

    return hslToRGB(hue01, saturation, lightness);
}

void ResultDock::defineSlotColor(int slotIndex, COLORREF color)
{
    // 1. Save to internal map
    if (slotIndex < 0 || slotIndex >= MAX_ENTRY_COLORS) return;  // Bounds check
    _slotToColor[slotIndex] = static_cast<int>(color);

    // 2. Apply configuration immediately to Scintilla
    // This is crucial because clear() might have reset the indicators,
    // and we need them ready BEFORE we start adding text.
    styleEntryIndicator(slotIndex, color, contentTheme());
}

// A slot's fill under the hits: the alpha of light or dark themes, lowered where the text would lose contrast
void ResultDock::styleEntryIndicator(int slotIndex, COLORREF color, const EditorPalette::Theme& theme) const
{
    if (!_hSci || slotIndex < 0 || slotIndex >= MAX_ENTRY_COLORS) return;
    const int indicID = INDIC_ENTRY_BG_BASE + slotIndex;
    const int bgAlpha = theme.dark ? ENTRY_BG_ALPHA_DARK : ENTRY_BG_ALPHA_LIGHT;

    send(SCI_INDICSETSTYLE, indicID, INDIC_ROUNDBOX);
    send(SCI_INDICSETFORE, indicID, color);
    send(SCI_INDICSETALPHA, indicID, EditorPalette::fillAlpha(color, bgAlpha, theme));
    send(SCI_INDICSETOUTLINEALPHA, indicID, theme.dark ? ENTRY_OUTLINE_ALPHA_DARK : ENTRY_OUTLINE_ALPHA_LIGHT);
    send(SCI_INDICSETUNDER, indicID, TRUE);
}

EditorPalette::Theme ResultDock::contentTheme()
{
    return NppStyleKit::ThemeUtils::editorTheme(g_nppData._scintillaMainHandle);
}