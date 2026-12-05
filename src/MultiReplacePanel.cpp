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

#define NOMINMAX

// Own header
#include "MultiReplacePanel.h"

// Project headers
#include "AtomicFile.h"
#include "BatchUIGuard.h"
#include "InputBlock.h"
#include "CsvLine.h"
#include "ConfigManager.h"
#include "CsvListFormat.h"
#include "ListCodec.h"
#include "DirectoryWalk.h"
#include "DPIManager.h"
#include "Encoding.h"
#include "ExtendedEscapes.h"
#include "FileDialogUtil.h"
#include "FileLoad.h"
#include "FileLoadPool.h"
#include "HiddenSciGuard.h"
#include "LanguageManager.h"
#include "language_mapping.h"
#include "LineOrder.h"
#include "ListOrder.h"
#include "LiteralPrefilter.h"
#include "menuCmdID.h"
#include "MultiReplaceConfigDialog.h"
#include "Notepad_plus_msgs.h"
#include "NppStyleKit.h"
#include "NumericToken.h"
#include "OnePassHits.h"
#include "PluginDefinition.h"
#include "ResultDock.h"
#include "Scintilla.h"
#include "StaticDialog/StaticDialog.h"
#include "StringUtils.h"
#include "UndoRedoManager.h"

// Standard library
#include <algorithm>
#include <bitset>
#include <cctype>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <map>
#include <numeric>
#include <regex>
#include <system_error>
#include <set>
#include <sstream>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

// Windows
#include <sdkddkver.h>
#include <windows.h>
#include <Commctrl.h>
#include <uxtheme.h>
#include <shlwapi.h>
#include <dwmapi.h>
#pragma comment(lib, "uxtheme.lib")
#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "dwmapi.lib")

static LanguageManager& LM = LanguageManager::instance();
static ConfigManager& CFG = ConfigManager::instance();
static UndoRedoManager& URM = UndoRedoManager::instance();

// Owner pointer used by the global mouse hook installed during inline
// tab rename. Only one rename can be active at a time, so a single
// pointer is enough.
MultiReplace* MultiReplace::_tabRenameHookOwner = nullptr;
namespace SU = StringUtils;
extern MultiReplaceConfigDialog _MultiReplaceConfig;

// Case-insensitive UTF-8 path comparison (Windows paths are case-insensitive)
static inline bool pathsEqualUtf8(const std::string& a, const std::string& b) {
    return _stricmp(a.c_str(), b.c_str()) == 0;
}

namespace {
    // Field delimiter for the plain "CSV (Excel)" dialect on write. An
    // explicit [List] PlainCsvDelimiter in the INI wins; otherwise the
    // Windows list separator is used (DE -> ';', US -> ','), so the file
    // matches what the local spreadsheet expects. Only ',' and ';' are
    // honored; anything else falls back to comma.
    wchar_t resolvePlainCsvDelimiter() {
        // Explicit ',' or ';' in the INI wins. "auto" (or a missing/empty
        // key) means follow the Windows list separator.
        const std::wstring fromIni = CFG.readString(L"List", L"PlainCsvDelimiter", L"auto");
        if (fromIni == L",") return L',';
        if (fromIni == L";") return L';';
        // Windows list separator (LOCALE_SLIST) can be up to four chars and
        // is comma in US locales, semicolon in DE and many others. Treat the
        // separator as semicolon if the locale value contains one.
        wchar_t sep[8] = L",";
        if (GetLocaleInfoW(LOCALE_USER_DEFAULT, LOCALE_SLIST, sep, 8) != 0) {
            for (const wchar_t* p = sep; *p; ++p) {
                if (*p == L';') return L';';
            }
        }
        return L',';
    }

    // [ReplaceInFiles] LoadThreads: "auto" (anything but a number) is -1, else 0 to FileLoadPool::MAX_WORKERS
    int parseLoadThreads(const std::wstring& value) {
        try {
            const int n = std::stoi(value);
            return (n < 0) ? -1 : (std::min)(n, static_cast<int>(FileLoadPool::MAX_WORKERS));
        }
        catch (...) {
            return -1;
        }
    }

    // The concrete on-disk format a save should produce.
    // Format derived from a path's extension by resolveFormat().
    struct FileFormat {
        CsvListFormat::Dialect dialect = CsvListFormat::Dialect::Mr;
        bool    hasSettingsBlock = true;
        bool    isInternalSnapshot = false;
        wchar_t delimiter = L',';
    };

    // Lowercased file extension without the dot ("" if none).
    std::wstring lowerExtension(const std::wstring& path) {
        const size_t dot = path.find_last_of(L'.');
        if (dot == std::wstring::npos) return std::wstring();
        std::wstring ext = path.substr(dot + 1);
        for (wchar_t& c : ext) {
            if (c >= L'A' && c <= L'Z') c = c + (L'a' - L'A');
        }
        return ext;
    }

    // Force the extension to match the picked save filter (1 = .mrl,
    // 2 = CSV Excel .csv, 3 = All Files), the way Word/Excel do it: the
    // chosen file type wins and rewrites a mismatched or missing extension.
    // "All Files" forces nothing - whatever the user typed stands.
    std::wstring applyExtensionForFilter(const std::wstring& path, int filterIndex) {
        const std::wstring* wanted = nullptr;
        static const std::wstring mrl = L"mrl";
        static const std::wstring csv = L"csv";
        if (filterIndex == 1) wanted = &mrl;
        else if (filterIndex == 2) wanted = &csv;
        if (!wanted) return path;  // All Files or unknown: leave as-is

        if (lowerExtension(path) == *wanted) return path;
        const size_t dot = path.find_last_of(L'.');
        const size_t slash = path.find_last_of(L"\\/");
        // Replace an existing extension only when the dot is part of the
        // file name (after the last separator), else just append.
        if (dot != std::wstring::npos && (slash == std::wstring::npos || dot > slash)) {
            return path.substr(0, dot + 1) + *wanted;
        }
        return path + L"." + *wanted;
    }

    // [v5-legacy] Peek the first line for the old "Use Variables" column.
    // It marks a V5 internal-format file regardless of extension; the
    // internal format is always comma-separated with bare column names.
    bool firstLineHasLegacyUseVariablesHeader(const std::wstring& text) {
        const std::wstring firstLine = text.substr(0, text.find_first_of(L"\r\n"));
        std::vector<std::wstring> cells;
        std::wstringstream stream(firstLine);
        for (std::wstring cell; std::getline(stream, cell, L','); )
            cells.push_back(cell);
        return ListCodec::hasLegacyUseVariablesHeader(cells);
    }

    FileFormat resolveFormat(const std::wstring& path) {
        const std::wstring ext = lowerExtension(path);
        FileFormat fmt;
        if (ext == L"mrl") {
            return fmt;
        }
        if (ext == L"mrtab") {
            fmt.hasSettingsBlock = false;
            fmt.isInternalSnapshot = true;
            return fmt;
        }
        fmt.dialect = CsvListFormat::Dialect::Rfc4180;
        fmt.hasSettingsBlock = false;
        fmt.delimiter = resolvePlainCsvDelimiter();
        return fmt;
    }
}  // namespace


// Pointer-sized BufferID
using BufferId = UINT_PTR;

// Async leave-clean state machine
static BufferId g_prevBufId = 0;    // last active buffer (source)
static BufferId g_returnBufId = 0;    // where we must end up
static BufferId g_pendingCleanId = 0;    // buffer we still need to clean
static bool     g_cleanInProgress = false;

namespace {
    // The wait cursor while Flow Tabs work through a large document
    class WaitCursor {
        HCURSOR _previous;
    public:
        WaitCursor() : _previous(::SetCursor(::LoadCursor(nullptr, IDC_WAIT))) {}
        ~WaitCursor() { ::SetCursor(_previous); }
        WaitCursor(const WaitCursor&) = delete;
        WaitCursor& operator=(const WaitCursor&) = delete;
    };
}

// Static member: thread-local message filter hook for Alt+Up/Down
HHOOK MultiReplace::_hMsgFilterHook = nullptr;
HHOOK MultiReplace::_hTandemSnapKeyHook = nullptr;

// A Flow Tabs undo marker reached by undo or redo: replayed once Scintilla has finished the step
static constexpr UINT WM_FLOWTAB_UNDO = WM_APP + 4;
static constexpr UINT_PTR NPP_SUBCLASS_ID = 0x4D52;   // the Notepad++ window, for Save a Copy As
static constexpr UINT WM_TANDEM_SNAP = WM_APP + 5;    // LL hook -> snap the pair
static constexpr UINT WM_REPLACE_MARKS_STROKE = WM_APP + 6;   // the views have their new DPI: the marks follow it
HHOOK MultiReplace::_hGetMsgHook = nullptr;

LRESULT CALLBACK MultiReplace::MsgFilterHookProc(int nCode, WPARAM wParam, LPARAM lParam) {
    if (nCode >= 0 && instance && instance->_hSelf) {
        MSG* pMsg = reinterpret_cast<MSG*>(lParam);

        // Track Ctrl+Shift for momentary bypass: while held, the list-vs-input
        // mode is flipped (active list becomes input fields, dimmed/inactive
        // list becomes momentarily active). Only fires when the list is
        // visible; on a collapsed list it would be confusing to announce or
        // act on a state the user cannot see.
        const bool listVisible = instance->useListEnabled || instance->keepListVisible;
        if (pMsg->wParam == VK_SHIFT) {
            if (pMsg->message == WM_KEYDOWN && (GetKeyState(VK_CONTROL) & 0x8000)) {
                if (!instance->_altBypassActive && listVisible) {
                    instance->_altBypassActive = true;
                    InvalidateRect(instance->_replaceListView, nullptr, TRUE);
                    instance->showStatusMessage(
                        instance->useListEnabled ? LM.get(L"status_disable_list")
                        : instance->buildListEnableStatus(),
                        MessageStatus::Info);
                }
            }
            else if (pMsg->message == WM_KEYUP) {
                if (instance->_altBypassActive) {
                    instance->_altBypassActive = false;
                    InvalidateRect(instance->_replaceListView, nullptr, TRUE);
                    if (listVisible) {
                        instance->showStatusMessage(
                            instance->useListEnabled ? instance->buildListEnableStatus()
                            : LM.get(L"status_disable_list"),
                            MessageStatus::Info);
                    }
                }
            }
        }
        if (pMsg->wParam == VK_CONTROL) {
            if (pMsg->message == WM_KEYUP) {
                if (instance->_altBypassActive) {
                    instance->_altBypassActive = false;
                    InvalidateRect(instance->_replaceListView, nullptr, TRUE);
                    if (listVisible) {
                        instance->showStatusMessage(
                            instance->useListEnabled ? instance->buildListEnableStatus()
                            : LM.get(L"status_disable_list"),
                            MessageStatus::Info);
                    }
                }
            }
        }

        if (pMsg->message == WM_KEYDOWN && pMsg->wParam == 'H'
            && (GetKeyState(VK_CONTROL) & 0x8000)
            && (GetKeyState(VK_SHIFT) & 0x8000)) {
            // Pickup only with its option on and the panel visible and not frozen; otherwise the key reaches N++
            if (pickupSelection && instance->_hSelf && IsWindowVisible(instance->_hSelf)
                && IsWindowEnabled(GetDlgItem(instance->_hSelf, IDC_FIND_EDIT))) {
                instance->pickupSelectionIntoFindEdit();
                pMsg->message = WM_NULL;
                return 1;
            }
        }

        // Ctrl+L: Toggle list collapse/expand (focus-independent within panel, not while frozen)
        if (pMsg->message == WM_KEYDOWN && pMsg->wParam == 'L' && (GetKeyState(VK_CONTROL) & 0x8000)) {
            HWND hFocus = GetFocus();
            if (hFocus && (hFocus == instance->_hSelf || IsChild(instance->_hSelf, hFocus))
                && IsWindowEnabled(GetDlgItem(instance->_hSelf, IDC_USE_LIST_BUTTON))) {
                SendMessage(instance->_hSelf, WM_COMMAND, MAKEWPARAM(IDC_USE_LIST_BUTTON, BN_CLICKED), 0);
                pMsg->message = WM_NULL;
                return 1;
            }
        }

        // Enter and Esc in the list search bar, F3 in the panel; Shift turns the direction
        if (pMsg->message == WM_KEYDOWN
            && (pMsg->wParam == VK_RETURN || pMsg->wParam == VK_ESCAPE || pMsg->wParam == VK_F3)
            && !(GetKeyState(VK_CONTROL) & 0x8000)
            && instance->handlePanelSearchKey(pMsg->wParam, (GetKeyState(VK_SHIFT) & 0x8000) != 0)) {
            pMsg->message = WM_NULL;
            return 1;
        }

        // History keys in a Find/Replace/Filter/Dir combo edit. Arrows remember unsaved
        // typed text (never inserted into the list) so arrow-up past the top entry
        // restores it; only the top edge is special.
        if (pMsg->message == WM_KEYDOWN
            && (pMsg->wParam == VK_DOWN || pMsg->wParam == VK_UP || pMsg->wParam == VK_DELETE)
            && !(GetKeyState(VK_MENU) & 0x8000)
            && !(GetKeyState(VK_CONTROL) & 0x8000)) {
            HWND hFocus = GetFocus();
            const int combos[] = { IDC_FIND_EDIT, IDC_REPLACE_EDIT, IDC_FILTER_EDIT, IDC_DIR_EDIT };
            for (int id : combos) {
                HWND hCombo = GetDlgItem(instance->_hSelf, id);
                COMBOBOXINFO cbi{}; cbi.cbSize = sizeof(cbi);
                if (!hCombo || !GetComboBoxInfo(hCombo, &cbi) || cbi.hwndItem != hFocus)
                    continue;

                const LRESULT cursel = SendMessage(hCombo, CB_GETCURSEL, 0, 0);

                if (pMsg->wParam == VK_DELETE) {
                    // In the open list Delete removes the highlighted entry, as in Notepad++; otherwise it edits the text
                    if (cursel == CB_ERR || !SendMessage(hCombo, CB_GETDROPPEDSTATE, 0, 0))
                        break;
                    const LRESULT remaining = SendMessage(hCombo, CB_DELETESTRING, static_cast<WPARAM>(cursel), 0);
                    SendMessage(hCombo, CB_SHOWDROPDOWN, FALSE, 0);   // reopened, the list fits the entries left
                    if (remaining > 0) {
                        SendMessage(hCombo, CB_SETCURSEL, static_cast<WPARAM>(std::min(cursel, remaining - 1)), 0);
                        SendMessage(hCombo, CB_SHOWDROPDOWN, TRUE, 0);
                    }
                    pMsg->message = WM_NULL;
                    return 1;
                }

                if (pMsg->wParam == VK_DOWN && cursel == CB_ERR) {
                    // Remember unsaved text before navigation overwrites it.
                    const int len = static_cast<int>(SendMessage(hCombo, WM_GETTEXTLENGTH, 0, 0));
                    std::vector<wchar_t> buf(static_cast<size_t>(len) + 1);
                    SendMessage(hCombo, WM_GETTEXT, buf.size(), reinterpret_cast<LPARAM>(buf.data()));
                    instance->_rememberedComboText[hCombo] = std::wstring(buf.data());
                    // do not consume: let Windows move to the first list entry
                }
                else if (pMsg->wParam == VK_UP && cursel == 0) {
                    // Top edge: restore remembered text instead of clamping.
                    auto it = instance->_rememberedComboText.find(hCombo);
                    const std::wstring restore = (it != instance->_rememberedComboText.end()) ? it->second : L"";
                    SendMessage(hCombo, CB_SETCURSEL, static_cast<WPARAM>(-1), 0);
                    SetWindowTextW(hCombo, restore.c_str());
                    SendMessage(hCombo, CB_SETEDITSEL, 0, MAKELPARAM(-1, -1));
                    pMsg->message = WM_NULL;
                    return 1;
                }
                else if (pMsg->wParam == VK_UP && cursel == CB_ERR) {
                    // Already at the text: stop, do not let Windows re-enter the list.
                    pMsg->message = WM_NULL;
                    return 1;
                }
                break;
            }
        }

        if (pMsg->message == WM_SYSKEYDOWN && (GetKeyState(VK_MENU) & 0x8000)) {
            // Only intercept when focus is inside our panel and the list is not frozen
            HWND hFocus = GetFocus();
            if (hFocus && (hFocus == instance->_hSelf || IsChild(instance->_hSelf, hFocus))
                && IsWindowEnabled(instance->_replaceListView)) {
                if (pMsg->wParam == VK_UP) {
                    // Alt+Up: Transfer selected row -> input fields
                    int iItem = ListView_GetNextItem(instance->_replaceListView, -1, LVNI_SELECTED);
                    if (iItem >= 0) {
                        NMITEMACTIVATE nmia{};
                        nmia.iItem = iItem;
                        instance->handleCopyBack(&nmia);
                    }
                    pMsg->message = WM_NULL;  // Consume the message
                    return 1;                 // Prevent IsDialogMessage from processing it
                }
                if (pMsg->wParam == VK_DOWN) {
                    // Alt+Down: Transfer input fields -> selected rows
                    instance->handleUpdateFromFields();
                    pMsg->message = WM_NULL;
                    return 1;
                }
            }
        }
    }
    return CallNextHookEx(_hMsgFilterHook, nCode, wParam, lParam);
}

LRESULT CALLBACK MultiReplace::GetMsgHookProc(int nCode, WPARAM wParam, LPARAM lParam) {
    if (nCode >= 0 && wParam == PM_REMOVE && instance && instance->_hSelf && instance->isWindowOpen) {
        const MSG* pMsg = reinterpret_cast<const MSG*>(lParam);
        if (pMsg && pMsg->message == WM_KEYDOWN) {
            const bool ctrl = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
            const bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;
            const bool isUndo = ctrl && pMsg->wParam == 'Z' && !shift;
            const bool isRedo = (ctrl && pMsg->wParam == 'Y') || (ctrl && shift && pMsg->wParam == 'Z');
            if ((isUndo || isRedo) && !instance->m_flowTabsReplays.empty()) {
                // Replay pending Flow Tabs markers before this key reaches
                // Scintilla, so rapid undo/redo presses stay in order.
                ::SendMessage(instance->_hSelf, WM_FLOWTAB_UNDO, 0, 0);
            }
        }
    }
    return CallNextHookEx(_hGetMsgHook, nCode, wParam, lParam);
}

void MultiReplace::processContainerUndo(SCNotification* notifyCode) {
    if (!notifyCode || !ColumnTabs::Aligner::isMarker(notifyCode->token))
        return;
    if (!instance || !instance->_hSelf)
        return;

    // Scintilla is inside the undo step: the padding can only change once it returned
    const HWND view = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    const auto document = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETDOCPOINTER, 0, 0));
    const bool undo = (notifyCode->modificationType & SC_PERFORMED_UNDO) != 0;
    // A document in both views reports the marker twice: it is replayed once
    std::vector<FlowTabsReplay>& replays = instance->m_flowTabsReplays;
    if (!replays.empty() && replays.back().document == document && replays.back().token == notifyCode->token
        && replays.back().undo == undo)
        return;
    replays.push_back({ view, document, notifyCode->token, undo });
    ::PostMessage(instance->_hSelf, WM_FLOWTAB_UNDO, 0, 0);
}

// The same change reported by the second view of a document in both views
bool MultiReplace::isRepeatedChange(const SCNotification* notifyCode)
{
    struct Change {
        std::intptr_t document = 0;
        int type = 0;
        Sci_Position position = -1;
        Sci_Position length = 0;
        Sci_Position documentLength = -1;
    };
    static Change last;
    const HWND view = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    const Change change{ static_cast<std::intptr_t>(::SendMessage(view, SCI_GETDOCPOINTER, 0, 0)),
        notifyCode->modificationType & (SC_MOD_INSERTTEXT | SC_MOD_DELETETEXT), notifyCode->position, notifyCode->length,
        static_cast<Sci_Position>(::SendMessage(view, SCI_GETLENGTH, 0, 0)) };
    const bool repeated = change.document == last.document && change.type == last.type && change.position == last.position
        && change.length == last.length && change.documentLength == last.documentLength;
    last = change;
    return repeated;
}

#pragma region Initialization

void MultiReplace::initializeWindowSize()
{
    loadUIConfigFromIni();

    HMONITOR hMonitor = MonitorFromRect(&windowRect, MONITOR_DEFAULTTONEAREST);
    MONITORINFO monitorInfo = { sizeof(monitorInfo) };

    if (GetMonitorInfo(hMonitor, &monitorInfo))
    {
        int monitorLeft = monitorInfo.rcWork.left;
        int monitorTop = monitorInfo.rcWork.top;
        int monitorRight = monitorInfo.rcWork.right;
        int monitorBottom = monitorInfo.rcWork.bottom;

        int windowWidth = windowRect.right - windowRect.left;
        int windowHeight = windowRect.bottom - windowRect.top;

        const int visibilityMargin = 10;

        bool isCompletelyOffScreen =
            (windowRect.right <= monitorLeft || windowRect.left >= monitorRight ||
                windowRect.bottom <= monitorTop || windowRect.top >= monitorBottom);

        if (isCompletelyOffScreen)
        {
            windowRect.left = monitorLeft + visibilityMargin;
            windowRect.top = monitorTop + visibilityMargin;
        }
        else
        {
            if (windowRect.left < monitorLeft + visibilityMargin)
                windowRect.left = monitorLeft + visibilityMargin;
            if (windowRect.top < monitorTop + visibilityMargin)
                windowRect.top = monitorTop + visibilityMargin;
            if (windowRect.left + windowWidth > monitorRight - visibilityMargin)
                windowRect.left = monitorRight - windowWidth - visibilityMargin;
            if (windowRect.top + windowHeight > monitorBottom - visibilityMargin)
                windowRect.top = monitorBottom - windowHeight - visibilityMargin;
        }

        windowRect.right = windowRect.left + windowWidth;
        windowRect.bottom = windowRect.top + windowHeight;
    }

    SetWindowPos(
        _hSelf,
        nullptr,
        windowRect.left,
        windowRect.top,
        windowRect.right - windowRect.left,
        windowRect.bottom - windowRect.top,
        SWP_NOZORDER
    );
}

void MultiReplace::createFonts() {
    if (!dpiMgr) return;
    cleanupFonts(); // Clean up before recreation

    // Helper lambda with fallback
    auto create = [&](int height, int weight, const wchar_t* fontName) -> HFONT {
        HFONT hf = ::CreateFont(
            dpiMgr->scaleY(height), 0, 0, 0, weight, FALSE, FALSE, FALSE,
            DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
            DEFAULT_QUALITY, DEFAULT_PITCH | FF_DONTCARE, fontName
        );
        return hf ? hf : reinterpret_cast<HFONT>(::GetStockObject(DEFAULT_GUI_FONT));
        };

    // Populate Registry
    using FR = FontRole;
    _fontHandles[(size_t)FR::Standard] = create(13, FW_NORMAL, L"MS Shell Dlg 2");
    _fontHandles[(size_t)FR::Normal1] = create(14, FW_NORMAL, L"MS Shell Dlg 2");
    _fontHandles[(size_t)FR::Normal2] = create(12, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Normal3] = create(14, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Normal4] = create(16, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Normal5] = create(18, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Normal6] = create(22, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Normal7] = create(26, FW_NORMAL, L"Courier New");
    _fontHandles[(size_t)FR::Bold1] = create(22, FW_BOLD, L"Courier New");
    _fontHandles[(size_t)FR::Bold2] = create(12, FW_BOLD, L"MS Shell Dlg 2");

    // Calculate metrics (Using Screen DC to allow running before window creation)
    HDC hdc = GetDC(NULL);
    if (hdc) {
        auto measure = [&](const wchar_t* text) -> int {
            SIZE size;
            HGDIOBJ oldFont = SelectObject(hdc, font(FontRole::Standard));
            GetTextExtentPoint32W(hdc, text, 1, &size);
            SelectObject(hdc, oldFont);
            return size.cx;
            };

        // Measure full string width for timestamp column
        auto measureString = [&](const wchar_t* text) -> int {
            SIZE size;
            HGDIOBJ oldFont = SelectObject(hdc, font(FontRole::Standard));
            GetTextExtentPoint32W(hdc, text, static_cast<int>(wcslen(text)), &size);
            SelectObject(hdc, oldFont);
            return size.cx;
            };

        checkMarkWidth_scaled = measure(L"\u2714") + sx(15);
        crossWidth_scaled = measure(L"\u2716") + sx(15);
        boxWidth_scaled = measure(L"\u2610") + sx(15);
        timestampWidth_scaled = measureString(L"2026-03-29 13:07:42") + sx(20); // Padding for header + sorting arrow

        ReleaseDC(nullptr, hdc);
    }
    deleteButtonColumnWidth = crossWidth_scaled;
}

void MultiReplace::cleanupFonts() {
    for (auto& hFont : _fontHandles) {
        if (hFont) {
            DeleteObject(hFont);
            hFont = nullptr;
        }
    }
}

void MultiReplace::applyFonts() {
    for (const auto& pair : ctrlMap) {
        HWND hCtrl = GetDlgItem(_hSelf, pair.first);
        if (hCtrl) {
            FontRole role = pair.second.fontRole;
            HFONT hFont = _fontHandles[static_cast<size_t>(role)];
            if (hFont) {
                SendMessage(hCtrl, WM_SETFONT, reinterpret_cast<WPARAM>(hFont), TRUE);
            }
        }
    }
    syncTabColorComboHeights();
}

RECT MultiReplace::calculateMinWindowFrame(HWND hwnd) {
    // Use local variables to avoid modifying windowRect
    RECT tempWindowRect;
    GetWindowRect(hwnd, &tempWindowRect);

    // Measure the window's borders and title bar
    RECT clientRect;
    GetClientRect(hwnd, &clientRect);

    int borderWidth = ((tempWindowRect.right - tempWindowRect.left) - (clientRect.right - clientRect.left)) / 2;
    int titleBarHeight = (tempWindowRect.bottom - tempWindowRect.top) - (clientRect.bottom - clientRect.top) - borderWidth;

    // Base minimum content height (list on/off)
    int minContentHeight = (useListEnabled || keepListVisible) ? MIN_HEIGHT_scaled : SHRUNK_HEIGHT_scaled;

    // Extra room when the Replace-in-Files panel is visible and not in Two-Buttons mode
    bool twoButtonsMode = IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED;
    int panelExtra = (isFilesPanelNeeded() && !twoButtonsMode) ? sy(REPLACE_FILES_PANEL_HEIGHT) : 0;

    int minHeight = minContentHeight + panelExtra;
    int minWidth = MIN_WIDTH_scaled;

    // Adjust for window borders and title bar
    minHeight += borderWidth + titleBarHeight;
    minWidth += 2 * borderWidth;

    RECT minSize = { 0, 0, minWidth, minHeight };

    return minSize;
}

void MultiReplace::positionAndResizeControls(int windowWidth, int windowHeight)
{
    // sx()/sy() scale x/y values for DPI awareness.

    // DPI Aware System Metrics for Checkboxes and Radio Buttons
    UINT dpi = dpiMgr->getDPIX(); // Get the DPI from DPIManager

    // Calculate appropriate height for checkboxes and radiobuttons
    int checkboxBaseHeight = dpiMgr->getCustomMetricOrFallback(SM_CYMENUCHECK, dpi, 14);
    int radioButtonBaseHeight = dpiMgr->getCustomMetricOrFallback(SM_CYMENUCHECK, dpi, 14);

    // Get the font height from the standard font
    int fontHeight = getFontHeight(_hSelf, font(FontRole::Standard));
    fontHeight = fontHeight + sy(8); // Padding Font

    // Choose the larger value between the font height and the base height
    int checkboxHeight = std::max(checkboxBaseHeight, fontHeight);
    int radioButtonHeight = std::max(radioButtonBaseHeight, fontHeight);

    // Calculate dimensions without scaling
    BOOL twoButtonsMode = IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED;
    int filesOffsetY = (isFilesPanelNeeded() && !twoButtonsMode) ? sy(REPLACE_FILES_PANEL_HEIGHT) : 0;
    int buttonX = windowWidth - sx(18 + 128);          // Right margin 18px
    int swapButtonX = windowWidth - sx(18 + 128 + 26);
    int comboWidth = windowWidth - sx(274);

    // --- New layout: list uses full width, file/move buttons in status row ---
    int listWidth = windowWidth - sx(32);              // Full width (left margin 14 + right margin 18)

    // Bottom row geometry. Tab bar sits along the bottom with 4 px
    // margin; the list view ends flush with the tab bar top. tabBarY
    // marks the top of the tab control.
    const int tabBarHeight = sy(22);
    const int tabBarBottomMargin = sy(4);
    int tabBarY = windowHeight - tabBarBottomMargin - tabBarHeight;

    int searchBarHeight = sy(22);
    int searchBarGap = sy(2);
    int searchBarY = tabBarY - searchBarHeight - searchBarGap;
    int statusRowY = sy(209) + filesOffsetY;           // 10px gap after Clear all marks (bottom=199)
    int statusRowH = sy(24);                           // Taller than before (was 19) to fit buttons
    int listStartY = statusRowY + statusRowH + sy(4);  // 4px gap between buttons and list

    // List ends flush with the tab bar top - the native tab-on-list
    // look (VS, Notepad++'s document tabs).
    int listEndY = _listSearchBarVisible ? (searchBarY - sy(2)) : tabBarY;
    int listHeight = std::max(listEndY - listStartY, sy(20));

    // 2-Buttons-Mode checkbox: moved to the left of Replace All button
    int checkbox2X = buttonX - sx(22);                 // Left of button column

    // UseList toggle: next to the tab bar when expanded, below
    // "Clear all marks" when collapsed. Centered in the bottom zone
    // (tab bar + margin) to visually anchor to the panel, not the tabs.
    int useListButtonX = buttonX + sx(106);            // Right-aligned within button column (128 - 22)
    const int useListButtonHeight = sy(22);
    const int bottomZoneHeight = tabBarHeight + tabBarBottomMargin;
    int useListButtonY = (useListEnabled || keepListVisible)
        ? (tabBarY + (bottomZoneHeight - useListButtonHeight) / 2)
        : (sy(207) + filesOffsetY);                    // 8px gap below Clear all marks when list closed

    // Apply scaling only when assigning to ctrlMap
   // --- STATIC CONTROLS ---

    // Default Font (Standard)
    ctrlMap[IDC_STATIC_FIND] = { sx(7), sy(18), sx(84), sy(19), WC_STATIC, LM.getLPCW(L"panel_find_what"), SS_RIGHT, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_STATIC_REPLACE] = { sx(7), sy(47), sx(84), sy(19), WC_STATIC, LM.getLPCW(L"panel_replace_with"), SS_RIGHT, nullptr, true, FontRole::Standard };

    ctrlMap[IDC_WHOLE_WORD_CHECKBOX] = { sx(16), sy(76), sx(162), checkboxHeight, WC_BUTTON, LM.getLPCW(L"panel_match_whole_word_only"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_MATCH_CASE_CHECKBOX] = { sx(16), sy(101), sx(162), checkboxHeight, WC_BUTTON, LM.getLPCW(L"panel_match_case"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_FORMULA_SUPPORT_CHECKBOX] = { sx(16), sy(126), sx(108), checkboxHeight, WC_BUTTON, LM.getLPCW(L"panel_formula_support"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, true, FontRole::Standard };
    // Formula-engine selector: small clickable static, owner-drawn so it can
    // render link-blue. The "(L)"/"(E)" label and the tooltip (registered
    // with a placeholder) are both refreshed by syncEngineSelectorLabel()
    // whenever the tab's engine changes.
    ctrlMap[IDC_FORMULA_SUPPORT_ENGINE] = { sx(130), sy(126), sx(18), sy(20), WC_STATIC, L"(L)", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, L"...", true, FontRole::Standard };
    ctrlMap[IDC_FORMULA_SUPPORT_HELP] = { sx(152), sy(126), sx(20), sy(20), WC_BUTTON, LM.getLPCW(L"panel_help"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_WRAP_AROUND_CHECKBOX] = { sx(16), sy(151), sx(162), checkboxHeight, WC_BUTTON, LM.getLPCW(L"panel_wrap_around"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_REPLACE_AT_MATCHES_CHECKBOX] = { sx(16), sy(176), sx(110), checkboxHeight, WC_BUTTON, LM.getLPCW(L"panel_replace_at_matches"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, true, FontRole::Standard };

    // Note: Replace Hit Edit uses Standard Font implicitly
    ctrlMap[IDC_REPLACE_HIT_EDIT] = { sx(130), sy(176), sx(41), sy(16), WC_EDIT, nullptr, ES_LEFT | WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL,  LM.getLPCW(L"tooltip_replace_at_matches"), true, FontRole::Standard };

    ctrlMap[IDC_SEARCH_MODE_GROUP] = { sx(180), sy(79), sx(173), sy(104), WC_BUTTON, LM.getLPCW(L"panel_search_mode"), BS_GROUPBOX, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_NORMAL_RADIO] = { sx(188), sy(101), sx(162), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_normal"), BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_EXTENDED_RADIO] = { sx(188), sy(126), sx(162), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_extended"), BS_AUTORADIOBUTTON | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_REGEX_RADIO] = { sx(188), sy(150), sx(162), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_regular_expression"), BS_AUTORADIOBUTTON | WS_TABSTOP, nullptr, true, FontRole::Standard };

    ctrlMap[IDC_SCOPE_GROUP] = { sx(367), sy(79), sx(247), sy(125), WC_BUTTON, LM.getLPCW(L"panel_scope"), BS_GROUPBOX, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_ALL_TEXT_RADIO] = { sx(375), sy(101), sx(189), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_all_text"), BS_AUTORADIOBUTTON | WS_GROUP | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_SELECTION_RADIO] = { sx(375), sy(126), sx(189), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_selection"), BS_AUTORADIOBUTTON | WS_TABSTOP, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_COLUMN_MODE_RADIO] = { sx(375), sy(150), sx(45), radioButtonHeight, WC_BUTTON, LM.getLPCW(L"panel_csv"), BS_AUTORADIOBUTTON | WS_TABSTOP, nullptr, true, FontRole::Standard };

    ctrlMap[IDC_COLUMN_NUM_STATIC] = { sx(412), sy(151), sx(30), sy(20), WC_STATIC, LM.getLPCW(L"panel_cols"), SS_RIGHT, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_COLUMN_NUM_EDIT] = { sx(443), sy(151), sx(41), sy(16), WC_EDIT, nullptr, ES_LEFT | WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, LM.getLPCW(L"tooltip_columns"), true, FontRole::Standard };
    ctrlMap[IDC_DELIMITER_STATIC] = { sx(485), sy(151), sx(38), sy(20), WC_STATIC, LM.getLPCW(L"panel_delim"), SS_RIGHT, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_DELIMITER_EDIT] = { sx(524), sy(151), sx(25), sy(16), WC_EDIT, nullptr, ES_LEFT | WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, LM.getLPCW(L"tooltip_delimiter"), true, FontRole::Standard };
    ctrlMap[IDC_QUOTECHAR_STATIC] = { sx(549), sy(151), sx(37), sy(20), WC_STATIC, LM.getLPCW(L"panel_quote"), SS_RIGHT, nullptr, true, FontRole::Standard };
    ctrlMap[IDC_QUOTECHAR_EDIT] = { sx(587), sy(151), sx(15), sy(16), WC_EDIT, nullptr, ES_CENTER | WS_BORDER | WS_TABSTOP | ES_AUTOHSCROLL, LM.getLPCW(L"tooltip_quote"), true, FontRole::Standard };

    // CSV Tool Buttons - grouped visually: SORT | EDIT | VIEW | ANALYZE
    // Group 1: SORT (tight spacing)
    ctrlMap[IDC_COLUMN_SORT_ASC_BUTTON] = { sx(373), sy(176), sx(30), sy(20), WC_BUTTON, symbolSortAsc, BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_sort_ascending"), true, FontRole::Standard };
    ctrlMap[IDC_COLUMN_SORT_DESC_BUTTON] = { sx(404), sy(176), sx(30), sy(20), WC_BUTTON, symbolSortDesc, BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_sort_descending"), true, FontRole::Standard };
    // Group 2: EDIT (gap before, tight spacing)
    ctrlMap[IDC_COLUMN_DROP_BUTTON] = { sx(441), sy(176), sx(30), sy(20), WC_BUTTON, L"✖", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_drop_columns"), true, FontRole::Normal2 };
    ctrlMap[IDC_COLUMN_COPY_BUTTON] = { sx(472), sy(176), sx(30), sy(20), WC_BUTTON, L"⧉", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_copy_columns"), true, FontRole::Normal3 };
    // Group 3: VIEW (gap before, tight spacing)
    ctrlMap[IDC_COLUMN_HIGHLIGHT_BUTTON] = { sx(509), sy(176), sx(30), sy(20), WC_BUTTON, L"🖍", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_column_highlight"), true, FontRole::Normal2 };
    ctrlMap[IDC_COLUMN_GRIDTABS_BUTTON] = { sx(540), sy(176), sx(30), sy(20), WC_BUTTON, L"⇥", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_column_tabs"), true, FontRole::Normal7 };
    // Group 4: ANALYZE (gap before)
    ctrlMap[IDC_COLUMN_DUPLICATES_BUTTON] = { sx(577), sy(176), sx(30), sy(20), WC_BUTTON, L"☰", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_find_duplicates"), true, FontRole::Standard };

    // --- DYNAMIC CONTROLS ---

    // Edit Controls -> Normal1
    ctrlMap[IDC_FIND_EDIT] = { sx(96), sy(14), comboWidth, sy(160), WC_COMBOBOX, nullptr, CBS_DROPDOWN | CBS_AUTOHSCROLL | WS_VSCROLL | WS_TABSTOP, nullptr, false, FontRole::Normal1 };
    ctrlMap[IDC_REPLACE_EDIT] = { sx(96), sy(44), comboWidth, sy(160), WC_COMBOBOX, nullptr, CBS_DROPDOWN | CBS_AUTOHSCROLL | WS_VSCROLL | WS_TABSTOP, nullptr, false, FontRole::Normal1 };

    // Swap Button -> Bold1
    ctrlMap[IDC_SWAP_BUTTON] = { swapButtonX, sy(26), sx(22), sy(27), WC_BUTTON, L"⇅", BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Bold1 };

    ctrlMap[IDC_COPY_TO_LIST_BUTTON] = { buttonX, sy(14), sx(128), sy(52), WC_BUTTON, LM.getLPCW(L"panel_add_into_list"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_REPLACE_ALL_BUTTON] = { buttonX, sy(91), sx(128), sy(24), WC_BUTTON, LM.getLPCW(L"panel_replace_all"), BS_SPLITBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_REPLACE_BUTTON] = { buttonX, sy(91), sx(96), sy(24), WC_BUTTON, LM.getLPCW(L"panel_replace"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // Replace All Small -> Normal6
    ctrlMap[IDC_REPLACE_ALL_SMALL_BUTTON] = { buttonX + sx(100), sy(91), sx(28), sy(24), WC_BUTTON, L"\u2200", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_replace_all"), false, FontRole::Normal6 };

    ctrlMap[IDC_2_BUTTONS_MODE] = { checkbox2X, sy(91), sx(20), sy(20), WC_BUTTON, L"", BS_AUTOCHECKBOX | WS_TABSTOP, LM.getLPCW(L"tooltip_2_buttons_mode"), false, FontRole::Standard };

    ctrlMap[IDC_FIND_ALL_BUTTON] = { buttonX, sy(119), sx(128), sy(24), WC_BUTTON, LM.getLPCW(L"panel_find_all"), BS_SPLITBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    findNextButtonText = L"▼ " + LM.get(L"panel_find_next");
    ctrlMap[IDC_FIND_NEXT_BUTTON] = ControlInfo{ buttonX + sx(32), sy(119), sx(96), sy(24), WC_BUTTON, findNextButtonText.c_str(), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    ctrlMap[IDC_FIND_PREV_BUTTON] = { buttonX, sy(119), sx(28), sy(24), WC_BUTTON, L"▲", BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_MARK_BUTTON] = { buttonX, sy(147), sx(128), sy(24), WC_BUTTON, LM.getLPCW(L"panel_mark_matches"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_MARK_MATCHES_BUTTON] = { buttonX, sy(147), sx(96), sy(24), WC_BUTTON, LM.getLPCW(L"panel_mark_matches_small"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // "+ Bookmarks" checkbox: when ticked, Mark Matches additionally
    // adds a bookmark on every match line (handled inside markString).
    ctrlMap[IDC_BOOKMARK_MATCHES_CHECKBOX] = { checkbox2X, sy(149), sx(20), sy(20), WC_BUTTON, L"", BS_AUTOCHECKBOX | WS_TABSTOP, LM.getLPCW(L"tooltip_bookmark_matches"), false, FontRole::Standard };

    // Copy Marked -> Normal4
    ctrlMap[IDC_COPY_MARKED_TEXT_BUTTON] = { buttonX + sx(100), sy(147), sx(28), sy(24), WC_BUTTON, L"⧉", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_copy_marked_text"), false, FontRole::Normal4 };

    ctrlMap[IDC_CLEAR_MARKS_BUTTON] = { buttonX, sy(175), sx(128), sy(24), WC_BUTTON, LM.getLPCW(L"panel_clear_all_marks"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // Status Message -> Normal1 (anchored right so SS_ENDELLIPSIS truncates cleanly)
    const int statusStartX = sx(19);
    const int rightLimit = (useListEnabled || keepListVisible) ? buttonX : checkbox2X;
    int statusWidth = rightLimit - statusStartX - sx(8);
    ctrlMap[IDC_STATUS_MESSAGE] = { statusStartX, statusRowY + sy(2), statusWidth, sy(19), WC_STATIC, L"", WS_VISIBLE | SS_LEFT | SS_ENDELLIPSIS | SS_NOPREFIX | SS_OWNERDRAW, nullptr, false, FontRole::Normal1 };

    // --- Toolbar buttons in status row: [➕][📂][💾▾]  [▲][▼] ---
    // File-ops on the left, item-ops on the right, visual gap in between.
    // The New-List button lives in the tab bar (Excel/Browser convention)
    // and is positioned in the tab-bar block below.
    ctrlMap[IDC_LOAD_FROM_CSV_BUTTON] = { buttonX, statusRowY, sx(32), sy(24), WC_BUTTON, L"📂", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"panel_load_list"), false, FontRole::Standard };
    ctrlMap[IDC_SAVE_TO_CSV_BUTTON] = { buttonX + sx(36), statusRowY, sx(40), sy(24), WC_BUTTON, L"💾", BS_SPLITBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_save"), false, FontRole::Normal3 };
    ctrlMap[IDC_UP_BUTTON] = { buttonX + sx(86), statusRowY, sx(20), sy(24), WC_BUTTON, L"▲", BS_PUSHBUTTON | WS_TABSTOP | BS_CENTER, LM.getLPCW(L"tooltip_move_up"), false, FontRole::Standard };
    ctrlMap[IDC_DOWN_BUTTON] = { buttonX + sx(108), statusRowY, sx(20), sy(24), WC_BUTTON, L"▼", BS_PUSHBUTTON | WS_TABSTOP | BS_CENTER, LM.getLPCW(L"tooltip_move_down"), false, FontRole::Standard };

    // Legacy buttons: repositioned but hidden (kept for handler compatibility)
    ctrlMap[IDC_LOAD_LIST_BUTTON] = { buttonX + sx(26), statusRowY, sx(24), sy(24), WC_BUTTON, L"📂", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"panel_load_list"), false, FontRole::Standard };
    ctrlMap[IDC_SAVE_BUTTON] = { buttonX + sx(52), statusRowY, sx(24), sy(24), WC_BUTTON, L"💾", BS_PUSHBUTTON | WS_TABSTOP, LM.getLPCW(L"tooltip_save"), false, FontRole::Normal3 };
    ctrlMap[IDC_SAVE_AS_BUTTON] = { buttonX + sx(52), statusRowY, sx(24), sy(24), WC_BUTTON, LM.getLPCW(L"panel_save_as"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // List (full width)
    ctrlMap[IDC_REPLACE_LIST] = { sx(14), listStartY, listWidth, listHeight, WC_LISTVIEW, nullptr, LVS_REPORT | LVS_OWNERDATA | WS_BORDER | WS_TABSTOP | WS_VSCROLL | LVS_SHOWSELALWAYS, nullptr, false, FontRole::Standard };

    // List Search Bar (between list and path display)
    int searchComboWidth = listWidth - sx(24 + 24 + 4);  // 2 buttons + spacing
    ctrlMap[IDC_LIST_SEARCH_COMBO] = { sx(14), searchBarY, searchComboWidth, sy(100), WC_COMBOBOX, nullptr, CBS_DROPDOWN | CBS_AUTOHSCROLL | WS_VSCROLL | WS_TABSTOP, nullptr, false, FontRole::Normal1 };
    ctrlMap[IDC_LIST_SEARCH_BUTTON] = { sx(14) + searchComboWidth + sx(2), searchBarY, sx(24), sy(22), WC_BUTTON, L"▶", BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_LIST_SEARCH_CLOSE] = { sx(14) + searchComboWidth + sx(28), searchBarY, sx(24), sy(22), WC_BUTTON, L"×", BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // Tab bar for multi-tab lists, below the list view. X is offset -2 px
    // to compensate Windows' internal offset before the first tab lug, so
    // the first tab's visible edge lines up with the list border. Width
    // reserves right-edge slots for the New-List "+" (closest to the tabs,
    // so it reads as "add a tab") and the Use-List toggle.
    int pathWidth = (useListEnabled || keepListVisible) ? (listWidth - sx(52)) : listWidth;
    ctrlMap[IDC_LIST_TABS] = { sx(14) - sx(2), tabBarY, pathWidth, tabBarHeight, WC_TABCONTROL, L"",
        TCS_BOTTOM | TCS_SINGLELINE | TCS_FOCUSNEVER | WS_TABSTOP, nullptr, false, FontRole::Normal1 };

    // New-List "+" button, in the tab-bar row right of the tab control.
    // A STATIC with SS_OWNERDRAW + SS_NOTIFY instead of a real button so
    // it renders flat and borderless against the tab bar. Clicks arrive
    // as STN_CLICKED and are routed to addNewTab() in WM_COMMAND.
    int newListBtnX = sx(14) + pathWidth + sx(2);
    int newListBtnY = (useListEnabled || keepListVisible)
        ? (tabBarY + (bottomZoneHeight - sy(22)) / 2)
        : statusRowY;  // fallback: irrelevant when the row is hidden
    ctrlMap[IDC_NEW_LIST_BUTTON] = { newListBtnX, newListBtnY, sx(22), sy(22), WC_STATIC, L"+", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, nullptr, false, FontRole::Standard };

    // Overflow dropdown for the tab strip. Sits right of "+" and is
    // shown only when tabs do not fit. Glyph U+25BE is a small "down"
    // triangle; final position and visibility are driven by
    // layoutTabStrip.
    ctrlMap[IDC_TAB_LIST_DROPDOWN] = { newListBtnX + sx(24), newListBtnY, sx(22), sy(22), WC_STATIC, L"\u25BE", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, nullptr, false, FontRole::Standard };

    // Excel-style horizontal scroll indicators. They sit left/right
    // of the tab strip (inside the tab band) and only appear when
    // tabs are clipped on that side. Final position and visibility
    // are driven by layoutTabStrip. U+2026 = "..."
    ctrlMap[IDC_TAB_SCROLL_LEFT] = { newListBtnX, newListBtnY, sx(18), sy(22), WC_STATIC, L"\u2026", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_TAB_SCROLL_RIGHT] = { newListBtnX, newListBtnY, sx(18), sy(22), WC_STATIC, L"\u2026", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, nullptr, false, FontRole::Standard };

    // Use List toggle -> Normal5
    LPCWSTR useListBtnText = keepListVisible
        ? (useListEnabled ? L"\u2630" : L"\u2500")
        : (useListEnabled ? L"\u02C4" : L"\u02C5");
    ctrlMap[IDC_USE_LIST_BUTTON] = { useListButtonX, useListButtonY, sx(22), sy(22), WC_BUTTON, useListBtnText, BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Normal5 };

    ctrlMap[IDC_CANCEL_REPLACE_BUTTON] = { buttonX, sy(260), sx(128), sy(24), WC_BUTTON, LM.getLPCW(L"panel_cancel_replace"), BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_FILE_OPS_GROUP] = { sx(14), sy(210), windowWidth - sx(199), sy(80), WC_BUTTON,LM.getLPCW(L"panel_replace_in_files"), BS_GROUPBOX, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_FILTER_STATIC] = { sx(15),  sy(230), sx(75),  sy(19), WC_STATIC, LM.getLPCW(L"panel_filter"), SS_RIGHT, nullptr, false, FontRole::Standard };

    // Filter/Dir Edits -> Normal1; the help/browse button and the checkbox column follow them
    const int fileFieldWidth = comboWidth - sx(183);
    ctrlMap[IDC_FILTER_EDIT] = { sx(96),  sy(230), fileFieldWidth,  sy(160), WC_COMBOBOX, nullptr, CBS_DROPDOWN | CBS_AUTOHSCROLL | WS_VSCROLL | WS_TABSTOP, nullptr, false, FontRole::Normal1 };
    ctrlMap[IDC_FILTER_HELP] = { sx(96) + fileFieldWidth + sx(5), sy(228), sx(20), sy(20), WC_STATIC, L"(?)", SS_CENTER | SS_OWNERDRAW | SS_NOTIFY, LM.getLPCW(L"tooltip_filter_help"), false, FontRole::Standard };
    ctrlMap[IDC_DIR_STATIC] = { sx(15),  sy(257), sx(75),  sy(19), WC_STATIC, LM.getLPCW(L"panel_directory"), SS_RIGHT, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_DIR_EDIT] = { sx(96),  sy(257), fileFieldWidth,  sy(160), WC_COMBOBOX, nullptr, CBS_DROPDOWN | CBS_AUTOHSCROLL | WS_VSCROLL | WS_TABSTOP, nullptr, false, FontRole::Normal1 };

    ctrlMap[IDC_BROWSE_DIR_BUTTON] = { sx(96) + fileFieldWidth + sx(4), sy(257), sx(20),  sy(20), WC_BUTTON, L"...", BS_PUSHBUTTON | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_SUBFOLDERS_CHECKBOX] = { sx(96) + fileFieldWidth + sx(32), sy(230), sx(136), sy(13), WC_BUTTON, LM.getLPCW(L"panel_in_subfolders"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_HIDDENFILES_CHECKBOX] = { sx(96) + fileFieldWidth + sx(32), sy(257), sx(136), sy(13), WC_BUTTON, LM.getLPCW(L"panel_in_hidden_folders"),BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_ALL_DOCS_CHECKBOX] = { sx(96) + fileFieldWidth + sx(32), sy(230), sx(136), sy(13), WC_BUTTON, LM.getLPCW(L"panel_all_documents"), BS_AUTOCHECKBOX | WS_TABSTOP, nullptr, false, FontRole::Standard };

    // Docs mode uses the Directory row for the tab color; a pure choice list, so only as wide as its entries.
    // The chosen color is a control of its own beside it: in dark mode Notepad++ paints the closed field itself.
    const int tabColorWidth = std::min(fileFieldWidth, tabColorComboWidth());
    ctrlMap[IDC_TAB_COLOR_STATIC] = { sx(15),  sy(257), sx(75),  sy(19), WC_STATIC, LM.getLPCW(L"panel_tab_color"), SS_RIGHT, nullptr, false, FontRole::Standard };
    ctrlMap[IDC_TAB_COLOR_COMBO] = { sx(96),  sy(257), tabColorWidth,  sy(160), WC_COMBOBOX, nullptr, CBS_DROPDOWNLIST | CBS_OWNERDRAWFIXED | CBS_HASSTRINGS | WS_VSCROLL | WS_TABSTOP, LM.getLPCW(L"tooltip_tab_color"), false, FontRole::Normal1 };
    ctrlMap[IDC_TAB_COLOR_SWATCH] = { sx(96) + tabColorWidth + sx(4), sy(257), sx(20), sy(20), WC_STATIC, nullptr, SS_OWNERDRAW, nullptr, false, FontRole::Standard };
}

HFONT MultiReplace::font(FontRole role) const {
    return _fontHandles[static_cast<size_t>(role)];
}

void MultiReplace::initializeCtrlMap() {

    hInstance = (HINSTANCE)GetWindowLongPtr(_hSelf, GWLP_HINSTANCE);
    s_hDlg = _hSelf;

    // Get the client rectangle
    RECT rcClient;
    GetClientRect(_hSelf, &rcClient);
    // Extract width and height from the RECT
    int windowWidth = rcClient.right - rcClient.left;
    int windowHeight = rcClient.bottom - rcClient.top;

    // Define Position for all Elements
    positionAndResizeControls(windowWidth, windowHeight);

    // Now iterate over the controls and create each one.
    if (!createAndShowWindows()) {
        return;
    }

    // Legacy buttons: always hidden (replaced by icon buttons in status row)
    ShowWindow(GetDlgItem(_hSelf, IDC_LOAD_LIST_BUTTON), SW_HIDE);
    ShowWindow(GetDlgItem(_hSelf, IDC_SAVE_BUTTON), SW_HIDE);
    ShowWindow(GetDlgItem(_hSelf, IDC_SAVE_AS_BUTTON), SW_HIDE);

    // immediately hide or show the files sub-panel
    updateFilesPanel();

    // Initialize the tooltip for the "Use List" button with dynamic text
    updateUseListState(false);

    // Hide list controls when the list is off (unless Library Mode keeps them visible)
    if (!useListEnabled && !keepListVisible) {
        setBottomRowVisible(false);
        ShowWindow(GetDlgItem(_hSelf, IDC_LOAD_FROM_CSV_BUTTON), SW_HIDE);
        ShowWindow(GetDlgItem(_hSelf, IDC_SAVE_TO_CSV_BUTTON), SW_HIDE);
        ShowWindow(GetDlgItem(_hSelf, IDC_UP_BUTTON), SW_HIDE);
        ShowWindow(GetDlgItem(_hSelf, IDC_DOWN_BUTTON), SW_HIDE);
    }

    // Limit the input for IDC_QUOTECHAR_EDIT to one character
    SendMessage(GetDlgItem(_hSelf, IDC_QUOTECHAR_EDIT), EM_SETLIMITTEXT, static_cast<WPARAM>(1), 0);

    isWindowOpen = true;
}

namespace {
    // Controls of the Files/Docs panel and the mode that shows them
    enum class FilesPanelMode { Both, Files, Docs };
    struct FilesPanelCtrl { int id; FilesPanelMode mode; };
    constexpr FilesPanelCtrl kFilesPanelCtrls[] = {
        { IDC_FILE_OPS_GROUP,        FilesPanelMode::Both  },
        { IDC_FILTER_STATIC,         FilesPanelMode::Both  },
        { IDC_FILTER_EDIT,           FilesPanelMode::Both  },
        { IDC_FILTER_HELP,           FilesPanelMode::Both  },
        { IDC_DIR_STATIC,            FilesPanelMode::Files },
        { IDC_DIR_EDIT,              FilesPanelMode::Files },
        { IDC_BROWSE_DIR_BUTTON,     FilesPanelMode::Files },
        { IDC_SUBFOLDERS_CHECKBOX,   FilesPanelMode::Files },
        { IDC_HIDDENFILES_CHECKBOX,  FilesPanelMode::Files },
        { IDC_CANCEL_REPLACE_BUTTON, FilesPanelMode::Files },
        { IDC_ALL_DOCS_CHECKBOX,     FilesPanelMode::Docs  },
        { IDC_TAB_COLOR_STATIC,      FilesPanelMode::Docs  },
        { IDC_TAB_COLOR_COMBO,       FilesPanelMode::Docs  },
        { IDC_TAB_COLOR_SWATCH,      FilesPanelMode::Docs  },
    };

    // Name of a tab color: "Color 1" to "Color 5" as each language has them, a color Notepad++ adds by the pattern
    std::wstring tabColorName(int colorId)
    {
        const std::wstring number = std::to_wstring(colorId + 1);
        const std::wstring key = L"panel_tab_color_" + number;
        return LM.has(key) ? LM.get(key) : LM.get(L"panel_tab_color_n", { number });
    }

    // Tab color dropdown entries in DocScope's choice order: Any, Marked, then the colors of Notepad++
    std::vector<std::wstring> tabColorChoiceTexts(int colorCount)
    {
        std::vector<std::wstring> texts = { LM.get(L"panel_tab_color_any"), LM.get(L"panel_tab_color_marked") };
        for (int colorId = 0; colorId < DocScope::clampColorCount(colorCount); ++colorId)
            texts.push_back(tabColorName(colorId));
        return texts;
    }

    // The colors the dropdown lists: its entries after Any and Marked
    int tabColorsInCombo(HWND hCombo)
    {
        const LRESULT entries = hCombo ? SendMessage(hCombo, CB_GETCOUNT, 0, 0) : 0;
        return entries > DocScope::FIRST_COLOR_CHOICE ? static_cast<int>(entries) - DocScope::FIRST_COLOR_CHOICE : 0;
    }

    // What an entry shows as its sample: its color, every color for Marked, nothing for Any
    std::vector<COLORREF> tabColorSample(int choice, int colorCount)
    {
        const int colorId = DocScope::colorFromChoice(choice, colorCount);
        if (colorId < 0 && choice != DocScope::CHOICE_MARKED) return {};
        std::vector<COLORREF> colors = NppStyleKit::ColorTools::nppTabColors(nppData._nppHandle);
        if (colorId < 0) return colors;
        if (colorId >= static_cast<int>(colors.size())) return {};
        return { colors[static_cast<size_t>(colorId)] };
    }

    // A sample as on Notepad++'s menu: black frame, the color inside, several colors side by side.
    // dimTo blends frame and colors into that color, CLR_INVALID leaves them as they are.
    void drawTabColorSample(HDC hdc, RECT box, std::vector<COLORREF> colors, COLORREF dimTo)
    {
        colors.erase(std::remove(colors.begin(), colors.end(), CLR_INVALID), colors.end());
        if (colors.empty() || box.right - box.left < 3 || box.bottom - box.top < 3) return;

        auto dim = [dimTo](COLORREF color) {
            if (dimTo == CLR_INVALID) return color;
            return RGB((GetRValue(color) + GetRValue(dimTo)) / 2, (GetGValue(color) + GetGValue(dimTo)) / 2,
                (GetBValue(color) + GetBValue(dimTo)) / 2);
        };
        const HBRUSH brush = static_cast<HBRUSH>(GetStockObject(DC_BRUSH));
        SetDCBrushColor(hdc, dimTo == CLR_INVALID ? RGB(0, 0, 0) : dimTo);
        FillRect(hdc, &box, brush);
        InflateRect(&box, -1, -1);
        const int width = box.right - box.left;
        const int count = static_cast<int>(colors.size());
        for (int i = 0; i < count; ++i) {
            const RECT stripe = { box.left + width * i / count, box.top, box.left + width * (i + 1) / count, box.bottom };
            SetDCBrushColor(hdc, dim(colors[static_cast<size_t>(i)]));
            FillRect(hdc, &stripe, brush);
        }
    }
}

bool MultiReplace::createAndShowWindows() {
    // IDs of List Search Bar controls (initially hidden)
    static const std::vector<int> listSearchBarIds = {
        IDC_LIST_SEARCH_COMBO, IDC_LIST_SEARCH_BUTTON, IDC_LIST_SEARCH_CLOSE
    };

    auto isRepInFilesId = [](int id) {
        return std::any_of(std::begin(kFilesPanelCtrls), std::end(kFilesPanelCtrls),
            [id](const FilesPanelCtrl& ctrl) { return ctrl.id == id; });
        };

    auto isListSearchBarId = [&](int id) {
        return std::find(listSearchBarIds.begin(), listSearchBarIds.end(), id) != listSearchBarIds.end();
        };

    const bool twoButtonsMode = (IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED);
    const bool initialShow = isFilesPanelNeeded() && !twoButtonsMode;

    // Defensive reset: if createAndShowWindows ever runs more than once
    // in a process lifetime, drop stale handles before populating again.
    _ctrlTooltips.clear();

    for (auto& pair : ctrlMap)
    {
        const bool isFilesCtrl = isRepInFilesId(pair.first);
        const bool isSearchBarCtrl = isListSearchBarId(pair.first);
        const bool isTabsCtrl = (pair.first == IDC_LIST_TABS);

        // Create all controls as children, but only set WS_VISIBLE if needed
        DWORD style = pair.second.style | WS_CHILD;

        // Determine visibility:
        // - Files panel controls: visible only if initialShow is true
        // - Search bar controls: always start hidden
        // - Tab control: always start hidden (managed explicitly later)
        // - All other controls: always visible
        if (isSearchBarCtrl || isTabsCtrl) {
            // start hidden (no WS_VISIBLE)
        }
        else if (isFilesCtrl) {
            // Files panel: visible only if initialShow
            if (initialShow) {
                style |= WS_VISIBLE;
            }
        }
        else {
            // All other controls: always visible
            style |= WS_VISIBLE;
        }

        HWND hwndControl = CreateWindowEx(
            0,
            pair.second.className,
            pair.second.windowName,
            style,
            pair.second.x, pair.second.y, pair.second.cx, pair.second.cy,
            _hSelf,
            reinterpret_cast<HMENU>(static_cast<INT_PTR>(pair.first)),
            hInstance,
            NULL
        );
        if (!hwndControl) {
            return false; // Handle creation error
        }

        // Only create tooltips if enabled and tooltip text is available.
        // IDC_FILTER_HELP and IDC_FORMULA_SUPPORT_ENGINE bypass the
        // tooltipsEnabled gate because their tooltips are essential
        // affordances - the (?) help marker and the (L)/(E) engine
        // marker rely on a tooltip to be self-explanatory.
        if ((tooltipsEnabled
            || pair.first == IDC_FILTER_HELP
            || pair.first == IDC_FORMULA_SUPPORT_ENGINE)
            && pair.second.tooltipText != nullptr
            && pair.second.tooltipText[0] != L'\0')
        {
            // Create a tooltip window for this control
            HWND hwndTooltip = CreateWindowEx(
                0,                                   // no extended styles
                TOOLTIPS_CLASS,                      // tooltip class
                nullptr,
                WS_POPUP | TTS_ALWAYSTIP | TTS_BALLOON | TTS_NOPREFIX,
                CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
                _hSelf,                              // parent = our panel/dialog
                nullptr,
                hInstance,
                nullptr
            );

            if (hwndTooltip)
            {
                // Apply dark mode theme to tooltip
                if (NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle)) {
                    SetWindowTheme(hwndTooltip, L"DarkMode_Explorer", nullptr);
                }

                // Limit width only for the "?" help tooltip; 0 = unlimited
                DWORD maxWidth = (pair.first == IDC_FILTER_HELP) ? 200 : 0;
                SendMessage(hwndTooltip, TTM_SETMAXTIPWIDTH, 0, maxWidth);

                // Bind the tooltip to the specific child control (by HWND)
                TOOLINFO ti = {};
                ti.cbSize = sizeof(ti);
                ti.hwnd = _hSelf;                         // parent window
                ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;  // subclass the control to show tips
                ti.uId = (UINT_PTR)hwndControl;           // identify by child HWND
                ti.lpszText = const_cast<LPWSTR>(pair.second.tooltipText);
                SendMessage(hwndTooltip, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));

                // Track the handle so applyThemePalette() can re-theme
                // the tooltip when Notepad++ switches dark/light mode.
                _ctrlTooltips.push_back(hwndTooltip);

                // Stash the handle for the engine selector so its tip
                // text can be refreshed when the active engine changes.
                if (pair.first == IDC_FORMULA_SUPPORT_ENGINE) {
                    _hEngineSelectorTooltip = hwndTooltip;
                }
            }
        }
    }
    return true;
}

// The indicator of a kind: Notepad++ hands it out on its first use, then it gets its style in both views; -1 when none
// was left. The units keep theirs, the Result Dock reads the one of Flow Tabs from the pool
int MultiReplace::indicatorFor(EditorIndicators::Kind kind)
{
    using EditorIndicators::Kind;
    EditorIndicators::Pool& pool = EditorIndicators::shared();
    const bool first = pool.peek(kind) < 0;
    const int id = pool.id(kind);
    if (id < 0) return -1;
    switch (kind) {
    case Kind::ScopeFrame:
        if (m_scopeFrame.indicator() == id) break;
        m_scopeFrame.setIndicator(id);
        applyScopeFrameStyle();
        break;
    case Kind::ReplaceMarks:
        if (m_replaceMarks.indicator() == id) break;
        m_replaceMarks.setIndicators(id, pool.id(Kind::ReplaceDeletions));
        applyReplaceMarksStyle();
        break;
    case Kind::FlowTabs:
        if (m_flowTabs.indicator() == id) break;
        m_flowTabs.setIndicator(id);
        for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {   // the padding marks stay invisible
            if (hSci) ::SendMessage(hSci, SCI_INDICSETSTYLE, id, INDIC_HIDDEN);
        }
        break;
    case Kind::MarkMatches:
        if (first) applyMatchMarksStyle();
        break;
    case Kind::Duplicates:
        if (first) applyDuplicateStyle();
        break;
    case Kind::ReplaceDeletions:
    case Kind::Count:
        break;
    }
    return id;
}

// Long runs of Flow Tabs report how far they are, the status line repaints at once; once done it shows what it showed
// before
void MultiReplace::initFlowTabsProgress()
{
    m_flowTabs.setProgress([this](bool padding, int percent) {
        if (percent >= 100) {
            if (m_flowTabsProgress) showStatusMessage(m_flowTabsStatusText, m_flowTabsStatusType, false, true);
            m_flowTabsProgress = false;
            return;
        }
        if (!m_flowTabsProgress) {
            const HWND status = ::GetDlgItem(_hSelf, IDC_STATUS_MESSAGE);
            std::vector<wchar_t> text(static_cast<size_t>(::GetWindowTextLength(status)) + 1, L'\0');
            ::GetWindowText(status, text.data(), static_cast<int>(text.size()));
            m_flowTabsStatusText = text.data();
            m_flowTabsStatusType = _lastMessageStatus;
            m_flowTabsProgress = true;
        }
        showStatusMessage(LM.get(padding ? L"status_tabs_aligning" : L"status_tabs_removing") + L" " + std::to_wstring(percent) + L"%",
            MessageStatus::Info, false, true);
    });
}

void MultiReplace::initializeListView() {
    _replaceListView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
    SetWindowSubclass(_replaceListView, &MultiReplace::ListViewSubclassProc, 0, reinterpret_cast<DWORD_PTR>(this));
    createListViewColumns();
    ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);

    // Set tooltips based on isHoverTextEnabled
    DWORD extendedStyle = LVS_EX_FULLROWSELECT | LVS_EX_HEADERDRAGDROP;
    if (isHoverTextEnabled) {
        extendedStyle |= LVS_EX_INFOTIP; // Enable tooltips
    }
    ListView_SetExtendedListViewStyle(_replaceListView, extendedStyle);

    // Initialize columnSortOrder with Unsorted state for all sortable columns
    columnSortOrder[ColumnID::FIND_COUNT] = SortDirection::Unsorted;
    columnSortOrder[ColumnID::REPLACE_COUNT] = SortDirection::Unsorted;
    columnSortOrder[ColumnID::FIND_TEXT] = SortDirection::Unsorted;
    columnSortOrder[ColumnID::REPLACE_TEXT] = SortDirection::Unsorted;
    columnSortOrder[ColumnID::COMMENTS] = SortDirection::Unsorted;

}

void MultiReplace::initializeDragAndDrop() {
    dropTarget = new DropTarget(this);
    HRESULT hr = ::RegisterDragDrop(_replaceListView, dropTarget);

    if (FAILED(hr)) {
        // COM-correct cleanup: Release() will delete the object when refCount reaches 0
        dropTarget->Release();
        dropTarget = nullptr;
    }

    // Tab bar also accepts drops (Windows needs a separate IDropTarget per HWND).
    HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
    if (hTab) {
        tabBarDropTarget = new DropTarget(this);
        HRESULT hr2 = ::RegisterDragDrop(hTab, tabBarDropTarget);
        if (FAILED(hr2)) {
            tabBarDropTarget->Release();
            tabBarDropTarget = nullptr;
        }
    }
}

namespace {
    // A combo box selects its whole text when it is resized or restyled. Across
    // such a pass the focused field keeps its selection, the others show none.
    class ComboSelectionGuard {
    public:
        ComboSelectionGuard(HWND hDlg, const std::map<int, ControlInfo>& controls)
        {
            for (const auto& [id, info] : controls) {
                if (!info.className || wcscmp(info.className, WC_COMBOBOX) != 0) continue;
                COMBOBOXINFO cbi = { sizeof(COMBOBOXINFO) };
                const HWND hCombo = GetDlgItem(hDlg, id);
                if (!hCombo || !GetComboBoxInfo(hCombo, &cbi) || !cbi.hwndItem) continue;
                Selection sel{ cbi.hwndItem, 0, 0 };
                SendMessage(sel.hEdit, EM_GETSEL, reinterpret_cast<WPARAM>(&sel.start), reinterpret_cast<LPARAM>(&sel.end));
                _selections.push_back(sel);
            }
        }

        ~ComboSelectionGuard()
        {
            const HWND hFocus = GetFocus();
            for (const Selection& sel : _selections) {
                if (sel.hEdit == hFocus)
                    SendMessage(sel.hEdit, EM_SETSEL, static_cast<WPARAM>(sel.start), static_cast<LPARAM>(sel.end));
                else
                    SendMessage(sel.hEdit, EM_SETSEL, static_cast<WPARAM>(-1), 0);
            }
        }

        ComboSelectionGuard(const ComboSelectionGuard&) = delete;
        ComboSelectionGuard& operator=(const ComboSelectionGuard&) = delete;

    private:
        struct Selection { HWND hEdit; DWORD start; DWORD end; };
        std::vector<Selection> _selections;
    };
}

void MultiReplace::moveAndResizeControls(bool moveStatic) {
    int moveCount = 0;
    for (const auto& pair : ctrlMap) {
        if (GetDlgItem(_hSelf, pair.first)) moveCount++;
    }
    if (moveCount == 0) return;

    HDWP hdwp = BeginDeferWindowPos(moveCount);
    if (!hdwp) return;

    // Restores on return, after EndDeferWindowPos has run the moves
    const ComboSelectionGuard comboSelections(_hSelf, ctrlMap);

    for (const auto& pair : ctrlMap) {
        int ctrlId = pair.first;
        const ControlInfo& ctrlInfo = pair.second;

        HWND resizeHwnd = GetDlgItem(_hSelf, ctrlId);
        if (!resizeHwnd) continue;

        // Skip static controls during resize operations to preserve layout stability
        if (!moveStatic && ctrlInfo.isStatic) {
            continue;
        }

        // 1. Target Geometry
        int targetX = ctrlInfo.x;
        int targetY = ctrlInfo.y;
        int targetW = ctrlInfo.cx;
        int targetH = ctrlInfo.cy;

        // Special height for ComboBoxes
        bool isDynamicHeightCombo = (ctrlId == IDC_FIND_EDIT || ctrlId == IDC_REPLACE_EDIT ||
            ctrlId == IDC_DIR_EDIT || ctrlId == IDC_FILTER_EDIT);

        if (isDynamicHeightCombo) {
            COMBOBOXINFO cbi = { sizeof(COMBOBOXINFO) };
            if (GetComboBoxInfo(resizeHwnd, &cbi)) {
                targetH = cbi.rcItem.bottom - cbi.rcItem.top;
            }
        }

        // Queue Move
        hdwp = DeferWindowPos(hdwp, resizeHwnd, nullptr, targetX, targetY, targetW, targetH,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOCOPYBITS);
    }

    EndDeferWindowPos(hdwp);

    // The tab row follows its tabs, not the control map. Running this at the end
    // of every layout pass keeps it right whichever caller triggered the pass
    // (resize, visibility toggle, search bar show/hide, scale change).
    layoutTabStrip();
}

void MultiReplace::applyNppDarkModeTheme(ULONG flags) {
    const ComboSelectionGuard comboSelections(_hSelf, ctrlMap);
    ::SendMessage(nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, static_cast<WPARAM>(flags), reinterpret_cast<LPARAM>(_hSelf));
}

void MultiReplace::updateTwoButtonsVisibility() {
    BOOL twoButtonsMode = IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED;

    auto setVisibility = [this](const std::vector<int>& elements, bool condition) {
        for (int id : elements) {
            ShowWindow(GetDlgItem(_hSelf, id), condition ? SW_SHOW : SW_HIDE);
        }
        };

    // Replace-Buttons
    setVisibility({ IDC_REPLACE_ALL_SMALL_BUTTON, IDC_REPLACE_BUTTON }, twoButtonsMode);
    setVisibility({ IDC_REPLACE_ALL_BUTTON }, !twoButtonsMode);

    // Find-Buttons
    setVisibility({ IDC_FIND_NEXT_BUTTON, IDC_FIND_PREV_BUTTON }, twoButtonsMode);
    setVisibility({ IDC_FIND_ALL_BUTTON }, !twoButtonsMode);

    // Mark-Buttons
    setVisibility({ IDC_MARK_MATCHES_BUTTON, IDC_COPY_MARKED_TEXT_BUTTON }, twoButtonsMode);
    setVisibility({ IDC_MARK_BUTTON }, !twoButtonsMode);

    // Legacy buttons: always hidden (Load/Save are now icon buttons in status row)
    setVisibility({ IDC_LOAD_LIST_BUTTON, IDC_SAVE_BUTTON, IDC_SAVE_AS_BUTTON }, false);

    updateFilesPanel();
}

void MultiReplace::updateListViewFrame()
{
    HWND lv = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
    if (!lv) return;

    const ControlInfo& ci = ctrlMap[IDC_REPLACE_LIST];
    MoveWindow(lv, ci.x, ci.y, ci.cx, ci.cy, TRUE);
}

void MultiReplace::repaintPanelContents(HWND hGrp, const std::wstring& title)
{
    // Keep the caption in sync
    SetDlgItemText(_hSelf, IDC_FILE_OPS_GROUP, title.c_str());

    // Never repaint the frame if the group is hidden. This avoids "ghost frames".
    if (!IsWindowVisible(hGrp)) {
        return; // Title updated for next show; no drawing while hidden.
    }

    // Map group rect to parent coordinates
    RECT rcGrp;
    GetWindowRect(hGrp, &rcGrp);
    MapWindowPoints(HWND_DESKTOP, _hSelf, reinterpret_cast<LPPOINT>(&rcGrp), 2);

    // Clean the parent background in the group area
    RedrawWindow(_hSelf, &rcGrp, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_NOCHILDREN);

    // Redraw the groupbox (including non-client frame)
    RedrawWindow(hGrp, nullptr, nullptr,
        RDW_INVALIDATE | RDW_UPDATENOW | RDW_NOERASE | RDW_NOCHILDREN | RDW_FRAME);

    // Redraw visible children (no erase to prevent flicker)
    for (const FilesPanelCtrl& ctrl : kFilesPanelCtrls) {
        if (ctrl.id == IDC_FILE_OPS_GROUP) continue;
        HWND hChild = GetDlgItem(_hSelf, ctrl.id);
        if (IsWindow(hChild) && IsWindowVisible(hChild)) {
            RedrawWindow(hChild, nullptr, nullptr,
                RDW_INVALIDATE | RDW_UPDATENOW | RDW_NOERASE);
        }
    }
}

// Single source of truth for whether the files panel area is allocated.
bool MultiReplace::isFilesPanelNeeded() const
{
    return isReplaceInFiles || isFindAllInFiles || isReplaceAllInDocs || isFindAllInDocs;
}

// Check a filename against a semicolon-separated wildcard filter.
// Supports positive (*.log) and exclusion (!*.bak) patterns, same syntax
// as the "Filter" field in the Replace-in-Files panel.
bool MultiReplace::matchesDocFilter(const std::wstring& fileName, const std::wstring& filter) const
{
    if (filter.empty() || filter == L"*.*" || filter == L"*")
        return true;

    bool hasPositivePattern = false;
    bool matchedPositive = false;

    for (const std::wstring& pattern : StringUtils::splitFilterPatterns(filter)) {
        if (pattern[0] == L'!') {
            std::wstring excl = pattern.substr(1);
            if (!excl.empty() && PathMatchSpecW(fileName.c_str(), excl.c_str()))
                return false;   // exclusion hit -> reject
        }
        else {
            hasPositivePattern = true;
            if (PathMatchSpecW(fileName.c_str(), pattern.c_str()))
                matchedPositive = true;
        }
    }
    // No positive patterns (only exclusions) -> include everything not excluded.
    // Positive patterns present but none matched -> reject.
    return hasPositivePattern ? matchedPositive : true;
}

// Filter and Tab color follow "All documents" in Docs mode; Files mode always uses the filter.
void MultiReplace::updateFilterControlsState()
{
    const bool inDocsMode = (isReplaceAllInDocs || isFindAllInDocs);
    const bool filtered = !inDocsMode || (IsDlgButtonChecked(_hSelf, IDC_ALL_DOCS_CHECKBOX) != BST_CHECKED);
    EnableWindow(GetDlgItem(_hSelf, IDC_FILTER_EDIT), filtered);
    EnableWindow(GetDlgItem(_hSelf, IDC_FILTER_STATIC), filtered);
    // IDC_FILTER_HELP (?) stays always enabled so its tooltip remains accessible

    const bool byColor = inDocsMode && filtered && tabColorsSupported();
    EnableWindow(GetDlgItem(_hSelf, IDC_TAB_COLOR_STATIC), byColor);
    EnableWindow(GetDlgItem(_hSelf, IDC_TAB_COLOR_COMBO), byColor);
    EnableWindow(GetDlgItem(_hSelf, IDC_TAB_COLOR_SWATCH), byColor);
    redrawTabColorSwatch();
}

// The filter field keeps one text per mode: the outgoing mode keeps what was typed.
void MultiReplace::swapFilterText(bool toDocsMode)
{
    std::wstring& outgoing = toDocsMode ? _filesFilter : _docsFilter;
    outgoing = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    setTextInDialogItem(_hSelf, IDC_FILTER_EDIT, toDocsMode ? _docsFilter : _filesFilter);
}

// Shows the controls of the active mode beside the shared ones.
void MultiReplace::showFilesPanelMode(bool inDocsMode, bool inFilesMode)
{
    for (const FilesPanelCtrl& ctrl : kFilesPanelCtrls) {
        if (ctrl.mode == FilesPanelMode::Both) continue;
        const bool visible = (ctrl.mode == FilesPanelMode::Docs) ? inDocsMode : inFilesMode;
        ShowWindow(GetDlgItem(_hSelf, ctrl.id), visible ? SW_SHOW : SW_HIDE);
    }
    updateFilterControlsState();
}

// The Tab color entries in DocScope's choice order, one per color of Notepad++'s Apply Color menu;
// selects the stored mask, which falls back to Any without an entry.
void MultiReplace::fillTabColorCombo()
{
    HWND hCombo = GetDlgItem(_hSelf, IDC_TAB_COLOR_COMBO);
    if (!hCombo) return;

    const int colorCount = static_cast<int>(NppStyleKit::ColorTools::nppTabColors(nppData._nppHandle).size());
    SendMessage(hCombo, CB_RESETCONTENT, 0, 0);
    for (const std::wstring& text : tabColorChoiceTexts(colorCount))
        SendMessage(hCombo, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(text.c_str()));
    const int choice = DocScope::choiceFromMask(_docsTabColorMask, colorCount);
    _docsTabColorMask = DocScope::maskFromChoice(choice, colorCount);
    SendMessage(hCombo, CB_SETCURSEL, static_cast<WPARAM>(choice), 0);
    redrawTabColorSwatch();
}

// Tab color entry for the font's text height: swatch square, then the text
MultiReplace::TabColorItemLayout MultiReplace::tabColorItemLayout(int textHeight)
{
    const int swatchLeft = sx(3);
    const int swatchSide = std::max(6, textHeight * 3 / 4);
    return { swatchLeft, swatchSide, swatchLeft + swatchSide + sx(5) };
}

// Widest entry of the current language behind its swatch, plus frame and arrow button
int MultiReplace::tabColorComboWidth()
{
    HDC hdc = GetDC(nullptr);
    if (!hdc) return 0;
    const HGDIOBJ oldFont = SelectObject(hdc, font(FontRole::Normal1));

    TEXTMETRICW tm{};
    GetTextMetricsW(hdc, &tm);
    int textWidth = 0;
    const int colorCount = static_cast<int>(NppStyleKit::ColorTools::nppTabColors(nppData._nppHandle).size());
    for (const std::wstring& text : tabColorChoiceTexts(colorCount)) {
        SIZE size{};
        GetTextExtentPoint32W(hdc, text.c_str(), static_cast<int>(text.size()), &size);
        textWidth = std::max(textWidth, static_cast<int>(size.cx));
    }
    SelectObject(hdc, oldFont);
    ReleaseDC(nullptr, hdc);

    const int arrowWidth = dpiMgr->getCustomMetricOrFallback(SM_CXVSCROLL, static_cast<UINT>(dpiMgr->getDPIX()), sx(17));
    return tabColorItemLayout(tm.tmHeight).textLeft + textWidth + sx(8) + arrowWidth;
}

// Owner-drawn rows ignore WM_SETFONT: take field and row height from the Filter field
void MultiReplace::syncTabColorComboHeights()
{
    HWND hFilter = GetDlgItem(_hSelf, IDC_FILTER_EDIT);
    HWND hCombo = GetDlgItem(_hSelf, IDC_TAB_COLOR_COMBO);
    if (!hFilter || !hCombo) return;

    for (const WPARAM part : { static_cast<WPARAM>(-1), WPARAM{ 0 } }) {  // selection field, list rows
        const LRESULT height = SendMessage(hFilter, CB_GETITEMHEIGHT, part, 0);
        if (height > 0) SendMessage(hCombo, CB_SETITEMHEIGHT, part, height);
    }
}

// The list shows Notepad++'s sample before each color as on its Apply Color menu, every color before Marked.
// The closed field shows the name only: in dark mode Notepad++ paints that field itself, the swatch beside it the color.
void MultiReplace::drawTabColorItem(const DRAWITEMSTRUCT& dis)
{
    const int choice = static_cast<int>(dis.itemID);  // -1 while the list is empty
    if (choice < 0) return;
    const LRESULT length = SendMessage(dis.hwndItem, CB_GETLBTEXTLEN, dis.itemID, 0);
    if (length == CB_ERR) return;

    std::wstring text(static_cast<size_t>(length) + 1, L'\0');
    SendMessage(dis.hwndItem, CB_GETLBTEXT, dis.itemID, reinterpret_cast<LPARAM>(text.data()));
    text.resize(static_cast<size_t>(length));

    // The list draws every row into the same DC: keep its colors (WM_CTLCOLORLISTBOX) for the next row
    const int savedDC = SaveDC(dis.hDC);
    const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);
    const bool inField = (dis.itemState & ODS_COMBOBOXEDIT) != 0;
    // A focused field is highlighted in light mode; in dark mode Notepad++ gives it a focus frame
    const bool highlight = (dis.itemState & ODS_SELECTED) != 0 && !(inField && isDark);
    COLORREF textColor = GetTextColor(dis.hDC);
    if (highlight) {
        FillRect(dis.hDC, &dis.rcItem, GetSysColorBrush(COLOR_HIGHLIGHT));
        textColor = GetSysColor(COLOR_HIGHLIGHTTEXT);
    }
    else if (!inField) {
        SetDCBrushColor(dis.hDC, GetBkColor(dis.hDC));
        FillRect(dis.hDC, &dis.rcItem, static_cast<HBRUSH>(GetStockObject(DC_BRUSH)));
    }
    if (dis.itemState & ODS_DISABLED) textColor = _disabledColor;

    RECT textRect = dis.rcItem;
    if (inField) {
        textRect.left += sx(2);
    }
    else {
        TEXTMETRICW tm{};
        GetTextMetricsW(dis.hDC, &tm);
        const TabColorItemLayout layout = tabColorItemLayout(tm.tmHeight);
        const int left = dis.rcItem.left + layout.swatchLeft;
        const int top = dis.rcItem.top + (dis.rcItem.bottom - dis.rcItem.top - layout.swatchSide) / 2;
        drawTabColorSample(dis.hDC, { left, top, left + layout.swatchSide, top + layout.swatchSide },
            tabColorSample(choice, tabColorsInCombo(dis.hwndItem)), CLR_INVALID);
        textRect.left += layout.textLeft;
    }

    SetBkMode(dis.hDC, TRANSPARENT);
    SetTextColor(dis.hDC, textColor);
    DrawTextW(dis.hDC, text.c_str(), static_cast<int>(text.size()), &textRect,
        DT_SINGLELINE | DT_VCENTER | DT_NOPREFIX | DT_END_ELLIPSIS);
    if (inField && isDark && (dis.itemState & ODS_FOCUS))
        DrawFocusRect(dis.hDC, &dis.rcItem);
    RestoreDC(dis.hDC, savedDC);
}

// The chosen tab color beside the dropdown, drawn by MR alike in light and dark mode: its sample,
// every color for Marked, nothing for Any; dimmed while the color does not limit the run.
void MultiReplace::drawTabColorSwatch(const DRAWITEMSTRUCT& dis, bool disabled)
{
    HWND hCombo = GetDlgItem(_hSelf, IDC_TAB_COLOR_COMBO);
    const int choice = hCombo ? static_cast<int>(SendMessage(hCombo, CB_GETCURSEL, 0, 0)) : CB_ERR;
    const int width = dis.rcItem.right - dis.rcItem.left;
    const int height = dis.rcItem.bottom - dis.rcItem.top;
    const int side = std::min(width, height) - 2 * sx(2);
    const int left = dis.rcItem.left + (width - side) / 2;
    const int top = dis.rcItem.top + (height - side) / 2;

    const int savedDC = SaveDC(dis.hDC);
    drawTabColorSample(dis.hDC, { left, top, left + side, top + side },
        tabColorSample(choice, tabColorsInCombo(hCombo)), disabled ? _disabledColor : CLR_INVALID);
    RestoreDC(dis.hDC, savedDC);
}

// The swatch paints no background: the panel repaints behind it first, as for the status message
void MultiReplace::redrawTabColorSwatch()
{
    HWND hSwatch = GetDlgItem(_hSelf, IDC_TAB_COLOR_SWATCH);
    if (!hSwatch) return;
    RECT rect;
    GetWindowRect(hSwatch, &rect);
    MapWindowPoints(HWND_DESKTOP, _hSelf, reinterpret_cast<LPPOINT>(&rect), 2);
    InvalidateRect(_hSelf, &rect, TRUE);
    InvalidateRect(hSwatch, nullptr, FALSE);
}

// Notepad++ at least major.minor (NPPM_GETNPPVERSION with zero padding: 8.5.6 is 8 and 560); asked once
static bool nppAtLeast(int major, int paddedMinor)
{
    static const LRESULT version = ::SendMessage(nppData._nppHandle, NPPM_GETNPPVERSION, TRUE, 0);
    return HIWORD(version) > major || (HIWORD(version) == major && LOWORD(version) >= paddedMinor);
}

// Notepad++ 8.5.6 and later hands out the indicators MR draws with, older versions leave MR to pick them
void MultiReplace::initEditorIndicators()
{
    EditorIndicators::shared().setAllocate([] {
        if (!nppAtLeast(8, 560)) return EditorIndicators::NOT_HANDED_OUT;
        int first = -1;
        const bool given = ::SendMessage(nppData._nppHandle, NPPM_ALLOCATEINDICATOR, 1, reinterpret_cast<LPARAM>(&first)) != 0;
        return given && first >= 0 ? first : EditorIndicators::NONE_LEFT;
    });
}

// Notepad++ reports tab colors to plugins from 8.6.8 on; asked once.
bool MultiReplace::tabColorsSupported()
{
    static const bool supported = [] {
        const LRESULT version = ::SendMessage(nppData._nppHandle, NPPM_GETNPPVERSION, TRUE, 0);
        return DocScope::tabColorsAvailable(HIWORD(version), LOWORD(version));
    }();
    return supported;
}

// Discard stale mouse/command messages after a synchronous UI-blocking
// operation, preventing double-execution from queued clicks.
void MultiReplace::drainMessageQueue()
{
    // PeekMessage hands out WM_QUIT whatever the filter: put it back for Notepad++'s loop
    MSG msg;
    while (::PeekMessage(&msg, nullptr, WM_MOUSEFIRST, WM_MOUSELAST, PM_REMOVE)) {
        if (msg.message == WM_QUIT) { ::PostQuitMessage(static_cast<int>(msg.wParam)); return; }
    }
    while (::PeekMessage(&msg, _hSelf, WM_COMMAND, WM_COMMAND, PM_REMOVE)) {
        if (msg.message == WM_QUIT) { ::PostQuitMessage(static_cast<int>(msg.wParam)); return; }
    }
}

void MultiReplace::updateFilesPanel()
{
    // Persisted UI state to avoid unnecessary work
    static bool lastShow = false;
    static bool lastInDocsMode = false;
    static std::wstring lastTitleKey;

    const bool twoButtonsMode = (IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED);
    const bool inDocsMode = (isReplaceAllInDocs || isFindAllInDocs);
    const bool inFilesMode = (isReplaceInFiles || isFindAllInFiles);
    const bool show = (inFilesMode || inDocsMode) && !twoButtonsMode;

    // Determine title - unified logic for both Files and Docs panels.
    // The panel GroupBox always has the same size; only title and
    // which inner controls are visible changes between modes.
    std::wstring titleKey;
    if (inDocsMode && !inFilesMode) {
        bool both = isReplaceAllInDocs && isFindAllInDocs;
        titleKey = both ? L"panel_find_replace_in_docs"
            : isFindAllInDocs ? L"panel_find_in_docs"
            : L"panel_replace_in_docs";
    }
    else {
        bool both = isReplaceInFiles && isFindAllInFiles;
        titleKey = both ? L"panel_find_replace_in_files"
            : isFindAllInFiles ? L"panel_find_in_files"
            : L"panel_replace_in_files";
    }
    std::wstring titleText = LM.get(titleKey);

    HWND hGrp = GetDlgItem(_hSelf, IDC_FILE_OPS_GROUP);
    HWND hStatus = GetDlgItem(_hSelf, IDC_STATUS_MESSAGE);

    // Capture geometry BEFORE layout changes (used to clean freed area when hiding)
    RECT rcGrpBefore{};
    if (IsWindow(hGrp)) {
        GetWindowRect(hGrp, &rcGrpBefore);
        MapWindowPoints(HWND_DESKTOP, _hSelf, reinterpret_cast<LPPOINT>(&rcGrpBefore), 2);
    }
    RECT rcStatusBefore{};
    if (IsWindow(hStatus)) {
        GetWindowRect(hStatus, &rcStatusBefore);
        MapWindowPoints(HWND_DESKTOP, _hSelf, reinterpret_cast<LPPOINT>(&rcStatusBefore), 2);
    }

    // Case A) Visibility toggles: full show/hide + relayout + localized repaint
    if (show != lastShow)
    {

        // Toggle visibility of all panel controls
        for (const FilesPanelCtrl& ctrl : kFilesPanelCtrls) {
            ShowWindow(GetDlgItem(_hSelf, ctrl.id), show ? SW_SHOW : SW_HIDE);
        }

        // Layout after visibility change
        RECT rcClient; GetClientRect(_hSelf, &rcClient);
        positionAndResizeControls(rcClient.right - rcClient.left, rcClient.bottom - rcClient.top);
        updateListViewFrame();
        moveAndResizeControls(false);
        adjustWindowSize();
        onSelectionChanged();

        // Thaw parent painting
        SendMessage(_hSelf, WM_SETREDRAW, TRUE, 0);

        // Compute "after" rect for status (for union repaint when hiding)
        RECT rcStatusAfter{};
        if (IsWindow(hStatus)) {
            GetWindowRect(hStatus, &rcStatusAfter);
            MapWindowPoints(HWND_DESKTOP, _hSelf, reinterpret_cast<LPPOINT>(&rcStatusAfter), 2);
        }

        if (show) {
            EnableWindow(GetDlgItem(_hSelf, IDC_CANCEL_REPLACE_BUTTON), FALSE);

            if (inDocsMode != lastInDocsMode)
                swapFilterText(inDocsMode);
            showFilesPanelMode(inDocsMode, inFilesMode);

            // Showing: repaint panel (title + frame + children) safely
            repaintPanelContents(hGrp, titleText);
        }
        else {

            // Force controls that moved up to repaint (no erase to avoid flicker)
            const int idsShiftedUp[] = {
                IDC_REPLACE_LIST, IDC_STATUS_MESSAGE, IDC_LIST_TABS,
                IDC_LOAD_FROM_CSV_BUTTON, IDC_LOAD_LIST_BUTTON, IDC_NEW_LIST_BUTTON,
                IDC_TAB_LIST_DROPDOWN, IDC_TAB_SCROLL_LEFT, IDC_TAB_SCROLL_RIGHT,
                IDC_SAVE_TO_CSV_BUTTON,  IDC_SAVE_BUTTON, IDC_SAVE_AS_BUTTON,
                IDC_UP_BUTTON, IDC_DOWN_BUTTON
            };
            for (int id : idsShiftedUp) {
                HWND hCtrl = GetDlgItem(_hSelf, id);
                if (IsWindow(hCtrl) && IsWindowVisible(hCtrl)) {
                    RedrawWindow(hCtrl, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW | RDW_NOERASE);
                }
            }

            // IMPORTANT: Do NOT change the group title while hidden.
            // No SetDlgItemText() here - prevents any accidental frame repaint.
            lastTitleKey.clear();

        }
        RedrawWindow(_hSelf, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_FRAME | RDW_UPDATENOW);

        lastShow = show;
        if (show) {
            lastTitleKey = titleKey;
            lastInDocsMode = inDocsMode;
        }
        return;
    }

    // Case B) Still hidden: nothing to do (keep state clean)
    if (!show) {
        lastShow = false;
        lastInDocsMode = false;
        lastTitleKey.clear();
        return;
    }

    // Case C) Visible - mode changed (Files↔Docs) or only the title changed
    const bool modeChanged = (inDocsMode != lastInDocsMode);

    if (modeChanged)
    {
        swapFilterText(inDocsMode);
        showFilesPanelMode(inDocsMode, inFilesMode);
        onSelectionChanged();
        lastInDocsMode = inDocsMode;
    }

    if (titleKey != lastTitleKey)
    {
        // Repaint panel contents/title without relayout
        repaintPanelContents(hGrp, titleText);
        lastTitleKey = titleKey;
    }
}

void MultiReplace::setUIElementVisibility() {
    // Determine the state of mode radio buttons
    bool regexChecked = SendMessage(GetDlgItem(_hSelf, IDC_REGEX_RADIO), BM_GETCHECK, 0, 0) == BST_CHECKED;
    bool columnModeChecked = SendMessage(GetDlgItem(_hSelf, IDC_COLUMN_MODE_RADIO), BM_GETCHECK, 0, 0) == BST_CHECKED;

    // Whole Word must be disabled in regex mode (and unchecked to avoid stale state)
    HWND hWholeWord = GetDlgItem(_hSelf, IDC_WHOLE_WORD_CHECKBOX);
    if (regexChecked) {
        EnableWindow(hWholeWord, FALSE);
        SendMessageW(hWholeWord, BM_SETCHECK, BST_UNCHECKED, 0);
    }
    else {
        EnableWindow(hWholeWord, TRUE);
    }

    // Column-mode dependent controls
    const std::vector<int> columnRadioDependentElements = {
        IDC_COLUMN_SORT_ASC_BUTTON, IDC_COLUMN_SORT_DESC_BUTTON, IDC_COLUMN_DROP_BUTTON,
        IDC_COLUMN_COPY_BUTTON, IDC_COLUMN_HIGHLIGHT_BUTTON, IDC_COLUMN_GRIDTABS_BUTTON,
        IDC_COLUMN_DUPLICATES_BUTTON
    };
    for (int id : columnRadioDependentElements) {
        EnableWindow(GetDlgItem(_hSelf, id), columnModeChecked);
    }

    // Update the FIND_PREV_BUTTON state based on Regex and Selection mode
    // EnableWindow(GetDlgItem(_hSelf, IDC_FIND_PREV_BUTTON), !regexChecked);

    // Refresh the (L)/(E) marker: text follows the active tab's engine,
    // and the marker is greyed out while "Formula Support" is unchecked.
    syncEngineSelectorLabel();
}

void MultiReplace::drawGripper() {
    PAINTSTRUCT ps;
    HDC hdc = BeginPaint(_hSelf, &ps);

    RECT rect;
    GetClientRect(_hSelf, &rect);

    constexpr int GRIPPER_BASE_SIZE = 11;
    int gripperSize = sx(GRIPPER_BASE_SIZE);
    POINT startPoint = { rect.right - gripperSize, rect.bottom - gripperSize };

    int dotSize = sx(2);
    int gap = std::max(sx(1), 1);

    // Dark Mode aware color. Matches Notepad++'s own gripper (light
    // dots on dark background, dark dots on light background).
    bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);
    COLORREF dotColor = isDark ? RGB(200, 200, 200) : RGB(80, 80, 80);
    HBRUSH hBrush = CreateSolidBrush(dotColor);

    // Triangle pattern: 6 dots
    static constexpr int positions[3][3] = {
        {0, 0, 1},
        {0, 1, 1},
        {1, 1, 1}
    };

    for (int row = 0; row < 3; ++row)
    {
        for (int col = 0; col < 3; ++col)
        {
            if (positions[row][col] == 0) continue;

            int x = startPoint.x + col * (dotSize + gap);
            int y = startPoint.y + row * (dotSize + gap);
            RECT dotRect = { x, y, x + dotSize, y + dotSize };
            FillRect(hdc, &dotRect, hBrush);
        }
    }

    DeleteObject(hBrush);
    EndPaint(_hSelf, &ps);
}

void MultiReplace::SetWindowTransparency(HWND hwnd, BYTE alpha) {
    LONG style = GetWindowLong(hwnd, GWL_EXSTYLE);
    SetWindowLong(hwnd, GWL_EXSTYLE, style | WS_EX_LAYERED);
    SetLayeredWindowAttributes(hwnd, 0, alpha, LWA_ALPHA);
}

void MultiReplace::adjustWindowSize() {

    // Get the minimum allowed window size
    RECT minSize = calculateMinWindowFrame(_hSelf);
    int minHeight = minSize.bottom; // minSize.bottom is minHeight

    // Get the current window position and size
    RECT currentRect;
    GetWindowRect(_hSelf, &currentRect);
    int currentWidth = currentRect.right - currentRect.left;
    int currentX = currentRect.left;
    int currentY = currentRect.top;

    int newHeight = (useListEnabled || keepListVisible) ? std::max(useListOnHeight, minHeight) : SHRUNK_HEIGHT_scaled;

    // Adjust the window size while keeping the current position and width
    SetWindowPos(_hSelf, nullptr, currentX, currentY, currentWidth, newHeight, SWP_NOZORDER);
}

void MultiReplace::updateUseListState(bool isUpdate)
{   // isUpdate - specifies whether to update the existing tooltip (true) or create a new one (false)

    // Set the button text based on the current state and mode
    if (keepListVisible) {
        SetDlgItemText(_hSelf, IDC_USE_LIST_BUTTON, useListEnabled ? L"\u2630" : L"\u2500");
    }
    else {
        SetDlgItemText(_hSelf, IDC_USE_LIST_BUTTON, useListEnabled ? L"\u02C4" : L"\u02C5");
    }

    // No status messaging here on purpose: this UI-state refresher runs
    // from many paths (init, add-to-list, settings reload, theme change)
    // where a "List mode enabled" toast would be wrong or would step on a
    // fresher message. Toasts live at the toggle sites (IDC_USE_LIST_BUTTON).

    // Return early if tooltips are disabled
    if (!tooltipsEnabled) {
        return;
    }

    // Create the tooltip window if it doesn't exist yet
    if (!isUpdate && !_hUseListButtonTooltip)
    {
        _hUseListButtonTooltip = CreateWindowEx(
            0, TOOLTIPS_CLASS, nullptr,
            WS_POPUP | TTS_ALWAYSTIP | TTS_BALLOON,  // Use the same styles as in createAndShowWindows
            CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
            _hSelf, nullptr, hInstance, nullptr);

        if (!_hUseListButtonTooltip)
        {
            // Handle error if tooltip creation fails
            return;
        }

        // Activate the tooltip
        SendMessage(_hUseListButtonTooltip, TTM_ACTIVATE, TRUE, 0);

        // Apply dark mode theme to tooltip
        if (NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle)) {
            SetWindowTheme(_hUseListButtonTooltip, L"DarkMode_Explorer", nullptr);
        }
    }

    // Prepare the TOOLINFO structure
    TOOLINFO ti = {};
    ti.cbSize = sizeof(TOOLINFO);
    ti.hwnd = _hSelf;  // Parent window handle
    ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
    ti.uId = (UINT_PTR)GetDlgItem(_hSelf, IDC_USE_LIST_BUTTON);  // Associate with the specific control

    // Get tooltip text based on the list state
    LPCWSTR tooltipText = useListEnabled ? LM.getLPCW(L"tooltip_disable_list") : LM.getLPCW(L"tooltip_enable_list");
    ti.lpszText = const_cast<LPWSTR>(tooltipText);  // Assign the tooltip text

    // If it's an update, delete the old tooltip first
    if (isUpdate)
    {
        SendMessage(_hUseListButtonTooltip, TTM_DELTOOL, 0, reinterpret_cast<LPARAM>(&ti));
    }

    // Add or update the tooltip
    SendMessage(_hUseListButtonTooltip, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));
}

// Classic Mode: list mode goes on and the collapsed list shows with its buttons and tab row
void MultiReplace::expandReplaceList()
{
    useListEnabled = true;
    updateUseListState(true);
    adjustWindowSize();
    ShowWindow(_replaceListView, SW_SHOW);
    for (int id : { IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON, IDC_UP_BUTTON, IDC_DOWN_BUTTON })
        ShowWindow(GetDlgItem(_hSelf, id), SW_SHOW);
    setBottomRowVisible(true);
}

// Library Mode switch. Only the collapsed states need layout work: with
// the list active it stays visible either way and just the glyph changes.
// The flag is written straight through because the settings dialog reads
// it from the cache when it opens, so both entry points stay in step.
void MultiReplace::setKeepListVisible(bool enable)
{
    if (keepListVisible == enable) {
        return;
    }
    keepListVisible = enable;
    CFG.writeBool(optSec(L"KeepListVisible"), L"KeepListVisible", keepListVisible);

    if (!useListEnabled) {
        const std::vector<int> listToolbarButtons = {
            IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON,
            IDC_UP_BUTTON, IDC_DOWN_BUTTON
        };

        if (keepListVisible) {
            // Collapsed -> show the list as inactive (dimmed)
            adjustWindowSize();
            ShowWindow(_replaceListView, SW_SHOW);
            for (int id : listToolbarButtons)
                ShowWindow(GetDlgItem(_hSelf, id), SW_SHOW);
            setBottomRowVisible(true);
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
        else {
            // Inactive list without Library Mode -> collapse it
            if (_listSearchBarVisible) {
                hideListSearchBar();
            }
            ShowWindow(_replaceListView, SW_HIDE);
            for (int id : listToolbarButtons)
                ShowWindow(GetDlgItem(_hSelf, id), SW_HIDE);
            setBottomRowVisible(false);
            adjustWindowSize();
        }
    }

    updateUseListState(true);
}

// Context menu of the Use-List button, carrying the Library Mode switch.
// Same option and wording as in the settings dialog, both write the one
// flag, so the two entry points can never drift apart.
void MultiReplace::showUseListButtonMenu(int screenX, int screenY)
{
    HMENU hMenu = CreatePopupMenu();
    if (!hMenu) {
        return;
    }

    AppendMenu(hMenu, MF_STRING | (keepListVisible ? MF_CHECKED : MF_UNCHECKED),
        IDM_KEEP_LIST_VISIBLE, LM.getLPCW(L"ctxmenu_keep_list_visible"));

    TrackPopupMenu(hMenu, TPM_LEFTALIGN | TPM_TOPALIGN | TPM_RIGHTBUTTON,
        screenX, screenY, 0, _hSelf, nullptr);

    DestroyMenu(hMenu);
}

void MultiReplace::loadLanguageGlobal() {
    if (!nppData._nppHandle) return;

    wchar_t pluginDir[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINHOMEPATH, MAX_PATH, reinterpret_cast<LPARAM>(pluginDir));

    wchar_t langXml[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(langXml));
    wcscat_s(langXml, L"\\..\\..\\nativeLang.xml");

    LanguageManager::instance().load(pluginDir, langXml);
}

void MultiReplace::refreshUILanguage()
{
    // Reload language strings
    loadLanguageGlobal();

    if (!_MultiReplace._hSelf || !IsWindow(_MultiReplace._hSelf))
        return;

    // Rebuild ctrlMap with new language strings
    RECT rc;
    GetClientRect(_MultiReplace._hSelf, &rc);
    _MultiReplace.positionAndResizeControls(rc.right, rc.bottom);

    // Update all controls - SetWindowPos forces Windows to recalculate text extent
    {
        const ComboSelectionGuard comboSelections(_MultiReplace._hSelf, _MultiReplace.ctrlMap);
        for (auto& pair : _MultiReplace.ctrlMap) {
            HWND hCtrl = GetDlgItem(_MultiReplace._hSelf, pair.first);
            if (!hCtrl) continue;

            // Only controls with a windowName (skip edit fields/comboboxes)
            if (pair.second.windowName && pair.second.windowName[0] != L'\0') {
                SetWindowTextW(hCtrl, pair.second.windowName);
            }

            SetWindowPos(hCtrl, nullptr,
                pair.second.x, pair.second.y,
                pair.second.cx, pair.second.cy,
                SWP_NOZORDER | SWP_NOACTIVATE);
        }
    }

    // The tab color entries are list items, not window texts
    _MultiReplace.fillTabColorCombo();

    // The ctrlMap loop above resets split-button labels to their defaults
    // ("Find All" / "Replace All").  Re-apply the correct texts for the
    // currently active mode so the buttons stay in sync with the panel.
    if (_MultiReplace.isFindAllInDocs)
        SetDlgItemText(_MultiReplace._hSelf, IDC_FIND_ALL_BUTTON,
            LM.getW(L"split_button_find_in_docs"));
    else if (_MultiReplace.isFindAllInFiles)
        SetDlgItemText(_MultiReplace._hSelf, IDC_FIND_ALL_BUTTON,
            LM.getW(L"split_button_find_all_in_files"));

    if (_MultiReplace.isReplaceAllInDocs)
        SetDlgItemText(_MultiReplace._hSelf, IDC_REPLACE_ALL_BUTTON,
            LM.getW(L"split_button_replace_in_docs"));
    else if (_MultiReplace.isReplaceInFiles)
        SetDlgItemText(_MultiReplace._hSelf, IDC_REPLACE_ALL_BUTTON,
            LM.getW(L"split_button_replace_all_in_files"));

    // Refresh the Files/Docs panel title in the new language.
    // updateFilesPanel skips repaint when the title key is unchanged,
    // so repaint the GroupBox directly with the freshly translated text.
    {
        HWND hGrp = GetDlgItem(_MultiReplace._hSelf, IDC_FILE_OPS_GROUP);
        if (hGrp && IsWindowVisible(hGrp)) {
            const bool inDocsMode = (_MultiReplace.isReplaceAllInDocs || _MultiReplace.isFindAllInDocs);
            const bool inFilesMode = (_MultiReplace.isReplaceInFiles || _MultiReplace.isFindAllInFiles);

            std::wstring titleKey;
            if (inDocsMode && !inFilesMode) {
                bool both = _MultiReplace.isReplaceAllInDocs && _MultiReplace.isFindAllInDocs;
                titleKey = both ? L"panel_find_replace_in_docs"
                    : _MultiReplace.isFindAllInDocs ? L"panel_find_in_docs"
                    : L"panel_replace_in_docs";
            }
            else if (inFilesMode) {
                bool both = _MultiReplace.isReplaceInFiles && _MultiReplace.isFindAllInFiles;
                titleKey = both ? L"panel_find_replace_in_files"
                    : _MultiReplace.isFindAllInFiles ? L"panel_find_in_files"
                    : L"panel_replace_in_files";
            }

            if (!titleKey.empty())
                _MultiReplace.repaintPanelContents(hGrp, LM.get(titleKey));
        }
    }

    // Update ListView headers
    if (_MultiReplace._replaceListView) {
        auto& colIndices = _MultiReplace.columnIndices;
        LVCOLUMN lvc = {};
        lvc.mask = LVCF_TEXT;

        for (size_t i = 0; i < kHeaderTextMappingsCount; ++i) {
            ColumnID colId = static_cast<ColumnID>(kHeaderTextMappings[i].columnId);
            auto it = colIndices.find(colId);
            if (it != colIndices.end() && it->second >= 0) {
                lvc.pszText = LM.getW(kHeaderTextMappings[i].langKey);
                ListView_SetColumn(_MultiReplace._replaceListView, it->second, &lvc);
            }
        }

        // Update header tooltips
        if (_MultiReplace._hHeaderTooltip) {
            HWND hwndHeader = ListView_GetHeader(_MultiReplace._replaceListView);
            if (hwndHeader) {
                for (size_t i = 0; i < kHeaderTooltipMappingsCount; ++i) {
                    ColumnID colId = static_cast<ColumnID>(kHeaderTooltipMappings[i].columnId);
                    auto it = colIndices.find(colId);
                    if (it != colIndices.end() && it->second >= 0) {
                        TOOLINFO ti = { sizeof(TOOLINFO) };
                        ti.hwnd = hwndHeader;
                        ti.uId = static_cast<UINT_PTR>(it->second);
                        ti.lpszText = LM.getW(kHeaderTooltipMappings[i].langKey);
                        SendMessage(_MultiReplace._hHeaderTooltip, TTM_UPDATETIPTEXT, 0, reinterpret_cast<LPARAM>(&ti));
                    }
                }
            }
        }
    }

    // Update ConfigDialog
    _MultiReplaceConfig.refreshUILanguage();

    // Update Debug Window
    if (hDebugWnd && IsWindow(hDebugWnd)) {
        SetWindowTextW(hDebugWnd, LM.getLPCW(L"debug_title"));

        // Update buttons (IDs: 2=Next, 3=Stop, 4=Copy, 5=Run to End)
        HWND hBtn = GetDlgItem(hDebugWnd, 2);
        if (hBtn) SetWindowTextW(hBtn, LM.getLPCW(L"debug_btn_next"));
        hBtn = GetDlgItem(hDebugWnd, 3);
        if (hBtn) SetWindowTextW(hBtn, LM.getLPCW(L"debug_btn_stop"));
        hBtn = GetDlgItem(hDebugWnd, 4);
        if (hBtn) SetWindowTextW(hBtn, LM.getLPCW(L"debug_btn_copy"));
        hBtn = GetDlgItem(hDebugWnd, 5);
        if (hBtn) SetWindowTextW(hBtn, LM.getLPCW(L"debug_btn_run_to_end"));

        // Update ListView columns
        if (hDebugListView && IsWindow(hDebugListView)) {
            LVCOLUMN lvc = {};
            lvc.mask = LVCF_TEXT;
            lvc.pszText = LM.getW(L"debug_col_variable");
            ListView_SetColumn(hDebugListView, 0, &lvc);
            lvc.pszText = LM.getW(L"debug_col_type");
            ListView_SetColumn(hDebugListView, 1, &lvc);
            lvc.pszText = LM.getW(L"debug_col_value");
            ListView_SetColumn(hDebugListView, 2, &lvc);
        }
    }
    RedrawWindow(_MultiReplace._hSelf, nullptr, nullptr, RDW_ERASE | RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
}

#pragma endregion

#pragma region List Data Operations

void MultiReplace::addItemsToReplaceList(const std::vector<ReplaceItemData>& items, size_t insertPosition = std::numeric_limits<size_t>::max()) {
    // Determine the insert position
    if (insertPosition > replaceListData.size()) {
        insertPosition = replaceListData.size();
    }

    size_t startIndex = insertPosition;
    size_t endIndex = startIndex + items.size() - 1;

    // The entries are new to the list and get their ids here; redo brings back the same ones
    std::vector<ReplaceItemData> added(items);
    for (ReplaceItemData& item : added) item.id = generateUniqueID();

    // Insert items at the specified position
    replaceListData.insert(replaceListData.begin() + insertPosition, added.begin(), added.end());

    // Update the ListView
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create undo and redo actions
    UndoRedoAction action;

    // Undo action: Remove the added items
    action.undoAction = [this, startIndex, endIndex]() {
        // Remove items from the replace list
        replaceListData.erase(replaceListData.begin() + startIndex, replaceListData.begin() + endIndex + 1);

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Scroll to the position where items were removed
        scrollToIndices(startIndex, startIndex);

        markActiveTabDirty();
        };

    // Redo action: Re-insert the items
    action.redoAction = [this, added, startIndex, endIndex]() {
        replaceListData.insert(replaceListData.begin() + startIndex, added.begin(), added.end());

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select the re-inserted items
        for (size_t i = startIndex; i <= endIndex; ++i) {
            ListView_SetItemState(_replaceListView, static_cast<int>(i), LVIS_SELECTED, LVIS_SELECTED);
        }

        // Ensure visibility of the inserted items
        scrollToIndices(startIndex, endIndex);

        markActiveTabDirty();
        };

    // Push the action onto the undoStack
    URM.push(action.undoAction, action.redoAction, L"Add items");
}

void MultiReplace::removeItemsFromReplaceList(const std::vector<size_t>& indicesToRemove) {
    // Sort indices in descending order to handle shifting issues during removal
    std::vector<size_t> sortedIndices = indicesToRemove;
    std::sort(sortedIndices.rbegin(), sortedIndices.rend());

    // Store removed items along with their indices for undo purposes
    std::vector<std::pair<size_t, ReplaceItemData>> removedItemsWithIndices;
    for (size_t index : sortedIndices) {
        if (index < replaceListData.size()) {
            removedItemsWithIndices.emplace_back(index, replaceListData[index]);
            replaceListData.erase(replaceListData.begin() + index);
        }
    }

    // Update the ListView to reflect changes
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create undo and redo actions
    UndoRedoAction action;

    // Undo action: Re-insert the removed items at their original positions
    action.undoAction = [this, removedItemsWithIndices]() {
        for (auto it = removedItemsWithIndices.rbegin(); it != removedItemsWithIndices.rend(); ++it) {
            const auto& [index, item] = *it;
            if (index <= replaceListData.size()) {
                replaceListData.insert(replaceListData.begin() + index, item);
            }
        }

        // Update the ListView to include restored items
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select restored rows
        for (const auto& [index, _] : removedItemsWithIndices) {
            if (index < replaceListData.size()) {
                ListView_SetItemState(_replaceListView, static_cast<int>(index), LVIS_SELECTED, LVIS_SELECTED);
            }
        }

        // Calculate visible range and ensure restored rows are visible
        std::vector<size_t> indices;
        for (const auto& [index, _] : removedItemsWithIndices) {
            indices.push_back(index);
        }
        size_t firstIndex = *std::min_element(indices.begin(), indices.end());
        size_t lastIndex = *std::max_element(indices.begin(), indices.end());
        scrollToIndices(firstIndex, lastIndex);

        markActiveTabDirty();
        };

    // Redo action: Remove the same items again
    action.redoAction = [this, removedItemsWithIndices]() {
        // Sort indices in descending order to avoid shifting issues
        std::vector<size_t> sortedIndices;
        for (const auto& [index, _] : removedItemsWithIndices) {
            sortedIndices.push_back(index);
        }
        std::sort(sortedIndices.rbegin(), sortedIndices.rend());

        for (size_t index : sortedIndices) {
            if (index < replaceListData.size()) {
                replaceListData.erase(replaceListData.begin() + index);
            }
        }

        // Update the ListView to reflect removal
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Scroll to the position where deletion occurred
        if (!sortedIndices.empty()) {
            size_t minIndex = sortedIndices.back(); // Since sortedIndices is descending
            scrollToIndices(minIndex, minIndex);
        }

        markActiveTabDirty();
        };

    // Push the action to the undoStack
    URM.push(action.undoAction, action.redoAction, L"Remove items");
}

void MultiReplace::modifyItemInReplaceList(size_t index, const ReplaceItemData& newData) {
    // Store the original data
    ReplaceItemData originalData = replaceListData[index];

    // Modify the item
    replaceListData[index] = newData;

    // Mark dirty only for content changes (not enable/disable toggle)
    bool contentChanged = originalData.findText != newData.findText ||
        originalData.replaceText != newData.replaceText ||
        originalData.wholeWord != newData.wholeWord ||
        originalData.matchCase != newData.matchCase ||
        originalData.formulaSupport != newData.formulaSupport ||
        originalData.extended != newData.extended ||
        originalData.regex != newData.regex ||
        originalData.comments != newData.comments;
    if (contentChanged) {
        replaceListData[index].isDirty = true;
        replaceListData[index].lastModified = getCurrentTimestamp();
    }

    // Tab-level dirty. Any modification (including isEnabled toggle)
    // changes the list hash, so it is dirty from the tab/save
    // perspective even if no content fields changed.
    markActiveTabDirty();

    // Update the ListView item
    updateListViewItem(index);

    // Create Undo/Redo actions
    UndoRedoAction action;

    // Undo action: Restore the original data
    action.undoAction = [this, index, originalData]() {
        replaceListData[index] = originalData;
        updateListViewItem(index);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select and ensure visibility of the modified item
        ListView_SetItemState(_replaceListView, static_cast<int>(index), LVIS_SELECTED, LVIS_SELECTED);
        scrollToIndices(index, index);

        // Set focus to the ListView
        SetFocus(_replaceListView);

        markActiveTabDirty();
        };

    // Redo action: Apply the new data again
    action.redoAction = [this, index, newData]() {
        replaceListData[index] = newData;
        updateListViewItem(index);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select and ensure visibility of the modified item
        ListView_SetItemState(_replaceListView, static_cast<int>(index), LVIS_SELECTED, LVIS_SELECTED);
        scrollToIndices(index, index);

        // Set focus to the ListView
        SetFocus(_replaceListView);

        markActiveTabDirty();
        };

    // Push the action onto the undoStack
    URM.push(action.undoAction, action.redoAction, L"Modify item");
}

bool MultiReplace::moveItemsInReplaceList(std::vector<size_t>& indices, Direction direction) {
    if (indices.empty()) {
        return false; // No items to move
    }

    // Check the bounds
    if ((direction == Direction::Up && indices.front() == 0) ||
        (direction == Direction::Down && indices.back() == replaceListData.size() - 1)) {
        return false; // Out of bounds, do nothing
    }

    // Store pre-move indices for undo
    std::vector<size_t> preMoveIndices = indices;

    // Adjust indices for the move
    if (direction == Direction::Up) {
        for (size_t& idx : indices) {
            idx -= 1; // Adjust indices upwards
        }
    }
    else { // Direction::Down
        for (size_t& idx : indices) {
            idx += 1; // Adjust indices downwards
        }
    }

    // Perform the move
    // DOWN: iterate in reverse to prevent cascading swap overwrites
    // UP:   iterate forward  for the same reason
    bool reverseIterate = (direction == Direction::Down);
    if (reverseIterate) {
        for (size_t i = preMoveIndices.size(); i-- > 0;) {
            std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
        }
    }
    else {
        for (size_t i = 0; i < preMoveIndices.size(); ++i) {
            std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
        }
    }

    // Update the ListView
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create Undo/Redo actions
    UndoRedoAction action;

    action.undoAction = [this, preMoveIndices, indices, reverseIterate]() {
        // Undo uses the opposite iteration direction
        if (!reverseIterate) {
            for (size_t i = preMoveIndices.size(); i-- > 0;) {
                std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
            }
        }
        else {
            for (size_t i = 0; i < preMoveIndices.size(); ++i) {
                std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
            }
        }

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select the original positions
        for (size_t idx : preMoveIndices) {
            ListView_SetItemState(_replaceListView, static_cast<int>(idx), LVIS_SELECTED, LVIS_SELECTED);
        }

        // Ensure visibility of the moved items
        size_t firstIndex = *std::min_element(preMoveIndices.begin(), preMoveIndices.end());
        size_t lastIndex = *std::max_element(preMoveIndices.begin(), preMoveIndices.end());
        scrollToIndices(firstIndex, lastIndex);

        markActiveTabDirty();
        };

    action.redoAction = [this, preMoveIndices, indices, reverseIterate]() {
        if (reverseIterate) {
            for (size_t i = preMoveIndices.size(); i-- > 0;) {
                std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
            }
        }
        else {
            for (size_t i = 0; i < preMoveIndices.size(); ++i) {
                std::swap(replaceListData[preMoveIndices[i]], replaceListData[indices[i]]);
            }
        }

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select the moved positions
        for (size_t idx : indices) {
            ListView_SetItemState(_replaceListView, static_cast<int>(idx), LVIS_SELECTED, LVIS_SELECTED);
        }

        // Ensure visibility of the moved items
        size_t firstIndex = *std::min_element(indices.begin(), indices.end());
        size_t lastIndex = *std::max_element(indices.begin(), indices.end());
        scrollToIndices(firstIndex, lastIndex);

        markActiveTabDirty();
        };

    // Push the action onto the undoStack
    URM.push(action.undoAction, action.redoAction, L"Move items");

    // Deselect all items
    ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

    // Select the moved rows in their new positions
    for (size_t idx : indices) {
        ListView_SetItemState(_replaceListView, static_cast<int>(idx), LVIS_SELECTED, LVIS_SELECTED);
    }

    // Ensure visibility of the moved items
    size_t firstIndex = *std::min_element(indices.begin(), indices.end());
    size_t lastIndex = *std::max_element(indices.begin(), indices.end());
    scrollToIndices(firstIndex, lastIndex);

    return true;
}

void MultiReplace::sortItemsInReplaceList(const ListSort& before, const ListSort& after) {
    UndoRedoAction action;
    action.undoAction = [this, before]() { applyListSort(before); };
    action.redoAction = [this, after]() { applyListSort(after); };
    URM.push(action.undoAction, action.redoAction, L"Sort items");
}

// Entry ids from top to bottom
static std::vector<size_t> entryIds(const std::vector<ReplaceItemData>& list) {
    std::vector<size_t> ids;
    ids.reserve(list.size());
    for (const ReplaceItemData& item : list) ids.push_back(item.id);
    return ids;
}

MultiReplace::ListSort MultiReplace::listSort() const {
    return { entryIds(replaceListData), columnSortOrder, unsortedOrder };
}

// The list takes a recorded order with the sort state that went with it
void MultiReplace::applyListSort(const ListSort& sort) {
    arrangeReplaceList(ListOrder::arranged(sort.order, entryIds(replaceListData), false));
    columnSortOrder = sort.columns;
    unsortedOrder = sort.unsorted;

    updateHeaderSortDirection();
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();
}

// The list in a new order: for each row the row its entry comes from
void MultiReplace::arrangeReplaceList(const std::vector<size_t>& from) {
    std::vector<ReplaceItemData> arranged;
    arranged.reserve(from.size());
    for (size_t row : from) arranged.push_back(std::move(replaceListData[row]));
    replaceListData = std::move(arranged);
}

void MultiReplace::scrollToIndices(size_t firstIndex, size_t lastIndex) {
    if (firstIndex > lastIndex) {
        std::swap(firstIndex, lastIndex);
    }
    if (lastIndex >= replaceListData.size()) {
        lastIndex = replaceListData.empty() ? 0 : replaceListData.size() - 1;
    }

    // Get the client area of the ListView
    RECT rcClient;
    GetClientRect(_replaceListView, &rcClient);

    // Calculate the height of a single item in the ListView
    int itemHeight = ListView_GetItemSpacing(_replaceListView, TRUE) >> 16;

    // Calculate the number of fully visible items in the client area
    int visibleItemCount = rcClient.bottom / itemHeight;

    // Calculate the middle index of the range
    size_t middleIndex = firstIndex + (lastIndex - firstIndex) / 2;

    // Determine the desired top index so that the middle of the range is centered
    int desiredTopIndex = static_cast<int>(middleIndex) - (visibleItemCount / 2);

    // Ensure the desired top index is within valid bounds
    if (desiredTopIndex < 0) {
        desiredTopIndex = 0;
    }
    else if (desiredTopIndex + visibleItemCount > static_cast<int>(replaceListData.size())) {
        desiredTopIndex = static_cast<int>(replaceListData.size()) - visibleItemCount;
        if (desiredTopIndex < 0) {
            desiredTopIndex = 0;
        }
    }

    // Get the current top index of the ListView
    int currentTopIndex = ListView_GetTopIndex(_replaceListView);

    // Calculate the scroll offset in items
    int scrollItems = desiredTopIndex - currentTopIndex;

    // Scroll the ListView if necessary
    if (scrollItems != 0) {
        int scrollPixels = scrollItems * itemHeight;
        ListView_Scroll(_replaceListView, 0, scrollPixels);
    }
}

void MultiReplace::copyReportToClipboard() {
    // Copy Report always covers the whole list: it is a report of the run
    // over the entire list, not a selection-bound copy (that is the Copy
    // command). So selection is intentionally ignored here.
    std::vector<size_t> selectedIndices;

    int itemCount = ListView_GetItemCount(_replaceListView);
    for (int i = 0; i < itemCount; ++i) {
        selectedIndices.push_back(static_cast<size_t>(i));
    }

    if (selectedIndices.empty()) {
        showStatusMessage(LM.get(L"status_no_items_to_report"), MessageStatus::Error);
        return;
    }

    // Load settings from config. Same [Report] section the config dialog
    // writes (via optSec), so the dialog's template/header settings take
    // effect. Quoting is always Excel-style (quoteField): this is a one-way
    // report for spreadsheets, not a round-trip back into MR (that is what
    // the clipboard Copy does, with the internal escaped dialect).
    const auto& cfg = ConfigManager::instance();
    std::wstring templateStr = cfg.readString(optSec(L"ReportTemplate"), L"ReportTemplate",
        L"%FIND%\\t%REPLACE%\\t%FCOUNT%\\t%RCOUNT%\\t%COMMENT%\\t%MODIFIED%");
    bool includeHeader = cfg.readBool(optSec(L"ReportHeader"), L"ReportHeader", true);

    // This converts \t to real tabs in the TEMPLATE, not in the data
    std::wstring processedTemplate = StringUtils::processTemplateEscapes(templateStr);

    // Build output
    std::wstring output;

    // Add header row if enabled
    if (includeHeader) {
        std::wstring headerLine = processedTemplate;

        // Replace all variables with header names
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%FIND%", L"Find");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%REPLACE%", L"Replace");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%FCOUNT%", L"FindCount");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%RCOUNT%", L"ReplaceCount");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%COMMENT%", L"Comment");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%SEL%", L"Enabled");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%ROW%", L"Row");
        // Option flags
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%REGEX%", L"Regex");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%CASE%", L"MatchCase");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%WORD%", L"WholeWord");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%EXT%", L"Extended");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%VAR%", L"FormulaSupport");
        headerLine = StringUtils::replaceTemplateVar(headerLine, L"%MODIFIED%", L"Modified");

        // NO processTemplateEscapes here - already done above
        output += headerLine;
        if (!headerLine.empty() && headerLine.back() != L'\n') {
            output += L"\r\n";
        }
    }

    // Process each item
    for (size_t idx : selectedIndices) {
        if (idx >= replaceListData.size()) continue;

        const ReplaceItemData& item = replaceListData[idx];
        std::wstring line = processedTemplate;  // Use already-processed template

        // Excel-style quoting: doubles embedded quotes, keeps real
        // newlines/tabs inside the quoted field (RFC 4180), so spreadsheets
        // parse the report correctly.
        std::wstring findText = StringUtils::quoteField(item.findText);
        std::wstring replaceText = StringUtils::quoteField(item.replaceText);
        std::wstring comment = StringUtils::quoteField(item.comments);

        // Replace template variables - Main data
        line = StringUtils::replaceTemplateVar(line, L"%FIND%", findText);
        line = StringUtils::replaceTemplateVar(line, L"%REPLACE%", replaceText);
        line = StringUtils::replaceTemplateVar(line, L"%FCOUNT%", std::to_wstring(item.findCount >= 0 ? item.findCount : 0));
        line = StringUtils::replaceTemplateVar(line, L"%RCOUNT%", std::to_wstring(item.replaceCount >= 0 ? item.replaceCount : 0));
        line = StringUtils::replaceTemplateVar(line, L"%COMMENT%", comment);
        line = StringUtils::replaceTemplateVar(line, L"%SEL%", item.isEnabled ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%ROW%", std::to_wstring(idx + 1));

        // Replace template variables - Option flags
        line = StringUtils::replaceTemplateVar(line, L"%REGEX%", item.regex ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%CASE%", item.matchCase ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%WORD%", item.wholeWord ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%EXT%", item.extended ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%VAR%", item.formulaSupport ? L"1" : L"0");
        line = StringUtils::replaceTemplateVar(line, L"%MODIFIED%", item.lastModified);

        output += line;

        // Add newline if template doesn't end with one
        if (!line.empty() && line.back() != L'\n') {
            output += L"\r\n";
        }
    }

    // Copy to clipboard (reuse existing clipboard logic pattern)
    if (output.empty()) return;

    if (OpenClipboard(_hSelf)) {
        EmptyClipboard();
        const SIZE_T size = (output.size() + 1) * sizeof(wchar_t);
        HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, size);
        if (hMem) {
            if (void* p = GlobalLock(hMem)) {
                memcpy(p, output.c_str(), size);
                GlobalUnlock(hMem);
                if (SetClipboardData(CF_UNICODETEXT, hMem)) {
                    CloseClipboard();
                    showStatusMessage(LM.get(L"status_report_copied",
                        { std::to_wstring(selectedIndices.size()) }),
                        MessageStatus::Info);
                    return;
                }
            }
            GlobalFree(hMem);
        }
        CloseClipboard();
    }
    showStatusMessage(LM.get(L"status_report_failed"), MessageStatus::Error);
}

#pragma endregion

#pragma region ListView

HWND MultiReplace::CreateHeaderTooltip(HWND hwndParent)
{
    HWND hwndTT = CreateWindowEx(
        WS_EX_TOPMOST,
        TOOLTIPS_CLASS,
        nullptr,
        WS_POPUP | TTS_NOPREFIX | TTS_ALWAYSTIP,
        CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
        hwndParent,
        nullptr,
        GetModuleHandle(NULL),
        NULL
    );

    if (hwndTT)
    {
        SendMessage(hwndTT, TTM_ACTIVATE, TRUE, 0);
    }

    return hwndTT;
}

void MultiReplace::AddHeaderTooltip(HWND hwndTT, HWND hwndHeader, int columnIndex, LPCTSTR pszText) {
    RECT rect;
    Header_GetItemRect(hwndHeader, columnIndex, &rect);

    TOOLINFO ti = {};
    ti.cbSize = sizeof(TOOLINFO);
    ti.uFlags = TTF_SUBCLASS;
    ti.hwnd = hwndHeader;
    ti.hinst = GetModuleHandle(NULL);
    ti.uId = columnIndex;
    ti.lpszText = const_cast<LPWSTR>(pszText);
    ti.rect = rect;

    SendMessage(hwndTT, TTM_DELTOOL, 0, reinterpret_cast<LPARAM>(&ti));
    SendMessage(hwndTT, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));
}

// Default column order - used for initialization and reset
const std::vector<ColumnID> MultiReplace::defaultColumnOrder = {
    ColumnID::FIND_COUNT,
    ColumnID::REPLACE_COUNT,
    ColumnID::SELECTION,
    ColumnID::FIND_TEXT,
    ColumnID::REPLACE_TEXT,
    ColumnID::WHOLE_WORD,
    ColumnID::MATCH_CASE,
    ColumnID::FORMULA_SUPPORT,
    ColumnID::EXTENDED,
    ColumnID::REGEX,
    ColumnID::COMMENTS,
    ColumnID::LAST_MODIFIED,
    ColumnID::DELETE_BUTTON
};

bool MultiReplace::isColumnVisible(ColumnID id) const {
    switch (id) {
    case ColumnID::FIND_COUNT:    return isFindCountVisible;
    case ColumnID::REPLACE_COUNT: return isReplaceCountVisible;
    case ColumnID::COMMENTS:      return isCommentsColumnVisible;
    case ColumnID::LAST_MODIFIED: return isTimestampColumnVisible;
    case ColumnID::DELETE_BUTTON: return isDeleteButtonVisible;
        // Always-visible columns
    case ColumnID::SELECTION:
    case ColumnID::FIND_TEXT:
    case ColumnID::REPLACE_TEXT:
    case ColumnID::WHOLE_WORD:
    case ColumnID::MATCH_CASE:
    case ColumnID::FORMULA_SUPPORT:
    case ColumnID::EXTENDED:
    case ColumnID::REGEX:
        return true;
    default:
        return false;
    }
}

bool MultiReplace::validateColumnOrder(const std::vector<ColumnID>& order) const {
    // Must contain all ColumnIDs - no duplicates, no missing
    if (order.size() != defaultColumnOrder.size()) return false;

    std::set<ColumnID> seen(order.begin(), order.end());
    std::set<ColumnID> expected(defaultColumnOrder.begin(), defaultColumnOrder.end());
    return seen == expected;
}

void MultiReplace::syncColumnOrderFromHeader() {
    if (!_replaceListView) return;

    HWND hwndHeader = ListView_GetHeader(_replaceListView);
    int colCount = Header_GetItemCount(hwndHeader);
    if (colCount <= 0) return;

    // Read the visual column order from the header
    std::vector<int> visualOrder(colCount);
    ListView_GetColumnOrderArray(_replaceListView, colCount, visualOrder.data());

    // Build new columnOrder from visual positions
    std::vector<ColumnID> newOrder;
    for (int visualIdx : visualOrder) {
        ColumnID id = getColumnIDFromIndex(visualIdx);
        if (id != ColumnID::INVALID) {
            newOrder.push_back(id);
        }
    }

    // Re-add hidden columns at their original relative positions
    // (hidden columns are not in the ListView but must stay in columnOrder)
    std::vector<ColumnID> fullOrder;
    size_t visIdx = 0;
    for (ColumnID id : columnOrder) {
        if (!isColumnVisible(id)) {
            fullOrder.push_back(id);
        }
        else if (visIdx < newOrder.size()) {
            fullOrder.push_back(newOrder[visIdx]);
            ++visIdx;
        }
    }
    // Append any remaining visible columns (safety net)
    while (visIdx < newOrder.size()) {
        fullOrder.push_back(newOrder[visIdx++]);
    }

    if (validateColumnOrder(fullOrder)) {
        columnOrder = fullOrder;
    }
}

void MultiReplace::initColumnOrder() {
    if (columnOrder.empty() || !validateColumnOrder(columnOrder)) {
        columnOrder = defaultColumnOrder;
    }
}

void MultiReplace::insertSingleColumn(ColumnID id, int& currentIndex, int perColumnWidth, LVCOLUMN& lvc) {
    lvc.iSubItem = currentIndex;

    switch (id) {
    case ColumnID::FIND_COUNT:
        lvc.pszText = LM.getW(L"header_find_count");
        lvc.cx = findCountColumnWidth;
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::REPLACE_COUNT:
        lvc.pszText = LM.getW(L"header_replace_count");
        lvc.cx = replaceCountColumnWidth;
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::SELECTION:
        lvc.pszText = const_cast<LPWSTR>(L"\u2610");
        lvc.cx = getColumnWidth(ColumnID::SELECTION);
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::FIND_TEXT:
        lvc.pszText = LM.getW(L"header_find");
        lvc.cx = (findColumnLockedEnabled ? findColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::REPLACE_TEXT:
        lvc.pszText = LM.getW(L"header_replace");
        lvc.cx = (replaceColumnLockedEnabled ? replaceColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::WHOLE_WORD:
        lvc.pszText = LM.getW(L"header_whole_word");
        lvc.cx = checkMarkWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::MATCH_CASE:
        lvc.pszText = LM.getW(L"header_match_case");
        lvc.cx = checkMarkWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::FORMULA_SUPPORT:
        lvc.pszText = LM.getW(L"header_formula_support");
        lvc.cx = checkMarkWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::EXTENDED:
        lvc.pszText = LM.getW(L"header_extended");
        lvc.cx = checkMarkWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::REGEX:
        lvc.pszText = LM.getW(L"header_regex");
        lvc.cx = checkMarkWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::COMMENTS:
        lvc.pszText = LM.getW(L"header_comments");
        lvc.cx = (commentsColumnLockedEnabled ? commentsColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::LAST_MODIFIED:
        lvc.pszText = LM.getW(L"header_timestamp");
        lvc.cx = timestampWidth_scaled;
        lvc.fmt = LVCFMT_LEFT | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::DELETE_BUTTON:
        lvc.pszText = const_cast<LPWSTR>(L"");
        lvc.cx = crossWidth_scaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    default:
        return; // Unknown column - do not insert
    }

    ListView_InsertColumn(_replaceListView, currentIndex, &lvc);
    columnIndices[id] = currentIndex;
    ++currentIndex;
}

void MultiReplace::createListViewColumns(WidthMode mode) {
    LVCOLUMN lvc;
    ZeroMemory(&lvc, sizeof(lvc));
    lvc.mask = LVCF_FMT | LVCF_WIDTH | LVCF_TEXT | LVCF_SUBITEM;

    // Retrieve current column widths (before deleting columns).
    // Skipped during tab-switch / load / new-tab: the live ListView
    // still shows the previous tab's widths at this moment, and the
    // incoming widths are already in the globals from
    // restoreStateFromTab. Reading them here would cross-contaminate.
    if (!_suppressLiveWidthSync) {
        findCountColumnWidth = getColumnWidth(ColumnID::FIND_COUNT);
        replaceCountColumnWidth = getColumnWidth(ColumnID::REPLACE_COUNT);
        findColumnWidth = getColumnWidth(ColumnID::FIND_TEXT);
        replaceColumnWidth = getColumnWidth(ColumnID::REPLACE_TEXT);
        commentsColumnWidth = getColumnWidth(ColumnID::COMMENTS);
        deleteButtonColumnWidth = getColumnWidth(ColumnID::DELETE_BUTTON);
    }

    // Delete all existing columns
    int columnCount = Header_GetItemCount(ListView_GetHeader(_replaceListView));
    for (int i = columnCount - 1; i >= 0; --i) {
        ListView_DeleteColumn(_replaceListView, i);
    }
    columnIndices.clear();

    // Ensure column order is valid
    initColumnOrder();

    const ControlInfo& listCtrlInfo = ctrlMap[IDC_REPLACE_LIST];

    // Resolve the per-column width for the three dynamic columns.
    // Redistribute: all unlocked columns share an even perColumnWidth.
    // UseStored:    each dynamic column keeps its globals-restored
    //               width (which came from the target tab's TabState).
    //               Only runs when the tab's layout still matches the
    //               current window size - the lazy-relayout flag
    //               ensures we never land here with stale widths.
    int perColumnWidth = 0;
    if (mode == WidthMode::Redistribute) {
        ResizableColWidths widths = {
            _replaceListView,
            listCtrlInfo.cx,
            (isFindCountVisible) ? findCountColumnWidth : 0,
            (isReplaceCountVisible) ? replaceCountColumnWidth : 0,
            findColumnWidth,
            replaceColumnWidth,
            (isCommentsColumnVisible) ? commentsColumnWidth : 0,
            (isTimestampColumnVisible) ? timestampWidth_scaled : 0,
            (isDeleteButtonVisible) ? deleteButtonColumnWidth : 0,
            GetSystemMetrics(SM_CXVSCROLL),
            findColumnLockedEnabled,
            replaceColumnLockedEnabled,
            commentsColumnLockedEnabled,
            isCommentsColumnVisible
        };
        perColumnWidth = calcDynamicColWidth(widths);
    }

    // Create columns in user-defined order
    int currentIndex = 0;
    for (ColumnID id : columnOrder) {
        if (!isColumnVisible(id)) {
            columnIndices[id] = -1;  // Mark as not visible
            continue;
        }

        int width = perColumnWidth;
        if (mode == WidthMode::UseStored) {
            // Pick the stored width for this dynamic column.
            // Locked columns are already handled inside
            // insertSingleColumn (it substitutes the globals-locked
            // width regardless of the argument), so passing the
            // stored value is safe for all three.
            switch (id) {
            case ColumnID::FIND_TEXT:    width = findColumnWidth;    break;
            case ColumnID::REPLACE_TEXT: width = replaceColumnWidth; break;
            case ColumnID::COMMENTS:     width = commentsColumnWidth; break;
            default: break;
            }
        }
        insertSingleColumn(id, currentIndex, width, lvc);
    }

    updateHeaderSortDirection();
    updateHeaderSelection();
    updateListViewTooltips();
}

void MultiReplace::insertReplaceListItem(const ReplaceItemData& itemData) {
    int formulaSupport = IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED ? 1 : 0;

    // Return early if findText is empty and "Formula Support" is not enabled
    if (itemData.findText.empty() && formulaSupport == 0) {
        showStatusMessage(LM.get(L"status_no_find_string"), MessageStatus::Error);
        return;
    }

    _replaceListView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);

    // Check if itemData is already in the vector
    bool isDuplicate = false;
    for (const auto& existingItem : replaceListData) {
        if (existingItem.isDuplicateOf(itemData)) {
            isDuplicate = true;
            break;
        }
    }

    std::vector<ReplaceItemData> itemsToAdd = { itemData };
    itemsToAdd[0].isDirty = true;
    itemsToAdd[0].lastModified = getCurrentTimestamp();
    // The list order is the processing order: new entries go last unless the user wants them first
    const size_t newItemIndex = newEntriesAtTop ? 0 : replaceListData.size();

    // Without scrolling, an insert at the top carries selection and view one row down with the entries
    const bool shiftRows = !scrollToNewEntries && newItemIndex == 0;
    std::vector<int> selectedRows;
    int focusedRow = -1;
    if (shiftRows) {
        focusedRow = ListView_GetNextItem(_replaceListView, -1, LVNI_FOCUSED);
        for (int row = ListView_GetNextItem(_replaceListView, -1, LVNI_SELECTED); row != -1;
            row = ListView_GetNextItem(_replaceListView, row, LVNI_SELECTED)) {
            selectedRows.push_back(row);
        }
    }

    addItemsToReplaceList(itemsToAdd, newItemIndex);

    // The entry count changes with every add, so the message is feedback even when the list does not scroll
    const std::wstring messageId = isDuplicate ? L"status_duplicate_entry" : L"status_value_added";
    showStatusMessage(LM.get(messageId, { std::to_wstring(replaceListData.size()) }), MessageStatus::Success);

    // Update the item count in the ListView
    ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);

    if (scrollToNewEntries) {
        // Select and focus the new entry, so a following paste or Add lands below it
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED); // Delete previous selection
        ListView_SetItemState(_replaceListView, static_cast<int>(newItemIndex), LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(_replaceListView, static_cast<int>(newItemIndex), FALSE);
    }
    else if (shiftRows) {
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED | LVIS_FOCUSED);
        for (int row : selectedRows) {
            ListView_SetItemState(_replaceListView, row + 1, LVIS_SELECTED, LVIS_SELECTED);
        }
        if (focusedRow != -1) {
            ListView_SetItemState(_replaceListView, focusedRow + 1, LVIS_FOCUSED, LVIS_FOCUSED);
        }
        RECT rowRect{};
        if (ListView_GetItemRect(_replaceListView, 0, &rowRect, LVIR_BOUNDS)) {
            ListView_Scroll(_replaceListView, 0, rowRect.bottom - rowRect.top);
        }
    }

    // Update Header if there might be any changes
    updateHeaderSelection();
}

std::wstring getColumnIDText(ColumnID columnID) {
    switch (columnID) {
    case ColumnID::INVALID:          return L"INVALID";
    case ColumnID::FIND_COUNT:       return L"FIND_COUNT";
    case ColumnID::REPLACE_COUNT:    return L"REPLACE_COUNT";
    case ColumnID::SELECTION:        return L"SELECTION";
    case ColumnID::FIND_TEXT:        return L"FIND_TEXT";
    case ColumnID::REPLACE_TEXT:     return L"REPLACE_TEXT";
    case ColumnID::WHOLE_WORD:       return L"WHOLE_WORD";
    case ColumnID::MATCH_CASE:       return L"MATCH_CASE";
    case ColumnID::FORMULA_SUPPORT:    return L"FORMULA_SUPPORT";
    case ColumnID::EXTENDED:         return L"EXTENDED";
    case ColumnID::REGEX:            return L"REGEX";
    case ColumnID::COMMENTS:         return L"COMMENTS";
    case ColumnID::DELETE_BUTTON:    return L"DELETE_BUTTON";
    default:                         return L"UNKNOWN";
    }
}

int MultiReplace::getColumnWidth(ColumnID columnID) {

    int width = 0;

    switch (columnID) {
    case ColumnID::DELETE_BUTTON:
        width = crossWidth_scaled;
        break;
    case ColumnID::SELECTION:
        width = boxWidth_scaled;
        break;
    case ColumnID::WHOLE_WORD:
    case ColumnID::MATCH_CASE:
    case ColumnID::FORMULA_SUPPORT:
    case ColumnID::EXTENDED:
    case ColumnID::REGEX:
        width = checkMarkWidth_scaled;
        break;
    default:
        // For dynamic columns (Find, Replace, Comments, Find Count, Replace Count)
        auto it = columnIndices.find(columnID);
        if (it != columnIndices.end() && it->second != -1) {
            // Column exists, get width from ListView
            int index = it->second;
            width = ListView_GetColumnWidth(_replaceListView, index);
        }
        else {
            // Column does not exist, use default column width
            switch (columnID) {
            case ColumnID::FIND_COUNT:
                width = findCountColumnWidth;
                break;
            case ColumnID::REPLACE_COUNT:
                width = replaceCountColumnWidth;
                break;
            case ColumnID::FIND_TEXT:
                width = findColumnWidth;
                break;
            case ColumnID::REPLACE_TEXT:
                width = replaceColumnWidth;
                break;
            case ColumnID::COMMENTS:
                width = commentsColumnWidth;
                break;
            case ColumnID::LAST_MODIFIED:
                width = timestampWidth_scaled;
                break;
            default:
                width = MIN_GENERAL_WIDTH_scaled; // Fallback to minimum width
                break;
            }
        }

        // Ensure the width is at least MIN_GENERAL_WIDTH_scaled
        width = std::max(width, MIN_GENERAL_WIDTH_scaled);

        break;
    }

    return width;
}

int MultiReplace::calcDynamicColWidth(const ResizableColWidths& widths) {
    int totalWidthFixedColumns = boxWidth_scaled + (checkMarkWidth_scaled * 5)
        + widths.findCountWidth
        + widths.replaceCountWidth
        + widths.timestampWidth
        + widths.deleteWidth;

    // WS_BORDER on the ListView reserves a few pixels per side that are
    // not part of the usable client area. widths.listViewWidth is the
    // frame width from ctrlMap, so the inner content area is narrower
    // by roughly this amount. Deducting it here prevents the rightmost
    // column from slipping behind the scrollbar after a redistribute
    // pass (tab switch, resize, visibility toggle, ...). The value covers
    // WS_BORDER plus a small layout padding - not passed through sx()
    // because Windows borders are fixed pixels regardless of DPI.
    const int borderOverhead = 3;

    int totalRemainingWidth = widths.listViewWidth
        - widths.margin
        - borderOverhead
        - totalWidthFixedColumns
        - (widths.findLocked ? widths.findWidth : 0)
        - (widths.replaceLocked ? widths.replaceWidth : 0)
        - (widths.commentsLocked ? widths.commentsWidth : 0);

    int dynamicColumnCount = (!widths.findLocked)
        + (!widths.replaceLocked)
        + (!widths.commentsLocked && widths.commentsVisible);
    dynamicColumnCount = std::max(dynamicColumnCount, 1);

    return std::max(totalRemainingWidth / dynamicColumnCount, MIN_GENERAL_WIDTH_scaled);
}

// Redistribute widths for flagged tabs before persisting.
void MultiReplace::recomputeStoredWidthsForLazyTabs()
{
    // Arithmetic counterpart to a Redistribute pass, applied to every
    // tab still flagged as needing relayout (typically inactive tabs
    // after a panel resize). Without this, stored widths would persist
    // at the panel size from before the resize and load stale next
    // session, until the user touches each tab manually.
    if (_tabs.empty()) return;

    const ControlInfo& listCtrlInfo = ctrlMap[IDC_REPLACE_LIST];
    const int margin = GetSystemMetrics(SM_CXVSCROLL);

    for (auto& tabPtr : _tabs) {
        TabState& t = *tabPtr;
        if (!t.needsRelayout) continue;

        ResizableColWidths w = {
            _replaceListView,
            listCtrlInfo.cx,
            t.findCountVisible ? t.findCountWidth : 0,
            t.replaceCountVisible ? t.replaceCountWidth : 0,
            t.findWidth,
            t.replaceWidth,
            t.commentsVisible ? t.commentsWidth : 0,
            t.timestampVisible ? timestampWidth_scaled : 0,
            t.deleteButtonVisible ? deleteButtonColumnWidth : 0,
            margin,
            t.findLocked,
            t.replaceLocked,
            t.commentsLocked,
            t.commentsVisible
        };

        const int perCol = calcDynamicColWidth(w);

        if (!t.findLocked)                          t.findWidth = perCol;
        if (!t.replaceLocked)                       t.replaceWidth = perCol;
        if (!t.commentsLocked && t.commentsVisible) t.commentsWidth = perCol;

        t.needsRelayout = false;
    }
}

void MultiReplace::updateListViewAndColumns() {
    // Retrieve control information
    const ControlInfo& listCtrlInfo = ctrlMap[IDC_REPLACE_LIST];
    HWND listView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);

    // Retrieve column widths - skip during tab-switch refreshes for
    // the same reason as in createListViewColumns.
    if (!_suppressLiveWidthSync) {
        findCountColumnWidth = getColumnWidth(ColumnID::FIND_COUNT);
        replaceCountColumnWidth = getColumnWidth(ColumnID::REPLACE_COUNT);
        commentsColumnWidth = getColumnWidth(ColumnID::COMMENTS);
        deleteButtonColumnWidth = getColumnWidth(ColumnID::DELETE_BUTTON);
        findColumnWidth = getColumnWidth(ColumnID::FIND_TEXT);
        replaceColumnWidth = getColumnWidth(ColumnID::REPLACE_TEXT);
    }

    // Prepare the ResizableColWidths struct for dynamic width calculations
    ResizableColWidths widths = {
        listView,
        listCtrlInfo.cx,
        (isFindCountVisible) ? findCountColumnWidth : 0,
        (isReplaceCountVisible) ? replaceCountColumnWidth : 0,
        findColumnWidth,
        replaceColumnWidth,
        (isCommentsColumnVisible) ? commentsColumnWidth : 0,
        (isTimestampColumnVisible) ? timestampWidth_scaled : 0,
        (isDeleteButtonVisible) ? deleteButtonColumnWidth : 0,
        GetSystemMetrics(SM_CXVSCROLL),
        findColumnLockedEnabled,
        replaceColumnLockedEnabled,
        commentsColumnLockedEnabled,
        isCommentsColumnVisible
    };

    // Calculate dynamic column width
    int perColumnWidth = calcDynamicColWidth(widths);

    // Disable redraw to prevent flickering during updates
    SendMessage(listView, WM_SETREDRAW, FALSE, 0);

    // Update widths of dynamic columns
    if (columnIndices[ColumnID::FIND_TEXT] != -1) {
        int width = findColumnLockedEnabled ? findColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, columnIndices[ColumnID::FIND_TEXT], width);
    }
    if (columnIndices[ColumnID::REPLACE_TEXT] != -1) {
        int width = replaceColumnLockedEnabled ? replaceColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, columnIndices[ColumnID::REPLACE_TEXT], width);
    }
    if (columnIndices[ColumnID::COMMENTS] != -1) {
        int width = commentsColumnLockedEnabled ? commentsColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, columnIndices[ColumnID::COMMENTS], width);
    }

    if (columnIndices[ColumnID::FIND_COUNT] != -1) {
        ListView_SetColumnWidth(listView, columnIndices[ColumnID::FIND_COUNT], findCountColumnWidth);
    }
    if (columnIndices[ColumnID::REPLACE_COUNT] != -1) {
        ListView_SetColumnWidth(listView, columnIndices[ColumnID::REPLACE_COUNT], replaceCountColumnWidth);
    }

    // Resize the ListView control to the updated width and height
    updateListViewFrame();

    // Re-enable redraw after updates
    SendMessage(listView, WM_SETREDRAW, TRUE, 0);
}

void MultiReplace::updateListViewItem(size_t index) {
    if (index >= replaceListData.size()) return;

    const ReplaceItemData& item = replaceListData[index];

    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::FIND_TEXT], const_cast<LPWSTR>(item.findText.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::REPLACE_TEXT], const_cast<LPWSTR>(item.replaceText.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::COMMENTS], const_cast<LPWSTR>(item.comments.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::LAST_MODIFIED], const_cast<LPWSTR>(item.lastModified.c_str()));

    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::WHOLE_WORD], item.wholeWord ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::MATCH_CASE], item.matchCase ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::FORMULA_SUPPORT], item.formulaSupport ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::EXTENDED], item.extended ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::REGEX], item.regex ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), columnIndices[ColumnID::SELECTION], item.isEnabled ? const_cast<LPWSTR>(L"\u25A0") : const_cast<LPWSTR>(L"\u2610"));

    ListView_RedrawItems(_replaceListView, static_cast<int>(index), static_cast<int>(index));
}

COLORREF MultiReplace::dimmedListTextColor(int percent) const {
    const int keep = 100 - std::clamp(percent, 0, 100);
    return EditorPalette::blend(ListView_GetTextColor(_replaceListView), ListView_GetBkColor(_replaceListView), keep * 255 / 100);
}

std::wstring MultiReplace::getCurrentTimestamp() {
    SYSTEMTIME st;
    GetLocalTime(&st);
    wchar_t buf[24];
    swprintf_s(buf, L"%04d-%02d-%02d %02d:%02d:%02d", st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute, st.wSecond);
    return buf;
}

void MultiReplace::updateListViewTooltips() {
    if (!_replaceListView) return;

    // when disabled: ensure header tooltip is gone
    if (!tooltipsEnabled) {
        if (_hHeaderTooltip) { DestroyWindow(_hHeaderTooltip); _hHeaderTooltip = nullptr; }
        return;
    }

    HWND hwndHeader = ListView_GetHeader(_replaceListView);
    if (!hwndHeader) return;

    if (_hHeaderTooltip) { DestroyWindow(_hHeaderTooltip); _hHeaderTooltip = nullptr; }

    _hHeaderTooltip = CreateHeaderTooltip(hwndHeader);

    AddHeaderTooltip(_hHeaderTooltip, hwndHeader, columnIndices[ColumnID::WHOLE_WORD], LM.getW(L"tooltip_header_whole_word"));
    AddHeaderTooltip(_hHeaderTooltip, hwndHeader, columnIndices[ColumnID::MATCH_CASE], LM.getW(L"tooltip_header_match_case"));
    AddHeaderTooltip(_hHeaderTooltip, hwndHeader, columnIndices[ColumnID::FORMULA_SUPPORT], LM.getW(L"tooltip_header_formula_support"));
    AddHeaderTooltip(_hHeaderTooltip, hwndHeader, columnIndices[ColumnID::EXTENDED], LM.getW(L"tooltip_header_extended"));
    AddHeaderTooltip(_hHeaderTooltip, hwndHeader, columnIndices[ColumnID::REGEX], LM.getW(L"tooltip_header_regex"));
}

void MultiReplace::handleCopyBack(NMITEMACTIVATE* pnmia) {

    if (pnmia == nullptr || static_cast<size_t>(pnmia->iItem) >= replaceListData.size()) {
        return;
    }

    // Copy the data from the selected item back to the source interfaces
    ReplaceItemData& itemData = replaceListData[pnmia->iItem];

    // Update the controls directly
    SetWindowTextW(GetDlgItem(_hSelf, IDC_FIND_EDIT), itemData.findText.c_str());
    SetWindowTextW(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), itemData.replaceText.c_str());
    SendMessageW(GetDlgItem(_hSelf, IDC_WHOLE_WORD_CHECKBOX), BM_SETCHECK, itemData.wholeWord ? BST_CHECKED : BST_UNCHECKED, 0);
    SendMessageW(GetDlgItem(_hSelf, IDC_MATCH_CASE_CHECKBOX), BM_SETCHECK, itemData.matchCase ? BST_CHECKED : BST_UNCHECKED, 0);
    SendMessageW(GetDlgItem(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX), BM_SETCHECK, itemData.formulaSupport ? BST_CHECKED : BST_UNCHECKED, 0);
    SendMessageW(GetDlgItem(_hSelf, IDC_NORMAL_RADIO), BM_SETCHECK, (!itemData.regex && !itemData.extended) ? BST_CHECKED : BST_UNCHECKED, 0);
    SendMessageW(GetDlgItem(_hSelf, IDC_EXTENDED_RADIO), BM_SETCHECK, itemData.extended ? BST_CHECKED : BST_UNCHECKED, 0);
    SendMessageW(GetDlgItem(_hSelf, IDC_REGEX_RADIO), BM_SETCHECK, itemData.regex ? BST_CHECKED : BST_UNCHECKED, 0);

    // Enforce UI consistency: when regex is on, whole-word must be off in UI
    if (itemData.regex) {
        SendMessageW(GetDlgItem(_hSelf, IDC_WHOLE_WORD_CHECKBOX), BM_SETCHECK, BST_UNCHECKED, 0);
    }
    // Apply enable/disable rules (disables the checkbox if regex is on)
    setUIElementVisibility();
}

void MultiReplace::handleUpdateFromFields() {

    // Collect all selected indices
    std::vector<size_t> selectedIndices;
    int idx = -1;
    while ((idx = ListView_GetNextItem(_replaceListView, idx, LVNI_SELECTED)) != -1) {
        selectedIndices.push_back(static_cast<size_t>(idx));
    }

    if (selectedIndices.empty()) {
        showStatusMessage(LM.get(L"status_no_rows_selected_to_shift"), MessageStatus::Error);
        return;
    }

    // Read current values from input fields
    ReplaceItemData newData;
    newData.findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
    newData.replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);
    newData.wholeWord = (IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED);
    newData.matchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);
    newData.formulaSupport = (IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED);
    newData.extended = (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
    newData.regex = (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED);

    // Store original data for undo
    std::vector<std::pair<size_t, ReplaceItemData>> originalItems;
    for (size_t i : selectedIndices) {
        originalItems.emplace_back(i, replaceListData[i]);
    }

    // Apply new data to all selected rows
    for (size_t i : selectedIndices) {
        ReplaceItemData& item = replaceListData[i];
        item.findText = newData.findText;
        item.replaceText = newData.replaceText;
        item.wholeWord = newData.wholeWord;
        item.matchCase = newData.matchCase;
        item.formulaSupport = newData.formulaSupport;
        item.extended = newData.extended;
        item.regex = newData.regex;
        item.findCount = -1;
        item.replaceCount = -1;
        item.isDirty = true;
        item.lastModified = getCurrentTimestamp();
        updateListViewItem(i);
    }

    markActiveTabDirty();

    // Undo/Redo
    UndoRedoAction action;

    action.undoAction = [this, originalItems]() {
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);
        for (const auto& [index, origData] : originalItems) {
            replaceListData[index] = origData;
            updateListViewItem(index);
            ListView_SetItemState(_replaceListView, static_cast<int>(index), LVIS_SELECTED, LVIS_SELECTED);
        }
        if (!originalItems.empty()) {
            scrollToIndices(originalItems.front().first, originalItems.back().first);
        }
        SetFocus(_replaceListView);

        markActiveTabDirty();
        };

    action.redoAction = [this, selectedIndices, newData]() {
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);
        for (size_t i : selectedIndices) {
            ReplaceItemData& item = replaceListData[i];
            item.findText = newData.findText;
            item.replaceText = newData.replaceText;
            item.wholeWord = newData.wholeWord;
            item.matchCase = newData.matchCase;
            item.formulaSupport = newData.formulaSupport;
            item.extended = newData.extended;
            item.regex = newData.regex;
            item.findCount = -1;
            item.replaceCount = -1;
            item.isDirty = true;
            item.lastModified = getCurrentTimestamp();
            updateListViewItem(i);
            ListView_SetItemState(_replaceListView, static_cast<int>(i), LVIS_SELECTED, LVIS_SELECTED);
        }
        if (!selectedIndices.empty()) {
            scrollToIndices(selectedIndices.front(), selectedIndices.back());
        }
        SetFocus(_replaceListView);

        markActiveTabDirty();
        };

    URM.push(action.undoAction, action.redoAction, L"Update from fields");

    // Add to combo history
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), newData.findText);
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), newData.replaceText);

}

void MultiReplace::shiftListItem(const Direction& direction) {
    std::vector<size_t> selectedIndices;
    int i = -1;

    // Collect selected indices
    while ((i = ListView_GetNextItem(_replaceListView, i, LVNI_SELECTED)) != -1) {
        selectedIndices.push_back(i);
    }

    if (selectedIndices.empty()) {
        showStatusMessage(LM.get(L"status_no_rows_selected_to_shift"), MessageStatus::Error);
        return;
    }

    // Pass the selected indices to moveItemsInReplaceList
    if (!moveItemsInReplaceList(selectedIndices, direction)) {
        return;
    }

    // Deselect all items
    for (int j = 0; j < ListView_GetItemCount(_replaceListView); ++j) {
        ListView_SetItemState(_replaceListView, j, 0, LVIS_SELECTED | LVIS_FOCUSED);
    }

    // Re-select the shifted items
    for (size_t index : selectedIndices) {
        ListView_SetItemState(_replaceListView, static_cast<int>(index), LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
    }

    // Show status message when rows are successfully shifted
    showStatusMessage(LM.get(L"status_rows_shifted", { std::to_wstring(selectedIndices.size()) }), MessageStatus::Success);

    // Show Statistics
}

void MultiReplace::handleDeletion(NMITEMACTIVATE* pnmia) {

    if (pnmia == nullptr || static_cast<size_t>(pnmia->iItem) >= replaceListData.size()) {
        return;
    }
    // Store the index of the item to be deleted
    size_t itemIndex = static_cast<size_t>(pnmia->iItem);

    // Prepare a vector containing the index of the item to remove
    std::vector<size_t> indicesToRemove = { itemIndex };

    // Delegate the deletion and undo/redo logic to removeItemsFromReplaceList
    removeItemsFromReplaceList(indicesToRemove);

    // Update Header if there might be any changes
    updateHeaderSelection();

    InvalidateRect(_replaceListView, nullptr, TRUE);

    showStatusMessage(LM.get(L"status_one_row_deleted"), MessageStatus::Success);
}

void MultiReplace::deleteSelectedRows() {
    // Collect selected indices
    std::vector<size_t> selectedIndices;
    int i = -1;
    while ((i = ListView_GetNextItem(_replaceListView, i, LVNI_SELECTED)) != -1) {
        selectedIndices.push_back(static_cast<size_t>(i));
    }

    if (selectedIndices.empty()) {
        showStatusMessage(LM.get(L"status_no_rows_selected_to_delete"), MessageStatus::Error);
        return;
    }

    // Ensure indices are valid before calling removeItemsFromReplaceList
    for (size_t index : selectedIndices) {
        if (index >= replaceListData.size()) {
            showStatusMessage(LM.get(L"status_invalid_indices"), MessageStatus::Error);
            return;
        }
    }

    // Call the removeItemsFromReplaceList function
    removeItemsFromReplaceList(selectedIndices);

    // Deselect all items
    ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

    // Select the next available line
    size_t nextIndexToSelect = selectedIndices.back() < replaceListData.size()
        ? selectedIndices.back()
        : replaceListData.size() - 1;
    if (nextIndexToSelect < replaceListData.size()) {
        ListView_SetItemState(_replaceListView, static_cast<int>(nextIndexToSelect), LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
    }

    // Update Header if there might be any changes
    updateHeaderSelection();

    // Show status message
    showStatusMessage(LM.get(L"status_rows_deleted", { std::to_wstring(selectedIndices.size()) }), MessageStatus::Success);
}

void MultiReplace::sortReplaceListData(int columnID) {
    // Check if the column is sortable
    if (columnID != ColumnID::FIND_COUNT &&
        columnID != ColumnID::REPLACE_COUNT &&
        columnID != ColumnID::FIND_TEXT &&
        columnID != ColumnID::REPLACE_TEXT &&
        columnID != ColumnID::COMMENTS &&
        columnID != ColumnID::LAST_MODIFIED) {
        return;
    }

    // Preserve the selection
    auto selectedIDs = getSelectedRows();
    const ListSort before = listSort();

    // Determine the new sort direction (3-state cycle)
    SortDirection direction = SortDirection::Ascending;
    auto it = columnSortOrder.find(columnID);
    if (it != columnSortOrder.end()) {
        if (it->second == SortDirection::Ascending) {
            direction = SortDirection::Descending;
        }
        else if (it->second == SortDirection::Descending) {
            direction = SortDirection::Unsorted;
        }
    }

    // Sorting the unsorted list remembers its order, the third click brings it back
    const bool wasUnsorted = std::none_of(columnSortOrder.begin(), columnSortOrder.end(),
        [](const auto& column) { return column.second != SortDirection::Unsorted; });
    if (wasUnsorted) {
        unsortedOrder = before.order;
    }

    // Update the column sort order
    columnSortOrder.clear();
    if (direction != SortDirection::Unsorted) {
        columnSortOrder[columnID] = direction;
    }

    if (direction == SortDirection::Unsorted) {
        // Entries added since then go where new entries go
        arrangeReplaceList(ListOrder::arranged(unsortedOrder, before.order, newEntriesAtTop));
    }
    else {
        // Equal entries keep their order
        std::stable_sort(replaceListData.begin(), replaceListData.end(),
            [columnID, direction](const ReplaceItemData& a, const ReplaceItemData& b) -> bool
            {
                switch (columnID)
                {
                case ColumnID::FIND_COUNT:
                    return direction == SortDirection::Ascending ? a.findCount < b.findCount : a.findCount > b.findCount;
                case ColumnID::REPLACE_COUNT:
                    return direction == SortDirection::Ascending ? a.replaceCount < b.replaceCount : a.replaceCount > b.replaceCount;
                case ColumnID::FIND_TEXT:
                {
                    int cmp = lstrcmpiW(a.findText.c_str(), b.findText.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::REPLACE_TEXT:
                {
                    int cmp = lstrcmpiW(a.replaceText.c_str(), b.replaceText.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::COMMENTS:
                {
                    int cmp = lstrcmpiW(a.comments.c_str(), b.comments.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::LAST_MODIFIED:
                {
                    // YYYY-MM-DD HH:MM format sorts correctly lexicographically
                    int cmp = lstrcmpW(a.lastModified.c_str(), b.lastModified.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                default:
                    return false;
                }
            });
    }

    // Update the UI and restore the selection
    updateHeaderSortDirection();
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
    selectRows(selectedIDs);

    markActiveTabDirty();

    // Delegate undo/redo creation
    sortItemsInReplaceList(before, listSort());
}

std::vector<size_t> MultiReplace::getSelectedRows() {
    std::vector<size_t> selectedIDs;
    int index = -1; // Use int to properly handle -1 case
    while ((index = ListView_GetNextItem(_replaceListView, index, LVNI_SELECTED)) != -1) {
        if (index >= 0 && static_cast<size_t>(index) < replaceListData.size()) {
            selectedIDs.push_back(replaceListData[index].id);
        }
    }
    return selectedIDs;
}

// Ids of list entries: unique for the session, growing with every new entry, never 0
size_t MultiReplace::generateUniqueID() {
    static size_t currentID = 0;
    return ++currentID;
}

void MultiReplace::selectRows(const std::vector<size_t>& selectedIDs) {
    // Deselect all items
    ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

    // Reselect rows based on IDs
    for (size_t i = 0; i < replaceListData.size(); ++i) {
        if (std::find(selectedIDs.begin(), selectedIDs.end(), replaceListData[i].id) != selectedIDs.end()) {
            ListView_SetItemState(_replaceListView, i, LVIS_SELECTED, LVIS_SELECTED);
        }
    }
}

ReplaceItemData MultiReplace::buildItemDataFromDialogOptions() const {
    ReplaceItemData itemData;

    itemData.wholeWord = (IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED);
    itemData.matchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);
    itemData.formulaSupport = (IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED);
    itemData.extended = (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
    itemData.regex = (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED);

    return itemData;
}

ReplaceItemData MultiReplace::buildItemDataFromDialogFields() const {
    ReplaceItemData itemData = buildItemDataFromDialogOptions();

    itemData.findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
    itemData.replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);

    return itemData;
}

void MultiReplace::handleCopyToListButton() {
    ReplaceItemData itemData = buildItemDataFromDialogFields();

    insertReplaceListItem(itemData);

    // Add the entered text to the combo box history
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), itemData.findText);
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), itemData.replaceText);

    // Classic Mode: auto-expand so the user sees the insert took effect.
    // Library Mode: keep disabled state - list is visible (dimmed) anyway.
    if (!useListEnabled && !keepListVisible) {
        expandReplaceList();
    }
}

void MultiReplace::resetCountColumns() {
    // Reset the find and replace count columns in the list data
    for (auto& itemData : replaceListData) {
        itemData.findCount = -1;
        itemData.replaceCount = -1;
    }

    // Update the list view to immediately reflect the changes
    ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
}

void MultiReplace::updateCountColumns(const size_t itemIndex, const int findCount, int replaceCount)
{
    if (itemIndex >= replaceListData.size()) return;
    ReplaceItemData& itemData = replaceListData[itemIndex];

    if (findCount == -2) {
        itemData.findCount = -1;
    }
    else if (findCount != -1) {
        itemData.findCount = findCount;
    }

    if (replaceCount != -1) {
        itemData.replaceCount = replaceCount;
    }
}

void MultiReplace::refreshUIListView()
{
    ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
}

void MultiReplace::handleColumnVisibilityToggle(UINT menuId) {
    // Toggle the corresponding visibility flag. The change is persisted
    // via the active tab's state on the next save; no global INI write
    // is needed because these flags are per-tab now.
    switch (menuId) {
    case IDM_TOGGLE_FIND_COUNT:
        isFindCountVisible = !isFindCountVisible;
        break;
    case IDM_TOGGLE_REPLACE_COUNT:
        isReplaceCountVisible = !isReplaceCountVisible;
        break;
    case IDM_TOGGLE_COMMENTS:
        isCommentsColumnVisible = !isCommentsColumnVisible;
        break;
    case IDM_TOGGLE_TIMESTAMP:
        isTimestampColumnVisible = !isTimestampColumnVisible;
        break;
    case IDM_TOGGLE_DELETE:
        isDeleteButtonVisible = !isDeleteButtonVisible;
        break;
    default:
        return; // Unhandled menu ID
    }

    // Recreate the ListView columns to reflect the changes
    HWND listView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
    createListViewColumns();

    // Refresh the ListView (if necessary)
    InvalidateRect(listView, nullptr, TRUE);
}

ColumnID MultiReplace::getColumnIDFromIndex(int columnIndex) const {
    auto it = std::find_if(
        columnIndices.begin(),
        columnIndices.end(),
        [columnIndex](const auto& pair) { return pair.second == columnIndex; });

    return (it != columnIndices.end()) ? it->first : ColumnID::INVALID;
}

int MultiReplace::getColumnIndexFromID(ColumnID columnID) const {
    auto it = std::find_if(
        columnIndices.begin(),
        columnIndices.end(),
        [columnID](const auto& pair) { return pair.first == columnID; });

    return (it != columnIndices.end()) ? it->second : -1; // Return -1 if not found
}

void MultiReplace::updateHeaderSelection() {
    bool anySelected = false;
    allSelected = !replaceListData.empty();

    // Check if any or all items in the replaceListData vector are selected
    for (const auto& itemData : replaceListData) {
        if (itemData.isEnabled) {
            anySelected = true;
        }
        else {
            allSelected = false;
        }
    }

    // Initialize the LVCOLUMN structure
    LVCOLUMN lvc = {};
    lvc.mask = LVCF_TEXT;

    // Determine the symbol to show in the header
    if (allSelected) {
        lvc.pszText = const_cast<LPWSTR>(L"\u25A0"); // Ballot box with check
    }
    else if (anySelected) {
        lvc.pszText = const_cast<LPWSTR>(L"\u25A3"); // Black square containing small white square
    }
    else {
        lvc.pszText = const_cast<LPWSTR>(L"\u2610"); // Ballot box without check
    }

    // Update the Selection column header dynamically, if it's enabled
    if (columnIndices[ColumnID::SELECTION] != -1) {
        ListView_SetColumn(_replaceListView, columnIndices[ColumnID::SELECTION], &lvc);
    }

}

void MultiReplace::updateHeaderSortDirection() {
    const wchar_t* ascendingSymbol = L" ▲";
    const wchar_t* descendingSymbol = L" ▼";
    const wchar_t* lockedSymbol = L" 🔒"; // Lock symbol for locked columns

    // Iterate through all columns in columnIndices
    for (const auto& [columnID, columnIndex] : columnIndices) {
        // Skip columns that are not visible (columnIndex == -1)
        if (columnIndex == -1) {
            continue;
        }

        // Only update headers for sortable columns
        if (columnID != ColumnID::FIND_COUNT &&
            columnID != ColumnID::REPLACE_COUNT &&
            columnID != ColumnID::FIND_TEXT &&
            columnID != ColumnID::REPLACE_TEXT &&
            columnID != ColumnID::COMMENTS &&
            columnID != ColumnID::LAST_MODIFIED) {
            continue;
        }

        // Get the base header text
        std::wstring headerText;
        switch (columnID) {
        case ColumnID::FIND_COUNT:
            headerText = LM.get(L"header_find_count");
            break;
        case ColumnID::REPLACE_COUNT:
            headerText = LM.get(L"header_replace_count");
            break;
        case ColumnID::FIND_TEXT:
            headerText = LM.get(L"header_find");
            // Append lock symbol if the FIND_TEXT column is locked
            if (findColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::REPLACE_TEXT:
            headerText = LM.get(L"header_replace");
            // Append lock symbol if the REPLACE_TEXT column is locked
            if (replaceColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::COMMENTS:
            headerText = LM.get(L"header_comments");
            if (commentsColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::LAST_MODIFIED:
            headerText = LM.get(L"header_timestamp");
            break;
        default:
            continue; // Skip if it's not a sortable column
        }

        // Append sort symbol if the column is currently sorted
        auto sortIt = columnSortOrder.find(columnID);
        if (sortIt != columnSortOrder.end()) {
            SortDirection direction = sortIt->second;
            if (direction == SortDirection::Ascending) {
                headerText += ascendingSymbol;
            }
            else if (direction == SortDirection::Descending) {
                headerText += descendingSymbol;
            }
            // Do not append any symbol if direction is Unsorted
        }

        // Prepare the LVCOLUMN structure for updating the header
        LVCOLUMN lvc = {};
        lvc.mask = LVCF_TEXT;
        lvc.pszText = const_cast<LPWSTR>(headerText.c_str());

        // Update the column header using the correct index
        ListView_SetColumn(_replaceListView, columnIndex, &lvc);
    }
}

#pragma endregion

#pragma region ListView Dialog

void MultiReplace::showColumnVisibilityMenu(HWND hWnd, POINT pt) {
    // Figure out which header column was right-clicked so the menu
    // can offer a context-sensitive Lock/Unlock entry. _tagetedLockColumn
    // is stashed for the command handler to pick up.
    _tagetedLockColumn = ColumnID::INVALID;
    HWND hHeader = ListView_GetHeader(_replaceListView);
    if (hHeader) {
        HDHITTESTINFO hti = {};
        hti.pt = pt;
        ScreenToClient(hHeader, &hti.pt);
        const int itemIdx = static_cast<int>(SendMessage(hHeader, HDM_HITTEST, 0, (LPARAM)&hti));
        if (itemIdx >= 0) {
            _tagetedLockColumn = getColumnIDFromIndex(itemIdx);
        }
    }

    // Create a popup menu
    HMENU hMenu = CreatePopupMenu();

    // Add menu items with checkmarks based on current visibility
    AppendMenu(hMenu, MF_STRING | (isFindCountVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_FIND_COUNT, LM.getLPCW(L"header_find_count"));
    AppendMenu(hMenu, MF_STRING | (isReplaceCountVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_REPLACE_COUNT, LM.getLPCW(L"header_replace_count"));
    AppendMenu(hMenu, MF_STRING | (isCommentsColumnVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_COMMENTS, LM.getLPCW(L"header_comments"));
    AppendMenu(hMenu, MF_STRING | (isTimestampColumnVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_TIMESTAMP, LM.getLPCW(L"header_timestamp"));
    AppendMenu(hMenu, MF_STRING | (isDeleteButtonVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_DELETE, LM.getLPCW(L"header_delete_button"));
    AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);

    // Context-sensitive Lock entry. Only shown when the right-clicked
    // column is one of the three lockable dynamic columns (Find,
    // Replace, Comments). Label includes the column name, checkmark
    // reflects the lock state.
    bool isLockable = false;
    bool isLocked = false;
    std::wstring columnName;
    switch (_tagetedLockColumn) {
    case ColumnID::FIND_TEXT:
        isLockable = true;
        isLocked = findColumnLockedEnabled;
        columnName = LM.get(L"header_find");
        break;
    case ColumnID::REPLACE_TEXT:
        isLockable = true;
        isLocked = replaceColumnLockedEnabled;
        columnName = LM.get(L"header_replace");
        break;
    case ColumnID::COMMENTS:
        isLockable = true;
        isLocked = commentsColumnLockedEnabled;
        columnName = LM.get(L"header_comments");
        break;
    default:
        break;
    }
    if (isLockable) {
        const std::wstring label =
            LM.get(L"ctxmenu_lock_column_width", { columnName });
        AppendMenu(hMenu,
            MF_STRING | (isLocked ? MF_CHECKED : MF_UNCHECKED),
            IDM_TOGGLE_LOCK_COLUMN,
            label.c_str());
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
    }

    AppendMenu(hMenu, MF_STRING, IDM_RESET_COLUMN_ORDER, LM.getLPCW(L"ctxmenu_reset_column_order"));

    // Display the menu at the specified location
    TrackPopupMenu(hMenu, TPM_LEFTALIGN | TPM_TOPALIGN, pt.x, pt.y, 0, hWnd, NULL);

    // Destroy the menu after use
    DestroyMenu(hMenu);
}

void MultiReplace::showEngineSelectorMenu()
{
    HWND hMarker = GetDlgItem(_hSelf, IDC_FORMULA_SUPPORT_ENGINE);
    if (!hMarker) {
        return;
    }

    // Anchor the menu just below the marker so the popup feels attached
    // to the (L)/(E) widget, mirroring the behaviour of dropdown buttons.
    RECT rc{};
    GetWindowRect(hMarker, &rc);
    const POINT anchor = { rc.left, rc.bottom };

    // Determine which engine is active for the current tab so the
    // menu can show a radio bullet against it.
    MultiReplaceEngine::EngineType active = MultiReplaceEngine::EngineType::Lua;
    if (_activeTabIndex >= 0 &&
        _activeTabIndex < static_cast<int>(_tabs.size())) {
        active = _tabs[_activeTabIndex]->engine;
    }

    HMENU hMenu = CreatePopupMenu();
    if (!hMenu) {
        return;
    }

    // Two engines as radio-style entries. Engine names are proper
    // nouns - they live in language_mapping but never get translated.
    AppendMenuW(hMenu, MF_STRING, IDM_ENGINE_LUA,
        LM.getLPCW(L"engine_name_lua"));
    AppendMenuW(hMenu, MF_STRING, IDM_ENGINE_EXPRTK,
        LM.getLPCW(L"engine_name_exprtk"));

    // Bullet the currently active engine so the user sees the state
    // before clicking.
    CheckMenuRadioItem(hMenu, IDM_ENGINE_LUA, IDM_ENGINE_EXPRTK,
        (active == MultiReplaceEngine::EngineType::Lua)
        ? IDM_ENGINE_LUA : IDM_ENGINE_EXPRTK,
        MF_BYCOMMAND);

    TrackPopupMenu(hMenu,
        TPM_LEFTALIGN | TPM_TOPALIGN,
        anchor.x, anchor.y, 0, _hSelf, nullptr);

    DestroyMenu(hMenu);
}

// Drops the cached engine instance so getActiveEngine() rebuilds it.
void MultiReplace::applyEngineSelection(MultiReplaceEngine::EngineType type)
{
    if (_activeTabIndex < 0 ||
        _activeTabIndex >= static_cast<int>(_tabs.size())) {
        return;
    }

    auto& tab = *_tabs[_activeTabIndex];

    // Remember the user's preference globally. This update happens on
    // every deliberate click - including a re-click on the already-active
    // engine, which counts as a confirmation. Loading a list with a
    // different engine never reaches this path, so file imports never
    // change the user's preference.
    _defaultEngine = type;

    if (tab.engine == type) {
        return;  // No-op for the tab itself when the user re-selects the active engine.
    }

    tab.engine = type;
    // Drop the cached engine instance: getActiveEngine() will rebuild
    // it on next use with the new EngineType. Safe: while a formula waits
    // for the user the panel takes no input, so no engine runs during a click.
    tab.engineInstance.reset();

    // Mark the tab dirty so the change persists with the next save -
    // engine choice is part of TabState and rides along with the
    // existing INI persistence path.
    markActiveTabDirty();

    // Refresh the (L)/(E) marker to reflect the new engine.
    syncEngineSelectorLabel();
}

void MultiReplace::syncEngineSelectorLabel()
{
    HWND hMarker = GetDlgItem(_hSelf, IDC_FORMULA_SUPPORT_ENGINE);
    if (!hMarker) {
        return;
    }

    // Determine current engine from the active tab.
    MultiReplaceEngine::EngineType active = MultiReplaceEngine::EngineType::Lua;
    if (_activeTabIndex >= 0 &&
        _activeTabIndex < static_cast<int>(_tabs.size())) {
        active = _tabs[_activeTabIndex]->engine;
    }

    const wchar_t* labelText =
        (active == MultiReplaceEngine::EngineType::Lua) ? L"(L)" : L"(E)";
    SetWindowTextW(hMarker, labelText);

    // Refresh the tooltip text to reflect the active engine. The
    // tooltip body uses $REPLACE_STRING substitution to embed the
    // engine name without duplicating translation strings.
    if (_hEngineSelectorTooltip) {
        const std::wstring engineName = LM.get(
            (active == MultiReplaceEngine::EngineType::Lua)
            ? L"engine_name_lua" : L"engine_name_exprtk");
        const std::wstring tipText = LM.get(
            L"tooltip_engine_selector", { engineName });

        TOOLINFO ti = {};
        ti.cbSize = sizeof(ti);
        ti.hwnd = _hSelf;
        ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
        ti.uId = (UINT_PTR)hMarker;
        ti.lpszText = const_cast<LPWSTR>(tipText.c_str());
        SendMessage(_hEngineSelectorTooltip,
            TTM_UPDATETIPTEXT, 0, reinterpret_cast<LPARAM>(&ti));
    }

    // Force a synchronous repaint. Owner-drawn statics paint via the
    // parent's WM_DRAWITEM, and some Windows builds coalesce away
    // invalidations on the static itself when the bounding rect is
    // unchanged - the old text stays frozen although SetWindowTextW
    // already updated the string. Invalidate the marker area on the
    // PARENT (RDW_ALLCHILDREN) and flush synchronously (RDW_UPDATENOW).
    RECT rcMarker;
    GetWindowRect(hMarker, &rcMarker);
    MapWindowPoints(HWND_DESKTOP, _hSelf,
        reinterpret_cast<LPPOINT>(&rcMarker), 2);
    RedrawWindow(_hSelf, &rcMarker, nullptr,
        RDW_INVALIDATE | RDW_ERASE | RDW_UPDATENOW | RDW_ALLCHILDREN);
}

#pragma endregion

#pragma region UI Settings

void MultiReplace::onTooltipsToggled(bool enable)
{
    if (!instance) return;

    if (!enable)
    {
        destroyAllTooltipWindows();
        return;
    }

    rebuildAllTooltips();
}

void MultiReplace::destroyAllTooltipWindows()
{
    if (!_hSelf) return;

    // destroy known singletons
    if (_hHeaderTooltip) { DestroyWindow(_hHeaderTooltip);        _hHeaderTooltip = nullptr; }
    if (_hUseListButtonTooltip) { DestroyWindow(_hUseListButtonTooltip); _hUseListButtonTooltip = nullptr; }

    // The per-control tooltips themselves are destroyed by the
    // EnumThreadWindows pass below. Drop our tracked handles so we
    // never re-theme stale pointers in applyThemePalette.
    _ctrlTooltips.clear();
    _hEngineSelectorTooltip = nullptr;

    const DWORD tid = GetCurrentThreadId();
    EnumThreadWindows(tid,
        [](HWND hwnd, LPARAM lParam)->BOOL
        {
            auto pThis = reinterpret_cast<MultiReplace*>(lParam);
            if (!pThis || !pThis->_hSelf) return TRUE;

            wchar_t cls[64]{};
            GetClassNameW(hwnd, cls, 64);
            if (_wcsicmp(cls, TOOLTIPS_CLASS) != 0)
                return TRUE;

            // only tooltips owned by this panel (or its children)
            HWND hOwner = GetWindow(hwnd, GW_OWNER);
            if (hOwner != pThis->_hSelf && !IsChild(pThis->_hSelf, hOwner))
                return TRUE;

            // Keep the tab-bar tooltip: it shows file paths for named
            // tabs, which is informational (not explanatory) and so
            // must survive the tooltipsEnabled=false toggle - same
            // rationale as the "(?)" filter help tooltip below.
            if (hwnd == pThis->_hTabTooltip)
                return TRUE;

            // keep the "(?)" filter help tooltip if present among tools
            HWND hFilterHelp = GetDlgItem(pThis->_hSelf, IDC_FILTER_HELP);
            if (hFilterHelp) {
                TOOLINFO ti{}; ti.cbSize = sizeof(ti);
                for (int i = 0; SendMessage(hwnd, TTM_ENUMTOOLS, static_cast<WPARAM>(i), reinterpret_cast<LPARAM>(&ti)); ++i) {
                    if ((ti.uFlags & TTF_IDISHWND) && (HWND)ti.uId == hFilterHelp) {
                        return TRUE; // keep this tooltip window
                    }
                }
            }

            DestroyWindow(hwnd);
            return TRUE;
        },
        reinterpret_cast<LPARAM>(this));
}

void MultiReplace::rebuildAllTooltips()
{
    if (!_hSelf) return;

    // always remove leftovers first
    destroyAllTooltipWindows();

    if (!tooltipsEnabled)
        return;

    // Rebuild control tooltips from ctrlMap
    for (const auto& pair : ctrlMap)
    {
        const int ctrlId = pair.first;
        const auto& info = pair.second;
        if (!info.tooltipText || !info.tooltipText[0]) continue;

        HWND hCtrl = GetDlgItem(_hSelf, ctrlId);
        if (!hCtrl) continue;

        HWND hwndTooltip = CreateWindowEx(
            0,
            TOOLTIPS_CLASS,
            nullptr,
            WS_POPUP | TTS_ALWAYSTIP | TTS_BALLOON | TTS_NOPREFIX,
            CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
            _hSelf,
            nullptr,
            hInstance,
            nullptr
        );
        if (!hwndTooltip) continue;

        // Apply dark mode theme to tooltip
        if (NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle)) {
            SetWindowTheme(hwndTooltip, L"DarkMode_Explorer", nullptr);
        }

        DWORD maxWidth = (ctrlId == IDC_FILTER_HELP) ? 200 : 0;
        SendMessage(hwndTooltip, TTM_SETMAXTIPWIDTH, 0, maxWidth);

        TOOLINFO ti{};
        ti.cbSize = sizeof(TOOLINFO);
        ti.hwnd = _hSelf;
        ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
        ti.uId = (UINT_PTR)hCtrl;
        ti.lpszText = const_cast<LPWSTR>(info.tooltipText);

        SendMessage(hwndTooltip, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));
        SendMessage(hwndTooltip, TTM_ACTIVATE, TRUE, 0);

        // Track for theme refresh in applyThemePalette.
        _ctrlTooltips.push_back(hwndTooltip);

        // Stash the engine-selector tooltip so its text can be
        // refreshed by syncEngineSelectorLabel when the engine
        // changes (mirrors the path in createAndShowWindows).
        if (ctrlId == IDC_FORMULA_SUPPORT_ENGINE) {
            _hEngineSelectorTooltip = hwndTooltip;
        }
    }

    // Update special tooltips
    updateUseListState(false);
    updateListViewTooltips();
}

bool MultiReplace::isUseListEnabled() const {
    return useListEnabled;
}

bool MultiReplace::isTwoButtonsModeEnabled() const {
    // Check if window handle is valid
    if (!_hSelf || !::IsWindow(_hSelf)) return false;
    return (::IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED);
}

#pragma endregion

#pragma region Contextmenu List

void MultiReplace::toggleBooleanAt(int itemIndex, ColumnID columnID) {
    if (itemIndex < 0 || itemIndex >= static_cast<int>(replaceListData.size())) {
        return; // invalid row
    }

    ReplaceItemData originalData = replaceListData[itemIndex];
    ReplaceItemData newData = originalData;

    switch (columnID) {
    case ColumnID::SELECTION:
        newData.isEnabled = !newData.isEnabled;
        break;

    case ColumnID::WHOLE_WORD:
        // Ping-pong: if regex is on, turn it off, then toggle whole-word
        if (originalData.regex) {
            newData.regex = false;
        }
        newData.wholeWord = !originalData.wholeWord;
        break;

    case ColumnID::MATCH_CASE:
        newData.matchCase = !newData.matchCase;
        break;

    case ColumnID::FORMULA_SUPPORT:
        newData.formulaSupport = !newData.formulaSupport;
        break;

    case ColumnID::EXTENDED:
        newData.extended = !newData.extended;
        if (newData.extended) {
            // Extended and Regex are mutually exclusive
            newData.regex = false;
        }
        break;

    case ColumnID::REGEX:
        newData.regex = !newData.regex;
        if (newData.regex) {
            // Regex disables Whole Word and excludes Extended
            newData.wholeWord = false;
            newData.extended = false;
        }
        break;

    default:
        return;
    }

    // Apply change (keeps Undo/Redo behavior)
    modifyItemInReplaceList(static_cast<size_t>(itemIndex), newData);

    if (columnID == ColumnID::SELECTION)
        updateHeaderSelection();
}

void MultiReplace::editTextAt(int itemIndex, ColumnID columnID) {
    // Determine column index and validate
    int column = getColumnIndexFromID(columnID);
    if (column == -1)
        return;

    // Suppress hover text and disable tooltips
    isHoverTextSuppressed = true;
    DWORD extendedStyle = ListView_GetExtendedListViewStyle(_replaceListView);
    extendedStyle &= ~LVS_EX_INFOTIP;
    ListView_SetExtendedListViewStyle(_replaceListView, extendedStyle);

    // Subitem rect from ListView (scroll position handled automatically)
    // Note: ListView_GetSubItemRect works correctly for column >= 1
    // Editable columns (FIND_TEXT, REPLACE_TEXT, COMMENTS) are always at index >= 1
    RECT subItemRect;
    ListView_GetSubItemRect(_replaceListView, itemIndex, column, LVIR_BOUNDS, &subItemRect);

    int correctedX = subItemRect.left;
    int correctedY = subItemRect.top;
    int columnWidth = subItemRect.right - subItemRect.left;
    int editHeight = subItemRect.bottom - subItemRect.top;

    // Button dimensions
    const int EXPAND_BTN_WIDTH = 20;
    const int EXPAND_BTN_Y_OFFSET = -1;
    const int EXPAND_BTN_HEIGHT_EXTRA = 2;

    int buttonWidth = sx(EXPAND_BTN_WIDTH);
    int buttonHeight = editHeight + EXPAND_BTN_HEIGHT_EXTRA;

    // Adjust edit control width to reserve space for the button
    int editWidth = columnWidth - buttonWidth;

    // Create multi-line edit control with vertical scrollbar
    hwndEdit = CreateWindowEx(
        0,
        L"EDIT",
        L"",
        WS_CHILD | WS_VISIBLE | WS_BORDER | ES_MULTILINE | ES_AUTOVSCROLL | WS_VSCROLL | ES_AUTOHSCROLL | ES_WANTRETURN,
        correctedX,
        correctedY,
        editWidth,
        editHeight,
        _replaceListView,
        nullptr,
        (HINSTANCE)GetWindowLongPtr(_hSelf, GWLP_HINSTANCE),
        NULL
    );

    // Create an expand/collapse toggle button next to the edit control
    hwndExpandBtn = CreateWindowEx(
        0,
        L"BUTTON",
        L"↓", // Indicator for expand/collapse
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        correctedX + editWidth,
        correctedY + EXPAND_BTN_Y_OFFSET,
        buttonWidth,
        buttonHeight,
        _replaceListView,
        reinterpret_cast<HMENU>(ID_EDIT_EXPAND_BUTTON),
        (HINSTANCE)GetWindowLongPtr(_hSelf, GWLP_HINSTANCE),
        NULL
    );

    // Set the _hBoldFont2 to the expand/collapse button
    if (font(FontRole::Bold2)) {
        SendMessage(hwndExpandBtn, WM_SETFONT, reinterpret_cast<WPARAM>(font(FontRole::Bold2)), TRUE);
    }

    // Set the initial text of the edit control
    const std::wstring* src = nullptr;
    if (itemIndex >= 0 && itemIndex < static_cast<int>(replaceListData.size())) {
        switch (columnID) {
        case ColumnID::FIND_TEXT:    src = &replaceListData[itemIndex].findText;    break;
        case ColumnID::REPLACE_TEXT: src = &replaceListData[itemIndex].replaceText; break;
        case ColumnID::COMMENTS:     src = &replaceListData[itemIndex].comments;    break;
        default: break;
        }
    }
    SetWindowTextW(hwndEdit, (src ? src->c_str() : L""));

    // Get the ListView font and set it for the Edit control
    HFONT hListViewFont = reinterpret_cast<HFONT>(SendMessage(_replaceListView, WM_GETFONT, 0, 0));
    if (hListViewFont) {
        SendMessage(hwndEdit, WM_SETFONT, reinterpret_cast<WPARAM>(hListViewFont), TRUE);
    }

    // Focus the edit control and select all its text
    SetFocus(hwndEdit);
    SendMessage(hwndEdit, EM_SETSEL, 0, -1);

    // Subclass the edit control for custom keyboard handling
    SetWindowSubclass(hwndEdit, EditControlSubclassProc, 1, (DWORD_PTR)this);

    // Store the editing state
    _editingItemIndex = itemIndex;
    _editingColumnIndex = column;
    _editingColumnID = columnID;
    _editIsExpanded = false; // Initial state is collapsed
}

void MultiReplace::closeEditField(bool commitChanges)
{
    // Reentrancy guard: DestroyWindow(hwndEdit) can re-enter via WM_KILLFOCUS
    // before hwndEdit is cleared, so this check must precede the hwndEdit test.
    if (_isClosingEdit) return;

    if (!hwndEdit) return;

    // RAII: clear the guard on every exit path.
    struct ClosingGuard {
        bool& flag;
        explicit ClosingGuard(bool& f) : flag(f) { flag = true; }
        ~ClosingGuard() { flag = false; }
        ClosingGuard(const ClosingGuard&) = delete;
        ClosingGuard& operator=(const ClosingGuard&) = delete;
    } closingGuard(_isClosingEdit);

    if (commitChanges &&
        _editingColumnID != ColumnID::INVALID &&
        _editingItemIndex >= 0 &&
        _editingItemIndex < static_cast<int>(replaceListData.size()))
    {
        // Read edited text dynamically
        int len = GetWindowTextLengthW(hwndEdit);
        std::wstring newText;
        if (len > 0) {
            newText.resize(static_cast<size_t>(len) + 1, L'\0');
            int written = GetWindowTextW(hwndEdit, &newText[0], len + 1);
            if (written < 0) written = 0;
            if (!newText.empty() && newText.back() == L'\0') newText.pop_back();
            newText.resize(static_cast<size_t>(written));
        }
        else {
            newText.clear();
        }

        // Prepare old/new data
        ReplaceItemData originalData = replaceListData[_editingItemIndex];
        ReplaceItemData newData = originalData;
        bool hasChanged = false;

        switch (_editingColumnID) {
        case ColumnID::FIND_TEXT:
            if (originalData.findText != newText) {
                newData.findText = std::move(newText);
                hasChanged = true;
            }
            break;

        case ColumnID::REPLACE_TEXT:
            if (originalData.replaceText != newText) {
                newData.replaceText = std::move(newText);
                hasChanged = true;
            }
            break;

        case ColumnID::COMMENTS:
            if (originalData.comments != newText) {
                newData.comments = std::move(newText);
                hasChanged = true;
            }
            break;

        default:
            break;
        }

        if (hasChanged) {
            modifyItemInReplaceList(_editingItemIndex, newData);
        }
    }

    // Tear down edit controls
    DestroyWindow(hwndEdit);
    hwndEdit = nullptr;
    if (hwndExpandBtn && IsWindow(hwndExpandBtn)) {
        DestroyWindow(hwndExpandBtn);
        hwndExpandBtn = nullptr;
    }
    _editIsExpanded = false;
    _editingItemIndex = -1;
    _editingColumnIndex = -1;
    _editingColumnID = ColumnID::INVALID;

    if (isHoverTextSuppressed) {
        isHoverTextSuppressed = false;
        if (isHoverTextEnabled) {
            DWORD es = ListView_GetExtendedListViewStyle(_replaceListView);
            es |= LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(_replaceListView, es);
        }
    }
}

LRESULT CALLBACK MultiReplace::EditControlSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData) {
    // Access the instance of MultiReplace
    MultiReplace* pThis = reinterpret_cast<MultiReplace*>(dwRefData);

    switch (msg) {
    case WM_KEYDOWN:
        if (wParam == VK_ESCAPE || wParam == VK_TAB) {
            pThis->closeEditField(true);
            RemoveWindowSubclass(hwnd, EditControlSubclassProc, uIdSubclass);
            return 0;
        }
        break;

    case WM_KILLFOCUS:
    {
        HWND newFocus = GetFocus();
        if (newFocus == hwndExpandBtn) {
            return 0;
        }

        pThis->closeEditField(true);
        RemoveWindowSubclass(hwnd, EditControlSubclassProc, uIdSubclass);
        return 0;
    }

    }
    return DefSubclassProc(hwnd, msg, wParam, lParam);
}

LRESULT CALLBACK MultiReplace::ListViewSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    // Retrieve the 'this' pointer from the safe reference data, not from GWLP_USERDATA.
    MultiReplace* pThis = reinterpret_cast<MultiReplace*>(dwRefData);

    // Defensive: invalid pointer -> fall back to the default procedure.
    if (!pThis || !IsWindow(pThis->_hSelf)) {
        return DefSubclassProc(hwnd, msg, wParam, lParam);
    }

    // Handle WM_NCDESTROY to remove the subclass before the window is finally destroyed.
    if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(hwnd, &MultiReplace::ListViewSubclassProc, uIdSubclass);
        return DefSubclassProc(hwnd, msg, wParam, lParam);
    }
    switch (msg) {
    case WM_ENABLE:
        // Kept from comctl32: it gives a disabled list a light system background, which breaks
        // dark mode (N++ issue #13933). Input stays blocked; the custom draw dims the rows instead.
        InvalidateRect(hwnd, nullptr, TRUE);
        return 0;
    case WM_VSCROLL:
    case WM_MOUSEWHEEL:
    case WM_HSCROLL: {
        // The cell editor would stay behind while its row scrolls away: take over its input and close it
        if (pThis->hwndEdit) {
            pThis->closeEditField(true);
        }
        // Allow the default list view procedure to handle standard scrolling
        break;
    }
    case WM_KEYDOWN: {
        // Intercept Ctrl+Up/Down here to prevent the ListView from
        // moving the focus after we shift the row
        if (GetKeyState(VK_CONTROL) & 0x8000) {
            if (wParam == VK_UP) {
                pThis->shiftListItem(Direction::Up);
                return 0; // Consume - do not pass to ListView
            }
            if (wParam == VK_DOWN) {
                pThis->shiftListItem(Direction::Down);
                return 0; // Consume - do not pass to ListView
            }
        }
        break;
    }
    case WM_APP + 100: {
        // Deferred column order sync after header drag-and-drop
        std::vector<ColumnID> previousOrder = pThis->columnOrder;
        pThis->syncColumnOrderFromHeader();
        if (!pThis->validateColumnOrder(pThis->columnOrder)) {
            // Invalid order - revert and rebuild. Widths are stable
            // across column-order changes, so keep the stored values.
            pThis->columnOrder = previousOrder;
            pThis->createListViewColumns(WidthMode::UseStored);
            ListView_SetItemCountEx(pThis->_replaceListView,
                static_cast<int>(pThis->replaceListData.size()), LVSICF_NOINVALIDATEALL);
        }
        // Always force full redraw after column reorder
        InvalidateRect(pThis->_replaceListView, nullptr, TRUE);
        pThis->updateListViewTooltips();
        return 0;
    }
    case WM_NOTIFY: {
        NMHDR* pnmhdr = reinterpret_cast<NMHDR*>(lParam);
        // Check notifications from header
        if (pnmhdr->hwndFrom == ListView_GetHeader(hwnd)) {
            int code = static_cast<int>(static_cast<short>(pnmhdr->code));

            // The header takes no focus, so the cell editor stays open while a click sorts the rows or a drag
            // moves the columns: it is closed first, else its input would land in the row that moved under it
            if (pThis->hwndEdit && (code == HDN_ITEMCLICKW || code == HDN_ITEMCLICKA
                || code == HDN_BEGINTRACKW || code == HDN_BEGINTRACKA || code == HDN_BEGINDRAG
                || code == HDN_DIVIDERDBLCLICKW || code == HDN_DIVIDERDBLCLICKA || code == NM_RCLICK)) {
                pThis->closeEditField(true);
            }

            if (code == HDN_ITEMCHANGED) {
                pThis->updateListViewTooltips(); //Updating Positions of Column Tooltips
            }

            // Handle column drag-and-drop reorder
            if (code == HDN_ENDDRAG) {
                // Defer sync to after the header has finished updating
                PostMessage(hwnd, WM_APP + 100, 0, 0);
                // Return FALSE to allow the drag to complete
                return FALSE;
            }

            // Handle right-click (NM_RCLICK) on the header
            if (code == NM_RCLICK) {
                // Get the current cursor position
                POINT ptScreen;
                GetCursorPos(&ptScreen);

                // Show the column visibility menu at the cursor position
                pThis->showColumnVisibilityMenu(pThis->_hSelf, ptScreen);

                return TRUE; // Indicate that the message has been handled
            }

            // Block manual resize on fixed-width columns
            if (code == HDN_BEGINTRACKW || code == HDN_BEGINTRACKA) {
                NMHEADER* phdn = reinterpret_cast<NMHEADER*>(lParam);
                ColumnID id = pThis->getColumnIDFromIndex(phdn->iItem);
                switch (id) {
                case ColumnID::SELECTION:
                case ColumnID::WHOLE_WORD:
                case ColumnID::MATCH_CASE:
                case ColumnID::FORMULA_SUPPORT:
                case ColumnID::EXTENDED:
                case ColumnID::REGEX:
                case ColumnID::LAST_MODIFIED:
                case ColumnID::DELETE_BUTTON:
                    return TRUE; // Block resize
                default:
                    break;
                }
            }

            if (code == HDN_DIVIDERDBLCLICK) {
                NMHEADER* phdn = reinterpret_cast<NMHEADER*>(lParam);

                // Identify the clicked column based on phdn->iItem
                int clickedColumn = phdn->iItem;

                // Lock or unlock the column based on the clicked divider
                if (clickedColumn == pThis->columnIndices[ColumnID::FIND_TEXT]) {
                    pThis->findColumnLockedEnabled = !pThis->findColumnLockedEnabled;
                    pThis->updateHeaderSortDirection();
                }
                else if (clickedColumn == pThis->columnIndices[ColumnID::REPLACE_TEXT]) {
                    pThis->replaceColumnLockedEnabled = !pThis->replaceColumnLockedEnabled;
                    pThis->updateHeaderSortDirection();
                }
                else if (clickedColumn == pThis->columnIndices[ColumnID::COMMENTS]) {
                    pThis->commentsColumnLockedEnabled = !pThis->commentsColumnLockedEnabled;
                    pThis->updateHeaderSortDirection();
                }

                return TRUE; // Indicate that the message has been handled
            }

            // Derived from HDN_ITEMCHANGEDW/HDN_ITEMCHANGEDA:
            // HDN_ITEMCHANGEDW = 0U - 300U - 21 = -321
            // HDN_ITEMCHANGEDA = 0U - 300U - 1  = -301
            // Not used directly to avoid unsigned-overflow warnings.
            if (code == (int(0) - 300 - 21) || code == (int(0) - 300 - 1)) {
                // Close any active cell editor on header change, keeping its input
                if (pThis->hwndEdit) {
                    pThis->closeEditField(true);
                }

                // Defer the tooltip update until the column resize finishes
                SetTimer(hwnd, 1, 100, nullptr);  // Timer ID 1, 100ms delay

            }
        }
        break;
    }

    case WM_MOUSEMOVE: {

        if (!pThis->isHoverTextEnabled || pThis->isHoverTextSuppressed) {
            break;
        }

        POINT pt;
        GetCursorPos(&pt);
        ScreenToClient(hwnd, &pt);

        LVHITTESTINFO hitTestInfo = {};
        hitTestInfo.pt = pt;

        int hitResult = ListView_HitTest(hwnd, &hitTestInfo);
        if (hitResult != -1) {
            int currentRow = hitTestInfo.iItem;
            int currentSubItem = hitTestInfo.iSubItem;

            // Update only on significant row/subitem/mouse change
            if (currentRow != pThis->lastTooltipRow || currentSubItem != pThis->lastTooltipSubItem ||
                abs(pt.x - pThis->lastMouseX) > 5 || abs(pt.y - pThis->lastMouseY) > 5) {

                pThis->lastTooltipRow = currentRow;
                pThis->lastTooltipSubItem = currentSubItem;
                pThis->lastMouseX = pt.x;
                pThis->lastMouseY = pt.y;

                // Temporarily disable LVS_EX_INFOTIP to force tooltip update
                DWORD extendedStyle = ListView_GetExtendedListViewStyle(hwnd);
                ListView_SetExtendedListViewStyle(hwnd, extendedStyle & ~LVS_EX_INFOTIP);

                // Set a timer to re-enable LVS_EX_INFOTIP after 10ms
                SetTimer(hwnd, 1, 10, NULL);
            }
        }
        break;
    }

    case WM_SYSKEYDOWN:
    {
        // Alt+Up/Down handled globally by MsgFilterHookProc (focus-independent)
        // Alt+E / Alt+D only when ListView has focus
        if (GetKeyState(VK_MENU) & 0x8000) {
            if (wParam == 'E') { pThis->setSelections(true, ListView_GetSelectedCount(hwnd) > 0);  return 0; }
            if (wParam == 'D') { pThis->setSelections(false, ListView_GetSelectedCount(hwnd) > 0);  return 0; }
        }
        break;
    }

    case WM_TIMER: {
        if (wParam == 1) { // Tooltip re-enable timer
            KillTimer(hwnd, 1); // Kill the timer first to prevent it from firing again
            if (!pThis->isHoverTextEnabled || pThis->isHoverTextSuppressed) {
                return 0;
            }
            // Re-enable LVS_EX_INFOTIP
            DWORD extendedStyle = ListView_GetExtendedListViewStyle(hwnd);
            ListView_SetExtendedListViewStyle(hwnd, extendedStyle | LVS_EX_INFOTIP);
        }
        break;
    }

    case WM_COMMAND: {
        // Check if the source is our expand button
        WORD wId = LOWORD(wParam);
        WORD wEvent = HIWORD(wParam);

        if (wId == ID_EDIT_EXPAND_BUTTON && wEvent == BN_CLICKED) {
            // user clicked the expand button
            pThis->toggleEditExpand();
            return 0;
        }
        break;
    }

    default:
        break;
    }

    // For all unhandled messages, call the default subclass procedure.
    return DefSubclassProc(hwnd, msg, wParam, lParam);
}

void MultiReplace::toggleEditExpand()
{
    if (!hwndEdit || !hwndExpandBtn)
        return;

    // Button dimensions (must match editTextAt)
    const int EXPAND_BTN_WIDTH = 20;
    const int EXPAND_BTN_Y_OFFSET = -1;
    const int EXPAND_BTN_HEIGHT_EXTRA = 2;

    // Get current position and size of the edit control in ListView coordinates
    RECT rc;
    GetWindowRect(hwndEdit, &rc);
    POINT ptLT = { rc.left, rc.top };
    POINT ptRB = { rc.right, rc.bottom };
    MapWindowPoints(nullptr, _replaceListView, &ptLT, 1);
    MapWindowPoints(nullptr, _replaceListView, &ptRB, 1);

    int curWidth = ptRB.x - ptLT.x;
    int curHeight = ptRB.y - ptLT.y;

    // Calculate new height (expand or collapse)
    int newHeight;
    if (_editIsExpanded) {
        newHeight = curHeight / editFieldSize; // Collapse
        SetWindowText(hwndExpandBtn, L"↓");
    }
    else {
        newHeight = curHeight * editFieldSize; // Expand
        SetWindowText(hwndExpandBtn, L"↑");
    }
    _editIsExpanded = !_editIsExpanded;

    // Set the _hBoldFont2 to the expand/collapse button
    SendMessage(hwndExpandBtn, WM_SETFONT, reinterpret_cast<WPARAM>(font(FontRole::Bold2)), TRUE);

    // Update position and size of edit control and button
    MoveWindow(hwndEdit, ptLT.x, ptLT.y, curWidth, newHeight, TRUE);
    MoveWindow(hwndExpandBtn, ptLT.x + curWidth, ptLT.y + EXPAND_BTN_Y_OFFSET, sx(EXPAND_BTN_WIDTH), newHeight + EXPAND_BTN_HEIGHT_EXTRA, TRUE);

    // Bring controls to the top and ensure edit has focus
    SetWindowPos(hwndEdit, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
    SetWindowPos(hwndExpandBtn, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
    SetFocus(hwndEdit);
}

void MultiReplace::createContextMenu(HWND hwnd, POINT ptScreen, MenuState state) {
    HMENU hMenu = CreatePopupMenu();
    if (hMenu) {
        AppendMenu(hMenu, MF_STRING | (state.canUndo ? MF_ENABLED : MF_GRAYED), IDM_UNDO, LM.get(L"ctxmenu_undo").c_str());
        AppendMenu(hMenu, MF_STRING | (state.canRedo ? MF_ENABLED : MF_GRAYED), IDM_REDO, LM.get(L"ctxmenu_redo").c_str());
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
        AppendMenu(hMenu, MF_STRING | (state.hasSelection ? MF_ENABLED : MF_GRAYED), IDM_CUT_ROWS_TO_CLIPBOARD, LM.get(L"ctxmenu_cut").c_str());
        AppendMenu(hMenu, MF_STRING | (state.hasSelection ? MF_ENABLED : MF_GRAYED), IDM_COPY_ROWS_TO_CLIPBOARD, LM.get(L"ctxmenu_copy").c_str());
        AppendMenu(hMenu, MF_STRING | (state.canPaste ? MF_ENABLED : MF_GRAYED), IDM_PASTE_ROWS_FROM_CLIPBOARD, LM.get(L"ctxmenu_paste").c_str());
        AppendMenu(hMenu, MF_STRING, IDM_SELECT_ALL, LM.get(L"ctxmenu_select_all").c_str());
        AppendMenu(hMenu, MF_STRING | (state.listNotEmpty ? MF_ENABLED : MF_GRAYED), IDM_COPY_REPORT, LM.get(L"ctxmenu_copy_report").c_str());
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
        AppendMenu(hMenu, MF_STRING | (state.canEdit ? MF_ENABLED : MF_GRAYED), IDM_EDIT_VALUE, LM.get(L"ctxmenu_edit").c_str());
        AppendMenu(hMenu, MF_STRING | (state.hasSelection ? MF_ENABLED : MF_GRAYED), IDM_DELETE_ROWS, LM.get(L"ctxmenu_delete").c_str());
        AppendMenu(hMenu, MF_STRING, IDM_ADD_NEW_ROW, LM.get(L"ctxmenu_add_new_row").c_str());
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
        AppendMenu(hMenu, MF_STRING | (state.clickedOnItem ? MF_ENABLED : MF_GRAYED), IDM_COPY_DATA_TO_FIELDS, LM.get(L"ctxmenu_transfer_to_input_fields").c_str());
        AppendMenu(hMenu, MF_STRING | (state.clickedOnItem ? MF_ENABLED : MF_GRAYED), IDM_UPDATE_FROM_FIELDS, LM.get(L"ctxmenu_update_from_input_fields").c_str());
        AppendMenu(hMenu, MF_STRING | (state.listNotEmpty ? MF_ENABLED : MF_GRAYED), IDM_SEARCH_IN_LIST, LM.get(L"ctxmenu_search_in_list").c_str());
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
        AppendMenu(hMenu, MF_STRING | (state.hasSelection && !state.allEnabled ? MF_ENABLED : MF_GRAYED), IDM_ENABLE_ROWS, LM.get(L"ctxmenu_enable").c_str());
        AppendMenu(hMenu, MF_STRING | (state.hasSelection && !state.allDisabled ? MF_ENABLED : MF_GRAYED), IDM_DISABLE_ROWS, LM.get(L"ctxmenu_disable").c_str());

        // Set Options Submenu
        HMENU hSetMenu = CreatePopupMenu();
        if (hSetMenu) {
            AppendMenu(hSetMenu, MF_STRING, IDM_SET_WHOLEWORD, LM.get(L"ctxmenu_opt_wholeword").c_str());
            AppendMenu(hSetMenu, MF_STRING, IDM_SET_MATCHCASE, LM.get(L"ctxmenu_opt_matchcase").c_str());
            AppendMenu(hSetMenu, MF_STRING, IDM_SET_FORMULA_SUPPORT, LM.get(L"ctxmenu_opt_formula_support").c_str());
            AppendMenu(hSetMenu, MF_STRING, IDM_SET_EXTENDED, LM.get(L"ctxmenu_opt_extended").c_str());
            AppendMenu(hSetMenu, MF_STRING, IDM_SET_REGEX, LM.get(L"ctxmenu_opt_regex").c_str());
            AppendMenu(hMenu, MF_POPUP | (state.hasSelection ? MF_ENABLED : MF_GRAYED),
                reinterpret_cast<UINT_PTR>(hSetMenu), LM.get(L"ctxmenu_set_options").c_str());
        }

        // Clear Options Submenu
        HMENU hClearMenu = CreatePopupMenu();
        if (hClearMenu) {
            AppendMenu(hClearMenu, MF_STRING, IDM_CLEAR_WHOLEWORD, LM.get(L"ctxmenu_opt_wholeword").c_str());
            AppendMenu(hClearMenu, MF_STRING, IDM_CLEAR_MATCHCASE, LM.get(L"ctxmenu_opt_matchcase").c_str());
            AppendMenu(hClearMenu, MF_STRING, IDM_CLEAR_FORMULA_SUPPORT, LM.get(L"ctxmenu_opt_formula_support").c_str());
            AppendMenu(hClearMenu, MF_STRING, IDM_CLEAR_EXTENDED, LM.get(L"ctxmenu_opt_extended").c_str());
            AppendMenu(hClearMenu, MF_STRING, IDM_CLEAR_REGEX, LM.get(L"ctxmenu_opt_regex").c_str());
            AppendMenu(hMenu, MF_POPUP | (state.hasSelection ? MF_ENABLED : MF_GRAYED),
                reinterpret_cast<UINT_PTR>(hClearMenu), LM.get(L"ctxmenu_clear_options").c_str());
        }

        // Clear List last: the ultimate destructive list-wide action,
        // isolated by its own separator from the "Clear Options >"
        // submenu above.
        AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
        AppendMenu(hMenu, MF_STRING | (state.listNotEmpty ? MF_ENABLED : MF_GRAYED), IDM_CLEAR_LIST, LM.get(L"ctxmenu_clear_list").c_str());

        TrackPopupMenu(hMenu, TPM_RIGHTBUTTON, ptScreen.x, ptScreen.y, 0, hwnd, NULL);
        DestroyMenu(hMenu); // Cleans up submenus too
    }
}

MenuState MultiReplace::checkMenuConditions(POINT ptScreen) {
    MenuState state;

    // Convert screen coordinates to client coordinates
    POINT ptClient = ptScreen;
    ScreenToClient(_replaceListView, &ptClient);

    // Hit-test the click location within the ListView
    LVHITTESTINFO hitInfo = {};
    hitInfo.pt = ptClient;
    int hitTestResult = ListView_HitTest(_replaceListView, &hitInfo);
    state.clickedOnItem = (hitTestResult != -1);

    // Determine the clicked column
    int clickedColumn = -1;
    int totalWidth = 0;
    HWND header = ListView_GetHeader(_replaceListView);
    int columnCount = Header_GetItemCount(header);

    // Iterate through the columns and calculate the total width
    for (int i = 0; i < columnCount; ++i) {
        totalWidth += ListView_GetColumnWidth(_replaceListView, i);
        if (ptClient.x < totalWidth) {
            clickedColumn = i;
            break;
        }
    }

    // Map the clicked column to ColumnID, using a direct lookup in columnIndices
    int columnID = getColumnIDFromIndex(clickedColumn);

    // Enable editing if the clicked column is editable and currently visible
    state.canEdit = state.clickedOnItem && (
        columnID == ColumnID::SELECTION ||
        columnID == ColumnID::WHOLE_WORD ||
        columnID == ColumnID::MATCH_CASE ||
        columnID == ColumnID::FORMULA_SUPPORT ||
        columnID == ColumnID::EXTENDED ||
        columnID == ColumnID::REGEX ||
        columnID == ColumnID::FIND_TEXT ||
        columnID == ColumnID::REPLACE_TEXT ||
        columnID == ColumnID::COMMENTS
        );

    // Rest of the checks remain the same
    state.listNotEmpty = (ListView_GetItemCount(_replaceListView) > 0);
    state.canPaste = canPasteFromClipboard();
    state.hasSelection = (ListView_GetSelectedCount(_replaceListView) > 0);

    unsigned int enabledCount = 0, disabledCount = 0;

    int itemIndex = -1;
    while ((itemIndex = ListView_GetNextItem(_replaceListView, itemIndex, LVNI_SELECTED)) != -1) {
        auto& itemData = replaceListData[itemIndex];
        if (itemData.isEnabled) {
            ++enabledCount;
        }
        else {
            ++disabledCount;
        }
    }

    state.allEnabled = (enabledCount == ListView_GetSelectedCount(_replaceListView));
    state.allDisabled = (disabledCount == ListView_GetSelectedCount(_replaceListView));

    state.canUndo = URM.canUndo();
    state.canRedo = URM.canRedo();

    return state;
}

void MultiReplace::performItemAction(POINT pt, ItemAction action) {
    // Get the horizontal scroll offset
    SCROLLINFO si = {};
    si.cbSize = sizeof(si);
    si.fMask = SIF_POS;
    GetScrollInfo(_replaceListView, SB_HORZ, &si);
    int scrollX = si.nPos;

    // Adjust point based on horizontal scroll
    POINT ptAdjusted = pt;
    ptAdjusted.x += scrollX;

    LVHITTESTINFO hitInfo = {};
    hitInfo.pt = ptAdjusted; // Use adjusted coordinates
    int hitTestResult = ListView_HitTest(_replaceListView, &hitInfo);

    // Calculate the clicked column based on the adjusted X coordinate
    int clickedColumn = -1;
    int totalWidth = 0;
    HWND header = ListView_GetHeader(_replaceListView);
    int columnCount = Header_GetItemCount(header);

    for (int i = 0; i < columnCount; ++i) {
        totalWidth += ListView_GetColumnWidth(_replaceListView, i);
        if (ptAdjusted.x < totalWidth) {
            clickedColumn = i;
            break; // Column found
        }
    }

    // Correct mapping from clickedColumn to ColumnID
    ColumnID columnID = getColumnIDFromIndex(clickedColumn);

    switch (action) {
    case ItemAction::Undo:
        URM.undo();
        break;
    case ItemAction::Redo:
        URM.redo();
        break;
    case ItemAction::Search:
        toggleListSearchBar();
        break;
    case ItemAction::Cut:
        copySelectedItemsToClipboard();
        deleteSelectedRows();
        break;
    case ItemAction::Copy:
        copySelectedItemsToClipboard();
        break;
    case ItemAction::Paste:
        pasteItemsIntoList();
        break;
    case ItemAction::Edit:
        if (columnID == ColumnID::FIND_TEXT ||
            columnID == ColumnID::REPLACE_TEXT ||
            columnID == ColumnID::COMMENTS) {
            editTextAt(hitTestResult, columnID);
        }
        else if (columnID == ColumnID::SELECTION ||
            columnID == ColumnID::WHOLE_WORD ||
            columnID == ColumnID::MATCH_CASE ||
            columnID == ColumnID::FORMULA_SUPPORT ||
            columnID == ColumnID::EXTENDED ||
            columnID == ColumnID::REGEX) {
            toggleBooleanAt(hitTestResult, columnID);
        }
        break;
    case ItemAction::Delete: {
        int selectedCount = ListView_GetSelectedCount(_replaceListView);
        if (selectedCount == 0) {
            showStatusMessage(LM.get(L"status_no_rows_selected_to_delete"), MessageStatus::Error);
            break;
        }
        std::wstring confirmationMessage;

        if (selectedCount == 1) {
            confirmationMessage = LM.get(L"msgbox_confirm_delete_single");
        }
        else if (selectedCount > 1) {
            confirmationMessage = LM.get(L"msgbox_confirm_delete_multiple", { std::to_wstring(selectedCount) });
        }

        int msgBoxID = MessageBox(nppData._nppHandle, confirmationMessage.c_str(), LM.get(L"msgbox_title_confirm").c_str(), MB_ICONWARNING | MB_YESNO);
        if (msgBoxID == IDYES) {
            deleteSelectedRows();
        }
        break;
    }
    case ItemAction::Add: {
        int insertPosition = ListView_GetNextItem(_replaceListView, -1, LVNI_FOCUSED);
        if (insertPosition != -1) {
            ++insertPosition;
        }
        else {
            insertPosition = ListView_GetItemCount(_replaceListView);
        }
        // Empty row, but with the search options currently active in the dialog:
        // a row without a mode would silently search in a different one.
        ReplaceItemData newItem = buildItemDataFromDialogOptions();
        newItem.isDirty = true;
        newItem.lastModified = getCurrentTimestamp();
        std::vector<ReplaceItemData> itemsToAdd = { newItem };
        addItemsToReplaceList(itemsToAdd, static_cast<size_t>(insertPosition));

        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);
        ListView_SetItemState(_replaceListView, insertPosition, LVIS_SELECTED, LVIS_SELECTED);
        ListView_EnsureVisible(_replaceListView, insertPosition, FALSE);
        break;
    }
    }
}

void MultiReplace::copySelectedItemsToClipboard() {
    const int itemCount = ListView_GetItemCount(_replaceListView);
    const int columnCount = Header_GetItemCount(ListView_GetHeader(_replaceListView));
    std::wstring csvData;
    csvData.reserve(itemCount * columnCount * 16);

    for (int i = 0; i < itemCount; ++i) {
        if (ListView_GetItemState(_replaceListView, i, LVIS_SELECTED) & LVIS_SELECTED) {
            const ReplaceItemData& item = replaceListData[i];
            csvData += ListCodec::itemToRow(item, false);
            csvData += L'\n';
        }
    }

    if (csvData.empty()) return;

    if (OpenClipboard(nullptr)) {
        EmptyClipboard();
        const SIZE_T size = (csvData.size() + 1) * sizeof(wchar_t);
        HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, size);
        if (hMem) {
            if (void* p = GlobalLock(hMem)) {
                memcpy(p, csvData.c_str(), size);
                GlobalUnlock(hMem);
                if (!SetClipboardData(CF_UNICODETEXT, hMem)) {
                    GlobalFree(hMem);
                }
            }
            else {
                GlobalFree(hMem);
            }
        }
        CloseClipboard();
    }
}

std::wstring MultiReplace::clipboardText() {
    if (!IsClipboardFormatAvailable(CF_UNICODETEXT) || !OpenClipboard(nullptr)) {
        return {};
    }
    struct ClipboardGuard { ~ClipboardGuard() { CloseClipboard(); } } guard;

    const HANDLE hData = GetClipboardData(CF_UNICODETEXT);
    const wchar_t* raw = hData ? static_cast<const wchar_t*>(GlobalLock(hData)) : nullptr;
    if (!raw) {
        return {};
    }
    // Bounded by the block: another program may leave out the terminating zero
    const std::wstring text(raw, wcsnlen(raw, GlobalSize(hData) / sizeof(wchar_t)));
    GlobalUnlock(hData);
    return text;
}

bool MultiReplace::canPasteFromClipboard() {
    // Read like the paste itself, so the menu offers exactly what Ctrl+V inserts
    return !ListCodec::clipboardItems(clipboardText(), 1).empty();
}

void MultiReplace::pasteItemsIntoList() {
    std::vector<ReplaceItemData> itemsToInsert = ListCodec::clipboardItems(clipboardText());
    if (itemsToInsert.empty()) return;

    int insertPosition = ListView_GetNextItem(_replaceListView, -1, LVNI_FOCUSED);
    if (insertPosition != -1) ++insertPosition;
    else insertPosition = ListView_GetItemCount(_replaceListView);

    // Mark all pasted items as dirty
    std::wstring now = getCurrentTimestamp();
    for (auto& item : itemsToInsert) {
        item.isDirty = true;
        item.lastModified = now;
    }

    // Use addItemsToReplaceList to insert items at the specified position
    addItemsToReplaceList(itemsToInsert, static_cast<size_t>(insertPosition));

    autoShowCommentsColumn();

    // Deselect all items first
    ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

    // Select newly inserted items in the list view
    for (size_t i = 0; i < itemsToInsert.size(); ++i) {
        size_t idx = static_cast<size_t>(insertPosition) + i;
        ListView_SetItemState(_replaceListView, static_cast<int>(idx), LVIS_SELECTED, LVIS_SELECTED);
    }

    // Ensure the first inserted item is visible
    ListView_EnsureVisible(_replaceListView, insertPosition, FALSE);

    // Refresh the header checkbox to match the pasted Selected state.
    updateHeaderSelection();
}

void MultiReplace::toggleListSearchBar() {
    if (!useListEnabled && !keepListVisible) {
        return;
    }

    if (_listSearchBarVisible) {
        hideListSearchBar();
    }
    else {
        showListSearchBar();
    }
}

void MultiReplace::showListSearchBar() {
    if (_listSearchBarVisible) {
        SetFocus(GetDlgItem(_hSelf, IDC_LIST_SEARCH_COMBO));
        return;
    }

    _listSearchBarVisible = true;

    // Recalculate layout
    RECT rc;
    GetClientRect(_hSelf, &rc);
    positionAndResizeControls(rc.right, rc.bottom);

    // Explicitly shrink ListView
    const ControlInfo& listInfo = ctrlMap[IDC_REPLACE_LIST];
    SetWindowPos(_replaceListView, nullptr,
        listInfo.x, listInfo.y, listInfo.cx, listInfo.cy,
        SWP_NOZORDER | SWP_NOACTIVATE);

    // Adjust other controls
    moveAndResizeControls(false);

    // Show search bar controls
    HWND hCombo = GetDlgItem(_hSelf, IDC_LIST_SEARCH_COMBO);
    HWND hButton = GetDlgItem(_hSelf, IDC_LIST_SEARCH_BUTTON);
    HWND hClose = GetDlgItem(_hSelf, IDC_LIST_SEARCH_CLOSE);

    ShowWindow(hCombo, SW_SHOW);
    ShowWindow(hButton, SW_SHOW);
    ShowWindow(hClose, SW_SHOW);

    // Focus the combo
    SetFocus(hCombo);

    InvalidateRect(_hSelf, NULL, TRUE);
}

void MultiReplace::hideListSearchBar() {
    if (!_listSearchBarVisible) return;

    _listSearchBarVisible = false;

    // Hide search bar controls
    ShowWindow(GetDlgItem(_hSelf, IDC_LIST_SEARCH_COMBO), SW_HIDE);
    ShowWindow(GetDlgItem(_hSelf, IDC_LIST_SEARCH_BUTTON), SW_HIDE);
    ShowWindow(GetDlgItem(_hSelf, IDC_LIST_SEARCH_CLOSE), SW_HIDE);

    // Recalculate layout
    RECT rc;
    GetClientRect(_hSelf, &rc);
    positionAndResizeControls(rc.right, rc.bottom);

    // Explicitly enlarge ListView
    const ControlInfo& listInfo = ctrlMap[IDC_REPLACE_LIST];
    SetWindowPos(_replaceListView, nullptr,
        listInfo.x, listInfo.y, listInfo.cx, listInfo.cy,
        SWP_NOZORDER | SWP_NOACTIVATE);

    // Adjust other controls
    moveAndResizeControls(false);

    SetFocus(_replaceListView);
    InvalidateRect(_hSelf, NULL, TRUE);
}

void MultiReplace::findInList(bool forward) {
    HWND hCombo = GetDlgItem(_hSelf, IDC_LIST_SEARCH_COMBO);
    if (!hCombo) return;

    int len = GetWindowTextLength(hCombo);
    if (len == 0) return;

    std::wstring searchText(len + 1, L'\0');
    GetWindowText(hCombo, &searchText[0], len + 1);
    searchText.resize(len);

    // Add to history (avoid duplicates)
    int existingIndex = static_cast<int>(SendMessage(hCombo, CB_FINDSTRINGEXACT, static_cast<WPARAM>(-1), reinterpret_cast<LPARAM>(searchText.c_str())));
    if (existingIndex != CB_ERR) {
        SendMessage(hCombo, CB_DELETESTRING, existingIndex, 0);
    }
    SendMessage(hCombo, CB_INSERTSTRING, 0, reinterpret_cast<LPARAM>(searchText.c_str()));
    SetWindowText(hCombo, searchText.c_str());

    // Entries whose Find, Replace or Comments text contains the search text, case ignored in every script
    const std::wstring needle = ListSearch::fold(searchText);
    auto matches = [this, &needle](int i) {
        const ReplaceItemData& item = replaceListData[static_cast<size_t>(i)];
        return ListSearch::fold(item.findText).find(needle) != std::wstring::npos
            || ListSearch::fold(item.replaceText).find(needle) != std::wstring::npos
            || ListSearch::fold(item.comments).find(needle) != std::wstring::npos;
    };

    // From the selected entry on
    const int startIdx = ListView_GetNextItem(_replaceListView, -1, LVNI_SELECTED);
    const ListSearch::Found hit = ListSearch::find(static_cast<int>(replaceListData.size()), startIdx, forward, matches);

    if (hit.found()) {
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_SetItemState(_replaceListView, hit.index, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(_replaceListView, hit.index, FALSE);
        const std::vector<std::wstring> place = { std::to_wstring(hit.position), std::to_wstring(hit.total) };
        if (hit.wrapped) {
            showStatusMessage(LM.get(forward ? L"status_wrapped_to_first_of" : L"status_wrapped_to_last_of", place), MessageStatus::Info);
        }
        else {
            showStatusMessage(LM.get(L"status_match_position", place), MessageStatus::Success);
        }
    }
    else {
        showStatusMessage(LM.get(L"status_not_found_in_list"), MessageStatus::Error);
    }
}

// Enter searches the list from its search bar and Esc closes the bar; F3 runs Find Next from anywhere in the
// panel, in the search bar it searches the list. False leaves the key to the dialog, so does an open combo list
bool MultiReplace::handlePanelSearchKey(WPARAM key, bool shift)
{
    HWND hFocus = GetFocus();
    if (!hFocus || (hFocus != _hSelf && !IsChild(_hSelf, hFocus)))
        return false;

    // The combo the focus is in: the combo itself or its edit field
    COMBOBOXINFO cbi = { sizeof(COMBOBOXINFO) };
    HWND hCombo = GetComboBoxInfo(hFocus, &cbi) ? hFocus : nullptr;
    if (!hCombo) {
        cbi = { sizeof(COMBOBOXINFO) };
        HWND hParent = GetParent(hFocus);
        if (hParent && GetComboBoxInfo(hParent, &cbi) && cbi.hwndItem == hFocus)
            hCombo = hParent;
    }
    if (hCombo && SendMessage(hCombo, CB_GETDROPPEDSTATE, 0, 0))
        return false;

    const bool inSearchField = hCombo && hCombo == GetDlgItem(_hSelf, IDC_LIST_SEARCH_COMBO);
    if (inSearchField || hFocus == GetDlgItem(_hSelf, IDC_LIST_SEARCH_BUTTON) || hFocus == GetDlgItem(_hSelf, IDC_LIST_SEARCH_CLOSE)) {
        if (key == VK_ESCAPE) {
            hideListSearchBar();
            return true;
        }
        if (key == VK_F3 || (key == VK_RETURN && inSearchField)) {
            findInList(!shift);
            return true;
        }
        return false;
    }

    if (key != VK_F3)
        return false;
    const int button = shift ? IDC_FIND_PREV_BUTTON : IDC_FIND_NEXT_BUTTON;
    if (!IsWindowEnabled(GetDlgItem(_hSelf, button)))   // frozen while a run is going
        return false;
    SendMessage(_hSelf, WM_COMMAND, MAKEWPARAM(button, BN_CLICKED), 0);
    return true;
}

void MultiReplace::jumpToNextMatchInEditor(size_t listIndex) {
    // 1. Basic validation; an init entry (empty Find) never has hits
    if (listIndex >= replaceListData.size() || replaceListData[listIndex].findText.empty()) return;

    // Ensure we read cursor position from the correct editor view
    pointerToScintilla();

    const auto& item = replaceListData[listIndex];

    // 2. Collect matching hits from ALL files within the active search block.
    //    Filtered on findText + searchFlags to show only hits for THIS list entry.
    struct MatchRange {
        Sci_Position start; Sci_Position length; int docLine; int flags;
        size_t hitIdx; std::string filePathUtf8; bool isCurrentDoc;
    };
    std::vector<MatchRange> ranges;

    ResultDock& dock = ResultDock::instance();
    const auto& allHits = dock.hits();

    // Current document path (for same-file vs cross-file distinction)
    wchar_t curPath[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(curPath));
    std::string curPathUtf8 = Encoding::wstringToUtf8(curPath);

    // Expected item-identity flags for this list entry. We only compare the
    // user-facing option bits (wholeWord, matchCase, regex). The execution
    // flags Notepad++ adds (POSIX, EMPTYMATCH_*, SKIPCRLFASONE) depend on
    // the operation type (Find All vs Replace All) and are not part of the
    // hit's identity, so we mask them out for the comparison.
    constexpr int identityMask = SCFIND_WHOLEWORD | SCFIND_MATCHCASE | SCFIND_REGEXP;
    const int itemFlags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex,
        /*dotMatchesNL=*/false, /*isReplaceAll=*/false)
        & identityMask;

    // Determine block scope from dock cursor (independent of which file it points to)
    size_t blockFirst = 0;
    size_t blockLast = allHits.size();

    auto cursorInfo = dock.getCurrentCursorHitInfo();
    if (cursorInfo.valid && cursorInfo.hitIndex < allHits.size()) {
        auto br = dock.getBlockRangeForHit(cursorInfo.hitIndex);
        if (br.valid) {
            blockFirst = br.first;
            blockLast = br.last + 1;
        }
    }

    // Collect matching hits across all files within the block
    for (size_t i = blockFirst; i < blockLast && i < allHits.size(); ++i)
    {
        const auto& hit = allHits[i];
        const bool isCurDoc = pathsEqualUtf8(hit.fullPathUtf8, curPathUtf8);

        for (const ResultDock::RowMatch& m : hit.matches)
        {
            if (!m.findTextW || *m.findTextW != item.findText)
                continue;
            if ((m.searchFlags & identityMask) != itemFlags)
                continue;
            int line = (hit.docLine >= 0) ? hit.docLine
                : (isCurDoc ? static_cast<int>(send(SCI_LINEFROMPOSITION, m.pos, 0)) : -1);
            ranges.push_back({ m.pos, m.length, line, m.searchFlags, i, hit.fullPathUtf8, isCurDoc });
        }
    }

    // Sort by hit index (preserves cross-file order from ResultDock block)
    std::sort(ranges.begin(), ranges.end(),
        [](const MatchRange& a, const MatchRange& b) { return a.hitIdx < b.hitIdx; });

    if (ranges.empty()) {
        showStatusMessage(LM.get(L"status_no_results_linked"), MessageStatus::Error);
        return;
    }

    // 3. Determine anchor and find next hit
    //    When the dock cursor is on a hit: use hitIdx as primary anchor, and the
    //    editor cursor position to distinguish sub-matches within the same dock line.
    //    When no dock cursor: use editor cursor position only.
    size_t foundIdx = SIZE_MAX;
    bool wrapped = false;
    Sci_Position editorPos = static_cast<Sci_Position>(send(SCI_GETCURRENTPOS, 0, 0));

    if (cursorInfo.valid && cursorInfo.hitIndex < allHits.size()) {
        // Dock-anchored: start from the dock cursor position in block order.
        const size_t anchorHitIdx = cursorInfo.hitIndex;

        for (size_t i = 0; i < ranges.size(); ++i) {
            if (ranges[i].hitIdx > anchorHitIdx) {
                // Past the dock line - next hit in block order (any file)
                foundIdx = i;
                break;
            }
            if (ranges[i].hitIdx == anchorHitIdx
                && ranges[i].isCurrentDoc && ranges[i].start >= editorPos) {
                // Same dock line, same file - advance by position within sub-matches
                foundIdx = i;
                break;
            }
        }
    }
    else {
        // No dock cursor - use editor position as anchor
        for (size_t i = 0; i < ranges.size(); ++i) {
            if (ranges[i].isCurrentDoc && ranges[i].start >= editorPos) {
                foundIdx = i;
                break;
            }
        }
        // Current doc exhausted - find next hit in block order (cross-file)
        if (foundIdx == SIZE_MAX) {
            size_t maxCurDocHitIdx = 0;
            for (const auto& r : ranges) {
                if (r.isCurrentDoc && r.hitIdx > maxCurDocHitIdx)
                    maxCurDocHitIdx = r.hitIdx;
            }
            for (size_t i = 0; i < ranges.size(); ++i) {
                if (ranges[i].hitIdx > maxCurDocHitIdx) {
                    foundIdx = i;
                    break;
                }
            }
        }
    }

    // 4. Wrap-around
    if (foundIdx == SIZE_MAX) {
        foundIdx = 0;
        wrapped = true;
    }

    // 5. Jump to the found range
    size_t hitIdx = ranges[foundIdx].hitIdx;
    bool crossFile = !ranges[foundIdx].isCurrentDoc;

    if (crossFile) {
        // Cross-file: open/switch to the target file and select this entry's match there
        if (hitIdx < allHits.size()) {
            const MatchRange& r = ranges[foundIdx];
            ResultDock::Hit target = allHits[hitIdx];
            target.pos = r.start;
            target.length = r.length;
            target.docLine = r.docLine;
            target.searchFlags = r.flags;
            target.findTextW = item.findText;
            if (!ResultDock::SwitchAndJump(std::move(target))) {
                showStatusMessage(LM.get(L"status_unable_to_open_file", { Encoding::utf8ToWString(r.filePathUtf8) }), MessageStatus::Error);
                return;
            }
        }
    }
    else {
        // Same file: jump directly in the editor
        displayResultCentered(ranges[foundIdx].start, ranges[foundIdx].start + ranges[foundIdx].length, true);
    }

    // 6. Sync ResultDock to the matching hit
    if (hitIdx < allHits.size() && allHits[hitIdx].displayLineStart >= 0) {
        dock.showMatch(hitIdx, ranges[foundIdx].start);
    }
    else if (!allHits.empty()) {
        // Fallback: find hit by line
        int jumpLine = ranges[foundIdx].docLine;
        for (size_t i = 0; i < allHits.size(); ++i) {
            const auto& hit = allHits[i];
            if (hit.docLine == jumpLine && hit.displayLineStart >= 0) {
                bool textMatch = (hit.findTextW == item.findText);
                if (!textMatch) {
                    for (const ResultDock::RowMatch& m : hit.matches) {
                        if (m.findTextW && *m.findTextW == item.findText) { textMatch = true; break; }
                    }
                }
                if (textMatch) {
                    dock.showMatch(i, ranges[foundIdx].start);
                    break;
                }
            }
        }
    }

    // 7. Status message
    size_t total = ranges.size();
    size_t current = foundIdx + 1;

    if (wrapped) {
        showStatusMessage(LM.get(L"status_wrapped_to_first_of",
            { std::to_wstring(current), std::to_wstring(total) }),
            MessageStatus::Info);
    }
    else {
        showStatusMessage(LM.get(L"status_match_position",
            { std::to_wstring(current), std::to_wstring(total) }),
            MessageStatus::Success);
    }
}

void MultiReplace::handleEditOnDoubleClick(int itemIndex, ColumnID columnID) {
    if (columnID == ColumnID::FIND_TEXT || columnID == ColumnID::REPLACE_TEXT || columnID == ColumnID::COMMENTS) {
        editTextAt(itemIndex, columnID);
    }
    else if (columnID == ColumnID::FIND_COUNT) {
        jumpToNextMatchInEditor(static_cast<size_t>(itemIndex));
    }
    else if (columnID == ColumnID::SELECTION ||
        columnID == ColumnID::WHOLE_WORD ||
        columnID == ColumnID::MATCH_CASE ||
        columnID == ColumnID::FORMULA_SUPPORT ||
        columnID == ColumnID::EXTENDED ||
        columnID == ColumnID::REGEX) {
        toggleBooleanAt(itemIndex, columnID);
    }
}

#pragma endregion

#pragma region Dialog

INT_PTR CALLBACK MultiReplace::run_dlgProc(UINT message, WPARAM wParam, LPARAM lParam)
{
    switch (message)
    {
    case WM_INITDIALOG:
    {
        ResultDock::setStatusCallback([this](const std::wstring& msg, bool isError) {
            showStatusMessage(msg, isError ? MessageStatus::Error : MessageStatus::Info);
            });

        dpiMgr = new DPIManager(_hSelf);
        initializeWindowSize();

        pointerToScintilla();
        if (_hScintilla) {
            g_prevBufId = static_cast<BufferId>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
        }

        initFlowTabsProgress();
        createFonts();
        initializeCtrlMap();
        applyFonts();
        applyThemePalette();
        loadSettings();
        updateTwoButtonsVisibility();
        initializeListView();
        initializeDragAndDrop();
        adjustWindowSize();
        rebuildTabControl();

        // Activate Dark Mode
        applyNppDarkModeTheme(NppDarkMode::dmfInit);

        // Post-init tasks, deferred until after the dialog is shown
        PostMessage(_hSelf, WM_POST_INIT, 0, 0);

        // Install thread-local message filter hook so Alt+Up/Down reach the
        // plugin even when IsDialogMessage would normally consume them.
        if (!_hMsgFilterHook) {
            _hMsgFilterHook = SetWindowsHookEx(WH_MSGFILTER, MsgFilterHookProc, nullptr, GetCurrentThreadId());
        }

        // Install thread-local WH_GETMESSAGE hook to serialize FlowTab undo:
        // it flushes a pending toggle before a rapid second Ctrl+Z/Y reaches
        // Scintilla. Enable SC_MOD_CONTAINER so our undo markers notify back.
        if (!_hGetMsgHook) {
            _hGetMsgHook = SetWindowsHookEx(WH_GETMESSAGE, GetMsgHookProc, nullptr, GetCurrentThreadId());
        }

        // Flow Tabs: text copied or cut from an aligned document and saved copies leave without the padding
        ::AddClipboardFormatListener(_hSelf);
        ::SetWindowSubclass(nppData._nppHandle, nppSubclassProc, NPP_SUBCLASS_ID, 0);

        ensureModEventMask();

        return TRUE;
    }

    case WM_POST_INIT:
    {
        checkForFileChangesAtStartup();

        // The panel has its final bounds now
        ensureTabVisible(_activeTabIndex);

        // Auto-restore tandem mode from INI. Deferred to WM_POST_INIT
        // so the panel has its final bounds by the time the solver
        // runs. Only sync the menu checkmark when state actually changed.
        if (tandemRestoreFromIniIfEnabled()) {
            syncTandemMenuCheckmark();
        }
        return TRUE;
    }

    case WM_TAB_RENAME_COMMIT:
    {
        commitInlineTabRename();
        return TRUE;
    }

    case WM_TAB_RENAME_CANCEL:
    {
        cancelInlineTabRename();
        return TRUE;
    }

    case WM_FLOWTAB_UNDO:
    {
        // The hook may have replayed already before a further Ctrl+Z/Y; then nothing is pending
        flushFlowTabsReplays();
        return TRUE;
    }

    case WM_REPLACE_MARKS_STROKE:
        applyReplaceMarksStroke();
        return TRUE;

    case WM_CLIPBOARDUPDATE:
    {
        onClipboardUpdate();
        return TRUE;
    }

    case WM_TIMER:
    {
        // Tandem-mode ticker. Skip while MR is being dragged so
        // WM_MOVING can run unopposed.
        if (_tandemEnabled && !_tandemUserDragging
            && wParam == _tandemTimerId) {
            if (_tandemDocked) {
                onTandemTick();       // docked: follow N++
            }
            else {
                onTandemFreeTick();   // free: re-engage when N++ approaches
            }
            return TRUE;
        }
        return FALSE;
    }

    case WM_SYSCOMMAND:
    {
        // Tandem: maximize/minimize shortcuts address the pair, not the
        // panel. Replay the exact stimulus on the host.
        if (_tandemEnabled && _tandemDocked) {
            const WPARAM sc = wParam & 0xFFF0;
            if (sc == SC_MAXIMIZE || sc == SC_MINIMIZE) {
                PostMessage(nppData._nppHandle, WM_SYSCOMMAND, wParam, lParam);
                return TRUE;
            }
        }
        return FALSE;
    }

    case WM_TANDEM_SNAP:
    {
        // Snap the pair to the requested work-area half of the host's
        // monitor; the layout call glues MR back under the host.
        if (_tandemEnabled && _tandemDocked) {
            HMONITOR mon = MonitorFromWindow(nppData._nppHandle, MONITOR_DEFAULTTONEAREST);
            MONITORINFO mi{ sizeof(MONITORINFO) };
            if (GetMonitorInfo(mon, &mi)) {
                const RECT& wa = mi.rcWork;
                const int halfW = (wa.right - wa.left) / 2;
                RECT snap = wa;
                if (wParam == 0) snap.right = wa.left + halfW;
                else             snap.left = wa.right - halfW;
                SetWindowPos(nppData._nppHandle, nullptr,
                    snap.left, snap.top,
                    snap.right - snap.left, snap.bottom - snap.top,
                    SWP_NOZORDER | SWP_NOACTIVATE);
                applyTandemLayout(snap);
            }
        }
        return TRUE;
    }

    case WM_ENTERSIZEMOVE:
    {
        // Capture the drag context: start rect (axis lock, seam math)
        // plus the cursor-to-rect offset so tandemHandleMoving can
        // reconstruct the free rect while the magnet is engaged.
        if (_tandemEnabled) {
            _tandemUserDragging = true;
            _tandemMagnetEngaged = _tandemDocked;
            _tandemDragStartEdge = _tandemDockEdge;
            _tandemHasMovingRect = false;
            GetWindowRect(_hSelf, &_tandemDragStartMrRect);
            if (_tandemMagnetEngaged) {
                POINT cursor{};
                GetCursorPos(&cursor);
                _tandemMagnetOriginalCursorOffset.x = cursor.x - _tandemDragStartMrRect.left;
                _tandemMagnetOriginalCursorOffset.y = cursor.y - _tandemDragStartMrRect.top;
            }
        }
        return 0;
    }

    case WM_SIZING:
    {
        // Tandem: the secondary axis is slaved to the host. Pin it so
        // the border cannot be dragged at all (also covers keyboard
        // sizing, which bypasses WM_NCHITTEST). Then let the host
        // follow the seam live.
        if (_tandemEnabled && _tandemDocked && _tandemUserDragging) {
            RECT* r = reinterpret_cast<RECT*>(lParam);
            if (_tandemDockEdge == TandemDockEdge::Bottom) {
                r->left = _tandemDragStartMrRect.left;
                r->right = _tandemDragStartMrRect.right;
            }
            else {
                r->top = _tandemDragStartMrRect.top;
                r->bottom = _tandemDragStartMrRect.bottom;
            }
            tandemLiveSeamFollow(r);
            return TRUE;
        }
        return FALSE;
    }

    case WM_MOVING:
    {
        // Pull MR magnetically toward the nearest host edge while
        // the user drags. Returning TRUE applies our rect edits.
        if (_tandemEnabled) {
            tandemHandleMoving(reinterpret_cast<RECT*>(lParam));
            return TRUE;
        }
        return 0;
    }

    case WM_EXITSIZEMOVE:
    {
        // Finalize dock state on mouse release.
        if (_tandemEnabled) {
            tandemHandleExitSizeMove();
        }
        return 0;
    }

    case WM_GETMINMAXINFO:
    {
        MINMAXINFO* pMMI = reinterpret_cast<MINMAXINFO*>(lParam);
        RECT adjustedSize = calculateMinWindowFrame(_hSelf);

        // Set minimum window width
        pMMI->ptMinTrackSize.x = adjustedSize.right;
        // Allow horizontal resizing up to a maximum value
        pMMI->ptMaxTrackSize.x = MAXLONG;

        if (useListEnabled || keepListVisible) {
            // Set minimum window height
            pMMI->ptMinTrackSize.y = adjustedSize.bottom;
            // Allow vertical resizing up to a maximum value
            pMMI->ptMaxTrackSize.y = MAXLONG;
        }
        else {
            // Set fixed window height when list is collapsed
            pMMI->ptMinTrackSize.y = adjustedSize.bottom;
            pMMI->ptMaxTrackSize.y = adjustedSize.bottom;
        }

        return 0;
    }

    case WM_ACTIVATE:
    {
        // The LL snap hook is system-wide; keep it alive only while
        // the panel is foreground so MR never adds latency (or risks
        // the OS timeout-unhook) while busy in the background.
        if (LOWORD(wParam) != WA_INACTIVE) {
            if (_tandemEnabled && !_hTandemSnapKeyHook) {
                _hTandemSnapKeyHook = SetWindowsHookEx(WH_KEYBOARD_LL, TandemSnapKeyHookProc, GetModuleHandle(nullptr), 0);
            }
        }
        else if (_hTandemSnapKeyHook) {
            UnhookWindowsHookEx(_hTandemSnapKeyHook);
            _hTandemSnapKeyHook = nullptr;
        }

        if (_keepOnTopDuringBatch) {
            // Force foreground alpha during batch
            SetWindowTransparency(_hSelf, foregroundTransparency);
            return 0;
        }

        if (LOWORD(wParam) == WA_INACTIVE) {
            // The window loses focus
            SetWindowTransparency(_hSelf, backgroundTransparency); // Use the loaded value
        }
        else {
            // The window gains focus
            SetWindowTransparency(_hSelf, foregroundTransparency); // Use the loaded value
        }
        return 0;
    }

    case WM_CTLCOLORSTATIC:
    {
        HDC hdcStatic = reinterpret_cast<HDC>(wParam);
        HWND hwndStatic = reinterpret_cast<HWND>(lParam);

        if (hwndStatic == GetDlgItem(_hSelf, IDC_STATUS_MESSAGE)) {
            SetTextColor(hdcStatic, _statusMessageColor);
            SetBkMode(hdcStatic, TRANSPARENT);
            return reinterpret_cast<LRESULT>(GetStockObject(NULL_BRUSH)); // Return a brush handle
        }

        return FALSE;
    }

    case WM_DESTROY:
    {
        // Remove Alt+Up/Down message filter hook
        if (_hMsgFilterHook) {
            UnhookWindowsHookEx(_hMsgFilterHook);
            if (_hTandemSnapKeyHook) { UnhookWindowsHookEx(_hTandemSnapKeyHook); _hTandemSnapKeyHook = nullptr; }
            _hMsgFilterHook = nullptr;
        }

        // Remove FlowTab undo serialization hook
        if (_hGetMsgHook) {
            UnhookWindowsHookEx(_hGetMsgHook);
            _hGetMsgHook = nullptr;
        }
        ::RemoveClipboardFormatListener(_hSelf);
        ::RemoveWindowSubclass(nppData._nppHandle, nppSubclassProc, NPP_SUBCLASS_ID);

        // Shut down the tandem ticker. INI flags decide auto-restore
        // on the next panel open; we only clear runtime state here.
        if (_tandemTimerId) {
            KillTimer(_hSelf, _tandemTimerId);
            _tandemTimerId = 0;
        }
        _tandemEnabled = false;
        _tandemDocked = false;
        _tandemSuspendedByHide = false;
        _tandemMagnetEngaged = false;

        // Commit any pending edits so the user's last change is not
        // lost when the panel closes. Tab rename edit first (so it
        // cannot outlive the panel), then the list cell edit (so the
        // current value lands in the active tab's data before save).
        if (_hTabRenameEdit) {
            commitInlineTabRename();
        }
        if (_hTabRenameMouseHook) {
            UnhookWindowsHookEx(_hTabRenameMouseHook);
            _hTabRenameMouseHook = nullptr;
            _tabRenameHookOwner = nullptr;
        }
        if (hwndEdit) {
            closeEditField(true);
        }

        saveSettings(); // Save any settings before destroying

        // Unregister Drag-and-Drop (COM-correct cleanup)
        if (dropTarget) {
            RevokeDragDrop(_replaceListView);  // Calls Release(): refCount 2->1
            dropTarget->Release();              // Calls Release(): refCount 1->0, deletes itself
            dropTarget = nullptr;
        }
        if (tabBarDropTarget) {
            HWND hTab = GetDlgItem(_hSelf, IDC_LIST_TABS);
            if (hTab) RevokeDragDrop(hTab);
            tabBarDropTarget->Release();
            tabBarDropTarget = nullptr;
        }

        if (_hTabTooltip) {
            DestroyWindow(_hTabTooltip);
            _hTabTooltip = nullptr;
        }

        if (hwndEdit) {
            DestroyWindow(hwndEdit);
        }

        cleanupFonts();

        // Close the debug window if open
        if (hDebugWnd != nullptr) {
            RECT rect;
            if (GetWindowRect(hDebugWnd, &rect)) {
                debugWindowPosition.x = rect.left;
                debugWindowPosition.y = rect.top;
                debugWindowPositionSet = true;
                debugWindowSize.cx = rect.right - rect.left;
                debugWindowSize.cy = rect.bottom - rect.top;
                debugWindowSizeSet = true;
            }
            PostMessage(hDebugWnd, WM_CLOSE, 0, 0);
            hDebugWnd = nullptr; // Reset the handle after closing
        }

        // Clean up DPIManager
        if (dpiMgr) {
            delete dpiMgr;
            dpiMgr = nullptr;
        }

        DestroyWindow(_hSelf); // Destroy the main window

        // Post a quit message to ensure the application terminates cleanly
        PostQuitMessage(0);

        return 0;
    }

    case WM_DPICHANGED:
    {
        if (dpiMgr) {
            dpiMgr->updateDPI(_hSelf);
        }
        return 0;
    }

    case WM_SIZE:
    {
        if (isWindowOpen) {
            // Commit any inline tab rename before the tab control
            // geometry changes -- otherwise the edit keeps its old
            // absolute position over stale tab coordinates.
            if (_hTabRenameEdit) {
                commitInlineTabRename();
            }

            // Drop focus from the right-clicked edit control back to the main window
            if (isWindowOpen && hwndEdit && GetFocus() == hwndEdit) {
                HWND hwndListView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
                SetFocus(hwndListView);
            }

            int newWidth = LOWORD(lParam);
            int newHeight = HIWORD(lParam);

            // Skip column work on height-only resizes so manual column
            // widths survive Library Mode / Use-List / sidebar toggles.
            const bool widthChanged = (_lastSizedWidth != -1)
                && (newWidth != _lastSizedWidth);
            _lastSizedWidth = newWidth;

            // Calculate Position for all Elements
            positionAndResizeControls(newWidth, newHeight);

            if ((useListEnabled || keepListVisible) && widthChanged) {
                updateListViewAndColumns();
            }

            if (widthChanged) {
                markAllTabsNeedRelayout();
            }

            // Move all Elements (also lays out the tab row via
            // layoutTabStrip at the end of the move pass).
            moveAndResizeControls(false);

            // Targeted refresh: invalidate without erase for controls,
            // but erase the gripper corner to prevent artifacts
            InvalidateRect(_hSelf, nullptr, FALSE);
            {
                RECT rc;
                GetClientRect(_hSelf, &rc);
                int gripperSize = sx(11) + sx(4); // gripper + margin
                RECT gripperRect = { rc.right - gripperSize, rc.bottom - gripperSize, rc.right, rc.bottom };
                InvalidateRect(_hSelf, &gripperRect, TRUE);
            }

            if (useListEnabled || keepListVisible) {
                // Update useListOnHeight with the new height
                RECT currentRect;
                GetWindowRect(_hSelf, &currentRect);
                int currentHeight = currentRect.bottom - currentRect.top;

                // Get the minimum allowed window height
                RECT minSize = calculateMinWindowFrame(_hSelf);
                int minHeight = minSize.bottom;

                // Ensure useListOnHeight is at least the minimum height
                useListOnHeight = std::max(currentHeight, minHeight);
            }
        }
        return 0;
    }

    case WM_NOTIFY:
    {
        NMHDR* pnmh = reinterpret_cast<NMHDR*>(lParam);

        // Provide tooltip text on demand for the tab bar. Tools are
        // registered per tab, so idFrom is the tab index.
        if (pnmh->code == TTN_GETDISPINFOW && pnmh->hwndFrom == _hTabTooltip) {
            NMTTDISPINFOW* ttd = reinterpret_cast<NMTTDISPINFOW*>(lParam);
            size_t idx = static_cast<size_t>(pnmh->idFrom);
            if (idx < _tabs.size()) {
                const TabState& t = *_tabs[idx];
                _tabTooltipText = t.filePath.empty() ? t.name : t.filePath;
            }
            else {
                _tabTooltipText.clear();
            }
            ttd->lpszText = const_cast<LPWSTR>(_tabTooltipText.c_str());
            return TRUE;
        }

        // Tab switching.
        if (pnmh->hwndFrom == GetDlgItem(_hSelf, IDC_LIST_TABS)) {
            if (pnmh->code == TCN_SELCHANGE) {
                int newIndex = TabCtrl_GetCurSel(pnmh->hwndFrom);
                switchToTab(newIndex);
                return TRUE;
            }
            if (pnmh->code == NM_RCLICK) {
                HWND hTab = pnmh->hwndFrom;
                POINT pt;
                GetCursorPos(&pt);

                // Translate screen coords into tab client area to find
                // which tab (if any) is under the cursor.
                POINT client = pt;
                ScreenToClient(hTab, &client);

                TCHITTESTINFO hti = {};
                hti.pt = client;
                int idx = TabCtrl_HitTest(hTab, &hti);
                if (idx < 0) return TRUE;  // click on empty area

                showTabContextMenu(idx, pt.x, pt.y);
                return TRUE;
            }
        }

        // --- List rows: selection band, dimmed list, disabled entries, stripe at the left edge of modified rows ---
        if (pnmh->hwndFrom == _replaceListView && pnmh->code == NM_CUSTOMDRAW) {
            LPNMLVCUSTOMDRAW lvcd = reinterpret_cast<LPNMLVCUSTOMDRAW>(lParam);
            switch (lvcd->nmcd.dwDrawStage) {
            case CDDS_PREPAINT:
                SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NOTIFYITEMDRAW);
                return TRUE;
            case CDDS_ITEMPREPAINT:
            {
                int idx = static_cast<int>(lvcd->nmcd.dwItemSpec);
                const bool validIdx = idx >= 0 && idx < static_cast<int>(replaceListData.size());
                const COLORREF listText = ListView_GetTextColor(_replaceListView);
                COLORREF rowBack = ListView_GetBkColor(_replaceListView);
                LRESULT result = CDRF_DODEFAULT;

                // Without the focus, Notepad++'s dark mode fills selected rows nearly in the list's color: lay a band over it
                if (validIdx && GetFocus() != _replaceListView
                    && ListView_GetItemState(_replaceListView, idx, LVIS_SELECTED) == LVIS_SELECTED
                    && NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle)) {
                    rowBack = EditorPalette::band(rowBack, listText);
                    HBRUSH hBand = CreateSolidBrush(rowBack);
                    FillRect(lvcd->nmcd.hdc, &lvcd->nmcd.rc, hBand);
                    DeleteObject(hBand);
                    DrawFocusRect(lvcd->nmcd.hdc, &lvcd->nmcd.rc);
                    lvcd->clrText = listText;
                    lvcd->clrTextBk = rowBack;
                    result = CDRF_NEWFONT;
                }

                // Visual dimming: Library Mode inactive permanently dims;
                // Ctrl+Shift bypass flips the dim state (active list dims,
                // inactive list un-dims). A disabled list always dims.
                bool dimList = !useListEnabled && keepListVisible;
                if (_altBypassActive && (useListEnabled || keepListVisible)) {
                    dimList = !dimList;
                }
                if (!IsWindowEnabled(_replaceListView)) {
                    dimList = true;
                }
                if (dimList) {
                    lvcd->clrText = dimmedListTextColor(listDimIntensity);
                    lvcd->clrTextBk = rowBack;
                    SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NEWFONT | CDRF_NOTIFYPOSTPAINT);
                    return TRUE;
                }

                if (validIdx && replaceListData[idx].isDirty) {
                    result |= CDRF_NOTIFYPOSTPAINT;
                }
                // Disabled entries are dimmed cell by cell, selected or not; the delete button keeps the row's color
                if (validIdx && !replaceListData[idx].isEnabled) {
                    _disabledRow = { lvcd->clrText, lvcd->clrTextBk, EditorPalette::dimmed(listText, rowBack) };
                    result |= CDRF_NOTIFYSUBITEMDRAW;
                }
                SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, result);
                return TRUE;
            }
            case CDDS_ITEMPREPAINT | CDDS_SUBITEM:
            {
                const bool deleteButton = lvcd->iSubItem == columnIndices[ColumnID::DELETE_BUTTON];
                lvcd->clrText = deleteButton ? _disabledRow.text : _disabledRow.dimmed;
                lvcd->clrTextBk = _disabledRow.back;
                SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NEWFONT);
                return TRUE;
            }
            case CDDS_ITEMPOSTPAINT:
            {
                int idx = static_cast<int>(lvcd->nmcd.dwItemSpec);
                if (idx >= 0 && idx < static_cast<int>(replaceListData.size()) && replaceListData[idx].isDirty) {
                    RECT rcItem;
                    ListView_GetItemRect(_replaceListView, idx, &rcItem, LVIR_BOUNDS);
                    RECT rcStripe = { rcItem.left, rcItem.top, rcItem.left + sx(2), rcItem.bottom };
                    HBRUSH hBrush = CreateSolidBrush(dimmedListTextColor(60));
                    FillRect(lvcd->nmcd.hdc, &rcStripe, hBrush);
                    DeleteObject(hBrush);
                }
                SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_DODEFAULT);
                return TRUE;
            }
            }
        }

        if (pnmh->code == BCN_DROPDOWN && pnmh->hwndFrom == GetDlgItem(_hSelf, IDC_REPLACE_ALL_BUTTON))
        {
            // split-button menu for Replace All
            RECT rc; ::GetWindowRect(pnmh->hwndFrom, &rc);
            HMENU hMenu = CreatePopupMenu();
            AppendMenu(hMenu, MF_STRING, ID_REPLACE_ALL_OPTION, LM.getW(L"split_menu_replace_all"));
            AppendMenu(hMenu, MF_STRING, ID_REPLACE_IN_DOCS_OPTION, LM.getW(L"split_menu_replace_in_docs"));
            AppendMenu(hMenu, MF_STRING, ID_REPLACE_IN_FILES_OPTION, LM.getW(L"split_menu_replace_all_in_files"));
            AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);
            AppendMenu(hMenu, MF_STRING | (_debugModeEnabled ? MF_CHECKED : MF_UNCHECKED), ID_DEBUG_MODE_OPTION, LM.getW(L"split_menu_debug_mode"));
            TrackPopupMenu(hMenu, TPM_RIGHTBUTTON, rc.left, rc.bottom, 0, _hSelf, NULL);
            DestroyMenu(hMenu);
            return TRUE;
        }

        if (pnmh->code == BCN_DROPDOWN && pnmh->hwndFrom == GetDlgItem(_hSelf, IDC_FIND_ALL_BUTTON))
        {
            // split-button menu for Find All
            RECT rc; ::GetWindowRect(pnmh->hwndFrom, &rc);
            HMENU hMenu = CreatePopupMenu();
            AppendMenu(hMenu, MF_STRING, ID_FIND_ALL_OPTION, LM.getW(L"split_menu_find_all"));
            AppendMenu(hMenu, MF_STRING, ID_FIND_IN_DOCS_OPTION, LM.getW(L"split_menu_find_in_docs"));
            AppendMenu(hMenu, MF_STRING, ID_FIND_ALL_IN_FILES_OPTION, LM.getW(L"split_menu_find_all_in_files"));
            TrackPopupMenu(hMenu, TPM_RIGHTBUTTON, rc.left, rc.bottom, 0, _hSelf, nullptr);
            DestroyMenu(hMenu);
            return TRUE;
        }

        if (pnmh->code == BCN_DROPDOWN && pnmh->hwndFrom == GetDlgItem(_hSelf, IDC_SAVE_TO_CSV_BUTTON))
        {
            // split-button menu for Save
            RECT rc; ::GetWindowRect(pnmh->hwndFrom, &rc);
            HMENU hMenu = CreatePopupMenu();
            AppendMenu(hMenu, MF_STRING, ID_SAVE_AS_OPTION, LM.getW(L"panel_save_as"));
            AppendMenu(hMenu, MF_STRING, ID_SAVE_A_COPY_OPTION, LM.getW(L"panel_save_a_copy"));
            AppendMenu(hMenu, MF_STRING, ID_SAVE_ALL_OPTION, LM.getW(L"panel_save_all"));
            TrackPopupMenu(hMenu, TPM_RIGHTBUTTON, rc.left, rc.bottom, 0, _hSelf, nullptr);
            DestroyMenu(hMenu);
            return TRUE;
        }

        if (pnmh->idFrom == IDC_REPLACE_LIST) {
            switch (pnmh->code) {
            case NM_CLICK:
            {
                NMITEMACTIVATE* pnmia = reinterpret_cast<NMITEMACTIVATE*>(lParam);
                int subItem = pnmia->iSubItem;
                int itemIndex = pnmia->iItem;

                // Guard against subItem 0 ambiguity (first column vs. invalid click area).
                if (itemIndex >= 0 && itemIndex < static_cast<int>(replaceListData.size())) {
                    ColumnID columnID = getColumnIDFromIndex(subItem);

                    switch (columnID) {
                    case ColumnID::DELETE_BUTTON:
                        handleDeletion(pnmia);
                        break;

                    case ColumnID::SELECTION:
                    {
                        bool currentSelectionStatus = replaceListData[itemIndex].isEnabled;
                        setSelections(!currentSelectionStatus, true);
                    }
                    break;

                    default:
                        break;
                    }

                }
                return TRUE;
            }

            case NM_DBLCLK:
            {
                NMITEMACTIVATE* pnmia = reinterpret_cast<NMITEMACTIVATE*>(lParam);
                int itemIndex = pnmia->iItem;
                int clickedColumn = pnmia->iSubItem;

                if (itemIndex != -1 && clickedColumn != -1) {
                    if (doubleClickEditsEnabled) {
                        ColumnID columnID = getColumnIDFromIndex(clickedColumn);
                        handleEditOnDoubleClick(itemIndex, columnID);
                    }
                    else {
                        handleCopyBack(pnmia);
                    }
                }
                return TRUE;
            }

            case LVN_GETDISPINFO:
            {
                NMLVDISPINFO* plvdi = reinterpret_cast<NMLVDISPINFO*>(lParam);
                const int itemIndex = plvdi->item.iItem;
                const int subItem = plvdi->item.iSubItem;

                // Provide text only when requested
                if ((plvdi->item.mask & LVIF_TEXT) == 0)
                    return TRUE;

                if (itemIndex < 0 || itemIndex >= static_cast<int>(replaceListData.size()))
                {
                    if (plvdi->item.pszText && plvdi->item.cchTextMax > 0)
                        plvdi->item.pszText[0] = L'\0';
                    return TRUE;
                }

                const ReplaceItemData& d = replaceListData[itemIndex];

                // Fill text depending on which column is asking
                if (columnIndices[ColumnID::FIND_COUNT] != -1 && subItem == columnIndices[ColumnID::FIND_COUNT]) {
                    if (d.findCount >= 0)
                        (void)lstrcpynW(plvdi->item.pszText, std::to_wstring(d.findCount).c_str(), plvdi->item.cchTextMax);
                    else
                        plvdi->item.pszText[0] = L'\0';
                }
                else if (columnIndices[ColumnID::REPLACE_COUNT] != -1 && subItem == columnIndices[ColumnID::REPLACE_COUNT]) {
                    if (d.replaceCount >= 0)
                        (void)lstrcpynW(plvdi->item.pszText, std::to_wstring(d.replaceCount).c_str(), plvdi->item.cchTextMax);
                    else
                        plvdi->item.pszText[0] = L'\0';
                }
                else if (columnIndices[ColumnID::SELECTION] != -1 && subItem == columnIndices[ColumnID::SELECTION]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.isEnabled ? L"\u25A0" : L"\u2610", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::FIND_TEXT] != -1 && subItem == columnIndices[ColumnID::FIND_TEXT]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.findText.c_str(), plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::REPLACE_TEXT] != -1 && subItem == columnIndices[ColumnID::REPLACE_TEXT]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.replaceText.c_str(), plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::WHOLE_WORD] != -1 && subItem == columnIndices[ColumnID::WHOLE_WORD]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.wholeWord ? L"\u2714" : L"", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::MATCH_CASE] != -1 && subItem == columnIndices[ColumnID::MATCH_CASE]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.matchCase ? L"\u2714" : L"", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::FORMULA_SUPPORT] != -1 && subItem == columnIndices[ColumnID::FORMULA_SUPPORT]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.formulaSupport ? L"\u2714" : L"", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::EXTENDED] != -1 && subItem == columnIndices[ColumnID::EXTENDED]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.extended ? L"\u2714" : L"", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::REGEX] != -1 && subItem == columnIndices[ColumnID::REGEX]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.regex ? L"\u2714" : L"", plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::COMMENTS] != -1 && subItem == columnIndices[ColumnID::COMMENTS]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.comments.c_str(), plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::LAST_MODIFIED] != -1 && subItem == columnIndices[ColumnID::LAST_MODIFIED]) {
                    (void)lstrcpynW(plvdi->item.pszText, d.lastModified.c_str(), plvdi->item.cchTextMax);
                }
                else if (columnIndices[ColumnID::DELETE_BUTTON] != -1 && subItem == columnIndices[ColumnID::DELETE_BUTTON]) {
                    (void)lstrcpynW(plvdi->item.pszText, L"\u2716", plvdi->item.cchTextMax);
                }
                else {
                    if (plvdi->item.pszText && plvdi->item.cchTextMax > 0)
                        plvdi->item.pszText[0] = L'\0';
                }
                return TRUE;
            }

            case LVN_COLUMNCLICK:
            {
                NMLISTVIEW* pnmv = reinterpret_cast<NMLISTVIEW*>(lParam);

                int clickedColumn = pnmv->iSubItem;

                // Map the clicked column index to ColumnID
                int columnID = getColumnIDFromIndex(clickedColumn);

                if (columnID == ColumnID::INVALID) {
                    // If no valid column is found, ignore the click
                    return TRUE;
                }

                if (columnID == ColumnID::SELECTION) {
                    setSelections(!allSelected);
                }
                else {
                    sortReplaceListData(columnID);
                }
                return TRUE;
            }

            case LVN_KEYDOWN:
            {
                LPNMLVKEYDOWN pnkd = reinterpret_cast<LPNMLVKEYDOWN>(pnmh);
                int iItem = -1;

                // For arrow keys and Page Up/Page Down, nothing extra
                // is needed here now that the path display is gone.
                if (pnkd->wVKey == VK_UP || pnkd->wVKey == VK_DOWN ||
                    pnkd->wVKey == VK_PRIOR || pnkd->wVKey == VK_NEXT)
                {
                    return TRUE;
                }

                // For non-arrow keys, proceed with existing focus update.
                PostMessage(_replaceListView, WM_SETFOCUS, 0, 0);

                // Handling keyboard shortcuts for menu actions
                if (GetKeyState(VK_CONTROL) & 0x8000) { // If Ctrl is pressed
                    switch (pnkd->wVKey) {
                    case 'Z': // Ctrl+Z for Undo
                        URM.undo();
                        break;
                    case 'Y': // Ctrl+Y for Redo
                        URM.redo();
                        break;
                    case 'F': // Ctrl+F for Search in List
                        performItemAction(_contextMenuClickPoint, ItemAction::Search);
                        break;
                    case 'X': // Ctrl+X for Cut
                        performItemAction(_contextMenuClickPoint, ItemAction::Cut);
                        break;
                    case 'C': // Ctrl+C for Copy
                        performItemAction(_contextMenuClickPoint, ItemAction::Copy);
                        break;
                    case 'V': // Ctrl+V for Paste
                        performItemAction(_contextMenuClickPoint, ItemAction::Paste);
                        break;
                    case 'A': // Ctrl+A for Select All
                        ListView_SetItemState(_replaceListView, -1, LVIS_SELECTED, LVIS_SELECTED);
                        break;
                    case 'I': // Ctrl+I for Adding new Line
                        performItemAction(_contextMenuClickPoint, ItemAction::Add);
                        break;
                    }
                }
                else {
                    switch (pnkd->wVKey) {
                    case VK_DELETE: // Delete key for deleting selected rows
                        performItemAction(_contextMenuClickPoint, ItemAction::Delete);
                        break;
                    case VK_F12: // F12 key
                    {
                        showDPIAndFontInfo();  // Show the DPI and font information
                        break;
                    }
                    case VK_SPACE: // Spacebar key
                        iItem = ListView_GetNextItem(_replaceListView, -1, LVNI_SELECTED);
                        if (iItem >= 0) {
                            // Get current selection status of the item
                            bool currentSelectionStatus = replaceListData[iItem].isEnabled;
                            // Set the selection status to its opposite
                            setSelections(!currentSelectionStatus, true);
                        }
                        break;
                    }
                }
                return TRUE;
            }
            }
        }
        return FALSE;
    }

    case WM_CONTEXTMENU:
    {
        // Check if the right-click is on the ListView (not the header)
        if ((HWND)wParam == _replaceListView) {
            POINT ptScreen;
            ptScreen.x = LOWORD(lParam);
            ptScreen.y = HIWORD(lParam);

            // Virtual screen size (all monitors combined)
            int virtualWidth = GetSystemMetrics(SM_CXVIRTUALSCREEN);
            int virtualHeight = GetSystemMetrics(SM_CYVIRTUALSCREEN);

            // Check if the x-coordinates are outside the expected range and adjust
            if (ptScreen.x > virtualWidth) {
                ptScreen.x -= 65536; // Adjust for potential overflow
            }

            // Check if the y-coordinates are outside the expected range and adjust
            if (ptScreen.y > virtualHeight) {
                ptScreen.y -= 65536; // Adjust for potential overflow
            }

            _contextMenuClickPoint = ptScreen; // Store initial click point for later action determination
            ScreenToClient(_replaceListView, &_contextMenuClickPoint); // Convert to client coordinates for hit testing
            MenuState state = checkMenuConditions(ptScreen);
            createContextMenu(_hSelf, ptScreen, state); // Show context menu
            return TRUE;
        }

        // Use-List button: the Library Mode switch sits on the control it
        // affects. lParam is -1 when the menu came from the keyboard, in
        // which case the button itself is the anchor.
        if ((HWND)wParam == GetDlgItem(_hSelf, IDC_USE_LIST_BUTTON)) {
            POINT pt = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            if (lParam == static_cast<LPARAM>(-1)) {
                RECT rc{};
                GetWindowRect((HWND)wParam, &rc);
                pt = { rc.left, rc.bottom };
            }
            showUseListButtonMenu(pt.x, pt.y);
            return TRUE;
        }
        return FALSE;
    }

    case WM_SHOWWINDOW:
    {
        if (wParam == TRUE) {
            pickupSelectionIntoFindEdit();

            // The CSV view the active document kept while the panel was hidden
            if (m_csvBuffer == 0) {
                resumeCsvView(static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)));
            }

            // Re-engage tandem only if hide parked it; a user-chosen
            // free state stays free across hide/show. Direct layout
            // keeps the desired sizes from before the hide.
            if (_tandemEnabled && _tandemSuspendedByHide) {
                _tandemSuspendedByHide = false;
                _tandemDocked = true;
                _tandemLastNppRect = {};
                RECT r{};
                if (IsWindow(nppData._nppHandle) &&
                    GetWindowRect(nppData._nppHandle, &r)) {
                    applyTandemLayout(r);
                    _tandemLastNppRect = r;
                }
            }
        }
        else {
            handleClearTextMarksButton();
            handleClearDelimiterState();
            parkCsvView();
            releaseAllSelectionScopes();

            // Park tandem while MR is hidden and give the host its
            // strip back. Skipped on shutdown: N++ is persisting its
            // geometry and must not be resized mid-exit.
            if (_tandemDocked && !_isShuttingDown) {
                _tandemSuspendedByHide = true;
                tandemReleaseHostStrip(_tandemDockEdge);
            }
            _tandemDocked = false;
        }
        return 0;
    }

    case WM_PAINT:
    {
        drawGripper();
        return 0;
    }

    case WM_NCHITTEST:
    {
        // Enable resize via gripper area
        POINT pt = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
        ScreenToClient(_hSelf, &pt);
        RECT rc;
        GetClientRect(_hSelf, &rc);
        int gripperSize = sx(11);
        if (pt.x >= rc.right - gripperSize && pt.y >= rc.bottom - gripperSize)
        {
            LRESULT hit = HTBOTTOMRIGHT;
            if (_tandemEnabled && _tandemDocked) hit = tandemFilterHitTest(hit);
            SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, hit);
            return TRUE;
        }
        // Tandem: remap frame hits so the host-slaved axis shows no
        // resize handles; corners keep their free-axis half.
        if (_tandemEnabled && _tandemDocked) {
            const LRESULT hit = tandemFilterHitTest(
                DefWindowProc(_hSelf, WM_NCHITTEST, wParam, lParam));
            SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, hit);
            return TRUE;
        }
        return FALSE;
    }

    case WM_DRAWITEM:
    {
        DRAWITEMSTRUCT* pdis = (DRAWITEMSTRUCT*)lParam;
        // comctl32 6 flags owner-drawn statics ODS_DISABLED even while enabled
        const bool disabled = !IsWindowEnabled(pdis->hwndItem);

        if (pdis->CtlID == IDC_STATUS_MESSAGE) {
            // Read the full text. A fixed buffer would cut mid-word, without an
            // ellipsis, before DT_END_ELLIPSIS ever gets to fit the text to the
            // control's current width.
            const int len = GetWindowTextLengthW(pdis->hwndItem);
            std::vector<wchar_t> text(static_cast<size_t>((std::max)(len, 0)) + 1, L'\0');
            if (len > 0) {
                GetWindowTextW(pdis->hwndItem, text.data(), len + 1);
            }

            SetTextColor(pdis->hDC, _statusMessageColor);
            SetBkMode(pdis->hDC, TRANSPARENT);

            RECT textRect = pdis->rcItem;
            DrawTextW(pdis->hDC, text.data(), -1, &textRect,
                DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

            return TRUE;
        }
        else if (pdis->CtlID == IDC_FILTER_HELP || pdis->CtlID == IDC_FORMULA_SUPPORT_ENGINE) {
            // Help and engine markers, colored like Notepad++'s (?) markers
            wchar_t buffer[16];
            GetWindowTextW(pdis->hwndItem, buffer, 16);

            SetTextColor(pdis->hDC, disabled ? _disabledColor : _linkColor);
            SetBkMode(pdis->hDC, TRANSPARENT);

            DrawTextW(pdis->hDC, buffer, -1, &pdis->rcItem, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

            return TRUE;
        }
        else if (pdis->CtlID == IDC_TAB_COLOR_COMBO) {
            drawTabColorItem(*pdis);
            return TRUE;
        }
        else if (pdis->CtlID == IDC_TAB_COLOR_SWATCH) {
            drawTabColorSwatch(*pdis, disabled);
            return TRUE;
        }
        else if (pdis->CtlID == IDC_TAB_LIST_DROPDOWN) {
            // Custom-drawn dropdown affordance: a horizontal bar
            // sitting above a thick down chevron. The triangle is
            // built from stacked horizontal scanlines so its edges
            // line up exactly on pixel boundaries - sharper than a
            // GDI Polygon, which leaves jaggy diagonals.
            const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);
            const COLORREF fg = disabled ? _disabledColor : (isDark ? RGB(220, 220, 220) : RGB(60, 60, 60));

            const int rcW = pdis->rcItem.right - pdis->rcItem.left;
            const int rcH = pdis->rcItem.bottom - pdis->rcItem.top;
            const int cx = pdis->rcItem.left + rcW / 2;
            const int cy = pdis->rcItem.top + rcH / 2;

            // Bar same width as triangle base, 2 px tall.
            const int triHalfW = sx(4);
            const int barHalfW = triHalfW;
            const int barH = sy(2);
            const int triH = sy(5);             // 5 rows: 9,7,5,3,1
            const int gapTB = sy(2);

            const int compH = barH + gapTB + triH;
            const int barTop = cy - compH / 2;
            const int triTop = barTop + barH + gapTB;

            HBRUSH hFill = CreateSolidBrush(fg);

            // Bar above. Right edge gets +1 because FillRect treats
            // .right as exclusive - without it the bar would end one
            // pixel before the triangle's right corner.
            RECT bar = { cx - barHalfW, barTop,
                         cx + barHalfW + 1, barTop + barH };
            FillRect(pdis->hDC, &bar, hFill);

            // Triangle below: 5 stacked horizontal scanlines, each 1 px
            // shorter per side than the row above (9 px base down to a
            // 1 px apex) - a symmetric 45-degree taper with pixel-exact
            // edges.
            for (int r = 0; r < triH; ++r) {
                const int rowHalfW = triHalfW - r;
                if (rowHalfW < 0) break;
                RECT row = { cx - rowHalfW, triTop + r,
                             cx + rowHalfW + 1, triTop + r + 1 };
                FillRect(pdis->hDC, &row, hFill);
            }

            DeleteObject(hFill);
            return TRUE;
        }
        else if (pdis->CtlID == IDC_TAB_SCROLL_LEFT ||
            pdis->CtlID == IDC_TAB_SCROLL_RIGHT) {
            // Custom-drawn three-dot indicator: three filled squares,
            // crisp pixels, full foreground contrast - matches the
            // weight of "+" and the dropdown glyph rather than the
            // thin grey ellipsis a font draws.
            // No fill: the panel background shows through, as behind "+".
            const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);

            // Same contrast as "+" so they read with equal weight.
            const COLORREF fg = disabled ? _disabledColor : (isDark ? RGB(220, 220, 220) : RGB(60, 60, 60));
            HBRUSH hFill = CreateSolidBrush(fg);

            const int rcW = pdis->rcItem.right - pdis->rcItem.left;
            const int rcH = pdis->rcItem.bottom - pdis->rcItem.top;
            const int cx = pdis->rcItem.left + rcW / 2;
            const int cy = pdis->rcItem.top + rcH / 2;

            const int dotSize = sx(2);                   // 2x2 px each
            const int dotSpacing = dotSize + sx(2);      // gap of dotSize between dot centers
            const int firstCx = cx - dotSpacing;         // leftmost dot center

            for (int i = 0; i < 3; ++i) {
                const int dx = firstCx + i * dotSpacing;
                RECT dot = { dx - dotSize / 2,        cy - dotSize / 2,
                             dx - dotSize / 2 + dotSize,
                             cy - dotSize / 2 + dotSize };
                FillRect(pdis->hDC, &dot, hFill);
            }

            DeleteObject(hFill);
            return TRUE;
        }
        else if (pdis->CtlID == IDC_NEW_LIST_BUTTON) {
            // Flat, borderless render against the tab-bar background.
            // STATIC with SS_OWNERDRAW is transparent by default, so no
            // background fill is needed in the idle state - the tab bar
            // shows through naturally.
            wchar_t buffer[8];
            GetWindowTextW(pdis->hwndItem, buffer, 8);

            const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);
            const COLORREF fg = disabled ? _disabledColor : (isDark ? RGB(220, 220, 220) : RGB(60, 60, 60));
            SetTextColor(pdis->hDC, fg);
            SetBkMode(pdis->hDC, TRANSPARENT);

            // The "+" reads small at the control's default font
            // size, so render it 1.4x to match the visual weight of
            // a proper "new tab" affordance.
            HFONT hCtrlFont = reinterpret_cast<HFONT>(SendMessage(pdis->hwndItem, WM_GETFONT, 0, 0));
            HFONT hBigFont = nullptr;
            HGDIOBJ hOld = nullptr;
            if (hCtrlFont) {
                LOGFONT lf{};
                if (GetObject(hCtrlFont, sizeof(lf), &lf)) {
                    lf.lfHeight = MulDiv(lf.lfHeight, 14, 10);
                    hBigFont = CreateFontIndirect(&lf);
                }
                hOld = SelectObject(pdis->hDC, hBigFont ? hBigFont : hCtrlFont);
            }

            DrawTextW(pdis->hDC, buffer, -1, &pdis->rcItem,
                DT_CENTER | DT_VCENTER | DT_SINGLELINE);

            if (hOld) SelectObject(pdis->hDC, hOld);
            if (hBigFont) DeleteObject(hBigFont);
            return TRUE;
        }
        return FALSE;
    }

    case WM_COMMAND:
    {
        // RAII: flips list-vs-input mode while Ctrl+Shift is held. On restore,
        // repaints synchronously (RDW_UPDATENOW) so the dim overlay matches again -
        // the replace pass pumps its own loop, so a deferred paint can be lost.
        struct InputFieldsBypass {
            bool& listFlag; bool saved; HWND listView; const bool& bypassActive;
            InputFieldsBypass(bool& flag, bool bypass, bool listVisible,
                HWND list, const bool& stillActive)
                : listFlag(flag), saved(flag), listView(list), bypassActive(stillActive) {
                if (bypass && listVisible) listFlag = !saved;
            }
            ~InputFieldsBypass() {
                listFlag = saved;
                if (bypassActive && listView) {
                    RedrawWindow(listView, nullptr, nullptr,
                        RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN);
                }
            }
        };

        switch (LOWORD(wParam))
        {

        case IDC_FORMULA_SUPPORT_ENGINE:
        {
            // Static control with SS_NOTIFY fires STN_CLICKED on
            // press. The selector is always active so the user can
            // pre-set the engine even before turning on "Formula Support".
            if (HIWORD(wParam) == STN_CLICKED) {
                showEngineSelectorMenu();
            }
            return TRUE;
        }

        case IDM_ENGINE_LUA:
        {
            applyEngineSelection(MultiReplaceEngine::EngineType::Lua);
            return TRUE;
        }

        case IDM_ENGINE_EXPRTK:
        {
            applyEngineSelection(MultiReplaceEngine::EngineType::ExprTk);
            return TRUE;
        }

        case IDC_FORMULA_SUPPORT_HELP:
        {
            auto n = SendMessage(nppData._nppHandle, NPPM_GETPLUGINHOMEPATH, 0, 0);
            std::wstring path(n, 0);
            SendMessage(nppData._nppHandle, NPPM_GETPLUGINHOMEPATH, n + 1, reinterpret_cast<LPARAM>(path.data()));
            path += L"\\MultiReplace";
            const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);

            // Prefer engine-specific help; fall back to the legacy
            // "use variables" help for engines that don't ship a
            // dedicated file yet. The legacy help covers Lua content
            // and is a reasonable starting point until per-engine
            // pages exist.
            MultiReplaceEngine::EngineType active =
                MultiReplaceEngine::EngineType::Lua;
            if (_activeTabIndex >= 0 &&
                _activeTabIndex < static_cast<int>(_tabs.size())) {
                active = _tabs[_activeTabIndex]->engine;
            }

            const wchar_t* engineSlug =
                (active == MultiReplaceEngine::EngineType::ExprTk)
                ? L"exprtk" : L"lua";
            std::wstring engineFile = std::wstring(L"\\help_formula_support_")
                + engineSlug + (isDark ? L"_dark.html" : L"_light.html");
            std::wstring engineFull = path + engineFile;

            std::wstring legacyFile = isDark
                ? L"\\help_formula_support_dark.html"
                : L"\\help_formula_support_light.html";
            std::wstring legacyFull = path + legacyFile;

            // GetFileAttributes returns INVALID_FILE_ATTRIBUTES when
            // the engine-specific file is missing.
            const DWORD attrs = GetFileAttributesW(engineFull.c_str());
            const std::wstring& target =
                (attrs != INVALID_FILE_ATTRIBUTES) ? engineFull : legacyFull;

            ShellExecute(nullptr, L"open", target.c_str(),
                nullptr, nullptr, SW_SHOWNORMAL);
            return TRUE;
        }

        case IDCANCEL:
        {
            CloseDebugWindow(); // Close the formula debug window if it is open

            // Hand the docked strip back before hiding. EndDialog()
            // already hides the dialog, so the later ShowWindow(SW_HIDE)
            // is a no-op and WM_SHOWWINDOW never fires. Park the dock
            // state so a re-open re-engages, same as the hide path.
            if (_tandemDocked && !_isShuttingDown) {
                _tandemSuspendedByHide = true;
                tandemReleaseHostStrip(_tandemDockEdge);
                _tandemDocked = false;
            }

            // The remembered areas end with the panel, as on the hide path; so do Flow Tabs and column highlighting
            releaseAllSelectionScopes();
            if (!_isShuttingDown) handleClearDelimiterState();
            parkCsvView();

            EndDialog(_hSelf, 0);
            _MultiReplace.display(false);
            return TRUE;
        }

        case IDC_ALL_DOCS_CHECKBOX:
        {
            if (HIWORD(wParam) == BN_CLICKED)
                updateFilterControlsState();
            return TRUE;
        }

        case IDC_TAB_COLOR_COMBO:
        {
            if (HIWORD(wParam) == CBN_SELCHANGE) {
                HWND hCombo = GetDlgItem(_hSelf, IDC_TAB_COLOR_COMBO);
                const LRESULT choice = SendMessage(hCombo, CB_GETCURSEL, 0, 0);
                _docsTabColorMask = DocScope::maskFromChoice(static_cast<int>(choice), tabColorsInCombo(hCombo));
                redrawTabColorSwatch();
            }
            return TRUE;
        }

        case IDC_2_BUTTONS_MODE:
        {
            // Check if the Find checkbox has been clicked
            if (HIWORD(wParam) == BN_CLICKED)
            {
                updateTwoButtonsVisibility();
                return TRUE;
            }
            return FALSE;
        }

        case IDC_REGEX_RADIO:
        {
            setUIElementVisibility();
            return TRUE;
        }

        case IDC_NORMAL_RADIO:
        case IDC_EXTENDED_RADIO:
        {
            EnableWindow(GetDlgItem(_hSelf, IDC_WHOLE_WORD_CHECKBOX), TRUE);
            setUIElementVisibility();
            return TRUE;
        }

        case IDC_ALL_TEXT_RADIO:
        {
            releaseAllSelectionScopes();
            setUIElementVisibility();
            handleClearDelimiterState();
            return TRUE;
        }

        case IDC_SELECTION_RADIO:
        {
            releaseAllSelectionScopes();
            setUIElementVisibility();
            handleClearDelimiterState();
            return TRUE;
        }

        case IDC_COLUMN_NUM_EDIT:
        case IDC_DELIMITER_EDIT:
        case IDC_QUOTECHAR_EDIT:
        case IDC_COLUMN_MODE_RADIO:
        {
            // Programmatic restore (e.g. tab switch) sets these edits
            // without expecting the side effect. Skip the auto-select
            // so the restored scope radio stays untouched.
            if (_suppressScopeAutoSelect && LOWORD(wParam) != IDC_COLUMN_MODE_RADIO) {
                return TRUE;
            }
            releaseAllSelectionScopes();
            CheckRadioButton(_hSelf, IDC_ALL_TEXT_RADIO, IDC_COLUMN_MODE_RADIO, IDC_COLUMN_MODE_RADIO);
            setUIElementVisibility();
            return TRUE;
        }

        case IDC_COLUMN_SORT_ASC_BUTTON:
        {
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            if (columnDelimiterData.isValid()) {
                handleSortStateAndSort(SortDirection::Ascending);
                UpdateSortButtonSymbols();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_SORT_DESC_BUTTON:
        {
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            if (columnDelimiterData.isValid()) {
                handleSortStateAndSort(SortDirection::Descending);
                UpdateSortButtonSymbols();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_DROP_BUTTON:
        {
            if (confirmColumnDeletion()) {
                handleDelimiterPositions(DelimiterOperation::LoadAll);
                if (columnDelimiterData.isValid()) {
                    handleDeleteColumns();
                }
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_COPY_BUTTON:
        {
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            if (columnDelimiterData.isValid()) {
                handleCopyColumnsToClipboard();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_HIGHLIGHT_BUTTON:
        {
            const auto currentBufferID = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));

            if (!m_csvDocs.highlighted(currentBufferID)) {
                handleDelimiterPositions(DelimiterOperation::LoadAll);
                if (columnDelimiterData.isValid()) {
                    handleHighlightColumnsInDocument();
                }
            }
            else {
                handleClearColumnMarks();
                showStatusMessage(LanguageManager::instance().get(L"status_column_marks_cleared"), MessageStatus::Success);
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_GRIDTABS_BUTTON:
        {
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            if (columnDelimiterData.isValid()) {
                handleColumnGridTabsButton();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COLUMN_DUPLICATES_BUTTON:
        {
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            if (columnDelimiterData.isValid()) {
                handleDuplicatesButton();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_USE_LIST_BUTTON:
        {
            useListEnabled = !useListEnabled;

            if (keepListVisible) {
                // Library mode: list stays visible, only toggle active state + dim
                updateUseListState(true);
                InvalidateRect(_replaceListView, nullptr, TRUE);
            }
            else {
                // Classic mode: collapse/expand the list. The New-List
                // button visually moved to the tab bar, but its show/
                // hide logic still mirrors the toolbar buttons because
                // the tab bar appears and disappears together with them.
                const std::vector<int> listToolbarButtons = {
                    IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON,
                    IDC_UP_BUTTON, IDC_DOWN_BUTTON
                };

                if (!useListEnabled) {
                    if (_listSearchBarVisible) {
                        hideListSearchBar();
                    }
                    ShowWindow(_replaceListView, SW_HIDE);
                    for (int id : listToolbarButtons)
                        ShowWindow(GetDlgItem(_hSelf, id), SW_HIDE);
                    setBottomRowVisible(false);
                    updateUseListState(true);
                    adjustWindowSize();
                }
                else {
                    expandReplaceList();
                }
            }

            // User-initiated toggle: announce the new state, as Go to List
            // Entry does when it turns list mode on; other
            // updateUseListState callers refresh the UI silently.
            showStatusMessage(useListEnabled ? buildListEnableStatus()
                : LM.get(L"status_disable_list"),
                MessageStatus::Info);
            return TRUE;
        }

        case IDC_SWAP_BUTTON:
        {
            std::wstring findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
            std::wstring replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);

            // Swap the content of the two text fields
            SetDlgItemTextW(_hSelf, IDC_FIND_EDIT, replaceText.c_str());
            SetDlgItemTextW(_hSelf, IDC_REPLACE_EDIT, findText.c_str());
            return TRUE;
        }

        case IDC_COPY_TO_LIST_BUTTON:
        {
            handleCopyToListButton();
            return TRUE;
        }

        case IDC_FIND_ALL_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled,
                _altBypassActive && !isFindAllInFiles && !isFindAllInDocs,
                useListEnabled || keepListVisible,
                _replaceListView, _altBypassActive);

            CloseDebugWindow();
            resetCountColumns();

            // Files and Docs runs read the delimiters of each document themselves
            if (isFindAllInFiles)
                handleFindInFiles();
            else if (isFindAllInDocs)
                handleFindAllInDocsButton();
            else
            {
                handleDelimiterPositions(DelimiterOperation::LoadAll);
                handleFindAllButton();
            }

            drainMessageQueue();
            return TRUE;
        }

        case ID_FIND_ALL_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_FIND_ALL_BUTTON, LM.getW(L"split_button_find_all"));
            isFindAllInDocs = false;
            isFindAllInFiles = false;
            updateFilesPanel();
            return TRUE;
        }

        case ID_FIND_IN_DOCS_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_FIND_ALL_BUTTON, LM.getW(L"split_button_find_in_docs"));
            isFindAllInDocs = true;
            isFindAllInFiles = false;
            // Sync: if Replace is "in Files", pull it to "in Docs"
            if (isReplaceInFiles) {
                isReplaceInFiles = false;
                isReplaceAllInDocs = true;
                SetDlgItemText(_hSelf, IDC_REPLACE_ALL_BUTTON, LM.getW(L"split_button_replace_in_docs"));
            }
            updateFilesPanel();
            return TRUE;
        }

        case ID_FIND_ALL_IN_FILES_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_FIND_ALL_BUTTON, LM.getW(L"split_button_find_all_in_files"));
            isFindAllInDocs = false;
            isFindAllInFiles = true;
            // Sync: if Replace is "in Docs", pull it to "in Files"
            if (isReplaceAllInDocs) {
                isReplaceAllInDocs = false;
                isReplaceInFiles = true;
                SetDlgItemText(_hSelf, IDC_REPLACE_ALL_BUTTON, LM.getW(L"split_button_replace_all_in_files"));
            }
            updateFilesPanel();
            return TRUE;
        }

        case IDC_FIND_NEXT_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled, _altBypassActive, useListEnabled || keepListVisible, _replaceListView, _altBypassActive);

            CloseDebugWindow();
            resetCountColumns();
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            handleFindNextButton();
            return TRUE;
        }

        case IDC_FIND_PREV_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled, _altBypassActive, useListEnabled || keepListVisible, _replaceListView, _altBypassActive);

            CloseDebugWindow();
            resetCountColumns();
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            handleFindPrevButton();
            return TRUE;
        }

        case IDC_REPLACE_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled, _altBypassActive, useListEnabled || keepListVisible, _replaceListView, _altBypassActive);

            CloseDebugWindow();
            resetCountColumns();
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            withFlowTabsLifted([this] { handleReplaceButton(); return true; });
            return TRUE;
        }

        case IDC_REPLACE_ALL_SMALL_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled, _altBypassActive, useListEnabled || keepListVisible, _replaceListView, _altBypassActive);

            CloseDebugWindow();
            resetCountColumns();
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            withFlowTabsLifted([this] { return handleReplaceAllButton(); });
            if (isColumnHighlighted) {
                findAllDelimitersInDocument();
                reapplyColumnHighlighting();
            }
            drainMessageQueue();
            return TRUE;
        }

        case IDC_REPLACE_ALL_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled,
                _altBypassActive && !isReplaceAllInDocs && !isReplaceInFiles,
                useListEnabled || keepListVisible,
                _replaceListView, _altBypassActive);

            CloseDebugWindow();

            if (isReplaceAllInDocs)
            {
                withFlowTabsLifted([this] { replaceAllInOpenedDocs(); return true; });
            }
            else if (isReplaceInFiles) {
                withFlowTabsLifted([this] { handleReplaceInFiles(); return true; });
            }
            else
            {
                resetCountColumns();
                handleDelimiterPositions(DelimiterOperation::LoadAll);
                withFlowTabsLifted([this] { return handleReplaceAllButton(); });
                if (isColumnHighlighted) {
                    findAllDelimitersInDocument();
                    reapplyColumnHighlighting();
                }
            }

            drainMessageQueue();
            return TRUE;
        }

        case IDC_BROWSE_DIR_BUTTON:
        {
            handleBrowseDirectoryButton();
            return TRUE;
        }

        case IDC_MARK_MATCHES_BUTTON:
        case IDC_MARK_BUTTON:
        {
            InputFieldsBypass bypass(useListEnabled, _altBypassActive, useListEnabled || keepListVisible, _replaceListView, _altBypassActive);

            resetCountColumns();
            handleDelimiterPositions(DelimiterOperation::LoadAll);
            handleClearTextMarksButton();
            handleMarkMatchesButton();
            drainMessageQueue();
            return TRUE;
        }

        case IDC_CLEAR_MARKS_BUTTON:
        {
            handleClearTextMarksButton();
            clearDuplicateMarks();
            clearReplaceMarks();
            showStatusMessage(LM.get(L"status_all_marks_cleared"), MessageStatus::Success);
            drainMessageQueue();
            return TRUE;
        }

        case IDC_COPY_MARKED_TEXT_BUTTON:
        {
            handleCopyMarkedTextToClipboardButton();
            drainMessageQueue();
            return TRUE;
        }

        case IDC_SAVE_AS_BUTTON:
        case ID_SAVE_AS_OPTION:
        {
            // Save As: always prompt for file path. The format is decided
            // by the chosen file's extension (.mrl = internal, else Excel).
            std::wstring filePath = promptSaveListToCsv();

            if (!filePath.empty()) {
                saveListToCsv(filePath, replaceListData);
            }

            return TRUE;
        }

        case IDC_SAVE_BUTTON:
        case IDC_SAVE_TO_CSV_BUTTON:
        {
            // Quick-Save: use existing path, or prompt if none. The format
            // always follows the extension: .mrl = internal escaped + block,
            // .csv (or other) = plain Excel dialect.
            if (!listFilePath.empty()) {
                saveListToCsv(listFilePath, replaceListData);
            }
            else {
                // If no file path is set, prompt the user to select a file path
                std::wstring filePath = promptSaveListToCsv();

                if (!filePath.empty()) {
                    saveListToCsv(filePath, replaceListData);
                }
            }
            return TRUE;
        }

        case ID_SAVE_ALL_OPTION:
        {
            saveAllTabs();
            return TRUE;
        }

        case ID_SAVE_A_COPY_OPTION:
        {
            // Save a Copy of the active tab: write to a chosen file without
            // repointing the tab (see onTabSaveACopy).
            if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
                onTabSaveACopy(_activeTabIndex);
            }
            return TRUE;
        }

        case IDC_LOAD_LIST_BUTTON:
        case IDC_LOAD_FROM_CSV_BUTTON:
        {
            std::wstring mrlDescription = LM.get(L"filetype_mrl");        // "MultiReplace List (*.mrl)"
            std::wstring csvExcelDescription = LM.get(L"filetype_csv_excel");  // "CSV (Excel) (*.csv)"
            std::wstring allFilesDescription = LM.get(L"filetype_all_files");  // "All Files (*.*)"

            // Picked filter is informational; extension drives the dialect.
            FileDialogUtil::Params dlg;
            dlg.owner = _hSelf;
            dlg.title = LM.get(L"panel_load_list");
            dlg.filters = {
                { mrlDescription,      L"*.mrl" },
                { csvExcelDescription, L"*.csv" },
                { allFilesDescription, L"*.*"  }
            };
            dlg.initialFilterIndex = 0;          // .mrl
            dlg.defaultExtension = L"mrl";
            dlg.pathMustExist = true;
            dlg.fileMustExist = true;

            FileDialogUtil::Result picked = FileDialogUtil::showOpen(dlg);
            const std::wstring filePath = picked.ok ? picked.path : std::wstring();

            if (!filePath.empty()) {
                // If the file is already open in another tab, switch to
                // that tab instead of creating a duplicate. This mirrors
                // Notepad++'s "open file" behavior and avoids loading the
                // same list multiple times.
                int existingIdx = findTabByFilePath(filePath);
                if (existingIdx >= 0) {
                    if (existingIdx != _activeTabIndex) {
                        switchToTab(existingIdx);
                    }
                    showStatusMessage(LM.get(L"status_list_already_open"), MessageStatus::Info);
                }
                else {
                    loadListFromCsvIntoNewTab(filePath);
                }
            }
            return TRUE;
        }

        case IDC_NEW_LIST_BUTTON:
        {
            // STATIC with SS_NOTIFY emits several STN_* notifications;
            // only treat single click and double-click as "open a new
            // tab" - anything else (focus, enable, ...) is a no-op.
            const WORD code = HIWORD(wParam);
            if (code == STN_CLICKED || code == STN_DBLCLK) {
                addNewTab();
            }
            return TRUE;
        }

        case IDC_TAB_LIST_DROPDOWN:
        {
            const WORD code = HIWORD(wParam);
            if (code == STN_CLICKED || code == STN_DBLCLK) {
                showTabListPopup();
            }
            return TRUE;
        }

        case IDC_TAB_SCROLL_LEFT:
        {
            const WORD code = HIWORD(wParam);
            if (code == STN_CLICKED || code == STN_DBLCLK) {
                scrollTabStrip(-1);
            }
            return TRUE;
        }

        case IDC_TAB_SCROLL_RIGHT:
        {
            const WORD code = HIWORD(wParam);
            if (code == STN_CLICKED || code == STN_DBLCLK) {
                scrollTabStrip(+1);
            }
            return TRUE;
        }

        case IDC_UP_BUTTON:
        {
            shiftListItem(Direction::Up);
            return TRUE;
        }

        case IDC_DOWN_BUTTON:
        {
            shiftListItem(Direction::Down);
            return TRUE;
        }


        case ID_REPLACE_ALL_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_REPLACE_ALL_BUTTON, LM.getW(L"split_button_replace_all"));
            isReplaceAllInDocs = false;
            isReplaceInFiles = false;
            updateFilesPanel();
            return TRUE;
        }

        case ID_REPLACE_IN_DOCS_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_REPLACE_ALL_BUTTON, LM.getW(L"split_button_replace_in_docs"));
            isReplaceAllInDocs = true;
            isReplaceInFiles = false;
            // Sync: if Find is "in Files", pull it to "in Docs"
            if (isFindAllInFiles) {
                isFindAllInFiles = false;
                isFindAllInDocs = true;
                SetDlgItemText(_hSelf, IDC_FIND_ALL_BUTTON, LM.getW(L"split_button_find_in_docs"));
            }
            updateFilesPanel();
            return TRUE;
        }

        case ID_REPLACE_IN_FILES_OPTION:
        {
            SetDlgItemText(_hSelf, IDC_REPLACE_ALL_BUTTON, LM.getW(L"split_button_replace_all_in_files"));
            isReplaceAllInDocs = false;
            isReplaceInFiles = true;
            // Sync: if Find is "in Docs", pull it to "in Files"
            if (isFindAllInDocs) {
                isFindAllInDocs = false;
                isFindAllInFiles = true;
                SetDlgItemText(_hSelf, IDC_FIND_ALL_BUTTON, LM.getW(L"split_button_find_all_in_files"));
            }
            updateFilesPanel();
            return TRUE;
        }

        case ID_DEBUG_MODE_OPTION:
        {
            _debugModeEnabled = !_debugModeEnabled;
            return TRUE;
        }

        case IDC_CANCEL_REPLACE_BUTTON:
        {
            _isCancelRequested = true;
            return TRUE;
        }

        case IDM_SEARCH_IN_LIST:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Search);
            return TRUE;
        }

        case IDM_CLEAR_LIST:
        {
            // Defensive: menu entry is grayed when list is empty, but
            // a stray accelerator or programmatic invocation could still
            // land here. Bail silently rather than show a confirm for
            // nothing.
            if (replaceListData.empty()) return TRUE;

            // Confirm with item count so the user sees how much they're
            // about to drop. The action is undoable, but a one-tap
            // "Yes" with no idea of scope is still bad UX.
            std::wstring confirmMsg = LM.get(L"msgbox_confirm_clear_list",
                { std::to_wstring(replaceListData.size()) });
            if (MessageBox(_hSelf, confirmMsg.c_str(),
                LM.getW(L"msgbox_title_clear_list"),
                MB_OKCANCEL | MB_ICONQUESTION | MB_SETFOREGROUND) != IDOK)
            {
                return TRUE;
            }

            // Reuse removeItemsFromReplaceList: it already handles
            // ListView refresh, tab-dirty marking, and full undo/redo
            // via the shared UndoRedoManager. Build [0, 1, ..., N-1]
            // and let the existing path do the work - one source of
            // truth for "items removed from the list".
            std::vector<size_t> allIndices(replaceListData.size());
            std::iota(allIndices.begin(), allIndices.end(), 0);
            removeItemsFromReplaceList(allIndices);
            return TRUE;
        }

        case IDM_UNDO: {
            performItemAction(_contextMenuClickPoint, ItemAction::Undo);
            return TRUE;
        }

        case IDM_REDO: {
            performItemAction(_contextMenuClickPoint, ItemAction::Redo);
            return TRUE;
        }

        case IDM_COPY_DATA_TO_FIELDS:
        {
            NMITEMACTIVATE nmia = {};
            nmia.iItem = ListView_HitTest(_replaceListView, &_contextMenuClickPoint);
            handleCopyBack(&nmia);
            return TRUE;
        }

        case IDM_UPDATE_FROM_FIELDS:
        {
            handleUpdateFromFields();
            return TRUE;
        }

        case IDM_COPY_REPORT:
        {
            copyReportToClipboard();
            return TRUE;
        }

        case IDM_CUT_ROWS_TO_CLIPBOARD:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Cut);
            return TRUE;
        }

        case IDM_COPY_ROWS_TO_CLIPBOARD:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Copy);
            return TRUE;
        }

        case IDM_PASTE_ROWS_FROM_CLIPBOARD:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Paste);
            return TRUE;
        }

        case IDM_EDIT_VALUE:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Edit);
            return TRUE;
        }

        case IDM_DELETE_ROWS:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Delete);
            return TRUE;
        }

        case IDM_SELECT_ALL:
        {
            ListView_SetItemState(_replaceListView, -1, LVIS_SELECTED, LVIS_SELECTED);
            return TRUE;
        }

        case IDM_ENABLE_ROWS:
        {
            setSelections(true, ListView_GetSelectedCount(_replaceListView) > 0);
            return TRUE;
        }

        case IDM_DISABLE_ROWS:
        {
            setSelections(false, ListView_GetSelectedCount(_replaceListView) > 0);
            return TRUE;
        }

        // Set Options
        case IDM_SET_WHOLEWORD:
        {
            setOptionForSelection(SearchOption::WholeWord, true);
            return TRUE;
        }
        case IDM_SET_MATCHCASE:
        {
            setOptionForSelection(SearchOption::MatchCase, true);
            return TRUE;
        }
        case IDM_SET_FORMULA_SUPPORT:
        {
            setOptionForSelection(SearchOption::FormulaSupport, true);
            return TRUE;
        }
        case IDM_SET_EXTENDED:
        {
            setOptionForSelection(SearchOption::Extended, true);
            return TRUE;
        }
        case IDM_SET_REGEX:
        {
            setOptionForSelection(SearchOption::Regex, true);
            return TRUE;
        }

        // Clear Options
        case IDM_CLEAR_WHOLEWORD:
        {
            setOptionForSelection(SearchOption::WholeWord, false);
            return TRUE;
        }
        case IDM_CLEAR_MATCHCASE:
        {
            setOptionForSelection(SearchOption::MatchCase, false);
            return TRUE;
        }
        case IDM_CLEAR_FORMULA_SUPPORT:
        {
            setOptionForSelection(SearchOption::FormulaSupport, false);
            return TRUE;
        }
        case IDM_CLEAR_EXTENDED:
        {
            setOptionForSelection(SearchOption::Extended, false);
            return TRUE;
        }
        case IDM_CLEAR_REGEX:
        {
            setOptionForSelection(SearchOption::Regex, false);
            return TRUE;
        }

        case IDC_LIST_SEARCH_BUTTON:
            findInList(true);
            return TRUE;

        case IDC_LIST_SEARCH_CLOSE:
            hideListSearchBar();
            return TRUE;

        case IDM_TOGGLE_FIND_COUNT:
        case IDM_TOGGLE_REPLACE_COUNT:
        case IDM_TOGGLE_COMMENTS:
        case IDM_TOGGLE_TIMESTAMP:
        case IDM_TOGGLE_DELETE:
        {
            // Toggle the visibility based on the menu selection
            handleColumnVisibilityToggle(LOWORD(wParam));
            return TRUE;
        }

        case IDM_RESET_COLUMN_ORDER:
        {
            columnOrder = defaultColumnOrder;
            // Order change only - preserve the user's stored widths.
            createListViewColumns(WidthMode::UseStored);
            ListView_SetItemCountEx(_replaceListView,
                static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
            InvalidateRect(_replaceListView, nullptr, TRUE);
            return TRUE;
        }

        case IDM_TOGGLE_LOCK_COLUMN:
        {
            // Same toggle path as the divider double-click gesture:
            // flip the flag and repaint the header so the lock icon
            // appears or disappears. Column widths adjust on the
            // next layout pass.
            switch (_tagetedLockColumn) {
            case ColumnID::FIND_TEXT:
                findColumnLockedEnabled = !findColumnLockedEnabled;
                break;
            case ColumnID::REPLACE_TEXT:
                replaceColumnLockedEnabled = !replaceColumnLockedEnabled;
                break;
            case ColumnID::COMMENTS:
                commentsColumnLockedEnabled = !commentsColumnLockedEnabled;
                break;
            default:
                return TRUE;
            }
            updateHeaderSortDirection();
            return TRUE;
        }

        case IDM_KEEP_LIST_VISIBLE:
        {
            setKeepListVisible(!keepListVisible);
            return TRUE;
        }

        case IDM_ADD_NEW_ROW:
        {
            performItemAction(_contextMenuClickPoint, ItemAction::Add);
            return TRUE;
        }

        case IDM_TAB_RENAME:
            onTabRename(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_DUPLICATE:
            onTabDuplicate(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_SAVE:
            onTabSave(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_SAVE_AS:
            onTabSaveAs(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_SAVE_A_COPY:
            onTabSaveACopy(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_RELOAD:
            onTabReload(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_OPEN_FILE_LOCATION:
            onTabOpenFileLocation(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_APPLY_LAYOUT_TO_ALL:
            onTabApplyLayoutToAll(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_ONE_PASS:
            onTabToggleOnePass(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_CLOSE:
            onTabClose(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_CLOSE_OTHERS:
            onTabCloseOthers(_tabMenuTargetIndex);
            return TRUE;
        case IDM_TAB_CLOSE_ALL:
            onTabCloseAll();
            return TRUE;

        default:
            return FALSE;
        }
    }

    default:
        return FALSE;
    }
}

#pragma endregion

#pragma region Replace

void MultiReplace::replaceAllInOpenedDocs()
{
    // Fail fast before confirming: asking "really replace in all docs"
    // makes no sense when nothing in the list can actually run.
    if (useListEnabled) {
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
    }
    else {
        // History once for the run, as in Replace in Files; the documents themselves run in Docs scope
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), getTextFromDialogItem(_hSelf, IDC_FIND_EDIT));
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT));
    }

    // CSV config (no-op if column mode is off)
    if (!validateDelimiterData()) return;

    const DocScope::Plan scope = planOpenDocsRun();
    if (scope.tabs.empty()) {
        MessageBox(_hSelf, LM.getW(L"msgbox_no_docs"), LM.getW(L"msgbox_title_confirm"), MB_OK);
        return;
    }

    // A limited scope names how many documents the run will change
    const std::wstring question = (scope.excluded() > 0)
        ? LM.get(L"msgbox_confirm_replace_docs",
            { StringUtils::formatNumber(scope.tabs.size()), StringUtils::formatNumber(scope.total) })
        : LM.get(L"msgbox_confirm_replace_all");
    if (MessageBox(
        nppData._nppHandle,
        question.c_str(),
        LM.get(L"msgbox_title_confirm").c_str(),
        MB_ICONWARNING | MB_OKCANCEL
    ) != IDOK)
    {
        return;
    }

    // "Run to End" and "Skip all errors" hold for all documents of this run
    startReplaceRun();

    // Reset the UI counters before starting
    resetCountColumns();
    std::vector<int> listFindTotals(replaceListData.size(), 0);
    std::vector<int> listReplaceTotals(replaceListData.size(), 0);
    int grandTotalReplace = 0;

    // The run switches tabs itself: the editor returns to its documents on exit
    DocCycleGuard cycle;
    const bool columnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);

    // Summary counter; the documents the scope excludes are reported, never silently dropped.
    size_t docsSearched = 0;

    // Local lambda to process one document
    auto processOneDoc = [&](int view, LRESULT idx) -> bool {
        ::SendMessage(nppData._nppHandle, NPPM_ACTIVATEDOC, view, idx);
        ++docsSearched;

        bindToView(view);  // rebind _hScintilla to the activated view

        // Every document brings its own delimiters and its own selection
        if (columnMode && !loadDelimitersForScan()) return false;
        m_selectionScope.clear();

        if (!handleReplaceAllButton(RunScope::Docs)) return false; // aborted via Stop/Error
        grandTotalReplace += m_lastTotalReplaceCount;

        // Accumulate the per-list-entry counters from the UI
        for (size_t j = 0; j < replaceListData.size(); ++j) {
            int f = (replaceListData[j].findCount > -1) ? replaceListData[j].findCount : 0;
            int r = (replaceListData[j].replaceCount > -1) ? replaceListData[j].replaceCount : 0;
            listFindTotals[j] += f;
            listReplaceTotals[j] += r;
        }
        resetCountColumns();
        return true;
        };

    for (const DocScope::Tab& tab : scope.tabs) {
        if (!processOneDoc(tab.view, tab.index)) break;   // aborted via Stop/Error
    }

    discardDelimiterSnapshot();
    cycle.restore();

    // Write back only the enabled entries that search; an empty Find is an init entry
    for (size_t j = 0; j < replaceListData.size(); ++j) {
        if (!replaceListData[j].isEnabled || replaceListData[j].findText.empty()) continue;
        updateCountColumns(j, listFindTotals[j], listReplaceTotals[j]);
    }
    refreshUIListView();

    // Show summary: total replacements across all documents. When the
    // scope excluded documents, append how many were searched vs. excluded.
    std::wstring docsSummary = LM.get(L"status_replace_in_docs_summary",
        { StringUtils::formatNumber(grandTotalReplace) });
    if (scope.excluded() > 0)
        docsSummary += LM.get(L"status_docs_filtered",
            { StringUtils::formatNumber(docsSearched), StringUtils::formatNumber(scope.excluded()) });
    if (!_runStopReason.empty())
        docsSummary += L" - " + _runStopReason;
    showRunStatus(docsSummary, _runStopReason.empty() ? MessageStatus::Success : MessageStatus::Error);
}

// One-pass Replace All: single sweep, the nearest match of any enabled
// entry wins (tie: upper entry), the pass continues after the inserted
// text - the Replace button semantics run in a loop.
bool MultiReplace::onePassReplaceAll(const SearchContext& startCtx, Sci_Position fixedStart, int& totalReplaceCount)
{
    // --- Replace at matches ---
    const bool useMatchList = IsDlgButtonChecked(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX) == BST_CHECKED;
    std::vector<NumberRanges::Range> matchRanges;
    if (useMatchList) {
        std::wstring matchData = getTextFromDialogItem(_hSelf, IDC_REPLACE_HIT_EDIT);
        if (matchData.empty()) {
            showStatusMessage(LM.get(L"status_missing_match_selection"), MessageStatus::Error);
            return false;
        }
        matchRanges = parseNumberRanges(matchData, NumberRanges::noLimit, LM.get(L"status_invalid_range_in_match_data"));
        if (matchRanges.empty()) return false;
    }

    // Compile formula entries up front like replaceAll: a syntax error
    // aborts before any edit. Empty finds ran in preprocess.
    for (size_t i = 0; i < replaceListData.size(); ++i) {
        const ReplaceItemData& item = replaceListData[i];
        if (!item.isEnabled || !item.formulaSupport || item.findText.empty()) continue;
        auto* engine = getActiveEngine();
        if (!engine) return false;
        _currentRuleIndex = i;
        const bool compileOk = engine->compile(Encoding::wstringToUtf8(item.replaceText), i);
        _currentRuleIndex = SIZE_MAX;
        if (!compileOk) return false;
    }

    SearchContext ctx = startCtx;
    ctx.cachedCodepage = getCurrentDocCodePage();
    ctx.retrieveFoundText = false;
    ctx.highlightMatch = false;

    const size_t n = replaceListData.size();
    std::vector<int> findTotals(n, 0);
    std::vector<int> replTotals(n, 0);
    std::vector<int> lineFind(n, 0);
    std::vector<int> prevLine(n, -1);

    std::vector<OnePassEntry> entries(n);
    for (size_t i = 0; i < n; ++i) {
        const ReplaceItemData& item = replaceListData[i];
        OnePassEntry& e = entries[i];
        e.active = item.isEnabled && !item.findText.empty();   // empty finds ran in preprocess
        if (!e.active) continue;
        e.findText = convertAndExtendW(item.findText, item.extended);
        e.flags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex, /*dotMatchesNL=*/false, /*isReplaceAll=*/true)
            | static_cast<int>(SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART);
        e.regex = item.regex;
        e.wholeWord = item.wholeWord;
    }

    // the walk's view of the editor
    auto prepare = [&](const std::string& pattern, int flags) {
        ctx.findText = pattern;
        ctx.searchFlags = flags;
        ctx.retrieveFoundText = false;
        send(SCI_SETSEARCHFLAGS, flags);
    };
    OnePassDoc doc;
    doc.search = [&](const std::string& pattern, int flags, Sci_Position from) {
        prepare(pattern, flags);
        _searchRefused = false;
        const SearchResult r = performSearchForward(ctx, from);
        // length -1: the engine refused, so the entry must not be treated as having no hits left
        return OnePassHit{ static_cast<Sci_Position>(r.pos), (r.pos < 0 && _searchRefused) ? -1 : static_cast<Sci_Position>(r.length) };
    };
    doc.searchRange = [&](const std::string& pattern, int flags, Sci_Position from, Sci_Position to) {
        prepare(pattern, flags);
        SelectionRange range;
        range.start = from;
        range.end = to;
        const SearchResult r = performSingleSearch(ctx, range);
        return OnePassHit{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length) };
    };
    doc.charAt = [&](Sci_Position pos) { return static_cast<int>(send(SCI_GETCHARAT, pos, 0)) & 0xFF; };
    doc.positionAfter = [&](Sci_Position pos) { return static_cast<Sci_Position>(send(SCI_POSITIONAFTER, pos, 0)); };
    doc.lineCount = [&]() { return static_cast<Sci_Position>(send(SCI_GETLINECOUNT, 0, 0)); };
    doc.length = [&]() { return static_cast<Sci_Position>(ctx.docLength); };
    doc.utf8 = ctx.cachedCodepage == SC_CP_UTF8;

    const OnePassHits::Scope scope = (ctx.isColumnMode && columnDelimiterData.isValid()) ? OnePassHits::Scope::Column
        : ctx.isSelectionMode ? OnePassHits::Scope::Selection : OnePassHits::Scope::Full;
    OnePassHits hits(doc, std::move(entries), scope);

    _bulkReplaceInProgress = true;

    bool replaceSuccess = true;
    Sci_Position pos = fixedStart;

    while (replaceSuccess) {
        const Sci_Position liveLen = send(SCI_GETLENGTH, 0, 0);
        if (liveLen != ctx.docLength) {
            hits.reset(); // external edit: nothing remembered is trustworthy
            ctx.docLength = liveLen;
        }
        size_t w = SIZE_MAX;
        const OnePassHit hit = hits.next(pos, w);
        if (hit.pos < 0 || w >= n) break;

        ++findTotals[w];
        const int hitLine = static_cast<int>(send(SCI_LINEFROMPOSITION, hit.pos, 0));
        if (hitLine != prevLine[w]) { lineFind[w] = 0; prevLine[w] = hitLine; }
        ++lineFind[w];
        const bool replaceThisHit = !useMatchList || NumberRanges::contains(matchRanges, findTotals[w]);

        if (replaceThisHit) {
            const ReplaceItemData& item = replaceListData[w];
            prepare(hits.entry(w).findText, hits.entry(w).flags);   // replaceOne verifies the hit with the entry's own search
            ctx.retrieveFoundText = item.formulaSupport;
            hits.beforeReplace(hit);

            SelectionInfo matchSel{ hit.pos, hit.pos + hit.len, hit.len };
            SearchResult verify;
            Sci_Position newPos = -1;
            const Sci_Position lenBefore = ctx.docLength;
            const ReplaceOutcome outcome = replaceOne(item, matchSel, verify, newPos, w, ctx, findTotals[w], lineFind[w], hits.verifyFrom(w, hit.pos));

            // the walk continues right after the hit; a hit that was not replaced is
            // barred for its entry, so an empty one cannot be found twice
            if (outcome == ReplaceOutcome::Replaced) {
                ++replTotals[w];
                ++totalReplaceCount;
                ctx.docLength = send(SCI_GETLENGTH, 0, 0);
                const Sci_Position delta = ctx.docLength - lenBefore;
                hits.afterReplace(w, hit, delta);
                pos = hit.pos + hit.len + delta;
            }
            else if (outcome == ReplaceOutcome::NotReplaced) {
                hits.afterSkip(w, hit);          // verification mismatch or engine skip()
                pos = hit.pos + hit.len;
            }
            else {
                replaceSuccess = false;          // engine error / debug stop: abort run
            }
        }
        else {
            hits.afterSkip(w, hit);              // not in match list: count and move on
            pos = hit.pos + hit.len;
        }

        updateCountColumns(w, findTotals[w], replTotals[w]); // absolute totals override replaceOne's per-hit values
    }

    _bulkReplaceInProgress = false;
    return replaceSuccess;
}

// Run-scoped state, once per click: "Run to End", "Skip all errors" and a stop reason hold for every document of the run
void MultiReplace::startReplaceRun()
{
    _debugSkipForRun = false;
    _runStopReason.clear();
    _listWalk.clear();   // the run changes the text the walk remembers
    if (auto* engine = getActiveEngine()) {
        engine->beginRun();
    }
}

// A stop no dialog reported: the status line says why, the summary of a run over several documents ends with it
void MultiReplace::noteRunStop(const std::wstring& reason)
{
    _runStopReason = reason;
    showStatusMessage(reason, MessageStatus::Error);
}

// The engine's end-of-run summary joins the status line; after "Skip all errors" its notice follows
void MultiReplace::showRunStatus(std::wstring message, MessageStatus status)
{
    std::wstring notice;
    if (auto* engine = getActiveEngine()) {
        const std::wstring summary = engine->endRunSummary();
        if (!summary.empty()) message += L" " + summary;
        notice = engine->endRunSkipAllNoticeText();
    }
    showStatusMessage(message, status);
    if (!notice.empty()) {
        MessageBox(nppData._nppHandle, notice.c_str(),
            LM.get(L"msgbox_title_recoverable_errors_skipped_notice").c_str(),
            MB_OK | MB_ICONINFORMATION | MB_SETFOREGROUND);
    }
}

bool MultiReplace::handleReplaceAllButton(RunScope scope, const std::filesystem::path* explicitPath) {

    m_lastTotalReplaceCount = 0;

    if (!validateDelimiterData()) {
        return false;
    }

    // A run over several documents starts once, before its first document; each document starts fresh
    if (scope == RunScope::Editor) startReplaceRun();
    if (auto* engine = getActiveEngine()) {
        engine->beginDocument();
    }

    // Selection mode with no selection: different behavior for single-doc vs. multi-doc.
    // Use hasAnyNonEmptySelection() so rectangular selections (where some
    // sub-selections can legitimately be zero-length) are handled correctly.
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED &&
        !hasAnyNonEmptySelection() && !hasSelectionScope())
    {
        if (scope == RunScope::Docs) {
            return true;  // Multi-doc mode: skip to next document silently
        }
        else {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return false; // Single-doc mode: show error
        }
    }

    updateSelectionScope();

    // Selection mode requires valid scope
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && m_selectionScope.empty()) {
        showStatusMessage(LM.get(L"status_select_area_first"), MessageStatus::Error, true);
        return false;
    }

    // First check if the document is read-only
    LRESULT isReadOnly = send(SCI_GETREADONLY, 0, 0);
    if (isReadOnly) {
        if (scope == RunScope::Docs) {
            return true;  // Multi-doc mode: skip read-only document silently
        }
        showStatusMessage(LM.get(L"status_cannot_replace_read_only"), MessageStatus::Error);
        return false;
    }

    // Engine is created lazily by getActiveEngine() on first execute().

    // Read Filename and Path for the formula engine
    updateFilePathCache(explicitPath);

    int totalReplaceCount = 0;
    bool replaceSuccess = true;
    bool usedOnePass = false;

    // The start is fixed once per run, so every list entry begins at the same place
    const bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);
    // Only the editor starts at the cursor; runs over several documents cover them whole, as in Notepad++
    const bool allFromCursor = (scope == RunScope::Editor) && allFromCursorEnabled;

    SearchContext startCtx{};
    startCtx.docLength = send(SCI_GETLENGTH, 0, 0);
    startCtx.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
    startCtx.isSelectionMode = (scope != RunScope::Files) && (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    startCtx.useStoredSelections = startCtx.isSelectionMode;
    startCtx.retrieveFoundText = false;
    startCtx.highlightMatch = false;

    const Sci_Position fixedStart = computeAllStartPos(startCtx, wrapAroundEnabled, allFromCursor);

    if (useListEnabled)
    {
        // Check if the replaceListData is empty and warn the user if so
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return false;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return false;
        }

        // Check status for initial call if stopped by DEBUG, don't highlight entry
        if (!preProcessListForReplace(/*highlightEntry=*/false)) {
            return false;
        }

        {
            // Suppress modification notifications during bulk replace to avoid
            // per-edit re-lexing and folding overhead.
            const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
            send(SCI_SETMODEVENTMASK, 0, 0);

            ScopedUndoAction undo(*this);

            usedOnePass = (_activeTabIndex >= 0 &&
                _activeTabIndex < static_cast<int>(_tabs.size()) &&
                _tabs[_activeTabIndex]->onePass);

            if (usedOnePass)
            {
                replaceSuccess = onePassReplaceAll(startCtx, fixedStart, totalReplaceCount);
                refreshUIListView();
            }
            else
                for (size_t i = 0; i < replaceListData.size(); ++i)
                {
                    if (replaceListData[i].isEnabled)
                    {
                        int findCount = 0;
                        int replaceCount = 0;

                        // Call replaceAll and break out if there is an error or a Debug Stop
                        replaceSuccess = replaceAll(replaceListData[i], findCount, replaceCount, fixedStart, i, scope);

                        // Refresh ListView to show updated statistics
                        refreshUIListView();

                        // Accumulate total replacements
                        totalReplaceCount += replaceCount;

                        if (!replaceSuccess) {
                            break;
                        }
                    }
                }

            send(SCI_SETMODEVENTMASK, savedEventMask, 0);
            ensureModEventMask();   // the first marks of the run ask for deletions beforehand
            _delimiterPositionsStale = true;
        }

    }
    else
    {
        ReplaceItemData itemData;
        itemData.findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        itemData.replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);
        itemData.wholeWord = (IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED);
        itemData.matchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);
        itemData.formulaSupport = (IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED);
        itemData.regex = (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED);
        itemData.extended = (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);

        // A run over several documents records the history once, not per document
        if (scope == RunScope::Editor) {
            addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), itemData.findText);
            addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), itemData.replaceText);
        }

        {
            const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
            send(SCI_SETMODEVENTMASK, 0, 0);

            ScopedUndoAction undo(*this);
            int findCount = 0;
            replaceSuccess = replaceAll(itemData, findCount, totalReplaceCount, fixedStart, SIZE_MAX, scope);

            send(SCI_SETMODEVENTMASK, savedEventMask, 0);
            ensureModEventMask();
            _delimiterPositionsStale = true;
        }

    }

    // If debug window is still open after all matches, wait for user to close it
    WaitForDebugWindowClose();

    if (!m_selectionScope.empty() && totalReplaceCount > 0) {
        if (m_selectionScope.size() == 1) {
            send(SCI_SETSEL, m_selectionScope[0].start, m_selectionScope[0].end);
        }
        else {
            send(SCI_SETSELECTION, m_selectionScope[0].end, m_selectionScope[0].start);
            for (size_t i = 1; i < m_selectionScope.size(); ++i) {
                send(SCI_ADDSELECTION, m_selectionScope[i].end, m_selectionScope[i].start);
            }
        }
    }
    releaseSelectionScope();

    // Store count for callers that need accumulated totals (e.g. replaceAllInOpenedDocs)
    m_lastTotalReplaceCount = totalReplaceCount;

    // Status message: replacement count plus the engine's end-of-run summary
    if (replaceSuccess && scope == RunScope::Editor) {
        showRunStatus(LM.get(usedOnePass
            ? L"status_occurrences_replaced_one_pass"
            : L"status_occurrences_replaced",
            { std::to_wstring(totalReplaceCount) }), MessageStatus::Success);
    }

    return replaceSuccess;

}

void MultiReplace::handleReplaceButton() {

    if (!validateDelimiterData()) {
        return;
    }

    startReplaceRun();
    if (auto* engine = getActiveEngine()) {
        engine->beginDocument();
    }

    // Safety: Selection mode with no selection and no stored scope -> do nothing.
    // hasAnyNonEmptySelection() covers rectangular selections whose first
    // sub-selection may be zero-length (Scintilla quirk for column mode).
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) {
        if (!hasAnyNonEmptySelection() && !hasSelectionScope()) {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return;
        }
    }

    updateSelectionScope();

    // First check if the document is read-only
    LRESULT isReadOnly = send(SCI_GETREADONLY, 0, 0);
    if (isReadOnly) {
        showStatusMessage(LM.getW(L"status_cannot_replace_read_only"), MessageStatus::Error);
        return;
    }

    // Engine is created lazily by getActiveEngine() on first execute().

    // Read Filename and Path for the formula engine
    updateFilePathCache();

    bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);

    SearchResult searchResult;
    searchResult.pos = -1;
    searchResult.length = 0;
    searchResult.foundText = "";

    // The Selection scope starts at its first range, otherwise the current selection counts
    const SelectionInfo selection = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED)
        ? getSelectionInfo(false) : getCurrentSelectionInfo();
    Sci_Position newPos = (selection.length > 0) ? selection.startPos : send(SCI_GETCURRENTPOS, 0, 0);

    size_t matchIndex = std::numeric_limits<size_t>::max();

    SearchContext context;
    context.docLength = send(SCI_GETLENGTH, 0, 0);
    context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
    context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    context.useStoredSelections = context.isSelectionMode;
    context.retrieveFoundText = true;
    context.highlightMatch = true;

    if (useListEnabled) {
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }

        // Check status of initial if stopped by DEBUG, highlight entry
        if (!preProcessListForReplace(/*highlightEntry=*/true)) {
            return;
        }

        bool wasReplaced = false;  // Detection for eplacements
        for (size_t i = 0; i < replaceListData.size(); ++i) {
            if (replaceListData[i].isEnabled) {
                context.findText = convertAndExtendW(replaceListData[i].findText, replaceListData[i].extended);
                context.searchFlags = buildSearchFlags(replaceListData[i].wholeWord,
                    replaceListData[i].matchCase,
                    replaceListData[i].regex,
                    /*dotMatchesNL=*/false,
                    /*isReplaceAll=*/true);

                // Set search flags before calling replaceOne
                send(SCI_SETSEARCHFLAGS, context.searchFlags);

                const ReplaceOutcome outcome = replaceOne(replaceListData[i], selection, searchResult, newPos, i, context);
                if (outcome == ReplaceOutcome::FormulaFailed) {
                    WaitForDebugWindowClose(true);   // the click ends here
                    return;
                }
                wasReplaced = (outcome == ReplaceOutcome::Replaced);
                if (wasReplaced) {
                    context.docLength = send(SCI_GETLENGTH); // Update after replacement changed document size
                    refreshUIListView(); // Refresh the ListView to show updated statistic
                    break;
                }
            }
        }

        if (!(wasReplaced && stayAfterReplaceEnabled)) {
            searchResult = performListSearchForward(replaceListData, newPos, matchIndex, context);

            if (searchResult.pos < 0 && wrapAroundEnabled) {
                searchResult = performListSearchForward(replaceListData, 0, matchIndex, context);
            }
        }

        // Build and show message based on results
        if (wasReplaced) {
            if (stayAfterReplaceEnabled) {
                refreshUIListView();
                showStatusMessage(LM.get(L"status_replace_one"), MessageStatus::Success);
            }
            else if (searchResult.pos >= 0) {
                updateCountColumns(matchIndex, 1);
                refreshUIListView();
                showStatusMessage(LM.get(L"status_replace_one_next_found"), MessageStatus::Info);
            }
            else {
                showStatusMessage(LM.get(L"status_replace_one_none_left"), MessageStatus::Info);
            }
        }

        else {
            if (searchResult.pos < 0) {
                showStatusMessage(LM.get(L"status_no_occurrence_found"), MessageStatus::Error, true);
            }
            else {
                updateCountColumns(matchIndex, 1);
                refreshUIListView();
                selectListItem(matchIndex);
                showStatusMessage(LM.get(L"status_found_text_not_replaced"), MessageStatus::Info);
            }
        }
    }
    else {
        ReplaceItemData replaceItem;
        replaceItem.findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        replaceItem.replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);
        replaceItem.wholeWord = (IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED);
        replaceItem.matchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);
        replaceItem.formulaSupport = (IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED);
        replaceItem.regex = (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED);
        replaceItem.extended = (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);

        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), replaceItem.findText);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), replaceItem.replaceText);

        context.findText = convertAndExtendW(replaceItem.findText, replaceItem.extended);
        context.searchFlags = buildSearchFlags(replaceItem.wholeWord,
            replaceItem.matchCase,
            replaceItem.regex,
            /*dotMatchesNL=*/false,
            /*isReplaceAll=*/true);

        // Set search flags before performSearchForward/replaceOne (latter calls it too)
        send(SCI_SETSEARCHFLAGS, context.searchFlags);

        const ReplaceOutcome outcome = replaceOne(replaceItem, selection, searchResult, newPos, SIZE_MAX, context);
        if (outcome == ReplaceOutcome::FormulaFailed) {
            WaitForDebugWindowClose(true);   // the click ends here
            return;
        }
        const bool wasReplaced = (outcome == ReplaceOutcome::Replaced);

        if (wasReplaced) {
            context.docLength = send(SCI_GETLENGTH); // Update after replacement changed document size
        }

        if (!(wasReplaced && stayAfterReplaceEnabled)) {
            searchResult = performSearchForward(context, newPos);

            if (searchResult.pos < 0 && wrapAroundEnabled) {
                searchResult = performSearchForward(context, 0);
            }
        }

        if (wasReplaced) {
            if (stayAfterReplaceEnabled) {
                showStatusMessage(LM.get(L"status_replace_one"), MessageStatus::Success);
            }
            else if (searchResult.pos >= 0) {
                showStatusMessage(LM.get(L"status_replace_one_next_found"), MessageStatus::Success);
            }
            else {
                showStatusMessage(LM.get(L"status_replace_one_none_left"), MessageStatus::Info);
            }
        }
        else {
            if (searchResult.pos < 0) {
                showStatusMessage(LM.get(L"status_no_occurrence_found"), MessageStatus::Error, true);
            }
            else {
                showStatusMessage(LM.get(L"status_found_text_not_replaced"), MessageStatus::Info);
            }
        }
    }

    // If debug window is still open after single replace, close it automatically
    WaitForDebugWindowClose(true);
}

// Tells the engine which replace step follows, so it escapes its output for it
static MultiReplaceEngine::ReplaceMode replaceModeOf(const ReplaceItemData& item)
{
    if (item.regex) return MultiReplaceEngine::ReplaceMode::Regex;
    return item.extended ? MultiReplaceEngine::ReplaceMode::Extended : MultiReplaceEngine::ReplaceMode::Normal;
}

MultiReplace::ReplaceOutcome MultiReplace::replaceOne(const ReplaceItemData& itemData, const SelectionInfo& selection, SearchResult& searchResult, Sci_Position& newPos, size_t itemIndex, const SearchContext& context, int cnt, int lcnt, Sci_Position verifyFrom)
{
    // Get the document's codepage once at the beginning.
    int documentCodepage = getCurrentDocCodePage();
    setReplaceMarkSource(itemData);

    // The match is confirmed by an independent search with the entry's own flags before anything is
    // written. It starts at the match, except where the caller knows the match is only visible from
    // the position it was searched from (\K, \G and lookbehind in the one-pass walk).
    searchResult = performSearchForward(context, verifyFrom >= 0 ? verifyFrom : selection.startPos);

    // Only proceed if the found match is exactly the same as the initial selection.
    if (searchResult.pos == selection.startPos && searchResult.length == selection.length) {
        bool skipReplace = false;

        if (itemIndex != SIZE_MAX) {
            updateCountColumns(itemIndex, 1);
            selectListItem(itemIndex);
        }

        {
            std::string finalReplaceText; // Will hold the final text in the document's native encoding.
            bool finalReplaceLossy = false;
            bool engineOutputIsRegexSafe = false;

            // --- Formula engine expansion ---
            if (itemData.formulaSupport) {
                auto* engine = getActiveEngine();
                if (!engine) {
                    return ReplaceOutcome::FormulaFailed;
                }

                std::string scriptUtf8 = Encoding::wstringToUtf8(itemData.replaceText);

                MultiReplaceEngine::FormulaVars vars;
                fillFormulaVars(vars, searchResult.pos, searchResult.foundText,
                    cnt, lcnt, context.isColumnMode, documentCodepage);
                vars.RULE = itemIndex;
                if (itemData.regex) {
                    fillCapturesForEngine(vars, documentCodepage);
                }

                _currentRuleIndex = itemIndex;
                _currentMatchPos = searchResult.pos;
                _currentMatchLen = searchResult.length;
                MultiReplaceEngine::FormulaResult res = engine->execute(
                    scriptUtf8, vars, replaceModeOf(itemData), documentCodepage);
                _currentRuleIndex = SIZE_MAX;
                _currentMatchPos = -1;
                _currentMatchLen = 0;

                if (!res.success) {
                    return ReplaceOutcome::FormulaFailed;
                }
                skipReplace = res.skip;
                engineOutputIsRegexSafe = res.outputIsRegexSafe;

                // Convert engine result (UTF-8) to the document codepage.
                finalReplaceText = convertReplacementW(
                    Encoding::utf8ToWString(res.output),
                    itemData.extended, documentCodepage, finalReplaceLossy);
            }
            else {
                // Case without variables: convert once using the safe helper.
                finalReplaceText = convertReplacementW(itemData.replaceText, itemData.extended, documentCodepage, finalReplaceLossy);
            }

            // --- Final Replacement Execution ---
            if (!skipReplace) {
                if (finalReplaceLossy) _replaceCodepageLossy = true;
                bool useRegexReplace = itemData.formulaSupport
                    ? engineOutputIsRegexSafe
                    : itemData.regex;
                newPos = useRegexReplace
                    ? performRegexReplace(finalReplaceText, searchResult.pos, searchResult.length)
                    : performReplace(finalReplaceText, searchResult.pos, searchResult.length);

                updateLineDelimiterAfterReplace(searchResult.pos);

                Sci_Position newLen = newPos - searchResult.pos;
                if (context.isSelectionMode) {
                    adjustSelectionScope(searchResult.pos, searchResult.length, newLen);
                    frameSelectionScope();  // the replacement stays inside the frame
                }

                // Only skip advancing when we deleted a non-empty match:
                if (searchResult.length == 0 || newPos != searchResult.pos) {
                    newPos = ensureForwardProgress(newPos, searchResult);
                }

                send(SCI_SETSEL, newPos, newPos);
                if (itemIndex != SIZE_MAX) {
                    updateCountColumns(itemIndex, -2, 1);
                }
                return ReplaceOutcome::Replaced;
            }
        }

        // Replacement was skipped by the engine (skip flag set).
        newPos = ensureForwardProgress(searchResult.pos + searchResult.length, searchResult);
        send(SCI_SETSEL, newPos, newPos);
    }
    return ReplaceOutcome::NotReplaced;
}

bool MultiReplace::replaceAll(const ReplaceItemData& itemData, int& findCount, int& replaceCount, Sci_Position startPos, size_t itemIndex, RunScope scope)
{
    // An empty Find never matches; an init entry already ran in preProcessListForReplace
    if (itemData.findText.empty()) {
        findCount = replaceCount = 0;
        return true;
    }

    // Get the document's codepage once at the beginning.
    const int documentCodepage = getCurrentDocCodePage();
    setReplaceMarkSource(itemData);

    // --- Search bytes MUST match document codepage---
    SearchContext context;
    context.findText = convertAndExtendW(itemData.findText, itemData.extended);
    context.searchFlags = buildSearchFlags(itemData.wholeWord, itemData.matchCase, itemData.regex,
        /*dotMatchesNL=*/false, /*isReplaceAll=*/true);
    context.docLength = send(SCI_GETLENGTH, 0, 0);
    context.cachedCodepage = documentCodepage;
    context.isColumnMode = IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED;
    context.isSelectionMode = (scope != RunScope::Files) && (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    context.useStoredSelections = context.isSelectionMode;
    context.retrieveFoundText = itemData.formulaSupport;
    context.highlightMatch = false;

    send(SCI_SETSEARCHFLAGS, context.searchFlags);

    SearchResult searchResult = performSearchForward(context, startPos);

    // --- Replace at matches---
    bool useMatchList = IsDlgButtonChecked(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX) == BST_CHECKED;
    std::vector<NumberRanges::Range> matchRanges;
    if (useMatchList) {
        std::wstring sel = getTextFromDialogItem(_hSelf, IDC_REPLACE_HIT_EDIT);
        if (sel.empty()) {
            showStatusMessage(LM.get(L"status_missing_match_selection"), MessageStatus::Error);
            return false;
        }
        matchRanges = parseNumberRanges(sel, NumberRanges::noLimit, LM.get(L"status_invalid_range_in_match_data"));
        if (matchRanges.empty()) return false;
    }

    // --- Prepare replacement text template (only if needed for engine) ---
    std::string luaTemplateUtf8;
    MultiReplaceEngine::IFormulaEngine* engine = nullptr;
    if (itemData.formulaSupport) {
        luaTemplateUtf8 = Encoding::wstringToUtf8(itemData.replaceText);
        engine = getActiveEngine();
        if (!engine) {
            return false;
        }
        _currentRuleIndex = itemIndex;
        const bool compileOk = engine->compile(luaTemplateUtf8, itemIndex);
        _currentRuleIndex = SIZE_MAX;
        if (!compileOk) {
            return false;
        }
    }

    std::string fixedReplace;
    bool fixedReplaceLossy = false;
    if (!itemData.formulaSupport) {
        fixedReplace = convertReplacementW(itemData.replaceText, itemData.extended, documentCodepage, fixedReplaceLossy);
    }

    int prevLineIdx = -1;
    int lineFindCount = 0;

    // --- Main replacement loop ---
    while (searchResult.pos >= 0)
    {
        bool skipReplace = false;
        ++findCount;
        if (itemIndex != SIZE_MAX) updateCountColumns(itemIndex, findCount);

        const bool replaceThisHit =
            !useMatchList || NumberRanges::contains(matchRanges, findCount);

        Sci_Position nextPos; // declared before both branches use it

        {
            std::string finalReplaceText; // Will hold the final text in the document's native encoding.
            bool finalReplaceLossy = false;
            bool engineOutputIsRegexSafe = false;

            // --- Formula engine expansion ---
            if (itemData.formulaSupport) {
                // Track line position for LCNT (also for skipped hits, to keep count correct)
                int currentLineIndex = static_cast<int>(send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(searchResult.pos), 0));
                if (currentLineIndex != prevLineIdx) { lineFindCount = 0; prevLineIdx = currentLineIndex; }
                ++lineFindCount;

                // Only run the engine if we actually intend to replace this hit
                if (replaceThisHit) {
                    MultiReplaceEngine::FormulaVars vars;
                    fillFormulaVars(vars, searchResult.pos, searchResult.foundText,
                        findCount, lineFindCount, context.isColumnMode, documentCodepage);
                    vars.RULE = itemIndex;
                    if (itemData.regex) {
                        fillCapturesForEngine(vars, documentCodepage);
                    }

                    _currentRuleIndex = itemIndex;
                    _currentMatchPos = searchResult.pos;
                    _currentMatchLen = searchResult.length;
                    MultiReplaceEngine::FormulaResult res = engine->execute(
                        luaTemplateUtf8, vars, replaceModeOf(itemData), documentCodepage);
                    _currentRuleIndex = SIZE_MAX;
                    _currentMatchPos = -1;
                    _currentMatchLen = 0;

                    if (!res.success) {
                        return false;
                    }
                    skipReplace = res.skip;
                    engineOutputIsRegexSafe = res.outputIsRegexSafe;

                    if (!skipReplace) {
                        finalReplaceText = convertReplacementW(
                            Encoding::utf8ToWString(res.output),
                            itemData.extended, documentCodepage, finalReplaceLossy);
                    }
                }
            }

            if (replaceThisHit && !skipReplace) {
                if (itemData.formulaSupport ? finalReplaceLossy : fixedReplaceLossy) _replaceCodepageLossy = true;
                if (!itemData.formulaSupport) {
                    nextPos = itemData.regex
                        ? performRegexReplace(fixedReplace, searchResult.pos, searchResult.length)
                        : performReplace(fixedReplace, searchResult.pos, searchResult.length);
                }
                else {
                    nextPos = engineOutputIsRegexSafe
                        ? performRegexReplace(finalReplaceText, searchResult.pos, searchResult.length)
                        : performReplace(finalReplaceText, searchResult.pos, searchResult.length);
                }

                updateLineDelimiterAfterReplace(searchResult.pos);

                Sci_Position newLen = nextPos - searchResult.pos;
                if (context.isSelectionMode) {
                    adjustSelectionScope(searchResult.pos, searchResult.length, newLen);
                }

                ++replaceCount;
                if (itemIndex != SIZE_MAX) updateCountColumns(itemIndex, -1, replaceCount);
                context.docLength = send(SCI_GETLENGTH); // Update doc length after modification.
            }
            else {
                nextPos = searchResult.pos + searchResult.length;
            }
            // Only skip advancing when we deleted a non-empty match:
            if (searchResult.length == 0 || nextPos != searchResult.pos) {
                nextPos = ensureForwardProgress(nextPos, searchResult);
            }
            searchResult = performSearchForward(context, nextPos);
        }
    }
    return true;
}

Sci_Position MultiReplace::performReplace(const std::string& replaceTextUtf8, Sci_Position pos, Sci_Position length)
{
    ScopedUndoAction undo(*this);   // with the step that brings the marks back
    send(SCI_SETTARGETRANGE, pos, pos + length);
    const bool marked = replaceMarksApply();
    if (marked) m_replaceMarks.beforeReplace(docSend(), pos, length);

    m_ownReplace = true;  // the panel keeps the scope frame and the replacement marks itself, see processScopeFrameEdit
    sptr_t replacedLen = send(
        SCI_REPLACETARGET,
        replaceTextUtf8.size(),
        reinterpret_cast<sptr_t>(replaceTextUtf8.c_str())
    );
    m_ownReplace = false;

    if (marked) markReplacement(static_cast<Sci_Position>(replacedLen));
    return pos + static_cast<Sci_Position>(replacedLen);
}

Sci_Position MultiReplace::performRegexReplace(const std::string& replaceTextUtf8, Sci_Position pos, Sci_Position length)
{
    ScopedUndoAction undo(*this);   // with the step that brings the marks back
    send(SCI_SETTARGETRANGE, pos, pos + length);
    const bool marked = replaceMarksApply();
    if (marked) m_replaceMarks.beforeReplace(docSend(), pos, length);

    m_ownReplace = true;
    sptr_t replacedLen = send(
        SCI_REPLACETARGETRE,
        static_cast<WPARAM>(-1),
        reinterpret_cast<sptr_t>(replaceTextUtf8.c_str())
    );
    m_ownReplace = false;

    if (marked) markReplacement(static_cast<Sci_Position>(replacedLen));
    return pos + static_cast<Sci_Position>(replacedLen);
}

// Keep lineDelimiterPositions in sync after a replace so CSV-mode
// searches don't loop on stale column boundaries.
void MultiReplace::updateLineDelimiterAfterReplace(Sci_Position pos)
{
    if (lineDelimiterPositions.empty()) return;
    if (!columnDelimiterData.isValid()) return;

    // Line count changed (newline added/removed, or replace spanned a
    // line boundary) -> full rebuild. findAllDelimitersInDocument now
    // also invalidates the numcol/txtcol caches.
    const size_t lineCount = static_cast<size_t>(send(SCI_GETLINECOUNT, 0, 0));
    if (lineCount != lineDelimiterPositions.size()) {
        findAllDelimitersInDocument();
        return;
    }

    const Sci_Position modifiedLine = send(SCI_LINEFROMPOSITION, pos, 0);
    findDelimitersInLine(modifiedLine);
    // The just-modified line could be the one we cached; drop it so
    // the next numcol/txtcol call re-extracts from the updated bytes.
    _csvRowCacheLine = -1;
    // If the header line itself was modified, the name->index map is
    // stale too; force a rebuild on the next by-name lookup.
    if (modifiedLine == 0) {
        _csvHeaderMap.clear();
        _csvHeaderMapBuilt = false;
    }
}

bool MultiReplace::preProcessListForReplace(bool highlight) {
    if (!replaceListData.empty()) {
        for (size_t i = 0; i < replaceListData.size(); ++i) {
            if (replaceListData[i].isEnabled && replaceListData[i].formulaSupport) {
                if (replaceListData[i].findText.empty()) {
                    if (highlight) {
                        selectListItem(i);  // Highlight the list entry
                    }
                    std::string localReplaceTextUtf8 = Encoding::wstringToUtf8(replaceListData[i].replaceText);

                    // Pre-compile the script once via the active engine.
                    auto* engine = getActiveEngine();
                    if (!engine) {
                        return false;
                    }
                    _currentRuleIndex = i;
                    if (!engine->compile(localReplaceTextUtf8, i)) {
                        _currentRuleIndex = SIZE_MAX;
                        return false;
                    }

                    // No regex captures in this path (empty findText).
                    // Only file-level vars matter; everything else stays default.
                    MultiReplaceEngine::FormulaVars vars;
                    if (!cachedFilePath.empty() &&
                        (cachedFilePath.find('\\') != std::string::npos ||
                            cachedFilePath.find('/') != std::string::npos)) {
                        vars.FPATH = cachedFilePath;
                    }
                    vars.FNAME = cachedFileName;
                    vars.RULE = i;

                    MultiReplaceEngine::FormulaResult res = engine->execute(
                        localReplaceTextUtf8, vars, replaceModeOf(replaceListData[i]), -1);
                    _currentRuleIndex = SIZE_MAX;
                    if (!res.success) {
                        return false;
                    }
                }
            }
        }
    }
    return true;
}

SelectionInfo MultiReplace::getSelectionInfo(bool isBackward) {
    // Get the number of selections
    LRESULT selectionCount = send(SCI_GETSELECTIONS, 0, 0);
    Sci_Position selectedStart = 0;
    Sci_Position correspondingEnd = 0;
    std::vector<SelectionRange> selections; // Store all selections for sorting

    // Only selected text counts: a block is empty on its short lines, an added caret is empty too
    for (LRESULT i = 0; i < selectionCount; ++i) {
        SelectionRange range;
        range.start = send(SCI_GETSELECTIONNSTART, i, 0);
        range.end = send(SCI_GETSELECTIONNEND, i, 0);
        if (range.end > range.start) selections.push_back(range);
    }

    if (!selections.empty()) {
        // Sort selections based on direction
        if (isBackward) {
            std::sort(selections.begin(), selections.end(), [](const SelectionRange& a, const SelectionRange& b) {
                return a.start > b.start;
                });
        }
        else {
            std::sort(selections.begin(), selections.end(), [](const SelectionRange& a, const SelectionRange& b) {
                return a.start < b.start;
                });
        }

        // Set the start and end based on the sorted selection
        selectedStart = selections[0].start;
        correspondingEnd = selections[0].end;
    }
    else {
        // No selection case: use current cursor position
        selectedStart = send(SCI_GETCURRENTPOS, 0, 0);
        correspondingEnd = selectedStart;
    }

    // Calculate the selection length
    Sci_Position selectionLength = correspondingEnd - selectedStart;
    return SelectionInfo{ selectedStart, correspondingEnd, selectionLength };
}

SelectionInfo MultiReplace::getCurrentSelectionInfo() {
    // The selection Notepad++ works from: the main one of several, a block as a whole
    const Sci_Position start = static_cast<Sci_Position>(send(SCI_GETSELECTIONSTART, 0, 0));
    const Sci_Position end = static_cast<Sci_Position>(send(SCI_GETSELECTIONEND, 0, 0));
    return SelectionInfo{ start, end, end - start };
}

bool MultiReplace::hasAnyNonEmptySelection() {
    // Iterates ALL Scintilla sub-selections: a rectangular selection
    // exposes one sub-selection per covered line, some zero-length
    // when a line is shorter than the rect width. Probing only
    // sub-selection 0 misses that case.
    const LRESULT count = send(SCI_GETSELECTIONS, 0, 0);
    for (LRESULT i = 0; i < count; ++i) {
        const Sci_Position s = send(SCI_GETSELECTIONNSTART, i, 0);
        const Sci_Position e = send(SCI_GETSELECTIONNEND, i, 0);
        if (s != e) return true;
    }
    return false;
}

bool MultiReplace::hasAnySelectedEntry() const {
    // Any row with its Select checkbox ticked. Used to distinguish
    // "nothing to run" (user action can't do anything) from
    // "search completed with zero matches" in action handlers.
    for (const auto& item : replaceListData) {
        if (item.isEnabled) return true;
    }
    return false;
}

Sci_Position MultiReplace::computeAllStartPos(const SearchContext& context, bool wrapEnabled, bool fromCursorEnabled)
{
    if (context.isSelectionMode) {
        if (context.useStoredSelections && !m_selectionScope.empty()) {
            return static_cast<Sci_Position>(m_selectionScope.front().start);
        }
        SelectionInfo selInfo = getSelectionInfo(false);
        return selInfo.startPos;
    }
    // A run from the cursor includes selected text: it begins at the selection start
    return wrapEnabled ? 0 : (fromCursorEnabled ? getCurrentSelectionInfo().startPos : 0);
}

#pragma endregion

#pragma region Lua Engine

std::string MultiReplace::escapeForRegex(const std::string& input) {
    std::string escaped;
    escaped.reserve(input.size());
    for (char c : input) {
        switch (c) {
        case '\\': case '$': case '(': case ')': case '?': case ':':
            escaped.push_back('\\');
            escaped.push_back(c);
            break;
        default:
            escaped.push_back(c);
        }
    }
    return escaped;
}

// ---------------------------------------------------------------------
// IFormulaEngineHost implementation
// ---------------------------------------------------------------------
// Overrides forward to existing MR helpers; engines call these via their
// IFormulaEngine pointer.

int MultiReplace::showDebugWindow(const std::string& message)
{
    // The run goes on only where it left the document
    const WaitPoint before = waitPoint();
    const int response = ShowDebugWindow(message);
    if (response == 3 || response == -1 || waitPoint() == before) return response;
    noteRunStop(LM.get(L"status_debug_document_changed"));
    return 3;
}

MultiReplace::WaitPoint MultiReplace::waitPoint()
{
    WaitPoint point;
    point.doc = send(SCI_GETDOCPOINTER, 0, 0);
    point.length = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    const Sci_Position end = _currentMatchPos + _currentMatchLen;
    if (_currentMatchPos >= 0 && _currentMatchLen > 0 && end <= point.length) {
        std::vector<char> buffer(static_cast<size_t>(_currentMatchLen) + 1, '\0');
        Sci_TextRangeFull range;
        range.chrg.cpMin = _currentMatchPos;
        range.chrg.cpMax = end;
        range.lpstrText = buffer.data();
        send(SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&range));
        point.match.assign(buffer.data(), static_cast<size_t>(_currentMatchLen));
    }
    return point;
}

void MultiReplace::refreshUiListView()
{
    refreshUIListView();
}

std::wstring MultiReplace::formulaErrorText(const std::wstring& listKey,
    const std::wstring& fieldsKey, std::vector<std::wstring> args) const
{
    if (_currentRuleIndex == SIZE_MAX) return LM.get(fieldsKey, args);
    args.insert(args.begin(), std::to_wstring(_currentRuleIndex + 1));
    return LM.get(listKey, args);
}

void MultiReplace::showErrorMessage(
    MultiReplaceEngine::IFormulaEngineHost::ErrorCategory category,
    const std::string& engineName,
    const std::string& details)
{
    using EC = MultiReplaceEngine::IFormulaEngineHost::ErrorCategory;

    const std::wstring engineW = Encoding::utf8ToWString(engineName);
    const std::wstring detailsW = Encoding::utf8ToWString(details);

    // Jump to the offending rule so the user sees the row the message names
    focusListRow(_currentRuleIndex);

    std::wstring body;
    std::wstring title;
    if (category == EC::CompileError) {
        body = formulaErrorText(
            L"msgbox_engine_error_body",
            L"msgbox_engine_error_body_no_list",
            { engineW, detailsW });
        title = LM.get(L"msgbox_title_formula_support_syntax_error");
    }
    else {
        // Without a match (init entry) there is no position to name
        body = (_currentMatchPos >= 0)
            ? formulaErrorText(
                L"msgbox_formula_support_execution_error_engine",
                L"msgbox_formula_support_execution_error_engine_no_list",
                { engineW, std::to_wstring(_currentMatchPos), detailsW })
            : formulaErrorText(
                L"msgbox_formula_support_execution_error_engine_no_pos",
                L"msgbox_formula_support_execution_error_engine_no_list_no_pos",
                { engineW, detailsW });
        title = LM.get(L"msgbox_title_formula_support_execution_error");
    }

    // With error dialogs off the status line says why the run stopped, on one line
    if (!_formulaErrorDialogEnabled) {
        for (size_t p = body.find(L"\r\n"); p != std::wstring::npos; p = body.find(L"\r\n", p)) {
            body.replace(p, 2, L" ");
        }
        noteRunStop(body);
        return;
    }

    // The panel waits with the run while the message is open, also when it floats
    InputBlock block(_hSelf);
    MessageBox(nppData._nppHandle, body.c_str(), title.c_str(),
        MB_OK | MB_ICONWARNING | MB_SETFOREGROUND);
}

MultiReplaceEngine::IFormulaEngineHost::RecoverableErrorChoice
MultiReplace::showRecoverableErrorDialog(
    const std::string& engineName,
    const std::string& details)
{
    using Choice = MultiReplaceEngine::IFormulaEngineHost::RecoverableErrorChoice;

    const std::wstring engineW = Encoding::utf8ToWString(engineName);
    const std::wstring detailsW = Encoding::utf8ToWString(details);
    const std::wstring posW = (_currentMatchPos >= 0)
        ? std::to_wstring(_currentMatchPos)
        : L"?";

    // Jump to the offending rule so the user sees the row the dialog names.
    focusListRow(_currentRuleIndex);

    const std::wstring title = LM.get(
        L"msgbox_title_formula_support_execution_error");
    const std::wstring body = formulaErrorText(
        L"msgbox_recoverable_error_body_taskdialog",
        L"msgbox_recoverable_error_body_taskdialog_no_list",
        { engineW, posW, detailsW });

    const std::wstring btnSkipOne = LM.get(L"msgbox_btn_skip_this_match");
    const std::wstring btnSkipAll = LM.get(L"msgbox_btn_skip_all_errors");
    const std::wstring btnStop = LM.get(L"msgbox_btn_stop");

    constexpr int ID_SKIP_ONE = 200;
    constexpr int ID_SKIP_ALL = 201;
    constexpr int ID_STOP = 202;

    TASKDIALOG_BUTTON buttons[] = {
        { ID_SKIP_ONE, btnSkipOne.c_str() },
        { ID_SKIP_ALL, btnSkipAll.c_str() },
        { ID_STOP,     btnStop.c_str()    }
    };

    TASKDIALOGCONFIG tdc = { sizeof(TASKDIALOGCONFIG) };
    tdc.hwndParent = nppData._nppHandle;
    tdc.dwFlags = TDF_ALLOW_DIALOG_CANCELLATION
        | TDF_POSITION_RELATIVE_TO_WINDOW
        | TDF_SIZE_TO_CONTENT;
    tdc.pszWindowTitle = title.c_str();
    tdc.pszContent = body.c_str();
    tdc.pszMainIcon = TD_WARNING_ICON;
    tdc.pButtons = buttons;
    tdc.cButtons = ARRAYSIZE(buttons);
    // ESC and the dialog close button fall through to SkipOne so the user
    // can't accidentally abort a long run by hitting Escape.
    tdc.nDefaultButton = ID_SKIP_ONE;

    // The panel waits with the run while the dialog is open, also when it floats
    InputBlock block(_hSelf);
    int nButtonPressed = 0;
    HRESULT hr = TaskDialogIndirect(&tdc, &nButtonPressed, nullptr, nullptr);

    if (SUCCEEDED(hr)) {
        if (nButtonPressed == ID_SKIP_ALL) return Choice::SkipAll;
        if (nButtonPressed == ID_STOP)     return Choice::Stop;
    }
    return Choice::SkipOne;
}

bool MultiReplace::isFormulaErrorDialogEnabled() const
{
    return _formulaErrorDialogEnabled;
}

bool MultiReplace::isLuaSafeModeEnabled() const
{
    return _luaSafeModeEnabled;
}

bool MultiReplace::isDebugModeEnabled() const
{
    // The user-facing toggle stays active across runs; _debugSkipForRun
    // is the one-shot override set by "Run to End" in the debug window
    // and cleared at the start of the next run.
    return _debugModeEnabled && !_debugSkipForRun;
}

bool MultiReplace::isDebugRunSilenced() const
{
    return _debugSkipForRun;
}

bool MultiReplace::readCurrentRowColumnByIndex(int colIndex1Based,
    std::string& out) const
{
    if (colIndex1Based < 1) return false;
    if (!columnDelimiterData.isValid()) return false;
    if (lineDelimiterPositions.empty()) return false;
    if (_currentMatchPos < 0) return false;

    const LRESULT line = send(SCI_LINEFROMPOSITION,
        static_cast<uptr_t>(_currentMatchPos), 0);

    if (line != _csvRowCacheLine) {
        if (!extractColumnsForLine(line, _csvRowCacheColumns)) {
            _csvRowCacheLine = -1;
            return false;
        }
        _csvRowCacheLine = line;
    }

    const size_t idx = static_cast<size_t>(colIndex1Based - 1);
    if (idx >= _csvRowCacheColumns.size()) return false;

    out = _csvRowCacheColumns[idx];
    return true;
}

bool MultiReplace::readCurrentRowColumnByName(const std::string& headerName,
    std::string& out) const
{
    if (headerName.empty()) return false;
    if (!columnDelimiterData.isValid()) return false;
    if (lineDelimiterPositions.empty()) return false;
    if (_currentMatchPos < 0) return false;

    if (!ensureCsvHeaderMap()) return false;

    auto it = _csvHeaderMap.find(headerName);
    if (it == _csvHeaderMap.end()) return false;

    return readCurrentRowColumnByIndex(it->second, out);
}

// ---------------------------------------------------------------------
// Engine pipeline helpers
// ---------------------------------------------------------------------
// Collect per-match variables into the engine-agnostic FormulaVars.

void MultiReplace::fillFormulaVars(MultiReplaceEngine::FormulaVars& vars,
    Sci_Position matchPos,
    const std::string& foundText,
    int cnt, int lcnt,
    bool isColumnMode,
    int documentCodepage)
{
    const Sci_Position currentLineIndex = static_cast<Sci_Position>(
        send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(matchPos), 0));
    const Sci_Position lineStartPos = static_cast<Sci_Position>(
        send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(currentLineIndex), 0));

    // File-level vars (FPATH/FNAME) - pulled from MR's cached path
    // (set by updateFilePathCache).
    if (!cachedFilePath.empty() &&
        (cachedFilePath.find('\\') != std::string::npos ||
            cachedFilePath.find('/') != std::string::npos)) {
        vars.FPATH = cachedFilePath;
    }
    else {
        vars.FPATH.clear();
    }
    vars.FNAME = cachedFileName;

    if (isColumnMode) {
        ColumnInfo columnInfo = getColumnInfo(matchPos);
        vars.COL = static_cast<int>(columnInfo.startColumnIndex);
    }

    vars.CNT = cnt;
    vars.LCNT = lcnt;
    vars.APOS = matchPos + 1;
    vars.LINE = currentLineIndex + 1;
    vars.LPOS = matchPos - lineStartPos + 1;

    vars.MATCH = foundText;
    if (documentCodepage != SC_CP_UTF8) {
        vars.MATCH = Encoding::wstringToUtf8(
            Encoding::bytesToWString(vars.MATCH, documentCodepage));
    }
}

void MultiReplace::fillCapturesForEngine(MultiReplaceEngine::FormulaVars& vars,
    int documentCodepage)
{
    vars.captures.clear();
    const int docCp = (documentCodepage >= 0)
        ? documentCodepage
        : static_cast<int>(send(SCI_GETCODEPAGE));

    for (int i = 1; i <= MAX_CAP_GROUPS; ++i) {
        sptr_t len = send(SCI_GETTAG, i, 0, true);
        if (len < 0) { break; }

        std::string capVal;
        if (len > 0) {
            if (tagBuffer.size() < static_cast<size_t>(len + 1)) {
                tagBuffer.resize(len + 1);
            }
            tagBuffer[0] = '\0';
            if (send(SCI_GETTAG, i,
                reinterpret_cast<sptr_t>(tagBuffer.data()), false) >= 0) {
                // Explicit length: a capture may contain an embedded NUL.
                capVal.assign(tagBuffer.data(), static_cast<size_t>(len));
                if (docCp != SC_CP_UTF8) {
                    capVal = Encoding::wstringToUtf8(
                        Encoding::bytesToWString(capVal, docCp));
                }
            }
        }
        vars.captures.push_back(std::move(capVal));
    }
}

// Active tab's engine, created on first call; nullptr on failure.
MultiReplaceEngine::IFormulaEngine* MultiReplace::getActiveEngine()
{
    if (_activeTabIndex < 0 ||
        _activeTabIndex >= static_cast<int>(_tabs.size())) {
        return nullptr;
    }

    auto& tab = *_tabs[_activeTabIndex];
    if (!tab.engineInstance) {
        tab.engineInstance = MultiReplaceEngine::EngineFactory::create(
            tab.engine, this);
        if (tab.engineInstance) {
            if (!tab.engineInstance->initialize()) {
                tab.engineInstance.reset();
                return nullptr;
            }
        }
    }
    return tab.engineInstance.get();
}

void MultiReplace::updateFilePathCache(const std::filesystem::path* explicitPath) {
    if (explicitPath) {
        // A specific path was provided (during "Replace in Files"). Use it.
        // Convert reliably to UTF-8 for Lua.
        cachedFilePath = Encoding::wstringToUtf8(explicitPath->wstring());
        cachedFileName = Encoding::wstringToUtf8(explicitPath->filename().wstring());
    }
    else {
        // No specific path was provided. Default to the active Notepad++ document.
        wchar_t filePathBuffer[MAX_PATH] = {};
        wchar_t fileNameBuffer[MAX_PATH] = {};
        ::SendMessage(nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(filePathBuffer));
        ::SendMessage(nppData._nppHandle, NPPM_GETFILENAME, MAX_PATH, reinterpret_cast<LPARAM>(fileNameBuffer));

        // Convert reliably to UTF-8 for Lua.
        cachedFilePath = Encoding::wstringToUtf8(std::wstring(filePathBuffer));
        cachedFileName = Encoding::wstringToUtf8(std::wstring(fileNameBuffer));
    }
}

#pragma endregion

// Formula Debug Window functions live in MultiReplacePanel_FormulaDebug.cpp.

#pragma region Replace in Files

bool MultiReplace::selectDirectoryDialog(HWND owner, std::wstring& outPath)
{
    // Initialize COM and store the result.
    HRESULT hrInit = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(hrInit)) {
        // If critical COM error, we cannot proceed at all.
        return false;
    }

    IFileDialog* pfd = nullptr;
    // Use a different HRESULT variable for the instance creation.
    HRESULT hrCreate = CoCreateInstance(
        CLSID_FileOpenDialog, nullptr,
        CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&pfd)
    );

    // Only proceed if the dialog instance was created successfully.
    if (SUCCEEDED(hrCreate)) {
        // Tell it to pick folders only.
        FILEOPENDIALOGOPTIONS opts;
        pfd->GetOptions(&opts);
        pfd->SetOptions(opts | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM);

        // Show the dialog.
        if (SUCCEEDED(pfd->Show(owner)))
        {
            IShellItem* psi = nullptr;
            if (SUCCEEDED(pfd->GetResult(&psi)) && psi)
            {
                // Retrieve the selected folder's file system path.
                PWSTR pszPath = nullptr;
                if (SUCCEEDED(psi->GetDisplayName(SIGDN_FILESYSPATH, &pszPath)))
                {
                    outPath = pszPath;
                    CoTaskMemFree(pszPath);
                }
                psi->Release();
            }
        }
        pfd->Release();
    }

    // Uninitialize COM only if our initial call was the one that actually
    // initialized it (returned S_OK).
    if (hrInit == S_OK) {
        CoUninitialize();
    }

    return !outPath.empty();
}

bool MultiReplace::handleBrowseDirectoryButton()
{
    std::wstring dir;
    if (selectDirectoryDialog(_hSelf, dir))
    {
        // User picked one - set the combo-box text & keep history
        SetDlgItemTextW(_hSelf, IDC_DIR_EDIT, dir.c_str());
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_DIR_EDIT), dir);
    }
    return true;  // always return TRUE so the dialog proc knows we handled it
}

namespace {
    // Scan status (discovery count, file progress) is redrawn at most every 100 ms,
    // the first time one interval in: a redraw per file costs more than searching a small one.
    class ScanStatusThrottle {
    public:
        bool due()
        {
            const ULONGLONG now = GetTickCount64();
            if (now < _next) return false;
            _next = now + INTERVAL_MS;
            return true;
        }
    private:
        static constexpr ULONGLONG INTERVAL_MS = 100;
        ULONGLONG _next = GetTickCount64() + INTERVAL_MS;
    };

    // A scan lets the message loop run at most every 50 ms: often enough for the cancel
    // button and repaints, without a message round per file or folder entry.
    class ScanMessagePump {
    public:
        void run()
        {
            const ULONGLONG now = GetTickCount64();
            if (_quit || now < _next) return;
            _next = now + INTERVAL_MS;
            MSG m;
            while (::PeekMessage(&m, nullptr, 0, 0, PM_REMOVE)) {
                if (m.message == WM_QUIT) {   // Notepad++ is closing: its own loop must still see the quit
                    ::PostQuitMessage(static_cast<int>(m.wParam));
                    _quit = true;
                    return;
                }
                ::TranslateMessage(&m); ::DispatchMessage(&m);
            }
        }
    private:
        static constexpr ULONGLONG INTERVAL_MS = 50;
        ULONGLONG _next = 0;   // the first call runs it
        bool _quit = false;
    };

    // Worker threads loading the files ahead; none if there is nothing to load or no thread could start
    std::unique_ptr<FileLoadPool> startLoadPool(std::vector<std::filesystem::path> files, const FileLoad::Options& options,
        std::vector<FileLoadPool::Pattern> patterns, unsigned workers)
    {
        if (files.empty()) return nullptr;
        try {
            auto pool = std::make_unique<FileLoadPool>(std::move(files), options, std::move(patterns), workers);
            if (pool->workers() > 0) return pool;
        }
        catch (const std::bad_alloc&) {}
        return nullptr;
    }

    // The next file from the workers; the message loop keeps running while one still loads it.
    // False when the run is to end.
    template <class Stop>
    bool takeLoaded(FileLoadPool& pool, FileLoadPool::File& file, ScanMessagePump& pump, Stop stop)
    {
        for (;;) {
            switch (pool.next(file)) {
            case FileLoadPool::Next::Ready:   return true;
            case FileLoadPool::Next::Done:    return false;
            case FileLoadPool::Next::Pending: break;
            }
            pump.run();
            if (stop()) return false;
        }
    }
}

// Enumerates candidate files with N++ semantics: hidden FOLDERS are pruned
// unless includeHidden is set, hidden files are always kept. The filter's folder
// rules are decided once per folder, its file rules on the file name. Folders
// that cannot be read are skipped and counted in the guard.
// Returns false when the root cannot be read, the user canceled or the panel is shutting down.
bool MultiReplace::collectScanFiles(const std::wstring& dir, bool recurse, bool includeHidden,
    HiddenSciGuard& guard, std::vector<std::filesystem::path>& files)
{
    namespace fs = std::filesystem;
    files.clear();

    ScanMessagePump pump;
    ScanStatusThrottle status;
    auto keepAlive = [this, &pump, &status](size_t count) -> bool {
        pump.run();
        if (_isShuttingDown || _isCancelRequested) return false;
        if (status.due())
            showStatusMessage(LM.get(L"status_discovering_files", { StringUtils::formatNumber(count) }), MessageStatus::Info);
        return true;
        };

    auto reportRootError = [this](const fs::path& folder, const std::error_code& error) -> bool {
        showStatusMessage(LM.get(L"status_error_scanning_directory",
            { folder.wstring() + L": " + Encoding::utf8ToWString(error.message()) }), MessageStatus::Error);
        return false;
        };

    DirectoryWalk::Options options;
    // !+x prunes a folder with everything below it, !\x drops only the files directly inside it
    options.subfolder = [&](const fs::path& folder, bool hidden) {
        const std::wstring name = folder.filename().wstring();
        if ((hidden && !includeHidden) || guard.excludesFolder(name))
            return DirectoryWalk::Take{ false, false };
        return DirectoryWalk::Take{ !guard.excludesFilesIn(name), true };
        };
    options.keepFile = [&](const wchar_t* name) { return guard.matchFileName(name); };
    options.keepGoing = keepAlive;

    try {
        // Absolute, backslash root: every scanned path inherits it, and
        // openDocPathKey compares those against the paths N++ reports for
        // open documents. A relative or forward-slash root would never match.
        std::error_code ec;
        fs::path root = fs::absolute(fs::path(dir), ec).lexically_normal();
        if (ec) return reportRootError(fs::path(dir), ec);
        if (!root.has_filename() && root.has_relative_path())
            root = root.parent_path();   // "C:\data\" is the folder named data

        // The root itself is never hidden-checked (N++); !+x also looks above it
        if (guard.excludesRoot(root))
            options.root = { false, false };
        else
            options.root = { !guard.excludesFilesIn(root.filename().wstring()), recurse };

        DirectoryWalk::Result walk = DirectoryWalk::collect(root, options);
        if (walk.status == DirectoryWalk::Status::RootUnreadable) return reportRootError(root, walk.rootError);
        if (walk.status == DirectoryWalk::Status::Canceled) {
            showStatusMessage(LM.get(L"status_canceled"), MessageStatus::Info);
            return false;
        }
        guard.noteUnreadableFolders(walk.unreadableFolders);
        files = std::move(walk.files);
    }
    catch (const std::exception& ex) {
        showStatusMessage(LM.get(L"status_error_scanning_directory", { Encoding::utf8ToWString(ex.what()) }), MessageStatus::Error);
        return false;
    }
    catch (...) { return false; }

    return true;
}

// "38 binary, 2 too large, 1 unreadable" - empty when nothing was skipped.
std::wstring MultiReplace::buildSkipBreakdown(const HiddenSciGuard& guard) const
{
    std::wstring breakdown;
    auto add = [&](size_t n, const wchar_t* key) {
        if (n == 0) return;
        if (!breakdown.empty()) breakdown += L", ";
        breakdown += StringUtils::formatNumber(n) + L" " + LM.get(key);
        };
    add(guard.getSkippedBinaryCount(),      L"dock_skip_binary");
    add(guard.getSkippedLargeCount(),       L"dock_skip_large");
    add(guard.getSkippedUnreadableCount(),  L"dock_skip_unreadable");
    add(guard.getSkippedUndecodableCount(), L"dock_skip_undecodable");
    add(guard.getSkippedReadOnlyCount(),    L"dock_skip_readonly");
    add(guard.getSkippedOpenUnsavedCount(), L"dock_skip_open_unsaved");
    add(guard.getSkippedUnencodableCount(), L"dock_skip_unencodable");
    add(guard.getSkippedUnwritableCount(),  L"dock_skip_unwritable");
    return breakdown;
}

// Dock header suffix, appended after "(N hits in M file(s))":
//   " [7 file(s) searched]"
//   " [1731 file(s) searched, 41 skipped: 38 binary, 2 too large, 1 unreadable]"
//   " [1731 file(s) searched; 3 folder(s) unreadable]"
// searchedCount must already exclude skipped files - they were never searched.
std::wstring MultiReplace::buildScanSuffix(const HiddenSciGuard& guard, size_t searchedCount) const
{
    const size_t skipped = guard.getSkippedTotalCount();
    std::wstring skipClause;
    if (skipped > 0) {
        skipClause = LM.get(L"dock_scan_skipped",
            { StringUtils::formatNumber(skipped), buildSkipBreakdown(guard) });
    }
    const size_t folders = guard.getUnreadableFolderCount();
    if (folders > 0)
        skipClause += LM.get(L"dock_scan_unreadable_folders", { StringUtils::formatNumber(folders) });
    return LM.get(L"dock_scan_suffix", { StringUtils::formatNumber(searchedCount), skipClause });
}

// Standalone sentences for the status line, appended after the replace summary:
//   "" when nothing was skipped
//   " 41 file(s) skipped: 38 binary, 2 too large, 1 unreadable."
//   " 3 folder(s) unreadable." (after the file sentence, if any)
std::wstring MultiReplace::buildSkipSentence(const HiddenSciGuard& guard) const
{
    std::wstring sentence;
    const size_t skipped = guard.getSkippedTotalCount();
    if (skipped > 0) {
        sentence = LM.get(L"status_scan_skipped",
            { StringUtils::formatNumber(skipped), buildSkipBreakdown(guard) });
    }
    const size_t folders = guard.getUnreadableFolderCount();
    if (folders > 0)
        sentence += LM.get(L"status_scan_unreadable_folders", { StringUtils::formatNumber(folders) });
    return sentence;
}

// Resolves a buffer to its current (view, index); defined with the tab
// navigation helpers further down.
static bool GetViewIndexFromBufferId(BufferId bufId, int& viewOut, int& indexOut);

// Open documents that intersect the scan set, keyed by lower-cased full path.
// bufId is re-resolved to a tab position at use time (tabs move or close
// while a scan pumps messages). dirty and docPtr are only readable from an
// ACTIVE document, so probes beyond Enumerate activate each intersecting doc
// once and restore the previous tabs afterwards.
struct OpenScanDoc { LRESULT bufId; bool dirty; sptr_t docPtr; };

enum class OpenDocProbe { Enumerate, Dirty, DocPtr };   // DocPtr reads dirty as well

static std::wstring openDocPathKey(std::wstring s) {
    for (auto& c : s) c = towlower(c);
    return s;
}

// Full path of a Notepad++ buffer, the tab name for an unsaved one; empty if unknown.
static std::wstring bufferFullPath(LRESULT bufId) {
    if (bufId == 0) return {};
    // NPPM_GETFULLPATHFROMBUFFERID has no size parameter and copies
    // unchecked - query the length first, then size the buffer exactly.
    const LRESULT pathLen = ::SendMessage(nppData._nppHandle, NPPM_GETFULLPATHFROMBUFFERID, bufId, 0);
    if (pathLen <= 0) return {};
    std::wstring path(static_cast<size_t>(pathLen) + 1, L'\0');
    if (::SendMessage(nppData._nppHandle, NPPM_GETFULLPATHFROMBUFFERID,
        bufId, reinterpret_cast<LPARAM>(path.data())) <= 0) return {};
    path.resize(wcslen(path.c_str()));
    return path;
}

// The tabs a Find/Replace in Open Documents run visits: those of the visible views (a hidden
// view cannot be activated), limited by Filter and Tab color while "All documents" is off.
// Decided before the run, so the run activates only the tabs it searches.
DocScope::Plan MultiReplace::planOpenDocsRun() const
{
    const bool limited = (isReplaceAllInDocs || isFindAllInDocs)
        && (IsDlgButtonChecked(_hSelf, IDC_ALL_DOCS_CHECKBOX) != BST_CHECKED);
    const std::wstring filter = limited ? getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT) : std::wstring();
    const unsigned colors = (limited && tabColorsSupported()) ? _docsTabColorMask : 0;

    std::vector<int> views;
    if (IsWindowVisible(nppData._scintillaMainHandle)) views.push_back(MAIN_VIEW);
    if (IsWindowVisible(nppData._scintillaSecondHandle)) views.push_back(SUB_VIEW);

    // NPPM_GETNBOPENFILES counts by PRIMARY_VIEW/SECOND_VIEW, the tab messages take MAIN_VIEW/SUB_VIEW
    auto tabCount = [](int view) {
        return ::SendMessage(nppData._nppHandle, NPPM_GETNBOPENFILES, 0, (view == MAIN_VIEW) ? PRIMARY_VIEW : SECOND_VIEW);
    };
    auto inScope = [&](int view, std::ptrdiff_t index) {
        if (!limited) return true;
        if (colors != 0 && !DocScope::colorMatches(colors,
            static_cast<int>(::SendMessage(nppData._nppHandle, NPPM_GETTABCOLORID, view, index))))
            return false;
        const LRESULT bufId = ::SendMessage(nppData._nppHandle, NPPM_GETBUFFERIDFROMPOS, index, view);
        return matchesDocFilter(PathFindFileNameW(bufferFullPath(bufId).c_str()), filter);
    };
    return DocScope::plan(views, tabCount, inScope);
}

static std::unordered_map<std::wstring, OpenScanDoc> collectOpenScanDocs(
    const std::vector<std::filesystem::path>& files, OpenDocProbe probe)
{
    std::unordered_map<std::wstring, OpenScanDoc> result;

    std::unordered_set<std::wstring> scanSet;
    scanSet.reserve(files.size());
    for (const auto& f : files) scanSet.insert(openDocPathKey(f.wstring()));

    struct ProbeRef { int view; LRESULT index; LRESULT bufId; std::wstring key; };
    std::vector<ProbeRef> toProbe;
    std::unordered_set<std::wstring> probeKeys;   // clone in both views = one entry
    const std::pair<int, int> views[] = {
        { PRIMARY_VIEW, MAIN_VIEW },   // NPPM_GETNBOPENFILES id, MAIN/SUB id
        { SECOND_VIEW,  SUB_VIEW },
    };
    for (const auto& [nbView, docView] : views) {
        // Hidden views cannot be activated (switchEditViewTo refuses), so
        // their doc state would be read from the wrong document - skip them,
        // matching the visibility condition in N++'s getBufferFromName.
        const HWND viewSci = (docView == MAIN_VIEW)
            ? nppData._scintillaMainHandle : nppData._scintillaSecondHandle;
        if (!viewSci || !IsWindowVisible(viewSci)) continue;

        const LRESULT nb = ::SendMessage(nppData._nppHandle, NPPM_GETNBOPENFILES, 0, nbView);
        for (LRESULT i = 0; i < nb; ++i) {
            const LRESULT bufId = ::SendMessage(nppData._nppHandle, NPPM_GETBUFFERIDFROMPOS, i, docView);
            if (bufId == 0) continue;
            std::wstring key = openDocPathKey(bufferFullPath(bufId));
            if (!key.empty() && scanSet.count(key) != 0 && probeKeys.insert(key).second)
                toProbe.push_back({ docView, i, bufId, std::move(key) });
        }
    }

    if (toProbe.empty()) return result;

    if (probe == OpenDocProbe::Enumerate) {
        for (const auto& d : toProbe)
            result.emplace(d.key, OpenScanDoc{ d.bufId, false, 0 });
        return result;
    }

    const MultiReplace::DocCycleGuard cycle;

    for (const auto& d : toProbe) {
        ::SendMessage(nppData._nppHandle, NPPM_ACTIVATEDOC, d.view, d.index);
        HWND hSci = (d.view == MAIN_VIEW)
            ? nppData._scintillaMainHandle
            : nppData._scintillaSecondHandle;
        if (!hSci) continue;
        OpenScanDoc entry{ d.bufId, false, 0 };
        entry.dirty = (::SendMessage(hSci, SCI_GETMODIFY, 0, 0) != 0);
        if (probe == OpenDocProbe::DocPtr) {
            entry.docPtr = static_cast<sptr_t>(::SendMessage(hSci, SCI_GETDOCPOINTER, 0, 0));
            if (entry.docPtr)   // keep alive across a tab close mid-scan; caller releases
                ::SendMessage(hSci, SCI_ADDREFDOCUMENT, 0, static_cast<LPARAM>(entry.docPtr));
        }
        result.emplace(d.key, entry);
    }

    return result;
}

MultiReplace::SciBindingGuard::SciBindingGuard(MultiReplace* s, HiddenSciGuard& g)
    : self(s), guard(g), oldSci(s->_hScintilla), oldFn(s->pSciMsg), oldData(s->pSciWndData)
{
    self->_hScintilla = guard.hSci;
    self->pSciMsg = guard.fn;
    self->pSciWndData = guard.pData;
}

MultiReplace::SciBindingGuard::~SciBindingGuard()
{
    self->_hScintilla = oldSci;
    self->pSciMsg = oldFn;
    self->pSciWndData = oldData;
}

void MultiReplace::handleReplaceInFiles() {
    HiddenSciGuard guard;
    if (!guard.create()) {
        showStatusMessage(LM.get(L"status_error_hidden_buffer"), MessageStatus::Error);
        return;
    }

    // Read all inputs once at the beginning.
    auto wDir = getTextFromDialogItem(_hSelf, IDC_DIR_EDIT);
    auto wFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    const bool recurse = (IsDlgButtonChecked(_hSelf, IDC_SUBFOLDERS_CHECKBOX) == BST_CHECKED);
    const bool hide = (IsDlgButtonChecked(_hSelf, IDC_HIDDENFILES_CHECKBOX) == BST_CHECKED);

    if (wFilter.empty()) {
        wFilter = L"*.*";
        SetDlgItemTextW(_hSelf, IDC_FILTER_EDIT, wFilter.c_str());
    }

    // history first (always)
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FILTER_EDIT), wFilter);
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_DIR_EDIT), wDir);

    if (!useListEnabled) {
        std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        std::wstring replW = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findW);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), replW);
    }
    else {
        // Fail fast before scanning the directory: avoids a pointless
        // file enumeration when nothing in the list can actually run.
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
    }

    // validate directory (non-throwing: a drive that is not ready or an unknown share must not escape)
    std::error_code ec;
    if (wDir.empty() || !std::filesystem::is_directory(wDir, ec)) {
        showStatusMessage(LM.get(L"status_error_invalid_directory"), MessageStatus::Error);
        return;
    }

    // CSV config (no-op if column mode is off)
    if (!validateDelimiterData()) return;

    // parse filter after UI/defaults/checks
    guard.parseFilter(wFilter);
    guard.setFileSizeLimitEnabled(limitFileSizeEnabled);
    guard.setMaxFileSizeMB(maxFileSizeMB);
    guard.setSkipBinaryEnabled(skipBinaryFilesEnabled);
    guard.setVerifyRoundtrip(true);

    // Panel frozen from here on: the file discovery can run long and must stay cancelable
    BatchUIGuard uiGuard(this, _hSelf);
    _isCancelRequested = false;
    std::vector<std::filesystem::path> files;
    if (!collectScanFiles(wDir, recurse, hide, guard, files)) return;

    if (files.empty()) {
        MessageBox(_hSelf, LM.getW(L"msgbox_no_files"), LM.getW(L"msgbox_title_confirm"), MB_OK);
        return;
    }

    // --- Confirmation Dialog Setup ---
    // Manually shorten the directory path to prevent ugly wrapping.
    HDC dialogHdc = GetDC(_hSelf);
    HFONT dialogHFont = reinterpret_cast<HFONT>(SendMessage(_hSelf, WM_GETFONT, 0, 0));
    SelectObject(dialogHdc, dialogHFont);
    std::wstring shortenedDirectory = getShortenedFilePath(wDir, 400, dialogHdc);
    ReleaseDC(_hSelf, dialogHdc);

    std::wstring message = LM.get(L"msgbox_confirm_replace_in_files", { std::to_wstring(files.size()), shortenedDirectory, wFilter });
    if (MessageBox(_hSelf, message.c_str(), LM.getW(L"msgbox_title_confirm"), MB_OKCANCEL | MB_SETFOREGROUND) != IDOK)
        return;

    // "Run to End" and "Skip all errors" hold for all files of this run
    startReplaceRun();

    if (useListEnabled) {
        resetCountColumns();
    }

    std::vector<int> listFindTotals;
    std::vector<int> listReplaceTotals;
    if (useListEnabled) {
        listFindTotals.assign(replaceListData.size(), 0);
        listReplaceTotals.assign(replaceListData.size(), 0);
    }

    int total = static_cast<int>(files.size()), idx = 0, changed = 0;
    int changedOpenUnsaved = 0;   // part of changed: edited in the editor, not saved

    // Open documents in the scan set. With the option on they are replaced in
    // the editor (replaceInOpenDoc); otherwise only their dirty state matters,
    // because a disk write under unsaved edits would fork the file: skip and
    // report.
    const bool liveDocs = searchOpenDocsEnabled;

    // Probe and run switch tabs: one cycle for both
    DocCycleGuard cycle;
    const auto openDocs = collectOpenScanDocs(files,
        liveDocs ? OpenDocProbe::Enumerate : OpenDocProbe::Dirty);
    const bool columnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);

    showStatusMessage(LM.get(L"status_scan_progress", { L"0" }), MessageStatus::Info);
    ScanStatusThrottle progress;
    ScanMessagePump pump;

    // Per-file binding: the hidden buffer for files on disk (SciBindingGuard),
    // an editor view for open documents. Both restore the previous binding.
    struct ViewBindingGuard {
        MultiReplace* self;
        HWND oldSci; HWND oldShared; SciFnDirect oldFn; sptr_t oldData;
        ViewBindingGuard(MultiReplace* s, int view) : self(s) {
            oldSci = s->_hScintilla; oldShared = MultiReplace::s_hScintilla;
            oldFn = s->pSciMsg; oldData = s->pSciWndData;
            s->bindToView(view);
        }
        ~ViewBindingGuard() {
            self->_hScintilla = oldSci; MultiReplace::s_hScintilla = oldShared;
            self->pSciMsg = oldFn; self->pSciWndData = oldData;
        }
    };
    // Replacement text is converted on insert; for a non-UTF-8 document
    // WideCharToMultiByte substitutes silently. Strict mode records such a
    // conversion (convertReplacementW) so the document can be rolled back.
    struct StrictReplaceCodepage {
        MultiReplace* self;
        explicit StrictReplaceCodepage(MultiReplace* s) : self(s) {
            self->_strictReplaceCodepage = true; self->_replaceCodepageLossy = false;
        }
        ~StrictReplaceCodepage() { self->_strictReplaceCodepage = false; }
        bool lossy() const { return self->_replaceCodepageLossy; }
    };

    bool aborted = false;

    // A file in which no find text can match stays as it is, without being filled into Scintilla.
    // Only for plain literal runs: a regex can match anything, and formulas or "Replace at matches"
    // report errors per file whether or not there is a match.
    struct LiteralFind { std::wstring findW; bool extended; int searchFlags; int codepage = -1; std::string bytes{}; };
    std::vector<LiteralFind> literalFinds;
    bool prefilterFiles = (IsDlgButtonChecked(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX) != BST_CHECKED);
    auto addLiteralFind = [&](const ReplaceItemData& item) {
        if (item.regex || item.formulaSupport || item.findText.empty()) { prefilterFiles = false; return; }
        literalFinds.push_back({ item.findText, item.extended,
            buildSearchFlags(item.wholeWord, item.matchCase, item.regex, /*dotMatchesNL=*/false, /*isReplaceAll=*/true) });
    };
    if (useListEnabled) {
        for (const ReplaceItemData& item : replaceListData)
            if (item.isEnabled) addLiteralFind(item);
    }
    else {
        addLiteralFind(buildItemDataFromDialogFields());
    }
    prefilterFiles = prefilterFiles && !literalFinds.empty();
    auto anyFindMayMatch = [&](const std::string& text, int codepage) {
        LiteralPrefilter prefilter(text);
        for (LiteralFind& find : literalFinds) {
            if (find.codepage != codepage) {
                find.bytes = convertAndExtendW(find.findW, find.extended, static_cast<UINT>(codepage));
                find.codepage = codepage;
            }
            if (prefilter.mayMatch(find.bytes, find.searchFlags)) return true;
        }
        return false;
    };

    // Open documents replaced live or skipped as unsaved stay with the loop; the other files
    // can be loaded ahead on worker threads, which also leave out the read-only ones
    auto openDocOf = [&openDocs](const std::filesystem::path& fp) -> const OpenScanDoc* {
        if (openDocs.empty()) return nullptr;
        const auto od = openDocs.find(openDocPathKey(fp.wstring()));
        return (od != openDocs.end()) ? &od->second : nullptr;
    };
    auto loopOnly = [liveDocs](const OpenScanDoc* openDoc) { return openDoc && (liveDocs || openDoc->dirty); };
    std::unique_ptr<FileLoadPool> pool;
    if (const unsigned workers = FileLoadPool::workersFor(loadThreads, wDir)) {
        std::vector<std::filesystem::path> onDisk;
        for (const auto& fp : files)
            if (!loopOnly(openDocOf(fp))) onDisk.push_back(fp);
        FileLoad::Options options = guard.loadOptions();
        options.skipReadOnly = true;
        options.stamp = true;
        std::vector<FileLoadPool::Pattern> prefilter;
        if (prefilterFiles) {
            for (const LiteralFind& find : literalFinds) {
                FileLoadPool::Pattern bytes;
                bytes.ansi = convertAndExtendW(find.findW, find.extended, 0);
                bytes.utf8 = convertAndExtendW(find.findW, find.extended, SC_CP_UTF8);
                bytes.searchFlags = find.searchFlags;
                prefilter.push_back(std::move(bytes));
            }
        }
        pool = startLoadPool(std::move(onDisk), options, std::move(prefilter), workers);
    }

    // replaceAll sets an entry's counts only on a hit: every file starts with them cleared
    auto clearListCounts = [&]() {
        if (!useListEnabled) return;
        for (ReplaceItemData& item : replaceListData) item.findCount = item.replaceCount = -1;
    };

    // Per-list-entry find/replace tallies, summed over all files
    auto accumulateListTotals = [&]() {
        if (!useListEnabled) return;
        for (size_t i = 0; i < replaceListData.size(); ++i) {
            if (!replaceListData[i].isEnabled) continue;
            const int f = (replaceListData[i].findCount > -1) ? replaceListData[i].findCount : 0;
            const int r = (replaceListData[i].replaceCount > -1) ? replaceListData[i].replaceCount : 0;
            listFindTotals[i] += f;
            listReplaceTotals[i] += r;
        }
    };

    // Open document: replace in the editor, like Replace All on that document.
    // A document that was clean is saved afterwards (N++ parity, no reload
    // prompt); one with unsaved edits is left for the user to save, so nothing
    // is ever saved behind their back.
    auto replaceInOpenDoc = [&](int view, int index, const std::filesystem::path& fp) {
        ::SendMessage(nppData._nppHandle, NPPM_ACTIVATEDOC, view, index);
        ViewBindingGuard bind(this, view);

        if (send(SCI_GETREADONLY, 0, 0)) { guard.noteSkip(HiddenSciGuard::SkipReason::ReadOnly); return; }
        const bool wasDirty = (send(SCI_GETMODIFY, 0, 0) != 0);

        StrictReplaceCodepage strict(this);

        // Every document brings its own delimiters and its own selection
        if (columnMode && !loadDelimitersForScan()) { aborted = true; return; }
        m_selectionScope.clear();

        clearListCounts();
        const bool stopped = !handleReplaceAllButton(RunScope::Files, &fp);
        if (stopped) { _isCancelRequested = true; aborted = true; }

        if (!stopped && m_lastTotalReplaceCount > 0 && strict.lossy()) {
            send(SCI_UNDO, 0, 0);   // the run is one undo group (ScopedUndoAction)
            guard.noteSkip(HiddenSciGuard::SkipReason::Unencodable);
            return;
        }
        accumulateListTotals();
        if (m_lastTotalReplaceCount == 0) return;

        // What a stopped run changed stays in the editor unsaved, for undo
        ++changed;
        if (stopped || wasDirty || !::SendMessage(nppData._nppHandle, NPPM_SAVECURRENTFILE, 0, 0))
            ++changedOpenUnsaved;
    };

    // File on disk: replaced in the hidden buffer, written back if that changed it. With the stamp of a
    // file loaded ahead: false if the file changed on disk since, then nothing is counted or written.
    auto replaceInFile = [&](const std::filesystem::path& fp, const std::string& u8in, const Encoding::EncodingInfo& enc,
        HiddenSciGuard::LoadKind loadKind, const FileLoad::Stamp* loadedAs) -> bool {
        SciBindingGuard bind(this, guard);

        if (!guard.setText(u8in, FileLoad::codepageFor(loadKind, enc))) {
            guard.noteSkip(HiddenSciGuard::SkipReason::TooLarge); return true;
        }

        if (columnMode && !loadDelimitersForScan()) { aborted = true; return true; }

        clearListCounts();
        if (!handleReplaceAllButton(RunScope::Files, &fp)) {
            _isCancelRequested = true; aborted = true;
            return true;   // a run that stopped in the file leaves it as it was
        }

        // A buffer Scintilla failed on is never written back
        if (!guard.bufferIntact()) {
            guard.noteSkip(HiddenSciGuard::SkipReason::TooLarge); return true;
        }

        // Write back only if content changed; RawBytes goes out verbatim
        std::string u8out = guard.getText();
        const bool modified = (u8out != u8in);
        if (modified && loadedAs && !FileLoad::unchangedSince(fp, *loadedAs)) return false;

        if (modified) {
            std::string outBytes;
            if (loadKind == HiddenSciGuard::LoadKind::RawBytes) {
                outBytes.swap(u8out);
            }
            else if (!Encoding::convertUtf8ToOriginal(u8out, enc, outBytes)) {
                guard.noteSkip(HiddenSciGuard::SkipReason::Unencodable); return true;
            }
            if (!guard.writeFile(fp, outBytes)) {
                guard.noteSkip(HiddenSciGuard::SkipReason::Unwritable); return true;
            }
            ++changed;
        }
        accumulateListTotals();   // after the write: a skipped file adds nothing
        return true;
    };

    std::string u8in;   // file after file loads into the same string
    FileLoadPool::File loaded;
    auto stopRequested = [this] { return _isShuttingDown || _isCancelRequested; };
    for (const auto& fp : files) {
        pump.run();
        if (_isShuttingDown || _isCancelRequested) { aborted = true; break; }

        ++idx;
        if (progress.due())
            showScanProgress(idx, total, fp.wstring());

        const OpenScanDoc* openDoc = openDocOf(fp);
        const bool ahead = pool && !loopOnly(openDoc);

        if (!ahead) {
            DWORD attrs = GetFileAttributesW(fp.c_str());
            if (attrs != INVALID_FILE_ATTRIBUTES && (attrs & FILE_ATTRIBUTE_READONLY)) {
                guard.noteSkip(HiddenSciGuard::SkipReason::ReadOnly); continue;
            }
        }

        if (openDoc && liveDocs) {
            int view = 0, index = 0;
            if (GetViewIndexFromBufferId(static_cast<BufferId>(openDoc->bufId), view, index)) {
                replaceInOpenDoc(view, index, fp);
                if (aborted) break;
                continue;
            }
            // closed since the scan started: the disk copy is all that is left
        }
        else if (openDoc && openDoc->dirty) {
            guard.noteSkip(HiddenSciGuard::SkipReason::OpenUnsaved); continue;
        }

        Encoding::EncodingInfo enc;
        HiddenSciGuard::LoadKind loadKind;
        if (ahead) {
            if (!takeLoaded(*pool, loaded, pump, stopRequested)) { --idx; aborted = true; break; }   // canceled before the file arrived
            if (loaded.result.skip != HiddenSciGuard::SkipReason::None) { guard.noteSkip(loaded.result.skip); continue; }
            if (!loaded.handOver) continue;
            enc = loaded.result.enc;
            loadKind = loaded.result.kind;
            u8in.swap(loaded.text);
            pool->recycle(std::move(loaded.text));
        }
        else {
            if (guard.loadTextFile(fp, u8in, enc, loadKind) != HiddenSciGuard::SkipReason::None) { continue; }
            if (prefilterFiles && !anyFindMayMatch(u8in, FileLoad::codepageFor(loadKind, enc))) continue;
        }

        // Changed on disk since a worker loaded it: loaded again and replaced once more
        if (!replaceInFile(fp, u8in, enc, loadKind, ahead ? &loaded.result.stamp : nullptr) && !aborted
            && guard.loadTextFile(fp, u8in, enc, loadKind) == HiddenSciGuard::SkipReason::None)
            replaceInFile(fp, u8in, enc, loadKind, nullptr);

        if (aborted) break;
    }
    pool.reset();   // a canceled run stops its workers here
    if (_isShuttingDown) return;   // Notepad++ is closing: its views may already be gone

    discardDelimiterSnapshot();
    cycle.restore();

    if (useListEnabled) {
        for (size_t i = 0; i < replaceListData.size(); ++i) {
            if (!replaceListData[i].isEnabled || replaceListData[i].findText.empty()) continue;
            updateCountColumns(i, listFindTotals[i], listReplaceTotals[i]);
        }
        refreshUIListView();
    }

    // status line
    if (!_isShuttingDown) {
        const bool wasCanceled = (_isCancelRequested || aborted);

        // The summary's denominator is what was actually searched: every file the
        // loop reached (idx, which falls short of files.size() when canceled),
        // minus everything the guard recorded as skipped.
        const size_t reachedFiles = static_cast<size_t>((std::max)(idx, 0));
        const size_t skippedFiles = guard.getSkippedTotalCount();
        const size_t searchedFiles = (reachedFiles > skippedFiles) ? (reachedFiles - skippedFiles) : 0;

        std::wstring msg = LM.get(L"status_replace_summary",
            { StringUtils::formatNumber(changed), StringUtils::formatNumber(searchedFiles) });
        if (changedOpenUnsaved > 0)
            msg += LM.get(L"status_replace_open_unsaved", { StringUtils::formatNumber(changedOpenUnsaved) });
        msg += buildSkipSentence(guard);
        if (wasCanceled) {
            msg += L" - " + (_runStopReason.empty() ? LM.get(L"status_canceled") : _runStopReason);
        }

        MessageStatus ms = MessageStatus::Success;
        if (wasCanceled || changed == 0) {
            ms = MessageStatus::Info;
        }
        if (!_runStopReason.empty()) {
            ms = MessageStatus::Error;
        }

        showRunStatus(msg, ms);
    }
    _isCancelRequested = false;
}

#pragma endregion

#pragma region Find All

std::wstring MultiReplace::sanitizeSearchPattern(const std::wstring& raw) {
    // Escape newlines directly in the wstring (no encoding conversion needed)
    std::wstring escaped = raw;
    // Escape CR and LF
    size_t pos = 0;
    while ((pos = escaped.find(L"\r", pos)) != std::wstring::npos)
        escaped.replace(pos, 1, L"\\r"), pos += 2;
    pos = 0;
    while ((pos = escaped.find(L"\n", pos)) != std::wstring::npos)
        escaped.replace(pos, 1, L"\\n"), pos += 2;
    return escaped;
}

void MultiReplace::trimHitToFirstLine(
    const std::function<LRESULT(UINT, WPARAM, LPARAM)>& sciSend,
    ResultDock::RawHit& h, int searchFlags)
{
    // Only regex matches can span line boundaries.
    // Normal, Extended, and WholeWord searches always stay within a single line,
    // so trimming is unnecessary and we can skip 3 Scintilla calls per hit.
    if (!(searchFlags & SCFIND_REGEXP))
        return;

    // Quick check: if hit doesn't extend beyond line end, no trimming needed.
    // This avoids further work for regex matches that stay within one line.
    const int lineZero = (h.docLine >= 0)
        ? h.docLine
        : static_cast<int>(sciSend(SCI_LINEFROMPOSITION, h.pos, 0));
    const Sci_Position lineStart = sciSend(SCI_POSITIONFROMLINE, lineZero, 0);
    const Sci_Position lineEnd = sciSend(SCI_GETLINEENDPOSITION, lineZero, 0);

    // If match fits entirely within the line content (before EOL), no trim needed
    if (h.pos >= lineStart && (h.pos + h.length) <= lineEnd)
        return;

    // Match extends beyond line end - need to trim
    if (h.pos >= lineEnd) {
        // Match starts at or after EOL
        h.length = std::min<Sci_Position>(h.length, 1);
        return;
    }

    // Match spans from within line content past EOL - trim to line end
    h.length = std::max<Sci_Position>(0, lineEnd - h.pos);
}

void MultiReplace::handleFindAllButton()
{
    if (!validateDelimiterData()) return;

    // Safety: Selection mode with no selection and no stored scope -> do nothing.
    // hasAnyNonEmptySelection() is rectangular-safe.
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) {
        if (!hasAnyNonEmptySelection() && !hasSelectionScope()) {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return;
        }
    }

    updateSelectionScope();

    // Selection mode requires valid scope
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && m_selectionScope.empty()) {
        showStatusMessage(LM.get(L"status_select_area_first"), MessageStatus::Error, true);
        return;
    }

    // Close open autocomplete/calltip windows to avoid artifacts during search
    ::SendMessage(_hScintilla, SCI_AUTOCCANCEL, 0, 0);
    ::SendMessage(_hScintilla, SCI_CALLTIPCANCEL, 0, 0);

    if (!useListEnabled) {
        std::wstring earlyFind = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), earlyFind);
    }

    ResultDock& dock = ResultDock::instance();
    dock.ensureCreated(nppData);

    auto sciSend = [this](UINT m, WPARAM w = 0, LPARAM l = 0) -> LRESULT {
        return send(m, w, l);  // Uses Direct-Function (default useDirect=true)
        };

    wchar_t buf[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(buf));
    std::wstring wFilePath = *buf ? buf : L"<untitled>";
    std::string  utf8FilePath = Encoding::wstringToUtf8(wFilePath);

    SearchContext context;
    context.docLength = sciSend(SCI_GETLENGTH);
    context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
    context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    context.useStoredSelections = context.isSelectionMode;
    context.retrieveFoundText = false;
    context.highlightMatch = false;

    const bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);
    Sci_Position scanStart = computeAllStartPos(context, wrapAroundEnabled, allFromCursorEnabled);

    ResultDock::FileMap fileMap;
    int totalHits = 0;
    size_t skippedDuplicates = 0;

    if (useListEnabled)
    {
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
        resetCountColumns();

        UniqueEnabledItems uniqueItems = getIndicesOfUniqueEnabledItems(true);
        std::vector<size_t>& workIndices = uniqueItems.indices;
        skippedDuplicates = uniqueItems.skippedDuplicates;

        // Synchronized Limit Calculation
        int maxListSlots = calcMaxListSlots();
        const bool isDark = ResultDock::contentTheme().dark;

        for (size_t idx : workIndices)
        {
            auto& item = replaceListData[idx];

            // Limit Handling
            int slotIndex = static_cast<int>(idx);
            if (slotIndex >= maxListSlots) slotIndex = maxListSlots - 1;

            COLORREF c = ResultDock::generateColorFromText(item.findText, isDark);
            dock.defineSlotColor(slotIndex, c);

            std::wstring sanitizedPattern = this->sanitizeSearchPattern(item.findText);
            context.findText = convertAndExtendW(item.findText, item.extended);
            context.searchFlags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex,
                /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
            sciSend(SCI_SETSEARCHFLAGS, context.searchFlags);

            std::vector<ResultDock::RawHit> rawHits;
            LRESULT pos = scanStart;
            while (true) {
                SearchResult r = performSearchForward(context, pos);
                if (r.pos < 0) break;
                pos = advanceAfterMatch(r);

                ResultDock::RawHit h{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length),
                    static_cast<int>(sciSend(SCI_LINEFROMPOSITION, r.pos, 0)) };
                this->trimHitToFirstLine(sciSend, h, context.searchFlags);
                rawHits.push_back(h);
            }

            const int hitCnt = static_cast<int>(rawHits.size());
            item.findCount = hitCnt;
            updateCountColumns(idx, hitCnt);

            if (hitCnt > 0) {
                auto& agg = fileMap[utf8FilePath];
                agg.wPath = wFilePath;
                agg.hitCount += hitCnt;
                agg.crits.push_back({ sanitizedPattern, std::make_shared<const std::wstring>(item.findText),
                    context.searchFlags, slotIndex, std::move(rawHits) });
                totalHits += hitCnt;
            }
        }
        refreshUIListView();
    }
    else {
        // Single Mode
        std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        std::wstring headerPattern = this->sanitizeSearchPattern(findW);

        const bool isDark = ResultDock::contentTheme().dark;
        COLORREF c = isDark ? MARKER_COLOR_DARK : MARKER_COLOR_LIGHT;
        dock.defineSlotColor(0, c);

        context.findText = convertAndExtendW(findW, IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
        context.searchFlags = buildSearchFlags(
            IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
        sciSend(SCI_SETSEARCHFLAGS, context.searchFlags);

        std::vector<ResultDock::RawHit> rawHits;
        LRESULT pos = scanStart;
        while (true) {
            SearchResult r = performSearchForward(context, pos);
            if (r.pos < 0) break;
            pos = advanceAfterMatch(r);

            ResultDock::RawHit h{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length),
                static_cast<int>(sciSend(SCI_LINEFROMPOSITION, r.pos, 0)) };
            this->trimHitToFirstLine(sciSend, h, context.searchFlags);
            rawHits.push_back(h);
        }

        if (!rawHits.empty()) {
            auto& agg = fileMap[utf8FilePath];
            agg.wPath = wFilePath;
            agg.hitCount = static_cast<int>(rawHits.size());
            agg.crits.push_back({ headerPattern, std::make_shared<const std::wstring>(findW),
                context.searchFlags, 0, std::move(rawHits) });
            totalHits += agg.hitCount;
        }
    }

    const size_t fileCount = fileMap.size();
    // Placeholder counts only: closeSearchBlock() patches the real values in
    // by replacing the last two digit runs of the header. A pre-formatted
    // "1.500" is two digit runs, so passing final numbers here would corrupt
    // the header ("1.1.500"). Same contract as the other two search paths.
    const std::wstring header = useListEnabled
        ? LM.get(L"dock_list_header", { L"0", L"0" })
        : LM.get(L"dock_single_header", { this->sanitizeSearchPattern(getTextFromDialogItem(_hSelf, IDC_FIND_EDIT)), L"0", L"0" });

    // NOW show the dock (after search is complete, like Notepad++ does)
    dock.ensureCreatedAndVisible(nppData);
    if (ResultDock::purgeEnabled()) dock.clear();

    dock.startSearchBlock(header, useListEnabled ? groupResultsEnabled : false, false);
    if (fileCount > 0) dock.appendFileBlock(fileMap, sciSend);
    dock.closeSearchBlock(totalHits, static_cast<int>(fileCount));

    std::wstring msg = (totalHits == 0) ? LM.get(L"status_no_matches_found") : LM.get(L"status_occurrences_found", { StringUtils::formatNumber(totalHits) });
    if (skippedDuplicates > 0) msg += LM.get(L"status_duplicates_skipped", { std::to_wstring(skippedDuplicates) });
    showStatusMessage(msg, (totalHits == 0) ? MessageStatus::Error : MessageStatus::Success);
}

void MultiReplace::handleFindAllInDocsButton()
{
    if (!validateDelimiterData()) return;

    // Close open autocomplete/calltip windows to avoid artifacts during search
    ::SendMessage(_hScintilla, SCI_AUTOCCANCEL, 0, 0);
    ::SendMessage(_hScintilla, SCI_CALLTIPCANCEL, 0, 0);

    if (!useListEnabled) {
        std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findW);
    }
    else {
        // Bail out before touching the dock / iterating documents
        // when the list has nothing to run.
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
    }

    const DocScope::Plan scope = planOpenDocsRun();
    if (scope.tabs.empty()) {
        MessageBox(_hSelf, LM.getW(L"msgbox_no_docs"), LM.getW(L"msgbox_title_confirm"), MB_OK);
        return;
    }

    ResultDock& dock = ResultDock::instance();
    dock.ensureCreated(nppData);

    int totalHits = 0;
    size_t skippedDuplicates = 0;
    std::unordered_set<std::string> uniqueFiles;
    if (useListEnabled) resetCountColumns();
    std::vector<int> listHitTotals(useListEnabled ? replaceListData.size() : 0, 0);

    std::vector<size_t> workIndices;
    if (useListEnabled) {
        UniqueEnabledItems uniqueItems = getIndicesOfUniqueEnabledItems(true);
        workIndices = std::move(uniqueItems.indices);
        skippedDuplicates = uniqueItems.skippedDuplicates;
    }

    int maxListSlots = calcMaxListSlots();
    const bool isDark = ResultDock::contentTheme().dark;

    if (useListEnabled) {

        // Define Colors Loop (using clean list)
        for (size_t idx : workIndices) {
            int slot = static_cast<int>(idx);
            if (slot >= maxListSlots) slot = maxListSlots - 1;
            COLORREF c = ResultDock::generateColorFromText(replaceListData[idx].findText, isDark);
            dock.defineSlotColor(slot, c);
        }
    }
    else {
        std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        COLORREF c = isDark ? MARKER_COLOR_DARK : MARKER_COLOR_LIGHT;
        dock.defineSlotColor(0, c);
    }

    std::wstring placeholder = useListEnabled
        ? LM.get(L"dock_list_header", { L"0", L"0" })
        : LM.get(L"dock_single_header", { sanitizeSearchPattern(getTextFromDialogItem(_hSelf, IDC_FIND_EDIT)), L"0", L"0" });

    dock.startSearchBlock(placeholder, useListEnabled ? groupResultsEnabled : false, false);

    const bool columnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);

    auto processCurrentBuffer = [&](int view) -> bool {
        bindToView(view);   // rebind _hScintilla to the activated view
        if (columnMode && !loadDelimitersForScan()) return false;   // own delimiters per document
        auto sciSend = [this](UINT m, WPARAM w = 0, LPARAM l = 0)->LRESULT { return send(m, w, l); };  // Direct-Function

        wchar_t wBuf[MAX_PATH] = {};
        ::SendMessage(nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(wBuf));
        std::wstring wPath = *wBuf ? wBuf : L"<untitled>";
        std::string  u8Path = Encoding::wstringToUtf8(wPath);

        const bool selMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
        SelectionInfo sel = getSelectionInfo(false);
        if (selMode && sel.length == 0) return true;
        Sci_Position scanStart = selMode ? sel.startPos : 0;

        ResultDock::FileMap fileMap;
        int hitsInFile = 0;

        auto collect = [&](size_t critIdx, const std::wstring& patt, SearchContext& ctx) {
            std::vector<ResultDock::RawHit> raw;
            LRESULT pos = scanStart;
            while (true) {
                SearchResult r = performSearchForward(ctx, pos);
                if (r.pos < 0) break;
                pos = advanceAfterMatch(r);

                ResultDock::RawHit h{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length),
                    static_cast<int>(sciSend(SCI_LINEFROMPOSITION, r.pos, 0)) };
                this->trimHitToFirstLine(sciSend, h, ctx.searchFlags);
                raw.push_back(h);
            }
            const int hitCnt = static_cast<int>(raw.size());
            if (useListEnabled && critIdx < listHitTotals.size())
                listHitTotals[critIdx] += hitCnt;
            if (hitCnt == 0) return;

            int slot = 0;
            if (useListEnabled) {
                slot = static_cast<int>(critIdx);
                if (slot >= maxListSlots) slot = maxListSlots - 1;
            }
            auto& agg = fileMap[u8Path];
            agg.wPath = wPath;
            agg.hitCount += hitCnt;
            agg.crits.push_back({ sanitizeSearchPattern(patt), std::make_shared<const std::wstring>(patt),
                ctx.searchFlags, slot, std::move(raw) });
            hitsInFile += hitCnt;
            };
        // collect() expects the raw find text; labels are sanitized inside.

        if (useListEnabled) {
            // Optimized: Re-use clean vector
            for (size_t idx : workIndices) {
                const auto& it = replaceListData[idx];
                SearchContext ctx;
                ctx.docLength = sciSend(SCI_GETLENGTH);
                ctx.isColumnMode = columnMode; ctx.isSelectionMode = selMode;
                ctx.findText = convertAndExtendW(it.findText, it.extended);
                ctx.searchFlags = buildSearchFlags(it.wholeWord, it.matchCase, it.regex,
                    /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
                sciSend(SCI_SETSEARCHFLAGS, ctx.searchFlags);
                collect(idx, it.findText, ctx);
            }
        }
        else {
            // Single Mode
            std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
            if (!findW.empty()) {
                SearchContext ctx;
                ctx.docLength = sciSend(SCI_GETLENGTH);
                ctx.isColumnMode = columnMode; ctx.isSelectionMode = selMode;
                ctx.findText = convertAndExtendW(findW, IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
                ctx.searchFlags = buildSearchFlags(
                    IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED,
                    IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED,
                    IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED,
                    /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
                sciSend(SCI_SETSEARCHFLAGS, ctx.searchFlags);
                collect(0, findW, ctx);
            }
        }

        if (hitsInFile > 0) {
            dock.appendFileBlock(fileMap, sciSend);
            totalHits += hitsInFile;
            uniqueFiles.insert(u8Path);
        }
        return true;
        };

    // The run switches tabs itself: the editor returns to its documents on exit
    DocCycleGuard cycle;

    // Header transparency, mirroring the Files path: how many open docs
    // were searched and how many the scope excluded. "Skip binary
    // files" deliberately does NOT apply here - open docs are a hand-picked
    // set, and native N++ searches all of them too. A doc cloned into both
    // views counts once per view ("searched" means searched).
    size_t docsSearched = 0;
    for (const DocScope::Tab& tab : scope.tabs) {
        ::SendMessage(nppData._nppHandle, NPPM_ACTIVATEDOC, tab.view, tab.index);
        if (!processCurrentBuffer(tab.view)) break;
        ++docsSearched;
    }
    discardDelimiterSnapshot();
    cycle.restore();

    if (useListEnabled) {
        for (size_t i = 0; i < listHitTotals.size(); ++i) {
            if (!replaceListData[i].isEnabled || replaceListData[i].findText.empty()) continue;
            updateCountColumns(i, listHitTotals[i]);
        }
        refreshUIListView();
    }

    // NOW show the dock (after search is complete, like Notepad++ does)
    dock.ensureCreatedAndVisible(nppData);
    if (ResultDock::purgeEnabled()) dock.clear();

    {
        // " [7 document(s) searched]" / " [3 document(s) searched, 4 excluded by filter]"
        std::wstring filterClause;
        if (scope.excluded() > 0)
            filterClause = LM.get(L"dock_docs_filtered", { StringUtils::formatNumber(scope.excluded()) });
        dock.closeSearchBlock(totalHits, static_cast<int>(uniqueFiles.size()),
            LM.get(L"dock_docs_scan_suffix", { StringUtils::formatNumber(docsSearched), filterClause }));
    }

    std::wstring msg = (totalHits == 0) ? LM.get(L"status_no_matches_found") : LM.get(L"status_occurrences_found", { StringUtils::formatNumber(totalHits) });
    if (skippedDuplicates > 0) msg += LM.get(L"status_duplicates_skipped", { std::to_wstring(skippedDuplicates) });
    showStatusMessage(msg, (totalHits == 0) ? MessageStatus::Error : MessageStatus::Success);
}

void MultiReplace::handleFindInFiles() {
    // Close open autocomplete/calltip windows to avoid artifacts during search
    ::SendMessage(_hScintilla, SCI_AUTOCCANCEL, 0, 0);
    ::SendMessage(_hScintilla, SCI_CALLTIPCANCEL, 0, 0);

    HiddenSciGuard guard;
    if (!guard.create()) {
        showStatusMessage(LM.get(L"status_error_hidden_buffer"), MessageStatus::Error);
        return;
    }

    auto wDir = getTextFromDialogItem(_hSelf, IDC_DIR_EDIT);
    auto wFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    const bool recurse = (IsDlgButtonChecked(_hSelf, IDC_SUBFOLDERS_CHECKBOX) == BST_CHECKED);
    const bool hide = (IsDlgButtonChecked(_hSelf, IDC_HIDDENFILES_CHECKBOX) == BST_CHECKED);
    if (wFilter.empty()) { wFilter = L"*.*"; SetDlgItemTextW(_hSelf, IDC_FILTER_EDIT, wFilter.c_str()); }
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FILTER_EDIT), wFilter);
    addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_DIR_EDIT), wDir);
    if (!useListEnabled) {
        std::wstring findW = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findW);
    }
    else {
        // Fail fast before scanning the directory: avoids a pointless
        // file enumeration when nothing in the list can actually run.
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
    }
    // validate directory (non-throwing: a drive that is not ready or an unknown share must not escape)
    std::error_code ec;
    if (wDir.empty() || !std::filesystem::is_directory(wDir, ec)) {
        showStatusMessage(LM.get(L"status_error_invalid_directory"), MessageStatus::Error);
        return;
    }
    if (!validateDelimiterData()) return;
    guard.parseFilter(wFilter);
    guard.setFileSizeLimitEnabled(limitFileSizeEnabled);
    guard.setMaxFileSizeMB(maxFileSizeMB);
    guard.setSkipBinaryEnabled(skipBinaryFilesEnabled);

    // Panel frozen from here on: the file discovery can run long and must stay cancelable
    BatchUIGuard uiGuard(this, _hSelf);
    _isCancelRequested = false;
    std::vector<std::filesystem::path> files;
    if (!collectScanFiles(wDir, recurse, hide, guard, files)) return;

    if (files.empty()) {
        MessageBox(_hSelf, LM.getW(L"msgbox_no_files"), LM.getW(L"msgbox_title_confirm"), MB_OK);
        return;
    }

    // "Search open documents instead of files on disk": files open in N++
    // are searched through their live document (N++ parity, incl. unsaved
    // changes). Doc pointers are AddRef'd so a tab close mid-scan is safe.
    std::unordered_map<std::wstring, OpenScanDoc> openDocs;
    if (searchOpenDocsEnabled)
        openDocs = collectOpenScanDocs(files, OpenDocProbe::DocPtr);
    struct DocPtrReleaser {
        HiddenSciGuard& g;
        const std::unordered_map<std::wstring, OpenScanDoc>& m;
        ~DocPtrReleaser() {
            if (!::IsWindow(g.hSci)) return;   // destroyed with Notepad++ on exit, and the documents with it
            for (const auto& kv : m)
                if (kv.second.docPtr) g.fn(g.pData, SCI_RELEASEDOCUMENT, 0, kv.second.docPtr);
        }
    } docPtrReleaser{ guard, openDocs };

    ResultDock& dock = ResultDock::instance();
    dock.ensureCreated(nppData);

    int totalHits = 0;
    size_t skippedDuplicates = 0;
    std::unordered_set<std::string> uniqueFiles;
    if (useListEnabled) resetCountColumns();
    std::vector<int> listHitTotals(useListEnabled ? replaceListData.size() : 0, 0);

    std::vector<size_t> workIndices;
    if (useListEnabled) {
        UniqueEnabledItems uniqueItems = getIndicesOfUniqueEnabledItems(true);
        workIndices = std::move(uniqueItems.indices);
        skippedDuplicates = uniqueItems.skippedDuplicates;
    }

    int maxListSlots = calcMaxListSlots();
    const bool isDark = ResultDock::contentTheme().dark;

    // The search is read once; per file only a pattern's bytes can change, with the codepage
    struct FilePattern {
        size_t critIdx;
        int colorIndex;
        std::wstring findW;
        std::wstring label;      // for the dock
        bool extended;
        int searchFlags;
        int codepage = -1;       // of bytes, converted again for a document with another codepage
        std::string bytes{};
        bool possible = true;    // may match in the current file (LiteralPrefilter)
        std::shared_ptr<const std::wstring> findShared{};   // for the dock, shared by all hits
    };
    std::vector<FilePattern> patterns;
    std::wstring singleLabel;
    auto patternBytes = [this](FilePattern& pattern, UINT codepage) -> const std::string& {
        if (pattern.codepage != static_cast<int>(codepage)) {
            pattern.bytes = convertAndExtendW(pattern.findW, pattern.extended, codepage);
            pattern.codepage = static_cast<int>(codepage);
        }
        return pattern.bytes;
    };

    if (useListEnabled) {
        for (size_t idx : workIndices) {
            const ReplaceItemData& item = replaceListData[idx];
            const int slot = (std::min)(static_cast<int>(idx), maxListSlots - 1);
            dock.defineSlotColor(slot, ResultDock::generateColorFromText(item.findText, isDark));
            patterns.push_back({ idx, slot, item.findText, sanitizeSearchPattern(item.findText), item.extended,
                buildSearchFlags(item.wholeWord, item.matchCase, item.regex, /*dotMatchesNL=*/false, /*isReplaceAll=*/false) });
            patterns.back().findShared = std::make_shared<const std::wstring>(item.findText);
        }
    }
    else {
        dock.defineSlotColor(0, isDark ? MARKER_COLOR_DARK : MARKER_COLOR_LIGHT);
        const ReplaceItemData item = buildItemDataFromDialogFields();
        singleLabel = sanitizeSearchPattern(item.findText);
        if (!item.findText.empty()) {
            patterns.push_back({ 0, 0, item.findText, singleLabel, item.extended,
                buildSearchFlags(item.wholeWord, item.matchCase, item.regex, /*dotMatchesNL=*/false, /*isReplaceAll=*/false) });
            patterns.back().findShared = std::make_shared<const std::wstring>(item.findText);
        }
    }
    const bool columnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);

    // Open documents are searched live; the files on disk can be loaded ahead on worker threads
    auto liveDoc = [&openDocs](const std::filesystem::path& fp) -> const OpenScanDoc* {
        if (openDocs.empty()) return nullptr;
        const auto od = openDocs.find(openDocPathKey(fp.wstring()));
        return (od != openDocs.end() && od->second.docPtr) ? &od->second : nullptr;
    };
    std::unique_ptr<FileLoadPool> pool;
    if (const unsigned workers = FileLoadPool::workersFor(loadThreads, wDir)) {
        std::vector<std::filesystem::path> onDisk;
        for (const auto& fp : files)
            if (!liveDoc(fp)) onDisk.push_back(fp);
        std::vector<FileLoadPool::Pattern> prefilter;
        for (FilePattern& pattern : patterns) {
            FileLoadPool::Pattern bytes;
            bytes.ansi = patternBytes(pattern, 0);
            bytes.utf8 = patternBytes(pattern, SC_CP_UTF8);
            bytes.searchFlags = pattern.searchFlags;
            prefilter.push_back(std::move(bytes));
        }
        pool = startLoadPool(std::move(onDisk), guard.loadOptions(), std::move(prefilter), workers);
    }

    std::wstring placeholder = useListEnabled
        ? LM.get(L"dock_list_header", { L"0", L"0" })
        : LM.get(L"dock_single_header", { singleLabel, L"0", L"0" });

    dock.startSearchBlock(placeholder, useListEnabled ? groupResultsEnabled : false, false);

    int idx = 0;
    const int total = static_cast<int>(files.size());
    showStatusMessage(LM.get(L"status_scan_progress", { L"0" }), MessageStatus::Info);
    ScanStatusThrottle progress;
    ScanMessagePump pump;

    bool aborted = false;
    std::string content;   // file after file loads into the same string
    FileLoadPool::File loaded;
    auto stopRequested = [this] { return _isShuttingDown || _isCancelRequested; };
    const std::function<LRESULT(UINT, WPARAM, LPARAM)> sciFn = [this](UINT m, WPARAM w, LPARAM l)->LRESULT { return send(m, w, l); };

    for (const auto& fp : files) {
        pump.run();
        if (_isShuttingDown || _isCancelRequested) { aborted = true; break; }

        ++idx;
        if (progress.due())
            showScanProgress(idx, total, fp.wstring());

        const OpenScanDoc* openDoc = liveDoc(fp);
        const bool ahead = pool && !openDoc;

        Encoding::EncodingInfo enc;
        HiddenSciGuard::LoadKind loadKind = HiddenSciGuard::LoadKind::Text;
        if (ahead) {
            if (!takeLoaded(*pool, loaded, pump, stopRequested)) { --idx; aborted = true; break; }   // canceled before the file arrived
            if (loaded.result.skip != HiddenSciGuard::SkipReason::None) { guard.noteSkip(loaded.result.skip); continue; }
            enc = loaded.result.enc;
            loadKind = loaded.result.kind;
            if (loaded.handOver) {
                content.swap(loaded.text);
                pool->recycle(std::move(loaded.text));
            }
        }
        else if (!openDoc && guard.loadTextFile(fp, content, enc, loadKind) != HiddenSciGuard::SkipReason::None) continue;

        // A file on disk goes into Scintilla only if one of the patterns can match in it
        const int fileCodepage = openDoc ? 0 : FileLoad::codepageFor(loadKind, enc);
        bool anyPossible = false;
        LiteralPrefilter prefilter(content);
        for (size_t i = 0; i < patterns.size(); ++i) {
            FilePattern& pattern = patterns[i];
            pattern.possible = ahead ? (i < loaded.mayMatch.size() && loaded.mayMatch[i])
                : (openDoc || prefilter.mayMatch(patternBytes(pattern, static_cast<UINT>(fileCodepage)), pattern.searchFlags));
            anyPossible = anyPossible || pattern.possible;
        }
        if (!anyPossible) continue;

        SciBindingGuard bind(this, guard);
        HiddenSciGuard::AttachedDoc attached;
        if (openDoc) {
            // Live document instead of disk content. It brings its own text
            // and codepage; no document-mutating call may run while attached.
            attached.attach(guard, openDoc->docPtr);
            const size_t maxBytes = guard.getEffectiveMaxFileSize();
            if (maxBytes > 0 && static_cast<size_t>(send(SCI_GETLENGTH, 0, 0)) > maxBytes) {
                guard.noteSkip(HiddenSciGuard::SkipReason::TooLarge);
                continue;
            }
        }
        else if (!guard.setText(content, fileCodepage)) {
            guard.noteSkip(HiddenSciGuard::SkipReason::TooLarge); continue;
        }

        if (columnMode && !loadDelimitersForScan()) { aborted = true; break; }

        const std::wstring wPath = fp.wstring();
        const std::string  u8Path = Encoding::wstringToUtf8(wPath);
        const LRESULT docLength = send(SCI_GETLENGTH);
        const UINT codepage = getCurrentDocCodePage();

        ResultDock::FileMap fileMap;
        int hitsInFile = 0;

        auto collect = [&](const FilePattern& pattern, SearchContext& ctx) {
            std::vector<ResultDock::RawHit> raw;
            LRESULT pos = 0;
            while (true) {
                SearchResult r = performSearchForward(ctx, pos);
                if (r.pos < 0) break;
                pos = advanceAfterMatch(r);
                ResultDock::RawHit h{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length),
                    static_cast<int>(send(SCI_LINEFROMPOSITION, r.pos, 0)) };
                this->trimHitToFirstLine(sciFn, h, ctx.searchFlags);
                raw.push_back(h);
            }
            const int n = static_cast<int>(raw.size());
            if (n == 0) return;
            auto& agg = fileMap[u8Path];
            agg.wPath = wPath;
            agg.hitCount += n;
            agg.crits.push_back({ pattern.label, pattern.findShared, pattern.searchFlags, pattern.colorIndex, std::move(raw) });
            hitsInFile += n;
            totalHits += n;
            if (useListEnabled && pattern.critIdx < listHitTotals.size()) listHitTotals[pattern.critIdx] += n;
            };

        for (FilePattern& pattern : patterns) {
            if (!pattern.possible) continue;
            SearchContext ctx{};
            ctx.docLength = docLength; ctx.isColumnMode = columnMode; ctx.isSelectionMode = false;
            ctx.findText = patternBytes(pattern, codepage);
            ctx.searchFlags = pattern.searchFlags;
            send(SCI_SETSEARCHFLAGS, ctx.searchFlags, 0);
            collect(pattern, ctx);
        }

        if (hitsInFile > 0) {
            auto sciSend = [this](UINT m, WPARAM w = 0, LPARAM l = 0)->LRESULT { return send(m, w, l); };

            // For Find in Files we skip eager tracking-indicator placement
            // (both for unopened and already-open files) to avoid tab
            // flicker. Placement happens lazily on navigation; position
            // may drift if the file is edited first - same as built-in N++.
            dock.appendFileBlock(fileMap, sciSend);
            uniqueFiles.insert(u8Path);
        }
    }
    pool.reset();   // a canceled run stops its workers here
    if (_isShuttingDown) return;   // Notepad++ is closing: its views may already be gone

    // NOW show the dock (after search is complete, like Notepad++ does)
    dock.ensureCreatedAndVisible(nppData);
    if (ResultDock::purgeEnabled()) dock.clear();

    discardDelimiterSnapshot();

    // Report what was actually searched: files the loop reached (idx falls short
    // of files.size() when canceled), minus everything the guard skipped.
    const size_t reachedFiles = static_cast<size_t>((std::max)(idx, 0));
    const size_t skippedFiles = guard.getSkippedTotalCount();
    const size_t searchedFiles = (reachedFiles > skippedFiles) ? (reachedFiles - skippedFiles) : 0;

    dock.closeSearchBlock(totalHits, static_cast<int>(uniqueFiles.size()), buildScanSuffix(guard, searchedFiles));

    if (useListEnabled) {
        for (size_t i = 0; i < listHitTotals.size(); ++i) {
            if (!replaceListData[i].isEnabled || replaceListData[i].findText.empty()) continue;
            updateCountColumns(i, listHitTotals[i]);
        }
        refreshUIListView();
    }
    const bool wasCanceled = (_isCancelRequested || aborted);
    const std::wstring canceledSuffix = wasCanceled ? (L" - " + LM.get(L"status_canceled")) : L"";
    std::wstring msg = (totalHits == 0) ? LM.get(L"status_no_matches_found") : LM.get(L"status_occurrences_found", { StringUtils::formatNumber(totalHits) });
    if (skippedDuplicates > 0) msg += LM.get(L"status_duplicates_skipped", { std::to_wstring(skippedDuplicates) });
    MessageStatus ms = wasCanceled ? MessageStatus::Info : (totalHits == 0 ? MessageStatus::Error : MessageStatus::Success);

    showStatusMessage(msg + canceledSuffix, ms);
    _isCancelRequested = false;
}
#pragma endregion

#pragma region Find

void MultiReplace::handleFindNextButton() {

    if (!validateDelimiterData()) {
        return;
    }

    // Safety: Selection mode with no selection and no stored scope -> do nothing.
    // hasAnyNonEmptySelection() is rectangular-safe.
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) {
        if (!hasAnyNonEmptySelection() && !hasSelectionScope()) {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return;
        }
    }

    updateSelectionScope();

    // Selection mode requires valid scope
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && m_selectionScope.empty()) {
        showStatusMessage(LM.get(L"status_select_area_first"), MessageStatus::Error, true);
        return;
    }

    size_t matchIndex = std::numeric_limits<size_t>::max();
    bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);
    SelectionInfo selection = getSelectionInfo(false);

    // Determine the starting search position for forward search
    Sci_Position searchPos;
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && selection.length > 0) {
        bool isFollowUpSearch = (static_cast<LRESULT>(selection.startPos) == m_lastFindResult.start &&
            static_cast<LRESULT>(selection.endPos) == m_lastFindResult.end);
        // Follow-up search: start AFTER last find. New selection: start at BEGINNING.
        searchPos = isFollowUpSearch ? selection.endPos : selection.startPos;
    }
    else {
        // The search continues behind selected text
        searchPos = getCurrentSelectionInfo().endPos;
    }

    // Initialize SearchContext
    SearchContext context;
    context.docLength = send(SCI_GETLENGTH, 0, 0);
    context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
    context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    context.useStoredSelections = context.isSelectionMode;
    context.retrieveFoundText = true;
    context.highlightMatch = true;

    if (useListEnabled) {
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }

        // The next hit of the list, with the complete SearchContext
        SearchResult result = walkListHits(true, searchPos, false, false, matchIndex, context);
        if (result.pos < 0 && wrapAroundEnabled) {
            result = walkListHits(true, 0, false, true, matchIndex, context);
            if (result.pos >= 0) {
                updateCountColumns(matchIndex, 1);
                refreshUIListView();
                selectListItem(matchIndex);
                showStatusMessage(LM.get(L"status_wrapped_to_first") + getSelectionScopeSuffix(), MessageStatus::Success);
                return;
            }
        }
        if (result.pos >= 0) {
            showStatusMessage(L"", MessageStatus::Success);
            updateCountColumns(matchIndex, 1);
            refreshUIListView();
            selectListItem(matchIndex);
        }
        else {
            showStatusMessage(LM.get(L"status_no_matches_found"), MessageStatus::Error, true);
        }
    }
    else {
        // Read search text and check search options
        std::wstring findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findText);

        // Determine if extended mode is active
        bool isExtended = (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
        context.findText = convertAndExtendW(findText, isExtended);

        // Set search flags
        context.searchFlags = buildSearchFlags(
            IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);

        // Set search flags before calling `performSearchForward`
        send(SCI_SETSEARCHFLAGS, context.searchFlags);

        // Perform forward search
        SearchResult result = performSearchForward(context, searchPos);
        if (result.pos < 0 && wrapAroundEnabled) {
            result = performSearchForward(context, 0);
            if (result.pos >= 0) {
                showStatusMessage(LM.get(L"status_wrapped_to_first") + getSelectionScopeSuffix(), MessageStatus::Success);
                return;
            }
        }
        if (result.pos >= 0) {
            showStatusMessage(L"", MessageStatus::Success);
        }
        else {
            showStatusMessage(LM.get(L"status_no_matches_found_for", { findText }), MessageStatus::Error, true);
        }
    }
}

void MultiReplace::handleFindPrevButton() {

    if (!validateDelimiterData()) {
        return;
    }

    // Safety: Selection mode with no selection and no stored scope -> do nothing.
    // hasAnyNonEmptySelection() is rectangular-safe.
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) {
        if (!hasAnyNonEmptySelection() && !hasSelectionScope()) {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return;
        }
    }

    updateSelectionScope();

    // Selection mode requires valid scope
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && m_selectionScope.empty()) {
        showStatusMessage(LM.get(L"status_select_area_first"), MessageStatus::Error, true);
        return;
    }

    bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);

    SelectionInfo selection = getSelectionInfo(true);
    Sci_Position searchPos;
    bool isNewSelection = false;

    // Mirror of Find Next: a follow-up search in the Selection scope starts BEFORE the last find, a new
    // selection at its END; otherwise before the current selection, so the marked hit is never found again
    if (selection.length > 0 && (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED)) {
        bool isFollowUpSearch = (static_cast<LRESULT>(selection.startPos) == m_lastFindResult.start &&
            static_cast<LRESULT>(selection.endPos) == m_lastFindResult.end);
        searchPos = isFollowUpSearch ? selection.startPos : selection.endPos;
        isNewSelection = !isFollowUpSearch;
    }
    else {
        searchPos = getCurrentSelectionInfo().startPos;
    }

    // Create a fully initialized `SearchContext`
    SearchContext context;
    context.docLength = send(SCI_GETLENGTH, 0, 0);
    context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
    context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
    context.useStoredSelections = context.isSelectionMode;
    context.retrieveFoundText = true;
    context.highlightMatch = true;
    // An empty hit at the start is the current position itself, except at the end of a new selection
    context.skipEmptyAt = isNewSelection ? -1 : searchPos;

    if (useListEnabled) {
        size_t matchIndex = std::numeric_limits<size_t>::max();
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }
        SearchResult result = walkListHits(false, searchPos, context.skipEmptyAt < 0, false, matchIndex, context);
        if (result.pos < 0 && wrapAroundEnabled) {
            searchPos = send(SCI_GETLENGTH, 0, 0);
            context.skipEmptyAt = -1;
            result = walkListHits(false, searchPos, true, true, matchIndex, context);
            if (result.pos >= 0) {
                updateCountColumns(matchIndex, 1);
                refreshUIListView();
                selectListItem(matchIndex);
                showStatusMessage(LM.get(L"status_wrapped_to_last") + getSelectionScopeSuffix(), MessageStatus::Success);
                return;
            }
        }
        if (result.pos >= 0) {
            showStatusMessage(L"", MessageStatus::Success);
            updateCountColumns(matchIndex, 1);
            refreshUIListView();
            selectListItem(matchIndex);
        }
        else {
            showStatusMessage(LM.get(L"status_no_matches_found"), MessageStatus::Error, true);
        }
    }
    else {
        // Single mode: read input -> history -> flags -> search
        std::wstring findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findText);

        context.findText = convertAndExtendW(findText, IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
        context.searchFlags = buildSearchFlags(
            IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);

        // Set search flags before calling 'performSearchBackward'
        send(SCI_SETSEARCHFLAGS, context.searchFlags);

        SearchResult result = performSearchBackward(context, searchPos);
        if (result.pos < 0 && wrapAroundEnabled) {
            searchPos = send(SCI_GETLENGTH, 0, 0);
            context.skipEmptyAt = -1;
            result = performSearchBackward(context, searchPos);
            if (result.pos >= 0) {
                showStatusMessage(LM.get(L"status_wrapped_to_last") + getSelectionScopeSuffix(), MessageStatus::Success);
                return;
            }
        }
        if (result.pos >= 0) {
            showStatusMessage(L"", MessageStatus::Success);
        }
        else {
            showStatusMessage(LM.get(L"status_no_matches_found_for", { findText }),
                MessageStatus::Error, true);
        }
    }
}

// Forward-scan fallback: SCI_SEARCHINTARGET forces forward direction under
// SCFIND_REGEXP, so we scan forward and keep the rightmost match, validating
// each one against a re-search to the end of its region (selection range, column,
// else the document) to reject greedy hits clipped at the start position.
SearchResult MultiReplace::performRegexBackwardFallback(const SearchContext& context, SelectionRange range, LRESULT regionEnd)
{
    const LRESULT scanEnd = range.start;
    const LRESULT checkEnd = (regionEnd >= 0) ? regionEnd : context.docLength;
    LRESULT pos = range.end;
    SearchResult lastMatch;

    SearchContext probeCtx = context;
    probeCtx.retrieveFoundText = false;
    probeCtx.highlightMatch = false;

    // The walk steps on its own, so the bridge must not hold back an empty hit as a continuation;
    // it also looks at scanEnd itself, where only an empty hit can lie
    send(SCI_SETSEARCHFLAGS, context.searchFlags | SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART);

    while (pos <= scanEnd) {
        SearchResult r = performSingleSearch(probeCtx, { pos, scanEnd });
        if (r.pos < 0) break;

        // Reject clipped greedy matches by comparing against the re-search to the region end.
        SearchResult unclipped = performSingleSearch(probeCtx, { r.pos, checkEnd });
        if (unclipped.pos != r.pos || unclipped.length != r.length) break;
        if (unclipped.pos + unclipped.length > scanEnd) break;

        lastMatch = r;

        Sci_Position next = advanceAfterMatch(r);
        if (next <= pos) next = pos + 1;
        pos = next;
    }
    send(SCI_SETSEARCHFLAGS, context.searchFlags);

    if (lastMatch.pos < 0) return lastMatch;

    if (context.retrieveFoundText) {
        send(SCI_SETTARGETRANGE, lastMatch.pos, lastMatch.pos + lastMatch.length);
        const int codepage = (context.cachedCodepage >= 0)
            ? context.cachedCodepage
            : static_cast<int>(send(SCI_GETCODEPAGE));
        const size_t bytesPerChar = (codepage == SC_CP_UTF8) ? 4u : 1u;
        const size_t cap = static_cast<size_t>(lastMatch.length) * bytesPerChar + 1;
        std::string buf(cap, '\0');
        LRESULT textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<LPARAM>(buf.data()));
        if (textLength < 0) textLength = 0;
        if (static_cast<size_t>(textLength) >= cap) textLength = static_cast<LRESULT>(cap - 1);
        buf.resize(static_cast<size_t>(textLength));
        lastMatch.foundText = std::move(buf);
    }

    if (context.highlightMatch) {
        displayResultCentered(lastMatch.pos, lastMatch.pos + lastMatch.length, true);
    }

    return lastMatch;
}

SearchResult MultiReplace::performSingleSearch(const SearchContext& context, SelectionRange range, LRESULT regionEnd, bool isBackward)
{
    if (context.findText.empty()) {
        return {};
    }

    // Route backward+regex through forward-scan fallback (SCI_SEARCHINTARGET
    // can't search regex backwards), an empty range searched backward too.
    if ((range.start > range.end || (isBackward && range.start == range.end)) && (context.searchFlags & SCFIND_REGEXP)) {
        return performRegexBackwardFallback(context, range, regionEnd);
    }

    // Set the target range and search flags via Scintilla
    send(SCI_SETTARGETRANGE, range.start, range.end);

    // Perform the search using SCI_SEARCHINTARGET
    Sci_Position pos = send(SCI_SEARCHINTARGET, context.findText.size(), reinterpret_cast<sptr_t>(context.findText.c_str()));
    Sci_Position matchEnd = send(SCI_GETTARGETEND);

    // Accept zero-length matches so anchors/lookarounds can be replaced.
    if (pos < 0 || matchEnd < pos || matchEnd > context.docLength) {
        // -2 invalid regex, -3 an exception in the Boost bridge, and a match ending before it
        // starts (the bridge can return one on malformed UTF-8): the engine did not answer, so
        // this is not the same as "there is nothing here". The one-pass walk needs the difference.
        if (pos < -1 || (pos >= 0 && matchEnd < pos)) _searchRefused = true;
        return {};  // Return empty result if no match is found
    }
    if (range.start <= range.end && matchEnd > range.end) {
        return {};  // A plain search can run past the range end (Scintilla's fast path): such a match lies outside
    }
    if (pos == matchEnd && pos == context.skipEmptyAt) {
        return {};  // Find Previous: an empty hit at the current position is that position itself
    }

    // Construct the search result
    SearchResult result;
    result.pos = pos;
    result.length = matchEnd - pos;

    // Retrieve found text only when requested
    if (context.retrieveFoundText) {
        const int codepage = (context.cachedCodepage >= 0)
            ? context.cachedCodepage
            : static_cast<int>(send(SCI_GETCODEPAGE));
        const size_t bytesPerChar = (codepage == SC_CP_UTF8) ? 4u : 1u;

        const size_t charsInTarget = static_cast<size_t>(result.length);
        const size_t cap = charsInTarget * bytesPerChar + 1;

        std::string buf(cap, '\0');
        LRESULT textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<LPARAM>(buf.data()));

        if (textLength < 0) textLength = 0;
        if (static_cast<size_t>(textLength) >= cap)
            textLength = static_cast<LRESULT>(cap - 1);

        buf.resize(static_cast<size_t>(textLength));
        result.foundText = std::move(buf);
    }

    // Highlight the match if required by context
    if (context.highlightMatch) {
        displayResultCentered(pos, matchEnd, true);
    }

    return result;
}

SearchResult MultiReplace::performSearchForward(const SearchContext& context, LRESULT start)
{
    bool isBackward = false;
    SelectionRange targetRange;
    SearchResult result;

    // Use cached mode states from the context to decide the search method
    if (context.isColumnMode && columnDelimiterData.isValid()) {
        result = performSearchColumn(context, start, isBackward);
    }
    else if (context.isSelectionMode) {
        result = performSearchSelection(context, start, isBackward);
    }
    else {
        targetRange.start = start;
        targetRange.end = context.docLength;
        result = performSingleSearch(context, targetRange);
    }
    return result;
}

SearchResult MultiReplace::performSearchBackward(const SearchContext& context, LRESULT start)
{
    bool isBackward = true;
    SelectionRange targetRange;
    SearchResult result;

    if (context.isColumnMode && columnDelimiterData.isValid()) {
        result = performSearchColumn(context, start, isBackward);
    }
    else if (context.isSelectionMode) {
        result = performSearchSelection(context, start, isBackward);
    }
    else {
        targetRange.start = start;
        targetRange.end = 0; // Beginning of the document for backward search
        result = performSingleSearch(context, targetRange, context.docLength, isBackward);
    }
    return result;
}

SearchResult MultiReplace::performSearchSelection(const SearchContext& context, LRESULT start, bool isBackward) {
    SearchResult result;
    SelectionRange targetRange;
    std::vector<SelectionRange> selections;

    if (context.useStoredSelections && !m_selectionScope.empty()) {
        selections = m_selectionScope;
    }
    else {
        LRESULT selectionCount = send(SCI_GETSELECTIONS, 0, 0);
        if (selectionCount == 0) {
            return SearchResult();
        }
        selections.resize(selectionCount);
        for (int i = 0; i < selectionCount; ++i) {
            selections[i].start = send(SCI_GETSELECTIONNSTART, i, 0);
            selections[i].end = send(SCI_GETSELECTIONNEND, i, 0);
        }
    }

    // Sort selections based on the search direction
    if (isBackward) {
        std::sort(selections.begin(), selections.end(), [](const SelectionRange& a, const SelectionRange& b) { return a.start > b.start; });
    }
    else {
        std::sort(selections.begin(), selections.end(), [](const SelectionRange& a, const SelectionRange& b) { return a.start < b.start; });
    }

    // Iterate through each selection range based on the search direction
    for (const auto& selection : selections) {
        if ((isBackward && start < selection.start) || (!isBackward && start > selection.end)) {
            continue; // Skip selections outside the current search range
        }

        // Set the target range within the selection
        targetRange.start = isBackward ? std::min(start, selection.end) : std::max(start, selection.start);
        targetRange.end = isBackward ? selection.start : selection.end;

        // Skip if the range is invalid
        if (targetRange.start == targetRange.end) continue;

        // Perform the search within the target range; a backward regex hit ends inside the range
        result = performSingleSearch(context, targetRange, selection.end, isBackward);
        if (result.pos >= 0) return result;

        // Go on at this range's edge, the next range may touch it
        start = isBackward ? selection.start : selection.end;
    }

    return result; // No match found
}

SearchResult MultiReplace::performSearchColumn(const SearchContext& context, LRESULT start, bool isBackward)
{
    SearchResult result;
    SelectionRange targetRange;

    // Identify column start information based on the starting position
    ColumnInfo columnInfo = getColumnInfo(start);
    LRESULT startLine = columnInfo.startLine;
    SIZE_T startColumnIndex = columnInfo.startColumnIndex;
    LRESULT totalLines = columnInfo.totalLines;

    // Set line iteration based on search direction
    LRESULT line = startLine;
    while (isBackward ? (line >= 0) : (line < totalLines)) {
        // Avoid out-of-bounds access in lineDelimiterPositions
        if (line >= static_cast<LRESULT>(lineDelimiterPositions.size())) {
            break;
        }

        // Retrieve local info for the line
        const auto& lineInfo = lineDelimiterPositions[line];
        const auto& linePositions = lineInfo.positions;
        SIZE_T totalColumns = linePositions.size() + 1;

        // Calculate absolute line start and end
        LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, line, 0);
        LRESULT lineEndPos = lineStartPos + lineInfo.lineLength;

        // Set column iteration range and step based on direction
        SIZE_T column = isBackward ? (line == startLine ? startColumnIndex : totalColumns) : startColumnIndex;
        SIZE_T endColumnIdx = isBackward ? 1 : totalColumns;
        int columnStep = isBackward ? -1 : 1;

        // Iterate over columns in the specified direction
        for (; (isBackward ? (column >= endColumnIdx) : (column <= endColumnIdx)); column += columnStep) {
            // Skip columns not in columnDelimiterData (before bounds calculation)
            if (columnDelimiterData.columns.find(static_cast<int>(column)) == columnDelimiterData.columns.end()) {
                continue;
            }

            LRESULT startColumn = 0;
            LRESULT endColumn = 0;

            // Define absolute start of this column
            if (column == 1) {
                startColumn = lineStartPos;
            }
            else {
                startColumn = lineStartPos
                    + lineInfo.positions[column - 2].offsetInLine
                    + columnDelimiterData.delimiterLength;
            }

            // Define absolute end of this column
            if (column == totalColumns) {
                endColumn = lineEndPos;
            }
            else {
                endColumn = lineStartPos + lineInfo.positions[column - 1].offsetInLine;
            }

            // A backward regex hit ends inside its column
            const LRESULT columnEnd = endColumn;

            // Backward from inside a multi-character delimiter: the column behind it starts after the cursor
            if (isBackward && start < startColumn) {
                continue;
            }

            // Adjust the target range based on start position and search direction
            if (isBackward && start >= startColumn && start <= endColumn) {
                endColumn = start;
            }
            else if (!isBackward && start >= startColumn && start <= endColumn) {
                startColumn = start;
            }

            // Define target range for the search
            targetRange.start = isBackward ? endColumn : startColumn;
            targetRange.end = isBackward ? startColumn : endColumn;

            // Perform search within the target range
            result = performSingleSearch(context, targetRange, columnEnd, isBackward);

            // Return immediately if a match is found
            if (result.pos >= 0) {
                return result;
            }
        }

        // Move to the next line based on search direction
        line += (isBackward ? -1 : 1);

        // Reset column index for subsequent lines
        startColumnIndex = isBackward ? totalColumns : 1;
    }

    return result; // No match found in column mode
}

SearchResult MultiReplace::performListSearchForward(const std::vector<ReplaceItemData>& list, LRESULT cursorPos, size_t& closestMatchIndex, const SearchContext& context) {
    SearchResult closestMatch;
    closestMatch.pos = -1;
    closestMatch.length = 0;
    closestMatch.foundText = "";

    closestMatchIndex = std::numeric_limits<size_t>::max();

    for (size_t i = 0; i < list.size(); ++i) {
        if (!list[i].isEnabled) {
            continue;
        }

        SearchContext localContext = context;
        localContext.findText = convertAndExtendW(list[i].findText, list[i].extended);
        localContext.searchFlags = buildSearchFlags(list[i].wholeWord, list[i].matchCase, list[i].regex,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);

        // Disable text retrieval during search - we'll get it only for the final result
        localContext.retrieveFoundText = false;
        localContext.highlightMatch = false;

        send(SCI_SETSEARCHFLAGS, localContext.searchFlags);

        SearchResult result = performSearchForward(localContext, cursorPos);

        if (result.pos >= 0) {
            if (closestMatch.pos < 0 || result.pos < closestMatch.pos) {
                closestMatch.pos = result.pos;
                closestMatch.length = result.length;
                closestMatchIndex = i;
            }
        }
    }

    // retrieve text and highlight only for the final closest match
    if (closestMatch.pos >= 0) {
        if (context.retrieveFoundText) {
            send(SCI_SETTARGETRANGE, closestMatch.pos, closestMatch.pos + closestMatch.length);
            const int codepage = static_cast<int>(send(SCI_GETCODEPAGE));
            const size_t bytesPerChar = (codepage == SC_CP_UTF8) ? 4u : 1u;
            const size_t cap = static_cast<size_t>(closestMatch.length) * bytesPerChar + 1;
            std::string buf(cap, '\0');
            LRESULT textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<LPARAM>(buf.data()));
            if (textLength < 0) textLength = 0;
            if (static_cast<size_t>(textLength) >= cap) textLength = static_cast<LRESULT>(cap - 1);
            buf.resize(static_cast<size_t>(textLength));
            closestMatch.foundText = std::move(buf);
        }

        if (context.highlightMatch) {
            displayResultCentered(closestMatch.pos, closestMatch.pos + closestMatch.length, true);
        }
    }

    return closestMatch;
}

// One step of Find Next or Find Previous through the hits of the list. The walk gets the editor's selection and
// the state it depends on, and decides whether it goes on or begins anew; the stop it returns is selected.
SearchResult MultiReplace::walkListHits(bool forward, Sci_Position anchor, bool emptyAtAnchorBefore, bool restart, size_t& matchIndex, const SearchContext& context)
{
    matchIndex = std::numeric_limits<size_t>::max();

    std::vector<size_t> entries;
    for (size_t i = 0; i < replaceListData.size(); ++i) {
        if (replaceListData[i].isEnabled && !replaceListData[i].findText.empty()) entries.push_back(i);
    }

    const SelectionInfo selection = getCurrentSelectionInfo();
    ListHitWalk::Walk::From from;
    from.anchor = anchor;
    from.emptyAtAnchorBefore = emptyAtAnchorBefore;
    from.selStart = selection.startPos;
    from.selLength = selection.length;
    from.state = listWalkState(context);
    from.restart = restart;

    const ListHitWalk::Hit hit = _listWalk.step(listWalkSource(context), forward, from, entries);
    if (!hit.found()) return {};

    matchIndex = hit.entry;
    if (context.highlightMatch) {
        displayResultCentered(static_cast<size_t>(hit.pos), static_cast<size_t>(hit.pos + hit.len), forward);
    }

    SearchResult result;
    result.pos = hit.pos;
    result.length = hit.len;
    return result;
}

// The document as the walk sees it: every entry searched with its own options, inside the search scope
ListHitWalk::Source MultiReplace::listWalkSource(const SearchContext& context)
{
    auto prepare = [this](SearchContext& ctx, size_t entry) {
        const ReplaceItemData& item = replaceListData[entry];
        ctx.findText = convertAndExtendW(item.findText, item.extended);
        ctx.searchFlags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
        // The walk steps on its own, so an empty hit counts where a search starts
        if (item.regex) ctx.searchFlags |= static_cast<int>(SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART);
        ctx.retrieveFoundText = false;
        ctx.highlightMatch = false;
        send(SCI_SETSEARCHFLAGS, ctx.searchFlags);
    };

    ListHitWalk::Source doc;
    doc.forward = [this, prepare, ctx = context](size_t entry, Sci_Position from) mutable {
        prepare(ctx, entry);
        ctx.skipEmptyAt = -1;
        const SearchResult r = performSearchForward(ctx, from);
        return ListHitWalk::Hit{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length), entry };
    };
    doc.backward = [this, prepare, ctx = context](size_t entry, Sci_Position before, bool emptyAtBound) mutable {
        prepare(ctx, entry);
        ctx.skipEmptyAt = emptyAtBound ? -1 : before;
        const SearchResult r = performSearchBackward(ctx, before);
        return ListHitWalk::Hit{ static_cast<Sci_Position>(r.pos), static_cast<Sci_Position>(r.length), entry };
    };
    doc.behind = [this](const ListHitWalk::Hit& hit) {
        SearchResult r;
        r.pos = hit.pos;
        r.length = hit.len;
        return advanceAfterMatch(r);
    };
    return doc;
}

// All a walk through the list's hits depends on, as one value: the view, the document and its text, the active
// entries with their options, the search scope. While the value stays the same, the walk may go on.
std::uint64_t MultiReplace::listWalkState(const SearchContext& context)
{
    // FNV-1a
    std::uint64_t state = 14695981039346656037ULL;
    auto mix = [&state](const void* data, size_t size) {
        const unsigned char* bytes = static_cast<const unsigned char*>(data);
        for (size_t i = 0; i < size; ++i) {
            state ^= bytes[i];
            state *= 1099511628211ULL;
        }
    };
    auto mixValue = [&mix](long long value) { mix(&value, sizeof(value)); };

    mixValue(static_cast<long long>(reinterpret_cast<std::intptr_t>(_hScintilla)));
    mixValue(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
    mixValue(send(SCI_GETLENGTH));
    mixValue(static_cast<long long>(_textEdits));
    // Notepad++'s own Replace All reports no changes, the undo history shows them
    mixValue(send(SCI_GETUNDOACTIONS));
    mixValue(send(SCI_GETUNDOCURRENT));

    for (size_t i = 0; i < replaceListData.size(); ++i) {
        const ReplaceItemData& item = replaceListData[i];
        if (!item.isEnabled || item.findText.empty()) continue;
        mixValue(static_cast<long long>(i));
        mixValue((item.wholeWord ? 1 : 0) | (item.matchCase ? 2 : 0) | (item.regex ? 4 : 0) | (item.extended ? 8 : 0));
        mix(item.findText.data(), item.findText.size() * sizeof(wchar_t));
        mixValue(-1);
    }

    const bool columnScope = context.isColumnMode && columnDelimiterData.isValid();
    mixValue(columnScope ? -4 : (context.isSelectionMode ? -3 : -2));
    if (columnScope) {
        for (int column : columnDelimiterData.columns) mixValue(column);
        mixValue(-1);
        mix(columnDelimiterData.extendedDelimiter.data(), columnDelimiterData.extendedDelimiter.size());
        mixValue(-1);
        mix(columnDelimiterData.quoteChar.data(), columnDelimiterData.quoteChar.size());
    }
    else if (context.isSelectionMode) {
        for (const SelectionRange& range : m_selectionScope) {
            mixValue(range.start);
            mixValue(range.end);
        }
    }
    return state;
}

void MultiReplace::displayResultCentered(size_t posStart, size_t posEnd, bool isDownwards)
{
    // Make sure target lines are unfolded
    send(SCI_ENSUREVISIBLE, send(SCI_LINEFROMPOSITION, posStart, 0), 0);
    send(SCI_ENSUREVISIBLE, send(SCI_LINEFROMPOSITION, posEnd, 0), 0);

    // Jump-scroll to center, if current position is out of view
    send(SCI_SETVISIBLEPOLICY, CARET_JUMPS | CARET_EVEN, 0);
    send(SCI_ENSUREVISIBLEENFORCEPOLICY, send(SCI_LINEFROMPOSITION, isDownwards ? posEnd : posStart, 0), 0);

    // Searching up: the result start matters; scrolling down: the end
    send(SCI_GOTOPOS, isDownwards ? posEnd : posStart, 0);
    send(SCI_SETVISIBLEPOLICY, CARET_EVEN, 0);
    send(SCI_ENSUREVISIBLEENFORCEPOLICY, send(SCI_LINEFROMPOSITION, isDownwards ? posEnd : posStart, 0), 0);

    // Adjust so that we see the entire match; primarily horizontally
    send(SCI_SCROLLRANGE, posStart, posEnd);

    // Move cursor to end of result and select result
    send(SCI_GOTOPOS, posEnd, 0);
    send(SCI_SETANCHOR, posStart, 0);

    // Update Scintilla's knowledge about what column the caret is in, so that if user
    // does up/down arrow as first navigation after the search result is selected,
    // the caret doesn't jump to an unexpected column
    send(SCI_CHOOSECARETX, 0, 0);

    m_lastFindResult = { static_cast<LRESULT>(posStart), static_cast<LRESULT>(posEnd) };

}

void MultiReplace::selectListItem(size_t matchIndex) {
    if (!highlightMatchEnabled) {
        return;
    }
    if (_bulkReplaceInProgress) {
        return; // one-pass walk: no per-hit highlight
    }

    HWND hListView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
    if (hListView && matchIndex != std::numeric_limits<size_t>::max()) {
        // Deselect all items
        ListView_SetItemState(hListView, -1, 0, LVIS_SELECTED);

        // Select the item at matchIndex
        ListView_SetItemState(hListView, static_cast<int>(matchIndex), LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);

        // Ensure the item is visible, but only scroll if absolutely necessary
        ListView_EnsureVisible(hListView, static_cast<int>(matchIndex), TRUE);
    }
}

// Select, focus and scroll to a list row. Unlike selectListItem this is not
// gated by the match-highlight toggle: it is used to jump to the offending
// rule when a formula error dialog is shown, so the user sees the row the
// dialog refers to without counting entries.
void MultiReplace::focusListRow(size_t rowIndex) {
    HWND hListView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);
    if (!hListView) return;
    if (rowIndex == SIZE_MAX) return;
    if (rowIndex >= replaceListData.size()) return;

    ListView_SetItemState(hListView, -1, 0, LVIS_SELECTED | LVIS_FOCUSED);
    ListView_SetItemState(hListView, static_cast<int>(rowIndex),
        LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
    ListView_EnsureVisible(hListView, static_cast<int>(rowIndex), FALSE);
}

void MultiReplace::updateSelectionScope() {
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) != BST_CHECKED) {
        return;
    }

    loadScopeFromFrame();

    Sci_Position selStart = static_cast<Sci_Position>(send(SCI_GETSELECTIONSTART, 0, 0));
    Sci_Position selEnd = static_cast<Sci_Position>(send(SCI_GETSELECTIONEND, 0, 0));
    if (selStart > selEnd) std::swap(selStart, selEnd);

    bool isStaleSelection = (static_cast<LRESULT>(selStart) == m_lastFindResult.start &&
        static_cast<LRESULT>(selEnd) == m_lastFindResult.end);
    // Any selected range counts, also when the main selection is only an added caret
    const bool hasSelectedText = hasAnyNonEmptySelection();
    bool hasUserSelection = hasSelectedText && !isStaleSelection;

    // Case 1: Scope already exists (follow-up search)
    if (!m_selectionScope.empty()) {
        if (isStaleSelection) {
            return;  // Normal follow-up, keep scope
        }
        if (hasUserSelection) {
            captureCurrentSelectionAsScope();  // User selected new area
            return;
        }
        // Click only (no selection) - check if inside scope
        Sci_Position currentPos = static_cast<Sci_Position>(send(SCI_GETCURRENTPOS, 0, 0));
        Sci_Position scopeStart = static_cast<Sci_Position>(m_selectionScope.front().start);
        Sci_Position scopeEnd = static_cast<Sci_Position>(m_selectionScope.back().end);
        if (currentPos < scopeStart || currentPos > scopeEnd) {
            releaseSelectionScope();  // Click outside - discard scope
        }
        return;
    }

    // Case 2: No scope yet - need new user selection
    if (hasSelectedText) {
        captureCurrentSelectionAsScope();
    }
    // Case 3: no selected text - no valid scope (stays empty)
}

void MultiReplace::captureCurrentSelectionAsScope() {
    m_selectionScope.clear();
    LRESULT count = send(SCI_GETSELECTIONS, 0, 0);
    for (LRESULT i = 0; i < count; ++i) {
        SelectionRange range;
        range.start = send(SCI_GETSELECTIONNSTART, i, 0);
        range.end = send(SCI_GETSELECTIONNEND, i, 0);
        if (range.start > range.end) std::swap(range.start, range.end);
        if (range.end > range.start) {
            m_selectionScope.push_back(range);
        }
    }
    std::sort(m_selectionScope.begin(), m_selectionScope.end(),
        [](const SelectionRange& a, const SelectionRange& b) { return a.start < b.start; });
    frameSelectionScope();
}

void MultiReplace::adjustSelectionScope(Sci_Position replacePos, Sci_Position oldLen, Sci_Position newLen) {
    if (m_selectionScope.empty()) return;

    Sci_Position delta = newLen - oldLen;
    if (delta == 0) return;

    Sci_Position replaceEnd = replacePos + oldLen;

    for (auto& range : m_selectionScope) {
        if (replaceEnd <= range.start) {
            range.start += delta;
            range.end += delta;
        }
        else if (replacePos < range.end) {
            range.end += delta;
        }
    }
}

bool MultiReplace::hasSelectionScope() {
    loadScopeFromFrame();
    return !m_selectionScope.empty();
}

// The frame lives in the documents of the two editor views; runs over several documents leave it alone
bool MultiReplace::scopeFrameApplies() const {
    return m_scopeFrame.indicator() >= 0 && !DocCycleGuard::active()
        && (_hScintilla == nppData._scintillaMainHandle || _hScintilla == nppData._scintillaSecondHandle);
}

// The remembered area as the document keeps it, moved by the edits since the last search
void MultiReplace::loadScopeFromFrame() {
    if (!scopeFrameApplies()) return;
    m_selectionScope.clear();
    for (const SelectionFrame::Span& span : m_scopeFrame.read(docSend())) {
        m_selectionScope.push_back({ span.start, span.end });
    }
}

void MultiReplace::frameSelectionScope() {
    if (!m_selectionScope.empty()) indicatorFor(EditorIndicators::Kind::ScopeFrame);   // asked for with the first frame
    if (!scopeFrameApplies()) return;
    std::vector<SelectionFrame::Span> spans;
    spans.reserve(m_selectionScope.size());
    for (const SelectionRange& range : m_selectionScope) {
        spans.push_back({ range.start, range.end });
    }
    m_scopeFrame.draw(docSend(), spans);
    if (!m_scopeFrameAnnounced) {
        m_scopeFrameAnnounced = true;  // from the first frame on, the views report deletions beforehand
        ensureModEventMask();
    }
}

// Gives up the remembered area of the current document
void MultiReplace::releaseSelectionScope() {
    m_selectionScope.clear();
    if (scopeFrameApplies()) m_scopeFrame.erase(docSend());
}

// Gives up the areas of all documents: frames in view are erased, the others drop out on activation
void MultiReplace::releaseAllSelectionScopes() {
    m_selectionScope.clear();
    if (m_scopeFrame.indicator() < 0) return;
    m_scopeFrame.retire();
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_scopeFrame.dropStale(viewSend(hSci));
    }
}

void MultiReplace::applyScopeFrameStyle() {
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_scopeFrame.applyStyle(viewSend(hSci), NppStyleKit::ThemeUtils::editorTheme(hSci));
    }
}

SelectionFrame::Send MultiReplace::docSend() const {
    return [this](unsigned int msg, std::uintptr_t wParam, std::intptr_t lParam) {
        return static_cast<std::intptr_t>(send(msg, wParam, lParam));
    };
}

SelectionFrame::Send MultiReplace::viewSend(HWND hSci) {
    return [hSci](unsigned int msg, std::uintptr_t wParam, std::intptr_t lParam) {
        return static_cast<std::intptr_t>(::SendMessage(hSci, msg, wParam, lParam));
    };
}

std::wstring MultiReplace::getSelectionScopeSuffix() {
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && !m_selectionScope.empty()) {
        return LM.get(L"status_scope_in_selection");
    }
    return L"";
}

#pragma endregion

#pragma region Replacement Marks

// Replacements in the editor views are marked, not those in the hidden buffer of Replace in Files; the first one asks
// Notepad++ for the indicator
bool MultiReplace::replaceMarksApply() {
    return _markReplacementsEnabled
        && (_hScintilla == nppData._scintillaMainHandle || _hScintilla == nppData._scintillaSecondHandle)
        && indicatorFor(EditorIndicators::Kind::ReplaceMarks) >= 0;
}

// The list entry that makes the following replacements, for the calltip of their marks: its list tab and its id, the
// input fields have none. Only a regex shows its pattern there, a plain find text would repeat the original.
void MultiReplace::setReplaceMarkSource(const ReplaceItemData& item) {
    if (!replaceMarksApply()) return;
    if (item.id == 0 || _activeTabIndex < 0 || _activeTabIndex >= static_cast<int>(_tabs.size())) {
        m_replaceMarks.setSource({});
        return;
    }
    const std::string pattern = item.regex ? Encoding::wstringToUtf8(item.findText) : std::string();
    m_replaceMarks.setSource({ _tabs[_activeTabIndex]->id, item.id, pattern });
}

// The new text keeps what it replaced; the first mark of a document is remembered for its closing
void MultiReplace::markReplacement(Sci_Position newLength) {
    if (!m_replaceMarks.afterReplace(docSend(), newLength)) return;
    const auto bufferId = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
    m_replaceMarkDocs[bufferId] = static_cast<std::intptr_t>(send(SCI_GETDOCPOINTER, 0, 0));
    if (!m_replaceMarksAnnounced) {
        m_replaceMarksAnnounced = true;   // undo brings back the marks of deleted text: the views report deletions beforehand
        ensureModEventMask();   // a Replace All does it once its run is over
    }
}

void MultiReplace::applyReplaceMarksStyle() {
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_replaceMarks.applyStyle(viewSend(hSci), NppStyleKit::ThemeUtils::editorTheme(hSci));
    }
}

// Zoom, fonts and DPI change the line height: the dots follow it
void MultiReplace::applyReplaceMarksStroke() {
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_replaceMarks.applyStroke(viewSend(hSci));
    }
}

// Off drops the marks of all documents: those in view at once, the others when they show again
void MultiReplace::setMarkReplacements(bool enabled) {
    _markReplacementsEnabled = enabled;
    CFG.writeBool(optSec(L"MarkReplacements"), L"MarkReplacements", enabled);
    CFG.save(generateConfigFilePaths());   // the plugin menu toggles it also with the panel never opened
    applyReplaceMarksDwell(enabled);
    if (enabled) {
        showStatusMessage(LM.get(L"status_mark_replacements_on"), MessageStatus::Info);
        return;
    }
    cancelReplaceMarkTip();
    m_replaceMarks.retire();
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_replaceMarks.dropStale(viewSend(hSci));
    }
}

bool MultiReplace::isMarkReplacementsEnabled() {
    return CFG.readBool(optSec(L"MarkReplacements"), L"MarkReplacements", false);
}

// Clear all marks: the replacement marks of the documents in view as well
void MultiReplace::clearReplaceMarks() {
    cancelReplaceMarkTip();
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci) m_replaceMarks.clear(viewSend(hSci));
    }
}

// The current document shows replacement marks: their commands in the plugin menu are enabled
bool MultiReplace::hasReplaceMarks() const {
    const HWND view = currentEditorView();
    return view && m_replaceMarks.any(directSend(view));
}

// From the selection to the next or previous replacement, around the document end
void MultiReplace::gotoReplacement(bool forward) {
    if (const HWND view = currentEditorView()) {
        const auto from = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONSTART, 0, 0));
        const auto to = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONEND, 0, 0));
        jumpToReplacement(view, { from, to }, forward);
    }
}

// The mark is selected like a search result; its calltip tells where it is and what it replaced
void MultiReplace::jumpToReplacement(HWND view, ReplaceMarks::Span from, bool forward) {
    const ReplaceMarks::Stop stop = m_replaceMarks.step(directSend(view), from.start, from.end, forward);
    if (!stop.span.found()) return;
    pointerToScintilla();
    if (_hScintilla != view) return;
    displayResultCentered(static_cast<size_t>(stop.span.start), static_cast<size_t>(stop.span.end), forward);
    showReplaceMarkTip(view, stop.span, &stop);
}

// The marks in the selection, or the one at the caret, get back the text they replaced
void MultiReplace::revertReplacement() {
    const HWND view = currentEditorView();
    if (!view) return;
    const auto from = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONSTART, 0, 0));
    const auto to = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONEND, 0, 0));
    if (from < to) revertReplacements(view, { from, to }, true);
    else revertReplacements(view, m_replaceMarks.atCaret(directSend(view), to), false);
}

// In one undo step; the selection then covers the restored text. No mark there or a read-only document: a beep
void MultiReplace::revertReplacements(HWND view, ReplaceMarks::Span span, bool selection) {
    const bool writable = !::SendMessage(view, SCI_GETREADONLY, 0, 0);
    const auto sci = directSend(view);
    const ReplaceMarks::Span restored = (span.found() && writable)
        ? (selection ? m_replaceMarks.revert(sci, span.start, span.end) : m_replaceMarks.revert(sci, span)) : ReplaceMarks::Span{};
    if (!restored.found()) {
        if (!muteSounds) ::MessageBeep(MB_ICONASTERISK);
        return;
    }
    cancelReplaceMarkTip();
    ::SendMessage(view, SCI_SETSEL, static_cast<WPARAM>(restored.start), static_cast<LPARAM>(restored.end));
}

// Where a list entry is now; the active tab's list is the live one
MultiReplace::ListPlace MultiReplace::findListEntry(int tabId, size_t entryId) const {
    if (entryId == 0) return {};
    for (int tab = 0; tab < static_cast<int>(_tabs.size()); ++tab) {
        if (!_tabs[tab] || _tabs[tab]->id != tabId) continue;
        const std::vector<ReplaceItemData>& list = (tab == _activeTabIndex) ? replaceListData : _tabs[tab]->data;
        for (size_t row = 0; row < list.size(); ++row) {
            if (list[row].id == entryId) return { tab, row };
        }
        break;
    }
    return {};
}

// The list entry behind a mark, or behind the first mark in a selection
MultiReplace::ListPlace MultiReplace::listPlaceOf(HWND view, ReplaceMarks::Span span, bool selection) const {
    const auto sci = directSend(view);
    if (selection) {
        const std::vector<ReplaceMarks::Span> marks = m_replaceMarks.within(sci, span.start, span.end);
        span = marks.empty() ? ReplaceMarks::Span{} : marks.front();
    }
    const ReplaceMarks::Source source = m_replaceMarks.sourceOf(sci, span);
    return findListEntry(source.list, source.entry);
}

// The calltip's line for the list entry of a mark: its number now, with the tab's name when it is in another tab;
// empty when the entry is gone
std::wstring MultiReplace::listEntryLabel(const ReplaceMarks::Source& source) const {
    const ListPlace place = findListEntry(source.list, source.entry);
    if (!place.found()) return {};
    const bool pattern = !source.find.empty();
    const std::wstring number = std::to_wstring(place.row + 1);
    if (place.tab == _activeTabIndex) {
        return LM.get(pattern ? L"tooltip_replaced_by_pattern" : L"tooltip_replaced_by", { number });
    }
    return LM.get(pattern ? L"tooltip_replaced_by_tab_pattern" : L"tooltip_replaced_by_tab", { number, _tabs[place.tab]->name });
}

// The list entry of the mark at the caret, or of the first mark in the selection
void MultiReplace::gotoListEntry() {
    const HWND view = currentEditorView();
    if (!view) return;
    const auto from = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONSTART, 0, 0));
    const auto to = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETSELECTIONEND, 0, 0));
    if (from < to) gotoListEntry(view, { from, to }, true);
    else gotoListEntry(view, m_replaceMarks.atCaret(directSend(view), to), false);
}

// The panel shows the entry selected in its tab, the keyboard goes to the list. No entry there: a beep
void MultiReplace::gotoListEntry(HWND view, ReplaceMarks::Span span, bool selection) {
    // A running replace holds its list entries: no tab switch while it waits for the user or a batch runs
    if ((_hSelf && !IsWindowEnabled(_hSelf)) || _keepOnTopDuringBatch) {
        if (!muteSounds) ::MessageBeep(MB_ICONASTERISK);
        return;
    }
    const ListPlace place = listPlaceOf(view, span, selection);
    if (!place.found()) {
        if (!muteSounds) ::MessageBeep(MB_ICONASTERISK);
        return;
    }
    cancelReplaceMarkTip();
    if (!isVisible()) display(true);
    switchToTab(place.tab);
    if (!useListEnabled && !keepListVisible) {
        expandReplaceList();
        showStatusMessage(buildListEnableStatus(), MessageStatus::Info);
    }
    focusListRow(place.row);
    ::SetFocus(_replaceListView);
}

// The middle dot in a document's code page shows spaces the calltip would hide; a stand-in where the code page has none
static std::string visibleSpace(UINT codepage)
{
    if (codepage == CP_UTF8) return "\xC2\xB7";
    char dot[8] = {};
    BOOL lost = FALSE;
    const int length = ::WideCharToMultiByte(codepage, WC_NO_BEST_FIT_CHARS, L"\u00B7", 1, dot, static_cast<int>(sizeof(dot)), nullptr, &lost);
    return (length > 0 && !lost) ? std::string(dot, static_cast<size_t>(length)) : std::string("_");
}

// The calltip at a mark: what it replaced and, below, the list entry that did; after a jump also its place among the
// marks, between arrows to go on
void MultiReplace::showReplaceMarkTip(HWND view, ReplaceMarks::Span mark, const ReplaceMarks::Stop* stop) {
    if (!mark.found()) return;
    const auto sciCodepage = static_cast<UINT>(::SendMessage(view, SCI_GETCODEPAGE, 0, 0));
    const UINT codepage = sciCodepage ? sciCodepage : CP_ACP;
    const std::string place = stop ? Encoding::wstringToBytes(LM.get(L"tooltip_replacement_position",
        { std::to_wstring(stop->index), std::to_wstring(stop->count) }), codepage) : std::string();
    const ReplaceMarks::Source source = m_replaceMarks.sourceOf(viewSend(view), mark);   // its list entry, if any
    const std::string entry = Encoding::wstringToBytes(listEntryLabel(source), codepage);
    const std::string find = entry.empty() ? std::string()
        : Encoding::wstringToBytes(Encoding::utf8ToWString(std::string(source.find)), codepage);
    const ReplaceMarks::Tip tip = ReplaceMarks::tipText(
        Encoding::wstringToBytes(LM.get(L"tooltip_replaced_before"), codepage),
        Encoding::wstringToBytes(LM.get(L"tooltip_replaced_empty"), codepage),
        visibleSpace(codepage), m_replaceMarks.originalOf(viewSend(view), mark), codepage == CP_UTF8, place, entry, find);
    ::SendMessage(view, SCI_CALLTIPSHOW, static_cast<WPARAM>(mark.start), reinterpret_cast<LPARAM>(tip.text.c_str()));
    ::SendMessage(view, SCI_CALLTIPSETHLT, static_cast<WPARAM>(tip.start), static_cast<LPARAM>(tip.end));   // the original stands out
    m_replaceTipView = view;
    m_replaceTipPos = ::SendMessage(view, SCI_CALLTIPPOSSTART, 0, 0);
    m_replaceTipJump = stop != nullptr;
}

// A view has one calltip: MR's is still shown while one is active where MR's started (where the caret was), Notepad++'s
// function calltip and those of other plugins come after typing elsewhere
bool MultiReplace::replaceTipShown(HWND view) const {
    return view && view == m_replaceTipView && ::SendMessage(view, SCI_CALLTIPACTIVE, 0, 0)
        && ::SendMessage(view, SCI_CALLTIPPOSSTART, 0, 0) == m_replaceTipPos;
}

// The calltip of a mark goes with it; one shown since by someone else stays
void MultiReplace::cancelReplaceMarkTip() {
    if (replaceTipShown(m_replaceTipView))
        ::SendMessage(m_replaceTipView, SCI_CALLTIPCANCEL, 0, 0);
    m_replaceTipView = nullptr;
    m_replaceTipJump = false;
}

// Right-click in the editor: on a replacement mark, or in a selection holding some, the context menu offers their commands
void MultiReplace::prepareReplaceMarksMenu(HWND view, LPARAM screenPos) {
    m_replaceMarksMenu = {};
    if (m_replaceMarks.empty() || (view != nppData._scintillaMainHandle && view != nppData._scintillaSecondHandle)) return;
    const auto sci = directSend(view);
    const std::intptr_t from = sci(SCI_GETSELECTIONSTART, 0, 0);
    const std::intptr_t to = sci(SCI_GETSELECTIONEND, 0, 0);
    POINT pt{ GET_X_LPARAM(screenPos), GET_Y_LPARAM(screenPos) };
    std::intptr_t pos = -1;   // the clicked character; the keyboard opens the menu at the caret
    if (pt.x != -1 || pt.y != -1) {
        ::ScreenToClient(view, &pt);
        pos = sci(SCI_CHARPOSITIONFROMPOINTCLOSE, static_cast<std::uintptr_t>(pt.x), pt.y);
        if (pos < 0) return;
    }
    ReplaceMarks::Span span;
    const bool selection = from < to && (pos < 0 || (pos >= from && pos < to));
    if (selection) {
        if (!m_replaceMarks.within(sci, from, to).empty()) span = { from, to };
    }
    else if (pos >= 0) {   // the clicked character, or a deletion next to it
        span = m_replaceMarks.at(sci, pos);
        if (!span.found()) span = m_replaceMarks.deletionAt(sci, sci(SCI_POSITIONFROMPOINTCLOSE, static_cast<std::uintptr_t>(pt.x), pt.y));
    }
    else {
        span = m_replaceMarks.atCaret(sci, to);
    }
    if (span.found()) m_replaceMarksMenu = { view, sci(SCI_GETDOCPOINTER, 0, 0), span, selection, true };
}

// The context menu opens: the commands for the marks lead it, named as in the plugin menu
void MultiReplace::fillReplaceMarksMenu(HMENU menu) {
    if (!m_replaceMarksMenu.pending) return;
    m_replaceMarksMenu.pending = false;
    constexpr UINT count = static_cast<UINT>(MarkCommand::Count);
    if (!s_replaceMarksMenuId) {
        int first = 0;
        if (!::SendMessage(nppData._nppHandle, NPPM_ALLOCATECMDID, count, reinterpret_cast<LPARAM>(&first))) return;
        s_replaceMarksMenuId = static_cast<UINT>(first);
    }
    const ReplaceMarksMenu& target = m_replaceMarksMenu;
    const bool hasEntry = listPlaceOf(target.view, target.span, target.selection).found();
    for (UINT position = 0; position < count; ++position) {
        const auto command = static_cast<MarkCommand>(position);
        const UINT state = (command == MarkCommand::GotoListEntry && !hasEntry) ? MF_GRAYED : MF_ENABLED;
        ::InsertMenuW(menu, position, MF_BYPOSITION | MF_STRING | state, s_replaceMarksMenuId + position,
            markCommandText(command).c_str());
    }
    ::InsertMenuW(menu, count, MF_BYPOSITION | MF_SEPARATOR, 0, nullptr);
}

// A command from the context menu works on the clicked mark or the selection
bool MultiReplace::runReplaceMarksMenu(UINT id) {
    if (!s_replaceMarksMenuId || id < s_replaceMarksMenuId || id >= s_replaceMarksMenuId + static_cast<UINT>(MarkCommand::Count)) return false;
    const ReplaceMarksMenu target = m_replaceMarksMenu;
    if (!target.view || static_cast<std::intptr_t>(::SendMessage(target.view, SCI_GETDOCPOINTER, 0, 0)) != target.document) return true;
    switch (static_cast<MarkCommand>(id - s_replaceMarksMenuId)) {
    case MarkCommand::Next:          jumpToReplacement(target.view, target.span, true); break;
    case MarkCommand::Previous:      jumpToReplacement(target.view, target.span, false); break;
    case MarkCommand::Revert:        revertReplacements(target.view, target.span, target.selection); break;
    case MarkCommand::GotoListEntry: gotoListEntry(target.view, target.span, target.selection); break;
    case MarkCommand::Count:         break;
    }
    return true;
}

// The views report a resting mouse while marks can show what they replaced; a dwell time set elsewhere stays
void MultiReplace::applyReplaceMarksDwell(bool enabled) {
    constexpr int kDwellMs = 500;
    static bool dwellSet[2] = {};   // the views whose dwell time MR set
    const HWND views[2] = { nppData._scintillaMainHandle, nppData._scintillaSecondHandle };
    for (int i = 0; i < 2; ++i) {
        if (!views[i]) continue;
        if (enabled && !dwellSet[i] && ::SendMessage(views[i], SCI_GETMOUSEDWELLTIME, 0, 0) == SC_TIME_FOREVER) {
            ::SendMessage(views[i], SCI_SETMOUSEDWELLTIME, kDwellMs, 0);
            dwellSet[i] = true;
        }
        else if (!enabled && dwellSet[i]) {
            ::SendMessage(views[i], SCI_SETMOUSEDWELLTIME, SC_TIME_FOREVER, 0);
            dwellSet[i] = false;
        }
    }
}

#pragma endregion

#pragma region Mark

// N++'s bookmark marker id via NPPM_GETBOOKMARKID (8.4.1+); the guarded
// fallback to 20 mirrors MARK_BOOKMARK for versions without the message.
static int resolveBookmarkMarkerId()
{
    constexpr UINT LOCAL_NPPM_GETBOOKMARKID = (WM_USER + 1000) + 113;
    const LRESULT id = ::SendMessage(nppData._nppHandle, LOCAL_NPPM_GETBOOKMARKID, 0, 0);
    return (id > 0 && id < 32) ? static_cast<int>(id) : 20;
}

void MultiReplace::handleMarkMatchesButton() {
    if (!validateDelimiterData()) return;

    // Safety: Selection mode with no selection and no stored scope -> do nothing.
    // hasAnyNonEmptySelection() is rectangular-safe.
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) {
        if (!hasAnyNonEmptySelection() && !hasSelectionScope()) {
            showStatusMessage(LM.get(L"status_no_selection"), MessageStatus::Error, true);
            return;
        }
    }

    updateSelectionScope();

    // Selection mode requires valid scope
    if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && m_selectionScope.empty()) {
        showStatusMessage(LM.get(L"status_select_area_first"), MessageStatus::Error, true);
        return;
    }

    if (indicatorFor(EditorIndicators::Kind::MarkMatches) < 0) {
        showStatusMessage(LM.get(L"status_no_free_indicator"), MessageStatus::Error);
        return;
    }

    int totalMatchCount = 0;
    size_t skippedDuplicates = 0;
    markedStringsCount = 0;

    const bool wrapAroundEnabled = (IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED);

    // Bookmark companion mode: when "+ Bookmarks" is ticked, resolve N++'s
    // bookmark marker id once and forward it to every markString call so
    // match lines are bookmarked too. Negative markerId = bookmarking off.
    int bookmarkMarkerId = -1;
    if (IsDlgButtonChecked(_hSelf, IDC_BOOKMARK_MATCHES_CHECKBOX) == BST_CHECKED) {
        bookmarkMarkerId = resolveBookmarkMarkerId();
    }

    if (useListEnabled) {
        if (replaceListData.empty()) {
            showStatusMessage(LM.get(L"status_add_values_or_uncheck"), MessageStatus::Error);
            return;
        }
        if (!hasAnySelectedEntry()) {
            showStatusMessage(LM.get(L"status_no_entries_selected"), MessageStatus::Error);
            return;
        }

        UniqueEnabledItems uniqueItems = getIndicesOfUniqueEnabledItems(true);
        std::vector<size_t>& workIndices = uniqueItems.indices;
        skippedDuplicates = uniqueItems.skippedDuplicates;

        // Like Notepad++'s Mark All: no modification notices while marking, every fill would call all plugins
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);

        // Clean Loop over validated unique items
        for (size_t i : workIndices) {
            const auto& item = replaceListData[i];

            SearchContext context;
            context.findText = convertAndExtendW(item.findText, item.extended);
            context.searchFlags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex,
                /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
            context.docLength = send(SCI_GETLENGTH, 0, 0);
            context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
            context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
            context.useStoredSelections = context.isSelectionMode;
            context.retrieveFoundText = false;
            context.highlightMatch = false;

            const Sci_Position startPos = computeAllStartPos(context, wrapAroundEnabled, allFromCursorEnabled);
            const int matchCount = markString(context, startPos, item.findText, bookmarkMarkerId);
            if (matchCount > 0) {
                totalMatchCount += matchCount;
                updateCountColumns(i, matchCount);
            }
        }
        send(SCI_SETMODEVENTMASK, savedEventMask, 0);
        refreshUIListView();
    }
    else {
        // Single mode
        const std::wstring findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
        SearchContext context;
        context.findText = convertAndExtendW(findText, IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED);
        context.searchFlags = buildSearchFlags(
            IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED,
            IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED,
            /*dotMatchesNL=*/false, /*isReplaceAll=*/false);
        context.docLength = send(SCI_GETLENGTH, 0, 0);
        context.isColumnMode = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
        context.isSelectionMode = (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED);
        context.useStoredSelections = context.isSelectionMode;

        const Sci_Position startPos = computeAllStartPos(context, wrapAroundEnabled, allFromCursorEnabled);
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);
        totalMatchCount = markString(context, startPos, findText, bookmarkMarkerId);
        send(SCI_SETMODEVENTMASK, savedEventMask, 0);
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findText);
    }

    // The theme the marks were drawn for: a later theme change gives them its colors
    const auto bufferId = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
    m_matchMarkDocs[bufferId] = { static_cast<std::intptr_t>(send(SCI_GETDOCPOINTER, 0, 0)), NppStyleKit::ThemeUtils::editorTheme(_hScintilla) };
    std::wstring msg = LM.get(L"status_occurrences_marked", { std::to_wstring(totalMatchCount) });
    if (skippedDuplicates > 0) msg += LM.get(L"status_duplicates_skipped", { std::to_wstring(skippedDuplicates) });
    showStatusMessage(msg, MessageStatus::Info);
}

// Search-and-mark loop: a match carries its text's list color, else the single color; a non-negative bookmarkMarkerId
// also bookmarks each match line (driven by the "+ Bookmarks" checkbox).
int MultiReplace::markString(const SearchContext& context, Sci_Position initialStart, const std::wstring& findText, int bookmarkMarkerId)
{
    if (context.findText.empty()) return 0;
    const int indicator = EditorIndicators::shared().peek(EditorIndicators::Kind::MarkMatches);
    if (indicator < 0) return 0;

    const bool listColor = useListEnabled && useListColorsForMarking && !findText.empty();
    if (listColor) m_matchMarkTexts.insert(findText);
    const EditorPalette::Color color = matchMarkColor(listColor ? findText : std::wstring(), NppStyleKit::ThemeUtils::editorTheme(_hScintilla));
    const MarkMatches::Send doc = docSend();
    MarkMatches::Painter paint(doc, indicator);

    int markCount = 0;
    LRESULT pos = initialStart;
    send(SCI_SETSEARCHFLAGS, context.searchFlags);

    for (SearchResult r = performSearchForward(context, pos);
        r.pos >= 0;
        r = performSearchForward(context, pos))
    {
        if (r.length > 0) {
            paint.fill(r.pos, r.length, color);
            // Companion bookmark on the match's line. SCI_MARKERADD is
            // a no-op when the line already carries the marker, so
            // multiple matches on the same line collapse to one
            // bookmark naturally and repeated Mark Matches calls on
            // the same line do not stack markers.
            if (bookmarkMarkerId >= 0) {
                const LRESULT lineIdx = send(SCI_LINEFROMPOSITION, r.pos, 0);
                send(SCI_MARKERADD,
                    static_cast<uptr_t>(lineIdx),
                    static_cast<sptr_t>(bookmarkMarkerId));
            }
            ++markCount;
        }
        pos = advanceAfterMatch(r);

        if (pos >= context.docLength) break;
    }

    if (useListEnabled && markCount > 0) ++markedStringsCount;
    return markCount;
}

// List entries beyond the Result Dock's colors share its last one
int MultiReplace::calcMaxListSlots() const
{
    return ResultDock::MAX_ENTRY_COLORS - 1;
}

// The fill a match carries: its text's list color or the single color, fitted to the theme at the shared alpha
EditorPalette::Color MultiReplace::matchMarkColor(const std::wstring& text, const EditorPalette::Theme& theme)
{
    const COLORREF base = text.empty() ? static_cast<COLORREF>(theme.dark ? MARKER_COLOR_DARK : MARKER_COLOR_LIGHT)
        : ResultDock::generateColorFromText(text, theme.dark);
    return EditorPalette::fillColor(base, theme.dark ? EDITOR_MARK_ALPHA_DARK : EDITOR_MARK_ALPHA_LIGHT, theme);
}

// Mark Matches in both views: one alpha per theme, the colors come with the matches
void MultiReplace::applyMatchMarksStyle()
{
    const int id = EditorIndicators::shared().peek(EditorIndicators::Kind::MarkMatches);
    if (id < 0) return;
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (!hSci) continue;
        const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(hSci);
        MarkMatches::applyStyle(viewSend(hSci), id, theme.dark ? EDITOR_MARK_ALPHA_DARK : EDITOR_MARK_ALPHA_LIGHT,
            theme.dark ? EDITOR_OUTLINE_ALPHA_DARK : EDITOR_OUTLINE_ALPHA_LIGHT);
    }
}

// The document in a view gets the colors of the view's theme for marks drawn for another theme
void MultiReplace::recolorMatchMarks(HWND view)
{
    const int id = EditorIndicators::shared().peek(EditorIndicators::Kind::MarkMatches);
    if (id < 0 || !view) return;
    const auto document = static_cast<std::intptr_t>(::SendMessage(view, SCI_GETDOCPOINTER, 0, 0));
    for (auto& entry : m_matchMarkDocs) {
        MatchMarkDoc& marked = entry.second;
        if (marked.document != document) continue;
        const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(view);
        if (marked.theme.background == theme.background && marked.theme.text == theme.text) return;
        std::unordered_map<EditorPalette::Color, EditorPalette::Color> colors{ { matchMarkColor({}, marked.theme), matchMarkColor({}, theme) } };
        for (const std::wstring& text : m_matchMarkTexts) colors[matchMarkColor(text, marked.theme)] = matchMarkColor(text, theme);
        MarkMatches::recolor(viewSend(view), id, colors);
        marked.theme = theme;
        return;
    }
}

void MultiReplace::handleClearTextMarksButton()
{
    // The marks of Mark Matches in the documents of both views, not the duplicates
    const int id = EditorIndicators::shared().peek(EditorIndicators::Kind::MarkMatches);
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (!hSci || id < 0) continue;
        MarkMatches::clear(viewSend(hSci), id);
        const auto document = static_cast<std::intptr_t>(::SendMessage(hSci, SCI_GETDOCPOINTER, 0, 0));
        for (auto it = m_matchMarkDocs.begin(); it != m_matchMarkDocs.end();) {
            it = it->second.document == document ? m_matchMarkDocs.erase(it) : std::next(it);
        }
    }
    if (m_matchMarkDocs.empty()) m_matchMarkTexts.clear();   // no marks left for a theme change to recolor

    // N++ parity (FindReplaceDlg::clearMarks): with the bookmark option
    // checked, bookmarks are cleared too - all of them, N++ has one shared
    // bookmark marker. Both views, matching the indicator clearing above.
    if (IsDlgButtonChecked(_hSelf, IDC_BOOKMARK_MATCHES_CHECKBOX) == BST_CHECKED) {
        const int markerId = resolveBookmarkMarkerId();
        for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
            if (!hSci) continue;
            ::SendMessage(hSci, SCI_MARKERDELETEALL, markerId, 0);
        }
    }

    markedStringsCount = 0;
}

// The marked text of the document, a line per piece: the duplicate rows first, then the matches of each list entry in
// the order of the list, the others in the order of the document
void MultiReplace::handleCopyMarkedTextToClipboardButton()
{
    if (!validateDelimiterData()) {
        return;
    }

    using EditorIndicators::Kind;
    const EditorIndicators::Pool& indicators = EditorIndicators::shared();
    const MarkMatches::Send doc = docSend();
    std::vector<MarkMatches::Run> pieces;

    if (const int duplicates = indicators.peek(Kind::Duplicates); duplicates >= 0) {
        SciIndicators::forEachRun(doc, duplicates, [&](std::intptr_t start, std::intptr_t end, std::intptr_t value) {
            if (value) pieces.push_back({ start, end, 0 });
        });
    }
    if (const int marks = indicators.peek(Kind::MarkMatches); marks >= 0) {
        // Grouped by color in list order: a color's place is its first list entry
        const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(_hScintilla);
        std::vector<EditorPalette::Color> order;
        order.reserve(replaceListData.size());
        for (const ReplaceItemData& item : replaceListData) order.push_back(matchMarkColor(item.findText, theme));
        const std::vector<MarkMatches::Run> runs = MarkMatches::byColor(MarkMatches::runs(doc, marks), order);
        pieces.insert(pieces.end(), runs.begin(), runs.end());
    }

    std::string markedText;
    const std::string eol = getEOLStyle();
    for (size_t i = 0; i < pieces.size(); ++i) {
        if (i > 0) markedText += eol;
        const Sci_Position length = pieces[i].end - pieces[i].start;
        if (const auto* text = reinterpret_cast<const char*>(send(SCI_GETRANGEPOINTER, pieces[i].start, length))) {
            markedText.append(text, static_cast<size_t>(length));
        }
    }

    const std::wstring wstr = Encoding::bytesToWString(markedText, getCurrentDocCodePage());
    copyTextToClipboard(wstr, static_cast<int>(pieces.size()));
}

void MultiReplace::copyTextToClipboard(const std::wstring& text, int textCount)
{
    if (text.empty()) {
        showStatusMessage(LM.get(L"status_no_text_to_copy"), MessageStatus::Error);
        return;
    }

    if (!OpenClipboard(nullptr))
        return;
    EmptyClipboard();

    const size_t byteSize = (text.size() + 1) * sizeof(wchar_t);
    HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, byteSize);
    if (!hMem) {
        CloseClipboard();
        showStatusMessage(LM.get(L"status_failed_allocate_memory"), MessageStatus::Error);
        return;
    }

    void* p = GlobalLock(hMem);
    if (!p) {
        GlobalFree(hMem);
        CloseClipboard();
        showStatusMessage(LM.get(L"status_failed_allocate_memory"), MessageStatus::Error);
        return;
    }

    memcpy(p, text.c_str(), byteSize);
    GlobalUnlock(hMem);

    if (SetClipboardData(CF_UNICODETEXT, hMem) == nullptr) {
        GlobalFree(hMem);
        CloseClipboard();
        showStatusMessage(LM.get(L"status_failed_to_copy"), MessageStatus::Error);
        return;
    }

    CloseClipboard();
    showStatusMessage(LM.get(L"status_items_copied_to_clipboard", { std::to_wstring(textCount) }), MessageStatus::Success);
}

// A theme change: the Result Dock's list colors, Mark Matches and duplicates in both views, and the marks of the
// documents in view get the new theme's colors
void MultiReplace::updateTextMarkerStyles()
{
    // List Mode colors of the ResultDock, which follows the theme of the main view
    if (useListEnabled) {
        ResultDock& dock = ResultDock::instance();
        const bool dockDark = ResultDock::contentTheme().dark;

        int maxListSlots = calcMaxListSlots();

        // Update ResultDock slots
        for (size_t i = 0; i < replaceListData.size(); ++i) {
            if (!replaceListData[i].isEnabled) continue;

            int slot = static_cast<int>(i);
            if (slot >= maxListSlots) slot = maxListSlots - 1;

            COLORREF c = ResultDock::generateColorFromText(replaceListData[i].findText, dockDark);
            dock.defineSlotColor(slot, c);
        }
    }

    applyMatchMarksStyle();
    applyDuplicateStyle();
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        recolorMatchMarks(hSci);
    }
}

// The fill of duplicate rows in both views, fitted to each view's theme
void MultiReplace::applyDuplicateStyle()
{
    const int id = EditorIndicators::shared().peek(EditorIndicators::Kind::Duplicates);
    if (id < 0) return;
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (!hSci) continue;
        const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(hSci);
        applyFillIndicator(hSci, id, INDIC_FULLBOX, theme.dark ? DUPLICATE_MARKER_COLOR_DARK : DUPLICATE_MARKER_COLOR_LIGHT, theme);
    }
}

// A fill under the text: the alpha of light or dark themes, lowered where the theme's text would lose contrast
void MultiReplace::applyFillIndicator(HWND hSci, int id, int style, COLORREF color, const EditorPalette::Theme& theme)
{
    if (!hSci || id < 0) return;
    const int alpha = theme.dark ? EDITOR_MARK_ALPHA_DARK : EDITOR_MARK_ALPHA_LIGHT;
    ::SendMessage(hSci, SCI_INDICSETSTYLE, id, style);
    ::SendMessage(hSci, SCI_INDICSETFORE, id, color);
    ::SendMessage(hSci, SCI_INDICSETALPHA, id, EditorPalette::fillAlpha(color, alpha, theme));
    ::SendMessage(hSci, SCI_INDICSETOUTLINEALPHA, id, theme.dark ? EDITOR_OUTLINE_ALPHA_DARK : EDITOR_OUTLINE_ALPHA_LIGHT);
    ::SendMessage(hSci, SCI_INDICSETUNDER, id, TRUE);
}

MultiReplace::UniqueEnabledItems MultiReplace::getIndicesOfUniqueEnabledItems(bool removeDuplicates) const
{
    UniqueEnabledItems result;
    result.indices.reserve(replaceListData.size());

    std::unordered_set<std::wstring> seenSignatures;

    for (size_t i = 0; i < replaceListData.size(); ++i) {
        const auto& item = replaceListData[i];

        // 1. Basic Check: Enabled & Not Empty?
        if (!item.isEnabled || item.findText.empty()) continue;

        // 2. Smart Deduplication
        if (removeDuplicates) {
            // Build unique signature: Text + Options
            std::wstring signature;
            signature.reserve(item.findText.size() + 8);

            signature += item.findText;
            signature += L"|"; signature += (item.regex ? L"1" : L"0");
            signature += L"|"; signature += (item.extended ? L"1" : L"0");
            signature += L"|"; signature += (item.matchCase ? L"1" : L"0");
            signature += L"|"; signature += (item.wholeWord ? L"1" : L"0");

            if (seenSignatures.find(signature) != seenSignatures.end()) {
                ++result.skippedDuplicates;
                continue; // Skip exact duplicate
            }
            seenSignatures.insert(signature);
        }

        result.indices.push_back(i);
    }
    return result;
}

#pragma endregion

#pragma region CSV

bool MultiReplace::confirmColumnDeletion() {
    // Attempt to parse columns and delimiters
    if (!parseColumnAndDelimiterData()) {
        return false;  // Parsing failed, exit with false indicating no confirmation
    }

    // Now columnDelimiterData should be populated with the parsed column data
    size_t columnCount = columnDelimiterData.columns.size();
    std::wstring confirmMessage = LM.get(L"msgbox_confirm_delete_columns", { std::to_wstring(columnCount) });

    // Display a message box with Yes/No options and a question mark icon
    int msgboxID = MessageBox(
        nppData._nppHandle,
        confirmMessage.c_str(),
        LM.get(L"msgbox_title_confirm").c_str(),
        MB_ICONWARNING | MB_YESNO
    );

    return (msgboxID == IDYES);  // Return true if user confirmed, else false
}

void MultiReplace::handleDeleteColumns()
{
    if (!validateDelimiterData()) {
        return;
    }

    size_t deletedFieldsCount = 0;

    // Deletes on the text without Flow Tabs padding; delimiters and highlighting are refreshed afterwards
    runCsvWithFlowTabs(CsvOp::DeleteColumns, [&]() -> bool {
        // Suppress modification notifications during bulk column deletion.
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);

        ScopedUndoAction undo(*this);

        const SIZE_T lineCount = lineDelimiterPositions.size();

        // Iterate over lines from last to first.
        for (SIZE_T i = lineCount; i-- > 0; ) {
            const LineInfo& lineInfo = lineDelimiterPositions[i];
            const LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, i, 0);

            // A line before the last one keeps its line break
            const LRESULT contentEnd = (i < lineCount - 1)
                ? lineInfo.lineLength - getEOLLengthForLine(i)
                : lineInfo.lineLength;

            const CsvLine::ColumnDeletion deletion = CsvLine::columnDeletion(
                columnDelimiterData.columns, lineInfo.positions.size(),
                [&](size_t k) { return static_cast<size_t>(lineInfo.positions[k].offsetInLine); },
                columnDelimiterData.delimiterLength, static_cast<size_t>(contentEnd));
            deletedFieldsCount += deletion.fields;

            // Right-to-left deletion keeps absolute positions stable.
            for (auto it = deletion.ranges.rbegin(); it != deletion.ranges.rend(); ++it) {
                send(SCI_DELETERANGE, lineStartPos + static_cast<LRESULT>(it->begin),
                    static_cast<LRESULT>(it->end - it->begin), false);
            }
        }

        send(SCI_SETMODEVENTMASK, savedEventMask, 0);
        return true;
        });

    // Display a status message with the number of deleted fields.
    showStatusMessage(LM.get(L"status_deleted_fields_count", { std::to_wstring(deletedFieldsCount) }), MessageStatus::Success);
}

void MultiReplace::handleCopyColumnsToClipboard()
{
    if (!validateDelimiterData()) {
        return;
    }

    // Flow Tabs padding is not part of the fields
    const ColumnTabs::Send view = directSend(_hScintilla);
    const bool hasAlignedPadding = m_flowTabs.padded(view);

    // Helper to read [startPos, endPos) from Scintilla for one field, without padding
    auto readFieldText = [this, &view, hasAlignedPadding](LRESULT startPos, LRESULT endPos) -> std::string {
        std::string out;
        out.reserve((size_t)(endPos - startPos));

        if (hasAlignedPadding) {
            out = m_flowTabs.withoutPadding(view, startPos, endPos);
        }
        else {
            std::vector<char> buffer(static_cast<size_t>(endPos - startPos) + 1, '\0');
            Sci_TextRangeFull tr;
            tr.chrg.cpMin = startPos;
            tr.chrg.cpMax = endPos;
            tr.lpstrText = buffer.data();
            send(SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&tr));
            out.assign(buffer.data());
        }

        // Trim trailing CR/LF that may belong to the physical line ending.
        // This avoids injecting a line break in the middle of the reordered row
        // (e.g. when copying columns in order "2,1").
        while (!out.empty()) {
            char c = out.back();
            if (c == '\r' || c == '\n') {
                out.pop_back();
            }
            else {
                break;
            }
        }

        return out;
        };

    std::string combinedText;
    int copiedFieldsCount = 0;
    const size_t lineCount = lineDelimiterPositions.size();
    // Typed columns past the widest line would be skipped in every line
    const std::vector<int> columns = CsvLine::columnsWithin(columnDelimiterData.inputColumns, maxFieldCount(0, lineCount));

    // Walk each known CSV line
    for (size_t i = 0; i < lineCount; ++i) {
        const auto& lineInfo = lineDelimiterPositions[i];

        // Absolute start/end positions of this physical line in Scintilla
        const LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, i, 0);
        const LRESULT lineEndPos = lineStartPos + lineInfo.lineLength;

        std::string lineText;
        bool firstOutField = true;

        // Use the exact column order the user entered (inputColumns),
        // not the sorted unique set. This preserves e.g. "1,3,2".
        for (const int column : columns) { // 1-based column index

            // Guard: skip invalid or out-of-range columns.
            // Number of fields in this line = delimiterCount + 1.
            if (column <= 0 || column > static_cast<int>(lineInfo.positions.size() + 1)) {
                continue;
            }

            // Compute [start,end) for the pure field content (no leading delimiter).
            LRESULT startPos = 0;
            LRESULT endPos = 0;

            if (column == 1) {
                // First field starts at line start
                startPos = lineStartPos;
            }
            else {
                // Field N>1 starts right AFTER the delimiter that precedes it
                const SIZE_T delimBeforeIndex = static_cast<SIZE_T>(column - 2);
                if (delimBeforeIndex < lineInfo.positions.size()) {
                    startPos = lineStartPos
                        + lineInfo.positions[delimBeforeIndex].offsetInLine
                        + static_cast<LRESULT>(columnDelimiterData.delimiterLength);
                }
                else {
                    // Safety: malformed position info, skip this column
                    continue;
                }
            }

            // Field ends right BEFORE the next delimiter, or at line end
            if (static_cast<SIZE_T>(column - 1) < lineInfo.positions.size()) {
                endPos = lineStartPos + lineInfo.positions[column - 1].offsetInLine;
            }
            else {
                endPos = lineEndPos;
            }

            // Extract the field text (optionally skipping Flow-Tab padding)
            const std::string fieldText = readFieldText(startPos, endPos);

            // Build output: insert delimiter before every field after the first
            if (!firstOutField) {
                lineText += columnDelimiterData.extendedDelimiter;
            }
            lineText += fieldText;
            firstOutField = false;

            ++copiedFieldsCount;
        }

        combinedText += lineText;

        // Append the document's EOL style to separate rows,
        // but avoid adding duplicate EOL if the last char already is \n or \r.
        if (i < lineCount - 1 &&
            (lineText.empty() || (combinedText.back() != '\n' && combinedText.back() != '\r')))
        {
            combinedText += getEOLStyle();
        }
    }

    // Convert to wide string using the current document code page and copy to clipboard
    std::wstring wstr = Encoding::bytesToWString(combinedText, getCurrentDocCodePage());
    copyTextToClipboard(wstr, copiedFieldsCount);
}

ColumnTabs::Settings MultiReplace::flowTabsSettings() const
{
    ColumnTabs::Settings settings;
    settings.delimiter = columnDelimiterData.extendedDelimiter;
    settings.quote = columnDelimiterData.quoteChar.empty() ? '\0' : columnDelimiterData.quoteChar[0];
    settings.alignNumbers = flowTabsNumericAlignEnabled;
    return settings;
}

// Direct calls into one view: on large documents Flow Tabs send millions of messages
ColumnTabs::Send MultiReplace::directSend(HWND hSci)
{
    const auto fn = reinterpret_cast<SciFnDirect>(::SendMessage(hSci, SCI_GETDIRECTFUNCTION, 0, 0));
    const auto ptr = static_cast<sptr_t>(::SendMessage(hSci, SCI_GETDIRECTPOINTER, 0, 0));
    return [hSci, fn, ptr](unsigned int msg, std::uintptr_t wParam, std::intptr_t lParam) -> std::intptr_t {
        if (fn) return static_cast<std::intptr_t>(fn(ptr, msg, wParam, lParam));
        return static_cast<std::intptr_t>(::SendMessage(hSci, msg, wParam, lParam));
    };
}

void MultiReplace::handleColumnGridTabsButton()
{
    pointerToScintilla();
    if (!_hScintilla) return;
    const ColumnTabs::Send view = directSend(_hScintilla);
    std::vector<ColumnTabs::Range> ranges;

    if (m_flowTabs.aligned(view)) {
        {
            WaitCursor wait;
            ScopedRedrawLock redrawLock(_hScintilla);
            ScopedFlag noLog(isLoggingEnabled, false);
            m_flowTabs.switchOff(view, &ranges);
        }
        afterFlowTabsChange(ranges, false, true);
        showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
        return;
    }

    if (indicatorFor(EditorIndicators::Kind::FlowTabs) < 0) {
        showStatusMessage(LM.get(L"status_no_free_indicator"), MessageStatus::Error);
        return;
    }

    if (!flowTabsIntroDontShowEnabled) {
        bool dontShow = false;
        if (!showFlowTabsIntroDialog(dontShow))
            return; // user cancelled
        if (dontShow) {
            flowTabsIntroDontShowEnabled = true;
        }
    }

    showStatusMessage(LM.get(L"status_tabs_aligning"), MessageStatus::Info);
    ColumnTabs::SwitchedOn result;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(_hScintilla);
        ScopedFlag noLog(isLoggingEnabled, false);
        result = m_flowTabs.switchOn(view, flowTabsSettings(), &ranges);
    }

    switch (result) {
    case ColumnTabs::SwitchedOn::Padded:
    case ColumnTabs::SwitchedOn::StopsOnly:
        if (!m_flowTabsAnnounced) {
            m_flowTabsAnnounced = true;   // from the first alignment on, the views report deletions beforehand
            ensureModEventMask();
        }
        afterFlowTabsChange(ranges, true, true);
        showStatusMessage(LM.get(result == ColumnTabs::SwitchedOn::Padded ? L"status_tabs_inserted" : L"status_tabs_aligned"),
            MessageStatus::Success);
        break;
    case ColumnTabs::SwitchedOn::ReadOnly:
        syncFlowTabsState();
        showStatusMessage(LM.get(L"status_tabs_read_only"), MessageStatus::Error);
        break;
    case ColumnTabs::SwitchedOn::NothingToAlign:
        syncFlowTabsState();
        showStatusMessage(LM.get(L"status_nothing_to_align"), MessageStatus::Info);
        break;
    case ColumnTabs::SwitchedOn::StopsTaken:
        syncFlowTabsState();
        showStatusMessage(LM.get(L"status_tabs_in_use"), MessageStatus::Error);
        break;
    }
}

// After Flow Tabs changed the padding: result positions, delimiter scan and column highlighting, the button
void MultiReplace::afterFlowTabsChange(const std::vector<ColumnTabs::Range>& ranges, bool added, bool rescan)
{
    if (!ranges.empty()) {
        wchar_t pathBuf[MAX_PATH] = {};
        ::SendMessage(nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(pathBuf));
        const std::string path = Encoding::wstringToUtf8(pathBuf);
        ResultDock& dock = ResultDock::instance();
        if (dock.hasHitsForFile(path)) {
            std::vector<std::pair<Sci_Position, Sci_Position>> pairs;
            pairs.reserve(ranges.size());
            for (const ColumnTabs::Range& range : ranges)
                pairs.emplace_back(range.start, range.end);
            dock.adjustHitPositionsForFlowTab(path, pairs, added);
        }
    }
    if (rescan && columnDelimiterData.isValid()) {
        findAllDelimitersInDocument();
        if (isColumnHighlighted)
            handleHighlightColumnsInDocument();
    }
    forceWrapRecalculation();

    // The same document in the other view gets the same tab stops
    const HWND other = (_hScintilla == nppData._scintillaMainHandle) ? nppData._scintillaSecondHandle : nppData._scintillaMainHandle;
    if (_hScintilla && other && ::IsWindowVisible(other)
        && ::SendMessage(other, SCI_GETDOCPOINTER, 0, 0) == ::SendMessage(_hScintilla, SCI_GETDOCPOINTER, 0, 0)) {
        ScopedRedrawLock redrawLock(other);
        m_flowTabs.restoreStops(directSend(other));
    }
    syncFlowTabsState();
}

// The button shows whether the current document is aligned; documents once aligned are forgotten on close
void MultiReplace::syncFlowTabsState()
{
    if (!_hScintilla) return;
    const ColumnTabs::Send view = directSend(_hScintilla);
    const bool aligned = m_flowTabs.aligned(view);
    if (aligned) {
        const auto bufferId = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
        m_flowTabsDocs[bufferId] = view(SCI_GETDOCPOINTER, 0, 0);
    }
    if (HWND h = ::GetDlgItem(_hSelf, IDC_COLUMN_GRIDTABS_BUTTON))
        ::SetWindowText(h, aligned ? L"⇤" : L"⇥");
}

// Markers undo or redo reached, in order: the padding follows each step
void MultiReplace::flushFlowTabsReplays()
{
    std::vector<FlowTabsReplay> replays;
    replays.swap(m_flowTabsReplays);
    for (const FlowTabsReplay& replay : replays) {
        // In the active view if it shows the document: the other view takes its stops from there
        pointerToScintilla();
        HWND view = replay.view;
        if (_hScintilla && ::SendMessage(_hScintilla, SCI_GETDOCPOINTER, 0, 0) == replay.document)
            view = _hScintilla;
        if (!::IsWindow(view) || ::SendMessage(view, SCI_GETDOCPOINTER, 0, 0) != replay.document) continue;
        std::vector<ColumnTabs::Range> ranges;
        ColumnTabs::Replayed result;
        {
            WaitCursor wait;
            ScopedRedrawLock redrawLock(view);
            ScopedFlag noLog(isLoggingEnabled, false);
            result = m_flowTabs.replay(directSend(view), replay.token, replay.undo, &ranges);
        }
        if (result == ColumnTabs::Replayed::NotOurs) continue;
        if (view == _hScintilla)
            afterFlowTabsChange(ranges, result == ColumnTabs::Replayed::Padded, true);
        // The undo history emptied here is no reload: the CSV view of the document stays
        if (result == ColumnTabs::Replayed::Reset && view == _hScintilla && replay.document == m_csvDocument)
            m_csvDocs.seen(m_csvBuffer, csvSnapshot());
        if (result == ColumnTabs::Replayed::Reset)
            showStatusMessage(LM.get(L"status_tabs_undo_reset"), MessageStatus::Info);
        else if (view == _hScintilla && result == ColumnTabs::Replayed::Padded)
            showStatusMessage(LM.get(L"status_tabs_inserted"), MessageStatus::Success);
        else if (view == _hScintilla)
            showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
    }
}

// Runs body on the text without Flow Tabs padding and aligns again; undo walks back through all of it
bool MultiReplace::withFlowTabsLifted(const std::function<bool()>& body)
{
    pointerToScintilla();
    if (!_hScintilla || !m_flowTabs.aligned(directSend(_hScintilla)))
        return body ? body() : true;

    const HWND hSci = _hScintilla;
    const ColumnTabs::Send view = directSend(hSci);
    const std::intptr_t document = view(SCI_GETDOCPOINTER, 0, 0);
    // A run over several documents may end in another one: that one is not aligned
    const auto sameDocument = [&] {
        pointerToScintilla();
        return _hScintilla == hSci && view(SCI_GETDOCPOINTER, 0, 0) == document;
    };

    if (!m_flowTabs.padded(view)) {
        const bool ok = body ? body() : true;
        if (sameDocument()) m_flowTabs.refreshStops(view);
        return ok;
    }

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ScopedFlag noLog(isLoggingEnabled, false);
        m_flowTabs.switchOff(view, &ranges);
    }
    afterFlowTabsChange(ranges, false, true);

    const bool ok = body ? body() : true;
    if (!sameDocument()) return ok;

    ranges.clear();
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ScopedFlag noLog(isLoggingEnabled, false);
        m_flowTabs.realign(view, flowTabsSettings(), &ranges);
    }
    afterFlowTabsChange(ranges, true, true);
    return ok;
}

void MultiReplace::handleDuplicatesButton()
{
    if (!validateDelimiterData()) {
        return;
    }

    // Always perform a fresh scan - user may have edited the document
    findAndMarkDuplicates();
}

void MultiReplace::findAndMarkDuplicates(bool showDialog)
{
    // Ensure we have the correct Scintilla handle
    pointerToScintilla();

    // Clear any previous marks and bookmarks first
    clearDuplicateMarks();

    // Re-parse column and delimiter data to ensure fresh data
    if (!parseColumnAndDelimiterData()) {
        showStatusMessage(LM.get(L"status_invalid_column_or_delimiter"), MessageStatus::Error);
        return;
    }

    // Get Match Case setting from panel and store it
    _duplicateMatchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);

    // Store scan criteria for validation rescan before delete
    _duplicateScanColumns = columnDelimiterData.columns;
    _duplicateScanDelimiter = columnDelimiterData.extendedDelimiter;

    // Bookmarks follow the setting at scan time
    const bool bookmarks = getSettings().duplicateBookmarksEnabled;

    // Perform the scan (this calls findAllDelimitersInDocument internally)
    if (!scanForDuplicates()) {
        // No duplicates found or no data - message already shown by scanForDuplicates
        return;
    }

    // Apply visual marking
    applyDuplicateMarks(bookmarks);

    // Show dialog asking whether to delete (only if requested)
    if (showDialog) {
        showDeleteDuplicatesDialog();
    }
}

bool MultiReplace::scanForDuplicates()
{
    // Ensure delimiter positions are current
    findAllDelimitersInDocument();

    // The empty last line a final line break leaves is no row
    const size_t lineCount = csvRowsEnd();
    if (lineCount <= CSVheaderLinesCount) {
        showStatusMessage(LM.get(L"status_no_data_for_duplicates"), MessageStatus::Info);
        return false;
    }

    // Extract column data for comparison (reuse existing infrastructure)
    std::vector<CombinedColumns> columnData = extractColumnData(CSVheaderLinesCount, lineCount);

    // Build comparison keys and find duplicates in single pass
    // Track count per key to identify groups
    std::unordered_map<std::string, std::pair<size_t, size_t>> keyInfo;  // key -> (firstLine, count)
    _markedDuplicateLines.clear();
    _markedDuplicateLines.reserve(lineCount / 4);

    const char KEY_SEP = '\x01';

    for (size_t dataIdx = 0; dataIdx < columnData.size(); ++dataIdx) {
        const size_t lineIdx = dataIdx + CSVheaderLinesCount;
        const auto& row = columnData[dataIdx];

        // Build comparison key
        std::string key;
        key.reserve(256);

        for (size_t colIdx = 0; colIdx < row.columns.size(); ++colIdx) {
            if (colIdx > 0) key += KEY_SEP;

            if (_duplicateMatchCase) {
                key += row.columns[colIdx].text;
            }
            else {
                key += StringUtils::toLowerUtf8(row.columns[colIdx].text);
            }
        }

        auto it = keyInfo.find(key);
        if (it == keyInfo.end()) {
            keyInfo[key] = { lineIdx, 1 };
        }
        else {
            it->second.second++;  // Increment count
            _markedDuplicateLines.push_back(lineIdx);
        }
    }

    // Count groups (keys with count > 1)
    _duplicateGroupCount = 0;
    for (const auto& kv : keyInfo) {
        if (kv.second.second > 1) {
            _duplicateGroupCount++;
        }
    }

    if (_markedDuplicateLines.empty()) {
        MessageBox(
            nppData._nppHandle,
            LM.getLPCW(L"status_no_duplicates_found"),
            LM.getLPCW(L"msgbox_title_delete_duplicates"),
            MB_OK | MB_ICONINFORMATION
        );
        return false;
    }

    return true;
}

bool MultiReplace::validateAndRescanIfNeeded()
{
    if (_markedDuplicateLines.empty() || _duplicateScanColumns.empty()) {
        return false;  // Nothing to validate
    }

    // Save original duplicate indices for comparison
    std::vector<size_t> originalIndices = _markedDuplicateLines;

    // Save current columnDelimiterData (user may have changed UI settings)
    auto savedColumns = columnDelimiterData.columns;
    auto savedDelimiter = columnDelimiterData.extendedDelimiter;
    auto savedInputColumns = columnDelimiterData.inputColumns;
    auto savedDelimiterLength = columnDelimiterData.delimiterLength;

    // Use stored scan criteria (from original scan)
    // Note: _duplicateMatchCase already contains the original Match Case setting
    columnDelimiterData.columns = _duplicateScanColumns;
    columnDelimiterData.extendedDelimiter = _duplicateScanDelimiter;
    columnDelimiterData.delimiterLength = _duplicateScanDelimiter.length();
    columnDelimiterData.inputColumns.clear();
    columnDelimiterData.inputColumns.assign(_duplicateScanColumns.begin(), _duplicateScanColumns.end());

    // Rescan delimiter positions with stored delimiter
    findAllDelimitersInDocument();

    // Rescan duplicates with stored criteria
    _markedDuplicateLines.clear();
    bool foundDuplicates = scanForDuplicates();

    // Restore original columnDelimiterData
    columnDelimiterData.columns = savedColumns;
    columnDelimiterData.extendedDelimiter = savedDelimiter;
    columnDelimiterData.inputColumns = savedInputColumns;
    columnDelimiterData.delimiterLength = savedDelimiterLength;

    // Check if rescan found same duplicates
    if (!foundDuplicates || _markedDuplicateLines != originalIndices) {
        // Document was modified - duplicates changed
        showStatusMessage(LM.get(L"status_document_modified_delete_cancelled"), MessageStatus::Error);

        // Clear all duplicate marks since they're no longer valid
        clearDuplicateMarks();

        return false;
    }

    return true;  // Duplicates unchanged, proceed with delete
}

void MultiReplace::applyDuplicateMarks(bool bookmarks)
{
    if (_markedDuplicateLines.empty()) return;

    const int indicId = indicatorFor(EditorIndicators::Kind::Duplicates);
    if (indicId < 0) {
        showStatusMessage(LM.get(L"status_no_free_indicator"), MessageStatus::Error);
        return;
    }

    int markerId = resolveBookmarkMarkerId();

    // If bookmarks enabled: clear ALL bookmarks first, then set new ones on duplicates
    if (bookmarks) {
        send(SCI_MARKERDELETEALL, markerId, 0);
        m_csvDocs.replacedBookmarks(static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)));
    }

    // Apply visual indicators and bookmarks; each fill reaches all plugins, which may change the current indicator
    const SciIndicators::Send doc = docSend();
    const SciIndicators::KeepCurrent keep(doc);
    for (size_t lineIdx : _markedDuplicateLines) {
        LRESULT lineStart = send(SCI_POSITIONFROMLINE, lineIdx, 0);
        LRESULT lineEnd = send(SCI_GETLINEENDPOSITION, lineIdx, 0);
        LRESULT lineLen = lineEnd - lineStart;

        if (lineLen > 0) {
            send(SCI_SETINDICATORCURRENT, indicId, 0);
            send(SCI_SETINDICATORVALUE, 1, 0);
            send(SCI_INDICATORFILLRANGE, lineStart, lineLen);
        }

        // Add bookmark if enabled
        if (bookmarks) {
            send(SCI_MARKERADD, static_cast<uptr_t>(lineIdx), static_cast<sptr_t>(markerId));
        }
    }

    // Force Scintilla to redraw/refresh the editor view
    ::InvalidateRect(_hScintilla, nullptr, FALSE);
}

// The whole document: the remembered rows may belong to a scan of another document
void MultiReplace::clearDuplicateIndicator()
{
    const int id = EditorIndicators::shared().peek(EditorIndicators::Kind::Duplicates);
    if (id < 0) return;
    const SciIndicators::Send doc = docSend();
    const SciIndicators::KeepCurrent keep(doc);
    send(SCI_SETINDICATORCURRENT, id, 0);
    send(SCI_INDICATORCLEARRANGE, 0, send(SCI_GETLENGTH, 0, 0));
}

// Bookmarks go only where Find Duplicates replaced them
void MultiReplace::clearDuplicateBookmarks()
{
    const auto bufferId = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
    if (m_csvDocs.takeReplacedBookmarks(bufferId)) {
        send(SCI_MARKERDELETEALL, resolveBookmarkMarkerId(), 0);
    }
}

void MultiReplace::clearDuplicateMarks()
{
    clearDuplicateIndicator();
    clearDuplicateBookmarks();

    _markedDuplicateLines.clear();
    _duplicateGroupCount = 0;

    // Reset stored scan criteria
    _duplicateScanColumns.clear();
    _duplicateScanDelimiter.clear();

    // Force Scintilla to redraw/refresh the editor view
    ::InvalidateRect(_hScintilla, nullptr, FALSE);
}

void MultiReplace::showDeleteDuplicatesDialog()
{
    const size_t duplicateCount = _markedDuplicateLines.size();
    const size_t groupCount = _duplicateGroupCount;

    // Get language strings
    std::wstring titleText = LM.get(L"msgbox_title_delete_duplicates");
    std::wstring questionText = LM.get(L"msgbox_duplicates_question");
    std::wstring statsText = LM.get(L"msgbox_duplicates_stats", { StringUtils::formatNumber(duplicateCount), StringUtils::formatNumber(groupCount) });
    std::wstring modeStr = _duplicateMatchCase ? LM.get(L"msgbox_duplicates_exact") : LM.get(L"msgbox_duplicates_ignoring");
    std::wstring modeText = LM.get(L"msgbox_duplicates_mode", { modeStr });
    std::wstring undoText = LM.get(L"msgbox_duplicates_undo");

    // Combine content: stats + mode + blank line + undo hint
    std::wstring contentText = statsText + L"\n" + modeText + L"\n\n" + undoText;

    std::wstring btnDeleteText = LM.get(L"msgbox_btn_delete_duplicates");
    std::wstring btnKeepText = LM.get(L"msgbox_btn_keep_marked");

    // Button IDs
    const int ID_BTN_DELETE = 100;
    const int ID_BTN_KEEP = 101;

    // Custom buttons with dynamic text
    TASKDIALOG_BUTTON buttons[] = {
        { ID_BTN_DELETE, btnDeleteText.c_str() },
        { ID_BTN_KEEP, btnKeepText.c_str() }
    };

    // Configure TaskDialog
    TASKDIALOGCONFIG tdc = { sizeof(TASKDIALOGCONFIG) };
    tdc.hwndParent = nppData._nppHandle;
    tdc.dwFlags = TDF_ALLOW_DIALOG_CANCELLATION | TDF_POSITION_RELATIVE_TO_WINDOW | TDF_SIZE_TO_CONTENT;
    tdc.pszWindowTitle = titleText.c_str();
    tdc.pszMainInstruction = questionText.c_str();
    tdc.pszContent = contentText.c_str();
    tdc.pszMainIcon = TD_WARNING_ICON;
    tdc.pButtons = buttons;
    tdc.cButtons = ARRAYSIZE(buttons);
    tdc.nDefaultButton = ID_BTN_KEEP;  // Safety: default to non-destructive action

    int nButtonPressed = 0;
    HRESULT hr = TaskDialogIndirect(&tdc, &nButtonPressed, nullptr, nullptr);

    if (SUCCEEDED(hr) && nButtonPressed == ID_BTN_DELETE) {
        deleteDuplicateLines();
    }
    // If Keep Marked, Cancel, or ESC: marks remain visible for user inspection
}

void MultiReplace::deleteDuplicateLines()
{
    if (_markedDuplicateLines.empty()) return;

    // Validate/rescan document state (may have changed while the dialog was open)
    if (!validateAndRescanIfNeeded()) {
        return;  // No duplicates found after rescan or validation failed
    }

    const size_t deleteCount = _markedDuplicateLines.size();

    // Clear visual marks first
    clearDuplicateIndicator();

    // Delete the marked duplicate lines
    runCsvWithFlowTabs(CsvOp::DeleteColumns, [&]() -> bool {
        // Suppress modification notifications during bulk line deletion.
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);

        // A document shown in both views still reports the deletions through the other view: the order follows them here only
        const bool tracking = isSortedColumn;
        ScopedFlag noTracking(isSortedColumn, false);

        ScopedUndoAction undo(*this);

        // Sort descending - delete from bottom to top to keep indices valid
        std::vector<size_t> linesToDelete = _markedDuplicateLines;
        std::sort(linesToDelete.begin(), linesToDelete.end(), std::greater<size_t>());

        for (size_t lineIdx : linesToDelete) {
            // Counted for each line: once the last line is gone, the line above it is the last
            const size_t totalLines = static_cast<size_t>(send(SCI_GETLINECOUNT, 0, 0));
            if (lineIdx >= totalLines) continue;

            LRESULT lineStart = send(SCI_POSITIONFROMLINE, lineIdx, 0);
            LRESULT lineEnd;

            if (lineIdx + 1 < totalLines) {
                lineEnd = send(SCI_POSITIONFROMLINE, lineIdx + 1, 0);
            }
            else {
                lineEnd = send(SCI_GETLINEENDPOSITION, lineIdx, 0);
                if (lineIdx > 0) {
                    lineStart = send(SCI_GETLINEENDPOSITION, lineIdx - 1, 0);
                }
            }

            LRESULT deleteLen = lineEnd - lineStart;
            if (deleteLen > 0) {
                send(SCI_DELETERANGE, lineStart, deleteLen, false);
            }

            if (tracking) LineOrder::deleted(originalLineOrder, lineIdx, 1);
        }

        send(SCI_SETMODEVENTMASK, savedEventMask, 0);
        return true;
        });

    // Clear all bookmarks if Find Duplicates set them
    clearDuplicateBookmarks();

    // Clear state
    _markedDuplicateLines.clear();
    _duplicateGroupCount = 0;

    // Show success message
    showStatusMessage(LM.get(L"status_duplicates_deleted", { std::to_wstring(deleteCount) }), MessageStatus::Success);
}

void MultiReplace::clearFlowTabsIfAny()
{
    pointerToScintilla();
    if (!_hScintilla) return;
    const ColumnTabs::Send view = directSend(_hScintilla);
    if (!m_flowTabs.aligned(view)) return;

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(_hScintilla);
        ScopedFlag noLog(isLoggingEnabled, false);
        m_flowTabs.switchOff(view, &ranges);
    }
    afterFlowTabsChange(ranges, false, false);
    showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
}

bool MultiReplace::runCsvWithFlowTabs(CsvOp op, const std::function<bool()>& body)
{
    if (lineDelimiterPositions.empty())
        findAllDelimitersInDocument();

    // Text-changing operations work on the text without padding
    const bool modifiesText =
        (op == CsvOp::Sort) || (op == CsvOp::DeleteColumns);
    const bool ok = modifiesText ? withFlowTabsLifted(body) : (body ? body() : true);

    findAllDelimitersInDocument();

    // Re-apply column highlighting after bulk CSV operation (sort, delete, etc.)
    // Indicators are destroyed by text modifications; delimiter positions were
    // already rescanned by findAllDelimitersInDocument() above.
    if (isColumnHighlighted) {
        reapplyColumnHighlighting();
    }

    return ok;
}

bool MultiReplace::showFlowTabsIntroDialog(bool& dontShowFlag) const
{
    // Localized strings (single body + checkbox; buttons from INI with fallback)
    const std::wstring body = LM.get(L"msgbox_flowtabs_intro_body");
    const std::wstring chkLabel = LM.get(L"msgbox_flowtabs_intro_checkbox");
    std::wstring okTxt = LM.get(L"msgbox_button_ok");     if (okTxt.empty())     okTxt = L"OK";
    std::wstring cancelTxt = LM.get(L"msgbox_button_cancel"); if (cancelTxt.empty()) cancelTxt = L"Cancel";
    const std::wstring title = LM.get(L"msgbox_title_info");

    if (body.empty())
        return true; // nothing to show

    // --- Build an in-memory DLGTEMPLATE (no .rc, USER32 only) ---
    // Layout (DLUs)
    const short W = 320, H = 96, Mx = 7, My = 7;
    const short Tw = W - 2 * Mx;
    const short Ch = 12, Bw = 60, Bh = 14, Bp = 6;
    const short Gt = 4, Gb = 4;
    const short ThMax = H - (2 * My + Bh + Ch + Gt + Gb);
    const short Th = (short)std::max<short>(40, ThMax);

    // Size the buffer safely (text length dominates)
    const size_t needBytes =
        1024 + // header/overhead
        (title.size() + 1 +
            body.size() + 1 +
            chkLabel.size() + 1 +
            okTxt.size() + 1 +
            cancelTxt.size() + 1) * sizeof(wchar_t);

    std::vector<BYTE> buf((std::max)(needBytes, (size_t)4096)); // min 4KB
    DLGTEMPLATE* dlg = reinterpret_cast<DLGTEMPLATE*>(buf.data());
    dlg->style = DS_SETFONT | WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_MODALFRAME;
    dlg->cdit = 4;  // STATIC, CHECKBOX, OK, Cancel
    dlg->x = 0; dlg->y = 0; dlg->cx = W; dlg->cy = H;

    BYTE* p = buf.data() + sizeof(DLGTEMPLATE);
    auto W16 = [&](WORD v) { *reinterpret_cast<WORD*>(p) = v; p += sizeof(WORD); };
    auto WSTR = [&](const std::wstring& s) {
        const size_t n = (s.size() + 1) * sizeof(wchar_t);
        memcpy(p, s.c_str(), n);
        p += n;
        };
    auto AL = [&]() {                 // correct DWORD align on x86/x64
        uintptr_t a = reinterpret_cast<uintptr_t>(p);
        a = (a + 3) & ~(uintptr_t)3;
        p = reinterpret_cast<BYTE*>(a);
        };

    // Menu=0, Class=0, Title
    W16(0); W16(0); WSTR(title.empty() ? L"" : title);
    // DS_SETFONT (point size + face name)
    W16(9); WSTR(L"Segoe UI");

    // Item 1: STATIC (multiline body)
    AL(); auto* it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | SS_LEFT | SS_NOPREFIX;
    it->dwExtendedStyle = 0;
    it->x = Mx; it->y = My; it->cx = Tw; it->cy = Th; it->id = 1001;
    p += sizeof(DLGITEMTEMPLATE);
    W16(0xFFFF); W16(0x0082); // STATIC class
    WSTR(body);
    W16(0); // no creation data

    // Item 2: CHECKBOX
    AL(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_AUTOCHECKBOX;
    it->dwExtendedStyle = 0;
    it->x = Mx; it->y = My + Th + 4; it->cx = Tw - 2; it->cy = Ch; it->id = 1002;
    p += sizeof(DLGITEMTEMPLATE);
    W16(0xFFFF); W16(0x0080); // BUTTON class
    WSTR(chkLabel.empty() ? L"" : chkLabel);
    W16(0);

    // Buttons (right aligned)
    const short By = H - My - Bh, BxC = W - Mx - Bw, BxO = BxC - Bw - Bp;

    // Item 3: OK
    AL(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_DEFPUSHBUTTON;
    it->dwExtendedStyle = 0;
    it->x = BxO; it->y = By; it->cx = Bw; it->cy = Bh; it->id = IDOK;
    p += sizeof(DLGITEMTEMPLATE);
    W16(0xFFFF); W16(0x0080); // BUTTON
    WSTR(okTxt);
    W16(0);

    // Item 4: Cancel
    AL(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON;
    it->dwExtendedStyle = 0;
    it->x = BxC; it->y = By; it->cx = Bw; it->cy = Bh; it->id = IDCANCEL;
    p += sizeof(DLGITEMTEMPLATE);
    W16(0xFFFF); W16(0x0080); // BUTTON
    WSTR(cancelTxt);
    W16(0);

    struct Payload { bool* pDont; } payload{ const_cast<bool*>(&dontShowFlag) };

    auto DlgProc = [](HWND h, UINT m, WPARAM w, LPARAM l) -> INT_PTR {
        auto* pay = reinterpret_cast<Payload*>(::GetWindowLongPtrW(h, GWLP_USERDATA));
        switch (m) {
        case WM_INITDIALOG:
            ::SetWindowLongPtrW(h, GWLP_USERDATA, l);
            return TRUE;
        case WM_COMMAND:
            if (LOWORD(w) == IDOK || LOWORD(w) == IDCANCEL) {
                if (LOWORD(w) == IDOK && pay && pay->pDont) {
                    *pay->pDont = (BST_CHECKED == ::IsDlgButtonChecked(h, 1002));
                }
                ::EndDialog(h, LOWORD(w));
                return TRUE;
            }
            break;
        }
        return FALSE;
        };

    const INT_PTR rc = ::DialogBoxIndirectParamW(_hInst, dlg, _hSelf, (DLGPROC)DlgProc, (LPARAM)&payload);
    return (rc == IDOK);
}

ViewState MultiReplace::saveViewState() const {
    ViewState s{};
    s.firstVisibleLine = static_cast<int>(send(SCI_GETFIRSTVISIBLELINE));
    s.xOffset = static_cast<int>(send(SCI_GETXOFFSET));
    s.caret = (Sci_Position)send(SCI_GETCURRENTPOS);
    s.anchor = (Sci_Position)send(SCI_GETANCHOR);
    s.wrapMode = static_cast<int>(send(SCI_GETWRAPMODE));
    return s;
}

void MultiReplace::restoreViewStateExact(const ViewState& s) {
    // restore selection/caret first to avoid re-centering side effects
    send(SCI_SETSEL, s.anchor, s.caret);
    send(SCI_SETXOFFSET, s.xOffset, 0);

    const int curFirst = static_cast<int>(send(SCI_GETFIRSTVISIBLELINE));
    if (curFirst != s.firstVisibleLine) {
        send(SCI_LINESCROLL, 0, s.firstVisibleLine - curFirst);
    }
}

#pragma endregion

#pragma region CSV Sort

std::vector<CombinedColumns> MultiReplace::extractColumnData(SIZE_T startLine, SIZE_T endLine)
{
    std::vector<CombinedColumns> combinedData;
    const size_t numLines = endLine - startLine;
    combinedData.reserve(numLines);

    // ============================================================
    // OPTIMIZATION: Pre-cache all line positions
    // ============================================================
    std::vector<LRESULT> lineStarts(numLines);
    for (SIZE_T i = startLine; i < endLine; ++i) {
        lineStarts[i - startLine] = send(SCI_POSITIONFROMLINE, i, 0);
    }

    // Typed columns past the widest line are empty in every row: left out, they change no comparison
    const std::vector<int> columns = CsvLine::columnsWithin(columnDelimiterData.inputColumns, maxFieldCount(startLine, endLine));
    const size_t numColumns = columns.size();

    for (SIZE_T i = startLine; i < endLine; ++i) {
        const size_t lineIdx = i - startLine;
        const auto& lineInfo = lineDelimiterPositions[i];

        // Use cached line start position
        const LRESULT lineStartPos = lineStarts[lineIdx];
        const LRESULT lineEndPos = lineStartPos + lineInfo.lineLength;

        // Read the entire line content in one call
        const size_t currentLineLength = static_cast<size_t>(lineInfo.lineLength);
        lineBuffer.resize(currentLineLength + 1, '\0');

        {
            Sci_TextRangeFull tr;
            tr.chrg.cpMin = lineStartPos;
            tr.chrg.cpMax = lineEndPos;
            tr.lpstrText = lineBuffer.data();
            send(SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&tr));
        }

        CombinedColumns rowData;
        rowData.columns.resize(numColumns);

        for (size_t columnIndex = 0; columnIndex < numColumns; ++columnIndex) {
            const SIZE_T columnNumber = columns[columnIndex];

            // Determine start position of this column
            LRESULT startPos;
            if (columnNumber == 1) {
                startPos = lineStartPos;
            }
            else if (columnNumber - 2 < lineInfo.positions.size()) {
                startPos = lineStartPos + lineInfo.positions[columnNumber - 2].offsetInLine
                    + columnDelimiterData.delimiterLength;
            }
            else {
                continue; // Skip invalid columns
            }

            // Determine end position
            LRESULT endPos;
            if (columnNumber - 1 < lineInfo.positions.size()) {
                endPos = lineStartPos + lineInfo.positions[columnNumber - 1].offsetInLine;
            }
            else {
                endPos = lineEndPos;
            }

            // Map to local offsets in line buffer
            const size_t localStart = static_cast<size_t>(startPos - lineStartPos);
            const size_t localEnd = static_cast<size_t>(endPos - lineStartPos);

            // Extract column text
            if (localStart < localEnd && localEnd <= currentLineLength) {
                const size_t colSize = localEnd - localStart;
                std::string columnText(lineBuffer.data() + localStart, colSize);

                // Remove trailing newlines
                while (!columnText.empty() && (columnText.back() == '\n' || columnText.back() == '\r')) {
                    columnText.pop_back();
                }

                rowData.columns[columnIndex].text = std::move(columnText);
            }
        }

        combinedData.push_back(std::move(rowData));
    }

    // detectNumericColumns is called by sortRowsByColumn after sanitization
    // to avoid duplicate processing.

    return combinedData;
}

// The most fields of a line in [startLine, endLine): a line with k delimiters has k + 1
size_t MultiReplace::maxFieldCount(SIZE_T startLine, SIZE_T endLine) const
{
    size_t most = 0;
    for (SIZE_T i = startLine; i < endLine && i < lineDelimiterPositions.size(); ++i) {
        most = (std::max)(most, lineDelimiterPositions[i].positions.size() + 1);
    }
    return most;
}

// The rows end before the empty last line a final line break leaves
size_t MultiReplace::csvRowsEnd() const
{
    const size_t lineCount = lineDelimiterPositions.size();
    return (lineCount > CSVheaderLinesCount + 1 && lineDelimiterPositions.back().lineLength == 0) ? lineCount - 1 : lineCount;
}

void MultiReplace::sortRowsByColumn(SortDirection sortDirection)
{
    // Validate CSV delimiter config
    if (!columnDelimiterData.isValid()) {
        showStatusMessage(LM.get(L"status_invalid_column_or_delimiter"), MessageStatus::Error);
        return;
    }

    // Run under the ETabs layer (handles PAD remove/reinsert or VIS re-apply)
    runCsvWithFlowTabs(CsvOp::Sort, [&]() -> bool {
        ScopedUndoAction undo(*this);

        const size_t lineCount = lineDelimiterPositions.size();
        if (lineCount <= CSVheaderLinesCount) {
            return true; // Nothing to sort
        }

        // Build initial order
        std::vector<size_t> tempOrder(lineCount);
        std::iota(tempOrder.begin(), tempOrder.end(), 0);

        // Extract columns after headers (detectNumericColumns is called inside)
        std::vector<CombinedColumns> combinedData =
            extractColumnData(CSVheaderLinesCount, lineCount);

        // Sanitize in-place (no copy!) and prepare for sorting
        auto sanitize = [](std::string& s) {
            if (s.empty()) return;
            size_t b = 0, e = s.size();
            while (b < e && (s[b] == ' ' || s[b] == '\t')) ++b;
            while (e > b && (s[e - 1] == ' ' || s[e - 1] == '\t')) --e;
            if (e < s.size()) s.erase(e);
            if (b > 0) s.erase(0, b);
            };

        // Sanitize and re-detect numeric (single pass, in-place)
        for (auto& row : combinedData) {
            for (auto& col : row.columns) {
                sanitize(col.text);
                col.isNumeric = false;
                col.numericValue = 0.0;
            }
        }
        detectNumericColumns(combinedData);  // Single call with wstring caching

        // A line break at the end leaves an empty last line: it stays last
        const size_t sortEnd = csvRowsEnd();

        // Stable sort preserves original document order for rows with equal keys
        std::stable_sort(tempOrder.begin() + CSVheaderLinesCount, tempOrder.begin() + sortEnd,
            [&](size_t a, size_t b) {
                const size_t ia = a - CSVheaderLinesCount;
                const size_t ib = b - CSVheaderLinesCount;
                const auto& ra = combinedData[ia];
                const auto& rb = combinedData[ib];

                for (size_t colIndex = 0; colIndex < ra.columns.size(); ++colIndex) {
                    const int cmp = compareColumnValue(ra.columns[colIndex], rb.columns[colIndex]);
                    if (cmp != 0)
                        return (sortDirection == SortDirection::Ascending) ? (cmp < 0) : (cmp > 0);
                }
                return false; // Keep original order
            }
        );

        // The original order goes along with the lines
        LineOrder::moved(originalLineOrder, tempOrder);

        // Apply new order in editor; from now on inserted and deleted lines are followed
        reorderLinesInScintilla(tempOrder);
        isSortedColumn = true;

        return true;
        });
}

void MultiReplace::reorderLinesInScintilla(const std::vector<size_t>& sortedIndex) {
    const std::string lineBreak = getEOLStyle();
    const size_t lineCount = sortedIndex.size();

    // Written anew as a whole: the column data is read again afterwards and the caller sets the original order
    ScopedFlag noLog(isLoggingEnabled, false);
    ScopedFlag noTracking(isSortedColumn, false);

    // ============================================================
    // OPTIMIZATION: Read entire document once, then extract lines
    // ============================================================
    const Sci_Position docLen = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    std::string fullText(static_cast<size_t>(docLen) + 1, '\0');
    send(SCI_GETTEXT, static_cast<WPARAM>(docLen + 1), reinterpret_cast<sptr_t>(fullText.data()));
    fullText.resize(static_cast<size_t>(docLen));

    // Pre-cache all line positions
    std::vector<Sci_Position> lineStarts(lineCount);
    std::vector<Sci_Position> lineEnds(lineCount);
    for (size_t i = 0; i < lineCount; ++i) {
        lineStarts[i] = static_cast<Sci_Position>(send(SCI_POSITIONFROMLINE, i, 0));
        lineEnds[i] = static_cast<Sci_Position>(send(SCI_GETLINEENDPOSITION, i, 0));
    }

    // Calculate total size needed
    size_t totalSize = 0;
    for (size_t i = 0; i < lineCount; ++i) {
        const size_t idx = sortedIndex[i];
        totalSize += static_cast<size_t>(lineEnds[idx] - lineStarts[idx]);
        if (i < lineCount - 1) {
            totalSize += lineBreak.size();
        }
    }

    // Build combined lines using pre-read document
    std::string combinedLines;
    combinedLines.reserve(totalSize);

    for (size_t i = 0; i < lineCount; ++i) {
        const size_t idx = sortedIndex[i];
        const Sci_Position start = lineStarts[idx];
        const Sci_Position end = lineEnds[idx];

        if (end > start && static_cast<size_t>(start) < fullText.size()) {
            size_t len = static_cast<size_t>(end - start);
            if (static_cast<size_t>(start) + len > fullText.size()) {
                len = fullText.size() - static_cast<size_t>(start);
            }
            combinedLines.append(fullText, static_cast<size_t>(start), len);
        }

        if (i < lineCount - 1) {
            combinedLines += lineBreak;
        }
    }

    // Clear and re-insert
    send(SCI_CLEARALL);
    send(SCI_APPENDTEXT, combinedLines.length(), reinterpret_cast<sptr_t>(combinedLines.c_str()));
}

// Lines back in their original order: lines inserted while sorted come last, an empty last line stays last
bool MultiReplace::restoreOriginalLineOrder(const std::vector<size_t>& originalOrder) {
    const size_t lineCount = static_cast<size_t>(send(SCI_GETLINECOUNT, 0, 0));
    if (originalOrder.size() != lineCount) {
        return false;
    }
    const bool emptyLastLine = send(SCI_LINELENGTH, lineCount - 1, 0) == 0;
    reorderLinesInScintilla(LineOrder::restored(originalOrder, emptyLastLine));
    return true;
}

void MultiReplace::UpdateSortButtonSymbols() {
    HWND hwndAscButton = GetDlgItem(_hSelf, IDC_COLUMN_SORT_ASC_BUTTON);
    HWND hwndDescButton = GetDlgItem(_hSelf, IDC_COLUMN_SORT_DESC_BUTTON);

    switch (currentSortState) {
    case SortDirection::Unsorted:
        SetWindowText(hwndAscButton, symbolSortAsc);
        SetWindowText(hwndDescButton, symbolSortDesc);
        break;
    case SortDirection::Ascending:
        SetWindowText(hwndAscButton, symbolSortAscUnsorted);
        SetWindowText(hwndDescButton, symbolSortDesc);
        break;
    case SortDirection::Descending:
        SetWindowText(hwndAscButton, symbolSortAsc);
        SetWindowText(hwndDescButton, symbolSortDescUnsorted);
        break;
    }
}

void MultiReplace::handleSortStateAndSort(SortDirection direction) {

    if (!validateDelimiterData()) {
        return;
    }

    // Lines added or removed past the change notifications (Replace All): the original order no longer fits
    if (isSortedColumn && originalLineOrder.size() != static_cast<size_t>(send(SCI_GETLINECOUNT, 0, 0))) {
        endSortState();
        showStatusMessage(LM.get(L"status_sort_order_lost"), MessageStatus::Error);
        return;
    }

    // Snapshot view state once for this sort/unsort toggle
    const ViewState vs = saveViewState();

    if ((direction == SortDirection::Ascending && currentSortState == SortDirection::Ascending) ||
        (direction == SortDirection::Descending && currentSortState == SortDirection::Descending)) {
        isSortedColumn = false; //Disable logging of changes
        if (!originalLineOrder.empty()) {
            runCsvWithFlowTabs(CsvOp::Sort, [&]() -> bool {
                ScopedUndoAction undo(*this);
                return restoreOriginalLineOrder(originalLineOrder);
                });
        }
        currentSortState = SortDirection::Unsorted;
        originalLineOrder.clear();
    }
    else {
        currentSortState = (direction == SortDirection::Ascending) ? SortDirection::Ascending : SortDirection::Descending;
        if (columnDelimiterData.isValid()) {
            sortRowsByColumn(direction);
        }
    }
    // Restore view state so the viewport stays on the same top line
    restoreViewStateExact(vs);

    // Show status message
    if (currentSortState == SortDirection::Unsorted) {
        showStatusMessage(LM.get(L"status_sort_restored"), MessageStatus::Success);
    }
    else {
        showStatusMessage(LM.get(L"status_rows_sorted"), MessageStatus::Success);
    }
    noteCsvText();
}

// The original order follows the lines inserted and deleted in its own document, in any scope
void MultiReplace::followLineOrder(const SCNotification* notifyCode) {
    if (!isSortedColumn || notifyCode->linesAdded == 0) return;
    const HWND view = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (m_csvDocument == 0 || static_cast<std::intptr_t>(::SendMessage(view, SCI_GETDOCPOINTER, 0, 0)) != m_csvDocument) return;

    // Everything deleted, as when the sort is undone: no order is left to go back to
    if ((notifyCode->modificationType & SC_MOD_DELETETEXT) && ::SendMessage(view, SCI_GETLENGTH, 0, 0) == 0) {
        endSortState();
        return;
    }

    const Sci_Position line = static_cast<Sci_Position>(::SendMessage(view, SCI_LINEFROMPOSITION, notifyCode->position, 0));
    const bool atLineStart = notifyCode->position == static_cast<Sci_Position>(::SendMessage(view, SCI_POSITIONFROMLINE, line, 0));
    const auto lineEnd = [&](Sci_Position l) { return static_cast<Sci_Position>(::SendMessage(view, SCI_GETLINEENDPOSITION, l, 0)); };
    const size_t count = static_cast<size_t>(std::abs(notifyCode->linesAdded));

    // A change that starts inside a line keeps that line; text that fills an empty line keeps it as its first line
    if (notifyCode->modificationType & SC_MOD_INSERTTEXT) {
        const bool intoEmptyLine = lineEnd(line + notifyCode->linesAdded) == notifyCode->position + notifyCode->length;
        LineOrder::inserted(originalLineOrder, static_cast<size_t>(atLineStart && !intoEmptyLine ? line : line + 1), count);
        return;
    }
    LineOrder::deleted(originalLineOrder, static_cast<size_t>(atLineStart ? line : line + 1), count);

    // Whole lines up to the end of a line's text, as when a block of lines is replaced: the line left empty is new
    const char* text = notifyCode->text;
    const bool toLineEnd = text && notifyCode->length > 0
        && text[notifyCode->length - 1] != '\n' && text[notifyCode->length - 1] != '\r';
    if (atLineStart && toLineEnd && lineEnd(line) == notifyCode->position) {
        LineOrder::renewed(originalLineOrder, static_cast<size_t>(line));
    }
}

// The text stays as it is, the sort buttons go back to unsorted
void MultiReplace::endSortState() {
    originalLineOrder.clear();
    currentSortState = SortDirection::Unsorted;
    isSortedColumn = false;
    UpdateSortButtonSymbols();
}

void MultiReplace::detectNumericColumns(std::vector<CombinedColumns>& data)
{
    if (data.empty()) return;
    const size_t colCount = data[0].columns.size();

    for (size_t col = 0; col < colCount; ++col) {
        for (auto& row : data) {
            ColumnValue& cv = row.columns[col];

            // Skip empty fields
            if (cv.text.empty()) {
                cv.textW.clear();
                continue;
            }

            // Try numeric classification (modifies cv.text in-place only if numeric)
            if (normalizeAndValidateNumber(cv.text)) {
                cv.isNumeric = true;
                cv.numericValue = std::stod(cv.text);
            }

            // Cache wide string for string comparison (done once, not per-compare)
            cv.textW = Encoding::utf8ToWString(cv.text);
        }
    }
}

int MultiReplace::compareColumnValue(const ColumnValue& left, const ColumnValue& right)
{
    // If one is numeric and the other is not, numeric values come first
    if (left.isNumeric != right.isNumeric) {
        return left.isNumeric ? -1 : 1;
    }

    // If both are numeric, compare numerical values
    if (left.isNumeric) {
        if (left.numericValue < right.numericValue) return -1;
        if (left.numericValue > right.numericValue) return 1;
        return 0;
    }

    // Use cached wide strings (no conversion during sort!)
    return lstrcmpiW(left.textW.c_str(), right.textW.c_str());
}

#pragma endregion

#pragma region Scope

bool MultiReplace::parseColumnAndDelimiterData() {
    // Retrieve data from dialog items
    std::wstring columnDataString = getTextFromDialogItem(_hSelf, IDC_COLUMN_NUM_EDIT);
    std::wstring delimiterData = getTextFromDialogItem(_hSelf, IDC_DELIMITER_EDIT);
    std::wstring quoteCharString = getTextFromDialogItem(_hSelf, IDC_QUOTECHAR_EDIT);

    // Remove invalid delimiter characters (\n, \r)
    std::vector<std::wstring> stringsToRemove = { L"\\n", L"\\r" };
    for (const auto& strToRemove : stringsToRemove) {
        std::wstring::size_type pos = 0;
        while ((pos = delimiterData.find(strToRemove, pos)) != std::wstring::npos) {
            delimiterData.erase(pos, strToRemove.length());
        }
    }

    // Convert delimiter and quote character to standard strings
    std::string extendedDelimiter = convertAndExtendW(delimiterData, true);
    std::string quoteCharConverted = convertAndExtendW(quoteCharString, false);

    // Check for changes BEFORE modifying existing values
    // Cannot be used in LUA as it is Scintilla encoded and not UTF8
    bool delimiterChanged = (columnDelimiterData.extendedDelimiter != extendedDelimiter);
    bool quoteCharChanged = (columnDelimiterData.quoteChar != quoteCharConverted);

    // Trim leading and trailing commas from column data
    columnDataString.erase(0, columnDataString.find_first_not_of(L','));
    columnDataString.erase(columnDataString.find_last_not_of(L',') + 1);

    // Ensure that columnDataString and delimiter are not empty
    if (columnDataString.empty() || delimiterData.empty()) {
        showStatusMessage(LM.get(L"status_missing_column_or_delimiter_data"), MessageStatus::Error);
        return false;
    }

    // Use parseNumberRanges() to process column data
    const std::vector<NumberRanges::Range> columnRanges = parseNumberRanges(columnDataString,
        ColumnDelimiterData::kMaxColumn, LM.get(L"status_invalid_range_in_column_data"));
    if (columnRanges.empty()) return false; // Abort if parsing failed
    std::vector<int> parsedColumns = NumberRanges::expand(columnRanges);

    // Convert parsedColumns to set for uniqueness
    std::set<int> uniqueColumns(parsedColumns.begin(), parsedColumns.end());

    // Validate delimiter
    if (extendedDelimiter.empty()) {
        showStatusMessage(LM.get(L"status_extended_delimiter_empty"), MessageStatus::Error);
        return false;
    }

    // Validate quote character
    if (!quoteCharString.empty() && (quoteCharString.length() != 1 ||
        !(quoteCharString[0] == L'"' || quoteCharString[0] == L'\''))) {
        showStatusMessage(LM.get(L"status_invalid_quote_character"), MessageStatus::Error);
        return false;
    }

    // Check if columns have changed BEFORE updating stored data
    bool columnChanged = (columnDelimiterData.columns != uniqueColumns);

    // Update columnDelimiterData values
    columnDelimiterData.delimiterChanged = delimiterChanged;
    columnDelimiterData.quoteCharChanged = quoteCharChanged;
    columnDelimiterData.columnChanged = columnChanged;

    columnDelimiterData.inputColumns = std::move(parsedColumns);
    columnDelimiterData.columns = std::move(uniqueColumns);
    columnDelimiterData.extendedDelimiter = std::move(extendedDelimiter);
    columnDelimiterData.delimiterLength = columnDelimiterData.extendedDelimiter.length();
    columnDelimiterData.quoteChar = std::move(quoteCharConverted);

    return true;
}

bool MultiReplace::validateDelimiterData() {
    if (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED) {
        return parseColumnAndDelimiterData();
    }

    return true;
}

// Column mode in a run: the delimiters of the bound document (hidden buffer, attached open
// document, or the editor document a run returns to), settings converted to its codepage. The editor's
// column state (document switch, highlighting) is not touched; handleDelimiterPositions would rebind to the editor.
bool MultiReplace::loadDelimitersForScan() {
    if (!parseColumnAndDelimiterData()) {
        return false;
    }
    findAllDelimitersInDocument();
    return true;
}

// After a run over other documents the cached delimiters and the change log
// describe a foreign document. The editor's column state stays untouched.
void MultiReplace::discardDelimiterSnapshot() {
    lineDelimiterPositions.clear();
    invalidateCsvRowCache();
    logChanges.clear();
    isLoggingEnabled = false;
    textModified = false;
    _delimiterPositionsStale = true;
}

void MultiReplace::findAllDelimitersInDocument() {

    lineDelimiterPositions.clear();
    invalidateCsvRowCache();

    textModified = false;
    _delimiterPositionsStale = false;
    logChanges.clear();
    isLoggingEnabled = true;

    LRESULT totalLines = send(SCI_GETLINECOUNT, 0, 0);

    lineDelimiterPositions.reserve(totalLines);

    // Find and store delimiter positions for each line
    for (LRESULT line = 0; line < totalLines; ++line) {
        findDelimitersInLine(line);
    }

    lineBuffer.shrink_to_fit();
    logChanges.clear();

}

// The delimiters of one line, read from its own text
LineInfo MultiReplace::readDelimitersInLine(LRESULT line) {
    // Initialize line information
    LineInfo lineInfo;

    // Pre-reserve from the first line's column count (fewer reallocations for uniform CSVs)
    if (!lineDelimiterPositions.empty() && !lineDelimiterPositions[0].positions.empty()) {
        lineInfo.positions.reserve(lineDelimiterPositions[0].positions.size());
    }

    // Get line length
    LRESULT lineLength = send(SCI_LINELENGTH, line, 0);
    lineInfo.lineLength = lineLength;

    // Ensure buffer is large enough
    if (lineBuffer.size() < static_cast<size_t>(lineLength + 1))
        lineBuffer.resize(lineLength + 1);

    // Read line into buffer and create a string view
    send(SCI_GETLINE, line, reinterpret_cast<sptr_t>(lineBuffer.data()));
    std::string_view lineContent(lineBuffer.data(), static_cast<size_t>(lineLength));

    // Delimiters outside quotes, the rule Flow Tabs follow as well
    const char quote = columnDelimiterData.quoteChar.empty() ? '\0' : columnDelimiterData.quoteChar[0];
    CsvLine::forEachDelimiter(lineContent, columnDelimiterData.extendedDelimiter, quote, [&](size_t pos) {
        lineInfo.positions.push_back({ static_cast<LRESULT>(pos) });
    });
    return lineInfo;
}

void MultiReplace::findDelimitersInLine(LRESULT line) {
    LineInfo lineInfo = readDelimitersInLine(line);

    // Store line info in vector
    if (line < static_cast<LRESULT>(lineDelimiterPositions.size()))
        lineDelimiterPositions[line] = std::move(lineInfo);
    else {
        lineDelimiterPositions.resize(line + 1);
        lineDelimiterPositions[line] = std::move(lineInfo);
    }
}

ColumnInfo MultiReplace::getColumnInfo(LRESULT startPosition) {
    if (columnDelimiterData.columns.empty() ||
        columnDelimiterData.extendedDelimiter.empty() ||
        lineDelimiterPositions.empty())
    {
        return { 0, 0, 0 };
    }

    // Determine how many lines are in Scintilla
    LRESULT totalLines = send(SCI_GETLINECOUNT, 0, 0);

    // Determine which line in Scintilla corresponds to startPosition
    LRESULT startLine = send(SCI_LINEFROMPOSITION, startPosition, 0);
    SIZE_T  startColumnIndex = 1;

    // Check if the line index is valid in lineDelimiterPositions
    LRESULT listSize = static_cast<LRESULT>(lineDelimiterPositions.size());
    if (startLine < totalLines && startLine < listSize) {
        const auto& lineInfo = lineDelimiterPositions[startLine];
        const auto& linePositions = lineInfo.positions;

        // Calculate absolute start of this line
        LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, startLine, 0);

        SIZE_T i = 0;
        for (; i < linePositions.size(); ++i) {
            // Absolute position of the i-th delimiter
            LRESULT delimAbsPos = lineStartPos + linePositions[i].offsetInLine;

            // If the caret is before or exactly on this delimiter, we've found our column
            if (startPosition <= delimAbsPos) {
                startColumnIndex = i + 1; // 1-based column
                break;
            }
        }

        // If we did not break, the caret is beyond the last delimiter => last column
        if (i == linePositions.size()) {
            startColumnIndex = linePositions.size() + 1;
        }
    }

    return { totalLines, startLine, startColumnIndex };
}

// Raw byte ranges between delimiters for a line (no quote handling),
// from lineDelimiterPositions. Shared by readCurrentRowColumnBy*.
bool MultiReplace::extractColumnsForLine(LRESULT line,
    std::vector<std::string>& out) const
{
    out.clear();

    if (line < 0 || line >= static_cast<LRESULT>(lineDelimiterPositions.size()))
        return false;

    const auto& lineInfo = lineDelimiterPositions[line];
    const LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, line, 0);
    const LRESULT lineEndPos = lineStartPos + lineInfo.lineLength;
    const size_t lineLen = static_cast<size_t>(lineInfo.lineLength);
    const size_t delimLen = columnDelimiterData.delimiterLength;

    // Reuse a single line-bytes buffer across calls. Capacity grows
    // monotonically with the largest line seen; subsequent calls on
    // shorter lines reuse the existing allocation.
    if (_csvLineBuffer.size() < lineLen + 1)
        _csvLineBuffer.resize(lineLen + 1);
    char* const buf = _csvLineBuffer.data();
    {
        Sci_TextRangeFull tr;
        tr.chrg.cpMin = lineStartPos;
        tr.chrg.cpMax = lineEndPos;
        tr.lpstrText = buf;
        send(SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&tr));
    }

    const size_t numCols = lineInfo.positions.size() + 1;
    out.reserve(numCols);

    size_t fieldStart = 0;
    for (size_t i = 0; i < lineInfo.positions.size(); ++i) {
        const size_t fieldEnd = static_cast<size_t>(lineInfo.positions[i].offsetInLine);
        out.emplace_back(buf + fieldStart, fieldEnd - fieldStart);
        fieldStart = fieldEnd + delimLen;
    }
    // Last field: from past the last delimiter to end of line, with any
    // trailing CR/LF stripped (matches extractColumnData semantics).
    size_t fieldEnd = lineLen;
    while (fieldEnd > fieldStart
        && (buf[fieldEnd - 1] == '\n' || buf[fieldEnd - 1] == '\r'))
    {
        --fieldEnd;
    }
    out.emplace_back(buf + fieldStart,
        fieldEnd > fieldStart ? fieldEnd - fieldStart : 0);

    return true;
}

void MultiReplace::invalidateCsvRowCache() const
{
    _csvRowCacheLine = -1;
    _csvRowCacheColumns.clear();
    _csvHeaderMap.clear();
    _csvHeaderMapBuilt = false;
}

bool MultiReplace::ensureCsvHeaderMap() const
{
    if (_csvHeaderMapBuilt) return !_csvHeaderMap.empty();

    std::vector<std::string> headerCells;
    const bool ok = extractColumnsForLine(0, headerCells);
    _csvHeaderMapBuilt = true;  // cache outcome either way
    if (!ok) return false;

    for (size_t i = 0; i < headerCells.size(); ++i) {
        // First-wins on duplicate header names (Pandas-style).
        _csvHeaderMap.emplace(headerCells[i], static_cast<int>(i + 1));
    }
    return !_csvHeaderMap.empty();
}

LRESULT MultiReplace::adjustForegroundForDarkMode(LRESULT textColor, LRESULT backgroundColor) {
    // Extract RGB components from text color
    int redText = (textColor & 0xFF);
    int greenText = ((textColor >> 8) & 0xFF);
    int blueText = ((textColor >> 16) & 0xFF);

    // Extract RGB components from background color
    int redBg = (backgroundColor & 0xFF);
    int greenBg = ((backgroundColor >> 8) & 0xFF);
    int blueBg = ((backgroundColor >> 16) & 0xFF);

    // Blend with background color to improve contrast
    float blendFactor = 0.8f;  // Higher value = stronger tint from background
    redText = static_cast<int>(redText * (1.0f - blendFactor) + redBg * blendFactor);
    greenText = static_cast<int>(greenText * (1.0f - blendFactor) + greenBg * blendFactor);
    blueText = static_cast<int>(blueText * (1.0f - blendFactor) + blueBg * blendFactor);

    // Increase brightness for better readability
    float brightnessBoost = 1.9f;  // Higher value = lighter text
    redText = std::min(255, static_cast<int>(redText * brightnessBoost));
    greenText = std::min(255, static_cast<int>(greenText * brightnessBoost));
    blueText = std::min(255, static_cast<int>(blueText * brightnessBoost));

    // Reconstruct adjusted color
    return (blueText << 16) | (greenText << 8) | redText;
}

void MultiReplace::initializeColumnStyles() {

    ::SendMessage(nppData._nppHandle, NPPM_MENUCOMMAND, 0, IDM_LANG_TEXT);
    applyColumnStyleColors(_hScintilla);
}

// The colors of the column styles in a view; Notepad++ resets them when it activates a document or applies a theme
void MultiReplace::applyColumnStyleColors(HWND hSci) {
    // The editor theme picks the light or dark columns, Notepad++'s dark mode only sets the interface
    const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(hSci);
    const auto& columnColors = theme.dark ? darkModeColumnColors : lightModeColumnColors;

    for (SIZE_T column = 0; column < hColumnStyles.size(); ++column) {
        long bgColor = columnColors[column % columnColors.size()];
        const EditorPalette::Color text = theme.dark
            ? static_cast<EditorPalette::Color>(adjustForegroundForDarkMode(theme.text, bgColor)) : theme.text;

        ::SendMessage(hSci, SCI_STYLESETBACK, hColumnStyles[column], bgColor);
        ::SendMessage(hSci, SCI_STYLESETFORE, hColumnStyles[column], EditorPalette::readable(text, static_cast<EditorPalette::Color>(bgColor)));
    }
}

void MultiReplace::handleHighlightColumnsInDocument() {
    if (!validateDelimiterData()) {
        return;
    }

    // --- Viewport snapshot (vertical + horizontal + selection)
    const ViewState vs = saveViewState();

    initializeColumnStyles();
    LRESULT totalLines = static_cast<LRESULT>(lineDelimiterPositions.size());

    for (LRESULT line = 0; line < totalLines; ++line) {
        highlightColumnsInLine(line);
    }

    if (!lineDelimiterPositions.empty()) {
        LRESULT startPosition = send(SCI_GETCURRENTPOS, 0, 0);
        showStatusMessage(LM.get(L"status_actual_position", { addLineAndColumnMessage(startPosition) }), MessageStatus::Success);
    }

    isColumnHighlighted = true;
    isCaretPositionEnabled = true;
    noteHighlight();

    // --- Viewport restore
    restoreViewStateExact(vs);
}

// A document cycle drops what the view holds: the per-line flow tab stops, and
// the column styles, which Notepad++ redefines per language on every activation
// (ScintillaEditView::activateBuffer -> defineDocType). Rebuild both for the
// document the cycle returned to; the aligned padding itself is text and stays.
void MultiReplace::restoreColumnVisuals() {
    const bool aligned = _hScintilla && m_flowTabs.aligned(directSend(_hScintilla));
    if (!aligned && !isColumnHighlighted) return;

    if (aligned)
        m_flowTabs.restoreStops(directSend(_hScintilla));

    // The run converted the delimiter last for its last document, maybe into another codepage
    if (!loadDelimitersForScan()) return;

    if (isColumnHighlighted) {
        initializeColumnStyles();
        reapplyColumnHighlighting();
        noteHighlight();
    }
}

void MultiReplace::reapplyColumnHighlighting() {
    // Lightweight rehighlight: re-applies column indicators on all lines
    // without viewport save/restore, style re-init, or status message.
    // Use after bulk operations that invalidate indicators when
    // isColumnHighlighted is already true and styles are already set up.
    LRESULT totalLines = static_cast<LRESULT>(lineDelimiterPositions.size());
    for (LRESULT line = 0; line < totalLines; ++line) {
        highlightColumnsInLine(line);
    }
}

void MultiReplace::fixHighlightAtDocumentEnd() {
    if (!isColumnHighlighted) return;

    // Workaround: Highlight last lines to fix N++ bug causing loss of styling
    const LRESULT docLineCount = send(SCI_GETLINECOUNT, 0, 0);

    if (docLineCount >= 2) {
        highlightColumnsInLine(docLineCount - 2);
        highlightColumnsInLine(docLineCount - 1);
    }
}

// From the column data, or from the line's own text while the column data is not read
void MultiReplace::highlightColumnsInLine(LRESULT line) {
    if (line >= 0 && static_cast<size_t>(line) < lineDelimiterPositions.size())
        styleColumnsInLine(line, lineDelimiterPositions[line]);
    else
        styleColumnsInLine(line, readDelimitersInLine(line));
}

void MultiReplace::styleColumnsInLine(LRESULT line, const LineInfo& lineInfo) {
    // Skip empty lines
    if (lineInfo.lineLength == 0) {
        return;
    }

    // Cache frequently accessed values to avoid repeated member access
    const size_t lineLen = static_cast<size_t>(lineInfo.lineLength);
    const size_t styleCount = hColumnStyles.size();
    const SIZE_T delimLen = columnDelimiterData.delimiterLength;
    const size_t delimCount = lineInfo.positions.size();

    // Reuse style buffer - only grow if needed, then zero only the used portion
    if (styleBuffer.size() < lineLen) {
        styleBuffer.resize(lineLen);
    }
    std::fill_n(styleBuffer.data(), lineLen, char(0));

    // No delimiters + column 1 defined: style the whole line as column 1
    if (delimCount == 0 && columnDelimiterData.columns.count(1) > 0)
    {
        char style = static_cast<char>(hColumnStyles[0] & 0xFF);
        std::fill_n(styleBuffer.data(), lineLen, style);
    }
    else {
        // For each defined column, calculate the start and end offsets within the line; the columns
        // come in ascending order, so the first one past the line's last field ends the loop
        for (SIZE_T column : columnDelimiterData.columns) {
            if (column > delimCount + 1) break;

            size_t start = 0;
            size_t end = 0;

            if (column == 1) {
                start = 0;
            }
            else {
                start = static_cast<size_t>(lineInfo.positions[column - 2].offsetInLine) + delimLen;
            }

            if (column == delimCount + 1) {
                end = lineLen;
            }
            else {
                end = static_cast<size_t>(lineInfo.positions[column - 1].offsetInLine);
            }

            // Apply the style if the range is valid
            if (start < end && end <= lineLen) {
                char style = static_cast<char>(hColumnStyles[(column - 1) % styleCount] & 0xFF);
                std::fill_n(styleBuffer.data() + start, end - start, style);
            }
        }
    }

    // Determine the absolute starting position of the line in the document
    LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, line, 0);

    // Apply the computed styles to the document via Scintilla's API
    send(SCI_STARTSTYLING, lineStartPos, 0);
    send(SCI_SETSTYLINGEX, lineLen, reinterpret_cast<sptr_t>(styleBuffer.data()));
}

void MultiReplace::handleClearColumnMarks() {
    // Get the current buffer ID
    const auto currentBufferID = static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));

    // If the tab was not highlighted, exit early
    if (!m_csvDocs.highlighted(currentBufferID)) {
        return;
    }

    clearColumnStyles();

    // Remove tab from tracked highlighted tabs
    m_csvDocs.unhighlight(currentBufferID);
}

// Every style back to the default: the column colors leave the document
void MultiReplace::clearColumnStyles() {
    // --- Save viewport
    const ViewState vs = saveViewState();

    // Get total document length
    LRESULT textLength = send(SCI_GETLENGTH);

    // Reset all styling to default
    send(SCI_STARTSTYLING, 0);
    send(SCI_SETSTYLING, textLength, STYLE_DEFAULT);

    isColumnHighlighted = false;
    isCaretPositionEnabled = false;

    // Force Scintilla to recalculate word wrapping if highlighting affected layout
    forceWrapRecalculation();

    // --- Restore viewport
    restoreViewStateExact(vs);
}

std::wstring MultiReplace::addLineAndColumnMessage(LRESULT pos) {
    if (!columnDelimiterData.isValid()) {
        return L"";
    }
    ColumnInfo startInfo = getColumnInfo(pos);
    std::wstring lineAndColumnMessage = LM.get(L"status_line_and_column_position",
        { std::to_wstring(startInfo.startLine + 1),
          std::to_wstring(startInfo.startColumnIndex) });

    return lineAndColumnMessage;
}

void MultiReplace::processLogForDelimiters() {
    // Check if logChanges is accessible
    if (!textModified || logChanges.empty()) {
        return;
    }

    // Back in a document whose column data is not read again yet, lines are colored from their own text
    const bool columnData = !lineDelimiterPositions.empty();
    const LRESULT docLineCount = send(SCI_GETLINECOUNT, 0, 0);
    auto colorLine = [&](Sci_Position line) {
        if (isColumnHighlighted && line >= 0 && line < docLineCount
            && (!columnData || static_cast<size_t>(line) < lineDelimiterPositions.size())) {
            highlightColumnsInLine(line);
        }
    };

    std::vector<LogEntry> modifyLogEntries;
    modifyLogEntries.reserve(logChanges.size());

    // Loop through the log entries in chronological order
    for (auto& logEntry : logChanges) {
        switch (logEntry.changeType) {
        case ChangeType::Insert:
        {
            Sci_Position insertPos = logEntry.lineNumber;
            Sci_Position blockCount = logEntry.blockSize;

            // Shift existing modifies if needed
            for (auto& m : modifyLogEntries) {
                if (m.lineNumber >= insertPos) {
                    m.lineNumber += blockCount;
                }
            }

            if (columnData) {
                // Insert new lines
                updateDelimitersInDocument(
                    static_cast<SIZE_T>(insertPos),
                    static_cast<SIZE_T>(blockCount),
                    ChangeType::Insert
                );

                // Immediately parse them so they're recognized
                updateDelimitersInDocument(
                    static_cast<SIZE_T>(insertPos),
                    static_cast<SIZE_T>(blockCount),
                    ChangeType::Modify
                );
            }

            // Optionally highlight all new lines
            for (Sci_Position offset = 0; offset < blockCount; ++offset) {
                colorLine(insertPos + offset);
            }
            break;
        }

        case ChangeType::Delete:
        {
            Sci_Position deletePos = logEntry.lineNumber;
            Sci_Position blockCount = logEntry.blockSize;

            // remove modifies in [deletePos..deletePos+blockCount)
            for (auto& m : modifyLogEntries) {
                if (m.lineNumber >= deletePos && m.lineNumber < (deletePos + blockCount)) {
                    m.lineNumber = -1; // Mark for removal
                }
                else if (m.lineNumber >= (deletePos + blockCount)) {
                    m.lineNumber -= blockCount;
                }
            }

            if (columnData) {
                updateDelimitersInDocument(
                    static_cast<SIZE_T>(deletePos),
                    static_cast<SIZE_T>(blockCount),
                    ChangeType::Delete
                );
            }

            // Re-parse ONLY the merged line at deletePos
            if (columnData && deletePos < (Sci_Position)lineDelimiterPositions.size()) {
                findDelimitersInLine(deletePos);
            }
            colorLine(deletePos);
            break;
        }

        case ChangeType::Modify:
        {
            modifyLogEntries.push_back(logEntry);
            break;
        }

        default:
            break;
        }
    }

    // Apply the saved "Modify" entries
    for (const auto& m : modifyLogEntries)
    {
        if (m.lineNumber == -1) {
            continue; // skip removed lines
        }

        if (columnData && static_cast<size_t>(m.lineNumber) < lineDelimiterPositions.size()) {
            updateDelimitersInDocument(
                static_cast<size_t>(m.lineNumber),
                1,
                ChangeType::Modify
            );
        }
        colorLine(m.lineNumber);
    }

    // Workaround: Highlight last lines to fix N++ bug causing loss of styling
    fixHighlightAtDocumentEnd();

    // Clear Log queue
    logChanges.clear();
    textModified = false;
}

void MultiReplace::updateDelimitersInDocument(SIZE_T lineNumber, SIZE_T blockCount, ChangeType changeType) {
    // Return early if the line number is invalid
    if (lineNumber > lineDelimiterPositions.size()) {
        return;
    }

    switch (changeType) {
    case ChangeType::Insert:
    {
        // Insert multiple empty lines instead of just one
        std::vector<LineInfo> newLines;
        newLines.reserve(blockCount);

        for (SIZE_T i = 0; i < blockCount; ++i) {
            LineInfo newLine;
            newLine.lineLength = 0; // New line has no content initially
            newLine.positions.clear();
            newLines.push_back(newLine);
        }

        // Add them all at the specified position
        lineDelimiterPositions.insert(
            lineDelimiterPositions.begin() + lineNumber,
            newLines.begin(),
            newLines.end()
        );

    }
    break;

    case ChangeType::Delete:
    {
        // Remove the specified number of lines if they exist
        SIZE_T endPos = lineNumber + blockCount;
        if (endPos > lineDelimiterPositions.size()) {
            endPos = lineDelimiterPositions.size();
        }

        if (lineNumber < lineDelimiterPositions.size()) {
            lineDelimiterPositions.erase(
                lineDelimiterPositions.begin() + lineNumber,
                lineDelimiterPositions.begin() + endPos
            );

        }
    }
    break;

    case ChangeType::Modify:
    {
        // Reanalyze multiple lines if they exist
        SIZE_T endPos = lineNumber + blockCount;
        if (endPos > lineDelimiterPositions.size()) {
            endPos = lineDelimiterPositions.size();
        }

        for (SIZE_T i = lineNumber; i < endPos; ++i) {
            findDelimitersInLine(i);
        }
    }
    break;

    default:
        break;
    }
}

void MultiReplace::handleDelimiterPositions(DelimiterOperation operation) {
    // Check if IDC_COLUMN_MODE_RADIO checkbox is not checked, and if so, return early
    if (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) != BST_CHECKED) {
        return;
    }

    if (operation == DelimiterOperation::LoadAll) {
        // Parse column and delimiter data; exit if parsing fails or if delimiter is empty
        if (!parseColumnAndDelimiterData() || !columnDelimiterData.isValid()) {
            return;
        }
        noteCsvText();

        // The highlight is colored again only if its settings changed or the text changed past the change log
        const bool structureChanged = columnDelimiterData.delimiterChanged || columnDelimiterData.quoteCharChanged;
        const bool textChanged = _delimiterPositionsStale || !columnDataFitsText();

        if (structureChanged || textChanged || lineDelimiterPositions.empty()) {
            findAllDelimitersInDocument();
        }
        if (isColumnHighlighted && (structureChanged || textChanged || columnDelimiterData.columnChanged)) {
            handleHighlightColumnsInDocument();
        }
    }
    else if (operation == DelimiterOperation::Update) {
        processLogForDelimiters();
    }
}

void MultiReplace::handleClearDelimiterState() {
    resetDelimiterState();
    clearFlowTabsIfAny();
    m_csvDocs.csvEnded();   // in the other documents the highlight goes when they become active
}

// Column positions, highlighting and the change log start over; the text stays as it is
void MultiReplace::resetDelimiterState() {
    pointerToScintilla();
    if (!_hScintilla) return;
    lineDelimiterPositions.clear();
    invalidateCsvRowCache();
    isLoggingEnabled = false;
    textModified = false;
    _delimiterPositionsStale = false;
    logChanges.clear();
    if (isColumnHighlighted) {
        handleClearColumnMarks();
    }
    isCaretPositionEnabled = false;
}

// The panel's CSV view goes back to its document; the column data is read again when needed
void MultiReplace::parkCsvView() {
    if (m_csvBuffer != 0) {
        m_csvDocs.park(m_csvBuffer, { std::move(originalLineOrder), static_cast<int>(currentSortState), isSortedColumn });
    }
    m_csvBuffer = 0;
    m_csvDocument = 0;
    originalLineOrder.clear();
    currentSortState = SortDirection::Unsorted;
    isSortedColumn = false;
    isColumnHighlighted = false;
    isCaretPositionEnabled = false;
    lineDelimiterPositions.clear();
    invalidateCsvRowCache();
    logChanges.clear();
    isLoggingEnabled = false;
    textModified = false;
    _delimiterPositionsStale = false;
}

// The CSV view a document kept: style colors set again, sort state back; colors of a text changed elsewhere go
void MultiReplace::resumeCsvView(UINT_PTR buffer) {
    pointerToScintilla();
    if (!_hScintilla) return;
    m_csvBuffer = buffer;
    m_csvDocument = static_cast<std::intptr_t>(send(SCI_GETDOCPOINTER, 0, 0));

    CsvDocState::View view = m_csvDocs.resume(buffer, csvSnapshot());
    if (view.stale) {
        clearColumnStyles();
    }
    if (view.highlighted) {
        // Edits color lines with the settings the document was colored with; a CSV action compares against them
        columnDelimiterData.inputColumns.assign(view.coloring.columns.begin(), view.coloring.columns.end());
        columnDelimiterData.columns = view.coloring.columns;
        columnDelimiterData.extendedDelimiter = view.coloring.delimiter;
        columnDelimiterData.delimiterLength = view.coloring.delimiter.length();
        columnDelimiterData.quoteChar = view.coloring.quote;
        columnDelimiterData.delimiterChanged = false;
        columnDelimiterData.quoteCharChanged = false;
        columnDelimiterData.columnChanged = false;
        isColumnHighlighted = true;
        applyColumnStyleColors(_hScintilla);
        // Padding taken out on leaving changed the text as well: same workaround as after typing
        fixHighlightAtDocumentEnd();
    }
    originalLineOrder = std::move(view.sorting.originalLineOrder);
    currentSortState = static_cast<SortDirection>(view.sorting.direction);
    isSortedColumn = view.sorting.tracking;
    UpdateSortButtonSymbols();

    // Edits keep the colors up to date until the column data is read again
    isLoggingEnabled = isColumnHighlighted && IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED;
}

// The active document's text as last seen, while it shows a CSV view
void MultiReplace::noteCsvText() {
    const bool csvView = isColumnHighlighted || isSortedColumn || currentSortState != SortDirection::Unsorted;
    if (!csvView || m_csvBuffer == 0
        || static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)) != m_csvBuffer) return;
    const CsvDocState::Snapshot now = csvSnapshot();
    if (m_csvDocs.reloaded(m_csvBuffer, now)) {
        dropCsvView();
        return;
    }
    m_csvDocs.seen(m_csvBuffer, now);
}

// Notepad++ reloaded the document without a change notification: highlight and sort state no longer fit
void MultiReplace::dropCsvView() {
    handleClearColumnMarks();
    endSortState();
    _delimiterPositionsStale = true;
}

// The column data, if read, still describes the text: as many lines, as long in total
bool MultiReplace::columnDataFitsText() const {
    if (lineDelimiterPositions.empty()) return true;
    if (static_cast<LRESULT>(lineDelimiterPositions.size()) != send(SCI_GETLINECOUNT, 0, 0)) return false;
    LRESULT length = 0;
    for (const LineInfo& line : lineDelimiterPositions) length += line.lineLength;
    return length == send(SCI_GETLENGTH, 0, 0);
}

// The active document is colored with the current column data
void MultiReplace::noteHighlight() {
    m_csvDocs.highlight(static_cast<UINT_PTR>(::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)),
        { columnDelimiterData.columns, columnDelimiterData.extendedDelimiter, columnDelimiterData.quoteChar }, csvSnapshot());
}

CsvDocState::Snapshot MultiReplace::csvSnapshot() const {
    return { send(SCI_GETLENGTH), send(SCI_GETLINECOUNT), send(SCI_GETUNDOACTIONS), send(SCI_GETUNDOCURRENT) };
}

// For testing purposes - uncomment to debug log changes
void MultiReplace::displayLogChangesInMessageBox() {
    // Helper function to convert std::string to std::wstring
    auto utf8ToWString = [](const std::string& input) -> std::wstring {
        if (input.empty()) return std::wstring();
        int size = MultiByteToWideChar(CP_UTF8, 0, input.c_str(), -1, 0, 0);
        std::wstring result(size, 0);
        MultiByteToWideChar(CP_UTF8, 0, input.c_str(), -1, &result[0], size);
        return result;
        };

    std::ostringstream oss;
    oss << "logChanges.size() = " << logChanges.size() << "\n\n";

    int idx = 0;
    for (const auto& entry : logChanges) {
        oss << "[" << idx++ << "] ";
        switch (entry.changeType) {
        case ChangeType::Insert:
            oss << "INSERT line=" << entry.lineNumber << " blockSize=" << entry.blockSize;
            break;
        case ChangeType::Modify:
            oss << "MODIFY line=" << entry.lineNumber;
            break;
        case ChangeType::Delete:
            oss << "DELETE line=" << entry.lineNumber << " blockSize=" << entry.blockSize;
            break;
        }
        oss << "\n";
    }

    std::wstring msg = utf8ToWString(oss.str());
    MessageBox(nullptr, msg.c_str(), L"Log Changes Debug", MB_OK);
}

#pragma endregion

#pragma region Utilities

std::string MultiReplace::convertAndExtendW(const std::wstring& input, bool extended, UINT targetCodepage) const
{
    if (!extended)                          // fast path - no escapes
        return Encoding::wstringToBytes(input, targetCodepage);

    return Encoding::wstringToBytes(ExtendedEscapes::expand(input), targetCodepage);
}

std::string MultiReplace::convertAndExtendW(const std::wstring& input, bool extended)
{
    UINT cp = getCurrentDocCodePage();
    return convertAndExtendW(input, extended, cp);
}

// Replacement text on its way into the document. Under _strictReplaceCodepage
// (Replace in Files on an open document) a conversion that does not round-trip
// through the target codepage is reported in lossy; the caller flags the
// insertion so the document can be rolled back instead of keeping substitutes.
std::string MultiReplace::convertReplacementW(const std::wstring& input, bool extended, UINT targetCodepage, bool& lossy) const
{
    std::string bytes = convertAndExtendW(input, extended, targetCodepage);
    lossy = false;
    if (_strictReplaceCodepage && targetCodepage != CP_UTF8) {
        const std::wstring expanded = Encoding::utf8ToWString(convertAndExtendW(input, extended, CP_UTF8));
        lossy = (Encoding::bytesToWString(bytes, targetCodepage) != expanded);
    }
    return bytes;
}

void MultiReplace::addStringToComboBoxHistory(HWND hComboBox, const std::wstring& str, int maxItems)
{
    if (str.length() == 0)
    {
        // Skip adding empty strings to the combo box history
        return;
    }

    // Check if the string is already in the combo box
    int index = static_cast<int>(SendMessage(hComboBox, CB_FINDSTRINGEXACT, static_cast<WPARAM>(-1), reinterpret_cast<LPARAM>(str.c_str())));

    // If the string is not found, insert it at the beginning
    if (index == CB_ERR)
    {
        SendMessage(hComboBox, CB_INSERTSTRING, 0, reinterpret_cast<LPARAM>(str.c_str()));

        // Remove the last item if the list exceeds maxItems
        if (SendMessage(hComboBox, CB_GETCOUNT, 0, 0) > maxItems)
        {
            SendMessage(hComboBox, CB_DELETESTRING, maxItems, 0);
        }
    }
    else
    {
        // If the string is found, move it to the beginning
        SendMessage(hComboBox, CB_DELETESTRING, index, 0);
        SendMessage(hComboBox, CB_INSERTSTRING, 0, reinterpret_cast<LPARAM>(str.c_str()));
    }

    // Select the newly added string
    SendMessage(hComboBox, CB_SETCURSEL, 0, 0);
}

std::wstring MultiReplace::getTextFromDialogItem(HWND hwnd, int itemID) const
{
    HWND hCtrl = GetDlgItem(hwnd, itemID);
    if (!hCtrl) return L"";

    int len = GetWindowTextLengthW(hCtrl);
    if (len <= 0) return L"";

    std::wstring wbuf(static_cast<size_t>(len) + 1, L'\0');
    int written = GetDlgItemTextW(hwnd, itemID, &wbuf[0], len + 1);
    if (written < 0) written = 0;
    if (!wbuf.empty() && wbuf.back() == L'\0') wbuf.pop_back();
    wbuf.resize(static_cast<size_t>(written));
    return wbuf;
}

void MultiReplace::setSelections(bool select, bool onlySelected) {
    if (replaceListData.empty()) {
        return;
    }

    // Store the original data for all affected items
    std::vector<std::pair<size_t, ReplaceItemData>> originalDataList;
    for (size_t i = 0; i < replaceListData.size(); ++i) {
        if (!onlySelected || ListView_GetItemState(_replaceListView, static_cast<int>(i), LVIS_SELECTED)) {
            originalDataList.emplace_back(i, replaceListData[i]);
            replaceListData[i].isEnabled = select;
        }
    }

    // Update the allSelected flag if all items were selected/deselected
    if (!onlySelected) {
        allSelected = select;
    }

    // Update the header after changing the selection status of the items
    updateHeaderSelection();

    // Update the ListView
    for (const auto& [index, _] : originalDataList) {
        updateListViewItem(index);
    }
    markActiveTabDirty();

    // Create Undo/Redo actions
    UndoRedoAction action;

    // Undo action: Restore the original data
    action.undoAction = [this, originalDataList]() {
        for (const auto& [index, data] : originalDataList) {
            replaceListData[index] = data;
            updateListViewItem(index);
        }
        updateHeaderSelection();
        markActiveTabDirty();
        };

    // Redo action: Apply the new selection status
    action.redoAction = [this, originalDataList, select]() {
        for (const auto& [index, _] : originalDataList) {
            replaceListData[index].isEnabled = select;
            updateListViewItem(index);
        }
        updateHeaderSelection();
        markActiveTabDirty();
        };

    // Push the action onto the undoStack
    URM.push(action.undoAction, action.redoAction, L"Set enabled");

    // Show Select Statisics
}

void MultiReplace::setOptionForSelection(SearchOption option, bool value) {
    if (replaceListData.empty()) return;

    std::vector<std::pair<size_t, ReplaceItemData>> originalDataList;
    for (size_t i = 0; i < replaceListData.size(); ++i) {
        if (ListView_GetItemState(_replaceListView, static_cast<int>(i), LVIS_SELECTED)) {
            originalDataList.emplace_back(i, replaceListData[i]);
            switch (option) {
            case SearchOption::WholeWord:  replaceListData[i].wholeWord = value; break;
            case SearchOption::MatchCase:  replaceListData[i].matchCase = value; break;
            case SearchOption::FormulaSupport:  replaceListData[i].formulaSupport = value; break;
            case SearchOption::Extended:
                replaceListData[i].extended = value;
                if (value) replaceListData[i].regex = false;
                break;
            case SearchOption::Regex:
                replaceListData[i].regex = value;
                if (value) replaceListData[i].extended = false;
                break;
            }
            replaceListData[i].isDirty = true;
            replaceListData[i].lastModified = getCurrentTimestamp();
        }
    }
    if (originalDataList.empty()) return;

    for (const auto& [index, _] : originalDataList) updateListViewItem(index);
    markActiveTabDirty();

    std::wstring optionName;
    switch (option) {
    case SearchOption::WholeWord: optionName = L"Whole Word"; break;
    case SearchOption::MatchCase: optionName = L"Match Case"; break;
    case SearchOption::FormulaSupport: optionName = L"Formula Support"; break;
    case SearchOption::Extended:  optionName = L"Extended"; break;
    case SearchOption::Regex:     optionName = L"Regex"; break;
    }

    UndoRedoAction action;
    action.undoAction = [this, originalDataList]() {
        for (const auto& [index, data] : originalDataList) {
            replaceListData[index] = data;
            updateListViewItem(index);
        }
        markActiveTabDirty();
        };
    action.redoAction = [this, originalDataList, option, value]() {
        for (const auto& [index, _] : originalDataList) {
            switch (option) {
            case SearchOption::WholeWord:  replaceListData[index].wholeWord = value; break;
            case SearchOption::MatchCase:  replaceListData[index].matchCase = value; break;
            case SearchOption::FormulaSupport:  replaceListData[index].formulaSupport = value; break;
            case SearchOption::Extended:
                replaceListData[index].extended = value;
                if (value) replaceListData[index].regex = false;
                break;
            case SearchOption::Regex:
                replaceListData[index].regex = value;
                if (value) replaceListData[index].extended = false;
                break;
            }
            updateListViewItem(index);
        }
        markActiveTabDirty();
        };
    URM.push(action.undoAction, action.redoAction, (value ? L"Set " : L"Clear ") + optionName);
}

std::wstring MultiReplace::buildListEnableStatus() const
{
    if (replaceListData.empty()) {
        return LM.get(L"status_enable_list_empty");
    }
    size_t enabled = 0;
    for (const auto& e : replaceListData) {
        if (e.isEnabled) ++enabled;
    }
    return LM.get(L"status_enable_list_count",
        { std::to_wstring(enabled), std::to_wstring(replaceListData.size()) });
}

void MultiReplace::showStatusMessage(const std::wstring& messageText, MessageStatus status, bool isNotFound, bool isTransient)
{
    // Plugin menu commands also run before the panel exists: without it InvalidateRect below would repaint every window
    if (!_hSelf) return;

    // No display-length limit here on purpose. The status control is owner-drawn
    // with DT_END_ELLIPSIS, which fits the text to the control's *current* width
    // on every repaint - and the control grows with the panel. Cutting by
    // character count would throw away text the control could show once the user
    // widens the panel, and the loss would be permanent. This bound is only a
    // guard against a pathological string reaching the control at all.
    const size_t MAX_MESSAGE_LENGTH = 4096;

    // Any non-transient status message disables "Actual Position" tracking
    // User must toggle Highlight off/on to re-enable position display
    if (!isTransient && isCaretPositionEnabled) {
        isCaretPositionEnabled = false;
    }

    std::wstring strMessage;
    strMessage.reserve(messageText.length());
    for (wchar_t ch : messageText) {
        if (iswprint(ch)) {
            strMessage += ch;
        }
    }

    if (strMessage.size() > MAX_MESSAGE_LENGTH) {
        strMessage.resize(MAX_MESSAGE_LENGTH);
    }

    // Store the TYPE of the message for later theme switches
    _lastMessageStatus = status;

    // Set the active color based on the new status
    switch (status) {
    case MessageStatus::Success:
        _statusMessageColor = COLOR_SUCCESS;
        break;
    case MessageStatus::Error:
        _statusMessageColor = COLOR_ERROR;
        break;
    case MessageStatus::Info:
    default:
        _statusMessageColor = COLOR_INFO;
        break;
    }

    HWND hStatusMessage = GetDlgItem(_hSelf, IDC_STATUS_MESSAGE);
    SetWindowText(hStatusMessage, strMessage.c_str());

    // Invalidate the parent window's area behind the control so the themed
    // dialog repaints the background with the correct color.
    RECT rect;
    GetWindowRect(hStatusMessage, &rect);
    MapWindowPoints(HWND_DESKTOP, GetParent(hStatusMessage), (LPPOINT)&rect, 2);
    InvalidateRect(GetParent(hStatusMessage), &rect, TRUE); // TRUE means "erase background"
    UpdateWindow(GetParent(hStatusMessage));

    if (isNotFound)
    {
        FLASHWINFO fwInfo = {};
        fwInfo.cbSize = sizeof(FLASHWINFO);
        fwInfo.hwnd = _hSelf;
        fwInfo.dwFlags = FLASHW_ALL;
        fwInfo.uCount = 2;
        fwInfo.dwTimeout = 100;
        FlashWindowEx(&fwInfo);
        if (!muteSounds) {
            ::MessageBeep(MB_ICONASTERISK);
        }
    }
}

void MultiReplace::applyThemePalette()
{
    // Check if Notepad++ is currently in dark mode
    const bool isDark = NppStyleKit::ThemeUtils::isDarkMode(nppData._nppHandle);

    // Assign colours from the predefined palettes in the header file
    if (isDark) {
        COLOR_SUCCESS = DMODE_SUCCESS;
        COLOR_ERROR = DMODE_ERROR;
        COLOR_INFO = DMODE_INFO;
    }
    else {
        COLOR_SUCCESS = LMODE_SUCCESS;
        COLOR_ERROR = LMODE_ERROR;
        COLOR_INFO = LMODE_INFO;
    }

    // Markers and disabled owner-drawn controls follow Notepad++'s own dialog colors
    _linkColor = NppStyleKit::ThemeUtils::linkTextColor(nppData._nppHandle);
    _disabledColor = NppStyleKit::ThemeUtils::disabledTextColor(nppData._nppHandle);

    // Update the active colour based on the last message status
    switch (_lastMessageStatus) {
    case MessageStatus::Success: _statusMessageColor = COLOR_SUCCESS; break;
    case MessageStatus::Error:   _statusMessageColor = COLOR_ERROR;   break;
    default:                     _statusMessageColor = COLOR_INFO;    break;
    }

    // Repaint owner-drawn controls so they pick up the new palette:
    // status message, filter "(?)" marker, and engine selector "(L)/(E)".
    InvalidateRect(GetDlgItem(_hSelf, IDC_STATUS_MESSAGE), nullptr, TRUE);
    InvalidateRect(GetDlgItem(_hSelf, IDC_FILTER_HELP), nullptr, TRUE);
    InvalidateRect(GetDlgItem(_hSelf, IDC_FORMULA_SUPPORT_ENGINE), nullptr, TRUE);

    // Re-theme tooltip windows so they switch their dark/light skin
    // alongside Notepad++. Tooltips originally pick up a theme via
    // SetWindowTheme at creation time, but the skin doesn't follow
    // later theme switches unless we reapply it explicitly.
    //
    // Light mode: pass nullptr to drop any DarkMode_Explorer override
    //             and fall back to the default (light) appearance.
    // Dark mode:  apply DarkMode_Explorer like at creation.
    auto retheme = [isDark](HWND hTip) {
        if (!hTip) return;
        SetWindowTheme(hTip,
            isDark ? L"DarkMode_Explorer" : nullptr,
            nullptr);
        };

    for (HWND hTip : _ctrlTooltips) {
        retheme(hTip);
    }
    retheme(_hHeaderTooltip);
    retheme(_hUseListButtonTooltip);
    retheme(_hTabTooltip);
}

// A theme resets the styles of both views: each one showing a highlighted document gets its column colors again
void MultiReplace::refreshColumnStylesIfNeeded()
{
    for (const int view : { MAIN_VIEW, SUB_VIEW }) {
        const HWND hSci = (view == MAIN_VIEW) ? nppData._scintillaMainHandle : nppData._scintillaSecondHandle;
        if (!hSci || !::IsWindowVisible(hSci)) continue;
        const LRESULT index = ::SendMessage(nppData._nppHandle, NPPM_GETCURRENTDOCINDEX, 0, view);
        if (index < 0) continue;
        const auto buffer = static_cast<CsvDocState::Buffer>(::SendMessage(nppData._nppHandle, NPPM_GETBUFFERIDFROMPOS, index, view));
        if (hSci == _hScintilla ? isColumnHighlighted : m_csvDocs.highlighted(buffer))
            applyColumnStyleColors(hSci);
    }
}

// "Progress: [42%] C:\...\file.txt" for the status line during a file scan.
// The path is shortened to the width the prefix leaves free in the status
// control, measured with that control's own font.
std::wstring MultiReplace::buildProgressStatus(const std::wstring& prefix, const std::wstring& path)
{
    HWND hStatus = GetDlgItem(_hSelf, IDC_STATUS_MESSAGE);
    if (!hStatus) return prefix + path;

    HDC hdc = GetDC(hStatus);
    if (!hdc) return prefix + path;

    HFONT hFont = reinterpret_cast<HFONT>(SendMessage(hStatus, WM_GETFONT, 0, 0));
    HGDIOBJ oldFont = hFont ? SelectObject(hdc, hFont) : nullptr;

    SIZE sz{};
    GetTextExtentPoint32W(hdc, prefix.c_str(), static_cast<int>(prefix.length()), &sz);
    RECT rc{};
    GetClientRect(hStatus, &rc);
    // Both operands must be int: RECT/SIZE members are LONG, and mixing the two
    // leaves std::max's template parameter ambiguous.
    const int avail = (std::max)(0, static_cast<int>(rc.right - rc.left) - static_cast<int>(sz.cx));

    std::wstring shortPath = getShortenedFilePath(path, avail, hdc);

    if (oldFont) SelectObject(hdc, oldFont);
    ReleaseDC(hStatus, hdc);
    return prefix + shortPath;
}

// Progress line for the file a Find/Replace in Files scan is at
void MultiReplace::showScanProgress(int done, int total, const std::wstring& path)
{
    const int percent = static_cast<int>((static_cast<double>(done) / (std::max)(1, total)) * 100.0);
    showStatusMessage(buildProgressStatus(LM.get(L"status_scan_progress", { std::to_wstring(percent) }) + L" ", path), MessageStatus::Info);
}

std::wstring MultiReplace::getShortenedFilePath(const std::wstring& path, int maxLength, HDC hDC) {
    bool hdcProvided = true;

    // If no HDC is provided, get the one for the main window (_hSelf)
    if (hDC == nullptr) {
        hDC = GetDC(_hSelf);  // Get the device context for _hSelf (less accurate)
        hdcProvided = false;  // Mark that HDC was not provided externally
    }

    double dotWidth = 0.0;
    SIZE charSize;
    std::vector<double> characterWidths;

    // Calculate the width of each character in the path and the width of the dots ("...")
    for (wchar_t ch : path) {
        GetTextExtentPoint32(hDC, &ch, 1, &charSize);
        characterWidths.push_back(static_cast<double>(charSize.cx));
        if (ch == L'.') {
            dotWidth = static_cast<double>(charSize.cx);  // Store width of '.' separately
        }
    }

    double totalDotsWidth = dotWidth * 3;  // Width for "..."

    // Split the directory and filename
    size_t lastSlashPos = path.find_last_of(L"\\/");
    std::wstring directoryPart = (lastSlashPos != std::wstring::npos) ? path.substr(0, lastSlashPos + 1) : L"";
    std::wstring fileName = (lastSlashPos != std::wstring::npos) ? path.substr(lastSlashPos + 1) : path;

    // Calculate widths for directory and file name
    double directoryWidth = 0.0, fileNameWidth = 0.0;

    for (size_t i = 0; i < directoryPart.size(); ++i) {
        directoryWidth += characterWidths[i];
    }

    for (size_t i = directoryPart.size(); i < path.size(); ++i) {
        fileNameWidth += characterWidths[i];
    }

    std::wstring displayPath;
    double currentWidth = 0.0;

    // Shorten the file name if necessary
    if (fileNameWidth + totalDotsWidth > maxLength) {
        for (size_t i = directoryPart.size(); i < path.size(); ++i) {
            if (currentWidth + characterWidths[i] + totalDotsWidth > maxLength) {
                break;
            }
            displayPath += path[i];
            currentWidth += characterWidths[i];
        }
        displayPath += L"...";
    }
    // Shorten the directory part if necessary
    else if (directoryWidth + fileNameWidth > maxLength) {
        for (size_t i = 0; i < directoryPart.size(); ++i) {
            if (currentWidth + characterWidths[i] + totalDotsWidth + fileNameWidth > maxLength) {
                break;
            }
            displayPath += directoryPart[i];
            currentWidth += characterWidths[i];
        }
        displayPath += L"...";
        displayPath += fileName;
    }
    else {
        displayPath = path; // No shortening needed
    }

    // If we obtained HDC ourselves, release it
    if (!hdcProvided) {
        ReleaseDC(_hSelf, hDC);
    }

    return displayPath;
}

std::wstring MultiReplace::escapeForExtendedMode(const std::wstring& s)
{
    std::wstring out;
    out.reserve(s.size() + 16);
    for (wchar_t c : s) {
        switch (c) {
        case L'\\': out += L"\\\\"; break;
        case L'\n': out += L"\\n";  break;
        case L'\r': out += L"\\r";  break;
        case L'\t': out += L"\\t";  break;
        case L'\0': out += L"\\0";  break;
        default:    out += c;       break;
        }
    }
    return out;
}

std::wstring MultiReplace::escapeForRegexMode(const std::wstring& s)
{
    std::wstring out;
    out.reserve(s.size() + 32);
    for (size_t i = 0; i < s.size(); ++i) {
        wchar_t c = s[i];
        switch (c) {
        case L'\\': case L'.': case L'+': case L'*': case L'?':
        case L'(':  case L')': case L'[': case L']': case L'{': case L'}':
        case L'|':  case L'^': case L'$':
            out += L'\\';
            out += c;
            break;
        case L'\r':
            out += L"\\R";
            if (i + 1 < s.size() && s[i + 1] == L'\n') ++i;
            break;
        case L'\n':
            out += L"\\R";
            break;
        case L'\t':
            out += L"\\t";
            break;
        default:
            out += c;
            break;
        }
    }
    return out;
}

void MultiReplace::pickupSelectionIntoFindEdit()
{
    if (!pickupSelection) return;
    // Frozen while a Files run is going: it reads the field again for every file
    if (!IsWindowEnabled(GetDlgItem(_hSelf, IDC_FIND_EDIT))) return;

    std::wstring sel = getSelectedText();
    if (sel.empty()) return;

    if (autoEscapeForFindInput) {
        if (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED) {
            sel = escapeForRegexMode(sel);
        }
        else if (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED) {
            sel = escapeForExtendedMode(sel);
        }
    }

    HWND hFind = GetDlgItem(_hSelf, IDC_FIND_EDIT);
    SetWindowTextW(hFind, sel.c_str());

    // After pickup: panel to the foreground, focus in the Find edit with
    // its content selected - type to replace, Tab to move on, Enter to
    // search (mirrors N++'s own S&R dialog). SetForegroundWindow matters
    // for the Ctrl+Shift+H path: the editor owns the foreground at that
    // moment, and a bare SetFocus would leave keyboard input flowing
    // into the editor.
    ::SetForegroundWindow(_hSelf);
    ::SetFocus(hFind);
    ::SendMessageW(hFind, EM_SETSEL, 0, -1);
}

void MultiReplace::activateAndFocusFindEdit()
{
    if (!_hSelf) return;
    ::SetForegroundWindow(_hSelf);
    if (HWND hFind = ::GetDlgItem(_hSelf, IDC_FIND_EDIT)) {
        ::SetFocus(hFind);
    }
}

std::wstring MultiReplace::getSelectedText()
{
    const HWND hView = currentEditorView();
    if (!hView) return L"";

    Sci_Position lengthWithNul = static_cast<Sci_Position>(SendMessage(hView, SCI_GETSELTEXT, 0, 0));
    if (lengthWithNul <= 0) return L"";

    std::string buffer(static_cast<size_t>(lengthWithNul), '\0');
    SendMessage(hView, SCI_GETSELTEXT, 0,
        reinterpret_cast<LPARAM>(buffer.data()));

    if (!buffer.empty() && buffer.back() == '\0') buffer.pop_back();

    // Code page of the same view: the bound one may hold another document
    const UINT sciCp = static_cast<UINT>(SendMessage(hView, SCI_GETCODEPAGE, 0, 0));
    return Encoding::bytesToWString(buffer, sciCp);
}

LRESULT MultiReplace::getEOLLengthForLine(LRESULT line) {
    LRESULT lineLen = send(SCI_LINELENGTH, line, 0);
    if (lineLen == 0) {
        return 0; // Empty line, no EOL
    }

    // We'll check up to the last 2 chars only:
    LRESULT lineStart = send(SCI_POSITIONFROMLINE, line, 0);
    LRESULT checkCount = (lineLen >= 2) ? 2 : 1;

    // Read those chars via SCI_GETCHARAT
    char last[2] = { 0, 0 };
    for (LRESULT i = 0; i < checkCount; ++i) {
        last[i] = static_cast<char>(
            send(SCI_GETCHARAT, lineStart + lineLen - checkCount + i, 0)
            );
    }

    // If we have 2 chars and they are '\r\n', that's EOL=2
    if (checkCount == 2 && last[0] == '\r' && last[1] == '\n') {
        return 2;
    }
    // Otherwise check if the last char is '\r' or '\n'
    else if (last[checkCount - 1] == '\r' || last[checkCount - 1] == '\n') {
        return 1;
    }
    return 0;
}

std::string MultiReplace::getEOLStyle() {
    LRESULT eolMode = static_cast<LRESULT>(send(SCI_GETEOLMODE));
    switch (eolMode) {
    case SC_EOL_CRLF:
        return "\r\n";
    case SC_EOL_CR:
        return "\r";
    case SC_EOL_LF:
        return "\n";
    default:
        return "\n";  // Defaulting to LF
    }
}

sptr_t MultiReplace::send(unsigned int iMessage, uptr_t wParam, sptr_t lParam, bool useDirect) const {
    // On exit Notepad++ destroys its views: a direct call could reach a deleted one, a message cannot
    if (useDirect && pSciMsg && !_isShuttingDown) {
        return pSciMsg(pSciWndData, iMessage, wParam, lParam);
    }
    else {
        return ::SendMessage(_hScintilla, iMessage, wParam, lParam);
    }
}

bool MultiReplace::normalizeAndValidateNumber(std::string& str) {
    // Trim spaces/tabs before classifying
    auto is_space = [](unsigned char c) noexcept { return c == ' ' || c == '\t'; };
    std::size_t n = str.size(), t0 = 0, t1 = n;
    while (t0 < n && is_space((unsigned char)str[t0])) ++t0;
    while (t1 > t0 && is_space((unsigned char)str[t1 - 1])) --t1;
    if (t1 <= t0) return false;

    std::string_view trimmed(str.data() + t0, t1 - t0);

    mr::num::NumericToken tok;
    if (!mr::num::classify_numeric_field(trimmed, tok))
        return false;

    // Keep only the normalized numeric token ('.' normalized etc.)
    str = tok.normalized;
    return true;
}

int MultiReplace::getFontHeight(HWND hwnd, HFONT hFont) {
    // Get the font size from the specified font and window
    TEXTMETRIC tm;
    HDC hdc = GetDC(hwnd);  // Get the device context for the specified window
    SelectObject(hdc, hFont);  // Select the specified font into the DC
    GetTextMetrics(hdc, &tm);  // Retrieve the text metrics for the font
    int fontHeight = tm.tmHeight;  // Extract the font height
    ReleaseDC(hwnd, hdc);  // Release the device context
    return fontHeight;  // Return the font height
}

// The ranges typed in a panel field; reports errorMessage if the text is no valid list
std::vector<NumberRanges::Range> MultiReplace::parseNumberRanges(const std::wstring& input, int maxValue, const std::wstring& errorMessage)
{
    std::vector<NumberRanges::Range> ranges;
    if (!NumberRanges::parse(input, maxValue, ranges) || ranges.empty()) {
        showStatusMessage(errorMessage, MessageStatus::Error);
        ranges.clear();
    }
    return ranges;
}

UINT MultiReplace::getCurrentDocCodePage()
{
    // Ask Scintilla for the current code page (always non-negative)
    LRESULT cp = send(SCI_GETCODEPAGE, 0, 0);

    // If Scintilla ever returned 0 (undefined), fall back to ANSI
    return static_cast<UINT>(cp != 0 ? cp : CP_ACP);
}

Sci_Position MultiReplace::advanceAfterMatch(const SearchResult& r) {
    if (r.length > 0) return r.pos + r.length;
    const Sci_Position after = static_cast<Sci_Position>(send(SCI_POSITIONAFTER, r.pos, 0));
    const Sci_Position next = (after > r.pos) ? after : (r.pos + 1);
    const Sci_Position docLen = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    return (next > docLen) ? docLen : next;
}

Sci_Position MultiReplace::ensureForwardProgress(Sci_Position candidate, const SearchResult& last) {
    if (candidate > last.pos) return candidate;
    const Sci_Position after = static_cast<Sci_Position>(send(SCI_POSITIONAFTER, last.pos, 0));
    const Sci_Position next = (after > last.pos) ? after : (last.pos + 1);
    const Sci_Position docLen = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    return (next > docLen) ? docLen : next;
}

void MultiReplace::setTextInDialogItem(HWND hDlg, int itemID, const std::wstring& text) {
    ::SetDlgItemTextW(hDlg, itemID, text.c_str());
}

void MultiReplace::forceWrapRecalculation() {
    int originalWrapMode = static_cast<int>(send(SCI_GETWRAPMODE));
    if (originalWrapMode != SC_WRAP_NONE) {
        send(SCI_SETWRAPMODE, SC_WRAP_NONE, 0);
        send(SCI_SETWRAPMODE, originalWrapMode, 0);
    }
}

#pragma endregion

#pragma region FileOperations

std::wstring MultiReplace::promptSaveListToCsv(const TabState* tabHint) {
    std::wstring mrlDescription = LM.get(L"filetype_mrl");        // "MultiReplace List (*.mrl)"
    std::wstring csvExcelDescription = LM.get(L"filetype_csv_excel");  // "CSV (Excel) (*.csv)"

    // Filter 0 = .mrl (internal, with settings block); 1 = plain Excel .csv.
    // The picked extension drives the format (see resolveFormat).
    FileDialogUtil::Params dlg;
    dlg.owner = _hSelf;
    dlg.title = LM.get(L"panel_save_list");
    dlg.filters = {
        { mrlDescription,      L"*.mrl" },
        { csvExcelDescription, L"*.csv" }
    };

    // Resolve which tab's identity drives the default filename.
    const TabState* tab = tabHint;
    if (!tab && _activeTabIndex >= 0 &&
        _activeTabIndex < static_cast<int>(_tabs.size())) {
        tab = _tabs[_activeTabIndex].get();
    }
    const std::wstring tabPath = tab ? tab->filePath : listFilePath;

    if (!tabPath.empty()) {
        dlg.defaultPath = tabPath;
    }
    else if (tab && !tab->name.empty()) {
        // Save filename mirrors the tab label so what the user sees in
        // the tab is what they get on disk.
        dlg.defaultPath = tab->name + L".mrl";
    }
    else {
        dlg.defaultPath = LM.get(L"tab_untitled") + L".mrl";
    }

    // Pre-select the filter that matches the current file's extension, so a
    // Save As on an open .csv defaults to the CSV filter instead of .mrl
    // (which, with the filter-wins rule below, would silently turn it into
    // .mrl). defaultExtension follows the filter so a typed bare name picks
    // up the right suffix; OnTypeChange keeps both in sync after that.
    const std::wstring defExt = lowerExtension(dlg.defaultPath);
    if (defExt == L"csv") {
        dlg.initialFilterIndex = 1;        // CSV (Excel)
        dlg.defaultExtension = L"csv";
    }
    else {
        dlg.initialFilterIndex = 0;        // .mrl
        dlg.defaultExtension = L"mrl";
    }
    dlg.pathMustExist = true;

    // OnTypeChange already follows the filter live in the edit box, but
    // applyExtensionForFilter is still the source of truth after OK in
    // case the user manually typed a mismatched extension.
    FileDialogUtil::Result picked = FileDialogUtil::showSave(dlg);
    if (!picked.ok) return std::wstring();

    // Force the extension to match the picked filter (Word-style): the
    // chosen file type wins over a mismatched typed extension.
    std::wstring filePath = applyExtensionForFilter(picked.path, picked.filterIndex + 1);

    // Confirm overwrite against the FINAL path so the prompt always names
    // the file that is actually written.
    std::error_code ec;
    if (std::filesystem::exists(filePath, ec)) {
        std::wstring shortPath = getShortenedFilePath(filePath, 500);
        int answer = MessageBox(nppData._nppHandle,
            LM.get(L"msgbox_confirm_overwrite_file", { shortPath }).c_str(),
            LM.get(L"msgbox_title_confirm").c_str(),
            MB_ICONWARNING | MB_YESNO);
        if (answer != IDYES) return std::wstring();
    }

    return filePath;
}

namespace {
    // Settings block format is line-based Key=Value, bracketed by the
    // header "[MultiReplace-Settings]" and terminator "[End]". Placed
    // at the very top of a CSV, before the header row. User-Save writes
    // it; snapshots/exports do not. Missing keys fall back to plugin
    // defaults, matching how [Tabs]/Tab_N_* keys are read from the INI.

    // RAII guard for _suppressLiveWidthSync (SuppressWidthSyncGuard) now
    // lives in MultiReplacePanel.h as a MultiReplace nested type, shared
    // with MultiReplacePanel_FlowTabs.cpp.

    // Helper: emit one raw Key=Value line (no escaping).
    void writeRawSettingsLine(std::ostream& out, const wchar_t* key, const std::wstring& rawValue) {
        std::wstring line = std::wstring(key) + L"=" + rawValue + L"\n";
        out << Encoding::wstringToUtf8(line);
    }

    // String values are CSV-escaped so they roundtrip safely through
    // the preamble parser even if they contain '=', '\n', '"' or '\\'.
    // Matches the string-handling convention used in the INI.
    void writeSettingsLineUtf8(std::ostream& out, const wchar_t* key, const std::wstring& value) {
        writeRawSettingsLine(out, key, StringUtils::escapeQuoted(value));
    }

    // Numeric values are written raw (no quotes). Same convention as the INI.
    void writeSettingsLineUtf8(std::ostream& out, const wchar_t* key, int value) {
        writeRawSettingsLine(out, key, std::to_wstring(value));
    }

    void writeSettingsLineUtf8(std::ostream& out, const wchar_t* key, bool value) {
        writeRawSettingsLine(out, key, std::wstring(value ? L"1" : L"0"));
    }

    // Local helpers mirroring CFG.readXxx(section, key, default).
    bool readMapBool(const std::map<std::wstring, std::wstring>& m, const wchar_t* key, bool def) {
        auto it = m.find(key);
        if (it == m.end()) return def;
        return it->second == L"1";
    }

    int readMapInt(const std::map<std::wstring, std::wstring>& m, const wchar_t* key, int def) {
        auto it = m.find(key);
        if (it == m.end()) return def;
        try { return std::stoi(it->second); }
        catch (...) { return def; }
    }

    std::wstring readMapString(const std::map<std::wstring, std::wstring>& m, const wchar_t* key, const std::wstring& def) {
        auto it = m.find(key);
        if (it == m.end()) return def;
        return it->second;
    }

    // Bumped when the settings/CSV schema changes incompatibly.
    // Adding optional columns does NOT require a bump.
    constexpr int kSettingsFormatVersion = 1;

    // Write the per-list settings block into an open CSV stream.
    // Contains only LIST semantics (search mode, scope). Workspace
    // preferences like column widths / visibility / locks / order
    // are persisted per-tab in the INI - writing them here would
    // leak one user's layout to another when the CSV is shared.
    void writeSettingsBlock(std::ostream& out, const TabState& tab) {
        out << "[MultiReplace-Settings]\n";

        writeSettingsLineUtf8(out, L"FormatVersion", kSettingsFormatVersion);

        writeSettingsLineUtf8(out, L"SearchMode", tab.searchMode);
        writeSettingsLineUtf8(out, L"WholeWord", tab.wholeWord);
        writeSettingsLineUtf8(out, L"MatchCase", tab.matchCase);
        writeSettingsLineUtf8(out, L"FormulaSupport", tab.formulaSupport);
        writeSettingsLineUtf8(out, L"WrapAround", tab.wrapAround);
        writeSettingsLineUtf8(out, L"ReplaceAtMatches", tab.replaceAtMatches);
        writeSettingsLineUtf8(out, L"ReplaceAtMatchesEdit", tab.replaceAtMatchesEdit);
        writeSettingsLineUtf8(out, L"OnePass", tab.onePass);

        writeSettingsLineUtf8(out, L"Scope", tab.scope);
        writeSettingsLineUtf8(out, L"CSVCols", tab.csvCols);
        writeSettingsLineUtf8(out, L"CSVDelim", tab.csvDelim);
        writeSettingsLineUtf8(out, L"CSVQuote", tab.csvQuote);

        // Formula engine choice. Recipients of a shared list need to
        // run it on the engine the author intended; without this line
        // an ExprTk-targeted list would silently run on Lua and vice
        // versa, raising confusing parser errors.
        writeSettingsLineUtf8(out, L"Engine",
            std::wstring(MultiReplaceEngine::engineTypeToString(tab.engine)));

        out << "[End]\n";
    }

    // Peek the first line; if it is the settings block header, parse
    // the block into the map and return true. Otherwise rewind the
    // stream so the caller can read the CSV header row normally.
    // String values are unescaped here so map consumers work with the
    // final value. unescapeCsvValue is safe on unquoted numeric values
    // (passes them through unchanged).
    bool tryReadSettingsBlock(std::wstringstream& in, std::map<std::wstring, std::wstring>& out) {
        std::streampos start = in.tellg();
        std::wstring line;
        if (!std::getline(in, line)) return false;

        // Trim trailing CR (binary reads on Windows).
        if (!line.empty() && line.back() == L'\r') line.pop_back();

        if (line != L"[MultiReplace-Settings]") {
            in.clear();
            in.seekg(start);
            return false;
        }

        while (std::getline(in, line)) {
            if (!line.empty() && line.back() == L'\r') line.pop_back();
            if (line == L"[End]") return true;

            const size_t eq = line.find(L'=');
            if (eq == std::wstring::npos) continue; // skip malformed
            out[line.substr(0, eq)] = StringUtils::unescapeQuoted(line.substr(eq + 1));
        }

        // Missing [End] - treat as malformed: keep what we parsed so
        // far; caller will still proceed to the CSV header.
        return true;
    }

    // Apply a parsed settings map onto a TabState. Same rationale as
    // writeSettingsBlock: only list-semantic fields are read; layout
    // fields are ignored (older CSVs may still contain them).
    void applySettingsMapToTab(const std::map<std::wstring, std::wstring>& s, TabState& tab) {
        // Reserved for future schema branching; old files default to 1.
        const int version = readMapInt(s, L"FormatVersion", 1);
        (void)version;

        // TabName entries from older files are intentionally ignored:
        // tab labels are always derived from the file name now.

        tab.searchMode = readMapInt(s, L"SearchMode", 0);
        tab.wholeWord = readMapBool(s, L"WholeWord", false);
        tab.matchCase = readMapBool(s, L"MatchCase", false);
        tab.formulaSupport = readMapBool(s, L"FormulaSupport",
            readMapBool(s, L"UseVariables", false));
        tab.wrapAround = readMapBool(s, L"WrapAround", false);
        tab.replaceAtMatches = readMapBool(s, L"ReplaceAtMatches", false);
        tab.replaceAtMatchesEdit = readMapString(s, L"ReplaceAtMatchesEdit", L"1");
        tab.onePass = readMapBool(s, L"OnePass", false);

        tab.scope = readMapInt(s, L"Scope", 0);
        tab.csvCols = readMapString(s, L"CSVCols", L"1-50");
        tab.csvDelim = readMapString(s, L"CSVDelim", L",");
        tab.csvQuote = readMapString(s, L"CSVQuote", L"\"");

        // Formula engine. Files written by older builds have no
        // Engine= line; for those we default to Lua, matching the
        // pre-ExprTk world where every list was implicitly Lua. Newer
        // files write the field explicitly so a recipient runs the
        // list on the same engine the author intended. Drop any
        // cached engine instance because the type may have changed -
        // getActiveEngine() will lazily rebuild it.
        const std::wstring engineStr = readMapString(s, L"Engine", L"Lua");
        const auto newEngine = MultiReplaceEngine::engineTypeFromString(engineStr);
        if (tab.engine != newEngine) {
            tab.engine = newEngine;
            tab.engineInstance.reset();
        }
    }
} // namespace

bool MultiReplace::saveTabToFile(const std::wstring& filePath, const std::vector<ReplaceItemData>& list, const TabState& tab) {
    const FileFormat fmt = resolveFormat(filePath);

    std::ostringstream content;
    content.write("\xEF\xBB\xBF", 3);

    if (fmt.hasSettingsBlock) {
        writeSettingsBlock(content, tab);
    }

    std::string utf8Header = Encoding::wstringToUtf8(ListCodec::headerLine(fmt.delimiter) + L"\n");
    content << utf8Header;

    for (const ReplaceItemData& item : list) {
        std::wstring line = ListCodec::itemToRow(item, true, fmt.dialect, fmt.delimiter) + L"\n";
        std::string utf8Line = Encoding::wstringToUtf8(line);
        content << utf8Line;
    }

    // Through a temp file beside the target: a crash or write error mid-save
    // leaves the original file intact instead of a truncated / preamble-less one
    return AtomicFile::write(std::filesystem::path(filePath), content.str());
}

bool MultiReplace::saveListToCsv(const std::wstring& filePath, const std::vector<ReplaceItemData>& list) {
    const FileFormat fmt = resolveFormat(filePath);
    const bool active = (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size()));

    if (fmt.hasSettingsBlock && active) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    // emptyTab is only consumed by saveTabToFile when no active tab exists.
    static const TabState emptyTab;
    const TabState* tabForBlock = active ? _tabs[_activeTabIndex].get() : nullptr;
    const bool ok = saveTabToFile(filePath, list, tabForBlock ? *tabForBlock : emptyTab);

    if (!ok) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return false;
    }

    const wchar_t* savedKey = (fmt.dialect == CsvListFormat::Dialect::Mr)
        ? L"status_saved_items_to_mrl"
        : L"status_saved_items_to_csv";
    showStatusMessage(LM.get(savedKey, { std::to_wstring(list.size()) }), MessageStatus::Success);

    // Update the file path and original hash after a successful save
    listFilePath = filePath;
    originalListHash = ListHash::baselineOf(list);

    // Clear dirty flags - list is now in sync with file
    for (auto& item : replaceListData) {
        if (item.isDirty) {
            item.isDirty = false;
        }
    }
    InvalidateRect(_replaceListView, nullptr, TRUE);

    // Mirror the clean state onto the active tab's snapshot so it
    // stays coherent with the live list, even before a tab-switch
    // capture.
    if (active) {
        TabState& tab = *_tabs[_activeTabIndex];
        tab.filePath = filePath;
        tab.originalHash = originalListHash;
        for (auto& item : tab.data) item.isDirty = false;

        try {
            std::wstring stem = std::filesystem::path(filePath).stem().wstring();
            if (!stem.empty()) tab.name = stem;
        }
        catch (...) {}

        clearTabDirty(_activeTabIndex);
        rebuildTabControl();
    }
    return true;
}

// Save-All: writes every dirty tab. Tabs with a path are saved
// silently; tabs without a path show a Save As dialog per tab
// (user can cancel individually, like Notepad++).
void MultiReplace::saveAllTabs()
{
    if (_tabs.empty()) return;

    // Bring the active tab's live state into its TabState so the
    // dirty check and the settings block we write are current.
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        if (hwndEdit) closeEditField(true);
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    int savedCount = 0;
    int skippedCount = 0;
    int errorCount = 0;

    for (size_t i = 0; i < _tabs.size(); ++i) {
        TabState& tab = *_tabs[i];
        const bool isActive = (static_cast<int>(i) == _activeTabIndex);

        // Data source: live list for active tab, stored data otherwise.
        const std::vector<ReplaceItemData>& data = isActive ? replaceListData : tab.data;

        // Not dirty - skip.
        if (tab.originalHash.matches(data)) continue;

        std::wstring targetPath = tab.filePath;

        // Untitled / AutoCache: prompt the user per tab, exactly like
        // Notepad++ does. Cancelling the dialog skips this tab.
        if (targetPath.empty()) {
            targetPath = promptSaveListToCsv(&tab);
            if (targetPath.empty()) {
                ++skippedCount;
                continue;
            }
        }

        if (!saveTabToFile(targetPath, data, tab)) {
            ++errorCount;
            continue;
        }

        tab.filePath = targetPath;
        tab.originalHash = ListHash::baselineOf(data);

        try {
            std::wstring stem = std::filesystem::path(targetPath).stem().wstring();
            if (!stem.empty()) tab.name = stem;
        }
        catch (...) {}

        if (isActive) {
            listFilePath = targetPath;
            originalListHash = tab.originalHash;
            // Clear per-item dirty flags on the live list.
            for (auto& item : replaceListData) item.isDirty = false;
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
        else {
            // Non-active tab: clear dirty flags on its stored data so
            // the flags do not linger when the user switches back.
            for (auto& item : tab.data) item.isDirty = false;
        }

        clearTabDirty(static_cast<int>(i));
        ++savedCount;
    }

    // Tab labels may have changed (untitled -> named) and dirty markers
    // should disappear for saved tabs.
    rebuildTabControl();

    if (savedCount == 0 && skippedCount == 0 && errorCount == 0) {
        showStatusMessage(LM.get(L"status_save_all_nothing"), MessageStatus::Info);
    }
    else if (errorCount > 0) {
        showStatusMessage(
            LM.get(L"status_save_all_errors",
                { std::to_wstring(savedCount), std::to_wstring(errorCount) }),
            MessageStatus::Error);
    }
    else {
        showStatusMessage(
            LM.get(L"status_save_all_done", { std::to_wstring(savedCount) }),
            MessageStatus::Success);
    }
}

// 3-button Save/Don't save/Cancel prompt for the tab at tabIndex.
int MultiReplace::checkForUnsavedChanges(int tabIndex) {
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return IDYES;
    TabState* tab = _tabs[tabIndex].get();

    // For the active tab the live data holds the most recent edits;
    // for inactive tabs the stored tab.data is authoritative.
    const bool isActive = (tabIndex == _activeTabIndex);

    if (tab->originalHash.matches(isActive ? replaceListData : tab->data)) return IDYES;  // not dirty, proceed

    // Message identifies the tab by filePath, or by tab name for
    // untitled tabs, so the user knows which tab is being asked about.
    std::wstring message;
    if (!tab->filePath.empty()) {
        std::wstring shortened = getShortenedFilePath(tab->filePath, 500);
        message = LM.get(L"msgbox_unsaved_changes_file", { shortened });
    }
    else {
        message = LM.get(L"msgbox_unsaved_changes_tab", { tab->name });
    }

    int result = MessageBox(
        nppData._nppHandle,
        message.c_str(),
        LM.get(L"msgbox_title_save_list").c_str(),
        MB_ICONWARNING | MB_YESNOCANCEL
    );

    if (result == IDNO)     return IDNO;      // discard changes
    if (result == IDCANCEL) return IDCANCEL;  // abort outer action

    // IDYES: save. Any save failure returns IDCANCEL so the caller's
    // destructive action (close/clear/load) aborts without data loss.
    if (isActive) {
        if (!listFilePath.empty()) {
            if (!saveListToCsv(listFilePath, replaceListData)) return IDCANCEL;
            return IDYES;
        }
        std::wstring filePath = promptSaveListToCsv();
        if (filePath.empty()) return IDCANCEL;
        if (!saveListToCsv(filePath, replaceListData)) return IDCANCEL;
        return IDYES;
    }

    // Inactive untitled tab: switch to it so the Save-As prompt runs
    // in the right tab's context and the save lands there.
    if (tab->filePath.empty()) {
        switchToTab(tabIndex);
        std::wstring filePath = promptSaveListToCsv();
        if (filePath.empty()) return IDCANCEL;
        if (!saveListToCsv(filePath, replaceListData)) return IDCANCEL;
        return IDYES;
    }

    // Named inactive tab: same pattern as saveAllTabs - format follows the
    // file extension, mirror baseline/dirty state onto the tab.
    if (saveTabToFile(tab->filePath, tab->data, *tab)) {
        tab->originalHash = ListHash::baselineOf(tab->data);
        for (auto& item : tab->data) item.isDirty = false;
        clearTabDirty(tabIndex);
        rebuildTabControl();
        return IDYES;
    }

    // Save failed: surface the error, abort the outer action.
    showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
    return IDCANCEL;
}

void MultiReplace::loadListFromCsvSilent(const std::wstring& filePath, std::vector<ReplaceItemData>& list, TabState* tabForSettings, bool raiseLegacyDialog) {
    // Open the CSV file
    std::ifstream inFile(std::filesystem::path(filePath), std::ios::binary);
    if (!inFile.is_open()) {
        std::wstring shortenedFilePathW = getShortenedFilePath(filePath, 500);
        throw CsvLoadException(Encoding::wstringToUtf8(LM.get(L"status_unable_to_open_file", { shortenedFilePathW })));
    }

    // Read raw bytes
    std::string raw((std::istreambuf_iterator<char>(inFile)), std::istreambuf_iterator<char>());
    inFile.close();

    // [BOM REMOVAL] strip BOM bytes if present
    size_t offset = 0;
    UINT cp = CP_UTF8;                                    // assume UTF-8
    if (raw.size() >= 3
        && static_cast<unsigned char>(raw[0]) == 0xEF
        && static_cast<unsigned char>(raw[1]) == 0xBB
        && static_cast<unsigned char>(raw[2]) == 0xBF)
    {
        offset = 3;                                       // skip BOM
    }
    else if (!Encoding::isValidUtf8(raw.data(), raw.size())) {
        cp = CP_ACP;                                      // fallback to ANSI
    }

    // Convert UTF-8 or ANSI bytes to std::wstring
    int wlen = MultiByteToWideChar(cp, 0, raw.c_str() + offset, static_cast<int>(raw.size() - offset), nullptr, 0);
    std::wstring content(wlen, L'\0');
    MultiByteToWideChar(cp, 0, raw.c_str() + offset, static_cast<int>(raw.size() - offset), &content[0], wlen);

    std::wstringstream contentStream(content);

    // Settings block only for .mrl; .mrtab and plain CSV start with data.
    const FileFormat fmt = resolveFormat(filePath);

    if (fmt.hasSettingsBlock) {
        std::map<std::wstring, std::wstring> blockMap;
        if (tryReadSettingsBlock(contentStream, blockMap) && tabForSettings) {
            applySettingsMapToTab(blockMap, *tabForSettings);
        }
    }

    // Read the remaining CSV text (after the optional settings block)
    // and split it quote-aware so multi-line quoted fields stay intact.
    // Record 0 is the header; the rest are data rows.
    std::wstring csvText(
        (std::istreambuf_iterator<wchar_t>(contentStream)),
        std::istreambuf_iterator<wchar_t>());

    // [v5-legacy] A V5 list under a non-.mrl name (e.g. .csv or the pre-v6
    // .ini) carries the old "Use Variables" header and is the internal
    // format. Recognize it up front so it decodes as Mr on the first read -
    // no second pass, no garbled intermediate. The dialog path below still
    // prompts a rename instead of adopting it silently.
    CsvListFormat::Dialect dialect = fmt.dialect;
    if (!raiseLegacyDialog && dialect == CsvListFormat::Dialect::Rfc4180 &&
        firstLineHasLegacyUseVariablesHeader(csvText)) {
        dialect = CsvListFormat::Dialect::Mr;
    }

    // Plain CSV may use comma or semicolon; sniff it from the header.
    // The internal escaped format is always comma-separated.
    const wchar_t delimiter = (dialect == CsvListFormat::Dialect::Rfc4180)
        ? CsvListFormat::detectDelimiter(csvText)
        : L',';
    std::vector<std::vector<std::wstring>> records =
        CsvListFormat::readRecords(csvText, dialect, delimiter);
    if (records.empty()) {
        throw CsvLoadException(Encoding::wstringToUtf8(LM.get(L"status_invalid_column_count")));
    }

    const std::vector<std::wstring>& headerCells = records.front();
    const CsvListFormat::HeaderIndex hdr = CsvListFormat::buildIndex(headerCells);
    const bool nameBased = hdr.looksLikeNames;

    // Legacy v5 list under non-.mrl name: prompt rename instead of mangling.
    if (raiseLegacyDialog &&
        lowerExtension(filePath) != L"mrl" &&
        ListCodec::hasLegacyUseVariablesHeader(headerCells)) {
        throw LegacyMrlCsvException();
    }

    // Legacy pre-V5 header: UseVariables column placed Regex before
    // Extended; swap the two flags on read. Kept as the migration path for
    // old lists renamed to .mrl (see the Use-Variables guard above).
    const bool swapRegexExtended = nameBased && ListCodec::needsRegexExtendedSwap(hdr, headerCells);

    // Find is required; everything else has a default.
    if (nameBased && !hdr.hasFind) {
        throw CsvLoadException(Encoding::wstringToUtf8(LM.get(L"status_invalid_column_count")));
    }

    // Temporary list to hold parsed items
    std::vector<ReplaceItemData> tempList;

    // Process each data record (skip record 0, the header).
    for (size_t r = 1; r < records.size(); ++r) {
        const std::vector<std::wstring>& columns = records[r];

        try {
            ReplaceItemData item;
            if (nameBased) {
                item = ListCodec::rowToItem(hdr, columns, swapRegexExtended);
            }
            else {
                // Legacy positional: 8=pre-comment, 9=+Comments, 10=+LastModified.
                // Column-count guard stays here to keep the localized message.
                if (columns.size() < 8 || columns.size() > 10) {
                    throw CsvLoadException(Encoding::wstringToUtf8(LM.get(L"status_invalid_column_count")));
                }
                item = ListCodec::rowToItemPositional(columns);
            }
            tempList.push_back(item);
        }
        catch (const CsvLoadException&) {
            throw;
        }
        catch (const std::exception&) {
            throw CsvLoadException(Encoding::wstringToUtf8(LM.get(L"status_invalid_data_in_columns")));
        }
    }

    // Loaded entries are new to the list, also when it is loaded again
    for (ReplaceItemData& item : tempList) item.id = generateUniqueID();

    // Transfer parsed data to the target list. An empty list (header
    // row only, no data rows) is a VALID state - for example, the
    // snapshot of an untitled tab the user never added anything to.
    // Callers that treat "empty" as an error condition do so via a
    // post-load check on the list, not an exception here.
    list = std::move(tempList);
}

void MultiReplace::loadListFromCsvIntoNewTab(const std::wstring& filePath)
{
    // Commit an in-progress list cell edit before we move away, and
    // capture live UI state (column widths, search options, etc.)
    // into the outgoing tab so the incoming tab's layout inheritance
    // sees up-to-date values.
    if (hwndEdit) {
        closeEditField(true);
    }
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    // Build the new tab. If the load fails we discard it before pushing.
    auto tab = std::make_unique<TabState>();

    // Inherit layout from the (now up-to-date) outgoing tab.
    inheritLayoutFromActiveTab(*tab);

    std::vector<ReplaceItemData> loaded;
    try {
        loadListFromCsvSilent(filePath, loaded, tab.get(), /*raiseLegacyDialog=*/true);
    }
    catch (const LegacyMrlCsvException&) {
        // Old MultiReplace list opened via the .csv (Excel) path. Guide the
        // user with a TaskDialog: the rename action is the main instruction
        // (large, emphasized), the reason follows as plain content.
        TASKDIALOGCONFIG tdc = { sizeof(TASKDIALOGCONFIG) };
        tdc.hwndParent = nppData._nppHandle;
        tdc.dwFlags = TDF_ALLOW_DIALOG_CANCELLATION | TDF_POSITION_RELATIVE_TO_WINDOW | TDF_SIZE_TO_CONTENT;
        tdc.pszWindowTitle = LM.getLPCW(L"legacy_csv_title");
        tdc.pszMainInstruction = LM.getLPCW(L"legacy_csv_instruction");
        tdc.pszContent = LM.getLPCW(L"legacy_csv_message");
        tdc.pszMainIcon = TD_INFORMATION_ICON;
        tdc.dwCommonButtons = TDCBF_OK_BUTTON;
        TaskDialogIndirect(&tdc, nullptr, nullptr, nullptr);
        return;
    }
    catch (const CsvLoadException& ex) {
        showStatusMessage(Encoding::utf8ToWString(ex.what()), MessageStatus::Error);
        return;
    }

    // Tab name follows the file stem; the preamble no longer carries one.
    std::wstring tabName;
    try {
        tabName = std::filesystem::path(filePath).stem().wstring();
    }
    catch (...) {}
    if (tabName.empty()) tabName = LM.get(L"tab_untitled");
    tab->name = tabName;

    tab->id = _nextTabId++;
    tab->filePath = filePath;
    tab->data = std::move(loaded);
    tab->originalHash = ListHash::baselineOf(tab->data);

    _tabs.push_back(std::move(tab));
    _activeTabIndex = static_cast<int>(_tabs.size()) - 1;

    URM.setActiveTab(_tabs[_activeTabIndex]->id);

    SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);

    restoreStateFromTab(*_tabs[_activeTabIndex]);

    rebuildTabControl();

    // Full UI refresh to reflect settings merged from the file's block.
    // Respects the lazy-relayout flag: if the window was resized while
    // this tab was inactive, the stored widths no longer fit and a
    // full Redistribute pass is needed; otherwise the stored widths
    // stand as they were captured.
    if (_replaceListView) {
        const bool needsRelayout = _tabs[_activeTabIndex]->needsRelayout;
        const WidthMode mode = needsRelayout
            ? WidthMode::Redistribute : WidthMode::UseStored;

        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(mode);
        autoShowCommentsColumn();
        ListView_SetItemCountEx(_replaceListView,
            static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
        SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        _tabs[_activeTabIndex]->needsRelayout = false;
    }
    setUIElementVisibility();
    updateHeaderSelection();

    if (replaceListData.empty()) {
        showStatusMessage(LM.get(L"status_no_valid_items_in_csv"), MessageStatus::Error);
    }
    else {
        const wchar_t* loadedKey = (resolveFormat(filePath).dialect == CsvListFormat::Dialect::Mr)
            ? L"status_items_loaded_from_mrl"
            : L"status_items_loaded_from_csv";
        showStatusMessage(LM.get(loadedKey,
            { std::to_wstring(replaceListData.size()) }), MessageStatus::Success);
    }
}

void MultiReplace::autoShowCommentsColumn() {
    if (isCommentsColumnVisible) return;

    bool hasComments = std::any_of(replaceListData.begin(), replaceListData.end(),
        [](const ReplaceItemData& item) { return !item.comments.empty(); });

    if (hasComments) {
        isCommentsColumnVisible = true;
        if (_replaceListView) {
            createListViewColumns();
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
    }
}

void MultiReplace::checkForFileChangesAtStartup() {
    // Walk all tabs and prompt per tab if its file has changed.
    // Non-active tabs have their data updated in-place; the active
    // tab also needs its live state (replaceListData / originalListHash)
    // refreshed so the ListView reflects the new content.
    for (size_t i = 0; i < _tabs.size(); ++i) {
        TabState& tab = *_tabs[i];
        if (tab.filePath.empty()) continue;

        const bool isActive = (static_cast<int>(i) == _activeTabIndex);

        checkSingleTabForFileChange(static_cast<int>(i));

        if (isActive) {
            // Mirror the (possibly updated) tab state back into the
            // live working members.
            replaceListData = tab.data;
            listFilePath = tab.filePath;
            originalListHash = tab.originalHash;
            autoShowCommentsColumn();
            ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
    }

    // No status message here: snapshot loading is plumbing, not a
    // user-initiated load. Success/error messages would be noise.
}

#pragma endregion

#pragma region INI

std::wstring MultiReplace::generateConfigFilePaths() {
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0'; // Ensure null-termination
    return std::wstring(configDir) + L"\\MultiReplace.ini";
}

// Snapshot directory holds per-tab .mrtab caches.
std::wstring MultiReplace::getSnapshotsDir()
{
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0';
    return std::wstring(configDir) + L"\\MultiReplace.tabs";
}

// [v5-legacy] Full path to the pre-v6 list file (V5 auto-saved its working list here).
std::wstring MultiReplace::getLegacyListPath()
{
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0';
    return std::wstring(configDir) + L"\\MultiReplaceList.ini";
}

void MultiReplace::migrateSnapshotsDir()
{
    // One-shot move from the legacy nested path "MultiReplace\snapshots"
    // to the flat "MultiReplace.tabs". Runs silently; failure leaves the
    // old files untouched so nothing can be lost.
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0';

    const std::wstring parentLegacy = std::wstring(configDir) + L"\\MultiReplace";
    const std::wstring legacyDir = parentLegacy + L"\\snapshots";
    const std::wstring newDir = getSnapshotsDir();

    std::error_code ec;
    if (!std::filesystem::exists(legacyDir, ec)) return;
    if (std::filesystem::exists(newDir, ec)) return; // already migrated

    if (!std::filesystem::create_directories(newDir, ec)) return;

    for (const auto& entry : std::filesystem::directory_iterator(legacyDir, ec)) {
        if (ec) break;
        if (!entry.is_regular_file(ec)) continue;
        const std::wstring destination = newDir + L"\\" + entry.path().filename().wstring();
        std::filesystem::rename(entry.path(), destination, ec);
        // ignore ec: best-effort move, leftovers stay in legacy dir
    }

    // Tidy up empty legacy folders (ignored on failure).
    std::filesystem::remove(legacyDir, ec);
    std::filesystem::remove(parentLegacy, ec);
}

bool MultiReplace::snapshotsDirExists()
{
    std::error_code ec;
    return std::filesystem::exists(getSnapshotsDir(), ec) && !ec;
}

bool MultiReplace::ensureSnapshotsDir()
{
    std::error_code ec;
    std::filesystem::create_directories(getSnapshotsDir(), ec);
    return !ec;
}

void MultiReplace::saveSettings() {
    static bool settingsSaved = false;
    if (settingsSaved) {
        return;
    }

    const auto settingsPath = generateConfigFilePaths();

    try {
        syncUIToCache();
        writeTabsToConfig();
        CFG.save(settingsPath);
        saveAllTabSnapshots();
        cleanupOrphanSnapshots();
    }
    catch (const std::exception& ex) {
        std::wstring errorMessage = LM.get(L"msgbox_error_saving_settings",
            { std::wstring(ex.what(), ex.what() + strlen(ex.what())) });
        MessageBox(nppData._nppHandle, errorMessage.c_str(),
            LM.get(L"msgbox_title_error").c_str(), MB_OK | MB_ICONERROR | MB_SETFOREGROUND);
    }
    settingsSaved = true;
}

void MultiReplace::loadSettingsToPanelUI() {

    // Loading the history for the Find text field in reverse order
    int findHistoryCount = CFG.readInt(L"History", L"FindTextHistoryCount", 0);
    for (int i = findHistoryCount - 1; i >= 0; --i) {
        std::wstring findHistoryItem = CFG.readString(L"History", L"FindTextHistory" + std::to_wstring(i), L"");
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FIND_EDIT), findHistoryItem);
    }

    // Loading the history for the Replace text field in reverse order
    int replaceHistoryCount = CFG.readInt(L"History", L"ReplaceTextHistoryCount", 0);
    for (int i = replaceHistoryCount - 1; i >= 0; --i) {
        std::wstring replaceHistoryItem = CFG.readString(L"History", L"ReplaceTextHistory" + std::to_wstring(i), L"");
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), replaceHistoryItem);
    }

    // Load Filter history
    int filterHistoryCount = CFG.readInt(L"History", L"FilterHistoryCount", 0);
    for (int i = filterHistoryCount - 1; i >= 0; --i) {
        std::wstring item = CFG.readString(L"History", L"FilterHistory" + std::to_wstring(i), L"");
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_FILTER_EDIT), item);
    }

    // Load Dir history
    int dirHistoryCount = CFG.readInt(L"History", L"DirHistoryCount", 0);
    for (int i = dirHistoryCount - 1; i >= 0; --i) {
        std::wstring item = CFG.readString(L"History", L"DirHistory" + std::to_wstring(i), L"");
        addStringToComboBoxHistory(GetDlgItem(_hSelf, IDC_DIR_EDIT), item);
    }

    // Reading and setting current "Find what" and "Replace with" texts
    std::wstring findText = CFG.readString(L"Current", L"FindText", L"");
    std::wstring replaceText = CFG.readString(L"Current", L"ReplaceText", L"");
    setTextInDialogItem(_hSelf, IDC_FIND_EDIT, findText);
    setTextInDialogItem(_hSelf, IDC_REPLACE_EDIT, replaceText);

    // Setting options based on the INI file
    bool wholeWord = CFG.readBool(L"Options", L"WholeWord", false);
    SendMessage(GetDlgItem(_hSelf, IDC_WHOLE_WORD_CHECKBOX), BM_SETCHECK, wholeWord ? BST_CHECKED : BST_UNCHECKED, 0);

    bool matchCase = CFG.readBool(L"Options", L"MatchCase", false);
    SendMessage(GetDlgItem(_hSelf, IDC_MATCH_CASE_CHECKBOX), BM_SETCHECK, matchCase ? BST_CHECKED : BST_UNCHECKED, 0);

    bool formulaSupport = CFG.readBool(L"Options", L"FormulaSupport",
        CFG.readBool(L"Options", L"UseVariables", false));
    SendMessage(GetDlgItem(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX), BM_SETCHECK, formulaSupport ? BST_CHECKED : BST_UNCHECKED, 0);

    // Selecting the appropriate search mode radio button based on the settings
    bool extended = CFG.readBool(L"Options", L"Extended", false);
    bool regex = CFG.readBool(L"Options", L"Regex", false);
    if (regex) {
        CheckRadioButton(_hSelf, IDC_NORMAL_RADIO, IDC_REGEX_RADIO, IDC_REGEX_RADIO);
    }
    else if (extended) {
        CheckRadioButton(_hSelf, IDC_NORMAL_RADIO, IDC_REGEX_RADIO, IDC_EXTENDED_RADIO);
    }
    else {
        CheckRadioButton(_hSelf, IDC_NORMAL_RADIO, IDC_REGEX_RADIO, IDC_NORMAL_RADIO);
    }

    // Setting additional options
    bool wrapAround = CFG.readBool(L"Options", L"WrapAround", false);
    SendMessage(GetDlgItem(_hSelf, IDC_WRAP_AROUND_CHECKBOX), BM_SETCHECK, wrapAround ? BST_CHECKED : BST_UNCHECKED, 0);

    bool replaceAtMatches = CFG.readBool(L"Options", L"ReplaceAtMatches", false);
    SendMessage(GetDlgItem(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX), BM_SETCHECK, replaceAtMatches ? BST_CHECKED : BST_UNCHECKED, 0);

    std::wstring editAtMatchesText = CFG.readString(L"Options", L"EditAtMatches", L"1");
    setTextInDialogItem(_hSelf, IDC_REPLACE_HIT_EDIT, editAtMatchesText);

    bool replaceButtonsMode = CFG.readBool(optSec(L"ButtonsMode"), L"ButtonsMode", false);
    SendMessage(GetDlgItem(_hSelf, IDC_2_BUTTONS_MODE), BM_SETCHECK, replaceButtonsMode ? BST_CHECKED : BST_UNCHECKED, 0);

    // "+ Bookmarks" companion mode for Mark Matches. Off by default -
    // most users only want the visual indicator. Persisted alongside
    // the other UI option toggles.
    bool bookmarkMatches = CFG.readBool(optSec(L"BookmarkMatches"), L"BookmarkMatches", false);
    SendMessage(GetDlgItem(_hSelf, IDC_BOOKMARK_MATCHES_CHECKBOX), BM_SETCHECK, bookmarkMatches ? BST_CHECKED : BST_UNCHECKED, 0);

    // Mark Replacements from the plugin menu, written when toggled
    _markReplacementsEnabled = isMarkReplacementsEnabled();
    if (_markReplacementsEnabled) applyReplaceMarksDwell(true);

    useListEnabled = CFG.readBool(optSec(L"UseList"), L"UseList", true);
    updateUseListState(false);

    ResultDock::setWrapEnabled(CFG.readBool(optSec(L"DockWrap"), L"DockWrap", false));
    ResultDock::setPurgeEnabled(CFG.readBool(optSec(L"DockPurge"), L"DockPurge", false));

    highlightMatchEnabled = CFG.readBool(optSec(L"HighlightMatch"), L"HighlightMatch", true);
    newEntriesAtTop = CFG.readBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    scrollToNewEntries = CFG.readBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    flowTabsIntroDontShowEnabled = CFG.readBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    flowTabsNumericAlignEnabled = CFG.readBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);

    muteSounds = CFG.readBool(optSec(L"MuteSounds"), L"MuteSounds", false);
    doubleClickEditsEnabled = CFG.readBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);

    // Side Effect: Update Hover Text Logic
    bool newHover = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);
    if (isHoverTextEnabled != newHover) {
        isHoverTextEnabled = newHover;
        if (instance && instance->_replaceListView) {
            DWORD ex = ListView_GetExtendedListViewStyle(instance->_replaceListView);
            if (isHoverTextEnabled) ex |= LVS_EX_INFOTIP; else ex &= ~LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(instance->_replaceListView, ex);
        }
    }

    // CFG.readInt for editFieldSize
    editFieldSize = CFG.readInt(optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    editFieldSize = std::clamp(editFieldSize, MIN_EDIT_FIELD_SIZE, MAX_EDIT_FIELD_SIZE);

    stayAfterReplaceEnabled = CFG.readBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    allFromCursorEnabled = CFG.readBool(optSec(L"AllFromCursor"), L"AllFromCursor", false);
    groupResultsEnabled = CFG.readBool(optSec(L"GroupResults"), L"GroupResults", false);

    // Lua runtime options
    _luaSafeModeEnabled = CFG.readBool(L"Lua", L"SafeMode", false);

    // Formula engine options (shared by all engines)
    _formulaErrorDialogEnabled = CFG.readBool(L"Engines", L"ShowErrorDialogs", true);

    // Loading and setting the scope
    int selection = CFG.readInt(L"Scope", L"Selection", 0);
    int columnMode = CFG.readInt(L"Scope", L"ColumnMode", 0);

    // Reading and setting specific scope settings
    std::wstring columnNum = CFG.readString(L"Scope", L"ColumnNum", L"1-50");
    setTextInDialogItem(_hSelf, IDC_COLUMN_NUM_EDIT, columnNum);

    std::wstring delimiter = CFG.readString(L"Scope", L"Delimiter", L",");
    setTextInDialogItem(_hSelf, IDC_DELIMITER_EDIT, delimiter);

    std::wstring quoteChar = CFG.readString(L"Scope", L"QuoteChar", L"\"");
    setTextInDialogItem(_hSelf, IDC_QUOTECHAR_EDIT, quoteChar);

    CSVheaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);

    // --- Load "Replace in Files" settings --------------------------
    _filesFilter = CFG.readString(L"ReplaceInFiles", L"Filter", L"*.*");

    std::wstring dir = CFG.readString(L"ReplaceInFiles", L"Directory", L"");
    setTextInDialogItem(_hSelf, IDC_DIR_EDIT, dir);

    bool inSub = CFG.readBool(L"ReplaceInFiles", L"InSubfolders", false);
    SendMessage(GetDlgItem(_hSelf, IDC_SUBFOLDERS_CHECKBOX), BM_SETCHECK, inSub ? BST_CHECKED : BST_UNCHECKED, 0);

    bool inHidden = CFG.readBool(L"ReplaceInFiles", L"InHiddenFolders", false);
    SendMessage(GetDlgItem(_hSelf, IDC_HIDDENFILES_CHECKBOX), BM_SETCHECK, inHidden ? BST_CHECKED : BST_UNCHECKED, 0);

    limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    maxFileSizeMB = static_cast<size_t>(CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100));
    skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    loadThreads = parseLoadThreads(CFG.readString(L"ReplaceInFiles", L"LoadThreads", L"auto"));

    // --- Load "Open Documents" panel settings ---
    _docsFilter = CFG.readString(L"OpenDocs", L"Filter", L"*.*");

    bool allDocs = CFG.readBool(L"OpenDocs", L"AllDocuments", true);
    SendMessage(GetDlgItem(_hSelf, IDC_ALL_DOCS_CHECKBOX), BM_SETCHECK,
        allDocs ? BST_CHECKED : BST_UNCHECKED, 0);

    // Panel-wide, not per list tab; the dropdown maps it to its entries (-1 is Marked)
    _docsTabColorMask = static_cast<unsigned>(CFG.readInt(L"OpenDocs", L"TabColorMask", 0));
    fillTabColorCombo();

    // Set filter edit field to the active mode's value
    const bool docsActive = (isReplaceAllInDocs || isFindAllInDocs);
    setTextInDialogItem(_hSelf, IDC_FILTER_EDIT, docsActive ? _docsFilter : _filesFilter);

    // Per-tab column state (widths, visibility, locks, order) is no
    // longer read from the legacy [ListColumns] section. It lives in
    // each tab's TabState and gets pushed into globals via
    // restoreStateFromTab when a tab is activated. Bootstrap paths
    // (ensurePrimaryTabExists) call applyDefaultColumnState themselves
    // for the very first tab.

    // Load file path; the hash V5 stored beside it is read in migrateLegacyList
    listFilePath = CFG.readString(L"File", L"ListFilePath", L"");

    if (selection) {
        CheckRadioButton(_hSelf, IDC_ALL_TEXT_RADIO, IDC_COLUMN_MODE_RADIO, IDC_SELECTION_RADIO);
        onSelectionChanged();
    }
    else if (columnMode) {
        CheckRadioButton(_hSelf, IDC_ALL_TEXT_RADIO, IDC_COLUMN_MODE_RADIO, IDC_COLUMN_MODE_RADIO);
    }
    else {
        CheckRadioButton(_hSelf, IDC_ALL_TEXT_RADIO, IDC_COLUMN_MODE_RADIO, IDC_ALL_TEXT_RADIO);
    }

    setUIElementVisibility();

    // --- FINAL UI REFRESH / SIDE EFFECTS ---
    if (instance) {
        // 1. Apply Tooltips state
        bool currentTooltips = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
        if (tooltipsEnabled != currentTooltips) {
            tooltipsEnabled = currentTooltips;
            instance->onTooltipsToggled(tooltipsEnabled);
        }
        else {
            tooltipsEnabled = currentTooltips; // Ensure sync
        }

        // 2. Update toolbar / use-list state
        instance->updateUseListState(false);

        // 2b. Sync toolbar icon button and tab row visibility with list state
        {
            const bool listShown = instance->useListEnabled || instance->keepListVisible;
            for (int id : { IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON, IDC_UP_BUTTON, IDC_DOWN_BUTTON }) {
                ShowWindow(GetDlgItem(instance->_hSelf, id), listShown ? SW_SHOW : SW_HIDE);
            }
            instance->setBottomRowVisible(listShown);
        }

        // 4. Rebuild ListView columns to reflect visibility changes
        if (instance->_replaceListView) {
            instance->createListViewColumns(); // Applies isFindCountVisible etc.

            // Refresh data and redraw
            ListView_SetItemCountEx(instance->_replaceListView, instance->replaceListData.size(), LVSICF_NOINVALIDATEALL);
            InvalidateRect(instance->_replaceListView, nullptr, TRUE);

            // Update Header Icons (Checkmarks)
            instance->updateHeaderSelection();
        }
    }
}

// Remove legacy INI entries from the cache after they have been
// consumed by the migration paths (loadTabsFromConfig / migrateLegacyList).
// The next save() writes only the current multi-tab layout.
void MultiReplace::dropLegacyConfigEntries()
{
    // Sections fully superseded by per-tab [Tabs] storage or, for
    // [Options], by optSec() routing. Dropping [Options] also clears
    // leftovers an accidental V5 downgrade may have re-pinned.
    static const wchar_t* const legacySections[] = {
        L"File", L"Current", L"ListColumns", L"Options"
    };
    for (const wchar_t* sec : legacySections) {
        CFG.eraseSection(sec);
    }

    // Keys moved from [Scope]/[ReplaceInFiles]/[OpenDocs] into per-tab storage;
    // those sections stay for their current globals.
    struct LegacyKey { const wchar_t* sec; const wchar_t* key; };
    static const LegacyKey legacyKeys[] = {
        { L"Scope",          L"Selection"        },
        { L"Scope",          L"ColumnMode"       },
        { L"Scope",          L"ColumnNum"        },
        { L"Scope",          L"Delimiter"        },
        { L"Scope",          L"QuoteChar"        },
        { L"ReplaceInFiles", L"Filter"           },
        { L"ReplaceInFiles", L"Directory"        },
        { L"ReplaceInFiles", L"InSubfolders"     },
        { L"ReplaceInFiles", L"InHiddenFolders"  },
        { L"OpenDocs",       L"Filter"           },
        { L"OpenDocs",       L"AllDocuments"     },
        { L"General",        L"OpenOnStartup"    },  // superseded by ReopenOnStartup
    };
    for (const auto& e : legacyKeys) {
        CFG.eraseKey(e.sec, e.key);
    }
}

void MultiReplace::loadSettings() {
    loadSettingsToPanelUI();

    // One-shot: move legacy "MultiReplace\snapshots" to "MultiReplace.tabs".
    migrateSnapshotsDir();

    if (snapshotsDirExists()) {
        // New layout: load tabs from the snapshots directory.
        loadTabsFromConfig();

        if (_tabs.empty()) {
            // Defensive: empty [Tabs] section but dir exists.
            // Create an untitled primary tab so the UI has data.
            replaceListData.clear();
            listFilePath.clear();
            originalListHash = ListHash::baselineOf(replaceListData);
            ensurePrimaryTabExists();
        }
    }
    else {
        // Pre-v6 list (MultiReplaceList.ini): user must rename to .mrl and load manually.
        migrateLegacyList();
    }

    // One-time legacy cleanup. After the migration above, the pre-
    // multi-tab INI keys have served their purpose: their values are
    // now in Tab 0 (legacy path) or were never needed (multi-tab
    // path). Drop them from the cache so the next shutdown writes a
    // clean, tab-only INI.
    dropLegacyConfigEntries();

    autoShowCommentsColumn();
    updateHeaderSelection();
    // Sync Enable/Disable of controls that depend on the search mode
    // (Regex disables Whole Word) and the scope (CSV buttons). Radios
    // set by restoreStateFromTab via CheckRadioButton do not fire
    // WM_COMMAND, so we must call this explicitly here.
    setUIElementVisibility();
    ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

}

void MultiReplace::ensurePrimaryTabExists()
{
    if (!_tabs.empty()) return;

    // Bootstrap path: no persisted tab to restore, so column-state
    // globals are still uninitialised. Seed them with plugin defaults
    // before captureStateIntoTab below copies them into the new tab.
    applyDefaultColumnState();

    auto tab = std::make_unique<TabState>();
    tab->id = _nextTabId++;

    // Fresh primary tab: pick up the user's preferred engine. This path
    // is only reached when there is no persisted tab to restore, so the
    // tab has no inherent engine yet.
    tab->engine = _defaultEngine;

    if (!listFilePath.empty()) {
        std::filesystem::path p(listFilePath);
        tab->name = p.stem().wstring();
        tab->filePath = listFilePath;
    }
    else {
        tab->name = untitledTabName(1);
        tab->filePath.clear();
    }

    tab->data = replaceListData;
    tab->originalHash = originalListHash;
    // Legacy users may have had unsaved edits when they shut down; if
    // so, data hash will differ from the persisted originalListHash.
    // Reflect that so the bullet indicator shows up.
    tab->isDirty = !tab->originalHash.matches(tab->data);

    _tabs.push_back(std::move(tab));
    _activeTabIndex = 0;
    URM.setActiveTab(_tabs[_activeTabIndex]->id);

    // Capture the freshly seeded globals (and any UI state populated
    // earlier in loadSettingsToPanelUI) into the new tab so they
    // survive the next tab-switch restore.
    captureStateIntoTab(*_tabs[_activeTabIndex]);
}

// Sync live ListView column widths back into the global width members.
void MultiReplace::readColumnWidthsFromListView()
{
    if (!_replaceListView) return;
    if (columnIndices[ColumnID::FIND_COUNT] != -1)
        findCountColumnWidth = ListView_GetColumnWidth(_replaceListView, columnIndices[ColumnID::FIND_COUNT]);
    if (columnIndices[ColumnID::REPLACE_COUNT] != -1)
        replaceCountColumnWidth = ListView_GetColumnWidth(_replaceListView, columnIndices[ColumnID::REPLACE_COUNT]);
    if (columnIndices[ColumnID::FIND_TEXT] != -1)
        findColumnWidth = ListView_GetColumnWidth(_replaceListView, columnIndices[ColumnID::FIND_TEXT]);
    if (columnIndices[ColumnID::REPLACE_TEXT] != -1)
        replaceColumnWidth = ListView_GetColumnWidth(_replaceListView, columnIndices[ColumnID::REPLACE_TEXT]);
    if (columnIndices[ColumnID::COMMENTS] != -1)
        commentsColumnWidth = ListView_GetColumnWidth(_replaceListView, columnIndices[ColumnID::COMMENTS]);
}

void MultiReplace::captureStateIntoTab(TabState& tab)
{
    // List data
    tab.data = replaceListData;
    tab.filePath = listFilePath;
    tab.originalHash = originalListHash;

    // Search options - read from UI controls
    tab.wholeWord = IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED;
    tab.matchCase = IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED;
    tab.formulaSupport = IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED;
    tab.wrapAround = IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED;
    tab.listEnabled = useListEnabled;
    tab.replaceAtMatches = IsDlgButtonChecked(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX) == BST_CHECKED;
    tab.replaceAtMatchesEdit = getTextFromDialogItem(_hSelf, IDC_REPLACE_HIT_EDIT);

    if (IsDlgButtonChecked(_hSelf, IDC_REGEX_RADIO) == BST_CHECKED)         tab.searchMode = 2;
    else if (IsDlgButtonChecked(_hSelf, IDC_EXTENDED_RADIO) == BST_CHECKED) tab.searchMode = 1;
    else                                                                    tab.searchMode = 0;

    // Scope
    if (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED)   tab.scope = 2;
    else if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED) tab.scope = 1;
    else                                                                    tab.scope = 0;
    tab.csvCols = getTextFromDialogItem(_hSelf, IDC_COLUMN_NUM_EDIT);
    tab.csvDelim = getTextFromDialogItem(_hSelf, IDC_DELIMITER_EDIT);
    tab.csvQuote = getTextFromDialogItem(_hSelf, IDC_QUOTECHAR_EDIT);

    // Input fields
    tab.findText = getTextFromDialogItem(_hSelf, IDC_FIND_EDIT);
    tab.replaceText = getTextFromDialogItem(_hSelf, IDC_REPLACE_EDIT);

    // Files / OpenDocs - the filter edit shows either _filesFilter or
    // _docsFilter depending on the current mode. Sync the currently
    // visible value back into its member before snapshotting.
    const bool docsMode = (isFindAllInDocs || isReplaceAllInDocs);
    if (docsMode) _docsFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    else          _filesFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    tab.filesFilter = _filesFilter;
    tab.docsFilter = _docsFilter;
    tab.directory = getTextFromDialogItem(_hSelf, IDC_DIR_EDIT);
    tab.inSubfolders = IsDlgButtonChecked(_hSelf, IDC_SUBFOLDERS_CHECKBOX) == BST_CHECKED;
    tab.inHiddenFolders = IsDlgButtonChecked(_hSelf, IDC_HIDDENFILES_CHECKBOX) == BST_CHECKED;
    tab.allDocuments = IsDlgButtonChecked(_hSelf, IDC_ALL_DOCS_CHECKBOX) == BST_CHECKED;

    // Column layout - first sync live state from ListView into globals
    // (widths from resize handles, order from drag-and-drop), then copy.
    readColumnWidthsFromListView();
    syncColumnOrderFromHeader();
    tab.findCountWidth = findCountColumnWidth;
    tab.replaceCountWidth = replaceCountColumnWidth;
    tab.findWidth = findColumnWidth;
    tab.replaceWidth = replaceColumnWidth;
    tab.commentsWidth = commentsColumnWidth;
    tab.findCountVisible = isFindCountVisible;
    tab.replaceCountVisible = isReplaceCountVisible;
    tab.commentsVisible = isCommentsColumnVisible;
    tab.timestampVisible = isTimestampColumnVisible;
    tab.deleteButtonVisible = isDeleteButtonVisible;
    tab.findLocked = findColumnLockedEnabled;
    tab.replaceLocked = replaceColumnLockedEnabled;
    tab.commentsLocked = commentsColumnLockedEnabled;
    tab.columnOrder = columnOrder;
    tab.columnSortOrder = columnSortOrder;
    tab.unsortedOrder = unsortedOrder;
}

void MultiReplace::restoreStateFromTab(const TabState& tab)
{
    // List data
    replaceListData = tab.data;
    listFilePath = tab.filePath;
    originalListHash = tab.originalHash;

    // Search options - push into UI
    CheckDlgButton(_hSelf, IDC_WHOLE_WORD_CHECKBOX, tab.wholeWord ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_MATCH_CASE_CHECKBOX, tab.matchCase ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX, tab.formulaSupport ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_WRAP_AROUND_CHECKBOX, tab.wrapAround ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_REPLACE_AT_MATCHES_CHECKBOX, tab.replaceAtMatches ? BST_CHECKED : BST_UNCHECKED);
    setTextInDialogItem(_hSelf, IDC_REPLACE_HIT_EDIT, tab.replaceAtMatchesEdit);

    const int searchRadio = (tab.searchMode == 2) ? IDC_REGEX_RADIO
        : (tab.searchMode == 1) ? IDC_EXTENDED_RADIO
        : IDC_NORMAL_RADIO;
    CheckRadioButton(_hSelf, IDC_NORMAL_RADIO, IDC_REGEX_RADIO, searchRadio);

    // Per-tab list state applies in Library Mode only; the flag is kept
    // regardless so it takes effect again once Library Mode is re-enabled.
    if (keepListVisible && useListEnabled != tab.listEnabled) {
        useListEnabled = tab.listEnabled;
        updateUseListState(false);
    }

    // Scope. Order matters here for two reasons:
    // 1) The scope radio is set FIRST, so even a brief paint pass during
    //    the CSV edit assignment shows the correct radio.
    // 2) The CSV edits trigger EN_CHANGE which would normally auto-flip
    //    the scope to Column. We suppress that side effect with the
    //    flag below; the user-driven auto-flip still works as before
    //    when the flag isn't set.
    {
        // If the outgoing tab was in CSV scope and the incoming tab is not,
        // tear down the CSV-only state (column highlight, flow tabs, delimiter
        // model) - exactly as a manual CSV->AllText switch does. The document
        // stays the same across MR list-tab switches, so _hScintilla already
        // points at the right buffer.
        const bool wasColumnScope = (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
        const bool willBeColumnScope = (tab.scope == 2);
        if (wasColumnScope && !willBeColumnScope) {
            handleClearDelimiterState();
        }
        // Leaving the Selection scope gives up the remembered areas, as a manual switch does
        if (IsDlgButtonChecked(_hSelf, IDC_SELECTION_RADIO) == BST_CHECKED && tab.scope != 1) {
            releaseAllSelectionScopes();
        }

        const int scopeRadio = (tab.scope == 2) ? IDC_COLUMN_MODE_RADIO
            : (tab.scope == 1) ? IDC_SELECTION_RADIO
            : IDC_ALL_TEXT_RADIO;
        CheckRadioButton(_hSelf, IDC_ALL_TEXT_RADIO, IDC_COLUMN_MODE_RADIO, scopeRadio);

        _suppressScopeAutoSelect = true;
        setTextInDialogItem(_hSelf, IDC_COLUMN_NUM_EDIT, tab.csvCols);
        setTextInDialogItem(_hSelf, IDC_DELIMITER_EDIT, tab.csvDelim);
        setTextInDialogItem(_hSelf, IDC_QUOTECHAR_EDIT, tab.csvQuote);
        _suppressScopeAutoSelect = false;
    }

    // Input fields
    setTextInDialogItem(_hSelf, IDC_FIND_EDIT, tab.findText);
    setTextInDialogItem(_hSelf, IDC_REPLACE_EDIT, tab.replaceText);

    // Files / OpenDocs - show the filter that matches the current mode
    _filesFilter = tab.filesFilter;
    _docsFilter = tab.docsFilter;
    const bool docsMode = (isFindAllInDocs || isReplaceAllInDocs);
    setTextInDialogItem(_hSelf, IDC_FILTER_EDIT, docsMode ? _docsFilter : _filesFilter);
    setTextInDialogItem(_hSelf, IDC_DIR_EDIT, tab.directory);
    CheckDlgButton(_hSelf, IDC_SUBFOLDERS_CHECKBOX, tab.inSubfolders ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_HIDDENFILES_CHECKBOX, tab.inHiddenFolders ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_ALL_DOCS_CHECKBOX, tab.allDocuments ? BST_CHECKED : BST_UNCHECKED);
    updateFilterControlsState();

    // Column layout - push into globals; ListView rebuild happens in switchToTab
    findCountColumnWidth = tab.findCountWidth;
    replaceCountColumnWidth = tab.replaceCountWidth;
    findColumnWidth = tab.findWidth;
    replaceColumnWidth = tab.replaceWidth;
    commentsColumnWidth = tab.commentsWidth;
    isFindCountVisible = tab.findCountVisible;
    isReplaceCountVisible = tab.replaceCountVisible;
    isCommentsColumnVisible = tab.commentsVisible;
    isTimestampColumnVisible = tab.timestampVisible;
    isDeleteButtonVisible = tab.deleteButtonVisible;
    findColumnLockedEnabled = tab.findLocked;
    replaceColumnLockedEnabled = tab.replaceLocked;
    commentsColumnLockedEnabled = tab.commentsLocked;
    columnOrder = tab.columnOrder;
    columnSortOrder = tab.columnSortOrder;
    unsortedOrder = tab.unsortedOrder;
}

// Flag all inactive tabs for relayout on next activation (on WM_SIZE).
void MultiReplace::markAllTabsNeedRelayout()
{
    // Raise the lazy-relayout flag on every inactive tab. The active
    // tab is handled synchronously by updateListViewAndColumns at the
    // call site, so its flag stays clear. Next activation of any
    // marked tab will trigger a full Redistribute instead of applying
    // the (now stale) stored widths.
    for (int i = 0; i < static_cast<int>(_tabs.size()); ++i) {
        if (i == _activeTabIndex) continue;
        if (_tabs[i]) _tabs[i]->needsRelayout = true;
    }
}

void MultiReplace::writeTabsToConfig()
{
    // Make sure the active tab's metadata reflects the live working
    // state (filePath may have changed via Save As, data via edits).
    if (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size())) {
        captureStateIntoTab(*_tabs[_activeTabIndex]);
    }

    // Bring inactive tabs in line with the current panel size so their
    // stored widths don't load stale next session.
    recomputeStoredWidthsForLazyTabs();

    // Rewritten whole, so keys of tabs closed since the last save don't linger
    CFG.eraseSection(L"Tabs");
    CFG.writeInt(L"Tabs", L"Count", static_cast<int>(_tabs.size()));
    CFG.writeInt(L"Tabs", L"Active", _activeTabIndex);

    for (size_t i = 0; i < _tabs.size(); ++i) {
        const TabState& t = *_tabs[i];
        const std::wstring prefix = L"Tab" + std::to_wstring(i);

        // Identity
        CFG.writeString(L"Tabs", prefix + L"_Name", t.name);
        CFG.writeString(L"Tabs", prefix + L"_Path", t.filePath);
        // Snapshot is stored as a filename relative to the snapshots dir.
        std::wstring snapshotName = L"tab" + std::to_wstring(i) + L".mrtab";
        CFG.writeString(L"Tabs", prefix + L"_Snapshot", snapshotName);

        // Persisted baseline so the dirty state survives a restart: _BaselineHash
        // in the hash the versions before 6.3 read, _ListHash in the current one.
        {
            wchar_t hashBuf[32];
            swprintf_s(hashBuf, L"%016llX",
                static_cast<unsigned long long>(t.originalHash.legacy));
            CFG.writeString(L"Tabs", prefix + L"_BaselineHash", hashBuf);
            CFG.writeString(L"Tabs", prefix + L"_ListHash", ListHash::toText(t.originalHash));
        }

        // The dirty state for the versions before 6.3: they set the baseline of
        // an untitled tab to its list at exit, and only this flag keeps it dirty.
        CFG.writeBool(L"Tabs", prefix + L"_IsDirty", t.isDirty);

        // Search options
        CFG.writeInt(L"Tabs", prefix + L"_SearchMode", t.searchMode);
        CFG.writeBool(L"Tabs", prefix + L"_WholeWord", t.wholeWord);
        CFG.writeBool(L"Tabs", prefix + L"_MatchCase", t.matchCase);
        CFG.writeBool(L"Tabs", prefix + L"_FormulaSupport", t.formulaSupport);
        CFG.writeBool(L"Tabs", prefix + L"_WrapAround", t.wrapAround);
        CFG.writeBool(L"Tabs", prefix + L"_ListEnabled", t.listEnabled);
        CFG.writeBool(L"Tabs", prefix + L"_ReplaceAtMatches", t.replaceAtMatches);
        CFG.writeString(L"Tabs", prefix + L"_ReplaceAtMatchesEdit", t.replaceAtMatchesEdit);
        CFG.writeBool(L"Tabs", prefix + L"_OnePass", t.onePass);
        CFG.writeString(L"Tabs", prefix + L"_Engine",
            MultiReplaceEngine::engineTypeToString(t.engine));

        // Scope
        CFG.writeInt(L"Tabs", prefix + L"_Scope", t.scope);
        CFG.writeString(L"Tabs", prefix + L"_CSVCols", t.csvCols);
        CFG.writeString(L"Tabs", prefix + L"_CSVDelim", t.csvDelim);
        CFG.writeString(L"Tabs", prefix + L"_CSVQuote", t.csvQuote);

        // Input fields
        CFG.writeString(L"Tabs", prefix + L"_FindText", t.findText);
        CFG.writeString(L"Tabs", prefix + L"_ReplaceText", t.replaceText);

        // Files / OpenDocs panel
        CFG.writeString(L"Tabs", prefix + L"_FilesFilter", t.filesFilter);
        CFG.writeString(L"Tabs", prefix + L"_DocsFilter", t.docsFilter);
        CFG.writeString(L"Tabs", prefix + L"_Directory", t.directory);
        CFG.writeBool(L"Tabs", prefix + L"_InSubfolders", t.inSubfolders);
        CFG.writeBool(L"Tabs", prefix + L"_InHiddenFolders", t.inHiddenFolders);
        CFG.writeBool(L"Tabs", prefix + L"_AllDocuments", t.allDocuments);

        // Column layout
        CFG.writeInt(L"Tabs", prefix + L"_FindCountWidth", t.findCountWidth);
        CFG.writeInt(L"Tabs", prefix + L"_ReplaceCountWidth", t.replaceCountWidth);
        CFG.writeInt(L"Tabs", prefix + L"_FindWidth", t.findWidth);
        CFG.writeInt(L"Tabs", prefix + L"_ReplaceWidth", t.replaceWidth);
        CFG.writeInt(L"Tabs", prefix + L"_CommentsWidth", t.commentsWidth);
        CFG.writeBool(L"Tabs", prefix + L"_FindCountVisible", t.findCountVisible);
        CFG.writeBool(L"Tabs", prefix + L"_ReplaceCountVisible", t.replaceCountVisible);
        CFG.writeBool(L"Tabs", prefix + L"_CommentsVisible", t.commentsVisible);
        CFG.writeBool(L"Tabs", prefix + L"_TimestampVisible", t.timestampVisible);
        CFG.writeBool(L"Tabs", prefix + L"_DeleteButtonVisible", t.deleteButtonVisible);
        CFG.writeBool(L"Tabs", prefix + L"_FindLocked", t.findLocked);
        CFG.writeBool(L"Tabs", prefix + L"_ReplaceLocked", t.replaceLocked);
        CFG.writeBool(L"Tabs", prefix + L"_CommentsLocked", t.commentsLocked);

        // Column order serialized as comma-separated ColumnID ints
        std::wstring orderStr;
        for (size_t k = 0; k < t.columnOrder.size(); ++k) {
            if (k > 0) orderStr += L",";
            orderStr += std::to_wstring(static_cast<int>(t.columnOrder[k]));
        }
        CFG.writeString(L"Tabs", prefix + L"_ColumnOrder", orderStr);
    }
}

void MultiReplace::saveAllTabSnapshots()
{
    if (!ensureSnapshotsDir()) return;

    const std::wstring dir = getSnapshotsDir();

    // Active tab was already captured in writeTabsToConfig(); no need
    // to do it again here.
    for (size_t i = 0; i < _tabs.size(); ++i) {
        TabState& t = *_tabs[i];
        t.snapshotPath = dir + L"\\tab" + std::to_wstring(i) + L".mrtab";
        saveTabToFile(t.snapshotPath, t.data, t);
    }
}

void MultiReplace::cleanupOrphanSnapshots()
{
    if (!snapshotsDirExists()) return;

    std::unordered_set<std::wstring> valid;
    for (const auto& t : _tabs) {
        if (!t->snapshotPath.empty()) {
            std::error_code ec;
            auto canon = std::filesystem::weakly_canonical(t->snapshotPath, ec);
            valid.insert(ec ? t->snapshotPath : canon.wstring());
        }
    }

    std::error_code ec;
    for (const auto& entry : std::filesystem::directory_iterator(getSnapshotsDir(), ec)) {
        if (ec) break;
        if (!entry.is_regular_file()) continue;
        auto p = entry.path();
        // Non-.mrtab files (e.g. stray pre-release .csv) are removed.
        if (p.extension() != L".mrtab") {
            std::error_code dummy;
            std::filesystem::remove(p, dummy);
            continue;
        }

        std::error_code ec2;
        auto canon = std::filesystem::weakly_canonical(p, ec2);
        std::wstring key = ec2 ? p.wstring() : canon.wstring();
        if (valid.find(key) == valid.end()) {
            std::error_code dummy;
            std::filesystem::remove(p, dummy);
        }
    }
}

void MultiReplace::loadTabsFromConfig()
{
    _tabs.clear();
    _nextTabId = 0;

    int count = CFG.readInt(L"Tabs", L"Count", 0);
    if (count <= 0) return;

    const std::wstring dir = getSnapshotsDir();

    // snapshots/ exists -> multi-tab era INI. Missing per-tab keys
    // take the regular TabState member-initializer defaults (kept in
    // sync with the readXxx defaults below). Legacy INI keys from the
    // pre-multi-tab layout are handled exclusively in the else branch
    // of loadSettings(); they are not consulted here.
    for (int i = 0; i < count; ++i) {
        const std::wstring prefix = L"Tab" + std::to_wstring(i);

        auto tab = std::make_unique<TabState>();
        tab->id = _nextTabId++;
        tab->name = CFG.readString(L"Tabs", prefix + L"_Name", L"");
        tab->filePath = CFG.readString(L"Tabs", prefix + L"_Path", L"");

        std::wstring snapshotName = CFG.readString(L"Tabs", prefix + L"_Snapshot", L"");
        if (snapshotName.empty()) {
            snapshotName = L"tab" + std::to_wstring(i) + L".mrtab";
        }
        tab->snapshotPath = dir + L"\\" + snapshotName;

        if (tab->name.empty()) {
            tab->name = untitledTabName(i + 1);
        }

        // Panel settings. Defaults here match TabState's member
        // initializers so a missing key leaves the field at its
        // declared default.
        tab->searchMode = CFG.readInt(L"Tabs", prefix + L"_SearchMode", 0);
        tab->wholeWord = CFG.readBool(L"Tabs", prefix + L"_WholeWord", false);
        tab->matchCase = CFG.readBool(L"Tabs", prefix + L"_MatchCase", false);
        tab->formulaSupport = CFG.readBool(L"Tabs", prefix + L"_FormulaSupport",
            CFG.readBool(L"Tabs", prefix + L"_UseVariables", false));
        tab->wrapAround = CFG.readBool(L"Tabs", prefix + L"_WrapAround", false);
        tab->listEnabled = CFG.readBool(L"Tabs", prefix + L"_ListEnabled", true);
        tab->replaceAtMatches = CFG.readBool(L"Tabs", prefix + L"_ReplaceAtMatches", false);
        tab->replaceAtMatchesEdit = CFG.readString(L"Tabs", prefix + L"_ReplaceAtMatchesEdit", L"1");
        tab->onePass = CFG.readBool(L"Tabs", prefix + L"_OnePass", false);
        {
            std::wstring engineStr = CFG.readString(L"Tabs", prefix + L"_Engine", L"Lua");
            tab->engine = MultiReplaceEngine::engineTypeFromString(engineStr);
            // engineInstance stays null - lazy creation on first use
        }

        tab->scope = CFG.readInt(L"Tabs", prefix + L"_Scope", 0);
        tab->csvCols = CFG.readString(L"Tabs", prefix + L"_CSVCols", L"1-50");
        tab->csvDelim = CFG.readString(L"Tabs", prefix + L"_CSVDelim", L",");
        tab->csvQuote = CFG.readString(L"Tabs", prefix + L"_CSVQuote", L"\"");

        tab->findText = CFG.readString(L"Tabs", prefix + L"_FindText", L"");
        tab->replaceText = CFG.readString(L"Tabs", prefix + L"_ReplaceText", L"");

        tab->filesFilter = CFG.readString(L"Tabs", prefix + L"_FilesFilter", L"*.*");
        tab->docsFilter = CFG.readString(L"Tabs", prefix + L"_DocsFilter", L"*.*");
        tab->directory = CFG.readString(L"Tabs", prefix + L"_Directory", L"");
        tab->inSubfolders = CFG.readBool(L"Tabs", prefix + L"_InSubfolders", false);
        tab->inHiddenFolders = CFG.readBool(L"Tabs", prefix + L"_InHiddenFolders", false);
        tab->allDocuments = CFG.readBool(L"Tabs", prefix + L"_AllDocuments", false);

        tab->findCountWidth = CFG.readInt(L"Tabs", prefix + L"_FindCountWidth", 50);
        tab->replaceCountWidth = CFG.readInt(L"Tabs", prefix + L"_ReplaceCountWidth", 50);
        tab->findWidth = CFG.readInt(L"Tabs", prefix + L"_FindWidth", 50);
        tab->replaceWidth = CFG.readInt(L"Tabs", prefix + L"_ReplaceWidth", 50);
        tab->commentsWidth = CFG.readInt(L"Tabs", prefix + L"_CommentsWidth", 50);
        tab->findCountVisible = CFG.readBool(L"Tabs", prefix + L"_FindCountVisible", false);
        tab->replaceCountVisible = CFG.readBool(L"Tabs", prefix + L"_ReplaceCountVisible", false);
        tab->commentsVisible = CFG.readBool(L"Tabs", prefix + L"_CommentsVisible", false);
        tab->timestampVisible = CFG.readBool(L"Tabs", prefix + L"_TimestampVisible", false);
        tab->deleteButtonVisible = CFG.readBool(L"Tabs", prefix + L"_DeleteButtonVisible", true);
        tab->findLocked = CFG.readBool(L"Tabs", prefix + L"_FindLocked", true);
        tab->replaceLocked = CFG.readBool(L"Tabs", prefix + L"_ReplaceLocked", false);
        tab->commentsLocked = CFG.readBool(L"Tabs", prefix + L"_CommentsLocked", true);

        // Column order: comma-separated ColumnID ints. Default empty
        // triggers a fallback to the standard order elsewhere.
        std::wstring orderStr = CFG.readString(L"Tabs", prefix + L"_ColumnOrder", L"");
        tab->columnOrder.clear();
        if (!orderStr.empty()) {
            std::wstringstream ss(orderStr);
            std::wstring token;
            while (std::getline(ss, token, L',')) {
                try {
                    int val = std::stoi(token);
                    tab->columnOrder.push_back(static_cast<ColumnID>(val));
                }
                catch (...) { /* skip invalid tokens */ }
            }
        }

        try {
            loadListFromCsvSilent(tab->snapshotPath, tab->data);

            // Baseline hash, in priority order:
            //   1. Persisted BaselineHash from the INI (set at shutdown).
            //   2. Hash of the on-disk file, if filePath is reachable.
            //   3. Hash of the snapshot (fallback for untitled tabs).
            const std::wstring hashStr =
                CFG.readString(L"Tabs", prefix + L"_BaselineHash", L"");
            bool haveBaseline = false;
            std::uint64_t legacyHash = 0;
            if (!hashStr.empty()) {
                try {
                    size_t consumed = 0;
                    const auto parsed = std::stoull(hashStr, &consumed, 16);
                    // Strict: the whole string must be valid hex. A
                    // partial match (e.g. "ABC XYZ" -> 0xABC) would
                    // silently accept a wrong hash, so we reject.
                    if (consumed == hashStr.size()) {
                        legacyHash = parsed;
                        haveBaseline = true;
                    }
                }
                catch (...) { /* malformed - fall through */ }
            }
            if (haveBaseline) {
                // _ListHash counts while it belongs to that legacy hash; else a version
                // before 6.3 wrote the baseline and it is worked out from list and file.
                tab->originalHash = ListHash::fromIni(
                    CFG.readString(L"Tabs", prefix + L"_ListHash", L""), legacyHash, tab->data,
                    [&](std::vector<ReplaceItemData>& fileData) {
                        if (tab->filePath.empty()) return false;
                        try {
                            loadListFromCsvSilent(tab->filePath, fileData, nullptr);
                            return true;
                        }
                        catch (const CsvLoadException&) {
                            return false;   // left to the file check at startup
                        }
                    });
            }
            if (!haveBaseline && !tab->filePath.empty()) {
                try {
                    std::vector<ReplaceItemData> fileData;
                    loadListFromCsvSilent(tab->filePath, fileData, nullptr);
                    tab->originalHash = ListHash::baselineOf(fileData);
                    haveBaseline = true;
                }
                catch (const CsvLoadException&) {
                    // File gone / unreadable: drop the reference so
                    // we don't keep prompting about it. Matches the
                    // error-path behavior in checkSingleTabForFileChange.
                    tab->filePath.clear();
                }
            }
            if (!haveBaseline) {
                tab->originalHash = ListHash::baselineOf(tab->data);
            }

            // Untitled: a version before 6.3 may have set the baseline to the list at exit
            if (tab->filePath.empty()) {
                tab->originalHash = ListHash::untitledBaseline(tab->originalHash, tab->data,
                    CFG.readBool(L"Tabs", prefix + L"_IsDirty", false));
            }
            tab->isDirty = !tab->originalHash.matches(tab->data);
        }
        catch (const CsvLoadException&) {
            // Missing or corrupt snapshot - keep tab with empty data.
            tab->data.clear();
            tab->originalHash = ListHash::baselineOf(tab->data);
            tab->isDirty = false;
        }

        _tabs.push_back(std::move(tab));
    }

    int active = CFG.readInt(L"Tabs", L"Active", 0);
    if (active < 0) active = 0;
    if (active >= static_cast<int>(_tabs.size())) active = static_cast<int>(_tabs.size()) - 1;
    _activeTabIndex = active;

    // Restore the active tab into the live working state and point the
    // undo/redo manager at the right per-tab stacks.
    if (!_tabs.empty()) {
        URM.setActiveTab(_tabs[_activeTabIndex]->id);
        restoreStateFromTab(*_tabs[_activeTabIndex]);
    }
}

void MultiReplace::migrateLegacyList()
{
    // [v5-legacy] V5 kept the working list (incl. unsaved edits) in
    // MultiReplaceList.ini in the internal format; v6 has no such
    // auto-restore. Load it here so the primary tab picks it up. Users
    // not coming from V5 have no such file - then replaceListData stays
    // empty and the primary tab starts blank.
    const std::wstring legacyListPath = getLegacyListPath();
    std::error_code ec;
    if (std::filesystem::exists(legacyListPath, ec)) {
        // .ini resolves to the internal (Mr) dialect; bad file: stay blank.
        try { loadListFromCsvSilent(legacyListPath, replaceListData); }
        catch (const CsvLoadException&) { replaceListData.clear(); }
    }

    // [v5-legacy] The baseline V5 stored for this list, in the hash of that time
    originalListHash = ListHash::rebase(CFG.readSizeT(L"File", L"OriginalListHash", 0), replaceListData, nullptr);

    // Wrap the (possibly loaded) state into a primary tab so further
    // code paths uniformly use the tab model. snapshots/ is created
    // on the next save.
    ensurePrimaryTabExists();

    // [v5-legacy] If the working list is file-backed, re-base the change
    // baseline to the file as v6 reads it (the V5-stored hash predates the
    // dialect handling). With no working list, adopt the file as content.
    // Keeps the freshly migrated tab in sync so the startup file-change
    // check stays silent instead of popping a reload prompt.
    if (!_tabs.empty() && !_tabs[0]->filePath.empty()) {
        std::error_code fec;
        if (std::filesystem::exists(_tabs[0]->filePath, fec)) {
            try {
                std::vector<ReplaceItemData> fileData;
                loadListFromCsvSilent(_tabs[0]->filePath, fileData);
                if (_tabs[0]->data.empty())
                    _tabs[0]->data = fileData;
                _tabs[0]->originalHash = ListHash::baselineOf(fileData);
                _tabs[0]->isDirty = !_tabs[0]->originalHash.matches(_tabs[0]->data);
            }
            catch (const CsvLoadException&) {}
        }
    }

    // V5 stored column visibility/lock state globally in [ListColumns];
    // V6 keeps it per-tab. Carry the user's choices into the primary tab.
    // Widths are intentionally not migrated (DPI-dependent, quickly redone).
    if (!_tabs.empty())
        migrateLegacyColumnVisibility(*_tabs[0]);
}

void MultiReplace::migrateLegacyColumnVisibility(TabState& tab)
{
    // One-shot V5->V6: only act when the legacy section is present.
    // Defaults mirror the V5 read defaults so a missing key keeps V5
    // behaviour. [ListColumns] is dropped afterwards by
    // dropLegacyConfigEntries; V6 never writes it again.
    if (!CFG.hasKey(L"ListColumns", L"CommentsVisible") &&
        !CFG.hasKey(L"ListColumns", L"FindCountVisible") &&
        !CFG.hasKey(L"ListColumns", L"FindColumnLocked"))
        return;

    tab.findCountVisible = CFG.readBool(L"ListColumns", L"FindCountVisible", false);
    tab.replaceCountVisible = CFG.readBool(L"ListColumns", L"ReplaceCountVisible", false);
    tab.commentsVisible = CFG.readBool(L"ListColumns", L"CommentsVisible", false);
    tab.deleteButtonVisible = CFG.readBool(L"ListColumns", L"DeleteButtonVisible", true);
    tab.findLocked = CFG.readBool(L"ListColumns", L"FindColumnLocked", true);
    tab.replaceLocked = CFG.readBool(L"ListColumns", L"ReplaceColumnLocked", false);
    tab.commentsLocked = CFG.readBool(L"ListColumns", L"CommentsColumnLocked", true);
}

void MultiReplace::checkSingleTabForFileChange(int tabIndex)
{
    if (tabIndex < 0 || tabIndex >= static_cast<int>(_tabs.size())) return;
    TabState& tab = *_tabs[tabIndex];
    if (tab.filePath.empty()) return;

    try {
        std::vector<ReplaceItemData> tempListFromFile;
        loadListFromCsvSilent(tab.filePath, tempListFromFile, nullptr);

        if (!tab.originalHash.matches(tempListFromFile)) {
            std::wstring shortenedFilePath = getShortenedFilePath(tab.filePath, 500);
            std::wstring message = LM.get(L"msgbox_file_modified_prompt", { shortenedFilePath });

            int response = MessageBox(nppData._nppHandle, message.c_str(),
                LM.get(L"msgbox_title_reload").c_str(),
                MB_YESNO | MB_ICONWARNING | MB_SETFOREGROUND);
            if (response == IDYES) {
                tab.data = tempListFromFile;
                tab.originalHash = ListHash::baselineOf(tempListFromFile);
                // Reloaded from disk = in sync = not dirty. Use the
                // centralized clear so the tab-control repaints the
                // dirty indicator away.
                clearTabDirty(tabIndex);
            }
        }
    }
    catch (const CsvLoadException&) {
        // File no longer accessible - silently clear reference, keep tab data.
        tab.filePath.clear();
        tab.originalHash = ListHash::baselineOf(tab.data);
        // The tab now has no external baseline to be dirty against,
        // so clear the flag through the centralized helper (also
        // refreshes the bullet indicator).
        clearTabDirty(tabIndex);
    }
}

// FlowTabs tab-strip functions live in MultiReplacePanel_FlowTabs.cpp.

// Reset per-tab column state (widths, visibility, locks, order) to
// DPI-scaled defaults. Used by bootstrap paths creating the primary tab.
void MultiReplace::applyDefaultColumnState()
{
    findColumnWidth = DEFAULT_COLUMN_WIDTH_FIND_scaled;
    replaceColumnWidth = DEFAULT_COLUMN_WIDTH_REPLACE_scaled;
    commentsColumnWidth = DEFAULT_COLUMN_WIDTH_COMMENTS_scaled;
    findCountColumnWidth = DEFAULT_COLUMN_WIDTH_FIND_COUNT_scaled;
    replaceCountColumnWidth = DEFAULT_COLUMN_WIDTH_REPLACE_COUNT_scaled;

    isFindCountVisible = false;
    isReplaceCountVisible = false;
    isCommentsColumnVisible = false;
    isTimestampColumnVisible = false;
    isDeleteButtonVisible = true;

    findColumnLockedEnabled = true;
    replaceColumnLockedEnabled = false;
    commentsColumnLockedEnabled = true;

    columnOrder.clear();
    initColumnOrder();
}

// Copy column layout between tabs. Sort order and list data are not copied.
void MultiReplace::copyLayoutFields(const TabState& src, TabState& dst) const
{
    // Column widths
    dst.findCountWidth = src.findCountWidth;
    dst.replaceCountWidth = src.replaceCountWidth;
    dst.findWidth = src.findWidth;
    dst.replaceWidth = src.replaceWidth;
    dst.commentsWidth = src.commentsWidth;

    // Column visibility
    dst.findCountVisible = src.findCountVisible;
    dst.replaceCountVisible = src.replaceCountVisible;
    dst.commentsVisible = src.commentsVisible;
    dst.timestampVisible = src.timestampVisible;
    dst.deleteButtonVisible = src.deleteButtonVisible;

    // Column locks
    dst.findLocked = src.findLocked;
    dst.replaceLocked = src.replaceLocked;
    dst.commentsLocked = src.commentsLocked;

    // Column order. Sort order is intentionally NOT copied:
    // it is content-dependent and should remain per tab.
    dst.columnOrder = src.columnOrder;
}

// Copy the active tab's column layout into dst so new tabs inherit it.
// Sort order and list data are not copied. No-op if no active tab.
void MultiReplace::inheritLayoutFromActiveTab(TabState& dst) const
{
    if (_activeTabIndex < 0 || _activeTabIndex >= static_cast<int>(_tabs.size())) {
        return;
    }
    copyLayoutFields(*_tabs[_activeTabIndex], dst);
}

// ===================================================================
// Tandem mode (experimental)
// ===================================================================
// Docks MR to a N++ edge (Bottom/Right/Left) and follows it, Winamp-style
// magnet. _tandemEnabled = user intent, _tandemDocked = runtime state.
// Persisted under [Tandem] (LastDockEdge, Enabled). Geometry/snap math
// lives in the tandem_dock library; this file is orchestration only.

#include "TandemDock.h"

namespace {
    // Bridge: MultiReplace::TandemDockEdge <-> tandem_dock::DockEdge.
    tandem_dock::DockEdge toLibEdge(MultiReplace::TandemDockEdge e)
    {
        switch (e) {
        case MultiReplace::TandemDockEdge::Bottom: return tandem_dock::DockEdge::Bottom;
        case MultiReplace::TandemDockEdge::Right:  return tandem_dock::DockEdge::Right;
        case MultiReplace::TandemDockEdge::Left:   return tandem_dock::DockEdge::Left;
        }
        return tandem_dock::DockEdge::Bottom;
    }
    MultiReplace::TandemDockEdge fromLibEdge(tandem_dock::DockEdge e)
    {
        switch (e) {
        case tandem_dock::DockEdge::Bottom: return MultiReplace::TandemDockEdge::Bottom;
        case tandem_dock::DockEdge::Right:  return MultiReplace::TandemDockEdge::Right;
        case tandem_dock::DockEdge::Left:   return MultiReplace::TandemDockEdge::Left;
        }
        return MultiReplace::TandemDockEdge::Bottom;
    }

    const wchar_t kTandemIniSection[] = L"Tandem";
    const wchar_t kTandemIniKey[] = L"LastDockEdge";
    const wchar_t kTandemIniKeyEnabled[] = L"Enabled";

    const wchar_t* edgeToIniString(MultiReplace::TandemDockEdge e)
    {
        switch (e) {
        case MultiReplace::TandemDockEdge::Right:  return L"Right";
        case MultiReplace::TandemDockEdge::Left:   return L"Left";
        case MultiReplace::TandemDockEdge::Bottom: return L"Bottom";
        }
        return L"Bottom";
    }
    MultiReplace::TandemDockEdge edgeFromIniString(const std::wstring& s)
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
        if (_tandemTimerId) {
            KillTimer(_hSelf, _tandemTimerId);
            _tandemTimerId = 0;
        }
        _tandemEnabled = false;
        _tandemDocked = false;
        _tandemSuspendedByHide = false;
        _tandemUserDragging = false;
        CFG.writeBool(kTandemIniSection, kTandemIniKeyEnabled, false);
        // Persist immediately. Without this, signalShutdown's
        // panel-closed branch would forceReload the INI before saving
        // and clobber the toggle. Mirrors toggleReopenOnStartup.
        const auto settingsPath = generateConfigFilePaths();
        CFG.save(settingsPath);
        showStatusMessage(LM.get(L"status_tandem_disabled"), MessageStatus::Info);
        return;
    }

    // Entering the feature. Persist the preference up front so it
    // survives an N++ shutdown even if the panel never opens this
    // session.
    _tandemEnabled = true;
    CFG.writeBool(kTandemIniSection, kTandemIniKeyEnabled, true);
    const auto settingsPath = generateConfigFilePaths();
    CFG.save(settingsPath);

    // Live actions only when the panel and host actually exist.
    // Without a panel there is nothing to dock; the next panel
    // open will pick up the persisted preference via
    // tandemRestoreFromIniIfEnabled().
    if (!IsWindow(_hSelf) || !IsWindow(nppData._nppHandle)) {
        showStatusMessage(LM.get(L"status_tandem_enabled"), MessageStatus::Info);
        return;
    }

    // Load persisted dock edge. If none exists yet (first-ever
    // tandem toggle), pick the host edge nearest to MR's current
    // position so the user gets an intuitive "dock where you
    // already are" behaviour instead of a jarring jump to Bottom.
    if (!tandemLoadEdgeFromIni()) {
        using namespace tandem_dock;
        const RECT mrVis = getVisualBounds(_hSelf);
        const RECT hostVis = getVisualBounds(nppData._nppHandle);
        _tandemDockEdge = fromLibEdge(pickNearestEdge(mrVis, hostVis));
    }

    _tandemTimerId = SetTimer(_hSelf, 0xFADE, 50, nullptr);

    // Dock only if MR already sits at a host edge. A panel parked
    // somewhere else stays where it is; the free tick docks it as
    // soon as it comes within magnet range.
    tandemDockIfNearHost();

    showStatusMessage(LM.get(L"status_tandem_enabled"), MessageStatus::Info);
}

bool MultiReplace::tandemRestoreFromIniIfEnabled()
{
    // Silent startup restore. Kept separate from toggleTandemMode()
    // so no toast appears and the INI is not re-written.
    // Returns true when state actually changed.

    if (_tandemEnabled) return false;

    const bool wantEnabled =
        CFG.readBool(kTandemIniSection, kTandemIniKeyEnabled, false);
    if (!wantEnabled) return false;

    if (!IsWindow(nppData._nppHandle)) return false;

    // Fallback if Enabled=true but LastDockEdge is missing (hand-edited INI).
    if (!tandemLoadEdgeFromIni()) {
        using namespace tandem_dock;
        const RECT mrVis = getVisualBounds(_hSelf);
        const RECT hostVis = getVisualBounds(nppData._nppHandle);
        _tandemDockEdge = fromLibEdge(pickNearestEdge(mrVis, hostVis));
    }

    _tandemEnabled = true;
    _tandemTimerId = SetTimer(_hSelf, 0xFADE, 50, nullptr);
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
    return CFG.readBool(kTandemIniSection, kTandemIniKeyEnabled, false);
}

// -------------------------------------------------------------------
//  State-transition helpers (internal)
// -------------------------------------------------------------------

bool MultiReplace::tandemDockIfNearHost()
{
    using namespace tandem_dock;
    if (!IsWindow(nppData._nppHandle)) return false;

    RECT mrRect{};
    if (!GetWindowRect(_hSelf, &mrRect)) return false;

    // Same magnet test the drag uses: dock only if MR already sits
    // within snap range of a host edge. Otherwise stay free - the
    // free tick engages once MR or N++ comes close enough.
    RECT probe = mrRect;
    const SnapResult snap = snapMovingRectToHost(
        &probe,
        getVisualBounds(nppData._nppHandle),
        getShadowOffsets(_hSelf));
    if (!snap.applied) return false;

    _tandemDockEdge = fromLibEdge(snap.edge);
    tandemDockToCurrentEdge();
    return true;
}

void MultiReplace::tandemDockToCurrentEdge()
{
    if (!IsWindow(nppData._nppHandle)) return;

    RECT mrRect{};
    if (!GetWindowRect(_hSelf, &mrRect)) return;
    _tandemDesiredMrHeight = mrRect.bottom - mrRect.top;
    _tandemDesiredMrWidth = mrRect.right - mrRect.left;
    _tandemDocked = true;
    _tandemPendingShrinkNpp = false;
    _tandemUserResize = false;
    _tandemSeamFollow = false;
    _tandemHostShrinkPx = 0; // fresh dock owes the host nothing yet
    _tandemLastNppRect = {};

    RECT r{};
    if (GetWindowRect(nppData._nppHandle, &r)) {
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
    if (!IsWindow(nppData._nppHandle)) return;
    if (IsZoomed(nppData._nppHandle) || IsIconic(nppData._nppHandle)) return;

    RECT h{};
    if (!GetWindowRect(nppData._nppHandle, &h)) return;
    const RECT hVis = tandem_dock::getVisualBounds(nppData._nppHandle);
    const RECT wa = tandem_dock::getWorkAreaUnionForRect(h);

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
    SetWindowPos(nppData._nppHandle, nullptr,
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

void MultiReplace::tandemPersistEdgeToIni() const
{
    CFG.writeString(kTandemIniSection, kTandemIniKey,
        edgeToIniString(_tandemDockEdge));
}

bool MultiReplace::tandemLoadEdgeFromIni()
{
    // Empty default: if we read back empty, no value was persisted
    // yet. Caller then picks a sensible initial edge (the one
    // nearest to MR's current position) rather than blindly
    // defaulting to Bottom.
    const std::wstring value =
        CFG.readString(kTandemIniSection, kTandemIniKey, L"");
    if (value.empty()) {
        return false;
    }
    _tandemDockEdge = edgeFromIniString(value);
    return true;
}

// -------------------------------------------------------------------
//  Timer-driven follow
// -------------------------------------------------------------------

// Win+Left/Right with the docked panel focused addresses the pair.
// The key is swallowed before the shell sees it (no snap animation on
// the panel, no shell snap state), and the pair is snapped by MR.
LRESULT CALLBACK MultiReplace::TandemSnapKeyHookProc(int code, WPARAM wParam, LPARAM lParam)
{
    if (code == HC_ACTION && (wParam == WM_KEYDOWN || wParam == WM_SYSKEYDOWN)) {
        const KBDLLHOOKSTRUCT* k = reinterpret_cast<const KBDLLHOOKSTRUCT*>(lParam);
        if ((k->vkCode == VK_LEFT || k->vkCode == VK_RIGHT) &&
            ((GetAsyncKeyState(VK_LWIN) | GetAsyncKeyState(VK_RWIN)) & 0x8000) &&
            !(GetAsyncKeyState(VK_SHIFT) & 0x8000) &&
            instance && instance->_tandemEnabled && instance->_tandemDocked &&
            GetForegroundWindow() == instance->_hSelf) {
            // A swallowed arrow must not leave a lone Win press behind,
            // or releasing Win would open the Start menu.
            INPUT dummy{};
            dummy.type = INPUT_KEYBOARD;
            dummy.ki.wVk = 0xFF;
            SendInput(1, &dummy, sizeof(INPUT));
            dummy.ki.dwFlags = KEYEVENTF_KEYUP;
            SendInput(1, &dummy, sizeof(INPUT));
            PostMessage(instance->_hSelf, WM_TANDEM_SNAP,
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

    if (!IsWindow(nppData._nppHandle)) {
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
    const bool mrMoved = !EqualRect(&mrNow, &_tandemLastMrRect);

    RECT r{};
    if (!GetWindowRect(nppData._nppHandle, &r)) return;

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
        if (seamOnly && (tandem_dock::mouseButtonDown() || _tandemSeamFollow)) {
            const RECT minFrame = calculateMinWindowFrame(_hSelf);
            const int minOuterH = minFrame.bottom;
            const int minOuterW = minFrame.right;
            if (_tandemDockEdge == TandemDockEdge::Bottom) {
                _tandemDesiredMrHeight = (std::max)(_tandemDesiredMrHeight - delta, minOuterH);
            }
            else {
                _tandemDesiredMrWidth = (std::max)(_tandemDesiredMrWidth - delta, minOuterW);
            }
            // N++ grew on its own border; it owes us that much less back.
            _tandemHostShrinkPx -= delta;
            if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
            _tandemSeamFollow = tandem_dock::mouseButtonDown();
        }
        else {
            _tandemSeamFollow = false;
        }
    }
    else if (!tandem_dock::mouseButtonDown()) {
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
    if (!IsWindow(nppData._nppHandle)) return;

    // Skip while the host is minimized - the visible rect is
    // bogus (off-screen) and would never qualify as "near" anyway.
    if (IsIconic(nppData._nppHandle)) return;

    // MR is free: dock as soon as it sits within magnet range of a
    // host edge (either window may have moved).
    if (tandemDockIfNearHost()) {
        tandemPersistEdgeToIni();
    }
}

// -------------------------------------------------------------------
//  Layout application
// -------------------------------------------------------------------

void MultiReplace::applyTandemLayout(const RECT& nppRect)
{
    using namespace tandem_dock;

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
    if (IsZoomed(nppData._nppHandle)) {
        const RECT monWa = getMonitorWorkArea(nppData._nppHandle);
        const ShadowOffsets hostSh = getShadowOffsets(nppData._nppHandle);
        const ShadowOffsets mrSh = getShadowOffsets(_hSelf);

        RECT hostVisTarget = monWa;
        int stripVis = 0;
        int waPrim = 0;
        if (_tandemDockEdge == TandemDockEdge::Bottom) {
            stripVis = (std::max)(_tandemDesiredMrHeight, minOuterH)
                - (mrSh.top + mrSh.bottom);
            waPrim = monWa.bottom - monWa.top;
        }
        else {
            stripVis = (std::max)(_tandemDesiredMrWidth, minOuterW)
                - (mrSh.left + mrSh.right);
            waPrim = monWa.right - monWa.left;
        }
        if (stripVis > waPrim - 200) stripVis = waPrim - 200; // host keeps DockInputs::minHostPrimary

        switch (_tandemDockEdge) {
        case TandemDockEdge::Bottom: hostVisTarget.bottom -= stripVis; break;
        case TandemDockEdge::Right:  hostVisTarget.right -= stripVis; break;
        case TandemDockEdge::Left:   hostVisTarget.left += stripVis; break;
        }

        ShowWindow(nppData._nppHandle, SW_RESTORE);
        SetWindowPos(nppData._nppHandle, nullptr,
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
    if (!GetWindowRect(nppData._nppHandle, &nppFull)) return;

    DockInputs in{};
    in.edge = toLibEdge(_tandemDockEdge);
    in.workArea = workArea;
    in.hostVisible = getVisualBounds(nppData._nppHandle);
    in.hostFull = nppFull;
    in.hostShadow = getShadowOffsets(nppData._nppHandle);
    in.clientShadow = getShadowOffsets(_hSelf);

    switch (_tandemDockEdge) {
    case TandemDockEdge::Bottom:
        in.desiredClientPrimary = _tandemDesiredMrHeight;
        in.minClientPrimary = minOuterH;
        break;
    case TandemDockEdge::Right:
    case TandemDockEdge::Left:
        in.desiredClientPrimary = _tandemDesiredMrWidth;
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
            if (placedH < _tandemDesiredMrHeight) _tandemDesiredMrHeight = placedH;
            break;
        }
        case TandemDockEdge::Right:
        case TandemDockEdge::Left: {
            const int placedW = layout.clientOuter.right - layout.clientOuter.left;
            if (placedW < _tandemDesiredMrWidth) _tandemDesiredMrWidth = placedW;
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
            SetWindowPos(nppData._nppHandle, nullptr,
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

    GetWindowRect(_hSelf, &_tandemLastMrRect);
}

// -------------------------------------------------------------------
//  Drag-time magnet (WM_MOVING)
// -------------------------------------------------------------------

void MultiReplace::tandemHandleMoving(RECT* pTargetRect)
{
    using namespace tandem_dock;
    if (!_tandemEnabled || !pTargetRect) return;
    if (!IsWindow(nppData._nppHandle))   return;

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
    const RECT          hostVis = getVisualBounds(nppData._nppHandle);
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
    using namespace tandem_dock;
    if (!IsWindow(nppData._nppHandle)) return;
    if (IsZoomed(nppData._nppHandle) || IsIconic(nppData._nppHandle)) return;

    RECT hostFull{};
    if (!GetWindowRect(nppData._nppHandle, &hostFull)) return;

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
        getVisualBounds(nppData._nppHandle),
        hostFull,
        getShadowOffsets(nppData._nppHandle),
        mrSh);

    if (!EqualRect(&seam.hostOuterTarget, &hostFull)) {
        const bool vert = (_tandemDockEdge == TandemDockEdge::Bottom);
        const int prevPrim = vert ? (hostFull.bottom - hostFull.top)
            : (hostFull.right - hostFull.left);
        const int newPrim = vert
            ? (seam.hostOuterTarget.bottom - seam.hostOuterTarget.top)
            : (seam.hostOuterTarget.right - seam.hostOuterTarget.left);
        SetWindowPos(nppData._nppHandle, nullptr,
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
    using namespace tandem_dock;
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

    if (!IsWindow(nppData._nppHandle)) {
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
            if (GetWindowRect(nppData._nppHandle, &hostFull)) {
                const SeamLayout seam = solveSeamDrag(
                    toLibEdge(_tandemDockEdge),
                    getVisualBounds(_hSelf),
                    getVisualBounds(nppData._nppHandle),
                    hostFull,
                    getShadowOffsets(nppData._nppHandle),
                    getShadowOffsets(_hSelf));

                if (!EqualRect(&seam.hostOuterTarget, &hostFull)) {
                    const bool vert = (_tandemDockEdge == TandemDockEdge::Bottom);
                    const int prevPrim = vert ? (hostFull.bottom - hostFull.top)
                        : (hostFull.right - hostFull.left);
                    const int newPrim = vert
                        ? (seam.hostOuterTarget.bottom - seam.hostOuterTarget.top)
                        : (seam.hostOuterTarget.right - seam.hostOuterTarget.left);
                    SetWindowPos(nppData._nppHandle, nullptr,
                        seam.hostOuterTarget.left,
                        seam.hostOuterTarget.top,
                        seam.hostOuterTarget.right - seam.hostOuterTarget.left,
                        seam.hostOuterTarget.bottom - seam.hostOuterTarget.top,
                        SWP_NOZORDER | SWP_NOACTIVATE);
                    _tandemHostShrinkPx += prevPrim - newPrim;
                    if (_tandemHostShrinkPx < 0) _tandemHostShrinkPx = 0;
                }

                if (_tandemDockEdge == TandemDockEdge::Bottom) {
                    _tandemDesiredMrHeight = seam.clientPrimaryOuter;
                }
                else {
                    _tandemDesiredMrWidth = seam.clientPrimaryOuter;
                }
                _tandemUserResize = true;
                RECT r{};
                if (GetWindowRect(nppData._nppHandle, &r)) {
                    applyTandemLayout(r);
                    _tandemLastNppRect = r;
                }
                _tandemUserResize = false;
            }
        }
        tandemPersistEdgeToIni();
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

// "Untitled 3" in the UI language, as Notepad++ names its new documents "new 3"
std::wstring MultiReplace::untitledTabName(int number)
{
    return LM.get(L"tab_untitled") + L" " + std::to_wstring(number);
}

void MultiReplace::addNewTab()
{
    // Commit an in-progress list cell edit before we move away.
    if (hwndEdit) {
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
    tab->id = _nextTabId++;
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
    // loadListFromCsvIntoNewTab). Sort order is not inherited by design.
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
        ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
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
    int activeId = -1;
    if (_activeTabIndex >= 0 && _activeTabIndex < n) {
        activeId = _tabs[_activeTabIndex]->id;
    }

    // Reorder the data vector.
    auto moving = std::move(_tabs[fromIdx]);
    _tabs.erase(_tabs.begin() + fromIdx);
    _tabs.insert(_tabs.begin() + toIdx, std::move(moving));

    // Restore active index by id lookup.
    if (activeId >= 0) {
        for (size_t i = 0; i < _tabs.size(); ++i) {
            if (_tabs[i]->id == activeId) {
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
    if (hwndEdit) {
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
    copy->id = _nextTabId++;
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
        ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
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
    if (hwndEdit) {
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
    const int origActiveId = (_activeTabIndex >= 0 && _activeTabIndex < static_cast<int>(_tabs.size()))
        ? _tabs[_activeTabIndex]->id
        : -1;

    // Standard Save / Don't Save / Cancel prompt for unsaved changes.
    TabState* tab = _tabs[tabIndex].get();
    if (checkForUnsavedChanges(tabIndex) == IDCANCEL) return;

    // Restore original active tab if the prompt switched away.
    if (origActiveId >= 0) {
        for (size_t i = 0; i < _tabs.size(); ++i) {
            if (_tabs[i]->id == origActiveId) {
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
            ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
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
    const int keepId = _tabs[keepTabIndex]->id;

    // Iterate from back to front. onTabClose handles its own dirty-tab
    // prompt; if the user picks Cancel we stop early so they aren't
    // forced through every remaining tab.
    int i = static_cast<int>(_tabs.size()) - 1;
    while (i >= 0 && _tabs.size() > 1) {
        if (_tabs[i]->id == keepId) {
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
    const bool emptyList = (_activeTabIndex == 0) ? replaceListData.empty() : last.data.empty();
    const bool defaultName = last.name.rfind(LM.get(L"tab_untitled") + L" ", 0) == 0;
    if (last.filePath.empty() && !last.isDirty && emptyList && defaultName) return;

    if (checkForUnsavedChanges(0) == IDCANCEL) return;

    // Mark the surviving tab as "no unsaved changes" so the subsequent
    // onTabClose below does not re-prompt the user. We just asked.
    if (_activeTabIndex == 0) {
        _tabs[0]->originalHash = ListHash::baselineOf(replaceListData);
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
static HRESULT CALLBACK SilentInfoIconProc(HWND hwnd, UINT msg, WPARAM, LPARAM, LONG_PTR)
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
        tdc.pfCallback = SilentInfoIconProc;
        tdc.dwCommonButtons = TDCBF_OK_BUTTON;
        TaskDialogIndirect(&tdc, nullptr, nullptr, nullptr);
        CFG.writeBool(L"Options", L"OnePassIntroShown", true);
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
        ? replaceListData
        : tab.data;

    if (!saveTabToFile(tab.filePath, listToSave, tab)) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    tab.originalHash = ListHash::baselineOf(listToSave);

    if (isActive) {
        originalListHash = tab.originalHash;
        // Per-item dirty markers cleared on the live list and mirrored
        // onto stored data, same pattern as onTabSaveAs.
        for (auto& item : replaceListData) item.isDirty = false;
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
        ? replaceListData
        : _tabs[tabIndex]->data;

    std::wstring chosen = promptSaveListToCsv(_tabs[tabIndex].get());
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
        listFilePath = chosen;
        originalListHash = tab.originalHash;
        // Clear per-item dirty markers on the live list - the list is
        // now in sync with the file.
        for (auto& item : replaceListData) item.isDirty = false;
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
        ? replaceListData
        : _tabs[tabIndex]->data;

    std::wstring chosen = promptSaveListToCsv(_tabs[tabIndex].get());
    if (chosen.empty()) return;

    if (!saveTabToFile(chosen, listToSave, *_tabs[tabIndex])) {
        showStatusMessage(LM.get(L"status_unable_to_save_file"), MessageStatus::Error);
        return;
    }

    const wchar_t* savedKey = (resolveFormat(chosen).dialect == CsvListFormat::Dialect::Mr)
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
        int r = MessageBox(nppData._nppHandle,
            LM.get(L"msgbox_reload_discard_prompt", { shortPath }).c_str(),
            LM.get(L"msgbox_title_reload").c_str(),
            MB_YESNO | MB_ICONWARNING | MB_SETFOREGROUND);
        if (r != IDYES) return;
    }

    // Read the saved file. On failure, leave the list untouched.
    std::vector<ReplaceItemData> fileList;
    try {
        loadListFromCsvSilent(tab.filePath, fileList, nullptr);
    }
    catch (const CsvLoadException& ex) {
        showStatusMessage(Encoding::utf8ToWString(ex.what()), MessageStatus::Error);
        return;
    }

    // Replace the list with the file content; the tab is now in sync and in its file order.
    replaceListData = fileList;
    for (auto& item : replaceListData) item.isDirty = false;
    columnSortOrder.clear();
    unsortedOrder.clear();
    updateHeaderSortDirection();
    tab.data = replaceListData;
    tab.originalHash = ListHash::baselineOf(fileList);
    originalListHash = tab.originalHash;

    ListView_SetItemCountEx(_replaceListView, static_cast<int>(replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
        findCountColumnWidth = activeTab.findCountWidth;
        replaceCountColumnWidth = activeTab.replaceCountWidth;
        findColumnWidth = activeTab.findWidth;
        replaceColumnWidth = activeTab.replaceWidth;
        commentsColumnWidth = activeTab.commentsWidth;
        isFindCountVisible = activeTab.findCountVisible;
        isReplaceCountVisible = activeTab.replaceCountVisible;
        isCommentsColumnVisible = activeTab.commentsVisible;
        isTimestampColumnVisible = activeTab.timestampVisible;
        isDeleteButtonVisible = activeTab.deleteButtonVisible;
        findColumnLockedEnabled = activeTab.findLocked;
        replaceColumnLockedEnabled = activeTab.replaceLocked;
        commentsColumnLockedEnabled = activeTab.commentsLocked;
        columnOrder = activeTab.columnOrder;

        // Suppress live-width sync; the globals now hold the source
        // layout but the live ListView still shows the old one until
        // the rebuild below.
        SuppressWidthSyncGuard widthGuard(_suppressLiveWidthSync);
        SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
        createListViewColumns(WidthMode::UseStored);
        ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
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

    if (hwndEdit) {
        closeEditField(true);
    }

    const bool isActive = (tabIndex == _activeTabIndex);
    if (isActive) {
        captureStateIntoTab(tab);
    }

    const std::wstring oldPath = tab.filePath;
    const bool oldIsCsv = (lowerExtension(oldPath) == L"csv");

    FileDialogUtil::Params dlg;
    dlg.owner = _hSelf;
    dlg.title = LM.get(L"panel_save_list");
    dlg.filters = {
        { LM.get(L"filetype_mrl"),       L"*.mrl" },
        { LM.get(L"filetype_csv_excel"), L"*.csv" }
    };
    dlg.defaultPath = oldPath;
    dlg.initialFilterIndex = oldIsCsv ? 1 : 0;
    dlg.defaultExtension = oldIsCsv ? std::wstring(L"csv") : std::wstring(L"mrl");
    dlg.pathMustExist = true;

    FileDialogUtil::Result picked = FileDialogUtil::showSave(dlg);
    if (!picked.ok) return;

    std::wstring chosen = applyExtensionForFilter(picked.path, picked.filterIndex + 1);
    if (_wcsicmp(chosen.c_str(), oldPath.c_str()) == 0) return;  // no change

    // Overwrite-confirm against the final path (after extension swap).
    std::error_code ecExists;
    if (std::filesystem::exists(chosen, ecExists)) {
        std::wstring shortPath = getShortenedFilePath(chosen, 500);
        int answer = MessageBox(nppData._nppHandle,
            LM.get(L"msgbox_confirm_overwrite_file", { shortPath }).c_str(),
            LM.get(L"msgbox_title_confirm").c_str(),
            MB_ICONWARNING | MB_YESNO);
        if (answer != IDYES) return;
    }

    const std::vector<ReplaceItemData>& listToSave = isActive ? replaceListData : tab.data;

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
        listFilePath = chosen;
        originalListHash = tab.originalHash;
        for (auto& item : replaceListData) item.isDirty = false;
        InvalidateRect(_replaceListView, nullptr, TRUE);
    }

    clearTabDirty(tabIndex);
    rebuildTabControl();
}

LRESULT CALLBACK MultiReplace::tabRenameEditProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp,
    UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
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
        RemoveWindowSubclass(hwnd, &MultiReplace::tabRenameEditProc, uIdSubclass);
        break;
    }

    return DefSubclassProc(hwnd, msg, wp, lp);
}

LRESULT CALLBACK MultiReplace::tabControlSubclassProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp,
    UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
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
        RemoveWindowSubclass(hwnd, &MultiReplace::tabControlSubclassProc, uIdSubclass);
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

// Panel alpha from the INI, never so low that the panel looks closed
BYTE MultiReplace::readTransparency(const wchar_t* key, BYTE fallback)
{
    return static_cast<BYTE>(std::clamp(CFG.readInt(L"Window", key, fallback),
        static_cast<int>(MIN_TRANSPARENCY), static_cast<int>(MAX_TRANSPARENCY)));
}

void MultiReplace::loadUIConfigFromIni()
{
    if (!dpiMgr) return;

    float oldScale = dpiMgr->getCustomScaleFactor();

    float customScaleFactor = CFG.readFloat(L"Window", L"ScaleFactor", 1.0f);
    dpiMgr->setCustomScaleFactor(customScaleFactor);

    // --- scaled constants --------------------------------------
    MIN_WIDTH_scaled = sx(MIN_WIDTH);
    MIN_HEIGHT_scaled = sy(MIN_HEIGHT);
    SHRUNK_HEIGHT_scaled = sy(SHRUNK_HEIGHT);
    DEFAULT_COLUMN_WIDTH_FIND_scaled = sx(DEFAULT_COLUMN_WIDTH_FIND);
    DEFAULT_COLUMN_WIDTH_REPLACE_scaled = sx(DEFAULT_COLUMN_WIDTH_REPLACE);
    DEFAULT_COLUMN_WIDTH_COMMENTS_scaled = sx(DEFAULT_COLUMN_WIDTH_COMMENTS);
    DEFAULT_COLUMN_WIDTH_FIND_COUNT_scaled = sx(DEFAULT_COLUMN_WIDTH_FIND_COUNT);
    DEFAULT_COLUMN_WIDTH_REPLACE_COUNT_scaled = sx(DEFAULT_COLUMN_WIDTH_REPLACE_COUNT);
    MIN_GENERAL_WIDTH_scaled = sx(MIN_GENERAL_WIDTH);

    // --- Hot-Reload Logic for Scaling --------------------------
    float ratio = 1.0f;  // No change by default
    if (std::abs(oldScale - customScaleFactor) > 0.001f)
    {
        ratio = customScaleFactor / oldScale;

        createFonts();
        applyFonts();

        RECT rc;
        if (GetWindowRect(_hSelf, &rc))
        {
            int currentW = rc.right - rc.left;
            int currentH = rc.bottom - rc.top;

            int newW = static_cast<int>(currentW * ratio);
            int newH = static_cast<int>(currentH * ratio);

            // This triggers WM_SIZE -> moveAndResizeControls(false)
            // Static controls will NOT move yet.
            SetWindowPos(_hSelf, nullptr, 0, 0, newW, newH,
                SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOCOPYBITS);

            adjustWindowSize();

            // We pass 'true' to override the static filter.
            moveAndResizeControls(true);
        }

        // Tab padding is scaled too; the panel has its new size now
        rebuildTabControl();
    }

    int savedLeft = CFG.readInt(L"Window", L"PosX", CENTER_ON_NPP);
    int savedTop = CFG.readInt(L"Window", L"PosY", CENTER_ON_NPP);

    useListEnabled = CFG.readBool(optSec(L"UseList"), L"UseList", true);
    keepListVisible = CFG.readBool(optSec(L"KeepListVisible"), L"KeepListVisible", false);
    listDimIntensity = CFG.readInt(optSec(L"DimIntensity"), L"DimIntensity", 50);
    tabMaxLength = std::clamp(CFG.readInt(optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
    {
        // DefaultEngine drives the engine choice for newly created tabs.
        // It is only updated by deliberate engine-selector clicks; loading
        // a list with a different engine does not change it. Read here on
        // startup so the user's last preference survives across sessions.
        const std::wstring engineStr = CFG.readString(optSec(L"DefaultEngine"), L"DefaultEngine", L"Lua");
        _defaultEngine = MultiReplaceEngine::engineTypeFromString(engineStr);
    }
    updateUseListState(false);

    int savedWidth = CFG.readInt(L"Window", L"Width", sx(INIT_WIDTH));
    if (ratio != 1.0f) {
        savedWidth = static_cast<int>(savedWidth * ratio);
    }
    int width = (savedWidth < MIN_WIDTH_scaled) ? MIN_WIDTH_scaled : savedWidth;

    useListOnHeight = CFG.readInt(L"Window", L"Height", sy(INIT_HEIGHT));
    // When scaling changed, the config value is at the old scale - rescale it
    if (ratio != 1.0f) {
        useListOnHeight = static_cast<int>(useListOnHeight * ratio);
    }
    if (useListOnHeight < MIN_HEIGHT_scaled) useListOnHeight = MIN_HEIGHT_scaled;

    int height = (useListEnabled || keepListVisible) ? useListOnHeight : SHRUNK_HEIGHT_scaled;

    // Center over Notepad++ on first run (when no position saved in INI)
    if (savedLeft == CENTER_ON_NPP || savedTop == CENTER_ON_NPP) {
        RECT rcNpp;
        if (::GetWindowRect(nppData._nppHandle, &rcNpp)) {
            int nppW = rcNpp.right - rcNpp.left;
            int nppH = rcNpp.bottom - rcNpp.top;
            windowRect.left = rcNpp.left + (nppW - width) / 2;
            windowRect.top = rcNpp.top + (nppH - height) / 2;
        }
        else {
            // Fallback if GetWindowRect fails
            windowRect.left = 100;
            windowRect.top = 100;
        }
    }
    else {
        windowRect.left = savedLeft;
        windowRect.top = savedTop;
    }

    windowRect.right = windowRect.left + width;
    windowRect.bottom = windowRect.top + height;

    // Per-tab column state (widths, visibility, locks, order) is no
    // longer read from the legacy [ListColumns] section. It lives in
    // each tab's TabState and gets pushed into globals via
    // restoreStateFromTab when a tab is activated. Reading these here
    // would clobber the active tab's state on every Settings Apply.

    foregroundTransparency = readTransparency(L"ForegroundTransparency", DEFAULT_FOREGROUND_TRANSPARENCY);
    backgroundTransparency = readTransparency(L"BackgroundTransparency", DEFAULT_BACKGROUND_TRANSPARENCY);

    tooltipsEnabled = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
    isHoverTextEnabled = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);

    resultDockPerEntryColorsEnabled = CFG.readBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    useListColorsForMarking = CFG.readBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    pickupSelection = CFG.readBool(optSec(L"PickupSelection"), L"PickupSelection", true);
    autoEscapeForFindInput = CFG.readBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);
    ResultDock::setPerEntryColorsEnabled(resultDockPerEntryColorsEnabled);

    if (_replaceListView)
    {
        // Settings reload - visibility is per-tab and gets restored via
        // restoreStateFromTab, so keep stored widths here.
        // A column rebuild is only required when the scale factor
        // actually changed; otherwise the existing columns are still
        // valid and the rebuild would only cause visible flicker.
        if (ratio != 1.0f) {
            SendMessage(_replaceListView, WM_SETREDRAW, FALSE, 0);
            createListViewColumns(WidthMode::UseStored);
            ListView_SetItemCountEx(_replaceListView, replaceListData.size(), LVSICF_NOINVALIDATEALL);
            SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }

        // The LVS_EX_INFOTIP toggle is handled in applyConfigSettingsOnly
        // with a diff-check; replicating it unconditionally here would
        // touch the ListView style on every Settings-Close.

        updateHeaderSelection();
    }

    if (_hSelf)
        SetWindowTransparency(_hSelf, foregroundTransparency);
}

const wchar_t* MultiReplace::optSec(const std::wstring& key)
{
    static const std::unordered_map<std::wstring, const wchar_t*> kSectionOf = {
        { L"StayAfterReplace",         L"SearchAndReplace" },
        { L"AllFromCursor",            L"SearchAndReplace" },
        { L"MuteSounds",               L"SearchAndReplace" },
        { L"PickupSelection",          L"SearchAndReplace" },
        { L"AutoEscapeForFindInput",   L"SearchAndReplace" },
        { L"DefaultEngine",            L"SearchAndReplace" },
        { L"MarkReplacements",         L"SearchAndReplace" },
        { L"DoubleClickEdits",         L"ListView" },
        { L"HoverText",                L"ListView" },
        { L"HighlightMatch",           L"ListView" },
        { L"KeepListVisible",          L"ListView" },
        { L"NewEntriesAtTop",          L"ListView" },
        { L"ScrollToNewEntries",       L"ListView" },
        { L"EditFieldSize",            L"ListView" },
        { L"UseList",                  L"ListView" },
        { L"DimIntensity",             L"ListView" },
        { L"GroupResults",             L"ResultDock" },
        { L"ResultDockPerEntryColors", L"ResultDock" },
        { L"DockWrap",                 L"ResultDock" },
        { L"DockPurge",                L"ResultDock" },
        { L"FlowTabsNumericAlign",     L"Csv" },
        { L"FlowTabsIntroDontShow",    L"Csv" },
        { L"DuplicateBookmarks",       L"Csv" },
        { L"ReportTemplate",           L"Report" },
        { L"ReportHeader",             L"Report" },
        { L"Tooltips",                 L"Appearance" },
        { L"UseListColorsForMarking",  L"Appearance" },
        { L"ButtonsMode",              L"Interface" },
        { L"BookmarkMatches",          L"Interface" },
        { L"TabMaxLength",             L"Interface" },
    };
    auto it = kSectionOf.find(key);
    return it != kSectionOf.end() ? it->second : L"Options";
}

MultiReplace::Settings MultiReplace::getSettings()
{
    // Always read from INI cache (single source of truth)
    Settings s{};
    s.tooltipsEnabled = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
    s.muteSounds = CFG.readBool(optSec(L"MuteSounds"), L"MuteSounds", false);
    s.doubleClickEditsEnabled = CFG.readBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);
    s.highlightMatchEnabled = CFG.readBool(optSec(L"HighlightMatch"), L"HighlightMatch", true);
    s.flowTabsIntroDontShowEnabled = CFG.readBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    s.flowTabsNumericAlignEnabled = CFG.readBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);
    s.isHoverTextEnabled = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);
    s.stayAfterReplaceEnabled = CFG.readBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    s.groupResultsEnabled = CFG.readBool(optSec(L"GroupResults"), L"GroupResults", false);
    s.allFromCursorEnabled = CFG.readBool(optSec(L"AllFromCursor"), L"AllFromCursor", false);
    s.keepListVisible = CFG.readBool(optSec(L"KeepListVisible"), L"KeepListVisible", false);
    s.newEntriesAtTop = CFG.readBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    s.scrollToNewEntries = CFG.readBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    s.listDimIntensity = CFG.readInt(optSec(L"DimIntensity"), L"DimIntensity", 50);
    s.tabMaxLength = std::clamp(CFG.readInt(optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
    s.limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    s.maxFileSizeMB = CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100);
    s.skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    s.searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    s.editFieldSize = CFG.readInt(optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    s.csvHeaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);
    s.resultDockPerEntryColorsEnabled = CFG.readBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    s.useListColorsForMarking = CFG.readBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    s.duplicateBookmarksEnabled = CFG.readBool(optSec(L"DuplicateBookmarks"), L"DuplicateBookmarks", false);
    s.pickupSelection = CFG.readBool(optSec(L"PickupSelection"), L"PickupSelection", true);
    s.autoEscapeForFindInput = CFG.readBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);
    return s;
}

void MultiReplace::writeStructToConfig(const Settings& s)
{
    // Write all logic options to ConfigManager
    CFG.writeBool(optSec(L"Tooltips"), L"Tooltips", s.tooltipsEnabled);
    CFG.writeBool(optSec(L"MuteSounds"), L"MuteSounds", s.muteSounds);
    CFG.writeBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", s.doubleClickEditsEnabled);
    CFG.writeBool(optSec(L"HighlightMatch"), L"HighlightMatch", s.highlightMatchEnabled);
    CFG.writeBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", s.flowTabsIntroDontShowEnabled);
    CFG.writeBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", s.flowTabsNumericAlignEnabled);
    CFG.writeBool(optSec(L"HoverText"), L"HoverText", s.isHoverTextEnabled);
    CFG.writeBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", s.stayAfterReplaceEnabled);
    CFG.writeBool(optSec(L"GroupResults"), L"GroupResults", s.groupResultsEnabled);
    CFG.writeBool(optSec(L"AllFromCursor"), L"AllFromCursor", s.allFromCursorEnabled);
    CFG.writeBool(optSec(L"KeepListVisible"), L"KeepListVisible", s.keepListVisible);
    CFG.writeBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", s.newEntriesAtTop);
    CFG.writeBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", s.scrollToNewEntries);
    CFG.writeInt(optSec(L"DimIntensity"), L"DimIntensity", s.listDimIntensity);
    CFG.writeInt(optSec(L"TabMaxLength"), L"TabMaxLength", s.tabMaxLength);
    CFG.writeBool(L"ReplaceInFiles", L"LimitFileSize", s.limitFileSizeEnabled);
    CFG.writeInt(L"ReplaceInFiles", L"MaxFileSizeMB", s.maxFileSizeMB);
    CFG.writeBool(L"ReplaceInFiles", L"SkipBinaryFiles", s.skipBinaryFilesEnabled);
    CFG.writeBool(L"ReplaceInFiles", L"SearchOpenDocs", s.searchOpenDocsEnabled);
    CFG.writeInt(optSec(L"EditFieldSize"), L"EditFieldSize", s.editFieldSize);
    CFG.writeInt(L"Scope", L"HeaderLines", s.csvHeaderLinesCount);
    CFG.writeBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", s.resultDockPerEntryColorsEnabled);
    CFG.writeBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", s.useListColorsForMarking);
    CFG.writeBool(optSec(L"DuplicateBookmarks"), L"DuplicateBookmarks", s.duplicateBookmarksEnabled);
    CFG.writeBool(optSec(L"PickupSelection"), L"PickupSelection", s.pickupSelection);
    CFG.writeBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", s.autoEscapeForFindInput);

    // Always surface the plain "CSV (Excel)" delimiter so it is visible and
    // editable in the INI. Seed "auto" only when no value exists yet; a
    // manual "," or ";" the user set is preserved. "auto" follows the
    // Windows list separator.
    {
        const std::wstring cur = CFG.readString(L"List", L"PlainCsvDelimiter", L"");
        CFG.writeString(L"List", L"PlainCsvDelimiter", cur.empty() ? L"auto" : cur);
    }
}

// Persistence keys for the "reopen panel on startup" feature.
//   ReopenOnStartup  : user preference, toggled via the plugin menu.
//   PanelWasVisible  : runtime flag written at NPPN_SHUTDOWN.
// Auto-reopen fires only when both are set. All reads and writes
// go through the CFG cache, which setInfo() populates before the
// first menu interaction or NPPN_READY.
static const wchar_t kGeneralIniSection[] = L"General";
static const wchar_t kGeneralIniKeyReopenOnStartup[] = L"ReopenOnStartup";
static const wchar_t kGeneralIniKeyPanelWasVisible[] = L"PanelWasVisible";

void MultiReplace::migrateLegacyStartupKeys()
{
    // Rename [General]/RestoreOnStartup -> ReopenOnStartup, preserving the
    // value. Guard avoids clobbering a value the new key may already hold.
    const wchar_t kLegacyReopenKey[] = L"RestoreOnStartup";

    const bool hasLegacy = !CFG.readString(
        kGeneralIniSection, kLegacyReopenKey, L"").empty();
    const bool hasCurrent = !CFG.readString(
        kGeneralIniSection, kGeneralIniKeyReopenOnStartup, L"").empty();

    if (hasLegacy && !hasCurrent) {
        const bool val = CFG.readBool(
            kGeneralIniSection, kLegacyReopenKey, false);
        CFG.writeBool(kGeneralIniSection, kGeneralIniKeyReopenOnStartup, val);
    }
    CFG.eraseKey(kGeneralIniSection, kLegacyReopenKey);
}

void MultiReplace::migrateOptionsLayout()
{
    // One-shot: split the historic catch-all [Options] section into
    // function-based sections. Runs only while the INI still carries the
    // old schema (IniSchemaVersion < 2). save() then writes the new layout,
    // so this is a no-op on every subsequent start.
    const wchar_t kSchemaKey[] = L"IniSchemaVersion";
    const int schema = CFG.readInt(kGeneralIniSection, kSchemaKey, 1);
    if (schema >= 2) return;

    // The 29 categorized keys. optSec() is the single source of truth for
    // the target section; moveKey is a no-op when the key is absent.
    static const wchar_t* const keys[] = {
        L"StayAfterReplace", L"AllFromCursor", L"MuteSounds", L"PickupSelection",
        L"AutoEscapeForFindInput", L"DefaultEngine",
        L"DoubleClickEdits", L"HoverText", L"HighlightMatch", L"KeepListVisible",
        L"EditFieldSize", L"UseList", L"DimIntensity",
        L"GroupResults", L"ResultDockPerEntryColors", L"DockWrap", L"DockPurge",
        L"FlowTabsNumericAlign", L"FlowTabsIntroDontShow", L"DuplicateBookmarks",
        L"ReportTemplate", L"ReportHeader",
        L"Tooltips", L"UseListColorsForMarking",
        L"ButtonsMode", L"BookmarkMatches", L"TabMaxLength",
    };
    for (const wchar_t* k : keys) {
        CFG.moveKey(L"Options", k, optSec(k));
    }

    CFG.writeInt(kGeneralIniSection, kSchemaKey, 2);
}

void MultiReplace::loadConfigOnce()
{
    const auto settingsPath = generateConfigFilePaths();
    CFG.load(settingsPath);

    // One-shot: migrate legacy INI keys that predate the current
    // schema. Must run here (not in dropLegacyConfigEntries, which
    // is tied to loadSettings / panel creation) because preferences
    // have to survive even when the user never opens the panel.
    migrateLegacyStartupKeys();
    migrateOptionsLayout();
}

void MultiReplace::syncUIToCache()
{
    // Window Position & Size
    RECT currentRect;
    GetWindowRect(_hSelf, &currentRect);
    CFG.writeInt(L"Window", L"PosX", currentRect.left);
    CFG.writeInt(L"Window", L"PosY", currentRect.top);
    CFG.writeInt(L"Window", L"Width", currentRect.right - currentRect.left);

    int height = currentRect.bottom - currentRect.top;
    if (useListEnabled) {
        useListOnHeight = height;
    }
    CFG.writeInt(L"Window", L"Height", useListOnHeight);

    // ScaleFactor: truncate to 1 decimal place like original code
    std::wstring scaleStr = std::to_wstring(dpiMgr->getCustomScaleFactor());
    size_t dotPos = scaleStr.find(L'.');
    if (dotPos != std::wstring::npos && dotPos + 2 < scaleStr.length()) {
        scaleStr = scaleStr.substr(0, dotPos + 2);
    }
    CFG.writeString(L"Window", L"ScaleFactor", scaleStr);

    CFG.writeInt(L"Window", L"ForegroundTransparency", foregroundTransparency);
    CFG.writeInt(L"Window", L"BackgroundTransparency", backgroundTransparency);

    // Column Widths are read from the live ListView into the global
    // members so captureStateIntoTab (called via writeTabsToConfig)
    // picks up the user's latest resize. The values themselves are
    // persisted per-tab under [Tabs]/TabN_*, not globally.
    readColumnWidthsFromListView();

    // Current Find/Replace Text, Search Options, Scope, Filter, Directory,
    // column widths/visibility/lock/order - all live per-tab now under
    // [Tabs]/TabN_*. Only settings-dialog options remain global.

    CFG.writeBool(optSec(L"ButtonsMode"), L"ButtonsMode", IsDlgButtonChecked(_hSelf, IDC_2_BUTTONS_MODE) == BST_CHECKED);
    CFG.writeBool(optSec(L"BookmarkMatches"), L"BookmarkMatches", IsDlgButtonChecked(_hSelf, IDC_BOOKMARK_MATCHES_CHECKBOX) == BST_CHECKED);
    CFG.writeBool(optSec(L"UseList"), L"UseList", useListEnabled);

    // Config-managed Options
    CFG.writeBool(optSec(L"Tooltips"), L"Tooltips", tooltipsEnabled);
    CFG.writeBool(optSec(L"HighlightMatch"), L"HighlightMatch", highlightMatchEnabled);
    CFG.writeBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", flowTabsIntroDontShowEnabled);
    CFG.writeBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", flowTabsNumericAlignEnabled);
    CFG.writeBool(optSec(L"MuteSounds"), L"MuteSounds", muteSounds);
    CFG.writeBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", doubleClickEditsEnabled);
    CFG.writeBool(optSec(L"HoverText"), L"HoverText", isHoverTextEnabled);
    CFG.writeInt(optSec(L"EditFieldSize"), L"EditFieldSize", editFieldSize);
    CFG.writeBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", stayAfterReplaceEnabled);
    CFG.writeBool(optSec(L"AllFromCursor"), L"AllFromCursor", allFromCursorEnabled);
    CFG.writeBool(optSec(L"GroupResults"), L"GroupResults", groupResultsEnabled);
    CFG.writeBool(optSec(L"KeepListVisible"), L"KeepListVisible", keepListVisible);
    CFG.writeBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", newEntriesAtTop);
    CFG.writeBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", scrollToNewEntries);
    CFG.writeInt(optSec(L"DimIntensity"), L"DimIntensity", listDimIntensity);
    CFG.writeInt(optSec(L"TabMaxLength"), L"TabMaxLength", tabMaxLength);
    CFG.writeString(optSec(L"DefaultEngine"), L"DefaultEngine",
        MultiReplaceEngine::engineTypeToString(_defaultEngine));
    CFG.writeBool(optSec(L"DockWrap"), L"DockWrap", ResultDock::wrapEnabled());
    CFG.writeBool(optSec(L"DockPurge"), L"DockPurge", ResultDock::purgeEnabled());

    // Lua Options
    CFG.writeBool(L"Lua", L"SafeMode", _luaSafeModeEnabled);

    // Formula engine options (shared by all engines). The toggle is set
    // through the settings dialog rather than from the panel, but we mirror
    // it back to the cache here for symmetry with the other persisted
    // engine flags above.
    CFG.writeBool(L"Engines", L"ShowErrorDialogs", _formulaErrorDialogEnabled);

    // Scope - only HeaderLines is global (settings-dialog)
    CFG.writeInt(L"Scope", L"HeaderLines", static_cast<int>(CSVheaderLinesCount));

    // Persist the current filter edit field into the active mode's member variable
    const bool savingDocsMode = (isReplaceAllInDocs || isFindAllInDocs);
    if (savingDocsMode)
        _docsFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    else
        _filesFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);

    // Replace in Files - only settings-dialog keys remain global
    CFG.writeBool(L"ReplaceInFiles", L"LimitFileSize", limitFileSizeEnabled);
    CFG.writeInt(L"ReplaceInFiles", L"MaxFileSizeMB", static_cast<int>(maxFileSizeMB));
    CFG.writeBool(L"ReplaceInFiles", L"SkipBinaryFiles", skipBinaryFilesEnabled);
    CFG.writeBool(L"ReplaceInFiles", L"SearchOpenDocs", searchOpenDocsEnabled);

    // INI only; "auto" is written too, so the switch can be found
    CFG.writeString(L"ReplaceInFiles", L"LoadThreads", (loadThreads < 0) ? L"auto" : std::to_wstring(loadThreads));

    // Open Documents - the tab color is panel-wide, not per list tab
    CFG.writeInt(L"OpenDocs", L"TabColorMask", static_cast<int>(_docsTabColorMask));

    // [File]/ListFilePath and [File]/OriginalListHash are no longer
    // written - per-tab equivalents are under [Tabs]. Legacy reads
    // remain in loadSettingsToPanelUI for one-time migration.

    // History
    syncHistoryToCache(GetDlgItem(_hSelf, IDC_FIND_EDIT), L"FindTextHistory");
    syncHistoryToCache(GetDlgItem(_hSelf, IDC_REPLACE_EDIT), L"ReplaceTextHistory");
    syncHistoryToCache(GetDlgItem(_hSelf, IDC_FILTER_EDIT), L"FilterHistory");
    syncHistoryToCache(GetDlgItem(_hSelf, IDC_DIR_EDIT), L"DirHistory");
}

void MultiReplace::syncHistoryToCache(HWND hComboBox, const std::wstring& keyPrefix)
{
    LRESULT count = SendMessage(hComboBox, CB_GETCOUNT, 0, 0);
    int itemsToSave = std::min(static_cast<int>(count), maxHistoryItems);

    CFG.writeInt(L"History", keyPrefix + L"Count", itemsToSave);

    for (int i = 0; i < itemsToSave; ++i) {
        LRESULT len = SendMessage(hComboBox, CB_GETLBTEXTLEN, i, 0);
        std::vector<wchar_t> buffer(static_cast<size_t>(len + 1));
        SendMessage(hComboBox, CB_GETLBTEXT, i, reinterpret_cast<LPARAM>(buffer.data()));
        std::wstring text(buffer.data());
        CFG.writeString(L"History", keyPrefix + std::to_wstring(i), text);
    }
}

void MultiReplace::applyConfigSettingsOnly()
{
    // Tooltip
    bool newTooltips = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
    if (tooltipsEnabled != newTooltips) {
        tooltipsEnabled = newTooltips;
        onTooltipsToggled(tooltipsEnabled);
    }

    // Boolean Options
    muteSounds = CFG.readBool(optSec(L"MuteSounds"), L"MuteSounds", false);
    doubleClickEditsEnabled = CFG.readBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);
    highlightMatchEnabled = CFG.readBool(optSec(L"HighlightMatch"), L"HighlightMatch", true);
    newEntriesAtTop = CFG.readBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    scrollToNewEntries = CFG.readBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    stayAfterReplaceEnabled = CFG.readBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    allFromCursorEnabled = CFG.readBool(optSec(L"AllFromCursor"), L"AllFromCursor", false);
    groupResultsEnabled = CFG.readBool(optSec(L"GroupResults"), L"GroupResults", false);
    flowTabsIntroDontShowEnabled = CFG.readBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    flowTabsNumericAlignEnabled = CFG.readBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);
    _luaSafeModeEnabled = CFG.readBool(L"Lua", L"SafeMode", false);
    _formulaErrorDialogEnabled = CFG.readBool(L"Engines", L"ShowErrorDialogs", true);
    limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    maxFileSizeMB = CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100);
    skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    pickupSelection = CFG.readBool(optSec(L"PickupSelection"), L"PickupSelection", true);
    autoEscapeForFindInput = CFG.readBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);

    // Library Mode: keep list visible
    setKeepListVisible(CFG.readBool(optSec(L"KeepListVisible"), L"KeepListVisible", false));

    // Dim intensity (0..100). A value change only affects the next
    // repaint of the dimmed list; no explicit refresh is needed here.
    int newDimIntensity = CFG.readInt(optSec(L"DimIntensity"), L"DimIntensity", 50);
    if (listDimIntensity != newDimIntensity) {
        listDimIntensity = newDimIntensity;
        // Repaint if the list is currently dimmed so the change is
        // visible immediately; otherwise it will naturally pick up
        // the new value at the next dim event.
        if (_replaceListView && (_altBypassActive || (!useListEnabled && keepListVisible))) {
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
    }

    resultDockPerEntryColorsEnabled = CFG.readBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    useListColorsForMarking = CFG.readBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    ResultDock::setPerEntryColorsEnabled(resultDockPerEntryColorsEnabled);

    // Hover Text
    bool newHover = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);
    if (isHoverTextEnabled != newHover) {
        isHoverTextEnabled = newHover;
        if (_replaceListView) {
            DWORD ex = ListView_GetExtendedListViewStyle(_replaceListView);
            if (isHoverTextEnabled) ex |= LVS_EX_INFOTIP; else ex &= ~LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(_replaceListView, ex);
        }
    }

    // Integer Options
    editFieldSize = CFG.readInt(optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    editFieldSize = std::clamp(editFieldSize, MIN_EDIT_FIELD_SIZE, MAX_EDIT_FIELD_SIZE);

    // Tab label length. On change, rebuild the tab strip so existing
    // labels pick up the new truncation immediately.
    int newTabMaxLength = std::clamp(CFG.readInt(optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
    if (tabMaxLength != newTabMaxLength) {
        tabMaxLength = newTabMaxLength;
        rebuildTabControl();
    }

    CSVheaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);

    // Column visibility used to live in [ListColumns] globals. It is
    // now per-tab and maintained via restoreStateFromTab on tab
    // switch. Reading [ListColumns] here would reset the active tab's
    // column visibility whenever the user clicks Apply in the config
    // dialog, so the block is intentionally gone.

    // Transparency
    foregroundTransparency = readTransparency(L"ForegroundTransparency", DEFAULT_FOREGROUND_TRANSPARENCY);
    backgroundTransparency = readTransparency(L"BackgroundTransparency", DEFAULT_BACKGROUND_TRANSPARENCY);
    if (_hSelf) SetWindowTransparency(_hSelf, foregroundTransparency);

    updateUseListState(false);

    // Sync toolbar icon button and tab row visibility with list state
    {
        const bool listShown = useListEnabled || keepListVisible;
        for (int id : { IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON, IDC_UP_BUTTON, IDC_DOWN_BUTTON }) {
            ShowWindow(GetDlgItem(_hSelf, id), listShown ? SW_SHOW : SW_HIDE);
        }
        setBottomRowVisible(listShown);
    }

    // ListView-affecting settings (Hover/InfoTip, KeepListVisible,
    // DimIntensity) are already handled above with diff-checks; a
    // blanket createListViewColumns + InvalidateRect here would only
    // cause flicker without changing anything visible.
    if (_replaceListView) {
        updateHeaderSelection();
    }
}

#pragma endregion

#pragma region Event Handling -- triggered in beNotified() in MultiReplace.cpp

void MultiReplace::processTextChange(SCNotification* notifyCode) {
    if (instance) instance->followLineOrder(notifyCode);
    if (!isLoggingEnabled) {
        return;
    }

    Sci_Position cursorPosition = notifyCode->position;
    Sci_Position addedLines = notifyCode->linesAdded;
    Sci_Position notifyLength = notifyCode->length;

    Sci_Position lineNumber = ::SendMessage(getScintillaHandle(), SCI_LINEFROMPOSITION, cursorPosition, 0);
    if (notifyCode->modificationType & SC_MOD_INSERTTEXT) {
        if (addedLines != 0) {
            logChanges.push_back({ ChangeType::Modify, lineNumber });
            Sci_Position lineStart = ::SendMessage(getScintillaHandle(), SCI_POSITIONFROMLINE, lineNumber, 0);
            Sci_Position insertLineNumber = (cursorPosition == lineStart) ? lineNumber : lineNumber + 1;
            LogEntry insertEntry;
            insertEntry.changeType = ChangeType::Insert;
            insertEntry.lineNumber = insertLineNumber;
            insertEntry.blockSize = static_cast<Sci_Position>(std::abs(addedLines));
            logChanges.push_back(insertEntry);
        }
        else {
            // Check if the last entry is a Modify on the same line
            if (logChanges.empty() || logChanges.back().changeType != ChangeType::Modify || logChanges.back().lineNumber != lineNumber) {
                logChanges.push_back({ ChangeType::Modify, lineNumber });
            }
        }
    }
    else if (notifyCode->modificationType & SC_MOD_DELETETEXT) {
        if (addedLines != 0) {
            // Special handling for deletions at position 0
            if (cursorPosition == 0 && notifyLength == 0) {
                logChanges.push_back({ ChangeType::Delete, 0 });
                return;
            }

            // Determine where deletion actually occurred
            Sci_Position lineStart = ::SendMessage(getScintillaHandle(), SCI_POSITIONFROMLINE, lineNumber, 0);
            Sci_Position deletePos = (cursorPosition == lineStart) ? lineNumber : lineNumber + 1;

            logChanges.push_back({ ChangeType::Modify, lineNumber });

            LogEntry deleteEntry;
            deleteEntry.changeType = ChangeType::Delete;
            deleteEntry.lineNumber = deletePos;
            deleteEntry.blockSize = static_cast<Sci_Position>(std::abs(addedLines));
            logChanges.push_back(deleteEntry);
        }
        else {
            // Check if the last entry is a Modify on the same line
            if (logChanges.empty() || logChanges.back().changeType != ChangeType::Modify || logChanges.back().lineNumber != lineNumber) {
                logChanges.push_back({ ChangeType::Modify, lineNumber });
            }
        }
    }
}

void MultiReplace::processLog() {
    // displayLogChangesInMessageBox();
    instance->handleDelimiterPositions(DelimiterOperation::Update);
}

// Text that replaces framed text stays in the remembered area: undo, redo, typing over a selection
void MultiReplace::processScopeFrameEdit(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self || !isWindowOpen || !self->m_scopeFrameAnnounced || self->m_ownReplace || DocCycleGuard::active()) return;
    HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (hSci != nppData._scintillaMainHandle && hSci != nppData._scintillaSecondHandle) return;
    if (notifyCode->modificationType & SC_MOD_BEFOREDELETE)
        self->m_scopeFrame.noteDelete(viewSend(hSci), notifyCode->position, notifyCode->length);
    else
        self->m_scopeFrame.keepInsert(viewSend(hSci), notifyCode->position, notifyCode->length);
}

// Changes in the views as Scintilla reports them: typed text, deleted marks for their undo, undo and redo of both
void MultiReplace::processReplaceMarksEdit(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self || self->m_ownReplace || self->m_replaceMarks.empty()) return;
    HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (hSci != nppData._scintillaMainHandle && hSci != nppData._scintillaSecondHandle) return;
    const int type = notifyCode->modificationType;
    const ReplaceMarks::Step step = (type & SC_PERFORMED_UNDO) ? ReplaceMarks::Step::Undo
        : (type & SC_PERFORMED_REDO) ? ReplaceMarks::Step::Redo : ReplaceMarks::Step::Edit;
    // Notepad++'s undo and redo leave a calltip open, a mark's would no longer match
    if (step != ReplaceMarks::Step::Edit && hSci == self->m_replaceTipView) self->cancelReplaceMarkTip();
    const ReplaceMarks::Send view = directSend(hSci);
    ReplaceMarks::Marks& marks = self->m_replaceMarks;
    if (type & SC_MOD_CONTAINER) marks.replayed(view, notifyCode->token, step == ReplaceMarks::Step::Undo);
    else if (type & SC_MOD_INSERTTEXT) marks.inserted(view, notifyCode->position, notifyCode->length, step);
    else if (type & SC_MOD_BEFOREDELETE) marks.deleting(view, notifyCode->position, notifyCode->length, step);
    else if (type & SC_MOD_DELETETEXT) marks.deleted(view, notifyCode->position, notifyCode->length, step);
}

// The view showing a document, if any
static HWND viewShowing(std::intptr_t document)
{
    for (HWND hSci : { nppData._scintillaMainHandle, nppData._scintillaSecondHandle }) {
        if (hSci && static_cast<std::intptr_t>(::SendMessage(hSci, SCI_GETDOCPOINTER, 0, 0)) == document)
            return hSci;
    }
    return nullptr;
}

// Edits in an aligned document: inserted text never becomes padding, padding that undo brings back is marked again
void MultiReplace::processFlowTabsEdit(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self || self->m_flowTabsDocs.empty()) return;
    HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (hSci != nppData._scintillaMainHandle && hSci != nppData._scintillaSecondHandle) return;
    self->m_flowTabs.onModified(directSend(hSci), notifyCode->modificationType, notifyCode->position,
        notifyCode->length, notifyCode->text, notifyCode->linesAdded);
}

// Saving writes the text without padding; once saved, the same padding comes back
void MultiReplace::onFileBeforeSave(UINT_PTR bufferId) {
    MultiReplace* self = instance;
    if (!self) return;
    const auto it = self->m_flowTabsDocs.find(bufferId);
    if (it == self->m_flowTabsDocs.end() || !self->m_flowTabs.padded(it->second)) return;
    const HWND hSci = viewShowing(it->second);
    if (!hSci) return;

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ScopedFlag noLog(isLoggingEnabled, false);
        self->m_flowTabs.switchOff(directSend(hSci), &ranges);
    }
    self->m_flowTabsSaving = bufferId;
    if (hSci == self->_hScintilla) self->afterFlowTabsChange(ranges, false, false);
}

// Notepad++ tells plugins nothing when it saves a copy or opens a menu: the padding goes out before a copy is saved and
// comes back after, a menu shows whether the current document has replacement marks, the context menu on one its commands
LRESULT CALLBACK MultiReplace::nppSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR, DWORD_PTR)
{
    if (!instance) return ::DefSubclassProc(hwnd, msg, wParam, lParam);
    switch (msg) {
    case WM_COMMAND:
        if (LOWORD(wParam) == IDM_FILE_SAVECOPYAS)
            return instance->saveCopyWithoutPadding([&] { return ::DefSubclassProc(hwnd, msg, wParam, lParam); });
        if (LOWORD(wParam) == IDM_VIEW_NPC || LOWORD(wParam) == IDM_VIEW_NPC_CCUNIEOL || LOWORD(wParam) == IDM_VIEW_ALL_CHARACTERS) {
            const LRESULT result = ::DefSubclassProc(hwnd, msg, wParam, lParam);
            ResultDock::instance().applyEditorDisplay();   // the results follow the editor's new symbols
            return result;
        }
        if (!lParam && instance->runReplaceMarksMenu(LOWORD(wParam))) return 0;
        break;
    case WM_CONTEXTMENU: {
        instance->prepareReplaceMarksMenu(reinterpret_cast<HWND>(wParam), lParam);
        const LRESULT result = ::DefSubclassProc(hwnd, msg, wParam, lParam);
        instance->m_replaceMarksMenu.pending = false;   // for the menu of this click only
        return result;
    }
    case WM_INITMENUPOPUP:
        syncMarkReplacementsMenu(reinterpret_cast<HMENU>(wParam));
        instance->fillReplaceMarksMenu(reinterpret_cast<HMENU>(wParam));
        break;
    case WM_DPICHANGED:   // the views take their new DPI after Notepad++ has
        if (instance->_hSelf) ::PostMessage(instance->_hSelf, WM_REPLACE_MARKS_STROKE, 0, 0);
        break;
    }
    return ::DefSubclassProc(hwnd, msg, wParam, lParam);
}

LRESULT MultiReplace::saveCopyWithoutPadding(const std::function<LRESULT()>& save)
{
    pointerToScintilla();
    if (!_hScintilla || !m_flowTabs.padded(directSend(_hScintilla)))
        return save();

    // The view keeps its picture while the file dialog is open
    const HWND hSci = _hScintilla;
    const ColumnTabs::Send view = directSend(hSci);
    std::vector<ColumnTabs::Range> removed;
    std::vector<ColumnTabs::Range> inserted;
    LRESULT result = 0;
    {
        ScopedRedrawLock redrawLock(hSci);
        ScopedFlag noLog(isLoggingEnabled, false);
        {
            WaitCursor wait;
            m_flowTabs.switchOff(view, &removed);
        }
        result = save();
        WaitCursor wait;
        m_flowTabs.realign(view, flowTabsSettings(), &inserted);
    }
    afterFlowTabsChange(removed, false, false);
    afterFlowTabsChange(inserted, true, true);
    return result;
}

// Text Scintilla copied or cut from an aligned document goes on the clipboard without the padding; line and block
// copies keep their marks for pasting
void MultiReplace::onClipboardUpdate()
{
    const HWND owner = ::GetClipboardOwner();
    if (!owner || (owner != nppData._scintillaMainHandle && owner != nppData._scintillaSecondHandle)) return;
    const ColumnTabs::Send view = directSend(owner);
    if (!m_flowTabs.padded(view)) return;

    static const UINT marks[] = { ::RegisterClipboardFormatW(L"MSDEVColumnSelect"), ::RegisterClipboardFormatW(L"Borland IDE Block Type"),
        ::RegisterClipboardFormatW(L"MSDEVLineSelect"), ::RegisterClipboardFormatW(L"VisualStudioEditorOperationsLineCutCopyClipboardTag") };
    std::wstring copied;
    std::vector<UINT> kept;
    if (!::OpenClipboard(_hSelf)) return;
    const DWORD sequence = ::GetClipboardSequenceNumber();
    if (const HANDLE h = ::GetClipboardData(CF_UNICODETEXT)) {
        if (const auto* p = static_cast<const wchar_t*>(::GlobalLock(h))) {
            copied.assign(p, ::wcsnlen(p, ::GlobalSize(h) / sizeof(wchar_t)));
            ::GlobalUnlock(h);
        }
    }
    for (const UINT mark : marks)
        if (mark && ::IsClipboardFormatAvailable(mark)) kept.push_back(mark);
    ::CloseClipboard();
    if (copied.empty()) return;

    const LRESULT cp = view(SCI_GETCODEPAGE, 0, 0);
    const UINT codePage = cp ? static_cast<UINT>(cp) : CP_ACP;
    std::string text = Encoding::wstringToBytes(copied, codePage);
    if (!m_flowTabs.copiedWithoutPadding(view, text)) return;
    const std::wstring stripped = Encoding::bytesToWString(text, codePage);

    const auto put = [](UINT format, const void* data, size_t size) {
        if (const HGLOBAL memory = ::GlobalAlloc(GMEM_MOVEABLE, size)) {
            if (void* p = ::GlobalLock(memory)) {
                std::copy_n(static_cast<const BYTE*>(data), size, static_cast<BYTE*>(p));
                ::GlobalUnlock(memory);
                if (::SetClipboardData(format, memory)) return;
            }
            ::GlobalFree(memory);
        }
    };
    // Only while the clipboard still holds what the view put there
    if (!::OpenClipboard(_hSelf)) return;
    if (::GetClipboardSequenceNumber() == sequence && ::EmptyClipboard()) {
        put(CF_UNICODETEXT, stripped.c_str(), (stripped.size() + 1) * sizeof(wchar_t));
        const BYTE block = 0x02;   // Borland: a block; the other marks count by being there
        for (const UINT mark : kept) put(mark, &block, 1);
    }
    ::CloseClipboard();
}

void MultiReplace::onFileSaved(UINT_PTR bufferId) {
    MultiReplace* self = instance;
    if (!self || self->m_flowTabsSaving != bufferId) return;
    self->m_flowTabsSaving = 0;
    if (self->m_flowTabsClosing) return;
    const auto it = self->m_flowTabsDocs.find(bufferId);
    if (it == self->m_flowTabsDocs.end()) return;
    const HWND hSci = viewShowing(it->second);
    if (!hSci) return;

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ScopedFlag noLog(isLoggingEnabled, false);
        self->m_flowTabs.realign(directSend(hSci), self->flowTabsSettings(), &ranges);
    }
    if (hSci == self->_hScintilla) self->afterFlowTabsChange(ranges, true, true);
}

void MultiReplace::onFileBeforeClose(UINT_PTR bufferId) {
    MultiReplace* self = instance;
    if (!self) return;
    // Closing one of two views (clone, move to the other view) leaves the document open with padding and CSV view
    const LRESULT inMain = ::SendMessage(nppData._nppHandle, NPPM_GETPOSFROMBUFFERID, bufferId, MAIN_VIEW);
    const LRESULT inSub = ::SendMessage(nppData._nppHandle, NPPM_GETPOSFROMBUFFERID, bufferId, SUB_VIEW);
    if (inMain != -1 && (inMain >> 30) != (inSub >> 30)) return;
    // Notepad++ may hand the id of a closed document to the next one it opens
    self->m_csvDocs.forget(bufferId);
    self->m_matchMarkDocs.erase(bufferId);
    if (self->m_matchMarkDocs.empty()) self->m_matchMarkTexts.clear();   // no marks left for a theme change to recolor
    if (bufferId == self->m_csvBuffer) {   // the panel's CSV view closes with it
        self->m_csvBuffer = 0;
        self->m_csvDocument = 0;
    }
    const auto marks = self->m_replaceMarkDocs.find(bufferId);
    if (marks != self->m_replaceMarkDocs.end()) {
        self->m_replaceMarks.forget(marks->second);
        self->m_replaceMarkDocs.erase(marks);
    }
    const auto it = self->m_flowTabsDocs.find(bufferId);
    if (it == self->m_flowTabsDocs.end()) return;
    self->m_flowTabs.forget(it->second);
    self->m_flowTabsDocs.erase(it);
}

// Notepad++ closes: no padding into files or session backups
void MultiReplace::onBeforeShutdown() {
    MultiReplace* self = instance;
    if (!self) return;
    self->m_flowTabsClosing = true;
    for (const auto& known : self->m_flowTabsDocs) {
        const std::intptr_t document = known.second;
        if (!self->m_flowTabs.padded(document)) continue;
        if (const HWND hSci = viewShowing(document)) {
            ScopedFlag noLog(isLoggingEnabled, false);
            self->m_flowTabs.switchOff(directSend(hSci), nullptr);
        }
    }
    self->syncFlowTabsState();
}

void MultiReplace::onCancelShutdown() {
    if (instance) instance->m_flowTabsClosing = false;
}

void MultiReplace::onZoom(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self) return;
    HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (hSci != nppData._scintillaMainHandle && hSci != nppData._scintillaSecondHandle) return;
    self->m_replaceMarks.applyStroke(viewSend(hSci));
    if (!self->m_flowTabsDocs.empty()) self->m_flowTabs.refreshStops(directSend(hSci));
}

// The mouse rests on a replacement mark: a calltip shows what it replaced, never over another calltip or a jump's
void MultiReplace::onDwellStart(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self || !self->_markReplacementsEnabled || self->m_replaceMarks.empty()) return;
    HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (hSci != nppData._scintillaMainHandle && hSci != nppData._scintillaSecondHandle) return;
    if (::SendMessage(hSci, SCI_CALLTIPACTIVE, 0, 0) && (!self->replaceTipShown(hSci) || self->m_replaceTipJump)) return;
    const auto x = static_cast<WPARAM>(notifyCode->x);
    const auto y = static_cast<LPARAM>(notifyCode->y);
    const ReplaceMarks::Send sci = viewSend(hSci);
    ReplaceMarks::Span mark = self->m_replaceMarks.at(sci, static_cast<std::intptr_t>(::SendMessage(hSci, SCI_CHARPOSITIONFROMPOINTCLOSE, x, y)));
    if (!mark.found())   // near a deletion's triangle
        mark = self->m_replaceMarks.deletionAt(sci, static_cast<std::intptr_t>(::SendMessage(hSci, SCI_POSITIONFROMPOINTCLOSE, x, y)));
    self->showReplaceMarkTip(hSci, mark, nullptr);
}

void MultiReplace::onDwellEnd(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    if (!self || self->m_replaceTipJump || static_cast<HWND>(notifyCode->nmhdr.hwndFrom) != self->m_replaceTipView) return;
    self->cancelReplaceMarkTip();
}

// The arrows of a jump's calltip go on to the previous or the next replacement
void MultiReplace::onCallTipClick(SCNotification* notifyCode) {
    MultiReplace* self = instance;
    const HWND hSci = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (!self || !self->m_replaceTipJump || !self->replaceTipShown(hSci) || hSci != currentEditorView()) return;
    if (notifyCode->position == 1 || notifyCode->position == 2) self->gotoReplacement(notifyCode->position == 2);
}

void MultiReplace::ensureModEventMask(HWND view) {
    if (!view) view = _hScintilla;
    if (!view) return;
    // Notepad++'s default mod-event mask omits SC_MOD_CONTAINER, which the undo steps of Flow Tabs and of the replacement
    // marks report through, and SC_MOD_BEFOREDELETE, which the scope frame, Flow Tabs and the marks need once in use
    const bool deletions = m_scopeFrameAnnounced || m_flowTabsAnnounced || m_replaceMarksAnnounced;
    const LRESULT wanted = SC_MOD_CONTAINER | (deletions ? SC_MOD_BEFOREDELETE : 0);
    const LRESULT mask = ::SendMessage(view, SCI_GETMODEVENTMASK, 0, 0);
    if (mask == 0) return;   // a run of MR's own with the notices off: it asks again once over
    // Notepad++ 8.7.7 and later keeps them in its own mask, which it sets again after reloads and other plugins' requests
    static LRESULT given = 0;
    if ((wanted & ~given) && nppAtLeast(8, 770)) {
        ::SendMessage(nppData._nppHandle, NPPM_ADDSCNMODIFIEDFLAGS, 0, wanted & ~given);
        given |= wanted;
    }
    const LRESULT now = ::SendMessage(view, SCI_GETMODEVENTMASK, 0, 0);   // also older versions, and plugins that narrow it
    if ((now & wanted) != wanted)
        ::SendMessage(view, SCI_SETMODEVENTMASK, (WPARAM)(now | wanted), 0);
}

// Resolve (view, index) from BufferID. Returns false if not found in any view.
static bool GetViewIndexFromBufferId(BufferId bufId, int& viewOut, int& indexOut)
{
    // Try MAIN view first, then SUB view.
    int pos = static_cast<int>(::SendMessage(nppData._nppHandle, NPPM_GETPOSFROMBUFFERID, (WPARAM)bufId, MAIN_VIEW));
    if (pos < 0)
        pos = static_cast<int>(::SendMessage(nppData._nppHandle, NPPM_GETPOSFROMBUFFERID, (WPARAM)bufId, SUB_VIEW));
    if (pos < 0) return false;

    viewOut = (pos >> 30) & 0x3;         // top 2 bits
    indexOut = (pos & 0x3FFFFFFF);        // low 30 bits
    return true;
}

// Post (not Send) an activation to avoid reentrancy freezes inside onDocumentSwitched().
// Returns false if the buffer no longer shows in a visible view: for a hidden one Notepad++ would activate that index here.
static bool PostActivateBufferId(BufferId bufId)
{
    for (const int view : { MAIN_VIEW, SUB_VIEW }) {
        const HWND sci = (view == MAIN_VIEW) ? nppData._scintillaMainHandle : nppData._scintillaSecondHandle;
        const int pos = static_cast<int>(::SendMessage(nppData._nppHandle, NPPM_GETPOSFROMBUFFERID, (WPARAM)bufId, view));
        if (pos < 0 || ((pos >> 30) & 0x3) != view || !::IsWindowVisible(sci)) continue;
        ::PostMessage(nppData._nppHandle, NPPM_ACTIVATEDOC, static_cast<WPARAM>(view), static_cast<LPARAM>(pos & 0x3FFFFFFF));
        return true;
    }
    return false;
}

void MultiReplace::onDocumentSwitched()
{
    MultiReplace* self = instance;
    if (!self) return;

    // Replacement marks switched off while this document was in the background, also with the panel closed; the dots
    // follow the document's fonts, deletions are reported beforehand once marks exist
    if (HWND view = currentEditorView()) {
        self->m_replaceMarks.dropStale(viewSend(view));
        self->m_replaceMarks.applyStroke(viewSend(view));
        if (self->m_replaceMarksAnnounced) self->ensureModEventMask(view);
        self->recolorMatchMarks(view);   // drawn for a theme changed since
    }
    if (!self->isWindowOpen) return;

    self->pointerToScintilla();
    if (!self->_hScintilla) return;
    HWND hSci = self->_hScintilla;

    // Re-arm MR's mod-event flags for the now-active view (mask is per view).
    self->ensureModEventMask();

    // MR is cycling documents itself: no user switch, only the mask above applies
    if (DocCycleGuard::active()) return;

    // Frames of areas given up while this document was in the background
    self->m_scopeFrame.dropStale(viewSend(hSci));

    const BufferId currBufId =
        (BufferId)::SendMessage(nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0);

    // Seed prev at first opportunity (e.g., first call after panel shows)
    if (g_prevBufId == 0)
        g_prevBufId = currBufId;

    // PHASE A: We posted an activation to the *previous* buffer, and it is now active.
    // Clean *here*, because now the leaving document is really active. The padding goes
    // out with an undo marker: Ctrl+Z there brings it back.
    if (g_cleanInProgress && g_pendingCleanId == currBufId)
    {
        std::vector<ColumnTabs::Range> ranges;
        {
            WaitCursor wait;
            ScopedRedrawLock redrawLock(hSci);
            ScopedFlag noLog(isLoggingEnabled, false);
            self->m_flowTabs.switchOff(directSend(hSci), &ranges);
        }
        self->afterFlowTabsChange(ranges, false, false);
        self->noteCsvText();   // the text this document is left with

        // Now go back to the originally requested target buffer, asynchronously (not into a hidden view).
        const BufferId backId = g_returnBufId;
        g_pendingCleanId = 0;
        g_cleanInProgress = false;
        // No way back (closed, or in a view that closed): this document stays, without its padding
        if (!PostActivateBufferId(backId))
            self->showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
        return; // stop here; arrival on target continues in the next call
    }

    // PHASE B: Natural user switch (we just arrived on a target buffer).
    // If the previous buffer has padding, schedule an async hop back to clean it.
    // Aligned by tab stops only, it lost them with the view and is aligned no more.
    const bool differentDoc = (g_prevBufId != 0 && g_prevBufId != currBufId);
    const auto prev = self->m_flowTabsDocs.find(g_prevBufId);
    const bool prevKnown = differentDoc && prev != self->m_flowTabsDocs.end();
    const bool prevHasPads = prevKnown && self->m_flowTabs.padded(prev->second);
    if (prevKnown && !prevHasPads)
        self->m_flowTabs.leave(prev->second);

    if (!g_cleanInProgress && prevHasPads)
    {
        // Remember where to return after cleaning; then hop back asynchronously.
        g_returnBufId = currBufId;
        g_pendingCleanId = g_prevBufId;
        g_cleanInProgress = true;
        if (!PostActivateBufferId(g_prevBufId))
        {
            // Buffer was closed or shows only in a hidden view - abandon cleanup.
            g_pendingCleanId = 0;
            g_cleanInProgress = false;
            // Fall through to normal arrival housekeeping below.
        }
        else
        {
            return; // we will clean in the next onDocumentSwitched() (when prev becomes active)
        }
    }

    // From here: normal "arrival" housekeeping for the active doc (cheap; no text scans).
    // The view dropped the tab stops with the previous document; a clone of an aligned one gets them here.
    const ColumnTabs::Send arrived = directSend(hSci);
    if (self->m_flowTabs.aligned(arrived)) {
        ScopedRedrawLock redrawLock(hSci);
        self->m_flowTabs.ensureStops(arrived);
    }
    self->syncFlowTabsState();

    if (currBufId == self->m_csvBuffer) {
        g_prevBufId = currBufId; // remember for next natural switch
        return;
    }

    // The CSV view stays with its document: the one left keeps it, the one arrived at shows its own
    self->parkCsvView();
    self->resumeCsvView(currBufId);

    self->showStatusMessage(L"", MessageStatus::Info);

    self->m_selectionScope.clear();

    // This buffer is now the "previous" for the *next* user switch
    g_prevBufId = currBufId;
}

// Bind to one view explicitly. pointerToScintilla() cannot do this:
// NPPM_GETCURRENTSCINTILLA returns the focused view, not the activated one.
void MultiReplace::bindToView(int view) {
    _hScintilla = (view == MAIN_VIEW)
        ? nppData._scintillaMainHandle
        : nppData._scintillaSecondHandle;
    s_hScintilla = _hScintilla;
    pSciMsg = reinterpret_cast<SciFnDirect>(
        ::SendMessage(_hScintilla, SCI_GETDIRECTFUNCTION, 0, 0));
    pSciWndData = static_cast<sptr_t>(
        ::SendMessage(_hScintilla, SCI_GETDIRECTPOINTER, 0, 0));
}

// The editor view Notepad++ works in, nullptr if it cannot tell
HWND MultiReplace::currentEditorView() {
    int which = -1;
    ::SendMessage(nppData._nppHandle, NPPM_GETCURRENTSCINTILLA, 0, reinterpret_cast<LPARAM>(&which));
    if (which == -1) return nullptr;
    return (which == 0) ? nppData._scintillaMainHandle : nppData._scintillaSecondHandle;
}

void MultiReplace::pointerToScintilla() {

    if (HWND hView = currentEditorView()) {
        instance->_hScintilla = hView;
        s_hScintilla = hView;
    }

    if (instance->_hScintilla) { // just to supress Warning
        instance->pSciMsg = (SciFnDirect)::SendMessage(instance->_hScintilla, SCI_GETDIRECTFUNCTION, 0, 0);
        instance->pSciWndData = (sptr_t)::SendMessage(instance->_hScintilla, SCI_GETDIRECTPOINTER, 0, 0);
    }
}

void MultiReplace::onSelectionChanged()
{
    static bool wasTextSelected = false;

    HWND hDlg = getDialogHandle();

    // -----------------------------------------------------------------------
    // 1) "Replace in Files" mode:
    //    - Selection-Radio is useless here -> always disable and switch
    // -----------------------------------------------------------------------
    if (instance && (instance->isReplaceInFiles || instance->isFindAllInFiles))
    {
        HWND hSel = ::GetDlgItem(hDlg, IDC_SELECTION_RADIO);
        ::EnableWindow(hSel, FALSE);

        if (::SendMessage(hSel, BM_GETCHECK, 0, 0) == BST_CHECKED)
        {
            ::CheckRadioButton(
                hDlg,
                IDC_ALL_TEXT_RADIO,
                IDC_COLUMN_MODE_RADIO,
                IDC_ALL_TEXT_RADIO
            );
        }
        return;
    }

    // -----------------------------------------------------------------------
    // 2) Normal modes: ensure Selection radio is enabled
    // -----------------------------------------------------------------------
    HWND hSel = ::GetDlgItem(hDlg, IDC_SELECTION_RADIO);
    if (!::IsWindowEnabled(hSel)) {
        ::EnableWindow(hSel, TRUE);
    }

    Sci_Position start = ::SendMessage(getScintillaHandle(), SCI_GETSELECTIONSTART, 0, 0);
    Sci_Position end = ::SendMessage(getScintillaHandle(), SCI_GETSELECTIONEND, 0, 0);
    bool isTextSelected = (start != end);

    // Inform other UI parts when selection is lost
    if (wasTextSelected && !isTextSelected)
    {
        if (instance)
            instance->setUIElementVisibility();
    }
    wasTextSelected = isTextSelected;
}

void MultiReplace::onTextChanged() {
    textModified = true;
    ++_textEdits;
}

// The text a document with a CSV view shows, as MultiReplace last saw it
void MultiReplace::onViewUpdated(HWND view) {
    MultiReplace* self = instance;
    if (!self || !isWindowOpen || DocCycleGuard::active() || view != self->_hScintilla) return;
    self->noteCsvText();
}

void MultiReplace::onCaretPositionChanged()
{
    if (!isCaretPositionEnabled) {
        return;
    }

    LRESULT startPosition = ::SendMessage(getScintillaHandle(), SCI_GETCURRENTPOS, 0, 0);
    if (instance != nullptr) {
        // isTransient: transient position update, keep position tracking on
        instance->showStatusMessage(LanguageManager::instance().get(L"status_actual_position", { instance->addLineAndColumnMessage(startPosition) }), MessageStatus::Success, false, true);
    }

}

// A theme change or the Style Configurator: the colors in the text follow the theme, the dots the line height
void MultiReplace::onWordStylesUpdated()
{
    if (!instance) return;
    instance->applyEditorColors();
    // Notepad++ renews its menu color samples right after this notice; the swatch reads them when it repaints
    instance->redrawTabColorSwatch();
}

void MultiReplace::onThemeChanged()
{
    if (instance) {
        instance->applyThemePalette();
        instance->applyEditorColors();
    }
}

// What MR draws into the views, fitted to the editor theme
void MultiReplace::applyEditorColors()
{
    refreshColumnStylesIfNeeded();
    updateTextMarkerStyles();
    applyScopeFrameStyle();
    applyReplaceMarksStyle();
    applyReplaceMarksStroke();
}

void MultiReplace::signalShutdown() {
    // Called on NPPN_SHUTDOWN: capture whether the panel was open so the
    // next session can auto-reopen it (guarded by ReopenOnStartup). Panel
    // open: WM_DESTROY + saveSettings() persist the cache. Panel closed:
    // save explicitly - and forceReload the INI first, because the cache
    // is a startup snapshot and would clobber direct INI edits the user
    // made during this session; the reload pulls those in before
    // PanelWasVisible is updated and saved.
    const bool panelVisible = instance && IsWindowVisible(instance->_hSelf);

    if (panelVisible) {
        CFG.writeBool(kGeneralIniSection, kGeneralIniKeyPanelWasVisible, true);
    }
    else {
        const auto settingsPath = generateConfigFilePaths();
        CFG.forceReload(settingsPath);
        // forceReload pulls the on-disk INI back into the cache, which
        // also revives dead legacy entries. Once the workspace is on the
        // V6 layout (snapshots dir exists, migration long done) those are
        // pure leftovers - drop them so the panel-closed save stays clean.
        if (instance && snapshotsDirExists())
            instance->dropLegacyConfigEntries();
        CFG.writeBool(kGeneralIniSection, kGeneralIniKeyPanelWasVisible, false);
        CFG.save(settingsPath);
    }

    if (instance) {
        instance->_isShuttingDown = true;
        instance->_isCancelRequested = true; // Also trigger the cancel flag
    }
}

bool MultiReplace::shouldReopenPanelOnStartup() {
    // Called from beNotified on NPPN_READY. Auto-reopen only when
    // both flags are set: the user opted in, and the panel was open
    // at the last shutdown.
    if (!CFG.readBool(kGeneralIniSection, kGeneralIniKeyReopenOnStartup, false))
        return false;
    return CFG.readBool(kGeneralIniSection, kGeneralIniKeyPanelWasVisible, false);
}

bool MultiReplace::isReopenOnStartupEnabled() {
    // Menu-checkmark query. Works before and after the panel exists.
    return CFG.readBool(kGeneralIniSection, kGeneralIniKeyReopenOnStartup, false);
}

void MultiReplace::toggleReopenOnStartup() {
    // Menu handler. Toggles the preference and persists the cache
    // immediately so the setting survives even when the user does
    // not open the panel afterwards (in which case WM_DESTROY would
    // not fire and saveSettings() would never run).
    const bool newValue = !isReopenOnStartupEnabled();
    CFG.writeBool(kGeneralIniSection, kGeneralIniKeyReopenOnStartup, newValue);

    const auto settingsPath = generateConfigFilePaths();
    CFG.save(settingsPath);
}

#pragma endregion

#pragma region Debug DPI Information

BOOL CALLBACK MonitorEnumProc(HMONITOR hMonitor, HDC hdcMonitor, LPRECT lprcMonitor, LPARAM dwData) {
    (void)hdcMonitor;  // Mark hdcMonitor as unused
    (void)lprcMonitor; // Mark lprcMonitor as unused

    MonitorEnumData* pData = reinterpret_cast<MonitorEnumData*>(dwData);

    MONITORINFOEX monitorInfoEx;
    monitorInfoEx.cbSize = sizeof(MONITORINFOEX);
    GetMonitorInfo(hMonitor, &monitorInfoEx);

    int screenWidth = monitorInfoEx.rcMonitor.right - monitorInfoEx.rcMonitor.left;
    int screenHeight = monitorInfoEx.rcMonitor.bottom - monitorInfoEx.rcMonitor.top;
    BOOL isPrimary = (monitorInfoEx.dwFlags & MONITORINFOF_PRIMARY) != 0;

    // Add monitor info to the buffer
    pData->monitorInfo += L"Monitor " + std::to_wstring(pData->monitorCount + 1) + L": "
        + (isPrimary ? L"Primary, " : L"Secondary, ")
        + std::to_wstring(screenWidth) + L"x" + std::to_wstring(screenHeight) + L"\n";

    // Increment the monitor counter
    pData->monitorCount++;

    // Check if this is the primary monitor
    if (isPrimary) {
        pData->primaryMonitorIndex = pData->monitorCount;
    }

    // Check if this is the current monitor where the window is
    if (MonitorFromWindow(GetForegroundWindow(), MONITOR_DEFAULTTONEAREST) == hMonitor) {
        pData->currentMonitor = pData->monitorCount;
    }

    return TRUE;  // Continue enumerating monitors
}

void MultiReplace::showDPIAndFontInfo()
{
    RECT sizeWindowRect;
    GetClientRect(_hSelf, &sizeWindowRect);  // Get window dimensions

    HDC hDC = GetDC(_hSelf);  // Get the device context (DC) for the current window
    if (hDC)
    {
        // Get current font of the window
        HFONT currentFont = reinterpret_cast<HFONT>(SendMessage(_hSelf, WM_GETFONT, 0, 0));
        SelectObject(hDC, currentFont);  // Select current font into the DC

        TEXTMETRIC tmCurrent;
        GetTextMetrics(hDC, &tmCurrent);  // Retrieve text metrics for current font

        SelectObject(hDC, font(FontRole::Standard));  // Select standard font into the DC
        TEXTMETRIC tmStandard;
        GetTextMetrics(hDC, &tmStandard);  // Retrieve text metrics for standard font

        SIZE size;
        GetTextExtentPoint32W(hDC, L"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz", 52, &size);
        int baseUnitX = (size.cx / 26 + 1) / 2;
        int baseUnitY = tmCurrent.tmHeight;
        int duWidth = MulDiv(sizeWindowRect.right, 4, baseUnitX);
        int duHeight = MulDiv(sizeWindowRect.bottom, 8, baseUnitY);

        // Get DPI values from the DPIManager
        int dpix = dpiMgr->getDPIX();
        int dpiy = dpiMgr->getDPIY();
        float customScaleFactor = dpiMgr->getCustomScaleFactor();
        int scaledDpiX = dpiMgr->scaleX(96);
        int scaledDpiY = dpiMgr->scaleY(96);

        wchar_t scaleBuffer[10];
        swprintf(scaleBuffer, 10, L"%.1f", customScaleFactor);

        MonitorEnumData monitorData = {};
        monitorData.monitorCount = 0;
        monitorData.currentMonitor = 0;
        monitorData.primaryMonitorIndex = 0;

        EnumDisplayMonitors(nullptr, nullptr, MonitorEnumProc, reinterpret_cast<LPARAM>(&monitorData));

        std::wstring message =
            L"On Monitor " + std::to_wstring(monitorData.currentMonitor) + L"\n"

            + monitorData.monitorInfo + L"\n"

            L"Window Size DUs: " + std::to_wstring(duWidth) + L"x" + std::to_wstring(duHeight) + L"\n"
            L"Scaled DPI: " + std::to_wstring(dpix) + L"x" + std::to_wstring(dpiy) + L" * " + scaleBuffer + L" = "
            + std::to_wstring(scaledDpiX) + L"x" + std::to_wstring(scaledDpiY) + L"\n\n"

            L"Windows Font: Height=" + std::to_wstring(tmCurrent.tmHeight) + L", Ascent=" + std::to_wstring(tmCurrent.tmAscent) +
            L", Descent=" + std::to_wstring(tmCurrent.tmDescent) + L", Weight=" + std::to_wstring(tmCurrent.tmWeight) + L"\n"
            L"Plugin Font: Height=" + std::to_wstring(tmStandard.tmHeight) + L", Ascent=" + std::to_wstring(tmStandard.tmAscent) +
            L", Descent=" + std::to_wstring(tmStandard.tmDescent) + L", Weight=" + std::to_wstring(tmStandard.tmWeight);

        MessageBox(_hSelf, message.c_str(), L"Window, Monitor, DPI, and Font Info", MB_ICONINFORMATION | MB_OK);

        ReleaseDC(_hSelf, hDC);
    }
    else
    {
        MessageBox(_hSelf, L"Failed to retrieve device context (HDC).", L"Error", MB_OK);
    }
}

#pragma endregion