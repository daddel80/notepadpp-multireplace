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

#include "MultiReplaceConfigDialog.h"
#include "PluginDefinition.h"
#include "Notepad_plus_msgs.h"
#include "StaticDialog/resource.h"
#include "LanguageManager.h"
#include "MultiReplacePanel.h"
#include <uxtheme.h>
#include <cstddef>
#include <algorithm>
#include <cmath>
#include <commctrl.h>

namespace {
    static const wchar_t* DEFAULT_REPORT_TEMPLATE = L"%FIND%\\t%REPLACE%\\t%FCOUNT%\\t%RCOUNT%\\t%COMMENT%\\t%MODIFIED%";
}

extern NppData g_nppData;

static LanguageManager& LM = LanguageManager::instance();

static int clampInt(int v, int lo, int hi) { return (v < lo) ? lo : (v > hi ? hi : v); }

// Language key of the text a (?) marker shows, nullptr for other controls
static const wchar_t* helpTextKey(int markerID) {
    switch (markerID) {
    case IDC_CFG_ALL_FROM_CURSOR_HELP: return L"tooltip_all_from_cursor_help";
    case IDC_CFG_REPORT_TEMPLATE_HELP: return L"tooltip_report_template_help";
    default: return nullptr;
    }
}

// ============================================================================
// DATA BINDINGS
// ============================================================================

void MultiReplaceConfigDialog::registerBindingsOnce()
{
    if (_bindingsRegistered) return;
    _bindingsRegistered = true;
    _bindings.clear();

    // List View
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_EDITFIELD_SIZE_COMBO, ControlType::IntEdit, ValueType::Int, offsetof(MultiReplace::Settings, editFieldSize), 2, 20 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_DOUBLECLICK_EDITS, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, doubleClickEditsEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_HOVER_TEXT_ENABLED, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, isHoverTextEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_KEEP_LIST_VISIBLE, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, keepListVisible), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_NEW_ENTRIES_AT_TOP, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, newEntriesAtTop), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_SCROLL_TO_NEW_ENTRIES, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, scrollToNewEntries), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_HIGHLIGHT_MATCH, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, highlightMatchEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_GROUPRESULTS_ENABLED, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, groupResultsEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hListViewLayoutPanel, IDC_CFG_RESULT_DOCK_ENTRY_COLORS, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, resultDockPerEntryColorsEnabled), 0, 0 });

    // CSV
    _bindings.push_back(Binding{ &_hCSVFlowTabsPanel, IDC_CFG_HEADERLINES_EDIT, ControlType::IntEdit, ValueType::Int, offsetof(MultiReplace::Settings, csvHeaderLinesCount), 0, 999 });
    _bindings.push_back(Binding{ &_hCSVFlowTabsPanel, IDC_CFG_FLOWTABS_NUMERIC_ALIGN, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, flowTabsNumericAlignEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hCSVFlowTabsPanel, IDC_CFG_FLOWTABS_INTRO_DONTSHOW, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, flowTabsIntroDontShowEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hCSVFlowTabsPanel, IDC_CFG_DUPLICATE_BOOKMARKS, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, duplicateBookmarksEnabled), 0, 0 });

    // Appearance
    _bindings.push_back(Binding{ &_hAppearancePanel, IDC_CFG_TOOLTIPS_ENABLED, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, tooltipsEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hAppearancePanel, IDC_CFG_USE_LIST_COLORS_MARKING, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, useListColorsForMarking), 0, 0 });

    // Search
    _bindings.push_back(Binding{ &_hSearchReplacePanel, IDC_CFG_STAY_AFTER_REPLACE, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, stayAfterReplaceEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hSearchReplacePanel, IDC_CFG_ALL_FROM_CURSOR, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, allFromCursorEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hSearchReplacePanel, IDC_CFG_MUTE_SOUNDS, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, muteSounds), 0, 0 });
    _bindings.push_back(Binding{ &_hSearchReplacePanel, IDC_CFG_PICKUP_SELECTION, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, pickupSelection), 0, 0 });
    _bindings.push_back(Binding{ &_hSearchReplacePanel, IDC_CFG_AUTO_ESCAPE_FIND, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, autoEscapeForFindInput), 0, 0 });

    // File Search
    _bindings.push_back(Binding{ &_hFileSearchPanel, IDC_CFG_LIMIT_FILESIZE, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, limitFileSizeEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hFileSearchPanel, IDC_CFG_MAX_FILESIZE_EDIT, ControlType::IntEdit, ValueType::Int, offsetof(MultiReplace::Settings, maxFileSizeMB), 1, 10000 });
    _bindings.push_back(Binding{ &_hFileSearchPanel, IDC_CFG_SKIP_BINARY, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, skipBinaryFilesEnabled), 0, 0 });
    _bindings.push_back(Binding{ &_hFileSearchPanel, IDC_CFG_SEARCH_OPEN_DOCS, ControlType::Checkbox, ValueType::Bool, offsetof(MultiReplace::Settings, searchOpenDocsEnabled), 0, 0 });
}

void MultiReplaceConfigDialog::applyBindingsToUIGeneric(void* settingsPtr)
{
    unsigned char* base = reinterpret_cast<unsigned char*>(settingsPtr);
    for (const auto& b : _bindings) {
        if (!b.panelHandlePtr) continue;
        HWND panel = *b.panelHandlePtr;
        if (!panel) continue;
        if (b.value == ValueType::Bool) {
            bool v = *reinterpret_cast<bool*>(base + b.offset);
            ::CheckDlgButton(panel, b.controlID, v ? BST_CHECKED : BST_UNCHECKED);
        }
        else {
            int v = *reinterpret_cast<int*>(base + b.offset);
            v = clampInt(v, b.minVal, b.maxVal);
            ::SetDlgItemInt(panel, b.controlID, (UINT)v, FALSE);
        }
    }
}

void MultiReplaceConfigDialog::readBindingsFromUIGeneric(void* settingsPtr)
{
    unsigned char* base = reinterpret_cast<unsigned char*>(settingsPtr);
    for (const auto& b : _bindings) {
        if (!b.panelHandlePtr) continue;
        HWND panel = *b.panelHandlePtr;
        if (!panel) continue;

        // Find the control - use FindWindowEx for WC_STATIC panels
        HWND hCtrl = nullptr;
        HWND hChild = ::GetWindow(panel, GW_CHILD);
        while (hChild) {
            if (::GetDlgCtrlID(hChild) == b.controlID) {
                hCtrl = hChild;
                break;
            }
            hChild = ::GetWindow(hChild, GW_HWNDNEXT);
        }
        if (!hCtrl) continue;

        if (b.value == ValueType::Bool) {
            bool v = (::SendMessage(hCtrl, BM_GETCHECK, 0, 0) == BST_CHECKED);
            *reinterpret_cast<bool*>(base + b.offset) = v;
        }
        else {
            wchar_t buf[32] = {};
            ::GetWindowText(hCtrl, buf, 32);
            int vi = _wtoi(buf);
            vi = clampInt(vi, b.minVal, b.maxVal);
            *reinterpret_cast<int*>(base + b.offset) = vi;
        }
    }
}

// ============================================================================
// LIFECYCLE
// ============================================================================

MultiReplaceConfigDialog::~MultiReplaceConfigDialog()
{
    delete _dpiMgr;
    _dpiMgr = nullptr;
    if (_hCategoryFont) { ::DeleteObject(_hCategoryFont); _hCategoryFont = nullptr; }
    if (_hHelpTip) {
        DestroyWindow(_hHelpTip);
        _hHelpTip = nullptr;
    }
}

void MultiReplaceConfigDialog::init(HINSTANCE hInst, HWND hParent)
{
    StaticDialog::init(hInst, hParent);
}

void MultiReplaceConfigDialog::refreshUILanguage()
{
    // Only update if dialog exists
    if (!_hSelf || !IsWindow(_hSelf))
        return;

    // Update main dialog buttons
    if (_hCloseButton) {
        SetWindowTextW(_hCloseButton, LM.getLPCW(L"config_btn_close"));
    }
    if (_hResetButton) {
        SetWindowTextW(_hResetButton, LM.getLPCW(L"config_btn_reset"));
    }

    // Update category list
    if (_hCategoryList) {
        int currentSel = static_cast<int>(SendMessage(_hCategoryList, LB_GETCURSEL, 0, 0));
        SendMessage(_hCategoryList, LB_RESETCONTENT, 0, 0);
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_search_replace")));
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_file_search")));
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_list_view")));
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_csv")));
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_report")));
        SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_appearance")));
        if (currentSel >= 0) {
            SendMessage(_hCategoryList, LB_SETCURSEL, currentSel, 0);
        }
    }

    // ============================================================
    // Config Dialog: Control Text Mappings
    // Only the texts change, the geometry stays as created in create*PanelControls()
    // ============================================================
    static const struct {
        int controlID;
        const wchar_t* langKey;
    } kConfigMappings[] = {
        // Search & Replace Panel
        { IDC_CFG_GRP_SEARCH_BEHAVIOUR,    L"config_grp_search_behaviour" },
        { IDC_CFG_STAY_AFTER_REPLACE,      L"config_chk_stay_after_replace" },
        { IDC_CFG_ALL_FROM_CURSOR,         L"config_chk_all_from_cursor" },
        { IDC_CFG_MUTE_SOUNDS,             L"config_chk_mute_sounds" },
        { IDC_CFG_SHOW_FORMULA_ERRORS,     L"config_chk_show_formula_errors" },

        // Find Input from Selection group
        { IDC_CFG_GRP_FIND_INPUT,          L"config_grp_find_input" },
        { IDC_CFG_PICKUP_SELECTION,        L"config_chk_pickup_selection" },
        { IDC_CFG_AUTO_ESCAPE_FIND,        L"config_chk_auto_escape_find" },

        // File Search Panel
        { IDC_CFG_GRP_FILE_SEARCH,         L"config_grp_file_handling" },
        { IDC_CFG_LIMIT_FILESIZE,          L"config_chk_limit_filesize" },
        { IDC_CFG_SKIP_BINARY,             L"config_chk_skip_binary" },
        { IDC_CFG_SEARCH_OPEN_DOCS,        L"config_chk_search_open_docs" },

        // List View Panel - List Behavior
        { IDC_CFG_GRP_LIST_BEHAVIOR,       L"config_grp_list_behavior" },
        { IDC_CFG_DOUBLECLICK_EDITS,       L"config_chk_doubleclick" },
        { IDC_CFG_HOVER_TEXT_ENABLED,      L"config_chk_hover_text" },
        { IDC_CFG_HIGHLIGHT_MATCH,         L"config_chk_highlight_match" },
        { IDC_CFG_KEEP_LIST_VISIBLE,       L"config_chk_keep_list_visible" },
        { IDC_CFG_NEW_ENTRIES_AT_TOP,      L"config_chk_new_entries_at_top" },
        { IDC_CFG_SCROLL_TO_NEW_ENTRIES,   L"config_chk_scroll_new_entries" },
        { IDC_CFG_EDITFIELD_LABEL,         L"config_lbl_edit_height" },

        // List View Panel - Result Dock
        { IDC_CFG_GRP_RESULT_DOCK,         L"config_grp_result_dock" },
        { IDC_CFG_GROUPRESULTS_ENABLED,    L"config_chk_group_results" },
        { IDC_CFG_RESULT_DOCK_ENTRY_COLORS, L"config_chk_result_dock_entry_colors" },

        // CSV Panel
        { IDC_CFG_GRP_CSV_SETTINGS,        L"config_grp_csv_settings" },
        { IDC_CFG_FLOWTABS_NUMERIC_ALIGN,  L"config_chk_numeric_align" },
        { IDC_CFG_FLOWTABS_INTRO_DONTSHOW, L"config_chk_flowtabs_intro_dontshow" },
        { IDC_CFG_DUPLICATE_BOOKMARKS,     L"config_chk_duplicate_bookmarks" },
        { IDC_CFG_CSV_SORT_LABEL,          L"config_lbl_csv_sort" },

        // Report Panel
        { IDC_CFG_GRP_REPORT,              L"config_grp_report" },
        { IDC_CFG_REPORT_TEMPLATE_LABEL,   L"config_lbl_report_template" },
        { IDC_CFG_REPORT_HEADER_CHECK,     L"config_chk_report_header" },

        // Appearance Panel - Interface
        { IDC_CFG_GRP_INTERFACE,           L"config_grp_interface" },
        { IDC_CFG_FOREGROUND_LABEL,        L"config_lbl_foreground" },
        { IDC_CFG_BACKGROUND_LABEL,        L"config_lbl_background" },
        { IDC_CFG_SCALE_LABEL,             L"config_lbl_scale_factor" },
        { IDC_CFG_TOOLTIPS_ENABLED,        L"config_chk_enable_tooltips" },

        // Appearance Panel - Editor Marking
        { IDC_CFG_GRP_EDITOR_MARKING,      L"config_grp_editor_marking" },
        { IDC_CFG_USE_LIST_COLORS_MARKING, L"config_chk_use_list_colors_marking" },
    };

    // Update all panel controls
    HWND panels[] = { _hSearchReplacePanel, _hFileSearchPanel, _hListViewLayoutPanel, _hCSVFlowTabsPanel, _hAppearancePanel, _hReportPanel };

    for (const auto& mapping : kConfigMappings) {
        for (HWND panel : panels) {
            if (!panel) continue;
            HWND hCtrl = GetDlgItem(panel, mapping.controlID);
            if (hCtrl) {
                SetWindowTextW(hCtrl, LM.getLPCW(mapping.langKey));
                break;
            }
        }
    }

    // A (?) follows the new text; its balloon takes the new language when it next shows
    placeHelpMarkers();

    // Force complete repaint with background erase
    RedrawWindow(_hSelf, nullptr, nullptr,
        RDW_ERASE | RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
}

intptr_t CALLBACK MultiReplaceConfigDialog::run_dlgProc(UINT message, WPARAM wParam, LPARAM lParam)
{
    UNREFERENCED_PARAMETER(lParam);

    switch (message)
    {
    case WM_INITDIALOG:
    {
        _dpiMgr = new DPIManager(_hSelf);
        _userScaleFactor = 1.0;

        // Load custom scale
        {
            const auto iniPath = MultiReplace::configFilePath();
            ConfigManager::instance().load(iniPath);
            std::wstring sScale = ConfigManager::instance().readString(L"Window", L"ScaleFactor", L"1.0");
            try { _userScaleFactor = std::stod(sScale); }
            catch (...) { _userScaleFactor = 1.0; }
            if (_userScaleFactor < 0.5) _userScaleFactor = 0.5;
            if (_userScaleFactor > 2.0) _userScaleFactor = 2.0;
        }

        _dpiMgr->setCustomScaleFactor((float)_userScaleFactor);

        // Calculate dimensions based on scale
        const SIZE windowSize = scaledWindowSize();
        const int finalW = windowSize.cx;
        const int finalH = windowSize.cy;

        RECT rcParent;
        if (GetWindowRect(::GetParent(_hSelf), &rcParent)) {
            int x = rcParent.left + (rcParent.right - rcParent.left - finalW) / 2;
            int y = rcParent.top + (rcParent.bottom - rcParent.top - finalH) / 2;
            SetWindowPos(_hSelf, nullptr, x, y, finalW, finalH, SWP_NOZORDER | SWP_NOACTIVATE);
        }
        else {
            SetWindowPos(_hSelf, nullptr, 0, 0, finalW, finalH, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
        }

        createFonts();  // Create fonts FIRST so we can calculate control heights
        calculateControlHeights();  // Calculate heights based on font metrics

        createUI();
        initUI();
        loadSettingsToConfigUI();

        applyFonts();
        resizeUI();

        // Initial Dark Mode application
        WPARAM mode = static_cast<WPARAM>(NppDarkMode::dmfInit);
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSelf));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSearchReplacePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hFileSearchPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hListViewLayoutPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hAppearancePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCSVFlowTabsPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hReportPanel));

        return TRUE;
    }

    case WM_CTLCOLOREDIT:
    {
        HDC hdc = reinterpret_cast<HDC>(wParam);
        bool isDark = NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle);
        static HBRUSH hEditBrushDark = nullptr;
        static HBRUSH hEditBrushLight = nullptr;

        if (isDark) {
            ::SetTextColor(hdc, RGB(220, 220, 220));
            ::SetBkMode(hdc, OPAQUE);
            if (!hEditBrushDark) hEditBrushDark = ::CreateSolidBrush(RGB(45, 45, 48));
            ::SetBkColor(hdc, RGB(45, 45, 48));
            return reinterpret_cast<INT_PTR>(hEditBrushDark);
        }
        else {
            ::SetTextColor(hdc, RGB(0, 0, 0));
            ::SetBkMode(hdc, OPAQUE);
            if (!hEditBrushLight) hEditBrushLight = ::CreateSolidBrush(::GetSysColor(COLOR_WINDOW));
            ::SetBkColor(hdc, ::GetSysColor(COLOR_WINDOW));
            return reinterpret_cast<INT_PTR>(hEditBrushLight);
        }
    }

    case WM_DRAWITEM:
    {
        DRAWITEMSTRUCT* pdis = reinterpret_cast<DRAWITEMSTRUCT*>(lParam);
        if (helpTextKey(static_cast<int>(pdis->CtlID))) {
            wchar_t buffer[16];
            GetWindowTextW(pdis->hwndItem, buffer, 16);

            // Colored like Notepad++'s (?) markers, as on the panel
            SetTextColor(pdis->hDC, NppStyleKit::ThemeUtils::linkTextColor(g_nppData._nppHandle));
            SetBkMode(pdis->hDC, TRANSPARENT);

            DrawTextW(pdis->hDC, buffer, -1, &pdis->rcItem, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
            return TRUE;
        }
        return FALSE;
    }

    case WM_SIZE:
        resizeUI();
        return TRUE;

    case WM_SHOWWINDOW:
        // With lParam set the dialog just follows Notepad++, and Windows sends this once more without lParam
        // while it hides or shows the dialog. Only a real opening reads the settings anew
        if (lParam != 0) {
            _followsOwner = true;
            ::DefWindowProc(_hSelf, WM_SHOWWINDOW, wParam, lParam);
            _followsOwner = false;
            return TRUE;
        }
        if (wParam == TRUE && !_followsOwner) {
            loadSettingsToConfigUI(false);
        }
        return FALSE;

    case WM_NOTIFY:
    {
        NMHDR* nmhdr = reinterpret_cast<NMHDR*>(lParam);
        if (nmhdr->code == TTN_GETDISPINFO) {
            // A (?) marker's text, asked for when its balloon shows, so it is in the current language
            NMTTDISPINFO* pdi = reinterpret_cast<NMTTDISPINFO*>(lParam);
            if (const wchar_t* key = helpTextKey(GetDlgCtrlID(reinterpret_cast<HWND>(pdi->hdr.idFrom)))) {
                pdi->lpszText = const_cast<LPWSTR>(LM.getLPCW(key));
                pdi->hinst = nullptr;
            }
            return TRUE;
        }
        break;
    }

    case WM_COMMAND:
        switch (LOWORD(wParam))
        {
        case IDC_CONFIG_CATEGORY_LIST:
            if (HIWORD(wParam) == LBN_SELCHANGE) {
                int sel = (int)::SendMessage(_hCategoryList, LB_GETCURSEL, 0, 0);
                showCategory(sel);
            }
            return TRUE;

        case IDC_BTN_RESET:
            resetToDefaults();
            return TRUE;

        case IDCANCEL:
            applyConfigToSettings();
            display(false);
            return TRUE;
        }
        break;

    case WM_DPICHANGED:
    {
        if (_dpiMgr) {
            _dpiMgr->updateDPI(_hSelf);
            _dpiMgr->setCustomScaleFactor((float)_userScaleFactor);
        }
        createFonts();
        calculateControlHeights();
        applyFonts();
        resizeUI();
        return TRUE;
    }

    case WM_CLOSE:
        applyConfigToSettings();
        display(false);
        return TRUE;
    }
    return FALSE;
}

// ============================================================================
// GRAPHICS & HELPERS
// ============================================================================

int MultiReplaceConfigDialog::scaleX(int value) const {
    int sysScaled = _dpiMgr ? _dpiMgr->scaleX(value) : value;
    return sysScaled;
}

int MultiReplaceConfigDialog::scaleY(int value) const {
    int sysScaled = _dpiMgr ? _dpiMgr->scaleY(value) : value;
    return sysScaled;
}

// Outer window size for the base client size at the current scale
SIZE MultiReplaceConfigDialog::scaledWindowSize() const {
    RECT rc = { 0, 0, scaleX(BASE_WIDTH), scaleY(BASE_HEIGHT) };
    const DWORD style = static_cast<DWORD>(GetWindowLong(_hSelf, GWL_STYLE));
    const DWORD exStyle = static_cast<DWORD>(GetWindowLong(_hSelf, GWL_EXSTYLE));
    AdjustWindowRectEx(&rc, style, FALSE, exStyle);
    return { rc.right - rc.left, rc.bottom - rc.top };
}

INT_PTR MultiReplaceConfigDialog::handleCtlColorStatic(WPARAM wParam, LPARAM lParam) {
    (void)lParam;
    HDC hdc = reinterpret_cast<HDC>(wParam);
    if (NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle)) {
        ::SetTextColor(hdc, RGB(220, 220, 220));
        ::SetBkMode(hdc, TRANSPARENT);
        return reinterpret_cast<INT_PTR>(::GetStockObject(NULL_BRUSH));
    }
    return 0;
}

void MultiReplaceConfigDialog::showCategory(int index) {
    // Keep in sync with the entries added to _hCategoryList in initUI().
    constexpr int CATEGORY_COUNT = 6;
    if (index == _currentCategory) return;
    if (index < 0 || index >= CATEGORY_COUNT) return;
    _currentCategory = index;
    ShowWindow(_hSearchReplacePanel, index == 0 ? SW_SHOW : SW_HIDE);
    ShowWindow(_hFileSearchPanel, index == 1 ? SW_SHOW : SW_HIDE);
    ShowWindow(_hListViewLayoutPanel, index == 2 ? SW_SHOW : SW_HIDE);
    ShowWindow(_hCSVFlowTabsPanel, index == 3 ? SW_SHOW : SW_HIDE);
    ShowWindow(_hReportPanel, index == 4 ? SW_SHOW : SW_HIDE);
    ShowWindow(_hAppearancePanel, index == 5 ? SW_SHOW : SW_HIDE);
}

void MultiReplaceConfigDialog::createUI() {
    // One balloon for all (?) markers, made anew with the controls so it takes the current theme
    if (_hHelpTip) ::DestroyWindow(_hHelpTip);
    _hHelpTip = ::CreateWindowEx(0, TOOLTIPS_CLASS, nullptr, WS_POPUP | TTS_ALWAYSTIP | TTS_BALLOON | TTS_NOPREFIX,
        CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, _hSelf, nullptr, _hInst, nullptr);
    if (_hHelpTip) {
        if (NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle))
            ::SetWindowTheme(_hHelpTip, L"DarkMode_Explorer", nullptr);
        ::SendMessage(_hHelpTip, TTM_SETMAXTIPWIDTH, 0, 350);
    }

    _hCategoryList = ::CreateWindowEx(0, WC_LISTBOX, TEXT(""), WS_CHILD | WS_VISIBLE | WS_BORDER | LBS_NOTIFY | LBS_NOINTEGRALHEIGHT, 0, 0, 0, 0, _hSelf, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_CONFIG_CATEGORY_LIST)), _hInst, nullptr);
    _hCloseButton = ::CreateWindowEx(0, WC_BUTTON, LM.getLPCW(L"config_btn_close"), WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON, 0, 0, 0, 0, _hSelf, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDCANCEL)), _hInst, nullptr);
    _hResetButton = ::CreateWindowEx(0, WC_BUTTON, LM.getLPCW(L"config_btn_reset"), WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON, 0, 0, 0, 0, _hSelf, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDC_BTN_RESET)), _hInst, nullptr);
    _hSearchReplacePanel = createPanel();
    _hFileSearchPanel = createPanel();
    _hListViewLayoutPanel = createPanel();
    _hCSVFlowTabsPanel = createPanel();
    _hAppearancePanel = createPanel();
    _hReportPanel = createPanel();

    createSearchReplacePanelControls();
    createFileSearchPanelControls();
    createListViewLayoutPanelControls();
    createCSVOptionsPanelControls();
    createAppearancePanelControls();
    createExportPanelControls();
}

void MultiReplaceConfigDialog::initUI() {
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_search_replace")));
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_file_search")));
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_list_view")));
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_csv")));
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_report")));
    SendMessage(_hCategoryList, LB_ADDSTRING, 0, reinterpret_cast<LPARAM>(LM.getLPCW(L"config_cat_appearance")));

    int catToSelect = (_currentCategory >= 0) ? _currentCategory : 0;
    ::SendMessage(_hCategoryList, LB_SETCURSEL, catToSelect, 0);
    _currentCategory = -1;
    showCategory(catToSelect);
}

void MultiReplaceConfigDialog::createFonts() {
    if (!_dpiMgr) return;
    cleanupFonts();

    auto create = [&](int height, int weight, const wchar_t* fontName) -> HFONT {
        HFONT hf = ::CreateFont(
            _dpiMgr->scaleY(height), 0, 0, 0, weight, FALSE, FALSE, FALSE,
            DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
            DEFAULT_QUALITY, DEFAULT_PITCH | FF_DONTCARE, fontName
        );
        return hf ? hf : reinterpret_cast<HFONT>(::GetStockObject(DEFAULT_GUI_FONT));
        };

    _hCategoryFont = create(13, FW_NORMAL, L"MS Shell Dlg 2");
}

int MultiReplaceConfigDialog::getFontHeight(HWND hwnd, HFONT hFont) {
    if (!hFont) return scaleY(13);  // Fallback

    HDC hdc = ::GetDC(hwnd);
    if (!hdc) return scaleY(13);

    HGDIOBJ oldFont = ::SelectObject(hdc, hFont);
    TEXTMETRIC tm;
    ::GetTextMetrics(hdc, &tm);
    ::SelectObject(hdc, oldFont);
    ::ReleaseDC(hwnd, hdc);

    return tm.tmHeight;
}

void MultiReplaceConfigDialog::calculateControlHeights() {
    if (!_hCategoryFont) {
        _editHeight = scaleY(22);
        _checkboxHeight = scaleY(18);
        return;
    }

    int fontHeight = getFontHeight(_hSelf, _hCategoryFont);

    // Edit controls: font height + proportional padding (about 50% of font height)
    _editHeight = fontHeight + (fontHeight / 2);

    // Checkboxes: font height + proportional padding
    _checkboxHeight = fontHeight + (fontHeight / 4);
}

void MultiReplaceConfigDialog::cleanupFonts() {
    if (_hCategoryFont) {
        ::DeleteObject(_hCategoryFont);
        _hCategoryFont = nullptr;
    }
}

void MultiReplaceConfigDialog::applyFonts() {
    auto applyToHierarchy = [this](HWND parent) {
        if (!parent) return;
        ::SendMessage(parent, WM_SETFONT, reinterpret_cast<WPARAM>(_hCategoryFont), TRUE);
        for (HWND child = ::GetWindow(parent, GW_CHILD); child != nullptr; child = ::GetWindow(child, GW_HWNDNEXT)) {
            ::SendMessage(child, WM_SETFONT, reinterpret_cast<WPARAM>(_hCategoryFont), TRUE);
        }
        };

    applyToHierarchy(_hSearchReplacePanel);
    applyToHierarchy(_hFileSearchPanel);
    applyToHierarchy(_hListViewLayoutPanel);
    applyToHierarchy(_hAppearancePanel);
    applyToHierarchy(_hCSVFlowTabsPanel);
    applyToHierarchy(_hReportPanel);

    if (_hCategoryList) ::SendMessage(_hCategoryList, WM_SETFONT, reinterpret_cast<WPARAM>(_hCategoryFont), TRUE);
    if (_hCloseButton)  ::SendMessage(_hCloseButton, WM_SETFONT, reinterpret_cast<WPARAM>(_hCategoryFont), TRUE);
    if (_hResetButton)  ::SendMessage(_hResetButton, WM_SETFONT, reinterpret_cast<WPARAM>(_hCategoryFont), TRUE);

    // The text widths changed with the font
    placeHelpMarkers();
}

void MultiReplaceConfigDialog::resizeUI() {
    if (!_dpiMgr) return;
    RECT rc{};
    ::GetClientRect(_hSelf, &rc);
    const int clientW = rc.right - rc.left;
    const int clientH = rc.bottom - rc.top;

    const int margin = scaleX(10);
    const int catW = scaleX(140);
    const int buttonHeight = scaleY(24);
    const int bottomMargin = scaleY(10);
    const int closeButtonWidth = scaleX(80);
    const int resetButtonWidth = scaleX(100);
    const int buttonY = clientH - bottomMargin - buttonHeight;

    const int contentTop = margin;
    const int contentBottom = buttonY - margin;
    const int contentHeight = contentBottom - contentTop;
    MoveWindow(_hCategoryList, margin, contentTop, catW, contentHeight, TRUE);

    const int panelLeft = margin + catW + margin;
    const int panelWidth = clientW - panelLeft - margin;
    const int panelHeight = contentHeight;

    const int closeX = panelLeft + (panelWidth - closeButtonWidth) / 2;
    MoveWindow(_hCloseButton, closeX, buttonY, closeButtonWidth, buttonHeight, TRUE);

    const int resetX = margin + (catW - resetButtonWidth) / 2;
    MoveWindow(_hResetButton, resetX, buttonY, resetButtonWidth, buttonHeight, TRUE);

    MoveWindow(_hSearchReplacePanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
    MoveWindow(_hFileSearchPanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
    MoveWindow(_hListViewLayoutPanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
    MoveWindow(_hCSVFlowTabsPanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
    MoveWindow(_hAppearancePanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
    MoveWindow(_hReportPanel, panelLeft, contentTop, panelWidth, panelHeight, TRUE);
}

LRESULT CALLBACK MultiReplaceConfigDialog::checkboxSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData) {
    (void)uIDSubclass;
    (void)dwRefData;

    // Intercept left button up - this is when checkbox state changes
    if (uMsg == WM_LBUTTONUP) {
        // First let the checkbox handle the click (state changes)
        LRESULT result = ::DefSubclassProc(hWnd, uMsg, wParam, lParam);

        // Now get the new checkbox state and enable/disable the edit field
        HWND hPanel = ::GetParent(hWnd);
        if (hPanel) {
            BOOL checked = (::SendMessage(hWnd, BM_GETCHECK, 0, 0) == BST_CHECKED);
            HWND hEdit = ::GetDlgItem(hPanel, IDC_CFG_MAX_FILESIZE_EDIT);
            if (hEdit) {
                ::EnableWindow(hEdit, checked);
            }
        }
        return result;
    }

    return ::DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

LRESULT CALLBACK MultiReplaceConfigDialog::panelSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData) {
    (void)uIDSubclass;
    (void)dwRefData;

    // Forward WM_COMMAND to parent dialog so controls on panels can notify the dialog
    if (uMsg == WM_COMMAND) {
        HWND hParent = ::GetParent(hWnd);
        if (hParent) {
            return ::SendMessage(hParent, WM_COMMAND, wParam, lParam);
        }
    }

    // Forward WM_DRAWITEM to parent dialog for owner-drawn controls
    if (uMsg == WM_DRAWITEM) {
        HWND hParent = ::GetParent(hWnd);
        if (hParent) {
            return ::SendMessage(hParent, WM_DRAWITEM, wParam, lParam);
        }
    }

    // Forward WM_CTLCOLOREDIT to parent dialog for edit controls
    if (uMsg == WM_CTLCOLOREDIT) {
        HWND hParent = ::GetParent(hWnd);
        if (hParent) {
            return ::SendMessage(hParent, WM_CTLCOLOREDIT, wParam, lParam);
        }
    }

    if (uMsg == WM_CTLCOLORSTATIC) {
        HDC hdc = reinterpret_cast<HDC>(wParam);
        HWND hCtrl = reinterpret_cast<HWND>(lParam);

        // Check if the control is a Trackbar (Slider)
        TCHAR className[64];
        if (::GetClassName(hCtrl, className, 64)) {
            if (lstrcmpi(className, TRACKBAR_CLASS) == 0) {

                bool isDark = NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle);

                if (isDark) {
                    static HBRUSH hBrushDark = ::CreateSolidBrush(RGB(45, 45, 48));
                    ::SetTextColor(hdc, RGB(220, 220, 220));
                    ::SetBkColor(hdc, RGB(45, 45, 48));
                    return reinterpret_cast<LRESULT>(hBrushDark);
                }
                else {
                    // Query the actual panel background to match exactly
                    HDC hPanelDC = ::GetDC(hWnd);
                    COLORREF bgColor = ::GetPixel(hPanelDC, 2, 2);
                    ::ReleaseDC(hWnd, hPanelDC);
                    if (bgColor == CLR_INVALID) bgColor = ::GetSysColor(COLOR_BTNFACE);

                    static HBRUSH hBrushLight = nullptr;
                    static COLORREF lastColor = CLR_INVALID;
                    if (bgColor != lastColor) {
                        if (hBrushLight) ::DeleteObject(hBrushLight);
                        hBrushLight = ::CreateSolidBrush(bgColor);
                        lastColor = bgColor;
                    }
                    ::SetTextColor(hdc, RGB(0, 0, 0));
                    ::SetBkColor(hdc, bgColor);
                    return reinterpret_cast<LRESULT>(hBrushLight);
                }
            }
        }

        // Standard handling for Labels (Transparent)
        ::SetBkMode(hdc, TRANSPARENT);
        if (NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle)) {
            ::SetTextColor(hdc, RGB(220, 220, 220));
        }
        else {
            ::SetTextColor(hdc, RGB(0, 0, 0));
        }

        return reinterpret_cast<LRESULT>(::GetStockObject(NULL_BRUSH));
    }

    return ::DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

void MultiReplaceConfigDialog::createSearchReplacePanelControls() {
    if (!_hSearchReplacePanel) return;
    const int innerLeft = GROUP_LEFT + GROUP_PAD_X;
    const int innerWidth = GROUP_WIDTH - 2 * GROUP_PAD_X;

    const int behaviorY = PAGE_TOP;
    const int behaviorH = groupHeight(checkboxRowsHeight(4));
    createGroupBox(_hSearchReplacePanel, GROUP_LEFT, behaviorY, GROUP_WIDTH, behaviorH, IDC_CFG_GRP_SEARCH_BEHAVIOUR, LM.getLPCW(L"config_grp_search_behaviour"));

    LayoutBuilder lb(this, _hSearchReplacePanel, innerLeft, behaviorY + GROUP_PAD_TOP, innerWidth, ROW_STEP);
    lb.addCheckbox(IDC_CFG_STAY_AFTER_REPLACE, LM.getLPCW(L"config_chk_stay_after_replace"));
    const int fromCursorY = lb._y;
    lb.addCheckbox(IDC_CFG_ALL_FROM_CURSOR, LM.getLPCW(L"config_chk_all_from_cursor"));
    // Moves behind the option's text once the font is set (placeHelpMarkers)
    createHelpMarker(_hSearchReplacePanel, IDC_CFG_ALL_FROM_CURSOR_HELP,
        scaleX(innerLeft + innerWidth - 22), scaleY(fromCursorY), scaleX(22), _checkboxHeight);
    lb.addCheckbox(IDC_CFG_MUTE_SOUNDS, LM.getLPCW(L"config_chk_mute_sounds"));
    lb.addCheckbox(IDC_CFG_SHOW_FORMULA_ERRORS, LM.getLPCW(L"config_chk_show_formula_errors"));

    // Second group: Find input from selection
    const int findInputY = behaviorY + behaviorH + GROUP_GAP;
    const int findInputH = groupHeight(checkboxRowsHeight(2));
    createGroupBox(_hSearchReplacePanel, GROUP_LEFT, findInputY, GROUP_WIDTH, findInputH,
        IDC_CFG_GRP_FIND_INPUT, LM.getLPCW(L"config_grp_find_input"));
    {
        LayoutBuilder fi(this, _hSearchReplacePanel, innerLeft, findInputY + GROUP_PAD_TOP, innerWidth, ROW_STEP);
        fi.addCheckbox(IDC_CFG_PICKUP_SELECTION, LM.getLPCW(L"config_chk_pickup_selection"));
        fi.addCheckbox(IDC_CFG_AUTO_ESCAPE_FIND, LM.getLPCW(L"config_chk_auto_escape_find"));
    }
}

void MultiReplaceConfigDialog::createFileSearchPanelControls() {
    if (!_hFileSearchPanel) return;
    const int innerLeft = GROUP_LEFT + GROUP_PAD_X;
    const int innerWidth = GROUP_WIDTH - 2 * GROUP_PAD_X;

    createGroupBox(_hFileSearchPanel, GROUP_LEFT, PAGE_TOP, GROUP_WIDTH, groupHeight(checkboxRowsHeight(3)), IDC_CFG_GRP_FILE_SEARCH, LM.getLPCW(L"config_grp_file_handling"));

    LayoutBuilder lb(this, _hFileSearchPanel, innerLeft, PAGE_TOP + GROUP_PAD_TOP, innerWidth, ROW_STEP);

    // File size limit: Checkbox + Edit + "MB" label
    HWND hChkLimit = createCheckBox(_hFileSearchPanel, innerLeft, lb._y, 260, IDC_CFG_LIMIT_FILESIZE, LM.getLPCW(L"config_chk_limit_filesize"));
    lb._y += lb._stepY;

    // Subclass the checkbox to notify dialog on click
    if (hChkLimit) {
        ::SetWindowSubclass(hChkLimit, checkboxSubclassProc, 0, reinterpret_cast<DWORD_PTR>(_hSelf));
    }

    lb.addNumberEdit(IDC_CFG_MAX_FILESIZE_EDIT, 270, -24, 45, 20);
    createStaticText(_hFileSearchPanel, innerLeft + 325, lb._y - 22, 30, 18, IDC_CFG_FILESIZE_MB_LABEL, LM.getLPCW(L"config_lbl_max_filesize_mb"));
    lb.addCheckbox(IDC_CFG_SKIP_BINARY, LM.getLPCW(L"config_chk_skip_binary"));
    lb.addCheckbox(IDC_CFG_SEARCH_OPEN_DOCS, LM.getLPCW(L"config_chk_search_open_docs"));
}

HWND MultiReplaceConfigDialog::createPanel() {
    HWND hPanel = ::CreateWindowEx(0, WC_STATIC, TEXT(""), WS_CHILD, 0, 0, 0, 0, _hSelf, nullptr, _hInst, nullptr);

    if (hPanel) {
        ::SetWindowSubclass(hPanel, panelSubclassProc, 0, 0);
    }

    return hPanel;
}
HWND MultiReplaceConfigDialog::createGroupBox(HWND parent, int left, int top, int width, int height, int id, const TCHAR* text) {
    return ::CreateWindowEx(0, WC_BUTTON, text, WS_CHILD | WS_VISIBLE | BS_GROUPBOX, scaleX(left), scaleY(top), scaleX(width), scaleY(height), parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createCheckBox(HWND parent, int left, int top, int width, int id, const TCHAR* text) {
    return ::CreateWindowEx(0, WC_BUTTON, text, WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_AUTOCHECKBOX, scaleX(left), scaleY(top), scaleX(width), _checkboxHeight, parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createStaticText(HWND parent, int left, int top, int width, int height, int id, const TCHAR* text, DWORD extraStyle) {
    return ::CreateWindowEx(0, WC_STATIC, text, WS_CHILD | WS_VISIBLE | extraStyle, scaleX(left), scaleY(top), scaleX(width), scaleY(height), parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createNumberEdit(HWND parent, int left, int top, int width, int height, int id) {
    int h = (height > 0) ? scaleY(height) : _editHeight;
    return ::CreateWindowEx(WS_EX_CLIENTEDGE, WC_EDIT, TEXT(""), WS_CHILD | WS_VISIBLE | WS_TABSTOP | ES_LEFT | ES_AUTOHSCROLL | ES_NUMBER, scaleX(left), scaleY(top), scaleX(width), h, parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createComboDropDownList(HWND parent, int left, int top, int width, int height, int id) {
    return ::CreateWindowEx(0, WC_COMBOBOX, TEXT(""), WS_CHILD | WS_VISIBLE | WS_TABSTOP | CBS_DROPDOWNLIST | CBS_HASSTRINGS, scaleX(left), scaleY(top), scaleX(width), scaleY(height), parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createTrackbarHorizontal(HWND parent, int left, int top, int width, int height, int id) {
    return ::CreateWindowEx(0, TRACKBAR_CLASS, TEXT(""), WS_CHILD | WS_VISIBLE | TBS_HORZ | TBS_BOTTOM, scaleX(left), scaleY(top), scaleX(width), scaleY(height), parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
}
HWND MultiReplaceConfigDialog::createSlider(HWND parent, int left, int top, int width, int height, int id, int minValue, int maxValue, int tickMark) {
    HWND hTrack = createTrackbarHorizontal(parent, left, top, width, height, id);
    ::SendMessage(hTrack, TBM_SETRANGE, TRUE, MAKELPARAM(minValue, maxValue));
    if (tickMark >= minValue && tickMark <= maxValue) {
        ::SendMessage(hTrack, TBM_SETTIC, 0, static_cast<LPARAM>(tickMark));
    }
    return hTrack;
}

// A (?) marker: an owner-drawn static whose text the help balloon asks the dialog for when it shows
HWND MultiReplaceConfigDialog::createHelpMarker(HWND parent, int id, int x, int y, int width, int height) {
    HWND hMarker = ::CreateWindowEx(0, WC_STATIC, L"(?)", WS_CHILD | WS_VISIBLE | SS_CENTER | SS_OWNERDRAW | SS_NOTIFY,
        x, y, width, height, parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), _hInst, nullptr);
    if (hMarker && _hHelpTip) {
        TOOLINFO ti = {};
        ti.cbSize = sizeof(ti);
        ti.hwnd = _hSelf;
        ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
        ti.uId = reinterpret_cast<UINT_PTR>(hMarker);
        ti.lpszText = LPSTR_TEXTCALLBACK;
        ::SendMessage(_hHelpTip, TTM_ADDTOOL, 0, reinterpret_cast<LPARAM>(&ti));
    }
    return hMarker;
}

// Puts a checkbox's (?) right behind its text: the checkbox is cut to its text, so the marker follows
// the language, the font and the scale
void MultiReplaceConfigDialog::placeHelpMarkers() {
    struct Marker { HWND panel; int checkboxID; int markerID; };
    const Marker markers[] = {
        { _hSearchReplacePanel, IDC_CFG_ALL_FROM_CURSOR, IDC_CFG_ALL_FROM_CURSOR_HELP },
    };
    const int dpi = _dpiMgr ? _dpiMgr->getDPIX() : 96;
    const int rowRight = scaleX(GROUP_LEFT + GROUP_WIDTH - GROUP_PAD_X);
    const int markerWidth = scaleX(22);

    for (const Marker& m : markers) {
        HWND hCheck = m.panel ? ::GetDlgItem(m.panel, m.checkboxID) : nullptr;
        HWND hMarker = m.panel ? ::GetDlgItem(m.panel, m.markerID) : nullptr;
        if (!hCheck || !hMarker) continue;

        RECT rc{};
        ::GetWindowRect(hCheck, &rc);
        ::MapWindowPoints(nullptr, m.panel, reinterpret_cast<POINT*>(&rc), 2);
        const int left = static_cast<int>(rc.left);
        const int top = static_cast<int>(rc.top);
        const int height = static_cast<int>(rc.bottom - rc.top);

        std::wstring text(static_cast<size_t>(::GetWindowTextLengthW(hCheck)) + 1, L'\0');
        ::GetWindowTextW(hCheck, text.data(), static_cast<int>(text.size()));
        RECT rcText{};
        if (HDC hdc = ::GetDC(hCheck)) {
            HFONT hFont = reinterpret_cast<HFONT>(::SendMessage(hCheck, WM_GETFONT, 0, 0));
            HGDIOBJ oldFont = hFont ? ::SelectObject(hdc, hFont) : nullptr;
            ::DrawTextW(hdc, text.c_str(), -1, &rcText, DT_CALCRECT | DT_SINGLELINE);
            if (oldFont) ::SelectObject(hdc, oldFont);
            ::ReleaseDC(hCheck, hdc);
        }

        // Box and gap before the text as Windows draws them at this DPI, a little room after it
        int width = ::MulDiv(17, dpi, 96) + static_cast<int>(rcText.right - rcText.left) + ::MulDiv(2, dpi, 96);
        width = (std::min)(width, rowRight - markerWidth - left);
        ::SetWindowPos(hCheck, nullptr, 0, 0, width, height, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);
        ::SetWindowPos(hMarker, nullptr, left + width, top, markerWidth, height, SWP_NOZORDER | SWP_NOACTIVATE);
    }
}

// ============================================================================
// PANEL LAYOUTS
// ============================================================================

void MultiReplaceConfigDialog::createListViewLayoutPanelControls() {
    if (!_hListViewLayoutPanel) return;
    const int innerLeft = GROUP_LEFT + GROUP_PAD_X;
    const int innerWidth = GROUP_WIDTH - 2 * GROUP_PAD_X;

    // Six checkbox rows, a small gap, then the edit height row whose field ends 20 below it
    const int behaviorY = PAGE_TOP;
    const int behaviorH = groupHeight(6 * ROW_STEP + 6 + 20);
    createGroupBox(_hListViewLayoutPanel, GROUP_LEFT, behaviorY, GROUP_WIDTH, behaviorH,
        IDC_CFG_GRP_LIST_BEHAVIOR, LM.getLPCW(L"config_grp_list_behavior"));
    {
        LayoutBuilder lb(this, _hListViewLayoutPanel, innerLeft, behaviorY + GROUP_PAD_TOP, innerWidth, ROW_STEP);
        lb.addCheckbox(IDC_CFG_DOUBLECLICK_EDITS, LM.getLPCW(L"config_chk_doubleclick"));
        lb.addCheckbox(IDC_CFG_HOVER_TEXT_ENABLED, LM.getLPCW(L"config_chk_hover_text"));
        lb.addCheckbox(IDC_CFG_HIGHLIGHT_MATCH, LM.getLPCW(L"config_chk_highlight_match"));
        lb.addCheckbox(IDC_CFG_KEEP_LIST_VISIBLE, LM.getLPCW(L"config_chk_keep_list_visible"));
        lb.addCheckbox(IDC_CFG_NEW_ENTRIES_AT_TOP, LM.getLPCW(L"config_chk_new_entries_at_top"));
        lb.addCheckbox(IDC_CFG_SCROLL_TO_NEW_ENTRIES, LM.getLPCW(L"config_chk_scroll_new_entries"));
        lb.addSpace(6);
        lb.addLabel(IDC_CFG_EDITFIELD_LABEL, LM.getLPCW(L"config_lbl_edit_height"), 190, 18);
        lb.addNumberEdit(IDC_CFG_EDITFIELD_SIZE_COMBO, 198, -2, 45, 22);
    }

    const int dockY = behaviorY + behaviorH + GROUP_GAP;
    createGroupBox(_hListViewLayoutPanel, GROUP_LEFT, dockY, GROUP_WIDTH, groupHeight(checkboxRowsHeight(2)),
        IDC_CFG_GRP_RESULT_DOCK, LM.getLPCW(L"config_grp_result_dock"));
    {
        LayoutBuilder lb(this, _hListViewLayoutPanel, innerLeft, dockY + GROUP_PAD_TOP, innerWidth, ROW_STEP);
        lb.addCheckbox(IDC_CFG_GROUPRESULTS_ENABLED, LM.getLPCW(L"config_chk_group_results"));
        lb.addCheckbox(IDC_CFG_RESULT_DOCK_ENTRY_COLORS, LM.getLPCW(L"config_chk_result_dock_entry_colors"));
    }
}

void MultiReplaceConfigDialog::createAppearancePanelControls() {
    if (!_hAppearancePanel) return;

    // Three slider rows, then the tooltip checkbox
    const int sliderRow = 34;
    const int interfaceH = groupHeight(3 * sliderRow + CHECKBOX_ROW_H);
    const int markingY = PAGE_TOP + interfaceH + GROUP_GAP;

    LayoutBuilder root(this, _hAppearancePanel, GROUP_LEFT, PAGE_TOP, GROUP_WIDTH, ROW_STEP);

    auto iface = root.beginGroup(GROUP_LEFT, PAGE_TOP, GROUP_WIDTH, interfaceH, GROUP_PAD_X, GROUP_PAD_TOP, IDC_CFG_GRP_INTERFACE, LM.getLPCW(L"config_grp_interface"));

    iface.addLabeledSlider(IDC_CFG_FOREGROUND_LABEL, LM.getLPCW(L"config_lbl_foreground"), IDC_CFG_FOREGROUND_SLIDER, 190, 160, MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY, sliderRow, 170, 18, -4);
    iface.addLabeledSlider(IDC_CFG_BACKGROUND_LABEL, LM.getLPCW(L"config_lbl_background"), IDC_CFG_BACKGROUND_SLIDER, 190, 160, MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY, sliderRow, 170, 18, -4);
    iface.addLabeledSlider(IDC_CFG_SCALE_LABEL, LM.getLPCW(L"config_lbl_scale_factor"), IDC_CFG_SCALE_SLIDER, 190, 160, 50, 200, sliderRow, 170, 18, -4, 100);
    iface.addCheckbox(IDC_CFG_TOOLTIPS_ENABLED, LM.getLPCW(L"config_chk_enable_tooltips"));

    auto marking = root.beginGroup(GROUP_LEFT, markingY, GROUP_WIDTH, groupHeight(checkboxRowsHeight(1)), GROUP_PAD_X, GROUP_PAD_TOP, IDC_CFG_GRP_EDITOR_MARKING, LM.getLPCW(L"config_grp_editor_marking"));

    marking.addCheckbox(IDC_CFG_USE_LIST_COLORS_MARKING, LM.getLPCW(L"config_chk_use_list_colors_marking"));
}

void MultiReplaceConfigDialog::createCSVOptionsPanelControls() {
    if (!_hCSVFlowTabsPanel) return;
    const int innerLeft = GROUP_LEFT + GROUP_PAD_X;
    const int innerWidth = GROUP_WIDTH - 2 * GROUP_PAD_X;

    // Three checkbox rows, then the header lines row whose field ends 20 below it
    createGroupBox(_hCSVFlowTabsPanel, GROUP_LEFT, PAGE_TOP, GROUP_WIDTH, groupHeight(3 * ROW_STEP + 20),
        IDC_CFG_GRP_CSV_SETTINGS, LM.getLPCW(L"config_grp_csv_settings"));
    {
        LayoutBuilder lb(this, _hCSVFlowTabsPanel, innerLeft, PAGE_TOP + GROUP_PAD_TOP, innerWidth, ROW_STEP);
        lb.addCheckbox(IDC_CFG_FLOWTABS_NUMERIC_ALIGN, LM.getLPCW(L"config_chk_numeric_align"));
        lb.addCheckbox(IDC_CFG_FLOWTABS_INTRO_DONTSHOW, LM.getLPCW(L"config_chk_flowtabs_intro_dontshow"));
        lb.addCheckbox(IDC_CFG_DUPLICATE_BOOKMARKS, LM.getLPCW(L"config_chk_duplicate_bookmarks"));
        lb.addLabel(IDC_CFG_CSV_SORT_LABEL, LM.getLPCW(L"config_lbl_csv_sort"), 280);
        lb.addNumberEdit(IDC_CFG_HEADERLINES_EDIT, 290, -2, 45, 22);
    }

    if (_hCategoryFont) applyFonts();
}

void MultiReplaceConfigDialog::createExportPanelControls() {
    if (!_hReportPanel) return;
    const int innerLeft = GROUP_LEFT + GROUP_PAD_X;
    const int innerTop = PAGE_TOP + GROUP_PAD_TOP;
    const int innerWidth = GROUP_WIDTH - 2 * GROUP_PAD_X;
    const int row2Y = innerTop + 22;
    const int row3Y = row2Y + 42;

    createGroupBox(_hReportPanel, GROUP_LEFT, PAGE_TOP, GROUP_WIDTH, groupHeight(row3Y - innerTop + CHECKBOX_ROW_H),
        IDC_CFG_GRP_REPORT, LM.getLPCW(L"config_grp_report"));
    {
        createStaticText(_hReportPanel, innerLeft, innerTop, 70, 18,
            IDC_CFG_REPORT_TEMPLATE_LABEL, LM.getLPCW(L"config_lbl_report_template"));

        createHelpMarker(_hReportPanel, IDC_CFG_REPORT_TEMPLATE_HELP,
            scaleX(innerLeft + 75), scaleY(innerTop - 2), scaleX(22), scaleY(18));

        HWND hEdit = createNumberEdit(_hReportPanel, innerLeft, row2Y, innerWidth, 22,
            IDC_CFG_REPORT_TEMPLATE_EDIT);
        LONG style = GetWindowLong(hEdit, GWL_STYLE);
        SetWindowLong(hEdit, GWL_STYLE, style & ~ES_NUMBER);

        createCheckBox(_hReportPanel, innerLeft, row3Y, 200,
            IDC_CFG_REPORT_HEADER_CHECK, LM.getLPCW(L"config_chk_report_header"));
    }

    if (_hCategoryFont) applyFonts();
}

// ============================================================================
// CONFIG LOADING / SAVING
// ============================================================================

void MultiReplaceConfigDialog::loadSettingsToConfigUI(bool reloadFile)
{
    (void)reloadFile;  // Parameter no longer used - cache is always current

    const auto& CFG = ConfigManager::instance();
    MultiReplace::Settings s{};
    s.tooltipsEnabled = CFG.readBool(MultiReplace::optSec(L"Tooltips"), L"Tooltips", true);
    s.muteSounds = CFG.readBool(MultiReplace::optSec(L"MuteSounds"), L"MuteSounds", false);
    s.doubleClickEditsEnabled = CFG.readBool(MultiReplace::optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);
    s.highlightMatchEnabled = CFG.readBool(MultiReplace::optSec(L"HighlightMatch"), L"HighlightMatch", true);
    s.flowTabsIntroDontShowEnabled = CFG.readBool(MultiReplace::optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    s.flowTabsNumericAlignEnabled = CFG.readBool(MultiReplace::optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);
    s.isHoverTextEnabled = CFG.readBool(MultiReplace::optSec(L"HoverText"), L"HoverText", true);
    s.stayAfterReplaceEnabled = CFG.readBool(MultiReplace::optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    s.groupResultsEnabled = CFG.readBool(MultiReplace::optSec(L"GroupResults"), L"GroupResults", false);
    s.allFromCursorEnabled = CFG.readBool(MultiReplace::optSec(L"AllFromCursor"), L"AllFromCursor", false);
    s.keepListVisible = CFG.readBool(MultiReplace::optSec(L"KeepListVisible"), L"KeepListVisible", false);
    s.newEntriesAtTop = CFG.readBool(MultiReplace::optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    s.scrollToNewEntries = CFG.readBool(MultiReplace::optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    s.limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    s.maxFileSizeMB = CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100);
    s.skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    s.searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    s.editFieldSize = CFG.readInt(MultiReplace::optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    s.tabMaxLength = std::clamp(CFG.readInt(MultiReplace::optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
    s.csvHeaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);
    s.resultDockPerEntryColorsEnabled = CFG.readBool(MultiReplace::optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    s.useListColorsForMarking = CFG.readBool(MultiReplace::optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    s.duplicateBookmarksEnabled = CFG.readBool(MultiReplace::optSec(L"DuplicateBookmarks"), L"DuplicateBookmarks", false);
    s.pickupSelection = CFG.readBool(MultiReplace::optSec(L"PickupSelection"), L"PickupSelection", true);
    s.autoEscapeForFindInput = CFG.readBool(MultiReplace::optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);

    registerBindingsOnce();
    applyBindingsToUIGeneric((void*)&s);

    if (_hAppearancePanel) {
        const int fg = MultiReplace::readTransparency(L"ForegroundTransparency", MultiReplace::DEFAULT_FOREGROUND_TRANSPARENCY);
        const int bg = MultiReplace::readTransparency(L"BackgroundTransparency", MultiReplace::DEFAULT_BACKGROUND_TRANSPARENCY);

        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_FOREGROUND_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY));
            ::SendMessage(h, TBM_SETPOS, TRUE, fg);
        }
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_BACKGROUND_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY));
            ::SendMessage(h, TBM_SETPOS, TRUE, bg);
        }

        double sf = 1.0;
        {
            std::wstring sScale = CFG.readString(L"Window", L"ScaleFactor", L"1.0");
            if (!sScale.empty()) {
                try { sf = std::stod(sScale); }
                catch (...) { sf = 1.0; }
            }
        }
        sf = std::clamp(sf, 0.5, 2.0);
        int pos = (int)(sf * 100.0 + 0.5);
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_SCALE_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(50, 200));
            ::SendMessage(h, TBM_SETPOS, TRUE, pos);
        }
    }

    // Enable/Disable file size edit based on checkbox state
    if (_hSearchReplacePanel) {
        BOOL checked = (::IsDlgButtonChecked(_hFileSearchPanel, IDC_CFG_LIMIT_FILESIZE) == BST_CHECKED);
        ::EnableWindow(::GetDlgItem(_hFileSearchPanel, IDC_CFG_MAX_FILESIZE_EDIT), checked);

        // Engine-level toggles live outside the Settings struct (analog to
        // _luaSafeModeEnabled), so they're read directly from the cache.
        bool showFormulaErrors = CFG.readBool(L"Engines", L"ShowErrorDialogs", true);
        CheckDlgButton(_hSearchReplacePanel, IDC_CFG_SHOW_FORMULA_ERRORS,
            showFormulaErrors ? BST_CHECKED : BST_UNCHECKED);
    }

    // Export Data settings
    if (_hReportPanel) {
        std::wstring reportTemplate = CFG.readString(MultiReplace::optSec(L"ReportTemplate"), L"ReportTemplate", DEFAULT_REPORT_TEMPLATE);
        bool reportHeader = CFG.readBool(MultiReplace::optSec(L"ReportHeader"), L"ReportHeader", true);

        if (HWND hEdit = GetDlgItem(_hReportPanel, IDC_CFG_REPORT_TEMPLATE_EDIT)) {
            SetWindowTextW(hEdit, reportTemplate.c_str());
        }
        CheckDlgButton(_hReportPanel, IDC_CFG_REPORT_HEADER_CHECK, reportHeader ? BST_CHECKED : BST_UNCHECKED);
    }
}

void MultiReplaceConfigDialog::applyConfigToSettings()
{
    ::ShowWindow(_hSelf, SW_HIDE);

    const std::wstring iniFilePath = MultiReplace::configFilePath();

    // Sync or reload to get latest state
    if (MultiReplace::_instance && ::IsWindow(MultiReplace::_instance->getDialogHandle())) {
        MultiReplace::_instance->syncUIToCache();
    }
    else {
        // MPanel closed - reload INI to get any changes it wrote
        ConfigManager::instance().forceReload(iniFilePath);
    }

    MultiReplace::Settings s = MultiReplace::getSettings();
    readBindingsFromUIGeneric((void*)&s);

    double newScaleFactor = _userScaleFactor;
    if (_hAppearancePanel) {
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_FOREGROUND_SLIDER))
            ConfigManager::instance().writeInt(L"Window", L"ForegroundTransparency", (int)::SendMessage(h, TBM_GETPOS, 0, 0));
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_BACKGROUND_SLIDER))
            ConfigManager::instance().writeInt(L"Window", L"BackgroundTransparency", (int)::SendMessage(h, TBM_GETPOS, 0, 0));

        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_SCALE_SLIDER)) {
            int pos = (int)::SendMessage(h, TBM_GETPOS, 0, 0);
            pos = std::clamp(pos, 50, 200);
            newScaleFactor = (double)pos / 100.0;

            wchar_t buf[32];
            swprintf(buf, 32, L"%.2f", newScaleFactor);
            ConfigManager::instance().writeString(L"Window", L"ScaleFactor", buf);
        }
    }

    // Export Data settings
    if (_hReportPanel) {
        wchar_t templateBuf[1024] = {};
        if (HWND hEdit = GetDlgItem(_hReportPanel, IDC_CFG_REPORT_TEMPLATE_EDIT)) {
            GetWindowTextW(hEdit, templateBuf, 1024);
        }

        bool reportHeader = (IsDlgButtonChecked(_hReportPanel, IDC_CFG_REPORT_HEADER_CHECK) == BST_CHECKED);

        ConfigManager::instance().writeString(MultiReplace::optSec(L"ReportTemplate"), L"ReportTemplate", templateBuf);
        ConfigManager::instance().writeBool(MultiReplace::optSec(L"ReportHeader"), L"ReportHeader", reportHeader);
    }

    // Engine-level toggles (outside the Settings struct, written directly).
    if (_hSearchReplacePanel) {
        bool showFormulaErrors = (IsDlgButtonChecked(_hSearchReplacePanel, IDC_CFG_SHOW_FORMULA_ERRORS) == BST_CHECKED);
        ConfigManager::instance().writeBool(L"Engines", L"ShowErrorDialogs", showFormulaErrors);
    }

    MultiReplace::writeStructToConfig(s);
    ConfigManager::instance().save(L"");

    if (MultiReplace::_instance) {
        MultiReplace::_instance->applyConfigSettingsOnly();
        MultiReplace::_instance->loadUIConfigFromINI();
    }

    if (std::abs(newScaleFactor - _userScaleFactor) > 0.001) {
        _userScaleFactor = newScaleFactor;
        _dpiMgr->setCustomScaleFactor((float)_userScaleFactor);

        const SIZE windowSize = scaledWindowSize();
        SetWindowPos(_hSelf, nullptr, 0, 0, windowSize.cx, windowSize.cy, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);

        int savedCategory = _currentCategory;

        auto safeDestroy = [](HWND& h) { if (h && IsWindow(h)) DestroyWindow(h); h = nullptr; };
        safeDestroy(_hCategoryList); safeDestroy(_hCloseButton); safeDestroy(_hResetButton);
        safeDestroy(_hSearchReplacePanel); safeDestroy(_hFileSearchPanel); safeDestroy(_hListViewLayoutPanel);
        safeDestroy(_hCSVFlowTabsPanel); safeDestroy(_hAppearancePanel); safeDestroy(_hReportPanel);

        createFonts();
        calculateControlHeights();

        createUI();
        _currentCategory = savedCategory;
        initUI();

        loadSettingsToConfigUI(false);

        applyFonts();
        resizeUI();

        WPARAM mode = static_cast<WPARAM>(NppDarkMode::dmfInit);
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSelf));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSearchReplacePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hFileSearchPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hListViewLayoutPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hAppearancePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCSVFlowTabsPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hReportPanel));
    }
}

void MultiReplaceConfigDialog::resetToDefaults()
{
    const std::wstring iniFilePath = MultiReplace::configFilePath();

    // Sync or reload to preserve session state
    if (MultiReplace::_instance && ::IsWindow(MultiReplace::_instance->getDialogHandle())) {
        MultiReplace::_instance->syncUIToCache();
    }
    else {
        ConfigManager::instance().forceReload(iniFilePath);
    }

    // Create defaults
    MultiReplace::Settings def{};
    def.tooltipsEnabled = true;
    def.editFieldSize = 5;
    def.groupResultsEnabled = false;
    def.stayAfterReplaceEnabled = false;
    def.allFromCursorEnabled = false;
    def.muteSounds = false;
    def.limitFileSizeEnabled = false;
    def.maxFileSizeMB = 100;
    def.skipBinaryFilesEnabled = true;
    def.searchOpenDocsEnabled = true;
    def.highlightMatchEnabled = true;
    def.doubleClickEditsEnabled = true;
    def.isHoverTextEnabled = true;
    def.newEntriesAtTop = false;
    def.scrollToNewEntries = true;
    def.csvHeaderLinesCount = 1;
    def.flowTabsNumericAlignEnabled = true;
    def.flowTabsIntroDontShowEnabled = false;
    def.duplicateBookmarksEnabled = false;
    def.resultDockPerEntryColorsEnabled = true;
    def.useListColorsForMarking = true;
    def.listDimIntensity = 50;
    def.tabMaxLength = 15;
    def.pickupSelection = true;
    def.autoEscapeForFindInput = false;

    MultiReplace::writeStructToConfig(def);

    auto& cm = ConfigManager::instance();
    cm.writeInt(L"Window", L"ForegroundTransparency", MultiReplace::DEFAULT_FOREGROUND_TRANSPARENCY);
    cm.writeInt(L"Window", L"BackgroundTransparency", MultiReplace::DEFAULT_BACKGROUND_TRANSPARENCY);
    cm.writeString(L"Window", L"ScaleFactor", L"1.0");

    cm.writeString(MultiReplace::optSec(L"ReportTemplate"), L"ReportTemplate", DEFAULT_REPORT_TEMPLATE);
    cm.writeBool(MultiReplace::optSec(L"ReportHeader"), L"ReportHeader", true);

    // Engine-level defaults
    cm.writeBool(L"Engines", L"ShowErrorDialogs", true);

    cm.save(L"");

    double oldScale = _userScaleFactor;
    _userScaleFactor = 1.0;
    _dpiMgr->setCustomScaleFactor(1.0f);

    if (MultiReplace::_instance) {
        MultiReplace::_instance->applyConfigSettingsOnly();
        MultiReplace::_instance->loadUIConfigFromINI();
    }

    loadSettingsToConfigUI(false);

    if (std::abs(oldScale - 1.0) > 0.001) {
        const SIZE windowSize = scaledWindowSize();
        SetWindowPos(_hSelf, nullptr, 0, 0, windowSize.cx, windowSize.cy, SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE);

        int savedCategory = _currentCategory;

        auto safeDestroy = [](HWND& h) { if (h && IsWindow(h)) DestroyWindow(h); h = nullptr; };
        safeDestroy(_hCategoryList); safeDestroy(_hCloseButton); safeDestroy(_hResetButton);
        safeDestroy(_hSearchReplacePanel); safeDestroy(_hFileSearchPanel); safeDestroy(_hListViewLayoutPanel);
        safeDestroy(_hCSVFlowTabsPanel); safeDestroy(_hAppearancePanel); safeDestroy(_hReportPanel);

        createUI();
        _currentCategory = savedCategory;
        initUI();
        loadSettingsToConfigUI(false);

        createFonts();
        applyFonts();
        resizeUI();
        
        WPARAM mode = static_cast<WPARAM>(NppDarkMode::dmfInit);
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSelf));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSearchReplacePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hFileSearchPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hListViewLayoutPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hAppearancePanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCSVFlowTabsPanel));
        SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hReportPanel));
    }
}

void MultiReplaceConfigDialog::onThemeChanged() {
    if (!_hSelf || !IsWindow(_hSelf) || !IsWindowVisible(_hSelf))
        return;

    int savedCategory = _currentCategory;

    // Save current UI values in memory before destroying controls
    registerBindingsOnce();
    MultiReplace::Settings savedSettings{};
    readBindingsFromUIGeneric((void*)&savedSettings);

    int savedFg = MultiReplace::DEFAULT_FOREGROUND_TRANSPARENCY, savedBg = MultiReplace::DEFAULT_BACKGROUND_TRANSPARENCY, savedScale = 100;
    if (_hAppearancePanel) {
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_FOREGROUND_SLIDER))
            savedFg = (int)::SendMessage(h, TBM_GETPOS, 0, 0);
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_BACKGROUND_SLIDER))
            savedBg = (int)::SendMessage(h, TBM_GETPOS, 0, 0);
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_SCALE_SLIDER))
            savedScale = (int)::SendMessage(h, TBM_GETPOS, 0, 0);
    }

    wchar_t savedTemplate[1024] = {};
    bool savedReportHeader = false;
    if (_hReportPanel) {
        if (HWND hEdit = GetDlgItem(_hReportPanel, IDC_CFG_REPORT_TEMPLATE_EDIT))
            GetWindowTextW(hEdit, savedTemplate, 1024);
        savedReportHeader = (IsDlgButtonChecked(_hReportPanel, IDC_CFG_REPORT_HEADER_CHECK) == BST_CHECKED);
    }

    bool savedShowFormulaErrors = true;
    if (_hSearchReplacePanel) {
        savedShowFormulaErrors = (IsDlgButtonChecked(_hSearchReplacePanel, IDC_CFG_SHOW_FORMULA_ERRORS) == BST_CHECKED);
    }

    // Rebuild all controls
    auto safeDestroy = [](HWND& h) { if (h && IsWindow(h)) DestroyWindow(h); h = nullptr; };
    safeDestroy(_hCategoryList); safeDestroy(_hCloseButton); safeDestroy(_hResetButton);
    safeDestroy(_hSearchReplacePanel); safeDestroy(_hFileSearchPanel); safeDestroy(_hListViewLayoutPanel);
    safeDestroy(_hCSVFlowTabsPanel); safeDestroy(_hAppearancePanel); safeDestroy(_hReportPanel);

    createFonts();
    calculateControlHeights();

    createUI();
    _currentCategory = savedCategory;
    initUI();

    // Restore saved values directly into new controls
    applyBindingsToUIGeneric((void*)&savedSettings);

    if (_hAppearancePanel) {
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_FOREGROUND_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY));
            ::SendMessage(h, TBM_SETPOS, TRUE, savedFg);
        }
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_BACKGROUND_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(MultiReplace::MIN_TRANSPARENCY, MultiReplace::MAX_TRANSPARENCY));
            ::SendMessage(h, TBM_SETPOS, TRUE, savedBg);
        }
        if (HWND h = ::GetDlgItem(_hAppearancePanel, IDC_CFG_SCALE_SLIDER)) {
            ::SendMessage(h, TBM_SETRANGE, TRUE, MAKELPARAM(50, 200));
            ::SendMessage(h, TBM_SETPOS, TRUE, savedScale);
        }
    }

    if (_hReportPanel) {
        if (HWND hEdit = GetDlgItem(_hReportPanel, IDC_CFG_REPORT_TEMPLATE_EDIT))
            SetWindowTextW(hEdit, savedTemplate);
        CheckDlgButton(_hReportPanel, IDC_CFG_REPORT_HEADER_CHECK, savedReportHeader ? BST_CHECKED : BST_UNCHECKED);
    }

    if (_hSearchReplacePanel) {
        BOOL checked = (::IsDlgButtonChecked(_hFileSearchPanel, IDC_CFG_LIMIT_FILESIZE) == BST_CHECKED);
        ::EnableWindow(::GetDlgItem(_hFileSearchPanel, IDC_CFG_MAX_FILESIZE_EDIT), checked);

        CheckDlgButton(_hSearchReplacePanel, IDC_CFG_SHOW_FORMULA_ERRORS,
            savedShowFormulaErrors ? BST_CHECKED : BST_UNCHECKED);
    }

    applyFonts();
    resizeUI();

    WPARAM mode = static_cast<WPARAM>(NppDarkMode::dmfInit);
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSelf));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSearchReplacePanel));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hFileSearchPanel));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hListViewLayoutPanel));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hAppearancePanel));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCSVFlowTabsPanel));
    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hReportPanel));

    RedrawWindow(_hSelf, nullptr, nullptr, RDW_ERASE | RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
}

void MultiReplaceConfigDialog::applyInternalTheme() {
    WPARAM mode = static_cast<WPARAM>(NppDarkMode::dmfInit);

    SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hSelf));

    HWND panels[] = {
        _hSearchReplacePanel,
        _hFileSearchPanel,
        _hListViewLayoutPanel,
        _hCSVFlowTabsPanel,
        _hAppearancePanel,
        _hReportPanel
    };

    for (HWND hPanel : panels) {
        if (hPanel) {
            SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(hPanel));
        }
    }

    if (_hCategoryList) SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCategoryList));
    if (_hCloseButton) SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hCloseButton));
    if (_hResetButton) SendMessage(g_nppData._nppHandle, NPPM_DARKMODESUBCLASSANDTHEME, mode, reinterpret_cast<LPARAM>(_hResetButton));
}