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

// Settings: the INI file and the panel's side of it (load, save, sync with
// the controls, migration of old keys, reopen on startup). Split out of
// MultiReplacePanel.cpp; these remain MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include "FileLoadPool.h"
#include <windows.h>
#include <commctrl.h>
#include <algorithm>
#include <cmath>
#include <cstring>
#include <exception>
#include <string>
#include <unordered_map>
#include <vector>

namespace {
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
}

std::wstring MultiReplace::configFilePath() {
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0'; // Ensure null-termination
    return std::wstring(configDir) + L"\\MultiReplace.ini";
}

void MultiReplace::saveSettings() {
    static bool settingsSaved = false;
    if (settingsSaved) {
        return;
    }

    const auto settingsPath = configFilePath();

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
        MessageBox(g_nppData._nppHandle, errorMessage.c_str(),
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

    _useListEnabled = CFG.readBool(optSec(L"UseList"), L"UseList", true);
    updateUseListState(false);

    ResultDock::setWrapEnabled(CFG.readBool(optSec(L"DockWrap"), L"DockWrap", false));
    ResultDock::setPurgeEnabled(CFG.readBool(optSec(L"DockPurge"), L"DockPurge", false));

    _highlightMatchEnabled = CFG.readBool(optSec(L"HighlightMatch"), L"HighlightMatch", true);
    _newEntriesAtTop = CFG.readBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    _scrollToNewEntries = CFG.readBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    _flowTabsIntroDontShowEnabled = CFG.readBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    _flowTabsNumericAlignEnabled = CFG.readBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);

    _muteSounds = CFG.readBool(optSec(L"MuteSounds"), L"MuteSounds", false);
    _doubleClickEditsEnabled = CFG.readBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);

    // Side Effect: Update Hover Text Logic
    bool newHover = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);
    if (_isHoverTextEnabled != newHover) {
        _isHoverTextEnabled = newHover;
        if (_instance && _instance->_replaceListView) {
            DWORD ex = ListView_GetExtendedListViewStyle(_instance->_replaceListView);
            if (_isHoverTextEnabled) ex |= LVS_EX_INFOTIP; else ex &= ~LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(_instance->_replaceListView, ex);
        }
    }

    // CFG.readInt for _editFieldSize
    _editFieldSize = CFG.readInt(optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    _editFieldSize = std::clamp(_editFieldSize, MIN_EDIT_FIELD_SIZE, MAX_EDIT_FIELD_SIZE);

    _stayAfterReplaceEnabled = CFG.readBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    _allFromCursorEnabled = CFG.readBool(optSec(L"AllFromCursor"), L"AllFromCursor", false);
    _groupResultsEnabled = CFG.readBool(optSec(L"GroupResults"), L"GroupResults", false);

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

    _csvHeaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);

    // --- Load "Replace in Files" settings --------------------------
    _filesFilter = CFG.readString(L"ReplaceInFiles", L"Filter", L"*.*");

    std::wstring dir = CFG.readString(L"ReplaceInFiles", L"Directory", L"");
    setTextInDialogItem(_hSelf, IDC_DIR_EDIT, dir);

    bool inSub = CFG.readBool(L"ReplaceInFiles", L"InSubfolders", false);
    SendMessage(GetDlgItem(_hSelf, IDC_SUBFOLDERS_CHECKBOX), BM_SETCHECK, inSub ? BST_CHECKED : BST_UNCHECKED, 0);

    bool inHidden = CFG.readBool(L"ReplaceInFiles", L"InHiddenFolders", false);
    SendMessage(GetDlgItem(_hSelf, IDC_HIDDENFILES_CHECKBOX), BM_SETCHECK, inHidden ? BST_CHECKED : BST_UNCHECKED, 0);

    _limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    _maxFileSizeMB = static_cast<size_t>(CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100));
    _skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    _searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    _loadThreads = parseLoadThreads(CFG.readString(L"ReplaceInFiles", L"LoadThreads", L"auto"));

    // --- Load "Open Documents" panel settings ---
    _docsFilter = CFG.readString(L"OpenDocs", L"Filter", L"*.*");

    bool allDocs = CFG.readBool(L"OpenDocs", L"AllDocuments", true);
    SendMessage(GetDlgItem(_hSelf, IDC_ALL_DOCS_CHECKBOX), BM_SETCHECK,
        allDocs ? BST_CHECKED : BST_UNCHECKED, 0);

    // Panel-wide, not per list tab; the dropdown maps it to its entries (-1 is Marked)
    _docsTabColorMask = static_cast<unsigned>(CFG.readInt(L"OpenDocs", L"TabColorMask", 0));
    fillTabColorCombo();

    // Set filter edit field to the active mode's value
    const bool docsActive = (_isReplaceAllInDocs || _isFindAllInDocs);
    setTextInDialogItem(_hSelf, IDC_FILTER_EDIT, docsActive ? _docsFilter : _filesFilter);

    // Per-tab column state (widths, visibility, locks, order) is no
    // longer read from the legacy [ListColumns] section. It lives in
    // each tab's TabState and gets pushed into globals via
    // restoreStateFromTab when a tab is activated. Bootstrap paths
    // (ensurePrimaryTabExists) call applyDefaultColumnState themselves
    // for the very first tab.

    // Load file path; the hash V5 stored beside it is read in migrateLegacyList
    _listFilePath = CFG.readString(L"File", L"ListFilePath", L"");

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
    if (_instance) {
        // 1. Apply Tooltips state
        bool currentTooltips = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
        if (_tooltipsEnabled != currentTooltips) {
            _tooltipsEnabled = currentTooltips;
            _instance->onTooltipsToggled(_tooltipsEnabled);
        }
        else {
            _tooltipsEnabled = currentTooltips; // Ensure sync
        }

        // 2. Update toolbar / use-list state
        _instance->updateUseListState(false);

        // 2b. Sync toolbar icon button and tab row visibility with list state
        {
            const bool listShown = _instance->_useListEnabled || _instance->_keepListVisible;
            for (int id : { IDC_LOAD_FROM_CSV_BUTTON, IDC_SAVE_TO_CSV_BUTTON, IDC_UP_BUTTON, IDC_DOWN_BUTTON }) {
                ShowWindow(GetDlgItem(_instance->_hSelf, id), listShown ? SW_SHOW : SW_HIDE);
            }
            _instance->setBottomRowVisible(listShown);
        }

        // 4. Rebuild ListView columns to reflect visibility changes
        if (_instance->_replaceListView) {
            _instance->createListViewColumns(); // Applies _isFindCountVisible etc.

            // Refresh data and redraw
            ListView_SetItemCountEx(_instance->_replaceListView, _instance->_replaceListData.size(), LVSICF_NOINVALIDATEALL);
            InvalidateRect(_instance->_replaceListView, nullptr, TRUE);

            // Update Header Icons (Checkmarks)
            _instance->updateHeaderSelection();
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
            _replaceListData.clear();
            _listFilePath.clear();
            _originalListHash = ListHash::baselineOf(_replaceListData);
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
    ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

}

// Panel alpha from the INI, never so low that the panel looks closed
BYTE MultiReplace::readTransparency(const wchar_t* key, BYTE fallback)
{
    return static_cast<BYTE>(std::clamp(CFG.readInt(L"Window", key, fallback),
        static_cast<int>(MIN_TRANSPARENCY), static_cast<int>(MAX_TRANSPARENCY)));
}

void MultiReplace::loadUIConfigFromINI()
{
    if (!_dpiMgr) return;

    float oldScale = _dpiMgr->getCustomScaleFactor();

    float customScaleFactor = CFG.readFloat(L"Window", L"ScaleFactor", 1.0f);
    _dpiMgr->setCustomScaleFactor(customScaleFactor);

    // --- scaled constants --------------------------------------
    _minWidthScaled = sx(MIN_WIDTH);
    _minHeightScaled = sy(MIN_HEIGHT);
    _shrunkHeightScaled = sy(SHRUNK_HEIGHT);
    _defaultColumnWidthFindScaled = sx(DEFAULT_COLUMN_WIDTH_FIND);
    _defaultColumnWidthReplaceScaled = sx(DEFAULT_COLUMN_WIDTH_REPLACE);
    _defaultColumnWidthCommentsScaled = sx(DEFAULT_COLUMN_WIDTH_COMMENTS);
    _defaultColumnWidthFindCountScaled = sx(DEFAULT_COLUMN_WIDTH_FIND_COUNT);
    _defaultColumnWidthReplaceCountScaled = sx(DEFAULT_COLUMN_WIDTH_REPLACE_COUNT);
    _minGeneralWidthScaled = sx(MIN_GENERAL_WIDTH);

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

    _useListEnabled = CFG.readBool(optSec(L"UseList"), L"UseList", true);
    _keepListVisible = CFG.readBool(optSec(L"KeepListVisible"), L"KeepListVisible", false);
    _listDimIntensity = CFG.readInt(optSec(L"DimIntensity"), L"DimIntensity", 50);
    _tabMaxLength = std::clamp(CFG.readInt(optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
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
    int width = (savedWidth < _minWidthScaled) ? _minWidthScaled : savedWidth;

    _useListOnHeight = CFG.readInt(L"Window", L"Height", sy(INIT_HEIGHT));
    // When scaling changed, the config value is at the old scale - rescale it
    if (ratio != 1.0f) {
        _useListOnHeight = static_cast<int>(_useListOnHeight * ratio);
    }
    if (_useListOnHeight < _minHeightScaled) _useListOnHeight = _minHeightScaled;

    int height = (_useListEnabled || _keepListVisible) ? _useListOnHeight : _shrunkHeightScaled;

    // Center over Notepad++ on first run (when no position saved in INI)
    if (savedLeft == CENTER_ON_NPP || savedTop == CENTER_ON_NPP) {
        RECT rcNpp;
        if (::GetWindowRect(g_nppData._nppHandle, &rcNpp)) {
            int nppW = rcNpp.right - rcNpp.left;
            int nppH = rcNpp.bottom - rcNpp.top;
            _windowRect.left = rcNpp.left + (nppW - width) / 2;
            _windowRect.top = rcNpp.top + (nppH - height) / 2;
        }
        else {
            // Fallback if GetWindowRect fails
            _windowRect.left = 100;
            _windowRect.top = 100;
        }
    }
    else {
        _windowRect.left = savedLeft;
        _windowRect.top = savedTop;
    }

    _windowRect.right = _windowRect.left + width;
    _windowRect.bottom = _windowRect.top + height;

    // Per-tab column state (widths, visibility, locks, order) is no
    // longer read from the legacy [ListColumns] section. It lives in
    // each tab's TabState and gets pushed into globals via
    // restoreStateFromTab when a tab is activated. Reading these here
    // would clobber the active tab's state on every Settings Apply.

    _foregroundTransparency = readTransparency(L"ForegroundTransparency", DEFAULT_FOREGROUND_TRANSPARENCY);
    _backgroundTransparency = readTransparency(L"BackgroundTransparency", DEFAULT_BACKGROUND_TRANSPARENCY);

    _tooltipsEnabled = CFG.readBool(optSec(L"Tooltips"), L"Tooltips", true);
    _isHoverTextEnabled = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);

    _resultDockPerEntryColorsEnabled = CFG.readBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    _useListColorsForMarking = CFG.readBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    _pickupSelection = CFG.readBool(optSec(L"PickupSelection"), L"PickupSelection", true);
    _autoEscapeForFindInput = CFG.readBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);
    ResultDock::setPerEntryColorsEnabled(_resultDockPerEntryColorsEnabled);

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
            ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
            SendMessage(_replaceListView, WM_SETREDRAW, TRUE, 0);
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }

        // The LVS_EX_INFOTIP toggle is handled in applyConfigSettingsOnly
        // with a diff-check; replicating it unconditionally here would
        // touch the ListView style on every Settings-Close.

        updateHeaderSelection();
    }

    if (_hSelf)
        setWindowTransparency(_hSelf, _foregroundTransparency);
}

const wchar_t* MultiReplace::optSec(const std::wstring& key)
{
    static const std::unordered_map<std::wstring, const wchar_t*> SECTION_OF = {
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
    auto it = SECTION_OF.find(key);
    return it != SECTION_OF.end() ? it->second : L"Options";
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
static const wchar_t GENERAL_INI_SECTION[] = L"General";
static const wchar_t GENERAL_INI_KEY_REOPEN_ON_STARTUP[] = L"ReopenOnStartup";
static const wchar_t GENERAL_INI_KEY_PANEL_WAS_VISIBLE[] = L"PanelWasVisible";

void MultiReplace::migrateLegacyStartupKeys()
{
    // Rename [General]/RestoreOnStartup -> ReopenOnStartup, preserving the
    // value. Guard avoids clobbering a value the new key may already hold.
    const wchar_t LEGACY_REOPEN_KEY[] = L"RestoreOnStartup";

    const bool hasLegacy = !CFG.readString(
        GENERAL_INI_SECTION, LEGACY_REOPEN_KEY, L"").empty();
    const bool hasCurrent = !CFG.readString(
        GENERAL_INI_SECTION, GENERAL_INI_KEY_REOPEN_ON_STARTUP, L"").empty();

    if (hasLegacy && !hasCurrent) {
        const bool val = CFG.readBool(
            GENERAL_INI_SECTION, LEGACY_REOPEN_KEY, false);
        CFG.writeBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_REOPEN_ON_STARTUP, val);
    }
    CFG.eraseKey(GENERAL_INI_SECTION, LEGACY_REOPEN_KEY);
}

void MultiReplace::migrateOptionsLayout()
{
    // One-shot: split the historic catch-all [Options] section into
    // function-based sections. Runs only while the INI still carries the
    // old schema (IniSchemaVersion < 2). save() then writes the new layout,
    // so this is a no-op on every subsequent start.
    const wchar_t SCHEMA_KEY[] = L"IniSchemaVersion";
    const int schema = CFG.readInt(GENERAL_INI_SECTION, SCHEMA_KEY, 1);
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

    CFG.writeInt(GENERAL_INI_SECTION, SCHEMA_KEY, 2);
}

void MultiReplace::loadConfigOnce()
{
    const auto settingsPath = configFilePath();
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
    if (_useListEnabled) {
        _useListOnHeight = height;
    }
    CFG.writeInt(L"Window", L"Height", _useListOnHeight);

    // ScaleFactor: truncate to 1 decimal place like original code
    std::wstring scaleStr = std::to_wstring(_dpiMgr->getCustomScaleFactor());
    size_t dotPos = scaleStr.find(L'.');
    if (dotPos != std::wstring::npos && dotPos + 2 < scaleStr.length()) {
        scaleStr = scaleStr.substr(0, dotPos + 2);
    }
    CFG.writeString(L"Window", L"ScaleFactor", scaleStr);

    CFG.writeInt(L"Window", L"ForegroundTransparency", _foregroundTransparency);
    CFG.writeInt(L"Window", L"BackgroundTransparency", _backgroundTransparency);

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
    CFG.writeBool(optSec(L"UseList"), L"UseList", _useListEnabled);

    // Config-managed Options
    CFG.writeBool(optSec(L"Tooltips"), L"Tooltips", _tooltipsEnabled);
    CFG.writeBool(optSec(L"HighlightMatch"), L"HighlightMatch", _highlightMatchEnabled);
    CFG.writeBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", _flowTabsIntroDontShowEnabled);
    CFG.writeBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", _flowTabsNumericAlignEnabled);
    CFG.writeBool(optSec(L"MuteSounds"), L"MuteSounds", _muteSounds);
    CFG.writeBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", _doubleClickEditsEnabled);
    CFG.writeBool(optSec(L"HoverText"), L"HoverText", _isHoverTextEnabled);
    CFG.writeInt(optSec(L"EditFieldSize"), L"EditFieldSize", _editFieldSize);
    CFG.writeBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", _stayAfterReplaceEnabled);
    CFG.writeBool(optSec(L"AllFromCursor"), L"AllFromCursor", _allFromCursorEnabled);
    CFG.writeBool(optSec(L"GroupResults"), L"GroupResults", _groupResultsEnabled);
    CFG.writeBool(optSec(L"KeepListVisible"), L"KeepListVisible", _keepListVisible);
    CFG.writeBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", _newEntriesAtTop);
    CFG.writeBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", _scrollToNewEntries);
    CFG.writeInt(optSec(L"DimIntensity"), L"DimIntensity", _listDimIntensity);
    CFG.writeInt(optSec(L"TabMaxLength"), L"TabMaxLength", _tabMaxLength);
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
    CFG.writeInt(L"Scope", L"HeaderLines", static_cast<int>(_csvHeaderLinesCount));

    // Persist the current filter edit field into the active mode's member variable
    const bool savingDocsMode = (_isReplaceAllInDocs || _isFindAllInDocs);
    if (savingDocsMode)
        _docsFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);
    else
        _filesFilter = getTextFromDialogItem(_hSelf, IDC_FILTER_EDIT);

    // Replace in Files - only settings-dialog keys remain global
    CFG.writeBool(L"ReplaceInFiles", L"LimitFileSize", _limitFileSizeEnabled);
    CFG.writeInt(L"ReplaceInFiles", L"MaxFileSizeMB", static_cast<int>(_maxFileSizeMB));
    CFG.writeBool(L"ReplaceInFiles", L"SkipBinaryFiles", _skipBinaryFilesEnabled);
    CFG.writeBool(L"ReplaceInFiles", L"SearchOpenDocs", _searchOpenDocsEnabled);

    // INI only; "auto" is written too, so the switch can be found
    CFG.writeString(L"ReplaceInFiles", L"LoadThreads", (_loadThreads < 0) ? L"auto" : std::to_wstring(_loadThreads));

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
    int itemsToSave = std::min(static_cast<int>(count), _maxHistoryItems);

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
    if (_tooltipsEnabled != newTooltips) {
        _tooltipsEnabled = newTooltips;
        onTooltipsToggled(_tooltipsEnabled);
    }

    // Boolean Options
    _muteSounds = CFG.readBool(optSec(L"MuteSounds"), L"MuteSounds", false);
    _doubleClickEditsEnabled = CFG.readBool(optSec(L"DoubleClickEdits"), L"DoubleClickEdits", true);
    _highlightMatchEnabled = CFG.readBool(optSec(L"HighlightMatch"), L"HighlightMatch", true);
    _newEntriesAtTop = CFG.readBool(optSec(L"NewEntriesAtTop"), L"NewEntriesAtTop", false);
    _scrollToNewEntries = CFG.readBool(optSec(L"ScrollToNewEntries"), L"ScrollToNewEntries", true);
    _stayAfterReplaceEnabled = CFG.readBool(optSec(L"StayAfterReplace"), L"StayAfterReplace", false);
    _allFromCursorEnabled = CFG.readBool(optSec(L"AllFromCursor"), L"AllFromCursor", false);
    _groupResultsEnabled = CFG.readBool(optSec(L"GroupResults"), L"GroupResults", false);
    _flowTabsIntroDontShowEnabled = CFG.readBool(optSec(L"FlowTabsIntroDontShow"), L"FlowTabsIntroDontShow", false);
    _flowTabsNumericAlignEnabled = CFG.readBool(optSec(L"FlowTabsNumericAlign"), L"FlowTabsNumericAlign", true);
    _luaSafeModeEnabled = CFG.readBool(L"Lua", L"SafeMode", false);
    _formulaErrorDialogEnabled = CFG.readBool(L"Engines", L"ShowErrorDialogs", true);
    _limitFileSizeEnabled = CFG.readBool(L"ReplaceInFiles", L"LimitFileSize", false);
    _maxFileSizeMB = CFG.readInt(L"ReplaceInFiles", L"MaxFileSizeMB", 100);
    _skipBinaryFilesEnabled = CFG.readBool(L"ReplaceInFiles", L"SkipBinaryFiles", true);
    _searchOpenDocsEnabled = CFG.readBool(L"ReplaceInFiles", L"SearchOpenDocs", true);
    _pickupSelection = CFG.readBool(optSec(L"PickupSelection"), L"PickupSelection", true);
    _autoEscapeForFindInput = CFG.readBool(optSec(L"AutoEscapeForFindInput"), L"AutoEscapeForFindInput", false);

    // Library Mode: keep list visible
    setKeepListVisible(CFG.readBool(optSec(L"KeepListVisible"), L"KeepListVisible", false));

    // Dim intensity (0..100). A value change only affects the next
    // repaint of the dimmed list; no explicit refresh is needed here.
    int newDimIntensity = CFG.readInt(optSec(L"DimIntensity"), L"DimIntensity", 50);
    if (_listDimIntensity != newDimIntensity) {
        _listDimIntensity = newDimIntensity;
        // Repaint if the list is currently dimmed so the change is
        // visible immediately; otherwise it will naturally pick up
        // the new value at the next dim event.
        if (_replaceListView && (_altBypassActive || (!_useListEnabled && _keepListVisible))) {
            InvalidateRect(_replaceListView, nullptr, TRUE);
        }
    }

    _resultDockPerEntryColorsEnabled = CFG.readBool(optSec(L"ResultDockPerEntryColors"), L"ResultDockPerEntryColors", true);
    _useListColorsForMarking = CFG.readBool(optSec(L"UseListColorsForMarking"), L"UseListColorsForMarking", true);
    ResultDock::setPerEntryColorsEnabled(_resultDockPerEntryColorsEnabled);

    // Hover Text
    bool newHover = CFG.readBool(optSec(L"HoverText"), L"HoverText", true);
    if (_isHoverTextEnabled != newHover) {
        _isHoverTextEnabled = newHover;
        if (_replaceListView) {
            DWORD ex = ListView_GetExtendedListViewStyle(_replaceListView);
            if (_isHoverTextEnabled) ex |= LVS_EX_INFOTIP; else ex &= ~LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(_replaceListView, ex);
        }
    }

    // Integer Options
    _editFieldSize = CFG.readInt(optSec(L"EditFieldSize"), L"EditFieldSize", 5);
    _editFieldSize = std::clamp(_editFieldSize, MIN_EDIT_FIELD_SIZE, MAX_EDIT_FIELD_SIZE);

    // Tab label length. On change, rebuild the tab strip so existing
    // labels pick up the new truncation immediately.
    int newTabMaxLength = std::clamp(CFG.readInt(optSec(L"TabMaxLength"), L"TabMaxLength", 15), 4, 60);
    if (_tabMaxLength != newTabMaxLength) {
        _tabMaxLength = newTabMaxLength;
        rebuildTabControl();
    }

    _csvHeaderLinesCount = CFG.readInt(L"Scope", L"HeaderLines", 1);

    // Column visibility used to live in [ListColumns] globals. It is
    // now per-tab and maintained via restoreStateFromTab on tab
    // switch. Reading [ListColumns] here would reset the active tab's
    // column visibility whenever the user clicks Apply in the config
    // dialog, so the block is intentionally gone.

    // Transparency
    _foregroundTransparency = readTransparency(L"ForegroundTransparency", DEFAULT_FOREGROUND_TRANSPARENCY);
    _backgroundTransparency = readTransparency(L"BackgroundTransparency", DEFAULT_BACKGROUND_TRANSPARENCY);
    if (_hSelf) setWindowTransparency(_hSelf, _foregroundTransparency);

    updateUseListState(false);

    // Sync toolbar icon button and tab row visibility with list state
    {
        const bool listShown = _useListEnabled || _keepListVisible;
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

void MultiReplace::signalShutdown() {
    // Called on NPPN_SHUTDOWN: capture whether the panel was open so the
    // next session can auto-reopen it (guarded by ReopenOnStartup). Panel
    // open: WM_DESTROY + saveSettings() persist the cache. Panel closed:
    // save explicitly - and forceReload the INI first, because the cache
    // is a startup snapshot and would clobber direct INI edits the user
    // made during this session; the reload pulls those in before
    // PanelWasVisible is updated and saved.
    // Notepad++ closed while minimized: the panel is hidden with it and still counts as open
    const bool panelVisible = _instance && (IsWindowVisible(_instance->_hSelf) || _instance->_hiddenWithOwner);

    if (panelVisible) {
        CFG.writeBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_PANEL_WAS_VISIBLE, true);
    }
    else {
        const auto settingsPath = configFilePath();
        CFG.forceReload(settingsPath);
        // forceReload pulls the on-disk INI back into the cache, which
        // also revives dead legacy entries. Once the workspace is on the
        // V6 layout (snapshots dir exists, migration long done) those are
        // pure leftovers - drop them so the panel-closed save stays clean.
        if (_instance && snapshotsDirExists())
            _instance->dropLegacyConfigEntries();
        CFG.writeBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_PANEL_WAS_VISIBLE, false);
        CFG.save(settingsPath);
    }

    if (_instance) {
        _instance->_isShuttingDown = true;
        if (_instance->_run) _instance->_run->cancelRequested = true; // Also trigger the cancel flag
    }
}

bool MultiReplace::shouldReopenPanelOnStartup() {
    // Called from beNotified on NPPN_READY. Auto-reopen only when
    // both flags are set: the user opted in, and the panel was open
    // at the last shutdown.
    if (!CFG.readBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_REOPEN_ON_STARTUP, false))
        return false;
    return CFG.readBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_PANEL_WAS_VISIBLE, false);
}

bool MultiReplace::isReopenOnStartupEnabled() {
    // Menu-checkmark query. Works before and after the panel exists.
    return CFG.readBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_REOPEN_ON_STARTUP, false);
}

void MultiReplace::toggleReopenOnStartup() {
    // Menu handler. Toggles the preference and persists the cache
    // immediately so the setting survives even when the user does
    // not open the panel afterwards (in which case WM_DESTROY would
    // not fire and saveSettings() would never run).
    const bool newValue = !isReopenOnStartupEnabled();
    CFG.writeBool(GENERAL_INI_SECTION, GENERAL_INI_KEY_REOPEN_ON_STARTUP, newValue);

    const auto settingsPath = configFilePath();
    CFG.save(settingsPath);
}
