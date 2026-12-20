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

// Tab state: what a list tab keeps and where (capture and restore of the
// panel state, the tabs in the INI, the snapshot files, migration of the
// single list of version 5). Split out of MultiReplacePanel.cpp; these
// remain MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include <windows.h>
#include <commctrl.h>
#include <cstdint>
#include <cwchar>
#include <filesystem>
#include <memory>
#include <sstream>
#include <string>
#include <system_error>
#include <unordered_set>
#include <utility>
#include <vector>

// Snapshot directory holds per-tab .mrtab caches.
std::wstring MultiReplace::getSnapshotsDir()
{
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0';
    return std::wstring(configDir) + L"\\MultiReplace.tabs";
}

// [v5-legacy] Full path to the pre-v6 list file (V5 auto-saved its working list here).
std::wstring MultiReplace::getLegacyListPath()
{
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
    configDir[MAX_PATH - 1] = '\0';
    return std::wstring(configDir) + L"\\MultiReplaceList.ini";
}

void MultiReplace::migrateSnapshotsDir()
{
    // One-shot move from the legacy nested path "MultiReplace\snapshots"
    // to the flat "MultiReplace.tabs". Runs silently; failure leaves the
    // old files untouched so nothing can be lost.
    wchar_t configDir[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETPLUGINSCONFIGDIR, MAX_PATH, reinterpret_cast<LPARAM>(configDir));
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

void MultiReplace::ensurePrimaryTabExists()
{
    if (!_tabs.empty()) return;

    // Bootstrap path: no persisted tab to restore, so column-state
    // globals are still uninitialised. Seed them with plugin defaults
    // before captureStateIntoTab below copies them into the new tab.
    applyDefaultColumnState();

    auto tab = std::make_unique<TabState>();
    tab->id = _nextTabID++;

    // Fresh primary tab: pick up the user's preferred engine. This path
    // is only reached when there is no persisted tab to restore, so the
    // tab has no inherent engine yet.
    tab->engine = _defaultEngine;

    if (!_listFilePath.empty()) {
        std::filesystem::path p(_listFilePath);
        tab->name = p.stem().wstring();
        tab->filePath = _listFilePath;
    }
    else {
        tab->name = untitledTabName(1);
        tab->filePath.clear();
    }

    tab->data = _replaceListData;
    tab->originalHash = _originalListHash;
    // Legacy users may have had unsaved edits when they shut down; if
    // so, data hash will differ from the persisted _originalListHash.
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
    if (_columnIndices[ColumnID::FindCount] != -1)
        _findCountColumnWidth = ListView_GetColumnWidth(_replaceListView, _columnIndices[ColumnID::FindCount]);
    if (_columnIndices[ColumnID::ReplaceCount] != -1)
        _replaceCountColumnWidth = ListView_GetColumnWidth(_replaceListView, _columnIndices[ColumnID::ReplaceCount]);
    if (_columnIndices[ColumnID::Find] != -1)
        _findColumnWidth = ListView_GetColumnWidth(_replaceListView, _columnIndices[ColumnID::Find]);
    if (_columnIndices[ColumnID::Replace] != -1)
        _replaceColumnWidth = ListView_GetColumnWidth(_replaceListView, _columnIndices[ColumnID::Replace]);
    if (_columnIndices[ColumnID::Comments] != -1)
        _commentsColumnWidth = ListView_GetColumnWidth(_replaceListView, _columnIndices[ColumnID::Comments]);
}

void MultiReplace::captureStateIntoTab(TabState& tab)
{
    // List data
    tab.data = _replaceListData;
    tab.filePath = _listFilePath;
    tab.originalHash = _originalListHash;

    // Search options - read from UI controls
    tab.wholeWord = IsDlgButtonChecked(_hSelf, IDC_WHOLE_WORD_CHECKBOX) == BST_CHECKED;
    tab.matchCase = IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED;
    tab.formulaSupport = IsDlgButtonChecked(_hSelf, IDC_FORMULA_SUPPORT_CHECKBOX) == BST_CHECKED;
    tab.wrapAround = IsDlgButtonChecked(_hSelf, IDC_WRAP_AROUND_CHECKBOX) == BST_CHECKED;
    tab.listEnabled = _useListEnabled;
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
    const bool docsMode = (_isFindAllInDocs || _isReplaceAllInDocs);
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
    tab.findCountWidth = _findCountColumnWidth;
    tab.replaceCountWidth = _replaceCountColumnWidth;
    tab.findWidth = _findColumnWidth;
    tab.replaceWidth = _replaceColumnWidth;
    tab.commentsWidth = _commentsColumnWidth;
    tab.findCountVisible = _isFindCountVisible;
    tab.replaceCountVisible = _isReplaceCountVisible;
    tab.commentsVisible = _isCommentsColumnVisible;
    tab.timestampVisible = _isTimestampColumnVisible;
    tab.deleteButtonVisible = _isDeleteButtonVisible;
    tab.findLocked = _findColumnLockedEnabled;
    tab.replaceLocked = _replaceColumnLockedEnabled;
    tab.commentsLocked = _commentsColumnLockedEnabled;
    tab.columnOrder = _columnOrder;
    tab.columnSortOrder = _columnSortOrder;
    tab.unsortedOrder = _unsortedOrder;
}

void MultiReplace::restoreStateFromTab(const TabState& tab)
{
    // List data
    _replaceListData = tab.data;
    _listFilePath = tab.filePath;
    _originalListHash = tab.originalHash;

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
    if (_keepListVisible && _useListEnabled != tab.listEnabled) {
        _useListEnabled = tab.listEnabled;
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
    const bool docsMode = (_isFindAllInDocs || _isReplaceAllInDocs);
    setTextInDialogItem(_hSelf, IDC_FILTER_EDIT, docsMode ? _docsFilter : _filesFilter);
    setTextInDialogItem(_hSelf, IDC_DIR_EDIT, tab.directory);
    CheckDlgButton(_hSelf, IDC_SUBFOLDERS_CHECKBOX, tab.inSubfolders ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_HIDDENFILES_CHECKBOX, tab.inHiddenFolders ? BST_CHECKED : BST_UNCHECKED);
    CheckDlgButton(_hSelf, IDC_ALL_DOCS_CHECKBOX, tab.allDocuments ? BST_CHECKED : BST_UNCHECKED);
    updateFilterControlsState();

    // Column layout - push into globals; ListView rebuild happens in switchToTab
    _findCountColumnWidth = tab.findCountWidth;
    _replaceCountColumnWidth = tab.replaceCountWidth;
    _findColumnWidth = tab.findWidth;
    _replaceColumnWidth = tab.replaceWidth;
    _commentsColumnWidth = tab.commentsWidth;
    _isFindCountVisible = tab.findCountVisible;
    _isReplaceCountVisible = tab.replaceCountVisible;
    _isCommentsColumnVisible = tab.commentsVisible;
    _isTimestampColumnVisible = tab.timestampVisible;
    _isDeleteButtonVisible = tab.deleteButtonVisible;
    _findColumnLockedEnabled = tab.findLocked;
    _replaceColumnLockedEnabled = tab.replaceLocked;
    _commentsColumnLockedEnabled = tab.commentsLocked;
    _columnOrder = tab.columnOrder;
    _columnSortOrder = tab.columnSortOrder;
    _unsortedOrder = tab.unsortedOrder;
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
    _nextTabID = 0;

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
        tab->id = _nextTabID++;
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
            loadListFromFileSilent(tab->snapshotPath, tab->data);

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
                tab->originalHash = ListHash::fromINI(
                    CFG.readString(L"Tabs", prefix + L"_ListHash", L""), legacyHash, tab->data,
                    [&](std::vector<ReplaceItemData>& fileData) {
                        if (tab->filePath.empty()) return false;
                        try {
                            loadListFromFileSilent(tab->filePath, fileData, nullptr);
                            return true;
                        }
                        catch (const ListLoadException&) {
                            return false;   // left to the file check at startup
                        }
                    });
            }
            if (!haveBaseline && !tab->filePath.empty()) {
                try {
                    std::vector<ReplaceItemData> fileData;
                    loadListFromFileSilent(tab->filePath, fileData, nullptr);
                    tab->originalHash = ListHash::baselineOf(fileData);
                    haveBaseline = true;
                }
                catch (const ListLoadException&) {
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
        catch (const ListLoadException&) {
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
    // not coming from V5 have no such file - then _replaceListData stays
    // empty and the primary tab starts blank.
    const std::wstring legacyListPath = getLegacyListPath();
    std::error_code ec;
    if (std::filesystem::exists(legacyListPath, ec)) {
        // .ini resolves to the internal (Mr) dialect; bad file: stay blank.
        try { loadListFromFileSilent(legacyListPath, _replaceListData); }
        catch (const ListLoadException&) { _replaceListData.clear(); }
    }

    // [v5-legacy] The baseline V5 stored for this list, in the hash of that time
    _originalListHash = ListHash::rebase(CFG.readSizeT(L"File", L"OriginalListHash", 0), _replaceListData, nullptr);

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
                loadListFromFileSilent(_tabs[0]->filePath, fileData);
                if (_tabs[0]->data.empty())
                    _tabs[0]->data = fileData;
                _tabs[0]->originalHash = ListHash::baselineOf(fileData);
                _tabs[0]->isDirty = !_tabs[0]->originalHash.matches(_tabs[0]->data);
            }
            catch (const ListLoadException&) {}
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
        loadListFromFileSilent(tab.filePath, tempListFromFile, nullptr);

        if (!tab.originalHash.matches(tempListFromFile)) {
            std::wstring shortenedFilePath = getShortenedFilePath(tab.filePath, 500);
            std::wstring message = LM.get(L"msgbox_file_modified_prompt", { shortenedFilePath });

            int response = MessageBox(g_nppData._nppHandle, message.c_str(),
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
    catch (const ListLoadException&) {
        // File no longer accessible - silently clear reference, keep tab data.
        tab.filePath.clear();
        tab.originalHash = ListHash::baselineOf(tab.data);
        // The tab now has no external baseline to be dirty against,
        // so clear the flag through the centralized helper (also
        // refreshes the bullet indicator).
        clearTabDirty(tabIndex);
    }
}

// Reset per-tab column state (widths, visibility, locks, order) to
// DPI-scaled defaults. Used by bootstrap paths creating the primary tab.
void MultiReplace::applyDefaultColumnState()
{
    _findColumnWidth = _defaultColumnWidthFindScaled;
    _replaceColumnWidth = _defaultColumnWidthReplaceScaled;
    _commentsColumnWidth = _defaultColumnWidthCommentsScaled;
    _findCountColumnWidth = _defaultColumnWidthFindCountScaled;
    _replaceCountColumnWidth = _defaultColumnWidthReplaceCountScaled;

    _isFindCountVisible = false;
    _isReplaceCountVisible = false;
    _isCommentsColumnVisible = false;
    _isTimestampColumnVisible = false;
    _isDeleteButtonVisible = true;

    _findColumnLockedEnabled = true;
    _replaceColumnLockedEnabled = false;
    _commentsColumnLockedEnabled = true;

    _columnOrder.clear();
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
