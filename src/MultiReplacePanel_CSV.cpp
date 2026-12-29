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

// CSV: the column mode of the document (delimiters and column data, column
// highlighting, deleting and copying columns, sort, duplicates, Flow Tabs).
// Split out of MultiReplacePanel.cpp; these remain MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include "CSVLine.h"
#include "EditorPalette.h"
#include "LineOrder.h"
#include "menuCmdID.h"
#include "SciIndicators.h"
#include "StringUtils.h"
#include <windows.h>
#include <commctrl.h>
#include <algorithm>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <functional>
#include <numeric>
#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

#pragma region CSV

bool MultiReplace::confirmColumnDeletion() {
    // Attempt to parse columns and delimiters
    if (!parseColumnAndDelimiterData(binding(), readColumnInput())) {
        return false;  // Parsing failed, exit with false indicating no confirmation
    }

    // Now _columns.settings() should be populated with the parsed column data
    size_t columnCount = _columns.settings().columns.size();
    std::wstring confirmMessage = LM.get(L"msgbox_confirm_delete_columns", { std::to_wstring(columnCount) });

    // Display a message box with Yes/No options and a question mark icon
    int msgboxID = MessageBox(
        g_nppData._nppHandle,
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
    runCSVWithFlowTabs(CSVOp::DeleteColumns, [&]() -> bool {
        // Suppress modification notifications during bulk column deletion.
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);

        ScopedUndoAction undo(*this);

        const SIZE_T lineCount = _columns.lines().size();

        // Iterate over lines from last to first.
        for (SIZE_T i = lineCount; i-- > 0; ) {
            const LineInfo& lineInfo = _columns.lines()[i];
            const LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, i, 0);

            // A line before the last one keeps its line break
            const LRESULT contentEnd = (i < lineCount - 1)
                ? lineInfo.lineLength - getEOLLengthForLine(i)
                : lineInfo.lineLength;

            const CSVLine::ColumnDeletion deletion = CSVLine::columnDeletion(
                _columns.settings().columns, lineInfo.positions.size(),
                [&](size_t k) { return static_cast<size_t>(lineInfo.positions[k].offsetInLine); },
                _columns.settings().delimiterLength, static_cast<size_t>(contentEnd));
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
    if (deletedFieldsCount > 0) announceTextChange(_hScintilla);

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
    const bool hasAlignedPadding = _flowTabs.padded(view);

    // Helper to read [startPos, endPos) from Scintilla for one field, without padding
    auto readFieldText = [this, &view, hasAlignedPadding](LRESULT startPos, LRESULT endPos) -> std::string {
        std::string out;
        out.reserve((size_t)(endPos - startPos));

        if (hasAlignedPadding) {
            out = _flowTabs.withoutPadding(view, startPos, endPos);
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
    const size_t lineCount = _columns.lines().size();
    // Typed columns past the widest line would be skipped in every line
    const std::vector<int> columns = CSVLine::columnsWithin(_columns.settings().inputColumns, maxFieldCount(0, lineCount));

    // Walk each known CSV line
    for (size_t i = 0; i < lineCount; ++i) {
        const auto& lineInfo = _columns.lines()[i];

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
                        + static_cast<LRESULT>(_columns.settings().delimiterLength);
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
                lineText += _columns.settings().extendedDelimiter;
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
    settings.delimiter = _columns.settings().extendedDelimiter;
    settings.quote = _columns.settings().quoteChar.empty() ? '\0' : _columns.settings().quoteChar[0];
    settings.alignNumbers = _flowTabsNumericAlignEnabled;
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

    if (_flowTabs.aligned(view)) {
        {
            WaitCursor wait;
            ScopedRedrawLock redrawLock(_hScintilla);
            ColumnLayout::Unlogged noLog(_columns);
            _flowTabs.switchOff(view, &ranges);
        }
        afterFlowTabsChange(ranges, false, true);
        showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
        return;
    }

    if (indicatorFor(EditorIndicators::Kind::FlowTabs) < 0) {
        showStatusMessage(LM.get(L"status_no_free_indicator"), MessageStatus::Error);
        return;
    }

    if (!_flowTabsIntroDontShowEnabled) {
        bool dontShow = false;
        if (!showFlowTabsIntroDialog(dontShow))
            return; // user cancelled
        if (dontShow) {
            _flowTabsIntroDontShowEnabled = true;
        }
    }

    showStatusMessage(LM.get(L"status_tabs_aligning"), MessageStatus::Info);
    ColumnTabs::SwitchedOn result;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(_hScintilla);
        ColumnLayout::Unlogged noLog(_columns);
        result = _flowTabs.switchOn(view, flowTabsSettings(), &ranges);
    }

    switch (result) {
    case ColumnTabs::SwitchedOn::Padded:
    case ColumnTabs::SwitchedOn::StopsOnly:
        if (!_flowTabsAnnounced) {
            _flowTabsAnnounced = true;   // from the first alignment on, the views report deletions beforehand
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
        ::SendMessage(g_nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(pathBuf));
        const std::string path = Encoding::wstringToUTF8(pathBuf);
        ResultDock& dock = ResultDock::instance();
        if (dock.hasHitsForFile(path)) {
            std::vector<std::pair<Sci_Position, Sci_Position>> pairs;
            pairs.reserve(ranges.size());
            for (const ColumnTabs::Range& range : ranges)
                pairs.emplace_back(range.start, range.end);
            dock.adjustHitPositionsForFlowTab(path, pairs, added);
        }
    }
    if (rescan && _columns.settings().isValid()) {
        _columns.readAll(binding());
        if (_isColumnHighlighted)
            handleHighlightColumnsInDocument();
    }
    forceWrapRecalculation();

    // The same document in the other view gets the same tab stops
    const HWND other = (_hScintilla == g_nppData._scintillaMainHandle) ? g_nppData._scintillaSecondHandle : g_nppData._scintillaMainHandle;
    if (_hScintilla && other && ::IsWindowVisible(other)
        && ::SendMessage(other, SCI_GETDOCPOINTER, 0, 0) == ::SendMessage(_hScintilla, SCI_GETDOCPOINTER, 0, 0)) {
        ScopedRedrawLock redrawLock(other);
        _flowTabs.restoreStops(directSend(other));
    }
    syncFlowTabsState();
}

// The button shows whether the current document is aligned; documents once aligned are forgotten on close
void MultiReplace::syncFlowTabsState()
{
    if (!_hScintilla) return;
    const ColumnTabs::Send view = directSend(_hScintilla);
    const bool aligned = _flowTabs.aligned(view);
    if (aligned) {
        const auto bufferID = static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
        _flowTabsDocs[bufferID] = view(SCI_GETDOCPOINTER, 0, 0);
    }
    if (HWND h = ::GetDlgItem(_hSelf, IDC_COLUMN_GRIDTABS_BUTTON))
        ::SetWindowText(h, symbol(aligned ? PanelSymbol::UnalignColumns : PanelSymbol::AlignColumns).text);
}

// Markers undo or redo reached, in order: the padding follows each step
void MultiReplace::flushFlowTabsReplays()
{
    std::vector<FlowTabsReplay> replays;
    replays.swap(_flowTabsReplays);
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
            ColumnLayout::Unlogged noLog(_columns);
            result = _flowTabs.replay(directSend(view), replay.token, replay.undo, &ranges);
        }
        if (result == ColumnTabs::Replayed::NotOurs) continue;
        if (view == _hScintilla)
            afterFlowTabsChange(ranges, result == ColumnTabs::Replayed::Padded, true);
        // The undo history emptied here is no reload: the CSV view of the document stays
        if (result == ColumnTabs::Replayed::Reset && view == _hScintilla && replay.document == _csvDocument)
            _csvDocs.seen(_csvBuffer, csvSnapshot());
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
    if (!_hScintilla || !_flowTabs.aligned(directSend(_hScintilla)))
        return body ? body() : true;

    const HWND hSci = _hScintilla;
    const ColumnTabs::Send view = directSend(hSci);
    const std::intptr_t document = view(SCI_GETDOCPOINTER, 0, 0);
    view(SCI_ADDREFDOCUMENT, 0, document);   // closed meanwhile, its address must not go to the next one opened
    // A run may end in another document: that one is not aligned
    const auto endsInDocument = [&] {
        if (_isShuttingDown) return false;   // Notepad++ closed while the run waited, the view is gone
        pointerToScintilla();
        const bool shown = _hScintilla == hSci && view(SCI_GETDOCPOINTER, 0, 0) == document;
        view(SCI_RELEASEDOCUMENT, 0, document);
        return shown;
    };

    if (!_flowTabs.padded(view)) {
        const bool ok = body ? body() : true;
        if (endsInDocument()) _flowTabs.refreshStops(view);
        return ok;
    }

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ColumnLayout::Unlogged noLog(_columns);
        _flowTabs.switchOff(view, &ranges);
    }
    afterFlowTabsChange(ranges, false, true);

    const bool ok = body ? body() : true;
    if (!endsInDocument()) return ok;

    ranges.clear();
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(hSci);
        ColumnLayout::Unlogged noLog(_columns);
        _flowTabs.realign(view, flowTabsSettings(), &ranges);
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
    if (!parseColumnAndDelimiterData(binding(), readColumnInput())) {
        showStatusMessage(LM.get(L"status_invalid_column_or_delimiter"), MessageStatus::Error);
        return;
    }

    // Get Match Case setting from panel and store it
    _duplicateMatchCase = (IsDlgButtonChecked(_hSelf, IDC_MATCH_CASE_CHECKBOX) == BST_CHECKED);

    // Store scan criteria for validation rescan before delete
    _duplicateScanColumns = _columns.settings().columns;
    _duplicateScanDelimiter = _columns.settings().extendedDelimiter;

    // Bookmarks follow the setting at scan time
    const bool bookmarks = getSettings().duplicateBookmarksEnabled;

    // Perform the scan (this reads the lines anew)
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
    _columns.readAll(binding());

    // The empty last line a final line break leaves is no row
    const size_t lineCount = csvRowsEnd();
    if (lineCount <= _csvHeaderLinesCount) {
        showStatusMessage(LM.get(L"status_no_data_for_duplicates"), MessageStatus::Info);
        return false;
    }

    // Extract column data for comparison (reuse existing infrastructure)
    std::vector<CombinedColumns> columnData = extractColumnData(_csvHeaderLinesCount, lineCount);

    // Build comparison keys and find duplicates in single pass
    // Track count per key to identify groups
    std::unordered_map<std::string, std::pair<size_t, size_t>> keyInfo;  // key -> (firstLine, count)
    _markedDuplicateLines.clear();
    _markedDuplicateLines.reserve(lineCount / 4);

    const char KEY_SEP = '\x01';

    for (size_t dataIdx = 0; dataIdx < columnData.size(); ++dataIdx) {
        const size_t lineIdx = dataIdx + _csvHeaderLinesCount;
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
                key += StringUtils::toLowerUTF8(row.columns[colIdx].text);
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
            g_nppData._nppHandle,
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

    // Save the current settings (user may have changed UI settings)
    const ColumnDelimiterData savedSettings = _columns.settings();

    // Use stored scan criteria (from original scan)
    // Note: _duplicateMatchCase already contains the original Match Case setting
    ColumnDelimiterData scanSettings = savedSettings;
    scanSettings.columns = _duplicateScanColumns;
    scanSettings.extendedDelimiter = _duplicateScanDelimiter;
    scanSettings.delimiterLength = _duplicateScanDelimiter.length();
    scanSettings.inputColumns.assign(_duplicateScanColumns.begin(), _duplicateScanColumns.end());
    _columns.setSettings(std::move(scanSettings));

    // Rescan delimiter positions with stored delimiter
    _columns.readAll(binding());

    // Rescan duplicates with stored criteria
    _markedDuplicateLines.clear();
    bool foundDuplicates = scanForDuplicates();

    // Restore the original settings
    _columns.setSettings(savedSettings);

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

    const int indicID = indicatorFor(EditorIndicators::Kind::Duplicates);
    if (indicID < 0) {
        showStatusMessage(LM.get(L"status_no_free_indicator"), MessageStatus::Error);
        return;
    }

    int markerID = resolveBookmarkMarkerID();

    // If bookmarks enabled: clear ALL bookmarks first, then set new ones on duplicates
    if (bookmarks) {
        send(SCI_MARKERDELETEALL, markerID, 0);
        _csvDocs.replacedBookmarks(static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)));
    }

    // Apply visual indicators and bookmarks; each fill reaches all plugins, which may change the current indicator
    const SciIndicators::Send doc = docSend();
    const SciIndicators::KeepCurrent keep(doc);
    for (size_t lineIdx : _markedDuplicateLines) {
        LRESULT lineStart = send(SCI_POSITIONFROMLINE, lineIdx, 0);
        LRESULT lineEnd = send(SCI_GETLINEENDPOSITION, lineIdx, 0);
        LRESULT lineLen = lineEnd - lineStart;

        if (lineLen > 0) {
            send(SCI_SETINDICATORCURRENT, indicID, 0);
            send(SCI_SETINDICATORVALUE, 1, 0);
            send(SCI_INDICATORFILLRANGE, lineStart, lineLen);
        }

        // Add bookmark if enabled
        if (bookmarks) {
            send(SCI_MARKERADD, static_cast<uptr_t>(lineIdx), static_cast<sptr_t>(markerID));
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
    const auto bufferID = static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));
    if (_csvDocs.takeReplacedBookmarks(bufferID)) {
        send(SCI_MARKERDELETEALL, resolveBookmarkMarkerID(), 0);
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
    tdc.hwndParent = g_nppData._nppHandle;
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
    runCSVWithFlowTabs(CSVOp::DeleteColumns, [&]() -> bool {
        // Suppress modification notifications during bulk line deletion.
        const LRESULT savedEventMask = send(SCI_GETMODEVENTMASK, 0, 0);
        send(SCI_SETMODEVENTMASK, 0, 0);

        // A document shown in both views still reports the deletions through the other view: the order follows them here only
        const bool tracking = _isSortedColumn;
        ScopedFlag noTracking(_isSortedColumn, false);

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

            if (tracking) LineOrder::deleted(_originalLineOrder, lineIdx, 1);
        }

        send(SCI_SETMODEVENTMASK, savedEventMask, 0);
        return true;
        });
    announceTextChange(_hScintilla);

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
    if (!_flowTabs.aligned(view)) return;

    std::vector<ColumnTabs::Range> ranges;
    {
        WaitCursor wait;
        ScopedRedrawLock redrawLock(_hScintilla);
        ColumnLayout::Unlogged noLog(_columns);
        _flowTabs.switchOff(view, &ranges);
    }
    afterFlowTabsChange(ranges, false, false);
    showStatusMessage(LM.get(L"status_tabs_removed"), MessageStatus::Info);
}

bool MultiReplace::runCSVWithFlowTabs(CSVOp op, const std::function<bool()>& body)
{
    if (_columns.lines().empty())
        _columns.readAll(binding());

    // Text-changing operations work on the text without padding
    const bool modifiesText =
        (op == CSVOp::Sort) || (op == CSVOp::DeleteColumns);
    const bool ok = modifiesText ? withFlowTabsLifted(body) : (body ? body() : true);

    _columns.readAll(binding());

    // Re-apply column highlighting after bulk CSV operation (sort, delete, etc.)
    // Indicators are destroyed by text modifications; delimiter positions were
    // already rescanned above.
    if (_isColumnHighlighted) {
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
    auto putWord = [&](WORD v) { *reinterpret_cast<WORD*>(p) = v; p += sizeof(WORD); };
    auto putString = [&](const std::wstring& s) {
        const size_t n = (s.size() + 1) * sizeof(wchar_t);
        memcpy(p, s.c_str(), n);
        p += n;
        };
    auto alignToDword = [&]() {                 // correct DWORD align on x86/x64
        uintptr_t a = reinterpret_cast<uintptr_t>(p);
        a = (a + 3) & ~(uintptr_t)3;
        p = reinterpret_cast<BYTE*>(a);
        };

    // Menu=0, Class=0, Title
    putWord(0); putWord(0); putString(title.empty() ? L"" : title);
    // DS_SETFONT (point size + face name)
    putWord(9); putString(L"Segoe UI");

    // Item 1: STATIC (multiline body)
    alignToDword(); auto* it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | SS_LEFT | SS_NOPREFIX;
    it->dwExtendedStyle = 0;
    it->x = Mx; it->y = My; it->cx = Tw; it->cy = Th; it->id = 1001;
    p += sizeof(DLGITEMTEMPLATE);
    putWord(0xFFFF); putWord(0x0082); // STATIC class
    putString(body);
    putWord(0); // no creation data

    // Item 2: CHECKBOX
    alignToDword(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_AUTOCHECKBOX;
    it->dwExtendedStyle = 0;
    it->x = Mx; it->y = My + Th + 4; it->cx = Tw - 2; it->cy = Ch; it->id = 1002;
    p += sizeof(DLGITEMTEMPLATE);
    putWord(0xFFFF); putWord(0x0080); // BUTTON class
    putString(chkLabel.empty() ? L"" : chkLabel);
    putWord(0);

    // Buttons (right aligned)
    const short By = H - My - Bh, BxC = W - Mx - Bw, BxO = BxC - Bw - Bp;

    // Item 3: OK
    alignToDword(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_DEFPUSHBUTTON;
    it->dwExtendedStyle = 0;
    it->x = BxO; it->y = By; it->cx = Bw; it->cy = Bh; it->id = IDOK;
    p += sizeof(DLGITEMTEMPLATE);
    putWord(0xFFFF); putWord(0x0080); // BUTTON
    putString(okTxt);
    putWord(0);

    // Item 4: Cancel
    alignToDword(); it = reinterpret_cast<DLGITEMTEMPLATE*>(p);
    it->style = WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON;
    it->dwExtendedStyle = 0;
    it->x = BxC; it->y = By; it->cx = Bw; it->cy = Bh; it->id = IDCANCEL;
    p += sizeof(DLGITEMTEMPLATE);
    putWord(0xFFFF); putWord(0x0080); // BUTTON
    putString(cancelTxt);
    putWord(0);

    struct Payload { bool* pDont; } payload{ const_cast<bool*>(&dontShowFlag) };

    auto introDlgProc = [](HWND h, UINT m, WPARAM w, LPARAM l) -> INT_PTR {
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

    const INT_PTR rc = ::DialogBoxIndirectParamW(_hInst, dlg, _hSelf, (DLGPROC)introDlgProc, (LPARAM)&payload);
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
    const std::vector<int> columns = CSVLine::columnsWithin(_columns.settings().inputColumns, maxFieldCount(startLine, endLine));
    const size_t numColumns = columns.size();
    std::vector<char> lineBuffer;

    for (SIZE_T i = startLine; i < endLine; ++i) {
        const size_t lineIdx = i - startLine;
        const auto& lineInfo = _columns.lines()[i];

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
                    + _columns.settings().delimiterLength;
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
    for (SIZE_T i = startLine; i < endLine && i < _columns.lines().size(); ++i) {
        most = (std::max)(most, _columns.lines()[i].positions.size() + 1);
    }
    return most;
}

// The rows end before the empty last line a final line break leaves
size_t MultiReplace::csvRowsEnd() const
{
    const size_t lineCount = _columns.lines().size();
    return (lineCount > _csvHeaderLinesCount + 1 && _columns.lines().back().lineLength == 0) ? lineCount - 1 : lineCount;
}

void MultiReplace::sortRowsByColumn(SortDirection sortDirection)
{
    // Validate CSV delimiter config
    if (!_columns.settings().isValid()) {
        showStatusMessage(LM.get(L"status_invalid_column_or_delimiter"), MessageStatus::Error);
        return;
    }

    // Run under the ETabs layer (handles PAD remove/reinsert or VIS re-apply)
    runCSVWithFlowTabs(CSVOp::Sort, [&]() -> bool {
        ScopedUndoAction undo(*this);

        const size_t lineCount = _columns.lines().size();
        if (lineCount <= _csvHeaderLinesCount) {
            return true; // Nothing to sort
        }

        // Build initial order
        std::vector<size_t> tempOrder(lineCount);
        std::iota(tempOrder.begin(), tempOrder.end(), 0);

        // Extract columns after headers (detectNumericColumns is called inside)
        std::vector<CombinedColumns> combinedData =
            extractColumnData(_csvHeaderLinesCount, lineCount);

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
        std::stable_sort(tempOrder.begin() + _csvHeaderLinesCount, tempOrder.begin() + sortEnd,
            [&](size_t a, size_t b) {
                const size_t ia = a - _csvHeaderLinesCount;
                const size_t ib = b - _csvHeaderLinesCount;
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
        LineOrder::moved(_originalLineOrder, tempOrder);

        // Apply new order in editor; from now on inserted and deleted lines are followed
        reorderLinesInScintilla(tempOrder);
        _isSortedColumn = true;

        return true;
        });
}

void MultiReplace::reorderLinesInScintilla(const std::vector<size_t>& sortedIndex) {
    const std::string lineBreak = getEOLStyle();
    const size_t lineCount = sortedIndex.size();

    // Written anew as a whole: the column data is read again afterwards and the caller sets the original order
    ColumnLayout::Unlogged noLog(_columns);
    ScopedFlag noTracking(_isSortedColumn, false);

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

void MultiReplace::updateSortButtonSymbols() {
    HWND hwndAscButton = GetDlgItem(_hSelf, IDC_COLUMN_SORT_ASC_BUTTON);
    HWND hwndDescButton = GetDlgItem(_hSelf, IDC_COLUMN_SORT_DESC_BUTTON);

    switch (_currentSortState) {
    case SortDirection::Unsorted:
        SetWindowText(hwndAscButton, SYMBOL_SORT_ASC);
        SetWindowText(hwndDescButton, SYMBOL_SORT_DESC);
        break;
    case SortDirection::Ascending:
        SetWindowText(hwndAscButton, symbol(PanelSymbol::SortAscUnsorted).text);
        SetWindowText(hwndDescButton, SYMBOL_SORT_DESC);
        break;
    case SortDirection::Descending:
        SetWindowText(hwndAscButton, SYMBOL_SORT_ASC);
        SetWindowText(hwndDescButton, symbol(PanelSymbol::SortDescUnsorted).text);
        break;
    }
}

void MultiReplace::handleSortStateAndSort(SortDirection direction) {

    if (!validateDelimiterData()) {
        return;
    }

    // Lines added or removed past the change notifications (Replace All): the original order no longer fits
    if (_isSortedColumn && _originalLineOrder.size() != static_cast<size_t>(send(SCI_GETLINECOUNT, 0, 0))) {
        endSortState();
        showStatusMessage(LM.get(L"status_sort_order_lost"), MessageStatus::Error);
        return;
    }

    // Snapshot view state once for this sort/unsort toggle
    const ViewState vs = saveViewState();

    if ((direction == SortDirection::Ascending && _currentSortState == SortDirection::Ascending) ||
        (direction == SortDirection::Descending && _currentSortState == SortDirection::Descending)) {
        _isSortedColumn = false; //Disable logging of changes
        if (!_originalLineOrder.empty()) {
            runCSVWithFlowTabs(CSVOp::Sort, [&]() -> bool {
                ScopedUndoAction undo(*this);
                return restoreOriginalLineOrder(_originalLineOrder);
                });
        }
        _currentSortState = SortDirection::Unsorted;
        _originalLineOrder.clear();
    }
    else {
        _currentSortState = (direction == SortDirection::Ascending) ? SortDirection::Ascending : SortDirection::Descending;
        if (_columns.settings().isValid()) {
            sortRowsByColumn(direction);
        }
    }
    // Restore view state so the viewport stays on the same top line
    restoreViewStateExact(vs);

    // Show status message
    if (_currentSortState == SortDirection::Unsorted) {
        showStatusMessage(LM.get(L"status_sort_restored"), MessageStatus::Success);
    }
    else {
        showStatusMessage(LM.get(L"status_rows_sorted"), MessageStatus::Success);
    }
    noteCSVText();
}

// The original order follows the lines inserted and deleted in its own document, in any scope
void MultiReplace::followLineOrder(const SCNotification* notifyCode) {
    if (!_isSortedColumn || notifyCode->linesAdded == 0) return;
    const HWND view = static_cast<HWND>(notifyCode->nmhdr.hwndFrom);
    if (_csvDocument == 0 || static_cast<std::intptr_t>(::SendMessage(view, SCI_GETDOCPOINTER, 0, 0)) != _csvDocument) return;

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
        LineOrder::inserted(_originalLineOrder, static_cast<size_t>(atLineStart && !intoEmptyLine ? line : line + 1), count);
        return;
    }
    LineOrder::deleted(_originalLineOrder, static_cast<size_t>(atLineStart ? line : line + 1), count);

    // Whole lines up to the end of a line's text, as when a block of lines is replaced: the line left empty is new
    const char* text = notifyCode->text;
    const bool toLineEnd = text && notifyCode->length > 0
        && text[notifyCode->length - 1] != '\n' && text[notifyCode->length - 1] != '\r';
    if (atLineStart && toLineEnd && lineEnd(line) == notifyCode->position) {
        LineOrder::renewed(_originalLineOrder, static_cast<size_t>(line));
    }
}

// The text stays as it is, the sort buttons go back to unsorted
void MultiReplace::endSortState() {
    _originalLineOrder.clear();
    _currentSortState = SortDirection::Unsorted;
    _isSortedColumn = false;
    updateSortButtonSymbols();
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

ColumnInput MultiReplace::readColumnInput() const {
    ColumnInput input;
    input.columns = getTextFromDialogItem(_hSelf, IDC_COLUMN_NUM_EDIT);
    input.delimiter = getTextFromDialogItem(_hSelf, IDC_DELIMITER_EDIT);
    input.quoteChar = getTextFromDialogItem(_hSelf, IDC_QUOTECHAR_EDIT);
    return input;
}

// The settings of the column layout in the codepage of the document; says what is wrong with the fields
bool MultiReplace::parseColumnAndDelimiterData(const SciBinding& doc, const ColumnInput& input) {
    using InputError = ColumnLayout::InputError;
    std::wstring message;
    switch (_columns.setInput(doc, input)) {
    case InputError::None:           return true;
    case InputError::Missing:        message = LM.get(L"status_missing_column_or_delimiter_data"); break;
    case InputError::InvalidRange:   message = LM.get(L"status_invalid_range_in_column_data"); break;
    case InputError::EmptyDelimiter: message = LM.get(L"status_extended_delimiter_empty"); break;
    case InputError::InvalidQuote:   message = LM.get(L"status_invalid_quote_character"); break;
    }
    showStatusMessage(message, MessageStatus::Error);
    return false;
}

bool MultiReplace::validateDelimiterData() {
    if (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED) {
        return parseColumnAndDelimiterData(binding(), readColumnInput());
    }

    return true;
}

// Column mode in a run: the delimiters of one of its documents (hidden buffer, attached open
// document, or the editor document a run returns to), settings converted to its codepage. The editor's
// column state (document switch, highlighting) is not touched; handleDelimiterPositions would rebind to the editor.
bool MultiReplace::loadDelimitersForScan(const SciBinding& doc, const ColumnInput& input) {
    if (!parseColumnAndDelimiterData(doc, input)) {
        return false;
    }
    _columns.readAll(doc);
    return true;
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

    ::SendMessage(g_nppData._nppHandle, NPPM_MENUCOMMAND, 0, IDM_LANG_TEXT);
    applyColumnStyleColors(_hScintilla);
}

// The colors of the column styles in a view; Notepad++ resets them when it activates a document or applies a theme
void MultiReplace::applyColumnStyleColors(HWND hSci) {
    // The editor theme picks the light or dark columns, Notepad++'s dark mode only sets the interface
    const EditorPalette::Theme theme = NppStyleKit::ThemeUtils::editorTheme(hSci);
    const auto& columnColors = theme.dark ? _darkModeColumnColors : _lightModeColumnColors;

    for (SIZE_T column = 0; column < _hColumnStyles.size(); ++column) {
        long bgColor = columnColors[column % columnColors.size()];
        const EditorPalette::Color text = theme.dark
            ? static_cast<EditorPalette::Color>(adjustForegroundForDarkMode(theme.text, bgColor)) : theme.text;

        ::SendMessage(hSci, SCI_STYLESETBACK, _hColumnStyles[column], bgColor);
        ::SendMessage(hSci, SCI_STYLESETFORE, _hColumnStyles[column], EditorPalette::readable(text, static_cast<EditorPalette::Color>(bgColor)));
    }
}

void MultiReplace::handleHighlightColumnsInDocument() {
    if (!validateDelimiterData()) {
        return;
    }

    // --- Viewport snapshot (vertical + horizontal + selection)
    const ViewState vs = saveViewState();

    initializeColumnStyles();
    LRESULT totalLines = static_cast<LRESULT>(_columns.lines().size());

    for (LRESULT line = 0; line < totalLines; ++line) {
        highlightColumnsInLine(line);
    }

    if (!_columns.lines().empty()) {
        LRESULT startPosition = send(SCI_GETCURRENTPOS, 0, 0);
        showStatusMessage(LM.get(L"status_actual_position", { addLineAndColumnMessage(startPosition) }), MessageStatus::Success);
    }

    _isColumnHighlighted = true;
    _isCaretPositionEnabled = true;
    noteHighlight();

    // --- Viewport restore
    restoreViewStateExact(vs);
}

// A document cycle drops what the view holds: the per-line flow tab stops, and
// the column styles, which Notepad++ redefines per language on every activation
// (ScintillaEditView::activateBuffer -> defineDocType). Rebuild both for the
// document the cycle returned to; the aligned padding itself is text and stays.
void MultiReplace::restoreColumnVisuals() {
    const bool aligned = _hScintilla && _flowTabs.aligned(directSend(_hScintilla));
    if (!aligned && !_isColumnHighlighted) return;

    if (aligned)
        _flowTabs.restoreStops(directSend(_hScintilla));

    // The run converted the delimiter last for its last document, maybe into another codepage
    if (!loadDelimitersForScan(binding(), readColumnInput())) return;

    if (_isColumnHighlighted) {
        initializeColumnStyles();
        reapplyColumnHighlighting();
        noteHighlight();
    }
}

void MultiReplace::reapplyColumnHighlighting() {
    // Lightweight rehighlight: re-applies column indicators on all lines
    // without viewport save/restore, style re-init, or status message.
    // Use after bulk operations that invalidate indicators when
    // _isColumnHighlighted is already true and styles are already set up.
    LRESULT totalLines = static_cast<LRESULT>(_columns.lines().size());
    for (LRESULT line = 0; line < totalLines; ++line) {
        highlightColumnsInLine(line);
    }
}

void MultiReplace::fixHighlightAtDocumentEnd() {
    if (!_isColumnHighlighted) return;

    // Workaround: Highlight last lines to fix N++ bug causing loss of styling
    const LRESULT docLineCount = send(SCI_GETLINECOUNT, 0, 0);

    if (docLineCount >= 2) {
        highlightColumnsInLine(docLineCount - 2);
        highlightColumnsInLine(docLineCount - 1);
    }
}

// From the column data, or from the line's own text while the column data is not read
void MultiReplace::highlightColumnsInLine(LRESULT line) {
    if (line >= 0 && static_cast<size_t>(line) < _columns.lines().size())
        styleColumnsInLine(line, _columns.lines()[line]);
    else
        styleColumnsInLine(line, _columns.readLine(binding(), line));
}

void MultiReplace::styleColumnsInLine(LRESULT line, const LineInfo& lineInfo) {
    // Skip empty lines
    if (lineInfo.lineLength == 0) {
        return;
    }

    // Cache frequently accessed values to avoid repeated member access
    const size_t lineLen = static_cast<size_t>(lineInfo.lineLength);
    const size_t styleCount = _hColumnStyles.size();
    const SIZE_T delimLen = _columns.settings().delimiterLength;
    const size_t delimCount = lineInfo.positions.size();

    // Reuse style buffer - only grow if needed, then zero only the used portion
    if (_styleBuffer.size() < lineLen) {
        _styleBuffer.resize(lineLen);
    }
    std::fill_n(_styleBuffer.data(), lineLen, char(0));

    // No delimiters + column 1 defined: style the whole line as column 1
    if (delimCount == 0 && _columns.settings().columns.count(1) > 0)
    {
        char style = static_cast<char>(_hColumnStyles[0] & 0xFF);
        std::fill_n(_styleBuffer.data(), lineLen, style);
    }
    else {
        // For each defined column, calculate the start and end offsets within the line; the columns
        // come in ascending order, so the first one past the line's last field ends the loop
        for (SIZE_T column : _columns.settings().columns) {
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
                char style = static_cast<char>(_hColumnStyles[(column - 1) % styleCount] & 0xFF);
                std::fill_n(_styleBuffer.data() + start, end - start, style);
            }
        }
    }

    // Determine the absolute starting position of the line in the document
    LRESULT lineStartPos = send(SCI_POSITIONFROMLINE, line, 0);

    // Apply the computed styles to the document via Scintilla's API
    send(SCI_STARTSTYLING, lineStartPos, 0);
    send(SCI_SETSTYLINGEX, lineLen, reinterpret_cast<sptr_t>(_styleBuffer.data()));
}

void MultiReplace::handleClearColumnMarks() {
    // Get the current buffer ID
    const auto currentBufferID = static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0));

    // If the tab was not highlighted, exit early
    if (!_csvDocs.highlighted(currentBufferID)) {
        return;
    }

    clearColumnStyles();

    // Remove tab from tracked highlighted tabs
    _csvDocs.unhighlight(currentBufferID);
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

    _isColumnHighlighted = false;
    _isCaretPositionEnabled = false;

    // Force Scintilla to recalculate word wrapping if highlighting affected layout
    forceWrapRecalculation();

    // --- Restore viewport
    restoreViewStateExact(vs);
}

std::wstring MultiReplace::addLineAndColumnMessage(LRESULT pos) {
    if (!_columns.settings().isValid()) {
        return L"";
    }
    ColumnInfo startInfo = _columns.columnAt(binding(), pos);
    std::wstring lineAndColumnMessage = LM.get(L"status_line_and_column_position",
        { std::to_wstring(startInfo.startLine + 1),
          std::to_wstring(startInfo.startColumnIndex) });

    return lineAndColumnMessage;
}

void MultiReplace::processLogForDelimiters() {
    std::function<void(sptr_t line)> colorLine;
    if (_isColumnHighlighted) colorLine = [this](sptr_t line) { highlightColumnsInLine(line); };

    // Workaround: Highlight last lines to fix N++ bug causing loss of styling
    if (_columns.applyChanges(binding(), colorLine)) fixHighlightAtDocumentEnd();
}

void MultiReplace::handleDelimiterPositions(DelimiterOperation operation) {
    // Check if IDC_COLUMN_MODE_RADIO checkbox is not checked, and if so, return early
    if (IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) != BST_CHECKED) {
        return;
    }

    if (operation == DelimiterOperation::LoadAll) {
        // Parse column and delimiter data; exit if parsing fails or if delimiter is empty
        if (!parseColumnAndDelimiterData(binding(), readColumnInput()) || !_columns.settings().isValid()) {
            return;
        }
        noteCSVText();

        // The highlight is colored again only if its settings changed or the text changed past the change log
        const bool structureChanged = _columns.settings().delimiterChanged || _columns.settings().quoteCharChanged;
        const bool textChanged = _columns.stale() || !_columns.fitsText(binding());

        if (structureChanged || textChanged || _columns.lines().empty()) {
            _columns.readAll(binding());
        }
        if (_isColumnHighlighted && (structureChanged || textChanged || _columns.settings().columnChanged)) {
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
    _csvDocs.csvEnded();   // in the other documents the highlight goes when they become active
}

// Column positions, highlighting and the change log start over; the text stays as it is
void MultiReplace::resetDelimiterState() {
    pointerToScintilla();
    if (!_hScintilla) return;
    _columns.reset();
    if (_isColumnHighlighted) {
        handleClearColumnMarks();
    }
    _isCaretPositionEnabled = false;
}

// The panel's CSV view goes back to its document; the column data is read again when needed
void MultiReplace::parkCSVView() {
    if (_csvBuffer != 0) {
        _csvDocs.park(_csvBuffer, { std::move(_originalLineOrder), static_cast<int>(_currentSortState), _isSortedColumn });
    }
    _csvBuffer = 0;
    _csvDocument = 0;
    _originalLineOrder.clear();
    _currentSortState = SortDirection::Unsorted;
    _isSortedColumn = false;
    _isColumnHighlighted = false;
    _isCaretPositionEnabled = false;
    _columns.reset();
}

// The CSV view a document kept: style colors set again, sort state back; colors of a text changed elsewhere go
void MultiReplace::resumeCSVView(UINT_PTR buffer) {
    pointerToScintilla();
    if (!_hScintilla) return;
    _csvBuffer = buffer;
    _csvDocument = static_cast<std::intptr_t>(send(SCI_GETDOCPOINTER, 0, 0));

    CSVDocState::View view = _csvDocs.resume(buffer, csvSnapshot());
    if (view.stale) {
        clearColumnStyles();
    }
    if (view.highlighted) {
        // Edits color lines with the settings the document was colored with; a CSV action compares against them
        ColumnDelimiterData settings;
        settings.inputColumns.assign(view.coloring.columns.begin(), view.coloring.columns.end());
        settings.columns = view.coloring.columns;
        settings.extendedDelimiter = view.coloring.delimiter;
        settings.delimiterLength = view.coloring.delimiter.length();
        settings.quoteChar = view.coloring.quote;
        _columns.setSettings(std::move(settings));
        _isColumnHighlighted = true;
        applyColumnStyleColors(_hScintilla);
        // Padding taken out on leaving changed the text as well: same workaround as after typing
        fixHighlightAtDocumentEnd();
    }
    _originalLineOrder = std::move(view.sorting.originalLineOrder);
    _currentSortState = static_cast<SortDirection>(view.sorting.direction);
    _isSortedColumn = view.sorting.tracking;
    updateSortButtonSymbols();

    // Edits keep the colors up to date until the column data is read again
    _columns.setLogging(_isColumnHighlighted && IsDlgButtonChecked(_hSelf, IDC_COLUMN_MODE_RADIO) == BST_CHECKED);
}

// The active document's text as last seen, while it shows a CSV view
void MultiReplace::noteCSVText() {
    const bool csvView = _isColumnHighlighted || _isSortedColumn || _currentSortState != SortDirection::Unsorted;
    if (!csvView || _csvBuffer == 0
        || static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)) != _csvBuffer) return;
    const CSVDocState::Snapshot now = csvSnapshot();
    if (_csvDocs.reloaded(_csvBuffer, now)) {
        dropCSVView();
        return;
    }
    _csvDocs.seen(_csvBuffer, now);
}

// Notepad++ reloaded the document without a change notification: highlight and sort state no longer fit
void MultiReplace::dropCSVView() {
    handleClearColumnMarks();
    endSortState();
    _columns.markStale();
}

// The active document is colored with the current column data
void MultiReplace::noteHighlight() {
    _csvDocs.highlight(static_cast<UINT_PTR>(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTBUFFERID, 0, 0)),
        { _columns.settings().columns, _columns.settings().extendedDelimiter, _columns.settings().quoteChar }, csvSnapshot());
}

CSVDocState::Snapshot MultiReplace::csvSnapshot() const {
    return { send(SCI_GETLENGTH), send(SCI_GETLINECOUNT), send(SCI_GETUNDOACTIONS), send(SCI_GETUNDOCURRENT) };
}

// For testing purposes - uncomment to debug log changes
void MultiReplace::displayLogChangesInMessageBox() {
    MessageBox(nullptr, Encoding::utf8ToWString(_instance->_columns.logText()).c_str(), L"Log Changes Debug", MB_OK);
}

#pragma endregion
