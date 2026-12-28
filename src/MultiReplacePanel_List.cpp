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

// List: the replace list of the panel (list data with undo, ListView and
// its columns, column and engine menus, context menu, cell editor,
// clipboard, search bar). Split out of MultiReplacePanel.cpp; these remain
// MultiReplace members.

#define NOMINMAX
#include "MultiReplacePanelShared.h"
#include "EditorPalette.h"
#include "ListCodec.h"
#include "ListOrder.h"
#include "StringUtils.h"
#include <windows.h>
#include <commctrl.h>
#include <algorithm>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <cwchar>
#include <set>
#include <string>
#include <utility>
#include <vector>

// Case-insensitive UTF-8 path comparison (Windows paths are case-insensitive)
static inline bool pathsEqualUTF8(const std::string& a, const std::string& b) {
    return _stricmp(a.c_str(), b.c_str()) == 0;
}

#pragma region List Data Operations

void MultiReplace::addItemsToReplaceList(const std::vector<ReplaceItemData>& items, size_t insertPosition) {
    // Determine the insert position
    if (insertPosition > _replaceListData.size()) {
        insertPosition = _replaceListData.size();
    }

    size_t startIndex = insertPosition;
    size_t endIndex = startIndex + items.size() - 1;

    // The entries are new to the list and get their ids here; redo brings back the same ones
    std::vector<ReplaceItemData> added(items);
    for (ReplaceItemData& item : added) item.id = generateUniqueID();

    // Insert items at the specified position
    _replaceListData.insert(_replaceListData.begin() + insertPosition, added.begin(), added.end());

    // Update the ListView
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create undo and redo actions
    UndoRedoAction action;

    // Undo action: Remove the added items
    action.undoAction = [this, startIndex, endIndex]() {
        // Remove items from the replace list
        _replaceListData.erase(_replaceListData.begin() + startIndex, _replaceListData.begin() + endIndex + 1);

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Scroll to the position where items were removed
        scrollToIndices(startIndex, startIndex);

        markActiveTabDirty();
        };

    // Redo action: Re-insert the items
    action.redoAction = [this, added, startIndex, endIndex]() {
        _replaceListData.insert(_replaceListData.begin() + startIndex, added.begin(), added.end());

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
        if (index < _replaceListData.size()) {
            removedItemsWithIndices.emplace_back(index, _replaceListData[index]);
            _replaceListData.erase(_replaceListData.begin() + index);
        }
    }

    // Update the ListView to reflect changes
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create undo and redo actions
    UndoRedoAction action;

    // Undo action: Re-insert the removed items at their original positions
    action.undoAction = [this, removedItemsWithIndices]() {
        for (auto it = removedItemsWithIndices.rbegin(); it != removedItemsWithIndices.rend(); ++it) {
            const auto& [index, item] = *it;
            if (index <= _replaceListData.size()) {
                _replaceListData.insert(_replaceListData.begin() + index, item);
            }
        }

        // Update the ListView to include restored items
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
        InvalidateRect(_replaceListView, nullptr, TRUE);

        // Deselect all items
        ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

        // Select restored rows
        for (const auto& [index, _] : removedItemsWithIndices) {
            if (index < _replaceListData.size()) {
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
            if (index < _replaceListData.size()) {
                _replaceListData.erase(_replaceListData.begin() + index);
            }
        }

        // Update the ListView to reflect removal
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
    ReplaceItemData originalData = _replaceListData[index];

    // Modify the item
    _replaceListData[index] = newData;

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
        _replaceListData[index].isDirty = true;
        _replaceListData[index].lastModified = getCurrentTimestamp();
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
        _replaceListData[index] = originalData;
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
        _replaceListData[index] = newData;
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
        (direction == Direction::Down && indices.back() == _replaceListData.size() - 1)) {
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
            std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
        }
    }
    else {
        for (size_t i = 0; i < preMoveIndices.size(); ++i) {
            std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
        }
    }

    // Update the ListView
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();

    // Create Undo/Redo actions
    UndoRedoAction action;

    action.undoAction = [this, preMoveIndices, indices, reverseIterate]() {
        // Undo uses the opposite iteration direction
        if (!reverseIterate) {
            for (size_t i = preMoveIndices.size(); i-- > 0;) {
                std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
            }
        }
        else {
            for (size_t i = 0; i < preMoveIndices.size(); ++i) {
                std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
            }
        }

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
                std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
            }
        }
        else {
            for (size_t i = 0; i < preMoveIndices.size(); ++i) {
                std::swap(_replaceListData[preMoveIndices[i]], _replaceListData[indices[i]]);
            }
        }

        // Update the ListView
        ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
static std::vector<size_t> entryIDs(const std::vector<ReplaceItemData>& list) {
    std::vector<size_t> ids;
    ids.reserve(list.size());
    for (const ReplaceItemData& item : list) ids.push_back(item.id);
    return ids;
}

MultiReplace::ListSort MultiReplace::listSort() const {
    return { entryIDs(_replaceListData), _columnSortOrder, _unsortedOrder };
}

// The list takes a recorded order with the sort state that went with it
void MultiReplace::applyListSort(const ListSort& sort) {
    arrangeReplaceList(ListOrder::arranged(sort.order, entryIDs(_replaceListData), false));
    _columnSortOrder = sort.columns;
    _unsortedOrder = sort.unsorted;

    updateHeaderSortDirection();
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);

    markActiveTabDirty();
}

// The list in a new order: for each row the row its entry comes from
void MultiReplace::arrangeReplaceList(const std::vector<size_t>& from) {
    std::vector<ReplaceItemData> arranged;
    arranged.reserve(from.size());
    for (size_t row : from) arranged.push_back(std::move(_replaceListData[row]));
    _replaceListData = std::move(arranged);
}

void MultiReplace::scrollToIndices(size_t firstIndex, size_t lastIndex) {
    if (firstIndex > lastIndex) {
        std::swap(firstIndex, lastIndex);
    }
    if (lastIndex >= _replaceListData.size()) {
        lastIndex = _replaceListData.empty() ? 0 : _replaceListData.size() - 1;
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
    else if (desiredTopIndex + visibleItemCount > static_cast<int>(_replaceListData.size())) {
        desiredTopIndex = static_cast<int>(_replaceListData.size()) - visibleItemCount;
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
        if (idx >= _replaceListData.size()) continue;

        const ReplaceItemData& item = _replaceListData[idx];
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

HWND MultiReplace::createHeaderTooltip(HWND hwndParent)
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

void MultiReplace::addHeaderTooltip(HWND hwndTT, HWND hwndHeader, int columnIndex, LPCTSTR pszText) {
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
const std::vector<ColumnID> MultiReplace::DEFAULT_COLUMN_ORDER = {
    ColumnID::FindCount,
    ColumnID::ReplaceCount,
    ColumnID::Selection,
    ColumnID::Find,
    ColumnID::Replace,
    ColumnID::WholeWord,
    ColumnID::MatchCase,
    ColumnID::FormulaSupport,
    ColumnID::Extended,
    ColumnID::Regex,
    ColumnID::Comments,
    ColumnID::LastModified,
    ColumnID::DeleteButton
};

bool MultiReplace::isColumnVisible(ColumnID id) const {
    switch (id) {
    case ColumnID::FindCount:    return _isFindCountVisible;
    case ColumnID::ReplaceCount: return _isReplaceCountVisible;
    case ColumnID::Comments:      return _isCommentsColumnVisible;
    case ColumnID::LastModified: return _isTimestampColumnVisible;
    case ColumnID::DeleteButton: return _isDeleteButtonVisible;
        // Always-visible columns
    case ColumnID::Selection:
    case ColumnID::Find:
    case ColumnID::Replace:
    case ColumnID::WholeWord:
    case ColumnID::MatchCase:
    case ColumnID::FormulaSupport:
    case ColumnID::Extended:
    case ColumnID::Regex:
        return true;
    default:
        return false;
    }
}

bool MultiReplace::validateColumnOrder(const std::vector<ColumnID>& order) const {
    // Must contain all ColumnIDs - no duplicates, no missing
    if (order.size() != DEFAULT_COLUMN_ORDER.size()) return false;

    std::set<ColumnID> seen(order.begin(), order.end());
    std::set<ColumnID> expected(DEFAULT_COLUMN_ORDER.begin(), DEFAULT_COLUMN_ORDER.end());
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

    // Build new _columnOrder from visual positions
    std::vector<ColumnID> newOrder;
    for (int visualIdx : visualOrder) {
        ColumnID id = getColumnIDFromIndex(visualIdx);
        if (id != ColumnID::Invalid) {
            newOrder.push_back(id);
        }
    }

    // Re-add hidden columns at their original relative positions
    // (hidden columns are not in the ListView but must stay in _columnOrder)
    std::vector<ColumnID> fullOrder;
    size_t visIdx = 0;
    for (ColumnID id : _columnOrder) {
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
        _columnOrder = fullOrder;
    }
}

void MultiReplace::initColumnOrder() {
    if (_columnOrder.empty() || !validateColumnOrder(_columnOrder)) {
        _columnOrder = DEFAULT_COLUMN_ORDER;
    }
}

void MultiReplace::insertSingleColumn(ColumnID id, int& currentIndex, int perColumnWidth, LVCOLUMN& lvc) {
    lvc.iSubItem = currentIndex;

    switch (id) {
    case ColumnID::FindCount:
        lvc.pszText = LM.getW(L"header_find_count");
        lvc.cx = _findCountColumnWidth;
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::ReplaceCount:
        lvc.pszText = LM.getW(L"header_replace_count");
        lvc.cx = _replaceCountColumnWidth;
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::Selection:
        lvc.pszText = const_cast<LPWSTR>(L"\u2610");
        lvc.cx = getColumnWidth(ColumnID::Selection);
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::Find:
        lvc.pszText = LM.getW(L"header_find");
        lvc.cx = (_findColumnLockedEnabled ? _findColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::Replace:
        lvc.pszText = LM.getW(L"header_replace");
        lvc.cx = (_replaceColumnLockedEnabled ? _replaceColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::WholeWord:
        lvc.pszText = LM.getW(L"header_whole_word");
        lvc.cx = _checkMarkWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::MatchCase:
        lvc.pszText = LM.getW(L"header_match_case");
        lvc.cx = _checkMarkWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::FormulaSupport:
        lvc.pszText = LM.getW(L"header_formula_support");
        lvc.cx = _checkMarkWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::Extended:
        lvc.pszText = LM.getW(L"header_extended");
        lvc.cx = _checkMarkWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::Regex:
        lvc.pszText = LM.getW(L"header_regex");
        lvc.cx = _checkMarkWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::Comments:
        lvc.pszText = LM.getW(L"header_comments");
        lvc.cx = (_commentsColumnLockedEnabled ? _commentsColumnWidth : perColumnWidth);
        lvc.fmt = LVCFMT_LEFT;
        break;
    case ColumnID::LastModified:
        lvc.pszText = LM.getW(L"header_timestamp");
        lvc.cx = _timestampWidthScaled;
        lvc.fmt = LVCFMT_LEFT | LVCFMT_FIXED_WIDTH;
        break;
    case ColumnID::DeleteButton:
        lvc.pszText = const_cast<LPWSTR>(L"");
        lvc.cx = _crossWidthScaled;
        lvc.fmt = LVCFMT_CENTER | LVCFMT_FIXED_WIDTH;
        break;
    default:
        return; // Unknown column - do not insert
    }

    ListView_InsertColumn(_replaceListView, currentIndex, &lvc);
    _columnIndices[id] = currentIndex;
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
        _findCountColumnWidth = getColumnWidth(ColumnID::FindCount);
        _replaceCountColumnWidth = getColumnWidth(ColumnID::ReplaceCount);
        _findColumnWidth = getColumnWidth(ColumnID::Find);
        _replaceColumnWidth = getColumnWidth(ColumnID::Replace);
        _commentsColumnWidth = getColumnWidth(ColumnID::Comments);
        _deleteButtonColumnWidth = getColumnWidth(ColumnID::DeleteButton);
    }

    // Delete all existing columns
    int columnCount = Header_GetItemCount(ListView_GetHeader(_replaceListView));
    for (int i = columnCount - 1; i >= 0; --i) {
        ListView_DeleteColumn(_replaceListView, i);
    }
    _columnIndices.clear();

    // Ensure column order is valid
    initColumnOrder();

    const ControlInfo& listCtrlInfo = _ctrlMap[IDC_REPLACE_LIST];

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
            (_isFindCountVisible) ? _findCountColumnWidth : 0,
            (_isReplaceCountVisible) ? _replaceCountColumnWidth : 0,
            _findColumnWidth,
            _replaceColumnWidth,
            (_isCommentsColumnVisible) ? _commentsColumnWidth : 0,
            (_isTimestampColumnVisible) ? _timestampWidthScaled : 0,
            (_isDeleteButtonVisible) ? _deleteButtonColumnWidth : 0,
            GetSystemMetrics(SM_CXVSCROLL),
            _findColumnLockedEnabled,
            _replaceColumnLockedEnabled,
            _commentsColumnLockedEnabled,
            _isCommentsColumnVisible
        };
        perColumnWidth = calcDynamicColWidth(widths);
    }

    // Create columns in user-defined order
    int currentIndex = 0;
    for (ColumnID id : _columnOrder) {
        if (!isColumnVisible(id)) {
            _columnIndices[id] = -1;  // Mark as not visible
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
            case ColumnID::Find:    width = _findColumnWidth;    break;
            case ColumnID::Replace: width = _replaceColumnWidth; break;
            case ColumnID::Comments:     width = _commentsColumnWidth; break;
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
    for (const auto& existingItem : _replaceListData) {
        if (existingItem.isDuplicateOf(itemData)) {
            isDuplicate = true;
            break;
        }
    }

    std::vector<ReplaceItemData> itemsToAdd = { itemData };
    itemsToAdd[0].isDirty = true;
    itemsToAdd[0].lastModified = getCurrentTimestamp();
    // The list order is the processing order: new entries go last unless the user wants them first
    const size_t newItemIndex = _newEntriesAtTop ? 0 : _replaceListData.size();

    // Without scrolling, an insert at the top carries selection and view one row down with the entries
    const bool shiftRows = !_scrollToNewEntries && newItemIndex == 0;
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
    const std::wstring messageID = isDuplicate ? L"status_duplicate_entry" : L"status_value_added";
    showStatusMessage(LM.get(messageID, { std::to_wstring(_replaceListData.size()) }), MessageStatus::Success);

    // Update the item count in the ListView
    ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);

    if (_scrollToNewEntries) {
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

int MultiReplace::getColumnWidth(ColumnID columnID) {

    int width = 0;

    switch (columnID) {
    case ColumnID::DeleteButton:
        width = _crossWidthScaled;
        break;
    case ColumnID::Selection:
        width = _boxWidthScaled;
        break;
    case ColumnID::WholeWord:
    case ColumnID::MatchCase:
    case ColumnID::FormulaSupport:
    case ColumnID::Extended:
    case ColumnID::Regex:
        width = _checkMarkWidthScaled;
        break;
    default:
        // For dynamic columns (Find, Replace, Comments, Find Count, Replace Count)
        auto it = _columnIndices.find(columnID);
        if (it != _columnIndices.end() && it->second != -1) {
            // Column exists, get width from ListView
            int index = it->second;
            width = ListView_GetColumnWidth(_replaceListView, index);
        }
        else {
            // Column does not exist, use default column width
            switch (columnID) {
            case ColumnID::FindCount:
                width = _findCountColumnWidth;
                break;
            case ColumnID::ReplaceCount:
                width = _replaceCountColumnWidth;
                break;
            case ColumnID::Find:
                width = _findColumnWidth;
                break;
            case ColumnID::Replace:
                width = _replaceColumnWidth;
                break;
            case ColumnID::Comments:
                width = _commentsColumnWidth;
                break;
            case ColumnID::LastModified:
                width = _timestampWidthScaled;
                break;
            default:
                width = _minGeneralWidthScaled; // Fallback to minimum width
                break;
            }
        }

        // Ensure the width is at least _minGeneralWidthScaled
        width = std::max(width, _minGeneralWidthScaled);

        break;
    }

    return width;
}

int MultiReplace::calcDynamicColWidth(const ResizableColWidths& widths) {
    int totalWidthFixedColumns = _boxWidthScaled + (_checkMarkWidthScaled * 5)
        + widths.findCountWidth
        + widths.replaceCountWidth
        + widths.timestampWidth
        + widths.deleteWidth;

    // WS_BORDER on the ListView reserves a few pixels per side that are
    // not part of the usable client area. widths.listViewWidth is the
    // frame width from _ctrlMap, so the inner content area is narrower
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

    return std::max(totalRemainingWidth / dynamicColumnCount, _minGeneralWidthScaled);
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

    const ControlInfo& listCtrlInfo = _ctrlMap[IDC_REPLACE_LIST];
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
            t.timestampVisible ? _timestampWidthScaled : 0,
            t.deleteButtonVisible ? _deleteButtonColumnWidth : 0,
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
    const ControlInfo& listCtrlInfo = _ctrlMap[IDC_REPLACE_LIST];
    HWND listView = GetDlgItem(_hSelf, IDC_REPLACE_LIST);

    // Retrieve column widths - skip during tab-switch refreshes for
    // the same reason as in createListViewColumns.
    if (!_suppressLiveWidthSync) {
        _findCountColumnWidth = getColumnWidth(ColumnID::FindCount);
        _replaceCountColumnWidth = getColumnWidth(ColumnID::ReplaceCount);
        _commentsColumnWidth = getColumnWidth(ColumnID::Comments);
        _deleteButtonColumnWidth = getColumnWidth(ColumnID::DeleteButton);
        _findColumnWidth = getColumnWidth(ColumnID::Find);
        _replaceColumnWidth = getColumnWidth(ColumnID::Replace);
    }

    // Prepare the ResizableColWidths struct for dynamic width calculations
    ResizableColWidths widths = {
        listView,
        listCtrlInfo.cx,
        (_isFindCountVisible) ? _findCountColumnWidth : 0,
        (_isReplaceCountVisible) ? _replaceCountColumnWidth : 0,
        _findColumnWidth,
        _replaceColumnWidth,
        (_isCommentsColumnVisible) ? _commentsColumnWidth : 0,
        (_isTimestampColumnVisible) ? _timestampWidthScaled : 0,
        (_isDeleteButtonVisible) ? _deleteButtonColumnWidth : 0,
        GetSystemMetrics(SM_CXVSCROLL),
        _findColumnLockedEnabled,
        _replaceColumnLockedEnabled,
        _commentsColumnLockedEnabled,
        _isCommentsColumnVisible
    };

    // Calculate dynamic column width
    int perColumnWidth = calcDynamicColWidth(widths);

    // Disable redraw to prevent flickering during updates
    SendMessage(listView, WM_SETREDRAW, FALSE, 0);

    // Update widths of dynamic columns
    if (_columnIndices[ColumnID::Find] != -1) {
        int width = _findColumnLockedEnabled ? _findColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, _columnIndices[ColumnID::Find], width);
    }
    if (_columnIndices[ColumnID::Replace] != -1) {
        int width = _replaceColumnLockedEnabled ? _replaceColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, _columnIndices[ColumnID::Replace], width);
    }
    if (_columnIndices[ColumnID::Comments] != -1) {
        int width = _commentsColumnLockedEnabled ? _commentsColumnWidth : perColumnWidth;
        ListView_SetColumnWidth(listView, _columnIndices[ColumnID::Comments], width);
    }

    if (_columnIndices[ColumnID::FindCount] != -1) {
        ListView_SetColumnWidth(listView, _columnIndices[ColumnID::FindCount], _findCountColumnWidth);
    }
    if (_columnIndices[ColumnID::ReplaceCount] != -1) {
        ListView_SetColumnWidth(listView, _columnIndices[ColumnID::ReplaceCount], _replaceCountColumnWidth);
    }

    // Resize the ListView control to the updated width and height
    updateListViewFrame();

    // Re-enable redraw after updates
    SendMessage(listView, WM_SETREDRAW, TRUE, 0);
}

void MultiReplace::updateListViewItem(size_t index) {
    if (index >= _replaceListData.size()) return;

    const ReplaceItemData& item = _replaceListData[index];

    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Find], const_cast<LPWSTR>(item.findText.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Replace], const_cast<LPWSTR>(item.replaceText.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Comments], const_cast<LPWSTR>(item.comments.c_str()));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::LastModified], const_cast<LPWSTR>(item.lastModified.c_str()));

    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::WholeWord], item.wholeWord ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::MatchCase], item.matchCase ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::FormulaSupport], item.formulaSupport ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Extended], item.extended ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Regex], item.regex ? const_cast<LPWSTR>(L"\u2714") : const_cast<LPWSTR>(L""));
    ListView_SetItemText(_replaceListView, static_cast<int>(index), _columnIndices[ColumnID::Selection], item.isEnabled ? const_cast<LPWSTR>(L"\u25A0") : const_cast<LPWSTR>(L"\u2610"));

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
    if (!_tooltipsEnabled) {
        if (_hHeaderTooltip) { DestroyWindow(_hHeaderTooltip); _hHeaderTooltip = nullptr; }
        return;
    }

    HWND hwndHeader = ListView_GetHeader(_replaceListView);
    if (!hwndHeader) return;

    if (_hHeaderTooltip) { DestroyWindow(_hHeaderTooltip); _hHeaderTooltip = nullptr; }

    _hHeaderTooltip = createHeaderTooltip(hwndHeader);

    addHeaderTooltip(_hHeaderTooltip, hwndHeader, _columnIndices[ColumnID::WholeWord], LM.getW(L"tooltip_header_whole_word"));
    addHeaderTooltip(_hHeaderTooltip, hwndHeader, _columnIndices[ColumnID::MatchCase], LM.getW(L"tooltip_header_match_case"));
    addHeaderTooltip(_hHeaderTooltip, hwndHeader, _columnIndices[ColumnID::FormulaSupport], LM.getW(L"tooltip_header_formula_support"));
    addHeaderTooltip(_hHeaderTooltip, hwndHeader, _columnIndices[ColumnID::Extended], LM.getW(L"tooltip_header_extended"));
    addHeaderTooltip(_hHeaderTooltip, hwndHeader, _columnIndices[ColumnID::Regex], LM.getW(L"tooltip_header_regex"));
}

void MultiReplace::handleCopyBack(NMITEMACTIVATE* pnmia) {

    if (pnmia == nullptr || static_cast<size_t>(pnmia->iItem) >= _replaceListData.size()) {
        return;
    }

    // Copy the data from the selected item back to the source interfaces
    ReplaceItemData& itemData = _replaceListData[pnmia->iItem];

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
        originalItems.emplace_back(i, _replaceListData[i]);
    }

    // Apply new data to all selected rows
    for (size_t i : selectedIndices) {
        ReplaceItemData& item = _replaceListData[i];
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
            _replaceListData[index] = origData;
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
            ReplaceItemData& item = _replaceListData[i];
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

    if (pnmia == nullptr || static_cast<size_t>(pnmia->iItem) >= _replaceListData.size()) {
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
        if (index >= _replaceListData.size()) {
            showStatusMessage(LM.get(L"status_invalid_indices"), MessageStatus::Error);
            return;
        }
    }

    // Call the removeItemsFromReplaceList function
    removeItemsFromReplaceList(selectedIndices);

    // Deselect all items
    ListView_SetItemState(_replaceListView, -1, 0, LVIS_SELECTED);

    // Select the next available line
    size_t nextIndexToSelect = selectedIndices.back() < _replaceListData.size()
        ? selectedIndices.back()
        : _replaceListData.size() - 1;
    if (nextIndexToSelect < _replaceListData.size()) {
        ListView_SetItemState(_replaceListView, static_cast<int>(nextIndexToSelect), LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
    }

    // Update Header if there might be any changes
    updateHeaderSelection();

    // Show status message
    showStatusMessage(LM.get(L"status_rows_deleted", { std::to_wstring(selectedIndices.size()) }), MessageStatus::Success);
}

void MultiReplace::sortReplaceListData(ColumnID columnID) {
    // Check if the column is sortable
    if (columnID != ColumnID::FindCount &&
        columnID != ColumnID::ReplaceCount &&
        columnID != ColumnID::Find &&
        columnID != ColumnID::Replace &&
        columnID != ColumnID::Comments &&
        columnID != ColumnID::LastModified) {
        return;
    }

    // Preserve the selection
    auto selectedIDs = getSelectedRows();
    const ListSort before = listSort();

    // Determine the new sort direction (3-state cycle)
    SortDirection direction = SortDirection::Ascending;
    auto it = _columnSortOrder.find(columnID);
    if (it != _columnSortOrder.end()) {
        if (it->second == SortDirection::Ascending) {
            direction = SortDirection::Descending;
        }
        else if (it->second == SortDirection::Descending) {
            direction = SortDirection::Unsorted;
        }
    }

    // Sorting the unsorted list remembers its order, the third click brings it back
    const bool wasUnsorted = std::none_of(_columnSortOrder.begin(), _columnSortOrder.end(),
        [](const auto& column) { return column.second != SortDirection::Unsorted; });
    if (wasUnsorted) {
        _unsortedOrder = before.order;
    }

    // Update the column sort order
    _columnSortOrder.clear();
    if (direction != SortDirection::Unsorted) {
        _columnSortOrder[columnID] = direction;
    }

    if (direction == SortDirection::Unsorted) {
        // Entries added since then go where new entries go
        arrangeReplaceList(ListOrder::arranged(_unsortedOrder, before.order, _newEntriesAtTop));
    }
    else {
        // Equal entries keep their order
        std::stable_sort(_replaceListData.begin(), _replaceListData.end(),
            [columnID, direction](const ReplaceItemData& a, const ReplaceItemData& b) -> bool
            {
                switch (columnID)
                {
                case ColumnID::FindCount:
                    return direction == SortDirection::Ascending ? a.findCount < b.findCount : a.findCount > b.findCount;
                case ColumnID::ReplaceCount:
                    return direction == SortDirection::Ascending ? a.replaceCount < b.replaceCount : a.replaceCount > b.replaceCount;
                case ColumnID::Find:
                {
                    int cmp = lstrcmpiW(a.findText.c_str(), b.findText.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::Replace:
                {
                    int cmp = lstrcmpiW(a.replaceText.c_str(), b.replaceText.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::Comments:
                {
                    int cmp = lstrcmpiW(a.comments.c_str(), b.comments.c_str());
                    return direction == SortDirection::Ascending ? (cmp < 0) : (cmp > 0);
                }
                case ColumnID::LastModified:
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
    ListView_SetItemCountEx(_replaceListView, static_cast<int>(_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
        if (index >= 0 && static_cast<size_t>(index) < _replaceListData.size()) {
            selectedIDs.push_back(_replaceListData[index].id);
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
    for (size_t i = 0; i < _replaceListData.size(); ++i) {
        if (std::find(selectedIDs.begin(), selectedIDs.end(), _replaceListData[i].id) != selectedIDs.end()) {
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
    if (!_useListEnabled && !_keepListVisible) {
        expandReplaceList();
    }
}

void MultiReplace::resetCountColumns() {
    // Reset the find and replace count columns in the list data
    for (auto& itemData : _replaceListData) {
        itemData.findCount = -1;
        itemData.replaceCount = -1;
    }

    // Update the list view to immediately reflect the changes
    ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
}

void MultiReplace::updateCountColumns(const size_t itemIndex, const int findCount, int replaceCount)
{
    if (itemIndex >= _replaceListData.size()) return;
    ReplaceItemData& itemData = _replaceListData[itemIndex];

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
    ListView_SetItemCountEx(_replaceListView, _replaceListData.size(), LVSICF_NOINVALIDATEALL);
    InvalidateRect(_replaceListView, nullptr, TRUE);
}

void MultiReplace::handleColumnVisibilityToggle(UINT menuID) {
    // Toggle the corresponding visibility flag. The change is persisted
    // via the active tab's state on the next save; no global INI write
    // is needed because these flags are per-tab now.
    switch (menuID) {
    case IDM_TOGGLE_FIND_COUNT:
        _isFindCountVisible = !_isFindCountVisible;
        break;
    case IDM_TOGGLE_REPLACE_COUNT:
        _isReplaceCountVisible = !_isReplaceCountVisible;
        break;
    case IDM_TOGGLE_COMMENTS:
        _isCommentsColumnVisible = !_isCommentsColumnVisible;
        break;
    case IDM_TOGGLE_TIMESTAMP:
        _isTimestampColumnVisible = !_isTimestampColumnVisible;
        break;
    case IDM_TOGGLE_DELETE:
        _isDeleteButtonVisible = !_isDeleteButtonVisible;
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
        _columnIndices.begin(),
        _columnIndices.end(),
        [columnIndex](const auto& pair) { return pair.second == columnIndex; });

    return (it != _columnIndices.end()) ? it->first : ColumnID::Invalid;
}

int MultiReplace::getColumnIndexFromID(ColumnID columnID) const {
    auto it = std::find_if(
        _columnIndices.begin(),
        _columnIndices.end(),
        [columnID](const auto& pair) { return pair.first == columnID; });

    return (it != _columnIndices.end()) ? it->second : -1; // Return -1 if not found
}

void MultiReplace::updateHeaderSelection() {
    bool anySelected = false;
    _allSelected = !_replaceListData.empty();

    // Check if any or all items in the _replaceListData vector are selected
    for (const auto& itemData : _replaceListData) {
        if (itemData.isEnabled) {
            anySelected = true;
        }
        else {
            _allSelected = false;
        }
    }

    // Initialize the LVCOLUMN structure
    LVCOLUMN lvc = {};
    lvc.mask = LVCF_TEXT;

    // Determine the symbol to show in the header
    if (_allSelected) {
        lvc.pszText = const_cast<LPWSTR>(L"\u25A0"); // Ballot box with check
    }
    else if (anySelected) {
        lvc.pszText = const_cast<LPWSTR>(L"\u25A3"); // Black square containing small white square
    }
    else {
        lvc.pszText = const_cast<LPWSTR>(L"\u2610"); // Ballot box without check
    }

    // Update the Selection column header dynamically, if it's enabled
    if (_columnIndices[ColumnID::Selection] != -1) {
        ListView_SetColumn(_replaceListView, _columnIndices[ColumnID::Selection], &lvc);
    }

}

void MultiReplace::updateHeaderSortDirection() {
    const wchar_t* ascendingSymbol = L" ▲";
    const wchar_t* descendingSymbol = L" ▼";
    const std::wstring lockedSymbol = std::wstring(L" ") + symbol(PanelSymbol::ColumnLocked).text;

    // Iterate through all columns in _columnIndices
    for (const auto& [columnID, columnIndex] : _columnIndices) {
        // Skip columns that are not visible (columnIndex == -1)
        if (columnIndex == -1) {
            continue;
        }

        // Only update headers for sortable columns
        if (columnID != ColumnID::FindCount &&
            columnID != ColumnID::ReplaceCount &&
            columnID != ColumnID::Find &&
            columnID != ColumnID::Replace &&
            columnID != ColumnID::Comments &&
            columnID != ColumnID::LastModified) {
            continue;
        }

        // Get the base header text
        std::wstring headerText;
        switch (columnID) {
        case ColumnID::FindCount:
            headerText = LM.get(L"header_find_count");
            break;
        case ColumnID::ReplaceCount:
            headerText = LM.get(L"header_replace_count");
            break;
        case ColumnID::Find:
            headerText = LM.get(L"header_find");
            // Append lock symbol if the Find column is locked
            if (_findColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::Replace:
            headerText = LM.get(L"header_replace");
            // Append lock symbol if the Replace column is locked
            if (_replaceColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::Comments:
            headerText = LM.get(L"header_comments");
            if (_commentsColumnLockedEnabled) {
                headerText += lockedSymbol;
            }
            break;
        case ColumnID::LastModified:
            headerText = LM.get(L"header_timestamp");
            break;
        default:
            continue; // Skip if it's not a sortable column
        }

        // Append sort symbol if the column is currently sorted
        auto sortIt = _columnSortOrder.find(columnID);
        if (sortIt != _columnSortOrder.end()) {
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

INT_PTR MultiReplace::onListNotify(LPARAM lParam)
{
    NMHDR* pnmh = reinterpret_cast<NMHDR*>(lParam);
    switch (pnmh->code) {
    case NM_CLICK:
    {
        NMITEMACTIVATE* pnmia = reinterpret_cast<NMITEMACTIVATE*>(lParam);
        int subItem = pnmia->iSubItem;
        int itemIndex = pnmia->iItem;

        // Guard against subItem 0 ambiguity (first column vs. invalid click area).
        if (itemIndex >= 0 && itemIndex < static_cast<int>(_replaceListData.size())) {
            ColumnID columnID = getColumnIDFromIndex(subItem);

            switch (columnID) {
            case ColumnID::DeleteButton:
                handleDeletion(pnmia);
                break;

            case ColumnID::Selection:
            {
                bool currentSelectionStatus = _replaceListData[itemIndex].isEnabled;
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
            if (_doubleClickEditsEnabled) {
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

        if (itemIndex < 0 || itemIndex >= static_cast<int>(_replaceListData.size()))
        {
            if (plvdi->item.pszText && plvdi->item.cchTextMax > 0)
                plvdi->item.pszText[0] = L'\0';
            return TRUE;
        }

        const ReplaceItemData& d = _replaceListData[itemIndex];

        // Fill text depending on which column is asking
        if (_columnIndices[ColumnID::FindCount] != -1 && subItem == _columnIndices[ColumnID::FindCount]) {
            if (d.findCount >= 0)
                (void)lstrcpynW(plvdi->item.pszText, std::to_wstring(d.findCount).c_str(), plvdi->item.cchTextMax);
            else
                plvdi->item.pszText[0] = L'\0';
        }
        else if (_columnIndices[ColumnID::ReplaceCount] != -1 && subItem == _columnIndices[ColumnID::ReplaceCount]) {
            if (d.replaceCount >= 0)
                (void)lstrcpynW(plvdi->item.pszText, std::to_wstring(d.replaceCount).c_str(), plvdi->item.cchTextMax);
            else
                plvdi->item.pszText[0] = L'\0';
        }
        else if (_columnIndices[ColumnID::Selection] != -1 && subItem == _columnIndices[ColumnID::Selection]) {
            (void)lstrcpynW(plvdi->item.pszText, d.isEnabled ? L"\u25A0" : L"\u2610", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::Find] != -1 && subItem == _columnIndices[ColumnID::Find]) {
            (void)lstrcpynW(plvdi->item.pszText, d.findText.c_str(), plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::Replace] != -1 && subItem == _columnIndices[ColumnID::Replace]) {
            (void)lstrcpynW(plvdi->item.pszText, d.replaceText.c_str(), plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::WholeWord] != -1 && subItem == _columnIndices[ColumnID::WholeWord]) {
            (void)lstrcpynW(plvdi->item.pszText, d.wholeWord ? L"\u2714" : L"", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::MatchCase] != -1 && subItem == _columnIndices[ColumnID::MatchCase]) {
            (void)lstrcpynW(plvdi->item.pszText, d.matchCase ? L"\u2714" : L"", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::FormulaSupport] != -1 && subItem == _columnIndices[ColumnID::FormulaSupport]) {
            (void)lstrcpynW(plvdi->item.pszText, d.formulaSupport ? L"\u2714" : L"", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::Extended] != -1 && subItem == _columnIndices[ColumnID::Extended]) {
            (void)lstrcpynW(plvdi->item.pszText, d.extended ? L"\u2714" : L"", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::Regex] != -1 && subItem == _columnIndices[ColumnID::Regex]) {
            (void)lstrcpynW(plvdi->item.pszText, d.regex ? L"\u2714" : L"", plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::Comments] != -1 && subItem == _columnIndices[ColumnID::Comments]) {
            (void)lstrcpynW(plvdi->item.pszText, d.comments.c_str(), plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::LastModified] != -1 && subItem == _columnIndices[ColumnID::LastModified]) {
            (void)lstrcpynW(plvdi->item.pszText, d.lastModified.c_str(), plvdi->item.cchTextMax);
        }
        else if (_columnIndices[ColumnID::DeleteButton] != -1 && subItem == _columnIndices[ColumnID::DeleteButton]) {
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
        ColumnID columnID = getColumnIDFromIndex(clickedColumn);

        if (columnID == ColumnID::Invalid) {
            // If no valid column is found, ignore the click
            return TRUE;
        }

        if (columnID == ColumnID::Selection) {
            setSelections(!_allSelected);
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
                    bool currentSelectionStatus = _replaceListData[iItem].isEnabled;
                    // Set the selection status to its opposite
                    setSelections(!currentSelectionStatus, true);
                }
                break;
            }
        }
        return TRUE;
    }
    }
    return FALSE;
}

// List rows: selection band, dimmed list, disabled entries, stripe at the left edge of modified rows
INT_PTR MultiReplace::onListCustomDraw(LPARAM lParam)
{
    LPNMLVCUSTOMDRAW lvcd = reinterpret_cast<LPNMLVCUSTOMDRAW>(lParam);
    switch (lvcd->nmcd.dwDrawStage) {
    case CDDS_PREPAINT:
        SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NOTIFYITEMDRAW);
        return TRUE;
    case CDDS_ITEMPREPAINT:
    {
        int idx = static_cast<int>(lvcd->nmcd.dwItemSpec);
        const bool validIdx = idx >= 0 && idx < static_cast<int>(_replaceListData.size());
        const COLORREF listText = ListView_GetTextColor(_replaceListView);
        COLORREF rowBack = ListView_GetBkColor(_replaceListView);
        LRESULT result = CDRF_DODEFAULT;

        // Without the focus, Notepad++'s dark mode fills selected rows nearly in the list's color: lay a band over it
        if (validIdx && GetFocus() != _replaceListView
            && ListView_GetItemState(_replaceListView, idx, LVIS_SELECTED) == LVIS_SELECTED
            && NppStyleKit::ThemeUtils::isDarkMode(g_nppData._nppHandle)) {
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
        bool dimList = !_useListEnabled && _keepListVisible;
        if (_altBypassActive && (_useListEnabled || _keepListVisible)) {
            dimList = !dimList;
        }
        if (!IsWindowEnabled(_replaceListView)) {
            dimList = true;
        }
        if (dimList) {
            lvcd->clrText = dimmedListTextColor(_listDimIntensity);
            lvcd->clrTextBk = rowBack;
            SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NEWFONT | CDRF_NOTIFYPOSTPAINT);
            return TRUE;
        }

        if (validIdx && _replaceListData[idx].isDirty) {
            result |= CDRF_NOTIFYPOSTPAINT;
        }
        // Disabled entries are dimmed cell by cell, selected or not; the delete button keeps the row's color
        if (validIdx && !_replaceListData[idx].isEnabled) {
            _disabledRow = { lvcd->clrText, lvcd->clrTextBk, EditorPalette::dimmed(listText, rowBack) };
            result |= CDRF_NOTIFYSUBITEMDRAW;
        }
        SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, result);
        return TRUE;
    }
    case CDDS_ITEMPREPAINT | CDDS_SUBITEM:
    {
        const bool deleteButton = lvcd->iSubItem == _columnIndices[ColumnID::DeleteButton];
        lvcd->clrText = deleteButton ? _disabledRow.text : _disabledRow.dimmed;
        lvcd->clrTextBk = _disabledRow.back;
        SetWindowLongPtr(_hSelf, DWLP_MSGRESULT, CDRF_NEWFONT);
        return TRUE;
    }
    case CDDS_ITEMPOSTPAINT:
    {
        int idx = static_cast<int>(lvcd->nmcd.dwItemSpec);
        if (idx >= 0 && idx < static_cast<int>(_replaceListData.size()) && _replaceListData[idx].isDirty) {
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
    return FALSE;
}

#pragma endregion

#pragma region ListView Dialog

void MultiReplace::showColumnVisibilityMenu(HWND hWnd, POINT pt) {
    // Figure out which header column was right-clicked so the menu
    // can offer a context-sensitive Lock/Unlock entry. _targetedLockColumn
    // is stashed for the command handler to pick up.
    _targetedLockColumn = ColumnID::Invalid;
    HWND hHeader = ListView_GetHeader(_replaceListView);
    if (hHeader) {
        HDHITTESTINFO hti = {};
        hti.pt = pt;
        ScreenToClient(hHeader, &hti.pt);
        const int itemIdx = static_cast<int>(SendMessage(hHeader, HDM_HITTEST, 0, (LPARAM)&hti));
        if (itemIdx >= 0) {
            _targetedLockColumn = getColumnIDFromIndex(itemIdx);
        }
    }

    // Create a popup menu
    HMENU hMenu = CreatePopupMenu();

    // Add menu items with checkmarks based on current visibility
    AppendMenu(hMenu, MF_STRING | (_isFindCountVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_FIND_COUNT, LM.getLPCW(L"header_find_count"));
    AppendMenu(hMenu, MF_STRING | (_isReplaceCountVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_REPLACE_COUNT, LM.getLPCW(L"header_replace_count"));
    AppendMenu(hMenu, MF_STRING | (_isCommentsColumnVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_COMMENTS, LM.getLPCW(L"header_comments"));
    AppendMenu(hMenu, MF_STRING | (_isTimestampColumnVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_TIMESTAMP, LM.getLPCW(L"header_timestamp"));
    AppendMenu(hMenu, MF_STRING | (_isDeleteButtonVisible ? MF_CHECKED : MF_UNCHECKED), IDM_TOGGLE_DELETE, LM.getLPCW(L"header_delete_button"));
    AppendMenu(hMenu, MF_SEPARATOR, 0, NULL);

    // Context-sensitive Lock entry. Only shown when the right-clicked
    // column is one of the three lockable dynamic columns (Find,
    // Replace, Comments). Label includes the column name, checkmark
    // reflects the lock state.
    bool isLockable = false;
    bool isLocked = false;
    std::wstring columnName;
    switch (_targetedLockColumn) {
    case ColumnID::Find:
        isLockable = true;
        isLocked = _findColumnLockedEnabled;
        columnName = LM.get(L"header_find");
        break;
    case ColumnID::Replace:
        isLockable = true;
        isLocked = _replaceColumnLockedEnabled;
        columnName = LM.get(L"header_replace");
        break;
    case ColumnID::Comments:
        isLockable = true;
        isLocked = _commentsColumnLockedEnabled;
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

#pragma region Contextmenu List

void MultiReplace::toggleBooleanAt(int itemIndex, ColumnID columnID) {
    if (itemIndex < 0 || itemIndex >= static_cast<int>(_replaceListData.size())) {
        return; // invalid row
    }

    ReplaceItemData originalData = _replaceListData[itemIndex];
    ReplaceItemData newData = originalData;

    switch (columnID) {
    case ColumnID::Selection:
        newData.isEnabled = !newData.isEnabled;
        break;

    case ColumnID::WholeWord:
        // Ping-pong: if regex is on, turn it off, then toggle whole-word
        if (originalData.regex) {
            newData.regex = false;
        }
        newData.wholeWord = !originalData.wholeWord;
        break;

    case ColumnID::MatchCase:
        newData.matchCase = !newData.matchCase;
        break;

    case ColumnID::FormulaSupport:
        newData.formulaSupport = !newData.formulaSupport;
        break;

    case ColumnID::Extended:
        newData.extended = !newData.extended;
        if (newData.extended) {
            // Extended and Regex are mutually exclusive
            newData.regex = false;
        }
        break;

    case ColumnID::Regex:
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

    if (columnID == ColumnID::Selection)
        updateHeaderSelection();
}

void MultiReplace::editTextAt(int itemIndex, ColumnID columnID) {
    // Determine column index and validate
    int column = getColumnIndexFromID(columnID);
    if (column == -1)
        return;

    // Suppress hover text and disable tooltips
    _isHoverTextSuppressed = true;
    DWORD extendedStyle = ListView_GetExtendedListViewStyle(_replaceListView);
    extendedStyle &= ~LVS_EX_INFOTIP;
    ListView_SetExtendedListViewStyle(_replaceListView, extendedStyle);

    // Subitem rect from ListView (scroll position handled automatically)
    // Note: ListView_GetSubItemRect works correctly for column >= 1
    // Editable columns (Find, Replace, Comments) are always at index >= 1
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
    _hwndEdit = CreateWindowEx(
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
    _hwndExpandBtn = CreateWindowEx(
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
        SendMessage(_hwndExpandBtn, WM_SETFONT, reinterpret_cast<WPARAM>(font(FontRole::Bold2)), TRUE);
    }

    // Set the initial text of the edit control
    const std::wstring* src = nullptr;
    if (itemIndex >= 0 && itemIndex < static_cast<int>(_replaceListData.size())) {
        switch (columnID) {
        case ColumnID::Find:    src = &_replaceListData[itemIndex].findText;    break;
        case ColumnID::Replace: src = &_replaceListData[itemIndex].replaceText; break;
        case ColumnID::Comments:     src = &_replaceListData[itemIndex].comments;    break;
        default: break;
        }
    }
    SetWindowTextW(_hwndEdit, (src ? src->c_str() : L""));

    // Get the ListView font and set it for the Edit control
    HFONT hListViewFont = reinterpret_cast<HFONT>(SendMessage(_replaceListView, WM_GETFONT, 0, 0));
    if (hListViewFont) {
        SendMessage(_hwndEdit, WM_SETFONT, reinterpret_cast<WPARAM>(hListViewFont), TRUE);
    }

    // Focus the edit control and select all its text
    SetFocus(_hwndEdit);
    SendMessage(_hwndEdit, EM_SETSEL, 0, -1);

    // Subclass the edit control for custom keyboard handling
    SetWindowSubclass(_hwndEdit, editControlSubclassProc, 1, (DWORD_PTR)this);

    // Store the editing state
    _editingItemIndex = itemIndex;
    _editingColumnIndex = column;
    _editingColumnID = columnID;
    _editIsExpanded = false; // Initial state is collapsed
}

void MultiReplace::closeEditField(bool commitChanges)
{
    // Reentrancy guard: DestroyWindow(_hwndEdit) can re-enter via WM_KILLFOCUS
    // before _hwndEdit is cleared, so this check must precede the _hwndEdit test.
    if (_isClosingEdit) return;

    if (!_hwndEdit) return;

    // RAII: clear the guard on every exit path.
    struct ClosingGuard {
        bool& _flag;
        explicit ClosingGuard(bool& f) : _flag(f) { _flag = true; }
        ~ClosingGuard() { _flag = false; }
        ClosingGuard(const ClosingGuard&) = delete;
        ClosingGuard& operator=(const ClosingGuard&) = delete;
    } closingGuard(_isClosingEdit);

    if (commitChanges &&
        _editingColumnID != ColumnID::Invalid &&
        _editingItemIndex >= 0 &&
        _editingItemIndex < static_cast<int>(_replaceListData.size()))
    {
        // Read edited text dynamically
        int len = GetWindowTextLengthW(_hwndEdit);
        std::wstring newText;
        if (len > 0) {
            newText.resize(static_cast<size_t>(len) + 1, L'\0');
            int written = GetWindowTextW(_hwndEdit, &newText[0], len + 1);
            if (written < 0) written = 0;
            if (!newText.empty() && newText.back() == L'\0') newText.pop_back();
            newText.resize(static_cast<size_t>(written));
        }
        else {
            newText.clear();
        }

        // Prepare old/new data
        ReplaceItemData originalData = _replaceListData[_editingItemIndex];
        ReplaceItemData newData = originalData;
        bool hasChanged = false;

        switch (_editingColumnID) {
        case ColumnID::Find:
            if (originalData.findText != newText) {
                newData.findText = std::move(newText);
                hasChanged = true;
            }
            break;

        case ColumnID::Replace:
            if (originalData.replaceText != newText) {
                newData.replaceText = std::move(newText);
                hasChanged = true;
            }
            break;

        case ColumnID::Comments:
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
    DestroyWindow(_hwndEdit);
    _hwndEdit = nullptr;
    if (_hwndExpandBtn && IsWindow(_hwndExpandBtn)) {
        DestroyWindow(_hwndExpandBtn);
        _hwndExpandBtn = nullptr;
    }
    _editIsExpanded = false;
    _editingItemIndex = -1;
    _editingColumnIndex = -1;
    _editingColumnID = ColumnID::Invalid;

    if (_isHoverTextSuppressed) {
        _isHoverTextSuppressed = false;
        if (_isHoverTextEnabled) {
            DWORD es = ListView_GetExtendedListViewStyle(_replaceListView);
            es |= LVS_EX_INFOTIP;
            ListView_SetExtendedListViewStyle(_replaceListView, es);
        }
    }
}

LRESULT CALLBACK MultiReplace::editControlSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData) {
    // Access the instance of MultiReplace
    MultiReplace* pThis = reinterpret_cast<MultiReplace*>(dwRefData);

    switch (msg) {
    case WM_KEYDOWN:
        if (wParam == VK_ESCAPE || wParam == VK_TAB) {
            pThis->closeEditField(true);
            RemoveWindowSubclass(hwnd, editControlSubclassProc, uIDSubclass);
            return 0;
        }
        break;

    case WM_KILLFOCUS:
    {
        HWND newFocus = GetFocus();
        if (newFocus == _hwndExpandBtn) {
            return 0;
        }

        pThis->closeEditField(true);
        RemoveWindowSubclass(hwnd, editControlSubclassProc, uIDSubclass);
        return 0;
    }

    }
    return DefSubclassProc(hwnd, msg, wParam, lParam);
}

LRESULT CALLBACK MultiReplace::listViewSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData)
{
    // Retrieve the 'this' pointer from the safe reference data, not from GWLP_USERDATA.
    MultiReplace* pThis = reinterpret_cast<MultiReplace*>(dwRefData);

    // Defensive: invalid pointer -> fall back to the default procedure.
    if (!pThis || !IsWindow(pThis->_hSelf)) {
        return DefSubclassProc(hwnd, msg, wParam, lParam);
    }

    // Handle WM_NCDESTROY to remove the subclass before the window is finally destroyed.
    if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(hwnd, &MultiReplace::listViewSubclassProc, uIDSubclass);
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
        if (pThis->_hwndEdit) {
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
        std::vector<ColumnID> previousOrder = pThis->_columnOrder;
        pThis->syncColumnOrderFromHeader();
        if (!pThis->validateColumnOrder(pThis->_columnOrder)) {
            // Invalid order - revert and rebuild. Widths are stable
            // across column-order changes, so keep the stored values.
            pThis->_columnOrder = previousOrder;
            pThis->createListViewColumns(WidthMode::UseStored);
            ListView_SetItemCountEx(pThis->_replaceListView,
                static_cast<int>(pThis->_replaceListData.size()), LVSICF_NOINVALIDATEALL);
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
            if (pThis->_hwndEdit && (code == HDN_ITEMCLICKW || code == HDN_ITEMCLICKA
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
                case ColumnID::Selection:
                case ColumnID::WholeWord:
                case ColumnID::MatchCase:
                case ColumnID::FormulaSupport:
                case ColumnID::Extended:
                case ColumnID::Regex:
                case ColumnID::LastModified:
                case ColumnID::DeleteButton:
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
                if (clickedColumn == pThis->_columnIndices[ColumnID::Find]) {
                    pThis->_findColumnLockedEnabled = !pThis->_findColumnLockedEnabled;
                    pThis->updateHeaderSortDirection();
                }
                else if (clickedColumn == pThis->_columnIndices[ColumnID::Replace]) {
                    pThis->_replaceColumnLockedEnabled = !pThis->_replaceColumnLockedEnabled;
                    pThis->updateHeaderSortDirection();
                }
                else if (clickedColumn == pThis->_columnIndices[ColumnID::Comments]) {
                    pThis->_commentsColumnLockedEnabled = !pThis->_commentsColumnLockedEnabled;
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
                if (pThis->_hwndEdit) {
                    pThis->closeEditField(true);
                }

                // Defer the tooltip update until the column resize finishes
                SetTimer(hwnd, 1, 100, nullptr);  // Timer ID 1, 100ms delay

            }
        }
        break;
    }

    case WM_MOUSEMOVE: {

        if (!pThis->_isHoverTextEnabled || pThis->_isHoverTextSuppressed) {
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
            if (currentRow != pThis->_lastTooltipRow || currentSubItem != pThis->_lastTooltipSubItem ||
                abs(pt.x - pThis->_lastMouseX) > 5 || abs(pt.y - pThis->_lastMouseY) > 5) {

                pThis->_lastTooltipRow = currentRow;
                pThis->_lastTooltipSubItem = currentSubItem;
                pThis->_lastMouseX = pt.x;
                pThis->_lastMouseY = pt.y;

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
        // Alt+Up/Down handled globally by msgFilterHookProc (focus-independent)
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
            if (!pThis->_isHoverTextEnabled || pThis->_isHoverTextSuppressed) {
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
        WORD wID = LOWORD(wParam);
        WORD wEvent = HIWORD(wParam);

        if (wID == ID_EDIT_EXPAND_BUTTON && wEvent == BN_CLICKED) {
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
    if (!_hwndEdit || !_hwndExpandBtn)
        return;

    // Button dimensions (must match editTextAt)
    const int EXPAND_BTN_WIDTH = 20;
    const int EXPAND_BTN_Y_OFFSET = -1;
    const int EXPAND_BTN_HEIGHT_EXTRA = 2;

    // Get current position and size of the edit control in ListView coordinates
    RECT rc;
    GetWindowRect(_hwndEdit, &rc);
    POINT ptLT = { rc.left, rc.top };
    POINT ptRB = { rc.right, rc.bottom };
    MapWindowPoints(nullptr, _replaceListView, &ptLT, 1);
    MapWindowPoints(nullptr, _replaceListView, &ptRB, 1);

    int curWidth = ptRB.x - ptLT.x;
    int curHeight = ptRB.y - ptLT.y;

    // Calculate new height (expand or collapse)
    int newHeight;
    if (_editIsExpanded) {
        newHeight = curHeight / _editFieldSize; // Collapse
        SetWindowText(_hwndExpandBtn, L"↓");
    }
    else {
        newHeight = curHeight * _editFieldSize; // Expand
        SetWindowText(_hwndExpandBtn, L"↑");
    }
    _editIsExpanded = !_editIsExpanded;

    // Set the _hBoldFont2 to the expand/collapse button
    SendMessage(_hwndExpandBtn, WM_SETFONT, reinterpret_cast<WPARAM>(font(FontRole::Bold2)), TRUE);

    // Update position and size of edit control and button
    MoveWindow(_hwndEdit, ptLT.x, ptLT.y, curWidth, newHeight, TRUE);
    MoveWindow(_hwndExpandBtn, ptLT.x + curWidth, ptLT.y + EXPAND_BTN_Y_OFFSET, sx(EXPAND_BTN_WIDTH), newHeight + EXPAND_BTN_HEIGHT_EXTRA, TRUE);

    // Bring controls to the top and ensure edit has focus
    SetWindowPos(_hwndEdit, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
    SetWindowPos(_hwndExpandBtn, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
    SetFocus(_hwndEdit);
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

// The list's context menu called from the keyboard: it acts on the Find cell of the focused row and opens below it
void MultiReplace::contextMenuPointsFromKeyboard(POINT& ptClick, POINT& ptMenu) const {
    RECT client{};
    GetClientRect(_replaceListView, &client);
    ptClick = { client.left, client.top };   // without a row: the corner of the list, no row under it
    ptMenu = ptClick;

    int row = ListView_GetNextItem(_replaceListView, -1, LVNI_FOCUSED);
    if (row == -1) row = ListView_GetNextItem(_replaceListView, -1, LVNI_SELECTED);
    if (row != -1) {
        ListView_EnsureVisible(_replaceListView, row, FALSE);
        RECT cell{}, visible{};
        if (ListView_GetSubItemRect(_replaceListView, row, getColumnIndexFromID(ColumnID::Find), LVIR_LABEL, &cell)
            && IntersectRect(&visible, &cell, &client)) {
            ptClick = { (visible.left + visible.right) / 2, (visible.top + visible.bottom) / 2 };
            ptMenu = { visible.left, visible.bottom };
        }
    }
    ClientToScreen(_replaceListView, &ptClick);
    ClientToScreen(_replaceListView, &ptMenu);
}

// The row and the column under a point of the list. The list answers itself, so dragged columns and scrolling count
MultiReplace::ListCell MultiReplace::listCellAt(POINT ptClient) const {
    LVHITTESTINFO row = {}, cell = {};
    row.pt = cell.pt = ptClient;
    ListCell result;
    result.item = ListView_HitTest(_replaceListView, &row);
    if (ListView_SubItemHitTest(_replaceListView, &cell) != -1) result.column = cell.iSubItem;
    return result;
}

MenuState MultiReplace::checkMenuConditions(POINT ptScreen) {
    MenuState state;

    // Convert screen coordinates to client coordinates
    POINT ptClient = ptScreen;
    ScreenToClient(_replaceListView, &ptClient);

    const ListCell clicked = listCellAt(ptClient);
    state.clickedOnItem = (clicked.item != -1);

    // Map the clicked column to ColumnID, using a direct lookup in _columnIndices
    ColumnID columnID = (clicked.column != -1) ? getColumnIDFromIndex(clicked.column) : ColumnID::Invalid;

    // Enable editing if the clicked column is editable and currently visible
    state.canEdit = state.clickedOnItem && (
        columnID == ColumnID::Selection ||
        columnID == ColumnID::WholeWord ||
        columnID == ColumnID::MatchCase ||
        columnID == ColumnID::FormulaSupport ||
        columnID == ColumnID::Extended ||
        columnID == ColumnID::Regex ||
        columnID == ColumnID::Find ||
        columnID == ColumnID::Replace ||
        columnID == ColumnID::Comments
        );

    // Rest of the checks remain the same
    state.listNotEmpty = (ListView_GetItemCount(_replaceListView) > 0);
    state.canPaste = canPasteFromClipboard();
    state.hasSelection = (ListView_GetSelectedCount(_replaceListView) > 0);

    unsigned int enabledCount = 0, disabledCount = 0;

    int itemIndex = -1;
    while ((itemIndex = ListView_GetNextItem(_replaceListView, itemIndex, LVNI_SELECTED)) != -1) {
        auto& itemData = _replaceListData[itemIndex];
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
    const ListCell clicked = listCellAt(pt);
    ColumnID columnID = (clicked.column != -1) ? getColumnIDFromIndex(clicked.column) : ColumnID::Invalid;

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
        if (columnID == ColumnID::Find ||
            columnID == ColumnID::Replace ||
            columnID == ColumnID::Comments) {
            editTextAt(clicked.item, columnID);
        }
        else if (columnID == ColumnID::Selection ||
            columnID == ColumnID::WholeWord ||
            columnID == ColumnID::MatchCase ||
            columnID == ColumnID::FormulaSupport ||
            columnID == ColumnID::Extended ||
            columnID == ColumnID::Regex) {
            toggleBooleanAt(clicked.item, columnID);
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

        int msgBoxID = MessageBox(g_nppData._nppHandle, confirmationMessage.c_str(), LM.get(L"msgbox_title_confirm").c_str(), MB_ICONWARNING | MB_YESNO);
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
            const ReplaceItemData& item = _replaceListData[i];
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
    if (!_useListEnabled && !_keepListVisible) {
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
    const ControlInfo& listInfo = _ctrlMap[IDC_REPLACE_LIST];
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
    const ControlInfo& listInfo = _ctrlMap[IDC_REPLACE_LIST];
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
        const ReplaceItemData& item = _replaceListData[static_cast<size_t>(i)];
        return ListSearch::fold(item.findText).find(needle) != std::wstring::npos
            || ListSearch::fold(item.replaceText).find(needle) != std::wstring::npos
            || ListSearch::fold(item.comments).find(needle) != std::wstring::npos;
    };

    // From the selected entry on
    const int startIdx = ListView_GetNextItem(_replaceListView, -1, LVNI_SELECTED);
    const ListSearch::Found hit = ListSearch::find(static_cast<int>(_replaceListData.size()), startIdx, forward, matches);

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
    if (listIndex >= _replaceListData.size() || _replaceListData[listIndex].findText.empty()) return;

    // Ensure we read cursor position from the correct editor view
    pointerToScintilla();

    const auto& item = _replaceListData[listIndex];

    // 2. Collect matching hits from ALL files within the active search block.
    //    Filtered on findText + searchFlags to show only hits for THIS list entry.
    struct MatchRange {
        Sci_Position start; Sci_Position length; int docLine; int flags;
        size_t hitIdx; std::string filePathUTF8; bool isCurrentDoc;
    };
    std::vector<MatchRange> ranges;

    ResultDock& dock = ResultDock::instance();
    const auto& allHits = dock.hits();

    // Current document path (for same-file vs cross-file distinction)
    wchar_t curPath[MAX_PATH] = {};
    ::SendMessage(g_nppData._nppHandle, NPPM_GETFULLCURRENTPATH, MAX_PATH, reinterpret_cast<LPARAM>(curPath));
    std::string curPathUTF8 = Encoding::wstringToUTF8(curPath);

    // Expected item-identity flags for this list entry. We only compare the
    // user-facing option bits (wholeWord, matchCase, regex). The execution
    // flags Notepad++ adds (POSIX, EMPTYMATCH_*, SKIPCRLFASONE) depend on
    // the operation type (Find All vs Replace All) and are not part of the
    // hit's identity, so we mask them out for the comparison.
    constexpr int IDENTITY_MASK = SCFIND_WHOLEWORD | SCFIND_MATCHCASE | SCFIND_REGEXP;
    const int itemFlags = buildSearchFlags(item.wholeWord, item.matchCase, item.regex,
        /*dotMatchesNL=*/false, /*isReplaceAll=*/false)
        & IDENTITY_MASK;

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
        const bool isCurDoc = pathsEqualUTF8(hit.fullPathUTF8, curPathUTF8);

        for (const ResultDock::RowMatch& m : hit.matches)
        {
            if (!m.findTextW || *m.findTextW != item.findText)
                continue;
            if ((m.searchFlags & IDENTITY_MASK) != itemFlags)
                continue;
            int line = (hit.docLine >= 0) ? hit.docLine
                : (isCurDoc ? static_cast<int>(send(SCI_LINEFROMPOSITION, m.pos, 0)) : -1);
            ranges.push_back({ m.pos, m.length, line, m.searchFlags, i, hit.fullPathUTF8, isCurDoc });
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
            if (!ResultDock::switchAndJump(std::move(target))) {
                showStatusMessage(LM.get(L"status_unable_to_open_file", { Encoding::utf8ToWString(r.filePathUTF8) }), MessageStatus::Error);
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
    if (columnID == ColumnID::Find || columnID == ColumnID::Replace || columnID == ColumnID::Comments) {
        editTextAt(itemIndex, columnID);
    }
    else if (columnID == ColumnID::FindCount) {
        jumpToNextMatchInEditor(static_cast<size_t>(itemIndex));
    }
    else if (columnID == ColumnID::Selection ||
        columnID == ColumnID::WholeWord ||
        columnID == ColumnID::MatchCase ||
        columnID == ColumnID::FormulaSupport ||
        columnID == ColumnID::Extended ||
        columnID == ColumnID::Regex) {
        toggleBooleanAt(itemIndex, columnID);
    }
}

#pragma endregion
