// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2026 Thomas Knoefel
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

#include "SearchCore.h"

#include "Encoding.h"
#include "ExtendedEscapes.h"
#include "NumberRanges.h"
#include "OnePassHits.h"
#include "engine/IFormulaEngine.h"

#include <algorithm>
#include <limits>
#include <utility>

// ---------------------------------------------------------------------
// Text on its way into the document
// ---------------------------------------------------------------------

std::string SearchCore::convertAndExtendW(const std::wstring& input, bool extended, unsigned int targetCodepage)
{
    if (!extended)                          // fast path - no escapes
        return Encoding::wstringToBytes(input, targetCodepage);

    return Encoding::wstringToBytes(ExtendedEscapes::expand(input), targetCodepage);
}

std::string SearchCore::convertAndExtendW(const std::wstring& input, bool extended) const
{
    return convertAndExtendW(input, extended, static_cast<unsigned int>(_target.sci.codepage()));
}

// Replacement text on its way into the document. With strict
// (Replace in Files on an open document) a conversion that does not round-trip
// through the target codepage is reported in lossy; the caller flags the
// insertion so the document can be rolled back instead of keeping substitutes.
std::string SearchCore::convertReplacementW(const std::wstring& input, bool extended, unsigned int targetCodepage, bool strict, bool& lossy)
{
    std::string bytes = convertAndExtendW(input, extended, targetCodepage);
    lossy = false;
    if (strict && targetCodepage != SC_CP_UTF8) {
        const std::wstring expanded = Encoding::utf8ToWString(convertAndExtendW(input, extended, SC_CP_UTF8));
        lossy = (Encoding::bytesToWString(bytes, targetCodepage) != expanded);
    }
    return bytes;
}

// ---------------------------------------------------------------------
// The selection and where a run starts
// ---------------------------------------------------------------------

SelectionInfo SearchCore::getSelectionInfo(bool isBackward) const {
    // Get the number of selections
    sptr_t selectionCount = send(SCI_GETSELECTIONS, 0, 0);
    Sci_Position selectedStart = 0;
    Sci_Position correspondingEnd = 0;
    std::vector<SelectionRange> selections; // Store all selections for sorting

    // Only selected text counts: a block is empty on its short lines, an added caret is empty too
    for (sptr_t i = 0; i < selectionCount; ++i) {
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

SelectionInfo SearchCore::getCurrentSelectionInfo() const {
    // The selection Notepad++ works from: the main one of several, a block as a whole
    const Sci_Position start = static_cast<Sci_Position>(send(SCI_GETSELECTIONSTART, 0, 0));
    const Sci_Position end = static_cast<Sci_Position>(send(SCI_GETSELECTIONEND, 0, 0));
    return SelectionInfo{ start, end, end - start };
}

bool SearchCore::hasAnyNonEmptySelection() const {
    // Iterates ALL Scintilla sub-selections: a rectangular selection
    // exposes one sub-selection per covered line, some zero-length
    // when a line is shorter than the rect width. Probing only
    // sub-selection 0 misses that case.
    const sptr_t count = send(SCI_GETSELECTIONS, 0, 0);
    for (sptr_t i = 0; i < count; ++i) {
        const Sci_Position s = send(SCI_GETSELECTIONNSTART, i, 0);
        const Sci_Position e = send(SCI_GETSELECTIONNEND, i, 0);
        if (s != e) return true;
    }
    return false;
}

Sci_Position SearchCore::computeAllStartPos(const SearchContext& context, bool wrapEnabled, bool fromCursorEnabled) const
{
    if (context.isSelectionMode) {
        if (context.useStoredSelections && !_target.area.empty()) {
            return static_cast<Sci_Position>(_target.area.front().start);
        }
        SelectionInfo selInfo = getSelectionInfo(false);
        return selInfo.startPos;
    }
    // A run from the cursor includes selected text: it begins at the selection start
    return wrapEnabled ? 0 : (fromCursorEnabled ? getCurrentSelectionInfo().startPos : 0);
}

void SearchCore::adjustSelectionScope(Sci_Position replacePos, Sci_Position oldLen, Sci_Position newLen) {
    if (_target.area.empty()) return;

    Sci_Position delta = newLen - oldLen;
    if (delta == 0) return;

    Sci_Position replaceEnd = replacePos + oldLen;

    for (auto& range : _target.area) {
        if (replaceEnd <= range.start) {
            range.start += delta;
            range.end += delta;
        }
        else if (replacePos < range.end) {
            range.end += delta;
        }
    }
}

// ---------------------------------------------------------------------
// Search
// ---------------------------------------------------------------------

SearchResult SearchCore::performSingleSearch(const SearchContext& context, SelectionRange range, sptr_t regionEnd, bool isBackward)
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
        sptr_t textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<sptr_t>(buf.data()));

        if (textLength < 0) textLength = 0;
        if (static_cast<size_t>(textLength) >= cap)
            textLength = static_cast<sptr_t>(cap - 1);

        buf.resize(static_cast<size_t>(textLength));
        result.foundText = std::move(buf);
    }

    // Highlight the match if required by context
    if (context.highlightMatch) {
        showMatch(pos, matchEnd);
    }

    return result;
}

// Forward-scan fallback: SCI_SEARCHINTARGET forces forward direction under
// SCFIND_REGEXP, so we scan forward and keep the rightmost match, validating
// each one against a re-search to the end of its region (selection range, column,
// else the document) to reject greedy hits clipped at the start position.
SearchResult SearchCore::performRegexBackwardFallback(const SearchContext& context, SelectionRange range, sptr_t regionEnd)
{
    const sptr_t scanEnd = range.start;
    const sptr_t checkEnd = (regionEnd >= 0) ? regionEnd : context.docLength;
    sptr_t pos = range.end;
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
        sptr_t textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<sptr_t>(buf.data()));
        if (textLength < 0) textLength = 0;
        if (static_cast<size_t>(textLength) >= cap) textLength = static_cast<sptr_t>(cap - 1);
        buf.resize(static_cast<size_t>(textLength));
        lastMatch.foundText = std::move(buf);
    }

    if (context.highlightMatch) {
        showMatch(lastMatch.pos, lastMatch.pos + lastMatch.length);
    }

    return lastMatch;
}

// Searches in Notepad++ while the window was open, like Smart Highlighting after a double-click, leave the view their options
// and captures. The match is found once more, an empty one right at the start too, so the run goes on as if nobody had searched.
void SearchCore::searchAgain(SearchContext context, sptr_t start, const SearchResult& match)
{
    context.retrieveFoundText = false;
    context.highlightMatch = false;
    for (const int flags : { context.searchFlags | static_cast<int>(SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART), context.searchFlags }) {
        send(SCI_SETSEARCHFLAGS, flags);
        const SearchResult again = performSearchForward(context, start);
        if (again.pos == match.pos && again.length == match.length) break;
    }
    send(SCI_SETSEARCHFLAGS, context.searchFlags);
}

SearchResult SearchCore::performSearchForward(const SearchContext& context, sptr_t start)
{
    bool isBackward = false;
    SelectionRange targetRange;
    SearchResult result;

    // Use cached mode states from the context to decide the search method
    if (context.isColumnMode && _target.columns.settings().isValid()) {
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

// The first search of a run over all matches, or the one that confirms a match. The regex engine holds back an empty match
// where the last search ended, as already found: here it may have been another entry's or the one of Find Next.
SearchResult SearchCore::performFirstSearch(const SearchContext& context, sptr_t start)
{
    if (!(context.searchFlags & SCFIND_REGEXP)) return performSearchForward(context, start);
    send(SCI_SETSEARCHFLAGS, context.searchFlags | SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART);
    const SearchResult result = performSearchForward(context, start);
    send(SCI_SETSEARCHFLAGS, context.searchFlags);
    return result;
}

SearchResult SearchCore::performSearchBackward(const SearchContext& context, sptr_t start)
{
    bool isBackward = true;
    SelectionRange targetRange;
    SearchResult result;

    if (context.isColumnMode && _target.columns.settings().isValid()) {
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

SearchResult SearchCore::performSearchSelection(const SearchContext& context, sptr_t start, bool isBackward) {
    SearchResult result;
    SelectionRange targetRange;
    std::vector<SelectionRange> selections;

    if (context.useStoredSelections && !_target.area.empty()) {
        selections = _target.area;
    }
    else {
        sptr_t selectionCount = send(SCI_GETSELECTIONS, 0, 0);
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

SearchResult SearchCore::performSearchColumn(const SearchContext& context, sptr_t start, bool isBackward)
{
    SearchResult result;
    SelectionRange targetRange;

    // Identify column start information based on the starting position
    ColumnInfo columnInfo = _target.columns.columnAt(_target.sci, start);
    sptr_t startLine = columnInfo.startLine;
    size_t startColumnIndex = columnInfo.startColumnIndex;
    sptr_t totalLines = columnInfo.totalLines;

    // Set line iteration based on search direction
    sptr_t line = startLine;
    while (isBackward ? (line >= 0) : (line < totalLines)) {
        // Avoid out-of-bounds access: lines not read
        if (line >= static_cast<sptr_t>(_target.columns.lines().size())) {
            break;
        }

        // Retrieve local info for the line
        const auto& lineInfo = _target.columns.lines()[line];
        const auto& linePositions = lineInfo.positions;
        size_t totalColumns = linePositions.size() + 1;

        // Calculate absolute line start and end
        sptr_t lineStartPos = send(SCI_POSITIONFROMLINE, line, 0);
        sptr_t lineEndPos = lineStartPos + lineInfo.lineLength;

        // Set column iteration range and step based on direction
        size_t column = isBackward ? (line == startLine ? startColumnIndex : totalColumns) : startColumnIndex;
        size_t endColumnIdx = isBackward ? 1 : totalColumns;
        int columnStep = isBackward ? -1 : 1;

        // Iterate over columns in the specified direction
        for (; (isBackward ? (column >= endColumnIdx) : (column <= endColumnIdx)); column += columnStep) {
            // Skip columns that are not picked (before bounds calculation)
            if (_target.columns.settings().columns.find(static_cast<int>(column)) == _target.columns.settings().columns.end()) {
                continue;
            }

            sptr_t startColumn = 0;
            sptr_t endColumn = 0;

            // Define absolute start of this column
            if (column == 1) {
                startColumn = lineStartPos;
            }
            else {
                startColumn = lineStartPos
                    + lineInfo.positions[column - 2].offsetInLine
                    + _target.columns.settings().delimiterLength;
            }

            // Define absolute end of this column
            if (column == totalColumns) {
                endColumn = lineEndPos;
            }
            else {
                endColumn = lineStartPos + lineInfo.positions[column - 1].offsetInLine;
            }

            // A backward regex hit ends inside its column
            const sptr_t columnEnd = endColumn;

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

// The nearest match of any entry, the upper one on a tie. The entry that has just replaced the match before cursorPos does not
// find an empty one right behind it, as in Replace All.
SearchResult SearchCore::performListSearchForward(const std::vector<ReplaceItemData>& list, sptr_t cursorPos, size_t& closestMatchIndex, const SearchContext& context, size_t replacedEntry) {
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

        SearchResult result = performFirstSearch(localContext, cursorPos);
        if (i == replacedEntry && result.pos == cursorPos && result.length == 0) {
            const Sci_Position next = advanceAfterMatch(result);
            result = (next > cursorPos) ? performFirstSearch(localContext, next) : SearchResult{};
        }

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
            sptr_t textLength = send(SCI_GETTARGETTEXT, 0, reinterpret_cast<sptr_t>(buf.data()));
            if (textLength < 0) textLength = 0;
            if (static_cast<size_t>(textLength) >= cap) textLength = static_cast<sptr_t>(cap - 1);
            buf.resize(static_cast<size_t>(textLength));
            closestMatch.foundText = std::move(buf);
        }

        if (context.highlightMatch) {
            showMatch(closestMatch.pos, closestMatch.pos + closestMatch.length);
        }
    }

    return closestMatch;
}

Sci_Position SearchCore::advanceAfterMatch(const SearchResult& r) const {
    if (r.length > 0) return r.pos + r.length;
    const Sci_Position after = static_cast<Sci_Position>(send(SCI_POSITIONAFTER, r.pos, 0));
    const Sci_Position next = (after > r.pos) ? after : (r.pos + 1);
    const Sci_Position docLen = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    return (next > docLen) ? docLen : next;
}

Sci_Position SearchCore::ensureForwardProgress(Sci_Position candidate, const SearchResult& last) const {
    if (candidate > last.pos) return candidate;
    const Sci_Position after = static_cast<Sci_Position>(send(SCI_POSITIONAFTER, last.pos, 0));
    const Sci_Position next = (after > last.pos) ? after : (last.pos + 1);
    const Sci_Position docLen = static_cast<Sci_Position>(send(SCI_GETLENGTH, 0, 0));
    return (next > docLen) ? docLen : next;
}

// ---------------------------------------------------------------------
// Formulas
// ---------------------------------------------------------------------

void SearchCore::fillFormulaVars(MultiReplaceEngine::FormulaVars& vars,
    Sci_Position matchPos,
    const std::string& foundText,
    int cnt, int lcnt,
    bool isColumnMode,
    int documentCodepage) const
{
    const Sci_Position currentLineIndex = static_cast<Sci_Position>(
        send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(matchPos), 0));
    const Sci_Position lineStartPos = static_cast<Sci_Position>(
        send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(currentLineIndex), 0));

    // File-level vars (FPATH/FNAME)
    if (!_target.filePath.empty() &&
        (_target.filePath.find('\\') != std::string::npos ||
            _target.filePath.find('/') != std::string::npos)) {
        vars.FPATH = _target.filePath;
    }
    else {
        vars.FPATH.clear();
    }
    vars.FNAME = _target.fileName;

    if (isColumnMode) {
        ColumnInfo columnInfo = _target.columns.columnAt(_target.sci, matchPos);
        vars.COL = static_cast<int>(columnInfo.startColumnIndex);
    }

    vars.CNT = cnt;
    vars.LCNT = lcnt;
    vars.APOS = matchPos + 1;
    vars.LINE = currentLineIndex + 1;
    vars.LPOS = matchPos - lineStartPos + 1;

    vars.MATCH = foundText;
    if (documentCodepage != SC_CP_UTF8) {
        vars.MATCH = Encoding::wstringToUTF8(
            Encoding::bytesToWString(vars.MATCH, documentCodepage));
    }
}

void SearchCore::fillCapturesForEngine(MultiReplaceEngine::FormulaVars& vars,
    int documentCodepage)
{
    vars.captures.clear();
    const int docCp = (documentCodepage >= 0)
        ? documentCodepage
        : static_cast<int>(send(SCI_GETCODEPAGE));

    for (int i = 1; i <= MAX_CAP_GROUPS; ++i) {
        sptr_t len = send(SCI_GETTAG, i);
        if (len < 0) { break; }

        std::string capVal;
        if (len > 0) {
            if (_tagBuffer.size() < static_cast<size_t>(len + 1)) {
                _tagBuffer.resize(len + 1);
            }
            _tagBuffer[0] = '\0';
            if (_target.sci.sendToWindow(SCI_GETTAG, i,
                reinterpret_cast<sptr_t>(_tagBuffer.data())) >= 0) {
                // Explicit length: a capture may contain an embedded NUL.
                capVal.assign(_tagBuffer.data(), static_cast<size_t>(len));
                if (docCp != SC_CP_UTF8) {
                    capVal = Encoding::wstringToUTF8(
                        Encoding::bytesToWString(capVal, docCp));
                }
            }
        }
        vars.captures.push_back(std::move(capVal));
    }
}

static MultiReplaceEngine::IFormulaEngine* engineOf(const RunState& run)
{
    return run.engine ? run.engine() : nullptr;
}

// Tells the engine which replace step follows, so it escapes its output for it
static MultiReplaceEngine::ReplaceMode replaceModeOf(const ReplaceItemData& item)
{
    if (item.regex) return MultiReplaceEngine::ReplaceMode::Regex;
    return item.extended ? MultiReplaceEngine::ReplaceMode::Extended : MultiReplaceEngine::ReplaceMode::Normal;
}

bool SearchCore::preProcessListForReplace(const std::vector<ReplaceItemData>& list, RunState& run)
{
    if (!list.empty()) {
        for (size_t i = 0; i < list.size(); ++i) {
            if (list[i].isEnabled && list[i].formulaSupport) {
                if (list[i].findText.empty()) {
                    if (run.showEntry) run.showEntry(i);
                    std::string localReplaceTextUTF8 = Encoding::wstringToUTF8(list[i].replaceText);

                    // Pre-compile the script once via the active engine.
                    auto* engine = engineOf(run);
                    if (!engine) {
                        return false;
                    }
                    run.formula = { &_target, i };
                    if (!engine->compile(localReplaceTextUTF8, i)) {
                        run.formula = {};
                        return false;
                    }

                    // No regex captures in this path (empty findText).
                    // Only file-level vars matter; everything else stays default.
                    MultiReplaceEngine::FormulaVars vars;
                    if (!_target.filePath.empty() &&
                        (_target.filePath.find('\\') != std::string::npos ||
                            _target.filePath.find('/') != std::string::npos)) {
                        vars.FPATH = _target.filePath;
                    }
                    vars.FNAME = _target.fileName;
                    vars.RULE = i;

                    MultiReplaceEngine::FormulaResult res = engine->execute(
                        localReplaceTextUTF8, vars, replaceModeOf(list[i]), -1);
                    run.formula = {};
                    if (!res.success) {
                        return false;
                    }
                }
            }
        }
    }
    return true;
}

// ---------------------------------------------------------------------
// Replace
// ---------------------------------------------------------------------

SearchCore::ReplaceOutcome SearchCore::replaceOne(const ReplaceItemData& itemData, const SelectionInfo& selection, SearchResult& searchResult, Sci_Position& newPos, size_t itemIndex, const SearchContext& context, RunState& run, int cnt, int lcnt, Sci_Position verifyFrom)
{
    // Get the document's codepage once at the beginning.
    int documentCodepage = _target.sci.codepage();
    noteMarkSource(itemData);

    // The match is confirmed by an independent search with the entry's own flags before anything is
    // written. It starts at the match, except where the caller knows the match is only visible from
    // the position it was searched from (\K, \G and lookbehind in the one-pass walk).
    const Sci_Position searchStart = verifyFrom >= 0 ? verifyFrom : selection.startPos;
    searchResult = verifyFrom >= 0 ? performSearchForward(context, searchStart) : performFirstSearch(context, searchStart);

    // Only proceed if the found match is exactly the same as the initial selection.
    if (searchResult.pos == selection.startPos && searchResult.length == selection.length) {
        bool skipReplace = false;

        if (itemIndex != SIZE_MAX) {
            run.document.count(itemIndex, 1);
            if (run.showEntry) run.showEntry(itemIndex);
        }

        {
            std::string finalReplaceText; // Will hold the final text in the document's native encoding.
            bool finalReplaceLossy = false;
            bool engineOutputIsRegexSafe = false;

            // --- Formula engine expansion ---
            if (itemData.formulaSupport) {
                auto* engine = engineOf(run);
                if (!engine) {
                    return ReplaceOutcome::FormulaFailed;
                }

                std::string scriptUTF8 = Encoding::wstringToUTF8(itemData.replaceText);

                MultiReplaceEngine::FormulaVars vars;
                fillFormulaVars(vars, searchResult.pos, searchResult.foundText,
                    cnt, lcnt, context.isColumnMode, documentCodepage);
                vars.RULE = itemIndex;
                if (itemData.regex) {
                    fillCapturesForEngine(vars, documentCodepage);
                }

                run.formula = { &_target, itemIndex, searchResult.pos, searchResult.length };
                MultiReplaceEngine::FormulaResult res = engine->execute(
                    scriptUTF8, vars, replaceModeOf(itemData), documentCodepage);
                const bool waited = run.formula.waited;
                run.formula = {};

                if (!res.success) {
                    return ReplaceOutcome::FormulaFailed;
                }
                if (waited) searchAgain(context, searchStart, searchResult);
                skipReplace = res.skip;
                engineOutputIsRegexSafe = res.outputIsRegexSafe;

                // Convert engine result (UTF-8) to the document codepage.
                finalReplaceText = convertReplacementW(
                    Encoding::utf8ToWString(res.output),
                    itemData.extended, documentCodepage, run.strictCodepage, finalReplaceLossy);
            }
            else {
                // Case without variables: convert once using the safe helper.
                finalReplaceText = convertReplacementW(itemData.replaceText, itemData.extended, documentCodepage, run.strictCodepage, finalReplaceLossy);
            }

            // --- Final Replacement Execution ---
            if (!skipReplace) {
                if (finalReplaceLossy) run.document.lossy = true;
                bool useRegexReplace = itemData.formulaSupport
                    ? engineOutputIsRegexSafe
                    : itemData.regex;
                newPos = useRegexReplace
                    ? performRegexReplace(finalReplaceText, searchResult.pos, searchResult.length)
                    : performReplace(finalReplaceText, searchResult.pos, searchResult.length);

                _target.columns.updateAfterReplace(_target.sci, searchResult.pos);

                Sci_Position newLen = newPos - searchResult.pos;
                if (context.isSelectionMode) {
                    adjustSelectionScope(searchResult.pos, searchResult.length, newLen);
                    if (_target.editor) _target.editor->frameArea();  // the replacement stays inside the frame
                }

                // Only skip advancing when we deleted a non-empty match:
                if (searchResult.length == 0 || newPos != searchResult.pos) {
                    newPos = ensureForwardProgress(newPos, searchResult);
                }

                send(SCI_SETSEL, newPos, newPos);
                if (itemIndex != SIZE_MAX) {
                    run.document.count(itemIndex, -2, 1);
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

bool SearchCore::replaceAll(const ReplaceItemData& itemData, int& findCount, int& replaceCount, Sci_Position startPos, size_t itemIndex, const RunOptions& options, RunState& run)
{
    // An empty Find never matches; an init entry already ran in preProcessListForReplace
    if (itemData.findText.empty()) {
        findCount = replaceCount = 0;
        return true;
    }

    // Get the document's codepage once at the beginning.
    const int documentCodepage = _target.sci.codepage();
    noteMarkSource(itemData);

    // --- Search bytes MUST match document codepage---
    SearchContext context;
    context.findText = convertAndExtendW(itemData.findText, itemData.extended);
    context.searchFlags = buildSearchFlags(itemData.wholeWord, itemData.matchCase, itemData.regex,
        /*dotMatchesNL=*/false, /*isReplaceAll=*/true);
    context.docLength = send(SCI_GETLENGTH, 0, 0);
    context.cachedCodepage = documentCodepage;
    context.isColumnMode = options.columnMode;
    context.isSelectionMode = options.inSelection;
    context.useStoredSelections = options.storedSelection;
    context.retrieveFoundText = itemData.formulaSupport;
    context.highlightMatch = false;

    send(SCI_SETSEARCHFLAGS, context.searchFlags);

    Sci_Position searchStart = startPos;
    SearchResult searchResult = performFirstSearch(context, searchStart);

    // --- Replace at matches---
    if (!options.matches.usable()) return false;
    const bool useMatchList = (options.matches.state == MatchSelection::State::Ready);
    const std::vector<NumberRanges::Range>& matchRanges = options.matches.ranges;

    // --- Prepare replacement text template (only if needed for engine) ---
    std::string luaTemplateUTF8;
    MultiReplaceEngine::IFormulaEngine* engine = nullptr;
    if (itemData.formulaSupport) {
        luaTemplateUTF8 = Encoding::wstringToUTF8(itemData.replaceText);
        engine = engineOf(run);
        if (!engine) {
            return false;
        }
        run.formula = { &_target, itemIndex };
        const bool compileOk = engine->compile(luaTemplateUTF8, itemIndex);
        run.formula = {};
        if (!compileOk) {
            return false;
        }
    }

    std::string fixedReplace;
    bool fixedReplaceLossy = false;
    if (!itemData.formulaSupport) {
        fixedReplace = convertReplacementW(itemData.replaceText, itemData.extended, documentCodepage, run.strictCodepage, fixedReplaceLossy);
    }

    int prevLineIdx = -1;
    int lineFindCount = 0;

    // --- Main replacement loop ---
    while (searchResult.pos >= 0)
    {
        bool skipReplace = false;
        ++findCount;
        if (itemIndex != SIZE_MAX) run.document.count(itemIndex, findCount);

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

                    run.formula = { &_target, itemIndex, searchResult.pos, searchResult.length };
                    MultiReplaceEngine::FormulaResult res = engine->execute(
                        luaTemplateUTF8, vars, replaceModeOf(itemData), documentCodepage);
                    const bool waited = run.formula.waited;
                    run.formula = {};

                    if (!res.success) {
                        return false;
                    }
                    if (waited) searchAgain(context, searchStart, searchResult);
                    skipReplace = res.skip;
                    engineOutputIsRegexSafe = res.outputIsRegexSafe;

                    if (!skipReplace) {
                        finalReplaceText = convertReplacementW(
                            Encoding::utf8ToWString(res.output),
                            itemData.extended, documentCodepage, run.strictCodepage, finalReplaceLossy);
                    }
                }
            }

            if (replaceThisHit && !skipReplace) {
                if (itemData.formulaSupport ? finalReplaceLossy : fixedReplaceLossy) run.document.lossy = true;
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

                _target.columns.updateAfterReplace(_target.sci, searchResult.pos);

                Sci_Position newLen = nextPos - searchResult.pos;
                if (context.isSelectionMode) {
                    adjustSelectionScope(searchResult.pos, searchResult.length, newLen);
                }

                ++replaceCount;
                if (itemIndex != SIZE_MAX) run.document.count(itemIndex, -1, replaceCount);
                context.docLength = send(SCI_GETLENGTH); // Update doc length after modification.
            }
            else {
                nextPos = searchResult.pos + searchResult.length;
            }
            // Only skip advancing when we deleted a non-empty match:
            if (searchResult.length == 0 || nextPos != searchResult.pos) {
                nextPos = ensureForwardProgress(nextPos, searchResult);
            }
            searchStart = nextPos;
            searchResult = performSearchForward(context, searchStart);
        }
    }
    return true;
}

// One-pass Replace All: single sweep, the nearest match of any enabled
// entry wins (tie: upper entry), the pass continues after the inserted
// text - the Replace button semantics run in a loop.
bool SearchCore::onePassReplaceAll(const std::vector<ReplaceItemData>& list, const SearchContext& startCtx, Sci_Position fixedStart, int& totalReplaceCount, const RunOptions& options, RunState& run)
{
    // --- Replace at matches ---
    if (!options.matches.usable()) return false;
    const bool useMatchList = (options.matches.state == MatchSelection::State::Ready);
    const std::vector<NumberRanges::Range>& matchRanges = options.matches.ranges;

    // Compile formula entries up front like replaceAll: a syntax error
    // aborts before any edit. Empty finds ran in preprocess.
    for (size_t i = 0; i < list.size(); ++i) {
        const ReplaceItemData& item = list[i];
        if (!item.isEnabled || !item.formulaSupport || item.findText.empty()) continue;
        auto* engine = engineOf(run);
        if (!engine) return false;
        run.formula = { &_target, i };
        const bool compileOk = engine->compile(Encoding::wstringToUTF8(item.replaceText), i);
        run.formula = {};
        if (!compileOk) return false;
    }

    SearchContext ctx = startCtx;
    ctx.cachedCodepage = _target.sci.codepage();
    ctx.retrieveFoundText = false;
    ctx.highlightMatch = false;

    const size_t n = list.size();
    std::vector<int> findTotals(n, 0);
    std::vector<int> replTotals(n, 0);
    std::vector<int> lineFind(n, 0);
    std::vector<int> prevLine(n, -1);

    std::vector<OnePassEntry> entries(n);
    for (size_t i = 0; i < n; ++i) {
        const ReplaceItemData& item = list[i];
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

    const OnePassHits::Scope scope = (ctx.isColumnMode && _target.columns.settings().isValid()) ? OnePassHits::Scope::Column
        : ctx.isSelectionMode ? OnePassHits::Scope::Selection : OnePassHits::Scope::Full;
    OnePassHits hits(doc, std::move(entries), scope);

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
            const ReplaceItemData& item = list[w];
            prepare(hits.entry(w).findText, hits.entry(w).flags);   // replaceOne verifies the hit with the entry's own search
            ctx.retrieveFoundText = item.formulaSupport;
            hits.beforeReplace(hit);

            SelectionInfo matchSel{ hit.pos, hit.pos + hit.len, hit.len };
            SearchResult verify;
            Sci_Position newPos = -1;
            const Sci_Position lenBefore = ctx.docLength;
            const ReplaceOutcome outcome = replaceOne(item, matchSel, verify, newPos, w, ctx, run, findTotals[w], lineFind[w], hits.verifyFrom(w, hit.pos));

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

        run.document.count(w, findTotals[w], replTotals[w]); // absolute totals override replaceOne's per-hit values
    }

    return replaceSuccess;
}

Sci_Position SearchCore::performReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length)
{
    const SciUndo::BindingUndoGuard undo(_target.sci);   // with the step that brings the marks back
    send(SCI_SETTARGETRANGE, pos, pos + length);
    EditorServices* const editor = _target.editor;
    const bool marked = editor && *editor->marking && editor->beforeReplace(pos, length);

    if (editor) editor->ownReplace = true;
    sptr_t replacedLen = send(
        SCI_REPLACETARGET,
        replaceTextUTF8.size(),
        reinterpret_cast<sptr_t>(replaceTextUTF8.c_str())
    );
    if (editor) editor->ownReplace = false;

    if (marked) editor->afterReplace(replacedLen);
    return pos + static_cast<Sci_Position>(replacedLen);
}

Sci_Position SearchCore::performRegexReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length)
{
    const SciUndo::BindingUndoGuard undo(_target.sci);   // with the step that brings the marks back
    send(SCI_SETTARGETRANGE, pos, pos + length);
    EditorServices* const editor = _target.editor;
    const bool marked = editor && *editor->marking && editor->beforeReplace(pos, length);

    if (editor) editor->ownReplace = true;
    sptr_t replacedLen = send(
        SCI_REPLACETARGETRE,
        static_cast<uptr_t>(-1),
        reinterpret_cast<sptr_t>(replaceTextUTF8.c_str())
    );
    if (editor) editor->ownReplace = false;

    if (marked) editor->afterReplace(replacedLen);
    return pos + static_cast<Sci_Position>(replacedLen);
}
