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

#pragma once

#include "DocTarget.h"
#include "ReplaceItemData.h"
#include "RunOptions.h"
#include "RunState.h"
#include "Scintilla.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace MultiReplaceEngine { struct FormulaVars; }

// Boost-Regex-specific search flags from Notepad++'s embedded Scintilla.
// These are not in the public Scintilla.h that MR ships with - they live
// in BoostRegexSearch.h in N++'s source. Defined here as fallback so MR
// can request the same regex semantics that N++'s own Find/Replace uses,
// without having to track every header from N++/Scintilla.
#ifndef SCFIND_REGEXP_DOTMATCHESNL
#define SCFIND_REGEXP_DOTMATCHESNL              0x10000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_MASK
#define SCFIND_REGEXP_EMPTYMATCH_MASK           0xE0000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_NONE
#define SCFIND_REGEXP_EMPTYMATCH_NONE           0x00000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH
#define SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH  0x20000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_ALL
#define SCFIND_REGEXP_EMPTYMATCH_ALL            0x40000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART
#define SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART   0x80000000
#endif
#ifndef SCFIND_REGEXP_SKIPCRLFASONE
#define SCFIND_REGEXP_SKIPCRLFASONE             0x08000000
#endif

// Build Scintilla search flags matching Notepad++'s own Find/Replace, so
// MR's regex behaviour stays consistent with the host (empty-match handling
// for `^` on empty lines, CRLF-as-one, POSIX mode). Use everywhere flags are
// built. Deterministic for a given (wholeWord, matchCase, regex, dotMatchesNL,
// isReplaceAll) tuple, so storing and re-building them for comparison is safe.
inline int buildSearchFlags(bool wholeWord, bool matchCase, bool regex,
    bool dotMatchesNL = false,
    bool isReplaceAll = true)
{
    int flags = (wholeWord ? SCFIND_WHOLEWORD : 0)
        | (matchCase ? SCFIND_MATCHCASE : 0);
    if (regex) {
        flags |= SCFIND_REGEXP | SCFIND_POSIX;
        flags |= SCFIND_REGEXP_SKIPCRLFASONE;
        if (dotMatchesNL) flags |= SCFIND_REGEXP_DOTMATCHESNL;
        if (isReplaceAll) flags |= SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH;
        else              flags |= SCFIND_REGEXP_EMPTYMATCH_ALL;
    }
    return flags;
}

struct SearchContext {
    std::string findText = "";      // search string in Scintilla encoding
    int searchFlags = 0;            // Search flags (e.g., SCFIND_MATCHCASE, SCFIND_WHOLEWORD, etc.)
    sptr_t docLength = 0;           // Cached document length
    int cachedCodepage = -1;        // Cached document codepage (-1 = not set, use SCI_GETCODEPAGE)
    bool isColumnMode = false;      // Cached state: true if Column Mode is active
    bool isSelectionMode = false;   // Cached state: true if Selection Mode is active
    bool retrieveFoundText = false; // If true, retrieve the found text from Scintilla
    bool highlightMatch = false;    // If true, highlight the found match
    bool useStoredSelections = false; // If true, use the remembered area instead of current selection
    sptr_t skipEmptyAt = -1;        // Find Previous: an empty hit here is the current position and is not returned
};

struct SearchResult {
    sptr_t pos = -1;
    sptr_t length = 0;
    std::string foundText = "";
};

struct SelectionInfo {
    Sci_Position startPos;
    Sci_Position endPos;
    Sci_Position length;
};

// Searching and replacing in one document. It knows the document through its target, a run through its options and
// its state, and nothing of the panel: what a user sees of it comes through the hooks of the target and the run.
class SearchCore {
public:
    explicit SearchCore(DocTarget& target) : _target(target) {}
    const SciBinding& document() const { return _target.sci; }

    // ---- find and replace text in the codepage of the document, or of another one
    std::string convertAndExtendW(const std::wstring& input, bool extended) const;
    static std::string convertAndExtendW(const std::wstring& input, bool extended, unsigned int targetCodepage);

    // ---- search
    SearchResult performSearchForward(const SearchContext& context, sptr_t start);
    SearchResult performFirstSearch(const SearchContext& context, sptr_t start);   // an empty match right at the start counts
    SearchResult performSearchBackward(const SearchContext& context, sptr_t start);
    void searchAgain(SearchContext context, sptr_t start, const SearchResult& match);   // after a formula's window was open
    SearchResult performListSearchForward(const std::vector<ReplaceItemData>& list, sptr_t cursorPos, size_t& closestMatchIndex, const SearchContext& context, size_t replacedEntry = SIZE_MAX);
    Sci_Position advanceAfterMatch(const SearchResult& r) const;
    template <typename OnMatch> void findAll(const SearchContext& context, Sci_Position start, OnMatch&& onMatch);

    // ---- the selection and where a run starts
    SelectionInfo getSelectionInfo(bool isBackward) const;
    SelectionInfo getCurrentSelectionInfo() const;
    bool hasAnyNonEmptySelection() const;
    Sci_Position computeAllStartPos(const SearchContext& context, bool wrapEnabled, bool fromCursorEnabled) const;

    // ---- replace
    // A match replaceOne() did not replace stays as it is; a failed formula or "Stop" in the debug window ends the run
    enum class ReplaceOutcome { Replaced, NotReplaced, FormulaFailed };
    bool preProcessListForReplace(const std::vector<ReplaceItemData>& list, RunState& run);   // entries without Find prepare the run
    ReplaceOutcome replaceOne(const ReplaceItemData& itemData, const SelectionInfo& selection, SearchResult& searchResult, Sci_Position& newPos, size_t itemIndex, const SearchContext& context, RunState& run, int cnt = 1, int lcnt = 1, Sci_Position verifyFrom = -1); // verifyFrom: start of the confirming search, default the match itself
    bool replaceAll(const ReplaceItemData& itemData, int& findCount, int& replaceCount, Sci_Position startPos, size_t itemIndex, const RunOptions& options, RunState& run);
    bool onePassReplaceAll(const std::vector<ReplaceItemData>& list, const SearchContext& startCtx, Sci_Position fixedStart, int& totalReplaceCount, const RunOptions& options, RunState& run);

private:
    static constexpr int MAX_CAP_GROUPS = 9; // Maximum number of capture groups supported by Notepad++

    sptr_t send(unsigned int iMessage, uptr_t wParam = 0, sptr_t lParam = 0) const { return _target.sci.send(iMessage, wParam, lParam); }

    SearchResult performSingleSearch(const SearchContext& context, SelectionRange range, sptr_t regionEnd = -1, bool isBackward = false);
    SearchResult performRegexBackwardFallback(const SearchContext& context, SelectionRange range, sptr_t regionEnd);
    SearchResult performSearchSelection(const SearchContext& context, sptr_t start, bool isBackward);
    SearchResult performSearchColumn(const SearchContext& context, sptr_t start, bool isBackward);
    Sci_Position ensureForwardProgress(Sci_Position candidate, const SearchResult& last) const;
    void showMatch(sptr_t start, sptr_t end) const { if (_target.editor) _target.editor->showMatch(start, end); }
    void adjustSelectionScope(Sci_Position replacePos, Sci_Position oldLen, Sci_Position newLen);
    void noteMarkSource(const ReplaceItemData& item) const { if (_target.editor && *_target.editor->marking) _target.editor->markSource(item); }

    static std::string convertReplacementW(const std::wstring& input, bool extended, unsigned int targetCodepage, bool strict, bool& lossy);
    Sci_Position performReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length);
    Sci_Position performRegexReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length);

    // Populate the engine-agnostic FormulaVars for the current match.
    void fillFormulaVars(MultiReplaceEngine::FormulaVars& vars,
        Sci_Position matchPos,
        const std::string& foundText,
        int cnt, int lcnt,
        bool isColumnMode,
        int documentCodepage) const;
    void fillCapturesForEngine(MultiReplaceEngine::FormulaVars& vars,
        int documentCodepage);

    DocTarget& _target;
    bool _searchRefused = false;    // performSingleSearch refused the engine's answer (invalid pattern, exception, match ending before its start)
    std::vector<char> _tagBuffer;   // reusable Buffer for SCI_GETTAG in fillCapturesForEngine()
};

// Every match from start on, in document order. onMatch gets the match and where the search goes on; false ends it.
template <typename OnMatch>
void SearchCore::findAll(const SearchContext& context, Sci_Position start, OnMatch&& onMatch)
{
    Sci_Position pos = start;
    for (SearchResult r = performFirstSearch(context, pos); r.pos >= 0; r = performSearchForward(context, pos)) {
        pos = advanceAfterMatch(r);
        if (!onMatch(r, pos)) break;
    }
}
