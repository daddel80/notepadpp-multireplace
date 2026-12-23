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

// Start positions per kind of run and editor selection, against Notepad++'s FindReplaceDlg
// (cr = SCI_GETSELECTIONSTART/END): processAll begins at cr.cpMin, processFindNext at cr.cpMax.
// Find Previous starts at cr.cpMin, the mirror of Find Next, not at Notepad++'s cr.cpMax - 1 (what it
// then finds: find_prev_engine_qa). The runs start where makeRunOptions and SearchCore::computeAllStartPos say, asked
// over an editor that only knows its selections. VERBATIM: the starts of handleFindNext/PrevButton and
// handleFindAllInDocsButton and the selection handleReplaceButton works from.
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined f5_start_pos_qa.cpp ../SearchCore.cpp ../ColumnLayout.cpp
//        ../OnePassHits.cpp encoding_utf8.cpp -o f5_start_pos_qa   (on Windows ../Encoding.cpp in place of encoding_utf8.cpp)
#include <algorithm>
#include <cstdio>
#include <cstdlib>
#include <utility>
#include <vector>
#include "../RunOptions.h"
#include "../SearchCore.h"
using Pos = Sci_Position;
using Range = std::pair<Pos, Pos>;

struct Sel { Pos anchor, caret; };                                         // anchor == caret: no selection
Pos selectionStart(const Sel& s) { return std::min(s.anchor, s.caret); }
Pos selectionEnd(const Sel& s) { return std::max(s.anchor, s.caret); }
struct Multi { std::vector<Range> ranges; bool block; };                     // creation order: the last is the main one

// The selections of an editor, as Editor::WndProc reports them
struct Editor {
    Multi selection;
    static sptr_t answer(sptr_t self, unsigned int message, uptr_t wParam, sptr_t) {
        const Multi& m = reinterpret_cast<const Editor*>(self)->selection;
        Range whole = m.ranges.back();
        if (m.block) for (const Range& x : m.ranges) whole = { std::min(whole.first, x.first), std::max(whole.second, x.second) };
        switch (message) {
        case SCI_GETSELECTIONS: return static_cast<sptr_t>(m.ranges.size());
        case SCI_GETSELECTIONNSTART: return m.ranges[wParam].first;
        case SCI_GETSELECTIONNEND: return m.ranges[wParam].second;
        case SCI_GETSELECTIONSTART: return whole.first;
        case SCI_GETSELECTIONEND: return whole.second;
        case SCI_GETCURRENTPOS: return m.ranges.back().second;
        default: printf("message %u has no answer here\n", message); std::exit(1);
        }
    }
};
// What a question to the core gives over an editor with this selection
template <typename Question> auto ask(const Multi& selection, Question question) {
    Editor editor{ selection };
    const bool closing = false;
    std::vector<SelectionRange> area;
    ColumnLayout columns;
    DocTarget target{ { Editor::answer, reinterpret_cast<sptr_t>(&editor), Editor::answer, reinterpret_cast<sptr_t>(&editor), &closing }, area, columns };
    return question(SearchCore(target));
}
Multi one(const Sel& s) { return { { { selectionStart(s), selectionEnd(s) } }, false }; }
Range rangeOf(const SelectionInfo& s) { return { s.startPos, s.endPos }; }

RunOptions optionsFor(RunKind kind, bool fromCursor, bool wrap, bool selectionRadio) {
    UiState ui;
    ui.kind = kind;
    ui.allFromCursor = fromCursor;
    ui.wrapAround = wrap;
    ui.selectionScope = selectionRadio;
    return makeRunOptions(ui);
}
bool selectionFor(RunKind kind, bool selectionRadio) { return optionsFor(kind, false, false, selectionRadio).inSelection; }
Pos effectiveStart(RunKind kind, bool optionOn, bool wrap, const Sel& s) {
    const RunOptions options = optionsFor(kind, optionOn, wrap, false);
    SearchContext context;
    context.isSelectionMode = options.inSelection;
    return ask(one(s), [&](const SearchCore& core) { return core.computeAllStartPos(context, options.wrapAround, options.fromCursor); });
}
Pos findNextStart(const Sel& s) { return selectionEnd(s); }
Pos findPrevStart(const Sel& s) { return selectionStart(s); }
Pos findAllInDocsStart(bool selMode, Pos selStart) { return selMode ? selStart : 0; }            // handleFindAllInDocsButton

Pos nppAllStart(bool wrap, const Sel& s) { return wrap ? 0 : selectionStart(s); }
Pos nppFindNextStart(const Sel& s) { return selectionEnd(s); }
Pos nppFindPrevStart(const Sel& s) { return selectionEnd(s) - 1; }   // differs on purpose

Range currentSelection(const Multi& m) { return ask(m, [](const SearchCore& core) { return rangeOf(core.getCurrentSelectionInfo()); }); }
Range firstRange(const Multi& m) { return ask(m, [](const SearchCore& core) { return rangeOf(core.getSelectionInfo(false)); }); }
Range lastRange(const Multi& m) { return ask(m, [](const SearchCore& core) { return rangeOf(core.getSelectionInfo(true)); }); }
Range replaceSelection(bool selectionScope, const Multi& m) { return selectionScope ? firstRange(m) : currentSelection(m); }
Pos findNextScopeStart(bool followUp, Range sel) { return followUp ? sel.second : sel.first; }   // Selection scope
Pos findPrevScopeStart(bool followUp, Range sel) { return followUp ? sel.first : sel.second; }

int fails = 0;
#define CHECK(d,c) do{bool ok=(c);printf("%-4s %s\n",ok?"PASS":"FAIL",d);if(!ok)++fails;}while(0)
int main() {
    const Sel NONE{ 18, 18 }, LTR{ 10, 14 }, RTL{ 14, 10 };   // left to right: caret at the end
    CHECK("editor, option ON,  wrap off, no selection -> caret",  effectiveStart(RunKind::ReplaceAll,     true,  false, NONE) == 18);
    CHECK("editor, option ON,  wrap off, LTR -> selection start (was the caret)", effectiveStart(RunKind::ReplaceAll, true, false, LTR) == 10);
    CHECK("editor, option ON,  wrap off, RTL -> selection start", effectiveStart(RunKind::ReplaceAll,     true,  false, RTL) == 10);
    CHECK("editor, option ON,  wrap on  -> 0",                    effectiveStart(RunKind::ReplaceAll,     true,  true,  LTR) == 0);
    CHECK("editor, option OFF, wrap off -> 0",                    effectiveStart(RunKind::ReplaceAll,     false, false, LTR) == 0);
    CHECK("docs,   option ON,  wrap off -> 0",                    effectiveStart(RunKind::ReplaceInDocs,  true,  false, LTR) == 0);
    CHECK("docs,   option ON,  wrap on  -> 0",                    effectiveStart(RunKind::ReplaceInDocs,  true,  true,  LTR) == 0);
    CHECK("docs,   option OFF, wrap off -> 0",                    effectiveStart(RunKind::ReplaceInDocs,  false, false, LTR) == 0);
    CHECK("files,  option ON,  wrap off -> 0 (F5)",               effectiveStart(RunKind::ReplaceInFiles, true,  false, NONE) == 0);
    CHECK("files,  option ON,  wrap on  -> 0",                    effectiveStart(RunKind::ReplaceInFiles, true,  true,  NONE) == 0);
    CHECK("files,  option OFF, wrap off -> 0",                    effectiveStart(RunKind::ReplaceInFiles, false, false, NONE) == 0);
    CHECK("docs: Replace All starts where Find All in Docs does", effectiveStart(RunKind::ReplaceInDocs, true, false, LTR) == findAllInDocsStart(false, 10));
    CHECK("editor keeps the selection scope",                     selectionFor(RunKind::ReplaceAll,     true));
    CHECK("docs keep each document's selection scope",            selectionFor(RunKind::ReplaceInDocs,  true));
    CHECK("files never use a selection scope",                    !selectionFor(RunKind::ReplaceInFiles, true));
    CHECK("find next, RTL -> behind the selection (was its start)", findNextStart(RTL) == 14);
    CHECK("find prev, no selection -> the cursor (N++: one before)", findPrevStart(NONE) == 18 && nppFindPrevStart(NONE) == 17);
    CHECK("find prev, LTR -> before the selection (N++: in it)",  findPrevStart(LTR) == 10 && nppFindPrevStart(LTR) == 13);
    CHECK("find prev, RTL -> before the selection, as LTR",       findPrevStart(RTL) == 10);
    CHECK("find prev at document start stays 0",                  findPrevStart(Sel{ 0, 0 }) == 0);
    CHECK("selection scope, follow-up: prev before, next behind the last find",
          findPrevScopeStart(true, Range(10, 14)) == 10 && findNextScopeStart(true, Range(10, 14)) == 14);
    CHECK("selection scope, new selection: prev from its end, next from its start",
          findPrevScopeStart(false, Range(10, 14)) == 14 && findNextScopeStart(false, Range(10, 14)) == 10);

    const Multi SEVERAL{ { { 4, 7 }, { 20, 23 } }, false }, BLOCK{ { { 2, 6 }, { 17, 21 }, { 32, 36 } }, true };
    CHECK("replace, all text, several -> the main one (was the first)", replaceSelection(false, SEVERAL) == Range(20, 23));
    CHECK("replace, all text, block -> the whole block (was row 1)", replaceSelection(false, BLOCK) == Range(2, 36));
    CHECK("replace, selection scope, several -> first range (kept)", replaceSelection(true, SEVERAL) == Range(4, 7));
    CHECK("replace, selection scope, block -> first row (kept)",   replaceSelection(true, BLOCK) == Range(2, 6));

    const Multi SHORT_ROWS{ { { 2, 2 }, { 17, 21 }, { 32, 36 }, { 40, 40 } }, true }, PLUS_CARET{ { { 4, 7 }, { 20, 23 }, { 1, 1 } }, false };
    CHECK("selection scope, block with short first and last rows: next from row 2, prev from the end of row 3",
          findNextScopeStart(false, firstRange(SHORT_ROWS)) == 17 && findPrevScopeStart(false, lastRange(SHORT_ROWS)) == 36);
    CHECK("replace, selection scope, block with a short first row -> first selected row", replaceSelection(true, SHORT_ROWS) == Range(17, 21));
    CHECK("selection scope, several plus an added caret: the caret does not count",
          firstRange(PLUS_CARET) == Range(4, 7) && lastRange(PLUS_CARET) == Range(20, 23));

    int mismatches = 0;
    for (Pos a = 0; a <= 12; ++a)
        for (Pos c = 0; c <= 12; ++c) {
            const Sel s{ a, c };
            for (bool wrap : { false, true })
                mismatches += effectiveStart(RunKind::ReplaceAll, true, wrap, s) != nppAllStart(wrap, s);
            mismatches += findNextStart(s) != nppFindNextStart(s);
            mismatches += findPrevStart(s) != selectionStart(s) || findPrevStart(s) > findNextStart(s);
        }
    CHECK("all anchor/caret pairs: run starts and Find Next as in N++, Find Previous before the selection", mismatches == 0);
    // belt and suspenders: with an empty selection at 0 after load, even an ungated read is safe
    CHECK("defined caret 0 after load: ungated worst case still 0", effectiveStart(RunKind::ReplaceAll, true, false, Sel{ 0, 0 }) == 0);
    printf("\n%s (%d)\n", fails==0?"ALL CHECKS PASSED":"CHECKS FAILED", fails);
    return fails==0?0:1;
}
