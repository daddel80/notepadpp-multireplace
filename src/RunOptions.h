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

#include <cstddef>
#include <string>
#include <vector>

#include "NumberRanges.h"
#include "ReplaceItemData.h"

// What a command does is fixed at the click: the panel reads its controls once into UiState,
// makeRunOptions() settles from it what holds for the command.

enum class RunKind { ReplaceAll, ReplaceInDocs, ReplaceInFiles, FindAll, FindInDocs, FindInFiles, MarkAll, Replace, FindNext, FindPrevious };

// The column fields as typed; each document converts delimiter and quote to its own codepage
struct ColumnInput {
    std::wstring columns;
    std::wstring delimiter;
    std::wstring quoteChar;
};

// Controls and settings one kind of command depends on, as they are at the click; what it does not use stays unread
struct UiState {
    RunKind kind = RunKind::ReplaceAll;
    ReplaceItemData fields;             // Find what, Replace with and their options, without the list
    bool useList = false;
    bool onePass = false;               // of the active list tab

    bool selectionScope = false;
    bool columnScope = false;
    ColumnInput columns;

    bool wrapAround = false;
    bool allFromCursor = false;
    bool replaceAtMatches = false;
    std::wstring matchSelection;        // the hit numbers typed for "Replace at matches"
    bool stayAfterReplace = false;
    bool bookmarkMatches = false;
    bool listColorsForMarking = false;
    bool groupResults = false;

    bool allDocs = false;
    unsigned docsTabColorMask = 0;
    std::wstring filter;
    std::wstring directory;
    bool subfolders = false;
    bool hiddenFiles = false;
    bool searchOpenDocs = false;
    bool limitFileSize = false;
    std::size_t maxFileSizeMB = 0;
    bool skipBinaryFiles = false;
    int loadThreads = 0;
};

// "Replace at matches": the hits a run replaces. A field left empty or not readable ends the run at its first search.
struct MatchSelection {
    enum class State { Off, Missing, Invalid, Ready };
    State state = State::Off;
    std::vector<NumberRanges::Range> ranges;

    bool usable() const { return state == State::Off || state == State::Ready; }
};

struct RunOptions {
    // Entries: the list, or the one entry of the input fields
    bool useList = false;
    ReplaceItemData single;

    // Area
    bool selectionRequested = false;    // the Selection radio; a run over files only checks it
    bool inSelection = false;           // matches stay inside the area
    bool storedSelection = false;       // the remembered area, not the selection as it is
    bool columnMode = false;
    ColumnInput columns;

    // Start
    bool wrapAround = false;
    bool fromCursor = false;            // without wrap the run begins at the selection start

    // Replace
    bool onePass = false;
    MatchSelection matches;
    bool quietSkip = false;             // a document without area or read-only is passed over, not reported
    bool recordHistory = false;         // the input fields go into their history with the document
    bool stayAfterReplace = false;      // a single Replace does not go on to the next match

    // Mark
    bool listColors = false;            // a match carries the color of its list entry
};

inline MatchSelection makeMatchSelection(bool enabled, const std::wstring& typed)
{
    MatchSelection selection;
    if (!enabled) return selection;
    if (typed.empty()) {
        selection.state = MatchSelection::State::Missing;
        return selection;
    }
    const bool valid = NumberRanges::parse(typed, NumberRanges::NO_LIMIT, selection.ranges) && !selection.ranges.empty();
    selection.state = valid ? MatchSelection::State::Ready : MatchSelection::State::Invalid;
    return selection;
}

inline RunOptions makeRunOptions(const UiState& ui)
{
    const RunKind kind = ui.kind;
    const bool replaces = (kind == RunKind::ReplaceAll || kind == RunKind::ReplaceInDocs || kind == RunKind::ReplaceInFiles);
    const bool inFiles = (kind == RunKind::ReplaceInFiles || kind == RunKind::FindInFiles);
    const bool inEditor = (kind == RunKind::ReplaceAll || kind == RunKind::FindAll || kind == RunKind::MarkAll);

    RunOptions options;
    options.useList = ui.useList;
    options.single = ui.fields;

    options.selectionRequested = ui.selectionScope;
    options.inSelection = ui.selectionScope && !inFiles;
    options.storedSelection = options.inSelection && kind != RunKind::FindInDocs;
    options.columnMode = ui.columnScope;
    options.columns = ui.columns;

    // Only the editor starts at the cursor; runs over several documents cover them whole
    options.wrapAround = ui.wrapAround;
    options.fromCursor = inEditor && ui.allFromCursor;

    if (replaces) {
        options.onePass = ui.useList && ui.onePass;
        options.matches = makeMatchSelection(ui.replaceAtMatches, ui.matchSelection);
        options.quietSkip = (kind == RunKind::ReplaceInDocs);
        options.recordHistory = (kind == RunKind::ReplaceAll);
    }
    options.stayAfterReplace = (kind == RunKind::Replace) && ui.stayAfterReplace;
    options.listColors = (kind == RunKind::MarkAll) && ui.useList && ui.listColorsForMarking;
    return options;
}
