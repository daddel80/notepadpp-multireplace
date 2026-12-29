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
#include <cstdint>
#include <functional>
#include <string>
#include <unordered_set>
#include <vector>

namespace MultiReplaceEngine { class IFormulaEngine; }
struct DocTarget;

// What a run counts and the switches that hold while it runs. One RunState belongs to one click.

struct RunResult {
    std::vector<int> finds;             // per list entry as its count column shows it, -1 for none; empty without the list
    std::vector<int> replaces;
    int replaced = 0;
    bool lossy = false;                 // a replacement did not survive the codepage of its document

    void reset(std::size_t entries)
    {
        finds.assign(entries, -1);
        replaces.assign(entries, -1);
        replaced = 0;
        lossy = false;
    }

    // findCount: -2 takes the count away, -1 leaves it. replaceCount: -1 leaves it.
    void count(std::size_t entry, int findCount, int replaceCount = -1)
    {
        if (entry >= finds.size()) return;
        if (findCount == -2) finds[entry] = -1;
        else if (findCount != -1) finds[entry] = findCount;
        if (replaceCount != -1) replaces[entry] = replaceCount;
    }

    // A document joins the sum of its run; an entry the sum does not count stays without
    void add(const RunResult& document)
    {
        for (std::size_t i = 0; i < finds.size() && i < document.finds.size(); ++i) {
            if (finds[i] >= 0 && document.finds[i] > 0) finds[i] += document.finds[i];
            if (replaces[i] >= 0 && document.replaces[i] > 0) replaces[i] += document.replaces[i];
        }
        replaced += document.replaced;
    }
};

// The formula that runs right now: its engine asks for the match and its row, an error message names the entry
struct FormulaContext {
    const DocTarget* target = nullptr;  // the document, null while no formula runs
    std::size_t entry = SIZE_MAX;       // in the list, SIZE_MAX outside
    std::ptrdiff_t matchPos = -1;       // -1 without a match, as for an entry that prepares the run
    std::ptrdiff_t matchLength = 0;
    bool waited = false;                // its window was open: Notepad++ may have searched in the document since
};

struct RunState {
    RunResult document;                 // of the document the run is in
    RunResult total;                    // over the documents of the run
    std::wstring stopReason;            // why the run stopped when no dialog said it
    bool debugSkip = false;             // "Run to End" in the debug window, for the rest of the run
    bool cancelRequested = false;
    bool strictCodepage = false;        // open document in a run over files: a replacement its codepage cannot hold is noted
    std::intptr_t eventMask = 0;        // the notices the view gives outside the run, 0 while it is not silenced
    std::unordered_set<std::uintptr_t> closed;   // buffer ids given up while the run waited, those of files opened since included
    FormulaContext formula;

    std::function<MultiReplaceEngine::IFormulaEngine*()> engine;   // of the active list tab, made on its first use; null if it cannot start
    std::function<void(std::size_t entry)> showEntry;              // Replace selects the list entry it uses; empty in a run over all matches
};
