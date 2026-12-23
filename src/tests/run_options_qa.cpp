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

// QA for RunOptions: what each command makes of the controls. The table below names the rule per command,
// makeRunOptions() has to give it for every state of the controls.
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined -I.. run_options_qa.cpp -o run_options_qa
#include <cstdio>
#include <string>

#include "../RunOptions.h"

namespace {

    int g_checks = 0;
    int g_fail = 0;

    void check(bool ok, const std::string& what)
    {
        ++g_checks;
        if (!ok) {
            ++g_fail;
            if (g_fail <= 30) std::printf("FAIL  %s\n", what.c_str());
        }
    }

    // Selection: the radio limits the matches. Stored: to the remembered area. Cursor: "from cursor" applies.
    struct Rule {
        RunKind kind;
        const char* name;
        bool selection;
        bool stored;
        bool cursor;
        bool replaces;
        bool quietSkip;
        bool history;
        bool colors;
        bool stays;
    };

    const Rule RULES[] = {
        { RunKind::ReplaceAll,     "Replace All",          true,  true,  true,  true,  false, true,  false, false },
        { RunKind::ReplaceInDocs,  "Replace All in Docs",  true,  true,  false, true,  true,  false, false, false },
        { RunKind::ReplaceInFiles, "Replace in Files",     false, false, false, true,  false, false, false, false },
        { RunKind::FindAll,        "Find All",             true,  true,  true,  false, false, false, false, false },
        { RunKind::FindInDocs,     "Find All in Docs",     true,  false, false, false, false, false, false, false },
        { RunKind::FindInFiles,    "Find in Files",        false, false, false, false, false, false, false, false },
        { RunKind::MarkAll,        "Mark",                 true,  true,  true,  false, false, false, true,  false },
        { RunKind::Replace,        "Replace",              true,  true,  false, false, false, false, false, true  },
        { RunKind::FindNext,       "Find Next",            true,  true,  false, false, false, false, false, false },
        { RunKind::FindPrevious,   "Find Previous",        true,  true,  false, false, false, false, false, false },
    };

    struct Typed {
        const wchar_t* text;
        MatchSelection::State state;
        std::size_t ranges;
    };

    const Typed TYPED[] = {
        { L"",        MatchSelection::State::Missing, 0 },
        { L"2",       MatchSelection::State::Ready,   1 },
        { L"1,3-5",   MatchSelection::State::Ready,   2 },
        { L"x",       MatchSelection::State::Invalid, 0 },
        { L"0",       MatchSelection::State::Invalid, 0 },
        { L",",       MatchSelection::State::Invalid, 0 },
    };
}

int main()
{
    for (const Rule& rule : RULES) {
        for (unsigned bits = 0; bits < 512; ++bits) {
            for (const Typed& typed : TYPED) {
                UiState ui;
                ui.kind = rule.kind;
                ui.useList = (bits & 1) != 0;
                ui.onePass = (bits & 2) != 0;
                ui.selectionScope = (bits & 4) != 0;
                ui.columnScope = (bits & 8) != 0;
                ui.wrapAround = (bits & 16) != 0;
                ui.allFromCursor = (bits & 32) != 0;
                ui.replaceAtMatches = (bits & 64) != 0;
                ui.listColorsForMarking = (bits & 128) != 0;
                ui.stayAfterReplace = (bits & 256) != 0;
                ui.matchSelection = typed.text;
                ui.fields.findText = L"find";
                ui.fields.replaceText = L"replace";
                ui.fields.regex = ui.columnScope;
                ui.columns = { L"1,2", L";", L"\"" };

                const RunOptions options = makeRunOptions(ui);
                const std::string at = std::string(rule.name) + ", controls " + std::to_string(bits);

                check(options.useList == ui.useList, at + ": list or input fields");
                check(options.single.findText == L"find" && options.single.replaceText == L"replace"
                    && options.single.regex == ui.fields.regex, at + ": the entry of the input fields");

                check(options.selectionRequested == ui.selectionScope, at + ": the Selection radio is known to every command");
                check(options.inSelection == (rule.selection && ui.selectionScope), at + ": matches inside the area");
                check(options.storedSelection == (rule.stored && ui.selectionScope), at + ": remembered area");
                check(options.columnMode == ui.columnScope && options.columns.columns == L"1,2"
                    && options.columns.delimiter == L";" && options.columns.quoteChar == L"\"", at + ": columns as typed");

                check(options.wrapAround == ui.wrapAround, at + ": wrap");
                check(options.fromCursor == (rule.cursor && ui.allFromCursor), at + ": start at the cursor");

                check(options.onePass == (rule.replaces && ui.useList && ui.onePass), at + ": one pass needs the list");
                check(options.quietSkip == rule.quietSkip, at + ": a document that cannot be processed");
                check(options.recordHistory == rule.history, at + ": history of the input fields");
                check(options.listColors == (rule.colors && ui.useList && ui.listColorsForMarking), at + ": list colors");
                check(options.stayAfterReplace == (rule.stays && ui.stayAfterReplace), at + ": no step to the next match");

                const MatchSelection::State wanted = !rule.replaces || !ui.replaceAtMatches ? MatchSelection::State::Off : typed.state;
                check(options.matches.state == wanted, at + ": replace at matches");
                check(options.matches.ranges.size() == (wanted == MatchSelection::State::Ready ? typed.ranges : 0),
                    at + ": its ranges");
            }
        }
    }

    // ---- The hit numbers are read like the field always was
    const MatchSelection picked = makeMatchSelection(true, L"5-3, 10");
    check(picked.state == MatchSelection::State::Ready && NumberRanges::contains(picked.ranges, 4)
        && NumberRanges::contains(picked.ranges, 10) && !NumberRanges::contains(picked.ranges, 6), "a range typed downwards and a single hit");
    check(makeMatchSelection(false, L"x").state == MatchSelection::State::Off, "switched off, the field is not looked at");

    std::printf("%d/%d checks passed\n", g_checks - g_fail, g_checks);
    return g_fail ? 1 : 0;
}
