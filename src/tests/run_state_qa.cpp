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

// QA for RunState: the counts of a run. An entry's counts are set like the count columns of the list always were,
// and the documents of a run add up to what the list shows at its end.
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined -I.. run_state_qa.cpp -o run_state_qa
#include <cstdio>
#include <string>
#include <vector>

#include "../RunState.h"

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

    // updateCountColumns as it wrote the list before the counts went through RunResult
    struct Column { int find = -1; int replace = -1; };
    void reference(std::vector<Column>& list, std::size_t index, int findCount, int replaceCount = -1)
    {
        if (index >= list.size()) return;
        if (findCount == -2) list[index].find = -1;
        else if (findCount != -1) list[index].find = findCount;
        if (replaceCount != -1) list[index].replace = replaceCount;
    }
}

int main()
{
    // ---- Every call leaves the counts the list would show
    const int VALUES[] = { -2, -1, 0, 1, 7 };
    for (int f1 : VALUES) for (int r1 : VALUES) for (int f2 : VALUES) for (int r2 : VALUES) {
        if (r1 == -2 || r2 == -2) continue;
        RunResult result;
        result.reset(3);
        std::vector<Column> list(3);
        for (std::size_t index : { std::size_t(1), std::size_t(3), static_cast<std::size_t>(-1) }) {
            result.count(index, f1, r1); reference(list, index, f1, r1);
            result.count(index, f2, r2); reference(list, index, f2, r2);
        }
        bool same = true;
        for (std::size_t i = 0; i < 3; ++i) same = same && result.finds[i] == list[i].find && result.replaces[i] == list[i].replace;
        check(same, "counts " + std::to_string(f1) + "/" + std::to_string(r1) + " then " + std::to_string(f2) + "/" + std::to_string(r2));
    }

    // ---- Without the list nothing is counted
    RunResult none;
    none.reset(0);
    none.count(0, 5, 5);
    check(none.finds.empty() && none.replaces.empty(), "a run of the input fields has no counts");

    // ---- The sum of a run: counted entries start at 0, the others stay without a count
    RunResult total;
    total.reset(4);
    total.finds[0] = total.replaces[0] = 0;     // replaces in every document
    total.finds[1] = total.replaces[1] = 0;     // never matches
    total.finds[2] = 0;                         // a search counts finds only
    RunResult document;
    document.reset(4);
    document.count(0, 3, 2);
    document.count(2, 4);
    document.count(3, 9, 9);                    // an entry the sum does not count
    document.replaced = 2;
    total.add(document);
    total.add(document);
    document.reset(4);                          // a document without any match
    total.add(document);
    check(total.finds[0] == 6 && total.replaces[0] == 4, "finds and replacements add up");
    check(total.finds[1] == 0 && total.replaces[1] == 0, "an entry without matches shows 0");
    check(total.finds[2] == 8 && total.replaces[2] == -1, "a search leaves the replace count empty");
    check(total.finds[3] == -1 && total.replaces[3] == -1, "an entry outside the sum stays empty");
    check(total.replaced == 4, "the replacements of the documents add up");

    // ---- A document's counts start empty
    document.count(1, 1, 1);
    document.lossy = true;
    document.replaced = 5;
    document.reset(2);
    check(document.finds == std::vector<int>({ -1, -1 }) && document.replaces == std::vector<int>({ -1, -1 })
        && document.replaced == 0 && !document.lossy, "reset empties everything");

    std::printf("%d/%d checks passed\n", g_checks - g_fail, g_checks);
    return g_fail ? 1 : 0;
}
