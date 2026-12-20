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

// QA for HitNavigation: the order of the stops in a search block, steps forward and back with wrapping,
// steps from a caret the user placed, and the match a click means. Random blocks against reference rules,
// then the search of guy038's forum post (20 hits on 5 lines).
// Build: g++ -std=c++17 -O1 -g -fsanitize=address,undefined -I.. hit_navigation_qa.cpp -o hit_navigation_qa
#include "HitNavigation.h"

#include <algorithm>
#include <cstdio>
#include <random>
#include <vector>

using namespace HitNavigation;

static int fails = 0;
#define CHECK(cond, what) do { if (!(cond)) { if (++fails <= 20) std::printf("FAIL %s (line %d)\n", what, __LINE__); } } while (0)

static bool same(Stop a, Stop b) { return a.line == b.line && a.match == b.match; }

// A random dock line: matches in position order, overlaps and zero lengths allowed, some cut off at the end
static Line randomLine(std::mt19937& rng)
{
    Line l;
    const int n = 1 + static_cast<int>(rng() % 6);
    int pos = static_cast<int>(rng() % 4);
    for (int i = 0; i < n; ++i) {
        Match m;
        m.start = pos;
        m.length = static_cast<int>(rng() % 5);
        l.matches.push_back(m);
        pos += static_cast<int>(rng() % 6);   // 0: the next match starts at the same place
    }
    int textEnd = 0;
    for (const Match& m : l.matches) textEnd = (std::max)(textEnd, m.start + m.length);
    l.textEnd = textEnd + static_cast<int>(rng() % 4);
    // the shown text may end before the last matches
    const std::size_t cut = rng() % 3 == 0 ? rng() % (l.matches.size() + 1) : l.matches.size();
    for (std::size_t i = cut; i < l.matches.size(); ++i) l.matches[i].start = -1;
    if (cut < l.matches.size()) {
        int shownEnd = 0;
        for (std::size_t i = 0; i < cut; ++i) shownEnd = (std::max)(shownEnd, l.matches[i].start + l.matches[i].length);
        l.textEnd = shownEnd + 3 + static_cast<int>(rng() % 3);   // ends with "..."
    }
    return l;
}

int main()
{
    std::mt19937 rng(20261130);
    long blocks = 0, stops = 0, carets = 0;

    for (int iter = 0; iter < 20000; ++iter) {
        // a block of lines, some without a match as a guard
        std::vector<Line> lines(1 + rng() % 6);
        std::vector<std::size_t> counts;
        for (Line& l : lines) {
            l = randomLine(rng);
            if (rng() % 15 == 0) l.matches.clear();
            counts.push_back(l.matches.size());
        }
        std::size_t total = 0;
        for (std::size_t c : counts) total += c;
        ++blocks;

        // all stops in block order
        std::vector<Stop> order;
        for (std::size_t li = 0; li < lines.size(); ++li)
            for (std::size_t m = 0; m < counts[li]; ++m) order.push_back({ li, m });
        if (order.empty()) {
            CHECK(same(step(counts, { 0, 0 }, +1), Stop{ 0, 0 }), "empty block keeps the stop");
            continue;
        }

        // forward visits every stop once in block order and wraps; back undoes forward
        for (std::size_t k = 0; k < order.size(); ++k) {
            const Stop next = step(counts, order[k], +1);
            CHECK(same(next, order[(k + 1) % order.size()]), "forward is block order with wrap");
            CHECK(same(step(counts, next, -1), order[k]), "back undoes forward");
            const Stop prev = step(counts, order[k], -1);
            CHECK(same(prev, order[(k + order.size() - 1) % order.size()]), "back is reverse block order with wrap");
            ++stops;
        }
        Stop s = order[0];
        for (std::size_t k = 0; k < total; ++k) s = step(counts, s, +1);
        CHECK(same(s, order[0]), "a full round returns to the start");

        // a stale stop past the end of its line goes on with the next line, or back to its last match
        for (std::size_t li = 0; li < lines.size(); ++li) {
            if (counts[li] == 0) continue;
            const Stop stale{ li, counts[li] + 2 };
            const Stop fwd = step(counts, stale, +1);
            CHECK(same(fwd, step(counts, { li, counts[li] - 1 }, +1)), "stale stop forward");
            CHECK(same(step(counts, stale, -1), Stop{ li, counts[li] - 1 }), "stale stop back");
        }

        // steps from a caret the user placed on a line
        for (std::size_t li = 0; li < lines.size(); ++li) {
            const Line& l = lines[li];
            for (int caret = -1; caret <= l.textEnd + 1; ++caret) {
                ++carets;
                const auto f = firstFrom(l, caret);
                const auto b = lastUpTo(l, caret);
                if (f) {
                    CHECK(placeOf(l, *f) >= caret, "first from caret starts at or behind it");
                    for (std::size_t m = 0; m < *f; ++m) CHECK(placeOf(l, m) < caret, "nothing earlier starts at or behind the caret");
                }
                else {
                    for (std::size_t m = 0; m < l.matches.size(); ++m) CHECK(placeOf(l, m) < caret, "none found: all start before the caret");
                }
                if (b) {
                    CHECK(endOf(l, *b) <= caret, "last up to caret ends at or before it");
                    for (std::size_t m = *b + 1; m < l.matches.size(); ++m) CHECK(endOf(l, m) > caret, "nothing later ends at or before the caret");
                }
                else {
                    for (std::size_t m = 0; m < l.matches.size(); ++m) CHECK(endOf(l, m) > caret, "none found: all end behind the caret");
                }

                if (counts[li] > 0) {
                    const Stop fwd = stepFromCaret(counts, li, l, caret, +1);
                    if (f) CHECK(same(fwd, Stop{ li, *f }), "forward from a caret takes the line's match");
                    else CHECK(same(fwd, step(counts, { li, counts[li] - 1 }, +1)), "forward from behind the last match goes on to the next line");
                    const Stop bwd = stepFromCaret(counts, li, l, caret, -1);
                    if (b) CHECK(same(bwd, Stop{ li, *b }), "back from a caret takes the line's match");
                    else CHECK(same(bwd, step(counts, { li, 0 }, -1)), "back from before the first match goes on to the previous line");
                }

                // a click: the match under the caret, then one ending at it, else the first
                const std::size_t at = matchAt(l, caret);
                std::optional<std::size_t> inside, edge;
                for (std::size_t m = 0; m < l.matches.size(); ++m) {
                    const Match& x = l.matches[m];
                    if (x.start < 0) continue;
                    if (!inside && x.start <= caret && caret < x.start + x.length) inside = m;
                    if (!edge && x.start <= caret && caret <= x.start + x.length) edge = m;
                }
                CHECK(at == (inside ? *inside : edge ? *edge : 0), "click picks the match under the caret");
            }
        }
    }

    // guy038's search: 20 hits on the dock lines of document lines 1, 4, 7, 8 and 9
    {
        const std::vector<std::size_t> counts{ 10, 4, 2, 2, 2 };
        Stop s{ 0, 0 };
        std::vector<Stop> seen{ s };
        for (int k = 1; k < 20; ++k) { s = step(counts, s, +1); seen.push_back(s); }
        CHECK(same(seen[9], Stop{ 0, 9 }), "all ten hits of line 1 come first");
        CHECK(same(seen[10], Stop{ 1, 0 }), "then line 4");
        CHECK(same(seen[19], Stop{ 4, 1 }), "the last hit of line 9 is the 20th");
        CHECK(same(step(counts, s, +1), Stop{ 0, 0 }), "and F4 starts over at the first");
        CHECK(same(step(counts, Stop{ 0, 0 }, -1), Stop{ 4, 1 }), "Shift+F4 from the first goes to the last");
    }

    // a line cut off at the display cap: hits beyond it are stops too, at the end of the text
    {
        Line l;
        l.matches = { { 4, 3 }, { 10, 2 }, { -1, 5 }, { -1, 1 } };
        l.textEnd = 20;
        const std::vector<std::size_t> counts{ 4 };
        CHECK(same(stepFromCaret(counts, 0, l, 0, +1), Stop{ 0, 0 }), "caret at the line start: first hit");
        CHECK(same(stepFromCaret(counts, 0, l, 5, +1), Stop{ 0, 1 }), "caret inside the first: the second");
        CHECK(same(stepFromCaret(counts, 0, l, 13, +1), Stop{ 0, 2 }), "caret behind the shown hits: the first hit beyond the cap");
        CHECK(same(step(counts, Stop{ 0, 2 }, +1), Stop{ 0, 3 }), "hits beyond the cap one by one");
        CHECK(same(stepFromCaret(counts, 0, l, 20, -1), Stop{ 0, 3 }), "back from the end: the last hit");
        CHECK(matchAt(l, 11) == 1, "click on the second hit");
        CHECK(matchAt(l, 8) == 0, "click between hits: the first");
        CHECK(matchAt(l, 7) == 0, "click on the right edge of the first");
    }

    // adjacent hits: a click on the first character of the second one means the second
    {
        Line l;
        l.matches = { { 0, 3 }, { 3, 3 } };
        l.textEnd = 6;
        CHECK(matchAt(l, 3) == 1, "adjacent: the hit that starts at the caret");
        CHECK(matchAt(l, 2) == 0, "adjacent: the hit under the caret");
        CHECK(matchAt(l, 6) == 1, "adjacent: right edge of the last");
    }

    // a match of length 0, as regex ^ or \b finds it
    {
        Line l;
        l.matches = { { 0, 0 }, { 5, 2 } };
        l.textEnd = 9;
        const std::vector<std::size_t> counts{ 2 };
        CHECK(same(stepFromCaret(counts, 0, l, 0, +1), Stop{ 0, 0 }), "empty match at the caret");
        CHECK(same(stepFromCaret(counts, 0, l, 1, -1), Stop{ 0, 0 }), "back to the empty match");
        CHECK(matchAt(l, 0) == 0, "click on the empty match");
    }

    std::printf("%ld blocks, %ld stops, %ld carets, %d failures\n", blocks, stops, carets, fails);
    return fails ? 1 : 0;
}
