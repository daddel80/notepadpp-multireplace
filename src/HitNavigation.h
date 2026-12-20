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
#include <optional>
#include <vector>

// Stepping through the hits of the Search Results window: every match of every line, as F4 does in
// Notepad++'s search results. Works on offsets in the dock lines only.
namespace HitNavigation {

    // A match on a dock line: its offset in the line and its length; -1 when it lies beyond the shown text
    struct Match {
        int start = -1;
        int length = 0;
    };

    // A dock line: its matches in document order and the length of its text
    struct Line {
        std::vector<Match> matches;
        int textEnd = 0;
    };

    // A match of a search block: the line in the block and the match on that line
    struct Stop {
        std::size_t line = 0;
        std::size_t match = 0;
    };

    // Where a match begins and ends on its line; one beyond the shown text sits at the end of the text
    inline int placeOf(const Line& l, std::size_t m) {
        return l.matches[m].start >= 0 ? l.matches[m].start : l.textEnd;
    }
    inline int endOf(const Line& l, std::size_t m) {
        return l.matches[m].start >= 0 ? l.matches[m].start + l.matches[m].length : l.textEnd;
    }

    // The next (direction > 0) or previous stop in a block whose lines hold the given numbers of matches;
    // past the end of the block it goes on at the other end
    inline Stop step(const std::vector<std::size_t>& counts, Stop from, int direction)
    {
        const std::size_t n = counts.size();
        if (n == 0 || from.line >= n) return from;
        const std::size_t count = counts[from.line];
        if (direction > 0) {
            if (from.match + 1 < count) return { from.line, from.match + 1 };
            for (std::size_t i = 1; i <= n; ++i) {
                const std::size_t l = (from.line + i) % n;
                if (counts[l] > 0) return { l, 0 };
            }
        }
        else {
            const std::size_t m = from.match < count ? from.match : count;
            if (m > 0) return { from.line, m - 1 };
            for (std::size_t i = 1; i <= n; ++i) {
                const std::size_t l = (from.line + n - i) % n;
                if (counts[l] > 0) return { l, counts[l] - 1 };
            }
        }
        return from;
    }

    // On one line: the first match at or behind a caret, or the last one ending at or before it
    inline std::optional<std::size_t> firstFrom(const Line& l, int caret)
    {
        for (std::size_t m = 0; m < l.matches.size(); ++m)
            if (placeOf(l, m) >= caret) return m;
        return std::nullopt;
    }
    inline std::optional<std::size_t> lastUpTo(const Line& l, int caret)
    {
        for (std::size_t m = l.matches.size(); m-- > 0;)
            if (endOf(l, m) <= caret) return m;
        return std::nullopt;
    }

    // A step from a caret on line lineIdx of the block: to a match of that line, else on to the next line
    inline Stop stepFromCaret(const std::vector<std::size_t>& counts, std::size_t lineIdx, const Line& line, int caret, int direction)
    {
        if (lineIdx >= counts.size()) return {};
        const std::optional<std::size_t> m = (direction > 0) ? firstFrom(line, caret) : lastUpTo(line, caret);
        if (m && *m < counts[lineIdx]) return { lineIdx, *m };
        const std::size_t last = counts[lineIdx] > 0 ? counts[lineIdx] - 1 : 0;
        return step(counts, { lineIdx, (direction > 0) ? last : 0 }, direction);
    }

    // The match a click or Enter at a caret means: the one under it, then one ending at it, else the first
    inline std::size_t matchAt(const Line& l, int caret)
    {
        for (std::size_t m = 0; m < l.matches.size(); ++m) {
            const Match& x = l.matches[m];
            if (x.start >= 0 && x.start <= caret && caret < x.start + x.length) return m;
        }
        for (std::size_t m = 0; m < l.matches.size(); ++m) {
            const Match& x = l.matches[m];
            if (x.start >= 0 && x.start <= caret && caret <= x.start + x.length) return m;
        }
        return 0;
    }
}
