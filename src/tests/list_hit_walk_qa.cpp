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

// QA for ListHitWalk: Find Next and Find Previous over a list stop at every hit of every active entry, in
// text order, also where hits overlap. A fake document with literal entries and entries that behave like
// regular expressions (digit runs, empty hits at line starts and ends, a hit that is only seen from before it).
// Random documents against a reference built from the same searches, then the cases from the concept note,
// then the step the plugin takes: going on, turning, a moved cursor, a selected hit, a changed state.
// Build: g++ -std=c++17 -O1 -g -fsanitize=address,undefined -I.. list_hit_walk_qa.cpp -o list_hit_walk_qa
#include "ListHitWalk.h"

#include <algorithm>
#include <cctype>
#include <cstdio>
#include <random>
#include <string>
#include <vector>

using namespace ListHitWalk;

static int fails = 0;
#define CHECK(cond, what) do { if (!(cond)) { if (++fails <= 20) std::printf("FAIL %s (line %d)\n", what, __LINE__); } } while (0)

struct Entry {
    enum Kind { Literal, Digits, LineStart, LineEnd, AfterA } kind = Literal;
    std::string text;
};

struct Doc {
    std::string text;
    std::vector<Entry> entries;
    Sci_Position size() const { return static_cast<Sci_Position>(text.size()); }
};

// First hit of an entry starting at or after from, an empty one at from included
static Hit forwardOf(const Doc& d, std::size_t e, Sci_Position from)
{
    const Entry& en = d.entries[e];
    const Sci_Position n = d.size();
    if (from < 0) from = 0;
    Hit h;
    h.entry = e;
    switch (en.kind) {
    case Entry::Literal: {
        if (en.text.empty() || from > n) break;
        const std::size_t p = d.text.find(en.text, static_cast<std::size_t>(from));
        if (p != std::string::npos) { h.pos = static_cast<Sci_Position>(p); h.len = static_cast<Sci_Position>(en.text.size()); }
        break;
    }
    case Entry::Digits:
        for (Sci_Position p = from; p < n; ++p) {
            if (std::isdigit(static_cast<unsigned char>(d.text[p]))) {
                Sci_Position q = p;
                while (q < n && std::isdigit(static_cast<unsigned char>(d.text[q]))) ++q;
                h.pos = p; h.len = q - p;
                break;
            }
        }
        break;
    case Entry::LineStart:
        for (Sci_Position p = from; p <= n; ++p)
            if (p == 0 || d.text[p - 1] == '\n') { h.pos = p; h.len = 0; break; }
        break;
    case Entry::LineEnd:
        for (Sci_Position p = from; p <= n; ++p)
            if (p == n || d.text[p] == '\n') { h.pos = p; h.len = 0; break; }
        break;
    case Entry::AfterA:   // a 'b' behind an 'a', seen only when the search starts before the 'a' ends
        for (Sci_Position p = from + 1; p < n; ++p)
            if (d.text[p - 1] == 'a' && d.text[p] == 'b') { h.pos = p; h.len = 1; break; }
        break;
    }
    return h;
}

static Sci_Position behindOf(const Doc& d, const Hit& h)
{
    return h.len > 0 ? h.pos + h.len : (std::min)(h.pos + 1, d.size());
}

// An entry's hits from a start position on, each search going on behind the hit before
static std::vector<Hit> chainFrom(const Doc& d, std::size_t e, Sci_Position from)
{
    std::vector<Hit> chain;
    for (Hit h = forwardOf(d, e, from); h.found(); ) {
        chain.push_back(h);
        const Sci_Position least = h.pos + (h.len > 0 ? h.len : 1);
        h = forwardOf(d, e, behindOf(d, h));
        if (h.found() && h.pos < least) break;
    }
    return chain;
}

// Last hit of an entry ending at or before `before`, taken from its hits from the start of the text
static Hit backwardOf(const Doc& d, std::size_t e, Sci_Position before, bool emptyAtBound)
{
    Hit last;
    last.entry = e;
    for (const Hit& h : chainFrom(d, e, 0)) {
        if (h.pos + h.len > before) break;
        if (h.len == 0 && h.pos == before && !emptyAtBound) break;
        last = h;
    }
    return last;
}

static Source sourceOf(const Doc& d)
{
    Source s;
    s.forward = [&d](std::size_t e, Sci_Position from) { return forwardOf(d, e, from); };
    s.backward = [&d](std::size_t e, Sci_Position before, bool emptyAtBound) { return backwardOf(d, e, before, emptyAtBound); };
    s.behind = [&d](const Hit& h) { return behindOf(d, h); };
    return s;
}

static std::vector<std::size_t> allEntries(const Doc& d)
{
    std::vector<std::size_t> v(d.entries.size());
    for (std::size_t i = 0; i < v.size(); ++i) v[i] = i;
    return v;
}

// A range found by several entries is the stop of the upper one
static void dropLowerTwins(std::vector<Hit>& hits)
{
    std::vector<Hit> kept;
    for (const Hit& h : hits) {
        bool twin = false;
        for (const Hit& o : hits) twin = twin || (o.sameRange(h) && o.entry < h.entry);
        if (!twin) kept.push_back(h);
    }
    hits.swap(kept);
}

// Reference: the stops after the anchor in text order
static std::vector<Hit> stopsAhead(const Doc& d, const std::vector<std::size_t>& entries, Sci_Position anchor, bool emptyBefore)
{
    std::vector<Hit> all;
    for (std::size_t e : entries) {
        std::vector<Hit> chain = chainFrom(d, e, anchor);
        if (emptyBefore && !chain.empty() && chain.front().len == 0 && chain.front().pos == anchor)
            chain = chainFrom(d, e, behindOf(d, chain.front()) > anchor ? behindOf(d, chain.front()) : anchor + 1);
        all.insert(all.end(), chain.begin(), chain.end());
    }
    std::stable_sort(all.begin(), all.end(), [](const Hit& a, const Hit& b) { return a.pos != b.pos ? a.pos < b.pos : a.entry < b.entry; });
    dropLowerTwins(all);
    return all;
}

// Reference: the stops before the anchor, the nearest first
static std::vector<Hit> stopsBefore(const Doc& d, const std::vector<std::size_t>& entries, Sci_Position anchor, bool emptyBefore)
{
    std::vector<Hit> all;
    for (std::size_t e : entries) {
        Hit h = backwardOf(d, e, anchor, emptyBefore);
        while (h.found()) {
            all.push_back(h);
            const Hit prev = backwardOf(d, e, h.pos, false);
            if (prev.found() && prev.pos >= h.pos) break;
            h = prev;
        }
    }
    std::stable_sort(all.begin(), all.end(), [](const Hit& a, const Hit& b) { return a.pos != b.pos ? a.pos > b.pos : a.entry > b.entry; });
    dropLowerTwins(all);
    return all;
}

static bool sameHit(const Hit& a, const Hit& b) { return a.pos == b.pos && a.len == b.len && a.entry == b.entry; }

// Reference: the stops after a stop reached backward, in text order. Hits at that stop's position belong to it
// when they come before it in list order, have its range, or have the range of an upper entry's hit there.
static std::vector<Hit> stopsAfter(const Doc& d, const std::vector<std::size_t>& entries, const Hit& last)
{
    std::vector<Hit> all{ last };
    for (std::size_t e : entries) {
        for (const Hit& h : chainFrom(d, e, last.pos))
            if (!sameHit(h, last)) all.push_back(h);
    }
    std::stable_sort(all.begin(), all.end(), [](const Hit& a, const Hit& b) { return a.pos != b.pos ? a.pos < b.pos : a.entry < b.entry; });
    dropLowerTwins(all);
    std::vector<Hit> after;
    for (const Hit& h : all)
        if (h.pos > last.pos || (h.pos == last.pos && h.entry > last.entry)) after.push_back(h);
    return after;
}

static std::string label(const Doc& d, const Hit& h)
{
    if (!h.found()) return "-";
    return std::to_string(h.pos) + ":" + d.text.substr(static_cast<std::size_t>(h.pos), static_cast<std::size_t>(h.len)) + "/" + std::to_string(h.entry);
}

// The walk forward from an anchor as a readable line
static std::string walkAhead(const Doc& d, Sci_Position anchor)
{
    const Source src = sourceOf(d);
    Walk w;
    w.start(allEntries(d), anchor);
    std::string out;
    for (Hit h = w.next(src); h.found(); h = w.next(src)) out += label(d, h) + " ";
    return out;
}

static std::string walkBack(const Doc& d, Sci_Position anchor)
{
    const Source src = sourceOf(d);
    Walk w;
    w.start(allEntries(d), anchor);
    std::string out;
    for (Hit h = w.previous(src); h.found(); h = w.previous(src)) out += label(d, h) + " ";
    return out;
}

static Doc randomDoc(std::mt19937& rng, bool overlaps)
{
    static const char* words[] = { "hallo", "ll", "h", "a", "l", "test", "testing", "ing", "ab", "b", "aa", "x" };
    static const char* apart[] = { "red", "blue", "green", "gold", "pink", "grey" };
    Doc d;
    const int n = 1 + static_cast<int>(rng() % 6);
    for (int i = 0; i < n; ++i) {
        Entry e;
        const unsigned kind = overlaps ? rng() % 10 : 0;
        if (kind < 6) { e.kind = Entry::Literal; e.text = overlaps ? words[rng() % 12] : apart[rng() % 6]; }
        else if (kind == 6) e.kind = Entry::Digits;
        else if (kind == 7) e.kind = Entry::LineStart;
        else if (kind == 8) e.kind = Entry::LineEnd;
        else e.kind = Entry::AfterA;
        d.entries.push_back(e);
    }
    const int parts = static_cast<int>(rng() % 14);
    for (int i = 0; i < parts; ++i) {
        const unsigned r = rng() % 10;
        if (r < 5) d.text += overlaps ? words[rng() % 12] : apart[rng() % 6];
        else if (r == 5) d.text += std::to_string(rng() % 5000);
        else if (r == 6) d.text += "\n";
        else if (r == 7) d.text += " ";
        else d.text += overlaps ? "ab" : "-";
    }
    return d;
}

// The editor as Find Next and Find Previous see it: the selection, and one value for all the walk depends on
struct Editor {
    Walk walk;
    Sci_Position selStart = 0;
    Sci_Position selLength = 0;
    std::uint64_t state = 1;
};

// One click: the search starts behind the selection or before it, after a wrap at the start or the end of the
// text; a hit is selected
static Hit click(Editor& ed, const Doc& d, const std::vector<std::size_t>& entries, bool forward, bool wrapped = false)
{
    Walk::From from;
    from.selStart = ed.selStart;
    from.selLength = ed.selLength;
    from.state = ed.state;
    from.restart = wrapped;
    if (wrapped) {
        from.anchor = forward ? 0 : d.size();
        from.emptyAtAnchorBefore = !forward;
    }
    else {
        from.anchor = forward ? ed.selStart + ed.selLength : ed.selStart;
    }
    const Hit h = ed.walk.step(sourceOf(d), forward, from, entries);
    if (h.found()) {
        ed.selStart = h.pos;
        ed.selLength = h.len;
    }
    return h;
}

// Today's forward rule: every entry searches behind the current hit, the nearest wins, the upper entry first
static Hit oldNext(const Doc& d, Sci_Position from)
{
    Hit best;
    for (std::size_t e = 0; e < d.entries.size(); ++e) {
        const Hit h = forwardOf(d, e, from);
        if (h.found() && (!best.found() || h.pos < best.pos)) best = h;
    }
    return best;
}

int main()
{
    std::mt19937 rng(20261201);

    // 1) Random documents: the walk against the reference, in both directions and with turns
    for (int round = 0; round < 6000; ++round) {
        const Doc d = randomDoc(rng, true);
        const Source src = sourceOf(d);
        const std::vector<std::size_t> entries = allEntries(d);
        const Sci_Position anchor = static_cast<Sci_Position>(rng() % (d.text.size() + 1));
        const bool emptyBefore = (rng() % 4) == 0;

        const std::vector<Hit> ahead = stopsAhead(d, entries, anchor, emptyBefore);
        const std::vector<Hit> before = stopsBefore(d, entries, anchor, emptyBefore);

        // The whole way, set by the first step: a walk that begins forward turns back before its first stop,
        // one that begins backward goes on behind its first stop
        std::vector<Hit> way;
        std::size_t firstAhead = 0;
        bool planned = false;

        Walk w;
        w.start(entries, anchor, emptyBefore);
        CHECK(!w.atStop(), "no stop before the first step");

        // -1: not at a stop yet, standing between the two parts
        long at = -1;
        bool placed = false;
        for (int step = 0; step < 60; ++step) {
            const bool forward = (rng() % 3) != 0;
            if (!planned) {
                std::vector<Hit> back = before, front = ahead;
                if (forward && !ahead.empty())
                    back = stopsBefore(d, entries, ahead.front().pos, emptyBefore && ahead.front().pos == anchor);
                if (!forward && !before.empty())
                    front = stopsAfter(d, entries, before.front());
                way.assign(back.rbegin(), back.rend());
                firstAhead = way.size();
                way.insert(way.end(), front.begin(), front.end());
                planned = true;
            }
            const Hit got = forward ? w.next(src) : w.previous(src);
            long want;
            if (!placed) want = forward ? static_cast<long>(firstAhead) : static_cast<long>(firstAhead) - 1;
            else want = at + (forward ? 1 : -1);
            const bool exists = want >= 0 && want < static_cast<long>(way.size());
            if (exists) {
                CHECK(got.found() && sameHit(got, way[static_cast<std::size_t>(want)]), "step lands on the reference stop");
                at = want;
                placed = true;
                CHECK(w.atStop() && sameHit(w.stop(), got), "the walk stands on the stop it returned");
                CHECK(w.confirm(src), "an unchanged document confirms the stop");
            }
            else {
                CHECK(!got.found(), "nothing beyond the ends");
                if (placed) CHECK(w.atStop() && sameHit(w.stop(), way[static_cast<std::size_t>(at)]), "a miss leaves the walk in place");
            }
            if (fails) break;
        }
        if (fails) { std::printf("  text=[%s] anchor=%ld\n", d.text.c_str(), static_cast<long>(anchor)); break; }
    }

    // 2) From the start of the text the walk visits what Find All lists: every entry's hits, by position
    for (int round = 0; round < 3000 && !fails; ++round) {
        const Doc d = randomDoc(rng, true);
        const Source src = sourceOf(d);
        std::vector<Hit> all;
        for (std::size_t e = 0; e < d.entries.size(); ++e) {
            const std::vector<Hit> chain = chainFrom(d, e, 0);
            all.insert(all.end(), chain.begin(), chain.end());
        }
        std::stable_sort(all.begin(), all.end(), [](const Hit& a, const Hit& b) { return a.pos != b.pos ? a.pos < b.pos : a.entry < b.entry; });
        dropLowerTwins(all);

        Walk w;
        w.start(allEntries(d), 0);
        std::size_t i = 0;
        for (Hit h = w.next(src); h.found(); h = w.next(src), ++i)
            CHECK(i < all.size() && sameHit(h, all[i]), "forward from the start equals Find All");
        CHECK(i == all.size(), "no Find All hit is left out");

        // and back again: the exact reverse
        for (std::size_t k = all.size(); k-- > 1; )
            CHECK(sameHit(w.previous(src), all[k - 1]), "the way back is the way taken");
    }

    // 3) Entries whose hits never overlap: the same stops as the rule used so far
    for (int round = 0; round < 3000 && !fails; ++round) {
        const Doc d = randomDoc(rng, false);
        const Source src = sourceOf(d);
        const Sci_Position anchor = static_cast<Sci_Position>(rng() % (d.text.size() + 1));
        Walk w;
        w.start(allEntries(d), anchor);
        Sci_Position from = anchor;
        for (;;) {
            const Hit want = oldNext(d, from);
            // identical entries: the old rule and the walk both name the upper one
            const Hit got = w.next(src);
            CHECK(got.found() == want.found() && (!want.found() || sameHit(got, want)), "without overlaps nothing changes");
            if (!want.found() || fails) break;
            from = want.pos + want.len;
        }
    }

    // 4) The cases of the concept note
    {
        Doc d;
        d.text = "hallo hallo";
        d.entries = { { Entry::Literal, "hallo" }, { Entry::Literal, "ll" } };
        CHECK(walkAhead(d, 0) == "0:hallo/0 2:ll/1 6:hallo/0 8:ll/1 ", "hallo and ll forward");
        CHECK(walkBack(d, 11) == "8:ll/1 6:hallo/0 2:ll/1 0:hallo/0 ", "hallo and ll backward");

        d.text = "testing";
        d.entries = { { Entry::Literal, "test" }, { Entry::Literal, "testing" } };
        CHECK(walkAhead(d, 0) == "0:test/0 0:testing/1 ", "same start in list order");
        CHECK(walkBack(d, 7) == "0:testing/1 0:test/0 ", "same start backward");

        d.text = "hallo";
        d.entries = { { Entry::Literal, "hallo" }, { Entry::Literal, "h" }, { Entry::Literal, "a" }, { Entry::Literal, "l" } };
        CHECK(walkAhead(d, 0) == "0:hallo/0 0:h/1 1:a/2 2:l/3 3:l/3 ", "hallo with h, a, l");

        // a regular expression is not searched from inside its hit: no "3" left over from "123"
        d.text = "123 2";
        d.entries = { { Entry::Digits, "" }, { Entry::Literal, "2" } };
        CHECK(walkAhead(d, 0) == "0:123/0 1:2/1 4:2/0 ", "no rest of a number");
        CHECK(walkBack(d, 5) == "4:2/0 1:2/1 0:123/0 ", "no rest of a number backward");

        // the same range from two entries is one stop, of the upper entry
        d.text = "ab ab";
        d.entries = { { Entry::Literal, "ab" }, { Entry::Literal, "ab" }, { Entry::Literal, "b" } };
        CHECK(walkAhead(d, 0) == "0:ab/0 1:b/2 3:ab/0 4:b/2 ", "twin entries stop once");
        CHECK(walkBack(d, 5) == "4:b/2 3:ab/0 1:b/2 0:ab/0 ", "twin entries stop once backward");

        // empty hits: each line start once, the end of the text ends the walk
        d.text = "a\n\nb";
        d.entries = { { Entry::LineStart, "" }, { Entry::LineEnd, "" } };
        CHECK(walkAhead(d, 0) == "0:/0 1:/1 2:/0 3:/0 4:/1 ", "empty hits forward");
        CHECK(walkBack(d, 4) == "3:/0 2:/0 1:/1 0:/0 ", "empty hits backward, the one at the anchor is the anchor");
    }

    // 5) Turning around inside overlapping hits, and a stop that is gone
    {
        Doc d;
        d.text = "hallo hallo";
        d.entries = { { Entry::Literal, "hallo" }, { Entry::Literal, "ll" } };
        const Source src = sourceOf(d);
        Walk w;
        w.start(allEntries(d), 0);
        CHECK(label(d, w.next(src)) == "0:hallo/0", "first stop");
        CHECK(label(d, w.next(src)) == "2:ll/1", "the hit inside comes next");
        CHECK(label(d, w.previous(src)) == "0:hallo/0", "back to the hit around it");
        CHECK(!w.previous(src).found(), "nothing before the first hit");
        CHECK(label(d, w.next(src)) == "2:ll/1", "and forward again");

        d.text = "haXXo hallo";   // the text changed behind the walk's back
        CHECK(!w.confirm(src), "a stop that is gone is not confirmed");
    }

    // 6) A hit only seen from before it is confirmed by the search it came from
    {
        Doc d;
        d.text = "xab ab";
        d.entries = { { Entry::AfterA, "" } };
        const Source src = sourceOf(d);
        Walk w;
        w.start(allEntries(d), 0);
        const Hit h = w.next(src);
        CHECK(h.pos == 2 && !forwardOf(d, 0, 2).sameRange(h), "the hit is not seen from its own position");
        CHECK(w.confirm(src), "the original search confirms it");
        CHECK(label(d, w.next(src)) == "5:b/0", "the next one follows");
    }

    // 7) No walk without a start
    {
        Doc d;
        d.text = "a";
        d.entries = { { Entry::Literal, "a" } };
        const Source src = sourceOf(d);
        Walk w;
        CHECK(!w.next(src).found() && !w.previous(src).found() && !w.confirm(src), "an unstarted walk finds nothing");
        w.start({}, 0);
        CHECK(!w.next(src).found() && !w.previous(src).found(), "no entries, no stops");
    }

    // 8) The step the plugin takes
    {
        Doc d;
        d.text = "hallo hallo\ntesting 123 2\na,hallo ll,b";
        d.entries = { { Entry::Literal, "hallo" }, { Entry::Literal, "ll" }, { Entry::Literal, "test" },
            { Entry::Literal, "testing" }, { Entry::Digits, "" }, { Entry::Literal, "2" } };
        const std::vector<std::size_t> all = allEntries(d);
        const char* const way[] = { "0:hallo/0", "2:ll/1", "6:hallo/0", "8:ll/1", "12:test/2", "12:testing/3",
            "20:123/4", "21:2/5", "24:2/4", "28:hallo/0", "30:ll/1", "34:ll/1" };

        // every stop forward, the end, the way back, the start, and around
        Editor ed;
        for (const char* stop : way) CHECK(label(d, click(ed, d, all, true)) == stop, "step forward");
        CHECK(!click(ed, d, all, true).found() && ed.selStart == 34, "the end leaves the selection");
        for (std::size_t i = 11; i-- > 0; ) CHECK(label(d, click(ed, d, all, false)) == way[i], "step backward");
        CHECK(!click(ed, d, all, false).found(), "the start");
        CHECK(label(d, click(ed, d, all, true)) == way[1], "forward again");
        CHECK(label(d, click(ed, d, all, true, true)) == way[0], "around to the first");
        CHECK(label(d, click(ed, d, all, false, true)) == way[11], "around to the last");
        CHECK(label(d, click(ed, d, all, false)) == way[10], "and on from there");

        // without a walk before: backward from the end of the text
        Editor back;
        back.selStart = d.size();
        for (std::size_t i = 12; i-- > 0; ) CHECK(label(d, click(back, d, all, false)) == way[i], "backward from the end");
        CHECK(label(d, click(back, d, all, true)) == way[1], "forward over a backward walk");

        // the cursor moved: a new walk from there
        ed.selStart = 9; ed.selLength = 0;
        CHECK(label(d, click(ed, d, all, true)) == way[4], "from inside two hits: the next one behind");
        ed.selStart = 7; ed.selLength = 0;
        CHECK(label(d, click(ed, d, all, true)) == way[3], "the inner hit behind the cursor");
        ed.selStart = 7; ed.selLength = 0;
        CHECK(label(d, click(ed, d, all, false)) == way[1], "backward from inside a hit");

        // from inside a hit and back: the way back takes the hits around the cursor
        Editor inside;
        inside.selStart = 9;
        CHECK(label(d, click(inside, d, all, true)) == way[4], "from inside: forward");
        for (std::size_t i = 4; i-- > 0; ) CHECK(label(d, click(inside, d, all, false)) == way[i], "from inside: and back");
        CHECK(!click(inside, d, all, false).found(), "from inside: the start");
        inside.selStart = 9; inside.selLength = 0;
        CHECK(label(d, click(inside, d, all, false)) == way[1], "from inside: backward");
        for (std::size_t i = 2; i < 12; ++i) CHECK(label(d, click(inside, d, all, true)) == way[i], "from inside: and forward");

        // a selected hit of the list is where the walk stands, as after Replace or a jump from the result window
        auto from = [&](Sci_Position start, Sci_Position length, bool forward) {
            Editor at;
            at.selStart = start;
            at.selLength = length;
            return label(d, click(at, d, all, forward));
        };
        CHECK(from(0, 5, true) == way[1], "from a selected hit into the one it overlaps");
        CHECK(from(12, 4, true) == way[5], "same start, the lower entry next");
        CHECK(from(12, 7, true) == way[6], "the longer of two at one start");
        CHECK(from(24, 1, true) == way[9], "a range two entries find");
        CHECK(from(2, 2, true) == way[2], "from an inner hit");
        CHECK(from(1, 2, true) == way[2], "selected text that is no hit: behind it");
        CHECK(from(12, 7, false) == way[4], "backward: the upper entry's hit at the same start");
        CHECK(from(12, 4, false) == way[3], "backward from the upper entry's hit");
        CHECK(from(24, 1, false) == way[7], "backward from a range two entries find");
        CHECK(from(8, 2, false) == way[1], "backward from an inner hit: the hit around it starts before the walk");
        CHECK(from(0, 5, false) == "-", "nothing before the first hit");

        // a restart begins at the anchor in any case, a selected hit does not hold it
        Walk::From again;
        again.anchor = 5;
        again.selStart = 0;
        again.selLength = 5;
        again.restart = true;
        Walk fresh;
        CHECK(label(d, fresh.step(sourceOf(d), true, again, all)) == way[2], "a restart begins at the anchor");

        // the text changed and nothing told: a remembered hit that is gone is not shown
        Doc changed = d;
        Editor stale;
        click(stale, changed, all, true);
        click(stale, changed, all, true);
        changed.text.replace(6, 5, "hxxxo");
        CHECK(label(changed, click(stale, changed, all, true)) == "12:test/2", "stale memory is dropped");
        CHECK(label(changed, click(stale, changed, all, false)) == "2:ll/1", "the way back after that");

        // a changed state: a new walk, and a step that found nothing leaves no older walk in charge
        Doc two;
        two.text = "hallo ll";
        two.entries = { { Entry::Literal, "hallo" }, { Entry::Literal, "ll" } };
        Editor toggled;
        CHECK(label(two, click(toggled, two, { 0, 1 }, true)) == "0:hallo/0", "both entries");
        toggled.state = 2;
        CHECK(!click(toggled, two, { 0 }, true).found(), "nothing behind without the second entry");
        toggled.state = 1;
        CHECK(label(two, click(toggled, two, { 0, 1 }, true)) == "2:ll/1", "the entry is back, so are its hits");
        toggled.state = 3;
        two.text = "hallo ll ll";
        CHECK(label(two, click(toggled, two, { 0, 1 }, true)) == "6:ll/1", "a new state, a new walk from the selected hit");
        CHECK(label(two, click(toggled, two, { 0, 1 }, true)) == "9:ll/1", "which sees the new text");

        // empty hits never hold the walk
        Doc lines;
        lines.text = "ab\n\ncd";
        lines.entries = { { Entry::LineStart, "" }, { Entry::LineEnd, "" }, { Entry::Literal, "b" } };
        const std::vector<std::size_t> three = allEntries(lines);
        const char* const empties[] = { "0:/0", "1:b/2", "2:/1", "3:/0", "4:/0", "6:/1" };
        Editor em;
        for (const char* stop : empties) CHECK(label(lines, click(em, lines, three, true)) == stop, "empty hits forward");
        CHECK(!click(em, lines, three, true).found(), "empty hits: the end");
        for (std::size_t i = 5; i-- > 0; ) CHECK(label(lines, click(em, lines, three, false)) == empties[i], "empty hits backward");
        CHECK(!click(em, lines, three, false).found(), "empty hits: the start");
        CHECK(label(lines, click(em, lines, three, false, true)) == "6:/1", "around to an empty hit at the end");
        CHECK(label(lines, click(em, lines, three, true, true)) == "0:/0", "around to an empty hit at the start");
        Editor caret;
        caret.selStart = 6;
        CHECK(label(lines, click(caret, lines, three, false)) == "4:/0", "backward: the empty hit at the cursor is the cursor");
        caret.selStart = 3; caret.selLength = 0;
        CHECK(label(lines, click(caret, lines, three, true)) == "3:/0", "forward from a cursor: the empty hit there counts");
        CHECK(label(lines, click(caret, lines, three, true)) == "4:/0", "and the walk goes on");
    }

    // 9) Random clicks, moves and changes. Every result is a hit of its entry. While nothing changed since the last
    // hit, the steps keep their order; after a change the caller reports, the step is that of a walk without memory.
    {
        static const char* const literals[] = { "a", "b", "ab", "ba", "aa", "aba", "1", "b1", "a\n" };
        long ordered = 0, anew = 0;
        for (int round = 0; round < 6000 && !fails; ++round) {
            Doc d;
            const int length = static_cast<int>(rng() % 40);
            for (int i = 0; i < length; ++i) d.text.push_back("ab1\n"[rng() % 4]);
            const int count = 1 + static_cast<int>(rng() % 5);
            for (int i = 0; i < count; ++i) {
                const unsigned kind = rng() % 10;
                if (kind == 0) d.entries.push_back({ Entry::Digits, "" });
                else if (kind == 1) d.entries.push_back({ Entry::LineStart, "" });
                else if (kind == 2) d.entries.push_back({ Entry::LineEnd, "" });
                else d.entries.push_back({ Entry::Literal, literals[rng() % 9] });
            }
            std::vector<bool> on(d.entries.size(), true);
            unsigned edits = 0;
            auto active = [&]() {
                std::vector<std::size_t> v;
                for (std::size_t i = 0; i < on.size(); ++i) if (on[i]) v.push_back(i);
                return v;
            };
            // what the plugin's value is made of here: the edits it heard of and the entries switched on
            auto stateNow = [&]() {
                std::uint64_t v = 1 + edits;
                for (std::size_t i = 0; i < on.size(); ++i) v = v * 2 + (on[i] ? 1 : 0);
                return v;
            };

            Editor ed;
            ed.selStart = static_cast<Sci_Position>(rng() % (d.text.size() + 1));
            // the last step: what the plugin could see then, and the text it ran on
            std::uint64_t seenState = 0;
            Sci_Position seenStart = -1, seenLength = 0;
            std::string seenText;
            Hit last;
            bool remembers = false;   // the walk still is the one that led to the last hit
            bool blind = false;       // the text changed and nothing told
            for (int stepNo = 0; stepNo < 30 && !fails; ++stepNo) {
                const unsigned op = rng() % 20;
                if (op < 16) {
                    const bool forward = op < 9;
                    const bool wrap = rng() % 4 == 0;
                    ed.state = stateNow();
                    const bool seen = ed.state != seenState || ed.selStart != seenStart || ed.selLength != seenLength;
                    const bool goesOn = !seen && remembers;
                    if (!seen && d.text != seenText) blind = true;
                    if (seen) blind = false;

                    Editor bare;
                    bare.selStart = ed.selStart;
                    bare.selLength = ed.selLength;
                    bare.state = ed.state;
                    auto press = [&](Editor& editor, bool& wentAround) {
                        Hit h = click(editor, d, active(), forward);
                        wentAround = false;
                        if (!h.found() && wrap) { h = click(editor, d, active(), forward, true); wentAround = h.found(); }
                        return h;
                    };
                    bool around = false, bareAround = false;
                    const Hit got = press(ed, around);
                    if (!goesOn && !blind) {
                        const Hit want = press(bare, bareAround);
                        ++anew;
                        CHECK(got.found() == want.found() && (!got.found() || sameHit(got, want)) && around == bareAround, "a reported change: as a walk without memory");
                    }
                    if (got.found()) {
                        CHECK(on[got.entry] && forwardOf(d, got.entry, got.pos).sameRange(got), "a hit of an entry that is switched on");
                        if (goesOn && !blind && !around) {
                            const bool after = got.pos > last.pos || (got.pos == last.pos && got.entry > last.entry);
                            const bool before = got.pos < last.pos || (got.pos == last.pos && got.entry < last.entry);
                            ++ordered;
                            CHECK(forward ? after : before, "unchanged steps keep their order");
                        }
                        last = got;
                        remembers = true;
                    }
                    else if (!goesOn) {
                        remembers = false;
                    }
                    seenState = ed.state;
                    seenStart = ed.selStart;
                    seenLength = ed.selLength;
                    seenText = d.text;
                    if (fails) std::printf("  text=[%s] step %d\n", d.text.c_str(), stepNo);
                }
                else if (op == 16) {
                    ed.selStart = static_cast<Sci_Position>(rng() % (d.text.size() + 1));
                    ed.selLength = 0;
                }
                else if (op == 17 && !d.text.empty()) {
                    d.text[rng() % d.text.size()] = "ab1\n"[rng() % 4];
                    ++edits;
                }
                else if (op == 18) {
                    const std::size_t i = rng() % on.size();
                    on[i] = !on[i];
                }
                else if (op == 19 && !d.text.empty()) {
                    d.text[rng() % d.text.size()] = "ab1\n"[rng() % 4];   // no sign of it at all
                }
            }
        }
        CHECK(ordered > 20000 && anew > 20000, "the random clicks cover both kinds of steps");
    }

    if (fails) std::printf("list_hit_walk_qa: %d FAILED\n", fails);
    else std::printf("list_hit_walk_qa: all passed\n");
    return fails ? 1 : 0;
}
