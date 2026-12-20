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
#include <deque>
#include <functional>
#include <vector>

#include "Sci_Position.h"

// Find Next and Find Previous with a list: every hit of every active entry is a stop, in text order, hits
// starting at the same place in list order. A range that several entries find is one stop, of the upper entry.
// Each entry keeps its next hit and is searched again only behind its own hit, so stops may overlap and no
// entry is searched from inside one of its hits.
//
// A walk begins at an anchor: forward it takes the hits starting at or after it, backward those ending at or
// before it. The stops visited are kept, the way back is the way taken. Turning past its first or last stop, the
// walk searches from that stop, so a hit around the anchor is not lost. The plugin calls step(); start, next,
// previous and confirm are its parts.
namespace ListHitWalk {

    // A hit of a list entry; none when pos is negative
    struct Hit {
        Sci_Position pos = -1;
        Sci_Position len = 0;
        std::size_t entry = static_cast<std::size_t>(-1);
        bool found() const { return pos >= 0; }
        bool sameRange(const Hit& other) const { return pos == other.pos && len == other.len; }
    };

    // The walk's view of the document, bound by the caller (Scintilla in the plugin, a fake document in the QA).
    // Searches stay inside the search scope and allow an empty hit at the position they start from.
    struct Source {
        std::function<Hit(std::size_t entry, Sci_Position from)> forward;                        // first hit starting at or after from
        std::function<Hit(std::size_t entry, Sci_Position before, bool emptyAtBound)> backward;  // last hit ending at or before `before`, an empty one there only on request
        std::function<Sci_Position(const Hit& hit)> behind;                                       // where an entry goes on behind its hit
    };

    class Walk {
    public:
        // Where a step comes from: the position a search would start at, the selection in the editor, and one
        // value for all the walk depends on (document, text, entries, scope): while it stays the same, nothing changed
        struct From {
            Sci_Position anchor = 0;
            bool emptyAtAnchorBefore = false;
            Sci_Position selStart = 0;
            Sci_Position selLength = 0;
            std::uint64_t state = 0;
            bool restart = false;     // a new walk at the anchor in any case, as after a wrap around
        };

        // One step of Find Next or Find Previous. The walk goes on while it stands at the selection and the state is
        // that of its last step; else it begins anew: at the selection if that is a hit of the list, else at the anchor.
        Hit step(const Source& doc, bool forward, const From& from, const std::vector<std::size_t>& entries)
        {
            bool goesOn = !from.restart && from.state == _state && atStop()
                && stop().pos == from.selStart && stop().len == from.selLength;
            // The walk that goes on has this state, a new one gets it, also when it finds nothing
            _state = from.state;

            for (int attempt = 0; attempt < 2; ++attempt) {
                if (!goesOn) {
                    // A selected hit of the list is where the walk stands: it goes on from there, also into hits it overlaps
                    bool standsAtSelection = false;
                    if (!from.restart && from.selLength > 0
                        && from.anchor == (forward ? from.selStart + from.selLength : from.selStart)) {
                        start(entries, from.selStart);
                        Hit first = next(doc);
                        while (first.found() && first.pos == from.selStart && first.len != from.selLength)
                            first = next(doc);
                        standsAtSelection = first.found() && first.pos == from.selStart;
                    }
                    if (!standsAtSelection) start(entries, from.anchor, from.emptyAtAnchorBefore);
                }

                const Hit hit = forward ? next(doc) : previous(doc);
                if (!hit.found() || confirm(doc)) return hit;

                // The walk remembered a hit that is gone: once more with a new walk
                clear();
                goesOn = false;
            }
            return {};
        }

        // A new walk around the anchor. emptyAtAnchorBefore: an empty hit at the anchor lies before it (the end
        // of a newly selected area), else it is the first one after it.
        void start(std::vector<std::size_t> entries, Sci_Position anchor, bool emptyAtAnchorBefore = false)
        {
            clear();
            _entries = std::move(entries);
            _anchor = anchor;
            _emptyBefore = emptyAtAnchorBefore;
            _started = true;
        }

        void clear()
        {
            _entries.clear();
            _stops.clear();
            _ahead.clear();
            _back.clear();
            _at = 0;
            _started = _aheadSeeded = _backSeeded = false;
        }

        bool atStop() const { return !_stops.empty(); }
        const Hit& stop() const { return _stops[_at].hit; }

        // The stop after the current one; none leaves the walk where it is
        Hit next(const Source& doc)
        {
            if (!_started) return {};
            if (!_stops.empty() && _at + 1 < _stops.size())
                return _stops[++_at].hit;

            if (!_aheadSeeded) {
                // After a backward start the hits behind its last stop, else those from the anchor on
                const bool behindStop = !_stops.empty();
                const Hit last = behindStop ? _stops.back().hit : Hit{};
                _ahead.resize(_entries.size());
                for (std::size_t i = 0; i < _entries.size(); ++i) {
                    Head& head = _ahead[i];
                    head.asked = behindStop ? last.pos : _anchor;
                    head.hit = ask(doc.forward, i, head.asked);
                    if (!behindStop && _emptyBefore && head.hit.found() && head.hit.len == 0 && head.hit.pos == _anchor)
                        searchBehind(doc, i);
                }
                // at the last stop: that stop, hits of entries above it and twins come before, from the bottom up
                for (std::size_t i = _ahead.size(); behindStop && i-- > 0; ) {
                    const Hit hit = _ahead[i].hit;
                    if (!hit.found() || hit.pos != last.pos) continue;
                    bool before = hit.entry <= last.entry || hit.sameRange(last);
                    for (std::size_t j = 0; j < i && !before; ++j)
                        before = _ahead[j].hit.sameRange(hit);
                    if (before) searchBehind(doc, i);
                }
                _aheadSeeded = true;
            }

            // the nearest hit ahead, the upper entry first
            std::size_t best = NONE;
            for (std::size_t i = 0; i < _ahead.size(); ++i) {
                if (_ahead[i].hit.found() && (best == NONE || _ahead[i].hit.pos < _ahead[best].hit.pos))
                    best = i;
            }
            if (best == NONE) return {};

            const Stop taken{ _ahead[best].hit, true, _ahead[best].asked, false };
            // entries below that found the same range have used it up as well
            for (std::size_t i = best; i < _ahead.size(); ++i) {
                if (_ahead[i].hit.sameRange(taken.hit))
                    searchBehind(doc, i);
            }
            _stops.push_back(taken);
            _at = _stops.size() - 1;
            return taken.hit;
        }

        // The stop before the current one; none leaves the walk where it is
        Hit previous(const Source& doc)
        {
            if (!_started) return {};
            if (!_stops.empty() && _at > 0)
                return _stops[--_at].hit;

            if (!_backSeeded) {
                // After a forward start the hits before its first stop, else those before the anchor
                const bool beforeStop = !_stops.empty();
                const Sci_Position bound = beforeStop ? _stops.front().hit.pos : _anchor;
                _back.resize(_entries.size());
                for (std::size_t i = 0; i < _entries.size(); ++i) {
                    Head& head = _back[i];
                    head.asked = bound;
                    head.emptyAtBound = _emptyBefore && bound == _anchor;
                    head.hit = ask(doc.backward, i, head.asked, head.emptyAtBound);
                }
                _backSeeded = true;
            }

            for (;;) {
                // the nearest hit before, the lower entry first
                std::size_t best = NONE;
                for (std::size_t i = 0; i < _back.size(); ++i) {
                    if (_back[i].hit.found() && (best == NONE || _back[i].hit.pos >= _back[best].hit.pos))
                        best = i;
                }
                if (best == NONE) return {};

                const Stop taken{ _back[best].hit, false, _back[best].asked, _back[best].emptyAtBound };
                // the same range found by an entry further up is that entry's stop
                bool upper = false;
                for (std::size_t i = 0; i < best && !upper; ++i)
                    upper = _back[i].hit.sameRange(taken.hit);
                searchBefore(doc, best);
                if (upper) continue;

                _stops.push_front(taken);
                _at = 0;
                return taken.hit;
            }
        }

        // True when the current stop still is a hit of its entry: a search from the stop finds it again, else
        // the search it came from does (an entry bound to where the search starts, as with a lookbehind)
        bool confirm(const Source& doc) const
        {
            if (_stops.empty()) return false;
            const Stop& current = _stops[_at];
            if (doc.forward(current.hit.entry, current.hit.pos).sameRange(current.hit)) return true;
            const Hit again = current.forward ? doc.forward(current.hit.entry, current.asked)
                : doc.backward(current.hit.entry, current.asked, current.emptyAtBound);
            return again.sameRange(current.hit);
        }

    private:
        static constexpr std::size_t NONE = static_cast<std::size_t>(-1);

        struct Head {
            Hit hit;
            Sci_Position asked = -1;      // the position the search for it started from
            bool emptyAtBound = false;
        };
        struct Stop {
            Hit hit;
            bool forward;                 // found by a forward search from `asked`, else by a backward one
            Sci_Position asked;
            bool emptyAtBound;
        };

        template <typename Search, typename... Args>
        Hit ask(const Search& search, std::size_t i, Args... args) const
        {
            Hit hit = search(_entries[i], args...);
            hit.entry = _entries[i];
            return hit;
        }

        // The entry's next hit behind the one it holds; a hit that does not lie behind it ends the entry
        void searchBehind(const Source& doc, std::size_t i)
        {
            Head& head = _ahead[i];
            const Hit old = head.hit;
            const Sci_Position least = old.pos + (old.len > 0 ? old.len : 1);
            head.asked = doc.behind(old);
            head.hit = ask(doc.forward, i, head.asked);
            if (head.hit.found() && head.hit.pos < least) head.hit = {};
        }

        // The entry's next hit before the one it holds; a hit that does not lie before it ends the entry
        void searchBefore(const Source& doc, std::size_t i)
        {
            Head& head = _back[i];
            const Hit old = head.hit;
            head.asked = old.pos;
            head.emptyAtBound = false;
            head.hit = ask(doc.backward, i, head.asked, false);
            if (head.hit.found() && head.hit.pos >= old.pos) head.hit = {};
        }

        std::vector<std::size_t> _entries;   // the active entries in list order
        Sci_Position _anchor = -1;
        bool _emptyBefore = false;
        bool _started = false;
        std::deque<Stop> _stops;             // the stops visited, in text order
        std::size_t _at = 0;                 // the current one
        std::vector<Head> _ahead, _back;     // per entry: its next hit beyond the stops, forward and backward
        bool _aheadSeeded = false, _backSeeded = false;
        std::uint64_t _state = 0;            // the state of the last step
    };
}
