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

// Engine-level QA for Find Previous on the real Scintilla Document and the N++ Boost regex bridge: SearchCore and
// ColumnLayout as the plugin runs them, over a Document that answers their messages.
// VERBATIM: the start of handleFindPrevButton (the start of the current selection, the cursor
// without one, an empty hit there being the current position; the end of a new selection in the
// Selection scope).
// The reference is what a forward walk over the text, each range of a scope or each selected cell finds.
//   A  from every cursor position: the last hit that ends at or before the cursor, else (wrap) the last hit
//   B  pressing Find Previous again and again visits every hit from right to left, none twice
//   C  Selection scope (one range, ranges with a gap, touching ranges, short ranges cutting words): from a
//      new selection every hit right to left, none twice; from every cursor in the scope the last hit before it
//   D  CSV column scope (quotes, empty cells, CRLF, a two-character delimiter, UTF-8, literals spanning a
//      delimiter): pressing through from the end and from every cursor position the last hit before it
//   E  a run over all hits, as Replace All searches: neither what was found before it (performFirstSearch) nor a search
//      in the same view while it waits for the window of a formula (searchAgain) changes its hits and captures
// Build: object files as for onepass_engine_qa (Notepad++ sources: scintilla + boostregex, Boost.Regex), then
//   g++ -std=c++20 -O2 -DNDEBUG -I$S/include -I$S/src find_prev_engine_qa.cpp ../SearchCore.cpp ../ColumnLayout.cpp
//       ../OnePassHits.cpp encoding_utf8.cpp *.o -lboost_regex -o find_prev_engine_qa
#include <cstddef>
#include <cstdlib>
#include <cstdint>
#include <cstdarg>
#include <cassert>
#include <cstring>
#include <cstdio>
#include <cmath>
#include <stdexcept>
#include <new>
#include <utility>
#include <string>
#include <string_view>
#include <vector>
#include <array>
#include <map>
#include <set>
#include <forward_list>
#include <optional>
#include <algorithm>
#include <iterator>
#include <memory>
#include <regex>
#include "ScintillaTypes.h"
#include "ILoader.h"
#include "ILexer.h"
#include "Debugging.h"
#include "Geometry.h"
#include "Platform.h"
#include "CharacterType.h"
#include "CharacterCategoryMap.h"
#include "Position.h"
#include "SplitVector.h"
#include "Partitioning.h"
#include "RunStyles.h"
#include "CellBuffer.h"
#include "PerLine.h"
#include "CharClassify.h"
#include "Decoration.h"
#include "CaseFolder.h"
#include "Document.h"
#include "UniConversion.h"
#include "../RunOptions.h"
#include "../SearchCore.h"
using namespace Scintilla; using namespace Scintilla::Internal;
static constexpr int kCpUtf8 = 65001;

// Platform stubs so Document links headless
namespace Scintilla::Internal {
void Platform::Assert(const char* c, const char* file, int line) noexcept { std::fprintf(stderr, "Assertion [%s] failed at %s %d\n", c, file, line); std::abort(); }
void Platform::DebugPrintf(const char*, ...) noexcept {}
void Platform::DebugDisplay(const char*) noexcept {}
bool Platform::ShowAssertionPopUps(bool) noexcept { return false; }
ColourRGBA Platform::Chrome() { return ColourRGBA(0xe0, 0xe0, 0xe0); }
ColourRGBA Platform::ChromeHighlight() { return ColourRGBA(0xff, 0xff, 0xff); }
const char* Platform::DefaultFont() { return "monospace"; }
int Platform::DefaultFontSize() { return 10; }
unsigned int Platform::DoubleClickTime() { return 500; }
}

static FindOption fo(int v) { return static_cast<FindOption>(v); }
static int findFlags(bool regex) { return buildSearchFlags(/*wholeWord=*/false, /*matchCase=*/true, regex, /*dotMatchesNL=*/false, /*isReplaceAll=*/false); }

// A document the units reach by messages, handed to the Document as Editor::WndProc does
struct Doc {
    Document* d;
    Sci::Position targetStart = 0, targetEnd = 0;
    int searchFlags = 0;
    const bool closing = false;
    std::vector<SelectionRange> area;
    ColumnLayout columns;
    DocTarget target{ { answer, reinterpret_cast<sptr_t>(this), answer, reinterpret_cast<sptr_t>(this), &closing }, area, columns };
    SearchCore core{ target };

    explicit Doc(const std::string& s) {
        d = new Document(DocumentOption::Default); d->AddRef(); d->SetDBCSCodePage(kCpUtf8); d->SetUndoCollection(false);
        d->SetCaseFolder(std::make_unique<CaseFolderUnicode>());
        d->InsertString(0, s.c_str(), s.size());
    }
    ~Doc() { d->Release(); }
    Doc(const Doc&) = delete;
    Doc& operator=(const Doc&) = delete;
    Sci::Position len() const { return d->Length(); }
    Sci::Position positionAfter(Sci::Position p) const { return d->MovePositionOutsideChar(p + 1, 1, true); }   // SCI_POSITIONAFTER
    bool isCursorPosition(Sci::Position p) const { return d->MovePositionOutsideChar(p, 1, true) == p; }      // not inside CRLF or a character

    static sptr_t answer(sptr_t self, unsigned int message, uptr_t wParam, sptr_t lParam) {
        Doc& doc = *reinterpret_cast<Doc*>(self);
        const Document& d = *doc.d;
        const Sci::Position at = static_cast<Sci::Position>(wParam);
        switch (message) {
        case SCI_GETLENGTH: return d.Length();
        case SCI_GETCODEPAGE: return kCpUtf8;
        case SCI_POSITIONAFTER: return doc.positionAfter(at);
        case SCI_GETLINECOUNT: return d.LinesTotal();
        case SCI_LINEFROMPOSITION: return d.SciLineFromPosition(at);
        case SCI_POSITIONFROMLINE: return d.LineStart(at);
        case SCI_LINELENGTH: return d.LineStart(at + 1) - d.LineStart(at);
        case SCI_GETLINE:
            d.GetCharRange(reinterpret_cast<char*>(lParam), d.LineStart(at), d.LineStart(at + 1) - d.LineStart(at));
            return d.LineStart(at + 1) - d.LineStart(at);
        case SCI_SETSEARCHFLAGS: doc.searchFlags = static_cast<int>(wParam); return 0;
        case SCI_SETTARGETRANGE: doc.targetStart = at; doc.targetEnd = lParam; return 0;
        case SCI_GETTARGETEND: return doc.targetEnd;
        case SCI_SEARCHINTARGET: {
            Sci::Position l = at;
            const Sci::Position p = doc.d->FindText(doc.targetStart, doc.targetEnd, reinterpret_cast<const char*>(lParam), fo(doc.searchFlags), &l);
            if (p >= 0) { doc.targetStart = p; doc.targetEnd = p + l; }
            return p;
        }
        default: std::fprintf(stderr, "message %u has no answer here\n", message); std::abort();
        }
    }
};

struct Hit {
    Sci::Position pos = -1, len = 0;
    bool operator==(const Hit& o) const { return pos == o.pos && len == o.len; }
};

// Find Previous from start as the button runs it: its options are in the context, the area and the columns in the target
static Hit searchBackward(Doc& doc, Sci::Position start, const std::string& pat, int flags, Sci::Position skipEmptyAt, bool inArea, bool inColumns) {
    SearchContext context;
    context.findText = pat;
    context.searchFlags = flags;
    context.docLength = doc.len();
    context.isColumnMode = inColumns;
    context.isSelectionMode = context.useStoredSelections = inArea;
    context.skipEmptyAt = skipEmptyAt;
    doc.target.sci.send(SCI_SETSEARCHFLAGS, static_cast<uptr_t>(flags));
    const SearchResult r = doc.core.performSearchBackward(context, start);
    return { r.pos, r.length };
}
static Hit backward(Doc& doc, Sci::Position start, const std::string& pat, int flags, Sci::Position skipEmptyAt) {
    return searchBackward(doc, start, pat, flags, skipEmptyAt, false, false);
}
// handleFindPrevButton, single mode, All Text, wrap around on
static Hit findPrevious(Doc& doc, Sci::Position selStart, const std::string& pat, int flags) {
    const Hit h = backward(doc, selStart, pat, flags, selStart);
    return (h.pos >= 0) ? h : backward(doc, doc.len(), pat, flags, -1);
}

using ScopeRange = std::pair<Sci::Position, Sci::Position>;
static Hit scopeBackward(Doc& doc, const std::vector<ScopeRange>& scope, Sci::Position start, const std::string& pat, int flags,
                         Sci::Position skipEmptyAt) {
    doc.area.clear();
    for (const ScopeRange& r : scope) doc.area.push_back({ r.first, r.second });
    return searchBackward(doc, start, pat, flags, skipEmptyAt, true, false);
}
static Hit columnBackward(Doc& doc, Sci::Position start, const std::string& pat, int flags, Sci::Position skipEmptyAt) {
    return searchBackward(doc, start, pat, flags, skipEmptyAt, false, true);
}

// Every hit of a run and its first capture. While it waits at one, somebody searches in the view, as Notepad++ does for a
// double-click or in its Find dialog, and leaves it other options and another match.
struct RunHit {
    Hit hit;
    std::string capture;
    bool operator==(const RunHit& o) const { return hit == o.hit && capture == o.capture; }
};
static std::vector<RunHit> runOverAll(Doc& doc, const std::string& pat, int flags, bool searched, bool again) {
    SearchContext context;
    context.findText = pat;
    context.searchFlags = flags;
    context.docLength = doc.len();
    doc.target.sci.send(SCI_SETSEARCHFLAGS, static_cast<uptr_t>(flags));
    std::vector<RunHit> hits;
    Sci_Position start = 0;
    doc.core.findAll(context, start, [&](const SearchResult& r, Sci_Position next) {
        if (searched) {
            doc.target.sci.send(SCI_SETSEARCHFLAGS, SCFIND_REGEXP | SCFIND_POSIX);
            doc.target.sci.send(SCI_SETTARGETRANGE, 0, doc.len());
            doc.target.sci.send(SCI_SEARCHINTARGET, 3, reinterpret_cast<sptr_t>("(.)"));
        }
        if (again) doc.core.searchAgain(context, start, r);
        Sci::Position length = 2;
        const char* const capture = (flags & SCFIND_REGEXP) ? doc.d->SubstituteByPosition("\\1", &length) : nullptr;
        hits.push_back({ { r.pos, r.length }, capture ? std::string(capture, static_cast<size_t>(length)) : std::string() });
        start = next;
        return static_cast<Sci::Position>(hits.size()) <= 2 * doc.len();
    });
    return hits;
}

// The reference searches forward only and on its own
static Hit forward(Doc& doc, Sci::Position from, Sci::Position to, const std::string& pat, int flags) {
    Sci::Position l = static_cast<Sci::Position>(pat.size());
    const Sci::Position p = doc.d->FindText(from, to, pat.c_str(), fo(flags | static_cast<int>(SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART)), &l);
    if (p < 0 || l < 0 || p + l > doc.len() || p + l > to) return {};
    return { p, l };
}
static Sci::Position behind(Doc& doc, const Hit& r) {
    if (r.len > 0) return r.pos + r.len;
    return std::min(std::max(doc.positionAfter(r.pos), r.pos + 1), doc.len());
}
// Reference for the Selection scope: what the forward walk finds in each range, a hit on a shared edge once
static std::vector<Hit> walkScope(Doc& doc, const std::vector<ScopeRange>& scope, const std::string& pat, int flags) {
    std::vector<Hit> v;
    for (const ScopeRange& r : scope)
        for (Sci::Position pos = r.first; pos <= r.second;) {
            const Hit h = forward(doc, pos, r.second, pat, flags);
            if (h.pos < 0) break;
            if (v.empty() || !(v.back() == h)) v.push_back(h);
            if (h.len == 0 && h.pos >= r.second) break;
            pos = std::max(behind(doc, h), pos + 1);
        }
    return v;
}
// Selection scopes as selections leave them: non-empty ranges on cursor positions, sorted, one range, a gap, touching, short
static std::vector<std::vector<ScopeRange>> scopesFor(Doc& doc) {
    const Sci::Position n = doc.len();
    const std::vector<std::vector<ScopeRange>> raw = { { { 1, n - 1 } }, { { 0, n / 3 }, { n / 2, n } }, { { 0, n / 2 }, { n / 2, n } },
                                                  { { 1, 4 }, { 6, 9 }, { 11, 14 } } };
    std::vector<std::vector<ScopeRange>> out;
    for (const auto& scope : raw) {
        std::vector<ScopeRange> s;
        for (const ScopeRange& r : scope) {
            const Sci::Position a = doc.d->MovePositionOutsideChar(std::min(r.first, n), 1, true);
            const Sci::Position b = doc.d->MovePositionOutsideChar(std::min(r.second, n), 1, true);
            if (b > a) s.push_back({ a, b });
        }
        if (!s.empty()) out.push_back(s);
    }
    return out;
}

// Reference: every hit a forward walk sees, as Find All steps through the text
static std::vector<Hit> walk(Doc& doc, const std::string& pat, int flags) {
    std::vector<Hit> v;
    for (Sci::Position pos = 0; pos <= doc.len();) {
        const Hit r = forward(doc, pos, doc.len(), pat, flags);
        if (r.pos < 0) break;
        v.push_back(r);
        if (r.len == 0 && r.pos >= doc.len()) break;
        pos = std::max(behind(doc, r), pos + 1);
    }
    return v;
}

// The cells of the picked columns as ColumnLayout read them (column_layout_qa); the last one of a line runs to the next line
static std::vector<ScopeRange> pickedCells(const Doc& doc) {
    std::vector<ScopeRange> cells;
    const ColumnDelimiterData& settings = doc.columns.settings();
    for (size_t line = 0; line < doc.columns.lines().size(); ++line) {
        const LineInfo& lineInfo = doc.columns.lines()[line];
        const Sci::Position lineStart = doc.d->LineStart(static_cast<Sci::Line>(line));
        for (size_t column = 1; column <= lineInfo.positions.size() + 1; ++column) {
            if (!settings.columns.count(static_cast<int>(column))) continue;
            const Sci::Position start = (column == 1) ? 0 : lineInfo.positions[column - 2].offsetInLine + static_cast<Sci::Position>(settings.delimiterLength);
            const Sci::Position end = (column == lineInfo.positions.size() + 1) ? lineInfo.lineLength : lineInfo.positions[column - 1].offsetInLine;
            cells.push_back({ lineStart + start, lineStart + end });
        }
    }
    return cells;
}

static std::string show(const std::string& s) { std::string o; for (char c : s) o += (c == '\n') ? std::string("|") : (c == '\r') ? std::string("~") : std::string(1, c); return o; }

int main() {
    const std::vector<std::string> texts = { "foo bar foo baz foo bar", "foofoofoo", "aa\nbb\n\ncc\n", "ab cd\r\nef\r\n\r\ng",
                                             "x  yy x", "f\xC3\xA4\xC3\xA4 f\xC3\xA4\xC3\xA4\n\xC3\xA4", "a.b A.B aab a.b" };
    const std::vector<std::pair<std::string, bool>> pats = { { "foo", false }, { "a", false }, { "\xC3\xA4", false },
        { "^", true }, { "$", true }, { "\\b", true }, { "(?=b)", true }, { "x*", true }, { "\\w+", true }, { "fo+", true },
        { "b+|^", true }, { "^$", true }, { "\\r?\\n", true }, { "a.b", false }, { "(\\w)(\\W)?", true } };
    int failsA = 0, failsB = 0, failsC = 0, failsE = 0, cases = 0, runs = 0, scopeRuns = 0, scopeClicks = 0, notAgain = 0;
    for (const auto& t : texts) for (const auto& [pat, regex] : pats) {
        const int flags = findFlags(regex);
        Doc doc(t);
        const std::vector<Hit> hits = walk(doc, pat, flags);
        for (Sci::Position c = 0; c <= doc.len(); ++c) {   // A: cursor without selection
            if (!doc.isCursorPosition(c)) continue;
            Hit want;
            for (const Hit& h : hits) if (h.pos + h.len <= c && !(h.len == 0 && h.pos == c)) want = h;
            if (want.pos < 0 && !hits.empty()) want = hits.back();
            const Hit got = findPrevious(doc, c, pat, flags);
            ++cases;
            if (!(got == want) && ++failsA <= 8)
                std::printf("A FAIL '%s' in '%s', cursor %lld: got %lld+%lld, want %lld+%lld\n", show(pat).c_str(), show(t).c_str(),
                    (long long)c, (long long)got.pos, (long long)got.len, (long long)want.pos, (long long)want.len);
        }
        std::vector<Hit> want;   // B: from the end, every press starts at the hit the last one marked
        for (const Hit& h : hits) if (!(h.len == 0 && h.pos == doc.len())) want.insert(want.begin(), h);
        std::vector<Hit> got;
        for (Sci::Position selStart = doc.len(); got.size() <= hits.size();) {
            const Hit h = backward(doc, selStart, pat, flags, selStart);
            if (h.pos < 0) break;
            got.push_back(h);
            selStart = h.pos;
        }
        ++runs;
        if (got != want && ++failsB <= 8)
            std::printf("B FAIL '%s' in '%s': %zu presses, %zu hits expected\n", show(pat).c_str(), show(t).c_str(), got.size(), want.size());

        const int allFlags = buildSearchFlags(/*wholeWord=*/false, /*matchCase=*/true, regex);   // E: B ended at the first hit
        Doc fresh(t);
        const std::vector<RunHit> alone = runOverAll(fresh, pat, allFlags, false, false);
        notAgain += runOverAll(fresh, pat, allFlags, true, false) != alone;
        for (const bool searched : { false, true })
            if (runOverAll(doc, pat, allFlags, searched, searched) != alone && ++failsE <= 8)
                std::printf("E FAIL '%s' in '%s': other hits or captures after a search %s\n", show(pat).c_str(), show(t).c_str(),
                    searched ? "in between" : "before");

        for (const std::vector<ScopeRange>& scope : scopesFor(doc)) {   // C: Selection scope
            const std::vector<Hit> inScope = walkScope(doc, scope, pat, flags);
            const std::vector<Hit> wantC(inScope.rbegin(), inScope.rend());
            std::vector<Hit> gotC;   // a new selection starts at its end, where an empty hit counts; a follow-up at the hit
            for (Sci::Position selStart = scope.back().second, skip = -1; gotC.size() <= inScope.size();) {
                const Hit h = scopeBackward(doc, scope, selStart, pat, flags, skip);
                if (h.pos < 0) break;
                gotC.push_back(h);
                selStart = skip = h.pos;
            }
            ++scopeRuns;
            if (gotC != wantC && ++failsC <= 8)
                std::printf("C FAIL '%s' in '%s', %zu ranges: %zu presses, %zu hits expected\n", show(pat).c_str(), show(t).c_str(),
                    scope.size(), gotC.size(), wantC.size());
            for (Sci::Position c = scope.front().first; c <= scope.back().second; ++c) {   // a click inside the scope
                if (!doc.isCursorPosition(c)) continue;
                Hit wantClick;
                for (const Hit& h : inScope) if (h.pos + h.len <= c && !(h.len == 0 && h.pos == c)) wantClick = h;
                const Hit gotClick = scopeBackward(doc, scope, c, pat, flags, c);
                ++scopeClicks;
                if (!(gotClick == wantClick) && ++failsC <= 8)
                    std::printf("C FAIL '%s' in '%s', cursor %lld: got %lld+%lld, want %lld+%lld\n", show(pat).c_str(), show(t).c_str(),
                        (long long)c, (long long)gotClick.pos, (long long)gotClick.len, (long long)wantClick.pos, (long long)wantClick.len);
            }
        }
    }

    struct Csv { std::string text; std::wstring delimiter, quote; };   // D: column scope
    const std::vector<Csv> csvs = { { "a,foo,bar\nfoo,x,foofoo\n,,foo\nlast,foo", L",", L"" },
        { "\"a,b\",foo,\"x\"\"y\"\nfoo,\"foo,bar\",z\n", L",", L"\"" }, { "a;foo\r\nfoo;b;\r\n;foo bar;x\r\n", L";", L"" },
        { "a::foo::b\nfoo::::c\nx::y::foo\n", L"::", L"" }, { "\xC3\xA4,f\xC3\xB6\xC3\xB6,x\nf\xC3\xB6\xC3\xB6,\xC3\xA4\n", L",", L"" },
        { "xxab,cd\nab,c\nfoob,car\n", L",", L"" } };
    const std::vector<std::wstring> columnSets = { L"1", L"2", L"3", L"1,3", L"2,3", L"1,2,3", L"4" };
    const std::vector<std::pair<std::string, bool>> csvPats = { { "foo", false }, { "o", false }, { "ab,c", false },
        { "fo+", true }, { "\\w+", true }, { ".+", true }, { "[^,;]+", true }, { "$", true }, { "^", true }, { "\\b", true },
        { "o*", true }, { "f\xC3\xB6+", true }, { "b,c", true } };
    int failsD = 0, columnRuns = 0, columnClicks = 0;
    for (const Csv& csv : csvs) for (const std::wstring& cols : columnSets) for (const auto& [pat, regex] : csvPats) {
        const int flags = findFlags(regex);
        Doc doc(csv.text);
        const bool taken = doc.columns.setInput(doc.target.sci, { cols, csv.delimiter, csv.quote }) == ColumnLayout::InputError::None;
        doc.columns.readAll(doc.target.sci);
        const std::vector<ScopeRange> cells = pickedCells(doc);
        const std::vector<Hit> inCells = walkScope(doc, cells, pat, flags);
        std::vector<Hit> wantD;   // from the end of the text, where an empty hit is the cursor itself
        for (auto it = inCells.rbegin(); it != inCells.rend(); ++it) if (!(it->len == 0 && it->pos == doc.len())) wantD.push_back(*it);
        std::vector<Hit> gotD;
        for (Sci::Position selStart = doc.len(); gotD.size() <= inCells.size();) {
            const Hit h = columnBackward(doc, selStart, pat, flags, selStart);
            if (h.pos < 0) break;
            gotD.push_back(h);
            selStart = h.pos;
        }
        ++columnRuns;
        if ((!taken || gotD != wantD) && ++failsD <= 8)
            std::printf("D FAIL '%s' in '%s', columns %ls: %zu presses, %zu hits expected\n", show(pat).c_str(), show(csv.text).c_str(),
                cols.c_str(), gotD.size(), wantD.size());
        for (Sci::Position c = 0; c <= doc.len(); ++c) {
            if (!doc.isCursorPosition(c)) continue;
            Hit wantClick;
            for (const Hit& h : inCells) if (h.pos + h.len <= c && !(h.len == 0 && h.pos == c)) wantClick = h;
            const Hit gotClick = columnBackward(doc, c, pat, flags, c);
            ++columnClicks;
            if (!(gotClick == wantClick) && ++failsD <= 8)
                std::printf("D FAIL '%s' in '%s', cursor %lld: got %lld+%lld, want %lld+%lld\n", show(pat).c_str(), show(csv.text).c_str(),
                    (long long)c, (long long)gotClick.pos, (long long)gotClick.len, (long long)wantClick.pos, (long long)wantClick.len);
        }
    }
    std::printf("A  %d cursor positions: %d wrong\nB  %d texts x patterns pressed through: %d wrong\n", cases, failsA, runs, failsB);
    std::printf("C  %d scopes pressed through, %d cursor positions in them: %d wrong\n", scopeRuns, scopeClicks, failsC);
    std::printf("D  %d column runs pressed through, %d cursor positions in them: %d wrong\n", columnRuns, columnClicks, failsD);
    std::printf("E  %d runs after another search and searched into at each hit: %d wrong, without searchAgain %d\n", runs, failsE, notAgain);
    const bool ok = failsA == 0 && failsB == 0 && failsC == 0 && failsD == 0 && failsE == 0 && notAgain > 0;
    std::printf("\n%s\n", ok ? "ALL CHECKS PASSED" : "CHECKS FAILED");
    return ok ? 0 : 1;
}
