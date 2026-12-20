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

// QA for ListSearch: the search bar of the list finds the next or previous matching entry, around the end of the
// list, with its place among all matching entries. On Windows also the case folding in many scripts.
// Build: g++ -std=c++17 -O1 -g -fsanitize=address,undefined -I.. list_search_qa.cpp -o list_search_qa
//        cl /std:c++20 /EHsc /utf-8 /W4 /WX /I.. list_search_qa.cpp
#include "ListSearch.h"

#include <cstdio>
#include <random>
#include <string>
#include <vector>

using namespace ListSearch;

static int fails = 0;
#define CHECK(cond, what) do { if (!(cond)) { if (++fails <= 20) std::printf("FAIL %s (line %d)\n", what, __LINE__); } } while (0)

static Found findIn(const std::vector<bool>& rows, int start, bool forward)
{
    return find(static_cast<int>(rows.size()), start, forward, [&rows](int i) { return rows[static_cast<std::size_t>(i)]; });
}

static bool is(const Found& f, int index, int position, int total, bool wrapped)
{
    return f.index == index && f.position == position && f.total == total && f.wrapped == wrapped;
}

// Reference: step row by row from the start, around the end, as the search bar did before
static Found reference(const std::vector<bool>& rows, int start, bool forward)
{
    Found r;
    const int n = static_cast<int>(rows.size());
    for (int i = 0; i < n; ++i) if (rows[static_cast<std::size_t>(i)]) ++r.total;
    if (r.total == 0) return r;
    const int step = forward ? 1 : -1;
    int i = (start < 0) ? (forward ? 0 : n - 1) : start + step;
    for (int count = 0; count < n; ++count, i += step) {
        if (i >= n) { i = 0; r.wrapped = start >= 0; }
        if (i < 0) { i = n - 1; r.wrapped = start >= 0; }
        if (rows[static_cast<std::size_t>(i)]) { r.index = i; break; }
    }
    // a lone match at the start itself is reached after a full round
    if (start >= 0 && r.index == start) r.wrapped = true;
    for (int k = 0; k <= r.index; ++k) if (rows[static_cast<std::size_t>(k)]) ++r.position;
    return r;
}

#ifdef _WIN32
static bool same(const wchar_t* a, const wchar_t* b) { return fold(a) == fold(b); }
#endif

int main()
{
    // 1) Fixed cases: rows 1, 4 and 6 of 8 match
    {
        const std::vector<bool> rows = { false, true, false, false, true, false, true, false };
        CHECK(is(findIn(rows, -1, true), 1, 1, 3, false), "no selection, forward: the first");
        CHECK(is(findIn(rows, -1, false), 6, 3, 3, false), "no selection, backward: the last");
        CHECK(is(findIn(rows, 1, true), 4, 2, 3, false), "from a match to the next");
        CHECK(is(findIn(rows, 2, true), 4, 2, 3, false), "from a row between");
        CHECK(is(findIn(rows, 6, true), 1, 1, 3, true), "around the end");
        CHECK(is(findIn(rows, 7, true), 1, 1, 3, true), "from the last row around");
        CHECK(is(findIn(rows, 4, false), 1, 1, 3, false), "backward to the previous");
        CHECK(is(findIn(rows, 1, false), 6, 3, 3, true), "backward around the start");
        CHECK(is(findIn(rows, 0, false), 6, 3, 3, true), "backward from the first row around");
    }
    {
        const std::vector<bool> one = { false, false, true, false };
        CHECK(is(findIn(one, 2, true), 2, 1, 1, true), "a lone match finds itself after a round");
        CHECK(is(findIn(one, 2, false), 2, 1, 1, true), "backward as well");
        CHECK(is(findIn(one, 0, true), 2, 1, 1, false), "the lone match ahead");
        const std::vector<bool> none = { false, false };
        CHECK(!findIn(none, 0, true).found() && findIn(none, 0, true).total == 0, "nothing matches");
        CHECK(!findIn({}, -1, true).found(), "an empty list");
    }

    // 2) Random lists against the row-by-row reference
    std::mt19937 rng(20261202);
    for (int round = 0; round < 20000; ++round) {
        std::vector<bool> rows(rng() % 12);
        for (std::size_t i = 0; i < rows.size(); ++i) rows[i] = rng() % 3 == 0;
        const int start = rows.empty() ? -1 : static_cast<int>(rng() % (rows.size() + 1)) - 1;
        const bool forward = rng() % 2 == 0;
        const Found got = findIn(rows, start, forward);
        const Found want = reference(rows, start, forward);
        CHECK(got.index == want.index && got.position == want.position && got.total == want.total && got.wrapped == want.wrapped,
            "random list as the reference");
    }

    // 3) Greek final sigma folds to the other small sigma
    {
        std::wstring word = L"\x03BF\x03B4\x03BF\x03C2";
        foldSigma(word);
        CHECK(word == L"\x03BF\x03B4\x03BF\x03C3", "final sigma");
    }

#ifdef _WIN32
    // 4) Case ignored in the scripts that have case; scripts without case stay as they are
    CHECK(same(L"HALLO", L"hallo"), "Latin");
    CHECK(same(L"\x00C4\x00D6\x00DC", L"\x00E4\x00F6\x00FC"), "German umlauts");
    CHECK(same(L"\x00C9\x00C8\x00CA\x00C7", L"\x00E9\x00E8\x00EA\x00E7"), "French accents");
    CHECK(same(L"\x0141\x015A\x017B\x0106", L"\x0142\x015B\x017C\x0107"), "Polish");
    CHECK(same(L"\x010C\x0158\x017D\x011A", L"\x010D\x0159\x017E\x011B"), "Czech");
    CHECK(same(L"\x0150\x0170", L"\x0151\x0171"), "Hungarian");
    CHECK(same(L"\x00C5\x00C6\x00D8", L"\x00E5\x00E6\x00F8"), "Danish");
    CHECK(same(L"\x00D1\x00C3\x00D5", L"\x00F1\x00E3\x00F5"), "Spanish and Portuguese");
    CHECK(same(L"\x011E\x015E\x00C7", L"\x011F\x015F\x00E7"), "Turkish letters besides i");
    CHECK(same(L"\x041F\x0420\x0418\x0412\x0415\x0422", L"\x043F\x0440\x0438\x0432\x0435\x0442"), "Russian");
    CHECK(same(L"\x0401\x0407\x0404\x0406\x0490", L"\x0451\x0457\x0454\x0456\x0491"), "Ukrainian");
    CHECK(same(L"\x03A3\x039F\x03A6\x0399\x0391", L"\x03C3\x03BF\x03C6\x03B9\x03B1"), "Greek");
    CHECK(same(L"\x039F\x0394\x039F\x03A3", L"\x03BF\x03B4\x03BF\x03C2"), "Greek final sigma");
    CHECK(same(L"\x0386\x0388\x0389", L"\x03AC\x03AD\x03AE"), "Greek with accents");
    CHECK(same(L"\x0531\x0532\x0533", L"\x0561\x0562\x0563"), "Armenian");
    CHECK(same(L"\xFF21\xFF22\xFF23", L"\xFF41\xFF42\xFF43"), "fullwidth Latin");
    CHECK(fold(L"\x65E5\x672C\x8A9E") == L"\x65E5\x672C\x8A9E", "Japanese unchanged");
    CHECK(fold(L"\x4E2D\x6587") == L"\x4E2D\x6587", "Chinese unchanged");
    CHECK(fold(L"\x05E2\x05D1\x05E8\x05D9\x05EA") == L"\x05E2\x05D1\x05E8\x05D9\x05EA", "Hebrew unchanged");
    CHECK(fold(L"") == L"", "empty text");
    CHECK(!same(L"\x00DF", L"ss"), "sharp s is not ss");

    // Not checked: they depend on the casing tables of the Windows version
    std::printf("info: capital sharp s %s, Georgian Mtavruli %s, Cherokee %s, Deseret %s, Turkish dotted I %s\n",
        same(L"\x1E9E", L"\x00DF") ? "folds" : "differs",
        same(L"\x1C90\x1C91", L"\x10D0\x10D1") ? "folds" : "differs",
        same(L"\x13A0", L"\xAB70") ? "folds" : "differs",
        same(L"\xD801\xDC00", L"\xD801\xDC28") ? "folds" : "differs",
        same(L"\x0130", L"i") ? "folds to i" : "differs from i");
#endif

    if (fails) std::printf("list_search_qa: %d FAILED\n", fails);
    else std::printf("list_search_qa: all passed\n");
    return fails ? 1 : 0;
}
