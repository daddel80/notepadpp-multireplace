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
#include <functional>
#include <string>
#include <vector>

#ifdef _WIN32
#include <windows.h>
#endif

// The search bar of the list: the entries whose texts contain the search text, case ignored in every script
namespace ListSearch {

    // The entry a search lands on, its place among all entries that match and their number
    struct Found {
        int index = -1;
        int position = 0;     // 1 for the first matching entry in list order
        int total = 0;
        bool wrapped = false; // it lies behind the start, forward, or before it, backward
        bool found() const { return index >= 0; }
    };

    // The next matching entry after start, or the previous one before it; around the end of the list if needed.
    // A start of -1 searches from the first entry forward, from the last backward.
    inline Found find(int count, int start, bool forward, const std::function<bool(int)>& matches)
    {
        std::vector<int> hits;
        for (int i = 0; i < count; ++i)
            if (matches(i)) hits.push_back(i);

        Found result;
        result.total = static_cast<int>(hits.size());
        if (hits.empty()) return result;

        std::size_t at = 0;
        if (forward) {
            while (at < hits.size() && hits[at] <= start) ++at;
            if (at == hits.size()) { at = 0; result.wrapped = true; }
        }
        else {
            at = hits.size();
            while (at > 0 && start >= 0 && hits[at - 1] >= start) --at;
            if (at == 0) { at = hits.size(); result.wrapped = start >= 0; }
            --at;
        }
        result.index = hits[at];
        result.position = static_cast<int>(at) + 1;
        return result;
    }

    // Greek small sigma has two forms, the final one folds to the other
    inline void foldSigma(std::wstring& text)
    {
        for (wchar_t& c : text)
            if (c == L'\x03C2') c = L'\x03C3';
    }

#ifdef _WIN32
    // Lower case by the casing rules of Windows for all scripts, the same on every system language
    inline std::wstring fold(const std::wstring& text)
    {
        if (text.empty()) return {};
        const DWORD flags = LCMAP_LOWERCASE | LCMAP_LINGUISTIC_CASING;
        const int size = static_cast<int>(text.size());
        const int needed = LCMapStringEx(LOCALE_NAME_INVARIANT, flags, text.c_str(), size, nullptr, 0, nullptr, nullptr, 0);
        if (needed <= 0) return text;
        std::wstring folded(static_cast<std::size_t>(needed), L'\0');
        if (LCMapStringEx(LOCALE_NAME_INVARIANT, flags, text.c_str(), size, folded.data(), needed, nullptr, nullptr, 0) != needed)
            return text;
        foldSigma(folded);
        return folded;
    }
#endif
}
