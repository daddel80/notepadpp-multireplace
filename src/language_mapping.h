// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2023 Thomas Knoefel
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

#pragma once
#include <string_view>
#include <cstddef>
#include "ListColumns.h"

// ============================================================
// Language Key-Value Pairs (English defaults)
// ============================================================
struct LangKv {
    std::wstring_view k;
    std::wstring_view v;
};

extern const LangKv ENGLISH_PAIRS[];
extern const size_t ENGLISH_PAIRS_COUNT;

// ============================================================
// UI Control Mappings for Language Refresh
// ============================================================

// Control ID -> Language Key (for SetWindowText)
struct UiTextMapping {
    int controlId;
    const wchar_t* langKey;
};

// Control ID -> Language Key (for Tooltips - future use)
struct UiTooltipMapping {
    int controlId;
    const wchar_t* langKey;
};

// ColumnId -> Language Key (for ListView headers)
struct UiHeaderMapping {
    ColumnId columnId;
    const wchar_t* langKey;
};

// ============================================================
// Main Panel Mappings
// ============================================================
extern const UiTextMapping CONTROL_TEXT_MAPPINGS[];
extern const size_t CONTROL_TEXT_MAPPINGS_COUNT;

extern const UiTooltipMapping TOOLTIP_MAPPINGS[];
extern const size_t TOOLTIP_MAPPINGS_COUNT;

extern const UiHeaderMapping HEADER_TEXT_MAPPINGS[];
extern const size_t HEADER_TEXT_MAPPINGS_COUNT;

extern const UiHeaderMapping HEADER_TOOLTIP_MAPPINGS[];
extern const size_t HEADER_TOOLTIP_MAPPINGS_COUNT;
