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

#include "ColumnLayout.h"
#include "SciBinding.h"

#include <functional>
#include <string>
#include <vector>

struct ReplaceItemData;

struct SelectionRange {
    sptr_t start = 0;
    sptr_t end = 0;
};

// What an editor view has beyond its text: the selection a match is shown with, the frame of the remembered area,
// the replacement marks. The panel fills it in for its views; the hidden buffer of a run over files has none.
struct EditorServices {
    std::function<void(sptr_t start, sptr_t end)> showMatch;
    std::function<void()> frameArea;                                 // the area moved with a replacement
    const bool* marking = nullptr;                                   // Mark Replacements is switched on
    std::function<void(const ReplaceItemData& item)> markSource;     // the entry the next replacements come from
    std::function<bool(sptr_t pos, sptr_t length)> beforeReplace;    // false if there is no mark to set
    std::function<void(sptr_t newLength)> afterReplace;              // only after a true from beforeReplace
    bool ownReplace = false;                                         // set while a run replaces: frame and marks are its own business
};

// The document a search or a run works on, made by the panel for each document
struct DocTarget {
    SciBinding sci;
    std::vector<SelectionRange>& area;      // the remembered area of the Selection scope, empty for none
    ColumnLayout& columns;
    EditorServices* editor = nullptr;
    std::string filePath{};                 // for formulas, in UTF-8
    std::string fileName{};
};
