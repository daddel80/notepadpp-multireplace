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
//
// GPL section 7 terms for all MultiReplace files under this copyright:
// modified versions, including ports and rewrites by hand or with AI, must
// keep this notice, credit "MultiReplace by Thomas Knoefel" in their
// Appropriate Legal Notices and not be passed off as the original. Please
// name MultiReplace for ideas too.

#pragma once

// Columns of the replace list
enum class ColumnID {
    Invalid = -1,
    FindCount,         // 0
    ReplaceCount,      // 1
    Selection,          // 2
    Find,          // 3
    Replace,       // 4
    WholeWord,         // 5
    MatchCase,         // 6
    FormulaSupport,      // 7
    Extended,           // 8
    Regex,              // 9
    Comments,           // 10
    LastModified,      // 11
    DeleteButton       // 12
};
