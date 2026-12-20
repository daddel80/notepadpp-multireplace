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

#include "EditorIndicators.h"

namespace EditorIndicators {

    int Pool::id(Kind kind)
    {
        int& id = _ids[static_cast<std::size_t>(kind)];
        if (id == UNASKED) id = ask();
        return id;
    }

    int Pool::peek(Kind kind) const noexcept
    {
        const int id = _ids[static_cast<std::size_t>(kind)];
        return id == UNASKED ? NONE_LEFT : id;
    }

    int Pool::ask()
    {
        if (!_picking) {
            const int got = _allocate ? _allocate() : NOT_HANDED_OUT;
            if (got != NOT_HANDED_OUT) return got >= 0 ? got : NONE_LEFT;
            _picking = true;
        }
        return _nextPick <= LAST_PLUGIN ? _nextPick++ : NONE_LEFT;
    }

    Pool& shared()
    {
        static Pool pool;
        return pool;
    }
}
