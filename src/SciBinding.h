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

#include "Scintilla.h"

// How a document is reached: by Scintilla's direct function, or by a message to its window once Notepad++ closes.
// The panel makes it for a view or for the hidden buffer of a run over files; who works on the document only sends.
struct SciBinding {
    SciFnDirect direct = nullptr;
    sptr_t pointer = 0;
    SciFnDirect message = nullptr;      // takes the window in place of the pointer
    sptr_t window = 0;
    const bool* closing = nullptr;

    sptr_t send(unsigned int iMessage, uptr_t wParam = 0, sptr_t lParam = 0) const
    {
        // On exit Notepad++ destroys its views: a direct call could reach a deleted one, a message cannot
        if (direct && !*closing) return direct(pointer, iMessage, wParam, lParam);
        return message(window, iMessage, wParam, lParam);
    }
};
