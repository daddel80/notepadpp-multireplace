// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2025 Thomas Knoefel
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

#include <windows.h>

#include <vector>

#include "EditorPalette.h"

namespace NppStyleKit {

    // ---------- Theme ----------
    namespace ThemeUtils {
        // Query Notepad++ dark mode state (uses NPPM_ISDARKMODEENABLED).
        bool isDarkMode(HWND hNpp);

        // Text colors of Notepad++'s dialog links and (?) markers: dark mode tone, else system colors.
        COLORREF linkTextColor(HWND hNpp);
        COLORREF disabledTextColor(HWND hNpp);

        // What a Scintilla view paints behind the text: the theme's default colors and the current line.
        // The colors drawn into the text follow it, not Notepad++'s dark mode.
        EditorPalette::Theme editorTheme(HWND hSci);
    }

    // ---------- Colors ----------
    namespace ColorTools {
        // Notepad++'s tab colors by id, each as the sample on its Apply Color menu item (CLR_INVALID without one).
        // Read from that menu, so a theme change or a color Notepad++ adds shows up here as well.
        std::vector<COLORREF> nppTabColors(HWND hNpp);
    }

    // ---------- Fonts ----------
    namespace FontTools {
        // Whether Windows draws this character in this font, or only the box for a missing one.
        // The fonts it falls back to count as well, and those differ between Windows versions.
        bool canDraw(HFONT font, const wchar_t* character);
    }

} // namespace NppStyleKit