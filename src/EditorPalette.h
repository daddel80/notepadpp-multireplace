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

#include <cstdint>

// Colors MR draws into the text, fitted to the editor's theme. Notepad++'s dark mode only tells how
// the interface looks; the theme decides what lies behind the text.
namespace EditorPalette {

    using Color = std::uint32_t;                 // a Windows COLORREF, 0x00BBGGRR
    constexpr Color NO_COLOR = 0xFFFFFFFF;

    // Least contrast ratios (WCAG)
    constexpr double MARK_CONTRAST = 3.0;        // dots, frames and colored labels against their background
    constexpr double TEXT_CONTRAST = 4.5;        // text on a background MR paints itself
    constexpr double FILL_CONTRAST = 3.0;        // the theme's text over a fill MR lays under it, at most the theme's own
    constexpr double DIMMED_SHARE_DARK = 0.65;   // dimmed text keeps this share of the text's contrast, logarithmic
    constexpr double DIMMED_SHARE_LIGHT = 0.45;  // on a light background, where dark text looks dimmed later
    constexpr double DIMMED_CONTRAST = 3.0;      // dimmed text against its background, at least
    constexpr double BAND_CONTRAST = 1.4;        // a band behind selected rows against the list

    // What a view paints behind the text; dark when white stands out more than black
    struct Theme {
        Color background = 0xFFFFFF;
        Color text = 0x000000;
        Color caretLine = NO_COLOR;              // the current line's background, if it is filled
        bool dark = false;
    };
    Theme makeTheme(Color background, Color text, Color caretLine = NO_COLOR);

    double contrast(Color a, Color b);           // 1 to 21
    bool isDark(Color background);
    Color blend(Color over, Color under, int alpha);   // alpha 0 to 255, as Scintilla lays a fill over the background

    // A mark at least MARK_CONTRAST off the background and, where possible, off the current line
    Color visible(Color color, const Theme& theme);
    // Text with at least the given contrast to its background
    Color readable(Color text, Color background, double minimum = TEXT_CONTRAST);
    // The highest alpha up to the given one at which a fill under the theme's text keeps FILL_CONTRAST
    int fillAlpha(Color fill, int alpha, const Theme& theme);
    // For fills that share one alpha: the fill moved towards the background until the text over it drawn at alpha
    // keeps FILL_CONTRAST, which looks as the fill at fillAlpha does
    Color fillColor(Color fill, int alpha, const Theme& theme);
    // Text of an inactive entry: on the way to the background as far as it keeps its share of the text's
    // contrast, DIMMED_SHARE_LIGHT or DIMMED_SHARE_DARK by the background, and DIMMED_CONTRAST
    Color dimmed(Color text, Color background);
    // A band behind selected rows: from the background towards the text until it stands BAND_CONTRAST off the
    // background, no further than the text keeps FILL_CONTRAST, or the theme's own contrast where that is lower
    Color band(Color background, Color text);
}
