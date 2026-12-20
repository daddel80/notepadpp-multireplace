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
//
// NumberParse.h
// Locale-independent text-to-double parser shared between the engine
// (where it interprets regex capture text for num()) and the match
// history module (where it interprets cached capture text for the
// same num() reads at non-zero lookback). Lives in its own header so
// neither caller has to depend on the other.
//
// The parser is permissive: it skips leading spaces and tabs, accepts a
// '+' or '-' sign and both '.' and ',' as the decimal separator,
// tolerates trailing junk after a leading number, and never throws -
// non-numeric input becomes NaN so the formula author can either
// propagate it or guard with an isfinite() check.

#pragma once

#include <string>

namespace MultiReplaceEngine {

    // Parse `s` as a double. Returns:
    //   - NaN for empty input.
    //   - NaN if no digits follow the leading spaces and the sign.
    //   - NaN if the number has more than one separator ('.' or ','),
    //     whether mixed ("1.234,56") or repeated ("1.000.000"): the
    //     intended value is ambiguous (thousands grouping vs. decimal).
    //     A separator counts only when a digit follows it.
    //   - The parsed value otherwise (trailing junk after a valid
    //     numeric prefix is silently dropped: "1.5abc" -> 1.5,
    //     "1.5, rest" -> 1.5).
    //
    // Decimal separator: a single separator type is accepted. '.' is
    // the decimal point; if only ',' is present it is treated as the
    // decimal point ("1,5" -> 1.5) for European-locale data, since the
    // regex pipeline upstream cannot know which convention is in use.
    // Thousands separators are not supported - strip them in the regex.
    double parseNumber(const std::string& s);

} // namespace MultiReplaceEngine