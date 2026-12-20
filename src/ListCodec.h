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
// ListCodec.h
// Bridges the list row data model (ReplaceItemData) and the CSV text
// representation. Owns the single source of truth for column order,
// row<->item mapping, the legacy positional layout, and the
// pre-V5 Regex/Extended swap detection. Sits above CSVListFormat
// (tokenizing/header) and StringUtils (cell escaping); the panel and
// clipboard paths go through here instead of hand-building rows.

#pragma once

#include "CSVListFormat.h"
#include "ReplaceItemData.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace ListCodec {

    // The canonical CSV header row (no trailing newline). Single source
    // for both file save and any future writer.
    const std::wstring& headerLine();

    // Same header with a chosen field delimiter (for the plain-CSV
    // dialect when a non-comma separator is configured).
    std::wstring headerLine(wchar_t delimiter);

    // ---- Read: CSV row -> item ----------------------------------------

    // Detect the pre-V5 layout where a "UseVariables" column placed Regex
    // before Extended, requiring the two flags to be swapped on read.
    // Returns true if the swap applies for this header.
    bool needsRegexExtendedSwap(const CSVListFormat::HeaderIndex& hdr,
        const std::vector<std::wstring>& headerCells);

    // True if the header carries the old "Use Variables" column, the sole
    // reliable fingerprint of a legacy MultiReplace list. Used to detect a
    // legacy list that was opened through the plain "CSV (Excel)" path.
    bool hasLegacyUseVariablesHeader(const std::vector<std::wstring>& headerCells);

    // Build an item from a name-based row using the resolved header.
    // Missing cells fall back to defaults; swap applies the legacy fix.
    // lastModified is read when the column is present.
    ReplaceItemData rowToItem(const CSVListFormat::HeaderIndex& hdr,
        const std::vector<std::wstring>& columns,
        bool swapRegexExtended);

    // Build an item from a legacy positional row (no header). Accepts
    // 8..10 columns: 8 = pre-comment, 9 = +Comments, 10 = +LastModified.
    // Throws std::exception on the wrong column count or bad integers,
    // mirroring the historical std::stoi-based behaviour; callers decide
    // whether to skip or abort.
    ReplaceItemData rowToItemPositional(const std::vector<std::wstring>& columns);

    // Entries of pasted text, at most limit. A header is optional: a first row naming the Find column maps the
    // columns by name, unless it is an entry as MR copies it; else rows of 8..10 cells are read by position.
    std::vector<ReplaceItemData> clipboardItems(const std::wstring& text, std::size_t limit = SIZE_MAX);

    // ---- Write: item -> CSV row ---------------------------------------

    // Serialize one item to a CSV row (no trailing newline). The dialect
    // selects cell encoding: Mr uses StringUtils::escapeQuoted (always
    // quoted, backslash-escaped); RFC4180 uses StringUtils::rfcQuote
    // (quoted only when needed, backslashes literal). delimiter is the
    // field separator. withLastModified adds the trailing LastModified
    // cell (file save) or omits it (clipboard).
    std::wstring itemToRow(const ReplaceItemData& item, bool withLastModified,
        CSVListFormat::Dialect dialect = CSVListFormat::Dialect::MR,
        wchar_t delimiter = L',');

}  // namespace ListCodec