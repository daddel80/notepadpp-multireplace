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
// ListCodec.cpp

#include "ListCodec.h"
#include "StringUtils.h"

#include <stdexcept>

namespace ListCodec {

    const std::wstring& headerLine() {
        static const std::wstring header =
            L"Selected,Find,Replace,WholeWord,MatchCase,FormulaSupport,Extended,Regex,Comments,LastModified";
        return header;
    }

    std::wstring headerLine(wchar_t delimiter) {
        if (delimiter == L',') return headerLine();
        std::wstring h = headerLine();
        for (wchar_t& c : h) {
            if (c == L',') c = delimiter;
        }
        return h;
    }

    bool hasLegacyUseVariablesHeader(const std::vector<std::wstring>& headerCells) {
        for (const auto& cell : headerCells) {
            if (CSVListFormat::normalizeName(cell) == L"usevariables") return true;
        }
        return false;
    }

    bool needsRegexExtendedSwap(const CSVListFormat::HeaderIndex& hdr,
        const std::vector<std::wstring>& headerCells) {
        const int rIdx = hdr.idx[static_cast<int>(CSVListFormat::Field::Regex)];
        const int eIdx = hdr.idx[static_cast<int>(CSVListFormat::Field::Extended)];
        if (rIdx < 0 || eIdx < 0 || rIdx >= eIdx) return false;
        return hasLegacyUseVariablesHeader(headerCells);
    }

    ReplaceItemData rowToItem(const CSVListFormat::HeaderIndex& hdr,
        const std::vector<std::wstring>& columns,
        bool swapRegexExtended) {
        ReplaceItemData item;
        item.isEnabled = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::Selected, false);
        item.findText = CSVListFormat::cellAt(hdr, columns, CSVListFormat::Field::Find, L"");
        item.replaceText = CSVListFormat::cellAt(hdr, columns, CSVListFormat::Field::Replace, L"");
        item.wholeWord = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::WholeWord, false);
        item.matchCase = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::MatchCase, false);
        item.formulaSupport = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::FormulaSupport, false);
        item.extended = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::Extended, false);
        item.regex = CSVListFormat::cellAtBool(hdr, columns, CSVListFormat::Field::Regex, false);
        if (swapRegexExtended) std::swap(item.extended, item.regex);
        item.comments = CSVListFormat::cellAt(hdr, columns, CSVListFormat::Field::Comments, L"");
        item.lastModified = CSVListFormat::cellAt(hdr, columns, CSVListFormat::Field::LastModified, L"");
        return item;
    }

    ReplaceItemData rowToItemPositional(const std::vector<std::wstring>& columns) {
        if (columns.size() < 8 || columns.size() > 10) {
            throw std::out_of_range("positional CSV row: expected 8..10 columns");
        }
        ReplaceItemData item;
        item.isEnabled = std::stoi(columns[0]) != 0;
        item.findText = columns[1];
        item.replaceText = columns[2];
        item.wholeWord = std::stoi(columns[3]) != 0;
        item.matchCase = std::stoi(columns[4]) != 0;
        item.formulaSupport = std::stoi(columns[5]) != 0;
        item.extended = std::stoi(columns[6]) != 0;
        item.regex = std::stoi(columns[7]) != 0;
        item.comments = (columns.size() >= 9) ? columns[8] : L"";
        item.lastModified = (columns.size() >= 10) ? columns[9] : L"";
        return item;
    }

    namespace {
        // A row as MR copies an entry: 8..10 cells, numbers in the flag cells
        bool isEntryRow(const std::vector<std::wstring>& cells) {
            try {
                rowToItemPositional(cells);
                return true;
            }
            catch (const std::exception&) {
                return false;
            }
        }
    }

    std::vector<ReplaceItemData> clipboardItems(const std::wstring& text, std::size_t limit) {
        std::vector<ReplaceItemData> items;
        const std::vector<std::vector<std::wstring>> records = CSVListFormat::readRecords(text);
        if (records.empty()) return items;

        // A copied entry with "find" as one of its texts names the Find column too, but stays an entry
        const CSVListFormat::HeaderIndex hdr = CSVListFormat::buildIndex(records.front());
        const bool nameBased = hdr.looksLikeNames && hdr.hasFind && !isEntryRow(records.front());
        // Lists before V5 had Regex before Extended
        const bool swapRegexExtended = nameBased && needsRegexExtendedSwap(hdr, records.front());

        for (std::size_t r = nameBased ? 1 : 0; r < records.size() && items.size() < limit; ++r) {
            const std::vector<std::wstring>& columns = records[r];
            if (columns.size() == 1 && columns[0].empty()) continue;  // a blank line
            try {
                if (nameBased) items.push_back(rowToItem(hdr, columns, swapRegexExtended));
                else if (columns.size() >= 8 && columns.size() <= 10) items.push_back(rowToItemPositional(columns));
            }
            catch (const std::exception&) {
                // a flag cell that is no number: the row is skipped
            }
        }
        return items;
    }

    std::wstring itemToRow(const ReplaceItemData& item, bool withLastModified,
        CSVListFormat::Dialect dialect, wchar_t delimiter) {
        // Text cells switch encoder by dialect; the 0/1 flag cells are the
        // same in both and never need quoting. For the plain dialect the
        // internal CRLF is first lowered to the Excel convention (real \n
        // for CRLF, literal "\n" for a foreign lone LF), then quoted.
        auto enc = [dialect, delimiter](const std::wstring& v) {
            return dialect == CSVListFormat::Dialect::RFC4180
                ? StringUtils::rfcQuote(StringUtils::newlinesForPlainCSV(v), delimiter)
                : StringUtils::escapeQuoted(v);
            };
        const std::wstring d(1, delimiter);
        std::wstring row =
            std::to_wstring(item.isEnabled) + d +
            enc(item.findText) + d +
            enc(item.replaceText) + d +
            std::to_wstring(item.wholeWord) + d +
            std::to_wstring(item.matchCase) + d +
            std::to_wstring(item.formulaSupport) + d +
            std::to_wstring(item.extended) + d +
            std::to_wstring(item.regex) + d +
            enc(item.comments);
        if (withLastModified) {
            row += d + enc(item.lastModified);
        }
        return row;
    }

}  // namespace ListCodec