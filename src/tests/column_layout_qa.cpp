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

// QA for ColumnLayout: what the column fields give, where the columns of a text are, the fields formulas read, and the
// change log. After random edits the lines brought up to date by the log are those of a text read anew.
// The document is a plain text that answers the messages of Scintilla ColumnLayout sends.
// Build: g++ -std=c++20 -Wall -Wextra -I.. column_layout_qa.cpp ../ColumnLayout.cpp ../Encoding.cpp -o column_layout_qa
//        (away from Windows encoding_utf8.cpp in place of ../Encoding.cpp)
#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <string>
#include <string_view>
#include <vector>

#include "../ColumnLayout.h"
#include "../CSVLine.h"
#include "../RunOptions.h"

namespace {

    int g_checks = 0;
    int g_fail = 0;

    void check(bool ok, const std::string& what)
    {
        ++g_checks;
        if (!ok) {
            ++g_fail;
            if (g_fail <= 30) std::printf("FAIL  %s\n", what.c_str());
        }
    }

    std::string shown(const std::string& text)
    {
        std::string out;
        for (char c : text) out += (c == '\r') ? "\\r" : (c == '\n') ? "\\n" : std::string(1, c);
        return out;
    }

    // ---- a text that answers like an editor ----
    struct Text {
        std::string bytes;
        int codepage = SC_CP_UTF8;

        // \r\n, \r and \n end a line, as in Scintilla
        std::vector<std::size_t> lineStarts() const
        {
            std::vector<std::size_t> starts{ 0 };
            for (std::size_t i = 0; i < bytes.size(); ++i) {
                if (bytes[i] == '\n' || (bytes[i] == '\r' && (i + 1 >= bytes.size() || bytes[i + 1] != '\n'))) starts.push_back(i + 1);
            }
            return starts;
        }
    };

    sptr_t answer(sptr_t pointer, unsigned int message, uptr_t wParam, sptr_t lParam)
    {
        const Text& text = *reinterpret_cast<const Text*>(pointer);
        const std::vector<std::size_t> starts = text.lineStarts();
        const auto end = [&](std::size_t line) { return line + 1 < starts.size() ? starts[line + 1] : text.bytes.size(); };
        switch (message) {
        case SCI_GETCODEPAGE: return text.codepage;
        case SCI_GETLENGTH: return static_cast<sptr_t>(text.bytes.size());
        case SCI_GETLINECOUNT: return static_cast<sptr_t>(starts.size());
        case SCI_LINELENGTH: return (wParam < starts.size()) ? static_cast<sptr_t>(end(wParam) - starts[wParam]) : 0;
        case SCI_POSITIONFROMLINE: return (wParam < starts.size()) ? static_cast<sptr_t>(starts[wParam]) : (wParam == starts.size()) ? static_cast<sptr_t>(text.bytes.size()) : -1;
        case SCI_LINEFROMPOSITION: return static_cast<sptr_t>(std::upper_bound(starts.begin(), starts.end(), static_cast<std::size_t>(wParam)) - starts.begin()) - 1;
        case SCI_GETLINE:
            if (wParam < starts.size()) std::memcpy(reinterpret_cast<char*>(lParam), text.bytes.data() + starts[wParam], end(wParam) - starts[wParam]);
            return 0;
        case SCI_GETTEXTRANGEFULL: {
            const Sci_TextRangeFull& range = *reinterpret_cast<const Sci_TextRangeFull*>(lParam);
            const std::size_t length = static_cast<std::size_t>(range.chrg.cpMax - range.chrg.cpMin);
            std::memcpy(range.lpstrText, text.bytes.data() + range.chrg.cpMin, length);
            range.lpstrText[length] = '\0';
            return static_cast<sptr_t>(length);
        }
        default:
            check(false, "message " + std::to_string(message) + " is not answered");
            return 0;
        }
    }

    const bool g_open = false;
    SciBinding bindingOf(Text& text) { return { answer, reinterpret_cast<sptr_t>(&text), nullptr, 0, &g_open }; }

    // One change as Scintilla reports it: after it has happened, with the lines it added or took away
    SCNotification change(Text& text, std::size_t position, std::size_t erased, const std::string& inserted)
    {
        const sptr_t before = static_cast<sptr_t>(text.lineStarts().size());
        text.bytes.replace(position, erased, inserted);
        SCNotification notification{};
        notification.position = static_cast<Sci_Position>(position);
        notification.length = static_cast<Sci_Position>(erased ? erased : inserted.size());
        notification.modificationType = erased ? SC_MOD_DELETETEXT : SC_MOD_INSERTTEXT;
        notification.linesAdded = static_cast<Sci_Position>(static_cast<sptr_t>(text.lineStarts().size()) - before);
        return notification;
    }

    std::vector<std::vector<sptr_t>> written(const ColumnLayout& layout)
    {
        std::vector<std::vector<sptr_t>> out;
        for (const LineInfo& line : layout.lines()) {
            out.push_back({ line.lineLength });
            for (const DelimiterPosition& delimiter : line.positions) out.back().push_back(delimiter.offsetInLine);
        }
        return out;
    }

    struct Rng {
        std::uint64_t state;
        std::size_t below(std::size_t n)
        {
            state = state * 6364136223846793005ull + 1442695040888963407ull;
            return n ? static_cast<std::size_t>((state >> 33) % n) : 0;
        }
    };

    std::string randomText(Rng& rng, const std::string& delimiter, std::size_t tokens)
    {
        static const char* const WORDS[] = { "a", "bc", "12", "", "x y", "\"", "\"q\"", "'" };
        static const char* const ENDS[] = { "\r\n", "\n", "\r\n", "\r" };
        std::string text;
        for (std::size_t i = 0; i < tokens; ++i) {
            const std::size_t what = rng.below(10);
            text += (what < 5) ? WORDS[rng.below(8)] : (what < 8) ? delimiter.c_str() : ENDS[rng.below(4)];
        }
        return text;
    }
}

int main()
{
    using InputError = ColumnLayout::InputError;

    // ---- the fields of the panel
    {
        Text text{ "a;b\n" };
        ColumnLayout layout;
        const auto input = [&](const wchar_t* columns, const wchar_t* delimiter, const wchar_t* quote) {
            return layout.setInput(bindingOf(text), ColumnInput{ columns, delimiter, quote });
        };
        check(input(L"3,1-2,3", L";", L"\"") == InputError::None, "a valid input");
        check(layout.settings().inputColumns == std::vector<int>({ 3, 1, 2 }), "columns once, in their typed order");
        check(layout.settings().columns == std::set<int>({ 1, 2, 3 }), "and in the order of the text");
        check(layout.settings().delimiterChanged && layout.settings().quoteCharChanged && layout.settings().columnChanged, "all of it is new");
        const ColumnDelimiterData before = layout.settings();
        check(input(L"", L";", L"") == InputError::Missing, "no columns");
        check(input(L",,", L";", L"") == InputError::Missing, "commas are no columns");
        check(input(L"1", L"", L"") == InputError::Missing, "no delimiter");
        check(input(L"1", L"\\n\\r", L"") == InputError::Missing, "a line break is no delimiter");
        check(input(L"0", L";", L"") == InputError::InvalidRange, "column 0");
        check(input(L"x", L"", L"xy") == InputError::Missing, "what is missing is said first");
        check(input(L"x", L";", L"xy") == InputError::InvalidRange, "then the columns");
        check(input(L"1", L";", L"x") == InputError::InvalidQuote, "then the quote");
        check(input(L"16385", L";", L"") == InputError::InvalidRange, "a column past the highest");
        check(layout.settings().inputColumns == before.inputColumns && layout.settings().extendedDelimiter == before.extendedDelimiter
            && layout.settings().delimiterChanged, "a refused input leaves the settings as they were");
        check(input(L",2,", L"\\t", L"'") == InputError::None && layout.settings().extendedDelimiter == "\t" && layout.settings().quoteChar == "'",
            "an escape and commas around the columns");
        check(input(L"2", L"\\t", L"'") == InputError::None && !layout.settings().delimiterChanged && !layout.settings().quoteCharChanged
            && !layout.settings().columnChanged, "the same again changes nothing");
        check(input(L"1", L"\u00E4", L"") == InputError::None && layout.settings().extendedDelimiter == "\xC3\xA4" && layout.settings().delimiterLength == 2,
            "a letter as delimiter in UTF-8");
    }

    // ---- where the columns are, what formulas read, and the log, on random texts with random edits
    std::uint64_t noticed = 0, edits = 0;
    for (std::uint64_t seed = 1; seed <= 3000; ++seed) {
        Rng rng{ seed * 7919 };
        const std::string delimiter = (seed % 3 == 0) ? "::" : ";";
        const std::string quote = (seed % 4 == 0) ? "" : (seed % 4 == 1) ? "'" : "\"";
        Text text{ randomText(rng, delimiter, 5 + rng.below(40)) };
        const SciBinding doc = bindingOf(text);
        ColumnLayout layout;
        const ColumnInput input{ L"1", std::wstring(delimiter.begin(), delimiter.end()), std::wstring(quote.begin(), quote.end()) };
        check(layout.setInput(doc, input) == InputError::None, "input of a random table");
        layout.readAll(doc);
        const std::string name = "text \"" + shown(text.bytes) + "\"";

        // every position: its line, its column, the field of the line by number and by the name in the first line
        const std::vector<std::size_t> starts = text.lineStarts();
        std::vector<std::vector<std::string>> fields;
        std::vector<std::vector<std::size_t>> delimiters;
        for (std::size_t line = 0; line < starts.size(); ++line) {
            std::string content = text.bytes.substr(starts[line], (line + 1 < starts.size() ? starts[line + 1] : text.bytes.size()) - starts[line]);
            std::vector<std::size_t> at;
            CSVLine::forEachDelimiter(content, delimiter, quote.empty() ? '\0' : quote[0], [&](std::size_t pos) { at.push_back(pos); });
            std::vector<std::string> row;
            std::size_t from = 0;
            for (std::size_t pos : at) { row.push_back(content.substr(from, pos - from)); from = pos + delimiter.size(); }
            std::string last = content.substr(from);
            while (!last.empty() && (last.back() == '\r' || last.back() == '\n')) last.pop_back();
            row.push_back(last);
            fields.push_back(row);
            delimiters.push_back(at);
        }
        check(layout.lines().size() == starts.size() && layout.fitsText(doc) && !layout.stale(), "as many lines as the " + name);
        for (std::size_t position = 0; position <= text.bytes.size(); ++position) {
            const std::size_t line = static_cast<std::size_t>(answer(doc.pointer, SCI_LINEFROMPOSITION, position, 0));
            std::size_t column = 1;
            for (std::size_t pos : delimiters[line]) if (position > starts[line] + pos) ++column;
            const ColumnInfo found = layout.columnAt(doc, static_cast<sptr_t>(position));
            check(found.startLine == static_cast<sptr_t>(line) && found.startColumnIndex == column && found.totalLines == static_cast<sptr_t>(starts.size()),
                "column at " + std::to_string(position) + " in " + name);
            const int wanted = 1 + static_cast<int>(rng.below(5));
            std::string value = "unchanged";
            const bool there = layout.readField(doc, static_cast<sptr_t>(position), wanted, value);
            check(there == (static_cast<std::size_t>(wanted) <= fields[line].size()) && value == (there ? fields[line][static_cast<std::size_t>(wanted) - 1] : "unchanged"),
                "field " + std::to_string(wanted) + " at " + std::to_string(position) + " in " + name);
            const std::string header = fields[0][rng.below(fields[0].size())];
            const std::size_t first = static_cast<std::size_t>(std::find(fields[0].begin(), fields[0].end(), header) - fields[0].begin());
            value.clear();
            const bool named = layout.readField(doc, static_cast<sptr_t>(position), header, value);
            check(named == (!header.empty() && first < fields[line].size()) && (!named || value == fields[line][first]),
                "field \"" + header + "\" at " + std::to_string(position) + " in " + name);
        }
        std::string none;
        check(!layout.readField(doc, -1, 1, none) && !layout.readField(doc, 0, 0, none) && !layout.readField(doc, 0, std::string(), none), "no position, no column, no name");

        // edits: the log keeps the lines up to date, or the lines no longer fit the text and are read anew
        for (int step = 0; step < 12; ++step) {
            const std::string was = shown(text.bytes);
            const std::size_t at = rng.below(text.bytes.size() + 1);
            const std::size_t erased = (rng.below(2) && at < text.bytes.size()) ? 1 + rng.below(std::min<std::size_t>(text.bytes.size() - at, 9)) : 0;
            const std::string inserted = erased ? std::string() : randomText(rng, delimiter, 1 + rng.below(4));
            if (!erased && inserted.empty()) continue;
            const SCNotification notification = change(text, at, erased, inserted);
            layout.noteChange(doc, notification);
            check(layout.applyChanges(doc, nullptr), "a change reaches the log");
            check(!layout.applyChanges(doc, nullptr), "and is worked in once");
            ++edits;
            ColumnLayout fresh;
            fresh.setInput(doc, input);
            fresh.readAll(doc);
            if (written(layout) == written(fresh)) continue;
            ++noticed;
            check(!layout.fitsText(doc), "lines that no longer fit are noticed: \"" + was + "\" at " + std::to_string(at)
                + (erased ? " erased " + std::to_string(erased) : " inserted \"" + shown(inserted) + "\""));
            layout.readAll(doc);
        }

        // a replacement: only its line is read again, or all of them if their number changed
        for (int step = 0; step < 4; ++step) {
            const std::size_t at = rng.below(text.bytes.size() + 1);
            const std::size_t line = static_cast<std::size_t>(answer(doc.pointer, SCI_LINEFROMPOSITION, at, 0));
            const std::vector<std::size_t> now = text.lineStarts();
            std::size_t end = (line + 1 < now.size()) ? now[line + 1] : text.bytes.size();
            while (end > at && (text.bytes[end - 1] == '\n' || text.bytes[end - 1] == '\r')) --end;
            text.bytes.replace(at, rng.below(end - at + 1), rng.below(3) ? "new" + delimiter : "x\ny");
            layout.updateAfterReplace(doc, static_cast<sptr_t>(at));
            ColumnLayout fresh;
            fresh.setInput(doc, input);
            fresh.readAll(doc);
            check(written(layout) == written(fresh), "after a replacement in " + shown(text.bytes));
            std::string kept, anew;
            const bool a = layout.readField(doc, static_cast<sptr_t>(at), 2, kept), b = fresh.readField(doc, static_cast<sptr_t>(at), 2, anew);
            check(a == b && kept == anew, "the field after a replacement in " + shown(text.bytes));
        }
    }

    // ---- what the log leaves out
    {
        Text text{ "a;b\nc;d\n" };
        const SciBinding doc = bindingOf(text);
        ColumnLayout layout;
        layout.setInput(doc, ColumnInput{ L"1", L";", L"" });
        layout.readAll(doc);
        {
            ColumnLayout::Unlogged pause(layout);
            const SCNotification notification = change(text, 0, 0, "x;");
            layout.noteChange(doc, notification);
        }
        check(!layout.applyChanges(doc, nullptr), "a change made meanwhile is not logged");
        const SCNotification notification = change(text, 0, 0, "\n");
        layout.noteChange(doc, notification);
        std::vector<sptr_t> colored;
        layout.applyChanges(doc, [&](sptr_t line) { colored.push_back(line); });
        check(colored == std::vector<sptr_t>({ 0, 1 }), "the new line and the one behind it get their colors");
        layout.markStale();
        check(layout.stale(), "marked");
        layout.readAll(doc);
        check(!layout.stale() && layout.lines().size() == 4, "read anew");
        layout.discard();
        check(layout.stale() && layout.lines().empty(), "discarded");
        layout.reset();
        check(!layout.stale() && layout.lines().empty(), "reset");
        layout.noteChange(doc, notification);
        check(!layout.applyChanges(doc, nullptr), "nothing is logged after a reset");
        layout.setLogging(true);
        layout.noteChange(doc, notification);
        colored.clear();
        check(layout.applyChanges(doc, [&](sptr_t line) { colored.push_back(line); }) && layout.lines().empty() && colored == std::vector<sptr_t>({ 0, 1 }),
            "lines that are not read are colored all the same");
    }

    std::printf("%d checks, %d failed; %llu edits, %llu of them noticed by the length of the text\n", g_checks, g_fail,
        static_cast<unsigned long long>(edits), static_cast<unsigned long long>(noticed));
    return g_fail ? 1 : 0;
}
