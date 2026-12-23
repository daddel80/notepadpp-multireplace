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

#include "SciBinding.h"

#include <cstddef>
#include <functional>
#include <set>
#include <string>
#include <unordered_map>
#include <utility>
#include <vector>

struct ColumnInput;

// The columns the user picked, delimiter and quote in the codepage of the document
struct ColumnDelimiterData {
    static constexpr int MAX_COLUMN = 16384; // highest column a column list may name, as in spreadsheets
    std::vector<int> inputColumns; // original order of the columns
    std::set<int> columns;
    std::string extendedDelimiter;
    std::string quoteChar;
    std::size_t delimiterLength = 0;
    bool delimiterChanged = false;
    bool quoteCharChanged = false;
    bool columnChanged = false;

    bool isValid() const {
        bool isQuoteCharValid = quoteChar.empty() ||
            (quoteChar.length() == 1 && (quoteChar[0] == '"' || quoteChar[0] == '\''));
        return !columns.empty() && !extendedDelimiter.empty() && isQuoteCharValid;
    }
};

struct DelimiterPosition {
    sptr_t offsetInLine = 0;  // where the delimiter is within this line
};

struct LineInfo {
    std::vector<DelimiterPosition> positions;
    sptr_t lineLength = 0; // how many chars total in this line
};

struct ColumnInfo {
    sptr_t totalLines;
    sptr_t startLine;
    std::size_t startColumnIndex;
};

// The columns of one document: the settings, where the delimiters stand in each line, and a log of the changes that
// keeps them up to date. It knows the text only through the binding a call brings along and shows nothing itself.
class ColumnLayout {
public:
    // Why typed column data was refused; the settings then stay as they were
    enum class InputError { None, Missing, InvalidRange, EmptyDelimiter, InvalidQuote };
    InputError setInput(const SciBinding& doc, const ColumnInput& input);

    const ColumnDelimiterData& settings() const { return _settings; }
    void setSettings(ColumnDelimiterData settings) { _settings = std::move(settings); }

    // The lines read so far; empty while the document is not read
    const std::vector<LineInfo>& lines() const { return _lines; }
    void readAll(const SciBinding& doc);
    LineInfo readLine(const SciBinding& doc, sptr_t line);
    void updateAfterReplace(const SciBinding& doc, sptr_t position);
    bool fitsText(const SciBinding& doc) const;             // still as many lines, as long in total

    ColumnInfo columnAt(const SciBinding& doc, sptr_t position) const;
    // A field of the line at position, as formulas read it: by 1-based column, or by the name the first line gives it
    bool readField(const SciBinding& doc, sptr_t position, int column, std::string& out) const;
    bool readField(const SciBinding& doc, sptr_t position, const std::string& headerName, std::string& out) const;

    // ---- changes Scintilla reports go into the log, applyChanges brings the lines up to date ----
    void noteChange(const SciBinding& view, const SCNotification& change);
    // colorLine gets each line whose colors no longer fit, also while the document is not read.
    // False if the log was empty
    bool applyChanges(const SciBinding& doc, const std::function<void(sptr_t line)>& colorLine);
    void setLogging(bool on) { _logging = on; }

    std::string logText() const;                            // for the debugging aid in the panel

    // Changes made while one of these is alive stay out of the log: who makes them reads the lines anew
    class Unlogged {
        ColumnLayout& _layout;
        bool _previous;
    public:
        explicit Unlogged(ColumnLayout& layout) : _layout(layout), _previous(layout._logging) { _layout._logging = false; }
        ~Unlogged() { _layout._logging = _previous; }
        Unlogged(const Unlogged&) = delete;
        Unlogged& operator=(const Unlogged&) = delete;
    };

    // The text changed past the log, or the lines are those of another document: the next column command reads anew
    bool stale() const { return _stale; }
    void markStale() { _stale = true; }
    void reset();                                           // nothing read, nothing logged
    void discard() { reset(); markStale(); }                // after a run over other documents

private:
    enum class ChangeType { Insert, Delete, Modify };
    struct LogEntry {
        ChangeType changeType = ChangeType::Modify;
        Sci_Position lineNumber = 0;
        Sci_Position blockSize = 1;
    };

    void storeLine(const SciBinding& doc, sptr_t line);
    void updateLines(const SciBinding& doc, std::size_t lineNumber, std::size_t blockCount, ChangeType changeType);
    bool readFields(const SciBinding& doc, sptr_t line, std::vector<std::string>& out) const;
    bool readHeader(const SciBinding& doc) const;
    void dropFields() const;

    ColumnDelimiterData _settings;
    std::vector<LineInfo> _lines;
    std::vector<char> _lineBuffer; // reusable buffer for readLine()

    // Per-match cache for numcol/txtcol. Lazily filled per match, refilled on line change. Cleared on document
    // switch and full delimiter rebuild; the per-line path drops just _fieldsLine to re-extract that line.
    mutable sptr_t _fieldsLine = -1;
    mutable std::vector<std::string> _fields;
    mutable std::vector<char> _fieldBuffer; // reusable line-bytes buffer for readFields()
    // Header-name to 1-based column index, built lazily from line 0. Same lifetime as _lines.
    mutable std::unordered_map<std::string, int> _header;
    mutable bool _headerRead = false;

    std::vector<LogEntry> _log;
    bool _logging = true;
    bool _textModified = true;
    bool _stale = false;
};
