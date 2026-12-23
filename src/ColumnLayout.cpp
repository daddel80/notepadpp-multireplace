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

#include "ColumnLayout.h"

#include "CSVLine.h"
#include "Encoding.h"
#include "ExtendedEscapes.h"
#include "NumberRanges.h"
#include "RunOptions.h"

#include <cstdlib>
#include <sstream>
#include <string_view>
#include <utility>

namespace {

    // Typed text in the codepage of the document, 0 for ANSI
    std::string toDocument(const SciBinding& doc, const std::wstring& text)
    {
        return Encoding::wstringToBytes(text, static_cast<unsigned int>(doc.send(SCI_GETCODEPAGE)));
    }
}

ColumnLayout::InputError ColumnLayout::setInput(const SciBinding& doc, const ColumnInput& input)
{
    std::wstring columnDataString = input.columns;
    std::wstring delimiterData = input.delimiter;
    const std::wstring& quoteCharString = input.quoteChar;

    // Remove invalid delimiter characters (\n, \r)
    std::vector<std::wstring> stringsToRemove = { L"\\n", L"\\r" };
    for (const auto& strToRemove : stringsToRemove) {
        std::wstring::size_type pos = 0;
        while ((pos = delimiterData.find(strToRemove, pos)) != std::wstring::npos) {
            delimiterData.erase(pos, strToRemove.length());
        }
    }

    // Convert delimiter and quote character to the codepage of the document
    std::string extendedDelimiter = toDocument(doc, ExtendedEscapes::expand(delimiterData));
    std::string quoteCharConverted = toDocument(doc, quoteCharString);

    // Check for changes BEFORE modifying existing values
    // Cannot be used in LUA as it is Scintilla encoded and not UTF8
    bool delimiterChanged = (_settings.extendedDelimiter != extendedDelimiter);
    bool quoteCharChanged = (_settings.quoteChar != quoteCharConverted);

    // Trim leading and trailing commas from column data
    columnDataString.erase(0, columnDataString.find_first_not_of(L','));
    columnDataString.erase(columnDataString.find_last_not_of(L',') + 1);

    // Ensure that columnDataString and delimiter are not empty
    if (columnDataString.empty() || delimiterData.empty()) return InputError::Missing;

    std::vector<NumberRanges::Range> columnRanges;
    if (!NumberRanges::parse(columnDataString, ColumnDelimiterData::MAX_COLUMN, columnRanges) || columnRanges.empty())
        return InputError::InvalidRange;
    std::vector<int> parsedColumns = NumberRanges::expand(columnRanges);

    // Convert parsedColumns to set for uniqueness
    std::set<int> uniqueColumns(parsedColumns.begin(), parsedColumns.end());

    // Validate delimiter
    if (extendedDelimiter.empty()) return InputError::EmptyDelimiter;

    // Validate quote character
    if (!quoteCharString.empty() && (quoteCharString.length() != 1 ||
        !(quoteCharString[0] == L'"' || quoteCharString[0] == L'\''))) {
        return InputError::InvalidQuote;
    }

    // Check if columns have changed BEFORE updating stored data
    bool columnChanged = (_settings.columns != uniqueColumns);

    _settings.delimiterChanged = delimiterChanged;
    _settings.quoteCharChanged = quoteCharChanged;
    _settings.columnChanged = columnChanged;

    _settings.inputColumns = std::move(parsedColumns);
    _settings.columns = std::move(uniqueColumns);
    _settings.extendedDelimiter = std::move(extendedDelimiter);
    _settings.delimiterLength = _settings.extendedDelimiter.length();
    _settings.quoteChar = std::move(quoteCharConverted);

    return InputError::None;
}

void ColumnLayout::readAll(const SciBinding& doc)
{
    _lines.clear();
    dropFields();

    _textModified = false;
    _stale = false;
    _log.clear();
    _logging = true;

    const sptr_t totalLines = doc.send(SCI_GETLINECOUNT);

    _lines.reserve(static_cast<std::size_t>(totalLines));

    // Find and store delimiter positions for each line
    for (sptr_t line = 0; line < totalLines; ++line) {
        storeLine(doc, line);
    }

    _lineBuffer.shrink_to_fit();
    _log.clear();
}

// The delimiters of one line, read from its own text
LineInfo ColumnLayout::readLine(const SciBinding& doc, sptr_t line)
{
    LineInfo lineInfo;

    // Pre-reserve from the first line's column count (fewer reallocations for uniform CSVs)
    if (!_lines.empty() && !_lines[0].positions.empty()) {
        lineInfo.positions.reserve(_lines[0].positions.size());
    }

    // Get line length
    const sptr_t lineLength = doc.send(SCI_LINELENGTH, static_cast<uptr_t>(line));
    lineInfo.lineLength = lineLength;

    // Ensure buffer is large enough
    if (_lineBuffer.size() < static_cast<std::size_t>(lineLength + 1))
        _lineBuffer.resize(static_cast<std::size_t>(lineLength + 1));

    // Read line into buffer and create a string view
    doc.send(SCI_GETLINE, static_cast<uptr_t>(line), reinterpret_cast<sptr_t>(_lineBuffer.data()));
    std::string_view lineContent(_lineBuffer.data(), static_cast<std::size_t>(lineLength));

    // Delimiters outside quotes, the rule Flow Tabs follow as well
    const char quote = _settings.quoteChar.empty() ? '\0' : _settings.quoteChar[0];
    CSVLine::forEachDelimiter(lineContent, _settings.extendedDelimiter, quote, [&](std::size_t pos) {
        lineInfo.positions.push_back({ static_cast<sptr_t>(pos) });
    });
    return lineInfo;
}

void ColumnLayout::storeLine(const SciBinding& doc, sptr_t line)
{
    LineInfo lineInfo = readLine(doc, line);

    const std::size_t index = static_cast<std::size_t>(line);
    if (index >= _lines.size()) _lines.resize(index + 1);
    _lines[index] = std::move(lineInfo);
}

// Keep the lines in sync after a replace so CSV-mode
// searches don't loop on stale column boundaries.
void ColumnLayout::updateAfterReplace(const SciBinding& doc, sptr_t position)
{
    if (_lines.empty()) return;
    if (!_settings.isValid()) return;

    // Line count changed (newline added/removed, or replace spanned a
    // line boundary) -> full rebuild, which also drops the numcol/txtcol caches.
    const std::size_t lineCount = static_cast<std::size_t>(doc.send(SCI_GETLINECOUNT));
    if (lineCount != _lines.size()) {
        readAll(doc);
        return;
    }

    const sptr_t modifiedLine = doc.send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(position));
    storeLine(doc, modifiedLine);
    // The just-modified line could be the one we cached; drop it so
    // the next numcol/txtcol call re-extracts from the updated bytes.
    _fieldsLine = -1;
    // If the header line itself was modified, the name->index map is
    // stale too; force a rebuild on the next by-name lookup.
    if (modifiedLine == 0) {
        _header.clear();
        _headerRead = false;
    }
}

bool ColumnLayout::fitsText(const SciBinding& doc) const
{
    if (_lines.empty()) return true;
    if (static_cast<sptr_t>(_lines.size()) != doc.send(SCI_GETLINECOUNT)) return false;
    sptr_t length = 0;
    for (const LineInfo& line : _lines) length += line.lineLength;
    return length == doc.send(SCI_GETLENGTH);
}

ColumnInfo ColumnLayout::columnAt(const SciBinding& doc, sptr_t position) const
{
    if (_settings.columns.empty() ||
        _settings.extendedDelimiter.empty() ||
        _lines.empty())
    {
        return { 0, 0, 0 };
    }

    // Determine how many lines are in Scintilla
    const sptr_t totalLines = doc.send(SCI_GETLINECOUNT);

    // Determine which line in Scintilla corresponds to position
    const sptr_t startLine = doc.send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(position));
    std::size_t startColumnIndex = 1;

    // Check if the line index is valid in _lines
    const sptr_t listSize = static_cast<sptr_t>(_lines.size());
    if (startLine < totalLines && startLine < listSize) {
        const auto& linePositions = _lines[static_cast<std::size_t>(startLine)].positions;

        // Calculate absolute start of this line
        const sptr_t lineStartPos = doc.send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(startLine));

        std::size_t i = 0;
        for (; i < linePositions.size(); ++i) {
            // Absolute position of the i-th delimiter
            const sptr_t delimAbsPos = lineStartPos + linePositions[i].offsetInLine;

            // If the caret is before or exactly on this delimiter, we've found our column
            if (position <= delimAbsPos) {
                startColumnIndex = i + 1; // 1-based column
                break;
            }
        }

        // If we did not break, the caret is beyond the last delimiter => last column
        if (i == linePositions.size()) {
            startColumnIndex = linePositions.size() + 1;
        }
    }

    return { totalLines, startLine, startColumnIndex };
}

bool ColumnLayout::readField(const SciBinding& doc, sptr_t position, int column, std::string& out) const
{
    if (column < 1) return false;
    if (!_settings.isValid()) return false;
    if (_lines.empty()) return false;
    if (position < 0) return false;

    const sptr_t line = doc.send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(position));

    if (line != _fieldsLine) {
        if (!readFields(doc, line, _fields)) {
            _fieldsLine = -1;
            return false;
        }
        _fieldsLine = line;
    }

    const std::size_t index = static_cast<std::size_t>(column - 1);
    if (index >= _fields.size()) return false;

    out = _fields[index];
    return true;
}

bool ColumnLayout::readField(const SciBinding& doc, sptr_t position, const std::string& headerName, std::string& out) const
{
    if (headerName.empty()) return false;
    if (!_settings.isValid()) return false;
    if (_lines.empty()) return false;
    if (position < 0) return false;

    if (!readHeader(doc)) return false;

    const auto it = _header.find(headerName);
    if (it == _header.end()) return false;

    return readField(doc, position, it->second, out);
}

// Raw byte ranges between delimiters for a line (no quote handling), from _lines
bool ColumnLayout::readFields(const SciBinding& doc, sptr_t line, std::vector<std::string>& out) const
{
    out.clear();

    if (line < 0 || line >= static_cast<sptr_t>(_lines.size()))
        return false;

    const auto& lineInfo = _lines[static_cast<std::size_t>(line)];
    const sptr_t lineStartPos = doc.send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(line));
    const sptr_t lineEndPos = lineStartPos + lineInfo.lineLength;
    const std::size_t lineLen = static_cast<std::size_t>(lineInfo.lineLength);
    const std::size_t delimLen = _settings.delimiterLength;

    // Reuse a single line-bytes buffer across calls. Capacity grows
    // monotonically with the largest line seen; subsequent calls on
    // shorter lines reuse the existing allocation.
    if (_fieldBuffer.size() < lineLen + 1)
        _fieldBuffer.resize(lineLen + 1);
    char* const buf = _fieldBuffer.data();
    {
        Sci_TextRangeFull tr;
        tr.chrg.cpMin = lineStartPos;
        tr.chrg.cpMax = lineEndPos;
        tr.lpstrText = buf;
        doc.send(SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&tr));
    }

    const std::size_t numCols = lineInfo.positions.size() + 1;
    out.reserve(numCols);

    std::size_t fieldStart = 0;
    for (std::size_t i = 0; i < lineInfo.positions.size(); ++i) {
        const std::size_t fieldEnd = static_cast<std::size_t>(lineInfo.positions[i].offsetInLine);
        out.emplace_back(buf + fieldStart, fieldEnd - fieldStart);
        fieldStart = fieldEnd + delimLen;
    }
    // Last field: from past the last delimiter to end of line, with any
    // trailing CR/LF stripped.
    std::size_t fieldEnd = lineLen;
    while (fieldEnd > fieldStart
        && (buf[fieldEnd - 1] == '\n' || buf[fieldEnd - 1] == '\r'))
    {
        --fieldEnd;
    }
    out.emplace_back(buf + fieldStart,
        fieldEnd > fieldStart ? fieldEnd - fieldStart : 0);

    return true;
}

bool ColumnLayout::readHeader(const SciBinding& doc) const
{
    if (_headerRead) return !_header.empty();

    std::vector<std::string> headerCells;
    const bool ok = readFields(doc, 0, headerCells);
    _headerRead = true;  // cache outcome either way
    if (!ok) return false;

    for (std::size_t i = 0; i < headerCells.size(); ++i) {
        // First-wins on duplicate header names (Pandas-style).
        _header.emplace(headerCells[i], static_cast<int>(i + 1));
    }
    return !_header.empty();
}

void ColumnLayout::dropFields() const
{
    _fieldsLine = -1;
    _fields.clear();
    _header.clear();
    _headerRead = false;
}

void ColumnLayout::noteChange(const SciBinding& view, const SCNotification& change)
{
    _textModified = true;
    if (!_logging) {
        return;
    }

    const Sci_Position cursorPosition = change.position;
    const Sci_Position addedLines = change.linesAdded;
    const Sci_Position notifyLength = change.length;

    const Sci_Position lineNumber = view.send(SCI_LINEFROMPOSITION, static_cast<uptr_t>(cursorPosition));
    if (change.modificationType & SC_MOD_INSERTTEXT) {
        if (addedLines != 0) {
            _log.push_back({ ChangeType::Modify, lineNumber });
            const Sci_Position lineStart = view.send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(lineNumber));
            LogEntry insertEntry;
            insertEntry.changeType = ChangeType::Insert;
            insertEntry.lineNumber = (cursorPosition == lineStart) ? lineNumber : lineNumber + 1;
            insertEntry.blockSize = static_cast<Sci_Position>(std::abs(addedLines));
            _log.push_back(insertEntry);
        }
        else {
            // Check if the last entry is a Modify on the same line
            if (_log.empty() || _log.back().changeType != ChangeType::Modify || _log.back().lineNumber != lineNumber) {
                _log.push_back({ ChangeType::Modify, lineNumber });
            }
        }
    }
    else if (change.modificationType & SC_MOD_DELETETEXT) {
        if (addedLines != 0) {
            // Special handling for deletions at position 0
            if (cursorPosition == 0 && notifyLength == 0) {
                _log.push_back({ ChangeType::Delete, 0 });
                return;
            }

            // Determine where deletion actually occurred
            const Sci_Position lineStart = view.send(SCI_POSITIONFROMLINE, static_cast<uptr_t>(lineNumber));
            const Sci_Position deletePos = (cursorPosition == lineStart) ? lineNumber : lineNumber + 1;

            _log.push_back({ ChangeType::Modify, lineNumber });

            LogEntry deleteEntry;
            deleteEntry.changeType = ChangeType::Delete;
            deleteEntry.lineNumber = deletePos;
            deleteEntry.blockSize = static_cast<Sci_Position>(std::abs(addedLines));
            _log.push_back(deleteEntry);
        }
        else {
            // Check if the last entry is a Modify on the same line
            if (_log.empty() || _log.back().changeType != ChangeType::Modify || _log.back().lineNumber != lineNumber) {
                _log.push_back({ ChangeType::Modify, lineNumber });
            }
        }
    }
}

bool ColumnLayout::applyChanges(const SciBinding& doc, const std::function<void(sptr_t line)>& colorLine)
{
    if (!_textModified || _log.empty()) {
        return false;
    }

    // Back in a document whose column data is not read again yet, lines are colored from their own text
    const bool columnData = !_lines.empty();
    const sptr_t docLineCount = doc.send(SCI_GETLINECOUNT);
    auto color = [&](Sci_Position line) {
        if (colorLine && line >= 0 && line < docLineCount
            && (!columnData || static_cast<std::size_t>(line) < _lines.size())) {
            colorLine(line);
        }
    };

    std::vector<LogEntry> modifyLogEntries;
    modifyLogEntries.reserve(_log.size());

    // Loop through the log entries in chronological order
    for (auto& logEntry : _log) {
        switch (logEntry.changeType) {
        case ChangeType::Insert:
        {
            Sci_Position insertPos = logEntry.lineNumber;
            Sci_Position blockCount = logEntry.blockSize;

            // Shift existing modifies if needed
            for (auto& m : modifyLogEntries) {
                if (m.lineNumber >= insertPos) {
                    m.lineNumber += blockCount;
                }
            }

            if (columnData) {
                // Insert new lines
                updateLines(doc, static_cast<std::size_t>(insertPos), static_cast<std::size_t>(blockCount), ChangeType::Insert);

                // Immediately parse them so they're recognized
                updateLines(doc, static_cast<std::size_t>(insertPos), static_cast<std::size_t>(blockCount), ChangeType::Modify);
            }

            // Optionally highlight all new lines
            for (Sci_Position offset = 0; offset < blockCount; ++offset) {
                color(insertPos + offset);
            }
            break;
        }

        case ChangeType::Delete:
        {
            Sci_Position deletePos = logEntry.lineNumber;
            Sci_Position blockCount = logEntry.blockSize;

            // remove modifies in [deletePos..deletePos+blockCount)
            for (auto& m : modifyLogEntries) {
                if (m.lineNumber >= deletePos && m.lineNumber < (deletePos + blockCount)) {
                    m.lineNumber = -1; // Mark for removal
                }
                else if (m.lineNumber >= (deletePos + blockCount)) {
                    m.lineNumber -= blockCount;
                }
            }

            if (columnData) {
                updateLines(doc, static_cast<std::size_t>(deletePos), static_cast<std::size_t>(blockCount), ChangeType::Delete);
            }

            // Re-parse ONLY the merged line at deletePos
            if (columnData && deletePos < static_cast<Sci_Position>(_lines.size())) {
                storeLine(doc, deletePos);
            }
            color(deletePos);
            break;
        }

        case ChangeType::Modify:
        {
            modifyLogEntries.push_back(logEntry);
            break;
        }

        default:
            break;
        }
    }

    // Apply the saved "Modify" entries
    for (const auto& m : modifyLogEntries)
    {
        if (m.lineNumber == -1) {
            continue; // skip removed lines
        }

        if (columnData && static_cast<std::size_t>(m.lineNumber) < _lines.size()) {
            updateLines(doc, static_cast<std::size_t>(m.lineNumber), 1, ChangeType::Modify);
        }
        color(m.lineNumber);
    }

    _log.clear();
    _textModified = false;
    return true;
}

void ColumnLayout::updateLines(const SciBinding& doc, std::size_t lineNumber, std::size_t blockCount, ChangeType changeType)
{
    // Return early if the line number is invalid
    if (lineNumber > _lines.size()) {
        return;
    }

    switch (changeType) {
    case ChangeType::Insert:
        // New lines have no content initially
        _lines.insert(_lines.begin() + static_cast<std::ptrdiff_t>(lineNumber), blockCount, LineInfo());
        break;

    case ChangeType::Delete:
    {
        // Remove the specified number of lines if they exist
        std::size_t endPos = lineNumber + blockCount;
        if (endPos > _lines.size()) {
            endPos = _lines.size();
        }

        if (lineNumber < _lines.size()) {
            _lines.erase(_lines.begin() + static_cast<std::ptrdiff_t>(lineNumber), _lines.begin() + static_cast<std::ptrdiff_t>(endPos));
        }
    }
    break;

    case ChangeType::Modify:
    {
        // Reanalyze multiple lines if they exist
        std::size_t endPos = lineNumber + blockCount;
        if (endPos > _lines.size()) {
            endPos = _lines.size();
        }

        for (std::size_t i = lineNumber; i < endPos; ++i) {
            storeLine(doc, static_cast<sptr_t>(i));
        }
    }
    break;

    default:
        break;
    }
}

std::string ColumnLayout::logText() const
{
    std::ostringstream oss;
    oss << "logChanges.size() = " << _log.size() << "\n\n";

    int idx = 0;
    for (const auto& entry : _log) {
        oss << "[" << idx++ << "] ";
        switch (entry.changeType) {
        case ChangeType::Insert:
            oss << "INSERT line=" << entry.lineNumber << " blockSize=" << entry.blockSize;
            break;
        case ChangeType::Modify:
            oss << "MODIFY line=" << entry.lineNumber;
            break;
        case ChangeType::Delete:
            oss << "DELETE line=" << entry.lineNumber << " blockSize=" << entry.blockSize;
            break;
        }
        oss << "\n";
    }
    return oss.str();
}

void ColumnLayout::reset()
{
    _lines.clear();
    dropFields();
    _log.clear();
    _logging = false;
    _textModified = false;
    _stale = false;
}
