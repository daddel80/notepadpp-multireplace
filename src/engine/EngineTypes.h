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
// EngineTypes.h
// Shared data structures used across the formula engine boundary.
// These are intentionally engine-agnostic: every IFormulaEngine
// implementation receives FormulaVars and returns a FormulaResult,
// without exposing any Lua, ExprTk, or future engine specifics.

#pragma once

#include <string>
#include <vector>

namespace MultiReplaceEngine {

    // Identifies a concrete engine implementation. Persisted to INI as a
    // string (see engineTypeToString / engineTypeFromString) so future
    // additions don't shift magic numbers in user config files.
    enum class EngineType {
        Lua,
        ExprTk
    };

    // The rule's search mode, which decides how the host treats the
    // engine output afterwards: Extended resolves backslash escapes,
    // Regex the replacement syntax ($1, \1).
    enum class ReplaceMode {
        Normal,
        Extended,
        Regex
    };

    // Per-match input variables that every engine receives. Mirrors the
    // surface that user scripts see: numeric counters, file metadata, the
    // matched text, and any regex captures.
    //
    // Engines map these into their own variable space (Lua globals,
    // ExprTk symbol_table, ...) but the input format is shared.
    struct FormulaVars {
        // Counters (1-based, populated by the replace pipeline); lines and
        // positions in 64 bit, as a document can exceed 2 GB
        int CNT = 0;          // Replacement count across the whole run
        int LCNT = 0;         // Replacement count within the current line
        long long LINE = 0;   // 1-based line number of the current match
        long long LPOS = 0;   // Byte position within the line
        long long APOS = 0;   // Absolute byte position in the document
        int COL = 0;          // CSV column index (CSV mode), 0 otherwise
        std::size_t RULE = static_cast<std::size_t>(-1); // list rule index (per-rule history)

        // Match metadata
        std::string MATCH;   // The matched text (UTF-8)
        std::string FPATH;   // Full path of the document being processed
        std::string FNAME;   // Filename without path

        // Regex captures CAP1..CAPn, populated only when the rule uses
        // regex search. Index 0 corresponds to CAP1 (CAP0 is intentionally
        // omitted; users address captures starting at 1).
        std::vector<std::string> captures;
    };

    // Result handed back from any engine after evaluating a script.
    // Engines never throw across this boundary; failures are reported
    // via success=false plus errorMessage.
    struct FormulaResult {
        std::string output;
        bool        skip = false;
        bool        success = true;
        std::string errorMessage;
        bool        outputIsRegexSafe = false;
    };

    // String round-trip for INI persistence. Keeping these inline makes
    // the mapping obvious in one place.
    inline const wchar_t* engineTypeToString(EngineType t) {
        switch (t) {
        case EngineType::Lua:    return L"Lua";
        case EngineType::ExprTk: return L"ExprTk";
        }
        return L"Lua";
    }

    inline EngineType engineTypeFromString(const std::wstring& s) {
        if (s == L"ExprTk") return EngineType::ExprTk;
        return EngineType::Lua;  // Default for unknown / legacy entries
    }

} // namespace MultiReplaceEngine