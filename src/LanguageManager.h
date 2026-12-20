// This file is part of the MultiReplace plugin for Notepad++.
// Copyright (C) 2023 Thomas Knoefel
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
// --------------------------------------------------------------
//  LanguageManager  (singleton)
//  • Detects active UI language via nativeLang.xml
//  • Loads the matching section from languages.ini
//  • Supplies translated strings with placeholder replacement
// --------------------------------------------------------------

#include "INIFileCache.h"
#include <string>
#include <vector>
#include <unordered_map>
#include <windows.h>

class LanguageManager
{
public:
    // --- Singleton --------------------------------------------------------
    static LanguageManager& instance();

    // --- Loading ----------------------------------------------------------
    bool load(const std::wstring& pluginDir, const std::wstring& nativeLangXML);
    bool loadFromINI(const std::wstring& iniFile, const std::wstring& languageCode);

    // --- Strings ----------------------------------------------------------
    // Returns a copy - caller owns the string
    std::wstring get(const std::wstring& id,
        const std::vector<std::wstring>& repl = {}) const;

    // The language or the English defaults have a text for id
    bool has(const std::wstring& id) const;

    // Returns cached pointer (LPCWSTR) - stable for lifetime of LanguageManager
    // Use for APIs that accept const wchar_t* (e.g., MessageBox, SetWindowText)
    LPCWSTR getLPCW(const std::wstring& id,
        const std::vector<std::wstring>& repl = {}) const;

    // Returns non-const pointer (LPWSTR) for legacy Win32 APIs that require it
    // (e.g., LVCOLUMN.pszText, TOOLINFO.lpszText)
    // Safe: backed by same cache as getLPCW - pointer is stable
    LPWSTR getW(const std::wstring& id,
        const std::vector<std::wstring>& repl = {}) const;

    const INIFileCache& ini() const { return _cache; }

private:
    LanguageManager() = default;
    ~LanguageManager() = default;
    LanguageManager(const LanguageManager&) = delete;
    LanguageManager& operator=(const LanguageManager&) = delete;

    static std::wstring detectLanguage(const std::wstring& nativeLangXMLPath);
    void invalidateCaches();

    INIFileCache _cache;                                      // languages.ini
    std::unordered_map<std::wstring, std::wstring> _table;    // id -> text
};