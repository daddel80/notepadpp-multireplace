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
//  ConfigManager  (singleton)
//  • Handles user-configurable settings stored in MultiReplace.ini
//  • Uses INIFileCache for parsing / writing
//  • Differentiates between string values (escaped) and numeric values (raw)
// --------------------------------------------------------------

#include "INIFileCache.h"

#include <string>
#include <set>
#include <windows.h>    // BYTE

class ConfigManager
{
public:
    static ConfigManager& instance();

    // ---------------------------------------------------------------------
    // Load / Save
    // ---------------------------------------------------------------------
    bool load(const std::wstring& iniFile);
    void forceReload(const std::wstring& iniFile);
    bool save(const std::wstring& iniFile) const;
    bool isLoaded() const { return _isLoaded; }

    // ---------------------------------------------------------------------
    // Typed getters
    // ---------------------------------------------------------------------
    std::wstring readString(const std::wstring& sec,
        const std::wstring& key,
        const std::wstring& def = L"") const
    {
        return _cache.readString(sec, key, def);
    }

    bool   readBool(const std::wstring& s, const std::wstring& k, bool   d = false) const
    {
        return _cache.readBool(s, k, d);
    }
    int    readInt(const std::wstring& s, const std::wstring& k, int    d = 0)     const
    {
        return _cache.readInt(s, k, d);
    }
    float  readFloat(const std::wstring& s, const std::wstring& k, float  d = 0.f)   const
    {
        return _cache.readFloat(s, k, d);
    }
    BYTE   readByte(const std::wstring& s, const std::wstring& k, BYTE   d = 0)     const
    {
        return _cache.readByte(s, k, d);
    }
    size_t readSizeT(const std::wstring& s, const std::wstring& k, size_t d = 0)     const
    {
        return _cache.readSizeT(s, k, d);
    }

    // ---------------------------------------------------------------------
    // Typed setters (symmetric to getters)
    // - writeString: values are escaped when saved (for user input)
    // - writeInt/Bool/Float/Byte/SizeT: values written as-is (numeric)
    // ---------------------------------------------------------------------
    void writeString(const std::wstring& sec, const std::wstring& key, const std::wstring& val);
    void writeBool(const std::wstring& sec, const std::wstring& key, bool val);
    void writeInt(const std::wstring& sec, const std::wstring& key, int val);
    void writeFloat(const std::wstring& sec, const std::wstring& key, float val);
    void writeByte(const std::wstring& sec, const std::wstring& key, BYTE val);
    void writeSizeT(const std::wstring& sec, const std::wstring& key, size_t val);

    // ---------------------------------------------------------------------
    // Erase helpers
    // Remove entries from the in-memory cache so the next save() does
    // not serialize them to disk. Used for one-time migration cleanup
    // (drop legacy INI keys after their values have been consumed).
    // ---------------------------------------------------------------------
    void eraseKey(const std::wstring& sec, const std::wstring& key);
    void eraseSection(const std::wstring& sec);

    // Migration helpers (one-time INI schema upgrades).
    // hasKey: true if the key exists in the cache.
    // moveKey: relocate a key from one section to another, preserving its
    // value and string-escaping flag. No-op if the source key is absent.
    bool hasKey(const std::wstring& sec, const std::wstring& key) const;
    void moveKey(const std::wstring& srcSec, const std::wstring& key,
        const std::wstring& dstSec);

    // Raw access if absolutely necessary
    const INIFileCache& ini() const { return _cache; }

private:
    ConfigManager() = default;
    ~ConfigManager() = default;
    ConfigManager(const ConfigManager&) = delete;
    ConfigManager& operator=(const ConfigManager&) = delete;

    INIFileCache _cache;
    std::wstring _iniPath;
    bool _isLoaded = false;

    // Track which keys are strings (need escaping) vs numeric (no escaping)
    // Format: "Section|Key"
    mutable std::set<std::wstring> _stringKeys;
};