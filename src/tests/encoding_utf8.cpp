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

// Encoding.h for tests away from Windows, where Encoding.cpp does not build: UTF-8, and every other code page as Latin-1.
// Only what SearchCore and ColumnLayout call. Bytes that are no UTF-8 become U+FFFD one by one.
#include "../Encoding.h"

namespace {

    constexpr unsigned int UTF8 = 65001;

    void append(std::wstring& out, char32_t c)
    {
        if (sizeof(wchar_t) == 2 && c > 0xFFFF) {
            out += static_cast<wchar_t>(0xD800 + ((c - 0x10000) >> 10));
            out += static_cast<wchar_t>(0xDC00 + ((c - 0x10000) & 0x3FF));
        }
        else out += static_cast<wchar_t>(c);
    }

    // The character at i, which moves on behind it
    char32_t next(const std::string& bytes, std::size_t& i)
    {
        const unsigned char lead = static_cast<unsigned char>(bytes[i++]);
        const int more = (lead < 0x80) ? 0 : (lead >= 0xC2 && lead < 0xE0) ? 1 : (lead >= 0xE0 && lead < 0xF0) ? 2 : (lead >= 0xF0 && lead < 0xF5) ? 3 : -1;
        if (more < 0 || i + static_cast<std::size_t>(more) > bytes.size()) return 0xFFFD;
        if (more == 0) return lead;
        char32_t c = lead & (0x3F >> more);
        for (int k = 0; k < more; ++k) {
            const unsigned char trail = static_cast<unsigned char>(bytes[i + static_cast<std::size_t>(k)]);
            if ((trail & 0xC0) != 0x80) return 0xFFFD;
            c = (c << 6) | (trail & 0x3F);
        }
        i += static_cast<std::size_t>(more);
        return c;
    }

    char32_t next(const std::wstring& text, std::size_t& i)
    {
        const char32_t c = static_cast<char32_t>(text[i++]);
        if (sizeof(wchar_t) == 2 && c >= 0xD800 && c < 0xDC00 && i < text.size()) {
            const char32_t low = static_cast<char32_t>(text[i]);
            if (low >= 0xDC00 && low < 0xE000) { ++i; return 0x10000 + ((c - 0xD800) << 10) + (low - 0xDC00); }
        }
        return c;
    }
}

namespace Encoding {

    std::wstring bytesToWString(const std::string& bytes, unsigned int cp)
    {
        std::wstring out;
        if (cp != UTF8) {
            for (char c : bytes) out += static_cast<wchar_t>(static_cast<unsigned char>(c));
            return out;
        }
        for (std::size_t i = 0; i < bytes.size();) append(out, next(bytes, i));
        return out;
    }

    std::string wstringToBytes(const std::wstring& w, unsigned int cp)
    {
        std::string out;
        for (std::size_t i = 0; i < w.size();) {
            const char32_t c = next(w, i);
            if (cp != UTF8) out += (c < 0x100) ? static_cast<char>(c) : '?';
            else if (c < 0x80) out += static_cast<char>(c);
            else if (c < 0x800) { out += static_cast<char>(0xC0 | (c >> 6)); out += static_cast<char>(0x80 | (c & 0x3F)); }
            else if (c < 0x10000) {
                out += static_cast<char>(0xE0 | (c >> 12)); out += static_cast<char>(0x80 | ((c >> 6) & 0x3F));
                out += static_cast<char>(0x80 | (c & 0x3F));
            }
            else {
                out += static_cast<char>(0xF0 | (c >> 18)); out += static_cast<char>(0x80 | ((c >> 12) & 0x3F));
                out += static_cast<char>(0x80 | ((c >> 6) & 0x3F)); out += static_cast<char>(0x80 | (c & 0x3F));
            }
        }
        return out;
    }

    std::string wstringToUTF8(const std::wstring& w) { return wstringToBytes(w, UTF8); }
    std::wstring utf8ToWString(const std::string& u8) { return bytesToWString(u8, UTF8); }
}
