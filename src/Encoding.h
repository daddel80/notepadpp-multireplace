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
// Encoding.h
// Robust Windows encoding utilities for MultiReplace.
// - BOM & charset detection (UTF-8/UTF-16LE/UTF-16BE/ANSI)
// - Optional Auto-CJK detection on ANSI fallback (932/936/949/950) via lossless roundtrip
// - Optional extra ANSI candidates (e.g., 1250) per deployment
// - Safe conversions (no best-fit by default), BOM preservation

#include <string>
#include <vector>
#include <cstdint>
#include <climits>

namespace Encoding {

    // ---------- Kinds & options ----------

    enum class Kind {
        UTF8,
        UTF16LE,
        UTF16BE,
        ANSI
    };

    struct DetectOptions {
        bool  preferUTF8NoBOM = true;       // treat valid UTF-8 (no BOM) as UTF-8
        bool  enableUTF16NoBOMLE = true;    // detect UTF-16 LE without BOM (N++ heuristic)
        bool  enableAutoCJK = true;      // probe CJK codepages on ANSI fallback
        std::vector<unsigned int> extraANSICandidates{}; // user-provided extra candidates (e.g., 1250)
        double asciiQuickPathThreshold = 0.98;   // skip probing if mostly ASCII
        size_t sampleKB = 128;              // size per sample for probing
    };

    struct EncodingInfo {
        Kind  kind = Kind::ANSI;
        unsigned int codepage = 0;  // used when kind==ANSI, 0 for the one of the system
        bool  withBOM = false;   // preserve BOM on write
        int   bomBytes = 0;       // 0, 2, or 3
    };

    // ---------- Validation ----------
    bool isValidUTF8(const char* data, size_t len);

    // ---------- Detection ----------
    EncodingInfo detectEncoding(const char* data, size_t len, const DetectOptions& opt = {});
    unsigned int autoDetectANSICodepage(const char* data, int len, unsigned int acp, const DetectOptions& opt);

    // ---------- Low-level helper ----------
    bool roundtripLossless(const char* data, int len, unsigned int cp);

    // ---------- String conversions ----------
    // Longest input the Win32 converters take (int lengths); longer input converts to empty
    constexpr size_t MAX_CONVERT_LENGTH = static_cast<size_t>(INT_MAX);
    std::wstring bytesToWString(const std::string& bytes, unsigned int cp);
    std::wstring bytesToWString(const char* data, size_t len, unsigned int cp);
    std::string  wstringToBytes(const std::wstring& w, unsigned int cp);
    std::string  bytesToUTF8(const char* data, size_t len, unsigned int cp);
    std::string  wstringToUTF8(const std::wstring& w);
    std::wstring utf8ToWString(const std::string& u8);
    std::string  utf8ToBytes(const std::string& u8, unsigned int cp);

    // ---------- Buffer conversions with BOM handling ----------
    bool convertBufferToUTF8(const char* data, size_t len, const EncodingInfo& src, std::string& outUTF8);
    bool convertUTF8ToOriginal(const std::string& u8, const EncodingInfo& dst, std::string& outBytes);

    // True when re-encoding u8 reproduces the original bytes exactly (no best-fit/U+FFFD loss).
    bool verifyLosslessDecode(const char* data, size_t len, const EncodingInfo& src, const std::string& u8);

} // namespace Encoding