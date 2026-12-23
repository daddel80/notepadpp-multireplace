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

#include "Encoding.h"
#include <algorithm>
#include <cstring>
#include <windows.h>
#pragma comment(lib, "Advapi32.lib") // IsTextUnicode

namespace Encoding {

    // ---------- internal helpers ----------

    static inline bool isMostlyASCII(const char* data, int len, double threshold) {
        if (len <= 0) return true;
        int ascii = 0;
        const unsigned char* p = reinterpret_cast<const unsigned char*>(data);
        for (int i = 0; i < len; ++i) if (p[i] < 0x80) ++ascii;
        return (static_cast<double>(ascii) / (len ? len : 1)) >= threshold;
    }

    // From pos on the first place between two characters: a byte below 0x40 is no second half in any CJK code page
    static inline int characterStart(const char* data, int len, int pos) {
        while (pos > 0 && pos < len && static_cast<unsigned char>(data[pos - 1]) >= 0x40) ++pos;
        return pos;
    }

    static inline void pickSamples(const char* base, int len,
        const char*& s1, int& n1,
        const char*& s2, int& n2,
        int maxKB)
    {
        const int cap = maxKB * 1024;
        s1 = base;
        n1 = (len > cap) ? characterStart(base, len, cap) : len;
        s2 = nullptr;
        n2 = 0;

        // Optional middle slice for very large files
        if (len > cap * 3) {
            const int from = characterStart(base, len, len / 2);
            s2 = base + from;
            n2 = characterStart(base, len, (std::min)(from + cap, len)) - from;
        }
    }

    // ---------- UTF-8 validation ----------

    bool isValidUTF8(const char* data, size_t len) {
        const unsigned char* s = reinterpret_cast<const unsigned char*>(data);
        size_t i = 0;
        while (i < len) {
            if (len - i >= 8) {                                      // eight ASCII bytes at once
                uint64_t block;
                std::memcpy(&block, s + i, 8);
                if ((block & 0x8080808080808080ull) == 0) { i += 8; continue; }
            }
            unsigned char c = s[i];
            if (c < 0x80) { ++i; continue; }                         // ASCII
            size_t need = 0;
            if ((c & 0xE0) == 0xC0) { need = 1; if ((c & 0xFE) == 0xC0) return false; } // overlong 2-byte
            else if ((c & 0xF0) == 0xE0) { need = 2; }
            else if ((c & 0xF8) == 0xF0) { need = 3; if (c > 0xF4) return false; }      // >U+10FFFF
            else return false;

            if (i + need >= len) return false;
            for (size_t k = 1; k <= need; ++k)
                if ((s[i + k] & 0xC0) != 0x80) return false;

            if (need == 2) {
                unsigned char c1 = s[i + 1];
                if ((c == 0xE0 && (c1 & 0xE0) == 0x80) ||            // overlong 3-byte
                    (c == 0xED && (c1 & 0xE0) == 0xA0))              // surrogate halves
                    return false;
            }
            else if (need == 3) {
                unsigned char c1 = s[i + 1];
                if ((c == 0xF0 && (c1 & 0xF0) == 0x80) ||            // overlong 4-byte
                    (c == 0xF4 && (c1 & 0xF0) != 0x80))              // > U+10FFFF
                    return false;
            }
            i += (need + 1);
        }
        return true;
    }

    // ---------- roundtrip check ----------

    bool roundtripLossless(const char* data, int len, UINT cp) {
        if (!data || len <= 0) return true;

        // MBCS -> UTF-16
        DWORD err = 0;
        int wlen = MultiByteToWideChar(cp, MB_ERR_INVALID_CHARS, data, len, nullptr, 0);
        if (wlen == 0) {
            err = GetLastError();
            if (err == ERROR_INVALID_FLAGS) {
                wlen = MultiByteToWideChar(cp, 0, data, len, nullptr, 0);
                if (wlen == 0) return false;
            }
            else {
                return false;
            }
        }

        std::vector<wchar_t> wbuf(static_cast<size_t>(wlen));
        if (MultiByteToWideChar(cp, 0, data, len, wbuf.data(), wlen) != wlen)
            return false;

        // UTF-16 -> MBCS (no best-fit; detect default-char usage)
        BOOL usedDefault = FALSE;
        int mlen = WideCharToMultiByte(cp, WC_NO_BEST_FIT_CHARS,
            wbuf.data(), wlen, nullptr, 0,
            nullptr, &usedDefault);
        if (mlen <= 0 || usedDefault) return false;

        std::vector<char> back(static_cast<size_t>(mlen));
        if (WideCharToMultiByte(cp, WC_NO_BEST_FIT_CHARS,
            wbuf.data(), wlen, back.data(), mlen,
            nullptr, &usedDefault) != mlen)
            return false;
        if (usedDefault) return false;
        if (mlen != len) return false;
        return std::memcmp(back.data(), data, len) == 0;
    }

    // The common characters of a CJK code page: punctuation, kana, hangul, the first level of the ideographs
    static bool isCommonDBCS(UINT cp, unsigned char lead, unsigned char trail) {
        switch (cp) {
        case 932: return (lead >= 0x81 && lead <= 0x83) || (lead >= 0x88 && lead <= 0x97);
        case 936: return trail >= 0xA1 && ((lead >= 0xA1 && lead <= 0xA3) || (lead >= 0xB0 && lead <= 0xD7));
        case 949: return trail >= 0xA1 && ((lead >= 0xA1 && lead <= 0xA3) || (lead >= 0xB0 && lead <= 0xC8));
        case 950: return lead >= 0xA1 && lead <= 0xC6;
        default:  return false;
        }
    }

    static inline bool isASCIILetter(char c) { return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z'); }

    // How a text reads in a CJK code page. That its pairs are valid proves nothing, an umlaut and the letter behind it
    // are a pair as well. Real text consists of common characters, and they are not nearly all inside ASCII words.
    struct DBCSText {
        int pairs = 0;
        int common = 0;
        int runs = 0;       // pairs side by side
        int inWords = 0;    // runs with an ASCII letter right before or behind them

        void read(const char* data, int len, UINT cp) {
            const auto isPair = [&](int i) { return i + 1 < len && static_cast<unsigned char>(data[i]) >= 0x80 && IsDBCSLeadByteEx(cp, static_cast<BYTE>(data[i])); };
            for (int i = 0; i < len; ++i) {
                if (!isPair(i)) continue;
                const bool wordBefore = i > 0 && isASCIILetter(data[i - 1]);
                for (; isPair(i); i += 2, ++pairs)
                    if (isCommonDBCS(cp, static_cast<unsigned char>(data[i]), static_cast<unsigned char>(data[i + 1]))) ++common;
                ++runs;
                if (wordBefore || (i < len && isASCIILetter(data[i]))) ++inWords;
            }
        }
        double commonShare() const { return pairs > 0 ? static_cast<double>(common) / pairs : 0.0; }
        bool plausible() const { return pairs >= 3 && commonShare() >= 0.85 && inWords * 3 <= runs * 2; }
    };

    UINT autoDetectANSICodepage(const char* data, int len, UINT acp, const DetectOptions& opt) {
        if (!data || len <= 0) return acp;

        // 0) ASCII fast path
        if (isMostlyASCII(data, len, opt.asciiQuickPathThreshold))
            return acp;

        const char* s1; int n1; const char* s2; int n2;
        pickSamples(data, len, s1, n1, s2, n2, static_cast<int>(opt.sampleKB));

        // 1) The CJK page the text reads best in, the one of the system first. Hangul is common in 936 as well, so 949
        //    comes before it.
        double best = 0.0;
        UINT found = acp;
        for (UINT cp : { acp, 949u, 932u, 936u, 950u }) {
            DBCSText text;
            text.read(s1, n1, cp);
            if (s2 && n2 > 0) text.read(s2, n2, cp);
            if (!text.plausible() || text.commonShare() <= best) continue;
            if (!roundtripLossless(s1, n1, cp) || (s2 && n2 > 0 && !roundtripLossless(s2, n2, cp))) continue;
            best = text.commonShare();
            found = cp;
        }
        if (best > 0.0) return found;

        // 2) Optional extras (only if caller set them)
        for (UINT cp : opt.extraANSICandidates) {
            if (cp == acp) continue;
            bool ok1 = roundtripLossless(s1, n1, cp);
            bool ok2 = (!s2 || n2 <= 0) ? true : roundtripLossless(s2, n2, cp);
            if (ok1 && ok2) return cp;
        }

        // 3) Fallback: system ACP
        return acp;
    }

    EncodingInfo detectEncoding(const char* data, size_t len, const DetectOptions& opt) {
        EncodingInfo ei;

        if (!data || len == 0) {
            ei.kind = Kind::ANSI;
            ei.codepage = GetACP();
            return ei;
        }

        const unsigned char* p = reinterpret_cast<const unsigned char*>(data);

        // BOM checks
        if (len >= 3 && p[0] == 0xEF && p[1] == 0xBB && p[2] == 0xBF) {
            ei.kind = Kind::UTF8;
            ei.withBOM = true; ei.bomBytes = 3;
            return ei;
        }
        if (len >= 2 && p[0] == 0xFF && p[1] == 0xFE) {
            ei.kind = Kind::UTF16LE;
            ei.withBOM = true; ei.bomBytes = 2;
            return ei;
        }
        if (len >= 2 && p[0] == 0xFE && p[1] == 0xFF) {
            ei.kind = Kind::UTF16BE;
            ei.withBOM = true; ei.bomBytes = 2;
            return ei;
        }

        // UTF-16 LE without BOM: same pre-checks and probe as N++
        // (Utf8_16_Read::determineEncoding). BE without BOM is deliberately
        // NOT detected - the mirrored probe would be a measurably worse bet:
        // its gate is p[0] == 0, and a leading NUL is one of the strongest
        // BINARY signatures there is; IsTextUnicode is documented for LE and
        // unreliable via the REVERSE_* flags; and Windows-native UTF-16 is LE
        // everywhere, while BOM-less BE producers normally do write a BOM.
        // A miss costs hits in one rare file and stays visible in the scan
        // summary; a false positive would decode binary as text (and round-
        // trip it in Replace in Files). N++'s own BE branch is commented out
        // citing weak detection. If a real case ever surfaces: use a strict
        // structural test (even length, even-indexed NULs), not IsTextUnicode.
        if (opt.enableUTF16NoBOMLE && len > 1 && (len % 2) == 0 && p[0] != 0 && p[1] == 0) {
            INT uniTest = IS_TEXT_UNICODE_STATISTICS;
            const int probeLen = static_cast<int>((std::min)(len, static_cast<size_t>(64 * 1024)));
            if (::IsTextUnicode(data, probeLen, &uniTest)) {
                ei.kind = Kind::UTF16LE;
                ei.withBOM = false; ei.bomBytes = 0;
                return ei;
            }
        }

        // UTF-8 (no BOM)
        if (opt.preferUTF8NoBOM && isValidUTF8(data, len)) {
            ei.kind = Kind::UTF8;
            ei.withBOM = false; ei.bomBytes = 0;
            return ei;
        }

        // ANSI fallback
        ei.kind = Kind::ANSI;
        ei.codepage = GetACP();
        ei.withBOM = false; ei.bomBytes = 0;

        if (opt.enableAutoCJK) {
            UINT cp = autoDetectANSICodepage(data, static_cast<int>(len), ei.codepage, opt);
            ei.codepage = cp;
        }
        return ei;
    }


    // ---------- string conversions ----------

    std::wstring bytesToWString(const char* data, size_t len, UINT cp) {
        if (!data || len == 0 || len > MAX_CONVERT_LENGTH) return std::wstring();
        const int n = static_cast<int>(len);
        int wlen = MultiByteToWideChar(cp, 0, data, n, nullptr, 0);
        if (wlen <= 0) return std::wstring();
        std::wstring w(static_cast<size_t>(wlen), L'\0');
        if (MultiByteToWideChar(cp, 0, data, n, w.data(), wlen) != wlen) return std::wstring();
        return w;
    }

    std::wstring bytesToWString(const std::string& bytes, UINT cp) {
        return bytesToWString(bytes.data(), bytes.size(), cp);
    }

    // Permissive mode (flags=0): strict WC_NO_BEST_FIT_CHARS fails on
    // certain codepages (CP866, CP1251, etc.) even for simple ASCII roundtrips.
    std::string wstringToBytes(const std::wstring& w, UINT cp) {
        if (w.empty() || w.size() > MAX_CONVERT_LENGTH) return std::string();
        const int n = static_cast<int>(w.size());
        int mlen = WideCharToMultiByte(cp, 0, w.data(), n, nullptr, 0, nullptr, nullptr);
        if (mlen <= 0) return std::string();
        std::string out(static_cast<size_t>(mlen), '\0');
        if (WideCharToMultiByte(cp, 0, w.data(), n, out.data(), mlen, nullptr, nullptr) != mlen)
            return std::string();
        return out;
    }

    std::string bytesToUTF8(const char* data, size_t len, UINT cp) {
        return wstringToUTF8(bytesToWString(data, len, cp));
    }

    std::string wstringToUTF8(const std::wstring& w) {
        if (w.empty() || w.size() > MAX_CONVERT_LENGTH) return std::string();
        const int n = static_cast<int>(w.size());
        int mlen = WideCharToMultiByte(CP_UTF8, 0, w.data(), n, nullptr, 0, nullptr, nullptr);
        if (mlen <= 0) return std::string();
        std::string out(static_cast<size_t>(mlen), '\0');
        if (WideCharToMultiByte(CP_UTF8, 0, w.data(), n, out.data(), mlen, nullptr, nullptr) != mlen)
            return std::string();
        return out;
    }

    std::wstring utf8ToWString(const std::string& u8) {
        if (u8.empty() || u8.size() > MAX_CONVERT_LENGTH) return std::wstring();
        const int n = static_cast<int>(u8.size());
        int wlen = MultiByteToWideChar(CP_UTF8, 0, u8.data(), n, nullptr, 0);
        if (wlen <= 0) return std::wstring();
        std::wstring w(static_cast<size_t>(wlen), L'\0');
        if (MultiByteToWideChar(CP_UTF8, 0, u8.data(), n, w.data(), wlen) != wlen) return std::wstring();
        return w;
    }

    std::string utf8ToBytes(const std::string& u8, UINT cp) {
        return wstringToBytes(utf8ToWString(u8), cp);
    }

    // ---------- buffer conversions + BOM ----------

    static inline void appendBOM(Kind kind, std::string& out) {
        if (kind == Kind::UTF8) {
            const unsigned char b[3] = { 0xEF, 0xBB, 0xBF };
            out.append(reinterpret_cast<const char*>(b), 3);
        }
        else if (kind == Kind::UTF16LE) {
            const unsigned char b[2] = { 0xFF, 0xFE };
            out.append(reinterpret_cast<const char*>(b), 2);
        }
        else if (kind == Kind::UTF16BE) {
            const unsigned char b[2] = { 0xFE, 0xFF };
            out.append(reinterpret_cast<const char*>(b), 2);
        }
    }

    bool convertBufferToUTF8(const char* data, size_t len, const EncodingInfo& src, std::string& outUTF8) {
        outUTF8.clear();
        if (!data || len == 0) return true;

        // Skip BOM bytes if present
        if (src.bomBytes > 0 && static_cast<size_t>(src.bomBytes) <= len) {
            data += src.bomBytes;
            len -= src.bomBytes;
        }

        if (src.kind == Kind::UTF8) {
            outUTF8.assign(data, data + len);
            return true;
        }

        if (src.kind == Kind::UTF16LE || src.kind == Kind::UTF16BE) {
            // A dangling last byte belongs to no character; N++ drops it as well
            size_t wcharCount = len / sizeof(wchar_t);
            std::wstring wstr(wcharCount, L'\0');

            if (src.kind == Kind::UTF16LE) {
                // UTF-16LE is native wchar_t on Windows - use memcpy for alignment safety
                std::memcpy(wstr.data(), data, wcharCount * sizeof(wchar_t));
            }
            else {
                // UTF-16BE requires byte swapping
                const unsigned char* bytes = reinterpret_cast<const unsigned char*>(data);
                for (size_t i = 0; i < wcharCount; ++i) {
                    // Swap high and low bytes: BE stores high byte first
                    wstr[i] = static_cast<wchar_t>((bytes[i * 2] << 8) | bytes[i * 2 + 1]);
                }
            }

            outUTF8 = wstringToUTF8(wstr);
            return !outUTF8.empty() || wstr.empty();
        }

        // ANSI
        outUTF8 = bytesToUTF8(data, len, src.codepage);
        return !outUTF8.empty() || len == 0;
    }

    bool convertUTF8ToOriginal(const std::string& u8, const EncodingInfo& dst, std::string& outBytes) {
        outBytes.clear();

        if (dst.kind == Kind::UTF8) {
            if (dst.withBOM) appendBOM(Kind::UTF8, outBytes);
            outBytes.append(u8);
            return true;
        }

        std::wstring w = utf8ToWString(u8);
        if (w.empty() && !u8.empty()) return false;

        if (dst.kind == Kind::UTF16LE || dst.kind == Kind::UTF16BE) {
            if (dst.withBOM) appendBOM(dst.kind, outBytes);

            if (dst.kind == Kind::UTF16LE) {
                // UTF-16LE is native wchar_t on Windows - direct copy
                size_t byteLen = w.size() * sizeof(wchar_t);
                size_t offset = outBytes.size();
                outBytes.resize(offset + byteLen);
                std::memcpy(outBytes.data() + offset, w.data(), byteLen);
            }
            else {
                // UTF-16BE requires byte swapping
                outBytes.reserve(outBytes.size() + w.size() * 2);
                for (wchar_t wc : w) {
                    // Store high byte first, then low byte (Big Endian)
                    outBytes.push_back(static_cast<char>((wc >> 8) & 0xFF));
                    outBytes.push_back(static_cast<char>(wc & 0xFF));
                }
            }
            return true;
        }

        // ANSI: WideCharToMultiByte substitutes '?' or a best-fit character for
        // anything outside the codepage and still reports success. Decode the
        // result back and compare, so a lossy conversion is refused, not written.
        {
            std::string mbs = wstringToBytes(w, dst.codepage);
            if (mbs.empty() && !w.empty()) return false;
            if (bytesToWString(mbs, dst.codepage) != w) return false;
            outBytes.append(mbs);
            return true;
        }
    }

    bool verifyLosslessDecode(const char* data, size_t len, const EncodingInfo& src, const std::string& u8) {
        std::string back;
        if (!convertUTF8ToOriginal(u8, src, back)) return false;
        return back.size() == len && std::memcmp(back.data(), data, len) == 0;
    }

} // namespace Encoding