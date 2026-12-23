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

// Test harness for FormatSpec. Builds standalone with FormatSpec and the
// Encoding helpers - no MR, no ExprTk. Run from the src/tests dir.
//
// MSVC (x64 Native Tools Command Prompt for VS 2022):
//   cl /std:c++17 /EHsc /I.. format_spec_qa.cpp ..\exprtk\FormatSpec.cpp ..\Encoding.cpp /Fe:format_spec_qa.exe
//   format_spec_qa.exe
//
// Windows only: the date formatting uses _wcreate_locale, with MinGW that needs its UCRT toolchain.
//
// Pass -v for a verbose pass-by-pass listing.

#include "../exprtk/FormatSpec.h"

#include <cstdio>
#include <cstdlib>
#include <iostream>
#include <string>

#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

namespace {

int passed = 0;
int failed = 0;
bool verbose = false;  // toggled via -v command line flag

void check(const std::wstring& specText, double value,
           const std::wstring& expected, const char* label)
{
    auto spec = FormatSpec::parse(specText);
    if (!spec.valid) {
        std::wcout << L"FAIL [" << label << L"] parse error: "
                   << std::wstring(spec.errorMessage.begin(), spec.errorMessage.end())
                   << L"\n";
        ++failed;
        return;
    }
    std::wstring got = FormatSpec::apply(spec, value);
    if (got != expected) {
        std::wcout << L"FAIL [" << label << L"] spec=\"" << specText
                   << L"\" value=" << value
                   << L" expected=\"" << expected
                   << L"\" got=\"" << got << L"\"\n";
        ++failed;
        return;
    }
    if (verbose) {
        std::wprintf(L"PASS  %-14ls  %-14g  -> %-20ls  (%hs)\n",
                     specText.c_str(), value, got.c_str(), label);
    }
    ++passed;
}

void checkText(const std::wstring& specText, const std::string& value,
               const std::wstring& expected, const char* label)
{
    auto spec = FormatSpec::parse(specText);
    if (!spec.valid) {
        std::wcout << L"FAIL [" << label << L"] parse error: "
                   << std::wstring(spec.errorMessage.begin(), spec.errorMessage.end())
                   << L"\n";
        ++failed;
        return;
    }
    std::wstring got = FormatSpec::apply(spec, value);
    if (got != expected) {
        std::wcout << L"FAIL [" << label << L"] spec=\"" << specText
                   << L"\" expected=\"" << expected
                   << L"\" got=\"" << got << L"\"\n";
        ++failed;
        return;
    }
    if (verbose) {
        std::wprintf(L"PASS  %-14ls  (text)          -> %-20ls  (%hs)\n",
                     specText.c_str(), got.c_str(), label);
    }
    ++passed;
}

// A day or month as Windows names it in the user's language
std::wstring userName(LCTYPE which)
{
    wchar_t name[80] = {};
    GetLocaleInfoEx(LOCALE_NAME_USER_DEFAULT, which, name, 80);
    return name;
}

void checkDefault(double value, const std::string& expected, const char* label)
{
    const std::string got = FormatSpec::formatDefault(value);
    if (got != expected) {
        std::wcout << L"FAIL [" << label << L"] expected=\""
                   << std::wstring(expected.begin(), expected.end())
                   << L"\" got=\"" << std::wstring(got.begin(), got.end()) << L"\"\n";
        ++failed;
        return;
    }
    ++passed;
}

// apply() packs UTF-8 one byte per wchar_t; compare those bytes.
void checkUtf8(const std::wstring& specText, double value,
               const std::string& expectedUtf8, const char* label)
{
    auto spec = FormatSpec::parse(specText);
    std::string got;
    if (spec.valid) {
        for (wchar_t wc : FormatSpec::apply(spec, value)) got.push_back(static_cast<char>(wc));
    }
    if (!spec.valid || got != expectedUtf8) {
        std::wcout << L"FAIL [" << label << L"] "
                   << (spec.valid ? L"output differs" : L"parse error") << L"\n";
        ++failed;
        return;
    }
    ++passed;
}

void checkParseError(const std::wstring& specText, const char* label)
{
    auto spec = FormatSpec::parse(specText);
    if (spec.valid) {
        std::wcout << L"FAIL [" << label << L"] expected parse error for \""
                   << specText << L"\" but parsed OK\n";
        ++failed;
        return;
    }
    if (verbose) {
        std::wprintf(L"PASS  %-14ls                  -> <error>             (%hs: %hs)\n",
                     specText.c_str(), label, spec.errorMessage.c_str());
    }
    ++passed;
}

void checkSplit(const std::string& body,
                const std::string& expectedFormula,
                const std::string& expectedSpec,
                bool expectHasSpec,
                const char* label)
{
    auto s = FormatSpec::splitFormulaSpec(body);
    bool ok = (s.formula == expectedFormula)
           && (s.spec == expectedSpec)
           && (s.hasSpec == expectHasSpec);
    if (!ok) {
        std::wcout << L"FAIL [" << label << L"] body=\""
                   << std::wstring(body.begin(), body.end())
                   << L"\"\n"
                   << L"  expected formula=\""
                   << std::wstring(expectedFormula.begin(), expectedFormula.end())
                   << L"\" spec=\""
                   << std::wstring(expectedSpec.begin(), expectedSpec.end())
                   << L"\" hasSpec=" << expectHasSpec << L"\n"
                   << L"  got      formula=\""
                   << std::wstring(s.formula.begin(), s.formula.end())
                   << L"\" spec=\""
                   << std::wstring(s.spec.begin(), s.spec.end())
                   << L"\" hasSpec=" << s.hasSpec << L"\n";
        ++failed;
        return;
    }
    if (verbose) {
        std::wcout << L"PASS  split \""
                   << std::wstring(body.begin(), body.end())
                   << L"\" -> formula=\""
                   << std::wstring(s.formula.begin(), s.formula.end())
                   << L"\" spec=\""
                   << std::wstring(s.spec.begin(), s.spec.end())
                   << L"\" (" << label << L")\n";
    }
    ++passed;
}

}  // namespace

int main(int argc, char** argv) {
    for (int i = 1; i < argc; ++i) {
        std::string a(argv[i]);
        if (a == "-v" || a == "--verbose") verbose = true;
    }

    if (verbose) {
        std::wprintf(L"%-6ls %-14ls  %-14ls     %-20ls  %ls\n",
                     L"status", L"spec", L"value", L"output", L"note");
        std::wprintf(L"%-6ls %-14ls  %-14ls     %-20ls  %ls\n",
                     L"------", L"------------", L"------------", L"-------------------", L"----");
    }
    // ---- Numeric: type letter only ----
    check(L"f",     3.14,        L"3.140000",     "f default precision");
    check(L"e",     12345.0,     L"1.234500e+04", "e default precision");
    check(L"g",     0.0001,      L"0.0001",       "g small");
    check(L"x",     255.0,       L"ff",           "x");
    check(L"o",     8.0,         L"10",           "o");
    check(L"b",     5.0,         L"101",          "b");
    check(L"b",     0.0,         L"0",            "b zero");

    // ---- Numeric: width ----
    check(L"5f",    3.14,        L"3.140000",     "5f width below printf default");
    check(L"10f",   3.14,        L"  3.140000",   "10f width padding spaces");
    check(L"010f",  3.14,        L"003.140000",   "010f zero pad");
    check(L"8x",    255.0,       L"      ff",     "8x width");
    check(L"08x",   255.0,       L"000000ff",     "08x zero pad");
    check(L"8b",    5.0,         L"     101",     "8b width");
    check(L"08b",   5.0,         L"00000101",     "08b zero pad");

    // ---- Numeric: precision ----
    check(L".2f",   3.14159,     L"3.14",         ".2f");
    check(L".4f",   3.14159,     L"3.1416",       ".4f rounds");
    check(L".0f",   3.7,         L"4",            ".0f rounds");
    check(L"05.2f", 3.14159,     L"03.14",        "05.2f");
    check(L"8.2f",  3.14159,     L"    3.14",     "8.2f");
    check(L".3g",   123456.0,    L"1.23e+05",     ".3g");

    // ---- Numeric: force sign ----
    check(L"+f",    3.14,        L"+3.140000",    "+f positive");
    check(L"+f",    -3.14,       L"-3.140000",    "+f negative");
    check(L"+05.2f", 3.14,       L"+3.14",        "+05.2f positive");

    // ---- Numeric: min-max precision (trailing zero trim) ----
    check(L".2-5f", 3.1,         L"3.10",         ".2-5f keeps min");
    check(L".2-5f", 3.14,        L"3.14",         ".2-5f mid");
    check(L".2-5f", 3.14159,     L"3.14159",      ".2-5f max");
    check(L".2-5f", 3.141592,    L"3.14159",      ".2-5f rounds at max");
    check(L".0-3f", 3.0,         L"3",            ".0-3f strips dot when zero");
    check(L".0-3f", 3.140,       L"3.14",         ".0-3f keeps non-zero");

    // ---- Numeric: default (no type letter) ----
    check(L"+",     3.14,        L"+3.14",        "+ only, default type");
    check(L"+",     -3.14,       L"-3.14",        "+ only negative");
    check(L"08",    3.14,        L"00003.14",     "08 only");
    check(L"8",     3.14,        L"    3.14",     "8 only");

    // ---- Numeric: negative values ----
    check(L"05.2f", -3.14,       L"-3.14",        "neg eats width");
    check(L"06.2f", -3.14,       L"-03.14",       "neg with zeropad");
    check(L"x",     -1.0,        L"ffffffffffffffff", "x negative wraps");

    // ---- Numeric: v2 universal frame (align/fill on numbers) ----
    check(L"5",      123,        L"  123",        "num default align = right");
    check(L"<5",     123,        L"123  ",        "num align left");
    check(L">5",     123,        L"  123",        "num align right explicit");
    check(L"^5",     123,        L" 123 ",        "num align center");
    check(L">5.2f",  3.14159,    L" 3.14",        "float right + precision");
    check(L"<5.2f",  3.14159,    L"3.14 ",        "float left + precision");
    check(L"^5.2f",  3.14159,    L"3.14 ",        "float center + precision");
    check(L"*>5.2f", 3.14159,    L"*3.14",        "float fill '*' right");
    check(L"*<5.2f", 3.14159,    L"3.14*",        "float fill '*' left");
    check(L"<8d",    42,         L"42      ",     "int left");
    checkParseError(L">05d",                      "align + zeropad conflict");

    // ---- Numeric: default type with precision behaves like 'g' ----
    check(L".3",     3.14159,    L"3.14",         "default prec = significant (g)");
    check(L".3",     1234.5678,  L"1.23e+03",     "default prec switches to sci (g)");
    check(L".3",     3.0,        L"3",            "default prec trims zeros (g)");
    check(L".5",     3.14159,    L"3.1416",       "default prec 5 significant");

    // ---- Duration: ts ----
    check(L"ts:hms",  3725.0,    L"1:02:05",      "ts:hms 1h2m5s");
    check(L"ts:hms",  0.0,       L"0:00:00",      "ts:hms zero");
    check(L"ts:ms",   90.0,      L"1:30",         "ts:ms 90sec");
    check(L"ts:ms",   125.0,     L"2:05",         "ts:ms 125sec");
    check(L"ts:hms",  -3725.0,   L"-1:02:05",     "ts:hms negative");

    // ---- Duration: tm ----
    check(L"tm:hm",   90.0,      L"1:30",         "tm:hm 90min");
    check(L"tm:hms",  90.0,      L"1:30:00",      "tm:hms 90min");
    check(L"tm:hm",   480.0,     L"8:00",         "tm:hm 8h workday");

    // ---- Duration: th ----
    check(L"th:hms",  2.5,       L"2:30:00",      "th:hms 2.5h");
    check(L"th:dh",   25.0,      L"1 01",         "th:dh 25h = 1d 1h");

    // ---- Duration: td ----
    check(L"td:dhms", 1.5,       L"1 12:00:00",   "td:dhms 1.5d");
    check(L"td:dhm",  1.5,       L"1 12:00",      "td:dhm 1.5d");

    // ---- v2 universal frame on duration / date ----
    check(L"^12 ts:hms", 3725.0,  L"  1:02:05   ", "dur align center");
    check(L">12 ts:hms", 3725.0,  L"     1:02:05", "dur align right");
    check(L"<12 ts:hms", 3725.0,  L"1:02:05     ", "dur align left");
    check(L"*>12ts:hms", 3725.0,  L"*****1:02:05", "dur fill, no space before marker");
    check(L">15 d:utc:%Y-%m-%d", 1700000000.0, L"     2023-11-14", "date align right");
    check(L"<15 d:utc:%Y-%m-%d", 1700000000.0, L"2023-11-14     ", "date align left");

    // ---- v2 marker-free: bare frame on a STRING value (t: dropped) ----
    checkText(L">8",    "abc",   L"     abc",     "bare frame on text, right");
    checkText(L"<8",    "abc",   L"abc     ",     "bare frame on text, left");
    checkText(L"^8",    "abc",   L"  abc   ",     "bare frame on text, center");
    checkText(L"*>8",   "abc",   L"*****abc",     "bare frame on text, fill");
    checkText(L">8.3",  "hello", L"     hel",     "bare frame on text, .3 = truncation");
    // v2 marker in the MIDDLE: frame, then marker, then body (uniform with d:/ts:)
    checkText(L">8 t:",  "abc",   L"     abc",     "t: marker after frame");
    checkText(L">8 t:.3","hello", L"     hel",     "t: after frame + truncation");
    // n: optional == bare (numeric value), marker after the frame
    check(L">8 n:.2f", 3.14159,   L"    3.14",     "n: after frame == bare");
    check(L">8.2f",    3.14159,   L"    3.14",     "bare == n:");
    // Old marker-FIRST spelling is no longer valid (frame must lead)
    checkParseError(L"n:>8.2f", "n: before frame rejected");
    checkParseError(L"t:>8",    "t: before frame rejected");
    checkParseError(L"t:>8.3",  "t: before frame+trunc rejected");
    // n: in the middle, marker is cosmetic: same output as bare, all bodies
    check(L"n:5.2f",  3.14,      L" 3.14",        "n: no frame, body only");
    check(L"<8 n:.2f",3.14159,   L"3.14    ",     "n: after left-align frame");
    check(L"^10 n:.2f",3.14159,  L"   3.14   ",   "n: after center frame");
    check(L"*>8 n:x", 255,       L"******ff",     "n: after fill+align, hex body");
    // align + zero-pad still conflicts whether the align is in the body (>05d)
    // or inherited from a frame before n: (>8 n:05)
    checkParseError(L">05d",     "align+zeropad conflict (body)");
    checkParseError(L">8 n:05",  "align+zeropad conflict (frame+n:)");
    // n:/t: alone (no body, no frame): n: empty is an error, t: is a no-op frame
    checkParseError(L"n:",       "n: with empty body");

    // ---- Parse errors ----
    checkParseError(L"",         "empty");
    checkParseError(L"  ",       "all whitespace");
    checkParseError(L"q",        "unknown type letter");
    checkParseError(L"05qf",     "bad char before type");
    checkParseError(L"05.2fx",   "trailing junk");
    checkParseError(L".f",       "precision dot no digit");
    checkParseError(L".5-",      "range no max");
    checkParseError(L".5-2f",    "range max < min");
    checkParseError(L".2x",      "precision with int type");
    checkParseError(L"+x",       "force-sign with int type");
    checkParseError(L"t",        "duration too short");
    checkParseError(L"tq:hms",   "unknown duration unit");
    checkParseError(L"ts",       "duration no mode");
    checkParseError(L"ts:",      "duration empty mode");
    checkParseError(L"ts:foo",   "unknown duration mode");
    checkParseError(L"tshms",    "duration no colon");

    // ---- More edge cases ----
    check(L"f",     0.0,         L"0.000000",     "f zero");
    check(L"+f",    0.0,         L"+0.000000",    "+f zero stays positive");
    check(L".0f",   0.4,         L"0",            ".0f rounds down");
    check(L".0f",   0.5,         L"0",            ".0f banker's rounding (varies)");
    check(L".2-4f", 1.0,         L"1.00",         ".2-4f integer keeps min");
    check(L".2-4f", 1.23456,     L"1.2346",       ".2-4f at max");
    check(L"x",     16.0,        L"10",           "x small");
    check(L"b",     -1.0,        L"1111111111111111111111111111111111111111111111111111111111111111",  "b -1 all bits");

    // Very large values
    check(L".2f",   1e10,        L"10000000000.00", ".2f large");
    check(L"g",     1234.5,      L"1234.5",       "g default no scientific");

    // Duration edge cases
    check(L"ts:hms",  0.5,       L"0:00:00",      "ts:hms half-second truncates");
    check(L"ts:hms",  86400.0,   L"24:00:00",     "ts:hms one day in hours");
    check(L"td:dhms", 0.0,       L"0 00:00:00",   "td:dhms zero");
    check(L"ts:ms",   3600.0,    L"60:00",        "ts:ms hour in minutes");

    // ---- Splitter tests --------------------------------------------------

    // Basic: no separator
    checkSplit("num(1)",                      "num(1)",           "",       false, "no spec");
    checkSplit("  num(1)  ",                  "num(1)",           "",       false, "no spec with whitespace");
    checkSplit("num(1)*0.9",                  "num(1)*0.9",       "",       false, "expression no spec");

    // Basic: one separator
    checkSplit("num(1) ~ 05.2f",              "num(1)",           "05.2f",  true,  "simple split");
    checkSplit("num(1)*0.9~05.2f",            "num(1)*0.9",       "05.2f",  true,  "no whitespace around tilde");
    checkSplit("  num(1)  ~  05.2f  ",        "num(1)",           "05.2f",  true,  "whitespace around all");

    // Multiple separators - LAST one wins
    checkSplit("a ~ b ~ c",                   "a ~ b",            "c",      true,  "last tilde wins");
    checkSplit("num(1) ~ num(2) ~ 05.2f",     "num(1) ~ num(2)",  "05.2f",  true,  "two tildes formula has one");

    // Quoted strings - tildes inside are NOT separators
    checkSplit("'a~b' ~ 05.2f",               "'a~b'",            "05.2f",  true,  "tilde in single-quoted string");
    checkSplit("\"a~b\" ~ 05.2f",             "\"a~b\"",          "05.2f",  true,  "tilde in double-quoted string");
    checkSplit("'a~b'",                       "'a~b'",            "",       false, "only tilde inside string");
    checkSplit("'~' ~ '~~' ~ 05.2f",          "'~' ~ '~~'",       "05.2f",  true,  "many tildes in strings");

    // Escaped quotes inside strings
    checkSplit("'a\\'b' ~ 05.2f",             "'a\\'b'",          "05.2f",  true,  "escaped single quote");
    checkSplit("\"a\\\"b\" ~ 05.2f",          "\"a\\\"b\"",       "05.2f",  true,  "escaped double quote");

    // Edge: only tilde, no formula
    checkSplit("~ 05.2f",                     "",                 "05.2f",  true,  "empty formula");

    // Edge: trailing tilde, no spec
    checkSplit("num(1) ~",                    "num(1)",           "",       true,  "trailing tilde empty spec");

    // Empty input
    checkSplit("",                            "",                 "",       false, "empty input");

    // ---- Date tests (UTC for determinism) ------------------------------

    // Known anchor: 1700000000 = 2023-11-14 22:13:20 UTC
    check(L"d:utc:%Y-%m-%d",        1700000000.0, L"2023-11-14",         "date UTC y-m-d");
    check(L"d:utc:%H:%M:%S",        1700000000.0, L"22:13:20",           "date UTC h:m:s");
    check(L"d:utc:%Y-%m-%d %H:%M:%S", 1700000000.0, L"2023-11-14 22:13:20","date UTC datetime");

    // Unix epoch
    check(L"d:utc:%Y-%m-%d",        0.0,          L"1970-01-01",         "date UTC epoch");
    check(L"d:utc:%Y-%m-%dT%H:%M:%SZ", 0.0,       L"1970-01-01T00:00:00Z","date UTC ISO 8601");

    // Subsecond truncation: 1.9 still equals 1970-01-01 00:00:01 (truncation, not rounding)
    check(L"d:utc:%H:%M:%S",        1.9,          L"00:00:01",           "date subsecond truncation");

    // Literal text inside the strftime pattern
    check(L"d:utc:Year %Y",         1700000000.0, L"Year 2023",          "date literal text");
    check(L"d:utc:%d.%m.%Y",        1700000000.0, L"14.11.2023",         "date european format");

    // Locale-dependent (just check non-empty, exact value depends on test runner TZ)
    {
        auto sp = FormatSpec::parse(L"d:%Y-%m-%d");
        if (sp.valid && !FormatSpec::apply(sp, 1700000000.0).empty()) {
            ++passed;
            if (verbose) {
                std::wprintf(L"PASS  %-14ls  %-14g  -> (non-empty local)   (date local time path)\n",
                             L"d:%Y-%m-%d", 1700000000.0);
            }
        } else {
            std::wcout << L"FAIL [date local time path]\n";
            ++failed;
        }
    }

    // Date parse errors
    checkParseError(L"d:",                   "date empty pattern");
    checkParseError(L"d:utc:",                  "date only utc marker");

    // A specifier the Windows C runtime does not know is a parse error
    checkParseError(L"d:%Y-%m-%d %k",        "date unknown specifier");
    checkParseError(L"d:utc:%Q",             "date unknown specifier after utc");
    checkParseError(L"d:%Ey",                "date E modifier");
    checkParseError(L"d:%-d",                "date glibc flag");
    checkParseError(L"d:%#k",                "date unknown specifier after #");
    checkParseError(L"d:%Y %",               "date ends after %");
    checkParseError(L"d:%Y %#",              "date ends after %#");
    checkParseError(L"d:%\u00E4",            "date non-ASCII specifier");
    check(L"d:utc:100%%",           0.0,          L"100%",               "date literal percent");

    // Every specifier it knows parses and formats, plain and after '#'
    for (const wchar_t c : std::wstring(L"aAbBcCdDeFgGhHIjmMnprRStTuUVwWxXyYzZ%")) {
        for (const wchar_t* prefix : { L"d:utc:%", L"d:utc:%#" }) {
            const auto sp = FormatSpec::parse(std::wstring(prefix) + c);
            if (sp.valid) {
                (void)FormatSpec::apply(sp, 1700000000.0);
                ++passed;
            }
            else {
                ++failed;
                std::wcout << L"FAIL [date specifier " << prefix << c << L"]\n";
            }
        }
    }

    // Date negative timestamp returns empty (defensive, would have been
    // routed through dialog upstream).
    {
        auto sp = FormatSpec::parse(L"d:utc:%Y-%m-%d");
        std::wstring r = FormatSpec::apply(sp, -1.0);
        if (r.empty()) {
            ++passed;
            if (verbose) {
                std::wprintf(L"PASS  d:utc:%%Y-%%m-%%d   -1              -> <empty>             (date negative returns empty)\n");
            }
        } else {
            std::wcout << L"FAIL [date negative] got: " << r << L"\n";
            ++failed;
        }
    }

    // More date edge cases; the names are those of the user's language
    check(L"d:utc:%A",              0.0,          userName(LOCALE_SDAYNAME4),   "date weekday name (epoch=Thu)");
    check(L"d:utc:%B",              0.0,          userName(LOCALE_SMONTHNAME1), "date month name");
    check(L"d:utc:%j",              0.0,          L"001",                "date day of year");

    // Y2038 boundary: 2147483647 = 2038-01-19 03:14:07 UTC (last 32-bit signed)
    check(L"d:utc:%Y-%m-%d %H:%M:%S", 2147483647.0, L"2038-01-19 03:14:07","date Y2038 boundary");

    // Brackets in pattern - test that strftime literals work
    check(L"d:utc:(%Y)",            1700000000.0, L"(2023)",             "date parens in pattern");

    // ---- Closed-set utc: keyword: parse-level checks (TZ-independent) ----
    // Bare d: must stay local (no utc flag), pattern kept verbatim.
    {
        auto sp = FormatSpec::parse(L"d:%Y-%m-%d %H:%M:%S");
        if (sp.valid && !sp.dateUTC && sp.dateFormat == L"%Y-%m-%d %H:%M:%S") ++passed;
        else { std::wcout << L"FAIL [bare d: stays local]\n"; ++failed; }
    }
    // utc: sets the flag and is stripped from the stored pattern.
    {
        auto sp = FormatSpec::parse(L"d:utc:%Y-%m-%d");
        if (sp.valid && sp.dateUTC && sp.dateFormat == L"%Y-%m-%d") ++passed;
        else { std::wcout << L"FAIL [utc: sets flag and strips]\n"; ++failed; }
    }
    // Pattern beginning with literal "utc" but no colon is NOT the marker.
    {
        auto sp = FormatSpec::parse(L"d:utc %Y");
        if (sp.valid && !sp.dateUTC && sp.dateFormat == L"utc %Y") ++passed;
        else { std::wcout << L"FAIL [literal utc without colon kept]\n"; ++failed; }
    }
    // A time pattern with colons but no marker stays local and intact.
    {
        auto sp = FormatSpec::parse(L"d:%H:%M:%S");
        if (sp.valid && !sp.dateUTC && sp.dateFormat == L"%H:%M:%S") ++passed;
        else { std::wcout << L"FAIL [colon pattern no marker]\n"; ++failed; }
    }

    // ---- Default number output (no type letter, no precision) ----
    checkDefault(42 * 0.9,           "37.8",              "binary noise hidden");
    checkDefault(0.1 + 0.2,          "0.3",               "0.1 + 0.2");
    checkDefault(1.0 / 3.0,          "0.333333333333333", "15 significant digits");
    checkDefault(9007199254740992.0, "9007199254740992",  "2^53 in full");
    checkDefault(100000.0,           "100000",            "round whole number");
    checkDefault(1.5e10,             "15000000000",       "whole number below 2^53");
    checkDefault(-5e6,               "-5000000",          "negative whole number");
    checkDefault(1e20,               "1e+20",             "large whole number");
    checkDefault(-0.0,               "0",                 "negative zero");
    checkDefault(-2.5,               "-2.5",              "negative");
    check(L"8",     42 * 0.9,        L"    37.8",         "frame on default type");
    check(L"+",     0.1 + 0.2,       L"+0.3",             "sign on default type");

    // ---- Non-ASCII fill and date text, spec given as UTF-16 ----
    checkUtf8(L"\u00B7>8.2f", 3.14159,
              "\xC2\xB7\xC2\xB7\xC2\xB7\xC2\xB7" "3.14", "fill U+00B7");
    checkUtf8(L"\U0001F600>6.1f", 3.14159,
              "\xF0\x9F\x98\x80\xF0\x9F\x98\x80\xF0\x9F\x98\x80" "3.1", "fill above U+FFFF");
    checkUtf8(L"d:utc:%d. M\u00E4rz %Y", 1678000000.0,
              "05. M\xC3\xA4rz 2023", "date literal text");

    // ---- Result summary ----
    std::wcout << L"\n========================================\n";
    std::wcout << L"PASSED: " << passed << L"\n";
    std::wcout << L"FAILED: " << failed << L"\n";
    std::wcout << L"========================================\n";
    return failed == 0 ? 0 : 1;
}