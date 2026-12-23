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


// QA for the code page Find and Replace in Files take an ANSI file for (Encoding::detectEncoding). A letter such as
// an umlaut and the ASCII letter behind it are a valid pair in the CJK code pages, so valid pairs alone prove nothing.
//   S. text in the code page of the system stays in it, in 19 languages, from one line up to a hundred
//   C. Japanese, Chinese and Korean text is found, on a system of its own code page as well as on a Western one
//   L. so are large files, wherever the end of a sample falls in them
//   A. a file that is nearly all ASCII keeps the code page of the system
//   D. detectEncoding reports the page, and the text comes back from it
// The code page of the system is a parameter, the test runs on any Windows.
//
// Build (from src/tests):
//   cl /std:c++20 /EHsc /utf-8 /I.. encoding_detect_qa.cpp ..\Encoding.cpp advapi32.lib /Fe:encoding_detect_qa.exe
//   x86_64-w64-mingw32-g++ -std=c++20 -Wall -Wextra -static -I.. -o encoding_detect_qa.exe encoding_detect_qa.cpp ../Encoding.cpp
#include <windows.h>
#include "../Encoding.h"

#include <algorithm>
#include <cstdio>
#include <random>
#include <string>
#include <vector>

static int g_checks = 0, g_failures = 0;

static void check(const std::string& name, bool ok, const std::string& detail = {})
{
    ++g_checks;
    if (ok) return;
    if (++g_failures <= 40) std::printf("FAIL  %s  %s\n", name.c_str(), detail.c_str());
}

struct Language {
    const char* name;
    unsigned int page;
    std::vector<std::wstring> lines;
};

// Commands of an editor and a few names, as they stand in small lists and tables
static const std::vector<Language> SYSTEM_TEXTS = {
    { "German", 1252, { L"Müller;Köln", L"Jörg;Düsseldorf", L"Größe ändern", L"Schließen", L"Übersicht", L"Höhe;Länge", L"für später", L"Änderungen" } },
    { "French", 1252, { L"Créer", L"Référence", L"Caractères", L"Fenêtre", L"Numéro de série", L"Préférences", L"Français" } },
    { "Spanish", 1252, { L"Información", L"Canción;Niño", L"Español", L"Búsqueda", L"Página siguiente", L"Selección" } },
    { "Portuguese", 1252, { L"Substituição", L"Configurações", L"Seleção", L"Padrão", L"Próximo", L"Não encontrado" } },
    { "Swedish", 1252, { L"Öppna", L"Stäng fönster", L"Sök", L"Ångra", L"Ersätt", L"Nästa träff", L"Göteborg;Malmö" } },
    { "Danish", 1252, { L"Åbn", L"Søg", L"Næste", L"Større", L"Fortløbende", L"Ændringer", L"København;Århus" } },
    { "Finnish", 1252, { L"Näytä", L"Käännös", L"Tyhjennä", L"Järjestä", L"Väri", L"Työkalut" } },
    { "Polish", 1250, { L"Właściwości", L"Załaduj plik", L"Zamień", L"Następny", L"Źródło", L"Żółty", L"Łódź;Kraków" } },
    { "Czech", 1250, { L"Otevřít", L"Zavřít", L"Následující", L"Přejít", L"Příkaz", L"Dvořák;Plzeň" } },
    { "Hungarian", 1250, { L"Keresés", L"Következő", L"Beállítások", L"Törlés", L"Győr;Pécs" } },
    { "Croatian", 1250, { L"Traži", L"Riječ", L"Prečac", L"Označi", L"Šibenik;Čakovec" } },
    { "Russian", 1251, { L"Открыть файл", L"Закрыть", L"Найти далее", L"Привет", L"Заменить все", L"Настройки" } },
    { "Ukrainian", 1251, { L"Відкрити", L"Знайти далі", L"Налаштування", L"Замінити все", L"Київ;Львів" } },
    { "Greek", 1253, { L"Άνοιγμα", L"Εύρεση επόμενου", L"Αντικατάσταση", L"Κλείσιμο", L"Αθήνα;Πάτρα" } },
    { "Turkish", 1254, { L"Değiştir", L"Sonrakini bul", L"Görünüm", L"Düzen", L"İstanbul;Eskişehir" } },
    { "Hebrew", 1255, { L"פתח קובץ", L"חפש", L"החלף הכל", L"סגור", L"הגדרות" } },
    { "Estonian", 1257, { L"Näita", L"Järgmine", L"Võrdle", L"Lõpeta", L"Pärnu;Jõhvi", L"Täpsustus" } },
    { "Latvian", 1257, { L"Atvērt", L"Aizvērt", L"Nākamais", L"Meklēt", L"Rīga;Liepāja" } },
    { "Lithuanian", 1257, { L"Užverti", L"Žymėti", L"Įklijuoti", L"Peržiūra", L"Šiauliai;Panevėžys" } },
};

static const std::vector<Language> CJK_TEXTS = {
    { "Japanese", 932, { L"検索と置換", L"ファイルを開く", L"次を検索", L"すべて置換", L"ウィンドウを閉じる", L"設定の保存" } },
    { "Simplified Chinese", 936, { L"查找和替换", L"打开文件", L"关闭所有窗口", L"全部替换", L"语言设置", L"查找下一个" } },
    { "Korean", 949, { L"찾기 및 바꾸기", L"파일 열기", L"창 닫기", L"모두 바꾸기", L"설정 저장", L"다음 찾기" } },
    { "Traditional Chinese", 950, { L"尋找與取代", L"開啟檔案", L"關閉所有視窗", L"全部取代", L"語言設定", L"尋找下一個" } },
};

static std::string lineOf(const Language& l, std::mt19937& rng)
{
    return Encoding::wstringToBytes(l.lines[rng() % l.lines.size()], l.page) + "\r\n";
}

static unsigned int detect(const std::string& text, unsigned int systemPage)
{
    return Encoding::autoDetectANSICodepage(text.data(), static_cast<int>(text.size()), systemPage, {});
}

static std::string start(const std::string& text, unsigned int page)
{
    std::string shown = Encoding::bytesToUTF8(text.data(), (std::min)(text.size(), size_t(60)), page);
    std::replace(shown.begin(), shown.end(), '\r', ' ');
    std::replace(shown.begin(), shown.end(), '\n', '|');
    return shown;
}

int main()
{
    SetConsoleOutputCP(CP_UTF8);
    std::mt19937 rng(20261223);

    std::printf("=== S) text of the system ===\n");
    for (const Language& l : SYSTEM_TEXTS) {
        const int before = g_failures;
        int wrong = 0, texts = 0;
        for (const int lines : { 1, 2, 3, 5, 10, 30, 100 }) {
            for (int k = 0; k < 200; ++k) {
                std::string text;
                for (int i = 0; i < lines; ++i) text += lineOf(l, rng);
                const unsigned int page = detect(text, l.page);
                ++texts;
                if (page != l.page) ++wrong;
                check(std::string("S ") + l.name, page == l.page, "taken for " + std::to_string(page) + ": " + start(text, l.page));
            }
        }
        if (g_failures > before) std::printf("      %s: %d of %d texts wrong\n", l.name, wrong, texts);
    }

    std::printf("=== C) CJK text ===\n");
    for (const Language& l : CJK_TEXTS) {
        for (const unsigned int systemPage : { l.page, 1252u, 1251u }) {
            for (const int lines : { 3, 5, 10, 30, 100 }) {
                for (int k = 0; k < 100; ++k) {
                    std::string text;
                    for (int i = 0; i < lines; ++i) text += lineOf(l, rng);
                    const unsigned int page = detect(text, systemPage);
                    check(std::string("C ") + l.name, page == l.page, "on " + std::to_string(systemPage) + " taken for " + std::to_string(page) + ", " + std::to_string(lines) + " lines");
                }
            }
        }
    }

    std::printf("=== L) large files ===\n");
    for (const Language& l : CJK_TEXTS) {
        for (const int kilobytes : { 130, 200, 400, 900 }) {
            std::string text;
            while (text.size() < static_cast<size_t>(kilobytes) * 1024) text += lineOf(l, rng);
            for (int shift = 0; shift < 6; ++shift) {   // the samples end at another byte each time
                const unsigned int page = detect(std::string(static_cast<size_t>(shift), ' ') + text, 1252);
                check(std::string("L ") + l.name, page == l.page, std::to_string(kilobytes) + " KB, " + std::to_string(shift) + " blanks in front: taken for " + std::to_string(page));
            }
        }
    }

    std::printf("=== A) nearly all ASCII ===\n");
    for (const Language& l : CJK_TEXTS)
        check(std::string("A ") + l.name, detect(std::string(4000, 'x') + lineOf(l, rng), 1252) == 1252);
    check("A no text", detect("", 1252) == 1252);

    std::printf("=== D) detectEncoding ===\n");
    for (const Language& l : CJK_TEXTS) {
        std::string text;
        for (int i = 0; i < 40; ++i) text += lineOf(l, rng);
        const Encoding::EncodingInfo found = Encoding::detectEncoding(text.data(), text.size());
        const std::wstring wide = Encoding::bytesToWString(text, found.codepage);
        check(std::string("D ") + l.name, found.kind == Encoding::Kind::ANSI && found.codepage == l.page && Encoding::wstringToBytes(wide, found.codepage) == text);
    }

    std::printf("\n%d checks, %d failed\n", g_checks, g_failures);
    return g_failures ? 1 : 0;
}
