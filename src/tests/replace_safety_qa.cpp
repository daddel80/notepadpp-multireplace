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

// QA harness for the third guy038 follow-up round (issue #133):
//
//   1. Replace in Files and open documents: with "Use open documents
//      instead of files on disk" on, an open file is replaced in the editor
//      (saved afterwards if it was clean, left unsaved if it was dirty);
//      with the option off, dirty open files are skipped (fork prevention)
//      and reported in the summary.
//   2. "Clear all marks" also deletes bookmarks when "Bookmark matched
//      lines" is checked - N++ parity (FindReplaceDlg::clearMarks).
//   3. View-constant correction in replaceAllInOpenedDocs: NPPM_ACTIVATEDOC
//      and NPPM_GETCURRENTDOCINDEX take MAIN_VIEW(0)/SUB_VIEW(1);
//      PRIMARY_VIEW(1)/SECOND_VIEW(2) belong to NPPM_GETNBOPENFILES only.
//
// Mirrors the panel's pathKey/dirty-set logic, summary composition and
// LM.get substitution verbatim; N++'s ACTIVATEDOC/GETCURRENTDOCINDEX
// dispatch is transcribed from NppBigSwitch.cpp (2026-08-31) as decision
// tables, so a constant regression fails a test instead of shipping.
//
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined
//        -o replace_safety_qa replace_safety_qa.cpp
#include <cstdio>
#include <cwctype>
#include <string>
#include <unordered_set>
#include <vector>

// ------------------------------------------------ view constants (verbatim)
static constexpr int MAIN_VIEW = 0;
static constexpr int SUB_VIEW = 1;
static constexpr int PRIMARY_VIEW = 1;   // NPPM_GETNBOPENFILES only
static constexpr int SECOND_VIEW = 2;    // NPPM_GETNBOPENFILES only

// N++ NppBigSwitch.cpp, case NPPM_ACTIVATEDOC (transcribed):
//   whichView = (wParam != MAIN_VIEW && wParam != SUB_VIEW) ? currentView() : wParam
// and switchEditViewTo refuses invisible views (returns currentView()).
static int nppActivateDocResolvesTo(int wParam, int currentView, bool subVisible)
{
    int whichView = (wParam != MAIN_VIEW && wParam != SUB_VIEW) ? currentView : wParam;
    if (whichView == SUB_VIEW && !subVisible) return currentView; // switchEditViewTo refusal
    return whichView;
}

// N++ NppBigSwitch.cpp, case NPPM_GETCURRENTDOCINDEX (transcribed):
//   lParam == SUB_VIEW -> sub index; EVERYTHING else -> main index.
static int nppDocIndexQueryReads(int lParam) { return (lParam == SUB_VIEW) ? SUB_VIEW : MAIN_VIEW; }

// ------------------------- MIRROR: pathKey + dirty-set skip (Replace in Files)
static std::wstring pathKey(std::wstring s) {
    for (auto& c : s) c = towlower(c);
    return s;
}

struct SkipResult { size_t openUnsavedSkipped = 0; std::vector<std::wstring> processed; };

static SkipResult simulateReplaceLoop(const std::vector<std::wstring>& scanFiles,
                                      const std::vector<std::wstring>& dirtyOpen)
{
    std::unordered_set<std::wstring> dirtyOpenPaths;
    for (const auto& p : dirtyOpen) dirtyOpenPaths.insert(pathKey(p));

    SkipResult r;
    for (const auto& fp : scanFiles) {
        if (!dirtyOpenPaths.empty() && dirtyOpenPaths.count(pathKey(fp)) != 0) {
            ++r.openUnsavedSkipped;
            continue;
        }
        r.processed.push_back(fp);
    }
    return r;
}

// ----------------- MIRROR: LM.get substitution + summary composition
static std::wstring lmGet(const std::wstring& tpl, const std::vector<std::wstring>& repl) {
    std::wstring result = tpl;
    const std::wstring base = L"$REPLACE_STRING";
    for (size_t i = repl.size(); i > 0; --i) {
        const std::wstring ph = base + std::to_wstring(i);
        for (size_t p = result.find(ph); p != std::wstring::npos; p = result.find(ph, p)) {
            result.replace(p, ph.size(), repl[i - 1]); p += repl[i - 1].size();
        }
    }
    if (!repl.empty())
        for (size_t p = result.find(base); p != std::wstring::npos; p = result.find(base, p)) {
            result.replace(p, base.size(), repl[0]); p += repl[0].size();
        }
    return result;
}

// every skip reason is a guard counter and renders as one breakdown item
static const std::wstring kScanSkippedEN = L" $REPLACE_STRING1 file(s) skipped: $REPLACE_STRING2.";
static const std::wstring kSkipReadonlyEN    = L"read-only";
static const std::wstring kSkipOpenUnsavedEN = L"open with unsaved changes";

// searched-files denominator, mirrored from the status tail
static size_t searchedFiles(size_t reached, size_t guardSkips) {
    return (reached > guardSkips) ? (reached - guardSkips) : 0;
}

// --------- MIRROR: handleReplaceInFiles route decision for one file
// openDoc: open in this N++ instance; dirty: unsaved edits; resolvable: its
// tab still exists when the file's turn comes (bufID re-resolved at use time).
enum class Route { Disk, Live, SkipOpenUnsaved };
static Route replaceRoute(bool useOpenDocs, bool openDoc, bool dirty, bool resolvable) {
    if (openDoc && useOpenDocs) {
        if (resolvable) return Route::Live;
        // closed since the scan started: the disk copy is all that is left
    }
    else if (openDoc && dirty) return Route::SkipOpenUnsaved;
    return Route::Disk;
}
// Live route after a run with replacements: a clean document is saved (N++
// parity, no reload prompt), a dirty one is left for the user to save.
static bool liveRouteSaves(bool wasDirty) { return !wasDirty; }

// --------- MIRROR: Clear-all-marks bookmark decision (N++ clearMarks parity)
static bool clearAlsoDeletesBookmarks(bool bookmarkCheckboxChecked) {
    return bookmarkCheckboxChecked;   // keyed on state at clear time, like N++
}

// ----------------------------------------------------------- checks
static int failures = 0;
static void CHECK(const std::string& d, bool ok) {
    std::printf("%-4s %s\n", ok ? "PASS" : "FAIL", d.c_str());
    if (!ok) ++failures;
}

int main() {
    std::printf("=== S1 dirty-open files are skipped, case-insensitively ===\n\n");
    {
        auto r = simulateReplaceLoop(
            { L"C:\\proj\\a.txt", L"C:\\proj\\B.TXT", L"C:\\proj\\c.txt" },
            { L"c:\\PROJ\\b.txt" });
        CHECK("S1 one file skipped despite case differences",
              r.openUnsavedSkipped == 1 && r.processed.size() == 2);
        CHECK("S1 the right files survived",
              r.processed[0] == L"C:\\proj\\a.txt" && r.processed[1] == L"C:\\proj\\c.txt");
    }
    {
        auto r = simulateReplaceLoop({ L"C:\\x\\a.txt" }, {});
        CHECK("S1 no dirty docs: nothing skipped, zero-cost path",
              r.openUnsavedSkipped == 0 && r.processed.size() == 1);
    }
    {
        // unsaved "new 1" style docs have no on-disk path and never match
        auto r = simulateReplaceLoop({ L"C:\\x\\a.txt" }, { L"new 1" });
        CHECK("S1 untitled docs never collide with scanned paths",
              r.openUnsavedSkipped == 0);
    }

    std::printf("\n=== S2 summary sentence and denominator ===\n\n");
    {
        const std::wstring one = lmGet(kScanSkippedEN, { L"2", L"2 " + kSkipOpenUnsavedEN });
        CHECK("S2 open-unsaved renders as a breakdown item",
              one == L" 2 file(s) skipped: 2 open with unsaved changes.");
        const std::wstring both = lmGet(kScanSkippedEN,
            { L"3", L"1 " + kSkipReadonlyEN + L", 2 " + kSkipOpenUnsavedEN });
        CHECK("S2 read-only and open-unsaved share ONE skip sentence",
              both == L" 3 file(s) skipped: 1 read-only, 2 open with unsaved changes.");
        CHECK("S2 denominator subtracts the guard total (ro 1 + unsaved 2 + other 3)",
              searchedFiles(/*reached*/10, /*guard*/1 + 2 + 3) == 4);
        CHECK("S2 denominator clamps at zero",
              searchedFiles(2, 6) == 0);
    }

    std::printf("\n=== S5 open documents: route and save decision ===\n\n");
    {
        CHECK("S5 option on, open + dirty -> replaced in the editor, not skipped",
              replaceRoute(true, true, true, true) == Route::Live);
        CHECK("S5 option on, open + clean -> replaced in the editor",
              replaceRoute(true, true, false, true) == Route::Live);
        CHECK("S5 option on, tab closed meanwhile -> disk copy",
              replaceRoute(true, true, true, false) == Route::Disk);
        CHECK("S5 option off, open + dirty -> skipped (fork prevention)",
              replaceRoute(false, true, true, true) == Route::SkipOpenUnsaved);
        CHECK("S5 option off, open + clean -> disk",
              replaceRoute(false, true, false, true) == Route::Disk);
        CHECK("S5 not open -> disk in both modes",
              replaceRoute(true, false, false, false) == Route::Disk
              && replaceRoute(false, false, false, false) == Route::Disk);
        CHECK("S5 clean document is saved afterwards", liveRouteSaves(false));
        CHECK("S5 dirty document is left unsaved", !liveRouteSaves(true));
    }

    std::printf("\n=== S3 Clear all marks vs bookmarks (N++ clearMarks parity) ===\n\n");
    {
        CHECK("S3 checkbox checked at clear time -> bookmarks deleted too",
              clearAlsoDeletesBookmarks(true));
        CHECK("S3 checkbox unchecked -> bookmarks stay",
              !clearAlsoDeletesBookmarks(false));
    }

    std::printf("\n=== S4 view-constant semantics (transcribed from N++ sources) ===\n\n");
    {
        // The dormant bug: PRIMARY_VIEW(1) sent to ACTIVATEDOC is read as SUB_VIEW.
        CHECK("S4 PRIMARY_VIEW(1) == SUB_VIEW(1): the aliasing that caused the bug",
              PRIMARY_VIEW == SUB_VIEW);
        CHECK("S4 old code, two views visible: 'main' loop landed in the SUB view",
              nppActivateDocResolvesTo(PRIMARY_VIEW, MAIN_VIEW, true) == SUB_VIEW);
        CHECK("S4 old code, single view: worked only via the invisible-view refusal",
              nppActivateDocResolvesTo(PRIMARY_VIEW, MAIN_VIEW, false) == MAIN_VIEW);
        CHECK("S4 old code, SECOND_VIEW(2): fell back to whatever view was current",
              nppActivateDocResolvesTo(SECOND_VIEW, SUB_VIEW, true) == SUB_VIEW
              && nppActivateDocResolvesTo(SECOND_VIEW, MAIN_VIEW, true) == MAIN_VIEW);
        CHECK("S4 fixed code: MAIN_VIEW/SUB_VIEW resolve to themselves",
              nppActivateDocResolvesTo(MAIN_VIEW, SUB_VIEW, true) == MAIN_VIEW
              && nppActivateDocResolvesTo(SUB_VIEW, MAIN_VIEW, true) == SUB_VIEW);
        CHECK("S4 GETCURRENTDOCINDEX: SECOND_VIEW(2) read the MAIN index (old bug)",
              nppDocIndexQueryReads(SECOND_VIEW) == MAIN_VIEW);
        CHECK("S4 GETCURRENTDOCINDEX: SUB_VIEW(1) reads the sub index (fixed)",
              nppDocIndexQueryReads(SUB_VIEW) == SUB_VIEW);
    }

    std::printf("\n%s (%d failure%s)\n",
                failures == 0 ? "ALL CHECKS PASSED" : "CHECKS FAILED",
                failures, failures == 1 ? "" : "s");
    return failures == 0 ? 0 : 1;
}
