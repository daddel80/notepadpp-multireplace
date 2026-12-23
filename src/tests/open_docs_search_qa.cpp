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

// QA harness for "Search open documents instead of files on disk":
//
//   1. Source switch in Find in Files: files open in N++ are searched via
//      their live Scintilla document; everything else takes the disk path.
//   2. AttachedDoc / probe AddRef / DocPtrReleaser reference protocol and the
//      hidden buffer's own document (create()) - modeled against Scintilla's
//      documented semantics (CREATEDOCUMENT refs the new document once;
//      SETDOCPOINTER releases current, sets new, refs new; 0 creates a fresh one).
//   3. Visibility gate: hidden views are not probed (NPPM_ACTIVATEDOC would
//      be refused and doc state read from the wrong document).
//   4. Size-limit policy for attached documents (noteSkip -> TooLarge) and
//      its effect on the searched-files denominator.
//   5. Replace uses only dirty entries (skip), Find uses every docPtr.
//   6. Column mode in the scan loops: every file loads its delimiters with
//      loadDelimitersForScan (parse, full scan of the bound document). The
//      editor path handleDelimiterPositions is not used there: a pending
//      document switch made it rebind the scan to the active editor view.
//   7. A run that cycles tabs holds a DocCycleGuard: the switches are MR's own,
//      so no document counts as left with Flow Tabs (nothing is posted, the
//      editor ends on the user's tab) and the panel's column state survives.
//      A later real user switch still cleans the padding. Every activation
//      drops the view's flow tab stops and column styles, so the guard has to
//      rebuild them for the document it returns to.
//   8. One hidden view for all Files runs (HiddenSciGuard::create/release): Notepad++
//      keeps every Scintilla it creates for plugins until exit, its Buffer holding the
//      view's first document. Each run binds the shared view with a document of its own
//      and frees it on release; a document that failed an allocation is replaced before
//      the next fill.
//   9. Column mode around the runs: Find All reads the editor's delimiters only for the
//      editor, as Replace All does; Find All in Docs binds the view before it reads a
//      document's delimiters; Replace All in Docs checks the column data before it asks;
//      the document a run returns to gets its delimiters in its own codepage.
//  10. Loading ahead on worker threads (FileLoadPool): the pool loads the files the loop does
//      not keep for itself (documents searched or replaced live, unsaved ones Replace skips), and
//      every file ends as before: read-only, live, unsaved or from disk. A file that changed on
//      disk after a worker loaded it is loaded again and replaced once more, counted once and
//      never written over the change.
//  11. Scope of a Docs run (DocScope.h, planOpenDocsRun): the tabs to visit are decided before the
//      run from buffer path and tab color, without activating a tab, and the run visits exactly
//      those, in the order the two view loops visited them before. Name filter and tab color apply
//      together, an empty scope stops before the run, Notepad++ before 8.6.8 is not asked for
//      colors, and a document that fails ends the run in both views. The Tab color entries follow
//      the colors of Notepad++'s Apply Color menu (DocScope::colorMenuPositions).
//  12. Replace in Files finds an open document again by its buffer id (locateOpenScanDoc).
//      Notepad++ names a buffer by its address and may give a closed document's id to the next
//      one it opens, and Save As gives a document another file: the id counts only while its
//      buffer still has the file's path, otherwise the file is replaced on disk.
//  13. Replace in Open Documents takes every document once (DocScope::Plan::eachDocumentOnce), also one that
//      shows in both views, and finds it by its buffer id when its turn comes: while the run waits in the
//      debug window or an error dialog, the user can close, open and move tabs. One closed meanwhile is out,
//      even if its id has gone to a document opened since.
//
// Mirrors the panel/guard logic verbatim where mirrorable; Scintilla calls
// are replaced by a reference-counting mock that asserts protocol violations.
//
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined
//        -o open_docs_search_qa open_docs_search_qa.cpp
#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cwctype>
#include <map>
#include <memory>
#include <random>
#include <set>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "../DocScope.h"

static int failures = 0;
static void CHECK(const std::string& d, bool ok) {
    std::printf("%-4s %s\n", ok ? "PASS" : "FAIL", d.c_str());
    if (!ok) ++failures;
}

// ------------------------------------------------ Scintilla document mock
// Implements the documented semantics of SCI_GETDOCPOINTER / SCI_SETDOCPOINTER /
// SCI_ADDREFDOCUMENT / SCI_RELEASEDOCUMENT / SCI_CREATEDOCUMENT for one view.
// Documents are shared by all views (one refcount each). Asserts misuse.
struct DocSpace {
    std::map<int, int> ref;          // docId -> refcount
    std::set<int> destroyed;
    int nextId = 100;
    bool protocolError = false;
};

struct MockSci {
    std::map<int, int>& ref;
    std::set<int>& destroyed;
    int& nextId;
    bool& protocolError;
    int current = 0;

    explicit MockSci(DocSpace& s) : ref(s.ref), destroyed(s.destroyed), nextId(s.nextId), protocolError(s.protocolError) {}
    int freshDoc() { int id = nextId++; ref[id] = 0; return id; }
    void init() { current = freshDoc(); addref(current); }   // view holds its doc
    int createDocument() { int id = freshDoc(); addref(id); return id; }   // SCI_CREATEDOCUMENT: held once by the caller

    void addref(int d) {
        if (!ref.count(d) || destroyed.count(d)) { protocolError = true; return; }
        ++ref[d];
    }
    void release(int d) {
        if (!ref.count(d) || destroyed.count(d) || ref[d] <= 0) { protocolError = true; return; }
        if (--ref[d] == 0) destroyed.insert(d);
    }
    // SCI_SETDOCPOINTER: view releases current, then holds the new doc (0 = fresh).
    void setDoc(int d) {
        release(current);
        current = (d == 0) ? freshDoc() : d;
        addref(current);
    }
    int getDoc() const { return current; }
    bool alive(int d) const { return ref.count(d) && !destroyed.count(d) && ref.at(d) > 0; }
};

// -------------------------- MIRROR: HiddenSciGuard::create(), own document (in mock terms)
static int createOwnDocM(MockSci& hidden) {
    const int doc = hidden.createDocument();   // SCI_CREATEDOCUMENT
    if (!doc) return 0;
    hidden.setDoc(doc);                        // SCI_SETDOCPOINTER: the view holds it as well
    hidden.release(doc);                       // SCI_RELEASEDOCUMENT: the view alone
    return doc;
}

// -------------------------- MIRROR: AttachedDoc (HiddenSciGuard.h, in mock terms)
struct AttachedDocM {
    MockSci* g = nullptr;
    int ownDoc = 0;
    void attach(MockSci& hidden, int foreignDoc) {
        g = &hidden;
        ownDoc = g->getDoc();       // SCI_GETDOCPOINTER
        g->addref(ownDoc);          // keep ours alive
        g->setDoc(foreignDoc);      // releases ours, refs foreign
    }
    ~AttachedDocM() {
        if (!g) return;
        g->setDoc(ownDoc);          // releases foreign, refs ours
        g->release(ownDoc);         // drop keep-alive ref
    }
};

// -------------------------- MIRROR: HiddenSciGuard view sharing (create, release, setText)
// NPPM_CREATESCINTILLAHANDLE in mock terms: Notepad++ keeps every view it creates for a
// plugin until exit, its Buffer holding the view's first document (attachDefaultDoc).
struct NppPluginViewsM {
    DocSpace& space;
    std::vector<std::unique_ptr<MockSci>> views;
    explicit NppPluginViewsM(DocSpace& s) : space(s) {}
    MockSci* create() {
        views.push_back(std::make_unique<MockSci>(space));
        MockSci* v = views.back().get();
        v->init();
        v->addref(v->getDoc());   // SCI_ADDREFDOCUMENT for the Buffer
        return v;
    }
};

struct HiddenViewM {
    MockSci* sci = nullptr;
    bool busy = false;
    bool window = true;          // IsWindow
    bool intact = true;          // bufferIntact(): no failure status
    std::set<int> refusing;      // documents left with enteredModification after a bad_alloc
};

struct GuardM {
    NppPluginViewsM& npp;
    HiddenViewM& view;
    MockSci* bound = nullptr;

    bool create() {
        release();
        if (view.busy) return false;
        if (!view.sci || !view.window) {
            view = HiddenViewM{};
            view.sci = npp.create();
        }
        view.busy = true;
        bound = view.sci;
        return newDocument();
    }
    void release() {
        if (!bound) return;
        bound->setDoc(0);        // SCI_SETDOCPOINTER 0
        view.busy = false;
        bound = nullptr;
    }
    bool newDocument() { return createOwnDocM(*bound) != 0; }
    // allocFails: SCI_APPENDTEXT runs out of memory
    bool setText(bool allocFails) {
        if (!bound) return false;
        if (!view.intact && !newDocument()) return false;
        view.intact = true;      // SCI_SETSTATUS SC_STATUS_OK
        if (view.refusing.count(bound->getDoc())) return false;   // nothing inserted, length differs
        if (allocFails) { view.intact = false; view.refusing.insert(bound->getDoc()); return false; }
        return true;
    }
    ~GuardM() { release(); }
};

// -------------------------- MIRROR: source switch + probe/release policy
struct OpenScanDocM { int view; long index; bool dirty; int docPtr; };

static std::wstring openDocPathKey(std::wstring s) {
    for (auto& c : s) c = towlower(c);
    return s;
}

static const OpenScanDocM* pickSource(
    const std::unordered_map<std::wstring, OpenScanDocM>& openDocs, const std::wstring& path)
{
    if (openDocs.empty()) return nullptr;
    const auto od = openDocs.find(openDocPathKey(path));
    return (od != openDocs.end() && od->second.docPtr) ? &od->second : nullptr;
}

// Probe-side AddRef policy: only when grabDocPtrs, only non-null, one per path
// (clone in both views deduped via probeKeys).
static std::unordered_map<std::wstring, OpenScanDocM> probeM(
    MockSci& viewSci,
    const std::vector<std::pair<std::wstring, int>>& openDocsInViews,  // (key, docId), may repeat
    const std::unordered_set<std::wstring>& scanSet,
    const std::unordered_set<std::wstring>& dirtySet,
    bool grabDocPtrs)
{
    std::unordered_map<std::wstring, OpenScanDocM> result;
    std::unordered_set<std::wstring> probeKeys;
    for (const auto& [key, docId] : openDocsInViews) {
        if (key.empty() || scanSet.count(key) == 0 || !probeKeys.insert(key).second) continue;
        OpenScanDocM e{ 0, 0, dirtySet.count(key) != 0, 0 };
        if (grabDocPtrs) {
            e.docPtr = docId;
            if (e.docPtr) viewSci.addref(e.docPtr);   // keep alive; caller releases
        }
        result.emplace(key, e);
    }
    return result;
}

struct DocPtrReleaserM {
    MockSci& g;
    const std::unordered_map<std::wstring, OpenScanDocM>& m;
    ~DocPtrReleaserM() {
        for (const auto& kv : m)
            if (kv.second.docPtr) g.release(kv.second.docPtr);
    }
};

// -------------------------- MIRROR: guard skip counters + denominator
struct SkipCountersM {
    size_t binary = 0, large = 0, unreadable = 0, undecodable = 0;
    void noteTooLarge() { ++large; }
    size_t total() const { return binary + large + unreadable + undecodable; }
};
static size_t searchedFiles(size_t reached, const SkipCountersM& c) {
    return (reached > c.total()) ? (reached - c.total()) : 0;
}

// -------------------------- MIRROR: visibility gate (collectOpenScanDocs)
static bool viewIsProbed(bool handleValid, bool visible) {
    return handleValid && visible;   // if (!viewSci || !IsWindowVisible(viewSci)) continue;
}

// -------------------------- VERBATIM: name filter of the Docs runs (StringUtils, matchesDocFilter)
// PathMatchSpecW is replaced by a plain '*'/'?' glob, PathFindFileNameW by the part after the last separator.
static bool globMatch(const std::wstring& s, const std::wstring& p, size_t si = 0, size_t pi = 0) {
    while (pi < p.size()) {
        if (p[pi] == L'*') {
            for (size_t k = si; k <= s.size(); ++k)
                if (globMatch(s, p, k, pi + 1)) return true;
            return false;
        }
        if (si >= s.size()) return false;
        if (p[pi] != L'?' && towlower(p[pi]) != towlower(s[si])) return false;
        ++si; ++pi;
    }
    return si == s.size();
}
#define PathMatchSpecW(name, pat) globMatch(name, pat)

static std::wstring pathFindFileName(const std::wstring& path) {
    const size_t sep = path.find_last_of(L"\\/");
    return (sep == std::wstring::npos) ? path : path.substr(sep + 1);
}

static std::wstring trimW(const std::wstring& str) {
    const auto first = str.find_first_not_of(L" \t\r\n");
    if (first == std::wstring::npos) return L"";
    const auto last = str.find_last_not_of(L" \t\r\n");
    return str.substr(first, last - first + 1);
}

static std::vector<std::wstring> splitFilterPatterns(const std::wstring& filter) {
    std::vector<std::wstring> out;
    size_t pos = 0;
    while (pos <= filter.size()) {
        const size_t sep = filter.find(L';', pos);
        const size_t end = (sep == std::wstring::npos) ? filter.size() : sep;
        std::wstring pattern = trimW(filter.substr(pos, end - pos));
        if (!pattern.empty()) out.push_back(std::move(pattern));
        if (sep == std::wstring::npos) break;
        pos = sep + 1;
    }
    return out;
}

static bool matchesDocFilter(const std::wstring& fileName, const std::wstring& filter) {
    if (filter.empty() || filter == L"*.*" || filter == L"*") return true;
    bool hasPositivePattern = false, matchedPositive = false;
    for (const std::wstring& pattern : splitFilterPatterns(filter)) {
        if (pattern[0] == L'!') {
            std::wstring excl = pattern.substr(1);
            if (!excl.empty() && PathMatchSpecW(fileName, excl)) return false;
        }
        else {
            hasPositivePattern = true;
            if (PathMatchSpecW(fileName, pattern)) matchedPositive = true;
        }
    }
    return hasPositivePattern ? matchedPositive : true;
}

// -------------------------- MIRROR: planOpenDocsRun and the Docs loops; Notepad++ as a mock
static constexpr int MAIN_VIEW = 0, SUB_VIEW = 1;          // tab messages (ACTIVATEDOC, GETTABCOLORID, ...)
static constexpr int PRIMARY_VIEW = 1, SECOND_VIEW = 2;    // NPPM_GETNBOPENFILES only

struct TabM { std::wstring path; int color; };            // full path (tab name when unsaved), color id

struct NppTabsM {
    std::vector<TabM> tabs[2];
    bool visible[2] = { true, true };
    bool tabColors = true;                                 // Notepad++ 8.6.8 or later
    int activeView = MAIN_VIEW;
    std::ptrdiff_t activeIndex = 0;
    std::vector<std::pair<int, std::ptrdiff_t>> activations;
    int colorQueries = 0;

    std::ptrdiff_t nbOpenFiles(int nbView) const {         // NPPM_GETNBOPENFILES
        return static_cast<std::ptrdiff_t>(tabs[nbView == PRIMARY_VIEW ? MAIN_VIEW : SUB_VIEW].size());
    }
    int tabColorId(int view, std::ptrdiff_t index) {       // NPPM_GETTABCOLORID; older builds answer 0
        ++colorQueries;
        return tabColors ? tabs[view][static_cast<size_t>(index)].color : 0;
    }
    std::wstring fullPath(int view, std::ptrdiff_t index) const {   // GETBUFFERIDFROMPOS + GETFULLPATHFROMBUFFERID
        return tabs[view][static_cast<size_t>(index)].path;
    }
    void activate(int view, std::ptrdiff_t index) {        // NPPM_ACTIVATEDOC
        activations.push_back({ view, index });
        activeView = view;
        activeIndex = index;
    }
    std::wstring activeFileName() const {                  // NPPM_GETFILENAME
        return pathFindFileName(tabs[activeView][static_cast<size_t>(activeIndex)].path);
    }
};

struct PanelM { bool docsMode = true; bool allDocs = false; std::wstring filter = L"*.*"; unsigned colorMask = 0; };

// MIRROR (now): planOpenDocsRun
static DocScope::Plan planOpenDocsRunM(NppTabsM& npp, const PanelM& panel) {
    const bool limited = panel.docsMode && !panel.allDocs;
    const std::wstring filter = limited ? panel.filter : std::wstring();
    const unsigned colors = (limited && npp.tabColors) ? panel.colorMask : 0;   // tabColorsSupported()
    std::vector<int> views;
    if (npp.visible[MAIN_VIEW]) views.push_back(MAIN_VIEW);
    if (npp.visible[SUB_VIEW]) views.push_back(SUB_VIEW);
    auto tabCount = [&](int view) { return npp.nbOpenFiles((view == MAIN_VIEW) ? PRIMARY_VIEW : SECOND_VIEW); };
    auto inScope = [&](int view, std::ptrdiff_t index) {
        if (!limited) return true;
        if (colors != 0 && !DocScope::colorMatches(colors, npp.tabColorId(view, index))) return false;
        return matchesDocFilter(pathFindFileName(npp.fullPath(view, index)), filter);
    };
    return DocScope::plan(views, tabCount, inScope);
}

struct DocsRunM {
    bool stopped = false;               // "No open documents matched": no run, no dock block
    size_t searched = 0, excluded = 0;
    std::vector<std::wstring> visited;  // file names in visiting order
};

// MIRROR (now): handleFindAllInDocsButton / replaceAllInOpenedDocs - plan, stopper, one loop, restore.
// failAt: the attempt whose processing returns false (Stop, error), SIZE_MAX for none.
static DocsRunM runNowM(NppTabsM& npp, const PanelM& panel, size_t failAt = SIZE_MAX) {
    DocsRunM r;
    const DocScope::Plan scope = planOpenDocsRunM(npp, panel);
    r.excluded = scope.excluded();
    if (scope.tabs.empty()) { r.stopped = true; return r; }
    const auto start = std::make_pair(npp.activeView, npp.activeIndex);   // DocCycleGuard
    size_t attempt = 0;
    for (const DocScope::Tab& tab : scope.tabs) {
        npp.activate(tab.view, tab.index);
        if (attempt++ == failAt) break;
        r.visited.push_back(npp.activeFileName());
        ++r.searched;
    }
    npp.activate(start.first, start.second);                               // cycle.restore()
    return r;
}

// MIRROR (before): one loop per view, the name read after the activation
static DocsRunM runBeforeM(NppTabsM& npp, const PanelM& panel, size_t failAt = SIZE_MAX) {
    DocsRunM r;
    const bool filterDocs = panel.docsMode && !panel.allDocs;
    std::wstring docFilter;
    if (filterDocs) {
        docFilter = panel.filter;
        if (docFilter.empty()) docFilter = L"*.*";
    }
    const auto start = std::make_pair(npp.activeView, npp.activeIndex);
    size_t attempt = 0;
    auto one = [&](int view, std::ptrdiff_t index) {
        npp.activate(view, index);
        if (filterDocs && !matchesDocFilter(npp.activeFileName(), docFilter)) { ++r.excluded; return true; }
        if (attempt++ == failAt) return false;
        r.visited.push_back(npp.activeFileName());
        ++r.searched;
        return true;
    };
    if (npp.visible[MAIN_VIEW])
        for (std::ptrdiff_t i = 0; i < npp.nbOpenFiles(PRIMARY_VIEW); ++i)
            if (!one(MAIN_VIEW, i)) break;
    if (npp.visible[SUB_VIEW])
        for (std::ptrdiff_t i = 0; i < npp.nbOpenFiles(SECOND_VIEW); ++i)
            if (!one(SUB_VIEW, i)) break;
    npp.activate(start.first, start.second);
    return r;
}

static bool visitedOnlyScope(const NppTabsM& npp, const std::pair<int, std::ptrdiff_t>& start, size_t searched) {
    // every activation but the last (the return to the start tab) is a searched tab
    return npp.activations.size() == searched + 1 && npp.activations.back() == start;
}

int main() {
    std::printf("=== S1 source switch ===\n\n");
    {
        std::unordered_map<std::wstring, OpenScanDocM> docs;
        docs.emplace(L"c:\\p\\a.txt", OpenScanDocM{ 0, 0, true, 42 });
        docs.emplace(L"c:\\p\\b.txt", OpenScanDocM{ 0, 0, false, 0 });   // no doc ptr grabbed
        CHECK("S1 open file with docPtr -> live document, case-insensitive",
              pickSource(docs, L"C:\\P\\A.TXT") != nullptr);
        CHECK("S1 zero docPtr -> disk path", pickSource(docs, L"c:\\p\\b.txt") == nullptr);
        CHECK("S1 file not open -> disk path", pickSource(docs, L"c:\\p\\c.txt") == nullptr);
        std::unordered_map<std::wstring, OpenScanDocM> empty;
        CHECK("S1 option off / no open docs -> disk path (zero-cost)",
              pickSource(empty, L"c:\\p\\a.txt") == nullptr);
    }

    std::printf("\n=== S2 reference protocol (attach/detach/release) ===\n\n");
    {
        // Normal scan: probe -> attach -> search -> detach -> releaser.
        DocSpace docSpace;
        MockSci userView(docSpace);   userView.init();
        MockSci hidden(docSpace);     hidden.init();
        const int F = userView.getDoc();                 // user's live doc, refcount 1
        const int first = hidden.getDoc();               // the document the view was created with
        const int H = createOwnDocM(hidden);             // hidden view's own doc
        CHECK("S2 create(): the view's first document is gone, its own one held by the view alone",
              !hidden.alive(first) && hidden.getDoc() == H && hidden.ref[H] == 1);

        auto docs = probeM(userView, { { L"k", F } }, { L"k" }, {}, /*grab*/true);
        CHECK("S2 probe AddRef'd the foreign doc once", userView.ref[F] == 2);
        {
            DocPtrReleaserM rel{ userView, docs };
            {
                AttachedDocM att;
                att.attach(hidden, F);
                CHECK("S2 while attached: hidden view holds foreign, own doc kept alive",
                      hidden.getDoc() == F && hidden.alive(H));
            }
            CHECK("S2 after detach: hidden back on its own doc, foreign released by hidden",
                  hidden.getDoc() == H && userView.ref[F] == 2);
        }
        CHECK("S2 after releaser: only the user's view still holds the doc",
              userView.ref[F] == 1 && userView.alive(F));
        CHECK("S2 no protocol violations", !userView.protocolError && !hidden.protocolError);
    }
    {
        // Tab closed mid-scan while attached: doc must survive until detach+release.
        DocSpace docSpace;
        MockSci userView(docSpace);   userView.init();
        MockSci hidden(docSpace);     hidden.init();
        const int H = createOwnDocM(hidden);
        const int F = userView.getDoc();
        auto docs = probeM(userView, { { L"k", F } }, { L"k" }, {}, true);
        {
            DocPtrReleaserM rel{ userView, docs };
            AttachedDocM att;
            att.attach(hidden, F);
            userView.setDoc(0);   // user closes the tab -> view drops its ref
            CHECK("S2 tab close mid-attach: doc kept alive by probe ref + hidden view",
                  userView.alive(F));
        }
        CHECK("S2 after detach + releaser: doc destroyed exactly once, no leak",
              !userView.alive(F) && !userView.protocolError && !hidden.protocolError);
        CHECK("S2 and the hidden view is back on its own document", hidden.getDoc() == H && hidden.ref[H] == 1);
    }
    {
        // Clone open in both views: deduped -> exactly one AddRef, one release.
        DocSpace docSpace;
        MockSci userView(docSpace);   userView.init();
        const int F = userView.getDoc();
        auto docs = probeM(userView, { { L"k", F }, { L"k", F } }, { L"k" }, {}, true);
        CHECK("S2 clone in both views: one entry, one AddRef",
              docs.size() == 1 && userView.ref[F] == 2);
        { DocPtrReleaserM rel{ userView, docs }; }
        CHECK("S2 clone release balanced", userView.ref[F] == 1 && !userView.protocolError);
    }

    std::printf("\n=== S3 visibility gate ===\n\n");
    {
        CHECK("S3 visible view is probed", viewIsProbed(true, true));
        CHECK("S3 hidden view is skipped", !viewIsProbed(true, false));
        CHECK("S3 missing handle is skipped", !viewIsProbed(false, true));
    }

    std::printf("\n=== S4 size limit on attached documents ===\n\n");
    {
        SkipCountersM c;
        const size_t maxBytes = 100;
        const size_t docLen = 250;
        const bool skip = (maxBytes > 0 && docLen > maxBytes);
        if (skip) c.noteTooLarge();
        CHECK("S4 over-limit attached doc -> TooLarge skip", skip && c.large == 1);
        CHECK("S4 denominator subtracts the buffer skip", searchedFiles(10, c) == 9);
        SkipCountersM c2;
        const size_t noLimit = 0;   // getEffectiveMaxFileSize() == 0 when disabled
        CHECK("S4 limit disabled -> no skip", !(noLimit > 0 && docLen > noLimit) && c2.total() == 0);
    }

    std::printf("\n=== S5 dirty policy: Replace skips, Find attaches ===\n\n");
    {
        DocSpace docSpace;
        MockSci userView(docSpace); userView.init();
        const int F1 = userView.getDoc();
        userView.setDoc(0); const int F2 = userView.getDoc(); (void)F1;

        // Replace: grabDocPtrs=false -> dirty drives the skip set, no refs taken.
        auto rep = probeM(userView, { { L"a", F2 }, { L"b", F2 } },
                          { L"a", L"b" }, { L"a" }, /*grab*/false);
        std::unordered_set<std::wstring> dirtyOpenPaths;
        for (const auto& [key, d] : rep) if (d.dirty) dirtyOpenPaths.insert(key);
        CHECK("S5 Replace: only the dirty file is skipped",
              dirtyOpenPaths.size() == 1 && dirtyOpenPaths.count(L"a") == 1);
        CHECK("S5 Replace: no doc refs taken", userView.ref[F2] == 1);

        // Find: every open file gets a docPtr, dirty or not (N++ parity).
        auto fnd = probeM(userView, { { L"a", F2 }, { L"b", F2 } },
                          { L"a", L"b" }, { L"a" }, /*grab*/true);
        CHECK("S5 Find: clean AND dirty open files carry a docPtr",
              fnd.at(L"a").docPtr != 0 && fnd.at(L"b").docPtr != 0);
        { DocPtrReleaserM rel{ userView, fnd }; }
        CHECK("S5 Find: refs balanced after release", userView.ref[F2] == 1 && !userView.protocolError);
    }

    std::printf("\n=== S6 column mode: delimiters per file, on the scanned document ===\n\n");
    {
        // Where the panel's Scintilla calls go: the scanned document (0) or the active editor (1)
        struct PanelM { int bound = 0; bool documentSwitched = false; int scans = 0; };
        // MIRROR (before): handleDelimiterPositions(LoadAll) in the scan loop. A pending
        // document switch ran handleClearDelimiterState -> pointerToScintilla.
        auto editorPath = [](PanelM& p) {
            if (p.documentSwitched) { p.bound = 1; p.documentSwitched = false; }
            ++p.scans;
        };
        // MIRROR (now): loadDelimitersForScan - parse, scan the bound document, nothing else
        auto scanPath = [](PanelM& p) { ++p.scans; };

        PanelM before; before.documentSwitched = true;   // a tab switch since the last column operation
        editorPath(before);
        CHECK("S6 before: the first file after a tab switch was searched in the active editor (the bug)",
              before.bound == 1);
        PanelM now; now.documentSwitched = true;
        for (int file = 0; file < 3; ++file) scanPath(now);
        CHECK("S6 now: every file scanned on its own document, the switch left to the editor",
              now.bound == 0 && now.scans == 3 && now.documentSwitched);
    }

    std::printf("\n=== S7 a run cycles tabs: no document counts as left with Flow Tabs ===\n\n");
    {
        struct Panel {
            int  prevBuf = 0;                  // g_prevBufID
            std::unordered_set<int> padBufs;   // _flowTabsDocs: buffers carrying flow padding
            bool hop = false;                  // before: a hop to the document left and back
            bool cleanInProgress = false;      // before: under way,
            int  pendingCleanId = 0;           // before: to this buffer
            int  returnBufId = 0;              // before: and back to this one
            bool docSwitched = false;          // documentSwitched
            bool cycleActive = false;          // DocCycleGuard::active()
            std::unordered_set<int> marks;     // buffers with painted column highlight
            bool sorted = true;                // the user's sort state
            bool viewStops = true;             // per-line flow tab stops (view state)
            bool viewStyles = true;            // column styles, redefined per language
            int  delimMapOf = 0;               // buffer the delimiter map describes
            std::vector<int> scannedWith;      // map used per searched document
        };
        struct Editor {
            std::vector<int> tabs;
            int active = 0;
            std::vector<int> posted;           // PostMessage: LEFT, before NPPM_ACTIVATEDOC with a buffer
            int buf() const { return tabs[static_cast<size_t>(active)]; }
            int indexOf(int bufId) const {
                for (size_t i = 0; i < tabs.size(); ++i)
                    if (tabs[i] == bufId) return static_cast<int>(i);
                return -1;
            }
        };
        static constexpr int LEFT = 0;                                   // WM_FLOWTAB_LEFT
        // MIRROR: onDocumentSwitched(). The guard's early return keeps the
        // per-view undo mask (not modeled) and skips everything below it.
        auto onDocumentSwitched = [](Editor& ed, Panel& p) {
            if (p.cycleActive) return;
            const int cur = ed.buf();
            if (p.prevBuf == 0) p.prevBuf = cur;
            const bool left = p.prevBuf != cur && p.padBufs.count(p.prevBuf) != 0;
            if (!p.hop && left) {
                ed.posted.push_back(LEFT);
                return;
            }
            if (p.cleanInProgress && p.pendingCleanId == cur) {          // before, at the document left
                p.padBufs.erase(cur);
                p.cleanInProgress = false;
                p.pendingCleanId = 0;
                ed.posted.push_back(p.returnBufId);
                return;
            }
            if (!p.cleanInProgress && left) {                            // before, at the first switch
                p.returnBufId = cur;
                p.pendingCleanId = p.prevBuf;
                p.cleanInProgress = true;
                ed.posted.push_back(p.prevBuf);
                return;
            }
            p.docSwitched = true;                                        // arrival
            p.marks.erase(cur);
            p.sorted = false;
            p.prevBuf = cur;
        };
        auto activate = [&](Editor& ed, Panel& p, int index) {
            ed.active = index;
            p.viewStops = false;               // SCI_SETDOCPOINTER + defineDocType
            p.viewStyles = false;
            onDocumentSwitched(ed, p);
        };
        // MIRROR: cleanLeftDocument()
        auto cleanLeftDocument = [&](Editor& ed, Panel& p) {
            const int cur = ed.buf(), index = ed.active;
            if (p.prevBuf == cur) return;
            const int leftIndex = ed.indexOf(p.prevBuf);
            if (leftIndex >= 0 && p.padBufs.count(p.prevBuf) != 0) {
                p.cycleActive = true;                            // DocCycleGuard
                activate(ed, p, leftIndex);
                p.padBufs.erase(p.prevBuf);
                activate(ed, p, index);
                p.cycleActive = false;
            }
            p.prevBuf = cur;
            onDocumentSwitched(ed, p);
        };
        auto drain = [&](Editor& ed, Panel& p) {                 // message loop
            while (!ed.posted.empty()) {
                const int target = ed.posted.front();
                ed.posted.erase(ed.posted.begin());
                if (target == LEFT) { cleanLeftDocument(ed, p); continue; }
                const int idx = ed.indexOf(target);
                if (idx >= 0) activate(ed, p, idx);
            }
        };
        // MIRROR (before): handleDelimiterPositions(LoadAll) rescans only when the
        // switch flagged a new document (clear -> empty map) or the map is empty.
        auto loadEditorPath = [](Panel& p, int cur) {
            if (p.docSwitched) { p.delimMapOf = 0; p.docSwitched = false; }
            if (p.delimMapOf == 0) p.delimMapOf = cur;
            p.scannedWith.push_back(p.delimMapOf);
        };
        // MIRROR (now): loadDelimitersForScan always scans the bound document
        auto loadScanPath = [](Panel& p, int cur) {
            p.delimMapOf = cur;
            p.scannedWith.push_back(cur);
        };
        // MIRROR: restoreColumnVisuals() in the guard's restore
        auto restoreVisuals = [](Panel& p) {
            if (!p.padBufs.empty()) p.viewStops = true;
            if (!p.marks.empty()) p.viewStyles = true;
        };
        auto run = [&](Editor& ed, Panel& p, bool gated, bool rebuild = true) {
            const int savedIdx = ed.active;
            p.cycleActive = gated;                               // DocCycleGuard
            for (size_t i = 0; i < ed.tabs.size(); ++i) {
                activate(ed, p, static_cast<int>(i));
                if (gated) loadScanPath(p, ed.buf()); else loadEditorPath(p, ed.buf());
            }
            activate(ed, p, savedIdx);                           // cycle.restore()
            if (gated && rebuild) restoreVisuals(p);
            p.cycleActive = false;
            drain(ed, p);
        };

        // The user sits on the last tab: flow padding on, column highlight painted, sorted
        const std::vector<int> tabs{ 11, 22, 33 };
        Editor edB{ tabs, 2, {} };
        Panel  pB;
        pB.hop = true;
        pB.prevBuf = 33; pB.padBufs = { 33 }; pB.marks = { 33 }; pB.delimMapOf = 33;
        run(edB, pB, /*gated=*/false);
        CHECK("S7 before: the run ends on the first tab, not the user's",
              edB.buf() == 11);
        CHECK("S7 before: two documents were searched with a foreign delimiter map",
              pB.scannedWith == std::vector<int>({ 33, 22, 22 }));
        CHECK("S7 before: highlight, sort state and padding of the user's document are gone",
              pB.marks.empty() && !pB.sorted && pB.padBufs.empty());

        Editor edN{ tabs, 2, {} };
        Panel  pN;
        pN.prevBuf = 33; pN.padBufs = { 33 }; pN.marks = { 33 }; pN.delimMapOf = 33;
        run(edN, pN, /*gated=*/true);
        CHECK("S7 now: nothing was posted, the run ends on the user's tab",
              edN.posted.empty() && edN.buf() == 33);
        CHECK("S7 now: every document was searched with its own delimiters",
              pN.scannedWith == tabs);
        CHECK("S7 now: highlight, sort state and padding of the user's document survive",
              pN.marks.count(33) == 1 && pN.sorted && pN.padBufs.count(33) == 1);
        CHECK("S7 now: the run left no document switch behind",
              pN.prevBuf == 33 && !pN.docSwitched);

        // Without the rebuild the flags would lie: padding in the text, no stops
        Editor edL{ tabs, 2, {} };
        Panel  pL;
        pL.prevBuf = 33; pL.padBufs = { 33 }; pL.marks = { 33 }; pL.delimMapOf = 33;
        run(edL, pL, /*gated=*/true, /*rebuild=*/false);
        CHECK("S7 trap: padding kept but stops and styles dropped by the cycle",
              pL.padBufs.count(33) == 1 && !pL.viewStops && !pL.viewStyles);
        CHECK("S7 now: stops and styles are rebuilt for the document returned to",
              pN.viewStops && pN.viewStyles);

        // A real switch still cleans the padding of the document left
        activate(edN, pN, 0);
        drain(edN, pN);
        CHECK("S7 now: a later user switch still cleans the padding, the user stays where he went",
              pN.padBufs.empty() && edN.buf() == 11 && pN.docSwitched && pN.prevBuf == 11);
    }

    std::printf("\n=== S8 one hidden view for all Files runs ===\n\n");
    {
        auto aliveDocs = [](const DocSpace& s) {
            int n = 0;
            for (const auto& [id, r] : s.ref) if (r > 0 && !s.destroyed.count(id)) ++n;
            return n;
        };

        // Before: a view per run, its window destroyed at the end
        DocSpace oldSpace;
        NppPluginViewsM oldNpp(oldSpace);
        for (int run = 0; run < 3; ++run) {
            MockSci* v = oldNpp.create();
            createOwnDocM(*v);
            v->release(v->getDoc());   // DestroyWindow: the view drops its document
        }
        CHECK("S8 before: three runs left three views and their first documents with Notepad++",
              oldNpp.views.size() == 3 && aliveDocs(oldSpace) == 3);

        // Now: one view, a document per run
        DocSpace space;
        NppPluginViewsM npp(space);
        HiddenViewM view;
        std::vector<int> runDocs;
        bool ownDocs = true;
        for (int run = 0; run < 3; ++run) {
            GuardM g{ npp, view };
            ownDocs = g.create() && ownDocs;
            runDocs.push_back(g.bound->getDoc());
            ownDocs = ownDocs && g.bound->ref[runDocs.back()] == 1;
        }
        bool freed = true;
        for (int d : runDocs) freed = freed && space.destroyed.count(d) == 1;
        CHECK("S8 now: every run binds the view with a document of its own, held by the view alone", ownDocs);
        CHECK("S8 now: three runs, one view, every run's document freed after the run",
              npp.views.size() == 1 && freed && runDocs[0] != runDocs[1] && runDocs[1] != runDocs[2]);
        CHECK("S8 now: only the Buffer's first document and the idle view's empty one remain",
              aliveDocs(space) == 2 && !view.busy && !space.protocolError);

        {
            GuardM outer{ npp, view };
            outer.create();
            {
                GuardM inner{ npp, view };
                CHECK("S8 now: a second run while one is active is refused, Notepad++ creates no view",
                      !inner.create() && npp.views.size() == 1);
            }
            CHECK("S8 now: the refused guard leaves the active run's lease alone", view.busy && outer.bound);
        }

        // Out of memory while filling: Scintilla refuses every later change to that document
        auto oldSetText = [](GuardM& g, bool allocFails) {
            g.view.intact = true;
            if (g.view.refusing.count(g.bound->getDoc())) return false;
            if (allocFails) { g.view.intact = false; g.view.refusing.insert(g.bound->getDoc()); return false; }
            return true;
        };
        {
            GuardM g{ npp, view };
            g.create();
            const bool failed = !oldSetText(g, true);
            CHECK("S8 before: after a failed fill every later file counted as too large",
                  failed && !oldSetText(g, false) && !oldSetText(g, false));
        }
        {
            GuardM g{ npp, view };
            g.create();
            const bool failed = !g.setText(true);
            const int broken = g.bound->getDoc();
            CHECK("S8 now: the next fill gets a fresh document and succeeds",
                  failed && g.setText(false) && g.bound->getDoc() != broken && g.setText(false));
            CHECK("S8 now: the broken document is freed", space.destroyed.count(broken) == 1);
        }

        view.window = false;   // Notepad++ exiting
        {
            GuardM g{ npp, view };
            CHECK("S8 now: a lost window is replaced by a new view", g.create() && npp.views.size() == 2);
        }
        CHECK("S8 no protocol violations", !space.protocolError && !oldSpace.protocolError);
    }

    std::printf("\n=== S9 column mode around the runs ===\n\n");
    {
        // The editor's column state; spec stands for columns, delimiter and quote character
        struct EditorM {
            std::string panelSpec = "1";     // what the panel fields say
            std::string parsedSpec;          // columnDelimiterData
            std::string highlightedSpec;     // what the editor shows
            bool highlight = true;           // column highlight on
            bool documentSwitched = false;
            bool stale = false, positionsEmpty = true;
            int scans = 0, clears = 0;
        };
        // MIRROR: handleDelimiterPositions(LoadAll)
        auto loadAll = [](EditorM& e) {
            if (e.documentSwitched) { ++e.clears; e.positionsEmpty = true; e.stale = false; e.documentSwitched = false; }
            const bool changed = e.parsedSpec != e.panelSpec;
            e.parsedSpec = e.panelSpec;
            if (changed || e.stale || e.positionsEmpty) {
                ++e.scans;
                e.stale = e.positionsEmpty = false;
                if (e.highlight) e.highlightedSpec = e.panelSpec;
            }
        };
        // MIRROR: handleFindInFiles in column mode: the fields once, delimiters per file, ColumnLayout::discard
        auto filesRun = [](EditorM& e) { e.parsedSpec = e.panelSpec; e.positionsEmpty = true; e.stale = true; };
        enum class Mode { Editor, Docs, Files };
        // MIRROR: IDC_FIND_ALL_BUTTON and IDC_REPLACE_ALL_BUTTON, editor's delimiters read before the run?
        auto findAllBefore = [](Mode) { return true; };
        auto findAllNow = [](Mode m) { return m == Mode::Editor; };
        auto replaceAll = [](Mode m) { return m == Mode::Editor; };
        bool differed = false, same = true;
        for (Mode m : { Mode::Editor, Mode::Docs, Mode::Files }) {
            differed = differed || findAllBefore(m) != replaceAll(m);
            same = same && findAllNow(m) == replaceAll(m);
        }
        CHECK("S9 before: Find All read the editor's delimiters before Files and Docs runs, Replace All did not", differed);
        CHECK("S9 now: Find All and Replace All read them for the editor only", same);

        // Column spec changed with highlight on, then Find All in Files, then Find Next in the editor
        auto session = [&](bool before, std::string& afterFindAll) {
            EditorM e;
            loadAll(e);                       // an earlier column action: editor scanned, spec 1 shown
            e.panelSpec = "2";
            e.documentSwitched = true;        // and a tab switch since then
            const int scans0 = e.scans;
            if (before) loadAll(e);
            filesRun(e);
            afterFindAll = e.highlightedSpec;
            loadAll(e);                       // Find Next
            e.scans -= scans0;
            return e;
        };
        std::string shownBefore, shownNow;
        const EditorM b = session(true, shownBefore), n = session(false, shownNow);
        CHECK("S9 before: the editor was scanned twice, once for nothing", b.scans == 2);
        CHECK("S9 now: the editor is scanned once, at the next editor action", n.scans == 1);
        CHECK("S9 now: the tab switch is cleaned up once, as before", b.clears == 1 && n.clears == 1);
        CHECK("S9 now: after the next editor action the state is the same as before",
              n.highlightedSpec == b.highlightedSpec && n.parsedSpec == b.parsedSpec && n.stale == b.stale
              && n.positionsEmpty == b.positionsEmpty && n.documentSwitched == b.documentSwitched);
        CHECK("S9 now: the only visible difference: the new columns show at the next editor action, not right after Find All",
              shownBefore == "2" && shownNow == "1");

        // Find All in Docs: whose delimiters are read, with and without Notepad++ rebinding on activation
        struct ViewsM { int bound = 0; int active = 0; };
        auto activate = [](ViewsM& v, int view, bool notifies) { v.active = view; if (notifies) v.bound = view; };   // NPPM_ACTIVATEDOC
        auto docBefore = [](ViewsM& v, int view) { const int read = v.bound; v.bound = view; return read; };   // load, then bindToView
        auto docNow = [](ViewsM& v, int view) { v.bound = view; return v.bound; };                             // bindToView, then load
        bool beforeNeedsNotify = true, nowAlways = true;
        for (bool notifies : { true, false }) {
            ViewsM vb, vn;
            activate(vb, 1, notifies);
            activate(vn, 1, notifies);
            beforeNeedsNotify = beforeNeedsNotify && ((docBefore(vb, 1) == vb.active) == notifies);
            nowAlways = nowAlways && docNow(vn, 1) == vn.active;
        }
        CHECK("S9 before: Find All in Docs read the right document only thanks to the rebinding on activation", beforeNeedsNotify);
        CHECK("S9 now: it reads the activated document in any case, as Replace All in Docs", nowAlways);

        // Replace All in Docs with invalid column data
        struct StatusM { int asked = 0; std::string status; };
        auto replaceDocsBefore = [](StatusM& s) {
            ++s.asked;                                           // MessageBox confirm, user says OK
            s.status = "Column data or delimiter data is missing";   // first document: loadDelimitersForScan
            s.status = "Replace in documents: 0 occurrences replaced.";
        };
        auto replaceDocsNow = [](StatusM& s) {
            s.status = "Column data or delimiter data is missing";   // validateDelimiterData before the question
        };
        StatusM sb, sn;
        replaceDocsBefore(sb);
        replaceDocsNow(sn);
        CHECK("S9 before: asked first, then the summary hid the error", sb.asked == 1 && sb.status.rfind("Replace in documents", 0) == 0);
        CHECK("S9 now: not asked, the error stays", sn.asked == 0 && sn.status == "Column data or delimiter data is missing");

        // Back on the user's tab after the run: the delimiter U+00A7 in the bytes of each codepage
        auto delimBytes = [](bool utf8) { return utf8 ? std::string("\xC2\xA7") : std::string("\xA7"); };
        auto countIn = [](const std::string& text, const std::string& d) {
            int n = 0;
            for (size_t p = text.find(d); p != std::string::npos; p = text.find(d, p + d.size())) ++n;
            return n;
        };
        const std::string userTab = "a\xA7" "b\xA7" "c";   // ANSI
        std::string parsed;
        for (bool utf8 : { false, true, true }) parsed = delimBytes(utf8);   // the run: the user's tab, then two UTF-8 tabs
        // MIRROR (before): restoreColumnVisuals scanned with the bytes converted last
        const int foundBefore = countIn(userTab, parsed);
        // MIRROR (now): restoreColumnVisuals -> loadDelimitersForScan, converted for the bound tab
        parsed = delimBytes(false);
        const int foundNow = countIn(userTab, parsed);
        CHECK("S9 before: back on the ANSI tab, the UTF-8 bytes of the last tab found no delimiter", foundBefore == 0);
        CHECK("S9 now: converted again for the tab returned to, both delimiters are found", foundNow == 2);
    }

    std::printf("\n=== S10 loading ahead on worker threads ===\n\n");
    {
        // A file of the run: open in Notepad++ (and how), read-only on disk
        struct FileM { bool open, dirty, closedSince, readOnly; };
        enum class End { ReadOnly, Live, Unsaved, Disk };
        std::vector<FileM> files;
        for (int bits = 0; bits < 16; ++bits) {
            const bool open = bits & 1;
            files.push_back({ open, open && (bits & 2), open && (bits & 4), (bits & 8) != 0 });
        }

        // MIRROR (before): handleReplaceInFiles, read-only checked first for every file
        auto replaceBefore = [](const FileM& f, bool liveDocs) {
            if (f.readOnly) return End::ReadOnly;
            if (f.open && liveDocs) return f.closedSince ? End::Disk : End::Live;
            if (f.open && f.dirty) return End::Unsaved;
            return End::Disk;
        };
        // MIRROR (now): loopOnly keeps live and unsaved documents with the loop, which checks them for
        // read-only itself; a worker checks the files it loads (FileLoad::Options::skipReadOnly)
        auto replaceNow = [](const FileM& f, bool liveDocs) {
            const bool ahead = !(f.open && (liveDocs || f.dirty));
            if (!ahead && f.readOnly) return End::ReadOnly;
            if (f.open && liveDocs) return f.closedSince ? End::Disk : End::Live;
            if (f.open && f.dirty) return End::Unsaved;
            return (ahead && f.readOnly) ? End::ReadOnly : End::Disk;
        };
        // MIRROR: handleFindInFiles, liveDoc with "Use open documents" on and off
        auto findBefore = [](const FileM& f, bool live) { return (f.open && live) ? End::Live : End::Disk; };
        auto findNow = [](const FileM& f, bool live) { const bool ahead = !(f.open && live); return ahead ? End::Disk : End::Live; };

        bool replaceSame = true, findSame = true;
        for (bool option : { false, true })
            for (const FileM& f : files) {
                replaceSame = replaceSame && replaceBefore(f, option) == replaceNow(f, option);
                findSame = findSame && findBefore(f, option) == findNow(f, option);
            }
        CHECK("S10 Replace: every file ends as before (read-only, live, unsaved, from disk), option on and off", replaceSame);
        CHECK("S10 Find: open documents live, the other files from the pool, option on and off", findSame);

        // MIRROR: replaceInFile and the loop's second try
        struct RunM { int replaced = 0, counted = 0, written = 0; bool aborted = false; };
        auto replaceInFile = [](RunM& r, bool modifies, bool changedOnDisk, bool aborts) {
            ++r.replaced;
            if (aborts) r.aborted = true;
            if (modifies && changedOnDisk) return false;   // FileLoad::unchangedSince before writing
            ++r.counted;                                   // RunResult::add
            if (modifies) ++r.written;
            return true;
        };
        auto loop = [&](bool ahead, bool modifies, bool changedOnDisk, bool aborts) {
            RunM r;
            if (!replaceInFile(r, modifies, ahead && changedOnDisk, aborts) && !r.aborted)
                replaceInFile(r, modifies, false, false);  // loaded again on the UI thread
            return r;
        };
        const RunM plain = loop(true, true, false, false);
        const RunM changed = loop(true, true, true, false);
        const RunM nothingToWrite = loop(true, false, true, false);
        const RunM canceled = loop(true, true, true, true);
        const RunM serial = loop(false, true, true, false);
        CHECK("S10 loaded ahead, unchanged on disk: replaced, counted and written once", plain.replaced == 1 && plain.counted == 1 && plain.written == 1);
        CHECK("S10 changed on disk since: loaded again and replaced once more, counted and written once",
              changed.replaced == 2 && changed.counted == 1 && changed.written == 1);
        CHECK("S10 changed on disk, but the replacement changes nothing: nothing to write, counted once",
              nothingToWrite.replaced == 1 && nothingToWrite.counted == 1 && nothingToWrite.written == 0);
        CHECK("S10 changed on disk and the run canceled: not written over the change, no second try",
              canceled.replaced == 1 && canceled.written == 0);
        CHECK("S10 loaded on the UI thread (LoadThreads=0): as before, no check", serial.replaced == 1 && serial.written == 1);
    }

    std::printf("\n=== S11 scope of a Docs run: decided before the run, name filter and tab color ===\n\n");
    {
        using namespace DocScope;
        constexpr int NPP = 5;                                                     // the colors of Notepad++ today
        bool roundTrip = true;
        for (int c = 0; c < choiceCount(NPP); ++c) roundTrip = roundTrip && choiceFromMask(maskFromChoice(c, NPP), NPP) == c;
        CHECK("S11 dropdown: every entry maps to its mask and back", roundTrip);
        CHECK("S11 dropdown: Any = 0, Marked = every color, Color 1 = id 0, Color 5 = id 4, seven entries",
              maskFromChoice(CHOICE_ANY, NPP) == 0 && maskFromChoice(CHOICE_MARKED, NPP) == ALL_COLORS
              && maskFromChoice(2, NPP) == 1u && maskFromChoice(6, NPP) == 16u && choiceCount(NPP) == 7);
        bool swatchIsMask = true;
        for (int c = 0; c < choiceCount(NPP); ++c)
            if (colorFromChoice(c, NPP) >= 0) swatchIsMask = swatchIsMask && maskFromChoice(c, NPP) == 1u << colorFromChoice(c, NPP);
        CHECK("S11 dropdown: the swatch of a color entry is the color its mask selects", swatchIsMask);
        CHECK("S11 dropdown: no single color for Any, Marked and out-of-range choices",
              colorFromChoice(CHOICE_ANY, NPP) == -1 && colorFromChoice(CHOICE_MARKED, NPP) == -1
              && colorFromChoice(-1, NPP) == -1 && colorFromChoice(choiceCount(NPP), NPP) == -1
              && colorFromChoice(2, NPP) == 0 && colorFromChoice(6, NPP) == 4);
        CHECK("S11 dropdown: a sixth color of Notepad++ is an eighth entry with id 5, mask and back",
              choiceCount(6) == 8 && colorFromChoice(7, 6) == 5 && maskFromChoice(7, 6) == 32u
              && choiceFromMask(32u, 6) == 7 && colorFromChoice(7, NPP) == -1);
        CHECK("S11 dropdown: no colors leave Any and Marked, counts stay within 0 to 32",
              choiceCount(0) == 2 && colorFromChoice(2, 0) == -1 && maskFromChoice(CHOICE_MARKED, 0) == ALL_COLORS
              && choiceCount(-3) == 2 && choiceCount(99) == 2 + MAX_COLORS
              && maskFromChoice(2 + 31, 99) == 0x80000000u && choiceFromMask(0x80000000u, 99) == 2 + 31);
        CHECK("S11 INI: several colors are Marked, 31 of five colors too, and Marked comes back from the INI's -1",
              choiceFromMask(31u, NPP) == CHOICE_MARKED && choiceFromMask(3u, NPP) == CHOICE_MARKED
              && choiceFromMask(static_cast<unsigned>(static_cast<int>(ALL_COLORS)), NPP) == CHOICE_MARKED
              && static_cast<int>(ALL_COLORS) == -1);
        CHECK("S11 INI: a color past the list, out-of-range choices and CB_ERR fall back to Any",
              choiceFromMask(1u << 5, NPP) == CHOICE_ANY && choiceFromMask(0x80000000u, NPP) == CHOICE_ANY
              && maskFromChoice(-1, NPP) == 0 && maskFromChoice(choiceCount(NPP), NPP) == 0);
        CHECK("S11 colors: mask 0 takes every tab, an uncolored one too",
              colorMatches(0, -1) && colorMatches(0, 0) && colorMatches(0, 4));
        CHECK("S11 colors: Marked takes every color id, one Notepad++ adds later too, never an uncolored tab",
              colorMatches(ALL_COLORS, 0) && colorMatches(ALL_COLORS, 4) && colorMatches(ALL_COLORS, 5)
              && colorMatches(ALL_COLORS, 31) && !colorMatches(ALL_COLORS, -1) && !colorMatches(ALL_COLORS, 32));
        CHECK("S11 colors: one color takes only its id",
              colorMatches(maskFromChoice(3, NPP), 1) && !colorMatches(maskFromChoice(3, NPP), 0)
              && !colorMatches(maskFromChoice(3, NPP), -1));

        // Notepad++'s View > Tab menu with the ids of its menuCmdID.h: 1st to 9th Tab, First, Last, Next and
        // Previous Tab, the four moves, then Apply Color 1 to 5 with their samples and Remove Color
        constexpr unsigned C1 = 44111, C5 = 44115, NONE = 44110, SEP = 0;
        auto tabMenu = [&](bool samples) {
            std::vector<ColorMenuItem> items;
            for (unsigned id = 44086; id <= 44094; ++id) items.push_back({ id, false, false });
            items.push_back({ SEP, true, false });
            for (const unsigned id : { 44116u, 44117u, 44095u, 44096u }) items.push_back({ id, false, false });
            items.push_back({ SEP, true, false });
            for (const unsigned id : { 10005u, 10006u, 44098u, 44099u }) items.push_back({ id, false, false });
            items.push_back({ SEP, true, false });
            for (unsigned id = C1; id <= C5; ++id) items.push_back({ id, false, samples });
            items.push_back({ NONE, false, false });
            return items;
        };
        auto positions = [&](const std::vector<ColorMenuItem>& items) { return colorMenuPositions(items, C1, C5, NONE); };
        const std::vector<size_t> today = positions(tabMenu(true));
        CHECK("S11 menu: the five Apply Color items of Notepad++ in their order, Remove Color left out",
              today == std::vector<size_t>({ 20, 21, 22, 23, 24 }));
        CHECK("S11 menu: without samples the five known ids still count",
              positions(tabMenu(false)) == today);
        std::vector<ColorMenuItem> sixth = tabMenu(true);
        sixth.insert(sixth.begin() + 25, { 44200, false, true });                     // after Color 5
        std::vector<ColorMenuItem> sixthLast = tabMenu(true);
        sixthLast.push_back({ 44200, false, true });                                  // after Remove Color
        CHECK("S11 menu: a color Notepad++ adds with a sample of its own joins the list, before or after Remove Color",
              positions(sixth) == std::vector<size_t>({ 20, 21, 22, 23, 24, 25 })
              && positions(sixthLast) == std::vector<size_t>({ 20, 21, 22, 23, 24, 26 }));
        std::vector<ColorMenuItem> moreItems = tabMenu(true);
        moreItems.push_back({ SEP, true, false });
        moreItems.push_back({ 44300, false, true });
        std::vector<ColorMenuItem> plainItem = tabMenu(true);
        plainItem.insert(plainItem.begin() + 25, { 44301, false, false });
        plainItem.push_back({ 44302, false, true });
        std::vector<ColorMenuItem> subMenu = tabMenu(true);
        subMenu.insert(subMenu.begin() + 23, { 0, true, true });
        CHECK("S11 menu: the list ends at a separator, a submenu or an item without sample and unknown id",
              positions(moreItems) == today && positions(plainItem) == today
              && positions(subMenu) == std::vector<size_t>({ 20, 21, 22 }));
        std::vector<ColorMenuItem> sampleBefore = tabMenu(true);
        sampleBefore[3].sample = true;
        CHECK("S11 menu: an item before Apply Color 1 never counts, even with a sample", positions(sampleBefore) == today);
        std::vector<ColorMenuItem> noColors = tabMenu(true);
        noColors.erase(noColors.begin() + 20, noColors.begin() + 25);
        CHECK("S11 menu: no Apply Color 1, no colors; an empty menu, none either",
              positions(noColors).empty() && positions({}).empty());
        std::vector<ColorMenuItem> many = { { C1, false, true } };
        for (unsigned i = 0; i < 40; ++i) many.push_back({ 45000 + i, false, true });
        CHECK("S11 menu: at most 32 colors, the room of the mask", positions(many).size() == static_cast<size_t>(MAX_COLORS));
        CHECK("S11 version gate: 8.6.8 and later (zero-padded), 8.5.4 and 8.6.7 not",
              tabColorsAvailable(8, 680) && tabColorsAvailable(8, 964) && tabColorsAvailable(9, 0)
              && !tabColorsAvailable(8, 679) && !tabColorsAvailable(8, 540) && !tabColorsAvailable(7, 999));

        // The editor of the scenarios: main view and sub view, colors 0 to 4, -1 for none
        auto editor = [] {
            NppTabsM npp;
            npp.tabs[MAIN_VIEW] = { { L"C:\\src\\a.cpp", 0 }, { L"C:\\src\\b.cpp", -1 }, { L"C:\\doc\\c.txt", 1 },
                                    { L"new 1", 1 }, { L"C:\\src\\d.h", 0 } };
            npp.tabs[SUB_VIEW] = { { L"C:\\doc\\e.txt", -1 }, { L"C:\\src\\a.cpp", 0 } };   // a.cpp cloned
            npp.activeView = MAIN_VIEW;
            npp.activeIndex = 1;                                                           // the user's tab: b.cpp, no color
            return npp;
        };
        auto names = [](const DocsRunM& r) {
            std::wstring s;
            for (const auto& v : r.visited) s += (s.empty() ? L"" : L",") + v;
            return s;
        };

        {
            NppTabsM npp = editor();
            PanelM p; p.colorMask = maskFromChoice(3, NPP);                                // Color 2 = id 1
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 tab color only: the green tabs, saved and unsaved", names(r) == L"c.txt,new 1" && r.excluded == 5);
        }
        {
            NppTabsM npp = editor();
            PanelM p; p.colorMask = maskFromChoice(2, NPP); p.filter = L"*.cpp";           // Color 1 and *.cpp
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 tab color and name filter apply together (clone counted per view)",
                  names(r) == L"a.cpp,a.cpp" && r.searched == 2 && r.excluded == 5);
        }
        {
            NppTabsM npp = editor();
            PanelM p; p.colorMask = ALL_COLORS;                                           // Marked (any color)
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 Marked: every colored tab, no uncolored one", names(r) == L"a.cpp,c.txt,new 1,d.h,a.cpp");
            CHECK("S11 the user's tab is outside the scope: never activated in the run, the editor returns to it",
                  visitedOnlyScope(npp, { MAIN_VIEW, 1 }, r.searched) && npp.activeView == MAIN_VIEW && npp.activeIndex == 1);
        }
        {
            NppTabsM npp = editor();
            PanelM p; p.colorMask = maskFromChoice(3, NPP); p.filter = L"*.txt";
            CHECK("S11 unsaved tab: its name is its tab name ('new 1' fails *.txt)", names(runNowM(npp, p)) == L"c.txt");
            NppTabsM npp2 = editor();
            p.filter = L"new*";
            CHECK("S11 unsaved tab: 'new*' takes it", names(runNowM(npp2, p)) == L"new 1");
        }
        {
            NppTabsM npp = editor();
            PanelM p; p.colorMask = maskFromChoice(6, NPP);                                // Color 5: none
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 empty scope: stopped before the run, no tab activated", r.stopped && npp.activations.empty() && r.excluded == 7);
        }
        {
            NppTabsM npp = editor();
            npp.tabColors = false;                                                         // before 8.6.8
            PanelM p; p.colorMask = maskFromChoice(3, NPP);
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 Notepad++ before 8.6.8: no color asked, the color is ignored",
                  npp.colorQueries == 0 && r.searched == 7 && r.excluded == 0);
        }
        {
            NppTabsM npp = editor();
            PanelM p; p.allDocs = true; p.filter = L"*.md"; p.colorMask = ALL_COLORS;
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 'All documents': neither filter nor color, no color asked",
                  r.searched == 7 && r.excluded == 0 && npp.colorQueries == 0);
        }
        {
            NppTabsM npp = editor();
            npp.visible[SUB_VIEW] = false;
            PanelM p; p.colorMask = ALL_COLORS;
            const DocsRunM r = runNowM(npp, p);
            CHECK("S11 hidden sub view: its tabs are neither visited nor counted",
                  names(r) == L"a.cpp,c.txt,new 1,d.h" && r.searched + r.excluded == 5);
        }
        {
            NppTabsM before = editor(), now = editor();
            PanelM p;
            const DocsRunM b = runBeforeM(before, p, 1), n = runNowM(now, p, 1);
            CHECK("S11 a failed document ends the run in both views (before, the sub view went on)",
                  n.searched == 1 && b.searched == 1 + 2);
        }

        // Before and now visit the same tabs in the same order whenever no color is chosen
        std::mt19937 rng(11);
        std::uniform_int_distribution<int> count(0, 6), pick(0, 4), coin(0, 1);
        const std::wstring names5[5] = { L"x.cpp", L"y.txt", L"z.log", L"new 3", L"w.h" };
        const std::wstring filters[6] = { L"", L"*.*", L"*.cpp; *.h", L"*.*; !*.log", L"*.md", L"new*" };
        int sameOrder = 0, scenarios = 0, stopOk = 0, stops = 0, onlyScope = 0;
        for (int t = 0; t < 3000; ++t) {
            NppTabsM base;
            for (int v = 0; v < 2; ++v) {
                const int n = count(rng);
                for (int i = 0; i < n; ++i)
                    base.tabs[v].push_back({ L"C:\\d" + std::to_wstring(i) + L"\\" + names5[pick(rng)], pick(rng) - 1 });
            }
            if (base.tabs[MAIN_VIEW].empty()) base.tabs[MAIN_VIEW].push_back({ L"new 1", -1 });   // N++ keeps one tab
            base.visible[SUB_VIEW] = !base.tabs[SUB_VIEW].empty() && coin(rng) == 1;
            base.activeIndex = static_cast<std::ptrdiff_t>(base.tabs[MAIN_VIEW].size() - 1);
            PanelM p;
            p.allDocs = coin(rng) == 1;
            p.filter = filters[static_cast<size_t>(t) % 6];
            NppTabsM before = base, now = base;
            const DocsRunM b = runBeforeM(before, p), n = runNowM(now, p);
            if (n.stopped) {
                ++stops;
                stopOk += (b.searched == 0 && now.activations.empty()) ? 1 : 0;
                continue;
            }
            ++scenarios;
            sameOrder += (b.visited == n.visited && b.searched == n.searched && b.excluded == n.excluded) ? 1 : 0;
            onlyScope += visitedOnlyScope(now, { MAIN_VIEW, base.activeIndex }, n.searched) ? 1 : 0;
        }
        CHECK("S11 3000 scenarios without color: same tabs, same order, same counts as before ("
              + std::to_string(scenarios) + " runs)", sameOrder == scenarios);
        CHECK("S11 ... and the run activates only the tabs it searches, then the user's tab", onlyScope == scenarios);
        CHECK("S11 ... an empty scope stops where the loops used to search nothing ("
              + std::to_string(stops) + " stops)", stopOk == stops && stops > 0);
    }

    std::printf("\n=== S12 Replace in Files: an open document closed or renamed during the run ===\n\n");
    {
        // Notepad++'s buffers in tab order; the id of a closed one goes to the next one opened
        struct BufferM { long id; std::wstring path; };
        struct NppBuffersM {
            std::vector<BufferM> tabs;
            std::vector<long> freeIDs;
            long nextID = 1000;

            long open(const std::wstring& path) {
                long id = nextID;
                if (freeIDs.empty()) ++nextID;
                else { id = freeIDs.back(); freeIDs.pop_back(); }
                tabs.push_back({ id, path });
                return id;
            }
            void close(long id) {
                const int pos = posOf(id);
                if (pos < 0) return;
                tabs.erase(tabs.begin() + pos);
                freeIDs.push_back(id);
            }
            void saveAs(long id, const std::wstring& path) {
                const int pos = posOf(id);
                if (pos >= 0) tabs[static_cast<size_t>(pos)].path = path;
            }
            // NPPM_GETPOSFROMBUFFERID: the tab the buffer shows in, -1 for none
            int posOf(long id) const {
                for (size_t i = 0; i < tabs.size(); ++i)
                    if (tabs[i].id == id) return static_cast<int>(i);
                return -1;
            }
            // bufferFullPath: empty for an id no buffer has
            std::wstring pathOf(long id) const {
                const int pos = posOf(id);
                return (pos < 0) ? std::wstring() : tabs[static_cast<size_t>(pos)].path;
            }
        };

        // MIRROR (before): handleReplaceInFiles looked the id up alone
        auto locateBefore = [](const NppBuffersM& npp, long bufID) { return npp.posOf(bufID); };
        // MIRROR (now): locateOpenScanDoc - the id counts only while its buffer still has the file's path
        auto locateNow = [](const NppBuffersM& npp, long bufID, const std::wstring& file) {
            return (openDocPathKey(npp.pathOf(bufID)) == openDocPathKey(file)) ? npp.posOf(bufID) : -1;
        };

        const std::wstring file = L"C:\\p\\a.txt";
        auto editor = [&](long& id) {
            NppBuffersM npp;
            npp.open(L"C:\\p\\first.txt");
            id = npp.open(L"C:\\P\\A.TXT");   // the scan's file, as Notepad++ spells it
            npp.open(L"C:\\p\\last.txt");
            return npp;
        };
        long id = 0;
        {
            const NppBuffersM npp = editor(id);
            CHECK("S12 still open, its path spelled in another case: replaced in its tab, before and now",
                  locateBefore(npp, id) == 1 && locateNow(npp, id, file) == 1);
        }
        {
            NppBuffersM npp = editor(id);
            npp.close(npp.tabs[0].id);
            CHECK("S12 its tab moved: found where it is now", locateBefore(npp, id) == 0 && locateNow(npp, id, file) == 0);
        }
        {
            NppBuffersM npp = editor(id);
            npp.close(id);
            CHECK("S12 closed: the file on disk, before and now", locateBefore(npp, id) == -1 && locateNow(npp, id, file) == -1);
        }
        {
            NppBuffersM npp = editor(id);
            npp.close(id);
            const long other = npp.open(L"C:\\elsewhere\\b.txt");
            CHECK("S12 closed, another file opened under its id: before, that document was replaced",
                  other == id && locateBefore(npp, id) == 2 && npp.tabs[2].path == L"C:\\elsewhere\\b.txt");
            CHECK("S12 ... now the file on disk, the other document stays untouched", locateNow(npp, id, file) == -1);
        }
        {
            NppBuffersM npp = editor(id);
            npp.close(id);
            const long again = npp.open(file);
            CHECK("S12 closed and the same file opened again under its id: replaced there",
                  again == id && locateNow(npp, id, file) == 2);
        }
        {
            NppBuffersM npp = editor(id);
            npp.saveAs(id, L"C:\\p\\copy.txt");
            CHECK("S12 saved under another name: before, the copy was replaced; now the file on disk",
                  locateBefore(npp, id) == 1 && locateNow(npp, id, file) == -1);
        }

        // Random runs: whatever happens to the tabs meanwhile, a located tab holds the file, and a buffer still naming it is found
        std::mt19937 rng(12);
        const std::wstring paths[5] = { L"C:\\p\\a.txt", L"C:\\p\\b.txt", L"C:\\p\\c.txt", L"C:\\q\\a.txt", L"C:\\q\\d.txt" };
        std::uniform_int_distribution<int> pick(0, 4), action(0, 5);
        int runs = 0, sound = 0, foreignBefore = 0, live = 0;
        for (int t = 0; t < 20000; ++t) {
            NppBuffersM npp;
            std::vector<std::pair<long, std::wstring>> scan;   // open documents of the scan: id and path at its start
            for (int i = 0; i < 5; ++i)
                if (action(rng) < 4) scan.push_back({ npp.open(paths[i]), paths[i] });
            auto anyTab = [&] { return npp.tabs[static_cast<size_t>(pick(rng)) % npp.tabs.size()].id; };
            auto isOpen = [&](const std::wstring& path) {
                for (const BufferM& tab : npp.tabs)
                    if (tab.path == path) return true;
                return false;
            };
            for (int step = action(rng); step > 0; --step) {
                const int what = action(rng);
                const std::wstring path = paths[pick(rng)] + ((what % 2) ? L"" : L".other");
                if (what < 2) { if (!npp.tabs.empty()) npp.close(anyTab()); }
                else if (what < 4) { if (!isOpen(path)) npp.open(path); }   // an open file gets no second buffer
                else if (!npp.tabs.empty() && !isOpen(path)) npp.saveAs(anyTab(), path);
            }
            for (const auto& [bufID, path] : scan) {
                ++runs;
                const int before = locateBefore(npp, bufID), now = locateNow(npp, bufID, path);
                const bool named = npp.pathOf(bufID) == path;   // the id still names the file
                sound += ((now >= 0) == named && (now < 0 || npp.tabs[static_cast<size_t>(now)].path == path)) ? 1 : 0;
                foreignBefore += (before >= 0 && npp.tabs[static_cast<size_t>(before)].path != path) ? 1 : 0;
                live += (now >= 0) ? 1 : 0;
            }
        }
        CHECK("S12 " + std::to_string(runs) + " located documents: a tab is used exactly when its buffer still names the file ("
              + std::to_string(live) + " live)", sound == runs && live > 0);
        CHECK("S12 ... before, " + std::to_string(foreignBefore) + " of them led to a document of another file", foreignBefore > 0);
    }

    std::printf("\n=== S13 Replace in Open Documents: every document once, wherever its tab is by then ===\n\n");
    {
        // The tabs of both views by buffer id; closing one moves the others and frees its id for the next document
        struct NppViewsM {
            std::vector<std::uintptr_t> tabs[2];
            std::vector<std::uintptr_t> freeIDs;
            std::uintptr_t nextID = 1;
            std::unordered_set<std::uintptr_t> closed;   // RunState::closed, filled by onFileBeforeClose

            std::uintptr_t open(int view) {
                std::uintptr_t id = nextID;
                if (freeIDs.empty()) ++nextID;
                else { id = freeIDs.back(); freeIDs.pop_back(); }
                tabs[view].push_back(id);
                return id;
            }
            void close(int view, size_t index) {
                const std::uintptr_t id = tabs[view][index];
                tabs[view].erase(tabs[view].begin() + static_cast<std::ptrdiff_t>(index));
                if (std::find(tabs[1 - view].begin(), tabs[1 - view].end(), id) != tabs[1 - view].end()) return;
                closed.insert(id);
                freeIDs.push_back(id);
            }
            void move(int view, size_t index) {
                const std::uintptr_t id = tabs[view][index];
                if (std::find(tabs[1 - view].begin(), tabs[1 - view].end(), id) == tabs[1 - view].end()) tabs[1 - view].push_back(id);
                tabs[view].erase(tabs[view].begin() + static_cast<std::ptrdiff_t>(index));
            }
            // getViewIndexFromBufferID: the main view first
            bool find(std::uintptr_t id, int& view, int& index) const {
                for (view = MAIN_VIEW; view <= SUB_VIEW; ++view)
                    for (index = 0; index < static_cast<int>(tabs[view].size()); ++index)
                        if (tabs[view][static_cast<size_t>(index)] == id) return true;
                return false;
            }
        };
        auto planOf = [](const NppViewsM& npp) {
            return DocScope::plan({ MAIN_VIEW, SUB_VIEW }, [&](int view) { return npp.tabs[view].size(); }, [](int, std::ptrdiff_t) { return true; });
        };
        auto eachOnce = [&](const NppViewsM& npp) {
            DocScope::Plan scope = planOf(npp);
            scope.eachDocumentOnce([&](int view, std::ptrdiff_t index) { return npp.tabs[view][static_cast<size_t>(index)]; });
            return scope;
        };

        {
            NppViewsM npp;
            npp.open(MAIN_VIEW); npp.open(MAIN_VIEW); npp.open(SUB_VIEW);
            npp.tabs[SUB_VIEW].push_back(npp.tabs[MAIN_VIEW][1]);   // cloned into the other view
            const DocScope::Plan before = planOf(npp), now = eachOnce(npp);
            CHECK("S13 a document in both views is one of three, in its first tab",
                  before.tabs.size() == 4 && now.tabs.size() == 3 && now.total == 3 && now.excluded() == 0
                  && now.tabs[1].view == MAIN_VIEW && now.tabs[1].index == 1 && now.tabs[2].view == SUB_VIEW && now.tabs[2].index == 0);
        }

        // Random runs. MIRROR: the loop of replaceAllInOpenedDocs, before by position, now by id
        std::mt19937 rng(13);
        auto below = [&rng](size_t n) { return static_cast<size_t>(rng() % n); };
        int runs = 0, sound = 0, soundBefore = 0;
        for (int t = 0; t < 20000; ++t) {
            NppViewsM start;
            for (size_t i = 1 + below(5); i > 0; --i) start.open(below(3) ? MAIN_VIEW : SUB_VIEW);
            if (!start.tabs[MAIN_VIEW].empty() && below(3) == 0) start.tabs[SUB_VIEW].push_back(start.tabs[MAIN_VIEW][0]);
            std::vector<std::vector<unsigned>> waits(12);   // what the user does at each wait of the run
            for (auto& wait : waits) for (size_t i = below(3); i > 0; --i) wait.push_back(static_cast<unsigned>(rng()));

            auto soundRun = [&](bool byId) {
                NppViewsM npp = start;
                const DocScope::Plan scope = byId ? eachOnce(npp) : planOf(npp);
                std::unordered_map<std::uintptr_t, int> replaced;
                std::unordered_set<std::uintptr_t> opened;
                size_t wait = 0;
                for (const DocScope::Tab& tab : scope.tabs) {
                    int view = tab.view, index = static_cast<int>(tab.index);
                    if (byId && (npp.closed.count(tab.document) || !npp.find(tab.document, view, index))) continue;
                    if (index < static_cast<int>(npp.tabs[view].size())) {   // else Notepad++ stays where it is
                        const std::uintptr_t id = npp.tabs[view][static_cast<size_t>(index)];
                        if (opened.count(id) || ++replaced[id] > 1) return false;
                    }
                    for (const unsigned what : waits[wait++ % waits.size()]) {
                        const int side = (what & 1) ? MAIN_VIEW : SUB_VIEW;
                        const size_t count = npp.tabs[side].size(), at = count ? (what >> 4) % count : 0;
                        if ((what & 6) == 0) { const std::uintptr_t id = npp.open(side); opened.insert(id); replaced.erase(id); }
                        else if (count && (what & 6) == 2) npp.move(side, at);
                        else if (count) npp.close(side, at);
                    }
                }
                for (const auto& tabs : start.tabs)   // none that is still open is missed
                    for (const std::uintptr_t id : tabs) {
                        int view = 0, index = 0;
                        if (!npp.closed.count(id) && npp.find(id, view, index) && !replaced.count(id)) return false;
                    }
                return true;
            };
            ++runs;
            sound += soundRun(true) ? 1 : 0;
            soundBefore += soundRun(false) ? 1 : 0;
        }
        CHECK("S13 " + std::to_string(runs) + " runs with tabs closed, opened and moved meanwhile: every document that is still open once, no other",
              sound == runs);
        CHECK("S13 ... by position, " + std::to_string(runs - soundBefore) + " of them missed one, took one twice or a new one", soundBefore < runs);
    }

    std::printf("\n%s (%d failure%s)\n",
                failures == 0 ? "ALL CHECKS PASSED" : "CHECKS FAILED",
                failures, failures == 1 ? "" : "s");
    return failures == 0 ? 0 : 1;
}
