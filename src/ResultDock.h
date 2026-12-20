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

// ResultDock: dockable Scintilla view that shows search results

#pragma once

#include <windows.h>
#include <string>
#include <string_view>
#include <vector>
#include <functional>
#include <memory>
#include <unordered_map>

#include "EditorPalette.h"
#include "Encoding.h"
#include "Sci_Position.h"
#include "PluginDefinition.h"
#include "StaticDialog/DockingDlgInterface.h"

// Helper for Scintilla message calls
using SciSendFn = std::function<LRESULT(UINT, WPARAM, LPARAM)>;

// ============================================================================
// ResultDock
// ============================================================================
class ResultDock final
{
public:
    // --------------------- Hit definition ---------------------
    // One match as a search collects it. Find text, flags and color are those of its CritAgg.
    struct RawHit
    {
        Sci_Position pos{};
        Sci_Position length{};
        int          docLine{ -1 };      // 0-based line number
    };

    // One match on a dock line
    struct RowMatch
    {
        std::shared_ptr<const std::wstring> findTextW;   // shared by all matches of a search
        Sci_Position pos{};
        Sci_Position length{};
        int searchFlags{ 0 };
        int colorIndex{ -1 };
        int dispStart{ -1 };   // offset in the dock line, -1 when beyond the shown text
        int dispLen{ 0 };
    };

    // Represents one visible "Line N:" entry in the dock; pos and length are those of its first match
    struct Hit
    {
        std::string  fullPathUTF8;
        Sci_Position pos{};
        Sci_Position length{};

        // For robust line-based navigation (FlowTabs-proof)
        int          docLine{ -1 };      // 0-based line number
        int          searchFlags{ 0 };   // Full flags as built by
        // MultiReplace::buildSearchFlags() (user options + regex execution
        // flags), stored verbatim so re-search reproduces match semantics.

        std::wstring findTextW;

        std::vector<RowMatch> matches;   // every match on this line, the first one included

        int displayLineStart{ -1 };
        int numberStart{ 0 };
        int numberLen{ 0 };
    };

    // Cursor position info for navigation anchoring
    struct CursorHitInfo {
        bool valid = false;
        size_t hitIndex = SIZE_MAX;
    };
    CursorHitInfo getCurrentCursorHitInfo() const;

    // Returns the hit index range [firstIdx, lastIdx] belonging to the same
    // search block as the given hitIndex.  Both bounds are inclusive.
    struct BlockRange { size_t first = 0; size_t last = 0; bool valid = false; };
    BlockRange getBlockRangeForHit(size_t hitIndex) const;

    // Get hit index at a specific line start position (for double-click navigation)
    // Returns SIZE_MAX if no hit found at that position
    size_t getHitIndexAtLineStart(int lineStartPos) const;

    struct CritAgg {
        std::wstring text;                               // label in the dock
        std::shared_ptr<const std::wstring> findTextW;   // as searched
        int searchFlags = 0;
        int colorIndex = -1;
        std::vector<RawHit> hits;
    };
    struct FileAgg {
        std::wstring wPath;
        int hitCount = 0;
        std::vector<CritAgg> crits;
    };
    using FileMap = std::unordered_map<std::string, FileAgg>;

    // --------------- Singleton & API methods ------------------
    static ResultDock& instance();

    void ensureCreated(const NppData& npp);           // Create dock without showing
    void ensureCreatedAndVisible(const NppData& npp); // Create and show dock
    void hide(const NppData& npp);                    // Hide dock (keep data)

    void clear();              // Remove all text and hits
    void rebuildFolding();     // Re-calculate folding markers
    void applyStyling() const; // Update indicators/colors
    void applyEditorDisplay() const; // Tab width and special characters as the editor shows them
    void onThemeChanged();     // Called when the editor theme or N++ dark mode changes
    void updateTabIcon();      // Update tab icon for current theme

    const std::vector<Hit>& hits() const { return _hits; }

    // Check if ResultDock has any hits for a given file path
    bool hasHitsForFile(const std::string& fullPathUTF8) const;

    static bool  wrapEnabled() { return _wrapEnabled; }
    static bool  purgeEnabled() { return _purgeOnNextSearch; }
    static void  setWrapEnabled(bool v) { _wrapEnabled = v; }
    static void  setPurgeEnabled(bool v) { _purgeOnNextSearch = v; }

    // Per-entry coloring option (colors matches based on list entry)
    static bool  perEntryColorsEnabled() { return _perEntryColorsEnabled; }
    static void  setPerEntryColorsEnabled(bool v) { _perEntryColorsEnabled = v; }

    // ------------------- Search Block API ---------------------
    void startSearchBlock(const std::wstring& header, bool  groupView, bool purge);
    void appendFileBlock(FileMap& fm, const SciSendFn& sciSend);
    void closeSearchBlock(int totalHits, int totalFiles, const std::wstring& scanSuffix = L"");

    // ------------------- Jump Navigation ----------------------
    // Status callback for navigation errors (set by MultiReplace during init)
    using StatusCallback = std::function<void(const std::wstring& msg, bool isError)>;
    static void setStatusCallback(StatusCallback cb) { _statusCallback = std::move(cb); }

    static bool switchAndJump(Hit hit, bool focusEditor = true);  // Opens or activates the hit's file, then selects the hit
    void showMatch(size_t hitIndex, Sci_Position pos);  // Selects a line's match in the dock, F4 goes on from it

    // ------------------- Global Shortcut Actions -----------------
    void focusDock();                     // F7: Show dock and set keyboard focus
    void gotoNextHit();                   // F4: Navigate to next hit in block
    void gotoPrevHit();                   // Shift+F4: Navigate to previous hit in block

    // ------------------- FlowTab Position Adjustment -----------
    // Adjust stored hit positions when FlowTabs insert/remove padding characters.
    // paddingRanges: pairs of (startPos, length) for each padding range, collected
    //   BEFORE removal (for turn-off) or AFTER insertion (for turn-on).
    // added: true if padding was added (positions shift forward), false if removed (shift back).
    void adjustHitPositionsForFlowTab(const std::string& filePathUTF8,
        const std::vector<std::pair<Sci_Position, Sci_Position>>& paddingRanges,
        bool added);

    // ------------------- Color Utilities ----------------------
    // The theme the dock's text follows: the editor's, as Notepad++'s dark mode only sets the interface
    static EditorPalette::Theme contentTheme();
    static COLORREF generateColorFromText(const std::wstring& text, bool darkMode);
    static COLORREF hslToRGB(double hue01, double saturation, double lightness);
    void defineSlotColor(int slotIndex, COLORREF color);

    // =================== COLOR TUNING PARAMETERS ===================
    // Adjust these values to fine-tune the generated colors

    // Base Saturation (0.0 - 1.0): Higher = more vivid/intense colors
    static constexpr double TUNE_SAT_LIGHT = 0.65;    // Light mode
    static constexpr double TUNE_SAT_DARK = 0.60;    // Dark mode

    // Base Lightness (0.0 - 1.0): Higher = brighter
    static constexpr double TUNE_LIT_LIGHT = 0.58;    // Light mode (range with ±VAR: 0.48–0.68)
    static constexpr double TUNE_LIT_DARK = 0.52;    // Dark mode  (range with ±VAR: 0.42–0.62)

    // Lightness bounds (prevents too dark or too pale)
    static constexpr double TUNE_LIT_MIN = 0.35;    // Minimum lightness
    static constexpr double TUNE_LIT_MAX = 0.72;    // Maximum lightness

    // Saturation bounds
    static constexpr double TUNE_SAT_MIN = 0.45;    // Minimum saturation
    static constexpr double TUNE_SAT_MAX = 0.85;    // Maximum saturation

    // Variation range (uses hash bits for slight per-color variation)
    static constexpr double TUNE_SAT_VAR = 0.15;    // Saturation variation ±
    static constexpr double TUNE_LIT_VAR = 0.10;    // Lightness variation ±
    // ===============================================================

    // Alpha values for ResultDock
    static constexpr int ENTRY_BG_ALPHA_LIGHT = 150;
    static constexpr int ENTRY_OUTLINE_ALPHA_LIGHT = 0;
    static constexpr int ENTRY_BG_ALPHA_DARK = 130;
    static constexpr int ENTRY_OUTLINE_ALPHA_DARK = 0;

    // Maximum number of distinct colors (limited by Scintilla indicators)
    static constexpr int MAX_ENTRY_COLORS = 28;

    // Per-entry background indicators (0-27)
    static constexpr int INDIC_ENTRY_BG_BASE = 0;

private:
    // ---------------- Construction & Core State ---------------
    explicit ResultDock(HINSTANCE hInst);
    ResultDock(const ResultDock&) = delete;
    ResultDock& operator=(const ResultDock&) = delete;
    std::unordered_map<int, int> _slotToColor;

    void create(const NppData& npp);
    void initFolding() const;
    void applyTheme();
    void styleEntryIndicator(int slotIndex, COLORREF color, const EditorPalette::Theme& theme) const;

    // -------- Range styling / folding (partial updates) -------
    void applyStylingRange(Sci_Position pos0, std::string_view text, const std::vector<Hit>& hits) const;
    void applyHitIndicators(const std::vector<Hit>& hits) const;
    void markAllStyled() const;
    void rebuildFoldingRange(int firstLine, int lastLine, const std::string& dockTextU8) const;

    // ---------------- Block building / insertion --------------
    void prependBlock(const std::string& dockTextU8, std::vector<Hit>& newHits);

    // ---------------------- Formatting ------------------------
    void buildListText(FileMap& files,
        bool groupView,
        const std::wstring& header,
        const SciSendFn& sciSend,
        std::string& outTextU8,
        std::vector<Hit>& outHits) const;

    struct SourceHit { const RawHit* hit; const CritAgg* crit; };
    void formatHitsLines(const SciSendFn& sciSend,
        const std::string& pathUTF8,
        const std::vector<SourceHit>& hits,
        std::string& outBlockU8,
        std::vector<Hit>& outRows) const;

    // --------------------- Line helpers -----------------------
    enum class LineLevel : int { SearchHdr = 0, FileHdr = 1, CritHdr = 2, HitLine = 3 };
    static constexpr int INDENT_SPACES[] = { 1, 2, 3, 4 };

    enum class LineKind { Blank, SearchHdr, FileHdr, CritHdr, HitLine };
    static LineKind classify(const std::string& raw);

    static std::wstring getIndentString(LineLevel lvl);
    static std::string  getIndentStringU8(LineLevel lvl);  // ASCII spaces, UTF-8
    static size_t getIndentUTF8Length(LineLevel lvl);
    static void shiftHits(std::vector<Hit>& v, size_t delta);
    static std::wstring stripHitPrefix(const std::wstring& w);
    static std::wstring pathFromFileHdr(const std::wstring& w);
    static int ancestorFileLine(HWND hSci, int startLine);
    static std::wstring getLineW(HWND hSci, int line);
    static int leadingSpaces(const char* line, int len);
    static bool hasContentBeyondIndent(HWND hSci, int line);

    // -------------------- Path/File helpers -------------------
    static bool isPseudoPath(const std::wstring& pathOrLabel);
    static bool fileExistsW(const std::wstring& fullPath);
    static bool isCurrentDocByFullPath(const std::wstring& fullPath);
    static void switchToFileIfOpenByFullPath(const std::wstring& fullPath);
    // True when the document is the active tab afterwards
    static bool ensureFileOpenOrOfferCreate(const std::wstring& desiredPath, std::wstring& outOpenedPath);

    // ------------------------- Jumping ------------------------
    static void navigateToHit(const Hit& hit, bool focusEditor = true);  // Robust line-based navigation with re-search
    static void jumpSelectCenterActiveEditor(Sci_Position pos, Sci_Position len, bool focusEditor = true);

    // --------------- Context Menu Command Handlers ------------
    static void copySelectedLines(HWND hSci);
    static void copySelectedPaths(HWND hSci);
    static void openSelectedPaths(HWND hSci);
    static void copyTextToClipboard(HWND owner, const std::wstring& w);
    static void deleteSelectedItems(HWND hSci);

    // -------------------- Callbacks/Subclassing ---------------
    static void toggleFoldAtLine(HWND hSci, int line);
    static void foldFromMarginClick(HWND hSci, int line, bool ctrl, bool shift);
    static bool navigateFromDockPos(HWND hSci, Sci_Position pos);
    void gotoAdjacentHit(int direction, bool focusEditor = true);  // shared impl for gotoNextHit/gotoPrevHit
    bool jumpToMatch(size_t hitIndex, size_t matchIndex, bool focusEditor) const;
    void showStop(size_t hitIndex, size_t matchIndex, bool center);
    bool shownStopValid() const;
    static LRESULT CALLBACK sciSubclassProc(HWND, UINT, WPARAM, LPARAM);
    static inline WNDPROC _prevSciProc = nullptr;
    static LRESULT CALLBACK keyHookProc(int code, WPARAM wParam, LPARAM lParam);  // F4 and Shift+F4 in the dock
    static inline HHOOK _keyHook = nullptr;

    // ----------------------- Theme Colors ---------------------
    struct DockThemeColors {
        COLORREF lineNr;
        COLORREF matchFg;
        COLORREF headerBg;
        COLORREF headerFg;
        COLORREF critHdrBg;
        COLORREF critHdrFg;
        COLORREF filePathFg;
        COLORREF foldGlyph;
        COLORREF foldHighlight;
        COLORREF caretLineBg;
        int      caretLineAlpha;
    };

    static constexpr DockThemeColors LIGHT_DOCK_THEME = {
        RGB(0x40, 0x80, 0xBF), // lineNr
        RGB(0xFA, 0x3F, 0x34), // matchFg
        RGB(0xD5, 0xFF, 0xD5), // headerBg
        RGB(0x00, 0x00, 0x00), // headerFg
        RGB(0xC4, 0xEB, 0xC4), // critHdrBg
        RGB(0x00, 0x00, 0x00), // critHdrFg
        RGB(0xA0, 0x80, 0x50), // filePathFg
        RGB(0x50, 0x50, 0x50), // foldGlyph
        RGB(0xFF, 0x00, 0x00), // foldHighlight
        RGB(0x87, 0x78, 0xCD), // caretLineBg
        45                     // caretLineAlpha
    };


    static constexpr DockThemeColors DARK_DOCK_THEME = {
        RGB(0x80, 0xC0, 0xFF), // lineNr
        RGB(0xA6, 0xE2, 0x2E), // matchFg
        RGB(0x8F, 0xAF, 0x9F), // headerBg
        RGB(0x00, 0x00, 0x00), // headerFg
        RGB(0x78, 0x94, 0x84), // critHdrBg
        RGB(0x00, 0x00, 0x00), // critHdrFg
        RGB(0xEB, 0xCB, 0x8B), // filePathFg
        RGB(0x80, 0x80, 0x80), // foldGlyph
        RGB(0x79, 0x94, 0x86), // foldHighlight
        RGB(0xAA, 0xAA, 0xAA), // caretLineBg
        64                     // caretLineAlpha
    };

    static constexpr const DockThemeColors& currentColors(bool darkMode)
    {
        return darkMode ? DARK_DOCK_THEME : LIGHT_DOCK_THEME;
    }

    // ------------------- Command & style IDs ------------------
    enum : UINT {
        IDM_RD_FOLD_ALL = 60001,
        IDM_RD_UNFOLD_ALL = 60002,
        IDM_RD_COPY_STD = 60003,
        IDM_RD_SELECT_ALL = 60004,
        IDM_RD_CLEAR_ALL = 60005,
        IDM_RD_COPY_LINES = 60006,
        IDM_RD_COPY_PATHS = 60007,
        IDM_RD_OPEN_PATHS = 60008,
        IDM_RD_TOGGLE_WRAP = 60009,
        IDM_RD_TOGGLE_PURGE = 60010,
        IDM_RD_COLLAPSE_FILES = 60011
    };

    static constexpr int STYLE_HEADER = 33;
    static constexpr int STYLE_CRITHDR = 34;
    static constexpr int STYLE_FILEPATH = 35;
    static constexpr int STYLE_HIT_NUMBER = 40;   // line number of a hit line
    static constexpr int STYLE_HIT_MATCH = 41;    // match text without per-entry colors

    // -------------------------- Members -----------------------
    // Handles
    HINSTANCE _hInst{ nullptr };
    HWND      _hSci{ nullptr };
    HWND      _hDock{ nullptr };

    // Core data
    std::vector<Hit> _hits;
    tTbData _dockData{};

    // Pending block build state (UTF-8)
    std::string      _pendingText;
    std::vector<Hit> _pendingHits;
    bool             _groupViewPending = false;
    bool             _blockOpen = false;

    // UI Option Flags
    inline static bool _wrapEnabled = false;
    inline static bool _purgeOnNextSearch = false;
    inline static bool _perEntryColorsEnabled = false;  // Per-entry coloring option
    inline static StatusCallback _statusCallback;

    // --- Call acceleration (Scintilla DirectFunction) ---
    SciFnDirect _sciFn = nullptr;
    sptr_t        _sciPtr = 0;

    inline LRESULT send(UINT m, WPARAM w = 0, LPARAM l = 0) const {
        return _sciFn ? _sciFn(_sciPtr, m, w, l) : ::SendMessage(_hSci, m, w, l);
    }

    // O(1) mapping from absolute line start to hit index
    void rebuildHitLineIndex();
    std::unordered_map<int, int> _lineStartToHitIndex;

    // The match F4 or a jump from the dock went to, with the selection that shows it
    struct ShownStop {
        size_t hit = SIZE_MAX;
        size_t match = 0;
        int lineStart = -1;
        Sci_Position selStart = -1;
        Sci_Position selEnd = -1;
    };
    ShownStop _shownStop;
};