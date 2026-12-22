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

#ifndef MULTI_REPLACE_H
#define MULTI_REPLACE_H

// Project headers
#include "ConfigManager.h"
#include "DPIManager.h"
#include "DocScope.h"
#include "DropTarget.h"
#include "EditorIndicators.h"
#include "Encoding.h"
#include "ColumnTabs.h"
#include "CSVDocState.h"
#include "LanguageManager.h"
#include "ListHitWalk.h"
#include "ListSearch.h"
#include "MarkMatches.h"
#include "MultiReplaceConfigDialog.h"
#include "NppStyleKit.h"
#include "PluginInterface.h"
#include "ReplaceMarks.h"
#include "ResultDock.h"
#include "RunOptions.h"
#include "RunState.h"
#include "SciUndoGuard.h"
#include "SelectionFrame.h"
#include "StaticDialog/resource.h"
#include "TabStripLayout.h"

// Standard library
#include <array>
#include <filesystem>
#include <functional>
#include <map>
#include <memory>
#include <regex>
#include <set>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

// Third-party

// List row data model
#include "ReplaceItemData.h"
// Columns of the replace list
#include "ListColumns.h"
// Content hash of a list and its baseline
#include "ListHash.h"
// Number lists typed in the panel: CSV columns, matches to replace
#include "NumberRanges.h"
// CSV list format: dialect enum used in load/save signatures
#include "CSVListFormat.h"

// Formula engine (Lua / ExprTk dispatcher)
#include "engine/IFormulaEngine.h"
#include "engine/EngineFactory.h"
#include "engine/IFormulaEngineHost.h"

// Windows
#include <commctrl.h>

class HiddenSciGuard;

extern NppData g_nppData;

enum class DelimiterOperation { LoadAll, Update };
enum class Direction { Up, Down };

struct UndoRedoAction {
    std::function<void()> undoAction;
    std::function<void()> redoAction;
};

enum class FontRole {
    Standard = 0,
    Normal1, // 14px MS Shell Dlg 2
    Normal2, // 12px Courier New
    Normal3, // 14px Courier New
    Normal4, // 16px Courier New
    Normal5, // 18px Courier New
    Normal6, // 22px Courier New
    Normal7, // 26px Courier New
    Bold1,   // 22px Courier New Bold
    Bold2,   // 12px MS Shell Dlg 2 Bold
    Count    // Keep this last to determine array size
};

struct ControlInfo
{
    int x = 0;
    int y = 0;
    int cx = 0;
    int cy = 0;
    LPCWSTR className = nullptr;
    LPCWSTR windowName = nullptr;
    DWORD style = 0;
    LPCWSTR tooltipText = nullptr;
    bool isStatic = false;
    FontRole fontRole = FontRole::Standard;
};

struct SearchContext {
    std::string findText = "";      // search string in Scintilla encoding
    int searchFlags = 0;            // Search flags (e.g., SCFIND_MATCHCASE, SCFIND_WHOLEWORD, etc.)
    LRESULT docLength = 0;          // Cached document length
    int cachedCodepage = -1;        // Cached document codepage (-1 = not set, use SCI_GETCODEPAGE)
    bool isColumnMode = false;      // Cached state: true if Column Mode is active
    bool isSelectionMode = false;   // Cached state: true if Selection Mode is active
    bool retrieveFoundText = false; // If true, retrieve the found text from Scintilla
    bool highlightMatch = false;    // If true, highlight the found match
    bool useStoredSelections = false; // If true, use _selectionScope instead of current selection
    LRESULT skipEmptyAt = -1;       // Find Previous: an empty hit here is the current position and is not returned
};

struct SearchResult {
    LRESULT pos = -1;
    LRESULT length = 0;
    std::string foundText = "";
};

struct SelectionInfo {
    Sci_Position startPos;
    Sci_Position endPos;
    Sci_Position length;
};

struct SelectionRange {
    LRESULT start = 0;
    LRESULT end = 0;
};

struct ColumnDelimiterData {
    static constexpr int MAX_COLUMN = 16384; // highest column a column list may name, as in spreadsheets
    std::vector<int> inputColumns; // original order of the columns
    std::set<int> columns;
    std::string extendedDelimiter;
    std::string quoteChar;
    SIZE_T delimiterLength = 0;
    bool delimiterChanged = false;
    bool quoteCharChanged = false;
    bool columnChanged = false;

    bool isValid() const {
        bool isQuoteCharValid = quoteChar.empty() ||
            (quoteChar.length() == 1 && (quoteChar[0] == '"' || quoteChar[0] == '\''));
        return !columns.empty() && !extendedDelimiter.empty() && isQuoteCharValid;
    }
};

struct ColumnValue {
    bool        isNumeric = false;
    double      numericValue = 0.0;
    std::string text;
    std::wstring textW;  // Cached wide string for fast comparison
};

struct CombinedColumns {
    std::vector<ColumnValue> columns;
};

struct DelimiterPosition {
    LRESULT offsetInLine = 0;  // where the delimiter is within this line
};

struct LineInfo {
    std::vector<DelimiterPosition> positions;
    LRESULT lineLength = 0; // how many chars total in this line
};

struct ColumnInfo {
    LRESULT totalLines;
    LRESULT startLine;
    SIZE_T startColumnIndex;
};

struct MenuState {
    bool listNotEmpty = false;
    bool canEdit = false;
    bool canPaste = false;
    bool hasSelection = false;
    bool clickedOnItem = false;
    bool allEnabled = false;
    bool allDisabled = false;
    bool canUndo = false;
    bool canRedo = false;
};

struct MonitorEnumData {
    std::wstring monitorInfo;
    int monitorCount;
    int currentMonitor;
    int primaryMonitorIndex;
};

enum class ItemAction {
    Search,
    Edit,
    Paste,
    Copy,
    Cut,
    Delete,
    Undo,
    Redo,
    Add
};

enum class SearchOption {
    WholeWord,
    MatchCase,
    FormulaSupport,
    Extended,
    Regex
};

enum class SortDirection {
    Unsorted,
    Ascending,
    Descending
};

// Per-tab snapshot of all state that must survive a tab switch.
// Panel-level settings (scope, search options, column layout, input
// field contents) live here. Settings-dialog options and UI
// preferences stay global on MultiReplace.
struct TabState {
    // Identity
    int          id = 0;
    std::wstring name;
    std::wstring filePath;            // real user-chosen path; empty for untitled
    std::wstring snapshotPath;        // plugin-internal cache path

    // List data
    std::vector<ReplaceItemData> data;
    ListHash::Baseline           originalHash;

    // Dirty indicator (runtime-only, drives the tab's dirty marker).
    // Set on any edit, cleared only by save/load - a manual revert
    // does not flip it back.
    bool         isDirty = false;

    // Search options
    int          searchMode = 0;     // 0=Normal, 1=Extended, 2=Regex
    bool         wholeWord = false;
    bool         matchCase = false;
    bool         formulaSupport = false;
    bool         wrapAround = false;
    bool         listEnabled = true;
    bool         replaceAtMatches = false;
    std::wstring replaceAtMatchesEdit = L"1";
    bool         onePass = false;

    // Formula engine choice for this tab. Default Lua for backward
    // compatibility. Persisted as a string ("Lua" / "ExprTk").
    MultiReplaceEngine::EngineType engine = MultiReplaceEngine::EngineType::Lua;

    // Owned engine instance, created lazily on first execute() call.
    // Not persisted - recreated from `engine` after a workspace load.
    MultiReplaceEngine::FormulaEnginePtr engineInstance;

    // Scope
    int          scope = 0;     // 0=AllText, 1=Selection, 2=CSV
    std::wstring csvCols = L"1-50";
    std::wstring csvDelim = L",";
    std::wstring csvQuote = L"\"";

    // Input fields
    std::wstring findText;
    std::wstring replaceText;

    // Files / OpenDocs panel
    std::wstring filesFilter = L"*.*";
    std::wstring docsFilter = L"*.*";
    std::wstring directory;
    bool         inSubfolders = false;
    bool         inHiddenFolders = false;
    bool         allDocuments = false;

    // Column layout
    int          findCountWidth = 50;
    int          replaceCountWidth = 50;
    int          findWidth = 50;
    int          replaceWidth = 50;
    int          commentsWidth = 50;
    bool         findCountVisible = false;
    bool         replaceCountVisible = false;
    bool         commentsVisible = false;
    bool         timestampVisible = false;
    bool         deleteButtonVisible = true;
    bool         findLocked = true;
    bool         replaceLocked = false;
    bool         commentsLocked = true;
    // Lazy-relayout flag. Set when the window was resized or column
    // visibility changed while this tab was inactive. Consumed by the
    // next switchToTab: if true, the tab is redistributed to fit the
    // current window; if false, the stored widths are applied as-is.
    // Not persisted — purely runtime state.
    bool         needsRelayout = false;
    std::vector<ColumnID>             columnOrder;
    std::map<ColumnID, SortDirection> columnSortOrder;
    std::vector<size_t>               unsortedOrder;   // entry ids from before sorting, see MultiReplace::_unsortedOrder

    // Default-constructible (all members have member-initializers).
    TabState() = default;

    // Custom copy constructor: copies all data members but NOT the
    // engineInstance. Required because std::unique_ptr<IFormulaEngine>
    // is non-copyable, but we still want to allow tab duplication.
    // The duplicated tab keeps the same engine *type* (Lua / ExprTk)
    // and re-creates its engine lazily on the first execute() call.
    TabState(const TabState& other)
        : id(other.id)
        , name(other.name)
        , filePath(other.filePath)
        , snapshotPath(other.snapshotPath)
        , data(other.data)
        , originalHash(other.originalHash)
        , isDirty(other.isDirty)
        , searchMode(other.searchMode)
        , wholeWord(other.wholeWord)
        , matchCase(other.matchCase)
        , formulaSupport(other.formulaSupport)
        , wrapAround(other.wrapAround)
        , listEnabled(other.listEnabled)
        , replaceAtMatches(other.replaceAtMatches)
        , replaceAtMatchesEdit(other.replaceAtMatchesEdit)
        , onePass(other.onePass)
        , engine(other.engine)
        // engineInstance intentionally NOT copied; left default (null).
        , scope(other.scope)
        , csvCols(other.csvCols)
        , csvDelim(other.csvDelim)
        , csvQuote(other.csvQuote)
        , findText(other.findText)
        , replaceText(other.replaceText)
        , filesFilter(other.filesFilter)
        , docsFilter(other.docsFilter)
        , directory(other.directory)
        , inSubfolders(other.inSubfolders)
        , inHiddenFolders(other.inHiddenFolders)
        , allDocuments(other.allDocuments)
        , findCountWidth(other.findCountWidth)
        , replaceCountWidth(other.replaceCountWidth)
        , findWidth(other.findWidth)
        , replaceWidth(other.replaceWidth)
        , commentsWidth(other.commentsWidth)
        , findCountVisible(other.findCountVisible)
        , replaceCountVisible(other.replaceCountVisible)
        , commentsVisible(other.commentsVisible)
        , timestampVisible(other.timestampVisible)
        , deleteButtonVisible(other.deleteButtonVisible)
        , findLocked(other.findLocked)
        , replaceLocked(other.replaceLocked)
        , commentsLocked(other.commentsLocked)
        , needsRelayout(other.needsRelayout)
        , columnOrder(other.columnOrder)
        , columnSortOrder(other.columnSortOrder)
        , unsortedOrder(other.unsortedOrder)
    {
    }

    // Copy-assignment, move-construct, move-assign: not currently used,
    // and explicit definitions would have to mirror the field list. Keep
    // them deleted/defaulted via the rule of five so a future addition
    // doesn't silently leak engineInstance copies through assignment.
    TabState& operator=(const TabState&) = delete;
    TabState(TabState&&) = default;
    TabState& operator=(TabState&&) = default;
};

enum class SearchDirection {
    Forward,
    Backward
};

struct ResizableColWidths {
    HWND listView;
    int  listViewWidth;
    int  findCountWidth;
    int  replaceCountWidth;
    int  findWidth;
    int  replaceWidth;
    int  commentsWidth;
    int  timestampWidth;
    int  deleteWidth;
    int  margin;
    bool findLocked;
    bool replaceLocked;
    bool commentsLocked;
    bool commentsVisible;
};

// Column-width strategy for createListViewColumns().
//   Redistribute  — even split across unlocked columns to fit the
//                   current window (resize, visibility, init, …).
//   UseStored     — apply the stored per-column widths unchanged,
//                   used on tab switches when the target tab's
//                   layout still matches the current window size.
enum class WidthMode {
    Redistribute,
    UseStored
};

struct ViewState {
    int firstVisibleLine = 0;
    int xOffset = 0;
    Sci_Position caret = 0;
    Sci_Position anchor = 0;
    int wrapMode = 0; // not strictly required for restore
};

struct EncodingInfo {
    int scCodepage = 0;      // The codepage value for Scintilla (e.g., SC_CP_UTF8)
    size_t bomLength = 0;    // The length of the BOM in bytes (0 if no BOM)
};

class ListLoadException : public std::exception {
public:
    explicit ListLoadException(const std::string& message) : _message(message) {}
    const char* what() const noexcept override {
        return _message.c_str();
    }
private:
    std::string _message;
};

// Thrown when a file loaded as plain "CSV (Excel)" is actually a legacy
// MultiReplace list (identified by the old "Use Variables" header column).
// The caller shows a guidance dialog telling the user to rename it to .mrl.
class LegacyMRLCSVException : public std::exception {
public:
    const char* what() const noexcept override { return "legacy MRL list loaded as CSV"; }
};

struct EditControlContext
{
    MultiReplace* pThis;
    HWND hwndExpandBtn;
};

class MultiReplace : public StaticDialog, public MultiReplaceEngine::IFormulaEngineHost
{
public:

    // Tandem-mode dock edge. Public so free helpers outside the class
    // can bridge to TandemDock::DockEdge without friend declarations.
    enum class TandemDockEdge { Bottom, Right, Left };

    // RAII guard for _suppressLiveWidthSync. Used around tab-switch /
    // load / new-tab UI refreshes so createListViewColumns does not
    // overwrite the freshly restored widths with outgoing-tab values.
    struct SuppressWidthSyncGuard {
        bool& _flag;
        explicit SuppressWidthSyncGuard(bool& flag) : _flag(flag) { _flag = true; }
        ~SuppressWidthSyncGuard() { _flag = false; }
        SuppressWidthSyncGuard(const SuppressWidthSyncGuard&) = delete;
        SuppressWidthSyncGuard& operator=(const SuppressWidthSyncGuard&) = delete;
    };

    /// RAII guard for Scintilla undo grouping.
    /// Uses shared nesting counter from SciUndoGuard.h to ensure that
    /// nested operations (e.g., helper functions called from here)
    /// all become part of ONE undo step.
    class ScopedUndoAction {
        MultiReplace& _owner;
        bool _ownsAction;  // true if this instance sent SCI_BEGINUNDOACTION
    public:
        explicit ScopedUndoAction(MultiReplace& owner)
            : _owner(owner), _ownsAction(false)
        {
            // Only the outermost guard (nesting depth 0 → 1) sends BEGIN
            if (SciUndo::detail::g_nestingDepth == 0) {
                if (_owner.send(SCI_GETUNDOCOLLECTION, 0, 0)) {
                    _owner.send(SCI_BEGINUNDOACTION, 0, 0);
                    _ownsAction = true;
                }
            }
            ++SciUndo::detail::g_nestingDepth;
        }

        ~ScopedUndoAction() {
            if (SciUndo::detail::g_nestingDepth > 0) {
                --SciUndo::detail::g_nestingDepth;
            }
            if (_ownsAction) {
                _owner.send(SCI_ENDUNDOACTION, 0, 0);
            }
        }

        ScopedUndoAction(const ScopedUndoAction&) = delete;
        ScopedUndoAction& operator=(const ScopedUndoAction&) = delete;
    };

    class ScopedRedrawLock {
        HWND _hwnd;
    public:
        explicit ScopedRedrawLock(HWND hwnd) : _hwnd(hwnd) {
            if (_hwnd) {
                ::SendMessage(_hwnd, WM_SETREDRAW, FALSE, 0);
            }
        }
        ~ScopedRedrawLock() {
            if (_hwnd) {
                ::SendMessage(_hwnd, WM_SETREDRAW, TRUE, 0);
                ::RedrawWindow(_hwnd, NULL, NULL, RDW_ERASE | RDW_FRAME | RDW_INVALIDATE | RDW_ALLCHILDREN);
            }
        }
        ScopedRedrawLock(const ScopedRedrawLock&) = delete;
        ScopedRedrawLock& operator=(const ScopedRedrawLock&) = delete;
    };

    // RAII guard for a run that drives the tab bar itself (Find/Replace in
    // Docs, the open-document probes of the Files runs). The editor returns to
    // its documents, focused view and column visuals, and while the guard is
    // held onDocumentSwitched skips the state resets of a real user switch.
    class DocCycleGuard {
        LRESULT _mainIdx;
        LRESULT _subIdx;
        int     _focusView;
        bool    _prev;
        bool    _done;
        inline static bool _active = false;

        bool tabsMoved() const {
            int view = -1;
            ::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTSCINTILLA, 0, reinterpret_cast<LPARAM>(&view));
            return view != _focusView
                || ::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTDOCINDEX, 0, MAIN_VIEW) != _mainIdx
                || ::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTDOCINDEX, 0, SUB_VIEW) != _subIdx;
        }
    public:
        DocCycleGuard()
            : _mainIdx(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTDOCINDEX, 0, MAIN_VIEW)),
            _subIdx(::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTDOCINDEX, 0, SUB_VIEW)),
            _focusView(-1), _prev(_active), _done(false)
        {
            ::SendMessage(g_nppData._nppHandle, NPPM_GETCURRENTSCINTILLA, 0, reinterpret_cast<LPARAM>(&_focusView));
            _active = true;
        }
        ~DocCycleGuard() { restore(); }

        // Re-activates the saved documents, focused view last, and ends the guard.
        // Tabs the run left as they were stay untouched: activating would take the focus from the panel.
        void restore() {
            if (_done) return;
            _done = true;
            if (_isShuttingDown) { _active = _prev; return; }   // nothing left to return to
            const bool moved = tabsMoved();
            if (moved && _mainIdx >= 0)
                ::SendMessage(g_nppData._nppHandle, NPPM_ACTIVATEDOC, MAIN_VIEW, _mainIdx);
            if (moved && _subIdx >= 0)
                ::SendMessage(g_nppData._nppHandle, NPPM_ACTIVATEDOC, SUB_VIEW, _subIdx);
            const int focusView = (_focusView == 0) ? MAIN_VIEW : SUB_VIEW;
            const LRESULT focusIdx = (_focusView == 0) ? _mainIdx : _subIdx;
            if (focusIdx >= 0) {
                if (moved)
                    ::SendMessage(g_nppData._nppHandle, NPPM_ACTIVATEDOC, focusView, focusIdx);
                if (_instance) {
                    _instance->bindToView(focusView);
                    if (moved) ::SetFocus(_instance->_hScintilla);
                    if (!_prev) _instance->restoreColumnVisuals();   // outermost cycle only
                }
            }
            _active = _prev;
        }

        static bool active() { return _active; }

        DocCycleGuard(const DocCycleGuard&) = delete;
        DocCycleGuard& operator=(const DocCycleGuard&) = delete;
    };

    // RAII guard: binds the panel to the hidden scan buffer and restores the
    // previous binding on exit. Defined in the .cpp, HiddenSciGuard is only
    // forward declared here.
    class SciBindingGuard {
        MultiReplace* _self;
        HiddenSciGuard& _guard;
        HWND _oldSci;
        SciFnDirect _oldFn;
        sptr_t _oldData;
    public:
        SciBindingGuard(MultiReplace* s, HiddenSciGuard& g);
        ~SciBindingGuard();

        SciBindingGuard(const SciBindingGuard&) = delete;
        SciBindingGuard& operator=(const SciBindingGuard&) = delete;
    };

    // RAII bool guard: sets a flag on construction, restores it on scope exit
    // (also on early return or exception).
    class ScopedFlag {
        bool& _flag;
        bool  _prev;
    public:
        explicit ScopedFlag(bool& flag, bool value) : _flag(flag), _prev(flag) {
            _flag = value;
        }
        ~ScopedFlag() { _flag = _prev; }
        ScopedFlag(const ScopedFlag&) = delete;
        ScopedFlag& operator=(const ScopedFlag&) = delete;
    };

    MultiReplace() :
        _hScintilla(nullptr),
        _replaceListView(nullptr),
        _statusMessageColor(RGB(0, 0, 0))
    {
        setInstance(this);
    };

    inline static MultiReplace* _instance = nullptr; // Static instance of the class
    static HHOOK _hMsgFilterHook;                   // Thread-local hook for Alt+Up/Down
    static HHOOK _hTandemSnapKeyHook;               // LL keyboard hook: Win+Arrow addresses the pair
    static LRESULT CALLBACK tandemSnapKeyHookProc(int code, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK msgFilterHookProc(int nCode, WPARAM wParam, LPARAM lParam);

    // Helper functions for scaling
    inline int sx(int value) { return _dpiMgr->scaleX(value); }
    inline int sy(int value) { return _dpiMgr->scaleY(value); }
    static inline void setInstance(MultiReplace* inst) {
        _instance = inst;
    }

    virtual inline void display(bool toShow = true) const override {
        StaticDialog::display(toShow);
    };

    void pickupSelectionIntoFindEdit();
    void activateAndFocusFindEdit();
    void applyNppDarkModeTheme(ULONG flags);
    inline HWND getHSelf() const { return _hSelf; }
    inline void setParent(HWND parent2set) {
        _hParent = parent2set;
    };

    static inline HWND getScintillaHandle() {
        return _hSharedScintilla;
    }

    static inline HWND getDialogHandle() {
        return _hSharedDlg;
    }

    // Boost-Regex-specific search flags from Notepad++'s embedded Scintilla.
    // These are not in the public Scintilla.h that MR ships with - they live
    // in BoostRegexSearch.h in N++'s source. Defined here as fallback so MR
    // can request the same regex semantics that N++'s own Find/Replace uses,
    // without having to track every header from N++/Scintilla.
#ifndef SCFIND_REGEXP_DOTMATCHESNL
#define SCFIND_REGEXP_DOTMATCHESNL              0x10000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_MASK
#define SCFIND_REGEXP_EMPTYMATCH_MASK           0xE0000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_NONE
#define SCFIND_REGEXP_EMPTYMATCH_NONE           0x00000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH
#define SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH  0x20000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_ALL
#define SCFIND_REGEXP_EMPTYMATCH_ALL            0x40000000
#endif
#ifndef SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART
#define SCFIND_REGEXP_EMPTYMATCH_ALLOWATSTART   0x80000000
#endif
#ifndef SCFIND_REGEXP_SKIPCRLFASONE
#define SCFIND_REGEXP_SKIPCRLFASONE             0x08000000
#endif

// Build Scintilla search flags matching Notepad++'s own Find/Replace, so
// MR's regex behaviour stays consistent with the host (empty-match handling
// for `^` on empty lines, CRLF-as-one, POSIX mode). Use everywhere flags are
// built. Deterministic for a given (wholeWord, matchCase, regex, dotMatchesNL,
// isReplaceAll) tuple, so storing and re-building them for comparison is safe.
    static inline int buildSearchFlags(bool wholeWord, bool matchCase, bool regex,
        bool dotMatchesNL = false,
        bool isReplaceAll = true)
    {
        int flags = (wholeWord ? SCFIND_WHOLEWORD : 0)
            | (matchCase ? SCFIND_MATCHCASE : 0);
        if (regex) {
            flags |= SCFIND_REGEXP | SCFIND_POSIX;
            flags |= SCFIND_REGEXP_SKIPCRLFASONE;
            if (dotMatchesNL) flags |= SCFIND_REGEXP_DOTMATCHESNL;
            if (isReplaceAll) flags |= SCFIND_REGEXP_EMPTYMATCH_NOTAFTERMATCH;
            else              flags |= SCFIND_REGEXP_EMPTYMATCH_ALL;
        }
        return flags;
    }

    struct DarkModeColors {
        COLORREF bkgColor;
        COLORREF foreColor;
        COLORREF hotColor;
        COLORREF darkColor;
    };

    enum class MessageStatus {
        Info,
        Success,
        Error
    };

    struct Settings
    {
        bool tooltipsEnabled;
        bool muteSounds;
        bool doubleClickEditsEnabled;
        bool highlightMatchEnabled;
        bool flowTabsIntroDontShowEnabled;
        bool flowTabsNumericAlignEnabled;
        bool isHoverTextEnabled;
        bool stayAfterReplaceEnabled;
        bool groupResultsEnabled;
        bool allFromCursorEnabled;
        bool keepListVisible;
        bool newEntriesAtTop;
        bool scrollToNewEntries;
        int  listDimIntensity;
        int  tabMaxLength;
        bool limitFileSizeEnabled;
        int  maxFileSizeMB;
        bool skipBinaryFilesEnabled;
        bool searchOpenDocsEnabled;
        int  editFieldSize;
        int  csvHeaderLinesCount;
        bool resultDockPerEntryColorsEnabled;
        bool useListColorsForMarking;
        bool duplicateBookmarksEnabled;
        bool pickupSelection;
        bool autoEscapeForFindInput;
    };

    static Settings getSettings();
    static void writeStructToConfig(const Settings& settings);
    // Resolve the INI section for a global option key. Returns the
    // categorized section for the 29 known keys, else "Options" (covers
    // legacy/per-tab keys and forward-compatible unknown keys).
    static const wchar_t* optSec(const std::wstring& key);
    // Getters for ConfigDialog
    bool isUseListEnabled() const;
    bool isTwoButtonsModeEnabled() const;
    void loadUIConfigFromINI();
    void loadSettingsToPanelUI();
    void syncUIToCache();
    void applyConfigSettingsOnly();
    static  std::wstring configFilePath();
    static std::wstring getSnapshotsDir();
    static std::wstring getLegacyListPath();   // [v5-legacy]
    static bool         snapshotsDirExists();
    static bool         ensureSnapshotsDir();  // returns false only on filesystem error
    static void         migrateSnapshotsDir(); // one-shot move from legacy nested path

    // Light Mode Colors for Message
    static constexpr COLORREF LMODE_SUCCESS = RGB(0, 128, 0);
    static constexpr COLORREF LMODE_ERROR = RGB(200, 0, 0);
    static constexpr COLORREF LMODE_INFO = RGB(0, 0, 128);

    // Dark Mode Colors for Message
    static constexpr COLORREF DMODE_SUCCESS = RGB(120, 220, 120);
    static constexpr COLORREF DMODE_ERROR = RGB(255, 110, 110);
    static constexpr COLORREF DMODE_INFO = RGB(180, 180, 255);

    static constexpr int MARKER_COLOR_LIGHT = 0x00A5FF; // Color for non-list Marker (Orange)
    static constexpr int MARKER_COLOR_DARK = 0x0050D2;  // Color for non-list Marker (Orange)

    // Alpha values for Marking values
    static constexpr int EDITOR_MARK_ALPHA_LIGHT = 150;
    static constexpr int EDITOR_OUTLINE_ALPHA_LIGHT = 0;
    static constexpr int EDITOR_MARK_ALPHA_DARK = 130;
    static constexpr int EDITOR_OUTLINE_ALPHA_DARK = 0;

    // The fill a Mark Matches hit carries: its text's list color, the single color for no text
    static EditorPalette::Color matchMarkColor(const std::wstring& text, const EditorPalette::Theme& theme);

    static constexpr BYTE MIN_TRANSPARENCY = 50;  // Minimum visible transparency
    static constexpr BYTE MAX_TRANSPARENCY = 255; // Fully opaque
    static constexpr BYTE DEFAULT_FOREGROUND_TRANSPARENCY = 255; // Default foreground transparency
    static constexpr BYTE DEFAULT_BACKGROUND_TRANSPARENCY = 190; // Default background transparency
    static BYTE readTransparency(const wchar_t* key, BYTE fallback);

    inline static bool _isWindowOpen = false;
    inline static bool _textModified = true;
    inline static bool _delimiterPositionsStale = false;
    inline static bool _isLoggingEnabled = true;
    inline static bool _isCaretPositionEnabled = false;
    inline static bool _formulaErrorDialogEnabled = true;

    inline static std::vector<size_t> _originalLineOrder{}; // Stores the order of lines before sorting
    inline static std::vector<size_t> _markedDuplicateLines{};  // Stores line indices of marked duplicates
    inline static size_t _duplicateGroupCount = 0;              // Number of unique duplicate groups
    inline static bool _duplicateMatchCase = false;             // Match case setting used when marking

    // Stored scan criteria for validation rescan before delete
    inline static std::set<int> _duplicateScanColumns{};        // Columns used for scan
    inline static std::string _duplicateScanDelimiter{};        // Delimiter used for scan

    inline static SortDirection _currentSortState = SortDirection::Unsorted; // Status of column sort
    inline static bool _isSortedColumn = false; // Indicates if a column is sorted

#pragma region Event Handling
    static void processTextChange(SCNotification* notifyCode);
    static bool isRepeatedChange(const SCNotification* notifyCode);
    static void processContainerUndo(SCNotification* notifyCode);
    static void processScopeFrameEdit(SCNotification* notifyCode);
    static void processFlowTabsEdit(SCNotification* notifyCode);
    static void processReplaceMarksEdit(SCNotification* notifyCode);
    static void onFileBeforeSave(UINT_PTR bufferID);
    static void onFileSaved(UINT_PTR bufferID);
    static void onFileBeforeClose(UINT_PTR bufferID);
    static void onBeforeShutdown();
    static void onCancelShutdown();
    static void onZoom(SCNotification* notifyCode);
    static void onDwellStart(SCNotification* notifyCode);
    static void onDwellEnd(SCNotification* notifyCode);
    static void onCallTipClick(SCNotification* notifyCode);
    static LRESULT CALLBACK nppSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR id, DWORD_PTR data);
    static LRESULT CALLBACK getMsgHookProc(int nCode, WPARAM wParam, LPARAM lParam);
    static void processLog();
    static void onDocumentSwitched();
    static void pointerToScintilla();
    static HWND currentEditorView();
    static void onSelectionChanged();
    static void onTextChanged();
    static void onCaretPositionChanged();
    static void onViewUpdated(HWND view);
    static void onThemeChanged();
    static void onWordStylesUpdated();
    static void signalShutdown();
    static bool shouldReopenPanelOnStartup();
    static bool isReopenOnStartupEnabled();
    static void toggleReopenOnStartup();
    static void loadConfigOnce();
    static void initEditorIndicators();
    static void migrateLegacyStartupKeys();
    static void migrateOptionsLayout();
#pragma endregion

    enum class ChangeType { Insert, Delete, Modify };
    enum class ReplaceMode { Normal, Extended, Regex };

    struct LogEntry {
        ChangeType changeType = ChangeType::Modify;
        Sci_Position lineNumber = 0;
        Sci_Position blockSize = 1;
    };

    inline static std::vector<LogEntry> _logChanges{};

    // Drag-and-Drop functionality
    DropTarget* _dropTarget = nullptr;  // Pointer to DropTarget instance
    DropTarget* _tabBarDropTarget = nullptr;  // Drop target on the tab bar
    void loadListFromFileIntoNewTab(const std::wstring& filePath);  // dialect is derived from the file extension
    void initializeDragAndDrop();

    inline static HWND       _hwndExpandBtn = nullptr;
    bool _keepOnTopDuringBatch = false;
    void setBatchWindowState(HWND hDlg, bool inProgress);
    static void loadLanguageGlobal();
    static void refreshUILanguage();

    // Tandem mode (experimental): docks MR to a N++ edge and follows it.
    // Toggled from the N++ plugin menu; state is synced via the wrapper.
    void toggleTandemMode();
    bool isTandemEnabled() const { return _tandemEnabled; }
    static bool isTandemPersistedEnabled();  // for menu-init BEFORE the panel exists

    // Mark Replacements from the plugin menu: the commands work in the current document, also with the panel closed
    static bool isMarkReplacementsEnabled();  // for menu-init BEFORE the panel exists
    void setMarkReplacements(bool enabled);
    bool hasReplaceMarks() const;
    void gotoReplacement(bool forward);
    void revertReplacement();
    void gotoListEntry();

protected:
    virtual INT_PTR CALLBACK run_dlgProc(UINT message, WPARAM wParam, LPARAM lParam) override;

private:
    static constexpr int DUPLICATE_MARKER_COLOR_LIGHT = 0xE6E0B0; // Color for Duplicate Marker (Light Ice Blue)
    static constexpr int DUPLICATE_MARKER_COLOR_DARK = 0x909060;  // Color for Duplicate Marker (Muted Teal)
    static constexpr int REPLACE_FILES_PANEL_HEIGHT = 88;
    bool _isReplaceAllInDocs = false; // True if replacing in all open documents, false for current document only.
    bool _isReplaceInFiles = false;   // True if replacing in files, false for current document only.
    bool _debugModeEnabled = false;  // Debug Mode checkbox state
    bool _markReplacementsEnabled = false;  // Mark Replacements from the plugin menu, kept in the INI
    bool _isFindAllInDocs = false;
    bool _isFindAllInFiles = false;
    bool _listSearchBarVisible = false;

    // Separate filter strings for each panel mode (swapped into IDC_FILTER_EDIT on mode switch)
    std::wstring _filesFilter = L"*.*";
    std::wstring _docsFilter = L"*.*";
    // Tab color of the Docs panel as a DocScope mask, 0 for any tab; panel-wide, INI [OpenDocs] TabColorMask
    unsigned _docsTabColorMask = 0;

    static constexpr int MIN_GENERAL_WIDTH = 40;
    static constexpr int DEFAULT_COLUMN_WIDTH_FIND = 150;   // Default size for Find Column
    static constexpr int DEFAULT_COLUMN_WIDTH_REPLACE = 150; // Default size for Replace Column
    static constexpr int DEFAULT_COLUMN_WIDTH_COMMENTS = 120; // Default size for Comments Column
    static constexpr int DEFAULT_COLUMN_WIDTH_FIND_COUNT = 50; // Default size for Find Count Column
    static constexpr int DEFAULT_COLUMN_WIDTH_REPLACE_COUNT = 50; // Default size for Replace Count Column

    static constexpr int MIN_EDIT_FIELD_SIZE = 2; // Minimum size for Multiline Editor
    static constexpr int MAX_EDIT_FIELD_SIZE = 20; // Maximum size for Multiline Editor

    static constexpr const wchar_t* SYMBOL_SORT_ASC = L"▲";
    static constexpr const wchar_t* SYMBOL_SORT_DESC = L"▼";
    static constexpr const wchar_t* SYMBOL_SORT_ASC_UNSORTED = L"△";
    static constexpr const wchar_t* SYMBOL_SORT_DESC_UNSORTED = L"▽";
    static constexpr int MAX_CAP_GROUPS = 9; // Maximum number of capture groups supported by Notepad++

    DPIManager* _dpiMgr; // Pointer to DPIManager instance

    // Static variables related to GUI
    inline static HWND _hSharedScintilla = nullptr;
    inline static HWND _hSharedDlg = nullptr;
    HWND _hwndEdit = nullptr;
    bool _isClosingEdit = false; // Reentrancy guard for closeEditField()
    inline static std::map<int, ControlInfo> _ctrlMap{};

    // Instance-specific GUI-related variables
    HWND _hScintilla;
    HWND _replaceListView;
    std::array<HFONT, static_cast<size_t>(FontRole::Count)> _fontHandles{};
    COLORREF _colorSuccess;
    COLORREF _colorError;
    COLORREF _colorInfo;
    COLORREF _statusMessageColor = LMODE_INFO; // Holds the actual color to be drawn. Initialized for light mode.
    COLORREF _linkColor = 0;     // (?) and (L)/(E) markers, Notepad++'s link color
    COLORREF _disabledColor = 0; // owner-drawn controls while disabled
    struct RowColors { COLORREF text = 0, back = 0, dimmed = 0; };
    RowColors _disabledRow;      // the disabled entry being drawn: its row's colors and its dimmed text
    MessageStatus _lastMessageStatus = MessageStatus::Info; // Holds the TYPE of the last message.
    HWND _hHeaderTooltip;        // Handle to the tooltip for the ListView header
    HWND _hUseListButtonTooltip; // Handle to the tooltip for the Use List Button
    // Handle to the tooltip for the (L)/(E) engine selector marker.
    // Stored so syncEngineSelectorLabel can update the text via
    // TTM_UPDATETIPTEXT when the active engine changes.
    HWND _hEngineSelectorTooltip = nullptr;

    // All per-control tooltip windows created in createControls().
    // The handles are tracked here so applyThemePalette() can refresh
    // their dark/light theme when Notepad++ switches modes at runtime
    // - SetWindowTheme is otherwise only applied at tooltip creation
    // and would leave stale tooltips in the wrong theme until restart.
    std::vector<HWND> _ctrlTooltips;

    POINT _contextMenuClickPoint;

    // Column highlighting: Scintilla styles, a color per column for light and dark themes
    const std::vector<int> _hColumnStyles = { STYLE1, STYLE2, STYLE3, STYLE4, STYLE5, STYLE6, STYLE7, STYLE8, STYLE9, STYLE10 };

    const std::vector<int> _lightModeColumnColors = { 0xFFE0E0, 0xC0E0FF, 0x80FF80, 0xFFE0FF,  0xB0E0E0, 0xFFFF80, 0xE0C0C0, 0x80FFFF, 0xFFB0FF, 0xC0FFC0 };
    const std::vector<int> _darkModeColumnColors = { 0x553333, 0x335577, 0x225522, 0x553355, 0x335555, 0x555522, 0x774444, 0x225555, 0x553366, 0x336633 };

    // Data-related variables
    bool _allSelected = true;
    std::map<ColumnID, SortDirection> _columnSortOrder;
    std::vector<size_t> _unsortedOrder;   // entry ids in the order before the list was sorted; going back to unsorted restores it
    ColumnDelimiterData _columnDelimiterData;
    std::vector<ReplaceItemData> _replaceListData;
    std::vector<LineInfo> _lineDelimiterPositions;
    std::vector<char> _lineBuffer; // reusable Buffer for findDelimitersInLine()
    // Per-match cache for numcol/txtcol. Lazily filled per match, refilled
    // on line change. Cleared on document switch and full delimiter rebuild;
    // the per-line path drops just _csvRowCacheLine to re-extract that line.
    mutable LRESULT _csvRowCacheLine = -1;
    mutable std::vector<std::string> _csvRowCacheColumns;
    mutable std::vector<char> _csvLineBuffer; // reusable line-bytes buffer for extractColumnsForLine()
    // Header-name to 1-based column index, built lazily from line 0.
    // Same lifetime as _lineDelimiterPositions.
    mutable std::unordered_map<std::string, int> _csvHeaderMap;
    mutable bool _csvHeaderMapBuilt = false;
    // Unsaved edit text per combo, remembered (not inserted into the list) so
    // arrow-up past the top entry restores it. Never persisted.
    std::unordered_map<HWND, std::wstring> _rememberedComboText;
    std::vector<char> _styleBuffer; // reusable Buffer for highlightColumnsInLine()
    std::vector<char> _tagBuffer;  // reusable Buffer for SCI_GETTAG in fillCapturesForEngine()
    size_t _currentRuleIndex = SIZE_MAX; // List entry of the running formula; SIZE_MAX outside the list
    Sci_Position _currentMatchPos = -1;  // Match position for the formula error texts; -1 without a match
    Sci_Position _currentMatchLen = 0;   // Its length, checked after the debug window waited
    bool _isColumnHighlighted = false;
    SIZE_T _csvHeaderLinesCount = 1; // Header rows excluded from sort and dedup (find/replace always searches every line)
    inline static POINT _debugWindowPosition{ CW_USEDEFAULT, CW_USEDEFAULT };
    inline static bool  _debugWindowPositionSet = false;
    inline static int   _debugWindowResponse = -1;
    inline static SIZE  _debugWindowSize{ 400, 250 };
    inline static bool  _debugWindowSizeSet = false;
    int _editingItemIndex = -1;
    int _editingColumnIndex = -1;
    ColumnID _editingColumnID = ColumnID::Invalid;
    std::string _cachedFilePath;
    std::string _cachedFileName;

    // Debugging and logging related
    std::wstring _findNextButtonText;        // member variable to ensure persists for button label throughout the object's lifetime.

    // Scintilla related
    SciFnDirect _pSciMsg = nullptr;
    sptr_t _pSciWndData = 0;

    // Multi-tab storage. Active tab is _tabs[_activeTabIndex].
    std::vector<std::unique_ptr<TabState>> _tabs;
    int                                    _activeTabIndex = 0;
    int                                    _nextTabID = 0;
    int                                    _tabMenuTargetIndex = -1;   // set during context menu invocation
    HWND                                   _hTabTooltip = nullptr;
    std::wstring                           _tabTooltipText;   // owned storage; TTM_ADDTOOL keeps a pointer
    int                                    _tabFirstVisible = 0;   // first tab in view of the strip

    // Inline rename state for the tab control.
    HWND                                   _hTabRenameEdit = nullptr;
    int                                    _tabRenameIndex = -1;
    HHOOK                                  _hTabRenameMouseHook = nullptr;
    static MultiReplace* _tabRenameHookOwner;

    // Drag-reorder state for the tab control.
    bool                                   _tabDragActive = false;
    int                                    _tabDragSourceIdx = -1;   // set on WM_LBUTTONDOWN
    POINT                                  _tabDragStartPt = { 0, 0 };

    // List related
    bool _useListEnabled; // status for List enabled
    bool _altBypassActive = false; // momentary Ctrl+Shift bypass: use input fields while list is open
    // Suppresses live column-width read during tab switches. Without
    // this, createListViewColumns would sample the outgoing tab's
    // widths and leak them into the incoming tab.
    bool _suppressLiveWidthSync = false;

    // Suppresses the CSV-edit EN_CHANGE handler from auto-selecting the
    // Column scope radio while restoreStateFromTab writes values
    // programmatically (avoids a scope-radio flicker).
    bool _suppressScopeAutoSelect = false;

    // Last width seen by WM_SIZE; -1 means baseline not yet captured.
    int _lastSizedWidth = -1;

    // Tandem mode (experimental). Layout and snap math live in the
    // TandemDock library; this class is orchestration only: a 50 ms
    // polling timer drives MR to follow N++, WM_MOVING drives the
    // drag-time magnet. INI persistence is under [Tandem] section.
    bool            _tandemEnabled = false; // feature switched on by user
    bool            _tandemDocked = false; // currently snapped to a host edge
    bool            _tandemSuspendedByHide = false; // docked state parked while MR is hidden
    TandemDockEdge  _tandemDockEdge = TandemDockEdge::Bottom;
    UINT_PTR        _tandemTimerID = 0;
    RECT            _tandemLastNppRect = {};
    RECT            _tandemLastMRRect = {}; // MR rect after our last placement (external-move detect)
    bool            _tandemUserDragging = false; // true between MR's WM_ENTERSIZEMOVE / WM_EXITSIZEMOVE

    // Sticky-magnet state. While engaged, the on-screen rect is held
    // at the edge; the original cursor-to-rect offset lets
    // tandemHandleMoving reconstruct the "real" free rect so release
    // is speed-independent.
    bool  _tandemMagnetEngaged = false;
    POINT _tandemMagnetOriginalCursorOffset = {};

    // Drag context captured at WM_ENTERSIZEMOVE: axis-lock reference
    // rect and the dock edge held when the drag began.
    RECT           _tandemDragStartMRRect = {};
    TandemDockEdge _tandemDragStartEdge = TandemDockEdge::Bottom;

    // Last rect handed back to Windows from WM_MOVING. Windows Snap
    // may override it on mouse-up; WM_EXITSIZEMOVE restores it.
    RECT _tandemLastMovingRect = {};
    bool _tandemHasMovingRect = false;

    // User-desired OUTER size along the free axis of the current
    // dock (height for Bottom, width for Right/Left).
    int _tandemDesiredMRHeight = 0;
    int _tandemDesiredMRWidth = 0;

    bool _tandemUserResize = false; // latch: one layout pass after WM_EXITSIZEMOVE keeps user size
    bool _tandemPendingShrinkNpp = false; // latch: mouse-down tick asked for host shrink; retry next tick
    bool _tandemSeamFollow = false; // latch: user is dragging the host's seam edge (splitter follow)

    // Visible px tandem took from the host along _tandemDockEdge;
    // returned by tandemReleaseHostStrip(). Edge switches settle first.
    int _tandemHostShrinkPx = 0;

    std::wstring _listFilePath = L"";
    ListHash::Baseline _originalListHash;
    int _useListOnHeight = MIN_HEIGHT;      // Default height when "Use List" is on
    int _checkMarkWidthScaled;
    int _crossWidthScaled;
    int _boxWidthScaled;
    int _timestampWidthScaled;

    std::map<ColumnID, int> _columnIndices;  // Mapping of ColumnID to ColumnIndex due to dynamic Columns
    std::vector<ColumnID> _columnOrder;      // User-configurable column order
    static const std::vector<ColumnID> DEFAULT_COLUMN_ORDER;
    int _lastTooltipRow;
    int _lastTooltipSubItem;
    int _lastMouseX;
    int _lastMouseY;

    inline static bool _tooltipsEnabled = true;            // Status for showing Tooltips on Panel
    inline static bool _muteSounds = false;                // Status for Bell if String hasn't been found
    inline static bool _doubleClickEditsEnabled = true;    // Double click to Edit List entries
    inline static bool _highlightMatchEnabled = true;      // HighlightMatch during Find in List
    bool _searchRefused = false;                          // performSingleSearch refused the engine's answer (invalid pattern, exception, match ending before its start)
    inline static bool _isHoverTextEnabled = true;         // Important to set on false as TIMER will be triggered at startup.
    inline static int  _editFieldSize = 5;                 // Size of the edit field for find/replace input
    inline static bool _stayAfterReplaceEnabled = false;   // Status for keeping panel open after replace
    inline static bool _groupResultsEnabled = false;       // Status for flat list view
    inline static bool _luaSafeModeEnabled = false;        // Safer Lua mode: disables system/file/debug libs; common libs stay enabled
    inline static bool _allFromCursorEnabled = false;      // Controls the starting point for Replace All, Find All and Mark when wrap is OFF.
    inline static bool _keepListVisible = false;            // Library mode: list stays visible when toggled off, only dims
    inline static bool _newEntriesAtTop = false;            // Add into List inserts at the top instead of the end
    inline static bool _scrollToNewEntries = true;          // Add into List shows and selects the new entry
    // INI [Options] DimIntensity (0-100): dimming of the inactive list.
    // Persisted, not shown in the config dialog.
    inline static int  _listDimIntensity = 50;
    // INI [Options] TabMaxLength (4-60): visible chars of a tab label.
    // Persisted, not shown in the config dialog.
    inline static int  _tabMaxLength = 15;
    // INI [Options] DefaultEngine: engine new tabs start with. Set only on a
    // deliberate engine-selection click (not when loading a list). Persisted,
    // not shown in the config dialog.
    inline static MultiReplaceEngine::EngineType _defaultEngine = MultiReplaceEngine::EngineType::Lua;
    // INI [ReplaceInFiles] LoadThreads: worker threads that load the files of Find/Replace in Files
    // ahead, -1 for "auto", 0 loads on the UI thread. Persisted, not shown in the config dialog.
    inline static int  _loadThreads = -1;
    inline static bool _flowTabsIntroDontShowEnabled = false;
    inline static bool _flowTabsNumericAlignEnabled = true;
    inline static bool _limitFileSizeEnabled = false;
    inline static bool _skipBinaryFilesEnabled = true;
    inline static bool _searchOpenDocsEnabled = true;
    inline static bool _resultDockPerEntryColorsEnabled = true;  // Per-entry background colors in ResultDock
    inline static bool _useListColorsForMarking = true;          // Use different colors per list entry when marking
    inline static size_t _maxFileSizeMB = 100;
    inline static bool _pickupSelection = true;
    inline static bool _autoEscapeForFindInput = false;

    // Selection Scope Management for interactive search
    std::vector<SelectionRange> _selectionScope;
    SelectionFrame::Frame _scopeFrame;  // the remembered area as its document keeps it, framed
    bool _scopeFrameAnnounced = false;  // the views report deletions beforehand, see processScopeFrameEdit
    bool _ownReplace = false;           // MR's own replacement: the panel keeps the frame itself
    // Mark Replacements: what replaced text held before, kept per document and shown on hover
    ReplaceMarks::Marks _replaceMarks;
    std::unordered_map<UINT_PTR, std::intptr_t> _replaceMarkDocs;   // buffer -> document with marks
    bool _replaceMarksAnnounced = false;   // from the first mark on, the views report deletions beforehand
    HWND _replaceTipView = nullptr;   // the view showing the original of a mark
    std::intptr_t _replaceTipPos = -1;   // where that calltip started, see replaceTipShown
    bool _replaceTipJump = false;     // that calltip came with a jump: it has arrows and stays while the mouse moves
    // Mark Matches: the texts marked in their list colors, and per document the theme its marks were drawn for
    struct MatchMarkDoc {
        std::intptr_t document = 0;
        EditorPalette::Theme theme;
    };
    std::unordered_set<std::wstring> _matchMarkTexts;
    std::unordered_map<UINT_PTR, MatchMarkDoc> _matchMarkDocs;   // buffer -> document with marks
    // The editor's context menu opened on replacement marks: on the clicked one, or on the selection holding some
    struct ReplaceMarksMenu {
        HWND view = nullptr;
        std::intptr_t document = 0;
        ReplaceMarks::Span span;
        bool selection = false;        // span is the selection, not one mark
        bool pending = false;          // the commands go into the menu about to open
    };
    ReplaceMarksMenu _replaceMarksMenu;
    inline static UINT _replaceMarksMenuID = 0;   // the first of the command ids Notepad++ allocated for them
    // Where a list entry is: the index of its tab and its row there; tab -1 where it is gone
    struct ListPlace {
        int tab = -1;
        size_t row = 0;
        bool found() const noexcept { return tab >= 0; }
    };
    SelectionRange _lastFindResult = { -1, -1 };
    ListHitWalk::Walk _listWalk;                        // Find Next and Find Previous through the hits of the list
    inline static unsigned long long _textEdits = 0;    // the text changes Notepad++ reported
    RunState* _run = nullptr;                           // the run in progress, for its dialogs and the Cancel button
    void adjustSelectionScope(Sci_Position replacePos, Sci_Position oldLen, Sci_Position newLen);

    inline static HWND  _hDebugWnd = nullptr; // Handle for the debug window
    inline static HWND  _hDebugListView = nullptr;  // ListView handle for content updates

    bool _isHoverTextSuppressed = false;    // Temporarily suppress HoverText to avoid flickering when Edit in list is open

    bool _editIsExpanded = false; // track expand state
    inline static bool  _isShuttingDown = false; // Flag to signal app shutdown
    bool _followsOwner = false;      // inside WM_SHOWWINDOW while Notepad++ is minimized or restored
    bool _hiddenWithOwner = false;   // hidden only because Notepad++ is minimized: the panel is still open

    CSVDocState::Store _csvDocs;      // CSV view of each document: column highlight, sort state, replaced bookmarks
    UINT_PTR _csvBuffer = 0;          // the document the panel's CSV view belongs to
    std::intptr_t _csvDocument = 0;   // its Scintilla document: the original order follows its line changes

    // Flow Tabs: the aligner, the documents it knows (forgotten on close), and the markers undo or redo reached,
    // replayed once that step has finished
    struct FlowTabsReplay {
        HWND view;
        std::intptr_t document;
        std::intptr_t token;
        bool undo;
    };
    ColumnTabs::Aligner _flowTabs;
    std::unordered_map<UINT_PTR, std::intptr_t> _flowTabsDocs;   // buffer -> document
    std::vector<FlowTabsReplay> _flowTabsReplays;
    UINT_PTR _flowTabsSaving = 0;      // buffer saved without its padding, aligned again once saved
    bool _flowTabsAnnounced = false;   // from the first alignment on, the views report deletions beforehand
    bool _flowTabsClosing = false;     // Notepad++ is closing: nothing is aligned again
    bool _flowTabsProgress = false;    // a long run shows its progress over the status line kept here
    std::wstring _flowTabsStatusText;
    MessageStatus _flowTabsStatusType = MessageStatus::Info;
    static HHOOK _hGetMsgHook;

    enum class CSVOp {
        Sort,
        DeleteColumns,
        CopyColumns,
        Replace,        // single or all
        Mark,           // mark/highlight
        BatchReplace,   // replace in files or multi-doc
    };

    // GUI control-related constants
    const int _maxHistoryItems = 30;  // History entries saved per field, as many as the open drop-down list shows at once

    // Window related settings
    RECT _windowRect; // Structure to store window position and size
    BYTE _foregroundTransparency;     // Default Foreground transparency
    BYTE _backgroundTransparency;     // Default Background transparency
    int _findCountColumnWidth;        // Width of the "Find Count" column
    int _replaceCountColumnWidth;     // Width of the "Replace Count" column
    int _findColumnWidth;             // Width of the "Find what" column
    int _replaceColumnWidth;          // Width of the "Replace" column
    int _commentsColumnWidth;         // Width of the "Comments" column
    int _deleteButtonColumnWidth;     // Width of the "Delete" column
    bool _isFindCountVisible;         // Visibility of the "Find Count" column
    bool _isReplaceCountVisible;      // Visibility of the "Replace Count" column
    bool _isCommentsColumnVisible;    // Visibility of the "Comments" column
    bool _isTimestampColumnVisible;   // Visibility of the "Timestamp" column
    bool _isDeleteButtonVisible;      // Visibility of the "Delete" column
    bool _findColumnLockedEnabled;    // Indicates if the "Find what" column is locked
    bool _replaceColumnLockedEnabled; // Indicates if the "Replace" column is locked
    bool _commentsColumnLockedEnabled;// Indicates if the "Comments" column is locked

    // Window DPI scaled size
    int _minWidthScaled;
    int _minHeightScaled;
    int _shrunkHeightScaled;
    int _minGeneralWidthScaled;
    int _defaultColumnWidthFindScaled;
    int _defaultColumnWidthReplaceScaled;
    int _defaultColumnWidthCommentsScaled;
    int _defaultColumnWidthFindCountScaled;
    int _defaultColumnWidthReplaceCountScaled;

#pragma region Initialization
    void initializeWindowSize();
    RECT calculateMinWindowFrame(HWND hwnd);
    void createFonts();
    void cleanupFonts();
    void applyFonts();
    HFONT font(FontRole role) const;
    void positionAndResizeControls(int windowWidth, int windowHeight);
    void initializeCtrlMap();
    bool createAndShowWindows();
    int indicatorFor(EditorIndicators::Kind kind);
    void initFlowTabsProgress();
    void initializeListView();
    void moveAndResizeControls(bool moveStatic);
    void updateTwoButtonsVisibility();
    void updateListViewFrame();
    void repaintPanelContents(HWND hGrp, const std::wstring& title);
    void updateFilesPanel();
    void updateFilterControlsState();
    void swapFilterText(bool toDocsMode);
    void showFilesPanelMode(bool inDocsMode, bool inFilesMode);
    void fillTabColorCombo();
    struct TabColorItemLayout { int swatchLeft; int swatchSide; int textLeft; };  // pixels from the row's left edge
    TabColorItemLayout tabColorItemLayout(int textHeight);
    int tabColorComboWidth();
    void syncTabColorComboHeights();
    void drawTabColorItem(const DRAWITEMSTRUCT& dis);
    void drawTabColorSwatch(const DRAWITEMSTRUCT& dis, bool disabled);
    void redrawTabColorSwatch();
    bool isFilesPanelNeeded() const;
    bool matchesDocFilter(const std::wstring& fileName, const std::wstring& filter) const;
    DocScope::Plan planOpenDocsRun(const UiState& ui) const;
    static bool tabColorsSupported();
    void setUIElementVisibility();
    void drawGripper();
    void setWindowTransparency(HWND hwnd, BYTE alpha);
    void adjustWindowSize();
    void updateUseListState(bool isUpdate);
    void setKeepListVisible(bool enable);
    void showUseListButtonMenu(int screenX, int screenY);

#pragma endregion

#pragma region List Data Operations
    void addItemsToReplaceList(const std::vector<ReplaceItemData>& items, size_t insertPosition);
    void removeItemsFromReplaceList(const std::vector<size_t>& indicesToRemove);
    void modifyItemInReplaceList(size_t index, const ReplaceItemData& newData);
    bool moveItemsInReplaceList(std::vector<size_t>& indices, Direction direction);
    // The order of the list with its sort state, as undo and redo of a sort bring them back
    struct ListSort {
        std::vector<size_t> order;                    // entry ids from top to bottom
        std::map<ColumnID, SortDirection> columns;    // _columnSortOrder
        std::vector<size_t> unsorted;                 // _unsortedOrder
    };
    ListSort listSort() const;
    void applyListSort(const ListSort& sort);
    void arrangeReplaceList(const std::vector<size_t>& from);
    void sortItemsInReplaceList(const ListSort& before, const ListSort& after);
    void scrollToIndices(size_t firstIndex, size_t lastIndex);
    void copyReportToClipboard();

#pragma endregion

#pragma region ListView
    HWND createHeaderTooltip(HWND hwndParent);
    void addHeaderTooltip(HWND hwndTT, HWND hwndHeader, int columnIndex, LPCTSTR pszText);
    void createListViewColumns(WidthMode mode = WidthMode::Redistribute);
    void markAllTabsNeedRelayout();
    void recomputeStoredWidthsForLazyTabs();
    void insertSingleColumn(ColumnID id, int& currentIndex, int perColumnWidth, LVCOLUMN& lvc);
    bool isColumnVisible(ColumnID id) const;
    bool validateColumnOrder(const std::vector<ColumnID>& order) const;
    void syncColumnOrderFromHeader();
    void initColumnOrder();
    // A row carrying only the dialog's current option checkboxes, no text:
    // used by "Add new line", so a new row starts in the search mode the
    // user has active instead of a fixed all-off default.
    ReplaceItemData buildItemDataFromDialogOptions() const;
    // The above plus the dialog's current Find/Replace text, used by
    // "Add into List".
    ReplaceItemData buildItemDataFromDialogFields() const;
    void insertReplaceListItem(const ReplaceItemData& itemData);
    int  getColumnWidth(ColumnID columnID);
    int  calcDynamicColWidth(const ResizableColWidths& widths);
    void updateListViewAndColumns();
    void updateListViewItem(size_t index);
    COLORREF dimmedListTextColor(int percent) const;   // the list's text color, percent of the way to its background
    void updateListViewTooltips();
    void updateHeaderSelection();
    void updateHeaderSortDirection();
    void showColumnVisibilityMenu(HWND hWnd, POINT pt);
    // Header column right-clicked for Lock/Unlock; set by showColumnVisibilityMenu.
    ColumnID _targetedLockColumn = ColumnID::Invalid;

    // ----- Engine selector UI -----------------------------------------
    // The (L)/(E) marker (IDC_FORMULA_SUPPORT_ENGINE) lets the user switch
    // the active tab between Lua and ExprTk.
    void showEngineSelectorMenu();
    void applyEngineSelection(MultiReplaceEngine::EngineType type);
    void syncEngineSelectorLabel();
    void handleCopyBack(NMITEMACTIVATE* pnmia);
    void handleUpdateFromFields();
    static std::wstring getCurrentTimestamp();
    void shiftListItem(const Direction& direction);
    void handleDeletion(NMITEMACTIVATE* pnmia);
    void deleteSelectedRows();
    void sortReplaceListData(ColumnID columnID);
    size_t generateUniqueID();
    std::vector<size_t> getSelectedRows();
    void selectRows(const std::vector<size_t>& selectedIDs);
    void handleCopyToListButton();
    void resetCountColumns();
    void updateCountColumns(const size_t itemIndex, const int findCount, int replaceCount = -1);
    void handleColumnVisibilityToggle(UINT menuID);
    ColumnID getColumnIDFromIndex(int columnIndex) const;
    int getColumnIndexFromID(ColumnID columnID) const;
    INT_PTR onListNotify(LPARAM lParam);
    INT_PTR onListCustomDraw(LPARAM lParam);

#pragma endregion

#pragma region UI Settings
    void onTooltipsToggled(bool enable);
    void destroyAllTooltipWindows();
    void rebuildAllTooltips();

#pragma endregion

#pragma region Contextmenu List
    void toggleBooleanAt(int itemIndex, ColumnID columnID);
    void editTextAt(int itemIndex, ColumnID columnID);
    void closeEditField(bool commitChanges);
    static LRESULT CALLBACK editControlSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);
    static LRESULT CALLBACK listViewSubclassProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);
    void toggleEditExpand();
    void createContextMenu(HWND hwnd, POINT ptScreen, MenuState state);
    void contextMenuPointsFromKeyboard(POINT& ptClick, POINT& ptMenu) const;
    struct ListCell { int item = -1; int column = -1; };
    ListCell listCellAt(POINT ptClient) const;
    MenuState checkMenuConditions(POINT ptScreen);
    void performItemAction(POINT pt, ItemAction action);
    void copySelectedItemsToClipboard();
    static std::wstring clipboardText();
    bool canPasteFromClipboard();
    void pasteItemsIntoList();
    void toggleListSearchBar();
    void showListSearchBar();
    void hideListSearchBar();
    void findInList(bool forward);
    bool handlePanelSearchKey(WPARAM key, bool shift);
    void jumpToNextMatchInEditor(size_t listIndex);
    void handleEditOnDoubleClick(int itemIndex, ColumnID columnID);

#pragma endregion

#pragma region Dialog
    INT_PTR onInitDialog();
    INT_PTR onDestroy();
    INT_PTR onSize(LPARAM lParam);
    INT_PTR onNotify(LPARAM lParam);
    INT_PTR onDrawItem(LPARAM lParam);
    INT_PTR onCommand(WPARAM wParam);

#pragma endregion

#pragma region Replace
    UiState readUiState(RunKind kind) const;                      // the controls and settings a run depends on, once per click
    // A match replaceOne() did not replace stays as it is; a failed formula or "Stop" in the debug window ends the run
    enum class ReplaceOutcome { Replaced, NotReplaced, FormulaFailed };
    void replaceAllInOpenedDocs();
    // The run in progress is known to the panel while its handler is on the stack
    struct ActiveRun {
        MultiReplace& _panel; RunState* _previous;
        ActiveRun(MultiReplace& panel, RunState& run) : _panel(panel), _previous(panel._run) { _panel._run = &run; }
        ~ActiveRun() { _panel._run = _previous; }
    };
    // The list takes the counts of a document when its run ends, however it ends
    struct ShowRunCounts {
        MultiReplace& _panel; const RunResult& _counts;
        ~ShowRunCounts() { _panel.applyRunCounts(_counts); }
    };
    size_t countedEntries(const RunOptions& options) const { return options.useList ? _replaceListData.size() : 0; }
    void startRunTotals(RunResult& total, bool replaces) const;   // the sums of a run over several documents
    void applyRunCounts(const RunResult& counts);                 // the one place where counts reach the list
    bool handleReplaceAllButton();
    bool replaceInDocument(const RunOptions& options, RunState& run, const std::filesystem::path* explicitPath = nullptr);   // one document of a run
    bool matchSelectionUsable(const MatchSelection& matches);     // "Replace at matches" without its hit numbers ends the run
    void handleReplaceButton();
    void startReplaceRun();                                       // once per click, before the first document
    void noteRunStop(const std::wstring& reason);                 // a stop no dialog reported, in the status line
    void showRunStatus(std::wstring message, MessageStatus status);   // with the engine's end-of-run summary
    ReplaceOutcome replaceOne(const ReplaceItemData& itemData, const SelectionInfo& selection, SearchResult& searchResult, Sci_Position& newPos, size_t itemIndex, const SearchContext& context, RunState& run, int cnt = 1, int lcnt = 1, Sci_Position verifyFrom = -1); // verifyFrom: start of the confirming search, default the match itself
    bool replaceAll(const ReplaceItemData& itemData, int& findCount, int& replaceCount, Sci_Position startPos, const size_t itemIndex, const RunOptions& options, RunState& run);
    Sci_Position performReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length);
    Sci_Position performRegexReplace(const std::string& replaceTextUTF8, Sci_Position pos, Sci_Position length);
    void updateLineDelimiterAfterReplace(Sci_Position pos);
    bool preProcessListForReplace(bool highlight);
    SelectionInfo getSelectionInfo(bool isBackward);
    SelectionInfo getCurrentSelectionInfo();
    bool hasAnyNonEmptySelection();
    bool hasAnySelectedEntry() const;
    Sci_Position computeAllStartPos(const SearchContext& context, bool wrapEnabled, bool fromCursorEnabled);

#pragma endregion

#pragma region Lua Engine
    // ----- IFormulaEngineHost implementation ------------------------------
    // Bridge callbacks for the formula engines. See engine/IFormulaEngineHost.h.
    std::string  escapeForRegex(const std::string& input) override;
    int          showDebugWindow(const std::string& message) override;
    void         refreshUIListView() override;
    void         showErrorMessage(MultiReplaceEngine::IFormulaEngineHost::ErrorCategory category,
        const std::string& engineName,
        const std::string& details) override;
    MultiReplaceEngine::IFormulaEngineHost::RecoverableErrorChoice
        showRecoverableErrorDialog(const std::string& engineName,
            const std::string& details) override;
    MultiReplaceEngine::IFormulaEngineHost::RecoverableErrorChoice
        runRecoverableErrorDialog(const std::string& engineName,
            const std::string& details);
    bool         isFormulaErrorDialogEnabled() const override;
    bool         isLuaSafeModeEnabled()    const override;
    bool         isDebugModeEnabled()      const override;
    bool         isDebugRunSilenced()      const override;
    bool         readCurrentRowColumnByIndex(int colIndex1Based,
        std::string& out) const override;
    bool         readCurrentRowColumnByName(const std::string& headerName,
        std::string& out) const override;

    // Formula error text naming the running list entry, the field variant outside the list.
    std::wstring formulaErrorText(const std::wstring& listKey,
        const std::wstring& fieldsKey, std::vector<std::wstring> args) const;

    // Populate the engine-agnostic FormulaVars for the current match.
    void fillFormulaVars(MultiReplaceEngine::FormulaVars& vars,
        Sci_Position matchPos,
        const std::string& foundText,
        int cnt, int lcnt,
        bool isColumnMode,
        int documentCodepage);
    void fillCapturesForEngine(MultiReplaceEngine::FormulaVars& vars,
        int documentCodepage);

    MultiReplaceEngine::IFormulaEngine* getActiveEngine();
    void updateFilePathCache(const std::filesystem::path* explicitPath = nullptr);

    // What a run waiting in the debug window relies on: MR's document, its length and the match text
    struct WaitPoint {
        sptr_t doc = 0;
        Sci_Position length = 0;
        std::string match;
        bool operator==(const WaitPoint&) const = default;
    };
    WaitPoint waitPoint();

#pragma endregion

#pragma region Formula Debug Window
    int runDebugWindow(const std::string& message);
    int waitForDebugResponse(HWND hwnd);
    static LRESULT CALLBACK debugWindowProc(HWND hwnd, UINT uMsg, WPARAM wParam, LPARAM lParam);
    static void copyListViewToClipboard(HWND hListView);
    static void closeDebugWindow();
    void setDebugComplete();
    void waitForDebugWindowClose(bool autoClose = false);

#pragma endregion

#pragma region Replace in Files
    bool selectDirectoryDialog(HWND owner, std::wstring& outPath);
    bool handleBrowseDirectoryButton();
    void handleReplaceInFiles();
    bool collectScanFiles(const std::wstring& dir, bool recurse, bool includeHidden,
        HiddenSciGuard& guard, std::vector<std::filesystem::path>& files, const RunState& run);
    // Scan reporting. "searched" always means files whose content was actually
    // loaded and searched - skipped files are never counted as searched.
    std::wstring buildSkipBreakdown(const HiddenSciGuard& guard) const;
    std::wstring buildScanSuffix(const HiddenSciGuard& guard, size_t searchedCount) const;
    std::wstring buildSkipSentence(const HiddenSciGuard& guard) const;

#pragma endregion

#pragma region Find All
    std::wstring sanitizeSearchPattern(const std::wstring& raw);
    void trimHitToFirstLine(const std::function<LRESULT(UINT, WPARAM, LPARAM)>& sciSend, ResultDock::RawHit& h, int searchFlags);
    template <typename OnMatch> void findAll(const SearchContext& context, Sci_Position start, OnMatch&& onMatch);
    std::vector<ResultDock::RawHit> collectHits(const SearchContext& context, Sci_Position start);
    void handleFindAllButton();
    void handleFindAllInDocsButton();
    void handleFindInFiles();

#pragma endregion

#pragma region Find
    void handleFindNextButton();
    void handleFindPrevButton();
    SearchResult performRegexBackwardFallback(const SearchContext& context, SelectionRange range, LRESULT regionEnd);
    SearchResult performSingleSearch(const SearchContext& context, SelectionRange range, LRESULT regionEnd = -1, bool isBackward = false);
    SearchResult performSearchForward(const SearchContext& context, LRESULT start);
    SearchResult performSearchBackward(const SearchContext& context, LRESULT start);
    SearchResult performSearchColumn(const SearchContext& context, LRESULT start, bool isBackward);
    SearchResult performSearchSelection(const SearchContext& context, LRESULT start, bool isBackward);
    SearchResult performListSearchForward(const std::vector<ReplaceItemData>& list, LRESULT cursorPos, size_t& closestMatchIndex, const SearchContext& context);
    SearchResult walkListHits(bool forward, Sci_Position anchor, bool emptyAtAnchorBefore, bool restart, size_t& matchIndex, const SearchContext& context);
    ListHitWalk::Source listWalkSource(const SearchContext& context);
    std::uint64_t listWalkState(const SearchContext& context);
    void displayResultCentered(size_t posStart, size_t posEnd, bool isDownwards);
    void selectListItem(size_t matchIndex);
    void focusListRow(size_t rowIndex);
    void expandReplaceList();
    void updateSelectionScope();
    void captureCurrentSelectionAsScope();
    bool hasSelectionScope();
    bool scopeFrameApplies() const;
    void loadScopeFromFrame();
    void frameSelectionScope();
    void releaseSelectionScope();
    void releaseAllSelectionScopes();
    void applyScopeFrameStyle();
    void applyEditorColors();
    bool replaceMarksApply();
    void setReplaceMarkSource(const ReplaceItemData& item);
    void markReplacement(Sci_Position newLength);
    void applyReplaceMarksStyle();
    void applyReplaceMarksStroke();
    void clearReplaceMarks();
    static void applyReplaceMarksDwell(bool enabled);
    void jumpToReplacement(HWND view, ReplaceMarks::Span from, bool forward);
    void revertReplacements(HWND view, ReplaceMarks::Span span, bool selection);
    ListPlace findListEntry(int tabID, size_t entryID) const;
    ListPlace listPlaceOf(HWND view, ReplaceMarks::Span span, bool selection) const;
    std::wstring listEntryLabel(const ReplaceMarks::Source& source) const;
    void gotoListEntry(HWND view, ReplaceMarks::Span span, bool selection);
    void showReplaceMarkTip(HWND view, ReplaceMarks::Span mark, const ReplaceMarks::Stop* stop);
    void cancelReplaceMarkTip();
    bool replaceTipShown(HWND view) const;
    void prepareReplaceMarksMenu(HWND view, LPARAM screenPos);
    void fillReplaceMarksMenu(HMENU menu);
    bool runReplaceMarksMenu(UINT id);
    SelectionFrame::Send docSend() const;
    static SelectionFrame::Send viewSend(HWND hSci);
    std::wstring getSelectionScopeSuffix();

#pragma endregion

#pragma region Mark
    void handleMarkMatchesButton();
    int markString(const SearchContext& context, Sci_Position initialStart,
        const std::wstring& findText, int bookmarkMarkerID, const RunOptions& options);
    int calcMaxListSlots() const;
    void applyMatchMarksStyle();
    void recolorMatchMarks(HWND view);
    void handleClearTextMarksButton();
    void handleCopyMarkedTextToClipboardButton();
    void copyTextToClipboard(const std::wstring& text, int textCount);
    void updateTextMarkerStyles();
    static void applyFillIndicator(HWND hSci, int id, int style, COLORREF color, const EditorPalette::Theme& theme);
    // Result of scanning the replace list for enabled, non-empty, unique-signature
    // rows: which indices to run, and how many were skipped as exact duplicates
    // of an earlier row (same find text + same option flags).
    struct UniqueEnabledItems {
        std::vector<size_t> indices;
        size_t skippedDuplicates = 0;
    };
    UniqueEnabledItems getIndicesOfUniqueEnabledItems(bool removeDuplicates) const;

#pragma endregion

#pragma region CSV
    bool confirmColumnDeletion();
    void handleDeleteColumns();
    void handleCopyColumnsToClipboard();
    void handleColumnGridTabsButton();
    ColumnTabs::Settings flowTabsSettings() const;
    static ColumnTabs::Send directSend(HWND hSci);
    void afterFlowTabsChange(const std::vector<ColumnTabs::Range>& ranges, bool added, bool rescan);
    void syncFlowTabsState();
    void flushFlowTabsReplays();
    bool withFlowTabsLifted(const std::function<bool()>& body);
    LRESULT saveCopyWithoutPadding(const std::function<LRESULT()>& save);
    void onClipboardUpdate();
    void ensureModEventMask(HWND view = nullptr);
    void bindToView(int view);
    void handleDuplicatesButton();
    void findAndMarkDuplicates(bool showDialog = true);
    bool scanForDuplicates();
    bool validateAndRescanIfNeeded();
    void applyDuplicateMarks(bool bookmarks);
    void clearDuplicateMarks();
    void clearDuplicateIndicator();
    void applyDuplicateStyle();
    void clearDuplicateBookmarks();
    void showDeleteDuplicatesDialog();
    void deleteDuplicateLines();
    void clearFlowTabsIfAny();
    bool runCSVWithFlowTabs(CSVOp op, const std::function<bool()>& body);
    bool showFlowTabsIntroDialog(bool& dontShowFlag) const;
    ViewState saveViewState() const;
    void restoreViewStateExact(const ViewState& s);

#pragma endregion

#pragma region CSV Sort
    std::vector<CombinedColumns> extractColumnData(SIZE_T startLine, SIZE_T lineCount);
    size_t maxFieldCount(SIZE_T startLine, SIZE_T endLine) const;
    size_t csvRowsEnd() const;
    void sortRowsByColumn(SortDirection sortDirection);
    void reorderLinesInScintilla(const std::vector<size_t>& sortedIndex);
    bool restoreOriginalLineOrder(const std::vector<size_t>& originalOrder);
    void updateSortButtonSymbols();
    void handleSortStateAndSort(SortDirection direction);
    void followLineOrder(const SCNotification* notifyCode);
    void endSortState();
    void detectNumericColumns(std::vector<CombinedColumns>& data);
    int compareColumnValue(const ColumnValue& left, const ColumnValue& right);

#pragma endregion

#pragma region Scope
    ColumnInput readColumnInput() const;
    bool parseColumnAndDelimiterData(const ColumnInput& input);
    bool validateDelimiterData();
    bool loadDelimitersForScan(const ColumnInput& input);
    void discardDelimiterSnapshot();
    void findAllDelimitersInDocument();
    LineInfo readDelimitersInLine(LRESULT line);
    void findDelimitersInLine(LRESULT line);
    ColumnInfo getColumnInfo(LRESULT startPosition);
    bool extractColumnsForLine(LRESULT line,
        std::vector<std::string>& out) const;
    void invalidateCSVRowCache() const;
    bool ensureCSVHeaderMap() const;
    LRESULT adjustForegroundForDarkMode(LRESULT textColor, LRESULT backgroundColor);
    void initializeColumnStyles();
    void applyColumnStyleColors(HWND hSci);
    void handleHighlightColumnsInDocument();
    void reapplyColumnHighlighting();
    void restoreColumnVisuals();
    void highlightColumnsInLine(LRESULT line);
    void styleColumnsInLine(LRESULT line, const LineInfo& lineInfo);
    void fixHighlightAtDocumentEnd();
    void handleClearColumnMarks();
    void clearColumnStyles();
    std::wstring addLineAndColumnMessage(LRESULT pos);
    void updateDelimitersInDocument(SIZE_T lineNumber, SIZE_T blockCount, ChangeType changeType);
    void processLogForDelimiters();
    void handleDelimiterPositions(DelimiterOperation operation);
    void handleClearDelimiterState();
    void resetDelimiterState();
    void parkCSVView();
    void resumeCSVView(UINT_PTR buffer);
    void noteCSVText();
    void dropCSVView();
    bool columnDataFitsText() const;
    void noteHighlight();
    CSVDocState::Snapshot csvSnapshot() const;

#pragma endregion

#pragma region Utilities
    std::string convertAndExtendW(const std::wstring& input, bool extended, UINT cp) const;
    std::string convertAndExtendW(const std::wstring& input, bool extended);
    std::string convertReplacementW(const std::wstring& input, bool extended, UINT cp, bool strict, bool& lossy) const;
    static void addStringToComboBoxHistory(HWND hComboBox, const std::wstring& str, int maxItems = 100);
    std::wstring getTextFromDialogItem(HWND hwnd, int itemID) const;
    void setTextInDialogItem(HWND hDlg, int itemID, const std::wstring& text);
    void setSelections(bool select, bool onlySelected = false);
    void setOptionForSelection(SearchOption option, bool value);
    void showStatusMessage(const std::wstring& messageText, MessageStatus status, bool isNotFound = false, bool isTransient = false);
    std::wstring buildListEnableStatus() const;
    void drainMessageQueue();
    void applyThemePalette();
    void refreshColumnStylesIfNeeded();
    std::wstring getShortenedFilePath(const std::wstring& path, int maxLength, HDC hDC = nullptr);
    std::wstring buildProgressStatus(const std::wstring& prefix, const std::wstring& path);
    void showScanProgress(int done, int total, const std::wstring& path);
    std::wstring getSelectedText();
    std::wstring escapeForExtendedMode(const std::wstring& s);
    std::wstring escapeForRegexMode(const std::wstring& s);
    LRESULT getEOLLengthForLine(LRESULT line);
    std::string getEOLStyle();
    sptr_t send(unsigned int iMessage, uptr_t wParam = 0, sptr_t lParam = 0, bool useDirect = true) const;
    bool normalizeAndValidateNumber(std::string& str);
    int getFontHeight(HWND hwnd, HFONT hFont);
    std::vector<NumberRanges::Range> parseNumberRanges(const std::wstring& input, int maxValue, const std::wstring& errorMessage);
    UINT getCurrentDocCodePage();
    Sci_Position advanceAfterMatch(const SearchResult& r);
    Sci_Position ensureForwardProgress(Sci_Position nextPos, const SearchResult& r);
    void forceWrapRecalculation();

#pragma endregion

#pragma region FileOperations
    std::wstring promptSaveListToFile(const TabState* tabHint = nullptr);
    bool saveListToFile(const std::wstring& filePath, const std::vector<ReplaceItemData>& list);
    bool saveTabToFile(const std::wstring& filePath, const std::vector<ReplaceItemData>& list, const TabState& tab);
    void loadListFromFileSilent(const std::wstring& filePath, std::vector<ReplaceItemData>& list, TabState* tabForSettings = nullptr, bool raiseLegacyDialog = false);
    void autoShowCommentsColumn();
    void checkForFileChangesAtStartup();
    void saveAllTabs();

#pragma endregion

#pragma region INI
    void saveSettings();
    int checkForUnsavedChanges(int tabIndex);
    void loadSettings();
    void syncHistoryToCache(HWND hComboBox, const std::wstring& keyPrefix);

    // Multi-tab helpers. Live state stays in the legacy members; a TabState
    // is a snapshot swapped in/out on tab switch.
    void ensurePrimaryTabExists();
    void captureStateIntoTab(TabState& tab);
    void restoreStateFromTab(const TabState& tab);
    void readColumnWidthsFromListView();

    // Multi-tab persistence.
    void writeTabsToConfig();
    void loadTabsFromConfig();
    void migrateLegacyList();
    void migrateLegacyColumnVisibility(TabState& tab);
    void dropLegacyConfigEntries();
    void saveAllTabSnapshots();
    void cleanupOrphanSnapshots();
    void checkSingleTabForFileChange(int tabIndex);

#pragma endregion

#pragma region Tabs

    // Tab control rendering.
    void rebuildTabControl();
    void layoutTabStrip();
    TabStripLayout::Metrics tabStripMetrics();
    void refreshTabLabels(int from, int to);
    void showTabListPopup();
    void ensureTabVisible(int tabIndex);
    void scrollTabStrip(int direction);
    void updateTabTooltip();
    static std::wstring truncateTabName(const std::wstring& name, size_t maxChars = 14);
    std::wstring buildTabLabel(int tabIndex) const;
    void markActiveTabDirty();
    void clearTabDirty(int tabIndex);
    void setBottomRowVisible(bool visible);
    void switchToTab(int newIndex);
    static std::wstring untitledTabName(int number);
    void addNewTab();
    void applyDefaultColumnState();
    void copyLayoutFields(const TabState& src, TabState& dst) const;
    void inheritLayoutFromActiveTab(TabState& dst) const;
    void moveTab(int fromIdx, int toIdx);

    // Tab context menu actions.
    void showTabContextMenu(int tabIndex, int screenX, int screenY);
    void onTabRename(int tabIndex);
    void onTabDuplicate(int tabIndex);
    void onTabToggleOnePass(int tabIndex);
    bool onePassReplaceAll(const SearchContext& startCtx, Sci_Position fixedStart, int& totalReplaceCount, const RunOptions& options, RunState& run);
    void onTabClose(int tabIndex);
    void onTabCloseOthers(int keepTabIndex);
    void onTabCloseAll();
    void onTabSave(int tabIndex);
    void onTabSaveAs(int tabIndex);
    void onTabSaveACopy(int tabIndex);
    void onTabReload(int tabIndex);
    void onTabOpenFileLocation(int tabIndex);
    void onTabApplyLayoutToAll(int sourceTabIndex);
    int findTabByFilePath(const std::wstring& filePath) const;

    // Inline rename editing on a tab.
    void beginInlineTabRename(int tabIndex);
    void commitInlineTabRename();
    void cancelInlineTabRename();
    void renameTabFile(int tabIndex);
    static LRESULT CALLBACK tabRenameEditProc(HWND, UINT, WPARAM, LPARAM,
        UINT_PTR, DWORD_PTR);
    static LRESULT CALLBACK tabControlSubclassProc(HWND, UINT, WPARAM, LPARAM,
        UINT_PTR, DWORD_PTR);
    static LRESULT CALLBACK tabRenameMouseHookProc(int, WPARAM, LPARAM);

#pragma endregion

#pragma region Debug DPI Information
    void showDPIAndFontInfo();
    static void displayLogChangesInMessageBox();

    // Tandem mode internals. Timer-driven follow, drag-time magnet,
    // and the free <-> docked state-transition helpers.
    void onTandemTick();                    // docked tick: follow N++
    void onTandemFreeTick();                // free tick: re-engage when N++ approaches
    void applyTandemLayout(const RECT& nppRect);
    void tandemHandleMoving(RECT* pTargetRect);     // WM_MOVING snap
    void tandemLiveSeamFollow(RECT* pSizingRect);   // WM_SIZING: host follows the seam live
    void tandemHandleExitSizeMove();                // WM_EXITSIZEMOVE state transition
    void tandemDockToCurrentEdge();         // free -> docked (captures desired sizes)
    bool tandemDockIfNearHost();            // dock only when MR sits at a host edge
    void tandemReleaseHostStrip(TandemDockEdge edge); // give the tracked strip back to the host
    LRESULT tandemFilterHitTest(LRESULT hit) const;   // hide resize handles of the slaved axis
    void tandemPersistEdgeToINI() const;    // write last dock edge to INI cache
    bool tandemLoadEdgeFromINI();           // read last dock edge; false if no persisted value
    bool tandemRestoreFromINIIfEnabled();   // silent startup restore; returns whether state changed
#pragma endregion

};

extern MultiReplace g_multiReplace;

#endif // MULTI_REPLACE_H