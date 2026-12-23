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

#include <windows.h>
#include <shlwapi.h>           // For PathMatchSpecW
#include <string>
#include <string_view>
#include <vector>
#include <filesystem>
#include <fstream>
#include <sstream>
#include "AtomicFile.h"
#include "Encoding.h"
#include "FileLoad.h"
#include "StringUtils.h"       // For splitFilterPatterns
#include "Notepad_plus_msgs.h" // For NPPM_*
#include "Scintilla.h"         // For SCI_*
#pragma comment(lib, "shlwapi.lib")

extern NppData g_nppData;       // defined in PluginDefinition.cpp

class HiddenSciGuard {
public:
    // ========================================================================
    // Configuration
    // ========================================================================

    // Default max file size in MB (0 = unlimited, same as N++)
    static constexpr size_t DEFAULT_MAX_FILE_SIZE_MB = 0;

    using LoadKind = FileLoad::LoadKind;
    using SkipReason = FileLoad::SkipReason;

    // ========================================================================
    // Configuration setters/getters (for INI/Config Panel)
    // ========================================================================

    // Enable/disable file size limit (default: disabled = unlimited)
    void setFileSizeLimitEnabled(bool enabled) { _limitFileSize = enabled; }
    bool isFileSizeLimitEnabled() const { return _limitFileSize; }

    // Set max file size in MB (only applies if limit is enabled)
    void setMaxFileSizeMB(size_t sizeMB) { _maxFileSizeMB = sizeMB; }
    size_t getMaxFileSizeMB() const { return _maxFileSizeMB; }

    // Enable/disable skipping of binary files (default: enabled)
    void setSkipBinaryEnabled(bool enabled) { _skipBinaryFiles = enabled; }
    bool isSkipBinaryEnabled() const { return _skipBinaryFiles; }

    // Enable/disable lossless-roundtrip verification after decode (Replace in Files)
    void setVerifyRoundtrip(bool enabled) { _verifyRoundtrip = enabled; }
    bool isVerifyRoundtrip() const { return _verifyRoundtrip; }

    // Get effective max size in bytes (0 if unlimited)
    size_t getEffectiveMaxFileSize() const {
        if (!_limitFileSize || _maxFileSizeMB == 0)
            return 0;  // unlimited
        return _maxFileSizeMB * 1024 * 1024;
    }

    // ========================================================================
    // Constructor / Destructor
    // ========================================================================

    HiddenSciGuard() = default;
    ~HiddenSciGuard() { release(); }

    HiddenSciGuard(const HiddenSciGuard&) = delete;
    HiddenSciGuard& operator=(const HiddenSciGuard&) = delete;

    // ========================================================================
    // 0) Bind the hidden Scintilla buffer
    // ========================================================================

    // Notepad++ frees the Scintillas it creates for plugins only on exit, so one hidden
    // view serves all runs, one run at a time; each run gets a document of its own
    bool create()
    {
        release();
        resetSkipCounters();

        View& view = sharedView();
        if (view.busy || !openView())
            return false;

        view.busy = true;
        _hSci = view.hSci;
        _fn = view.fn;
        _pData = view.pData;
        return newDocument();
    }

    // Ends the run: its document is freed, the view stays for the next run.
    // Closing Notepad++ during a run destroys the view first: then nothing is left to free.
    void release()
    {
        if (!_fn)
            return;
        if (::IsWindow(_hSci))
            _fn(_pData, SCI_SETDOCPOINTER, 0, 0);
        sharedView().busy = false;
        _hSci = nullptr;
        _fn = nullptr;
        _pData = 0;
    }

    // Sends a message to a document no view has to show: the hidden view takes it in for that moment,
    // also during a run, which finds its own document there afterwards
    static sptr_t sendToDocument(sptr_t document, unsigned int iMessage)
    {
        if (!openView())
            return 0;
        const View view = sharedView();
        const sptr_t own = view.fn(view.pData, SCI_GETDOCPOINTER, 0, 0);
        view.fn(view.pData, SCI_ADDREFDOCUMENT, 0, own);        // keep it alive
        view.fn(view.pData, SCI_SETDOCPOINTER, 0, document);
        const sptr_t result = view.fn(view.pData, iMessage, 0, 0);
        view.fn(view.pData, SCI_SETDOCPOINTER, 0, own);
        view.fn(view.pData, SCI_RELEASEDOCUMENT, 0, own);       // drop keep-alive ref
        return result;
    }

    // ========================================================================
    // 1) Filter parsing
    // ========================================================================

    void parseFilter(const std::wstring& filterString) {
        _includePatterns.clear();
        _excludePatterns.clear();
        _excludeFolders.clear();
        _excludeFoldersRecursive.clear();

        // Semicolon is the only separator - splitting on whitespace would make
        // a pattern containing a space ("my report.txt") impossible to express.
        for (const std::wstring& tok : StringUtils::splitFilterPatterns(filterString)) {
            if (tok.rfind(L"!+", 0) == 0) {
                _excludeFoldersRecursive.push_back(tok.substr(2));
            }
            else if (tok.rfind(L"!", 0) == 0) {
                if (tok.size() > 1 && tok[1] == L'\\')
                    _excludeFolders.push_back(tok.substr(2));
                else
                    _excludePatterns.push_back(tok.substr(1));
            }
            else {
                _includePatterns.push_back(tok);
            }
        }
        // If the user only provides exclusion patterns, assume a base of *.* for inclusion
        if (_includePatterns.empty() &&
            (!_excludePatterns.empty() ||
                !_excludeFolders.empty() ||
                !_excludeFoldersRecursive.empty()))
        {
            _includePatterns.push_back(L"*.*");
        }
    }

    // ========================================================================
    // 2) Apply the filter: folder rules once per folder, file rules on the name
    //    (hidden-folder handling lives in the directory enumeration)
    // ========================================================================

    // !+x: the folder is left out with everything below it
    bool excludesFolder(const std::wstring& folderName) const
    {
        for (const auto& rawPat : _excludeFoldersRecursive) {
            std::wstring_view pat = rawPat;
            if (!pat.empty() && (pat.front() == L'\\' || pat.front() == L'/'))
                pat.remove_prefix(1);

            if (PathMatchSpecW(folderName.c_str(), std::wstring{ pat }.c_str()))
                return true;
        }
        return false;
    }

    // !+x on the scan root: the root and every folder above it count, up to the drive
    bool excludesRoot(const std::filesystem::path& root) const
    {
        for (auto dir = root; !dir.empty() && dir != dir.root_path(); dir = dir.parent_path())
            if (excludesFolder(dir.filename().wstring()))
                return true;
        return false;
    }

    // !\x: the files directly inside the folder are left out, its subfolders are not
    bool excludesFilesIn(const std::wstring& folderName) const
    {
        for (const auto& pat : _excludeFolders)
            if (PathMatchSpecW(folderName.c_str(), pat.c_str()))
                return true;
        return false;
    }

    // !*.log excludes, *.cpp includes: the file name alone decides
    bool matchFileName(const wchar_t* fileName) const
    {
        for (const auto& pat : _excludePatterns)
            if (PathMatchSpecW(fileName, pat.c_str()))
                return false;

        if (_includePatterns.empty())
            return true;

        for (const auto& pat : _includePatterns)
            if (PathMatchSpecW(fileName, pat.c_str()))
                return true;

        return false;
    }

    // ========================================================================
    // 3) File Loading Pipeline (shared by Find in Files and Replace in Files)
    // ========================================================================

    // Loads a file and decides ONCE how it is to be searched (FileLoad::load), counting a skip.
    SkipReason loadTextFile(const std::filesystem::path& fp, std::string& content,
        Encoding::EncodingInfo& enc, LoadKind& kind)
    {
        const FileLoad::Result loaded = FileLoad::load(fp, loadOptions(), content);
        enc = loaded.enc;
        kind = loaded.kind;
        return fail(loaded.skip);
    }

    // This run's load settings, for loading on worker threads
    FileLoad::Options loadOptions() const
    {
        FileLoad::Options options;
        options.maxFileSize = getEffectiveMaxFileSize();
        options.skipBinary = _skipBinaryFiles;
        options.verifyRoundtrip = _verifyRoundtrip;
        return options;
    }

    // Skip counters (surfaced in the search summary)
    size_t getSkippedBinaryCount() const      { return _skippedBinaryCount; }
    size_t getSkippedLargeCount() const       { return _skippedLargeCount; }
    size_t getSkippedUnreadableCount() const  { return _skippedUnreadableCount; }
    size_t getSkippedUndecodableCount() const { return _skippedUndecodableCount; }
    size_t getSkippedReadOnlyCount() const    { return _skippedReadOnlyCount; }
    size_t getSkippedOpenUnsavedCount() const { return _skippedOpenUnsavedCount; }
    size_t getSkippedUnencodableCount() const { return _skippedUnencodableCount; }
    size_t getSkippedUnwritableCount() const  { return _skippedUnwritableCount; }
    size_t getSkippedTotalCount() const {
        return _skippedBinaryCount + _skippedLargeCount
             + _skippedUnreadableCount + _skippedUndecodableCount
             + _skippedReadOnlyCount + _skippedOpenUnsavedCount
             + _skippedUnencodableCount + _skippedUnwritableCount;
    }

    void resetSkipCounters() {
        _skippedBinaryCount = 0;
        _skippedLargeCount = 0;
        _skippedUnreadableCount = 0;
        _skippedUndecodableCount = 0;
        _skippedReadOnlyCount = 0;
        _skippedOpenUnsavedCount = 0;
        _skippedUnencodableCount = 0;
        _skippedUnwritableCount = 0;
        _unreadableFolderCount = 0;
    }

    // For skips the caller decides: read-only, open with unsaved changes, oversized
    // live document, replacement not encodable in the file's codepage, failed write
    void noteSkip(SkipReason reason) { fail(reason); }

    // Folders the directory scan could not read; not part of the file total
    void noteUnreadableFolders(size_t count) { _unreadableFolderCount += count; }
    size_t getUnreadableFolderCount() const  { return _unreadableFolderCount; }

    // ========================================================================
    // 3b) Attach a live N++ document for searching (N++'s findInFilelist
    //     technique via SCI_SETDOCPOINTER). While attached, no document-
    //     mutating call may run - the document belongs to the user's tab.
    // ========================================================================

    struct AttachedDoc {
        HiddenSciGuard* _g = nullptr;
        sptr_t _ownDoc = 0;

        AttachedDoc() = default;
        AttachedDoc(const AttachedDoc&) = delete;
        AttachedDoc& operator=(const AttachedDoc&) = delete;

        void attach(HiddenSciGuard& guard, sptr_t foreignDoc) {
            _g = &guard;
            _ownDoc = _g->_fn(_g->_pData, SCI_GETDOCPOINTER, 0, 0);
            _g->_fn(_g->_pData, SCI_ADDREFDOCUMENT, 0, _ownDoc);      // keep ours alive
            _g->_fn(_g->_pData, SCI_SETDOCPOINTER, 0, foreignDoc);   // releases ours, refs foreign
        }
        ~AttachedDoc() {
            if (!_g || !::IsWindow(_g->_hSci)) return;
            _g->_fn(_g->_pData, SCI_SETDOCPOINTER, 0, _ownDoc);       // releases foreign, refs ours
            _g->_fn(_g->_pData, SCI_RELEASEDOCUMENT, 0, _ownDoc);     // drop keep-alive ref
        }
    };

    // ========================================================================
    // 4) Write file to disk (atomic: temp file + replace)
    // ========================================================================

    bool writeFile(const std::filesystem::path& fp, const std::string& data) const {
        return AtomicFile::write(fp, data);
    }

    // ========================================================================
    // 5) Hidden-buffer helpers
    // ========================================================================

    // Ends with a single empty selection at 0: a defined scan start. Without window work per
    // file: SCI_CLEARALL would discard the font data of the view, SCI_GOTOPOS lay out line 0.
    // False if Scintilla could not take the whole text (out of memory).
    bool setText(const std::string& txt, int codepage) {
        if (!_fn || !_pData) return false;
        // After a failed allocation Scintilla refuses every further change to that document
        if (!bufferIntact() && !newDocument()) return false;
        _fn(_pData, SCI_SETSTATUS, SC_STATUS_OK, 0);
        _fn(_pData, SCI_DELETERANGE, 0, _fn(_pData, SCI_GETLENGTH, 0, 0));
        _fn(_pData, SCI_SETCODEPAGE, codepage, 0);
        _fn(_pData, SCI_APPENDTEXT, txt.length(), reinterpret_cast<sptr_t>(txt.data()));
        _fn(_pData, SCI_SETEMPTYSELECTION, 0, 0);
        return bufferIntact() && static_cast<size_t>(_fn(_pData, SCI_GETLENGTH, 0, 0)) == txt.length();
    }

    // False once Scintilla failed an operation on the buffer; regex warnings do not count
    bool bufferIntact() const {
        const sptr_t status = _fn(_pData, SCI_GETSTATUS, 0, 0);
        return !(status > SC_STATUS_OK && status < SC_STATUS_WARN_START);
    }

    std::string getText() const
    {
        if (!_fn || !_pData) return {};
        Sci_Position len = _fn(_pData, SCI_GETLENGTH, 0, 0);
        if (len <= 0) return {};
        std::string buf(static_cast<size_t>(len), '\0');
        Sci_TextRangeFull tr;
        tr.chrg.cpMin = 0;
        tr.chrg.cpMax = len;
        tr.lpstrText = buf.data();
        _fn(_pData, SCI_GETTEXTRANGEFULL, 0, reinterpret_cast<sptr_t>(&tr));
        return buf;
    }

    // ========================================================================
    // 6) Debug helpers
    // ========================================================================

    std::wstring getFilterDebugString() const {
        std::wstringstream dbg;
        dbg << L"--- Internal Filter State ---\n";

        dbg << L"Include Patterns (" << _includePatterns.size() << L"):\n";
        if (_includePatterns.empty()) dbg << L"  (none)\n";
        for (const auto& p : _includePatterns) dbg << L"  '" << p << L"'\n";

        dbg << L"\nExclude Patterns (" << _excludePatterns.size() << L"):\n";
        if (_excludePatterns.empty()) dbg << L"  (none)\n";
        for (const auto& p : _excludePatterns) dbg << L"  '!" << p << L"'\n";

        dbg << L"\nExclude Folders (" << _excludeFolders.size() << L"):\n";
        if (_excludeFolders.empty()) dbg << L"  (none)\n";
        for (const auto& p : _excludeFolders) dbg << L"  '!\\" << p << L"'\n";

        dbg << L"\nExclude Folders (recursive) (" << _excludeFoldersRecursive.size() << L"):\n";
        if (_excludeFoldersRecursive.empty()) dbg << L"  (none)\n";
        for (const auto& p : _excludeFoldersRecursive) dbg << L"  '!+" << p << L"'\n";

        dbg << L"\n--- File Size Limit ---\n";
        if (_limitFileSize) {
            dbg << L"  Enabled: " << _maxFileSizeMB << L" MB\n";
        }
        else {
            dbg << L"  Disabled (unlimited)\n";
        }

        dbg << L"\n--- Skip Statistics ---\n";
        dbg << L"  Binary Files:      " << _skippedBinaryCount << L"\n";
        dbg << L"  Large Files:       " << _skippedLargeCount << L"\n";
        dbg << L"  Unreadable Files:  " << _skippedUnreadableCount << L"\n";
        dbg << L"  Undecodable Files: " << _skippedUndecodableCount << L"\n";
        dbg << L"  Read-only Files:   " << _skippedReadOnlyCount << L"\n";
        dbg << L"  Open Unsaved:      " << _skippedOpenUnsavedCount << L"\n";
        dbg << L"  Unencodable Files: " << _skippedUnencodableCount << L"\n";
        dbg << L"  Unwritable Files:  " << _skippedUnwritableCount << L"\n";
        dbg << L"  Unreadable Dirs:   " << _unreadableFolderCount << L"\n";

        return dbg.str();
    }

    // ========================================================================
    // Public members
    // ========================================================================

    HWND        _hSci = nullptr;
    SciFnDirect _fn = nullptr;
    sptr_t      _pData = 0;

private:
    // The hidden view all runs share
    struct View {
        HWND        hSci = nullptr;
        SciFnDirect fn = nullptr;
        sptr_t      pData = 0;
        bool        busy = false;
    };

    static View& sharedView()
    {
        static View view;
        return view;
    }

    // The hidden view is there: Notepad++ makes it on the first use. False if it could not
    static bool openView()
    {
        View& view = sharedView();
        if (view.hSci && ::IsWindow(view.hSci))
            return true;
        view = View{};
        const HWND h = reinterpret_cast<HWND>(::SendMessage(g_nppData._nppHandle, NPPM_CREATESCINTILLAHANDLE, 0, 0));
        if (!h)
            return false;
        const auto f = reinterpret_cast<SciFnDirect>(::SendMessage(h, SCI_GETDIRECTFUNCTION, 0, 0));
        const sptr_t d = ::SendMessage(h, SCI_GETDIRECTPOINTER, 0, 0);
        if (!f || !d)
            return false;
        f(d, SCI_SETMODEVENTMASK, SC_MOD_NONE, 0);   // N++ would pass every file load on to all plugins
        view = View{ h, f, d, false };
        return true;
    }

    // Own document: a scan never styles, so no style byte per character, and 64-bit
    // line positions for binaries over 2 GB. The view holds the only reference.
    bool newDocument()
    {
        const sptr_t doc = _fn(_pData, SCI_CREATEDOCUMENT, 0, SC_DOCUMENTOPTION_STYLES_NONE | SC_DOCUMENTOPTION_TEXT_LARGE);
        if (!doc)
            return false;
        _fn(_pData, SCI_SETDOCPOINTER, 0, doc);
        _fn(_pData, SCI_RELEASEDOCUMENT, 0, doc);
        _fn(_pData, SCI_SETCODEPAGE, SC_CP_UTF8, 0);
        _fn(_pData, SCI_SETUNDOCOLLECTION, 0, 0);
        return true;
    }

    // Counts the skip and hands the reason back to the caller
    SkipReason fail(SkipReason reason) {
        switch (reason) {
        case SkipReason::Binary:      ++_skippedBinaryCount;      break;
        case SkipReason::TooLarge:    ++_skippedLargeCount;       break;
        case SkipReason::Unreadable:  ++_skippedUnreadableCount;  break;
        case SkipReason::Undecodable: ++_skippedUndecodableCount; break;
        case SkipReason::ReadOnly:    ++_skippedReadOnlyCount;    break;
        case SkipReason::OpenUnsaved: ++_skippedOpenUnsavedCount; break;
        case SkipReason::Unencodable: ++_skippedUnencodableCount; break;
        case SkipReason::Unwritable:  ++_skippedUnwritableCount;  break;
        case SkipReason::None:        break;
        }
        return reason;
    }

    std::vector<std::wstring> _includePatterns;
    std::vector<std::wstring> _excludePatterns;
    std::vector<std::wstring> _excludeFolders;
    std::vector<std::wstring> _excludeFoldersRecursive;

    // Skip counters (per operation; reset in create())
    size_t _skippedBinaryCount = 0;
    size_t _skippedLargeCount = 0;
    size_t _skippedUnreadableCount = 0;
    size_t _skippedUndecodableCount = 0;
    size_t _skippedReadOnlyCount = 0;
    size_t _skippedOpenUnsavedCount = 0;
    size_t _skippedUnencodableCount = 0;
    size_t _skippedUnwritableCount = 0;
    size_t _unreadableFolderCount = 0;

    // Configuration
    size_t _maxFileSizeMB = DEFAULT_MAX_FILE_SIZE_MB;
    bool _limitFileSize = false;    // false = unlimited (default)
    bool _skipBinaryFiles = true;   // true = grep-style binary skip (default)
    bool _verifyRoundtrip = false;  // true = refuse lossy decodes (Replace in Files)
};