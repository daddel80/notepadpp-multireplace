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

// What the MultiReplacePanel*.cpp files have in common. They are the parts of one class,
// no other file includes this.

#include "MultiReplacePanel.h"
#include "ConfigManager.h"
#include "CSVListFormat.h"
#include "LanguageManager.h"
#include "UndoRedoManager.h"

#include <string>
#include <windows.h>

inline LanguageManager& LM = LanguageManager::instance();
inline ConfigManager& CFG = ConfigManager::instance();
inline UndoRedoManager& URM = UndoRedoManager::instance();

// Messages of the panel window; WM_APP + 1 to 3 are in StaticDialog/resource.h

// A Flow Tabs undo marker reached by undo or redo: replayed once Scintilla has finished the step
inline constexpr UINT WM_FLOWTAB_UNDO = WM_APP + 4;
inline constexpr UINT WM_TANDEM_SNAP = WM_APP + 5;    // LL hook -> snap the pair
inline constexpr UINT WM_REPLACE_MARKS_STROKE = WM_APP + 6;   // the views have their new DPI: the marks follow it
inline constexpr UINT WM_FLOWTAB_LEFT = WM_APP + 7;   // the switch that left an aligned document is over

// The wait cursor while Flow Tabs work through a large document
class WaitCursor {
    HCURSOR _previous;
public:
    WaitCursor() : _previous(::SetCursor(::LoadCursor(nullptr, IDC_WAIT))) {}
    ~WaitCursor() { ::SetCursor(_previous); }
    WaitCursor(const WaitCursor&) = delete;
    WaitCursor& operator=(const WaitCursor&) = delete;
};

// The text of one entry in the list of a combo box, empty if there is no such entry
inline std::wstring comboItemText(HWND combo, int index)
{
    const LRESULT length = ::SendMessage(combo, CB_GETLBTEXTLEN, static_cast<WPARAM>(index), 0);
    if (length == CB_ERR) return {};

    std::wstring text(static_cast<size_t>(length) + 1, L'\0');
    ::SendMessage(combo, CB_GETLBTEXT, static_cast<WPARAM>(index), reinterpret_cast<LPARAM>(text.data()));
    text.resize(static_cast<size_t>(length));
    return text;
}

// The concrete on-disk format a save should produce.
// Format derived from a path's extension by resolveFormat().
struct FileFormat {
    CSVListFormat::Dialect dialect = CSVListFormat::Dialect::MR;
    bool    hasSettingsBlock = true;
    bool    isInternalSnapshot = false;
    wchar_t delimiter = L',';
};

// Defined in MultiReplacePanel.cpp
std::wstring lowerExtension(const std::wstring& path);
std::wstring applyExtensionForFilter(const std::wstring& path, int filterIndex);
FileFormat resolveFormat(const std::wstring& path);
int resolveBookmarkMarkerID();
