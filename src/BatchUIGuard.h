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
#include "DialogFreeze.h"
#include "MultiReplacePanel.h"

// RAII guard for batch UI state: panel frozen except Cancel, window kept above its owner
class BatchUIGuard {
    MultiReplace* _self;
    HWND _hDlg;
    DialogFreeze _freeze;
public:
    BatchUIGuard(MultiReplace* s, HWND h)
        : _self(s), _hDlg(h), _freeze(h, GetDlgItem(h, IDC_CANCEL_REPLACE_BUTTON)) { _self->setBatchWindowState(_hDlg, true); }
    ~BatchUIGuard() { _self->setBatchWindowState(_hDlg, false); }

    BatchUIGuard(const BatchUIGuard&) = delete;            // prevent accidental copies
    BatchUIGuard& operator=(const BatchUIGuard&) = delete; // prevent accidental copies
};
