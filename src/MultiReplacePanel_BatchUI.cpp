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

#include "MultiReplacePanel.h"
#include <windows.h>

// Window state for batch operations; the controls are frozen by BatchUIGuard
void MultiReplace::setBatchWindowState(HWND hDlg, bool inProgress) {
    // Keep above owner during batch (not global topmost)
    _keepOnTopDuringBatch = inProgress;
    SetWindowLongPtr(hDlg, GWLP_HWNDPARENT, (LONG_PTR)g_nppData._nppHandle);

    if (inProgress) {
        SetWindowPos(hDlg, HWND_TOP, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_SHOWWINDOW);
        setWindowTransparency(hDlg, _foregroundTransparency);
    }
    else {
        const bool isActive = (GetActiveWindow() == hDlg);
        setWindowTransparency(hDlg, isActive ? _foregroundTransparency : _backgroundTransparency);
    }
}