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

#include "StaticDialog/StaticDialog.h"
#include "PluginInterface.h"
#include "TextReplaceAnimation.h"
#include <string>

extern NppData g_nppData;

class AboutDialog : public StaticDialog
{
public:
    AboutDialog() = default;
    ~AboutDialog();

    void doDialog();

protected:
    intptr_t CALLBACK run_dlgProc(UINT message, WPARAM wParam, LPARAM lParam) override;

private:
    static LRESULT CALLBACK websiteLinkProc(HWND hwnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);
    static LRESULT CALLBACK nameStaticProc(HWND hwnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);

    void createFonts();
    void applyFonts();

    void swapName();
    void advanceNameSwap();
    void endNameSwap();
    void showSwapStatus(bool show);
    void drawName(const DRAWITEMSTRUCT& dis) const;
    void drawStatus(const DRAWITEMSTRUCT& dis) const;

    HFONT _hFont = nullptr;
    HFONT _hUnderlineFont = nullptr;

    TextReplaceAnimation _nameSwap;
    std::wstring _name;
    bool _nameSwapped = false;
};