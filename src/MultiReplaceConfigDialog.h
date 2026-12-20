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
#include "DPIManager.h"
#include <CommCtrl.h>
#include <windowsx.h>
#include <vector>
#include <cstddef>

#define IDC_BTN_RESET 3001

class MultiReplaceConfigDialog : public StaticDialog
{
public:
    MultiReplaceConfigDialog() = default;
    ~MultiReplaceConfigDialog();

    void init(HINSTANCE hInst, HWND hParent);
    void refreshUILanguage();
    void onThemeChanged();

protected:
    intptr_t CALLBACK run_dlgProc(UINT message, WPARAM wParam, LPARAM lParam) override;

private:
    // -------------------------------------------------------------------------
    // UI Creation & Management
    // -------------------------------------------------------------------------
    void createUI();
    void initUI();
    void resizeUI();
    void showCategory(int index);
    HWND createPanel();
    void applyInternalTheme();

    // -------------------------------------------------------------------------
    // Font & DPI Handling
    // -------------------------------------------------------------------------
    void createFonts();
    void cleanupFonts();
    void applyFonts();
    int scaleX(int value) const;
    int scaleY(int value) const;
    SIZE scaledWindowSize() const;
    int getFontHeight(HWND hwnd, HFONT hFont);
    void calculateControlHeights();

    // -------------------------------------------------------------------------
    // Business Logic
    // -------------------------------------------------------------------------
    void resetToDefaults();
    void loadSettingsToConfigUI(bool reloadFile = true);
    void applyConfigToSettings();

    // -------------------------------------------------------------------------
    // Control Creation Helpers
    // -------------------------------------------------------------------------
    HWND createGroupBox(HWND parent, int left, int top, int width, int height,
        int id, const TCHAR* text);
    HWND createCheckBox(HWND parent, int left, int top, int width,
        int id, const TCHAR* text);
    HWND createStaticText(HWND parent, int left, int top, int width, int height,
        int id, const TCHAR* text, DWORD extraStyle = 0);
    HWND createNumberEdit(HWND parent, int left, int top, int width, int height,
        int id);
    HWND createComboDropDownList(HWND parent, int left, int top, int width, int height,
        int id);
    HWND createTrackbarHorizontal(HWND parent, int left, int top, int width, int height,
        int id);
    HWND createSlider(HWND parent, int left, int top, int width, int height,
        int id, int minValue, int maxValue, int tickMark = -1);
    HWND createHelpMarker(HWND parent, int id, int x, int y, int width, int height);
    void placeHelpMarkers();

    // Message Handlers
    INT_PTR handleCtlColorStatic(WPARAM wParam, LPARAM lParam);

    // -------------------------------------------------------------------------
    // Specific Panel Builders
    // -------------------------------------------------------------------------
    void createSearchReplacePanelControls();
    void createFileSearchPanelControls();
    void createListViewLayoutPanelControls();
    void createAppearancePanelControls();
    void createCSVOptionsPanelControls();
    void createExportPanelControls();

    // -------------------------------------------------------------------------
    // Members
    // -------------------------------------------------------------------------
    // UI Handles
    HWND _hCategoryList = nullptr;
    HWND _hCloseButton = nullptr;
    HWND _hResetButton = nullptr;

    HWND _hSearchReplacePanel = nullptr;
    HWND _hFileSearchPanel = nullptr;
    HWND _hListViewLayoutPanel = nullptr;
    HWND _hAppearancePanel = nullptr;
    HWND _hCSVFlowTabsPanel = nullptr;
    HWND _hReportPanel = nullptr;

    HWND _hHelpTip = nullptr;   // balloon of the (?) markers, asks the dialog for their text

    // Subclass procedure for checkbox to notify dialog on click
    static LRESULT CALLBACK checkboxSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);

    // Subclass for Panels
    static LRESULT CALLBACK panelSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIDSubclass, DWORD_PTR dwRefData);

    // State
    int _currentCategory = -1;
    DPIManager* _dpiMgr = nullptr;
    HFONT _hCategoryFont = nullptr;
    bool _followsOwner = false;   // inside WM_SHOWWINDOW while Notepad++ is minimized or restored

    // Store user scale locally (from INI) to combine with System DPI
    double _userScaleFactor = 1.0;

    // Client size at scale 1.0
    static constexpr int BASE_WIDTH = 810;
    static constexpr int BASE_HEIGHT = 432;

    // Group box layout shared by all pages, unscaled
    static constexpr int PAGE_TOP = 20;
    static constexpr int GROUP_LEFT = 90;
    static constexpr int GROUP_WIDTH = 460;
    static constexpr int GROUP_PAD_X = 22;
    static constexpr int GROUP_PAD_TOP = 30;
    static constexpr int GROUP_PAD_BOTTOM = 22;
    static constexpr int GROUP_GAP = 14;
    static constexpr int ROW_STEP = 26;
    static constexpr int CHECKBOX_ROW_H = 16;

    // Group height for content that ends contentH below the first row
    static constexpr int groupHeight(int contentH) { return GROUP_PAD_TOP + contentH + GROUP_PAD_BOTTOM; }
    static constexpr int checkboxRowsHeight(int rows) { return (rows - 1) * ROW_STEP + CHECKBOX_ROW_H; }

    // Calculated control heights based on font metrics
    int _editHeight = 22;       // Default, recalculated in calculateControlHeights()
    int _checkboxHeight = 18;   // Default, recalculated in calculateControlHeights()

    // -------------------------------------------------------------------------
    // Helpers
    // -------------------------------------------------------------------------

    // Simplified layout manager for grid-like positioning
    struct LayoutBuilder {
        MultiReplaceConfigDialog* _dlg;
        HWND _parent;
        int _x, _y, _width;
        int _stepY;

        LayoutBuilder(MultiReplaceConfigDialog* d, HWND p, int px, int py, int w, int step)
            : _dlg(d), _parent(p), _x(px), _y(py), _width(w), _stepY(step) {
        }

        void addCheckbox(int id, const TCHAR* text) {
            _dlg->createCheckBox(_parent, _x, _y, _width, id, text);
            _y += _stepY;
        }

        void addLabel(int id, const TCHAR* text, int w = 160, int h = 18) {
            _dlg->createStaticText(_parent, _x, _y, w, h, id, text);
        }

        void addNumberEdit(int id, int ex, int ey, int ew, int eh) {
            _dlg->createNumberEdit(_parent, _x + ex, _y + ey, ew, eh, id);
        }

        void addSpace(int pixels) { _y += pixels; }

        LayoutBuilder beginGroup(int gx, int gy, int gw, int gh, int padX, int padTop, int id, const TCHAR* title) {
            _dlg->createGroupBox(_parent, gx, gy, gw, gh, id, title);
            return LayoutBuilder(_dlg, _parent, gx + padX, gy + padTop, gw - 2 * padX, _stepY);
        }

        void addLabeledSlider(int labelID, const TCHAR* text, int sliderID,
            int sliderX, int sliderW, int minV, int maxV,
            int rowAdvance = 40,
            int labelW = 150,
            int sliderH = 18,
            int sliderYOffset = -4,
            int tickMark = -1)
        {
            int labelH = 18;
            addLabel(labelID, text, labelW, labelH);
            HWND hTrack = _dlg->createSlider(_parent, _x + sliderX, _y + sliderYOffset, sliderW, sliderH, sliderID, minV, maxV, tickMark);
            (void)hTrack;
            _y += rowAdvance;
        }
    };

    // Data Binding System
    enum class ControlType { Checkbox, IntEdit };
    enum class ValueType { Bool, Int };

    struct Binding {
        HWND* panelHandlePtr;
        int controlID;
        ControlType control;
        ValueType value;
        std::size_t offset;
        int minVal;
        int maxVal;
    };

    std::vector<Binding> _bindings;
    bool _bindingsRegistered = false;

    void registerBindingsOnce();
    void applyBindingsToUIGeneric(void* settingsPtr);
    void readBindingsFromUIGeneric(void* settingsPtr);
};