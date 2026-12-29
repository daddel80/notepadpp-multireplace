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

#include "PluginDefinition.h"
#include "MultiReplacePanel.h"
#include "MultiReplaceConfigDialog.h"
#include "ImageData.h"
#include <windows.h>
#include "ResultDock.h"

extern FuncItem g_funcItem[NB_FUNC];
extern NppData g_nppData;
extern MultiReplaceConfigDialog g_multiReplaceConfig;
extern void refreshPluginMenu();


BOOL APIENTRY DllMain(HINSTANCE hModule, DWORD  reasonForCall, LPVOID /*lpReserved*/)
{
    try {

        switch (reasonForCall)
        {
        case DLL_PROCESS_ATTACH:
            pluginInit(hModule);
            break;

        case DLL_PROCESS_DETACH:
            pluginCleanUp();
            break;

        case DLL_THREAD_ATTACH:
            break;

        case DLL_THREAD_DETACH:
            break;
        }
    }
    catch (...) { return FALSE; }

    return TRUE;
}


extern "C" __declspec(dllexport) void setInfo(NppData notepadPlusData)
{
    g_nppData = notepadPlusData;
    MultiReplace::loadLanguageGlobal();  // loading language Information for Plugin
    MultiReplace::loadConfigOnce();   // Load INI into cache once at plugin start
    MultiReplace::initEditorIndicators();   // Notepad++ hands them out on their first use
    commandMenuInit();
}

extern "C" __declspec(dllexport) const TCHAR* getName()
{
    return NPP_PLUGIN_NAME;
}

extern "C" __declspec(dllexport) FuncItem* getFuncsArray(int* nbF)
{
    *nbF = NB_FUNC;
    return g_funcItem;
}


extern "C" __declspec(dllexport) void beNotified(SCNotification* notifyCode)
{
    switch (notifyCode->nmhdr.code)
    {
    case NPPN_TBMODIFICATION:
    {
        toolbarIconsWithDarkMode tbIcons;

        // --- Start of the optimized DPI detection block ---
        static bool isInitialized = false;
        static decltype(&GetDpiForWindow) pfnGetDPIForWindow = nullptr;

        if (!isInitialized)
        {
            // One-time check for the modern DPI API on first run.
            HMODULE hUser32 = ::GetModuleHandle(TEXT("User32.dll"));
            if (hUser32) {
                pfnGetDPIForWindow = reinterpret_cast<decltype(pfnGetDPIForWindow)>(
                    ::GetProcAddress(hUser32, "GetDpiForWindow"));
            }
            isInitialized = true;
        }

        UINT dpi = 96; // Default DPI

        if (pfnGetDPIForWindow) {
            // Use the modern API if available.
            dpi = pfnGetDPIForWindow(g_nppData._nppHandle);
        }
        else {
            // Fallback to the legacy method on older systems.
            HDC hdc = ::GetDC(g_nppData._nppHandle);
            if (hdc) {
                dpi = ::GetDeviceCaps(hdc, LOGPIXELSX);
                ::ReleaseDC(g_nppData._nppHandle, hdc);
            }
        }
        // --- End of the optimized DPI detection block ---

        // Generate the bitmap with proper DPI scaling
        tbIcons.hToolbarBmp = createBitmapFromImageData(gimp_image, dpi);

        // Load icons for normal and dark mode
        tbIcons.hToolbarIcon = createIconFromImageData(gimp_image_light, dpi);
        tbIcons.hToolbarIconDarkMode = createIconFromImageData(gimp_image_dark, dpi);

        // Send updated toolbar icons to Notepad++
        ::SendMessage(g_nppData._nppHandle, NPPM_ADDTOOLBARICON_FORDARKMODE, g_funcItem[MenuPos::Open]._cmdID, (LPARAM)&tbIcons);
    }
    break;


    case NPPN_READY:
    {
        // Auto-reopen MR if the user opted in AND the panel was
        // visible when N++ was last closed. Deferred via PostMessage
        // because opening the panel synchronously inside NPPN_READY
        // can race with N++'s own final layout pass and leave MR
        // created-but-not-shown. Posting gives N++ one message-pump
        // turn to settle before we call into multiReplace().
        if (MultiReplace::shouldReopenPanelOnStartup()) {
            ::PostMessage(g_nppData._nppHandle, WM_COMMAND,
                MAKEWPARAM(g_funcItem[MenuPos::Open]._cmdID, 0), 0);
        }

        // No marks yet: their commands start grayed, the panel keeps them current once it exists
        syncMarkReplacementsMenu(reinterpret_cast<HMENU>(::SendMessage(g_nppData._nppHandle, NPPM_GETMENUHANDLE, NPPPLUGINMENU, 0)));
    }
    break;


    case NPPN_SHUTDOWN:
    {
        MultiReplace::signalShutdown();
        commandMenuCleanUp();
    }
    break;
    case SCN_UPDATEUI:
    {
        if (notifyCode->updated & SC_UPDATE_SELECTION)
        {
            MultiReplace::onSelectionChanged();
            MultiReplace::onCaretPositionChanged();
        }
        if (notifyCode->updated & (SC_UPDATE_CONTENT | SC_UPDATE_SELECTION))
        {
            MultiReplace::onViewUpdated(static_cast<HWND>(notifyCode->nmhdr.hwndFrom));
        }
    }
    break;
    case SCN_MODIFIED:
    {
        if (MultiReplace::isAnnouncing()) break;   // its own notice, for Notepad++ and the other plugins
        if (notifyCode->modificationType & (SC_MOD_BEFOREDELETE | SC_MOD_INSERTTEXT)) {
            MultiReplace::processScopeFrameEdit(notifyCode);
        }
        if (notifyCode->modificationType & (SC_MOD_INSERTTEXT | SC_MOD_BEFOREDELETE | SC_MOD_DELETETEXT | SC_MOD_CONTAINER)) {
            MultiReplace::processReplaceMarksEdit(notifyCode);
        }
        if (notifyCode->modificationType & (SC_MOD_BEFOREDELETE | SC_MOD_INSERTTEXT | SC_MOD_DELETETEXT)) {
            MultiReplace::processFlowTabsEdit(notifyCode);
        }
        // A document in both views reports each change twice: the change log takes it once
        if ((notifyCode->modificationType & (SC_MOD_INSERTTEXT | SC_MOD_DELETETEXT))
            && !MultiReplace::isRepeatedChange(notifyCode)) {
            MultiReplace::onTextChanged();
            MultiReplace::processTextChange(notifyCode);
            MultiReplace::processLog();
        }
        if (notifyCode->modificationType & SC_MOD_CONTAINER) {
            MultiReplace::processContainerUndo(notifyCode);
        }
    }
    break;

    case NPPN_GLOBALMODIFIED:
        if (!MultiReplace::isAnnouncing()) {
            MultiReplace::onGlobalModified(reinterpret_cast<UINT_PTR>(notifyCode->nmhdr.hwndFrom));
        }
        break;

    case SCN_ZOOM:
        MultiReplace::onZoom(notifyCode);
        break;
    case SCN_DWELLSTART:
        MultiReplace::onDwellStart(notifyCode);
        break;
    case SCN_DWELLEND:
        MultiReplace::onDwellEnd(notifyCode);
        break;
    case SCN_CALLTIPCLICK:
        MultiReplace::onCallTipClick(notifyCode);
        break;

    case NPPN_FILEBEFORESAVE:
        MultiReplace::onFileBeforeSave(notifyCode->nmhdr.idFrom);
        break;

    case NPPN_FILESAVED:
        MultiReplace::onFileSaved(notifyCode->nmhdr.idFrom);
        break;

    case NPPN_FILEBEFOREOPEN:   // its id may be left from an untitled tab that gave way to another file without a message
    case NPPN_FILEBEFORECLOSE:
        MultiReplace::onFileBeforeClose(notifyCode->nmhdr.idFrom);
        break;

    case NPPN_BEFORESHUTDOWN:
        MultiReplace::onBeforeShutdown();
        break;

    case NPPN_CANCELSHUTDOWN:
        MultiReplace::onCancelShutdown();
        break;

    case NPPN_BUFFERACTIVATED:
    {
        MultiReplace::onDocumentSwitched();
        MultiReplace::pointerToScintilla();
    }
    break;

    case NPPN_DARKMODECHANGED:
    {
        MultiReplace::onThemeChanged();
        ResultDock::instance().onThemeChanged();
        g_multiReplaceConfig.onThemeChanged();
        if (g_multiReplace.isCreated()) {
            g_multiReplace.applyNppDarkModeTheme(NppDarkMode::dmfHandleChange);
            ::SetWindowPos(g_multiReplace.getHSelf(), nullptr, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED);
        }
        break;
    }
    case NPPN_WORDSTYLESUPDATED:
        MultiReplace::onWordStylesUpdated();
        ResultDock::instance().onThemeChanged();
        break;

    case NPPN_NATIVELANGCHANGED:
    {
        MultiReplace::loadLanguageGlobal();
        refreshPluginMenu();
        MultiReplace::refreshUILanguage();
        g_multiReplaceConfig.refreshUILanguage();
        break;
    }
    default:
        return;
    }
}


// Here you can process the Npp Messages 
// I will make the messages accessible little by little, according to the need of plugin development.
// Please let me know if you need to access to some messages :
// http://sourceforge.net/forum/forum.php?forum_id=482781
//
extern "C" __declspec(dllexport) LRESULT messageProc(UINT /*Message*/, WPARAM /*wParam*/, LPARAM /*lParam*/)
{/*
    if (Message == WM_MOVE)
    {
        ::MessageBox(NULL, "move", "", MB_OK);
    }
*/
    return TRUE;
}

#ifdef UNICODE
extern "C" __declspec(dllexport) BOOL isUnicode()
{
    return TRUE;
}
#endif //UNICODE