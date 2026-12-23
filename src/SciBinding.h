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

#pragma once

#include "Scintilla.h"

// How a document is reached: by Scintilla's direct function, or by a message to its window once Notepad++ closes.
// The panel makes it for a view or for the hidden buffer of a run over files; who works on the document only sends.
struct SciBinding {
    SciFnDirect direct = nullptr;
    sptr_t pointer = 0;
    SciFnDirect message = nullptr;      // takes the window in place of the pointer
    sptr_t window = 0;
    const bool* closing = nullptr;

    sptr_t send(unsigned int iMessage, uptr_t wParam = 0, sptr_t lParam = 0) const
    {
        // On exit Notepad++ destroys its views: a direct call could reach a deleted one, a message cannot
        if (direct && !*closing) return direct(pointer, iMessage, wParam, lParam);
        return message(window, iMessage, wParam, lParam);
    }
    sptr_t sendToWindow(unsigned int iMessage, uptr_t wParam = 0, sptr_t lParam = 0) const
    {
        return message(window, iMessage, wParam, lParam);
    }

    int codepage() const { return static_cast<int>(send(SCI_GETCODEPAGE)); }   // 0 for ANSI
};

namespace SciUndo {

    namespace detail {
        /// Thread-local nesting depth counter.
        /// 0 → 1 transition triggers BEGIN, 1 → 0 triggers END.
        inline thread_local int g_nestingDepth = 0;
    }

    /// Sends a message without parameters to a document, whether a view shows it or not
    using SendToDocument = sptr_t (*)(sptr_t document, unsigned int iMessage);

    /// One undo step for everything done while it is alive; shares its nesting with SciUndoGuard and the panel's guard.
    /// With sendTo it ends in the document it began in, even if the user has left or closed that one meanwhile.
    class BindingUndoGuard {
        const SciBinding& _doc;
        const SendToDocument _sendTo;
        bool _ownsAction = false;   // true if this instance sent SCI_BEGINUNDOACTION
        sptr_t _document = 0;       // holds a reference, so it outlives its tab
        sptr_t _depth = 0;          // 0 before Notepad++ 8.7
    public:
        explicit BindingUndoGuard(const SciBinding& doc, SendToDocument sendTo = nullptr) : _doc(doc), _sendTo(sendTo)
        {
            if (detail::g_nestingDepth == 0 && _doc.send(SCI_GETUNDOCOLLECTION)) {
                _doc.send(SCI_BEGINUNDOACTION);
                _ownsAction = true;
                if (_sendTo) {
                    _document = _doc.send(SCI_GETDOCPOINTER);
                    _doc.send(SCI_ADDREFDOCUMENT, 0, _document);
                    _depth = _doc.send(SCI_GETUNDOSEQUENCE);
                }
            }
            ++detail::g_nestingDepth;
        }
        ~BindingUndoGuard()
        {
            if (detail::g_nestingDepth > 0) --detail::g_nestingDepth;
            if (!_ownsAction) return;
            if (!_sendTo) { _doc.send(SCI_ENDUNDOACTION); return; }

            const bool shown = _doc.send(SCI_GETDOCPOINTER) == _document;
            const auto send = [&](unsigned int iMessage) { return shown ? _doc.send(iMessage) : _sendTo(_document, iMessage); };
            // Loading the file again drops the step: nothing is left to end then
            if (send(SCI_GETUNDOSEQUENCE) >= _depth) send(SCI_ENDUNDOACTION);
            _doc.send(SCI_RELEASEDOCUMENT, 0, _document);
        }
        explicit BindingUndoGuard(const SciBinding&&, SendToDocument = nullptr) = delete;   // the binding has to outlive the guard
        BindingUndoGuard(const BindingUndoGuard&) = delete;
        BindingUndoGuard& operator=(const BindingUndoGuard&) = delete;
    };
}
