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

// QA for SciUndo::BindingUndoGuard: a run is one undo step of the document it began in, also when the user leaves,
// closes or reloads that document while the debug window is open.
// The documents count their open undo steps and the references to them, as Scintilla does.
// Build: g++ -std=c++20 -Wall -Wextra -fsanitize=address,undefined -I.. undo_step_qa.cpp -o undo_step_qa
#include <cstdio>
#include <string>

#include "../SciBinding.h"

namespace {

    int g_checks = 0;
    int g_fail = 0;

    void check(bool ok, const std::string& what)
    {
        ++g_checks;
        if (!ok) {
            ++g_fail;
            if (g_fail <= 30) std::printf("FAIL  %s\n", what.c_str());
        }
    }

    struct Document {
        int depth = 0;           // undo steps begun and not ended; below 0 everything typed later is one step, too
        int references = 1;      // the one of Notepad++
        bool collects = true;
    };
    struct View { Document* shown = nullptr; };

    bool g_tellsDepth = true;    // SCI_GETUNDOSEQUENCE came with Notepad++ 8.7

    sptr_t answer(Document& document, unsigned int message)
    {
        check(document.references > 0, "message " + std::to_string(message) + " reaches a document that is gone");
        switch (message) {
        case SCI_GETUNDOCOLLECTION: return document.collects ? 1 : 0;
        case SCI_BEGINUNDOACTION: ++document.depth; return 0;
        case SCI_ENDUNDOACTION: --document.depth; return 0;
        case SCI_GETUNDOSEQUENCE: return g_tellsDepth ? document.depth : 0;
        default:
            check(false, "message " + std::to_string(message) + " is not answered");
            return 0;
        }
    }

    sptr_t answerView(sptr_t pointer, unsigned int message, uptr_t, sptr_t lParam)
    {
        Document* const shown = reinterpret_cast<const View*>(pointer)->shown;
        switch (message) {
        case SCI_GETDOCPOINTER: return reinterpret_cast<sptr_t>(shown);
        case SCI_ADDREFDOCUMENT: ++reinterpret_cast<Document*>(lParam)->references; return 0;
        case SCI_RELEASEDOCUMENT: --reinterpret_cast<Document*>(lParam)->references; return 0;
        default: return answer(*shown, message);
        }
    }

    // The hidden view of the plugin, as far as a document can tell
    sptr_t sendTo(sptr_t document, unsigned int message) { return answer(*reinterpret_cast<Document*>(document), message); }

    const bool g_closing = false;
    SciBinding bindingOf(View& view) { return { answerView, reinterpret_cast<sptr_t>(&view), nullptr, 0, &g_closing }; }
}

int main()
{
    for (const bool tells : { true, false }) {
        g_tellsDepth = tells;
        const std::string version = tells ? "" : ", before Notepad++ 8.7";
        Document first, second;
        View editor{ &first };
        const SciBinding doc = bindingOf(editor);

        // ---- The document stays in its view
        {
            const SciUndo::BindingUndoGuard run(doc, sendTo);
            const SciUndo::BindingUndoGuard replacement(doc);
            check(first.depth == 1, "a run and its replacements are one step" + version);
        }
        check(first.depth == 0 && first.references == 1, "the step ends with the run" + version);

        // ---- The user goes to another tab
        {
            const SciUndo::BindingUndoGuard run(doc, sendTo);
            editor.shown = &second;
        }
        check(first.depth == 0, "the step ends in the document it began in" + version);
        check(second.depth == 0, "the document shown instead is left alone" + version);
        check(first.references == 1 && second.references == 1, "no reference is left" + version);

        // ---- The user closes the tab of the run
        editor.shown = &first;
        {
            const SciUndo::BindingUndoGuard run(doc, sendTo);
            editor.shown = &second;
            --first.references;
            check(first.references == 1, "the document outlives its tab until the run ends" + version);
        }
        check(first.references == 0 && second.depth == 0, "then it is given up" + version);
    }

    // ---- The file is loaded again, which drops the open step; its document stays in the view or not
    g_tellsDepth = true;
    for (const bool leaves : { false, true }) {
        Document first, second;
        View editor{ &first };
        const SciBinding doc = bindingOf(editor);
        {
            const SciUndo::BindingUndoGuard run(doc, sendTo);
            first.depth = 0;
            if (leaves) editor.shown = &second;
        }
        check(first.depth == 0 && second.depth == 0, "a step that is gone is not ended");
        check(first.references == 1, "no reference is left after a reload");
    }

    // ---- A document without undo collection gets no step
    Document file;
    file.collects = false;
    View hidden{ &file };
    const SciBinding doc = bindingOf(hidden);
    {
        const SciUndo::BindingUndoGuard run(doc, sendTo);
        check(file.depth == 0 && file.references == 1, "without undo collection nothing begins");
    }
    check(file.depth == 0 && file.references == 1, "and nothing ends");

    std::printf("%d/%d checks passed\n", g_checks - g_fail, g_checks);
    return g_fail ? 1 : 0;
}
