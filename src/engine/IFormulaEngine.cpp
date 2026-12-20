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
//
// IFormulaEngine.cpp
// Definitions for the shared recoverable-skip helpers declared in
// IFormulaEngine.h. Kept out of the header so the LanguageManager and
// Encoding dependencies don't ripple into every translation unit that
// includes the interface.

#include "IFormulaEngine.h"

#include "../LanguageManager.h"
#include "../Encoding.h"

namespace MultiReplaceEngine {

    std::wstring IFormulaEngine::localizeCount(const std::wstring& key,
        std::size_t count)
    {
        return LanguageManager::instance().get(
            key, { std::to_wstring(count) });
    }

    IFormulaEngineHost::RecoverableErrorChoice
        IFormulaEngine::handleRecoverableSkip(
            IFormulaEngineHost* host,
            const std::wstring& engineName,
            const std::wstring& detailKey,
            const std::string& exprText)
    {
        // Always count the skip so the end-of-run summary stays accurate
        // whether or not a dialog actually surfaces.
        ++_errorSkipCount;

        // Already silenced for this run, or dialogs disabled globally:
        // return SkipOne so the caller treats it as a regular skip.
        if (_skipAllErrors) {
            return IFormulaEngineHost::RecoverableErrorChoice::SkipOne;
        }
        if (!host || !host->isFormulaErrorDialogEnabled()) {
            return IFormulaEngineHost::RecoverableErrorChoice::SkipOne;
        }

        const std::wstring detailW = LanguageManager::instance().get(
            detailKey, { Encoding::utf8ToWString(exprText) });
        const std::string details = Encoding::wstringToUTF8(detailW);
        const std::string engine = Encoding::wstringToUTF8(engineName);

        const auto choice = host->showRecoverableErrorDialog(engine, details);
        if (choice == IFormulaEngineHost::RecoverableErrorChoice::SkipAll) {
            _skipAllErrors = true;
        }
        else if (choice == IFormulaEngineHost::RecoverableErrorChoice::Stop) {
            _wantStop = true;
        }
        return choice;
    }

} // namespace MultiReplaceEngine