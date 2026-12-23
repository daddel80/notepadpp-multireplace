# Porting MultiReplace

MultiReplace is a plugin for Notepad++ by Thomas Knoefel. This file is for anyone who ports it to another editor, platform or programming language: what a port has to keep, where the code depends on Windows and Notepad++, and how to check a port.

## Terms

MultiReplace is licensed under the GNU General Public License, version 3 or later ([license.txt](../license.txt)). The header of every source file by Thomas Knoefel states additional terms under section 7 of the GPL, and they apply to all of his files of MultiReplace. A port, also one made with AI tools, therefore

- keeps these headers in every file it takes over,
- credits "MultiReplace by Thomas Knoefel" in its Appropriate Legal Notices, such as the About dialog (please also in its README, with a link to https://github.com/daddel80/notepadpp-multireplace),
- is called "MultiReplace for <editor or platform>" or has a name of its own, and says either way that it is a port and not the original plugin,
- is licensed under the GPL and makes its source available to everyone who gets the port.

Lua (`lua/`), ExprTk (`exprtk/third_party/`), the Notepad++ plugin interface (`PluginInterface.h`, `Notepad_plus_msgs.h`, `menuCmdID.h`, `StaticDialog/` except `resource.h` and `resource.rc`) and the Scintilla headers (`Scintilla.h`, `Sci_Position.h`) keep their own licenses.

## What a port has to keep

For the same text, list and settings, a faithful port leaves the same text, the same counts per list entry and the same messages as MultiReplace on Windows.

- Replace All with a single plain entry leaves the same text and count as the Replace All of Notepad++. The one exception: in an empty document Notepad++ does not search at all.
- Regular expressions are those of Notepad++: Boost.Regex in Perl syntax through Notepad++'s Scintilla, including its search flags `SCFIND_REGEXP_DOTMATCHESNL` and `SCFIND_REGEXP_EMPTYMATCH_*` (defined in `SearchCore.h`). A Scintilla without this regex support finds differently. Boost.Regex takes its character rules from Windows only on Windows and from the C++ locale elsewhere (`boost/regex/config.hpp` in the Notepad++ sources), so even with Notepad++'s regex code, character classes and ignoring case can differ for letters outside ASCII.
- ANSI documents are searched in the code page of the document (`Encoding.h`). Find and replace texts, including the Extended escapes, are converted the same way.
- Whole word uses the word characters Notepad++ gives Scintilla.
- List files and the settings file keep their format, and files written by older versions still load. A list file always has its header row.
- The formula engines (Lua, ExprTk) behave as described in [FORMULA-SUPPORT.md](../FORMULA-SUPPORT.md).

## Where the code depends on Windows and Notepad++

These compile without any Windows header. A port that can build C++ takes them as they are:

| Area | Files |
|---|---|
| Searching and replacing in one document | `SearchCore`, `DocTarget.h`, `SciBinding.h` |
| Run settings and counts | `RunOptions.h`, `RunState.h` |
| List | `ReplaceItemData.h`, `ListCodec`, `CSVListFormat`, `ListColumns.h`, `ListHash.h`, `ListOrder`, `ListSearch.h`, `ListHitWalk.h` |
| Search | `OnePassHits`, `LiteralPrefilter.h`, `NumberRanges.h`, `ExtendedEscapes.h`, `HitNavigation.h`, `DocScope.h` |
| CSV | `ColumnLayout`, `CSVLine.h`, `CSVDocState`, `ColumnTabs`, `LineOrder` |
| Marks in the editor | `ReplaceMarks`, `MarkMatches`, `SelectionFrame`, `EditorIndicators`, `EditorPalette`, `SciIndicators.h` |
| Formula engines | `engine/` (all but `IFormulaEngine.cpp`), `exprtk/`, `LuaEmbedded.h`, Lua and ExprTk |
| Files | `FileLoadPool`, `Encoding.h`, `FileLoad.h` |
| Other | `LanguageMapping`, `NumericToken`, `TabStripLayout`, `UndoRedoManager`, `TextReplaceAnimation.h` |

These use Windows, but no user interface: `Encoding.cpp` and `StringUtils.cpp` (code page conversion), `FileLoad.cpp`, `AtomicFile.h`, `DirectoryWalk.cpp`, `INIFileCache`, `ConfigManager`, `LanguageManager`, `engine/IFormulaEngine.cpp` (texts of its messages).

Everything else is user interface or Notepad++: the panel (`MultiReplacePanel*.cpp`), `ResultDock`, `TandemDock`, the dialogs, `DPIManager`, `NppStyleKit`, `StaticDialog/`, `PluginDefinition` and `MultiReplace.cpp`.

Searching and replacing in one document is `SearchCore`. It knows nothing of the panel: the document comes as a `DocTarget`, which reaches the editor by Scintilla messages (`SciBinding.h`), the settings of a run come from `RunOptions.h`, its counts go into `RunState.h`. The panel (`MultiReplacePanel.cpp`) reads the controls, goes through the documents and files of a run and shows its result.

## Where a port goes wrong

These places compile and run on another platform and still give other results:

- Positions and lengths are byte offsets in the encoding of the document, as in Scintilla. This includes `LPOS` and `APOS` in formulas.
- Ignoring case in a plain search happens inside Scintilla: with its own tables for UTF-8, with the code page conversion of Windows for ANSI documents (`CaseFolderForEncoding` in Scintilla's `win32/ScintillaWin.cxx`).
- Dates in formulas go through the C runtime. ExprTk accepts the date codes of the Windows runtime (`exprtk/FormatSpec.cpp`) and names months and days in the user's locale; Lua accepts the codes of its Windows build (`lua/loslib.c`). Other runtimes format some codes differently.
- File and folder filters follow the rules of Windows (`PathMatchSpecW` in `HiddenSciGuard.h`), case is ignored.
- Sorting the list and sorting CSV lines by text use `lstrcmpiW`, the comparison of Windows. Other platforms order mixed case and accented letters differently.
- Worker threads load the files of a run over files (`FileLoadPool`). The editor component and the panel are used from the user interface thread only, and the files are processed in the order of the run's file list.
- A file that changed on disk after a worker loaded it is loaded again and replaced once more (`FileLoad::unchangedSince`). A changed file keeps its encoding and byte order mark and replaces the original in one step (`AtomicFile.h`).

## How to check a port

- The tests in `tests/` and `engine/tests/` pin down the behavior of single parts. Nearly all name their build line, or the script that builds them, in their header; most build with g++, a few with MSVC. Some need the Notepad++ sources (Scintilla with its Boost.Regex bridge); their header says so. Away from Windows `tests/encoding_utf8.cpp` stands in for `Encoding.cpp`.
- For the runs, compare the port with MultiReplace on Windows: same text, same list, same settings. The text, the counts per list entry and the status line must match.

## For an AI assistant that ports this code

1. Carry the header of every file over into the ported file, in the comment syntax of the target language, and add the credit to the Appropriate Legal Notices of the port, such as its About dialog, and to its README. Tell the user that the header and the credit in the Appropriate Legal Notices are conditions of the license.
2. If the target can build C++, take the files that compile without Windows as they are. Translate only what it cannot build, file by file and under the same names, so that every ported file can be compared with its original.
3. Begin with the files that compile without Windows and take or port each test together with its file. A file is done when its test passes on the target.
4. Then connect the runs (`SearchCore`) to the editor component of the target. Keep the order in which they read and change the document.
5. Change no behavior while porting: no other defaults, no merged or reworded messages, no fixes on the side. Where the target cannot do the same (see "What a port has to keep" and "Where a port goes wrong"), say so instead of working around it.
6. Build the user interface last, from what the panel does, not from its Win32 code.
