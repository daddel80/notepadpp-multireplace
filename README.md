# MultiReplace for Notepad++
[![License: GPL-3.0](https://img.shields.io/badge/license-GPL--3.0-brightgreen)](https://github.com/daddel80/notepadpp-multireplace/blob/main/license.txt)
[![Latest Stable Version](https://img.shields.io/badge/version-6.3.0.39-blue)](https://github.com/daddel80/notepadpp-multireplace/releases/tag/6.3.0.39)
[![Total Downloads](https://img.shields.io/github/downloads/daddel80/notepadpp-multireplace/total?logo=github)](https://github.com/daddel80/notepadpp-multireplace/releases)

MultiReplace is a Notepad++ plugin for complex and repeatable text transformations. You collect search-and-replace pairs in lists, run them in one go, and keep the lists for later sessions and other projects.

For data-heavy tasks, it adds tools for CSV columns (align, sort, delete, copy, find duplicates) and uses external files as lookup tables.

The optional **Formula Support** mode extends any replacement with conditions (if/then) and math, for cases a fixed replacement text cannot cover.

![MultiReplace Screenshot](./MultiReplace.gif)

## Table of Contents
- [Key Features](#key-features)
- [Getting Started](#getting-started)
  - [Installation](#installation)
  - [First Steps](#first-steps)
- [Search Configuration](#search-configuration)
  - [Search Mode](#search-mode)
  - [Match Options](#match-options)
  - [Filling the Find Field from Selection](#filling-the-find-field-from-selection)
- [Search Scopes and Targets](#search-scopes-and-targets)
  - [Search Scopes](#search-scopes)
  - [CSV Scope and Column Operations](#csv-scope-and-column-operations)
  - [Execution Targets](#execution-targets)
- [Search Results Window](#search-results-window)
- [Mark Replacements](#mark-replacements)
- [Engine Overview](#engine-overview)
  - [Lua](#lua)
  - [ExprTk](#exprtk)
- [Option 'Formula Support'](#option-formula-support)
  - [Full Syntax Reference (Lua, ExprTk) →](FORMULA-SUPPORT.md)
- [User Interaction and List Management](#user-interaction-and-list-management)
  - [Entry Interaction and Limits](#entry-interaction-and-limits)
  - [Context Menu and Keyboard Shortcuts](#context-menu-and-keyboard-shortcuts)
  - [List Columns](#list-columns)
  - [List Toggling](#list-toggling)
  - [Replace All in One Pass](#replace-all-in-one-pass)
  - [Column Locking](#column-locking)
  - [List Saving and Loading](#list-saving-and-loading)
- [Plugin Menu](#plugin-menu)
- [Settings and Customization](#settings-and-customization)
  - [1. Search and Replace](#1-search-and-replace)
  - [2. File Search](#2-file-search)
  - [3. List View and Layout](#3-list-view-and-layout)
  - [4. CSV Options](#4-csv-options)
  - [5. Copy Report](#5-copy-report)
  - [6. Appearance](#6-appearance)
  - [INI-Only Settings](#ini-only-settings)
- [Multilingual UI Support](#multilingual-ui-support)

## Key Features

- **Batch Replacement Lists** — Run any number of search-and-replace pairs in one run: in the current document, across open documents filtered by name or tab color, or in entire directory trees.
- **Mark Replacements** — Every replacement stays marked; hover shows the original text, jump between replacements, and revert single ones or all within a selected passage.
- **CSV Column Toolkit** — Align columns with Flow Tabs, then search, replace, sort, or delete specific columns; numeric-aware sorting that can restore the original order, with header rows kept out of sorting and duplicate detection.
- **List Tabs** — Keep several replacement lists open in tabs; save, load, and drag-and-drop them with all options intact — perfect for recurring workflows.
- **Formula Support** — Calculate or transform matches with variables, conditions, and math.
- **External Lookup Tables** — Swap matches with values from external hash/lookup files — ideal for large or frequently updated mapping tables.
- **Precision Scopes & Selections** — Rectangle and multi-selection support, column scopes, and **Replace matches** to replace only chosen occurrences (e.g. `1,3,5-7`).
- **Multi-Color Highlighting** — Highlight search hits in up to 22 distinct colors for rapid visual confirmation.
- **Search Results Window** — A dockable panel lists every hit; double-click a result to jump straight to it, with folding and color-coding.

<br>

## Getting Started

### Installation
- **Plugins Admin** — In Notepad++, open **Plugins > Plugins Admin...**, search for *MultiReplace*, tick it and click **Install**.
- **Manual** — Download the zip that matches your Notepad++ (x64 for 64-bit, Win32 for 32-bit, or ARM64) from [Releases](https://github.com/daddel80/notepadpp-multireplace/releases) and extract it into a folder named `MultiReplace` inside the `plugins` folder of Notepad++, e.g. `C:\Program Files\Notepad++\plugins\MultiReplace\`. Then restart Notepad++. New versions reach the Releases page first and Plugins Admin a little later.

### First Steps
1. Open the panel via **Plugins > MultiReplace > MultiReplace...**.
2. Enter a search text in **Find what** and its replacement in **Replace with**, then click **Add into List**. The entry takes over the options set in the panel, such as **Match case** or the search mode. Repeat for every pair.
3. Check the hits with **Find All** or **Mark Matches**, then click **Replace All**: every enabled entry is applied, from top to bottom. **Ctrl+Z** in the editor undoes the whole run in one step.
4. Click **Save List** to keep the list; **Load List** brings it back later.

The [samples](samples) folder holds example lists with matching texts to try out.

<br>

## Search Configuration
This section describes the different modes and options to control how search patterns are interpreted and matched.

### Search Mode
The search mode determines how the text in the **Find what** field is interpreted.

- **Normal** — Treats the search string literally. Special characters like `.` or `*` have no special meaning.

- **Extended** — Allows the use of backslash escape sequences to find or insert special and non-printable characters.

  | Sequence | Description            | Example                                                             |
  |----------|------------------------|---------------------------------------------------------------------|
  | `\n`     | Line Feed (LF)         | Replace `\n` with a space to join lines.                            |
  | `\r`     | Carriage Return (CR)   | Replace `\r\n` with `\n` to convert Windows line endings.           |
  | `\t`     | Tab character          | Replace four spaces with `\t`.                                      |
  | `\0`     | NULL character         | Finds or inserts the NULL character.                                |
  | `\\`     | Literal Backslash      | To search for a single `\`, you must enter `\\`.                    |
  | `\xHH`   | Hexadecimal value      | `\x41` finds or inserts the character **A**.                        |
  | `\oNNN`  | Octal value            | `\o101` finds or inserts **A**.                                     |
  | `\dNNN`  | Decimal value          | `\d065` finds or inserts **A**.                                     |
  | `\bNNNNNNNN` | Binary value       | `\b01000001` finds or inserts **A**.                                |
  | `\uXXXX` | Unicode character      | `\u20AC` finds or inserts **€**.                                    |

- **Regular expression** — Pattern matching with the regular expression engine built into Notepad++. It supports character classes (`[a-z]`), quantifiers (`*`, `+`, `?`), capture groups (`(...)`) and more. For a detailed reference, see the official [Notepad++ Regular Expressions documentation](https://npp-user-manual.org/docs/searching/#regular-expressions).

### Match Options
These options refine the search behavior across all modes.

- **Match whole word only** — The search term is matched only if it is a whole word, surrounded by non-word characters.
- **Match case** — Makes the search case-sensitive, treating `Hello` and `hello` as distinct terms.
- **Formula Support** — Allows the use of variables within the replacement string for dynamic and conditional replacements. See the [chapter 'Formula Support'](#option-formula-support) for details.
- **Wrap around** — If active, the search continues from the beginning of the document after reaching the end.
- **Replace matches** — Replaces only the listed occurrences of a match, e.g. `1,3,5-7` for the 1st, 3rd and 5th to 7th. Applies to all **Replace All** actions (current document, open documents, and in files).
- **Bookmark matched lines** — A small checkbox to the left of the **Mark Matches** button. When ticked, every line with a match also gets a Notepad++ bookmark, so you can step through them with F2 / Shift+F2.

### Filling the Find Field from Selection
Highlight text in the editor, then bring it into the **Find what** field in one step:

- **Ctrl+Shift+H** — While the MultiReplace panel is open, copies the current editor selection into the **Find what** field from anywhere in Notepad++ and puts the focus there with the text selected. When the panel is hidden, the key is left to Notepad++.
- **On panel activation** — When the panel becomes visible (opened from the menu, or after being hidden), the current selection is also copied into **Find what**.

Both behaviors require **Fill Find field with selected text on activation** to be enabled in [Settings > Search and Replace](#1-search-and-replace). When **Auto-escape special characters for active search mode** is enabled in the same group, the picked-up text is escaped to match literally in the active mode — useful when picking up code fragments while **Regex** or **Extended** mode is active.

## Search Scopes and Targets
This section describes **where** to search (Scopes) and **in which files** (Targets).

### Search Scopes
Search scopes define the area within a document for search and replace operations.

- **All Text** — The entire document is searched.
- **Selection** — Operations are restricted to the selected text. Supports standard, rectangular (columnar), and multi-selections.

### CSV Scope and Column Operations
The **CSV** scope limits search and replace to chosen columns and adds tools for delimited data such as CSV or tab-separated files.

**Scope Definition:**
- **Cols** — Specify the target columns for the operation (e.g., `1,3,5-7`). For sorting, the sequence is crucial as it defines the priority (e.g., `3,1` sorts by column 3, then 1). Descending ranges like `5-3` are also supported.
- **Delim** — The delimiter: a single character or a combination of characters, `\t` for Tab.
- **Quote** — Specify a quote character (`"` or `'`) to ignore delimiters within quoted text.

**Available Column Operations:**
- **Sorting Lines by Columns** — The **Sort Ascending** / **Sort Descending** buttons (up and down arrow) sort the lines by the columns in **Cols**. Mixed numeric and text values are sorted correctly, including currency formats like `$100`, `100 EUR`, or `.5`.
  - **Restore Original Order** — A second click on the same sort button puts the lines back in their order from before sorting. This also works after lines were edited, added, or deleted in between; added lines go to the end. If a **Replace All** adds or removes lines in between, the original order is discarded and the status line says so.
- **Exclude Header Rows** — Header rows are protected from sorting and duplicate detection; find and replace still cover every line. Configure the number of header rows in [Settings > CSV Options](#4-csv-options). Set to `0` to disable.
- **Deleting Multiple Columns** — Remove specified columns at once, automatically cleaning up obsolete delimiters.
- **Clipboard Column Copying** — Copy the content of specified columns, including their delimiters, to the clipboard.
- **Flow Tabs (Column Alignment)** — Visually aligns columns in tab-delimited and CSV files for easier reading and editing.
  - For CSV files, temporary tabs are inserted to simulate uniform column spacing. For tab-delimited files, existing tabs are realigned.
  - The **Column Alignment** button toggles alignment on or off; pressing it again restores the original spacing.
  - Numeric values are right-aligned by default; this behavior can be turned off in [Settings > CSV Options](#4-csv-options).
  - The inserted tabs and spaces are never saved: saving writes the file without them, and the view stays aligned.
  - Undo and Redo step through switching alignment on and off like through any other edit; the document keeps its saved state.
  - MultiReplace functions that change text (Replace, Replace All, sorting, deleting columns or duplicates) remove the alignment first and align again afterwards.
  - Notepad++'s change history marks of the document are cleared when the alignment is switched on or off.
  - Read-only documents, and documents whose tab stops another plugin already sets, are not aligned; the status line says why.
- **Duplicate Line Detection** — Identifies and marks duplicate rows based on specified columns.
  - The first occurrence of each group is kept; only subsequent duplicates are marked.
  - After detection, a dialog offers the option to delete duplicates or keep them for inspection.
  - Marks can be cleared using the **Clear all marks** button.
  - Optionally set bookmarks on duplicates for navigation — enable in [Settings > CSV Options](#4-csv-options).

### Execution Targets
Execution targets define **which files** an operation is applied to. You choose them in the menus of the **Replace All** and **Find All** split buttons (the small arrow on each button).

- **Replace All** / **Find All** — Executes the operation in the **current document only**.
- **Replace All in Open Documents** / **Find All in Open Documents** — Executes the operation across **open documents** in Notepad++. When selected, a filter panel appears for configuration.
  - **All documents** — When checked, all open documents are processed. When unchecked, only documents matching the filter pattern and the tab color are included; if none matches, the run does not start.
  - **Filter:** Semicolon-separated list of filename patterns to include or exclude (e.g., `*.cpp; *.h; !test_*`). Supports filenames with spaces.
  - **Tab color:** Limits the run to tabs colored in Notepad++ (right-click a tab, *Apply Color to Tab*): **Any** ignores the color, **Marked (any color)** takes every colored tab, **Color 1**, **Color 2**, … a single color. The list offers the colors of the *Apply Color to Tab* menu of Notepad++ and shows the chosen color beside it. Requires Notepad++ 8.6.8 or later.
- **Replace All in Files** / **Find All in Files** — Extends the operation scope to entire directory structures. When selected, a dedicated panel appears for configuration.
  - **Directory:** The starting folder for the file search.
  - **Filter:** Semicolon-separated list of patterns to include or exclude files and folders (e.g., `*.cpp; *.h; !*.bak`).
  - **In all sub-folders:** Recursively include all subdirectories.
  - **In hidden folders:** Also enter hidden folders. Hidden files inside scanned folders are always included.
- **Debug Mode** *(Replace All menu)* — Shows the formula variables in a window before each replacement. **Next** applies it and moves on, **Run to End** finishes without the window, **Stop** ends the run. Replacements already made stay (in the editor, Ctrl+Z undoes them). See [Debug Mode](FORMULA-SUPPORT.md#debug-mode) for details.

**Filter Syntax**

Patterns are separated by semicolons (`;`). Spaces around semicolons are ignored, and filenames containing spaces are fully supported.

| Prefix   | Example              | Description                                                            |
|----------|----------------------|------------------------------------------------------------------------|
| *(none)* | `*.cpp; *.h`         | Includes files matching the pattern.                                   |
| `!`      | `!*.bak`             | Excludes files matching the pattern.                                   |
| `!\`     | `!\obj`              | Skips the files directly inside folders named `obj`; their subfolders are still searched (Files mode only). |
| `!+\`    | `!+\logs`            | Skips folders named `logs` with everything inside them (Files mode only). |

Folder patterns match folder names at any depth and accept wildcards, e.g. `!+\log*`.

**Operation Control**

- **Progress Feedback** — A message line shows real-time progress (percentage and current file).
- **Cancel Button** — In the Files panel, the **Cancel** button stops a running *Find/Replace in Files* safely.
- **Encoding Handling** — Encoding (ANSI, UTF-8, UTF-16, etc.) is auto-detected and preserved when writing changes back to disk.

<br>

## Search Results Window

The **Search Results Window** is a dedicated dockable panel that displays all matches from **Find All** operations. It provides a structured, navigable view of search results across one or multiple files.

### Features

- **Hierarchical Display** — Results are organized in a collapsible tree: search → file → list entry → hits. The list entry level appears when **Find All: Group hits by list entry** is on (see [Settings > List View and Layout](#3-list-view-and-layout)). Each level can be expanded or collapsed.
- **Color-Coded Matches** — When using the replacement list, each search term is highlighted in its own distinct color (up to 22 colors). This visual distinction makes it easy to identify which list entry produced each match.
- **Double-Click Navigation** — Double-click any result line to open the file and jump to the exact match position.
- **Navigate via Matches Column** — After a Find All, double-click the **Matches** count of any list entry to jump to its next match in the editor. Navigation starts from the current cursor position in the Search Results Window and wraps to the first match at the end.
- **Context Menu** — Right-click for **Fold all** / **Unfold all**, **Collapse to file list**, **Copy Selected Line(s)**, **Copy Selected Pathname(s)**, **Open Selected Pathname(s)**, **Clear all**, **Word wrap long lines** and **Purge for every search**.
- **Collapse to file list** — Folds every search block down to its file names and hit counts, giving a quick overview of which files matched without the individual hit lines. Previously collapsed blocks are left untouched.
- **Persistent Results** — By default, each new search adds its results at the top and keeps the earlier ones, allowing you to accumulate findings. Enable "Purge for every search" in the context menu to clear previous results automatically. To drop a single search, select its header line and press **Del**; the key removes whichever entries are selected, from one hit line to a whole search block.

### Keyboard Shortcuts

The following keyboard shortcuts are available when the Search Results Window has focus:

| Key       | Action                                                                 |
|-----------|------------------------------------------------------------------------|
| Enter     | Navigate to the selected match in the editor, or toggle fold on a header line. |
| F4        | Jump to the next match in the editor; the focus stays in the Search Results Window. |
| Shift+F4  | Jump to the previous match in the editor; the focus stays in the Search Results Window. |
| Space     | Toggle fold on a header line.                                          |
| Escape    | Close the Search Results Window.                                       |
| Delete    | Remove the selected result line(s).                                    |

Additionally, three navigation commands are available from the **Plugins > MultiReplace** menu and can be assigned to custom keyboard shortcuts via **Settings > Shortcut Mapper > Plugin Commands**:

| Command                  | Description                                                            |
|--------------------------|------------------------------------------------------------------------|
| Focus Search Results     | Show the Search Results Window and set keyboard focus to it.           |
| Next Search Result       | Jump to the next match in the editor and highlight it in the results.  |
| Previous Search Result   | Jump to the previous match in the editor and highlight it in the results. |

### Folding

Clicking a fold arrow in the left margin supports the modifiers of the Notepad++ Search results panel, plus Ctrl+Shift+Click:

| Click                | Action                                                            |
|----------------------|-------------------------------------------------------------------|
| Click                | Toggle the clicked node only; the levels below keep their state.  |
| Ctrl + Click         | Toggle the clicked node and every level below it.                 |
| Shift + Click        | Expand the clicked node and every level below it.                 |
| Ctrl + Shift + Click | Toggle every fold in the panel.                                   |

Ctrl + Click on a search header therefore collapses the whole block; reopening it with a plain click then shows just the file list — the same result the **Collapse to file list** context menu entry produces in one step.

The color-coding of search results can be configured in [Settings > List View and Layout](#3-list-view-and-layout) via the **Use list colors in search results** option.

<br>

## Mark Replacements

Turn on **Plugins > MultiReplace > Mark Replacements** to see in the text what each replacement changed:

- **Marks** — Every replacement in open documents is underlined with a dotted line; deleted text leaves a small triangle. Rest the mouse on a mark to see the text it replaced and the list entry that replaced it. Undo and redo keep the marks; **Clear all marks** removes them.
- **Navigate** — **Next Replacement** / **Previous Replacement** select the next or previous mark; a tooltip shows what it replaced, with arrows to move on.
- **Revert** — **Revert Replacement** puts back the replaced text of the mark at the cursor, or of all marks in the selection.
- **Go to List Entry** — Selects the list entry that made the mark at the cursor (or the first mark in the selection), in its list tab.

Right-click a mark to reach these commands in the editor's context menu. They are also in the **Plugins > MultiReplace** menu and can be given keyboard shortcuts in Notepad++ via **Settings > Shortcut Mapper > Plugin Commands**.

<br>

## Engine Overview

When **Formula Support** is enabled, replacements run through a formula engine. MultiReplace ships with two: **Lua** and **ExprTk**. Switch via the `(L)` / `(E)` indicator next to the **Formula Support** checkbox. The choice is per tab and persists across sessions.

**Quick guidance:** for most everyday jobs — doing math on a captured number, numbering matches, formatting a date or duration, a quick conditional — **ExprTk** is the easiest start: a single short formula, with captures available as numbers (`num(N)`) or text (`txt(N)`) without any conversion step. Choose **Lua** when the task grows into real programming: loops, multi-step logic, lookup tables, or loading external files. Both read and write UTF-8 and both handle everyday string work, so for simple tasks either one is fine — but if you're unsure, start with ExprTk and switch to Lua only when you actually need its extra power.

|              | Lua                                                          | ExprTk                                                       |
|--------------|-------------------------------------------------------------|--------------------------------------------------------------|
| Best for     | Logic-heavy text work: branching, lookups, loops, external files | Number crunching and tidy one-line formulas; dates and durations |
| Style        | A small script — multiple statements, variables, control flow | One expression per replacement, kept short                 |
| Captures     | `CAP1`, `CAP2`, … (text; `tonum()` for math)                | `txt(N)` for text, `num(N)` for math — no conversion step    |
| Strings      | Full standard string library                                 | Everyday toolkit: `slice`, `split`, `trim`, `find`, `replace`, join with `+` |
| Math         | The basics, build up the rest in code                        | Large built-in set out of the box (trig, stats, rounding, min/max/avg over many values) |
| Dates        | `os.date` / `os.time`, full locale handling                  | `d:` output format + `todate()` for reading dates back in    |
| Formatting   | `string.format` (printf-style)                               | Inline `~` spec: width, padding, sign, hex/binary, durations, date layout |
| Logic & loops| Everything: `if/else`, `while`, `for`, `repeat`              | `if`/`switch` conditionals and `for`/`while`/`repeat` loops inside the expression; meant for short formulas |
| External files | Load data lookups and variables from files, plus reusable function libraries (`lkp`, `lvars`, `lcmd`) | Load reusable function libraries from `.elib` files (`loadlib`) |
| Speed        | Fast enough for anything                                     | Very fast for pure number work                               |

### Lua

Powered by the [Lua programming language](https://www.lua.org/). See [Lua String Manipulation](https://www.lua.org/manual/5.4/manual.html#6.4) and [Lua Mathematical Functions](https://www.lua.org/manual/5.4/manual.html#6.6) for the standard library reference. The MultiReplace-specific commands (`set`, `cond`, `vars`, `lkp`, ...) are documented in the [Lua Reference](FORMULA-SUPPORT.md#lua-reference).

### ExprTk

Powered by [ExprTk](https://www.partow.net/programming/exprtk/index.html) by Arash Partow ([source on GitHub](https://github.com/ArashPartow/exprtk)) — a header-only C++ mathematical expression library. The MultiReplace integration syntax is documented in the [ExprTk Reference](FORMULA-SUPPORT.md#exprtk-reference). The `(?=...)` formula marker and the approach of exposing capture groups and match state as formula variables are adapted from Coises' [Columns++](https://coises.github.io/ColumnsPlusPlus/).

<br>

## Option 'Formula Support'

The **Formula Support** option enables dynamic replacements that go beyond plain text substitution. Instead of a fixed replacement string, you write a small expression that is evaluated for each match — accessing the matched text, capture groups, counters, line and file information, and producing a computed result.

For example, doubling every captured number:

| Find    | Replace                  | Engine  |
|---------|--------------------------|---------|
| `(\d+)` | `set(tonum(CAP1) * 2)`   | Lua     |
| `(\d+)` | `(?=num(1) * 2)`         | ExprTk  |

Switch the engine via the `(L)` / `(E)` indicator next to the option — see [Engine Overview](#engine-overview) above for the differences between the two.

### Full Syntax Reference

The complete reference for both engines lives in **[FORMULA-SUPPORT.md](FORMULA-SUPPORT.md)**:

- **[Lua Reference](FORMULA-SUPPORT.md#lua-reference)** — Quick Start, all commands (`set`, `cond`, `vars`, `lkp`, `lcmd` ...), operators, if-then logic, examples
- **[ExprTk Reference](FORMULA-SUPPORT.md#exprtk-reference)** — Quick Start, pattern syntax, math built-ins, control flow, string output, examples

<br>

## User Interaction and List Management
The list is managed through its context menu (right-click an entry), keyboard shortcuts and the mouse.

### Entry Interaction and Limits
- **Add Entries** — **Add into List** adds the content of **Find what** and **Replace with** as a new entry, together with the options set in the panel (Match case, search mode, …). The list order is the processing order.
- **Enable and Disable** — Only enabled entries take part in replacing, searching and highlighting. Switch them in the ■ / ☐ column, with **Space**, or with **Enable** / **Disable** in the context menu.
- **Highlighting** — **Mark Matches** highlights the hits of each entry in its own color, with up to 22 distinct colors.
- **Character Limit** — Find and replace texts have no fixed length limit. Very long texts may slow down processing.

### Context Menu and Keyboard Shortcuts
Right-click on any entry in the list or use the corresponding keyboard shortcuts to access these options:

| Menu Item                | Shortcut      | Description                                                 |
|--------------------------|---------------|-------------------------------------------------------------|
| Undo                     | Ctrl+Z        | Reverts the last change made to the list, including sorting and moving rows. |
| Redo                     | Ctrl+Y        | Reapplies the last action that was undone, restoring previous changes. |
| Transfer to Input Fields | Alt+Up        | Transfers the selected entry to the input fields for editing. |
| Update from Input Fields | Alt+Down      | Updates the selected entries with the current content of the input fields. |
| Search in List           | Ctrl+F        | Opens a search bar below the list that finds entries whose Find, Replace or Comments text contains the search text. Enter finds the next entry, Shift+Enter the previous one, Esc closes the bar. |
| Cut                      | Ctrl+X        | Cuts the selected entries to the clipboard.                 |
| Copy                     | Ctrl+C        | Copies the selected entries to the clipboard.               |
| Paste                    | Ctrl+V        | Pastes content from the clipboard into the list.            |
| Edit Field               |               | Opens the selected list entry for direct editing.           |
| Delete                   | Del           | Removes the selected entries from the list.                 |
| Add New Row              | Ctrl+I        | Inserts an empty row below the selection. The new row takes over the search options currently set in the dialog. |
| Select All               | Ctrl+A        | Selects all entries in the list.                            |
| Copy Report              |               | Copies a report of the whole list to the clipboard for spreadsheets (see [Settings > Copy Report](#5-copy-report)). |
| Enable                   | Alt+E         | Enables the selected entries, making them active for operations. |
| Disable                  | Alt+D         | Disables the selected entries to prevent them from being included in operations. |
| Set Options              |               | Turns an option (Whole Word, Match Case, Formula Support, Extended, Regex) on for the selected entries. |
| Clear Options            |               | Turns an option off for the selected entries.               |
| Clear List               |               | Removes all entries from the list after a confirmation; Ctrl+Z restores them. |

**Note on 'Edit Field':** The edit field supports multiple lines, simplifying the management of complex 'Formula Support' statements.

**Additional Interactions:**

| Interaction                | Shortcut             | Description                                                 |
|----------------------------|----------------------|-------------------------------------------------------------|
| Toggle entry activation    | Space                | Toggles the activation state of the selected entries.       |
| In-place editing           | Double-Click         | Opens the selected entry for direct in-place editing (configurable in Settings). |
| Move rows up / down        | Ctrl+Up / Ctrl+Down  | Moves selected rows up or down in the list. Hold for auto-repeat. |
| Sort by column             | Click on column header | Sorts the list ascending, then descending; the third click brings back the order from before sorting. |
| Toggle list visibility     | Ctrl+L               | Collapses or expands the list.                              |
| List visibility options    | Right-Click on "Use List" | Opens a menu holding **Keep list always visible**, which keeps the list on screen (dimmed) instead of collapsing it. |
| Fill Find field with selection | Ctrl+Shift+H     | Copies the current editor selection into the **Find what** field and puts the focus there, from anywhere in Notepad++ while the MultiReplace panel is open. Requires **Fill Find field with selected text on activation**. |
| Find Next / Previous       | F3 / Shift+F3        | Finds the next or previous match from anywhere in the panel, also when only **Find All** is shown. In the list search bar they step through the list entries. |
| List/input mode bypass     | Ctrl+Shift + Button Click | Momentarily flips the list-vs-input mode for the clicked action. With an active list, the action uses the input fields (list dims); with a dimmed list (when **Keep list always visible** is enabled), the action uses the list. Release the keys to return. |

### List Columns
- **■ / ☐** — Shows whether an entry is enabled (■) or disabled (☐). Click it to switch the selected entries; click the column header to switch all entries. Disabled entries are shown in dimmed text.
- **Find** — The text or pattern to search for.
- **Replace** — The text or pattern to replace with.
- **Options Columns** — Double-click a cell to switch the option for that entry:
  - **W** — Match whole word only.
  - **C** — Match case.
  - **F** — Formula Support.
  - **E** — Extended search mode.
  - **R** — Regular expression mode.
- **Additional Columns:**
  - **Matches** — Shows the hit count for each entry. Double-click to navigate through matches (see [Search Results Window](#search-results-window)).
  - **Replaced** — Shows how many replacements each entry made.
  - **Comments** — Add custom comments to entries for annotations or additional context.
  - **Modified** — Shows a persistent timestamp (YYYY-MM-DD HH:MM:SS) recording when each entry was last changed. Updated automatically on content changes, saved in list files.
  - **Delete** — Contains a delete button for each entry, allowing quick removal from the list.

- **Dirty-Flag Indicator** — A subtle stripe appears at the left edge of rows that have been modified since the last save or load, providing a quick visual cue for unsaved changes.

You can manage the visibility of the additional columns via the **Header Column Menu** by right-clicking on the header row. Columns can also be **reordered by dragging** their headers. Use **Reset Column Order** from the header right-click menu to restore the default layout.

### List Toggling
The **"Use List"** button (˄ / ˅, or ☰ / ─ with **Keep list always visible**) switches between processing the whole list and just the **Find what** / **Replace with** fields. You can also press **Ctrl+L** from anywhere in the panel to toggle the list.

- **Classic behavior (default)** — Toggling the list off collapses it to save screen space.
- **Keep list always visible** — When this option is enabled, the list stays visible even while it is inactive. Instead of collapsing, inactive entries are visually dimmed so the list remains usable as a reference while you work with the single input fields. Toggle it straight from the panel by **right-clicking the "Use List" button**, or in [Settings > List View and Layout](#3-list-view-and-layout).
- **Ctrl+Shift bypass** — Hold **Ctrl+Shift** while clicking an action button (Find Next, Replace, Replace All, etc.) to momentarily flip the current list-vs-input mode: an active list is bypassed in favor of the input fields (and dims visually); a dimmed list (only possible with **Keep list always visible** enabled) is temporarily activated. Release the keys to return. Useful for quick one-off operations without toggling permanently.

### Replace All in One Pass
By default, **Replace All** applies each list entry to the whole text in sequence, so text produced by one entry can be changed again by a later one. The per-tab option **Replace All in One Pass** (right-click the list tab) changes this: the text is walked once, at every position the topmost matching entry wins, and replaced text is never touched again — the same behavior as stepping through matches with the **Replace** button.

- **Example** — With the entries `cat` → `dog` and `dog` → `cat`, the text `cat dog` becomes `cat cat` in sequential mode, but `dog cat` in one pass. Swaps like this are only possible in one-pass mode.
- **Per tab** — The option is stored per list tab, is saved in the list file, and survives restarts and tab duplication. New tabs start with it off.
- **Notes** — A short intro explains the mode on first activation. **Replace matches** counts the hits of each entry in the order they occur during the pass. Empty matches (`^`, `$`, `\b`, lookarounds) are replaced once per position, as **Replace All** does for a single entry.
- **Speed and accuracy** — Each entry remembers its next hit, so a step only searches what the last replacement could have changed; this keeps large lists fast when some entries have no hits in the file. Entries with lookbehind, `\K` or `\G` are searched at every step. Every hit is confirmed by a separate search with the entry's own settings before anything is written.

### Column Locking

You can lock specific column widths to prevent them from resizing automatically when the window layout changes. This is particularly useful for keeping key columns like **Find**, **Replace**, or **Comments** visible at a fixed size.

- **How to Lock** — Double-click the column divider line in the list header.
- **Visual Feedback** — A lock icon (🔒) appears in the header of the locked column.
- **Effect** — Locked columns maintain their exact pixel width, while unlocked columns adjust dynamically to fill the remaining space.

### List Saving and Loading
- **Save List / Load List** — Store and reload your search/replace entries. The Save dialog offers two formats: **MultiReplace Lists (*.mrl)**, the full-fidelity internal format with the settings preamble, and **CSV (Excel) (*.csv)**, plain CSV for spreadsheets and other tools. List files from earlier versions saved as `.csv` must be renamed to `.mrl` before loading; MultiReplace shows a hint when it detects one.
- **Copy & Paste** — Entries move in and out as text via the list's context menu or Ctrl+C/Ctrl+V. The clipboard uses the escaped dialect and accepts the same column-named input described under **Format**, so lists can also be generated externally and pasted straight in.
- **Drag & Drop** — You can load lists by dragging `.mrl` or `.csv` files onto the plugin window.
- **List Tabs** — Keep multiple lists open side by side. Click **+** to add a tab, double-click to rename, drag to reorder, right-click for options (Close, Close Multiple Tabs, Save, Save As, Save a Copy, Duplicate, Rename, Reload, Open File Location, Apply Column Layout to All Tabs, Replace All in One Pass). Dropping a list file on the tab bar opens it in its own tab. Tabs and their contents persist across sessions.
- **Format** — Plain-text, line-based. The list body is a CSV-style table of entries; an `.mrl` file additionally starts with a `[MultiReplace-Settings]...[End]` preamble storing per-list options (search mode, match whole word, match case, formula support and engine, wrap around, replace matches, one-pass mode, scope, CSV column/delimiter/quote settings). MultiReplace supports two body dialects:
  - **Escaped (internal)** — used by `.mrl` files and by the clipboard. Fields are quoted and special characters are escaped: `\` → `\\`, newline → `\n`, carriage return → `\r`, `"` → `""`. This keeps every entry on one physical line even when a field contains a real newline (e.g. a multi-line regex). It is the default format.
  - **Plain / "CSV (Excel)"** — standard RFC 4180 CSV. No backslash escaping (a `\` stays literal), fields are quoted only when they contain the delimiter, a quote, or a newline, embedded quotes are doubled (`""`), and real newlines are allowed inside quoted fields. This is what spreadsheets read and write, so you can build or edit lists in Excel (or any tool) and load them straight back. The field delimiter defaults to the Windows list separator (comma in most locales, semicolon in others such as German) and can be overridden with `[List] PlainCsvDelimiter` (`,` or `;`) in the INI; on load the delimiter is auto-detected from the header.
  - **Columns & header** — Both file loading and clipboard paste accept input whose first row is a column-name header. Known names: `Find`, `Replace`, `Selected`, `WholeWord`, `MatchCase`, `FormulaSupport`, `Extended`, `Regex`, `Comments`, `LastModified` (case-insensitive; spaces, underscores, hyphens ignored). Columns can be in any order, unknown columns are ignored, and only `Find` is required — missing optional columns default to off / empty. The smallest valid input is two lines: `Find` followed by a search pattern.
  
  The two dialects cannot be told apart from content alone (a backslash is an escape in one and a literal in the other), so the format follows the file extension: `.mrl` is the escaped format, any other extension is read and written as plain CSV. The Save dialog's file type sets the extension. Plain CSV does not carry the settings preamble; in an `.mrl` file it is optional and read when the first line is `[MultiReplace-Settings]`. Workspace preferences (column widths, visibility, order) stay local to each user's INI and are not written into the file, so lists remain portable across machines and users.

## Plugin Menu

The plugin registers a few entries under **Plugins → MultiReplace** in the Notepad++ menu bar. Most are one-click actions; the entries marked as toggles show a checkmark when active.

- **MultiReplace...** — Opens the MultiReplace panel, or closes it when it is open (also via an assigned shortcut).
- **Settings...** — Opens the **Settings Panel** (see [Settings and Customization](#settings-and-customization)).
- **Documentation** — Opens this README in the browser.
- **Focus Search Results** — Shows the Search Results Window and sets the keyboard focus to it.
- **Next Search Result** / **Previous Search Result** — Jump to the next or previous match in the editor and highlight it in the results (see [Search Results Window](#search-results-window)).
- **Mark Replacements** *(toggle)* — Marks every replacement in the text (see [Mark Replacements](#mark-replacements)).
- **Next Replacement** / **Previous Replacement** — Select the next or previous marked replacement.
- **Revert Replacement** — Puts back the replaced text of the mark at the cursor, or of all marks in the selection.
- **Go to List Entry** — Selects the list entry that made the mark at the cursor.
- **Tandem Mode** *(toggle)* — Attaches the MultiReplace window to the *outside* of a Notepad++ window edge and keeps it there on every move or resize. The last used edge is remembered, and the enabled state survives Notepad++ restarts.
- **Reopen on Startup** *(toggle)* — When enabled, MultiReplace automatically reopens on the next Notepad++ launch if it was open at the previous shutdown. Opt-in by design, so the plugin only appears when you want it to.
- **About** — Shows version and credits.

## Settings and Customization

You can customize the behavior and appearance of MultiReplace via the dedicated **Settings Panel**. To open it, choose **Plugins > MultiReplace > Settings...**.

### 1. Search and Replace
Control the behavior of search operations and cursor movement.

- **Replace: Don't move to the following occurrence** — If checked, the cursor remains on the current match after clicking "Replace". If unchecked, it automatically jumps to the next match (standard behavior).
- **Find All, Replace All, Mark: start at cursor** — If checked and Wrap around is off, "Find All", "Replace All", and "Mark Matches" start from the current cursor position. Runs over open documents or files never start at the cursor. If unchecked, operations always process the entire defined scope.
- **Mute all sounds** — Disables the notification sound (beep) when a search yields no results. The window will still flash visually to indicate "not found".
- **Show formula error dialogs** — Shows a dialog when a formula cannot be compiled or fails while running, or when an ExprTk formula returns an invalid number (NaN or Infinity). When off, no dialog is shown: a formula error still stops the run and is named in the status bar, and matches with an invalid number are left unchanged and counted in the end-of-run summary.

**Find input from selection** — Controls how the editor selection is brought into the **Find what** field. See [Filling the Find Field from Selection](#filling-the-find-field-from-selection) for the full workflow.

- **Fill Find field with selected text on activation** — When enabled, the current editor selection is copied into the **Find what** field when MultiReplace becomes visible, and when **Ctrl+Shift+H** is pressed while the panel is open.
- **Auto-escape special characters for active search mode** — When enabled, the picked-up text is automatically escaped to match the active search mode literally. In **Regex** mode, metacharacters like `(`, `)`, `.`, `+`, `?` are prefixed with `\`, tabs become `\t`, and any line ending (CR, LF, or CRLF) becomes `\R` (matches any newline sequence). In **Extended** mode, line breaks and tabs are converted to `\n`, `\r`, `\t`. In **Normal** mode no transformation is applied.

### 2. File Search
Settings for **Find/Replace in Files**.

- **Skip files larger than** — Defines a maximum size (in MB). Skips larger files to ensure responsiveness and prevent high memory usage. Text files over 2 GB, and in the 32-bit build any file over 2 GB, are always skipped as too large.
- **Skip binary files** — Enabled by default: files containing NUL bytes in their first 8 KB (and no text signature) are skipped, the same approach ripgrep and VS Code use. Disable it to search every file as raw bytes, matching the behavior of the native Notepad++ *Find in Files*. Either way the outcome is reported, and skipped files never count as searched: *Find in Files* appends `[1731 file(s) searched, 41 skipped: 38 binary, 2 too large, 1 unreadable]` to the result header, and *Replace in Files* states it in the status line as `Replace in files: 3 of 1731 file(s) modified. 41 file(s) skipped: 38 binary, 2 too large, 1 unreadable.` so counts are always accountable.
- **Use open documents instead of files on disk** — Enabled by default: a file that is open in Notepad++ is handled as the document in the editor, including unsaved changes. *Find in Files* searches that document, and *Replace in Files* changes it there, exactly like *Replace All* on that document: a document without unsaved changes is saved afterwards (no reload prompt), a document with unsaved changes is left unsaved for you to save, so nothing is ever saved behind your back; the status line reports how many changed documents were left unsaved. Disable it to work on the disk content only; *Replace in Files* then skips open documents with unsaved changes and reports them, since writing to disk underneath them would leave two diverging versions of the file. Only documents open in the current Notepad++ instance are recognized — a file open in another instance counts as not open.

**Notes** — *Find/Replace in Files* detects UTF-8 (with/without BOM), UTF-16 LE/BE with BOM and UTF-16 LE without BOM (same heuristic as Notepad++); the filter and hidden-folder handling follow Notepad++ semantics: patterns match like the native *Find in Files* filter, hidden **folders** are only entered when "In hidden folders" is checked, while hidden files inside scanned folders are always included. A folder that cannot be read (no permission, path too long, removed during the scan) is skipped and reported as `3 folder(s) unreadable` instead of ending the scan. Scans always run over the whole file, independent of the cursor-related options above. *Replace in Files* additionally verifies that a file's encoding round-trips losslessly before touching it and writes results atomically (temp file + replace), so a canceled run or full disk never leaves a half-written file. A file that cannot be written, for example because another program has it open, stays unchanged and is reported as not writable. Open documents get the same guarantee: a replacement that the document's code page cannot represent is rolled back and the file is reported as not encodable.

### 3. List View and Layout
Control how the replacement list behaves and how the Search Results Window shows hits. Which list columns are visible is set in the header context menu (see [List Columns](#list-columns)).

- **List Behavior:**
  - **Edit in-place on double-click** — When On, double-clicking a cell allows editing the text directly. When Off, double-clicking transfers the entry content to the top input fields.
  - **Show full text on hover** — Displays a tooltip with the complete text for long entries that are truncated in the view.
  - **Select list entry on Find Next/Prev** — Selects the list entry that produced the current match when stepping through matches with Find Next/Prev or Replace.
  - **Keep list always visible** — When enabled, toggling the list off no longer collapses it. The list stays visible and is dimmed instead, so you can keep using it as a reference while working with the single input fields. The same switch is available by right-clicking the **"Use List"** button in the panel. See [List Toggling](#list-toggling) for details.
  - **Add new entries at the top** — When enabled, **Add into List** inserts new entries at the top of the list instead of the end. The list order is also the processing order: Replace All applies the entries from top to bottom, and in one-pass mode the topmost matching entry wins.
  - **Scroll to new entries** — When enabled (default), the list scrolls to an entry added with **Add into List** and selects it. When disabled, the list stays where it is and keeps its selection, so you can go on working through a long list.
  - **Expanded edit height (lines)** — Defines how many lines the in-place edit box expands to when modifying multiline text (Range: 2–20).
- **Result Dock:**
  - **Find All: Group hits by list entry** — When On, search results in the docking window are grouped hierarchically by the list entry that found them. When Off, results are displayed as a flat list sorted by position.
  - **Use list colors in search results** — When checked, search hits in the result docking window are color-coded matching the specific color assigned to their list entry. When unchecked, all search results use a uniform standard color.

### 4. CSV Options
Settings specific to the CSV column manipulation and alignment features.

- **Flow Tabs: Right-align numeric columns** — When using the **Flow Tabs** feature (Column Alignment), numeric values will be right-aligned within their columns for better readability. Text remains left-aligned.
- **Flow Tabs: Don't show intro message** — Suppresses the informational dialog that appears when activating Flow Tabs for the first time.
- **Header rows (Sort, Find Duplicates)** — Number of header rows protected from sort and duplicate detection. Set to `0` to disable.
- **Mark duplicate rows with bookmarks** — Places Notepad++ bookmarks on duplicate lines for navigation (F2 / Shift+F2). Clears existing bookmarks when active.

### 5. Copy Report
Copies a report of the whole list to the clipboard via **Copy Report** from the context menu. The report always covers the entire list (selection is ignored) and is meant for spreadsheets; to copy entries back into MultiReplace use **Copy** instead.

- **Template** — Defines the output format using placeholders. Available placeholders:
  - `%FIND%` — Find pattern
  - `%REPLACE%` — Replace text
  - `%COMMENT%` — Comment
  - `%FCOUNT%` — Find count
  - `%RCOUNT%` — Replace count
  - `%MODIFIED%` — Last modified timestamp
  - `%ROW%` — Row number
  - `%SEL%` — Enabled state (1/0)
  - `%REGEX%`, `%CASE%`, `%WORD%`, `%EXT%`, `%VAR%` — Option flags (1/0)
  - Use `\t` for tab delimiter (e.g., `%FIND%\t%REPLACE%\t%COMMENT%` for TSV format).
- **Add header row** — Adds a header line with column names before the data rows. Enabled by default.

Fields are always quoted in Excel-compatible CSV style (embedded `"` doubled, real newlines kept inside the quoted field), so the report pastes straight into a spreadsheet.

### 6. Appearance
Customize the look and feel of the plugin window.

- **Interface:**
  - **Foreground transparency** — Sets the window opacity when the plugin is active/focused.
  - **Background transparency** — Sets the window opacity when the plugin loses focus.
  - **Scale factor** — Scales the entire plugin UI (buttons, text, list size). Useful for high-DPI monitors or accessibility preferences (Range: 50% to 200%).
  - **Enable tooltips** — Toggles the helper popups that appear when hovering over buttons and options.
- **Editor Marking:**
  - **Use list colors for text marking** — When checked, highlights matches in the editor using the specific color defined in the list entry. When unchecked, all marked text uses a single standard highlight color.

### INI-Only Settings

Some advanced options are not exposed in the UI and can only be configured by editing `MultiReplace.ini` directly. Edit the file while Notepad++ is closed: MultiReplace writes the whole file when Notepad++ exits, which would overwrite changes made in the meantime.

| Section | Key | Default | Description |
|---------|-----|---------|-------------|
| `[Lua]` | `SafeMode` | `0` | When set to `1`, a formula cannot reach the file system, start programs, load code or control the interpreter: `io`, `package`, `debug`, `dofile`, `load`, `loadfile`, `require` and `collectgarbage` are switched off, and `os` keeps only `date`, `time`, `clock` and `difftime`. A formula that uses one of them stops with a message naming it. `lkp`, `lvars` and `lcmd` keep working; code in an `lcmd` file is restricted in the same way. With the default `0` a formula can do whatever a Lua script can, so set `1` before running a list from someone else. |
| `[ListView]` | `DimIntensity` | `50` | Controls how strongly the list is dimmed when inactive (with **Keep list always visible** enabled or during a Ctrl+Shift bypass). Range: `0` (no dimming, list looks identical whether active or not) to `100` (text fully blended into background). Changes take effect after restarting Notepad++. |
| `[Interface]` | `TabMaxLength` | `15` | Maximum number of characters shown in tab labels before truncation with an ellipsis (…). Increase for longer logical names, decrease for a more compact tab bar. The full name remains visible in the tab tooltip regardless of this setting. Range: `4` to `60`. Changes take effect after restarting Notepad++. |
| `[ReplaceInFiles]` | `LoadThreads` | `auto` | Worker threads that load files ahead of the search in *Find/Replace in Files*. `auto`: 8 on network drives, 1 on optical drives, hard disks, and external USB/FireWire disks that do not report whether they are an SSD, and 4 on all other drives such as SSDs, USB sticks and SD cards. `1` to `8` sets the number; `0` loads every file on the main thread as before (for troubleshooting). Changes take effect after restarting Notepad++. |
| `[List]` | `PlainCsvDelimiter` | `auto` | Field delimiter for lists saved as plain CSV (Excel): `auto` follows the Windows list separator, `,` or `;` sets it. On load the delimiter is detected from the header. |

## Multilingual UI Support

MultiReplace follows the language selected in Notepad++ and uses its translation when available. Included: English, Brazilian Portuguese, Chinese (Simplified), Czech, Danish, French, German, Hungarian, Italian, Japanese, Polish, Portuguese, Russian, Spanish, Taiwanese Mandarin, Turkish and Ukrainian.

You can customize the translations by editing the `languages.ini` file located in:
`C:\Program Files\Notepad++\plugins\MultiReplace\` (or your specific installation path).

Contributions to the `languages.ini` file on [GitHub](https://github.com/daddel80/notepadpp-multireplace/blob/main/languages.ini) are welcome!