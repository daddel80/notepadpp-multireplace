# Formula Support — Engine Reference

The **Formula Support** option enables dynamic replacements that go beyond plain text substitution. Instead of a fixed replacement string, you write a small expression that is evaluated for each match — accessing the matched text, capture groups, counters, line and file information, and producing a computed result.

Two engines are available, selected via the `(L)` / `(E)` indicator next to the option in the panel. See the [Engine Overview](README.md#engine-overview) in the main README for a side-by-side comparison and decision guidance. This document is the syntax reference for both engines.

## Table of Contents
- [Lua Reference](#lua-reference)
  - [Quick Start: Formula Support](#quick-start-formula-support)
  - [Variables Overview](#variables-overview)
  - [Available Functions](#available-functions)
  - [Command Reference](#command-reference)
  - [String Formatting Helpers](#string-formatting-helpers)
  - [Preload Variables and Helpers](#preload-variables-and-helpers)
  - [Operators](#operators)
  - [If-Then Logic](#if-then-logic)
  - [Debug Mode](#debug-mode)
  - [More Examples](#more-examples)
- [ExprTk Reference](#exprtk-reference)
  - [Quick Start: ExprTk](#quick-start-exprtk)
  - [Pattern Syntax](#pattern-syntax---)
  - [Variables and Captures](#variables-and-captures)
  - [Match History](#match-history)
  - [Math Functions](#math-functions)
  - [Control Flow](#control-flow)
  - [String Output](#string-output)
  - [Operators](#operators-1)
  - [Skipping Matches](#skipping-matches)
  - [Sequence Generator](#sequence-generator)
  - [Base Conversions](#base-conversions)
  - [String Pack](#string-pack)
  - [CSV Column Access](#csv-column-access)
  - [Library Loading via loadlib](#library-loading-via-loadlib)
  - [Output Formatting](#output-formatting)
  - [Date Handling](#date-handling)
  - [More Examples](#more-examples-1)
  - [Limitations](#limitations)

<br>

## Lua Reference

---

### Quick Start: Formula Support

1. **Enable "Formula Support"** — Check the "**Formula Support**" option in the Replace interface.

2. **Use a Command:**

   **Option 1:** [`set(...)`](#setstrorcalc) → Directly replaces with a value or calculation.
   - **Find**: `(\d+)`
   - **Replace**: `set(tonum(CAP1) * 2)`
   - **Result**: Doubles numbers (e.g., `50` → `100`).

   *(Enable 'Regular Expression' in 'Search Mode' to use `(\d+)` as a capture group.)*

   **Option 2:** [`cond(...)`](#condcondition-trueval-falseval) → Conditional replacement.
   - **Find**: `word`
   - **Replace**: `cond(CNT==1, "FirstWord")`
   - **Result**: Changes only the **first** occurrence of "word" to "FirstWord".

3. **Use Basic Variables:**
   - **`CNT`**: Inserts the current match number (e.g., "1" for the first match, "2" for the second).
   - **`CAP1`**, **`CAP2`**, etc.: Holds captured groups when Regex is enabled.
     > **Capture Groups:** With a regex in parentheses `(...)`, matched text is stored in `CAP` variables (e.g., `(\d+)` in `Item 123` stores `123` in `CAP1`). For more details, refer to regex documentation.

   See the [Variables Overview](#variables-overview) for a complete list.

---

### Variables Overview

All variables below are registered under both upper- and lowercase. Pick whichever style reads better — `CNT` and `cnt` refer to the same value, as do `match` and `MATCH`, `cap1` and `CAP1`, and so on.

| Variable        | Description |
|-----------------|-------------|
| `CNT` / `cnt`   | Count of the detected string. |
| `LCNT` / `lcnt` | Count of the detected string within the line. |
| `LINE` / `line` | Line number where the string is found. |
| `LPOS` / `lpos` | Byte position of the match within the line (1-based). |
| `APOS` / `apos` | Byte position of the match in the document (1-based). |
| `COL` / `col`   | Column number where the string was found (CSV-Scope option selected). |
| `MATCH` / `match` | Contains the text of the detected string, in contrast to `CAP` variables which correspond to capture groups in regex patterns. |
| `FNAME` / `fname` | Filename or window title for new, unsaved files. |
| `FPATH` / `fpath` | Full path including the filename, or empty for new, unsaved files. |
| `CAP1` / `cap1`, `CAP2` / `cap2`, ... | Equivalents to regex capture groups, designed for use in the 'Formula Support' environment. Always strings; use `tonum(CAP1)` for calculations. Note: Standard counterparts (`$1`, `$2`, ...) cannot be used in this environment. |

**Notes:**
- `FNAME` and `FPATH` are updated for each file processed by `Replace All in Open Documents` and `Replace All in Files`. This ensures that variables always refer to the file currently being modified.
- **String Variables:** `MATCH` and `CAP` variables are always strings. For calculations, use `tonum(CAP1)`. Both dot (.) and comma (,) are recognized as decimal separators. Thousands separators are not supported.
- **Result as it is:** The result of `set()`, `cond()` and `lkp()` is inserted as it is in every search mode, so a path like `C:\new\test.txt` stays intact and `$1` is not replaced. Write line breaks and tabs in the Lua string itself, as `"\n"` and `"\t"`.
- **Runaway formulas:** A formula that runs longer than 10 seconds or takes more than 1 GB of memory for one match, such as an endless `while` loop, stops the run with a message. The time is checked between Lua instructions, so a single `string.find`, `match`, `gmatch` or `gsub` call runs to its end, however long its pattern takes.

<br>

### Available Functions

| Function | Description | Example |
|----------|-------------|---------|
| `set(v)` | Uses `v` (string or number) as the replacement. `nil` or any other type raises an error; to leave a match unchanged, use `cond()` without a false value. | `set("Value: " .. CNT)` |
| `cond(c, t, f)` | If `c` is true, returns `t`. If `c` is false, returns `f`. If `f` is omitted, skips replacement on false. | `cond(CNT > 5, "Over 5")` |
| `fmtN(n, d, f)` | Formats `n` with at most `d` decimals; `f = true` keeps exactly `d` decimals. All three arguments are required; wrap the call in `set()` or `cond()`. | `set(fmtN(math.pi, 2, true))` → `3.14` |
| `trim(s)` | Removes leading and trailing whitespace from string `s`. | `trim("  abc  ")` → `"abc"` |
| `tonum(s)` | Converts string `s` to number. Accepts both dot (.) and comma (,) as decimal separator. | `tonum(CAP1) * 2` |
| `padL(s, w, c)` | Pads string `s` on the **left** to width `w` with char `c`. Ideal for zero-padding IDs. | `padL(CNT, 3, "0")` → `"001"` |
| `padR(s, w, c)` | Pads string `s` on the **right** to width `w` with char `c`. Ideal for text alignment. | `padR(MATCH, 10, ".")` → `"Val......."` |
| `vars(t)` | Declares custom variables for use across replacements. Essential for carrying state between matches. | `vars({sum=0})` |
| `lkp(k, p, inner)` | Replaces the match with the value of key `k` from lookup file `p`. A missing key keeps the key itself, or, with `inner = true`, removes the match. | `lkp(MATCH, "C:\\list.lkp")` |
| `lvars(p)` | Loads all key-value pairs from file `p` as global variables. | `lvars("C:\\config.vars")` |
| `lcmd(p)` | Loads external Lua functions from file `p` to extend functionality. | `lcmd("C:\\helpers.lcmd")` |

<br>

### Command Reference

#### String Composition
`..` is employed for concatenation.
E.g., `"Detected "..CNT.." times."`

<br>

#### set(strOrCalc)
Directly outputs strings or numbers, replacing the matched text with a specified or calculated value.

| Find      | Replace with                                 | Regex | Description/Expected Output                                                 |
|-----------|----------------------------------------------|-------|-----------------------------------------------------------------------------|
| `apple`   | `set("banana")`                              | No    | Replaces every occurrence of `apple` with the string `"banana"`.           |
| `(\d+)`   | `set(tonum(CAP1) * 2)`                    | Yes   | Doubles any found number; e.g., `10` becomes `20`.                         |
| `found`   | `set("Found #"..CNT.." at position "..APOS)` | No    | Shows how many times `found` was detected and its absolute position.       |

<br>

#### cond(condition, trueVal, [falseVal])
Evaluates the condition and outputs `trueVal` if the condition is true, otherwise `falseVal`. If `falseVal` is omitted, the original text remains unchanged when the condition is false.

| Find        | Replace with                                                                     | Regex | Description/Expected Output                                                                                             |
|-------------|----------------------------------------------------------------------------------|-------|-------------------------------------------------------------------------------------------------------------------------|
| `word`      | `cond(CNT==1, "First 'word'", "Another 'word'")`                                 | No    | For the first occurrence of `word` → `"First 'word'"`; for subsequent matches → `"Another 'word'"`.                    |
| `(\d+)`     | `cond(tonum(CAP1)>100, "Large", cond(tonum(CAP1)>50, "Medium", "Small"))`  | Yes   | If > 100 → `"Large"`, if > 50 → `"Medium"`, otherwise → `"Small"`.                                                      |
| `anymatch`  | `cond(APOS<50, "Early in document", "Later in document")`                        | No    | If the absolute position `APOS` is under 50 → `"Early in document"`, otherwise → `"Later in document"`.                |

<br>

#### vars({Variable1=Value1, Variable2=Value2, ...})
**Note:** This command was previously named `init()` and has been renamed to `vars()`. For compatibility, `init()` still works.

Initializes custom variables for use in various commands, extending beyond standard variables like `CNT`, `MATCH`, `CAP1`. These variables can carry the status of previous find-and-replace operations to subsequent ones.

Custom variables persist from match to match and across list entries within one document. In **Replace All in Open Documents** and **Replace All in Files**, each document starts with a fresh state, as does every new button click.

**Init usage:** Can be used as an init entry (empty Find) to preload before replacements; not mandatory. See [Preload Variables and Helpers](#preload-variables-and-helpers) for workflow and examples.

| **Find**         | **Replace**                                                                                                                            | **Before**                                           | **After**                                                    | **Regex** | **Scope CSV** | **Description**                                                                                                              |
|------------------|----------------------------------------------------------------------------------------------------------------------------------------|------------------------------------------------------|--------------------------------------------------------------|-----------|---------------|------------------------------------------------------------------------------------------------------------------------------|
| `(\d+)`          | `vars({COL2=0,COL4=0}); cond(LCNT==4, COL2+COL4);`<br>`if COL==2 then COL2=tonum(CAP1) end;`<br>`if COL==4 then COL4=tonum(CAP1) end;`               | `1,20,text,2,0`<br>`2,30,text,3,0`<br>`3,40,text,4,0` | `1,20,text,2,22`<br>`2,30,text,3,33`<br>`3,40,text,4,44`       | Yes       | Yes           | Tracks values from columns 2 and 4, sums them, and updates the result for the 4th match in the current line.                |
| `\d{2}-[A-Z]{3}` | `vars({MATCH_PREV=''}); cond(LCNT==1,'Moved', MATCH_PREV); MATCH_PREV=MATCH;`                                                          | `12-POV,00-PLC`<br>`65-SUB,00-PLC`<br>`43-VOL,00-PLC` | `Moved,12-POV`<br>`Moved,65-SUB`<br>`Moved,43-VOL`            | Yes       | No            | Uses `MATCH_PREV` to track the first match in the line and shift it to the 2nd (`LCNT`) match during replacements.           |

<br>

#### lvars(filePath)

Loads custom variables from an external file. The file specifies variable names and their corresponding values. The loaded variables can then be used throughout the Replace process, similar to how variables defined with [`vars`](#varsvariable1value1-variable2value2-) work.

The parameter **filePath** must specify a valid path to a file. Supported path formats include:
- Escaped Backslashes: `"C:\\path\\to\\file.vars"`
- Forward Slashes: `"C:/path/to/file.vars"`
- Long Bracket String: `[[C:\path\to\file.vars]]`

**File:**
```lua
-- Local variables remain private
local PATH = [[C:\Data\Projects\]]

-- Only the returned variables are accessible in Replace operations
return {
    userName = "Alice",
    threshold = 10,
    enableFeature = true,
    fullPath = PATH .. "dataFile.lkp"
}
```

**Init usage:** Can be used as an init entry (empty Find) to preload before replacements; not mandatory. See [Preload Variables and Helpers](#preload-variables-and-helpers) for workflow and examples.

| Find          | Replace                                          | Regex | Scope CSV | Description                                                                     |
|---------------|--------------------------------------------------|-------|-----------|---------------------------------------------------------------------------------|
| *(empty)*     | `lvars([[C:\tmp\myVars.vars]])`                  | No    | No        | Loads variables such as `userName = "Alice"` and `threshold = 10`.             |
| `Hello`       | `set(userName)`                                  | No    | No        | Replaces `Hello` with the value of the variable `userName`, e.g., `"Alice"`.   |
| `(\d+)`       | `cond(threshold > 5, "Above", "Below")`          | Yes   | No        | Replaces the match based on the condition evaluated using the variable `threshold`. |

**Key Points:**
- **Conditional Loading**: Variables can be loaded conditionally by placing `lvars()` alongside a specific Find pattern. In this case, the variables are initialized at the first match. Each file is loaded once per document, so values the formula changes afterwards stay.
- **Local vs. Returned Variables**: Only variables explicitly included in the return table of the .vars file are available for use. Any local variables remain private to the file.

<br>

#### lkp(key, hpath, inner)
Performs an external lookup of **key** against an indexed data file located at **hpath** and returns the corresponding value. By default, if the **key** is not found, `lkp()` simply reverts to the key itself. Setting **inner** to `true` instead yields a `nil` result when the key is missing, allowing for conditional checks or deeper nested logic.

**Key and File Path:**
- **Key** — The **key** can be either a string or a number. Numbers are automatically converted to strings to ensure compatibility in the lookup process.
- **File Path (hpath)** — The **hpath** must point to a valid `.lkp` file that returns a table of data. Supported path formats: Escaped Backslashes, Forward Slashes, or Long Bracket String.

**Data File Format:**

Each lkp file must be defined as a table of entries in the form `{ [keys], value }`, where `[keys]` can be:
- A single key (e.g., `"001"`).
- An array of keys (e.g., `{ "001", "1", 1 }`) mapping to the same value.

**Example:**
```lua
return {
    { {"001", "1", 1}, "One" },
    { 2, "Two" },
    { "003", "Three" }
}
```

In this example:
- `'001'`, `'1'`, and `1` all correspond to `"One"`.
- `2` corresponds to `"Two"`.
- `'003'` directly maps to `"Three"`.

**Caching Mechanism:**
Once `lkp()` loads the data file for **hpath**, the parsed table is cached in memory for the current document.

**inner Flag:**
- **`false` (default, can be omitted)**: If the key is not found, `lkp()` returns the **search term itself** (e.g., `MATCH`, `CAP1`), instead of a mapped value.
- **`true`**: If the key is not found, the replacement is `nil`, so the match is removed.

**Examples:**

| **Find**   | **Replace**                                                    | **Regex** | **Scope CSV** | **Description**                                                                                      |
|------------|----------------------------------------------------------------|-----------|---------------|------------------------------------------------------------------------------------------------------|
| `\b\w+\b`  | `lkp(MATCH, [[C:\tmp\hash.lkp]], true)`                        | Yes       | No            | Uses **inner = true**: If found, replaces with mapped value. If not found, original word is removed. |
| `(\d+)`    | `lkp(CAP1, "C:/path/to/myLookupFile.lkp")`                     | Yes       | No            | Uses **inner = false** (default): If found, replaces with mapped value. If not, returns `CAP1`.      |
| `\b\w+\b`  | `local r = lkp(MATCH, [[C:\tmp\hash.lkp]], true).result; set(r or "NoKey")` | Yes | No | Uses **inner = true**: If lookup result is non-`nil`, replaces with mapped value; otherwise `"NoKey"`. |
| `\b\w+\b`  | `cond(COL==3, lkp(MATCH, [[C:/tmp/col3_hash.lkp]]))`           | No        | Yes           | Looks up values in the third column (`COL==3`) using a separate lookup file.                         |

<br>

#### fmtN(num, maxDecimals, fixedDecimals)
Formats numbers based on precision (maxDecimals) and whether the number of decimals is fixed (fixedDecimals being true or false).

**Note**: `fmtN()` only returns the formatted number as text; to use it as the replacement, pass it to `set()` or `cond()`, alone or within a longer string such as `set("Total: " .. fmtN(sum, 2, true))`.

| Example                             | Result  |
|-------------------------------------|---------|
| `set(fmtN(5.73652, 2, true))`       | 5.74    |
| `set(fmtN(5.0, 2, true))`           | 5.00    |
| `set(fmtN(5.73652, 4, false))`      | 5.7365  |
| `set(fmtN(5.0, 4, false))`          | 5       |

<br>

#### lcmd(path)

Load user-defined helper functions from a Lua file. The file must `return` a table of functions. `lcmd` registers those functions as globals for the current run.

**Purpose:** Add reusable helper functions (formatters, slugifiers, padding, small logic). Helpers **must return a string or number** and are intended to be called from **action** commands (e.g. `set(...)`, `cond(...)`).

**Init usage:** Can be used as an init entry (empty Find) to preload before replacements; not mandatory. See [Preload Variables and Helpers](#preload-variables-and-helpers) for workflow and examples.

| Find      | Replace                                                        | Regex | Description |
|-----------|----------------------------------------------------------------|-------|-------------|
| *(empty)* | `lcmd([[C:\tmp\helpers.lcmd]])`                                | No    | Load helpers from file (init row — no replacement). |
| `(.+)`    | `set(slug(CAP1))`                                              | Yes   | Create a URL-safe slug from the whole line using `slug`. |
| `([a-z_]+)` | `set(titleCase(CAP1))`                                       | Yes   | Convert snake_case to Title Case using `titleCase`. |
| `\{\{(.*?)\}\}` | `set(file_log(MATCH, [[C:\tmp\out.txt]]))`               | Yes   | Logs the entire search hit to a custom file, leaving the original text unchanged. |

**File format:**
```lua
-- C:\tmp\helpers.lcmd
return {
  -- slug: create a URL-friendly slug
  -- Usage: set(slug("Hello World!"))  → "hello-world"
  slug = function(s)
    s = tostring(s or ""):lower()
    s = s:gsub("%s+", "-"):gsub("[^%w%-]", "")
    return s
  end,

  -- titleCase: convert snake_case or space-separated to Title Case
  -- Usage: set(titleCase("hello_world"))  → "Hello World"
  titleCase = function(s)
    s = tostring(s or "")
    s = s:gsub("_", " ")
    s = s:gsub("(%a)([%w]*)", function(first, rest)
      return first:upper() .. rest:lower()
    end)
    return s
  end,

  -- wrap: wrap text at specified width
  -- Usage: set(wrap("long text here", 40))  → wrapped text
  wrap = function(s, width)
    s = tostring(s or "")
    width = tonum(width) or 80
    local result = {}
    for line in s:gmatch("[^\n]+") do
      while #line > width do
        local pos = line:sub(1, width):match(".*()%s") or width
        table.insert(result, line:sub(1, pos - 1))
        line = line:sub(pos + 1)
      end
      table.insert(result, line)
    end
    return table.concat(result, "\n")
  end,

  -- file_log: append match to file, return original match
  -- Usage: set(file_log(MATCH, [[C:\tmp\out.txt]]))
  file_log = function(match, path)
    if match == nil then return "" end
    path = path or [[C:\tmp\matches.txt]]
    local f = io.open(path, "a")
    if not f then return match end
    f:write(tostring(match) .. "\n")
    f:close()
    return match
  end,
}
```

<br>

### String Formatting Helpers

The following built-in helper functions are available for string manipulation:

| Function | Description | Example |
|----------|-------------|---------|
| `trim(s)` | Removes leading and trailing whitespace from string `s`. Useful for cleaning up database dumps or messy CSVs. | `trim("  abc  ")` → `"abc"` |
| `tonum(s)` | Converts string `s` to number. Accepts both dot (.) and comma (,) as decimal separator. Returns `nil` if conversion fails. | `tonum("3,14")` → `3.14` |
| `padL(s, w, c)` | Pads string `s` on the **left** to width `w` with character `c` (default: space). Use `padL(CNT, 3, "0")` to generate sorted file names like `file_001.txt`. | `padL("42", 5, "0")` → `"00042"` |
| `padR(s, w, c)` | Pads string `s` on the **right** to width `w` with character `c` (default: space). Useful to align text into fixed-width columns. | `padR("Val", 10, ".")` → `"Val......."` |

#### `tonum` parsing behavior

The `tonum()` helper normalizes commas to periods and delegates to Lua's built-in `tonumber()`. The strict return semantics (e.g. `nil` on trailing junk) follow Lua convention — combine with `or` for a default: `tonum(CAP1) or 0`.

| Input          | Result    | Note                                            |
|----------------|-----------|-------------------------------------------------|
| `"42"`         | `42`      |                                                 |
| `"3.14"`       | `3.14`    |                                                 |
| `"3,14"`       | `3.14`    | comma accepted as decimal                       |
| `"-7,5"`       | `-7.5`    |                                                 |
| `""`, `nil`, `"abc"`     | `nil` | not a number                                    |
| `"$100"`       | `nil`     | leading non-digit fails                         |
| `"3,14abc"`    | `nil`     | trailing characters cause failure               |
| `"  42  "`     | `42`      | surrounding whitespace tolerated                |
| `"0x1F"`, `"1e3"` | `31`, `1000` | hex and scientific notation supported   |

<br>

### Preload Variables and Helpers
Use init entries (empty Find) to preload variables or helper functions before any replacements run. Init entries run once per Replace-All (or per list pass) and do not change text directly.

**How it works:**
- **Place `vars()`, `lvars()` or `lcmd()` next to an empty Find field.**
- This entry does **not** search for matches but runs before replacements begin.
- It ensures that **variables and helpers are loaded once**, regardless of their position in the list.
- Use **Formula Support = ON** for init rows so loaded variables/helpers are available to later rows.

**Examples:**

| **Find**    | **Replace**                                 | **Description** |
|-------------|---------------------------------------------|-----------------|
| *(empty)*   | `vars({prefix = "ID_"})`                    | Set `prefix` before replacements. |
| *(empty)*   | `lvars([[C:\path\to\myVars.vars]])`         | Load variables from file (file must `return { ... }`). |
| *(empty)*   | `lcmd([[C:\tmp\helpers.lcmd]])`             | Load helpers from file (e.g. `slug`, `titleCase`). |
| `(\d+)`     | `set(prefix .. CAP1)`                       | Uses `prefix` from init (`123` → `ID_123`). |
| `(\d+)`     | `set(padL(CAP1, 6, '0'))`                   | Use the built-in helper `padL` to zero-pad (`123` → `000123`). |
| `(.+)`      | `set(slug(CAP1))`                           | Use helper loaded by `lcmd` to create a slug (`Hello World!` → `hello-world`). |

<br>

### Operators

| Type           | Operators                                | Example                                                |
|----------------|------------------------------------------|--------------------------------------------------------|
| Concatenation  | `..`                                     | `set("Found "..CNT)`                                   |
| Arithmetic     | `+`, `-`, `*`, `/`, `^`, `%`             | `set(CNT * 2)`                                         |
| Relational     | `==`, `~=`, `<`, `>`, `<=`, `>=`         | `cond(LINE == 1, "First", "Not first")`               |
| Logical        | `and`, `or`, `not`                       | `cond(LINE > 5 and CNT < 10, "Midrange", "Other")`    |

<br>

### If-Then Logic
If-then logic is integral for dynamic replacements, allowing users to set custom variables based on specific conditions. This enhances the versatility of find-and-replace operations.

**Note**: A match for which neither `set()` nor `cond()` runs stays unchanged, so both can also be used inside `if` statements. Keep `vars()` outside, so the variables exist from the first match on.

**Syntax Combinations:**
- `if condition then ... end`
- `if condition then ... else ... end`
- `if condition then ... elseif another_condition then ... end`
- `if condition then ... elseif another_condition then ... else ... end`

**Example:**

This example uses an `if` statement to restart a running total on every line; `set()` stays outside the `if`:

| Find    | Replace | Regex | Before | After |
|---------|---------|-------|--------|-------|
| `(\d+)` | `vars({SUM=0, LAST=0}); if LINE ~= LAST then SUM = 0; LAST = LINE end; SUM = SUM + tonum(CAP1); set(SUM)` | Yes | `1 2 3`<br>`10 20` | `1 3 6`<br>`10 30` |

<br>

### Debug Mode

The **Debug Mode** pauses before each replacement and shows the current values of all variables, so you can follow the logic match by match. While the window is open, the MultiReplace panel waits; if the document changes or another document is shown before **Next**, the run stops.

**How to enable:**
* **Via Menu:** Click the arrow on the **Replace All** button and select **Debug Mode**. This is the standard way to debug.
* **Via Script:** Initialize the `DEBUG` variable in your replacement string. This overrides the menu setting and allows for conditional debugging.

| Find | Replace | Description |
| :--- | :--- | :--- |
| *(empty)* | `vars({DEBUG=true})` | **Globally** enables Debug Mode for the run (acts as an [Init entry](#preload-variables-and-helpers)). |
| `(\d+)` | `if CNT==50 then DEBUG=true end; set(CAP1)` | Activates Debug Mode **starting from** the 50th match. |

<br>

### More Examples

| Find              | Replace                                                                                                     | Regex | Scope CSV | Description                                                                                     |
|-------------------|-------------------------------------------------------------------------------------------------------------|-------|-----------|-------------------------------------------------------------------------------------------------|
| `;`               | `cond(LCNT==5,";Column5;")`                                                                                 | No    | No        | Adds a 5th Column for each line into a `;` delimited file.                                      |
| `key`             | `set("key"..CNT)`                                                                                           | No    | No        | Enumerates key values by appending the count of detected strings. E.g., key1, key2, key3, etc.  |
| `(\d+)`           | `local n=tonum(CAP1); set(CAP1.."€ The VAT is: "..(n*0.15).."€ Total: "..(n*1.15).."€")`  | Yes   | No        | Finds a number and calculates VAT at 15%, displaying original, VAT, and total.                  |
| `---`             | `cond(COL==1 and LINE<3, "0-2", cond(COL==2 and LINE>2 and LINE<5, "3-4", cond(COL==3 and LINE>=5, "5-9")))` | No    | Yes       | Replaces `---` with a specific range based on `COL` and `LINE` values.                          |
| `(\d+)\.(\d+)\.(\d+)` | `local c1,c2,c3=tonum(CAP1),tonum(CAP2),tonum(CAP3); cond(c1>0 and c2==0 and c3==0, MATCH, cond(c2>0 and c3==0, " "..MATCH, "  "..MATCH))` | Yes   | No        | Alters spacing based on version number hierarchy, aligning lower hierarchies with spaces.        |
| `(\d+)`           | `set(tonum(CAP1) * 2)`                                                                                   | Yes   | No        | Doubles the matched number. E.g., `100` becomes `200`.                                          |
| `;`               | `cond(LCNT == 1, string.rep(" ", 20-(LPOS))..";")`                                                          | No    | No        | Inserts spaces before the semicolon to align it to the 20th character position.                 |
| `-`               | `cond(LINE == math.floor(10.5 + 6.25*math.sin((2*math.pi*LPOS)/50)), "*", " ")`                              | No    | No        | Draws a sine wave across a canvas of '-' characters.                                            |
| `^(.*)$`          | `vars({MATCH_PREV=1}); cond(MATCH == MATCH_PREV, ''); MATCH_PREV=MATCH;`                                    | Yes   | No        | Empties every line that repeats the line directly above it (the empty line stays).              |

<br>

## ExprTk Reference

ExprTk is a numeric expression engine. Its design goal is concise inline math: where Lua wraps every formula in `set(...)`, ExprTk drops the formula directly into the replace string via `(?=...)` markers. This makes it the better choice when the work is mostly arithmetic, statistics, or value transformation on captured numbers. It also carries a real string toolkit — slice, split, trim, find, replace, concatenation, and number/character conversions — so light-to-moderate text shaping stays inside ExprTk; see [String Output](#string-output) and the string helper functions below.

---

### Quick Start: ExprTk

1. **Switch to ExprTk** — Click the `(L)` indicator next to **Formula Support** so it shows `(E)`.

2. **Enable Formula Support** — Check the **Formula Support** option in the Replace interface.

3. **Try a simple expression:**

   - **Find:** `(\d+)`
   - **Replace:** `(?=num(1) * 2)`
   - **Input:** `42`
   - **Output:** `84`

   Every captured number is doubled. The `(?=...)` block is the expression; everything outside it is literal text in the output.

4. **Mix expressions and literal text:**

   - **Find:** `(\d+)`
   - **Replace:** `value=(?=num(1)) doubled=(?=num(1)*2)`
   - **Input:** `42`
   - **Output:** `value=42 doubled=84`

   A single replace string can contain **any number** of `(?=...)` blocks interleaved with literal text. This is the core idiom — small, focused expressions instead of one big script.

5. **Build a running total across matches:**

   - **Find:** `(\d+)`
   - **Replace:** `(?=num(1) + numprev())`
   - **Input lines:** `5`, `10`, `3`
   - **Output lines:** `5`, `15`, `18`

   `numprev()` reads the previous match's value with `0` as the implicit fallback, so the chain bootstraps automatically on the first match. See [Match History](#match-history) for the full reader catalog.

<br>

### Pattern Syntax: `(?= ... )`

Every ExprTk expression in a replace string is wrapped in `(?=` and `)`.

| Syntax           | Meaning                                                               |
|------------------|-----------------------------------------------------------------------|
| `(?=expr)`       | Evaluate the expression and insert its result at this position.       |
| `\(?=`           | Literal `(?=` — backslash escapes the marker. In regex mode write `\(\?=`. |
| `\\`             | Literal backslash. In regex and extended mode write `\\\\`.         |
| any other text   | Literal output, including UTF-8 byte sequences.                       |

In regex mode the literal text is a Notepad++ replace string: `$1` and `\1` insert groups, and `\`, `$`, `(`, `)` and `?` must be escaped with `\` to appear as is. In extended mode `\n`, `\t` and the other escapes work in the literal text. Otherwise literal text is copied unchanged. Formula results are inserted as they are in every mode.

The closing `)` is matched by depth-counting, so balanced parentheses inside the expression — like `min(num(1), num(2))` — work naturally without extra escaping.

<br>

### Variables and Captures

ExprTk receives the same per-match context as Lua, but exposed differently because ExprTk is numeric-first. All variables below are registered under both upper- and lowercase — pick the style you prefer.

**Function names are also case-insensitive.** `num(1)`, `Num(1)`, and `NUM(1)` all call the same function; the same applies to `numprev` / `NumPrev` / `NUMPREV`, `txt` / `TXT`, and every other built-in. This is enforced consistently from the parser through to the match-history analyzer.

#### Numeric variables (read-only)

| Name          | Description                                                       |
|---------------|-------------------------------------------------------------------|
| `CNT` / `cnt`   | Number of the current match of this list entry in the current document (1-based); skipped matches count too. |
| `LCNT` / `lcnt` | The same, counted within the current line.                      |
| `LINE` / `line` | 1-based line number of the current match.                       |
| `LPOS` / `lpos` | Byte position of the match within the line (1-based).           |
| `APOS` / `apos` | Byte position of the match in the document (1-based).           |
| `COL` / `col`   | CSV column index (CSV mode), 0 otherwise.                       |
| `HIT` / `hit`   | Numeric value of the full match (same as `num(0)`).             |

#### String variables (read-only)

| Name              | Description                                  |
|-------------------|----------------------------------------------|
| `FPATH` / `fpath` | Full path of the document being processed.   |
| `FNAME` / `fname` | Filename without path.                       |

To access the matched text as a string, use `txt(0)`. To reference the match in the replace template directly, use `$0` (whole match) or an explicit capture group `(...)` referenced with `\1`.

#### Capture access

| Function       | Returns | Use case                                                              |
|----------------|---------|-----------------------------------------------------------------------|
| `num(N)`       | number  | Capture group N as `double`. `num(0)` is the full match. Non-numeric captures yield `NaN`. |
| `num(N, P)`    | number  | Capture N from the match `P` matches ago. `P=0` is the current match. Past history → `NaN`. See [Match History](#match-history). |
| `num(N, P, V)` | number  | Same, but `V` is the fallback when the lookup fails or the captured text doesn't parse. |
| `txt(N)`       | string  | Capture group N as text. `txt(0)` is the full match. |
| `txt(N, P)`    | string  | Capture N text from the match `P` matches ago. Past history → empty string. |
| `txt(N, P, V)` | string  | Same, but `V` is the fallback string when the lookup fails. |

#### Match-aware functions

| Function       | Returns | Use case                                                                                            |
|----------------|---------|-----------------------------------------------------------------------------------------------------|
| `seq([s,[i]])` | number  | Sequence value `s + (CNT-1)*i`. Both arguments default to `1` so `seq()` yields 1, 2, 3, ... See [Sequence Generator](#sequence-generator). |
| `skip()`       | -       | Mark the current match as untouched. See [Skipping Matches](#skipping-matches).                   |
| `numcol(N)` / `numcol('name')` | number | CSV column on the current row, parsed as `double`. NaN if missing or non-numeric. See [CSV Column Access](#csv-column-access). |
| `txtcol(N)` / `txtcol('name')` | string | CSV column as text. See [CSV Column Access](#csv-column-access). |

**Number parsing notes:**

`num(N)` parses captures with a single `.` or `,` accepted as the decimal separator (more than one separator - mixed or repeated, as in thousands grouping - yields `NaN`, since the intended value is ambiguous), skips leading spaces and tabs, accepts a leading `+` or `-`, tolerates trailing non-numeric characters, and yields `NaN` when no digits follow. When an expression evaluates to `NaN` (for example `0/0`, `log(-1)`, `sqrt(-1)`) or to `±Infinity` (for example `1/0`), MultiReplace shows a dialog with three choices: skip just this match, skip every NaN for the rest of the run, or stop the run. With **Show formula error dialogs** turned off, such matches are skipped without a dialog and counted in the summary at the end of the run. Skipped matches are left untouched, so no original data is lost.

| Capture text                         | `num(N)`            | Note                                            |
|--------------------------------------|---------------------|-------------------------------------------------|
| `"42"`                               | `42`                |                                                 |
| `"3.14"`                             | `3.14`              |                                                 |
| `"3,14"`                             | `3.14`              | comma accepted as decimal                       |
| `"-7,5"`                             | `-7.5`              |                                                 |
| `""`, `"abc"`                        | `NaN`               | unparseable                                     |
| `"$100"`                             | `NaN`               | leading non-digit                               |
| `"3,14abc"`                          | `3.14`              | trailing characters tolerated                   |
| `" 42"`, `"+42"`                     | `42`                | leading spaces and sign accepted                |
| `"1.5, rest"`                        | `1.5`               | a separator in the trailing text does not count |
| `"1,234,567"`, `"1.000.000"` (thousands) | `NaN`           | more than one separator is rejected — remove the grouping first (see below) |
| `"1.234,56"` or `"1,234.56"`         | `NaN`               | mixing `.` and `,` is rejected — capture a single separator type |

**Reading grouped numbers.** Because more than one separator yields `NaN`, a thousands-grouped number must have its grouping removed before parsing. Do this in the formula with `replace()`, once you know which character is the grouping separator:

- US grouping (`1,234.56`): `(?=tonum(replace(txt(1), ',', '')))` → `1234.56`
- European grouping (`1.234,56`): `(?=tonum(replace(txt(1), '.', '')))` → `1234.56` (the remaining comma is read as the decimal point)

This needs the format to be known up front — a value with a single separator (e.g. `1.234`) stays ambiguous between a decimal and a thousands group and cannot be disambiguated automatically.

<br>

### Match History

ExprTk keeps a small ring buffer of previously processed matches so a formula can look back at what an earlier match captured or what an earlier block emitted. The buffer is sized at compile time from the lookback depth the template actually uses — templates that never use a history function pay no runtime cost at all.

**Three reader families**, all sharing the same `(p[, v])` lookback shape:

| Reader family         | Reads from history                | Block index                                       |
|-----------------------|-----------------------------------|---------------------------------------------------|
| `num` / `txt`         | A specific **capture group**      | `n` = capture index                               |
| `numout` / `txtout`   | A specific **block's output**     | `n` = block index (1-based, by template position) |
| `numprev` / `txtprev` | The **same block's** output       | implicit (= the running block)                    |

Shared argument semantics:

| Arg | Meaning                                                                                  |
|-----|------------------------------------------------------------------------------------------|
| `n` | Capture or block index. Literal negative `n` is rejected at compile time in `num`/`txt` arity-2/3. |
| `p` | Lookback depth. `p=0` is the current match; `p=1` the previous; `p>=2` walks further back. Literal negative `p` is rejected at compile time. |
| `v` | Optional fallback. Returned when the lookup fails — past history, out-of-range, type mismatch (numeric reader against a string slot or vice versa), or, for numeric readers, a non-finite result. |

A **block** is one `(?=...)` expression in the template, numbered `1, 2, 3, ...` in source order (literal text in between doesn't count).

<br>

#### num(N, P), num(N, P, V) — capture from a previous match

| Function       | Default `p` | Default `v` | Description                                       |
|----------------|-------------|-------------|---------------------------------------------------|
| `num(N, P)`    | —           | `NaN`       | Capture N from the match P matches ago.           |
| `num(N, P, V)` | —           | `V`         | Same, plus `V` when the capture doesn't parse to a finite number. |

| Find          | Replace                                          | Description                                                                 |
|---------------|--------------------------------------------------|-----------------------------------------------------------------------------|
| `^(\d+)$`     | `(?=num(1, 0) - num(1, 1, 0))`                   | Difference to the previous match's capture 1. First match's diff = its own value (V=0 fallback). |
| `(\d+),(\d+)` | `(?=num(2) - num(2, 1, 0))`                      | Same idea on capture 2, with arity-1 sugar for the current match.            |

<br>

#### txt(N, P), txt(N, P, V) — capture text from a previous match

| Function       | Default `p` | Default `v` | Description                                       |
|----------------|-------------|-------------|---------------------------------------------------|
| `txt(N, P)`    | —           | `""`        | Capture N text from the match P matches ago.      |
| `txt(N, P, V)` | —           | `V`         | Same, with explicit fallback string.              |

| Find      | Replace                                              | Description                                                |
|-----------|------------------------------------------------------|------------------------------------------------------------|
| `^(\w+)$` | `(?=txt(1, 1, 'first') + ' -> ' + txt(1))`           | Predecessor chain: `first -> word1`, `word1 -> word2`, ... |

<br>

#### numout / txtout — read a block's output

| Function          | Default `p` | Default `v` | Description                                                                 |
|-------------------|-------------|-------------|-----------------------------------------------------------------------------|
| `numout(N)`       | **0**       | `NaN`       | Block N's numeric output from the current match (earlier finished blocks). N is 1-based: `numout(1)` is the first block. |
| `numout(N, P)`    | —           | `NaN`       | Block N's numeric output from match P ago. `P=0` reads earlier finished blocks of the same match. |
| `numout(N, P, V)` | —           | `V`         | Same, with explicit fallback (also fires on type mismatch and non-finite).  |
| `txtout(N)`       | **0**       | `""`        | Block N's string output from the current match (earlier finished blocks). N is 1-based. |
| `txtout(N, P)`    | —           | `""`        | Block N's string output from match P ago.                                   |
| `txtout(N, P, V)` | —           | `V`         | Same, with explicit fallback string.                                        |

The block index `N` is **1-based**: `numout(1)` is the first block, `numout(2)` the second. `numout(0)` is invalid and returns the fallback (there is no "block zero"; this differs from `num(0)`, which mirrors the regex whole-match group). The arity-1 default `P=0` reads within the **current** match — the typical question is "what did an earlier block on this line produce?". A block can only read **earlier** finished blocks; reading the current block or any later one returns the fallback. Use an explicit `P>=1` to reach back into previous matches.

| Find            | Replace                                              | Description                                                                |
|-----------------|------------------------------------------------------|----------------------------------------------------------------------------|
| `^(\w+),(\d+)$` | `(?=num(2)) (?=numout(1) * 2)`                       | The second block reads the first block's output of the same match (default `P=0`) and doubles it. |
| `(\d+)`         | `(?=num(1)) prev:(?=numout(1, 1, 0))`                | First spec emits the value; second spec emits the previous match's first block (or 0 the first time). |

<br>

#### numprev / txtprev — same block, previous match

| Function        | Default `p` | Default `v` | Description                                                                 |
|-----------------|-------------|-------------|-----------------------------------------------------------------------------|
| `numprev()`     | **1**       | **0**       | Same block's numeric output from the previous match. **`v=0` default** makes running totals a one-liner. |
| `numprev(P)`    | —           | `NaN`       | Same block's numeric output from match P ago.                               |
| `numprev(P, V)` | —           | `V`         | Same, with explicit fallback (also fires on type mismatch and non-finite).  |
| `txtprev()`     | **1**       | `""`        | Same block's string output from the previous match.                         |
| `txtprev(P)`    | —           | `""`        | Same block's string output from match P ago.                                |
| `txtprev(P, V)` | —           | `V`         | Same, with explicit fallback string.                                        |

`numprev` / `txtprev` are shorthand for `numout(currentBlockIndex, p, v)` / `txtout(currentBlockIndex, p, v)`. The block index is implicit — every block tracks its own independent history. The `numprev()` arity-0's `v=0` default is the key ergonomic feature: without it, the first match in a running-total chain would propagate `NaN` and corrupt every subsequent result.

| Find      | Replace                                                    | Description                                                                 |
|-----------|------------------------------------------------------------|-----------------------------------------------------------------------------|
| `(\d+)`   | `(?=num(1) + numprev())`                                   | Running total. First match emits its value alone (no previous, v=0); subsequent matches accumulate. |
| `(\d+)`   | `(?=max(num(1), numprev()))`                               | Running maximum: the largest value up to this match (the first match compares against the fallback 0). |
| `^(\w+)$` | `(?=txtprev(1, 'first') + ' -> ' + txt(1))`                | Growing chain: each match appends its text to the previous output (`first -> alpha`, then `first -> alpha -> beta`, ...). |

<br>

#### Worked examples: `numout` vs `numprev`

Both readers reach into history, but along different axes: `numout` reads
**another block** (any match, via `P`), `numprev` reads the **same block** one or
more matches back. Example 1 shows `numout` with an explicit lookback; example 2
combines the same-match `numout` default with `numprev`.

**Example 1 — `numout` with an explicit `P` (reading a previous match).**
The first block passes the raw value through; the second block subtracts the raw
value of the *previous* line via `numout(1, 1, 0)` — first block, one match back,
fallback 0. This is the line-to-line delta.

- **Find:** `(\d+)`
- **Replace:** `(?=num(1)) \(delta (?=num(1) - numout(1, 1, 0))\)`

| Input line | Block 1 `num(1)` | `numout(1, 1, 0)` (prev. raw) | Block 2 delta | Output |
|------------|------------------|-------------------------------|---------------|--------|
| `100`      | 100              | 0 (no previous)               | 100           | `100 (delta 100)` |
| `105`      | 105              | 100                           | 5             | `105 (delta 5)` |
| `103`      | 103              | 105                           | -2            | `103 (delta -2)` |
| `110`      | 110              | 103                           | 7             | `110 (delta 7)` |

The `1` in the middle of `numout(1, 1, 0)` is the lookback: one match back.
Without it, `numout(1)` would read the first block of the *same* match (the
default `P=0`) — here you explicitly want the previous line, so `P=1` is required.
The trailing `0` is the fallback for the first line, which has no predecessor.

**Example 2 — `numout` and `numprev` together (running total).**
The first block is the line subtotal again; the second block adds the subtotal of
*this* line (`numout(1)`, sideways) to the running total carried from the
*previous* line (`numprev()`, backwards in time).

- **Find:** `^(\d+),(\d+)$`
- **Replace:** `(?=num(1)*num(2)) running: (?=numout(1)+numprev())`

| Input line | Block 1 | `numout(1)` (this line) | `numprev()` (prev. total) | Block 2 |
|------------|---------|-------------------------|---------------------------|---------|
| `10,2`     | 20      | 20                      | 0 (no previous, `v=0`)    | **20**  |
| `5,3`      | 15      | 15                      | 20                        | **35**  |
| `4,4`      | 16      | 16                      | 35                        | **51**  |

The first match has no predecessor, so `numprev()` returns its `v=0` default and
the chain starts cleanly at 20 instead of propagating `NaN`. `numout(1)` always
points at this line's own first block; `numprev()` always points at this block's
own output one match back.

<br>

#### Skipped matches are not in history

A match where the formula called `skip()` is left untouched in the document **and** is not recorded in history. From a `numprev()` / `numout` perspective, skipped matches simply do not exist. This avoids surprising shifts in lookback indices when filtering rules are in play.

| Find    | Replace                                                  | Description                                                                       |
|---------|----------------------------------------------------------|-----------------------------------------------------------------------------------|
| `(\d+)` | `(?=num(1) < 10 ? skip() : num(1) + numprev())`          | Running total over values ≥ 10. Small values are skipped and don't contribute to the next match's `numprev()`. |

<br>

#### Compile-time errors

The analyzer runs once when the template is compiled and rejects literal arguments that cannot work:

| Pattern                                       | Error                                                                 |
|-----------------------------------------------|-----------------------------------------------------------------------|
| Literal `p < 0`                               | `"p must be non-negative in ..."` — applies to every history reader.  |
| Literal `p > 1024`                            | `"p exceeds hard cap (1024) in ..."` — hard upper bound on ring depth.|
| Literal `n < 0` in `num`/`txt` arity-2/3      | `"n must be non-negative in ..."` — note `num(-1)` (arity-1) is not a compile error; it yields `NaN` at runtime like any other missing capture. |

Errors driven by runtime values (a variable that happens to evaluate to a negative number, an out-of-range block index, etc.) fall back to `v` silently instead of aborting — consistent with the rest of ExprTk's defensive failure handling.

<br>

#### Buffer sizing

The ring depth is set automatically from the literal `p` values in the template, or `64` if any `p` is dynamic. The capture buffer is sized for the largest literal capture index, falling back to "size on first match" when the index is dynamic. There is no user-visible knob — the analyzer picks the right size from the template.

<br>

### Math Functions

ExprTk ships with a substantially richer numeric library than Lua's `math.*`. The most useful built-ins for replacement work:

#### Basic

| Function                | Description                                                |
|-------------------------|------------------------------------------------------------|
| `abs(x)`                | Absolute value.                                            |
| `sgn(x)`                | Sign: -1, 0, or 1.                                         |
| `floor(x)`, `ceil(x)`   | Round down / up.                                           |
| `round(x)`              | Round to nearest integer.                                  |
| `roundn(x, n)`          | Round to `n` decimal places.                               |
| `trunc(x)`              | Truncate toward zero.                                      |
| `frac(x)`               | Fractional part.                                           |
| `sqrt(x)`, `root(x, n)` | Square root, n-th root.                                    |
| `exp(x)`, `expm1(x)`    | `e^x`, `e^x - 1`.                                          |
| `log(x)`, `log2(x)`, `log10(x)`, `log1p(x)`, `logn(x, n)` | Natural log and variants.    |
| `pow(x, n)` or `x^n`    | Exponentiation.                                            |
| `mod(a, b)` or `a % b`  | Modulo.                                                    |
| `clamp(lo, x, hi)`      | Constrain `x` to the range `[lo, hi]`.                     |
| `inrange(lo, x, hi)`    | 1 if `lo <= x <= hi`, else 0.                              |
| `isnum(x)`              | 1 if `x` is a finite number, else 0. Generic — accepts a number (`isnum(num(1))`, `isnum(2*x)`) or a string (`isnum(txt(1))`, `isnum('42')`). |

#### Aggregates (variadic)

| Function                | Description                                                |
|-------------------------|------------------------------------------------------------|
| `min(a, b, ...)`        | Smallest argument. Any number of operands.                 |
| `max(a, b, ...)`        | Largest argument.                                          |
| `avg(a, b, ...)`        | Arithmetic mean.                                           |
| `sum(a, b, ...)`        | Sum.                                                       |
| `mul(a, b, ...)`        | Product.                                                   |

#### Trigonometry

`sin`, `cos`, `tan`, `asin`, `acos`, `atan`, `atan2(y, x)`, `sinh`, `cosh`, `tanh`, `asinh`, `acosh`, `atanh`, `cot`, `csc`, `sec`, `hypot(x, y)`, `deg2rad(x)`, `rad2deg(x)`.

#### Statistics

| Function   | Description                                                      |
|------------|------------------------------------------------------------------|
| `erf(x)`   | Error function.                                                  |
| `erfc(x)`  | Complementary error function.                                    |
| `ncdf(x)`  | Standard normal cumulative distribution (Z to percentile).       |

#### Constants

`pi`, `epsilon`, `inf`.

#### Random

| Function           | Description                                                                 |
|--------------------|-----------------------------------------------------------------------------|
| `rnd()`            | Uniform real in `[0, 1)`.                                                   |
| `rnd(hi)`          | Integer in `[1, hi]` inclusive. Degenerate input (`hi < 1`) returns `0`.    |
| `rnd(lo, hi)`      | Integer in `[lo, hi]` inclusive. Reversed arguments are tolerated.          |
| `rndnorm(mean, std)` | Gaussian (normal) random number. A non-positive `std` returns `mean`.    |
| `rndseed(n)`       | Reseed the generator for reproducible sequences. Returns `n`.               |

The generator is Mersenne Twister 64-bit (`std::mt19937_64`), seeded once at startup from system entropy via `std::seed_seq` with four random words for proper initial-state distribution. Not cryptographic. `rnd` and `rndnorm` share the one generator, so `rndseed` makes both reproducible.

Examples:

```
(?= rnd() )                  # 0.34782...
(?= rnd(6) )                 # 1..6 (dice roll)
(?= rnd(10, 99) )            # two-digit integer
(?= rndnorm(100, 15) )       # IQ-like Gaussian around 100
(?= rnd() < 0.3 ? 'A' : 'B') # ~30% A, ~70% B
(?= rndseed(42); rnd() )     # always the same draw for seed 42
```

<br>

### Control Flow

ExprTk has expression-level control flow. Everything returns a value; statements separated by `;` return the value of the last one.

| Form                                    | Meaning                                          |
|-----------------------------------------|--------------------------------------------------|
| `if (cond) a else b`                    | If/else expression. Last expression is the value.|
| `cond ? a : b`                          | Ternary operator. Same as the if-else above.     |
| `if (cond) { a; b; c }`                 | Block form, value is the last statement.         |
| `switch { case c1: v1; case c2: v2; default: v3 }` | Multi-way branch.                     |
| `for (var i := 1; i <= n; i += 1) { ... }` | For loop.                                     |
| `while (cond) { ... }`                  | While loop.                                      |
| `repeat ... until (cond)`               | Repeat loop, runs at least once.                 |

Loops stop after 10 million iterations per match, with a message, so a loop that never ends cannot freeze Notepad++.

Example — cap a captured value at 100:

```
(?=num(1) > 100 ? 100 : num(1))
```

Example — sum of 1 to the captured number (`5` becomes `15`):

```
(?=var s := 0; for (var i := 1; i <= num(1); i += 1) { s += i; }; s)
```

<br>

### String Output

An ExprTk expression normally produces a number, but it can also produce a string directly. Use string literals, string variables, captures via `txt(N)`, built-in conversion functions, slicing, concatenation, or conditionals:

```
(?='hello')                              -> hello
(?=fpath)                                -> /home/user/file.txt
(?=fpath + '.bak')                       -> /home/user/file.txt.bak
(?=fpath[6:10])                          -> user           (byte slice)
(?=txt(1) + '_done')                     -> match_done
(?=num2rom(num(1)))                      -> XIV            (built-in conversion)
(?=cnt > 5 ? 'big' : 'small')            -> big or small
```

Each `(?=...)` block produces one value. Compose larger output by placing blocks alongside literal text or backreferences in the replace template:

```
Find:    ^(Chapter )(\d+)(:.*)$
Replace: $1(?=num2rom(num(2)))$3        -> Chapter XIV: ...
```

> **String literals accept UTF-8.** Non-ASCII characters inside `'...'` (`'Größe'`, `'café'`, `'日本語'`) compile and round-trip byte-for-byte, so they can be used directly as needles, replacements, and comparison values. The codepoint-aware [String Pack](#string-pack) functions process them correctly; the byte-indexed `s[i:j]` slice and the `like`/`ilike` wildcards remain byte-level (see [Limitations](#limitations)).

<br>

### Operators

| Operator                                          | Meaning                                           |
|---------------------------------------------------|---------------------------------------------------|
| `+`, `-`, `*`, `/`, `%`, `^`                       | Arithmetic and exponentiation.                    |
| `==`, `!=`, `<`, `<=`, `>`, `>=`                   | Comparison.                                       |
| `and`, `or`, `not`, `xor`, `nand`, `nor`           | Logical operators (also `&` for `and`, `\|` for `or`). |
| `:=`                                              | Assignment to a local variable.                   |
| `+=`, `-=`, `*=`, `/=`, `%=`                      | Compound assignment.                              |
| `?:`                                              | Ternary.                                          |

<br>

### Skipping Matches

Calling `skip()` from within an expression tells the engine to leave this match unchanged. The expression's own value is ignored when skip is signaled. Useful as a numeric filter:

```
(?=num(1) < 100 ? skip() : num(1) * 2)
```

This doubles captured numbers ≥ 100 and leaves everything else untouched.

<br>

### Sequence Generator

`seq([start[, increment]])` returns the next value in an arithmetic sequence keyed off the match counter `CNT`. Both arguments are optional and default to `1`, so:

```
(?=seq())            -> 1, 2, 3, 4, ...        (default start=1, inc=1)
(?=seq(10))          -> 10, 11, 12, 13, ...    (start=10, inc defaults to 1)
(?=seq(0, 10))       -> 0, 10, 20, 30, ...     (custom start and step)
(?=seq(100, -10))    -> 100, 90, 80, 70, ...   (negative step counts down)
```

It is exactly equivalent to `start + (CNT - 1) * inc`, just shorter and clearer at the use site. Useful for numbering matches, generating IDs or any other arithmetic series across replacements.

```
Input:    apple
          banana
          cherry
Pattern:  ^(.+)$
Replace:  (?=seq(100, 10)). \1
Output:   100. apple
          110. banana
          120. cherry
```

<br>

### Base Conversions

Built-in functions for parsing hexadecimal, binary, octal, or Roman numerals back to a number, plus Roman output. The decimal-to-hex/bin/oct *output* direction is handled by the format spec `~ x` / `~ b` / `~ o` (see the Number formatting section), so there is no `num2hex`-style built-in.

| Function     | Returns | Example                              |
|--------------|---------|--------------------------------------|
| `num2rom(n)` | string  | `num2rom(2024)` → `"MMXXIV"`         |
| `hex2num(s)` | number  | `hex2num('ff')` → `255`              |
| `bin2num(s)` | number  | `bin2num('1010')` → `10`             |
| `oct2num(s)` | number  | `oct2num('777')` → `511`             |
| `rom2num(s)` | number  | `rom2num('MMXXIV')` → `2024`         |

**Output conventions:**
- Hex/bin/oct output via `~ x` / `~ b` / `~ o` is **bare lowercase** — no `0x` / `0b` / `0o` prefix. Compose prefixes as literal text: `0x(?=num(1) ~ x)`.
- Roman output is **uppercase canonical** form (subtractive pairs `IV`, `IX`, `XL`, etc.).
- For Roman, only the range 1..3999 is meaningful; out of range returns an empty string.

**Parser conventions:**
- `hex2num`, `bin2num`, `oct2num` accept input **case-insensitively**, with or without the matching prefix, and trim surrounding Unicode whitespace. Invalid characters for the target base yield `NaN`.
- `rom2num` is lenient: accepts both case and tolerates non-canonical forms like `"IIII"` for 4. Invalid characters yield `NaN`.
- Numeric overflow (values beyond double's safe-integer ceiling 2^53) yields `NaN` rather than silently losing precision.

**Examples:**

| Find                  | Replace                          | Description                  |
|-----------------------|----------------------------------|------------------------------|
| `(\d+)`               | `0x(?=num(1) ~ x)`               | Decimal → `0xff`             |
| `0x([0-9a-fA-F]+)`    | `(?=hex2num(txt(1)))`            | Hex literal → decimal        |
| `(\d+)`               | `(?=num2rom(num(1)))`            | Chapter `14` → `XIV`         |
| `([IVXLCDM]+)`        | `(?=rom2num(txt(1)))`            | Roman → decimal              |

<br>

### String Pack

String helpers for measuring, slicing, splitting, cleaning, and converting text. Lengths and positions count **UTF-8 codepoints** (not bytes), and indices are **1-based**.

| Function              | Returns | Example                                              |
|-----------------------|---------|------------------------------------------------------|
| `len(s)`              | number  | `len('Größe')` → `5`                                 |
| `find(s, needle)`     | number  | `find('hello world', 'world')` → `7` (0 if absent)   |
| `slice(s, start, n)`  | string  | `slice('hello', 2, 3)` → `"ell"`                     |
| `split(s, sep, i)`    | string  | `split('a,b,c', ',', 2)` → `"b"`                     |
| `trim(s)`             | string  | `trim('  abc  ')` → `"abc"`                           |
| `ltrim(s)`            | string  | `ltrim('  abc  ')` → `"abc  "`                        |
| `rtrim(s)`            | string  | `rtrim('  abc  ')` → `"  abc"`                        |
| `replace(s, from, to)`| string  | `replace('a.b.c', '.', '-')` → `"a-b-c"`             |
| `reptxt(s, n)`        | string  | `reptxt('ab', 3)` → `"ababab"`                       |
| `tonum(s)`            | number  | `tonum('3,14')` → `3.14` (`NaN` if not numeric)      |
| `totxt(n)`            | string  | `totxt(42)` → `"42"`                                 |
| `totxt(n, fmt)`       | string  | `totxt(255, 'x')` → `"ff"`                           |
| `chr2num(c)`          | number  | `chr2num('€')` → `8364`                              |
| `num2chr(n)`          | string  | `num2chr(8364)` → `"€"`                              |

**Conventions:**
- `find` returns `0` when the needle is absent; an empty needle returns `1`.
- `slice` clamps `n` to the available remainder; a `start` below 1 or past the end yields `""`.
- `split` returns `""` for an out-of-range field; consecutive or trailing separators produce empty fields; an empty separator returns `s` for `i==1`.
- `trim`/`ltrim`/`rtrim` strip ASCII and Unicode whitespace (NBSP, BOM, ideographic space, line/paragraph separators, and other Unicode whitespace codepoints).
- `replace` substitutes every occurrence; an empty `from` returns `s` unchanged.
- `reptxt` returns `""` for `n < 1`; very large output is capped to protect memory.
- `tonum` accepts both `.` and `,` as the decimal separator and is the value-returning counterpart of `isnum`.
- `totxt(n, fmt)` uses the same `fmt` grammar as the `~` format spec and always formats a number, so numeric specs and bare frames both apply (`totxt(42, '>5')` → `"   42"`). An invalid spec, an empty `fmt`, or an explicit text assertion (`t:...`) applied to a number all yield `""`. Note that `totxt(n, '')` is therefore not the same as `totxt(n)` — use the single-argument form for the default representation.
- Integer-based format specs (`d`, `x`, `o`, `b`, durations) require a value within the signed 64-bit range; magnitudes at or above 2^63, as well as non-finite values, yield `""`. Floating-point specs (`f`, `e`, `g`) have no such limit.
- `chr2num`/`num2chr` operate on full Unicode codepoints. `num2chr` returns `""` for negative values, surrogates, or values above U+10FFFF.

**Examples:**

| Find                  | Replace                              | Description                       |
|-----------------------|--------------------------------------|-----------------------------------|
| `(.+)`                | `(?=slice(txt(1), 1, 3))`            | First 3 codepoints                |
| `(\S+)@(\S+)`         | `(?=split(txt(2), '.', 1))`          | Domain's first label              |
| `^(.*)$`              | `(?=trim(txt(1)))`                   | Strip leading and trailing whitespace of each line |
| `(\d+)`               | `(?=totxt(num(1), '04d'))`           | Zero-pad to 4 digits              |

<br>

### CSV Column Access

When CSV mode is active, `numcol(N)` and `txtcol(N)` return the value of column N from the **physical line** containing the current match. Index is 1-based; `numcol(1)` is the first column. Both also accept a header name as a string (`numcol('price')`); on first use the document's first line is parsed as a header row and cached for the rest of the run.

| Function                       | Returns | Notes                                                                            |
|--------------------------------|---------|----------------------------------------------------------------------------------|
| `numcol(N)` / `numcol('name')` | number  | Same parsing as `num()` - `.`/`,` decimal separator, NaN on non-numeric content. |
| `txtcol(N)` / `txtcol('name')` | string  | Raw cell text.                                                                  |

**Requirements:**
- CSV mode must be active (the **CSV** scope radio button) and a delimiter configured.
- Indexing reads the raw row regardless of any column-selection filter the user set.
- The cell is returned verbatim - no quote stripping, matching the existing CSV column convention used by sort and column highlighting.

**Behavior at the edges:**
- Missing column (e.g. `numcol(99)` on a row with 5 columns): `NaN` for `numcol`, empty string for `txtcol`.
- Unknown header name: same.
- CSV mode off, no delimiter set, or no current match in progress: same.

**Example - lookup by name with arithmetic** (scope **CSV**, Cols `3`, Delim `;`):

```
Header:  product;price;qty
Row:     apple;1.50;10
Row:     banana;0.30;25
```

```
Find:    \d+$
Replace: $0 total=(?=numcol('price') * numcol('qty'))
```

```
product;price;qty
apple;1.50;10 total=15
banana;0.30;25 total=7.5
```

In the CSV scope each selected column is searched on its own, so Cols `3` limits the search to the `qty` cells; the header cell `qty` has no digits and stays unchanged. Inside the formula, `numcol('price')` reads the `price` column of whichever line the current match landed on.

<br>

### Library Loading via loadlib

Load user-defined functions from a `.elib` file with `loadlib(path)`. Functions become callable from any `(?=...)` block in the same Replace-All run, exactly like the built-ins.

**Purpose:** Reusable helpers (conversions, formatters, parsers) that would be tedious to inline. Functions can call each other and themselves (recursion). The library is re-read from disk on every Replace-All, so edits take effect on the next click — no Notepad++ restart.

**Init usage:** Place `(?=loadlib('path'))` in an init entry (empty Find). See [Preload Variables and Helpers](#preload-variables-and-helpers) for the workflow; the same idea applies — ExprTk's init rows preload library functions instead of variables.

| Find      | Replace                                          | Regex | Description |
|-----------|--------------------------------------------------|-------|-------------|
| *(empty)* | `(?=loadlib('C:/tmp/helpers.elib'))`                | No    | Load library from file (init row — no replacement). |
| `^(\d+)$` | `(?=padleft(txt(1), 5, '0'))`                    | Yes   | Use a string-returning library function. |
| `^(\d+)$` | `(?=double_it(num(1)))`                          | Yes   | Use a number-returning library function. |

**Path notes:** Single backslashes are interpreted as escape sequences inside ExprTk strings. Use forward slashes (`'C:/tmp/file.elib'`) or double backslashes (`'C:\\tmp\\file.elib'`).

<br>

#### File format

A `.elib` file is a sequence of `function NAME(PARAMS) ... end` blocks:

```
function NAME(PARAMS) [: RETURN] BODY end
```

- **PARAMS** is a comma-separated list of `name` or `name: TYPE`. `TYPE` is `T` (scalar, the default) or `S` (string), uppercase.
- **RETURN** is optional. Same letters — `T` (default) or `S`.

Examples covering all four parameter / return shapes:

```
function double_it(n)              // T -> T  (defaults, no annotation)
    return n * 2;
end

function tag(label: S) : S         // S -> S
    return '[' + label + ']';
end

function digit_count(s: S)         // S -> T
    return s[];                    /* string length */
end

function padleft(s: S, n, fill: S) : S   // S, T, S -> S
    var r := s;
    while (r[] < n) { r := fill + r; };
    return r;
end
```

**Calling library functions:** Used directly in `(?=...)` blocks just like built-ins — `(?=padleft(txt(1), 5, '0'))`, `(?=double_it(num(1)))`. The output type matches what the function returns.

**Cross-calls and recursion:** Functions in the same file can call each other and themselves. The loader compiles in two passes, so call order doesn't matter. Recursion that would run out of stack stops the run with a message instead of crashing Notepad++:

```
function isEven(n)
    if (n == 0) { return 1; };
    return isOdd(n - 1);
end

function isOdd(n)
    if (n == 0) { return 0; };
    return isEven(n - 1);
end
```

**Comments:** Both `/* ... */` and `// ...` work, anywhere in the file or inside function bodies.

**Errors:** Parser, name-collision and compile errors abort the load with a dialog that names the function and offset, and the run stops; no replacement is made. A library function cannot take the name of a built-in function or of a function that is already loaded. Loading the same library again in the same run does nothing.

<br>

#### Writing function bodies

Function bodies use a small statement language layered on top of ExprTk's expression syntax. The pieces below cover what's needed for almost any helper.

Bodies can call the other library functions and every built-in that does not depend on the current match: the [String Pack](#string-pack), `totxt`, `tonum`, `isnum`, `todate`, `now`, `today`, `rnd`, `rndseed`, `rndnorm`, `hex2num`, `bin2num`, `oct2num`, `num2rom`, `rom2num`. Match readers (`num`, `txt`, `numout`, `txtout`, `numprev`, `txtprev`, `numcol`, `txtcol`, `seq`, `skip`, `CNT` and the other variables) and `loadlib` are not available there; pass the values in as parameters.

| Construct | Form | Notes |
|---|---|---|
| Local variable | `var x := expr;` | Declares `x` and assigns. Re-declaring shadows in inner blocks. |
| Assignment | `x := expr;` | `:=` (colon-equals), not `=`. |
| Block | `{ s1; s2; ... }` | Statement separator is `;`. Trailing `;` before `}` is fine. |
| If / else | `if (cond) { ... } else { ... };` | Trailing `;` after the closing `}` is required when the if-form is a statement. |
| Else-if chain | `if (c1) { ... } else if (c2) { ... } else { ... };` | Standard. |
| Loops | `while (cond) { body; };`<br>`for (var i := 0; i < n; i += 1) { body; };` | Same trailing `;`. Loops stop after 10 million iterations per match, with a message. |
| Return scalar | `return expr;` | Body returns a number. |
| Return string | `return expr;` | Body must declare `: S` and the expression must produce a string. |

**String operations available in bodies:**

| Operation | Example | Notes |
|---|---|---|
| Length | `s[]` | Byte length of the string, as a number. Low-level; for codepoint length use `len(s)`. |
| Substring | `s[i:j]` | Bytes from index `i` (inclusive) to `j` (exclusive). 0-based. Low-level; for codepoint slicing use `slice(s, start, n)`. |
| Concatenation | `a + b` | `+` joins strings, same operator as numeric add. |
| Comparison | `s == 'X'`, `s != 'Y'` | `==`, `!=`, `<`, `<=`, `>`, `>=` — byte-wise comparison. |
| Literal | `'text'`, `''` for empty | UTF-8 accepted; multi-byte literals round-trip byte-for-byte. |

> **`s[]` and `s[i:j]` are byte-level operations.**
>
> They are the raw, low-level primitives: `s[]` returns the **byte count** and `s[i:j]` slices **bytes**, both 0-based. For an `ä` (UTF-8 = two bytes `\xC3\xA4`):
> - `s[]` on `ä` is `2`, not `1`
> - `s[0:1]` on a value starting with `ä` returns one half of the encoding — invalid UTF-8 — and displays as `?` or a replacement glyph
>
> **Prefer the String Pack for text.** The codepoint-aware functions `len`, `find`, `slice`, `split`, `trim`, `replace`, `reptxt`, `chr2num`, and `num2chr` (see [String Pack](#string-pack)) count and slice by **codepoint**, are **1-based**, and handle multi-byte content correctly — `slice('Größe', 2, 3)` returns `röß`, where `s[1:4]` would cut the encoding apart. Reach for `s[]` / `s[i:j]` only when you specifically want byte-level work on ASCII data.
>
> **Note on literals.** Non-ASCII literals such as `'ä'` are accepted (`find(txt(1), 'ä')` works), and captures arrive as UTF-8 bytes that pass through the String Pack unchanged. Both compile to the same byte sequence, so a literal needle and a captured one compare equal byte-for-byte.

**A minimal complete example.** Strip leading zeros from a captured number string:

```
function strip_zeros(s: S) : S
    var i := 0;
    while (i < s[] - 1 and s[i:i+1] == '0') { i := i + 1; };
    return s[i:s[]];
end
```

Used in a replace rule:

| Find | Replace | Regex | Description |
|---|---|---|---|
| *(empty)* | `(?=loadlib('C:/tmp/helpers.elib'))` | No | Load library. |
| `\b0*(\d+)\b` | `(?=strip_zeros(txt(1)))` | Yes | `00042` becomes `42`. |

<br>

#### Complete example: ID-tag generator

Spec: wrap each captured number in a fixed-width zero-padded ID tag like `[ID-00042]`. Demonstrates a library function that takes both a number and a width, returns a string, and composes with literals at the call site.

`C:/tmp/idtag.elib`:

```
function padleft(s: S, n, fill: S) : S
    var r := s;
    while (r[] < n) { r := fill + r; };
    return r;
end

function id_tag(n, width) : S
    return '[ID-' + padleft(totxt(n), width, '0') + ']';
end
```

Replace-All rules:

| Find | Replace | Regex | Description |
|---|---|---|---|
| *(empty)* | `(?=loadlib('C:/tmp/idtag.elib'))` | No | Load library. |
| `\b(\d+)\b` | `(?=id_tag(num(1), 5))` | Yes | Each number becomes `[ID-NNNNN]`. |

For built-in formatting needs (zero padding, fixed width, hex, etc.) consider the [format spec](#output-formatting) with `~`: `(?=num(1) ~ 05)` produces the same zero-padded number without a library function. The example above is shown to illustrate the library mechanics — for simple numeric formatting the spec is more direct.

<br>

### Output Formatting

By default an ExprTk expression renders numbers with up to 15 significant digits, so binary rounding noise stays out (`42*0.9` gives `37.8`, not `37.800000000000004`), and whole numbers exactly, without exponent below 2^53 (`100000`, not `1e+05`; beyond that `1e+20`). Text is inserted as it is. Match history keeps the full value, so later reads compute exactly; `~ .17g` shows all digits. For controlled output — padding, alignment, precision, fixed decimals, hex, time durations, dates — append a **format spec** to the expression with `~`:

```
(?= formula ~ spec )
```

The `~` separator splits the block into the formula (left) and the spec (right). Whitespace around `~` is optional. The spec is validated when the rule is compiled, so an invalid spec surfaces immediately as a compile-time error rather than producing garbage at runtime.

#### The mental model: frame + type

Every spec is a **universal frame** wrapped around a **type-specific body**:

```
[ [fill] align ] [width]   [marker:]   <type-specific tail>
```

The **frame** — `fill`, `align`, `width` — pads the finished value and works the **same way for every kind** (number, text, duration, date). Alignment is `<` left, `>` right, `^` center; `fill` is any single character placed before the align char; `width` is the minimum field width. The frame's default alignment depends on the kind: numbers align right, everything else aligns left.

The **type-specific tail** is what differs: decimals and a type letter for numbers, a truncation length for text, a mode for durations, a strftime pattern for dates.

You usually don't need a marker, but it helps to see the full picture first. Conceptually **every spec has a type marker** — `n:` number, `t:` text, `ts:` (and `tm:`/`th:`/`td:`) duration, `d:` date. The marked ("long") form spells the type out, which makes it the easier form to read when learning. The "short" form simply drops the marker:

| Kind     | Long (explicit marker)            | Short (marker dropped)   | Result        |
|----------|-----------------------------------|--------------------------|---------------|
| numeric  | `(?= num(1) ~ n:.2f )`            | `(?= num(1) ~ .2f )`     | `3.14`        |
| text     | `(?= txt(1) ~ t:.3 )`             | `(?= txt(1) ~ .3 )`      | `Ber` (from `Bericht`) |
| duration | `(?= num(1) ~ ts:hms )`           | *(no short form)*        | `1:02:05`     |
| date     | `(?= now() ~ d:%Y-%m-%d )`        | *(no short form)*        | `2026-05-21`  |

The two forms are **exactly equivalent** for numbers and text — same output, the marker only states the type explicitly. You may drop `n:` and `t:` because the value's own type already implies them: a number-returning formula takes the numeric path, a string-returning formula the text path. You may **not** drop `d:` or `ts:`, because all three (date, duration, plain number) arrive as a `double` and the marker is the only thing that says which you meant.

So: short is the practical everyday form; long is the same thing spelled out, useful as a learning aid or when you want the rule to assert its type. The per-type sections below call this short, marker-less form the **bare** spec. **When a marker is present it always sits between the frame and the body** — the frame leads, the marker follows, then the body: `>12 d:%Y`, `<8 n:.2f`, `>8 t:.3`. A marker before the frame (`n:<8.2f`) is not valid.

<br>

#### Numeric

Grammar: `[ [fill]align ] [n:] [+] [0] [width] [.prec | .min-max] [type]`

The optional `n:` marker sits after the frame's fill/align and before the numeric body. The `width` is normally part of the body; with a frame in front of a marker it may instead sit in the frame (`>8 n:.2f`), but never in both places at once. The marker is purely an optional type assertion and never changes the output — see [Type markers](#type-markers-n-and-t) for when it is useful.

| Part      | Meaning                                                                                          |
|-----------|--------------------------------------------------------------------------------------------------|
| `fill`+`align` | Optional frame. `<` left, `>` right, `^` center; an optional fill char (any single character) goes directly before the align char. Without an align, numbers default to right alignment. |
| `+`       | Always show the sign (`+3.14`, `-3.14`).                                                         |
| `0`       | Zero-pad to `width` instead of space-padding. Sign-aware (`-03.14`).                             |
| `width`   | Minimum total field width.                                                                       |
| `.prec`   | Number of decimal digits (for `f`/`e`); significant digits for the default type and `g`.         |
| `.min-max`| Range form: at least `min`, at most `max` decimals. Trailing zeros beyond `min` are stripped.    |
| `type`    | One letter choosing the representation (see the table below). Omit for the default output.        |

The `type` letter picks how the number is rendered:

| Type | Meaning                                   | Example      | Output      |
|------|-------------------------------------------|--------------|-------------|
| `f`  | Fixed-point (decimal places)              | `.2f` of `3.14159` | `3.14`  |
| `e`  | Scientific notation                       | `.2e` of `31415.9` | `3.14e+04` |
| `g`  | Significant digits, scientific when large | `.3g` of `123456`  | `1.23e+05` |
| `x`  | Hexadecimal                               | `x` of `255`       | `ff`    |
| `b`  | Binary                                    | `b` of `5`         | `101`   |
| `o`  | Octal                                     | `o` of `64`        | `100`   |
| `d`  | Integer (truncates toward zero)           | `d` of `3.7`       | `3`     |

The three float types (`f`, `e`, `g`) accept precision; `f` defaults to 6 decimals when none is given (`f` of `3.14159` → `3.141590`). The four integer types (`x`, `b`, `o`, `d`) reject precision since there is no fractional part. Hex, binary, and octal also reject `+`: they format as unsigned bit patterns, so a negative number shows its 64-bit two's-complement form (`x` of `-1` → `ffffffffffffffff`). Signed base-10 (`d`) accepts `+` normally.

**Alignment and zero-pad are mutually exclusive.** The `0` flag zero-fills sign-aware to `width`; an explicit align (`<>^`) space-fills (or fills with your fill char) around the finished number. Asking for both — e.g. `>05d` — is a compile-time error; pick one. (`05d` zero-pads, `>5d` right-aligns with spaces.)

| Spec      | Value      | Output       | Note                                  |
|-----------|------------|--------------|---------------------------------------|
| `05.2f`   | `3.14159`  | `03.14`      | zero-pad to width 5                   |
| `+8.2f`   | `3.14`     | `   +3.14`   | forced sign, space-pad to 8           |
| `<8.2f`   | `3.14159`  | `3.14    `   | left-align (frame)                    |
| `>8.2f`   | `3.14159`  | `    3.14`   | right-align (frame)                   |
| `^8.2f`   | `3.14159`  | `  3.14  `   | center (frame)                        |
| `*>8.2f`  | `3.14159`  | `****3.14`   | fill `*`, right                       |
| `.2-5f`   | `3.1`      | `3.10`       | range precision, min 2 decimals       |
| `.2-5f`   | `3.14159`  | `3.14159`    | range precision, up to 5              |
| `.2e`     | `31415.9`  | `3.14e+04`   | scientific notation                   |
| `.3g`     | `123456`   | `1.23e+05`   | 3 significant digits (`g`)            |
| `08x`     | `255`      | `000000ff`   | hex, zero-pad                         |
| `8b`      | `5`        | `     101`   | binary, space-pad                     |
| `05o`     | `64`       | `00100`      | octal, zero-pad                       |
| `+`       | `3.14`     | `+3.14`      | forced sign only                      |
| `d`       | `3.7`      | `3`          | truncates toward zero                 |
| `+05d`    | `-42`      | `-0042`      | sign-aware zero-pad                   |
| `>05d`    | `42`       | *error*      | align + zero-pad conflict             |

The numeric output is locale-independent: the decimal separator is always `.`, regardless of the system locale. This keeps CSV pipelines reproducible across machines. The `d` type truncates fractional input toward zero (`3.7` → `3`, `-3.7` → `-3`); for rounding use `round(num(1)) ~ d`.

The optional `n:` marker (see [Type markers](#type-markers-n-and-t)) makes "this is a number" explicit. It never changes the output, so the long and short forms are interchangeable:

| Long (with `n:`) | Short (bare) | Value     | Output     |
|------------------|--------------|-----------|------------|
| `n:.2f`          | `.2f`        | `3.14159` | `3.14`     |
| `<8 n:.2f`       | `<8.2f`      | `3.14159` | `3.14    ` |
| `n:+06.1f`       | `+06.1f`     | `42`      | `+042.0`   |

##### Default type with precision behaves like `g`

Without a type letter and without precision, the number renders like the default output (`3.14`, `42`, `37.8`). **Add a precision and the default type behaves like `g`** — `.N` means *significant digits*, switching to scientific notation when the magnitude warrants it. This matches Python and Rust, where the no-type float format is defined as "the same as `g`".

| Spec   | Value       | Output      | Why                              |
|--------|-------------|-------------|----------------------------------|
| `.3`   | `3.14159`   | `3.14`      | 3 significant digits             |
| `.3`   | `1234.5678` | `1.23e+03`  | `g` switches to scientific       |
| `.3`   | `3.0`       | `3`         | `g` trims trailing zeros         |

For fixed decimal places regardless of magnitude, use `f` explicitly: `.3f` on `3.0` → `3.000`.

<br>

#### Text

Grammar: `[ [fill]align ] [t:] [width] [.maxlen]`

The optional `t:` marker sits after the frame's fill/align and before the body. As with numbers, `width` is normally in the body; with a frame in front of a marker it may sit in the frame (`>8 t:.3`), but never in both.

Pads, aligns, and optionally truncates a string-returning formula. Length semantics operate on **UTF-8 codepoints**, so multi-byte characters like `ä` count as one.

| Part      | Meaning                                                                                          |
|-----------|--------------------------------------------------------------------------------------------------|
| `fill`    | Optional single padding character. Must be followed by an align char to disambiguate from width. Defaults to space. |
| `align`   | `<` left, `>` right, `^` center. Optional. Text defaults to `<` (left).                          |
| `width`   | Minimum codepoint length; pads with `fill` to reach this width.                                  |
| `.maxlen` | Maximum codepoint length; truncates at a codepoint boundary if exceeded.                          |

**No marker is required.** A bare frame spec on a string-returning formula (e.g. `txt(1)`, `num2rom(...)`, `'literal'`, or any ExprTk string concatenation) is treated as text — the value being a string is enough. The optional `t:` marker (see [Type markers](#type-markers-n-and-t)) asserts "this is a string" but changes nothing about the output.

The `.maxlen` part is the truncation control: if the string is longer than `maxlen` codepoints, it is cut to that length (at a codepoint boundary) **before** any padding is applied. This is the same `.N` syntax the numeric specs use for precision — on a string it means "cut to N characters", on a number it means "N decimal/significant digits". The value's type decides which; that is why one spec like `>8.3` does the right thing on either (see the contrast table below).

| Spec      | Input          | Output                | Note                          |
|-----------|----------------|-----------------------|-------------------------------|
| `<15`     | `"foo"`        | `"foo            "`   | left (text default)           |
| `>15`     | `"foo"`        | `"            foo"`   | right                         |
| `^15`     | `"foo"`        | `"      foo      "`   | center                        |
| `.5`      | `"hello world"`| `"hello"`             | truncate to 5, no padding     |
| `>8.3`    | `"hello"`      | `"     hel"`          | truncate to 3, then right-pad to 8 |
| `*<15`    | `"foo"`        | `"foo************"`   | fill `*`, left                |
| `.<15`    | `"Ch1"`        | `"Ch1............"`   | fill `.`, left                |
| `0>5`     | `"42"`         | `"00042"`             | fill `0`, right               |
| `<10`     | `"Größe"`      | `"Größe     "`        | 5 codepoints                  |
| `.3`      | `"Größe"`      | `"Grö"`               | cut at codepoint boundary     |

If both fill and align use the same character (`<<10` → fill `<`, align `<`), the lookahead still resolves cleanly: a fill character is only consumed when an align char follows it.

The optional `t:` marker (see [Type markers](#type-markers-n-and-t)) makes "this is text" explicit. Like `n:`, it never changes the output — long and short are interchangeable:

| Long (with `t:`) | Short (bare) | Input         | Output      |
|------------------|--------------|---------------|-------------|
| `t:.3`           | `.3`         | `"Bericht"`   | `Ber`       |
| `>8 t:.3`        | `>8.3`       | `"Bericht"`   | `     Ber`  |
| `t:10`           | `10`         | `"foo"`       | `foo       `|

**`.N` is the same syntax on numbers and strings — only its meaning follows the value type.** This is what lets you write one spec and let the value decide, so a marker is usually unnecessary:

| Spec     | On a number (`3.14159`)           | On a string (`"hello"`)              |
|----------|-----------------------------------|--------------------------------------|
| `.3`     | `3.14` — 3 significant digits     | `hel` — cut to 3 codepoints          |
| `>8.3`   | `    3.14` — precision, then pad  | `     hel` — truncate, then pad       |

The engine routes a number-returning formula through the numeric path and a string-returning formula through the text path automatically, so the same written spec adapts to whichever it gets.

<br>

##### Type markers `n:` and `t:`

The `n:` and `t:` markers are shown alongside the bare forms above — they never change the output, so on the matching value type they are purely cosmetic. Their only job is to **assert the expected type**, so a mismatch fails loudly at compile time instead of being silently reinterpreted. Reach for them when you want a rule to reject the wrong input type, or for visual symmetry with the `d:` / `ts:` markers.

| Block                  | Value   | Result                          |
|------------------------|---------|---------------------------------|
| `(?= num(1) ~ >5 t: )` | `42`    | *error* — `t:` wants a string   |
| `(?= num(1) ~ n:5.2f )`| `42`    | `42.00` — matches, formats      |
| `(?= txt(1) ~ n:5.2f )`| `"ab"`  | *error* — `n:5.2f` wants a number |

**One asymmetry worth knowing.** A `t:` spec is always a real text assertion. An `n:` spec only asserts "number" when the spec carries a trait that is *exclusively* numeric — a type letter (`f`/`e`/`g`/`x`/`b`/`o`/`d`), a sign (`+`), zero-pad (`0`), or a range precision (`.min-max`). If the spec after `n:` is only a frame (`>6 n:`) or carries just a plain `.N` precision (`n:.3`) — which is polymorphic, not exclusively numeric — the marker is cosmetic and the spec stays type-neutral: on a string it still formats as text (`n:.3` on `"hello"` → `"hel"`, truncation). So `n:5.2f` on a string is an error, but `>6 n:` and `n:.3` on a string are not. For a hard "numbers only" guarantee, give the spec an exclusively numeric trait, not just a frame or a plain `.N`.

<br>

#### Duration

Grammar: `[ [fill]align ] t<unit>:<mode>`

Treats the value as a duration measured in `unit` and renders it as a clock-like string. An optional frame may precede the marker (see [Frame before a marker](#frame-before-a-marker)).

| Unit  | Meaning  |
|-------|----------|
| `ts`  | seconds  |
| `tm`  | minutes  |
| `th`  | hours    |
| `td`  | days     |

| Mode    | Output shape   | Example (for 3725 seconds)        |
|---------|----------------|-----------------------------------|
| `ms`    | `M:SS`         | `62:05`                           |
| `hm`    | `H:MM`         | `1:02`                            |
| `hms`   | `H:MM:SS`      | `1:02:05`                         |
| `dh`    | `D HH`         | (`th:dh` on 25h → `1 01`)         |
| `dhm`   | `D HH:MM`      | (`td:dhm` on 1.5d → `1 12:00`)    |
| `dhms`  | `D HH:MM:SS`   | (`td:dhms` on 1.5d → `1 12:00:00`)|

The mode is **mandatory** — `ts:` alone is not enough, you must pick a mode. Fractional input is truncated (toward zero) before splitting into components. Negative durations carry a leading `-`. The `t` marker is shared with **text** (`t:`): the parser looks at the second character — `:` takes the text path, a unit letter (`s`/`m`/`h`/`d`) takes the duration path, so `t:` (text) and `ts:hms` (duration) cannot be confused.

| Spec          | Value  | Output         |
|---------------|--------|----------------|
| `ts:hms`      | `3725` | `1:02:05`      |
| `>12 ts:hms`  | `3725` | `     1:02:05` |
| `^12 ts:hms`  | `3725` | `  1:02:05   ` |

<br>

#### Date

Grammar:

- `[ [fill]align ] d:strftime_pattern`      — **local time** (the everyday form)
- `[ [fill]align ] d:utc:strftime_pattern`  — **UTC** (opt-in)

Treats the value as a Unix timestamp (seconds since 1970-01-01 UTC) and formats it through `strftime`. A bare `d:` is all you need — it renders in the machine's local time zone. The `utc:` keyword is **optional** and only switches the output to UTC; it is not required for `d:` to work. Only the exact prefix `utc:` is the marker, so a pattern that itself contains colons (e.g. `%H:%M:%S`) is read correctly. An optional frame may precede the marker (see [Frame before a marker](#frame-before-a-marker)).

The pattern takes the strftime specifiers of the Windows C runtime; any other is reported as an error. Literal text between specifiers is passed through verbatim. Common specifiers:

| Specifier   | Meaning                                                    |
|-------------|------------------------------------------------------------|
| `%Y` `%y`   | 4-digit year / 2-digit year                                |
| `%m` `%d`   | Month (01..12) / day of month (01..31)                     |
| `%H` `%I`   | Hour 24h (00..23) / hour 12h (01..12)                      |
| `%M` `%S`   | Minute (00..59) / second (00..60)                          |
| `%A` `%a`   | Full weekday name / abbreviated (`Monday` / `Mon`)         |
| `%B` `%b`   | Full month name / abbreviated (`January` / `Jan`)          |
| `%j`        | Day of year (001..366)                                     |
| `%V`        | ISO 8601 week number (01..53)                              |
| `%U` `%W`   | Week number, Sunday-start / Monday-start                   |
| `%F`        | Shortcut for `%Y-%m-%d`                                    |
| `%T`        | Shortcut for `%H:%M:%S`                                    |
| `%R`        | Shortcut for `%H:%M`                                       |
| `%D`        | Shortcut for `%m/%d/%y`                                    |
| `%c` `%x` `%X` | Locale-aware date+time / date / time                    |
| `%p`        | `AM` / `PM` (locale-dependent)                             |
| `%z` `%Z`   | Timezone offset (`+0200`) / name (`CEST`)                  |
| `%%`        | Literal `%`                                                |

Weekday and month names (`%A`, `%B`) follow the user's system locale and are emitted as proper Unicode, so localized names with accents (e.g. German "März", "Mittwoch") render correctly. The full list of `strftime` specifiers is platform-defined; literal non-ASCII text in the pattern passes through unchanged.

**Local vs. UTC.** The same timestamp formatted both ways differs by your UTC offset. `d:` is the normal, local form; add `utc:` only when you specifically want UTC:

| Spec                       | Timestamp     | Output                                |
|----------------------------|---------------|---------------------------------------|
| `d:%Y-%m-%d %H:%M:%S`      | `1700000000`  | `2023-11-14 23:13:20` (local, CET)    |
| `d:utc:%Y-%m-%d %H:%M:%S`  | `1700000000`  | `2023-11-14 22:13:20` (UTC)           |

The examples below use `utc:` only so the output is reproducible here regardless of your time zone — drop it for local time.

| Spec                          | Timestamp     | Output                             |
|-------------------------------|---------------|------------------------------------|
| `d:utc:%Y-%m-%d`              | `1700000000`  | `2023-11-14`                       |
| `>15 d:utc:%Y-%m-%d`          | `1700000000`  | `     2023-11-14`                  |
| `d:utc:%Y-%m-%dT%H:%M:%SZ`    | `1700000000`  | `2023-11-14T22:13:20Z`             |
| `d:utc:%d.%m.%Y`              | `1700000000`  | `14.11.2023`                       |
| `d:utc:%A`                    | `0`           | `Thursday` / `Donnerstag` (locale)  |
| `d:utc:Year %Y, week %V`      | `1700000000`  | `Year 2023, week 46`               |

**Range:** timestamps must be ≥ 0 (years 1970 onwards). Negative values produce empty output. Subseconds are truncated (`1700000000.7` is treated as `1700000000`).

**Tilde in date patterns:** `~` is the spec separator and therefore cannot appear inside the strftime pattern — use any other literal between specifiers (`-`, `/`, `:`, space, etc.). Standard date/time separators are unaffected.

<br>

##### Frame before a marker

The rule is uniform across every marker: the frame (fill/align/width) leads, then the marker (`n:`, `t:`, `d:`, `ts:`/`tm:`/`th:`/`td:`), then the body. One optional space is allowed between the frame and the marker, so `>12 d:%Y` and `>12d:%Y` are identical. A marker placed before the frame (`n:<8.2f`, `t:>8.3`) is rejected — the frame always comes first. A marker with no frame at all (`n:5.2f`, `d:%Y`) is fine; there is simply nothing to lead.

| Spec               | Value         | Output            |
|--------------------|---------------|-------------------|
| `>12 ts:hms`       | `3725`        | `     1:02:05`    |
| `>12ts:hms`        | `3725`        | `     1:02:05`    |
| `^15 d:utc:%Y-%m-%d`  | `1700000000`  | `  2023-11-14   ` |
| `<8 n:.2f`         | `3.14159`     | `3.14    `        |
| `>8 t:.3`          | `"hello"`     | `     hel`        |

<br>

#### Errors and edge cases

- **Invalid spec at compile time** — `(?=hit ~ 99q)` produces `Invalid format spec "99q": Unknown numeric type letter; expected f/e/g/x/b/o/d`. The rule fails to compile; no replacements run.
- **Alignment + zero-pad** — combining an explicit align with the `0` flag (e.g. `>05d`, or `>8 n:05` where the align comes from the frame) is rejected at compile time; the two fills conflict. Use one or the other.
- **Marker before the frame** — `n:<8.2f` or `t:>8.3` is rejected: the frame must lead, so write `<8 n:.2f` / `>8 t:.3`. A bare body marker with no frame (`n:5.2f`, `t:.5`) is fine.
- **Width given twice** — stating a width in both the frame and the body (`>8 n:5.2f`) is rejected; put it in one place.
- **Type assertion mismatch** — a marker that contradicts the value type is rejected at compile time:
  - `t:` on a numeric-returning formula → error (text spec wants a string).
  - A spec with an exclusively numeric trait (`5.2f`, `08x`, `d:`, `ts:`) on a string-returning formula → error.
  - A **bare frame** (`>8`, `^10`, `.5`) carries no type assertion and applies to either type — never a mismatch.
- **NaN / Inf** — when the formula produces `NaN` (e.g. parsing a non-numeric capture) or `Inf` (e.g. division by zero), the spec is not applied; the recoverable-error dialog appears, leaving the original match untouched if skipped.
- **`~` inside the formula** — the splitter takes the **last** `~` outside string quotes. ExprTk string literals (`'a~b'`) are quote-aware, so a `~` inside them does not split:

  ```
  (?= 'note ~ check' + txt(1) ~ >20 )
  ```

  The `~` inside the single-quoted literal is part of the formula; the final `~` is the spec separator.

<br>

### Date Handling

ExprTk provides three date-related functions:

```
now()              ->  Unix timestamp (current time, with subsecond fraction)
today()            ->  Unix timestamp at local midnight today
todate(text, fmt)  ->  Unix timestamp (parses a date string)
```

All three return seconds since 1970-01-01 UTC as `double`. They pair directly with `d:fmt` for output.

`now()` reads the current system clock on every call (it's live, not cached per replace-all). To freeze it for a multi-step expression, assign it once: `var t := now(); ...`.

`today()` is the timestamp of **00:00:00 in the local time zone today** — useful for "seconds since midnight" patterns or comparing dates without time-of-day.

Examples:

```
(?= now() ~ d:%Y-%m-%d %H:%M:%S )      # current local timestamp
(?= today() ~ d:%Y-%m-%d )             # today's date only
(?= (now() - today()) / 3600 )          # hours since midnight (e.g. 14.67)
(?= floor((now() - todate(txt(1), '%Y-%m-%d')) / 86400) )  # days since a date
```

For `todate` specifically, the inverse of the `d:fmt` output spec:

```
todate(text, fmt)  ->  Unix timestamp
```

Parses `text` against the strftime-style `fmt` pattern and returns the resulting time as seconds since 1970-01-01 UTC. As with `d:fmt`:

- without `utc:` keyword → input is interpreted as **local time**
- with `utc:` keyword → input is interpreted as **UTC**

A month or day missing from the format defaults to the first (`todate('05/2023', '%m/%Y')` is May 1), missing time fields to midnight. On parse failure (malformed input, out-of-range fields such as `2023-02-30`, format mismatch) the function returns `NaN`, which flows through the standard recoverable-error dialog — the match stays untouched on Skip.

<br>

#### Format specifiers for parsing (todate)

`todate` accepts a deliberately small subset of strftime — everything you need for the common date formats, nothing locale-dependent:

| Specifier | Meaning                                                |
|-----------|--------------------------------------------------------|
| `%Y`      | 4-digit year                                           |
| `%y`      | 2-digit year (00..68 → 2000..2068, 69..99 → 1969..1999)|
| `%m`      | Month (01..12)                                         |
| `%d`      | Day of month (01..31)                                  |
| `%H`      | Hour (00..23)                                          |
| `%I`      | Hour (01..12), needs `%p`                              |
| `%M`      | Minute (00..59)                                        |
| `%S`      | Second (00..60, leap second allowed)                   |
| `%p`      | `AM` or `PM` (case-insensitive)                        |
| `%F`      | Shortcut for `%Y-%m-%d`                                |
| `%T`      | Shortcut for `%H:%M:%S`                                |
| `%%`      | Literal `%`                                            |

Whitespace in the format matches **zero or more** whitespace characters in the input. Literal characters must match exactly. Trailing characters in the input beyond what the format consumes are tolerated.

<br>

#### Quoting the format string in ExprTk

**Use single quotes** for `todate`'s format string. ExprTk strings are always single-quoted; a double-quoted string is a token error:

| Form                                       | Status              |
|--------------------------------------------|---------------------|
| `todate(txt(0), '%Y-%m-%d')`            | ✓ works             |
| `todate(txt(0), 'utc:%Y-%m-%d')`        | ✓ works (UTC)       |
| `todate(txt(0), "%Y-%m-%d")`            | ✗ token error       |

The `d:fmt` output spec is not affected — the pattern follows after the `d:` marker and is consumed by the FormatSpec parser, not by the ExprTk lexer.

<br>

#### Time-zone consistency in round-trips

Mixing local and UTC across `todate` and `d:fmt` produces an offset of one time zone. For predictable round-trips, use the **same** UTC/local choice on both sides:

| Form                                                          | Status              |
|---------------------------------------------------------------|---------------------|
| `(?= todate(txt(0), 'utc:%Y-%m-%d') ~ d:utc:%Y-%m-%d )`             | ✓ pure UTC          |
| `(?= todate(txt(0), '%Y-%m-%d') ~ d:%Y-%m-%d )`               | ✓ pure local        |
| `(?= todate(txt(0), '%Y-%m-%d') ~ d:utc:%Y-%m-%d )`              | ⚠ offset by local TZ|

The third form is occasionally what you want (e.g. converting a wall-clock log time to a UTC timestamp for storage), but it should be a conscious choice.

<br>

#### Date arithmetic

Once a date is a Unix timestamp it's just a number, so all of ExprTk's math applies. A few patterns that come up often:

| Goal              | Snippet                                                                       |
|-------------------|-------------------------------------------------------------------------------|
| Add one day       | `todate(txt(0), 'utc:%Y-%m-%d') + 86400`                                      |
| Add one week      | `todate(txt(0), 'utc:%Y-%m-%d') + 7 * 86400`                                  |
| Add one hour      | `todate(txt(0), 'utc:%Y-%m-%dT%H:%M:%S') + 3600`                              |
| Difference (days) | `(todate(txt(2), 'utc:%F') - todate(txt(1), 'utc:%F')) / 86400`               |

There is no built-in "add one month" — months have variable length, so adding `30 * 86400` is the usual approximation. For exact month arithmetic, switch to the Lua engine which exposes the full `os.date` / `os.time` table API.

<br>

### More Examples

The examples below are drawn from typical text-processing tasks. Each row in the table is a **single rule** — copy the Find and Replace columns straight into MultiReplace, set the engine to ExprTk, enable Formula Support and Regex.

#### Numeric transformation

| Find          | Replace                                  | Description                                        |
|---------------|------------------------------------------|----------------------------------------------------|
| `(\d+\.?\d*)` | `(?=roundn(num(1), 2))`                  | Round all numbers to 2 decimal places.             |
| `(-?\d+\.?\d*)` | `(?=clamp(0, num(1), 100))`            | Clamp every value to the range `[0..100]`.         |
| `(-?\d+\.?\d*)` | `(?=abs(num(1)))`                      | Take the absolute value of every number.           |
| `(\d+\.?\d*)` | `(?=num(1) * 2.54)`                      | Convert inches to centimeters (×2.54).             |
| `(\d+\.?\d*)` | `(?=(num(1) - 32) * 5/9)`                | Convert °F to °C.                                  |

#### Conditional / filtering

| Find          | Replace                                                       | Description                                                                |
|---------------|---------------------------------------------------------------|----------------------------------------------------------------------------|
| `(\d+)`       | `(?=num(1) < 100 ? skip() : num(1))`                          | Keep only numbers ≥ 100; smaller ones stay untouched (skipped, not zeroed).|
| `(\d+\.?\d*)` | `(?=inrange(0, num(1), 1) ? num(1) : skip())`                 | Keep only values in `[0..1]`, skip the rest.                               |
| `(\d+\.?\d*)` | `(?=num(1) > avg(0, 100, 200) ? num(1) : skip())`             | Skip below-average values (here against a fixed reference average).        |
| `(\S+)`       | `(?=isnum(txt(1)) ? num(1) * 2 : skip())`                     | Double numeric captures, leave non-numeric ones untouched.                 |

#### Mixed expressions in one rule

| Find                  | Replace                                                         | Description                                                          |
|-----------------------|-----------------------------------------------------------------|----------------------------------------------------------------------|
| `(\d+),(\d+)`         | `total=(?=num(1)+num(2)) avg=(?=avg(num(1),num(2)))`            | Two independent expressions in one replace, each in its own `(?=)`.  |
| `(\d+\.?\d*)`         | `(?=num(1)) cm = (?=num(1)/2.54) inches`                        | Output original and converted value side-by-side.                    |
| `(\d+\.?\d*),(\d+\.?\d*)` | `distance=(?=hypot(num(1), num(2)))`                        | Euclidean distance from two coordinate values.                       |

#### Statistics

| Find          | Replace                                       | Description                                                              |
|---------------|-----------------------------------------------|--------------------------------------------------------------------------|
| `(-?\d+\.?\d*)` | `(?=ncdf(num(1)))`                          | Z-score to percentile via the standard normal CDF (e.g. `1.96` → `0.975`).|
| `(-?\d+\.?\d*)` | `(?=erf(num(1)))`                           | Error function — handy for diffusion / probability calculations.         |

#### String composition

| Find          | Replace                                                 | Description                                                              |
|---------------|---------------------------------------------------------|--------------------------------------------------------------------------|
| `(\w+)`       | `<(?=txt(1))>`                                          | Wrap every match in angle brackets.                                      |
| `(\d+)`       | `#(?=CNT): (?=txt(1))`                                  | Prefix each match with a running counter.                                |
| `(\w+)`       | `(?=FNAME): (?=txt(1))`                                 | Tag each match with the source filename.                                 |

#### Cross-match calculations

| Find            | Replace                                              | Description                                                                |
|-----------------|------------------------------------------------------|----------------------------------------------------------------------------|
| `(\d+)`         | `(?=num(1) + numprev())`                             | Running total. First match emits its own value (no previous, v=0 fallback); each subsequent match adds to the accumulator. |
| `^(\d+)$`       | `(?=num(1) - num(1, 1, 0))`                          | Difference to the previous match. First match keeps its own value via the v=0 fallback. |
| `^(\w+)$`       | `(?=txt(1, 1, 'first') + ' -> ' + txt(1))`           | Predecessor chain: each line becomes `prev -> current`, with `first` standing in for the unavailable predecessor on match 1. |
| `(\d+)`         | `(?=max(num(1), num(1, 1, 0), num(1, 2, 0)))`        | Per-match maximum over the current value and the two preceding ones. Missing history falls back to 0. |
| `^(\w+),(\d+)$` | `(?=num(2)) (?=numout(1, 0) * 2)`                    | The second block reads the first block's output within the same match and doubles it. `numout(1)` is equivalent, since `P=0` is the default. |

See the [Match History](#match-history) section for the full reader catalog and buffer sizing rules.

#### Counters

| Find          | Replace                       | Description                                                              |
|---------------|-------------------------------|--------------------------------------------------------------------------|
| `^`           | `(?=CNT). `                   | Number every line (insert at the start of each line).                    |
| `^`           | `(?=seq(100, 10)). `          | Number every line, starting at 100, step 10 (100, 110, 120, ...).        |
| `^`           | `(?=seq(0, -1)). `            | Number every line, counting **down** from 0 (0, -1, -2, ...).            |
| `;`           | `(?=LCNT == 1 ? skip() : 0);` | Put a `0` before every semicolon after the first one on each line.       |

<br>

### Limitations

ExprTk is deliberately scoped. Things it does **not** do:

- **String manipulation inside `(?=...)`.** The String Pack covers the common cases codepoint-correctly: length (`len`), search (`find`), slicing (`slice`), splitting (`split`), trimming, replacement, repetition, and codepoint conversion (see [String Pack](#string-pack)). The low-level byte primitives `s[i:j]` and `s[]` remain for ASCII/byte work. For anything beyond the built-ins — formatted assembly, custom encodings, multi-step parsing — write helper functions in a `.elib` library (see [Library Loading via loadlib](#library-loading-via-loadlib)).
- **Byte-indexed slicing and wildcards in built-ins (`s[i:j]`, `like`, `ilike`).** ExprTk's built-in range slice and wildcard match operate on raw bytes, not codepoints, so they can split or mismatch multi-byte sequences. For codepoint-correct work use the [String Pack](#string-pack) — `slice()` for ranges, `find()` and `replace()` for substring search — and reserve the built-in operators for pure ASCII inputs. String literals themselves (`'Größe'`, `'café'`, `'日本語'`) compile and round-trip 1:1 byte-wise; the limitation is purely about the byte-indexed operators above.
- **No general user-defined state across matches.** Each `(?=...)` evaluation starts fresh — you cannot create your own named variables that persist. The [Match History](#match-history) functions cover the common case (read earlier captures and block outputs), and `CNT` / `LCNT` are provided by the host. For arbitrary per-key state (a cumulative table keyed by string, a per-value tally), switch to the Lua engine and use `vars({...})`.
- **No data file loading.** ExprTk has no equivalent to Lua's `lvars` (preload variables from disk) or `lkp` (key lookup from disk). `loadlib` loads **code**, not data.
- **`todate` is intentionally minimal.** It accepts the common strftime specifiers (`%Y %y %m %d %H %M %S %I %p %F %T %%`) — enough for ISO, European, US, and ISO 8601 dates with optional time-of-day. Locale-dependent fields like month names (`%B`), weekday names (`%A`), or week numbers (`%V`) are **not** accepted on the input side. For richer date input parsing, use Lua's date handling instead.
- **Date timestamps must be ≥ 0.** `d:fmt` and `todate` only handle years 1970 onwards. Negative timestamps produce empty output or NaN respectively.