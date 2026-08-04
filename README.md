![version](https://img.shields.io/badge/version-16%2B-8331AE)
![platform](https://img.shields.io/static/v1?label=platform&message=mac-intel%20|%20mac-arm%20|%20win-64&color=blue)
[![license](https://img.shields.io/github/license/miyako/4d-plugin-xls)](LICENSE)
![downloads](https://img.shields.io/github/downloads/miyako/4d-plugin-xls/total)

# 4d-plugin-xls

The XLS plugin builds legacy Excel `.xls` (BIFF) workbooks from 4D, using the `xlslib` C++ library internally. You build a workbook in memory as a graph of objects — a `Workbook`, one or more `Worksheet`s, `Cell`s, `Font`s, `Format`s (cell styles), `Range`s (grouped cells), and formula `Node`s — then save it to disk in one call. Every one of these objects is referenced from 4D by a plain Longint handle (not a 4D object or pointer type): you get a handle back from a `Create`/`Get`/`Set cell *` command and pass that same handle into later commands, then release it when you're done with it.

## Summary

| Command | Returns | Purpose |
|---|---|---|
| **Workbook** | | |
| [`XLS WORKBOOK Create`](#xls-workbook-create) | Longint | Create a new, empty workbook |
| [`XLS WORKBOOK Create sheet`](#xls-workbook-create-sheet) | Longint | Add a worksheet to a workbook |
| [`XLS WORKBOOK Create format`](#xls-workbook-create-format) | Longint | Create a reusable cell format (style) |
| [`XLS WORKBOOK Create font`](#xls-workbook-create-font) | Longint | Create a font |
| [`XLS WORKBOOK Create fn0 node`](#xls-workbook-create-fn0-node) | Longint | Create a 0-argument formula node (e.g. a niladic function) |
| [`XLS WORKBOOK Create fn1 node`](#xls-workbook-create-fn1-node) | Longint | Create a 1-argument formula node (e.g. `SUM(range)`) |
| [`XLS WORKBOOK Create fn2 node`](#xls-workbook-create-fn2-node) | Longint | Create a 2-argument formula node |
| [`XLS WORKBOOK Create area node`](#xls-workbook-create-area-node) | Longint | Create a formula node referencing a rectangular cell range |
| [`XLS WORKBOOK Create cell node`](#xls-workbook-create-cell-node) | Longint | Create a formula node referencing a single cell |
| [`XLS WORKBOOK Save document`](#xls-workbook-save-document) | Longint | Write the workbook to an `.xls` file |
| [`XLS WORKBOOK CLEAR`](#xls-workbook-clear) | — | Destroy a workbook and everything it owns |
| **Worksheet** | | |
| [`XLS WORKSHEET Set cell text`](#xls-worksheet-set-cell-text) | Longint | Write a text value into a cell |
| [`XLS WORKSHEET Set cell real`](#xls-worksheet-set-cell-real) | Longint | Write a numeric value into a cell |
| [`XLS WORKSHEET Set cell bool`](#xls-worksheet-set-cell-bool) | Longint | Write a boolean value into a cell |
| [`XLS WORKSHEET Set cell note`](#xls-worksheet-set-cell-note) | Longint | Write a cell comment/note |
| [`XLS WORKSHEET Set cell link`](#xls-worksheet-set-cell-link) | Longint | Write a hyperlink into a cell |
| [`XLS WORKSHEET Set cell fn`](#xls-worksheet-set-cell-fn) | Longint | Write a formula (from a node) into a cell |
| [`XLS WORKSHEET Get cell`](#xls-worksheet-get-cell) | Longint | Get (or create, blank) the cell at a row/column |
| [`XLS WORKSHEET Get cell range`](#xls-worksheet-get-cell-range) | Longint | Get a range handle for a rectangular block of cells |
| [`XLS WORKSHEET SET ROW HEIGHT`](#xls-worksheet-set-row-height) | — | Set a row's height |
| [`XLS WORKSHEET SET COL WIDTH`](#xls-worksheet-set-col-width) | — | Set a column's width |
| [`XLS WORKSHEET MERGE CELLS`](#xls-worksheet-merge-cells) | — | Merge a rectangular block of cells |
| [`XLS WORKSHEET RELEASE`](#xls-worksheet-release) | — | Release a worksheet handle |
| **Cell** | | |
| [`XLS CELL Get row`](#xls-cell-get-row) | Longint | Row index of a cell |
| [`XLS CELL Get col`](#xls-cell-get-col) | Longint | Column index of a cell |
| [`XLS CELL SET FONT`](#xls-cell-set-font) | — | Assign a font to a cell |
| [`XLS CELL SET FORMAT`](#xls-cell-set-format) | — | Assign a format to a cell |
| [`XLS CELL Get format`](#xls-cell-get-format) | Longint | Format handle currently assigned to a cell |
| [`XLS CELL SET NUMERIC FORMAT`](#xls-cell-set-numeric-format) | — | Set a cell's numeric display format |
| [`XLS CELL SET ITALIC`](#xls-cell-set-italic) | — | Toggle italic |
| [`XLS CELL SET STRIKEOUT`](#xls-cell-set-strikeout) | — | Toggle strikeout |
| [`XLS CELL SET SHADOW`](#xls-cell-set-shadow) | — | Toggle font shadow |
| [`XLS CELL SET SCRIPT STYLE`](#xls-cell-set-script-style) | — | Superscript/subscript/normal |
| [`XLS CELL SET UNDERLINE STYLE`](#xls-cell-set-underline-style) | — | Underline style |
| [`XLS CELL SET BOLDNESS`](#xls-cell-set-boldness) | — | Font weight |
| [`XLS CELL SET FONT HEIGHT`](#xls-cell-set-font-height) | — | Font size |
| [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name) | — | Font family name (ASCII only — see caveat) |
| [`XLS CELL SET HIDDEN`](#xls-cell-set-hidden) | — | Hide cell content when the sheet is protected |
| [`XLS CELL SET LOCKED`](#xls-cell-set-locked) | — | Lock cell when the sheet is protected |
| [`XLS CELL SET BORDER STYLE`](#xls-cell-set-border-style) | — | Border style on one side |
| [`XLS CELL SET WRAP`](#xls-cell-set-wrap) | — | Wrap text |
| [`XLS CELL SET HALIGN`](#xls-cell-set-halign) | — | Horizontal alignment |
| [`XLS CELL SET VALIGN`](#xls-cell-set-valign) | — | Vertical alignment |
| [`XLS CELL SET ORIENTATION`](#xls-cell-set-orientation) | — | Text rotation |
| [`XLS CELL SET COLOR`](#xls-cell-set-color) | — | Background/foreground fill color |
| [`XLS CELL SET FILL STYLE`](#xls-cell-set-fill-style) | — | Fill pattern |
| [`XLS CELL SET BORDER COLOR`](#xls-cell-set-border-color) | — | Border color on one side |
| [`XLS CELL RELEASE`](#xls-cell-release) | — | Release a cell handle |
| **Range** | | |
| `XLS RANGE SET FONT` … `XLS RANGE SET BORDER COLOR` (see [Range](#range)) | — | Same style commands as Cell, applied to every cell in the range |
| [`XLS RANGE RELEASE`](#xls-range-release) | — | Release a range handle |
| **Font** | | |
| [`XLS FONT SET NAME`](#xls-font-set-name) | — | Font family name (ASCII only) |
| [`XLS FONT SET HEIGHT`](#xls-font-set-height) | — | Font size |
| [`XLS FONT SET BOLDNESS`](#xls-font-set-boldness) | — | Font weight |
| [`XLS FONT SET UNDERLINE`](#xls-font-set-underline) | — | Underline style |
| [`XLS FONT SET SCRIPT STYLE`](#xls-font-set-script-style) | — | Superscript/subscript/normal |
| [`XLS FONT SET COLOR`](#xls-font-set-color) | — | Font color |
| [`XLS FONT SET STRIKEOUT`](#xls-font-set-strikeout) | — | Toggle strikeout |
| [`XLS FONT SET SHADOW`](#xls-font-set-shadow) | — | Toggle shadow |
| [`XLS FONT SET ITALIC`](#xls-font-set-italic) | — | Toggle italic |
| [`XLS FONT Get name`](#xls-font-get-name) | Text | Read back the font name |
| [`XLS FONT Get height`](#xls-font-get-height) | Longint | Read back the height |
| [`XLS FONT Get boldness`](#xls-font-get-boldness) | Longint | Read back the boldness |
| [`XLS FONT Get underline`](#xls-font-get-underline) | Longint | Read back the underline style |
| [`XLS FONT Get script style`](#xls-font-get-script-style) | Longint | Read back the script style |
| [`XLS FONT Get color id`](#xls-font-get-color-id) | Longint | Read back the color |
| [`XLS FONT Get strikeout`](#xls-font-get-strikeout) | Longint | Read back the strikeout flag |
| [`XLS FONT Get shadow`](#xls-font-get-shadow) | Longint | Read back the shadow flag |
| [`XLS FONT Get italic`](#xls-font-get-italic) | Longint | Read back the italic flag |
| [`XLS FONT RELEASE`](#xls-font-release) | — | Release a font handle |
| **Format** | | |
| [`XLS FORMAT SET FONT`](#xls-format-set-font) | — | Assign a font to a format |
| [`XLS FORMAT Get font`](#xls-format-get-font) | Longint | Font handle assigned to a format |
| [`XLS FORMAT SET NUMERIC FORMAT`](#xls-format-set-numeric-format) | — | Numeric display format |
| [`XLS FORMAT Get numeric format`](#xls-format-get-numeric-format) | Longint | Read back the numeric format |
| [`XLS FORMAT SET HALIGN`](#xls-format-set-halign) / [`Get halign`](#xls-format-get-halign) | — / Longint | Horizontal alignment |
| [`XLS FORMAT SET VALIGN`](#xls-format-set-valign) | Longint (Get) | Vertical alignment |
| [`XLS FORMAT Get valign`](#xls-format-get-valign) | Longint | Read back vertical alignment |
| [`XLS FORMAT SET ORIENTATION`](#xls-format-set-orientation) / [`Get orientation`](#xls-format-get-orientation) | — / Longint | Text rotation |
| [`XLS FORMAT SET COLOR`](#xls-format-set-color) | — | Background/foreground fill color |
| [`XLS FORMAT GET COLOR ID`](#xls-format-get-color-id) | — (output params) | Read back the fill colors |
| [`XLS FORMAT SET FILL STYLE`](#xls-format-set-fill-style) / [`Get fill style`](#xls-format-get-fill-style) | — / Longint | Fill pattern |
| [`XLS FORMAT SET WRAP`](#xls-format-set-wrap) / [`Get wrap`](#xls-format-get-wrap) | — / Longint | Wrap text |
| [`XLS FORMAT SET BORDER STYLE`](#xls-format-set-border-style) / [`Get border style`](#xls-format-get-border-style) | — / Longint | Border style on one side |
| [`XLS FORMAT SET BORDER COLOR`](#xls-format-set-border-color) / [`Get border color id`](#xls-format-get-border-color-id) | — / Longint | Border color on one side |
| [`XLS FORMAT SET LOCKED`](#xls-format-set-locked) / [`Get locked`](#xls-format-get-locked) | — / Longint | Lock cells using this format |
| [`XLS FORMAT SET HIDDEN`](#xls-format-set-hidden) / [`Get hidden`](#xls-format-get-hidden) | — / Longint | Hide cells using this format |
| [`XLS FORMAT RELEASE`](#xls-format-release) | — | Release a format handle |
| **Node** | | |
| [`XLS NODE RELEASE`](#xls-node-release) | — | Release a formula-node handle |

**Platforms:** macOS and Windows.

---

## Requirements & platform notes

- **Handles are plain Longints, not typed references.** Every `Create`/`Get`/`Set cell *` command returns a Longint that identifies the object inside the plugin's own internal tables. There's no type checking on your side — passing a font handle where a cell handle is expected won't raise a 4D error, it will simply fail to find a match and the command will silently do nothing (see [Error handling](#error-handling--troubleshooting)).
- **Row and column indexes are 0-based.** Confirmed by the plugin's own sample methods (`$row:=0  //zero-based`, `$col:=0  //zero-based`).
- **A format handle of `0` (or omitted) means "use the default format."** Confirmed by the plugin's own sample comment (`$format:=0  //NULL=default format (0x0F)`) and by the code: an unresolved format handle is passed to `xlslib` as a null pointer, which `xlslib` treats as "default."
- **Several trailing parameters are optional and can be omitted**, not just zero-able — the plugin's own sample methods call some commands with fewer arguments than the full signature (see the callouts under [`XLS WORKSHEET SET COL WIDTH`](#xls-worksheet-set-col-width) and [`XLS WORKSHEET Set cell real`](#xls-worksheet-set-cell-real)). This is inferred from the omitting sample method combined with a matching optional-use guard in the C++ source, not stated explicitly anywhere — treat it as a documented convention rather than an assumption if you see it elsewhere in the command set.
- **Style/alignment/color parameters are integer constants defined by the plugin**, not raw numbers you should invent — e.g. `XLS_CLR_ROSE` (a fill color) and `XLS_FILL_SOLID` (a fill style) are used in the plugin's own sample code. This reference only asserts the exact constant names actually seen in the plugin's sample methods; for the full list of alignment/border/color/script-style/underline/boldness constants, check the plugin's theme in the 4D Explorer/constants list rather than guessing at names not shown here.
- **Font names are ASCII only.** Setting a font name with non-ASCII characters (e.g. native Japanese) is silently ignored rather than applied — this is an intentional, documented crash-avoidance measure in the plugin (see the caveat under [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name)), not a bug, but it means there is currently no way to set a genuinely non-ASCII font name through this plugin.
- **`RELEASE` commands only forget the local handle — they don't delete the underlying object.** Workbook-owned objects (worksheets, cells, fonts, formats, ranges, formula nodes) are actually freed only when their owning workbook is destroyed via [`XLS WORKBOOK CLEAR`](#xls-workbook-clear). Releasing early is still worth doing (see below) but doesn't remove data from the workbook — confirmed by the plugin's own sample, which releases the worksheet handle and *then* successfully saves that same sheet's contents.
- **A released handle number can be reused by the next `Create`/`Set cell *` call.** If your 4D code keeps a stale variable holding an already-released handle around and calls another command with it, you will silently operate on whatever new, unrelated object was assigned that same number next — not an error. Always overwrite or clear your handle variable at the same time you release it.
- **As of the source-level fixes applied alongside this documentation** (not necessarily true of a binary built before these fixes were applied — verify against your actual build): every `Create`/`Get` command now reliably returns its declared type (`0`/empty text) if the underlying operation fails internally, instead of potentially leaving 4D waiting indefinitely for a result. If you're working from an older build of this plugin, treat any hang on one of these commands as a known risk that this fix addresses.

---

## Workbook

### XLS WORKBOOK Create

#### Syntax
```4d
$book:=XLS WORKBOOK Create
```

| Parameter | Type | Description |
|---|---|---|
| Result | Longint | Handle to the new, empty workbook |

#### Description
Creates a new, empty workbook and returns its handle. Every other command that builds document content (sheets, cells, formats, fonts, formula nodes) takes this handle as its first parameter. There is no explicit limit on how many workbooks can be open at once; each accumulates in the plugin's internal table until you call [`XLS WORKBOOK CLEAR`](#xls-workbook-clear).

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
//create a workbook
$book:=XLS WORKBOOK Create 
```

---

### XLS WORKBOOK Create sheet

#### Syntax
```4d
$sheet:=XLS WORKBOOK Create sheet ($book;$sheetName)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `sheetName` | Text | Sheet name |
| Result | Longint | Handle to the new worksheet |

#### Description
Adds a worksheet to `book` and returns its handle. If `book` doesn't resolve to a live workbook, the command returns `0` and does nothing. The default column width for a new sheet is set internally to 8 (characters) before it's handed back to you — that's a plugin default, not something you can suppress.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
$sheetName:=$text
$sheet:=XLS WORKBOOK Create sheet ($book;$sheetName)
```

---

### XLS WORKBOOK Create format

#### Syntax
```4d
$format:=XLS WORKBOOK Create format ($book)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| Result | Longint | Handle to the new format (cell style) |

#### Description
Creates a reusable format object (a cell style — alignment, borders, fill, numeric display, and linked font) owned by `book`. Build it up with the [`XLS FORMAT SET *`](#xls-format-set-font) commands, then apply it to cells either at creation time (the `format` parameter most `Set cell *` commands take) or afterward with [`XLS CELL SET FORMAT`](#xls-cell-set-format) / the `Range` equivalents.

---

### XLS WORKBOOK Create font

#### Syntax
```4d
$font:=XLS WORKBOOK Create font ($book;$name)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `name` | Text | Font family name |
| Result | Longint | Handle to the new font, or `0` if the name isn't usable |

#### Description
Creates a font owned by `book`. **The name must be ASCII** — internally, the name is converted through a charset routine and validated as ASCII before the font is created; if that check fails (e.g. the name contains native Japanese characters), the command returns `0` without creating a font or raising a 4D error. This is a deliberate, documented workaround in the plugin's own sample code, not a bug — see the caveat under [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name) for the exact wording and the ASCII-transliterated alternative to use instead (e.g. `"MS PGothic"` rather than the native Japanese name).

#### Example
From the plugin's own test method (`Method5.4dm`), which shows both the working form and the one that's silently ignored:
```4d
Case of 
	: (True)
		$font:=XLS WORKBOOK Create font ($book;"MS PGothic")  //英語名で指定する
	: (False)
		$font:=XLS WORKBOOK Create font ($book;"ＭＳ Ｐゴシック")  //日本語名は無視される（クラッシュ回避のため）
End case 
```

---

### XLS WORKBOOK Create fn0 node

#### Syntax
```4d
$node:=XLS WORKBOOK Create fn0 node ($book;$functionCode)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `functionCode` | Longint | A function-code constant for a **niladic** (zero-argument) spreadsheet function |
| Result | Longint | Handle to the new formula node |

#### Description
Builds a formula node for a function that takes no arguments. The plugin's samples don't exercise this command directly, so no specific niladic function-code constant is verified here — check the plugin's constants list for the exact names available (Excel niladic functions include things like `TODAY()`, `NOW()`, `RAND()`, `PI()`; whether/how these map to this plugin's constants isn't confirmed from the provided source). Feed the resulting handle into [`XLS WORKSHEET Set cell fn`](#xls-worksheet-set-cell-fn) to place it in a cell, and release it with [`XLS NODE RELEASE`](#xls-node-release) once it's been consumed.

---

### XLS WORKBOOK Create fn1 node

#### Syntax
```4d
$fn:=XLS WORKBOOK Create fn1 node ($book;$functionCode;$node)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `functionCode` | Longint | A function-code constant for a **single-argument** function, e.g. `XLS_FUNC_SUM` or `XLS_FUNC_PRODUCT` |
| `node` | Longint | The argument — typically an area node created by [`XLS WORKBOOK Create area node`](#xls-workbook-create-area-node) |
| Result | Longint | Handle to the new formula node |

#### Description
Builds a single-argument formula node, most commonly a range aggregate like `SUM` or `PRODUCT` over an area node. `XLS_FUNC_SUM` and `XLS_FUNC_PRODUCT` are the only function-code constants confirmed from the plugin's own sample methods; other single-argument functions may exist under different constant names — check the constants list rather than guessing.

#### Example
From the plugin's own test method (`Method3.4dm`):
```4d
$vl_fn:=XLS WORKBOOK Create fn1 node ($vl_book;XLS_FUNC_SUM;$vl_area1)
$vl_cell:=XLS WORKSHEET Set cell fn ($vl_sheet;2;1;$vl_format;$vl_fn)
XLS NODE RELEASE ($vl_fn)
XLS CELL RELEASE ($vl_cell)

$vl_fn:=XLS WORKBOOK Create fn1 node ($vl_book;XLS_FUNC_PRODUCT;$vl_area2)
$vl_cell:=XLS WORKSHEET Set cell fn ($vl_sheet;3;1;$vl_format;$vl_fn)
XLS NODE RELEASE ($vl_fn)
XLS CELL RELEASE ($vl_cell)
```

---

### XLS WORKBOOK Create fn2 node

#### Syntax
```4d
$node:=XLS WORKBOOK Create fn2 node ($book;$functionCode;$node1;$node2)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `functionCode` | Longint | A function-code constant for a **two-argument** function |
| `node1` | Longint | First argument node |
| `node2` | Longint | Second argument node |
| Result | Longint | Handle to the new formula node |

#### Description
Builds a two-argument formula node (e.g. a function like `POWER(x;y)`). Not exercised in the plugin's sample methods, so no specific two-argument function-code constant is confirmed here — check the constants list.

---

### XLS WORKBOOK Create area node

#### Syntax
```4d
$area:=XLS WORKBOOK Create area node ($book;$cell1;$cell2;$addressMode;$opClass)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `cell1` | Longint | One corner cell of the range |
| `cell2` | Longint | The opposite corner cell of the range |
| `addressMode` | Longint | Cell-addressing mode constant, e.g. `XLS_CELL_RELATIVE_A1` or `XLS_CELL_ABSOLUTE_As1` |
| `opClass` | Longint | Operation-class constant, e.g. `XLS_CELLOP_AS_REFERENCE` |
| Result | Longint | Handle to the new formula node |

#### Description
Builds a formula node that references a rectangular range spanned by `cell1` and `cell2`, addressed the way `addressMode` specifies (relative vs. absolute, per the sample's two verified constants above — `XLS_CELL_ABSOLUTE_As1` is quoted exactly as it appears in the plugin's own sample; that's the plugin's real constant name, not a typo introduced here). Both `cell1` and `cell2` must resolve to live cell handles — the fixed source now guards against a `NULL` handle here (see the note in [Requirements](#requirements--platform-notes) about the source-level fixes); on an older, unfixed build, passing a stale or invalid cell handle to this command could crash the plugin.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
$cell1:=XLS WORKSHEET Set cell real ($sheet;0;1;$format;1)
$cell2:=XLS WORKSHEET Set cell real ($sheet;1;1;$format;2)

$area:=XLS WORKBOOK Create area node ($book;$cell1;$cell2;XLS_CELL_RELATIVE_A1;XLS_CELLOP_AS_REFERENCE)
XLS CELL RELEASE ($cell1)
XLS CELL RELEASE ($cell2)
```

---

### XLS WORKBOOK Create cell node

#### Syntax
```4d
$node:=XLS WORKBOOK Create cell node ($book;$cell;$addressMode;$opClass)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `cell` | Longint | The referenced cell |
| `addressMode` | Longint | Cell-addressing mode constant (see [area node](#xls-workbook-create-area-node)) |
| `opClass` | Longint | Operation-class constant (see [area node](#xls-workbook-create-area-node)) |
| Result | Longint | Handle to the new formula node |

#### Description
Builds a formula node referencing a single cell, for use as a formula argument (e.g. `=A1*2`). Like [area node](#xls-workbook-create-area-node) above, `cell` must resolve to a live cell handle — the fixed source now guards against a `NULL` handle here.

---

### XLS WORKBOOK Save document

#### Syntax
```4d
$success:=XLS WORKBOOK Save document ($book;$path)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |
| `path` | Text | Destination file path |
| Result | Longint | The underlying `xlslib` write result |

#### Description
Writes `book` to disk as an `.xls` file at `path`. **Platform divergence:** on macOS, the path is passed to the library as a UTF-8 POSIX path; on Windows, it's passed as a UTF-16 wide-character path. Both are handled internally — you always just pass a normal 4D `Text` path. The returned value is `xlslib`'s own write-result code, forwarded as-is; this reference doesn't assert an exact success/failure encoding for that code since it comes from the third-party library rather than the plugin itself — treat a non-zero/positive result as the expected "it worked" case unless you've confirmed otherwise for your `xlslib` version. If `book` doesn't resolve to a live workbook, nothing is written and the result is left at its default (0).

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
$success:=XLS WORKBOOK Save document ($book;System folder:C487(Desktop:K41:16)+$text+".xls")
```

---

### XLS WORKBOOK CLEAR

#### Syntax
```4d
XLS WORKBOOK CLEAR ($book)
```

| Parameter | Type | Description |
|---|---|---|
| `book` | Longint | Workbook handle |

#### Description
Destroys the workbook and everything it owns (worksheets, cells, fonts, formats, ranges, formula nodes) in one call. This is the only command that actually frees the underlying `xlslib` objects — every other `RELEASE` command only forgets the plugin's local handle mapping (see [Requirements](#requirements--platform-notes)). Call this once you've saved (or abandoned) the document; a workbook you never clear stays allocated for the life of the 4D process.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
XLS WORKBOOK CLEAR ($book)
```

---

## Worksheet

### XLS WORKSHEET Set cell text

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell text ($sheet;$row;$col;$format;$text)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `text` | Text | Cell content |
| Result | Longint | Handle to the written cell |

#### Description
Writes a text value into the cell at `(row, col)`. If `text` is an empty string, the command creates a **blank** cell instead of a labeled one (traced directly from the source — this is not documented anywhere else, and is not an error).

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
$row:=0  //zero-based
$col:=0  //zero-based
$format:=0  //NULL=default format (0x0F)
$cell:=XLS WORKSHEET Set cell text ($sheet;$row;$col;$format;$text)
XLS CELL RELEASE ($cell)  //we don't need this reference any more, so release it.
```

---

### XLS WORKSHEET Set cell real

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell real ($sheet;$row;$col;$format;$value{;$numericFormat})
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `value` | Real | Numeric value |
| `numericFormat` | Longint | *Optional.* A numeric-format constant applied to this cell only |
| Result | Longint | Handle to the written cell |

#### Description
Writes a numeric value into the cell at `(row, col)`. `numericFormat` is optional — the source only applies it if the value passed is non-zero (`if(Param6.getIntValue()) c->format(...)`), and the plugin's own sample method calls this command without a 6th argument at all, confirming it can simply be omitted rather than passed as `0`.

#### Example
From the plugin's own test method (`Method2.4dm`, omitting the optional numeric-format parameter):
```4d
$cell1:=XLS WORKSHEET Set cell real ($sheet;0;1;$format;1)
$cell2:=XLS WORKSHEET Set cell real ($sheet;1;1;$format;2)
```

---

### XLS WORKSHEET Set cell bool

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell bool ($sheet;$row;$col;$format;$value)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `value` | Longint | `0`/`1` (or any 4D boolean-style Longint) |
| Result | Longint | Handle to the written cell |

#### Description
Writes a boolean value into the cell at `(row, col)`. Not exercised in the provided sample methods, but structurally identical to [`Set cell real`](#xls-worksheet-set-cell-real) without the optional format parameter.

---

### XLS WORKSHEET Set cell note

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell note ($sheet;$row;$col;$format;$remark;$author)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `remark` | Text | Comment text |
| `author` | Text | Comment author |
| Result | Longint | Handle to the written cell |

#### Description
Attaches a cell comment (the classic Excel "note") with the given remark and author. Both text parameters are required by this command's own logic — there's no blank-cell fallback here the way there is for [`Set cell text`](#xls-worksheet-set-cell-text) or [`Set cell link`](#xls-worksheet-set-cell-link).

---

### XLS WORKSHEET Set cell link

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell link ($sheet;$row;$col;$format;$url;$displayText)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `url` | Text | Hyperlink target |
| `displayText` | Text | Cell display text/tooltip for the link |
| Result | Longint | Handle to the written cell |

#### Description
Writes a hyperlink cell. **Both `url` and `displayText` must be non-empty** — traced directly from the source, if either is empty the command silently creates a plain blank cell instead of a hyperlink, with no error raised either way.

---

### XLS WORKSHEET Set cell fn

#### Syntax
```4d
$cell:=XLS WORKSHEET Set cell fn ($sheet;$row;$col;$format;$node)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| `format` | Longint | Format handle, or `0` for the default format |
| `node` | Longint | A formula node handle (from any `Create *node` command) |
| Result | Longint | Handle to the written cell |

#### Description
Writes a formula into the cell at `(row, col)`, computed from `node`. Both `sheet` and `node` must resolve to live handles or the command does nothing and returns `0`.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
$fn:=XLS WORKBOOK Create fn1 node ($book;XLS_FUNC_SUM;$area)
$cell:=XLS WORKSHEET Set cell fn ($sheet;2;1;$format;$fn)
XLS NODE RELEASE ($fn)
XLS NODE RELEASE ($area)
XLS CELL RELEASE ($cell)
```

---

### XLS WORKSHEET Get cell

#### Syntax
```4d
$cell:=XLS WORKSHEET Get cell ($sheet;$row;$col)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `col` | Longint | Column (0-based) |
| Result | Longint | Handle to the cell |

#### Description
Returns the cell at `(row, col)`, creating a blank one if nothing has been written there yet (the underlying call is `FindCellOrMakeBlank`). Use this to get a handle to a cell you want to style but haven't written a value into, or to re-obtain a handle to a cell you wrote earlier without keeping its original handle around.

---

### XLS WORKSHEET Get cell range

#### Syntax
```4d
$range:=XLS WORKSHEET Get cell range ($sheet;$row1;$col1;$row2;$col2)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row1` | Longint | Start row (0-based) |
| `col1` | Longint | Start column (0-based) |
| `row2` | Longint | End row (0-based) |
| `col2` | Longint | End column (0-based) |
| Result | Longint | Handle to a range object covering that rectangle |

#### Description
Groups the rectangular block of cells from `(row1, col1)` to `(row2, col2)` into a single range handle, so you can apply any of the [`XLS RANGE SET *`](#range) style commands to the whole block in one call instead of cell-by-cell.

---

### XLS WORKSHEET SET ROW HEIGHT

#### Syntax
```4d
XLS WORKSHEET SET ROW HEIGHT ($sheet;$row;$height{;$format})
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row` | Longint | Row (0-based) |
| `height` | Longint | Row height |
| `format` | Longint | *Likely optional* — format handle, or `0`/omitted for default |

#### Description
Sets the height of `row`. `format` is very likely optional by the same convention confirmed for [`SET COL WIDTH`](#xls-worksheet-set-col-width) below (both read the format parameter the same way), but this specific command isn't exercised in the plugin's sample methods, so that optionality isn't independently confirmed here — pass `0` explicitly if you want to be certain.

---

### XLS WORKSHEET SET COL WIDTH

#### Syntax
```4d
XLS WORKSHEET SET COL WIDTH ($sheet;$col;$width{;$format})
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `col` | Longint | Column (0-based) |
| `width` | Longint | Column width |
| `format` | Longint | *Optional* — format handle, or `0`/omitted for default |

#### Description
Sets the width of `col`. `format` is optional — the plugin's own sample method calls this command with only 3 arguments, omitting it entirely, which the underlying parameter-reading code tolerates (an omitted trailing Longint parameter reads as its default value, and format handle `0` resolves to "no format override").

There's a known display quirk (from the same sample's own comment): on some versions of Excel for Mac, column-width rendering differs from Windows — verify visually on both platforms if width is important to your output.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
  //problem with Mac version of Excel 2010; OK on Windows
XLS WORKSHEET SET COL WIDTH ($sheet;0;20*256)
```

---

### XLS WORKSHEET MERGE CELLS

#### Syntax
```4d
XLS WORKSHEET MERGE CELLS ($sheet;$row1;$col1;$row2;$col2)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |
| `row1` | Longint | Start row (0-based) |
| `col1` | Longint | Start column (0-based) |
| `row2` | Longint | End row (0-based) |
| `col2` | Longint | End column (0-based) |

#### Description
Merges the rectangular block of cells from `(row1, col1)` to `(row2, col2)` into a single displayed cell.

---

### XLS WORKSHEET RELEASE

#### Syntax
```4d
XLS WORKSHEET RELEASE ($sheet)
```

| Parameter | Type | Description |
|---|---|---|
| `sheet` | Longint | Worksheet handle |

#### Description
Releases the local handle for `sheet`. This does **not** remove the sheet or its content from the workbook — it's only owned and freed by [`XLS WORKBOOK CLEAR`](#xls-workbook-clear). Confirmed by the plugin's own sample method, which releases the worksheet and then successfully saves the document with that sheet's content intact.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
XLS WORKSHEET RELEASE ($sheet)
$success:=XLS WORKBOOK Save document ($book;System folder:C487(Desktop:K41:16)+$text+".xls")
```

---

## Cell

The commands below all take a cell handle from any `Set cell *`/`Get cell` command as their first parameter. Setters are void (no result); `Get` commands return the corresponding value.

### XLS CELL Get row

```4d
$row:=XLS CELL Get row ($cell)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| Result | Longint | Row (0-based) |

### XLS CELL Get col

```4d
$col:=XLS CELL Get col ($cell)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| Result | Longint | Column (0-based) |

### XLS CELL SET FONT

```4d
XLS CELL SET FONT ($cell;$font)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `font` | Longint | Font handle |

#### Description
Assigns `font` directly to `cell`, independently of whatever format is assigned. Requires both handles to be live; does nothing otherwise.

#### Example
From the plugin's own test method (`Method5.4dm`):
```4d
XLS CELL SET FONT ($cell;$font)
XLS FONT RELEASE ($font)
```

### XLS CELL SET FORMAT

```4d
XLS CELL SET FORMAT ($cell;$format)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `format` | Longint | Format handle |

### XLS CELL Get format

```4d
$format:=XLS CELL Get format ($cell)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| Result | Longint | Format handle currently assigned to `cell`, or `0` if none is tracked |

#### Description
Looks up which of *your* format handles (if any) is currently assigned to `cell`, by matching the cell's internal format pointer back against the plugin's own format table. If the cell's format was never created (or was created and already released) through this plugin's `Create format` command, this returns `0` even though the cell does have some format internally — it can only recognize formats it's still tracking.

### XLS CELL SET NUMERIC FORMAT

```4d
XLS CELL SET NUMERIC FORMAT ($cell;$numericFormat)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `numericFormat` | Longint | Numeric-format constant |

### XLS CELL SET ITALIC

```4d
XLS CELL SET ITALIC ($cell;$italic)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `italic` | Longint | `0`/`1` |

### XLS CELL SET STRIKEOUT

```4d
XLS CELL SET STRIKEOUT ($cell;$strikeout)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `strikeout` | Longint | `0`/`1` |

### XLS CELL SET SHADOW

```4d
XLS CELL SET SHADOW ($cell;$shadow)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `shadow` | Longint | `0`/`1` |

### XLS CELL SET SCRIPT STYLE

```4d
XLS CELL SET SCRIPT STYLE ($cell;$scriptStyle)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `scriptStyle` | Longint | Superscript/subscript/normal constant |

### XLS CELL SET UNDERLINE STYLE

```4d
XLS CELL SET UNDERLINE STYLE ($cell;$underlineStyle)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `underlineStyle` | Longint | Underline-style constant |

### XLS CELL SET BOLDNESS

```4d
XLS CELL SET BOLDNESS ($cell;$boldness)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `boldness` | Longint | Boldness constant |

### XLS CELL SET FONT HEIGHT

```4d
XLS CELL SET FONT HEIGHT ($cell;$height)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `height` | Longint | Font height — the exact unit isn't confirmed from the plugin source (BIFF/Excel convention is twentieths of a point, e.g. `200` = 10pt); verify against your own output |

### XLS CELL SET FONT NAME

```4d
XLS CELL SET FONT NAME ($cell;$name)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `name` | Text | Font family name — **ASCII only** |

#### Description
Sets the font name directly on `cell`'s font (a shortcut that skips managing a separate font handle). **Non-ASCII names are silently ignored** — no font change happens and no error is raised. This is confirmed as an intentional design choice, not a bug, by the plugin's own sample:

From the plugin's own test method (`Method5.4dm`):
```4d
Case of 
	: (True)
		XLS CELL SET FONT NAME ($cell;"MS PGothic")  //英語名で指定する
	: (False)
		XLS CELL SET FONT NAME ($cell;"ＭＳ Ｐゴシック")  //日本語名は無視される（クラッシュ回避のため）
End case 
```
If you need a native-language font name applied, there is currently no supported path to it through this plugin — use the closest ASCII/Latin transliteration of the font's registered name instead (as the sample does with `"MS PGothic"`).

### XLS CELL SET HIDDEN

```4d
XLS CELL SET HIDDEN ($cell;$hidden)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `hidden` | Longint | `0`/`1` — only takes effect once the sheet itself is protected |

### XLS CELL SET LOCKED

```4d
XLS CELL SET LOCKED ($cell;$locked)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `locked` | Longint | `0`/`1` — only takes effect once the sheet itself is protected |

### XLS CELL SET BORDER STYLE

```4d
XLS CELL SET BORDER STYLE ($cell;$side;$style)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `side` | Longint | Border-side constant (e.g. top/bottom/left/right) |
| `style` | Longint | Border-style constant (e.g. thin/thick/dashed) |

### XLS CELL SET WRAP

```4d
XLS CELL SET WRAP ($cell;$wrap)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `wrap` | Longint | `0`/`1` |

### XLS CELL SET HALIGN

```4d
XLS CELL SET HALIGN ($cell;$halign)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `halign` | Longint | Horizontal alignment constant |

### XLS CELL SET VALIGN

```4d
XLS CELL SET VALIGN ($cell;$valign)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `valign` | Longint | Vertical alignment constant |

### XLS CELL SET ORIENTATION

```4d
XLS CELL SET ORIENTATION ($cell;$orientation)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `orientation` | Longint | Text-orientation/rotation constant |

### XLS CELL SET COLOR

```4d
XLS CELL SET COLOR ($cell;$backgroundColor;$foregroundColor)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `backgroundColor` | Longint | Fill background color constant, e.g. `XLS_CLR_ROSE` |
| `foregroundColor` | Longint | Fill foreground color constant |

#### Description
Sets both fill colors on `cell`. **You must also set a fill style** (see below) or the colors won't be visible — confirmed by the plugin's own sample, which always pairs this with `XLS CELL SET FILL STYLE`.

#### Example
From the plugin's own test method (`Method5.4dm`):
```4d
XLS CELL SET COLOR ($cell;XLS_CLR_ROSE;XLS_CLR_ROSE)
XLS CELL SET FILL STYLE ($cell;XLS_FILL_SOLID)
```

### XLS CELL SET FILL STYLE

```4d
XLS CELL SET FILL STYLE ($cell;$fillStyle)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `fillStyle` | Longint | Fill-pattern constant, e.g. `XLS_FILL_SOLID` |

### XLS CELL SET BORDER COLOR

```4d
XLS CELL SET BORDER COLOR ($cell;$side;$color)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |
| `side` | Longint | Border-side constant |
| `color` | Longint | Color constant |

### XLS CELL RELEASE

```4d
XLS CELL RELEASE ($cell)
```
| Parameter | Type | Description |
|---|---|---|
| `cell` | Longint | Cell handle |

#### Description
Releases the local handle for `cell` once you no longer need to refer to it — the cell's data stays in the sheet regardless (see [Requirements](#requirements--platform-notes)). The plugin's own sample methods release every cell handle right after they're done styling it.

---

## Range

Every `XLS RANGE *` command below has the identical signature and meaning as its `XLS CELL *` counterpart, applied to every cell inside a range obtained from [`XLS WORKSHEET Get cell range`](#xls-worksheet-get-cell-range) instead of a single cell. There is no `Range` equivalent of `Get row`/`Get col`/`SET FORMAT`/`Get format` — a range doesn't carry a single cell-format link the way an individual cell does.

| Command | Signature | Same as |
|---|---|---|
| `XLS RANGE SET FONT` | `($range;$font)` | [`XLS CELL SET FONT`](#xls-cell-set-font) |
| `XLS RANGE SET NUMERIC FORMAT` | `($range;$numericFormat)` | [`XLS CELL SET NUMERIC FORMAT`](#xls-cell-set-numeric-format) |
| `XLS RANGE SET ITALIC` | `($range;$italic)` | [`XLS CELL SET ITALIC`](#xls-cell-set-italic) |
| `XLS RANGE SET STRIKEOUT` | `($range;$strikeout)` | [`XLS CELL SET STRIKEOUT`](#xls-cell-set-strikeout) |
| `XLS RANGE SET SHADOW` | `($range;$shadow)` | [`XLS CELL SET SHADOW`](#xls-cell-set-shadow) |
| `XLS RANGE SET SCRIPT STYLE` | `($range;$scriptStyle)` | [`XLS CELL SET SCRIPT STYLE`](#xls-cell-set-script-style) |
| `XLS RANGE SET UNDERLINE STYLE` | `($range;$underlineStyle)` | [`XLS CELL SET UNDERLINE STYLE`](#xls-cell-set-underline-style) |
| `XLS RANGE SET BOLDNESS` | `($range;$boldness)` | [`XLS CELL SET BOLDNESS`](#xls-cell-set-boldness) |
| `XLS RANGE SET FONT HEIGHT` | `($range;$height)` | [`XLS CELL SET FONT HEIGHT`](#xls-cell-set-font-height) |
| `XLS RANGE SET FONT NAME` | `($range;$name)` | [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name) — **ASCII-only caveat applies here too** |
| `XLS RANGE SET HIDDEN` | `($range;$hidden)` | [`XLS CELL SET HIDDEN`](#xls-cell-set-hidden) |
| `XLS RANGE SET LOCKED` | `($range;$locked)` | [`XLS CELL SET LOCKED`](#xls-cell-set-locked) |
| `XLS RANGE SET BORDER STYLE` | `($range;$side;$style)` | [`XLS CELL SET BORDER STYLE`](#xls-cell-set-border-style) |
| `XLS RANGE SET WRAP` | `($range;$wrap)` | [`XLS CELL SET WRAP`](#xls-cell-set-wrap) |
| `XLS RANGE SET HALIGN` | `($range;$halign)` | [`XLS CELL SET HALIGN`](#xls-cell-set-halign) |
| `XLS RANGE SET VALIGN` | `($range;$valign)` | [`XLS CELL SET VALIGN`](#xls-cell-set-valign) |
| `XLS RANGE SET ORIENTATION` | `($range;$orientation)` | [`XLS CELL SET ORIENTATION`](#xls-cell-set-orientation) |
| `XLS RANGE SET COLOR` | `($range;$backgroundColor;$foregroundColor)` | [`XLS CELL SET COLOR`](#xls-cell-set-color) |
| `XLS RANGE SET FILL STYLE` | `($range;$fillStyle)` | [`XLS CELL SET FILL STYLE`](#xls-cell-set-fill-style) |
| `XLS RANGE SET BORDER COLOR` | `($range;$side;$color)` | [`XLS CELL SET BORDER COLOR`](#xls-cell-set-border-color) |

### XLS RANGE RELEASE

```4d
XLS RANGE RELEASE ($range)
```
| Parameter | Type | Description |
|---|---|---|
| `range` | Longint | Range handle |

Releases the local handle for `range`, the same way [`XLS CELL RELEASE`](#xls-cell-release) does for a cell.

---

## Font

A font is a standalone, reusable style object — assign it to a cell (`XLS CELL SET FONT`) or to a format (`XLS FORMAT SET FONT`) rather than styling text one property at a time. All setters below are void; each has a matching `Get` that reads back the same value.

### XLS FONT SET NAME

```4d
XLS FONT SET NAME ($font;$name)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `name` | Text | Font family name — **ASCII only**, same caveat as [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name) |

### XLS FONT Get name

```4d
$name:=XLS FONT Get name ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Text | Current font name, empty text if `font` isn't a live handle |


### XLS FONT SET HEIGHT

```4d
XLS FONT SET HEIGHT ($font;$height)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `height` | Longint | Font height (see the unit caveat under [`XLS CELL SET FONT HEIGHT`](#xls-cell-set-font-height)) |

### XLS FONT Get height

```4d
$height:=XLS FONT Get height ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | Current height |


### XLS FONT SET BOLDNESS

```4d
XLS FONT SET BOLDNESS ($font;$boldness)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `boldness` | Longint | Boldness constant |

### XLS FONT Get boldness

```4d
$boldness:=XLS FONT Get boldness ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | Current boldness code |


### XLS FONT SET UNDERLINE

```4d
XLS FONT SET UNDERLINE ($font;$underline)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `underline` | Longint | Underline-style constant |

### XLS FONT Get underline

```4d
$underline:=XLS FONT Get underline ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | Current underline-style code |


### XLS FONT SET SCRIPT STYLE

```4d
XLS FONT SET SCRIPT STYLE ($font;$scriptStyle)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `scriptStyle` | Longint | Superscript/subscript/normal constant |

### XLS FONT Get script style

```4d
$scriptStyle:=XLS FONT Get script style ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | Current script-style code |


### XLS FONT SET COLOR

```4d
XLS FONT SET COLOR ($font;$color)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `color` | Longint | Color constant |

### XLS FONT Get color id

```4d
$color:=XLS FONT Get color id ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | Current color index |


### XLS FONT SET STRIKEOUT

```4d
XLS FONT SET STRIKEOUT ($font;$strikeout)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `strikeout` | Longint | `0`/`1` |

### XLS FONT Get strikeout

```4d
$strikeout:=XLS FONT Get strikeout ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | `0`/`1` |


### XLS FONT SET SHADOW

```4d
XLS FONT SET SHADOW ($font;$shadow)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `shadow` | Longint | `0`/`1` |

### XLS FONT Get shadow

```4d
$shadow:=XLS FONT Get shadow ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | `0`/`1` |


### XLS FONT SET ITALIC

```4d
XLS FONT SET ITALIC ($font;$italic)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| `italic` | Longint | `0`/`1` |

### XLS FONT Get italic

```4d
$italic:=XLS FONT Get italic ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |
| Result | Longint | `0`/`1` |


### XLS FONT RELEASE

```4d
XLS FONT RELEASE ($font)
```
| Parameter | Type | Description |
|---|---|---|
| `font` | Longint | Font handle |

#### Example
From the plugin's own test method (`Method5.4dm`):
```4d
XLS CELL SET FONT ($cell;$font)
XLS FONT RELEASE ($font)
```

---

## Format

A format bundles alignment, borders, fill, numeric display, and a linked font into a single reusable style, assignable to cells with [`XLS CELL SET FORMAT`](#xls-cell-set-format) or supplied directly to the `format` parameter most `Set cell *` commands take.

### XLS FORMAT SET FONT

```4d
XLS FORMAT SET FONT ($format;$font)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `font` | Longint | Font handle |

### XLS FORMAT Get font

```4d
$font:=XLS FORMAT Get font ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Font handle currently linked to `format`, or `0` if not tracked (same caveat as [`XLS CELL Get format`](#xls-cell-get-format) — only recognizes fonts this plugin is still tracking) |


### XLS FORMAT SET NUMERIC FORMAT

```4d
XLS FORMAT SET NUMERIC FORMAT ($format;$numericFormat)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `numericFormat` | Longint | Numeric-format constant |

### XLS FORMAT Get numeric format

```4d
$numericFormat:=XLS FORMAT Get numeric format ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Current numeric-format code |


### XLS FORMAT SET HALIGN

```4d
XLS FORMAT SET HALIGN ($format;$halign)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `halign` | Longint | Horizontal-alignment constant |

### XLS FORMAT Get halign

```4d
$halign:=XLS FORMAT Get halign ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Current alignment code |


### XLS FORMAT SET VALIGN

```4d
XLS FORMAT SET VALIGN ($format;$valign)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `valign` | Longint | Vertical-alignment constant |

### XLS FORMAT Get valign

```4d
$valign:=XLS FORMAT Get valign ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Current alignment code |


### XLS FORMAT SET ORIENTATION

```4d
XLS FORMAT SET ORIENTATION ($format;$orientation)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `orientation` | Longint | Text-orientation/rotation constant |

### XLS FORMAT Get orientation

```4d
$orientation:=XLS FORMAT Get orientation ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Current orientation code |


### XLS FORMAT SET COLOR

```4d
XLS FORMAT SET COLOR ($format;$backgroundColor;$foregroundColor)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `backgroundColor` | Longint | Fill background color constant |
| `foregroundColor` | Longint | Fill foreground color constant |

### XLS FORMAT GET COLOR ID

```4d
XLS FORMAT GET COLOR ID ($format;$backgroundColor;$foregroundColor)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `backgroundColor` | Longint | **Output** — receives the current fill background color |
| `foregroundColor` | Longint | **Output** — receives the current fill foreground color |

#### Description
Unlike every other `Get` command in this reference, this one has **no function result** — it writes its two answers back into the 2nd and 3rd parameters by reference instead. Declare two Longint variables and pass them in; don't expect a return value from this call.

### XLS FORMAT SET FILL STYLE

```4d
XLS FORMAT SET FILL STYLE ($format;$fillStyle)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `fillStyle` | Longint | Fill-pattern constant, e.g. `XLS_FILL_SOLID` |

### XLS FORMAT Get fill style

```4d
$fillStyle:=XLS FORMAT Get fill style ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | Current fill-style code |


### XLS FORMAT SET WRAP

```4d
XLS FORMAT SET WRAP ($format;$wrap)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `wrap` | Longint | `0`/`1` |

### XLS FORMAT Get wrap

```4d
$wrap:=XLS FORMAT Get wrap ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | `0`/`1` |


### XLS FORMAT SET BORDER STYLE

```4d
XLS FORMAT SET BORDER STYLE ($format;$side;$style)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `side` | Longint | Border-side constant |
| `style` | Longint | Border-style constant |

### XLS FORMAT Get border style

```4d
$style:=XLS FORMAT Get border style ($format;$side)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `side` | Longint | Border-side constant |
| Result | Longint | Current border-style code for that side |

### XLS FORMAT SET BORDER COLOR

```4d
XLS FORMAT SET BORDER COLOR ($format;$side;$color)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `side` | Longint | Border-side constant |
| `color` | Longint | Color constant |

### XLS FORMAT Get border color id

```4d
$color:=XLS FORMAT Get border color id ($format;$side)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `side` | Longint | Border-side constant |
| Result | Longint | Current border color index for that side |

### XLS FORMAT SET LOCKED

```4d
XLS FORMAT SET LOCKED ($format;$locked)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `locked` | Longint | `0`/`1` — only takes effect once the sheet is protected |

### XLS FORMAT Get locked

```4d
$locked:=XLS FORMAT Get locked ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | `0`/`1` |


### XLS FORMAT SET HIDDEN

```4d
XLS FORMAT SET HIDDEN ($format;$hidden)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| `hidden` | Longint | `0`/`1` — only takes effect once the sheet is protected |

### XLS FORMAT Get hidden

```4d
$hidden:=XLS FORMAT Get hidden ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |
| Result | Longint | `0`/`1` |


### XLS FORMAT RELEASE

```4d
XLS FORMAT RELEASE ($format)
```
| Parameter | Type | Description |
|---|---|---|
| `format` | Longint | Format handle |

---

## Node

### XLS NODE RELEASE

```4d
XLS NODE RELEASE ($node)
```
| Parameter | Type | Description |
|---|---|---|
| `node` | Longint | Formula-node handle, from any `Create *node` command |

#### Description
Releases the local handle for a formula node once it's been consumed by [`XLS WORKSHEET Set cell fn`](#xls-worksheet-set-cell-fn) or used as an argument to another `Create *node` command. The plugin's own sample methods call this immediately after each node is used.

#### Example
From the plugin's own test method (`Method2.4dm`):
```4d
XLS NODE RELEASE ($fn)
XLS NODE RELEASE ($area)
```

---

## Error handling & troubleshooting

- **An invalid or stale handle is a silent no-op, not a 4D error.** Every command in this plugin checks its handle(s) internally and simply does nothing (void commands) or returns `0`/empty text (`Get`/`Create` commands) if a handle doesn't resolve. There is no 4D error thrown for "cell doesn't exist" or "workbook already cleared" — always check the result of a `Create`/`Get` call against `0` before using it further, especially after any `RELEASE`/`CLEAR` call.
- **Released handle numbers get reused.** Once you release a handle, that number is eligible to be handed out again to the next object of the same kind you create. A 4D variable that still holds an old, released handle will silently address whatever new object was assigned that number next, rather than raising an error — clear or overwrite your handle variables at the same time you release them.
- **`RELEASE` and `CLEAR` are not the same operation.** `RELEASE` commands (`WORKSHEET RELEASE`, `CELL RELEASE`, `FONT RELEASE`, `FORMAT RELEASE`, `RANGE RELEASE`, `NODE RELEASE`) only forget your local reference; the actual document content is untouched and still owned by the workbook. Only [`XLS WORKBOOK CLEAR`](#xls-workbook-clear) actually frees memory. If you never call it, a workbook (and everything built on it) stays allocated for the life of the 4D process — always pair a workbook you create with an eventual `CLEAR`.
- **Non-ASCII font names are silently dropped, not rejected with an error.** This applies to [`XLS WORKBOOK Create font`](#xls-workbook-create-font), [`XLS FONT SET NAME`](#xls-font-set-name), [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name), and `XLS RANGE SET FONT NAME` (see the [Range](#range) table). This is a deliberate, documented crash-avoidance measure by the plugin's author (see the caveat under [`XLS CELL SET FONT NAME`](#xls-cell-set-font-name)) — use the ASCII/Latin transliteration of the font's name instead.
- **`Set cell link` needs both `url` and `displayText` non-empty**, or it silently creates a blank cell instead of a hyperlink.
- **`Set cell text` with an empty string creates a blank cell**, not an error and not literally empty text.
- **`XLS FORMAT GET COLOR ID` has no return value** — it writes its two results into its 2nd and 3rd parameters by reference. Every other `Get` command in this plugin does return a result; this one is the exception.
- **Passing an invalid cell handle to [`XLS WORKBOOK Create area node`](#xls-workbook-create-area-node) or [`XLS WORKBOOK Create cell node`](#xls-workbook-create-cell-node) is safe as of the source-level fixes applied alongside this documentation** — these two commands previously dereferenced the cell handle(s) without checking for a null/invalid result first, which could crash the plugin on a stale or mistyped cell handle. If you're on an older build of this plugin, always double- and triple-check cell handles passed into these two commands specifically before this fix has been built and shipped.
- **A hang on any `Create`/`Get` command, rather than a crash, is a known risk on builds prior to this review's fixes** — the plugin's top-level exception handler previously swallowed any internal error without returning a value to 4D, which could leave 4D waiting indefinitely. The corrected source (delivered alongside this documentation) guarantees every `Create`/`Get` command returns its declared type (`0`/empty) even when the underlying operation fails internally — but this is only true once that fix is actually built into the plugin you're running.
- **`Save document`'s numeric result comes from the underlying `xlslib` library**, not from the plugin itself — this reference doesn't assert an exact success/failure encoding for it, since that convention lives in a third-party library whose source wasn't available during this review.

---

## Quick reference

From the plugin's own test methods, condensed:

```4d
$book:=XLS WORKBOOK Create 
$sheet:=XLS WORKBOOK Create sheet ($book;"Sheet1")
XLS WORKSHEET SET COL WIDTH ($sheet;0;20*256)

$format:=0  //default format

  //write a labeled cell and a formula referencing two numeric cells
$cell:=XLS WORKSHEET Set cell text ($sheet;0;0;$format;"Total")
XLS CELL RELEASE ($cell)

$cell1:=XLS WORKSHEET Set cell real ($sheet;0;1;$format;1)
$cell2:=XLS WORKSHEET Set cell real ($sheet;1;1;$format;2)
$area:=XLS WORKBOOK Create area node ($book;$cell1;$cell2;XLS_CELL_RELATIVE_A1;XLS_CELLOP_AS_REFERENCE)
XLS CELL RELEASE ($cell1)
XLS CELL RELEASE ($cell2)

$fn:=XLS WORKBOOK Create fn1 node ($book;XLS_FUNC_SUM;$area)
$cell:=XLS WORKSHEET Set cell fn ($sheet;2;1;$format;$fn)
XLS NODE RELEASE ($fn)
XLS NODE RELEASE ($area)
XLS CELL RELEASE ($cell)

  //style a cell
$cell:=XLS WORKSHEET Get cell ($sheet;0;0)
XLS CELL SET COLOR ($cell;XLS_CLR_ROSE;XLS_CLR_ROSE)
XLS CELL SET FILL STYLE ($cell;XLS_FILL_SOLID)
$font:=XLS WORKBOOK Create font ($book;"MS PGothic")
XLS CELL SET FONT ($cell;$font)
XLS FONT RELEASE ($font)
XLS CELL RELEASE ($cell)

XLS WORKSHEET RELEASE ($sheet)
$success:=XLS WORKBOOK Save document ($book;System folder:C487(Desktop:K41:16)+"report.xls")
XLS WORKBOOK CLEAR ($book)
```
