# Changelog

## Unreleased

Stability and correctness fixes from stress testing.

- **No more Excel crash on deeply nested formulas.** A formula with hundreds of nested operators or brackets (Excel accepts over a thousand), or a very long chain such as `=A1+A2+…+A2000`, could overflow the stack and close Excel. Such formulas are now read in full. A command that still can't handle one (such as Simplify) says so in the status bar instead of crashing.
- **Precedents, Dependents, Drill down and Drill up work on sheets with very long formulas.** Excel refuses to give a whole sheet's formulas in R1C1 form when one of them would be over 8,192 characters. That stopped the sheet being indexed at all; such a cell is now read on its own.
- **Sheets whose used range reaches far beyond the data** (a stray value or format near the sheet's last cell) no longer make commands crawl or run out of memory. Only the area that holds something is read. If content really is spread over billions of cells, the command says so and points to Ctrl+End.
- **Commands on a protected sheet** say the sheet is protected, instead of failing with an Excel error code.
- **Export for AI**: dates in typed-in data tables are shown as dates (`46083 (2026-03-02)`), with no meaningless total; empty sheets are listed on one line instead of a section each.
- **Compare**:
  - An inserted column is recognised even on small sheets where an edit in the same revision changed much of a column. It was sometimes reported as every row changing in that column, with the real edits further right missed.
  - A row deleted and an unrelated row inserted in the same place are reported as a deletion and an insertion, not as one row whose cells all changed.

## 1.2.2

- **Precedents and Dependents of a range.** With more than one cell selected, Precedents lists the cells outside the selection that its formulas refer to, and Dependents lists the formulas outside it that use it, each with row label and value (cells next to each other in a row are one line). One cell still opens the explorer.
- **Dependents open much faster on large models.** The first Dependents no longer waits for:
  - working out every OFFSET / INDIRECT target in the workbook (now done only when Include indirect is ticked, or for tools that need them such as Drill down and Unused inputs);
  - indexing other open workbooks that don't link to this one;
  - re-indexing after each save.

## 1.2.1

- **Drill up** (Explore group): the opposite of Drill down. Every final output the selected cells feed, following the formulas that use them forward across sheets and names, to the formulas nothing else uses (dashboard figures, totals, checks). Listed with row label, value and formula. Charts, conditional formats and data validation don't count as uses.
- **Export for AI** no longer includes the workbook's folder: only its file name, and the Excel version. Links to other workbooks keep the file name but not its folder (`'[Prices.xlsx]Curve'!A1`).

## 1.2.0

- **Drill down** (Explore group): every typed-in value the selected cells depend on, following their formulas all the way back (other sheets, ranges and defined names included), not just the cells they refer to directly. Each input is listed with its row label and value, neighbouring cells in a row as one line. Also listed: numbers typed into the formulas on the way, names that hold a value, and anything that couldn't be followed (OFFSET / INDIRECT with no known target, closed workbooks). Takes under a second on a 50,000-formula model.
- **Comments** (Explore group): every comment and note in the workbook in one list, in sheet order, with author, text, replies, date, whether it's resolved and the row label. Open comments are in bold; select one to go to its cell.
- **Compare**:
  - A row cut and inserted elsewhere is shown as **moved**, not as one row deleted and another inserted.
  - **Defined names** are compared too (added, removed, or pointing somewhere else, e.g. to #REF! after a row was deleted).
  - A new **Difference** column states each formula edit in a few words (`I201 → I200`, `added *1.05`), in the original's row numbers when rows were inserted or deleted, so a moved reference isn't mistaken for an edit.
  - Results that became errors are listed first, and counts read "240 formulas changed" rather than "240 FormulaChanged".
- **Unused inputs**: neighbouring rows with the same value (dated "Updated" cells, for example) are one line, and dates show as dates.
- **Export for AI** (Audit group): writes the workbook, or the active sheet, as one Markdown file an AI assistant can read, for whatever you want to do with it: questions, reviews, reconciliations, documentation. Chexcel only writes the file, next to the workbook; nothing is sent anywhere.
  - Every non-empty cell is there, in reading order. A formula copied over a range is shown once, with its range; cells that break the pattern are listed on their own. Large blocks of typed-in data are summarised with their first and last rows.
  - Values: summary (sample calculated values), all, or none. Number formats and dates are shown; spilled ranges are shown with their formula.
  - Chexcel does not guess labels, units or layout, so it works on any spreadsheet: the AI reads them from the text cells.
  - Optional notes of mechanical facts: cells that differ from their neighbours on both sides, numbers typed into formulas, error values, references to empty cells, circular references, formulas that catch errors, volatile functions, typed-in numbers nothing uses, hidden rows, columns and sheets with content.
  - The file is written for the AI, not for people: it starts with a short description of its format and gives its size in tokens. There is no built-in prompt; you ask the AI what you want.

## 1.1.1

- **Closing a window leaves you where you navigated to.** Esc in the explorer no longer jumps back to the cell you started from; Jump Back still takes you there.
- After moving to another workbook from the explorer, SuperFind, SuperWatch, Compare or other result lists, the window stays in front of that workbook, and closing it leaves that workbook active (it used to switch back to the workbook the window was opened from).

## 1.1.0

- **PowerWatch is now SuperWatch, and PowerFind is now SuperFind.** Watched cells, find options and any shortcuts you set for them carry over.

## 1.0.3

- Cells listed inside an expanded range in the explorer (e.g. the cells of `SUM(J9:J11)`) show their row label.
- README screenshots.
- **Focus view turns on editing directly in cells** (since the formula bar is hidden), and puts your own setting back when you leave it, or when Excel next starts if it closed while in focus view.
- Explorer values checked part by part against Excel for 120+ awkward formulas (nested logic, volatile functions, LET / LAMBDA, lookups, 3-D, odd sheet names, spills). Fixes from that:
  - Parts using **INDIRECT** show their value (they showed #REF!), and Include indirect follows INDIRECT given R1C1 text, names or text built from other INDIRECTs. The dependency index resolves INDIRECT the same way.
  - **Implicit intersection** (`@Data!A:A`) shows the one cell the formula uses, with its value, not the whole column.
  - Parts using **LET** variables show their values, including nested LETs and shadowed names.
  - Parts using **RAND / RANDBETWEEN / RANDARRAY** show "(random)" instead of a fresh random number that didn't match the cell.
  - A LAMBDA on its own shows "(function)" instead of #VALUE!.
  - **IFS** with no test TRUE no longer marks its first value as the branch in use.
  - **Defined names** checked the same way (constants, text, arrays, OFFSET / INDEX / INDIRECT names, LAMBDA names, sheet-scoped, 3-D, unions, names of names). **Relative names** (e.g. "column A of the same row") now show the cell for the formula's own row in the explorer, and Dependents / unused-input scans follow them per cell instead of treating them as one fixed cell. Names defined with INDIRECT show their value, and names using RAND show "(random)".
- Copy Sum says so when the selection holds an error value, instead of failing.
- **Faster explorer**:
  - The first explorer of a session opens in about half the time (~0.55 s, was ~0.9–1 s). Chexcel gets its code and a window ready while Excel is idle after starting, and the dependency index is built after the window is on screen, not before.
  - Long formulas open about twice as fast, and moving through their parts no longer redraws the formula box slowly (~6 ms, was ~60–80 ms per step).
  - Expanding, collapsing and Expand All on large ranges update the tree in one step.
- **Faster indexing**: the "indexing…" status bar message only appears when indexing is actually slow; it had cost a redraw per sheet (a 15-sheet workbook went from ~200–470 ms to ~35 ms).

## 1.0.2

- **No keyboard shortcuts by default.** Set your own in Chexcel → Settings, or click **Suggested keys** for the previous Ctrl+Alt set. On upgrade, shortcuts still on their old defaults are cleared; ones you changed are kept.
- **Smarter row labels** in the explorer, PowerWatch, PowerFind and Pathfinder: each sheet's columns are profiled to tell the label column from unit, currency and numbering columns, so labels like "Revenue" are picked over "£000" or "%".
- **3-D references** such as `SUM(Sheet1:Sheet20!B5)` open into one row per sheet in the explorer, and show their total.
- **Include indirect** tickbox in the explorer: follows OFFSET and INDIRECT to the cells they point at now, for precedents and dependents. Off by default and each time the explorer opens.
- The explorer tree has dotted connector lines in place of the row and column gridlines.
- Dependents in the explorer show their row label.

## 1.0.1

- **Add-in files without the installer**: `Chexcel64.xll` and `Chexcel32.xll` are attached to each release for a manual install through File → Options → Add-ins, so there's no installer for Windows SmartScreen to warn about. See the README for the steps.
- If Chexcel is loaded twice (for example the installed copy and a downloaded .xll), the second copy now stays inactive and says which files are loaded, instead of both running.
- The zip download is gone: the .xll files replace its manual install.

## 1.0.0

First public release.

### Explore
- **Formula explorer** (Precedents / Dependents): the formula as a tree with an operator gutter (× ÷ + −), the value and row label of every referenced cell, the branch in use of IF / IFS / CHOOSE / IFERROR / SWITCH marked with a teal bar, drill-through to other cells and sheets, temporary highlighting on the grid, back / forward and Pathfinder. Uses its own dependency index across sheets.
- **PowerWatch**: watch key cells with their row label and period, live values and change since a baseline. A workbook's watches clear when it closes.
- **PowerFind**: find and replace that lists every match with its row label, across formulas, values, notes, comments and names, in the selection, sheet, workbook or all open workbooks. Contains, whole cell, regex and number-range modes.

### Formula
- **Simplify**: lookups resolved and references replaced by values, with optional name expansion, branch removal and constant folding.
- **Prune** (keep the branch in use), **Wrap IFERROR**, **Toggle $**.

### Edit
- Paste Duplicate and Paste Link after a normal Ctrl+C, Smart Fill, Flip Sign, Copy Sum, Multiply By, and multi-step undo of Chexcel edits.

### Format
- Auto-Colour by cell type, Highlight, number-format and font-colour cyclers, Centre Across Selection, Symbols.

### Audit
- **Formula Map** with exact format restore.
- **Trace Error**: the shortest path from where an error starts to the selected cell.
- **Compare** two sheets or workbooks. Inserted and deleted rows and columns are lined up. A **comparison report** workbook has a summary per sheet and a sheet listing each sheet's differences.
- Audit lists: unique formulas, hardcoded numbers in formulas, external links, unused inputs, dead calculations, calculation flow, names manager.
- **Deltas sheet**: snapshot a sheet and show live minus snapshot.

### Tools
- Macro explorer, Chart Builder (11 chart types) and Export chart as SVG.
- Clean Up, Focus View (Quick Access Toolbar stays), File menu (show in folder, copy path, duplicate).
- Tidy Styles and Number Formats, Sheet Index, Optimisation Report, Unapply Names.
- Delete comments and notes, unhide / re-hide sheets, toggle gridlines and R1C1.

### Install and security
- Per-user installer for 32- and 64-bit Excel 2016 or later; no administrator rights needed.
- No network connections and no telemetry.
- Formula text from workbooks is treated as untrusted: DDE links, file paths, URLs, WEBSERVICE, RTD, CALL and REGISTER.ID are never evaluated.
- SHA-256 checksums are published with each release.
