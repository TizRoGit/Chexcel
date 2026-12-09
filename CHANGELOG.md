# Changelog

## Unreleased

- Cells listed inside an expanded range in the explorer (e.g. the cells of `SUM(J9:J11)`) show their row label.
- README screenshots.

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
