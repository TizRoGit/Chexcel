Chexcel {VERSION}
================

A model-auditing and productivity add-in for Microsoft Excel (Microsoft 365 / 2016+ on Windows, 32- or 64-bit).
Developed by Charlie Wood. Free, open-source software under the MIT Licence (LICENSE.txt). Third-party components: THIRD-PARTY-NOTICES.txt.

INSTALL (no administrator rights)
  1. Close Excel.
  2. Run Chexcel-{VERSION}-Setup.exe and click Install. It detects whether your Excel is 32- or 64-bit.
     Windows may show "Windows protected your PC" because the installer isn't code-signed:
     click "More info", then "Run anyway".
  3. Start Excel. A "Chexcel" tab appears on the ribbon.
  The add-in goes to %LOCALAPPDATA%\Chexcel and is registered for your Windows user only.
  To update, run the newer Setup.exe (Excel closed).
  Silent install for IT: Chexcel-{VERSION}-Setup.exe /silent   (exit code 2 = Excel was running)

UNINSTALL
  Windows Settings > Apps > Installed apps > Chexcel > Uninstall. Settings in %APPDATA%\Chexcel are kept.

MANUAL INSTALL (64-bit Excel, without the Setup program)
  Close Excel and double-click Install.cmd; Uninstall.cmd removes it.

WHAT'S IN IT
  Explore   Formula explorer (precedents / dependents): the formula as a tree that reads like a sentence
            (each part shows how it joins the one above: × ÷ + −), the row label of every referenced cell,
            values at every step, the active branch of IF / IFS / CHOOSE / IFERROR / MIN / MAX in bold
            (a teal bar marks the branch Excel is using, e.g. the 0 in IF(x=y,1,0) when x≠y), trim inactive branches,
            simplified formula, highlight on the grid (temporary pink / blue fills, put back when the
            explorer closes or before saving), drill into other cells (shaded rows = outside the
            formula you started from). Back / Forward, Pathfinder.
            PowerWatch: a watch window that keeps each cell's row label and period (from the timeline
            above it), live values, the change since a baseline (shaded, with % change), go to cell,
            rename, reorder, copy as a table. Follows inserted rows; closing a workbook clears its watches.
            The PowerWatch button adds the selected cells; its drop-down opens the window without adding,
            or clears all watches.
            PowerFind: a fuller Ctrl+F. Every match at once with its row label; searches formulas,
            values, notes / comments and names in the selection, sheet, workbook or all open workbooks;
            contains / whole cell / pattern (regex) / number (1000, >500, <=0, 100..200, 5%); filter to
            formulas, constants or errors; select the matches on the sheet or replace in them (undoable).
  Formula   Simplify: the active cell's formula with lookups (INDEX, OFFSET, INDIRECT, VLOOKUP, HLOOKUP,
            XLOOKUP) resolved to the cell they return and references replaced by their current values,
            e.g. IF(A1=B1,C1,D1) → IF(1=2,3,4). Options: names → cells, remove unused branches, work out
            constant arithmetic. Live preview that follows the selection; Write to cell is undoable.
            Prune: keeps only the IF / IFS / IFERROR / CHOOSE branch in use, in every selected formula.
            Wrap in IFERROR, Toggle $ anchoring.
  Edit      Paste Duplicate (exact formulas, references unshifted, except links between cells of the
            copied block, which move with it) and Paste Link (=Sheet!B4 for each
            copied cell), both after a normal Ctrl+C. Smart Fill, Flip Sign, Copy Sum,
            Undo Chexcel (Excel's Ctrl+Z also works for Chexcel edits).
  Format    Auto-Colour by cell type. Pick the colour for each type from its drop-down: inputs, formulas,
            links to other sheets, links to other workbooks, formulas with hardcoded numbers (or leave a
            type unchanged). Highlight (fill and text colour of your choice; again to remove).
            Number-format and font-colour cyclers, Centre Across Selection (no merging).
            Symbols: ribbon drop-down of currency, punctuation, Greek and maths symbols for the active cell
            (currency on numbers applies a currency number format).
  Audit     Formula Map (colours by cell type, flags inconsistent formulas; restores formats),
            Trace Error (follows #N/A, #DIV/0!, #REF!… back to the cell where it starts, and says why),
            Compare (two sheets or two workbooks; inserted / deleted rows and columns are lined up; step
            through the differences with Previous / Next or F8 and Excel goes to each one, in both
            workbooks; Comparison report: a new workbook with a summary per sheet and a sheet listing
            each sheet's differences). Audit menu: Unique formulas,
            Hardcoded numbers in formulas, External links, Unused inputs, Dead calculations,
            Calculation flow, Names manager. Deltas sheet (asks where the numbers start; timeline rows
            and labels above / left of it stay as links; PASTED and DELTAS tabs are red).
  Tools     Macro explorer (list and run VBA procedures in open workbooks and macro add-ins),
            Chart Builder (select the data, click Use Excel selection, pick a type: column, bar, line,
            area, column / line combo, area / line combo, pie, doughnut, scatter, bridge, football
            field; any series as column / line / area, on the right axis if you like; optional dynamic
            ranges). Export chart as SVG (Chart Builder drop-down) for Word / PowerPoint.
            Focus View: collapses the ribbon to its tabs (the Quick Access Toolbar stays) and hides the
            formula bar, status bar and headings for more grid; again
            (Ctrl+Alt+X) puts everything back. File menu: Show in folder, Copy file path, Duplicate file.
            Clean Up (A1, zoom, grouping collapsed on every sheet; Set zoom level… in its drop-down,
            85% by default).
            Utilities: Tidy Styles and Number Formats (deletes unused cell styles and number formats,
            merges duplicate styles and formats that look the same), Sheet Index (an Index sheet linking
            to every sheet), Optimisation Report (per sheet: volatile formulas as % of formulas,
            conditional-format rules, empty rows / columns in the used range), Unapply Names (range
            names in formulas replaced by their cells; undoable), Multiply By, Delete comments
            and notes (selection / sheet / workbook), Unhide / Re-hide sheets, Toggle gridlines, Toggle R1C1.

DEFAULT HOTKEYS (change them in Chexcel > Settings)
  Ctrl+Alt+[   Explore precedents        Ctrl+Alt+]   Explore dependents
  Ctrl+Alt+Left / Right   Jump back / forward
  Ctrl+Alt+V   Paste duplicate           Ctrl+Alt+L   Paste link
  Ctrl+Alt+F   Simplify formula          Ctrl+Alt+P   Prune formula
  Ctrl+Alt+4   Toggle $ anchoring        Ctrl+Alt+M   Formula map
  Ctrl+Alt+Z   Undo Chexcel edit         Ctrl+Alt+H   Highlight
  Ctrl+Alt+1   Cycle number format       Ctrl+Alt+2   Cycle font colour
  Ctrl+Alt+A   Auto-colour               Ctrl+Alt+-   Flip sign
  Ctrl+Alt+R   Smart Fill                Ctrl+Alt+S   Copy Sum
  Ctrl+Alt+E   Trace error               Ctrl+Alt+Y   Last symbol again
  Ctrl+Alt+W   Add to PowerWatch         Ctrl+Alt+G   PowerFind
  Ctrl+Alt+X   Focus view (again to return)

IN THE FORMULA EXPLORER
  Up / Down move      Right / Left expand / collapse     Enter go to cell     Esc back to start
  T  active path only     S  simplified formula     H  highlight on grid    Alt+Z  expand all
  Tab  precedents <-> dependents     Ctrl+[ / Ctrl+]  explore the selected cell
  Backspace  previous root     F2  edit the cell     Ctrl+Backspace  back to Excel (and back again)
  Ctrl+C  copy row     Ctrl+Shift+C  copy formula

NOTES
  - The Macro explorer reads VBA code only if "Trust access to the VBA project object model" is ticked
    (File > Options > Trust Center > Trust Center Settings > Macro Settings).
  - Unused inputs / Dead calculations / Names "unused" do not see references from charts, data
    validation or conditional formatting.
  - Deleting comments and notes cannot be undone (Chexcel asks first).
  - Explorer highlighting changes cell fills for a moment, so Excel's own undo list is cleared while
    the explorer is open (Chexcel edits can still be undone with Ctrl+Alt+Z).
  - Log file: %LOCALAPPDATA%\Chexcel\chexcel.log
