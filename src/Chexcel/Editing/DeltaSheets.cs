using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Deltas sheet: freezes the active sheet as "[name] PASTED" (values only) and builds "[name] DELTAS", a copy
    /// of the live sheet where every formula becomes ='[name]'!X-'[name] PASTED'!X. Change any input and the
    /// DELTAS sheet shows exactly which results moved, and by how much. Excel thread only.
    /// </summary>
    internal static class DeltaSheets
    {
        private const string PastedSuffix = " PASTED";
        private const string DeltasSuffix = " DELTAS";
        private const int MaxSheetName = 31;
        private const int MaxChunkCells = 1_000_000;
        private const string DeltaFormat = "#,##0.00;[Red]-#,##0.00;\"-\"";

        private const int TabRed = 0x0000FF; // Excel colours are BGR: pure red

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>The start cell picked last time for each workbook › sheet, offered again on the next run.</summary>
        private static readonly Dictionary<string, (int Row, int Col)> LastStart = new Dictionary<string, (int, int)>(StringComparer.OrdinalIgnoreCase);

        private static string Key(Excel.Workbook wb, string sheet) => wb.FullName + "|" + sheet;

        /// <summary>
        /// Suggested start cell: the first formula row below any header/timeline rows at the top, and the first
        /// column whose formulas give numbers (columns of text labels are left of it).
        /// </summary>
        internal static (int Row, int Col) StartCell(Excel.Worksheet ws)
        {
            var wb = (Excel.Workbook)ws.Parent;
            if (LastStart.TryGetValue(Key(wb, ws.Name), out var last)) return last;
            var ur = Infrastructure.Used.Readable(ws);
            int row0 = ur.Row, col0 = ur.Column;
            if (ur.Rows.Count > 5000 || ur.Columns.Count > 2000) return (row0, col0);
            var values = CellSnapshot.As2D(ur.Value2);
            var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(ur));
            int rows = values.GetLength(0), cols = values.GetLength(1);
            bool IsFormula(int r, int c) => formulas[r, c] is string f && f.StartsWith("=", StringComparison.Ordinal);
            return DeltaLayout.StartCell(rows, cols, (r, c) => values[r, c], IsFormula, row0, col0);
        }

        public static void Run()
        {
            if (!(App.ActiveSheet is Excel.Worksheet live)) { App.StatusBar = "Chexcel: select a worksheet first."; return; }
            var wb = (Excel.Workbook)live.Parent;
            string name = live.Name;
            if (name.EndsWith(PastedSuffix, StringComparison.OrdinalIgnoreCase) || name.EndsWith(DeltasSuffix, StringComparison.OrdinalIgnoreCase))
            {
                App.StatusBar = "Chexcel: run Deltas from the live sheet, not from a PASTED or DELTAS sheet.";
                return;
            }
            if (wb.ProtectStructure) { App.StatusBar = "Chexcel: the workbook structure is protected; unprotect it to add sheets."; return; }

            string baseName = name.Length > MaxSheetName - PastedSuffix.Length ? name.Substring(0, MaxSheetName - PastedSuffix.Length) : name;
            string pastedName = baseName + PastedSuffix, deltasName = baseName + DeltasSuffix;

            var existingPasted = FindSheet(wb, pastedName);
            var existingDeltas = FindSheet(wb, deltasName);
            if ((existingPasted != null || existingDeltas != null) && App.Visible && App.Interactive)
            {
                var answer = System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                    $"'{pastedName}' and/or '{deltasName}' already exist.\n\nReplace them with a fresh snapshot of '{name}'?",
                    "Chexcel deltas", System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Question);
                if (answer != System.Windows.Forms.DialogResult.Yes) return;
            }

            // Where the delta formulas start: formulas above or left of this cell (timeline, row labels) stay
            // as links to the live sheet so the DELTAS sheet keeps its headings.
            var guess = StartCell(live);
            int startRow = guess.Row, startCol = guess.Col;
            if (App.Visible && App.Interactive)
            {
                string def = "$" + A1Area.ColumnName(startCol) + "$" + startRow;
                object picked = App.InputBox(
                    $"Select the first cell to compare (top-left of the numbers).",
                    "Chexcel deltas – start cell", def, Type: 8);
                if (!(picked is Excel.Range start)) return;
                startRow = start.Row; startCol = start.Column;
            }
            LastStart[Key(wb, name)] = (startRow, startCol);

            var sw = Stopwatch.StartNew();
            bool alerts = App.DisplayAlerts, screen = App.ScreenUpdating;
            var calc = App.Calculation;
            App.DisplayAlerts = false;
            App.ScreenUpdating = false;
            try
            {
                App.Calculation = Excel.XlCalculation.xlCalculationManual;
                existingDeltas?.Delete();
                existingPasted?.Delete();

                // 1. PASTED: copy of the sheet with every formula frozen to its current value.
                var pasted = CopyAfter(live, live);
                pasted.Name = pastedName;
                pasted.Tab.Color = TabRed;
                int frozen = FreezeToValues(pasted, live);

                // 2. DELTAS: copy of the live sheet with every formula replaced by live − pasted.
                var deltas = CopyAfter(live, pasted);
                deltas.Name = deltasName;
                deltas.Tab.Color = TabRed;
                int replaced = ReplaceWithDeltas(deltas, live, pastedName, startRow, startCol);

                App.Calculation = calc;
                deltas.Activate();
                ((Excel.Range)deltas.Cells[1, 1]).Select();
                Log.Info($"Deltas for {name}: {frozen:N0} values frozen, {replaced:N0} delta formulas, {sw.ElapsedMilliseconds} ms");
                App.StatusBar = $"Chexcel: '{deltasName}' compares '{name}' with the snapshot in '{pastedName}' ({replaced:N0} formulas).";
            }
            catch (Exception ex)
            {
                Log.Error("Deltas failed", ex);
                App.StatusBar = "Chexcel: deltas failed: " + ex.Message;
            }
            finally
            {
                if (App.Calculation != calc) App.Calculation = calc;
                App.ScreenUpdating = screen;
                App.DisplayAlerts = alerts;
            }
        }

        /// <summary>
        /// Copies the sheet and returns the copy. The copy is found as the one sheet that wasn't there before: Excel
        /// puts it after any hidden sheets that follow <paramref name="after"/>, so its position can't be assumed
        /// (assuming it renamed and overwrote a hidden sheet).
        /// </summary>
        private static Excel.Worksheet CopyAfter(Excel.Worksheet source, Excel.Worksheet after)
        {
            var wb = (Excel.Workbook)source.Parent;
            var before = new HashSet<string>(wb.Worksheets.Cast<Excel.Worksheet>().Select(s => s.Name), StringComparer.OrdinalIgnoreCase);
            source.Copy(Type.Missing, after);
            var added = wb.Worksheets.Cast<Excel.Worksheet>().Where(s => !before.Contains(s.Name)).ToList();
            if (added.Count != 1) throw new InvalidOperationException("could not find the copied sheet");
            return added[0];
        }

        private static Excel.Worksheet FindSheet(Excel.Workbook wb, string name)
        {
            foreach (Excel.Worksheet ws in wb.Worksheets)
                if (string.Equals(ws.Name, name, StringComparison.OrdinalIgnoreCase)) return ws;
            return null;
        }

        /// <summary>Replaces every formula with its current value (constants keep their exact form).</summary>
        private static int FreezeToValues(Excel.Worksheet ws, Excel.Worksheet live)
        {
            int count = 0;
            foreach (var block in Blocks(ws))
            {
                if (block.HasFormula is bool hf && !hf) continue;
                var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(block));
                var snap = CellSnapshot.Take(block); // formulas as text, constants as values
                // Values come from the live sheet (the copy may not have recalculated yet).
                var values = CellSnapshot.As2D(live.Range[block.Address[false, false]].Value2);
                var output = snap.Contents;
                for (int r = 1; r <= snap.Rows; r++)
                    for (int c = 1; c <= snap.Cols; c++)
                        if (formulas[r, c] is string f && f.StartsWith("=", StringComparison.Ordinal))
                        {
                            output[r, c] = ValueToConstant(values[r, c]);
                            count++;
                        }
                CellSnapshot.Write(block, output);
            }
            return count;
        }

        /// <summary>A formula's current value written so Excel stores it unchanged (errors stay errors, numeric text stays text).</summary>
        private static object ValueToConstant(object v)
        {
            switch (v)
            {
                case int code: return Explorer.ValueFormatter.ErrorText(code);
                case string s when s.Length == 0: return null;
                case string s: return s.StartsWith("#", StringComparison.Ordinal) || s.StartsWith("=", StringComparison.Ordinal) ||
                                       s.StartsWith("+", StringComparison.Ordinal) || s.StartsWith("-", StringComparison.Ordinal) ||
                                       s.StartsWith("'", StringComparison.Ordinal) || s.StartsWith("@", StringComparison.Ordinal) ||
                                       double.TryParse(s, out _) || DateTime.TryParse(s, out _)
                                       ? "'" + s : s;
                default: return v;
            }
        }

        /// <summary>Replaces each formula with ='live'!X-'pasted'!X (text results: "changed" when different).</summary>
        private static int ReplaceWithDeltas(Excel.Worksheet ws, Excel.Worksheet liveSheet, string pastedName, int startRow, int startCol)
        {
            string live = Quote(liveSheet.Name), pasted = Quote(pastedName);
            int count = 0;
            var ur = Infrastructure.Used.Readable(ws);
            foreach (var block in Blocks(ws))
            {
                if (block.HasFormula is bool hf && !hf) continue;
                var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(block));
                var values = CellSnapshot.As2D(liveSheet.Range[block.Address[false, false]].Value2);
                var snap = CellSnapshot.Take(block);
                var output = snap.Contents;
                int row0 = block.Row, col0 = block.Column;
                for (int r = 1; r <= snap.Rows; r++)
                {
                    for (int c = 1; c <= snap.Cols; c++)
                    {
                        if (!(formulas[r, c] is string f) || !f.StartsWith("=", StringComparison.Ordinal)) continue;
                        string addr = A1Area.ColumnName(col0 + c - 1) + (row0 + r - 1);
                        if (row0 + r - 1 < startRow || col0 + c - 1 < startCol)
                        {
                            output[r, c] = $"={live}!{addr}"; // heading, timeline or label: show the live value
                            continue;
                        }
                        var v = values[r, c];
                        output[r, c] = v is string || v is bool
                            ? $"=IF({live}!{addr}={pasted}!{addr},\"\",\"changed\")"
                            : $"={live}!{addr}-{pasted}!{addr}";
                        count++;
                    }
                }
                CellSnapshot.Write(block, output);
            }

            // Plain number format and a highlight for anything that moved.
            int lastRow = ur.Row + ur.Rows.Count - 1, lastCol = ur.Column + ur.Columns.Count - 1;
            if (startRow <= lastRow && startCol <= lastCol)
                ApplyDeltaFormatting(ws, ws.Range[ws.Cells[Math.Max(startRow, ur.Row), Math.Max(startCol, ur.Column)], ws.Cells[lastRow, lastCol]]);
            return count;
        }

        private static void ApplyDeltaFormatting(Excel.Worksheet ws, Excel.Range ur)
        {
            try
            {
                Excel.Range formulaCells = null;
                try { formulaCells = ur.SpecialCells(Excel.XlCellType.xlCellTypeFormulas); } catch { /* none */ }
                if (formulaCells == null) return;
                formulaCells.NumberFormat = DeltaFormat;
                var tlCell = (Excel.Range)formulaCells.Areas[1].Cells[1, 1];
                string tl = tlCell.Address[false, false];
                // Excel reads relative references in a conditional-format formula relative to the active cell,
                // so make the top-left cell active before adding the rule.
                ws.Activate();
                tlCell.Select();
                string expr = $"=OR(AND(ISNUMBER({tl}),ABS({tl})>0.0000001),{tl}=\"changed\")";
                var fc = (Excel.FormatCondition)formulaCells.FormatConditions.Add(Excel.XlFormatConditionType.xlExpression, Type.Missing, expr);
                fc.Interior.Color = 0xC6D9FF + 0; // light red/peach (BGR: 255,217,198)
                fc.Font.Color = 0x0000B0;          // dark red
                fc.StopIfTrue = false;
                fc.SetFirstPriority();
            }
            catch (Exception ex)
            {
                Log.Error("Delta formatting failed", ex);
            }
        }

        private static System.Collections.Generic.IEnumerable<Excel.Range> Blocks(Excel.Worksheet ws)
        {
            var ur = Infrastructure.Used.Readable(ws);
            int row0 = ur.Row, col0 = ur.Column, rows = ur.Rows.Count, cols = ur.Columns.Count;
            int rowsPerChunk = Math.Max(1, MaxChunkCells / Math.Max(1, cols));
            for (int r = row0; r < row0 + rows; r += rowsPerChunk)
            {
                int r2 = Math.Min(row0 + rows - 1, r + rowsPerChunk - 1);
                yield return ws.Range[ws.Cells[r, col0], ws.Cells[r2, col0 + cols - 1]];
            }
        }

        private static string Quote(string sheet) => "'" + sheet.Replace("'", "''") + "'";
    }
}
