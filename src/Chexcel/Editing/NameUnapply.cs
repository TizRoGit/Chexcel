using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Unapply names: every use of a range name in the active workbook's formulas is replaced by the cells it stands
    /// for (=Revenue*Growth → =Inputs!$C$5*Inputs!$C$9). The names themselves are kept (the Names manager can delete
    /// unused ones). Names that hold constants or formulas, or point at several areas or other workbooks, are left as
    /// they are. Undoable. Excel thread.
    /// </summary>
    internal static class NameUnapply
    {
        private const int MaxUndoCells = 20000;
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Run()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            var names = RangeNames(wb, out int skippedNames);
            if (names.Count == 0)
            {
                App.StatusBar = "Chexcel: this workbook has no range names to unapply" + (skippedNames > 0 ? $" ({skippedNames} names hold constants or formulas, which are kept)." : ".");
                return;
            }

            // Work out every change first, so the confirmation can say what will happen.
            var changes = new List<(Excel.Worksheet Sheet, int Row, int Col, string Formula)>();
            int arrays = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                var ur = Infrastructure.Used.Readable(ws);
                if (Convert.ToInt64(ur.CountLarge) > 5_000_000) { Log.Info("Unapply names: skipped huge sheet " + ws.Name); continue; }
                var f = CellSnapshot.As2D(CellSnapshot.GetFormula2(ur));
                int rows = f.GetLength(0), cols = f.GetLength(1);
                for (int r = 1; r <= rows; r++)
                    for (int c = 1; c <= cols; c++)
                    {
                        if (!(f[r, c] is string text) || !text.StartsWith("=", StringComparison.Ordinal)) continue;
                        string rewritten = NameRewrite.Rewrite(text, ws.Name, (sheet, name) => Lookup(names, ws.Name, sheet, name));
                        if (rewritten == text) continue;
                        var cell = (Excel.Range)ws.Cells[ur.Row + r - 1, ur.Column + c - 1];
                        if ((bool)cell.HasArray) { arrays++; continue; }
                        changes.Add((ws, ur.Row + r - 1, ur.Column + c - 1, rewritten));
                    }
            }
            if (changes.Count == 0)
            {
                App.StatusBar = "Chexcel: no formula uses a range name" + (arrays > 0 ? $" (except {arrays} legacy array formulas, left as they are)." : ".");
                return;
            }

            bool undo = changes.Count <= MaxUndoCells;
            if (App.Visible && App.Interactive)
            {
                var answer = System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                    $"Replace range names with cell references in {changes.Count:N0} formula{(changes.Count == 1 ? "" : "s")} " +
                    $"across {changes.Select(c => c.Sheet.Name).Distinct().Count()} sheet(s) of {wb.Name}?\n\n" +
                    $"{names.Count} range name(s) are unapplied. The names stay defined.\n" +
                    (skippedNames > 0 ? $"{skippedNames} name(s) holding constants or formulas are left in place.\n" : "") +
                    (arrays > 0 ? $"{arrays} legacy array formula(s) are left as they are.\n" : "") +
                    (undo ? "\nCtrl+Z undoes it." : "\nThis is too many cells to undo: save a copy first."),
                    "Chexcel – unapply names", System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Question);
                if (answer != System.Windows.Forms.DialogResult.OK) return;
            }

            if (undo) UndoManager.Record("unapply names", changes.Select(c => (Excel.Range)c.Sheet.Cells[c.Row, c.Col]));
            bool screen = App.ScreenUpdating;
            var calc = App.Calculation;
            App.ScreenUpdating = false;
            int done = 0;
            try
            {
                App.Calculation = Excel.XlCalculation.xlCalculationManual;
                foreach (var c in changes)
                {
                    var cell = (Excel.Range)c.Sheet.Cells[c.Row, c.Col];
                    try { CellSnapshot.Write(cell, OneCell(c.Formula)); done++; }
                    catch (Exception ex) { Log.Error("Unapply names at " + cell.Address[false, false], ex); }
                }
            }
            finally
            {
                App.Calculation = calc;
                App.ScreenUpdating = screen;
            }
            Log.Info($"Unapply names: {done} formulas rewritten, {names.Count} names");
            App.StatusBar = $"Chexcel: replaced range names with cell references in {done:N0} formulas." + (undo ? " Ctrl+Z undoes it." : "");
            if (undo) UndoManager.RegisterExcelUndo();
        }

        private static object[,] OneCell(string f)
        {
            var a = CellSnapshot.New(1, 1);
            a[1, 1] = f;
            return a;
        }

        /// <summary>Range names by "Sheet!Name" (sheet-scoped) or "Name" (workbook-scoped).</summary>
        private static Dictionary<string, NameRewrite.Target> RangeNames(Excel.Workbook wb, out int skipped)
        {
            skipped = 0;
            var map = new Dictionary<string, NameRewrite.Target>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Name n in wb.Names)
            {
                string full;
                string refersTo;
                try { full = n.Name; refersTo = n.RefersTo as string; } catch { continue; }
                if (full.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) || full.Contains("_FilterDatabase") || full.EndsWith("Print_Area", StringComparison.OrdinalIgnoreCase) || full.EndsWith("Print_Titles", StringComparison.OrdinalIgnoreCase))
                    continue;
                var t = NameRewrite.ParseTarget(refersTo);
                if (t == null) { skipped++; continue; }
                map[full] = t;
            }
            return map;
        }

        private static string Lookup(Dictionary<string, NameRewrite.Target> names, string formulaSheet, string qualifier, string name)
        {
            NameRewrite.Target t = null;
            if (qualifier != null) names.TryGetValue(qualifier + "!" + name, out t);
            else if (!names.TryGetValue(formulaSheet + "!" + name, out t)) names.TryGetValue(name, out t);
            if (t == null) return null;
            return string.Equals(t.Sheet, formulaSheet, StringComparison.OrdinalIgnoreCase)
                ? t.Address
                : SheetRef.Prefix("", t.Sheet, "", formulaSheet) + t.Address;
        }

    }
}
