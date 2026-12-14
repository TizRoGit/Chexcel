using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>Small modelling utilities. Excel thread; cell edits are undoable with Ctrl+Z.</summary>
    internal static class Utilities
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        // ===================== Copy Sum =====================

        /// <summary>Copies the sum of the selection to the clipboard as a plain number.</summary>
        public static void CopySum()
        {
            if (!(App.Selection is Excel.Range sel)) return;
            double sum;
            try { sum = App.WorksheetFunction.Sum(sel); }
            catch (System.Runtime.InteropServices.COMException)
            {
                // SUM gives an error when a selected cell holds one (#N/A, #DIV/0!…): say so rather than fail.
                App.StatusBar = "Chexcel: no sum copied – the selection contains an error value.";
                return;
            }
            string text = sum.ToString("R", CultureInfo.CurrentCulture);
            System.Windows.Forms.Clipboard.SetText(text);
            App.StatusBar = $"Chexcel: copied sum {sum.ToString("#,##0.########", CultureInfo.CurrentCulture)} to the clipboard.";
        }

        // ===================== multiply / flip sign / IFERROR =====================

        public static void MultiplyBy()
        {
            object k = App.InputBox("Multiply the selected numbers and formulas by:", "Chexcel – multiply by", 1000, Type: 1);
            if (!(k is double factor)) return;
            Transform($"multiply by {factor}", (f, v) =>
            {
                string ks = factor.ToString("R", CultureInfo.InvariantCulture);
                if (f != null) return "=(" + f.Substring(1) + ")*" + ks;
                if (v is double d) return d * factor;
                return null;
            });
        }

        public static void FlipSign() => Transform("flip sign", (f, v) =>
        {
            if (f != null)
            {
                // Undo an earlier flip rather than stacking minus signs.
                if (f.StartsWith("=-(", StringComparison.Ordinal) && f.EndsWith(")", StringComparison.Ordinal) && Balanced(f.Substring(3, f.Length - 4)))
                    return "=" + f.Substring(3, f.Length - 4);
                return "=-(" + f.Substring(1) + ")";
            }
            if (v is double d) return -d;
            return null;
        });

        public static void WrapIfError() => Transform("wrap in IFERROR", (f, v) =>
        {
            if (f == null || f.StartsWith("=IFERROR(", StringComparison.OrdinalIgnoreCase)) return null;
            return "=IFERROR(" + f.Substring(1) + ",0)";
        });

        private static bool Balanced(string s)
        {
            int depth = 0;
            bool inString = false;
            foreach (char c in s)
            {
                if (c == '"') inString = !inString;
                if (inString) continue;
                if (c == '(') depth++;
                else if (c == ')' && --depth < 0) return false;
            }
            return depth == 0;
        }

        /// <summary>
        /// Applies <paramref name="change"/> (formula or null, value) → new content or null (leave) to each cell of the
        /// selection within the used range, writing area by area.
        /// </summary>
        private static void Transform(string what, Func<string, object, object> change)
        {
            if (!(App.ActiveSheet is Excel.Worksheet ws) || !(App.Selection is Excel.Range sel)) return;
            var target = sel.CountLarge <= 1 ? sel : App.Intersect(sel, Infrastructure.Used.Content(ws));
            if (target == null) return;
            var areas = target.Areas.Cast<Excel.Range>().ToList();
            if (areas.Sum(a => (long)a.CountLarge) > 1_000_000) { App.StatusBar = "Chexcel: selection too large."; return; }

            var updates = new List<(Excel.Range Area, object[,] Contents)>();
            int changed = 0;
            foreach (var area in areas)
            {
                var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(area));
                var values = CellSnapshot.As2D(area.Value2);
                int n = values.GetLength(0), m = values.GetLength(1);
                var contents = CellSnapshot.New(n, m);
                bool any = false;
                for (int i = 1; i <= n; i++)
                    for (int j = 1; j <= m; j++)
                    {
                        string f = formulas[i, j] is string s && s.StartsWith("=", StringComparison.Ordinal) ? s : null;
                        object next = change(f, values[i, j]);
                        contents[i, j] = next ?? (object)f ?? CellSnapshot.Constant(values[i, j]);
                        if (next != null) { any = true; changed++; }
                    }
                if (any) updates.Add((area, contents));
            }
            if (changed == 0) { App.StatusBar = $"Chexcel: nothing to {what} in the selection."; return; }
            if (updates.Any(u => HasArrayFormula(u.Area))) { App.StatusBar = "Chexcel: the selection contains array formulas; skipped."; return; }

            UndoManager.Record(what, updates.Select(u => u.Area));
            App.ScreenUpdating = false;
            try { foreach (var (area, contents) in updates) CellSnapshot.Write(area, contents); }
            finally { App.ScreenUpdating = true; }
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: {what}: {changed:N0} cells. Ctrl+Z to undo.";
        }

        private static bool HasArrayFormula(Excel.Range r)
        {
            try { return r.HasArray is bool b ? b : r.HasArray != null && !(r.HasArray is DBNull); }
            catch { return false; }
        }

        // ===================== Smart Fill =====================

        /// <summary>
        /// Fills the selected cell(s) right to the end of the timeline: the extent of the nearest row above that has
        /// data in the same column.
        /// </summary>
        public static void SmartFill()
        {
            if (!(App.ActiveSheet is Excel.Worksheet ws) || !(App.Selection is Excel.Range sel)) return;
            int r1 = sel.Row, r2 = sel.Row + sel.Rows.Count - 1, c = sel.Column + sel.Columns.Count - 1;
            int end = 0;
            for (int r = r1 - 1; r >= Math.Max(1, r1 - 50) && end == 0; r--)
            {
                var cell = (Excel.Range)ws.Cells[r, c];
                if (IsEmpty(cell)) continue;
                var next = (Excel.Range)ws.Cells[r, c + 1];
                if (IsEmpty(next)) continue;
                end = cell.End[Excel.XlDirection.xlToRight].Column;
            }
            if (end <= c)
            {
                App.StatusBar = "Chexcel: Smart Fill found no row above that continues to the right.";
                return;
            }
            var fill = ws.Range[ws.Cells[r1, sel.Column], ws.Cells[r2, end]];
            UndoManager.Record("Smart Fill", new Excel.Range[] { ws.Range[ws.Cells[r1, c + 1], ws.Cells[r2, end]] });
            fill.FillRight();
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: filled right to column {Formula.A1Area.ColumnName(end)}.";
        }

        private static bool IsEmpty(Excel.Range cell)
        {
            object v = cell.Value2;
            return v == null || (v is string s && s.Length == 0);
        }

        // ===================== sheets =====================

        private static readonly Dictionary<string, List<(string Sheet, Excel.XlSheetVisibility Was)>> Unhidden =
            new Dictionary<string, List<(string, Excel.XlSheetVisibility)>>(StringComparer.OrdinalIgnoreCase);

        public static void UnhideSheets()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            var list = new List<(string, Excel.XlSheetVisibility)>();
            foreach (object o in wb.Sheets)
            {
                dynamic s = o;
                var vis = (Excel.XlSheetVisibility)s.Visible;
                if (vis == Excel.XlSheetVisibility.xlSheetVisible) continue;
                try { s.Visible = Excel.XlSheetVisibility.xlSheetVisible; list.Add(((string)s.Name, vis)); }
                catch (Exception ex) { Log.Error("Unhide " + (string)s.Name, ex); }
            }
            if (list.Count == 0) { App.StatusBar = "Chexcel: no hidden sheets."; return; }
            Unhidden[wb.Name] = list;
            App.StatusBar = $"Chexcel: unhid {list.Count} sheet(s): {string.Join(", ", list.Select(x => x.Item1))}. Use Re-hide sheets to put them back.";
        }

        public static void RehideSheets()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            if (!Unhidden.TryGetValue(wb.Name, out var list)) { App.StatusBar = "Chexcel: nothing to re-hide (use Unhide sheets first)."; return; }
            int n = 0;
            foreach (var (name, was) in list)
            {
                try { ((dynamic)wb.Sheets[name]).Visible = was; n++; }
                catch (Exception ex) { Log.Error("Re-hide " + name, ex); }
            }
            Unhidden.Remove(wb.Name);
            App.StatusBar = $"Chexcel: re-hid {n} sheet(s).";
        }

        public static void ToggleGridlines()
        {
            var w = App.ActiveWindow;
            if (w == null) return;
            w.DisplayGridlines = !w.DisplayGridlines;
            App.StatusBar = "Chexcel: gridlines " + (w.DisplayGridlines ? "on." : "off.");
        }

        public static void ToggleR1C1()
        {
            bool r1c1 = App.ReferenceStyle == Excel.XlReferenceStyle.xlR1C1;
            App.ReferenceStyle = r1c1 ? Excel.XlReferenceStyle.xlA1 : Excel.XlReferenceStyle.xlR1C1;
            App.StatusBar = "Chexcel: " + (r1c1 ? "A1" : "R1C1") + " reference style.";
        }
    }
}
