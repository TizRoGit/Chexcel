using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// The exact contents of a rectangular range as an array that can be written back with Range.Formula2:
    /// formulas as their Formula2 text, constants as raw values (text that Excel would re-interpret is
    /// protected with a leading apostrophe), blanks as null. Excel thread only.
    /// </summary>
    internal sealed class CellSnapshot
    {
        public string Book { get; private set; }
        public string Sheet { get; private set; }
        public int Row { get; private set; }
        public int Col { get; private set; }
        public int Rows { get; private set; }
        public int Cols { get; private set; }
        /// <summary>1-based [Rows, Cols] array ready for Range.Formula2.</summary>
        public object[,] Contents { get; private set; }

        public static CellSnapshot Take(Excel.Range rng)
        {
            var ws = (Excel.Worksheet)rng.Worksheet;
            var s = new CellSnapshot
            {
                Book = ((Excel.Workbook)ws.Parent).Name,
                Sheet = ws.Name,
                Row = rng.Row,
                Col = rng.Column,
                Rows = rng.Rows.Count,
                Cols = rng.Columns.Count,
            };
            var formulas = As2D(GetFormula2(rng));
            var values = As2D(rng.Value2);
            var arr = New(s.Rows, s.Cols);
            for (int r = 1; r <= s.Rows; r++)
            {
                for (int c = 1; c <= s.Cols; c++)
                {
                    var f = formulas[r, c] as string;
                    if (f != null && f.StartsWith("=", StringComparison.Ordinal)) { arr[r, c] = f; continue; }
                    arr[r, c] = Constant(values[r, c]);
                }
            }
            s.Contents = arr;
            return s;
        }

        /// <summary>Converts a constant to something Range.Formula2 will store unchanged.</summary>
        internal static object Constant(object v)
        {
            switch (v)
            {
                case null: return null;
                case ExcelEmpty _: return null;
                case string text:
                    if (text.Length == 0) return null;
                    char c = text[0];
                    bool risky = c == '=' || c == '+' || c == '-' || c == '@' || c == '\'' ||
                                 double.TryParse(text, NumberStyles.Any, CultureInfo.CurrentCulture, out _) ||
                                 DateTime.TryParse(text, CultureInfo.CurrentCulture, DateTimeStyles.None, out _) ||
                                 text.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || text.Equals("FALSE", StringComparison.OrdinalIgnoreCase);
                    return risky ? "'" + text : text;
                case int errorCode: return Explorer.ValueFormatter.ErrorText(errorCode);
                default: return v; // double, bool
            }
        }

        /// <summary>Writes the snapshot (or any array of the same shape) into a range with one COM call.</summary>
        public static void Write(Excel.Range rng, object[,] contents)
        {
            try
            {
                rng.GetType().InvokeMember("Formula2", BindingFlags.SetProperty, null, rng, new object[] { contents });
            }
            catch
            {
                // Fallback: cell by cell (e.g. when the range overlaps a spill or legacy array formula).
                int rows = contents.GetLength(0), cols = contents.GetLength(1);
                for (int r = 1; r <= rows; r++)
                    for (int c = 1; c <= cols; c++)
                    {
                        var cell = (Excel.Range)rng.Cells[r, c];
                        try { cell.GetType().InvokeMember("Formula2", BindingFlags.SetProperty, null, cell, new[] { contents[r, c] ?? (object)"" }); }
                        catch (Exception ex) { Log.Error($"Write failed at {cell.Address[false, false]}", ex); }
                    }
            }
        }

        public Excel.Range RangeIn(Excel.Application app)
        {
            var ws = (Excel.Worksheet)app.Workbooks[Book].Worksheets[Sheet];
            return ws.Range[ws.Cells[Row, Col], ws.Cells[Row + Rows - 1, Col + Cols - 1]];
        }

        internal static object GetFormula2(Excel.Range rng)
        {
            try { return rng.GetType().InvokeMember("Formula2", BindingFlags.GetProperty, null, rng, null); }
            catch { return rng.Formula; }
        }

        internal static object[,] As2D(object v)
        {
            if (v is object[,] a) return a;
            var one = New(1, 1);
            one[1, 1] = v;
            return one;
        }

        internal static object[,] New(int rows, int cols) =>
            (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
    }

    /// <summary>
    /// Undo for Chexcel edits. Excel clears its own undo stack when a macro changes cells, so each edit
    /// snapshots what it overwrites and registers Application.OnUndo, making Ctrl+Z (and Undo Chexcel) restore it.
    /// </summary>
    internal static class UndoManager
    {
        private const int MaxEntries = 20;
        private static readonly List<(string Description, Action Restore)> Stack = new List<(string, Action)>();

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>Records the state of the ranges about to be changed. Call before writing.</summary>
        public static void Record(string description, IEnumerable<Excel.Range> ranges)
        {
            var snaps = new List<CellSnapshot>();
            foreach (var r in ranges) snaps.Add(CellSnapshot.Take(r));
            RecordAction(description, () =>
            {
                foreach (var snap in snaps)
                {
                    try { CellSnapshot.Write(snap.RangeIn(App), snap.Contents); }
                    catch (Exception ex) { Log.Error("Undo restore failed", ex); }
                }
            });
        }

        /// <summary>Records a custom restore step (e.g. formats). Call before changing anything.</summary>
        public static void RecordAction(string description, Action restore)
        {
            Stack.Add((description, restore));
            if (Stack.Count > MaxEntries) Stack.RemoveAt(0);
        }

        /// <summary>Joins the last <paramref name="count"/> recorded steps into one (undone together, newest first).</summary>
        public static void MergeLast(int count, string description)
        {
            if (count < 2 || Stack.Count < count) return;
            var parts = Stack.GetRange(Stack.Count - count, count);
            Stack.RemoveRange(Stack.Count - count, count);
            Stack.Add((description, () => { for (int i = parts.Count - 1; i >= 0; i--) parts[i].Restore(); }));
        }

        /// <summary>Call at the very end of the macro that made the change, so Excel's Undo calls back into Chexcel.</summary>
        public static void RegisterExcelUndo()
        {
            if (Stack.Count == 0) return;
            try { App.OnUndo("Undo " + Stack[Stack.Count - 1].Description, "Chexcel_Undo"); }
            catch (Exception ex) { Log.Error("OnUndo failed", ex); }
        }

        public static void Undo()
        {
            if (Stack.Count == 0)
            {
                App.StatusBar = "Chexcel: nothing to undo.";
                return;
            }
            var (description, restore) = Stack[Stack.Count - 1];
            Stack.RemoveAt(Stack.Count - 1);
            try { App.ScreenUpdating = false; restore(); }
            catch (Exception ex) { Log.Error("Undo failed", ex); }
            finally { App.ScreenUpdating = true; }
            App.StatusBar = "Chexcel: undid " + description + ".";
            RegisterExcelUndo(); // allow undoing further back with Ctrl+Z
        }
    }
}
