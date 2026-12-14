using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Compare
{
    /// <summary>Spreadsheet compare: pick two sheets or workbooks, list the differences. Excel thread.</summary>
    internal static class CompareController
    {
        private const int MaxRows = 25000;
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>
        /// The sheet to compare the active one against in the same workbook: a copy of it ("Calc PASTED", "Calc (2)",
        /// "Copy of Calc"; not a DELTAS sheet), else the sheet after it, else the one before.
        /// </summary>
        private static string SameBookOriginal(List<string> sheets, string active)
        {
            if (active == null) return sheets.FirstOrDefault();
            var copy = sheets.FirstOrDefault(s => !string.Equals(s, active, StringComparison.OrdinalIgnoreCase) &&
                                                  s.IndexOf(active, StringComparison.OrdinalIgnoreCase) >= 0 &&
                                                  !s.EndsWith(" DELTAS", StringComparison.OrdinalIgnoreCase));
            if (copy != null) return copy;
            int i = sheets.FindIndex(s => string.Equals(s, active, StringComparison.OrdinalIgnoreCase));
            if (i >= 0 && i + 1 < sheets.Count) return sheets[i + 1];
            return i > 0 ? sheets[i - 1] : sheets.FirstOrDefault(s => s != active);
        }

        /// <summary>Opens the picker, defaulting A to the active sheet and B to the same sheet in another open workbook.</summary>
        public static void Show()
        {
            var books = new List<CompareWindow.BookInfo>();
            foreach (Excel.Workbook wb in App.Workbooks)
            {
                var sheets = new List<string>();
                foreach (object s in wb.Worksheets) sheets.Add(((Excel.Worksheet)s).Name);
                books.Add(new CompareWindow.BookInfo { Name = wb.Name, Sheets = sheets });
            }
            if (books.Count == 0) return;
            var active = App.ActiveWorkbook?.Name;
            var activeSheet = (App.ActiveSheet as Excel.Worksheet)?.Name;
            // The other workbook most like the active one (most sheet names in common).
            var activeSheets = books.FirstOrDefault(b => b.Name == active)?.Sheets ?? new List<string>();
            // Only a workbook sharing sheet names counts (not an unrelated one, nor PERSONAL.XLSB).
            int Common(CompareWindow.BookInfo b) => b.Sheets.Count(s => activeSheets.Contains(s, StringComparer.OrdinalIgnoreCase));
            var other = books.Where(b => b.Name != active && Common(b) > 0)
                             .OrderByDescending(Common)
                             .FirstOrDefault();
            // The active workbook is usually the new version: compare it (revised) against another open one (original).
            // Otherwise compare the active sheet against a copy of it in the same workbook, or the next sheet.
            (string A, string SheetA, string B, string SheetB) defaults;
            if (other != null)
                defaults = (other.Name, other.Sheets.Contains(activeSheet) ? activeSheet : null, active, other.Sheets.Contains(activeSheet) ? activeSheet : null);
            else
                defaults = (active, SameBookOriginal(activeSheets, activeSheet), active, activeSheet);
            // Test runs: compare the other open workbook (original) with the active one (revised), all sheets, no dialog.
            if (!string.IsNullOrEmpty(Environment.GetEnvironmentVariable("CHEXCEL_COMPARE_DUMP")) && other != null)
            {
                Run(other.Name, null, active, null, true);
                return;
            }
            var owner = new IntPtr(App.Hwnd);
            UiThread.Post(() => CompareWindow.Open(owner, books, defaults));
        }

        /// <summary>Runs the comparison (sheet null = all sheets, matched by name) and shows the results.</summary>
        public static void Run(string bookA, string sheetA, string bookB, string sheetB, bool includeResults)
        {
            var sw = Stopwatch.StartNew();
            var wbA = App.Workbooks[bookA];
            var wbB = App.Workbooks[bookB];
            var pairs = new List<(string A, string B)>();
            var rows = new List<ResultRow>();
            var report = new CompareReport { BookA = bookA, BookB = bookB, PathA = DiskPath(wbA), PathB = DiskPath(wbB), IncludeResults = includeResults };
            if (sheetA != null && sheetB != null) pairs.Add((sheetA, sheetB));
            else
            {
                var namesA = Sheets(wbA);
                var namesB = Sheets(wbB);
                foreach (var n in namesA)
                {
                    var match = namesB.FirstOrDefault(x => string.Equals(x, n, StringComparison.OrdinalIgnoreCase));
                    if (match != null) pairs.Add((n, match));
                    else
                    {
                        rows.Add(SheetRow(n, "Sheet only in original", new NavTarget { Workbook = bookA, Sheet = n, Address = "A1" }));
                        report.Sheets.Add(new CompareReport.SheetPart { SheetA = n, Status = "Only in original" });
                    }
                }
                foreach (var n in namesB.Where(x => !namesA.Any(y => string.Equals(x, y, StringComparison.OrdinalIgnoreCase))))
                {
                    rows.Add(SheetRow(n, "Sheet only in revised", new NavTarget { Workbook = bookB, Sheet = n, Address = "A1" }));
                    report.Sheets.Add(new CompareReport.SheetPart { SheetB = n, Status = "Only in revised" });
                }
            }

            var counts = new Dictionary<DiffKind, int>();
            int done = 0;
            // Read every pair first so references to other sheets can be mapped through those sheets' row alignment.
            var contents = new List<(string A, string B, SheetContent CA, SheetContent CB)>();
            foreach (var (sa, sb) in pairs)
            {
                App.StatusBar = $"Chexcel: reading {sb} ({++done}/{pairs.Count})…";
                contents.Add((sa, sb, Read((Excel.Worksheet)wbA.Worksheets[sa]), Read((Excel.Worksheet)wbB.Worksheets[sb])));
            }
            var maps = new Dictionary<string, Dictionary<int, int>>(StringComparer.OrdinalIgnoreCase);
            var colMaps = new Dictionary<string, Dictionary<int, int>>(StringComparer.OrdinalIgnoreCase);
            if (sheetA == null)
                foreach (var c in contents)
                {
                    var (rm, cm, moved) = SheetDiff.Maps(c.CA, c.CB);
                    maps[c.B] = rm;
                    if (moved) colMaps[c.B] = cm;
                }
            Func<string, int, int?> other = (sheet, row) => maps.TryGetValue(sheet, out var m) ? SheetDiff.MapRow(m, row) : row;
            // Column references to other sheets only need mapping when columns moved on one of them.
            Func<string, int, int?> otherCols = colMaps.Count == 0 ? null
                : (Func<string, int, int?>)((sheet, col) => colMaps.TryGetValue(sheet, out var m) ? SheetDiff.MapRow(m, col) : col);

            done = 0;
            foreach (var (sa, sb, a, b) in contents)
            {
                App.StatusBar = $"Chexcel: comparing {sb} ({++done}/{contents.Count})…";
                var part = new CompareReport.SheetPart { SheetA = sa, SheetB = sb };
                report.Sheets.Add(part);
                List<CellDiff> diffs;
                try { diffs = SheetDiff.Compare(a, b, includeResults, other, otherCols); }
                catch (Exception ex) { Log.Error("Compare " + sa, ex); part.Status = "Not compared: " + ex.Message; continue; }
                foreach (var d in diffs)
                {
                    int w = CompareReport.Weight(d);
                    counts[d.Kind] = (counts.TryGetValue(d.Kind, out var c) ? c : 0) + w;
                    part.Counts[d.Kind] = (part.Counts.TryGetValue(d.Kind, out var pc) ? pc : 0) + w;
                    if (rows.Count >= MaxRows) { part.Omitted++; continue; }
                    string addrB, addrA, label;
                    if (d.Kind == DiffKind.ColumnInserted) { addrB = Columns(d.Col1, d.Col2); addrA = ""; label = d.After; }
                    else if (d.Kind == DiffKind.ColumnDeleted) { addrA = Columns(d.Col1, d.Col2); addrB = ""; label = d.Before; }
                    else
                    {
                        addrB = d.RowB > 0 ? Address(d.RowB, d.Col1, d.Col2) : "";
                        addrA = d.RowA > 0 ? Address(d.RowA, d.ColA1, d.ColA2) : "";
                        label = d.RowB > 0 ? RowLabel(b, d.RowB) : RowLabel(a, d.RowA);
                    }
                    string before = d.IsColumn ? "" : Shown(Clean(ToA1(d.Before, d.RowA, d.ColA1), bookA, bookB));
                    string after = d.IsColumn ? "" : Shown(Clean(ToA1(d.After, d.RowB, d.Col1), bookA, bookB));
                    // The edit itself: Before against the revised formula written for the original cell (so references that
                    // only moved with inserted or deleted rows line up), token by token.
                    string difference = "";
                    if (d.Kind == DiffKind.FormulaChanged)
                    {
                        string aligned = d.AfterAsOriginal != null ? Clean(ToA1(d.AfterAsOriginal, d.RowA, d.ColA1), bookA, bookB) : after;
                        difference = SheetDiff.FormulaDelta(before, aligned) ?? "";
                        if (difference.Length > 0 && aligned != after) difference += " (in the original's row numbers)";
                    }
                    string change = SheetDiff.Describe(d.Kind);
                    if (d.Kind == DiffKind.ResultChanged && IsError(after) && !IsError(before)) change = "Result → error";
                    if (d.Kind == DiffKind.RowMoved) { label = RowLabel(b, d.RowB); before = ""; after = ""; }
                    rows.Add(new ResultRow
                    {
                        Cells = new string[] { sb, change, addrB, addrA, label, before, after, difference },
                        Target = addrB.Length > 0 ? new NavTarget { Workbook = bookB, Sheet = sb, Address = addrB } : null,
                        Target2 = addrA.Length > 0 ? new NavTarget { Workbook = bookA, Sheet = sa, Address = addrA } : null,
                        Strong = d.Kind != DiffKind.ResultChanged,
                        NewError = change == "Result → error",
                    });
                    part.Lines.Add(new CompareReport.Line
                    {
                        Kind = d.Kind, Change = change, Revised = addrB, Original = addrA, Label = label, Before = before, After = after, Difference = difference,
                        Row = d.IsColumn ? 0 : d.RowB > 0 ? d.RowB : d.RowA, Col = d.Col1,
                    });
                }
            }
            if (sheetA == null)
            {
                var names = SheetDiff.CompareNames(Names(wbA), Names(wbB), (sheet, row) => maps.TryGetValue(sheet, out var m) ? SheetDiff.MapRow(m, row) : row,
                                                   otherCols);
                if (names.Count > 0)
                {
                    var part = new CompareReport.SheetPart { SheetA = "Defined names", SheetB = "Defined names" };
                    report.Sheets.Add(part);
                    foreach (var (name, fa, fb) in names)
                    {
                        string change = fa == null ? "Name added" : fb == null ? "Name removed" : "Name changed";
                        string before = fa == null ? "" : Clean(ToA1(fa, 1, 1), bookA, bookB), after = fb == null ? "" : Clean(ToA1(fb, 1, 1), bookA, bookB);
                        counts[DiffKind.NameChanged] = (counts.TryGetValue(DiffKind.NameChanged, out var c) ? c : 0) + 1;
                        part.Counts[DiffKind.NameChanged] = part.Count(DiffKind.NameChanged) + 1;
                        rows.Add(new ResultRow { Cells = new string[] { "(names)", change, name, name, "", before, after, "" }, Strong = true });
                        part.Lines.Add(new CompareReport.Line { Kind = DiffKind.NameChanged, Change = change, Revised = name, Original = name, Before = before, After = after });
                    }
                }
            }
            App.StatusBar = false;
            // Structural, formula and input changes first; then results that became errors; then other result changes.
            rows = rows.OrderByDescending(r => r.Strong).ThenByDescending(r => r.NewError).ToList();

            string summary = counts.Count == 0 && rows.Count == 0
                ? "No differences"
                : string.Join(", ", counts.OrderBy(k => k.Key).Select(k => SheetDiff.Describe(k.Key, k.Value)))
                  + (counts.Any(k => k.Key != DiffKind.NameChanged && k.Key != DiffKind.RowInserted && k.Key != DiffKind.RowDeleted
                                     && k.Key != DiffKind.RowMoved && k.Key != DiffKind.ColumnInserted && k.Key != DiffKind.ColumnDeleted)
                     ? " (cells counted one by one; the list groups each row's identical changes into one line)" : "");
            string what = sheetA != null ? $"{bookA} › {sheetA}  vs  {bookB} › {sheetB}" : $"{bookA}  vs  {bookB} (all sheets)";
            var dump = Environment.GetEnvironmentVariable("CHEXCEL_COMPARE_DUMP");
            if (!string.IsNullOrEmpty(dump))
            {
                // Test runs: what the window would list, as tab-separated text, then the report workbook.
                var lines = new List<string> { $"{what}. {summary}.", string.Join("\t", "Sheet", "Change", "Revised", "Original", "Row label", "Before", "After", "Difference") };
                lines.AddRange(rows.Select(r => string.Join("\t", r.Cells.Select(c => (c ?? "").Replace("\t", " ").Replace("\n", " ")))));
                System.IO.File.WriteAllLines(dump, lines, new System.Text.UTF8Encoding(false));
                try
                {
                    report.Write(App);
                    App.DisplayAlerts = false;
                    App.ActiveWorkbook.SaveAs(System.IO.Path.ChangeExtension(dump, ".xlsx"), Excel.XlFileFormat.xlOpenXMLWorkbook);
                    App.DisplayAlerts = true;
                }
                catch (Exception ex) { Log.Error("Compare dump report", ex); }
                Log.Info($"Compare dump: {dump}, {rows.Count:N0} rows, {sw.ElapsedMilliseconds} ms");
                return;
            }
            var owner = new IntPtr(App.Hwnd);
            var spec = new ResultSpec
            {
                Key = "compare",
                Title = "Compare",
                Subtitle = $"{what}. {summary}.",
                Columns = new[] { "Sheet", "Change", "Revised", "Original", "Row label", "Before", "After", "Difference" },
                Widths = new double[] { 110, 130, 90, 90, 180, 220, 220, 160 },
                Rows = rows,
                Hint = "↑↓ / F8: move · Enter: revised · Shift+Enter: original · type to filter",
                FollowSelection = true,
                FollowBothLabel = bookA != bookB ? "Sync original" : null,
                Actions = new List<ResultAction>
                {
                    new ResultAction
                    {
                        Label = "Comparison report",
                        NeedsSelection = false,
                        Run = _ => report.Write(App),
                    },
                },
            };
            UiThread.Post(() => ResultsWindow.Show(owner, spec));
        }

        /// <summary>Defined names (not Excel's internal ones) with what they refer to, in R1C1.</summary>
        private static Dictionary<string, string> Names(Excel.Workbook wb)
        {
            var d = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (Excel.Name n in wb.Names)
                {
                    string name = n.Name;
                    if (name.Contains("_xlfn.") || name.Contains("_xlpm.") || name.Contains("_FilterDatabase")) continue;
                    try { d[name] = (string)n.RefersToR1C1; } catch { }
                }
            }
            catch (Exception ex) { Log.Error("Compare names", ex); }
            return d;
        }

        private static bool IsError(string s) => !string.IsNullOrEmpty(s) && s[0] == '#' && s.EndsWith("!", StringComparison.Ordinal) || s == "#N/A" || s == "#NAME?";

        /// <summary>Numbers to 10 significant digits (the raw 15 read as noise); anything else as it is.</summary>
        private static string Shown(string s) =>
            double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var d) && !s.StartsWith("=")
                ? d.ToString("G10", System.Globalization.CultureInfo.InvariantCulture) : s;

        private static ResultRow SheetRow(string sheet, string what, NavTarget t) =>
            new ResultRow { Cells = new string[] { sheet, what, "", "", "", "", "", "" }, Target = t, Strong = true };

        private static List<string> Sheets(Excel.Workbook wb)
        {
            var l = new List<string>();
            foreach (object s in wb.Worksheets) l.Add(((Excel.Worksheet)s).Name);
            return l;
        }

        private static SheetContent Read(Excel.Worksheet ws)
        {
            var ur = Infrastructure.Used.Readable(ws);
            var s = new SheetContent { Name = ws.Name, Row0 = ur.Row, Col0 = ur.Column };
            object[,] values = Editing.CellSnapshot.As2D(ur.Value2);
            object raw;
            try { raw = ((dynamic)ur).Formula2R1C1; } catch { raw = ur.FormulaR1C1; }
            object[,] f = Editing.CellSnapshot.As2D(raw);
            int n = values.GetLength(0), m = values.GetLength(1);
            s.Values = new object[n, m];
            s.Formulas = new string[n, m];
            for (int i = 0; i < n; i++)
                for (int j = 0; j < m; j++)
                {
                    s.Values[i, j] = values[i + 1, j + 1];
                    if (f[i + 1, j + 1] is string t && t.StartsWith("=", StringComparison.Ordinal)) s.Formulas[i, j] = t;
                }
            return s;
        }

        private static string Columns(int c1, int c2) =>
            A1Area.ColumnName(c1) + ":" + A1Area.ColumnName(c2);

        /// <summary>The workbook's full path (or web address) for the report; null when never saved.</summary>
        private static string DiskPath(Excel.Workbook wb)
        {
            try { return string.IsNullOrEmpty(wb.Path) ? null : wb.FullName; }
            catch { return null; }
        }

        private static string Address(int row, int c1, int c2) =>
            c1 == c2 ? A1Area.ColumnName(c1) + row : A1Area.ColumnName(c1) + row + ":" + A1Area.ColumnName(c2) + row;

        private static string RowLabel(SheetContent s, int row)
        {
            int i = row - s.Row0;
            if (i < 0 || i >= s.Rows) return "";
            for (int j = 0; j < Math.Min(s.Cols, 30); j++)
                if (s.Formulas[i, j] == null && s.Values[i, j] is string t && t.Trim().Length > 1) return t.Trim();
            return "";
        }

        /// <summary>ConvertFormula qualifies other-sheet references with the active workbook's name: drop it again.</summary>
        private static string Clean(string f, string bookA, string bookB)
        {
            if (string.IsNullOrEmpty(f)) return f;
            foreach (var bk in new[] { bookA, bookB, App.ActiveWorkbook?.Name })
                if (!string.IsNullOrEmpty(bk)) f = f.Replace("'[" + bk + "]", "'").Replace("[" + bk + "]", "");
            return f;
        }

        /// <summary>Shows R1C1 formulas in A1 form relative to the given cell, for readability.</summary>
        private static string ToA1(string text, int row, int col)
        {
            if (string.IsNullOrEmpty(text) || !text.StartsWith("=", StringComparison.Ordinal) || row <= 0) return text;
            try { return (string)App.ConvertFormula(text, Excel.XlReferenceStyle.xlR1C1, Excel.XlReferenceStyle.xlA1, Type.Missing, App.Cells[row, col]); }
            catch { return text; }
        }
    }
}
