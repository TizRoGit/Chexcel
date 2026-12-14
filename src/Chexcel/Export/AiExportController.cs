using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using ExcelDna.Integration;
using Chexcel.Dependencies;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Export
{
    /// <summary>
    /// Export for AI: reads the workbook (or the active sheet) from Excel, has <see cref="AiExport"/> write it as
    /// Markdown, saves the file next to the workbook and shows it in File Explorer. Nothing is sent anywhere. Excel thread.
    /// </summary>
    internal static class AiExportController
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;
        private const long MaxSheetCells = 5_000_000;
        /// <summary>Formula cells checked for references to empty cells, per formula group (big groups are sampled).</summary>
        private const int MaxCellsPerGroupCheck = 5000;

        /// <summary>Opens the options window.</summary>
        public static void Show()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) { App.StatusBar = "Chexcel: open a workbook first."; return; }
            string book = wb.Name, sheet = (App.ActiveSheet as Excel.Worksheet)?.Name;
            // Test runs (a dev Excel started with this variable set) export with the default options, no dialog.
            if (Environment.GetEnvironmentVariable("CHEXCEL_AIEXPORT_NODIALOG") == "1")
            {
                Run(book, null, new AiExportOptions());
                return;
            }
            var owner = Navigator.ActiveWindowHwnd();
            UiThread.Post(() => AiExportWindow.Open(owner, book, sheet));
        }

        /// <summary>Reads, writes and saves. sheetName null = every worksheet.</summary>
        public static void Run(string bookName, string sheetName, AiExportOptions options)
        {
            var sw = Stopwatch.StartNew();
            Excel.Workbook wb;
            try { wb = App.Workbooks[bookName]; }
            catch { App.StatusBar = $"Chexcel: {bookName} is no longer open."; return; }

            App.StatusBar = "Chexcel: indexing…";
            IndexManager.EnsureFresh();
            var data = Read(wb, sheetName);
            App.StatusBar = "Chexcel: writing the file…";
            string text = AiExport.Write(data, options);

            string path = OutputPath(wb, sheetName);
            try { File.WriteAllText(path, text, new UTF8Encoding(false)); }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                Log.Info($"Export for AI: cannot write {path} ({ex.Message}); saving to Documents");
                path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), Path.GetFileName(path));
                File.WriteAllText(path, text, new UTF8Encoding(false));
            }
            int tokens = AiExport.EstimateTokens(text);
            Log.Info($"Export for AI: {path}, {text.Length:N0} chars, ~{tokens:N0} tokens, {sw.ElapsedMilliseconds} ms");
            App.StatusBar = false;

            if (Environment.GetEnvironmentVariable("CHEXCEL_AIEXPORT_NODIALOG") == "1") return;
            try { Process.Start("explorer.exe", $"/select,\"{path}\""); } catch (Exception ex) { Log.Error("Show export in folder", ex); }
            var excel = Navigator.ActiveWindowHwnd();
            string msg = $"Saved {Path.GetFileName(path)} (about {tokens:N0} tokens).";
            if (tokens > 150_000) msg += " That is large for some AI tools: try one sheet, or Values: none.";
            UiThread.Post(() => Toast.Show(excel, msg, 6));
        }

        private static string OutputPath(Excel.Workbook wb, string sheetName)
        {
            string name = Path.GetFileNameWithoutExtension(wb.Name);
            string file = (sheetName == null ? name : $"{name} - {sheetName}") + " - for AI.md";
            foreach (char c in Path.GetInvalidFileNameChars()) file = file.Replace(c, '_');
            string folder = null;
            try { folder = wb.Path; } catch { }
            // Unsaved workbooks and ones opened from the web (OneDrive, SharePoint) have no local folder.
            if (string.IsNullOrEmpty(folder) || folder.Contains("://") || !Directory.Exists(folder))
                folder = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            return Path.Combine(folder, file);
        }

        // ---------------- reading ----------------

        private static AiWorkbook Read(Excel.Workbook wb, string onlySheet)
        {
            string book = wb.Name;
            var d = new AiWorkbook
            {
                Name = book,
                // The file name only: no folder, user or machine details.
                ExcelVersion = SafeGet(() => $"{App.Version} (build {App.Build})"),
                Calculation = SafeGet(() => App.Calculation == Excel.XlCalculation.xlCalculationManual ? "manual"
                                          : App.Calculation == Excel.XlCalculation.xlCalculationSemiautomatic ? "automatic except data tables" : "automatic"),
                Scope = onlySheet == null ? "whole workbook" : $"sheet {onlySheet} only",
                Producer = $"Chexcel {AddIn.Version}",
            };

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (onlySheet == null || string.Equals(ws.Name, onlySheet, StringComparison.OrdinalIgnoreCase))
                {
                    App.StatusBar = $"Chexcel: reading {ws.Name}…";
                    d.Sheets.Add(ReadSheet(book, ws));
                }
                // Tables are listed whatever the scope: they explain structured references.
                try
                {
                    foreach (Excel.ListObject lo in ws.ListObjects)
                    {
                        var cols = new List<string>();
                        foreach (Excel.ListColumn lc in lo.ListColumns) cols.Add(lc.Name);
                        d.Tables.Add($"{lo.Name} on {AiExport.SheetRef(ws.Name)}!{lo.Range.Address[false, false]}, columns: " +
                                     string.Join(", ", cols.Take(40)) + (cols.Count > 40 ? $" and {cols.Count - 40} more" : ""));
                    }
                }
                catch (Exception ex) { Log.Info($"Export for AI: tables on {ws.Name}: {ex.Message}"); }
            }

            // " → value" for a name that refers to one cell, so a name pointing at the wrong cell shows a wrong value.
            string NameValue(Excel.Name n)
            {
                try
                {
                    Excel.Range r = n.RefersToRange;
                    if (r == null || r.CountLarge != 1) return "";
                    switch (r.Value2)
                    {
                        case double v: return " → " + AiExport.Num(v);
                        case bool b: return b ? " → TRUE" : " → FALSE";
                        case string t when t.Length > 0: return " → \"" + (t.Length > 60 ? t.Substring(0, 60) + "…" : t) + "\"";
                        default: return "";
                    }
                }
                catch { return ""; }
            }

            try
            {
                foreach (Excel.Name n in wb.Names)
                {
                    string name = n.Name;
                    if (name.Contains("_xlfn.") || name.Contains("_xlpm.") || name.Contains("_FilterDatabase")) continue;
                    d.Names.Add($"{name} = {n.RefersTo}{NameValue(n)}" + (n.Visible ? "" : " (hidden)"));
                    if (d.Names.Count >= 1000) { d.Names.Add("… more names not listed"); break; }
                }
            }
            catch (Exception ex) { Log.Info($"Export for AI: names: {ex.Message}"); }

            try
            {
                if (wb.LinkSources(Excel.XlLink.xlExcelLinks) is Array links)
                    foreach (var l in links) if (l is string s) d.ExternalLinks.Add(s);
            }
            catch (Exception ex) { Log.Info($"Export for AI: links: {ex.Message}"); }

            AddEmptyReferenceFlags(book, d);
            return d;
        }

        private static AiSheet ReadSheet(string book, Excel.Worksheet ws)
        {
            var s = new AiSheet { Name = ws.Name };
            try
            {
                var vis = ws.Visible;
                s.Visibility = vis == Excel.XlSheetVisibility.xlSheetVisible ? "visible" : vis == Excel.XlSheetVisibility.xlSheetHidden ? "hidden" : "very hidden";
            }
            catch { }

            var ur = Infrastructure.Used.Readable(ws);
            int r0 = ur.Row, c0 = ur.Column, nr = ur.Rows.Count, nc = ur.Columns.Count;
            if ((long)nr * nc > MaxSheetCells)
            {
                s.SkippedBecause = $"its used range {ur.Address[false, false]} is over {MaxSheetCells:N0} cells";
                return s;
            }
            s.Row0 = r0; s.Col0 = c0;
            s.Values = Editing.CellSnapshot.As2D(ur.Value2);
            s.Formulas = Editing.CellSnapshot.As2D(Editing.CellSnapshot.GetFormula2(ur));
            s.R1C1 = Editing.CellSnapshot.As2D(GetFormula2R1C1(ur));

            // Number formats: one call per row when the row is uniform, else per cell, cached.
            var rowFormat = new Dictionary<int, string>();
            var cellFormat = new Dictionary<(int, int), string>();
            s.NumberFormat = (r, c) =>
            {
                if (!rowFormat.TryGetValue(r, out var rf))
                {
                    rf = ws.Range[ws.Cells[r, c0], ws.Cells[r, c0 + nc - 1]].NumberFormat as string;
                    rowFormat[r] = rf;
                }
                if (rf != null) return rf;
                if (!cellFormat.TryGetValue((r, c), out var cf)) cellFormat[(r, c)] = cf = ((Excel.Range)ws.Cells[r, c]).NumberFormat as string;
                return cf;
            };

            var mask = IndexManager.Index.ReferencedCells(book, ws.Name, A1Area.FromRange(r0, c0, r0 + nr - 1, c0 + nc - 1));
            s.IsReferenced = (r, c) => mask.Get(r, c);

            s.HiddenRows = new HashSet<int>();
            s.HiddenCols = new HashSet<int>();
            try
            {
                // Visible cells of the used range's first column (rows) and first row (columns): the rest are hidden.
                Hidden(ws.Range[ws.Cells[r0, c0], ws.Cells[r0 + nr - 1, c0]], r0, r0 + nr - 1, true, s.HiddenRows);
                Hidden(ws.Range[ws.Cells[r0, c0], ws.Cells[r0, c0 + nc - 1]], c0, c0 + nc - 1, false, s.HiddenCols);
            }
            catch (Exception ex) { Log.Info($"Export for AI: hidden rows on {ws.Name}: {ex.Message}"); }

            ReadSpills(ws, s);

            try
            {
                if (ws.CircularReference is Excel.Range circ)
                    s.ExtraFlags.Add((AiExport.FlagCircular, $"{AiExport.SheetRef(ws.Name)}!{circ.Address[false, false]} is part of a circular reference (Excel reports one cell per sheet)."));
            }
            catch { }
            return s;
        }

        /// <summary>Hidden rows (or columns) of a one-column (or one-row) range, from its visible cells.</summary>
        private static void Hidden(Excel.Range line, int first, int last, bool rows, ISet<int> into)
        {
            var visible = new HashSet<int>();
            Excel.Range vis = null;
            try { vis = line.SpecialCells(Excel.XlCellType.xlCellTypeVisible); }
            catch { /* no visible cells: all hidden */ }
            if (vis != null)
                foreach (Excel.Range area in vis.Areas)
                {
                    int a = rows ? area.Row : area.Column, k = rows ? area.Rows.Count : area.Columns.Count;
                    for (int i = a; i < a + k; i++) visible.Add(i);
                }
            for (int i = first; i <= last; i++) if (!visible.Contains(i)) into.Add(i);
        }

        /// <summary>
        /// Dynamic-array formulas. A spilled cell holds a value but no formula, so ask Excel about value cells just
        /// right of or below a formula (or below/right of a cell already found to be spilled); few cells, few calls.
        /// </summary>
        private static void ReadSpills(Excel.Worksheet ws, AiSheet s)
        {
            int n = s.Values.GetLength(0), m = s.Values.GetLength(1);
            int vb0 = s.Values.GetLowerBound(0), vb1 = s.Values.GetLowerBound(1), fb0 = s.Formulas.GetLowerBound(0), fb1 = s.Formulas.GetLowerBound(1);
            bool IsFormula(int i, int j) => s.Formulas[fb0 + i, fb1 + j] is string f && f.StartsWith("=");
            bool HasValue(int i, int j) => s.Values[vb0 + i, vb1 + j] != null && !IsFormula(i, j);
            var spilled = new bool[n, m];
            var anchors = new HashSet<(int, int)>();
            int calls = 0;
            for (int i = 0; i < n && calls < 20000; i++)
                for (int j = 0; j < m && calls < 20000; j++)
                {
                    if (spilled[i, j] || !HasValue(i, j)) continue;
                    bool next = (j > 0 && (IsFormula(i, j - 1) || spilled[i, j - 1])) || (i > 0 && (IsFormula(i - 1, j) || spilled[i - 1, j]));
                    if (!next) continue;
                    calls++;
                    try
                    {
                        var cell = (Excel.Range)ws.Cells[s.Row0 + i, s.Col0 + j];
                        if (!(Prop(cell, "HasSpill") is bool has) || !has) continue;
                        var parent = (Excel.Range)Prop(cell, "SpillParent");
                        if (!anchors.Add((parent.Row, parent.Column))) continue;
                        var sp = (Excel.Range)Prop(parent, "SpillingToRange");
                        int r1 = sp.Row, c1 = sp.Column, r2 = r1 + sp.Rows.Count - 1, c2 = c1 + sp.Columns.Count - 1;
                        s.Spills.Add((parent.Row, parent.Column, r1, c1, r2, c2));
                        for (int r = Math.Max(r1, s.Row0); r <= r2 && r - s.Row0 < n; r++)
                            for (int c = Math.Max(c1, s.Col0); c <= c2 && c - s.Col0 < m; c++) spilled[r - s.Row0, c - s.Col0] = true;
                    }
                    catch { }
                }
        }

        private static object Prop(object o, string name) => o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null);

        /// <summary>
        /// Single-cell references that land on an empty cell, per formula group (one flag per group, with examples).
        /// Only for references into the exported sheets of this workbook.
        /// </summary>
        private static void AddEmptyReferenceFlags(string book, AiWorkbook d)
        {
            var sheets = d.Sheets.Where(x => x.Values != null).ToDictionary(x => x.Name, StringComparer.OrdinalIgnoreCase);
            bool IsEmpty(AiSheet t, int r, int c)
            {
                int i = r - t.Row0, j = c - t.Col0;
                if (i < 0 || j < 0 || i >= t.Values.GetLength(0) || j >= t.Values.GetLength(1)) return true;
                var v = t.Values[t.Values.GetLowerBound(0) + i, t.Values.GetLowerBound(1) + j];
                bool formula = t.Formulas?[t.Formulas.GetLowerBound(0) + i, t.Formulas.GetLowerBound(1) + j] is string f && f.StartsWith("=");
                return !formula && (v == null || (v is string str && str.Length == 0));
            }

            foreach (var s in d.Sheets.Where(x => x.Values != null))
            {
                // A spilled-over cell is not empty.
                foreach (var g in IndexManager.Index.Groups(book, s.Name))
                {
                    var examples = new List<string>();
                    int count = 0;
                    var refs = g.Refs.Where(t => t.SheetLast == null && string.Equals(t.Book, book, StringComparison.OrdinalIgnoreCase)
                                                 && sheets.ContainsKey(t.Sheet ?? "")).ToList();
                    if (refs.Count == 0) continue;
                    foreach (var (row, col) in g.AllCells().Take(MaxCellsPerGroupCheck))
                        foreach (var t in refs)
                        {
                            A1Area a;
                            try { a = t.AreaFor(row, col); } catch { continue; }
                            if (!a.IsSingleCell || a.Row1 < 1 || a.Col1 < 1) continue;
                            var target = sheets[t.Sheet];
                            if (!IsEmpty(target, a.Row1, a.Col1) || InSpill(target, a.Row1, a.Col1)) continue;
                            count++;
                            string where = string.Equals(t.Sheet, s.Name, StringComparison.OrdinalIgnoreCase) ? "" : AiExport.SheetRef(t.Sheet) + "!";
                            string example = $"{A1Area.ColumnName(col)}{row} uses {where}{A1Area.ColumnName(a.Col1)}{a.Row1}";
                            if (examples.Count < 3 && !examples.Contains(example)) examples.Add(example);
                        }
                    if (count == 0) continue;
                    string first = $"{A1Area.ColumnName(g.RepCol)}{g.RepRow}";
                    s.ExtraFlags.Add((AiExport.FlagEmptyRefs,
                        $"{AiExport.SheetRef(s.Name)}!{first} ({g.RepFormula}, {AiExport.Count(g.Cells, "cell")} with this formula): {AiExport.Count(count, "reference")} to empty cells, e.g. {string.Join("; ", examples)}"));
                }
            }
        }

        private static bool InSpill(AiSheet s, int r, int c) => s.Spills.Any(x => r >= x.R1 && r <= x.R2 && c >= x.C1 && c <= x.C2);

        private static object GetFormula2R1C1(Excel.Range rng)
        {
            try { return rng.GetType().InvokeMember("Formula2R1C1", BindingFlags.GetProperty, null, rng, null); }
            catch { return rng.FormulaR1C1; }
        }

        private static T SafeGet<T>(Func<T> f)
        {
            try { return f(); } catch { return default; }
        }
    }
}
