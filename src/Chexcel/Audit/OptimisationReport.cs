using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Audit
{
    /// <summary>
    /// Optimisation report: a sheet at the front of the workbook (like the Index) with one row per worksheet showing
    /// what slows a model down or bloats the file: volatile formulas as a share of all formulas, conditional
    /// formatting rules, and unused space in the used range (rows and columns past the last cell with content, which
    /// Excel still saves and scans). Figures over the usual warning levels are shaded. Run again to refresh. Excel thread.
    /// </summary>
    internal static class OptimisationReport
    {
        private const string Marker = "Chx_OptimisationReport";
        private const long MaxScanCells = 8_000_000;

        // Volatile functions recalculate on every change anywhere in the workbook.
        private static readonly Regex Volatile = new Regex(@"(?<![A-Za-z0-9_.])(OFFSET|INDIRECT|NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|CELL|INFO)\s*\(",
                                                           RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex Strings = new Regex("\"(?:[^\"]|\"\")*\"", RegexOptions.Compiled);

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        internal sealed class SheetStats
        {
            public string Sheet;
            public long Formulas, VolatileFormulas;
            public Dictionary<string, int> VolatileByFunction = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            public int CfRules;
            public string UsedRange = "", LastCell = "";
            public long UsedCells, UnusedRows, UnusedCols, UnusedCells;
            public bool Partial;
            public double VolatilePct => Formulas == 0 ? 0 : (double)VolatileFormulas / Formulas;
            public double UnusedPct => UsedCells == 0 ? 0 : (double)UnusedCells / UsedCells;
        }

        public static void Run()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            if (wb.ProtectStructure) { App.StatusBar = "Chexcel: the workbook structure is protected; unprotect it to add the report sheet."; return; }
            var report = Existing(wb);
            var stats = new List<SheetStats>();
            int n = 0, total = wb.Worksheets.Count;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                n++;
                if (report != null && ws.Name == report.Name) continue;
                App.StatusBar = $"Chexcel: measuring {ws.Name} ({n}/{total})…";
                try { stats.Add(Measure(ws)); }
                catch (Exception ex) { Log.Error("Optimisation report: " + ws.Name, ex); }
            }
            App.StatusBar = false;
            Write(wb, report, stats);
        }

        internal static SheetStats Measure(Excel.Worksheet ws)
        {
            var s = new SheetStats { Sheet = ws.Name };
            try { s.CfRules = ws.Cells.FormatConditions.Count; } catch { }
            var ur = ws.UsedRange;
            int r0 = ur.Row, c0 = ur.Column, rows = ur.Rows.Count, cols = ur.Columns.Count;
            s.UsedRange = ur.Address[false, false];
            s.UsedCells = (long)rows * cols;

            // Last cell that holds anything (a value or formula); formats alone don't count.
            int lastRow = r0 - 1, lastCol = c0 - 1;
            var byRows = ur.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious);
            var byCols = ur.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious);
            if (byRows != null) lastRow = byRows.Row;
            if (byCols != null) lastCol = byCols.Column;
            int urLastRow = r0 + rows - 1, urLastCol = c0 + cols - 1;
            if (byRows == null) { s.UnusedRows = rows; s.UnusedCols = cols; s.UnusedCells = s.UsedCells; s.LastCell = "(empty)"; }
            else
            {
                s.UnusedRows = Math.Max(0, urLastRow - lastRow);
                s.UnusedCols = Math.Max(0, urLastCol - lastCol);
                s.UnusedCells = s.UsedCells - (long)(lastRow - r0 + 1) * (lastCol - c0 + 1);
                s.LastCell = Formula.A1Area.ColumnName(lastCol) + lastRow;
            }

            // Formulas and volatile functions, over the part with content.
            if (byRows == null) return s;
            var content = ws.Range[ws.Cells[r0, c0], ws.Cells[lastRow, lastCol]];
            long cells = (long)(lastRow - r0 + 1) * (lastCol - c0 + 1);
            if (cells > MaxScanCells)
            {
                s.Partial = true;
                try { s.Formulas = Convert.ToInt64(content.SpecialCells(Excel.XlCellType.xlCellTypeFormulas).CountLarge); } catch { }
                return s;
            }
            int chunk = Math.Max(1, 1_000_000 / Math.Max(1, lastCol - c0 + 1));
            for (int top = r0; top <= lastRow; top += chunk)
            {
                int bottom = Math.Min(lastRow, top + chunk - 1);
                var block = ws.Range[ws.Cells[top, c0], ws.Cells[bottom, lastCol]];
                if (block.HasFormula is bool hf && !hf) continue;
                var f = Editing.CellSnapshot.As2D(Editing.CellSnapshot.GetFormula2(block));
                foreach (var o in f)
                {
                    if (!(o is string text) || text.Length < 2 || text[0] != '=') continue;
                    s.Formulas++;
                    var matches = Volatile.Matches(Strings.Replace(text, "\"\""));
                    if (matches.Count == 0) continue;
                    s.VolatileFormulas++;
                    foreach (var fn in matches.Cast<Match>().Select(m => m.Groups[1].Value.ToUpperInvariant()).Distinct())
                        s.VolatileByFunction[fn] = (s.VolatileByFunction.TryGetValue(fn, out var k) ? k : 0) + 1;
                }
            }
            return s;
        }

        private static void Write(Excel.Workbook wb, Excel.Worksheet report, List<SheetStats> stats)
        {
            bool created = report == null;
            var active = App.ActiveSheet;
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try
            {
                if (created)
                {
                    report = (Excel.Worksheet)wb.Worksheets.Add(Before: wb.Sheets[1]);
                    report.Name = UniqueName(wb, "Optimisation");
                    var name = wb.Names.Add(Marker, "=" + Quote(report.Name) + "!$A$1");
                    name.Visible = false;
                }
                else ((Excel.Range)report.Cells).Clear();

                report.Range["B2"].Value2 = "Optimisation report";
                report.Range["B2"].Font.Bold = true;
                report.Range["B2"].Font.Size = 14;
                report.Range["B3"].Value2 = $"{wb.Name} · {DateTime.Now:d MMM yyyy HH:mm} · shaded figures are worth a look";
                report.Range["B3"].Font.Italic = true;
                report.Range["B3"].Font.Color = 0x595959;

                string[] heads = { "#", "Sheet", "Formulas", "Volatile formulas", "Volatile %", "Volatile functions", "Conditional format rules", "Used range", "Last cell with content", "Empty rows in used range", "Empty columns in used range", "Unused share of used range" };
                const int hr = 5;
                for (int i = 0; i < heads.Length; i++) ((Excel.Range)report.Cells[hr, 2 + i]).Value2 = heads[i];
                var header = report.Range[report.Cells[hr, 2], report.Cells[hr, 1 + heads.Length]];
                header.Font.Bold = true;
                header.WrapText = true;
                header.VerticalAlignment = Excel.XlVAlign.xlVAlignBottom;
                header.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle = Excel.XlLineStyle.xlContinuous;

                var data = Editing.CellSnapshot.New(Math.Max(1, stats.Count), heads.Length);
                for (int i = 0; i < stats.Count; i++)
                {
                    var s = stats[i];
                    data[i + 1, 1] = i + 1;
                    data[i + 1, 2] = Formula.CellText.Literal(s.Sheet); // from the workbook: literal text only
                    data[i + 1, 3] = (double)s.Formulas;
                    data[i + 1, 4] = s.Partial ? (object)"not scanned (very large)" : (double)s.VolatileFormulas;
                    data[i + 1, 5] = s.Partial ? null : (object)s.VolatilePct;
                    data[i + 1, 6] = string.Join(", ", s.VolatileByFunction.OrderByDescending(k => k.Value).Select(k => $"{k.Key} ×{k.Value:N0}"));
                    data[i + 1, 7] = (double)s.CfRules;
                    data[i + 1, 8] = s.UsedRange;
                    data[i + 1, 9] = s.LastCell;
                    data[i + 1, 10] = (double)s.UnusedRows;
                    data[i + 1, 11] = (double)s.UnusedCols;
                    data[i + 1, 12] = s.UnusedPct;
                }
                int first = hr + 1, last = hr + stats.Count;
                if (stats.Count > 0)
                {
                    var body = report.Range[report.Cells[first, 2], report.Cells[last, 1 + heads.Length]];
                    body.Value2 = data;
                    for (int i = 0; i < stats.Count; i++)
                    {
                        var link = (Excel.Range)report.Cells[first + i, 3];
                        report.Hyperlinks.Add(link, "", Quote(stats[i].Sheet) + "!A1", "Go to " + stats[i].Sheet);
                    }
                    Col(report, 4, first, last).NumberFormat = "#,##0";
                    Col(report, 5, first, last).NumberFormat = "#,##0";
                    Col(report, 6, first, last).NumberFormat = "0.0%";
                    Col(report, 8, first, last).NumberFormat = "#,##0";
                    Col(report, 11, first, last).NumberFormat = "#,##0";
                    Col(report, 12, first, last).NumberFormat = "#,##0";
                    Col(report, 13, first, last).NumberFormat = "0%";

                    // Shade the figures worth a look.
                    var amber = 0x9CE1FF; // BGR of RGB(255,225,156)
                    for (int i = 0; i < stats.Count; i++)
                    {
                        var s = stats[i];
                        int r = first + i;
                        if (!s.Partial && s.VolatilePct > 0.05) Shade(report, r, 6, amber);
                        if (s.CfRules > 50) Shade(report, r, 8, amber);
                        if (s.UnusedRows > 1000) Shade(report, r, 11, amber);
                        if (s.UnusedCols > 50) Shade(report, r, 12, amber);
                    }

                    // Totals.
                    int tr = last + 1;
                    ((Excel.Range)report.Cells[tr, 3]).Value2 = "Workbook";
                    long f = stats.Sum(s => s.Formulas), v = stats.Where(s => !s.Partial).Sum(s => s.VolatileFormulas);
                    ((Excel.Range)report.Cells[tr, 4]).Value2 = (double)f;
                    ((Excel.Range)report.Cells[tr, 5]).Value2 = (double)v;
                    ((Excel.Range)report.Cells[tr, 6]).Value2 = f == 0 ? 0 : (double)v / f;
                    ((Excel.Range)report.Cells[tr, 8]).Value2 = (double)stats.Sum(s => s.CfRules);
                    ((Excel.Range)report.Cells[tr, 11]).Value2 = (double)stats.Sum(s => s.UnusedRows);
                    ((Excel.Range)report.Cells[tr, 12]).Value2 = (double)stats.Sum(s => s.UnusedCols);
                    long used = stats.Sum(s => s.UsedCells), unused = stats.Sum(s => s.UnusedCells);
                    ((Excel.Range)report.Cells[tr, 13]).Value2 = used == 0 ? 0 : (double)unused / used;
                    var totals = report.Range[report.Cells[tr, 2], report.Cells[tr, 1 + heads.Length]];
                    totals.Font.Bold = true;
                    totals.Borders[Excel.XlBordersIndex.xlEdgeTop].LineStyle = Excel.XlLineStyle.xlContinuous;
                    report.Range[report.Cells[tr, 4], report.Cells[tr, 5]].NumberFormat = "#,##0";
                    ((Excel.Range)report.Cells[tr, 6]).NumberFormat = "0.0%";
                    report.Range[report.Cells[tr, 8], report.Cells[tr, 12]].NumberFormat = "#,##0";
                    ((Excel.Range)report.Cells[tr, 13]).NumberFormat = "0%";

                    int nr = tr + 2;
                    string[] notes =
                    {
                        "Volatile functions (OFFSET, INDIRECT, TODAY, NOW, RAND, CELL, INFO) recalculate after every change anywhere in the workbook, with everything that depends on them. INDEX is a non-volatile alternative to OFFSET and INDIRECT.",
                        "Conditional format rules multiply when cells are copied and pasted; many small rules slow scrolling and recalculation. Home → Conditional Formatting → Manage Rules shows them.",
                        "Empty rows and columns in the used range usually hold stray formatting. Delete those rows / columns (not just clear them) and save to shrink the file.",
                    };
                    for (int i = 0; i < notes.Length; i++)
                    {
                        var c = (Excel.Range)report.Cells[nr + i, 2];
                        c.Value2 = notes[i];
                        c.Font.Color = 0x595959;
                    }
                }

                ((Excel.Range)report.Columns[1]).ColumnWidth = 2;
                ((Excel.Range)report.Columns[2]).ColumnWidth = 4;
                ((Excel.Range)report.Columns[3]).ColumnWidth = 22;
                report.Range["D:F"].ColumnWidth = 11;
                ((Excel.Range)report.Columns[7]).ColumnWidth = 26;
                report.Range["H:M"].ColumnWidth = 13;
                ((Excel.Range)report.Rows[hr]).RowHeight = 45;
                report.Activate();
                App.ActiveWindow.DisplayGridlines = false;
                report.Range["A1"].Select();
            }
            finally { App.ScreenUpdating = screen; }
            long vol = stats.Sum(s => s.VolatileFormulas), fx = stats.Sum(s => s.Formulas);
            App.StatusBar = $"Chexcel: {(created ? "added" : "refreshed")} \"{report.Name}\": {stats.Count} sheets, {fx:N0} formulas, {vol:N0} volatile, {stats.Sum(s => s.CfRules):N0} conditional format rules. Run again to refresh.";
        }

        private static Excel.Range Col(Excel.Worksheet ws, int col, int r1, int r2) => ws.Range[ws.Cells[r1, col], ws.Cells[r2, col]];

        private static void Shade(Excel.Worksheet ws, int row, int col, int colour)
        {
            var c = (Excel.Range)ws.Cells[row, col];
            c.Interior.Color = colour;
            c.Font.Bold = true;
        }

        private static Excel.Worksheet Existing(Excel.Workbook wb)
        {
            try { return (Excel.Worksheet)wb.Names.Item(Marker).RefersToRange.Worksheet; }
            catch { return null; }
        }

        private static string UniqueName(Excel.Workbook wb, string baseName)
        {
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object o in wb.Sheets) taken.Add(((dynamic)o).Name);
            if (!taken.Contains(baseName)) return baseName;
            for (int i = 2; ; i++)
                if (!taken.Contains($"{baseName} ({i})")) return $"{baseName} ({i})";
        }

        private static string Quote(string sheet) => "'" + sheet.Replace("'", "''") + "'";
    }
}
