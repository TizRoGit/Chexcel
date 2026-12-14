using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Dependencies
{
    /// <summary>
    /// Developer check: for every cell with content in the active workbook (up to a limit per sheet), compares the
    /// index's direct precedents and dependents on the same sheet with Excel's own DirectPrecedents and
    /// DirectDependents. Excel reports only same-sheet links and doesn't follow INDIRECT, so the comparison is static
    /// references only. Results go to the log, and to depcheck.tsv in CHEXCEL_RESULTS_DUMP when that is set.
    /// </summary>
    internal static class DepCheck
    {
        private const int MaxCellsPerSheet = 3000;

        public static void Run()
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var wb = app.ActiveWorkbook;
            string book = wb.Name;
            IndexManager.EnsureFresh(book, dynamic: false);
            var idx = IndexManager.Index;
            var report = new StringBuilder("Sheet\tCell\tKind\tExcel\tChexcel\tMissing\tExtra\n");
            int cells = 0, bad = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                string sheet = ws.Name;
                var content = Used.Content(ws);
                var bounds = A1Area.FromRange(1, 1, Math.Max(content.Row + content.Rows.Count - 1, 1), Math.Max(content.Column + content.Columns.Count - 1, 1));
                int n = 0;
                foreach (Excel.Range area in Cells(ws, content))
                {
                    foreach (Excel.Range cell in area.Cells)
                    {
                        if (++n > MaxCellsPerSheet) break;
                        int row = cell.Row, col = cell.Column;
                        cells++;
                        // dependents
                        var exDep = Rects(() => cell.DirectDependents, bounds);
                        var ourDep = idx.Dependents(book, sheet, A1Area.FromCell(row, col), includeDynamic: false)
                                        .Where(h => Same(h.Book, book) && Same(h.Sheet, sheet))
                                        .Select(h => A1Area.FromCell(h.Row, h.Col)).ToList();
                        bad += Compare(report, sheet, row, col, "dependents", exDep, ourDep, bounds);
                        // precedents
                        if (cell.HasFormula is bool hf && hf)
                        {
                            var exPre = Rects(() => cell.DirectPrecedents, bounds);
                            var p = idx.Precedents(book, sheet, row, col, includeDynamic: false);
                            var ourPre = p.Areas.Where(a => Same(a.Book, book) && Same(a.Sheet, sheet)).Select(a => Clip(a.Area, bounds))
                                          .Where(a => a.HasValue).Select(a => a.Value).ToList();
                            bad += Compare(report, sheet, row, col, "precedents", exPre, ourPre, bounds);
                        }
                    }
                }
            }
            string summary = $"DepCheck {book}: {cells:N0} cells, {bad} differences from Excel's direct precedents/dependents";
            Log.Info(summary);
            var dump = Environment.GetEnvironmentVariable("CHEXCEL_RESULTS_DUMP");
            if (!string.IsNullOrEmpty(dump)) File.WriteAllText(Path.Combine(dump, "depcheck.tsv"), summary + "\n" + report);
            else foreach (var line in report.ToString().Split('\n').Skip(1).Take(60)) if (line.Length > 0) Log.Info("  " + line);
            app.StatusBar = summary;
        }

        private static IEnumerable<Excel.Range> Cells(Excel.Worksheet ws, Excel.Range content)
        {
            foreach (var type in new[] { Excel.XlCellType.xlCellTypeFormulas, Excel.XlCellType.xlCellTypeConstants })
            {
                Excel.Range r = null;
                try { r = content.SpecialCells(type); } catch { }
                if (r == null) continue;
                foreach (Excel.Range a in r.Areas) yield return a;
            }
        }

        private static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

        private static List<A1Area> Rects(Func<Excel.Range> get, A1Area bounds)
        {
            var list = new List<A1Area>();
            Excel.Range r;
            try { r = get(); } catch { return list; }
            if (r == null) return list;
            foreach (Excel.Range a in r.Areas)
            {
                var c = Clip(A1Area.FromRange(a.Row, a.Column, a.Row + a.Rows.Count - 1, a.Column + a.Columns.Count - 1), bounds);
                if (c.HasValue) list.Add(c.Value);
            }
            return list;
        }

        private static A1Area? Clip(A1Area a, A1Area b)
        {
            if (!a.Intersects(b)) return null;
            return A1Area.FromRange(Math.Max(a.Row1, b.Row1), Math.Max(a.Col1, b.Col1), Math.Min(a.Row2, b.Row2), Math.Min(a.Col2, b.Col2));
        }

        private static int Compare(StringBuilder report, string sheet, int row, int col, string kind, List<A1Area> excel, List<A1Area> ours, A1Area bounds)
        {
            var missing = excel.SelectMany(a => Minus(a, ours)).ToList();
            var extra = ours.SelectMany(a => Minus(a, excel)).ToList();
            if (missing.Count == 0 && extra.Count == 0) return 0;
            report.Append($"{sheet}\t{A1Area.ColumnName(col)}{row}\t{kind}\t{Join(excel)}\t{Join(ours)}\t{Join(missing)}\t{Join(extra)}\n");
            return 1;
        }

        private static string Join(IEnumerable<A1Area> list) => string.Join(" ", list.Take(8).Select(a => a.ToString()));

        /// <summary>The parts of <paramref name="a"/> no rectangle in <paramref name="others"/> covers.</summary>
        private static IEnumerable<A1Area> Minus(A1Area a, List<A1Area> others)
        {
            var left = new List<A1Area> { a };
            foreach (var o in others)
            {
                var next = new List<A1Area>();
                foreach (var p in left)
                {
                    if (!p.Intersects(o)) { next.Add(p); continue; }
                    if (p.Row1 < o.Row1) next.Add(A1Area.FromRange(p.Row1, p.Col1, o.Row1 - 1, p.Col2));
                    if (p.Row2 > o.Row2) next.Add(A1Area.FromRange(o.Row2 + 1, p.Col1, p.Row2, p.Col2));
                    int r1 = Math.Max(p.Row1, o.Row1), r2 = Math.Min(p.Row2, o.Row2);
                    if (p.Col1 < o.Col1) next.Add(A1Area.FromRange(r1, p.Col1, r2, o.Col1 - 1));
                    if (p.Col2 > o.Col2) next.Add(A1Area.FromRange(r1, o.Col2 + 1, r2, p.Col2));
                }
                left = next;
                if (left.Count == 0) break;
            }
            return left;
        }
    }
}
