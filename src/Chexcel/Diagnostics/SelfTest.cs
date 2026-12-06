using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Dependencies
{
    /// <summary>
    /// Compares Chexcel's dependency index with Excel's own Range.DirectDependents (which only reports
    /// dependents on the same sheet) for a random sample of formula cells in the active workbook.
    /// </summary>
    internal static class SelfTest
    {
        public static void Run()
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var wb = app.ActiveWorkbook;
            string book = wb.Name;

            var sw = Stopwatch.StartNew();
            IndexManager.EnsureFresh();
            Log.Info($"SelfTest: index ready in {sw.ElapsedMilliseconds} ms ({IndexManager.Index.FormulaCount:N0} formulas, {IndexManager.Index.GroupCount:N0} groups)");

            var cells = new List<(string Sheet, int Row, int Col)>();
            foreach (Excel.Worksheet ws in wb.Worksheets)
                foreach (var g in IndexManager.Index.Groups(book, ws.Name))
                    foreach (var (r, c) in g.AllCells()) cells.Add((ws.Name, r, c));

            var rnd = new Random(7);
            var sample = cells.OrderBy(_ => rnd.Next()).Take(400).ToList();
            int compared = 0, mismatched = 0, missingTotal = 0, extraTotal = 0;
            double oursMs = 0, excelMs = 0;

            foreach (var (sheet, row, col) in sample)
            {
                var ws = (Excel.Worksheet)wb.Worksheets[sheet];
                var cell = (Excel.Range)ws.Cells[row, col];

                var t0 = Stopwatch.StartNew();
                var expected = new HashSet<string>();
                try
                {
                    var dd = cell.DirectDependents;
                    foreach (Excel.Range area in dd.Areas)
                        for (int r = 0; r < area.Rows.Count; r++)
                            for (int c = 0; c < area.Columns.Count; c++)
                                expected.Add($"{area.Row + r},{area.Column + c}");
                }
                catch { /* no same-sheet dependents */ }
                excelMs += t0.Elapsed.TotalMilliseconds;

                t0.Restart();
                var hits = IndexManager.Index.Dependents(book, sheet, A1Area.FromCell(row, col));
                oursMs += t0.Elapsed.TotalMilliseconds;
                var actual = new HashSet<string>(hits.Where(h => string.Equals(h.Sheet, sheet, StringComparison.OrdinalIgnoreCase))
                                                     .Select(h => $"{h.Row},{h.Col}"));
                compared++;
                if (!expected.SetEquals(actual))
                {
                    var missing = expected.Except(actual).ToList();
                    var extra = actual.Except(expected).ToList();
                    missingTotal += missing.Count;
                    extraTotal += extra.Count;
                    if (mismatched++ < 15)
                        Log.Info($"SelfTest mismatch {sheet}!{A1Area.ColumnName(col)}{row}: Excel {expected.Count}, Chexcel {actual.Count}; " +
                                 $"missing [{string.Join(" ", missing.Take(5))}] extra [{string.Join(" ", extra.Take(5))}]");
                }
            }

            string summary = $"SelfTest {book}: {compared} cells compared with DirectDependents, {mismatched} mismatches " +
                             $"({missingTotal} missing, {extraTotal} extra). Avg query: Chexcel {oursMs / compared:F3} ms, Excel {excelMs / compared:F3} ms";
            Log.Info(summary);
            app.StatusBar = summary;
        }
    }
}
