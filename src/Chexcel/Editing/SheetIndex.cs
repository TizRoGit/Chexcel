using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Builds (or refreshes) an "Index" sheet at the front of the workbook: every visible sheet with a hyperlink and
    /// its title (first text in A1:E4). The sheet is recognised again by a hidden workbook name. Excel thread.
    /// </summary>
    internal static class SheetIndex
    {
        private const string Marker = "Chx_SheetIndex";
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Build()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            if (wb.ProtectStructure) { App.StatusBar = "Chexcel: the workbook structure is protected; unprotect it to add an index sheet."; return; }

            var index = Existing(wb);
            bool created = index == null;
            if (created)
            {
                index = (Excel.Worksheet)wb.Worksheets.Add(Before: wb.Sheets[1]);
                index.Name = UniqueName(wb, "Index");
                var name = wb.Names.Add(Marker, "=" + Quote(index.Name) + "!$A$1");
                name.Visible = false;
            }
            else ((Excel.Range)index.Cells).Clear();

            var rows = new List<(string Sheet, string Title)>();
            foreach (object o in wb.Sheets)
            {
                dynamic s = o;
                string n = s.Name;
                if (n == index.Name || (Excel.XlSheetVisibility)s.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                string title = "";
                if (o is Excel.Worksheet ws)
                {
                    // The first text in the top-left block (A1:E4), row by row: models put titles in A1, B2 or C2.
                    try
                    {
                        // A heading that just repeats the sheet name is the title too, but adds nothing: leave it blank.
                        if (ws.Range["A1:E4"].Value2 is object[,] v)
                        {
                            string first = null;
                            for (int r = v.GetLowerBound(0); r <= v.GetUpperBound(0) && first == null; r++)
                                for (int c = v.GetLowerBound(1); c <= v.GetUpperBound(1); c++)
                                    if (v[r, c] is string t && t.Trim().Length > 0) { first = t.Trim(); break; }
                            if (first != null && !string.Equals(first, n, StringComparison.OrdinalIgnoreCase)) title = first;
                        }
                    }
                    catch { }
                }
                rows.Add((n, title));
            }

            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try
            {
                index.Range["B2"].Value2 = "Index";
                index.Range["B2"].Font.Bold = true;
                index.Range["B2"].Font.Size = 14;
                index.Range["B4"].Value2 = "#";
                index.Range["C4"].Value2 = "Sheet";
                index.Range["D4"].Value2 = "Title";
                var header = index.Range["B4:D4"];
                header.Font.Bold = true;
                header.Borders[Excel.XlBordersIndex.xlEdgeBottom].LineStyle = Excel.XlLineStyle.xlContinuous;
                for (int i = 0; i < rows.Count; i++)
                {
                    int r = 5 + i;
                    ((Excel.Range)index.Cells[r, 2]).Value2 = i + 1;
                    var link = (Excel.Range)index.Cells[r, 3];
                    // Names and titles come from the workbook: written as literal text, never as a formula.
                    link.Value2 = Formula.CellText.Literal(rows[i].Sheet);
                    index.Hyperlinks.Add(link, "", Quote(rows[i].Sheet) + "!A1", "Go to " + rows[i].Sheet);
                    ((Excel.Range)index.Cells[r, 4]).Value2 = Formula.CellText.Literal(rows[i].Title);
                }
                ((Excel.Range)index.Columns[1]).ColumnWidth = 2;
                ((Excel.Range)index.Columns[2]).ColumnWidth = 5;
                ((Excel.Range)index.Columns["C:D"]).AutoFit();
                index.Activate();
                App.ActiveWindow.DisplayGridlines = false;
                index.Range["A1"].Select();
            }
            finally { App.ScreenUpdating = screen; }
            App.StatusBar = $"Chexcel: {(created ? "added" : "refreshed")} sheet \"{index.Name}\" listing {rows.Count} sheets. Run again to refresh it.";
        }

        private static Excel.Worksheet Existing(Excel.Workbook wb)
        {
            try
            {
                var target = wb.Names.Item(Marker).RefersToRange;
                return (Excel.Worksheet)target.Worksheet;
            }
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
