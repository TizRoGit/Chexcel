using System;
using System.Collections.Generic;
using System.Linq;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Compare
{
    /// <summary>
    /// A comparison report in a new workbook: a Summary sheet (per compared sheet: the changes by kind, rows and columns
    /// inserted or deleted) and one sheet per compared sheet listing its differences. Excel thread.
    /// </summary>
    internal sealed class CompareReport
    {
        public string BookA, BookB, PathA, PathB;
        public bool IncludeResults;
        public DateTime When = DateTime.Now;
        public readonly List<SheetPart> Sheets = new List<SheetPart>();

        internal sealed class SheetPart
        {
            public string SheetA, SheetB, Status;
            public readonly Dictionary<DiffKind, int> Counts = new Dictionary<DiffKind, int>();
            public readonly List<Line> Lines = new List<Line>();
            /// <summary>Differences counted but not listed (beyond the list limit).</summary>
            public int Omitted;
            public string Name => SheetB ?? SheetA;
            public int Count(DiffKind k) => Counts.TryGetValue(k, out var n) ? n : 0;
            public int Changes => Counts.Where(k => k.Key != DiffKind.ResultChanged).Sum(k => k.Value);
        }

        internal sealed class Line
        {
            public DiffKind Kind;
            /// <summary>The change as listed (e.g. "Result → error"); the kind's description when null.</summary>
            public string Change;
            public string Revised, Original, Label, Before, After, Difference;
            public int Row, Col;   // for sorting
        }

        /// <summary>Rows and columns count once each; other changes count cells.</summary>
        public static int Weight(CellDiff d) => d.IsRow ? 1 : d.Cells;

        // Summary columns, in order.
        private static readonly DiffKind[] Kinds =
        {
            DiffKind.RowInserted, DiffKind.RowDeleted, DiffKind.RowMoved, DiffKind.ColumnInserted, DiffKind.ColumnDeleted,
            DiffKind.FormulaChanged, DiffKind.FormulaToValue, DiffKind.ValueToFormula, DiffKind.InputChanged,
            DiffKind.Added, DiffKind.Removed, DiffKind.NameChanged, DiffKind.ResultChanged,
        };

        private static string Heading(DiffKind k)
        {
            switch (k)
            {
                case DiffKind.RowInserted: return "Rows inserted";
                case DiffKind.RowDeleted: return "Rows deleted";
                case DiffKind.RowMoved: return "Rows moved";
                case DiffKind.NameChanged: return "Names changed";
                case DiffKind.ColumnInserted: return "Columns inserted";
                case DiffKind.ColumnDeleted: return "Columns deleted";
                case DiffKind.FormulaChanged: return "Formulas changed";
                case DiffKind.FormulaToValue: return "Formula → hardcode";
                case DiffKind.ValueToFormula: return "Hardcode → formula";
                case DiffKind.InputChanged: return "Inputs changed";
                case DiffKind.Added: return "Cells added";
                case DiffKind.Removed: return "Cells removed";
                case DiffKind.ResultChanged: return "Results changed";
                default: return k.ToString();
            }
        }

        private static int Rgb(int r, int g, int b) => r | (g << 8) | (b << 16);
        private static readonly int Teal = Rgb(0x0E, 0x5B, 0x5E), TealPale = Rgb(0xEE, 0xF7, 0xF6);

        /// <summary>Writes the report to a new workbook; returns a status message.</summary>
        public string Write(Excel.Application app)
        {
            bool screen = app.ScreenUpdating;
            app.ScreenUpdating = false;
            try
            {
                var wb = app.Workbooks.Add();
                // Workbooks start with one or more sheets: keep the first for the summary, delete the rest.
                bool alerts = app.DisplayAlerts;
                app.DisplayAlerts = false;
                try { while (wb.Worksheets.Count > 1) ((Excel.Worksheet)wb.Worksheets[wb.Worksheets.Count]).Delete(); }
                finally { app.DisplayAlerts = alerts; }
                var summary = (Excel.Worksheet)wb.Worksheets[1];
                summary.Name = "Summary";

                // "History" is reserved by Excel.
                var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Summary", "History" };
                var detailNames = new Dictionary<SheetPart, string>();
                Excel.Worksheet last = summary;
                int listed = 0;
                foreach (var part in Sheets.Where(p => p.Lines.Count > 0))
                {
                    var ws = (Excel.Worksheet)wb.Worksheets.Add(After: last);
                    var name = UniqueName(part.Name, used);
                    ws.Name = name;
                    detailNames[part] = name;
                    WriteDetail(app, ws, part);
                    listed += part.Lines.Count;
                    last = ws;
                }
                WriteSummary(app, summary, detailNames);
                summary.Activate();
                ((Excel.Range)summary.Cells[1, 1]).Select();
                int sheets = detailNames.Count;
                return $"Comparison report: {Sheets.Count:N0} sheets compared, {listed:N0} differences listed on {sheets:N0} sheet{(sheets == 1 ? "" : "s")}.";
            }
            finally
            {
                app.ScreenUpdating = screen;
            }
        }

        private void WriteSummary(Excel.Application app, Excel.Worksheet ws, Dictionary<SheetPart, string> detail)
        {
            int cols = 3 + Kinds.Length;
            const int head = 7;
            int rows = head + Sheets.Count + 1;
            var arr = Editing.CellSnapshot.New(rows, cols);
            arr[1, 1] = "Comparison report";
            arr[2, 1] = "Original"; arr[2, 2] = Text(PathA ?? BookA);
            arr[3, 1] = "Revised"; arr[3, 2] = Text(PathB ?? BookB);
            arr[4, 1] = "Created"; arr[4, 2] = Text(When.ToString("d MMM yyyy HH:mm"));
            arr[5, 1] = "Compared"; arr[5, 2] = IncludeResults ? "Formulas, inputs and results" : "Formulas and inputs (results not compared)";
            arr[head, 1] = "Sheet"; arr[head, 2] = "Status"; arr[head, 3] = "Changes";
            for (int k = 0; k < Kinds.Length; k++) arr[head, 4 + k] = Heading(Kinds[k]);
            int r = head;
            foreach (var p in Sheets)
            {
                r++;
                arr[r, 1] = detail.TryGetValue(p, out var dn) ? Link("#" + SheetRef(dn) + "!A1", p.Name) : Text(p.Name);
                string status = p.Status ?? (p.Counts.Count == 0 ? "No differences" : "Compared");
                if (p.SheetA != null && p.SheetB != null && !string.Equals(p.SheetA, p.SheetB, StringComparison.Ordinal))
                    status += " (with " + p.SheetA + ")";
                if (p.Omitted > 0) status += $"; first {p.Lines.Count:N0} listed";
                arr[r, 2] = Text(status);
                arr[r, 3] = (double)p.Changes;
                for (int k = 0; k < Kinds.Length; k++) arr[r, 4 + k] = (double)p.Count(Kinds[k]);
            }
            int total = rows;
            arr[total, 1] = "Total";
            var rng = ws.Range[ws.Cells[1, 1], ws.Cells[rows, cols]];
            rng.Value2 = arr;
            // Totals as live SUMs (R1C1, so one formula fills the row).
            if (Sheets.Count > 0)
                ws.Range[ws.Cells[total, 3], ws.Cells[total, cols]].FormulaR1C1 = $"=SUM(R{head + 1}C:R{total - 1}C)";

            var title = (Excel.Range)ws.Cells[1, 1];
            title.Font.Size = 14; title.Font.Bold = true; title.Font.Color = Teal;
            ws.Range["A2:A5"].Font.Bold = true;
            var hdr = ws.Range[ws.Cells[head, 1], ws.Cells[head, cols]];
            Header(hdr);
            hdr.WrapText = true;
            ws.Range[ws.Cells[head, 3], ws.Cells[head, cols]].HorizontalAlignment = Excel.XlHAlign.xlHAlignRight;
            var body = ws.Range[ws.Cells[head + 1, 3], ws.Cells[total, cols]];
            body.NumberFormat = "#,##0;-#,##0;";
            var tot = ws.Range[ws.Cells[total, 1], ws.Cells[total, cols]];
            tot.Font.Bold = true;
            tot.Borders[Excel.XlBordersIndex.xlEdgeTop].LineStyle = Excel.XlLineStyle.xlContinuous;
            tot.Borders[Excel.XlBordersIndex.xlEdgeTop].Color = Teal;
            ((Excel.Range)ws.Columns[1]).ColumnWidth = 28;
            ((Excel.Range)ws.Columns[2]).ColumnWidth = 22;
            ws.Range[ws.Cells[1, 3], ws.Cells[1, cols]].EntireColumn.ColumnWidth = 11;
            ((Excel.Range)ws.Rows[head]).RowHeight = 30;
            // The file names run on to the right rather than widening column B.
            ws.Range["B2:B5"].WrapText = false;
            Freeze(app, ws, head, 1);
            app.ActiveWindow.DisplayGridlines = false;
        }

        private void WriteDetail(Excel.Application app, Excel.Worksheet ws, SheetPart p)
        {
            const int head = 4;
            var lines = p.Lines.OrderBy(l => l.Row).ThenBy(l => l.Col).ToList();
            int rows = head + lines.Count;
            var arr = Editing.CellSnapshot.New(rows, 7);
            arr[1, 1] = Text(p.SheetA != null && p.SheetB != null && !string.Equals(p.SheetA, p.SheetB, StringComparison.Ordinal)
                ? $"{p.SheetB} (revised) vs {p.SheetA} (original)" : p.Name);
            var parts = Kinds.Where(k => p.Count(k) > 0).Select(k => $"{Heading(k)}: {p.Count(k):N0}");
            string sub = string.Join(" · ", parts);
            if (p.Omitted > 0) sub += $" · first {lines.Count:N0} listed";
            arr[2, 1] = Text(sub);
            string[] heads = { "Change", "Revised", "Original", "Row label", "Before", "After", "Difference" };
            for (int c = 0; c < heads.Length; c++) arr[head, c + 1] = heads[c];
            for (int i = 0; i < lines.Count; i++)
            {
                var l = lines[i];
                int r = head + 1 + i;
                arr[r, 1] = l.Change ?? SheetDiff.Describe(l.Kind);
                arr[r, 2] = Text(l.Revised);
                arr[r, 3] = Text(l.Original);
                arr[r, 4] = Text(l.Label);
                arr[r, 5] = TextOrNumber(l.Before);
                arr[r, 6] = TextOrNumber(l.After);
                arr[r, 7] = Text(l.Difference);
            }
            ws.Range[ws.Cells[1, 1], ws.Cells[rows, 7]].Value2 = arr;

            var title = (Excel.Range)ws.Cells[1, 1];
            title.Font.Size = 14; title.Font.Bold = true; title.Font.Color = Teal;
            ((Excel.Range)ws.Cells[2, 1]).Font.Color = Rgb(0x5E, 0x8A, 0x87);
            Header(ws.Range[ws.Cells[head, 1], ws.Cells[head, 7]]);
            double[] widths = { 20, 11, 11, 32, 55, 55, 30 };
            for (int c = 0; c < widths.Length; c++) ((Excel.Range)ws.Columns[c + 1]).ColumnWidth = widths[c];
            if (lines.Count > 0)
            {
                var kinds = ws.Range[ws.Cells[head + 1, 1], ws.Cells[rows, 1]];
                Shade(kinds, DiffKind.RowInserted, Rgb(0xE2, 0xEF, 0xDA));
                Shade(kinds, DiffKind.ColumnInserted, Rgb(0xE2, 0xEF, 0xDA));
                Shade(kinds, DiffKind.RowDeleted, Rgb(0xFC, 0xE4, 0xD6));
                Shade(kinds, DiffKind.RowMoved, Rgb(0xE2, 0xEF, 0xDA));
                ShadeText(kinds, "Result → error", Rgb(0xFF, 0xC7, 0xCE));
                Shade(kinds, DiffKind.ColumnDeleted, Rgb(0xFC, 0xE4, 0xD6));
                Shade(kinds, DiffKind.FormulaChanged, Rgb(0xFF, 0xF2, 0xCC));
                Shade(kinds, DiffKind.FormulaToValue, Rgb(0xFF, 0xC7, 0xCE));
                Shade(kinds, DiffKind.InputChanged, Rgb(0xDD, 0xEB, 0xF7));
                try
                {
                    var fc = (Excel.FormatCondition)kinds.FormatConditions.Add(Excel.XlFormatConditionType.xlCellValue,
                        Excel.XlFormatConditionOperator.xlEqual, "=\"" + SheetDiff.Describe(DiffKind.ResultChanged) + "\"");
                    fc.Font.Color = Rgb(0x80, 0x80, 0x80);
                }
                catch (Exception ex) { Log.Error("Comparison report: format", ex); }
                var beforeAfter = ws.Range[ws.Cells[head + 1, 5], ws.Cells[rows, 6]];
                beforeAfter.WrapText = false;
                beforeAfter.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                ws.Range[ws.Cells[head, 1], ws.Cells[rows, 7]].AutoFilter(1);
            }
            Freeze(app, ws, head, 1);
            app.ActiveWindow.DisplayGridlines = false;
        }

        private static void Shade(Excel.Range r, DiffKind k, int color) => ShadeText(r, SheetDiff.Describe(k), color);

        private static void ShadeText(Excel.Range r, string text, int color)
        {
            try
            {
                var fc = (Excel.FormatCondition)r.FormatConditions.Add(Excel.XlFormatConditionType.xlCellValue,
                    Excel.XlFormatConditionOperator.xlEqual, "=\"" + text + "\"");
                fc.Interior.Color = color;
            }
            catch (Exception ex) { Log.Error("Comparison report: format", ex); }
        }

        private static void Header(Excel.Range r)
        {
            r.Font.Bold = true;
            r.Font.Color = Rgb(255, 255, 255);
            r.Interior.Color = Teal;
            r.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
        }

        private static void Freeze(Excel.Application app, Excel.Worksheet ws, int rows, int cols)
        {
            try
            {
                ws.Activate();
                var w = app.ActiveWindow;
                w.FreezePanes = false;
                w.ScrollRow = 1; w.ScrollColumn = 1;
                w.SplitColumn = cols;
                w.SplitRow = rows;
                w.FreezePanes = true;
            }
            catch (Exception ex) { Log.Error("Comparison report: freeze", ex); }
        }

        /// <summary>Text from a workbook, kept as text (never evaluated as a formula).</summary>
        private static object Text(string s) => string.IsNullOrEmpty(s) ? null : "'" + s;

        /// <summary>Numbers as numbers (no "number stored as text" flags); anything else as text.</summary>
        private static object TextOrNumber(string s) =>
            double.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var d) && !double.IsNaN(d) && !double.IsInfinity(d)
                ? (object)d : Text(s);

        private static string Quote(string s) => s.Replace("\"", "\"\"");

        private static string SheetRef(string sheet) => "'" + sheet.Replace("'", "''") + "'";

        private static string Link(string target, string text) =>
            $"=HYPERLINK(\"{Quote(target)}\",\"{Quote(text)}\")";

        private static string UniqueName(string name, HashSet<string> used)
        {
            var clean = new string((name ?? "Sheet").Select(ch => "[]:*?/\\".IndexOf(ch) >= 0 ? '_' : ch).ToArray()).Trim('\'').Trim();
            if (clean.Length == 0) clean = "Sheet";
            if (clean.Length > 31) clean = clean.Substring(0, 31);
            string candidate = clean;
            for (int i = 2; used.Contains(candidate); i++)
            {
                string tail = $" ({i})";
                candidate = (clean.Length + tail.Length > 31 ? clean.Substring(0, 31 - tail.Length) : clean) + tail;
            }
            used.Add(candidate);
            return candidate;
        }
    }
}
