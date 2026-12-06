using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Charts
{
    /// <summary>Excel-thread side of the chart wizard: reads selections, pre-fills, builds.</summary>
    internal static class ChartWizardController
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>Opens the wizard, pre-filled from the current selection. Excel thread.</summary>
        public static void Open()
        {
            var draft = new ChartSpec { Template = Templates.Column };
            var sel = App.Selection as Excel.Range;
            bool block = sel != null && sel.Areas.Count == 1 && Convert.ToInt64(sel.Cells.CountLarge) > 1;
            if (block)
            {
                Prefill(draft, sel);
                var ws = (Excel.Worksheet)sel.Worksheet;
                int anchorRow = ClearRowBelow(ws, sel);
                int anchorCol = Math.Max(1, sel.Column);
                draft.Anchor = SheetRefText(ws, A1Area.FromCell(anchorRow, anchorCol));
            }
            else if (App.ActiveCell is Excel.Range cell)
            {
                draft.Anchor = SheetRefText((Excel.Worksheet)cell.Worksheet, A1Area.FromCell(cell.Row, cell.Column));
            }
            var owner = new IntPtr(App.Hwnd);
            UiThread.Post(() => ChartWizardWindow.ShowFor(owner, draft));
        }

        /// <summary>
        /// Where the chart goes by default: the first row below the selection with 15 empty rows under the data's
        /// columns (so it doesn't cover the model); two rows below the selection if there's no such gap nearby.
        /// </summary>
        private static int ClearRowBelow(Excel.Worksheet ws, Excel.Range sel)
        {
            int start = Math.Min(sel.Row + sel.Rows.Count + 1, A1Area.MaxRow);
            int c0 = sel.Column, c1 = Math.Min(A1Area.MaxCol, sel.Column + Math.Max(sel.Columns.Count, 8) - 1);
            try
            {
                for (int r = start; r < start + 2000 && r + 14 <= A1Area.MaxRow; r++)
                {
                    var block = ws.Range[ws.Cells[r, c0], ws.Cells[r + 14, c1]];
                    if (Convert.ToDouble(App.WorksheetFunction.CountA(block)) == 0) return r;
                    // Skip past the last filled row of this block.
                    var last = block.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart,
                                          Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious);
                    if (last != null) r = last.Row; // loop adds 1
                }
            }
            catch (Exception ex) { Log.Error("Chart placement", ex); }
            return start;
        }

        /// <summary>
        /// Reads a selected block as chart data, either way round:
        /// <list type="bullet">
        /// <item>series in rows (models): first row = x-axis labels when it looks like a timeline, each other row a
        /// series named after its row label (a text first column inside the selection counts as the labels);</item>
        /// <item>series in columns (tables): taller than wide with a timeline / labels down the first column, each
        /// other column a series named after its header.</item>
        /// </list>
        /// </summary>
        private static void Prefill(ChartSpec spec, Excel.Range sel)
        {
            var ws = (Excel.Worksheet)sel.Worksheet;
            int rows = sel.Rows.Count, cols = sel.Columns.Count;
            int r0 = sel.Row, c0 = sel.Column;
            if (cols == 1 && rows > 1)
            {
                spec.Series.Add(new SeriesSpec { Range = SheetRefText(ws, A1Area.FromRange(r0, c0, r0 + rows - 1, c0)), Name = ColumnLabel(ws, r0, c0) });
                return;
            }
            object[,] v = Editing.CellSnapshot.As2D(sel.Value2);

            // Series in columns: a header row of text (top-left may be blank), labels or a timeline down column 1.
            bool headerRow = Enumerable.Range(2, cols - 1).All(c => v[1, c] is string s && s.Trim().Length > 0);
            int dataTop = headerRow ? 2 : 1;
            if (rows > cols && rows - dataTop + 1 >= 2 && LooksLikeAxis(Column(v, 1, dataTop, rows)) &&
                Enumerable.Range(2, cols - 1).Any(c => Enumerable.Range(dataTop, rows - dataTop + 1).Any(r => v[r, c] is double)))
            {
                int top = r0 + dataTop - 1, bottom = r0 + rows - 1;
                spec.XRange = SheetRefText(ws, A1Area.FromRange(top, c0, bottom, c0));
                for (int c = c0 + 1; c < c0 + cols; c++)
                    spec.Series.Add(new SeriesSpec
                    {
                        Range = SheetRefText(ws, A1Area.FromRange(top, c, bottom, c)),
                        Name = headerRow ? "=" + SheetRefText(ws, A1Area.FromCell(r0, c)) : ColumnLabel(ws, top, c),
                    });
                return;
            }

            // Series in rows. A first column of text inside the selection holds the row labels.
            bool labelCol = cols > 1 && Enumerable.Range(rows >= 2 && LooksLikeAxis(Row(v, 1, 2, cols)) ? 2 : 1, rows).Where(r => r <= rows)
                                                  .All(r => v[r, 1] is string || v[r, 1] == null) &&
                            Enumerable.Range(1, rows).Any(r => v[r, 1] is string s && s.Trim().Length > 0);
            int skip = labelCol ? 1 : 0;
            // Models leave blank or unit columns ("£'000", "%") between the labels and the numbers: skip them too.
            while (labelCol && skip < cols - 1 && Enumerable.Range(1, rows).All(r => v[r, skip + 1] == null ||
                   (v[r, skip + 1] is string u && (u.Trim().Length == 0 || LooksLikeUnit(u.Trim())))))
                skip++;
            int dc0 = c0 + skip, dcols = cols - skip;
            int firstSeriesRow = r0;
            if (rows >= 2 && LooksLikeAxis(Row(v, 1, skip + 1, cols)))
            {
                spec.XRange = SheetRefText(ws, A1Area.FromRange(r0, dc0, r0, dc0 + dcols - 1));
                firstSeriesRow = r0 + 1;
            }
            else if (dcols > 1)
            {
                // Only data selected: take the labels from the timeline row above it (e.g. the years header).
                int axis = AxisRowAbove(ws, r0, dc0, dcols);
                if (axis > 0) spec.XRange = SheetRefText(ws, A1Area.FromRange(axis, dc0, axis, dc0 + dcols - 1));
            }
            for (int r = firstSeriesRow; r < r0 + rows; r++)
                spec.Series.Add(new SeriesSpec
                {
                    Range = SheetRefText(ws, A1Area.FromRange(r, dc0, r, dc0 + dcols - 1)),
                    Name = labelCol && v[r - r0 + 1, 1] is string ? "=" + SheetRefText(ws, A1Area.FromCell(r, c0)) : RowLabel(ws, r, dc0),
                });
        }

        private static object[,] Row(object[,] v, int r, int c1, int c2)
        {
            var a = new object[1, Math.Max(0, c2 - c1 + 1)];
            for (int c = c1; c <= c2; c++) a[0, c - c1] = v[r, c];
            return a;
        }

        private static object[,] Column(object[,] v, int c, int r1, int r2)
        {
            var a = new object[Math.Max(0, r2 - r1 + 1), 1];
            for (int r = r1; r <= r2; r++) a[r - r1, 0] = v[r, c];
            return a;
        }

        /// <summary>The selection read as chart data (x-axis labels and series), for "Use Excel selection".</summary>
        public static void RequestFromSelection(Action<ChartSpec> done) =>
            OnExcel(() =>
            {
                var spec = new ChartSpec();
                if (App.Selection is Excel.Range sel)
                {
                    var area = (Excel.Range)sel.Areas[1];
                    if (Convert.ToInt64(area.Cells.CountLarge) > 1) Prefill(spec, area);
                }
                UiThread.Post(() => done(spec));
            });
        // ---------------- UI thread → Excel thread ----------------

        private static void OnExcel(Action action) =>
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { action(); }
                catch (Exception ex) { Log.Error("Chart wizard request failed", ex); }
            });

        /// <summary>Returns the current selection as a sheet-qualified absolute reference.</summary>
        public static void RequestSelection(Action<string> done) =>
            OnExcel(() =>
            {
                if (!(App.Selection is Excel.Range sel)) { UiThread.Post(() => done(null)); return; }
                var area = (Excel.Range)sel.Areas[1];
                var ws = (Excel.Worksheet)area.Worksheet;
                string text = SheetRefText(ws, A1Area.FromRange(area.Row, area.Column, area.Row + area.Rows.Count - 1, area.Column + area.Columns.Count - 1));
                UiThread.Post(() => done(text));
            });

        /// <summary>Each row of the selection becomes a series (and the first row the x axis if none is set yet).</summary>
        public static void RequestRowsAsSeries(bool takeFirstRowAsX, Action<string, List<SeriesSpec>> done) =>
            OnExcel(() =>
            {
                if (!(App.Selection is Excel.Range sel)) return;
                var spec = new ChartSpec();
                var area = (Excel.Range)sel.Areas[1];
                if (takeFirstRowAsX && area.Rows.Count >= 2 && LooksLikeAxis(((Excel.Range)area.Rows[1]).Value2)) Prefill(spec, area);
                else
                {
                    var ws = (Excel.Worksheet)area.Worksheet;
                    for (int r = area.Row; r < area.Row + area.Rows.Count; r++)
                        spec.Series.Add(new SeriesSpec
                        {
                            Range = SheetRefText(ws, A1Area.FromRange(r, area.Column, r, area.Column + area.Columns.Count - 1)),
                            Name = RowLabel(ws, r, area.Column),
                        });
                }
                UiThread.Post(() => done(spec.XRange, spec.Series));
            });

        /// <summary>What the user just selected in Excel, for the wizard's live range picking.</summary>
        internal sealed class Picked
        {
            public string Text;          // whole first area, sheet-qualified
            public string FirstCell;     // its top-left cell
            public bool SingleCell;
            /// <summary>Live label for the data (row label to the left, or column header above), "=Sheet!$A$5"; null if none.</summary>
            public string Label;
            /// <summary>When the selection starts with a text cell followed by numbers: the label cell and the numbers.</summary>
            public string SplitName, SplitData;
        }

        private static Excel.AppEvents_SheetSelectionChangeEventHandler _watch;
        private static bool _queued;

        /// <summary>Calls <paramref name="onChange"/> (UI thread) whenever the selection in Excel changes, until <see cref="StopWatching"/>.</summary>
        public static void StartWatching(Action<Picked> onChange) =>
            OnExcel(() =>
            {
                StopWatchingNow();
                // Queued, not done inside the event (Excel can re-enter SheetSelectionChange and overflow its stack).
                _watch = (sh, target) =>
                {
                    if (_queued) return;
                    _queued = true;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        _queued = false;
                        if (_watch == null) return;
                        try
                        {
                            var p = App.Selection is Excel.Range sel ? Describe(sel) : null;
                            if (p != null) UiThread.Post(() => onChange(p));
                        }
                        catch (Exception ex) { Log.Error("Chart wizard selection", ex); }
                    });
                };
                App.SheetSelectionChange += _watch;
            });

        public static void StopWatching() => OnExcel(StopWatchingNow);

        private static void StopWatchingNow()
        {
            if (_watch == null) return;
            try { App.SheetSelectionChange -= _watch; } catch { }
            _watch = null;
        }

        /// <summary>Reads the current selection once (for the pick buttons).</summary>
        public static void RequestPicked(Action<Picked> done) =>
            OnExcel(() =>
            {
                var p = App.Selection is Excel.Range sel ? Describe(sel) : null;
                UiThread.Post(() => done(p));
            });

        private static Picked Describe(Excel.Range sel)
        {
            if (sel == null) return null;
            var area = (Excel.Range)sel.Areas[1];
            var ws = (Excel.Worksheet)area.Worksheet;
            int r0 = area.Row, c0 = area.Column, nr = area.Rows.Count, nc = area.Columns.Count;
            // Whole rows / columns: trim to the used range so references stay sensible.
            if (nc >= A1Area.MaxCol || nr >= A1Area.MaxRow)
            {
                var used = App.Intersect(area, ws.UsedRange);
                if (used == null) return null;
                r0 = used.Row; c0 = used.Column; nr = used.Rows.Count; nc = used.Columns.Count;
            }
            var p = new Picked
            {
                Text = SheetRefText(ws, A1Area.FromRange(r0, c0, r0 + nr - 1, c0 + nc - 1)),
                FirstCell = SheetRefText(ws, A1Area.FromCell(r0, c0)),
                SingleCell = nr == 1 && nc == 1,
            };
            if (p.SingleCell) return p;
            bool isRow = nc >= nr;
            // Selection starting with its label: "Revenue | 10 | 12 | 15" → name + data.
            if ((nr == 1 || nc == 1) && ((Excel.Range)ws.Cells[r0, c0]).Value2 is string first && first.Trim().Length > 0)
            {
                // Data starts at the first non-blank cell after the label (models leave unit / gap columns).
                int n = nr == 1 ? nc : nr, k = 1;
                object Cell(int i) => ((Excel.Range)ws.Cells[nr == 1 ? r0 : r0 + i, nr == 1 ? c0 + i : c0]).Value2;
                while (k < n - 1 && (Cell(k) == null || (Cell(k) is string t && (t.Trim().Length == 0 || LooksLikeUnit(t.Trim()))))) k++;
                if (k < n && !(Cell(k) is string))
                {
                    p.SplitName = "=" + p.FirstCell;
                    p.SplitData = nr == 1
                        ? SheetRefText(ws, A1Area.FromRange(r0, c0 + k, r0, c0 + nc - 1))
                        : SheetRefText(ws, A1Area.FromRange(r0 + k, c0, r0 + nr - 1, c0));
                    return p;
                }
            }
            p.Label = isRow ? RowLabel(ws, r0, c0) : ColumnLabel(ws, r0, c0);
            return p;
        }

        public static void RequestBuild(ChartSpec spec, Action<bool, string> done) =>
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var name = ChartBuilder.Build(spec);
                    UiThread.Post(() => done(true, $"Created '{name}'."));
                }
                catch (Exception ex)
                {
                    Log.Error("Chart build failed", ex);
                    UiThread.Post(() => done(false, ex.Message));
                }
            });

        // ---------------- helpers ----------------

        private static string SheetRefText(Excel.Worksheet ws, A1Area area) => new SheetRef { Sheet = ws.Name, Area = area }.Text;

        /// <summary>
        /// A row of axis labels: all text, or increasing whole numbers in equal steps (years, period numbers, dates as
        /// serials). Increasing decimals (a growing revenue line) are data, not labels.
        /// </summary>
        private static bool LooksLikeAxis(object values)
        {
            if (!(values is object[,] a) || a.Length == 0) return false;
            bool allText = true, steps = true;
            double? prev = null, step = null;
            foreach (var v in a)
            {
                if (v == null) return false;
                if (v is string) { steps = false; continue; }
                allText = false;
                if (!(v is double d) || d != Math.Floor(d)) { steps = false; continue; }
                if (prev != null)
                {
                    double s = d - prev.Value;
                    if (s <= 0) steps = false;
                    // Dates step by 28–31 days a month; years and periods by a constant.
                    else if (step != null && s != step && !(d > 20000 && Math.Abs(s - step.Value) <= 3)) steps = false;
                    step = step ?? s;
                }
                prev = d;
            }
            return allText || (steps && prev != null);
        }

        /// <summary>The nearest row above the block (up to 30 rows) whose cells over the block's columns are axis labels.</summary>
        private static int AxisRowAbove(Excel.Worksheet ws, int r0, int c0, int cols)
        {
            for (int r = r0 - 1; r >= 1 && r >= r0 - 30; r--)
                if (LooksLikeAxis(ws.Range[ws.Cells[r, c0], ws.Cells[r, c0 + cols - 1]].Value2)) return r;
            return 0;
        }

        /// <summary>Live reference to the row's label: the nearest text cell to the left of the data.</summary>
        private static string RowLabel(Excel.Worksheet ws, int row, int firstCol)
        {
            // Models put units ("£'000", "flag", "#") between the label and the numbers; skip those.
            string fallback = null;
            for (int c = firstCol - 1; c >= 1 && c >= firstCol - 30; c--)
            {
                var v = ((Excel.Range)ws.Cells[row, c]).Value2;
                if (!(v is string s) || s.Trim().Length == 0) continue;
                string reference = "=" + SheetRefText(ws, A1Area.FromCell(row, c));
                if (!LooksLikeUnit(s.Trim())) return reference;
                if (fallback == null) fallback = reference;
            }
            return fallback;
        }

        private static readonly System.Text.RegularExpressions.Regex UnitPattern = new System.Text.RegularExpressions.Regex(
            @"^([£$€¥]|#|%|x|'?000|m|k|bn|flag|date|days?|months?|years?|fy|mw|mwh|mwac|gwh|ratio|factor|check|n/?a)\b",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.Compiled);

        private static bool LooksLikeUnit(string s) =>
            s.Length <= 3 || s.Contains("'000") || UnitPattern.IsMatch(s) && s.Length <= 12;

        /// <summary>Live reference to a column's header: the nearest text cell above the data.</summary>
        private static string ColumnLabel(Excel.Worksheet ws, int firstRow, int col)
        {
            for (int r = firstRow - 1; r >= 1 && r >= firstRow - 10; r--)
            {
                var v = ((Excel.Range)ws.Cells[r, col]).Value2;
                if (v is string s && s.Trim().Length > 1)
                    return "=" + SheetRefText(ws, A1Area.FromCell(r, col));
            }
            return null;
        }
    }
}
