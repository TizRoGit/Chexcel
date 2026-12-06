using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Formats;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>What the PowerWatch window shows for one watched cell (made on Excel's thread, read on the UI thread).</summary>
    internal sealed class WatchRow
    {
        public string Id { get; set; }
        public string Label { get; set; }
        public string Period { get; set; }
        public string Cell { get; set; }
        public string Value { get; set; }
        public string Baseline { get; set; }
        public string Change { get; set; }
        public string Formula { get; set; }
        /// <summary>The value differs from the baseline.</summary>
        public bool Changed { get; set; }
        /// <summary>The value moved at the last recalculation.</summary>
        public bool JustChanged { get; set; }
        public bool IsError { get; set; }
        public NavTarget Target { get; set; }
    }

    /// <summary>
    /// PowerWatch: a watch window that keeps the row label and period of each watched cell, shows live values, the change
    /// since a baseline. A workbook's watches last while it is open: closing it clears them. Excel thread unless stated.
    /// </summary>
    internal static class PowerWatch
    {
        public const int MaxItems = 500;
        private const int MaxAdd = 200;

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;
        private static List<WatchItem> Items => Settings.Current.Watches ?? (Settings.Current.Watches = new List<WatchItem>());

        // Kept in a field so the event handler isn't collected.
        private static Excel.AppEvents_WorkbookBeforeCloseEventHandler _closeHook;

        /// <summary>
        /// At start-up: watches last while their workbook is open, so none carry over from an earlier session (or an
        /// earlier version that kept them), and closing a workbook clears its watches.
        /// </summary>
        public static void Hook()
        {
            if (Items.Count > 0) { Items.Clear(); Settings.Save(); }
            if (_closeHook != null) return;
            // BeforeClose can still be cancelled (e.g. at the save prompt): drop the watches once the close is over,
            // and only for workbooks that are really gone.
            _closeHook = (Excel.Workbook wb, ref bool cancel) => ExcelAsyncUtil.QueueAsMacro(DropClosed);
            App.WorkbookBeforeClose += _closeHook;
        }

        private static void DropClosed()
        {
            try
            {
                var open = OpenBooks();
                var gone = Items.Where(i => Find(open, i.Book) == null).Select(i => i.Id).ToList();
                if (gone.Count == 0) return;
                Items.RemoveAll(i => gone.Contains(i.Id));
                foreach (var id in gone) { Live.Remove(id); LastValue.Remove(id); }
                Settings.Save();
                Push(gone.Count == 1 ? "Workbook closed: removed 1 cell." : $"Workbook closed: removed {gone.Count:N0} cells.");
            }
            catch (Exception ex) { Log.Error("PowerWatch: clear closed workbook", ex); }
        }

        // Live ranges follow the cells when rows or columns are inserted or deleted (session only).
        private static readonly Dictionary<string, Excel.Range> Live = new Dictionary<string, Excel.Range>();
        // Value text at the last refresh, to flag what just moved.
        private static readonly Dictionary<string, string> LastValue = new Dictionary<string, string>();

        private static Action<List<WatchRow>, string> _sink;
        private static bool _queued;
        private static Excel.AppEvents_AfterCalculateEventHandler _afterCalc;
        private static Excel.AppEvents_SheetChangeEventHandler _sheetChange;
        private static Excel.AppEvents_WorkbookOpenEventHandler _bookOpen;
        private static Excel.AppEvents_WorkbookBeforeCloseEventHandler _bookClose;

        /// <summary>Opens the window; with <paramref name="add"/> the selected cells are added first.</summary>
        public static void Open(bool add)
        {
            string message = add ? AddSelection() : null;
            if (_sink != null) Push(message);
            var owner = new IntPtr(App.Hwnd);
            UiThread.Post(() => PowerWatchWindow.ShowFor(owner, message));
        }

        /// <summary>Starts sending the rows to the window (UI-thread callback) whenever they may have changed.</summary>
        public static void Attach(Action<List<WatchRow>, string> sink, string message)
        {
            Detach();
            _sink = sink;
            _afterCalc = () => Queue();
            _sheetChange = (sh, target) => Queue();
            _bookOpen = wb => Queue();
            _bookClose = (Excel.Workbook wb, ref bool cancel) => Queue();
            App.AfterCalculate += _afterCalc;
            App.SheetChange += _sheetChange;
            App.WorkbookOpen += _bookOpen;
            App.WorkbookBeforeClose += _bookClose;
            Push(message);
        }

        public static void Detach()
        {
            _sink = null;
            try
            {
                if (_afterCalc != null) App.AfterCalculate -= _afterCalc;
                if (_sheetChange != null) App.SheetChange -= _sheetChange;
                if (_bookOpen != null) App.WorkbookOpen -= _bookOpen;
                if (_bookClose != null) App.WorkbookBeforeClose -= _bookClose;
            }
            catch { }
            _afterCalc = null; _sheetChange = null; _bookOpen = null; _bookClose = null;
            Live.Clear();
            LastValue.Clear();
        }

        /// <summary>Refreshes once Excel is idle; several events in a row give one refresh.</summary>
        private static void Queue()
        {
            if (_queued || _sink == null) return;
            _queued = true;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                _queued = false;
                Push(null);
            });
        }

        /// <summary>Sends the current rows (and an optional status message) to the window.</summary>
        public static void Push(string message)
        {
            var sink = _sink;
            if (sink == null) return;
            List<WatchRow> rows;
            try { rows = Rows(); }
            catch (Exception ex) { Log.Error("PowerWatch refresh", ex); return; }
            UiThread.Post(() => sink(rows, message));
        }

        // ===================== editing the list =====================

        /// <summary>Adds the selected cells (up to 200 at a time). Returns a status message.</summary>
        public static string AddSelection()
        {
            if (!(App.Selection is Excel.Range sel)) return "Select the cells to watch first.";
            var ws = (Excel.Worksheet)sel.Worksheet;
            var wb = (Excel.Workbook)ws.Parent;
            string book = BookKey(wb);
            var cells = new List<Excel.Range>();
            bool more = false;
            foreach (Excel.Range area in sel.Areas)
            {
                // A whole row or column: only the part in use.
                Excel.Range a = area;
                try
                {
                    var used = ws.UsedRange;
                    if (Convert.ToDouble(area.CountLarge) > 100000) a = App.Intersect(area, used);
                }
                catch { }
                if (a == null) continue;
                bool multi = Convert.ToDouble(a.CountLarge) > 1;
                foreach (Excel.Range c in a.Cells)
                {
                    if (cells.Count >= MaxAdd) { more = true; break; }
                    // Skip blanks in a multi-cell selection: they are usually gaps between figures.
                    if (multi && c.Value2 == null && !(bool)c.HasFormula) continue;
                    cells.Add(c);
                }
                if (more) break;
            }
            if (cells.Count == 0) return "Nothing to watch in the selection (blank cells are skipped).";

            var added = new List<WatchItem>();
            int already = 0, full = 0;
            string sheetName = ws.Name;
            var watched = new HashSet<string>(Items.Where(i => i.Book == book && i.Sheet == sheetName).Select(i => i.Address));
            var labels = new LabelFinder(ws);
            foreach (var c in cells)
            {
                string address = c.Address[false, false];
                if (!watched.Add(address)) { already++; continue; }
                if (Items.Count >= MaxItems) { full++; continue; }
                var item = new WatchItem
                {
                    Id = Guid.NewGuid().ToString("N"),
                    Book = book, Sheet = sheetName, Address = address,
                    Label = labels.RowLabel(c.Row, c.Column),
                    Period = labels.Period(c.Row, c.Column),
                };
                SetBaseline(item, c.Value2);
                Items.Add(item);
                Live[item.Id] = c;
                added.Add(item);
            }
            Settings.Save();
            var parts = new List<string>();
            if (added.Count > 0) parts.Add(added.Count == 1 ? $"Watching {sheetName}!{added[0].Address}" + (string.IsNullOrEmpty(added[0].Label) ? "." : $" ({added[0].Label}).") : $"Added {added.Count:N0} cells.");
            if (already > 0) parts.Add($"{already:N0} already watched.");
            if (more) parts.Add($"Only the first {MaxAdd} cells of the selection were added.");
            if (full > 0) parts.Add($"The list is full ({MaxItems} cells): remove some first.");
            return string.Join(" ", parts);
        }

        public static void Remove(ICollection<string> ids)
        {
            Items.RemoveAll(i => ids.Contains(i.Id));
            foreach (var id in ids) { Live.Remove(id); LastValue.Remove(id); }
            Settings.Save();
        }

        /// <summary>Ribbon command: asks, then removes every watch for the open workbooks.</summary>
        public static void ClearWithQuestion()
        {
            var open = OpenBooks();
            int n = Items.Count(i => Find(open, i.Book) != null);
            if (n == 0) { App.StatusBar = "Chexcel: no cells are being watched in the open workbooks."; return; }
            // Owned by the PowerWatch window when it is open, else it would show behind it.
            System.Windows.Forms.IWin32Window owner = UI.PowerWatchWindow.OpenHandle != IntPtr.Zero
                ? (System.Windows.Forms.IWin32Window)new HandleOwner(UI.PowerWatchWindow.OpenHandle) : new ExcelWindow();
            var answer = System.Windows.Forms.MessageBox.Show(owner, n == 1 ? "Stop watching 1 cell?" : $"Stop watching all {n:N0} cells in the open workbooks?",
                "Chexcel – PowerWatch", System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Question);
            if (answer != System.Windows.Forms.DialogResult.Yes) return;
            n = ClearOpen();
            string message = n == 1 ? "Removed 1 cell." : $"Removed {n:N0} cells.";
            App.StatusBar = "Chexcel: PowerWatch " + message.ToLowerInvariant();
            Push(message);
        }

        private sealed class HandleOwner : System.Windows.Forms.IWin32Window
        {
            public HandleOwner(IntPtr h) { Handle = h; }
            public IntPtr Handle { get; }
        }

        /// <summary>Removes every watch for the open workbooks (those of closed workbooks are kept).</summary>
        public static int ClearOpen()
        {
            var open = OpenBooks();
            var gone = Items.Where(i => Find(open, i.Book) != null).Select(i => i.Id).ToList();
            Remove(gone);
            return gone.Count;
        }

        public static void Rename(string id, string label)
        {
            var item = Items.FirstOrDefault(i => i.Id == id);
            if (item == null) return;
            item.Label = label?.Trim() ?? "";
            Settings.Save();
        }

        /// <summary>Moves the selected rows up (-1) or down (+1) past the next row shown in the window.</summary>
        public static void Move(ICollection<string> ids, ICollection<string> shown, int delta)
        {
            var list = Items;
            var pos = Enumerable.Range(0, list.Count).Where(i => shown.Contains(list[i].Id)).ToList();
            var order = delta < 0 ? Enumerable.Range(0, pos.Count) : Enumerable.Range(0, pos.Count).Reverse();
            foreach (int k in order.ToList())
            {
                int i = pos[k], m = k + delta;
                if (!ids.Contains(list[i].Id) || m < 0 || m >= pos.Count || ids.Contains(list[pos[m]].Id)) continue;
                int j = pos[m];
                var t = list[i]; list[i] = list[j]; list[j] = t;
            }
            Settings.Save();
        }

        /// <summary>Takes today's values as the baseline for the given rows (all when null).</summary>
        public static int Rebase(ICollection<string> ids)
        {
            var open = OpenBooks();
            int n = 0;
            foreach (var item in Items)
            {
                if (ids != null && !ids.Contains(item.Id)) continue;
                var r = Resolve(item, open);
                if (r == null) continue;
                try { SetBaseline(item, r.Value2); n++; } catch { }
            }
            Settings.Save();
            return n;
        }

        private static void SetBaseline(WatchItem item, object v)
        {
            item.Baseline = v is double d ? d : (double?)null;
            item.BaselineText = v is double ? null : ValueFormatter.Format(v);
        }

        // ===================== reading =====================

        private static string BookKey(Excel.Workbook wb)
        {
            try { var p = wb.FullName; if (!string.IsNullOrEmpty(p)) return p; } catch { }
            return wb.Name;
        }

        /// <summary>An open workbook with its name and key read once (each read is a call into Excel).</summary>
        private sealed class OpenBook
        {
            public Excel.Workbook Wb;
            public string Name, Key;
        }

        private static List<OpenBook> OpenBooks()
        {
            var list = new List<OpenBook>();
            foreach (Excel.Workbook wb in App.Workbooks) list.Add(new OpenBook { Wb = wb, Name = wb.Name, Key = BookKey(wb) });
            return list;
        }

        /// <summary>The open workbook a saved key refers to: by full path, else by file name (saved elsewhere since).</summary>
        private static OpenBook Find(List<OpenBook> open, string key)
        {
            foreach (var b in open) if (string.Equals(b.Key, key, StringComparison.OrdinalIgnoreCase)) return b;
            string name = System.IO.Path.GetFileName(key);
            foreach (var b in open) if (string.Equals(b.Name, name, StringComparison.OrdinalIgnoreCase)) return b;
            return null;
        }

        /// <summary>The watched cell now, following inserted / deleted rows and renamed sheets. Null if its workbook is closed.</summary>
        private static Excel.Range Resolve(WatchItem item, List<OpenBook> open)
        {
            if (Live.TryGetValue(item.Id, out var live))
            {
                try
                {
                    var ws = (Excel.Worksheet)live.Worksheet;
                    string wbName = ((Excel.Workbook)ws.Parent).Name;
                    var ob = open.FirstOrDefault(o => o.Name == wbName);
                    if (ob != null)
                    {
                        string book = ob.Key, sheet = ws.Name, address = live.Address[false, false];
                        if (book != item.Book || sheet != item.Sheet || address != item.Address)
                        {
                            item.Book = book; item.Sheet = sheet; item.Address = address;
                            _moved = true;
                        }
                        return live;
                    }
                }
                catch { }
                // The cell was deleted (or its workbook closed): fall back to the saved address.
                Live.Remove(item.Id);
            }
            var w = Find(open, item.Book);
            if (w == null) return null;
            try
            {
                var r = ((Excel.Worksheet)w.Wb.Worksheets[item.Sheet]).Range[item.Address];
                Live[item.Id] = r;
                if (w.Key != item.Book) { item.Book = w.Key; _moved = true; }
                return r;
            }
            catch { return null; }
        }

        private static bool _moved;

        /// <summary>The rows for every watch whose workbook is open, in list order.</summary>
        private static List<WatchRow> Rows()
        {
            var open = OpenBooks();
            var rows = new List<WatchRow>();
            var books = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var resolved = new List<(WatchItem Item, Excel.Range Cell)>();
            _moved = false;
            foreach (var item in Items.ToList())
            {
                var r = Resolve(item, open);
                if (r == null && Find(open, item.Book) == null) continue;   // workbook closed: kept for later
                resolved.Add((item, r));
                books.Add(item.Book);
            }
            if (_moved) Settings.Save();
            bool showBook = books.Count > 1;
            foreach (var (item, cell) in resolved)
            {
                var row = new WatchRow { Id = item.Id, Label = item.Label ?? "", Period = item.Period ?? "" };
                string bookName = System.IO.Path.GetFileName(item.Book);
                row.Cell = (showBook ? $"[{bookName}]" : "") + item.Sheet + "!" + item.Address;
                if (cell == null)
                {
                    row.Value = "#REF!";
                    row.IsError = true;
                    row.Change = "cell not found";
                    rows.Add(row);
                    continue;
                }
                row.Target = new NavTarget { Workbook = ((Excel.Workbook)((Excel.Worksheet)cell.Worksheet).Parent).Name, Sheet = item.Sheet, Address = item.Address };
                object v = null;
                string format = null;
                try { v = cell.Value2; } catch { }
                try { format = cell.NumberFormat as string; } catch { }
                try { if ((bool)cell.HasFormula) row.Formula = cell.Formula as string; } catch { }
                row.Value = ValueFormatter.Format(v, format);
                row.IsError = v is int;
                if (item.Baseline is double b)
                {
                    row.Baseline = ValueFormatter.Format(b, format);
                    if (v is double d)
                    {
                        row.Changed = !WatchText.Same(b, d);
                        if (row.Changed)
                        {
                            double delta = d - b;
                            if (NumberFormats.IsDate(format ?? "")) row.Change = WatchText.Days(b, d);
                            else
                            {
                                string text = Formats.ValueHints.Readable(delta);
                                if (!string.IsNullOrEmpty(format) && format != "General")
                                    text = ValueFormatter.Format(Math.Abs(delta), format);
                                row.Change = WatchText.Signed(delta, text);
                                var pct = WatchText.Percent(b, d);
                                if (pct != null && !(format ?? "").Contains("%")) row.Change += "   " + pct;
                            }
                        }
                    }
                    else { row.Changed = true; row.Change = "was " + row.Baseline; }
                }
                else if (item.BaselineText != null)
                {
                    row.Baseline = item.BaselineText;
                    row.Changed = item.BaselineText != row.Value;
                    if (row.Changed) row.Change = "was " + (item.BaselineText.Length == 0 ? "blank" : item.BaselineText);
                }
                row.JustChanged = LastValue.TryGetValue(item.Id, out var last) && last != row.Value;
                LastValue[item.Id] = row.Value;
                rows.Add(row);
            }
            return rows;
        }

        // ===================== labels =====================

        /// <summary>Finds row labels and period headings on one sheet, reading the sheet in blocks it caches.</summary>
        private sealed class LabelFinder
        {
            private readonly Excel.Worksheet _ws;
            private readonly Dictionary<int, string> _rowLabels = new Dictionary<int, string>();
            private readonly Dictionary<string, string> _periods = new Dictionary<string, string>();

            public LabelFinder(Excel.Worksheet ws) { _ws = ws; }

            public string RowLabel(int row, int col)
            {
                if (col <= 1) return "";
                if (_rowLabels.TryGetValue(row * 20000 + col, out var hit)) return hit;
                string label = "";
                try
                {
                    int from = Math.Max(1, col - 40);
                    var values = Block(row, from, row, col - 1);
                    label = Audit.AuditTools.RowLabel(values, 1, values.GetLength(1));
                }
                catch { }
                return _rowLabels[row * 20000 + col] = label;
            }

            /// <summary>The period heading above the cell (timeline row), else the column heading.</summary>
            public string Period(int row, int col)
            {
                if (row <= 1) return "";
                string key = row + ":" + col;
                if (_periods.TryGetValue(key, out var hit)) return hit;
                string text = "";
                try
                {
                    int top = Math.Max(1, row - 200), left = Math.Max(1, col - 60), right = Math.Min(16384, col + 60);
                    var v = Block(top, left, row - 1, right);
                    int rows = v.GetLength(0) - 1, cols = v.GetLength(1) - 1;
                    Func<int, int, object> at = (r, c) => v[r, c];
                    int c0 = col - left + 1;
                    int tr = WatchText.TimelineRow(rows, cols, at, c0);
                    if (tr == 0) tr = WatchText.HeadingRow(rows, at, c0);
                    if (tr > 0)
                    {
                        var cell = (Excel.Range)_ws.Cells[top + tr - 1, col];
                        text = ValueFormatter.Format(v[tr, c0], ValueFormatter.NumberFormatOf(cell));
                        // A year shows as 2026, not 2,026.
                        if (v[tr, c0] is double y && y == Math.Floor(y) && y >= 1800 && y <= 2300 && text.Replace(",", "") == y.ToString("0"))
                            text = y.ToString("0");
                    }
                }
                catch { }
                return _periods[key] = text;
            }

            /// <summary>Values of a block as a 1-based array with one spare row and column, so indexes match the block.</summary>
            private object[,] Block(int r1, int c1, int r2, int c2)
            {
                var raw = _ws.Range[_ws.Cells[r1, c1], _ws.Cells[r2, c2]].Value2;
                int rows = r2 - r1 + 1, cols = c2 - c1 + 1;
                var a = new object[rows + 1, cols + 1];
                if (raw is object[,] m)
                {
                    for (int r = 1; r <= rows; r++)
                        for (int c = 1; c <= cols; c++)
                            a[r, c] = m[r, c];
                }
                else a[1, 1] = raw;
                return a;
            }
        }
    }
}
