using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>
    /// Moves Excel's selection to explorer targets and keeps a back/forward history of jumps
    /// (shared by the explorer popup and the Jump back / forward commands). Main thread only.
    /// </summary>
    internal static class Navigator
    {
        private const int MaxHistory = 100;
        private static readonly List<NavTarget> Back = new List<NavTarget>();
        private static readonly List<NavTarget> Forward = new List<NavTarget>();

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>
        /// Excel thread: the window of the active workbook. Each workbook has its own top-level window, and
        /// Application.Hwnd is always the first one, so it can't be used to follow a move to another workbook.
        /// </summary>
        public static IntPtr ActiveWindowHwnd()
        {
            try { int h = App.ActiveWindow?.Hwnd ?? 0; if (h != 0) return new IntPtr(h); } catch { }
            try { return new IntPtr(App.Hwnd); } catch { return IntPtr.Zero; }
        }

        /// <summary>The active cell (or selection) as a target.</summary>
        public static NavTarget Current()
        {
            try
            {
                var sel = App.Selection as Excel.Range ?? App.ActiveCell;
                if (sel == null) return null;
                var ws = (Excel.Worksheet)sel.Worksheet;
                return new NavTarget { Workbook = ((Excel.Workbook)ws.Parent).Name, Sheet = ws.Name, Address = sel.Address[false, false] };
            }
            catch { return null; }
        }

        /// <summary>Selects the target. Returns false (and sets the status bar) if it cannot be reached.</summary>
        public static bool Goto(NavTarget t)
        {
            if (t == null) return false;
            try
            {
                var wb = App.Workbooks[t.Workbook];
                var ws = (Excel.Worksheet)wb.Worksheets[t.Sheet];
                if (ws.Visible != Excel.XlSheetVisibility.xlSheetVisible)
                {
                    App.StatusBar = $"Chexcel: sheet '{t.Sheet}' is hidden.";
                    return false;
                }
                var rng = ws.Range[t.Address];
                App.Goto(rng, false);
                var first = (Excel.Range)rng.Cells[1, 1];
                bool hidden = false;
                try { hidden = (bool)first.EntireRow.Hidden || (bool)first.EntireColumn.Hidden; } catch { }
                if (!hidden) EnsureVisible(first);
                Repaint();
                App.StatusBar = hidden
                    ? (object)$"Chexcel: {t.Sheet}!{t.Address} is in a hidden or collapsed row or column (expand the grouping to see it)."
                    : false;
                return true;
            }
            catch (Exception ex)
            {
                Log.Error("Goto " + t, ex);
                try { App.StatusBar = "Chexcel: cannot go to " + t; } catch { }
                return false;
            }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool RedrawWindow(IntPtr hWnd, IntPtr rect, IntPtr region, uint flags);
        private const uint RDW_INVALIDATE = 0x1, RDW_ALLCHILDREN = 0x80, RDW_UPDATENOW = 0x100, RDW_FRAME = 0x400;

        /// <summary>
        /// While a Chexcel window has the keyboard, Excel moves the selection and scrolls but doesn't repaint its grid,
        /// so the sheet looked as if nothing happened. Force the redraw.
        /// </summary>
        public static void Repaint()
        {
            // Excel paints the grid from state it refreshes when ScreenUpdating comes back on or the sheet scrolls;
            // a plain window invalidate repaints the old picture. Do all three.
            try
            {
                App.ScreenUpdating = false;
                App.ScreenUpdating = true;
            }
            catch (Exception ex) { Log.Error("Repaint (screen updating)", ex); }
            try
            {
                var win = App.ActiveWindow;
                if (win != null)
                {
                    var pane = win.Panes[win.Panes.Count];
                    int row = pane.ScrollRow;
                    pane.SmallScroll(1, Type.Missing, Type.Missing, Type.Missing);
                    pane.ScrollRow = row;
                }
            }
            catch (Exception ex) { Log.Error("Repaint (scroll)", ex); }
            try { RedrawWindow(new IntPtr(App.Hwnd), IntPtr.Zero, IntPtr.Zero, RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW | RDW_FRAME); }
            catch (Exception ex) { Log.Error("Repaint", ex); }
        }

        /// <summary>The pane of the window in which the cell is visible, or null.</summary>
        private static Excel.Pane PaneShowing(Excel.Window win, Excel.Range cell)
        {
            var panes = win.Panes;
            for (int i = 1; i <= panes.Count; i++)
            {
                var p = panes[i];
                if (App.Intersect(p.VisibleRange, cell) != null) return p;
            }
            return null;
        }

        /// <summary>
        /// Goto without scrolling leaves the cell off screen when it is far away (or behind frozen panes):
        /// then scroll it to the top-left with a little context above and to the left.
        /// </summary>
        private static void EnsureVisible(Excel.Range cell)
        {
            try
            {
                var win = App.ActiveWindow;
                if (win == null || PaneShowing(win, cell) != null) return;
                // Scroll the main (bottom-right) pane; frozen rows / columns never move.
                var panes = win.Panes;
                var pane = panes[panes.Count];
                bool split = win.FreezePanes || win.Split;
                int firstRow = split ? win.SplitRow + 1 : 1, firstCol = split ? win.SplitColumn + 1 : 1;
                var vr = pane.VisibleRange;
                int r0 = vr.Row, r1 = vr.Row + vr.Rows.Count - 1, c0 = vr.Column, c1 = vr.Column + vr.Columns.Count - 1;
                if (cell.Row >= firstRow && (cell.Row < r0 || cell.Row > r1 - 1)) pane.ScrollRow = Math.Max(firstRow, cell.Row - 5);
                if (cell.Column >= firstCol && (cell.Column < c0 || cell.Column > c1 - 1)) pane.ScrollColumn = Math.Max(firstCol, cell.Column - 2);
            }
            catch (Exception ex) { Log.Error("Scroll into view", ex); }
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }

        /// <summary>
        /// If the window (e.g. the explorer) covers the active cell, scroll the sheet so the cell sits above the window
        /// (or below it when the window is near the top). Rows only: frozen rows and panes are left as they are.
        /// </summary>
        public static void KeepClearOf(IntPtr window)
        {
            try
            {
                if (window == IntPtr.Zero || !GetWindowRect(window, out var w)) return;
                var cell = App.ActiveCell;
                var win = App.ActiveWindow;
                if (cell == null || win == null) return;
                var pane = PaneShowing(win, cell);
                if (pane == null) return;
                int x1 = pane.PointsToScreenPixelsX((int)cell.Left), x2 = pane.PointsToScreenPixelsX((int)(cell.Left + cell.Width));
                int y1 = pane.PointsToScreenPixelsY((int)cell.Top), y2 = pane.PointsToScreenPixelsY((int)(cell.Top + cell.Height));
                bool overlaps = x1 < w.Right && x2 > w.Left && y1 < w.Bottom && y2 > w.Top;
                if (!overlaps) return;
                // Only the scrolling pane can move; a cell in frozen rows can't be uncovered by scrolling.
                if (pane.Index != win.Panes.Count) return;
                var visible = pane.VisibleRange;
                int rowsShown = visible.Rows.Count;
                double rowPx = Math.Max(1.0, (y2 - y1));
                int rowsAboveWindow = (int)((w.Top - pane.PointsToScreenPixelsY((int)visible.Top)) / rowPx);
                int target;
                if (rowsAboveWindow >= 3)
                    target = cell.Row - Math.Max(1, rowsAboveWindow / 2); // put the cell in the clear band above the window
                else
                {
                    int rowsBelowWindow = (int)((pane.PointsToScreenPixelsY((int)(visible.Top + visible.Height)) - w.Bottom) / rowPx);
                    if (rowsBelowWindow < 2) return; // the window covers the whole grid height
                    target = cell.Row - (rowsShown - Math.Max(1, rowsBelowWindow / 2));
                }
                int firstScrollable = win.FreezePanes || win.Split ? win.SplitRow + 1 : 1;
                pane.ScrollRow = Math.Max(firstScrollable, target);
                Repaint();
            }
            catch (Exception ex) { Log.Error("Keep clear of window", ex); }
        }

        /// <summary>Records <paramref name="from"/> as a place to come back to, then jumps to <paramref name="to"/>.</summary>
        public static void Jump(NavTarget from, NavTarget to)
        {
            if (from != null && !Same(from, to)) Push(Back, from);
            Forward.Clear();
            Goto(to);
        }

        /// <summary>Records a location in history without moving (e.g. the origin after browsing).</summary>
        public static void Record(NavTarget from)
        {
            if (from == null) return;
            Push(Back, from);
            Forward.Clear();
        }

        public static void GoBack()
        {
            if (Back.Count == 0) { App.StatusBar = "Chexcel: no earlier location."; return; }
            var here = Current();
            var to = Pop(Back);
            if (here != null) Push(Forward, here);
            Goto(to);
        }

        public static void GoForward()
        {
            if (Forward.Count == 0) { App.StatusBar = "Chexcel: no later location."; return; }
            var here = Current();
            var to = Pop(Forward);
            if (here != null) Push(Back, here);
            Goto(to);
        }

        internal static bool Same(NavTarget a, NavTarget b) =>
            a != null && b != null && a.Workbook == b.Workbook && a.Sheet == b.Sheet && a.Address == b.Address;

        private static void Push(List<NavTarget> stack, NavTarget t)
        {
            if (stack.Count > 0 && Same(stack[stack.Count - 1], t)) return;
            stack.Add(t);
            if (stack.Count > MaxHistory) stack.RemoveAt(0);
        }

        private static NavTarget Pop(List<NavTarget> stack)
        {
            var t = stack[stack.Count - 1];
            stack.RemoveAt(stack.Count - 1);
            return t;
        }
    }
}
