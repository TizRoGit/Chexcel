using System;
using ExcelDna.Integration;
using Chexcel.Dependencies;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>
    /// Bridges the explorer window (UI thread) and the engine (Excel thread).
    /// Methods named Request* are called from the UI thread; they queue work onto Excel's thread
    /// and post results back to the UI thread.
    /// </summary>
    internal static class ExplorerController
    {
        private static ExplorerEngine _engine;
        private static NavTarget _origin;
        private static bool _prewarmQueued;

        /// <summary>The explorer's Include indirect tickbox. Off whenever a new explorer window opens.</summary>
        public static bool IncludeIndirect { get; private set; }

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        // ---------------- Excel thread ----------------

        /// <summary>Opens (or refreshes) the explorer on the active cell. Excel thread.</summary>
        public static void Show(ExplorerMode mode)
        {
            var cell = App.ActiveCell;
            if (cell == null) return;
            _origin = Navigator.Current();
            IncludeIndirect = false;
            _engine = new ExplorerEngine();
            var sw = System.Diagnostics.Stopwatch.StartNew();
            var root = Build(cell, mode);
            Log.Info($"Explorer {mode} root {root.Location} built in {sw.ElapsedMilliseconds} ms");
            var owner = new IntPtr(App.Hwnd);
            // The dependency index is built once the window is on screen, not before it.
            UiThread.Post(() => ExplorerWindow.ShowRoot(owner, root, newSession: true, sw, whenShown: PrewarmIndex));
        }

        private static ExplorerNode Build(Excel.Range cell, ExplorerMode mode) =>
            mode == ExplorerMode.Dependents ? _engine.CreateDependentsRoot(cell) : _engine.CreateRoot(cell);

        /// <summary>Builds the dependency index while the user is reading, so dependents open instantly.</summary>
        private static void PrewarmIndex()
        {
            if (_prewarmQueued) return;
            _prewarmQueued = true;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                _prewarmQueued = false;
                try { IndexManager.EnsureFresh(_origin?.Workbook, dynamic: false); }
                catch (Exception ex) { Log.Error("Index prewarm failed", ex); }
            });
        }

        // ---------------- UI thread → Excel thread ----------------

        private static void OnExcel(Action action) =>
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { action(); }
                catch (Exception ex) { Log.Error("Explorer request failed", ex); }
            });

        public static void RequestChildren(ExplorerNode node, Action<ExplorerNode> done) =>
            OnExcel(() =>
            {
                _engine?.LoadChildren(node);
                UiThread.Post(() => done(node));
            });

        public static void RequestExpandAll(ExplorerNode node, Action<ExplorerNode> done) =>
            OnExcel(() =>
            {
                _engine?.ExpandAll(node);
                UiThread.Post(() => done(node));
            });

        public static void RequestPath(ExplorerNode from, int start, int end, Action<ExplorerNode> done) =>
            OnExcel(() =>
            {
                var target = _engine?.EnsurePath(from, start, end);
                if (target != null) UiThread.Post(() => done(target));
            });

        public static void RequestSimplified(CellContext ctx, Action done) =>
            OnExcel(() =>
            {
                _engine?.EnsureSimplified(ctx);
                UiThread.Post(done);
            });

        /// <summary>F2: go to the cell (remembering the origin) and start editing it in Excel.</summary>
        public static void RequestEdit(NavTarget t) =>
            OnExcel(() =>
            {
                Navigator.Jump(_origin, t);
                try { App.ActiveWindow?.Activate(); } catch { }
                App.SendKeys("{F2}");
            });

        /// <summary>Ctrl+Backspace in the explorer: hand the keyboard to Excel (the explorer stays open).</summary>
        public static void RequestFocusExcel() =>
            OnExcel(() =>
            {
                SetForegroundWindow(new IntPtr(App.Hwnd));
                try { App.ActiveWindow?.Activate(); } catch { }
            });

        /// <summary>While the explorer is open, Ctrl+Backspace in Excel returns to it (Excel's own shortcut is restored on close).</summary>
        public static void SetReturnShortcut(bool on) =>
            OnExcel(() =>
            {
                try
                {
                    if (on) App.OnKey("^{BS}", "Chexcel_FocusExplorer");
                    else App.OnKey("^{BS}");
                }
                catch (Exception ex) { Log.Error("Ctrl+Backspace shortcut", ex); }
            });

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        /// <summary>Live navigation while browsing (no history entry).</summary>
        public static void RequestGoto(NavTarget t) => OnExcel(() => Navigator.Goto(t));

        /// <summary>
        /// Live navigation from a Chexcel window: go to the cell, keep the window in front of whichever workbook
        /// window is now active, and scroll so the cell isn't hidden underneath the window.
        /// </summary>
        public static void RequestGoto(NavTarget t, IntPtr window) =>
            OnExcel(() =>
            {
                if (!Navigator.Goto(t)) return;
                Navigator.KeepClearOf(window);
                var excel = Navigator.ActiveWindowHwnd();
                UI.Companion.FollowOwner(window, excel);
                UiThread.Post(() => UI.Companion.SetExcelHwnd(window, excel));
            });

        /// <summary>Enter: stay at the target, remembering the origin for Jump Back.</summary>
        public static void RequestJump(NavTarget t) => OnExcel(() => Navigator.Jump(_origin, t));

        /// <summary>
        /// The explorer closed: the selection stays where browsing left it. If that's not where the explorer was opened,
        /// the start cell goes into the Jump Back history so it's one keypress away.
        /// </summary>
        public static void RequestRememberOrigin() =>
            OnExcel(() =>
            {
                var here = Navigator.Current();
                if (_origin != null && here != null && !Navigator.Same(here, _origin)) Navigator.Record(_origin);
            });

        /// <summary>Re-root the explorer on a target cell (first cell of a range) in the given mode.</summary>
        public static void RequestReroot(NavTarget t, ExplorerMode mode, Action<ExplorerNode> done) =>
            OnExcel(() =>
            {
                var wb = App.Workbooks[t.Workbook];
                var ws = (Excel.Worksheet)wb.Worksheets[t.Sheet];
                var cell = (Excel.Range)ws.Range[t.Address].Cells[1, 1];
                if (_engine == null) _engine = new ExplorerEngine { IncludeIndirect = IncludeIndirect };
                var root = Build(cell, mode);
                UiThread.Post(() => done(root));
            });

        /// <summary>Include indirect ticked or cleared: rebuild the current root with or without OFFSET / INDIRECT targets.</summary>
        public static void RequestIncludeIndirect(bool on, NavTarget root, ExplorerMode mode, Action<ExplorerNode> done) =>
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                ExplorerNode node = null;
                try
                {
                    IncludeIndirect = on;
                    if (on)
                    {
                        try { App.StatusBar = "Chexcel: finding OFFSET / INDIRECT targets…"; } catch { }
                        IndexManager.RefreshDynamic();
                    }
                    _engine = new ExplorerEngine { IncludeIndirect = on };
                    var wb = App.Workbooks[root.Workbook];
                    var ws = (Excel.Worksheet)wb.Worksheets[root.Sheet];
                    var cell = (Excel.Range)ws.Range[root.Address].Cells[1, 1];
                    node = Build(cell, mode);
                }
                catch (Exception ex) { Log.Error("Include indirect", ex); }
                finally { try { App.StatusBar = false; } catch { } }
                UiThread.Post(() => done(node)); // null: the window keeps its tree and re-enables the box
            });

        /// <summary>Window closed: the tickbox goes back to off.</summary>
        public static void ResetIncludeIndirect() => IncludeIndirect = false;

        /// <summary>Ctrl+L: explore whatever cell is active in Excel now.</summary>
        public static void RequestExploreActiveCell(ExplorerMode mode, Action<ExplorerNode> done) =>
            OnExcel(() =>
            {
                var cell = App.ActiveCell;
                if (cell == null) return;
                _origin = Navigator.Current();
                if (_engine == null) _engine = new ExplorerEngine { IncludeIndirect = IncludeIndirect };
                var root = Build(cell, mode);
                UiThread.Post(() => done(root));
            });
    }
}
