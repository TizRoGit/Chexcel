using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Focus view: more room for the grid. Collapses the ribbon to its tabs (the Quick Access Toolbar stays), hides the
    /// formula bar, status bar and row / column headings, turns on editing directly in cells (so formulas can still be
    /// edited without the formula bar) and maximises Excel; the same command puts everything back as it was. Excel thread.
    /// </summary>
    internal static class FocusView
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        private static bool _on;
        private static bool _formulaBar, _statusBar, _collapsedRibbon, _editInCell;
        private static Excel.XlWindowState _appState;
        // Headings are kept per window and sheet ("Book|window number|Sheet") → shown before focus view.
        private static readonly Dictionary<string, bool> Headings = new Dictionary<string, bool>();
        private static Excel.AppEvents_SheetActivateEventHandler _sheetActivate;
        private static Excel.AppEvents_WindowActivateEventHandler _windowActivate;

        public static void Toggle()
        {
            if (_on) Exit(); else Enter();
        }

        private static void Enter()
        {
            _formulaBar = App.DisplayFormulaBar;
            _statusBar = App.DisplayStatusBar;
            _appState = App.WindowState;
            _editInCell = App.EditDirectlyInCell;
            // Saved, so a crash or quit in focus view can't leave Excel without its formula bar next time.
            // The ribbon is collapsed to its tabs, not hidden, so the Quick Access Toolbar stays (a Focus View button there
            // toggles it back). Only a ribbon Chexcel collapsed is expanded again afterwards.
            _collapsedRibbon = !RibbonCollapsed();
            Settings.Current.FocusRestore = $"{(_formulaBar ? 1 : 0)}{(_statusBar ? 1 : 0)}{(_collapsedRibbon ? 1 : 0)}{(_editInCell ? 1 : 0)}";
            Settings.Save();
            _on = true;
            Headings.Clear();
            HideHeadings();
            App.DisplayFormulaBar = false;
            App.DisplayStatusBar = false;
            try { App.EditDirectlyInCell = true; } catch { }
            if (_collapsedRibbon) ToggleRibbon();
            try { App.WindowState = Excel.XlWindowState.xlMaximized; } catch { }
            _sheetActivate = sh => { if (_on) HideHeadings(); };
            _windowActivate = (wb, w) => { if (_on) HideHeadings(); };
            App.SheetActivate += _sheetActivate;
            App.WindowActivate += _windowActivate;
            var keys = Settings.Current.Hotkeys.TryGetValue(CommandIds.FocusView, out var k) && !string.IsNullOrEmpty(k) ? Hotkeys.Describe(k) : null;
            Log.Info("Focus view on");
            ShowTip(keys);
        }

        private static void Exit()
        {
            _on = false;
            try
            {
                if (_sheetActivate != null) App.SheetActivate -= _sheetActivate;
                if (_windowActivate != null) App.WindowActivate -= _windowActivate;
            }
            catch { }
            _sheetActivate = null; _windowActivate = null;
            if (_collapsedRibbon && RibbonCollapsed()) ToggleRibbon();
            _collapsedRibbon = false;
            App.DisplayFormulaBar = _formulaBar;
            App.DisplayStatusBar = _statusBar;
            try { App.EditDirectlyInCell = _editInCell; } catch { }
            // Put headings back sheet by sheet: DisplayHeadings applies to a window's active sheet, so each sheet
            // that had them is visited briefly with screen updating off, then the original sheet comes back.
            var active = App.ActiveWindow;
            Excel.Worksheet activeSheet = null;
            try { activeSheet = active?.ActiveSheet as Excel.Worksheet; } catch { }
            App.ScreenUpdating = false;
            try
            {
                foreach (Excel.Workbook wb in App.Workbooks)
                    foreach (Excel.Window w in wb.Windows)
                        foreach (Excel.Worksheet sh in wb.Worksheets)
                        {
                            if (!Headings.TryGetValue(Key(wb, w, sh), out bool shown) || !shown) continue;
                            try
                            {
                                if (!(w.ActiveSheet is Excel.Worksheet cur) || cur.Name != sh.Name) { w.Activate(); sh.Activate(); }
                                w.DisplayHeadings = true;
                            }
                            catch { }
                        }
                try { active?.Activate(); activeSheet?.Activate(); } catch { }
            }
            finally { App.ScreenUpdating = true; }
            Headings.Clear();
            try { if (_appState != Excel.XlWindowState.xlMaximized) App.WindowState = _appState; } catch { }
            Settings.Current.FocusRestore = null;
            Settings.Save();
            Log.Info("Focus view off");
        }

        /// <summary>Hides headings on the active sheet of the active window, remembering whether they were shown.</summary>
        private static void HideHeadings()
        {
            try
            {
                var w = App.ActiveWindow;
                if (w == null || !(w.ActiveSheet is Excel.Worksheet sheet)) return;
                string key = Key((Excel.Workbook)sheet.Parent, w, sheet);
                if (!Headings.ContainsKey(key)) Headings[key] = w.DisplayHeadings;
                w.DisplayHeadings = false;
            }
            catch { }
        }

        /// <summary>The ribbon shows only its tab names (Excel's Collapse the Ribbon / Ctrl+F1).</summary>
        private static bool RibbonCollapsed()
        {
            try { return (bool)((dynamic)App.CommandBars).GetPressedMso("MinimizeRibbon"); }
            catch { return false; }
        }

        private static void ToggleRibbon()
        {
            try { ((dynamic)App.CommandBars).ExecuteMso("MinimizeRibbon"); }
            catch (Exception ex) { Log.Error("Focus view: collapse ribbon", ex); }
        }

        private static string Key(Excel.Workbook wb, Excel.Window w, Excel.Worksheet sh) => wb.Name + "|" + w.WindowNumber + "|" + sh.Name;

        /// <summary>Says how to get back.</summary>
        private static void ShowTip(string keys)
        {
            var owner = new IntPtr(App.Hwnd);
            string text = keys != null ? $"Focus view · {keys} to return" : "Focus view · run Chexcel_FocusView again to return";
            UI.UiThread.Post(() => UI.Toast.Show(owner, text));
        }

        /// <summary>At start-up: if Excel closed while in focus view, bring back the formula and status bars, the ribbon and the edit-in-cell setting.</summary>
        public static void RecoverAfterRestart()
        {
            var saved = Settings.Current.FocusRestore;
            if (string.IsNullOrEmpty(saved) || saved.Length < 2) return;
            try
            {
                App.DisplayFormulaBar = saved[0] == '1';
                App.DisplayStatusBar = saved[1] == '1';
                if (saved.Length > 2 && saved[2] == '1' && RibbonCollapsed()) ToggleRibbon();
                if (saved.Length > 3) App.EditDirectlyInCell = saved[3] == '1';
            }
            catch { }
            Settings.Current.FocusRestore = null;
            Settings.Save();
        }
    }
}
