using System;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Clean Up: tidies the active workbook for sending. On every visible worksheet: collapse row/column grouping
    /// to the top level, set zoom (85% by default), scroll to the top-left and select A1; then finish on the
    /// first visible sheet. Only the view changes; no cell contents or formats are touched.
    /// </summary>
    internal static class CleanUp
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>Asks for the zoom Clean Up uses and remembers it.</summary>
        public static void SetZoom()
        {
            object v = App.InputBox($"Zoom level for Clean Up, in percent (10–400). Currently {Settings.Current.CleanUpZoom}%.",
                                    "Chexcel – Clean Up zoom", Settings.Current.CleanUpZoom, Type: 1);
            if (!(v is double d)) return;
            int zoom = (int)Math.Round(d);
            if (zoom < 10 || zoom > 400) { App.StatusBar = "Chexcel: zoom must be between 10% and 400%."; return; }
            Settings.Current.CleanUpZoom = zoom;
            Settings.Save();
            App.StatusBar = $"Chexcel: Clean Up will now set every sheet to {zoom}%.";
        }

        public static void Run()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            int zoom = Math.Max(10, Math.Min(400, Settings.Current.CleanUpZoom));
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            int done = 0;
            Excel.Worksheet first = null;
            try
            {
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    if (ws.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                    if (first == null) first = ws;
                    try
                    {
                        ws.Activate();
                        try { ws.Outline.ShowLevels(1, 1); } catch { /* sheet has no outline */ }
                        var win = App.ActiveWindow;
                        win.Zoom = zoom;
                        win.ScrollRow = 1;
                        win.ScrollColumn = 1;
                        // With frozen panes, scroll every pane back too.
                        for (int i = 1; i <= win.Panes.Count; i++)
                        {
                            try { win.Panes[i].ScrollRow = 1; win.Panes[i].ScrollColumn = 1; } catch { }
                        }
                        ((Excel.Range)ws.Range["A1"]).Select();
                        done++;
                    }
                    catch (Exception ex) { Log.Error("Clean up: " + ws.Name, ex); }
                }
                first?.Activate();
            }
            finally { App.ScreenUpdating = screen; }
            App.StatusBar = $"Chexcel: cleaned up {done} sheet(s) — A1 selected, zoom {zoom}%, grouping collapsed.";
        }
    }
}
