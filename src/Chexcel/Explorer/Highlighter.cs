using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    public enum HighlightKind { Explored, Precedent, Dependent }

    /// <summary>
    /// Marks cells for the explorer with a temporary fill: the explored cell in pink and the cell of
    /// the selected row in bright blue. The cells' own fill is saved first and put back as soon as a cell is no longer
    /// marked, when the explorer closes, and before the workbook is saved or closed (so the marks are never saved).
    /// The fill is drawn by Excel itself, so it scrolls, zooms and redraws with the grid.
    /// <para>Writing a fill clears Excel's undo list, as any add-in edit does.</para>
    /// </summary>
    internal static class Highlighter
    {
        public struct Item
        {
            public NavTarget Target;
            public HighlightKind Kind;
            public bool Selected;
        }

        private const int MaxCells = 2000;                           // larger ranges are only selected, not filled
        private const int ExploredFill = 204 << 16 | 102 << 8 | 255; // RGB(255,102,204) hot pink (Excel colours are BGR)
        private const int SelectedFill = 255 << 16 | 200 << 8 | 0;   // RGB(0,200,255) bright blue

        private sealed class Saved
        {
            public string Book, Sheet, Address;
            public int Colour;
            public List<(string Cell, object Pattern, object Color, object PatternColor, object Tint)> Cells;
        }

        private static readonly object Gate = new object();
        private static List<(NavTarget Target, int Colour)> _wanted = new List<(NavTarget, int)>();
        private static readonly Dictionary<string, Saved> Applied = new Dictionary<string, Saved>(StringComparer.OrdinalIgnoreCase);
        private static readonly Dictionary<string, bool> WasSaved = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        private static bool _queued, _hooked;

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>UI thread: the cells the explorer shows. Only the explored cell and the selected row are filled.</summary>
        public static void SetItems(IntPtr excelHwnd, IEnumerable<Item> items)
        {
            var wanted = new List<(NavTarget, int)>();
            foreach (var it in items)
            {
                if (it.Target == null) continue;
                if (it.Selected) wanted.Add((it.Target, SelectedFill));
                else if (it.Kind == HighlightKind.Explored) wanted.Add((it.Target, ExploredFill));
            }
            // The selected cell's colour wins where it is also the explored cell.
            wanted = wanted.GroupBy(w => KeyOf(w.Item1)).Select(g => g.OrderByDescending(w => w.Item2 == SelectedFill).First()).ToList();
            lock (Gate) _wanted = wanted;
            Queue();
        }

        /// <summary>UI thread: remove every mark (explorer closed or highlighting switched off).</summary>
        public static void Stop()
        {
            lock (Gate) _wanted = new List<(NavTarget, int)>();
            Queue();
        }

        private static void Queue()
        {
            lock (Gate)
            {
                if (_queued) return;
                _queued = true;
            }
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                lock (Gate) _queued = false;
                try { Sync(); }
                catch (Exception ex) { Log.Error("Explorer highlight", ex); }
            });
        }

        private static string KeyOf(NavTarget t) => t.Workbook + "|" + t.Sheet + "|" + t.Address;

        /// <summary>Excel thread: restore cells no longer wanted, fill the new ones.</summary>
        private static void Sync()
        {
            Hook();
            List<(NavTarget Target, int Colour)> wanted;
            lock (Gate) wanted = _wanted;
            var keep = new HashSet<string>(wanted.Select(w => KeyOf(w.Target) + "#" + w.Colour), StringComparer.OrdinalIgnoreCase);
            foreach (var key in Applied.Keys.ToList())
                if (!keep.Contains(key)) Restore(key);
            foreach (var (t, colour) in wanted)
            {
                string key = KeyOf(t) + "#" + colour;
                if (Applied.ContainsKey(key)) continue;
                try { Apply(key, t, colour); }
                catch (Exception ex) { Log.Info("Explorer highlight skipped " + t.Address + ": " + ex.Message); }
            }
            RestoreSavedFlags();
        }

        private static Excel.Range Resolve(string book, string sheet, string address)
        {
            try
            {
                var wb = App.Workbooks[book];
                var ws = (Excel.Worksheet)wb.Worksheets[sheet];
                return ws.Range[address];
            }
            catch { return null; }
        }

        private static void Apply(string key, NavTarget t, int colour)
        {
            var rng = Resolve(t.Workbook, t.Sheet, t.Address);
            if (rng == null || rng.CountLarge > MaxCells) return;
            var ws = (Excel.Worksheet)rng.Worksheet;
            if (ws.ProtectContents) return;
            var wb = (Excel.Workbook)ws.Parent;
            if (!WasSaved.ContainsKey(wb.Name)) WasSaved[wb.Name] = wb.Saved;
            var saved = new Saved { Book = t.Workbook, Sheet = t.Sheet, Address = t.Address, Colour = colour, Cells = new List<(string, object, object, object, object)>() };
            foreach (Excel.Range cell in rng.Cells)
            {
                var i = cell.Interior;
                object pattern = i.Pattern;
                // Gradient fills can't be read back exactly; leave those cells alone.
                if (pattern is int p && p == 4000) continue;
                saved.Cells.Add((cell.Address[false, false], pattern, i.Color, i.PatternColor, i.TintAndShade));
            }
            Applied[key] = saved;
            foreach (var c in saved.Cells)
            {
                var i = ws.Range[c.Cell].Interior;
                i.Pattern = Excel.XlPattern.xlPatternSolid;
                i.Color = colour;
            }
        }

        private static void Restore(string key)
        {
            if (!Applied.TryGetValue(key, out var s)) return;
            Applied.Remove(key);
            var rng = Resolve(s.Book, s.Sheet, s.Address);
            if (rng == null) return;
            var ws = (Excel.Worksheet)rng.Worksheet;
            foreach (var c in s.Cells)
            {
                try
                {
                    var i = ws.Range[c.Cell].Interior;
                    if (c.Pattern is int p && p == (int)Excel.XlPattern.xlPatternNone) { i.Pattern = Excel.XlPattern.xlPatternNone; continue; }
                    i.Pattern = c.Pattern;
                    i.Color = c.Color;
                    if (!(c.PatternColor is DBNull)) i.PatternColor = c.PatternColor;
                    if (!(c.Tint is DBNull)) i.TintAndShade = c.Tint;
                }
                catch (Exception ex) { Log.Info("Explorer highlight restore " + c.Cell + ": " + ex.Message); }
            }
        }

        /// <summary>A workbook that was saved before marking counts as saved again once its marks are gone.</summary>
        private static void RestoreSavedFlags()
        {
            foreach (var book in WasSaved.Keys.ToList())
            {
                if (Applied.Values.Any(s => string.Equals(s.Book, book, StringComparison.OrdinalIgnoreCase))) continue;
                try { if (WasSaved[book]) App.Workbooks[book].Saved = true; } catch { }
                WasSaved.Remove(book);
            }
        }

        private static void RestoreBook(string book)
        {
            foreach (var key in Applied.Where(kv => string.Equals(kv.Value.Book, book, StringComparison.OrdinalIgnoreCase)).Select(kv => kv.Key).ToList())
                Restore(key);
        }

        /// <summary>Never let a mark be saved: take marks off before a save or close, and put them back after a save.</summary>
        private static void Hook()
        {
            if (_hooked) return;
            _hooked = true;
            App.WorkbookBeforeSave += (Excel.Workbook wb, bool saveAsUi, ref bool cancel) =>
            {
                try
                {
                    string name = wb.Name;
                    if (!Applied.Values.Any(s => s.Book == name)) return;
                    RestoreBook(name);
                    WasSaved.Remove(name);
                    // Re-mark once the save has finished.
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { Sync(); try { App.Workbooks[name].Saved = true; } catch { } WasSaved[name] = true; }
                        catch (Exception ex) { Log.Error("Explorer highlight after save", ex); }
                    });
                }
                catch (Exception ex) { Log.Error("Explorer highlight before save", ex); }
            };
            App.WorkbookBeforeClose += (Excel.Workbook wb, ref bool cancel) =>
            {
                try
                {
                    string name = wb.Name;
                    RestoreBook(name);
                    if (WasSaved.TryGetValue(name, out var was) && was) wb.Saved = true;
                    WasSaved.Remove(name);
                }
                catch (Exception ex) { Log.Error("Explorer highlight before close", ex); }
            };
        }
    }
}
