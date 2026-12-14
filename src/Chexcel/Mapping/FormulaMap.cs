using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Xml.Linq;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Mapping
{
    /// <summary>
    /// The formula map: colours every number and formula on a sheet by type and hatches inconsistent formulas.
    /// Original fills are captured first and restored exactly when the map is toggled off. A copy of the
    /// captured fills is stored in the workbook (custom XML part), so a map that was saved or survived a crash
    /// can still be removed. Excel thread only.
    /// </summary>
    internal static class FormulaMap
    {
        public const string XmlNamespace = "urn:chexcel:formulamap";
        private const int MaxChunkCells = 1_000_000;

        // Fill colours (RGB).
        public static readonly Dictionary<MapCategory, (byte R, byte G, byte B)> Colours = new Dictionary<MapCategory, (byte, byte, byte)>
        {
            [MapCategory.Input] = (255, 230, 153),            // amber: hardcoded inputs
            [MapCategory.Calculation] = (221, 235, 247),      // pale blue: same-sheet calculation
            [MapCategory.OffSheet] = (214, 238, 212),         // pale green: link from another sheet
            [MapCategory.External] = (248, 203, 173),         // orange: other workbook
            [MapCategory.EmbeddedHardcode] = (246, 198, 214), // pink: number hidden inside a formula
        };
        public static readonly (byte R, byte G, byte B) InconsistentColour = (192, 0, 0);
        public static readonly (byte R, byte G, byte B) ChangeColour = (230, 120, 40);

        internal sealed class SheetMap
        {
            public string Book, SheetKey, SheetName;
            public List<FillState> Saved;
            public Dictionary<MapCategory, int> Counts = new Dictionary<MapCategory, int>();
            public int Inconsistent, Changes;
            public long Ms;
        }

        private static readonly Dictionary<string, SheetMap> Active = new Dictionary<string, SheetMap>(StringComparer.OrdinalIgnoreCase);
        private static Excel.Application _app;

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Hook()
        {
            if (_app != null) return;
            _app = App;
            _app.WorkbookBeforeSave += OnBeforeSave;
        }

        // ===================== commands =====================

        public static void ToggleActiveSheet()
        {
            if (!(App.ActiveSheet is Excel.Worksheet ws)) return;
            var wb = (Excel.Workbook)ws.Parent;
            if (Active.ContainsKey(Key(wb, ws)) || FindParts(wb, SheetKey(ws)).Count > 0) Remove(wb, ws);
            else Apply(wb, ws, showLegend: true);
        }

        public static void MapAllSheets()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            SheetMap last = null;
            foreach (Excel.Worksheet ws in wb.Worksheets)
                if (!Active.ContainsKey(Key(wb, ws)) && FindParts(wb, SheetKey(ws)).Count == 0)
                    last = Apply(wb, ws, showLegend: false) ?? last;
            if (App.ActiveSheet is Excel.Worksheet active && Active.TryGetValue(Key(wb, active), out var m)) ShowLegend(m);
            else if (last != null) ShowLegend(last);
        }

        public static void ClearAll()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            int n = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
                if (Active.ContainsKey(Key(wb, ws)) || FindParts(wb, SheetKey(ws)).Count > 0) { Remove(wb, ws); n++; }
            App.StatusBar = n == 0 ? "Chexcel: no formula maps to clear." : $"Chexcel: removed the formula map from {n} sheet(s).";
            UiThread.Post(MapLegendWindow.CloseIfOpen);
        }

        /// <summary>Removes the map from a sheet identified by name (used by the legend window).</summary>
        public static void RemoveByName(string book, string sheet)
        {
            try
            {
                var wb = App.Workbooks[book];
                var ws = (Excel.Worksheet)wb.Worksheets[sheet];
                Remove(wb, ws);
            }
            catch (Exception ex) { Log.Error("Remove map failed", ex); }
        }

        // ===================== apply =====================

        private static SheetMap Apply(Excel.Workbook wb, Excel.Worksheet ws, bool showLegend)
        {
            if (ws.ProtectContents)
            {
                App.StatusBar = $"Chexcel: '{ws.Name}' is protected; unprotect it to show the formula map.";
                return null;
            }
            var sw = Stopwatch.StartNew();
            string sheet = ws.Name;
            var names = NameTargets(wb, sheet);
            var map = new SheetMap { Book = wb.Name, SheetKey = SheetKey(ws), SheetName = sheet };

            var categoryRuns = new Dictionary<MapCategory, List<(int, int, int, int)>>();
            var inconsistent = new List<(int, int, int, int)>();
            var changes = new List<(int, int, int, int)>();
            var cache = new Dictionary<string, MapCategory>(StringComparer.Ordinal);

            var ur = Infrastructure.Used.Readable(ws);
            int row0 = ur.Row, col0 = ur.Column, rows = ur.Rows.Count, cols = ur.Columns.Count;
            int rowsPerChunk = Math.Max(1, MaxChunkCells / Math.Max(1, cols));
            for (int r = row0; r < row0 + rows; r += rowsPerChunk)
            {
                int r2 = Math.Min(row0 + rows - 1, r + rowsPerChunk - 1);
                Excel.Range block = ws.Range[ws.Cells[r, col0], ws.Cells[r2, col0 + cols - 1]];
                var a1 = Editing.CellSnapshot.As2D(Read(block, "Formula2", () => block.Formula));
                var r1c1 = Editing.CellSnapshot.As2D(Read(block, "Formula2R1C1", () => block.FormulaR1C1));
                var values = Editing.CellSnapshot.As2D(block.Value2);
                int nRows = r2 - r + 1;

                for (int i = 1; i <= nRows; i++)
                {
                    int row = r + i - 1;
                    var keys = new string[cols];
                    var cats = new MapCategory[cols];
                    for (int j = 1; j <= cols; j++)
                    {
                        if (r1c1[i, j] is string k && k.StartsWith("=", StringComparison.Ordinal))
                        {
                            keys[j - 1] = k;
                            if (!cache.TryGetValue(k, out var cat))
                                cache[k] = cat = Classifier.ClassifyFormula((string)a1[i, j], sheet, names);
                            cats[j - 1] = cat;
                        }
                        else if (values[i, j] is double || values[i, j] is bool)
                        {
                            cats[j - 1] = MapCategory.Input;
                        }
                    }
                    AddRuns(row, col0, cats, categoryRuns);
                    var marks = Classifier.RowConsistency(keys);
                    for (int j = 0; j < cols; j++)
                    {
                        if (marks[j] == ConsistencyMark.Inconsistent) inconsistent.Add((row, col0 + j, row, col0 + j));
                        else if (marks[j] == ConsistencyMark.PatternChange) changes.Add((row, col0 + j, row, col0 + j));
                    }
                }
            }

            // Capture what we are about to overwrite; leave gradient-filled cells alone (their fills can't be rebuilt exactly).
            var allRuns = categoryRuns.Values.SelectMany(l => l).ToList();
            map.Saved = FillStore.Capture(ws, allRuns);
            var gradients = new HashSet<(int, int)>();
            foreach (var s in map.Saved.Where(s => s.IsGradient))
                for (int rr = s.R1; rr <= s.R2; rr++) for (int cc = s.C1; cc <= s.C2; cc++) gradients.Add((rr, cc));
            if (gradients.Count > 0)
            {
                foreach (var key in categoryRuns.Keys.ToList()) categoryRuns[key] = ExcludeCells(categoryRuns[key], gradients);
                inconsistent = ExcludeCells(inconsistent, gradients);
                changes = ExcludeCells(changes, gradients);
                map.Saved.RemoveAll(s => s.IsGradient);
            }

            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try
            {
                foreach (var kv in categoryRuns)
                {
                    var (cr, cg, cb) = Colours[kv.Key];
                    double colour = cr + cg * 256 + cb * 65536;
                    foreach (var addr in Batch(kv.Value))
                    {
                        var interior = ws.Range[addr].Interior;
                        interior.Pattern = Excel.XlPattern.xlPatternSolid;
                        interior.Color = colour;
                    }
                    map.Counts[kv.Key] = kv.Value.Sum(x => x.Item4 - x.Item2 + 1);
                }
                foreach (var addr in Batch(changes))
                {
                    var i = ws.Range[addr].Interior;
                    i.Pattern = Excel.XlPattern.xlPatternGray8;
                    i.PatternColor = ChangeColour.R + ChangeColour.G * 256 + ChangeColour.B * 65536;
                }
                foreach (var addr in Batch(inconsistent))
                {
                    var i = ws.Range[addr].Interior;
                    i.Pattern = Excel.XlPattern.xlPatternUp;
                    i.PatternColor = InconsistentColour.R + InconsistentColour.G * 256 + InconsistentColour.B * 65536;
                }
            }
            finally { App.ScreenUpdating = screen; }

            map.Inconsistent = inconsistent.Count;
            map.Changes = changes.Count;
            map.Ms = sw.ElapsedMilliseconds;
            Active[Key(wb, ws)] = map;
            SavePart(wb, map);

            Log.Info($"Formula map on {sheet}: {map.Counts.Values.Sum():N0} cells, {cache.Count} distinct formulas, " +
                     $"{map.Inconsistent} inconsistent, {map.Changes} pattern changes, {map.Saved.Count} fill blocks saved, {map.Ms} ms");
            App.StatusBar = $"Chexcel: formula map on '{sheet}' ({map.Inconsistent} inconsistent formulas). Formula Map again to remove.";
            if (showLegend) ShowLegend(map);
            return map;
        }

        private static object Read(Excel.Range rng, string property, Func<object> fallback)
        {
            try { return rng.GetType().InvokeMember(property, BindingFlags.GetProperty, null, rng, null); }
            catch { return fallback(); }
        }

        /// <summary>Merges each row's consecutive same-category cells into runs.</summary>
        private static void AddRuns(int row, int col0, MapCategory[] cats, Dictionary<MapCategory, List<(int, int, int, int)>> into)
        {
            int j = 0;
            while (j < cats.Length)
            {
                var c = cats[j];
                int k = j + 1;
                while (k < cats.Length && cats[k] == c) k++;
                if (c != MapCategory.None)
                {
                    if (!into.TryGetValue(c, out var list)) into[c] = list = new List<(int, int, int, int)>();
                    list.Add((row, col0 + j, row, col0 + k - 1));
                }
                j = k;
            }
        }

        private static List<(int, int, int, int)> ExcludeCells(List<(int, int, int, int)> rects, HashSet<(int, int)> cells)
        {
            var result = new List<(int, int, int, int)>();
            foreach (var (r1, c1, r2, c2) in rects)
                for (int r = r1; r <= r2; r++)
                {
                    int start = -1;
                    for (int c = c1; c <= c2 + 1; c++)
                    {
                        bool keep = c <= c2 && !cells.Contains((r, c));
                        if (keep && start < 0) start = c;
                        if (!keep && start >= 0) { result.Add((r, start, r, c - 1)); start = -1; }
                    }
                }
            return result;
        }

        /// <summary>Joins rectangles into comma-separated addresses of at most ~250 characters (Range() limit is 255).</summary>
        private static IEnumerable<string> Batch(IEnumerable<(int R1, int C1, int R2, int C2)> rects)
        {
            var sb = new StringBuilder();
            foreach (var r in rects)
            {
                string a = A1Area.FromRange(r.R1, r.C1, r.R2, r.C2).ToAddress();
                if (sb.Length > 0 && sb.Length + a.Length + 1 > 250) { yield return sb.ToString(); sb.Clear(); }
                if (sb.Length > 0) sb.Append(',');
                sb.Append(a);
            }
            if (sb.Length > 0) yield return sb.ToString();
        }

        // ===================== remove =====================

        private static void Remove(Excel.Workbook wb, Excel.Worksheet ws)
        {
            var key = Key(wb, ws);
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try
            {
                if (Active.TryGetValue(key, out var map))
                {
                    FillStore.Restore(ws, map.Saved);
                    Active.Remove(key);
                }
                else
                {
                    // Map saved in the file (or left by a crash): restore from the workbook's copy.
                    foreach (var part in FindParts(wb, SheetKey(ws)))
                    {
                        var doc = XDocument.Parse((string)part.XML);
                        FillStore.Restore(ws, doc.Root.Elements(XName.Get("f", XmlNamespace)).Select(FillState.FromXml).ToList());
                    }
                }
                foreach (var part in FindParts(wb, SheetKey(ws))) part.Delete();
            }
            finally { App.ScreenUpdating = screen; }
            App.StatusBar = $"Chexcel: formula map removed from '{ws.Name}'; original fills restored.";
            UiThread.Post(MapLegendWindow.CloseIfOpen);
        }

        // ===================== persistence =====================

        private static void SavePart(Excel.Workbook wb, SheetMap map)
        {
            try
            {
                foreach (var old in FindParts(wb, map.SheetKey)) old.Delete();
                XNamespace ns = XmlNamespace;
                var doc = new XElement(ns + "map",
                    new XAttribute("sheetKey", map.SheetKey), new XAttribute("sheet", map.SheetName),
                    map.Saved.Select(s => { var e = s.ToXml(); e.Name = ns + "f"; return e; }));
                ((dynamic)wb).CustomXMLParts.Add(doc.ToString(SaveOptions.DisableFormatting));
            }
            catch (Exception ex) { Log.Error("Saving formula map backup failed", ex); }
        }

        private static List<dynamic> FindParts(Excel.Workbook wb, string sheetKey)
        {
            var list = new List<dynamic>();
            try
            {
                dynamic parts = ((dynamic)wb).CustomXMLParts.SelectByNamespace(XmlNamespace);
                foreach (dynamic p in parts)
                {
                    var root = XDocument.Parse((string)p.XML).Root;
                    if (string.Equals((string)root.Attribute("sheetKey"), sheetKey, StringComparison.OrdinalIgnoreCase)) list.Add(p);
                }
            }
            catch (Exception ex) { Log.Error("Reading formula map backups failed", ex); }
            return list;
        }

        // ===================== save prompt =====================

        private static void OnBeforeSave(Excel.Workbook wb, bool saveAsUI, ref bool cancel)
        {
            try
            {
                var maps = Active.Values.Where(m => string.Equals(m.Book, wb.Name, StringComparison.OrdinalIgnoreCase)).ToList();
                if (maps.Count == 0) return;
                if (IsAutoSaveOn(wb)) return; // don't nag on every AutoSave; the backup part lets the map be removed later
                if (!App.Visible || !App.Interactive) return; // automation: never block on a dialog
                var sheets = string.Join(", ", maps.Select(m => m.SheetName));
                var answer = System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                    $"The Chexcel formula map is showing on: {sheets}.\n\nRemove it before saving?\n\n" +
                    "Yes: restore the original colours, then save.\nNo: save with the map (Formula Map on that sheet removes it later).\nCancel: don't save.",
                    "Chexcel formula map", System.Windows.Forms.MessageBoxButtons.YesNoCancel, System.Windows.Forms.MessageBoxIcon.Question);
                if (answer == System.Windows.Forms.DialogResult.Cancel) { cancel = true; return; }
                if (answer == System.Windows.Forms.DialogResult.Yes)
                    foreach (var m in maps) Remove(wb, (Excel.Worksheet)wb.Worksheets[m.SheetName]);
            }
            catch (Exception ex) { Log.Error("Formula map save prompt failed", ex); }
        }

        private static bool IsAutoSaveOn(Excel.Workbook wb)
        {
            try { return (bool)wb.GetType().InvokeMember("AutoSaveOn", BindingFlags.GetProperty, null, wb, null); }
            catch { return false; }
        }

        // ===================== helpers =====================

        private static string Key(Excel.Workbook wb, Excel.Worksheet ws) => wb.Name + "|" + SheetKey(ws);

        /// <summary>CodeName survives renames; fall back to the sheet name.</summary>
        private static string SheetKey(Excel.Worksheet ws)
        {
            string code = null;
            try { code = ws.CodeName; } catch { }
            return string.IsNullOrEmpty(code) ? ws.Name : code;
        }

        /// <summary>Name → (is external, sheet it points to). Sheet-scoped names on this sheet take precedence.</summary>
        internal static Func<string, (bool, string)> NameTargets(Excel.Workbook wb, string sheet)
        {
            var global = new Dictionary<string, (bool, string)>(StringComparer.OrdinalIgnoreCase);
            var local = new Dictionary<string, (bool, string)>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Name n in wb.Names)
            {
                try
                {
                    string full = n.Name, bare = full, scope = null;
                    if (n.Parent is Excel.Worksheet pws) { scope = pws.Name; bare = full.Substring(full.LastIndexOf('!') + 1); }
                    var parse = Parser.Parse(n.RefersTo as string ?? "");
                    var r = parse.Root.Descendants().OfType<RefNode>().FirstOrDefault();
                    var target = (r?.Prefix?.Workbook != null, r?.Prefix?.Sheet);
                    if (scope == null) global[bare] = target;
                    else if (string.Equals(scope, sheet, StringComparison.OrdinalIgnoreCase)) local[bare] = target;
                }
                catch { }
            }
            return name => local.TryGetValue(name, out var l) ? l : global.TryGetValue(name, out var g) ? g : (false, null);
        }

        private static void ShowLegend(SheetMap map)
        {
            var owner = new IntPtr(App.Hwnd);
            var snapshot = map;
            UiThread.Post(() => MapLegendWindow.ShowFor(owner, snapshot));
        }
    }
}
