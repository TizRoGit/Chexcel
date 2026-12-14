using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Chexcel.Mapping;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>Auto-colour by cell type and the number-format / font-colour cyclers. Excel thread; all undoable.</summary>
    internal static class Formatting
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        // Excel colours are BGR: r + g*256 + b*65536.
        public const int Black = 0, Blue = 0xFF0000, Green = 0x008000, Red = 0x0000FF, Purple = 0x800080;

        /// <summary>Number formats the cycler steps through (model conventions: negatives in brackets, zero as a dash).</summary>
        public static readonly string[] NumberFormats =
        {
            "#,##0_);(#,##0);\"–\"_)",
            "#,##0.0_);(#,##0.0);\"–\"_)",
            "#,##0.00_);(#,##0.00);\"–\"_)",
            "0.0%_);(0.0%);\"–\"_)",
            "0.00\"x\"_);(0.00\"x\");\"–\"_)",
            "dd-mmm-yy",
            "mmm-yy",
            "General",
        };

        public static readonly (int Colour, string Name)[] FontColours =
        {
            (Black, "black"), (Blue, "blue (input)"), (Green, "green (link)"), (Red, "red (external)"), (Purple, "purple"),
        };

        // ===================== auto-colour =====================

        /// <summary>
        /// Colours fonts by what each cell is: hardcoded numbers blue, formulas black, links to other sheets green,
        /// links to other workbooks red. Works on the selection, or the whole used range if one cell is selected.
        /// Text and empty cells are left alone.
        /// </summary>
        public static void AutoColour()
        {
            if (!(App.ActiveSheet is Excel.Worksheet ws)) return;
            var wb = (Excel.Workbook)ws.Parent;
            Excel.Range target = App.Selection as Excel.Range;
            if (target == null) return;
            if (target.CountLarge <= 1) target = Infrastructure.Used.Readable(ws);
            else target = App.Intersect(target, Infrastructure.Used.Readable(ws));
            if (target == null) return;

            var names = FormulaMap.NameTargets(wb, ws.Name);
            var cache = new Dictionary<string, int?>(StringComparer.Ordinal);
            var runs = new Dictionary<int, List<string>>(); // colour -> addresses
            int count = 0;

            foreach (Excel.Range area in target.Areas)
            {
                int r0 = area.Row, c0 = area.Column;
                var values = CellSnapshot.As2D(area.Value2);
                var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(area));
                int n = values.GetLength(0), m = values.GetLength(1);
                for (int i = 1; i <= n; i++)
                {
                    int j = 1;
                    while (j <= m)
                    {
                        int? colour = ColourFor(formulas[i, j], values[i, j], ws.Name, names, cache);
                        if (colour == null) { j++; continue; }
                        int k = j;
                        while (k + 1 <= m && ColourFor(formulas[i, k + 1], values[i, k + 1], ws.Name, names, cache) == colour) k++;
                        if (!runs.TryGetValue(colour.Value, out var list)) runs[colour.Value] = list = new List<string>();
                        list.Add(Formula.A1Area.FromRange(r0 + i - 1, c0 + j - 1, r0 + i - 1, c0 + k - 1).ToAddress());
                        count += k - j + 1;
                        j = k + 1;
                    }
                }
            }
            if (count == 0) { App.StatusBar = "Chexcel: nothing to colour (no numbers or formulas, or their types are set to \"leave unchanged\")."; return; }

            var all = runs.SelectMany(kv => kv.Value).ToList();
            FormatUndo.RecordFontColours("auto-colour", ws, all);
            App.ScreenUpdating = false;
            try
            {
                foreach (var kv in runs)
                    foreach (var batch in Batches(kv.Value))
                        ws.Range[batch].Font.Color = kv.Key;
            }
            finally { App.ScreenUpdating = true; }
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: coloured {count:N0} cells by type (colours: Auto-Colour menu). Ctrl+Z to undo.";
        }

        private static int? ColourFor(object formula, object value, string sheet, Func<string, (bool, string)> names, Dictionary<string, int?> cache)
        {
            if (formula is string f && f.StartsWith("=", StringComparison.Ordinal))
            {
                if (cache.TryGetValue(f, out var c)) return c;
                string kind;
                try
                {
                    // Links win over embedded hardcodes: =Inputs!B4*1.1 is still a link to another sheet.
                    var flags = Classifier.Flags(f, sheet, names);
                    kind = flags.External ? "External" : flags.OffSheet ? "SheetLink" : flags.Hardcoded ? "Hardcoded" : "Formula";
                }
                catch { kind = "Formula"; }
                c = Setting(kind);
                cache[f] = c;
                return c;
            }
            if (value is double || value is bool) return Setting("Input");
            return null;
        }

        /// <summary>Auto-colour colour for a cell type as an Excel (BGR) colour, or null to leave that type alone.</summary>
        private static int? Setting(string kind) =>
            Settings.Current.AutoColours != null && Settings.Current.AutoColours.TryGetValue(kind, out var hex) ? ToExcel(hex) : null;

        /// <summary>"#RRGGBB" → Excel colour (BGR int); null for empty or invalid.</summary>
        public static int? ToExcel(string hex)
        {
            if (string.IsNullOrWhiteSpace(hex)) return null;
            hex = hex.Trim().TrimStart('#');
            if (hex.Length != 6 || !int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out int rgb)) return null;
            int r = (rgb >> 16) & 0xFF, g = (rgb >> 8) & 0xFF, b = rgb & 0xFF;
            return r | (g << 8) | (b << 16);
        }

        /// <summary>Excel colour (BGR int) → "#RRGGBB".</summary>
        public static string ToHex(int bgr) => $"#{bgr & 0xFF:X2}{(bgr >> 8) & 0xFF:X2}{(bgr >> 16) & 0xFF:X2}";

        // ===================== highlight =====================

        /// <summary>
        /// Highlight: fills the selection with the highlight colour (and sets the text colour if one is chosen).
        /// If the first cell already has the highlight fill, removes it instead.
        /// </summary>
        public static void ToggleHighlight()
        {
            var sel = SelectionInUse(out var ws);
            if (sel == null) return;
            int? fill = ToExcel(Settings.Current.HighlightFill);
            if (fill == null) { App.StatusBar = "Chexcel: choose a highlight colour from the Highlight menu."; return; }
            var first = (Excel.Range)sel.Cells[1, 1];
            bool on = AsInt(first.Interior.Color) == fill.Value && AsInt(first.Interior.Pattern) != (int)Excel.XlPattern.xlPatternNone;
            if (on) { RemoveHighlight(); return; }
            ApplyHighlight(sel, ws);
        }

        /// <summary>Applies the current highlight to the selection (used after picking a colour in the menu).</summary>
        public static void ApplyHighlight()
        {
            var sel = SelectionInUse(out var ws);
            if (sel != null) ApplyHighlight(sel, ws);
        }

        private static void ApplyHighlight(Excel.Range sel, Excel.Worksheet ws)
        {
            int? fill = ToExcel(Settings.Current.HighlightFill), font = ToExcel(Settings.Current.HighlightFont);
            if (fill == null) return;
            var addresses = Addresses(sel);
            FormatUndo.RecordFills("highlight", ws, addresses);
            if (font != null) { FormatUndo.RecordFontColours("highlight", ws, addresses); UndoManager.MergeLast(2, "highlight"); }
            sel.Interior.Color = fill.Value;
            if (font != null) sel.Font.Color = font.Value;
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: highlighted {sel.Address[false, false]}. Highlight again removes it.";
        }

        /// <summary>Removes fills from the selection; text in the highlight text colour goes back to automatic.</summary>
        public static void RemoveHighlight()
        {
            var sel = SelectionInUse(out var ws);
            if (sel == null) return;
            int? font = ToExcel(Settings.Current.HighlightFont);
            var addresses = Addresses(sel);
            FormatUndo.RecordFills("remove highlight", ws, addresses);
            if (font != null) { FormatUndo.RecordFontColours("remove highlight", ws, addresses); UndoManager.MergeLast(2, "remove highlight"); }
            sel.Interior.Pattern = Excel.XlPattern.xlPatternNone;
            if (font != null && Convert.ToInt64(sel.CountLarge) <= 20000)
                foreach (Excel.Range c in sel.Cells)
                    if (AsInt(c.Font.Color) == font.Value) c.Font.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic;
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: highlight removed from {sel.Address[false, false]}.";
        }

        // ===================== alignment =====================

        /// <summary>Centre across selection (no merged cells): on, or back to general alignment if already on.</summary>
        public static void ToggleCenterAcross()
        {
            if (!(App.Selection is Excel.Range sel)) return;
            var first = (Excel.Range)sel.Cells[1, 1];
            bool on = AsInt(first.HorizontalAlignment) == (int)Excel.XlHAlign.xlHAlignCenterAcrossSelection;
            var ws = (Excel.Worksheet)sel.Worksheet;
            FormatUndo.RecordAlignment("centre across selection", ws, Addresses(sel));
            sel.HorizontalAlignment = on ? Excel.XlHAlign.xlHAlignGeneral : Excel.XlHAlign.xlHAlignCenterAcrossSelection;
            UndoManager.RegisterExcelUndo();
            App.StatusBar = on ? "Chexcel: centre across selection off." : "Chexcel: centred across " + sel.Address[false, false] + " (no merged cells).";
        }

        /// <summary>A COM property value (int, double or DBNull for mixed) as an int, or null.</summary>
        private static int? AsInt(object v)
        {
            switch (v)
            {
                case int i: return i;
                case double d: return (int)d;
                default: return null;
            }
        }

        private static List<string> Addresses(Excel.Range r)
        {
            var list = new List<string>();
            foreach (Excel.Range a in r.Areas) list.Add(a.Address[false, false]);
            return list;
        }

        /// <summary>Joins addresses into union strings Excel accepts (under 255 characters).</summary>
        internal static IEnumerable<string> Batches(IEnumerable<string> addresses)
        {
            var sb = new StringBuilder();
            foreach (var a in addresses)
            {
                if (sb.Length > 0 && sb.Length + a.Length + 1 > 240) { yield return sb.ToString(); sb.Clear(); }
                if (sb.Length > 0) sb.Append(',');
                sb.Append(a);
            }
            if (sb.Length > 0) yield return sb.ToString();
        }

        // ===================== cyclers =====================

        public static void CycleNumberFormat()
        {
            var sel = SelectionInUse(out var ws);
            if (sel == null) return;
            string current = (sel.Cells[1, 1] as Excel.Range)?.NumberFormat as string ?? "";
            int idx = Array.FindIndex(NumberFormats, f => f == current);
            string next = NumberFormats[(idx + 1) % NumberFormats.Length];
            FormatUndo.RecordNumberFormats("number format", ws, sel);
            sel.NumberFormat = next;
            UndoManager.RegisterExcelUndo();
            App.StatusBar = $"Chexcel: number format {Array.IndexOf(NumberFormats, next) + 1}/{NumberFormats.Length}: {next}";
        }

        public static void CycleFontColour()
        {
            var sel = SelectionInUse(out var ws);
            if (sel == null) return;
            int current = (sel.Cells[1, 1] as Excel.Range)?.Font.Color is double d ? (int)d : -1;
            int idx = Array.FindIndex(FontColours, c => c.Colour == current);
            var next = FontColours[(idx + 1) % FontColours.Length];
            var addresses = new List<string>();
            foreach (Excel.Range a in sel.Areas) addresses.Add(a.Address[false, false]);
            FormatUndo.RecordFontColours("font colour", ws, addresses);
            sel.Font.Color = next.Colour;
            UndoManager.RegisterExcelUndo();
            App.StatusBar = "Chexcel: font colour " + next.Name;
        }

        /// <summary>
        /// The selection to format. Ordinary selections are used as they are (formatting empty cells ahead of data is
        /// normal); huge ones such as whole columns are limited to the used range so undo snapshots stay fast.
        /// </summary>
        private static Excel.Range SelectionInUse(out Excel.Worksheet ws)
        {
            ws = App.ActiveSheet as Excel.Worksheet;
            if (ws == null || !(App.Selection is Excel.Range sel)) return null;
            if (Convert.ToInt64((object)sel.CountLarge) <= 200_000) return sel;
            var used = ws.Range[ws.Cells[1, 1], ws.UsedRange.Cells[ws.UsedRange.Rows.Count, ws.UsedRange.Columns.Count]];
            return App.Intersect(sel, used) ?? (Excel.Range)sel.Cells[1, 1];
        }
    }

    /// <summary>Captures formats before a change and registers an undo step that puts them back.</summary>
    internal static class FormatUndo
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;
        private const int MaxCellReads = 50000;

        public static void RecordFontColours(string what, Excel.Worksheet ws, IList<string> addresses) =>
            Record(what, ws, addresses, r => r.Font.Color, (r, v) => r.Font.Color = v);

        public static void RecordFills(string what, Excel.Worksheet ws, IList<string> addresses) =>
            Record(what, ws, addresses,
                r => (r.Interior.Pattern is int p && p == (int)Excel.XlPattern.xlPatternNone) ? (object)"none" : r.Interior.Color,
                (r, v) => { if (v as string == "none") r.Interior.Pattern = Excel.XlPattern.xlPatternNone; else r.Interior.Color = v; });

        public static void RecordAlignment(string what, Excel.Worksheet ws, IList<string> addresses) =>
            Record(what, ws, addresses, r => r.HorizontalAlignment, (r, v) => r.HorizontalAlignment = v);

        public static void RecordNumberFormats(string what, Excel.Worksheet ws, Excel.Range range)
        {
            var addresses = new List<string>();
            foreach (Excel.Range a in range.Areas) addresses.Add(a.Address[false, false]);
            Record(what, ws, addresses, r => r.NumberFormat, (r, v) => r.NumberFormat = v);
        }

        /// <summary>
        /// Reads the property per area; mixed areas are split into rows, then cells. Values are grouped so the undo
        /// writes each distinct value once.
        /// </summary>
        private static void Record(string what, Excel.Worksheet ws, IList<string> addresses, Func<Excel.Range, object> get, Action<Excel.Range, object> set)
        {
            var byValue = new Dictionary<object, List<string>>();
            int reads = 0;
            bool complete = true;

            void Add(object v, string addr)
            {
                if (!byValue.TryGetValue(v, out var l)) byValue[v] = l = new List<string>();
                l.Add(addr);
            }

            void Capture(Excel.Range r, int level)
            {
                if (++reads > MaxCellReads) { complete = false; return; }
                object v = get(r);
                if (v != null && !(v is DBNull)) { Add(v, r.Address[false, false]); return; }
                if (level == 0)
                    foreach (Excel.Range row in r.Rows) Capture(row, 1);
                else if (level == 1)
                    foreach (Excel.Range c in r.Cells) Capture(c, 2);
            }

            foreach (var a in addresses)
            {
                Capture(ws.Range[a], 0);
                if (!complete) break;
            }
            if (!complete) Log.Info($"Undo for {what} is partial (more than {MaxCellReads:N0} distinct format areas).");

            string book = ((Excel.Workbook)ws.Parent).Name, sheet = ws.Name;
            UndoManager.RecordAction(what, () =>
            {
                var target = (Excel.Worksheet)App.Workbooks[book].Worksheets[sheet];
                foreach (var kv in byValue)
                    foreach (var batch in Formatting.Batches(kv.Value))
                    {
                        try { set(target.Range[batch], kv.Key); }
                        catch (Exception ex) { Log.Error("Format undo", ex); }
                    }
            });
        }
    }
}
