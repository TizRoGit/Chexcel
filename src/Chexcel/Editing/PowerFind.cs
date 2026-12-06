using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Formats;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    internal enum FindScope { Selection, Sheet, Workbook, AllOpen }
    internal enum FindCells { Any, Formulas, Constants, Errors }

    /// <summary>PowerFind's search settings (made on the UI thread, read on Excel's).</summary>
    internal sealed class FindSpec
    {
        public string Text = "";
        public FindMode Mode = FindMode.Contains;
        public bool MatchCase;
        public bool Formulas = true, Values = true, Notes, Names;
        public FindCells Cells = FindCells.Any;
        public FindScope Scope = FindScope.Workbook;
        public bool Hidden;

        public string Save() => string.Join(";", (int)Mode, MatchCase ? 1 : 0, Formulas ? 1 : 0, Values ? 1 : 0, Notes ? 1 : 0, Names ? 1 : 0, (int)Cells, (int)Scope, Hidden ? 1 : 0);

        public static FindSpec Load(string s)
        {
            var f = new FindSpec();
            var p = (s ?? "").Split(';');
            if (p.Length < 9) return f;
            int I(int i) => int.TryParse(p[i], out var v) ? v : 0;
            f.Mode = (FindMode)Math.Max(0, Math.Min(3, I(0)));
            f.MatchCase = I(1) == 1; f.Formulas = I(2) == 1; f.Values = I(3) == 1; f.Notes = I(4) == 1; f.Names = I(5) == 1;
            f.Cells = (FindCells)Math.Max(0, Math.Min(3, I(6)));
            f.Scope = (FindScope)Math.Max(0, Math.Min(3, I(7)));
            f.Hidden = I(8) == 1;
            if (!f.Formulas && !f.Values && !f.Notes && !f.Names) f.Formulas = f.Values = true;
            return f;
        }
    }

    /// <summary>One match.</summary>
    internal sealed class FindHit
    {
        public string Where { get; set; }
        public string Book { get; set; }
        public string Sheet { get; set; }
        public string Address { get; set; }
        public string Label { get; set; }
        public string Value { get; set; }
        public string Formula { get; set; }
        public NavTarget Target { get; set; }
        /// <summary>The match is in text Chexcel can rewrite (a formula, or a constant).</summary>
        public bool Replaceable { get; set; }
        /// <summary>The list's columns, in display order.</summary>
        public string[] Cells => new[] { Label, Value, Sheet, Address, Formula, Where };
    }

    /// <summary>
    /// PowerFind: a fuller Ctrl+F. Searches formulas, values, notes / comments and names, in the selection, a sheet, the
    /// workbook or every open workbook; lists every match with its row label; replaces in the matches chosen. Excel thread.
    /// </summary>
    internal static class PowerFind
    {
        public const int MaxHits = 5000;
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Open()
        {
            var owner = new IntPtr(App.Hwnd);
            // Start from the selected text when it is a short single cell value (like Excel's Find).
            string seed = null;
            try
            {
                if ((object)App.Selection is Excel.Range r && Convert.ToDouble((object)r.CountLarge) == 1 && (object)r.Value2 is string s && s.Length > 0 && s.Length <= 60) seed = s;
            }
            catch { }
            UiThread.Post(() => PowerFindWindow.ShowFor(owner, seed));
        }

        public static List<FindHit> Search(FindSpec spec, out string summary)
        {
            var hits = new List<FindHit>();
            var q = new FindQuery(spec.Text, spec.Mode, spec.MatchCase);
            if (q.Error != null) { summary = q.Error; return hits; }
            var sw = System.Diagnostics.Stopwatch.StartNew();
            int sheets = 0;
            bool full = false;

            var books = new List<Excel.Workbook>();
            if (spec.Scope == FindScope.AllOpen) foreach (Excel.Workbook wb in App.Workbooks) books.Add(wb);
            else if (App.ActiveWorkbook != null) books.Add(App.ActiveWorkbook);

            foreach (var wb in books)
            {
                var targets = new List<(Excel.Worksheet Ws, Excel.Range Range)>();
                if (spec.Scope == FindScope.Selection || spec.Scope == FindScope.Sheet)
                {
                    if (App.ActiveSheet is Excel.Worksheet ws)
                    {
                        Excel.Range r = null;
                        try
                        {
                            if (spec.Scope == FindScope.Selection && (object)App.Selection is Excel.Range sel && Convert.ToDouble((object)sel.CountLarge) > 1) r = App.Intersect(sel, ws.UsedRange);
                            else r = ws.UsedRange;
                        }
                        catch { }
                        targets.Add((ws, r));
                    }
                }
                else
                {
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        if (!spec.Hidden && ws.Visible != Excel.XlSheetVisibility.xlSheetVisible) continue;
                        targets.Add((ws, ws.UsedRange));
                    }
                }
                foreach (var (ws, range) in targets)
                {
                    sheets++;
                    if (range != null && (spec.Formulas || spec.Values))
                        foreach (Excel.Range area in range.Areas)
                            if (!SearchCells(spec, q, wb, ws, area, hits)) { full = true; break; }
                    if (full) break;
                    if (spec.Notes && spec.Cells == FindCells.Any) SearchNotes(q, wb, ws, range, spec.Scope == FindScope.Selection, hits);
                    if (hits.Count >= MaxHits) { full = true; break; }
                }
                if (!full && spec.Names && spec.Cells == FindCells.Any && spec.Scope != FindScope.Selection && spec.Scope != FindScope.Sheet) SearchNames(q, wb, hits);
                if (full) break;
            }
            string where = spec.Scope == FindScope.AllOpen ? $"{books.Count:N0} workbooks" : sheets == 1 ? "1 sheet" : $"{sheets:N0} sheets";
            summary = (hits.Count == 0 ? "No matches" : hits.Count == 1 ? "1 match" : $"{hits.Count:N0} matches") + $" in {where} · {sw.ElapsedMilliseconds:N0} ms"
                      + (full ? $" · stopped at {MaxHits:N0}: narrow the search" : "");
            return hits;
        }

        /// <summary>Searches one block of cells. False when the result list is full.</summary>
        private static bool SearchCells(FindSpec spec, FindQuery q, Excel.Workbook wb, Excel.Worksheet ws, Excel.Range area, List<FindHit> hits)
        {
            // Formula2: dynamic-array formulas as written (Formula shows them with an implicit-intersection @).
            var formulas = CellSnapshot.As2D(CellSnapshot.GetFormula2(area));
            var values = CellSnapshot.As2D(area.Value2);
            int rows = values.GetLength(0), cols = values.GetLength(1);
            int row0 = area.Row, col0 = area.Column;
            object[,] labels = null;   // the rows' cells to the left, for labels (read once, only if something matches)
            for (int i = 1; i <= rows; i++)
                for (int j = 1; j <= cols; j++)
                {
                    object v = values[i, j];
                    string f = formulas[i, j] as string;
                    bool isFormula = f != null && f.StartsWith("=", StringComparison.Ordinal);
                    if (v == null && !isFormula) continue;
                    bool isError = v is int;
                    switch (spec.Cells)
                    {
                        case FindCells.Formulas: if (!isFormula) continue; break;
                        case FindCells.Constants: if (isFormula) continue; break;
                        case FindCells.Errors: if (!isError) continue; break;
                    }
                    string where = null;
                    if (q.IsNumeric)
                    {
                        if (v is double d && q.MatchNumber(d)) where = isFormula ? "Result" : "Value";
                    }
                    else
                    {
                        if (isFormula && spec.Formulas && q.MatchText(f)) where = "Formula";
                        else if ((spec.Values || !isFormula && spec.Formulas) && q.MatchText(Text(v))) where = isFormula ? "Result" : "Value";
                    }
                    if (where == null) continue;
                    int r = row0 + i - 1, c = col0 + j - 1;
                    var cell = (Excel.Range)ws.Cells[r, c];
                    if (labels == null && col0 > 1)
                        try { labels = CellSnapshot.As2D(ws.Range[ws.Cells[row0, Math.Max(1, col0 - 30)], ws.Cells[row0 + rows - 1, col0 - 1]].Value2); } catch { }
                    string address = cell.Address[false, false];
                    hits.Add(new FindHit
                    {
                        Where = where, Book = wb.Name, Sheet = ws.Name, Address = address,
                        Label = Label(values, labels, i, j),
                        Value = ValueFormatter.Format(v, ValueFormatter.NumberFormatOf(cell)),
                        Formula = isFormula ? f : "",
                        Target = new NavTarget { Workbook = wb.Name, Sheet = ws.Name, Address = address },
                        Replaceable = where == "Formula" || where == "Value",
                    });
                    if (hits.Count >= MaxHits) return false;
                }
            return true;
        }

        /// <summary>Row label: nearest text to the left within the block, else in the columns left of it.</summary>
        private static string Label(object[,] values, object[,] left, int i, int j)
        {
            string s = j > 1 ? Audit.AuditTools.RowLabel(values, i, j) : "";
            if (s.Length == 0 && left != null) s = Audit.AuditTools.RowLabel(left, i, left.GetLength(1) + 1);
            return s;
        }

        private static string Text(object v)
        {
            switch (v)
            {
                case null: return "";
                case string s: return s;
                case double d: return d.ToString("R", CultureInfo.InvariantCulture);
                case bool b: return b ? "TRUE" : "FALSE";
                case int e: return ValueFormatter.ErrorText(e);
                default: return Convert.ToString(v, CultureInfo.InvariantCulture);
            }
        }

        private static void SearchNotes(FindQuery q, Excel.Workbook wb, Excel.Worksheet ws, Excel.Range within, bool onlyWithin, List<FindHit> hits)
        {
            if (q.IsNumeric) return;
            void Add(Excel.Range at, string kind, string text)
            {
                if (at == null || !q.MatchText(text)) return;
                if (onlyWithin && within != null && App.Intersect(at, within) == null) return;
                string address = at.Address[false, false];
                hits.Add(new FindHit
                {
                    Where = kind, Book = wb.Name, Sheet = ws.Name, Address = address, Label = "",
                    Value = text.Replace("\r", " ").Replace("\n", " "), Formula = "",
                    Target = new NavTarget { Workbook = wb.Name, Sheet = ws.Name, Address = address },
                });
            }
            try { foreach (Excel.Comment c in ws.Comments) Add(c.Parent as Excel.Range, "Note", c.Text()); }
            catch (Exception ex) { Log.Info("PowerFind notes: " + ex.Message); }
            // Threaded comments (Excel 365), late-bound: older Excel versions don't have them.
            try
            {
                dynamic threaded = ((dynamic)ws).CommentsThreaded;
                foreach (dynamic t in threaded)
                {
                    var text = new System.Text.StringBuilder((string)t.Text());
                    foreach (dynamic reply in t.Replies) text.Append(" · ").Append((string)reply.Text());
                    Add((Excel.Range)t.Parent, "Comment", text.ToString());
                }
            }
            catch { }
        }

        private static void SearchNames(FindQuery q, Excel.Workbook wb, List<FindHit> hits)
        {
            if (q.IsNumeric) return;
            foreach (Excel.Name n in wb.Names)
            {
                string name, refers;
                try { name = n.Name; refers = n.RefersTo as string ?? ""; } catch { continue; }
                if (name.Contains("_xlfn.") || name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase)) continue;
                bool inName = q.MatchText(name);
                if (!inName && !q.MatchText(refers)) continue;
                NavTarget target = null;
                try
                {
                    var r = n.RefersToRange;
                    var ws = (Excel.Worksheet)r.Worksheet;
                    target = new NavTarget { Workbook = ((Excel.Workbook)ws.Parent).Name, Sheet = ws.Name, Address = r.Address[false, false] };
                }
                catch { }
                hits.Add(new FindHit
                {
                    Where = "Name", Book = wb.Name, Sheet = "(names)", Address = name, Label = "", Value = "", Formula = refers, Target = target,
                });
                if (hits.Count >= MaxHits) return;
            }
        }

        /// <summary>Replaces the match in each formula or constant listed (undoable). Returns a status message.</summary>
        public static string Replace(FindSpec spec, IList<FindHit> hits, string with)
        {
            var q = new FindQuery(spec.Text, spec.Mode, spec.MatchCase);
            if (q.Error != null) return q.Error;
            if (q.IsNumeric) return "Replace works on text and formulas; switch the mode from Number.";
            var work = new List<(Excel.Range Cell, string Next)>();
            int skipped = 0;
            foreach (var h in hits)
            {
                if (!h.Replaceable || h.Target == null) { skipped++; continue; }
                try
                {
                    var cell = ((Excel.Worksheet)App.Workbooks[h.Book].Worksheets[h.Sheet]).Range[h.Address];
                    if (cell.HasArray is bool arr && arr) { skipped++; continue; }
                    string before = CellSnapshot.As2D(CellSnapshot.GetFormula2(cell))[1, 1] as string ?? "";
                    bool formula = before.StartsWith("=", StringComparison.Ordinal);
                    bool text = !formula && cell.Value2 is string;
                    string next = q.Replace(before, with);
                    if (next == before) { skipped++; continue; }
                    // Text stays text: a replacement starting with = must not turn into a formula.
                    if (text && next.Length > 0 && "=+-@".IndexOf(next[0]) >= 0) next = "'" + next;
                    work.Add((cell, next));
                }
                catch { skipped++; }
            }
            if (work.Count == 0) return "Nothing to replace" + (skipped > 0 ? $" ({skipped:N0} matches are results, notes or names, which can't be replaced)." : ".");
            UndoManager.Record("PowerFind replace", work.Select(w => w.Cell));
            int done = 0, failed = 0;
            App.ScreenUpdating = false;
            try
            {
                foreach (var (cell, next) in work)
                {
                    try { cell.GetType().InvokeMember("Formula2", System.Reflection.BindingFlags.SetProperty, null, cell, new object[] { next }); done++; }
                    catch
                    {
                        // Excel versions before dynamic arrays have no Formula2.
                        try { cell.Formula = next; done++; } catch { failed++; }
                    }
                }
            }
            finally { App.ScreenUpdating = true; }
            UndoManager.RegisterExcelUndo();
            string msg = $"Replaced in {done:N0} cells. Ctrl+Z undoes it.";
            if (failed > 0) msg += $" {failed:N0} gave an invalid formula and were left alone.";
            if (skipped > 0) msg += $" {skipped:N0} skipped (results, notes, names or array formulas).";
            return msg;
        }

        /// <summary>Selects the matching cells on the active sheet (Excel's Find All + Ctrl+A). Returns a status message.</summary>
        public static string SelectOnSheet(IList<FindHit> hits)
        {
            if (!(App.ActiveSheet is Excel.Worksheet ws)) return "No sheet is active.";
            string book = ((Excel.Workbook)ws.Parent).Name;
            var addresses = hits.Where(h => h.Target != null && h.Where != "Name" && h.Book == book && h.Sheet == ws.Name).Select(h => h.Address).Distinct().ToList();
            if (addresses.Count == 0) return $"No matches on {ws.Name}.";
            Excel.Range all = null;
            // Range() takes up to 255 characters of addresses at a time.
            var chunk = new List<string>();
            int len = 0;
            void Flush()
            {
                if (chunk.Count == 0) return;
                var r = ws.Range[string.Join(",", chunk)];
                all = all == null ? r : App.Union(all, r);
                chunk.Clear(); len = 0;
            }
            foreach (var a in addresses)
            {
                if (len + a.Length + 1 > 240) Flush();
                chunk.Add(a); len += a.Length + 1;
            }
            Flush();
            all.Select();
            return $"Selected {addresses.Count:N0} cells on {ws.Name}.";
        }
    }
}
