using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Dependencies;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Audit
{
    /// <summary>
    /// Audit tools that list findings in a results window: unused inputs, dead calculations, unique formulas,
    /// calculation flow, names manager, pathfinder and the macro explorer. Excel thread.
    /// </summary>
    internal static class AuditTools
    {
        private const int MaxRows = 20000;
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;
        private static IntPtr Owner => new IntPtr(App.Hwnd);

        private static void Show(ResultSpec spec)
        {
            Log.Info($"{spec.Title}: {spec.Rows.Count:N0} rows");
            var owner = Owner;
            UiThread.Post(() => ResultsWindow.Show(owner, spec));
        }

        // ===================== unused inputs / dead calculations =====================

        public static void UnusedInputs() => Unreferenced(inputs: true);
        public static void DeadCalculations() => Unreferenced(inputs: false);

        /// <summary>
        /// Inputs (numeric/boolean constants) or formulas that nothing refers to, grouped into horizontal runs
        /// with their row label.
        /// </summary>
        private static void Unreferenced(bool inputs)
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            var sw = Stopwatch.StartNew();
            App.StatusBar = "Chexcel: indexing…";
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var rows = new List<ResultRow>();
            int cells = 0;

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                var ur = Infrastructure.Used.Readable(ws);
                int r0 = ur.Row, c0 = ur.Column, nr = ur.Rows.Count, nc = ur.Columns.Count;
                if ((long)nr * nc > 5_000_000) { Log.Info($"Skipping {ws.Name}: used range too large"); continue; }
                var bounds = A1Area.FromRange(r0, c0, r0 + nr - 1, c0 + nc - 1);
                var mask = IndexManager.Index.ReferencedCells(book, ws.Name, bounds);
                var values = Editing.CellSnapshot.As2D(ur.Value2);
                var formulas = Editing.CellSnapshot.As2D(Editing.CellSnapshot.GetFormula2(ur));
                // The last run listed on this sheet: the same value in the same columns on the next row extends it.
                ResultRow lastRow = null;
                int lastR1 = 0, lastR2 = 0, lastC1 = 0, lastC2 = 0, lastCount = 0;
                object lastValue = null;

                for (int i = 1; i <= nr && rows.Count < MaxRows; i++)
                {
                    int j = 1;
                    while (j <= nc)
                    {
                        bool Candidate(int col)
                        {
                            bool isFormula = formulas[i, col] is string f && f.StartsWith("=", StringComparison.Ordinal);
                            bool want = inputs ? !isFormula && (values[i, col] is double || values[i, col] is bool) : isFormula;
                            return want && !mask.Get(r0 + i - 1, c0 + col - 1);
                        }
                        if (!Candidate(j)) { j++; continue; }
                        int k = j;
                        while (k + 1 <= nc && Candidate(k + 1)) k++;
                        int row = r0 + i - 1, colStart = c0 + j - 1, colEnd = c0 + k - 1;
                        cells += k - j + 1;
                        // Inputs: the same value in the same columns as the row above continues that line (a column of
                        // "updated" dates, a flag repeated down a block).
                        if (inputs && lastRow != null && lastR2 == row - 1 && lastC1 == colStart && lastC2 == colEnd
                            && Equals(lastValue, values[i, j]) && Enumerable.Range(j, k - j + 1).All(c => Equals(values[i, c], values[i, j])))
                        {
                            lastR2 = row;
                            lastCount += k - j + 1;
                            var merged = A1Area.FromRange(lastR1, lastC1, lastR2, lastC2).ToAddress();
                            lastRow.Cells[1] = merged;
                            lastRow.Cells[3] = lastCount.ToString("N0");
                            lastRow.Target = new NavTarget { Workbook = book, Sheet = ws.Name, Address = merged };
                            j = k + 1;
                            continue;
                        }
                        var area = A1Area.FromRange(row, colStart, row, colEnd);
                        string sample = Shown(ws, row, colStart, values[i, j]);
                        rows.Add(new ResultRow
                        {
                            Cells = new string[] { ws.Name, area.ToAddress(), Explorer.SheetLabels.RowLabel(ws, colStart, col => col >= c0 && col < c0 + nc ? values[i, col - c0 + 1] : null), (k - j + 1).ToString("N0"), sample,
                                            inputs ? "" : formulas[i, j] as string },
                            Target = new NavTarget { Workbook = book, Sheet = ws.Name, Address = area.ToAddress() },
                        });
                        lastRow = rows[rows.Count - 1];
                        lastR1 = lastR2 = row; lastC1 = colStart; lastC2 = colEnd; lastCount = k - j + 1; lastValue = values[i, j];
                        j = k + 1;
                    }
                }
            }
            App.StatusBar = false;

            Show(new ResultSpec
            {
                Key = inputs ? "unused" : "dead",
                Title = inputs ? "Unused inputs" : "Dead calculations",
                Subtitle = (inputs
                    ? $"{cells:N0} hardcoded numbers that no formula or defined name uses, in {rows.Count:N0} runs."
                    : $"{cells:N0} formulas whose results nothing else uses, in {rows.Count:N0} runs.")
                    + " Charts, validation and conditional formats not checked.",
                Columns = inputs ? new[] { "Sheet", "Cells", "Row label", "Count", "Value" } : new[] { "Sheet", "Cells", "Row label", "Count", "Value", "Formula" },
                Widths = inputs ? new double[] { 120, 110, 260, 60, 110 } : new double[] { 120, 110, 220, 60, 100, 320 },
                Rows = rows,
            });
        }

        /// <summary>A value as the cell displays it (dates as dates), else formatted plainly.</summary>
        private static string Shown(Excel.Worksheet ws, int row, int col, object value)
        {
            try
            {
                var cell = (Excel.Range)ws.Cells[row, col];
                if (cell.Text is string t && t.Length > 0 && !t.StartsWith("#", StringComparison.Ordinal)) return t.Trim();
                // Too narrow to show ("####"): format the value with the cell's number format instead.
                return Explorer.ValueFormatter.Format(value, Explorer.ValueFormatter.NumberFormatOf(cell));
            }
            catch { }
            return Explorer.ValueFormatter.Format(value);
        }

        // ===================== comments and notes =====================

        /// <summary>
        /// Every threaded comment (with its replies) and note in the active workbook, in sheet order, with author, date and
        /// row label. Selecting a row goes to the cell.
        /// </summary>
        public static void CommentsList()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            var items = new List<(int Sheet, int Row, int Col, ResultRow R, bool Thread, bool Resolved, string Author)>();
            int sheetNo = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                sheetNo++;
                var threaded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var t in Editing.Comments.Threads(ws))
                {
                    try
                    {
                        var cell = (Excel.Range)t.Parent;
                        string address = cell.Address[false, false];
                        threaded.Add(address);
                        string author = Safe(() => (string)t.Author.Name);
                        bool resolved = Safe(() => (bool)t.Resolved);
                        var replies = new List<string>();
                        int count = Safe(() => (int)t.Replies.Count);
                        for (int i = 1; i <= count; i++)
                        {
                            var rep = t.Replies.Item(i);
                            replies.Add($"{Safe(() => (string)rep.Author.Name)}: {Flat(Safe(() => (string)rep.Text))}");
                        }
                        string text = Flat(Safe(() => (string)t.Text)) + (replies.Count > 0 ? "  ↳ " + string.Join("  ↳ ", replies) : "");
                        string date = Safe(() => ((DateTime)t.Date).ToString("dd-MMM-yy HH:mm", CultureInfo.InvariantCulture));
                        var row = new ResultRow
                        {
                            Cells = new[] { ws.Name, address, author, text, replies.Count == 0 ? "" : replies.Count.ToString(), resolved ? "Resolved" : "Comment", date, SheetLabels.RowLabel(ws, cell.Row, cell.Column) },
                            Target = new NavTarget { Workbook = wb.Name, Sheet = ws.Name, Address = address },
                            Strong = !resolved,
                        };
                        items.Add((sheetNo, cell.Row, cell.Column, row, true, resolved, author));
                    }
                    catch (Exception ex) { Log.Error("Reading a comment on " + ws.Name, ex); }
                }
                Excel.Comments notes;
                try { notes = ws.Comments; } catch { continue; }
                foreach (Excel.Comment n in notes)
                {
                    try
                    {
                        var cell = (Excel.Range)n.Parent;
                        string address = cell.Address[false, false];
                        if (threaded.Contains(address)) continue; // the note Excel keeps behind a threaded comment
                        string author = Safe(() => n.Author) ?? "";
                        string text = Safe(() => n.Text()) ?? "";
                        // Excel starts a note with "Author:" on its own line.
                        if (author.Length > 0 && text.StartsWith(author + ":", StringComparison.Ordinal)) text = text.Substring(author.Length + 1);
                        var row = new ResultRow
                        {
                            Cells = new[] { ws.Name, address, author, Flat(text), "", "Note", "", SheetLabels.RowLabel(ws, cell.Row, cell.Column) },
                            Target = new NavTarget { Workbook = wb.Name, Sheet = ws.Name, Address = address },
                        };
                        items.Add((sheetNo, cell.Row, cell.Column, row, false, false, author));
                    }
                    catch (Exception ex) { Log.Error("Reading a note on " + ws.Name, ex); }
                }
            }

            var rows = items.OrderBy(i => i.Sheet).ThenBy(i => i.Row).ThenBy(i => i.Col).Select(i => i.R).ToList();
            int threads = items.Count(i => i.Thread), open = items.Count(i => i.Thread && !i.Resolved), notesN = items.Count - threads;
            int sheets = items.Select(i => i.Sheet).Distinct().Count();
            var parts = new List<string>();
            if (threads > 0) parts.Add($"{threads:N0} comment{(threads == 1 ? "" : "s")} ({open:N0} open)");
            if (notesN > 0) parts.Add($"{notesN:N0} note{(notesN == 1 ? "" : "s")}");
            var byWho = items.GroupBy(i => i.Author.Length == 0 ? "(no author)" : i.Author, StringComparer.OrdinalIgnoreCase)
                             .OrderByDescending(g => g.Count()).Select(g => $"{g.Key} {g.Count():N0}");
            Show(new ResultSpec
            {
                Key = "comments",
                Title = "Comments and notes",
                Subtitle = items.Count == 0
                    ? "No comments or notes in this workbook."
                    : $"{string.Join(" and ", parts)} on {sheets:N0} sheet{(sheets == 1 ? "" : "s")}. By author: {string.Join(", ", byWho)}. Open comments in bold.",
                Columns = new[] { "Sheet", "Cell", "Author", "Text", "Replies", "Kind", "Date", "Row label" },
                Widths = new double[] { 110, 60, 120, 420, 55, 75, 105, 200 },
                Rows = rows,
                FollowSelection = true,
                Actions = new List<ResultAction>
                {
                    new ResultAction { Label = "Refresh", NeedsSelection = false, Run = sel => { ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(CommentsList)); return "Refreshing…"; } },
                },
            });
        }

        private static T Safe<T>(Func<T> get) { try { return get(); } catch { return default(T); } }
        private static string Flat(string s) => Regex.Replace((s ?? "").Trim(), @"\s*[\r\n]+\s*", " / ");

        // ===================== drill down =====================

        /// <summary>
        /// The ultimate inputs of the selected cells: every typed-in value reached by following their formulas back
        /// (other sheets, ranges and defined names included), plus numbers typed into those formulas and names that hold
        /// a value. Whatever couldn't be followed (OFFSET / INDIRECT with no known target, closed workbooks) is listed too.
        /// </summary>
        public static void DrillDown()
        {
            if (!(App.Selection is Excel.Range sel)) return;
            var wb = App.ActiveWorkbook;
            var ws0 = (Excel.Worksheet)sel.Worksheet;
            var sw = Stopwatch.StartNew();
            App.StatusBar = "Chexcel: indexing…";
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var starts = new List<(string Book, string Sheet, int Row, int Col)>();
            foreach (Excel.Range area in sel.Areas)
            {
                int r0 = area.Row, c0 = area.Column, nr = area.Rows.Count, nc = area.Columns.Count;
                if ((long)nr * nc > 100_000) { nr = Math.Min(nr, 100_000 / Math.Max(1, nc)); }
                for (int r = 0; r < nr; r++) for (int c = 0; c < nc; c++) starts.Add((book, ws0.Name, r0 + r, c0 + c));
            }

            // Each sheet's used range read once: values, and which cells hold formulas.
            var sheets = new Dictionary<string, (int R0, int C0, object[,] V, object[,] F, Excel.Worksheet Ws)>(StringComparer.OrdinalIgnoreCase);
            (int R0, int C0, object[,] V, object[,] F, Excel.Worksheet Ws)? Snapshot(string b, string s)
            {
                if (!string.Equals(b, book, StringComparison.OrdinalIgnoreCase)) return null;
                if (sheets.TryGetValue(s, out var snap)) return snap;
                Excel.Worksheet ws;
                try { ws = (Excel.Worksheet)wb.Worksheets[s]; } catch { return null; }
                var ur = Infrastructure.Used.Readable(ws);
                snap = (ur.Row, ur.Column, Editing.CellSnapshot.As2D(ur.Value2), Editing.CellSnapshot.As2D(Editing.CellSnapshot.GetFormula2(ur)), ws);
                sheets[s] = snap;
                return snap;
            }
            IEnumerable<(int, int)> Constants(string b, string s, A1Area area)
            {
                var snap = Snapshot(b, s);
                if (snap == null) yield break;
                var (r0, c0, v, f, _) = snap.Value;
                int n = v.GetLength(0), m = v.GetLength(1);
                int r1 = Math.Max(area.Row1, r0), r2 = Math.Min(area.Row2, r0 + n - 1), c1 = Math.Max(area.Col1, c0), c2 = Math.Min(area.Col2, c0 + m - 1);
                for (int r = r1; r <= r2; r++)
                    for (int c = c1; c <= c2; c++)
                    {
                        var val = v[r - r0 + 1, c - c0 + 1];
                        if (val == null || (val is string t && t.Length == 0)) continue;
                        if (f[r - r0 + 1, c - c0 + 1] is string fs && fs.StartsWith("=", StringComparison.Ordinal)) continue;
                        yield return (r, c);
                    }
            }

            App.StatusBar = "Chexcel: drilling down…";
            var res = Dependencies.DrillDown.Run(IndexManager.Index, starts, Constants);
            var order = new List<string>();
            foreach (Excel.Worksheet w in wb.Worksheets) order.Add(w.Name);
            int SheetRank(string s) { int i = order.FindIndex(x => string.Equals(x, s, StringComparison.OrdinalIgnoreCase)); return i < 0 ? int.MaxValue : i; }

            var rows = new List<ResultRow>();
            // Typed-in inputs, as runs of neighbouring cells along a row.
            var inputs = res.Inputs.OrderBy(i => SheetRank(i.Sheet)).ThenBy(i => i.Row).ThenBy(i => i.Col).ToList();
            int runs = 0;
            for (int k = 0; k < inputs.Count && rows.Count < MaxRows;)
            {
                var first = inputs[k];
                int end = k;
                while (end + 1 < inputs.Count && string.Equals(inputs[end + 1].Sheet, first.Sheet, StringComparison.OrdinalIgnoreCase)
                       && inputs[end + 1].Row == first.Row && inputs[end + 1].Col == inputs[end].Col + 1) end++;
                var last = inputs[end];
                var snap = Snapshot(first.Book, first.Sheet).Value;
                var address = A1Area.FromRange(first.Row, first.Col, last.Row, last.Col).ToAddress();
                int i = first.Row - snap.R0 + 1;
                string label = Explorer.SheetLabels.RowLabel(snap.Ws, first.Col,
                    col => col >= snap.C0 && col < snap.C0 + snap.V.GetLength(1) && i >= 1 && i <= snap.V.GetLength(0) ? snap.V[i, col - snap.C0 + 1] : null);
                rows.Add(new ResultRow
                {
                    Cells = new[] { first.Sheet, address, label, (end - k + 1).ToString("N0"), Shown(snap.Ws, first.Row, first.Col, snap.V[i, first.Col - snap.C0 + 1]), "Typed-in value" },
                    Target = new NavTarget { Workbook = book, Sheet = first.Sheet, Address = address },
                });
                runs++;
                k = end + 1;
            }
            // Numbers typed into the formulas passed through.
            int inFormulas = 0;
            foreach (var kv in res.Formulas.OrderBy(g => SheetRank(g.Key.Sheet)).ThenBy(g => g.Key.RepRow).ThenBy(g => g.Key.RepCol))
            {
                List<string> numbers;
                try { numbers = Mapping.Classifier.HardcodedNumbers(kv.Key.RepFormula ?? ""); } catch { continue; }
                if (numbers.Count == 0) continue;
                inFormulas++;
                var at = $"{A1Area.ColumnName(kv.Key.RepCol)}{kv.Key.RepRow}";
                rows.Add(new ResultRow
                {
                    Cells = new[] { kv.Key.Sheet, at, kv.Key.RepFormula, kv.Value.ToString("N0"), string.Join("  ", numbers), "Number in a formula" },
                    Target = new NavTarget { Workbook = book, Sheet = kv.Key.Sheet, Address = at },
                });
            }
            foreach (var nd in res.ValueNames.OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase))
                rows.Add(new ResultRow { Cells = new[] { nd.Scope ?? "(workbook)", nd.Name, "", "1", nd.RefersTo, "Value in a name" } });
            foreach (var u in res.Unresolved.Take(200))
            {
                var at = $"{A1Area.ColumnName(u.Col)}{u.Row}";
                rows.Add(new ResultRow
                {
                    Cells = new[] { u.Sheet, at, "", "1", "", "Not followed: OFFSET / INDIRECT target unknown" },
                    Target = new NavTarget { Workbook = book, Sheet = u.Sheet, Address = at },
                });
            }
            foreach (var e in res.External) rows.Add(new ResultRow { Cells = new[] { e, "", "", "", "", "Not followed: other workbook or missing sheet" } });
            foreach (var n in res.UnknownNames) rows.Add(new ResultRow { Cells = new[] { "", n, "", "", "", "Not followed: name not defined" } });
            App.StatusBar = false;

            string what = sel.Count == 1 ? $"{ws0.Name}!{((Excel.Range)sel.Cells[1, 1]).Address[false, false]}" : $"The {sel.Count:N0} selected cells";
            int inputSheets = res.Inputs.Select(x => x.Sheet.ToUpperInvariant()).Distinct().Count();
            string subtitle = res.Inputs.Count == 0 && res.FormulaCells == 0
                ? $"{what} holds no formula that refers to other cells."
                : $"{what} depends on {res.Inputs.Count:N0} typed-in value{(res.Inputs.Count == 1 ? "" : "s")} ({runs:N0} run{(runs == 1 ? "" : "s")} on {inputSheets:N0} sheet{(inputSheets == 1 ? "" : "s")}), through {res.FormulaCells:N0} formula cell{(res.FormulaCells == 1 ? "" : "s")}."
                  + (inFormulas > 0 ? $" {inFormulas:N0} of those formulas {(inFormulas == 1 ? "has a number" : "have numbers")} typed into {(inFormulas == 1 ? "it" : "them")}." : "")
                  + (res.ValueNames.Count > 0 ? $" {res.ValueNames.Count:N0} name{(res.ValueNames.Count == 1 ? " holds" : "s hold")} a value." : "")
                  + (res.Unresolved.Count + res.External.Count + res.UnknownNames.Count > 0 ? " Some references could not be followed (listed)." : "")
                  + (res.Truncated ? " Stopped early: too many formula cells." : "");
            Log.Info($"Drill down {what}: {res.Inputs.Count:N0} inputs, {res.FormulaCells:N0} formula cells, {sw.ElapsedMilliseconds} ms");
            Show(new ResultSpec
            {
                Key = "drill",
                Title = "Drill down",
                Subtitle = subtitle,
                Columns = new[] { "Sheet", "Cells", "Row label", "Count", "Value", "Kind" },
                Widths = new double[] { 110, 100, 240, 60, 120, 200 },
                Rows = rows,
                FollowSelection = true,
            });
        }

        // ===================== precedents / dependents of a range =====================

        /// <summary>
        /// When more than one cell is selected: the selection's precedents outside it (cells its formulas refer to), or its
        /// dependents outside it (formulas that refer to it), as a list. One rectangular range only: with several, the
        /// first is used. Returns false when a single cell is selected (the explorer handles that).
        /// </summary>
        public static bool TraceRange(ExplorerMode mode)
        {
            var sel = App.Selection as Excel.Range;
            if (sel == null || Convert.ToInt64(sel.CountLarge) < 2) return false;
            var first = sel.Areas[1];
            if (Convert.ToInt64(first.CountLarge) < 2) return false;
            var ws = (Excel.Worksheet)first.Worksheet;
            var wb = (Excel.Workbook)ws.Parent;
            string book = wb.Name, sheet = ws.Name;
            int r1 = first.Row, c1 = first.Column, r2 = r1 + first.Rows.Count - 1, c2 = c1 + first.Columns.Count - 1;
            // A whole-column or whole-row selection: only the part with content.
            var ur = Infrastructure.Used.Readable(ws);
            r2 = Math.Min(r2, ur.Row + ur.Rows.Count - 1); c2 = Math.Min(c2, ur.Column + ur.Columns.Count - 1);
            if (r2 < r1 || c2 < c1) { App.StatusBar = "Chexcel: the selection is empty."; return true; }
            var selArea = A1Area.FromRange(r1, c1, r2, c2);
            string selText = $"{sheet}!{selArea.ToAddress()}";
            bool Inside(string b, string s, int r, int c) =>
                string.Equals(b, book, StringComparison.OrdinalIgnoreCase) && string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase) && selArea.Contains(r, c);

            var sw = Stopwatch.StartNew();
            App.StatusBar = "Chexcel: indexing…";
            IndexManager.EnsureFresh(book, dynamic: false);
            var idx = IndexManager.Index;
            var rows = new List<ResultRow>();
            string subtitle, extra = sel.Areas.Count > 1 ? " Only the first of the selected ranges is traced." : "";

            // Labels and values: each sheet's used range read once.
            var snaps = new Dictionary<string, (int R0, int C0, object[,] V, Excel.Worksheet Ws)>(StringComparer.OrdinalIgnoreCase);
            (int R0, int C0, object[,] V, Excel.Worksheet Ws)? Snap(string b, string s)
            {
                string key = b + "|" + s;
                if (snaps.TryGetValue(key, out var sn)) return sn;
                try
                {
                    var w = (Excel.Worksheet)App.Workbooks[b].Worksheets[s];
                    var u = Infrastructure.Used.Content(w);
                    if ((long)u.Rows.Count * u.Columns.Count > 5_000_000) return null;
                    return snaps[key] = (u.Row, u.Column, Editing.CellSnapshot.As2D(u.Value2), w);
                }
                catch { return null; }
            }
            ResultRow Line(string b, string s, A1Area a, string count, string extraCol)
            {
                string label = "", value = "";
                var sn = Snap(b, s);
                if (sn != null)
                {
                    var (r0, c0, v, w) = sn.Value;
                    int i = a.Row1 - r0 + 1, j = a.Col1 - c0 + 1;
                    bool inRange = i >= 1 && i <= v.GetLength(0);
                    label = Explorer.SheetLabels.RowLabel(w, a.Col1, col => inRange && col >= c0 && col < c0 + v.GetLength(1) ? v[i, col - c0 + 1] : null);
                    if (a.IsSingleCell && inRange && j >= 1 && j <= v.GetLength(1)) value = Shown(w, a.Row1, a.Col1, v[i, j]);
                }
                string where = string.Equals(b, book, StringComparison.OrdinalIgnoreCase) ? s : $"[{b}]{s}";
                return new ResultRow
                {
                    Cells = new[] { where, a.ToAddress(), label, count, value, extraCol },
                    Target = new NavTarget { Workbook = b, Sheet = s, Address = a.ToAddress() },
                };
            }
            // Single cells merged into runs along a row: (book, sheet, row) → sorted columns.
            IEnumerable<(string B, string S, A1Area A)> Runs(IEnumerable<(string B, string S, int R, int C)> cells) =>
                cells.Distinct().GroupBy(x => (x.B.ToUpperInvariant(), x.S.ToUpperInvariant(), x.R))
                     .SelectMany(g =>
                     {
                         var cols = g.Select(x => x.C).OrderBy(c => c).ToList();
                         var list = new List<(string, string, A1Area)>();
                         var any = g.First();
                         for (int k = 0; k < cols.Count;)
                         {
                             int e = k; while (e + 1 < cols.Count && cols[e + 1] == cols[e] + 1) e++;
                             list.Add((any.B, any.S, A1Area.FromRange(any.R, cols[k], any.R, cols[e])));
                             k = e + 1;
                         }
                         return list;
                     });
            var order = new List<string>();
            foreach (Excel.Worksheet w in wb.Worksheets) order.Add(w.Name);
            int Rank(string b, string s) => string.Equals(b, book, StringComparison.OrdinalIgnoreCase)
                ? Math.Max(0, order.FindIndex(x => string.Equals(x, s, StringComparison.OrdinalIgnoreCase))) : int.MaxValue;

            if (mode == ExplorerMode.Precedents)
            {
                var singles = new List<(string, string, int, int)>();
                var ranges = new Dictionary<(string, string, string), (string B, string S, A1Area A, int Uses)>();
                int formulas = 0, unresolved = 0;
                var ext = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var (r, c) in idx.FormulaCellsIn(book, sheet, selArea).ToList())
                {
                    var p = idx.Precedents(book, sheet, r, c, includeDynamic: false);
                    if (p == null) continue;
                    formulas++;
                    if (p.Group.Dynamic) unresolved++;
                    foreach (var (b, s, a) in p.Areas)
                    {
                        if (!idx.HasSheet(b, s)) { ext.Add(string.Equals(b, book, StringComparison.OrdinalIgnoreCase) ? s : $"[{b}]{s}"); }
                        bool sameSheet = string.Equals(b, book, StringComparison.OrdinalIgnoreCase) && string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase);
                        if (sameSheet && selArea.Contains(a.Row1, a.Col1) && selArea.Contains(a.Row2, a.Col2)) continue; // all inside
                        if (a.IsSingleCell) { singles.Add((b, s, a.Row1, a.Col1)); continue; }
                        var key = (b.ToUpperInvariant(), s.ToUpperInvariant(), a.ToAddress());
                        ranges[key] = ranges.TryGetValue(key, out var x) ? (x.B, x.S, x.A, x.Uses + 1) : (b, s, a, 1);
                    }
                }
                var lines = Runs(singles).Select(x => (x.B, x.S, x.A, Note: ""))
                    .Concat(ranges.Values.Select(x => (x.B, x.S, x.A, Note: string.Equals(x.B, book, StringComparison.OrdinalIgnoreCase) && string.Equals(x.S, sheet, StringComparison.OrdinalIgnoreCase) && selArea.Intersects(x.A) ? "Range, partly inside the selection" : "Range")))
                    .OrderBy(x => Rank(x.B, x.S)).ThenBy(x => x.S, StringComparer.OrdinalIgnoreCase).ThenBy(x => x.A.Row1).ThenBy(x => x.A.Col1).ToList();
                foreach (var l in lines.Take(MaxRows))
                    rows.Add(Line(l.B, l.S, l.A, ((long)(l.A.Row2 - l.A.Row1 + 1) * (l.A.Col2 - l.A.Col1 + 1)).ToString("N0"), l.Note));
                foreach (var e in ext) rows.Add(new ResultRow { Cells = new[] { e, "", "", "", "", "Other workbook or missing sheet: not followed" } });
                int sheetsN = lines.Select(x => x.B + "|" + x.S).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                subtitle = formulas == 0
                    ? $"{selText} holds no formulas, so it has no precedents."
                    : $"The {formulas:N0} formula{(formulas == 1 ? "" : "s")} in {selText} refer to {lines.Count:N0} range{(lines.Count == 1 ? "" : "s")} outside it, on {sheetsN:N0} sheet{(sheetsN == 1 ? "" : "s")}. Cells next to each other in a row are one line."
                      + (unresolved > 0 ? $" {unresolved:N0} use OFFSET / INDIRECT, whose targets aren't listed (the explorer's Include indirect follows them for one cell)." : "");
            }
            else
            {
                var hits = idx.Dependents(book, sheet, selArea, int.MaxValue, includeDynamic: false)
                              .Where(h => !Inside(h.Book, h.Sheet, h.Row, h.Col)).ToList();
                var lines = Runs(hits.Select(h => (h.Book, h.Sheet, h.Row, h.Col)))
                    .OrderBy(x => Rank(x.B, x.S)).ThenBy(x => x.S, StringComparer.OrdinalIgnoreCase).ThenBy(x => x.A.Row1).ThenBy(x => x.A.Col1).ToList();
                foreach (var l in lines.Take(MaxRows))
                {
                    string formula = "";
                    var g = idx.GroupAt(l.B, l.S, l.A.Row1, l.A.Col1);
                    if (g != null) { try { formula = Explorer.ExplorerEngine.GetFormula2((Excel.Range)((Excel.Worksheet)App.Workbooks[l.B].Worksheets[l.S]).Cells[l.A.Row1, l.A.Col1]); } catch { formula = g.RepFormula; } }
                    rows.Add(Line(l.B, l.S, l.A, ((long)(l.A.Col2 - l.A.Col1 + 1)).ToString("N0"), formula));
                }
                int sheetsN = lines.Select(x => x.B + "|" + x.S).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                subtitle = hits.Count == 0
                    ? $"No formula outside {selText} uses it."
                    : $"{hits.Count:N0} formula{(hits.Count == 1 ? "" : "s")} outside {selText} use it ({lines.Count:N0} run{(lines.Count == 1 ? "" : "s")} on {sheetsN:N0} sheet{(sheetsN == 1 ? "" : "s")}). Cells next to each other in a row are one line. OFFSET / INDIRECT are not followed.";
            }
            App.StatusBar = false;
            Log.Info($"Trace {mode} of {selText}: {rows.Count:N0} lines, {sw.ElapsedMilliseconds} ms");
            Show(new ResultSpec
            {
                Key = mode == ExplorerMode.Precedents ? "rangeprec" : "rangedep",
                Title = mode == ExplorerMode.Precedents ? "Precedents of the selection" : "Dependents of the selection",
                Subtitle = subtitle + extra,
                Columns = mode == ExplorerMode.Precedents
                    ? new[] { "Sheet", "Cells", "Row label", "Count", "Value", "Note" }
                    : new[] { "Sheet", "Cells", "Row label", "Count", "Value", "Formula" },
                Widths = new double[] { 110, 100, 240, 60, 110, 300 },
                Rows = rows,
                FollowSelection = true,
            });
            return true;
        }

        // ===================== drill up =====================

        /// <summary>
        /// The ultimate outputs of the selected cells: every formula reached by following the cells that use them, forward
        /// through other sheets and names, that nothing else uses. Listed as runs along a row, with row label, value and formula.
        /// </summary>
        public static void DrillUp()
        {
            if (!(App.Selection is Excel.Range sel)) return;
            var wb = App.ActiveWorkbook;
            var ws0 = (Excel.Worksheet)sel.Worksheet;
            var sw = Stopwatch.StartNew();
            App.StatusBar = "Chexcel: indexing…";
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var starts = new List<(string Book, string Sheet, int Row, int Col)>();
            foreach (Excel.Range area in sel.Areas)
            {
                int r0 = area.Row, c0 = area.Column, nr = area.Rows.Count, nc = area.Columns.Count;
                if ((long)nr * nc > 100_000) nr = Math.Min(nr, 100_000 / Math.Max(1, nc));
                for (int r = 0; r < nr; r++) for (int c = 0; c < nc; c++) starts.Add((book, ws0.Name, r0 + r, c0 + c));
            }
            App.StatusBar = "Chexcel: drilling up…";
            var res = Dependencies.DrillUp.Run(IndexManager.Index, starts);

            var order = new List<string>();
            foreach (Excel.Worksheet w in wb.Worksheets) order.Add(w.Name);
            int SheetRank(string s) { int i = order.FindIndex(x => string.Equals(x, s, StringComparison.OrdinalIgnoreCase)); return i < 0 ? int.MaxValue : i; }
            var sheets = new Dictionary<string, (int R0, int C0, object[,] V, Excel.Worksheet Ws)>(StringComparer.OrdinalIgnoreCase);
            (int R0, int C0, object[,] V, Excel.Worksheet Ws) Snap(string s)
            {
                if (sheets.TryGetValue(s, out var snap)) return snap;
                var ws = (Excel.Worksheet)wb.Worksheets[s];
                var ur = Infrastructure.Used.Readable(ws);
                return sheets[s] = (ur.Row, ur.Column, Editing.CellSnapshot.As2D(ur.Value2), ws);
            }

            var rows = new List<ResultRow>();
            var outs = res.Outputs.Where(o => string.Equals(o.Book, book, StringComparison.OrdinalIgnoreCase))
                                  .OrderBy(o => SheetRank(o.Sheet)).ThenBy(o => o.Row).ThenBy(o => o.Col).ToList();
            int runs = 0;
            for (int k = 0; k < outs.Count && rows.Count < MaxRows;)
            {
                var first = outs[k];
                var g = IndexManager.Index.GroupAt(first.Book, first.Sheet, first.Row, first.Col);
                int end = k;
                // A run: neighbouring cells along the row with the same formula (R1C1).
                while (end + 1 < outs.Count && string.Equals(outs[end + 1].Sheet, first.Sheet, StringComparison.OrdinalIgnoreCase)
                       && outs[end + 1].Row == first.Row && outs[end + 1].Col == outs[end].Col + 1
                       && IndexManager.Index.GroupAt(first.Book, first.Sheet, first.Row, outs[end + 1].Col) == g) end++;
                var last = outs[end];
                var snap = Snap(first.Sheet);
                int i = first.Row - snap.R0 + 1, j = first.Col - snap.C0 + 1;
                object v = i >= 1 && i <= snap.V.GetLength(0) && j >= 1 && j <= snap.V.GetLength(1) ? snap.V[i, j] : null;
                string label = Explorer.SheetLabels.RowLabel(snap.Ws, first.Col,
                    col => i >= 1 && i <= snap.V.GetLength(0) && col >= snap.C0 && col < snap.C0 + snap.V.GetLength(1) ? snap.V[i, col - snap.C0 + 1] : null);
                var address = A1Area.FromRange(first.Row, first.Col, last.Row, last.Col).ToAddress();
                string formula = "";
                try { formula = Explorer.ExplorerEngine.GetFormula2((Excel.Range)snap.Ws.Cells[first.Row, first.Col]); } catch { }
                rows.Add(new ResultRow
                {
                    Cells = new[] { first.Sheet, address, label, (end - k + 1).ToString("N0"), Shown(snap.Ws, first.Row, first.Col, v), formula },
                    Target = new NavTarget { Workbook = book, Sheet = first.Sheet, Address = address },
                });
                runs++;
                k = end + 1;
            }
            int other = res.Outputs.Count - outs.Count;
            if (other > 0) rows.Add(new ResultRow { Cells = new[] { "", "", "", other.ToString("N0"), "", "In other open workbooks" } });
            App.StatusBar = false;

            string what = sel.Count == 1 ? $"{ws0.Name}!{((Excel.Range)sel.Cells[1, 1]).Address[false, false]}" : $"The {sel.Count:N0} selected cells";
            int outSheets = outs.Select(x => x.Sheet.ToUpperInvariant()).Distinct().Count();
            string subtitle = res.Outputs.Count == 0
                ? (res.UnusedStarts.Count == starts.Count ? $"Nothing uses {what}: it is an output itself." : $"{what} feeds no formula that ends a chain.")
                : $"{what} feeds {res.Outputs.Count:N0} final output{(res.Outputs.Count == 1 ? "" : "s")} ({runs:N0} run{(runs == 1 ? "" : "s")} on {outSheets:N0} sheet{(outSheets == 1 ? "" : "s")}), "
                  + $"through {res.FormulaCells:N0} formula cell{(res.FormulaCells == 1 ? "" : "s")}. A final output is a formula nothing else uses (charts, conditional formats and data validation are not counted as uses)."
                  + (res.UnusedStarts.Count > 0 && starts.Count > 1 ? $" {res.UnusedStarts.Count:N0} of the selected cells are used by nothing." : "")
                  + (res.Truncated ? " Stopped early: too many formula cells." : "");
            Log.Info($"Drill up {what}: {res.Outputs.Count:N0} outputs, {res.FormulaCells:N0} formula cells, {sw.ElapsedMilliseconds} ms");
            Show(new ResultSpec
            {
                Key = "drillup",
                Title = "Drill up",
                Subtitle = subtitle,
                Columns = new[] { "Sheet", "Cells", "Row label", "Count", "Value", "Formula" },
                Widths = new double[] { 110, 100, 240, 60, 110, 320 },
                Rows = rows,
                FollowSelection = true,
            });
        }

        // ===================== unique formulas =====================

        public static void UniqueFormulas()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var rows = new List<ResultRow>();
            int total = 0, groups = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                foreach (var g in IndexManager.Index.Groups(book, ws.Name).OrderBy(g => g.RepRow).ThenBy(g => g.RepCol))
                {
                    total += g.Cells;
                    groups++;
                    if (rows.Count >= MaxRows) continue;
                    var first = $"{A1Area.ColumnName(g.RepCol)}{g.RepRow}";
                    int minC = g.Runs.Min(r => r.C1), maxC = g.Runs.Max(r => r.C2);
                    var extent = A1Area.FromRange(g.MinRow, minC, g.MaxRow, maxC).ToAddress();
                    rows.Add(new ResultRow
                    {
                        Cells = new string[] { ws.Name, first, g.Cells.ToString("N0"), extent, g.RepFormula },
                        Target = new NavTarget { Workbook = book, Sheet = ws.Name, Address = first },
                    });
                }
            }
            Show(new ResultSpec
            {
                Key = "unique",
                Title = "Unique formulas",
                Subtitle = $"{total:N0} formulas reduce to {groups:N0} distinct formulas.",
                Columns = new[] { "Sheet", "First cell", "Copies", "Extent", "Formula (first cell)" },
                Widths = new double[] { 120, 80, 70, 110, 520 },
                Rows = rows,
            });
        }

        // ===================== hardcoded numbers in formulas / external links =====================

        /// <summary>Formulas with a number typed into them (=B4*1.05): each distinct formula once, with the numbers.</summary>
        public static void HardcodedFormulas() => FormulaScan(hardcodes: true);

        /// <summary>Formulas that link to other workbooks, plus the workbook's link sources.</summary>
        public static void ExternalLinks() => FormulaScan(hardcodes: false);

        private static void FormulaScan(bool hardcodes)
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var rows = new List<ResultRow>();
            int cells = 0, groups = 0;
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                var names = Mapping.FormulaMap.NameTargets(wb, ws.Name);
                foreach (var g in IndexManager.Index.Groups(book, ws.Name).OrderBy(g => g.RepRow).ThenBy(g => g.RepCol))
                {
                    if (g.RepFormula == null) continue;
                    string detail;
                    try
                    {
                        if (hardcodes)
                        {
                            var numbers = Mapping.Classifier.HardcodedNumbers(g.RepFormula);
                            if (numbers.Count == 0) continue;
                            detail = string.Join("  ", numbers);
                        }
                        else
                        {
                            if (!Mapping.Classifier.Flags(g.RepFormula, ws.Name, names).External) continue;
                            detail = string.Join("  ", Regex.Matches(g.RepFormula, @"\[[^\]]+\]").Cast<Match>().Select(m => m.Value).Distinct());
                            if (detail.Length == 0) detail = "(via a defined name)";
                        }
                    }
                    catch { continue; }
                    cells += g.Cells;
                    groups++;
                    if (rows.Count >= MaxRows) continue;
                    var first = $"{A1Area.ColumnName(g.RepCol)}{g.RepRow}";
                    int minC = g.Runs.Min(r => r.C1), maxC = g.Runs.Max(r => r.C2);
                    rows.Add(new ResultRow
                    {
                        Cells = new[] { ws.Name, first, g.Cells.ToString("N0"), A1Area.FromRange(g.MinRow, minC, g.MaxRow, maxC).ToAddress(), detail, g.RepFormula },
                        Target = new NavTarget { Workbook = book, Sheet = ws.Name, Address = first },
                    });
                }
            }

            string sources = "";
            if (!hardcodes)
            {
                try
                {
                    if (wb.LinkSources(Excel.XlLink.xlExcelLinks) is Array links && links.Length > 0)
                        sources = " Linked workbooks: " + string.Join(", ", links.Cast<object>().Select(o => System.IO.Path.GetFileName(Convert.ToString(o)))) + ".";
                }
                catch { }
            }
            Show(new ResultSpec
            {
                Key = hardcodes ? "hardcodes" : "extlinks",
                Title = hardcodes ? "Hardcoded numbers in formulas" : "External links",
                Subtitle = hardcodes
                    ? $"{cells:N0} formula cells ({groups:N0} distinct formulas) have numbers typed into them (0, 1 and structural arguments skipped)."
                    : (groups == 0 ? "No formulas link to other workbooks." : $"{cells:N0} formula cells ({groups:N0} distinct formulas) refer to other workbooks.") + sources
                      + " Charts, names, validation and conditional formats not checked.",
                Columns = new[] { "Sheet", "First cell", "Copies", "Extent", hardcodes ? "Numbers" : "Workbooks", "Formula (first cell)" },
                Widths = new double[] { 120, 75, 60, 110, hardcodes ? 110 : 200, 440 },
                Rows = rows,
                FollowSelection = true,
            });
        }

        // ===================== calculation flow =====================

        public static void CalculationFlow()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var flow = IndexManager.Index.SheetFlow(book);
            var order = new List<string>();
            foreach (Excel.Worksheet ws in wb.Worksheets) order.Add(ws.Name);

            var rows = flow.OrderBy(kv => Rank(order, kv.Key.From)).ThenBy(kv => Rank(order, kv.Key.To))
                .Select(kv =>
                {
                    var ex = kv.Value.Example;
                    int bang = ex.LastIndexOf('!');
                    return new ResultRow
                    {
                        Cells = new string[] { kv.Key.From, "→", kv.Key.To, kv.Value.Cells.ToString("N0"), ex },
                        Target = new NavTarget { Workbook = book, Sheet = ex.Substring(0, bang), Address = ex.Substring(bang + 1) },
                        Strong = kv.Value.Cells >= 1000,
                    };
                }).ToList();

            Show(new ResultSpec
            {
                Key = "flow",
                Title = "Calculation flow",
                Subtitle = "Which sheets feed which: " + FlowOrder(order, flow.Keys.ToList()) +
                           ".",
                Columns = new[] { "From sheet", "", "To sheet", "Formula cells", "Example" },
                Widths = new double[] { 180, 30, 180, 100, 180 },
                Rows = rows,
            });
        }

        private static int Rank(List<string> order, string sheet)
        {
            int i = order.FindIndex(s => string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase));
            return i < 0 ? int.MaxValue : i;
        }

        /// <summary>Sheets in calculation order (sources first), ignoring circular sheet links.</summary>
        private static string FlowOrder(List<string> sheets, List<(string From, string To)> edges)
        {
            var nodes = sheets.Where(s => edges.Any(e => e.From == s || e.To == s)).ToList();
            var indeg = nodes.ToDictionary(n => n, n => edges.Count(e => e.To == n && e.From != n && nodes.Contains(e.From)));
            var result = new List<string>();
            var ready = new Queue<string>(nodes.Where(n => indeg[n] == 0));
            while (ready.Count > 0)
            {
                var n = ready.Dequeue();
                result.Add(n);
                foreach (var e in edges.Where(e => e.From == n && nodes.Contains(e.To)))
                    if (--indeg[e.To] == 0) ready.Enqueue(e.To);
            }
            var cyclic = nodes.Except(result).ToList();
            return string.Join(" → ", result) + (cyclic.Count > 0 ? "  (two-way links: " + string.Join(", ", cyclic) + ")" : "");
        }

        // ===================== names manager =====================

        public static void NamesManager()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            IndexManager.EnsureFresh();
            string book = wb.Name;
            var used = IndexManager.Index.UsedNameKeys();
            var rows = new List<ResultRow>();
            int broken = 0, unused = 0, external = 0, hidden = 0;

            foreach (Excel.Name n in wb.Names)
            {
                try
                {
                    string full = n.Name, bare = full, scope = null;
                    if (n.Parent is Excel.Worksheet pws) { scope = pws.Name; bare = full.Substring(full.LastIndexOf('!') + 1); }
                    if (bare.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) continue;
                    string refersTo = n.RefersTo as string ?? "";
                    bool builtIn = bare.StartsWith("_", StringComparison.Ordinal) || bare.StartsWith("Print_", StringComparison.OrdinalIgnoreCase) ||
                                   bare.Equals("Criteria", StringComparison.OrdinalIgnoreCase) || bare.Equals("Extract", StringComparison.OrdinalIgnoreCase);
                    var flags = new List<string>();
                    if (refersTo.Contains("#REF!")) { flags.Add("Broken (#REF!)"); broken++; }
                    if (refersTo.Contains("[") || refersTo.Contains(".xl")) { flags.Add("External link"); external++; }
                    if (!builtIn && !used.Contains(DependencyIndex.NameKey(book, scope, bare))) { flags.Add("Unused"); unused++; }
                    if (!n.Visible) { flags.Add("Hidden"); hidden++; }
                    if (builtIn) flags.Add("Built-in");
                    if (refersTo.IndexOf("OFFSET(", StringComparison.OrdinalIgnoreCase) >= 0 || refersTo.IndexOf("INDIRECT(", StringComparison.OrdinalIgnoreCase) >= 0) flags.Add("Dynamic");

                    NavTarget target = null;
                    try
                    {
                        var r = n.RefersToRange;
                        var ws = (Excel.Worksheet)r.Worksheet;
                        target = new NavTarget { Workbook = ((Excel.Workbook)ws.Parent).Name, Sheet = ws.Name, Address = r.Address[false, false] };
                    }
                    catch { /* not a range */ }

                    rows.Add(new ResultRow
                    {
                        Cells = new string[] { bare, scope ?? "(workbook)", string.Join(", ", flags), refersTo },
                        Target = target,
                        Tag = full,
                        Strong = flags.Any(f => f.StartsWith("Broken", StringComparison.Ordinal)),
                    });
                }
                catch (Exception ex) { Log.Error("Names manager", ex); }
            }
            rows = rows.OrderByDescending(r => r.Strong).ThenBy(r => r.Cells[2].Length == 0).ThenBy(r => r.Cells[0]).ToList();

            Show(new ResultSpec
            {
                Key = "names",
                Title = "Names manager",
                Subtitle = $"{rows.Count:N0} names: {broken} broken, {unused} unused, {external} external, {hidden} hidden.",
                Columns = new[] { "Name", "Scope", "Status", "Refers to" },
                Widths = new double[] { 220, 120, 220, 380 },
                Rows = rows,
                Actions = new List<ResultAction>
                {
                    new ResultAction
                    {
                        Label = "Delete selected",
                        RemovesRows = true,
                        Confirm = sel => $"Delete {sel.Count} name(s)? Formulas that use them will show #NAME?. You can undo with Excel's Undo only if nothing else changes.",
                        Run = sel =>
                        {
                            int deleted = 0;
                            foreach (var r in sel)
                            {
                                try { ((Excel.Name)wb.Names.Item((string)r.Tag)).Delete(); deleted++; }
                                catch (Exception ex) { Log.Error("Delete name " + r.Tag, ex); }
                            }
                            return $"Deleted {deleted} name(s).";
                        },
                    },
                    new ResultAction
                    {
                        Label = "Unhide selected",
                        Run = sel =>
                        {
                            int n = 0;
                            foreach (var r in sel)
                            {
                                try { ((Excel.Name)wb.Names.Item((string)r.Tag)).Visible = true; n++; } catch { }
                            }
                            return $"Made {n} name(s) visible in Excel's Name Manager.";
                        },
                    },
                },
            });
        }

        // ===================== pathfinder =====================

        /// <summary>Shortest chain of formulas from the active cell (an input) to a cell the user picks (an output).</summary>
        public static void Pathfinder()
        {
            var start = App.ActiveCell;
            if (start == null) return;
            object picked = App.InputBox("Pathfinder: select the output cell to trace to from " + start.Address[false, false] + ".",
                                         "Chexcel pathfinder", Type: 8);
            if (!(picked is Excel.Range end)) return;
            end = (Excel.Range)end.Cells[1, 1];

            IndexManager.EnsureFresh();
            var startKey = Key(start);
            var endKey = Key(end);
            var parent = new Dictionary<(string, string, int, int), (string, string, int, int)>();
            var queue = new Queue<(string Book, string Sheet, int Row, int Col)>();
            queue.Enqueue(startKey);
            parent[startKey] = startKey;
            bool found = false;
            var sw = Stopwatch.StartNew();
            while (queue.Count > 0 && parent.Count < 300_000)
            {
                var cur = queue.Dequeue();
                if (cur.Equals(endKey)) { found = true; break; }
                foreach (var h in IndexManager.Index.Dependents(cur.Book, cur.Sheet, A1Area.FromCell(cur.Row, cur.Col)))
                {
                    var next = (h.Book, h.Sheet, h.Row, h.Col);
                    if (parent.ContainsKey(next)) continue;
                    parent[next] = cur;
                    queue.Enqueue(next);
                }
            }

            if (!found)
            {
                App.StatusBar = $"Chexcel: {end.Address[false, false]} does not depend on {start.Address[false, false]} ({parent.Count:N0} cells searched).";
                System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                    $"No calculation path from {Label(startKey)} to {Label(endKey)}.\n\n{parent.Count:N0} downstream cells were searched.",
                    "Chexcel pathfinder");
                return;
            }

            var path = new List<(string Book, string Sheet, int Row, int Col)>();
            for (var p = endKey; ; p = parent[p]) { path.Add(p); if (p.Equals(startKey)) break; }
            path.Reverse();

            var rows = new List<ResultRow>();
            for (int i = 0; i < path.Count; i++)
            {
                var (b, s, r, c) = path[i];
                var ws = (Excel.Worksheet)App.Workbooks[b].Worksheets[s];
                var cell = (Excel.Range)ws.Cells[r, c];
                var formula = cell.HasFormula is bool hf && hf ? ExplorerEngine.GetFormula2(cell) : "(input)";
                rows.Add(new ResultRow
                {
                    Cells = new string[] { (i + 1).ToString(), Label((b, s, r, c)), Explorer.SheetLabels.RowLabel(ws, r, c),
                                    ValueFormatter.Format(cell.Value2, ValueFormatter.NumberFormatOf(cell)), formula },
                    Target = new NavTarget { Workbook = b, Sheet = s, Address = A1Area.ColumnName(c) + r },
                    Strong = i == 0 || i == path.Count - 1,
                });
            }
            Show(new ResultSpec
            {
                Key = "path",
                Title = "Pathfinder",
                Subtitle = $"Shortest calculation path from {Label(startKey)} to {Label(endKey)}: {path.Count - 1} step(s). " +
                           $"{parent.Count:N0} cells searched in {sw.ElapsedMilliseconds:N0} ms.",
                Columns = new[] { "Step", "Cell", "Row label", "Value", "Formula" },
                Widths = new double[] { 45, 150, 220, 100, 420 },
                Rows = rows,
            });
        }

        private static (string, string, int, int) Key(Excel.Range cell)
        {
            var ws = (Excel.Worksheet)cell.Worksheet;
            return (((Excel.Workbook)ws.Parent).Name, ws.Name, cell.Row, cell.Column);
        }

        private static string Label((string Book, string Sheet, int Row, int Col) k) =>
            $"{k.Sheet}!{A1Area.ColumnName(k.Col)}{k.Row}";

        // ===================== macro explorer =====================

        /// <summary>Open workbooks (including hidden ones such as PERSONAL.XLSB) plus loaded macro add-ins (.xlam).</summary>
        private static List<Excel.Workbook> MacroBooks()
        {
            var books = new List<Excel.Workbook>();
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Workbook wb in App.Workbooks)
                if (names.Add(wb.Name)) books.Add(wb);
            try
            {
                foreach (Excel.AddIn a in App.AddIns2)
                {
                    try
                    {
                        if (!a.IsOpen || !a.Name.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase) || names.Contains(a.Name)) continue;
                        var wb = App.Workbooks[a.Name];
                        if (wb != null && names.Add(wb.Name)) books.Add(wb);
                    }
                    catch { }
                }
            }
            catch { }
            return books;
        }

        /// <summary>Lists VBA modules and procedures of the open workbooks; Enter runs the selected macro.</summary>
        public static void MacroExplorer()
        {
            Log.Info("Macro explorer: reading VBA projects");
            var rows = new List<ResultRow>();
            var problems = new List<string>();
            var scanned = new List<string>();
            var noMacros = new List<string>();
            foreach (var wb in MacroBooks())
            {
                scanned.Add(wb.Name);
                if (!(bool)wb.HasVBProject) { noMacros.Add(wb.Name); continue; }
                dynamic project;
                try { project = ((dynamic)wb).VBProject; }
                catch
                {
                    problems.Add(wb.Name + " (VBA access not trusted)");
                    continue;
                }
                if (project == null) continue;
                try
                {
                    if ((int)project.Protection == 1) { problems.Add(wb.Name + " (project is locked)"); continue; }
                }
                catch { }
                try
                {
                    foreach (dynamic comp in project.VBComponents)
                    {
                        int type = comp.Type; // 1 = module, 2 = class, 3 = form, 100 = sheet / ThisWorkbook
                        if (type == 2 || type == 3) continue;
                        dynamic code = comp.CodeModule;
                        int count = code.CountOfLines;
                        string module = comp.Name;
                        var seen = new HashSet<string>();
                        for (int line = code.CountOfDeclarationLines + 1; line <= count; line++)
                        {
                            string proc;
                            try { proc = code.ProcOfLine(line, out int _kind); } catch { proc = null; }
                            if (string.IsNullOrEmpty(proc) || !seen.Add(proc)) continue;
                            string decl = "";
                            try { decl = ((string)code.Lines(code.ProcBodyLine(proc, 0), 1)).Trim(); } catch { }
                            bool isPrivate = decl.StartsWith("Private", StringComparison.OrdinalIgnoreCase);
                            bool isSub = Regex.IsMatch(decl, @"^(Public\s+|Private\s+|Friend\s+)?(Static\s+)?Sub\s", RegexOptions.IgnoreCase);
                            bool noArgs = Regex.IsMatch(decl, @"\(\s*\)");
                            // Event handlers (Workbook_Open, Worksheet_Change, Button1_Click…) need Excel's event, not a direct run.
                            bool isEvent = type != 1 && proc.Contains("_");
                            bool runnable = isSub && noArgs && !isPrivate && !isEvent;
                            rows.Add(new ResultRow
                            {
                                Cells = new string[] { wb.Name, module, proc, isSub ? "Sub" : "Function", runnable ? "Yes" : isPrivate ? "Private" : !noArgs ? "Needs arguments" : isEvent ? "Event handler" : "No", decl },
                                Tag = (wb.Name, module, proc, runnable),
                                Strong = runnable,
                            });
                        }
                    }
                }
                catch (Exception ex) { Log.Error("Macro explorer " + wb.Name, ex); problems.Add(wb.Name); }
            }

            var runAction = new ResultAction
            {
                Label = "Run selected",
                Confirm = sel => sel.Count == 1 ? $"Run macro {((ValueTuple<string, string, string, bool>)sel[0].Tag).Item3}? Macros can change the workbook and cannot be undone." : "Select one macro to run.",
                Run = sel =>
                {
                    if (sel.Count != 1) return "Select one macro.";
                    var (book, module, proc, runnable) = ((string, string, string, bool))sel[0].Tag;
                    if (!runnable) return $"{proc} can't be run directly (private, needs arguments, or event code).";
                    App.Run($"'{book.Replace("'", "''")}'!{module}.{proc}");
                    return $"Ran {module}.{proc}.";
                },
            };
            var codeAction = new ResultAction
            {
                Label = "Show code",
                Run = sel =>
                {
                    if (sel.Count == 0) return "Select a macro.";
                    var (book, module, proc, _) = ((string, string, string, bool))sel[0].Tag;
                    dynamic comp = ((dynamic)App.Workbooks[book]).VBProject.VBComponents.Item(module);
                    dynamic code = comp.CodeModule;
                    int line = code.ProcBodyLine(proc, 0);
                    ((dynamic)App).VBE.MainWindow.Visible = true;
                    code.CodePane.Show();
                    code.CodePane.SetSelection(line, 1, line, 1);
                    return $"Opened {module}.{proc} in the VBA editor.";
                },
            };

            var untrusted = problems.Where(p => p.Contains("not trusted")).Select(p => p.Replace(" (VBA access not trusted)", "")).ToList();
            var locked = problems.Where(p => p.Contains("project is locked")).Select(p => p.Replace(" (project is locked)", "")).ToList();
            string warning = untrusted.Count == 0 ? null :
                $"Chexcel can't read the macros in {string.Join(", ", untrusted)}: Excel blocks add-ins from reading VBA code until you allow it.\n" +
                "Turn it on once: File → Options → Trust Center → Trust Center Settings… → Macro Settings → tick \"Trust access to the VBA project object model\" → OK. Then click Refresh.";
            if (locked.Count > 0)
                warning = (warning == null ? "" : warning + "\n") +
                    $"The VBA project in {string.Join(", ", locked)} is password-protected, so its macros are not listed. Unlock it in the VBA editor (Alt+F11, double-click the project, enter the password), then click Refresh.";
            if (untrusted.Count > 0 && rows.Count == 0 && App.Visible && App.Interactive)
                System.Windows.Forms.MessageBox.Show(new ExcelWindow(), warning, "Chexcel – macros can't be read",
                    System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);

            Show(new ResultSpec
            {
                Key = "macros",
                Warning = warning,
                Title = "Macro explorer",
                Subtitle = (rows.Count == 0 && untrusted.Count > 0
                    ? "No macros could be read."
                    : rows.Count == 0 ? $"No VBA procedures found in: {string.Join(", ", scanned)}. .xlsx workbooks cannot hold macros."
                    : $"{rows.Count:N0} procedures in {rows.Select(r => r.Cells[0] + r.Cells[1]).Distinct().Count()} modules.") +
                      (problems.Count > untrusted.Count + locked.Count ? " Not readable: " + string.Join(", ", problems.Where(p => !p.Contains("not trusted") && !p.Contains("project is locked"))) + "." : "") +
                      (rows.Count > 0 && noMacros.Count > 0 ? $" No macros in: {string.Join(", ", noMacros)}." : ""),
                Columns = new[] { "Workbook", "Module", "Procedure", "Kind", "Runnable", "Declaration" },
                Widths = new double[] { 170, 120, 180, 70, 120, 320 },
                Rows = rows,
                Actions = new List<ResultAction>
                {
                    new ResultAction { Label = "Refresh", NeedsSelection = false, Run = sel => { ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(MacroExplorer)); return "Refreshing…"; } },
                    codeAction,
                    runAction,
                },
                Hint = "Enter: run · type to filter",
                EnterAction = runAction,
            });
        }
    }
}
