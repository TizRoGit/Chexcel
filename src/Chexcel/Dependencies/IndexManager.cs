using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Dependencies
{
    /// <summary>
    /// Keeps the <see cref="DependencyIndex"/> in step with the open workbooks. Excel thread only.
    /// Edits mark sheets dirty (structural edits mark the whole workbook); dirty parts are rebuilt lazily
    /// the next time dependents are needed.
    /// </summary>
    internal static class IndexManager
    {
        private const int MaxChunkCells = 1_000_000;
        private const int MaxDynamicCellsPerSheet = 5000;
        private static readonly TimeSpan NamesRefreshInterval = TimeSpan.FromSeconds(3);

        private static readonly DependencyIndex _index = new DependencyIndex();
        private static readonly HashSet<string> _builtBooks = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private static readonly HashSet<string> _dirtyBooks = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private static readonly HashSet<(string Book, string Sheet)> _dirtySheets = new HashSet<(string, string)>();
        private static readonly Dictionary<string, string> _sheetSignature = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static readonly Dictionary<string, DateTime> _namesRead = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        /// <summary>Sheets whose OFFSET / INDIRECT / spill targets have been worked out since the sheet was last indexed.</summary>
        private static readonly HashSet<(string Book, string Sheet)> _dynamicDone = new HashSet<(string, string)>();
        private static Excel.Application _app; // strong reference keeps the event sink alive
        /// <summary>Time since the current index build started; the status bar shows progress only once it is slow.</summary>
        private static readonly Stopwatch _buildClock = new Stopwatch();
        private static bool _statusShown;
        private const int StatusAfterMs = 300;

        public static DependencyIndex Index => _index;
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Hook()
        {
            if (_app != null) return;
            _app = App;
            _app.SheetChange += OnSheetChange;
            _app.WorkbookNewSheet += (wb, sh) => _dirtyBooks.Add(wb.Name);
            // Saving changes nothing the index holds. Save As renames the workbook: the new name isn't indexed yet, so it
            // is built when needed, and the old name is dropped as closed.
        }

        private static void OnSheetChange(object sh, Excel.Range target)
        {
            try
            {
                if (!(sh is Excel.Worksheet ws)) return;
                string book = ((Excel.Workbook)ws.Parent).Name;
                if (!_builtBooks.Contains(book)) return;
                bool structural = target.Rows.Count >= A1Area.MaxRow || target.Columns.Count >= A1Area.MaxCol;
                if (structural) _dirtyBooks.Add(book);
                else _dirtySheets.Add((book, ws.Name));
            }
            catch
            {
                // Never let an event handler disturb Excel.
            }
        }

        /// <summary>
        /// Brings the index up to date for the active workbook (and open workbooks linking to it), with OFFSET / INDIRECT
        /// targets worked out.
        /// </summary>
        public static void EnsureFresh() => EnsureFresh(null, dynamic: true);

        /// <summary>
        /// Brings the index up to date for <paramref name="focusBook"/> (null: the active workbook) and the open workbooks
        /// that link to it: the only places its dependents can be. Other open workbooks are left alone.
        /// <paramref name="dynamic"/>: also work out where OFFSET / INDIRECT / spill references point now (slow on models
        /// that use many: Excel evaluates each one).
        /// </summary>
        public static void EnsureFresh(string focusBook, bool dynamic)
        {
            var open = new Dictionary<string, Excel.Workbook>(StringComparer.OrdinalIgnoreCase);
            foreach (Excel.Workbook wb in App.Workbooks) open[wb.Name] = wb;

            foreach (var gone in _builtBooks.Where(b => !open.ContainsKey(b)).ToList())
            {
                _index.RemoveBook(gone);
                _builtBooks.Remove(gone);
                _dynamicDone.RemoveWhere(d => string.Equals(d.Book, gone, StringComparison.OrdinalIgnoreCase));
            }

            if (focusBook == null) { try { focusBook = App.ActiveWorkbook?.Name; } catch { } }
            foreach (var kv in open)
            {
                var wb = kv.Value;
                string book = kv.Key;
                if (focusBook != null && !string.Equals(book, focusBook, StringComparison.OrdinalIgnoreCase) &&
                    !(open.TryGetValue(focusBook, out var focus) && LinksTo(wb, focus))) continue;
                string signature = SheetSignature(wb);
                bool rebuild = !_builtBooks.Contains(book) || _dirtyBooks.Contains(book) ||
                               !_sheetSignature.TryGetValue(book, out var oldSig) || oldSig != signature;
                if (rebuild)
                {
                    BuildBook(wb, signature);
                    continue;
                }

                var dirty = _dirtySheets.Where(d => string.Equals(d.Book, book, StringComparison.OrdinalIgnoreCase)).ToList();
                foreach (var d in dirty)
                {
                    _dirtySheets.Remove(d);
                    if (wb.Worksheets[d.Sheet] is Excel.Worksheet ws) BuildSheet(book, ws);
                }
                if (!_namesRead.TryGetValue(book, out var when) || DateTime.UtcNow - when > NamesRefreshInterval)
                {
                    _index.SetNames(book, ReadNames(wb));
                    _namesRead[book] = DateTime.UtcNow;
                }
            }

            if (dynamic) ResolveStaleDynamic(focusBook, open);
        }

        /// <summary>Whether a workbook's formulas link to another open workbook.</summary>
        private static bool LinksTo(Excel.Workbook wb, Excel.Workbook target)
        {
            try
            {
                if (!(wb.LinkSources(Excel.XlLink.xlExcelLinks) is Array links)) return false;
                string full = target.FullName, name = target.Name;
                foreach (var l in links)
                    if (l is string s && (string.Equals(s, full, StringComparison.OrdinalIgnoreCase) ||
                                          string.Equals(System.IO.Path.GetFileName(s), name, StringComparison.OrdinalIgnoreCase))) return true;
            }
            catch { }
            return false;
        }

        /// <summary>Works out OFFSET / INDIRECT targets on the indexed sheets not done since they were last indexed.</summary>
        private static void ResolveStaleDynamic(string focusBook, Dictionary<string, Excel.Workbook> open)
        {
            var sw = Stopwatch.StartNew();
            int sheets = 0;
            foreach (var book in _builtBooks.ToList())
            {
                if (!open.TryGetValue(book, out var wb)) continue;
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    if (_dynamicDone.Contains((book.ToUpperInvariant(), ws.Name.ToUpperInvariant()))) continue;
                    if (_index.DynamicCells(book, ws.Name).Any())
                    {
                        try { App.StatusBar = $"Chexcel: finding OFFSET / INDIRECT targets on {ws.Name}…"; _statusShown = true; } catch { }
                        try { ResolveDynamic(book, ws); sheets++; }
                        catch (Exception ex) { Log.Error("Resolving indirect references on " + ws.Name, ex); }
                    }
                    _dynamicDone.Add((book.ToUpperInvariant(), ws.Name.ToUpperInvariant()));
                }
            }
            if (_statusShown) { _statusShown = false; try { App.StatusBar = false; } catch { } }
            if (sheets > 0) Log.Info($"OFFSET / INDIRECT targets on {sheets} sheet(s): {sw.ElapsedMilliseconds} ms");
        }

        public static List<DependentHit> Dependents(NavTarget t, bool includeDynamic = true)
        {
            EnsureFresh(t.Workbook, dynamic: false); // Include indirect refreshes the targets itself (RefreshDynamic)
            if (!A1Area.TryParse(t.Address.Replace("$", ""), out var area)) return new List<DependentHit>();
            return _index.Dependents(t.Workbook, t.Sheet, area, int.MaxValue, includeDynamic);
        }

        /// <summary>
        /// Works out again where every OFFSET / INDIRECT / spill reference points now (they move as inputs change).
        /// For the explorer's Include indirect option. Excel thread.
        /// </summary>
        public static void RefreshDynamic()
        {
            EnsureFresh(null, dynamic: false); // targets are worked out below, all of them afresh
            var sw = Stopwatch.StartNew();
            foreach (Excel.Workbook wb in App.Workbooks)
            {
                string book = wb.Name;
                if (!_builtBooks.Contains(book)) continue;
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    try { ResolveDynamic(book, ws); _dynamicDone.Add((book.ToUpperInvariant(), ws.Name.ToUpperInvariant())); }
                    catch (Exception ex) { Log.Error("Refreshing indirect references on " + ws.Name, ex); }
                }
            }
            Log.Info($"Indirect references refreshed in {sw.ElapsedMilliseconds} ms");
        }

        // ===================== building =====================

        private static string SheetSignature(Excel.Workbook wb)
        {
            var names = new List<string>();
            foreach (Excel.Worksheet ws in wb.Worksheets) names.Add(ws.Name);
            return string.Join("\u0001", names);
        }

        private static void BuildBook(Excel.Workbook wb, string signature)
        {
            string book = wb.Name;
            var sw = Stopwatch.StartNew();
            _buildClock.Restart();
            _index.RemoveBook(book);
            var sheets = new List<Excel.Worksheet>();
            foreach (Excel.Worksheet ws in wb.Worksheets) sheets.Add(ws);
            _index.SetSheetOrder(book, sheets.Select(s => s.Name));
            _index.SetTables(book, ReadTables(book, sheets));
            _index.SetNames(book, ReadNames(wb));
            _namesRead[book] = DateTime.UtcNow;
            foreach (var ws in sheets) BuildSheet(book, ws);

            _builtBooks.Add(book);
            _dirtyBooks.Remove(book);
            _dirtySheets.RemoveWhere(d => string.Equals(d.Book, book, StringComparison.OrdinalIgnoreCase));
            _sheetSignature[book] = signature;
            int formulas = sheets.Sum(s => _index.Groups(book, s.Name).Sum(g => g.Cells));
            int groups = sheets.Sum(s => _index.Groups(book, s.Name).Count());
            Log.Info($"Indexed {book}: {formulas:N0} formulas in {groups:N0} groups, {sheets.Count} sheets, {sw.ElapsedMilliseconds} ms");
            _buildClock.Reset();
            if (_statusShown) { _statusShown = false; try { App.StatusBar = false; } catch { } }
        }

        private static void BuildSheet(string book, Excel.Worksheet ws)
        {
            var sw = Stopwatch.StartNew();
            string sheet = ws.Name;
            // Setting the status bar costs a redraw: only during a book build that is already taking a while.
            if (_buildClock.IsRunning && _buildClock.ElapsedMilliseconds > StatusAfterMs)
            {
                try { App.StatusBar = $"Chexcel: indexing {sheet}…"; _statusShown = true; } catch { }
            }

            var ur = FormulaBounds(ws);
            if (ur == null)
            {
                _index.BuildSheet(book, sheet, new List<(int, int, object[,])>(), (r, c) => null);
                _index.ClearDynamic(book, sheet);
                _dynamicDone.Remove((book.ToUpperInvariant(), sheet.ToUpperInvariant()));
                return;
            }
            int row0 = ur.Row, col0 = ur.Column, rows = ur.Rows.Count, cols = ur.Columns.Count;
            int rowsPerChunk = Math.Max(1, MaxChunkCells / Math.Max(1, cols));
            var chunks = new List<(int, int, object[,])>();
            for (int r = row0; r < row0 + rows; r += rowsPerChunk)
            {
                int r2 = Math.Min(row0 + rows - 1, r + rowsPerChunk - 1);
                var rng = ws.Range[ws.Cells[r, col0], ws.Cells[r2, col0 + cols - 1]];
                var has = rng.HasFormula;
                if (has is bool b && !b) continue; // no formulas in this block
                chunks.Add((r, col0, ReadR1C1(rng)));
            }

            long read = sw.ElapsedMilliseconds;
            _index.BuildSheet(book, sheet, chunks, (r, c) => ExplorerEngine.GetFormula2((Excel.Range)ws.Cells[r, c]));
            // OFFSET / INDIRECT targets are worked out later, only when something needs them (see EnsureFresh).
            _index.ClearDynamic(book, sheet);
            _dynamicDone.Remove((book.ToUpperInvariant(), sheet.ToUpperInvariant()));
            if (sw.ElapsedMilliseconds > 200)
                Log.Info($"  {sheet}: {_index.Groups(book, sheet).Sum(g => g.Cells):N0} formulas, {sw.ElapsedMilliseconds} ms (read {read})");
        }

        /// <summary>
        /// The part of the sheet that holds formulas: from the first to the last row and column with one. The used
        /// range can be far bigger (a stray value or format in a far corner makes it the whole sheet, 17 billion cells).
        /// Null when the sheet has no formulas.
        /// </summary>
        internal static Excel.Range FormulaBounds(Excel.Worksheet ws)
        {
            var ur = ws.UsedRange;
            try
            {
                if (ur.Rows.Count * (long)ur.Columns.Count < 200_000) return ur;
                Excel.Range Find(Excel.XlSearchOrder order, Excel.XlSearchDirection dir) =>
                    ur.Find("=", ur.Cells[dir == Excel.XlSearchDirection.xlNext ? ur.Cells.CountLarge : 1], Excel.XlFindLookIn.xlFormulas,
                            Excel.XlLookAt.xlPart, order, dir, false, Type.Missing, Type.Missing);
                var first = Find(Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext);
                if (first == null) return null;
                int r1 = first.Row;
                int c1 = Find(Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlNext).Column;
                int r2 = Find(Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious).Row;
                int c2 = Find(Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious).Column;
                return ws.Range[ws.Cells[r1, c1], ws.Cells[r2, c2]];
            }
            catch (Exception ex)
            {
                Log.Info($"  {ws.Name}: formula bounds not found ({ex.Message}); using the used range");
                return ur;
            }
        }

        private static object[,] ReadR1C1(Excel.Range rng)
        {
            if (TryReadR1C1(rng, out var v)) return v;
            // Excel refuses the whole block when one formula is too long to write in R1C1 (over 8,192 characters, e.g.
            // a long A1 formula far from the cells it uses). Read row by row, then cell by cell; a cell that still
            // can't be read gets a key of its own, so it is indexed alone from its A1 formula.
            int rows = rng.Rows.Count, cols = rng.Columns.Count;
            var all = (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
            for (int r = 1; r <= rows; r++)
            {
                var line = (Excel.Range)rng.Rows[r];
                if (TryReadR1C1(line, out var lv))
                {
                    for (int c = 1; c <= cols; c++) all[r, c] = lv[1, c];
                    continue;
                }
                for (int c = 1; c <= cols; c++)
                {
                    var cell = (Excel.Range)rng.Cells[r, c];
                    if (TryReadR1C1(cell, out var cv)) all[r, c] = cv[1, 1];
                    else
                    {
                        bool formula = false;
                        try { formula = cell.HasFormula is bool hf && hf; } catch { }
                        if (formula) all[r, c] = "=\u0001" + cell.Row + "," + cell.Column; // a group of one
                    }
                }
            }
            return all;
        }

        private static bool TryReadR1C1(Excel.Range rng, out object[,] result)
        {
            result = null;
            object v;
            try { v = rng.GetType().InvokeMember("Formula2R1C1", BindingFlags.GetProperty, null, rng, null); }
            catch
            {
                try { v = rng.FormulaR1C1; } catch { return false; }
            }
            if (v is object[,] a) { result = a; return true; }
            var one = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
            one[1, 1] = v;
            result = one;
            return true;
        }

        /// <summary>Evaluates OFFSET/INDIRECT/spill references in their current state and records the targets.</summary>
        private static void ResolveDynamic(string book, Excel.Worksheet ws)
        {
            string sheet = ws.Name;
            _index.ClearDynamic(book, sheet);
            int n = 0;
            foreach (var (row, col) in _index.DynamicCells(book, sheet))
            {
                if (++n > MaxDynamicCellsPerSheet)
                {
                    Log.Info($"  {sheet}: more than {MaxDynamicCellsPerSheet} dynamic-reference cells; the rest are not resolved");
                    break;
                }
                try
                {
                    var cell = (Excel.Range)ws.Cells[row, col];
                    var formula = ExplorerEngine.GetFormula2(cell);
                    var parse = Parser.Parse(formula);
                    foreach (var node in parse.Root.Descendants())
                    {
                        bool dynamic = (node is FunctionNode fn && (fn.Name == "OFFSET" || fn.Name == "INDIRECT")) || (node is RefNode r && r.Spill);
                        if (!dynamic) continue;
                        object result;
                        string text = node.TextIn(formula);
                        if (!EvalGuard.Allowed(text)) continue; // DDE, file paths, network functions: see EvalGuard
                        try
                        {
                            // Worksheet.Evaluate can't do INDIRECT: put in the reference it points to now.
                            if (IndirectRewrite.Uses(node))
                            {
                                var home = new CellContext { Workbook = book, Sheet = sheet, Address = cell.Address[false, false] };
                                text = IndirectRewrite.Rewrite(node, formula, (refText, a1) => ExplorerEngine.ResolveIndirect(ws, home, refText, a1));
                            }
                            result = ws.Evaluate(text);
                        }
                        catch { continue; }
                        if (!(result is Excel.Range target)) continue;
                        foreach (Excel.Range area in target.Areas)
                        {
                            var tws = (Excel.Worksheet)area.Worksheet;
                            _index.AddDynamicEdge(new DynamicEdge
                            {
                                Book = book, Sheet = sheet, Row = row, Col = col,
                                TBook = ((Excel.Workbook)tws.Parent).Name, TSheet = tws.Name,
                                Area = A1Area.FromRange(area.Row, area.Column, area.Row + area.Rows.Count - 1, area.Column + area.Columns.Count - 1),
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    Log.Error($"Dynamic resolve failed at {sheet}!R{row}C{col}", ex);
                }
            }
        }

        /// <summary>
        /// A name's formula in A1 style as seen from cell A1. Name.RefersTo gives relative references as seen from
        /// whichever cell happens to be active; from A1 they read as offsets (see DependencyIndex.RelativeNameTemplates).
        /// </summary>
        private static string RefersToFromA1(Excel.Workbook wb, Excel.Name n)
        {
            string a1 = n.RefersTo as string;
            try
            {
                var origin = ((Excel.Worksheet)wb.Worksheets[1]).Range["A1"];
                if (n.RefersToR1C1 is string rc &&
                    wb.Application.ConvertFormula(rc, Excel.XlReferenceStyle.xlR1C1, Excel.XlReferenceStyle.xlA1, Type.Missing, origin) is string fromA1)
                    return fromA1;
            }
            catch { /* too long to convert (255 characters) or not a formula */ }
            return a1;
        }

        private static List<NameDef> ReadNames(Excel.Workbook wb)
        {
            var list = new List<NameDef>();
            foreach (Excel.Name n in wb.Names)
            {
                try
                {
                    string full = n.Name;
                    if (full.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) continue;
                    string scope = null, bare = full;
                    if (n.Parent is Excel.Worksheet pws)
                    {
                        scope = pws.Name;
                        int bang = full.LastIndexOf('!');
                        if (bang >= 0) bare = full.Substring(bang + 1);
                    }
                    var def = new NameDef { Name = bare, Scope = scope, RefersTo = RefersToFromA1(wb, n) };
                    var rt = def.RefersTo ?? "";
                    if (rt.IndexOf("OFFSET(", StringComparison.OrdinalIgnoreCase) >= 0 || rt.IndexOf("INDIRECT(", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        try
                        {
                            var rr = n.RefersToRange;
                            def.Current = new List<(string, A1Area)>();
                            foreach (Excel.Range area in rr.Areas)
                                def.Current.Add((((Excel.Worksheet)area.Worksheet).Name,
                                    A1Area.FromRange(area.Row, area.Column, area.Row + area.Rows.Count - 1, area.Column + area.Columns.Count - 1)));
                        }
                        catch { /* not currently a range */ }
                    }
                    list.Add(def);
                }
                catch { /* skip broken names */ }
            }
            return list;
        }

        private static List<TableDef> ReadTables(string book, List<Excel.Worksheet> sheets)
        {
            var list = new List<TableDef>();
            foreach (var ws in sheets)
            {
                try
                {
                    foreach (Excel.ListObject lo in ws.ListObjects)
                    {
                        var t = new TableDef { Book = book, Sheet = ws.Name, Name = lo.Name, FirstCol = lo.Range.Column };
                        t.HeaderRow = lo.ShowHeaders ? lo.HeaderRowRange.Row : 0;
                        var body = lo.DataBodyRange;
                        if (body != null) { t.FirstRow = body.Row; t.LastRow = body.Row + body.Rows.Count - 1; }
                        else { t.FirstRow = (t.HeaderRow > 0 ? t.HeaderRow : lo.Range.Row) + 1; t.LastRow = t.FirstRow - 1; }
                        t.TotalsRow = lo.ShowTotals ? lo.TotalsRowRange.Row : 0;
                        foreach (Excel.ListColumn c in lo.ListColumns) t.Columns.Add(c.Name);
                        list.Add(t);
                    }
                }
                catch (Exception ex) { Log.Error("Reading tables on " + ws.Name, ex); }
            }
            return list;
        }
    }
}
