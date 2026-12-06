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
                var ur = ws.UsedRange;
                int r0 = ur.Row, c0 = ur.Column, nr = ur.Rows.Count, nc = ur.Columns.Count;
                if ((long)nr * nc > 5_000_000) { Log.Info($"Skipping {ws.Name}: used range too large"); continue; }
                var bounds = A1Area.FromRange(r0, c0, r0 + nr - 1, c0 + nc - 1);
                var mask = IndexManager.Index.ReferencedCells(book, ws.Name, bounds);
                var values = Editing.CellSnapshot.As2D(ur.Value2);
                var formulas = Editing.CellSnapshot.As2D(Editing.CellSnapshot.GetFormula2(ur));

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
                        var area = A1Area.FromRange(row, colStart, row, colEnd);
                        string sample = Explorer.ValueFormatter.Format(values[i, j]);
                        cells += k - j + 1;
                        rows.Add(new ResultRow
                        {
                            Cells = new string[] { ws.Name, area.ToAddress(), RowLabel(values, i, j), (k - j + 1).ToString("N0"), sample,
                                            inputs ? "" : formulas[i, j] as string },
                            Target = new NavTarget { Workbook = book, Sheet = ws.Name, Address = area.ToAddress() },
                        });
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

        /// <summary>Nearest text to the left in the same row (skipping unit cells like "£'000").</summary>
        internal static string RowLabel(object[,] values, int i, int j)
        {
            string fallback = null;
            for (int c = j - 1; c >= 1 && c >= j - 30; c--)
            {
                if (!(values[i, c] is string s) || s.Trim().Length == 0) continue;
                if (!LooksLikeUnit(s.Trim())) return s.Trim();
                if (fallback == null) fallback = s.Trim();
            }
            return fallback ?? "";
        }

        private static readonly Regex UnitPattern = new Regex(
            @"^([£$€¥]|#|%|x|'?000|m|k|bn|flag|date|days?|months?|years?|fy|mw|mwh|ratio|factor|check|n/?a)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static bool LooksLikeUnit(string s) => s.Length <= 3 || s.Contains("'000") || (UnitPattern.IsMatch(s) && s.Length <= 12);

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
                var labels = Editing.CellSnapshot.As2D(ws.Range[ws.Cells[r, Math.Max(1, c - 30)], ws.Cells[r, c]].Value2);
                rows.Add(new ResultRow
                {
                    Cells = new string[] { (i + 1).ToString(), Label((b, s, r, c)), RowLabel(labels, 1, labels.GetLength(1)),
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
