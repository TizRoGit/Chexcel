using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Audit
{
    /// <summary>
    /// Trace Error: from a cell showing #N/A, #DIV/0!, #REF!… follows the precedents that carry an error back to
    /// the cell(s) where it starts, and names the part of that formula that produces it. Excel thread.
    /// </summary>
    internal static class ErrorTracer
    {
        private const int MaxCells = 400;          // cells visited in one trace
        private const int MaxPerRange = 6;         // error cells followed inside one referenced range
        private const long MaxScan = 2_000_000;    // cells read from one referenced range
        private static readonly Regex ContextFunctions = new Regex(@"\b(ROW|COLUMN)\s*\(\s*\)|\[@|\bCELL\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>One error cell in the trace.</summary>
        private sealed class Step
        {
            public NavTarget Target;
            public string Label;          // Sheet!A1 (or [Book]Sheet!A1)
            public string Error;
            public string Formula;        // null for a constant
            public int Depth;
            public Step From;
            public bool IsSource;
            public string Cause;          // for sources: why the error starts here
            public string Extra;          // e.g. "+12 more error cells in Data!B2:B90"
        }

        public static void Run()
        {
            var start = App.ActiveCell;
            if (start == null) return;
            if (!IsError((object)start.Value2, out string _))
            {
                // Not an error: look for the first error in the selection, then on the sheet.
                var found = FirstErrorIn(App.Selection as Excel.Range) ?? FirstErrorIn(Infrastructure.Used.Content(((Excel.Worksheet)start.Worksheet)));
                if (found == null)
                {
                    App.StatusBar = "Chexcel: no error values on this sheet. Select a cell showing #N/A, #DIV/0!, #REF!… and run Trace Error.";
                    return;
                }
                start = found;
            }

            App.StatusBar = "Chexcel: tracing error…";
            var rootBook = ((Excel.Workbook)((Excel.Worksheet)start.Worksheet).Parent).Name;
            var rootSheet = ((Excel.Worksheet)start.Worksheet).Name;
            var steps = new List<Step>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var queue = new Queue<(Excel.Range Cell, Step From, int Depth)>();
            queue.Enqueue((start, null, 0));
            seen.Add(Key(start));
            bool truncated = false;

            while (queue.Count > 0)
            {
                var (cell, from, depth) = queue.Dequeue();
                if (steps.Count >= MaxCells) { truncated = true; break; }
                IsError((object)cell.Value2, out string err);
                var step = new Step
                {
                    Target = TargetOf(cell),
                    Error = err,
                    Formula = FormulaOf(cell),
                    Depth = depth,
                    From = from,
                };
                step.Label = step.Target.Display(rootBook, rootSheet);
                steps.Add(step);

                if (step.Formula == null)
                {
                    step.IsSource = true;
                    step.Cause = "Typed-in error value (a constant, not a formula).";
                    continue;
                }

                var parse = Parser.Parse(step.Formula);
                var ws = (Excel.Worksheet)cell.Worksheet;
                var feeding = new List<Excel.Range>();
                string nameError = null;
                if (parse.Root != null)
                    foreach (var r in ErrorPrecedents(parse.Root, step.Formula, ws, step, ref nameError))
                    {
                        string k = Key(r);
                        if (seen.Add(k)) { queue.Enqueue((r, step, depth + 1)); feeding.Add(r); }
                        else feeding.Add(r); // already traced through another path
                    }

                if (feeding.Count == 0)
                {
                    step.IsSource = true;
                    step.Cause = nameError ?? Explain(err, parse, step.Formula, ws);
                }
            }

            App.StatusBar = false;
            Show(steps, truncated, rootBook);
        }

        // ---------------------------------------------------------------- precedents

        /// <summary>
        /// Cells that actually carry the error into this formula. Walks the formula from the top and only goes into
        /// parts that evaluate to an error, so an error in an unused IF branch or in the first argument of IFERROR
        /// (which IFERROR absorbs) is not followed. Parts Excel cannot evaluate on their own are followed to be safe.
        /// </summary>
        private static IEnumerable<Excel.Range> ErrorPrecedents(Node root, string formula, Excel.Worksheet ws, Step step, ref string nameError)
        { Deep.Check();
            var result = new List<Excel.Range>();
            var stack = new Stack<Node>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                var n = stack.Pop();
                if (n is ErrorRefNode)
                {
                    nameError = "The formula contains a #REF! reference: a row, column or sheet it pointed to was deleted.";
                    continue;
                }
                bool isRef = n is RefNode || n is NameNode || n is StructuredRefNode || (n is BinaryNode b && b.Op == ":");
                if (isRef)
                {
                    var v = Evaluate(ws, n.TextIn(formula));
                    if (v is Excel.Range rng)
                    {
                        var cells = ErrorCells(rng, out int more);
                        result.AddRange(cells);
                        if (more > 0) step.Extra = $"+{more:N0} more error cells in {TargetOf(rng).Display(null, null)}";
                    }
                    else if (n is NameNode nn && IsError(v, out string e2))
                        nameError = $"The name {nn.Name} evaluates to {e2}" + (e2 == "#NAME?" ? " (it is not defined)." : ".");
                    continue;
                }
                if (n is FunctionNode fn && (fn.Name == "INDIRECT" || fn.Name == "OFFSET" || fn.Name == "INDEX" || fn.Name == "XLOOKUP"))
                {
                    // A reference-returning lookup that lands on an error cell: that cell is the precedent.
                    if (Evaluate(ws, n.TextIn(formula)) is Excel.Range landed && IsError(landed, out _)) result.Add(landed);
                }
                foreach (var ch in CarryingChildren(n, formula, ws)) stack.Push(ch);
            }
            return result;
        }

        /// <summary>The children of a node that can be carrying the error.</summary>
        private static IEnumerable<Node> CarryingChildren(Node n, string formula, Excel.Worksheet ws)
        {
            var kids = n.Children.Where(c => c != null).ToList();
            if (n is FunctionNode fn)
            {
                string name = fn.Name;
                if ((name == "IFERROR" || name == "IFNA") && fn.Args.Count == 2) kids = new List<Node> { fn.Args[1] };
                else if (name == "IF" && fn.Args.Count >= 2)
                {
                    // Only the test and the branch in use.
                    var test = Evaluate(ws, fn.Args[0].TextIn(formula));
                    if (IsError(test, out _)) kids = new List<Node> { fn.Args[0] };
                    else if (test is bool t) kids = new List<Node> { t ? fn.Args[1] : (fn.Args.Count > 2 ? fn.Args[2] : null) };
                    else if (test is double d) kids = new List<Node> { d != 0 ? fn.Args[1] : (fn.Args.Count > 2 ? fn.Args[2] : null) };
                    kids.RemoveAll(k => k == null);
                }
                else if (name == "CHOOSE" && fn.Args.Count >= 2 && Evaluate(ws, fn.Args[0].TextIn(formula)) is double idx &&
                         (int)idx >= 1 && (int)idx < fn.Args.Count)
                    kids = new List<Node> { fn.Args[(int)idx] };
            }
            foreach (var k in kids)
            {
                if (k is MissingNode) continue;
                // References are checked cell by cell by the caller; other parts only if they evaluate to an error.
                bool reference = k is RefNode || k is NameNode || k is StructuredRefNode || k is ErrorRefNode || (k is BinaryNode kb && kb.Op == ":");
                if (reference) { yield return k; continue; }
                var v = Evaluate(ws, k.TextIn(formula));
                if (v == null || v is Excel.Range || IsError(v, out _) || v is object[,]) yield return k;
            }
        }

        /// <summary>The error cells inside a range (reading order, a handful), limited to the used part of its sheet.</summary>
        private static List<Excel.Range> ErrorCells(Excel.Range rng, out int more)
        {
            more = 0;
            var list = new List<Excel.Range>();
            try
            {
                var ws = (Excel.Worksheet)rng.Worksheet;
                foreach (Excel.Range area in rng.Areas)
                {
                    Excel.Range part = area;
                    if ((long)area.Rows.Count * area.Columns.Count > 1)
                    {
                        part = App.Intersect(area, Infrastructure.Used.Content(ws));
                        if (part == null) continue;
                    }
                    if ((long)part.Rows.Count * part.Columns.Count > MaxScan) continue;
                    object v = part.Value2;
                    if (!(v is object[,] arr))
                    {
                        if (IsError(v, out _)) list.Add(part);
                        continue;
                    }
                    int r0 = arr.GetLowerBound(0), c0 = arr.GetLowerBound(1);
                    for (int r = r0; r <= arr.GetUpperBound(0); r++)
                        for (int c = c0; c <= arr.GetUpperBound(1); c++)
                            if (arr[r, c] is int)
                            {
                                if (list.Count < MaxPerRange) list.Add((Excel.Range)part.Cells[r - r0 + 1, c - c0 + 1]);
                                else more++;
                            }
                }
            }
            catch (Exception ex) { Log.Error("Trace error: scan", ex); }
            return list;
        }

        // ---------------------------------------------------------------- explanation

        /// <summary>Why the error starts in this formula: the innermost part that evaluates to the error, and a plain-English reason.</summary>
        private static string Explain(string err, ParseResult parse, string formula, Excel.Worksheet ws)
        {
            string culprit = null;
            if (parse.Root != null)
            {
                // Post-order: the first (innermost) function / operator that evaluates to an error.
                foreach (var n in PostOrder(parse.Root))
                {
                    if (!(n is FunctionNode || (n is BinaryNode b && b.Op != ":") || n is UnaryNode)) continue;
                    if (n == parse.Root && !(n is FunctionNode)) continue;
                    var text = n.TextIn(formula);
                    if (IsError(Evaluate(ws, text), out _)) { culprit = text; break; }
                }
            }
            string fnName = null;
            if (culprit != null)
            {
                var m = Regex.Match(culprit, @"^(?:_xlfn\.|_xlws\.)?([A-Z][A-Z0-9.]*)\(", RegexOptions.IgnoreCase);
                if (m.Success) fnName = m.Groups[1].Value.ToUpperInvariant();
            }
            string reason = Reason(err, fnName, culprit);
            if (culprit != null && culprit.Length > 90) culprit = culprit.Substring(0, 87) + "…";
            return culprit != null && culprit != formula.TrimStart('=') ? $"{reason} Starts at: {culprit}" : reason;
        }

        private static string Reason(string err, string fn, string culprit)
        {
            switch (err)
            {
                case "#N/A":
                    if (fn != null && (fn.Contains("LOOKUP") || fn == "MATCH" || fn == "XMATCH"))
                        return $"{fn} found no match for the value it looked up (check spelling, spaces, numbers stored as text, or the lookup range).";
                    return "A value is not available: usually a lookup with no match, or NA() on purpose.";
                case "#DIV/0!":
                    return "Division by zero or by an empty cell.";
                case "#VALUE!":
                    return "Wrong type of value: text where a number is expected, or arrays of different sizes.";
                case "#REF!":
                    return fn == "INDEX" || fn == "OFFSET" || fn == "INDIRECT"
                        ? $"{fn} points outside the sheet or its range (row / column number too big, or bad address text)."
                        : "The formula refers to a cell that is not valid (deleted rows, columns or sheets).";
                case "#NAME?":
                    return "Excel does not recognise a name or function in this formula (typo, missing add-in, or a deleted name).";
                case "#NUM!":
                    return "Invalid number: e.g. square root or log of a negative, IRR / RATE that cannot converge, or a result too large.";
                case "#NULL!":
                    return "Two ranges with a space between them do not intersect (use a comma or colon instead).";
                case "#SPILL!":
                    return "A dynamic array cannot spill because cells in its way are not empty.";
                case "#CALC!":
                    return "Excel's calculation engine cannot compute this array (e.g. an empty FILTER result).";
                default:
                    return $"This formula produces {err} from inputs that have no error.";
            }
        }

        private static IEnumerable<Node> PostOrder(Node root)
        {
            foreach (var c in root.Children)
                if (c != null)
                    foreach (var d in PostOrder(c)) yield return d;
            yield return root;
        }

        // ---------------------------------------------------------------- results

        private static void Show(List<Step> steps, bool truncated, string rootBook)
        {
            var first = steps[0];
            var sources = steps.Where(s => s.IsSource).ToList();
            // The original error: the nearest source with the same error the selected cell shows (breadth-first, so
            // the nearest is found first and its From links are a shortest path back to the selected cell).
            var origin = sources.FirstOrDefault(s => s.Error == first.Error) ?? sources.FirstOrDefault();

            var rows = new List<ResultRow>();
            string subtitle;
            if (origin == null)
            {
                subtitle = $"{first.Label} shows {first.Error}, but no cell it depends on could be identified as the start.";
                rows.Add(Row(first, "Selected", "", true));
            }
            else if (origin == first)
            {
                subtitle = $"{first.Label} shows {first.Error} and it starts there. {origin.Cause}";
                rows.Add(Row(first, "Origin", origin.Cause, true));
            }
            else
            {
                // Path from the origin forward to the selected cell.
                var path = new List<Step>();
                for (var s = origin; s != null; s = s.From) path.Add(s);
                int hops = path.Count - 1;
                subtitle = $"{first.Label} shows {first.Error}. It starts in {origin.Label}, {hops} step{(hops == 1 ? "" : "s")} back: {origin.Cause}";
                for (int i = 0; i < path.Count; i++)
                {
                    var s = path[i];
                    string role = i == 0 ? "Origin" : i == path.Count - 1 ? "Selected cell" : $"Step {i}";
                    string why = i == 0 ? s.Cause : "Gets " + s.Error + " from " + path[i - 1].Label + (s.Extra != null ? " (" + s.Extra + ")" : "");
                    rows.Add(Row(s, role, why, i == 0 || i == path.Count - 1));
                }
                var others = sources.Where(x => x != origin).ToList();
                if (others.Count > 0)
                    subtitle += $" The error also starts in {others.Count} other cell{(others.Count == 1 ? "" : "s")}: " +
                                string.Join(", ", others.Take(4).Select(x => x.Label)) + (others.Count > 4 ? "…" : "") + " (listed at the end).";
                foreach (var o in others.Take(20))
                    rows.Add(Row(o, "Other origin", o.Cause, false));
            }
            if (truncated) subtitle += $" Stopped after {MaxCells} cells.";
            Log.Info($"Trace error {first.Label}: {steps.Count} cells searched, {sources.Count} origins");

            var owner = new IntPtr(App.Hwnd);
            var spec = new ResultSpec
            {
                Key = "traceerror",
                Title = "Trace error",
                Subtitle = subtitle,
                Columns = new[] { "Step", "Cell", "Error", "Why", "Formula" },
                Widths = new double[] { 95, 160, 70, 380, 340 },
                Rows = rows,
                FollowSelection = true,
                Hint = "↑↓ / F8: move · Enter: go to",
            };
            UiThread.Post(() => ResultsWindow.Show(owner, spec));

            // Put the cursor on the origin straight away.
            if (origin != null) Navigator.Jump(Navigator.Current(), origin.Target);
        }

        private static ResultRow Row(Step s, string role, string why, bool strong) => new ResultRow
        {
            Cells = new[] { role, s.Label, s.Error, why, s.Formula ?? "(constant)" },
            Target = s.Target,
            Strong = strong,
        };

        // ---------------------------------------------------------------- helpers

        private static Excel.Range FirstErrorIn(Excel.Range r)
        {
            if (r == null) return null;
            try
            {
                if ((long)r.Rows.Count * r.Columns.Count > MaxScan) return null;
                var cells = ErrorCells(r, out _);
                return cells.FirstOrDefault();
            }
            catch { return null; }
        }

        private static object Evaluate(Excel.Worksheet ws, string text)
        {
            if (string.IsNullOrEmpty(text) || text.Length > 255 || ContextFunctions.IsMatch(text) || !Formula.EvalGuard.Allowed(text)) return null;
            try { return ws.Evaluate(text); } catch { return null; }
        }

        internal static bool IsError(object v, out string text)
        {
            text = null;
            if (v is Excel.Range r)
            {
                try
                {
                    if ((long)r.Rows.Count * r.Columns.Count != 1) return false;
                    v = r.Value2;
                }
                catch { return false; }
            }
            if (v is int code) { text = ValueFormatter.ErrorText(code); return true; }
            return false;
        }

        private static string FormulaOf(Excel.Range cell)
        {
            try
            {
                if (!(bool)cell.HasFormula) return null;
                try { return (string)((dynamic)cell).Formula2; } catch { return (string)cell.Formula; }
            }
            catch { return null; }
        }

        private static NavTarget TargetOf(Excel.Range r)
        {
            var ws = (Excel.Worksheet)r.Worksheet;
            return new NavTarget { Workbook = ((Excel.Workbook)ws.Parent).Name, Sheet = ws.Name, Address = r.Address[false, false] };
        }

        private static string Key(Excel.Range r)
        {
            var t = TargetOf(r);
            return t.ToString();
        }
    }
}
