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

namespace Chexcel.Editing
{
    /// <summary>
    /// Prune (keep only the branches in use) and Simplify (lookups → cells, references → values, names → cells)
    /// for formulas in Excel. Excel thread, except where noted.
    /// </summary>
    internal static class FormulaTools
    {
        private const int MaxEvalLength = 255;
        private const int MaxCells = 20000;
        private static readonly Regex ContextFunctions = new Regex(@"\b(ROW|COLUMN)\s*\(\s*\)|\[@|\bCELL\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>A formula cell and the callbacks the simplifier needs, bound to that cell's sheet.</summary>
        internal sealed class CellFormula
        {
            public Excel.Range Cell;
            public Excel.Worksheet Sheet;
            public string Formula;
            public string Label;
            private HashSet<string> _locals;

            public static CellFormula For(Excel.Range cell)
            {
                if (cell == null || !(cell.HasFormula is bool hf && hf)) return null;
                var ws = (Excel.Worksheet)cell.Worksheet;
                var f = new CellFormula { Cell = cell, Sheet = ws, Formula = ExplorerEngine.GetFormula2(cell) };
                f.Label = ws.Name + "!" + cell.Address[false, false];
                var parse = Parser.Parse(f.Formula);
                // LET / LAMBDA variables cannot be evaluated outside their formula.
                f._locals = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (parse.Ok)
                    foreach (var fn in parse.Root.Descendants().OfType<FunctionNode>())
                    {
                        if (fn.Name == "LET")
                            for (int i = 0; i + 1 < fn.Args.Count; i += 2)
                                if (fn.Args[i] is NameNode nm) f._locals.Add(nm.Name);
                        if (fn.Name == "LAMBDA")
                            for (int i = 0; i + 1 < fn.Args.Count; i++)
                                if (fn.Args[i] is NameNode nm) f._locals.Add(nm.Name);
                    }
                return f;
            }

            public string Transform(SimplifyOptions options, out int changes) =>
                Simplifier.Simplify(Formula, options, Evaluate, Reference, out changes);

            /// <summary>Current value of a sub-expression (double, bool, string, "#N/A"…), a Range, or null.</summary>
            public object EvaluateRaw(string text)
            {
                if (text.Length == 0 || text.Length > MaxEvalLength || ContextFunctions.IsMatch(text) || !Chexcel.Formula.EvalGuard.Allowed(text)) return null;
                try { return Sheet.Evaluate(text); }
                catch { return null; }
            }

            private bool UsesLocals(Node n) =>
                _locals.Count > 0 && n.Descendants().OfType<NameNode>().Any(x => _locals.Contains(x.Name)) ||
                n is NameNode self && _locals.Contains(self.Name);

            private object Evaluate(Node n)
            {
                if (UsesLocals(n)) return null;
                return Scalar(EvaluateRaw(n.TextIn(Formula)));
            }

            /// <summary>The cells a lookup or name points at, written for this formula's sheet.</summary>
            private string Reference(Node n)
            {
                if (UsesLocals(n)) return null;
                string text = n.TextIn(Formula);
                if (n is FunctionNode fn) text = AsReferenceFormula(fn) ?? text;
                if (!(EvaluateRaw(text) is Excel.Range r)) return null;
                try
                {
                    if (r.Areas.Count != 1) return null;
                    var ws = (Excel.Worksheet)r.Worksheet;
                    string prefix = SheetRef.Prefix(((Excel.Workbook)ws.Parent).Name, ws.Name,
                                                              ((Excel.Workbook)Sheet.Parent).Name, Sheet.Name);
                    return prefix + r.Address[false, false];
                }
                catch { return null; }
            }

            /// <summary>VLOOKUP / HLOOKUP return values; the same lookup as INDEX/MATCH returns the cell.</summary>
            private string AsReferenceFormula(FunctionNode fn)
            {
                if ((fn.Name != "VLOOKUP" && fn.Name != "HLOOKUP") || fn.Args.Count < 3) return null;
                string key = fn.Args[0].TextIn(Formula), table = fn.Args[1].TextIn(Formula), index = fn.Args[2].TextIn(Formula);
                string match = "1";
                if (fn.Args.Count >= 4 && !(fn.Args[3] is MissingNode))
                {
                    var exact = Scalar(EvaluateRaw(fn.Args[3].TextIn(Formula)));
                    match = exact is bool b && !b || exact is double d && d == 0 ? "0" : "1";
                }
                return fn.Name == "VLOOKUP"
                    ? $"INDEX({table},MATCH({key},INDEX({table},0,1),{match}),{index})"
                    : $"INDEX({table},{index},MATCH({key},INDEX({table},1,0),{match}))";
            }
        }

        /// <summary>Evaluation result as a simplifier constant: double, bool, string, "#ERR!" text; null if unknown or a range.</summary>
        internal static object Scalar(object v)
        {
            switch (v)
            {
                case double _:
                case bool _:
                case string _: return v;
                case int code: return ValueFormatter.ErrorText(code);
                case Excel.Range r:
                    try { return Convert.ToInt64(r.CountLarge) == 1 ? Scalar(r.Value2) : null; }
                    catch { return null; }
                default: return null;
            }
        }

        // ===================== prune =====================

        /// <summary>
        /// Prune: in every selected formula, keeps only the IF / IFS / IFERROR / CHOOSE branches Excel is using
        /// with today's inputs. Undoable.
        /// </summary>
        public static void PruneSelection()
        {
            var cells = FormulaCells(out var ws);
            if (cells == null) return;
            var changes = new List<(Excel.Range Cell, string Formula)>();
            int branches = 0;
            foreach (var cell in cells)
            {
                var f = CellFormula.For(cell);
                if (f == null) continue;
                string pruned = f.Transform(SimplifyOptions.PruneOnly, out int n);
                if (n > 0 && pruned != f.Formula) { changes.Add((cell, pruned)); branches += n; }
            }
            if (changes.Count == 0)
            {
                App.StatusBar = "Chexcel: nothing to prune: no IF, IFS, IFERROR, IFNA or CHOOSE with an unused branch in the selection.";
                return;
            }
            Write("prune formula", changes);
            App.StatusBar = $"Chexcel: pruned {changes.Count:N0} formula(s), {branches:N0} unused branch(es) removed (for today's inputs). Ctrl+Z to undo.";
        }

        /// <summary>Formula cells of the selection (limited to the used range), or null with a status message.</summary>
        private static List<Excel.Range> FormulaCells(out Excel.Worksheet ws)
        {
            ws = App.ActiveSheet as Excel.Worksheet;
            if (ws == null || !(App.Selection is Excel.Range sel)) return null;
            Excel.Range formulas;
            try
            {
                formulas = Convert.ToInt64(sel.CountLarge) == 1
                    ? sel
                    : sel.SpecialCells(Excel.XlCellType.xlCellTypeFormulas);
            }
            catch { formulas = null; } // SpecialCells throws when there are none
            var list = new List<Excel.Range>();
            if (formulas != null)
                foreach (Excel.Range c in formulas.Cells)
                {
                    if (c.HasFormula is bool hf && hf) list.Add(c);
                    if (list.Count >= MaxCells) break;
                }
            if (list.Count == 0) { App.StatusBar = "Chexcel: select one or more formula cells."; return null; }
            return list;
        }

        /// <summary>Writes new formulas (undoable as one step).</summary>
        internal static void Write(string what, List<(Excel.Range Cell, string Formula)> changes)
        {
            UndoManager.Record(what, changes.Select(c => c.Cell));
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try
            {
                foreach (var (cell, formula) in changes)
                {
                    try { cell.GetType().InvokeMember("Formula2", System.Reflection.BindingFlags.SetProperty, null, cell, new object[] { formula }); }
                    catch { cell.Formula = formula; }
                }
            }
            finally { App.ScreenUpdating = screen; }
            UndoManager.RegisterExcelUndo();
        }

        // ===================== simplify =====================

        /// <summary>Simplify: opens the Simplify window for the active cell (it follows the selection).</summary>
        public static void OpenSimplify()
        {
            var owner = new IntPtr(App.Hwnd);
            UiThread.Post(() => SimplifyWindow.ShowFor(owner));
        }

        /// <summary>What the Simplify window shows for one cell.</summary>
        internal sealed class Preview
        {
            public string Label;
            public string Original;
            public string Result;
            public int Changes;
            public int FormulaCells;
            public string Message;
        }

        private static Excel.AppEvents_SheetSelectionChangeEventHandler _watch;
        private static bool _queued;

        /// <summary>Calls back (UI thread) with a preview whenever the Excel selection changes. Excel thread.</summary>
        public static void Watch(Func<SimplifyOptions> options, Action<Preview> onPreview)
        {
            Unwatch();
            // Work is queued, not done inside the event: Excel crashed (stack overflow) when the preview ran inside
            // SheetSelectionChange on a multi-cell selection. Several quick changes give one preview.
            _watch = (sh, target) =>
            {
                if (_queued) return;
                _queued = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    _queued = false;
                    if (_watch == null) return;
                    try { var p = PreviewNow(options()); UiThread.Post(() => onPreview(p)); }
                    catch (Exception ex) { Log.Error("Simplify preview", ex); }
                });
            };
            App.SheetSelectionChange += _watch;
        }

        public static void Unwatch()
        {
            if (_watch == null) return;
            try { App.SheetSelectionChange -= _watch; } catch { }
            _watch = null;
        }

        /// <summary>The active cell's formula under the options. Excel thread.</summary>
        public static Preview PreviewNow(SimplifyOptions options)
        {
            var p = new Preview();
            Excel.Range cell = null;
            try { cell = App.ActiveCell; } catch { }
            if (cell == null) { p.Message = "Select a formula cell."; return p; }
            var ws = (Excel.Worksheet)cell.Worksheet;
            p.Label = ws.Name + "!" + cell.Address[false, false];
            try
            {
                if (App.Selection is Excel.Range sel)
                {
                    long n = Convert.ToInt64((object)sel.CountLarge);
                    if (n > 1) p.FormulaCells = CountFormulas(sel);
                }
            }
            catch { }
            var f = CellFormula.For(cell);
            if (f == null) { p.Message = p.Label + " has no formula."; return p; }
            p.Original = f.Formula;
            // The preview shows numbers rounded for reading; Apply writes them at full precision.
            var readable = (options ?? new SimplifyOptions()).Copy();
            readable.ReadableNumbers = true;
            p.Result = f.Transform(readable, out p.Changes);
            if (p.Changes == 0) p.Message = "Nothing to simplify with these options.";
            return p;
        }

        /// <summary>Formula cells in the selection (within the used range; 0 when that is over 200,000 cells).</summary>
        private static int CountFormulas(Excel.Range sel)
        {
            try
            {
                var ws = (Excel.Worksheet)sel.Worksheet;
                var r = App.Intersect(sel, Infrastructure.Used.Content(ws));
                if (r == null) return 0;
                int n = 0;
                foreach (Excel.Range area in r.Areas)
                {
                    if (Convert.ToInt64((object)area.CountLarge) > 200_000) return 0;
                    if (area.HasFormula is bool hf && !hf) continue;
                    var formulas = CellSnapshot.As2D(area.Formula);
                    foreach (var o in formulas) if (o is string s && s.StartsWith("=", StringComparison.Ordinal)) n++;
                }
                return n;
            }
            catch { return 0; }
        }

        /// <summary>Applies the options to every formula in the selection (or the active cell). Excel thread.</summary>
        public static string Apply(SimplifyOptions options)
        {
            var cells = FormulaCells(out _);
            if (cells == null) return "Select one or more formula cells.";
            var changes = new List<(Excel.Range, string)>();
            foreach (var cell in cells)
            {
                var f = CellFormula.For(cell);
                if (f == null) continue;
                string result = f.Transform(options, out int n);
                if (n > 0 && result != f.Formula) changes.Add((cell, result));
            }
            if (changes.Count == 0) return "Nothing changed: no formula in the selection simplifies with these options.";
            Write("simplify formula", changes);
            return $"Rewrote {changes.Count:N0} formula(s). Ctrl+Z in Excel undoes it.";
        }
    }
}
