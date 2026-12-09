using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Formula;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Diagnostics
{
    /// <summary>
    /// Developer check for the formula explorer. For every formula on the active sheet it builds the explorer tree and
    /// compares the value shown for each part of the formula with Excel's own answer for that part, worked out by
    /// putting the part into the same cell for a moment (same row, column and sheet, so implicit intersection, ROW()
    /// and relative names behave as in the real formula). The cell's formula is put back afterwards.
    /// It also checks which branch of IF / IFERROR / IFNA / CHOOSE / IFS is marked as in use.
    /// Only runs on workbooks whose name starts with "ExplorerCheck", as it rewrites cells while it works.
    /// Results: %LOCALAPPDATA%\Chexcel\explorer-check.txt
    /// </summary>
    internal static class ExplorerCheck
    {
        private static readonly Regex Random = new Regex(@"\b(RAND|RANDBETWEEN|RANDARRAY)\s*\(", RegexOptions.IgnoreCase);

        public static void Run()
        {
            var app = (Excel.Application)ExcelDnaUtil.Application;
            var wb = app.ActiveWorkbook;
            if (wb == null || !wb.Name.StartsWith("ExplorerCheck", StringComparison.OrdinalIgnoreCase))
            {
                Infrastructure.Log.Info("Explorer check: only runs on a workbook named ExplorerCheck…");
                return;
            }
            var ws = (Excel.Worksheet)app.ActiveSheet;
            var report = new StringBuilder();
            int cells = 0, parts = 0, skipped = 0, problems = 0;
            bool events = app.EnableEvents, screen = app.ScreenUpdating;
            app.EnableEvents = false;
            app.ScreenUpdating = false;
            try
            {
                var formulas = new List<Excel.Range>();
                foreach (Excel.Range c in ws.UsedRange.Cells)
                    if (c.HasFormula is bool hf && hf && !IsSpillChild(c) && !(c.HasArray is bool ha && ha)) formulas.Add(c); // a CSE array can't be rewritten one cell at a time

                foreach (var cell in formulas)
                {
                    cells++;
                    string address = cell.Address[false, false];
                    string original = ExplorerEngine.GetFormula2(cell);
                    object cellValue = cell.Value2;
                    var lines = new List<string>();
                    try
                    {
                        var engine = new ExplorerEngine();
                        var root = engine.CreateRoot(cell);
                        engine.ExpandAll(root, 20, 5000);
                        var nodes = Walk(root).Where(n => n != root && n.Ast != null && n.Owner != null &&
                                                          n.Owner.Address == root.Ctx.Address && n.Owner.Sheet == root.Ctx.Sheet).ToList();

                        foreach (var n in nodes)
                        {
                            if (n.Kind == NodeKind.Error && n.Value == "(unparsed)") { lines.Add($"  UNPARSED  {n.Element}"); continue; }
                            if (n.Kind == NodeKind.Local && n.Value == "(variable)") continue; // a LET name being defined, not a value
                            if (n.Value == "(function)" || n.Value == "(random)") continue;
                            string text = n.Ast.TextIn(n.Owner.Formula);
                            object mine = engine.EvaluateForCheck(n.Ast, n.Owner);
                            if (mine == null) { skipped++; continue; }
                            // Implicit intersection: the formula uses one cell of the range, so the part must not show the whole range.
                            if (mine is Excel.Range big && Count(big) > 1)
                            {
                                if (n.SpanStart >= 2 && original[n.SpanStart - 1] == '@')
                                    lines.Add($"  IMPLICIT  {text}: shown as the whole range {big.Address[false, false]}");
                                skipped++;
                                continue;
                            }
                            object a = Scalar(mine);
                            if (a == null) { skipped++; continue; }
                            // LET variables: Excel needs their definitions too, as the explorer gives them.
                            string oracleText = text;
                            if (n.Owner.Locals != null && n.Owner.Locals.Count > 0 &&
                                n.Ast.Descendants().OfType<NameNode>().Any(x => n.Owner.Locals.ContainsKey(x.Name)))
                                oracleText = ExplorerEngine.WithLocals(text, n.Owner);
                            if (oracleText == null) { skipped++; continue; }
                            object b = Oracle(cell, oracleText);
                            if (b == null) { skipped++; continue; }
                            parts++;
                            if (!Same(a, b))
                            {
                                string why = Random.IsMatch(text) ? " (random: expected to differ)" : "";
                                lines.Add($"  VALUE     [{n.Kind}] {text}: explorer {Show(a)}, Excel {Show(b)}{why}");
                            }
                        }

                        // Branch marks.
                        foreach (var n in nodes.Where(x => x.Kind == NodeKind.Function && x.Children != null))
                        {
                            var fn = n.Ast as FunctionNode;
                            if (fn == null) continue;
                            int expected = ExpectedBranch(fn, n.Owner.Formula, cell);
                            if (expected < -1) continue;
                            int marked = n.Children.FindIndex(k => k.ActiveBranch);
                            if (marked != expected)
                                lines.Add($"  BRANCH    {n.Ast.TextIn(n.Owner.Formula)}: marked {marked}, Excel uses {expected}");
                        }
                    }
                    catch (Exception ex) { lines.Add("  CRASH     " + ex.GetType().Name + ": " + ex.Message); }
                    finally
                    {
                        try { cell.Formula2 = original; } catch { cell.Formula = original; }
                    }
                    if (!Same(Scalar(cell.Value2), Scalar(cellValue)) && !Random.IsMatch(original))
                        lines.Add($"  RESTORE   value was {Show(Scalar(cellValue))}, now {Show(Scalar(cell.Value2))}");

                    if (lines.Count > 0)
                    {
                        problems += lines.Count;
                        report.AppendLine($"{address}  {original}");
                        foreach (var l in lines) report.AppendLine(l);
                    }
                }
            }
            finally
            {
                app.ScreenUpdating = screen;
                app.EnableEvents = events;
            }
            report.Insert(0, $"Explorer check {DateTime.Now:yyyy-MM-dd HH:mm}  {wb.Name}!{ws.Name}: {cells} formulas, {parts} parts compared, {skipped} not comparable, {problems} problems{Environment.NewLine}{Environment.NewLine}");
            string path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Chexcel", "explorer-check.txt");
            File.WriteAllText(path, report.ToString(), Encoding.UTF8);
            Infrastructure.Log.Info($"Explorer check: {cells} formulas, {parts} parts, {problems} problems -> {path}");
        }

        private static IEnumerable<ExplorerNode> Walk(ExplorerNode n)
        {
            yield return n;
            if (n.Children == null) yield break;
            foreach (var c in n.Children)
                foreach (var d in Walk(c)) yield return d;
        }

        private static bool IsSpillChild(Excel.Range c)
        {
            try { return (bool)c.HasSpill && c.SpillParent.Address != c.Address; } catch { return false; }
        }

        private static long Count(Excel.Range r) => (long)r.Rows.Count * r.Columns.Count;

        /// <summary>Excel's value for a part of the formula, worked out in the formula's own cell.</summary>
        private static object Oracle(Excel.Range cell, string text)
        {
            try
            {
                cell.Formula2 = "=" + text;
                if (IsSpilling(cell)) return null; // an array: only its first value is in the cell
                return Scalar(cell.Value2);
            }
            catch { return null; }
        }

        private static bool IsSpilling(Excel.Range cell)
        {
            try { return (bool)cell.HasSpill; } catch { return false; }
        }

        /// <summary>A single value: double, bool, string or "#ERR" text. Null for arrays and multi-cell ranges.</summary>
        private static object Scalar(object v)
        {
            switch (v)
            {
                case null: return null;
                case double _:
                case bool _:
                case string _: return v;
                case int code: return ValueFormatter.ErrorText(code);
                case Excel.Range r: return Count(r) == 1 ? Scalar(r.Value2) ?? 0.0 : null;
                case object[,] a: return a.Length == 1 ? Scalar(a.Cast<object>().First()) : null;
                default: return null;
            }
        }

        private static bool Same(object a, object b)
        {
            if (a == null || b == null) return a == b;
            if (a is double x && b is double y) return x == y || Math.Abs(x - y) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(x), Math.Abs(y)));
            return Equals(a, b);
        }

        private static string Show(object v) => v is string s ? "\"" + s + "\"" : Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture);

        /// <summary>The argument Excel uses for a branching function, from Excel's own value of its tests. -2: not a branching function.</summary>
        private static int ExpectedBranch(FunctionNode fn, string formula, Excel.Range cell)
        {
            int n = fn.Args.Count;
            string T(int i) => fn.Args[i].TextIn(formula);
            switch (fn.Name)
            {
                case "IF" when n >= 2:
                {
                    var t = AsBool(Oracle(cell, T(0)));
                    if (t == null) return -2;
                    return t.Value ? 1 : (n >= 3 ? 2 : -1);
                }
                case "IFERROR" when n == 2:
                case "IFNA" when n == 2:
                {
                    var v = Oracle(cell, T(0));
                    if (v == null) return -2;
                    bool err = v is string s && s.StartsWith("#") && (fn.Name == "IFERROR" || s == "#N/A") && IsErrorValue(cell, T(0));
                    return err ? 1 : 0;
                }
                case "CHOOSE" when n >= 2:
                {
                    if (!(Oracle(cell, T(0)) is double idx) || idx < 1 || idx >= n) return -2;
                    return (int)idx;
                }
                case "IFS" when n >= 2:
                    for (int i = 0; i + 1 < n; i += 2)
                    {
                        var t = AsBool(Oracle(cell, T(i)));
                        if (t == null) return -2;
                        if (t.Value) return i + 1;
                    }
                    return -1;
                default:
                    return -2;
            }
        }

        private static bool IsErrorValue(Excel.Range cell, string text) =>
            Oracle(cell, "ISERROR(" + text + ")") is bool b && b;

        private static bool? AsBool(object v) => v is bool b ? b : v is double d ? d != 0 : (bool?)null;
    }
}
