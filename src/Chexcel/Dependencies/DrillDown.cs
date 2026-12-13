using System;
using System.Collections.Generic;
using System.Linq;
using Chexcel.Formula;

namespace Chexcel.Dependencies
{
    /// <summary>
    /// Drill down: from one or more cells back through every formula they depend on, to the typed-in values at the end
    /// of each chain (the ultimate inputs). No Excel dependency: constants come from a callback.
    /// </summary>
    public static class DrillDown
    {
        public sealed class Result
        {
            /// <summary>Typed-in (non-formula, non-empty) cells reached: book, sheet, row, column.</summary>
            public readonly HashSet<(string Book, string Sheet, int Row, int Col)> Inputs = new HashSet<(string, string, int, int)>();
            /// <summary>Formula cells passed through, by group (with how many of the group's cells).</summary>
            public readonly Dictionary<FormulaGroup, int> Formulas = new Dictionary<FormulaGroup, int>();
            /// <summary>Names holding a value rather than a reference.</summary>
            public readonly HashSet<NameDef> ValueNames = new HashSet<NameDef>();
            /// <summary>Formula cells with an OFFSET / INDIRECT whose target isn't known.</summary>
            public readonly List<(string Book, string Sheet, int Row, int Col)> Unresolved = new List<(string, string, int, int)>();
            /// <summary>References to workbooks that aren't open (or sheets the index doesn't have).</summary>
            public readonly HashSet<string> External = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public readonly HashSet<string> UnknownNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public int FormulaCells;
            public bool Truncated;
        }

        /// <param name="constantsIn">Non-empty, non-formula cells of an area (book, sheet, area) → (row, col).</param>
        public static Result Run(DependencyIndex index, IEnumerable<(string Book, string Sheet, int Row, int Col)> starts,
                                 Func<string, string, A1Area, IEnumerable<(int Row, int Col)>> constantsIn, int maxFormulaCells = 3_000_000)
        {
            var res = new Result();
            var seen = new HashSet<(string, string, int, int)>();
            var queue = new Queue<(string Book, string Sheet, int Row, int Col)>();
            // Areas already expanded (a SUM over a row is often shared by many cells).
            var areasDone = new HashSet<(string, string, int, int, int, int)>();

            foreach (var s in starts)
            {
                var k = (Norm(s.Book), Norm(s.Sheet), s.Row, s.Col);
                if (index.GroupAt(s.Book, s.Sheet, s.Row, s.Col) == null)
                {
                    // A typed-in start cell is its own input.
                    if (constantsIn(s.Book, s.Sheet, A1Area.FromCell(s.Row, s.Col)).Any()) res.Inputs.Add((s.Book, s.Sheet, s.Row, s.Col));
                    continue;
                }
                if (seen.Add(k)) queue.Enqueue(s);
            }

            while (queue.Count > 0)
            {
                if (res.FormulaCells >= maxFormulaCells) { res.Truncated = true; break; }
                var (book, sheet, row, col) = queue.Dequeue();
                var p = index.Precedents(book, sheet, row, col);
                if (p == null) continue;
                res.FormulaCells++;
                res.Formulas[p.Group] = res.Formulas.TryGetValue(p.Group, out var n) ? n + 1 : 1;
                foreach (var v in p.ValueNames) res.ValueNames.Add(v);
                foreach (var u in p.UnknownNames) res.UnknownNames.Add(u);
                if (p.Unresolved) res.Unresolved.Add((book, sheet, row, col));
                foreach (var (b, s, area) in p.Areas)
                {
                    if (!index.HasSheet(b, s)) { res.External.Add(string.Equals(b, book, StringComparison.OrdinalIgnoreCase) ? s : $"[{b}]{s}"); continue; }
                    if (!areasDone.Add((Norm(b), Norm(s), area.Row1, area.Col1, area.Row2, area.Col2))) continue;
                    foreach (var (r, c) in index.FormulaCellsIn(b, s, area))
                        if (seen.Add((Norm(b), Norm(s), r, c))) queue.Enqueue((b, s, r, c));
                    foreach (var (r, c) in constantsIn(b, s, area))
                        res.Inputs.Add((b, s, r, c));
                }
            }
            return res;
        }

        private static string Norm(string s) => (s ?? "").ToUpperInvariant();
    }

    /// <summary>
    /// Drill up: from one or more cells forward through every formula that uses them, to the formulas at the end of each
    /// chain (the ultimate outputs: formulas nothing else refers to). No Excel dependency.
    /// </summary>
    public static class DrillUp
    {
        public sealed class Result
        {
            /// <summary>Formula cells nothing refers to, reached from the start cells.</summary>
            public readonly HashSet<(string Book, string Sheet, int Row, int Col)> Outputs = new HashSet<(string, string, int, int)>();
            /// <summary>Start cells nothing refers to.</summary>
            public readonly List<(string Book, string Sheet, int Row, int Col)> UnusedStarts = new List<(string, string, int, int)>();
            public int FormulaCells;
            public bool Truncated;
        }

        public static Result Run(DependencyIndex index, IEnumerable<(string Book, string Sheet, int Row, int Col)> starts, int maxFormulaCells = 3_000_000)
        {
            var res = new Result();
            var seen = new HashSet<(string, string, int, int)>();
            var queue = new Queue<(string Book, string Sheet, int Row, int Col)>();
            var startKeys = new HashSet<(string, string, int, int)>();
            foreach (var s in starts)
            {
                var k = (Norm(s.Book), Norm(s.Sheet), s.Row, s.Col);
                startKeys.Add(k);
                if (seen.Add(k)) queue.Enqueue(s);
            }
            while (queue.Count > 0)
            {
                if (res.FormulaCells >= maxFormulaCells) { res.Truncated = true; break; }
                var c = queue.Dequeue();
                var k = (Norm(c.Book), Norm(c.Sheet), c.Row, c.Col);
                bool isStart = startKeys.Contains(k);
                if (!isStart) res.FormulaCells++;
                var deps = index.Dependents(c.Book, c.Sheet, A1Area.FromCell(c.Row, c.Col));
                // A cell that only refers to itself (a circular reference) still counts as used by nothing else.
                deps.RemoveAll(h => h.Row == c.Row && h.Col == c.Col && string.Equals(h.Sheet, c.Sheet, StringComparison.OrdinalIgnoreCase)
                                    && string.Equals(h.Book, c.Book, StringComparison.OrdinalIgnoreCase));
                if (deps.Count == 0)
                {
                    if (isStart) res.UnusedStarts.Add(c); else res.Outputs.Add(c);
                    continue;
                }
                foreach (var h in deps)
                    if (seen.Add((Norm(h.Book), Norm(h.Sheet), h.Row, h.Col))) queue.Enqueue((h.Book, h.Sheet, h.Row, h.Col));
            }
            return res;
        }

        private static string Norm(string s) => (s ?? "").ToUpperInvariant();
    }
}
