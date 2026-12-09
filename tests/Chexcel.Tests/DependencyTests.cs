using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using Chexcel.Dependencies;
using Chexcel.Formula;
using Xunit;
using Xunit.Abstractions;

namespace Chexcel.Tests
{
    public class DependencyTests
    {
        private readonly ITestOutputHelper _out;
        public DependencyTests(ITestOutputHelper output) => _out = output;

        private static string Col(int c) => A1Area.ColumnName(c);

        // ---------------- reverse solver ----------------

        [Fact]
        public void SolveCases()
        {
            // Both relative: ref is R[-1] (offset -1); cell at row x is referenced from origin x+1.
            Assert.True(DependencyIndex.Solve(Bound.Relative(-1), Bound.Relative(-1), 10, 10, out var lo, out var hi));
            Assert.Equal(11, lo); Assert.Equal(11, hi);

            // Absolute: $5 referenced from anywhere iff the query covers row 5.
            Assert.True(DependencyIndex.Solve(Bound.Absolute(5), Bound.Absolute(5), 5, 5, out _, out _));
            Assert.False(DependencyIndex.Solve(Bound.Absolute(5), Bound.Absolute(5), 6, 6, out _, out _));

            // Mixed A$1:A1 (expanding range): row 3 is inside for every origin row >= 3.
            Assert.True(DependencyIndex.Solve(Bound.Absolute(1), Bound.Relative(0), 3, 3, out lo, out hi));
            Assert.Equal(3, lo);
        }

        [Fact]
        public void SmallSheet()
        {
            var idx = new DependencyIndex();
            // B1:D1 = A1*2 copied across (relative), B2 = SUM(B1:D1), C3 = $A$1
            var r1c1 = new object[3 + 1, 4 + 1];
            var a1 = new Dictionary<(int, int), string>();
            for (int c = 2; c <= 4; c++) { r1c1[1, c] = "=RC[-1]*2"; a1[(1, c)] = $"={Col(c - 1)}1*2"; }
            r1c1[2, 2] = "=SUM(R[-1]C:R[-1]C[2])"; a1[(2, 2)] = "=SUM(B1:D1)";
            r1c1[3, 3] = "=R1C1"; a1[(3, 3)] = "=$A$1";
            var arr = Rebase(r1c1, 3, 4);
            idx.BuildSheet("Bk", "S", new[] { (1, 1, arr) }, (r, c) => a1[(r, c)]);

            string Deps(int r, int c) => string.Join(",", idx.Dependents("Bk", "S", A1Area.FromCell(r, c)).Select(h => Col(h.Col) + h.Row).OrderBy(x => x));
            Assert.Equal("B1,C3", Deps(1, 1));       // A1 ← B1 (A1*2), C3 ($A$1)
            Assert.Equal("B2,C1", Deps(1, 2));       // B1 ← C1 (B1*2), B2 (SUM)
            Assert.Equal("B2", Deps(1, 4));          // D1 ← B2 only (E1 has no formula)
            Assert.Equal("", Deps(2, 2));
        }

        [Fact]
        public void RelativeNamesFollowTheCellUsingThem()
        {
            // Names as read from cell A1: RowVal = column A of the same row, Above = column A of the row above
            // (R[-1] seen from row 1 wraps to the last row), Fixed = Data!$A$1.
            var idx = new DependencyIndex();
            idx.SetNames("Bk", new[]
            {
                new NameDef { Name = "RowVal", RefersTo = "=Data!$A1" },
                new NameDef { Name = "Above", RefersTo = "=Data!$A1048576" },
                new NameDef { Name = "Fixed", RefersTo = "=Data!$A$1" },
                new NameDef { Name = "Twice", RefersTo = "=RowVal*2" },
            });
            var r1c1 = new object[8 + 1, 2 + 1];
            var a1 = new Dictionary<(int, int), string>();
            void Put(int r, string f) { r1c1[r, 2] = f; a1[(r, 2)] = f; }
            Put(5, "=RowVal*10"); Put(6, "=Above"); Put(7, "=Fixed"); Put(8, "=Twice");
            idx.BuildSheet("Bk", "S", new[] { (1, 1, Rebase(r1c1, 8, 2)) }, (r, c) => a1[(r, c)]);

            string Deps(int r) => string.Join(",", idx.Dependents("Bk", "Data", A1Area.FromCell(r, 1)).Select(h => Col(h.Col) + h.Row).OrderBy(x => x));
            Assert.Equal("B7", Deps(1));      // only the absolute name
            Assert.Equal("B5,B6", Deps(5));   // RowVal in row 5, Above in row 6
            Assert.Equal("B8", Deps(8));      // through another name
            Assert.Equal("", Deps(4));
        }

        private static object[,] Rebase(object[,] oneBasedOversized, int rows, int cols)
        {
            var a = (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
            for (int r = 1; r <= rows; r++) for (int c = 1; c <= cols; c++) a[r, c] = oneBasedOversized[r, c];
            return a;
        }

        // ---------------- Corpus: index vs brute force ----------------

        private sealed class Cell { public string Sheet; public int Row, Col; public string A1, R1C1; }

        private static List<Cell> LoadCorpus(out List<NameDef> names)
        {
            names = new List<NameDef>();
            var path = Path.Combine(AppContext.BaseDirectory, "Data", "corpus_formulas.tsv");
            if (!File.Exists(path)) return null;
            var cells = new List<Cell>();
            foreach (var line in File.ReadAllLines(path, Encoding.UTF8))
            {
                var p = line.Split('\t');
                if (p.Length < 4) return null; // old corpus without R1C1
                A1Area.TryParse(p[1], out var a);
                cells.Add(new Cell { Sheet = p[0], Row = a.Row1, Col = a.Col1, A1 = p[2], R1C1 = p[3] });
            }
            var np = path + ".names.tsv";
            if (File.Exists(np))
                foreach (var line in File.ReadAllLines(np, Encoding.UTF8))
                {
                    var p = line.Split('\t');
                    if (p.Length < 3) continue;
                    names.Add(new NameDef { Name = p[0], Scope = p[1].Length == 0 ? null : p[1], RefersTo = p[2] });
                }
            return cells;
        }

        private static DependencyIndex BuildIndex(List<Cell> cells, List<NameDef> names, out long ms)
        {
            var idx = new DependencyIndex();
            idx.SetNames("Model.xlsx", names);
            var sw = Stopwatch.StartNew();
            foreach (var sheet in cells.GroupBy(c => c.Sheet))
            {
                int r0 = sheet.Min(c => c.Row), r1 = sheet.Max(c => c.Row), c0 = sheet.Min(c => c.Col), c1 = sheet.Max(c => c.Col);
                var arr = (object[,])Array.CreateInstance(typeof(object), new[] { r1 - r0 + 1, c1 - c0 + 1 }, new[] { 1, 1 });
                var a1 = new Dictionary<(int, int), string>();
                foreach (var c in sheet) { arr[c.Row - r0 + 1, c.Col - c0 + 1] = c.R1C1; a1[(c.Row, c.Col)] = c.A1; }
                idx.BuildSheet("Model.xlsx", sheet.Key, new[] { (r0, c0, arr) }, (r, c) => a1[(r, c)]);
            }
            ms = sw.ElapsedMilliseconds;
            return idx;
        }

        [Fact]
        public void CorpusMatchesBruteForce()
        {
            var cells = LoadCorpus(out var names);
            if (cells == null) { _out.WriteLine("corpus missing; skipped"); return; }
            var idx = BuildIndex(cells, names, out long buildMs);
            _out.WriteLine($"Index: {idx.FormulaCount} formulas in {idx.GroupCount} groups, built in {buildMs} ms");
            Assert.Equal(cells.Count, idx.FormulaCount);

            // Brute force: parse every formula individually and record its direct references.
            var edges = new List<(Cell From, string Sheet, A1Area Area)>();
            foreach (var c in cells)
                foreach (var r in Parser.Parse(c.A1).Root.Descendants().OfType<RefNode>())
                    if (r.Prefix?.Workbook == null && r.Prefix?.SheetLast == null)
                        edges.Add((c, r.Prefix?.Sheet ?? c.Sheet, r.Area));

            // Query every distinct referenced cell corner plus random cells.
            var rnd = new Random(42);
            var queries = new HashSet<(string, int, int)>();
            foreach (var e in edges.OrderBy(_ => rnd.Next()).Take(4000))
            {
                queries.Add((e.Sheet, e.Area.Row1, e.Area.Col1));
                queries.Add((e.Sheet, e.Area.Row2, Math.Min(e.Area.Col2, 300)));
            }
            foreach (var c in cells.OrderBy(_ => rnd.Next()).Take(1000)) queries.Add((c.Sheet, c.Row, c.Col));

            var bySheet = edges.GroupBy(e => e.Sheet.ToUpperInvariant()).ToDictionary(g => g.Key, g => g.ToList());
            int mismatches = 0;
            var sw = Stopwatch.StartNew();
            long queryTicks = 0;
            foreach (var (sheet, row, col) in queries)
            {
                var expected = new HashSet<string>();
                if (bySheet.TryGetValue(sheet.ToUpperInvariant(), out var list))
                    foreach (var e in list)
                        if (e.Area.Contains(row, col)) expected.Add($"{e.From.Sheet}!{e.From.Row},{e.From.Col}");

                long t0 = sw.ElapsedTicks;
                var hits = idx.Dependents("Model.xlsx", sheet, A1Area.FromCell(row, col));
                queryTicks += sw.ElapsedTicks - t0;
                var actual = new HashSet<string>(hits.Where(h => h.Via == null).Select(h => $"{h.Sheet}!{h.Row},{h.Col}"));

                if (!expected.SetEquals(actual) && mismatches++ < 10)
                    _out.WriteLine($"{sheet}!{Col(col)}{row}: expected {expected.Count}, got {actual.Count}; " +
                                   $"missing {string.Join(" ", expected.Except(actual).Take(5))}; extra {string.Join(" ", actual.Except(expected).Take(5))}");
            }
            double avgMs = queryTicks * 1000.0 / Stopwatch.Frequency / queries.Count;
            _out.WriteLine($"{queries.Count} queries, {mismatches} mismatches, avg {avgMs:F3} ms/query");
            Assert.Equal(0, mismatches);

            // Names: cells using MonthsInQuarter must show up as dependents of its target, via the name.
            var miq = names.FirstOrDefault(n => n.Name == "MonthsInQuarter");
            if (miq != null)
            {
                var target = Parser.Parse(miq.RefersTo).Root as RefNode;
                Assert.NotNull(target);
                var viaName = idx.Dependents("Model.xlsx", target.Prefix.Sheet, target.Area).Where(h => h.Via == "MonthsInQuarter").ToList();
                int expectedUsers = cells.Count(c => c.A1.Contains("MonthsInQuarter"));
                _out.WriteLine($"MonthsInQuarter → {viaName.Count} dependents via name (formulas mentioning it: {expectedUsers})");
                Assert.Equal(expectedUsers, viaName.Count);
            }
        }

        /// <summary>The one-sweep referenced-cell mask must agree with per-cell dependents queries.</summary>
        [Fact]
        public void ReferencedMaskMatchesQueries()
        {
            var cells = LoadCorpus(out var names);
            if (cells == null) return;
            var idx = BuildIndex(cells, names, out _);
            var rnd = new Random(3);
            int checkedCells = 0, mismatches = 0;
            var sw = Stopwatch.StartNew();
            foreach (var sheet in cells.Select(c => c.Sheet).Distinct())
            {
                var bounds = A1Area.FromRange(1, 1, 400, 260);
                var mask = idx.ReferencedCells("Model.xlsx", sheet, bounds);
                for (int i = 0; i < 300; i++)
                {
                    int r = rnd.Next(1, 401), c = rnd.Next(1, 261);
                    bool expected = idx.HasDependents("Model.xlsx", sheet, A1Area.FromCell(r, c));
                    if (mask.Get(r, c) != expected && mismatches++ < 5)
                        _out.WriteLine($"{sheet}!{Col(c)}{r}: mask {mask.Get(r, c)}, query {expected}");
                    checkedCells++;
                }
            }
            _out.WriteLine($"{checkedCells} cells checked, {mismatches} mismatches, {sw.ElapsedMilliseconds} ms");
            Assert.Equal(0, mismatches);

            var flow = idx.SheetFlow("Model.xlsx");
            foreach (var kv in flow.OrderByDescending(k => k.Value.Cells).Take(6))
                _out.WriteLine($"  {kv.Key.From} → {kv.Key.To}: {kv.Value.Cells} cells (e.g. {kv.Value.Example})");
            Assert.True(flow.Count > 0);
            _out.WriteLine($"Used names: {idx.UsedNameKeys().Count}");
        }

        // ---------------- synthetic 1M-formula benchmark ----------------

        [Fact]
        public void Synthetic1MBenchmark() => RunSynthetic(uniquePerRow: false);

        /// <summary>Harder: every row has its own formula (20,000 groups), like a large hand-built model.</summary>
        [Fact]
        public void Synthetic1MManyGroupsBenchmark() => RunSynthetic(uniquePerRow: true);

        private void RunSynthetic(bool uniquePerRow)
        {
            const int sheets = 20, rows = 1000, cols = 50, firstRow = 5, firstCol = 3;
            // (R1C1 key, A1 generator)
            var templates = new (string Key, Func<string, int, int, string> A1)[]
            {
                ("=RC[-1]+R1C", (s, r, c) => $"={Col(c - 1)}{r}+{Col(c)}$1"),
                ("=SUM(R[-3]C:R[-1]C)*R2C2", (s, r, c) => $"=SUM({Col(c)}{r - 3}:{Col(c)}{r - 1})*$B$2"),
                ("=PREV!RC*2", (s, r, c) => $"='{s}'!{Col(c)}{r}*2"),
                ("=MAX(0,RC[-1]-R[-1]C)", (s, r, c) => $"=MAX(0,{Col(c - 1)}{r}-{Col(c)}{r - 1})"),
                ("=IF(R2C>0,RC2*R3C,0)", (s, r, c) => $"=IF({Col(c)}$2>0,$B{r}*{Col(c)}$3,0)"),
            };

            var idx = new DependencyIndex();
            var sw = Stopwatch.StartNew();
            for (int s = 1; s <= sheets; s++)
            {
                string sheet = "S" + s, prev = "S" + Math.Max(1, s - 1);
                var arr = (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
                for (int r = 1; r <= rows; r++)
                {
                    var key = templates[(r - 1) % templates.Length].Key.Replace("PREV", prev) + (uniquePerRow ? "+" + r : "");
                    for (int c = 1; c <= cols; c++) arr[r, c] = key;
                }
                idx.BuildSheet("Big.xlsx", sheet, new[] { (firstRow, firstCol, arr) },
                    (r, c) => templates[(r - firstRow) % templates.Length].A1(prev, r, c) + (uniquePerRow ? "+" + (r - firstRow + 1) : ""));
            }
            long buildMs = sw.ElapsedMilliseconds;
            _out.WriteLine($"Synthetic: {idx.FormulaCount:N0} formulas, {idx.GroupCount} groups, built in {buildMs} ms");
            Assert.Equal(sheets * rows * cols, idx.FormulaCount);

            var rnd = new Random(1);
            sw.Restart();
            int total = 0;
            const int queries = 1000;
            for (int i = 0; i < queries; i++)
            {
                string sheet = "S" + rnd.Next(1, sheets + 1);
                total += idx.Dependents("Big.xlsx", sheet, A1Area.FromCell(rnd.Next(1, rows + firstRow), rnd.Next(1, cols + firstCol))).Count;
            }
            double avgMs = sw.Elapsed.TotalMilliseconds / queries;
            _out.WriteLine($"{queries} random queries: avg {avgMs:F3} ms, {total / (double)queries:F1} dependents each");

            // Worst case: B2 is used by every '=SUM(...)*$B$2' cell on every sheet.
            sw.Restart();
            int b2 = 0;
            for (int s = 1; s <= sheets; s++) b2 += idx.Dependents("Big.xlsx", "S" + s, A1Area.FromCell(2, 2)).Count;
            _out.WriteLine($"$B$2 on all sheets: {b2:N0} dependents in {sw.ElapsedMilliseconds} ms");

            Assert.True(buildMs < 10000, "index build too slow");
            Assert.True(avgMs < 5, "queries too slow");
        }
    }
}
