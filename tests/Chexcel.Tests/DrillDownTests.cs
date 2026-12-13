using System;
using System.Collections.Generic;
using System.Linq;
using Chexcel.Dependencies;
using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class DrillDownTests
    {
        /// <summary>Feeds a sheet's formulas to the index: address → (R1C1 formula, A1 formula).</summary>
        private static void Build(DependencyIndex idx, string sheet, Dictionary<string, (string R1C1, string A1)> cellsIn)
        {
            int rows = 1, cols = 1;
            var cells = cellsIn.Select(kv => { A1Area.TryParse(kv.Key, out var a); rows = Math.Max(rows, a.Row1); cols = Math.Max(cols, a.Col1); return (a, kv.Value); }).ToList();
            var arr = Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });
            foreach (var (a, f) in cells) arr.SetValue(f.R1C1, a.Row1, a.Col1);
            idx.BuildSheet("Bk", sheet, new[] { (1, 1, (object[,])arr) }, (r, c) => cells.First(x => x.a.Row1 == r && x.a.Col1 == c).Value.A1);
        }

        private static DrillDown.Result Drill(DependencyIndex idx, Dictionary<(string, int, int), object> constants, string sheet, string cell)
        {
            A1Area.TryParse(cell, out var a);
            return DrillDown.Run(idx, new[] { ("Bk", sheet, a.Row1, a.Col1) },
                (b, s, area) => constants.Keys.Where(k => k.Item1 == s && area.Contains(k.Item2, k.Item3)).Select(k => (k.Item2, k.Item3)));
        }

        private static string Inputs(DrillDown.Result r) =>
            string.Join(" ", r.Inputs.OrderBy(i => i.Sheet).ThenBy(i => i.Row).ThenBy(i => i.Col).Select(i => $"{i.Sheet}!{A1Area.ColumnName(i.Col)}{i.Row}"));

        [Fact]
        public void Follows_formulas_names_and_ranges_to_the_typed_in_values()
        {
            var idx = new DependencyIndex();
            idx.SetSheetOrder("Bk", new[] { "In", "Calc" });
            idx.SetNames("Bk", new[]
            {
                new NameDef { Book = "Bk", Name = "Rate", RefersTo = "=In!$A$2" },
                new NameDef { Book = "Bk", Name = "Fee", RefersTo = "=0.5" },
            });
            Build(idx, "In", new Dictionary<string, (string, string)>());
            // Calc: B1 = In!A1*Rate, B2 = B1*2, C1 = SUM(B1:B2)+Fee, D1 = 7 (typed, not used)
            Build(idx, "Calc", new Dictionary<string, (string, string)>
            {
                ["B1"] = ("=In!R1C1*Rate", "=In!A1*Rate"), ["B2"] = ("=R[-1]C*2", "=B1*2"), ["C1"] = ("=SUM(RC[-1]:R[1]C[-1])+Fee", "=SUM(B1:B2)+Fee"),
            });
            var constants = new Dictionary<(string, int, int), object> { [("In", 1, 1)] = 100.0, [("In", 2, 1)] = 0.1, [("In", 3, 1)] = 9.0, [("Calc", 1, 4)] = 7.0 };
            var r = Drill(idx, constants, "Calc", "C1");
            Assert.Equal("In!A1 In!A2", Inputs(r));                 // not In!A3 or Calc!D1: nothing uses them
            Assert.Equal(3, r.FormulaCells);
            Assert.Contains(r.ValueNames, n => n.Name == "Fee");
        }

        [Fact]
        public void A_typed_in_start_cell_is_its_own_input_and_loops_end()
        {
            var idx = new DependencyIndex();
            idx.SetSheetOrder("Bk", new[] { "S" });
            // A1 = B1+1, B1 = A1+C1 (a loop), C1 typed in.
            Build(idx, "S", new Dictionary<string, (string, string)> { ["A1"] = ("=RC[1]+1", "=B1+1"), ["B1"] = ("=RC[-1]+RC[1]", "=A1+C1") });
            var constants = new Dictionary<(string, int, int), object> { [("S", 1, 3)] = 2.0 };
            var r = Drill(idx, constants, "S", "A1");
            Assert.Equal("S!C1", Inputs(r));
            Assert.Equal(2, r.FormulaCells);
            Assert.Equal("S!C1", Inputs(Drill(idx, constants, "S", "C1")));
        }

        [Fact]
        public void Drill_up_finds_the_formulas_nothing_else_uses()
        {
            var idx = new DependencyIndex();
            idx.SetSheetOrder("Bk", new[] { "In", "Calc" });
            idx.SetNames("Bk", new[] { new NameDef { Book = "Bk", Name = "Rate", RefersTo = "=In!$A$2" } });
            Build(idx, "In", new Dictionary<string, (string, string)>());
            // Calc: B1 = In!A1*Rate, B2 = B1*2, C1 = SUM(B1:B2) (end), D1 = Rate+1 (end)
            Build(idx, "Calc", new Dictionary<string, (string, string)>
            {
                ["B1"] = ("=In!R1C1*Rate", "=In!A1*Rate"), ["B2"] = ("=R[-1]C*2", "=B1*2"), ["C1"] = ("=SUM(RC[-1]:R[1]C[-1])", "=SUM(B1:B2)"),
                ["D1"] = ("=Rate+1", "=Rate+1"),
            });
            string Outs(DrillUp.Result r) => string.Join(" ", r.Outputs.OrderBy(o => o.Row).ThenBy(o => o.Col).Select(o => $"{A1Area.ColumnName(o.Col)}{o.Row}"));

            var a1 = DrillUp.Run(idx, new[] { ("Bk", "In", 1, 1) });   // In!A1 → B1 → B2 → C1
            Assert.Equal("C1", Outs(a1));
            Assert.Equal(3, a1.FormulaCells);
            var a2 = DrillUp.Run(idx, new[] { ("Bk", "In", 2, 1) });   // Rate → B1 (→ C1) and D1
            Assert.Equal("C1 D1", Outs(a2));
            var unused = DrillUp.Run(idx, new[] { ("Bk", "In", 3, 1) });
            Assert.Empty(unused.Outputs);
            Assert.Single(unused.UnusedStarts);
        }

        [Fact]
        public void Missing_sheets_are_reported_as_external()
        {
            var idx = new DependencyIndex();
            idx.SetSheetOrder("Bk", new[] { "S" });
            Build(idx, "S", new Dictionary<string, (string, string)> { ["A1"] = ("=Gone!R1C1*2", "=Gone!A1*2") });
            var r = Drill(idx, new Dictionary<(string, int, int), object>(), "S", "A1");
            Assert.Contains("Gone", r.External);
            Assert.Empty(r.Inputs);
        }
    }
}
