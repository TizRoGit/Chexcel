using System.Collections.Generic;
using Chexcel.Charts;
using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class V040Tests
    {
        private static A1Area Block(string a) { A1Area.TryParse(a, out var x); return x; }

        [Theory]
        // Total of the block's own rows moves with the block; the input outside stays put.
        [InlineData("=SUM(C2:C4)", "C2:C5", 0, 3, true, "=SUM(F2:F4)")]
        [InlineData("=C2*$A$1", "C2:C5", 0, 3, true, "=F2*$A$1")]
        [InlineData("=$C$2+1", "C2:C5", 10, 0, true, "=$C$12+1")]
        [InlineData("=Calc!C2+Other!C2", "C2:C5", 0, 1, true, "=Calc!D2+Other!C2")]
        // Onto another sheet: the reference to the block now means the pasted copy on this sheet.
        [InlineData("=Calc!C2", "C2:C5", 0, 0, false, "=C2")]
        // Partly outside the block: unchanged.
        [InlineData("=SUM(C1:C4)", "C2:C5", 0, 3, true, "=SUM(C1:C4)")]
        [InlineData("=SUM(A:A)", "C2:C5", 0, 3, true, "=SUM(A:A)")]
        public void PasteDuplicateKeepsLinksInsideTheBlock(string f, string block, int dr, int dc, bool same, string expected) =>
            Assert.Equal(expected, BlockShift.Shift(f, Block(block), "Calc", dr, dc, same));

        [Fact]
        public void ParsesRangeNameTargets()
        {
            var t = NameRewrite.ParseTarget("=Inputs!$C$5");
            Assert.Equal("Inputs", t.Sheet);
            Assert.Equal("$C$5", t.Address);
            Assert.Equal("My sheet", NameRewrite.ParseTarget("='My sheet'!$B$2:$B$9").Sheet);
            Assert.Null(NameRewrite.ParseTarget("=0.05"));
            Assert.Null(NameRewrite.ParseTarget("=OFFSET(Inputs!$A$1,0,0,5)"));
            Assert.Null(NameRewrite.ParseTarget("=[1]Sheet1!$A$1"));
        }

        [Fact]
        public void UnappliesNames()
        {
            var names = new Dictionary<string, string> { ["Revenue"] = "Inputs!$C$5", ["Growth"] = "$C$9" };
            string R(string sheet, string name) => sheet == null && names.TryGetValue(name, out var r) ? r : null;
            Assert.Equal("=Inputs!$C$5*(1+$C$9)", NameRewrite.Rewrite("=Revenue*(1+Growth)", "Calc", R));
            Assert.Equal("=SUM(Unknown)", NameRewrite.Rewrite("=SUM(Unknown)", "Calc", R));
            Assert.Equal("=\"Revenue\"&A1", NameRewrite.Rewrite("=\"Revenue\"&A1", "Calc", R));
            Assert.Equal("=LET(Revenue,1,Revenue+1)", NameRewrite.Rewrite("=LET(Revenue,1,Revenue+1)", "Calc", R));
        }

        [Fact]
        public void DeltaStartSkipsTimelineAndLabels()
        {
            // Row 1: years (timeline formulas), rows 2-3: label column A (text formulas in A3), numbers from C.
            object[,] v =
            {
                { "Year", null, 2025.0, 2026.0, 2027.0 },
                { "Revenue", null, 100.0, 110.0, 121.0 },
                { "Costs", null, 60.0, 66.0, 72.0 },
            };
            bool[,] f =
            {
                { false, false, false, true, true },
                { false, false, false, true, true },
                { true, false, true, true, true },
            };
            var (row, col) = DeltaLayout.StartCell(3, 5, (r, c) => v[r - 1, c - 1], (r, c) => f[r - 1, c - 1], 1, 1);
            Assert.Equal(2, row);
            Assert.Equal(3, col);
        }

        [Fact]
        public void ComboPresetsLastSeriesAsLine()
        {
            var s = new SeriesSpec();
            Assert.Equal(Plots.Column, Templates.PlotOf(Templates.ColumnLine, s, 0, 3));
            Assert.Equal(Plots.Line, Templates.PlotOf(Templates.ColumnLine, s, 2, 3));
            Assert.Equal(Plots.Area, Templates.PlotOf(Templates.AreaLine, s, 0, 2));
            Assert.Equal(Plots.Line, Templates.PlotOf(Templates.AreaLine, s, 1, 2));
            Assert.Equal(Plots.Area, Templates.PlotOf(Templates.Column, new SeriesSpec { Plot = Plots.Area }, 0, 1));
            Assert.Equal(Plots.Line, Templates.PlotOf(Templates.Column, new SeriesSpec { Plot = null, Line = true }, 0, 2));
        }
    }
}
