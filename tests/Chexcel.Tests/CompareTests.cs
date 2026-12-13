using System;
using System.Linq;
using Chexcel.Compare;
using Xunit;

namespace Chexcel.Tests
{
    public class CompareTests
    {
        /// <summary>Builds a sheet from rows of cells; a cell starting with "=" is a formula (its value is "f").</summary>
        private static SheetContent Sheet(params string[][] rows)
        {
            int n = rows.Length, m = rows.Max(r => r.Length);
            var s = new SheetContent { Name = "S", Formulas = new string[n, m], Values = new object[n, m] };
            for (int i = 0; i < n; i++)
                for (int j = 0; j < rows[i].Length; j++)
                {
                    var t = rows[i][j];
                    if (t == null) continue;
                    if (t.StartsWith("=")) { s.Formulas[i, j] = t; s.Values[i, j] = 1.0; }
                    else if (double.TryParse(t, out var d)) s.Values[i, j] = d;
                    else s.Values[i, j] = t;
                }
            return s;
        }

        private static string[] R(params string[] cells) => cells;

        [Fact]
        public void IdenticalSheetsHaveNoDiffs()
        {
            var a = Sheet(R("Rev", "10", "=R[0]C[-1]*2"), R("Cost", "5", "=R[0]C[-1]*2"));
            var b = Sheet(R("Rev", "10", "=R[0]C[-1]*2"), R("Cost", "5", "=R[0]C[-1]*2"));
            Assert.Empty(SheetDiff.Compare(a, b));
        }

        [Fact]
        public void InsertedRowDoesNotShiftEverythingElse()
        {
            var a = Sheet(R("Rev", "10"), R("Cost", "5"), R("Tax", "2"));
            var b = Sheet(R("Rev", "10"), R("Opex", "3"), R("Cost", "5"), R("Tax", "2"));
            var d = SheetDiff.Compare(a, b);
            Assert.Single(d);
            Assert.Equal(DiffKind.RowInserted, d[0].Kind);
            Assert.Equal(2, d[0].RowB);
        }

        [Fact]
        public void A_row_cut_and_inserted_elsewhere_is_one_move()
        {
            var a = Sheet(R("Rev", "10"), R("Insurance", "4"), R("Cost", "5"), R("Rates", "2"), R("Tax", "1"));
            var b = Sheet(R("Rev", "10"), R("Cost", "5"), R("Rates", "2"), R("Insurance", "4"), R("Tax", "1"));
            var d = SheetDiff.Compare(a, b);
            Assert.Single(d);
            Assert.Equal(DiffKind.RowMoved, d[0].Kind);
            Assert.Equal(2, d[0].RowA);
            Assert.Equal(4, d[0].RowB);
        }

        [Fact]
        public void A_formula_edited_on_a_moved_row_also_shows_in_the_original_rows()
        {
            // Row 2 inserted; the formula in row 3 (was row 2) now points two rows up instead of one.
            var a = Sheet(R("Rev", "10"), R("Cost", "=R[-1]C*2"));
            var b = Sheet(R("Rev", "10"), R("New", "3"), R("Cost", "=R[-1]C*2"));
            var d = SheetDiff.Compare(a, b);
            var f = d.Single(x => x.Kind == DiffKind.FormulaChanged);
            Assert.Equal("=R[-1]C*2", f.Before);
            Assert.Equal("=R[-1]C*2", f.After);              // as written in the revised sheet: looks the same
            Assert.Null(f.AfterAsOriginal);                  // it points at the inserted row, which the original lacks
        }

        [Fact]
        public void A_formula_edited_below_an_inserted_row_shows_the_edit_in_the_original_rows()
        {
            // Row 2 inserted; the Cost formula (row 3, was row 2) still points at Rev, now times 3 instead of 2.
            var a = Sheet(R("Rev", "10"), R("Cost", "=R[-1]C*2"), R("Tax", "4"));
            var b = Sheet(R("Rev", "10"), R("New", "3"), R("Cost", "=R[-2]C*3"), R("Tax", "4"));
            var f = SheetDiff.Compare(a, b).Single(x => x.Kind == DiffKind.FormulaChanged);
            Assert.Equal("=R[-2]C*3", f.After);
            Assert.Equal("=R[-1]C*3", f.AfterAsOriginal);   // same reference as before: only the *3 changed
        }

        [Fact]
        public void Names_that_only_moved_with_their_rows_are_not_changes()
        {
            var a = new System.Collections.Generic.Dictionary<string, string> { ["Rate"] = "=Inputs!R5C5", ["Fee"] = "=Inputs!R6C5", ["Old"] = "=Inputs!R7C5" };
            var b = new System.Collections.Generic.Dictionary<string, string> { ["Rate"] = "=Inputs!R6C5", ["Fee"] = "=Inputs!#REF!", ["New"] = "=Inputs!R9C5" };
            // A row was inserted at 5 on Inputs: revised row r is original row r - 1 from row 6 on.
            var list = SheetDiff.CompareNames(a, b, (sheet, row) => sheet == "Inputs" && row >= 6 ? row - 1 : row);
            Assert.DoesNotContain(list, x => x.Name == "Rate");
            Assert.Contains(list, x => x.Name == "Fee" && x.B == "=Inputs!#REF!");
            Assert.Contains(list, x => x.Name == "Old" && x.B == null);
            Assert.Contains(list, x => x.Name == "New" && x.A == null);
        }

        [Fact]
        public void A_formula_edited_on_a_row_that_moved_is_given_at_the_original_cell()
        {
            // Row 1 inserted above everything: Cost moves from row 2 to 3, and *2 became *3.
            var a = Sheet(R("Rev", "10"), R("Cost", "=R[-1]C*2"));
            var b = Sheet(R("New", "3"), R("Rev", "10"), R("Cost", "=R[-1]C*3"));
            var f = SheetDiff.Compare(a, b).Single(x => x.Kind == DiffKind.FormulaChanged);
            Assert.Equal(2, f.RowA);
            Assert.Equal(3, f.RowB);
            Assert.Equal("=R[-1]C*3", f.AfterAsOriginal);   // shown at row 2, so its A1 form lines up with Before
        }

        [Fact]
        public void Names_that_only_moved_with_an_inserted_column_are_not_changes()
        {
            var a = new System.Collections.Generic.Dictionary<string, string> { ["Count"] = "=Inputs!R4C19" };
            var b = new System.Collections.Generic.Dictionary<string, string> { ["Count"] = "=Inputs!R4C20" };
            var list = SheetDiff.CompareNames(a, b, (s, r) => r, (s, c) => s == "Inputs" && c >= 9 ? c - 1 : c);
            Assert.Empty(list);
        }

        [Theory]
        [InlineData("=-IF(I201>0,(I202+I203)*I$98/I201,0)", "=-IF(I201>0,(I202+I203)*I$98/I200,0)", "I201 → I200")]
        [InlineData("=SUM(I19:IN19)", "=SUM(I19:IM19)", "I19:IN19 → I19:IM19")]
        [InlineData("=$E112*AH113*AH114", "=$E112*AH113*AH114*1.05", "added *1.05")]
        [InlineData("=A1+B1+C1", "=A1+C1", "removed B1+")]
        [InlineData("=Workings!I239", "=Workings!I238", "Workings!I239 → Workings!I238")]
        [InlineData("=A1", "=A1", null)]
        public void Formula_delta_names_the_edit(string before, string after, string expected) =>
            Assert.Equal(expected, SheetDiff.FormulaDelta(before, after));

        [Fact]
        public void Summary_counts_read_as_English()
        {
            Assert.Equal("1 formula changed", SheetDiff.Describe(DiffKind.FormulaChanged, 1));
            Assert.Equal("242 formulas changed", SheetDiff.Describe(DiffKind.FormulaChanged, 242));
            Assert.Equal("3,205 results changed", SheetDiff.Describe(DiffKind.ResultChanged, 3205));
            Assert.Equal("2 rows inserted", SheetDiff.Describe(DiffKind.RowInserted, 2));
            Assert.Equal("4 added", SheetDiff.Describe(DiffKind.Added, 4));
        }

        [Fact]
        public void DeletedRowDetected()
        {
            var a = Sheet(R("Rev", "10"), R("Opex", "3"), R("Cost", "5"));
            var b = Sheet(R("Rev", "10"), R("Cost", "5"));
            var d = SheetDiff.Compare(a, b);
            Assert.Single(d);
            Assert.Equal(DiffKind.RowDeleted, d[0].Kind);
            Assert.Equal(2, d[0].RowA);
        }

        [Fact]
        public void ChangedCellsAreClassifiedAndRunsGrouped()
        {
            var a = Sheet(R("Rev", "10", "=RC[-1]*2", "=RC[-1]*2", "=RC[-1]*2"), R("Rate", "5", "6"));
            var b = Sheet(R("Rev", "10", "=RC[-1]*3", "=RC[-1]*3", "=RC[-1]*2"), R("Rate", "5", "=RC[-1]"));
            var d = SheetDiff.Compare(a, b);
            var f = d.Single(x => x.Kind == DiffKind.FormulaChanged);
            Assert.Equal(3, f.Col1);
            Assert.Equal(4, f.Col2);
            Assert.Equal("=RC[-1]*2", f.Before);
            Assert.Equal("=RC[-1]*3", f.After);
            Assert.Contains(d, x => x.Kind == DiffKind.ValueToFormula && x.RowA == 2 && x.Col1 == 3);
        }

        [Fact]
        public void InputChangeAndResultChange()
        {
            var a = Sheet(R("Rate", "5"), R("Out", "=R[-1]C"));
            var b = Sheet(R("Rate", "6"), R("Out", "=R[-1]C"));
            b.Values[1, 1] = 2.0; // result moved
            var d = SheetDiff.Compare(a, b);
            Assert.Contains(d, x => x.Kind == DiffKind.InputChanged && x.Before == "5" && x.After == "6");
            Assert.Contains(d, x => x.Kind == DiffKind.ResultChanged);
            Assert.DoesNotContain(SheetDiff.Compare(a, b, includeResults: false), x => x.Kind == DiffKind.ResultChanged);
        }

        [Fact]
        public void AddedAndRemovedCells()
        {
            var a = Sheet(R("A", "1", null));
            var b = Sheet(R("A", null, "2"));
            var d = SheetDiff.Compare(a, b);
            Assert.Contains(d, x => x.Kind == DiffKind.Removed && x.Col1 == 2);
            Assert.Contains(d, x => x.Kind == DiffKind.Added && x.Col1 == 3);
        }

        [Fact]
        public void InsertedRowDoesNotFlagMovedReferences()
        {
            // Row 3 refers to absolute row 1 and relatively to the row above; inserting a row at 2 moves both.
            var a = Sheet(R("Start", "10"), R("Growth", "2"), R("Out", "=R1C2*R[-1]C"), R("Total", "=SUM(R1C2:R3C2)"));
            var b = Sheet(R("Start", "10"), R("New", "5"), R("Growth", "2"), R("Out", "=R1C2*R[-1]C"), R("Total", "=SUM(R1C2:R4C2)"));
            var d = SheetDiff.Compare(a, b, includeResults: false);
            Assert.Single(d);
            Assert.Equal(DiffKind.RowInserted, d[0].Kind);
        }

        [Fact]
        public void RealChangeAfterInsertedRowIsStillReported()
        {
            var a = Sheet(R("Start", "10"), R("Out", "=R1C2*2"));
            var b = Sheet(R("New", "5"), R("Start", "10"), R("Out", "=R2C2*3"));
            var d = SheetDiff.Compare(a, b, includeResults: false);
            Assert.Contains(d, x => x.Kind == DiffKind.RowInserted && x.RowB == 1);
            var f = Assert.Single(d, x => x.Kind == DiffKind.FormulaChanged);
            Assert.Equal(3, f.RowB);
            Assert.Equal(2, f.RowA);
        }

        [Fact]
        public void TranslateLeavesStringsAndFunctionNamesAlone()
        {
            var map = new System.Collections.Generic.Dictionary<int, int> { [5] = 4, [6] = 5, [2] = 2 };
            string t = SheetDiff.Translate("=ROUND(R6C2,0)&\"R6C2\"&'Other R'!R6C1", 6, (s, r) => s == null ? SheetDiff.MapRow(map, r) : r);
            Assert.Equal("=ROUND(R5C2,0)&\"R6C2\"&'Other R'!R6C1", t);
        }

        [Fact]
        public void TranslateMapsBothEndsOfAnotherSheetsRange()
        {
            // Workings had a row inserted at 9: its rows 10+ are rows 9+ in the original. This sheet did not move.
            Func<string, int, int?> resolve = (s, r) => s == "Workings" ? (r >= 10 ? r - 1 : r) : r;
            string t = SheetDiff.Translate("=SUMIF(Workings!R20C9:R20C248,RC8,Workings!R128C9:R128C248)", 59, resolve);
            Assert.Equal("=SUMIF(Workings!R19C9:R19C248,RC8,Workings!R127C9:R127C248)", t);
            // A same-sheet range after the cross-sheet one still uses this sheet's rows.
            string u = SheetDiff.Translate("=SUM(Workings!R20C1:R20C2)+SUM(R20C1:R21C1)", 59, resolve);
            Assert.Equal("=SUM(Workings!R19C1:R19C2)+SUM(R20C1:R21C1)", u);
        }

        [Fact]
        public void InsertedColumnDoesNotShiftEverythingElse()
        {
            // A 2027 column inserted between 2026 and 2028; the totals refer across it.
            var a = Sheet(R("Item", "2026", "2028", "Total"), R("Rev", "10", "12", "=RC[-2]+RC[-1]"), R("Cost", "5", "6", "=RC[-2]+RC[-1]"));
            var b = Sheet(R("Item", "2026", "2027", "2028", "Total"), R("Rev", "10", "11", "12", "=RC[-3]+RC[-1]"), R("Cost", "5", "7", "6", "=RC[-3]+RC[-1]"));
            var d = SheetDiff.Compare(a, b, includeResults: false);
            var col = Assert.Single(d);
            Assert.Equal(DiffKind.ColumnInserted, col.Kind);
            Assert.Equal(3, col.Col1);
            Assert.Equal("2027", col.After);
        }

        [Fact]
        public void DeletedColumnAndRealChangeAfterIt()
        {
            var a = Sheet(R("Item", "Old", "2026", "2027"), R("Rev", "1", "10", "11"), R("Cost", "2", "5", "6"));
            var b = Sheet(R("Item", "2026", "2027"), R("Rev", "10", "99"), R("Cost", "5", "6"));
            var d = SheetDiff.Compare(a, b);
            Assert.Contains(d, x => x.Kind == DiffKind.ColumnDeleted && x.Col1 == 2 && x.Before == "Old");
            var c = Assert.Single(d, x => x.Kind == DiffKind.InputChanged);
            Assert.Equal(3, c.Col1);   // revised C3
            Assert.Equal(4, c.ColA1);  // original D2
            Assert.Equal(2, d.Count);
        }

        [Fact]
        public void InsertedRowAndColumnTogether()
        {
            var a = Sheet(R("Item", "2026", "2027"), R("Rev", "10", "11"), R("Cost", "5", "6"), R("Tax", "1", "2"));
            var b = Sheet(R("Item", "Note", "2026", "2027"), R("Rev", null, "10", "11"), R("Opex", null, "3", "4"), R("Cost", null, "5", "6"), R("Tax", null, "1", "2"));
            var d = SheetDiff.Compare(a, b);
            Assert.Contains(d, x => x.Kind == DiffKind.ColumnInserted && x.Col1 == 2);
            Assert.Contains(d, x => x.Kind == DiffKind.RowInserted && x.RowB == 3);
            Assert.Equal(2, d.Count);
        }

        [Fact]
        public void TranslateColsLeavesFunctionsAndRowsAlone()
        {
            // Revised column 4 was inserted: columns 5+ are 4+ in the original.
            Func<string, int, int?> cols = (s, c) => s == null ? (c >= 5 ? c - 1 : c) : c;
            Assert.Equal("=ROUND(R2C4,0)+RC[-3]+R[1]C2&\"C9\"", SheetDiff.TranslateCols("=ROUND(R2C5,0)+RC[-4]+R[1]C2&\"C9\"", 6, cols));
            Assert.Equal("=SUM(RC2:RC[-1])", SheetDiff.TranslateCols("=SUM(RC2:RC[-1])", 6, cols));
        }

        [Fact]
        public void LookAlikeYearColumnsStayInPlace()
        {
            // Flat inputs and identical formulas across years; one year's input edited: no column moves.
            var a = Sheet(R("Item", "2026", "2027", "2028"), R("g", "0.05", "0.05", "0.05"), R("Rev", "100", "=RC[-1]*(1+R2C)", "=RC[-1]*(1+R2C)"));
            var b = Sheet(R("Item", "2026", "2027", "2028"), R("g", "0.05", "0.07", "0.05"), R("Rev", "100", "=RC[-1]*(1+R2C)", "=RC[-1]*(1+R2C)"));
            var d = SheetDiff.Compare(a, b, includeResults: false);
            var c = Assert.Single(d);
            Assert.Equal(DiffKind.InputChanged, c.Kind);
            Assert.Equal(3, c.Col1);
        }

        [Fact]
        public void EditedRowNextToInsertedRowPairsWithItself()
        {
            var a = Sheet(R("#", "Sheet"), R("1", "Inputs", "x"), R("2", "Calc", "y"));
            var b = Sheet(R("#", "Sheet"), R("New row"), R("5", "Inputs", "x"), R("2", "Calc", "y"));
            var d = SheetDiff.Compare(a, b);
            Assert.Contains(d, x => x.Kind == DiffKind.RowInserted && x.RowB == 2);
            var c = Assert.Single(d, x => x.Kind == DiffKind.InputChanged);
            Assert.Equal(3, c.RowB);
            Assert.Equal(2, c.RowA);
            Assert.Equal(2, d.Count);
        }

        [Fact]
        public void AlignmentHandlesOffsetUsedRanges()
        {
            var a = Sheet(R("Rev", "10"), R("Cost", "5"));
            var b = Sheet(R("Rev", "10"), R("Cost", "5"));
            b.Row0 = 2; // same content one row lower: shows as one inserted (blank) row being ignored + shifted rows
            var d = SheetDiff.Compare(a, b);
            Assert.All(d, x => Assert.True(x.Kind == DiffKind.RowInserted || x.Kind == DiffKind.RowDeleted));
        }
    }
}
