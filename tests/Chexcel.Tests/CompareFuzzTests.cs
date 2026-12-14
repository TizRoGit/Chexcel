using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Chexcel.Compare;
using Xunit;
using Xunit.Abstractions;

namespace Chexcel.Tests
{
    /// <summary>
    /// Random sheets with known edits: Compare must report every edit, in the right place and of the right kind, and
    /// nothing else. Rows carry a unique label in column A; formulas use absolute columns (RC2), which a simulated
    /// column insert or delete renumbers the way Excel does.
    /// </summary>
    public class CompareFuzzTests
    {
        private readonly ITestOutputHelper _out;
        public CompareFuzzTests(ITestOutputHelper o) => _out = o;

        private sealed class Cell { public string F; public object V; public Cell Copy() => new Cell { F = F, V = V }; }
        private sealed class Row { public string Id; public List<Cell> Cells; }

        private static SheetContent ToSheet(List<Row> rows, int cols)
        {
            var s = new SheetContent { Name = "S", Formulas = new string[rows.Count, cols], Values = new object[rows.Count, cols] };
            for (int i = 0; i < rows.Count; i++)
                for (int j = 0; j < cols; j++)
                {
                    var c = j < rows[i].Cells.Count ? rows[i].Cells[j] : null;
                    s.Formulas[i, j] = c?.F; s.Values[i, j] = c?.V;
                }
            return s;
        }

        private static string RenumberCols(string f, Func<int, int> map) =>
            f == null ? null : Regex.Replace(f, @"C(\d+)", m => "C" + map(int.Parse(m.Groups[1].Value)));

        [Fact]
        public void Random_edits_are_reported_exactly()
        {
            int failures = 0;
            for (int seed = 1; seed <= 5000; seed++)
            {
                var rnd = new Random(seed);
                int nRows = rnd.Next(6, 30), nCols = rnd.Next(5, 10);
                var a = new List<Row>();
                for (int i = 0; i < nRows; i++)
                {
                    var r = new Row { Id = "Line " + i, Cells = new List<Cell> { new Cell { V = "Line " + i } } };
                    for (int j = 1; j < nCols; j++)
                    {
                        int k = rnd.Next(10);
                        if (k < 2) r.Cells.Add(new Cell());
                        else if (k < 6) r.Cells.Add(new Cell { V = (double)rnd.Next(1, 1000) });
                        else r.Cells.Add(new Cell { F = j == 1 ? "=RC2" : "=RC2*" + rnd.Next(2, 9) + (j > 2 ? "+RC3" : ""), V = (double)rnd.Next(1, 1000) });
                    }
                    a.Add(r);
                }
                if (nCols > 2) foreach (var r in a) if (r.Cells[2].F != null && r.Cells[2].F.Contains("RC3")) r.Cells[2].F = "=RC2*2"; // no self reference

                // ---- edits, with what Compare should say: (row id, column in B or A, kind)
                var b = a.Select(r => new Row { Id = r.Id, Cells = r.Cells.Select(c => c.Copy()).ToList() }).ToList();
                var expectCells = new HashSet<(string Id, int Col, DiffKind Kind)>();
                var expectRows = new HashSet<(string Id, DiffKind Kind)>();
                var expectCols = new HashSet<(int Col, DiffKind Kind)>();
                var touched = new HashSet<string>();
                int edits = rnd.Next(1, 5);
                for (int e = 0; e < edits; e++)
                {
                    var r = b[rnd.Next(b.Count)];
                    if (touched.Contains(r.Id)) continue;
                    int j = rnd.Next(1, nCols);
                    var c = r.Cells[j];
                    if (c.F == null && c.V == null) { c.V = 5.0; expectCells.Add((r.Id, j + 1, DiffKind.Added)); }
                    else if (c.F == null) { if (rnd.Next(2) == 0) { c.V = (double)c.V + 1; expectCells.Add((r.Id, j + 1, DiffKind.InputChanged)); } else { c.F = "=RC2+1"; expectCells.Add((r.Id, j + 1, j == 1 ? DiffKind.ValueToFormula : DiffKind.ValueToFormula)); } }
                    else
                    {
                        int k = rnd.Next(3);
                        if (k == 0) { c.F = c.F + "+1"; expectCells.Add((r.Id, j + 1, DiffKind.FormulaChanged)); }
                        else if (k == 1) { c.F = null; expectCells.Add((r.Id, j + 1, DiffKind.FormulaToValue)); }
                        else { c.F = null; c.V = null; expectCells.Add((r.Id, j + 1, DiffKind.Removed)); }
                    }
                    if (j == 1 && c.F == "=RC2+1") { c.F = "=RC3+1"; }
                    touched.Add(r.Id);
                }
                // row structure
                int structural = rnd.Next(4);
                if (structural == 1 || structural == 3)
                {
                    int at = rnd.Next(b.Count + 1);
                    var nr = new Row { Id = "New " + seed, Cells = new List<Cell> { new Cell { V = "New " + seed } } };
                    for (int j = 1; j < nCols; j++) nr.Cells.Add(new Cell { V = (double)(7000 + j) });
                    b.Insert(at, nr);
                    expectRows.Add((nr.Id, DiffKind.RowInserted));
                }
                if (structural == 2 || structural == 3)
                {
                    var victims = b.Where(r => !touched.Contains(r.Id) && !r.Id.StartsWith("New")).ToList();
                    if (victims.Count > 3)
                    {
                        var v = victims[rnd.Next(victims.Count)];
                        b.Remove(v);
                        expectRows.Add((v.Id, DiffKind.RowDeleted));
                    }
                }
                int bCols = nCols;
                if (rnd.Next(4) == 0 && nCols > 4)
                {
                    // insert an input column after column 3: formulas referencing columns > 3 renumber (none do), C2/C3 stay.
                    int at = 3; // 0-based position → new column D
                    foreach (var r in b) r.Cells.Insert(at, new Cell { V = r.Id.StartsWith("Line") ? (object)(double)(9000 + int.Parse(r.Id.Substring(5))) : 1.0 });
                    foreach (var r in b) foreach (var c in r.Cells) c.F = RenumberCols(c.F, col => col > at ? col + 1 : col);
                    bCols++;
                    expectCols.Add((at + 1, DiffKind.ColumnInserted));
                    // cell expectations to the right of the new column move one column right
                    expectCells = new HashSet<(string, int, DiffKind)>(expectCells.Select(x => (x.Item1, x.Item2 > at ? x.Item2 + 1 : x.Item2, x.Item3)));
                }

                var A = ToSheet(a, nCols); var B = ToSheet(b, bCols);
                var diffs = SheetDiff.Compare(A, B, includeResults: false);

                // ---- check
                var problems = new List<string>();
                string IdA(int row) => row >= 1 && row <= a.Count ? a[row - 1].Id : "?";
                string IdB(int row) => row >= 1 && row <= b.Count ? b[row - 1].Id : "?";
                var gotCells = new HashSet<(string, int, DiffKind)>();
                var gotRows = new HashSet<(string, DiffKind)>();
                var gotCols = new HashSet<(int, DiffKind)>();
                foreach (var d in diffs)
                {
                    if (d.IsColumn) { for (int c = d.Col1; c <= d.Col2; c++) gotCols.Add((c, d.Kind)); continue; }
                    if (d.Kind == DiffKind.RowInserted) { gotRows.Add((IdB(d.RowB), d.Kind)); continue; }
                    if (d.Kind == DiffKind.RowDeleted) { gotRows.Add((IdA(d.RowA), d.Kind)); continue; }
                    if (d.Kind == DiffKind.RowMoved) { gotRows.Add((IdB(d.RowB), d.Kind)); continue; }
                    string id = IdB(d.RowB);
                    if (id != IdA(d.RowA)) problems.Add($"cell diff pairs different rows: {IdA(d.RowA)} with {id}");
                    for (int c = d.Col1; c <= d.Col2; c++) gotCells.Add((id, c, d.Kind));
                }
                foreach (var x in expectCells.Except(gotCells)) problems.Add($"missed {x}");
                foreach (var x in gotCells.Except(expectCells)) problems.Add($"extra {x}");
                foreach (var x in expectRows.Except(gotRows)) problems.Add($"missed {x}");
                foreach (var x in gotRows.Except(expectRows)) problems.Add($"extra {x}");
                foreach (var x in expectCols.Except(gotCols)) problems.Add($"missed column {x}");
                foreach (var x in gotCols.Except(expectCols)) problems.Add($"extra column {x}");
                if (problems.Count > 0 && failures++ < 12)
                    _out.WriteLine($"seed {seed} ({nRows}x{nCols}, structural {structural}, cols {bCols}): " + string.Join("; ", problems.Take(6)));
            }
            Assert.Equal(0, failures);
        }
    }
}
