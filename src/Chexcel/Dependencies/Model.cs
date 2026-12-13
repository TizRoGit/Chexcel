using System;
using System.Collections.Generic;
using Chexcel.Formula;

namespace Chexcel.Dependencies
{
    /// <summary>One edge of a reference rectangle: absolute row/column, or an offset from the formula cell.</summary>
    public struct Bound
    {
        public bool Abs;
        public int V;

        public static Bound Absolute(int v) => new Bound { Abs = true, V = v };
        public static Bound Relative(int offset) => new Bound { Abs = false, V = offset };
        public int At(int origin) => Abs ? V : origin + V;
        public override string ToString() => Abs ? "$" + V : (V >= 0 ? "+" + V : V.ToString());
    }

    /// <summary>A reference from a formula group, in a form that applies to every cell of the group.</summary>
    public sealed class RefTemplate
    {
        public string Book;
        public string Sheet;
        /// <summary>Last sheet of a 3-D reference, else null.</summary>
        public string SheetLast;
        public Bound R1, R2, C1, C2;

        public A1Area AreaFor(int row, int col)
        {
            int r1 = R1.At(row), r2 = R2.At(row), c1 = C1.At(col), c2 = C2.At(col);
            return A1Area.FromRange(r1, c1, r2, c2);
        }
    }

    /// <summary>A horizontal run of cells in one row: [C1, C2].</summary>
    public struct Run
    {
        public int Row, C1, C2;
        public override string ToString() => $"R{Row}C{C1}:C{C2}";
    }

    /// <summary>All cells of one sheet that share the same R1C1 formula.</summary>
    public sealed class FormulaGroup
    {
        public int Id;
        public string Book, Sheet;
        public string Key;          // R1C1 formula
        public int RepRow, RepCol;  // representative cell
        public string RepFormula;   // A1 formula of the representative
        public readonly List<Run> Runs = new List<Run>();
        public int Cells;
        public readonly List<RefTemplate> Refs = new List<RefTemplate>();
        /// <summary>Defined names used: (sheet/workbook qualifier as written or null, name).</summary>
        public readonly List<(string Qualifier, string Name)> Names = new List<(string, string)>();
        /// <summary>Contains OFFSET/INDIRECT/spill references whose targets are only known at run time.</summary>
        public bool Dynamic;
        public bool ParseFailed;

        public int MinRow => Runs.Count > 0 ? Runs[0].Row : 0;
        public int MaxRow => Runs.Count > 0 ? Runs[Runs.Count - 1].Row : 0;

        public IEnumerable<(int Row, int Col)> AllCells()
        {
            foreach (var run in Runs)
                for (int c = run.C1; c <= run.C2; c++)
                    yield return (run.Row, c);
        }
    }

    public sealed class NameDef
    {
        public string Book;
        /// <summary>Sheet the name is local to, or null for workbook scope.</summary>
        public string Scope;
        public string Name;
        public string RefersTo;
        /// <summary>Current target(s) resolved by Excel (for dynamic names such as OFFSET-based ranges).</summary>
        public List<(string Sheet, A1Area Area)> Current;
    }

    public sealed class TableDef
    {
        public string Book, Sheet, Name;
        public int HeaderRow;   // 0 if no header row
        public int FirstRow, LastRow; // data body rows (FirstRow > LastRow if empty)
        public int TotalsRow;   // 0 if none
        public int FirstCol;
        public List<string> Columns = new List<string>();
        public int LastCol => FirstCol + Columns.Count - 1;
        public int TopRow => HeaderRow > 0 ? HeaderRow : FirstRow;
        public int BottomRow => TotalsRow > 0 ? TotalsRow : LastRow;
    }

    /// <summary>A cell that depends on the queried area.</summary>
    public sealed class DependentHit
    {
        public string Book, Sheet;
        public int Row, Col;
        public int GroupId;
        /// <summary>Defined name the dependency goes through, or null for a direct reference.</summary>
        public string Via;
        public bool IsDynamic;
        public override string ToString() => $"[{Book}]{Sheet}!{A1Area.ColumnName(Col)}{Row}" + (Via != null ? " via " + Via : "");
    }

    /// <summary>A target resolved at run time for a dynamic reference (OFFSET/INDIRECT/spill).</summary>
    public struct DynamicEdge
    {
        public string Book, Sheet;   // dependent cell
        public int Row, Col;
        public string TBook, TSheet; // target
        public A1Area Area;
    }

    /// <summary>What one formula cell refers to (see DependencyIndex.Precedents).</summary>
    public sealed class CellPrecedents
    {
        public FormulaGroup Group;
        public readonly List<(string Book, string Sheet, A1Area Area)> Areas = new List<(string, string, A1Area)>();
        /// <summary>Defined names that hold a value or expression with no cell reference (=0.25): inputs in themselves.</summary>
        public readonly List<NameDef> ValueNames = new List<NameDef>();
        /// <summary>Names the formula uses that the workbook doesn't define.</summary>
        public readonly List<string> UnknownNames = new List<string>();
        /// <summary>An OFFSET / INDIRECT reference whose run-time target isn't known.</summary>
        public bool Unresolved;
    }

    /// <summary>One bit per cell of a rectangle: whether the cell is referenced.</summary>
    public sealed class CellMask
    {
        private readonly System.Collections.BitArray _bits;
        public A1Area Bounds { get; }

        public CellMask(A1Area bounds)
        {
            Bounds = bounds;
            long n = (long)bounds.Rows * bounds.Cols;
            _bits = new System.Collections.BitArray((int)Math.Min(n, int.MaxValue - 1));
        }

        public bool Get(int row, int col)
        {
            if (!Bounds.Contains(row, col)) return false;
            return _bits[(row - Bounds.Row1) * Bounds.Cols + (col - Bounds.Col1)];
        }

        internal void Mark(A1Area a)
        {
            int r1 = Math.Max(a.Row1, Bounds.Row1), r2 = Math.Min(a.Row2, Bounds.Row2);
            int c1 = Math.Max(a.Col1, Bounds.Col1), c2 = Math.Min(a.Col2, Bounds.Col2);
            for (int r = r1; r <= r2; r++)
            {
                int baseIdx = (r - Bounds.Row1) * Bounds.Cols - Bounds.Col1;
                for (int c = c1; c <= c2; c++) _bits[baseIdx + c] = true;
            }
        }
    }

    internal static class Keys
    {
        public static string Sheet(string book, string sheet) => (book ?? "").ToUpperInvariant() + "|" + (sheet ?? "").ToUpperInvariant();
        public static string Name(string book, string scope, string name) =>
            (book ?? "").ToUpperInvariant() + "|" + (scope ?? "").ToUpperInvariant() + "|" + (name ?? "").ToUpperInvariant();
    }
}
