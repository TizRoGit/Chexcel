using System;
using System.Text;

namespace Chexcel.Formula
{
    public enum AreaKind { Cell, Range, Columns, Rows }

    /// <summary>A rectangular A1 area. Rows/columns are 1-based. Whole columns/rows use the sheet limits.</summary>
    public struct A1Area : IEquatable<A1Area>
    {
        public const int MaxRow = 1048576;
        public const int MaxCol = 16384;

        public AreaKind Kind;
        public int Row1, Col1, Row2, Col2;
        public bool AbsRow1, AbsCol1, AbsRow2, AbsCol2;

        public bool IsSingleCell => Row1 == Row2 && Col1 == Col2;
        public long CellCount => (long)(Row2 - Row1 + 1) * (Col2 - Col1 + 1);
        public int Rows => Row2 - Row1 + 1;
        public int Cols => Col2 - Col1 + 1;

        public static A1Area FromCell(int row, int col) =>
            new A1Area { Kind = AreaKind.Cell, Row1 = row, Col1 = col, Row2 = row, Col2 = col };

        public static A1Area FromRange(int r1, int c1, int r2, int c2) => new A1Area
        {
            Kind = r1 == r2 && c1 == c2 ? AreaKind.Cell : AreaKind.Range,
            Row1 = Math.Min(r1, r2), Col1 = Math.Min(c1, c2), Row2 = Math.Max(r1, r2), Col2 = Math.Max(c1, c2),
        };

        public bool Contains(int row, int col) => row >= Row1 && row <= Row2 && col >= Col1 && col <= Col2;

        public bool Intersects(A1Area o) => Row1 <= o.Row2 && o.Row1 <= Row2 && Col1 <= o.Col2 && o.Col1 <= Col2;

        /// <summary>Relative (no $) address, e.g. "B2", "B2:D9", "A:C", "3:5".</summary>
        public string ToAddress(bool withDollars = false)
        {
            var sb = new StringBuilder();
            switch (Kind)
            {
                case AreaKind.Columns:
                    sb.Append(Abs(withDollars && AbsCol1)).Append(ColumnName(Col1)).Append(':')
                      .Append(Abs(withDollars && AbsCol2)).Append(ColumnName(Col2));
                    break;
                case AreaKind.Rows:
                    sb.Append(Abs(withDollars && AbsRow1)).Append(Row1).Append(':')
                      .Append(Abs(withDollars && AbsRow2)).Append(Row2);
                    break;
                default:
                    sb.Append(Abs(withDollars && AbsCol1)).Append(ColumnName(Col1))
                      .Append(Abs(withDollars && AbsRow1)).Append(Row1);
                    if (!IsSingleCell || Kind == AreaKind.Range)
                        sb.Append(':').Append(Abs(withDollars && AbsCol2)).Append(ColumnName(Col2))
                          .Append(Abs(withDollars && AbsRow2)).Append(Row2);
                    break;
            }
            return sb.ToString();
        }

        private static string Abs(bool b) => b ? "$" : "";

        public static string ColumnName(int col)
        {
            var s = new StringBuilder();
            while (col > 0)
            {
                int m = (col - 1) % 26;
                s.Insert(0, (char)('A' + m));
                col = (col - 1) / 26;
            }
            return s.ToString();
        }

        /// <summary>Column letters → number; returns 0 if invalid or beyond XFD.</summary>
        public static int ColumnNumber(string letters)
        {
            if (string.IsNullOrEmpty(letters) || letters.Length > 3) return 0;
            int n = 0;
            foreach (char ch in letters)
            {
                char u = char.ToUpperInvariant(ch);
                if (u < 'A' || u > 'Z') return 0;
                n = n * 26 + (u - 'A' + 1);
            }
            return n <= MaxCol ? n : 0;
        }

        /// <summary>Parses a plain A1 address such as "$B$2", "B2:D9", "A:C", "3:5". Returns false if not an address.</summary>
        public static bool TryParse(string text, out A1Area area)
        {
            area = default;
            if (string.IsNullOrEmpty(text)) return false;
            int end = A1Scanner.ScanArea(text, 0, out area);
            return end == text.Length;
        }

        public override string ToString() => ToAddress(true);

        public bool Equals(A1Area o) => Row1 == o.Row1 && Col1 == o.Col1 && Row2 == o.Row2 && Col2 == o.Col2;
        public override bool Equals(object obj) => obj is A1Area a && Equals(a);
        public override int GetHashCode() => ((Row1 * 397 ^ Col1) * 397 ^ Row2) * 397 ^ Col2;
    }

    /// <summary>Low-level A1 scanning helpers shared by the tokenizer.</summary>
    internal static class A1Scanner
    {
        public static bool IsWordChar(char c) =>
            char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\' || c == '?';

        public static bool IsWordStart(char c) => char.IsLetter(c) || c == '_' || c == '\\';

        /// <summary>
        /// Scans an A1 area at position i: cell, cell:cell, col:col or row:row.
        /// Returns the end index, or -1 if there is no valid area. The character after the area must not
        /// continue a word or start a call/qualifier (so "LOG10(" and "Q1Sales" are not references).
        /// </summary>
        public static int ScanArea(string s, int i, out A1Area area)
        {
            area = default;

            // cell[:cell]
            if (ScanCell(s, i, out int e1, out int r1, out int c1, out bool ar1, out bool ac1))
            {
                if (e1 < s.Length && s[e1] == ':' &&
                    ScanCell(s, e1 + 1, out int e2, out int r2, out int c2, out bool ar2, out bool ac2) && Terminates(s, e2))
                {
                    area = new A1Area
                    {
                        Kind = AreaKind.Range,
                        Row1 = Math.Min(r1, r2), Row2 = Math.Max(r1, r2),
                        Col1 = Math.Min(c1, c2), Col2 = Math.Max(c1, c2),
                        AbsRow1 = ar1, AbsCol1 = ac1, AbsRow2 = ar2, AbsCol2 = ac2,
                    };
                    return e2;
                }
                if (Terminates(s, e1))
                {
                    area = new A1Area { Kind = AreaKind.Cell, Row1 = r1, Row2 = r1, Col1 = c1, Col2 = c1, AbsRow1 = ar1, AbsCol1 = ac1, AbsRow2 = ar1, AbsCol2 = ac1 };
                    return e1;
                }
                return -1;
            }

            // col:col
            if (ScanCol(s, i, out int ce1, out int col1, out bool acol1) && ce1 < s.Length && s[ce1] == ':' &&
                ScanCol(s, ce1 + 1, out int ce2, out int col2, out bool acol2) && Terminates(s, ce2))
            {
                area = new A1Area
                {
                    Kind = AreaKind.Columns, Row1 = 1, Row2 = A1Area.MaxRow,
                    Col1 = Math.Min(col1, col2), Col2 = Math.Max(col1, col2), AbsCol1 = acol1, AbsCol2 = acol2,
                };
                return ce2;
            }

            // row:row
            if (ScanRow(s, i, out int re1, out int row1, out bool arow1) && re1 < s.Length && s[re1] == ':' &&
                ScanRow(s, re1 + 1, out int re2, out int row2, out bool arow2) && Terminates(s, re2))
            {
                area = new A1Area
                {
                    Kind = AreaKind.Rows, Col1 = 1, Col2 = A1Area.MaxCol,
                    Row1 = Math.Min(row1, row2), Row2 = Math.Max(row1, row2), AbsRow1 = arow1, AbsRow2 = arow2,
                };
                return re2;
            }
            return -1;
        }

        private static bool Terminates(string s, int e)
        {
            if (e >= s.Length) return true;
            char c = s[e];
            return !(IsWordChar(c) || c == '(' || c == '!' || c == '[' || c == '$' || c == '\'');
        }

        private static bool ScanCol(string s, int i, out int end, out int col, out bool abs)
        {
            end = i; col = 0; abs = false;
            if (end < s.Length && s[end] == '$') { abs = true; end++; }
            int ls = end;
            while (end < s.Length && end - ls < 4 && IsAsciiLetter(s[end])) end++;
            int len = end - ls;
            if (len < 1 || len > 3) return false;
            col = A1Area.ColumnNumber(s.Substring(ls, len));
            return col > 0;
        }

        private static bool ScanRow(string s, int i, out int end, out int row, out bool abs)
        {
            end = i; row = 0; abs = false;
            if (end < s.Length && s[end] == '$') { abs = true; end++; }
            int ds = end;
            while (end < s.Length && end - ds < 8 && char.IsDigit(s[end])) end++;
            int len = end - ds;
            if (len < 1 || len > 7 || s[ds] == '0') return false;
            row = int.Parse(s.Substring(ds, len));
            return row >= 1 && row <= A1Area.MaxRow;
        }

        private static bool ScanCell(string s, int i, out int end, out int row, out int col, out bool absRow, out bool absCol)
        {
            row = 0;
            absRow = false;
            if (!ScanCol(s, i, out end, out col, out absCol)) return false;
            return ScanRow(s, end, out end, out row, out absRow);
        }

        private static bool IsAsciiLetter(char c) => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
    }
}
