using System;

namespace Chexcel.Formula
{
    /// <summary>Where a Deltas sheet's delta formulas start (no Excel calls, so it can be tested).</summary>
    public static class DeltaLayout
    {
        /// <summary>The heuristic behind DeltaSheets.StartCell, on 1-based arrays (testable).</summary>
        public static (int Row, int Col) StartCell(int rows, int cols, Func<int, int, object> value, Func<int, int, bool> isFormula, int row0, int col0)
        {
            int startRow = 1;
            for (int r = 1; r <= rows; r++)
            {
                bool any = false;
                for (int c = 1; c <= cols && !any; c++) any = isFormula(r, c);
                startRow = r;
                if (any && !IsTimeline(r, cols, value)) break;
            }
            int startCol = cols + 1;
            for (int r = startRow; r <= rows; r++)
                for (int c = 1; c < startCol; c++)
                    if (isFormula(r, c) && !(value(r, c) is string)) { startCol = c; break; }
            if (startCol > cols) startCol = 1;
            return (row0 + startRow - 1, col0 + startCol - 1);
        }

        /// <summary>
        /// A timeline row: at least three whole numbers rising in equal steps that look like years (1900–2200),
        /// period numbers (starting at 0 or 1) or dates (serials, months may differ by a few days). A rising data
        /// row such as revenue doesn't count.
        /// </summary>
        public static bool IsTimeline(int r, int cols, Func<int, int, object> value)
        {
            double? first = null, prev = null, step = null;
            int n = 0;
            for (int c = 1; c <= cols; c++)
            {
                if (!(value(r, c) is double d)) continue;
                if (d != Math.Floor(d)) return false;
                if (prev is double p)
                {
                    double s = d - p;
                    if (s <= 0) return false;
                    if (step is double k && s != k && !(d > 20000 && Math.Abs(s - k) <= 3)) return false;
                    step = step ?? s;
                }
                first = first ?? d;
                prev = d;
                n++;
            }
            if (n < 3) return false;
            double f0 = first.Value, last = prev.Value;
            bool years = f0 >= 1900 && last <= 2200 && step <= 1;
            bool periods = f0 <= 1 && step == 1;
            bool dates = f0 > 20000 && step >= 1;
            return years || periods || dates;
        }    }
}