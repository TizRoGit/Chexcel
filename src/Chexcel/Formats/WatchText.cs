using System;
using System.Globalization;
using Chexcel.Formula;

namespace Chexcel.Formats
{
    /// <summary>SuperWatch text and layout rules (no Excel calls, so they can be tested).</summary>
    public static class WatchText
    {
        /// <summary>
        /// The row of the period header for a cell: the nearest timeline row above it (years, periods or dates in equal
        /// steps) that has a number in the cell's column. Rows and columns are 1-based in the block; the cell sits just
        /// below the block's last row, in column <paramref name="col"/>. 0 if there is none.
        /// </summary>
        public static int TimelineRow(int rows, int cols, Func<int, int, object> value, int col)
        {
            for (int r = rows; r >= 1; r--)
                if (value(r, col) is double && DeltaLayout.IsTimeline(r, cols, value)) return r;
            return 0;
        }

        /// <summary>
        /// A column heading when there is no timeline: the nearest text above the cell in its column, unless a number
        /// comes first (then the cell is in a column of figures with no heading). 0 if there is none.
        /// </summary>
        public static int HeadingRow(int rows, Func<int, int, object> value, int col)
        {
            for (int r = rows; r >= 1; r--)
            {
                var v = value(r, col);
                if (v is string s && s.Trim().Length > 0) return r;
                if (v is double || v is bool) return 0;
            }
            return 0;
        }

        /// <summary>Change as a share of the baseline, e.g. "+2.1%". Null when the baseline is zero.</summary>
        public static string Percent(double baseline, double current)
        {
            if (baseline == 0 || double.IsNaN(baseline) || double.IsNaN(current)) return null;
            double p = (current - baseline) / Math.Abs(baseline);
            if (p == 0) return null;
            // Past +1,000% a multiple reads better: "12.5×".
            if (p >= 10) return (current / baseline).ToString("#,##0.0", CultureInfo.InvariantCulture) + "×";
            return (p > 0 ? "+" : "−") + Math.Abs(p * 100).ToString("#,##0.0", CultureInfo.InvariantCulture) + "%";
        }

        /// <summary>A change in a date cell, in days: "+31 days", "−1 day".</summary>
        public static string Days(double baseline, double current)
        {
            double d = Math.Round(current - baseline, 2);
            if (d == 0) return null;
            string n = Math.Abs(d) == Math.Floor(Math.Abs(d)) ? Math.Abs(d).ToString("#,##0", CultureInfo.InvariantCulture) : Math.Abs(d).ToString("#,##0.##", CultureInfo.InvariantCulture);
            return (d > 0 ? "+" : "−") + n + (Math.Abs(d) == 1 ? " day" : " days");
        }

        /// <summary>Signs a formatted difference: "+1,250" for a rise, the number format's own minus or brackets for a fall.</summary>
        public static string Signed(double delta, string formatted)
        {
            if (string.IsNullOrEmpty(formatted)) return formatted;
            if (delta > 0 && !formatted.StartsWith("+", StringComparison.Ordinal)) return "+" + formatted;
            if (delta < 0 && !formatted.StartsWith("-", StringComparison.Ordinal) && !formatted.StartsWith("(", StringComparison.Ordinal) && !formatted.StartsWith("−", StringComparison.Ordinal))
                return "−" + formatted;
            return formatted;
        }

        /// <summary>Two values count as the same when they differ only by floating-point noise.</summary>
        public static bool Same(double a, double b) => a == b || Math.Abs(a - b) <= 1e-9 * Math.Max(1, Math.Max(Math.Abs(a), Math.Abs(b)));
    }
}
