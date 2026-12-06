using System;
using System.Collections.Generic;
using System.Globalization;

namespace Chexcel.Formats
{
    /// <summary>How to show numbers that have no cell format of their own (parts of a formula, simplified constants).</summary>
    public static class ValueHints
    {
        /// <summary>Functions that return a date serial number.</summary>
        private static readonly HashSet<string> DateFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "DATE", "DATEVALUE", "EDATE", "EOMONTH", "TODAY", "WORKDAY", "WORKDAY.INTL",
        };

        /// <summary>Used for a date when the formula's own cell has no date format.</summary>
        public const string DefaultDateFormat = "dd-mmm-yy";

        // 1 Jan 1950 to 31 Dec 2200: a whole number in this range inside a date cell's formula is taken as a date.
        private const double FirstDate = 18264, LastDate = 110962;

        /// <summary>
        /// The number format for part of a formula, or null for general formatting.
        /// <paramref name="function"/> is the part's function name (null for operators and the like);
        /// <paramref name="cellFormat"/> and <paramref name="cellValue"/> belong to the cell whose formula it is.
        /// </summary>
        public static string FormatFor(string function, double value, string cellFormat, double? cellValue)
        {
            bool cellIsDate = NumberFormats.IsDate(cellFormat);
            if (function != null && DateFunctions.Contains(function)) return cellIsDate ? cellFormat : DefaultDateFormat;
            if (string.IsNullOrEmpty(cellFormat) || cellFormat.Equals("General", StringComparison.OrdinalIgnoreCase) ||
                cellFormat.StartsWith(";;", StringComparison.Ordinal))
                return null;
            // The part that gives the cell its value (e.g. the IF branch in use) reads like the cell.
            if (cellValue is double cv && Math.Abs(value - cv) <= 1e-9 * Math.Max(1, Math.Abs(cv))) return cellFormat;
            if (cellIsDate && value >= FirstDate && value <= LastDate && value == Math.Floor(value)) return cellFormat;
            return null;
        }

        /// <summary>
        /// A number rounded for reading, as formula text (invariant culture, no thousands separators): whole numbers
        /// as they are, 2 decimals from 1 up, 4 below 1, and 4 significant figures below 0.01.
        /// </summary>
        public static string Readable(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return d.ToString(CultureInfo.InvariantCulture);
            if (d == 0) return "0";
            double a = Math.Abs(d);
            if (a >= 1e15) return d.ToString("G15", CultureInfo.InvariantCulture);
            if (Math.Abs(d - Math.Round(d)) <= 1e-9 * Math.Max(1, a)) return Math.Round(d).ToString("0", CultureInfo.InvariantCulture);
            if (a >= 1) return d.ToString("0.##", CultureInfo.InvariantCulture);
            if (a >= 0.01) return d.ToString("0.####", CultureInfo.InvariantCulture);
            return d.ToString("G4", CultureInfo.InvariantCulture);
        }
    }
}
