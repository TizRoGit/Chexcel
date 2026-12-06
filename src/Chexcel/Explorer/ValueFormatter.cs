using System;
using System.Globalization;
using System.Text;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>Formats Excel values for display. Must run on Excel's thread (uses WorksheetFunction.Text).</summary>
    internal static class ValueFormatter
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static string ErrorText(int code)
        {
            switch (code)
            {
                case -2146826288: return "#NULL!";
                case -2146826281: return "#DIV/0!";
                case -2146826273: return "#VALUE!";
                case -2146826265: return "#REF!";
                case -2146826259: return "#NAME?";
                case -2146826252: return "#NUM!";
                case -2146826246: return "#N/A";
                case -2146826245: return "#GETTING_DATA";
                case -2146826243: return "#SPILL!";
                case -2146826242: return "#CONNECT!";
                case -2146826241: return "#BLOCKED!";
                case -2146826240: return "#UNKNOWN!";
                case -2146826239: return "#FIELD!";
                case -2146826238: return "#CALC!";
                default: return "#ERR";
            }
        }

        /// <summary>Formats a scalar using a cell number format; falls back to general formatting.</summary>
        public static string Format(object v, string numberFormat)
        {
            if (v is double d && !string.IsNullOrEmpty(numberFormat) && numberFormat != "General" && !numberFormat.StartsWith(";;", StringComparison.Ordinal))
            {
                try
                {
                    var s = App.WorksheetFunction.Text(d, numberFormat);
                    if (!string.IsNullOrWhiteSpace(s)) return s.Trim();
                }
                catch
                {
                    // Some formats (e.g. with fill characters) are rejected by TEXT; use general.
                }
            }
            return Format(v);
        }

        /// <summary>General formatting for scalars and arrays.</summary>
        public static string Format(object v)
        {
            switch (v)
            {
                case null: return "";
                case ExcelEmpty _: return "";
                case ExcelMissing _: return "";
                case DBNull _: return "";
                case double d: return Number(d);
                case bool b: return b ? "TRUE" : "FALSE";
                case int i: return ErrorText(i);              // COM returns errors as Int32 codes
                case ExcelError e: return ExcelErrorText(e);
                case string s: return s;
                case object[,] a: return ArrayText(a);
                case Excel.Range r: return RangeText(r);
                default: return Convert.ToString(v, CultureInfo.CurrentCulture);
            }
        }

        public static string Number(double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return d.ToString(CultureInfo.CurrentCulture);
            double r = Math.Round(d);
            if (Math.Abs(d - r) < 1e-9 && Math.Abs(d) < 1e15) return r.ToString("#,##0", CultureInfo.CurrentCulture);
            if (Math.Abs(d) >= 1e15 || Math.Abs(d) < 1e-6) return d.ToString("0.######E+0", CultureInfo.CurrentCulture);
            if (Math.Abs(d) >= 1000) return d.ToString("#,##0.00", CultureInfo.CurrentCulture);
            return d.ToString("#,##0.######", CultureInfo.CurrentCulture);
        }

        private static string ExcelErrorText(ExcelError e)
        {
            switch (e)
            {
                case ExcelError.ExcelErrorNull: return "#NULL!";
                case ExcelError.ExcelErrorDiv0: return "#DIV/0!";
                case ExcelError.ExcelErrorValue: return "#VALUE!";
                case ExcelError.ExcelErrorRef: return "#REF!";
                case ExcelError.ExcelErrorName: return "#NAME?";
                case ExcelError.ExcelErrorNum: return "#NUM!";
                case ExcelError.ExcelErrorNA: return "#N/A";
                default: return "#ERR";
            }
        }

        public static string ArrayText(object[,] a)
        {
            int r0 = a.GetLowerBound(0), r1 = a.GetUpperBound(0), c0 = a.GetLowerBound(1), c1 = a.GetUpperBound(1);
            int rows = r1 - r0 + 1, cols = c1 - c0 + 1;
            if (rows == 1 && cols == 1) return Format(a[r0, c0]);
            var sb = new StringBuilder();
            sb.Append('[').Append(rows).Append('×').Append(cols).Append("] {");
            int shown = 0;
            for (int r = r0; r <= r1 && shown < 6; r++)
            {
                for (int c = c0; c <= c1 && shown < 6; c++)
                {
                    if (shown > 0) sb.Append(c == c0 ? "; " : ", ");
                    sb.Append(Format(a[r, c]));
                    shown++;
                }
            }
            if ((long)rows * cols > shown) sb.Append(", …");
            sb.Append('}');
            return sb.ToString();
        }

        public static string RangeText(Excel.Range r)
        {
            long count = (long)r.Rows.Count * r.Columns.Count;
            if (count == 1)
                return Format(r.Value2, NumberFormatOf(r));
            return $"[{r.Rows.Count}×{r.Columns.Count}]";
        }

        public static string NumberFormatOf(Excel.Range r)
        {
            try { return r.NumberFormat as string; } catch { return null; }
        }
    }
}
