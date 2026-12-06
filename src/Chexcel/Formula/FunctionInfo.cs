using System;
using System.Collections.Generic;

namespace Chexcel.Formula
{
    /// <summary>
    /// Argument names for Excel functions (shown in the explorer's Info column).
    /// Signature syntax: comma-separated parameter names. Parameters containing '#' and ending in "..."
    /// form a repeating group; '#' is replaced by the occurrence number (starting at 2).
    /// </summary>
    public static class FunctionInfo
    {
        private static readonly Dictionary<string, string[]> Signatures = Build();

        public static bool IsKnown(string name) => Signatures.ContainsKey(name);

        /// <summary>Name of argument <paramref name="index"/> (0-based) of a call with <paramref name="argCount"/> args.</summary>
        public static string ArgName(string function, int index, int argCount)
        {
            if (function == "LET")
            {
                if (index == argCount - 1) return "calculation";
                int pair = index / 2 + 1;
                return index % 2 == 0 ? "name" + pair : "value" + pair;
            }
            if (function == "LAMBDA")
                return index == argCount - 1 ? "calculation" : "parameter" + (index + 1);

            if (!Signatures.TryGetValue(function, out var sig))
                return "arg" + (index + 1);

            int fixedCount = 0;
            while (fixedCount < sig.Length && !sig[fixedCount].EndsWith("...", StringComparison.Ordinal)) fixedCount++;
            if (index < fixedCount) return sig[index];

            int groupLen = sig.Length - fixedCount;
            if (groupLen == 0) return "arg" + (index + 1);
            int k = index - fixedCount;
            string g = sig[fixedCount + k % groupLen];
            int occurrence = k / groupLen + 2;
            return g.Substring(0, g.Length - 3).Replace("#", occurrence.ToString());
        }

        private static Dictionary<string, string[]> Build()
        {
            var d = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
            void A(string names, string sig)
            {
                var parts = sig.Length == 0 ? new string[0] : sig.Split(',');
                for (int i = 0; i < parts.Length; i++) parts[i] = parts[i].Trim();
                foreach (var n in names.Split(' ')) d[n] = parts;
            }

            // Aggregates (number1, number2, ...)
            A("SUM PRODUCT MAX MIN AVERAGE COUNT COUNTA MAXA MINA AVERAGEA MEDIAN MODE MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA GCD LCM SUMSQ GEOMEAN HARMEAN DEVSQ AVEDEV KURT SKEW SKEW.P",
              "number1, number#...");
            A("AND OR XOR", "logical1, logical#...");
            A("CONCATENATE CONCAT", "text1, text#...");
            A("TEXTJOIN", "delimiter, ignore_empty, text1, text#...");
            A("CHOOSE", "index_num, value1, value#...");
            A("NOT", "logical");
            A("IF", "logical_test, value_if_true, value_if_false");
            A("IFS", "logical_test1, value_if_true1, logical_test#..., value_if_true#...");
            A("IFERROR", "value, value_if_error");
            A("IFNA", "value, value_if_na");
            A("SWITCH", "expression, value1, result1, value#..., result#...");
            A("N T ISBLANK ISNUMBER ISTEXT ISERROR ISERR ISNA ISLOGICAL ISNONTEXT ISREF ISFORMULA ISEVEN ISODD TYPE ERROR.TYPE", "value");
            A("SUMIF AVERAGEIF", "range, criteria, sum_range");
            A("COUNTIF", "range, criteria");
            A("SUMIFS AVERAGEIFS MAXIFS MINIFS", "sum_range, criteria_range1, criteria1, criteria_range#..., criteria#...");
            A("COUNTIFS", "criteria_range1, criteria1, criteria_range#..., criteria#...");
            A("SUMPRODUCT", "array1, array#...");
            A("MMULT", "array1, array2");
            A("TRANSPOSE MINVERSE MDETERM ROWS COLUMNS", "array");
            A("SUBTOTAL", "function_num, ref1, ref#...");
            A("AGGREGATE", "function_num, options, ref1, ref#...");
            A("COUNTBLANK", "range");

            // Maths
            A("ABS INT SIGN SQRT EXP LN LOG10 FACT EVEN ODD SIN COS TAN ASIN ACOS ATAN RADIANS DEGREES", "number");
            A("ROUND ROUNDUP ROUNDDOWN", "number, num_digits");
            A("TRUNC", "number, num_digits");
            A("MROUND", "number, multiple");
            A("CEILING FLOOR", "number, significance");
            A("CEILING.MATH FLOOR.MATH", "number, significance, mode");
            A("MOD", "number, divisor");
            A("QUOTIENT", "numerator, denominator");
            A("POWER", "number, power");
            A("LOG", "number, base");
            A("RAND PI NA TODAY NOW", "");
            A("RANDBETWEEN", "bottom, top");
            A("SEQUENCE", "rows, columns, start, step");
            A("RANDARRAY", "rows, columns, min, max, whole_number");
            A("LARGE SMALL", "array, k");
            A("RANK RANK.EQ RANK.AVG", "number, ref, order");
            A("PERCENTILE PERCENTILE.INC PERCENTILE.EXC", "array, k");
            A("QUARTILE QUARTILE.INC QUARTILE.EXC", "array, quart");
            A("CORREL COVAR COVARIANCE.S COVARIANCE.P SLOPE INTERCEPT RSQ", "array1, array2");
            A("FORECAST FORECAST.LINEAR", "x, known_y's, known_x's");
            A("TREND GROWTH", "known_y's, known_x's, new_x's, const");
            A("SERIESSUM", "x, n, m, coefficients");

            // Lookup & reference
            A("VLOOKUP", "lookup_value, table_array, col_index_num, range_lookup");
            A("HLOOKUP", "lookup_value, table_array, row_index_num, range_lookup");
            A("LOOKUP", "lookup_value, lookup_vector, result_vector");
            A("MATCH", "lookup_value, lookup_array, match_type");
            A("XMATCH", "lookup_value, lookup_array, match_mode, search_mode");
            A("XLOOKUP", "lookup_value, lookup_array, return_array, if_not_found, match_mode, search_mode");
            A("INDEX", "array, row_num, column_num, area_num");
            A("OFFSET", "reference, rows, cols, height, width");
            A("INDIRECT", "ref_text, a1");
            A("ADDRESS", "row_num, column_num, abs_num, a1, sheet_text");
            A("ROW COLUMN", "reference");
            A("AREAS", "reference");
            A("FILTER", "array, include, if_empty");
            A("SORT", "array, sort_index, sort_order, by_col");
            A("SORTBY", "array, by_array1, sort_order1, by_array#..., sort_order#...");
            A("UNIQUE", "array, by_col, exactly_once");
            A("TAKE DROP", "array, rows, columns");
            A("CHOOSEROWS", "array, row_num1, row_num#...");
            A("CHOOSECOLS", "array, col_num1, col_num#...");
            A("VSTACK HSTACK", "array1, array#...");
            A("TOROW TOCOL", "array, ignore, scan_by_column");
            A("WRAPROWS WRAPCOLS", "vector, wrap_count, pad_with");
            A("EXPAND", "array, rows, columns, pad_with");
            A("HYPERLINK", "link_location, friendly_name");
            A("FORMULATEXT", "reference");
            A("GETPIVOTDATA", "data_field, pivot_table, field1, item1, field#..., item#...");
            A("MAP", "array1, lambda");
            A("REDUCE SCAN", "initial_value, array, lambda");
            A("BYROW BYCOL", "array, lambda");
            A("MAKEARRAY", "rows, cols, lambda");

            // Date & time
            A("DATE", "year, month, day");
            A("TIME", "hour, minute, second");
            A("YEAR MONTH DAY HOUR MINUTE SECOND", "serial_number");
            A("WEEKDAY", "serial_number, return_type");
            A("WEEKNUM", "serial_number, return_type");
            A("ISOWEEKNUM", "date");
            A("EDATE EOMONTH", "start_date, months");
            A("DATEDIF", "start_date, end_date, unit");
            A("DAYS", "end_date, start_date");
            A("DAYS360", "start_date, end_date, method");
            A("YEARFRAC", "start_date, end_date, basis");
            A("NETWORKDAYS", "start_date, end_date, holidays");
            A("NETWORKDAYS.INTL", "start_date, end_date, weekend, holidays");
            A("WORKDAY", "start_date, days, holidays");
            A("WORKDAY.INTL", "start_date, days, weekend, holidays");
            A("DATEVALUE", "date_text");
            A("TIMEVALUE", "time_text");

            // Text
            A("LEFT RIGHT", "text, num_chars");
            A("MID", "text, start_num, num_chars");
            A("LEN LOWER UPPER PROPER TRIM CLEAN VALUE CODE UNICODE", "text");
            A("CHAR UNICHAR", "number");
            A("FIND SEARCH", "find_text, within_text, start_num");
            A("SUBSTITUTE", "text, old_text, new_text, instance_num");
            A("REPLACE", "old_text, start_num, num_chars, new_text");
            A("REPT", "text, number_times");
            A("TEXT", "value, format_text");
            A("FIXED", "number, decimals, no_commas");
            A("DOLLAR", "number, decimals");
            A("EXACT", "text1, text2");
            A("NUMBERVALUE", "text, decimal_separator, group_separator");
            A("TEXTBEFORE TEXTAFTER", "text, delimiter, instance_num, match_mode, match_end, if_not_found");
            A("TEXTSPLIT", "text, col_delimiter, row_delimiter, ignore_empty, match_mode, pad_with");
            A("VALUETOTEXT", "value, format");

            // Engineering / info
            A("HEX2DEC BIN2DEC OCT2DEC", "number");
            A("DEC2HEX DEC2BIN DEC2OCT", "number, places");
            A("CELL", "info_type, reference");
            A("INFO", "type_text");
            A("SHEET SHEETS", "value");

            // Financial
            A("NPV", "rate, value1, value#...");
            A("XNPV", "rate, values, dates");
            A("IRR", "values, guess");
            A("XIRR", "values, dates, guess");
            A("MIRR", "values, finance_rate, reinvest_rate");
            A("PMT", "rate, nper, pv, fv, type");
            A("IPMT PPMT", "rate, per, nper, pv, fv, type");
            A("CUMIPMT CUMPRINC", "rate, nper, pv, start_period, end_period, type");
            A("PV", "rate, nper, pmt, fv, type");
            A("FV", "rate, nper, pmt, pv, type");
            A("NPER", "rate, pmt, pv, fv, type");
            A("RATE", "nper, pmt, pv, fv, type, guess");
            A("EFFECT", "nominal_rate, npery");
            A("NOMINAL", "effect_rate, npery");
            A("FVSCHEDULE", "principal, schedule");
            A("SLN", "cost, salvage, life");
            A("DB DDB", "cost, salvage, life, period, factor");
            A("SYD", "cost, salvage, life, per");
            A("RRI", "nper, pv, fv");
            A("PDURATION", "rate, pv, fv");
            return d;
        }
    }
}
