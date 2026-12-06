using System;
using Chexcel.Formula;

namespace Chexcel.Charts
{
    /// <summary>A sheet-qualified rectangular reference such as 'Workings'!$I$13:$IN$13.</summary>
    public sealed class SheetRef
    {
        public string Sheet { get; set; }
        public A1Area Area { get; set; }

        public bool IsRow => Area.Rows == 1;
        public bool IsColumn => Area.Cols == 1;
        public int Length => IsRow ? Area.Cols : Area.Rows;

        public static string Quote(string sheet) => "'" + sheet.Replace("'", "''") + "'";

        /// <summary>Absolute, sheet-qualified text, e.g. 'Workings'!$I$13:$IN$13.</summary>
        public string Text
        {
            get
            {
                var a = Area;
                a.AbsRow1 = a.AbsRow2 = a.AbsCol1 = a.AbsCol2 = true;
                if (a.Kind == AreaKind.Cell && !a.IsSingleCell) a.Kind = AreaKind.Range;
                return Quote(Sheet) + "!" + a.ToAddress(true);
            }
        }

        /// <summary>The i-th cell (1-based) along the row or column.</summary>
        public SheetRef Cell(int i)
        {
            int r = IsRow ? Area.Row1 : Area.Row1 + i - 1;
            int c = IsRow ? Area.Col1 + i - 1 : Area.Col1;
            return new SheetRef { Sheet = Sheet, Area = A1Area.FromCell(r, c) };
        }

        /// <summary>Parses "'Sheet'!$A$1:$B$2" or "Sheet!A1:B2". Returns null if it is not a single area.</summary>
        public static SheetRef Parse(string text, string defaultSheet = null)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            var t = text.Trim();
            if (!t.StartsWith("=", StringComparison.Ordinal)) t = "=" + t;
            var p = Parser.Parse(t);
            if (!p.Ok || !(p.Root is RefNode r) || r.Prefix?.SheetLast != null || r.Prefix?.Workbook != null) return null;
            var sheet = r.Prefix?.Sheet ?? defaultSheet;
            if (sheet == null) return null;
            var area = r.Area;
            if (area.Kind == AreaKind.Columns || area.Kind == AreaKind.Rows) return null;
            return new SheetRef { Sheet = sheet, Area = area };
        }

        public override string ToString() => Text;
    }

    /// <summary>
    /// Formulas for dynamic named ranges. A range is cut down to <c>count</c> items starting at item <c>start</c>
    /// with INDEX(...):INDEX(...), which is non-volatile and works in every Excel version and in chart series.
    /// </summary>
    public static class DynamicRanges
    {
        /// <summary>
        /// RefersTo formula for a 1-D range limited by a count cell, optionally offset by a start-position cell.
        /// <paramref name="countRef"/> and <paramref name="startRef"/> are references (e.g. 'Inputs'!$E$20) or numbers.
        /// </summary>
        public static string Formula(SheetRef full, string countRef, string startRef = null)
        {
            if (full == null) throw new ArgumentNullException(nameof(full));
            if (!full.IsRow && !full.IsColumn) throw new ArgumentException("A dynamic range must be a single row or column.");
            string f = full.Text;
            int n = full.Length;
            if (string.IsNullOrWhiteSpace(countRef)) return "=" + f;
            // Clamp so a bad input can never produce a #REF! name (which would break the chart).
            string count = $"MAX(1,MIN({n},{countRef.Trim()}))";
            if (string.IsNullOrWhiteSpace(startRef))
                return $"={full.Cell(1).Text}:INDEX({f},{count})";
            string start = $"MAX(1,MIN({n},{startRef.Trim()}))";
            return $"=INDEX({f},{start}):INDEX({f},MIN({n},{start}+{count}-1))";
        }

        /// <summary>Workbook-level name used for a chart's range, e.g. Chx_C3_S1.</summary>
        public static string NameFor(string chartTag, string role) => $"Chx_{chartTag}_{role}";
    }
}
