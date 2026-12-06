using System.Collections.Generic;
using System.Runtime.Serialization;

namespace Chexcel.Charts
{
    /// <summary>Chart types offered by the builder.</summary>
    public static class Templates
    {
        public const string Column = "Column";       // vertical columns, clustered or stacked
        public const string Bar = "Bar";             // horizontal bars, clustered or stacked
        public const string Line = "Line";           // lines over time
        public const string Area = "Area";           // areas, stacked or overlapping
        public const string ColumnLine = "Combo";    // columns + line(s), lines optionally on a right-hand axis
        public const string AreaLine = "AreaLine";   // areas + line(s)
        public const string Pie = "Pie";             // shares of a total (first series)
        public const string Doughnut = "Doughnut";
        public const string Scatter = "Scatter";     // x/y points (x values numeric)
        public const string Bridge = "Bridge";       // waterfall: start total, movements, end total
        public const string Football = "Football";   // ranges: floating horizontal bars (low to high)

        /// <summary>Older saved name: clustered columns + line.</summary>
        public const string Debt = "Debt";

        /// <summary>Types that plot a list of series against the x-axis labels.</summary>
        public static bool UsesSeries(string t) => t != Bridge && t != Football;
        public static bool IsCombo(string t) => t == ColumnLine || t == AreaLine || t == Debt;
        public static bool CanStack(string t) => t == Column || t == Bar || t == Area || t == ColumnLine || t == AreaLine;
        public static bool HasAxes(string t) => t != Pie && t != Doughnut;

        /// <summary>The chart type a series is drawn as, from the template and its own "plot as" choice.</summary>
        public static string PlotOf(string template, SeriesSpec s, int index, int count)
        {
            string plot = string.IsNullOrEmpty(s.Plot) ? Plots.Auto : s.Plot;
            if (plot == Plots.Auto && s.Line) plot = Plots.Line; // older drafts
            if (plot != Plots.Auto) return plot;
            switch (template)
            {
                case Line: return Plots.Line;
                case Area: return Plots.Area;
                case ColumnLine:
                case Debt: return count > 1 && index == count - 1 ? Plots.Line : Plots.Column;
                case AreaLine: return count > 1 && index == count - 1 ? Plots.Line : Plots.Area;
                default: return Plots.Column;
            }
        }
    }

    /// <summary>How one series is drawn (combo charts mix them).</summary>
    public static class Plots
    {
        public const string Auto = "Auto", Column = "Column", Line = "Line", Area = "Area";
    }

    public static class Units
    {
        public const string AsIs = "AsIs", Thousands = "Thousands", Millions = "Millions", Percent = "Percent", Multiple = "Multiple";

        /// <summary>IB-style number format: negatives in brackets, zero as a dash.</summary>
        public static string Format(string units, bool hideZero = false)
        {
            string zero = hideZero ? "" : "\"-\"";
            switch (units)
            {
                case Thousands: return $"#,##0,\"k\";(#,##0,\"k\");{zero}";
                case Millions: return $"#,##0.0,,\"m\";(#,##0.0,,\"m\");{zero}";
                case Percent: return $"0.0%;(0.0%);{zero}";
                case Multiple: return $"0.00\"x\";(0.00\"x\");{zero}";
                default: return $"#,##0;(#,##0);{zero}";
            }
        }

        /// <summary>Same as <see cref="Format"/> but always shows the value in brackets (for "down" bars).</summary>
        public static string NegativeFormat(string units)
        {
            switch (units)
            {
                case Thousands: return "(#,##0,\"k\");(#,##0,\"k\");";
                case Millions: return "(#,##0.0,,\"m\");(#,##0.0,,\"m\");";
                case Percent: return "(0.0%);(0.0%);";
                case Multiple: return "(0.00\"x\");(0.00\"x\");";
                default: return "(#,##0);(#,##0);";
            }
        }
    }

    [DataContract]
    public sealed class SeriesSpec
    {
        /// <summary>Series name: plain text, or a cell reference starting with '=' (live label).</summary>
        [DataMember] public string Name { get; set; }
        /// <summary>Sheet-qualified range of values, e.g. 'Workings'!$I$40:$IN$40.</summary>
        [DataMember] public string Range { get; set; }
        /// <summary>Older drafts: draw as a line on the right-hand axis.</summary>
        [DataMember] public bool Line { get; set; }
        /// <summary>Column, Line, Area, or Auto (the chart type's own).</summary>
        [DataMember] public string Plot { get; set; } = Plots.Auto;
        /// <summary>Plot against the right-hand axis.</summary>
        [DataMember] public bool Secondary { get; set; }
    }

    /// <summary>Everything the wizard collects; consumed by <see cref="ChartBuilder"/>.</summary>
    [DataContract]
    public sealed class ChartSpec
    {
        [DataMember] public string Template { get; set; } = Templates.Column;
        [DataMember] public string Title { get; set; }
        /// <summary>Category labels (x axis / bar labels).</summary>
        [DataMember] public string XRange { get; set; }
        /// <summary>Combo/Debt series.</summary>
        [DataMember] public List<SeriesSpec> Series { get; set; } = new List<SeriesSpec>();
        /// <summary>Bridge: first item is the opening total, last item the closing total, the rest movements.</summary>
        [DataMember] public string ValuesRange { get; set; }
        /// <summary>Football field: low and high value of each range.</summary>
        [DataMember] public string LowRange { get; set; }
        [DataMember] public string HighRange { get; set; }
        [DataMember] public bool Stacked { get; set; }
        [DataMember] public bool DataLabels { get; set; }
        [DataMember] public bool Legend { get; set; } = true;
        /// <summary>Dynamic range: cell (or number) holding how many items to show; empty = all.</summary>
        [DataMember] public string CountRef { get; set; }
        /// <summary>Dynamic range: cell (or number) holding the first item to show (1-based); empty = 1.</summary>
        [DataMember] public string StartRef { get; set; }
        [DataMember] public string Units { get; set; } = Charts.Units.AsIs;
        [DataMember] public string LineUnits { get; set; } = Charts.Units.AsIs;
        /// <summary>Top-left cell for the chart, e.g. 'Dashboard'!$B$4. Empty = active cell.</summary>
        [DataMember] public string Anchor { get; set; }

        public bool IsDynamic => !string.IsNullOrWhiteSpace(CountRef);
    }
}
