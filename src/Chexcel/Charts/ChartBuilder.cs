using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Charts
{
    /// <summary>
    /// Builds native, editable Excel charts from a <see cref="ChartSpec"/>. Dynamic ranges become workbook names
    /// (Chx_C{n}_...) that the series point at. Bridge and football-field templates use a small visible block of
    /// helper formulas on the "Chexcel Chart Data" sheet so every plotted number is auditable. Excel thread only.
    /// </summary>
    internal static class ChartBuilder
    {
        public const string DataSheetName = "Chexcel Chart Data";
        private const double Width = 480, Height = 290;

        // Excel constants (avoid interop enum casts through dynamic).
        private const int XlColumnClustered = 51, XlColumnStacked = 52, XlBarClustered = 57, XlBarStacked = 58, XlLine = 4, XlLineMarkers = 65;
        private const int XlArea = 1, XlAreaStacked = 76, XlPie = 5, XlDoughnut = -4120, XlXYScatter = -4169, XlXYScatterLines = 74;
        private const int XlLabelOutsideEnd = 2, XlLabelCenter = -4108, XlLabelAbove = 0, XlLabelBestFit = 5;
        private const int XlCategory = 1, XlValue = 2, XlPrimary = 1, XlSecondary = 2;
        private const int XlLegendBottom = -4107, XlLabelInsideEnd = 3, XlLabelInsideBase = 4, XlMaximum = 2;
        private const int MsoFalse = 0, MsoTrue = -1;

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static string Build(ChartSpec spec)
        {
            var wb = App.ActiveWorkbook ?? throw new InvalidOperationException("No workbook is open.");
            var (ws, anchor) = ResolveAnchor(wb, spec.Anchor);
            string tag = NextTag(wb);
            var ctx = new BuildContext { Wb = wb, Tag = tag, Spec = spec };

            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            dynamic chart;
            try
            {
                switch (spec.Template)
                {
                    case Templates.Bridge: chart = BuildBridge(ctx, ws, anchor); break;
                    case Templates.Football: chart = BuildFootball(ctx, ws, anchor); break;
                    default: chart = BuildSeries(ctx, ws, anchor); break;
                }
                ApplyHouseStyle(chart, spec);
            }
            finally { App.ScreenUpdating = screen; }

            string name = $"Chexcel {tag} {spec.Template}";
            try { chart.Parent.Name = name; } catch { }
            ws.Activate();
            Log.Info($"Built chart {name} on {ws.Name}" + (spec.IsDynamic ? $" (dynamic: count {spec.CountRef}" + (string.IsNullOrEmpty(spec.StartRef) ? ")" : $", start {spec.StartRef})") : ""));
            App.StatusBar = $"Chexcel: chart '{name}' created" + (spec.IsDynamic ? " with dynamic ranges (names Chx_" + tag + "_…)." : ".");
            return name;
        }

        private sealed class BuildContext
        {
            public Excel.Workbook Wb;
            public string Tag;
            public ChartSpec Spec;
        }

        // ===================== templates =====================

        /// <summary>
        /// Every series-based chart: columns, bars, lines, areas and any mix of them (combo), pies and scatter.
        /// Each series can be drawn as column / line / area and put on the right-hand axis.
        /// </summary>
        private static dynamic BuildSeries(BuildContext ctx, Excel.Worksheet ws, Excel.Range anchor)
        {
            var spec = ctx.Spec;
            string t = spec.Template == Templates.Debt ? Templates.ColumnLine : spec.Template;
            if (spec.Series.Count == 0) throw new InvalidOperationException("Add at least one series.");
            bool pie = t == Templates.Pie || t == Templates.Doughnut;
            bool stacked = spec.Stacked && Templates.CanStack(t);
            int baseType;
            switch (t)
            {
                case Templates.Bar: baseType = stacked ? XlBarStacked : XlBarClustered; break;
                case Templates.Line: baseType = XlLine; break;
                case Templates.Area:
                case Templates.AreaLine: baseType = stacked ? XlAreaStacked : XlArea; break;
                case Templates.Pie: baseType = XlPie; break;
                case Templates.Doughnut: baseType = XlDoughnut; break;
                case Templates.Scatter: baseType = XlXYScatterLines; break;
                default: baseType = stacked ? XlColumnStacked : XlColumnClustered; break;
            }
            dynamic chart = NewChart(ws, anchor, baseType);
            string x = string.IsNullOrWhiteSpace(spec.XRange) ? null : SeriesRef(ctx, "X", Ref(spec.XRange, ws));
            var palette = Settings.Current.ChartPalette;
            var list = pie ? spec.Series.Take(1).ToList() : spec.Series;
            int fillIndex = 0, lineIndex = 0;
            bool anySecondary = false;
            for (int i = 0; i < list.Count; i++)
            {
                var s = list[i];
                dynamic series = chart.SeriesCollection().NewSeries();
                series.Values = SeriesRef(ctx, "S" + (i + 1), Ref(s.Range, ws));
                if (x != null) series.XValues = x;
                SetName(series, s.Name);
                if (pie)
                {
                    // One colour per slice.
                    int points = (int)series.Points().Count;
                    for (int k = 1; k <= points; k++)
                        try { dynamic pt = series.Points(k); pt.Format.Fill.Visible = MsoTrue; pt.Format.Fill.Solid(); pt.Format.Fill.ForeColor.RGB = Rgb(palette[(k - 1) % palette.Count]); pt.Format.Line.ForeColor.RGB = 0xFFFFFF; }
                        catch { }
                    continue;
                }
                if (t == Templates.Scatter)
                {
                    string c = palette[fillIndex++ % palette.Count];
                    Stroke(series, c, 2);
                    try { series.MarkerStyle = 8; series.MarkerSize = 5; series.MarkerBackgroundColor = Rgb(c); series.MarkerForegroundColor = Rgb(c); } catch { }
                    continue;
                }
                string plot = Templates.PlotOf(t, s, i, list.Count);
                if (t == Templates.Bar) plot = Plots.Column; // bars can't mix with columns or lines
                if (s.Secondary && t != Templates.Bar) { series.AxisGroup = XlSecondary; anySecondary = true; }
                switch (plot)
                {
                    case Plots.Line:
                        series.ChartType = XlLine;
                        Stroke(series, lineIndex++ == 0 && list.Count > 1 && t != Templates.Line ? Settings.Current.ChartLine : palette[fillIndex++ % palette.Count], 2.25);
                        try { series.MarkerStyle = -4142; } catch { }
                        break;
                    case Plots.Area:
                        series.ChartType = stacked ? XlAreaStacked : XlArea;
                        Fill(series, palette[fillIndex++ % palette.Count]);
                        if (!stacked) try { series.Format.Fill.Transparency = 0.25; } catch { }
                        break;
                    default:
                        if (t != Templates.Bar) series.ChartType = stacked ? XlColumnStacked : XlColumnClustered;
                        Fill(series, palette[fillIndex++ % palette.Count]);
                        break;
                }
                if (spec.DataLabels)
                    Labels(series, Units.Format(s.Secondary ? spec.LineUnits : spec.Units, hideZero: true),
                           plot == Plots.Line ? XlLabelAbove : stacked ? XlLabelCenter : XlLabelOutsideEnd, white: stacked && plot != Plots.Line);
            }
            if (pie)
            {
                try
                {
                    dynamic s1 = chart.SeriesCollection(1);
                    s1.ApplyDataLabels();
                    dynamic dl = s1.DataLabels();
                    // One number format covers the whole label, so show either shares (default) or values in the
                    // chosen units (Data labels ticked), never both: a units format would print 19% as "0".
                    dl.ShowCategoryName = false;
                    dl.ShowValue = spec.DataLabels;
                    dl.ShowPercentage = !spec.DataLabels;
                    dl.Position = t == Templates.Pie ? XlLabelBestFit : XlLabelCenter;
                    dl.NumberFormat = spec.DataLabels ? Units.Format(spec.Units) : "0%";
                    // Labels sit on the slices: white on dark fills, dark grey on light ones.
                    int slices = (int)s1.Points().Count;
                    for (int k = 1; k <= slices; k++)
                        try { s1.Points(k).DataLabel.Font.Color = Dark(palette[(k - 1) % palette.Count]) ? 0xFFFFFF : Rgb("#262626"); }
                        catch { }
                    if (t == Templates.Doughnut) chart.ChartGroups(1).DoughnutHoleSize = 55;
                }
                catch (Exception ex) { Log.Error("Pie labels", ex); }
            }
            else
            {
                try { chart.ChartGroups(1).GapWidth = 60; } catch { }
                if (t == Templates.Area || t == Templates.AreaLine)
                    try { dynamic cat = Axis(chart, XlCategory, XlPrimary); cat.AxisBetweenCategories = false; } catch { }
                AxisFormat(chart, XlValue, XlPrimary, Units.Format(spec.Units));
                if (anySecondary) AxisFormat(chart, XlValue, XlSecondary, Units.Format(spec.LineUnits));
            }
            chart.HasLegend = spec.Legend && (pie || list.Count > 1);
            if ((bool)chart.HasLegend) chart.Legend.Position = XlLegendBottom;
            return chart;
        }
        /// <summary>
        /// Waterfall: a block of helper rows (label, value, position, total flag, running total, base, total, up, down)
        /// on the chart data sheet, plotted as stacked columns with an invisible base. The first and last shown items
        /// are totals; everything between is a movement.
        /// </summary>
        private static dynamic BuildBridge(BuildContext ctx, Excel.Worksheet ws, Excel.Range anchor)
        {
            var spec = ctx.Spec;
            var values = Ref(spec.ValuesRange, ws) ?? throw new InvalidOperationException("Choose the bridge values.");
            var labels = Ref(spec.XRange, ws);
            int n = values.Length;
            var block = HelperBlock(ctx, n, new[] { "Label", "Value", "Position", "Is total", "Running total", "Base", "Total", "Increase", "Decrease" });
            var hs = block.Sheet;
            int r0 = block.HeaderRow, c0 = block.FirstCol;
            string S = block.StartCell, K = block.CountCell;
            int rL = r0 + 1, rV = r0 + 2, rP = r0 + 3, rT = r0 + 4, rC = r0 + 5, rB = r0 + 6, rTot = r0 + 7, rU = r0 + 8, rD = r0 + 9;

            WriteRow(hs, rL, c0, n, j => labels != null ? "=" + labels.Cell(j).Text : "=\"" + j + "\"");
            WriteRow(hs, rV, c0, n, j => "=" + values.Cell(j).Text);
            WriteRow(hs, rP, c0, n, j => j.ToString(CultureInfo.InvariantCulture));
            WriteRow(hs, rT, c0, n, j => $"=--OR({A(rP, c0 + j - 1)}={S},{A(rP, c0 + j - 1)}={S}+{K}-1)");
            WriteRow(hs, rC, c0, n, j =>
            {
                string v = A(rV, c0 + j - 1), p = A(rP, c0 + j - 1), t = A(rT, c0 + j - 1);
                return j == 1 ? $"={v}" : $"=IF(OR({p}<={S},{t}=1),{v},{A(rC, c0 + j - 2)}+{v})";
            });
            WriteRow(hs, rB, c0, n, j =>
            {
                string t = A(rT, c0 + j - 1), cum = A(rC, c0 + j - 1);
                return j == 1 ? "=0" : $"=IF({t}=1,0,MIN({A(rC, c0 + j - 2)},{cum}))";
            });
            WriteRow(hs, rTot, c0, n, j => $"=IF({A(rT, c0 + j - 1)}=1,{A(rV, c0 + j - 1)},0)");
            WriteRow(hs, rU, c0, n, j => $"=IF({A(rT, c0 + j - 1)}=1,0,MAX({A(rV, c0 + j - 1)},0))");
            WriteRow(hs, rD, c0, n, j => $"=IF({A(rT, c0 + j - 1)}=1,0,MAX(-{A(rV, c0 + j - 1)},0))");

            dynamic chart = NewChart(ws, anchor, XlColumnStacked);
            string x = HelperRef(ctx, block, "X", rL, n);
            dynamic Add(string role, int row, string name)
            {
                dynamic s = chart.SeriesCollection().NewSeries();
                s.Values = HelperRef(ctx, block, role, row, n);
                s.XValues = x;
                s.Name = name;
                return s;
            }
            dynamic baseS = Add("Base", rB, "Base");
            dynamic totS = Add("Total", rTot, "Total");
            dynamic upS = Add("Up", rU, "Increase");
            dynamic downS = Add("Down", rD, "Decrease");
            Invisible(baseS);
            Fill(totS, Settings.Current.ChartPalette[0]);
            Fill(upS, Settings.Current.ChartUp);
            Fill(downS, Settings.Current.ChartDown);
            Labels(totS, Units.Format(spec.Units, hideZero: true), XlLabelInsideEnd, white: true);
            Labels(upS, Units.Format(spec.Units, hideZero: true), XlLabelInsideEnd, white: true);
            Labels(downS, Units.NegativeFormat(spec.Units), XlLabelInsideEnd, white: true);
            try { chart.ChartGroups(1).GapWidth = 50; } catch { }
            AxisFormat(chart, XlValue, XlPrimary, Units.Format(spec.Units));
            chart.HasLegend = false;
            return chart;
        }

        /// <summary>Football field: floating horizontal bars from low to high for each method, first method on top.</summary>
        private static dynamic BuildFootball(BuildContext ctx, Excel.Worksheet ws, Excel.Range anchor)
        {
            var spec = ctx.Spec;
            var low = Ref(spec.LowRange, ws) ?? throw new InvalidOperationException("Choose the low values.");
            var high = Ref(spec.HighRange, ws) ?? throw new InvalidOperationException("Choose the high values.");
            var labels = Ref(spec.XRange, ws);
            int n = low.Length;
            var block = HelperBlock(ctx, n, new[] { "Label", "Low", "High", "Width" });
            var hs = block.Sheet;
            int r0 = block.HeaderRow, c0 = block.FirstCol;
            int rL = r0 + 1, rLo = r0 + 2, rHi = r0 + 3, rW = r0 + 4;
            WriteRow(hs, rL, c0, n, j => labels != null ? "=" + labels.Cell(j).Text : "=\"" + j + "\"");
            WriteRow(hs, rLo, c0, n, j => "=" + low.Cell(j).Text);
            WriteRow(hs, rHi, c0, n, j => "=" + high.Cell(j).Text);
            WriteRow(hs, rW, c0, n, j => $"={A(rHi, c0 + j - 1)}-{A(rLo, c0 + j - 1)}");

            dynamic chart = NewChart(ws, anchor, XlBarStacked);
            string x = HelperRef(ctx, block, "X", rL, n);
            dynamic lowS = chart.SeriesCollection().NewSeries();
            lowS.Values = HelperRef(ctx, block, "Low", rLo, n);
            lowS.XValues = x;
            lowS.Name = "Low";
            dynamic widthS = chart.SeriesCollection().NewSeries();
            widthS.Values = HelperRef(ctx, block, "Width", rW, n);
            widthS.XValues = x;
            widthS.Name = "Range";
            Invisible(lowS);
            Fill(widthS, Settings.Current.ChartPalette[0]);

            // Low value at the left end of each bar; high value at the right end (from the High row).
            Labels(lowS, Units.Format(spec.Units), XlLabelInsideEnd, white: false);
            try
            {
                widthS.ApplyDataLabels();
                dynamic dl = widthS.DataLabels();
                dl.ShowValue = false;
                dl.Format.TextFrame2.TextRange.InsertChartField(7 /* msoChartFieldRange */, "=" + HelperRangeText(block, rHi, n));
                dl.ShowRange = true;
                dl.Position = XlLabelInsideEnd;
                dl.NumberFormat = Units.Format(spec.Units);
                dl.Font.Color = 0xFFFFFF;
            }
            catch (Exception ex) { Log.Error("Football high labels", ex); }

            try { chart.ChartGroups(1).GapWidth = 40; } catch { }
            dynamic cat = Axis(chart, XlCategory, XlPrimary);
            if (cat != null) { cat.ReversePlotOrder = true; cat.Crosses = XlMaximum; }
            AxisFormat(chart, XlValue, XlPrimary, Units.Format(spec.Units));
            chart.HasLegend = false;
            return chart;
        }

        // ===================== ranges and names =====================

        private static SheetRef Ref(string text, Excel.Worksheet defaultSheet) =>
            string.IsNullOrWhiteSpace(text) ? null : SheetRef.Parse(text, defaultSheet.Name) ?? throw new InvalidOperationException($"'{text}' is not a single range.");

        /// <summary>Series reference: a dynamic workbook name when a count is set, else the range itself.</summary>
        private static string SeriesRef(BuildContext ctx, string role, SheetRef full)
        {
            if (full == null) return null;
            if (!ctx.Spec.IsDynamic) return "=" + full.Text;
            if (!full.IsRow && !full.IsColumn) throw new InvalidOperationException($"{full.Text}: dynamic ranges must be a single row or column.");
            string name = DynamicRanges.NameFor(ctx.Tag, role);
            ctx.Wb.Names.Add(name, DynamicRanges.Formula(full, NormaliseRef(ctx.Spec.CountRef), NormaliseRef(ctx.Spec.StartRef)));
            return "=" + BookPrefix(ctx.Wb) + name;
        }

        /// <summary>Helper-block rows are always plotted through names driven by the block's start/count cells.</summary>
        private static string HelperRef(BuildContext ctx, HelperBlockInfo block, string role, int row, int n)
        {
            var full = new SheetRef { Sheet = block.Sheet.Name, Area = A1Area.FromRange(row, block.FirstCol, row, block.FirstCol + n - 1) };
            string name = DynamicRanges.NameFor(ctx.Tag, role);
            ctx.Wb.Names.Add(name, DynamicRanges.Formula(full, block.CountAbs, block.StartAbs));
            return "=" + BookPrefix(ctx.Wb) + name;
        }

        private static string HelperRangeText(HelperBlockInfo block, int row, int n) =>
            new SheetRef { Sheet = block.Sheet.Name, Area = A1Area.FromRange(row, block.FirstCol, row, block.FirstCol + n - 1) }.Text;

        /// <summary>A picked cell ('Inputs'!E20 → 'Inputs'!$E$20) or a plain number.</summary>
        private static string NormaliseRef(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            var r = SheetRef.Parse(text);
            return r != null ? r.Text : text.Trim().TrimStart('=');
        }

        private static string BookPrefix(Excel.Workbook wb) => "'" + wb.Name.Replace("'", "''") + "'!";

        private static string NextTag(Excel.Workbook wb)
        {
            int max = 0;
            var rx = new Regex(@"^Chx_C(\d+)_", RegexOptions.IgnoreCase);
            foreach (Excel.Name n in wb.Names)
            {
                var m = rx.Match(n.Name.Substring(n.Name.LastIndexOf('!') + 1));
                if (m.Success) max = Math.Max(max, int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture));
            }
            return "C" + (max + 1);
        }

        // ===================== helper data sheet =====================

        private sealed class HelperBlockInfo
        {
            public Excel.Worksheet Sheet;
            public int HeaderRow, FirstCol;
            public string StartCell, CountCell; // relative A1 on the helper sheet (for helper formulas)
            public string StartAbs, CountAbs;   // sheet-qualified absolute (for names)
        }

        /// <summary>Reserves a block of rows on the chart data sheet: a header with start/count cells and labelled rows.</summary>
        private static HelperBlockInfo HelperBlock(BuildContext ctx, int n, string[] rowCaptions)
        {
            var wb = ctx.Wb;
            Excel.Worksheet hs = null;
            foreach (Excel.Worksheet w in wb.Worksheets) if (w.Name == DataSheetName) hs = w;
            var active = (Excel.Worksheet)App.ActiveSheet;
            if (hs == null)
            {
                hs = (Excel.Worksheet)wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                hs.Name = DataSheetName;
                hs.Range["A1"].Value2 = "Chart helper data created by Chexcel. Each block feeds one chart; edit the source cells, not these.";
                hs.Range["A1"].Font.Italic = true;
                ((Excel.Range)hs.Columns[1]).ColumnWidth = 18;
                active.Activate();
            }
            int last = hs.Cells[hs.Rows.Count, 1].End[Excel.XlDirection.xlUp].Row;
            int header = last + 2;
            const int firstCol = 2;
            var spec = ctx.Spec;
            string start = string.IsNullOrWhiteSpace(spec.StartRef) ? "1" : "=" + NormaliseRef(spec.StartRef);
            string count = string.IsNullOrWhiteSpace(spec.CountRef) ? n.ToString(CultureInfo.InvariantCulture) : "=" + NormaliseRef(spec.CountRef);

            hs.Range["A" + header].Value2 = $"{ctx.Tag}: {spec.Title ?? spec.Template}";
            hs.Range["A" + header].Font.Bold = true;
            hs.Cells[header, 2].Value2 = "Start";
            hs.Cells[header, 3].Formula = start;
            hs.Cells[header, 4].Value2 = "Count";
            hs.Cells[header, 5].Formula = count;
            for (int i = 0; i < rowCaptions.Length; i++) hs.Cells[header + 1 + i, 1].Value2 = rowCaptions[i];

            var startRef = new SheetRef { Sheet = hs.Name, Area = A1Area.FromCell(header, 3) };
            var countRef = new SheetRef { Sheet = hs.Name, Area = A1Area.FromCell(header, 5) };
            return new HelperBlockInfo
            {
                Sheet = hs, HeaderRow = header, FirstCol = firstCol,
                StartCell = "$C$" + header, CountCell = "$E$" + header,
                StartAbs = startRef.Text, CountAbs = countRef.Text,
            };
        }

        private static string A(int row, int col) => A1Area.ColumnName(col) + row;

        /// <summary>Writes n formulas across a row in one call.</summary>
        private static void WriteRow(Excel.Worksheet ws, int row, int col0, int n, Func<int, string> formula)
        {
            var arr = Editing.CellSnapshot.New(1, n);
            for (int j = 1; j <= n; j++) arr[1, j] = formula(j);
            Excel.Range rng = ws.Range[ws.Cells[row, col0], ws.Cells[row, col0 + n - 1]];
            Editing.CellSnapshot.Write(rng, arr);
        }

        // ===================== chart helpers =====================

        private static (Excel.Worksheet, Excel.Range) ResolveAnchor(Excel.Workbook wb, string anchor)
        {
            var r = string.IsNullOrWhiteSpace(anchor) ? null : SheetRef.Parse(anchor);
            if (r != null)
            {
                var ws = (Excel.Worksheet)wb.Worksheets[r.Sheet];
                return (ws, (Excel.Range)ws.Cells[r.Area.Row1, r.Area.Col1]);
            }
            var active = (Excel.Worksheet)App.ActiveSheet;
            return (active, App.ActiveCell ?? (Excel.Range)active.Cells[1, 1]);
        }

        private static dynamic NewChart(Excel.Worksheet ws, Excel.Range anchor, int type)
        {
            dynamic shape = ((dynamic)ws.Shapes).AddChart2(-1, type, (double)anchor.Left, (double)anchor.Top, Width, Height, true);
            dynamic chart = shape.Chart;
            // AddChart2 may pre-fill series from the selection; start clean.
            while ((int)chart.SeriesCollection().Count > 0) chart.SeriesCollection(1).Delete();
            // Base font first, so later per-element colours (e.g. white data labels) are not overridden.
            try
            {
                chart.ChartArea.Font.Name = Settings.Current.ChartFont;
                chart.ChartArea.Font.Size = 9;
                chart.ChartArea.Font.Color = Rgb("#404040");
            }
            catch (Exception ex) { Log.Error("Chart font", ex); }
            return chart;
        }

        private static void SetName(dynamic series, string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return;
            if (name.StartsWith("=", StringComparison.Ordinal))
            {
                var r = SheetRef.Parse(name);
                series.Name = r != null ? "=" + r.Text : name;
            }
            else series.Name = name;
        }

        private static void AxisFormat(dynamic chart, int type, int group, string format)
        {
            dynamic ax = Axis(chart, type, group);
            if (ax == null) return;
            try { ax.TickLabels.NumberFormat = format; } catch { }
        }

        private static dynamic Axis(dynamic chart, int type, int group)
        {
            try { return chart.Axes(type, group); } catch { return null; }
        }

        private static int Rgb(string hex)
        {
            hex = (hex ?? "#000000").TrimStart('#');
            int v = int.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int r = (v >> 16) & 0xFF, g = (v >> 8) & 0xFF, b = v & 0xFF;
            return r + g * 256 + b * 65536;
        }

        /// <summary>True when white text reads better than dark text on this colour (perceived luminance).</summary>
        private static bool Dark(string hex)
        {
            int v = int.Parse((hex ?? "#000000").TrimStart('#'), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            double lum = 0.299 * ((v >> 16) & 0xFF) + 0.587 * ((v >> 8) & 0xFF) + 0.114 * (v & 0xFF);
            return lum < 150;
        }

        private static void Fill(dynamic series, string hex)
        {
            series.Format.Fill.Visible = MsoTrue;
            series.Format.Fill.Solid();
            series.Format.Fill.ForeColor.RGB = Rgb(hex);
            series.Format.Line.Visible = MsoFalse;
        }

        private static void Stroke(dynamic series, string hex, double weight)
        {
            series.Format.Line.Visible = MsoTrue;
            series.Format.Line.ForeColor.RGB = Rgb(hex);
            series.Format.Line.Weight = weight;
        }

        private static void Invisible(dynamic series)
        {
            series.Format.Fill.Visible = MsoFalse;
            series.Format.Line.Visible = MsoFalse;
        }

        private static void Labels(dynamic series, string format, int position, bool white)
        {
            try
            {
                series.ApplyDataLabels();
                dynamic dl = series.DataLabels();
                dl.NumberFormat = format;
                dl.Position = position;
                dl.Font.Size = 8;
                if (white) dl.Font.Color = 0xFFFFFF;
            }
            catch (Exception ex) { Log.Error("Data labels", ex); }
        }

        /// <summary>Investment-banking house style: Arial, no chart border, no gridlines, thin grey axes.</summary>
        private static void ApplyHouseStyle(dynamic chart, ChartSpec spec)
        {
            int ink = Rgb("#404040"), axisGrey = Rgb("#A6A6A6"), navy = Rgb(Settings.Current.ChartPalette[0]);
            try
            {
                chart.ChartArea.Format.Line.Visible = MsoFalse;
                chart.PlotArea.Format.Fill.Visible = MsoFalse;
            }
            catch (Exception ex) { Log.Error("Chart style", ex); }

            foreach (var (type, group) in new[] { (XlValue, XlPrimary), (XlValue, XlSecondary), (XlCategory, XlPrimary) })
            {
                dynamic ax = Axis(chart, type, group);
                if (ax == null) continue;
                try
                {
                    ax.HasMajorGridlines = false;
                    ax.HasMinorGridlines = false;
                    ax.Format.Line.Visible = MsoTrue;
                    ax.Format.Line.ForeColor.RGB = axisGrey;
                    ax.Format.Line.Weight = 0.75;
                    ax.MajorTickMark = -4142; // none
                }
                catch { }
            }

            if (!string.IsNullOrWhiteSpace(spec.Title))
            {
                chart.HasTitle = true;
                chart.ChartTitle.Text = spec.Title;
                chart.ChartTitle.Font.Size = 10;
                chart.ChartTitle.Font.Bold = true;
                chart.ChartTitle.Font.Color = navy;
            }
            else chart.HasTitle = false;
        }
    }
}
