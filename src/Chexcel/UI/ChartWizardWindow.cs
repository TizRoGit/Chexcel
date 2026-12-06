using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using Chexcel.Charts;

namespace Chexcel.UI
{
    /// <summary>
    /// Teal chart builder. Three steps: select the data in Excel and click "Use Excel selection" (x-axis labels and
    /// series are found, series in rows or in columns), pick a chart type, adjust and create. Any box can also be
    /// filled by clicking it and selecting cells in Excel. Stays open beside Excel. UI thread.
    /// </summary>
    internal sealed class ChartWizardWindow : Window
    {
        private static ChartWizardWindow _instance;

        private static readonly Brush TealDark = B(0x0E, 0x5B, 0x5E), TealMid = B(0x2A, 0x8C, 0x8A), TealLine = B(0xB9, 0xDA, 0xD8),
                                      TealPale = B(0xEE, 0xF7, 0xF6), TealSelect = B(0xCD, 0xE9, 0xE6), Ink = B(0x1E, 0x2A, 0x2B),
                                      Muted = B(0x5E, 0x8A, 0x87), Error = B(0xB3, 0x26, 0x1E), Accent = B(0xE0, 0x8A, 0x10),
                                      PreviewLight = B(0x8D, 0xC6, 0xC2);

        private static readonly (string Id, string Title, string Description)[] TypeInfo =
        {
            (Templates.Column, "Column", "Values by period or category; clustered or stacked."),
            (Templates.Bar, "Bar", "Horizontal bars: rankings and long labels."),
            (Templates.Line, "Line", "Trends over time."),
            (Templates.Area, "Area", "Volumes over time, stacked or overlapping."),
            (Templates.ColumnLine, "Column / line combo", "Columns with a line, e.g. a ratio on the right axis."),
            (Templates.AreaLine, "Area / line combo", "Areas with a line on top, e.g. a total or a limit."),
            (Templates.Pie, "Pie", "Shares of a total (first series)."),
            (Templates.Doughnut, "Doughnut", "Shares of a total, with a hole."),
            (Templates.Scatter, "Scatter", "How two measures move together (numeric x)."),
            (Templates.Bridge, "Bridge / waterfall", "Opening total, increases and decreases, closing total."),
            (Templates.Football, "Football field", "Ranges from low to high, e.g. valuations."),
        };

        private string _template = Templates.Column;
        private readonly Dictionary<string, Border> _tiles = new Dictionary<string, Border>();
        private readonly TextBox _title = Box(), _x = Box(), _values = Box(), _low = Box(), _high = Box(), _count = Box(), _start = Box(), _anchor = Box();
        private readonly CheckBox _dynamic = Check("Show only some items (dynamic range)");
        private readonly CheckBox _stacked = Check("Stack the series");
        private readonly CheckBox _labels = Check("Data labels");
        private readonly CheckBox _legend = Check("Legend", true);
        private readonly ComboBox _units = UnitsBox(), _lineUnits = UnitsBox();
        private readonly StackPanel _seriesRows = new StackPanel();
        private readonly List<SeriesRow> _series = new List<SeriesRow>();
        private readonly TextBlock _status = new TextBlock { Foreground = Muted, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        private readonly TextBlock _seriesHint = new TextBlock { Foreground = Muted, FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 0) };
        private readonly Button _create;
        private FrameworkElement _seriesPanel, _bridgePanel, _footballPanel, _dynamicFields, _lineUnitsRow, _seriesHeads;
        private TextBlock _xLabel, _xHint;

        // Live range picking (like Excel's RefEdit): the armed box fills in as cells are selected in Excel.
        private enum PickKind { Range, Name }
        private TextBox _armed;
        private PickKind _armedKind;
        private SeriesRow _armedSeries;
        private static readonly Brush ArmedBack = B(0xFF, 0xF7, 0xE6), ArmedBorder = B(0xE0, 0x9B, 0x2D);

        private sealed class SeriesRow
        {
            public TextBox Name, Range;
            public ComboBox Plot;
            public CheckBox Right;
            public FrameworkElement Element;
        }

        public static void ShowFor(IntPtr excelHwnd, ChartSpec draft)
        {
            if (_instance != null) { _instance.Activate(); return; }
            var w = new ChartWizardWindow(draft);
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            _instance = w;
            // Opened from the ribbon: don't take activation from Excel (see Companion.ShowDeferred).
            Companion.ShowInactive(w);
        }

        private ChartWizardWindow(ChartSpec draft)
        {
            Title = "Chexcel chart builder";
            Width = 860;
            Height = 680;
            MinWidth = 700;
            MinHeight = 500;
            WindowStyle = WindowStyle.ToolWindow;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            WindowStartupLocation = WindowStartupLocation.Manual;
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            Closed += (s, e) => { if (_instance == this) _instance = null; ChartWizardController.StopWatching(); };
            Loaded += (s, e) => ChartWizardController.StartWatching(OnExcelSelection);
            PreviewKeyDown += (s, e) =>
            {
                if (_armed != null && (e.Key == Key.Escape || e.Key == Key.Enter)) { e.Handled = true; Disarm(); }
            };

            _create = PrimaryButton("Create chart");
            _create.Click += (s, e) => Create();

            var root = new DockPanel();
            root.Children.Add(Docked(Header(), Dock.Top));
            root.Children.Add(Docked(Footer(), Dock.Bottom));

            var body = new Grid();
            body.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(250) });
            body.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            body.Children.Add(TypeTiles());
            var form = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = Form(), Padding = new Thickness(16, 12, 16, 12) };
            Grid.SetColumn(form, 1);
            body.Children.Add(form);
            root.Children.Add(body);
            Content = root;

            foreach (var cb in new[] { _dynamic, _stacked, _labels, _legend }) ResultsWindow.ToggleWithoutCapture(cb);
            Load(draft);
        }

        // ======================= layout =======================

        private FrameworkElement Header()
        {
            var b = new Border { Background = TealDark, Padding = new Thickness(14, 9, 14, 9) };
            var sp = new StackPanel();
            sp.Children.Add(new TextBlock { Text = "Chart builder", Foreground = Brushes.White, FontSize = 15, FontWeight = FontWeights.SemiBold });
            var steps = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 4, 0, 0) };
            foreach (var (n, text) in new[] { ("1", "Select the data in Excel, click Use Excel selection"), ("2", "Pick a chart type"), ("3", "Adjust, then Create") })
            {
                steps.Children.Add(new Border
                {
                    Background = B(0x2A, 0x8C, 0x8A), CornerRadius = new CornerRadius(9), Width = 18, Height = 18, Margin = new Thickness(0, 0, 6, 0),
                    Child = new TextBlock { Text = n, Foreground = Brushes.White, FontSize = 11, FontWeight = FontWeights.Bold, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center },
                });
                steps.Children.Add(new TextBlock { Text = text, Foreground = B(0xCF, 0xE8, 0xE6), FontSize = 11.5, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 18, 0) });
            }
            sp.Children.Add(steps);
            b.Child = sp;
            return b;
        }

        private FrameworkElement Footer()
        {
            var b = new Border { Background = TealPale, BorderBrush = TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(14, 8, 14, 8) };
            var dp = new DockPanel();
            var buttons = new StackPanel { Orientation = Orientation.Horizontal };
            var close = QuietButton("Close");
            close.Click += (s, e) => Close();
            buttons.Children.Add(close);
            buttons.Children.Add(_create);
            dp.Children.Add(Docked(buttons, Dock.Right));
            dp.Children.Add(_status);
            b.Child = dp;
            return b;
        }

        private FrameworkElement TypeTiles()
        {
            var panel = new StackPanel { Margin = new Thickness(10, 10, 6, 10) };
            panel.Children.Add(Caption("Chart type"));
            foreach (var (id, title, description) in TypeInfo)
            {
                var g = new Grid();
                g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(46) });
                g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
                var preview = Preview(id);
                preview.VerticalAlignment = VerticalAlignment.Center;
                g.Children.Add(preview);
                var sp = new StackPanel();
                sp.Children.Add(new TextBlock { Text = title, FontWeight = FontWeights.SemiBold, Foreground = Ink });
                sp.Children.Add(new TextBlock { Text = description, Foreground = Muted, FontSize = 10.5, TextWrapping = TextWrapping.Wrap });
                Grid.SetColumn(sp, 1);
                g.Children.Add(sp);
                var tile = new Border
                {
                    Child = g, Padding = new Thickness(6, 5, 8, 5), Margin = new Thickness(0, 0, 0, 5),
                    BorderBrush = TealLine, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(4),
                    Background = Brushes.White, Cursor = Cursors.Hand,
                };
                string captured = id;
                tile.MouseLeftButtonUp += (s, e) => SelectTemplate(captured);
                _tiles[id] = tile;
                panel.Children.Add(tile);
            }
            return new Border
            {
                BorderBrush = TealLine, BorderThickness = new Thickness(0, 0, 1, 0), Background = B(0xFA, 0xFD, 0xFD),
                Child = new ScrollViewer { VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Content = panel },
            };
        }

        /// <summary>A small drawing of each chart type for its tile (36 × 26).</summary>
        private static FrameworkElement Preview(string id)
        {
            var c = new Canvas { Width = 36, Height = 26, ClipToBounds = true };
            void Rect(double x, double y, double w, double h, Brush b) { var r = new Rectangle { Width = w, Height = h, Fill = b }; Canvas.SetLeft(r, x); Canvas.SetTop(r, y); c.Children.Add(r); }
            void Line(Brush b, double thick, params double[] xy)
            {
                var pl = new Polyline { Stroke = b, StrokeThickness = thick, StrokeLineJoin = PenLineJoin.Round };
                for (int i = 0; i < xy.Length; i += 2) pl.Points.Add(new Point(xy[i], xy[i + 1]));
                c.Children.Add(pl);
            }
            void Area(Brush b, params double[] xy)
            {
                var pg = new Polygon { Fill = b };
                for (int i = 0; i < xy.Length; i += 2) pg.Points.Add(new Point(xy[i], xy[i + 1]));
                c.Children.Add(pg);
            }
            void Slice(Brush b, double start, double sweep, double hole)
            {
                double cx = 18, cy = 13, r = 12;
                Point P(double a, double rr) => new Point(cx + rr * Math.Cos(a * Math.PI / 180), cy + rr * Math.Sin(a * Math.PI / 180));
                var fig = new PathFigure { StartPoint = P(start, r), IsClosed = true };
                fig.Segments.Add(new ArcSegment(P(start + sweep, r), new Size(r, r), 0, sweep > 180, SweepDirection.Clockwise, true));
                if (hole > 0)
                {
                    fig.Segments.Add(new LineSegment(P(start + sweep, hole), true));
                    fig.Segments.Add(new ArcSegment(P(start, hole), new Size(hole, hole), 0, sweep > 180, SweepDirection.Counterclockwise, true));
                }
                else fig.Segments.Add(new LineSegment(new Point(cx, cy), true));
                c.Children.Add(new Path { Fill = b, Data = new PathGeometry(new[] { fig }) });
            }
            switch (id)
            {
                case Templates.Column: Rect(3, 12, 6, 13, TealMid); Rect(11, 6, 6, 19, TealDark); Rect(19, 9, 6, 16, TealMid); Rect(27, 3, 6, 22, TealDark); break;
                case Templates.Bar: Rect(1, 2, 26, 5, TealDark); Rect(1, 10, 34, 5, TealMid); Rect(1, 18, 18, 5, TealDark); break;
                case Templates.Line: Line(TealDark, 2.2, 1, 20, 9, 14, 17, 16, 25, 7, 35, 3); Line(PreviewLight, 2.2, 1, 24, 10, 21, 18, 22, 26, 17, 35, 14); break;
                case Templates.Area: Area(PreviewLight, 0, 26, 0, 14, 9, 9, 18, 12, 27, 5, 36, 3, 36, 26); Area(TealDark, 0, 26, 0, 20, 9, 17, 18, 19, 27, 14, 36, 13, 36, 26); break;
                case Templates.ColumnLine: Rect(3, 12, 6, 13, TealMid); Rect(11, 8, 6, 17, TealMid); Rect(19, 10, 6, 15, TealMid); Rect(27, 5, 6, 20, TealMid); Line(Accent, 2.4, 2, 9, 12, 3, 22, 7, 34, 2); break;
                case Templates.AreaLine: Area(PreviewLight, 0, 26, 0, 16, 9, 12, 18, 14, 27, 9, 36, 8, 36, 26); Line(Accent, 2.4, 0, 9, 9, 5, 18, 7, 27, 3, 36, 2); break;
                case Templates.Pie: Slice(TealDark, -90, 150, 0); Slice(TealMid, 60, 110, 0); Slice(PreviewLight, 170, 100, 0); break;
                case Templates.Doughnut: Slice(TealDark, -90, 150, 6); Slice(TealMid, 60, 110, 6); Slice(PreviewLight, 170, 100, 6); break;
                case Templates.Scatter:
                    foreach (var (x, y) in new[] { (4.0, 20.0), (9.0, 17.0), (13.0, 18.0), (17.0, 12.0), (22.0, 11.0), (26.0, 7.0), (31.0, 5.0), (12.0, 10.0), (28.0, 14.0) })
                    { var e = new Ellipse { Width = 4.5, Height = 4.5, Fill = TealDark }; Canvas.SetLeft(e, x - 2.25); Canvas.SetTop(e, y - 2.25); c.Children.Add(e); }
                    break;
                case Templates.Bridge: Rect(2, 6, 6, 19, TealDark); Rect(10, 2, 6, 4, B(0x3C, 0x7A, 0x4B)); Rect(18, 2, 6, 9, B(0xB2, 0x3A, 0x3A)); Rect(26, 11, 7, 14, TealDark); break;
                case Templates.Football: Rect(8, 2, 20, 5, TealDark); Rect(4, 10, 18, 5, TealMid); Rect(13, 18, 21, 5, TealDark); break;
            }
            return c;
        }

        private FrameworkElement Form()
        {
            var f = new StackPanel();

            // ---- data ----
            var dataHead = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            var use = PrimaryButton("Use Excel selection");
            use.Margin = new Thickness(0);
            use.ToolTip = "Read labels and numbers from the selection.";
            use.Click += (s, e) => UseSelection();
            dataHead.Children.Add(Docked(use, Dock.Right));
            dataHead.Children.Add(Caption("Data"));
            f.Children.Add(dataHead);
            f.Children.Add(new TextBlock
            {
                Text = "Select the data in Excel, then click Use Excel selection.",
                Foreground = Muted, FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 8),
            });

            var xField = Field("X-axis labels", "The timeline or category names (one row or column)", _x);
            _xLabel = (TextBlock)((StackPanel)xField).Children[0];
            _xHint = (TextBlock)((StackPanel)xField).Children[1];
            f.Children.Add(xField);

            var series = new StackPanel();
            series.Children.Add(new TextBlock { Text = "Series", Foreground = Ink, FontWeight = FontWeights.SemiBold });
            var heads = SeriesGrid();
            heads.Margin = new Thickness(0, 2, 0, 2);
            Place(heads, new TextBlock { Text = "Name", Foreground = Muted, FontSize = 11 }, 0);
            Place(heads, new TextBlock { Text = "Values", Foreground = Muted, FontSize = 11, Margin = new Thickness(6, 0, 0, 0) }, 2);
            Place(heads, new TextBlock { Text = "Plot as", Foreground = Muted, FontSize = 11, Margin = new Thickness(6, 0, 0, 0) }, 4);
            Place(heads, new TextBlock { Text = "Right axis", Foreground = Muted, FontSize = 11, HorizontalAlignment = HorizontalAlignment.Center }, 5);
            _seriesHeads = heads;
            series.Children.Add(heads);
            series.Children.Add(_seriesRows);
            var add = QuietButton("+ Add series");
            add.Margin = new Thickness(0, 4, 0, 0);
            add.HorizontalAlignment = HorizontalAlignment.Left;
            add.Click += (s, e) => { var r = AddSeries(new SeriesSpec()); Arm(r.Range, PickKind.Range, r); };
            series.Children.Add(add);
            series.Children.Add(_seriesHint);
            _seriesPanel = series;
            f.Children.Add(series);

            var bridge = new StackPanel();
            bridge.Children.Add(Field("Values", "Opening total, then each movement (+ / −), then the closing total", _values));
            _bridgePanel = bridge;
            f.Children.Add(bridge);

            var football = new StackPanel();
            football.Children.Add(Field("Low values", "Bottom of each range", _low));
            football.Children.Add(Field("High values", "Top of each range", _high));
            _footballPanel = football;
            f.Children.Add(football);

            // ---- options ----
            var options = new StackPanel { Margin = new Thickness(0, 12, 0, 0) };
            options.Children.Add(Caption("Options"));
            options.Children.Add(Field("Chart title", "Optional", _title, withButton: false));
            _title.GotKeyboardFocus += (s, e) => Disarm();
            options.Children.Add(Labelled("Units", _units));
            _lineUnitsRow = Labelled("Right axis units", _lineUnits);
            options.Children.Add(_lineUnitsRow);
            var checks = new WrapPanel { Margin = new Thickness(0, 2, 0, 0) };
            foreach (var cb in new[] { _stacked, _labels, _legend }) { cb.Margin = new Thickness(0, 2, 18, 2); checks.Children.Add(cb); }
            options.Children.Add(checks);
            f.Children.Add(options);

            // ---- dynamic range ----
            var dyn = new StackPanel { Margin = new Thickness(0, 12, 0, 0) };
            dyn.Children.Add(Caption("Dynamic range"));
            dyn.Children.Add(_dynamic);
            var dynFields = new StackPanel { Margin = new Thickness(18, 4, 0, 0) };
            dynFields.Children.Add(Field("Number of items", "Cell holding the count (e.g. construction months = 12), or a number", _count));
            dynFields.Children.Add(Field("Start at item", "Optional: first item to show. Blank = 1", _start));
            _dynamicFields = dynFields;
            dyn.Children.Add(dynFields);
            _dynamic.Checked += (s, e) => _dynamicFields.Visibility = Visibility.Visible;
            _dynamic.Unchecked += (s, e) => _dynamicFields.Visibility = Visibility.Collapsed;
            f.Children.Add(dyn);

            // ---- placement ----
            var output = new StackPanel { Margin = new Thickness(0, 12, 0, 0) };
            output.Children.Add(Caption("Placement"));
            output.Children.Add(Field("Place chart at", "Top-left cell for the chart", _anchor));
            f.Children.Add(output);
            return f;
        }

        // ======================= behaviour =======================

        private void Load(ChartSpec d)
        {
            _title.Text = d.Title ?? "";
            _anchor.Text = d.Anchor ?? "";
            _dynamicFields.Visibility = Visibility.Collapsed;
            ApplyData(d, quiet: true);
            SelectTemplate(Templates.UsesSeries(d.Template ?? "") ? (d.Template == Templates.Debt ? Templates.ColumnLine : d.Template) : d.Template ?? Templates.Column);
        }

        /// <summary>Fills the data boxes from a read of the Excel selection (replacing what was there).</summary>
        private void ApplyData(ChartSpec d, bool quiet)
        {
            if (d.Series.Count == 0)
            {
                if (_series.Count == 0) AddSeries(new SeriesSpec());
                if (!quiet) Fail("Select a block of numbers in Excel first (with their labels), then click Use Excel selection.");
                return;
            }
            _x.Text = d.XRange ?? "";
            foreach (var r in _series.ToList()) RemoveSeries(r);
            foreach (var s in d.Series) AddSeries(s);
            // The first series doubles as bridge values / football lows, the second as football highs.
            _values.Text = d.Series[0].Range;
            _low.Text = d.Series[0].Range;
            _high.Text = d.Series.Count >= 2 ? d.Series[1].Range : "";
            ApplyTypeDefaults();
            if (!quiet)
            {
                _status.Foreground = TealDark;
                _status.Text = $"Read {d.Series.Count} series" + (string.IsNullOrEmpty(d.XRange) ? " (no x-axis labels found: pick them if you want them)." : " and the x-axis labels. Pick a chart type, then Create.");
            }
        }

        private void UseSelection()
        {
            Disarm();
            ChartWizardController.RequestFromSelection(spec => ApplyData(spec, quiet: false));
        }

        private void SelectTemplate(string id)
        {
            _template = id;
            foreach (var kv in _tiles)
            {
                bool on = kv.Key == id;
                kv.Value.Background = on ? TealSelect : Brushes.White;
                kv.Value.BorderBrush = on ? TealMid : TealLine;
                kv.Value.BorderThickness = new Thickness(on ? 2 : 1);
            }
            bool series = Templates.UsesSeries(id);
            _seriesPanel.Visibility = series ? Visibility.Visible : Visibility.Collapsed;
            _bridgePanel.Visibility = id == Templates.Bridge ? Visibility.Visible : Visibility.Collapsed;
            _footballPanel.Visibility = id == Templates.Football ? Visibility.Visible : Visibility.Collapsed;
            _stacked.Visibility = Templates.CanStack(id) ? Visibility.Visible : Visibility.Collapsed;
            _legend.Visibility = series ? Visibility.Visible : Visibility.Collapsed;
            switch (id)
            {
                case Templates.Bar: case Templates.Football: case Templates.Bridge: _xLabel.Text = "Bar labels"; _xHint.Text = "The category names (one row or column)"; break;
                case Templates.Pie: case Templates.Doughnut: _xLabel.Text = "Slice labels"; _xHint.Text = "The name of each slice (one row or column)"; break;
                case Templates.Scatter: _xLabel.Text = "X values"; _xHint.Text = "Numbers for the horizontal axis (one row or column)"; break;
                default: _xLabel.Text = "X-axis labels"; _xHint.Text = "The timeline or category names (one row or column)"; break;
            }
            _seriesHint.Text = id == Templates.Pie || id == Templates.Doughnut ? "Pie and doughnut charts show the first series only."
                : id == Templates.Scatter ? "Each series is plotted against the x values."
                : Templates.IsCombo(id) ? "The last series is a line."
                : "";
            ApplyTypeDefaults();
            _status.Text = "";
        }

        /// <summary>Plot-as and right-axis columns only where they mean something; combo types preset the last series as a line.</summary>
        private void ApplyTypeDefaults()
        {
            string id = _template;
            bool plot = id == Templates.Column || id == Templates.Line || id == Templates.Area || Templates.IsCombo(id);
            bool right = Templates.HasAxes(id) && id != Templates.Bar && id != Templates.Scatter;
            _seriesHeads.Visibility = Visibility.Visible;
            for (int i = 0; i < _series.Count; i++)
            {
                var r = _series[i];
                r.Plot.Visibility = plot ? Visibility.Visible : Visibility.Hidden;
                r.Right.Visibility = right ? Visibility.Visible : Visibility.Hidden;
                if (r.Plot.Tag as string == "user") continue;
                bool last = _series.Count > 1 && i == _series.Count - 1;
                string preset = Templates.IsCombo(id) && last ? Plots.Line : Plots.Auto;
                r.Plot.SelectedValue = preset;
                r.Right.IsChecked = id == Templates.ColumnLine && last;
                r.Plot.Tag = null;
            }
            UpdateRightUnits();
        }

        private void UpdateRightUnits() =>
            _lineUnitsRow.Visibility = _series.Any(s => s.Right.IsChecked == true && s.Right.Visibility == Visibility.Visible) ? Visibility.Visible : Visibility.Collapsed;

        private SeriesRow AddSeries(SeriesSpec s)
        {
            // Replace a single empty placeholder row.
            if (_series.Count == 1 && string.IsNullOrWhiteSpace(_series[0].Range.Text) && string.IsNullOrWhiteSpace(_series[0].Name.Text) && !string.IsNullOrWhiteSpace(s.Range))
                RemoveSeries(_series[0]);

            var row = new SeriesRow
            {
                Name = Box(), Range = Box(),
                Plot = new ComboBox { SelectedValuePath = "Tag", Margin = new Thickness(6, 0, 0, 0), VerticalContentAlignment = VerticalAlignment.Center },
                Right = new CheckBox { VerticalAlignment = VerticalAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center },
            };
            foreach (var (tag, label) in new[] { (Plots.Auto, "Chart type"), (Plots.Column, "Column"), (Plots.Line, "Line"), (Plots.Area, "Area") })
                row.Plot.Items.Add(new ComboBoxItem { Content = label, Tag = tag });
            row.Plot.SelectedValue = string.IsNullOrEmpty(s.Plot) ? (s.Line ? Plots.Line : Plots.Auto) : s.Plot;
            row.Plot.DropDownClosed += (o, e) => row.Plot.Tag = "user"; // chosen by the user: keep it when the chart type changes
            row.Right.IsChecked = s.Secondary || s.Line;
            row.Right.Checked += (o, e) => UpdateRightUnits();
            row.Right.Unchecked += (o, e) => UpdateRightUnits();
            ResultsWindow.ToggleWithoutCapture(row.Right);
            row.Name.Text = s.Name ?? "";
            row.Name.ToolTip = "Series name: type text or select a cell";
            row.Range.Text = s.Range ?? "";
            row.Range.ToolTip = "Series values: select one row or column";
            row.Name.GotKeyboardFocus += (o, e) => Arm(row.Name, PickKind.Name, row);
            row.Name.PreviewTextInput += (o, e) => row.Name.Tag = null; // typed by the user: stop auto-naming
            row.Range.GotKeyboardFocus += (o, e) => Arm(row.Range, PickKind.Range, row);
            var pickName = PickButton(() => Arm(row.Name, PickKind.Name, row, takeCurrent: true));
            var pickData = PickButton(() => Arm(row.Range, PickKind.Range, row, takeCurrent: true));
            var remove = QuietButton("✕");
            remove.Margin = new Thickness(6, 0, 0, 0);
            remove.Padding = new Thickness(8, 3, 8, 3);
            remove.Click += (o, e) => { RemoveSeries(row); UpdateRightUnits(); };

            var g = SeriesGrid();
            g.Margin = new Thickness(0, 2, 0, 2);
            row.Range.Margin = new Thickness(6, 0, 0, 0);
            Place(g, row.Name, 0); Place(g, pickName, 1); Place(g, row.Range, 2); Place(g, pickData, 3); Place(g, row.Plot, 4); Place(g, row.Right, 5); Place(g, remove, 6);
            row.Element = g;
            _series.Add(row);
            _seriesRows.Children.Add(g);
            if (_seriesHeads != null) ApplyTypeDefaults();
            return row;
        }

        private static Grid SeriesGrid()
        {
            var g = new Grid();
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(150) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(98) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(62) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            return g;
        }

        private Button PickButton(Action click)
        {
            var b = QuietButton("Pick");
            b.Margin = new Thickness(4, 0, 0, 0);
            b.Padding = new Thickness(7, 2, 7, 2);
            b.ToolTip = "Pick from Excel";
            b.Click += (o, e) => click();
            return b;
        }

        // ======================= live picking =======================

        private void Arm(TextBox box, PickKind kind, SeriesRow series = null, bool takeCurrent = false)
        {
            if (_armed != null && _armed != box) Unmark(_armed);
            _armed = box;
            _armedKind = kind;
            _armedSeries = series;
            box.Background = ArmedBack;
            box.BorderBrush = ArmedBorder;
            box.BorderThickness = new Thickness(2);
            _status.Foreground = TealDark;
            _status.Text = kind == PickKind.Name
                ? "Select the name cell. Enter when done."
                : "Select the cells. Enter when done.";
            if (takeCurrent) ChartWizardController.RequestPicked(p => { if (p != null && _armed == box) Apply(p); });
        }

        private void Disarm()
        {
            if (_armed == null) return;
            Unmark(_armed);
            _armed = null;
            _armedSeries = null;
            _status.Text = "";
        }

        private static void Unmark(TextBox b)
        {
            b.ClearValue(Control.BackgroundProperty);
            b.BorderBrush = TealLine;
            b.BorderThickness = new Thickness(1);
        }

        /// <summary>Selection changed in Excel while a box is armed.</summary>
        private void OnExcelSelection(ChartWizardController.Picked p)
        {
            if (_armed == null || !IsVisible) return;
            Apply(p);
        }

        private void Apply(ChartWizardController.Picked p)
        {
            if (_armedKind == PickKind.Name)
            {
                _armed.Text = "=" + p.FirstCell;
                return;
            }
            // Data: a row picked together with its label fills both name and data.
            if (_armedSeries != null && p.SplitData != null)
            {
                _armedSeries.Range.Text = p.SplitData;
                _armedSeries.Name.Text = p.SplitName;
                return;
            }
            _armed.Text = p.Text;
            if (_armedSeries != null && p.Label != null && (string.IsNullOrWhiteSpace(_armedSeries.Name.Text) || _armedSeries.Name.Tag as string == "auto"))
            {
                _armedSeries.Name.Text = p.Label;
                _armedSeries.Name.Tag = "auto"; // keep following until the user sets a name themselves
            }
            if (_armedSeries != null && p.Label == null && _armedSeries.Name.Tag as string == "auto") _armedSeries.Name.Text = "";
        }

        private void RemoveSeries(SeriesRow row)
        {
            _series.Remove(row);
            _seriesRows.Children.Remove(row.Element);
        }

        private void Create()
        {
            var spec = new ChartSpec
            {
                Template = _template,
                Title = Clean(_title.Text),
                XRange = Clean(_x.Text),
                Units = (string)_units.SelectedValue ?? Units.AsIs,
                LineUnits = (string)_lineUnits.SelectedValue ?? Units.AsIs,
                Stacked = Templates.CanStack(_template) && _stacked.IsChecked == true,
                DataLabels = _labels.IsChecked == true,
                Legend = _legend.IsChecked == true,
                Anchor = Clean(_anchor.Text),
            };
            if (_dynamic.IsChecked == true)
            {
                spec.CountRef = Clean(_count.Text);
                spec.StartRef = Clean(_start.Text);
                if (spec.CountRef == null) { Fail("Choose the cell that holds the number of items, or untick “dynamic range”."); return; }
            }
            switch (_template)
            {
                case Templates.Bridge:
                    spec.ValuesRange = Clean(_values.Text);
                    if (spec.ValuesRange == null) { Fail("Choose the bridge values."); return; }
                    break;
                case Templates.Football:
                    spec.LowRange = Clean(_low.Text);
                    spec.HighRange = Clean(_high.Text);
                    if (spec.LowRange == null || spec.HighRange == null) { Fail("Choose both the low and the high values."); return; }
                    break;
                default:
                    spec.Series = _series.Where(s => !string.IsNullOrWhiteSpace(s.Range.Text))
                        .Select(s => new SeriesSpec
                        {
                            Name = Clean(s.Name.Text),
                            Range = Clean(s.Range.Text),
                            Plot = s.Plot.Visibility == Visibility.Visible ? (string)s.Plot.SelectedValue ?? Plots.Auto : Plots.Auto,
                            Secondary = s.Right.Visibility == Visibility.Visible && s.Right.IsChecked == true,
                        }).ToList();
                    if (spec.Series.Count == 0) { Fail("Add at least one series (select the data in Excel and click Use Excel selection)."); return; }
                    break;
            }

            Disarm();
            _create.IsEnabled = false;
            _status.Foreground = Muted;
            _status.Text = "Building…";
            ChartWizardController.RequestBuild(spec, (ok, message) =>
            {
                _create.IsEnabled = true;
                _status.Foreground = ok ? TealDark : Error;
                _status.Text = message;
            });
        }

        private void Fail(string message)
        {
            _status.Foreground = Error;
            _status.Text = message;
        }

        private static string Clean(string s) => string.IsNullOrWhiteSpace(s) ? null : s.Trim();

        private static CheckBox Check(string text, bool on = false) => new CheckBox { Content = text, IsChecked = on, Foreground = Ink, Margin = new Thickness(0, 2, 0, 6) };

        // ======================= small builders =======================

        private FrameworkElement Field(string label, string hint, TextBox box, bool withButton = true)
        {
            var sp = new StackPanel { Margin = new Thickness(0, 0, 0, 8) };
            sp.Children.Add(new TextBlock { Text = label, Foreground = Ink, FontWeight = FontWeights.SemiBold });
            if (!string.IsNullOrEmpty(hint)) sp.Children.Add(new TextBlock { Text = hint, Foreground = Muted, FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 2) });
            var dp = new DockPanel();
            if (withButton)
            {
                var use = PickButton(() => Arm(box, PickKind.Range, null, takeCurrent: true));
                dp.Children.Add(Docked(use, Dock.Right));
                box.GotKeyboardFocus += (s, e) => Arm(box, PickKind.Range);
                box.ToolTip = "Click here, then select the cells in Excel";
            }
            dp.Children.Add(box);
            sp.Children.Add(dp);
            return sp;
        }

        private static FrameworkElement Labelled(string label, FrameworkElement control)
        {
            var dp = new DockPanel { Margin = new Thickness(0, 4, 0, 6) };
            var t = new TextBlock { Text = label, Width = 110, Foreground = Ink, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center };
            dp.Children.Add(Docked(t, Dock.Left));
            control.HorizontalAlignment = HorizontalAlignment.Left;
            dp.Children.Add(control);
            return dp;
        }

        private static TextBlock Caption(string text) =>
            new TextBlock { Text = text.ToUpperInvariant(), Foreground = TealMid, FontSize = 11, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 4, 0, 6) };

        private static TextBox Box() => new TextBox { Padding = new Thickness(5, 3, 5, 3), BorderBrush = TealLine, VerticalContentAlignment = VerticalAlignment.Center };

        private static ComboBox UnitsBox()
        {
            var cb = new ComboBox { Width = 170, SelectedValuePath = "Tag" };
            foreach (var (id, label) in new[] { (Units.AsIs, "As is (1,234)"), (Units.Thousands, "Thousands (1k)"), (Units.Millions, "Millions (1.2m)"), (Units.Percent, "Percent (12.3%)"), (Units.Multiple, "Multiple (1.25x)") })
                cb.Items.Add(new ComboBoxItem { Content = label, Tag = id });
            cb.SelectedIndex = 0;
            return cb;
        }

        private static Button PrimaryButton(string text) => MakeButton(text, Brushes.White, TealMid, B(0x0E, 0x5B, 0x5E));
        private static Button QuietButton(string text) => MakeButton(text, TealDark, TealPale, TealSelect);

        private static Button MakeButton(string text, Brush fg, Brush bg, Brush hover)
        {
            var template = new ControlTemplate(typeof(Button));
            var border = new FrameworkElementFactory(typeof(Border), "Bd");
            border.SetValue(Border.BackgroundProperty, bg);
            border.SetValue(Border.CornerRadiusProperty, new CornerRadius(3));
            border.SetValue(Border.PaddingProperty, new TemplateBindingExtension(Control.PaddingProperty));
            border.SetValue(Border.BorderBrushProperty, TealLine);
            border.SetValue(Border.BorderThicknessProperty, new Thickness(bg == TealPale ? 1 : 0));
            var content = new FrameworkElementFactory(typeof(ContentPresenter));
            content.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center);
            content.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center);
            border.AppendChild(content);
            template.VisualTree = border;
            var over = new Trigger { Property = IsMouseOverProperty, Value = true };
            over.Setters.Add(new Setter(Border.BackgroundProperty, hover, "Bd"));
            template.Triggers.Add(over);
            var disabled = new Trigger { Property = IsEnabledProperty, Value = false };
            disabled.Setters.Add(new Setter(OpacityProperty, 0.5));
            template.Triggers.Add(disabled);
            var button = new Button { Content = text, Foreground = fg, Template = template, Padding = new Thickness(12, 4, 12, 4), Margin = new Thickness(6, 0, 0, 0), Cursor = Cursors.Hand };
            ResultsWindow.ClickWithoutCapture(button);
            return button;
        }

        private static T Docked<T>(T e, Dock d) where T : UIElement { DockPanel.SetDock(e, d); return e; }
        private static void Place(Grid g, UIElement e, int col) { Grid.SetColumn(e, col); g.Children.Add(e); }

        private static Brush B(byte r, byte g, byte b)
        {
            var br = new SolidColorBrush(Color.FromRgb(r, g, b));
            br.Freeze();
            return br;
        }
    }
}
