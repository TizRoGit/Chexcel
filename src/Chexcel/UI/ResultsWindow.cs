using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using ExcelDna.Integration;
using Chexcel.Explorer;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.UI
{
    /// <summary>One line in a results list.</summary>
    internal sealed class ResultRow
    {
        public string[] Cells { get; set; }
        /// <summary>Where Enter / double-click goes.</summary>
        public NavTarget Target { get; set; }
        /// <summary>Second location (e.g. the other workbook in a compare); Shift+Enter goes there.</summary>
        public NavTarget Target2 { get; set; }
        public object Tag { get; set; }
        /// <summary>Emphasised row (bold).</summary>
        public bool Strong { get; set; }
        /// <summary>A result that became an error (listed before other result changes).</summary>
        public bool NewError { get; set; }
        public FontWeight Weight => Strong ? FontWeights.SemiBold : FontWeights.Normal;
    }

    /// <summary>An action button under the list, run on the selected rows (on Excel's thread).</summary>
    internal sealed class ResultAction
    {
        public string Label { get; set; }
        public bool NeedsSelection { get; set; } = true;
        /// <summary>Runs on Excel's thread; returns a status message.</summary>
        public Func<IList<ResultRow>, string> Run { get; set; }
        /// <summary>Optional confirmation question (UI thread, before running).</summary>
        public Func<IList<ResultRow>, string> Confirm { get; set; }
        /// <summary>Remove the processed rows from the list afterwards.</summary>
        public bool RemovesRows { get; set; }
    }

    internal sealed class ResultSpec
    {
        public string Key { get; set; }
        public string Title { get; set; }
        public string Subtitle { get; set; }
        /// <summary>A prominent warning banner under the title (amber), for things the user must act on.</summary>
        public string Warning { get; set; }
        public string[] Columns { get; set; }
        public double[] Widths { get; set; }
        public List<ResultRow> Rows { get; set; } = new List<ResultRow>();
        public List<ResultAction> Actions { get; set; } = new List<ResultAction>();
        public string Hint { get; set; } = "Enter / double-click: go to cell · type to filter · Ctrl+C copy";
        /// <summary>If set, Enter / double-click runs this action on the selected row instead of going to a cell.</summary>
        public ResultAction EnterAction { get; set; }
        /// <summary>Excel follows the selected row as you move through the list (Previous / Next buttons, F8 / Shift+F8).</summary>
        public bool FollowSelection { get; set; }
        /// <summary>With <see cref="FollowSelection"/>: label of the checkbox that also selects <see cref="ResultRow.Target2"/> (e.g. the original workbook).</summary>
        public string FollowBothLabel { get; set; }
    }

    /// <summary>Teal results list used by the audit tools (scans, unique formulas, names, pathfinder, compare). UI thread.</summary>
    internal sealed class ResultsWindow : Window
    {
        private static readonly Dictionary<string, ResultsWindow> Open = new Dictionary<string, ResultsWindow>();

        internal static readonly Brush TealDark = B(0x0E, 0x5B, 0x5E), TealMid = B(0x2A, 0x8C, 0x8A), TealLine = B(0xB9, 0xDA, 0xD8),
                                      TealPale = B(0xEE, 0xF7, 0xF6), TealSelect = B(0xCD, 0xE9, 0xE6), Ink = B(0x1E, 0x2A, 0x2B),
                                      Muted = B(0x5E, 0x8A, 0x87);

        private readonly ResultSpec _spec;
        private readonly ObservableCollection<ResultRow> _view = new ObservableCollection<ResultRow>();
        private readonly ListView _list = new ListView { BorderThickness = new Thickness(0), SelectionMode = SelectionMode.Extended };
        private readonly TextBox _filter = new TextBox { Padding = new Thickness(5, 3, 5, 3), BorderBrush = TealLine, MinWidth = 220 };
        private readonly TextBlock _count = new TextBlock { Foreground = Muted, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 0, 0) };
        private readonly TextBlock _status = new TextBlock { Foreground = Muted, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
        private readonly TextBlock _position = new TextBlock { Foreground = Muted, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 0, 0) };
        private readonly CheckBox _follow = new CheckBox { Content = "Go to as I move", IsChecked = true, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(14, 0, 0, 0) };
        private readonly CheckBox _both = new CheckBox { IsChecked = true, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12, 0, 0, 0) };
        private readonly System.Windows.Threading.DispatcherTimer _followTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(110) };

        public static void Show(IntPtr excelHwnd, ResultSpec spec)
        {
            // Test runs: the list as tab-separated text in that folder (<key>.tsv), no window.
            var dumpDir = Environment.GetEnvironmentVariable("CHEXCEL_RESULTS_DUMP");
            if (!string.IsNullOrEmpty(dumpDir))
            {
                try
                {
                    var lines = new List<string> { spec.Title ?? "", spec.Subtitle ?? "", string.Join("\t", spec.Columns ?? new string[0]) };
                    foreach (var r in spec.Rows ?? new List<ResultRow>())
                        lines.Add(string.Join("\t", (r.Cells ?? new string[0]).Select(c => (c ?? "").Replace("\t", " ").Replace("\r", "").Replace("\n", " "))));
                    System.IO.File.WriteAllLines(System.IO.Path.Combine(dumpDir, (spec.Key ?? spec.Title ?? "results") + ".tsv"), lines, new System.Text.UTF8Encoding(false));
                }
                catch (Exception ex) { Infrastructure.Log.Error("Results dump", ex); }
                return;
            }
            if (spec.Key != null && Open.TryGetValue(spec.Key, out var old)) old.Close();
            var w = new ResultsWindow(spec);
            Companion.Attach(w, excelHwnd);
            // Buttons and check boxes click without activating (an inactive window otherwise eats the first click).
            Companion.ActivateOnlyForTyping(w);
            if (spec.Key != null) Open[spec.Key] = w;
            Companion.ShowAndActivate(w, () => { w._list.Focus(); if (w._view.Count > 0) w._list.SelectedIndex = 0; });
        }

        private ResultsWindow(ResultSpec spec)
        {
            _spec = spec;
            Title = "Chexcel – " + spec.Title;
            // A compact default; wide lists scroll sideways rather than open a huge window.
            Width = Math.Min(820, Math.Max(520, (spec.Widths?.Sum() ?? 600) + 40));
            Height = 440;
            MinWidth = 420;
            MinHeight = 260;
            WindowStyle = WindowStyle.ToolWindow;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            Closed += (s, e) => { if (spec.Key != null && Open.TryGetValue(spec.Key, out var w) && w == this) Open.Remove(spec.Key); };

            var root = new DockPanel();

            // Header
            var header = new Border { Background = TealDark, Padding = new Thickness(12, 8, 12, 8) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = spec.Title, Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            if (!string.IsNullOrEmpty(spec.Subtitle))
                hs.Children.Add(new TextBlock { Text = spec.Subtitle, Foreground = B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0) });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            if (!string.IsNullOrEmpty(spec.Warning))
            {
                var warn = new Border
                {
                    Background = B(0xFF, 0xF1, 0xC2), BorderBrush = B(0xE0, 0x8A, 0x10), BorderThickness = new Thickness(0, 0, 0, 2),
                    Padding = new Thickness(12, 8, 12, 8),
                };
                var wp = new DockPanel();
                var icon = new TextBlock { Text = "⚠", FontSize = 22, Foreground = B(0xC0, 0x60, 0x00), Margin = new Thickness(0, 0, 10, 0), VerticalAlignment = VerticalAlignment.Top };
                DockPanel.SetDock(icon, Dock.Left);
                wp.Children.Add(icon);
                wp.Children.Add(new TextBlock { Text = spec.Warning, Foreground = B(0x5A, 0x33, 0x00), FontSize = 12.5, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center });
                warn.Child = wp;
                DockPanel.SetDock(warn, Dock.Top);
                root.Children.Add(warn);
            }

            // Filter bar
            var bar = new DockPanel { Margin = new Thickness(12, 8, 12, 6) };
            bar.Children.Add(new TextBlock { Text = "Filter", Foreground = Ink, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0) });
            bar.Children.Add(_filter);
            bar.Children.Add(_count);
            if (spec.FollowSelection)
            {
                // Difference navigator: previous / next, and Excel follows the selected row.
                var prev = Button("◀ Previous", primary: false);
                var next = Button("Next ▶", primary: false);
                prev.ToolTip = "Previous difference (Shift+F8)";
                next.ToolTip = "Next difference (F8)";
                prev.Click += (s, e) => Step(-1);
                next.Click += (s, e) => Step(+1);
                prev.Margin = new Thickness(14, 0, 0, 0);
                bar.Children.Add(prev);
                bar.Children.Add(next);
                bar.Children.Add(_position);
                bar.Children.Add(ToggleWithoutCapture(_follow));
                ToggleWithoutCapture(_both);
                _follow.ToolTip = "Go to each row in Excel as you move.";
                if (spec.FollowBothLabel != null)
                {
                    _both.Content = spec.FollowBothLabel;
                    _both.ToolTip = "Also go to the matching cell in the other workbook.";
                    bar.Children.Add(_both);
                }
                _followTimer.Tick += (s, e) => { _followTimer.Stop(); FollowNow(); };
                _list.SelectionChanged += (s, e) =>
                {
                    UpdatePosition();
                    // Follow only selections the user makes in the list (not refiltering, not while typing a filter).
                    if (_follow.IsChecked == true && !_filtering && !_filter.IsKeyboardFocusWithin) { _followTimer.Stop(); _followTimer.Start(); }
                };
            }
            DockPanel.SetDock(bar, Dock.Top);
            root.Children.Add(bar);
            _filter.TextChanged += (s, e) => ApplyFilter();

            // Footer: actions + export + close
            var footer = new Border { Background = TealPale, BorderBrush = TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 7, 12, 7) };
            var fp = new DockPanel();
            var right = new StackPanel { Orientation = Orientation.Horizontal };
            foreach (var a in spec.Actions)
            {
                var btn = Button(a.Label, primary: false);
                var action = a;
                btn.Click += (s, e) => RunAction(action);
                right.Children.Add(btn);
            }
            var export = Button("Export to sheet", primary: false);
            export.Click += (s, e) => Export();
            right.Children.Add(export);
            var close = Button("Close", primary: true);
            close.Click += (s, e) => Close();
            right.Children.Add(close);
            DockPanel.SetDock(right, Dock.Right);
            fp.Children.Add(right);
            var left = new StackPanel();
            left.Children.Add(_status);
            left.Children.Add(new TextBlock { Text = spec.Hint, Foreground = Muted, FontSize = 11 });
            fp.Children.Add(left);
            footer.Child = fp;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            // List
            var grid = new GridView();
            for (int i = 0; i < spec.Columns.Length; i++)
            {
                var col = new GridViewColumn
                {
                    Header = spec.Columns[i],
                    Width = spec.Widths != null && i < spec.Widths.Length ? spec.Widths[i] : 140,
                };
                var tb = new FrameworkElementFactory(typeof(TextBlock));
                tb.SetBinding(TextBlock.TextProperty, new Binding($"Cells[{i}]"));
                tb.SetBinding(TextBlock.FontWeightProperty, new Binding("Weight"));
                tb.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
                tb.SetBinding(ToolTipProperty, new Binding($"Cells[{i}]"));
                col.CellTemplate = new DataTemplate { VisualTree = tb };
                grid.Columns.Add(col);
            }
            _list.View = grid;
            _list.ItemsSource = _view;
            _list.ItemContainerStyle = RowStyle();
            _list.MouseDoubleClick += (s, e) => GoTo(false);
            _list.PreviewKeyDown += List_KeyDown;
            root.Children.Add(_list);
            Content = root;

            PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Escape) { e.Handled = true; Close(); }
                else if (e.Key == Key.F8 && spec.FollowSelection) { e.Handled = true; Step((Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? -1 : 1); }
            };
            ApplyFilter();
        }

        private Style RowStyle()
        {
            var style = new Style(typeof(ListViewItem));
            style.Setters.Add(new Setter(HorizontalContentAlignmentProperty, HorizontalAlignment.Stretch));
            style.Setters.Add(new Setter(PaddingProperty, new Thickness(2, 1, 2, 1)));
            return style;
        }

        private bool _filtering;

        private void ApplyFilter()
        {
            _filtering = true;
            try { ApplyFilterCore(); }
            finally { _filtering = false; }
            UpdatePosition();
        }

        private void ApplyFilterCore()
        {
            string f = _filter.Text?.Trim() ?? "";
            _view.Clear();
            foreach (var r in _spec.Rows)
                if (f.Length == 0 || r.Cells.Any(c => c != null && c.IndexOf(f, StringComparison.OrdinalIgnoreCase) >= 0))
                    _view.Add(r);
            _count.Text = f.Length == 0 ? $"{_spec.Rows.Count:N0} rows" : $"{_view.Count:N0} of {_spec.Rows.Count:N0} rows";
        }

        private void List_KeyDown(object sender, KeyEventArgs e)
        {
            bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
            bool shift = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
            if (e.Key == Key.Enter) { e.Handled = true; GoTo(shift); }
            else if (e.Key == Key.C && ctrl) { e.Handled = true; Copy(); }
            else if (!ctrl && e.Key >= Key.A && e.Key <= Key.Z && _filter.Text.Length == 0 && Keyboard.Modifiers == ModifierKeys.None)
            {
                // Start typing to filter.
                _filter.Focus();
            }
        }

        /// <summary>Moves the selection to the previous / next row (wrapping) and lets Excel follow it.</summary>
        private void Step(int delta)
        {
            if (_view.Count == 0) return;
            int i = _list.SelectedIndex;
            i = i < 0 ? (delta > 0 ? 0 : _view.Count - 1) : (i + delta + _view.Count) % _view.Count;
            _list.SelectedIndex = i;
            _list.ScrollIntoView(_list.SelectedItem);
            if (_list.ItemContainerGenerator.ContainerFromIndex(i) is ListViewItem item) item.Focus();
            // Previous / Next / F8 always take Excel there, even from the filter box.
            _followTimer.Stop();
            FollowNow();
        }

        private void UpdatePosition()
        {
            int i = _list.SelectedIndex;
            _position.Text = _view.Count == 0 ? "" : i < 0 ? $"– of {_view.Count:N0}" : $"{i + 1:N0} of {_view.Count:N0}";
        }

        /// <summary>Selects the current row's cell in Excel, leaving the keyboard with this list.</summary>
        private void FollowNow()
        {
            if (!(_list.SelectedItem is ResultRow row)) return;
            var main = row.Target ?? row.Target2;
            var other = _spec.FollowBothLabel != null && _both.IsChecked == true && row.Target != null ? row.Target2 : null;
            if (main == null) return;
            // Going to a cell in another workbook activates that workbook's window; give the keyboard back afterwards.
            bool keep = IsActive;
            var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    if (other != null) Navigator.Goto(other);
                    Navigator.Goto(main);
                    StayInFront(hwnd);
                }
                catch (Exception ex) { Log.Error("Results follow", ex); }
                if (keep)
                {
                    SetForegroundWindow(hwnd);
                    UiThread.Post(() =>
                    {
                        Activate();
                        if (_list.ItemContainerGenerator.ContainerFromItem(_list.SelectedItem) is ListViewItem item) item.Focus();
                    });
                }
            });
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);

        private List<ResultRow> Selected() => _list.SelectedItems.Cast<ResultRow>().ToList();

        private void GoTo(bool second)
        {
            if (!(_list.SelectedItem is ResultRow row)) return;
            if (_spec.EnterAction != null) { RunAction(_spec.EnterAction); return; }
            var t = second ? row.Target2 ?? row.Target : row.Target ?? row.Target2;
            if (t == null) return;
            var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { Navigator.Jump(Navigator.Current(), t); StayInFront(hwnd); }
                catch (Exception ex) { Log.Error("Results go to", ex); }
            });
        }

        /// <summary>Excel thread: after another workbook's window came forward, keep this window in front of it.</summary>
        private void StayInFront(IntPtr hwnd)
        {
            var excel = Navigator.ActiveWindowHwnd();
            Navigator.KeepClearOf(hwnd);
            Companion.FollowOwner(hwnd, excel);
            UiThread.Post(() => Companion.SetExcelHwnd(this, excel));
        }

        private void Copy()
        {
            var rows = Selected();
            if (rows.Count == 0) rows = _view.ToList();
            var sb = new StringBuilder();
            sb.AppendLine(string.Join("\t", _spec.Columns));
            foreach (var r in rows) sb.AppendLine(string.Join("\t", r.Cells.Select(c => (c ?? "").Replace("\t", " "))));
            try { Clipboard.SetText(sb.ToString()); _status.Text = $"Copied {rows.Count:N0} rows."; } catch { }
        }

        private void RunAction(ResultAction a)
        {
            var rows = Selected();
            if (a.NeedsSelection && rows.Count == 0) { _status.Text = "Select one or more rows first."; return; }
            if (a.Confirm != null)
            {
                var question = a.Confirm(rows);
                if (question != null && MessageBox.Show(this, question, "Chexcel", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                    return;
            }
            _status.Text = "Working…";
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string message;
                try { message = a.Run(rows); }
                catch (Exception ex) { Log.Error("Results action " + a.Label, ex); message = "Failed: " + ex.Message; }
                UiThread.Post(() =>
                {
                    _status.Text = message;
                    if (a.RemovesRows)
                    {
                        foreach (var r in rows) _spec.Rows.Remove(r);
                        ApplyFilter();
                    }
                });
            });
        }

        /// <summary>Writes the (filtered) results to a new workbook.</summary>
        private void Export()
        {
            var cols = _spec.Columns;
            var rows = _view.ToList();
            var title = _spec.Title;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    var app = (Excel.Application)ExcelDnaUtil.Application;
                    var wb = app.Workbooks.Add();
                    var ws = (Excel.Worksheet)wb.Worksheets[1];
                    ws.Name = title.Length > 31 ? title.Substring(0, 31) : title.Replace(":", "").Replace("/", "-");
                    var arr = Editing.CellSnapshot.New(rows.Count + 1, cols.Length);
                    for (int c = 0; c < cols.Length; c++) arr[1, c + 1] = cols[c];
                    for (int r = 0; r < rows.Count; r++)
                        for (int c = 0; c < cols.Length; c++)
                        {
                            var v = c < rows[r].Cells.Length ? rows[r].Cells[c] : null;
                            // Keep text as text (formulas shown as text, not evaluated).
                            arr[r + 2, c + 1] = string.IsNullOrEmpty(v) ? null : "'" + v;
                        }
                    Excel.Range rng = ws.Range[ws.Cells[1, 1], ws.Cells[rows.Count + 1, cols.Length]];
                    rng.Value2 = arr;
                    ((Excel.Range)ws.Rows[1]).Font.Bold = true;
                    rng.Columns.AutoFit();
                    UiThread.Post(() => _status.Text = $"Exported {rows.Count:N0} rows to a new workbook.");
                }
                catch (Exception ex)
                {
                    Log.Error("Export results", ex);
                    UiThread.Post(() => _status.Text = "Export failed: " + ex.Message);
                }
            });
        }

        internal static Button Button(string text, bool primary)
        {
            var fg = primary ? Brushes.White : TealDark;
            var bg = primary ? TealMid : TealPale;
            var template = new ControlTemplate(typeof(Button));
            var border = new FrameworkElementFactory(typeof(Border), "Bd");
            border.SetValue(Border.BackgroundProperty, bg);
            border.SetValue(Border.CornerRadiusProperty, new CornerRadius(3));
            border.SetValue(Border.PaddingProperty, new Thickness(12, 4, 12, 4));
            border.SetValue(Border.BorderBrushProperty, TealLine);
            border.SetValue(Border.BorderThicknessProperty, new Thickness(primary ? 0 : 1));
            var content = new FrameworkElementFactory(typeof(ContentPresenter));
            content.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center);
            content.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center);
            border.AppendChild(content);
            template.VisualTree = border;
            var over = new Trigger { Property = IsMouseOverProperty, Value = true };
            over.Setters.Add(new Setter(Border.BackgroundProperty, primary ? TealDark : TealSelect, "Bd"));
            template.Triggers.Add(over);
            // Press mode: fires on mouse-down. Release mode needs mouse capture, which these windows (owned by Excel on
            // another thread) do not always get, so clicks were sometimes lost.
            var button = new Button { Content = text, Foreground = fg, Template = template, Margin = new Thickness(6, 0, 0, 0), Cursor = Cursors.Hand, ClickMode = ClickMode.Press };
            ClickWithoutCapture(button);
            return button;
        }

        /// <summary>
        /// Raises Click straight from the mouse-down. WPF's own button logic only clicks after capturing the mouse,
        /// and capture can fail in a Chexcel window that is not active (it runs on its own thread, owned by Excel),
        /// which lost clicks.
        /// </summary>
        /// <summary>Same for check boxes: toggle on mouse-down.</summary>
        internal static CheckBox ToggleWithoutCapture(CheckBox box)
        {
            box.PreviewMouseLeftButtonDown += (s, e) =>
            {
                if (!box.IsEnabled) return;
                e.Handled = true;
                box.IsChecked = box.IsChecked != true;
            };
            return box;
        }

        internal static void ClickWithoutCapture(System.Windows.Controls.Primitives.ButtonBase button)
        {
            button.PreviewMouseLeftButtonDown += (s, e) =>
            {
                if (!button.IsEnabled) return;
                e.Handled = true;
                // Raised once the mouse event is over: a message box opened inside the mouse-down closed at once
                // without showing (SuperFind's Replace confirmation did nothing).
                button.Dispatcher.BeginInvoke(new Action(() =>
                    button.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent, button))),
                    System.Windows.Threading.DispatcherPriority.Input);
            };
        }

        internal static Brush B(byte r, byte g, byte b)
        {
            var br = new SolidColorBrush(Color.FromRgb(r, g, b));
            br.Freeze();
            return br;
        }
    }
}
