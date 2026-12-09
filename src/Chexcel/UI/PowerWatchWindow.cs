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

namespace Chexcel.UI
{
    /// <summary>
    /// PowerWatch: watched cells with their row label, period, live value and change since the baseline. Stays open
    /// beside Excel and refreshes after every recalculation. UI thread.
    /// </summary>
    internal sealed class PowerWatchWindow : Window
    {
        private static PowerWatchWindow _instance;
        private static IntPtr _openHandle;

        /// <summary>The open PowerWatch window's handle (zero when closed): owner for questions, so they show above it.</summary>
        internal static IntPtr OpenHandle => _openHandle;

        private static readonly Brush ChangedFill = ResultsWindow.B(0xFF, 0xF4, 0xD6), ErrorInk = ResultsWindow.B(0xC0, 0x1E, 0x1E),
                                      UpInk = ResultsWindow.B(0x1D, 0x6B, 0x3A), DownInk = ResultsWindow.B(0xB2, 0x3A, 0x1E);

        private readonly ObservableCollection<WatchRow> _view = new ObservableCollection<WatchRow>();
        private readonly ListView _list = new ListView { BorderThickness = new Thickness(0), SelectionMode = SelectionMode.Extended };
        private readonly TextBlock _status = new TextBlock { Foreground = ResultsWindow.Muted, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
        private readonly TextBlock _count = new TextBlock { Foreground = ResultsWindow.Muted, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(10, 0, 0, 0) };
        private readonly TextBlock _empty = new TextBlock
        {
            Text = "No cells watched.\nSelect cells and click Add selection" + Hotkeys.Hint(CommandIds.PowerWatchAdd) + ".",
            Foreground = ResultsWindow.Muted, TextAlignment = TextAlignment.Center, HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(20), IsHitTestVisible = false,
        };
        private string _firstMessage;

        public static void ShowFor(IntPtr excelHwnd, string message)
        {
            if (_instance != null)
            {
                if (message != null) _instance._status.Text = message;
                if (_instance.WindowState == WindowState.Minimized) _instance.WindowState = WindowState.Normal;
                return;
            }
            var w = new PowerWatchWindow { _firstMessage = message };
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            _instance = w;
            Companion.ShowInactive(w);
        }

        private PowerWatchWindow()
        {
            Title = "Chexcel – PowerWatch";
            Width = 700;
            Height = 330;
            MinWidth = 420;
            MinHeight = 200;
            WindowStyle = WindowStyle.ToolWindow;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            SourceInitialized += (s, e) =>
            {
                Companion.CenterOverExcel(this);
                _openHandle = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            };
            Loaded += (s, e) =>
            {
                string m = _firstMessage;
                ExcelAsyncUtil.QueueAsMacro(() => PowerWatch.Attach(Show, m));
            };
            Closed += (s, e) =>
            {
                if (_instance == this) { _instance = null; _openHandle = IntPtr.Zero; }
                ExcelAsyncUtil.QueueAsMacro(PowerWatch.Detach);
            };
            PreviewKeyDown += (s, e) => { if (e.Key == Key.Escape) { e.Handled = true; Close(); } };

            var root = new DockPanel();

            var header = new Border { Background = ResultsWindow.TealDark, Padding = new Thickness(12, 8, 12, 8) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = "PowerWatch", Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            hs.Children.Add(new TextBlock
            {
                Text = "Change is measured from the baseline.",
                Foreground = ResultsWindow.B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0),
            });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            // Toolbar
            var bar = new WrapPanel { Margin = new Thickness(6, 7, 12, 5) };
            var add = ResultsWindow.Button("+ Add selection", primary: true);
            var remove = ResultsWindow.Button("Remove", primary: false);
            var rename = ResultsWindow.Button("Rename", primary: false);
            var up = ResultsWindow.Button("▲", primary: false);
            var down = ResultsWindow.Button("▼", primary: false);
            var baseline = ResultsWindow.Button("Set baseline", primary: false);
            var explore = ResultsWindow.Button("Explore", primary: false);
            var clear = ResultsWindow.Button("Clear all", primary: false);
            add.ToolTip = "Watch the selected cells" + Hotkeys.Hint(CommandIds.PowerWatchAdd) + ".";
            remove.ToolTip = "Stop watching the selected rows (Delete).";
            rename.ToolTip = "Change the label of the selected row (F2).";
            up.ToolTip = "Move the selected rows up (Alt+↑).";
            down.ToolTip = "Move the selected rows down (Alt+↓).";
            baseline.ToolTip = "Measure change from the current values.";
            explore.ToolTip = "Explore the selected cell.";
            clear.ToolTip = "Remove every watched cell.";
            foreach (var b in new[] { add, remove, rename, up, down, baseline, explore, clear }) bar.Children.Add(b);
            bar.Children.Add(_count);
            DockPanel.SetDock(bar, Dock.Top);
            root.Children.Add(bar);

            var footer = new Border { Background = ResultsWindow.TealPale, BorderBrush = ResultsWindow.TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 6, 12, 6) };
            var fp = new DockPanel();
            var right = new StackPanel { Orientation = Orientation.Horizontal };
            var copy = ResultsWindow.Button("Copy", primary: false);
            var close = ResultsWindow.Button("Close", primary: false);
            copy.ToolTip = "Copy as a table (Ctrl+C).";
            right.Children.Add(copy);
            right.Children.Add(close);
            DockPanel.SetDock(right, Dock.Right);
            fp.Children.Add(right);
            var left = new StackPanel();
            left.Children.Add(_status);
            left.Children.Add(new TextBlock { Text = "Enter: go to · F2: rename · Delete: remove · Alt+↑↓: move", Foreground = ResultsWindow.Muted, FontSize = 11 });
            fp.Children.Add(left);
            footer.Child = fp;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            var grid = new GridView();
            // Most useful first; the rest may run off to the right (scroll or widen the window).
            grid.Columns.Add(Column("Label", nameof(WatchRow.Label), 170, bold: true));
            grid.Columns.Add(Column("Value", nameof(WatchRow.Value), 90, right: true, value: true));
            grid.Columns.Add(Column("Change", nameof(WatchRow.Change), 115, right: true, change: true));
            grid.Columns.Add(Column("Period", nameof(WatchRow.Period), 70));
            grid.Columns.Add(Column("Cell", nameof(WatchRow.Cell), 90));
            grid.Columns.Add(Column("Baseline", nameof(WatchRow.Baseline), 80, right: true));
            grid.Columns.Add(Column("Formula", nameof(WatchRow.Formula), 240, mono: true));
            _list.View = grid;
            _list.ItemsSource = _view;
            _list.ItemContainerStyle = RowStyle();
            _list.MouseDoubleClick += (s, e) => GoTo();
            _list.PreviewKeyDown += List_KeyDown;
            var body = new Grid();
            body.Children.Add(_list);
            body.Children.Add(_empty);
            root.Children.Add(body);
            Content = root;

            add.Click += (s, e) => Run(() => PowerWatch.AddSelection(), focusLast: true);
            remove.Click += (s, e) => Remove();
            rename.Click += (s, e) => Rename();
            up.Click += (s, e) => Move(-1);
            down.Click += (s, e) => Move(+1);
            baseline.Click += (s, e) =>
            {
                var ids = SelectedIds();
                Run(() =>
                {
                    int n = PowerWatch.Rebase(ids.Count > 0 ? ids : null);
                    return n == 1 ? "Baseline set for 1 cell." : $"Baseline set for {n:N0} cells.";
                });
            };
            explore.Click += (s, e) => Explore();
            clear.Click += (s, e) =>
            {
                if (_view.Count == 0) return;
                if (MessageBox.Show(this, $"Stop watching all {_view.Count:N0} cells?", "Chexcel – PowerWatch", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
                Run(() => { int n = PowerWatch.ClearOpen(); return $"Removed {n:N0} cells."; });
            };
            copy.Click += (s, e) => Copy();
            close.Click += (s, e) => Close();
        }

        private static GridViewColumn Column(string header, string path, double width, bool right = false, bool bold = false, bool mono = false, bool value = false, bool change = false)
        {
            var tb = new FrameworkElementFactory(typeof(TextBlock));
            tb.SetBinding(TextBlock.TextProperty, new Binding(path));
            tb.SetBinding(ToolTipProperty, new Binding(path));
            tb.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            if (right) tb.SetValue(TextBlock.TextAlignmentProperty, TextAlignment.Right);
            if (bold) tb.SetValue(TextBlock.FontWeightProperty, FontWeights.SemiBold);
            if (mono) { tb.SetValue(TextBlock.FontFamilyProperty, new FontFamily("Consolas")); tb.SetValue(TextBlock.ForegroundProperty, ResultsWindow.Muted); }
            if (value || change)
            {
                var style = new Style(typeof(TextBlock));
                if (value)
                {
                    var err = new DataTrigger { Binding = new Binding(nameof(WatchRow.IsError)), Value = true };
                    err.Setters.Add(new Setter(TextBlock.ForegroundProperty, ErrorInk));
                    style.Triggers.Add(err);
                    var moved = new DataTrigger { Binding = new Binding(nameof(WatchRow.JustChanged)), Value = true };
                    moved.Setters.Add(new Setter(TextBlock.FontWeightProperty, FontWeights.Bold));
                    style.Triggers.Add(moved);
                }
                else
                {
                    style.Setters.Add(new Setter(TextBlock.ForegroundProperty, DownInk));
                    var up = new DataTrigger { Binding = new Binding(nameof(WatchRow.Change)) { Converter = RiseConverter.Instance }, Value = true };
                    up.Setters.Add(new Setter(TextBlock.ForegroundProperty, UpInk));
                    style.Triggers.Add(up);
                }
                tb.SetValue(StyleProperty, style);
            }
            var col = new GridViewColumn { Header = header, Width = width, CellTemplate = new DataTemplate { VisualTree = tb } };
            return col;
        }

        /// <summary>True for a change text that reads as a rise ("+…").</summary>
        private sealed class RiseConverter : IValueConverter
        {
            public static readonly RiseConverter Instance = new RiseConverter();
            public object Convert(object value, Type t, object p, System.Globalization.CultureInfo c) => value is string s && s.StartsWith("+", StringComparison.Ordinal);
            public object ConvertBack(object value, Type t, object p, System.Globalization.CultureInfo c) => throw new NotSupportedException();
        }

        private Style RowStyle()
        {
            var style = new Style(typeof(ListViewItem));
            style.Setters.Add(new Setter(HorizontalContentAlignmentProperty, HorizontalAlignment.Stretch));
            style.Setters.Add(new Setter(PaddingProperty, new Thickness(2, 2, 2, 2)));
            var changed = new DataTrigger { Binding = new Binding(nameof(WatchRow.Changed)), Value = true };
            changed.Setters.Add(new Setter(BackgroundProperty, ChangedFill));
            style.Triggers.Add(changed);
            return style;
        }

        /// <summary>New rows from Excel's thread: keeps the selection and scroll position.</summary>
        private void Show(List<WatchRow> rows, string message)
        {
            var selected = new HashSet<string>(SelectedIds());
            string focused = (_list.SelectedItem as WatchRow)?.Id;
            bool sameOrder = rows.Count == _view.Count && rows.Select(r => r.Id).SequenceEqual(_view.Select(r => r.Id));
            if (sameOrder) for (int i = 0; i < rows.Count; i++) _view[i] = rows[i];
            else
            {
                _view.Clear();
                foreach (var r in rows) _view.Add(r);
            }
            foreach (var r in _view.Where(r => selected.Contains(r.Id))) _list.SelectedItems.Add(r);
            if (_pendingIndex >= 0 && _list.SelectedItems.Count == 0 && _view.Count > 0)
            {
                _list.SelectedIndex = Math.Min(_pendingIndex, _view.Count - 1);
                focused = (_list.SelectedItem as WatchRow)?.Id;
            }
            _pendingIndex = -1;
            if (focused != null && _view.FirstOrDefault(r => r.Id == focused) is WatchRow f && _list.ItemContainerGenerator.ContainerFromItem(f) is ListViewItem item && _list.IsKeyboardFocusWithin)
                item.Focus();
            _empty.Visibility = rows.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            int changed = rows.Count(r => r.Changed);
            _count.Text = rows.Count == 0 ? "" : $"{rows.Count:N0} cells" + (changed > 0 ? $" · {changed:N0} changed" : "");
            if (message != null) _status.Text = message;
        }

        private List<string> SelectedIds() => _list.SelectedItems.Cast<WatchRow>().Select(r => r.Id).ToList();

        /// <summary>Runs an edit on Excel's thread, then refreshes with its message.</summary>
        private void Run(Func<string> work, bool focusLast = false)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string message;
                try { message = work(); }
                catch (Exception ex) { Log.Error("PowerWatch", ex); message = "Excel is busy (editing a cell?): " + ex.Message; }
                PowerWatch.Push(message);
                if (focusLast) UiThread.Post(() => { if (_view.Count > 0) _list.ScrollIntoView(_view[_view.Count - 1]); });
            });
        }

        private void List_KeyDown(object sender, KeyEventArgs e)
        {
            var mods = Keyboard.Modifiers;
            var key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (key == Key.Enter) { e.Handled = true; GoTo(); }
            else if (key == Key.Delete) { e.Handled = true; Remove(); }
            else if (key == Key.F2) { e.Handled = true; Rename(); }
            else if (key == Key.C && mods == ModifierKeys.Control) { e.Handled = true; Copy(); }
            else if (key == Key.Up && mods == ModifierKeys.Alt) { e.Handled = true; Move(-1); }
            else if (key == Key.Down && mods == ModifierKeys.Alt) { e.Handled = true; Move(+1); }
        }

        private void Remove()
        {
            var ids = SelectedIds();
            if (ids.Count == 0) { _status.Text = "Select the rows to remove."; return; }
            int index = _list.SelectedIndex;
            Run(() => { PowerWatch.Remove(ids); return ids.Count == 1 ? "Removed 1 cell." : $"Removed {ids.Count:N0} cells."; });
            _pendingIndex = index;   // keep the place in the list for the next Delete
        }

        private int _pendingIndex = -1;

        private void Move(int delta)
        {
            var ids = SelectedIds();
            if (ids.Count == 0) return;
            var shown = _view.Select(r => r.Id).ToList();
            Run(() => { PowerWatch.Move(ids, shown, delta); return null; });
        }

        private void Rename()
        {
            if (!(_list.SelectedItem is WatchRow row)) { _status.Text = "Select a row to rename."; return; }
            var box = new TextBox { Text = row.Label, Padding = new Thickness(5, 3, 5, 3), BorderBrush = ResultsWindow.TealLine, MinWidth = 320 };
            var ok = ResultsWindow.Button("OK", primary: true);
            var cancel = ResultsWindow.Button("Cancel", primary: false);
            var dialog = new Window
            {
                Title = "Chexcel – Rename", Owner = this, SizeToContent = SizeToContent.WidthAndHeight, ResizeMode = ResizeMode.NoResize,
                WindowStyle = WindowStyle.ToolWindow, WindowStartupLocation = WindowStartupLocation.CenterOwner, ShowInTaskbar = false,
                FontFamily = FontFamily, FontSize = FontSize, Background = Brushes.White,
            };
            var panel = new StackPanel { Margin = new Thickness(12) };
            panel.Children.Add(new TextBlock { Text = $"Label for {row.Cell}", Foreground = ResultsWindow.Ink, Margin = new Thickness(0, 0, 0, 6) });
            panel.Children.Add(box);
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 10, 0, 0) };
            buttons.Children.Add(ok);
            buttons.Children.Add(cancel);
            panel.Children.Add(buttons);
            dialog.Content = panel;
            ok.Click += (s, e) => dialog.DialogResult = true;
            cancel.Click += (s, e) => dialog.DialogResult = false;
            dialog.PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Enter) { e.Handled = true; dialog.DialogResult = true; }
                else if (e.Key == Key.Escape) { e.Handled = true; dialog.DialogResult = false; }
            };
            dialog.Loaded += (s, e) => { box.Focus(); box.SelectAll(); };
            if (dialog.ShowDialog() != true) return;
            string id = row.Id, label = box.Text;
            Run(() => { PowerWatch.Rename(id, label); return null; });
        }

        private void GoTo()
        {
            if (!(_list.SelectedItem is WatchRow row) || row.Target == null) return;
            var t = row.Target;
            var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { Navigator.Jump(Navigator.Current(), t); StayInFront(hwnd); }
                catch (Exception ex) { Log.Error("PowerWatch go to", ex); }
            });
        }

        private void Explore()
        {
            if (!(_list.SelectedItem is WatchRow row) || row.Target == null) { _status.Text = "Select a row to explore."; return; }
            var t = row.Target;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    Navigator.Jump(Navigator.Current(), t);
                    ExplorerController.Show(ExplorerMode.Precedents);
                }
                catch (Exception ex) { Log.Error("PowerWatch explore", ex); }
            });
        }

        /// <summary>Excel thread: after another workbook's window came forward, keep this window in front of it.</summary>
        private void StayInFront(IntPtr hwnd)
        {
            var excel = new IntPtr(((Microsoft.Office.Interop.Excel.Application)ExcelDnaUtil.Application).Hwnd);
            Navigator.KeepClearOf(hwnd);
            Companion.FollowOwner(hwnd, excel);
            UiThread.Post(() => Companion.SetExcelHwnd(this, excel));
        }

        private void Copy()
        {
            var rows = _list.SelectedItems.Cast<WatchRow>().ToList();
            if (rows.Count == 0) rows = _view.ToList();
            else rows = _view.Where(r => rows.Contains(r)).ToList();   // list order, not click order
            if (rows.Count == 0) return;
            var sb = new StringBuilder();
            sb.AppendLine("Label\tPeriod\tCell\tValue\tChange\tBaseline\tFormula");
            string Clean(string s) => (s ?? "").Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");
            // Formulas go as text (a leading ') so pasting into Excel doesn't make them live.
            foreach (var r in rows)
                sb.AppendLine(string.Join("\t", new[] { r.Label, r.Period, r.Cell, r.Value, r.Change, r.Baseline, string.IsNullOrEmpty(r.Formula) ? "" : "'" + r.Formula }.Select(Clean)));
            try { Clipboard.SetText(sb.ToString()); _status.Text = rows.Count == 1 ? "Copied 1 row." : $"Copied {rows.Count:N0} rows."; }
            catch (Exception ex) { _status.Text = "Could not copy: " + ex.Message; }
        }
    }
}
