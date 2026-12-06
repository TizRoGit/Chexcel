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
using Chexcel.Editing;
using Chexcel.Explorer;
using Chexcel.Formats;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>
    /// PowerFind: search formulas, values, notes and names across a selection, sheet, workbook or every open workbook,
    /// list each match with its row label, go to it, select the matches, or replace in them. UI thread.
    /// </summary>
    internal sealed class PowerFindWindow : Window
    {
        private static PowerFindWindow _instance;
        private static readonly List<string> History = new List<string>();

        private readonly ComboBox _find = new ComboBox { IsEditable = true, MinWidth = 200, Padding = new Thickness(4, 3, 4, 3), BorderBrush = ResultsWindow.TealLine };
        private readonly TextBox _replace = new TextBox { MinWidth = 200, Padding = new Thickness(5, 3, 5, 3), BorderBrush = ResultsWindow.TealLine };
        private readonly ComboBox _mode = Combo("Contains", "Whole cell", "Pattern (regex)", "Number");
        private readonly ComboBox _cells = Combo("Any cell", "Formulas only", "Constants only", "Errors only");
        private readonly ComboBox _scope = Combo("Selection", "This sheet", "Workbook", "All open workbooks");
        private readonly CheckBox _case = Check("Match case");
        private readonly CheckBox _formulas = Check("Formulas");
        private readonly CheckBox _values = Check("Values");
        private readonly CheckBox _notes = Check("Notes & comments");
        private readonly CheckBox _names = Check("Names");
        private readonly CheckBox _hidden = Check("Hidden sheets");
        private readonly CheckBox _follow = Check("Go to as I move");
        private readonly ObservableCollection<FindHit> _view = new ObservableCollection<FindHit>();
        private readonly ListView _list = new ListView { BorderThickness = new Thickness(0, 1, 0, 0), BorderBrush = ResultsWindow.TealLine, SelectionMode = SelectionMode.Extended };
        private readonly TextBlock _status = new TextBlock { Foreground = ResultsWindow.Muted, VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
        private readonly TextBlock _hint = new TextBlock { Foreground = ResultsWindow.Muted, FontSize = 11 };
        private readonly System.Windows.Threading.DispatcherTimer _followTimer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(110) };
        private FindSpec _lastSpec;
        private bool _busy;

        public static void ShowFor(IntPtr excelHwnd, string seed)
        {
            if (_instance != null)
            {
                if (!string.IsNullOrEmpty(seed)) _instance._find.Text = seed;
                _instance.Activate();
                _instance.FocusFind();
                return;
            }
            var w = new PowerFindWindow();
            if (!string.IsNullOrEmpty(seed)) w._find.Text = seed;
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            _instance = w;
            Companion.ShowAndActivate(w, w.FocusFind);
        }

        private static ComboBox Combo(params string[] items)
        {
            var c = new ComboBox { Margin = new Thickness(0, 0, 10, 0), MinWidth = 120, VerticalAlignment = VerticalAlignment.Center };
            foreach (var i in items) c.Items.Add(i);
            c.SelectedIndex = 0;
            return c;
        }

        private static CheckBox Check(string text) => ResultsWindow.ToggleWithoutCapture(new CheckBox
        {
            Content = text, Foreground = ResultsWindow.Ink, Margin = new Thickness(0, 0, 14, 0), VerticalAlignment = VerticalAlignment.Center,
        });

        private static TextBlock Caption(string text) => new TextBlock
        {
            Text = text, Foreground = ResultsWindow.TealMid, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(0, 0, 8, 0), MinWidth = 80,
        };

        private void FocusFind()
        {
            _find.Focus();
            if (_find.Template?.FindName("PART_EditableTextBox", _find) is TextBox tb) tb.SelectAll();
        }

        private PowerFindWindow()
        {
            Title = "Chexcel – PowerFind";
            Width = 760;
            Height = 470;
            MinWidth = 560;
            MinHeight = 320;
            WindowStyle = WindowStyle.ToolWindow;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            Closed += (s, e) => { if (_instance == this) _instance = null; Remember(); };
            PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Escape) { e.Handled = true; Close(); }
                else if (e.Key == Key.F && Keyboard.Modifiers == ModifierKeys.Control) { e.Handled = true; FocusFind(); }
            };

            var spec = FindSpec.Load(Settings.Current.FindOptions);
            _mode.SelectedIndex = (int)spec.Mode;
            _cells.SelectedIndex = (int)spec.Cells;
            _scope.SelectedIndex = (int)spec.Scope;
            _case.IsChecked = spec.MatchCase;
            _formulas.IsChecked = spec.Formulas;
            _values.IsChecked = spec.Values;
            _notes.IsChecked = spec.Notes;
            _names.IsChecked = spec.Names;
            _hidden.IsChecked = spec.Hidden;
            _follow.IsChecked = true;
            foreach (var h in History) _find.Items.Add(h);

            var root = new DockPanel();
            var header = new Border { Background = ResultsWindow.TealDark, Padding = new Thickness(12, 8, 12, 8) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = "PowerFind", Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            hs.Children.Add(new TextBlock
            {
                Text = "Number mode: 1000, >500, <=0, 100..200, 5%.",
                Foreground = ResultsWindow.B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0),
            });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            // Search form
            var form = new StackPanel { Margin = new Thickness(12, 10, 12, 8) };
            var row1 = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            var findBtn = ResultsWindow.Button("Find all", primary: true);
            findBtn.MinWidth = 90;
            DockPanel.SetDock(findBtn, Dock.Right);
            row1.Children.Add(Caption("Find"));
            DockPanel.SetDock(row1.Children[0], Dock.Left);
            var modeBox = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(10, 0, 0, 0) };
            modeBox.Children.Add(_mode);
            modeBox.Children.Add(_case);
            DockPanel.SetDock(modeBox, Dock.Right);
            row1.Children.Add(findBtn);
            row1.Children.Add(modeBox);
            row1.Children.Add(_find);
            form.Children.Add(row1);

            var row2 = new DockPanel { Margin = new Thickness(0, 0, 0, 8) };
            var replaceSel = ResultsWindow.Button("Replace selected", primary: false);
            var replaceAll = ResultsWindow.Button("Replace all", primary: false);
            replaceSel.ToolTip = "Replace in the selected rows.";
            replaceAll.ToolTip = "Replace in every listed cell.";
            var rb = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(4, 0, 0, 0) };
            rb.Children.Add(replaceSel);
            rb.Children.Add(replaceAll);
            DockPanel.SetDock(rb, Dock.Right);
            var rc = Caption("Replace with");
            DockPanel.SetDock(rc, Dock.Left);
            row2.Children.Add(rc);
            row2.Children.Add(rb);
            row2.Children.Add(_replace);
            form.Children.Add(row2);

            var row3 = new WrapPanel();
            row3.Children.Add(Caption("Look in"));
            foreach (var c in new[] { _formulas, _values, _notes, _names }) row3.Children.Add(c);
            form.Children.Add(row3);
            var row4 = new WrapPanel { Margin = new Thickness(0, 6, 0, 0) };
            row4.Children.Add(Caption("Within"));
            row4.Children.Add(_scope);
            row4.Children.Add(new TextBlock { Text = "Cells", Foreground = ResultsWindow.TealMid, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 8, 0) });
            row4.Children.Add(_cells);
            row4.Children.Add(_hidden);
            form.Children.Add(row4);
            _formulas.ToolTip = "Search formula text.";
            _values.ToolTip = "Constants and formula results.";
            _notes.ToolTip = "Notes and threaded comments.";
            _names.ToolTip = "Defined names.";
            _hidden.ToolTip = "Include hidden sheets.";
            DockPanel.SetDock(form, Dock.Top);
            root.Children.Add(form);

            // Footer
            var footer = new Border { Background = ResultsWindow.TealPale, BorderBrush = ResultsWindow.TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 6, 12, 6) };
            var fp = new DockPanel();
            var right = new StackPanel { Orientation = Orientation.Horizontal };
            var select = ResultsWindow.Button("Select on sheet", primary: false);
            var copy = ResultsWindow.Button("Copy", primary: false);
            var close = ResultsWindow.Button("Close", primary: false);
            select.ToolTip = "Select the matches on the active sheet.";
            right.Children.Add(_follow);
            right.Children.Add(select);
            right.Children.Add(copy);
            right.Children.Add(close);
            DockPanel.SetDock(right, Dock.Right);
            fp.Children.Add(right);
            var left = new StackPanel();
            left.Children.Add(_status);
            _hint.Text = "Enter: find · double-click: go to cell";
            left.Children.Add(_hint);
            fp.Children.Add(left);
            footer.Child = fp;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            var grid = new GridView();
            // Most useful first; the rest may run off to the right.
            string[] heads = { "Label", "Value", "Sheet", "Cell", "Formula", "Found in" };
            double[] widths = { 170, 90, 90, 60, 300, 70 };
            for (int i = 0; i < heads.Length; i++)
            {
                var tb = new FrameworkElementFactory(typeof(TextBlock));
                tb.SetBinding(TextBlock.TextProperty, new Binding($"Cells[{i}]"));
                tb.SetBinding(ToolTipProperty, new Binding($"Cells[{i}]"));
                tb.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
                if (i == 1) tb.SetValue(TextBlock.TextAlignmentProperty, TextAlignment.Right);
                if (i == 4) tb.SetValue(TextBlock.FontFamilyProperty, new FontFamily("Consolas"));
                if (i == 0) tb.SetValue(TextBlock.FontWeightProperty, FontWeights.SemiBold);
                grid.Columns.Add(new GridViewColumn { Header = heads[i], Width = widths[i], CellTemplate = new DataTemplate { VisualTree = tb } });
            }
            _list.View = grid;
            _list.ItemsSource = _view;
            var rowStyle = new Style(typeof(ListViewItem));
            rowStyle.Setters.Add(new Setter(HorizontalContentAlignmentProperty, HorizontalAlignment.Stretch));
            _list.ItemContainerStyle = rowStyle;
            _list.MouseDoubleClick += (s, e) => GoTo(_list.SelectedItem as FindHit, keepFocus: false);
            _list.PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Enter) { e.Handled = true; GoTo(_list.SelectedItem as FindHit, keepFocus: false); }
                else if (e.Key == Key.C && Keyboard.Modifiers == ModifierKeys.Control) { e.Handled = true; Copy(); }
            };
            _followTimer.Tick += (s, e) => { _followTimer.Stop(); GoTo(_list.SelectedItem as FindHit, keepFocus: true); };
            _list.SelectionChanged += (s, e) =>
            {
                if (_follow.IsChecked == true && _list.IsKeyboardFocusWithin && _list.SelectedItems.Count == 1) { _followTimer.Stop(); _followTimer.Start(); }
            };
            root.Children.Add(_list);
            Content = root;

            _find.PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Enter) { e.Handled = true; Search(); }
                else if (e.Key == Key.Down && !_find.IsDropDownOpen && _view.Count > 0)
                {
                    e.Handled = true;
                    _list.SelectedIndex = Math.Max(0, _list.SelectedIndex);
                    if (_list.ItemContainerGenerator.ContainerFromIndex(_list.SelectedIndex) is ListViewItem item) item.Focus(); else _list.Focus();
                }
            };
            _replace.PreviewKeyDown += (s, e) => { if (e.Key == Key.Enter) { e.Handled = true; Search(); } };
            findBtn.Click += (s, e) => Search();
            replaceSel.Click += (s, e) => Replace(_list.SelectedItems.Cast<FindHit>().ToList());
            replaceAll.Click += (s, e) => Replace(_view.ToList());
            select.Click += (s, e) =>
            {
                var hits = _view.ToList();
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    string m;
                    try { m = PowerFind.SelectOnSheet(hits); }
                    catch (Exception ex) { Log.Error("PowerFind select", ex); m = "Could not select: " + ex.Message; }
                    UiThread.Post(() => _status.Text = m);
                });
            };
            copy.Click += (s, e) => Copy();
            close.Click += (s, e) => Close();
        }

        private FindSpec Spec() => new FindSpec
        {
            Text = _find.Text ?? "",
            Mode = (FindMode)Math.Max(0, _mode.SelectedIndex),
            MatchCase = _case.IsChecked == true,
            Formulas = _formulas.IsChecked == true, Values = _values.IsChecked == true,
            Notes = _notes.IsChecked == true, Names = _names.IsChecked == true,
            Cells = (FindCells)Math.Max(0, _cells.SelectedIndex),
            Scope = (FindScope)Math.Max(0, _scope.SelectedIndex),
            Hidden = _hidden.IsChecked == true,
        };

        private void Remember()
        {
            Settings.Current.FindOptions = Spec().Save();
            Settings.Save();
        }

        private void Search()
        {
            if (_busy) return;
            var spec = Spec();
            if (spec.Text.Length == 0) { _status.Text = "Type what to find."; FocusFind(); return; }
            if (!spec.Formulas && !spec.Values && !spec.Notes && !spec.Names) { _status.Text = "Tick at least one place to look in."; return; }
            History.Remove(spec.Text);
            History.Insert(0, spec.Text);
            if (History.Count > 15) History.RemoveAt(History.Count - 1);
            string typed = spec.Text;
            _find.Items.Clear();
            foreach (var h in History) _find.Items.Add(h);
            _find.Text = typed;
            Remember();
            _busy = true;
            _status.Text = "Searching…";
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                List<FindHit> hits;
                string summary;
                try { hits = PowerFind.Search(spec, out summary); }
                catch (Exception ex) { Log.Error("PowerFind search", ex); hits = new List<FindHit>(); summary = "Excel is busy (editing a cell?): " + ex.Message; }
                UiThread.Post(() =>
                {
                    _busy = false;
                    _lastSpec = spec;
                    _view.Clear();
                    foreach (var h in hits) _view.Add(h);
                    _status.Text = summary;
                });
            });
        }

        private void Replace(List<FindHit> hits)
        {
            if (_lastSpec == null || _view.Count == 0) { _status.Text = "Find first, then replace in the matches."; return; }
            if (hits.Count == 0) { _status.Text = "Select the rows to replace in."; return; }
            if (!string.Equals(_lastSpec.Text, _find.Text, StringComparison.Ordinal)) { _status.Text = "The search text changed: Find all again first."; return; }
            string with = _replace.Text ?? "";
            int n = hits.Count(h => h.Replaceable);
            if (n == 0) { _status.Text = "These matches can't be replaced."; return; }
            var q = MessageBox.Show(this, $"Replace “{_lastSpec.Text}” with “{with}” in {n:N0} cells?\n\nCtrl+Z in Excel undoes it.", "Chexcel – PowerFind",
                                    MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (q != MessageBoxResult.Yes) { _status.Text = "Nothing replaced."; return; }
            var spec = _lastSpec;
            _status.Text = "Replacing…";
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string m;
                try { m = PowerFind.Replace(spec, hits, with); }
                catch (Exception ex) { Log.Error("PowerFind replace", ex); m = "Replace failed: " + ex.Message; }
                // Search again so the list shows what is left, then the replace message.
                List<FindHit> left = null;
                try { left = PowerFind.Search(spec, out _); } catch { }
                UiThread.Post(() =>
                {
                    if (left != null) { _view.Clear(); foreach (var h in left) _view.Add(h); }
                    _status.Text = m;
                });
            });
        }

        private void GoTo(FindHit hit, bool keepFocus)
        {
            if (hit?.Target == null) return;
            var t = hit.Target;
            var hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            bool keep = keepFocus && IsActive;
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    if (keepFocus) Navigator.Goto(t); else Navigator.Jump(Navigator.Current(), t);
                    var excel = new IntPtr(((Microsoft.Office.Interop.Excel.Application)ExcelDnaUtil.Application).Hwnd);
                    Navigator.KeepClearOf(hwnd);
                    Companion.FollowOwner(hwnd, excel);
                    UiThread.Post(() => Companion.SetExcelHwnd(this, excel));
                }
                catch (Exception ex) { Log.Error("PowerFind go to", ex); }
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

        private void Copy()
        {
            var rows = _list.SelectedItems.Count > 1 ? _view.Where(h => _list.SelectedItems.Contains(h)).ToList() : _view.ToList();
            if (rows.Count == 0) return;
            var sb = new StringBuilder("Found in\tWorkbook\tSheet\tCell\tLabel\tValue\tFormula\r\n");
            string Clean(string s) => (s ?? "").Replace("\t", " ").Replace("\r", " ").Replace("\n", " ");
            foreach (var h in rows)
                sb.Append(string.Join("\t", new[] { h.Where, h.Book, h.Sheet, h.Address, h.Label, h.Value, string.IsNullOrEmpty(h.Formula) ? "" : "'" + h.Formula }.Select(Clean))).Append("\r\n");
            try { Clipboard.SetText(sb.ToString()); _status.Text = rows.Count == 1 ? "Copied 1 row." : $"Copied {rows.Count:N0} rows."; }
            catch (Exception ex) { _status.Text = "Could not copy: " + ex.Message; }
        }
    }
}
