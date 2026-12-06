using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelDna.Integration;
using Chexcel.Editing;
using Chexcel.Formula;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>
    /// Simplify formula: shows the active cell's formula rewritten (lookups → cells, references → values, names → cells,
    /// unused branches removed) and writes it back on request. Follows the Excel selection. UI thread.
    /// </summary>
    internal sealed class SimplifyWindow : Window
    {
        private static SimplifyWindow _instance;
        // Kept for the session, so the window reopens with the same choices.
        private static readonly SimplifyOptions Chosen = new SimplifyOptions { ResolveLookups = true, Values = true, Prune = false, Fold = false };

        private readonly TextBlock _cell = new TextBlock { FontWeight = FontWeights.SemiBold, Foreground = ResultsWindow.Ink };
        private readonly TextBox _original = Code();
        private readonly TextBox _result = Code();
        private readonly TextBlock _status = new TextBlock { Foreground = ResultsWindow.Muted, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        private readonly Button _write = ResultsWindow.Button("Write to cell", primary: true);
        private readonly CheckBox _lookups = Option("Lookups → the cell they return  (INDEX, OFFSET, INDIRECT, VLOOKUP, HLOOKUP, XLOOKUP)", Chosen.ResolveLookups);
        private readonly CheckBox _values = Option("Cell references → their current values", Chosen.Values);
        private readonly CheckBox _names = Option("Defined names → the cells they refer to", Chosen.NamesToReferences);
        private readonly CheckBox _prune = Option("Remove branches not in use  (IF, IFS, IFERROR, IFNA, CHOOSE)", Chosen.Prune);
        private readonly CheckBox _fold = Option("Work out constant arithmetic  (1+2 → 3, ×1, +0)", Chosen.Fold);

        public static void ShowFor(IntPtr excelHwnd)
        {
            if (_instance != null) { _instance.Activate(); _instance.Refresh(); return; }
            var w = new SimplifyWindow();
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            _instance = w;
            Companion.ShowInactive(w);
        }

        private static TextBox Code() => new TextBox
        {
            IsReadOnly = true, TextWrapping = TextWrapping.Wrap, FontFamily = new FontFamily("Consolas"), FontSize = 13,
            Padding = new Thickness(6, 4, 6, 4), BorderBrush = ResultsWindow.TealLine, MinHeight = 44, MaxHeight = 150,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Background = ResultsWindow.TealPale,
        };

        private static CheckBox Option(string text, bool on) => ResultsWindow.ToggleWithoutCapture(new CheckBox
        {
            Content = text, IsChecked = on, Foreground = ResultsWindow.Ink, Margin = new Thickness(0, 3, 0, 3),
        });

        private SimplifyWindow()
        {
            Title = "Chexcel – Simplify formula";
            Width = 560;
            SizeToContent = SizeToContent.Height;
            MinWidth = 460;
            WindowStyle = WindowStyle.ToolWindow;
            ShowInTaskbar = false;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            PreviewKeyDown += (s, e) => { if (e.Key == Key.Escape) { e.Handled = true; Close(); } };
            Loaded += (s, e) =>
            {
                ExcelAsyncUtil.QueueAsMacro(() => FormulaTools.Watch(() => _current, Show));
                Refresh();
            };
            Closed += (s, e) =>
            {
                if (_instance == this) _instance = null;
                ExcelAsyncUtil.QueueAsMacro(FormulaTools.Unwatch);
            };

            var root = new DockPanel();
            var header = new Border { Background = ResultsWindow.TealDark, Padding = new Thickness(12, 8, 12, 8) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = "Simplify formula", Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            hs.Children.Add(new TextBlock
            {
                Text = "Follows the selection. Write to cell can be undone.",
                Foreground = ResultsWindow.B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0),
            });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            var footer = new Border { Background = ResultsWindow.TealPale, BorderBrush = ResultsWindow.TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 6, 12, 6) };
            var fp = new DockPanel();
            var buttons = new StackPanel { Orientation = Orientation.Horizontal };
            var copy = ResultsWindow.Button("Copy", primary: false);
            var close = ResultsWindow.Button("Close", primary: false);
            _write.Margin = copy.Margin = new Thickness(0, 0, 6, 0);
            buttons.Children.Add(_write);
            buttons.Children.Add(copy);
            buttons.Children.Add(close);
            DockPanel.SetDock(buttons, Dock.Right);
            fp.Children.Add(buttons);
            fp.Children.Add(_status);
            footer.Child = fp;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            var body = new StackPanel { Margin = new Thickness(12, 8, 12, 10) };
            body.Children.Add(_cell);
            body.Children.Add(Caption("Formula"));
            body.Children.Add(_original);
            body.Children.Add(Caption("Replace"));
            foreach (var c in new[] { _lookups, _values, _names, _prune, _fold })
            {
                body.Children.Add(c);
                c.Checked += (s, e) => Refresh();
                c.Unchecked += (s, e) => Refresh();
            }
            body.Children.Add(Caption("Simplified"));
            body.Children.Add(_result);
            root.Children.Add(body);
            Content = root;

            copy.Click += (s, e) =>
            {
                if (string.IsNullOrEmpty(_result.Text)) return;
                try { Clipboard.SetText(_result.Text); _status.Text = "Copied the simplified formula."; }
                catch (Exception ex) { _status.Text = "Could not copy: " + ex.Message; }
            };
            close.Click += (s, e) => Close();
            _write.Click += (s, e) =>
            {
                var o = Options();
                _status.Text = "Writing…";
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    string message;
                    try { message = FormulaTools.Apply(o); }
                    catch (Exception ex) { Log.Error("Simplify apply", ex); message = "Excel is busy (editing a cell?): " + ex.Message; }
                    FormulaTools.Preview p = null;
                    try { p = FormulaTools.PreviewNow(o); } catch { }
                    UiThread.Post(() => { if (p != null) Show(p); _status.Text = message; });
                });
            };
        }

        private static TextBlock Caption(string text) => new TextBlock
        {
            Text = text.ToUpperInvariant(), Foreground = ResultsWindow.TealMid, FontSize = 10.5, FontWeight = FontWeights.SemiBold,
            Margin = new Thickness(0, 10, 0, 3),
        };

        /// <summary>Current choices (read on the UI thread; a copy is handed to Excel's thread).</summary>
        private SimplifyOptions Options()
        {
            Chosen.ResolveLookups = _lookups.IsChecked == true;
            Chosen.Values = _values.IsChecked == true;
            Chosen.NamesToReferences = _names.IsChecked == true;
            Chosen.Prune = _prune.IsChecked == true;
            Chosen.Fold = _fold.IsChecked == true;
            return _current = new SimplifyOptions
            {
                ResolveLookups = Chosen.ResolveLookups, Values = Chosen.Values, NamesToReferences = Chosen.NamesToReferences,
                Prune = Chosen.Prune, Fold = Chosen.Fold,
            };
        }

        /// <summary>The latest choices, for Excel's thread (replaced, never changed, so reading it there is safe).</summary>
        private volatile SimplifyOptions _current = new SimplifyOptions { ResolveLookups = Chosen.ResolveLookups, Values = Chosen.Values, Prune = Chosen.Prune, Fold = Chosen.Fold, NamesToReferences = Chosen.NamesToReferences };

        private void Refresh()
        {
            var o = Options();
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                FormulaTools.Preview p;
                try { p = FormulaTools.PreviewNow(o); }
                catch (Exception ex) { Log.Error("Simplify preview", ex); p = new FormulaTools.Preview { Message = "Could not read the cell: " + ex.Message }; }
                UiThread.Post(() => Show(p));
            });
        }

        private void Show(FormulaTools.Preview p)
        {
            _cell.Text = p.Label ?? "";
            _original.Text = p.Original ?? "";
            _result.Text = p.Original == null ? "" : p.Result;
            _write.IsEnabled = p.Original != null && p.Changes > 0 || p.FormulaCells > 1;
            _write.Content = p.FormulaCells > 1 ? $"Write to {p.FormulaCells:N0} cells" : "Write to cell";
            _status.Text = p.Message ?? (p.Changes == 1 ? "1 part simplified." : $"{p.Changes} parts simplified.");
        }
    }
}
