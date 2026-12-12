using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelDna.Integration;
using Chexcel.Export;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>Options for Export for AI review: scope, how many values, flags on or off.</summary>
    internal sealed class AiExportWindow : Window
    {
        private static AiExportWindow _instance;
        // Kept between exports in this Excel session.
        private static int _lastValues = 0;
        private static bool _lastFlags = true, _lastSheetOnly;

        private readonly string _book, _sheet;
        private readonly RadioButton _whole = new RadioButton { Content = "Whole workbook", Margin = new Thickness(0, 0, 0, 4) };
        private readonly RadioButton _oneSheet = new RadioButton();
        private readonly ComboBox _values = new ComboBox { Padding = new Thickness(6, 3, 6, 3) };
        private readonly CheckBox _flags = new CheckBox { Content = "Add Chexcel's flags (pattern breaks, typed-in numbers, errors, unused inputs…)", Margin = new Thickness(0, 12, 0, 0) };

        public static void Open(IntPtr excelHwnd, string book, string sheet)
        {
            _instance?.Close();
            var w = new AiExportWindow(book, sheet);
            _instance = w;
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            Companion.ShowAndActivate(w, () => w._values.Focus());
        }

        private AiExportWindow(string book, string sheet)
        {
            _book = book;
            _sheet = sheet;
            Title = "Chexcel – Export for AI review";
            Width = 500;
            SizeToContent = SizeToContent.Height;
            ResizeMode = ResizeMode.NoResize;
            WindowStyle = WindowStyle.ToolWindow;
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            Closed += (s, e) => { if (_instance == this) _instance = null; };

            var root = new DockPanel();
            var header = new Border { Background = ResultsWindow.TealDark, Padding = new Thickness(12, 8, 12, 8) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = "Export for AI review", Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            hs.Children.Add(new TextBlock
            {
                Text = "Writes the workbook as one text file you can give to an AI assistant to review. " +
                       "Chexcel only writes the file, next to the workbook: nothing is sent anywhere.",
                Foreground = ResultsWindow.B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0),
            });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            var footer = new Border { Background = ResultsWindow.TealPale, BorderBrush = ResultsWindow.TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 7, 12, 7) };
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            var run = ResultsWindow.Button("Export", primary: true);
            run.IsDefault = true;
            run.Click += (s, e) => Run();
            var cancel = ResultsWindow.Button("Cancel", primary: false);
            cancel.Click += (s, e) => Close();
            buttons.Children.Add(cancel);
            buttons.Children.Add(run);
            footer.Child = buttons;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            var body = new StackPanel { Margin = new Thickness(14, 12, 14, 12) };
            body.Children.Add(Label("Export"));
            body.Children.Add(_whole);
            _oneSheet.Content = sheet != null ? $"Active sheet only ({sheet})" : "Active sheet only";
            _oneSheet.IsEnabled = sheet != null;
            body.Children.Add(_oneSheet);
            (_lastSheetOnly && sheet != null ? _oneSheet : _whole).IsChecked = true;

            body.Children.Add(Label("Values", top: 12));
            _values.Items.Add("Summary: formulas, with sample calculated values (recommended)");
            _values.Items.Add("All: every calculated value and every row of data");
            _values.Items.Add("None: formulas and labels only (smallest file)");
            _values.SelectedIndex = _lastValues;
            body.Children.Add(_values);

            _flags.IsChecked = _lastFlags;
            body.Children.Add(ResultsWindow.ToggleWithoutCapture(_flags));
            body.Children.Add(new TextBlock
            {
                Text = $"Saved as \"{System.IO.Path.GetFileNameWithoutExtension(book)} - AI review.md\". " +
                       "Attach it to a chat or paste it in; the file starts with a suggested prompt.",
                Foreground = ResultsWindow.Ink, Opacity = 0.75, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 12, 0, 0),
            });
            root.Children.Add(body);
            Content = root;
            PreviewKeyDown += (s, e) => { if (e.Key == Key.Escape) { e.Handled = true; Close(); } };
        }

        private static TextBlock Label(string text, double top = 0) =>
            new TextBlock { Text = text, Foreground = ResultsWindow.Ink, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, top, 0, 5) };

        private void Run()
        {
            _lastValues = Math.Max(0, _values.SelectedIndex);
            _lastFlags = _flags.IsChecked == true;
            _lastSheetOnly = _oneSheet.IsChecked == true;
            var options = new AiExportOptions
            {
                Values = _lastValues == 1 ? ValueDetail.All : _lastValues == 2 ? ValueDetail.None : ValueDetail.Summary,
                Flags = _lastFlags,
            };
            string book = _book, sheet = _lastSheetOnly ? _sheet : null;
            Close();
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { AiExportController.Run(book, sheet, options); }
                catch (Exception ex) { Log.Error("Export for AI", ex); }
            });
        }
    }
}
