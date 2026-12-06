using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using ExcelDna.Integration;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>Picker for spreadsheet compare: original (A) and revised (B) workbook and sheet.</summary>
    internal sealed class CompareWindow : Window
    {
        internal sealed class BookInfo
        {
            public string Name;
            public List<string> Sheets;
        }

        private const string AllSheets = "(all sheets)";
        private static CompareWindow _instance;
        private readonly List<BookInfo> _books;
        private readonly ComboBox _bookA = new ComboBox(), _sheetA = new ComboBox(), _bookB = new ComboBox(), _sheetB = new ComboBox();
        private readonly CheckBox _results = new CheckBox { Content = "Also list cells whose formula is the same but the result differs", IsChecked = true, Margin = new Thickness(0, 10, 0, 0) };

        public static void Open(IntPtr excelHwnd, List<BookInfo> books, (string A, string SheetA, string B, string SheetB) defaults)
        {
            _instance?.Close();
            var w = new CompareWindow(books, defaults);
            _instance = w;
            Companion.Attach(w, excelHwnd);
            Companion.ActivateOnlyForTyping(w);
            Companion.ShowAndActivate(w, () => w._bookB.Focus());
        }

        private CompareWindow(List<BookInfo> books, (string A, string SheetA, string B, string SheetB) d)
        {
            _books = books;
            Title = "Chexcel – Compare";
            Width = 520;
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
            hs.Children.Add(new TextBlock { Text = "Compare", Foreground = Brushes.White, FontSize = 14, FontWeight = FontWeights.SemiBold });
            hs.Children.Add(new TextBlock
            {
                Text = "Pick the original and the revised version.",
                Foreground = ResultsWindow.B(0xCF, 0xE8, 0xE6), FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 2, 0, 0),
            });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            var footer = new Border { Background = ResultsWindow.TealPale, BorderBrush = ResultsWindow.TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(12, 7, 12, 7) };
            var buttons = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
            var run = ResultsWindow.Button("Compare", primary: true);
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
            body.Children.Add(Side("Original (A)", _bookA, _sheetA));
            body.Children.Add(Side("Revised (B)", _bookB, _sheetB));
            body.Children.Add(ResultsWindow.ToggleWithoutCapture(_results));
            root.Children.Add(body);
            Content = root;

            Fill(_bookA, _sheetA, d.A, d.SheetA);
            Fill(_bookB, _sheetB, d.B, d.SheetB ?? AllSheets);
            _bookA.SelectionChanged += (s, e) => FillSheets(_bookA, _sheetA, (string)_sheetA.SelectedItem);
            _bookB.SelectionChanged += (s, e) => FillSheets(_bookB, _sheetB, (string)_sheetB.SelectedItem);
            _sheetA.SelectionChanged += (s, e) => Sync(_sheetA, _sheetB);
            _sheetB.SelectionChanged += (s, e) => Sync(_sheetB, _sheetA);
            PreviewKeyDown += (s, e) => { if (e.Key == Key.Escape) { e.Handled = true; Close(); } };
        }

        private UIElement Side(string label, ComboBox book, ComboBox sheet)
        {
            var g = new Grid { Margin = new Thickness(0, 0, 0, 8) };
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(92) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(3, GridUnitType.Star) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(8) });
            g.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(2, GridUnitType.Star) });
            var t = new TextBlock { Text = label, VerticalAlignment = VerticalAlignment.Center, Foreground = ResultsWindow.Ink, FontWeight = FontWeights.SemiBold };
            g.Children.Add(t);
            book.Padding = sheet.Padding = new Thickness(6, 3, 6, 3);
            Grid.SetColumn(book, 1); g.Children.Add(book);
            Grid.SetColumn(sheet, 3); g.Children.Add(sheet);
            return g;
        }

        private void Fill(ComboBox book, ComboBox sheet, string bookName, string sheetName)
        {
            foreach (var b in _books) book.Items.Add(b.Name);
            book.SelectedItem = bookName ?? _books[0].Name;
            if (book.SelectedItem == null) book.SelectedIndex = 0;
            FillSheets(book, sheet, sheetName);
        }

        private void FillSheets(ComboBox book, ComboBox sheet, string select)
        {
            var info = _books.FirstOrDefault(b => b.Name == (string)book.SelectedItem);
            sheet.Items.Clear();
            sheet.Items.Add(AllSheets);
            if (info != null) foreach (var s in info.Sheets) sheet.Items.Add(s);
            sheet.SelectedItem = select != null && sheet.Items.Contains(select) ? select : AllSheets;
        }

        private bool _syncing;

        /// <summary>"All sheets" is a both-or-neither choice.</summary>
        private void Sync(ComboBox changed, ComboBox other)
        {
            if (_syncing) return;
            _syncing = true;
            bool all = (string)changed.SelectedItem == AllSheets;
            if (all) other.SelectedItem = AllSheets;
            else if ((string)other.SelectedItem == AllSheets)
                other.SelectedItem = other.Items.Contains(changed.SelectedItem) ? changed.SelectedItem : other.Items.Count > 1 ? other.Items[1] : AllSheets;
            _syncing = false;
        }

        private void Run()
        {
            string bookA = (string)_bookA.SelectedItem, bookB = (string)_bookB.SelectedItem;
            string sa = (string)_sheetA.SelectedItem, sb = (string)_sheetB.SelectedItem;
            if (sa == AllSheets) sa = null;
            if (sb == AllSheets) sb = null;
            if (bookA == null || bookB == null) return;
            if (bookA == bookB && (sa == null || sa == sb))
            {
                MessageBox.Show(this, "Pick two different sheets, or two different workbooks.", "Chexcel compare");
                return;
            }
            bool results = _results.IsChecked == true;
            Close();
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { Compare.CompareController.Run(bookA, sa, bookB, sb, results); }
                catch (Exception ex) { Log.Error("Compare", ex); }
            });
        }
    }
}
