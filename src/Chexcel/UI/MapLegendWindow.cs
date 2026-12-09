using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using ExcelDna.Integration;
using Chexcel.Mapping;

namespace Chexcel.UI
{
    /// <summary>Small teal legend for the formula map: swatches, counts and a Remove button. UI thread.</summary>
    internal sealed class MapLegendWindow : Window
    {
        private static MapLegendWindow _instance;

        private static readonly Brush TealDark = Frozen(0x0E, 0x5B, 0x5E);
        private static readonly Brush TealMid = Frozen(0x2A, 0x8C, 0x8A);
        private static readonly Brush TealPale = Frozen(0xEE, 0xF7, 0xF6);
        private static readonly Brush TealLine = Frozen(0xB9, 0xDA, 0xD8);
        private static readonly Brush Ink = Frozen(0x1E, 0x2A, 0x2B);
        private static readonly Brush Muted = Frozen(0x5E, 0x8A, 0x87);

        private static readonly (MapCategory Cat, string Label)[] Rows =
        {
            (MapCategory.Input, "Hardcoded input"),
            (MapCategory.Calculation, "Calculation (this sheet)"),
            (MapCategory.OffSheet, "Link from another sheet"),
            (MapCategory.External, "Link to another workbook"),
            (MapCategory.EmbeddedHardcode, "Formula with hardcoded number"),
        };

        public static void CloseIfOpen() => _instance?.Close();

        public static void ShowFor(IntPtr excelHwnd, FormulaMap.SheetMap map)
        {
            _instance?.Close();
            var w = new MapLegendWindow(map);
            Companion.Attach(w, excelHwnd);
            _instance = w;
            w.Show();
        }

        private MapLegendWindow(FormulaMap.SheetMap map)
        {
            Title = "Chexcel formula map";
            Width = 290;
            SizeToContent = SizeToContent.Height;
            ResizeMode = ResizeMode.NoResize;
            WindowStyle = WindowStyle.ToolWindow;
            ShowInTaskbar = false;
            ShowActivated = false; // leave the keyboard with Excel
            FontFamily = new FontFamily("Segoe UI");
            FontSize = 12;
            Background = Brushes.White;
            UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            Closed += (s, e) => { if (_instance == this) _instance = null; };

            var root = new DockPanel();

            var header = new Border { Background = TealDark, Padding = new Thickness(10, 7, 10, 7) };
            var hs = new StackPanel();
            hs.Children.Add(new TextBlock { Text = "Formula map", Foreground = Brushes.White, FontWeight = FontWeights.SemiBold, FontSize = 13 });
            hs.Children.Add(new TextBlock { Text = map.SheetName, Foreground = Frozen(0xCF, 0xE8, 0xE6), FontSize = 11, TextTrimming = TextTrimming.CharacterEllipsis });
            header.Child = hs;
            DockPanel.SetDock(header, Dock.Top);
            root.Children.Add(header);

            var footer = new Border { Background = TealPale, BorderBrush = TealLine, BorderThickness = new Thickness(0, 1, 0, 0), Padding = new Thickness(10, 7, 10, 7) };
            var fp = new DockPanel();
            var remove = new Button { Content = "Remove map", Padding = new Thickness(12, 4, 12, 4), Foreground = Brushes.White, Background = TealMid, BorderThickness = new Thickness(0), Cursor = Cursors.Hand };
            ResultsWindow.ClickWithoutCapture(remove);
            remove.Click += (s, e) =>
            {
                string book = map.Book, sheet = map.SheetName;
                ExcelAsyncUtil.QueueAsMacro(() => FormulaMap.RemoveByName(book, sheet));
                Close();
            };
            DockPanel.SetDock(remove, Dock.Right);
            fp.Children.Add(remove);
            fp.Children.Add(new TextBlock { Text = "Formula Map again removes it", Foreground = Muted, FontSize = 11, VerticalAlignment = VerticalAlignment.Center });
            footer.Child = fp;
            DockPanel.SetDock(footer, Dock.Bottom);
            root.Children.Add(footer);

            var list = new StackPanel { Margin = new Thickness(10, 8, 10, 8) };
            foreach (var (cat, label) in Rows)
            {
                var (r, g, b) = FormulaMap.Colours[cat];
                map.Counts.TryGetValue(cat, out int count);
                list.Children.Add(Row(new Border { Background = Frozen(r, g, b), BorderBrush = TealLine, BorderThickness = new Thickness(1) }, label, count));
            }
            list.Children.Add(new Border { Height = 1, Background = TealLine, Margin = new Thickness(0, 6, 0, 6) });
            list.Children.Add(Row(Hatch(FormulaMap.InconsistentColour, dense: true), "Breaks the row's formula", map.Inconsistent));
            list.Children.Add(Row(Hatch(FormulaMap.ChangeColour, dense: false), "Row formula changes here", map.Changes));
            list.Children.Add(new TextBlock
            {
                Text = $"{map.Counts.Values.Sum():N0} cells mapped.",
                Foreground = Muted, FontSize = 11, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 6, 0, 0),
            });
            root.Children.Add(list);
            Content = root;

            SourceInitialized += (s, e) => PlaceTopRight();
        }

        private static FrameworkElement Row(FrameworkElement swatch, string label, int count)
        {
            swatch.Width = 22;
            swatch.Height = 14;
            swatch.Margin = new Thickness(0, 0, 8, 0);
            swatch.VerticalAlignment = VerticalAlignment.Center;
            var dp = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
            DockPanel.SetDock(swatch, Dock.Left);
            dp.Children.Add(swatch);
            var n = new TextBlock { Text = count.ToString("N0"), Foreground = Muted, MinWidth = 50, TextAlignment = TextAlignment.Right };
            DockPanel.SetDock(n, Dock.Right);
            dp.Children.Add(n);
            dp.Children.Add(new TextBlock { Text = label, Foreground = Ink, VerticalAlignment = VerticalAlignment.Center });
            return dp;
        }

        /// <summary>Diagonal hatch swatch resembling Excel's pattern fill.</summary>
        private static FrameworkElement Hatch((byte R, byte G, byte B) c, bool dense)
        {
            var pen = new Pen(Frozen(c.R, c.G, c.B), dense ? 1.4 : 1.0);
            var g = new GeometryGroup();
            int step = dense ? 4 : 6;
            for (int x = -14; x < 22; x += step) g.Children.Add(new LineGeometry(new Point(x, 14), new Point(x + 14, 0)));
            var brush = new DrawingBrush(new GeometryDrawing(null, pen, g))
            {
                TileMode = TileMode.None, Stretch = Stretch.None, Viewbox = new Rect(0, 0, 22, 14), ViewboxUnits = BrushMappingMode.Absolute,
            };
            return new Border { Background = brush, BorderBrush = TealLine, BorderThickness = new Thickness(1), ClipToBounds = true };
        }

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private void PlaceTopRight()
        {
            var owner = Companion.ExcelHwnd(this);
            if (owner == IntPtr.Zero || !GetWindowRect(owner, out var r)) return;
            var m = PresentationSource.FromVisual(this)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
            var p = m.Transform(new Point(r.Right, r.Bottom));
            Left = p.X - Width - 40;
            Top = p.Y - 380;
        }

        private static Brush Frozen(byte r, byte g, byte b)
        {
            var br = new SolidColorBrush(Color.FromRgb(r, g, b));
            br.Freeze();
            return br;
        }
    }
}
