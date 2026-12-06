using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Threading;

namespace Chexcel.UI
{
    /// <summary>A short message near the top of Excel's window that fades away by itself. UI thread.</summary>
    internal static class Toast
    {
        public static void Show(IntPtr excelHwnd, string text, double seconds = 2.8)
        {
            var w = new Window
            {
                WindowStyle = WindowStyle.None, AllowsTransparency = true, Background = Brushes.Transparent, ShowInTaskbar = false,
                SizeToContent = SizeToContent.WidthAndHeight, Topmost = false, ShowActivated = false, Focusable = false,
                IsHitTestVisible = false, ResizeMode = ResizeMode.NoResize,
            };
            w.Content = new Border
            {
                Background = ResultsWindow.TealDark, CornerRadius = new CornerRadius(6), Padding = new Thickness(16, 9, 16, 9),
                Child = new TextBlock { Text = text, Foreground = Brushes.White, FontFamily = new FontFamily("Segoe UI"), FontSize = 13 },
            };
            Companion.Attach(w, excelHwnd);
            w.SourceInitialized += (s, e) =>
            {
                var r = Companion.ExcelRect(w);
                w.UpdateLayout();
                if (r is Rect rect)
                {
                    w.Left = rect.Left + (rect.Width - w.ActualWidth) / 2;
                    w.Top = rect.Top + 40;
                }
            };
            w.Loaded += (s, e) =>
            {
                var r = Companion.ExcelRect(w);
                if (r is Rect rect)
                {
                    w.Left = rect.Left + (rect.Width - w.ActualWidth) / 2;
                    w.Top = rect.Top + 40;
                }
            };
            Companion.ShowInactive(w);
            var timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(seconds) };
            timer.Tick += (s, e) =>
            {
                timer.Stop();
                var fade = new DoubleAnimation(1, 0, TimeSpan.FromMilliseconds(400));
                fade.Completed += (s2, e2) => w.Close();
                w.BeginAnimation(UIElement.OpacityProperty, fade);
            };
            timer.Start();
        }
    }
}
