using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDna.Integration;

namespace Chexcel.UI
{
    /// <summary>
    /// Shared window plumbing for Chexcel's windows (which run on their own UI thread): Excel is the owner, so
    /// windows stay above Excel and minimise with it. Activation is made reliable by asking Excel's thread
    /// (which holds the foreground right after a hotkey or ribbon click) to hand the foreground over.
    /// </summary>
    internal static class Companion
    {
        private static readonly Dictionary<Window, IntPtr> ExcelWindows = new Dictionary<Window, IntPtr>();

        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        public static void Attach(Window w, IntPtr excelHwnd)
        {
            ExcelWindows[w] = excelHwnd;
            w.ShowInTaskbar = false;
            new WindowInteropHelper(w).Owner = excelHwnd;
            // While still foreground, hand activation back to Excel; otherwise Windows may pick another app.
            // Use the workbook window it follows now (it changes as the window navigates to other workbooks), so closing
            // leaves you in the workbook you navigated to rather than the one it was opened from.
            w.Closing += (s, e) => { if (!e.Cancel && w.IsActive) SetForegroundWindow(ExcelHwnd(w) is var h && h != IntPtr.Zero ? h : excelHwnd); };
            w.Closed += (s, e) => ExcelWindows.Remove(w);
            w.SourceInitialized += (s, e) => HwndSource.FromHwnd(new WindowInteropHelper(w).Handle)?.AddHook(FirstClickHook(w));
        }

        private const int WM_LBUTTONDOWN = 0x0201;

        /// <summary>
        /// While a Chexcel window is not active, WPF swallows the first mouse-down it receives (its input pipeline
        /// is still switching to this window, which runs on its own thread), so the first click on a button did
        /// nothing. Handle that click here: find the button or check box under the pointer and press it directly.
        /// </summary>
        private static HwndSourceHook FirstClickHook(Window w) =>
            (IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled) =>
            {
                if (msg != WM_LBUTTONDOWN || w.IsActive) return IntPtr.Zero;
                try
                {
                    long lp = lParam.ToInt64();
                    var px = new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF));
                    var m = PresentationSource.FromVisual(w)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
                    var hit = w.InputHitTest(m.Transform(px)) as DependencyObject;
                    for (var d = hit; d != null && d != w; d = VisualTreeHelper.GetParent(d) ?? LogicalTreeHelper.GetParent(d))
                    {
                        // A row of a list: select it now (the swallowed click would otherwise leave the selection unchanged).
                        if (d is System.Windows.Controls.ListBoxItem item)
                        {
                            var list = System.Windows.Controls.ItemsControl.ItemsControlFromItemContainer(item) as System.Windows.Controls.ListBox;
                            item.Focus();
                            if (list != null) list.SelectedItem = list.ItemContainerGenerator.ItemFromContainer(item);
                            else item.IsSelected = true;
                            break;
                        }
                        if (d is System.Windows.Controls.TextBox || d is System.Windows.Controls.ComboBox || d is System.Windows.Controls.ListBox) break;
                        if (d is System.Windows.Controls.CheckBox cb)
                        {
                            if (!cb.IsEnabled) break;
                            cb.IsChecked = cb.IsChecked != true;
                            handled = true;
                            break;
                        }
                        if (d is System.Windows.Controls.Button b)
                        {
                            if (!b.IsEnabled) break;
                            b.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent, b));
                            handled = true;
                            break;
                        }
                    }
                }
                catch (Exception ex) { Infrastructure.Log.Error("First click", ex); }
                return IntPtr.Zero;
            };

        public static IntPtr ExcelHwnd(Window w) => ExcelWindows.TryGetValue(w, out var h) ? h : IntPtr.Zero;

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong32(IntPtr hWnd, int index, int value);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        private const int GWL_HWNDPARENT = -8;
        private const uint SWP_NOSIZE = 0x1, SWP_NOMOVE = 0x2, SWP_NOACTIVATE = 0x10;

        /// <summary>
        /// Each workbook has its own Excel window. After Chexcel activates another workbook, make that window the owner
        /// of <paramref name="hwnd"/> so the Chexcel window stays in front of it instead of dropping behind. Any thread.
        /// </summary>
        public static void FollowOwner(IntPtr hwnd, IntPtr excelHwnd)
        {
            if (hwnd == IntPtr.Zero || excelHwnd == IntPtr.Zero) return;
            if (IntPtr.Size == 8) SetWindowLongPtr64(hwnd, GWL_HWNDPARENT, excelHwnd);
            else SetWindowLong32(hwnd, GWL_HWNDPARENT, excelHwnd.ToInt32());
            SetWindowPos(hwnd, IntPtr.Zero, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        }

        /// <summary>Records the new Excel owner of the Chexcel window with this handle (UI thread).</summary>
        public static void SetExcelHwnd(IntPtr hwnd, IntPtr excelHwnd)
        {
            foreach (var w in new List<Window>(ExcelWindows.Keys))
                if (new WindowInteropHelper(w).Handle == hwnd) { SetExcelHwnd(w, excelHwnd); return; }
        }

        /// <summary>Records the window's new Excel owner (UI thread).</summary>
        public static void SetExcelHwnd(Window w, IntPtr excelHwnd)
        {
            if (ExcelWindows.ContainsKey(w) && excelHwnd != IntPtr.Zero) ExcelWindows[w] = excelHwnd;
        }

        /// <summary>
        /// Shows the window and gives it the keyboard. If Windows refuses the activation (foreground lock),
        /// Excel's thread — which owns the foreground — hands it over, then focus is retried.
        /// </summary>
        public static void ShowAndActivate(Window w, Action afterActivated = null)
        {
            if (!w.IsVisible) w.Show();
            w.Activate();
            afterActivated?.Invoke();

            var check = new DispatcherTimer(DispatcherPriority.Normal) { Interval = TimeSpan.FromMilliseconds(150) };
            check.Tick += (s, e) =>
            {
                check.Stop();
                if (w.IsActive || !w.IsVisible) return;
                var hwnd = new WindowInteropHelper(w).Handle;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    SetForegroundWindow(hwnd);
                    UiThread.Post(() =>
                    {
                        w.Activate();
                        afterActivated?.Invoke();
                    });
                });
            };
            check.Start();
        }

        /// <summary>Shows the window without taking the keyboard from Excel (it activates when clicked).</summary>
        public static void ShowInactive(Window w)
        {
            w.ShowActivated = false;
            if (!w.IsVisible) w.Show();
        }

        private const int WM_MOUSEACTIVATE = 0x0021, MA_NOACTIVATE = 3;

        /// <summary>
        /// Clicks on buttons, tiles and check boxes work without activating the window, so Excel keeps the keyboard
        /// and its grid keeps responding. Clicking a text box or drop-down activates the window (needed for typing).
        /// </summary>
        public static void ActivateOnlyForTyping(Window w)
        {
            w.SourceInitialized += (s, e) =>
            {
                var src = HwndSource.FromHwnd(new WindowInteropHelper(w).Handle);
                src?.AddHook((IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled) =>
                {
                    if (msg != WM_MOUSEACTIVATE || w.IsActive) return IntPtr.Zero;
                    var pos = System.Windows.Input.Mouse.GetPosition(w);
                    var hit = w.InputHitTest(pos) as DependencyObject;
                    for (var d = hit; d != null; d = VisualTreeHelper.GetParent(d) ?? LogicalTreeHelper.GetParent(d))
                    {
                        if (d is System.Windows.Controls.TextBox || d is System.Windows.Controls.ComboBox) return IntPtr.Zero;
                        // Lists take the keyboard (arrow keys), so a click on one activates the window too.
                        if (d is System.Windows.Controls.ListBox || d is System.Windows.Controls.TreeView) return IntPtr.Zero;
                        if (d == w) break;
                    }
                    handled = true;
                    return new IntPtr(MA_NOACTIVATE);
                });
            };
        }

        /// <summary>Excel's window rectangle in WPF units (DIPs), or null.</summary>
        public static Rect? ExcelRect(Window w)
        {
            var h = ExcelHwnd(w);
            if (h == IntPtr.Zero || !GetWindowRect(h, out var r)) return null;
            var m = PresentationSource.FromVisual(w)?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
            var tl = m.Transform(new Point(r.Left, r.Top));
            var br = m.Transform(new Point(r.Right, r.Bottom));
            return new Rect(tl, br);
        }

        /// <summary>Centres the window over Excel (call from SourceInitialized).</summary>
        public static void CenterOverExcel(Window w)
        {
            var r = ExcelRect(w);
            if (r == null) return;
            w.Left = r.Value.Left + (r.Value.Width - w.Width) / 2;
            w.Top = r.Value.Top + (r.Value.Height - w.Height) / 2;
        }
    }
}
