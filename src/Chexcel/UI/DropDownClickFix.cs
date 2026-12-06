using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace Chexcel.UI
{
    /// <summary>
    /// After a choice from a drop-down list, the closed combo box can keep the mouse captured (Chexcel's windows run in
    /// Excel's message loop), so the next click, e.g. on Compare, went to the combo box and was lost. A window-level
    /// handler sees every mouse-down first: when a closed combo box still holds the mouse, it lets go and passes the
    /// click to the button or check box under the pointer.
    /// </summary>
    internal static class DropDownClickFix
    {
        private static bool _installed;

        public static void Install()
        {
            if (_installed) return;
            _installed = true;
            EventManager.RegisterClassHandler(typeof(Window), UIElement.PreviewMouseLeftButtonDownEvent,
                new MouseButtonEventHandler(OnMouseDown), handledEventsToo: false);
        }

        private static void OnMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (!(sender is Window w) || !(Mouse.Captured is DependencyObject captured)) return;
            var combo = Ancestor<ComboBox>(captured);
            if (combo == null || combo.IsDropDownOpen) return;
            Mouse.Capture(null);
            var hit = w.InputHitTest(e.GetPosition(w)) as DependencyObject;
            if (hit == null || Ancestor<ComboBox>(hit) != null) return;  // a click on a combo box itself works as usual
            var button = Ancestor<ButtonBase>(hit);
            if (button == null || !button.IsEnabled) return;
            e.Handled = true;
            if (button is CheckBox box)
            {
                box.IsChecked = box.IsChecked != true;
                return;
            }
            button.Dispatcher.BeginInvoke(new Action(() => button.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent, button))),
                DispatcherPriority.Input);
        }

        private static T Ancestor<T>(DependencyObject d) where T : DependencyObject
        {
            while (d != null)
            {
                if (d is T t) return t;
                var parent = d is Visual || d is System.Windows.Media.Media3D.Visual3D ? VisualTreeHelper.GetParent(d) : null;
                if (parent == null && d is FrameworkElement fe) parent = fe.Parent ?? fe.TemplatedParent;
                if (parent == null && d is FrameworkContentElement fce) parent = fce.Parent;
                d = parent;
            }
            return null;
        }
    }
}
