using System.Windows;
using System.Windows.Media;

namespace Chexcel.UI
{
    /// <summary>
    /// Dotted tree connectors for one explorer row: a vertical line for each ancestor level that has more rows
    /// below, an elbow into this row, and a stub down from an open node's box to its first child.
    /// Geometry matches the row template: a node at depth d has its expander box centred at d*Step + Step.
    /// </summary>
    internal sealed class TreeLines : FrameworkElement
    {
        public const double Step = 14;
        private static readonly Pen Dots = MakePen();

        private static Pen MakePen()
        {
            var p = new Pen(new SolidColorBrush(Color.FromRgb(0x8F, 0xB3, 0xB0)), 1)
            {
                DashStyle = new DashStyle(new[] { 1.0, 1.0 }, 0),
                DashCap = PenLineCap.Flat,
            };
            p.Freeze();
            return p;
        }

        public static readonly DependencyProperty DepthProperty = DependencyProperty.Register(nameof(Depth), typeof(int), typeof(TreeLines),
            new FrameworkPropertyMetadata(0, FrameworkPropertyMetadataOptions.AffectsRender));
        public static readonly DependencyProperty MaskProperty = DependencyProperty.Register(nameof(Mask), typeof(long), typeof(TreeLines),
            new FrameworkPropertyMetadata(0L, FrameworkPropertyMetadataOptions.AffectsRender));
        public static readonly DependencyProperty OpenProperty = DependencyProperty.Register(nameof(Open), typeof(bool), typeof(TreeLines),
            new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.AffectsRender));
        public static readonly DependencyProperty LeafProperty = DependencyProperty.Register(nameof(Leaf), typeof(bool), typeof(TreeLines),
            new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.AffectsRender));

        public int Depth { get => (int)GetValue(DepthProperty); set => SetValue(DepthProperty, value); }
        /// <summary>Bit k set: the ancestor (or this row, for k = Depth) at depth k has a later sibling.</summary>
        public long Mask { get => (long)GetValue(MaskProperty); set => SetValue(MaskProperty, value); }
        /// <summary>Expanded with children showing below.</summary>
        public bool Open { get => (bool)GetValue(OpenProperty); set => SetValue(OpenProperty, value); }
        /// <summary>No expander box: the elbow runs on to the text.</summary>
        public bool Leaf { get => (bool)GetValue(LeafProperty); set => SetValue(LeafProperty, value); }

        protected override void OnRender(DrawingContext dc)
        {
            double h = RenderSize.Height;
            if (h <= 0) return;
            double mid = System.Math.Floor(h / 2) + 0.5;
            int d = Depth;
            long mask = Mask;
            for (int k = 1; k < d && k < 63; k++)
                if ((mask & (1L << k)) != 0) V(dc, k * Step, 0, h);
            if (d > 0)
            {
                bool more = d < 63 && (mask & (1L << d)) != 0;
                V(dc, d * Step, 0, more ? h : mid);
                double x = d * Step + 0.5;
                dc.DrawLine(Dots, new Point(x, mid), new Point(d * Step + (Leaf ? 13 : 9), mid));
            }
            if (Open) V(dc, d * Step + Step, mid + 5, h);
        }

        private static void V(DrawingContext dc, double x, double y0, double y1)
        {
            if (y1 <= y0) return;
            dc.DrawLine(Dots, new Point(x + 0.5, y0), new Point(x + 0.5, y1));
        }
    }
}
