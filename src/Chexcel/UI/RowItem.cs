using System.ComponentModel;
using System.Windows;
using System.Windows.Media;
using Chexcel.Explorer;

namespace Chexcel.UI
{
    /// <summary>One visible row of the flattened explorer tree (UI thread only).</summary>
    internal sealed class RowItem : INotifyPropertyChanged
    {
        private static readonly Brush FunctionBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x0B, 0x6B, 0x6F)));
        private static readonly Brush RefBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x1F, 0x5A, 0x8C)));
        private static readonly Brush NameBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x7A, 0x3F, 0xB0)));
        private static readonly Brush LiteralBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x55, 0x5D, 0x66)));
        private static readonly Brush ErrorBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xC0, 0x1C, 0x1C)));
        private static readonly Brush LocalBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xA8, 0x5A, 0x00)));
        private static readonly Brush PlainBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x1E, 0x2A, 0x2B)));

        private bool _isExpanded;
        private bool _isLoading;

        public RowItem(ExplorerNode node, int depth, int hop = 0, CellContext formulaOwner = null)
        {
            Node = node;
            Depth = depth;
            Hop = hop;
            FormulaOwner = formulaOwner;
        }

        public ExplorerNode Node { get; }
        public int Depth { get; }

        /// <summary>How many formulas away from the explored cell's formula this row is (0 = in the target formula).</summary>
        public int Hop { get; }
        /// <summary>The formula this row belongs to (null in dependents mode).</summary>
        public CellContext FormulaOwner { get; }

        // One band colour per hop outside the target formula: warm sand, lavender, sky, then repeat.
        private static readonly Brush[] HopBands =
        {
            Freeze(new SolidColorBrush(Color.FromRgb(0xFB, 0xF1, 0xDC))),
            Freeze(new SolidColorBrush(Color.FromRgb(0xEE, 0xEA, 0xF8))),
            Freeze(new SolidColorBrush(Color.FromRgb(0xE4, 0xF1, 0xF9))),
        };
        private static readonly Brush[] HopAccents =
        {
            Freeze(new SolidColorBrush(Color.FromRgb(0xD9, 0x9A, 0x2B))),
            Freeze(new SolidColorBrush(Color.FromRgb(0x8A, 0x6F, 0xC9))),
            Freeze(new SolidColorBrush(Color.FromRgb(0x4A, 0x96, 0xC8))),
        };

        /// <summary>Row background: transparent in the target formula, a band per hop outside it.</summary>
        public Brush RowBackground => Hop == 0 ? Brushes.Transparent : HopBands[(Hop - 1) % HopBands.Length];
        /// <summary>Left accent bar marking rows outside the target formula.</summary>
        public Brush HopAccent => Hop == 0 ? Brushes.Transparent : HopAccents[(Hop - 1) % HopAccents.Length];
        public string HopTip => Hop == 0 ? null : $"Outside the explored formula: in {FormulaOwner?.Label}'s formula ({Hop} step{(Hop == 1 ? "" : "s")} away)";

        public bool IsExpanded
        {
            get => _isExpanded;
            set { _isExpanded = value; Changed(nameof(Glyph)); }
        }

        private long _lineMask;
        private bool _open;

        /// <summary>Tree connectors: bit k set when the ancestor at depth k (or this row, k = Depth) has a later sibling.</summary>
        public long LineMask
        {
            get => _lineMask;
            set { if (_lineMask == value) return; _lineMask = value; Changed(nameof(LineMask)); }
        }

        /// <summary>Children are showing below this row (draws the stub from the triangle down).</summary>
        public bool LinesOpen
        {
            get => _open;
            set { if (_open == value) return; _open = value; Changed(nameof(LinesOpen)); }
        }

        public bool IsLeaf => !Node.HasChildren;

        /// <summary>Works out every row's connectors from the flattened list (one pass from the bottom).</summary>
        public static void UpdateLines(System.Collections.Generic.IList<RowItem> rows)
        {
            var later = new bool[64];
            for (int i = rows.Count - 1; i >= 0; i--)
            {
                var r = rows[i];
                int d = System.Math.Min(r.Depth, 63);
                long mask = 0;
                for (int k = 1; k <= d; k++) if (later[k]) mask |= 1L << k;
                r.LineMask = mask;
                r.LinesOpen = i + 1 < rows.Count && rows[i + 1].Depth > r.Depth;
                later[d] = true;
                for (int k = d + 1; k < 64; k++) later[k] = false;
            }
        }

        public bool IsLoading
        {
            get => _isLoading;
            set { _isLoading = value; Changed(nameof(Glyph)); }
        }

        public Thickness Indent => new Thickness(Depth * 14, 0, 0, 0);
        public string Glyph => !Node.HasChildren ? "" : IsLoading ? "…" : IsExpanded ? "▾" : "▸";
        public string Element => Node.Element;
        public string Info => Node.Info;
        public string Value => Node.Value;
        public string Location => Node.Location ?? "";
        /// <summary>Operator joining this operand to the previous one (× ÷ + − …), shown in a gutter before the element.</summary>
        public string Operator => Node.Operator ?? "";
        /// <summary>Row label of the referenced cell, from the sheet (e.g. "Revenue").</summary>
        public string RowLabel => Node.Label ?? "";
        /// <summary>Role column: the argument name if there is one, else nothing.</summary>
        public string Role => Node.Info ?? "";

        /// <summary>True when this node or one of its ancestors is an argument Excel is not using.</summary>
        public bool InInactiveBranch
        {
            get
            {
                for (var n = Node; n != null; n = n.Parent) if (n.Inactive) return true;
                return false;
            }
        }

        /// <summary>
        /// On the active path: the branch Excel is using (e.g. the 0 in IF(x=y,1,0) when x≠y), or anything inside it,
        /// as long as no branch on the way is inactive.
        /// </summary>
        public bool OnActivePath
        {
            get
            {
                if (InInactiveBranch) return false;
                // Only within this row's own formula: drilling into another cell starts a new path.
                for (var n = Node; n != null && n.Owner == Node.Owner; n = n.Parent) if (n.ActiveBranch) return true;
                return false;
            }
        }

        public FontWeight ElementWeight => OnActivePath ? FontWeights.Bold : Depth == 0 ? FontWeights.SemiBold : FontWeights.Normal;
        /// <summary>
        /// Teal bar before the branch Excel is using now (IF / IFS / CHOOSE / IFERROR / SWITCH). A bar, not a symbol, so it
        /// can't be mistaken for the ▸ ▾ triangles that open and close rows.
        /// </summary>
        public Brush ActiveBar => Node.ActiveBranch && !InInactiveBranch ? ActiveBarBrush : Brushes.Transparent;
        public string ActiveTip => Node.ActiveBranch && !InInactiveBranch ? "Branch in use: the argument Excel is using now" : null;
        private static readonly Brush ActiveBarBrush = Freeze(new SolidColorBrush(Color.FromRgb(0x0B, 0x8A, 0x6F)));

        private static readonly Brush InactiveBrush = Freeze(new SolidColorBrush(Color.FromRgb(0xA3, 0xAE, 0xAD)));

        private static readonly Brush InfoNormal = Freeze(new SolidColorBrush(Color.FromRgb(0x5E, 0x8A, 0x87)));
        private static readonly Brush ValueNormal = Freeze(new SolidColorBrush(Color.FromRgb(0x1E, 0x2A, 0x2B)));

        /// <summary>Info / Value column colours, greyed for inactive branches.</summary>
        public Brush InfoBrush => InInactiveBranch ? InactiveBrush : InfoNormal;
        public Brush ValueBrush => InInactiveBranch ? InactiveBrush : ValueNormal;

        public Brush ElementBrush
        {
            get
            {
                if (InInactiveBranch) return InactiveBrush;
                switch (Node.Kind)
                {
                    case NodeKind.Function: return FunctionBrush;
                    case NodeKind.Cell:
                    case NodeKind.Reference:
                    case NodeKind.Range:
                    case NodeKind.Structured: return RefBrush;
                    case NodeKind.Name: return NameBrush;
                    case NodeKind.Literal:
                    case NodeKind.Missing:
                    case NodeKind.More: return LiteralBrush;
                    case NodeKind.Error: return ErrorBrush;
                    case NodeKind.Local: return LocalBrush;
                    default: return PlainBrush;
                }
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;
        private void Changed(string p) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(p));

        private static Brush Freeze(Brush b) { b.Freeze(); return b; }
    }
}
