using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Chexcel.Explorer;
using Chexcel.Formula;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>Formula explorer popup. Lives on the Chexcel UI thread; never touches Excel directly.</summary>
    public partial class ExplorerWindow : Window
    {
        private static ExplorerWindow _instance;

        private static readonly Color[] RefPalette =
        {
            Color.FromRgb(0x1F, 0x5F, 0xBF), Color.FromRgb(0xC0, 0x39, 0x2B), Color.FromRgb(0x7D, 0x3C, 0x98),
            Color.FromRgb(0x1E, 0x84, 0x49), Color.FromRgb(0xB9, 0x77, 0x0E), Color.FromRgb(0x17, 0x7E, 0x89),
            Color.FromRgb(0xA0, 0x40, 0x00), Color.FromRgb(0x5D, 0x6D, 0x7E),
        };
        private static readonly Brush HighlightBrush = Frozen(Color.FromRgb(0xC6, 0xE8, 0xE4));
        private static readonly Brush FunctionBrush = Frozen(Color.FromRgb(0x0B, 0x6B, 0x6F));

        private readonly BatchCollection<RowItem> _rows = new BatchCollection<RowItem>();
        /// <summary>Expanding or collapsing more rows than this updates the list in one go (then selects again).</summary>
        private const int BatchRows = 40;
        private readonly HashSet<ExplorerNode> _expanded = new HashSet<ExplorerNode>();
        private readonly Stack<RootState> _rootHistory = new Stack<RootState>();

        /// <summary>A previous root with its expansion and selection, restored by Backspace.</summary>
        private sealed class RootState
        {
            public ExplorerNode Root;
            public HashSet<ExplorerNode> Expanded;
            public ExplorerNode Selected;
        }
        private readonly DispatcherTimer _navTimer;
        private ExplorerNode _root;
        private bool _suppressNav, _settingRoot;
        private bool _linesQueued;

        public ExplorerWindow()
        {
            InitializeComponent();
            Tree.ItemsSource = _rows;
            Tree.PreviewKeyDown += Tree_PreviewKeyDown;
            Tree.SelectionChanged += Tree_SelectionChanged;
            PreviewKeyDown += Window_PreviewKeyDown;
            SourceInitialized += (s, e) => PlaceWindow();
            Closing += (s, e) => SaveBounds();
            Closed += (s, e) =>
            {
                if (_instance == this) _instance = null;
                PrepareSpareWhenIdle(Dispatcher);
                ExplorerController.ResetIncludeIndirect();
                Highlighter.Stop();
                ExplorerController.SetReturnShortcut(false);
            };
            Loaded += (s, e) => ExplorerController.SetReturnShortcut(true);

            // Sheet highlighting follows what the tree shows (debounced while rows are inserted/removed).
            _highlightTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(60) };
            _highlightTimer.Tick += (s, e) => { _highlightTimer.Stop(); UpdateHighlights(); };
            _rows.CollectionChanged += (s, e) =>
            {
                _highlightTimer.Stop(); _highlightTimer.Start();
                if (_linesQueued) return;
                _linesQueued = true;
                Dispatcher.BeginInvoke(new Action(() => { _linesQueued = false; RowItem.UpdateLines(_rows); }), DispatcherPriority.Render);
            };

            _navTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(120) };
            _navTimer.Tick += (s, e) =>
            {
                _navTimer.Stop();
                if (Tree.SelectedItem is RowItem row && row.Node.Target != null && Settings.Current.ExplorerLiveNavigate)
                    ExplorerController.RequestGoto(row.Node.Target, new WindowInteropHelper(this).Handle);
            };
        }

        // ======================= entry point =======================

        /// <summary>Ctrl+Backspace from Excel: give the open explorer the keyboard again.</summary>
        internal static void FocusIfOpen()
        {
            var w = _instance;
            if (w != null && w.IsVisible) Companion.ShowAndActivate(w, w.FocusSelected);
        }

        /// <summary>
        /// A window made ahead of time (not shown), so opening the explorer skips loading the window's layout.
        /// Made when Excel is idle: after start-up and after each explorer window closes.
        /// </summary>
        private static ExplorerWindow _spare;

        internal static void PrepareSpare()
        {
            if (_spare != null || _instance != null) return;
            try { _spare = new ExplorerWindow(); }
            catch (Exception ex) { Log.Error("Explorer: preparing window", ex); }
        }

        private static void PrepareSpareWhenIdle(Dispatcher d) =>
            d.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(PrepareSpare));

        internal static void ShowRoot(IntPtr excelHwnd, ExplorerNode root, bool newSession, System.Diagnostics.Stopwatch since = null, Action whenShown = null)
        {
            var w = _instance;
            bool created = w == null;
            long queued = since?.ElapsedMilliseconds ?? 0;
            if (w == null)
            {
                w = _spare ?? new ExplorerWindow();
                _spare = null;
                Companion.Attach(w, excelHwnd);
                _instance = w;
            }
            if (newSession) { w._rootHistory.Clear(); w.IndirectBox.IsChecked = false; }
            w.SetRoot(root);
            Companion.ShowAndActivate(w, w.FocusSelected);
            if (whenShown != null) w.Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, whenShown);
            // Timing: from the command to the first frame on screen (ApplicationIdle runs after rendering).
            if (since != null)
                w.Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() =>
                    Log.Info($"Explorer window on screen {since.ElapsedMilliseconds} ms after the command " +
                             $"(UI start {queued} ms{(created ? ", new window" : "")})")));
        }

        // ======================= tree building =======================

        private void SetRoot(ExplorerNode root, HashSet<ExplorerNode> expanded = null, ExplorerNode select = null)
        {
            _suppressNav = true;
            _settingRoot = true; // the formula box is filled once, at the end
            _root = root;
            var batch = _rows.Batch(); // the whole tree arrives as one list change (selected again below)
            try
            {
                _rows.Clear();
                _expanded.Clear();
                TitleText.Text = (root.Ctx?.Label ?? root.Owner?.Label ?? root.Location ?? root.Element) +
                                 (string.IsNullOrEmpty(root.Label) ? "" : "  ·  " + root.Label) +
                                 (string.IsNullOrEmpty(root.Value) ? "" : "  =  " + root.Value);
                ModeText.Text = (root.Mode == ExplorerMode.Dependents ? "Dependents" : "Precedents") +
                                (Settings.Current.ExplorerTrimInactive ? " · active path" : "");
                // In dependents mode every row is another cell anyway, so no hop banding.
                var rootRow = new RowItem(root, 0, 0, root.Mode == ExplorerMode.Dependents ? null : root.Owner ?? root.Ctx);
                _rows.Add(rootRow);
                if (expanded != null)
                {
                    _expanded.UnionWith(expanded);
                }
                else if (root.ChildrenLoaded && root.HasChildren)
                {
                    _expanded.Add(root);
                    if (root.Children.Count == 1 && root.Children[0].ChildrenLoaded) _expanded.Add(root.Children[0]);
                }
                if (_expanded.Contains(root) && root.ChildrenLoaded && root.HasChildren)
                {
                    rootRow.IsExpanded = true;
                    InsertChildren(rootRow);
                }
                batch.Dispose();
                var selectRow = select != null ? _rows.FirstOrDefault(r => r.Node == select) : null;
                // Default: select the main expression (or the root if there is none).
                if (selectRow != null) Tree.SelectedItem = selectRow;
                else Tree.SelectedIndex = _rows.Count > 1 ? 1 : 0;
            }
            finally
            {
                batch.Dispose();
                _settingRoot = false;
            }
            ShowFormula(Tree.SelectedItem as RowItem);
            _suppressNav = false;
        }

        /// <summary>Inserts the children of an expanded row (and recursively any already-expanded descendants).</summary>
        private int InsertChildren(RowItem row)
        {
            int index = _rows.IndexOf(row) + 1;
            return InsertChildrenAt(row, index) - (_rows.IndexOf(row) + 1);
        }

        private int InsertChildrenAt(RowItem parent, int index)
        {
            var node = parent.Node;
            if (node.Children == null) return index;
            foreach (var child in node.Children)
            {
                if (child.Inactive && Settings.Current.ExplorerTrimInactive) continue;
                // Leaving the formula being explored (e.g. into B1's own formula) starts a new "hop", shown with
                // its own background band so it is clear the tree has moved outside the target formula.
                bool newFormula = child.Owner != null && parent.FormulaOwner != null && child.Owner != parent.FormulaOwner;
                var r = new RowItem(child, parent.Depth + 1,
                                    newFormula ? parent.Hop + 1 : parent.Hop,
                                    child.Owner ?? parent.FormulaOwner);
                _rows.Insert(index++, r);
                if (_expanded.Contains(child) && child.ChildrenLoaded)
                {
                    r.IsExpanded = true;
                    index = InsertChildrenAt(r, index);
                }
            }
            return index;
        }

        private void Expand(RowItem row, Action after = null)
        {
            if (!row.Node.HasChildren || row.IsExpanded || row.IsLoading) { after?.Invoke(); return; }
            if (row.Node.ChildrenLoaded)
            {
                _expanded.Add(row.Node);
                row.IsExpanded = true;
                InsertChildrenBatched(row);
                after?.Invoke();
                return;
            }
            row.IsLoading = true;
            ExplorerController.RequestChildren(row.Node, n =>
            {
                row.IsLoading = false;
                if (!_rows.Contains(row)) return; // tree was replaced meanwhile
                _expanded.Add(row.Node);
                row.IsExpanded = n.HasChildren;
                if (n.HasChildren) InsertChildrenBatched(row);
                after?.Invoke();
            });
        }

        private void Collapse(RowItem row)
        {
            if (!row.IsExpanded) return;
            int i = _rows.IndexOf(row) + 1, end = i;
            while (end < _rows.Count && _rows[end].Depth > row.Depth) end++;
            using (end - i > BatchRows ? _rows.Batch() : null)
                for (int k = end - 1; k >= i; k--) _rows.RemoveAt(k); // from the end: nothing after it moves
            _expanded.Remove(row.Node);
            row.IsExpanded = false;
            if (end - i > BatchRows) Reselect(row);
        }

        private void ExpandAll(RowItem row)
        {
            row.IsLoading = true;
            ExplorerController.RequestExpandAll(row.Node, n =>
            {
                row.IsLoading = false;
                if (!_rows.Contains(row)) return;
                using (_rows.Batch())
                {
                    Collapse(row);
                    MarkLoadedExpanded(row.Node);
                    row.IsExpanded = row.Node.HasChildren;
                    InsertChildren(row);
                }
                Reselect(row);
            });
        }

        /// <summary>Opens the formula under a node (functions/operators), leaving references closed.</summary>
        private void MarkLoadedExpanded(ExplorerNode n, bool isStart = true)
        {
            if (!n.ChildrenLoaded || !n.HasChildren) return;
            if (!isStart && !ExplorerEngine.IsFormulaStructure(n)) return;
            _expanded.Add(n);
            foreach (var c in n.Children) MarkLoadedExpanded(c, false);
        }

        private RowItem ParentRow(RowItem row)
        {
            int i = _rows.IndexOf(row) - 1;
            while (i >= 0 && _rows[i].Depth >= row.Depth) i--;
            return i >= 0 ? _rows[i] : null;
        }

        /// <summary>Inserts children, as one list change when there are many (keeping the selection).</summary>
        private void InsertChildrenBatched(RowItem row)
        {
            if ((row.Node.Children?.Count ?? 0) <= BatchRows) { InsertChildren(row); return; }
            var selected = Tree.SelectedItem as RowItem;
            using (_rows.Batch()) InsertChildren(row);
            Reselect(selected ?? row);
        }

        /// <summary>After a batched change (which clears the list's selection): select the row again without moving Excel.</summary>
        private void Reselect(RowItem row)
        {
            bool was = _suppressNav;
            _suppressNav = true;
            try { Select(row); }
            finally { _suppressNav = was; }
        }

        private void Select(RowItem row)
        {
            if (row == null) return;
            Tree.SelectedItem = row;
            FocusSelected();
        }

        private void FocusSelected()
        {
            if (!(Tree.SelectedItem is RowItem row)) return;
            Tree.ScrollIntoView(row);
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                if (Tree.ItemContainerGenerator.ContainerFromItem(row) is ListViewItem item)
                    Keyboard.Focus(item);
                else
                    Tree.Focus();
            }));
        }

        // ======================= selection → formula box + navigation =======================

        private void Tree_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var row = Tree.SelectedItem as RowItem;
            if (!_settingRoot) ShowFormula(row); // SetRoot shows it once at the end
            _highlightTimer.Stop();
            _highlightTimer.Start();
            if (_suppressNav || row == null) return;
            _navTimer.Stop();
            _navTimer.Start();
        }

        private void ShowFormula(RowItem row)
        {
            FormulaText.Inlines.Clear();
            ShowFormulaCore(row);
        }

        private void ShowFormulaCore(RowItem row)
        {
            var node = row?.Node;
            var owner = node?.Owner;
            if (owner?.Formula == null || owner.Parse == null)
            {
                if (node != null) FormulaText.Inlines.Add(new Run(node.Value ?? "") { Foreground = Brushes.DimGray });
                return;
            }

            if (_showSimplified)
            {
                ShowSimplified(row, owner);
                return;
            }

            FormulaText.Inlines.Add(new Run(owner.Label + "  ") { Foreground = Brushes.Gray, FontFamily = new FontFamily("Segoe UI") });
            FormulaText.Inlines.Add(new Run("="));

            bool highlight = node.SpanStart >= 0 && !(node.Kind == NodeKind.Cell && node.SpanStart <= 1 && node.SpanEnd >= owner.Formula.Length);
            var colours = new Dictionary<string, Brush>(StringComparer.OrdinalIgnoreCase);
            // Built apart and added in one go; neighbouring plain tokens with the same look share one run (a long
            // formula has hundreds of tokens, and this runs each time the selection moves).
            var inlines = new List<Inline>();
            Run plain = null;
            foreach (var tok in owner.Parse.Tokens)
            {
                bool lit = highlight && tok.Start >= node.SpanStart && tok.End <= node.SpanEnd;
                bool clickable = tok.Type == TokenType.Reference || tok.Type == TokenType.Name || tok.Type == TokenType.StructuredRef;
                if (!clickable)
                {
                    Brush fg = tok.Type == TokenType.Function ? FunctionBrush
                             : tok.Type == TokenType.String || tok.Type == TokenType.Number ? Brushes.DimGray : null;
                    var weight = lit && tok.Type != TokenType.Whitespace ? FontWeights.Bold : FontWeights.Normal;
                    var bg = lit ? HighlightBrush : null;
                    if (plain != null && plain.Foreground == (fg ?? plain.Foreground) && fg == (Brush)plain.Tag &&
                        plain.Background == bg && (plain.FontWeight == weight || tok.Type == TokenType.Whitespace))
                    {
                        plain.Text += tok.Text;
                        continue;
                    }
                    plain = new Run(tok.Text) { Tag = fg, FontWeight = weight };
                    if (fg != null) plain.Foreground = fg;
                    if (bg != null) plain.Background = bg;
                    inlines.Add(plain);
                    continue;
                }
                plain = null;
                var run = new Run(tok.Text);
                if (tok.Type == TokenType.Reference || tok.Type == TokenType.Name || tok.Type == TokenType.StructuredRef)
                {
                    if (!colours.TryGetValue(tok.Text, out var brush))
                        colours[tok.Text] = brush = Frozen(RefPalette[colours.Count % RefPalette.Length]);
                    run.Foreground = brush;
                    run.Cursor = Cursors.Hand;
                    var t = tok;
                    run.MouseLeftButtonDown += (s, e) => { e.Handled = true; JumpToToken(row, t); };
                }
                if (lit)
                {
                    run.Background = HighlightBrush;
                    run.FontWeight = FontWeights.Bold;
                }
                inlines.Add(run);
            }
            // One container added once: adding hundreds of runs one by one to the shown text cost ~50 ms.
            var all = new Span();
            all.Inlines.AddRange(inlines);
            FormulaText.Inlines.Add(all);
        }

        private bool _showSimplified;
        private readonly DispatcherTimer _highlightTimer;

        /// <summary>Marks on the sheet: the explored cell, every visible precedent/dependent, and the selected row.</summary>
        private void UpdateHighlights()
        {
            if (!IsVisible || _root == null || !Settings.Current.ExplorerHighlight)
            {
                Highlighter.Stop();
                return;
            }
            var kind = _root.Mode == ExplorerMode.Dependents ? HighlightKind.Dependent : HighlightKind.Precedent;
            var selected = (Tree.SelectedItem as RowItem)?.Node;
            var items = new List<Highlighter.Item>();
            if (_root.Target != null)
                items.Add(new Highlighter.Item { Target = _root.Target, Kind = HighlightKind.Explored, Selected = selected == _root });
            foreach (var r in _rows)
            {
                var n = r.Node;
                if (n == _root || n.Target == null || n.Inactive) continue;
                // A cell that is both the explored cell and a precedent keeps the explored colour.
                if (_root.Target != null && n.Target.Address == _root.Target.Address && n.Target.Sheet == _root.Target.Sheet) continue;
                items.Add(new Highlighter.Item { Target = n.Target, Kind = kind, Selected = n == selected });
            }
            Highlighter.SetItems(Companion.ExcelHwnd(this), items);
        }

        /// <summary>Formula box in "simplified for current inputs" mode (S toggles).</summary>
        private void ShowSimplified(RowItem row, CellContext owner)
        {
            FormulaText.Inlines.Add(new Run(owner.Label + " simplified for current inputs  ")
            {
                Foreground = Frozen(Color.FromRgb(0x2A, 0x8C, 0x8A)), FontFamily = new FontFamily("Segoe UI"), FontWeight = FontWeights.SemiBold,
            });
            if (owner.Simplified == null)
            {
                FormulaText.Inlines.Add(new Run("…") { Foreground = Brushes.Gray });
                ExplorerController.RequestSimplified(owner, () =>
                {
                    if (_showSimplified && (Tree.SelectedItem as RowItem)?.Node?.Owner == owner) ShowFormula(Tree.SelectedItem as RowItem);
                });
                return;
            }
            if (owner.SimplifiedChanges == 0)
            {
                FormulaText.Inlines.Add(new Run("(nothing to simplify)  ") { Foreground = Brushes.Gray, FontFamily = new FontFamily("Segoe UI") });
            }
            var colours = new Dictionary<string, Brush>(StringComparer.OrdinalIgnoreCase);
            FormulaText.Inlines.Add(new Run("="));
            foreach (var tok in Tokenizer.Tokenize(owner.Simplified))
            {
                var run = new Run(tok.Text);
                if (tok.Type == TokenType.Reference || tok.Type == TokenType.Name || tok.Type == TokenType.StructuredRef)
                {
                    if (!colours.TryGetValue(tok.Text, out var brush))
                        colours[tok.Text] = brush = Frozen(RefPalette[colours.Count % RefPalette.Length]);
                    run.Foreground = brush;
                }
                else if (tok.Type == TokenType.Function) run.Foreground = Frozen(Color.FromRgb(0x0B, 0x6B, 0x6F));
                else if (tok.Type == TokenType.String || tok.Type == TokenType.Number) run.Foreground = Brushes.DimGray;
                FormulaText.Inlines.Add(run);
            }
        }

        /// <summary>The formula currently shown in the formula box (original or simplified), for copying.</summary>
        private string FormulaBoxText()
        {
            var owner = (Tree.SelectedItem as RowItem)?.Node?.Owner;
            if (owner?.Formula == null) return null;
            return _showSimplified && owner.Simplified != null ? owner.Simplified : owner.Formula;
        }

        /// <summary>Formula box click: select (loading as needed) the tree node for that reference.</summary>
        private void JumpToToken(RowItem fromRow, Token tok)
        {
            var owner = fromRow.Node.Owner;
            var top = fromRow.Node;
            while (top.Parent != null && top.Parent.Owner == owner) top = top.Parent;
            ExplorerController.RequestPath(top, tok.Start, tok.End, target => RevealAndSelect(target));
        }

        /// <summary>Expands every ancestor of a loaded node and selects it.</summary>
        private void RevealAndSelect(ExplorerNode target)
        {
            var chain = new List<ExplorerNode>();
            for (var n = target; n != null; n = n.Parent) chain.Add(n);
            chain.Reverse();
            for (int i = 0; i < chain.Count - 1; i++)
            {
                var row = _rows.FirstOrDefault(r => r.Node == chain[i]);
                if (row == null) return;
                if (!row.IsExpanded && chain[i].ChildrenLoaded)
                {
                    _expanded.Add(chain[i]);
                    row.IsExpanded = true;
                    InsertChildren(row);
                }
            }
            Select(_rows.FirstOrDefault(r => r.Node == target));
        }

        // ======================= keyboard & mouse =======================

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                _navTimer.Stop();
                ExplorerController.RequestReturnToOrigin();
                    Close();
            }
        }

        private void Tree_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            var row = Tree.SelectedItem as RowItem;
            var key = e.Key == Key.System ? e.SystemKey : e.Key;
            bool ctrl = (Keyboard.Modifiers & ModifierKeys.Control) != 0;
            bool alt = (Keyboard.Modifiers & ModifierKeys.Alt) != 0;
            bool shift = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
            if (row == null) return;

            switch (key)
            {
                case Key.Right:
                    e.Handled = true;
                    if (row.Node.HasChildren && !row.IsExpanded) Expand(row);
                    else if (row.IsExpanded)
                    {
                        int i = _rows.IndexOf(row);
                        if (i + 1 < _rows.Count) Select(_rows[i + 1]);
                    }
                    break;

                case Key.Left:
                    e.Handled = true;
                    if (row.IsExpanded) Collapse(row);
                    else Select(ParentRow(row));
                    break;

                case Key.Space:
                    e.Handled = true;
                    if (row.IsExpanded) Collapse(row); else Expand(row);
                    break;

                case Key.Enter:
                    e.Handled = true;
                    GoToAndClose(row);
                    break;

                case Key.OemOpenBrackets when ctrl && !shift:
                case Key.Q when ctrl && !shift:
                    e.Handled = true;
                    Reroot(row, ExplorerMode.Precedents);
                    break;

                case Key.OemCloseBrackets when ctrl:
                case Key.Q when ctrl && shift:
                    e.Handled = true;
                    Reroot(row, ExplorerMode.Dependents);
                    break;

                case Key.Tab:
                    // Same cell, other direction.
                    e.Handled = true;
                    if (_rows.Count > 0)
                        Reroot(_rows[0], _root.Mode == ExplorerMode.Dependents ? ExplorerMode.Precedents : ExplorerMode.Dependents);
                    break;

                case Key.F2:
                    e.Handled = true;
                    if (row.Node.Target != null)
                    {
                        _navTimer.Stop();
                        var target = row.Node.Target;
                        Close();
                        ExplorerController.RequestEdit(target);
                    }
                    break;

                case Key.Back when ctrl:
                    e.Handled = true;
                    ExplorerController.RequestFocusExcel();
                    break;

                case Key.Back:
                    e.Handled = true;
                    if (_rootHistory.Count > 0)
                    {
                        var state = _rootHistory.Pop();
                        SetRoot(state.Root, state.Expanded, state.Selected);
                        FocusSelected();
                    }
                    break;

                case Key.L when ctrl:
                    e.Handled = true;
                    ExplorerController.RequestExploreActiveCell(_root?.Mode ?? ExplorerMode.Precedents, root => { _rootHistory.Clear(); SetRootAndFocus(root); });
                    break;

                case Key.Z when alt:
                case Key.Multiply:
                    e.Handled = true;
                    ExpandAll(row);
                    break;

                case Key.T when !ctrl && !alt:
                {
                    // Trim inactive paths: hide IF/IFS/CHOOSE/IFERROR branches Excel is not using.
                    e.Handled = true;
                    Settings.Current.ExplorerTrimInactive = !Settings.Current.ExplorerTrimInactive;
                    Settings.Save();
                    var keep = row.Node;
                    for (var n = keep; n != null && n.Inactive; n = n.Parent) keep = n.Parent;
                    SetRoot(_root, new HashSet<ExplorerNode>(_expanded), keep);
                    FocusSelected();
                    break;
                }

                case Key.H when !ctrl && !alt:
                    e.Handled = true;
                    Settings.Current.ExplorerHighlight = !Settings.Current.ExplorerHighlight;
                    Settings.Save();
                    UpdateHighlights();
                    break;

                case Key.S when !ctrl && !alt:
                    e.Handled = true;
                    _showSimplified = !_showSimplified;
                    ShowFormula(row);
                    break;

                case Key.C when ctrl && shift:
                {
                    e.Handled = true;
                    var text = FormulaBoxText();
                    if (text != null) try { Clipboard.SetText(text); } catch { }
                    break;
                }

                case Key.C when ctrl:
                    e.Handled = true;
                    try { Clipboard.SetText($"{row.Element}\t{row.Info}\t{row.Value}\t{row.Location}"); } catch { }
                    break;
            }
        }

        private void Glyph_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is RowItem row)
            {
                e.Handled = true;
                Tree.SelectedItem = row;
                if (row.IsExpanded) Collapse(row); else Expand(row);
            }
        }

        private void Row_DoubleClick(object sender, MouseButtonEventArgs e)
        {
            if ((sender as ListViewItem)?.DataContext is RowItem row)
            {
                e.Handled = true;
                GoToAndClose(row);
            }
        }

        private void GoToAndClose(RowItem row)
        {
            if (row.Node.Target == null) return;
            _navTimer.Stop();
            ExplorerController.RequestJump(row.Node.Target);
            Close();
        }

        private void Reroot(RowItem row, ExplorerMode mode)
        {
            var target = row.Node.Target;
            if (target == null) return;
            var previous = new RootState { Root = _root, Expanded = new HashSet<ExplorerNode>(_expanded), Selected = row.Node };
            row.IsLoading = true;
            ExplorerController.RequestReroot(target, mode, root =>
            {
                if (previous.Root != null) _rootHistory.Push(previous);
                SetRootAndFocus(root);
            });
        }

        private void IndirectBox_Click(object sender, RoutedEventArgs e)
        {
            if (_root?.Target == null) return;
            bool on = IndirectBox.IsChecked == true;
            IndirectBox.IsEnabled = false;
            ExplorerController.RequestIncludeIndirect(on, _root.Target, _root.Mode, root =>
            {
                IndirectBox.IsEnabled = true;
                if (root != null) SetRootAndFocus(root);
            });
        }

        private void SetRootAndFocus(ExplorerNode root)
        {
            SetRoot(root);
            FocusSelected();
        }

        // ======================= placement =======================

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private void PlaceWindow()
        {
            var b = Settings.Current.ExplorerBounds;
            if (b != null && b.Length == 4 && b[2] > 100 && b[3] > 100 && IsOnScreen(b))
            {
                double width = b[2], right = SystemParameters.VirtualScreenLeft + SystemParameters.VirtualScreenWidth;
                Left = Math.Max(SystemParameters.VirtualScreenLeft, Math.Min(b[0], right - width)); Top = b[1]; Width = width; Height = b[3];
                return;
            }
            // Default: top-right of the Excel window, below the ribbon.
            var owner = Companion.ExcelHwnd(this);
            if (owner != IntPtr.Zero && GetWindowRect(owner, out var r))
            {
                var source = PresentationSource.FromVisual(this);
                var m = source?.CompositionTarget?.TransformFromDevice ?? Matrix.Identity;
                var topRight = m.Transform(new Point(r.Right, r.Top));
                Left = topRight.X - Width - 40;
                Top = topRight.Y + 190;
            }
        }

        private static bool IsOnScreen(double[] b) =>
            b[0] > SystemParameters.VirtualScreenLeft - 50 && b[1] > SystemParameters.VirtualScreenTop - 50 &&
            b[0] + 100 < SystemParameters.VirtualScreenLeft + SystemParameters.VirtualScreenWidth &&
            b[1] + 50 < SystemParameters.VirtualScreenTop + SystemParameters.VirtualScreenHeight;

        private void SaveBounds()
        {
            if (WindowState != WindowState.Normal) return;
            Settings.Current.ExplorerBounds = new[] { Left, Top, Width, Height };
            Settings.Save();
        }

        private static Brush Frozen(Color c)
        {
            var b = new SolidColorBrush(c);
            b.Freeze();
            return b;
        }
    }
}
