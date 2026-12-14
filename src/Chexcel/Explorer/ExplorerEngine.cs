using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Formula;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>
    /// Builds the expression trees shown in the explorer. Every method here touches the Excel object
    /// model and must run on Excel's main thread (from a command or ExcelAsyncUtil.QueueAsMacro).
    /// </summary>
    internal sealed class ExplorerEngine
    {
        public const int MaxRangeChildren = 1000;
        private const int MaxEvalLength = 255;
        private static readonly Regex ContextFunctions = new Regex(@"\b(ROW|COLUMN)\s*\(\s*\)|\[@|\bCELL\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RandomFunctions = new Regex(@"\b(RAND|RANDBETWEEN|RANDARRAY)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Evaluation result for a part that uses RAND / RANDBETWEEN / RANDARRAY: evaluating it again would give a new
        /// random number, not the one the cell used, so no value is shown.
        /// </summary>
        private static readonly object RandomPart = new object();

        private readonly Excel.Application _app = (Excel.Application)ExcelDnaUtil.Application;
        private readonly Dictionary<string, Excel.Worksheet> _sheets = new Dictionary<string, Excel.Worksheet>(StringComparer.OrdinalIgnoreCase);

        public string RootBook { get; private set; }

        /// <summary>
        /// Include indirect: follow OFFSET / INDIRECT to the cells they point at now (precedents: a "⇒ result" row;
        /// dependents: formulas reaching the cell only that way). Off by default, as the targets are only known by
        /// evaluating the formulas and change when inputs do.
        /// </summary>
        public bool IncludeIndirect { get; set; }
        public string RootSheet { get; private set; }

        private readonly Dictionary<string, string> _labels = new Dictionary<string, string>(StringComparer.Ordinal);

        /// <summary>
        /// What a cell is, from the model's layout: the text in the sheet's label column on the same row (unit and
        /// tag columns such as "£'000" or "Calc" skipped; see <see cref="SheetLabels"/>), e.g. "Revenue". Cached per cell.
        /// </summary>
        private string RowLabel(Excel.Range cell)
        {
            try
            {
                var ws = (Excel.Worksheet)cell.Worksheet;
                int row = cell.Row, col = cell.Column;
                string key = ((Excel.Workbook)ws.Parent).Name + "|" + ws.Name + "|" + row + "|" + col;
                if (_labels.TryGetValue(key, out var hit)) return hit;
                string label = SheetLabels.RowLabel(ws, row, col);
                _labels[key] = label;
                return label;
            }
            catch { return ""; }
        }

        private string RowLabelOf(Excel.Range rng)
        {
            try { return rng.Rows.Count == 1 ? RowLabel((Excel.Range)rng.Cells[1, 1]) : ""; }
            catch { return ""; }
        }

        // ======================= public API =======================

        public ExplorerNode CreateRoot(Excel.Range cell)
        {
            var ws = (Excel.Worksheet)cell.Worksheet;
            RootBook = ((Excel.Workbook)ws.Parent).Name;
            RootSheet = ws.Name;
            var root = CellNode(cell, "", null, null);
            root.Mode = ExplorerMode.Precedents;
            LoadChildren(root);
            // Open the top expression too, so arguments are visible immediately.
            if (root.Children != null && root.Children.Count == 1 && root.Children[0].HasChildren)
                LoadChildren(root.Children[0]);
            return root;
        }

        public void LoadChildren(ExplorerNode node)
        {
            if (node.ChildrenLoaded) return;
            List<ExplorerNode> kids;
            try
            {
                kids = node.Extra is Func<ExplorerNode, List<ExplorerNode>> expand ? expand(node) : new List<ExplorerNode>();
            }
            catch (Exception ex)
            {
                Infrastructure.Log.Error("LoadChildren failed for " + node, ex);
                kids = new List<ExplorerNode> { Leaf(node, NodeKind.Error, "(could not expand)", "", ex.Message) };
            }
            foreach (var k in kids) k.Parent = node;
            node.Children = kids;
            node.HasChildren = kids.Count > 0;
        }

        /// <summary>True for nodes that are part of a formula's own structure (functions, operators, LET values).</summary>
        public static bool IsFormulaStructure(ExplorerNode n) =>
            n.Kind == NodeKind.Function || n.Kind == NodeKind.Operator || n.Kind == NodeKind.Local;

        /// <summary>
        /// Loads the whole formula under a node (Expand all): functions and operators are opened,
        /// references stay closed — use → on a reference, or Ctrl+[, to go into another cell's formula.
        /// </summary>
        public void ExpandAll(ExplorerNode node, int maxDepth = 12, int budget = 2500)
        {
            var queue = new Queue<(ExplorerNode n, int d)>();
            queue.Enqueue((node, 0));
            int loaded = 0;
            while (queue.Count > 0 && loaded < budget)
            {
                var (n, d) = queue.Dequeue();
                if (!n.HasChildren || d >= maxDepth) continue;
                if (d > 0 && !IsFormulaStructure(n)) continue;
                LoadChildren(n);
                foreach (var c in n.Children)
                {
                    loaded++;
                    queue.Enqueue((c, d + 1));
                }
            }
        }

        /// <summary>
        /// Loads the path from <paramref name="from"/> down to the node whose span best matches [start,end)
        /// within the same formula, and returns that node (or the deepest match found).
        /// </summary>
        public ExplorerNode EnsurePath(ExplorerNode from, int start, int end)
        {
            var cur = from;
            var owner = from.Owner;
            while (true)
            {
                if (cur.SpanStart == start && cur.SpanEnd == end && cur != from) return cur;
                if (!cur.HasChildren) return cur;
                LoadChildren(cur);
                var next = cur.Children.FirstOrDefault(c => c.Owner == owner && c.SpanStart <= start && c.SpanEnd >= end && c.SpanStart >= 0);
                if (next == null) return cur;
                cur = next;
            }
        }

        // ======================= dependents =======================

        public const int MaxDependentNodes = 1000;

        /// <summary>Root for the dependents explorer: the cell, whose children are the cells that use it.</summary>
        public ExplorerNode CreateDependentsRoot(Excel.Range cell)
        {
            var ws = (Excel.Worksheet)cell.Worksheet;
            RootBook = ((Excel.Workbook)ws.Parent).Name;
            RootSheet = ws.Name;
            var ctx = ContextFor(cell);
            var target = TargetOf(cell);
            var root = new ExplorerNode
            {
                Kind = NodeKind.Cell,
                Mode = ExplorerMode.Dependents,
                Element = target.Display(RootBook, RootSheet),
                Info = "",
                Location = target.Display(RootBook, RootSheet),
                Target = target,
                Value = SafeFormat(cell),
                Label = RowLabel(cell),
                Ctx = ctx,
                Owner = ctx.Formula != null ? ctx : null,
                SpanStart = 1,
                SpanEnd = ctx.Formula?.Length ?? 1,
                HasChildren = true,
                Extra = DependentsExpander(target),
            };
            LoadChildren(root);
            return root;
        }

        private Func<ExplorerNode, List<ExplorerNode>> DependentsExpander(NavTarget target) =>
            self => DependentChildren(target);

        private List<ExplorerNode> DependentChildren(NavTarget parent)
        {
            var hits = Dependencies.IndexManager.Dependents(parent, IncludeIndirect);
            A1Area.TryParse(parent.Address, out var parentArea);

            // Root sheet first, then other sheets; row-major within a sheet.
            var ordered = hits
                .OrderBy(h => h.Book == RootBook && h.Sheet == RootSheet ? 0 : 1)
                .ThenBy(h => h.Book).ThenBy(h => h.Sheet).ThenBy(h => h.Row).ThenBy(h => h.Col)
                .ToList();

            // Collapse horizontal runs of the same formula (e.g. a whole timeline row) into one node.
            var kids = new List<ExplorerNode>();
            int i = 0;
            while (i < ordered.Count)
            {
                if (kids.Count >= MaxDependentNodes)
                {
                    kids.Add(new ExplorerNode { Kind = NodeKind.More, Element = $"… {ordered.Count - i:N0} more dependents", Info = "", Value = "", Location = "" });
                    break;
                }
                int j = i + 1;
                while (j < ordered.Count && ordered[j].Book == ordered[i].Book && ordered[j].Sheet == ordered[i].Sheet &&
                       ordered[j].Row == ordered[i].Row && ordered[j].GroupId == ordered[i].GroupId &&
                       ordered[j].Via == ordered[i].Via && ordered[j].Col == ordered[j - 1].Col + 1)
                    j++;
                kids.Add(j - i == 1
                    ? DependentCell(ordered[i], parent, parentArea)
                    : DependentRun(ordered.GetRange(i, j - i), parent, parentArea));
                i = j;
            }
            return kids;
        }

        private ExplorerNode DependentCell(Dependencies.DependentHit hit, NavTarget parent, A1Area parentArea)
        {
            var ws = GetSheet(hit.Book, hit.Sheet);
            var cell = (Excel.Range)ws.Cells[hit.Row, hit.Col];
            var ctx = ContextFor(cell);
            var target = TargetOf(cell);
            var (s, e) = FindRefSpan(ctx, parent, parentArea, hit.Via);
            return new ExplorerNode
            {
                Kind = NodeKind.Cell,
                Element = target.Display(RootBook, RootSheet),
                Info = hit.Via != null ? "via " + hit.Via : hit.IsDynamic ? "dynamic ref" : "",
                Value = SafeFormat(cell),
                Label = RowLabel(cell),
                Location = target.Display(RootBook, RootSheet),
                Target = target,
                Ctx = ctx,
                Owner = ctx,
                SpanStart = s,
                SpanEnd = e,
                HasChildren = Dependencies.IndexManager.Index.HasDependents(hit.Book, hit.Sheet, A1Area.FromCell(hit.Row, hit.Col), IncludeIndirect),
                Extra = DependentsExpander(target),
            };
        }

        private ExplorerNode DependentRun(List<Dependencies.DependentHit> run, NavTarget parent, A1Area parentArea)
        {
            var first = run[0];
            var ws = GetSheet(first.Book, first.Sheet);
            var rng = ws.Range[ws.Cells[first.Row, first.Col], ws.Cells[first.Row, run[run.Count - 1].Col]];
            var target = TargetOf(rng);
            var ctx = ContextFor((Excel.Range)ws.Cells[first.Row, first.Col]);
            var (s, e) = FindRefSpan(ctx, parent, parentArea, first.Via);
            return new ExplorerNode
            {
                Kind = NodeKind.DependentRun,
                Element = target.Display(RootBook, RootSheet),
                Info = $"{run.Count} cells" + (first.Via != null ? ", via " + first.Via : ""),
                Value = SafeArray(rng),
                Label = RowLabel((Excel.Range)ws.Cells[first.Row, first.Col]),
                Location = target.Display(RootBook, RootSheet),
                Target = target,
                Ctx = ctx,
                Owner = ctx,
                SpanStart = s,
                SpanEnd = e,
                HasChildren = true,
                Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => run.Select(h => DependentCell(h, parent, parentArea)).ToList()),
            };
        }

        /// <summary>Span of the reference (or name) in a dependent's formula that points at the parent.</summary>
        private (int Start, int End) FindRefSpan(CellContext ctx, NavTarget parent, A1Area parentArea, string via)
        {
            if (ctx.Parse == null) return (-1, -1);
            foreach (var n in ctx.Parse.Root.Descendants())
            {
                if (n is RefNode r)
                {
                    string book = r.Prefix?.Workbook != null ? System.IO.Path.GetFileName(r.Prefix.Workbook) : ctx.Workbook;
                    string sheet = r.Prefix?.Sheet ?? ctx.Sheet;
                    if (string.Equals(book, parent.Workbook, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(sheet, parent.Sheet, StringComparison.OrdinalIgnoreCase) &&
                        r.Area.Intersects(parentArea))
                        return (r.Start, r.End);
                }
                else if (n is NameNode nm && via != null && string.Equals(Strip(nm.Name), via, StringComparison.OrdinalIgnoreCase))
                {
                    return (nm.Start, nm.End);
                }
            }
            return (1, ctx.Formula?.Length ?? 1);
        }

        // ======================= cells =======================

        private ExplorerNode CellNode(Excel.Range cell, string info, CellContext parentCtx, Node ast)
        {
            var ctx = ContextFor(cell);
            var target = TargetOf(cell);
            var n = new ExplorerNode
            {
                Kind = NodeKind.Cell,
                Element = target.Display(RootBook, RootSheet),
                Info = info,
                Location = target.Display(RootBook, RootSheet),
                Target = target,
                Value = SafeFormat(cell),
                Label = RowLabel(cell),
                Ctx = ctx,
                Owner = ctx.Formula != null ? ctx : parentCtx,
                SpanStart = ctx.Formula != null ? 1 : ast?.Start ?? -1,
                SpanEnd = ctx.Formula != null ? ctx.Formula.Length : ast?.End ?? -1,
                HasChildren = ctx.Formula != null,
            };
            if (ctx.Formula != null)
                n.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => CellChildren(ctx));
            return n;
        }

        private CellContext ContextFor(Excel.Range cell)
        {
            var ws = (Excel.Worksheet)cell.Worksheet;
            var ctx = new CellContext
            {
                Workbook = ((Excel.Workbook)ws.Parent).Name,
                Sheet = ws.Name,
                Address = cell.Address[false, false],
            };
            ctx.Label = (ctx.Workbook != RootBook ? $"[{ctx.Workbook}]" : "") + ctx.Sheet + "!" + ctx.Address;
            if (cell.HasFormula is bool hf && hf)
            {
                ctx.NumberFormat = ValueFormatter.NumberFormatOf(cell);
                try { if (cell.Value2 is double cv) ctx.CellValue = cv; } catch { }
                ctx.Formula = GetFormula2(cell);
                ctx.Parse = Parser.Parse(ctx.Formula);
            }
            return ctx;
        }

        /// <summary>For the start-up warm-up (Infrastructure.Warmup): the reads the first explorer node makes, nothing evaluated.</summary>
        internal void WarmUp(Excel.Range cell)
        {
            var ws = (Excel.Worksheet)cell.Worksheet;
            RootBook = ((Excel.Workbook)ws.Parent).Name;
            RootSheet = ws.Name;
            ContextFor(cell);
            TargetOf(cell).Display(RootBook, RootSheet);
            SafeFormat(cell);
            RowLabel(cell);
            GetFormula2(cell);
        }

        internal static string GetFormula2(Excel.Range cell)
        {
            try { return (string)cell.GetType().InvokeMember("Formula2", BindingFlags.GetProperty, null, cell, null); }
            catch { return (string)cell.Formula; }
        }

        private static NavTarget TargetOf(Excel.Range r)
        {
            var ws = (Excel.Worksheet)r.Worksheet;
            return new NavTarget { Workbook = ((Excel.Workbook)ws.Parent).Name, Sheet = ws.Name, Address = r.Address[false, false] };
        }

        private static string SafeFormat(Excel.Range cell)
        {
            try { return ValueFormatter.Format(cell.Value2, ValueFormatter.NumberFormatOf(cell)); }
            catch { return ""; }
        }

        // ======================= expressions =======================

        private ExplorerNode Expr(Node ast, CellContext ctx, string info)
        { Deep.Check();
            // @Range (implicit intersection): the one cell the formula uses, not the whole range.
            if (ast is UnaryNode at && at.Op == "@")
            {
                var implicitNode = ImplicitExpr(at, ctx, info);
                if (implicitNode != null) return implicitNode;
            }

            // Transparent wrappers.
            while (true)
            {
                if (ast is ParenNode p) { ast = p.Inner; continue; }
                if (ast is UnaryNode u && u.Op == "@") { ast = u.Operand; continue; }
                break;
            }

            switch (ast)
            {
                case LiteralNode lit:
                    return Span(new ExplorerNode
                    {
                        Kind = lit.Kind == LiteralKind.Error ? NodeKind.Error : NodeKind.Literal,
                        Element = lit.Text,
                        Info = info,
                        Value = lit.Kind == LiteralKind.String ? Unquote(lit.Text) : lit.Text,
                    }, ast, ctx);

                case MissingNode _:
                    return Span(new ExplorerNode { Kind = NodeKind.Missing, Element = "(omitted)", Info = info, Value = "" }, ast, ctx);

                case RefNode r:
                    return RefExpr(r, ctx, info);

                case NameNode nm:
                    if (ctx.Locals != null && ctx.Locals.TryGetValue(Strip(nm.Name), out var bound))
                        return LocalExpr(nm, bound, ctx, info);
                    return NameExpr(nm, ctx, info);

                case StructuredRefNode s:
                    return EvalRefExpr(ast, ctx, info, NodeKind.Structured, s.Text);

                case ErrorRefNode e:
                    return Span(new ExplorerNode { Kind = NodeKind.Error, Element = ast.TextIn(ctx.Formula), Info = info, Value = e.Error }, ast, ctx);

                case FunctionNode fn:
                    return FunctionExpr(fn, ctx, info);

                case UnaryNode un:
                    return OperatorExpr(ast, ctx, info, new List<(Node, string, string)> { (un.Operand, "", null) });

                case PercentNode pc:
                    return OperatorExpr(ast, ctx, info, new List<(Node, string, string)> { (pc.Operand, "", null) });

                case BinaryNode b:
                    return OperatorExpr(ast, ctx, info, Flatten(b));

                case ArrayNode _:
                    return Span(new ExplorerNode { Kind = NodeKind.Literal, Element = ast.TextIn(ctx.Formula), Info = info, Value = ast.TextIn(ctx.Formula) }, ast, ctx);

                default:
                    return Span(new ExplorerNode { Kind = NodeKind.Error, Element = ast.TextIn(ctx.Formula), Info = info, Value = "(unparsed)" }, ast, ctx);
            }
        }

        /// <summary>
        /// @Data!A:A in row 5 uses Data!A5: the cell of the range in the formula's own row (or column). Null when the
        /// operand isn't a multi-cell range, so the @ is just passed over.
        /// </summary>
        private ExplorerNode ImplicitExpr(UnaryNode at, CellContext ctx, string info)
        {
            if (!(Evaluate(at.Operand, ctx) is Excel.Range rng) || (long)rng.Rows.Count * rng.Columns.Count <= 1) return null;
            string text = at.TextIn(ctx.Formula);
            var cell = Intersect(rng, GetSheet(ctx.Workbook, ctx.Sheet), ctx);
            if (cell == null)
                return Span(new ExplorerNode { Kind = NodeKind.Error, Element = text, Info = info, Value = "#VALUE!" }, at, ctx);
            return RangeNode(cell, text, info, ctx, at);
        }

        /// <summary>
        /// The cell implicit intersection picks from a multi-cell range for the formula in ctx: the range's cell in the
        /// formula's row (one-column range), column (one-row range) or both. Null when there is none (#VALUE!).
        /// </summary>
        private static Excel.Range Intersect(Excel.Range rng, Excel.Worksheet homeSheet, CellContext ctx)
        {
            var home = homeSheet?.Range[ctx.Address] as Excel.Range;
            if (home == null) return null;
            int row = home.Row, col = home.Column;
            int r0 = rng.Row, c0 = rng.Column, r1 = r0 + rng.Rows.Count - 1, c1 = c0 + rng.Columns.Count - 1;
            int r = rng.Rows.Count == 1 ? r0 : row, c = rng.Columns.Count == 1 ? c0 : col;
            if (r < r0 || r > r1 || c < c0 || c > c1) return null;
            return (Excel.Range)((Excel.Worksheet)rng.Worksheet).Cells[r, c];
        }

        private static string External(Excel.Range r, Excel.Worksheet from)
        {
            var tws = (Excel.Worksheet)r.Worksheet;
            string book = ((Excel.Workbook)tws.Parent).Name;
            string sheet = book == ((Excel.Workbook)from.Parent).Name ? tws.Name : "[" + book + "]" + tws.Name;
            return "'" + sheet.Replace("'", "''") + "'!" + r.Address[true, true];
        }

        private static ExplorerNode Span(ExplorerNode n, Node ast, CellContext ctx)
        {
            n.Owner = ctx;
            n.Ctx = ctx;
            n.Ast = ast;
            n.SpanStart = ast.Start;
            n.SpanEnd = ast.End;
            return n;
        }

        private ExplorerNode FunctionExpr(FunctionNode fn, CellContext ctx, string info)
        {
            var node = Span(new ExplorerNode { Kind = NodeKind.Function, Element = fn.Name, Info = info, HasChildren = fn.Args.Count > 0 }, fn, ctx);
            // A LAMBDA on its own is a function, not a value (it is called by what follows it, e.g. LAMBDA(x,x*2)(3)).
            var result = fn.Name == "LAMBDA" ? "(function)" : Evaluate(fn, ctx);
            Excel.Range resultRange = result as Excel.Range;
            ApplyValue(node, result);

            CellContext argCtx = ctx;
            if (fn.Name == "LET" && fn.Args.Count >= 3)
            {
                var locals = ctx.Locals != null ? new Dictionary<string, Node>(ctx.Locals, StringComparer.OrdinalIgnoreCase) : new Dictionary<string, Node>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < fn.Args.Count - 1; i += 2)
                    if (fn.Args[i] is NameNode ln) locals[Strip(ln.Name)] = fn.Args[i + 1];
                argCtx = Clone(ctx, locals);
            }
            else if (fn.Name == "LAMBDA")
            {
                var locals = ctx.Locals != null ? new Dictionary<string, Node>(ctx.Locals, StringComparer.OrdinalIgnoreCase) : new Dictionary<string, Node>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < fn.Args.Count - 1; i++)
                    if (fn.Args[i] is NameNode ln) locals[Strip(ln.Name)] = null;
                argCtx = Clone(ctx, locals);
            }

            node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self =>
            {
                var kids = new List<ExplorerNode>();
                for (int i = 0; i < fn.Args.Count; i++)
                {
                    var argInfo = FunctionInfo.ArgName(fn.Name, i, fn.Args.Count);
                    bool isLetName = (fn.Name == "LET" && i % 2 == 0 && i < fn.Args.Count - 1) || (fn.Name == "LAMBDA" && i < fn.Args.Count - 1);
                    if (isLetName && fn.Args[i] is NameNode varName)
                        kids.Add(Span(new ExplorerNode { Kind = NodeKind.Local, Element = Strip(varName.Name), Info = argInfo, Value = "(variable)" }, varName, ctx));
                    else
                        kids.Add(Expr(fn.Args[i], argCtx, argInfo));
                }
                MarkActivePath(fn, argCtx, kids);
                // A "⇒ result" row only where the referenced cells are not already one of the visible arguments
                // (INDEX, OFFSET, INDIRECT, XLOOKUP…), not for branching functions such as IF or CHOOSE.
                bool branching = fn.Name == "IF" || fn.Name == "IFS" || fn.Name == "CHOOSE" || fn.Name == "IFERROR" ||
                                 fn.Name == "IFNA" || fn.Name == "SWITCH" || fn.Name == "MIN" || fn.Name == "MAX";
                bool indirect = fn.Name == "OFFSET" || fn.Name == "INDIRECT";
                if (resultRange != null && !branching && (!indirect || IncludeIndirect))
                    kids.Add(RangeNode(resultRange, "⇒ " + DisplayOf(resultRange), "result", ctx, null));
                return kids;
            });
            if (resultRange != null && (IncludeIndirect || (fn.Name != "OFFSET" && fn.Name != "INDIRECT"))) node.HasChildren = true;
            else if (node.Target == null)
            {
                // Where the result comes from (e.g. IF → MIN → B5), shown in the Location column.
                var src = SourceOf(fn, ctx);
                if (src != null)
                {
                    node.Target = src;
                    node.Location = src.Display(RootBook, RootSheet);
                }
            }
            return node;
        }

        /// <summary>
        /// Children of a cell: a top-level operator is folded into the cell, so =IF(...)*B8 shows
        /// IF and B8 directly under the cell rather than under an extra "IF(...)*B8" node.
        /// </summary>
        private List<ExplorerNode> CellChildren(CellContext cctx)
        {
            Node root = cctx.Parse.Root;
            while (root is ParenNode p) root = p.Inner;
            if (root is BinaryNode b && b.Op != ":" && b.Op != " " && b.Op != ",")
                return Flatten(b).Select(o => { var k = Expr(o.Item1, cctx, ""); k.Operator = Symbol(o.Item3); return k; }).ToList();
            return new List<ExplorerNode> { Expr(cctx.Parse.Root, cctx, "") };
        }

        /// <summary>
        /// The cell a sub-expression's current value comes from, if it comes straight from one cell:
        /// a reference itself, the active branch of IF/IFS/CHOOSE/IFERROR/IFNA, the argument (or cell within a
        /// range) that MIN/MAX picked, or the cell a reference-returning function (INDEX, XLOOKUP, OFFSET…) gives.
        /// </summary>
        private NavTarget SourceOf(Node ast, CellContext ctx, int depth = 0)
        { Deep.Check();
            if (ast == null || depth > 10) return null;
            try
            {
                switch (ast)
                {
                    case ParenNode p: return SourceOf(p.Inner, ctx, depth + 1);
                    case UnaryNode u when u.Op == "@" || u.Op == "+": return SourceOf(u.Operand, ctx, depth + 1);
                    case RefNode r when r.Prefix?.SheetLast == null && r.Area.IsSingleCell:
                    {
                        string book = r.Prefix?.Workbook != null ? System.IO.Path.GetFileName(r.Prefix.Workbook) : ctx.Workbook;
                        return new NavTarget { Workbook = book, Sheet = r.Prefix?.Sheet ?? ctx.Sheet, Address = r.Area.ToAddress() };
                    }
                    case NameNode nm:
                    {
                        if (ctx.Locals != null && ctx.Locals.TryGetValue(Strip(nm.Name), out var bound))
                            return bound == null ? null : SourceOf(bound, ctx, depth + 1);
                        var name = FindName(nm, ctx);
                        Excel.Range target = null;
                        try { target = name?.RefersToRange; } catch { }
                        return target != null && (long)target.Rows.Count * target.Columns.Count == 1 ? TargetOf(target) : null;
                    }
                    case FunctionNode fn:
                        return FunctionSource(fn, ctx, depth);
                    default:
                        return null;
                }
            }
            catch { return null; }
        }

        private NavTarget FunctionSource(FunctionNode fn, CellContext ctx, int depth)
        {
            int n = fn.Args.Count;
            switch (fn.Name)
            {
                case "IF" when n >= 2:
                {
                    var t = AsBool(Evaluate(fn.Args[0], ctx));
                    if (t == null) return null;
                    return t.Value ? SourceOf(fn.Args[1], ctx, depth + 1) : n >= 3 ? SourceOf(fn.Args[2], ctx, depth + 1) : null;
                }
                case "IFS":
                    for (int i = 0; i + 1 < n; i += 2)
                    {
                        var t = AsBool(Evaluate(fn.Args[i], ctx));
                        if (t == null) return null;
                        if (t.Value) return SourceOf(fn.Args[i + 1], ctx, depth + 1);
                    }
                    return null;
                case "IFERROR" when n == 2:
                case "IFNA" when n == 2:
                {
                    var v = SimpleValue(Evaluate(fn.Args[0], ctx));
                    if (v == null) return null;
                    bool err = v is string s && s.StartsWith("#", StringComparison.Ordinal) && (fn.Name == "IFERROR" || s == "#N/A");
                    return SourceOf(fn.Args[err ? 1 : 0], ctx, depth + 1);
                }
                case "CHOOSE" when n >= 2:
                {
                    if (!(SimpleValue(Evaluate(fn.Args[0], ctx)) is double idx) || idx < 1 || idx >= n) return null;
                    return SourceOf(fn.Args[(int)idx], ctx, depth + 1);
                }
                case "MIN":
                case "MAX":
                {
                    if (!(SimpleValue(Evaluate(fn, ctx)) is double result)) return null;
                    foreach (var arg in fn.Args)
                    {
                        var cell = CellWithValue(arg, ctx, result);
                        if (cell != null) return cell;
                    }
                    return null;
                }
                default:
                {
                    // Functions that return a reference: the referenced cell.
                    if (Evaluate(fn, ctx) is Excel.Range r && (long)r.Rows.Count * r.Columns.Count == 1) return TargetOf(r);
                    return null;
                }
            }
        }

        /// <summary>For MIN/MAX: the cell (in this argument, or inside the range it names) whose value equals <paramref name="result"/>.</summary>
        private NavTarget CellWithValue(Node arg, CellContext ctx, double result)
        {
            var v = Evaluate(arg, ctx);
            if (v is Excel.Range rng)
            {
                long count = (long)rng.Rows.Count * rng.Columns.Count;
                if (count == 1) return SimpleValue(rng.Value2) is double d && d == result ? TargetOf(rng) : null;
                if (count > 100000) return null;
                if (!(rng.Value2 is object[,] arr)) return null;
                int r0 = arr.GetLowerBound(0), c0 = arr.GetLowerBound(1);
                for (int r = r0; r <= arr.GetUpperBound(0); r++)
                    for (int c = c0; c <= arr.GetUpperBound(1); c++)
                        if (arr[r, c] is double x && x == result)
                            return TargetOf((Excel.Range)rng.Cells[r - r0 + 1, c - c0 + 1]);
                return null;
            }
            return SimpleValue(v) is double dv && dv == result ? SourceOf(arg, ctx) : null;
        }

        /// <summary>
        /// For branching functions, marks which argument Excel is using now (bold) and which it is not (greyed,
        /// hidden when the explorer trims inactive paths). Arguments that are always evaluated stay unmarked.
        /// </summary>
        private void MarkActivePath(FunctionNode fn, CellContext ctx, List<ExplorerNode> kids)
        {
            try
            {
                int n = Math.Min(fn.Args.Count, kids.Count);
                void Set(int active, int from, int to)
                {
                    for (int i = from; i <= to && i < n; i++)
                    {
                        kids[i].ActiveBranch = i == active;
                        kids[i].Inactive = i != active;
                    }
                }

                switch (fn.Name)
                {
                    case "IF" when n >= 2:
                    {
                        var test = AsBool(Evaluate(fn.Args[0], ctx));
                        if (test == null) return;
                        // Branch 2 (value_if_false) may be omitted: then FALSE returns FALSE with nothing to show.
                        Set(test.Value ? 1 : 2, 1, Math.Max(2, n - 1));
                        break;
                    }
                    case "IFERROR":
                    case "IFNA":
                        if (n < 2) return;
                    {
                        // References evaluate to ranges: compare their values, not the range objects.
                        var v = SimpleValue(Evaluate(fn.Args[0], ctx));
                        if (v == null) return;
                        bool isError = v is string s && s.StartsWith("#", StringComparison.Ordinal) && (fn.Name == "IFERROR" || s == "#N/A");
                        Set(isError ? 1 : 0, 0, 1);
                        break;
                    }
                    case "CHOOSE" when n >= 2:
                    {
                        if (!(SimpleValue(Evaluate(fn.Args[0], ctx)) is double idx)) return;
                        Set((int)idx, 1, n - 1);
                        break;
                    }
                    case "MIN":
                    case "MAX":
                    {
                        // Bold the argument MIN/MAX picked (the others are still evaluated, so not greyed).
                        if (!(SimpleValue(Evaluate(fn, ctx)) is double result)) return;
                        for (int i = 0; i < n; i++)
                        {
                            if (CellWithValue(fn.Args[i], ctx, result) != null || (SimpleValue(Evaluate(fn.Args[i], ctx)) is double v && v == result))
                            {
                                kids[i].ActiveBranch = true;
                                break;
                            }
                        }
                        break;
                    }
                    case "SWITCH" when n >= 3:
                    {
                        // SWITCH(expr, value1, result1, …, [default]): the matching value's result is used.
                        var key = SimpleValue(Evaluate(fn.Args[0], ctx));
                        if (key == null) return;
                        bool hasDefault = n % 2 == 0;
                        int last = hasDefault ? n - 2 : n - 1;
                        int chosen = hasDefault ? n - 1 : -1;
                        for (int i = 1; i + 1 <= last; i += 2)
                        {
                            var v = SimpleValue(Evaluate(fn.Args[i], ctx));
                            if (v == null) return;
                            bool eq = v is string sv && key is string sk ? string.Equals(sv, sk, StringComparison.OrdinalIgnoreCase) : Equals(v, key);
                            if (eq) { chosen = i + 1; break; }
                        }
                        for (int i = 1; i < n; i++)
                        {
                            bool isResult = (i % 2 == 0) || (hasDefault && i == n - 1);
                            kids[i].ActiveBranch = i == chosen;
                            kids[i].Inactive = isResult && i != chosen;
                        }
                        break;
                    }
                    case "IFS" when n >= 2:
                    {
                        // Pairs (test, value): the first TRUE test picks its value; later pairs are never evaluated.
                        int chosen = -1;
                        for (int i = 0; i + 1 < n; i += 2)
                        {
                            var t = AsBool(Evaluate(fn.Args[i], ctx));
                            if (t == null) return;
                            if (t.Value) { chosen = i; break; }
                        }
                        for (int i = 0; i < n; i++)
                        {
                            bool unused = chosen >= 0 && i > chosen + 1;
                            bool isValue = i % 2 == 1;
                            kids[i].Inactive = unused || (isValue && i != chosen + 1);
                            kids[i].ActiveBranch = chosen >= 0 && i == chosen + 1; // no TRUE test: #N/A, nothing in use
                        }
                        break;
                    }
                }
            }
            catch (Exception ex) { Infrastructure.Log.Error("Active path", ex); }
        }

        /// <summary>Computes (once) the simplified form of a cell's formula for its current inputs.</summary>
        public void EnsureSimplified(CellContext ctx)
        {
            if (ctx?.Formula == null || ctx.Simplified != null) return;
            ctx.Simplified = Simplifier.Simplify(ctx.Formula, new SimplifyOptions { ReadableNumbers = true },
                                                 node => SimpleValue(Evaluate(node, ctx)), null, out int changes);
            ctx.SimplifiedChanges = changes;
        }

        /// <summary>Evaluation result as the simplifier wants it: double, bool, string or "#ERR!" text; null if unknown.</summary>
        private static object SimpleValue(object v)
        {
            switch (v)
            {
                case null: return null;
                case double _:
                case bool _: return v;
                case string s: return s;
                case int code: return ValueFormatter.ErrorText(code);
                case Excel.Range r:
                    try
                    {
                        if ((long)r.Rows.Count * r.Columns.Count != 1) return null;
                        return SimpleValue(r.Value2);
                    }
                    catch { return null; }
                default: return null;
            }
        }

        private static bool? AsBool(object v)
        {
            switch (v)
            {
                case bool b: return b;
                case double d: return d != 0;
                case Excel.Range r:
                    try { return AsBool(r.Value2); } catch { return null; }
                default: return null;
            }
        }

        private ExplorerNode OperatorExpr(Node ast, CellContext ctx, string info, List<(Node node, string info, string op)> operands)
        {
            var node = Span(new ExplorerNode { Kind = NodeKind.Operator, Element = ast.TextIn(ctx.Formula), Info = info, HasChildren = true }, ast, ctx);
            var result = Evaluate(ast, ctx);
            var resultRange = result as Excel.Range;
            ApplyValue(node, result);
            node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self =>
            {
                var kids = operands.Select(o => { var k = Expr(o.node, ctx, o.info); k.Operator = Symbol(o.op); return k; }).ToList();
                if (resultRange != null)
                    kids.Add(RangeNode(resultRange, "⇒ " + DisplayOf(resultRange), "result", ctx, null));
                return kids;
            });
            return node;
        }

        /// <summary>Flattens left-associative chains of same-precedence operators into one operand list.</summary>
        private static List<(Node, string, string)> Flatten(BinaryNode b)
        {
            int cls = OpClass(b.Op);
            var list = new List<(Node, string, string)>();
            void Walk(Node n, string opBefore)
            {
                Deep.Check();
                if (n is BinaryNode bb && OpClass(bb.Op) == cls && cls != 0)
                {
                    Walk(bb.Left, opBefore);
                    Walk(bb.Right, bb.Op);
                }
                else list.Add((n, "", opBefore));
            }
            if (cls == 0)
            {
                list.Add((b.Left, "", null));
                list.Add((b.Right, "", b.Op));
            }
            else Walk(b, null);
            return list;
        }

        private static int OpClass(string op)
        {
            switch (op)
            {
                case "+": case "-": return 1;
                case "*": case "/": return 2;
                case "&": return 3;
                case "^": return 4;
                default: return 0; // comparisons, ranges etc. are not flattened
            }
        }

        /// <summary>How an operand joins the one before it, as shown in the tree gutter (× ÷ + − …).</summary>
        private static string Symbol(string op)
        {
            switch (op)
            {
                case null: return null;
                case "*": return "×";
                case "/": return "÷";
                case "-": return "−";
                case "<>": return "≠";
                case "<=": return "≤";
                case ">=": return "≥";
                case " ": return "∩";
                case ",": return "∪";
                default: return op;
            }
        }

        // ======================= references =======================

        private ExplorerNode RefExpr(RefNode r, CellContext ctx, string info)
        {
            string text = r.TextIn(ctx.Formula);
            if (r.Prefix != null && r.Prefix.Is3D)
            {
                // Sheet1:Sheet20!B5: one child per sheet in the span, each opening like any other reference.
                var n3 = Span(new ExplorerNode { Kind = NodeKind.Range, Element = text, Info = info, Location = text }, r, ctx);
                ApplyValue(n3, Evaluate(r, ctx));
                string book3 = r.Prefix.Workbook != null ? System.IO.Path.GetFileName(r.Prefix.Workbook) : ctx.Workbook;
                var span = SheetsInSpan(book3, r.Prefix.Sheet, r.Prefix.SheetLast);
                if (span.Count > 0)
                {
                    n3.HasChildren = true;
                    if (string.IsNullOrEmpty(n3.Value) || n3.Value.StartsWith("#"))
                    {
                        // A 3-D reference has no single value: show the total of its numbers across the sheets.
                        try
                        {
                            double total = 0;
                            foreach (var ws3 in span) total += _app.WorksheetFunction.Sum(ws3.Range[r.Area.ToAddress()]);
                            ApplyValue(n3, total);
                            n3.Info = string.IsNullOrEmpty(n3.Info) ? $"total of {span.Count} sheets" : n3.Info;
                        }
                        catch { n3.Value = $"({span.Count} sheets)"; }
                    }
                    n3.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => span.Select(ws =>
                    {
                        var rng = ws.Range[r.Area.ToAddress()];
                        return RangeNode(rng, DisplayOf(rng), "", ctx, null);
                    }).ToList());
                }
                return n3;
            }

            string book = r.Prefix?.Workbook != null ? System.IO.Path.GetFileName(r.Prefix.Workbook) : ctx.Workbook;
            string sheet = r.Prefix?.Sheet ?? ctx.Sheet;
            var ws = GetSheet(book, sheet);
            if (ws == null)
            {
                // External workbook not open, or a deleted sheet: show Excel's value only.
                var nx = Span(new ExplorerNode { Kind = NodeKind.Reference, Element = text, Info = info, Location = text }, r, ctx);
                ApplyValue(nx, Evaluate(r, ctx));
                if (string.IsNullOrEmpty(nx.Value)) nx.Value = "(workbook not open)";
                return nx;
            }

            Excel.Range rng = ws.Range[r.Area.ToAddress()];
            if (r.Spill)
            {
                try
                {
                    var spill = rng.GetType().InvokeMember("SpillingToRange", BindingFlags.GetProperty, null, rng, null) as Excel.Range;
                    if (spill != null) rng = spill;
                }
                catch { /* not spilling */ }
            }
            return RangeNode(rng, text, info, ctx, r);
        }

        /// <summary>A node for a range (or single cell) referenced from a formula.</summary>
        private ExplorerNode RangeNode(Excel.Range rng, string element, string info, CellContext ownerCtx, Node ast, NodeKind? kind = null)
        {
            var target = TargetOf(rng);
            long count = (long)rng.Rows.Count * rng.Columns.Count;
            var node = new ExplorerNode
            {
                Element = element,
                Info = info,
                Target = target,
                Location = target.Display(RootBook, RootSheet),
                Label = RowLabelOf(rng),
                Owner = ownerCtx,
                Ctx = ownerCtx,
                Ast = ast,
                SpanStart = ast?.Start ?? -1,
                SpanEnd = ast?.End ?? -1,
            };

            if (count == 1)
            {
                node.Kind = kind ?? NodeKind.Reference;
                node.Value = SafeFormat(rng);
                bool hasFormula = rng.HasFormula is bool hf && hf;
                node.HasChildren = hasFormula;
                if (hasFormula)
                {
                    node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self =>
                    {
                        var cctx = ContextFor(rng);
                        return CellChildren(cctx);
                    });
                }
                return node;
            }

            node.Kind = kind ?? NodeKind.Range;
            node.HasChildren = true;
            node.Value = count <= 100000 ? SafeArray(rng) : $"[{rng.Rows.Count}×{rng.Columns.Count}]";
            node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => RangeCells(rng));
            return node;
        }

        private static string SafeArray(Excel.Range rng)
        {
            try
            {
                var v = rng.Value2;
                return v is object[,] a ? ValueFormatter.ArrayText(a) : ValueFormatter.Format(v);
            }
            catch { return ""; }
        }

        /// <summary>Children of a multi-cell range: one node per cell (used part only, capped).</summary>
        private List<ExplorerNode> RangeCells(Excel.Range rng)
        {
            var ws = (Excel.Worksheet)rng.Worksheet;
            var used = _app.Intersect(rng, Infrastructure.Used.Content(ws));
            var kids = new List<ExplorerNode>();
            if (used == null) return kids;

            foreach (Excel.Range area in used.Areas)
            {
                int rows = area.Rows.Count, cols = area.Columns.Count;
                long total = (long)rows * cols;
                int r0 = area.Row, c0 = area.Column;
                object values = area.Value2;
                object formulas;
                try { formulas = area.GetType().InvokeMember("Formula2", BindingFlags.GetProperty, null, area, null); }
                catch { formulas = area.Formula; }
                var vArr = values as object[,];
                var fArr = formulas as object[,];
                string uniformFormat = ValueFormatter.NumberFormatOf(area);

                for (int r = 1; r <= rows; r++)
                {
                    string rowLabel = null; // one lookup per row: every cell on it shares the row's label
                    for (int c = 1; c <= cols; c++)
                    {
                        if (kids.Count >= MaxRangeChildren)
                        {
                            kids.Add(new ExplorerNode
                            {
                                Kind = NodeKind.More,
                                Element = $"… {total - (long)(r - 1) * cols - (c - 1):N0} more cells",
                                Info = "", Value = "", Location = "",
                            });
                            return kids;
                        }
                        object v = vArr != null ? vArr[r, c] : values;
                        string f = (fArr != null ? fArr[r, c] : formulas) as string;
                        bool isFormula = f != null && f.StartsWith("=", StringComparison.Ordinal);
                        var cell = (Excel.Range)ws.Cells[r0 + r - 1, c0 + c - 1];
                        string fmt = uniformFormat ?? ValueFormatter.NumberFormatOf(cell);
                        var target = new NavTarget
                        {
                            Workbook = ((Excel.Workbook)ws.Parent).Name,
                            Sheet = ws.Name,
                            Address = A1Area.ColumnName(c0 + c - 1) + (r0 + r - 1),
                        };
                        var n = new ExplorerNode
                        {
                            Kind = NodeKind.Cell,
                            Element = target.Display(RootBook, RootSheet),
                            Info = "",
                            Value = ValueFormatter.Format(v, fmt),
                            Label = rowLabel ?? (rowLabel = RowLabel(cell)),
                            Location = target.Display(RootBook, RootSheet),
                            Target = target,
                            HasChildren = isFormula,
                        };
                        if (isFormula)
                        {
                            var captured = cell;
                            n.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self =>
                            {
                                var cctx = ContextFor(captured);
                                self.Owner = cctx;
                                self.SpanStart = 1;
                                self.SpanEnd = cctx.Formula.Length;
                                return CellChildren(cctx);
                            });
                        }
                        kids.Add(n);
                    }
                }
            }
            return kids;
        }

        // ======================= names =======================

        private ExplorerNode NameExpr(NameNode nm, CellContext ctx, string info)
        {
            string text = nm.TextIn(ctx.Formula);
            var name = FindName(nm, ctx);
            if (name == null)
            {
                var unknown = Span(new ExplorerNode { Kind = NodeKind.Name, Element = text, Info = info, Location = "" }, nm, ctx);
                ApplyValue(unknown, Evaluate(nm, ctx));
                return unknown;
            }

            var facts = FactsFor(nm, ctx);
            Excel.Range target = null;
            if (facts.Text != null)
            {
                // Relative or INDIRECT name: what it gives in this formula's cell.
                try { target = EvalGuard.Allowed(facts.Text) ? GetSheet(ctx.Workbook, ctx.Sheet)?.Evaluate(facts.Text) as Excel.Range : null; }
                catch { /* not a range */ }
            }
            else
            {
                try { target = name.RefersToRange; } catch { /* not a range */ }
            }
            if (target != null)
                return RangeNode(target, text, info, ctx, nm, NodeKind.Name);

            string refersTo = facts.Text != null ? "=" + facts.Text : name.RefersTo as string ?? "";
            var nctx = new CellContext
            {
                Workbook = ctx.Workbook,
                Sheet = ctx.Sheet,
                Address = ctx.Address,
                Formula = refersTo,
                Parse = Parser.Parse(refersTo),
                Label = "Name " + Strip(nm.Name),
            };
            var node = Span(new ExplorerNode { Kind = NodeKind.Name, Element = text, Info = info, Location = "" }, nm, ctx);
            var value = Evaluate(nm, ctx);
            ApplyValue(node, value);
            bool literal = nctx.Parse.Root is LiteralNode;
            node.HasChildren = !literal || value is Excel.Range;
            node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => new List<ExplorerNode> { Expr(nctx.Parse.Root, nctx, "refers to") });
            return node;
        }

        private Excel.Name FindName(NameNode nm, CellContext ctx)
        {
            string n = nm.Name;
            try
            {
                if (nm.Prefix != null)
                {
                    var ws = GetSheet(ctx.Workbook, nm.Prefix.Sheet);
                    if (ws != null) { var local = TryName(ws.Names, n); if (local != null) return local; }
                    var wbq = TryBook(nm.Prefix.Sheet);
                    if (wbq != null) return TryName(wbq.Names, n);
                    return null;
                }
                var sheet = GetSheet(ctx.Workbook, ctx.Sheet);
                if (sheet != null) { var local = TryName(sheet.Names, n); if (local != null) return local; }
                var wb = TryBook(ctx.Workbook);
                return wb == null ? null : TryName(wb.Names, n);
            }
            catch { return null; }
        }

        private static Excel.Name TryName(Excel.Names names, string n)
        {
            try
            {
                foreach (Excel.Name candidate in names)
                {
                    string full = candidate.Name;
                    int bang = full.IndexOf('!');
                    string bare = bang >= 0 ? full.Substring(bang + 1) : full;
                    if (string.Equals(bare, n, StringComparison.OrdinalIgnoreCase)) return candidate;
                }
            }
            catch { }
            return null;
        }

        private ExplorerNode LocalExpr(NameNode nm, Node bound, CellContext ctx, string info)
        {
            var node = Span(new ExplorerNode { Kind = NodeKind.Local, Element = Strip(nm.Name), Info = info, Location = "", HasChildren = bound != null }, nm, ctx);
            node.Value = bound == null ? "(parameter)" : "";
            if (bound != null)
            {
                var v = Evaluate(bound, ctx);
                if (v != null) ApplyValue(node, v);
                node.Extra = (Func<ExplorerNode, List<ExplorerNode>>)(self => new List<ExplorerNode> { Expr(bound, ctx, "LET value") });
            }
            return node;
        }

        private ExplorerNode EvalRefExpr(Node ast, CellContext ctx, string info, NodeKind kind, string text)
        {
            var v = Evaluate(ast, ctx);
            if (v is Excel.Range rng) return RangeNode(rng, text, info, ctx, ast, kind);
            var n = Span(new ExplorerNode { Kind = kind, Element = text, Info = info, Location = "" }, ast, ctx);
            ApplyValue(n, v);
            return n;
        }

        // ======================= evaluation =======================

        /// <summary>Evaluates a sub-expression in the context of its sheet. Returns null when it cannot be evaluated standalone.</summary>
        private object Evaluate(Node ast, CellContext ctx)
        { Deep.Check();
            if (ctx.Formula == null) return null;
            string text = ast.TextIn(ctx.Formula);
            if (text.Length == 0 || text.Length > MaxEvalLength) return null;
            if (ContextFunctions.IsMatch(text) || !EvalGuard.Allowed(text)) return null;
            if (RandomFunctions.IsMatch(text)) return RandomPart;
            var ws = GetSheet(ctx.Workbook, ctx.Sheet);
            if (ws == null) return null;
            try
            {
                // Names whose value Worksheet.Evaluate would get wrong: random ones, and relative or INDIRECT ones.
                bool nameSub = false;
                foreach (var nn in ast.Descendants().OfType<NameNode>())
                {
                    if (IsLocal(nn, ctx)) continue;
                    var nf = FactsFor(nn, ctx);
                    if (nf.Random) return RandomPart;
                    if (nf.Text != null) nameSub = true;
                }
                // Worksheet.Evaluate can't do INDIRECT, and works out @ (implicit intersection) and relative names for
                // cell A1 rather than the formula's own cell: put in the cells they give in this formula's cell.
                if (nameSub || IndirectRewrite.Uses(ast) || IndirectRewrite.UsesImplicit(ast))
                    text = IndirectRewrite.Substitute(ast, ctx.Formula, (n, go) =>
                    {
                        if (n is NameNode nn && !IsLocal(nn, ctx))
                        {
                            var nf = FactsFor(nn, ctx);
                            return nf.Text != null ? "(" + nf.Text + ")" : null;
                        }
                        if (n is FunctionNode f && f.Name == "INDIRECT")
                            return ResolveIndirect(ws, ctx, f.Args.Count > 0 ? go(f.Args[0]) : "",
                                                   f.Args.Count > 1 && !(f.Args[1] is MissingNode) ? go(f.Args[1]) : null);
                        if (n is UnaryNode u && u.Op == "@")
                        {
                            string inner = go(u.Operand);
                            object v;
                            try { v = EvalGuard.Allowed(inner) ? ws.Evaluate(inner) : null; } catch { v = null; }
                            if (!(v is Excel.Range rr)) return null;
                            if ((long)rr.Rows.Count * rr.Columns.Count == 1) return inner;
                            var hit = Intersect(rr, ws, ctx);
                            return hit == null ? "#VALUE!" : External(hit, ws);
                        }
                        return null;
                    });
                // LET variables: evaluate the part inside a LET that defines them, as the formula does.
                if (ctx.Locals != null && ctx.Locals.Count > 0 &&
                    ast.Descendants().OfType<NameNode>().Any(n => ctx.Locals.ContainsKey(Strip(n.Name))))
                {
                    text = WithLocals(text, ctx);
                    if (text == null) return null;
                }
                if (text.Length > MaxEvalLength || !EvalGuard.Allowed(text)) return null;
                return ws.Evaluate(text);
            }
            catch { return null; }
        }

        /// <summary>
        /// The text wrapped in LET(name, definition, …, text) with the variables in scope, so a part such as x+1 inside
        /// LET(x, A1*2, x+1) can be evaluated by itself. Null inside a LAMBDA (its parameters have no value).
        /// </summary>
        private static bool IsLocal(NameNode n, CellContext ctx) => ctx.Locals != null && ctx.Locals.ContainsKey(Strip(n.Name));

        /// <summary>What a defined name amounts to in one formula cell.</summary>
        private sealed class NameFacts
        {
            public Excel.Name Name;
            /// <summary>
            /// For a relative name, or one using INDIRECT (directly or through another name): what it refers to in this
            /// formula's cell, as A1 text with absolute references and INDIRECT resolved. Null for other names.
            /// </summary>
            public string Text;
            /// <summary>Uses RAND / RANDBETWEEN / RANDARRAY, so its value can't be worked out again.</summary>
            public bool Random;
        }

        private readonly Dictionary<string, NameFacts> _nameFacts = new Dictionary<string, NameFacts>(StringComparer.OrdinalIgnoreCase);

        private NameFacts FactsFor(NameNode nm, CellContext ctx, int depth = 0)
        {
            string key = ctx.Workbook + "|" + ctx.Sheet + "|" + ctx.Address + "|" + nm.Prefix?.Sheet + "|" + Strip(nm.Name);
            if (_nameFacts.TryGetValue(key, out var f)) return f;
            f = new NameFacts { Name = FindName(nm, ctx) };
            _nameFacts[key] = f; // before looking inside, so a name that refers to itself stops here
            if (f.Name == null) return f;
            try
            {
                string refersTo = f.Name.RefersTo as string ?? "";
                f.Random = RandomFunctions.IsMatch(refersTo);
                string relative = RelativeText(f.Name, ctx);
                if (relative != null) refersTo = relative;
                var parse = Parser.Parse(refersTo);
                if (parse.Root == null || parse.Errors.Count > 0) return f;
                bool special = relative != null || IndirectRewrite.Uses(parse.Root);
                if (depth < 8)
                    foreach (var inner in parse.Root.Descendants().OfType<NameNode>())
                    {
                        var g = FactsFor(inner, ctx, depth + 1);
                        if (g.Random) f.Random = true;
                        if (g.Text != null) special = true;
                    }
                if (!special || f.Random) return f;
                var ws = GetSheet(ctx.Workbook, ctx.Sheet);
                if (ws == null) return f;
                f.Text = IndirectRewrite.Substitute(parse.Root, refersTo, (n, go) =>
                {
                    if (n is FunctionNode fn && fn.Name == "INDIRECT")
                        return ResolveIndirect(ws, ctx, fn.Args.Count > 0 ? go(fn.Args[0]) : "",
                                               fn.Args.Count > 1 && !(fn.Args[1] is MissingNode) ? go(fn.Args[1]) : null);
                    if (n is NameNode inner)
                    {
                        var g = FactsFor(inner, ctx, depth + 1);
                        return g.Text != null ? "(" + g.Text + ")" : null;
                    }
                    return null;
                });
            }
            catch { f.Text = null; }
            return f;
        }

        /// <summary>
        /// For a name with relative references (e.g. defined as Data!A1 with B1 selected, meaning "column A, same row"):
        /// what it refers to from the formula's own cell, as A1 text without "=". Null for a name with only absolute
        /// references, which means the same everywhere.
        /// </summary>
        private string RelativeText(Excel.Name name, CellContext ctx)
        {
            try
            {
                if (!(name.RefersToR1C1 is string r1c1) || r1c1.Length > MaxEvalLength) return null;
                var ws = GetSheet(ctx.Workbook, ctx.Sheet);
                var home = ws?.Range[ctx.Address];
                if (home == null) return null;
                var elsewhere = (Excel.Range)ws.Cells[home.Row == 1 ? 2 : 1, home.Column == 1 ? 2 : 1];
                string Convert(Excel.Range at) => _app.ConvertFormula(r1c1, Excel.XlReferenceStyle.xlR1C1, Excel.XlReferenceStyle.xlA1,
                                                                       Excel.XlReferenceType.xlAbsolute, at) as string;
                string here = Convert(home), there = Convert(elsewhere);
                if (here == null || there == null || here == there) return null;
                return here.StartsWith("=") ? here.Substring(1) : here;
            }
            catch { return null; }
        }

        internal static string WithLocals(string text, CellContext ctx)
        {
            var sb = new StringBuilder("LET(");
            foreach (var kv in ctx.Locals)
            {
                if (kv.Value == null) return null;
                sb.Append(kv.Key).Append(',').Append(kv.Value.TextIn(ctx.Formula)).Append(',');
            }
            return sb.Append(text).Append(')').ToString();
        }

        /// <summary>
        /// What INDIRECT(refText, a1) points to now, as an absolute external reference ('Sheet'!$A$3), or #REF!.
        /// The text INDIRECT receives is only used if it is a plain reference or name (see IndirectRewrite).
        /// </summary>
        internal static string ResolveIndirect(Excel.Worksheet ws, CellContext ctx, string refText, string a1Text)
        {
            try
            {
                if (!EvalGuard.Allowed(refText)) return "#REF!";
                object v = ws.Evaluate(refText);
                if (v is Excel.Range vr) v = (long)vr.Rows.Count * vr.Columns.Count == 1 ? vr.Value2 : null;
                if (!(v is string target) || target.Trim().Length == 0) return "#REF!";
                target = target.Trim();
                bool a1 = true;
                if (a1Text != null)
                {
                    object av = ws.Evaluate(a1Text);
                    if (av is bool b) a1 = b; else if (av is double d) a1 = d != 0;
                }
                if (!a1)
                {
                    // R1C1 text: relative parts count from the formula's own cell.
                    var app = (Excel.Application)ws.Application;
                    var home = ctx != null ? ws.Range[ctx.Address] : ws.Range["A1"];
                    if (!(app.ConvertFormula("=" + target, Excel.XlReferenceStyle.xlR1C1, Excel.XlReferenceStyle.xlA1, Excel.XlReferenceType.xlAbsolute, home) is string conv)) return "#REF!";
                    target = conv.TrimStart('=');
                }
                if (!IndirectRewrite.IsReferenceText(target) || !EvalGuard.Allowed(target)) return "#REF!";
                if (!(ws.Evaluate(target) is Excel.Range r)) return "#REF!";
                return External(r, ws);
            }
            catch { return "#REF!"; }
        }

        /// <summary>For the developer check (Diagnostics.ExplorerCheck): the raw value a part is shown with.</summary>
        internal object EvaluateForCheck(Node ast, CellContext ctx) => Evaluate(ast, ctx);

        private void ApplyValue(ExplorerNode node, object result)
        {
            if (result == RandomPart) { node.Value = "(random)"; return; }
            if (result is Excel.Range r)
            {
                var t = TargetOf(r);
                node.Target = t;
                node.Location = t.Display(RootBook, RootSheet);
                node.Value = SafeRangeValue(r);
                return;
            }
            if (result is double d)
            {
                // A computed part has no format of its own: show dates as dates, and the part that gives the cell its
                // value in the cell's format.
                var ctx = node.Ctx;
                string fmt = Formats.ValueHints.FormatFor(node.Kind == NodeKind.Function ? node.Element : null, d, ctx?.NumberFormat, ctx?.CellValue);
                node.Value = ValueFormatter.Format(d, fmt);
                return;
            }
            node.Value = ValueFormatter.Format(result);
        }

        private static string SafeRangeValue(Excel.Range r)
        {
            try { return ValueFormatter.RangeText(r); } catch { return ""; }
        }

        // ======================= helpers =======================

        private Excel.Worksheet GetSheet(string book, string sheet)
        {
            if (book == null || sheet == null) return null;
            string key = book + "|" + sheet;
            if (_sheets.TryGetValue(key, out var ws)) return ws;
            try
            {
                var wb = TryBook(book);
                ws = wb?.Worksheets[sheet] as Excel.Worksheet;
            }
            catch { ws = null; }
            _sheets[key] = ws;
            return ws;
        }

        /// <summary>The worksheets from <paramref name="first"/> to <paramref name="last"/> in tab order (either way round).</summary>
        private List<Excel.Worksheet> SheetsInSpan(string book, string first, string last)
        {
            var all = new List<Excel.Worksheet>();
            var wb = TryBook(book);
            if (wb == null) return all;
            try { foreach (Excel.Worksheet ws in wb.Worksheets) all.Add(ws); } catch { return new List<Excel.Worksheet>(); }
            int a = all.FindIndex(w => string.Equals(w.Name, first, StringComparison.OrdinalIgnoreCase));
            int b = all.FindIndex(w => string.Equals(w.Name, last, StringComparison.OrdinalIgnoreCase));
            if (a < 0 || b < 0) return new List<Excel.Worksheet>();
            if (a > b) { var t = a; a = b; b = t; }
            return all.GetRange(a, Math.Min(b - a + 1, MaxRangeChildren));
        }

        private Excel.Workbook TryBook(string book)
        {
            if (string.IsNullOrEmpty(book)) return null;
            try { return _app.Workbooks[book]; } catch { return null; }
        }

        private string DisplayOf(Excel.Range r) => TargetOf(r).Display(RootBook, RootSheet);

        private static CellContext Clone(CellContext c, Dictionary<string, Node> locals) => new CellContext
        {
            Workbook = c.Workbook, Sheet = c.Sheet, Address = c.Address, Formula = c.Formula, Parse = c.Parse, Label = c.Label, Locals = locals,
        };

        private static string Strip(string name) =>
            name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ? name.Substring(6) : name;

        private static string Unquote(string s) =>
            s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"' ? s.Substring(1, s.Length - 2).Replace("\"\"", "\"") : s;

        private static ExplorerNode Leaf(ExplorerNode parent, NodeKind kind, string element, string info, string value) =>
            new ExplorerNode { Kind = kind, Element = element, Info = info, Value = value, Location = "", Parent = parent };
    }
}
