using System.Collections.Generic;
using Chexcel.Formula;

namespace Chexcel.Explorer
{
    public enum NodeKind { Cell, Function, Operator, Reference, Range, Name, Literal, Structured, Missing, Error, More, Local, DependentRun }

    public enum ExplorerMode { Precedents, Dependents }

    /// <summary>Where a node points in Excel.</summary>
    public sealed class NavTarget
    {
        public string Workbook { get; set; }   // Workbook.Name
        public string Sheet { get; set; }
        public string Address { get; set; }    // A1 address without $ (e.g. "B2" or "B2:D9")

        public string Display(string rootBook, string rootSheet)
        {
            if (Workbook != rootBook) return $"[{Workbook}]{Sheet}!{Address}";
            if (Sheet != rootSheet) return $"{Sheet}!{Address}";
            return Address;
        }

        public override string ToString() => $"[{Workbook}]{Sheet}!{Address}";
    }

    /// <summary>The cell whose formula a node belongs to (drives the formula box).</summary>
    public sealed class CellContext
    {
        public string Workbook { get; set; }
        public string Sheet { get; set; }
        public string Address { get; set; }
        public string Formula { get; set; }
        public ParseResult Parse { get; set; }
        /// <summary>LET variables in scope: name → value expression.</summary>
        public Dictionary<string, Node> Locals { get; set; }
        /// <summary>Label for formula box, e.g. "Workings!J14" or "Name: MonthsInYear".</summary>
        public string Label { get; set; }
        /// <summary>The cell's number format and value, used to show the formula's parts the way the cell reads.</summary>
        public string NumberFormat { get; set; }
        public double? CellValue { get; set; }
        /// <summary>The formula simplified for current inputs (computed on demand), and how many steps changed.</summary>
        public string Simplified { get; set; }
        public int SimplifiedChanges { get; set; }
    }

    /// <summary>
    /// One row of the explorer tree. Created and filled on Excel's thread only; the UI thread reads it
    /// after it is handed over (via the dispatcher), and never mutates it.
    /// </summary>
    public sealed class ExplorerNode
    {
        public string Element { get; internal set; }
        public string Info { get; internal set; }
        public string Value { get; internal set; }
        public string Location { get; internal set; }
        /// <summary>The cells row label from the sheet (text to its left), for references and cells.</summary>
        public string Label { get; internal set; }
        /// <summary>How this operand joins the one before it in its parent expression: × ÷ + − ^ &amp; = ≠ …; null for the first.</summary>
        public string Operator { get; internal set; }
        public NodeKind Kind { get; internal set; }
        /// <summary>Set on roots: which direction this tree explores.</summary>
        public ExplorerMode Mode { get; internal set; }
        public NavTarget Target { get; internal set; }
        public ExplorerNode Parent { get; internal set; }

        /// <summary>Formula this node is part of, and its character span in that formula.</summary>
        public CellContext Owner { get; internal set; }
        public int SpanStart { get; internal set; } = -1;
        public int SpanEnd { get; internal set; } = -1;

        /// <summary>An argument Excel is not using right now (e.g. the FALSE branch of an IF whose test is TRUE).</summary>
        public bool Inactive { get; internal set; }
        /// <summary>The branch Excel is using (shown bold).</summary>
        public bool ActiveBranch { get; internal set; }

        public bool HasChildren { get; internal set; }
        /// <summary>Null until loaded by the engine.</summary>
        public List<ExplorerNode> Children { get; internal set; }
        public bool ChildrenLoaded => Children != null;

        // Engine-only payload.
        internal Node Ast { get; set; }
        internal CellContext Ctx { get; set; }
        internal object Extra { get; set; }

        public int Depth
        {
            get
            {
                int d = 0;
                for (var p = Parent; p != null; p = p.Parent) d++;
                return d;
            }
        }

        public override string ToString() => $"{Element} | {Info} | {Value} | {Location}";
    }
}
