using System.Collections.Generic;

namespace Chexcel.Formula
{
    /// <summary>Base AST node. Start/End are character offsets into the full formula string (including '=').</summary>
    public abstract class Node
    {
        public int Start { get; internal set; }
        public int End { get; internal set; }
        public int Length => End - Start;

        public virtual IEnumerable<Node> Children { get { yield break; } }

        public string TextIn(string formula) => formula.Substring(Start, End - Start);

        /// <summary>Depth-first walk including this node.</summary>
        public IEnumerable<Node> Descendants()
        {
            var stack = new Stack<Node>();
            stack.Push(this);
            while (stack.Count > 0)
            {
                var n = stack.Pop();
                yield return n;
                var kids = new List<Node>(n.Children);
                for (int k = kids.Count - 1; k >= 0; k--) stack.Push(kids[k]);
            }
        }
    }

    public enum LiteralKind { Number, String, Bool, Error }

    public sealed class LiteralNode : Node
    {
        public LiteralKind Kind { get; internal set; }
        public string Text { get; internal set; }
    }

    public sealed class ArrayNode : Node
    {
        public List<List<Node>> Rows { get; } = new List<List<Node>>();
        public override IEnumerable<Node> Children { get { foreach (var r in Rows) foreach (var c in r) yield return c; } }
    }

    public sealed class RefNode : Node
    {
        public RefPrefix Prefix { get; internal set; }
        public A1Area Area { get; internal set; }
        public bool Spill { get; internal set; }
        /// <summary>Address text without prefix as written, e.g. "$E$11".</summary>
        public string Body { get; internal set; }
    }

    public sealed class NameNode : Node
    {
        public RefPrefix Prefix { get; internal set; }
        public string Name { get; internal set; }
    }

    public sealed class StructuredRefNode : Node
    {
        public string Text { get; internal set; }
        /// <summary>Table name, or null for [@Col] style references inside a table.</summary>
        public string Table { get; internal set; }
    }

    /// <summary>A reference-valued error such as Sheet1!#REF!.</summary>
    public sealed class ErrorRefNode : Node
    {
        public RefPrefix Prefix { get; internal set; }
        public string Error { get; internal set; }
    }

    public sealed class FunctionNode : Node
    {
        /// <summary>Name as written, e.g. "_xlfn.XLOOKUP".</summary>
        public string RawName { get; internal set; }
        /// <summary>Upper-case name without _xlfn./_xlws. prefixes, e.g. "XLOOKUP".</summary>
        public string Name { get; internal set; }
        public List<Node> Args { get; } = new List<Node>();
        public override IEnumerable<Node> Children => Args;
    }

    /// <summary>Empty argument, e.g. the middle of IF(A1,,B1).</summary>
    public sealed class MissingNode : Node { }

    public sealed class UnaryNode : Node
    {
        /// <summary>"-", "+" or "@" (implicit intersection).</summary>
        public string Op { get; internal set; }
        public Node Operand { get; internal set; }
        public override IEnumerable<Node> Children { get { yield return Operand; } }
    }

    public sealed class PercentNode : Node
    {
        public Node Operand { get; internal set; }
        public override IEnumerable<Node> Children { get { yield return Operand; } }
    }

    public sealed class BinaryNode : Node
    {
        /// <summary>+ - * / ^ &amp; = &lt;&gt; &lt; &gt; &lt;= &gt;= : (range) " " (intersection) "," (union)</summary>
        public string Op { get; internal set; }
        public Node Left { get; internal set; }
        public Node Right { get; internal set; }
        public override IEnumerable<Node> Children { get { yield return Left; yield return Right; } }
    }

    public sealed class ParenNode : Node
    {
        public Node Inner { get; internal set; }
        public override IEnumerable<Node> Children { get { yield return Inner; } }
    }

    /// <summary>Unparseable fragment. The parser never throws; it records errors and inserts these.</summary>
    public sealed class BadNode : Node
    {
        public string Message { get; internal set; }
    }
}
