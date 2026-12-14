using System;
using System.Linq;
using System.Text;

namespace Chexcel.Formula
{
    /// <summary>
    /// Excel's Worksheet.Evaluate cannot work out INDIRECT (it always gives #REF!). To show the value of a formula
    /// part that uses INDIRECT, each INDIRECT(…) call is replaced by the reference it points to now, innermost first,
    /// and the rewritten text is evaluated instead.
    /// </summary>
    public static class IndirectRewrite
    {
        public static bool Uses(Node node) =>
            node.Descendants().Any(d => d is FunctionNode f && f.Name == "INDIRECT");

        /// <summary>
        /// The text of <paramref name="node"/> with every INDIRECT call replaced by
        /// <paramref name="resolve"/>(ref_text argument, a1 argument or null), both already rewritten.
        /// </summary>
        public static string Rewrite(Node node, string formula, Func<string, string, string> resolve) =>
            Substitute(node, formula, (n, go) =>
            {
                if (!(n is FunctionNode f && f.Name == "INDIRECT")) return null;
                string refText = f.Args.Count > 0 ? go(f.Args[0]) : "";
                string a1 = f.Args.Count > 1 && !(f.Args[1] is MissingNode) ? go(f.Args[1]) : null;
                return resolve(refText, a1) ?? "#REF!";
            });

        /// <summary>
        /// The text of <paramref name="node"/> rebuilt from its parts, where <paramref name="sub"/>(part, rewrite) may
        /// give replacement text for a part (null keeps it, with its own parts rewritten). The rewrite function it is
        /// given rewrites a sub-part the same way, so replacements can work inside out.
        /// </summary>
        public static string Substitute(Node node, string formula, Func<Node, Func<Node, string>, string> sub)
        {
            string Go(Node n)
            {
                Deep.Check();
                var replaced = sub(n, Go);
                if (replaced != null) return replaced;
                var kids = n.Children.OrderBy(c => c.Start).ToList();
                if (kids.Count == 0) return n.TextIn(formula);
                var sb = new StringBuilder();
                int pos = n.Start;
                foreach (var c in kids)
                {
                    if (c.Start < pos) continue;
                    sb.Append(formula, pos, c.Start - pos);
                    sb.Append(Go(c));
                    pos = c.End;
                }
                sb.Append(formula, pos, n.End - pos);
                return sb.ToString();
            }
            return Go(node);
        }

        /// <summary>True when the part has an @ (implicit intersection) in it.</summary>
        public static bool UsesImplicit(Node node) =>
            node.Descendants().Any(d => d is UnaryNode u && u.Op == "@");

        /// <summary>
        /// True when text (the value INDIRECT received) is just a reference or a name, e.g. "Data!A3", "'My Sheet'!B2:C4"
        /// or "Rate". Anything else, such as a formula, is never evaluated.
        /// </summary>
        public static bool IsReferenceText(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || text.IndexOf('(') >= 0 || text.IndexOf('"') >= 0) return false;
            var parse = Parser.Parse("=" + text.Trim());
            if (parse.Errors.Count > 0) return false;
            return IsRef(parse.Root);
        }

        private static bool IsRef(Node n)
        {
            switch (n)
            {
                case RefNode _:
                case NameNode _:
                    return true;
                case BinaryNode b when b.Op == ":":
                    return IsRef(b.Left) && IsRef(b.Right);
                default:
                    return false;
            }
        }
    }
}
