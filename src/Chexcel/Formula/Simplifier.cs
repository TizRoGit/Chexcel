using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace Chexcel.Formula
{
    /// <summary>
    /// Rewrites a formula for its current inputs so it is easier to read:
    /// branches Excel is not using are removed (IF, IFS, IFERROR, IFNA, CHOOSE), constant arithmetic is folded,
    /// calls whose arguments are all constants are replaced by their value, and identity steps (×1, ÷1, +0, −0, ^1)
    /// are dropped. Everything not simplified keeps its original text and spacing.
    /// The result is for reading only: branch choices depend on today's values.
    /// </summary>
    /// <summary>What <see cref="Simplifier"/> rewrites.</summary>
    public sealed class SimplifyOptions
    {
        /// <summary>Remove IF / IFS / IFERROR / IFNA / CHOOSE branches Excel is not using.</summary>
        public bool Prune { get; set; } = true;
        /// <summary>Fold constant arithmetic and all-constant calls; drop ×1, +0 and similar.</summary>
        public bool Fold { get; set; } = true;
        /// <summary>Replace INDEX, OFFSET, INDIRECT, VLOOKUP, HLOOKUP and XLOOKUP by the cell they return.</summary>
        public bool ResolveLookups { get; set; }
        /// <summary>Replace single-cell references (and lookups/names that give one value) by their current value.</summary>
        public bool Values { get; set; }
        /// <summary>Replace defined names by the cells they refer to.</summary>
        public bool NamesToReferences { get; set; }
        /// <summary>
        /// Write computed numbers rounded for reading (see <see cref="Chexcel.Formats.ValueHints.Readable"/>). For
        /// previews only: a formula written back must keep full precision.
        /// </summary>
        public bool ReadableNumbers { get; set; }

        public SimplifyOptions Copy() => (SimplifyOptions)MemberwiseClone();

        public static SimplifyOptions PruneOnly => new SimplifyOptions { Prune = true, Fold = false };
    }

    public static class Simplifier
    {
        /// <summary>Functions whose arguments must stay references (a value there changes the meaning or fails).</summary>
        private static readonly HashSet<string> ReferenceArgs = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "OFFSET", "ROW", "ROWS",
            "COLUMN", "COLUMNS", "CELL", "ISREF", "ISFORMULA", "FORMULATEXT", "SHEET", "SHEETS", "AREAS", "SUBTOTAL",
            "AGGREGATE", "INDIRECT", "ISBLANK", "COUNTBLANK", "HYPERLINK", "GETPIVOTDATA",
        };

        /// <summary>Whether argument <paramref name="i"/> of <paramref name="fn"/> must stay a reference.</summary>
        private static bool KeepsReference(string fn, int i)
        {
            if (!ReferenceArgs.Contains(fn)) return false;
            switch (fn.ToUpperInvariant())
            {
                case "SUMIF": case "AVERAGEIF": return i == 0 || i == 2;           // range, criteria, [sum range]
                case "COUNTIF": return i == 0;
                case "COUNTIFS": return i % 2 == 0;                                 // range, criteria, …
                case "SUMIFS": case "AVERAGEIFS": case "MAXIFS": case "MINIFS": return i == 0 || i % 2 == 1;
                case "OFFSET": return i == 0;
                case "SUBTOTAL": return i >= 1;
                case "AGGREGATE": return i >= 2;
                case "HYPERLINK": case "GETPIVOTDATA": return false;
                default: return true;
            }
        }

        private static readonly HashSet<string> Lookups = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "INDEX", "OFFSET", "INDIRECT", "VLOOKUP", "HLOOKUP", "XLOOKUP",
        };

        /// <summary>A computed constant (double, bool, string or error text such as "#N/A").</summary>
        private sealed class Folded
        {
            public object Value;
            public Folded(object v) { Value = v; }
        }

        private sealed class Result
        {
            public string Text;
            public Folded Const; // non-null when the node is a known constant
            public bool Changed;
        }

        private static readonly HashSet<string> Volatile = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "RAND", "RANDBETWEEN", "RANDARRAY", "NOW", "TODAY", "OFFSET", "INDIRECT", "ROW", "COLUMN", "ROWS", "COLUMNS",
            "CELL", "INFO", "LET", "LAMBDA", "SEQUENCE", "ISREF", "ISFORMULA", "FORMULATEXT", "SHEET", "SHEETS", "AREAS",
        };

        /// <param name="formula">The formula (with '=').</param>
        /// <param name="evaluate">
        /// Current value of a sub-expression: double, bool, string, an error string ("#DIV/0!"), or null if unknown.
        /// Used to decide branches and to fold all-constant calls.
        /// </param>
        public static string Simplify(string formula, Func<Node, object> evaluate, out int changes) =>
            Simplify(formula, new SimplifyOptions(), evaluate, null, out changes);

        /// <param name="reference">
        /// The cell a lookup function or defined name points at, as reference text for this formula (e.g. "Inputs!C7"),
        /// or null when it is not a single known range. Used by ResolveLookups and NamesToReferences.
        /// </param>
        public static string Simplify(string formula, SimplifyOptions options, Func<Node, object> evaluate, Func<Node, string> reference, out int changes)
        {
            var parse = Parser.Parse(formula);
            changes = 0;
            if (!parse.Ok) return formula;
            var s = new State
            {
                Formula = formula, Options = options ?? new SimplifyOptions(),
                Evaluate = evaluate ?? (_ => null), Reference = reference ?? (_ => null),
            };
            var r = s.Simp(parse.Root);
            changes = s.Changes;
            return "=" + r.Text.Trim();
        }

        private sealed class State
        {
            public string Formula;
            public SimplifyOptions Options;
            public Func<Node, object> Evaluate;
            public Func<Node, string> Reference;
            public int Changes;
            /// <summary>Above zero while inside arguments that must stay references.</summary>
            private int _keepRefs;

            private bool ValuesHere => Options.Values && _keepRefs == 0;

            /// <summary>The node's current single value as a constant, or null (unknown, a range, an array).</summary>
            private Result AsValue(Node n)
            {
                var v = Value(n);
                if (v == null || v is object[,]) return null;
                return Replace(ConstResult(v, true));
            }

            private string Original(Node n) => Formula.Substring(n.Start, n.End - n.Start);

            private Result Keep(Node n, IEnumerable<(Node Child, Result R)> children)
            {
                // Original text with each simplified child's span replaced.
                var list = children.Where(c => c.Child != null && c.R != null).OrderBy(c => c.Child.Start).ToList();
                bool changed = list.Any(c => c.R.Changed);
                if (!changed) return new Result { Text = Original(n) };
                var sb = new StringBuilder();
                int pos = n.Start;
                foreach (var (child, r) in list)
                {
                    if (child.Start < pos) continue;
                    sb.Append(Formula, pos, child.Start - pos);
                    sb.Append(r.Text);
                    pos = child.End;
                }
                sb.Append(Formula, pos, n.End - pos);
                return new Result { Text = sb.ToString(), Changed = true };
            }

            private Result Replace(Result r)
            {
                Changes++;
                r.Changed = true;
                return r;
            }

            private Result ConstResult(object v, bool changed) =>
                new Result { Text = Literal(v, Options.ReadableNumbers), Const = new Folded(v), Changed = changed };

            public Result Simp(Node n)
            { Deep.Check();
                switch (n)
                {
                    case LiteralNode lit:
                    {
                        object v = null;
                        switch (lit.Kind)
                        {
                            case LiteralKind.Number:
                                if (double.TryParse(lit.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var d)) v = d;
                                break;
                            case LiteralKind.Bool: v = lit.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase); break;
                            case LiteralKind.String: v = Unquote(lit.Text); break;
                            case LiteralKind.Error: v = lit.Text; break;
                        }
                        return new Result { Text = lit.Text, Const = v == null ? null : new Folded(v) };
                    }

                    case RefNode _ when ValuesHere:
                        return AsValue(n) ?? new Result { Text = Original(n) };

                    case NameNode nm:
                    {
                        if (ValuesHere && AsValue(n) is Result value) return value;
                        if (Options.NamesToReferences && Reference(n) is string target) return Replace(new Result { Text = target });
                        return new Result { Text = Original(n) };
                    }

                    case ParenNode p:
                    {
                        var inner = Simp(p.Inner);
                        if (Options.Fold && inner.Const != null) return Replace(ConstResult(inner.Const.Value, true));
                        // Parentheses around a single operand are noise once the inside was simplified.
                        if (inner.Changed && IsAtomic(inner.Text)) return Replace(new Result { Text = inner.Text });
                        return Keep(p, new[] { ((Node)p.Inner, inner) });
                    }

                    case UnaryNode u when u.Op == "-" || u.Op == "+":
                    {
                        var o = Simp(u.Operand);
                        if (Options.Fold && o.Const != null)
                        {
                            if (o.Const.Value is string err && IsError(err)) return Replace(ConstResult(err, true));
                            if (u.Op == "+" && o.Const.Value is bool) return Replace(ConstResult(o.Const.Value, true));
                            // Unary minus turns TRUE/FALSE into -1/0, so --TRUE is 1. Unary plus leaves a logical as it is.
                            if (o.Const.Value is double || (u.Op == "-" && o.Const.Value is bool))
                            {
                                double d = Num(o.Const.Value).Value;
                                return Replace(ConstResult(u.Op == "-" ? -d : d, true));
                            }
                        }
                        // --x of a non-constant keeps its meaning (TRUE/FALSE → 1/0), so leave it.
                        return Keep(u, new[] { (u.Operand, o) });
                    }

                    case PercentNode pc:
                    {
                        var o = Simp(pc.Operand);
                        if (Options.Fold && o.Const?.Value is double d) return Replace(ConstResult(d / 100, true));
                        return Keep(pc, new[] { (pc.Operand, o) });
                    }

                    case BinaryNode b:
                        return Binary(b);

                    case FunctionNode fn:
                        return Function(fn);

                    default:
                    {
                        var kids = n.Children.Select(c => (c, Simp(c))).ToList();
                        return Keep(n, kids);
                    }
                }
            }

            private Result Binary(BinaryNode b)
            { Deep.Check();
                bool rangeOp = b.Op == ":" || b.Op == " " || b.Op == ",";
                if (rangeOp) _keepRefs++;
                Result l, r;
                try { l = Simp(b.Left); r = Simp(b.Right); }
                finally { if (rangeOp) _keepRefs--; }
                if (rangeOp)
                {
                    // A whole range that gives one value (A1:A1, or an intersection) can still become that value.
                    if (ValuesHere && AsValue(b) is Result one) return one;
                    return Keep(b, new[] { (b.Left, l), (b.Right, r) });
                }
                if (!Options.Fold) return Keep(b, new[] { (b.Left, l), (b.Right, r) });

                if (l.Const != null && r.Const != null)
                {
                    var v = Fold(b.Op, l.Const.Value, r.Const.Value);
                    if (v != null) return Replace(ConstResult(v, true));
                }

                // Identities that cannot change the value: x*1, 1*x, x/1, x+0, 0+x, x-0, x^1.
                bool LeftIs(double k) => l.Const?.Value is double d && d == k;
                bool RightIs(double k) => r.Const?.Value is double d && d == k;
                switch (b.Op)
                {
                    case "*" when RightIs(1): return Replace(new Result { Text = l.Text.Trim() });
                    case "*" when LeftIs(1): return Replace(new Result { Text = r.Text.Trim() });
                    case "/" when RightIs(1): return Replace(new Result { Text = l.Text.Trim() });
                    case "+" when RightIs(0): return Replace(new Result { Text = l.Text.Trim() });
                    case "+" when LeftIs(0): return Replace(new Result { Text = r.Text.Trim() });
                    case "-" when RightIs(0): return Replace(new Result { Text = l.Text.Trim() });
                    case "^" when RightIs(1): return Replace(new Result { Text = l.Text.Trim() });
                }
                return Keep(b, new[] { (b.Left, l), (b.Right, r) });
            }

            private Result Function(FunctionNode fn)
            { Deep.Check();
                int n = fn.Args.Count;
                if (Lookups.Contains(fn.Name) && (Options.ResolveLookups || ValuesHere))
                {
                    if (ValuesHere && AsValue(fn) is Result value) return value;
                    if (Options.ResolveLookups && Reference(fn) is string target) return Replace(new Result { Text = target });
                }
                if (!Options.Prune) goto keep;
                switch (fn.Name)
                {
                    case "IF" when n >= 2:
                    {
                        var test = Truth(fn.Args[0]);
                        if (test == null) break;
                        if (test.Value) return Replace(Branch(fn.Args[1], 0d));
                        return Replace(n >= 3 ? Branch(fn.Args[2], 0d) : ConstResult(false, true));
                    }
                    case "IFERROR" when n == 2:
                    case "IFNA" when n == 2:
                    {
                        var v = Value(fn.Args[0]);
                        if (v == null) break;
                        bool err = v is string s && IsError(s) && (fn.Name == "IFERROR" || s == "#N/A");
                        return Replace(err ? Branch(fn.Args[1], 0d) : Simp(fn.Args[0]));
                    }
                    case "CHOOSE" when n >= 2:
                    {
                        if (!(Value(fn.Args[0]) is double idx)) break;
                        int i = (int)idx;
                        if (i < 1 || i >= n) break;
                        return Replace(Branch(fn.Args[i], 0d));
                    }
                    case "IFS" when n >= 2:
                    {
                        for (int i = 0; i + 1 < n; i += 2)
                        {
                            var t = Truth(fn.Args[i]);
                            if (t == null) goto keep;
                            if (t.Value) return Replace(Branch(fn.Args[i + 1], 0d));
                        }
                        break;
                    }
                }

                keep:
                var args = new List<(Node a, Result)>();
                for (int i = 0; i < n; i++)
                {
                    bool keepRefs = KeepsReference(fn.Name, i);
                    if (keepRefs) _keepRefs++;
                    try { args.Add((fn.Args[i], Simp(fn.Args[i]))); }
                    finally { if (keepRefs) _keepRefs--; }
                }
                bool allConst = args.All(a => a.Item2.Const != null || a.a is MissingNode);
                if (Options.Fold && allConst && n > 0 && !Volatile.Contains(fn.Name))
                {
                    var v = Value(fn);
                    if (v != null && !(v is object[,])) return Replace(ConstResult(v, true));
                }
                return Keep(fn, args.Select(a => ((Node)a.a, a.Item2)));
            }

            /// <summary>Simplified text of a chosen branch; an omitted branch is 0 in Excel.</summary>
            private Result Branch(Node arg, object missingValue)
            {
                if (arg is MissingNode) return ConstResult(missingValue, true);
                var r = Simp(arg);
                return new Result { Text = r.Text.Trim(), Const = r.Const, Changed = true };
            }

            private object Value(Node n)
            {
                try { return Evaluate(n); } catch { return null; }
            }

            private bool? Truth(Node n)
            {
                var v = Value(n);
                if (v == null) v = Simp(n).Const?.Value;
                switch (v)
                {
                    case bool b: return b;
                    case double d: return d != 0;
                    default: return null; // unknown, text or error: leave the IF in place
                }
            }
        }

        // ---------------- folding ----------------

        private static object Fold(string op, object a, object b)
        {
            if (a is string sa && IsError(sa)) return sa;
            if (b is string sb && IsError(sb)) return sb;
            if (op == "&") return Text(a) + Text(b);
            if (op == "=" || op == "<>" || op == "<" || op == ">" || op == "<=" || op == ">=")
            {
                int c = Compare(a, b);
                switch (op)
                {
                    case "=": return c == 0;
                    case "<>": return c != 0;
                    case "<": return c < 0;
                    case ">": return c > 0;
                    case "<=": return c <= 0;
                    default: return c >= 0;
                }
            }
            if (!(Num(a) is double x) || !(Num(b) is double y)) return null;
            switch (op)
            {
                case "+": return x + y;
                case "-": return x - y;
                case "*": return x * y;
                case "/": return y == 0 ? (object)"#DIV/0!" : x / y;
                case "^": return Math.Pow(x, y);
                default: return null;
            }
        }

        private static double? Num(object v)
        {
            switch (v)
            {
                case double d: return d;
                case bool b: return b ? 1 : 0;
                default: return null;
            }
        }

        private static int Compare(object a, object b)
        {
            if (a is double x && b is double y) return x.CompareTo(y);
            if (a is string s && b is string t) return string.Compare(s, t, StringComparison.OrdinalIgnoreCase);
            if (a is bool p && b is bool q) return p.CompareTo(q);
            // Excel order: numbers < text < logicals.
            int Rank(object v) => v is double ? 0 : v is string ? 1 : 2;
            return Rank(a).CompareTo(Rank(b));
        }

        private static string Text(object v)
        {
            switch (v)
            {
                case double d: return d.ToString("R", CultureInfo.InvariantCulture);
                case bool b: return b ? "TRUE" : "FALSE";
                default: return v?.ToString() ?? "";
            }
        }

        private static bool IsError(string s) => s.Length > 1 && s[0] == '#' && (s.EndsWith("!") || s.EndsWith("?") || s == "#N/A" || s == "#GETTING_DATA");

        private static string Literal(object v, bool readable = false)
        {
            switch (v)
            {
                case double d:
                    // 15 significant digits, as Excel shows: 0.1+0.2 reads 0.3, not 0.30000000000000004.
                    if (d == 0) d = 0; // no "-0"
                    var t = readable ? Chexcel.Formats.ValueHints.Readable(d) : d.ToString("G15", CultureInfo.InvariantCulture);
                    return d < 0 ? "(" + t + ")" : t;
                case bool b: return b ? "TRUE" : "FALSE";
                case string s when IsError(s): return s;
                case string s: return "\"" + s.Replace("\"", "\"\"") + "\"";
                default: return v?.ToString() ?? "";
            }
        }

        private static bool IsAtomic(string text)
        {
            var p = Parser.Parse("=" + text.Trim());
            return p.Ok && (p.Root is RefNode || p.Root is NameNode || p.Root is LiteralNode || p.Root is FunctionNode || p.Root is ParenNode);
        }

        private static string Unquote(string s) =>
            s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"' ? s.Substring(1, s.Length - 2).Replace("\"\"", "\"") : s;
    }
}
