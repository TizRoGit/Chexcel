using System;
using System.Collections.Generic;

namespace Chexcel.Formula
{
    public sealed class ParseResult
    {
        public string Formula { get; internal set; }
        public List<Token> Tokens { get; internal set; }
        public Node Root { get; internal set; }
        public List<string> Errors { get; } = new List<string>();
        public bool Ok => Errors.Count == 0;
    }

    /// <summary>
    /// Pratt parser for Excel formulas. Precedence (high → low):
    /// ':' range, ' ' intersection, ',' union (inside parentheses only), unary -/+, %, ^, * /, + -, &amp;, comparisons.
    /// Never throws: problems are recorded in <see cref="ParseResult.Errors"/>.
    /// </summary>
    public sealed class Parser
    {
        private const int BpCompare = 10, BpConcat = 15, BpAdd = 20, BpMul = 30, BpPow = 40, BpPercent = 50,
                          BpUnary = 55, BpUnion = 70, BpIntersect = 80, BpRange = 90, BpAt = 85;

        private readonly string _f;
        private readonly List<Token> _t;
        private readonly ParseResult _result;
        private int _p;

        private Parser(string formula, List<Token> tokens, ParseResult result)
        {
            _f = formula;
            _t = tokens;
            _result = result;
        }

        public static ParseResult Parse(string formula) => Deep.Run(() => ParseCore(formula));

        private static ParseResult ParseCore(string formula)
        {
            formula = formula ?? "";
            var tokens = Tokenizer.Tokenize(formula);
            var result = new ParseResult { Formula = formula, Tokens = tokens };
            var p = new Parser(formula, tokens, result);
            p.SkipWs();
            if (p._p >= tokens.Count)
            {
                result.Root = new MissingNode { Start = formula.Length, End = formula.Length };
                return result;
            }
            result.Root = p.ParseExpr(0, false);
            p.SkipWs();
            if (p._p < tokens.Count)
                p.Error($"Unexpected '{tokens[p._p].Text}' at {tokens[p._p].Start}");
            foreach (var t in tokens)
                if (t.Type == TokenType.Unknown) p.Error($"Unrecognised '{t.Text}' at {t.Start}");
            return result;
        }

        // ---------------- token helpers ----------------

        private void SkipWs()
        {
            while (_p < _t.Count && _t[_p].Type == TokenType.Whitespace) _p++;
        }

        private Token PeekNonWs(out int index)
        {
            index = _p;
            while (index < _t.Count && _t[index].Type == TokenType.Whitespace) index++;
            return index < _t.Count ? _t[index] : null;
        }

        private void Error(string message) => _result.Errors.Add(message);

        private static bool StartsOperand(Token t) =>
            t != null && (t.Type == TokenType.Reference || t.Type == TokenType.Name || t.Type == TokenType.StructuredRef ||
                          t.Type == TokenType.Function || t.Type == TokenType.OpenParen ||
                          (t.Type == TokenType.Error && t.Prefix != null));

        // ---------------- expressions ----------------

        private Node ParseExpr(int rbp, bool allowUnion)
        { Deep.Check();
            var left = ParsePrefix(allowUnion);
            while (true)
            {
                var op = PeekInfix(allowUnion, out int opIndex, out int lbp);
                if (op == null || lbp <= rbp) break;

                if (op == " ")
                {
                    _p = opIndex; // whitespace token(s) consumed; next is the right operand
                }
                else
                {
                    _p = opIndex + 1;
                }

                if (op == "%")
                {
                    left = new PercentNode { Operand = left, Start = left.Start, End = _t[opIndex].End };
                    continue;
                }

                var right = ParseExpr(lbp, allowUnion);
                left = new BinaryNode { Op = op, Left = left, Right = right, Start = left.Start, End = right.End };
            }
            return left;
        }

        /// <summary>Looks at the next infix operator without consuming it.</summary>
        private string PeekInfix(bool allowUnion, out int index, out int lbp)
        {
            lbp = 0;
            index = _p;
            if (_p >= _t.Count) return null;

            // Whitespace between two operands is the intersection operator.
            if (_t[_p].Type == TokenType.Whitespace)
            {
                var next = PeekNonWs(out int ni);
                if (StartsOperand(next))
                {
                    index = ni;
                    lbp = BpIntersect;
                    return " ";
                }
            }

            var t = PeekNonWs(out index);
            if (t == null) return null;

            if (t.Type == TokenType.Comma)
            {
                if (!allowUnion) return null;
                lbp = BpUnion;
                return ",";
            }
            if (t.Type != TokenType.Operator) return null;

            switch (t.Text)
            {
                case ":": lbp = BpRange; break;
                case "%": lbp = BpPercent; break;
                case "^": lbp = BpPow; break;
                case "*": case "/": lbp = BpMul; break;
                case "+": case "-": lbp = BpAdd; break;
                case "&": lbp = BpConcat; break;
                case "=": case "<>": case "<": case ">": case "<=": case ">=": lbp = BpCompare; break;
                default: return null; // '@' is prefix only
            }
            return t.Text;
        }

        private Node ParsePrefix(bool allowUnion)
        { Deep.Check();
            SkipWs();
            if (_p >= _t.Count)
            {
                Error("Unexpected end of formula");
                return new BadNode { Start = _f.Length, End = _f.Length, Message = "missing operand" };
            }

            var t = _t[_p];
            switch (t.Type)
            {
                case TokenType.Operator when t.Text == "-" || t.Text == "+":
                {
                    _p++;
                    var operand = ParseExpr(BpUnary, allowUnion);
                    return new UnaryNode { Op = t.Text, Operand = operand, Start = t.Start, End = operand.End };
                }
                case TokenType.Operator when t.Text == "@":
                {
                    _p++;
                    var operand = ParseExpr(BpAt, allowUnion);
                    return new UnaryNode { Op = "@", Operand = operand, Start = t.Start, End = operand.End };
                }
                case TokenType.Number:
                    _p++;
                    return new LiteralNode { Kind = LiteralKind.Number, Text = t.Text, Start = t.Start, End = t.End };
                case TokenType.String:
                    _p++;
                    return new LiteralNode { Kind = LiteralKind.String, Text = t.Text, Start = t.Start, End = t.End };
                case TokenType.Bool:
                    _p++;
                    return new LiteralNode { Kind = LiteralKind.Bool, Text = t.Text.ToUpperInvariant(), Start = t.Start, End = t.End };
                case TokenType.Error:
                    _p++;
                    if (t.Prefix != null)
                        return new ErrorRefNode { Prefix = t.Prefix, Error = t.Body, Start = t.Start, End = t.End };
                    return new LiteralNode { Kind = LiteralKind.Error, Text = t.Text, Start = t.Start, End = t.End };
                case TokenType.Reference:
                    _p++;
                    return new RefNode { Prefix = t.Prefix, Area = t.Area, Spill = t.Spill, Body = t.Body, Start = t.Start, End = t.End };
                case TokenType.Name:
                    _p++;
                    return new NameNode { Prefix = t.Prefix, Name = t.Body, Start = t.Start, End = t.End };
                case TokenType.StructuredRef:
                {
                    _p++;
                    int lb = t.Text.IndexOf('[');
                    return new StructuredRefNode { Text = t.Text, Table = lb > 0 ? t.Text.Substring(0, lb) : null, Start = t.Start, End = t.End };
                }
                case TokenType.Function:
                    return ParseFunction();
                case TokenType.OpenParen:
                {
                    _p++;
                    var inner = ParseExpr(0, true);
                    SkipWs();
                    int end;
                    if (_p < _t.Count && _t[_p].Type == TokenType.CloseParen) { end = _t[_p].End; _p++; }
                    else { Error($"Missing ')' for '(' at {t.Start}"); end = inner.End; }
                    return new ParenNode { Inner = inner, Start = t.Start, End = end };
                }
                case TokenType.OpenBrace:
                    return ParseArray();
                default:
                    _p++;
                    Error($"Unexpected '{t.Text}' at {t.Start}");
                    return new BadNode { Start = t.Start, End = t.End, Message = "unexpected " + t.Text };
            }
        }

        private Node ParseFunction()
        { Deep.Check();
            var nameTok = _t[_p++];
            var fn = new FunctionNode { RawName = nameTok.Text, Name = NormaliseFunctionName(nameTok.Text), Start = nameTok.Start };

            if (_p >= _t.Count || _t[_p].Type != TokenType.OpenParen)
            {
                Error($"Expected '(' after {nameTok.Text}");
                fn.End = nameTok.End;
                return fn;
            }
            _p++; // (

            SkipWs();
            if (_p < _t.Count && _t[_p].Type == TokenType.CloseParen)
            {
                fn.End = _t[_p].End;
                _p++;
                return fn;
            }

            while (true)
            {
                var next = PeekNonWs(out int ni);
                if (next == null)
                {
                    Error($"Missing ')' for {nameTok.Text}");
                    fn.End = _f.Length;
                    return fn;
                }
                if (next.Type == TokenType.Comma || next.Type == TokenType.CloseParen)
                {
                    fn.Args.Add(new MissingNode { Start = next.Start, End = next.Start });
                }
                else
                {
                    fn.Args.Add(ParseExpr(0, false));
                }

                var sep = PeekNonWs(out int si);
                if (sep == null)
                {
                    Error($"Missing ')' for {nameTok.Text}");
                    fn.End = _f.Length;
                    _p = si;
                    return fn;
                }
                if (sep.Type == TokenType.Comma) { _p = si + 1; continue; }
                if (sep.Type == TokenType.CloseParen) { _p = si + 1; fn.End = sep.End; return fn; }

                Error($"Unexpected '{sep.Text}' in arguments of {nameTok.Text} at {sep.Start}");
                _p = si + 1;
            }
        }

        private Node ParseArray()
        { Deep.Check();
            var open = _t[_p++];
            var arr = new ArrayNode { Start = open.Start };
            var row = new List<Node>();
            arr.Rows.Add(row);
            while (true)
            {
                SkipWs();
                if (_p >= _t.Count) { Error("Missing '}'"); arr.End = _f.Length; return arr; }
                var t = _t[_p];
                if (t.Type == TokenType.CloseBrace) { _p++; arr.End = t.End; return arr; }
                if (t.Type == TokenType.Comma) { _p++; continue; }
                if (t.Type == TokenType.Semicolon) { _p++; row = new List<Node>(); arr.Rows.Add(row); continue; }
                row.Add(ParsePrefix(false));
            }
        }

        public static string NormaliseFunctionName(string raw)
        {
            var name = raw.ToUpperInvariant();
            foreach (var prefix in new[] { "_XLFN._XLWS.", "_XLFN.", "_XLWS.", "_XLUDF." })
                if (name.StartsWith(prefix, StringComparison.Ordinal))
                    return name.Substring(prefix.Length);
            return name;
        }
    }
}
