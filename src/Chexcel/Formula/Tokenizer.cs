using System;
using System.Collections.Generic;

namespace Chexcel.Formula
{
    /// <summary>
    /// Lossless tokenizer for Excel A1-style formulas (as returned by Range.Formula2).
    /// Concatenating all token texts reproduces the formula after the leading '='.
    /// </summary>
    public static class Tokenizer
    {
        private static readonly string[] ErrorLiterals =
        {
            "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
            "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!", "#PYTHON!",
        };

        public static List<Token> Tokenize(string formula)
        {
            var tokens = new List<Token>();
            if (string.IsNullOrEmpty(formula)) return tokens;
            int n = formula.Length;
            int i = formula[0] == '=' ? 1 : 0;

            while (i < n)
            {
                char c = formula[i];
                int start = i;

                if (char.IsWhiteSpace(c))
                {
                    while (i < n && char.IsWhiteSpace(formula[i])) i++;
                    tokens.Add(new Token(TokenType.Whitespace, formula, start, i - start));
                    continue;
                }

                if (c == '"')
                {
                    i++;
                    while (i < n)
                    {
                        if (formula[i] == '"')
                        {
                            if (i + 1 < n && formula[i + 1] == '"') { i += 2; continue; }
                            i++;
                            break;
                        }
                        i++;
                    }
                    tokens.Add(new Token(TokenType.String, formula, start, i - start));
                    continue;
                }

                if (c == '#')
                {
                    var err = MatchError(formula, i);
                    if (err != null)
                    {
                        tokens.Add(new Token(TokenType.Error, formula, start, err.Length));
                        i += err.Length;
                        continue;
                    }
                }

                switch (c)
                {
                    case '(': tokens.Add(new Token(TokenType.OpenParen, formula, i++, 1)); continue;
                    case ')': tokens.Add(new Token(TokenType.CloseParen, formula, i++, 1)); continue;
                    case '{': tokens.Add(new Token(TokenType.OpenBrace, formula, i++, 1)); continue;
                    case '}': tokens.Add(new Token(TokenType.CloseBrace, formula, i++, 1)); continue;
                    case ',': tokens.Add(new Token(TokenType.Comma, formula, i++, 1)); continue;
                    case ';': tokens.Add(new Token(TokenType.Semicolon, formula, i++, 1)); continue;
                }

                if (c == '<' || c == '>')
                {
                    int len = i + 1 < n && (formula[i + 1] == '=' || (c == '<' && formula[i + 1] == '>')) ? 2 : 1;
                    tokens.Add(new Token(TokenType.Operator, formula, i, len));
                    i += len;
                    continue;
                }

                if ("+-*/^&=%:@".IndexOf(c) >= 0)
                {
                    tokens.Add(new Token(TokenType.Operator, formula, i++, 1));
                    continue;
                }

                var operand = ReadOperand(formula, i);
                if (operand != null)
                {
                    tokens.Add(operand);
                    i = operand.End;
                    continue;
                }

                tokens.Add(new Token(TokenType.Unknown, formula, i++, 1));
            }
            return tokens;
        }

        private static string MatchError(string s, int i)
        {
            foreach (var e in ErrorLiterals)
                if (string.Compare(s, i, e, 0, e.Length, StringComparison.OrdinalIgnoreCase) == 0)
                    return e;
            return null;
        }

        /// <summary>Reads a reference, name, function name, structured ref, number or boolean at i.</summary>
        private static Token ReadOperand(string s, int i)
        {
            int n = s.Length;
            var prefix = ReadPrefix(s, i, out int j);

            if (prefix != null)
            {
                if (j < n && s[j] == '#')
                {
                    var err = MatchError(s, j);
                    if (err != null)
                        return Make(TokenType.Error, s, i, j + err.Length - i, prefix, j);
                }
                int ae = A1Scanner.ScanArea(s, j, out var area);
                if (ae > 0)
                {
                    bool spill = area.Kind == AreaKind.Cell && ae < n && s[ae] == '#' && MatchError(s, ae) == null;
                    var t = Make(TokenType.Reference, s, i, (spill ? ae + 1 : ae) - i, prefix, j);
                    t.Area = area;
                    t.Spill = spill;
                    return t;
                }
                if (j < n && A1Scanner.IsWordStart(s[j]))
                {
                    int we = ReadWord(s, j);
                    return Make(TokenType.Name, s, i, we - i, prefix, j);
                }
                // Prefix without a recognisable body.
                return Make(TokenType.Unknown, s, i, j - i, prefix, j);
            }

            char c = s[i];

            // References without a prefix (cells, col/row ranges).
            if (c == '$' || char.IsLetter(c) || char.IsDigit(c))
            {
                int ae = A1Scanner.ScanArea(s, i, out var area);
                if (ae > 0)
                {
                    bool spill = area.Kind == AreaKind.Cell && ae < n && s[ae] == '#' && MatchError(s, ae) == null;
                    var t = new Token(TokenType.Reference, s, i, (spill ? ae + 1 : ae) - i) { Area = area, Spill = spill };
                    return t;
                }
            }

            // Numbers.
            if (char.IsDigit(c) || (c == '.' && i + 1 < n && char.IsDigit(s[i + 1])))
            {
                int e = i;
                while (e < n && char.IsDigit(s[e])) e++;
                if (e < n && s[e] == '.') { e++; while (e < n && char.IsDigit(s[e])) e++; }
                if (e < n && (s[e] == 'E' || s[e] == 'e'))
                {
                    int k = e + 1;
                    if (k < n && (s[k] == '+' || s[k] == '-')) k++;
                    if (k < n && char.IsDigit(s[k]))
                    {
                        while (k < n && char.IsDigit(s[k])) k++;
                        e = k;
                    }
                }
                return new Token(TokenType.Number, s, i, e - i);
            }

            // Structured reference without table name: [@Col], [Col], [[#This Row],[Col]].
            if (c == '[')
            {
                int e = MatchBrackets(s, i);
                if (e > 0) return new Token(TokenType.StructuredRef, s, i, e - i);
                return null;
            }

            if (A1Scanner.IsWordStart(c))
            {
                int we = ReadWord(s, i);
                if (we < n && s[we] == '(')
                    return new Token(TokenType.Function, s, i, we - i);
                if (we < n && s[we] == '[')
                {
                    int e = MatchBrackets(s, we);
                    if (e > 0) return new Token(TokenType.StructuredRef, s, i, e - i);
                }
                var word = s.Substring(i, we - i);
                if (word.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || word.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                    return new Token(TokenType.Bool, s, i, we - i);
                return new Token(TokenType.Name, s, i, we - i);
            }

            return null;
        }

        private static Token Make(TokenType type, string s, int start, int length, RefPrefix prefix, int bodyStart)
        {
            var t = new Token(type, s, start, length) { Prefix = prefix };
            t.Body = s.Substring(bodyStart, start + length - bodyStart);
            return t;
        }

        private static int ReadWord(string s, int i)
        {
            int e = i;
            while (e < s.Length && A1Scanner.IsWordChar(s[e])) e++;
            return e;
        }

        /// <summary>Index after the bracket that closes the one at i, or -1.</summary>
        private static int MatchBrackets(string s, int i)
        {
            int depth = 0;
            for (int k = i; k < s.Length; k++)
            {
                char c = s[k];
                if (c == '\'' && k + 1 < s.Length) { k++; continue; } // ' escapes the next char inside structured refs
                if (c == '[') depth++;
                else if (c == ']')
                {
                    depth--;
                    if (depth == 0) return k + 1;
                }
            }
            return -1;
        }

        /// <summary>
        /// Reads a sheet/workbook qualifier ending in '!' at position i. Forms:
        /// 'Sheet name'!  Sheet1!  Sheet1:Sheet3!  [Book.xlsx]Sheet1!  [1]Sheet1!  '[Book.xlsx]Sheet 1'!
        /// 'C:\dir\[Book.xlsx]Sheet1'!  Book.xlsx!  (workbook-level name)
        /// </summary>
        private static RefPrefix ReadPrefix(string s, int i, out int bodyStart)
        {
            bodyStart = i;
            int n = s.Length;
            if (i >= n) return null;
            char c = s[i];

            if (c == '\'')
            {
                var sb = new System.Text.StringBuilder();
                int k = i + 1;
                while (k < n)
                {
                    if (s[k] == '\'')
                    {
                        if (k + 1 < n && s[k + 1] == '\'') { sb.Append('\''); k += 2; continue; }
                        break;
                    }
                    sb.Append(s[k]);
                    k++;
                }
                if (k + 1 < n && s[k] == '\'' && s[k + 1] == '!')
                {
                    bodyStart = k + 2;
                    var p = SplitQualifier(sb.ToString());
                    p.Raw = s.Substring(i, bodyStart - i);
                    return p;
                }
                return null;
            }

            if (c == '[')
            {
                int close = s.IndexOf(']', i + 1);
                if (close < 0) return null;
                int k = close + 1;
                int ws = k;
                while (k < n && A1Scanner.IsWordChar(s[k])) k++;
                if (k < n && s[k] == ':' ) // [Book]Sheet1:Sheet3!
                {
                    int k2 = k + 1;
                    while (k2 < n && A1Scanner.IsWordChar(s[k2])) k2++;
                    if (k2 < n && s[k2] == '!' && k2 > k + 1) k = k2;
                }
                if (k < n && s[k] == '!' && k > ws - 0)
                {
                    bodyStart = k + 1;
                    var p = SplitQualifier(s.Substring(i, k - i));
                    p.Raw = s.Substring(i, bodyStart - i);
                    return p;
                }
                return null;
            }

            if (A1Scanner.IsWordStart(c))
            {
                int k = ReadWord(s, i);
                if (k < n && s[k] == '!')
                {
                    bodyStart = k + 1;
                    return new RefPrefix { Sheet = s.Substring(i, k - i), Raw = s.Substring(i, bodyStart - i) };
                }
                if (k < n && s[k] == ':' && k + 1 < n && A1Scanner.IsWordStart(s[k + 1]))
                {
                    int k2 = ReadWord(s, k + 1);
                    if (k2 < n && s[k2] == '!')
                    {
                        bodyStart = k2 + 1;
                        return new RefPrefix
                        {
                            Sheet = s.Substring(i, k - i),
                            SheetLast = s.Substring(k + 1, k2 - k - 1),
                            Raw = s.Substring(i, bodyStart - i),
                        };
                    }
                }
            }
            return null;
        }

        /// <summary>Splits "C:\dir\[Book.xlsx]Sheet1:Sheet3" into workbook / sheet / last sheet.</summary>
        private static RefPrefix SplitQualifier(string q)
        {
            var p = new RefPrefix();
            int lb = q.IndexOf('[');
            int rb = lb >= 0 ? q.IndexOf(']', lb) : -1;
            string sheets = q;
            if (lb >= 0 && rb > lb)
            {
                p.Workbook = q.Substring(0, lb) + q.Substring(lb + 1, rb - lb - 1);
                sheets = q.Substring(rb + 1);
            }
            int colon = sheets.IndexOf(':');
            // A drive letter colon (C:\...) only appears in the workbook part, so a colon here is 3-D.
            if (colon > 0)
            {
                p.Sheet = sheets.Substring(0, colon);
                p.SheetLast = sheets.Substring(colon + 1);
            }
            else
            {
                p.Sheet = sheets.Length > 0 ? sheets : null;
            }
            return p;
        }
    }
}
