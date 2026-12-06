using System;
using System.Linq;
using System.Text;

namespace Chexcel.Formula
{
    /// <summary>Formula text side of Unapply names (no Excel calls, so it can be tested).</summary>
    public static class NameRewrite
    {
        /// <summary>A range name: the sheet it points at and the address as written in its definition ($ kept).</summary>
        public sealed class Target
        {
            public string Sheet;
            public string Address;
        }

        /// <summary>"=Inputs!$C$5" or "='My sheet'!$C$5:$C$9" → (sheet, address). Null for anything else.</summary>
        public static Target ParseTarget(string refersTo)
        {
            if (string.IsNullOrEmpty(refersTo) || !refersTo.StartsWith("=", StringComparison.Ordinal)) return null;
            // Exactly one sheet-qualified reference in this workbook (the tokenizer may or may not return the "=").
            var tokens = Tokenizer.Tokenize(refersTo).Where(t => t.Type != TokenType.Whitespace && t.Text != "=").ToList();
            if (tokens.Count != 1 || tokens[0].Type != TokenType.Reference) return null;
            var p = tokens[0].Prefix;
            if (p == null || p.IsExternal || p.Is3D || string.IsNullOrEmpty(p.Sheet) || tokens[0].Spill) return null;
            return new Target { Sheet = p.Sheet, Address = tokens[0].Body };
        }

        /// <summary>
        /// Replaces each name in a formula by <paramref name="resolve"/>(sheet qualifier or null, name), when that
        /// returns a reference. Formulas with LET or LAMBDA are left alone (their variables look like names).
        /// </summary>
        public static string Rewrite(string formula, string formulaSheet, Func<string, string, string> resolve)
        {
            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("=", StringComparison.Ordinal)) return formula;
            var tokens = Tokenizer.Tokenize(formula);
            if (tokens.Any(t => t.Type == TokenType.Function && (t.Text.Equals("LET", StringComparison.OrdinalIgnoreCase) || t.Text.Equals("LAMBDA", StringComparison.OrdinalIgnoreCase) ||
                                                                t.Text.EndsWith(".LET", StringComparison.OrdinalIgnoreCase) || t.Text.EndsWith(".LAMBDA", StringComparison.OrdinalIgnoreCase))))
                return formula;
            var sb = new StringBuilder(formula);
            bool changed = false;
            foreach (var t in tokens.Where(t => t.Type == TokenType.Name).OrderByDescending(t => t.Start))
            {
                var p = t.Prefix;
                if (p != null && (p.IsExternal || p.Is3D)) continue;
                string replacement = resolve(p?.Sheet, t.Body);
                if (replacement == null) continue;
                sb.Remove(t.Start, t.Length).Insert(t.Start, replacement);
                changed = true;
            }
            return changed ? sb.ToString() : formula;
        }
    }
}