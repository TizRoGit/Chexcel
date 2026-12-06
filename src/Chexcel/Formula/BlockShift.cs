using System;
using System.Linq;
using System.Text;

namespace Chexcel.Formula
{
    /// <summary>
    /// Paste duplicate keeps references exactly as they are, except references to cells inside the copied block
    /// itself: those move with the block, so a pasted formula still points at its partner in the pasted copy
    /// (e.g. a total of the rows above it). $ signs don't matter here; only whether the reference is inside the block.
    /// </summary>
    public static class BlockShift
    {
        /// <param name="formula">Formula from the copied block.</param>
        /// <param name="block">The copied block.</param>
        /// <param name="blockSheet">The copied block's sheet.</param>
        /// <param name="dRow">Rows from the copied block to this copy of it.</param>
        /// <param name="dCol">Columns from the copied block to this copy of it.</param>
        /// <param name="sameSheet">True when pasting onto the block's own sheet (sheet names in references are kept).</param>
        public static string Shift(string formula, A1Area block, string blockSheet, int dRow, int dCol, bool sameSheet)
        {
            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("=", StringComparison.Ordinal) || (dRow == 0 && dCol == 0 && sameSheet))
                return formula;
            var tokens = Tokenizer.Tokenize(formula).Where(t => t.Type == TokenType.Reference).OrderByDescending(t => t.Start).ToList();
            if (tokens.Count == 0) return formula;
            var sb = new StringBuilder(formula);
            foreach (var t in tokens)
            {
                var p = t.Prefix;
                if (p != null && (p.IsExternal || p.Is3D || !string.Equals(p.Sheet, blockSheet, StringComparison.OrdinalIgnoreCase))) continue;
                var a = t.Area;
                if (a.Kind == AreaKind.Columns || a.Kind == AreaKind.Rows) continue;
                if (!(block.Contains(a.Row1, a.Col1) && block.Contains(a.Row2, a.Col2))) continue;
                int r1 = a.Row1 + dRow, r2 = a.Row2 + dRow, c1 = a.Col1 + dCol, c2 = a.Col2 + dCol;
                if (r1 < 1 || c1 < 1 || r2 > A1Area.MaxRow || c2 > A1Area.MaxCol) continue;
                a.Row1 = r1; a.Row2 = r2; a.Col1 = c1; a.Col2 = c2;
                string prefix = p == null ? "" : sameSheet ? p.Raw : ""; // on another sheet the copy is on this one
                string text = prefix + a.ToAddress(true) + (t.Spill ? "#" : "");
                sb.Remove(t.Start, t.Length).Insert(t.Start, text);
            }
            return sb.ToString();
        }
    }
}
