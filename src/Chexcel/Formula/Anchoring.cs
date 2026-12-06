using System.Linq;
using System.Text;

namespace Chexcel.Formula
{
    /// <summary>F4-style anchoring states, in the order Excel cycles them.</summary>
    public enum Anchor { Relative = 0, Absolute = 1, AbsoluteRow = 2, AbsoluteColumn = 3 }

    /// <summary>Rewrites the $ anchoring of every cell/range reference in a formula.</summary>
    public static class Anchoring
    {
        public static Anchor Next(Anchor a) => (Anchor)(((int)a + 1) % 4);

        /// <summary>Anchoring of the first reference in the formula, or null if it has none.</summary>
        public static Anchor? FirstState(string formula)
        {
            var r = Parser.Parse(formula).Root.Descendants().OfType<RefNode>().FirstOrDefault();
            if (r == null) return null;
            var a = r.Area;
            switch (a.Kind)
            {
                case AreaKind.Columns: return a.AbsCol1 ? Anchor.Absolute : Anchor.Relative;
                case AreaKind.Rows: return a.AbsRow1 ? Anchor.Absolute : Anchor.Relative;
                default:
                    if (a.AbsRow1 && a.AbsCol1) return Anchor.Absolute;
                    if (a.AbsRow1) return Anchor.AbsoluteRow;
                    if (a.AbsCol1) return Anchor.AbsoluteColumn;
                    return Anchor.Relative;
            }
        }

        /// <summary>Returns the formula with every A1 reference set to <paramref name="state"/>. Names and text are untouched.</summary>
        public static string Apply(string formula, Anchor state)
        {
            var parse = Parser.Parse(formula);
            if (!parse.Ok) return formula;
            var refs = parse.Root.Descendants().OfType<RefNode>().OrderByDescending(r => r.Start).ToList();
            if (refs.Count == 0) return formula;

            bool absRow = state == Anchor.Absolute || state == Anchor.AbsoluteRow;
            bool absCol = state == Anchor.Absolute || state == Anchor.AbsoluteColumn;
            var sb = new StringBuilder(formula);
            foreach (var r in refs)
            {
                var a = r.Area;
                switch (a.Kind)
                {
                    case AreaKind.Columns:
                        // Whole columns only have a column $; it is on whenever the state anchors columns.
                        a.AbsCol1 = a.AbsCol2 = state == Anchor.Absolute || state == Anchor.AbsoluteColumn;
                        break;
                    case AreaKind.Rows:
                        a.AbsRow1 = a.AbsRow2 = state == Anchor.Absolute || state == Anchor.AbsoluteRow;
                        break;
                    default:
                        a.AbsRow1 = a.AbsRow2 = absRow;
                        a.AbsCol1 = a.AbsCol2 = absCol;
                        break;
                }
                // Keep a "B2:B2"-style range as a range.
                string body = a.ToAddress(true);
                string text = (r.Prefix?.Raw ?? "") + body + (r.Spill ? "#" : "");
                sb.Remove(r.Start, r.End - r.Start).Insert(r.Start, text);
            }
            return sb.ToString();
        }
    }
}
