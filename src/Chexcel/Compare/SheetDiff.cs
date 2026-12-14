using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Chexcel.Compare
{
    public enum DiffKind
    {
        RowInserted,     // row only in B
        RowDeleted,      // row only in A
        RowMoved,        // the same row, at another position
        ColumnInserted,  // column only in B
        ColumnDeleted,   // column only in A
        FormulaChanged,  // both formulas, different R1C1 form
        FormulaToValue,  // A formula, B hardcoded
        ValueToFormula,  // A hardcoded, B formula
        InputChanged,    // both hardcoded, different
        Added,           // empty in A, content in B
        Removed,         // content in A, empty in B
        ResultChanged,   // same formula, different result
        NameChanged,     // a defined name refers to something else (or was added / removed)
    }

    /// <summary>One sheet's content: per cell the R1C1 formula (or null) and the value.</summary>
    public sealed class SheetContent
    {
        public string Name;
        public int Row0 = 1, Col0 = 1;           // sheet coordinates of [0,0]
        public string[,] Formulas;               // R1C1 formula or null
        public object[,] Values;                 // Value2 (null for empty)
        public int Rows => Values?.GetLength(0) ?? 0;
        public int Cols => Values?.GetLength(1) ?? 0;

        public bool IsEmpty(int i, int j) =>
            Formulas[i, j] == null && (Values[i, j] == null || (Values[i, j] is string s && s.Length == 0));
    }

    /// <summary>A run of horizontally adjacent cells in one row that changed in the same way.</summary>
    public sealed class CellDiff
    {
        public DiffKind Kind;
        public int RowA, RowB;          // sheet rows (0 when the row is missing on that side)
        public int Col1, Col2;          // sheet columns (of B, or of A for deleted rows and columns)
        public int ColOffsetA;          // original column minus revised column (when columns were inserted or deleted)
        public string Before, After;    // first cell of the run
        /// <summary>
        /// For a changed formula whose cell or references moved: the revised formula in the original's numbering (R1C1),
        /// to be shown at the original cell (RowA, ColA1), so it lines up with Before reference by reference.
        /// </summary>
        public string AfterAsOriginal;
        public int Cells => Col2 - Col1 + 1;
        public int ColA1 => Col1 + ColOffsetA;
        public int ColA2 => Col2 + ColOffsetA;
        public bool IsColumn => Kind == DiffKind.ColumnInserted || Kind == DiffKind.ColumnDeleted;
        public bool IsRow => Kind == DiffKind.RowInserted || Kind == DiffKind.RowDeleted || Kind == DiffKind.RowMoved;
    }

    /// <summary>
    /// Compares two sheets. Rows and columns are aligned with a longest-common-subsequence on their signatures, so
    /// inserted or deleted rows and columns don't make everything after them look changed.
    /// </summary>
    public static class SheetDiff
    {
        /// <summary>Above this many row pairs the alignment falls back to row-by-row (keeps memory bounded).</summary>
        public const long MaxLcsCells = 40_000_000;

        /// <summary>
        /// Compares two sheets. <paramref name="otherSheetRows"/> maps a row of another sheet in the revised workbook to
        /// the same row in the original (for references to other sheets whose rows moved); null leaves those as written.
        /// </summary>
        public static List<CellDiff> Compare(SheetContent a, SheetContent b, bool includeResults = true,
                                             Func<string, int, int?> otherSheetRows = null,
                                             Func<string, int, int?> otherSheetCols = null)
        {
            var ctx = Prepare(a, b);
            int r0 = ctx.R0, c0 = ctx.C0, c1 = ctx.C1;
            var own = ctx.Map;
            Func<string, int, int?> resolve = (sheet, row) =>
            {
                if (sheet == null || string.Equals(sheet, b.Name, StringComparison.OrdinalIgnoreCase))
                    return MapRow(own, row);
                return otherSheetRows?.Invoke(sheet, row);
            };
            // Column references only need translating when columns moved somewhere.
            Func<string, int, int?> resolveCol = null;
            if (ctx.ColShifted || otherSheetCols != null)
                resolveCol = (sheet, col) =>
                {
                    if (sheet == null || string.Equals(sheet, b.Name, StringComparison.OrdinalIgnoreCase))
                        return MapRow(ctx.ColMap, col);
                    return otherSheetCols?.Invoke(sheet, col) ?? col;
                };

            var diffs = new List<CellDiff>();
            // Inserted and deleted columns, adjacent ones together.
            CellDiff runCol = null;
            foreach (var (ja, jb) in ctx.ColPairs)
            {
                if (ja >= 0 && jb >= 0) { runCol = null; continue; }
                bool inserted = ja < 0;
                int col = c0 + (inserted ? jb : ja);
                var side = inserted ? b : a;
                if (ColumnEmpty(side, col)) { runCol = null; continue; }
                var kind = inserted ? DiffKind.ColumnInserted : DiffKind.ColumnDeleted;
                if (runCol != null && runCol.Kind == kind && runCol.Col2 == col - 1) { runCol.Col2 = col; continue; }
                runCol = new CellDiff { Kind = kind, Col1 = col, Col2 = col };
                if (inserted) runCol.After = ColumnText(side, col); else runCol.Before = ColumnText(side, col);
                diffs.Add(runCol);
            }
            foreach (var (ia, ib) in ctx.Moves)
                diffs.Add(new CellDiff { Kind = DiffKind.RowMoved, RowA = r0 + ia, RowB = r0 + ib, Col1 = c0, Col2 = c1,
                                         Before = FirstText(a, r0 + ia, c0, c1), After = FirstText(b, r0 + ib, c0, c1) });
            var movedA = new HashSet<int>(ctx.Moves.Select(p => p.A));
            var movedB = new HashSet<int>(ctx.Moves.Select(p => p.B));
            // Revised rows with no original (inserted): a formula pointing at one has no form in the original's rows.
            var insertedB = new HashSet<int>(ctx.Pairs.Where(p => p.A < 0 && !movedB.Contains(p.B)).Select(p => r0 + p.B));
            foreach (var (ia, ib) in ctx.Pairs)
            {
                if (ia >= 0 && movedA.Contains(ia) || ib >= 0 && movedB.Contains(ib)) continue;
                if (ia < 0)
                {
                    if (!RowEmpty(b, r0 + ib, c0, c1))
                        diffs.Add(new CellDiff { Kind = DiffKind.RowInserted, RowB = r0 + ib, Col1 = c0, Col2 = c1, After = FirstText(b, r0 + ib, c0, c1) });
                    continue;
                }
                if (ib < 0)
                {
                    if (!RowEmpty(a, r0 + ia, c0, c1))
                        diffs.Add(new CellDiff { Kind = DiffKind.RowDeleted, RowA = r0 + ia, Col1 = c0, Col2 = c1, Before = FirstText(a, r0 + ia, c0, c1) });
                    continue;
                }
                if (ia == ib && ctx.ExactA[ia] == ctx.ExactB[ib] && !ctx.Shifted && (!includeResults || ValuesEqualRow(a, b, r0 + ia, r0 + ib, c0, c1))) continue;
                CompareRow(a, b, r0 + ia, r0 + ib, c0, ctx.ColPairs, includeResults, resolve, resolveCol, diffs, insertedB);
            }
            return diffs;
        }

        /// <summary>
        /// Maps a revised row to the original: exact when aligned, otherwise by the offset of the nearest aligned row
        /// above (rows beyond the used range move with the rows above them).
        /// </summary>
        public static int? MapRow(Dictionary<int, int> map, int row)
        {
            if (map.TryGetValue(row, out var a)) return a;
            if (map.Count == 0) return row;
            int best = int.MinValue;
            foreach (var k in map.Keys) if (k < row && k > best) best = k;
            if (best == int.MinValue) return row; // above everything: unchanged
            return row + (map[best] - best);
        }

        /// <summary>Row map revised → original for one sheet pair (sheet rows), from the alignment.</summary>
        public static Dictionary<int, int> RowMap(SheetContent a, SheetContent b) => Prepare(a, b).Map;

        /// <summary>Row and column maps revised → original for one sheet pair (sheet rows / columns).</summary>
        public static (Dictionary<int, int> Rows, Dictionary<int, int> Cols, bool ColsMoved) Maps(SheetContent a, SheetContent b)
        {
            var ctx = Prepare(a, b);
            return (ctx.Map, ctx.ColMap, ctx.ColShifted);
        }

        private sealed class Context
        {
            public int R0, C0, C1;
            public long[] ExactA, ExactB;
            public List<(int A, int B)> Pairs;
            public Dictionary<int, int> Map;
            public bool Shifted;
            public List<(int A, int B)> ColPairs;
            public Dictionary<int, int> ColMap;   // revised column → original column
            public bool ColShifted;
            public HashSet<int> KeptA, KeptB;     // columns present on both sides (null: all)
            public long[] ShapeA, ShapeB;         // row signatures used for the alignment
            public List<(int A, int B)> Moves = new List<(int A, int B)>();   // rows deleted in one place, inserted in another
        }

        private static Context Prepare(SheetContent a, SheetContent b)
        {
            var ctx = new Context
            {
                C0 = Math.Min(a.Col0, b.Col0),
                C1 = Math.Max(a.Col0 + a.Cols, b.Col0 + b.Cols) - 1,
                R0 = Math.Min(a.Row0, b.Row0),
            };
            // Columns first, from order-free fingerprints (so inserted rows don't disturb them), then rows using the
            // column map (inserted columns would otherwise make every row look different).
            AlignColumns(a, b, ctx);
            AlignRows(a, b, ctx);
            if (RefineColumns(a, b, ctx)) AlignRows(a, b, ctx);
            FindMoves(ctx);
            ctx.Map = new Dictionary<int, int>();
            foreach (var (ia, ib) in ctx.Moves) ctx.Map[ctx.R0 + ib] = ctx.R0 + ia;
            ctx.Shifted = ctx.ColShifted;
            foreach (var (ia, ib) in ctx.Pairs)
            {
                if (ia < 0 || ib < 0) { ctx.Shifted = true; continue; }
                if (ia != ib) ctx.Shifted = true;
                ctx.Map[ctx.R0 + ib] = ctx.R0 + ia;
            }
            // Rows outside both used ranges map to themselves, shifted by the net insertions above them.
            return ctx;
        }

        /// <summary>
        /// A deleted row and an inserted row with the same content (formulas compared without row numbers) are one
        /// row that moved; only when that content is unique among both the deleted and the inserted rows.
        /// </summary>
        private static void FindMoves(Context ctx)
        {
            var del = ctx.Pairs.Where(p => p.B < 0 && !IsBlankSig(ctx.ShapeA[p.A])).Select(p => p.A).ToList();
            var ins = ctx.Pairs.Where(p => p.A < 0 && !IsBlankSig(ctx.ShapeB[p.B])).Select(p => p.B).ToList();
            if (del.Count == 0 || ins.Count == 0) return;
            var delBy = del.GroupBy(i => ctx.ShapeA[i]).Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => g.First());
            foreach (var g in ins.GroupBy(j => ctx.ShapeB[j]).Where(g => g.Count() == 1))
                if (delBy.TryGetValue(g.Key, out var ia)) ctx.Moves.Add((ia, g.First()));
        }

        private static void AlignRows(SheetContent a, SheetContent b, Context ctx)
        {
            int rA = a.Row0 + a.Rows - 1, rB = b.Row0 + b.Rows - 1;
            int nA = Math.Max(0, rA - ctx.R0 + 1), nB = Math.Max(0, rB - ctx.R0 + 1);
            // Alignment uses signatures with row numbers stripped from formulas, so rows whose references merely
            // moved (because rows were inserted above) still match. Once columns moved, column numbers are stripped
            // too, cells in revised columns are hashed at their original column, and inserted / deleted columns are left out.
            var shapeA = new long[nA];
            var shapeB = new long[nB];
            ctx.ExactA = new long[nA];
            ctx.ExactB = new long[nB];
            Dictionary<int, int> colsB = ctx.ColShifted ? ctx.ColMap : null;
            for (int i = 0; i < nA; i++) { shapeA[i] = RowSignature(a, ctx.R0 + i, ctx.C0, ctx.C1, true, null, ctx.KeptA); ctx.ExactA[i] = RowSignature(a, ctx.R0 + i, ctx.C0, ctx.C1, false, null, null); }
            for (int i = 0; i < nB; i++) { shapeB[i] = RowSignature(b, ctx.R0 + i, ctx.C0, ctx.C1, true, colsB, ctx.KeptB); ctx.ExactB[i] = RowSignature(b, ctx.R0 + i, ctx.C0, ctx.C1, false, null, null); }
            // Inside unmatched stretches, pair each edited row with its most similar counterpart (cells in common), so
            // an edited row next to an inserted one isn't paired with the inserted row.
            int cols = ctx.C1 - ctx.C0 + 1;
            Func<int, int, int> similarity = (i, j) =>
            {
                int same = 0;
                for (int c = ctx.C0; c <= ctx.C1; c++)
                {
                    if (ctx.KeptB != null && !ctx.KeptB.Contains(c)) continue;
                    int ca = colsB != null && colsB.TryGetValue(c, out var m) ? m : c;
                    var tb = Token(b, ctx.R0 + j, c);
                    if (tb != null && tb == Token(a, ctx.R0 + i, ca)) same++;
                }
                return same;
            };
            ctx.Pairs = Align(nA, nB, (i, j) => shapeA[i] == shapeB[j], i => IsBlankSig(shapeA[i]), similarity, cols);
            ctx.ShapeA = shapeA; ctx.ShapeB = shapeB;
        }

        /// <summary>
        /// Second look at the columns, now that rows are paired: two columns are the same column when most of their
        /// cells agree on the paired rows. Column fingerprints alone can miss on small sheets, where one edited cell
        /// changes a large share of a column. Returns true when the column alignment changed.
        /// </summary>
        private static bool RefineColumns(SheetContent a, SheetContent b, Context ctx)
        {
            int n = ctx.C1 - ctx.C0 + 1;
            var pairs = ctx.Pairs.Where(p => p.A >= 0 && p.B >= 0).ToList();
            if (n <= 1 || n > 300 || pairs.Count == 0 || (long)n * n * pairs.Count > 30_000_000) return false;
            var ta = new string[n][]; var tb = new string[n][];
            var na = new int[n]; var nb = new int[n];
            for (int j = 0; j < n; j++)
            {
                ta[j] = new string[pairs.Count]; tb[j] = new string[pairs.Count];
                for (int k = 0; k < pairs.Count; k++)
                {
                    ta[j][k] = Token(a, ctx.R0 + pairs[k].A, ctx.C0 + j);
                    tb[j][k] = Token(b, ctx.R0 + pairs[k].B, ctx.C0 + j);
                    if (ta[j][k] != null) na[j]++;
                    if (tb[j][k] != null) nb[j]++;
                }
            }
            Func<int, int, bool> same = (i, j) =>
            {
                if (na[i] == 0 || nb[j] == 0) return false;
                int agree = 0;
                for (int k = 0; k < pairs.Count; k++) if (ta[i][k] != null && ta[i][k] == tb[j][k]) agree++;
                return agree * 2 > Math.Max(na[i], nb[j]);
            };
            var refined = Align(n, n, same, i => na[i] == 0);
            var old = ctx.ColPairs;
            if (refined.Count(p => p.A >= 0 && p.B >= 0 && same(p.A, p.B)) <= old.Count(p => p.A >= 0 && p.B >= 0 && same(p.A, p.B))) return false;
            ctx.ColPairs = refined;
            ctx.ColMap = new Dictionary<int, int>();
            ctx.ColShifted = false;
            foreach (var (ja, jb) in refined)
            {
                if (ja < 0 || jb < 0) { ctx.ColShifted = true; continue; }
                if (ja != jb) ctx.ColShifted = true;
                ctx.ColMap[ctx.C0 + jb] = ctx.C0 + ja;
            }
            ctx.KeptA = ctx.KeptB = null;
            if (ctx.ColShifted)
            {
                ctx.KeptB = new HashSet<int>(ctx.ColMap.Keys);
                ctx.KeptA = new HashSet<int>(ctx.ColMap.Values);
            }
            return true;
        }

        /// <summary>A cell's content for similarity: formula shape (no row / column numbers) or value; null when blank.</summary>
        private static string Token(SheetContent s, int row, int col)
        {
            var (f, v) = Cell(s, row, col);
            if (f != null) return StripCols(StripRows(f));
            return IsBlank(v) ? null : "v:" + Text(v);
        }

        /// <summary>Above this many columns, columns are compared by position.</summary>
        private const int MaxAlignedColumns = 4000;

        private static void AlignColumns(SheetContent a, SheetContent b, Context ctx)
        {
            int n = ctx.C1 - ctx.C0 + 1;
            ctx.ColMap = new Dictionary<int, int>();
            ctx.ColShifted = false;
            if (n <= 0 || n > MaxAlignedColumns)
            {
                ctx.ColPairs = Enumerable.Range(0, Math.Max(0, n)).Select(j => (j, j)).ToList();
                foreach (var (ja, jb) in ctx.ColPairs) ctx.ColMap[ctx.C0 + jb] = ctx.C0 + ja;
                return;
            }
            var fa = new ColumnPrint[n];
            var fb = new ColumnPrint[n];
            for (int j = 0; j < n; j++) { fa[j] = ColumnPrint.Of(a, ctx.C0 + j); fb[j] = ColumnPrint.Of(b, ctx.C0 + j); }
            ctx.ColPairs = Align(n, n, (i, j) => ColumnPrint.Same(fa[i], fb[j]), i => fa[i].Blank);
            foreach (var (ja, jb) in ctx.ColPairs)
            {
                if (ja < 0 || jb < 0) { ctx.ColShifted = true; continue; }
                if (ja != jb) ctx.ColShifted = true;
                ctx.ColMap[ctx.C0 + jb] = ctx.C0 + ja;
            }
            if (ctx.ColShifted)
            {
                ctx.KeptB = new HashSet<int>(ctx.ColMap.Keys);
                ctx.KeptA = new HashSet<int>(ctx.ColMap.Values);
            }
        }

        /// <summary>
        /// A column's fingerprint, independent of row order: MinHash sketches of its constants and of its formula
        /// shapes (row and column numbers removed). Two columns are the same column when both sets mostly agree, so a
        /// year column doesn't match the next year's (their headings and inputs differ) though their formulas look alike.
        /// </summary>
        private sealed class ColumnPrint
        {
            private const int K = 32;
            private const long Golden = unchecked((long)0x9E3779B97F4A7C15UL);
            public long[] Constants, Shapes;
            public bool Blank => Constants == null && Shapes == null;

            public static ColumnPrint Of(SheetContent s, int col)
            {
                var p = new ColumnPrint();
                int j = col - s.Col0;
                if (j < 0 || j >= s.Cols) return p;
                for (int i = 0; i < s.Rows; i++)
                {
                    string f = s.Formulas?[i, j];
                    object v = s.Values[i, j];
                    if (f == null && IsBlank(v)) continue;
                    string t = f != null ? StripCols(StripRows(f)) : Text(v);
                    long h = Hash(t);
                    if (f != null) Add(ref p.Shapes, h); else Add(ref p.Constants, h);
                }
                return p;
            }

            private static void Add(ref long[] sketch, long h)
            {
                if (sketch == null) { sketch = new long[K]; for (int k = 0; k < K; k++) sketch[k] = long.MaxValue; }
                for (int k = 0; k < K; k++)
                {
                    long x = Mix(h ^ unchecked(Golden * (k + 1)));
                    if (x < sketch[k]) sketch[k] = x;
                }
            }

            public static bool Same(ColumnPrint x, ColumnPrint y)
            {
                if (x.Blank || y.Blank) return false;
                return Close(x.Constants, y.Constants) && Close(x.Shapes, y.Shapes);
            }

            private static bool Close(long[] x, long[] y)
            {
                if (x == null && y == null) return true;
                if (x == null || y == null) return false;
                int agree = 0;
                for (int k = 0; k < K; k++) if (x[k] == y[k]) agree++;
                return agree * 2 >= K;
            }

            private static long Hash(string t)
            {
                unchecked
                {
                    long x = 1469598103934665603L;
                    foreach (char ch in t) x = (x ^ ch) * 1099511628211L;
                    return x;
                }
            }

            private static long Mix(long z)
            {
                unchecked
                {
                    ulong u = (ulong)z;
                    u = (u ^ (u >> 30)) * 0xBF58476D1CE4E5B9UL;
                    u = (u ^ (u >> 27)) * 0x94D049BB133111EBUL;
                    return (long)((u ^ (u >> 31)) & 0x7FFFFFFFFFFFFFFFUL);
                }
            }
        }

        private static bool ColumnEmpty(SheetContent s, int col)
        {
            for (int i = 0; i < s.Rows; i++) { var (f, v) = Cell(s, s.Row0 + i, col); if (f != null || !IsBlank(v)) return false; }
            return true;
        }

        /// <summary>The first text in a column (usually its heading), else its first content.</summary>
        private static string ColumnText(SheetContent s, int col)
        {
            for (int i = 0; i < s.Rows; i++) { var (f, v) = Cell(s, s.Row0 + i, col); if (f == null && v is string t && t.Trim().Length > 0) return t.Trim(); }
            for (int i = 0; i < s.Rows; i++) { var (f, v) = Cell(s, s.Row0 + i, col); if (f != null) return f; if (!IsBlank(v)) return Text(v); }
            return "";
        }

        // ---- R1C1 row-reference translation ----

        private static readonly Regex RowToken = new Regex(
            @"(?<q>(?:'(?:[^']|'')+'|[A-Za-z0-9_\.]+)!)?(?<![A-Za-z0-9_\.\]])R(?<n>\[-?\d+\]|\d+)?(?=C|:|[^A-Za-z0-9_\(\.]|$)",
            RegexOptions.Compiled);

        /// <summary>Removes row numbers from R1C1 references (outside string literals): the formula's "shape".</summary>
        internal static string StripRows(string f) => MapOutsideStrings(f, seg => RowToken.Replace(seg, m => m.Groups["q"].Value + "R#"));

        /// <summary>
        /// An R1C1 reference: optional sheet, then a row part and / or a column part (R5C2, RC[-1], R[2], C3). Matches
        /// with neither part (e.g. at ROUND or Rate) are left alone by the callers.
        /// </summary>
        private static readonly Regex RefToken = new Regex(
            @"(?<q>(?:'(?:[^']|'')+'|[A-Za-z0-9_\.]+)!)?(?<![A-Za-z0-9_\.\]])(?=[RC])(?<r>R(?:\[-?\d+\]|\d+)?)?(?<c>C(?:\[-?\d+\]|\d+)?)?(?![A-Za-z0-9_\(\.\[])",
            RegexOptions.Compiled);

        /// <summary>Removes column numbers from R1C1 references (outside string literals).</summary>
        internal static string StripCols(string f) => MapOutsideStrings(f, seg => RefToken.Replace(seg, m =>
            m.Groups["c"].Length == 0 ? m.Value : m.Groups["q"].Value + m.Groups["r"].Value + "C#"));

        /// <summary>
        /// Rewrites a revised formula's column references into the original's column numbering (see <see cref="Translate"/>).
        /// </summary>
        internal static string TranslateCols(string f, int colB, Func<string, int, int?> resolve)
        {
            int? baseA = resolve(null, colB);
            return MapOutsideStrings(f, seg =>
            {
                string rangeSheet = null;
                int rangeEnd = -1;
                return RefToken.Replace(seg, m =>
                {
                    if (m.Groups["r"].Length + m.Groups["c"].Length == 0) return m.Value;
                    string q = m.Groups["q"].Value;
                    string sheet = q.Length == 0 ? null : q.Substring(0, q.Length - 1).Trim('\'').Replace("''", "'");
                    bool continuesRange = q.Length == 0 && m.Index > 0 && seg[m.Index - 1] == ':' && rangeEnd == m.Index - 1;
                    if (continuesRange) sheet = rangeSheet;
                    rangeSheet = sheet;
                    rangeEnd = m.Index + m.Length;
                    var cg = m.Groups["c"];
                    if (cg.Length == 0) return m.Value;
                    string n = cg.Value.Substring(1);
                    bool relative = n.Length == 0 || n[0] == '[';
                    int target = n.Length == 0 ? colB : relative ? colB + int.Parse(n.Substring(1, n.Length - 2)) : int.Parse(n);
                    int? ta = resolve(sheet, target);
                    if (ta == null) return m.Value;
                    string colPart;
                    if (!relative) colPart = "C" + ta.Value;
                    else
                    {
                        if (baseA == null) return m.Value;
                        int off = ta.Value - baseA.Value;
                        colPart = off == 0 ? "C" : "C[" + off + "]";
                    }
                    return q + m.Groups["r"].Value + colPart;
                });
            });
        }

        /// <summary>
        /// Rewrites a revised formula's row references into the original's row numbering, so a formula that only
        /// moved with an inserted/deleted row compares equal.
        /// </summary>
        internal static string Translate(string f, int rowB, Func<string, int, int?> resolve)
        {
            int? baseA = resolve(null, rowB);
            return MapOutsideStrings(f, seg =>
            {
                // The second half of a range (Sheet!R1C1:R5C1) belongs to the first half's sheet.
                string rangeSheet = null;
                int rangeEnd = -1;
                return RowToken.Replace(seg, m =>
            {
                string q = m.Groups["q"].Value;
                string sheet = q.Length == 0 ? null : q.Substring(0, q.Length - 1).Trim('\'').Replace("''", "'");
                bool continuesRange = q.Length == 0 && m.Index > 0 && seg[m.Index - 1] == ':' && rangeEnd >= 0 && LastTokenEndsAt(seg, rangeEnd, m.Index - 1);
                if (continuesRange) sheet = rangeSheet;
                rangeSheet = sheet;
                rangeEnd = m.Index + m.Length;
                string n = m.Groups["n"].Value;
                bool relative = n.Length == 0 || n[0] == '[';
                int target = n.Length == 0 ? rowB : relative ? rowB + int.Parse(n.Substring(1, n.Length - 2)) : int.Parse(n);
                int? ta = resolve(sheet, target);
                if (ta == null) return m.Value;
                if (!relative) return q + "R" + ta.Value;
                if (baseA == null) return m.Value;
                int off = ta.Value - baseA.Value;
                return q + (off == 0 ? "R" : "R[" + off + "]");
            });
            });
        }

        /// <summary>True when only a column part (C12, C[-1]) lies between the previous row token and the ':'.</summary>
        private static bool LastTokenEndsAt(string seg, int tokenEnd, int colon)
        {
            if (tokenEnd > colon) return false;
            var between = seg.Substring(tokenEnd, colon - tokenEnd);
            return Regex.IsMatch(between, @"^(C(\[-?\d+\]|\d+)?)?$");
        }

        private static string MapOutsideStrings(string f, Func<string, string> map)
        {
            if (f.IndexOf('"') < 0) return map(f);
            var sb = new StringBuilder();
            int i = 0;
            while (i < f.Length)
            {
                int q = f.IndexOf('"', i);
                if (q < 0) { sb.Append(map(f.Substring(i))); break; }
                sb.Append(map(f.Substring(i, q - i)));
                int end = q + 1;
                while (end < f.Length)
                {
                    if (f[end] == '"') { if (end + 1 < f.Length && f[end + 1] == '"') { end += 2; continue; } break; }
                    end++;
                }
                sb.Append(f, q, Math.Min(f.Length, end + 1) - q);
                i = end + 1;
            }
            return sb.ToString();
        }

        private static void CompareRow(SheetContent a, SheetContent b, int rowA, int rowB, int c0, List<(int A, int B)> cols, bool includeResults,
                                       Func<string, int, int?> resolve, Func<string, int, int?> resolveCol, List<CellDiff> diffs,
                                       HashSet<int> insertedB = null)
        {
            CellDiff open = null;
            string openFa = null, openFbN = null;
            foreach (var (ja, jb) in cols)
            {
                // Cells of inserted / deleted columns are reported once, as the column.
                if (ja < 0 || jb < 0) { open = null; continue; }
                int ca = c0 + ja, c = c0 + jb;
                var (fa, va) = Cell(a, rowA, ca);
                var (fb, vb) = Cell(b, rowB, c);
                string fbN = fb == null ? null : Translate(fb, rowB, resolve);
                if (fbN != null && resolveCol != null) fbN = TranslateCols(fbN, c, resolveCol);
                DiffKind? kind = null;
                bool emptyA = fa == null && IsBlank(va), emptyB = fb == null && IsBlank(vb);
                if (emptyA && emptyB) kind = null;
                else if (emptyA) kind = DiffKind.Added;
                else if (emptyB) kind = DiffKind.Removed;
                else if (fa != null && fb != null)
                {
                    if (!string.Equals(fa, fbN, StringComparison.Ordinal)) kind = DiffKind.FormulaChanged;
                    else if (includeResults && !ValueEquals(va, vb)) kind = DiffKind.ResultChanged;
                }
                else if (fa != null) kind = DiffKind.FormulaToValue;
                else if (fb != null) kind = DiffKind.ValueToFormula;
                else if (!ValueEquals(va, vb)) kind = DiffKind.InputChanged;

                string before = fa ?? Text(va), after = fb ?? Text(vb);
                if (kind == DiffKind.ResultChanged) { before = Text(va); after = Text(vb); }

                // Extend the open run when the change is the same kind and (for formulas) the same R1C1 change.
                if (kind != null && open != null && open.Kind == kind && open.Col2 == c - 1 && open.ColOffsetA == ca - c &&
                    (kind != DiffKind.FormulaChanged || (openFa == fa && openFbN == fbN)))
                {
                    open.Col2 = c;
                    continue;
                }
                open = null;
                if (kind == null) continue;
                open = new CellDiff { Kind = kind.Value, RowA = rowA, RowB = rowB, Col1 = c, Col2 = c, ColOffsetA = ca - c, Before = before, After = after,
                                      AfterAsOriginal = kind == DiffKind.FormulaChanged && (fbN != fb || rowA != rowB || ca != c) && !PointsInto(fb, rowB, insertedB) ? fbN : null };
                openFa = fa; openFbN = fbN;
                diffs.Add(open);
            }
        }

        /// <summary>True when the formula refers (on its own sheet) to one of the given rows.</summary>
        private static bool PointsInto(string f, int row, HashSet<int> rows)
        {
            if (rows == null || rows.Count == 0) return false;
            bool hit = false;
            Translate(f, row, (sheet, r) => { if (sheet == null && rows.Contains(r)) hit = true; return r; });
            return hit;
        }

        /// <summary>LCS alignment; returns (indexA or -1, indexB or -1) in sheet order. Unmatched rows inside a gap are paired positionally.</summary>
        internal static List<(int A, int B)> Align(long[] a, long[] b) =>
            Align(a.Length, b.Length, (i, j) => a[i] == b[j], i => IsBlankSig(a[i]));

        /// <summary>LCS alignment with an equality test; blank items never anchor the alignment.</summary>
        internal static List<(int A, int B)> Align(int n, int m, Func<int, int, bool> same, Func<int, bool> blankA,
                                                   Func<int, int, int> similarity = null, int similarityCost = 1)
        {
            Action<List<(int, int)>, int, int, int, int> gap = (r, a0, an, b0, bn) =>
            {
                if (similarity != null && an > 0 && bn > 0 && (long)an * bn * Math.Max(1, similarityCost) <= MaxSimilarityWork)
                    SimilarGap(r, a0, an, b0, bn, similarity);
                else Gap(r, a0, an, b0, bn);
            };
            var result = new List<(int, int)>(Math.Max(n, m));

            // Trim common prefix/suffix: most model versions differ in a few places.
            int pre = 0;
            while (pre < n && pre < m && same(pre, pre)) pre++;
            int suf = 0;
            while (suf < n - pre && suf < m - pre && same(n - 1 - suf, m - 1 - suf)) suf++;
            for (int i = 0; i < pre; i++) result.Add((i, i));

            int an = n - pre - suf, bn = m - pre - suf;
            if ((long)an * bn > MaxLcsCells || an == 0 || bn == 0)
            {
                gap(result, pre, an, pre, bn);
            }
            else
            {
                var dp = new int[an + 1, bn + 1];
                for (int i = an - 1; i >= 0; i--)
                    for (int j = bn - 1; j >= 0; j--)
                        dp[i, j] = same(pre + i, pre + j) ? dp[i + 1, j + 1] + 1 : Math.Max(dp[i + 1, j], dp[i, j + 1]);

                int x = 0, y = 0, gapA = 0, gapB = 0;
                while (x < an && y < bn)
                {
                    if (same(pre + x, pre + y) && !blankA(pre + x))
                    {
                        gap(result, pre + gapA, x - gapA, pre + gapB, y - gapB);
                        result.Add((pre + x, pre + y));
                        x++; y++;
                        gapA = x; gapB = y;
                    }
                    // Skipping both loses nothing: treat them as one edited item rather than a delete plus an insert
                    // (keeps look-alike items, such as year columns, in place).
                    else if (dp[x + 1, y + 1] == dp[x, y]) { x++; y++; }
                    else if (dp[x + 1, y] >= dp[x, y + 1]) x++;
                    else y++;
                }
                gap(result, pre + gapA, an - gapA, pre + gapB, bn - gapB);
            }
            for (int i = 0; i < suf; i++) result.Add((n - suf + i, m - suf + i));
            return result;
        }

        /// <summary>Above this much work (pairs × columns), unmatched stretches are paired by position.</summary>
        private const long MaxSimilarityWork = 20_000_000;

        /// <summary>
        /// Unmatched stretch of different lengths: pair items with cells in common (most in total, in order), then the
        /// rest positionally between those pairs.
        /// </summary>
        private static void SimilarGap(List<(int, int)> result, int a0, int an, int b0, int bn, Func<int, int, int> similarity)
        {
            var sim = new int[an, bn];
            var dp = new int[an + 1, bn + 1];
            for (int i = an - 1; i >= 0; i--)
                for (int j = bn - 1; j >= 0; j--)
                {
                    sim[i, j] = similarity(a0 + i, b0 + j);
                    int best = Math.Max(dp[i + 1, j], dp[i, j + 1]);
                    if (sim[i, j] > 0) best = Math.Max(best, sim[i, j] + dp[i + 1, j + 1]);
                    dp[i, j] = best;
                }
            int x = 0, y = 0, gx = 0, gy = 0;
            while (x < an && y < bn)
            {
                if (sim[x, y] > 0 && dp[x, y] == sim[x, y] + dp[x + 1, y + 1])
                {
                    Gap(result, a0 + gx, x - gx, b0 + gy, y - gy, sim, a0, b0);
                    result.Add((a0 + x, b0 + y));
                    x++; y++; gx = x; gy = y;
                }
                else if (dp[x + 1, y] >= dp[x, y + 1]) x++;
                else y++;
            }
            Gap(result, a0 + gx, an - gx, b0 + gy, bn - gy, sim, a0, b0);
        }

        /// <summary>
        /// Like <see cref="Gap(List{ValueTuple{int, int}}, int, int, int, int)"/>, but items with nothing in common are
        /// not paired: a deleted row and an unrelated inserted row are a delete and an insert, not one edited row.
        /// </summary>
        private static void Gap(List<(int, int)> result, int a0, int an, int b0, int bn, int[,] sim, int s0a, int s0b)
        {
            int k = Math.Min(an, bn);
            bool all = true;
            for (int i = 0; i < k && all; i++) all = sim[a0 + i - s0a, b0 + i - s0b] > 0;
            if (all) { Gap(result, a0, an, b0, bn); return; }
            for (int i = 0; i < an; i++) result.Add((a0 + i, -1));
            for (int j = 0; j < bn; j++) result.Add((-1, b0 + j));
        }

        /// <summary>Unmatched rows: pair them up positionally (treated as edited rows), extras are inserts/deletes.</summary>
        private static void Gap(List<(int, int)> result, int a0, int an, int b0, int bn)
        {
            int k = Math.Min(an, bn);
            for (int i = 0; i < k; i++) result.Add((a0 + i, b0 + i));
            for (int i = k; i < an; i++) result.Add((a0 + i, -1));
            for (int i = k; i < bn; i++) result.Add((-1, b0 + i));
        }

        private const long BlankSig = 17;
        private static bool IsBlankSig(long s) => s == BlankSig;

        private static long RowSignature(SheetContent s, int row, int c0, int c1, bool shape, Dictionary<int, int> colMap, HashSet<int> kept)
        {
            long h = BlankSig;
            bool any = false;
            for (int c = c0; c <= c1; c++)
            {
                if (kept != null && !kept.Contains(c)) continue;
                var (f, v) = Cell(s, row, c);
                if (f == null && IsBlank(v)) continue;
                any = true;
                string t = f != null ? (shape ? (kept != null ? StripCols(StripRows(f)) : StripRows(f)) : f) : ("v:" + Text(v));
                int pos = colMap != null && colMap.TryGetValue(c, out var ca) ? ca : c;
                unchecked
                {
                    long x = 1469598103934665603L ^ pos;
                    foreach (char ch in t) x = (x ^ ch) * 1099511628211L;
                    h = h * 31 + x;
                }
            }
            return any ? (h == BlankSig ? BlankSig + 1 : h) : BlankSig;
        }

        private static bool RowEmpty(SheetContent s, int row, int c0, int c1)
        {
            for (int c = c0; c <= c1; c++) { var (f, v) = Cell(s, row, c); if (f != null || !IsBlank(v)) return false; }
            return true;
        }

        private static bool ValuesEqualRow(SheetContent a, SheetContent b, int ra, int rb, int c0, int c1)
        {
            for (int c = c0; c <= c1; c++) if (!ValueEquals(Cell(a, ra, c).V, Cell(b, rb, c).V)) return false;
            return true;
        }

        private static string FirstText(SheetContent s, int row, int c0, int c1)
        {
            for (int c = c0; c <= c1; c++) { var (f, v) = Cell(s, row, c); if (v is string t && t.Length > 0) return t; if (f != null) return f; }
            for (int c = c0; c <= c1; c++) { var (_, v) = Cell(s, row, c); if (!IsBlank(v)) return Text(v); }
            return "";
        }

        private static (string F, object V) Cell(SheetContent s, int row, int col)
        {
            int i = row - s.Row0, j = col - s.Col0;
            if (i < 0 || j < 0 || i >= s.Rows || j >= s.Cols) return (null, null);
            return (s.Formulas?[i, j], s.Values[i, j]);
        }

        private static bool IsBlank(object v) => v == null || (v is string s && s.Length == 0);

        internal static bool ValueEquals(object x, object y)
        {
            if (IsBlank(x) && IsBlank(y)) return true;
            if (x is double dx && y is double dy)
                return dx == dy || Math.Abs(dx - dy) <= 1e-9 * Math.Max(1.0, Math.Max(Math.Abs(dx), Math.Abs(dy)));
            return Equals(x, y);
        }

        internal static string Text(object v)
        {
            switch (v)
            {
                case null: return "";
                case double d: return d.ToString("G15", System.Globalization.CultureInfo.InvariantCulture);
                case bool b: return b ? "TRUE" : "FALSE";
                case int e: return ErrorText(e);
                default: return v.ToString();
            }
        }

        private static string ErrorText(int code)
        {
            switch (code)
            {
                case -2146826281: return "#DIV/0!";
                case -2146826246: return "#N/A";
                case -2146826259: return "#NAME?";
                case -2146826288: return "#NULL!";
                case -2146826252: return "#NUM!";
                case -2146826265: return "#REF!";
                case -2146826273: return "#VALUE!";
                default: return "#ERR";
            }
        }

        public static string Describe(DiffKind k)
        {
            switch (k)
            {
                case DiffKind.RowInserted: return "Row inserted";
                case DiffKind.RowDeleted: return "Row deleted";
                case DiffKind.RowMoved: return "Row moved";
                case DiffKind.ColumnInserted: return "Column inserted";
                case DiffKind.ColumnDeleted: return "Column deleted";
                case DiffKind.FormulaChanged: return "Formula changed";
                case DiffKind.FormulaToValue: return "Formula → hardcode";
                case DiffKind.ValueToFormula: return "Hardcode → formula";
                case DiffKind.InputChanged: return "Input changed";
                case DiffKind.Added: return "Added";
                case DiffKind.Removed: return "Removed";
                case DiffKind.ResultChanged: return "Result changed";
                case DiffKind.NameChanged: return "Name changed";
                default: return k.ToString();
            }
        }

        private static readonly Regex FormulaToken = new Regex(
            @"""(?:[^""]|"""")*""|(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_\.]*)!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[A-Za-z_][A-Za-z0-9_\.]*|\d+(?:\.\d+)?(?:[eE][-+]?\d+)?|<=|>=|<>|\S",
            RegexOptions.Compiled);

        /// <summary>
        /// What differs between two A1 formulas written for the same cell, token by token: "I201 → I200",
        /// "added *1.05", "removed +F5"; null when they are the same or differ in more than three places.
        /// </summary>
        public static string FormulaDelta(string before, string after)
        {
            if (string.IsNullOrEmpty(before) || string.IsNullOrEmpty(after) || before == after) return null;
            var x = FormulaToken.Matches(before).Cast<Match>().Select(m => m.Value).ToList();
            var y = FormulaToken.Matches(after).Cast<Match>().Select(m => m.Value).ToList();
            int n = x.Count, m = y.Count;
            if ((long)n * m > 250_000) return null;
            var dp = new int[n + 1, m + 1];
            for (int i = n - 1; i >= 0; i--)
                for (int j = m - 1; j >= 0; j--)
                    dp[i, j] = x[i] == y[j] ? dp[i + 1, j + 1] + 1 : Math.Max(dp[i + 1, j], dp[i, j + 1]);
            var hunks = new List<string>();
            int a = 0, b = 0;
            while (a < n || b < m)
            {
                if (a < n && b < m && x[a] == y[b]) { a++; b++; continue; }
                int a0 = a, b0 = b;
                while ((a < n || b < m) && !(a < n && b < m && x[a] == y[b]))
                {
                    if (b >= m || (a < n && dp[a + 1, b] >= dp[a, b + 1])) a++; else b++;
                }
                string del = string.Concat(x.Skip(a0).Take(a - a0)), ins = string.Concat(y.Skip(b0).Take(b - b0));
                hunks.Add(del.Length == 0 ? "added " + ins : ins.Length == 0 ? "removed " + del : del + " → " + ins);
                if (hunks.Count > 3) return null;
            }
            return hunks.Count == 0 ? null : string.Join("; ", hunks);
        }

        /// <summary>"1 formula changed", "242 formulas changed".</summary>
        public static string Describe(DiffKind k, int count)
        {
            string s = Describe(k).ToLowerInvariant();
            if (count != 1)
            {
                int sp = s.IndexOf(' ');
                string first = sp < 0 ? s : s.Substring(0, sp);
                if (first != "added" && first != "removed" && !first.EndsWith("s")) s = first + "s" + (sp < 0 ? "" : s.Substring(sp));
            }
            return $"{count:N0} {s}";
        }

        /// <summary>
        /// Defined names that differ: (name, original refers-to or null, revised refers-to or null). Revised references
        /// are first mapped into the original's rows, so a name that only moved with its rows is not a change.
        /// </summary>
        public static List<(string Name, string A, string B)> CompareNames(IDictionary<string, string> a, IDictionary<string, string> b,
                                                                             Func<string, int, int?> otherSheetRows,
                                                                             Func<string, int, int?> otherSheetCols = null)
        {
            var list = new List<(string, string, string)>();
            foreach (var kv in a.OrderBy(k => k.Key, StringComparer.OrdinalIgnoreCase))
            {
                if (!b.TryGetValue(kv.Key, out var fb)) { list.Add((kv.Key, kv.Value, null)); continue; }
                string mapped = otherSheetRows == null ? fb : Translate(fb, 1, (sheet, row) => sheet == null ? row : otherSheetRows(sheet, row));
                if (otherSheetCols != null) mapped = TranslateCols(mapped, 1, (sheet, col) => sheet == null ? col : otherSheetCols(sheet, col));
                if (!string.Equals(kv.Value, mapped, StringComparison.OrdinalIgnoreCase)) list.Add((kv.Key, kv.Value, fb));
            }
            foreach (var kv in b.Where(k => !a.ContainsKey(k.Key)).OrderBy(k => k.Key, StringComparer.OrdinalIgnoreCase))
                list.Add((kv.Key, null, kv.Value));
            return list;
        }
    }
}
