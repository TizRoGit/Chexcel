using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Chexcel.Formula;
using Chexcel.Mapping;

namespace Chexcel.Export
{
    /// <summary>How much of the calculated and typed values the export includes.</summary>
    public enum ValueDetail { None, Summary, All }

    public sealed class AiExportOptions
    {
        public ValueDetail Values = ValueDetail.Summary;
        public bool Flags = true;
        /// <summary>In Summary, formula blocks up to this many cells list every value.</summary>
        public int ListAllUpTo = 12;
        /// <summary>Typed-in data blocks at least this big (and tall) are summarised in Summary.</summary>
        public int DataBlockMinCells = 60, DataBlockMinRows = 6;
        public int SampleRows = 3;
        public int MaxFlagsPerKind = 200;
    }

    /// <summary>An error value (#N/A, #DIV/0!…), typed in or calculated.</summary>
    public sealed class ErrorValue
    {
        public readonly string Text;
        public ErrorValue(string text) { Text = text; }
        public override string ToString() => Text;

        /// <summary>Excel's COM error codes (CVErr 2000 + n) → text.</summary>
        public static ErrorValue FromCom(int code)
        {
            switch (code + 2146826288 + 2000)
            {
                case 2000: return new ErrorValue("#NULL!");
                case 2007: return new ErrorValue("#DIV/0!");
                case 2015: return new ErrorValue("#VALUE!");
                case 2023: return new ErrorValue("#REF!");
                case 2029: return new ErrorValue("#NAME?");
                case 2036: return new ErrorValue("#NUM!");
                case 2042: return new ErrorValue("#N/A");
                case 2043: return new ErrorValue("#GETTING_DATA");
                case 2045: return new ErrorValue("#SPILL!");
                case 2046: return new ErrorValue("#CONNECT!");
                case 2047: return new ErrorValue("#BLOCKED!");
                case 2048: return new ErrorValue("#UNKNOWN!");
                case 2049: return new ErrorValue("#FIELD!");
                case 2050: return new ErrorValue("#CALC!");
                default: return new ErrorValue("#ERROR");
            }
        }
    }

    /// <summary>One sheet as read from Excel. Grids are indexed [row, col] from their lower bounds (COM arrays start at 1).</summary>
    public sealed class AiSheet
    {
        public string Name;
        public string Visibility = "visible";
        /// <summary>Sheet row and column of the grids' first element.</summary>
        public int Row0 = 1, Col0 = 1;
        /// <summary>Value2 per cell: double, string, bool, ErrorValue (or the COM int error code), or null.</summary>
        public object[,] Values;
        /// <summary>A1 formula per cell ("=…"), or anything else for non-formula cells.</summary>
        public object[,] Formulas;
        /// <summary>R1C1 formula per cell; copies of one formula share the same text.</summary>
        public object[,] R1C1;
        /// <summary>Number format of a sheet cell (row, col), or null when not known. Called sparingly.</summary>
        public Func<int, int, string> NumberFormat;
        /// <summary>Whether any formula or name uses the sheet cell (row, col); null when not known.</summary>
        public Func<int, int, bool> IsReferenced;
        public ISet<int> HiddenRows, HiddenCols;
        /// <summary>Why the sheet's cells are not listed (e.g. too large), or null.</summary>
        public string SkippedBecause;
        /// <summary>Flags worked out outside the engine (circular references, references to empty cells…), by kind.</summary>
        public readonly List<(string Kind, string Text)> ExtraFlags = new List<(string, string)>();
        /// <summary>Dynamic-array formulas: the anchor cell and the range it spills over (sheet rows and columns).</summary>
        public readonly List<(int Row, int Col, int R1, int C1, int R2, int C2)> Spills = new List<(int, int, int, int, int, int)>();
    }

    public sealed class AiWorkbook
    {
        public string Name, Path, Calculation, Scope, Producer;
        public DateTime When = DateTime.Now;
        public readonly List<AiSheet> Sheets = new List<AiSheet>();
        public readonly List<string> Names = new List<string>();
        public readonly List<string> Tables = new List<string>();
        public readonly List<string> ExternalLinks = new List<string>();
    }

    /// <summary>
    /// Writes a workbook as one Markdown file for an LLM to review. Deliberately mechanical: every non-empty cell is
    /// represented in reading order, copied formulas are shown once per block, and nothing about labels, units or
    /// layout is guessed (the LLM reads the text cells itself). Flags are facts Chexcel can check exactly.
    /// </summary>
    public static class AiExport
    {
        private const int Empty = 0, Text = 1, Number = 2, Bool = 3, Err = 4, Formula = 5, Spilled = 6;

        public static string Write(AiWorkbook wb, AiExportOptions o)
        {
            o = o ?? new AiExportOptions();
            var body = new StringBuilder();
            var flags = new Dictionary<string, List<string>>();
            var stats = new List<string>();
            foreach (var s in wb.Sheets) stats.Add(WriteSheet(s, o, body, flags));

            var x = new StringBuilder();
            x.AppendLine($"# Spreadsheet for review: {wb.Name}");
            x.AppendLine();
            x.AppendLine($"Exported by {wb.Producer ?? "Chexcel"} on {wb.When:yyyy-MM-dd HH:mm}. Scope: {wb.Scope ?? "whole workbook"}. " +
                         $"Values: {o.Values.ToString().ToLowerInvariant()}. Size: about {{TOKENS}} tokens.");
            x.AppendLine();
            x.AppendLine("## How to read this file");
            x.AppendLine();
            x.AppendLine("- Sheets are listed in workbook order, and cells in reading order (row by row, left to right). Each line starts with the cell or range address; a blank line separates rows.");
            x.AppendLine("- Text is in double quotes. Numbers are the stored values, not as displayed; `[…]` after a value is its number format when not General (so 0.04 `[0.0%]` displays as 4.0%). Dates are stored as serial numbers; the date is added in brackets.");
            x.AppendLine("- A formula copied over a range is shown once: the range, then the formula as written in its first (top-left) cell. Relative references shift across the range in the usual way. Cells inside the range that hold something else are listed on their own lines.");
            x.AppendLine("- `→` introduces calculated values. `×n` marks n neighbouring cells holding the same text or number.");
            x.AppendLine("- Large blocks of typed-in data are summarised with their first and last rows (values: summary), or listed in full (values: all).");
            x.AppendLine("- The Flags section at the end lists mechanical observations made by Chexcel. They are facts to check, not conclusions: some will be deliberate.");
            x.AppendLine("- Chexcel does not interpret labels, units or layout. Read them from the text cells.");
            x.AppendLine();
            x.AppendLine("## Suggested prompt");
            x.AppendLine();
            x.AppendLine("> You are reviewing the spreadsheet in this file. Using only this file:");
            x.AppendLine("> 1. Describe what the workbook does, its main inputs and outputs, and how the sheets feed each other.");
            x.AppendLine("> 2. Check the logic for errors and inconsistencies: formulas that break the pattern of their neighbours, typed-in values where formulas are expected, wrong or missing references, sign and unit mistakes, and risky constructs. Use the Flags section as a starting point, but confirm each one against the cells.");
            x.AppendLine("> 3. For each issue, give the cell references (Sheet!Cell), what is wrong, its effect on the results, and a suggested fix.");
            x.AppendLine("> 4. Say what you could not check from this file.");
            x.AppendLine();
            x.AppendLine("## Workbook");
            x.AppendLine();
            x.AppendLine($"- File: {wb.Path ?? wb.Name}");
            if (!string.IsNullOrEmpty(wb.Calculation)) x.AppendLine($"- Calculation: {wb.Calculation}");
            x.AppendLine($"- Sheets ({wb.Sheets.Count}):");
            foreach (var st in stats) x.AppendLine("  - " + st);
            x.AppendLine(wb.Names.Count == 0 ? "- Defined names: none" : $"- Defined names ({wb.Names.Count}):");
            foreach (var n in wb.Names) x.AppendLine("  - " + n);
            x.AppendLine(wb.Tables.Count == 0 ? "- Tables: none" : $"- Tables ({wb.Tables.Count}):");
            foreach (var t in wb.Tables) x.AppendLine("  - " + t);
            x.AppendLine(wb.ExternalLinks.Count == 0 ? "- Links to other workbooks: none" : $"- Links to other workbooks ({wb.ExternalLinks.Count}):");
            foreach (var l in wb.ExternalLinks) x.AppendLine("  - " + l);
            x.Append(body);

            if (o.Flags)
            {
                x.AppendLine();
                x.AppendLine("## Flags");
                x.AppendLine();
                x.AppendLine("Mechanical observations by Chexcel, for the reviewer to confirm. Some will be deliberate.");
                if (flags.Count == 0) { x.AppendLine(); x.AppendLine("None."); }
                foreach (var kind in FlagOrder.Concat(flags.Keys.Except(FlagOrder)).Where(flags.ContainsKey))
                {
                    var list = flags[kind];
                    x.AppendLine();
                    x.AppendLine($"### {kind} ({list.Count})");
                    x.AppendLine();
                    foreach (var line in list.Take(o.MaxFlagsPerKind)) x.AppendLine("- " + line);
                    if (list.Count > o.MaxFlagsPerKind) x.AppendLine($"- … and {list.Count - o.MaxFlagsPerKind:N0} more");
                }
            }
            string text = x.ToString();
            return text.Replace("{TOKENS}", EstimateTokens(text).ToString("N0", CultureInfo.InvariantCulture));
        }

        /// <summary>Rough token count (about four characters per token for this kind of text).</summary>
        public static int EstimateTokens(string text) => (text?.Length ?? 0) / 4;

        public const string FlagBreaks = "Cells that differ from their neighbours on both sides";
        public const string FlagHardcoded = "Numbers typed into formulas";
        public const string FlagErrors = "Error values";
        public const string FlagCatch = "Formulas that catch errors";
        public const string FlagVolatile = "Volatile or run-time references";
        public const string FlagEmptyRefs = "References to empty cells";
        public const string FlagUnused = "Typed-in numbers no formula uses";
        public const string FlagHidden = "Hidden rows, columns and sheets with content";
        public const string FlagCircular = "Circular references";
        private static readonly string[] FlagOrder =
            { FlagBreaks, FlagHardcoded, FlagErrors, FlagEmptyRefs, FlagCircular, FlagCatch, FlagVolatile, FlagUnused, FlagHidden };

        private static readonly Regex CatchRx = new Regex(@"\b(IFERROR|IFNA|ISERROR|ISERR|ISNA)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex VolatileRx = new Regex(@"\b(OFFSET|INDIRECT|TODAY|NOW|RAND|RANDBETWEEN|RANDARRAY|CELL|INFO)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private sealed class Block
        {
            public string Key;
            public readonly List<(int R, int C)> Cells = new List<(int, int)>();
            public int MinR = int.MaxValue, MaxR, MinC = int.MaxValue, MaxC;
            public (int R, int C) First;
            public void Add(int r, int c)
            {
                Cells.Add((r, c));
                if (r < MinR || (r == MinR && c < First.C)) First = (r, c);
                MinR = Math.Min(MinR, r); MaxR = Math.Max(MaxR, r); MinC = Math.Min(MinC, c); MaxC = Math.Max(MaxC, c);
            }
        }

        private static string WriteSheet(AiSheet s, AiExportOptions o, StringBuilder x, Dictionary<string, List<string>> flags)
        {
            void Flag(string kind, string text)
            {
                if (!o.Flags) return;
                if (!flags.TryGetValue(kind, out var l)) flags[kind] = l = new List<string>();
                l.Add(text);
            }
            foreach (var (fk, ft) in s.ExtraFlags) Flag(fk, ft);

            x.AppendLine();
            x.AppendLine($"## Sheet: {s.Name}" + (s.Visibility != "visible" ? $" ({s.Visibility})" : ""));
            x.AppendLine();
            if (s.SkippedBecause != null || s.Values == null)
            {
                x.AppendLine($"Cells not listed: {s.SkippedBecause ?? "no data"}.");
                return $"{s.Name}: not listed ({s.SkippedBecause ?? "no data"})";
            }
            if (s.Visibility != "visible") Flag(FlagHidden, $"The sheet {SheetRef(s.Name)} is {s.Visibility}.");

            int lb0 = s.Values.GetLowerBound(0), lb1 = s.Values.GetLowerBound(1);
            int n = s.Values.GetLength(0), m = s.Values.GetLength(1);
            int fb0 = s.Formulas?.GetLowerBound(0) ?? 0, fb1 = s.Formulas?.GetLowerBound(1) ?? 0;
            int rb0 = s.R1C1?.GetLowerBound(0) ?? 0, rb1 = s.R1C1?.GetLowerBound(1) ?? 0;
            object V(int i, int j) => Norm(s.Values[lb0 + i, lb1 + j]);
            string F(int i, int j) => s.Formulas?[fb0 + i, fb1 + j] as string;
            string K(int i, int j) => s.R1C1?[rb0 + i, rb1 + j] as string ?? F(i, j);
            string A(int i, int j) => A1Area.ColumnName(s.Col0 + j) + (s.Row0 + i);
            string Rng(int i1, int j1, int i2, int j2) => i1 == i2 && j1 == j2 ? A(i1, j1) : A(i1, j1) + ":" + A(i2, j2);
            string sn = SheetRef(s.Name);
            string Q(int i, int j) => sn + "!" + A(i, j);

            var kind = new byte[n, m];
            int formulas = 0, texts = 0, numbers = 0, others = 0;
            for (int i = 0; i < n; i++)
                for (int j = 0; j < m; j++)
                {
                    var f = F(i, j);
                    var v = V(i, j);
                    byte k = f != null && f.Length > 1 && f[0] == '=' ? (byte)Formula
                           : v == null || (v is string t0 && t0.Length == 0) ? (byte)Empty
                           : v is string ? (byte)Text : v is double ? (byte)Number : v is bool ? (byte)Bool : (byte)Err;
                    kind[i, j] = k;
                    if (k == Formula) formulas++; else if (k == Text) texts++; else if (k == Number) numbers++; else if (k != Empty) others++;
                }

            // Cells a dynamic-array formula spills over: shown with that formula, not as typed-in values.
            var spillAt = new Dictionary<(int, int), (int R1, int C1, int R2, int C2)>();
            foreach (var sp in s.Spills)
            {
                int ai = sp.Row - s.Row0, aj = sp.Col - s.Col0;
                if (ai < 0 || aj < 0 || ai >= n || aj >= m || kind[ai, aj] != Formula) continue;
                var box = (R1: Math.Max(0, sp.R1 - s.Row0), C1: Math.Max(0, sp.C1 - s.Col0), R2: Math.Min(n - 1, sp.R2 - s.Row0), C2: Math.Min(m - 1, sp.C2 - s.Col0));
                spillAt[(ai, aj)] = box;
                for (int i = box.R1; i <= box.R2; i++)
                    for (int j = box.C1; j <= box.C2; j++)
                    {
                        if ((i, j) == (ai, aj) || kind[i, j] == Formula || kind[i, j] == Spilled) continue;
                        if (kind[i, j] == Text) texts--; else if (kind[i, j] == Number) numbers--; else if (kind[i, j] != Empty) others--;
                        kind[i, j] = Spilled;
                    }
            }

            // ---- copied-formula blocks: connected cells (side by side or one above the other) with the same R1C1 ----
            var blockOf = new int[n, m];
            var blocks = new List<Block> { null };
            var queue = new Queue<(int, int)>();
            for (int i = 0; i < n; i++)
                for (int j = 0; j < m; j++)
                {
                    if (kind[i, j] != Formula || blockOf[i, j] != 0) continue;
                    var b = new Block { Key = K(i, j) };
                    blocks.Add(b);
                    int id = blocks.Count - 1;
                    blockOf[i, j] = id; queue.Enqueue((i, j));
                    while (queue.Count > 0)
                    {
                        var (r, c) = queue.Dequeue();
                        b.Add(r, c);
                        foreach (var (dr, dc) in Steps)
                        {
                            int rr = r + dr, cc = c + dc;
                            if (rr < 0 || cc < 0 || rr >= n || cc >= m || blockOf[rr, cc] != 0 || kind[rr, cc] != Formula) continue;
                            if (!string.Equals(K(rr, cc), b.Key, StringComparison.Ordinal)) continue;
                            blockOf[rr, cc] = id; queue.Enqueue((rr, cc));
                        }
                    }
                }

            // ---- typed-in data blocks: big connected areas of constants that are mostly numbers ----
            var dataOf = new int[n, m];
            var data = new List<Block> { null };
            {
                var seen = new bool[n, m];
                for (int i = 0; i < n; i++)
                    for (int j = 0; j < m; j++)
                    {
                        if (seen[i, j] || kind[i, j] == Empty || kind[i, j] == Formula || kind[i, j] == Spilled) continue;
                        var b = new Block();
                        int nums = 0;
                        seen[i, j] = true; queue.Enqueue((i, j));
                        while (queue.Count > 0)
                        {
                            var (r, c) = queue.Dequeue();
                            b.Add(r, c);
                            if (kind[r, c] == Number) nums++;
                            foreach (var (dr, dc) in Steps)
                            {
                                int rr = r + dr, cc = c + dc;
                                if (rr < 0 || cc < 0 || rr >= n || cc >= m || seen[rr, cc] || kind[rr, cc] == Empty || kind[rr, cc] == Formula || kind[rr, cc] == Spilled) continue;
                                seen[rr, cc] = true; queue.Enqueue((rr, cc));
                            }
                        }
                        bool big = b.Cells.Count >= o.DataBlockMinCells && b.MaxR - b.MinR + 1 >= o.DataBlockMinRows && b.MaxC > b.MinC
                                   && nums * 10 >= b.Cells.Count * 3;
                        if (!big) continue;
                        data.Add(b);
                        foreach (var (r, c) in b.Cells) dataOf[r, c] = data.Count - 1;
                    }
            }

            // ---- listing, in reading order ----
            var done = new bool[n, m];
            int lastRow = -1;
            void Line(int row, string text)
            {
                if (lastRow >= 0 && row != lastRow) x.AppendLine();
                lastRow = row;
                x.AppendLine(text);
            }
            for (int i = 0; i < n; i++)
                for (int j = 0; j < m; j++)
                {
                    if (done[i, j] || kind[i, j] == Empty || kind[i, j] == Spilled) continue;
                    if (kind[i, j] == Formula)
                    {
                        var b = blocks[blockOf[i, j]];
                        foreach (var (r, c) in b.Cells) done[r, c] = true;
                        Line(i, BlockText(b));
                        continue;
                    }
                    if (dataOf[i, j] != 0)
                    {
                        var b = data[dataOf[i, j]];
                        foreach (var (r, c) in b.Cells) done[r, c] = true;
                        Line(i, DataText(b));
                        continue;
                    }
                    // A run of neighbouring cells with the same constant (down or across), else the cell alone.
                    int down = 1, across = 1;
                    while (i + down < n && !done[i + down, j] && dataOf[i + down, j] == 0 && SameConst(i, j, i + down, j)) down++;
                    while (j + across < m && !done[i, j + across] && dataOf[i, j + across] == 0 && SameConst(i, j, i, j + across)) across++;
                    if (down >= 3 && down >= across)
                    {
                        for (int r = i; r < i + down; r++) done[r, j] = true;
                        Line(i, $"{Rng(i, j, i + down - 1, j)}: {Const(i, j)} ×{down}");
                    }
                    else if (across >= 3)
                    {
                        for (int c = j; c < j + across; c++) done[i, c] = true;
                        Line(i, $"{Rng(i, j, i, j + across - 1)}: {Const(i, j)} ×{across}");
                    }
                    else
                    {
                        done[i, j] = true;
                        Line(i, $"{A(i, j)}: {Const(i, j)}");
                    }
                }
            if (formulas + texts + numbers + others == 0) x.AppendLine("(empty)");

            // ---- flags ----
            if (o.Flags)
            {
                // A non-empty cell whose neighbours on both sides (left and right, or above and below) hold the same
                // formula as each other, while this cell holds something else.
                for (int i = 0; i < n; i++)
                    for (int j = 0; j < m; j++)
                    {
                        if (kind[i, j] == Empty || kind[i, j] == Spilled) continue;
                        string why = null;
                        // A formula that matches a neighbour in one direction follows its own row (or column): the
                        // other direction is not checked (rows above and below often share a formula by chance).
                        bool SameAs(int ii, int jj) => ii >= 0 && jj >= 0 && ii < n && jj < m && kind[ii, jj] == Formula
                                                       && string.Equals(K(ii, jj), K(i, j), StringComparison.Ordinal);
                        bool rowMatch = kind[i, j] == Formula && (SameAs(i, j - 1) || SameAs(i, j + 1));
                        bool colMatch = kind[i, j] == Formula && (SameAs(i - 1, j) || SameAs(i + 1, j));
                        foreach (var (di, dj, side) in new[] { (0, 1, "either side"), (1, 0, "above and below") })
                        {
                            int i1 = i - di, j1 = j - dj, i2 = i + di, j2 = j + dj;
                            if (i1 < 0 || j1 < 0 || i2 >= n || j2 >= m) continue;
                            if (di == 1 ? rowMatch : colMatch) continue;
                            if (kind[i1, j1] != Formula || kind[i2, j2] != Formula) continue;
                            string k1 = K(i1, j1);
                            if (!string.Equals(k1, K(i2, j2), StringComparison.Ordinal)) continue;
                            if (kind[i, j] == Formula && string.Equals(K(i, j), k1, StringComparison.Ordinal)) continue;
                            string what = kind[i, j] == Formula ? $"holds {F(i, j)}" : $"holds the typed-in value {Const(i, j)}";
                            why = $"{Q(i, j)} {what}, but {A(i1, j1)} and {A(i2, j2)} {side} share a formula ({A(i1, j1)}: {F(i1, j1)}).";
                            break;
                        }
                        if (why != null) Flag(FlagBreaks, why);
                    }

                foreach (var b in blocks.Skip(1))
                {
                    string f = F(b.First.R, b.First.C), where = sn + "!" + BlockRange(b);
                    var nums = SafeHardcoded(f);
                    if (nums.Count > 0) Flag(FlagHardcoded, $"{where}: {string.Join(", ", nums)} in {f}");
                    var m1 = CatchRx.Matches(f).Cast<Match>().Select(mm => mm.Groups[1].Value.ToUpperInvariant()).Distinct().ToList();
                    if (m1.Count > 0) Flag(FlagCatch, $"{where}: {string.Join(", ", m1)} in {f}");
                    var m2 = VolatileRx.Matches(f).Cast<Match>().Select(mm => mm.Groups[1].Value.ToUpperInvariant()).Distinct().ToList();
                    if (m2.Count > 0) Flag(FlagVolatile, $"{where}: {string.Join(", ", m2)} in {f}");
                    var errs = b.Cells.Where(c => V(c.R, c.C) is ErrorValue).ToList();
                    if (errs.Count > 0)
                    {
                        var byText = errs.GroupBy(c => ((ErrorValue)V(c.R, c.C)).Text)
                                         .Select(g => $"{g.Key} in {Cells(g.Select(c => A(c.R, c.C)).ToList())}");
                        Flag(FlagErrors, $"{where} ({f}): {string.Join("; ", byText)}");
                    }
                }
                for (int i = 0; i < n; i++)
                    for (int j = 0; j < m; j++)
                        if (kind[i, j] == Err) Flag(FlagErrors, $"{Q(i, j)}: typed-in {V(i, j)}");

                if (s.IsReferenced != null)
                {
                    // Per row, runs of typed-in numbers nothing uses; data blocks as one line each.
                    var perData = new Dictionary<int, int>();
                    for (int i = 0; i < n; i++)
                    {
                        int j = 0;
                        while (j < m)
                        {
                            bool Unused(int c) => kind[i, c] == Number && !s.IsReferenced(s.Row0 + i, s.Col0 + c);
                            if (!Unused(j)) { j++; continue; }
                            if (dataOf[i, j] != 0) { perData[dataOf[i, j]] = perData.TryGetValue(dataOf[i, j], out var k0) ? k0 + 1 : 1; j++; continue; }
                            int k = j;
                            while (k + 1 < m && Unused(k + 1) && dataOf[i, k + 1] == 0) k++;
                            Flag(FlagUnused, $"{sn}!{Rng(i, j, i, k)}: {(k == j ? Const(i, j) : $"{k - j + 1} numbers")}");
                            j = k + 1;
                        }
                    }
                    foreach (var kv in perData)
                        Flag(FlagUnused, $"{sn}!{BlockRange(data[kv.Key])} (typed-in data): {kv.Value:N0} numbers");
                }

                if (s.HiddenRows != null && s.HiddenRows.Count > 0)
                {
                    var rows = Enumerable.Range(0, n).Where(i => s.HiddenRows.Contains(s.Row0 + i) && Enumerable.Range(0, m).Any(j => kind[i, j] != Empty))
                                         .Select(i => s.Row0 + i).ToList();
                    if (rows.Count > 0) Flag(FlagHidden, $"{sn}: hidden rows with content: {Spans(rows, r => r.ToString())}");
                }
                if (s.HiddenCols != null && s.HiddenCols.Count > 0)
                {
                    var cols = Enumerable.Range(0, m).Where(j => s.HiddenCols.Contains(s.Col0 + j) && Enumerable.Range(0, n).Any(i => kind[i, j] != Empty))
                                         .Select(j => s.Col0 + j).ToList();
                    if (cols.Count > 0) Flag(FlagHidden, $"{sn}: hidden columns with content: {Spans(cols, A1Area.ColumnName)}");
                }
            }

            int blockCount = blocks.Count - 1;
            string used = n * m == 0 ? "empty" : Rng(0, 0, n - 1, m - 1);
            return $"{s.Name}{(s.Visibility != "visible" ? $" ({s.Visibility})" : "")}: used range {used}; " +
                   $"{Count(formulas, "formula")} in {Count(blockCount, "block")}, {Count(numbers, "typed-in number")}, {Count(texts, "text cell")}" +
                   (others > 0 ? $", {Count(others, "other value")}" : "");

            // ---------- local helpers ----------
            bool SameConst(int i1, int j1, int i2, int j2)
            {
                if (kind[i1, j1] != kind[i2, j2] || kind[i1, j1] == Formula || kind[i1, j1] == Empty) return false;
                return Equals(V(i1, j1), V(i2, j2)) || (V(i1, j1) is ErrorValue e1 && V(i2, j2) is ErrorValue e2 && e1.Text == e2.Text);
            }

            string Fmt(int i, int j)
            {
                if (s.NumberFormat == null) return null;
                string f = null;
                try { f = s.NumberFormat(s.Row0 + i, s.Col0 + j); } catch { }
                return string.IsNullOrEmpty(f) || f == "General" ? null : f;
            }

            string Show(object v, string fmt)
            {
                switch (v)
                {
                    case null: return "(empty)";
                    case string t: return "\"" + t.Replace("\"", "\"\"").Replace("\r", "").Replace("\n", "\\n") + "\"";
                    case double d:
                        string num = Num(d);
                        if (fmt != null && IsDateFormat(fmt) && d > 0 && d < 2958466)
                        {
                            try
                            {
                                var dt = DateTime.FromOADate(d);
                                num += dt.TimeOfDay == TimeSpan.Zero ? $" ({dt:yyyy-MM-dd})" : $" ({dt:yyyy-MM-dd HH:mm})";
                            }
                            catch { }
                        }
                        return num;
                    case bool b: return b ? "TRUE" : "FALSE";
                    default: return v.ToString();
                }
            }

            string Const(int i, int j)
            {
                var v = V(i, j);
                string fmt = v is double ? Fmt(i, j) : null;
                return Show(v, fmt) + (fmt != null ? $" [{fmt}]" : "");
            }

            string BlockRange(Block b) => Rng(b.MinR, b.MinC, b.MaxR, b.MaxC);

            string BlockText(Block b)
            {
                var (fi, fj) = b.First;
                string f = F(fi, fj);
                string fmt = Fmt(fi, fj);
                string fmtText = fmt != null ? $" [{fmt}]" : "";
                if (b.Cells.Count == 1 && spillAt.TryGetValue((fi, fj), out var sp))
                {
                    var spilled = new List<(int R, int C)>();
                    for (int r = sp.R1; r <= sp.R2; r++) for (int c = sp.C1; c <= sp.C2; c++) spilled.Add((r, c));
                    string head = $"{A(fi, fj)}: {f}{fmtText} (spills over {Rng(sp.R1, sp.C1, sp.R2, sp.C2)})";
                    return o.Values == ValueDetail.None ? head : head + "\n  → " + ValueList(spilled, fmt);
                }
                if (b.Cells.Count == 1)
                    return o.Values == ValueDetail.None ? $"{A(fi, fj)}: {f}{fmtText}" : $"{A(fi, fj)}: {f} → {Show(V(fi, fj), fmt)}{fmtText}";

                int area = (b.MaxR - b.MinR + 1) * (b.MaxC - b.MinC + 1);
                string shape = $"{b.Cells.Count:N0} cells";
                if (area != b.Cells.Count)
                {
                    var inBlock = new HashSet<(int, int)>(b.Cells);
                    var holes = new List<string>();
                    for (int r = b.MinR; r <= b.MaxR && holes.Count <= 8; r++)
                        for (int c = b.MinC; c <= b.MaxC && holes.Count <= 8; c++)
                            if (!inBlock.Contains((r, c))) holes.Add(A(r, c));
                    shape += area - b.Cells.Count <= 8 ? $"; not {string.Join(", ", holes)}" : $"; {area - b.Cells.Count:N0} cells in the range are not part of it";
                }
                var sb = new StringBuilder($"{BlockRange(b)} ({shape}): {f}{fmtText}");
                if (o.Values == ValueDetail.None) return sb.ToString();
                sb.Append("\n  → " + ValueList(b.Cells, fmt));
                return sb.ToString();
            }

            // Values of a block's cells in reading order: all of them (small blocks, or values: all), else a sample.
            string ValueList(List<(int R, int C)> list, string fmt)
            {
                var cells = list.OrderBy(c => c.R).ThenBy(c => c.C).ToList();
                if (o.Values == ValueDetail.All || cells.Count <= o.ListAllUpTo)
                    return string.Join(" | ", cells.Select(c => $"{A(c.R, c.C)} {Show(V(c.R, c.C), fmt)}"));
                var nums = cells.Select(c => V(c.R, c.C)).OfType<double>().ToList();
                var errs = cells.Select(c => V(c.R, c.C)).OfType<ErrorValue>().GroupBy(e => e.Text).Select(g => $"{g.Count():N0} {g.Key}");
                var parts = new List<string>();
                if (nums.Count > 0) parts.Add($"min {Num(nums.Min())}, max {Num(nums.Max())}");
                parts.AddRange(errs);
                string text = string.Join(" | ", cells.Take(4).Select(c => $"{A(c.R, c.C)} {Show(V(c.R, c.C), fmt)}")) + " | … | " +
                              string.Join(" | ", cells.Skip(cells.Count - 2).Select(c => $"{A(c.R, c.C)} {Show(V(c.R, c.C), fmt)}"));
                return parts.Count > 0 ? text + $"  ({string.Join("; ", parts)})" : text;
            }

            string DataText(Block b)
            {
                int rows = b.MaxR - b.MinR + 1, cols = b.MaxC - b.MinC + 1;
                var inBlock = new HashSet<(int, int)>(b.Cells);
                var sb = new StringBuilder($"{BlockRange(b)}: typed-in data, {rows:N0} rows × {cols:N0} columns ({b.Cells.Count:N0} cells)");
                // Per column: what it holds (mechanical: types, ranges, the format of its first number).
                var colLines = new List<string>();
                for (int c = b.MinC; c <= b.MaxC; c++)
                {
                    var vals = Enumerable.Range(b.MinR, rows).Where(r => inBlock.Contains((r, c))).Select(r => (r, v: V(r, c))).ToList();
                    var nums = vals.Where(t => t.v is double).ToList();
                    int txt = vals.Count(t => t.v is string);
                    var bits = new List<string>();
                    if (nums.Count > 0)
                    {
                        string fmt = Fmt(nums[0].r, c);
                        bits.Add($"{nums.Count:N0} numbers {Show(nums.Min(t => (double)t.v), fmt)} to {Show(nums.Max(t => (double)t.v), fmt)}, total {Num(nums.Sum(t => (double)t.v))}" + (fmt != null ? $" [{fmt}]" : ""));
                    }
                    if (txt > 0) bits.Add($"{txt:N0} text");
                    int other = vals.Count - nums.Count - txt;
                    if (other > 0) bits.Add($"{other:N0} other");
                    colLines.Add($"{A1Area.ColumnName(s.Col0 + c)}: {string.Join(", ", bits)}");
                }
                sb.Append("\n  columns: " + string.Join("; ", colLines));
                // Rows as a pipe table: all of them (values: all) or the first and last few.
                var header = "| row | " + string.Join(" | ", Enumerable.Range(b.MinC, cols).Select(c => A1Area.ColumnName(s.Col0 + c))) + " |";
                string RowLine(int r) => $"| {s.Row0 + r} | " + string.Join(" | ", Enumerable.Range(b.MinC, cols).Select(c => inBlock.Contains((r, c)) ? Show(V(r, c), null).Replace("|", "\\|") : "")) + " |";
                sb.Append("\n\n" + header + "\n|" + string.Concat(Enumerable.Repeat("---|", cols + 1)));
                int take = o.SampleRows;
                bool all = o.Values == ValueDetail.All || rows <= take * 2 + 1;
                for (int r = b.MinR; r <= b.MaxR; r++)
                {
                    if (!all && r == b.MinR + take) { sb.Append($"\n| … | {rows - take * 2:N0} rows not shown |" + string.Concat(Enumerable.Repeat(" |", Math.Max(0, cols - 1)))); r = b.MaxR - take + 1; }
                    sb.Append("\n" + RowLine(r));
                }
                sb.Append("\n");
                return sb.ToString();
            }
        }

        private static readonly (int, int)[] Steps = { (0, 1), (1, 0), (0, -1), (-1, 0) };

        private static object Norm(object v) => v is int code ? ErrorValue.FromCom(code) : v;

        private static List<string> SafeHardcoded(string formula)
        {
            try { return Classifier.HardcodedNumbers(formula); } catch { return new List<string>(); }
        }

        public static string Num(double d)
        {
            if (d == Math.Floor(d) && Math.Abs(d) < 1e15) return d.ToString("0", CultureInfo.InvariantCulture);
            return d.ToString("G10", CultureInfo.InvariantCulture);
        }

        /// <summary>A number format that shows a date or time (d, m with d or y, y, h, s outside quotes and brackets).</summary>
        public static bool IsDateFormat(string fmt)
        {
            var sb = new StringBuilder();
            bool quoted = false, bracket = false;
            foreach (char ch in fmt)
            {
                if (ch == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (ch == '[') { bracket = true; continue; }
                if (ch == ']') { bracket = false; continue; }
                if (!bracket) sb.Append(char.ToLowerInvariant(ch));
            }
            string f = sb.ToString();
            if (f.Contains("general") || f.Contains("0") || f.Contains("#")) return false;
            return f.Contains("d") || f.Contains("y") || f.Contains("h") || (f.Contains("m") && f.Contains("s"));
        }

        /// <summary>A sheet name as written before "!" in a reference: quoted when it has spaces or other characters.</summary>
        public static string SheetRef(string name) =>
            Regex.IsMatch(name ?? "", @"^[A-Za-z_][A-Za-z0-9_.]*$") && !Regex.IsMatch(name, @"^[A-Za-z]{1,3}\d+$") ? name : "'" + (name ?? "").Replace("'", "''") + "'";

        public static string Count(int k, string noun) => $"{k:N0} {noun}{(k == 1 ? "" : "s")}";

        /// <summary>"E5, F5 and 3 more".</summary>
        private static string Cells(List<string> list) =>
            list.Count <= 6 ? string.Join(", ", list) : string.Join(", ", list.Take(5)) + $" and {list.Count - 5:N0} more";

        /// <summary>Consecutive numbers as spans: "3-5, 9".</summary>
        private static string Spans(List<int> items, Func<int, string> name)
        {
            var parts = new List<string>();
            for (int k = 0; k < items.Count;)
            {
                int e = k;
                while (e + 1 < items.Count && items[e + 1] == items[e] + 1) e++;
                parts.Add(e == k ? name(items[k]) : $"{name(items[k])}-{name(items[e])}");
                k = e + 1;
            }
            return string.Join(", ", parts);
        }
    }
}
