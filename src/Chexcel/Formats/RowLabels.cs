using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace Chexcel.Formats
{
    /// <summary>What a column to the left of the numbers holds, judged from many rows of it.</summary>
    internal enum LabelColumnKind { Unknown, Empty, Data, Code, Unit, Label }

    /// <summary>
    /// Works out which columns of a sheet hold row labels, and which hold units ("£m", "MWh", "%"), tags ("Input",
    /// "Calc"), numbering ("1.2") or numbers, by looking down whole columns rather than at one cell. A unit column
    /// repeats a few short values; a label column has many different entries. A row's label is then taken from a
    /// label column, so a unit between the label and the numbers is not mistaken for the label.
    /// Pure logic (no Excel), shared by the explorer, PowerWatch, PowerFind and the audit lists.
    /// </summary>
    internal sealed class LabelProfile
    {
        private sealed class Stats
        {
            public int Texts, Numbers, UnitLike, CodeLike;
            public HashSet<string> Distinct = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public LabelColumnKind Kind;
        }

        private readonly Dictionary<int, Stats> _cols = new Dictionary<int, Stats>();

        /// <summary>The furthest a label is looked for to the left of the cell.</summary>
        public const int MaxLookLeft = 200;

        /// <summary>
        /// Builds a profile from blocks of sheet values. In each block, array column index k is sheet column
        /// <paramref name="firstCol"/> + (k − the array's lower bound). Any lower bound works (Value2 arrays are 1-based).
        /// </summary>
        public static LabelProfile Build(IEnumerable<object[,]> blocks, int firstCol)
        {
            var p = new LabelProfile();
            foreach (var b in blocks)
            {
                if (b == null) continue;
                int r0 = b.GetLowerBound(0), r1 = b.GetUpperBound(0), c0 = b.GetLowerBound(1), c1 = b.GetUpperBound(1);
                for (int c = c0; c <= c1; c++)
                {
                    int col = firstCol + (c - c0);
                    if (!p._cols.TryGetValue(col, out var s)) p._cols[col] = s = new Stats();
                    for (int r = r0; r <= r1; r++) p.Count(s, b[r, c]);
                }
            }
            p.Classify();
            return p;
        }

        private void Count(Stats s, object v)
        {
            if (v is double || v is bool) { s.Numbers++; return; }
            if (!(v is string str)) return;
            var t = str.Trim();
            if (t.Length == 0) return;
            s.Texts++;
            if (s.Distinct.Count < 5000) s.Distinct.Add(t);
            if (RowLabels.IsUnit(t)) s.UnitLike++;
            if (RowLabels.IsCode(t)) s.CodeLike++;
        }

        private void Classify()
        {
            var candidates = new List<Stats>();
            foreach (var s in _cols.Values)
            {
                if (s.Texts == 0) s.Kind = s.Numbers > 0 ? LabelColumnKind.Data : LabelColumnKind.Empty;
                else if (s.Numbers > 2 * s.Texts) s.Kind = LabelColumnKind.Data;
                else if (s.CodeLike * 10 >= s.Texts * 6) s.Kind = LabelColumnKind.Code;
                else if (s.UnitLike * 2 >= s.Texts) s.Kind = LabelColumnKind.Unit;
                else { s.Kind = LabelColumnKind.Label; candidates.Add(s); }
            }
            // A column that repeats a few values (units or tags nobody would call a label, e.g. "GBP'000", "Calc")
            // is a unit column when the sheet has a clearly richer label column.
            int richest = candidates.Count == 0 ? 0 : candidates.Max(s => s.Distinct.Count);
            foreach (var s in candidates)
            {
                bool repetitive = s.Texts >= 4 && s.Distinct.Count <= Math.Max(2, s.Texts / 3);
                if (repetitive && richest >= 2 * s.Distinct.Count && s.Distinct.Count < richest) s.Kind = LabelColumnKind.Unit;
            }
        }

        public LabelColumnKind KindOf(int col) => _cols.TryGetValue(col, out var s) ? s.Kind : LabelColumnKind.Unknown;

        private int Richness(int col) => _cols.TryGetValue(col, out var s) ? s.Distinct.Count : 0;

        /// <summary>
        /// The row label for the cell in column <paramref name="targetCol"/>, given the row's values by sheet column.
        /// Text in a label column wins (the richest one if several have text in this row, else the nearest); then the
        /// nearest other text that doesn't look like a unit or a number; then any text at all.
        /// </summary>
        public string Pick(Func<int, object> valueAt, int targetCol)
        {
            int c = PickColumn(valueAt, targetCol);
            return c > 0 ? ((string)valueAt(c)).Trim() : "";
        }

        /// <summary>The sheet column <see cref="Pick"/> takes the label from, or 0 when the row has no text to the left.</summary>
        public int PickColumn(Func<int, object> valueAt, int targetCol)
        {
            int best = 0, plain = 0, any = 0, bestScore = -1;
            for (int c = targetCol - 1; c >= 1 && c >= targetCol - MaxLookLeft; c--)
            {
                if (!(valueAt(c) is string raw)) continue;
                var t = raw.Trim();
                if (t.Length == 0) continue;
                var kind = KindOf(c);
                // A unit sitting in a label column (sheets with blocks laid out differently) is still a unit.
                if (kind == LabelColumnKind.Label && !RowLabels.IsUnit(t) && !RowLabels.IsCode(t))
                {
                    int score = Richness(c);
                    if (score > bestScore) { best = c; bestScore = score; }
                    continue;
                }
                if (kind == LabelColumnKind.Code || RowLabels.IsCode(t)) continue;
                // Text that doesn't look like a unit, even in a column that is mostly units (a block laid out differently).
                if (plain == 0 && !RowLabels.IsUnit(t)) plain = c;
                if (any == 0) any = c;
            }
            return best > 0 ? best : plain > 0 ? plain : any;
        }
    }

    internal static class RowLabels
    {
        private static readonly ConditionalWeakTable<object[,], LabelProfile> Profiles = new ConditionalWeakTable<object[,], LabelProfile>();

        /// <summary>
        /// Row label for grid[i, j] when the grid holds a whole block of a sheet (e.g. its used range): the grid's own
        /// columns are profiled (once per grid) and its columns are treated as sheet columns 1, 2, …
        /// </summary>
        public static string Find(object[,] grid, int i, int j)
        {
            if (grid == null) return "";
            var profile = Profiles.GetValue(grid, g => LabelProfile.Build(new[] { g }, 1));
            int c0 = grid.GetLowerBound(1), c1 = grid.GetUpperBound(1);
            // Array index k ↔ column (k - c0 + 1).
            return profile.Pick(col => { int k = col - 1 + c0; return k >= c0 && k <= c1 ? grid[i, k] : null; }, j - c0 + 1);
        }

        private static readonly Regex UnitWord = new Regex(
            @"^[(\[]?\s*(" +
            @"[£$€¥₹]\s*(m|k|bn|mm|'?000s?|million|thousands?)?|" +
            @"(gbp|usd|eur|aud|cad|chf|jpy|nzd|sek|nok|dkk|zar|inr|cny|sgd|hkd)\s*(m|k|bn|mm|'?000s?)?|" +
            @"%( pa| p\.a\.| of \w+)?|#|x|times|'?000s?|k|m|mm|bn|b|p|c|pence|cents?|" +
            @"flags?|dates?|days?|months?|mths?|years?|yrs?|hrs?|hours?|weeks?|fy|q|" +
            @"[kmgt]wh?p?|mva|mwac|mwdc|tonnes?|t|kt|mt|tco2e?|m3|nm3|l|litres?|bbl|mmbtu|gj|therms?|" +
            @"ratio|factor|index|check|n/?a|no\.?|count|units?|nominal|real|nom|yes/no|y/n|bool|text|" +
            @"input|inputs|calc|calcs|link|links|output|switch|scenario" +
            @")\s*[)\]]?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex Code = new Regex(
            @"^[(\[]?(\d+(\.\d+)*|[a-z]|[ivx]+)[)\].]?$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly char[] Currency = { '£', '$', '€', '¥', '₹' };

        /// <summary>A unit or tag such as "£m", "GBP'000", "p/kWh", "%", "MW", "(days)", "Input".</summary>
        internal static bool IsUnit(string t)
        {
            if (string.IsNullOrEmpty(t)) return false;
            if (!t.Any(char.IsLetter)) return true;                       // "%", "#", "£", "'000"
            if (t.Length > 16) return false;
            // Currency with a basis or year: "Real 2024 £", "£ nominal", "2024 prices £m".
            if (t.IndexOfAny(Currency) >= 0 && t.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries).Length <= 3) return true;
            if (t.Contains("'000") || t.EndsWith("000s", StringComparison.OrdinalIgnoreCase)) return true;
            if (t.IndexOf('/') > 0 && t.IndexOf(' ') < 0 && t.Length <= 12) return true;   // "£/MWh", "p/kWh", "EUR/t"
            return UnitWord.IsMatch(t);
        }

        /// <summary>Numbering such as "1", "2.3", "(a)", "iv)".</summary>
        internal static bool IsCode(string t) => !string.IsNullOrEmpty(t) && t.Length <= 12 && Code.IsMatch(t);
    }
}
