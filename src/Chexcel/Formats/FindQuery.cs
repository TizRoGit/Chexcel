using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Chexcel.Formats
{
    public enum FindMode { Contains, WholeCell, Regex, Number }

    /// <summary>What SuperFind looks for, and how text and numbers match it (no Excel calls, so it can be tested).</summary>
    public sealed class FindQuery
    {
        public string Text { get; }
        public FindMode Mode { get; }
        public bool MatchCase { get; }
        /// <summary>Why the query can't be used (bad pattern or number), else null.</summary>
        public string Error { get; }

        private readonly Regex _regex;
        private readonly double _lo = double.NegativeInfinity, _hi = double.PositiveInfinity;
        private readonly bool _loOpen, _hiOpen;

        public FindQuery(string text, FindMode mode, bool matchCase)
        {
            Text = text ?? "";
            Mode = mode;
            MatchCase = matchCase;
            if (Text.Length == 0) { Error = "Type what to find."; return; }
            var options = RegexOptions.CultureInvariant | (matchCase ? RegexOptions.None : RegexOptions.IgnoreCase);
            try
            {
                switch (mode)
                {
                    case FindMode.Contains: _regex = new Regex(Regex.Escape(Text), options); break;
                    case FindMode.WholeCell: _regex = new Regex("^" + Regex.Escape(Text) + "$", options); break;
                    case FindMode.Regex: _regex = new Regex(Text, options, TimeSpan.FromMilliseconds(200)); break;
                    case FindMode.Number: if (!ParseRange(Text, out _lo, out _hi, out _loOpen, out _hiOpen)) Error = "Use a number or a range: 1000, >500, <=0, 100..200, 5%."; break;
                }
            }
            catch (ArgumentException ex) { Error = "Not a valid pattern: " + ex.Message; }
        }

        public bool IsNumeric => Mode == FindMode.Number;

        public bool MatchText(string s)
        {
            if (Error != null || s == null || _regex == null) return false;
            try { return _regex.IsMatch(s); }
            catch (RegexMatchTimeoutException) { return false; }
        }

        public bool MatchNumber(double d)
        {
            if (Error != null || !IsNumeric) return false;
            bool above = _loOpen ? d > _lo : d >= _lo || Near(d, _lo);
            bool below = _hiOpen ? d < _hi : d <= _hi || Near(d, _hi);
            return above && below;
        }

        private static bool Near(double a, double b) => !double.IsInfinity(b) && Math.Abs(a - b) <= 1e-9 * Math.Max(1, Math.Abs(b));

        /// <summary>The text with every match replaced (regex mode allows $1 groups). Unchanged when nothing matches.</summary>
        public string Replace(string s, string with)
        {
            if (Error != null || s == null || _regex == null) return s;
            with = with ?? "";
            if (Mode != FindMode.Regex) with = with.Replace("$", "$$");
            try { return _regex.Replace(s, with); }
            catch (RegexMatchTimeoutException) { return s; }   // a pattern too slow on this text: leave it unchanged
        }

        /// <summary>"1000", "=1000", ">500", ">=500", "<0", "<=0", "100..200", "100 to 200", "5%" (= 0.05).</summary>
        internal static bool ParseRange(string text, out double lo, out double hi, out bool loOpen, out bool hiOpen)
        {
            lo = double.NegativeInfinity; hi = double.PositiveInfinity; loOpen = hiOpen = false;
            string t = text.Trim();
            var m = Regex.Match(t, @"^(.+?)\s*(?:\.\.|\bto\b|–)\s*(.+)$", RegexOptions.IgnoreCase);
            if (m.Success && Number(m.Groups[1].Value, out var a) && Number(m.Groups[2].Value, out var b))
            {
                lo = Math.Min(a, b); hi = Math.Max(a, b);
                return true;
            }
            foreach (var op in new[] { ">=", "<=", "<>", ">", "<", "=" })
            {
                if (!t.StartsWith(op, StringComparison.Ordinal)) continue;
                if (!Number(t.Substring(op.Length), out var v)) return false;
                switch (op)
                {
                    case ">=": lo = v; break;
                    case "<=": hi = v; break;
                    case ">": lo = v; loOpen = true; break;
                    case "<": hi = v; hiOpen = true; break;
                    case "=": lo = hi = v; break;
                    default: return false;   // <> is not a range
                }
                return true;
            }
            if (!Number(t, out var x)) return false;
            lo = hi = x;
            return true;
        }

        internal static bool Number(string s, out double v)
        {
            s = s.Trim().Replace(",", "").Replace("£", "").Replace("$", "").Replace("€", "");
            bool pct = s.EndsWith("%", StringComparison.Ordinal);
            if (pct) s = s.Substring(0, s.Length - 1).Trim();
            if (s.StartsWith("(", StringComparison.Ordinal) && s.EndsWith(")", StringComparison.Ordinal)) s = "-" + s.Substring(1, s.Length - 2);
            if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return false;
            if (pct) v /= 100;
            return true;
        }
    }
}
