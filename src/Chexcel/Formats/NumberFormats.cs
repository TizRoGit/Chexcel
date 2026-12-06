using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Chexcel.Formats
{
    /// <summary>
    /// Number-format codes that look different but display the same. <see cref="Canonical"/> rewrites a code into one
    /// standard spelling, so two codes with the same canonical form are interchangeable. Conservative: anything
    /// that could change what a cell shows is kept as written. No Excel dependency.
    /// </summary>
    public static class NumberFormats
    {
        // Characters Excel shows literally without quotes or a backslash.
        private const string Literal = "$-+/():!^&'~{}<>= ";
        private const string DateTokens = "ymdhs";

        public static string Canonical(string code)
        {
            if (string.IsNullOrEmpty(code)) return code ?? "";
            var sections = Split(code).Select(CanonicalSection).ToList();

            // "x;-x" and "x;-x;x" display the same as "x" (a one-section format puts the minus sign on negatives and
            // uses the same section for zero).
            if (sections.Count >= 2 && sections.Count <= 3 && !HasCondition(sections[0]) && !HasColour(sections[0]) &&
                sections[1] == "-" + sections[0] && (sections.Count == 2 || sections[2] == sections[0]))
                return sections[0];
            return string.Join(";", sections);
        }

        /// <summary>True when the two codes display every value the same way.</summary>
        public static bool Same(string a, string b) => string.Equals(Canonical(a), Canonical(b), StringComparison.Ordinal);

        /// <summary>Splits on ';' outside quotes, brackets and escapes.</summary>
        private static List<string> Split(string code)
        {
            var parts = new List<string>();
            var sb = new StringBuilder();
            bool quoted = false, bracket = false;
            for (int i = 0; i < code.Length; i++)
            {
                char c = code[i];
                if (c == '\\' && !quoted && i + 1 < code.Length) { sb.Append(c).Append(code[++i]); continue; }
                if (c == '"' && !bracket) quoted = !quoted;
                else if (c == '[' && !quoted) bracket = true;
                else if (c == ']' && !quoted) bracket = false;
                if (c == ';' && !quoted && !bracket) { parts.Add(sb.ToString()); sb.Clear(); continue; }
                sb.Append(c);
            }
            parts.Add(sb.ToString());
            return parts;
        }

        private static string CanonicalSection(string s)
        {
            var sb = new StringBuilder();
            bool isDate = IsDateSection(s);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\\' && i + 1 < s.Length)
                {
                    AppendLiteral(sb, s[++i]);
                    continue;
                }
                if (c == '"')
                {
                    int end = s.IndexOf('"', i + 1);
                    if (end < 0) { sb.Append(s, i, s.Length - i); break; }
                    foreach (char q in s.Substring(i + 1, end - i - 1)) AppendLiteral(sb, q);
                    i = end;
                    continue;
                }
                if (c == '[')
                {
                    int end = s.IndexOf(']', i + 1);
                    if (end < 0) { sb.Append(s, i, s.Length - i); break; }
                    sb.Append(Bracket(s.Substring(i + 1, end - i - 1)));
                    i = end;
                    continue;
                }
                if (c == '_' || c == '*')
                {
                    // Padding / fill: the next character is part of the code.
                    sb.Append(c);
                    if (i + 1 < s.Length) sb.Append(s[++i]);
                    continue;
                }
                // AM/PM and A/P show in the case they are written: keep them.
                if (string.Compare(s, i, "AM/PM", 0, 5, StringComparison.OrdinalIgnoreCase) == 0) { sb.Append(s, i, 5); i += 4; continue; }
                if (string.Compare(s, i, "A/P", 0, 3, StringComparison.OrdinalIgnoreCase) == 0) { sb.Append(s, i, 3); i += 2; continue; }
                if (isDate && char.IsLetter(c) && DateTokens.IndexOf(char.ToLowerInvariant(c)) >= 0) { sb.Append(char.ToLowerInvariant(c)); continue; }
                if (string.Compare(s, i, "General", 0, 7, StringComparison.OrdinalIgnoreCase) == 0) { sb.Append("General"); i += 6; continue; }
                sb.Append(c);
            }
            return MergeQuotes(sb.ToString());
        }

        /// <summary>Literal characters are written as themselves when Excel allows that, else as \c (merged into "…" later).</summary>
        private static void AppendLiteral(StringBuilder sb, char c)
        {
            if (Literal.IndexOf(c) >= 0) sb.Append(c);
            else sb.Append('\u0001').Append(c); // marker: quoted literal
        }

        /// <summary>Runs of marked literals become one quoted string: "km" rather than \k\m.</summary>
        private static string MergeQuotes(string s)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] != '\u0001') { sb.Append(s[i]); continue; }
                sb.Append('"');
                while (i < s.Length && s[i] == '\u0001' && i + 1 < s.Length)
                {
                    char c = s[i + 1];
                    sb.Append(c == '"' ? "\"\"" : c.ToString());
                    i += 2;
                }
                sb.Append('"');
                i--;
            }
            return sb.ToString();
        }

        private static string Bracket(string inner)
        {
            string[] colours = { "Black", "Blue", "Cyan", "Green", "Magenta", "Red", "White", "Yellow" };
            var c = colours.FirstOrDefault(x => string.Equals(x, inner, StringComparison.OrdinalIgnoreCase));
            if (c != null) return "[" + c + "]";
            if (inner.StartsWith("color", StringComparison.OrdinalIgnoreCase)) return "[Color" + inner.Substring(5) + "]";
            // Elapsed time ([h], [mm]) is case-insensitive; locale/currency tags ([$€-809]) are kept as written.
            if (inner.Length > 0 && inner.All(ch => "hms".IndexOf(char.ToLowerInvariant(ch)) >= 0)) return "[" + inner.ToLowerInvariant() + "]";
            return "[" + inner + "]";
        }

        /// <summary>Whether a number format shows a date or time (judged by its first, positive-number section).</summary>
        public static bool IsDate(string format)
        {
            if (string.IsNullOrEmpty(format)) return false;
            bool quoted = false;
            int end = format.Length;
            for (int i = 0; i < format.Length; i++)
            {
                char c = format[i];
                if (c == '\\') { i++; continue; }
                if (c == '"') quoted = !quoted;
                else if (c == ';' && !quoted) { end = i; break; }
            }
            return IsDateSection(format.Substring(0, end));
        }

        private static bool IsDateSection(string s)
        {
            bool quoted = false;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\\') { i++; continue; }
                if (c == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (c == '[') { int e = s.IndexOf(']', i); if (e < 0) break; i = e; continue; }
                if (c == '_' || c == '*') { i++; continue; }
                if (string.Compare(s, i, "General", 0, 7, StringComparison.OrdinalIgnoreCase) == 0) { i += 6; continue; }
                if (DateTokens.IndexOf(char.ToLowerInvariant(c)) >= 0) return true;
            }
            return false;
        }

        private static bool HasCondition(string s) => s.Contains("[<") || s.Contains("[>") || s.Contains("[=");
        private static bool HasColour(string s) => s.StartsWith("[", StringComparison.Ordinal) && !s.StartsWith("[$", StringComparison.Ordinal) && !s.StartsWith("[h", StringComparison.Ordinal) && !s.StartsWith("[m", StringComparison.Ordinal) && !s.StartsWith("[s", StringComparison.Ordinal);
    }
}
