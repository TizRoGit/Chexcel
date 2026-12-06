using System.Text;
using System.Text.RegularExpressions;

namespace Chexcel.Formula
{
    /// <summary>
    /// Chexcel evaluates parts of formulas (Worksheet.Evaluate) to show values in the explorer, Simplify and Trace
    /// Error, and to resolve OFFSET / INDIRECT for the dependency index, which runs by itself when a workbook opens.
    /// The formula text comes from the workbook, which may not be trusted, so text that could reach outside Excel
    /// is never evaluated:
    /// - DDE links (<c>cmd|'/c …'!A0</c>), which can start programs;
    /// - references to files by path (<c>'\\server\share\[Book.xlsx]Sheet'!A1</c>, <c>C:\…</c>, URLs), which can
    ///   make Windows connect to another computer;
    /// - functions that call the network, other programs or DLLs (WEBSERVICE, RTD, CALL, REGISTER.ID, …).
    /// Excel still calculates these cells itself, under its own security settings; Chexcel just doesn't show a value.
    /// </summary>
    public static class EvalGuard
    {
        private static readonly Regex Unsafe = new Regex(
            @"\b(WEBSERVICE|RTD|CALL|REGISTER\.ID|REGISTER|STOCKHISTORY|IMAGE|DDE|DDEAUTO|EXEC)\s*\(",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>True when the formula text (with or without the leading =) is safe to pass to Evaluate.</summary>
        public static bool Allowed(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            string code = OutsideStrings(text);
            if (code.IndexOf('|') >= 0) return false;                       // DDE: app|topic!item
            if (code.IndexOf('\\') >= 0 || code.Contains("://") || Regex.IsMatch(code, @"[A-Za-z]:/")) return false; // paths and URLs
            return !Unsafe.IsMatch(code);
        }

        /// <summary>The text with the contents of "string literals" removed (sheet names in '…' are kept).</summary>
        internal static string OutsideStrings(string text)
        {
            var sb = new StringBuilder(text.Length);
            bool inString = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '"')
                {
                    if (inString && i + 1 < text.Length && text[i + 1] == '"') { i++; continue; } // "" inside a string
                    inString = !inString;
                    sb.Append('"');
                    continue;
                }
                if (!inString) sb.Append(ch);
            }
            return sb.ToString();
        }
    }

    /// <summary>Text written into cells by Chexcel's reports, kept as text.</summary>
    public static class CellText
    {
        /// <summary>
        /// Text that Excel would read as a formula when written to a cell (starts with = + - @) gets a leading
        /// apostrophe, so text taken from a workbook (sheet names, titles) can't turn into a live formula.
        /// </summary>
        public static string Literal(string s)
        {
            if (string.IsNullOrEmpty(s)) return s;
            char c = s[0];
            return c == '=' || c == '+' || c == '-' || c == '@' ? "'" + s : s;
        }
    }
}
