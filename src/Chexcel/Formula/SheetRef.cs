using System.Text.RegularExpressions;

namespace Chexcel.Formula
{
    /// <summary>How a formula on one sheet refers to a cell on another: "", "Sheet!", "'My sheet'!" or "[Book.xlsx]Sheet!".</summary>
    public static class SheetRef
    {
        private static readonly Regex PlainName = new Regex(@"^[A-Za-z_][A-Za-z0-9_.]*$", RegexOptions.Compiled);
        // Names that look like a cell (A1, XFD99) or R1C1 reference must be quoted.
        private static readonly Regex CellLike = new Regex(@"^([A-Za-z]{1,3}\d+|[Rr]\d*[Cc]\d*|[Rr]|[Cc])$", RegexOptions.Compiled);

        public static string Prefix(string targetBook, string targetSheet, string fromBook, string fromSheet)
        {
            if (targetBook == fromBook && targetSheet == fromSheet) return "";
            bool otherBook = targetBook != fromBook;
            string body = (otherBook ? "[" + targetBook + "]" : "") + targetSheet;
            bool quote = !PlainName.IsMatch(targetSheet) || CellLike.IsMatch(targetSheet) ||
                         otherBook && !Regex.IsMatch(targetBook, @"^[A-Za-z0-9_.]+$");
            return quote ? "'" + body.Replace("'", "''") + "'!" : body + "!";
        }
    }
}
