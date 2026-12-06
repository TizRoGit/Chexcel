namespace Chexcel.Formula
{
    public enum TokenType
    {
        Number,
        String,
        Bool,
        Error,
        Reference,      // A1, $A$1:B2, A:C, 1:3, A1#, with optional sheet/workbook prefix
        Name,           // defined name, optional prefix (Sheet1!Name, Book.xlsx!Name)
        StructuredRef,  // Table1[Col], Table1[[#This Row],[Col]], [@Col]
        Function,       // function name; the following token is OpenParen
        OpenParen,
        CloseParen,
        OpenBrace,
        CloseBrace,
        Comma,
        Semicolon,
        Operator,       // + - * / ^ & = <> < > <= >= % : @
        Whitespace,
        Unknown,
    }

    /// <summary>Sheet/workbook qualifier in front of a reference or name.</summary>
    public sealed class RefPrefix
    {
        /// <summary>Workbook as written: "Book.xlsx", "C:\path\Book.xlsx" or a link index like "1". Null if same workbook.</summary>
        public string Workbook { get; set; }
        public string Sheet { get; set; }
        /// <summary>Last sheet of a 3-D reference (Sheet1:Sheet3!A1); null otherwise.</summary>
        public string SheetLast { get; set; }
        /// <summary>Exact prefix text including the trailing '!'.</summary>
        public string Raw { get; set; }

        public bool Is3D => SheetLast != null;
        public bool IsExternal => Workbook != null;
    }

    public sealed class Token
    {
        public TokenType Type { get; }
        public int Start { get; }
        public int Length { get; }
        public string Text { get; }
        public int End => Start + Length;

        /// <summary>Sheet/workbook qualifier for Reference, Name and Error (Sheet1!#REF!) tokens.</summary>
        public RefPrefix Prefix { get; internal set; }
        /// <summary>Text after the prefix (e.g. "$A$1:B2"), or the whole text when there is no prefix.</summary>
        public string Body { get; internal set; }
        /// <summary>Parsed area for Reference tokens.</summary>
        public A1Area Area { get; internal set; }
        /// <summary>Reference ends with the spill operator (A1#).</summary>
        public bool Spill { get; internal set; }

        public Token(TokenType type, string formula, int start, int length)
        {
            Type = type;
            Start = start;
            Length = length;
            Text = formula.Substring(start, length);
            Body = Text;
        }

        public override string ToString() => $"{Type}:{Text}";
    }
}
