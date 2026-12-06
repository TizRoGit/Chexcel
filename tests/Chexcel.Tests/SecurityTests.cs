using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class SecurityTests
    {
        [Theory]
        [InlineData("SUM(A1:B2)")]
        [InlineData("OFFSET(A1,1,0)")]
        [InlineData("INDIRECT(\"Sheet2!A1\")")]
        [InlineData("'My Sheet'!C5*2")]
        [InlineData("IF(A1=\"a|b\",1,0)")]                    // a pipe inside a string is just text
        [InlineData("SUBSTITUTE(A1,\"\\\",\"/\")")]            // so is a backslash
        [InlineData("[1]Inputs!A1")]                           // external link by index, no path
        public void Allows_ordinary_formulas(string text) => Assert.True(EvalGuard.Allowed(text));

        [Theory]
        [InlineData("cmd|' /c calc'!A0")]                                      // DDE
        [InlineData("=MSEXCEL|'\\..\\..\\Windows\\System32\\cmd.exe'!''")]
        [InlineData("'\\\\server\\share\\[Book.xlsx]Sheet1'!A1")]              // UNC path
        [InlineData("'C:\\Models\\[Book.xlsx]Sheet1'!A1")]                     // local path
        [InlineData("'https://example.com/[Book.xlsx]Sheet1'!A1")]             // URL
        [InlineData("WEBSERVICE(\"https://example.com\")")]
        [InlineData("webservice (A1)")]
        [InlineData("RTD(\"prog.id\",,\"x\")")]
        [InlineData("CALL(\"kernel32\",\"Sleep\",\"JJ\",1)")]
        [InlineData("REGISTER.ID(\"user32\",\"MessageBoxA\")")]
        [InlineData("IMAGE(\"https://example.com/a.png\")")]
        [InlineData("1+STOCKHISTORY(\"MSFT\",TODAY())")]
        [InlineData("")]
        public void Blocks_text_that_reaches_outside_Excel(string text) => Assert.False(EvalGuard.Allowed(text));

        [Fact]
        public void OutsideStrings_drops_string_contents_and_escaped_quotes() =>
            Assert.Equal("IF(A1=\"\",\"\")", EvalGuard.OutsideStrings("IF(A1=\"a\"\"|b\",\"x\")"));

        [Theory]
        [InlineData("=WEBSERVICE(\"x\")", "'=WEBSERVICE(\"x\")")]
        [InlineData("+A1", "'+A1")]
        [InlineData("-1", "'-1")]
        [InlineData("@SUM(A1)", "'@SUM(A1)")]
        [InlineData("Inputs", "Inputs")]
        [InlineData("", "")]
        public void CellText_keeps_formula_like_text_as_text(string input, string expected) =>
            Assert.Equal(expected, CellText.Literal(input));
    }
}
