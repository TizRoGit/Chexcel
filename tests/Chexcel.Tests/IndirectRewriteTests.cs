using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class IndirectRewriteTests
    {
        private static string Rw(string formula)
        {
            var p = Parser.Parse(formula);
            // Resolver used by the test: shows what it received.
            return IndirectRewrite.Rewrite(p.Root, formula, (refText, a1) => "<" + refText + (a1 == null ? "" : "|" + a1) + ">");
        }

        [Fact]
        public void TextWithoutIndirectIsUnchanged() => Assert.Equal("A1+SUM(B1:B3)", Rw("=A1+SUM(B1:B3)"));

        [Fact]
        public void EachIndirectIsReplaced() =>
            Assert.Equal("<\"Data!A\"&(1+2)>+<\"'Other Sheet'!B2\">", Rw("=INDIRECT(\"Data!A\"&(1+2))+INDIRECT(\"'Other Sheet'!B2\")"));

        [Fact]
        public void A1ArgumentIsPassed() => Assert.Equal("SUM(<\"R1C1\"|FALSE>)", Rw("=SUM(INDIRECT(\"R1C1\",FALSE))"));

        [Fact]
        public void NestedIndirectIsReplacedInsideOut() =>
            Assert.Equal("<<\"A1\">&\"!B2\">", Rw("=INDIRECT(INDIRECT(\"A1\")&\"!B2\")"));

        [Theory]
        [InlineData("Data!A3", true)]
        [InlineData("'Other Sheet'!B2:C4", true)]
        [InlineData("A1", true)]
        [InlineData("Rate", true)]
        [InlineData("A1:B2", true)]
        [InlineData("SUM(A1)", false)]
        [InlineData("1+2", false)]
        [InlineData("WEBSERVICE(\"http://x\")", false)]
        [InlineData("", false)]
        public void OnlyPlainReferencesAreUsed(string text, bool ok) => Assert.Equal(ok, IndirectRewrite.IsReferenceText(text));
    }
}
