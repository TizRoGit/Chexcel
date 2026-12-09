using Chexcel.Formats;
using Xunit;

namespace Chexcel.Tests
{
    public class SuperFindTests
    {
        [Fact]
        public void Contains_ignores_case_unless_asked()
        {
            Assert.True(new FindQuery("vlookup", FindMode.Contains, false).MatchText("=VLOOKUP(A1,B:C,2,0)"));
            Assert.False(new FindQuery("vlookup", FindMode.Contains, true).MatchText("=VLOOKUP(A1,B:C,2,0)"));
        }

        [Fact]
        public void Whole_cell_must_match_all_of_it()
        {
            var q = new FindQuery("Revenue", FindMode.WholeCell, false);
            Assert.True(q.MatchText("revenue"));
            Assert.False(q.MatchText("Revenue growth"));
        }

        [Fact]
        public void Special_characters_are_literal_outside_pattern_mode()
        {
            var q = new FindQuery("Inputs!$C$5", FindMode.Contains, false);
            Assert.True(q.MatchText("=Inputs!$C$5*2"));
            Assert.Equal("=Assumptions!$C$5*2", new FindQuery("Inputs!", FindMode.Contains, false).Replace("=Inputs!$C$5*2", "Assumptions!"));
        }

        [Fact]
        public void Pattern_mode_uses_regex_and_groups()
        {
            var q = new FindQuery(@"Sheet(\d)!", FindMode.Regex, false);
            Assert.True(q.MatchText("=Sheet2!A1"));
            Assert.Equal("=Tab2!A1", q.Replace("=Sheet2!A1", "Tab$1!"));
            Assert.NotNull(new FindQuery("(", FindMode.Regex, false).Error);
        }

        [Fact]
        public void Replacement_dollars_are_literal_outside_pattern_mode()
        {
            Assert.Equal("=$A$1", new FindQuery("B1", FindMode.Contains, false).Replace("=B1", "$A$1"));
        }

        [Theory]
        [InlineData("1000", 1000, true)]
        [InlineData("1,000", 1000.0000000001, true)]
        [InlineData("1000", 1001, false)]
        [InlineData(">500", 500, false)]
        [InlineData(">=500", 500, true)]
        [InlineData("<=0", -3, true)]
        [InlineData("100..200", 150, true)]
        [InlineData("200 to 100", 99, false)]
        [InlineData("5%", 0.05, true)]
        [InlineData("(250)", -250, true)]
        public void Number_criteria(string text, double value, bool match) => Assert.Equal(match, new FindQuery(text, FindMode.Number, false).MatchNumber(value));

        [Fact]
        public void Bad_number_or_empty_text_is_reported()
        {
            Assert.NotNull(new FindQuery("abc", FindMode.Number, false).Error);
            Assert.NotNull(new FindQuery("", FindMode.Contains, false).Error);
        }
    }
}
