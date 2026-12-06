using Chexcel.Formats;
using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class V041Tests
    {
        [Theory]
        [InlineData(0, "0")]
        [InlineData(47573, "47573")]
        [InlineData(1234.5678901234, "1234.57")]
        [InlineData(-12.3456789, "-12.35")]
        [InlineData(2.5, "2.5")]
        [InlineData(0.083333333333, "0.0833")]
        [InlineData(0.5, "0.5")]
        [InlineData(0.00123456789, "0.001235")]
        [InlineData(0.99999999, "1")]
        public void Readable_numbers(double value, string expected) => Assert.Equal(expected, ValueHints.Readable(value));

        [Theory]
        [InlineData("dd-mmm-yy", true)]
        [InlineData("d/m/yyyy;@", true)]
        [InlineData("[$-809]dd mmmm yyyy", true)]
        [InlineData("hh:mm", true)]
        [InlineData("#,##0;(#,##0)", false)]
        [InlineData("0.0\"x\"", false)]
        [InlineData("0 \"days\"", false)]
        [InlineData("General", false)]
        [InlineData("0.00E+00", false)]
        public void Date_formats(string format, bool isDate) => Assert.Equal(isDate, NumberFormats.IsDate(format));

        [Fact]
        public void Date_function_takes_the_cells_date_format_or_a_default()
        {
            Assert.Equal("d mmm yyyy", ValueHints.FormatFor("EOMONTH", 47514, "d mmm yyyy", 47573));
            Assert.Equal(ValueHints.DefaultDateFormat, ValueHints.FormatFor("EDATE", 47514, "#,##0", 1));
        }

        [Fact]
        public void Part_giving_the_cells_value_reads_like_the_cell()
        {
            Assert.Equal("dd-mmm-yy", ValueHints.FormatFor("IF", 47573, "dd-mmm-yy", 47573));
            Assert.Equal("0.0%", ValueHints.FormatFor(null, 0.125, "0.0%", 0.125));
        }

        [Fact]
        public void Whole_numbers_in_a_date_cells_formula_read_as_dates_but_small_counts_do_not()
        {
            Assert.Equal("dd-mmm-yy", ValueHints.FormatFor("MAX", 47300, "dd-mmm-yy", 47573));
            Assert.Null(ValueHints.FormatFor(null, 12, "dd-mmm-yy", 47573));
            Assert.Null(ValueHints.FormatFor("SUM", 5, "General", 5));
        }

        [Fact]
        public void Simplify_preview_rounds_but_write_back_keeps_precision()
        {
            object Eval(Node n) => n is RefNode ? 1.0 / 3 : null;
            var preview = Simplifier.Simplify("=A1*2", new SimplifyOptions { Values = true, ReadableNumbers = true }, Eval, null, out _);
            var full = Simplifier.Simplify("=A1*2", new SimplifyOptions { Values = true }, Eval, null, out _);
            Assert.Equal("=0.6667", preview);
            Assert.Equal("=0.666666666666667", full);
        }
    }
}
