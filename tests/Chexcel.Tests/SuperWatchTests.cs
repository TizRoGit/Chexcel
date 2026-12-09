using Chexcel.Formats;
using Xunit;

namespace Chexcel.Tests
{
    public class SuperWatchTests
    {
        // Rows above a cell, 1-based; the watched cell sits under the last row, in column 4.
        private static object[,] Block(params object[][] rows)
        {
            int cols = 0;
            foreach (var r in rows) cols = System.Math.Max(cols, r.Length);
            var a = new object[rows.Length + 1, cols + 1];
            for (int i = 0; i < rows.Length; i++)
                for (int j = 0; j < rows[i].Length; j++) a[i + 1, j + 1] = rows[i][j];
            return a;
        }

        [Fact]
        public void Period_comes_from_the_nearest_timeline_row_above()
        {
            var b = Block(
                new object[] { "Model", null, null, null, null, null },
                new object[] { "Year", null, 2029.0, 2030.0, 2031.0, 2032.0 },
                new object[] { "Period", null, 1.0, 2.0, 3.0, 4.0 },
                new object[] { "Revenue", "£m", 100.0, 120.0, 150.0, 175.0 });
            Assert.Equal(3, WatchText.TimelineRow(4, 6, (r, c) => b[r, c], 4));
        }

        [Fact]
        public void Rising_data_rows_are_not_a_timeline()
        {
            var b = Block(new object[] { "Revenue", null, 100.0, 120.0, 150.0, 175.0 });
            Assert.Equal(0, WatchText.TimelineRow(1, 6, (r, c) => b[r, c], 4));
        }

        [Fact]
        public void Without_a_timeline_the_column_heading_is_used_unless_figures_come_first()
        {
            var b = Block(new object[] { null, null, null, "Base case" }, new object[] { null, null, null, null });
            Assert.Equal(1, WatchText.HeadingRow(2, (r, c) => b[r, c], 4));
            var figures = Block(new object[] { null, null, null, "Base case" }, new object[] { null, null, null, 12.0 });
            Assert.Equal(0, WatchText.HeadingRow(2, (r, c) => figures[r, c], 4));
        }

        [Theory]
        [InlineData(100, 102.1, "+2.1%")]
        [InlineData(100, 95, "−5.0%")]
        [InlineData(-50, -40, "+20.0%")]
        [InlineData(10, 125, "12.5×")]
        [InlineData(100, 100, null)]
        [InlineData(0, 5, null)]
        public void Percent_change(double b, double c, string expected) => Assert.Equal(expected, WatchText.Percent(b, c));

        [Theory]
        [InlineData(47514, 47545, "+31 days")]
        [InlineData(47514, 47513, "−1 day")]
        [InlineData(47514, 47514, null)]
        public void Date_change_in_days(double b, double c, string expected) => Assert.Equal(expected, WatchText.Days(b, c));

        [Theory]
        [InlineData(1250, "1,250", "+1,250")]
        [InlineData(-1250, "1,250", "−1,250")]
        [InlineData(-1250, "(1,250)", "(1,250)")]
        [InlineData(0.05, "+5.0%", "+5.0%")]
        public void Signed_differences(double delta, string formatted, string expected) => Assert.Equal(expected, WatchText.Signed(delta, formatted));

        [Fact]
        public void Floating_point_noise_is_not_a_change()
        {
            Assert.True(WatchText.Same(0.1 + 0.2, 0.3));
            Assert.False(WatchText.Same(100, 100.01));
        }
    }
}
