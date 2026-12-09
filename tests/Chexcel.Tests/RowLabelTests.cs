using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Chexcel.Formats;
using Xunit;
using Xunit.Abstractions;

namespace Chexcel.Tests
{
    /// <summary>
    /// Row labels on synthetic sheets laid out the ways financial models commonly are: label / unit / numbers,
    /// numbering and notes columns, section headings, tag columns, unusual units, repeated and very short labels.
    /// </summary>
    public class RowLabelTests
    {
        private readonly ITestOutputHelper _out;
        public RowLabelTests(ITestOutputHelper output) { _out = output; }

        /// <summary>A sheet under construction: rows of cells (null = blank), plus the expected label of each data row.</summary>
        private sealed class Sheet
        {
            public string Name;
            public readonly List<object[]> Rows = new List<object[]>();
            public readonly List<(int Row, int Col, string Label)> Expect = new List<(int, int, string)>();
            public int Width => Rows.Max(r => r.Length);

            /// <summary>Adds a row: the given left-hand cells, then <paramref name="numbers"/> numbers from column <paramref name="dataCol"/>.</summary>
            public void Data(string expected, int dataCol, int numbers, params object[] left)
            {
                var row = new object[dataCol - 1 + numbers];
                for (int i = 0; i < left.Length; i++) row[i] = left[i];
                for (int k = 0; k < numbers; k++) row[dataCol - 1 + k] = 100.0 + Rows.Count * 3 + k;
                Rows.Add(row);
                Expect.Add((Rows.Count, dataCol + numbers - 1, expected));   // the last number in the row
            }

            public void Text(params object[] cells) => Rows.Add(cells);

            public object[,] Grid()
            {
                var g = (object[,])Array.CreateInstance(typeof(object), new[] { Rows.Count, Width }, new[] { 1, 1 });
                for (int r = 0; r < Rows.Count; r++)
                    for (int c = 0; c < Rows[r].Length; c++) g[r + 1, c + 1] = Rows[r][c];
                return g;
            }
        }

        private static readonly string[] Items =
        {
            "Revenue", "Electricity sales", "Capacity market income", "Operating costs", "Land lease", "Insurance",
            "O&M contract", "Business rates", "EBITDA", "Depreciation", "Interest on senior debt", "Corporation tax",
            "Net income", "Capex", "Working capital movement", "Cash flow available for debt service", "Debt drawdown",
            "Senior debt repayment", "DSCR", "Dividends", "Closing cash", "Generation", "Availability", "Degradation",
            "Merchant price", "PPA price", "Inflation index", "Grid charges", "Balancing costs", "Decommissioning reserve",
        };

        private static string Item(int i) => Items[i % Items.Length] + (i >= Items.Length ? " " + (i / Items.Length + 1) : "");

        private static IEnumerable<Sheet> Layouts()
        {
            string[] units = { "£m", "£m", "%", "MW", "#", "£m", "x", "MWh", "£'000", "£m" };
            string[] oddUnits = { "GBP'000", "p/kWh", "tCO2e", "Nm3", "USD m", "EUR/MWh", "hrs/yr", "kt", "Real 2024 £", "GWh", "£/MWh", "Real 2024 £" };

            var s = new Sheet { Name = "Label | unit | numbers" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 4, 8, null, Item(i), units[i % units.Length]);
            yield return s;

            s = new Sheet { Name = "Label | unusual unit | numbers" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 4, 8, null, Item(i), oddUnits[i % oddUnits.Length]);
            yield return s;

            s = new Sheet { Name = "Number | label | unit | notes | numbers" };
            for (int i = 0; i < 30; i++)
                s.Data(Item(i), 6, 6, (i + 1).ToString() + "." + (i % 4 + 1), Item(i), units[i % units.Length],
                       i % 7 == 0 ? "Source: lender base case" : null);
            yield return s;

            s = new Sheet { Name = "Section heading | item | unit | numbers" };
            for (int sec = 0; sec < 5; sec++)
            {
                s.Text(null, "Section " + (sec + 1) + ": " + new[] { "Revenue", "Costs", "Tax", "Debt", "Cash" }[sec]);
                for (int i = 0; i < 6; i++) s.Data(Item(sec * 6 + i), 5, 8, null, null, Item(sec * 6 + i), units[i]);
                s.Data("Total " + sec, 5, 8, null, "Total " + sec, null, "£m");
            }
            yield return s;

            s = new Sheet { Name = "Label | tag | unit | numbers" };
            string[] tags = { "Input", "Calc", "Calc", "Link", "Calc", "Check" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 5, 8, null, Item(i), tags[i % tags.Length], units[i % units.Length]);
            yield return s;

            s = new Sheet { Name = "Repeated labels per section | unit" };
            string[] rep = { "Revenue", "Opex", "Tax", "Capex", "Cash flow" };
            for (int sec = 0; sec < 6; sec++)
                for (int i = 0; i < rep.Length; i++) s.Data(rep[i], 4, 8, null, rep[i], units[(i + sec) % units.Length]);
            yield return s;

            s = new Sheet { Name = "Short labels | unit" };
            string[] shortL = { "Tax", "VAT", "Fee", "Opex", "Debt", "Cash", "Rent", "Fuel", "Wage", "Rates", "Levy", "Bonus" };
            for (int i = 0; i < 24; i++) s.Data(shortL[i % shortL.Length] + (i >= 12 ? " B" : ""), 4, 8, null, shortL[i % shortL.Length] + (i >= 12 ? " B" : ""), units[i % units.Length]);
            yield return s;

            s = new Sheet { Name = "Label only" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 3, 8, null, Item(i));
            yield return s;

            s = new Sheet { Name = "Label | unit | constant | numbers" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 5, 8, null, Item(i), units[i % units.Length], (double)(i % 3));
            yield return s;

            s = new Sheet { Name = "Label | blank | unit | blank | numbers" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 6, 8, Item(i), null, oddUnits[i % oddUnits.Length]);
            yield return s;

            s = new Sheet { Name = "Timeline: label | unit | long run of numbers" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 4, 40, null, Item(i), units[i % units.Length]);
            yield return s;

            s = new Sheet { Name = "Two blocks, labels one column further right in the second" };
            for (int i = 0; i < 15; i++) s.Data(Item(i), 5, 8, null, Item(i), units[i % units.Length]);
            s.Text();
            for (int i = 15; i < 30; i++) s.Data(Item(i), 5, 8, null, null, Item(i), oddUnits[i % oddUnits.Length]);
            yield return s;

            s = new Sheet { Name = "Indented sub-items under totals" };
            for (int sec = 0; sec < 5; sec++)
            {
                s.Data("Total " + rep[sec], 5, 8, null, "Total " + rep[sec], null, "£m");
                for (int i = 0; i < 5; i++) s.Data(Item(sec * 5 + i), 5, 8, null, null, Item(sec * 5 + i), units[i]);
            }
            yield return s;

            s = new Sheet { Name = "Units written out" };
            string[] wordy = { "GBP millions", "percent", "MW AC", "£ real", "£ nominal", "days" };
            for (int i = 0; i < 30; i++) s.Data(Item(i), 4, 8, null, Item(i), wordy[i % wordy.Length]);
            yield return s;
        }

        // The rule before 1.0.2: nearest text to the left that doesn't look like a unit, else the nearest text.
        private static readonly Regex OldUnit = new Regex(@"^([£$€¥]|#|%|x|'?000|m|k|bn|flag|date|days?|months?|years?|fy|mw|mwh|ratio|factor|check|n/?a)\b", RegexOptions.IgnoreCase);
        private static string OldRule(object[,] g, int i, int j)
        {
            string fallback = null;
            for (int c = j - 1; c >= 1 && c >= j - 30; c--)
            {
                if (!(g[i, c] is string s) || s.Trim().Length == 0) continue;
                var t = s.Trim();
                bool unit = t.Length <= 3 || t.Contains("'000") || (OldUnit.IsMatch(t) && t.Length <= 12);
                if (!unit) return t;
                if (fallback == null) fallback = t;
            }
            return fallback ?? "";
        }

        [Fact]
        public void LabelsAcrossCommonLayouts()
        {
            int total = 0, right = 0, oldRight = 0;
            foreach (var sheet in Layouts())
            {
                var g = sheet.Grid();
                int n = 0, ok = 0, okOld = 0;
                foreach (var (row, col, expected) in sheet.Expect)
                {
                    n++;
                    var got = RowLabels.Find(g, row, col);
                    if (got == expected) ok++;
                    else _out.WriteLine($"  {sheet.Name}, row {row}: expected '{expected}', got '{got}'");
                    if (OldRule(g, row, col) == expected) okOld++;
                }
                _out.WriteLine($"{sheet.Name}: {ok}/{n} (before: {okOld}/{n})");
                total += n; right += ok; oldRight += okOld;
                Assert.True(ok >= okOld, $"{sheet.Name}: worse than before ({ok} vs {okOld} of {n})");
                Assert.True(ok * 10 >= n * 9, $"{sheet.Name}: only {ok} of {n} right");
            }
            _out.WriteLine($"All: {right}/{total} (before: {oldRight}/{total})");
            Assert.True(right * 100 >= total * 97, $"{right} of {total}");
        }

        [Theory]
        [InlineData("£m"), InlineData("GBP'000"), InlineData("p/kWh"), InlineData("%"), InlineData("(£m)"), InlineData("MWh"),
         InlineData("tCO2e"), InlineData("USD m"), InlineData("days"), InlineData("x"), InlineData("#"), InlineData("Input"), InlineData("€/MWh")]
        public void UnitsAreUnits(string t) => Assert.True(RowLabels.IsUnit(t), t);

        [Theory]
        [InlineData("Revenue"), InlineData("Tax"), InlineData("Senior debt repayment"), InlineData("DSCR"), InlineData("Opex"),
         InlineData("Market price"), InlineData("Days payable"), InlineData("Months of operation")]
        public void LabelsAreNotUnits(string t) => Assert.False(RowLabels.IsUnit(t), t);

        [Theory]
        [InlineData("1"), InlineData("2.3"), InlineData("(a)"), InlineData("iv)"), InlineData("10.2.1")]
        public void NumberingIsCode(string t) => Assert.True(RowLabels.IsCode(t), t);

        [Fact]
        public void LabelLeftOfTheProfiledAreaStillFound()
        {
            // One row only, nothing to learn from columns: falls back to the nearest non-unit text.
            var g = new object[2, 6];
            g[1, 1] = "Revenue"; g[1, 2] = "£m"; g[1, 3] = 5.0;
            Assert.Equal("Revenue", RowLabels.Find(g, 1, 4));
        }

        [Fact]
        public void LargeSheetIsQuick()
        {
            // The biggest block a sheet profile reads: 2,500 rows x 150 columns, labels in B, units in C.
            var g = new object[2501, 151];
            for (int r = 1; r <= 2500; r++)
            {
                g[r, 1] = (r % 10).ToString();
                g[r, 2] = "Line item " + r;
                g[r, 3] = r % 2 == 0 ? "£000" : "%";
                for (int c = 5; c <= 150; c++) g[r, c] = (double)(r * c);
            }
            var sw = System.Diagnostics.Stopwatch.StartNew();
            for (int r = 1; r <= 2500; r += 25) Assert.Equal("Line item " + r, RowLabels.Find(g, r, 100));
            Assert.True(sw.ElapsedMilliseconds < 1500, $"{sw.ElapsedMilliseconds} ms");
        }

        [Fact]
        public void NoTextGivesEmpty()
        {
            var g = new object[3, 4];
            g[1, 1] = 1.0; g[1, 2] = 2.0;
            Assert.Equal("", RowLabels.Find(g, 1, 3));
        }
    }
}
