using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Chexcel.Export;
using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class AiExportTests
    {
        /// <summary>
        /// Builds a sheet from "A1" → content. Content starting with "=" is a formula (value from <paramref name="values"/>,
        /// R1C1 worked out from simple A1 references); anything else is the cell's value.
        /// </summary>
        private static AiSheet Sheet(string name, Dictionary<string, object> cells, Dictionary<string, object> values = null,
                                     Dictionary<string, string> formats = null)
        {
            var parsed = cells.Select(kv => (A1Area.TryParse(kv.Key, out var a) ? a : throw new ArgumentException(kv.Key), kv.Value)).ToList();
            int rows = parsed.Max(p => p.Item1.Row1), cols = parsed.Max(p => p.Item1.Col1);
            var v = New(rows, cols); var f = New(rows, cols); var k = New(rows, cols);
            foreach (var (a, content) in parsed)
            {
                if (content is string s && s.StartsWith("="))
                {
                    f[a.Row1, a.Col1] = s;
                    k[a.Row1, a.Col1] = R1C1(s, a.Row1, a.Col1);
                    v[a.Row1, a.Col1] = values != null && values.TryGetValue(A1Area.ColumnName(a.Col1) + a.Row1, out var val) ? val : 0.0;
                }
                else v[a.Row1, a.Col1] = content;
            }
            return new AiSheet
            {
                Name = name, Values = v, Formulas = f, R1C1 = k,
                NumberFormat = formats == null ? null : (Func<int, int, string>)((r, c) => formats.TryGetValue(A1Area.ColumnName(c) + r, out var x) ? x : null),
            };
        }

        private static object[,] New(int rows, int cols) =>
            (object[,])Array.CreateInstance(typeof(object), new[] { rows, cols }, new[] { 1, 1 });

        private static string R1C1(string a1, int row, int col) =>
            Regex.Replace(a1, @"(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])", m =>
            {
                int c = 0; foreach (char ch in m.Groups[2].Value) c = c * 26 + (ch - 'A' + 1);
                int r = int.Parse(m.Groups[4].Value);
                string R = m.Groups[3].Value == "$" ? "R" + r : r == row ? "R" : $"R[{r - row}]";
                string C = m.Groups[1].Value == "$" ? "C" + c : c == col ? "C" : $"C[{c - col}]";
                return R + C;
            });

        private static string Export(AiSheet s, AiExportOptions o = null)
        {
            var wb = new AiWorkbook { Name = "Test.xlsx" };
            wb.Sheets.Add(s);
            return AiExport.Write(wb, o ?? new AiExportOptions());
        }

        [Fact]
        public void No_folders_user_or_machine_details_only_the_file_name()
        {
            var s = Sheet("S", new Dictionary<string, object>
            {
                ["A1"] = @"='C:\Users\someone\Deals\[Prices.xlsx]Curve'!$B$2*2",
                ["A2"] = @"='\\server\share\[Old model.xlsx]Inputs'!A1",
                ["A3"] = "='https://example.sharepoint.com/sites/team/Shared Documents/[Tax.xlsx]Rates'!C3",
                ["A4"] = "='[Open book.xlsx]Sheet 1'!A1",
            });
            var wb = new AiWorkbook { Name = "Model.xlsx", ExcelVersion = "16.0 (build 19029)" };
            wb.Sheets.Add(s);
            var text = AiExport.Write(wb, new AiExportOptions());
            Assert.Contains("- File: Model.xlsx", text);
            Assert.Contains("- Excel: 16.0 (build 19029)", text);
            Assert.Contains("='[Prices.xlsx]Curve'!$B$2*2", text);
            Assert.Contains("='[Old model.xlsx]Inputs'!A1", text);
            Assert.Contains("='[Tax.xlsx]Rates'!C3", text);
            Assert.Contains("='[Open book.xlsx]Sheet 1'!A1", text);
            Assert.DoesNotContain("someone", text);
            Assert.DoesNotContain("server", text);
            Assert.DoesNotContain("sharepoint", text);
        }

        private static Dictionary<string, object> Row(int row, string first, int count, Func<string, object> formula)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i < count; i++)
            {
                string col = A1Area.ColumnName(A1Area.ColumnNumber(first) + i);
                d[col + row] = formula(col);
            }
            return d;
        }

        private static Dictionary<string, object> Merge(params Dictionary<string, object>[] parts)
        {
            var d = new Dictionary<string, object>();
            foreach (var p in parts) foreach (var kv in p) d[kv.Key] = kv.Value;
            return d;
        }

        [Fact]
        public void A_copied_formula_is_shown_once_for_its_range()
        {
            var cells = Merge(
                new Dictionary<string, object> { ["A3"] = "Revenue" },
                Row(1, "B", 4, c => 10.0), Row(2, "B", 4, c => 2.0),
                Row(3, "B", 4, c => $"={c}1*{c}2"));
            var text = Export(Sheet("Calc", cells));
            Assert.Contains("B3:E3 (4 cells): =B1*B2", text);
            Assert.DoesNotContain("C3: =C1*C2", text);
            Assert.Contains("A3: \"Revenue\"", text);
        }

        [Fact]
        public void A_typed_in_value_or_odd_formula_between_copies_is_flagged()
        {
            var cells = Merge(
                Row(1, "B", 6, c => 10.0),
                Row(2, "B", 6, c => $"={c}1*2"),
                Row(3, "B", 6, c => $"={c}1+{c}2"));
            cells["D2"] = 99.0;           // typed over the formula
            cells["E3"] = "=E1";          // left a term out
            var text = Export(Sheet("Calc", cells));
            Assert.Contains("Calc!D2 holds the typed-in value 99, but C2 and E2 either side share a formula", text);
            Assert.Contains("Calc!E3 holds =E1, but D3 and F3 either side share a formula", text);
            Assert.Contains("B2:C2 (2 cells): =B1*2", text);
            Assert.Contains("D2: 99", text);
            Assert.Contains("E2:G2 (3 cells): =E1*2", text);
        }

        [Fact]
        public void A_start_value_before_copied_formulas_is_not_flagged()
        {
            var cells = Merge(new Dictionary<string, object> { ["B1"] = 2025.0 }, Row(1, "C", 5, c => $"={A1Area.ColumnName(A1Area.ColumnNumber(c) - 1)}1+1"));
            var text = Export(Sheet("Calc", cells));
            Assert.Contains("C1:G1 (5 cells): =B1+1", text);
            Assert.DoesNotContain("differ from their neighbours", text);
        }

        [Fact]
        public void Vertical_blocks_and_breaks_work_like_horizontal_ones()
        {
            var cells = new Dictionary<string, object>();
            for (int r = 1; r <= 6; r++) { cells["A" + r] = (double)r; cells["B" + r] = $"=A{r}*3"; }
            cells["B4"] = "=A4*4";
            var text = Export(Sheet("Down", cells));
            Assert.Contains("B2: =A2*3", text);   // a short column lists each cell beside its row
            Assert.Contains("B4: =A4*4", text);
            Assert.Contains("B5: =A5*3", text);
            Assert.Contains("Down!B4 holds =A4*4, but B3 and B5 above and below share a formula", text);
        }

        [Fact]
        public void Rows_that_share_a_formula_by_chance_do_not_flag_the_row_between()
        {
            // Row 2 = row 1 + 1 and row 4 = row 3 + 1 have the same R1C1; row 3 is a consistent row of its own.
            var cells = Merge(Row(1, "A", 4, c => 1.0),
                              Row(2, "A", 4, c => $"={c}1+1"),
                              Row(3, "A", 4, c => $"={c}2*5"),
                              Row(4, "A", 4, c => $"={c}3+1"));
            var text = Export(Sheet("R", cells));
            Assert.DoesNotContain("above and below", text);
        }

        [Fact]
        public void Numbers_typed_into_formulas_are_flagged_once_per_block()
        {
            var cells = Merge(Row(1, "A", 3, c => 5.0), Row(2, "A", 3, c => $"={c}1*0.25"));
            var text = Export(Sheet("Tax", cells));
            Assert.Contains("Tax!A2:C2: 0.25 in =A1*0.25", text);
            Assert.Single(Regex.Matches(text, "0.25 in"));
        }

        [Fact]
        public void Values_summary_lists_small_blocks_and_samples_large_ones()
        {
            var small = Export(Sheet("S", Merge(Row(1, "A", 3, c => 1.0), Row(2, "A", 3, c => $"={c}1*2")),
                                     new Dictionary<string, object> { ["A2"] = 2.0, ["B2"] = 2.0, ["C2"] = 2.0 }));
            Assert.Contains("→ A2 2 | B2 2 | C2 2", small);

            var vals = new Dictionary<string, object>();
            var cells = Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"={c}1+1"));
            foreach (var key in cells.Keys.Where(k => k.EndsWith("2") && !k.EndsWith("12"))) vals[key] = (double)A1Area.ColumnNumber(Regex.Match(key, "[A-Z]+").Value);
            var big = Export(Sheet("S", cells, vals));
            Assert.Contains("A2 1 | B2 2 | C2 3 | … | S2 19 | T2 20  (total 210, min 1, max 20)", big);

            var none = Export(Sheet("S", cells, vals), new AiExportOptions { Values = ValueDetail.None });
            Assert.DoesNotContain("→", none.Substring(none.IndexOf("## Sheet", StringComparison.Ordinal)));
        }

        [Fact]
        public void Large_typed_in_data_is_summarised_but_labels_are_kept()
        {
            var cells = new Dictionary<string, object> { ["A1"] = "Region", ["B1"] = "Amount" };
            for (int r = 2; r <= 40; r++) { cells["A" + r] = r % 2 == 0 ? "North" : "South"; cells["B" + r] = r * 10.0; }
            var text = Export(Sheet("Data", cells));
            Assert.Contains("A1:B40: typed-in data, 40 rows × 2 columns (80 cells)", text);
            Assert.Contains("B: 39 numbers 20 to 400, total 8190", text);
            Assert.Contains("| 1 | \"Region\" | \"Amount\" |", text);
            Assert.Contains("| 40 | \"North\" | 400 |", text);
            Assert.Contains("rows not shown", text);

            var all = Export(Sheet("Data", cells), new AiExportOptions { Values = ValueDetail.All });
            Assert.Contains("| 20 | \"North\" | 200 |", all);
            Assert.DoesNotContain("rows not shown", all);
        }

        [Fact]
        public void A_column_of_labels_is_never_summarised_as_data()
        {
            var cells = new Dictionary<string, object>();
            for (int r = 1; r <= 100; r++) { cells["A" + r] = "Line " + r; cells["B" + r] = "£m"; }
            var text = Export(Sheet("Labels", cells));
            Assert.Contains("A57: \"Line 57\"", text);
            Assert.Contains("B1:B100: \"£m\" ×100", text);
        }

        [Fact]
        public void Errors_are_named_and_flagged()
        {
            var s = Sheet("E", new Dictionary<string, object> { ["A1"] = 0.0, ["B1"] = "=1/A1", ["C1"] = -2146826246 });
            s.Values[1, 2] = -2146826281; // #DIV/0! from COM
            var text = Export(s);
            Assert.Contains("B1: =1/A1 → #DIV/0!", text);
            Assert.Contains("E!B1 (=1/A1): #DIV/0! in B1", text);
            Assert.Contains("E!C1: typed-in #N/A", text);
        }

        [Fact]
        public void Number_formats_and_dates_are_shown_as_facts()
        {
            var s = Sheet("F", new Dictionary<string, object> { ["A1"] = 0.04, ["A2"] = 45306.0 },
                          formats: new Dictionary<string, string> { ["A1"] = "0.0%", ["A2"] = "d/m/yyyy" });
            var text = Export(s);
            Assert.Contains("A1: 0.04 [0.0%]", text);
            Assert.Contains("A2: 45306 (2024-01-15)", text);
            Assert.DoesNotContain("d/m/yyyy", text);
            Assert.True(AiExport.IsDateFormat("dd-mmm-yy"));
            Assert.False(AiExport.IsDateFormat("#,##0.00"));
            Assert.False(AiExport.IsDateFormat("0.0%"));
            Assert.False(AiExport.IsDateFormat("\"day\" 0"));
        }

        [Fact]
        public void Unused_numbers_and_hidden_content_are_flagged_when_known()
        {
            var s = Sheet("U", new Dictionary<string, object> { ["A1"] = 1.0, ["A2"] = 2.0, ["B1"] = "=A1" });
            s.IsReferenced = (r, c) => r == 1 && c == 1;
            s.HiddenRows = new HashSet<int> { 2 };
            var text = Export(s);
            Assert.Contains("U!A2: 2", text);
            Assert.Contains("U: hidden rows with content: 2", text);
        }

        [Fact]
        public void Spilled_values_are_shown_with_their_formula_not_as_typed_in()
        {
            var s = Sheet("D", new Dictionary<string, object> { ["A1"] = "=SEQUENCE(3)", ["A2"] = 2.0, ["A3"] = 3.0, ["B2"] = 7.0 },
                          new Dictionary<string, object> { ["A1"] = 1.0 });
            s.Spills.Add((1, 1, 1, 1, 3, 1));
            var text = Export(s);
            Assert.Contains("A1: =SEQUENCE(3) (spills over A1:A3)", text);
            Assert.Contains("  → A1 1 | A2 2 | A3 3", text);
            Assert.DoesNotContain("A2: 2", text);
            Assert.Contains("B2: 7", text);
            Assert.Contains("1 formula in 1 block, 1 typed-in number", text);
        }

        [Fact]
        public void Sheet_names_are_quoted_in_references_when_Excel_would_quote_them()
        {
            Assert.Equal("Calc", AiExport.SheetRef("Calc"));
            Assert.Equal("'Calc 1'", AiExport.SheetRef("Calc 1"));
            Assert.Equal("'Bob''s'", AiExport.SheetRef("Bob's"));
            Assert.Equal("'A1'", AiExport.SheetRef("A1"));
            var text = Export(Sheet("My Sheet", new Dictionary<string, object> { ["A1"] = 0.0, ["B1"] = "=1/A1" }, new Dictionary<string, object> { ["B1"] = -2146826281 }));
            Assert.Contains("'My Sheet'!B1 (=1/A1): #DIV/0! in B1", text);
        }

        [Fact]
        public void A_block_copied_over_rows_is_listed_one_row_at_a_time()
        {
            var cells = Merge(new Dictionary<string, object> { ["A2"] = "Revenue", ["A3"] = "Costs" },
                              Row(1, "B", 4, c => 1.0), Row(2, "B", 4, c => $"={c}1*2"), Row(3, "B", 4, c => $"={c}2*2"));
            var text = Export(Sheet("S", cells));
            Assert.Contains("B2:E2 (4 cells): =B1*2", text);
            Assert.Contains("B3:E3 (4 cells): =B2*2", text);
            Assert.True(text.IndexOf("A3: \"Costs\"", StringComparison.Ordinal) < text.IndexOf("B3:E3", StringComparison.Ordinal));
        }

        [Fact]
        public void Long_rows_give_total_and_where_the_non_zero_values_are()
        {
            var cells = Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"={c}1*0"));
            var vals = new Dictionary<string, object>();
            foreach (var k in cells.Keys.Where(k => k.EndsWith("2"))) vals[k] = 0.0;
            vals["E2"] = 5.0; vals["H2"] = 3.0;
            var text = Export(Sheet("S", cells, vals));
            Assert.Contains("(total 8, min 0, max 5; non-zero from E2 to H2)", text);
            var zeros = Export(Sheet("S", Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"={c}1*0"))));
            Assert.Contains("→ all 20 are 0", zeros);
        }

        [Fact]
        public void Totals_say_when_error_values_are_left_out()
        {
            var cells = Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"=1/{c}1"));
            var vals = new Dictionary<string, object>();
            foreach (var k in cells.Keys.Where(k => k.EndsWith("2"))) vals[k] = 1.0;
            vals["C2"] = -2146826281; vals["D2"] = -2146826281;
            var text = Export(Sheet("S", cells, vals));
            Assert.Contains("(of the 18 numbers: total 18, min 1, max 1; 2 #DIV/0!)", text);
        }

        [Fact]
        public void A_row_of_typed_in_values_is_one_line()
        {
            var cells = new Dictionary<string, object> { ["A1"] = "Month", ["B1"] = 1.0, ["C1"] = 2.0, ["D1"] = 3.0, ["E1"] = "x" };
            var text = Export(Sheet("S", cells));
            Assert.Contains("A1:E1: A1 \"Month\" | B1 1 | C1 2 | D1 3 | E1 \"x\"", text);
        }

        [Fact]
        public void Only_number_formats_that_change_the_meaning_are_shown()
        {
            Assert.Equal("0.0%", AiExport.FormatNote("0.0%"));
            Assert.Null(AiExport.FormatNote("_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"));
            Assert.Null(AiExport.FormatNote("0_);(0);\"–\"_)"));
            Assert.Null(AiExport.FormatNote("dd-mmm-yy"));
            Assert.Equal("\"FY\"0", AiExport.FormatNote("\"FY\"0"));
            Assert.Equal("#,##0,", AiExport.FormatNote("#,##0,"));
            Assert.Equal("£#,##0", AiExport.FormatNote("£#,##0"));
            Assert.Equal("\"ERROR\";\"ERROR\";\"OK\"", AiExport.FormatNote("[Red]\"ERROR\";[Red]\"ERROR\";\"OK\""));
            Assert.Equal("0.0x", AiExport.FormatNote("0.0x"));
        }

        [Fact]
        public void Unused_numbers_down_a_column_are_one_note()
        {
            var cells = new Dictionary<string, object>();
            for (int r = 1; r <= 5; r++) cells["A" + r] = (double)r;
            var s = Sheet("U", cells);
            s.IsReferenced = (r, c) => false;
            var text = Export(s);
            Assert.Contains("U!A1:A5: 5 numbers", text);
        }

        [Fact]
        public void A_short_run_inside_a_copied_row_is_a_break()
        {
            var cells = Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"={c}1/1000"));
            foreach (var c in new[] { "G", "H", "I", "J" }) cells[c + "2"] = $"={c}1";
            var text = Export(Sheet("S", cells));
            Assert.Contains("S!G2:J2 (4 cells) hold =G1, but the cells either side share a formula (F2: =F1/1000; K2). In R1C1: =R[-1]C against =R[-1]C/1000.", text);
        }

        [Fact]
        public void Values_pasted_over_part_of_a_copied_row_are_a_break()
        {
            var cells = Merge(Row(1, "A", 20, c => 1.0), Row(2, "A", 20, c => $"={c}1*2"));
            foreach (var c in new[] { "E", "F", "G" }) cells[c + "2"] = 2.0;
            var text = Export(Sheet("S", cells));
            Assert.Contains("S!E2:G2 (3 cells) hold typed-in values (E2: 2; F2: 2; G2: 2), but the cells either side share a formula (D2: =D1*2; H2).", text);
        }

        [Fact]
        public void A_run_at_the_end_of_a_row_or_too_long_is_not_a_break()
        {
            var cells = Merge(Row(1, "A", 30, c => 1.0), Row(2, "A", 30, c => $"={c}1/1000"));
            foreach (var c in new[] { "AC", "AD" }) cells[c + "2"] = $"={c}1*2";        // ends the row: no formula after it
            for (int k = 3; k <= 17; k++) cells[A1(2, k)] = $"={A1(1, k)}";            // 15 cells: a section, not a slip
            var text = Export(Sheet("S", cells));
            Assert.DoesNotContain("share a formula", text);
        }

        private static string A1(int row, int col) { string s = ""; for (int c = col; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s; return s + row; }

        [Fact]
        public void Flags_can_be_left_out()
        {
            var cells = Merge(Row(1, "A", 3, c => 5.0), Row(2, "A", 3, c => $"={c}1*0.25"));
            var text = Export(Sheet("T", cells), new AiExportOptions { Flags = false });
            Assert.DoesNotContain("## Notes", text);
            Assert.DoesNotContain("Notes section", text);
        }

        [Fact]
        public void The_file_is_neutral_about_what_it_is_for()
        {
            var text = Export(Sheet("T", new Dictionary<string, object> { ["A1"] = 1.0 }));
            Assert.StartsWith("# Spreadsheet: Test.xlsx", text);
            Assert.Contains("## Format", text);
            Assert.DoesNotContain("prompt", text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("review", text, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void The_header_states_the_token_estimate()
        {
            var text = Export(Sheet("T", new Dictionary<string, object> { ["A1"] = 1.0 }));
            Assert.Matches(@"Size: about [\d,]+ tokens\.", text);
            Assert.DoesNotContain("{TOKENS}", text);
        }
    }
}
