using System;
using System.Text;
using System.Threading;
using System.Linq;
using Chexcel.Formula;
using Chexcel.Mapping;
using Xunit;

namespace Chexcel.Tests
{
    /// <summary>Formulas at Excel's limits, and random junk, must never throw or overflow the stack.</summary>
    public class StressTests
    {
        // Excel runs commands on its main thread, whose stack is 1 MB.
        private static void OnExcelSizedStack(Action a)
        {
            Exception err = null;
            var t = new Thread(() => { try { a(); } catch (Exception ex) { err = ex; } }, 1024 * 1024);
            t.Start(); t.Join();
            if (err != null) throw new Exception("failed: " + err.GetType().Name + ": " + err.Message, err);
        }

        private static void Everything(string f)
        {
            var r = Parser.Parse(f);
            // Simplify calls back into Excel, so it can't move to a bigger stack: refusing is fine, overflowing is not.
            try { Simplifier.Simplify(f, SimplifyOptions.PruneOnly, n => null, null, out _); } catch (InsufficientExecutionStackException) { }
            try { Simplifier.Simplify(f, n => 1.0, out _); } catch (InsufficientExecutionStackException) { }
            Assert.NotNull(r.Root);
            Classifier.ClassifyFormula(f, "Sheet1", n => (false, "Sheet1"));
            Classifier.HardcodedNumbers(f);
            var a = Anchoring.FirstState(f);
            if (a.HasValue) Anchoring.Apply(f, Anchoring.Next(a.Value));
            BlockShift.Shift(f, A1Area.FromRange(1, 1, 5, 5), "Sheet1", 1, 1, true);
        }

        [Fact]
        public void Deep_formulas_parse_completely() => OnExcelSizedStack(() =>
        {
            var r = Parser.Parse("=" + new string('-', 2999) + "A1");
            Assert.True(r.Ok);
            Assert.Single(r.Root.Descendants().OfType<RefNode>());
            var sum = Parser.Parse("=" + string.Join("+", System.Linq.Enumerable.Range(1, 2700).Select(i => "A" + i)));
            Assert.Equal(2700, sum.Root.Descendants().OfType<RefNode>().Count());
            Assert.Empty(Classifier.HardcodedNumbers("=" + string.Join("+", System.Linq.Enumerable.Repeat("A1", 2700)) + "*1.05").Except(new[] { "1.05" }));
        });

        [Theory]
        [InlineData(2999)]
        [InlineData(8000)]
        public void Deep_unary_minus(int n) => OnExcelSizedStack(() => Everything("=" + new string('-', n) + "A1"));

        [Theory]
        [InlineData(999)]
        [InlineData(4000)]
        public void Deep_brackets(int n) => OnExcelSizedStack(() => Everything("=" + new string('(', n) + "A1" + new string(')', n)));

        [Fact]
        public void Deep_functions_and_long_chains() => OnExcelSizedStack(() =>
        {
            var sb = new StringBuilder("=");
            for (int i = 0; i < 64; i++) sb.Append("IF(A1>0,");
            sb.Append('1'); for (int i = 0; i < 64; i++) sb.Append(",0)");
            Everything(sb.ToString());
            Everything("=" + string.Join("+", System.Linq.Enumerable.Repeat("A1", 4000)));
            Everything("=" + string.Join("^", System.Linq.Enumerable.Repeat("2", 4000)));
            Everything("=" + string.Join(" ", System.Linq.Enumerable.Repeat("A1:B2", 3000)));
            Everything("=SUM(" + string.Join(",", System.Linq.Enumerable.Repeat("(A1,B2)", 1000)) + ")");
            Everything("={" + string.Join(";", System.Linq.Enumerable.Repeat("1,2,3", 2000)) + "}");
        });

        [Fact]
        public void Random_junk_never_throws() => OnExcelSizedStack(() =>
        {
            var rnd = new Random(12345);
            string[] parts = { "A1", "$B$2", "Sheet1!", "'a b'!", "[1]", "(", ")", "{", "}", ",", ";", "+", "-", "*", "/", "^", "&", "%", "=", "<>", ">=",
                               "\"", "\"x\"", "SUM(", "IF(", "LET(", "LAMBDA(", "#REF!", "#N/A", "TRUE", " ", ":", "!", "@", "#", "T[", "]", "[@x]", "1E+", ".5", "'", "_xlfn.", "A:A", "1:1", "R1C1", "Name" };
            for (int i = 0; i < 20000; i++)
            {
                var sb = new StringBuilder(rnd.Next(2) == 0 ? "=" : "");
                int len = rnd.Next(1, 30);
                for (int j = 0; j < len; j++) sb.Append(parts[rnd.Next(parts.Length)]);
                var f = sb.ToString();
                try { Everything(f); }
                catch (Exception ex) { throw new Exception("formula: " + f, ex); }
            }
        });
    }
}
