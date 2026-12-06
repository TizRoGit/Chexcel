using System;
using System.IO;
using System.Linq;
using System.Text;
using Chexcel.Formula;
using Xunit;
using Xunit.Abstractions;

namespace Chexcel.Tests
{
    public class ParserTests
    {
        private readonly ITestOutputHelper _out;
        public ParserTests(ITestOutputHelper output) => _out = output;

        /// <summary>Compact S-expression of the AST for assertions.</summary>
        private static string S(Node n, string f)
        {
            switch (n)
            {
                case LiteralNode l: return l.Text;
                case RefNode r: return "ref:" + (r.Prefix != null ? r.Prefix.Raw : "") + r.Body;
                case NameNode nm: return "name:" + (nm.Prefix != null ? nm.Prefix.Raw : "") + nm.Name;
                case StructuredRefNode s: return "sref:" + s.Text;
                case ErrorRefNode e: return "errref:" + e.Prefix.Raw + e.Error;
                case FunctionNode fn: return fn.Name + "(" + string.Join(" ", fn.Args.Select(a => S(a, f))) + ")";
                case MissingNode _: return "_";
                case UnaryNode u: return "(" + u.Op + " " + S(u.Operand, f) + ")";
                case PercentNode p: return "(% " + S(p.Operand, f) + ")";
                case BinaryNode b: return "(" + (b.Op == " " ? "isect" : b.Op) + " " + S(b.Left, f) + " " + S(b.Right, f) + ")";
                case ParenNode pn: return "[" + S(pn.Inner, f) + "]";
                case ArrayNode a: return "{" + string.Join(";", a.Rows.Select(r => string.Join(",", r.Select(c => S(c, f))))) + "}";
                default: return "?" + n.GetType().Name;
            }
        }

        private static string P(string formula)
        {
            var r = Parser.Parse(formula);
            Assert.True(r.Ok, string.Join("; ", r.Errors));
            return S(r.Root, formula);
        }

        [Theory]
        [InlineData("=MAX($E$11,N(I15)+1)", "MAX(ref:$E$11 (+ N(ref:I15) 1))")]
        [InlineData("=1+2*3", "(+ 1 (* 2 3))")]
        [InlineData("=-2^2", "(^ (- 2) 2)")]
        [InlineData("=2^3^2", "(^ (^ 2 3) 2)")]
        [InlineData("=50%*A1", "(* (% 50) ref:A1)")]
        [InlineData("=--(A1>0)", "(- (- [(> ref:A1 0)]))")]
        [InlineData("=A1&\" x \"&B1", "(& (& ref:A1 \" x \") ref:B1)")]
        [InlineData("=A1<>B1", "(<> ref:A1 ref:B1)")]
        [InlineData("=SUM(A1:B2)", "SUM(ref:A1:B2)")]
        [InlineData("=SUM(A:A,1:3)", "SUM(ref:A:A ref:1:3)")]
        [InlineData("=SUM($A:$C)", "SUM(ref:$A:$C)")]
        [InlineData("=Workings!BE239", "ref:Workings!BE239")]
        [InlineData("='R&D Costs'!A1", "ref:'R&D Costs'!A1")]
        [InlineData("=SUM(Sheet1:Sheet3!A1)", "SUM(ref:Sheet1:Sheet3!A1)")]
        [InlineData("=[Book1.xlsx]Sheet1!$A$1", "ref:[Book1.xlsx]Sheet1!$A$1")]
        [InlineData("='C:\\dir\\[Book 1.xlsx]My Sheet'!A1:B2", "ref:'C:\\dir\\[Book 1.xlsx]My Sheet'!A1:B2")]
        [InlineData("=MMULT(TB_Seasonality,BJ$24:BJ$35)", "MMULT(name:TB_Seasonality ref:BJ$24:BJ$35)")]
        [InlineData("=Inputs!Capex*2", "(* name:Inputs!Capex 2)")]
        [InlineData("=LOG10(A1)", "LOG10(ref:A1)")]
        [InlineData("=Q1Sales+1", "(+ name:Q1Sales 1)")]
        [InlineData("=IF(A1,,B1)", "IF(ref:A1 _ ref:B1)")]
        [InlineData("=IF(A1,B1,)", "IF(ref:A1 ref:B1 _)")]
        [InlineData("=NOW()", "NOW()")]
        [InlineData("=TRUE", "TRUE")]
        [InlineData("=TRUE()", "TRUE()")]
        [InlineData("=SUM(A1:A3 A2:C2)", "SUM((isect ref:A1:A3 ref:A2:C2))")]
        [InlineData("=SUM((A1,B1))", "SUM([(, ref:A1 ref:B1)])")]
        [InlineData("=OFFSET(A1,1,1):B5", "(: OFFSET(ref:A1 1 1) ref:B5)")]
        [InlineData("=A1#", "ref:A1#")]
        [InlineData("=SUM(A1#)", "SUM(ref:A1#)")]
        [InlineData("=@A1:A10", "(@ ref:A1:A10)")]
        [InlineData("=_xlfn.XLOOKUP(A1,B:B,C:C)", "XLOOKUP(ref:A1 ref:B:B ref:C:C)")]
        [InlineData("=Table1[Amount]", "sref:Table1[Amount]")]
        [InlineData("=Table1[[#This Row],[Amount]]*2", "(* sref:Table1[[#This Row],[Amount]] 2)")]
        [InlineData("=[@Qty]*[@Price]", "(* sref:[@Qty] sref:[@Price])")]
        [InlineData("={1,2;3,-4}", "{1,2;3,(- 4)}")]
        [InlineData("=#N/A", "#N/A")]
        [InlineData("=Sheet1!#REF!+1", "(+ errref:Sheet1!#REF! 1)")]
        [InlineData("=#REF!", "#REF!")]
        [InlineData("=1.5E-3+.5", "(+ 1.5E-3 .5)")]
        [InlineData("=\"a\"\"b\"", "\"a\"\"b\"")]
        [InlineData("= A1 + B1 ", "(+ ref:A1 ref:B1)")]
        [InlineData("=IF( A1 > 0 , B1 , C1 )", "IF((> ref:A1 0) ref:B1 ref:C1)")]
        [InlineData("=XFD1048576", "ref:XFD1048576")]
        [InlineData("=XFE1", "name:XFE1")]
        [InlineData("=LET(x,A1,x*2)", "LET(name:x ref:A1 (* name:x 2))")]
        public void Parses(string formula, string expected) => Assert.Equal(expected, P(formula));

        [Fact]
        public void SpansCoverText()
        {
            const string f = "=MAX($E$11,N(I15)+1)";
            var r = Parser.Parse(f);
            var fn = (FunctionNode)r.Root;
            Assert.Equal("MAX($E$11,N(I15)+1)", fn.TextIn(f));
            Assert.Equal("$E$11", fn.Args[0].TextIn(f));
            Assert.Equal("N(I15)+1", fn.Args[1].TextIn(f));
        }

        [Fact]
        public void PrefixDetails()
        {
            var r = Parser.Parse("='C:\\x\\[B.xlsx]S1:S3'!A1");
            var p = ((RefNode)r.Root).Prefix;
            Assert.Equal("C:\\x\\B.xlsx", p.Workbook);
            Assert.Equal("S1", p.Sheet);
            Assert.Equal("S3", p.SheetLast);
        }

        [Theory]
        [InlineData("=A1+B2", Anchor.Absolute, "=$A$1+$B$2")]
        [InlineData("=$A$1+B2", Anchor.AbsoluteRow, "=A$1+B$2")]
        [InlineData("=SUM(A1:B3)*Inputs!C5", Anchor.AbsoluteColumn, "=SUM($A1:$B3)*Inputs!$C5")]
        [InlineData("=SUM($A$1:$B$3)", Anchor.Relative, "=SUM(A1:B3)")]
        [InlineData("=SUM(A:A)+SUM(3:3)", Anchor.Absolute, "=SUM($A:$A)+SUM($3:$3)")]
        [InlineData("='My Sheet'!A1&\"A1\"&MyName", Anchor.Absolute, "='My Sheet'!$A$1&\"A1\"&MyName")]
        [InlineData("=A1#*2", Anchor.Absolute, "=$A$1#*2")]
        public void AnchoringApply(string formula, Anchor state, string expected) =>
            Assert.Equal(expected, Anchoring.Apply(formula, state));

        [Fact]
        public void AnchoringCycle()
        {
            Assert.Equal(Anchor.Relative, Anchoring.FirstState("=MAX(A1,$B$2)"));
            Assert.Equal(Anchor.AbsoluteRow, Anchoring.FirstState("=X$5*2"));
            Assert.Equal(Anchor.AbsoluteColumn, Anchoring.Next(Anchor.AbsoluteRow));
            Assert.Null(Anchoring.FirstState("=MyName*2"));
        }

        [Theory]
        [InlineData("MAX", 0, 2, "number1")]
        [InlineData("MAX", 1, 2, "number2")]
        [InlineData("N", 0, 1, "value")]
        [InlineData("SUMIFS", 3, 5, "criteria_range2")]
        [InlineData("SUMIFS", 4, 5, "criteria2")]
        [InlineData("LET", 2, 3, "calculation")]
        [InlineData("LET", 3, 5, "value2")]
        [InlineData("MYUDF", 1, 2, "arg2")]
        public void ArgNames(string fn, int index, int count, string expected) =>
            Assert.Equal(expected, FunctionInfo.ArgName(fn, index, count));

        /// <summary>Every formula in the corpus model must parse with no errors and tokenize losslessly.</summary>
        [Fact]
        public void WholeCorpus()
        {
            var path = Path.Combine(AppContext.BaseDirectory, "Data", "corpus_formulas.tsv");
            if (!File.Exists(path)) { _out.WriteLine("corpus missing; skipped"); return; }
            var lines = File.ReadAllLines(path, Encoding.UTF8);
            int failures = 0;
            var sw = System.Diagnostics.Stopwatch.StartNew();
            foreach (var line in lines)
            {
                var parts = line.Split('\t');
                if (parts.Length < 3) continue;
                var f = parts[2];
                var r = Parser.Parse(f);
                var rebuilt = string.Concat(r.Tokens.Select(t => t.Text));
                bool ok = r.Ok && rebuilt == f.Substring(1) && !r.Root.Descendants().Any(n => n is BadNode);
                if (!ok && failures++ < 25)
                    _out.WriteLine($"{parts[0]}!{parts[1]}  {f}  => {string.Join("; ", r.Errors)}");
            }
            sw.Stop();
            _out.WriteLine($"{lines.Length} formulas parsed in {sw.ElapsedMilliseconds} ms, {failures} failures");
            Assert.Equal(0, failures);
        }
    }
}
