using System.Collections.Generic;
using Chexcel.Formula;
using Xunit;

namespace Chexcel.Tests
{
    public class SimplifierTests
    {
        /// <summary>Current values of sub-expressions, keyed by their text.</summary>
        private static string S(string formula, Dictionary<string, object> values = null)
        {
            values = values ?? new Dictionary<string, object>();
            return Simplifier.Simplify(formula, n =>
            {
                var t = formula.Substring(n.Start, n.End - n.Start);
                return values.TryGetValue(t, out var v) ? v : null;
            }, out _);
        }

        private static Dictionary<string, object> V(params (string, object)[] pairs)
        {
            var d = new Dictionary<string, object>();
            foreach (var (k, v) in pairs) d[k] = v;
            return d;
        }

        [Fact]
        public void RemovesUnusedIfBranch()
        {
            Assert.Equal("=A1*2", S("=IF(B1>0,A1*2,A1*3)", V(("B1>0", true))));
            Assert.Equal("=A1*3", S("=IF(B1>0,A1*2,A1*3)", V(("B1>0", false))));
            Assert.Equal("=FALSE", S("=IF(B1>0,A1)", V(("B1>0", false))));
            Assert.Equal("=0", S("=IF(B1>0,,A1)", V(("B1>0", true))));
            // Unknown test: unchanged.
            Assert.Equal("=IF(B1>0,A1*2,A1*3)", S("=IF(B1>0,A1*2,A1*3)"));
        }

        [Fact]
        public void NestedAndEmbedded()
        {
            var f = "=MAX(0,IF($E$5=1,X1,IF($E$5=2,Y1,Z1)))+C1";
            Assert.Equal("=MAX(0,Y1)+C1", S(f, V(("$E$5=1", false), ("$E$5=2", true))));
        }

        [Fact]
        public void ErrorWrappersAndChoose()
        {
            Assert.Equal("=A1/B1", S("=IFERROR(A1/B1,0)", V(("A1/B1", 2.0))));
            Assert.Equal("=0", S("=IFERROR(A1/B1,0)", V(("A1/B1", "#DIV/0!"))));
            Assert.Equal("=Y1", S("=CHOOSE(Scenario,X1,Y1,Z1)", V(("Scenario", 2.0))));
            Assert.Equal("=B2", S("=IFS(A1>2,B1,A1>1,B2,TRUE,B3)", V(("A1>2", false), ("A1>1", true))));
        }

        [Fact]
        public void FoldsConstantsAndIdentities()
        {
            Assert.Equal("=A1*24", S("=A1*(12*2)"));
            Assert.Equal("=A1", S("=A1*1"));
            Assert.Equal("=A1", S("=(A1+0)"));
            Assert.Equal("=B1", S("=IF(1>0,B1,C1)"));
            Assert.Equal("=A1*0.05", S("=A1*5%"));
            Assert.Equal("=A1&\"x1\"", S("=A1&(\"x\"&1)"));
        }

        private static string T(string formula, SimplifyOptions o, Dictionary<string, object> values = null, Dictionary<string, string> refs = null)
        {
            values = values ?? new Dictionary<string, object>();
            refs = refs ?? new Dictionary<string, string>();
            string Text(Node n) => formula.Substring(n.Start, n.End - n.Start);
            return Simplifier.Simplify(formula, o,
                n => values.TryGetValue(Text(n), out var v) ? v : null,
                n => refs.TryGetValue(Text(n), out var r) ? r : null, out _);
        }

        [Fact]
        public void PruneOnlyKeepsArithmetic()
        {
            var o = SimplifyOptions.PruneOnly;
            Assert.Equal("=B1*(2*3)", T("=IF(A1>0,B1*(2*3),C1)", o, V(("A1>0", true))));
            Assert.Equal("=A1*1", T("=A1*1", o));
            Assert.Equal("=Y1", T("=CHOOSE(2,X1,Y1,Z1)", o, V(("2", 2.0))));
        }

        [Fact]
        public void DoubleNegationOfLogicalsFolds()
        {
            var o = new SimplifyOptions { Values = true, Fold = true };
            Assert.Equal("=1", T("=--(A1<=B1)", o, V(("A1", 1.0), ("B1", 2.0))));
            Assert.Equal("=0", T("=--(A1>B1)", o, V(("A1", 1.0), ("B1", 2.0))));
            Assert.Equal("=TRUE", T("=+(A1<B1)", o, V(("A1", 1.0), ("B1", 2.0))));
        }

        [Fact]
        public void ReferencesToValuesKeepsStructure()
        {
            var o = new SimplifyOptions { Values = true, Prune = false, Fold = false };
            var v = V(("x", 1.0), ("y", 2.0), ("a", 3.0), ("b", -4.0));
            // The user's example: IF(x=y,a,b) → IF(1=2,3,4) (negative values in brackets).
            Assert.Equal("=IF(1=2,3,(-4))", T("=IF(x=y,a,b)", o, v));
            Assert.Equal("=IF(1=2,3,4)", T("=IF(A1=B1,C1,D1)", o, V(("A1", 1.0), ("B1", 2.0), ("C1", 3.0), ("D1", 4.0))));
            // Ranges and reference-only arguments stay references.
            Assert.Equal("=SUM(A1:A3)+5", T("=SUM(A1:A3)+B1", o, V(("A1", 1.0), ("A3", 3.0), ("B1", 5.0))));
            Assert.Equal("=SUMIF(A1:A9,\"x\",B1:B9)*2", T("=SUMIF(A1:A9,C1,B1:B9)*D1", o, V(("C1", "x"), ("D1", 2.0))));
            Assert.Equal("=ROW(A5)", T("=ROW(A5)", o, V(("A5", 7.0))));
            // Text and errors.
            Assert.Equal("=\"a\"&#N/A", T("=A1&B1", o, V(("A1", "a"), ("B1", "#N/A"))));
            Assert.Equal("=0.3", T("=A1", o, V(("A1", 0.1 + 0.2))));
        }

        [Fact]
        public void LookupsResolveToTheirCell()
        {
            var o = new SimplifyOptions { ResolveLookups = true, Prune = false, Fold = false };
            var refs = new Dictionary<string, string>
            {
                ["INDEX(Inputs!C:C,MATCH(\"Rate\",Inputs!A:A,0))"] = "Inputs!C7",
                ["VLOOKUP(A1,T,2,FALSE)"] = "Data!B4",
                ["Rate"] = "Inputs!C7",
            };
            Assert.Equal("=Inputs!C7*B2", T("=INDEX(Inputs!C:C,MATCH(\"Rate\",Inputs!A:A,0))*B2", o, refs: refs));
            Assert.Equal("=Data!B4+1", T("=VLOOKUP(A1,T,2,FALSE)+1", o, refs: refs));
            // Unknown lookups and names are left alone unless names are asked for.
            Assert.Equal("=Rate*2", T("=Rate*2", o, refs: refs));
            Assert.Equal("=Inputs!C7*2", T("=Rate*2", new SimplifyOptions { NamesToReferences = true, Prune = false, Fold = false }, refs: refs));
            // With values on too, the lookup becomes its value.
            var both = new SimplifyOptions { ResolveLookups = true, Values = true, Prune = false, Fold = false };
            Assert.Equal("=0.05*B2", T("=INDEX(Inputs!C:C,MATCH(\"Rate\",Inputs!A:A,0))*B2", both,
                V(("INDEX(Inputs!C:C,MATCH(\"Rate\",Inputs!A:A,0))", 0.05)), refs));
        }

        [Theory]
        [InlineData("Calc", "Calc", "")]
        [InlineData("Inputs", "Calc", "Inputs!")]
        [InlineData("My sheet", "Calc", "'My sheet'!")]
        [InlineData("A1", "Calc", "'A1'!")]
        [InlineData("R2C3", "Calc", "'R2C3'!")]
        [InlineData("O'Brien", "Calc", "'O''Brien'!")]
        public void SheetPrefixes(string target, string from, string expected) =>
            Assert.Equal(expected, SheetRef.Prefix("Book.xlsx", target, "Book.xlsx", from));

        [Fact]
        public void OtherWorkbookPrefixes()
        {
            Assert.Equal("[Other.xlsx]Inputs!", SheetRef.Prefix("Other.xlsx", "Inputs", "Book.xlsx", "Calc"));
            Assert.Equal("'[My Other.xlsx]Inputs'!", SheetRef.Prefix("My Other.xlsx", "Inputs", "Book.xlsx", "Calc"));
        }

        [Fact]
        public void KeepsUntouchedTextAndVolatile()
        {
            Assert.Equal("=SUM( A1:A3 ) + B1", S("=SUM( A1:A3 ) + B1"));
            Assert.Equal("=TODAY()+1", S("=TODAY()+1"));
            // A call with constant args is replaced by its current value.
            Assert.Equal("=A1*12", S("=A1*MAX(12,6)", V(("MAX(12,6)", 12.0))));
        }
    }
}
