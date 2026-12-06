using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Chexcel.Mapping;
using Xunit;
using Xunit.Abstractions;

namespace Chexcel.Tests
{
    public class MapTests
    {
        private readonly ITestOutputHelper _out;
        public MapTests(ITestOutputHelper output) => _out = output;

        private static (bool, string) Names(string name) =>
            name == "Rate" ? (false, "Inputs") : name == "LocalThing" ? (false, "Calc") : name == "Ext" ? (true, null) : (false, null);

        [Theory]
        [InlineData("=A1+B1", MapCategory.Calculation)]
        [InlineData("=Inputs!B5", MapCategory.OffSheet)]
        [InlineData("='Calc'!B5", MapCategory.Calculation)]          // own sheet, qualified
        [InlineData("=A1*Rate", MapCategory.OffSheet)]               // name on another sheet
        [InlineData("=A1*LocalThing", MapCategory.Calculation)]
        [InlineData("=[Other.xlsx]S!A1", MapCategory.External)]
        [InlineData("=A1*Ext", MapCategory.External)]
        [InlineData("=A1*1.05", MapCategory.EmbeddedHardcode)]
        [InlineData("=Inputs!B5*12", MapCategory.EmbeddedHardcode)]
        [InlineData("=5*12", MapCategory.EmbeddedHardcode)]
        [InlineData("=TODAY()", MapCategory.Calculation)]
        [InlineData("=A1*-1", MapCategory.Calculation)]
        [InlineData("=IF(A1>0,1,0)", MapCategory.Calculation)]
        [InlineData("=ROUND(A1,2)", MapCategory.Calculation)]
        [InlineData("=ROUND(A1*100,2)", MapCategory.EmbeddedHardcode)]
        [InlineData("=INDEX(A1:C9,3,2)", MapCategory.Calculation)]
        [InlineData("=VLOOKUP(A1,B:D,3,FALSE)", MapCategory.Calculation)]
        [InlineData("=MATCH(A1,B:B,0)", MapCategory.Calculation)]
        [InlineData("=TEXT(A1,\"0.00\")", MapCategory.Calculation)]
        public void Classifies(string formula, MapCategory expected) =>
            Assert.Equal(expected, Classifier.ClassifyFormula(formula, "Calc", Names));

        [Fact]
        public void FlagsSeparateLinksFromHardcodes()
        {
            // Auto-colour: a link that also has a hardcode is still a link.
            Assert.Equal((false, true, true), Classifier.Flags("=Inputs!B5*12", "Calc", Names));
            Assert.Equal((true, false, false), Classifier.Flags("=[Other.xlsx]S!A1", "Calc", Names));
            Assert.Equal((false, false, true), Classifier.Flags("=5*12", "Calc", Names));
            Assert.Equal((false, false, false), Classifier.Flags("=SUM(A1:A9)", "Calc", Names));
        }

        [Fact]
        public void ListsHardcodedNumbers()
        {
            Assert.Equal(new[] { "1.05" }, Classifier.HardcodedNumbers("=A1*1.05"));
            Assert.Equal(new[] { "100", "12" }, Classifier.HardcodedNumbers("=ROUND(A1*100,2)/12"));
            Assert.Empty(Classifier.HardcodedNumbers("=INDEX(A1:C9,3,2)+A1*-1"));
        }

        private static string Marks(params string[] keys) =>
            string.Concat(Classifier.RowConsistency(keys).Select(m => m == ConsistencyMark.Inconsistent ? 'X' : m == ConsistencyMark.PatternChange ? 'c' : '.'));

        [Fact]
        public void Consistency()
        {
            Assert.Equal(".....", Marks("a", "a", "a", "a", "a"));
            Assert.Equal("..X..", Marks("a", "a", "b", "a", "a"));   // lone outlier only
            Assert.Equal("...c..", Marks("a", "a", "a", "b", "b", "b")); // pattern switch
            Assert.Equal(".....", Marks("t", "a", "a", "a", "a"));   // totals column then timeline: no pattern to break yet
            Assert.Equal("....", Marks("s", "e", null, null));          // start/end date pair side by side
            Assert.Equal("...X", Marks("a", "a", "a", "b"));        // odd last cell
            Assert.Equal("..........", Marks("a", "a", null, "b", "b", null, null, "c", "c", "c"));
        }

        /// <summary>Category and consistency counts over the whole corpus model (sanity + speed).</summary>
        [Fact]
        public void CorpusSummary()
        {
            var path = Path.Combine(AppContext.BaseDirectory, "Data", "corpus_formulas.tsv");
            if (!File.Exists(path)) return;
            var rows = File.ReadAllLines(path, Encoding.UTF8).Select(l => l.Split('\t')).Where(p => p.Length >= 4).ToList();
            var names = File.ReadAllLines(path + ".names.tsv", Encoding.UTF8).Select(l => l.Split('\t')).Where(p => p.Length >= 3)
                .GroupBy(p => p[0], StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g =>
                {
                    var r = Chexcel.Formula.Parser.Parse(g.First()[2]).Root as Chexcel.Formula.RefNode;
                    return (r?.Prefix?.Workbook != null, r?.Prefix?.Sheet);
                }, StringComparer.OrdinalIgnoreCase);
            (bool, string) Lookup(string n) => names.TryGetValue(n, out var t) ? t : (false, null);

            var sw = System.Diagnostics.Stopwatch.StartNew();
            var cache = new Dictionary<string, MapCategory>();
            var counts = new Dictionary<MapCategory, int>();
            foreach (var p in rows)
            {
                string key = p[0] + "|" + p[3];
                if (!cache.TryGetValue(key, out var cat)) cache[key] = cat = Classifier.ClassifyFormula(p[2], p[0], Lookup);
                counts[cat] = counts.TryGetValue(cat, out var c) ? c + 1 : 1;
            }
            _out.WriteLine($"Classified {rows.Count} formulas ({cache.Count} distinct) in {sw.ElapsedMilliseconds} ms");
            foreach (var kv in counts.OrderBy(k => k.Key)) _out.WriteLine($"  {kv.Key}: {kv.Value}");

            foreach (var sample in cache.Where(k => k.Value == MapCategory.EmbeddedHardcode).Take(8))
                _out.WriteLine("  hardcode e.g. " + rows.First(r => r[0] + "|" + r[3] == sample.Key)[2]);

            // Inconsistent cells per sheet (left-neighbour rule), with the formulas involved.
            var bySheetRow = rows.Select(p => { Chexcel.Formula.A1Area.TryParse(p[1], out var a); return (Sheet: p[0], a.Row1, a.Col1, A1: p[2], Key: p[3]); })
                                 .GroupBy(x => (x.Sheet, x.Row1));
            int shown = 0, total = 0;
            foreach (var g in bySheetRow)
            {
                int minC = g.Min(x => x.Col1), maxC = g.Max(x => x.Col1);
                var keys = new string[maxC - minC + 1];
                var a1 = new string[keys.Length];
                foreach (var x in g) { keys[x.Col1 - minC] = x.Key; a1[x.Col1 - minC] = x.A1; }
                var marks = Classifier.RowConsistency(keys);
                for (int i = 0; i < marks.Length; i++)
                {
                    if (marks[i] != ConsistencyMark.Inconsistent) continue;
                    total++;
                    if (shown++ < 12)
                        _out.WriteLine($"  inconsistent {g.Key.Sheet}!{Chexcel.Formula.A1Area.ColumnName(minC + i)}{g.Key.Row1}: {a1[i]}   (left: {a1[i - 1]})");
                }
            }
            _out.WriteLine($"  {total} inconsistent cells in total");
            Assert.True(counts.ContainsKey(MapCategory.Calculation));
            Assert.True(counts.ContainsKey(MapCategory.OffSheet));
        }
    }
}
