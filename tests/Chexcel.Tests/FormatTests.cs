using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using Chexcel.Formats;
using Xunit;

namespace Chexcel.Tests
{
    public class FormatTests
    {
        [Theory]
        [InlineData("#,##0;\\(#,##0\\)", "#,##0;(#,##0)")]
        [InlineData("#,##0.0\"x\"", "#,##0.0\\x")]
        [InlineData("0.0\" km\"", "0.0\\ \\k\\m")]
        [InlineData("DD-MMM-YY", "dd-mmm-yy")]
        [InlineData("0.0;[RED]-0.0", "0.0;[Red]-0.0")]
        [InlineData("0.0;-0.0", "0.0")]
        [InlineData("0.0;-0.0;0.0", "0.0")]
        [InlineData("general", "General")]
        public void SameLook(string a, string b) => Assert.True(NumberFormats.Same(a, b), NumberFormats.Canonical(a) + " vs " + NumberFormats.Canonical(b));

        [Theory]
        [InlineData("0.0", "0.00")]
        [InlineData("#,##0;(#,##0)", "#,##0_);(#,##0)")]
        [InlineData("0;-0;", "0")]                   // zero shows blank
        [InlineData("h:mm AM/PM", "h:mm am/pm")]     // am/pm shows as written
        [InlineData("0.0;(0.0)", "0.0")]
        [InlineData("[$€-2] #,##0", "[$£-809] #,##0")]
        [InlineData("0.0\"x\"", "0.0\"X\"")]
        public void DifferentLook(string a, string b) => Assert.False(NumberFormats.Same(a, b), NumberFormats.Canonical(a) + " vs " + NumberFormats.Canonical(b));

        [Fact]
        public void FindsUnusedStylesAndFormats()
        {
            const string styles = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <numFmts count=""4"">
    <numFmt numFmtId=""164"" formatCode=""#,##0;\(#,##0\)""/>
    <numFmt numFmtId=""165"" formatCode=""#,##0;(#,##0)""/>
    <numFmt numFmtId=""166"" formatCode=""0.000%""/>
    <numFmt numFmtId=""167"" formatCode=""0.0x""/>
  </numFmts>
  <cellStyleXfs count=""3""><xf numFmtId=""0""/><xf numFmtId=""167""/><xf numFmtId=""0""/></cellStyleXfs>
  <cellXfs count=""4"">
    <xf numFmtId=""0"" xfId=""0""/>
    <xf numFmtId=""164"" xfId=""0""/>
    <xf numFmtId=""165"" xfId=""2""/>
    <xf numFmtId=""166"" xfId=""0""/>
  </cellXfs>
  <cellStyles count=""3"">
    <cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/>
    <cellStyle name=""Junk 2"" xfId=""1""/>
    <cellStyle name=""Used custom"" xfId=""2""/>
  </cellStyles>
</styleSheet>";
            const string sheet = @"<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData>
<row r=""1""><c r=""A1"" s=""1""><v>1</v></c><c r=""B1"" s=""1""><v>2</v></c><c r=""C1"" s=""2""><v>3</v></c></row>
</sheetData></worksheet>";
            var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            {
                Write(zip, "xl/styles.xml", styles);
                Write(zip, "xl/worksheets/sheet1.xml", sheet);
            }
            ms.Position = 0;
            using var read = new ZipArchive(ms, ZipArchiveMode.Read);
            var info = WorkbookStyles.Read(read);

            Assert.Equal(new[] { "Junk 2" }, info.UnusedStyles.Select(s => s.Name));
            // 166 unused; 167 only used by the unused style "Junk 2", so unused too.
            Assert.Equal(new[] { "0.000%", "0.0x" }, info.UnusedFormats.Select(f => f.Code));
            // 164 (2 cells) and 165 (1 cell) look the same: 165 merges into 164.
            var merge = Assert.Single(info.Merges);
            Assert.Equal("#,##0;(#,##0)", merge.Code);
            Assert.Equal("#,##0;\\(#,##0\\)", merge.MergeInto);
        }

        [Theory]
        [InlineData("Normal 2", "Normal")]
        [InlineData("Normal 2 3", "Normal")]
        [InlineData("Heading 1 2", "Heading")]   // via "Heading 1", which exists; looks keep Heading 1 / 2 apart
        [InlineData("Input 2", "Input")]          // no "Input" style: strip anyway
        [InlineData("Accent1", "Accent1")]
        [InlineData("20% - Accent1 2", "20% - Accent1")]
        public void StyleRoot(string name, string root)
        {
            var names = new[] { "Normal", "Normal 2", "Heading 1", "Heading 2", "Input 2", "Input 3", "Accent1", "20% - Accent1" }
                .ToDictionary(n => n, n => 0, System.StringComparer.OrdinalIgnoreCase);
            Assert.Equal(root, WorkbookStyles.Root(name, names));
        }

        [Fact]
        public void MergesDuplicateStylesThatLookTheSame()
        {
            const string styles = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <fonts count=""3""><font><sz val=""11""/><name val=""Aptos""/></font><font><name val=""Aptos""/><sz val=""11""/></font><font><b/><sz val=""11""/><name val=""Aptos""/></font></fonts>
  <fills count=""2""><fill><patternFill patternType=""none""/></fill><fill><patternFill patternType=""solid""><fgColor rgb=""FFFFFF00""/></patternFill></fill></fills>
  <borders count=""1""><border/></borders>
  <cellStyleXfs count=""5"">
    <xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/>
    <xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0""/>
    <xf numFmtId=""43"" fontId=""0"" fillId=""0"" borderId=""0"" applyFont=""0"" applyFill=""0"" applyBorder=""0"" applyAlignment=""0"" applyProtection=""0""/>
    <xf numFmtId=""43"" fontId=""2"" fillId=""1"" borderId=""0"" applyFont=""0"" applyFill=""0"" applyBorder=""0"" applyAlignment=""0"" applyProtection=""0""/>
    <xf numFmtId=""0"" fontId=""2"" fillId=""0"" borderId=""0""/>
  </cellStyleXfs>
  <cellXfs count=""6"">
    <xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>
    <xf numFmtId=""0"" fontId=""1"" fillId=""0"" borderId=""0"" xfId=""1""/>
    <xf numFmtId=""43"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""2""/>
    <xf numFmtId=""43"" fontId=""2"" fillId=""1"" borderId=""0"" xfId=""3""/>
    <xf numFmtId=""10"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""3""/>
    <xf numFmtId=""0"" fontId=""2"" fillId=""0"" borderId=""0"" xfId=""4""/>
  </cellXfs>
  <cellStyles count=""5"">
    <cellStyle name=""Normal"" xfId=""0"" builtinId=""0""/>
    <cellStyle name=""Normal 2"" xfId=""1""/>
    <cellStyle name=""Comma"" xfId=""2"" builtinId=""3""/>
    <cellStyle name=""Comma 2"" xfId=""3""/>
    <cellStyle name=""Normal 3"" xfId=""4""/>
  </cellStyles>
</styleSheet>";
            const string sheet = @"<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData>
<row r=""1""><c r=""A1"" s=""1""/><c r=""B1"" s=""3""/><c r=""C1"" s=""3""/><c r=""D1"" s=""3""/><c r=""F1"" s=""4""/><c r=""G1"" s=""5""/></row>
<row r=""2""><c r=""B2"" s=""3""/></row>
</sheetData></worksheet>";
            const string workbook = @"<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships""><sheets><sheet name=""Calc"" sheetId=""1"" r:id=""rId1""/></sheets></workbook>";
            const string rels = @"<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""x"" Target=""worksheets/sheet1.xml""/></Relationships>";
            var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            {
                Write(zip, "xl/styles.xml", styles);
                Write(zip, "xl/workbook.xml", workbook);
                Write(zip, "xl/_rels/workbook.xml.rels", rels);
                Write(zip, "xl/worksheets/sheet1.xml", sheet);
            }
            ms.Position = 0;
            using var read = new ZipArchive(ms, ZipArchiveMode.Read);
            var info = WorkbookStyles.Read(read);

            var merges = info.StyleMerges.OrderBy(s => s.Name).ToList();
            // Normal 2: same font written in another attribute order → same look. Normal 3 is bold: different, kept.
            Assert.Equal(new[] { "Comma 2", "Normal 2" }, merges.Select(s => s.Name));
            var normal2 = merges[1];
            Assert.True(normal2.MergeIntoNormal);
            var comma2 = merges[0];
            Assert.Equal("Comma", comma2.MergeInto);
            Assert.False(comma2.MergeIntoNormal);
            // Comma includes only the number format: B1:D1 and B2 match it, F1 sets its own (0.00%).
            var plain = Assert.Single(comma2.Moves, m => m.Keep == StyleParts.None);
            Assert.Equal("Calc", plain.Sheet);
            Assert.Equal(new[] { "B1:D1", "B2" }, plain.Ranges);
            var own = Assert.Single(comma2.Moves, m => m.Keep == StyleParts.Number);
            Assert.Equal(new[] { "F1" }, own.Ranges);
        }

        private static void Write(ZipArchive zip, string name, string text)
        {
            using var w = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
            w.Write(text);
        }
    }
}
