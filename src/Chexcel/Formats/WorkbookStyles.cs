using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Chexcel.Formats
{
    /// <summary>A custom number format of the workbook and how much it is used.</summary>
    public sealed class NumberFormatInfo
    {
        public int Id;
        public string Code;
        public long Cells;            // cells, rows and columns formatted with it
        public bool UsedElsewhere;    // by a kept style or a pivot table
        public string MergeInto;      // set when an identical-looking format is used more
        public bool Used => Cells > 0 || UsedElsewhere;
    }

    /// <summary>Formatting kinds a style can include (Excel's Style.IncludeNumber, IncludeFont, …).</summary>
    [Flags]
    public enum StyleParts
    {
        None = 0, Number = 1, Font = 2, Fill = 4, Border = 8, Alignment = 16, Protection = 32,
        All = Number | Font | Fill | Border | Alignment | Protection,
    }

    /// <summary>A cell style of the workbook and how much it is used.</summary>
    public sealed class CellStyleInfo
    {
        public string Name;
        public bool BuiltIn;
        public long Cells;
        public int XfId;
        /// <summary>A style that looks the same and has the same name apart from a number ("Normal 2" → "Normal").</summary>
        public string MergeInto;
        public bool MergeIntoNormal;
        /// <summary>Whole rows or columns use the style: their cells can't be moved one by one.</summary>
        public bool OnRowsOrColumns;
        /// <summary>
        /// For a merge into a style other than Normal: the cells to restyle, by sheet and by the formatting kinds the
        /// cells override (those must be left alone when the kept style is applied). Addresses are A1 ranges.
        /// </summary>
        public List<StyleMove> Moves = new List<StyleMove>();
    }

    public sealed class StyleMove
    {
        public string Sheet;
        public StyleParts Keep;          // formatting kinds the cells set themselves
        public List<string> Ranges = new List<string>();
    }

    /// <summary>
    /// Reads a saved .xlsx / .xlsm package (a copy of the open workbook) and works out which custom number formats
    /// and cell styles are used by any cell, row or column, which formats and styles are interchangeable, and so what
    /// can be removed or merged safely. No Excel dependency.
    /// </summary>
    public sealed class WorkbookStyles
    {
        public List<NumberFormatInfo> NumberFormats { get; } = new List<NumberFormatInfo>();
        public List<CellStyleInfo> Styles { get; } = new List<CellStyleInfo>();

        public IEnumerable<CellStyleInfo> UnusedStyles => Styles.Where(s => !s.BuiltIn && s.Cells == 0);
        public IEnumerable<NumberFormatInfo> UnusedFormats => NumberFormats.Where(f => !f.Used && f.MergeInto == null);
        public IEnumerable<NumberFormatInfo> Merges => NumberFormats.Where(f => f.MergeInto != null);
        /// <summary>Used styles that can be merged into an identical one.</summary>
        public IEnumerable<CellStyleInfo> StyleMerges => Styles.Where(s => s.MergeInto != null && s.Cells > 0 && (s.MergeIntoNormal || !s.OnRowsOrColumns));
        /// <summary>Duplicates that can't be merged because whole rows or columns use them.</summary>
        public IEnumerable<CellStyleInfo> StyleMergesBlocked => Styles.Where(s => s.MergeInto != null && s.Cells > 0 && !s.MergeIntoNormal && s.OnRowsOrColumns);

        private sealed class Xf
        {
            public int NumFmt, Font, Fill, Border, XfId;
            public string Alignment = "", Protection = "";
            public StyleParts Includes = StyleParts.All; // style records only
        }

        public static WorkbookStyles Read(string path)
        {
            using (var zip = ZipFile.OpenRead(path)) return Read(zip);
        }

        public static WorkbookStyles Read(ZipArchive zip)
        {
            var result = new WorkbookStyles();
            var stylesEntry = Entry(zip, "xl/styles.xml");
            if (stylesEntry == null) return result;

            XDocument doc;
            using (var s = stylesEntry.Open()) doc = XDocument.Load(XmlReader.Create(s, Settings()));
            var root = doc.Root;
            IEnumerable<XElement> Section(string name, string item) =>
                root.Elements().Where(e => e.Name.LocalName == name).Elements().Where(e => e.Name.LocalName == item);

            var numFmts = new Dictionary<int, string>();
            foreach (var e in Section("numFmts", "numFmt"))
                if (int.TryParse((string)e.Attribute("numFmtId"), out int id)) numFmts[id] = (string)e.Attribute("formatCode") ?? "";
            var fonts = Section("fonts", "font").Select(Flat).ToList();
            var fills = Section("fills", "fill").Select(Flat).ToList();
            var borders = Section("borders", "border").Select(Flat).ToList();
            var styleXfs = Section("cellStyleXfs", "xf").Select(e => ReadXf(e, true)).ToList();
            var cellXfs = Section("cellXfs", "xf").Select(e => ReadXf(e, false)).ToList();
            var styles = Section("cellStyles", "cellStyle")
                .Select(e => ((string)e.Attribute("name") ?? "", Int((string)e.Attribute("xfId")), e.Attribute("builtinId") != null, Int((string)e.Attribute("builtinId"))))
                .ToList();

            string Code(int id) => numFmts.TryGetValue(id, out var c) ? Formats.NumberFormats.Canonical(c) : "#" + id;
            string Part(List<string> list, int i) => i >= 0 && i < list.Count ? list[i] : "";
            string Value(Xf x, StyleParts p)
            {
                switch (p)
                {
                    case StyleParts.Number: return Code(x.NumFmt);
                    case StyleParts.Font: return Part(fonts, x.Font);
                    case StyleParts.Fill: return Part(fills, x.Fill);
                    case StyleParts.Border: return Part(borders, x.Border);
                    case StyleParts.Alignment: return x.Alignment;
                    default: return x.Protection;
                }
            }
            var parts = new[] { StyleParts.Number, StyleParts.Font, StyleParts.Fill, StyleParts.Border, StyleParts.Alignment, StyleParts.Protection };
            string Look(Xf x) => string.Join("|", parts.Select(p => (x.Includes & p) != 0 ? Value(x, p) : "-"));

            foreach (var (name, xfId, builtIn, _) in styles)
                result.Styles.Add(new CellStyleInfo { Name = name, XfId = xfId, BuiltIn = builtIn });
            // Excel saves a built-in style only once something uses it, but it always exists in Excel. The number-only
            // ones have fixed definitions, so copies of them ("Comma 2") can still be matched.
            foreach (var (name, numFmt) in NumberStyles)
                if (!result.Styles.Any(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)))
                {
                    styleXfs.Add(new Xf { NumFmt = numFmt, Includes = StyleParts.Number });
                    result.Styles.Add(new CellStyleInfo { Name = name, XfId = styleXfs.Count - 1, BuiltIn = true });
                }

            // Duplicate styles: same look, and the same name apart from trailing numbers ("Normal 2", "Heading 1 2").
            var byName = result.Styles.GroupBy(s => s.Name, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            var normal = styles.Where(s => s.Item3 && s.Item4 == 0).Select(s => s.Item1).FirstOrDefault() ?? "Normal";
            var groups = result.Styles
                .Where(s => s.XfId >= 0 && s.XfId < styleXfs.Count)
                .GroupBy(s => Root(s.Name, byName).ToLowerInvariant() + "\n" + Look(styleXfs[s.XfId]))
                .Where(g => g.Count() > 1 && g.Any(s => !s.BuiltIn))
                .ToList();
            var candidates = new HashSet<int>();   // style xfs of styles that may be merged away
            foreach (var g in groups)
                foreach (var s in g.Where(s => !s.BuiltIn)) candidates.Add(s.XfId);

            // Usage: how many cells / rows / columns use each cellXfs entry; and where the candidates' cells are.
            var xfUse = new long[Math.Max(1, cellXfs.Count)];
            xfUse[0] = 1; // the default format of every unformatted cell
            var collect = new bool[xfUse.Length];
            for (int i = 0; i < cellXfs.Count; i++) collect[i] = candidates.Contains(cellXfs[i].XfId);
            var runs = new Dictionary<(string Sheet, int Xf), List<string>>();
            var onRows = new HashSet<int>();   // style xfs used by row / column formats
            var pivotNumFmts = new HashSet<int>();
            var sheetNames = SheetNames(zip);
            foreach (var e in zip.Entries)
            {
                string n = e.FullName;
                bool sheet = n.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase) ||
                             n.StartsWith("xl/macrosheets/", StringComparison.OrdinalIgnoreCase) ||
                             n.StartsWith("xl/dialogsheets/", StringComparison.OrdinalIgnoreCase);
                bool pivot = n.StartsWith("xl/pivotTables/", StringComparison.OrdinalIgnoreCase) || n.StartsWith("xl/pivotCache/", StringComparison.OrdinalIgnoreCase);
                if (!n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || n.Contains("/_rels/") || !(sheet || pivot)) continue;
                sheetNames.TryGetValue(n.ToLowerInvariant(), out var sheetName);
                var run = new RunBuilder(sheetName, runs);
                using (var r = XmlReader.Create(e.Open(), Settings()))
                {
                    while (r.Read())
                    {
                        if (r.NodeType != XmlNodeType.Element) continue;
                        if (pivot)
                        {
                            if (int.TryParse(r.GetAttribute("numFmtId"), out int pid)) pivotNumFmts.Add(pid);
                            continue;
                        }
                        string local = r.LocalName;
                        string attr = local == "c" ? "s" : local == "row" ? "s" : local == "col" ? "style" : null;
                        if (attr == null) continue;
                        if (local == "row" && r.GetAttribute("customFormat") != "1") continue;
                        int s = Int(r.GetAttribute(attr));
                        if (s <= 0 || s >= xfUse.Length) continue;
                        xfUse[s]++;
                        if (!collect[s]) continue;
                        if (local == "c") run.Add(s, r.GetAttribute("r"));
                        else onRows.Add(cellXfs[s].XfId);
                    }
                }
                run.Flush();
            }

            // Styles: used when a used cell format is based on them.
            var styleUse = new Dictionary<int, long>();
            for (int i = 0; i < cellXfs.Count; i++)
                if (xfUse[i] > 0) styleUse[cellXfs[i].XfId] = (styleUse.TryGetValue(cellXfs[i].XfId, out var u) ? u : 0) + xfUse[i];
            foreach (var st in result.Styles)
                st.Cells = styleUse.TryGetValue(st.XfId, out var c) ? c : 0;

            // Merge duplicates into the built-in style, else the one named like the root, else the most used.
            foreach (var g in groups)
            {
                string rootName = Root(g.First().Name, byName);
                var keep = g.OrderByDescending(s => s.BuiltIn)
                            .ThenByDescending(s => string.Equals(s.Name, rootName, StringComparison.OrdinalIgnoreCase))
                            .ThenByDescending(s => s.Cells)
                            .ThenBy(s => s.Name.Length).First();
                var k = styleXfs[keep.XfId];
                foreach (var s in g)
                {
                    if (s == keep || s.BuiltIn) continue;
                    s.MergeInto = keep.Name;
                    s.MergeIntoNormal = keep.BuiltIn && string.Equals(keep.Name, normal, StringComparison.OrdinalIgnoreCase);
                    s.OnRowsOrColumns = onRows.Contains(s.XfId);
                    if (s.MergeIntoNormal || s.Cells == 0) continue;
                    // Cells keep whatever they set themselves: a kind the kept style includes but whose value differs.
                    var moves = new Dictionary<(string, StyleParts), StyleMove>();
                    foreach (var kv in runs)
                    {
                        var x = cellXfs[kv.Key.Xf];
                        if (x.XfId != s.XfId) continue;
                        var mask = StyleParts.None;
                        foreach (var p in parts)
                            if ((k.Includes & p) != 0 && Value(x, p) != Value(k, p)) mask |= p;
                        if (!moves.TryGetValue((kv.Key.Sheet, mask), out var m))
                            moves[(kv.Key.Sheet, mask)] = m = new StyleMove { Sheet = kv.Key.Sheet, Keep = mask };
                        m.Ranges.AddRange(kv.Value);
                    }
                    s.Moves = moves.Values.ToList();
                }
            }

            // Number formats (custom ones only: ids 164 and up are the workbook's own).
            var fmtUse = new Dictionary<int, long>();
            for (int i = 0; i < cellXfs.Count; i++)
                if (xfUse[i] > 0) fmtUse[cellXfs[i].NumFmt] = (fmtUse.TryGetValue(cellXfs[i].NumFmt, out var u) ? u : 0) + xfUse[i];
            var keptStyleFormats = new HashSet<int>();
            foreach (var st in result.Styles.Where(s => s.BuiltIn || s.Cells > 0))
                if (st.XfId >= 0 && st.XfId < styleXfs.Count) keptStyleFormats.Add(styleXfs[st.XfId].NumFmt);
            foreach (var kv in numFmts.OrderBy(k => k.Key))
            {
                if (kv.Key < 164) continue;
                result.NumberFormats.Add(new NumberFormatInfo
                {
                    Id = kv.Key,
                    Code = kv.Value,
                    Cells = fmtUse.TryGetValue(kv.Key, out var u) ? u : 0,
                    UsedElsewhere = keptStyleFormats.Contains(kv.Key) || pivotNumFmts.Contains(kv.Key),
                });
            }

            // Identical-looking formats: keep the most used spelling, merge the others into it. A format used by a
            // style or pivot table is never merged away (those references can't be rewritten from Excel).
            foreach (var group in result.NumberFormats.GroupBy(f => Formats.NumberFormats.Canonical(f.Code)).Where(g => g.Count() > 1))
            {
                var keep = group.OrderByDescending(f => f.UsedElsewhere).ThenByDescending(f => f.Cells).ThenBy(f => f.Id).First();
                foreach (var f in group)
                    if (f != keep && !f.UsedElsewhere) f.MergeInto = keep.Code;
            }
            return result;
        }

        /// <summary>Built-in styles that only set a number format (built-in format ids).</summary>
        private static readonly (string Name, int NumFmt)[] NumberStyles =
        {
            ("Comma", 43), ("Comma [0]", 41), ("Currency", 44), ("Currency [0]", 42), ("Percent", 9),
        };

        private static readonly Regex TrailingNumber = new Regex(@"^(.*?)[ _]+\d+$");

        /// <summary>
        /// The name without its copy numbers, so copies group with their original: "Normal 2 3" → "Normal";
        /// "Heading 1 2" → the root of "Heading 1" (a style of that name exists); "Input 2" and "Input 3" with no
        /// "Input" → "Input". Only styles that also look the same are merged, so "Heading 1" / "Heading 2" stay apart.
        /// </summary>
        public static string Root<T>(string name, IDictionary<string, T> styles)
        {
            var chain = new List<string>();
            for (var n = name; ;)
            {
                var m = TrailingNumber.Match(n);
                if (!m.Success || m.Groups[1].Value.Trim().Length == 0) break;
                n = m.Groups[1].Value.Trim();
                chain.Add(n);
            }
            if (chain.Count == 0) return name;
            var nearest = chain.FirstOrDefault(styles.ContainsKey);
            return nearest != null ? Root(nearest, styles) : chain[chain.Count - 1];
        }

        /// <summary>Collects cell references into row runs ("A5:D5") per sheet and cell format.</summary>
        private sealed class RunBuilder
        {
            private readonly string _sheet;
            private readonly Dictionary<(string, int), List<string>> _runs;
            private int _xf = -1, _row, _c0, _c1;

            public RunBuilder(string sheet, Dictionary<(string, int), List<string>> runs) { _sheet = sheet; _runs = runs; }

            public void Add(int xf, string reference)
            {
                if (_sheet == null || !ParseRef(reference, out int col, out int row)) return;
                if (xf == _xf && row == _row && col == _c1 + 1) { _c1 = col; return; }
                Flush();
                _xf = xf; _row = row; _c0 = _c1 = col;
            }

            public void Flush()
            {
                if (_xf < 0) return;
                if (!_runs.TryGetValue((_sheet, _xf), out var list)) _runs[(_sheet, _xf)] = list = new List<string>();
                list.Add(_c0 == _c1 ? Col(_c0) + _row : Col(_c0) + _row + ":" + Col(_c1) + _row);
                _xf = -1;
            }
        }

        private static bool ParseRef(string r, out int col, out int row)
        {
            col = 0; row = 0;
            if (string.IsNullOrEmpty(r)) return false;
            int i = 0;
            while (i < r.Length && char.IsLetter(r[i])) col = col * 26 + (char.ToUpperInvariant(r[i++]) - 'A' + 1);
            return col > 0 && int.TryParse(r.Substring(i), out row) && row > 0;
        }

        private static string Col(int c)
        {
            string s = "";
            for (; c > 0; c = (c - 1) / 26) s = (char)('A' + (c - 1) % 26) + s;
            return s;
        }

        /// <summary>Sheet part path (lower case, e.g. "xl/worksheets/sheet1.xml") → sheet name.</summary>
        private static Dictionary<string, string> SheetNames(ZipArchive zip)
        {
            var result = new Dictionary<string, string>();
            var wbEntry = Entry(zip, "xl/workbook.xml");
            var relsEntry = Entry(zip, "xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) return result;
            XDocument wb, rels;
            using (var s = wbEntry.Open()) wb = XDocument.Load(XmlReader.Create(s, Settings()));
            using (var s = relsEntry.Open()) rels = XDocument.Load(XmlReader.Create(s, Settings()));
            var targets = rels.Root.Elements().Where(e => e.Name.LocalName == "Relationship")
                .ToDictionary(e => (string)e.Attribute("Id") ?? "", e => (string)e.Attribute("Target") ?? "");
            foreach (var sh in wb.Descendants().Where(e => e.Name.LocalName == "sheet"))
            {
                var id = sh.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
                if (id == null || !targets.TryGetValue(id, out var t)) continue;
                t = t.StartsWith("/") ? t.Substring(1) : "xl/" + t;
                result[t.ToLowerInvariant()] = (string)sh.Attribute("name");
            }
            return result;
        }

        private static Xf ReadXf(XElement e, bool style)
        {
            var x = new Xf
            {
                NumFmt = Int((string)e.Attribute("numFmtId")),
                Font = Int((string)e.Attribute("fontId")),
                Fill = Int((string)e.Attribute("fillId")),
                Border = Int((string)e.Attribute("borderId")),
                XfId = Int((string)e.Attribute("xfId")),
                Alignment = Flat(e.Elements().FirstOrDefault(c => c.Name.LocalName == "alignment")),
                Protection = Flat(e.Elements().FirstOrDefault(c => c.Name.LocalName == "protection")),
            };
            if (style)
            {
                // In a style record a missing applyX means the style includes X.
                bool Inc(string a) => (string)e.Attribute(a) != "0" && (string)e.Attribute(a) != "false";
                x.Includes = (Inc("applyNumberFormat") ? StyleParts.Number : 0) | (Inc("applyFont") ? StyleParts.Font : 0) |
                             (Inc("applyFill") ? StyleParts.Fill : 0) | (Inc("applyBorder") ? StyleParts.Border : 0) |
                             (Inc("applyAlignment") ? StyleParts.Alignment : 0) | (Inc("applyProtection") ? StyleParts.Protection : 0);
            }
            return x;
        }

        /// <summary>An element as text with attributes and children in a fixed order (so equal formatting compares equal).</summary>
        private static string Flat(XElement e)
        {
            if (e == null) return "";
            var attrs = e.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal)
                         .Select(a => a.Name.LocalName + "=" + a.Value);
            return "<" + e.Name.LocalName + " " + string.Join(" ", attrs) + ">" + string.Concat(e.Elements().Select(Flat).OrderBy(x => x, StringComparer.Ordinal)) + "</>";
        }

        private static ZipArchiveEntry Entry(ZipArchive zip, string name) =>
            zip.Entries.FirstOrDefault(e => e.FullName.Equals(name, StringComparison.OrdinalIgnoreCase));

        private static int Int(string s) => int.TryParse(s, out int v) ? v : 0;

        private static XmlReaderSettings Settings() => new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, DtdProcessing = DtdProcessing.Prohibit };
    }
}
