using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Chexcel.Formula;

namespace Chexcel.Dependencies
{
    /// <summary>
    /// Workbook-wide reverse dependency index. Has no Excel dependency: sheets are fed in as R1C1 formula
    /// arrays plus a callback that returns a representative cell's A1 formula.
    ///
    /// Cells with identical R1C1 formulas form a group; each group's formula is parsed once and its
    /// references stored as templates (absolute bounds or offsets). A dependents query solves each template
    /// backwards for the range of formula-cell positions whose reference would overlap the queried area,
    /// then intersects that with the group's cells. Nothing is stored per cell.
    /// Not thread-safe: use from one thread.
    /// </summary>
    public sealed class DependencyIndex
    {
        private readonly Dictionary<string, List<FormulaGroup>> _groupsBySheet = new Dictionary<string, List<FormulaGroup>>();
        private readonly Dictionary<string, List<(FormulaGroup G, RefTemplate T)>> _byTarget = new Dictionary<string, List<(FormulaGroup, RefTemplate)>>();
        private readonly List<(FormulaGroup G, RefTemplate T)> _threeD = new List<(FormulaGroup, RefTemplate)>();
        private readonly List<FormulaGroup> _nameUsers = new List<FormulaGroup>();
        private readonly Dictionary<string, List<string>> _sheetOrder = new Dictionary<string, List<string>>(); // book key -> sheet names
        private readonly Dictionary<string, NameDef> _names = new Dictionary<string, NameDef>();
        private readonly Dictionary<string, List<(string Book, string Sheet, A1Area Area)>> _flatNames = new Dictionary<string, List<(string, string, A1Area)>>();
        private readonly Dictionary<string, List<TableDef>> _tables = new Dictionary<string, List<TableDef>>(); // book key
        private readonly Dictionary<string, List<DynamicEdge>> _dynamicByTarget = new Dictionary<string, List<DynamicEdge>>();
        private readonly Dictionary<int, FormulaGroup> _groupsById = new Dictionary<int, FormulaGroup>();
        private bool _targetsDirty = true;
        /// <summary>Per sheet: formula cell → its group (built on first use by precedent queries).</summary>
        private readonly Dictionary<string, Dictionary<long, FormulaGroup>> _cellGroups = new Dictionary<string, Dictionary<long, FormulaGroup>>();
        private int _nextId = 1;

        public int FormulaCount => _groupsBySheet.Values.Sum(l => l.Sum(g => g.Cells));
        public int GroupCount => _groupsBySheet.Values.Sum(l => l.Count);

        public FormulaGroup Group(int id) => _groupsById.TryGetValue(id, out var g) ? g : null;

        public IEnumerable<FormulaGroup> Groups(string book, string sheet) =>
            _groupsBySheet.TryGetValue(Keys.Sheet(book, sheet), out var l) ? l : Enumerable.Empty<FormulaGroup>();

        // ===================== workbook metadata =====================

        public void SetSheetOrder(string book, IEnumerable<string> sheets) =>
            _sheetOrder[(book ?? "").ToUpperInvariant()] = sheets.ToList();

        public void SetNames(string book, IEnumerable<NameDef> names)
        {
            string prefix = (book ?? "").ToUpperInvariant() + "|";
            foreach (var k in _names.Keys.Where(k => k.StartsWith(prefix, StringComparison.Ordinal)).ToList()) _names.Remove(k);
            foreach (var n in names)
            {
                if (n.Name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) continue;
                n.Book = book;
                _names[Keys.Name(book, n.Scope, n.Name)] = n;
            }
            _flatNames.Clear();
        }

        public void SetTables(string book, IEnumerable<TableDef> tables)
        {
            var list = tables.ToList();
            foreach (var t in list) t.Book = book;
            _tables[(book ?? "").ToUpperInvariant()] = list;
        }

        public void RemoveBook(string book)
        {
            string prefix = (book ?? "").ToUpperInvariant() + "|";
            foreach (var k in _groupsBySheet.Keys.Where(k => k.StartsWith(prefix, StringComparison.Ordinal)).ToList())
            {
                foreach (var g in _groupsBySheet[k]) _groupsById.Remove(g.Id);
                _groupsBySheet.Remove(k);
            }
            foreach (var k in _dynamicByTarget.Keys.ToList())
                _dynamicByTarget[k].RemoveAll(e => string.Equals(e.Book, book, StringComparison.OrdinalIgnoreCase));
            SetNames(book, Enumerable.Empty<NameDef>());
            _tables.Remove((book ?? "").ToUpperInvariant());
            _sheetOrder.Remove((book ?? "").ToUpperInvariant());
            _targetsDirty = true; _cellGroups.Clear();
        }

        public void RemoveSheet(string book, string sheet)
        {
            var key = Keys.Sheet(book, sheet);
            if (_groupsBySheet.TryGetValue(key, out var old))
                foreach (var g in old) _groupsById.Remove(g.Id);
            _groupsBySheet.Remove(key);
            ClearDynamic(book, sheet);
            _targetsDirty = true; _cellGroups.Clear();
        }

        // ===================== building =====================

        /// <summary>
        /// (Re)builds one sheet. <paramref name="chunks"/> are blocks of the sheet's R1C1 formulas (1-based
        /// object[,] as returned by Range.Formula2R1C1) with the sheet row/column of their top-left cell.
        /// <paramref name="getA1"/> returns the A1 formula of a cell (called once per distinct formula).
        /// </summary>
        public void BuildSheet(string book, string sheet, IEnumerable<(int Row0, int Col0, object[,] R1C1)> chunks, Func<int, int, string> getA1)
        {
            RemoveSheet(book, sheet);
            var byKey = new Dictionary<string, FormulaGroup>(StringComparer.Ordinal);
            var list = new List<FormulaGroup>();

            foreach (var (row0, col0, arr) in chunks)
            {
                if (arr == null) continue;
                int rLo = arr.GetLowerBound(0), rHi = arr.GetUpperBound(0), cLo = arr.GetLowerBound(1), cHi = arr.GetUpperBound(1);
                for (int r = rLo; r <= rHi; r++)
                {
                    int row = row0 + (r - rLo);
                    for (int c = cLo; c <= cHi; c++)
                    {
                        if (!(arr[r, c] is string s) || s.Length < 2 || s[0] != '=') continue;
                        int col = col0 + (c - cLo);
                        if (!byKey.TryGetValue(s, out var g))
                        {
                            g = new FormulaGroup { Id = _nextId++, Book = book, Sheet = sheet, Key = s, RepRow = row, RepCol = col };
                            byKey[s] = g;
                            list.Add(g);
                        }
                        g.Cells++;
                        int last = g.Runs.Count - 1;
                        if (last >= 0 && g.Runs[last].Row == row && g.Runs[last].C2 == col - 1)
                        {
                            var run = g.Runs[last];
                            run.C2 = col;
                            g.Runs[last] = run;
                        }
                        else g.Runs.Add(new Run { Row = row, C1 = col, C2 = col });
                    }
                }
            }

            foreach (var g in list)
            {
                string a1 = null;
                try { a1 = getA1(g.RepRow, g.RepCol); } catch { /* treated as parse failure */ }
                if (string.IsNullOrEmpty(a1)) { g.ParseFailed = true; continue; }
                g.RepFormula = a1;
                var parse = Parser.Parse(a1);
                if (!parse.Ok) g.ParseFailed = true;
                Deep.Run(() => { g.Refs.Clear(); g.Names.Clear(); Extract(parse.Root, g, null); return 0; });
                _groupsById[g.Id] = g;
            }
            _groupsBySheet[Keys.Sheet(book, sheet)] = list;
            _targetsDirty = true; _cellGroups.Clear();
        }

        private void Extract(Node n, FormulaGroup g, HashSet<string> locals)
        { Deep.Check();
            switch (n)
            {
                case RefNode r:
                    g.Refs.Add(Template(r, g));
                    if (r.Spill) g.Dynamic = true;
                    return;

                case NameNode nm:
                {
                    string name = StripParam(nm.Name);
                    if (locals != null && locals.Contains(name)) return;
                    g.Names.Add((nm.Prefix?.Sheet ?? nm.Prefix?.Workbook, name));
                    return;
                }

                case StructuredRefNode s:
                    foreach (var t in StructuredTemplates(s, g)) g.Refs.Add(t);
                    return;

                case FunctionNode fn when (fn.Name == "LET" || fn.Name == "LAMBDA") && fn.Args.Count > 0:
                {
                    var scope = locals != null ? new HashSet<string>(locals, StringComparer.OrdinalIgnoreCase) : new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < fn.Args.Count; i++)
                    {
                        bool isName = fn.Name == "LET" ? (i % 2 == 0 && i < fn.Args.Count - 1) : i < fn.Args.Count - 1;
                        if (isName && fn.Args[i] is NameNode ln) { scope.Add(StripParam(ln.Name)); continue; }
                        Extract(fn.Args[i], g, scope);
                    }
                    return;
                }

                case FunctionNode fn:
                    if (fn.Name == "OFFSET" || fn.Name == "INDIRECT") g.Dynamic = true;
                    foreach (var a in fn.Args) Extract(a, g, locals);
                    return;

                default:
                    foreach (var c in n.Children) Extract(c, g, locals);
                    return;
            }
        }

        private static string StripParam(string name) =>
            name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) ? name.Substring(6) : name;

        private static RefTemplate Template(RefNode r, FormulaGroup g)
        {
            var a = r.Area;
            var t = new RefTemplate
            {
                Book = r.Prefix?.Workbook != null ? Path.GetFileName(r.Prefix.Workbook) : g.Book,
                Sheet = r.Prefix?.Sheet ?? g.Sheet,
                SheetLast = r.Prefix?.SheetLast,
            };
            if (a.Kind == AreaKind.Columns)
            {
                t.R1 = Bound.Absolute(1);
                t.R2 = Bound.Absolute(A1Area.MaxRow);
            }
            else
            {
                t.R1 = a.AbsRow1 ? Bound.Absolute(a.Row1) : Bound.Relative(a.Row1 - g.RepRow);
                t.R2 = a.AbsRow2 ? Bound.Absolute(a.Row2) : Bound.Relative(a.Row2 - g.RepRow);
            }
            if (a.Kind == AreaKind.Rows)
            {
                t.C1 = Bound.Absolute(1);
                t.C2 = Bound.Absolute(A1Area.MaxCol);
            }
            else
            {
                t.C1 = a.AbsCol1 ? Bound.Absolute(a.Col1) : Bound.Relative(a.Col1 - g.RepCol);
                t.C2 = a.AbsCol2 ? Bound.Absolute(a.Col2) : Bound.Relative(a.Col2 - g.RepCol);
            }
            return t;
        }

        /// <summary>Resolves Table[Col], Table[[#This Row],[Col]], [@Col], Table[#All] etc. to templates.</summary>
        private IEnumerable<RefTemplate> StructuredTemplates(StructuredRefNode s, FormulaGroup g)
        {
            if (!_tables.TryGetValue((g.Book ?? "").ToUpperInvariant(), out var tables) || tables.Count == 0) yield break;
            TableDef table = s.Table != null
                ? tables.FirstOrDefault(t => string.Equals(t.Name, s.Table, StringComparison.OrdinalIgnoreCase))
                : tables.FirstOrDefault(t => string.Equals(t.Sheet, g.Sheet, StringComparison.OrdinalIgnoreCase) &&
                                             g.RepRow >= t.TopRow && g.RepRow <= t.BottomRow && g.RepCol >= t.FirstCol && g.RepCol <= t.LastCol);
            if (table == null) yield break;

            string spec = s.Table != null ? s.Text.Substring(s.Table.Length) : s.Text;
            string upper = spec.ToUpperInvariant();
            bool thisRow = upper.Contains("#THIS ROW") || upper.StartsWith("[@", StringComparison.Ordinal);

            // Column names are the bracketed tokens that are not #specifiers.
            var cols = new List<int>();
            foreach (var token in BracketTokens(spec))
            {
                var name = token.TrimStart('@').Trim();
                if (name.Length == 0 || name.StartsWith("#", StringComparison.Ordinal)) continue;
                int idx = table.Columns.FindIndex(c => string.Equals(c, name.Replace("'", ""), StringComparison.OrdinalIgnoreCase));
                if (idx >= 0) cols.Add(idx);
            }
            int c1 = table.FirstCol, c2 = table.LastCol;
            if (cols.Count > 0) { c1 = table.FirstCol + cols.Min(); c2 = table.FirstCol + cols.Max(); }

            var t = new RefTemplate { Book = table.Book, Sheet = table.Sheet, C1 = Bound.Absolute(c1), C2 = Bound.Absolute(c2) };
            if (thisRow)
            {
                t.R1 = Bound.Relative(0);
                t.R2 = Bound.Relative(0);
            }
            else
            {
                int r1 = table.FirstRow, r2 = table.LastRow;
                if (upper.Contains("#ALL")) { r1 = table.TopRow; r2 = table.BottomRow; }
                else if (upper.Contains("#HEADERS") && !upper.Contains("#DATA")) { r1 = r2 = table.HeaderRow; }
                else if (upper.Contains("#TOTALS") && !upper.Contains("#DATA")) { r1 = r2 = table.TotalsRow; }
                else
                {
                    if (upper.Contains("#HEADERS")) r1 = table.TopRow;
                    if (upper.Contains("#TOTALS")) r2 = table.BottomRow;
                }
                if (r1 <= 0 || r2 < r1) yield break;
                t.R1 = Bound.Absolute(r1);
                t.R2 = Bound.Absolute(r2);
            }
            yield return t;
        }

        private static IEnumerable<string> BracketTokens(string spec)
        {
            int depth = 0, start = -1;
            for (int i = 0; i < spec.Length; i++)
            {
                char c = spec[i];
                if (c == '\'' && i + 1 < spec.Length) { i++; continue; }
                if (c == '[') { depth++; start = i + 1; }
                else if (c == ']')
                {
                    if (start >= 0 && i > start && spec.IndexOf('[', start, i - start) < 0) yield return spec.Substring(start, i - start);
                    depth--;
                    start = -1;
                }
            }
        }

        // ===================== dynamic references =====================

        /// <summary>Cells whose formulas contain dynamic references (OFFSET/INDIRECT/spill), for run-time resolution.</summary>
        public IEnumerable<(int Row, int Col)> DynamicCells(string book, string sheet) =>
            Groups(book, sheet).Where(g => g.Dynamic).SelectMany(g => g.AllCells());

        public void ClearDynamic(string book, string sheet)
        {
            foreach (var list in _dynamicByTarget.Values)
                list.RemoveAll(e => string.Equals(e.Book, book, StringComparison.OrdinalIgnoreCase) &&
                                    string.Equals(e.Sheet, sheet, StringComparison.OrdinalIgnoreCase));
        }

        public void AddDynamicEdge(DynamicEdge e)
        {
            var key = Keys.Sheet(e.TBook, e.TSheet);
            if (!_dynamicByTarget.TryGetValue(key, out var list)) _dynamicByTarget[key] = list = new List<DynamicEdge>();
            list.Add(e);
        }

        // ===================== queries =====================

        private void EnsureTargets()
        {
            if (!_targetsDirty) return;
            _byTarget.Clear();
            _threeD.Clear();
            _nameUsers.Clear();
            foreach (var groups in _groupsBySheet.Values)
            {
                foreach (var g in groups)
                {
                    foreach (var t in g.Refs)
                    {
                        if (t.SheetLast != null) { _threeD.Add((g, t)); continue; }
                        var key = Keys.Sheet(t.Book, t.Sheet);
                        if (!_byTarget.TryGetValue(key, out var list)) _byTarget[key] = list = new List<(FormulaGroup, RefTemplate)>();
                        list.Add((g, t));
                    }
                    if (g.Names.Count > 0) _nameUsers.Add(g);
                }
            }
            // Relative names (e.g. "column A of the same row") point somewhere different from each cell that uses them:
            // their relative references become references of the formulas that use them.
            foreach (var g in _nameUsers)
                foreach (var (q, name) in g.Names)
                {
                    var key = ResolveNameKey(g, q, name);
                    if (key == null) continue;
                    foreach (var t in RelativeNameTemplates(key, 0, new HashSet<string>(StringComparer.Ordinal)))
                    {
                        if (t.SheetLast != null) { _threeD.Add((g, t)); continue; }
                        var tk = Keys.Sheet(t.Book, t.Sheet);
                        if (!_byTarget.TryGetValue(tk, out var list)) _byTarget[tk] = list = new List<(FormulaGroup, RefTemplate)>();
                        list.Add((g, t));
                    }
                }
            _targetsDirty = false;
        }

        /// <summary>
        /// True when a reference has a relative row or column. Names are read relative to cell A1 (see IndexManager), so
        /// in a name such a reference moves with the cell using it.
        /// </summary>
        private static bool IsRelative(RefNode r)
        {
            var a = r.Area;
            bool rowRel = a.Kind != AreaKind.Columns && (!a.AbsRow1 || !a.AbsRow2);
            bool colRel = a.Kind != AreaKind.Rows && (!a.AbsCol1 || !a.AbsCol2);
            return rowRel || colRel;
        }

        /// <summary>The relative references of a name (and names it uses), as templates for the cells that use it.</summary>
        private IEnumerable<RefTemplate> RelativeNameTemplates(string key, int depth, HashSet<string> seen)
        {
            if (depth > 10 || !seen.Add(key) || !_names.TryGetValue(key, out var def)) yield break;
            var p = Parser.Parse(def.RefersTo ?? "");
            if (p.Root == null) yield break;
            var home = new FormulaGroup { Book = def.Book, Sheet = def.Scope, RepRow = 1, RepCol = 1 };
            foreach (var n in p.Root.Descendants())
            {
                if (n is RefNode r && IsRelative(r))
                {
                    if (r.Prefix?.Sheet == null && def.Scope == null) continue; // no sheet: can't tell where it points
                    var t = Template(r, home);
                    // An offset past the middle of the sheet is a reference above / left of the cell (Excel wraps round).
                    t.R1 = Wrap(t.R1, A1Area.MaxRow); t.R2 = Wrap(t.R2, A1Area.MaxRow);
                    t.C1 = Wrap(t.C1, A1Area.MaxCol); t.C2 = Wrap(t.C2, A1Area.MaxCol);
                    yield return t;
                }
                else if (n is NameNode nm)
                {
                    var k = ResolveNameKey(home, nm.Prefix?.Sheet, StripParam(nm.Name));
                    if (k != null)
                        foreach (var t in RelativeNameTemplates(k, depth + 1, seen)) yield return t;
                }
            }
        }

        private static Bound Wrap(Bound b, int max) => !b.Abs && b.V > max / 2 ? Bound.Relative(b.V - max) : b;

        /// <summary>All formula cells whose formulas reference any cell of <paramref name="area"/> on the given sheet.</summary>
        public List<DependentHit> Dependents(string book, string sheet, A1Area area, int limit = int.MaxValue, bool includeDynamic = true)
        {
            EnsureTargets();
            var hits = new List<DependentHit>();
            var seen = new HashSet<long>();

            void Add(FormulaGroup g, int row, int col, string via, bool dynamic)
            {
                long id = ((long)g.Id << 34) | ((long)row << 14) | (uint)col;
                if (!seen.Add(id)) return;
                hits.Add(new DependentHit { Book = g.Book, Sheet = g.Sheet, Row = row, Col = col, GroupId = g.Id, Via = via, IsDynamic = dynamic });
            }

            // Direct references on this sheet.
            if (_byTarget.TryGetValue(Keys.Sheet(book, sheet), out var direct))
            {
                foreach (var (g, t) in direct)
                {
                    if (hits.Count >= limit) return hits;
                    CollectTemplateHits(g, t, area, (r, c) => Add(g, r, c, null, false), limit - hits.Count);
                }
            }

            // 3-D references that span this sheet.
            foreach (var (g, t) in _threeD)
            {
                if (hits.Count >= limit) return hits;
                if (!string.Equals(t.Book, book, StringComparison.OrdinalIgnoreCase) || !SheetInSpan(book, t.Sheet, t.SheetLast, sheet)) continue;
                CollectTemplateHits(g, t, area, (r, c) => Add(g, r, c, null, false), limit - hits.Count);
            }

            // Through defined names.
            if (_nameUsers.Count > 0)
            {
                var hitNames = new HashSet<string>(StringComparer.Ordinal);
                foreach (var kv in _names)
                    if (FlatName(kv.Key, 0).Any(a => string.Equals(a.Book, book, StringComparison.OrdinalIgnoreCase) &&
                                                     string.Equals(a.Sheet, sheet, StringComparison.OrdinalIgnoreCase) && a.Area.Intersects(area)))
                        hitNames.Add(kv.Key);
                if (hitNames.Count > 0)
                {
                    foreach (var g in _nameUsers)
                    {
                        foreach (var (qualifier, name) in g.Names)
                        {
                            var key = ResolveNameKey(g, qualifier, name);
                            if (key == null || !hitNames.Contains(key)) continue;
                            foreach (var (r, c) in g.AllCells())
                            {
                                if (hits.Count >= limit) return hits;
                                Add(g, r, c, _names[key].Name, false);
                            }
                        }
                    }
                }
            }

            // Run-time targets of OFFSET/INDIRECT/spill references.
            if (includeDynamic && _dynamicByTarget.TryGetValue(Keys.Sheet(book, sheet), out var dyn))
            {
                foreach (var e in dyn)
                {
                    if (hits.Count >= limit) return hits;
                    if (!e.Area.Intersects(area)) continue;
                    var g = Groups(e.Book, e.Sheet).FirstOrDefault(x => x.Dynamic && Contains(x, e.Row, e.Col));
                    if (g != null) Add(g, e.Row, e.Col, null, true);
                }
            }
            return hits;
        }

        public bool HasDependents(string book, string sheet, A1Area area, bool includeDynamic = true) => Dependents(book, sheet, area, 1, includeDynamic).Count > 0;

        /// <summary>
        /// Every cell within <paramref name="bounds"/> on a sheet that some formula or defined name refers to,
        /// computed in one sweep (much faster than asking per cell). Used by the unused-input and dead-calculation scans.
        /// </summary>
        public CellMask ReferencedCells(string book, string sheet, A1Area bounds)
        {
            EnsureTargets();
            var mask = new CellMask(bounds);
            var seen = new HashSet<(int, int, int, int)>();
            void Mark(A1Area a)
            {
                if (!a.Intersects(bounds)) return;
                if (seen.Add((a.Row1, a.Col1, a.Row2, a.Col2))) mask.Mark(a);
            }

            void MarkTemplate(FormulaGroup g, RefTemplate t)
            {
                if (t.R1.Abs && t.R2.Abs && t.C1.Abs && t.C2.Abs) { Mark(t.AreaFor(0, 0)); return; }
                foreach (var run in g.Runs)
                    for (int c = run.C1; c <= run.C2; c++)
                        Mark(t.AreaFor(run.Row, c));
            }

            if (_byTarget.TryGetValue(Keys.Sheet(book, sheet), out var direct))
                foreach (var (g, t) in direct) MarkTemplate(g, t);
            foreach (var (g, t) in _threeD)
                if (string.Equals(t.Book, book, StringComparison.OrdinalIgnoreCase) && SheetInSpan(book, t.Sheet, t.SheetLast, sheet))
                    MarkTemplate(g, t);

            var usedNames = new HashSet<string>(StringComparer.Ordinal);
            foreach (var g in _nameUsers)
                foreach (var (q, name) in g.Names)
                {
                    var key = ResolveNameKey(g, q, name);
                    if (key != null) usedNames.Add(key);
                }
            foreach (var key in usedNames)
                foreach (var (b, s, area) in FlatName(key, 0))
                    if (string.Equals(b, book, StringComparison.OrdinalIgnoreCase) && string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase))
                        Mark(area);

            if (_dynamicByTarget.TryGetValue(Keys.Sheet(book, sheet), out var dyn))
                foreach (var e in dyn) Mark(e.Area);
            return mask;
        }

        /// <summary>Defined names (keys) that at least one formula uses, directly or through another name.</summary>
        public HashSet<string> UsedNameKeys()
        {
            EnsureTargets();
            var used = new HashSet<string>(StringComparer.Ordinal);
            var queue = new Queue<string>();
            foreach (var g in _nameUsers)
                foreach (var (q, name) in g.Names)
                {
                    var key = ResolveNameKey(g, q, name);
                    if (key != null && used.Add(key)) queue.Enqueue(key);
                }
            // Names used inside other used names.
            while (queue.Count > 0)
            {
                var key = queue.Dequeue();
                if (!_names.TryGetValue(key, out var def)) continue;
                foreach (var nm in Parser.Parse(def.RefersTo ?? "").Root.Descendants().OfType<NameNode>())
                {
                    var g = new FormulaGroup { Book = def.Book, Sheet = def.Scope ?? "" };
                    var k = ResolveNameKey(g, nm.Prefix?.Sheet, StripParam(nm.Name));
                    if (k != null && used.Add(k)) queue.Enqueue(k);
                }
            }
            return used;
        }

        public static string NameKey(string book, string scope, string name) => Keys.Name(book, scope, name);

        /// <summary>
        /// Sheet-to-sheet links: for each (precedent sheet → dependent sheet) pair in a workbook, how many formula
        /// cells on the dependent sheet read from the precedent sheet (directly or through names).
        /// </summary>
        public Dictionary<(string From, string To), (int Cells, string Example)> SheetFlow(string book)
        {
            EnsureTargets();
            var flow = new Dictionary<(string, string), (int, string)>();
            string prefix = (book ?? "").ToUpperInvariant() + "|";
            foreach (var kv in _groupsBySheet)
            {
                if (!kv.Key.StartsWith(prefix, StringComparison.Ordinal)) continue;
                foreach (var g in kv.Value)
                {
                    var sources = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var t in g.Refs)
                    {
                        string from = string.Equals(t.Book, g.Book, StringComparison.OrdinalIgnoreCase) ? t.Sheet : $"[{t.Book}]{t.Sheet}";
                        if (t.SheetLast != null) from += ":" + t.SheetLast;
                        sources.Add(from);
                    }
                    foreach (var (q, name) in g.Names)
                    {
                        var key = ResolveNameKey(g, q, name);
                        if (key == null) continue;
                        foreach (var (b, s, _) in FlatName(key, 0))
                            sources.Add(string.Equals(b, g.Book, StringComparison.OrdinalIgnoreCase) ? s : $"[{b}]{s}");
                    }
                    foreach (var from in sources)
                    {
                        if (string.Equals(from, g.Sheet, StringComparison.OrdinalIgnoreCase)) continue;
                        var k = (from, g.Sheet);
                        flow.TryGetValue(k, out var cur);
                        string example = cur.Item2 ?? $"{g.Sheet}!{A1Area.ColumnName(g.RepCol)}{g.RepRow}";
                        flow[k] = (cur.Item1 + g.Cells, example);
                    }
                }
            }
            return flow;
        }

        private static bool Contains(FormulaGroup g, int row, int col)
        {
            int i = FirstRunAtOrAfter(g.Runs, row);
            for (; i < g.Runs.Count && g.Runs[i].Row == row; i++)
                if (col >= g.Runs[i].C1 && col <= g.Runs[i].C2) return true;
            return false;
        }

        private static void CollectTemplateHits(FormulaGroup g, RefTemplate t, A1Area x, Action<int, int> add, int limit)
        {
            if (!Solve(t.R1, t.R2, x.Row1, x.Row2, out long rLo, out long rHi)) return;
            if (!Solve(t.C1, t.C2, x.Col1, x.Col2, out long cLo, out long cHi)) return;
            if (rLo > g.MaxRow || rHi < g.MinRow) return;

            int count = 0;
            for (int i = FirstRunAtOrAfter(g.Runs, (int)Math.Max(rLo, 0)); i < g.Runs.Count; i++)
            {
                var run = g.Runs[i];
                if (run.Row > rHi) break;
                long a = Math.Max(run.C1, cLo), b = Math.Min(run.C2, cHi);
                for (long c = a; c <= b; c++)
                {
                    add(run.Row, (int)c);
                    if (++count >= limit) return;
                }
            }
        }

        /// <summary>
        /// For one dimension, finds the origins o (formula-cell row or column) for which the reference span
        /// [min(b1(o), b2(o)), max(b1(o), b2(o))] overlaps [x1, x2].
        /// </summary>
        internal static bool Solve(Bound b1, Bound b2, int x1, int x2, out long lo, out long hi)
        {
            lo = long.MinValue / 4;
            hi = long.MaxValue / 4;
            if (b1.Abs && b2.Abs)
            {
                int s1 = Math.Min(b1.V, b2.V), s2 = Math.Max(b1.V, b2.V);
                return s1 <= x2 && s2 >= x1;
            }
            if (!b1.Abs && !b2.Abs)
            {
                int a = Math.Min(b1.V, b2.V), b = Math.Max(b1.V, b2.V);
                lo = (long)x1 - b;
                hi = (long)x2 - a;
                return lo <= hi;
            }
            var abs = b1.Abs ? b1 : b2;
            var rel = b1.Abs ? b2 : b1;
            if (abs.V >= x1 && abs.V <= x2) return true;
            if (abs.V < x1) { lo = (long)x1 - rel.V; return true; }
            hi = (long)x2 - rel.V;
            return true;
        }

        private static int FirstRunAtOrAfter(List<Run> runs, int row)
        {
            int lo = 0, hi = runs.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) >> 1;
                if (runs[mid].Row < row) lo = mid + 1; else hi = mid;
            }
            return lo;
        }

        private bool SheetInSpan(string book, string first, string last, string sheet)
        {
            if (!_sheetOrder.TryGetValue((book ?? "").ToUpperInvariant(), out var order)) return false;
            int i1 = order.FindIndex(s => string.Equals(s, first, StringComparison.OrdinalIgnoreCase));
            int i2 = order.FindIndex(s => string.Equals(s, last, StringComparison.OrdinalIgnoreCase));
            int ix = order.FindIndex(s => string.Equals(s, sheet, StringComparison.OrdinalIgnoreCase));
            if (i1 < 0 || i2 < 0 || ix < 0) return false;
            return ix >= Math.Min(i1, i2) && ix <= Math.Max(i1, i2);
        }

        // ===================== precedents =====================

        private static long CellKey(int row, int col) => ((long)row << 20) | (uint)col;

        private Dictionary<long, FormulaGroup> CellGroups(string book, string sheet)
        {
            var key = Keys.Sheet(book, sheet);
            if (_cellGroups.TryGetValue(key, out var map)) return map;
            map = new Dictionary<long, FormulaGroup>();
            foreach (var g in Groups(book, sheet))
                foreach (var (r, c) in g.AllCells()) map[CellKey(r, c)] = g;
            _cellGroups[key] = map;
            return map;
        }

        /// <summary>The formula group of a cell, or null when the cell holds no formula (as far as the index knows).</summary>
        public FormulaGroup GroupAt(string book, string sheet, int row, int col) =>
            CellGroups(book, sheet).TryGetValue(CellKey(row, col), out var g) ? g : null;

        /// <summary>Whether the index has the sheet (a built sheet of an open workbook).</summary>
        public bool HasSheet(string book, string sheet) => _groupsBySheet.ContainsKey(Keys.Sheet(book, sheet));

        /// <summary>Formula cells inside an area of a sheet.</summary>
        public IEnumerable<(int Row, int Col)> FormulaCellsIn(string book, string sheet, A1Area area)
        {
            var map = CellGroups(book, sheet);
            long size = (long)(area.Row2 - area.Row1 + 1) * (area.Col2 - area.Col1 + 1);
            if (size <= map.Count)
            {
                for (int r = area.Row1; r <= area.Row2; r++)
                    for (int c = area.Col1; c <= area.Col2; c++)
                        if (map.ContainsKey(CellKey(r, c))) yield return (r, c);
            }
            else
                foreach (var k in map.Keys)
                {
                    int r = (int)(k >> 20), c = (int)(k & 0xFFFFF);
                    if (area.Contains(r, c)) yield return (r, c);
                }
        }

        /// <summary>
        /// What one formula cell refers to: areas (other sheets, names and resolved OFFSET / INDIRECT targets included),
        /// names that hold a value rather than a reference, and whether a run-time reference could not be followed.
        /// Null when the cell holds no formula.
        /// </summary>
        public CellPrecedents Precedents(string book, string sheet, int row, int col, bool includeDynamic = true)
        {
            var g = GroupAt(book, sheet, row, col);
            if (g == null) return null;
            var p = new CellPrecedents { Group = g };
            foreach (var t in g.Refs)
            {
                var area = t.AreaFor(row, col);
                if (t.SheetLast == null) { p.Areas.Add((t.Book, t.Sheet, area)); continue; }
                if (_sheetOrder.TryGetValue((t.Book ?? "").ToUpperInvariant(), out var order))
                    foreach (var s in order.Where(s => SheetInSpan(t.Book, t.Sheet, t.SheetLast, s))) p.Areas.Add((t.Book, s, area));
            }
            foreach (var (q, name) in g.Names)
            {
                var key = ResolveNameKey(g, q, name);
                if (key == null) { p.UnknownNames.Add(name); continue; }
                var flat = FlatName(key, 0);
                p.Areas.AddRange(flat);
                foreach (var tt in RelativeNameTemplates(key, 0, new HashSet<string>(StringComparer.Ordinal)))
                    if (tt.SheetLast == null) p.Areas.Add((tt.Book, tt.Sheet, tt.AreaFor(row, col)));
                if (_names.TryGetValue(key, out var def) && flat.Count == 0 && def.Current == null && !NameUsesNames(def))
                    p.ValueNames.Add(def);
            }
            if (g.Dynamic && !includeDynamic) p.Unresolved = true;
            else if (g.Dynamic)
            {
                bool any = false;
                foreach (var list in _dynamicByTarget.Values)
                    foreach (var e in list)
                        if (e.Row == row && e.Col == col && string.Equals(e.Book, book, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(e.Sheet, sheet, StringComparison.OrdinalIgnoreCase))
                        { p.Areas.Add((e.TBook, e.TSheet, e.Area)); any = true; }
                p.Unresolved = !any;
            }
            return p;
        }

        private static bool NameUsesNames(NameDef def)
        {
            var parsed = Parser.Parse(def.RefersTo ?? "");
            return parsed.Root != null && parsed.Root.Descendants().Any(n => n is NameNode || n is RefNode);
        }

        // ===================== names =====================

        /// <summary>Which defined name a formula's name token refers to (sheet scope shadows workbook scope).</summary>
        public string ResolveNameKey(FormulaGroup g, string qualifier, string name)
        {
            if (qualifier != null)
            {
                var k1 = Keys.Name(g.Book, qualifier, name);           // Sheet1!Name (sheet-local)
                if (_names.ContainsKey(k1)) return k1;
                var k2 = Keys.Name(qualifier, null, name);             // Book.xlsx!Name
                return _names.ContainsKey(k2) ? k2 : null;
            }
            var local = Keys.Name(g.Book, g.Sheet, name);
            if (_names.ContainsKey(local)) return local;
            var global = Keys.Name(g.Book, null, name);
            return _names.ContainsKey(global) ? global : null;
        }

        /// <summary>Absolute areas a name ultimately refers to (following names that use other names).</summary>
        public List<(string Book, string Sheet, A1Area Area)> FlatName(string key, int depth)
        {
            if (_flatNames.TryGetValue(key, out var cached)) return cached;
            var result = new List<(string, string, A1Area)>();
            if (depth > 10 || !_names.TryGetValue(key, out var def)) return result;
            _flatNames[key] = result; // guards against cycles

            if (def.Current != null)
                foreach (var (sheet, area) in def.Current) result.Add((def.Book, sheet, area));

            var p = Parser.Parse(def.RefersTo ?? "");
            foreach (var n in p.Root.Descendants())
            {
                if (n is RefNode r && r.Prefix?.SheetLast == null && !IsRelative(r))
                {
                    string book = r.Prefix?.Workbook != null ? Path.GetFileName(r.Prefix.Workbook) : def.Book;
                    string sheet = r.Prefix?.Sheet ?? def.Scope;
                    if (sheet != null) result.Add((book, sheet, r.Area));
                }
                else if (n is NameNode nm)
                {
                    var g = new FormulaGroup { Book = def.Book, Sheet = def.Scope ?? "" };
                    var k = ResolveNameKey(g, nm.Prefix?.Sheet, StripParam(nm.Name));
                    if (k != null && k != key) result.AddRange(FlatName(k, depth + 1));
                }
            }
            return result;
        }
    }
}
