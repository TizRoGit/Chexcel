using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Paste duplicate and paste link, both from a normal Ctrl+C (the source range is read from Excel's "Link"
    /// clipboard format). Paste duplicate pastes the exact formulas and values, references unshifted; paste link
    /// puts a formula pointing at each copied cell. Excel thread only.
    /// </summary>
    internal static class PasteDuplicate
    {
        private static readonly Regex LinkArea = new Regex(@"^R(\d+)C(\d+)(?::R(\d+)C(\d+))?$", RegexOptions.Compiled);

        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        /// <summary>Paste Duplicate: paste the copied cells' exact contents into the selection.</summary>
        public static void Paste()
        {
            if (!(App.Selection is Excel.Range dest)) return;
            var source = FindSource();
            if (source == null)
            {
                App.StatusBar = "Chexcel: copy some cells first (Ctrl+C), then paste duplicate.";
                return;
            }

            var snap = CellSnapshot.Take(source);
            var destWs = (Excel.Worksheet)dest.Worksheet;
            var destBook = ((Excel.Workbook)destWs.Parent).Name;

            // Tile like Excel: if the selection is an exact multiple of the source shape, fill it; else paste once.
            int destRows = dest.Rows.Count, destCols = dest.Columns.Count;
            int tilesDown = destRows % snap.Rows == 0 && destRows >= snap.Rows ? destRows / snap.Rows : 1;
            int tilesAcross = destCols % snap.Cols == 0 && destCols >= snap.Cols ? destCols / snap.Cols : 1;
            if (dest.Areas.Count > 1) { tilesDown = tilesAcross = 1; }
            int outRows = snap.Rows * tilesDown, outCols = snap.Cols * tilesAcross;

            var top = (Excel.Range)dest.Areas[1].Cells[1, 1];
            Excel.Range target = destWs.Range[top, destWs.Cells[top.Row + outRows - 1, top.Column + outCols - 1]];

            // References to cells inside the copied block move with it (a total still adds up the pasted rows);
            // every other reference stays exactly as it was.
            bool sameSheet = destBook == snap.Book && destWs.Name == snap.Sheet;
            var block = Formula.A1Area.FromRange(snap.Row, snap.Col, snap.Row + snap.Rows - 1, snap.Col + snap.Cols - 1);
            int internalRefs = 0;
            var contents = CellSnapshot.New(outRows, outCols);
            for (int r = 1; r <= outRows; r++)
                for (int c = 1; c <= outCols; c++)
                {
                    object v = snap.Contents[(r - 1) % snap.Rows + 1, (c - 1) % snap.Cols + 1];
                    if (v is string f && f.StartsWith("=", StringComparison.Ordinal))
                    {
                        int dRow = top.Row + (r - 1) / snap.Rows * snap.Rows - snap.Row;
                        int dCol = top.Column + (c - 1) / snap.Cols * snap.Cols - snap.Col;
                        string shifted = Formula.BlockShift.Shift(f, block, snap.Sheet, dRow, dCol, sameSheet);
                        if (!ReferenceEquals(shifted, f) && shifted != f) internalRefs++;
                        v = shifted;
                    }
                    contents[r, c] = v;
                }

            UndoManager.Record("paste duplicate", new[] { target });
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try { CellSnapshot.Write(target, contents); }
            finally { App.ScreenUpdating = screen; }
            target.Select();

            string note = (internalRefs > 0 ? $"; {internalRefs:N0} {(internalRefs == 1 ? "formula keeps its" : "formulas keep their")} links within the block" : "") +
                          (!sameSheet ? " (other references without a sheet name now point at this sheet)" : "");
            int count = outRows * outCols;
            App.StatusBar = $"Chexcel: pasted {count:N0} {(count == 1 ? "cell" : "cells")} exactly into {target.Address[false, false]}{note}.";
            UndoManager.RegisterExcelUndo();
        }

        /// <summary>
        /// Paste Link: a link to each copied cell (=Sheet!B4), relative so it can be filled on. Blank source cells are
        /// linked too, like Excel's Paste Link. The pasted block has the copied block's shape.
        /// </summary>
        public static void PasteLink()
        {
            if (!(App.Selection is Excel.Range dest)) return;
            var source = FindSource();
            if (source == null) { App.StatusBar = "Chexcel: copy some cells first (Ctrl+C), then paste link."; return; }

            var srcWs = (Excel.Worksheet)source.Worksheet;
            var destWs = (Excel.Worksheet)dest.Worksheet;
            string srcBook = ((Excel.Workbook)srcWs.Parent).Name, destBook = ((Excel.Workbook)destWs.Parent).Name;
            string prefix = Formula.SheetRef.Prefix(srcBook, srcWs.Name, destBook, destWs.Name);

            int rows = source.Rows.Count, cols = source.Columns.Count;
            int r0 = source.Row, c0 = source.Column;
            var top = (Excel.Range)dest.Areas[1].Cells[1, 1];
            if (top.Row + rows - 1 > destWs.Rows.Count || top.Column + cols - 1 > destWs.Columns.Count)
            { App.StatusBar = "Chexcel: the copied block does not fit below/right of the selection."; return; }
            Excel.Range target = destWs.Range[top, destWs.Cells[top.Row + rows - 1, top.Column + cols - 1]];

            var formulas = CellSnapshot.New(rows, cols);
            for (int r = 1; r <= rows; r++)
                for (int c = 1; c <= cols; c++)
                    formulas[r, c] = "=" + prefix + Formula.A1Area.FromRange(r0 + r - 1, c0 + c - 1, r0 + r - 1, c0 + c - 1).ToAddress();

            UndoManager.Record("paste link", new[] { target });
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try { target.Formula = formulas; }
            finally { App.ScreenUpdating = screen; }
            target.Select();
            int count = rows * cols;
            App.StatusBar = $"Chexcel: linked {count:N0} {(count == 1 ? "cell" : "cells")} in {target.Address[false, false]} to {prefix}{source.Address[false, false]}.";
            UndoManager.RegisterExcelUndo();
        }

        /// <summary>The range Excel has on the clipboard (marching ants), or null.</summary>
        private static Excel.Range FindSource()
        {
            // Excel's "Link" clipboard format: "Excel\0[path\][Book]Sheet\0R1C1:R2C2\0\0".
            int mode = 0;
            try { mode = (int)App.CutCopyMode; } catch { }
            if (mode == 0) return null;
            var link = ReadLinkFormat();
            return link == null ? null : Resolve(link.Value.Book, link.Value.Sheet, link.Value.Area);
        }

        private static (string Book, string Sheet, string Area)? ReadLinkFormat()
        {
            try
            {
                var data = System.Windows.Forms.Clipboard.GetData("Link");
                string text = null;
                if (data is MemoryStream ms) text = Encoding.Default.GetString(ms.ToArray());
                else if (data is string s) text = s;
                if (text == null) return null;
                var parts = text.Split('\0');
                if (parts.Length < 3) return null;
                string topic = parts[1], area = parts[2];
                int lb = topic.LastIndexOf('['), rb = topic.LastIndexOf(']');
                if (lb < 0 || rb < lb) return null;
                return (topic.Substring(lb + 1, rb - lb - 1), topic.Substring(rb + 1), area);
            }
            catch (Exception ex)
            {
                Log.Error("Reading clipboard Link format failed", ex);
                return null;
            }
        }

        private static Excel.Range Resolve(string book, string sheet, string area)
        {
            var m = LinkArea.Match(area);
            if (!m.Success) return null;
            try
            {
                var ws = (Excel.Worksheet)App.Workbooks[book].Worksheets[sheet];
                int r1 = int.Parse(m.Groups[1].Value), c1 = int.Parse(m.Groups[2].Value);
                int r2 = m.Groups[3].Success ? int.Parse(m.Groups[3].Value) : r1;
                int c2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : c1;
                return ws.Range[ws.Cells[r1, c1], ws.Cells[r2, c2]];
            }
            catch { return null; }
        }
    }
}
