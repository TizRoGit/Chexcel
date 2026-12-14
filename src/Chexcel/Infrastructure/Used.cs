using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Infrastructure
{
    /// <summary>
    /// The part of a sheet that holds something. Excel's UsedRange also counts cells that were only formatted, or that
    /// once held something, so it can reach far beyond the data, up to all 17 billion cells of the sheet. Reading that
    /// in one go runs Excel out of memory.
    /// </summary>
    public static class Used
    {
        /// <summary>Above this many cells, a block is too large to read at once.</summary>
        public const long MaxReadCells = 25_000_000;

        /// <summary>UsedRange trimmed to the first and last rows and columns with a value or formula.</summary>
        public static Excel.Range Content(Excel.Worksheet ws)
        {
            var ur = ws.UsedRange;
            try
            {
                if (ur.Rows.Count * (long)ur.Columns.Count < 200_000) return ur;
                Excel.Range Find(Excel.XlSearchOrder order, Excel.XlSearchDirection dir) =>
                    ur.Find("*", ur.Cells[dir == Excel.XlSearchDirection.xlNext ? ur.Cells.CountLarge : 1], Excel.XlFindLookIn.xlFormulas,
                            Excel.XlLookAt.xlPart, order, dir, false, Type.Missing, Type.Missing);
                var first = Find(Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext);
                if (first == null) return (Excel.Range)ur.Cells[1, 1];
                int r1 = first.Row;
                int c1 = Find(Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlNext).Column;
                int r2 = Find(Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious).Row;
                int c2 = Find(Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious).Column;
                return ws.Range[ws.Cells[r1, c1], ws.Cells[r2, c2]];
            }
            catch (Exception ex)
            {
                Log.Info($"  {ws.Name}: content bounds not found ({ex.Message}); using the used range");
                return ur;
            }
        }

        /// <summary>
        /// <see cref="Content"/>, refusing with a clear message when even that is too large to read in one go
        /// (something typed far from the data, e.g. in the sheet's last cell).
        /// </summary>
        public static Excel.Range Readable(Excel.Worksheet ws)
        {
            var r = Content(ws);
            long n = r.Rows.Count * (long)r.Columns.Count;
            if (n > MaxReadCells)
                throw new TooLargeException($"'{ws.Name}' has content spread over {r.Address[false, false]} ({n:N0} cells), " +
                                            "too large to read. Clear the far-away cells (Ctrl+End goes to the last one) and try again.");
            return r;
        }
    }

    public sealed class TooLargeException : Exception
    {
        public TooLargeException(string message) : base(message) { }
    }
}
