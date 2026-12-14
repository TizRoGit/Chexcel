using System;
using System.Collections.Generic;
using Chexcel.Formats;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Explorer
{
    /// <summary>
    /// Row labels for any cell, using a per-sheet <see cref="LabelProfile"/> built from a sample of the sheet's rows
    /// (whole used range on small sheets, a few bands of rows on big ones). Profiles are cached for a short while, as
    /// a sheet's layout rarely changes. Excel's main thread only.
    /// </summary>
    internal static class SheetLabels
    {
        private const int MaxProfileCols = 150, WholeSheetRows = 2500, Bands = 6, BandRows = 400;
        private static readonly TimeSpan KeepFor = TimeSpan.FromMinutes(2);
        private static readonly Dictionary<string, (DateTime At, LabelProfile Profile)> Cache =
            new Dictionary<string, (DateTime, LabelProfile)>(StringComparer.OrdinalIgnoreCase);

        public static void Forget() => Cache.Clear();

        public static LabelProfile ProfileOf(Excel.Worksheet ws)
        {
            string key;
            try { key = ((Excel.Workbook)ws.Parent).FullName + "|" + ws.Name; }
            catch { return LabelProfile.Build(new object[0][,], 1); }
            if (Cache.TryGetValue(key, out var hit) && DateTime.UtcNow - hit.At < KeepFor) return hit.Profile;
            var profile = Build(ws);
            if (Cache.Count > 200) Cache.Clear();
            Cache[key] = (DateTime.UtcNow, profile);
            return profile;
        }

        private static LabelProfile Build(Excel.Worksheet ws)
        {
            var blocks = new List<object[,]>();
            try
            {
                var ur = Infrastructure.Used.Content(ws);
                int top = ur.Row, rows = ur.Rows.Count, lastCol = ur.Column + ur.Columns.Count - 1;
                int width = Math.Min(lastCol, MaxProfileCols);
                if (width >= 1 && rows >= 1)
                {
                    if (rows <= WholeSheetRows) blocks.Add(Read(ws, top, top + rows - 1, width));
                    else
                    {
                        // Bands spread evenly down the sheet, so each part of a long model is represented.
                        long step = (rows - BandRows) / (Bands - 1);
                        for (int b = 0; b < Bands; b++)
                        {
                            int r1 = top + (int)(step * b);
                            blocks.Add(Read(ws, r1, r1 + BandRows - 1, width));
                        }
                    }
                }
            }
            catch (Exception ex) { Infrastructure.Log.Error("Label profile failed on " + ws.Name, ex); }
            return LabelProfile.Build(blocks, 1);
        }

        private static object[,] Read(Excel.Worksheet ws, int r1, int r2, int width)
        {
            var v = ws.Range[ws.Cells[r1, 1], ws.Cells[r2, width]].Value2;
            if (v is object[,] a) return a;
            var one = new object[1, 1];
            one[0, 0] = v;
            return one;
        }

        /// <summary>Row label of the cell at (row, col): reads the row to its left.</summary>
        public static string RowLabel(Excel.Worksheet ws, int row, int col)
        {
            if (col <= 1) return "";
            try
            {
                int from = Math.Max(1, col - LabelProfile.MaxLookLeft);
                var v = ws.Range[ws.Cells[row, from], ws.Cells[row, col - 1]].Value2;
                if (!(v is object[,] a)) return RowLabel(ws, col, c => c == from ? v : null);
                int lb = a.GetLowerBound(1);
                return RowLabel(ws, col, c => c >= from && c < col ? a[a.GetLowerBound(0), lb + c - from] : null);
            }
            catch { return ""; }
        }

        /// <summary>Column holding the row label of the cell at (row, col), or 0.</summary>
        public static int RowLabelColumn(Excel.Worksheet ws, int row, int col)
        {
            if (col <= 1) return 0;
            try
            {
                int from = Math.Max(1, col - LabelProfile.MaxLookLeft);
                var v = ws.Range[ws.Cells[row, from], ws.Cells[row, col - 1]].Value2;
                var a = v as object[,];
                Func<int, object> at = a == null ? (Func<int, object>)(c => c == from ? v : null)
                    : c => c >= from && c < col ? a[a.GetLowerBound(0), a.GetLowerBound(1) + c - from] : null;
                return ProfileOf(ws).PickColumn(at, col);
            }
            catch { return 0; }
        }

        /// <summary>Row label when the row's values are already in memory: <paramref name="valueAt"/> maps sheet column → value.</summary>
        public static string RowLabel(Excel.Worksheet ws, int col, Func<int, object> valueAt)
        {
            if (col <= 1) return "";
            try { return ProfileOf(ws).Pick(valueAt, col); }
            catch { return ""; }
        }
    }
}
