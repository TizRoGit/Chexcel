using System;
using System.Collections.Generic;
using System.Windows.Forms;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    internal enum CommentScope { Selection, Sheet, Workbook }

    /// <summary>Deletes notes (classic comments) and threaded comments. Excel thread.</summary>
    internal static class Comments
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Delete(CommentScope scope)
        {
            if (!(App.ActiveSheet is Excel.Worksheet active)) return;
            var sel = App.Selection as Excel.Range;
            if (scope == CommentScope.Selection && sel == null) return;

            var sheets = new List<Excel.Worksheet>();
            if (scope == CommentScope.Workbook)
                foreach (Excel.Worksheet ws in ((Excel.Workbook)active.Parent).Worksheets) sheets.Add(ws);
            else sheets.Add(active);

            // Count first, so the confirmation says exactly what goes.
            int notes = 0, threads = 0, locked = 0;
            foreach (var ws in sheets)
            {
                var area = scope == CommentScope.Selection ? sel : null;
                notes += CountNotes(ws, area);
                threads += CountThreads(ws, area);
                if (ws.ProtectContents) locked++;
            }
            string where = scope == CommentScope.Selection ? sel.Address[false, false]
                         : scope == CommentScope.Sheet ? "sheet " + active.Name
                         : "all " + sheets.Count + " sheets";
            if (notes + threads == 0) { App.StatusBar = $"Chexcel: no notes or comments in {where}."; return; }
            if (locked > 0) { App.StatusBar = "Chexcel: unprotect the sheet(s) first: notes cannot be deleted on a protected sheet."; return; }

            string what = Describe(notes, threads);
            var answer = MessageBox.Show(new ExcelWindow(),
                $"Delete {what} from {where}?\n\nThis cannot be undone with Ctrl+Z.",
                "Chexcel – Delete comments and notes", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.OK) return;

            foreach (var ws in sheets)
            {
                try
                {
                    var target = scope == CommentScope.Selection ? sel : ws.Cells;
                    DeleteThreads(ws, scope == CommentScope.Selection ? sel : null);
                    target.ClearComments();
                }
                catch (Exception ex) { Log.Error("Delete comments on " + ws.Name, ex); }
            }
            App.StatusBar = $"Chexcel: deleted {what} from {where}.";
        }

        private static string Describe(int notes, int threads)
        {
            var parts = new List<string>();
            if (notes > 0) parts.Add(notes == 1 ? "1 note" : $"{notes:N0} notes");
            if (threads > 0) parts.Add(threads == 1 ? "1 comment thread" : $"{threads:N0} comment threads");
            return string.Join(" and ", parts);
        }

        private static int CountNotes(Excel.Worksheet ws, Excel.Range area)
        {
            try
            {
                if (area == null) return ws.Comments.Count;
                int n = 0;
                foreach (Excel.Comment c in ws.Comments)
                    if (Inside((Excel.Range)c.Parent, area)) n++;
                return n;
            }
            catch { return 0; }
        }

        /// <summary>Threaded comments (Excel 365). Late-bound: older Excel versions do not have them.</summary>
        internal static IEnumerable<dynamic> Threads(Excel.Worksheet ws)
        {
            dynamic all;
            try { all = ((dynamic)ws).CommentsThreaded; }
            catch { yield break; }
            int count;
            try { count = all.Count; } catch { yield break; }
            for (int i = 1; i <= count; i++)
            {
                dynamic t;
                try { t = all.Item(i); } catch { continue; }
                yield return t;
            }
        }

        private static int CountThreads(Excel.Worksheet ws, Excel.Range area)
        {
            int n = 0;
            foreach (var t in Threads(ws))
            {
                try { if (area == null || Inside((Excel.Range)t.Parent, area)) n++; } catch { }
            }
            return n;
        }

        private static void DeleteThreads(Excel.Worksheet ws, Excel.Range area)
        {
            // Collect first: deleting while iterating shifts the collection.
            var doomed = new List<dynamic>();
            foreach (var t in Threads(ws))
            {
                try { if (area == null || Inside((Excel.Range)t.Parent, area)) doomed.Add(t); } catch { }
            }
            foreach (var t in doomed)
            {
                try { t.Delete(); } catch (Exception ex) { Log.Error("Delete threaded comment", ex); }
            }
        }

        private static bool Inside(Excel.Range cell, Excel.Range area)
        {
            if (((Excel.Worksheet)cell.Worksheet).Name != ((Excel.Worksheet)area.Worksheet).Name) return false;
            return App.Intersect(cell, area) != null;
        }
    }
}
