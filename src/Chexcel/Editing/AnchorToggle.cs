using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Chexcel.Formula;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Toggle $ anchoring: cycles $ anchoring (A1 → $A$1 → A$1 → $A1 → A1) for every reference in every formula of
    /// the selection, like F4 but across many cells. The next state follows the first reference found.
    /// Excel thread only.
    /// </summary>
    internal static class AnchorToggle
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Run()
        {
            if (!(App.Selection is Excel.Range sel)) return;
            var used = Infrastructure.Used.Content(((Excel.Worksheet)sel.Worksheet));
            var scope = App.Intersect(sel, used);
            if (scope == null) return;

            // Work out the target state from the first formula with a reference.
            Anchor? current = null;
            var areas = new List<(Excel.Range Range, CellSnapshot Snap)>();
            foreach (Excel.Range area in scope.Areas)
            {
                var snap = CellSnapshot.Take(area);
                areas.Add((area, snap));
                if (current != null) continue;
                foreach (var v in snap.Contents)
                    if (v is string f && f.StartsWith("=", StringComparison.Ordinal) && (current = Anchoring.FirstState(f)) != null)
                        break;
            }
            if (current == null)
            {
                App.StatusBar = "Chexcel: no cell references in the selection.";
                return;
            }
            var next = Anchoring.Next(current.Value);

            int changed = 0;
            var writes = new List<(Excel.Range, object[,])>();
            foreach (var (range, snap) in areas)
            {
                var updated = CellSnapshot.New(snap.Rows, snap.Cols);
                bool any = false;
                for (int r = 1; r <= snap.Rows; r++)
                    for (int c = 1; c <= snap.Cols; c++)
                    {
                        var v = snap.Contents[r, c];
                        if (v is string f && f.StartsWith("=", StringComparison.Ordinal))
                        {
                            var nf = Anchoring.Apply(f, next);
                            if (nf != f) { changed++; any = true; }
                            updated[r, c] = nf;
                        }
                        else updated[r, c] = v;
                    }
                if (any) writes.Add((range, updated));
            }
            if (writes.Count == 0) { App.StatusBar = "Chexcel: nothing to change."; return; }

            UndoManager.Record("$ anchoring", writes.ConvertAll(w => w.Item1));
            bool screen = App.ScreenUpdating;
            App.ScreenUpdating = false;
            try { foreach (var (range, contents) in writes) CellSnapshot.Write(range, contents); }
            finally { App.ScreenUpdating = screen; }

            string label = next == Anchor.Absolute ? "$A$1" : next == Anchor.AbsoluteRow ? "A$1" : next == Anchor.AbsoluteColumn ? "$A1" : "A1";
            App.StatusBar = $"Chexcel: anchoring set to {label} in {changed:N0} formulas (again to cycle).";
            UndoManager.RegisterExcelUndo();
        }
    }
}
