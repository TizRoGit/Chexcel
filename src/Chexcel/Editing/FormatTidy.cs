using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Formats;
using Chexcel.Infrastructure;
using Chexcel.UI;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>
    /// Tidy styles and number formats: removes cell styles and custom number formats nothing uses, merges copies of a
    /// style that look the same ("Normal 2" → Normal) and number formats that display the same. Usage is read from a temporary saved copy of the workbook (Excel's object
    /// model can't list custom formats or tell which styles are in use); changes are made in Excel. Excel thread.
    /// </summary>
    internal static class FormatTidy
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void Run()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) return;
            string ext = Path.GetExtension(wb.Name ?? "").ToLowerInvariant();
            if (ext != ".xlsx" && ext != ".xlsm" && ext != ".xltx" && ext != ".xltm" && ext != "")
            {
                App.StatusBar = $"Chexcel: Tidy styles works on .xlsx / .xlsm workbooks (this one is {ext}). Save a copy as .xlsx to tidy it.";
                return;
            }

            App.StatusBar = "Chexcel: reading styles and number formats…";
            string temp = Path.Combine(Path.GetTempPath(), "Chexcel-tidy-" + Guid.NewGuid().ToString("N") + (ext == "" ? ".xlsx" : ext));
            WorkbookStyles info;
            try
            {
                wb.SaveCopyAs(temp);
                info = WorkbookStyles.Read(temp);
            }
            catch (Exception ex)
            {
                Log.Error("Tidy styles: read", ex);
                App.StatusBar = "Chexcel: could not read the workbook's styles (" + ex.Message + ").";
                return;
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
            App.StatusBar = false;
            Show(wb.Name, info);
        }

        private static void Show(string book, WorkbookStyles info)
        {
            var unusedStyles = info.UnusedStyles.ToList();
            var unusedFormats = info.UnusedFormats.ToList();
            var merges = info.Merges.ToList();
            var styleMerges = info.StyleMerges.ToList();
            var rows = new List<ResultRow>();
            foreach (var s in styleMerges.OrderByDescending(s => s.Cells))
                rows.Add(new ResultRow { Cells = new[] { "Cell style", s.Name, s.Cells.ToString("N0"), "Same look as " + s.MergeInto + ": merge" }, Tag = s, Strong = true });
            foreach (var s in unusedStyles.OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase))
                rows.Add(new ResultRow { Cells = new[] { "Cell style", s.Name, "0", "Unused: delete" }, Tag = s, Strong = true });
            foreach (var f in merges)
                rows.Add(new ResultRow { Cells = new[] { "Number format", f.Code, f.Cells.ToString("N0"), "Same as " + f.MergeInto + ": merge" }, Tag = f, Strong = true });
            foreach (var f in unusedFormats)
                rows.Add(new ResultRow { Cells = new[] { "Number format", f.Code, "0", "Unused: delete" }, Tag = f, Strong = true });
            foreach (var s in info.StyleMergesBlocked.OrderByDescending(s => s.Cells))
                rows.Add(new ResultRow { Cells = new[] { "Cell style", s.Name, s.Cells.ToString("N0"), "Same look as " + s.MergeInto + ", but whole rows or columns use it: keep" }, Tag = null });
            foreach (var s in info.Styles.Where(s => !s.BuiltIn && s.Cells > 0 && s.MergeInto == null).OrderByDescending(s => s.Cells))
                rows.Add(new ResultRow { Cells = new[] { "Cell style", s.Name, s.Cells.ToString("N0"), "In use: keep" }, Tag = null });
            foreach (var f in info.NumberFormats.Where(f => f.Used && f.MergeInto == null).OrderByDescending(f => f.Cells))
                rows.Add(new ResultRow { Cells = new[] { "Number format", f.Code, f.Cells.ToString("N0"), f.Cells > 0 ? "In use: keep" : "Used by a style or pivot table: keep" }, Tag = null });

            int customStyles = info.Styles.Count(s => !s.BuiltIn);
            string subtitle = $"{book}: {info.Styles.Count:N0} cell styles ({customStyles:N0} custom), {info.NumberFormats.Count:N0} custom number formats. " +
                              (unusedStyles.Count + unusedFormats.Count + merges.Count + styleMerges.Count == 0
                                  ? "Nothing to tidy."
                                  : $"Can delete {unusedStyles.Count:N0} unused style{S(unusedStyles.Count)} and {unusedFormats.Count:N0} unused number format{S(unusedFormats.Count)}, " +
                                    $"merge {styleMerges.Count:N0} duplicate style{S(styleMerges.Count)} and {merges.Count:N0} duplicate format{S(merges.Count)}.");

            var all = new ResultAction
            {
                Label = "Tidy all",
                NeedsSelection = false,
                Confirm = _ => unusedStyles.Count + unusedFormats.Count + merges.Count + styleMerges.Count == 0 ? null :
                    $"Delete {unusedStyles.Count:N0} unused cell styles and {unusedFormats.Count:N0} unused number formats, and merge {styleMerges.Count:N0} duplicate cell styles and {merges.Count:N0} duplicate number formats in {book}?\n\n" +
                    "This can't be undone with Ctrl+Z. Save first if you want a way back.",
                Run = _ => Apply(book, unusedStyles, unusedFormats, merges, styleMerges),
            };
            var selected = new ResultAction
            {
                Label = "Tidy selected",
                NeedsSelection = true,
                RemovesRows = true,
                Confirm = sel => $"Apply the {sel.Count(r => r.Tag != null):N0} selected change(s)? This can't be undone with Ctrl+Z.",
                Run = sel => Apply(book,
                    sel.Select(r => r.Tag).OfType<CellStyleInfo>().Where(s => s.Cells == 0).ToList(),
                    sel.Select(r => r.Tag).OfType<NumberFormatInfo>().Where(f => f.MergeInto == null).ToList(),
                    sel.Select(r => r.Tag).OfType<NumberFormatInfo>().Where(f => f.MergeInto != null).ToList(),
                    sel.Select(r => r.Tag).OfType<CellStyleInfo>().Where(s => s.Cells > 0).ToList()),
            };

            var owner = new IntPtr(App.Hwnd);
            var spec = new ResultSpec
            {
                Key = "tidystyles",
                Title = "Tidy styles and number formats",
                Subtitle = subtitle,
                Columns = new[] { "Type", "Name / format", "Cells", "Action" },
                Widths = new double[] { 110, 300, 70, 360 },
                Rows = rows,
                Actions = new List<ResultAction> { selected, all },
                Hint = "Bold rows will change · type to filter",
            };
            UiThread.Post(() => ResultsWindow.Show(owner, spec));
        }

        private static string Apply(string book, List<CellStyleInfo> styles, List<NumberFormatInfo> formats, List<NumberFormatInfo> merges, List<CellStyleInfo> styleMerges)
        {
            var wb = App.Workbooks[book];
            bool screen = App.ScreenUpdating;
            var calc = App.Calculation;
            App.ScreenUpdating = false;
            int stylesDone = 0, formatsDone = 0, merged = 0, stylesMerged = 0;
            var problems = new List<string>();
            try
            {
                try { App.Calculation = Excel.XlCalculation.xlCalculationManual; } catch { }

                // 0. Duplicate styles first (the cells to move were worked out from the workbook as it is now).
                stylesMerged = MergeStyles(wb, styleMerges, problems);

                // 1. Merge duplicates: move cells (and styles) onto the kept format, then delete the variant if nothing uses it now.
                foreach (var f in merges)
                {
                    App.StatusBar = $"Chexcel: merging number formats ({merged + 1}/{merges.Count})…";
                    bool ok = true;
                    if (f.Cells > 0)
                        foreach (Excel.Worksheet ws in wb.Worksheets)
                        {
                            if (ws.ProtectContents) { if (StillUses(ws, f.Code)) { ok = false; problems.Add($"{ws.Name} is protected"); } continue; }
                            ReplaceFormat(ws, f.Code, f.MergeInto);
                        }
                    foreach (Excel.Style st in wb.Styles)
                        try { if ((string)st.NumberFormat == f.Code) st.NumberFormat = f.MergeInto; } catch { }
                    if (ok && !wb.Worksheets.Cast<Excel.Worksheet>().Any(ws => StillUses(ws, f.Code)) && Delete(wb, f.Code)) merged++;
                }

                // 2. Unused number formats.
                foreach (var f in formats)
                    if (Delete(wb, f.Code)) formatsDone++;

                // 3. Unused cell styles.
                int i = 0;
                foreach (var s in styles)
                {
                    if (++i % 25 == 0) App.StatusBar = $"Chexcel: deleting unused styles ({i}/{styles.Count})…";
                    try { ((Excel.Style)wb.Styles[s.Name]).Delete(); stylesDone++; }
                    catch (Exception ex) { Log.Info($"Tidy styles: could not delete style '{s.Name}': {ex.Message}"); }
                }
            }
            finally
            {
                App.FindFormat.Clear();
                App.ReplaceFormat.Clear();
                try { App.Calculation = calc; } catch { }
                App.ScreenUpdating = screen;
                App.StatusBar = false;
            }
            string msg = $"Deleted {stylesDone:N0} style{S(stylesDone)} and {formatsDone:N0} number format{S(formatsDone)}; merged {stylesMerged:N0} duplicate style{S(stylesMerged)} and {merged:N0} duplicate format{S(merged)}.";
            if (problems.Count > 0) msg += " Skipped: " + string.Join(", ", problems.Distinct().Take(3)) + ".";
            Log.Info("Tidy styles " + book + ": " + msg);
            return msg;
        }

        /// <summary>
        /// Moves the cells of each duplicate style onto the style it duplicates, without changing how any cell looks,
        /// then deletes the duplicate. Into Normal: deleting the duplicate is enough (Excel puts its cells on Normal
        /// and keeps their own formatting). Otherwise the kept style is applied with its Include flags switched off
        /// for whatever each group of cells sets itself, so that formatting stays; the flags are restored afterwards.
        /// </summary>
        private static int MergeStyles(Excel.Workbook wb, List<CellStyleInfo> merges, List<string> problems)
        {
            int done = 0, i = 0;
            foreach (var s in merges)
            {
                App.StatusBar = $"Chexcel: merging cell styles ({++i}/{merges.Count})…";
                try
                {
                    if (!s.MergeIntoNormal)
                    {
                        if (s.OnRowsOrColumns) { problems.Add($"style '{s.Name}' (whole rows or columns use it)"); continue; }
                        var keep = (Excel.Style)wb.Styles[s.MergeInto];
                        var saved = Includes(keep);
                        bool complete = true;
                        try
                        {
                            foreach (var m in s.Moves)
                            {
                                Excel.Worksheet ws = null;
                                try { ws = (Excel.Worksheet)wb.Worksheets[m.Sheet]; } catch { }
                                if (ws == null || ws.ProtectContents) { complete = false; problems.Add($"style '{s.Name}' ({m.Sheet} is protected)"); continue; }
                                SetIncludes(keep, saved & ~m.Keep);
                                foreach (var address in Chunks(m.Ranges)) ws.Range[address].Style = s.MergeInto;
                            }
                        }
                        finally { SetIncludes(keep, saved); }
                        if (!complete) continue;
                    }
                    ((Excel.Style)wb.Styles[s.Name]).Delete();
                    done++;
                }
                catch (Exception ex)
                {
                    Log.Error($"Tidy styles: merge style '{s.Name}' into '{s.MergeInto}'", ex);
                    problems.Add($"style '{s.Name}'");
                }
            }
            return done;
        }

        private static StyleParts Includes(Excel.Style st) =>
            (st.IncludeNumber ? StyleParts.Number : 0) | (st.IncludeFont ? StyleParts.Font : 0) |
            (st.IncludePatterns ? StyleParts.Fill : 0) | (st.IncludeBorder ? StyleParts.Border : 0) |
            (st.IncludeAlignment ? StyleParts.Alignment : 0) | (st.IncludeProtection ? StyleParts.Protection : 0);

        private static void SetIncludes(Excel.Style st, StyleParts p)
        {
            // Only touch what changes (setting a flag can be slow on big workbooks).
            void Set(bool current, bool wanted, Action<bool> set) { if (current != wanted) set(wanted); }
            Set(st.IncludeNumber, (p & StyleParts.Number) != 0, v => st.IncludeNumber = v);
            Set(st.IncludeFont, (p & StyleParts.Font) != 0, v => st.IncludeFont = v);
            Set(st.IncludePatterns, (p & StyleParts.Fill) != 0, v => st.IncludePatterns = v);
            Set(st.IncludeBorder, (p & StyleParts.Border) != 0, v => st.IncludeBorder = v);
            Set(st.IncludeAlignment, (p & StyleParts.Alignment) != 0, v => st.IncludeAlignment = v);
            Set(st.IncludeProtection, (p & StyleParts.Protection) != 0, v => st.IncludeProtection = v);
        }

        /// <summary>Joins ranges into multi-area addresses Excel accepts (under 255 characters each).</summary>
        private static IEnumerable<string> Chunks(IEnumerable<string> ranges)
        {
            var sb = new System.Text.StringBuilder();
            foreach (var r in ranges)
            {
                if (sb.Length > 0 && sb.Length + 1 + r.Length > 250) { yield return sb.ToString(); sb.Clear(); }
                if (sb.Length > 0) sb.Append(',');
                sb.Append(r);
            }
            if (sb.Length > 0) yield return sb.ToString();
        }

        /// <summary>Find / Replace Format over the whole sheet: every cell, row and column with one number format gets another.</summary>
        private static void ReplaceFormat(Excel.Worksheet ws, string from, string to)
        {
            App.FindFormat.Clear();
            App.ReplaceFormat.Clear();
            App.FindFormat.NumberFormat = from;
            App.ReplaceFormat.NumberFormat = to;
            try
            {
                ws.Cells.Replace("", "", Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, false, Type.Missing, true, true);
            }
            catch (Exception ex) { Log.Error($"Tidy styles: replace format on {ws.Name}", ex); }
        }

        private static bool StillUses(Excel.Worksheet ws, string code)
        {
            App.FindFormat.Clear();
            App.FindFormat.NumberFormat = code;
            try { return ws.Cells.Find("", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlNext, false, Type.Missing, true) != null; }
            catch { return true; }
        }

        private static bool Delete(Excel.Workbook wb, string code)
        {
            try { wb.DeleteNumberFormat(code); return true; }
            catch (Exception ex) { Log.Info($"Tidy styles: could not delete number format '{code}': {ex.Message}"); return false; }
        }

        private static string S(int n) => n == 1 ? "" : "s";
    }
}
