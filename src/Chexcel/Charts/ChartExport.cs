using System;
using System.IO;
using System.Linq;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Charts
{
    /// <summary>
    /// Export chart as SVG: a vector picture of the selected chart (Excel draws it itself, text stays text) that
    /// Word and PowerPoint insert sharp at any size. Excel thread.
    /// </summary>
    internal static class ChartExport
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static void ExportSvg()
        {
            var chart = PickChart(out string problem);
            if (chart == null)
            {
                Message(problem, warn: true);
                return;
            }
            string title = "";
            try { if (chart.HasTitle) title = chart.ChartTitle.Text; } catch { }
            string name = string.IsNullOrWhiteSpace(title) ? (((Excel.ChartObject)chart.Parent).Name ?? "Chart") : title;
            name = new string(name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c).ToArray()).Trim();
            if (name.Length > 80) name = name.Substring(0, 80);

            string folder = Settings.Current.ChartExportFolder;
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
            {
                folder = null;
                try
                {
                    var wbPath = ((Excel.Workbook)App.ActiveWorkbook).Path;
                    if (!string.IsNullOrEmpty(wbPath) && Directory.Exists(wbPath)) folder = wbPath;
                }
                catch { }
                folder = folder ?? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            }

            string path;
            using (var dlg = new System.Windows.Forms.SaveFileDialog
            {
                Title = "Export chart as SVG",
                Filter = "SVG picture (*.svg)|*.svg|PNG picture (*.png)|*.png",
                FileName = name + ".svg",
                InitialDirectory = folder,
                OverwritePrompt = true,
                AddExtension = true,
            })
            {
                if (dlg.ShowDialog(new ExcelWindow()) != System.Windows.Forms.DialogResult.OK) return;
                path = dlg.FileName;
            }
            bool png = path.EndsWith(".png", StringComparison.OrdinalIgnoreCase);
            try
            {
                bool ok = chart.Export(path, png ? "PNG" : "SVG", false);
                if (!ok || !File.Exists(path)) throw new IOException("Excel did not write the file.");
                Settings.Current.ChartExportFolder = Path.GetDirectoryName(path);
                Settings.Save();
                Log.Info($"Exported chart to {path}");
                App.StatusBar = $"Chexcel: chart saved as {Path.GetFileName(path)}.";
            }
            catch (Exception ex)
            {
                Log.Error("Chart export", ex);
                Message("Couldn't save the chart: " + ex.Message, warn: true);
            }
        }

        /// <summary>The selected chart, or the only chart on the sheet.</summary>
        private static Excel.Chart PickChart(out string problem)
        {
            problem = null;
            try { if (App.ActiveChart is Excel.Chart c) return c; } catch { }
            if (App.ActiveSheet is Excel.Worksheet ws)
            {
                var all = (Excel.ChartObjects)ws.ChartObjects();
                if (all.Count == 1) return ((Excel.ChartObject)all.Item(1)).Chart;
                problem = all.Count == 0 ? "There is no chart on this sheet. Select a chart, then export it." : "Click the chart you want to export first (this sheet has several).";
                return null;
            }
            problem = "Select a chart first.";
            return null;
        }

        private static void Message(string text, bool warn)
        {
            if (App.Visible && App.Interactive)
                System.Windows.Forms.MessageBox.Show(new ExcelWindow(), text, "Chexcel – export chart",
                    System.Windows.Forms.MessageBoxButtons.OK, warn ? System.Windows.Forms.MessageBoxIcon.Warning : System.Windows.Forms.MessageBoxIcon.Information);
            else App.StatusBar = "Chexcel: " + text;
        }
    }
}
