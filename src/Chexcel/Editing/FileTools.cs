using System;
using System.IO;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>The active workbook's file: show it in File Explorer, copy its path, save a duplicate. Excel thread.</summary>
    internal static class FileTools
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        private static bool Online(string path) => path.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || path.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

        /// <summary>The active workbook, if it has been saved; otherwise says so on the status bar.</summary>
        private static Excel.Workbook Saved()
        {
            var wb = App.ActiveWorkbook;
            if (wb == null) { App.StatusBar = "Chexcel: no workbook is open."; return null; }
            if (string.IsNullOrEmpty(wb.Path)) { App.StatusBar = $"Chexcel: {wb.Name} hasn't been saved yet, so it has no file."; return null; }
            return wb;
        }

        public static void ShowInFolder()
        {
            var wb = Saved();
            if (wb == null) return;
            string path = wb.FullName;
            if (Online(path))
            {
                string local = LocalCopyOf(path);
                if (local == null)
                {
                    App.StatusBar = "Chexcel: this workbook is online only, with no local folder.";
                    return;
                }
                path = local;
            }
            if (!File.Exists(path)) { App.StatusBar = "Chexcel: the file is no longer at " + path; return; }
            // Full path to Windows' own explorer.exe, never one found elsewhere on the search path.
            string explorer = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");
            System.Diagnostics.Process.Start(explorer, "/select,\"" + path + "\"");
            App.StatusBar = false;
        }

        public static void CopyPath()
        {
            var wb = Saved();
            if (wb == null) return;
            string path = wb.FullName;
            System.Windows.Forms.Clipboard.SetText(path);
            App.StatusBar = "Chexcel: copied " + path;
        }

        /// <summary>Saves a copy of the workbook as it is now (unsaved changes included) next to it, and offers to open it.</summary>
        public static void Duplicate()
        {
            var wb = Saved();
            if (wb == null) return;
            string path = wb.FullName;
            if (Online(path))
            {
                string local = LocalCopyOf(path);
                if (local == null) { App.StatusBar = "Chexcel: this workbook is stored online with no local folder; use File > Save a Copy."; return; }
                path = local;
            }
            string target = CopyName(path, File.Exists);
            wb.SaveCopyAs(target);
            string name = Path.GetFileName(target);
            App.StatusBar = "Chexcel: saved a copy as " + name;
            var answer = System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                $"Saved a copy of {wb.Name} (with any unsaved changes) as:\n\n{target}\n\nOpen the copy now?",
                "Chexcel – Duplicate file", System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Information);
            if (answer == System.Windows.Forms.DialogResult.Yes) App.Workbooks.Open(target);
        }

        /// <summary>
        /// The synced local file for a OneDrive / SharePoint address, from OneDrive's own list of synced libraries
        /// (HKCU\Software\SyncEngines\Providers\OneDrive: UrlNamespace → MountPoint). Null if it isn't synced here.
        /// </summary>
        internal static string LocalCopyOf(string url)
        {
            try
            {
                using (var root = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\SyncEngines\Providers\OneDrive"))
                {
                    if (root == null) return null;
                    foreach (var name in root.GetSubKeyNames())
                        using (var k = root.OpenSubKey(name))
                        {
                            var ns = k?.GetValue("UrlNamespace") as string;
                            var mount = k?.GetValue("MountPoint") as string;
                            if (string.IsNullOrEmpty(ns) || string.IsNullOrEmpty(mount)) continue;
                            if (!ns.EndsWith("/", StringComparison.Ordinal)) ns += "/";
                            if (!url.StartsWith(ns, StringComparison.OrdinalIgnoreCase)) continue;
                            string rest = Uri.UnescapeDataString(url.Substring(ns.Length)).Replace('/', '\\');
                            string local = Path.Combine(mount, rest);
                            if (File.Exists(local)) return local;
                        }
                }
            }
            catch { }
            return null;
        }

        /// <summary>"Model - Copy.xlsx", then "Model - Copy (2).xlsx"… in the same folder: the first name not taken.</summary>
        internal static string CopyName(string path, Func<string, bool> exists)
        {
            string dir = Path.GetDirectoryName(path), stem = Path.GetFileNameWithoutExtension(path), ext = Path.GetExtension(path);
            string candidate = Path.Combine(dir, stem + " - Copy" + ext);
            for (int n = 2; exists(candidate); n++) candidate = Path.Combine(dir, $"{stem} - Copy ({n}){ext}");
            return candidate;
        }
    }
}
