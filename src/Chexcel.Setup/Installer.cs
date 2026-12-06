using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace Chexcel.Setup
{
    /// <summary>Install / uninstall logic. Everything is per-user: %LOCALAPPDATA%\Chexcel and HKCU only.</summary>
    internal static class Installer
    {
        public static string Version => Assembly.GetExecutingAssembly().GetName().Version.ToString(3);
        public static string InstallDir => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Chexcel");
        public static string UninstallerPath => Path.Combine(InstallDir, "ChexcelSetup.exe");

        private const string ExcelOptions = @"Software\Microsoft\Office\16.0\Excel\Options";
        private const string AddInManager = @"Software\Microsoft\Office\16.0\Excel\Add-in Manager";
        private const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\Chexcel";
        private static readonly string[] AddInFiles = { "Chexcel64.xll", "Chexcel32.xll" };
        private static readonly string[] Documents = { "LICENSE.txt", "THIRD-PARTY-NOTICES.txt" };

        /// <summary>Text of an embedded document (licence, notices).</summary>
        public static string ReadDocument(string name)
        {
            using (var s = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
            using (var r = new StreamReader(s)) return r.ReadToEnd();
        }

        public const string EarlierBuild = "earlier build";

        public static bool ExcelRunning() => Process.GetProcessesByName("EXCEL").Length > 0;

        /// <summary>Version currently installed (from Apps &amp; features), or null.</summary>
        public static string InstalledVersion()
        {
            using (var k = Registry.CurrentUser.OpenSubKey(UninstallKey))
                return k?.GetValue("DisplayVersion") as string
                       ?? (File.Exists(Path.Combine(InstallDir, "Chexcel64.xll")) ? EarlierBuild : null);
        }

        // ---------------- Excel bitness ----------------

        /// <summary>True for 64-bit Excel. Reads excel.exe's PE header, falling back to Office's registry settings.</summary>
        public static bool? Excel64()
        {
            try
            {
                var path = ExcelPath();
                if (path != null && File.Exists(path))
                    using (var f = new BinaryReader(File.OpenRead(path)))
                    {
                        f.BaseStream.Seek(0x3C, SeekOrigin.Begin);
                        int pe = f.ReadInt32();
                        f.BaseStream.Seek(pe + 4, SeekOrigin.Begin);
                        ushort machine = f.ReadUInt16();
                        if (machine == 0x8664 || machine == 0xAA64) return true;
                        if (machine == 0x014C) return false;
                    }
            }
            catch { }
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (var hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    {
                        var platform = hk.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration")?.GetValue("Platform") as string;
                        if (platform != null) return platform.Equals("x64", StringComparison.OrdinalIgnoreCase);
                        var bitness = hk.OpenSubKey(@"SOFTWARE\Microsoft\Office\16.0\Outlook")?.GetValue("Bitness") as string;
                        if (bitness != null) return bitness.Equals("x64", StringComparison.OrdinalIgnoreCase);
                    }
                }
                catch { }
            }
            return null;
        }

        public static string ExcelPath()
        {
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (var hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (var k = hk.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"))
                        if (k?.GetValue(null) is string p && p.Length > 0) return p.Trim('"');
                }
                catch { }
            }
            return null;
        }

        // ---------------- install ----------------

        /// <summary>Copies the right add-in, registers it with Excel and adds the Apps &amp; features entry.</summary>
        public static string Install(bool x64, Action<int, string> progress)
        {
            progress(10, "Creating " + InstallDir);
            Directory.CreateDirectory(InstallDir);

            string file = x64 ? "Chexcel64.xll" : "Chexcel32.xll";
            string dest = Path.Combine(InstallDir, file);
            progress(30, "Copying " + file);
            using (var src = Assembly.GetExecutingAssembly().GetManifestResourceStream(file))
            {
                if (src == null) throw new InvalidOperationException("The installer is damaged: " + file + " is missing.");
                using (var outFile = File.Create(dest)) src.CopyTo(outFile);
            }
            Unblock(dest);

            // Remove the other build if bitness changed since a previous install.
            foreach (var other in AddInFiles.Where(f => f != file))
                TryDelete(Path.Combine(InstallDir, other));

            foreach (var doc in Documents)
                File.WriteAllText(Path.Combine(InstallDir, doc), ReadDocument(doc));

            progress(55, "Registering with Excel");
            using (var opts = Registry.CurrentUser.CreateSubKey(ExcelOptions))
            {
                bool present = false;
                foreach (var name in opts.GetValueNames().Where(IsOpenValue).ToList())
                {
                    var v = opts.GetValue(name) as string ?? "";
                    if (!IsOurs(v)) continue;
                    if (v.IndexOf(dest, StringComparison.OrdinalIgnoreCase) >= 0 && !present) { present = true; continue; }
                    opts.DeleteValue(name, false); // stale entry (other bitness or duplicate)
                }
                if (!present)
                {
                    var names = opts.GetValueNames();
                    string slot = "OPEN";
                    for (int i = 1; names.Contains(slot, StringComparer.OrdinalIgnoreCase); i++) slot = "OPEN" + i;
                    opts.SetValue(slot, "/R \"" + dest + "\"", RegistryValueKind.String);
                }
            }

            progress(75, "Adding Chexcel to Apps & features");
            string self = Assembly.GetExecutingAssembly().Location;
            if (!string.Equals(Path.GetFullPath(self), Path.GetFullPath(UninstallerPath), StringComparison.OrdinalIgnoreCase))
            {
                File.Copy(self, UninstallerPath, true);
                Unblock(UninstallerPath);
            }
            using (var k = Registry.CurrentUser.CreateSubKey(UninstallKey))
            {
                k.SetValue("DisplayName", "Chexcel");
                k.SetValue("DisplayVersion", Version);
                k.SetValue("Publisher", "Charlie Wood");
                k.SetValue("DisplayIcon", UninstallerPath);
                k.SetValue("InstallLocation", InstallDir);
                k.SetValue("UninstallString", "\"" + UninstallerPath + "\" /uninstall");
                k.SetValue("QuietUninstallString", "\"" + UninstallerPath + "\" /uninstall /silent");
                k.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                k.SetValue("Comments", "Formula explorer, audit and modelling tools for Excel (" + (x64 ? "64" : "32") + "-bit).");
                k.SetValue("NoModify", 1, RegistryValueKind.DWord);
                k.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                long kb = (new FileInfo(dest).Length + new FileInfo(UninstallerPath).Length) / 1024;
                k.SetValue("EstimatedSize", (int)kb, RegistryValueKind.DWord);
            }
            progress(100, "Done");
            return dest;
        }

        // ---------------- uninstall ----------------

        public static void Uninstall()
        {
            using (var opts = Registry.CurrentUser.OpenSubKey(ExcelOptions, true))
                if (opts != null)
                    foreach (var name in opts.GetValueNames().Where(IsOpenValue).ToList())
                        if (IsOurs(opts.GetValue(name) as string ?? "")) opts.DeleteValue(name, false);

            using (var mgr = Registry.CurrentUser.OpenSubKey(AddInManager, true))
                if (mgr != null)
                    foreach (var name in mgr.GetValueNames().Where(IsOurs).ToList())
                        mgr.DeleteValue(name, false);

            foreach (var f in AddInFiles.Concat(Documents)) TryDelete(Path.Combine(InstallDir, f));
            Registry.CurrentUser.DeleteSubKeyTree(UninstallKey, false);

            // The uninstaller can't delete itself while running: a hidden cmd does it a moment after we exit.
            string self = Assembly.GetExecutingAssembly().Location;
            if (string.Equals(Path.GetFullPath(self), Path.GetFullPath(UninstallerPath), StringComparison.OrdinalIgnoreCase))
            {
                Process.Start(new ProcessStartInfo("cmd.exe",
                    "/c ping 127.0.0.1 -n 3 > nul & del /f /q \"" + UninstallerPath + "\" & rmdir \"" + InstallDir + "\"")
                { CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden, UseShellExecute = false });
            }
            else
            {
                TryDelete(UninstallerPath);
                try { Directory.Delete(InstallDir); } catch { /* logs left behind: keep the folder */ }
            }
        }

        // ---------------- helpers ----------------

        private static bool IsOpenValue(string name) =>
            name.StartsWith("OPEN", StringComparison.OrdinalIgnoreCase) && name.Substring(4).All(char.IsDigit);

        private static bool IsOurs(string value) =>
            AddInFiles.Any(f => value.IndexOf(@"\Chexcel\" + f, StringComparison.OrdinalIgnoreCase) >= 0);

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool DeleteFile(string path);

        /// <summary>Removes the "downloaded from the internet" mark so Excel doesn't block the add-in.</summary>
        private static void Unblock(string path) => DeleteFile(path + ":Zone.Identifier");
    }
}
