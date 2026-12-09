using System;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Chexcel.UI;

namespace Chexcel
{
    /// <summary>Excel-DNA entry point. Runs on Excel's main thread when the .xll loads/unloads.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        // A second Chexcel .xll in the same Excel (e.g. the installed one plus a downloaded .xll) must not start too.
        // Two copies can share this assembly (then the static flag catches it) or not (then the process-wide
        // environment variable does).
        private const string LoadedVar = "CHEXCEL_LOADED";
        private static bool _started;
        private bool _active;

        /// <summary>True in the copy of Chexcel that started (false in a duplicate that stood aside).</summary>
        internal static bool Running { get; private set; }

        public void AutoOpen()
        {
            try
            {
                if (_started || Environment.GetEnvironmentVariable(LoadedVar) == "1")
                {
                    Log.Info($"Chexcel {Version} not started: another copy is already running");
                    ExcelAsyncUtil.QueueAsMacro(WarnDuplicate);
                    return;
                }
                _started = true;
                Environment.SetEnvironmentVariable(LoadedVar, "1");
                _active = Running = true;
                Log.Info($"Chexcel {Version} loading");
                Settings.Load();
                UiThread.Start();
                // OnKey must run in a macro context; queue it so Excel is fully ready.
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    Hotkeys.RegisterAll();
                    Editing.FocusView.RecoverAfterRestart();
                    Explorer.PowerWatch.Hook();
                    Dependencies.IndexManager.Hook();
                    Mapping.FormulaMap.Hook();
                });
                // Make the first explorer of the session open quickly: compile its code in the background, and
                // load an explorer window (not shown) once Excel is idle.
                Warmup.Start();
                var idle = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromSeconds(3) };
                idle.Tick += (s, e) => { idle.Stop(); ExcelAsyncUtil.QueueAsMacro(Warmup.ExcelSide); };
                UiThread.Post(idle.Start);
                UiThread.Post(() => System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                    System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(ExplorerWindow.PrepareSpare)));
            }
            catch (Exception ex)
            {
                Log.Error("AutoOpen failed", ex);
            }
        }

        public void AutoClose()
        {
            if (!_active) return; // the duplicate copy started nothing, so it must not stop the running one
            Log.Info("Chexcel unloading");
            try
            {
                _started = Running = false;
                Environment.SetEnvironmentVariable(LoadedVar, null);
                Hotkeys.UnregisterAll();
                UiThread.Stop();
            }
            catch (Exception ex)
            {
                Log.Error("AutoClose failed", ex);
            }
        }

        /// <summary>Tells the user which Chexcel files Excel is set to load, so they can remove one.</summary>
        private static void WarnDuplicate()
        {
            var files = new System.Collections.Generic.List<string>();
            try
            {
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Excel\Options"))
                    if (k != null)
                        foreach (var name in k.GetValueNames())
                            if (name.StartsWith("OPEN", StringComparison.OrdinalIgnoreCase) && k.GetValue(name) is string v
                                && v.IndexOf("Chexcel", StringComparison.OrdinalIgnoreCase) >= 0 && v.EndsWith(".xll\"", StringComparison.OrdinalIgnoreCase))
                                files.Add("  " + v.Substring(v.IndexOf('"')).Trim('"'));
            }
            catch { }
            System.Windows.Forms.MessageBox.Show(new ExcelWindow(),
                "Chexcel is loaded more than once, so only one copy is running." +
                (files.Count > 1 ? "\n\nExcel is set to load:\n" + string.Join("\n", files) : "") +
                "\n\nKeep one: untick the other in File > Options > Add-ins > Manage: Excel Add-ins > Go, " +
                "or uninstall the installed copy from Windows Settings > Apps.",
                "Chexcel", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
        }

        public static string Version =>
            typeof(AddIn).Assembly.GetName().Version.ToString(3);
    }
}
