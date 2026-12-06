using System;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Chexcel.UI;

namespace Chexcel
{
    /// <summary>Excel-DNA entry point. Runs on Excel's main thread when the .xll loads/unloads.</summary>
    public sealed class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            try
            {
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
            }
            catch (Exception ex)
            {
                Log.Error("AutoOpen failed", ex);
            }
        }

        public void AutoClose()
        {
            try
            {
                Hotkeys.UnregisterAll();
                UiThread.Stop();
            }
            catch (Exception ex)
            {
                Log.Error("AutoClose failed", ex);
            }
        }

        public static string Version =>
            typeof(AddIn).Assembly.GetName().Version.ToString(3);
    }
}
