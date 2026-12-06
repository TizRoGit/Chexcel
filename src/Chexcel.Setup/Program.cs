using System;
using System.Linq;
using System.Windows.Forms;

namespace Chexcel.Setup
{
    /// <summary>
    /// ChexcelSetup.exe            – install wizard
    /// ChexcelSetup.exe /silent    – install without UI (exit 0 ok, 2 Excel running, 1 error); add /x86 or /x64 to force
    /// ChexcelSetup.exe /uninstall – remove (used by Apps &amp; features); add /silent for no UI
    /// </summary>
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool Has(params string[] flags) => args.Any(a => flags.Any(f => string.Equals(a.TrimStart('/', '-'), f, StringComparison.OrdinalIgnoreCase)));
            bool silent = Has("silent", "quiet", "s", "q");
            bool? force64 = Has("x64") ? true : Has("x86") ? false : (bool?)null;

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            try
            {
                if (Has("uninstall", "u"))
                    return silent ? SilentUninstall() : InteractiveUninstall();
                if (silent)
                {
                    if (Installer.ExcelRunning()) return 2;
                    Installer.Install(force64 ?? Installer.Excel64() ?? true, (p, s) => { });
                    return 0;
                }
                Application.Run(new WizardForm(force64));
                return 0;
            }
            catch (Exception ex)
            {
                if (!silent) MessageBox.Show(ex.Message, "Chexcel Setup", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }
        }

        private static int SilentUninstall()
        {
            if (Installer.ExcelRunning()) return 2;
            Installer.Uninstall();
            return 0;
        }

        private static int InteractiveUninstall()
        {
            if (MessageBox.Show("Remove Chexcel from Excel?\n\nYour Chexcel settings are kept in case you reinstall.",
                    "Uninstall Chexcel", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return 0;
            while (Installer.ExcelRunning())
            {
                if (MessageBox.Show("Excel is running. Save your work and close every Excel window, then click Retry.",
                        "Uninstall Chexcel", MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) != DialogResult.Retry)
                    return 0;
            }
            Installer.Uninstall();
            MessageBox.Show("Chexcel has been removed.", "Uninstall Chexcel", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 0;
        }
    }
}
