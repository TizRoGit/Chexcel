using System;
using System.Linq;
using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;
using Chexcel.Infrastructure;
using Chexcel.UI;

namespace Chexcel
{
    /// <summary>Excel macro names for every Chexcel command. Used by hotkeys (OnKey) and the ribbon.</summary>
    public static class CommandIds
    {
        public const string ExplorePrecedents = "Chexcel_ExplorePrecedents";
        public const string ExploreDependents = "Chexcel_ExploreDependents";
        public const string JumpBack = "Chexcel_JumpBack";
        public const string JumpForward = "Chexcel_JumpForward";
        public const string PasteDuplicate = "Chexcel_PasteDuplicate";
        public const string ToggleAnchoring = "Chexcel_ToggleAnchoring";
        public const string FormulaMap = "Chexcel_FormulaMap";
        public const string Undo = "Chexcel_Undo";
        public const string Compare = "Chexcel_Compare";
        public const string DeltaSheets = "Chexcel_DeltaSheets";
        public const string ExportForAi = "Chexcel_ExportForAI";
        public const string ChartWizard = "Chexcel_ChartWizard";
        public const string CleanUp = "Chexcel_CleanUp";
        public const string UniqueFormulas = "Chexcel_UniqueFormulas";
        public const string NamesManager = "Chexcel_NamesManager";
        public const string UnusedInputs = "Chexcel_UnusedInputs";
        public const string DeadCalcs = "Chexcel_DeadCalcs";
        public const string CalcFlow = "Chexcel_CalcFlow";
        public const string Pathfinder = "Chexcel_Pathfinder";
        public const string DrillDown = "Chexcel_DrillDown";
        public const string DrillUp = "Chexcel_DrillUp";
        public const string CommentsList = "Chexcel_CommentsList";
        public const string Macros = "Chexcel_Macros";
        public const string AutoColour = "Chexcel_AutoColour";
        public const string CycleNumberFormat = "Chexcel_CycleNumberFormat";
        public const string CycleFontColour = "Chexcel_CycleFontColour";
        public const string CopySum = "Chexcel_CopySum";
        public const string MultiplyBy = "Chexcel_MultiplyBy";
        public const string FlipSign = "Chexcel_FlipSign";
        public const string WrapIfError = "Chexcel_WrapIfError";
        public const string SmartFill = "Chexcel_SmartFill";
        public const string UnhideSheets = "Chexcel_UnhideSheets";
        public const string RehideSheets = "Chexcel_RehideSheets";
        public const string ToggleR1C1 = "Chexcel_ToggleR1C1";
        public const string Settings = "Chexcel_Settings";
        public const string About = "Chexcel_About";
        public const string TraceError = "Chexcel_TraceError";
        public const string Symbols = "Chexcel_Symbols";
        public const string PasteLink = "Chexcel_PasteLink";
        public const string Highlight = "Chexcel_Highlight";
        public const string RemoveHighlight = "Chexcel_RemoveHighlight";
        public const string PruneFormula = "Chexcel_PruneFormula";
        public const string SimplifyFormula = "Chexcel_SimplifyFormula";
        public const string DeleteComments = "Chexcel_DeleteComments";
        public const string CenterAcross = "Chexcel_CenterAcross";
        public const string ToggleGridlines = "Chexcel_ToggleGridlines";
        public const string SheetIndex = "Chexcel_SheetIndex";
        public const string TidyStyles = "Chexcel_TidyStyles";
        public const string HardcodedFormulas = "Chexcel_HardcodedFormulas";
        public const string ExternalLinks = "Chexcel_ExternalLinks";
        public const string ExportChartSvg = "Chexcel_ExportChartSvg";
        public const string UnapplyNames = "Chexcel_UnapplyNames";
        public const string OptimisationReport = "Chexcel_OptimisationReport";
        public const string CleanUpZoom = "Chexcel_CleanUpZoom";
        public const string SuperWatch = "Chexcel_SuperWatch";
        public const string SuperWatchAdd = "Chexcel_SuperWatchAdd";
        public const string SuperWatchClear = "Chexcel_SuperWatchClear";
        public const string FocusView = "Chexcel_FocusView";
        public const string ShowInFolder = "Chexcel_ShowInFolder";
        public const string CopyFilePath = "Chexcel_CopyFilePath";
        public const string DuplicateFile = "Chexcel_DuplicateFile";
        public const string SuperFind = "Chexcel_SuperFind";
    }

    /// <summary>Command entry points. Each runs on Excel's main thread in a macro context.</summary>
    public static class Commands
    {
        private static Application App => (Application)ExcelDnaUtil.Application;

        [ExcelCommand(Name = CommandIds.ExplorePrecedents)]
        public static void ExplorePrecedents() => Safe(() =>
        {
            if (!Audit.AuditTools.TraceRange(Explorer.ExplorerMode.Precedents)) Explorer.ExplorerController.Show(Explorer.ExplorerMode.Precedents);
        });

        [ExcelCommand(Name = CommandIds.ExploreDependents)]
        public static void ExploreDependents() => Safe(() =>
        {
            if (!Audit.AuditTools.TraceRange(Explorer.ExplorerMode.Dependents)) Explorer.ExplorerController.Show(Explorer.ExplorerMode.Dependents);
        });

        /// <summary>Developer check: compares the dependency index with Excel's own DirectDependents. Results in the log.</summary>
        [ExcelCommand(Name = "Chexcel_SelfTest")]
        public static void SelfTest() => Safe(Dependencies.SelfTest.Run);

        /// <summary>Developer check: direct precedents and dependents of every cell against Excel's own.</summary>
        [ExcelCommand(Name = "Chexcel_DepCheck")]
        public static void DepCheck() => Safe(Dependencies.DepCheck.Run);

        /// <summary>
        /// Developer aid: reads Office icon names (imageMso), one per line, from chexcel-imagemso.txt next to the .xll and
        /// draws them into chexcel-imagemso.png there. Names Office doesn't know go to chexcel-imagemso-missing.txt.
        /// </summary>
        /// <summary>Developer check of the explorer's values on an "ExplorerCheck…" workbook. Results in explorer-check.txt.</summary>
        [ExcelCommand(Name = "Chexcel_ExplorerCheck")]
        public static void ExplorerCheck() => Safe(Diagnostics.ExplorerCheck.Run);

        [ExcelCommand(Name = "Chexcel_ImageMsoSheet")]
        public static void ImageMsoSheet() => Safe(() =>
        {
            string dir = System.IO.Path.GetDirectoryName(ExcelDnaUtil.XllPath), list = System.IO.Path.Combine(dir, "chexcel-imagemso.txt");
            var names = new System.Collections.Generic.List<string>();
            foreach (var line in System.IO.File.ReadAllLines(list))
                if (line.Trim().Length > 0) names.Add(line.Trim());
            var missing = UI.RibbonIcons.ImageMsoSheet((object)App.CommandBars, names, System.IO.Path.Combine(dir, "chexcel-imagemso.png"));
            System.IO.File.WriteAllLines(System.IO.Path.Combine(dir, "chexcel-imagemso-missing.txt"), missing);
        });

        [ExcelCommand(Name = CommandIds.JumpBack)]
        public static void JumpBack() => Safe(Explorer.Navigator.GoBack);

        [ExcelCommand(Name = CommandIds.JumpForward)]
        public static void JumpForward() => Safe(Explorer.Navigator.GoForward);

        [ExcelCommand(Name = CommandIds.PasteDuplicate)]
        public static void PasteDuplicate() => Safe(Editing.PasteDuplicate.Paste);

        [ExcelCommand(Name = CommandIds.PasteLink)]
        public static void PasteLink() => Safe(Editing.PasteDuplicate.PasteLink);

        [ExcelCommand(Name = CommandIds.Highlight)]
        public static void Highlight() => Safe(Editing.Formatting.ToggleHighlight);

        [ExcelCommand(Name = CommandIds.RemoveHighlight)]
        public static void RemoveHighlight() => Safe(Editing.Formatting.RemoveHighlight);

        [ExcelCommand(Name = CommandIds.CenterAcross)]
        public static void CenterAcross() => Safe(Editing.Formatting.ToggleCenterAcross);

        [ExcelCommand(Name = CommandIds.ToggleGridlines)]
        public static void ToggleGridlines() => Safe(Editing.Utilities.ToggleGridlines);

        [ExcelCommand(Name = CommandIds.PruneFormula)]
        public static void PruneFormula() => Safe(Editing.FormulaTools.PruneSelection);

        [ExcelCommand(Name = CommandIds.SimplifyFormula)]
        public static void SimplifyFormula() => Safe(Editing.FormulaTools.OpenSimplify);

        [ExcelCommand(Name = CommandIds.SuperWatch)]
        public static void SuperWatch() => Safe(() => Explorer.SuperWatch.Open(add: false));

        [ExcelCommand(Name = CommandIds.SuperWatchAdd)]
        public static void SuperWatchAdd() => Safe(() => Explorer.SuperWatch.Open(add: true));

        [ExcelCommand(Name = CommandIds.SuperWatchClear)]
        public static void SuperWatchClear() => Safe(Explorer.SuperWatch.ClearWithQuestion);

        [ExcelCommand(Name = CommandIds.FocusView)]
        public static void FocusView() => Safe(Editing.FocusView.Toggle);

        [ExcelCommand(Name = CommandIds.ShowInFolder)]
        public static void ShowInFolder() => Safe(Editing.FileTools.ShowInFolder);

        [ExcelCommand(Name = CommandIds.CopyFilePath)]
        public static void CopyFilePath() => Safe(Editing.FileTools.CopyPath);

        [ExcelCommand(Name = CommandIds.DuplicateFile)]
        public static void DuplicateFile() => Safe(Editing.FileTools.Duplicate);

        [ExcelCommand(Name = CommandIds.SuperFind)]
        public static void SuperFind() => Safe(Editing.SuperFind.Open);

        [ExcelCommand(Name = CommandIds.DeleteComments)]
        public static void DeleteComments() => Safe(() => Editing.Comments.Delete(Editing.CommentScope.Selection));

        [ExcelCommand(Name = "Chexcel_DeleteCommentsSheet")]
        public static void DeleteCommentsSheet() => Safe(() => Editing.Comments.Delete(Editing.CommentScope.Sheet));

        [ExcelCommand(Name = "Chexcel_DeleteCommentsBook")]
        public static void DeleteCommentsBook() => Safe(() => Editing.Comments.Delete(Editing.CommentScope.Workbook));

        [ExcelCommand(Name = CommandIds.TidyStyles)]
        public static void TidyStyles() => Safe(Editing.FormatTidy.Run);


        [ExcelCommand(Name = CommandIds.SheetIndex)]
        public static void SheetIndex() => Safe(Editing.SheetIndex.Build);

        [ExcelCommand(Name = CommandIds.HardcodedFormulas)]
        public static void HardcodedFormulas() => Safe(Audit.AuditTools.HardcodedFormulas);

        [ExcelCommand(Name = CommandIds.ExternalLinks)]
        public static void ExternalLinks() => Safe(Audit.AuditTools.ExternalLinks);

        [ExcelCommand(Name = CommandIds.ToggleAnchoring)]
        public static void ToggleAnchoring() => Safe(Editing.AnchorToggle.Run);

        [ExcelCommand(Name = CommandIds.FormulaMap)]
        public static void FormulaMap() => Safe(Mapping.FormulaMap.ToggleActiveSheet);

        /// <summary>Ctrl+Backspace in Excel while the explorer is open: back to the explorer.</summary>
        [ExcelCommand(Name = "Chexcel_FocusExplorer")]
        public static void FocusExplorer() => Safe(() => UiThread.Post(ExplorerWindow.FocusIfOpen));

        [ExcelCommand(Name = CommandIds.CleanUp)]
        public static void CleanUp() => Safe(Editing.CleanUp.Run);

        [ExcelCommand(Name = CommandIds.CleanUpZoom)]
        public static void CleanUpZoom() => Safe(Editing.CleanUp.SetZoom);

        [ExcelCommand(Name = CommandIds.ExportChartSvg)]
        public static void ExportChartSvg() => Safe(Charts.ChartExport.ExportSvg);

        [ExcelCommand(Name = CommandIds.UnapplyNames)]
        public static void UnapplyNames() => Safe(Editing.NameUnapply.Run);

        [ExcelCommand(Name = CommandIds.OptimisationReport)]
        public static void OptimisationReport() => Safe(Audit.OptimisationReport.Run);

        [ExcelCommand(Name = CommandIds.ExportForAi)]
        public static void ExportForAi() => Safe(Export.AiExportController.Show);

        [ExcelCommand(Name = CommandIds.DeltaSheets)]
        public static void DeltaSheets() => Safe(Editing.DeltaSheets.Run);

        [ExcelCommand(Name = CommandIds.ChartWizard)]
        public static void ChartWizard() => Safe(Charts.ChartWizardController.Open);

        /// <summary>Test hook: builds a chart from a JSON ChartSpec stored in cell A1 of a sheet named "ChexcelTestSpec".</summary>
        [ExcelCommand(Name = "Chexcel_ChartFromTestSpec")]
        public static void ChartFromTestSpec() => Safe(() =>
        {
            var ws = (Worksheet)App.ActiveWorkbook.Worksheets["ChexcelTestSpec"];
            var json = (string)((Range)ws.Range["A1"]).Value2;
            var ser = new System.Runtime.Serialization.Json.DataContractJsonSerializer(typeof(Charts.ChartSpec));
            using (var ms = new System.IO.MemoryStream(System.Text.Encoding.UTF8.GetBytes(json)))
            {
                var spec = (Charts.ChartSpec)ser.ReadObject(ms);
                ((Range)ws.Range["A2"]).Value2 = Charts.ChartBuilder.Build(spec);
            }
        });

        [ExcelCommand(Name = "Chexcel_FormulaMapAll")]
        public static void FormulaMapAll() => Safe(Mapping.FormulaMap.MapAllSheets);

        [ExcelCommand(Name = "Chexcel_FormulaMapClear")]
        public static void FormulaMapClear() => Safe(Mapping.FormulaMap.ClearAll);

        [ExcelCommand(Name = CommandIds.Undo)]
        public static void Undo() => Safe(Editing.UndoManager.Undo);

        [ExcelCommand(Name = CommandIds.Compare)]
        public static void Compare() => Safe(Chexcel.Compare.CompareController.Show);

        [ExcelCommand(Name = CommandIds.UniqueFormulas)]
        public static void UniqueFormulas() => Safe(Audit.AuditTools.UniqueFormulas);

        [ExcelCommand(Name = CommandIds.NamesManager)]
        public static void NamesManager() => Safe(Audit.AuditTools.NamesManager);

        [ExcelCommand(Name = CommandIds.UnusedInputs)]
        public static void UnusedInputs() => Safe(Audit.AuditTools.UnusedInputs);

        [ExcelCommand(Name = CommandIds.DeadCalcs)]
        public static void DeadCalcs() => Safe(Audit.AuditTools.DeadCalculations);

        [ExcelCommand(Name = CommandIds.CalcFlow)]
        public static void CalcFlow() => Safe(Audit.AuditTools.CalculationFlow);

        [ExcelCommand(Name = CommandIds.CommentsList)]
        public static void CommentsList() => Safe(Audit.AuditTools.CommentsList);

        [ExcelCommand(Name = CommandIds.DrillUp)]
        public static void DrillUp() => Safe(Audit.AuditTools.DrillUp);

        [ExcelCommand(Name = CommandIds.DrillDown)]
        public static void DrillDown() => Safe(Audit.AuditTools.DrillDown);

        [ExcelCommand(Name = CommandIds.Pathfinder)]
        public static void Pathfinder() => Safe(Audit.AuditTools.Pathfinder);

        [ExcelCommand(Name = CommandIds.Macros)]
        public static void Macros() => Safe(Audit.AuditTools.MacroExplorer);

        [ExcelCommand(Name = CommandIds.Symbols)]
        public static void Symbols() => Safe(Editing.Symbols.RunLast);

        [ExcelCommand(Name = CommandIds.TraceError)]
        public static void TraceError() => Safe(Audit.ErrorTracer.Run);

        [ExcelCommand(Name = CommandIds.AutoColour)]
        public static void AutoColour() => Safe(Editing.Formatting.AutoColour);

        [ExcelCommand(Name = CommandIds.CycleNumberFormat)]
        public static void CycleNumberFormat() => Safe(Editing.Formatting.CycleNumberFormat);

        [ExcelCommand(Name = CommandIds.CycleFontColour)]
        public static void CycleFontColour() => Safe(Editing.Formatting.CycleFontColour);

        [ExcelCommand(Name = CommandIds.CopySum)]
        public static void CopySum() => Safe(Editing.Utilities.CopySum);

        [ExcelCommand(Name = CommandIds.MultiplyBy)]
        public static void MultiplyBy() => Safe(Editing.Utilities.MultiplyBy);

        [ExcelCommand(Name = CommandIds.FlipSign)]
        public static void FlipSign() => Safe(Editing.Utilities.FlipSign);

        [ExcelCommand(Name = CommandIds.WrapIfError)]
        public static void WrapIfError() => Safe(Editing.Utilities.WrapIfError);

        [ExcelCommand(Name = CommandIds.SmartFill)]
        public static void SmartFill() => Safe(Editing.Utilities.SmartFill);

        [ExcelCommand(Name = CommandIds.UnhideSheets)]
        public static void UnhideSheets() => Safe(Editing.Utilities.UnhideSheets);

        [ExcelCommand(Name = CommandIds.RehideSheets)]
        public static void RehideSheets() => Safe(Editing.Utilities.RehideSheets);

        [ExcelCommand(Name = CommandIds.ToggleR1C1)]
        public static void ToggleR1C1() => Safe(Editing.Utilities.ToggleR1C1);

        [ExcelCommand(Name = CommandIds.Settings)]
        public static void OpenSettings() => Safe(() =>
        {
            var owner = new IntPtr(App.Hwnd);
            UiThread.Post(() => HotkeyWindow.ShowDialogFor(owner));
        });

        [ExcelCommand(Name = "Chexcel_ReloadHotkeys")]
        public static void ReloadHotkeys() => Safe(() =>
        {
            Infrastructure.Settings.Load();
            Hotkeys.RegisterAll();
            App.StatusBar = "Chexcel: hotkeys reloaded.";
        });

        [ExcelCommand(Name = CommandIds.About)]
        public static void About() => Safe(() =>
        {
            var lines = new System.Text.StringBuilder();
            lines.AppendLine($"Chexcel {AddIn.Version}");
            lines.AppendLine("Developed by Charlie Wood");
            lines.AppendLine("Free and open source under the MIT Licence.");
            lines.AppendLine();
            var bound = Infrastructure.Settings.Current.Hotkeys.Where(kv => !string.IsNullOrEmpty(kv.Value)).ToList();
            lines.AppendLine(bound.Count == 0 ? "Keyboard shortcuts: none set (Chexcel > Settings)." : "Keyboard shortcuts:");
            foreach (var kv in bound)
                lines.AppendLine($"  {Hotkeys.Describe(kv.Value),-18} {kv.Key.Replace("Chexcel_", "")}");
            lines.AppendLine();
            lines.AppendLine($"Settings: {Infrastructure.Settings.FilePath}");
            lines.AppendLine($"Log: {Log.Folder}");
            System.Windows.Forms.MessageBox.Show(new ExcelWindow(), lines.ToString(), "About Chexcel");
        });

        // ---- helpers ----

        private static bool ActiveSheetProtected()
        {
            try { return App.ActiveSheet is Worksheet ws && (ws.ProtectContents || ws.ProtectDrawingObjects || ws.ProtectScenarios); }
            catch { return false; }
        }

        internal static void Safe(System.Action action)
        {
            try { action(); }
            catch (System.Runtime.InteropServices.COMException ex) when (ex.HResult == unchecked((int)0x800A03EC) && ActiveSheetProtected())
            {
                Log.Info("Command stopped: the sheet is protected (" + ex.Message + ")");
                try { App.StatusBar = "Chexcel: this sheet is protected, so the command can't change it. Unprotect it (Review > Unprotect Sheet) and try again."; } catch { }
            }
            catch (Infrastructure.TooLargeException ex)
            {
                Log.Info("Command stopped: " + ex.Message);
                try { App.StatusBar = "Chexcel: " + ex.Message; } catch { }
            }
            catch (Exception ex) when (ex is InsufficientExecutionStackException || ex.InnerException is InsufficientExecutionStackException)
            {
                Log.Info("Command stopped: a formula is nested too deeply (" + ex.GetType().Name + ")");
                try { App.StatusBar = "Chexcel: this formula is nested too deeply for this command."; } catch { }
            }
            catch (Exception ex)
            {
                Log.Error("Command failed", ex);
                try { App.StatusBar = "Chexcel error: " + ex.Message; } catch { }
            }
        }
    }

    /// <summary>IWin32Window wrapper for Excel's main window, so dialogs are owned by Excel.</summary>
    internal sealed class ExcelWindow : System.Windows.Forms.IWin32Window
    {
        public IntPtr Handle => new IntPtr(((Application)ExcelDnaUtil.Application).Hwnd);
    }
}
