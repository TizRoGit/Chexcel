using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using Microsoft.Office.Interop.Excel;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>The "Chexcel" ribbon tab. Each control's tag is the macro name of its command; icons come from <see cref="RibbonIcons"/>.</summary>
    [ComVisible(true)]
    public sealed class Ribbon : ExcelRibbon
    {
        /// <summary>Control id → (icon id, large).</summary>
        private static readonly Dictionary<string, (string Icon, bool Large)> Icons = new Dictionary<string, (string, bool)>();
        private static readonly Dictionary<string, string> GroupIcons = new Dictionary<string, string>
        {
            ["grpExplore"] = "prec", ["grpFormula"] = "simplify", ["grpEdit"] = "pastedup", ["grpFormat"] = "autocolour",
            ["grpAudit"] = "audit", ["grpTools"] = "utilities", ["grpSettings"] = "logo",
        };

        /// <summary>
        /// Icon id → Office's own icon (imageMso). Office draws these itself: sharp at any DPI, recoloured for dark
        /// themes and the Quick Access Toolbar, and the same pictures users know from Excel's own ribbon. Commands
        /// with no fitting Office icon keep a drawn one from <see cref="RibbonIcons"/>.
        /// </summary>
        private static readonly Dictionary<string, string> BuiltIn = new Dictionary<string, string>
        {
            // Precedents and Dependents keep Chexcel's own fx-and-arrow icons.
            ["back"] = "WebGoBack", ["fwd"] = "WebGoForward",
            ["simplify"] = "FormulaEvaluate", ["prune"] = "Cut", ["iferror"] = "ErrorChecking", ["anchor"] = "DollarSign",
            ["pastedup"] = "PasteFormulas", ["pastelink"] = "PasteLink", ["smartfill"] = "FillRight", ["copysum"] = "AutoSum",
            ["undo"] = "Undo", ["autocolour"] = "FontColorMoreColorsDialog", ["highlight"] = "CellFillColorPicker",
            ["fontcolour"] = "FontColorPicker", ["centeracross"] = "MergeCellsAcross", ["symbols"] = "SymbolInsert",
            ["map"] = "ConditionalFormattingMenu", ["traceerror"] = "TraceError", ["drill"] = "TracePrecedents", ["drillup"] = "TraceDependents", ["compare"] = "ReviewCompareTwoVersions",
            ["audit"] = "ZoomToSelection", ["extlinks"] = "EditLinks", ["names"] = "NameManager",
            ["macros"] = "ViewVisualBasicCode", ["chart"] = "ChartInsert", ["svg"] = "ExportSavedExports",
            ["settings"] = "AddInManager", ["about"] = "Info", ["tidystyles"] = "StylesPane", ["unhide"] = "WindowUnhide",
            ["rehide"] = "WindowHide", ["gridlines"] = "ViewGridlinesToggleExcel", ["sheetindex"] = "TableOfContentsGallery",
            ["comments"] = "ReviewDeleteComment", ["commentslist"] = "ReviewShowAllComments", ["watch"] = "WatchWindow",
            ["find"] = "FindDialog", ["focus"] = "ViewFullScreenView", ["folder"] = "FileOpen", ["copypath"] = "Copy", ["duplicate"] = "FileSaveAs",
        };

        /// <summary>Built-in icon names this Office has (checked once; an unknown name would show a blank button).</summary>
        private static Dictionary<string, bool> _builtInOk;

        private static bool HasBuiltIn(string icon, out string mso)
        {
            if (!BuiltIn.TryGetValue(icon, out mso)) return false;
            if (_builtInOk == null) _builtInOk = new Dictionary<string, bool>();
            if (!_builtInOk.TryGetValue(mso, out bool ok))
            {
                try { RibbonIcons.GetImageMso(((Application)ExcelDnaUtil.Application).CommandBars, mso, 16); ok = true; }
                catch (System.Exception ex) { ok = false; Log.Info($"Office icon {mso} not available, using Chexcel's own: {ex.Message}"); }
                _builtInOk[mso] = ok;
            }
            return ok;
        }

        /// <summary>The image attribute for a control: Office's icon where there is one, else the drawn icon.</summary>
        private static string Image(string id, string icon, bool large)
        {
            if (HasBuiltIn(icon, out string mso)) return $"imageMso='{mso}'";
            Icons[id] = (icon, large);
            return "getImage='GetImage'";
        }

        private static IRibbonUI _ui;

        public override string GetCustomUI(string ribbonId)
        {
            // A second copy of Chexcel in the same Excel stays inactive (see AddIn.AutoOpen): no second tab.
            if (!AddIn.Running) return "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'/>";
            var x = new StringBuilder();
            x.Append("<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'><ribbon><tabs><tab id='chexcelTab' label='Chexcel'>");

            Group(x, "grpExplore", "Explore", () =>
            {
                Button(x, "btnPrec", "Precedents", CommandIds.ExplorePrecedents, "prec", true, "Explore the active cell's formula as a tree.");
                Button(x, "btnDep", "Dependents", CommandIds.ExploreDependents, "dep", true, "Every cell that uses the active cell.");
                Button(x, "btnBack", "Back", CommandIds.JumpBack, "back", false, "Back to where you were before the last jump.");
                Button(x, "btnFwd", "Forward", CommandIds.JumpForward, "fwd", false, "Undo a jump back.");
                Button(x, "btnPath", "Pathfinder", CommandIds.Pathfinder, "path", false, "Shortest formula chain from the active cell to an output.");
                Button(x, "btnDrill", "Drill down", CommandIds.DrillDown, "drill", false, "Every typed-in input the selected cells depend on, through all their formulas.");
                Button(x, "btnDrillUp", "Drill up", CommandIds.DrillUp, "drillup", false, "Every final output the selected cells feed: the formulas at the end of each chain, which nothing else uses.");
                x.Append("<splitButton id='splitWatch' size='large'>");
                Button(x, "btnWatch", "SuperWatch", CommandIds.SuperWatchAdd, "watch", true, "Watch the selected cells, with row labels and live values.", inSplit: true);
                x.Append("<menu id='menuWatch'>");
                Button(x, "btnWatchAdd", "Add selection to SuperWatch", CommandIds.SuperWatchAdd, "watch", false, null, menu: true);
                Button(x, "btnWatchOpen", "Open SuperWatch", CommandIds.SuperWatch, "watch", false, "Open the watch window without adding cells.", menu: true);
                Button(x, "btnWatchClear", "Clear watches", CommandIds.SuperWatchClear, "cleanup", false, "Remove every watched cell.", menu: true);
                x.Append("</menu></splitButton>");
                Button(x, "btnFind", "SuperFind", CommandIds.SuperFind, "find", true, "Find and replace, listing every match with its row label.");
                Button(x, "btnCommentsList", "Comments", CommandIds.CommentsList, "commentslist", true, "Every comment and note in the workbook, with author and row label; select one to go to it.");
            });

            Group(x, "grpFormula", "Formula", () =>
            {
                Button(x, "btnSimplify", "Simplify", CommandIds.SimplifyFormula, "simplify", true, "Show the formula with references replaced by values.");
                Button(x, "btnPrune", "Prune", CommandIds.PruneFormula, "prune", false, "Keep only the IF branch in use.");
                Button(x, "btnIfError2", "Wrap IFERROR", CommandIds.WrapIfError, "iferror", false, "Wrap selected formulas in IFERROR(…,0).");
                Button(x, "btnAnchor", "Toggle $", CommandIds.ToggleAnchoring, "anchor", false, "Cycle A1 → $A$1 → A$1 → $A1.");
            });

            Group(x, "grpEdit", "Edit", () =>
            {
                Button(x, "btnPasteDup", "Paste Duplicate", CommandIds.PasteDuplicate, "pastedup", false, "Paste copied formulas exactly, references unchanged.");
                Button(x, "btnPasteLink", "Paste Link", CommandIds.PasteLink, "pastelink", false, "Paste links to the copied cells.");
                Button(x, "btnSmartFill", "Smart Fill", CommandIds.SmartFill, "smartfill", false, "Fill right to the end of the timeline.");
                Button(x, "btnFlip", "Flip Sign", CommandIds.FlipSign, "flip", false, "Negate the selection.");
                Button(x, "btnCopySum", "Copy Sum", CommandIds.CopySum, "copysum", false, "Copy the selection's sum.");
                Button(x, "btnUndo", "Undo Chexcel", CommandIds.Undo, "undo", false, "Undo the last Chexcel edit.");
            });

            Group(x, "grpFormat", "Format", () =>
            {
                AutoColourMenu(x);
                HighlightMenu(x);
                Button(x, "btnNumFmt", "Number Format", CommandIds.CycleNumberFormat, "numfmt", false, "Cycle number formats.");
                Button(x, "btnFontColour", "Font Colour", CommandIds.CycleFontColour, "fontcolour", false, "Cycle font colours.");
                Button(x, "btnCenter", "Centre Across", CommandIds.CenterAcross, "centeracross", false, "Centre across the selection without merging.");
                SymbolsMenu(x);
            });

            Group(x, "grpAudit", "Audit", () =>
            {
                x.Append("<splitButton id='splitMap' size='large'>");
                Button(x, "btnMap", "Formula Map", CommandIds.FormulaMap, "map", true, "Colour cells by type; again to restore.", inSplit: true);
                x.Append("<menu id='menuMap'>");
                Button(x, "btnMapSheet", "Toggle map on this sheet", CommandIds.FormulaMap, "map", false, null, menu: true);
                Button(x, "btnMapAll", "Map all sheets", "Chexcel_FormulaMapAll", "map", false, null, menu: true);
                Button(x, "btnMapClear", "Remove all maps", "Chexcel_FormulaMapClear", "cleanup", false, null, menu: true);
                x.Append("</menu></splitButton>");
                Button(x, "btnTraceError", "Trace Error", CommandIds.TraceError, "traceerror", true, "Find where the active cell's error starts.");
                Button(x, "btnCompare", "Compare", CommandIds.Compare, "compare", true, "Compare two sheets or workbooks.");
                x.Append($"<menu id='menuAudit' label='Audit' size='large' {Image("menuAudit", "audit", true)} itemSize='large'>");
                Button(x, "btnUnique", "Unique formulas", CommandIds.UniqueFormulas, "unique", true, null, menu: true, description: "Each distinct formula, with its count.");
                Button(x, "btnHardcodes", "Hardcoded numbers in formulas", CommandIds.HardcodedFormulas, "hardcodes", true, null, menu: true, description: "Formulas with typed-in numbers.");
                Button(x, "btnExtLinks", "External links", CommandIds.ExternalLinks, "extlinks", true, null, menu: true, description: "Links to other workbooks.");
                Button(x, "btnUnused", "Unused inputs", CommandIds.UnusedInputs, "unused", true, null, menu: true, description: "Inputs nothing uses.");
                Button(x, "btnDead", "Dead calculations", CommandIds.DeadCalcs, "dead", true, null, menu: true, description: "Formulas nothing uses.");
                Button(x, "btnFlow", "Calculation flow", CommandIds.CalcFlow, "flow", true, null, menu: true, description: "How sheets feed each other.");
                Button(x, "btnNames", "Names manager", CommandIds.NamesManager, "names", true, null, menu: true, description: "Broken, unused, external and hidden names.");
                x.Append("</menu>");
                Button(x, "btnDeltas", "Deltas Sheet", CommandIds.DeltaSheets, "deltas", true, "Snapshot this sheet and show live minus snapshot.");
                Button(x, "btnAiExport", "Export for AI", CommandIds.ExportForAi, "aiexport", true, "Write the workbook as one text file an AI assistant can read. Nothing is sent anywhere.");
            });

            Group(x, "grpTools", "Tools", () =>
            {
                Button(x, "btnMacros", "Macros", CommandIds.Macros, "macros", true, "List and run the macros in open workbooks.");
                x.Append("<splitButton id='splitChart' size='large'>");
                Button(x, "btnChart", "Chart Builder", CommandIds.ChartWizard, "chart", true, "Build a chart from the selected data.", inSplit: true);
                x.Append("<menu id='menuChart'>");
                Button(x, "btnChartMenu", "Chart Builder…", CommandIds.ChartWizard, "chart", false, null, menu: true);
                Button(x, "btnChartSvg", "Export chart as SVG…", CommandIds.ExportChartSvg, "svg", false, "Save the selected chart as SVG.", menu: true);
                x.Append("</menu></splitButton>");
                x.Append("<splitButton id='splitCleanUp' size='large'>");
                Button(x, "btnCleanUp", "Clean Up", CommandIds.CleanUp, "cleanup", true, "Collapse grouping, set zoom and select A1 on every sheet.", inSplit: true);
                x.Append("<menu id='menuCleanUp'>");
                Button(x, "btnCleanUpNow", "Clean up now", CommandIds.CleanUp, "cleanup", false, null, menu: true);
                Button(x, "btnCleanUpZoom", "Set zoom level…", CommandIds.CleanUpZoom, "cleanup", false, "Choose Clean Up's zoom.", menu: true);
                x.Append("</menu></splitButton>");
                Button(x, "btnFocus", "Focus View", CommandIds.FocusView, "focus", true, "Hide the ribbon, bars and headings; again to restore.");
                x.Append($"<menu id='menuFile' label='File' size='large' {Image("menuFile", "folder", true)} itemSize='normal'>");
                Button(x, "btnShowFolder", "Show in folder", CommandIds.ShowInFolder, "folder", false, "Show the workbook in File Explorer.", menu: true);
                Button(x, "btnCopyPath", "Copy file path", CommandIds.CopyFilePath, "copypath", false, "Copy the workbook's full path.", menu: true);
                Button(x, "btnDuplicate", "Duplicate file", CommandIds.DuplicateFile, "duplicate", false, "Save a copy next to the workbook.", menu: true);
                x.Append("</menu>");
                x.Append($"<menu id='menuUtil' label='Utilities' size='large' {Image("menuUtil", "utilities", true)} itemSize='normal'>");
                Button(x, "btnTidyStyles", "Tidy Styles and Number Formats", CommandIds.TidyStyles, "tidystyles", false, "Remove unused and duplicate styles and number formats.", menu: true);
                Button(x, "btnSheetIndex", "Sheet Index", CommandIds.SheetIndex, "sheetindex", false, "Add an index sheet with links.", menu: true);
                Button(x, "btnOptReport", "Optimisation Report", CommandIds.OptimisationReport, "optreport", false, "Report volatile formulas, conditional formats and unused space.", menu: true);
                Button(x, "btnUnapplyNames", "Unapply Names", CommandIds.UnapplyNames, "unapplynames", false, "Replace names in formulas with their cells.", menu: true);
                Button(x, "btnMultiply", "Multiply By…", CommandIds.MultiplyBy, "multiply", false, "Scale the selection by a factor.", menu: true);
                x.Append($"<menu id='menuComments' label='Delete Comments and Notes' {Image("menuComments", "comments", false)}>");
                Button(x, "btnDelCommentsSel", "In the selection", CommandIds.DeleteComments, "comments", false, null, menu: true);
                Button(x, "btnDelCommentsSheet", "On this sheet", "Chexcel_DeleteCommentsSheet", "comments", false, null, menu: true);
                Button(x, "btnDelCommentsBook", "In the whole workbook", "Chexcel_DeleteCommentsBook", "comments", false, null, menu: true);
                x.Append("</menu>");
                x.Append("<menuSeparator id='sepUtil1'/>");
                Button(x, "btnUnhide", "Unhide All Sheets", CommandIds.UnhideSheets, "unhide", false, "Show all hidden sheets.", menu: true);
                Button(x, "btnRehide", "Re-hide Sheets", CommandIds.RehideSheets, "rehide", false, "Hide the sheets Unhide showed.", menu: true);
                Button(x, "btnGridlines", "Toggle Gridlines", CommandIds.ToggleGridlines, "gridlines", false, "Show or hide gridlines.", menu: true);
                Button(x, "btnR1C1", "Toggle R1C1", CommandIds.ToggleR1C1, "r1c1", false, "Switch A1 / R1C1 style.", menu: true);
                x.Append("</menu>");
            });

            Group(x, "grpSettings", "Chexcel", () =>
            {
                Button(x, "btnSettings", "Settings", CommandIds.Settings, "settings", false, "Hotkeys and options.");
                Button(x, "btnAbout", "About", CommandIds.About, "about", false, "Version and hotkeys.");
            });

            x.Append("</tab></tabs></ribbon></customUI>");
            return x.ToString();
        }

        public void OnLoad(IRibbonUI ui)
        {
            _ui = ui;
            RibbonIcons.Dark = RibbonIcons.OfficeThemeIsDark();
            // Office doesn't tell add-ins when its theme changes, and it doesn't recolour add-in icons for dark
            // themes. Check the setting every few seconds (a registry read, off Excel's thread) and redraw the icons
            // when it changes.
            _themeTimer = new System.Threading.Timer(_ =>
            {
                bool dark = RibbonIcons.OfficeThemeIsDark();
                if (dark == RibbonIcons.Dark) return;
                RibbonIcons.Dark = dark;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { _ui?.Invalidate(); Log.Info("Office theme changed: ribbon icons redrawn for a " + (dark ? "dark" : "light") + " theme"); }
                    catch (System.Exception ex) { Log.Error("Ribbon refresh after theme change", ex); }
                });
            }, null, 5000, 5000);
        }

        private static System.Threading.Timer _themeTimer;

        private static void Group(StringBuilder x, string id, string label, System.Action body)
        {
            // The image shows when Excel is too narrow and collapses the group to one button.
            string image = GroupIcons.TryGetValue(id, out var icon) ? " " + Image(id, icon, true) : "";
            x.Append($"<group id='{id}' label='{label}'{image}>");
            body();
            x.Append("</group>");
        }

        private static void Button(StringBuilder x, string id, string label, string command, string icon, bool large, string tip,
                                   bool menu = false, bool inSplit = false, string description = null)
        {
            x.Append($"<button id='{id}' label='{Esc(label)}' tag='{command}' onAction='OnAction' {Image(id, icon, large)}");
            if (!menu && !inSplit) x.Append(large ? " size='large'" : " size='normal'");
            if (description != null) x.Append($" description='{Esc(description)}'");
            if (tip != null) x.Append($" screentip='{Esc(label)}' supertip='{Esc(tip)}'");
            x.Append("/>");
        }

        private static string Esc(string s) => SecurityElement.Escape(s);

        /// <summary>Symbols drop-down: one grid (gallery) per symbol set, the currency-format option and "insert last again".</summary>
        private static void SymbolsMenu(StringBuilder x)
        {
            x.Append($"<menu id='menuSymbols' label='Symbols' size='large' {Image("menuSymbols", "symbols", true)} itemSize='normal' screentip='Symbols' " +
                     "supertip='Insert a symbol into the active cell.'>");
            var sets = Editing.Symbols.Sets;
            for (int g = 0; g < sets.Length; g++)
            {
                var (category, items) = sets[g];
                int columns = items.Length > 30 ? 8 : 6;
                // Items come from callbacks so each can have a drawn glyph image (a text label is tiny in a gallery).
                // "&" in a label is a keyboard-accelerator marker: double it.
                x.Append($"<gallery id='galSym{g}' label='{Esc(category.Replace("&", "&&"))}' columns='{columns}' itemWidth='26' itemHeight='26' " +
                         "showItemImage='true' showItemLabel='false' getItemCount='GetSymbolCount' getItemID='GetSymbolId' getItemImage='GetSymbolImage' " +
                         "getItemLabel='GetSymbolLabel' getItemScreentip='GetSymbolTip' getItemSupertip='GetSymbolSupertip' onAction='OnSymbol'/>");
            }
            x.Append("<menuSeparator id='sepSym1'/>");
            x.Append("<checkBox id='chkSymFormat' label='Currency on numbers: apply as a number format' getPressed='GetPressed' onAction='OnCheck' " +
                     "screentip='Currency as number format' supertip='Numbers keep their values; the symbol goes in the format.'/>");
            Button(x, "btnSymbolAgain", "Insert last symbol again", CommandIds.Symbols, "symbols", false, null, menu: true);
            x.Append("</menu>");
        }

        private static (int Set, Editing.SymbolInfo[] Items) SymbolSet(IRibbonControl control)
        {
            int g = int.TryParse(control.Id.Replace("galSym", ""), out int v) ? v : 0;
            return (g, Editing.Symbols.Sets[g].Items);
        }

        public int GetSymbolCount(IRibbonControl control) => SymbolSet(control).Items.Length;

        public string GetSymbolId(IRibbonControl control, int index) => Editing.Symbols.Id(SymbolSet(control).Set, index);

        public string GetSymbolLabel(IRibbonControl control, int index)
        {
            var t = SymbolSet(control).Items[index].Text;
            return t == "&" ? "&&" : t;
        }

        public string GetSymbolTip(IRibbonControl control, int index)
        {
            var s = SymbolSet(control).Items[index];
            return (s.Text == "&" ? "&&" : s.Text) + "  " + s.Name;
        }

        public string GetSymbolSupertip(IRibbonControl control, int index)
        {
            var s = SymbolSet(control).Items[index];
            return s.Currency ? $"U+{(int)s.Text[0]:X4}. On numbers, applied as a number format." : $"U+{(int)s.Text[0]:X4}";
        }

        public object GetSymbolImage(IRibbonControl control, int index)
        {
            try { return RibbonIcons.ToPicture(RibbonIcons.Glyph(SymbolSet(control).Items[index].Text, 24)); }
            catch (System.Exception ex) { Log.Error("Symbol image", ex); return null; }
        }

        public void OnSymbol(IRibbonControl control, string selectedId, int selectedIndex)
        {
            var s = Editing.Symbols.FromId(selectedId);
            if (s == null) return;
            Log.Info("Ribbon: symbol " + selectedId);
            ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(() => Editing.Symbols.Run(s)));
        }

        public bool GetPressed(IRibbonControl control) =>
            control.Id == "chkSymFormat" && Settings.Current.SymbolCurrencyAsFormat;

        public void OnCheck(IRibbonControl control, bool pressed)
        {
            if (control.Id != "chkSymFormat") return;
            Settings.Current.SymbolCurrencyAsFormat = pressed;
            try { Settings.Save(); } catch (System.Exception ex) { Log.Error("Save settings", ex); }
        }

        public void OnAction(IRibbonControl control)
        {
            var macro = control.Tag;
            Log.Info("Ribbon: " + macro);
            ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(() => ((Application)ExcelDnaUtil.Application).Run(macro)));
        }

        // ===================== colour menus (Auto-Colour, Highlight) =====================

        private static readonly (string Hex, string Name)[] TextColours =
        {
            ("#000000", "Black"), ("#0000FF", "Blue"), ("#1F4E79", "Navy"), ("#008000", "Green"), ("#375623", "Dark green"),
            ("#FF0000", "Red"), ("#C00000", "Dark red"), ("#7030A0", "Purple"), ("#C65911", "Orange"), ("#008080", "Teal"),
            ("#808080", "Grey"), ("#FFFFFF", "White"),
        };

        private static readonly (string Hex, string Name)[] FillColours =
        {
            // Highlighter-pen colours: loud enough to spot from across the sheet.
            ("#FFFF00", "Yellow"), ("#00FF00", "Bright green"), ("#00FFFF", "Turquoise"), ("#00B0F0", "Bright blue"),
            ("#FF00FF", "Pink"), ("#FF66CC", "Hot pink"), ("#FFC000", "Orange"), ("#FF0000", "Red"),
            ("#92D050", "Green"), ("#0070C0", "Blue"), ("#B266FF", "Purple"), ("#A6A6A6", "Grey"),
        };

        private const string CustomItem = "custom", LeaveItem = "leave";

        private static void AutoColourMenu(StringBuilder x)
        {
            x.Append("<splitButton id='splitAutoColour' size='large'>");
            Button(x, "btnAutoColour", "Auto-Colour", CommandIds.AutoColour, "autocolour", true,
                   "Colour fonts by cell type (inputs, formulas, links to other sheets and workbooks, formulas with hardcoded numbers). " +
                   "Selection, or the whole sheet if one cell is selected. Pick the colours from the arrow below.", inSplit: true);
            x.Append("<menu id='menuAutoColour' itemSize='normal'>");
            Button(x, "btnAutoColourRun", "Auto-colour now", CommandIds.AutoColour, "autocolour", false, null, menu: true);
            x.Append("<menuSeparator id='sepAC1' title='Colour for each cell type'/>");
            foreach (var (key, _) in Settings.AutoColourKinds)
                ColourGallery(x, "galAC_" + key);
            x.Append("<menuSeparator id='sepAC2'/>");
            x.Append("<button id='btnAutoColourReset' label='Reset to blue / black / green / red' onAction='OnResetAutoColours'/>");
            x.Append("</menu></splitButton>");
        }

        private static void HighlightMenu(StringBuilder x)
        {
            x.Append("<splitButton id='splitHighlight' size='large'>");
            Button(x, "btnHighlight", "Highlight", CommandIds.Highlight, "highlight", true,
                   "Fill the selection with the highlight colour (and text colour if chosen). Again on a highlighted cell removes it. Choose colours from the arrow below.", inSplit: true);
            x.Append("<menu id='menuHighlight' itemSize='normal'>");
            ColourGallery(x, "galHLFill");
            ColourGallery(x, "galHLFont");
            x.Append("<menuSeparator id='sepHL1'/>");
            Button(x, "btnHighlightRemove", "Remove highlight", CommandIds.RemoveHighlight, "highlight", false, null, menu: true);
            x.Append("</menu></splitButton>");
        }

        private static void ColourGallery(StringBuilder x, string id) =>
            x.Append($"<gallery id='{id}' getLabel='GetColourMenuLabel' getImage='GetColourMenuImage' columns='6' itemWidth='24' itemHeight='24' " +
                     "showItemImage='true' showItemLabel='false' getItemCount='GetColourCount' getItemID='GetColourId' getItemImage='GetColourImage' " +
                     "getItemLabel='GetColourLabel' getItemScreentip='GetColourLabel' onAction='OnColour'/>");

        /// <summary>The menu entries of a colour gallery: colour (null for "leave"), name, and whether it is "Custom…".</summary>
        private static List<(string Hex, string Name, bool Custom)> Entries(string galleryId)
        {
            var list = new List<(string, string, bool)>();
            bool fill = galleryId == "galHLFill";
            if (!fill) list.Add((null, galleryId == "galHLFont" ? "Keep the text colour" : "Leave unchanged", false));
            foreach (var (hex, name) in fill ? FillColours : TextColours) list.Add((hex, name, false));
            list.Add((null, "Custom colour…", true));
            return list;
        }

        /// <summary>The setting a colour gallery edits.</summary>
        private static string Current(string galleryId)
        {
            if (galleryId == "galHLFill") return Settings.Current.HighlightFill;
            if (galleryId == "galHLFont") return Settings.Current.HighlightFont;
            var key = galleryId.Substring("galAC_".Length);
            return Settings.Current.AutoColours != null && Settings.Current.AutoColours.TryGetValue(key, out var v) ? v : null;
        }

        private static void SetCurrent(string galleryId, string hex)
        {
            if (galleryId == "galHLFill") Settings.Current.HighlightFill = hex;
            else if (galleryId == "galHLFont") Settings.Current.HighlightFont = hex ?? "";
            else (Settings.Current.AutoColours = Settings.Current.AutoColours ?? Settings.DefaultAutoColours())[galleryId.Substring("galAC_".Length)] = hex ?? "";
            Settings.Save();
        }

        private static string ColourName(string hex)
        {
            if (string.IsNullOrEmpty(hex)) return "unchanged";
            foreach (var (h, n) in TextColours) if (string.Equals(h, hex, System.StringComparison.OrdinalIgnoreCase)) return n;
            foreach (var (h, n) in FillColours) if (string.Equals(h, hex, System.StringComparison.OrdinalIgnoreCase)) return n;
            return hex.ToUpperInvariant();
        }

        public string GetColourMenuLabel(IRibbonControl control)
        {
            string id = control.Id, now = ColourName(Current(id));
            if (id == "galHLFill") return "Fill colour: " + now;
            if (id == "galHLFont") return "Text colour: " + (string.IsNullOrEmpty(Current(id)) ? "keep" : now);
            foreach (var (key, label) in Settings.AutoColourKinds)
                if (id == "galAC_" + key) return label + ": " + now;
            return id;
        }

        public object GetColourMenuImage(IRibbonControl control)
        {
            string hex = Current(control.Id);
            bool fill = control.Id == "galHLFill";
            return RibbonIcons.ToPicture(fill
                ? RibbonIcons.Swatch(hex, Settings.Current.HighlightFont, "", 16)
                : RibbonIcons.Swatch(control.Id == "galHLFont" ? Settings.Current.HighlightFill : null, hex, string.IsNullOrEmpty(hex) ? "–" : "A", 16));
        }

        public int GetColourCount(IRibbonControl control) => Entries(control.Id).Count;

        public string GetColourId(IRibbonControl control, int index) => control.Id + "_" + index;

        public string GetColourLabel(IRibbonControl control, int index) => Entries(control.Id)[index].Name;

        public object GetColourImage(IRibbonControl control, int index)
        {
            try
            {
                var (hex, _, custom) = Entries(control.Id)[index];
                System.Drawing.Bitmap bmp;
                if (custom) bmp = RibbonIcons.Swatch(null, "#5E8A87", "…", 24);
                else if (control.Id == "galHLFill") bmp = RibbonIcons.Swatch(hex, string.IsNullOrEmpty(Settings.Current.HighlightFont) ? null : Settings.Current.HighlightFont, "Ab", 24);
                else if (control.Id == "galHLFont") bmp = RibbonIcons.Swatch(Settings.Current.HighlightFill, hex, hex == null ? "–" : "Ab", 24);
                else bmp = RibbonIcons.Swatch(hex == "#FFFFFF" ? "#808080" : null, hex, hex == null ? "–" : "123", 24);
                return RibbonIcons.ToPicture(bmp);
            }
            catch (System.Exception ex) { Log.Error("Colour image", ex); return null; }
        }

        public void OnColour(IRibbonControl control, string selectedId, int selectedIndex)
        {
            string id = control.Id;
            var entries = Entries(id);
            if (selectedIndex < 0 || selectedIndex >= entries.Count) return;
            var (hex, name, custom) = entries[selectedIndex];
            if (custom)
            {
                using (var dlg = new System.Windows.Forms.ColorDialog { FullOpen = true, AnyColor = true })
                {
                    var now = Current(id);
                    if (!string.IsNullOrEmpty(now)) try { dlg.Color = System.Drawing.ColorTranslator.FromHtml(now); } catch { }
                    if (dlg.ShowDialog(new ExcelWindow()) != System.Windows.Forms.DialogResult.OK) return;
                    hex = $"#{dlg.Color.R:X2}{dlg.Color.G:X2}{dlg.Color.B:X2}";
                    name = hex;
                }
            }
            SetCurrent(id, hex);
            _ui?.Invalidate(); // labels and swatches show the new choice
            Log.Info($"Ribbon: colour {id} = {hex ?? "(none)"}");
            if (id.StartsWith("galHL"))
                ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(Editing.Formatting.ApplyHighlight));
            else
            {
                string label = GetColourMenuLabel(control);
                ExcelAsyncUtil.QueueAsMacro(() => Commands.Safe(() =>
                    ((Application)ExcelDnaUtil.Application).StatusBar = $"Chexcel: auto-colour {label}. Run Auto-Colour to apply it."));
            }
        }

        public void OnResetAutoColours(IRibbonControl control)
        {
            Settings.Current.AutoColours = Settings.DefaultAutoColours();
            Settings.Save();
            _ui?.Invalidate();
        }

        private static float _dpiScale;

        /// <summary>
        /// Icons are drawn at the size Office will show them (16/32 px times the screen scale), so the ribbon and the
        /// Quick Access Toolbar never stretch them and they stay sharp.
        /// </summary>
        private static int IconSize(bool large)
        {
            if (_dpiScale <= 0)
            {
                try { using (var g = System.Drawing.Graphics.FromHwnd(System.IntPtr.Zero)) _dpiScale = g.DpiX / 96f; }
                catch { _dpiScale = 1; }
                if (_dpiScale < 1) _dpiScale = 1;
            }
            return (int)System.Math.Round((large ? 32 : 16) * _dpiScale);
        }

        public object GetImage(IRibbonControl control)
        {
            try
            {
                var (icon, large) = Icons.TryGetValue(control.Id, out var v) ? v : ("about", false);                return RibbonIcons.ToPicture(RibbonIcons.Get(icon, IconSize(large)));
            }
            catch (System.Exception ex)
            {
                Log.Error("Ribbon icon " + control.Id, ex);
                return null;
            }
        }
    }
}
