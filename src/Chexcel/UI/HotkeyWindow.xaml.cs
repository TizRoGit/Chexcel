using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using ExcelDna.Integration;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>Settings dialog: rebind hotkeys and toggle explorer options. UI thread.</summary>
    public partial class HotkeyWindow : Window
    {
        private static HotkeyWindow _instance;

        private static readonly (string Id, string Title, string Hint)[] Commands =
        {
            (CommandIds.ExplorePrecedents, "Explore precedents", "Formula tree of the active cell"),
            (CommandIds.ExploreDependents, "Explore dependents", "Every cell that uses the active cell"),
            (CommandIds.JumpBack, "Jump back", "Previous location after a jump"),
            (CommandIds.JumpForward, "Jump forward", "Undo a jump back"),
            (CommandIds.PasteDuplicate, "Paste duplicate", "After Ctrl+C: exact formulas, references unchanged"),
            (CommandIds.PasteLink, "Paste link", "After Ctrl+C: =link to each copied cell"),
            (CommandIds.SimplifyFormula, "Simplify formula", "Lookups → cells, references → values"),
            (CommandIds.PruneFormula, "Prune formula", "Keep only the IF/CHOOSE branch in use"),
            (CommandIds.SuperWatchAdd, "Add to SuperWatch", "Watch the selected cells, with their row labels"),
            (CommandIds.SuperWatch, "SuperWatch", "Open the watch window"),
            (CommandIds.SuperFind, "SuperFind", "Search formulas, values, comments and names across sheets"),
            (CommandIds.FocusView, "Focus view", "Hide the ribbon, bars and headings; again to bring them back"),
            (CommandIds.CopyFilePath, "Copy file path", "Full path of the active workbook to the clipboard"),
            (CommandIds.Highlight, "Highlight", "Fill with the highlight colour; again to remove"),
            (CommandIds.CenterAcross, "Centre across selection", "Centre without merging"),
            (CommandIds.ToggleAnchoring, "Toggle $ anchoring", "A1 → $A$1 → A$1 → $A1 on the selection"),
            (CommandIds.FormulaMap, "Formula map", "Colour cells by type; again to restore formats"),
            (CommandIds.Undo, "Undo Chexcel edit", "Also available as Excel's Ctrl+Z"),
            (CommandIds.CycleNumberFormat, "Cycle number format", "#,##0 → 0.0 → % → x → dates → General"),
            (CommandIds.CycleFontColour, "Cycle font colour", "Black → blue → green → red → purple"),
            (CommandIds.AutoColour, "Auto-colour", "Font colour by cell type (colours set in the ribbon menu)"),
            (CommandIds.FlipSign, "Flip sign", "Negate numbers and formulas in the selection"),
            (CommandIds.SmartFill, "Smart Fill", "Fill right to the end of the timeline"),
            (CommandIds.CopySum, "Copy Sum", "Sum of the selection to the clipboard"),
            (CommandIds.MultiplyBy, "Multiply by…", "Scale numbers and formulas"),
            (CommandIds.WrapIfError, "Wrap in IFERROR", "=IFERROR(formula,0)"),
            (CommandIds.TraceError, "Trace error", "Follow #N/A, #DIV/0!… back to its source"),
            (CommandIds.Symbols, "Symbol again", "Insert the last symbol picked from the Symbols menu again"),
            (CommandIds.Compare, "Compare", "Two sheets or workbooks"),
            (CommandIds.ExportForAi, "Export for AI", "The workbook as one text file an AI assistant can read"),
            (CommandIds.UniqueFormulas, "Unique formulas", "Each distinct formula once"),
            (CommandIds.HardcodedFormulas, "Hardcoded numbers in formulas", "Formulas like =B4*1.05"),
            (CommandIds.ExternalLinks, "External links", "Formulas referring to other workbooks"),
            (CommandIds.SheetIndex, "Sheet index", "Index sheet with links to every sheet"),
            (CommandIds.TidyStyles, "Tidy styles and number formats", "Remove unused styles and formats, merge duplicate styles and formats"),
            (CommandIds.ToggleGridlines, "Toggle gridlines", "Show or hide gridlines"),
            (CommandIds.Pathfinder, "Pathfinder", "Path from the active cell to an output"),
            (CommandIds.DrillDown, "Drill down", "Every typed-in input the selected cells depend on"),
            (CommandIds.DrillUp, "Drill up", "Every final output the selected cells feed"),
            (CommandIds.CommentsList, "Comments", "Every comment and note in the workbook"),
            (CommandIds.CleanUp, "Clean up", "A1, 85% zoom, grouping collapsed"),
            (CommandIds.ToggleR1C1, "Toggle R1C1", "Switch reference style"),
        };

        private readonly List<Binding> _bindings;

        internal sealed class Binding : INotifyPropertyChanged
        {
            public string Id { get; set; }
            public string Title { get; set; }
            public string Hint { get; set; }
            private string _key;
            private bool _capturing;
            public string Key { get => _key; set { _key = value; Changed(nameof(Display)); } }
            public bool IsCapturing { get => _capturing; set { _capturing = value; Changed(nameof(IsCapturing)); Changed(nameof(Display)); } }
            public string Display => IsCapturing ? "Press keys…" : string.IsNullOrEmpty(Key) ? "(none)" : Hotkeys.Describe(Key);
            public event PropertyChangedEventHandler PropertyChanged;
            private void Changed(string p) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(p));
        }

        private Binding _capturing;

        public HotkeyWindow()
        {
            InitializeComponent();
            _bindings = Commands.Select(c => new Binding
            {
                Id = c.Id, Title = c.Title, Hint = c.Hint,
                Key = Settings.Current.Hotkeys.TryGetValue(c.Id, out var k) ? k : "",
            }).ToList();
            Rows.ItemsSource = _bindings;
            LiveNavigate.IsChecked = Settings.Current.ExplorerLiveNavigate;
            PreviewKeyDown += Window_PreviewKeyDown;
            SourceInitialized += (s, e) => Companion.CenterOverExcel(this);
            Closed += (s, e) => { if (_instance == this) _instance = null; };
        }

        private void KeyBox_MouseDown(object sender, MouseButtonEventArgs e)
        {
            var binding = (Binding)((FrameworkElement)sender).Tag;
            if (_capturing != null) _capturing.IsCapturing = false;
            _capturing = binding;
            binding.IsCapturing = true;
            Activate();
            Focus();
            e.Handled = true;
        }

        internal static void ShowDialogFor(IntPtr excelHwnd)
        {
            if (_instance != null) { _instance.Activate(); return; }
            var w = new HotkeyWindow();
            Companion.Attach(w, excelHwnd);
            _instance = w;
            // Opened from the ribbon: don't take activation from Excel (see Companion.ShowDeferred).
            Companion.ShowInactive(w);
        }

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            var binding = _capturing;
            var key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (binding == null) return;
            e.Handled = true;

            if (key == Key.Escape) { StopCapture(); return; }
            if (key == Key.Delete || key == Key.Back) { binding.Key = ""; StopCapture(); Validate(); return; }
            if (IsModifierOnly(key)) return;

            var mods = Keyboard.Modifiers;
            if ((mods & (ModifierKeys.Control | ModifierKeys.Alt)) == 0)
            {
                Warning.Text = "Shortcuts must include Ctrl or Alt, so they don't stop you typing in cells.";
                return;
            }
            var onKey = ToOnKey(key, mods);
            if (onKey == null) { Warning.Text = $"{key} can't be used as a shortcut."; return; }
            binding.Key = onKey;
            StopCapture();
            Validate();
        }

        private void StopCapture()
        {
            if (_capturing != null) _capturing.IsCapturing = false;
            _capturing = null;
        }

        private void Validate()
        {
            var dupes = _bindings.Where(b => !string.IsNullOrEmpty(b.Key)).GroupBy(b => b.Key).Where(g => g.Count() > 1).ToList();
            Warning.Text = dupes.Count == 0 ? "" :
                "Same shortcut used twice: " + string.Join("; ", dupes.Select(g => Hotkeys.Describe(g.Key) + " (" + string.Join(", ", g.Select(b => b.Title)) + ")"));
        }

        private static bool IsModifierOnly(Key k) =>
            k == Key.LeftCtrl || k == Key.RightCtrl || k == Key.LeftAlt || k == Key.RightAlt ||
            k == Key.LeftShift || k == Key.RightShift || k == Key.LWin || k == Key.RWin;

        /// <summary>WPF key + modifiers → Excel OnKey string, e.g. Ctrl+Alt+[ → "^%{[}".</summary>
        internal static string ToOnKey(Key key, ModifierKeys mods)
        {
            string k = KeyText(key);
            if (k == null) return null;
            var sb = new StringBuilder();
            if ((mods & ModifierKeys.Control) != 0) sb.Append('^');
            if ((mods & ModifierKeys.Alt) != 0) sb.Append('%');
            if ((mods & ModifierKeys.Shift) != 0) sb.Append('+');
            sb.Append(k);
            return sb.ToString();
        }

        private static string KeyText(Key key)
        {
            if (key >= Key.A && key <= Key.Z) return ((char)('a' + (key - Key.A))).ToString();
            if (key >= Key.D0 && key <= Key.D9) return ((char)('0' + (key - Key.D0))).ToString();
            if (key >= Key.NumPad0 && key <= Key.NumPad9) return "{" + (96 + (key - Key.NumPad0)) + "}";
            if (key >= Key.F1 && key <= Key.F12) return "{F" + (1 + (key - Key.F1)) + "}";
            switch (key)
            {
                case Key.OemOpenBrackets: return "{[}";
                case Key.OemCloseBrackets: return "{]}";
                case Key.OemComma: return ",";
                case Key.OemPeriod: return ".";
                case Key.OemMinus: return "-";
                case Key.OemPlus: return "=";
                case Key.OemSemicolon: return ";";
                case Key.OemQuotes: return "'";
                case Key.OemQuestion: return "/";
                case Key.Oem5: return "\\";
                case Key.OemTilde: return "`";
                case Key.Left: return "{LEFT}";
                case Key.Right: return "{RIGHT}";
                case Key.Up: return "{UP}";
                case Key.Down: return "{DOWN}";
                case Key.Home: return "{HOME}";
                case Key.End: return "{END}";
                case Key.PageUp: return "{PGUP}";
                case Key.PageDown: return "{PGDN}";
                case Key.Insert: return "{INSERT}";
                case Key.Enter: return "~";
                case Key.Space: return " ";
                default: return null;
            }
        }

        /// <summary>Clears every shortcut (the default). Other options are left as they are.</summary>
        private void Reset_Click(object sender, RoutedEventArgs e)
        {
            foreach (var b in _bindings) b.Key = "";
            Validate();
        }

        /// <summary>Fills in the suggested Ctrl+Alt set; commands without a suggestion keep what they have.</summary>
        private void Suggested_Click(object sender, RoutedEventArgs e)
        {
            var suggested = Settings.SuggestedHotkeys();
            foreach (var b in _bindings)
                if (suggested.TryGetValue(b.Id, out var k))
                {
                    // Free the key first if another command already uses it.
                    foreach (var other in _bindings) if (other != b && other.Key == k) other.Key = "";
                    b.Key = k;
                }
            Validate();
        }

        private void Cancel_Click(object sender, RoutedEventArgs e) => Close();

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            Validate();
            if (Warning.Text.Length > 0 && Warning.Text.StartsWith("Same", StringComparison.Ordinal)) return;
            foreach (var b in _bindings) Settings.Current.Hotkeys[b.Id] = b.Key ?? "";
            Settings.Current.ExplorerLiveNavigate = LiveNavigate.IsChecked == true;
            Settings.Save();
            // OnKey must be called on Excel's thread.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                Hotkeys.RegisterAll();
                try { ((Microsoft.Office.Interop.Excel.Application)ExcelDnaUtil.Application).StatusBar = "Chexcel: settings saved."; } catch { }
            });
            Close();
        }
    }
}
