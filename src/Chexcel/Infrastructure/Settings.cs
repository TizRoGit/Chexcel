using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace Chexcel.Infrastructure
{
    /// <summary>User settings persisted as JSON in %APPDATA%\Chexcel\settings.json.</summary>
    [DataContract]
    public sealed class Settings
    {
        public static Settings Current { get; private set; } = new Settings();

        public static string FilePath { get; } = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Chexcel", "settings.json");

        /// <summary>Command id → Excel OnKey string (^ = Ctrl, % = Alt, + = Shift). Empty string = unbound.</summary>
        [DataMember(Order = 1)]
        public Dictionary<string, string> Hotkeys { get; set; } = DefaultHotkeys();

        /// <summary>Move Excel's selection as you browse the explorer tree.</summary>
        [DataMember(Order = 2)]
        public bool ExplorerLiveNavigate { get; set; } = true;

        /// <summary>Last explorer window bounds in DIPs: left, top, width, height. Null = default placement.</summary>
        // Stored under a new key in 0.6: windows saved at the old, larger default start at the new size once.
        [DataMember(Order = 3, Name = "ExplorerBounds06")]
        public double[] ExplorerBounds { get; set; }

        /// <summary>Chart series colours (hex RGB) in order; navy/grey investment-banking palette by default.</summary>
        [DataMember(Order = 4)]
        public List<string> ChartPalette { get; set; } = DefaultPalette();

        /// <summary>Bridge colours and the line-series accent (hex RGB).</summary>
        [DataMember(Order = 5)] public string ChartUp { get; set; } = "#3C7A4B";
        [DataMember(Order = 6)] public string ChartDown { get; set; } = "#B23A3A";
        [DataMember(Order = 7)] public string ChartLine { get; set; } = "#E07A1F";
        [DataMember(Order = 8)] public string ChartFont { get; set; } = "Arial";

        /// <summary>
        /// Run Chexcel windows on Excel's thread instead of a separate UI thread. Off by default: on Excel's
        /// thread Excel takes keystrokes away from Chexcel windows (breaking explorer keyboard navigation).
        /// </summary>
        // Stored under a new key: an earlier build saved "UiOnExcelThread": true, which must not carry over.
        [DataMember(Order = 9, Name = "UiOnExcelThreadExperimental")] public bool UiOnExcelThread { get; set; } = false;

        /// <summary>Explorer hides branches Excel is not using (IF/IFS/CHOOSE/IFERROR). Toggled with T.</summary>
        [DataMember(Order = 10)] public bool ExplorerTrimInactive { get; set; } = false;

        /// <summary>Outline explored / precedent / dependent cells on the sheet while the explorer is open (H toggles).</summary>
        [DataMember(Order = 11)] public bool ExplorerHighlight { get; set; } = true;

        /// <summary>Zoom used by Clean Up (percent).</summary>
        [DataMember(Order = 12)] public int CleanUpZoom { get; set; } = 85;

        /// <summary>Symbols menu: a currency symbol on numbers applies a currency number format (values stay numbers).</summary>
        [DataMember(Order = 13)] public bool SymbolCurrencyAsFormat { get; set; } = true;

        /// <summary>The last symbol inserted from the Symbols menu ("Insert last symbol again" repeats it).</summary>
        [DataMember(Order = 14)] public string LastSymbol { get; set; }

        /// <summary>Auto-colour font colour per cell type, "#RRGGBB"; empty = leave that type's colour alone.</summary>
        [DataMember(Order = 15)] public Dictionary<string, string> AutoColours { get; set; } = DefaultAutoColours();

        /// <summary>Highlight: fill colour ("#RRGGBB") and text colour ("#RRGGBB", empty = leave the text colour alone).</summary>
        [DataMember(Order = 16)] public string HighlightFill { get; set; } = "#FFFF00";
        [DataMember(Order = 17)] public string HighlightFont { get; set; } = "";

        /// <summary>Folder the last chart picture was exported to.</summary>
        [DataMember(Order = 18)] public string ChartExportFolder { get; set; }

        /// <summary>SuperWatch cells, in list order. Each comes back when its workbook is open.</summary>
        [DataMember(Order = 19)] public List<WatchItem> Watches { get; set; } = new List<WatchItem>();

        /// <summary>Formula bar and status bar ("11") to restore if Excel closed while in focus view; null when not in it.</summary>
        [DataMember(Order = 20)] public string FocusRestore { get; set; }

        /// <summary>SuperFind options, kept between searches.</summary>
        [DataMember(Order = 21)] public string FindOptions { get; set; }

        /// <summary>
        /// 1 from 1.0.2, when shortcuts became opt-in. Older files had every suggested shortcut switched on: those still
        /// set to the suggested key are cleared once; shortcuts the user changed are kept.
        /// </summary>
        [DataMember(Order = 22)] public int HotkeysVersion { get; set; } = 1;

        /// <summary>Auto-colour categories, in menu order: key, label.</summary>
        public static readonly (string Key, string Label)[] AutoColourKinds =
        {
            ("Input", "Inputs (hardcoded numbers)"),
            ("Formula", "Formulas"),
            ("SheetLink", "Links to other sheets"),
            ("External", "Links to other workbooks"),
            ("Hardcoded", "Formulas containing hardcoded numbers"),
        };

        public static Dictionary<string, string> DefaultAutoColours() => new Dictionary<string, string>
        {
            ["Input"] = "#0000FF",
            ["Formula"] = "#000000",
            ["SheetLink"] = "#008000",
            ["External"] = "#FF0000",
            ["Hardcoded"] = "#000000",
        };

        /// <summary>Commands that no longer exist: their saved hotkeys are dropped on load.</summary>
        private static readonly string[] RetiredCommands = { "Chexcel_CopyDuplicate" };

        /// <summary>Commands renamed in 1.1.0 (old name, new name): saved hotkeys move to the new name on load.</summary>
        private static readonly (string Old, string New)[] RenamedCommands =
        {
            ("Chexcel_PowerWatch", CommandIds.SuperWatch),
            ("Chexcel_PowerWatchAdd", CommandIds.SuperWatchAdd),
            ("Chexcel_PowerWatchClear", CommandIds.SuperWatchClear),
            ("Chexcel_PowerFind", CommandIds.SuperFind),
        };

        /// <summary>Moves hotkeys saved under a command's old name to its new name (a key already set on the new name wins).</summary>
        internal static bool MoveRenamedHotkeys(Dictionary<string, string> hotkeys)
        {
            bool moved = false;
            if (hotkeys == null) return false;
            foreach (var (oldId, newId) in RenamedCommands)
            {
                if (!hotkeys.TryGetValue(oldId, out var key)) continue;
                hotkeys.Remove(oldId);
                moved = true;
                if (!hotkeys.TryGetValue(newId, out var current) || string.IsNullOrEmpty(current)) hotkeys[newId] = key;
            }
            return moved;
        }

        public static List<string> DefaultPalette() => new List<string>
        {
            "#0B2545", "#5C6B73", "#8DA9C4", "#13315C", "#BFC5CC", "#3D3D3D",
        };

        // DataContract deserialisation skips constructors and initialisers; restore defaults first.
        [OnDeserializing]
        private void OnDeserializing(StreamingContext _)
        {
            Hotkeys = DefaultHotkeys();
            ExplorerLiveNavigate = true;
            ChartPalette = DefaultPalette();
            ChartUp = "#3C7A4B";
            ChartDown = "#B23A3A";
            ChartLine = "#E07A1F";
            ChartFont = "Arial";
            UiOnExcelThread = false;
            ExplorerHighlight = true;
            CleanUpZoom = 85;
            SymbolCurrencyAsFormat = true;
            AutoColours = DefaultAutoColours();
            HighlightFill = "#FFFF00";
            HighlightFont = "";
            Watches = new List<WatchItem>();
            HotkeysVersion = 0;
        }

        /// <summary>No shortcuts by default: every command is listed, unbound. Users pick their own in Settings.</summary>
        public static Dictionary<string, string> DefaultHotkeys()
        {
            var d = new Dictionary<string, string>();
            foreach (var id in SuggestedHotkeys().Keys) d[id] = "";
            return d;
        }

        /// <summary>A ready-made set offered by the Settings window's "Suggested keys" button.</summary>
        public static Dictionary<string, string> SuggestedHotkeys() => new Dictionary<string, string>
        {
            // [ ] { } ( ) ~ + ^ % must be wrapped in braces for OnKey.
            [CommandIds.ExplorePrecedents] = "^%{[}",
            [CommandIds.ExploreDependents] = "^%{]}",
            [CommandIds.JumpBack] = "^%{LEFT}",
            [CommandIds.JumpForward] = "^%{RIGHT}",
            [CommandIds.PasteDuplicate] = "^%v",
            [CommandIds.ToggleAnchoring] = "^%4",
            [CommandIds.FormulaMap] = "^%m",
            [CommandIds.Undo] = "^%z",
            [CommandIds.CycleNumberFormat] = "^%1",
            [CommandIds.CycleFontColour] = "^%2",
            [CommandIds.AutoColour] = "^%a",
            [CommandIds.FlipSign] = "^%-",
            [CommandIds.SmartFill] = "^%r",
            [CommandIds.CopySum] = "^%s",
            [CommandIds.TraceError] = "^%e",
            [CommandIds.Symbols] = "^%y",
            [CommandIds.PasteLink] = "^%l",
            [CommandIds.Highlight] = "^%h",
            [CommandIds.PruneFormula] = "^%p",
            [CommandIds.SimplifyFormula] = "^%f",
            [CommandIds.SuperWatchAdd] = "^%w",
            [CommandIds.FocusView] = "^%x",
            [CommandIds.SuperFind] = "^%g",
        };

        public static void Load()
        {
            try
            {
                if (File.Exists(FilePath))
                {
                    Settings s;
                    using (var fs = File.OpenRead(FilePath))
                        s = (Settings)Serializer().ReadObject(fs);
                    bool renamed = MoveRenamedHotkeys(s.Hotkeys);
                    bool migrated = s.HotkeysVersion < 1;
                    if (migrated)
                    {
                        foreach (var kv in SuggestedHotkeys())
                            if (s.Hotkeys.TryGetValue(kv.Key, out var k) && k == kv.Value) s.Hotkeys[kv.Key] = "";
                        s.HotkeysVersion = 1;
                        Log.Info("Shortcuts are now opt-in: suggested shortcuts cleared, your own kept");
                    }
                    // Fill in any commands added since the file was written.
                    foreach (var kv in DefaultHotkeys())
                        if (!s.Hotkeys.ContainsKey(kv.Key)) s.Hotkeys[kv.Key] = kv.Value;
                    foreach (var id in RetiredCommands) s.Hotkeys.Remove(id);
                    foreach (var kv in DefaultAutoColours())
                        if (s.AutoColours == null || !s.AutoColours.ContainsKey(kv.Key)) (s.AutoColours = s.AutoColours ?? new Dictionary<string, string>())[kv.Key] = kv.Value;
                    Current = s;
                    if (migrated || renamed) Save(); // after the file is closed
                    return;
                }
            }
            catch (Exception ex)
            {
                Log.Error("Settings load failed; using defaults", ex);
            }
            Current = new Settings();
            Save();
        }

        public static void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                using (var ms = new MemoryStream())
                {
                    using (var w = JsonReaderWriterFactory.CreateJsonWriter(ms, Encoding.UTF8, false, true, "  "))
                        Serializer().WriteObject(w, Current);
                    File.WriteAllBytes(FilePath, ms.ToArray());
                }
            }
            catch (Exception ex)
            {
                Log.Error("Settings save failed", ex);
            }
        }

        private static DataContractJsonSerializer Serializer() =>
            new DataContractJsonSerializer(typeof(Settings),
                new DataContractJsonSerializerSettings { UseSimpleDictionaryFormat = true });
    }

    /// <summary>One SuperWatch cell, as saved.</summary>
    [DataContract]
    public sealed class WatchItem
    {
        [DataMember(Order = 1)] public string Id { get; set; }
        /// <summary>Workbook full path (its name while unsaved).</summary>
        [DataMember(Order = 2)] public string Book { get; set; }
        [DataMember(Order = 3)] public string Sheet { get; set; }
        [DataMember(Order = 4)] public string Address { get; set; }
        /// <summary>Row label found when the cell was added, or the user's own.</summary>
        [DataMember(Order = 5)] public string Label { get; set; }
        /// <summary>Period / column heading found when the cell was added.</summary>
        [DataMember(Order = 6)] public string Period { get; set; }
        /// <summary>Value to measure change against: a number, or text for anything else. Null = none.</summary>
        [DataMember(Order = 7)] public double? Baseline { get; set; }
        [DataMember(Order = 8)] public string BaselineText { get; set; }
    }
}
