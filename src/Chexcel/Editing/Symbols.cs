using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Editing
{
    /// <summary>One symbol in the picker.</summary>
    internal sealed class SymbolInfo
    {
        public string Text;
        public string Name;
        public bool Currency;
        public SymbolInfo(string text, string name, bool currency = false) { Text = text; Name = name; Currency = currency; }
    }

    /// <summary>The symbol sets and the Excel-thread side of inserting them.</summary>
    internal static class Symbols
    {
        private static Excel.Application App => (Excel.Application)ExcelDnaUtil.Application;

        public static readonly (string Category, SymbolInfo[] Items)[] Sets =
        {
            ("Currency", new[]
            {
                new SymbolInfo("£", "Pound sterling", true), new SymbolInfo("€", "Euro", true), new SymbolInfo("$", "Dollar", true),
                new SymbolInfo("¥", "Yen / Yuan", true), new SymbolInfo("₹", "Indian rupee", true), new SymbolInfo("₩", "Korean won", true),
                new SymbolInfo("₽", "Russian ruble", true), new SymbolInfo("₺", "Turkish lira", true), new SymbolInfo("₪", "Israeli shekel", true),
                new SymbolInfo("₦", "Nigerian naira", true), new SymbolInfo("₫", "Vietnamese dong", true), new SymbolInfo("฿", "Thai baht", true),
                new SymbolInfo("₴", "Ukrainian hryvnia", true), new SymbolInfo("₱", "Philippine peso", true), new SymbolInfo("₡", "Costa Rican colón", true),
                new SymbolInfo("₲", "Paraguayan guaraní", true), new SymbolInfo("₵", "Ghanaian cedi", true), new SymbolInfo("₸", "Kazakh tenge", true),
                new SymbolInfo("₼", "Azerbaijani manat", true), new SymbolInfo("₾", "Georgian lari", true), new SymbolInfo("₿", "Bitcoin", true),
                new SymbolInfo("¢", "Cent", true), new SymbolInfo("₣", "Franc", true), new SymbolInfo("¤", "Generic currency", true),
            }),
            ("Punctuation", new[]
            {
                new SymbolInfo("–", "En dash (ranges: 2025–2030)"), new SymbolInfo("—", "Em dash"), new SymbolInfo("…", "Ellipsis"),
                new SymbolInfo("‘", "Left single quote"), new SymbolInfo("’", "Right single quote / apostrophe"), new SymbolInfo("“", "Left double quote"),
                new SymbolInfo("”", "Right double quote"), new SymbolInfo("«", "Left guillemet"), new SymbolInfo("»", "Right guillemet"),
                new SymbolInfo("•", "Bullet"), new SymbolInfo("·", "Middle dot"), new SymbolInfo("§", "Section"),
                new SymbolInfo("¶", "Paragraph (pilcrow)"), new SymbolInfo("†", "Dagger (footnote)"), new SymbolInfo("‡", "Double dagger"),
                new SymbolInfo("©", "Copyright"), new SymbolInfo("®", "Registered"), new SymbolInfo("™", "Trade mark"),
                new SymbolInfo("¿", "Inverted question mark"), new SymbolInfo("¡", "Inverted exclamation mark"), new SymbolInfo("′", "Prime (feet, minutes)"),
                new SymbolInfo("″", "Double prime (inches, seconds)"), new SymbolInfo("№", "Numero"), new SymbolInfo("&", "Ampersand"),
            }),
            ("Greek", new[]
            {
                new SymbolInfo("α", "alpha"), new SymbolInfo("β", "beta"), new SymbolInfo("γ", "gamma"), new SymbolInfo("δ", "delta"),
                new SymbolInfo("ε", "epsilon"), new SymbolInfo("ζ", "zeta"), new SymbolInfo("η", "eta"), new SymbolInfo("θ", "theta"),
                new SymbolInfo("ι", "iota"), new SymbolInfo("κ", "kappa"), new SymbolInfo("λ", "lambda"), new SymbolInfo("μ", "mu"),
                new SymbolInfo("ν", "nu"), new SymbolInfo("ξ", "xi"), new SymbolInfo("ο", "omicron"), new SymbolInfo("π", "pi"),
                new SymbolInfo("ρ", "rho"), new SymbolInfo("σ", "sigma"), new SymbolInfo("τ", "tau"), new SymbolInfo("υ", "upsilon"),
                new SymbolInfo("φ", "phi"), new SymbolInfo("χ", "chi"), new SymbolInfo("ψ", "psi"), new SymbolInfo("ω", "omega"),
                new SymbolInfo("Α", "Alpha"), new SymbolInfo("Β", "Beta"), new SymbolInfo("Γ", "Gamma"), new SymbolInfo("Δ", "Delta"),
                new SymbolInfo("Ε", "Epsilon"), new SymbolInfo("Ζ", "Zeta"), new SymbolInfo("Η", "Eta"), new SymbolInfo("Θ", "Theta"),
                new SymbolInfo("Ι", "Iota"), new SymbolInfo("Κ", "Kappa"), new SymbolInfo("Λ", "Lambda"), new SymbolInfo("Μ", "Mu"),
                new SymbolInfo("Ν", "Nu"), new SymbolInfo("Ξ", "Xi"), new SymbolInfo("Ο", "Omicron"), new SymbolInfo("Π", "Pi"),
                new SymbolInfo("Ρ", "Rho"), new SymbolInfo("Σ", "Sigma"), new SymbolInfo("Τ", "Tau"), new SymbolInfo("Υ", "Upsilon"),
                new SymbolInfo("Φ", "Phi"), new SymbolInfo("Χ", "Chi"), new SymbolInfo("Ψ", "Psi"), new SymbolInfo("Ω", "Omega"),
            }),
            ("Maths & arrows", new[]
            {
                new SymbolInfo("±", "Plus-minus"), new SymbolInfo("×", "Multiply"), new SymbolInfo("÷", "Divide"), new SymbolInfo("−", "Minus sign"),
                new SymbolInfo("≈", "Approximately"), new SymbolInfo("≠", "Not equal"), new SymbolInfo("≤", "Less or equal"), new SymbolInfo("≥", "Greater or equal"),
                new SymbolInfo("∞", "Infinity"), new SymbolInfo("√", "Square root"), new SymbolInfo("∑", "Sum"), new SymbolInfo("∆", "Change (increment)"),
                new SymbolInfo("∂", "Partial"), new SymbolInfo("∫", "Integral"), new SymbolInfo("%", "Percent"), new SymbolInfo("‰", "Per mille"),
                new SymbolInfo("°", "Degree"), new SymbolInfo("½", "Half"), new SymbolInfo("¼", "Quarter"), new SymbolInfo("¾", "Three quarters"),
                new SymbolInfo("²", "Superscript 2"), new SymbolInfo("³", "Superscript 3"), new SymbolInfo("→", "Right arrow"), new SymbolInfo("←", "Left arrow"),
                new SymbolInfo("↑", "Up arrow"), new SymbolInfo("↓", "Down arrow"), new SymbolInfo("↔", "Left-right arrow"), new SymbolInfo("⇒", "Implies"),
                new SymbolInfo("✓", "Tick"), new SymbolInfo("✗", "Cross"), new SymbolInfo("▲", "Up triangle"), new SymbolInfo("▼", "Down triangle"),
            }),
        };

        /// <summary>Ribbon id of a symbol: "sym_{set}_{index}".</summary>
        public static string Id(int set, int index) => $"sym_{set}_{index}";

        public static SymbolInfo FromId(string id)
        {
            var p = (id ?? "").Split('_');
            if (p.Length == 3 && p[0] == "sym" && int.TryParse(p[1], out int set) && int.TryParse(p[2], out int i) &&
                set >= 0 && set < Sets.Length && i >= 0 && i < Sets[set].Items.Length)
                return Sets[set].Items[i];
            return null;
        }

        public static SymbolInfo FromText(string text)
        {
            foreach (var (_, items) in Sets)
                foreach (var s in items)
                    if (s.Text == text) return s;
            return null;
        }

        /// <summary>
        /// Excel thread: inserts the symbol, reports in the status bar, and remembers it for "Insert last symbol again".
        /// When the symbol cannot go in the cell (formula, number, cell being edited) it is copied instead.
        /// </summary>
        public static void Run(SymbolInfo s)
        {
            string message;
            try { message = Insert(s, Settings.Current.SymbolCurrencyAsFormat); }
            catch (Exception ex)
            {
                Log.Error("Insert symbol", ex);
                message = $"could not change the cell: {s.Text} copied to the clipboard instead.";
            }
            if (message.Contains("copied"))
                try { System.Windows.Forms.Clipboard.SetText(s.Text); } catch (Exception ex) { Log.Error("Copy symbol", ex); }
            if (Settings.Current.LastSymbol != s.Text)
            {
                Settings.Current.LastSymbol = s.Text;
                try { Settings.Save(); } catch (Exception ex) { Log.Error("Save last symbol", ex); }
            }
            App.StatusBar = "Chexcel: " + message;
        }

        /// <summary>Insert last symbol again.</summary>
        public static void RunLast()
        {
            var s = FromText(Settings.Current.LastSymbol);
            if (s == null) { App.StatusBar = "Chexcel: pick a symbol from Chexcel ▸ Symbols first; Insert last symbol again then repeats it."; return; }
            Run(s);
        }

        /// <summary>
        /// Inserts a symbol into the active cell (Excel thread): empty cell → the symbol; text → appended; a number with a
        /// currency symbol → currency number format (the value stays a number). Returns a status message.
        /// </summary>
        public static string Insert(SymbolInfo s, bool currencyAsFormat)
        {
            if (!(App.Selection is Excel.Range sel)) return "Select a cell first.";
            var cell = App.ActiveCell;
            if (cell == null) return "Select a cell first.";
            // Currency on numbers (or a block of cells): a number format, so the values stay numeric.
            if (s.Currency && currencyAsFormat && (Convert.ToInt64(sel.CountLarge) > 1 || cell.Value2 is double))
                return ApplyCurrencyFormat(s.Text, sel);
            if ((bool)cell.HasFormula) return $"{Address(cell)} has a formula: {s.Text} copied, press F2 and Ctrl+V to put it in the formula.";
            object v = cell.Value2;
            if (v is double && s.Currency) return ApplyCurrencyFormat(s.Text, cell);
            if (v is double || v is bool) return $"{Address(cell)} holds a number: {s.Text} copied to the clipboard instead.";

            string text = v as string ?? "";
            UndoManager.Record("Insert " + s.Name, new[] { cell });
            // A leading = + - @ would make Excel read the cell as a formula: keep it text.
            string next = text + s.Text;
            cell.Value2 = text.Length == 0 && "=+-@".IndexOf(s.Text[0]) >= 0 ? "'" + next : next;
            UndoManager.RegisterExcelUndo();
            return $"Inserted {s.Text} ({s.Name}) in {Address(cell)}.";
        }

        /// <summary>Currency number format on the selection, model style: £1,234 / (£1,234) / –.</summary>
        private static string ApplyCurrencyFormat(string symbol, Excel.Range range)
        {
            var ws = (Excel.Worksheet)range.Worksheet;
            string q = "\"" + symbol.Replace("\"", "\"\"") + "\"";
            string fmt = $"{q}#,##0;({q}#,##0);\"–\"";
            FormatUndo.RecordNumberFormats("currency format", ws, range);
            range.NumberFormat = fmt;
            UndoManager.RegisterExcelUndo();
            return $"Applied {symbol} currency format to {range.Address[false, false]}.";
        }

        private static string Address(Excel.Range r) => r.Address[false, false];
    }
}
