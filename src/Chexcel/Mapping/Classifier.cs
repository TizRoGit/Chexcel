using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Chexcel.Formula;

namespace Chexcel.Mapping
{
    /// <summary>Formula map categories, in display order.</summary>
    public enum MapCategory
    {
        None = 0,
        Input,              // hardcoded number / boolean
        Calculation,        // formula referring only to its own sheet
        OffSheet,           // formula referring to another sheet of the same workbook
        External,           // formula referring to another workbook
        EmbeddedHardcode,   // formula containing a hardcoded number (e.g. =A1*1.05) or no references at all
    }

    /// <summary>Row-consistency marks (left-neighbour rule).</summary>
    public enum ConsistencyMark
    {
        None = 0,
        /// <summary>Differs from the formula on its left and the row then continues with the new formula.</summary>
        PatternChange,
        /// <summary>Differs from the formula on its left and is not continued on its right: a lone odd formula.</summary>
        Inconsistent,
    }

    /// <summary>Pure classification logic for the formula map (no Excel dependency).</summary>
    public static class Classifier
    {
        /// <summary>
        /// Classifies a formula. <paramref name="nameTarget"/> resolves a defined name to (isExternal, sheet it
        /// refers to or null if unknown/constant).
        /// </summary>
        public static MapCategory ClassifyFormula(string formula, string sheet, Func<string, (bool External, string Sheet)> nameTarget)
        {
            var f = Flags(formula, sheet, nameTarget);
            if (f.External) return MapCategory.External;
            if (f.Hardcoded) return MapCategory.EmbeddedHardcode;
            return f.OffSheet ? MapCategory.OffSheet : MapCategory.Calculation;
        }

        /// <summary>
        /// What a formula refers to: another workbook, another sheet, and whether it embeds a hardcoded number
        /// (=A1*1.05, or a formula with no references but a number such as =5*12).
        /// </summary>
        public static (bool External, bool OffSheet, bool Hardcoded) Flags(string formula, string sheet, Func<string, (bool External, string Sheet)> nameTarget) =>
            Deep.Run(() => FlagsCore(formula, sheet, nameTarget));

        private static (bool External, bool OffSheet, bool Hardcoded) FlagsCore(string formula, string sheet, Func<string, (bool External, string Sheet)> nameTarget)
        {
            var parse = Parser.Parse(formula);
            bool external = false, offSheet = false, anyRef = false, hardcode = false;
            Walk(parse.Root, null, -1, sheet, nameTarget, ref external, ref offSheet, ref anyRef, ref hardcode);
            // No references at all: =5*12 is a hidden input; =TODAY() or ="text" is not.
            if (!anyRef && !hardcode)
                hardcode = parse.Root.Descendants().OfType<LiteralNode>().Any(l => l.Kind == LiteralKind.Number);
            return (external, offSheet, hardcode);
        }

        private static void Walk(Node n, FunctionNode parentFn, int argIndex, string sheet, Func<string, (bool, string)> nameTarget,
                                 ref bool external, ref bool offSheet, ref bool anyRef, ref bool hardcode)
        { Formula.Deep.Check();
            switch (n)
            {
                case RefNode r:
                    anyRef = true;
                    if (r.Prefix?.Workbook != null) external = true;
                    else if (r.Prefix?.Sheet != null && !string.Equals(r.Prefix.Sheet, sheet, StringComparison.OrdinalIgnoreCase)) offSheet = true;
                    else if (r.Prefix?.SheetLast != null) offSheet = true;
                    return;

                case NameNode nm:
                {
                    var (ext, target) = nameTarget?.Invoke(nm.Name) ?? (false, null);
                    anyRef = true;
                    if (ext) external = true;
                    else if (target != null && !string.Equals(target, sheet, StringComparison.OrdinalIgnoreCase)) offSheet = true;
                    return;
                }

                case StructuredRefNode _:
                    anyRef = true;
                    return;

                case ErrorRefNode _:
                    anyRef = true;
                    return;

                case LiteralNode lit when lit.Kind == LiteralKind.Number:
                    if (IsFlaggedNumber(lit.Text, parentFn, argIndex)) hardcode = true;
                    return;

                case FunctionNode fn:
                    for (int i = 0; i < fn.Args.Count; i++)
                        Walk(Unwrap(fn.Args[i]), fn, i, sheet, nameTarget, ref external, ref offSheet, ref anyRef, ref hardcode);
                    return;

                default:
                    foreach (var c in n.Children)
                        Walk(c, null, -1, sheet, nameTarget, ref external, ref offSheet, ref anyRef, ref hardcode);
                    return;
            }
        }

        /// <summary>The hardcoded numbers in a formula, as written (e.g. "1.05", "12"); structural 0, 1 and arguments excluded.</summary>
        public static List<string> HardcodedNumbers(string formula) => Deep.Run(() => HardcodedNumbersCore(formula));

        private static List<string> HardcodedNumbersCore(string formula)
        {
            var found = new List<string>();
            var parse = Parser.Parse(formula);
            if (!parse.Ok) return found;
            void Collect(Node n, FunctionNode fn, int arg)
            {
                Deep.Check();
                switch (n)
                {
                    case LiteralNode lit when lit.Kind == LiteralKind.Number:
                        if (IsFlaggedNumber(lit.Text, fn, arg) && !found.Contains(lit.Text)) found.Add(lit.Text);
                        return;
                    case FunctionNode f:
                        for (int i = 0; i < f.Args.Count; i++) Collect(Unwrap(f.Args[i]), f, i);
                        return;
                    default:
                        foreach (var c in n.Children) Collect(c, null, -1);
                        return;
                }
            }
            Collect(parse.Root, null, -1);
            return found;
        }

        /// <summary>Strips parentheses and unary minus so "-1" or "(2)" as an argument is judged by its number.</summary>
        private static Node Unwrap(Node n)
        {
            while (true)
            {
                if (n is ParenNode p) { n = p.Inner; continue; }
                if (n is UnaryNode u && (u.Op == "-" || u.Op == "+") && u.Operand is LiteralNode) return u.Operand;
                return n;
            }
        }

        /// <summary>0 and 1 are structural almost everywhere; other numbers are hardcodes unless they are a known structural argument.</summary>
        private static bool IsFlaggedNumber(string text, FunctionNode fn, int argIndex)
        {
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) return false;
            if (v == 0 || v == 1) return false;
            if (fn == null) return true;
            switch (fn.Name)
            {
                case "ROUND": case "ROUNDUP": case "ROUNDDOWN": case "TRUNC": case "FIXED":
                    return argIndex != 1;
                case "INDEX":
                    return argIndex == 0;
                case "VLOOKUP": case "HLOOKUP":
                    return argIndex < 2;
                case "MATCH":
                    return argIndex != 2;
                case "XMATCH":
                    return argIndex < 2;
                case "XLOOKUP":
                    return argIndex < 4;
                case "CHOOSE":
                    return argIndex != 0;
                case "SUBTOTAL": case "AGGREGATE":
                    return argIndex > (fn.Name == "AGGREGATE" ? 1 : 0);
                case "WEEKDAY": case "WEEKNUM": case "YEARFRAC": case "DAYS360": case "NETWORKDAYS.INTL": case "WORKDAY.INTL":
                    return argIndex == 0;
                case "LARGE": case "SMALL":
                    return argIndex != 1;
                case "TEXT":
                    return false;
                case "MID":
                    return argIndex == 0;
                case "LEFT": case "RIGHT": case "REPT": case "SEARCH": case "FIND":
                    return argIndex == 0;
                default:
                    return true;
            }
        }

        /// <summary>
        /// Left-neighbour consistency for one row. <paramref name="keys"/> holds the R1C1 formula of each cell
        /// (null for non-formula cells). A cell is marked when it breaks an established pattern (its two left
        /// neighbours share a formula it differs from): Inconsistent if the next cell does not carry on with it,
        /// PatternChange if it does.
        /// </summary>
        public static ConsistencyMark[] RowConsistency(IReadOnlyList<string> keys)
        {
            var marks = new ConsistencyMark[keys.Count];
            for (int i = 1; i < keys.Count; i++)
            {
                string me = keys[i], left = keys[i - 1];
                if (me == null || left == null || me == left) continue;
                // Only judge against an established pattern: the two cells to the left must share a formula.
                // (Side-by-side different formulas such as start/end dates are not a broken row.)
                if (i < 2 || keys[i - 2] != left) continue;
                // Returning to the row's pattern straight after a lone outlier (X X Y X): only Y is marked.
                if (i >= 2 && keys[i - 2] == me && marks[i - 1] == ConsistencyMark.Inconsistent) continue;
                string right = i + 1 < keys.Count ? keys[i + 1] : null;
                marks[i] = right == me ? ConsistencyMark.PatternChange : ConsistencyMark.Inconsistent;
            }
            return marks;
        }
    }
}
