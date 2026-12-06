using System;
using System.Collections.Generic;
using System.Globalization;
using System.Xml.Linq;
using Chexcel.Formula;
using Chexcel.Infrastructure;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Mapping
{
    /// <summary>The complete fill (interior) of a rectangle whose cells all share it.</summary>
    internal sealed class FillState
    {
        public int R1, C1, R2, C2;
        public int Pattern, ColorIndex, PatternColorIndex;
        public double Color, Tint, PatternColor, PatternTint;
        public int? ThemeColor, PatternThemeColor;

        public bool IsGradient => Pattern == 4000 || Pattern == 4001;

        public XElement ToXml() => new XElement("f",
            new XAttribute("a", $"{R1},{C1},{R2},{C2}"),
            new XAttribute("p", Pattern), new XAttribute("ci", ColorIndex), new XAttribute("c", Color.ToString("R", CultureInfo.InvariantCulture)),
            new XAttribute("t", Tint.ToString("R", CultureInfo.InvariantCulture)), new XAttribute("th", ThemeColor?.ToString() ?? ""),
            new XAttribute("pci", PatternColorIndex), new XAttribute("pc", PatternColor.ToString("R", CultureInfo.InvariantCulture)),
            new XAttribute("pt", PatternTint.ToString("R", CultureInfo.InvariantCulture)), new XAttribute("pth", PatternThemeColor?.ToString() ?? ""));

        public static FillState FromXml(XElement e)
        {
            var a = ((string)e.Attribute("a")).Split(',');
            int? OptInt(string s) => string.IsNullOrEmpty(s) ? (int?)null : int.Parse(s, CultureInfo.InvariantCulture);
            double D(string n) => double.Parse((string)e.Attribute(n), CultureInfo.InvariantCulture);
            return new FillState
            {
                R1 = int.Parse(a[0]), C1 = int.Parse(a[1]), R2 = int.Parse(a[2]), C2 = int.Parse(a[3]),
                Pattern = (int)e.Attribute("p"), ColorIndex = (int)e.Attribute("ci"), Color = D("c"), Tint = D("t"),
                ThemeColor = OptInt((string)e.Attribute("th")), PatternColorIndex = (int)e.Attribute("pci"),
                PatternColor = D("pc"), PatternTint = D("pt"), PatternThemeColor = OptInt((string)e.Attribute("pth")),
            };
        }
    }

    /// <summary>Captures and restores cell fills exactly (colour, theme colour + tint, pattern, pattern colour). Excel thread.</summary>
    internal static class FillStore
    {
        private const int XlNone = -4142, XlAutomatic = -4105, XlSolid = 1;

        /// <summary>Captures the fills of the given rectangles, splitting any rectangle whose cells differ.</summary>
        public static List<FillState> Capture(Excel.Worksheet ws, IEnumerable<(int R1, int C1, int R2, int C2)> rects)
        {
            var list = new List<FillState>();
            foreach (var r in rects) CaptureRect(ws, r.R1, r.C1, r.R2, r.C2, list);
            return list;
        }

        private static void CaptureRect(Excel.Worksheet ws, int r1, int c1, int r2, int c2, List<FillState> into)
        {
            Excel.Range rng = ws.Range[ws.Cells[r1, c1], ws.Cells[r2, c2]];
            var i = rng.Interior;
            object pattern = i.Pattern, color = i.Color, ci = i.ColorIndex, tint = i.TintAndShade,
                   pc = i.PatternColor, pci = i.PatternColorIndex, pt = i.PatternTintAndShade;
            object theme = TryGet(() => i.ThemeColor), ptheme = TryGet(() => i.PatternThemeColor);

            bool single = r1 == r2 && c1 == c2;
            bool mixed = IsMixed(pattern) || IsMixed(color) || IsMixed(ci) || IsMixed(tint) || IsMixed(pc) || IsMixed(pci) || IsMixed(pt) ||
                         theme is DBNull || ptheme is DBNull;
            if (mixed && !single)
            {
                if (r2 > r1)
                {
                    int mid = (r1 + r2) / 2;
                    CaptureRect(ws, r1, c1, mid, c2, into);
                    CaptureRect(ws, mid + 1, c1, r2, c2, into);
                }
                else
                {
                    int mid = (c1 + c2) / 2;
                    CaptureRect(ws, r1, c1, r2, mid, into);
                    CaptureRect(ws, r1, mid + 1, r2, c2, into);
                }
                return;
            }

            into.Add(new FillState
            {
                R1 = r1, C1 = c1, R2 = r2, C2 = c2,
                Pattern = ToInt(pattern, XlNone),
                ColorIndex = ToInt(ci, XlNone),
                Color = ToDouble(color, 16777215),
                Tint = ToDouble(tint, 0),
                ThemeColor = ThemeValue(theme),
                PatternColorIndex = ToInt(pci, XlAutomatic),
                PatternColor = ToDouble(pc, 0),
                PatternTint = ToDouble(pt, 0),
                PatternThemeColor = ThemeValue(ptheme),
            });
        }

        public static void Restore(Excel.Worksheet ws, IEnumerable<FillState> states)
        {
            foreach (var s in states)
            {
                try
                {
                    Excel.Range rng = ws.Range[ws.Cells[s.R1, s.C1], ws.Cells[s.R2, s.C2]];
                    var i = rng.Interior;
                    if (s.Pattern == XlNone || s.ColorIndex == XlNone)
                    {
                        i.Pattern = XlNone;
                        continue;
                    }
                    i.Pattern = s.Pattern;
                    if (s.ThemeColor.HasValue) i.ThemeColor = s.ThemeColor.Value;
                    else i.Color = s.Color;
                    i.TintAndShade = s.Tint;
                    if (s.Pattern != XlSolid)
                    {
                        if (s.PatternColorIndex == XlAutomatic) i.PatternColorIndex = XlAutomatic;
                        else if (s.PatternThemeColor.HasValue) i.PatternThemeColor = s.PatternThemeColor.Value;
                        else i.PatternColor = s.PatternColor;
                        i.PatternTintAndShade = s.PatternTint;
                    }
                }
                catch (Exception ex)
                {
                    Log.Error($"Fill restore failed at {A1Area.FromRange(s.R1, s.C1, s.R2, s.C2).ToAddress()}", ex);
                }
            }
        }

        private static object TryGet(Func<object> get)
        {
            try { return get(); } catch { return null; } // not a theme colour
        }

        private static bool IsMixed(object v) => v == null || v is DBNull;

        private static int? ThemeValue(object v)
        {
            if (v == null || v is DBNull) return null;
            try
            {
                int t = Convert.ToInt32(v, CultureInfo.InvariantCulture);
                return t > 0 ? t : (int?)null;
            }
            catch { return null; }
        }

        private static int ToInt(object v, int fallback)
        {
            try { return v == null || v is DBNull ? fallback : Convert.ToInt32(v, CultureInfo.InvariantCulture); } catch { return fallback; }
        }

        private static double ToDouble(object v, double fallback)
        {
            try { return v == null || v is DBNull ? fallback : Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { return fallback; }
        }
    }
}
