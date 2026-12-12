using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;

namespace Chexcel.UI
{
    /// <summary>
    /// Chexcel's ribbon icons, drawn in code in the style of Office's own "monoline" icons:
    /// <list type="bullet">
    /// <item>line drawings with a 1 px outline (2 px from 40 px up), a soft interior fill and at most one accent colour;</item>
    /// <item>no background tiles, so an icon keeps its shape when Office draws it as a white silhouette (the Quick Access
    /// Toolbar on a dark or coloured title bar uses the same image as the ribbon);</item>
    /// <item>a transparent gap, one line wide, where one element sits on another;</item>
    /// <item>edges and lines snapped to whole pixels at every size, so 16 px icons stay sharp;</item>
    /// <item>a light and a dark palette: Office doesn't recolour add-in icons for its dark themes, so Chexcel follows
    /// the Office theme itself (<see cref="OfficeThemeIsDark"/>).</item>
    /// </list>
    /// Designs use a 32×32 grid with 2 units of padding; everything scales to the size Office asks for.
    /// </summary>
    public static class RibbonIcons
    {
        // ---------------- palettes ----------------

        private sealed class Palette
        {
            public Color Line, Mid, Fill, Blue, BlueFill, Green, GreenFill, Red, RedFill, Yellow, YellowFill, Marker, Purple, PurpleFill;
        }

        private static readonly Palette LightPalette = new Palette
        {
            Line = Hex("#262626"), Mid = Hex("#7A7A7A"), Fill = Soft("#FFFFFF", NeutralAlpha),
            Blue = Hex("#1A6FD1"), BlueFill = Soft("#5FA4EC"),
            Green = Hex("#107C41"), GreenFill = Soft("#5CBF83"),
            Red = Hex("#D13438"), RedFill = Soft("#EC6E72"),
            Yellow = Hex("#B07A00"), YellowFill = Soft("#FFC21A"), Marker = Hex("#F7C600"),
            Purple = Hex("#7A43B6"), PurpleFill = Soft("#A57EE0"),
        };

        private static readonly Palette DarkPalette = new Palette
        {
            Line = Hex("#EDEDED"), Mid = Hex("#A3A3A3"), Fill = Soft("#8C8C8C", NeutralAlpha),
            Blue = Hex("#62ADF5"), BlueFill = Soft("#4A8FD8"),
            Green = Hex("#5FCB8E"), GreenFill = Soft("#43A56E"),
            Red = Hex("#F5797C"), RedFill = Soft("#CC5257"),
            Yellow = Hex("#F2C744"), YellowFill = Soft("#D4A62A"), Marker = Hex("#F7D23C"),
            Purple = Hex("#BC98F3"), PurpleFill = Soft("#9470D0"),
        };

        private static Color Hex(string h) => ColorTranslator.FromHtml(h);

        /// <summary>
        /// Interior fills are partly transparent. On the ribbon they read as soft tints; when Office draws an icon as
        /// a white silhouette (from its alpha), the outline stays solid and the inside stays lighter, so the shape
        /// still reads as a drawing rather than a solid blob.
        /// </summary>
        private const int FillAlpha = 96, NeutralAlpha = 56;
        private static Color Soft(string h, int alpha = FillAlpha) => Color.FromArgb(alpha, ColorTranslator.FromHtml(h));

        /// <summary>Draw icons for a dark Office theme (Dark Gray or Black, or "use system setting" with a dark Windows).</summary>
        public static bool Dark { get; set; }

        /// <summary>
        /// Whether Office uses a dark theme: Microsoft 365 keeps the choice in the roaming settings, older builds in
        /// "UI Theme" (0 Colorful, 3 Dark Gray, 4 Black, 5 White, 6 use the Windows setting).
        /// </summary>
        public static bool OfficeThemeIsDark()
        {
            int? theme = null;
            try
            {
                using (var ids = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common\Roaming\Identities"))
                    if (ids != null)
                        foreach (var id in ids.GetSubKeyNames())
                            using (var k = ids.OpenSubKey(id + @"\Settings\1186\{00000000-0000-0000-0000-000000000000}"))
                                if (k?.GetValue("Data") is byte[] b && b.Length >= 4) { theme = BitConverter.ToInt32(b, 0); break; }
                if (theme == null)
                    using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common"))
                        if (k?.GetValue("UI Theme") is int t) theme = t;
                if (theme == 3 || theme == 4) return true;
                if (theme == 6)
                    using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                        return k?.GetValue("AppsUseLightTheme") is int light && light == 0;
            }
            catch { }
            return false;
        }

        // ---------------- public API ----------------

        private static readonly Dictionary<string, Bitmap> Cache = new Dictionary<string, Bitmap>();

        public static Bitmap Get(string id, int size)
        {
            bool dark = Dark;
            string key = id + "@" + size + (dark ? "d" : "l");
            lock (Cache)
            {
                if (Cache.TryGetValue(key, out var bmp)) return bmp;
                bmp = Render(id, size, dark);
                Cache[key] = bmp;
                return bmp;
            }
        }

        private static Bitmap Render(string id, int size, bool dark, bool knock = true)
        {
            var bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            using (var c = new Ink(bmp, size, dark ? DarkPalette : LightPalette, knock))
                Draw(c, id);
            return bmp;
        }

        public static readonly string[] All =
        {
            "prec", "dep", "back", "fwd", "pastedup", "anchor", "undo", "map", "compare", "deltas", "audit",
            "unique", "unused", "dead", "flow", "path", "names", "unapplynames", "macros", "chart", "svg", "cleanup", "settings", "about",
            "autocolour", "numfmt", "fontcolour", "utilities", "copysum", "multiply", "flip", "iferror", "smartfill",
            "unhide", "rehide", "r1c1", "traceerror", "symbols", "pastelink", "highlight", "prune", "simplify", "comments",
            "centeracross", "gridlines", "sheetindex", "hardcodes", "extlinks", "tidystyles", "optreport", "aiexport", "logo",
        };

        // ---------------- designs (32 × 32 grid, live area 2–30) ----------------

        private static void Draw(Ink c, string id)
        {
            var p = c.Pal;
            switch (id)
            {
                case "prec":   // a big fx with a badge: back to the inputs (left) / on to the users (right)
                case "dep":
                {
                    bool prec = id == "prec";
                    var col = prec ? p.Blue : p.Yellow;
                    c.Glyph("fx", p.Line, 1, 1, 22, 24, italic: true);
                    // 16 units across, so the badge has an even width and the 2 px arrow sits exactly in its middle.
                    c.CutCircle(24, 24, 8);
                    c.Circle(24, 24, 8, col, col);
                    // At 16 px the arrow is only its head: a shaft one pixel long just blurs it.
                    float a = c.Large ? 4.5f : 3.5f;
                    if (prec) c.CutArrow(24 + a, 24, 24 - a, 24, heavy: true);
                    else c.CutArrow(24 - a, 24, 24 + a, 24, heavy: true);
                    break;
                }
                case "back":
                case "fwd":
                    c.Circle(16, 16, 14, p.Line, p.Fill);
                    if (id == "back") c.Arrow(24, 16, 7, 16, p.Blue, heavy: true);
                    else c.Arrow(8, 16, 25, 16, p.Blue, heavy: true);
                    break;
                case "pastedup":
                    Clipboard(c);
                    c.Bar(10, 15, 22, p.Blue);
                    c.Bar(10, 21, 22, p.Blue);
                    break;
                case "pastelink":
                    Clipboard(c);
                    Link(c, 23.5f, 23.5f, p.Blue);
                    break;
                case "anchor":
                    c.Glyph("$", p.Line, 6, 2, 20, 28);
                    break;
                case "undo":
                    using (var path = new GraphicsPath())
                    {
                        path.AddLine(c.P(9), c.P(11), c.P(19), c.P(11));
                        path.AddArc(c.P(12), c.P(11), c.P(14), c.P(14), 270, 180);
                        path.AddLine(c.P(19), c.P(25), c.P(11), c.P(25));
                        c.StrokePath(path, p.Blue, heavy: true);
                    }
                    c.Triangle(p.Blue, 3, 11, 10, 5.5f, 10, 16.5f);
                    break;
                case "map":
                    c.Sheet(2, 4, 28, 24, 3, 3, cells: new[] { p.BlueFill, p.Fill, p.GreenFill, p.Fill, p.YellowFill, p.BlueFill, p.GreenFill, p.Fill, p.YellowFill });
                    break;
                case "compare":
                    Page(c, 2, 4, 12, 24, lines: 3);
                    Page(c, 18, 4, 12, 24, lines: 0);
                    c.HLine(21, 27, 10, p.Mid);
                    c.HLine(21, 27, 16, p.Red, heavy: true);
                    c.HLine(21, 27, 22, p.Mid);
                    break;
                case "deltas":
                    c.Poly(p.Red, p.RedFill, 16, 3, 30, 28, 2, 28);
                    break;
                case "audit":
                    c.Sheet(2, 2, 22, 22, 3, 3);
                    Magnifier(c, 21, 21, 6);
                    break;
                case "unique":
                    c.Glyph("fx", p.Line, 2, 2, 20, 19, italic: true);
                    Tag(c, "1", p.Blue, p.BlueFill);
                    break;
                case "hardcodes":
                    c.Glyph("fx", p.Line, 2, 2, 20, 19, italic: true);
                    Tag(c, "#", p.Purple, p.PurpleFill);
                    break;
                case "unused":
                    c.Box(2, 4, 22, 18, p.Line, p.Fill);
                    c.Glyph("1", p.Blue, 3, 6, 20, 14);
                    Cross(c, 25, 25, p.Red);
                    break;
                case "dead":
                    c.Box(2, 4, 22, 18, p.Line, p.Fill);
                    if (c.Large) c.Glyph("fx", p.Line, 4, 6, 18, 14, italic: true);
                    else { c.HLine(6, 18, 10, p.Line); c.HLine(6, 14, 15, p.Line); }
                    Cross(c, 25, 25, p.Red);
                    break;
                case "flow":
                    c.Arrow(12.5f, 7, 19.5f, 12.5f, p.Blue);
                    c.Arrow(12.5f, 25, 19.5f, 19.5f, p.Blue);
                    Page(c, 2, 2, 10, 10, lines: 0);
                    Page(c, 2, 20, 10, 10, lines: 0);
                    c.Box(20, 8, 10, 16, p.Line, p.BlueFill);
                    break;
                case "path":
                    c.Polyline(p.Line, false, 11, 25, 16, 25, 16, 7, 21, 7);
                    c.Circle(7, 25, 4, p.Line, p.Fill);
                    c.Circle(25, 7, 4, p.Blue, p.BlueFill);
                    break;
                case "names":
                    c.Poly(p.Line, p.Fill, 2, 8, 20, 8, 29, 16, 20, 24, 2, 24);
                    c.Circle(21.5f, 16, 2, p.Line, null);
                    c.HLine(6, 15, 13, p.Mid);
                    c.HLine(6, 13, 19, p.Mid);
                    break;
                case "unapplynames":
                    c.Poly(p.Line, p.Fill, 2, 2, 14, 2, 20, 8, 14, 14, 2, 14);
                    c.Circle(14.5f, 8, 1.5f, p.Line, null);
                    c.Polyline(p.Blue, true, 7, 16, 7, 24, 14, 24);
                    c.Sheet(16, 17, 14, 13, 2, 2);
                    break;
                case "macros":
                    c.Box(2, 3, 26, 22, p.Line, p.Fill);
                    c.HLine(2, 28, 8, p.Line);
                    c.HLine(6, 15, 13, p.Mid);
                    c.HLine(6, 12, 18, p.Mid);
                    c.CutPoly(17, 15, 31, 22.5f, 17, 30);
                    c.Poly(p.Green, p.GreenFill, 18, 16, 30, 22.5f, 18, 29);
                    break;
                case "chart":
                    c.Box(7, 17, 6, 12, p.Blue, p.BlueFill, 0);
                    c.Box(15, 8, 6, 21, p.Blue, p.BlueFill, 0);
                    c.Box(23, 13, 6, 16, p.Blue, p.BlueFill, 0);
                    c.VLine(3, 3, 30, p.Line);
                    c.HLine(3, 30, 29, p.Line);
                    break;
                case "svg":    // a chart picture with an arrow out of it: export
                    c.Box(2, 2, 22, 22, p.Line, p.Fill);
                    c.Box(6, 13, 4, 7, p.Blue, p.BlueFill, 0);
                    c.Box(11, 8, 4, 12, p.Blue, p.BlueFill, 0);
                    c.Box(16, 11, 4, 9, p.Blue, p.BlueFill, 0);
                    c.CutRect(17, 17, 15, 15);
                    c.Arrow(19.5f, 29.5f, 29.5f, 19.5f, p.Line, heavy: true);
                    break;
                case "cleanup":
                    c.Line(27, 3, 17, 15, p.Line, heavy: true);
                    c.Poly(p.Yellow, p.YellowFill, 13, 13, 20, 20, 13, 29, 3, 23);
                    c.Line(8.5f, 26, 13.5f, 18.5f, p.Yellow);
                    c.CutStar(25, 24, 5.5f);
                    c.Star(25, 24, 5, p.Blue);
                    break;
                case "settings":
                    Gear(c);
                    break;
                case "about":
                    c.Circle(16, 16, 14, p.Blue, p.BlueFill);
                    c.Dot(16, 9.5f, 2, p.Blue);
                    c.Box(14.5f, 13.5f, 3, 11, p.Blue, p.Blue, 0);
                    break;
                case "autocolour":
                    c.Sheet(2, 3, 28, 26, 3, 1);
                    c.HLine(7, 21, 7.5f, p.Blue, heavy: true);
                    c.HLine(7, 25, 16, p.Line, heavy: true);
                    c.HLine(7, 19, 24.5f, p.Green, heavy: true);
                    break;
                case "fontcolour":
                    c.Glyph("A", p.Line, 6, 2, 20, 19);
                    c.Box(4, 24, 24, 5, p.Blue, p.Blue, 0);
                    break;
                case "numfmt":
                    c.Glyph("0.0", p.Line, 2, 7, 28, 18);
                    break;
                case "tidystyles":
                    c.Glyph("Aa", p.Line, 2, 4, 22, 17);
                    c.CutStar(25, 24, 6.5f);
                    c.Star(25, 24, 6, p.Blue);
                    break;
                case "copysum":
                    c.Glyph("Σ", p.Line, 3, 2, 17, 22);
                    c.CutRect(16, 16, 16, 16);
                    c.Box(21, 17, 9, 9, p.Blue, p.BlueFill);
                    c.CutRect(17, 21, 9, 9);
                    c.Box(17, 21, 9, 9, p.Blue, p.BlueFill);
                    break;
                case "multiply":
                    c.Circle(16, 16, 14, p.Line, p.Fill);
                    c.Line(10.5f, 10.5f, 21.5f, 21.5f, p.Blue, heavy: true);
                    c.Line(21.5f, 10.5f, 10.5f, 21.5f, p.Blue, heavy: true);
                    break;
                case "flip":
                    c.HLine(7, 25, 11, p.Line, heavy: true);
                    c.VLine(16, 3, 19, p.Line, heavy: true);
                    c.HLine(7, 25, 26, p.Blue, heavy: true);
                    break;
                case "r1c1":
                    c.Glyph("R1", p.Line, 3, 2, 26, 13);
                    c.Glyph("C1", p.Blue, 3, 17, 26, 13);
                    break;
                case "iferror":   // ( ⚠ ): an error wrapped in a formula
                    using (var l = new GraphicsPath())
                    {
                        l.AddBezier(c.P(8), c.P(3), c.P(1.5f), c.P(10), c.P(1.5f), c.P(22), c.P(8), c.P(29));
                        c.StrokePath(l, p.Line);
                    }
                    using (var r = new GraphicsPath())
                    {
                        r.AddBezier(c.P(24), c.P(3), c.P(30.5f), c.P(10), c.P(30.5f), c.P(22), c.P(24), c.P(29));
                        c.StrokePath(r, p.Line);
                    }
                    c.Poly(p.Yellow, p.YellowFill, 16, 7, 25, 24, 7, 24);
                    c.VLine(16, 12, 19, p.Line);
                    c.Dot(16, 21.5f, 1, p.Line);
                    break;
                case "utilities":
                    c.Box(11, 4, 10, 7, p.Line, null, 1.5f);
                    c.Box(2, 9, 28, 19, p.Line, p.Fill, 1.5f);
                    c.HLine(2, 30, 16, p.Line);
                    c.CutRect(13, 13, 6, 6);
                    c.Box(13, 13, 6, 6, p.Blue, p.BlueFill, 1);
                    break;
                case "smartfill":
                    c.Arrow(3, 8, 29, 8, p.Blue, heavy: true);
                    c.Sheet(2, 15, 28, 13, 1, 4, cells: new[] { p.BlueFill, p.Fill, p.Fill, p.Fill });
                    break;
                case "unhide":
                    Eye(c);
                    break;
                case "rehide":
                    Eye(c);
                    c.CutLine(5, 28, 27, 4);
                    c.Line(5, 28, 27, 4, p.Line, heavy: true);
                    break;
                case "symbols":
                    c.Glyph("Ω", p.Line, 4, 3, 24, 26);
                    break;
                case "traceerror":
                    c.Arrow(9, 23, 15.5f, 16.5f, p.Red);
                    c.Circle(6, 26, 4, p.Red, p.RedFill);
                    c.Box(14, 3, 16, 14, p.Line, p.Fill);
                    c.VLine(22, 6, 11.5f, p.Red, heavy: true);
                    c.Dot(22, 14, 1.2f, p.Red);
                    break;
                case "highlight":
                    c.Box(2, 26, 28, 4, p.Marker, p.Marker, 0);
                    c.CutPoly(8, 21, 21, 3, 29, 11, 15, 27, 6, 27);
                    c.Poly(p.Line, p.Fill, 12, 17, 21, 4, 28, 11, 16, 21);
                    c.Poly(p.Line, p.YellowFill, 12, 17, 16, 21, 13, 24, 9, 24, 9, 20);
                    break;
                case "prune":
                    c.Polyline(p.Line, false, 8, 16, 13, 16, 22, 8.5f);
                    c.Line(13, 16, 20, 22, p.Mid);
                    c.Circle(5, 16, 3, p.Line, p.Fill);
                    c.Circle(25, 7, 4, p.Green, p.GreenFill);
                    Cross(c, 25, 25, p.Red);
                    break;
                case "simplify":   // fx and a magic wand
                    c.Glyph("fx", p.Line, 2, 2, 20, 19, italic: true);
                    c.CutLine(15, 30, 24, 21);
                    c.Line(16, 29, 23.5f, 21.5f, p.Line, heavy: true);
                    c.CutStar(26.5f, 18.5f, 5.5f);
                    c.Star(26.5f, 18.5f, 5, p.Yellow);
                    break;
                case "comments":
                    c.Poly(p.Line, p.Fill, 2, 3, 26, 3, 26, 20, 13, 20, 7, 26, 7, 20, 2, 20);
                    c.HLine(6, 21, 9, p.Mid);
                    c.HLine(6, 16, 14, p.Mid);
                    Cross(c, 25, 25, p.Red);
                    break;
                case "centeracross":
                    c.Box(2, 9, 28, 14, p.Line, p.Fill);
                    c.VLine(11, 9, 12, p.Mid); c.VLine(11, 20, 23, p.Mid);
                    c.VLine(21, 9, 12, p.Mid); c.VLine(21, 20, 23, p.Mid);
                    c.Arrow(16, 16, 5, 16, p.Blue);
                    c.Arrow(16, 16, 27, 16, p.Blue);
                    break;
                case "gridlines":
                    c.Sheet(2, 2, 28, 28, 4, 4);
                    break;
                case "sheetindex":
                    c.Box(4, 2, 24, 28, p.Line, p.Fill, 1.5f);
                    for (int i = 0; i < 4; i++)
                    {
                        c.Box(8, 7 + i * 5.5f, 2, 2, p.Blue, p.Blue, 0);
                        c.HLine(13, i % 2 == 0 ? 24 : 21, 8 + i * 5.5f, p.Mid);
                    }
                    break;
                case "extlinks":
                    Page(c, 2, 2, 20, 22, lines: 3);
                    Link(c, 23.5f, 23.5f, p.Blue);
                    break;
                case "aiexport":   // a page of text with a speech bubble: the workbook as text, for a chat
                    Page(c, 3, 2, 19, 25, 5);
                    c.Box(14, 15, 16, 11, p.Blue, p.BlueFill, 3);
                    c.Dot(18.5f, 20.5f, 1.3f, p.Blue); c.Dot(22, 20.5f, 1.3f, p.Blue); c.Dot(25.5f, 20.5f, 1.3f, p.Blue);
                    c.Line(17, 26, 16, 29.5f, p.Blue); c.Line(16, 29.5f, 20.5f, 26, p.Blue);
                    break;
                case "optreport":   // a gauge: how heavy the workbook is
                    using (var g = new GraphicsPath())
                    {
                        g.AddArc(c.P(2), c.P(6), c.P(28), c.P(28), 180, 180);
                        g.CloseFigure();
                        c.FillPath(g, p.Fill);
                        c.StrokePath(g, p.Line);
                    }
                    c.Line(6.5f, 20, 8.5f, 20, p.Mid); c.Line(9, 12.5f, 10.5f, 14, p.Mid);
                    c.Line(16, 9.5f, 16, 11.5f, p.Mid); c.Line(23, 12.5f, 21.5f, 14, p.Mid);
                    c.Line(16, 20, 23, 13, p.Red, heavy: true);
                    c.Dot(16, 20, 2.5f, p.Line);
                    c.HLine(2, 30, 26, p.Line);
                    break;
                case "watch":   // a sheet under a magnifier (used only if Office lacks its Watch Window icon)
                    Page(c, 2, 2, 20, 24, lines: 3);
                    Magnifier(c, 21, 21, 6);
                    break;
                case "find":   // fallbacks for Office icons this Office may lack
                    Page(c, 2, 2, 20, 24, lines: 2);
                    Magnifier(c, 20, 20, 7);
                    break;
                case "focus":  // four corners pushed outwards: full screen
                    c.Line(3, 3, 10, 3, p.Line); c.Line(3, 3, 3, 10, p.Line);
                    c.Line(29, 3, 22, 3, p.Line); c.Line(29, 3, 29, 10, p.Line);
                    c.Line(3, 29, 10, 29, p.Line); c.Line(3, 29, 3, 22, p.Line);
                    c.Line(29, 29, 22, 29, p.Line); c.Line(29, 29, 29, 22, p.Line);
                    c.Box(9, 9, 14, 14, p.Line, p.Fill);
                    break;
                case "folder":
                case "copypath":
                case "duplicate":
                    Page(c, 4, 2, 18, 24, lines: 3);
                    if (id != "folder") Page(c, 10, 6, 18, 24, lines: 3);
                    break;
                case "logo":
                    // App mark: "cx" in the manner of Excel's fx, cut out of a rounded tile. Used for the ribbon group,
                    // the installer and Apps & features (there the letters are white, not cut out).
                    c.Box(1, 1, 30, 30, Hex("#0E5E60"), Hex("#0E5E60"), 7);
                    c.Glyph("cx", Color.White, 4, 4, 24, 21, italic: true, cut: true);
                    c.Box(7, 25, 18, 3, Hex("#F0A020"), Hex("#F0A020"), 1.5f);
                    break;
                default:
                    c.Glyph("?", p.Line, 4, 2, 24, 28);
                    break;
            }
        }

        // ---------------- shared parts ----------------

        private static void Clipboard(Ink c)
        {
            var p = c.Pal;
            c.Box(5, 4, 22, 26, p.Line, p.Fill, 2);
            c.CutRect(11, 2, 10, 6);
            c.Box(11, 2, 10, 6, p.Line, p.Fill, 1.5f);
        }

        private static void Page(Ink c, float x, float y, float w, float h, int lines)
        {
            var p = c.Pal;
            c.Box(x, y, w, h, p.Line, p.Fill);
            for (int i = 0; i < lines; i++)
            {
                float ly = y + h * (i + 1) / (lines + 1);
                c.HLine(x + 3, x + w - (i == lines - 1 ? 6 : 3), ly, p.Mid);
            }
        }

        /// <summary>A small labelled tag in the bottom-right corner (modifier).</summary>
        private static void Tag(Ink c, string text, Color line, Color fill)
        {
            c.CutRect(17, 17, 13, 13);
            c.Box(18, 18, 12, 12, line, fill, 1.5f);
            c.Glyph(text, line, 19.5f, 19.5f, 9, 9);
        }

        /// <summary>A red ×, bottom right (modifier: remove / unused).</summary>
        private static void Cross(Ink c, float cx, float cy, Color col)
        {
            const float r = 4.5f;
            c.CutLine(cx - r, cy - r, cx + r, cy + r);
            c.CutLine(cx - r, cy + r, cx + r, cy - r);
            c.Line(cx - r, cy - r, cx + r, cy + r, col, heavy: true);
            c.Line(cx - r, cy + r, cx + r, cy - r, col, heavy: true);
        }

        private static void Magnifier(Ink c, float cx, float cy, float r)
        {
            var p = c.Pal;
            c.CutCircle(cx, cy, r);
            c.CutLine(cx + r * 0.7f, cy + r * 0.7f, 30, 30);
            c.Circle(cx, cy, r, p.Line, p.Fill);
            c.Line(cx + r * 0.75f, cy + r * 0.75f, 29.5f, 29.5f, p.Line, heavy: true);
        }

        /// <summary>Two interlocking chain links on a diagonal.</summary>
        private static void Link(Ink c, float cx, float cy, Color col)
        {
            // Each link clears a gap around itself first, so the second link also cuts into the first (interlocking).
            c.Capsule(cx - 2.6f, cy + 2.6f, 11, 5.5f, -45, col, cut: true);
            c.Capsule(cx - 2.6f, cy + 2.6f, 11, 5.5f, -45, col);
            c.Capsule(cx + 2.6f, cy - 2.6f, 11, 5.5f, -45, col, cut: true);
            c.Capsule(cx + 2.6f, cy - 2.6f, 11, 5.5f, -45, col);
        }

        private static void Gear(Ink c)
        {
            var p = c.Pal;
            const int teeth = 8;
            const float cx = 16, cy = 16, ro = 14, ri = 10.5f;
            var pts = new List<float>();
            for (int i = 0; i < teeth; i++)
            {
                double a0 = (i - 0.22) * Math.PI * 2 / teeth, a1 = (i + 0.22) * Math.PI * 2 / teeth;
                double b0 = (i + 0.36) * Math.PI * 2 / teeth, b1 = (i + 0.64) * Math.PI * 2 / teeth;
                foreach (var (a, r) in new[] { (a0, ro), (a1, ro), (b0, ri), (b1, ri) })
                {
                    pts.Add(cx + (float)(r * Math.Cos(a)));
                    pts.Add(cy + (float)(r * Math.Sin(a)));
                }
            }
            c.Poly(p.Line, p.Fill, pts.ToArray());
            c.CutCircle(16, 16, 3.6f, gap: false);
            c.Circle(16, 16, 4, p.Line, null);
        }

        private static void Eye(Ink c)
        {
            var p = c.Pal;
            using (var path = new GraphicsPath())
            {
                path.AddBezier(c.P(2), c.P(16), c.P(8), c.P(6), c.P(24), c.P(6), c.P(30), c.P(16));
                path.AddBezier(c.P(30), c.P(16), c.P(24), c.P(26), c.P(8), c.P(26), c.P(2), c.P(16));
                path.CloseFigure();
                c.FillPath(path, p.Fill);
                c.StrokePath(path, p.Line);
            }
            c.Circle(16, 16, 5, p.Blue, p.BlueFill);
            c.Dot(16, 16, 1.8f, p.Blue);
        }

        // ---------------- drawing ----------------

        /// <summary>
        /// Draws one icon. Coordinates are in the 32-unit design grid; <see cref="P"/> converts to pixels. Box edges
        /// and horizontal / vertical lines are snapped to the pixel grid so they come out crisp at every size.
        /// The Cut* methods erase (make transparent), with a margin of one line width: the gap between elements.
        /// </summary>
        private sealed class Ink : IDisposable
        {
            private readonly Bitmap _bmp;
            private readonly Graphics _g;
            private readonly float _s;
            private readonly bool _knock;
            public readonly Palette Pal;
            /// <summary>Line width in pixels: 1 up to 32 px, then 2, then 3 (as Office's icons).</summary>
            public readonly float W;
            /// <summary>Heavier line for arrows and marks that carry the meaning.</summary>
            public readonly float WH;
            /// <summary>24 px and up: room for small text such as the fx in a cell.</summary>
            public readonly bool Large;

            public Ink(Bitmap bmp, int size, Palette pal, bool knock)
            {
                _bmp = bmp;
                _s = size / 32f;
                _knock = knock;
                Pal = pal;
                W = size <= 32 ? 1 : size <= 80 ? 2 : 3;
                WH = Math.Max(W, (float)Math.Round(size / 16f, MidpointRounding.AwayFromZero));
                Large = size >= 24;
                _g = Setup(Graphics.FromImage(bmp));
                _g.Clear(Color.Transparent);
            }

            private static Graphics Setup(Graphics g)
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.Half;   // pixel i spans [i, i+1]
                g.TextRenderingHint = TextRenderingHint.AntiAlias;
                g.CompositingQuality = CompositingQuality.HighQuality;
                return g;
            }

            public void Dispose() => _g.Dispose();

            public float P(float v) => v * _s;
            private float Edge(float v) => (float)Math.Round(v * _s, MidpointRounding.AwayFromZero);
            /// <summary>Centre of a line of width <paramref name="w"/> px near design coordinate v, on the pixel grid.</summary>
            private float Centre(float v, float w) => (float)Math.Round(v * _s - w / 2, MidpointRounding.AwayFromZero) + w / 2;

            private static Pen MakePen(Color col, float w, bool round = true) =>
                new Pen(col, w) { StartCap = round ? LineCap.Round : LineCap.Flat, EndCap = round ? LineCap.Round : LineCap.Flat, LineJoin = LineJoin.Round };

            // ---- boxes and shapes ----

            /// <summary>A box with an outline (null = none) and a fill (null = none); radius in design units.</summary>
            public void Box(float x, float y, float w, float h, Color? line, Color? fill, float radius = 1)
            {
                float l = Edge(x), t = Edge(y), r = Edge(x + w), b = Edge(y + h);
                if (r - l < 1) r = l + 1;
                if (b - t < 1) b = t + 1;
                float rad = radius <= 0 ? 0 : Math.Max(1f, radius * _s);
                if (fill is Color f)
                    using (var path = RR(l, t, r - l, b - t, rad)) using (var br = new SolidBrush(f)) _g.FillPath(br, path);
                if (line is Color ln && (fill == null || ln != fill))
                {
                    float hw = W / 2;
                    using (var path = RR(l + hw, t + hw, r - l - W, b - t - W, Math.Max(0, rad - hw)))
                    using (var pen = MakePen(ln, W, round: false)) _g.DrawPath(pen, path);
                }
            }

            /// <summary>A spreadsheet: outline, interior grid lines and optional cell fills (row by row).</summary>
            public void Sheet(float x, float y, float w, float h, int rows, int cols, Color[] cells = null)
            {
                float l = Edge(x), t = Edge(y), r = Edge(x + w), b = Edge(y + h);
                using (var br = new SolidBrush(Pal.Fill)) _g.FillRectangle(br, l, t, r - l, b - t);
                float[] xs = new float[cols + 1], ys = new float[rows + 1];
                for (int i = 0; i <= cols; i++) xs[i] = (float)Math.Round(l + (r - l) * i / cols);
                for (int i = 0; i <= rows; i++) ys[i] = (float)Math.Round(t + (b - t) * i / rows);
                if (cells != null)
                    for (int i = 0; i < rows; i++)
                        for (int j = 0; j < cols; j++)
                            if (i * cols + j < cells.Length)
                                using (var br = new SolidBrush(cells[i * cols + j])) _g.FillRectangle(br, xs[j], ys[i], xs[j + 1] - xs[j], ys[i + 1] - ys[i]);
                using (var pen = MakePen(Pal.Mid, W, round: false))
                {
                    // An odd-width line is centred on a pixel, an even-width one on a pixel edge.
                    float off = 0.5f * (W % 2);
                    for (int i = 1; i < cols; i++) _g.DrawLine(pen, xs[i] + off, t, xs[i] + off, b);
                    for (int i = 1; i < rows; i++) _g.DrawLine(pen, l, ys[i] + off, r, ys[i] + off);
                }
                using (var pen = MakePen(Pal.Line, W, round: false)) _g.DrawRectangle(pen, l + W / 2, t + W / 2, r - l - W, b - t - W);
            }

            public void Circle(float cx, float cy, float r, Color? line, Color? fill)
            {
                float l = Edge(cx - r), t = Edge(cy - r), rr = Edge(cx + r), b = Edge(cy + r);
                if (fill is Color f) using (var br = new SolidBrush(f)) _g.FillEllipse(br, l, t, rr - l, b - t);
                if (line is Color ln) using (var pen = MakePen(ln, W)) _g.DrawEllipse(pen, l + W / 2, t + W / 2, rr - l - W, b - t - W);
            }

            public void Dot(float cx, float cy, float r, Color col)
            {
                float rad = Math.Max(r * _s, 0.9f);
                using (var br = new SolidBrush(col)) _g.FillEllipse(br, P(cx) - rad, P(cy) - rad, 2 * rad, 2 * rad);
            }

            /// <summary>A polygon with an outline and a fill (design coordinates x, y, x, y…).</summary>
            public void Poly(Color? line, Color? fill, params float[] xy)
            {
                using (var path = PolyPath(xy))
                {
                    if (fill is Color f) FillPath(path, f);
                    if (line is Color ln) StrokePath(path, ln);
                }
            }

            public void Triangle(Color col, params float[] xy)
            {
                using (var path = PolyPath(xy)) { FillPath(path, col); StrokePath(path, col); }
            }

            public void Star(float cx, float cy, float r, Color col)
            {
                using (var path = PolyPath(StarPts(cx, cy, r))) FillPath(path, col);
            }

            /// <summary>A rounded capsule outline, rotated about its centre (chain link).</summary>
            public void Capsule(float cx, float cy, float len, float thick, float angle, Color col, bool cut = false)
            {
                float l = P(len), t = P(thick);
                void Paint(Graphics g, Pen pen)
                {
                    var state = g.Save();
                    g.TranslateTransform(P(cx), P(cy));
                    g.RotateTransform(angle);
                    using (var path = RR(-l / 2, -t / 2, l, t, t / 2)) g.DrawPath(pen, path);
                    g.Restore(state);
                }
                if (cut) Erase(g => { using (var pen = MakePen(Color.Black, 3 * W)) Paint(g, pen); });
                else using (var pen = MakePen(col, W)) Paint(_g, pen);
            }

            public void FillPath(GraphicsPath path, Color col)
            {
                using (var br = new SolidBrush(col)) _g.FillPath(br, path);
            }

            public void StrokePath(GraphicsPath path, Color col, bool heavy = false)
            {
                using (var pen = MakePen(col, heavy ? WH : W)) _g.DrawPath(pen, path);
            }

            /// <summary>Polygon path with its corners on pixel centres (so 1 px outlines are sharp, not two half-grey pixels).</summary>
            private GraphicsPath PolyPath(float[] xy)
            {
                var pts = new PointF[xy.Length / 2];
                for (int i = 0; i < pts.Length; i++) pts[i] = new PointF(Centre(xy[2 * i], W), Centre(xy[2 * i + 1], W));
                var path = new GraphicsPath();
                path.AddPolygon(pts);
                return path;
            }

            // ---- lines ----

            public void HLine(float x1, float x2, float y, Color col, bool heavy = false)
            {
                float w = heavy ? WH : W;
                float yy = Centre(y, w);
                using (var pen = MakePen(col, w, round: false)) _g.DrawLine(pen, Edge(x1), yy, Edge(x2), yy);
            }

            public void VLine(float x, float y1, float y2, Color col, bool heavy = false)
            {
                float w = heavy ? WH : W;
                float xx = Centre(x, w);
                using (var pen = MakePen(col, w, round: false)) _g.DrawLine(pen, xx, Edge(y1), xx, Edge(y2));
            }

            /// <summary>A short bar (heavy horizontal line), e.g. the strokes of "=".</summary>
            public void Bar(float x1, float y, float x2, Color col) => HLine(x1, x2, y, col, heavy: true);

            public void Line(float x1, float y1, float x2, float y2, Color col, bool heavy = false)
            {
                if (x1 == x2) { VLine(x1, Math.Min(y1, y2), Math.Max(y1, y2), col, heavy); return; }
                if (y1 == y2) { HLine(Math.Min(x1, x2), Math.Max(x1, x2), y1, col, heavy); return; }
                using (var pen = MakePen(col, heavy ? WH : W)) _g.DrawLine(pen, P(x1), P(y1), P(x2), P(y2));
            }

            /// <summary>Connected straight segments; horizontal / vertical ones are snapped. Optional arrow head at the end.</summary>
            public void Polyline(Color col, bool arrow, params float[] xy)
            {
                int n = xy.Length / 2;
                for (int i = 0; i + 1 < n; i++)
                {
                    float x1 = xy[2 * i], y1 = xy[2 * i + 1], x2 = xy[2 * i + 2], y2 = xy[2 * i + 3];
                    if (arrow && i == n - 2) { Arrow(x1, y1, x2, y2, col); break; }
                    // Extend joined segments by half a line so the corners meet.
                    float ex = x1 == x2 ? 0 : Math.Sign(x2 - x1) * 0.5f / _s * W, ey = y1 == y2 ? 0 : Math.Sign(y2 - y1) * 0.5f / _s * W;
                    Line(x1 - (i > 0 ? ex : 0), y1 - (i > 0 ? ey : 0), x2 + (i < n - 2 ? ex : 0), y2 + (i < n - 2 ? ey : 0), col);
                }
            }

            /// <summary>A line ending in a filled arrow head.</summary>
            public void Arrow(float x1, float y1, float x2, float y2, Color col, bool heavy = false) =>
                ArrowOn(_g, x1, y1, x2, y2, col, heavy);

            /// <summary>An arrow cut out of what is already drawn (white when cut-outs are off, e.g. the installer icon).</summary>
            public void CutArrow(float x1, float y1, float x2, float y2, bool heavy = false)
            {
                if (_knock) Erase(g => ArrowOn(g, x1, y1, x2, y2, Color.Black, heavy));
                else Arrow(x1, y1, x2, y2, Color.White, heavy);
            }

            private void ArrowOn(Graphics _g, float x1, float y1, float x2, float y2, Color col, bool heavy)
            {
                float w = heavy ? WH : W;
                float px1 = P(x1), py1 = P(y1), px2 = P(x2), py2 = P(y2);
                float dx = px2 - px1, dy = py2 - py1, len = (float)Math.Sqrt(dx * dx + dy * dy);
                if (len < 0.01f) return;
                dx /= len; dy /= len;
                float head = Math.Max(P(heavy ? 7 : 5.5f), w * 3.2f), half = head * (heavy ? 0.62f : 0.6f);
                float bx = px2 - dx * head, by = py2 - dy * head;
                bool straight = x1 == x2 || y1 == y2;
                if (straight)
                {
                    // Snap the shaft to the pixel grid.
                    if (y1 == y2) { float yy = Centre(y1, w); py1 = py2 = by = yy; }
                    else { float xx = Centre(x1, w); px1 = px2 = bx = xx; }
                }
                using (var pen = MakePen(col, w, round: !straight)) _g.DrawLine(pen, px1, py1, bx + dx * 0.5f, by + dy * 0.5f);
                using (var path = new GraphicsPath())
                {
                    path.AddPolygon(new[] { new PointF(px2, py2), new PointF(bx - dy * half, by + dx * half), new PointF(bx + dy * half, by - dx * half) });
                    using (var br = new SolidBrush(col)) _g.FillPath(br, path);
                }
            }

            // ---- text ----

            /// <summary>Text fitted to its ink in the box and centred (Segoe UI Semibold).</summary>
            public void Glyph(string text, Color col, float x, float y, float w, float h, bool italic = false, bool cut = false)
            {
                using (var path = new GraphicsPath())
                {
                    // Big glyphs in the regular weight (stems close to the line drawings around them); small text
                    // semibold, so it doesn't break up.
                    FontFamily ff;
                    try { ff = new FontFamily(P(h) >= 14 ? "Segoe UI" : "Segoe UI Semibold"); } catch { ff = new FontFamily("Segoe UI"); }
                    using (ff)
                    using (var sf = new StringFormat(StringFormat.GenericTypographic))
                        path.AddString(text, ff, (int)(italic ? FontStyle.Italic : FontStyle.Regular), 100, new PointF(0, 0), sf);
                    var ink = path.GetBounds();
                    if (ink.Width <= 0 || ink.Height <= 0) return;
                    float k = Math.Min(P(w) / ink.Width, P(h) / Math.Max(ink.Height, 66));
                    using (var m = new Matrix())
                    {
                        m.Translate(P(x + w / 2), P(y + h / 2));
                        m.Scale(k, k);
                        m.Translate(-(ink.X + ink.Width / 2), -(ink.Y + ink.Height / 2));
                        path.Transform(m);
                    }
                    if (cut && _knock) Erase(g => g.FillPath(Brushes.Black, path));
                    else FillPath(path, col);
                }
            }

            // ---- gaps (erase with a margin of one line width) ----

            public void CutRect(float x, float y, float w, float h) =>
                Erase(g => g.FillRectangle(Brushes.Black, Edge(x) - W, Edge(y) - W, Edge(x + w) - Edge(x) + 2 * W, Edge(y + h) - Edge(y) + 2 * W));

            public void CutCircle(float cx, float cy, float r, bool gap = true)
            {
                float m = gap ? W : 0;
                Erase(g => g.FillEllipse(Brushes.Black, Edge(cx - r) - m, Edge(cy - r) - m, Edge(cx + r) - Edge(cx - r) + 2 * m, Edge(cy + r) - Edge(cy - r) + 2 * m));
            }

            public void CutLine(float x1, float y1, float x2, float y2) =>
                Erase(g => { using (var pen = MakePen(Color.Black, WH + 2 * W)) g.DrawLine(pen, P(x1), P(y1), P(x2), P(y2)); });

            public void CutPoly(params float[] xy) =>
                Erase(g =>
                {
                    using (var path = PolyPath(xy))
                    using (var pen = MakePen(Color.Black, 2 * W)) { g.FillPath(Brushes.Black, path); g.DrawPath(pen, path); }
                });

            public void CutStar(float cx, float cy, float r) => CutPoly(StarPts(cx, cy, r));

            /// <summary>Takes the coverage of what <paramref name="draw"/> paints out of the icon's alpha.</summary>
            private void Erase(Action<Graphics> draw)
            {
                using (var mask = new Bitmap(_bmp.Width, _bmp.Height, PixelFormat.Format32bppArgb))
                {
                    using (var mg = Setup(Graphics.FromImage(mask)))
                    {
                        mg.Clear(Color.Transparent);
                        draw(mg);
                    }
                    _g.Flush(FlushIntention.Sync);
                    var rect = new Rectangle(0, 0, _bmp.Width, _bmp.Height);
                    var dst = _bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
                    var src = mask.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    try
                    {
                        int n = dst.Stride * dst.Height;
                        var d = new byte[n];
                        var s = new byte[src.Stride * src.Height];
                        System.Runtime.InteropServices.Marshal.Copy(dst.Scan0, d, 0, n);
                        System.Runtime.InteropServices.Marshal.Copy(src.Scan0, s, 0, s.Length);
                        for (int i = 3; i < n; i += 4)
                            d[i] = (byte)(d[i] * (255 - s[i]) / 255);
                        System.Runtime.InteropServices.Marshal.Copy(d, 0, dst.Scan0, n);
                    }
                    finally
                    {
                        _bmp.UnlockBits(dst);
                        mask.UnlockBits(src);
                    }
                }
            }
        }

        private static float[] StarPts(float cx, float cy, float r) => new[]
        {
            cx, cy - r, cx + r * 0.3f, cy - r * 0.3f, cx + r, cy, cx + r * 0.3f, cy + r * 0.3f,
            cx, cy + r, cx - r * 0.3f, cy + r * 0.3f, cx - r, cy, cx - r * 0.3f, cy - r * 0.3f,
        };

        private static GraphicsPath RR(float x, float y, float w, float h, float r)
        {
            var p = new GraphicsPath();
            if (r <= 0.01f || w <= 0 || h <= 0) { p.AddRectangle(new RectangleF(x, y, Math.Max(w, 0.01f), Math.Max(h, 0.01f))); return p; }
            float d = Math.Min(2 * r, Math.Min(w, h));
            p.AddArc(x, y, d, d, 180, 90);
            p.AddArc(x + w - d, y, d, d, 270, 90);
            p.AddArc(x + w - d, y + h - d, d, d, 0, 90);
            p.AddArc(x, y + h - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        // ---------------- gallery tiles (symbols, colour menus) ----------------

        /// <summary>A symbol drawn as a ribbon gallery tile (bigger and clearer than a gallery text label).</summary>
        public static Bitmap Glyph(string text, int size)
        {
            string key = "glyph:" + text + "@" + size;
            lock (Cache)
            {
                if (Cache.TryGetValue(key, out var bmp)) return bmp;
                bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
                using (var g = Graphics.FromImage(bmp))
                using (var font = new Font("Segoe UI Symbol", size * 0.6f, FontStyle.Regular, GraphicsUnit.Pixel))
                using (var brush = new SolidBrush(Color.FromArgb(0x1F, 0x2A, 0x30)))
                using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    g.Clear(Color.Transparent);
                    // A light tile, so the glyph reads in both the light and dark Office themes.
                    using (var tile = RR(0.5f, 0.5f, size - 1.5f, size - 1.5f, 3))
                    {
                        using (var fill = new SolidBrush(Color.FromArgb(0xF7, 0xFA, 0xFA))) g.FillPath(fill, tile);
                        using (var edge = new Pen(Color.FromArgb(0xC9, 0xD6, 0xD6))) g.DrawPath(edge, tile);
                    }
                    g.DrawString(text, font, brush, new RectangleF(0, 0, size, size + 1), fmt);
                }
                Cache[key] = bmp;
                return bmp;
            }
        }

        /// <summary>A colour-menu tile: <paramref name="text"/> in a text colour on a fill (null fill = white, null text = no text).</summary>
        public static Bitmap Swatch(string fillHex, string textHex, string text, int size)
        {
            string key = $"swatch:{fillHex}|{textHex}|{text}@{size}";
            lock (Cache)
            {
                if (Cache.TryGetValue(key, out var bmp)) return bmp;
                bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
                using (var g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    g.Clear(Color.Transparent);
                    using (var tile = RR(0.5f, 0.5f, size - 1.5f, size - 1.5f, 3))
                    {
                        using (var fill = new SolidBrush(Parse(fillHex) ?? Color.White)) g.FillPath(fill, tile);
                        using (var edge = new Pen(Color.FromArgb(0xB0, 0xBC, 0xBC))) g.DrawPath(edge, tile);
                    }
                    if (!string.IsNullOrEmpty(text))
                        using (var font = new Font("Segoe UI", size * 0.42f, FontStyle.Bold, GraphicsUnit.Pixel))
                        using (var brush = new SolidBrush(Parse(textHex) ?? Color.FromArgb(0x1F, 0x2A, 0x30)))
                        using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                            g.DrawString(text, font, brush, new RectangleF(0, 0, size, size + 1), fmt);
                }
                Cache[key] = bmp;
                return bmp;
            }
        }

        private static Color? Parse(string hex)
        {
            if (string.IsNullOrWhiteSpace(hex)) return null;
            try { return ColorTranslator.FromHtml(hex.StartsWith("#") ? hex : "#" + hex); } catch { return null; }
        }

        // ---------------- output ----------------

        /// <summary>Converts a bitmap to the IPictureDisp the ribbon expects (keeps the alpha channel).</summary>
        public static object ToPicture(Bitmap bmp) => PictureConverter.Convert(bmp);

        /// <summary>Writes a multi-size .ico (16–256 px, PNG-compressed entries) of one icon.</summary>
        public static void SaveIco(string id, string path)
        {
            int[] sizes = { 16, 20, 24, 32, 40, 48, 64, 256 };
            var pngs = new List<byte[]>();
            foreach (int s in sizes)
                using (var ms = new System.IO.MemoryStream())
                {
                    using (var bmp = Render(id, s, dark: false, knock: false)) bmp.Save(ms, ImageFormat.Png);
                    pngs.Add(ms.ToArray());
                }
            using (var f = new System.IO.BinaryWriter(System.IO.File.Create(path)))
            {
                f.Write((short)0); f.Write((short)1); f.Write((short)sizes.Length);
                int offset = 6 + 16 * sizes.Length;
                for (int i = 0; i < sizes.Length; i++)
                {
                    f.Write((byte)(sizes[i] >= 256 ? 0 : sizes[i]));
                    f.Write((byte)(sizes[i] >= 256 ? 0 : sizes[i]));
                    f.Write((byte)0); f.Write((byte)0);
                    f.Write((short)1); f.Write((short)32);
                    f.Write(pngs[i].Length); f.Write(offset);
                    offset += pngs[i].Length;
                }
                foreach (var p in pngs) f.Write(p);
            }
        }

        /// <summary>
        /// Renders every icon into one PNG for design review, in bands: light theme, dark theme, and white silhouettes
        /// on Excel's green and on black (how a Quick Access Toolbar in the title bar can show them). Each band has
        /// the 32 px icon above the 16 px one. <paramref name="zoom"/> enlarges the sheet (nearest neighbour).
        /// </summary>
        public static void RenderSheet(string path, int zoom = 1, int large = 32, int small = 16)
        {
            int n = All.Length, perRow = 13, rows = (n + perRow - 1) / perRow;
            int cell = large + 14, bandH = rows * (large + small + 18) + 8;
            var bgs = new[] { Hex("#F3F3F3"), Hex("#262626"), Hex("#217346"), Hex("#000000") };
            using (var sheet = new Bitmap(cell * perRow + 8, bandH * bgs.Length, PixelFormat.Format32bppArgb))
            {
                using (var g = Graphics.FromImage(sheet))
                {
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    for (int band = 0; band < bgs.Length; band++)
                    {
                        using (var br = new SolidBrush(bgs[band])) g.FillRectangle(br, 0, band * bandH, sheet.Width, bandH);
                        bool dark = band != 0;
                        for (int i = 0; i < n; i++)
                        {
                            Bitmap big = Render(All[i], large, dark), sm = Render(All[i], small, dark);
                            if (band >= 2) { big = Silhouette(big); sm = Silhouette(sm); }
                            int x = 6 + (i % perRow) * cell, y = band * bandH + 6 + (i / perRow) * (large + small + 18);
                            g.DrawImage(big, x, y, large, large);
                            g.DrawImage(sm, x + (large - small) / 2, y + large + 6, small, small);
                        }
                    }
                }
                if (zoom <= 1) { sheet.Save(path, ImageFormat.Png); return; }
                using (var z = new Bitmap(sheet.Width * zoom, sheet.Height * zoom, PixelFormat.Format32bppArgb))
                {
                    using (var g = Graphics.FromImage(z))
                    {
                        g.InterpolationMode = InterpolationMode.NearestNeighbor;
                        g.PixelOffsetMode = PixelOffsetMode.Half;
                        g.DrawImage(sheet, 0, 0, z.Width, z.Height);
                    }
                    z.Save(path, ImageFormat.Png);
                }
            }
        }

        private static Bitmap Silhouette(Bitmap src)
        {
            var b = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
            for (int y = 0; y < src.Height; y++)
                for (int x = 0; x < src.Width; x++)
                    b.SetPixel(x, y, Color.FromArgb(src.GetPixel(x, y).A, 255, 255, 255));
            return b;
        }

        /// <summary>
        /// Developer aid for choosing built-in (imageMso) icons: draws each named Office icon at 32 and 16 px with
        /// its name, on a light and a dark band, and returns the names Office doesn't know. Must run inside Excel:
        /// CommandBars.GetImageMso can't hand its picture to another process.
        /// </summary>
        public static List<string> ImageMsoSheet(object bars, IList<string> names, string path)
        {
            var found = new List<(string Name, Bitmap Big, Bitmap Small)>();
            var missing = new List<string>();
            foreach (var n in names)
            {
                try { found.Add((n, FromPicture(GetImageMso(bars, n, 32)), FromPicture(GetImageMso(bars, n, 16)))); }
                catch { missing.Add(n); }
            }
            const int perRow = 8, cw = 150, ch = 76;
            int rows = Math.Max(1, (found.Count + perRow - 1) / perRow);
            using (var sheet = new Bitmap(perRow * cw, rows * ch * 2, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(sheet))
            using (var font = new Font("Segoe UI", 7.5f))
            {
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                for (int band = 0; band < 2; band++)
                {
                    int top = band * rows * ch;
                    using (var bg = new SolidBrush(band == 0 ? Hex("#F3F3F3") : Hex("#262626")))
                        g.FillRectangle(bg, 0, top, sheet.Width, rows * ch);
                    for (int i = 0; i < found.Count; i++)
                    {
                        int x = (i % perRow) * cw, y = top + (i / perRow) * ch;
                        g.DrawImage(found[i].Big, x + 50, y + 6, 32, 32);
                        g.DrawImage(found[i].Small, x + 92, y + 14, 16, 16);
                        g.DrawString(found[i].Name, font, band == 0 ? Brushes.Black : Brushes.White, new RectangleF(x + 2, y + 44, cw - 4, 30));
                    }
                }
                sheet.Save(path, ImageFormat.Png);
            }
            return missing;
        }

        /// <summary>CommandBars.GetImageMso, late bound (no stdole reference). Throws if Office has no icon of that name.</summary>
        public static object GetImageMso(object bars, string name, int size) =>
            bars.GetType().InvokeMember("GetImageMso", System.Reflection.BindingFlags.InvokeMethod, null, bars, new object[] { name, size, size });

        /// <summary>Copies an IPictureDisp bitmap (32 bpp, premultiplied alpha) into a Bitmap, keeping transparency.</summary>
        private static Bitmap FromPicture(object pic)
        {
            int handle = Convert.ToInt32(pic.GetType().InvokeMember("Handle", System.Reflection.BindingFlags.GetProperty, null, pic, null));
            using (var src = Image.FromHbitmap(new IntPtr(handle)))
            {
                var rect = new Rectangle(0, 0, src.Width, src.Height);
                var data = src.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
                try
                {
                    using (var view = new Bitmap(src.Width, src.Height, data.Stride, PixelFormat.Format32bppPArgb, data.Scan0))
                        return new Bitmap(view);
                }
                finally { src.UnlockBits(data); }
            }
        }

        private sealed class PictureConverter : System.Windows.Forms.AxHost
        {
            private PictureConverter() : base("") { }
            public static object Convert(Image image) => GetIPictureDispFromPicture(image);
        }
    }
}
