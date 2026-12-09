using System;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Threading;
using ExcelDna.Integration;
using Excel = Microsoft.Office.Interop.Excel;

namespace Chexcel.Infrastructure
{
    /// <summary>
    /// Shortly after Excel starts, compiles (JIT) the formula parser, explorer engine and dependency index on a
    /// low-priority background thread, so the first explorer of the session opens without that delay (about 0.3 s).
    /// Only code that never touches Excel or WPF objects in its static fields is prepared here: preparing a method can
    /// run its type's static initialisers, and those must not create Excel or WPF objects on this thread.
    /// </summary>
    internal static class Warmup
    {
        private static readonly string[] Namespaces = { "Chexcel.Formula", "Chexcel.Dependencies", "Chexcel.Formats" };
        private static readonly Type[] Types =
        {
            typeof(Explorer.ExplorerEngine), typeof(Explorer.ExplorerNode), typeof(Explorer.CellContext), typeof(Explorer.SheetLabels), typeof(Explorer.ValueFormatter),
        };

        private static bool _excelWarmed;
        private static Excel.Application _app; // keeps the WorkbookActivate handler alive until it has run

        /// <summary>
        /// Excel thread, when Excel is idle: the explorer's first reads of a cell (formula, value, number format, row
        /// label) on the active cell, so .NET's one-off set-up of those Excel calls is done before the first explorer.
        /// Reads only; nothing is evaluated. If no workbook is open yet, it runs when the first one is activated.
        /// </summary>
        public static void ExcelSide()
        {
            if (_excelWarmed) return;
            try
            {
                var app = (Excel.Application)ExcelDnaUtil.Application;
                if (!(app.ActiveCell is Excel.Range cell))
                {
                    if (_app == null)
                    {
                        _app = app;
                        _app.WorkbookActivate += OnWorkbookActivate;
                    }
                    return;
                }
                _excelWarmed = true;
                var sw = Stopwatch.StartNew();
                new Explorer.ExplorerEngine().WarmUp(cell);
                Log.Info($"Warm-up: first cell reads in {sw.ElapsedMilliseconds} ms");
            }
            catch (Exception ex) { _excelWarmed = true; Log.Error("Warm-up (Excel)", ex); }
        }

        private static void OnWorkbookActivate(Excel.Workbook wb)
        {
            try { _app.WorkbookActivate -= OnWorkbookActivate; } catch { }
            ExcelAsyncUtil.QueueAsMacro(ExcelSide);
        }

        public static void Start()
        {
            try
            {
                new Thread(Run) { IsBackground = true, Priority = ThreadPriority.BelowNormal, Name = "Chexcel warm-up" }.Start();
            }
            catch (Exception ex) { Log.Error("Warm-up", ex); }
        }

        private static void Run()
        {
            try
            {
                Thread.Sleep(2000); // let Excel finish starting first
                var sw = Stopwatch.StartNew();
                int n = 0;
                foreach (var type in typeof(Warmup).Assembly.GetTypes())
                {
                    if (Array.IndexOf(Namespaces, type.Namespace) < 0 && Array.IndexOf(Types, type) < 0) continue;
                    if (type == typeof(Dependencies.IndexManager)) continue; // holds Excel event handlers
                    n += Prepare(type);
                }
                // The parser's first run also builds its tables.
                Formula.Parser.Parse("=IF(AND(A1>2,OR(B2<5,NOT(C3=3))),SUM('Other Sheet'!A1:A5)*Rate%," +
                                     "IFERROR(VLOOKUP(\"x\",T[Col],2,FALSE),LET(x,{1,2;3,4},-x^2)))");
                Log.Info($"Warm-up: {n} methods compiled in {sw.ElapsedMilliseconds} ms");
            }
            catch (Exception ex) { Log.Error("Warm-up", ex); }
        }

        private static int Prepare(Type type)
        {
            if (type.ContainsGenericParameters || type.IsInterface) return 0;
            int n = 0;
            const BindingFlags all = BindingFlags.DeclaredOnly | BindingFlags.Instance | BindingFlags.Static |
                                     BindingFlags.Public | BindingFlags.NonPublic;
            foreach (var m in type.GetMethods(all))
            {
                if (m.IsAbstract || m.ContainsGenericParameters) continue;
                try { RuntimeHelpers.PrepareMethod(m.MethodHandle); n++; } catch { /* not preparable */ }
            }
            foreach (var c in type.GetConstructors(all))
            {
                if (c.IsStatic) continue;
                try { RuntimeHelpers.PrepareMethod(c.MethodHandle); n++; } catch { }
            }
            return n;
        }
    }
}
