using System;
using System.Threading;
using System.Windows.Threading;
using Chexcel.Infrastructure;

namespace Chexcel.UI
{
    /// <summary>
    /// Where Chexcel's WPF windows run.
    ///
    /// Default: Excel's own main thread (like VSTO add-in windows). Excel's message loop dispatches the WPF
    /// Dispatcher's messages, so timers and BeginInvoke work, and there is no cross-thread focus hand-off: a window
    /// on another thread leaves Excel's grid ignoring mouse clicks after it has been active.
    ///
    /// Fallback (Settings.UiOnExcelThread = false): a dedicated STA thread with its own Dispatcher.
    ///
    /// Either way, window code must not touch the Excel object model directly — use ExcelAsyncUtil.QueueAsMacro.
    /// </summary>
    public static class UiThread
    {
        private static Dispatcher _dispatcher;
        private static Thread _thread;

        /// <summary>True when windows share Excel's thread (they can be owned by Excel's window).</summary>
        public static bool OnExcelThread { get; private set; }

        /// <summary>Call from Excel's main thread (AutoOpen).</summary>
        public static void Start()
        {
            if (_dispatcher != null) return;
            DropDownClickFix.Install();
            if (Settings.Current.UiOnExcelThread)
            {
                OnExcelThread = true;
                _dispatcher = Dispatcher.CurrentDispatcher;
                _dispatcher.UnhandledException += OnUnhandled;
                return;
            }

            using (var ready = new ManualResetEventSlim())
            {
                _thread = new Thread(() =>
                {
                    _dispatcher = Dispatcher.CurrentDispatcher;
                    _dispatcher.UnhandledException += OnUnhandled;
                    ready.Set();
                    Dispatcher.Run();
                })
                {
                    Name = "Chexcel UI",
                    IsBackground = true,
                };
                _thread.SetApartmentState(ApartmentState.STA);
                _thread.Start();
                ready.Wait();
            }
        }

        private static void OnUnhandled(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            Log.Error("UI exception", e.Exception);
            e.Handled = true;
        }

        public static void Stop()
        {
            if (!OnExcelThread)
            {
                try { _dispatcher?.InvokeShutdown(); } catch { }
            }
            _thread = null;
            _dispatcher = null;
        }

        /// <summary>Run an action on the UI dispatcher without waiting.</summary>
        public static void Post(Action action)
        {
            if (_dispatcher == null) Start();
            _dispatcher.BeginInvoke(action);
        }
    }
}
