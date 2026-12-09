using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Microsoft.Office.Interop.Excel;

namespace Chexcel.Infrastructure
{
    /// <summary>Binds Excel keyboard shortcuts (Application.OnKey) to Chexcel commands.</summary>
    public static class Hotkeys
    {
        private static readonly List<string> Registered = new List<string>();

        public static Application App => (Application)ExcelDnaUtil.Application;

        public static void RegisterAll()
        {
            UnregisterAll();
            foreach (var kv in Settings.Current.Hotkeys)
            {
                if (string.IsNullOrWhiteSpace(kv.Value)) continue;
                try
                {
                    App.OnKey(kv.Value, kv.Key);
                    Registered.Add(kv.Value);
                }
                catch (Exception ex)
                {
                    Log.Error($"OnKey failed for {kv.Key} = {kv.Value}", ex);
                }
            }
            Log.Info($"Registered {Registered.Count} hotkeys");
        }

        public static void UnregisterAll()
        {
            foreach (var key in Registered)
            {
                try { App.OnKey(key); } catch { /* Excel may be closing */ }
            }
            Registered.Clear();
        }

        /// <summary>" (Ctrl+Alt+W)" when the user has given the command a shortcut, else "". For UI text.</summary>
        public static string Hint(string commandId) =>
            Settings.Current.Hotkeys.TryGetValue(commandId, out var k) && !string.IsNullOrEmpty(k) ? " (" + Describe(k) + ")" : "";

        /// <summary>Human-readable form of an OnKey string, e.g. "^%[" → "Ctrl+Alt+[".</summary>
        public static string Describe(string onKey)
        {
            if (string.IsNullOrEmpty(onKey)) return "";
            var parts = new List<string>();
            int i = 0;
            for (; i < onKey.Length; i++)
            {
                char c = onKey[i];
                if (c == '^') parts.Add("Ctrl");
                else if (c == '%') parts.Add("Alt");
                else if (c == '+') parts.Add("Shift");
                else break;
            }
            var key = onKey.Substring(i).Trim('{', '}');
            parts.Add(key.Length == 1 ? key.ToUpperInvariant() : char.ToUpper(key[0]) + key.Substring(1).ToLowerInvariant());
            return string.Join("+", parts);
        }
    }
}
