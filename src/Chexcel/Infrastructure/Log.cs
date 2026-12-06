using System;
using System.IO;

namespace Chexcel.Infrastructure
{
    /// <summary>Minimal file logger: %LOCALAPPDATA%\Chexcel\chexcel.log (rolled at 1 MB).</summary>
    public static class Log
    {
        private static readonly object Gate = new object();

        public static string Folder { get; } =
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Chexcel");

        private static string FilePath => Path.Combine(Folder, "chexcel.log");

        public static void Info(string message) => Write("INFO ", message);

        public static void Error(string message, Exception ex = null) =>
            Write("ERROR", ex == null ? message : message + Environment.NewLine + ex);

        private static void Write(string level, string message)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(Folder);
                    var fi = new FileInfo(FilePath);
                    if (fi.Exists && fi.Length > 1_000_000)
                    {
                        File.Copy(FilePath, FilePath + ".old", true);
                        File.Delete(FilePath);
                    }
                    File.AppendAllText(FilePath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} {level} {message}{Environment.NewLine}");
                }
            }
            catch
            {
                // Logging must never break Excel.
            }
        }
    }
}
