using System;
using System.IO;
using System.Text;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public static class AppLogger
    {
        private static readonly object Sync = new object();
        private static string _directory;

        public static void Initialize(string directory)
        {
            _directory = directory;
            if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory);
        }

        public static void Info(string module, string message)
        {
            Write("Info", module, message);
        }

        public static void Error(string module, Exception exception)
        {
            Write("Error", module, exception == null ? "未知错误" : exception.ToString());
        }

        public static void Error(string module, string message)
        {
            Write("Error", module, message);
        }

        public static string CurrentLogFile => string.IsNullOrWhiteSpace(_directory)
            ? string.Empty
            : Path.Combine(_directory, DateTime.Now.ToString("yyyy-MM-dd") + ".log");

        private static void Write(string level, string module, string message)
        {
            if (string.IsNullOrWhiteSpace(_directory)) return;
            try
            {
                lock (Sync)
                {
                    Directory.CreateDirectory(_directory);
                    var line = DateTime.Now.ToString("s") + " [" + level + "] [" + (module ?? "App") + "] " +
                               (message ?? string.Empty) + Environment.NewLine;
                    File.AppendAllText(CurrentLogFile, line, new UTF8Encoding(false));
                }
            }
            catch
            {
            }
        }
    }
}
