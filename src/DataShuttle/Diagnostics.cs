using System;
using System.IO;
using System.Text;

namespace DataShuttle
{
    public static class Diagnostics
    {
        private static readonly object Gate = new object();

        public static string LogDirectory
        {
            get
            {
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DataShuttle", "logs");
            }
        }

        public static void Info(string message)
        {
            Write("INFO", message);
        }

        public static void Error(string context, Exception ex)
        {
            Write("ERROR", context + ": " + (ex == null ? "" : ex.ToString()));
        }

        private static void Write(string level, string message)
        {
            try
            {
                lock (Gate)
                {
                    Directory.CreateDirectory(LogDirectory);
                    string file = Path.Combine(LogDirectory, DateTime.Now.ToString("yyyyMMdd") + ".log");
                    string line = DateTime.Now.ToString("HH:mm:ss.fff") + " [" + level + "] " + message + Environment.NewLine;
                    File.AppendAllText(file, line, Encoding.UTF8);
                }
            }
            catch { }
        }
    }
}
