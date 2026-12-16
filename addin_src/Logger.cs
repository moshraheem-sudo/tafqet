using System;
using System.IO;
using System.Reflection;

namespace TafqeetOffice
{
    public static class Logger
    {
        private static readonly object _lock = new object();
        private static string _logPath;

        static Logger()
        {
            try
            {
                string localApp = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                string dir = Path.Combine(localApp, "TafqeetPro", "Logs");
                if (!Directory.Exists(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                _logPath = Path.Combine(dir, "OfficeAddin_" + DateTime.Now.ToString("yyyyMMdd") + ".log");
            }
            catch
            {
                _logPath = Path.Combine(Path.GetTempPath(), "TafqeetOffice.log");
            }
        }

        public static void Log(string message)
        {
            try
            {
                lock (_lock)
                {
                    File.AppendAllText(_logPath, string.Format("[{0:HH:mm:ss.fff}] {1}\r\n", DateTime.Now, message));
                }
            }
            catch { }
        }

        public static void LogError(string context, Exception ex)
        {
            Log(string.Format("ERROR in {0}: {1}\r\nStack: {2}", context, ex.Message, ex.StackTrace));
        }
    }
}
