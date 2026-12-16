using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Reflection;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace TafqeetOffice
{
    public class PythonBridgeClient : IDisposable
    {
        private static readonly object _syncLock = new object();
        private static PythonBridgeClient _instance;

        private Process _process;
        private StreamWriter _stdin;
        private StreamReader _stdout;
        private readonly object _ioLock = new object();
        private bool _isReady;

        public static PythonBridgeClient Instance
        {
            get
            {
                lock (_syncLock)
                {
                    if (_instance == null)
                    {
                        _instance = new PythonBridgeClient();
                        _instance.Start();
                    }
                    return _instance;
                }
            }
        }

        public bool IsRunning
        {
            get { return _process != null && !_process.HasExited && _isReady; }
        }

        public void Start()
        {
            lock (_ioLock)
            {
                if (IsRunning) return;

                try
                {
                    string assemblyDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                    string appDir = Directory.GetParent(assemblyDir).FullName;
                    string exePath = Path.Combine(appDir, "TafqeetBridge-v21.exe");
                    string scriptPath = Path.Combine(appDir, "office_bridge.py");
                    if (!File.Exists(exePath) && !File.Exists(scriptPath))
                    {
                        Logger.Log("Tafqeet bridge not found in: " + appDir);
                        return;
                    }

                    ProcessStartInfo psi = new ProcessStartInfo
                    {
                        FileName = File.Exists(exePath) ? exePath : "py.exe",
                        Arguments = File.Exists(exePath) ? "" : string.Format("-3.12 \"{0}\"", scriptPath),
                        WorkingDirectory = appDir,
                        UseShellExecute = false,
                        RedirectStandardInput = true,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        CreateNoWindow = true,
                        StandardOutputEncoding = Encoding.UTF8
                    };

                    _process = Process.Start(psi);
                    if (_process == null)
                    {
                        Logger.Log("Failed to spawn py.exe process.");
                        return;
                    }

                    _stdin = new StreamWriter(_process.StandardInput.BaseStream, new UTF8Encoding(false))
                    {
                        AutoFlush = true
                    };
                    _stdout = new StreamReader(_process.StandardOutput.BaseStream, Encoding.UTF8);

                    // مصافحة البدء بمهلة: إن علق المحرك يُقتَل ويُعاد تشغيله لاحقاً بدل تجميد Excel
                    ManualResetEvent startDone = new ManualResetEvent(false);
                    StartWatchdog(_process, startDone, 10000);
                    string readyLine;
                    try { readyLine = _stdout.ReadLine(); }
                    finally { startDone.Set(); }
                    Logger.Log("Python Bridge connected: " + readyLine);
                    _isReady = readyLine != null && readyLine.Contains("\"ready\"");
                }
                catch (Exception ex)
                {
                    Logger.LogError("PythonBridgeClient.Start", ex);
                    _isReady = false;
                }
            }
        }

        public string Tafqeet(string amount, string currency, string lang, bool addAffix, string grammaticalCase = "nominative")
        {
            return TafqeetDetailed(amount, currency, lang, addAffix, grammaticalCase).Text;
        }

        // النتيجة الأساسية + البدائل الإملائية المحتملة مع احتمالاتها من المحرك
        public TafqeetDetailedResult TafqeetDetailed(string amount, string currency, string lang, bool addAffix, string grammaticalCase = "nominative")
        {
            List<TafqeetVariant> variants;
            string text = TafqeetRaw(amount, currency, lang, addAffix, grammaticalCase, out variants);
            TafqeetDetailedResult r = new TafqeetDetailedResult();
            r.Text = text;
            if (text != null && !text.StartsWith("خطأ"))
                r.Variants = variants;
            return r;
        }

        private string TafqeetRaw(string amount, string currency, string lang, bool addAffix, string grammaticalCase, out List<TafqeetVariant> variants)
        {
            variants = new List<TafqeetVariant>();
            if (!IsRunning)
            {
                Start();
            }

            if (!IsRunning)
            {
                return "خطأ: لم يتم بدء محرك التفقيط المحلي";
            }

            lock (_ioLock)
            {
                // مهلة 8 ثوانٍ لكل طلب: عملية معلقة تُقتل فينقطع ReadLine ويُحرَّر القفل،
                // والطلب التالي يعيد تشغيل الجسر من جديد (لا تجميد دائم للواجهة)
                ManualResetEvent reqDone = new ManualResetEvent(false);
                StartWatchdog(_process, reqDone, 8000);
                try
                {
                    string jsonReq = string.Format(
                        "{{\"action\":\"tafqeet\",\"amount\":\"{0}\",\"currency\":\"{1}\",\"lang\":\"{2}\",\"add_affix\":{3},\"grammatical_case\":\"{4}\"}}",
                        EscapeJson(amount),
                        EscapeJson(currency),
                        EscapeJson(lang),
                        addAffix ? "true" : "false",
                        EscapeJson(grammaticalCase)
                    );

                    _stdin.WriteLine(jsonReq);
                    string respLine = _stdout.ReadLine();
                    if (string.IsNullOrEmpty(respLine))
                    {
                        return "خطأ: استجابة فارغة من المحرك";
                    }

                    // Simple lightweight JSON extraction without external dependencies
                    if (respLine.Contains("\"status\": \"success\"") || respLine.Contains("\"status\":\"success\""))
                    {
                        int resultIdx = respLine.IndexOf("\"result\":");
                        if (resultIdx > 0)
                        {
                            int valStart = respLine.IndexOf('"', resultIdx + 9);
                            if (valStart > 0)
                            {
                                int valEnd = respLine.IndexOf('"', valStart + 1);
                                if (valEnd > 0)
                                {
                                    string main = UnescapeJson(respLine.Substring(valStart + 1, valEnd - valStart - 1));
                                    ParseVariants(respLine, variants);
                                    return main;
                                }
                            }
                        }
                    }
                    else if (respLine.Contains("\"error\":"))
                    {
                        int errIdx = respLine.IndexOf("\"error\":");
                        int valStart = respLine.IndexOf('"', errIdx + 8);
                        if (valStart > 0)
                        {
                            int valEnd = respLine.IndexOf('"', valStart + 1);
                            if (valEnd > 0)
                            {
                                return "خطأ: " + UnescapeJson(respLine.Substring(valStart + 1, valEnd - valStart - 1));
                            }
                        }
                    }

                    return respLine;
                }
                catch (Exception ex)
                {
                    Logger.LogError("PythonBridgeClient.Tafqeet", ex);
                    _isReady = false;
                    return "خطأ: " + ex.Message;
                }
                finally { reqDone.Set(); }
            }
        }

        // استخراج بدائل: [{..."result": "...", "probability": 0.3}...] من سطر الاستجابة
        private static void ParseVariants(string respLine, List<TafqeetVariant> variants)
        {
            try
            {
                int vi = respLine.IndexOf("\"variants\"");
                if (vi < 0) return;
                string tail = respLine.Substring(vi);
                MatchCollection ms = Regex.Matches(tail,
                    "\"result\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\"\\s*,\\s*\"probability\"\\s*:\\s*([0-9]*\\.?[0-9]+)");
                foreach (Match m in ms)
                {
                    TafqeetVariant v = new TafqeetVariant();
                    v.Text = UnescapeJson(m.Groups[1].Value);
                    v.Probability = double.Parse(m.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
                    variants.Add(v);
                }
            }
            catch { }
        }

        // خيط مراقبة: يقتل عملية الجسر إن تأخرت عن المهلة (يقطع ReadLine العالق)
        private static void StartWatchdog(Process proc, ManualResetEvent done, int delayMs)
        {
            Thread t = new Thread(delegate()
            {
                if (done.WaitOne(delayMs)) return;
                try { if (proc != null && !proc.HasExited) proc.Kill(); } catch { }
            });
            t.IsBackground = true;
            t.Start();
        }

        private static string EscapeJson(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "").Replace("\n", " ");
        }

        private static string UnescapeJson(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\\\"", "\"").Replace("\\\\", "\\").Replace("\\n", "\n").Replace("\\r", "");
        }

        public void Dispose()
        {
            lock (_ioLock)
            {
                try
                {
                    if (_stdin != null)
                    {
                        _stdin.WriteLine("{\"action\":\"exit\"}");
                    }
                }
                catch { }

                try
                {
                    if (_process != null && !_process.HasExited)
                    {
                        _process.Kill();
                    }
                }
                catch { }
            }
        }
    }
}
