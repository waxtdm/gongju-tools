// 自动更新（按 Muse 工具那套做法改的简化版）：
// 从 GitHub 拉 version.json 比对版本，有新版就弹窗（10 秒无操作自动取消），
// 点更新就下载新 EXE、校验 SHA256、写更新器 bat、退出后替换并重启。
// 本工具是单文件 EXE（NPOI 与 PY 都内嵌），不用像 Muse 工具那样拉源码包本地重编译。
// version.json 在仓库里：https://raw.githubusercontent.com/waxtdm/gongju-tools/main/multi-tool/version.json
using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Cache;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace MultiTool
{
    static class Updater
    {
        public const string UpdateUrl = "https://raw.githubusercontent.com/waxtdm/gongju-tools/main/multi-tool/version.json";
        // GitHub API 取同一文件：raw 的 CDN 缓存 5 分钟且时间戳参数绕不过去（2026-12-15 v20 实测，
        // 推完几分钟内查更新仍报旧版）；API 这条缓存只有 60 秒，作主通道，raw 作兜底。
        public const string UpdateApiUrl = "https://api.github.com/repos/waxtdm/gongju-tools/contents/multi-tool/version.json?ref=main";

        // 版本格式 v<主版本>[-test<序号>]：v11-test（序号缺省算 1）、v11-test2、v11（正式版，高于同主版本的任何 test）
        public static bool IsNewer(string remote, string local)
        {
            int rm, rt, lm, lt;
            if (TryParseVersion(remote, out rm, out rt) && TryParseVersion(local, out lm, out lt))
            {
                if (rm != lm) return rm > lm;
                int rRank = rt < 0 ? 1000000 : rt;
                int lRank = lt < 0 ? 1000000 : lt;
                return rRank > lRank;
            }
            return string.Compare(remote, local, StringComparison.Ordinal) > 0;
        }

        static bool TryParseVersion(string v, out int major, out int test)
        {
            major = 0; test = -1;
            if (v == null) return false;
            v = v.Trim();
            if (v.Length == 0) return false;
            if (v[0] == 'v' || v[0] == 'V') v = v.Substring(1);
            int dash = v.IndexOf('-');
            string head = dash >= 0 ? v.Substring(0, dash) : v;
            string tail = dash >= 0 ? v.Substring(dash + 1) : "";
            if (!int.TryParse(head, out major)) return false;
            if (tail.Length == 0) { test = -1; return true; }
            if (!tail.StartsWith("test", StringComparison.OrdinalIgnoreCase)) return false;
            string num = tail.Substring(4);
            if (num.Length == 0) { test = 1; return true; }
            if (!int.TryParse(num, out test)) return false;
            return true;
        }

        // 拉 version.json：先走 GitHub API（缓存 60 秒），失败再走 raw；
        // 两条都挂 Ticks 时间戳（和 Muse 工具同款，每次检查唯一）；
        // 每条内部先走系统代理，再直连；15 秒超时。
        public static string FetchVersionJson()
        {
            string t = DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture);
            try { return GetString(UpdateApiUrl + "&t=" + t, 15000, "application/vnd.github.raw+json"); }
            catch { return FetchVersionJson(UpdateUrl + "?t=" + t); }
        }

        public static string FetchVersionJson(string url)
        {
            return GetString(url, 15000);
        }

        static string GetString(string url, int timeoutMs) { return GetString(url, timeoutMs, null); }

        static string GetString(string url, int timeoutMs, string accept)
        {
            Exception last = null;
            foreach (IWebProxy proxy in new IWebProxy[] { WebRequest.DefaultWebProxy, new WebProxy() })
            {
                try
                {
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "GET";
                    req.Timeout = timeoutMs;
                    req.ReadWriteTimeout = timeoutMs;
                    req.UserAgent = "MultiTool-Updater";
                    if (accept != null) req.Accept = accept;
                    req.Proxy = proxy;
                    req.CachePolicy = new RequestCachePolicy(RequestCacheLevel.NoCacheNoStore);
                    req.Headers["Cache-Control"] = "no-cache";
                    req.Headers["Pragma"] = "no-cache";
                    req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (StreamReader r = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                        return r.ReadToEnd();
                }
                catch (Exception ex) { last = ex; }
            }
            throw last ?? new Exception("下载失败");
        }

        // 下新版 EXE：先走系统代理，再直连；120 秒超时。
        public static void DownloadUpdate(string url, string path, int timeoutMs)
        {
            Exception last = null;
            foreach (IWebProxy proxy in new IWebProxy[] { WebRequest.DefaultWebProxy, new WebProxy() })
            {
                try
                {
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "GET";
                    req.Timeout = timeoutMs;
                    req.ReadWriteTimeout = timeoutMs;
                    req.UserAgent = "MultiTool-Updater";
                    req.Proxy = proxy;
                    req.AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate;
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (Stream s = resp.GetResponseStream())
                    using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
                        s.CopyTo(fs);
                    return;
                }
                catch (Exception ex) { last = ex; }
            }
            throw last ?? new Exception("下载失败");
        }

        // 不引 Newtonsoft.Json，手写一个最小的 JSON 字符串取值（只取 version/url/sha256/notes）。
        public static string JsonStr(string json, string key)
        {
            if (json == null || key == null) return "";
            Match m = Regex.Match(json, "\"" + Regex.Escape(key) + "\"\\s*:\\s*\"((?:\\\\.|[^\"\\\\])*)\"");
            if (!m.Success) return "";
            return Unescape(m.Groups[1].Value);
        }

        static string Unescape(string s)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == '\\' && i + 1 < s.Length)
                {
                    i++;
                    switch (s[i])
                    {
                        case '"': sb.Append('"'); break;
                        case '\\': sb.Append('\\'); break;
                        case '/': sb.Append('/'); break;
                        case 'n': sb.Append('\n'); break;
                        case 'r': sb.Append('\r'); break;
                        case 't': sb.Append('\t'); break;
                        default: sb.Append(s[i]); break;
                    }
                }
                else sb.Append(s[i]);
            }
            return sb.ToString();
        }

        public static string Sha256File(string path)
        {
            using (SHA256 sha = SHA256.Create())
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                byte[] h = sha.ComputeHash(fs);
                StringBuilder sb = new StringBuilder();
                foreach (byte b in h) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }

        // 每天首次检查的日期门：statePath 里记 yyyy-MM-dd；manual 和 bypass 不受日期门限制，但都会把今天记下来。
        public static bool ShouldCheck(string statePath, bool manual, bool bypassDailyGate)
        {
            string today = DateTime.Now.ToString("yyyy-MM-dd");
            try
            {
                if (!manual && !bypassDailyGate && File.Exists(statePath))
                {
                    string last = File.ReadAllText(statePath).Trim();
                    if (last == today) return false;
                }
            }
            catch { }
            try
            {
                string dir = Path.GetDirectoryName(statePath);
                if (dir.Length > 0) Directory.CreateDirectory(dir);
                File.WriteAllText(statePath, today);
            }
            catch { }
            return true;
        }

        public static string UpdateStatePath()
        {
            return Path.Combine(MainForm.DataDir(), "update.ini");
        }

        // 清掉上次更新残留的临时目录（更新器 bat 自己也会自删，清不掉就留着，下次启动再清）。
        public static void CleanupStaleUpdates()
        {
            try
            {
                string tmp = Path.GetTempPath();
                foreach (string d in Directory.GetDirectories(tmp, "MultiToolUpdate*"))
                {
                    try { Directory.Delete(d, true); } catch { }
                }
            }
            catch { }
        }

        public static string SanitizeFileName(string name)
        {
            StringBuilder sb = new StringBuilder();
            char[] bad = Path.GetInvalidFileNameChars();
            foreach (char c in name)
            {
                if (Array.IndexOf(bad, c) >= 0) sb.Append('_');
                else sb.Append(c);
            }
            return sb.ToString();
        }

        // 更新器脚本（放在临时目录里，启动时传：update.bat "旧EXE名" "新文件" "旧EXE全路径" "工作目录"）
        // 等旧进程退出 -> 把新文件移过去盖掉旧的 -> 启动新 exe -> 自删；移过去失败就不启动（旧进程还在跑着）。
        public static string UpdateBatText()
        {
            return "@echo off\r\n"
                + "setlocal EnableDelayedExpansion\r\n"
                + "set EXE=%~1\r\n"
                + "set NEW=%~2\r\n"
                + "set OLD=%~3\r\n"
                + "set DIR=%~4\r\n"
                + "set N=0\r\n"
                + ":wait\r\n"
                + "tasklist /FI \"IMAGENAME eq %EXE%\" 2>nul | find /I \"%EXE%\" >nul\r\n"
                + "if not errorlevel 1 (\r\n"
                + "  set /a N+=1\r\n"
                + "  if !N! GEQ 30 goto copy\r\n"
                + "  timeout /t 1 /nobreak >nul\r\n"
                + "  goto wait\r\n"
                + ")\r\n"
                + ":copy\r\n"
                + "move /y \"%NEW%\" \"%OLD%\"\r\n"
                + "if errorlevel 1 goto end\r\n"
                + "start \"\" /D \"%DIR%\" \"%OLD%\"\r\n"
                + ":end\r\n"
                + "(goto) 2>nul & del \"%~f0\"\r\n";
        }
    }
}
