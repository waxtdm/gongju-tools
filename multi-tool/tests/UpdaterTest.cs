// 自动更新测试：版本号比对 + JSON 取值 + 每日检查门 + 更新器 bat 内容 + 本地 HTTP 拉取 version.json 与文件 + SHA256。
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using MultiTool;

public class UpdaterTest
{
    static int fail = 0;
    static void Check(string name, bool ok, string extra)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (extra.Length > 0 ? " | " + extra : ""));
        if (!ok) fail++;
    }

    [STAThread]
    public static void Main()
    {
        // 版本号比对
        Check("v11-test4 > v11-test3", Updater.IsNewer("v11-test4", "v11-test3"), "");
        Check("v11-test3 !> v11-test4", !Updater.IsNewer("v11-test3", "v11-test4"), "");
        Check("v11-test2 > v11-test", Updater.IsNewer("v11-test2", "v11-test"), "");
        Check("v11 > v11-test9", Updater.IsNewer("v11", "v11-test9"), "");
        Check("v11 > v11-test4", Updater.IsNewer("v11", "v11-test4"), "");
        Check("v11-test9 !> v11", !Updater.IsNewer("v11-test9", "v11"), "");
        Check("v12-test > v11", Updater.IsNewer("v12-test", "v11"), "");
        Check("v10 !> v11-test", !Updater.IsNewer("v10", "v11-test"), "");
        Check("same !> same", !Updater.IsNewer("v11-test4", "v11-test4"), "");
        Check("v10-test2 > v10-test", Updater.IsNewer("v10-test2", "v10-test"), "");
        Check("v21 > v20", Updater.IsNewer("v21", "v20"), "");
        Check("api url is github api contents", Updater.UpdateApiUrl.StartsWith("https://api.github.com/repos/waxtdm/gongju-tools/contents/multi-tool/version.json"), Updater.UpdateApiUrl);
        Check("v10 > v10-test2", Updater.IsNewer("v10", "v10-test2"), "");

        // JSON 取值（含转义与缺失键）
        string json = "{\n  \"version\": \"v11-test5\",\n  \"url\": \"https://example.com/a/b.exe\",\n  \"sha256\": \"abc123\",\n  \"notes\": \"测试说明：含 \\\"引号\\\" 与换行\\n第二行\"\n}";
        Check("json version", Updater.JsonStr(json, "version") == "v11-test5", Updater.JsonStr(json, "version"));
        Check("json url", Updater.JsonStr(json, "url") == "https://example.com/a/b.exe", "");
        Check("json sha256", Updater.JsonStr(json, "sha256") == "abc123", "");
        Check("json notes unescape", Updater.JsonStr(json, "notes") == "测试说明：含 \"引号\" 与换行\n第二行", "");
        Check("json missing key", Updater.JsonStr(json, "nope") == "", "");

        // 每日检查门
        string state = Path.Combine(Path.GetTempPath(), "upd_test_state.ini");
        if (File.Exists(state)) File.Delete(state);
        Check("gate first today", Updater.ShouldCheck(state, false, false), "");
        Check("gate same day blocked", !Updater.ShouldCheck(state, false, false), "");
        Check("gate manual bypasses", Updater.ShouldCheck(state, true, false), "");
        Check("gate timer bypasses", Updater.ShouldCheck(state, false, true), "");
        File.WriteAllText(state, DateTime.Now.AddDays(-1).ToString("yyyy-MM-dd"));
        Check("gate yesterday passes", Updater.ShouldCheck(state, false, false), "");
        Check("state path in DataDir", Updater.UpdateStatePath().EndsWith("update.ini"), Updater.UpdateStatePath());

        // 更新器 bat 内容
        string bat = Updater.UpdateBatText();
        Check("bat waits process", bat.Contains("tasklist") && bat.Contains("IMAGENAME"), "");
        Check("bat moves new over old", bat.Contains("move /y"), "");
        Check("bat starts new", bat.Contains("start \"\" /D"), "");
        Check("bat self deletes", bat.Contains("del \"%~f0\""), "");
        Check("bat no move-fail start", bat.Contains("if errorlevel 1 goto end"), "");
        Check("bat ascii only", Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(bat)) == bat, "");

        // SHA256
        string tmpFile = Path.Combine(Path.GetTempPath(), "upd_test_sha.bin");
        File.WriteAllText(tmpFile, "hello");
        Check("sha256 hello", Updater.Sha256File(tmpFile) == "2cf24dba5fb0a30e26e83b2ac5b9e29e1b161e5c1fa7425e73043362938b9824", "");

        // 文件名清洗：只保证结果里没有本平台的非法字符（Linux 上只有 / 与 \0 非法，: * 在 Windows 上才非法）
        string san = Updater.SanitizeFileName("v11/te:st*5");
        bool sanOk = san.IndexOf('/') < 0 && san.IndexOf('\0') < 0 && san.StartsWith("v11_te");
        Check("sanitize", sanOk, san);

        // 本地 HTTP：拉 version.json 与文件（python http.server 供在 127.0.0.1:18777）
        try
        {
            string vj = Updater.FetchVersionJson("http://127.0.0.1:18777/version.json");
            Check("fetch version.json", Updater.JsonStr(vj, "version") == "v11-test5", vj.Trim());
            string dl = Path.Combine(Path.GetTempPath(), "upd_test_dl.bin");
            if (File.Exists(dl)) File.Delete(dl);
            Updater.DownloadUpdate("http://127.0.0.1:18777/dummy.bin", dl, 15000);
            Check("download file", File.Exists(dl) && new FileInfo(dl).Length == 5, "");
            Check("download bytes", File.ReadAllText(dl) == "DUMMY", "");
        }
        catch (Exception ex)
        {
            Check("local http fetch+download", false, ex.GetBaseException().Message);
        }

        // 防缓存：请求必须带 Cache-Control: no-cache（HttpListener 抓一次请求头验）
        try
        {
            string seen = "";
            using (HttpListener lis = new HttpListener())
            {
                lis.Prefixes.Add("http://127.0.0.1:18778/");
                lis.Start();
                System.Threading.ThreadPool.QueueUserWorkItem(delegate(object o)
                {
                    try
                    {
                        HttpListenerContext ctx = lis.GetContext();
                        seen = ctx.Request.Headers["Cache-Control"] ?? "";
                        byte[] body = Encoding.UTF8.GetBytes("{\"version\":\"v99\"}");
                        ctx.Response.ContentLength64 = body.Length;
                        ctx.Response.OutputStream.Write(body, 0, body.Length);
                        ctx.Response.Close();
                    }
                    catch { }
                });
                string got = Updater.FetchVersionJson("http://127.0.0.1:18778/version.json");
                lis.Stop();
                Check("fetch sends no-cache", seen.IndexOf("no-cache", StringComparison.OrdinalIgnoreCase) >= 0, seen);
                Check("fetch via listener", Updater.JsonStr(got, "version") == "v99", got.Trim());
            }
        }
        catch (Exception ex)
        {
            Check("fetch sends no-cache", false, ex.GetBaseException().Message);
        }

        Console.WriteLine(fail == 0 ? "UPDATER ALL PASS" : "UPDATER FAILURES: " + fail);
    }
}
