// 取数导出页探针：7 标签页 + EXE 同名文件夹（创建/旧文件迁入/已在文件夹内不套层）+ PY 释放 + 默认脚本路径 + 保存配置落点 + CSV 转 XLSX（不拆分/按列拆分）+ 配置读写 + 日志拉伸 + 直连页（共用 config.ini、不丢第 6 页的键、无 PY/客户端目录字段）。
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using MultiTool;

public class DbExportProbe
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
        Application.EnableVisualStyles();
        string baseDir = AppDomain.CurrentDomain.BaseDirectory;
        string baseName = Path.GetFileNameWithoutExtension(Application.ExecutablePath);
        string pyName = "拉取机构v2_EXE版.py";
        string dirName = Path.GetFileName(baseDir.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        bool alreadyInside = string.Compare(dirName, baseName, StringComparison.OrdinalIgnoreCase) == 0;
        string dataDir = alreadyInside ? baseDir : Path.Combine(baseDir, baseName);
        Console.WriteLine("INFO alreadyInside=" + alreadyInside + " dataDir=" + dataDir);

        // 干净起点（只在普通模式下做；已在文件夹内时 baseDir 就是数据目录，不能删）
        if (!alreadyInside)
        {
            if (Directory.Exists(dataDir)) Directory.Delete(dataDir, true);
            if (File.Exists(Path.Combine(baseDir, "config.ini"))) File.Delete(Path.Combine(baseDir, "config.ini"));
            if (File.Exists(Path.Combine(baseDir, pyName))) File.Delete(Path.Combine(baseDir, pyName));
            // 迁入夹具：EXE 旁边放旧版文件（ClientDir 是明文存的，可直接验读入）
            File.WriteAllText(Path.Combine(baseDir, "config.ini"), "[Database]\nClientDir=C:\\migrated\\client\n");
            File.WriteAllText(Path.Combine(baseDir, pyName), "OLD_PY_MARKER");
        }
        else
        {
            if (File.Exists(Path.Combine(baseDir, "config.ini"))) File.Delete(Path.Combine(baseDir, "config.ini"));
            if (File.Exists(Path.Combine(baseDir, pyName))) File.Delete(Path.Combine(baseDir, pyName));
        }

        MainForm f = new MainForm();
        f.Show();
        Application.DoEvents();
        Check("title v17", f.Text == "多功能工具 v17", "title=" + f.Text);
        TabControl tabs = null;
        foreach (Control c in f.Controls) if (c is TabControl) tabs = (TabControl)c;
        Check("7 tabs", tabs.TabPages.Count == 7, "count=" + tabs.TabPages.Count);
        Check("tab6 text", tabs.TabPages[5].Text == "SQL数据导出 \u25BC", "text=" + tabs.TabPages[5].Text);
        Check("tab7 text", tabs.TabPages[6].Text == "SQL数据导出（直连）", "text=" + tabs.TabPages[6].Text);
        tabs.SelectedIndex = 5;
        Application.DoEvents();

        object page = typeof(MainForm).GetField("dbExportPage", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(f);
        Type t = page.GetType();
        Check("page class", t.Name == "DbExportPage", t.Name);

        // 同名文件夹
        Check("data folder exists", Directory.Exists(dataDir), dataDir);
        if (!alreadyInside)
        {
            Check("config.ini migrated", File.Exists(Path.Combine(dataDir, "config.ini")) && !File.Exists(Path.Combine(baseDir, "config.ini")), "");
            Check("PY migrated not overwritten", File.Exists(Path.Combine(dataDir, pyName)) && !File.Exists(Path.Combine(baseDir, pyName)) && File.ReadAllText(Path.Combine(dataDir, pyName)) == "OLD_PY_MARKER", "");
            TextBox txtClientDir = (TextBox)t.GetField("txtClientDir", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page);
            Check("migrated config loaded", txtClientDir.Text == "C:\\migrated\\client", txtClientDir.Text);
        }
        else
        {
            Check("no nested folder", !Directory.Exists(Path.Combine(baseDir, baseName)), "");
        }
        TextBox txtScript = (TextBox)t.GetField("txtScript", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page);
        Check("txtScript defaults to folder PY", txtScript.Text == Path.Combine(dataDir, pyName), txtScript.Text);
        Check("PY in folder", File.Exists(Path.Combine(dataDir, pyName)), "");

        // 新释放：删掉文件夹里的 PY，再建一个导出页，PY 应按内嵌内容重新释放
        File.Delete(Path.Combine(dataDir, pyName));
        DbExportPage page2 = new DbExportPage();
        page2.BuildExportPage(new TabPage());
        Application.DoEvents();
        string embedded;
        using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("DbExportScript.py"))
        using (StreamReader r = new StreamReader(s)) embedded = r.ReadToEnd();
        Check("PY fresh extract", File.Exists(Path.Combine(dataDir, pyName)) && File.ReadAllText(Path.Combine(dataDir, pyName)) == embedded, "");
        TextBox txtScript2 = (TextBox)t.GetField("txtScript", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page2);
        Check("page2 txtScript folder", txtScript2.Text == Path.Combine(dataDir, pyName), txtScript2.Text);

        // 保存配置落到文件夹里
        TextBox txtUser = (TextBox)t.GetField("txtUser", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page);
        TextBox txtPwd = (TextBox)t.GetField("txtPassword", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page);
        txtUser.Text = "saveuser";
        txtPwd.Text = "pw123";
        MethodInfo save = t.GetMethod("BtnSave_Click", BindingFlags.NonPublic | BindingFlags.Instance);
        save.Invoke(page, new object[] { null, EventArgs.Empty });
        Application.DoEvents();
        MethodInfo readIni = t.GetMethod("ReadIni", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo iniGet = t.GetMethod("IniGet", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo unprotect = t.GetMethod("UnprotectText", BindingFlags.NonPublic | BindingFlags.Instance);
        object ini2 = readIni.Invoke(page, new object[] { Path.Combine(dataDir, "config.ini") });
        string u2 = (string)unprotect.Invoke(page, new object[] { (string)iniGet.Invoke(page, new object[] { ini2, "Database", "User", "" }) });
        Check("save lands in folder", u2 == "saveuser", "u=" + u2);

        // 日志拉伸：窗口拉大后，运行页日志框跟着变大
        TextBox txtLog = (TextBox)t.GetField("txtLog", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(page);
        int w0 = txtLog.Width, h0 = txtLog.Height;
        f.ClientSize = new Size(1100, 950);
        Application.DoEvents();
        Check("run log stretches", txtLog.Width > w0 && txtLog.Height > h0, w0 + "x" + h0 + " -> " + txtLog.Width + "x" + txtLog.Height);
        f.ClientSize = new Size(880, 780);
        Application.DoEvents();

        // CSV 转 XLSX：不拆分
        string csv = "/tmp/csv_split_test.csv";
        string out1 = "/tmp/dbexp_out";
        if (Directory.Exists(out1)) Directory.Delete(out1, true);
        Directory.CreateDirectory(out1);
        MethodInfo runBatch = t.GetMethod("RunBatchConvert", BindingFlags.NonPublic | BindingFlags.Instance);
        List<string> files = new List<string>(); files.Add(csv);
        runBatch.Invoke(page, new object[] { files, out1, false, "" });
        Application.DoEvents();
        string xlsx1 = Path.Combine(out1, "csv_split_test.xlsx");
        Check("convert no-split", File.Exists(xlsx1), File.Exists(xlsx1) ? new FileInfo(xlsx1).Length + " bytes" : "missing");

        // CSV 转 XLSX：按门店拆分
        string out2 = "/tmp/dbexp_out2";
        if (Directory.Exists(out2)) Directory.Delete(out2, true);
        Directory.CreateDirectory(out2);
        runBatch.Invoke(page, new object[] { files, out2, true, "门店" });
        Application.DoEvents();
        string[] outs = Directory.GetFiles(out2, "*.xlsx");
        Check("convert split by 门店", outs.Length == 4, "files=" + outs.Length);

        // 配置 INI 读写（不走 DPAPI）
        string tmpIni = Path.Combine(Path.GetTempPath(), "dbexp_probe.ini");
        if (File.Exists(tmpIni)) File.Delete(tmpIni);
        MethodInfo writeIni = t.GetMethod("WriteIni", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo iniSet = t.GetMethod("IniSet", BindingFlags.NonPublic | BindingFlags.Instance);
        object ini = readIni.Invoke(page, new object[] { tmpIni });
        iniSet.Invoke(page, new object[] { ini, "Database", "User", "plainuser" });
        writeIni.Invoke(page, new object[] { tmpIni, ini });
        object ini3 = readIni.Invoke(page, new object[] { tmpIni });
        string u = (string)iniGet.Invoke(page, new object[] { ini3, "Database", "User", "" });
        Check("ini roundtrip", u == "plainuser", "u=" + u);

        // ---- 第 7 页（直连）：共用同一个 config.ini，保存时不丢第 6 页的键 ----
        tabs.SelectedIndex = 6;
        Application.DoEvents();
        object pageD = typeof(MainForm).GetField("dbExportDirectPage", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(f);
        Type td = pageD.GetType();
        Check("direct page class", td.Name == "DbExportDirectPage", td.Name);
        Check("direct has no txtClientDir", td.GetField("txtClientDir", BindingFlags.NonPublic | BindingFlags.Instance) == null, "");
        Check("direct has no txtScript", td.GetField("txtScript", BindingFlags.NonPublic | BindingFlags.Instance) == null, "");
        TextBox txtUserD = (TextBox)td.GetField("txtUser", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pageD);
        Check("direct shares dsn default", ((TextBox)td.GetField("txtDsn", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pageD)).Text == "172.16.18.13:1521/hydeehx", "");
        // 先在 config.ini 里放好第 6 页的两个键，再调第 7 页保存，确认还在
        string cfgPath = Path.Combine(dataDir, "config.ini");
        MethodInfo readIniD = td.GetMethod("ReadIni", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo iniGetD = td.GetMethod("IniGet", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo iniSetD = td.GetMethod("IniSet", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo writeIniD = td.GetMethod("WriteIni", BindingFlags.NonPublic | BindingFlags.Instance);
        MethodInfo unprotectD = td.GetMethod("UnprotectText", BindingFlags.NonPublic | BindingFlags.Instance);
        object iniPre = readIniD.Invoke(pageD, new object[] { cfgPath });
        iniSetD.Invoke(pageD, new object[] { iniPre, "Database", "ClientDir", "C:\\keep\\client" });
        iniSetD.Invoke(pageD, new object[] { iniPre, "Paths", "LastScript", Path.Combine(dataDir, pyName) });
        writeIniD.Invoke(pageD, new object[] { cfgPath, iniPre });
        TextBox txtPwdD = (TextBox)td.GetField("txtPassword", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pageD);
        TextBox txtDsnD = (TextBox)td.GetField("txtDsn", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pageD);
        txtUserD.Text = "directuser";
        txtPwdD.Text = "pw456";
        txtDsnD.Text = "1.2.3.4:1521/svc";
        MethodInfo saveD = td.GetMethod("BtnSave_Click", BindingFlags.NonPublic | BindingFlags.Instance);
        saveD.Invoke(pageD, new object[] { null, EventArgs.Empty });
        Application.DoEvents();
        object iniD = readIniD.Invoke(pageD, new object[] { cfgPath });
        string cdD = (string)iniGetD.Invoke(pageD, new object[] { iniD, "Database", "ClientDir", "" });
        string lsD = (string)iniGetD.Invoke(pageD, new object[] { iniD, "Paths", "LastScript", "" });
        Check("direct save keeps ClientDir", cdD == "C:\\keep\\client", cdD);
        Check("direct save keeps LastScript", lsD.Length > 0 && lsD.EndsWith(pyName), lsD);
        string uD = (string)unprotectD.Invoke(pageD, new object[] { (string)iniGetD.Invoke(pageD, new object[] { iniD, "Database", "User", "" }) });
        Check("direct save writes user", uD == "directuser", "u=" + uD);
        // 直连页日志框同样跟随窗口拉伸
        TextBox txtLogD = (TextBox)td.GetField("txtLog", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pageD);
        int wD0 = txtLogD.Width, hD0 = txtLogD.Height;
        f.ClientSize = new Size(1100, 950);
        Application.DoEvents();
        Check("direct run log stretches", txtLogD.Width > wD0 && txtLogD.Height > hD0, wD0 + "x" + hD0 + " -> " + txtLogD.Width + "x" + txtLogD.Height);
        f.ClientSize = new Size(880, 780);
        Application.DoEvents();

        // DPAPI 在 Linux 沙箱里不可用是预期（Windows 上可用）；只报结果，不算失败
        try
        {
            MethodInfo protect = t.GetMethod("ProtectText", BindingFlags.NonPublic | BindingFlags.Instance);
            string enc = (string)protect.Invoke(page, new object[] { "test123" });
            string dec = (string)unprotect.Invoke(page, new object[] { enc });
            Console.WriteLine("INFO DPAPI roundtrip: " + (dec == "test123" ? "works" : "mismatch"));
        }
        catch (Exception ex)
        {
            Console.WriteLine("INFO DPAPI unavailable on Linux (expected): " + ex.GetBaseException().Message);
        }

        f.Close();
        Console.WriteLine(fail == 0 ? "DBEXPORT ALL PASS" : "DBEXPORT FAILURES: " + fail);
    }
}
