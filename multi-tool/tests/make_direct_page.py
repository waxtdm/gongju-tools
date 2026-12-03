# -*- coding: utf-8 -*-
"""从 DbExportPage.cs（第 6 页）复刻出 DbExportDirectPage.cs（第 7 页）。
只改取数/测试连接两处（Python -> C# 直连），其余一字不改。
每个替换都断言恰好命中一次，命中不对就报错停住，不出半成品。"""
import io, sys

SRC = "/home/hatch/workspace/multi_tool/src/DbExportPage.cs"
DST = "/home/hatch/workspace/multi_tool/src/DbExportDirectPage.cs"

s = io.open(SRC, encoding="utf-8").read()

def rep(old, new):
    global s
    n = s.count(old)
    assert n == 1, "anchor count %d (want 1): %r" % (n, old[:80])
    s = s.replace(old, new)

def span_replace(start_marker, end_marker, new_text):
    """把从 start_marker 起、到 end_marker（不含）止的整段换成 new_text。"""
    global s
    a = s.find(start_marker)
    b = s.find(end_marker, a)
    assert a >= 0 and b > a, "span not found: %r .. %r" % (start_marker[:40], end_marker[:40])
    s = s[:a] + new_text + s[b:]

# ---- 1. 文件头注释 ----
rep("""// 取数导出页：由取数导出工具 v3（DbExportTool.cs）移植而来，现为多功能工具第 6 个标签页。
// 结构不变：内含 3 个子标签页（取数导出 / CSV转XLSX / SQL 代码）。
// 数据库账号密码加密存在 config.ini（Windows DPAPI，只认本机本账号），config.ini 跟 EXE 走。
// 运行 PY 脚本时，把配置以环境变量传给脚本（脚本须是 EXE版，会读环境变量）。
// PY 脚本以内嵌资源打进 EXE，首次运行时释放到 EXE 同名文件夹里（拉取机构v2_EXE版.py）。""",
"""// 取数导出页（直连版）：第 6 页的复刻，第 7 个标签页。
// 结构与第 6 页完全一致：内含 3 个子标签页（取数导出 / CSV转XLSX / SQL 代码），
// 配置共用同一个 config.ini（账号密码同样 DPAPI 加密）。
// 区别只有取数与测试连接：不用 Python、不用 Oracle 客户端，
// 直接调 DirectOracleExport.cs（ODP.NET Managed Driver 直连 Oracle）。
// CSV转XLSX 与 SQL 代码两页与第 6 页一字不改。""")

# ---- 2. 类名 ----
rep("public class DbExportPage", "public class DbExportDirectPage")

# ---- 3. 不用的 using（Process / Reflection 只在 PY 那套里用） ----
rep("using System.Diagnostics;\n", "")
rep("using System.Reflection;\n", "")

# ---- 4. 字段：txtClientDir / txtScript / runProc 换成直连执行器 ----
rep("""        private TextBox txtClientDir;
""", "")
rep("""        private TextBox txtScript;
""", "")
rep("""        private Process runProc;
        private string configPath;""",
"""        private DirectExporter exporter;
        private Thread runThread;
        private volatile bool running;
        private string configPath;""")

# ---- 5. BuildExportPage -> BuildDirectExportPage，去掉 EnsureScript ----
rep("""        public void BuildExportPage(TabPage page)
        {
            outerPage = page;
            dataDir = MainForm.DataDir();
            configPath = Path.Combine(dataDir, "config.ini");
            EnsureScript();
            BuildUI(page);
            LoadConfig();
        }""",
"""        public void BuildDirectExportPage(TabPage page)
        {
            outerPage = page;
            dataDir = MainForm.DataDir();
            configPath = Path.Combine(dataDir, "config.ini");
            BuildUI(page);
            LoadConfig();
        }""")

# ---- 6. OnMainFormClosing：杀进程 -> 取消直连 ----
rep("""        // 主窗口关闭时调用：正在跑的取数进程一起停掉。
        public void OnMainFormClosing()
        {
            try
            {
                if (runProc != null && !runProc.HasExited) runProc.Kill();
            }
            catch { }
        }""",
"""        // 主窗口关闭时调用：正在跑的直连取数一起停掉。
        public void OnMainFormClosing()
        {
            try
            {
                if (exporter != null) exporter.Cancel();
            }
            catch { }
        }""")

# ---- 7. 删掉 EnsureScript 整个方法 ----
span_replace("        // 内嵌的 PY 脚本首次释放到 EXE 同名文件夹里",
             "        // ================= 界面 =================",
             "")

# ---- 8. 配置组：去掉客户端目录一行，标题改直连，布局上移 ----
rep('grpConfig.Text = "数据库配置（账号密码加密存在 config.ini）";',
    'grpConfig.Text = "数据库配置（直连，不用 Python、不用 Oracle 客户端）";')
rep("""            Label l4 = new Label(); l4.Text = "客户端目录："; l4.Location = new Point(20, 96); l4.AutoSize = true;
            txtClientDir = new TextBox(); txtClientDir.Location = new Point(110, 93); txtClientDir.Size = new Size(420, 22);
            Button btnBrowseClient = new Button(); btnBrowseClient.Text = "浏览…"; btnBrowseClient.Location = new Point(540, 92); btnBrowseClient.Size = new Size(70, 23);
            btnBrowseClient.Click += delegate { BrowseFolder(txtClientDir); };
            grpConfig.Controls.Add(l4); grpConfig.Controls.Add(txtClientDir); grpConfig.Controls.Add(btnBrowseClient);

""", "")
rep("grpConfig.Size = new Size(748, 175);", "grpConfig.Size = new Size(748, 145);")
rep("lblConfigStatus = new Label(); lblConfigStatus.Location = new Point(20, 127);",
    "lblConfigStatus = new Label(); lblConfigStatus.Location = new Point(20, 96);")
rep("""            hint.Text = "密码用 Windows 账号加密（DPAPI），只认本机本账号；换电脑或换账号要重新输一遍密码。";
            hint.Location = new Point(20, 148);""",
"""            hint.Text = "直连 Oracle，不用 Python、不用装 Oracle 客户端；密码用 Windows 账号加密（DPAPI），只认本机本账号；换电脑或换账号要重新输一遍密码。";
            hint.Location = new Point(20, 117);""")
rep("""            grpRun.Location = new Point(12, 197);""",
    """            grpRun.Location = new Point(12, 157);""")

# ---- 9. 运行组：去掉 PY 文件一行，其余行上移 34，组标题改直连 ----
rep('grpRun.Text = "运行取数脚本";', 'grpRun.Text = "运行取数（C# 直连）";')
rep("""            Label s1 = new Label(); s1.Text = "PY 文件："; s1.Location = new Point(20, 28); s1.AutoSize = true;
            txtScript = new TextBox(); txtScript.Location = new Point(90, 25); txtScript.Size = new Size(440, 22);
            Button btnBrowseScript = new Button(); btnBrowseScript.Text = "浏览…"; btnBrowseScript.Location = new Point(540, 24); btnBrowseScript.Size = new Size(70, 23);
            btnBrowseScript.Click += delegate { BrowseFile(txtScript, "Python 脚本|*.py|所有文件|*.*", "选择要执行的 PY 文件"); };
            grpRun.Controls.Add(s1); grpRun.Controls.Add(txtScript); grpRun.Controls.Add(btnBrowseScript);

""", "")
rep('Label s0 = new Label(); s0.Text = "SQL 来源："; s0.Location = new Point(20, 62);',
    'Label s0 = new Label(); s0.Text = "SQL 来源："; s0.Location = new Point(20, 28);')
rep('rbSqlFile.Text = "SQL 文件"; rbSqlFile.Location = new Point(90, 60);',
    'rbSqlFile.Text = "SQL 文件"; rbSqlFile.Location = new Point(90, 26);')
rep('rbSqlCode.Text = "粘贴的 SQL 代码"; rbSqlCode.Location = new Point(190, 60);',
    'rbSqlCode.Text = "粘贴的 SQL 代码"; rbSqlCode.Location = new Point(190, 26);')
rep('Label s2 = new Label(); s2.Text = "SQL 文件："; s2.Location = new Point(20, 88);',
    'Label s2 = new Label(); s2.Text = "SQL 文件："; s2.Location = new Point(20, 54);')
rep('txtSql = new TextBox(); txtSql.Location = new Point(90, 85);',
    'txtSql = new TextBox(); txtSql.Location = new Point(90, 51);')
rep('btnBrowseSql.Text = "浏览…"; btnBrowseSql.Location = new Point(540, 84);',
    'btnBrowseSql.Text = "浏览…"; btnBrowseSql.Location = new Point(540, 50);')
rep('sqlHint.Text = "选「SQL 文件」时用这里选的文件；不填就用脚本同目录的 sale_dd.sql。选「粘贴的 SQL 代码」时用「SQL 代码」页里粘贴的代码。";\n            sqlHint.Location = new Point(90, 108);',
    'sqlHint.Text = "选「SQL 文件」时用这里选的文件；不填就用工具目录的 sale_dd.sql，没有就用内置 SQL。选「粘贴的 SQL 代码」时用「SQL 代码」页里粘贴的代码。";\n            sqlHint.Location = new Point(90, 74);')
rep('Label s3 = new Label(); s3.Text = "输出文件夹："; s3.Location = new Point(20, 134);',
    'Label s3 = new Label(); s3.Text = "输出文件夹："; s3.Location = new Point(20, 100);')
rep('txtOutDir = new TextBox(); txtOutDir.Location = new Point(110, 131);',
    'txtOutDir = new TextBox(); txtOutDir.Location = new Point(110, 97);')
rep('btnBrowseOut.Text = "浏览…"; btnBrowseOut.Location = new Point(540, 130);',
    'btnBrowseOut.Text = "浏览…"; btnBrowseOut.Location = new Point(540, 96);')
rep('Label s4 = new Label(); s4.Text = "导出文件名："; s4.Location = new Point(20, 168);',
    'Label s4 = new Label(); s4.Text = "导出文件名："; s4.Location = new Point(20, 134);')
rep('txtOutFile = new TextBox(); txtOutFile.Location = new Point(110, 165);',
    'txtOutFile = new TextBox(); txtOutFile.Location = new Point(110, 131);')
rep('nameHint.Location = new Point(540, 168);', 'nameHint.Location = new Point(540, 134);')
rep('btnRun.Text = "开始取数"; btnRun.Location = new Point(110, 196);',
    'btnRun.Text = "开始取数"; btnRun.Location = new Point(110, 162);')
rep('btnStop.Text = "停止"; btnStop.Location = new Point(220, 196);',
    'btnStop.Text = "停止"; btnStop.Location = new Point(220, 162);')
rep("grpRun.Size = new Size(748, 236);", "grpRun.Size = new Size(748, 202);")
rep('Label ll = new Label(); ll.Text = "运行日志"; ll.Location = new Point(12, 443);',
    'Label ll = new Label(); ll.Text = "运行日志"; ll.Location = new Point(12, 369);')
rep("""            txtLog.Location = new Point(12, 461);""",
    """            txtLog.Location = new Point(12, 387);""")

# ---- 10. LoadConfig：去掉客户端目录与 PY 脚本的默认值与读取 ----
rep('            txtClientDir.Text = @"D:\\instantclient_64\\instantclient_19_33";\n', "")
rep("""            // 脚本默认用 EXE 同名文件夹里的 EXE版脚本
            string defScript = Path.Combine(dataDir, "拉取机构v2_EXE版.py");
            if (File.Exists(defScript)) txtScript.Text = defScript;

""", "")
rep("""            string cd = IniGet(ini, "Database", "ClientDir", "");
            if (cd.Length > 0) txtClientDir.Text = cd;
""", "")
rep("""            string ls = IniGet(ini, "Paths", "LastScript", "");
            if (ls.Length > 0) txtScript.Text = ls;
""", "")

# ---- 11. BtnSave_Click：不写 ClientDir / LastScript（原值留在 ini 里不动） ----
rep('                IniSet(ini, "Database", "ClientDir", txtClientDir.Text.Trim());\n', "")
rep('                IniSet(ini, "Paths", "LastScript", txtScript.Text.Trim());\n', "")

# ---- 12. BtnRun_Click：整段换成直连版 ----
NEW_RUN = """        private void BtnRun_Click(object sender, EventArgs e)
        {
            if (running)
            {
                MessageBox.Show("正在运行中，请先点“停止”。");
                return;
            }
            string outDir = txtOutDir.Text.Trim();
            if (outDir.Length == 0) outDir = @"D:\\data_out";
            string outFile = ExpandFileName(txtOutFile.Text.Trim());
            if (outFile.Length == 0) outFile = "导出_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv";
            if (!outFile.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)) outFile += ".csv";
            string outPath = Path.Combine(outDir, outFile);
            try { Directory.CreateDirectory(outDir); }
            catch (Exception ex) { MessageBox.Show("创建输出目录失败：" + ex.Message); return; }

            // SQL 来源：文件 或 粘贴的代码（二选一），读法与第 6 页的 PY 脚本一致。
            string sql;
            try
            {
                if (rbSqlCode.Checked)
                {
                    sql = DirectOracleExport.CleanSql(txtSqlCode.Text);
                    AppendLog("SQL 来源：粘贴的代码。");
                }
                else
                {
                    string sqlFile = txtSql.Text.Trim();
                    if (sqlFile.Length == 0) sqlFile = Path.Combine(dataDir, "sale_dd.sql");
                    sql = DirectOracleExport.LoadSql(sqlFile);
                    AppendLog("SQL 来源：文件 " + sqlFile + "。");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                return;
            }

            string connStr = DirectOracleExport.BuildConnectionString(txtUser.Text.Trim(), txtPassword.Text, txtDsn.Text.Trim(), 30);
            AppendLog("开始取数（直连）……");
            AppendLog("输出文件：" + outPath);
            btnRun.Enabled = false;
            btnStop.Enabled = true;
            running = true;
            DirectExporter exp = new DirectExporter(connStr, sql, outPath, delegate(string s) { AppendLog(s); });
            exporter = exp;
            runThread = new Thread(delegate() {
                try
                {
                    exp.Run();
                    if (File.Exists(outPath))
                    {
                        FileInfo fi = new FileInfo(outPath);
                        AppendLog("文件已生成：" + outPath + "（" + fi.Length + " 字节）。");
                    }
                }
                catch (OperationCanceledException)
                {
                    AppendLog("已停止。");
                }
                catch (Exception ex)
                {
                    AppendLog("失败：" + ex.Message);
                }
                finally
                {
                    running = false;
                    exporter = null;
                    try { outerPage.BeginInvoke((MethodInvoker)delegate { btnRun.Enabled = true; btnStop.Enabled = false; }); } catch { }
                }
            });
            runThread.IsBackground = true;
            runThread.Start();
        }

"""
span_replace("        private void BtnRun_Click(object sender, EventArgs e)",
             "        private void BtnStop_Click(object sender, EventArgs e)",
             NEW_RUN)

# ---- 13. BtnStop_Click：杀进程 -> 取消直连 ----
rep("""        private void BtnStop_Click(object sender, EventArgs e)
        {
            try
            {
                if (runProc != null && !runProc.HasExited)
                {
                    runProc.Kill();
                    AppendLog("已停止。");
                }
            }
            catch (Exception ex) { AppendLog("停止失败：" + ex.Message); }
        }""",
"""        private void BtnStop_Click(object sender, EventArgs e)
        {
            if (!running) return;
            try
            {
                if (exporter != null) exporter.Cancel();
            }
            catch (Exception ex) { AppendLog("停止失败：" + ex.Message); }
        }""")

# ---- 14. 删掉 StartPython 整个方法 ----
span_replace("        // 通用：起一个 python 进程跑指定脚本",
             "        private void BtnTest_Click(object sender, EventArgs e)",
             "")

# ---- 15. BtnTest_Click：整段换成直连版 ----
NEW_TEST = """        private void BtnTest_Click(object sender, EventArgs e)
        {
            string connStr = DirectOracleExport.BuildConnectionString(txtUser.Text.Trim(), txtPassword.Text, txtDsn.Text.Trim(), 15);
            AppendLog("测试连接……");
            btnRun.Enabled = false;
            Thread th = new Thread(delegate() {
                try
                {
                    DirectOracleExport.TestConnection(connStr, delegate(string s) { AppendLog(s); });
                    AppendLog("测试连接：成功。");
                }
                catch (Exception ex)
                {
                    AppendLog("测试连接：失败：" + ex.Message);
                }
                finally
                {
                    try { outerPage.BeginInvoke((MethodInvoker)delegate { btnRun.Enabled = true; }); } catch { }
                }
            });
            th.IsBackground = true;
            th.Start();
        }

"""
span_replace("        private void BtnTest_Click(object sender, EventArgs e)",
             "        // ================= CSV 转 XLSX =================",
             NEW_TEST)

# ---- 校验：不该留下的东西一个都不能剩 ----
for bad in ["runProc", "StartPython", "txtClientDir", "txtScript", "EnsureScript",
            "EXE_DB_", "EXE_ORACLE", "EXE_SQL", "拉取机构v2_EXE版.py", "LastScript", "ClientDir"]:
    assert bad not in s, "leftover: " + bad
for good in ["DbExportDirectPage", "BuildDirectExportPage", "DirectExporter", "DirectOracleExport",
             "BuildConvertPage", "BuildSqlCodePage", "ConvertCsvToXlsx", "SplitCsvByColumn"]:
    assert good in s, "missing: " + good
assert "class DbExportPage" not in s, "old class name remains"

io.open(DST, "w", encoding="utf-8", newline="").write(s)
print("OK: wrote", DST, len(s), "chars")
