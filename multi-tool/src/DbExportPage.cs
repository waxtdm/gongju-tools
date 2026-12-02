// 取数导出页：由取数导出工具 v3（DbExportTool.cs）移植而来，现为多功能工具第 6 个标签页。
// 结构不变：内含 3 个子标签页（取数导出 / CSV转XLSX / SQL 代码）。
// 数据库账号密码加密存在 config.ini（Windows DPAPI，只认本机本账号），config.ini 跟 EXE 走。
// 运行 PY 脚本时，把配置以环境变量传给脚本（脚本须是 EXE版，会读环境变量）。
// PY 脚本以内嵌资源打进 EXE，首次运行时释放到 EXE 同名文件夹里（拉取机构v2_EXE版.py）。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace MultiTool
{
    public class DbExportPage
    {
        // Excel 单表上限：1048576 行（含表头），所以每表最多 1048575 行数据。
        private const int MAX_DATA_ROWS_PER_SHEET = 1048575;
        private const int MAX_ROWS_PER_SHEET = 1048576;

        // ---------- 取数页控件 ----------
        private TextBox txtUser;
        private TextBox txtPassword;
        private TextBox txtDsn;
        private TextBox txtClientDir;
        private Label lblConfigStatus;
        private TextBox txtScript;
        private TextBox txtSql;
        private Button btnBrowseSql;
        private RadioButton rbSqlFile;
        private RadioButton rbSqlCode;
        private TextBox txtOutDir;
        private TextBox txtOutFile;
        private Button btnRun;
        private Button btnStop;
        private TextBox txtLog;
        // ---------- SQL 代码页控件 ----------
        private TextBox txtSqlCode;
        // ---------- 转换页控件 ----------
        private ListBox lstCsv;
        private TextBox txtOutFolder;
        private CheckBox chkSplit;
        private ComboBox cbSplitCol;
        private Button btnConvert;
        private Label lblConvertStatus;
        private TextBox txtConvertLog;

        private Process runProc;
        private string configPath;
        private string dataDir;

        private TabPage outerPage;

        public void BuildExportPage(TabPage page)
        {
            outerPage = page;
            dataDir = MainForm.DataDir();
            configPath = Path.Combine(dataDir, "config.ini");
            EnsureScript();
            BuildUI(page);
            LoadConfig();
        }

        // 主窗口关闭时调用：正在跑的取数进程一起停掉。
        public void OnMainFormClosing()
        {
            try
            {
                if (runProc != null && !runProc.HasExited) runProc.Kill();
            }
            catch { }
        }

        // 内嵌的 PY 脚本首次释放到 EXE 同名文件夹里（不存在时才写，不覆盖用户自己的脚本）。
        private void EnsureScript()
        {
            try
            {
                string target = Path.Combine(dataDir, "拉取机构v2_EXE版.py");
                if (!File.Exists(target))
                {
                    using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream("DbExportScript.py"))
                    {
                        if (s != null)
                        {
                            using (FileStream fs = new FileStream(target, FileMode.Create, FileAccess.Write))
                            {
                                s.CopyTo(fs);
                            }
                        }
                    }
                }
            }
            catch { }
        }

        // ================= 界面 =================
        private void BuildUI(TabPage page)
        {
            TabControl tabs = new TabControl();
            tabs.Dock = DockStyle.Fill;
            page.Controls.Add(tabs);

            TabPage pgRun = new TabPage("取数导出");
            TabPage pgConv = new TabPage("CSV转XLSX");
            TabPage pgSql = new TabPage("SQL 代码");
            tabs.TabPages.Add(pgRun);
            tabs.TabPages.Add(pgConv);
            tabs.TabPages.Add(pgSql);
            BuildRunPage(pgRun);
            BuildConvertPage(pgConv);
            BuildSqlCodePage(pgSql);
        }

        private void BuildRunPage(TabPage pg)
        {
            // ---- 数据库配置 ----
            GroupBox grpConfig = new GroupBox();
            grpConfig.Text = "数据库配置（账号密码加密存在 config.ini）";
            grpConfig.Location = new Point(12, 12);
            grpConfig.Size = new Size(748, 175);
            pg.Controls.Add(grpConfig);

            Label l1 = new Label(); l1.Text = "用户名："; l1.Location = new Point(20, 28); l1.AutoSize = true;
            txtUser = new TextBox(); txtUser.Location = new Point(90, 25); txtUser.Size = new Size(170, 22);
            Label l2 = new Label(); l2.Text = "密码："; l2.Location = new Point(290, 28); l2.AutoSize = true;
            txtPassword = new TextBox(); txtPassword.Location = new Point(340, 25); txtPassword.Size = new Size(170, 22);
            txtPassword.PasswordChar = '*';
            Button btnSave = new Button(); btnSave.Text = "保存配置"; btnSave.Location = new Point(540, 24); btnSave.Size = new Size(90, 26);
            btnSave.Click += BtnSave_Click;
            Button btnTest = new Button(); btnTest.Text = "测试连接"; btnTest.Location = new Point(640, 24); btnTest.Size = new Size(90, 26);
            btnTest.Click += BtnTest_Click;
            grpConfig.Controls.Add(l1); grpConfig.Controls.Add(txtUser);
            grpConfig.Controls.Add(l2); grpConfig.Controls.Add(txtPassword);
            grpConfig.Controls.Add(btnSave); grpConfig.Controls.Add(btnTest);

            Label l3 = new Label(); l3.Text = "连接串："; l3.Location = new Point(20, 62); l3.AutoSize = true;
            txtDsn = new TextBox(); txtDsn.Location = new Point(90, 59); txtDsn.Size = new Size(440, 22);
            grpConfig.Controls.Add(l3); grpConfig.Controls.Add(txtDsn);

            Label l4 = new Label(); l4.Text = "客户端目录："; l4.Location = new Point(20, 96); l4.AutoSize = true;
            txtClientDir = new TextBox(); txtClientDir.Location = new Point(110, 93); txtClientDir.Size = new Size(420, 22);
            Button btnBrowseClient = new Button(); btnBrowseClient.Text = "浏览…"; btnBrowseClient.Location = new Point(540, 92); btnBrowseClient.Size = new Size(70, 23);
            btnBrowseClient.Click += delegate { BrowseFolder(txtClientDir); };
            grpConfig.Controls.Add(l4); grpConfig.Controls.Add(txtClientDir); grpConfig.Controls.Add(btnBrowseClient);

            lblConfigStatus = new Label(); lblConfigStatus.Location = new Point(20, 127); lblConfigStatus.Size = new Size(700, 16);
            lblConfigStatus.Text = "";
            grpConfig.Controls.Add(lblConfigStatus);
            Label hint = new Label();
            hint.Text = "密码用 Windows 账号加密（DPAPI），只认本机本账号；换电脑或换账号要重新输一遍密码。";
            hint.Location = new Point(20, 148); hint.Size = new Size(700, 16);
            hint.ForeColor = Color.Gray;
            grpConfig.Controls.Add(hint);

            // ---- 运行脚本 ----
            GroupBox grpRun = new GroupBox();
            grpRun.Text = "运行取数脚本";
            grpRun.Location = new Point(12, 197);
            grpRun.Size = new Size(748, 236);
            pg.Controls.Add(grpRun);

            Label s1 = new Label(); s1.Text = "PY 文件："; s1.Location = new Point(20, 28); s1.AutoSize = true;
            txtScript = new TextBox(); txtScript.Location = new Point(90, 25); txtScript.Size = new Size(440, 22);
            Button btnBrowseScript = new Button(); btnBrowseScript.Text = "浏览…"; btnBrowseScript.Location = new Point(540, 24); btnBrowseScript.Size = new Size(70, 23);
            btnBrowseScript.Click += delegate { BrowseFile(txtScript, "Python 脚本|*.py|所有文件|*.*", "选择要执行的 PY 文件"); };
            grpRun.Controls.Add(s1); grpRun.Controls.Add(txtScript); grpRun.Controls.Add(btnBrowseScript);

            // ---- SQL 来源：文件 / 粘贴的代码（二选一）----
            Label s0 = new Label(); s0.Text = "SQL 来源："; s0.Location = new Point(20, 62); s0.AutoSize = true;
            rbSqlFile = new RadioButton(); rbSqlFile.Text = "SQL 文件"; rbSqlFile.Location = new Point(90, 60); rbSqlFile.Size = new Size(90, 20);
            rbSqlFile.Checked = true;
            rbSqlCode = new RadioButton(); rbSqlCode.Text = "粘贴的 SQL 代码"; rbSqlCode.Location = new Point(190, 60); rbSqlCode.Size = new Size(130, 20);
            rbSqlFile.CheckedChanged += SqlSource_Changed;
            rbSqlCode.CheckedChanged += SqlSource_Changed;
            grpRun.Controls.Add(s0); grpRun.Controls.Add(rbSqlFile); grpRun.Controls.Add(rbSqlCode);

            Label s2 = new Label(); s2.Text = "SQL 文件："; s2.Location = new Point(20, 88); s2.AutoSize = true;
            txtSql = new TextBox(); txtSql.Location = new Point(90, 85); txtSql.Size = new Size(440, 22);
            btnBrowseSql = new Button(); btnBrowseSql.Text = "浏览…"; btnBrowseSql.Location = new Point(540, 84); btnBrowseSql.Size = new Size(70, 23);
            btnBrowseSql.Click += delegate { BrowseFile(txtSql, "SQL 文件|*.sql|所有文件|*.*", "选择 SQL 文件（可空）"); };
            grpRun.Controls.Add(s2); grpRun.Controls.Add(txtSql); grpRun.Controls.Add(btnBrowseSql);
            Label sqlHint = new Label();
            sqlHint.Text = "选「SQL 文件」时用这里选的文件；不填就用脚本同目录的 sale_dd.sql。选「粘贴的 SQL 代码」时用「SQL 代码」页里粘贴的代码。";
            sqlHint.Location = new Point(90, 108); sqlHint.Size = new Size(640, 16); sqlHint.ForeColor = Color.Gray;
            grpRun.Controls.Add(sqlHint);

            Label s3 = new Label(); s3.Text = "输出文件夹："; s3.Location = new Point(20, 134); s3.AutoSize = true;
            txtOutDir = new TextBox(); txtOutDir.Location = new Point(110, 131); txtOutDir.Size = new Size(420, 22);
            Button btnBrowseOut = new Button(); btnBrowseOut.Text = "浏览…"; btnBrowseOut.Location = new Point(540, 130); btnBrowseOut.Size = new Size(70, 23);
            btnBrowseOut.Click += delegate { BrowseFolder(txtOutDir); };
            grpRun.Controls.Add(s3); grpRun.Controls.Add(txtOutDir); grpRun.Controls.Add(btnBrowseOut);

            Label s4 = new Label(); s4.Text = "导出文件名："; s4.Location = new Point(20, 168); s4.AutoSize = true;
            txtOutFile = new TextBox(); txtOutFile.Location = new Point(110, 165); txtOutFile.Size = new Size(420, 22);
            Label nameHint = new Label();
            nameHint.Text = "支持 {date} 年月日、{time} 时分秒；不填自动生成。";
            nameHint.Location = new Point(540, 168); nameHint.Size = new Size(200, 16); nameHint.ForeColor = Color.Gray;
            grpRun.Controls.Add(s4); grpRun.Controls.Add(txtOutFile); grpRun.Controls.Add(nameHint);

            btnRun = new Button(); btnRun.Text = "开始取数"; btnRun.Location = new Point(110, 196); btnRun.Size = new Size(100, 28);
            btnRun.Click += BtnRun_Click;
            btnStop = new Button(); btnStop.Text = "停止"; btnStop.Location = new Point(220, 196); btnStop.Size = new Size(80, 28);
            btnStop.Enabled = false;
            btnStop.Click += BtnStop_Click;
            grpRun.Controls.Add(btnRun); grpRun.Controls.Add(btnStop);

            // ---- 日志 ----
            Label ll = new Label(); ll.Text = "运行日志"; ll.Location = new Point(12, 443); ll.AutoSize = true;
            pg.Controls.Add(ll);
            txtLog = new TextBox();
            txtLog.Location = new Point(12, 461);
            txtLog.Size = new Size(748, 119);
            txtLog.Multiline = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            txtLog.ReadOnly = true;
            txtLog.Font = new Font("Consolas", 9);
            pg.Controls.Add(txtLog);
            pg.Resize += delegate(object s, EventArgs e) { txtLog.Width = pg.ClientSize.Width - 24; txtLog.Height = pg.ClientSize.Height - txtLog.Top - 8; };
        }

        // SQL 来源切换：选“粘贴的 SQL 代码”时，SQL 文件框变灰（不用它）。
        private void SqlSource_Changed(object sender, EventArgs e)
        {
            bool useFile = rbSqlFile.Checked;
            txtSql.Enabled = useFile;
            btnBrowseSql.Enabled = useFile;
        }

        // ---- SQL 代码页：直接粘贴 SQL，不用先存成文件 ----
        private void BuildSqlCodePage(TabPage pg)
        {
            Label t = new Label();
            t.Text = "在下面直接粘贴 SQL 代码（支持多行）：";
            t.Location = new Point(12, 12);
            t.AutoSize = true;
            pg.Controls.Add(t);

            txtSqlCode = new TextBox();
            txtSqlCode.Location = new Point(12, 32);
            txtSqlCode.Size = new Size(748, 480);
            txtSqlCode.Multiline = true;
            txtSqlCode.ScrollBars = ScrollBars.Both;
            txtSqlCode.WordWrap = false;
            txtSqlCode.AcceptsTab = true;
            txtSqlCode.Font = new Font("Consolas", 10);
            pg.Controls.Add(txtSqlCode);
            pg.Resize += delegate(object s, EventArgs e) { txtSqlCode.Width = pg.ClientSize.Width - 24; txtSqlCode.Height = pg.ClientSize.Height - txtSqlCode.Top - 8; };

            Button btnClearSql = new Button();
            btnClearSql.Text = "清空";
            btnClearSql.Location = new Point(12, 522);
            btnClearSql.Size = new Size(90, 28);
            btnClearSql.Click += delegate { txtSqlCode.Clear(); };
            pg.Controls.Add(btnClearSql);

            Label note = new Label();
            note.Text = "在「取数导出」页把 SQL 来源选成「粘贴的 SQL 代码」再点开始取数。代码只在本次运行有效，关闭程序后不保存。";
            note.Location = new Point(112, 529);
            note.Size = new Size(648, 16);
            note.ForeColor = Color.Gray;
            pg.Controls.Add(note);
        }

        private void BuildConvertPage(TabPage pg)
        {
            // ---- 待转换的 CSV 文件（可批量多选）----
            GroupBox grp = new GroupBox();
            grp.Text = "待转换的 CSV 文件（可一次选多个）";
            grp.Location = new Point(12, 12);
            grp.Size = new Size(748, 165);
            pg.Controls.Add(grp);

            lstCsv = new ListBox();
            lstCsv.Location = new Point(20, 25);
            lstCsv.Size = new Size(520, 95);
            lstCsv.SelectionMode = SelectionMode.MultiExtended;
            grp.Controls.Add(lstCsv);
            Button btnAddCsv = new Button(); btnAddCsv.Text = "添加文件…"; btnAddCsv.Location = new Point(550, 25); btnAddCsv.Size = new Size(100, 26);
            btnAddCsv.Click += BtnAddCsv_Click;
            Button btnRemoveCsv = new Button(); btnRemoveCsv.Text = "移除选中"; btnRemoveCsv.Location = new Point(550, 57); btnRemoveCsv.Size = new Size(100, 26);
            btnRemoveCsv.Click += delegate {
                ListBox.SelectedObjectCollection sel = lstCsv.SelectedItems;
                List<object> remove = new List<object>();
                foreach (object o in sel) remove.Add(o);
                foreach (object o in remove) lstCsv.Items.Remove(o);
            };
            Button btnClearCsv = new Button(); btnClearCsv.Text = "清空列表"; btnClearCsv.Location = new Point(550, 89); btnClearCsv.Size = new Size(100, 26);
            btnClearCsv.Click += delegate { lstCsv.Items.Clear(); cbSplitCol.Items.Clear(); cbSplitCol.Text = ""; };
            grp.Controls.Add(btnAddCsv); grp.Controls.Add(btnRemoveCsv); grp.Controls.Add(btnClearCsv);

            Label o1 = new Label(); o1.Text = "输出文件夹（可空，默认跟 CSV 同目录）："; o1.Location = new Point(20, 132); o1.AutoSize = true;
            txtOutFolder = new TextBox(); txtOutFolder.Location = new Point(250, 129); txtOutFolder.Size = new Size(290, 22);
            Button btnBrowseOutFolder = new Button(); btnBrowseOutFolder.Text = "浏览…"; btnBrowseOutFolder.Location = new Point(550, 128); btnBrowseOutFolder.Size = new Size(70, 23);
            btnBrowseOutFolder.Click += delegate { BrowseFolder(txtOutFolder); };
            grp.Controls.Add(o1); grp.Controls.Add(txtOutFolder); grp.Controls.Add(btnBrowseOutFolder);

            // ---- 按列拆分 ----
            GroupBox grpSplit = new GroupBox();
            grpSplit.Text = "按列拆分（可选）";
            grpSplit.Location = new Point(12, 187);
            grpSplit.Size = new Size(748, 105);
            pg.Controls.Add(grpSplit);

            chkSplit = new CheckBox();
            chkSplit.Text = "按列拆分成多个文件";
            chkSplit.Location = new Point(20, 25);
            chkSplit.Size = new Size(170, 20);
            chkSplit.CheckedChanged += delegate { cbSplitCol.Enabled = chkSplit.Checked; };
            grpSplit.Controls.Add(chkSplit);
            Label s1 = new Label(); s1.Text = "拆分列："; s1.Location = new Point(200, 27); s1.AutoSize = true;
            cbSplitCol = new ComboBox();
            cbSplitCol.Location = new Point(260, 24);
            cbSplitCol.Size = new Size(200, 22);
            cbSplitCol.DropDownStyle = ComboBoxStyle.DropDown;
            cbSplitCol.Enabled = false;
            grpSplit.Controls.Add(s1); grpSplit.Controls.Add(cbSplitCol);
            Button btnReadHeader = new Button(); btnReadHeader.Text = "读取表头"; btnReadHeader.Location = new Point(470, 23); btnReadHeader.Size = new Size(90, 23);
            btnReadHeader.Click += BtnReadHeader_Click;
            grpSplit.Controls.Add(btnReadHeader);
            Label splitNote = new Label();
            splitNote.Text = "按列拆分时，每个取值单独生成一个 XLSX（文件名为 原文件名_取值.xlsx）；取值为空的归入“空值”。"
                + "先在 CSV 里按门店列拆好，就不用对 sheet1、sheet2 各操作一次。";
            splitNote.Location = new Point(20, 55); splitNote.Size = new Size(700, 32);
            splitNote.ForeColor = Color.Gray;
            grpSplit.Controls.Add(splitNote);

            btnConvert = new Button(); btnConvert.Text = "开始转换"; btnConvert.Location = new Point(12, 302); btnConvert.Size = new Size(110, 28);
            btnConvert.Click += BtnConvert_Click;
            lblConvertStatus = new Label(); lblConvertStatus.Location = new Point(132, 309); lblConvertStatus.Size = new Size(600, 16);
            pg.Controls.Add(btnConvert); pg.Controls.Add(lblConvertStatus);

            Label note = new Label();
            note.Text = "说明：超过 15 位的纯数字、带前导零的编号、字母 E 形式的编号，一律按文本写入（身份证号不丢精度）；"
                + "单表超过 " + MAX_DATA_ROWS_PER_SHEET + " 行数据自动分表（数据1、数据2……）。";
            note.Location = new Point(12, 336); note.Size = new Size(748, 16);
            note.ForeColor = Color.Gray;
            pg.Controls.Add(note);

            Label ll = new Label(); ll.Text = "转换日志"; ll.Location = new Point(12, 358); ll.AutoSize = true;
            pg.Controls.Add(ll);
            txtConvertLog = new TextBox();
            txtConvertLog.Location = new Point(12, 376);
            txtConvertLog.Size = new Size(748, 204);
            txtConvertLog.Multiline = true;
            txtConvertLog.ScrollBars = ScrollBars.Vertical;
            txtConvertLog.ReadOnly = true;
            txtConvertLog.Font = new Font("Consolas", 9);
            pg.Controls.Add(txtConvertLog);
            pg.Resize += delegate(object s, EventArgs e) { txtConvertLog.Width = pg.ClientSize.Width - 24; txtConvertLog.Height = pg.ClientSize.Height - txtConvertLog.Top - 8; };
        }

        private void BtnAddCsv_Click(object sender, EventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Filter = "CSV 文件|*.csv|所有文件|*.*";
            dlg.Title = "选择要转换的 CSV 文件（可多选）";
            dlg.Multiselect = true;
            if (dlg.ShowDialog() != DialogResult.OK) return;
            foreach (string f in dlg.FileNames)
            {
                if (!lstCsv.Items.Contains(f)) lstCsv.Items.Add(f);
            }
            if (cbSplitCol.Items.Count == 0 && lstCsv.Items.Count > 0)
            {
                ReadHeaderIntoCombo(lstCsv.Items[0].ToString());
            }
        }

        private void BtnReadHeader_Click(object sender, EventArgs e)
        {
            if (lstCsv.Items.Count == 0)
            {
                MessageBox.Show("请先添加一个 CSV 文件。");
                return;
            }
            ReadHeaderIntoCombo(lstCsv.Items[0].ToString());
        }

        private void ReadHeaderIntoCombo(string csvPath)
        {
            try
            {
                string[] header = ReadCsvHeader(csvPath);
                if (header == null || header.Length == 0)
                {
                    MessageBox.Show("读不到表头，请确认 CSV 第一行是列名。");
                    return;
                }
                string keep = cbSplitCol.Text;
                cbSplitCol.Items.Clear();
                foreach (string h in header) cbSplitCol.Items.Add(h);
                if (keep.Length > 0) cbSplitCol.Text = keep;
                // 优先选中门店相关的列（列名含“门店”或“busno”）
                if (cbSplitCol.Text.Length == 0)
                {
                    foreach (string h in header)
                    {
                        if (h.IndexOf("门店") >= 0 || h.ToLower().IndexOf("busno") >= 0)
                        {
                            cbSplitCol.Text = h;
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("读取表头失败：" + ex.Message);
            }
        }

        private string[] ReadCsvHeader(string csvPath)
        {
            using (StreamReader sr = new StreamReader(csvPath, Encoding.UTF8, true))
            using (CsvReader reader = new CsvReader(sr))
            {
                return reader.ReadRecord();
            }
        }

        // ================= 小工具 =================
        private void BrowseFile(TextBox target, string filter, string title)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Filter = filter;
            dlg.Title = title;
            string cur = target.Text.Trim();
            if (cur.Length > 0)
            {
                try { dlg.InitialDirectory = Path.GetDirectoryName(Path.GetFullPath(cur)); } catch { }
            }
            if (dlg.ShowDialog() == DialogResult.OK) target.Text = dlg.FileName;
        }

        private void BrowseFolder(TextBox target)
        {
            FolderBrowserDialog dlg = new FolderBrowserDialog();
            dlg.Description = "选择文件夹";
            string cur = target.Text.Trim();
            if (cur.Length > 0 && Directory.Exists(cur)) dlg.SelectedPath = cur;
            if (dlg.ShowDialog() == DialogResult.OK) target.Text = dlg.SelectedPath;
        }

        private void AppendLog(string s)
        {
            if (txtLog.InvokeRequired)
            {
                txtLog.BeginInvoke((MethodInvoker)delegate { AppendLog(s); });
                return;
            }
            txtLog.AppendText(s + Environment.NewLine);
            if (txtLog.TextLength > 200000)
            {
                txtLog.Text = txtLog.Text.Substring(txtLog.TextLength - 100000);
            }
        }

        private void AppendConvertLog(string s)
        {
            if (txtConvertLog.InvokeRequired)
            {
                txtConvertLog.BeginInvoke((MethodInvoker)delegate { AppendConvertLog(s); });
                return;
            }
            txtConvertLog.AppendText(s + Environment.NewLine);
        }

        // {date} -> 20261117，{time} -> 143000，{datetime} -> 20261117_143000
        private string ExpandFileName(string name)
        {
            DateTime now = DateTime.Now;
            name = name.Replace("{datetime}", now.ToString("yyyyMMdd_HHmmss"));
            name = name.Replace("{date}", now.ToString("yyyyMMdd"));
            name = name.Replace("{time}", now.ToString("HHmmss"));
            return name;
        }

        // ================= 配置（INI + DPAPI） =================
        private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("DbExportTool-v1-config");

        private string ProtectText(string plain)
        {
            if (string.IsNullOrEmpty(plain)) return "";
            byte[] data = Encoding.UTF8.GetBytes(plain);
            byte[] enc = ProtectedData.Protect(data, Entropy, DataProtectionScope.CurrentUser);
            return Convert.ToBase64String(enc);
        }

        private string UnprotectText(string cipher)
        {
            if (string.IsNullOrEmpty(cipher)) return "";
            try
            {
                byte[] data = Convert.FromBase64String(cipher);
                byte[] dec = ProtectedData.Unprotect(data, Entropy, DataProtectionScope.CurrentUser);
                return Encoding.UTF8.GetString(dec);
            }
            catch
            {
                return "";
            }
        }

        // 极简 INI 读写：[节] + key=value，不用第三方库。
        private Dictionary<string, Dictionary<string, string>> ReadIni(string path)
        {
            Dictionary<string, Dictionary<string, string>> ini =
                new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);
            if (!File.Exists(path)) return ini;
            string section = "";
            foreach (string raw in File.ReadAllLines(path, Encoding.UTF8))
            {
                string line = raw.Trim();
                if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#")) continue;
                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    section = line.Substring(1, line.Length - 2).Trim();
                    if (!ini.ContainsKey(section)) ini[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    continue;
                }
                int eq = line.IndexOf('=');
                if (eq <= 0) continue;
                string k = line.Substring(0, eq).Trim();
                string v = line.Substring(eq + 1).Trim();
                if (!ini.ContainsKey(section)) ini[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                ini[section][k] = v;
            }
            return ini;
        }

        private void WriteIni(string path, Dictionary<string, Dictionary<string, string>> ini)
        {
            StringBuilder sb = new StringBuilder();
            foreach (KeyValuePair<string, Dictionary<string, string>> sec in ini)
            {
                sb.AppendLine("[" + sec.Key + "]");
                foreach (KeyValuePair<string, string> kv in sec.Value)
                {
                    sb.AppendLine(kv.Key + "=" + kv.Value);
                }
                sb.AppendLine();
            }
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
        }

        private string IniGet(Dictionary<string, Dictionary<string, string>> ini, string section, string key, string def)
        {
            Dictionary<string, string> sec;
            string v;
            if (ini.TryGetValue(section, out sec) && sec.TryGetValue(key, out v)) return v;
            return def;
        }

        private void IniSet(Dictionary<string, Dictionary<string, string>> ini, string section, string key, string value)
        {
            if (!ini.ContainsKey(section)) ini[section] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            ini[section][key] = value;
        }

        private void LoadConfig()
        {
            // 非敏感项的首次默认值（密码不在代码里，首次为空，用户在界面输一次再保存）
            txtUser.Text = "h2";
            txtDsn.Text = "172.16.18.13:1521/hydeehx";
            txtClientDir.Text = @"D:\instantclient_64\instantclient_19_33";
            txtOutDir.Text = @"D:\data_out";
            txtOutFile.Text = "导出_{date}.csv";
            // 脚本默认用 EXE 同名文件夹里的 EXE版脚本
            string defScript = Path.Combine(dataDir, "拉取机构v2_EXE版.py");
            if (File.Exists(defScript)) txtScript.Text = defScript;

            Dictionary<string, Dictionary<string, string>> ini = ReadIni(configPath);
            string u = UnprotectText(IniGet(ini, "Database", "User", ""));
            string p = UnprotectText(IniGet(ini, "Database", "Password", ""));
            string d = UnprotectText(IniGet(ini, "Database", "Dsn", ""));
            if (u.Length > 0) txtUser.Text = u;
            if (p.Length > 0) txtPassword.Text = p;
            if (d.Length > 0) txtDsn.Text = d;
            string cd = IniGet(ini, "Database", "ClientDir", "");
            if (cd.Length > 0) txtClientDir.Text = cd;
            string ls = IniGet(ini, "Paths", "LastScript", "");
            if (ls.Length > 0) txtScript.Text = ls;
            string lq = IniGet(ini, "Paths", "LastSql", "");
            if (lq.Length > 0) txtSql.Text = lq;
            string od = IniGet(ini, "Paths", "OutDir", "");
            if (od.Length > 0) txtOutDir.Text = od;
            string of = IniGet(ini, "Paths", "OutFile", "");
            if (of.Length > 0) txtOutFile.Text = of;
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            try
            {
                Dictionary<string, Dictionary<string, string>> ini = ReadIni(configPath);
                IniSet(ini, "Database", "User", ProtectText(txtUser.Text.Trim()));
                IniSet(ini, "Database", "Password", ProtectText(txtPassword.Text));
                IniSet(ini, "Database", "Dsn", ProtectText(txtDsn.Text.Trim()));
                IniSet(ini, "Database", "ClientDir", txtClientDir.Text.Trim());
                IniSet(ini, "Paths", "LastScript", txtScript.Text.Trim());
                IniSet(ini, "Paths", "LastSql", txtSql.Text.Trim());
                IniSet(ini, "Paths", "OutDir", txtOutDir.Text.Trim());
                IniSet(ini, "Paths", "OutFile", txtOutFile.Text.Trim());
                WriteIni(configPath, ini);
                lblConfigStatus.ForeColor = Color.Green;
                lblConfigStatus.Text = "配置已保存到 config.ini（账号密码已加密）。";
            }
            catch (Exception ex)
            {
                lblConfigStatus.ForeColor = Color.Red;
                lblConfigStatus.Text = "保存失败：" + ex.Message;
            }
        }

        // ================= 运行 PY 脚本 =================
        private void BtnRun_Click(object sender, EventArgs e)
        {
            if (runProc != null && !runProc.HasExited)
            {
                MessageBox.Show("正在运行中，请先点“停止”。");
                return;
            }
            string script = txtScript.Text.Trim();
            if (script.Length == 0 || !File.Exists(script))
            {
                MessageBox.Show("找不到 PY 文件，请先选一个要执行的 PY 文件。");
                return;
            }
            string outDir = txtOutDir.Text.Trim();
            if (outDir.Length == 0) outDir = @"D:\data_out";
            string outFile = ExpandFileName(txtOutFile.Text.Trim());
            if (outFile.Length == 0) outFile = "导出_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv";
            if (!outFile.EndsWith(".csv", StringComparison.OrdinalIgnoreCase)) outFile += ".csv";
            string outPath = Path.Combine(outDir, outFile);
            try { Directory.CreateDirectory(outDir); }
            catch (Exception ex) { MessageBox.Show("创建输出目录失败：" + ex.Message); return; }

            Dictionary<string, string> env = new Dictionary<string, string>();
            env["EXE_DB_USER"] = txtUser.Text.Trim();
            env["EXE_DB_PASSWORD"] = txtPassword.Text;
            env["EXE_DB_DSN"] = txtDsn.Text.Trim();
            env["EXE_ORACLE_CLIENT_DIR"] = txtClientDir.Text.Trim();
            env["EXE_OUT_CSV"] = outPath;
            // SQL 来源：文件 或 粘贴的代码（二选一）。
            // 粘贴的代码先写成一个临时 .sql 文件，再走现成的 EXE_SQL_FILE 机制传给脚本，脚本本身不用改。
            string tmpSqlFile = null;
            if (rbSqlCode.Checked)
            {
                string code = txtSqlCode.Text.Trim();
                if (code.Length == 0)
                {
                    MessageBox.Show("请先在「SQL 代码」页粘贴 SQL 代码。");
                    return;
                }
                tmpSqlFile = Path.Combine(Path.GetTempPath(), "dbexport_pasted_" + Guid.NewGuid().ToString("N") + ".sql");
                try { File.WriteAllText(tmpSqlFile, txtSqlCode.Text, new UTF8Encoding(false)); }
                catch (Exception ex) { MessageBox.Show("写临时 SQL 文件失败：" + ex.Message); return; }
                env["EXE_SQL_FILE"] = tmpSqlFile;
                AppendLog("SQL 来源：粘贴的代码（已写入临时文件）。");
            }
            else
            {
                string sql = txtSql.Text.Trim();
                if (sql.Length > 0) env["EXE_SQL_FILE"] = sql;
            }

            AppendLog("开始运行：" + script);
            AppendLog("输出文件：" + outPath);
            btnRun.Enabled = false;
            btnStop.Enabled = true;
            bool started = StartPython(script, Path.GetDirectoryName(Path.GetFullPath(script)), env,
                delegate(int code) {
                    // 临时 SQL 文件用完就删，不留垃圾。
                    if (tmpSqlFile != null)
                    {
                        try { File.Delete(tmpSqlFile); } catch { }
                    }
                    AppendLog("已结束，退出码 " + code + "。");
                    if (code == 0 && File.Exists(outPath))
                    {
                        FileInfo fi = new FileInfo(outPath);
                        AppendLog("文件已生成：" + outPath + "（" + fi.Length + " 字节）。");
                    }
                    btnRun.Enabled = true;
                    btnStop.Enabled = false;
                    runProc = null;
                });
            // Python 没启动起来（没装或不在 PATH）：onExit 不会跑，临时 SQL 文件这里删掉。
            if (!started && tmpSqlFile != null)
            {
                try { File.Delete(tmpSqlFile); } catch { }
            }
        }

        private void BtnStop_Click(object sender, EventArgs e)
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
        }

        // 通用：起一个 python 进程跑指定脚本，输出实时进日志，结束回调 onExit（UI 线程）。
        // 返回 true 表示进程已启动；false 表示 python/py 都找不到（已在日志里说明）。
        private bool StartPython(string script, string workDir, Dictionary<string, string> env, Action<int> onExit)
        {
            string[] pythons = new string[] { "python", "py" };
            Exception lastErr = null;
            foreach (string py in pythons)
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = py;
                    psi.Arguments = "\"" + script + "\"";
                    psi.UseShellExecute = false;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;
                    psi.CreateNoWindow = true;
                    psi.WorkingDirectory = workDir;
                    foreach (KeyValuePair<string, string> kv in env) psi.EnvironmentVariables[kv.Key] = kv.Value;
                    Process p = new Process();
                    p.StartInfo = psi;
                    p.EnableRaisingEvents = true;
                    p.OutputDataReceived += delegate(object s, DataReceivedEventArgs ev) {
                        if (ev.Data != null) AppendLog(ev.Data);
                    };
                    p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs ev) {
                        if (ev.Data != null) AppendLog(ev.Data);
                    };
                    p.Exited += delegate(object s, EventArgs ev) {
                        int code = -1;
                        try { code = p.ExitCode; } catch { }
                        if (onExit != null)
                        {
                            try { outerPage.BeginInvoke((MethodInvoker)delegate { onExit(code); }); }
                            catch { }
                        }
                    };
                    p.Start();
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();
                    runProc = p;
                    return true;
                }
                catch (Exception ex) { lastErr = ex; }
            }
            AppendLog("启动 Python 失败：" + (lastErr != null ? lastErr.Message : ""));
            AppendLog("请确认已安装 Python 并加入 PATH（python 或 py 命令可用）。");
            btnRun.Enabled = true;
            btnStop.Enabled = false;
            return false;
        }

        private void BtnTest_Click(object sender, EventArgs e)
        {
            string code = "import os, sys\n"
                + "import oracledb\n"
                + "d = os.environ.get('EXE_ORACLE_CLIENT_DIR') or ''\n"
                + "try:\n"
                + "    if d:\n"
                + "        oracledb.init_oracle_client(lib_dir=d)\n"
                + "    else:\n"
                + "        oracledb.init_oracle_client()\n"
                + "except Exception as ex:\n"
                + "    print('初始化客户端失败：', ex)\n"
                + "    sys.exit(2)\n"
                + "try:\n"
                + "    c = oracledb.connect(user=os.environ['EXE_DB_USER'], password=os.environ['EXE_DB_PASSWORD'], dsn=os.environ['EXE_DB_DSN'])\n"
                + "    cur = c.cursor()\n"
                + "    cur.execute('SELECT 1 FROM DUAL')\n"
                + "    print('查询结果：', cur.fetchone())\n"
                + "    c.close()\n"
                + "    print('连接成功')\n"
                + "except Exception as ex:\n"
                + "    print('连接失败：', ex)\n"
                + "    sys.exit(3)\n";
            string tmp = Path.Combine(Path.GetTempPath(), "dbexport_test.py");
            try { File.WriteAllText(tmp, code, new UTF8Encoding(false)); }
            catch (Exception ex) { MessageBox.Show("写测试脚本失败：" + ex.Message); return; }
            Dictionary<string, string> env = new Dictionary<string, string>();
            env["EXE_DB_USER"] = txtUser.Text.Trim();
            env["EXE_DB_PASSWORD"] = txtPassword.Text;
            env["EXE_DB_DSN"] = txtDsn.Text.Trim();
            env["EXE_ORACLE_CLIENT_DIR"] = txtClientDir.Text.Trim();
            AppendLog("测试连接……");
            btnRun.Enabled = false;
            StartPython(tmp, Path.GetTempPath(), env,
                delegate(int c) {
                    AppendLog(c == 0 ? "测试连接：成功。" : "测试连接：失败（退出码 " + c + "）。");
                    btnRun.Enabled = true;
                    runProc = null;
                });
        }

        // ================= CSV 转 XLSX =================
        private void BtnConvert_Click(object sender, EventArgs e)
        {
            if (lstCsv.Items.Count == 0)
            {
                MessageBox.Show("请先点“添加文件…”选一个或多个 CSV 文件。");
                return;
            }
            List<string> files = new List<string>();
            foreach (object o in lstCsv.Items) files.Add(o.ToString());
            string outFolder = txtOutFolder.Text.Trim();
            bool doSplit = chkSplit.Checked;
            string splitCol = cbSplitCol.Text.Trim();
            if (doSplit && splitCol.Length == 0)
            {
                MessageBox.Show("勾了“按列拆分”，请先选一列（点“读取表头”可从 CSV 表头里选）。");
                return;
            }
            btnConvert.Enabled = false;
            lblConvertStatus.Text = "转换中……";
            AppendConvertLog("待转换 " + files.Count + " 个文件" + (doSplit ? "，按列“" + splitCol + "”拆分。" : "。"));
            Thread th = new Thread(delegate() { RunBatchConvert(files, outFolder, doSplit, splitCol); });
            th.IsBackground = true;
            th.Start();
        }

        // 批量转换：逐个文件处理；勾了按列拆分就先按列拆成多个临时 CSV 再各转一个 XLSX。
        private void RunBatchConvert(List<string> files, string outFolder, bool doSplit, string splitCol)
        {
            DateTime t0 = DateTime.Now;
            int okCount = 0;
            int failCount = 0;
            for (int i = 0; i < files.Count; i++)
            {
                string csv = files[i];
                if (!File.Exists(csv))
                {
                    AppendConvertLog("跳过（找不到文件）：" + csv);
                    failCount++;
                    continue;
                }
                int n = i + 1;
                outerPage.BeginInvoke((MethodInvoker)delegate {
                    lblConvertStatus.Text = "正在转换第 " + n + "/" + files.Count + " 个文件……";
                });
                AppendConvertLog("[" + n + "/" + files.Count + "] " + csv);
                try
                {
                    if (doSplit)
                    {
                        ConvertSplitByColumn(csv, outFolder, splitCol);
                    }
                    else
                    {
                        string xlsx = GetOutputXlsx(csv, outFolder, null);
                        ConvertCsvToXlsx(csv, xlsx);
                    }
                    okCount++;
                }
                catch (Exception ex)
                {
                    AppendConvertLog("失败：" + csv + " -> " + ex.Message);
                    failCount++;
                }
            }
            TimeSpan used = DateTime.Now - t0;
            string msg = "批量转换完成：成功 " + okCount + " 个，失败 " + failCount + " 个，用时 " + (int)used.TotalSeconds + " 秒。";
            AppendConvertLog(msg);
            outerPage.BeginInvoke((MethodInvoker)delegate {
                lblConvertStatus.Text = msg;
                btnConvert.Enabled = true;
            });
        }

        // 输出 XLSX 路径：指定了输出文件夹就放那儿，否则跟 CSV 同目录；拆分时文件名加 _取值。
        private string GetOutputXlsx(string csvPath, string outFolder, string suffix)
        {
            string dir = outFolder.Length > 0 ? outFolder : Path.GetDirectoryName(Path.GetFullPath(csvPath));
            string baseName = Path.GetFileNameWithoutExtension(csvPath);
            if (suffix != null && suffix.Length > 0) baseName = baseName + "_" + suffix;
            return Path.Combine(dir, baseName + ".xlsx");
        }

        // 按列拆分：把 CSV 按指定列的取值拆成多个临时 CSV（同表头），各转一个 XLSX。
        // 拆完直接转，不用先转成一个大 XLSX 再对 sheet1、sheet2 各操作一次。
        private void ConvertSplitByColumn(string csvPath, string outFolder, string splitCol)
        {
            string tmpDir = Path.Combine(Path.GetTempPath(), "DbExportTool_split_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tmpDir);
            try
            {
                List<KeyValuePair<string, string>> groups = SplitCsvByColumn(csvPath, splitCol, tmpDir);
                if (groups.Count == 0)
                {
                    AppendConvertLog("  没有数据行，跳过。");
                    return;
                }
                string baseName = Path.GetFileNameWithoutExtension(csvPath);
                foreach (KeyValuePair<string, string> g in groups)
                {
                    string xlsx = GetOutputXlsx(csvPath, outFolder, SanitizeFileName(g.Key));
                    AppendConvertLog("  拆分值“" + g.Key + "” -> " + xlsx);
                    ConvertCsvToXlsx(g.Value, xlsx);
                }
                AppendConvertLog("  “" + baseName + "”按列拆分完成，共 " + groups.Count + " 个文件。");
            }
            finally
            {
                try { Directory.Delete(tmpDir, true); } catch { }
            }
        }

        // 把 CSV 按某列取值拆成多个临时 CSV；返回 (取值, 临时文件) 的列表。
        private List<KeyValuePair<string, string>> SplitCsvByColumn(string csvPath, string splitCol, string tmpDir)
        {
            List<KeyValuePair<string, string>> result = new List<KeyValuePair<string, string>>();
            Dictionary<string, StreamWriter> writers = new Dictionary<string, StreamWriter>(StringComparer.Ordinal);
            string[] header = null;
            int colIndex = -1;
            try
            {
                using (StreamReader sr = new StreamReader(csvPath, Encoding.UTF8, true))
                using (CsvReader reader = new CsvReader(sr))
                {
                    while (true)
                    {
                        string[] fields = reader.ReadRecord();
                        if (fields == null) break;
                        if (fields.Length == 1 && fields[0].Length == 0) continue; // 空行跳过
                        if (header == null)
                        {
                            header = fields;
                            for (int i = 0; i < header.Length; i++)
                            {
                                if (string.Equals(header[i].Trim(), splitCol, StringComparison.OrdinalIgnoreCase))
                                {
                                    colIndex = i;
                                    break;
                                }
                            }
                            if (colIndex < 0)
                            {
                                throw new Exception("CSV 表头里没有“" + splitCol + "”这一列。");
                            }
                            continue;
                        }
                        string val = colIndex < fields.Length ? fields[colIndex] : "";
                        if (val == null) val = "";
                        val = val.Trim();
                        if (val.Length == 0) val = "空值";
                        StreamWriter w;
                        if (!writers.TryGetValue(val, out w))
                        {
                            string tmp = Path.Combine(tmpDir, "g" + writers.Count + ".csv");
                            w = new StreamWriter(tmp, false, new UTF8Encoding(true));
                            w.WriteLine(JoinCsvRecord(header));
                            writers[val] = w;
                            result.Add(new KeyValuePair<string, string>(val, tmp));
                        }
                        w.WriteLine(JoinCsvRecord(fields));
                    }
                }
            }
            finally
            {
                foreach (StreamWriter w in writers.Values)
                {
                    try { w.Flush(); w.Dispose(); } catch { }
                }
            }
            return result;
        }

        private string JoinCsvRecord(string[] fields)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(CsvEscape(fields[i]));
            }
            return sb.ToString();
        }

        private string CsvEscape(string s)
        {
            if (s == null) return "";
            if (s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\r') >= 0 || s.IndexOf('\n') >= 0)
            {
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }
            return s;
        }

        // 取值做文件名：去掉非法字符，过长截断，空值归一。
        private string SanitizeFileName(string s)
        {
            if (s == null) s = "";
            s = s.Trim();
            if (s.Length == 0) return "空值";
            char[] bad = Path.GetInvalidFileNameChars();
            StringBuilder sb = new StringBuilder();
            foreach (char c in s)
            {
                if (Array.IndexOf(bad, c) >= 0) sb.Append('_');
                else sb.Append(c);
            }
            string r = sb.ToString().Trim();
            if (r.Length == 0) return "空值";
            if (r.Length > 50) r = r.Substring(0, 50);
            return r;
        }

        private void ConvertCsvToXlsx(string csvPath, string xlsxPath)
        {
            DateTime t0 = DateTime.Now;
            long totalRows = 0;
            int sheets = 1;
            try
            {
                SXSSFWorkbook wb = new SXSSFWorkbook(200);
                FileStream fs = new FileStream(xlsxPath, FileMode.Create, FileAccess.Write);
                try
                {
                    ISheet sheet = wb.CreateSheet("数据1");
                    int rowIndex = 0;
                    long dataInSheet = 0;
                    string[] header = null;
                    using (StreamReader sr = new StreamReader(csvPath, Encoding.UTF8, true))
                    using (CsvReader reader = new CsvReader(sr))
                    {
                        while (true)
                        {
                            string[] fields = reader.ReadRecord();
                            if (fields == null) break;
                            if (fields.Length == 1 && fields[0].Length == 0) continue; // 空行跳过
                            if (header == null)
                            {
                                header = fields;
                                WriteRow(sheet, rowIndex++, header);
                                continue;
                            }
                            if (dataInSheet >= MAX_DATA_ROWS_PER_SHEET)
                            {
                                sheets++;
                                sheet = wb.CreateSheet("数据" + sheets);
                                rowIndex = 0;
                                dataInSheet = 0;
                                WriteRow(sheet, rowIndex++, header);
                            }
                            WriteRow(sheet, rowIndex++, fields);
                            dataInSheet++;
                            totalRows++;
                            if (totalRows % 50000 == 0)
                            {
                                long n = totalRows;
                                outerPage.BeginInvoke((MethodInvoker)delegate {
                                    lblConvertStatus.Text = "已处理 " + n + " 行……";
                                });
                            }
                        }
                    }
                    wb.Write(fs);
                }
                finally
                {
                    try { fs.Dispose(); } catch { }
                    try { wb.Dispose(); } catch { }
                }
                TimeSpan used = DateTime.Now - t0;
                string msg = "转换完成：共 " + totalRows + " 行数据，分 " + sheets + " 个表，"
                    + "用时 " + (int)used.TotalSeconds + " 秒。文件：" + xlsxPath;
                AppendConvertLog(msg);
                if (sheets > 1)
                {
                    AppendConvertLog("注意：行数超过单表上限 " + MAX_ROWS_PER_SHEET
                        + "，已自动分表（数据1、数据2……），每个表最多 " + MAX_DATA_ROWS_PER_SHEET + " 行数据。");
                }
                FileInfo fi = new FileInfo(xlsxPath);
                AppendConvertLog("文件大小：" + fi.Length + " 字节。");
                outerPage.BeginInvoke((MethodInvoker)delegate {
                    lblConvertStatus.Text = "完成：共 " + totalRows + " 行，分 " + sheets + " 个表。";
                    btnConvert.Enabled = true;
                });
            }
            catch (Exception ex)
            {
                AppendConvertLog("转换失败：" + ex.Message);
                outerPage.BeginInvoke((MethodInvoker)delegate {
                    lblConvertStatus.Text = "转换失败：" + ex.Message;
                    btnConvert.Enabled = true;
                });
            }
        }

        // 极简 CSV 解析器：支持引号字段（内含逗号、换行、双写引号 ""）。
        // （mono 里没有 Microsoft.VisualBasic.dll，TextFieldParser 用不了，干脆自己写，也省一个引用。）
        private sealed class CsvReader : IDisposable
        {
            private readonly StreamReader sr;
            public CsvReader(StreamReader sr) { this.sr = sr; }
            public void Dispose() { sr.Dispose(); }

            // 读一条记录；到文件尾返回 null。
            public string[] ReadRecord()
            {
                List<string> fields = new List<string>();
                StringBuilder cur = new StringBuilder();
                bool inQuotes = false;
                bool fieldStart = true; // 刚开始一个字段（只有这时 " 才表示引号字段开始）
                bool anyData = false;
                while (true)
                {
                    int ch = sr.Read();
                    if (ch < 0)
                    {
                        if (!anyData && fields.Count == 0 && cur.Length == 0) return null;
                        fields.Add(cur.ToString());
                        return fields.ToArray();
                    }
                    anyData = true;
                    char c = (char)ch;
                    if (inQuotes)
                    {
                        if (c == '"')
                        {
                            if (sr.Peek() == '"') { sr.Read(); cur.Append('"'); }
                            else inQuotes = false;
                        }
                        else cur.Append(c);
                    }
                    else
                    {
                        if (c == '"' && fieldStart && cur.Length == 0)
                        {
                            inQuotes = true;
                            fieldStart = false;
                        }
                        else if (c == ',')
                        {
                            fields.Add(cur.ToString());
                            cur.Length = 0;
                            fieldStart = true;
                        }
                        else if (c == '\r')
                        {
                            if (sr.Peek() == '\n') sr.Read();
                            fields.Add(cur.ToString());
                            return fields.ToArray();
                        }
                        else if (c == '\n')
                        {
                            fields.Add(cur.ToString());
                            return fields.ToArray();
                        }
                        else
                        {
                            cur.Append(c);
                            fieldStart = false;
                        }
                    }
                }
            }
        }

        private void WriteRow(ISheet sheet, int rowIndex, string[] fields)
        {
            IRow row = sheet.CreateRow(rowIndex);
            for (int i = 0; i < fields.Length; i++)
            {
                WriteCell(row, i, fields[i]);
            }
        }

        // 单元格写入规则：超过 15 位的纯数字、带前导零的编号、E 形式的编号按文本写，
        // 其余能解析成数字的写数字，否则写文本。
        private void WriteCell(IRow row, int col, string val)
        {
            ICell cell = row.CreateCell(col);
            if (string.IsNullOrEmpty(val)) return;
            if (IsLongDigit(val) || IsLeadingZeroDigit(val) || ContainsE(val))
            {
                cell.SetCellValue(val);
                return;
            }
            double d;
            if (double.TryParse(val, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
            {
                cell.SetCellValue(d);
                return;
            }
            cell.SetCellValue(val);
        }

        private bool IsLongDigit(string s)
        {
            int i = 0;
            if (s[0] == '-') i = 1;
            if (i >= s.Length) return false;
            int digits = 0;
            for (; i < s.Length; i++)
            {
                if (s[i] < '0' || s[i] > '9') return false;
                digits++;
            }
            return digits > 15;
        }

        private bool IsLeadingZeroDigit(string s)
        {
            if (s.Length <= 1) return false;
            if (s[0] != '0') return false;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] < '0' || s[i] > '9') return false;
            }
            return true;
        }

        private bool ContainsE(string s)
        {
            // 形如 1E5、2.5E-3 的科学计数法写法：在导出数据里多半是编号，按文本保留。
            int e = s.IndexOf('e');
            if (e < 0) e = s.IndexOf('E');
            if (e <= 0 || e >= s.Length - 1) return false;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (i == e) continue;
                if ((c >= '0' && c <= '9') || c == '.' || c == '+' || c == '-') continue;
                return false;
            }
            return true;
        }
    }
}
