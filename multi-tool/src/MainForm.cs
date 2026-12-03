// 多功能工具 — 主窗体
// 三个标签页：Excel比对（Python V5 的 C# 重写版）、图片分切、图片合并。
// 图片两页的代码在 ImagePages.cs 里，从 ImageTool.cs 原样复用。
// 编译：Windows 上双击 build.bat（调用 csc.exe）；NPOI 的 dll 以内嵌资源打进 EXE，
// 运行时通过 AssemblyResolve 从自身资源里加载，所以最终只有一个 EXE，双击就能用。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using NPOI.SS.UserModel;

namespace MultiTool
{
static class Program
{
[STAThread]
static void Main()
{
// GitHub 只认 TLS 1.2+，先强制上（Muse 工具同款写法）
try { ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls; }
catch { try { ServicePointManager.SecurityProtocol = (SecurityProtocolType)0xC00; } catch { } }
// NPOI 的 dll 内嵌在 EXE 资源里：缺哪个就从自身资源里解出来加载
AppDomain.CurrentDomain.AssemblyResolve += ResolveEmbeddedAssembly;
Application.EnableVisualStyles();
Application.SetCompatibleTextRenderingDefault(false);
Application.Run(new MainForm());
}

private static Assembly ResolveEmbeddedAssembly(object sender, ResolveEventArgs args)
{
int comma = args.Name.IndexOf(',');
string want = (comma >= 0 ? args.Name.Substring(0, comma) : args.Name) + ".dll";
string[] embedded = new string[]
{
"NPOI.dll", "NPOI.OOXML.dll", "NPOI.OpenXml4Net.dll",
"NPOI.OpenXmlFormats.dll", "ICSharpCode.SharpZipLib.dll",
"BouncyCastle.Crypto.dll", "Oracle.ManagedDataAccess.dll"
};
foreach (string res in embedded)
{
if (string.Equals(res, want, StringComparison.OrdinalIgnoreCase))
{
using (Stream s = Assembly.GetExecutingAssembly().GetManifestResourceStream(res))
{
if (s == null)
return null;
byte[] data = new byte[s.Length];
s.Read(data, 0, data.Length);
return Assembly.Load(data);
}
}
}
return null;
}
}

public class MainForm: Form
{
// 版本标识（窗口左上角唯一来源）：下次打包只改这一个常量，
// 只显示在标题栏一行（“多功能工具 vX”），不再另占一行版本条。
public const string VERSION = "v16";
// ---------- Excel 页控件 ----------
private RadioButton rbSingle;
private RadioButton rbFolder;
private TextBox txtPath;
private ComboBox cbSheet1;
private ComboBox cbSheet2;
private Panel pairsPanel;
private List<PairRow> pairRows = new List<PairRow>();
private Panel tolPanel;
private List<TolRow> tolRows = new List<TolRow>();
private TextBox txtGreedySim;
private Button btnRun;
private Button btnReset;
private ProgressBar bar;
private TextBox txtLog;
private DbExportPage dbExportPage;
private DbExportDirectPage dbExportDirectPage;
private string structurePath = ""; // 用哪个文件来读工作表/表头（批量时=文件夹里的第一个文件）
private IWorkbook cachedWb = null; // 单文件模式下已加载好的工作簿：选表/表头走流式读不占它，
private string cachedPath = "";    // 开始比对时只加载一次，换容差重跑直接复用，换文件时释放
private DateTime cachedWriteTime;  // 加载时文件的修改时间：文件在外面被改过就重新加载，不用旧缓存
private List<string> headers1 = new List<string>();
private List<string> headers2 = new List<string>();
private Dictionary<string, int> colMap1 = new Dictionary<string, int>();
private Dictionary<string, int> colMap2 = new Dictionary<string, int>();

private class PairRow
{
public Panel Frame;
public Label Title;
public ComboBox Cb1;
public ComboBox Cb2;
public CheckBox CbGreedy;
public string V1 { get { return Cb1.Text;}}
public string V2 { get { return Cb2.Text;}}
public bool Greedy { get { return CbGreedy != null && CbGreedy.Checked;}}
}

private class TolRow
{
public Panel Frame;
public Label Title;
public TextBox TxtValue;
public ComboBox CbUnit;
}

public MainForm()
{
// 数据目录（同名文件夹）先建好：导出页的 PY 与 config.ini、更新记录都放里面
DataDir();
Updater.CleanupStaleUpdates();
Text = "多功能工具 " + VERSION;
ClientSize = new Size(880, 780);
FormBorderStyle = FormBorderStyle.Sizable;
MaximizeBox = true;
MinimumSize = new Size(920, 760);
StartPosition = FormStartPosition.CenterScreen;

TabControl tabs = new TabControl();
tabs.Dock = DockStyle.Fill;
Controls.Add(tabs);

TabPage pgExcel = new TabPage("Excel比对");
TabPage pgSplit = new TabPage("图片分切");
TabPage pgMerge = new TabPage("图片合并");
TabPage pgSplitExcel = new TabPage("Excel/CSV拆表");
TabPage pgFileFind = new TabPage("文件查找");
TabPage pgDbExport = new TabPage("SQL数据导出 \u25BC");
TabPage pgDbDirect = new TabPage("SQL数据导出（直连）");
tabs.TabPages.Add(pgExcel);
tabs.TabPages.Add(pgSplit);
tabs.TabPages.Add(pgMerge);
tabs.TabPages.Add(pgSplitExcel);
tabs.TabPages.Add(pgFileFind);
tabs.TabPages.Add(pgDbExport);
tabs.TabPages.Add(pgDbDirect);

BuildExcelPage(pgExcel);
ImageToolPages img = new ImageToolPages();
img.BuildSplitPage(pgSplit);
img.BuildMergePage(pgMerge);
SplitToolPage split = new SplitToolPage();
split.BuildSplitPage(pgSplitExcel);
FileFinderPage find = new FileFinderPage();
find.BuildFileFinderPage(pgFileFind);
dbExportPage = new DbExportPage();
dbExportPage.BuildExportPage(pgDbExport);
dbExportDirectPage = new DbExportDirectPage();
dbExportDirectPage.BuildDirectExportPage(pgDbDirect);
this.FormClosing += delegate { if (dbExportPage != null) dbExportPage.OnMainFormClosing(); if (dbExportDirectPage != null) dbExportDirectPage.OnMainFormClosing(); };

AddPair();
AddPair();
AddTolRow();

// 自动更新：每天首次启动时静默查一次；运行期间每 6 小时再查一次
this.Shown += delegate { CheckUpdate(false); };
System.Windows.Forms.Timer updateTimer = new System.Windows.Forms.Timer();
updateTimer.Interval = 6 * 60 * 60 * 1000;
updateTimer.Tick += delegate { CheckUpdate(false, true); };
updateTimer.Start();
}

// EXE 同名文件夹：打开 EXE 时在 EXE 根目录下建一个与 EXE 同名的文件夹，
// 工具自己生成的文件（PY 脚本、config.ini、update.ini）都放进去，不再散落在 EXE 旁边。
// EXE 已经在同名文件夹里时不再套一层，直接用所在目录。
// 注意：正在运行的 EXE 自身 Windows 不让移动，所以 EXE 本人留在原地，只收生成的文件。
public static string DataDir()
{
    try
    {
        string exePath = Application.ExecutablePath;
        string appDir = Path.GetDirectoryName(exePath);
        string baseName = Path.GetFileNameWithoutExtension(exePath);
        if (string.IsNullOrEmpty(appDir) || string.IsNullOrEmpty(baseName)) return AppDomain.CurrentDomain.BaseDirectory;
        if (string.Compare(Path.GetFileName(appDir), baseName, StringComparison.OrdinalIgnoreCase) == 0) return appDir;
        string dir = Path.Combine(appDir, baseName);
        Directory.CreateDirectory(dir);
        try
        {
            foreach (string name in new string[] { "拉取机构v2_EXE版.py", "config.ini" })
            {
                string src = Path.Combine(appDir, name);
                string dst = Path.Combine(dir, name);
                if (File.Exists(src) && !File.Exists(dst)) File.Move(src, dst);
            }
        }
        catch { }
        return dir;
    }
    catch { return AppDomain.CurrentDomain.BaseDirectory; }
}

// ============================================================
// 自动更新（和 Muse 工具同款节奏）
// ============================================================
bool _updateCheckRunning = false;
bool _updateDownloading = false;

void CheckUpdate(bool manual) { CheckUpdate(manual, false); }

void CheckUpdate(bool manual, bool bypassDailyGate)
{
    if (_updateCheckRunning) return;
    if (_updateDownloading) { if (manual) Log("正在下载新版本，请稍候，不要重复点击。"); return; }
    if (!Updater.ShouldCheck(Updater.UpdateStatePath(), manual, bypassDailyGate)) return;
    _updateCheckRunning = true;
    System.Threading.ThreadPool.QueueUserWorkItem(delegate(object o)
    {
        try
        {
            string json = Updater.FetchVersionJson();
            string ver = Updater.JsonStr(json, "version");
            string url = Updater.JsonStr(json, "url");
            string sha = Updater.JsonStr(json, "sha256");
            string notes = Updater.JsonStr(json, "notes");
            Log("检查更新：线上版本 " + (ver.Length > 0 ? ver : "（未取到）") + "，当前版本 " + VERSION + "。");
            if (ver.Length == 0 || url.Length == 0) { Log("检查更新：没有取到更新信息。"); if (manual) ShowUpdateMsg("没有取到更新信息。"); return; }
            if (Updater.IsNewer(ver, VERSION))
            {
                Log("检查更新：发现新版本 " + ver + "。");
                BeginInvoke(new Action(delegate
                {
                    using (UpdatePromptForm f = new UpdatePromptForm(ver, notes))
                    {
                        if (f.ShowDialog(this) == DialogResult.OK)
                            DownloadAndInstallUpdate(ver, url, sha);
                    }
                }));
            }
            else if (manual)
            {
                Log("检查更新：已是最新版本。");
                BeginInvoke(new Action(delegate
                {
                    MessageBox.Show(this, "已经是最新版本（" + VERSION + "）。", "检查更新",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }));
            }
            else
            {
                Log("检查更新：已是最新版本。");
            }
        }
        catch (Exception ex)
        {
            Log("检查更新失败：" + ex.Message);
            if (manual) ShowUpdateMsg("检查更新失败：" + ex.Message);
        }
        finally { _updateCheckRunning = false; }
    });
}

void ShowUpdateMsg(string msg)
{
    try { BeginInvoke(new Action(delegate { MessageBox.Show(this, msg, "检查更新", MessageBoxButtons.OK, MessageBoxIcon.Warning); })); } catch { }
}

// 下新版 EXE -> 校验 -> 写更新器 bat -> 启动它 -> 退出本程序，等它替换完重启
void DownloadAndInstallUpdate(string ver, string url, string sha)
{
    if (_updateDownloading) { Log("正在下载新版本，请稍候，不要重复点击。"); return; }
    _updateDownloading = true;
    Log("正在下载新版本 " + ver + "，请稍候…");
    System.Threading.ThreadPool.QueueUserWorkItem(delegate(object o)
    {
        string tmp = "";
        try
        {
            tmp = Path.Combine(Path.GetTempPath(), "MultiToolUpdate-" + Updater.SanitizeFileName(ver));
            Directory.CreateDirectory(tmp);
            string newFile = Path.Combine(tmp, "MultiTool-new.exe");
            Updater.DownloadUpdate(url, newFile, 120000);
            FileInfo fi = new FileInfo(newFile);
            if (!fi.Exists || fi.Length == 0) throw new Exception("下载到的文件为空。");
            if (sha.Length > 0)
            {
                string got = Updater.Sha256File(newFile);
                if (!string.Equals(got, sha, StringComparison.OrdinalIgnoreCase))
                    throw new Exception("下载到的文件校验失败（SHA256 对不上），已停止更新。");
            }
            Log("下载完成，正在替换并重启…");
            string oldPath = Application.ExecutablePath;
            string exeName = Path.GetFileName(oldPath);
            string workDir = Path.GetDirectoryName(oldPath);
            string bat = Path.Combine(tmp, "update.bat");
            File.WriteAllText(bat, Updater.UpdateBatText(), Encoding.ASCII);
            ProcessStartInfo psi = new ProcessStartInfo(bat, "\"" + exeName + "\" \"" + newFile + "\" \"" + oldPath + "\" \"" + workDir + "\"");
            psi.UseShellExecute = true;
            psi.WindowStyle = ProcessWindowStyle.Hidden;
            Process.Start(psi);
            BeginInvoke(new Action(delegate { Application.Exit(); }));
        }
        catch (Exception ex)
        {
            _updateDownloading = false;
            try { if (tmp.Length > 0 && Directory.Exists(tmp)) Directory.Delete(tmp, true); } catch { }
            string msg = "更新失败：" + ex.Message;
            BeginInvoke(new Action(delegate { Log(msg); MessageBox.Show(this, msg, "检查更新", MessageBoxButtons.OK, MessageBoxIcon.Warning); }));
        }
    });
}

// ============================================================
// Excel 比对页（界面与 Python app.py 对应）
// ============================================================
private void BuildExcelPage(TabPage page)
{
int y = 0;
SectionLabel(page, "1）选择要处理的文件或文件夹", y); y += 26;

rbSingle = new RadioButton();
rbSingle.Text = "单个文件";
rbSingle.Location = new Point(16, y);
rbSingle.Size = new Size(90, 22);
rbSingle.Checked = true;
rbSingle.CheckedChanged += ModeChanged;
page.Controls.Add(rbSingle);

rbFolder = new RadioButton();
rbFolder.Text = "文件夹批量（文件夹里每个 Excel 都处理，配置只设一次）";
rbFolder.Location = new Point(116, y);
rbFolder.Size = new Size(420, 22);
rbFolder.CheckedChanged += ModeChanged;
page.Controls.Add(rbFolder);
y += 30;

txtPath = new TextBox();
txtPath.Location = new Point(16, y);
txtPath.Size = new Size(690, 24);
txtPath.ReadOnly = true;
page.Controls.Add(txtPath);

Button btnBrowse = new Button();
btnBrowse.Text = "浏览…";
btnBrowse.Location = new Point(716, y - 1);
btnBrowse.Size = new Size(110, 26);
btnBrowse.Click += BtnBrowse_Click;
page.Controls.Add(btnBrowse);
y += 36;

SectionLabel(page, "2）选择工作表（批量时按文件夹里第一个文件的结构来选，其余文件需结构一致）", y); y += 26;

Label l1 = new Label();
l1.Text = "表1（主表，数据加在它后面）：";
l1.Location = new Point(16, y);
l1.Size = new Size(200, 20);
page.Controls.Add(l1);
cbSheet1 = new ComboBox();
cbSheet1.DropDownStyle = ComboBoxStyle.DropDownList;
cbSheet1.Location = new Point(220, y - 2);
cbSheet1.Size = new Size(240, 24);
cbSheet1.SelectedIndexChanged += SheetChanged;
page.Controls.Add(cbSheet1);
y += 30;

Label l2 = new Label();
l2.Text = "表2（被匹配表）：";
l2.Location = new Point(16, y);
l2.Size = new Size(200, 20);
page.Controls.Add(l2);
cbSheet2 = new ComboBox();
cbSheet2.DropDownStyle = ComboBoxStyle.DropDownList;
cbSheet2.Location = new Point(220, y - 2);
cbSheet2.Size = new Size(240, 24);
cbSheet2.SelectedIndexChanged += SheetChanged;
page.Controls.Add(cbSheet2);
y += 36;

SectionLabel(page, "3）组合对比列：每行一对（表1一列 ↔ 表2一列），几列组合自己定", y); y += 26;

pairsPanel = new Panel();
pairsPanel.Location = new Point(16, y);
pairsPanel.Size = new Size(830, 96);
pairsPanel.AutoScroll = true;
page.Controls.Add(pairsPanel);
y += 128;

Button btnAddPair = new Button();
btnAddPair.Text = "＋ 增加一对对比列";
btnAddPair.Location = new Point(16, y);
btnAddPair.Size = new Size(150, 28);
btnAddPair.Click += delegate(object s, EventArgs e) { AddPair();};
page.Controls.Add(btnAddPair);

Label lbNote = new Label();
lbNote.Text = "文本列精准相等、日期时间列只取年月日，两样都对上才算关联成功；勾上“贪心”的对：全匹配不上时放宽再找，配上的行会在“匹配方式”列标“贪心”，至少留一对不勾";
lbNote.ForeColor = Color.Gray;
lbNote.Location = new Point(180, y + 5);
lbNote.Size = new Size(560, 20);
page.Controls.Add(lbNote);
y += 40;

Label lbSim = new Label();
lbSim.Text = "贪心相似度阈值：";
lbSim.Location = new Point(16, y);
lbSim.Size = new Size(120, 20);
page.Controls.Add(lbSim);
txtGreedySim = new TextBox();
txtGreedySim.Text = "90";
txtGreedySim.Location = new Point(140, y - 2);
txtGreedySim.Size = new Size(60, 24);
page.Controls.Add(txtGreedySim);
Label lbSimUnit = new Label();
lbSimUnit.Text = "%（放宽的文本对，名字相近到这个比例才算贪心；0 表示不卡名字）";
lbSimUnit.Location = new Point(210, y + 2);
lbSimUnit.Size = new Size(560, 20);
page.Controls.Add(lbSimUnit);
y += 32;

SectionLabel(page, "4）判断容差（不参与关联，只用于判断结果列）：可加多个，每条各出一列", y); y += 26;

tolPanel = new Panel();
tolPanel.Location = new Point(16, y);
tolPanel.Size = new Size(830, 64);
tolPanel.AutoScroll = true;
page.Controls.Add(tolPanel);
y += 72;

Button btnAddTol = new Button();
btnAddTol.Text = "＋ 增加一个容差";
btnAddTol.Location = new Point(16, y);
btnAddTol.Size = new Size(150, 28);
btnAddTol.Click += delegate(object s, EventArgs e) { AddTolRow(); };
page.Controls.Add(btnAddTol);

Label lbRule = new Label();
lbRule.Text = "判断规则：表2时间 <= 表1时间+容差 为正常，晚于它为违规；数值可带小数；删光只剩无容差列";
lbRule.ForeColor = Color.Gray;
lbRule.Location = new Point(180, y + 5);
lbRule.Size = new Size(640, 20);
page.Controls.Add(lbRule);
y += 40;

btnRun = new Button();
btnRun.Text = "开始比对";
btnRun.Location = new Point(16, y);
btnRun.Size = new Size(140, 34);
btnRun.Click += BtnRun_Click;
page.Controls.Add(btnRun);

btnReset = new Button();
btnReset.Text = "参数重置";
btnReset.Location = new Point(164, y);
btnReset.Size = new Size(140, 34);
btnReset.Click += BtnReset_Click;
page.Controls.Add(btnReset);

Button btnCheckUpdate = new Button();
btnCheckUpdate.Text = "检查更新";
btnCheckUpdate.Location = new Point(312, y);
btnCheckUpdate.Size = new Size(110, 34);
btnCheckUpdate.Click += delegate(object s, EventArgs e) { CheckUpdate(true); };
page.Controls.Add(btnCheckUpdate);
y += 44;

bar = new ProgressBar();
bar.Location = new Point(16, y);
bar.Size = new Size(830, 20);
page.Controls.Add(bar);
y += 30;

txtLog = new TextBox();
txtLog.Location = new Point(16, y);
txtLog.Size = new Size(830, 128);
txtLog.Multiline = true;
txtLog.ReadOnly = true;
txtLog.ScrollBars = ScrollBars.Vertical;
page.Controls.Add(txtLog);
page.Resize += delegate(object s, EventArgs e) { bar.Width = page.ClientSize.Width - 32; txtLog.Width = page.ClientSize.Width - 32; txtLog.Height = page.ClientSize.Height - txtLog.Top - 8; };
}

private Label SectionLabel(TabPage page, string text, int y)
{
Label lb = new Label();
lb.Text = text;
lb.Font = new Font(lb.Font, FontStyle.Bold);
lb.Location = new Point(16, y);
lb.Size = new Size(830, 20);
page.Controls.Add(lb);
return lb;
}

// ---------- 对比列对增删 ----------
private void AddPair()
{
Panel frame = new Panel();
frame.Size = new Size(810, 30);
frame.Location = new Point(0, pairRows.Count * 32);
Label title = new Label();
title.Text = "第" + (pairRows.Count + 1) + "对： 表1列";
title.Location = new Point(0, 5);
title.Size = new Size(110, 20);
frame.Controls.Add(title);
ComboBox cb1 = new ComboBox();
cb1.DropDownStyle = ComboBoxStyle.DropDownList;
cb1.Location = new Point(112, 2);
cb1.Size = new Size(250, 24);
cb1.Items.AddRange(headers1.ToArray());
frame.Controls.Add(cb1);
Label mid = new Label();
mid.Text = "↔ 表2列";
mid.Location = new Point(368, 5);
mid.Size = new Size(56, 20);
frame.Controls.Add(mid);
ComboBox cb2 = new ComboBox();
cb2.DropDownStyle = ComboBoxStyle.DropDownList;
cb2.Location = new Point(430, 2);
cb2.Size = new Size(250, 24);
cb2.Items.AddRange(headers2.ToArray());
frame.Controls.Add(cb2);
CheckBox cbGreedy = new CheckBox();
cbGreedy.Text = "贪心";
cbGreedy.Location = new Point(688, 4);
cbGreedy.Size = new Size(56, 20);
frame.Controls.Add(cbGreedy);
Button btnDel = new Button();
btnDel.Text = "删除";
btnDel.Location = new Point(750, 1);
btnDel.Size = new Size(56, 24);
frame.Controls.Add(btnDel);
PairRow row = new PairRow();
row.Frame = frame;
row.Title = title;
row.Cb1 = cb1;
row.Cb2 = cb2;
row.CbGreedy = cbGreedy;
btnDel.Click += delegate(object s, EventArgs e) { RemovePair(row);};
pairsPanel.Controls.Add(frame);
pairRows.Add(row);
RenumberPairs();
if (headers1.Count > 0 && cb1.Items.Count > 0)
cb1.SelectedIndex = Math.Min(pairRows.Count - 1, cb1.Items.Count - 1);
if (headers2.Count > 0 && cb2.Items.Count > 0)
cb2.SelectedIndex = Math.Min(pairRows.Count - 1, cb2.Items.Count - 1);
}

private void RemovePair(PairRow row)
{
if (pairRows.Count <= 1)
{
MessageBox.Show("至少保留 1 对对比列", "提示");
return;
}
pairsPanel.Controls.Remove(row.Frame);
pairRows.Remove(row);
for (int i = 0; i < pairRows.Count; i++)
pairRows[i].Frame.Location = new Point(0, i * 32);
RenumberPairs();
}

private void RenumberPairs()
{
for (int i = 0; i < pairRows.Count; i++)
pairRows[i].Title.Text = "第" + (i + 1) + "对： 表1列";
}

// ---------- 容差行增删 ----------
private void AddTolRow()
{
AddTolRow(10, "秒");
}

private void AddTolRow(double value, string unit)
{
Panel frame = new Panel();
frame.Size = new Size(810, 30);
frame.Location = new Point(0, tolRows.Count * 32);
Label title = new Label();
title.Text = "第" + (tolRows.Count + 1) + "个：";
title.Location = new Point(0, 5);
title.Size = new Size(60, 20);
frame.Controls.Add(title);
TextBox txt = new TextBox();
txt.Text = (value == Math.Floor(value)) ? ((long)value).ToString() : value.ToString("G", System.Globalization.CultureInfo.InvariantCulture);
txt.Location = new Point(64, 2);
txt.Size = new Size(80, 24);
frame.Controls.Add(txt);
ComboBox cb = new ComboBox();
cb.DropDownStyle = ComboBoxStyle.DropDownList;
cb.Items.AddRange(new object[] { "秒", "分钟", "小时", "天" });
cb.SelectedIndex = Math.Max(0, cb.Items.IndexOf(unit));
cb.Location = new Point(150, 1);
cb.Size = new Size(70, 24);
frame.Controls.Add(cb);
Button btnDel = new Button();
btnDel.Text = "删除";
btnDel.Location = new Point(226, 1);
btnDel.Size = new Size(56, 24);
frame.Controls.Add(btnDel);
TolRow row = new TolRow();
row.Frame = frame;
row.Title = title;
row.TxtValue = txt;
row.CbUnit = cb;
btnDel.Click += delegate(object s, EventArgs e) { RemoveTolRow(row); };
tolPanel.Controls.Add(frame);
tolRows.Add(row);
RenumberTolRows();
}

private void RemoveTolRow(TolRow row)
{
tolPanel.Controls.Remove(row.Frame);
tolRows.Remove(row);
for (int i = 0; i < tolRows.Count; i++)
tolRows[i].Frame.Location = new Point(0, i * 32);
RenumberTolRows();
}

private void RenumberTolRows()
{
for (int i = 0; i < tolRows.Count; i++)
tolRows[i].Title.Text = "第" + (i + 1) + "个：";
}

// ---------- 选择文件/文件夹 ----------
private void ModeChanged(object sender, EventArgs e)
{
txtPath.Text = "";
structurePath = "";
cachedWb = null;
cachedPath = "";
cbSheet1.Items.Clear();
cbSheet2.Items.Clear();
}

// 取当前文件的已加载工作簿（没有就加载一次并缓存；换文件、文件被改过就重新加载，旧的丢弃）
private IWorkbook GetCachedWorkbook(string path)
{
DateTime wt = File.GetLastWriteTimeUtc(path);
if (cachedWb != null && string.Equals(cachedPath, path, StringComparison.OrdinalIgnoreCase)
&& cachedWriteTime == wt)
return cachedWb;
cachedWb = ExcelMatcher.LoadWorkbookPublic(path);
cachedPath = path;
cachedWriteTime = wt;
return cachedWb;
}

private void BtnBrowse_Click(object sender, EventArgs e)
{
if (rbFolder.Checked)
{
FolderBrowserDialog dlg = new FolderBrowserDialog();
dlg.Description = "选择要批量处理的文件夹";
if (dlg.ShowDialog()!= DialogResult.OK)
return;
List<string> files = ExcelMatcher.ListBatchFiles(dlg.SelectedPath);
if (files.Count == 0)
{
MessageBox.Show("这个文件夹里没有待处理的 Excel 文件（.xlsx/.xlsm/.xls）", "提示");
return;
}
txtPath.Text = dlg.SelectedPath;
structurePath = files[0];
Log("批量模式：共 " + files.Count + " 个文件待处理，结构按第一个文件 [" +
Path.GetFileName(files[0]) + "] 来选");
LoadSheets(structurePath);
}
else
{
OpenFileDialog dlg = new OpenFileDialog();
dlg.Title = "选择 Excel 文件";
dlg.Filter = "Excel 文件|*.xlsx;*.xlsm;*.xls|所有文件|*.*";
if (dlg.ShowDialog()!= DialogResult.OK)
return;
txtPath.Text = dlg.FileName;
structurePath = dlg.FileName;
LoadSheets(dlg.FileName);
}
}

private void LoadSheets(string path)
{
List<string> names;
try
{
names = ExcelMatcher.ReadSheetNames(path);
}
catch (Exception ex)
{
MessageBox.Show("无法读取该文件：\n" + ex.Message, "打开失败",
MessageBoxButtons.OK, MessageBoxIcon.Error);
return;
}
cbSheet1.Items.Clear();
cbSheet2.Items.Clear();
foreach (string n in names)
{
cbSheet1.Items.Add(n);
cbSheet2.Items.Add(n);
}
if (names.Count >= 2)
{
cbSheet1.SelectedIndex = 0;
cbSheet2.SelectedIndex = 1;
}
else if (names.Count == 1)
{
cbSheet1.SelectedIndex = 0;
}
Log("已加载：" + Path.GetFileName(path) + "，工作表：[" + string.Join(", ", names.ToArray()) + "]");
RefreshColumns();
}

private void SheetChanged(object sender, EventArgs e)
{
// 换工作表就丢弃缓存：缓存里的工作簿可能已被上一次比对改过（追加了结果列），
// 换表后复用会算错，宁可重新加载
cachedWb = null;
cachedPath = "";
RefreshColumns();
}

private string[] HeadersOf(string sheet, bool isS1)
{
List<object> vals = ExcelMatcher.ReadHeaders(structurePath, sheet, 1);
List<string> disp = new List<string>();
for (int i = 0; i < vals.Count; i++)
{
string col = ExcelMatcher.ColumnLetter(i + 1);
string v = (vals[i] == null)? "(无表头)": vals[i].ToString();
disp.Add(col + " - " + v);
}
return disp.ToArray();
}

private void RefreshColumns()
{
if (structurePath == "" || cbSheet1.Text == "" || cbSheet2.Text == "")
return;
List<string> h1;
List<string> h2;
try
{
h1 = new List<string>(HeadersOf(cbSheet1.Text, true));
h2 = new List<string>(HeadersOf(cbSheet2.Text, false));
}
catch (Exception ex)
{
Log("读取表头失败：" + ex.Message);
return;
}
headers1 = h1;
headers2 = h2;
colMap1.Clear();
colMap2.Clear();
for (int i = 0; i < h1.Count; i++)
colMap1[h1[i]] = i + 1;
for (int i = 0; i < h2.Count; i++)
colMap2[h2[i]] = i + 1;
for (int i = 0; i < pairRows.Count; i++)
{
PairRow row = pairRows[i];
string keep1 = row.Cb1.Text;
string keep2 = row.Cb2.Text;
row.Cb1.Items.Clear();
row.Cb1.Items.AddRange(h1.ToArray());
row.Cb2.Items.Clear();
row.Cb2.Items.AddRange(h2.ToArray());
if (keep1!= "" && h1.Contains(keep1))
row.Cb1.Text = keep1;
else if (h1.Count > 0)
row.Cb1.SelectedIndex = Math.Min(i, h1.Count - 1);
if (keep2!= "" && h2.Contains(keep2))
row.Cb2.Text = keep2;
else if (h2.Count > 0)
row.Cb2.SelectedIndex = Math.Min(i, h2.Count - 1);
}
}

private void Log(string msg)
{
if (txtLog.InvokeRequired)
{
BeginInvoke(new Action<string>(Log), msg);
return;
}
txtLog.AppendText(msg + "\r\n");
}

private void SetProgress(int done, int total)
{
if (bar.InvokeRequired)
{
BeginInvoke(new Action<int, int>(SetProgress), done, total);
return;
}
bar.Maximum = Math.Max(total, 1);
bar.Value = Math.Min(done, bar.Maximum);
}

// ---------- 运行 ----------
private MatchConfig MakeCfg()
{
List<TolSetting> tols = new List<TolSetting>();
for (int i = 0; i < tolRows.Count; i++)
{
double tv;
string s = tolRows[i].TxtValue.Text.Trim();
if (!double.TryParse(s,
System.Globalization.NumberStyles.Float,
System.Globalization.CultureInfo.InvariantCulture, out tv))
{
if (!double.TryParse(s, out tv) || tv < 0)
{
MessageBox.Show("第 " + (i + 1) + " 个容差请填一个不小于 0 的数字（可带小数，如 1.5）", "提示");
return null;
}
}
if (tv < 0)
{
MessageBox.Show("第 " + (i + 1) + " 个容差请填一个不小于 0 的数字（可带小数，如 1.5）", "提示");
return null;
}
tols.Add(new TolSetting(tv, tolRows[i].CbUnit.Text));
}
double sim;
if (!double.TryParse(txtGreedySim.Text.Trim(),
System.Globalization.NumberStyles.Float,
System.Globalization.CultureInfo.InvariantCulture, out sim))
{
if (!double.TryParse(txtGreedySim.Text.Trim(), out sim) || sim < 0 || sim > 100)
{
MessageBox.Show("贪心相似度阈值请填 0 到 100 之间的数字（默认 90）", "提示");
return null;
}
}
if (sim < 0 || sim > 100)
{
MessageBox.Show("贪心相似度阈值请填 0 到 100 之间的数字（默认 90）", "提示");
return null;
}
try
{
MatchConfig cfg = new MatchConfig();
cfg.Sheet1 = cbSheet1.Text;
cfg.Sheet2 = cbSheet2.Text;
cfg.Tolerances = tols;
cfg.GreedySimThreshold = sim / 100.0;
foreach (PairRow row in pairRows)
{
int a = colMap1[row.V1];
int b = colMap2[row.V2];
cfg.KeyPairs.Add(new int[] { a, b});
cfg.KeyGreedy.Add(row.Greedy);
}
cfg.Validate();
return cfg;
}
catch
{
MessageBox.Show("请把两个工作表和每一对对比列都选好", "提示");
return null;
}
}

private void BtnReset_Click(object sender, EventArgs e)
{
ResetAll();
}

// 参数重置：全部清空，恢复到刚打开时的样子（文件、表、对比列、容差、阈值、日志、进度、缓存）
private void ResetAll()
{
txtPath.Text = "";
structurePath = "";
cachedWb = null;
cachedPath = "";
rbSingle.Checked = true;
cbSheet1.Items.Clear();
cbSheet2.Items.Clear();
cbSheet1.Text = "";
cbSheet2.Text = "";
headers1.Clear();
headers2.Clear();
colMap1.Clear();
colMap2.Clear();
foreach (PairRow row in pairRows)
pairsPanel.Controls.Remove(row.Frame);
pairRows.Clear();
AddPair();
AddPair();
foreach (TolRow row in tolRows)
tolPanel.Controls.Remove(row.Frame);
tolRows.Clear();
AddTolRow();
txtGreedySim.Text = "90";
bar.Value = 0;
txtLog.Clear();
Log("参数已重置");
}

private void BtnRun_Click(object sender, EventArgs e)
{
string target = txtPath.Text.Trim();
if (target == "")
{
MessageBox.Show("请先选择文件或文件夹", "提示");
return;
}
MatchConfig cfg = MakeCfg();
if (cfg == null)
return;
if (cfg.AllGreedy())
{
MessageBox.Show("贪心不能全勾：至少留一对不勾贪心，做关联的锚，否则贪心匹配不起作用", "提示");
return;
}
btnRun.Enabled = false;
bar.Value = 0;
if (rbFolder.Checked)
RunBatch(target, cfg);
else
RunSingle(target, cfg);
}

private void RunSingle(string path, MatchConfig cfg)
{
string outPath = ExcelMatcher.OutputPathFor(path, null);
Log("开始比对…");
Thread th = new Thread(delegate()
{
try
{
// 工作簿加载放在工作线程里（不在界面线程上卡住窗口）；同一文件只加载一次，换容差重跑直接复用
IWorkbook wb = GetCachedWorkbook(path);
MatchResult res = ExcelMatcher.RunMatch(wb, outPath, cfg,
delegate(string m) { Log(m);},
delegate(int done, int total) { SetProgress(done, total);});
string tolLines = "";
for (int i = 0; i < res.NormalRowsList.Length; i++)
tolLines += "容差" + cfg.ToleranceText(i) + "：正常 " + res.NormalRowsList[i] + " / 违规 " + res.ViolationRowsList[i] + "\n";
string msg = "比对完成！用时 " + ExcelMatcher.HumanizeDuration(res.ElapsedSeconds) +
"\n\n表1共 " + res.TotalS1 + " 行（行数不变）\n" +
"匹配上 " + res.MatchedRows + " 行\n" +
tolLines +
"无容差判断：正常 " + res.RawNormalRows + " / 违规 " + res.RawViolationRows + "\n" +
"没匹配上 " + res.UnmatchedRows + " 行（后面留空）\n\n结果文件：\n" + outPath;
BeginInvoke(new Action(delegate()
{
MessageBox.Show(msg, "完成");
}));
}
catch (Exception ex)
{
Log(ex.ToString());
BeginInvoke(new Action(delegate()
{
MessageBox.Show("比对失败，详情见下方日志", "出错",
MessageBoxButtons.OK, MessageBoxIcon.Error);
}));
}
finally
{
BeginInvoke(new Action(delegate() { btnRun.Enabled = true;}));
}
});
th.IsBackground = true;
th.Start();
}

private static string BatchTolSummary(MatchConfig cfg, int[] totN, int[] totV)
{
if (totN.Length == 0)
return "";
string s = "（";
for (int i = 0; i < totN.Length; i++)
{
if (i > 0)
s += "；";
s += "容差" + cfg.ToleranceText(i) + " 正常 " + totN[i] + " / 违规 " + totV[i];
}
return s + "）";
}

private void RunBatch(string folder, MatchConfig cfg)
{
Log("开始批量处理…");
Thread th = new Thread(delegate()
{
try
{
List<BatchRecord> records = new List<BatchRecord>();
string outDir = ExcelMatcher.RunBatchWithRecords(folder, cfg,
delegate(string m) { Log(m);},
delegate(int i, int total) { SetProgress(i, total);},
records);
int okN = 0;
int totM = 0;
int[] totN = new int[cfg.Tolerances.Count];
int[] totV = new int[cfg.Tolerances.Count];
double totT = 0;
List<string> badNames = new List<string>();
foreach (BatchRecord r in records)
{
totT += r.Elapsed;
if (r.Ok)
{
okN++;
totM += r.Result.MatchedRows;
for (int i = 0; i < totN.Length && i < r.Result.NormalRowsList.Length; i++)
{
totN[i] += r.Result.NormalRowsList[i];
totV[i] += r.Result.ViolationRowsList[i];
}
}
else
{
badNames.Add(r.File);
}
}
string msg = "批量处理完成！总用时 " + ExcelMatcher.HumanizeDuration(totT) +
"（每个文件的用时见下方日志）\n\n" +
"共 " + records.Count + " 个文件：成功 " + okN + " 个，失败 " +
(records.Count - okN) + " 个\n" +
"成功文件合计匹配 " + totM + " 行" + BatchTolSummary(cfg, totN, totV) + "\n\n结果文件夹：\n" + outDir;
if (badNames.Count > 0)
msg += "\n\n失败文件（详情见下方日志）：" + string.Join("、", badNames.ToArray());
BeginInvoke(new Action(delegate()
{
MessageBox.Show(msg, "批量完成");
}));
}
catch (Exception ex)
{
Log(ex.ToString());
BeginInvoke(new Action(delegate()
{
MessageBox.Show("批量处理失败，详情见下方日志", "出错",
MessageBoxButtons.OK, MessageBoxIcon.Error);
}));
}
finally
{
BeginInvoke(new Action(delegate() { btnRun.Enabled = true;}));
}
});
th.IsBackground = true;
th.Start();
}
}
}
