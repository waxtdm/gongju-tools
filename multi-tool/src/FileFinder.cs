// 文件查找复制（第 5 个标签页）：指定文件夹 + 文件后缀，
// 把找到的文件复制到指定路径。
// 约定：
//   - 递归查子文件夹；
//   - 后缀多个用分号、逗号或空格隔开，带不带点都行（.py / py），不区分大小写；
//   - 复制，不移动原文件；不同子文件夹里的同名文件，复制时自动加 _1、_2；
//   - 目标文件夹在源文件夹里面时，跳过目标文件夹里已有的文件（避免把刚复制的又找出来）；
//   - 某个子文件夹无权访问（如整盘搜碰到 System Volume Information）或
//     路径超长（Windows 全路径 260 字符上限）时跳过它继续搜，
//     只记一笔日志，不整单失败；只有源文件夹本身读不了才报错；
//   - 符号链接/联接点不跟进，防止死循环。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace MultiTool
{
    // ============================================================
    // 查找复制引擎（与界面无关，可直接调）
    // ============================================================
    public static class FileFinder
    {
        public class FindCopyResult
        {
            public int Found;       // 找到的文件数
            public int Copied;      // 成功复制数
            public int Renamed;     // 同名加后缀后复制数
            public int Skipped;     // 跳过数（目标文件夹里已有的）
            public int Failed;      // 复制失败数
            public List<string> FailedFiles = new List<string>();
            public int SkippedDirs; // 跳过的文件夹数（无权访问，如 System Volume Information）
            public double ElapsedSeconds;
        }

        // " .py;.js, txt py" -> {".py", ".js", ".txt"}
        public static HashSet<string> ParseExtensions(string input)
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(input)) return set;
            string[] parts = input.Split(new char[] { ';', ',', ' ', '\t', '\r', '\n' },
                StringSplitOptions.RemoveEmptyEntries);
            foreach (string p in parts)
            {
                string e = p.Trim();
                if (e.Length == 0) continue;
                if (e == "*") { set.Add("*"); continue; }
                if (!e.StartsWith(".")) e = "." + e;
                set.Add(e);
            }
            return set;
        }

        public static FindCopyResult FindAndCopy(string sourceDir, HashSet<string> extensions,
            string destDir, bool recursive, Action<string> log, Action<int, int> progress)
        {
            Stopwatch sw = Stopwatch.StartNew();
            if (!Directory.Exists(sourceDir))
                throw new Exception("源文件夹不存在：" + sourceDir);
            if (extensions == null || extensions.Count == 0)
                throw new Exception("请填写要查找的文件后缀，如 .py;.js");
            string srcFull = Path.GetFullPath(sourceDir).TrimEnd(Path.DirectorySeparatorChar,
                Path.AltDirectorySeparatorChar);
            string dstFull = Path.GetFullPath(destDir).TrimEnd(Path.DirectorySeparatorChar,
                Path.AltDirectorySeparatorChar);
            if (string.Equals(srcFull, dstFull, StringComparison.OrdinalIgnoreCase))
                throw new Exception("源文件夹与目标文件夹相同，无法复制");
            Directory.CreateDirectory(destDir);

            // 先找全，再复制（找的时候不改动任何文件）。
            // 不能用 Directory.GetFiles(..., SearchOption.AllDirectories)：
            // 整盘搜时一碰到无权访问的文件夹（如 D:\System Volume Information）
            // 就会抛 UnauthorizedAccessException、整个查找直接失败。
            // 改成自己逐层走：某个文件夹读不了就记一笔、跳过它继续搜；
            // 只有源文件夹本身读不了才算失败。
            // 符号链接/联接点（ReparsePoint）不跟进，防止死循环和重复。
            List<string> all = new List<string>();
            int skippedDirs = 0;
            Stack<string> stack = new Stack<string>();
            stack.Push(sourceDir);
            while (stack.Count > 0)
            {
                string dir = stack.Pop();
                // 注意：这里不能调 Path.GetFullPath(dir)——深层目录全路径超 260 字符时
                // 它直接抛 PathTooLongException，而且这行在 try 外面，一抛就整单失败
                // （v18 在 D 盘实测就栽在这上面）。dir 来自栈顶，源文件夹本身就是
                // sourceDir，去掉末尾斜杠直接比 srcFull 就够了。
                bool isTop = string.Equals(dir.TrimEnd(Path.DirectorySeparatorChar,
                    Path.AltDirectorySeparatorChar), srcFull,
                    StringComparison.OrdinalIgnoreCase);
                string[] files = null;
                try
                {
                    files = Directory.GetFiles(dir);
                }
                catch (Exception ex)
                {
                    if (isTop) throw new Exception("源文件夹无法读取：" + sourceDir + "（" + ex.Message + "）");
                    skippedDirs++;
                    if (log != null) log("跳过文件夹：" + dir + "（" + ex.Message + "）");
                    continue;
                }
                all.AddRange(files);
                if (!recursive) continue;
                string[] subDirs = null;
                try
                {
                    subDirs = Directory.GetDirectories(dir);
                }
                catch (Exception ex)
                {
                    skippedDirs++;
                    if (log != null) log("跳过文件夹：" + dir + "（" + ex.Message + "）");
                    continue;
                }
                foreach (string sub in subDirs)
                {
                    bool isLink = false;
                    try
                    {
                        isLink = (File.GetAttributes(sub) & FileAttributes.ReparsePoint) != 0;
                    }
                    catch (Exception)
                    {
                        // 读不到属性就按进不去处理，交给下一轮的 GetFiles 去跳过。
                    }
                    if (!isLink) stack.Push(sub);
                }
            }
            List<string> found = new List<string>();
            bool allExt = extensions.Contains("*");
            foreach (string f in all)
            {
                // 目标文件夹在源文件夹里面时，跳过目标文件夹里的文件
                // 注意：不能对 f 调 Path.GetFullPath——全路径超 260 字符时它直接抛
                // PathTooLongException，一抛就整单失败（v18 在 D 盘实测就栽在这上面）。
                // GetFiles 返回的本来就是全路径，直接拿来比就行。
                string ff = f;
                if (ff.StartsWith(dstFull + Path.DirectorySeparatorChar,
                        StringComparison.OrdinalIgnoreCase)) continue;
                string ext = Path.GetExtension(f);
                if (allExt || extensions.Contains(ext)) found.Add(f);
            }

            FindCopyResult res = new FindCopyResult();
            res.Found = found.Count;
            res.SkippedDirs = skippedDirs;
            for (int i = 0; i < found.Count; i++)
            {
                string src = found[i];
                string name = Path.GetFileName(src);
                string dst = Path.Combine(destDir, name);
                bool renamed = false;
                if (File.Exists(dst))
                {
                    string baseName = Path.GetFileNameWithoutExtension(name);
                    string ext = Path.GetExtension(name);
                    int n = 1;
                    do
                    {
                        dst = Path.Combine(destDir, baseName + "_" + n + ext);
                        n++;
                    } while (File.Exists(dst));
                    renamed = true;
                }
                try
                {
                    File.Copy(src, dst, false);
                    res.Copied++;
                    if (renamed) res.Renamed++;
                }
                catch (Exception ex)
                {
                    res.Failed++;
                    res.FailedFiles.Add(name + "（" + ex.Message + "）");
                }
                if (progress != null && (i % 50 == 0 || i == found.Count - 1))
                    progress(i + 1, found.Count);
            }

            sw.Stop();
            res.ElapsedSeconds = sw.Elapsed.TotalSeconds;
            if (log != null)
            {
                log("找完：共找到 " + res.Found + " 个文件，复制成功 " + res.Copied + " 个"
                    + (res.Renamed > 0 ? "（其中 " + res.Renamed + " 个同名，自动加了后缀）" : "")
                    + (res.Failed > 0 ? "，失败 " + res.Failed + " 个" : "")
                    + (res.SkippedDirs > 0 ? "，跳过 " + res.SkippedDirs + " 个无权访问的文件夹" : "")
                    + "，用时 " + ExcelMatcher.HumanizeDuration(res.ElapsedSeconds));
            }
            return res;
        }
    }

    // ============================================================
    // 文件查找页（界面）
    // ============================================================
    public class FileFinderPage
    {
        private TextBox txtSource;
        private CheckBox cbSubDir;
        private TextBox txtExt;
        private TextBox txtDest;
        private Button btnRun;
        private ProgressBar bar;
        private TextBox txtLog;

        public void BuildFileFinderPage(TabPage page)
        {
            Label lb1 = new Label();
            lb1.Text = "1）查找路径（源文件夹）：";
            lb1.Location = new Point(16, 16);
            lb1.Size = new Size(220, 20);
            lb1.Font = new Font(lb1.Font, FontStyle.Bold);
            page.Controls.Add(lb1);

            txtSource = new TextBox();
            txtSource.Location = new Point(16, 42);
            txtSource.Size = new Size(560, 24);
            txtSource.ReadOnly = true;
            page.Controls.Add(txtSource);

            Button btnPickSrc = new Button();
            btnPickSrc.Text = "选择文件夹";
            btnPickSrc.Location = new Point(586, 41);
            btnPickSrc.Size = new Size(110, 26);
            btnPickSrc.Click += BtnPickSrc_Click;
            page.Controls.Add(btnPickSrc);

            cbSubDir = new CheckBox();
            cbSubDir.Text = "包含子文件夹（递归查找）";
            cbSubDir.Location = new Point(16, 76);
            cbSubDir.Size = new Size(220, 22);
            cbSubDir.Checked = true;
            page.Controls.Add(cbSubDir);

            Label lb2 = new Label();
            lb2.Text = "2）要查找的文件后缀：";
            lb2.Location = new Point(16, 112);
            lb2.Size = new Size(220, 20);
            lb2.Font = new Font(lb2.Font, FontStyle.Bold);
            page.Controls.Add(lb2);

            txtExt = new TextBox();
            txtExt.Location = new Point(16, 138);
            txtExt.Size = new Size(300, 24);
            page.Controls.Add(txtExt);

            Label lbExtHint = new Label();
            lbExtHint.Text = "多个用分号、逗号或空格隔开，如 .py;.js（不带点也行，不分大小写）";
            lbExtHint.Location = new Point(330, 142);
            lbExtHint.Size = new Size(380, 20);
            lbExtHint.ForeColor = Color.Gray;
            page.Controls.Add(lbExtHint);

            Label lb3 = new Label();
            lb3.Text = "3）保存到（目标文件夹）：";
            lb3.Location = new Point(16, 178);
            lb3.Size = new Size(220, 20);
            lb3.Font = new Font(lb3.Font, FontStyle.Bold);
            page.Controls.Add(lb3);

            txtDest = new TextBox();
            txtDest.Location = new Point(16, 204);
            txtDest.Size = new Size(560, 24);
            txtDest.ReadOnly = true;
            page.Controls.Add(txtDest);

            Button btnPickDest = new Button();
            btnPickDest.Text = "选择文件夹";
            btnPickDest.Location = new Point(586, 203);
            btnPickDest.Size = new Size(110, 26);
            btnPickDest.Click += BtnPickDest_Click;
            page.Controls.Add(btnPickDest);

            btnRun = new Button();
            btnRun.Text = "开始查找并复制";
            btnRun.Location = new Point(16, 244);
            btnRun.Size = new Size(160, 34);
            btnRun.Click += BtnRun_Click;
            page.Controls.Add(btnRun);

            Label lbHint = new Label();
            lbHint.Text = "只复制，不移动原文件；同名文件自动加 _1、_2。";
            lbHint.Location = new Point(190, 254);
            lbHint.Size = new Size(500, 20);
            lbHint.ForeColor = Color.Gray;
            page.Controls.Add(lbHint);

            bar = new ProgressBar();
            bar.Location = new Point(16, 292);
            bar.Size = new Size(680, 20);
            page.Controls.Add(bar);

            Label lb4 = new Label();
            lb4.Text = "日志：";
            lb4.Location = new Point(16, 324);
            lb4.Size = new Size(60, 20);
            page.Controls.Add(lb4);

            txtLog = new TextBox();
            txtLog.Location = new Point(16, 348);
            txtLog.Size = new Size(680, 292);
            txtLog.Multiline = true;
            txtLog.ReadOnly = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            page.Controls.Add(txtLog);
            page.Resize += delegate(object s, EventArgs e) { bar.Width = page.ClientSize.Width - 32; txtLog.Width = page.ClientSize.Width - 32; txtLog.Height = page.ClientSize.Height - txtLog.Top - 8; };
        }

        private void Log(string msg)
        {
            if (txtLog.InvokeRequired)
            {
                txtLog.Invoke(new Action<string>(Log), msg);
                return;
            }
            txtLog.AppendText("[" + DateTime.Now.ToString("HH:mm:ss") + "] " + msg + "\r\n");
        }

        private void SetProgress(int cur, int total)
        {
            if (bar.InvokeRequired)
            {
                bar.Invoke(new Action<int, int>(SetProgress), cur, total);
                return;
            }
            if (total <= 0) { bar.Value = 0; return; }
            bar.Value = Math.Min(100, cur * 100 / total);
        }

        private string PickFolder()
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择文件夹";
                dlg.ShowNewFolderButton = true;
                if (dlg.ShowDialog() != DialogResult.OK) return null;
                return dlg.SelectedPath;
            }
        }

        private void BtnPickSrc_Click(object sender, EventArgs e)
        {
            string p = PickFolder();
            if (p != null) txtSource.Text = p;
        }

        private void BtnPickDest_Click(object sender, EventArgs e)
        {
            string p = PickFolder();
            if (p != null) txtDest.Text = p;
        }

        private void BtnRun_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtSource.Text) || !Directory.Exists(txtSource.Text))
            {
                MessageBox.Show("请先选择查找路径（源文件夹）。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (string.IsNullOrEmpty(txtDest.Text))
            {
                MessageBox.Show("请先选择保存到的目标文件夹。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            HashSet<string> exts = FileFinder.ParseExtensions(txtExt.Text);
            if (exts.Count == 0)
            {
                MessageBox.Show("请填写要查找的文件后缀，如 .py;.js", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string src = txtSource.Text;
            string dst = txtDest.Text;
            bool sub = cbSubDir.Checked;
            btnRun.Enabled = false;
            bar.Value = 0;
            Log("开始查找：" + src + "，后缀 " + txtExt.Text + "，保存到 " + dst
                + (sub ? "（含子文件夹）" : "（仅本文件夹）"));
            new Thread(delegate ()
            {
                try
                {
                    FileFinder.FindCopyResult res = FileFinder.FindAndCopy(src, exts, dst, sub,
                        delegate (string m) { Log(m); },
                        delegate (int cur, int total) { SetProgress(cur, total); });
                    txtLog.Invoke(new Action(delegate ()
                    {
                        bar.Value = 100;
                        btnRun.Enabled = true;
                        string msg = "完成：找到 " + res.Found + " 个文件，复制成功 " + res.Copied + " 个"
                            + (res.Renamed > 0 ? "（其中 " + res.Renamed + " 个同名，自动加了后缀）" : "")
                            + (res.Failed > 0 ? "，失败 " + res.Failed + " 个" : "")
                            + (res.SkippedDirs > 0 ? "，跳过 " + res.SkippedDirs + " 个无权访问的文件夹" : "")
                            + "。\r\n保存位置：\r\n" + dst;
                        MessageBox.Show(msg, "查找复制完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }));
                }
                catch (Exception ex)
                {
                    txtLog.Invoke(new Action(delegate ()
                    {
                        bar.Value = 0;
                        btnRun.Enabled = true;
                        Log("失败：" + ex.Message);
                        MessageBox.Show("失败：\r\n" + ex.Message, "失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }));
                }
            }).Start();
        }

    }
}
