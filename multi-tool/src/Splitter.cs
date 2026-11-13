// Excel 拆表（第 4 个标签页）：按一列的不同值把一张表拆开。
//   模式一（默认）：一个文件，多个表，表名 = 索引列的值
//   模式二：多个文件，一个值一个文件，文件名 = 索引列的值，文件里一个表，表名也是该值
// 约定（用户定的口径）：
//   - 拆表索引列自由选（下拉框，列字母 + 表头名）；
//   - 每行数据原样保留到对应新表，表头（第 1 行）每个表都保留；
//   - 每个分组内的行保持原顺序；全空行跳过不参与拆分；
//   - 表名不能含 \ / ? * [ ] :，超 31 字截断，重名自动加 _2/_3；索引列为空的行归入「空值」；
//   - 单元格值按原类型保留（文本仍是文本、数字仍是数字、日期仍是日期），列宽照原表复制。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace MultiTool
{
    // ============================================================
    // 拆表引擎（与界面无关，可直接调）
    // ============================================================
    public static class ExcelSplitter
    {
        public class SplitResult
        {
            public int TotalRows;                 // 数据行数（不含表头，全空行不计）
            public int GroupCount;
            public List<string> GroupNames = new List<string>();  // 表名（已处理过）
            public List<int> GroupRows = new List<int>();         // 每组行数
            public int EmptyRows;                 // 跳过的全空行
            public string OutputPath;             // 单文件模式：输出文件；多文件模式：输出文件夹
            public double ElapsedSeconds;
        }

        // 索引列的值转显示名（也是分组键）：文本去首尾空格+全半角折叠；
        // 数字按原样（整数不带 .0）；日期只到日（有时间才带时间）；空值返回 ""。
        private static string DisplayValue(object v)
        {
            if (v == null) return "";
            if (v is string)
            {
                string s = ((string)v).Trim();
                return ExcelMatcher.TextKey(s);
            }
            if (v is DateTime)
            {
                DateTime d = (DateTime)v;
                if (d.Hour == 0 && d.Minute == 0 && d.Second == 0)
                    return d.ToString("yyyy-MM-dd");
                return d.ToString("yyyy-MM-dd HH:mm:ss");
            }
            if (v is double)
            {
                double d = (double)v;
                if (d == Math.Truncate(d) && Math.Abs(d) < 9007199254740992.0)
                    return ((long)d).ToString(CultureInfo.InvariantCulture);
                return d.ToString(CultureInfo.InvariantCulture);
            }
            if (v is bool) return ((bool)v) ? "TRUE" : "FALSE";
            return ExcelMatcher.TextKey(v.ToString());
        }

        // 表名合法化：禁字替换、空值、超长截断、重名加后缀。
        private static string SafeSheetName(string raw, HashSet<string> used)
        {
            string name = raw ?? "";
            foreach (char c in new char[] { '\\', '/', '?', '*', '[', ']', ':' })
                name = name.Replace(c, '_');
            name = name.Trim();
            if (name.Length == 0) name = "空值";
            if (name.Length > 31) name = name.Substring(0, 31);
            string baseName = name;
            int n = 2;
            while (used.Contains(name))
            {
                string suffix = "_" + n;
                string b = baseName;
                if (b.Length + suffix.Length > 31) b = b.Substring(0, 31 - suffix.Length);
                name = b + suffix;
                n++;
            }
            used.Add(name);
            return name;
        }

        // 文件名合法化：禁字替换、空值。
        private static string SafeFileName(string raw)
        {
            string name = raw ?? "";
            foreach (char c in new char[] { '\\', '/', ':', '*', '?', '"', '<', '>', '|' })
                name = name.Replace(c, '_');
            name = name.Trim();
            if (name.Length == 0) name = "空值";
            return name;
        }

        // 把一组行写进一张表：表头 + 数据行，值按原类型，列宽照原表。
        private static void WriteGroupSheet(IWorkbook wb, ISheet srcSheet, ISheet dstSheet,
            List<object> headers, List<List<object>> rows, int maxCol, ICellStyle dateStyle)
        {
            for (int c = 0; c < maxCol; c++)
            {
                try { dstSheet.SetColumnWidth(c, srcSheet.GetColumnWidth(c)); } catch { }
            }
            IRow hr = dstSheet.CreateRow(0);
            for (int c = 0; c < headers.Count; c++)
                ExcelMatcher.SetCellValue(hr.CreateCell(c), headers[c], null);
            for (int r = 0; r < rows.Count; r++)
            {
                IRow row = dstSheet.CreateRow(r + 1);
                List<object> vals = rows[r];
                for (int c = 0; c < vals.Count; c++)
                    ExcelMatcher.SetCellValue(row.CreateCell(c), vals[c], dateStyle);
            }
        }

        public static SplitResult Split(string inputPath, string sheetName, int indexCol1Based,
            bool multiFile, Action<string> log, Action<int, int> progress)
        {
            Stopwatch sw = Stopwatch.StartNew();
            IWorkbook wb = ExcelMatcher.LoadWorkbookPublic(inputPath);
            ISheet sheet = wb.GetSheet(sheetName);
            if (sheet == null) throw new Exception("找不到工作表「" + sheetName + "」");

            int lastRow = ExcelMatcher.LastDataRow(sheet);
            int maxCol = ExcelMatcher.SheetMaxColumn(sheet);
            if (maxCol == 0) throw new Exception("工作表「" + sheetName + "」是空的");
            if (lastRow < 1) throw new Exception("工作表「" + sheetName + "」只有表头，没有数据行");

            // 表头（第 1 行）
            IRow hdrRow = sheet.GetRow(0);
            List<object> headers = new List<object>();
            for (int c = 0; c < maxCol; c++)
                headers.Add(hdrRow == null ? null : ExcelMatcher.ReadCellValue(hdrRow.GetCell(c)));

            // 读数据行，按索引列分组（保持首次出现顺序）
            List<string> order = new List<string>();
            Dictionary<string, List<List<object>>> groups = new Dictionary<string, List<List<object>>>();
            Dictionary<string, string> displayOf = new Dictionary<string, string>();
            int emptyRows = 0;
            int idx0 = indexCol1Based - 1;
            for (int r = 1; r <= lastRow; r++)
            {
                IRow row = sheet.GetRow(r);
                List<object> vals = new List<object>();
                bool allEmpty = true;
                for (int c = 0; c < maxCol; c++)
                {
                    object v = row == null ? null : ExcelMatcher.ReadCellValue(row.GetCell(c));
                    vals.Add(v);
                    if (v != null && !(v is string && ((string)v).Trim().Length == 0)) allEmpty = false;
                }
                if (allEmpty) { emptyRows++; continue; }
                object keyCell = idx0 < vals.Count ? vals[idx0] : null;
                string key = DisplayValue(keyCell);
                if (!groups.ContainsKey(key))
                {
                    groups[key] = new List<List<object>>();
                    order.Add(key);
                    displayOf[key] = key;
                }
                groups[key].Add(vals);
                if (progress != null && (r % 200 == 0 || r == lastRow)) progress(r - 1, lastRow - 1);
            }

            string baseName = Path.GetFileNameWithoutExtension(inputPath);
            string dir = Path.GetDirectoryName(inputPath) ?? ".";
            SplitResult res = new SplitResult();
            res.EmptyRows = emptyRows;

            if (!multiFile)
            {
                // 模式一：一个文件，多个表
                XSSFWorkbook outWb = new XSSFWorkbook();
                ICellStyle dateStyle = outWb.CreateCellStyle();
                dateStyle.DataFormat = outWb.CreateDataFormat().GetFormat("yyyy-mm-dd h:mm:ss");
                HashSet<string> used = new HashSet<string>();
                foreach (string key in order)
                {
                    string sheetName2 = SafeSheetName(displayOf[key], used);
                    ISheet dst = outWb.CreateSheet(sheetName2);
                    WriteGroupSheet(outWb, sheet, dst, headers, groups[key], maxCol, dateStyle);
                    res.GroupNames.Add(sheetName2);
                    res.GroupRows.Add(groups[key].Count);
                    res.TotalRows += groups[key].Count;
                }
                string outPath = Path.Combine(dir, baseName + "_拆分.xlsx");
                using (FileStream fs = new FileStream(outPath, FileMode.Create, FileAccess.Write))
                    outWb.Write(fs);
                res.OutputPath = outPath;
            }
            else
            {
                // 模式二：多个文件，一个值一个文件
                string outDir = Path.Combine(dir, baseName + "_拆分");
                Directory.CreateDirectory(outDir);
                HashSet<string> used = new HashSet<string>();
                foreach (string key in order)
                {
                    string sheetName2 = SafeSheetName(displayOf[key], used);
                    XSSFWorkbook outWb = new XSSFWorkbook();
                    ICellStyle dateStyle = outWb.CreateCellStyle();
                    dateStyle.DataFormat = outWb.CreateDataFormat().GetFormat("yyyy-mm-dd h:mm:ss");
                    ISheet dst = outWb.CreateSheet(sheetName2);
                    WriteGroupSheet(outWb, sheet, dst, headers, groups[key], maxCol, dateStyle);
                    string fileName = SafeFileName(displayOf[key]) + ".xlsx";
                    // 文件名重名（不同值处理后同名）时加后缀
                    string fp = Path.Combine(outDir, fileName);
                    int n = 2;
                    while (File.Exists(fp))
                    {
                        fp = Path.Combine(outDir, Path.GetFileNameWithoutExtension(fileName) + "_" + n + ".xlsx");
                        n++;
                    }
                    using (FileStream fs = new FileStream(fp, FileMode.Create, FileAccess.Write))
                        outWb.Write(fs);
                    res.GroupNames.Add(sheetName2);
                    res.GroupRows.Add(groups[key].Count);
                    res.TotalRows += groups[key].Count;
                }
                res.OutputPath = outDir;
            }

            sw.Stop();
            res.GroupCount = res.GroupNames.Count;
            res.ElapsedSeconds = sw.Elapsed.TotalSeconds;
            if (log != null)
            {
                log("拆完：共 " + res.TotalRows + " 行，拆成 " + res.GroupCount + " 个"
                    + (multiFile ? "文件" : "表") + "，用时 " + ExcelMatcher.HumanizeDuration(res.ElapsedSeconds));
                if (emptyRows > 0) log("（跳过全空行 " + emptyRows + " 行）");
            }
            return res;
        }
    }

    // ============================================================
    // 拆表页（界面）
    // ============================================================
    public class SplitToolPage
    {
        private TextBox txtPath;
        private ComboBox cbSheet;
        private ComboBox cbIndex;
        private RadioButton rbSingle;
        private RadioButton rbMulti;
        private Button btnRun;
        private ProgressBar bar;
        private TextBox txtLog;
        private string cachedPath = "";

        public void BuildSplitPage(TabPage page)
        {
            Label lb1 = new Label();
            lb1.Text = "1）选择要拆分的 Excel 文件：";
            lb1.Location = new Point(16, 16);
            lb1.Size = new Size(220, 20);
            lb1.Font = new Font(lb1.Font, FontStyle.Bold);
            page.Controls.Add(lb1);

            txtPath = new TextBox();
            txtPath.Location = new Point(16, 42);
            txtPath.Size = new Size(560, 24);
            txtPath.ReadOnly = true;
            page.Controls.Add(txtPath);

            Button btnPick = new Button();
            btnPick.Text = "选择文件";
            btnPick.Location = new Point(586, 41);
            btnPick.Size = new Size(110, 26);
            btnPick.Click += BtnPick_Click;
            page.Controls.Add(btnPick);

            Label lb2 = new Label();
            lb2.Text = "2）选择工作表和拆表索引列：";
            lb2.Location = new Point(16, 82);
            lb2.Size = new Size(220, 20);
            lb2.Font = new Font(lb2.Font, FontStyle.Bold);
            page.Controls.Add(lb2);

            Label lbSheet = new Label();
            lbSheet.Text = "工作表：";
            lbSheet.Location = new Point(16, 112);
            lbSheet.Size = new Size(70, 20);
            page.Controls.Add(lbSheet);

            cbSheet = new ComboBox();
            cbSheet.DropDownStyle = ComboBoxStyle.DropDownList;
            cbSheet.Location = new Point(90, 108);
            cbSheet.Size = new Size(200, 24);
            cbSheet.SelectedIndexChanged += CbSheet_SelectedIndexChanged;
            page.Controls.Add(cbSheet);

            Label lbIndex = new Label();
            lbIndex.Text = "拆表索引列：";
            lbIndex.Location = new Point(310, 112);
            lbIndex.Size = new Size(90, 20);
            page.Controls.Add(lbIndex);

            cbIndex = new ComboBox();
            cbIndex.DropDownStyle = ComboBoxStyle.DropDownList;
            cbIndex.Location = new Point(404, 108);
            cbIndex.Size = new Size(290, 24);
            page.Controls.Add(cbIndex);

            Label lb3 = new Label();
            lb3.Text = "3）拆分方式：";
            lb3.Location = new Point(16, 152);
            lb3.Size = new Size(220, 20);
            lb3.Font = new Font(lb3.Font, FontStyle.Bold);
            page.Controls.Add(lb3);

            rbSingle = new RadioButton();
            rbSingle.Text = "一个文件，多个表（表名 = 索引列的值）";
            rbSingle.Location = new Point(16, 178);
            rbSingle.Size = new Size(320, 22);
            rbSingle.Checked = true;
            page.Controls.Add(rbSingle);

            rbMulti = new RadioButton();
            rbMulti.Text = "多个文件（一个值一个文件，文件名 = 索引列的值）";
            rbMulti.Location = new Point(350, 178);
            rbMulti.Size = new Size(360, 22);
            page.Controls.Add(rbMulti);

            btnRun = new Button();
            btnRun.Text = "开始拆表";
            btnRun.Location = new Point(16, 216);
            btnRun.Size = new Size(140, 34);
            btnRun.Click += BtnRun_Click;
            page.Controls.Add(btnRun);

            Label lbHint = new Label();
            lbHint.Text = "每个新表都保留表头和全部列，分组内行顺序不变；表名不能含 \\ / ? * [ ] :，超 31 字自动截断。";
            lbHint.Location = new Point(170, 226);
            lbHint.Size = new Size(540, 20);
            lbHint.ForeColor = Color.Gray;
            page.Controls.Add(lbHint);

            bar = new ProgressBar();
            bar.Location = new Point(16, 264);
            bar.Size = new Size(680, 20);
            page.Controls.Add(bar);

            Label lb4 = new Label();
            lb4.Text = "日志：";
            lb4.Location = new Point(16, 296);
            lb4.Size = new Size(60, 20);
            page.Controls.Add(lb4);

            txtLog = new TextBox();
            txtLog.Location = new Point(16, 320);
            txtLog.Size = new Size(680, 320);
            txtLog.Multiline = true;
            txtLog.ReadOnly = true;
            txtLog.ScrollBars = ScrollBars.Vertical;
            page.Controls.Add(txtLog);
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

        private void BtnPick_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Filter = "Excel 文件|*.xls;*.xlsx|所有文件|*.*";
                dlg.Title = "选择要拆分的 Excel 文件";
                if (dlg.ShowDialog() != DialogResult.OK) return;
                txtPath.Text = dlg.FileName;
                cachedPath = dlg.FileName;
                LoadSheets();
            }
        }

        private void LoadSheets()
        {
            cbSheet.Items.Clear();
            cbIndex.Items.Clear();
            try
            {
                List<string> names = ExcelMatcher.ReadSheetNames(cachedPath);
                foreach (string n in names) cbSheet.Items.Add(n);
                if (cbSheet.Items.Count > 0) cbSheet.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                Log("读工作表失败：" + ex.Message);
            }
        }

        private void CbSheet_SelectedIndexChanged(object sender, EventArgs e)
        {
            cbIndex.Items.Clear();
            if (cbSheet.SelectedItem == null) return;
            try
            {
                List<object> headers = ExcelMatcher.ReadHeaders(cachedPath, cbSheet.SelectedItem.ToString(), 1);
                for (int i = 0; i < headers.Count; i++)
                {
                    string h = headers[i] == null ? "" : headers[i].ToString().Trim();
                    string colLetter = ExcelMatcher.ColumnLetter(i + 1);
                    cbIndex.Items.Add(colLetter + " - " + (h.Length == 0 ? "（空表头）" : h));
                }
                if (cbIndex.Items.Count > 0) cbIndex.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                Log("读表头失败：" + ex.Message);
            }
        }

        private void BtnRun_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(cachedPath) || !File.Exists(cachedPath))
            {
                MessageBox.Show("请先选择要拆分的 Excel 文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (cbSheet.SelectedItem == null || cbIndex.SelectedIndex < 0)
            {
                MessageBox.Show("请先选择工作表和拆表索引列。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string path = cachedPath;
            string sheet = cbSheet.SelectedItem.ToString();
            int indexCol = cbIndex.SelectedIndex + 1;
            bool multi = rbMulti.Checked;
            btnRun.Enabled = false;
            bar.Value = 0;
            Log("开始拆表：" + Path.GetFileName(path) + "，工作表「" + sheet + "」，索引列 "
                + ExcelMatcher.ColumnLetter(indexCol) + "，方式：" + (multi ? "多个文件" : "一个文件多个表"));
            new Thread(delegate ()
            {
                try
                {
                    ExcelSplitter.SplitResult res = ExcelSplitter.Split(path, sheet, indexCol, multi,
                        delegate (string m) { Log(m); },
                        delegate (int cur, int total) { SetProgress(cur, total); });
                    txtLog.Invoke(new Action(delegate ()
                    {
                        bar.Value = 100;
                        btnRun.Enabled = true;
                        string msg = "拆表完成：共 " + res.TotalRows + " 行，拆成 " + res.GroupCount
                            + " 个" + (multi ? "文件" : "表") + "。\r\n输出位置：\r\n" + res.OutputPath;
                        MessageBox.Show(msg, "拆表完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }));
                }
                catch (Exception ex)
                {
                    txtLog.Invoke(new Action(delegate ()
                    {
                        bar.Value = 0;
                        btnRun.Enabled = true;
                        Log("拆表失败：" + ex.Message);
                        MessageBox.Show("拆表失败：\r\n" + ex.Message, "拆表失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }));
                }
            }).Start();
        }
    }
}
