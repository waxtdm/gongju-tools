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
using System.Text;
using System.Threading;
using System.Windows.Forms;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace MultiTool
{
    // ============================================================
    // CSV 读入（给拆表用）：编码探测 + 极简 CSV 解析 + 单元格嗅探。
    // 解析器与取数导出工具同款（引号字段内含逗号、换行、双写引号 "" 都能处理）；
    // 单元格规则与导出工具一致：超 15 位纯数字、带前导零的编号、E 形式的编号按文本写，
    // 其余能解析成数字的写数字，否则写文本（日期不嗅探，留文本）。
    // ============================================================
    public static class CsvUtil
    {
        public static bool IsCsv(string path)
        {
            return string.Equals(Path.GetExtension(path), ".csv", StringComparison.OrdinalIgnoreCase);
        }

        // 编码探测：BOM 优先；无 BOM 时先按严格 UTF-8 试解前 64KB，失败则用 GBK
        // （本机 mono 没有 GBK 码表时会回落到 UTF-8；用户 Windows 上 .NET 自带 GBK）。
        public static Encoding DetectEncoding(string path)
        {
            byte[] head;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                head = new byte[Math.Min(65536, (int)fs.Length)];
                int n = fs.Read(head, 0, head.Length);
                if (n < head.Length) Array.Resize(ref head, n);
            }
            if (head.Length >= 3 && head[0] == 0xEF && head[1] == 0xBB && head[2] == 0xBF)
                return Encoding.UTF8;
            if (head.Length >= 2 && head[0] == 0xFF && head[1] == 0xFE)
                return Encoding.Unicode;
            if (head.Length >= 2 && head[0] == 0xFE && head[1] == 0xFF)
                return Encoding.BigEndianUnicode;
            try
            {
                new UTF8Encoding(false, true).GetString(head);
                return Encoding.UTF8;
            }
            catch
            {
                try { return Encoding.GetEncoding("GBK"); }
                catch { return Encoding.UTF8; }
            }
        }

        // 极简 CSV 解析器：支持引号字段（内含逗号、换行、双写引号 ""）。
        public sealed class CsvReader : IDisposable
        {
            private readonly StreamReader sr;
            public CsvReader(StreamReader sr) { this.sr = sr; }
            public void Dispose() { sr.Dispose(); }

            // 读一条记录；到文件尾返回 null。
            public string[] ReadRecord()
            {
                List<string> fields = new List<string>();
                System.Text.StringBuilder cur = new System.Text.StringBuilder();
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

        // 读 CSV 表头（第一行）
        public static string[] ReadCsvHeaders(string csvPath)
        {
            using (StreamReader sr = new StreamReader(csvPath, DetectEncoding(csvPath), false))
            using (CsvReader reader = new CsvReader(sr))
            {
                return reader.ReadRecord();
            }
        }

        // 单元格嗅探：空 -> null；长数字/前导零/E 形式 -> 文本；能解析成数字 -> double；否则文本。
        public static object SniffValue(string s)
        {
            if (string.IsNullOrEmpty(s)) return null;
            if (IsLongDigit(s) || IsLeadingZeroDigit(s) || ContainsE(s)) return s;
            double d;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return d;
            return s;
        }

        private static bool IsLongDigit(string s)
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

        private static bool IsLeadingZeroDigit(string s)
        {
            if (s.Length <= 1) return false;
            if (s[0] != '0') return false;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] < '0' || s[i] > '9') return false;
            }
            return true;
        }

        private static bool ContainsE(string s)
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

        // 把一组行写进一张表：表头 + 数据行，值按原类型，列宽照原表（CSV 输入没有原表列宽时用默认宽度）。
        private static void WriteGroupSheet(IWorkbook wb, int[] colWidths, ISheet dstSheet,
            List<object> headers, List<List<object>> rows, int maxCol, ICellStyle dateStyle)
        {
            for (int c = 0; c < maxCol; c++)
            {
                try
                {
                    if (colWidths != null) dstSheet.SetColumnWidth(c, colWidths[c]);
                    else dstSheet.SetColumnWidth(c, 15 * 256);
                }
                catch { }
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

            int[] colWidths = new int[maxCol];
            for (int c = 0; c < maxCol; c++)
            {
                try { colWidths[c] = sheet.GetColumnWidth(c); } catch { colWidths[c] = 15 * 256; }
            }

            string baseName = Path.GetFileNameWithoutExtension(inputPath);
            string dir = Path.GetDirectoryName(inputPath) ?? ".";
            return SplitCore(headers, ReadSheetRows(sheet, lastRow, maxCol),
                indexCol1Based, multiFile, baseName, dir, colWidths, lastRow - 1, log, progress);
        }

        // CSV 拆表：流式读 CSV（不先全读进内存），按索引列分组，输出 xlsx（与 Excel 拆表同规则）。
        public static SplitResult SplitCsv(string csvPath, int indexCol1Based,
            bool multiFile, Action<string> log, Action<int, int> progress)
        {
            Encoding enc = CsvUtil.DetectEncoding(csvPath);
            using (StreamReader sr = new StreamReader(csvPath, enc, false))
            using (CsvUtil.CsvReader reader = new CsvUtil.CsvReader(sr))
            {
                string[] headerFields = reader.ReadRecord();
                if (headerFields == null || headerFields.Length == 0)
                    throw new Exception("CSV 是空的（读不到表头）");
                List<object> headers = new List<object>();
                foreach (string h in headerFields) headers.Add(h);
                if (log != null)
                    log("CSV 编码：" + enc.WebName + "，共 " + headers.Count + " 列");

                string baseName = Path.GetFileNameWithoutExtension(csvPath);
                string dir = Path.GetDirectoryName(csvPath) ?? ".";
                return SplitCore(headers, ReadCsvRows(reader), indexCol1Based,
                    multiFile, baseName, dir, null, -1, log, progress);
            }
        }

        // 从工作表逐行读值（惰性枚举，表头行不含在内）
        private static IEnumerable<List<object>> ReadSheetRows(ISheet sheet, int lastRow, int maxCol)
        {
            for (int r = 1; r <= lastRow; r++)
            {
                IRow row = sheet.GetRow(r);
                List<object> vals = new List<object>();
                for (int c = 0; c < maxCol; c++)
                    vals.Add(row == null ? null : ExcelMatcher.ReadCellValue(row.GetCell(c)));
                yield return vals;
            }
        }

        // 从 CSV 逐行读值（惰性枚举）：字段按规则嗅探成 string / double。
        private static IEnumerable<List<object>> ReadCsvRows(CsvUtil.CsvReader reader)
        {
            string[] fields;
            while ((fields = reader.ReadRecord()) != null)
            {
                List<object> vals = new List<object>();
                foreach (string f in fields) vals.Add(CsvUtil.SniffValue(f));
                yield return vals;
            }
        }

        // 核心：表头 + 数据行 -> 按索引列分组 -> 写出（单文件多表 / 多文件）。
        // rows 是惰性枚举（Excel 逐行读表、CSV 流式解析），分组时逐行消费。
        // totalRows 已知时传行数（进度条按百分比走），未知时传 -1（进度条不定模式）。
        private static SplitResult SplitCore(List<object> headers, IEnumerable<List<object>> rows,
            int indexCol1Based, bool multiFile, string baseName, string dir, int[] colWidths,
            int totalRows, Action<string> log, Action<int, int> progress)
        {
            Stopwatch sw = Stopwatch.StartNew();
            int maxCol = headers.Count;

            // 读数据行，按索引列分组（保持首次出现顺序）
            List<string> order = new List<string>();
            Dictionary<string, List<List<object>>> groups = new Dictionary<string, List<List<object>>>();
            Dictionary<string, string> displayOf = new Dictionary<string, string>();
            int emptyRows = 0;
            int idx0 = indexCol1Based - 1;
            int processed = 0;
            foreach (List<object> vals in rows)
            {
                bool allEmpty = true;
                foreach (object v in vals)
                {
                    if (v != null && !(v is string && ((string)v).Trim().Length == 0)) { allEmpty = false; break; }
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
                processed++;
                if (progress != null && processed % 200 == 0) progress(processed, totalRows);
            }
            if (progress != null) progress(processed, totalRows);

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
                    WriteGroupSheet(outWb, colWidths, dst, headers, groups[key], maxCol, dateStyle);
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
                    WriteGroupSheet(outWb, colWidths, dst, headers, groups[key], maxCol, dateStyle);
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
            lb1.Text = "1）选择要拆分的文件（Excel 或 CSV）：";
            lb1.Location = new Point(16, 16);
            lb1.Size = new Size(280, 20);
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
            if (total <= 0)
            {
                // CSV 总行数事先不知道，用不定模式（滚动条）
                bar.Style = ProgressBarStyle.Marquee;
                return;
            }
            bar.Style = ProgressBarStyle.Continuous;
            bar.Value = Math.Min(100, cur * 100 / total);
        }

        private void BtnPick_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Filter = "Excel 文件|*.xls;*.xlsx|CSV 文件|*.csv|所有文件|*.*";
                dlg.Title = "选择要拆分的文件";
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
                if (CsvUtil.IsCsv(cachedPath))
                {
                    // CSV 没有工作表，只有一张数据
                    cbSheet.Items.Add("CSV 数据");
                    cbSheet.SelectedIndex = 0;
                    return;
                }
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
                List<object> headers;
                if (CsvUtil.IsCsv(cachedPath))
                {
                    string[] h = CsvUtil.ReadCsvHeaders(cachedPath);
                    headers = new List<object>();
                    if (h != null) foreach (string s in h) headers.Add(s);
                }
                else
                {
                    headers = ExcelMatcher.ReadHeaders(cachedPath, cbSheet.SelectedItem.ToString(), 1);
                }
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
                MessageBox.Show("请先选择要拆分的文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
            bool isCsv = CsvUtil.IsCsv(path);
            btnRun.Enabled = false;
            bar.Style = ProgressBarStyle.Continuous;
            bar.Value = 0;
            Log("开始拆表：" + Path.GetFileName(path) + "，"
                + (isCsv ? "CSV 文件" : "工作表「" + sheet + "」") + "，索引列 "
                + ExcelMatcher.ColumnLetter(indexCol) + "，方式：" + (multi ? "多个文件" : "一个文件多个表"));
            new Thread(delegate ()
            {
                try
                {
                    ExcelSplitter.SplitResult res;
                    if (isCsv)
                    {
                        res = ExcelSplitter.SplitCsv(path, indexCol, multi,
                            delegate (string m) { Log(m); },
                            delegate (int cur, int total) { SetProgress(cur, total); });
                    }
                    else
                    {
                        res = ExcelSplitter.Split(path, sheet, indexCol, multi,
                            delegate (string m) { Log(m); },
                            delegate (int cur, int total) { SetProgress(cur, total); });
                    }
                    txtLog.Invoke(new Action(delegate ()
                    {
                        bar.Style = ProgressBarStyle.Continuous;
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
                        bar.Style = ProgressBarStyle.Continuous;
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
