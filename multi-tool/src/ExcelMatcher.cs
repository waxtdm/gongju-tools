// Excel 双表比对引擎 (C# 版，与 Python V5 规则 1:1)
// ------------------------------------------------------------
// 规则（与 matcher.py 完全一致，只换实现语言）：
// 1) 关联：文本列精准相等 + 日期时间列只取年月日（时分秒不参与关联）。
// 2) 两列判断：判断结果（容差X）= 表2时间 <= 表1时间+容差 ? 正常 : 违规；
//    判断结果（无容差）= 只看先后，表2晚于表1即违规。没匹配上两列都留空。
// 3) 表1行数不变；同名同日多条取完整时间差最小一条；
//    1对多只取这一条，表2同一条记录可被表1多行重复引用。
// 4) .xls 老格式也能读（只搬数据值，样式不搬，输出统一 .xlsx）；
//    每个文件的处理耗时会记入结果与日志。
// 5) 输出时表2整行原格式（样式+列宽）逐格复制追加到表1末列之后。
//
// 注意：.xlsx/.xlsm 输入时直接在原工作簿上改、另存，不改原文件；
// .xls 输入时先转成新 xlsx 工作簿（只搬数据值，样式不搬），与 Python 版一致。
// 编译：只用 .NET Framework 自带程序集 + NPOI（读/写 Excel）。

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using ICSharpCode.SharpZipLib.Zip;
using NPOI.HSSF.UserModel;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace MultiTool
{
    // ---------- 配置 ----------
    public class MatchConfig
    {
        public string Sheet1;
        public string Sheet2;
        public List<int[]> KeyPairs = new List<int[]>(); // 每对 {表1列号, 表2列号}，列号从 1 开始
        public int HeaderRow = 1;
        public double TimeValue = 10;    // 判断用的容差数值，可带小数
        public string TimeUnit = "秒";   // 秒/分钟/小时/天

        public double ToleranceSeconds
        {
            get
            {
                double unit;
                switch ((TimeUnit ?? "").Trim())
                {
                    case "秒": unit = 1; break;
                    case "分钟": unit = 60; break;
                    case "分": unit = 60; break;
                    case "小时": unit = 3600; break;
                    case "天": unit = 86400; break;
                    default: throw new Exception("时间单位不支持：" + TimeUnit + "（可用：秒/分钟/小时/天）");
                }
                return TimeValue * unit;
            }
        }

        public string ToleranceText()
        {
            string v;
            if (TimeValue == Math.Floor(TimeValue))
                v = ((long)TimeValue).ToString(CultureInfo.InvariantCulture);
            else
                v = TimeValue.ToString("G", CultureInfo.InvariantCulture);
            return v + TimeUnit;
        }

        public void Validate()
        {
            if (KeyPairs == null || KeyPairs.Count == 0)
                throw new Exception("至少要指定 1 对对比列");
            if (TimeValue < 0)
                throw new Exception("时间容差不能为负");
            double t = ToleranceSeconds;
        }
    }

    public class MatchResult
    {
        public int TotalS1;
        public int MatchedRows;
        public int UnmatchedRows;
        public int NormalRows;       // 带容差判断：正常行数
        public int ViolationRows;    // 带容差判断：违规行数
        public int RawNormalRows;    // 无容差判断：正常行数
        public int RawViolationRows; // 无容差判断：违规行数
        public double ElapsedSeconds;
    }

    public class BatchRecord
    {
        public string File;
        public bool Ok;
        public MatchResult Result;
        public string Error = "";
        public double Elapsed;
    }

    public static class ExcelMatcher
    {
        // ---------- 日期时间解析（与 Python parse_datetime 逐条对应） ----------
        private static readonly string[] DtFormats = new string[]
        {
            "yyyy-MM-dd HH:mm:ss", "yyyy/MM/dd HH:mm:ss", "yyyy.MM.dd HH:mm:ss",
            "yyyy-MM-dd HH:mm", "yyyy/MM/dd HH:mm", "yyyy.MM.dd HH:mm",
            "yyyy-MM-ddTHH:mm:ss", "yyyy年M月d日 HH:mm:ss", "yyyy年M月d日 HH:mm",
            "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd", "yyyy年M月d日",
            "yyyy-M-d HH:mm:ss", "yyyy/M/d HH:mm:ss", "yyyy.M.d HH:mm:ss",
            "yyyy-M-d HH:mm", "yyyy/M/d HH:mm", "yyyy.M.d HH:mm",
            "yyyy-M-d", "yyyy/M/d", "yyyy.M.d", "yyyy年M月d日",
        };

        private static readonly Regex Re8Digits = new Regex(@"^\d{8}$");
        private static readonly Regex ReTimeOnly = new Regex(@"^\d{1,2}:\d{2}(:\d{2})?$");

        // 与 Python parse_datetime 行为一致：解析不出返回 null（用 DateTime? 表示）。
        public static DateTime? ParseDateTime(object value)
        {
            if (value == null)
                return null;
            if (value is DateTime)
                return (DateTime)value;
            if (value is bool)
                return null;
            if (value is double)
            {
                double d = (double)value;
                if (d >= 20000 && d <= 60000)  // Excel 日期时间序列号
                    return new DateTime(1899, 12, 30).AddDays(d);
                if (d >= 0 && d < 1)            // Excel 纯时间序列号（小数部分）
                    return new DateTime(2000, 1, 1).AddDays(d);
                return null;
            }
            if (value is int)
            {
                double d = (int)value;
                if (d >= 20000 && d <= 60000)
                    return new DateTime(1899, 12, 30).AddDays(d);
                return null;
            }
            if (value is string)
            {
                string s = ((string)value).Trim();
                if (s.Length == 0)
                    return null;
                if (Re8Digits.IsMatch(s))
                {
                    DateTime d8;
                    if (DateTime.TryParseExact(s, "yyyyMMdd", CultureInfo.InvariantCulture,
                            DateTimeStyles.None, out d8))
                        return d8;
                    return null;
                }
                if (ReTimeOnly.IsMatch(s))  // 只有时间 19:15 / 19:15:26
                {
                    DateTime t;
                    int colonCount = 0;
                    foreach (char c in s) if (c == ':') colonCount++;
                    string fmt = (colonCount == 2) ? "H:mm:ss" : "H:mm";
                    if (DateTime.TryParseExact(s, fmt, CultureInfo.InvariantCulture,
                            DateTimeStyles.None, out t))
                        return new DateTime(2000, 1, 1, t.Hour, t.Minute, t.Second);
                    return null;
                }
                DateTime dt;
                if (DateTime.TryParseExact(s, DtFormats, CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out dt))
                    return new DateTime(dt.Ticks, DateTimeKind.Unspecified);
                DateTimeOffset dto;
                if (DateTimeOffset.TryParse(s, CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out dto))
                    return new DateTime(dto.DateTime.Ticks, DateTimeKind.Unspecified);
                return null;
            }
            return null;
        }

        // ---------- 文本精准相等（与 Python text_key 一致） ----------
        public static string TextKey(object value)
        {
            if (value == null)
                return "";
            if (value is bool)
                return value.ToString();
            if (value is double)
            {
                double d = (double)value;
                if (d == Math.Floor(d) && d >= -9007199254740992.0 && d <= 9007199254740992.0)
                    return ((long)d).ToString(CultureInfo.InvariantCulture);
                return d.ToString("R", CultureInfo.InvariantCulture);
            }
            if (value is int)
                return ((int)value).ToString(CultureInfo.InvariantCulture);
            if (value is DateTime)
                return ((DateTime)value).ToString("o", CultureInfo.InvariantCulture);
            string s = value.ToString().Trim();
            return FullToHalf(s);
        }

        // 全角转半角：与 Python 的 _FULLWIDTH 翻译表一致
        // （全角数字/大写/小写/全角空格 -> 半角）
        private static string FullToHalf(string s)
        {
            if (s == null)
                return "";
            StringBuilder sb = new StringBuilder(s.Length);
            foreach (char c in s)
            {
                if (c == '\u3000')
                    sb.Append(' ');
                else if (c >= '\uff01' && c <= '\uff5e')
                    sb.Append((char)(c - 0xfee0));
                else
                    sb.Append(c);
            }
            return sb.ToString();
        }

        public static string HumanizeDuration(double sec)
        {
            if (sec < 60)
                return sec.ToString("F1", CultureInfo.InvariantCulture) + " 秒";
            int total = (int)Math.Round(sec);
            int m = total / 60;
            int s = total % 60;
            if (s == 0)
                return m.ToString(CultureInfo.InvariantCulture) + " 分钟";
            return m.ToString(CultureInfo.InvariantCulture) + " 分 " +
                s.ToString(CultureInfo.InvariantCulture) + " 秒";
        }

        // ---------- 读单元格值（统一成 object：null / string / double / bool / DateTime） ----------
        // 与 openpyxl 的取值对应：日期格式的数字格读成 DateTime，纯时间格读成 2000-01-01 的时间，
        // 公式格读成公式字符串（openpyxl 不带 data_only 时也是公式字符串）。
        public static object ReadCellValue(ICell cell)
        {
            if (cell == null)
                return null;
            switch (cell.CellType)
            {
                case CellType.Blank:
                    return null;
                case CellType.String:
                    return cell.StringCellValue;
                case CellType.Boolean:
                    return cell.BooleanCellValue;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell))
                    {
                        double serial = cell.NumericCellValue;
                        if (serial >= 0 && serial < 1)
                        {
                            // 纯时间格：openpyxl 读成 time 对象，Python 再挂到 2000-01-01
                            DateTime t = cell.DateCellValue;
                            return new DateTime(2000, 1, 1, t.Hour, t.Minute, t.Second);
                        }
                        return cell.DateCellValue;
                    }
                    return cell.NumericCellValue;
                case CellType.Formula:
                    return "=" + cell.CellFormula;
                case CellType.Error:
                    return ErrorEval.GetText(cell.ErrorCellValue);
                default:
                    return cell.ToString();
            }
        }

        private static void SetCellValue(ICell cell, object value, ICellStyle dateStyle = null)
        {
            if (value == null)
            {
                cell.SetCellType(CellType.Blank);
                return;
            }
            if (value is string)
            {
                cell.SetCellValue((string)value);
                return;
            }
            if (value is bool)
            {
                cell.SetCellValue((bool)value);
                return;
            }
            if (value is double)
            {
                cell.SetCellValue((double)value);
                return;
            }
            if (value is int)
            {
                cell.SetCellValue((int)value);
                return;
            }
            if (value is DateTime)
            {
                cell.SetCellValue((DateTime)value);
                // NPOI 写 DateTime 不自动带日期格式，不加这一步 Excel 里会显示成 45658.35 这样的序列号；
                // 调用方在 .xls 转换时传入 dateStyle（与 Python openpyxl 自动格式一致）
                if (dateStyle != null)
                    cell.CellStyle = dateStyle;
                return;
            }
            cell.SetCellValue(value.ToString());
        }

        // ---------- 读文件 ----------
        public static bool IsXls(string path)
        {
            return path.ToLowerInvariant().EndsWith(".xls");
        }

        // .xls 转新 xlsx 工作簿：只搬数据值（含日期），样式不搬（与 Python _convert_xls 一致）
        private static IWorkbook ConvertXls(string path)
        {
            IWorkbook src;
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                src = new HSSFWorkbook(fs);
            }
            XSSFWorkbook wb = new XSSFWorkbook();
            // 日期格专用样式：NPOI 写 DateTime 不自动带格式，没有它日期在 Excel 里显示成序列号
            ICellStyle dateStyle = wb.CreateCellStyle();
            dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("yyyy-mm-dd h:mm:ss");
            // 默认字体颜色改成 theme 1（与 openpyxl 新建工作簿的默认字体一致，
            // 否则 NPOI 默认写 indexed 8，openpyxl 读出来颜色类型不同；显示上都是黑色）
            try
            {
                XSSFFont defFont = wb.GetFontAt(0) as XSSFFont;
                if (defFont != null)
                {
                    CT_Font dct = defFont.GetCTFont();
                    dct.color.Clear();
                    CT_Color cc = new CT_Color();
                    cc.theme = 1;
                    dct.color.Add(cc);
                }
            }
            catch
            {
                // 修不成就算了，只影响字体颜色的底层写法，不影响显示
            }
            for (int si = 0; si < src.NumberOfSheets; si++)
            {
                ISheet sh = src.GetSheetAt(si);
                ISheet ws = wb.CreateSheet(sh.SheetName);
                for (int r = sh.FirstRowNum; r <= sh.LastRowNum; r++)
                {
                    IRow row = sh.GetRow(r);
                    if (row == null)
                        continue;
                    IRow nrow = ws.CreateRow(r);
                    for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
                    {
                        if (c < 0)
                            continue;
                        ICell cell = row.GetCell(c);
                        object v = ReadCellValue(cell);
                        if (v == null)
                            continue;
                        SetCellValue(nrow.CreateCell(c), v, dateStyle);
                    }
                }
            }
            if (wb.NumberOfSheets == 0)
                wb.CreateSheet("Sheet1");
            return wb;
        }

        // .xlsx/.xlsm 直接 new XSSFWorkbook（不用 WorkbookFactory.Create 做格式探测，
        // 探测本身不慢，但直接构造更明确；.xls 仍走 ConvertXls 转新工作簿）
        private static IWorkbook LoadWorkbook(string path)
        {
            if (IsXls(path))
                return ConvertXls(path);
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                return new XSSFWorkbook(fs);
            }
        }

        // 给界面用：公开加载一次工作簿（供 MainForm 缓存复用，比对完不重复解析）
        public static IWorkbook LoadWorkbookPublic(string path)
        {
            return LoadWorkbook(path);
        }

        // ---------- 流式读 .xlsx/.xlsm 的表名与表头（不全量解析工作簿） ----------
        // 用 SharpZipLib（NPOI 自带，已内嵌进 EXE）直接读 zip 里的 workbook.xml /
        // 对应 sheet 的 XML，只读到表头行就停；共享字符串只按需取。
        // .xls 走老路全量解析（BIFF 解析本身很快）。
        // 返回值与原来全量解析版一致：表名按 workbook.xml 里的顺序；
        // 表头是原始值列表（字符串/数字/布尔/日期时间，空字符串按 null 算）。

        private class XlsxSheetEntry
        {
            public string Name;
            public string Target; // 如 xl/worksheets/sheet1.xml
        }

        private static ZipEntry FindZipEntry(ZipFile zf, string name)
        {
            ZipEntry e = zf.GetEntry(name);
            if (e != null)
                return e;
            foreach (ZipEntry en in zf)
            {
                if (string.Equals(en.Name, name, StringComparison.OrdinalIgnoreCase))
                    return en;
            }
            return null;
        }

        // workbook.xml 里的 sheet 顺序 + workbook.xml.rels 里的 rId->目标映射
        private static List<XlsxSheetEntry> ReadXlsxSheetMap(ZipFile zf)
        {
            Dictionary<string, string> rels = new Dictionary<string, string>();
            ZipEntry relsEntry = FindZipEntry(zf, "xl/_rels/workbook.xml.rels");
            if (relsEntry != null)
            {
                using (Stream s = zf.GetInputStream(relsEntry))
                using (XmlReader r = XmlReader.Create(s))
                {
                    while (r.Read())
                    {
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "Relationship")
                        {
                            string id = r.GetAttribute("Id");
                            string target = r.GetAttribute("Target");
                            if (id != null && target != null)
                                rels[id] = target;
                        }
                    }
                }
            }
            List<XlsxSheetEntry> list = new List<XlsxSheetEntry>();
            ZipEntry wbEntry = FindZipEntry(zf, "xl/workbook.xml");
            if (wbEntry == null)
                throw new Exception("不是有效的 .xlsx 文件：找不到 xl/workbook.xml");
            using (Stream s = zf.GetInputStream(wbEntry))
            using (XmlReader r = XmlReader.Create(s))
            {
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "sheet")
                    {
                        string name = r.GetAttribute("name");
                        string rid = r.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                        string target = null;
                        if (rid != null)
                            rels.TryGetValue(rid, out target);
                        if (target != null)
                        {
                            if (target.StartsWith("/"))
                                target = target.Substring(1);
                            else if (!target.StartsWith("xl/"))
                                target = "xl/" + target;
                        }
                        list.Add(new XlsxSheetEntry { Name = name, Target = target });
                    }
                }
            }
            return list;
        }

        // 列引用 "C1" -> 0-based 列号（无引用时返回 -1，调用方按顺序补）
        private static int ColumnIndexFromRef(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef))
                return -1;
            int col = 0;
            bool any = false;
            foreach (char c in cellRef)
            {
                if (c >= 'A' && c <= 'Z') { col = col * 26 + (c - 'A' + 1); any = true; }
                else if (c >= 'a' && c <= 'z') { col = col * 26 + (c - 'a' + 1); any = true; }
                else break;
            }
            return any ? col - 1 : -1;
        }

        private class RawCell
        {
            public int Col;       // 0-based
            public string Kind;   // "s" 共享字符串 / "inline" / "str" / "n" / "b" / "e" / "formula" / "blank"
            public string Text;
            public int SharedIdx = -1;
            public int StyleIdx = 0;
        }

        // 读一个 <c> 元素（调用时 r 停在 <c> 开始元素上，返回时停在 </c> 上）
        private static RawCell ParseCellXml(XmlReader r)
        {
            RawCell cell = new RawCell();
            cell.Col = ColumnIndexFromRef(r.GetAttribute("r"));
            string t = r.GetAttribute("t");
            int si = 0;
            int.TryParse(r.GetAttribute("s"), out si);
            cell.StyleIdx = si;
            if (r.IsEmptyElement)
            {
                cell.Kind = "blank";
                return cell;
            }
            int depth = r.Depth;
            string formula = null;
            // 注意：ReadElementContentAsString() 读完会把指针停在子元素结束标记之后
            // （例如读完 <v> 后指针在 </c> 上），所以不能用 while (r.Read()) 先读再判——
            // 下一次 Read() 会直接跳过 </c>，把后面整行甚至整表都吞进这一个格子。
            // 这里改成先判断当前节点、再 Read() 的循环（每次循环要么推进指针、要么退出）。
            while (true)
            {
                if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "c" && r.Depth == depth)
                    break;
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "v")
                {
                    string v = r.ReadElementContentAsString();
                    if (t == "s")
                    {
                        int idx;
                        if (int.TryParse(v, out idx)) { cell.Kind = "s"; cell.SharedIdx = idx; }
                        else cell.Kind = "blank";
                    }
                    else if (t == "str") { cell.Kind = "str"; cell.Text = v; }
                    else if (t == "b") { cell.Kind = "b"; cell.Text = v; }
                    else if (t == "e") { cell.Kind = "e"; cell.Text = v; }
                    else { cell.Kind = "n"; cell.Text = v; }
                }
                else if (r.NodeType == XmlNodeType.Element && r.LocalName == "is")
                {
                    if (r.IsEmptyElement)
                    {
                        cell.Kind = "inline";
                        cell.Text = "";
                    }
                    else
                    {
                        StringBuilder sb = new StringBuilder();
                        int isDepth = r.Depth;
                        while (true)
                        {
                            if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "is" && r.Depth == isDepth)
                                break;
                            if (r.NodeType == XmlNodeType.Element && r.LocalName == "t")
                                sb.Append(r.ReadElementContentAsString());
                            else if (!r.Read())
                                break;
                        }
                        cell.Kind = "inline";
                        cell.Text = sb.ToString();
                    }
                }
                else if (r.NodeType == XmlNodeType.Element && r.LocalName == "f")
                {
                    formula = r.ReadElementContentAsString();
                }
                else if (!r.Read())
                {
                    break;
                }
            }
            if (cell.Kind == null)
            {
                if (formula != null) { cell.Kind = "formula"; cell.Text = formula; }
                else cell.Kind = "blank";
            }
            return cell;
        }

        // 读目标行的全部格子（调用时 r 停在 <row> 开始元素上）
        private static List<RawCell> ParseRowCellsXml(XmlReader r)
        {
            List<RawCell> cells = new List<RawCell>();
            if (r.IsEmptyElement)
                return cells;
            int depth = r.Depth;
            int nextCol = 0;
            while (r.Read())
            {
                if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "row" && r.Depth == depth)
                    break;
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "c")
                {
                    RawCell cell = ParseCellXml(r);
                    if (cell.Col < 0)
                        cell.Col = nextCol;
                    nextCol = cell.Col + 1;
                    cells.Add(cell);
                }
            }
            return cells;
        }

        // styles.xml：style 序号 -> numFmtId；自定义格式 numFmtId -> formatCode
        private static void ReadStylesXml(ZipFile zf, out Dictionary<int, int> styleNumFmt,
            out Dictionary<int, string> customFmts)
        {
            styleNumFmt = new Dictionary<int, int>();
            customFmts = new Dictionary<int, string>();
            ZipEntry st = FindZipEntry(zf, "xl/styles.xml");
            if (st == null)
                return;
            using (Stream s = zf.GetInputStream(st))
            using (XmlReader r = XmlReader.Create(s))
            {
                bool inNumFmts = false;
                bool inCellXfs = false;
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "numFmts") inNumFmts = true;
                    else if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "numFmts") inNumFmts = false;
                    else if (r.NodeType == XmlNodeType.Element && r.LocalName == "cellXfs") inCellXfs = true;
                    else if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "cellXfs") inCellXfs = false;
                    else if (r.NodeType == XmlNodeType.Element && r.LocalName == "numFmt" && inNumFmts)
                    {
                        int id;
                        string code = r.GetAttribute("formatCode");
                        if (int.TryParse(r.GetAttribute("numFmtId"), out id) && code != null)
                            customFmts[id] = code;
                    }
                    else if (r.NodeType == XmlNodeType.Element && r.LocalName == "xf" && inCellXfs)
                    {
                        int id = 0;
                        int.TryParse(r.GetAttribute("numFmtId"), out id);
                        styleNumFmt[styleNumFmt.Count] = id;
                    }
                }
            }
        }

        // 自定义数字格式里是否含日期时间记号（去掉引号段和 [...] 段后再看 y/m/d/h/s）
        private static bool FormatHasDateTokens(string code)
        {
            StringBuilder sb = new StringBuilder();
            bool inQuote = false;
            bool inBracket = false;
            foreach (char c in code)
            {
                if (c == '"') { inQuote = !inQuote; continue; }
                if (c == '[') { inBracket = true; continue; }
                if (c == ']') { inBracket = false; continue; }
                if (inQuote || inBracket) continue;
                sb.Append(c);
            }
            string s = sb.ToString().ToLowerInvariant();
            return s.IndexOf('y') >= 0 || s.IndexOf('m') >= 0 || s.IndexOf('d') >= 0 ||
                s.IndexOf('h') >= 0 || s.IndexOf('s') >= 0;
        }

        private static bool IsDateStyle(int styleIdx, Dictionary<int, int> styleNumFmt,
            Dictionary<int, string> customFmts)
        {
            int fmtId;
            if (!styleNumFmt.TryGetValue(styleIdx, out fmtId))
                return false;
            if (fmtId >= 164)
            {
                string code;
                if (customFmts.TryGetValue(fmtId, out code))
                    return FormatHasDateTokens(code);
                return false;
            }
            switch (fmtId)
            {
                case 14: case 15: case 16: case 17: case 18: case 19: case 20: case 21: case 22:
                case 27: case 28: case 29: case 30: case 31: case 32: case 33: case 34: case 35: case 36:
                case 45: case 46: case 47: case 50: case 57:
                    return true;
                default:
                    return false;
            }
        }

        // 流式读共享字符串表，只取需要的下标（读到最大下标就停）
        private static Dictionary<int, string> ReadSharedStrings(ZipFile zf, HashSet<int> wanted)
        {
            Dictionary<int, string> dict = new Dictionary<int, string>();
            if (wanted.Count == 0)
                return dict;
            ZipEntry ssEntry = FindZipEntry(zf, "xl/sharedStrings.xml");
            if (ssEntry == null)
                return dict;
            int maxWant = -1;
            foreach (int i in wanted)
                if (i > maxWant) maxWant = i;
            int idx = -1;
            using (Stream s = zf.GetInputStream(ssEntry))
            using (XmlReader r = XmlReader.Create(s))
            {
                while (r.Read())
                {
                    if (r.NodeType == XmlNodeType.Element && r.LocalName == "si")
                    {
                        idx++;
                        if (idx > maxWant)
                            break;
                        if (!wanted.Contains(idx))
                        {
                            if (!r.IsEmptyElement)
                            {
                                // 注意：不能用 r.Skip()——Skip() 会把指针停在下一个兄弟节点
                                // （即下一个 <si> 的开始标记）上，外层 while (r.Read()) 再读一次
                                // 就直接越过它，导致 idx 漏计、后面的串全错位；表头串不在共享串表
                                // 开头时（真实文件常这样）表头就全取错。改成手动读到本 </si> 结束
                                // 标记，指针停在 </si> 上，外层 Read() 正好落在下一个 <si> 上。
                                int d = r.Depth;
                                while (!(r.NodeType == XmlNodeType.EndElement && r.LocalName == "si" && r.Depth == d))
                                {
                                    if (!r.Read())
                                        break;
                                }
                            }
                            continue;
                        }
                        dict[idx] = ReadSharedStringItem(r);
                    }
                }
            }
            return dict;
        }

        // 读一个 <si> 元素（调用时 r 停在 <si> 开始元素上），拼接其中所有 <t>（跳过 <rPh> 里的）
        private static string ReadSharedStringItem(XmlReader r)
        {
            StringBuilder sb = new StringBuilder();
            if (r.IsEmptyElement)
                return "";
            int depth = r.Depth;
            bool inRPh = false;
            // 同 ParseCellXml 的注释：ReadElementContentAsString() 之后指针已在 </t> 之后，
            // 先判断当前节点再 Read()，否则会跳过 </si> 把后面所有共享字符串吞进第一条。
            while (true)
            {
                if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "si" && r.Depth == depth)
                    break;
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "rPh") inRPh = true;
                else if (r.NodeType == XmlNodeType.EndElement && r.LocalName == "rPh") inRPh = false;
                if (r.NodeType == XmlNodeType.Element && r.LocalName == "t" && !inRPh)
                {
                    sb.Append(r.ReadElementContentAsString());
                    continue;
                }
                if (!r.Read())
                    break;
            }
            return sb.ToString();
        }

        // 原始格子转成值（与 ReadCellValue 的语义一致：日期格式的数字格读成 DateTime，
        // 公式格读成公式字符串，空字符串按 null 算由调用方处理）
        private static object RawCellToValue(RawCell cell, Dictionary<int, string> shared,
            Dictionary<int, int> styleNumFmt, Dictionary<int, string> customFmts)
        {
            switch (cell.Kind)
            {
                case "s":
                    string sv;
                    if (shared.TryGetValue(cell.SharedIdx, out sv))
                        return sv;
                    return null;
                case "inline":
                case "str":
                    return cell.Text;
                case "b":
                    return cell.Text == "1" || cell.Text == "true";
                case "e":
                    return cell.Text;
                case "formula":
                    return "=" + cell.Text;
                case "n":
                    double d;
                    if (!double.TryParse(cell.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
                        return null;
                    if (IsDateStyle(cell.StyleIdx, styleNumFmt, customFmts))
                    {
                        if (d >= 0 && d < 1)
                        {
                            DateTime t = new DateTime(1899, 12, 30).AddDays(d);
                            return new DateTime(2000, 1, 1, t.Hour, t.Minute, t.Second);
                        }
                        return new DateTime(1899, 12, 30).AddDays(d);
                    }
                    return d;
                default:
                    return null;
            }
        }

        // 给界面用：读工作表名列表，.xls 也能读（.xlsx/.xlsm 走流式读，不全量解析）
        public static List<string> ReadSheetNames(string path)
        {
            if (IsXls(path))
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
                {
                    HSSFWorkbook book = new HSSFWorkbook(fs);
                    List<string> names = new List<string>();
                    for (int i = 0; i < book.NumberOfSheets; i++)
                        names.Add(book.GetSheetName(i));
                    return names;
                }
            }
            using (ZipFile zf = new ZipFile(path))
            {
                List<string> names = new List<string>();
                foreach (XlsxSheetEntry e in ReadXlsxSheetMap(zf))
                    names.Add(e.Name);
                return names;
            }
        }

        // 给界面用：读某表头行的原始值列表，.xls 也能读（空字符串按 None 算）
        // .xlsx/.xlsm 走流式读：只读目标 sheet 的表头行，不全量解析
        public static List<object> ReadHeaders(string path, string sheet, int headerRow)
        {
            if (IsXls(path))
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
                {
                    IWorkbook wb = new HSSFWorkbook(fs);
                    ISheet ws = wb.GetSheet(sheet);
                    List<object> vals = new List<object>();
                    if (ws == null)
                        return vals;
                    IRow row = ws.GetRow(headerRow - 1);
                    if (row != null)
                    {
                        for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
                        {
                            if (c < 0)
                                continue;
                            object v = ReadCellValue(row.GetCell(c));
                            if (v is string && (string)v == "")
                                v = null;
                            vals.Add(v);
                        }
                    }
                    return vals;
                }
            }
            using (ZipFile zf = new ZipFile(path))
            {
                List<XlsxSheetEntry> map = ReadXlsxSheetMap(zf);
                XlsxSheetEntry target = null;
                int targetIndex = -1;
                for (int i = 0; i < map.Count; i++)
                {
                    if (map[i].Name == sheet) { target = map[i]; targetIndex = i; break; }
                }
                List<object> empty = new List<object>();
                if (target == null)
                    return empty;
                ZipEntry sheetEntry = null;
                if (target.Target != null)
                    sheetEntry = FindZipEntry(zf, target.Target);
                if (sheetEntry == null)
                    sheetEntry = FindZipEntry(zf, "xl/worksheets/sheet" + (targetIndex + 1) + ".xml");
                if (sheetEntry == null)
                    return empty;
                Dictionary<int, int> styleNumFmt;
                Dictionary<int, string> customFmts;
                ReadStylesXml(zf, out styleNumFmt, out customFmts);
                List<RawCell> cells = null;
                using (Stream s = zf.GetInputStream(sheetEntry))
                using (XmlReader r = XmlReader.Create(s))
                {
                    bool inSheetData = false;
                    while (r.Read())
                    {
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "sheetData")
                            inSheetData = true;
                        if (!inSheetData)
                            continue;
                        if (r.NodeType == XmlNodeType.Element && r.LocalName == "row")
                        {
                            int rr = 0;
                            int.TryParse(r.GetAttribute("r"), out rr);
                            if (rr == headerRow) { cells = ParseRowCellsXml(r); break; }
                            if (rr > headerRow) break;
                        }
                    }
                }
                if (cells == null)
                    return empty;
                HashSet<int> wanted = new HashSet<int>();
                foreach (RawCell c in cells)
                {
                    if (c.Kind == "s")
                        wanted.Add(c.SharedIdx);
                }
                Dictionary<int, string> shared = ReadSharedStrings(zf, wanted);
                cells.Sort(delegate(RawCell a, RawCell b) { return a.Col.CompareTo(b.Col); });
                int maxCol = -1;
                foreach (RawCell c in cells)
                    if (c.Col > maxCol) maxCol = c.Col;
                Dictionary<int, RawCell> byCol = new Dictionary<int, RawCell>();
                foreach (RawCell c in cells)
                    byCol[c.Col] = c;
                List<object> vals = new List<object>();
                for (int i = 0; i <= maxCol; i++)
                {
                    object v = null;
                    RawCell c;
                    if (byCol.TryGetValue(i, out c))
                        v = RawCellToValue(c, shared, styleNumFmt, customFmts);
                    if (v is string && (string)v == "")
                        v = null;
                    vals.Add(v);
                }
                return vals;
            }
        }

        public static string OutputPathFor(string inputPath, string outDir)
        {
            string folder = (outDir != null) ? outDir : Path.GetDirectoryName(Path.GetFullPath(inputPath));
            string stem = Path.GetFileNameWithoutExtension(inputPath);
            string ext = IsXls(inputPath) ? ".xlsx" : Path.GetExtension(inputPath);
            return Path.Combine(folder, stem + "_匹配结果" + ext);
        }

        // ---------- 内部：取一整张表的值 ----------
        private static int SheetMaxColumn(ISheet ws)
        {
            int max = 0;
            for (int r = ws.FirstRowNum; r <= ws.LastRowNum; r++)
            {
                IRow row = ws.GetRow(r);
                if (row == null)
                    continue;
                if (row.LastCellNum > max)
                    max = row.LastCellNum;
            }
            return max;
        }

        private static List<object[]> ReadRows(ISheet ws, int dataStartRow1Based, int maxCol)
        {
            List<object[]> rows = new List<object[]>();
            for (int r = dataStartRow1Based - 1; r <= ws.LastRowNum; r++)
            {
                object[] vals = new object[maxCol];
                IRow row = ws.GetRow(r);
                if (row != null)
                {
                    for (int c = 0; c < maxCol; c++)
                        vals[c] = ReadCellValue(row.GetCell(c));
                }
                rows.Add(vals);
            }
            return rows;
        }

        // 表2列宽是否显式设置过（只在显式设置过时才复制，与 openpyxl 的 column_dimensions 逻辑一致）
        private static bool ColumnWidthIsSet(ISheet ws, int col0Based)
        {
            XSSFSheet xws = ws as XSSFSheet;
            if (xws == null)
                return false;
            try
            {
                // 宽度以 1/256 字符为单位；与默认列宽不同即视为显式设置过
                int w = xws.GetColumnWidth(col0Based);
                int def = (int)Math.Round((double)xws.DefaultColumnWidth * 256);
                return w != def;
            }
            catch
            {
                return false;
            }
        }

        // ---------- 主流程 ----------
        public static MatchResult RunMatch(string inputPath, string outputPath, MatchConfig cfg,
            Action<string> log, Action<int, int> progress)
        {
            IWorkbook wb = LoadWorkbook(inputPath);
            return RunMatch(wb, outputPath, cfg, log, progress);
        }

        // 已加载好的工作簿直接比对（MainForm 缓存复用：同一文件重复比对不再重新解析）
        public static MatchResult RunMatch(IWorkbook wb, string outputPath, MatchConfig cfg,
            Action<string> log, Action<int, int> progress)
        {
            Stopwatch sw = Stopwatch.StartNew();
            cfg.Validate();
            StripPreviousResults(wb, cfg);
            ISheet ws1 = wb.GetSheet(cfg.Sheet1);
            ISheet ws2 = wb.GetSheet(cfg.Sheet2);
            if (ws1 == null || ws2 == null)
            {
                List<string> names = new List<string>();
                for (int i = 0; i < wb.NumberOfSheets; i++)
                    names.Add(wb.GetSheetName(i));
                throw new Exception("找不到工作表：现有 [" + string.Join(", ", names.ToArray()) +
                    "]，需要 " + cfg.Sheet1 + " / " + cfg.Sheet2);
            }
            double tol = cfg.ToleranceSeconds;
            int dataStart = cfg.HeaderRow + 1;

            int maxCol1 = SheetMaxColumn(ws1);
            int maxCol2 = SheetMaxColumn(ws2);
            List<object[]> vals1 = ReadRows(ws1, dataStart, maxCol1);
            List<object[]> raw2 = ReadRows(ws2, dataStart, maxCol2);
            // 表2：去掉全空行（与 Python 一致），记下每行原来的行号（1-based）
            List<int> s2Rows = new List<int>();
            List<object[]> vals2 = new List<object[]>();
            for (int i = 0; i < raw2.Count; i++)
            {
                bool any = false;
                foreach (object v in raw2[i])
                {
                    if (v != null) { any = true; break; }
                }
                if (any)
                {
                    s2Rows.Add(dataStart + i);
                    vals2.Add(raw2[i]);
                }
            }

            // 每对列判型：两边第一个非空值都是日期时间 -> 时间对，其余 -> 文本对
            List<bool> pairIsTime = new List<bool>();
            for (int p = 0; p < cfg.KeyPairs.Count; p++)
            {
                int a = cfg.KeyPairs[p][0];
                int b = cfg.KeyPairs[p][1];
                object v1 = FirstNonEmpty(vals1, a);
                object v2 = FirstNonEmpty(vals2, b);
                pairIsTime.Add(ParseDateTime(v1) != null && ParseDateTime(v2) != null);
            }
            List<int> timePos = new List<int>();
            for (int i = 0; i < pairIsTime.Count; i++)
            {
                if (pairIsTime[i])
                    timePos.Add(i);
            }

            // 带缓存的取值：同一值只解析/只算键一次
            Dictionary<object, DateTime?> dtCache = new Dictionary<object, DateTime?>();
            Dictionary<object, string> tkCache = new Dictionary<object, string>();

            List<int> s1Cols = new List<int>();
            List<int> s2Cols = new List<int>();
            foreach (int[] pr in cfg.KeyPairs)
            {
                s1Cols.Add(pr[0]);
                s2Cols.Add(pr[1]);
            }
            List<int> s1TimeCols = new List<int>();
            List<int> s2TimeCols = new List<int>();
            foreach (int i in timePos)
            {
                s1TimeCols.Add(cfg.KeyPairs[i][0]);
                s2TimeCols.Add(cfg.KeyPairs[i][1]);
            }

            // 表2：关联键索引 + 每行完整时间（各只算一次）
            Dictionary<string, List<int>> index = new Dictionary<string, List<int>>();
            List<DateTime?[]> s2Times = new List<DateTime?[]>();
            for (int idx = 0; idx < vals2.Count; idx++)
            {
                s2Times.Add(TimesOf(vals2[idx], s2TimeCols, dtCache));
                string k = AssocKey(vals2[idx], s2Cols, pairIsTime, dtCache, tkCache);
                if (k != null)
                {
                    List<int> bucket;
                    if (!index.TryGetValue(k, out bucket))
                    {
                        bucket = new List<int>();
                        index[k] = bucket;
                    }
                    bucket.Add(idx);
                }
            }

            MatchResult result = new MatchResult();
            result.TotalS1 = vals1.Count;
            // chosen: 表1下标 -> [表2下标, 容差判断, 无容差判断]
            Dictionary<int, object[]> chosen = new Dictionary<int, object[]>();
            for (int n = 0; n < vals1.Count; n++)
            {
                if (progress != null && (n % 200 == 0 || n == vals1.Count - 1))
                    progress(n + 1, vals1.Count);
                string k = AssocKey(vals1[n], s1Cols, pairIsTime, dtCache, tkCache);
                if (k == null)
                    continue;
                List<int> bucket;
                if (!index.TryGetValue(k, out bucket))
                    continue;
                DateTime?[] t1 = TimesOf(vals1[n], s1TimeCols, dtCache);
                int bestIdx = -1;
                double bestDiff = 0;
                bool first = true;
                foreach (int idx in bucket)
                {
                    double diff = 0;
                    if (timePos.Count > 0)
                    {
                        for (int j = 0; j < t1.Length; j++)
                        {
                            DateTime? a = t1[j];
                            DateTime? b = s2Times[idx][j];
                            if (a != null && b != null)
                                diff += Math.Abs(((DateTime)a - (DateTime)b).TotalSeconds);
                        }
                    }
                    if (first || diff < bestDiff)
                    {
                        bestIdx = idx;
                        bestDiff = diff;
                        first = false;
                    }
                }
                // 两套判断：带容差与无容差（只看先后，表2晚于表1即违规）
                string verdict = null;
                string verdictRaw = null;
                if (timePos.Count > 0 && t1.Length > 0 && t1[0] != null &&
                    s2Times[bestIdx].Length > 0 && s2Times[bestIdx][0] != null)
                {
                    DateTime t2First = (DateTime)s2Times[bestIdx][0];
                    verdict = (t2First <= ((DateTime)t1[0]).AddSeconds(tol)) ? "正常" : "违规";
                    verdictRaw = (t2First <= (DateTime)t1[0]) ? "正常" : "违规";
                }
                chosen[n] = new object[] { bestIdx, verdict, verdictRaw };
            }

            result.MatchedRows = chosen.Count;
            result.UnmatchedRows = result.TotalS1 - result.MatchedRows;
            foreach (object[] cv in chosen.Values)
            {
                if ((string)cv[1] == "正常") result.NormalRows++;
                if ((string)cv[1] == "违规") result.ViolationRows++;
                if ((string)cv[2] == "正常") result.RawNormalRows++;
                if ((string)cv[2] == "违规") result.RawViolationRows++;
            }

            // 写回：先追加表头，再逐行写匹配到的数据，最后加判断结果列
            int appendStart = maxCol1 + 1; // 1-based 列号
            IRow hdr1 = GetOrCreateRow(ws1, cfg.HeaderRow - 1);
            for (int c = 1; c <= maxCol2; c++)
            {
                IRow hdr2 = ws2.GetRow(cfg.HeaderRow - 1);
                ICell src = (hdr2 == null) ? null : hdr2.GetCell(c - 1);
                ICell dst = hdr1.GetCell(appendStart + c - 2);
                if (dst == null)
                    dst = hdr1.CreateCell(appendStart + c - 2);
                SetCellValue(dst, ReadCellValue(src));
                CopyStyleIfSet(dst, src);
                if (ColumnWidthIsSet(ws2, c - 1))
                    ws1.SetColumnWidth(appendStart + c - 2, ws2.GetColumnWidth(c - 1));
            }
            int verdictCol = -1;
            int rawCol = -1;
            if (timePos.Count > 0)
            {
                verdictCol = appendStart + maxCol2;
                rawCol = verdictCol + 1;
                ICellStyle verdictStyle = BuildVerdictHeaderStyle(wb);
                ICell hc = hdr1.GetCell(verdictCol - 1);
                if (hc == null)
                    hc = hdr1.CreateCell(verdictCol - 1);
                hc.SetCellValue("判断结果（容差" + cfg.ToleranceText() + "）");
                hc.CellStyle = verdictStyle;
                ws1.SetColumnWidth(verdictCol - 1, 18 * 256);
                ICell rc = hdr1.GetCell(rawCol - 1);
                if (rc == null)
                    rc = hdr1.CreateCell(rawCol - 1);
                rc.SetCellValue("判断结果（无容差）");
                rc.CellStyle = verdictStyle;
                ws1.SetColumnWidth(rawCol - 1, 15 * 256);
            }

            foreach (KeyValuePair<int, object[]> kv in chosen)
            {
                int n = kv.Key;
                int idx = (int)kv.Value[0];
                string verdict = (string)kv.Value[1];
                string verdictRaw = (string)kv.Value[2];
                int r1 = dataStart + n;
                int r2 = s2Rows[idx];
                IRow dstRow = GetOrCreateRow(ws1, r1 - 1);
                IRow srcRow = ws2.GetRow(r2 - 1);
                object[] rowvals = vals2[idx];
                for (int c = 1; c <= maxCol2; c++)
                {
                    ICell dst = dstRow.GetCell(appendStart + c - 2);
                    if (dst == null)
                        dst = dstRow.CreateCell(appendStart + c - 2);
                    SetCellValue(dst, (c - 1 < rowvals.Length) ? rowvals[c - 1] : null);
                    ICell src = (srcRow == null) ? null : srcRow.GetCell(c - 1);
                    CopyStyleIfSet(dst, src);
                }
                if (verdictCol > 0 && verdict != null)
                {
                    ICell vc = dstRow.GetCell(verdictCol - 1);
                    if (vc == null)
                        vc = dstRow.CreateCell(verdictCol - 1);
                    vc.SetCellValue(verdict);
                }
                if (rawCol > 0 && verdictRaw != null)
                {
                    ICell rc = dstRow.GetCell(rawCol - 1);
                    if (rc == null)
                        rc = dstRow.CreateCell(rawCol - 1);
                    rc.SetCellValue(verdictRaw);
                }
            }

            using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
            {
                wb.Write(fs);
            }
            sw.Stop();
            result.ElapsedSeconds = sw.Elapsed.TotalSeconds;
            if (log != null)
            {
                log("完成：表1共 " + result.TotalS1 + " 行，匹配上 " + result.MatchedRows + " 行" +
                    "（容差判断 正常 " + result.NormalRows + "，违规 " + result.ViolationRows + "；" +
                    "无容差 正常 " + result.RawNormalRows + "，违规 " + result.RawViolationRows + "），" +
                    "没匹配上 " + result.UnmatchedRows + " 行（后面留空）；行数不变；" +
                    "用时 " + HumanizeDuration(result.ElapsedSeconds) + "。已保存: " + outputPath);
            }
            return result;
        }

        // 剥掉上一次比对追加的结果列（只用于缓存复用的工作簿：新鲜加载的工作簿没有这两列，
        // 检测不到就什么都不做。判断列头是“判断结果（容差X）”+紧邻的“判断结果（无容差）”，
        // 两个都对上才剥，避免误删用户自己的同名列）
        private static void StripPreviousResults(IWorkbook wb, MatchConfig cfg)
        {
            ISheet ws1 = wb.GetSheet(cfg.Sheet1);
            ISheet ws2 = wb.GetSheet(cfg.Sheet2);
            if (ws1 == null || ws2 == null)
                return;
            IRow hdr = ws1.GetRow(cfg.HeaderRow - 1);
            if (hdr == null || hdr.LastCellNum <= 0)
                return;
            int verdictCol = -1; // 1-based
            for (int c = 1; c <= hdr.LastCellNum; c++)
            {
                ICell cell = hdr.GetCell(c - 1);
                if (cell == null)
                    continue;
                object v = ReadCellValue(cell);
                if (v is string && ((string)v).StartsWith("判断结果（容差"))
                {
                    ICell next = hdr.GetCell(c);
                    object nv = (next == null) ? null : ReadCellValue(next);
                    if (nv is string && (string)nv == "判断结果（无容差）")
                    {
                        verdictCol = c;
                        break;
                    }
                }
            }
            if (verdictCol <= 0)
                return;
            int maxCol2 = SheetMaxColumn(ws2);
            int appendStart = verdictCol - maxCol2; // 1-based
            if (appendStart < 1)
                return;
            int lastCol = verdictCol + 1;
            for (int r = ws1.FirstRowNum; r <= ws1.LastRowNum; r++)
            {
                IRow row = ws1.GetRow(r);
                if (row == null)
                    continue;
                for (int c = appendStart; c <= lastCol; c++)
                {
                    ICell cell = row.GetCell(c - 1);
                    if (cell != null)
                        row.RemoveCell(cell);
                }
            }
        }

        private static IRow GetOrCreateRow(ISheet ws, int row0Based)
        {
            IRow row = ws.GetRow(row0Based);
            if (row == null)
                row = ws.CreateRow(row0Based);
            return row;
        }

        // 样式复制：只当源格有非默认样式时才抄（同工作簿内直接共用样式对象，与原格式完全一致）
        private static void CopyStyleIfSet(ICell dst, ICell src)
        {
            if (src == null)
                return;
            ICellStyle st = src.CellStyle;
            if (st == null)
                return;
            if (st.Index == 0)
                return; // 默认样式，不抄
            dst.CellStyle = st;
        }

        // 判断列的表头样式：加粗 + 浅黄底（与 Python 的 Font(bold) + FFF2CC 一致）
        // 注意：Python 的 Font(bold=True) 不写字体名和字号（继承默认 Calibri 11），
        // 这里把 NPOI 默认写上的 name/sz 从底层去掉，写出来的 XML 才和 Python 版一致。
        private static ICellStyle BuildVerdictHeaderStyle(IWorkbook wb)
        {
            ICellStyle style = wb.CreateCellStyle();
            IFont font = wb.CreateFont();
            font.IsBold = true;
            try
            {
                XSSFFont xf = font as XSSFFont;
                if (xf != null)
                {
                    CT_Font ct = xf.GetCTFont();
                    ct.name = null;
                    ct.sz.Clear();
                }
            }
            catch
            {
                // 去不掉也无妨，只影响字体名/字号的底层写法，显示一样是加粗
            }
            style.SetFont(font);
            style.FillPattern = FillPattern.SolidForeground;
            XSSFCellStyle xstyle = style as XSSFCellStyle;
            if (xstyle != null)
            {
                xstyle.SetFillForegroundColor(new XSSFColor(new byte[] { 0xFF, 0xF2, 0xCC }));
            }
            else
            {
                style.FillForegroundColor = IndexedColors.LightYellow.Index;
            }
            return style;
        }

        private static object FirstNonEmpty(List<object[]> rows, int col1Based)
        {
            // 空字符串/空白字符串不算“非空值”，必须跳过继续找（2507.xls 的教训：
            // 表2 日期列前 16 行是 '' 文本格，旧逻辑把它当第一个值、解析失败，
            // 把日期对误判成文本对，整表 0 匹配）
            foreach (object[] rv in rows)
            {
                object v = (col1Based - 1 < rv.Length) ? rv[col1Based - 1] : null;
                if (v == null)
                    continue;
                string s = v as string;
                if (s != null && s.Trim().Length == 0)
                    continue;
                return v;
            }
            return null;
        }

        private static DateTime? GetDt(object v, Dictionary<object, DateTime?> cache)
        {
            if (v == null)
                return null;
            DateTime? d;
            if (cache.TryGetValue(v, out d))
                return d;
            d = ParseDateTime(v);
            cache[v] = d;
            return d;
        }

        private static string GetTk(object v, Dictionary<object, string> cache)
        {
            if (v == null)
                return "";
            string t;
            if (cache.TryGetValue(v, out t))
                return t;
            t = TextKey(v);
            cache[v] = t;
            return t;
        }

        // 关联键：文本列精准键 + 时间列的年月日；时间解析不出 -> null（该行无法关联）
        private static string AssocKey(object[] rowvals, List<int> cols, List<bool> pairIsTime,
            Dictionary<object, DateTime?> dtCache, Dictionary<object, string> tkCache)
        {
            List<string> parts = new List<string>();
            for (int i = 0; i < cols.Count; i++)
            {
                int col = cols[i];
                object v = (col - 1 < rowvals.Length) ? rowvals[col - 1] : null;
                if (pairIsTime[i])
                {
                    DateTime? d = GetDt(v, dtCache);
                    if (d == null)
                        return null;
                    parts.Add("D:" + ((DateTime)d).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                }
                else
                {
                    parts.Add("T:" + GetTk(v, tkCache));
                }
            }
            return string.Join("\u001f", parts.ToArray());
        }

        private static DateTime?[] TimesOf(object[] rowvals, List<int> cols,
            Dictionary<object, DateTime?> dtCache)
        {
            DateTime?[] times = new DateTime?[cols.Count];
            for (int i = 0; i < cols.Count; i++)
            {
                int c = cols[i];
                object v = (c - 1 < rowvals.Length) ? rowvals[c - 1] : null;
                times[i] = GetDt(v, dtCache);
            }
            return times;
        }

        // ---------- 文件夹批量处理 ----------
        public const string BatchOutputDirName = "匹配结果";

        public static List<string> ListBatchFiles(string folder)
        {
            List<string> outFiles = new List<string>();
            string[] names = Directory.GetFiles(folder);
            Array.Sort(names, StringComparer.OrdinalIgnoreCase);
            foreach (string p in names)
            {
                string name = Path.GetFileName(p);
                if (name.StartsWith("~$"))
                    continue;
                string low = name.ToLowerInvariant();
                if (!(low.EndsWith(".xlsx") || low.EndsWith(".xlsm") || low.EndsWith(".xls")))
                    continue;
                if (Path.GetFileNameWithoutExtension(name).EndsWith("_匹配结果"))
                    continue;
                outFiles.Add(p);
            }
            // 与 Python 的 sorted(os.listdir) 一致：按文件名排序（不区分大小写排序后已接近，改用原名排序）
            outFiles.Sort(delegate(string a, string b)
            {
                return string.Compare(Path.GetFileName(a), Path.GetFileName(b), StringComparison.Ordinal);
            });
            return outFiles;
        }

        public static string RunBatch(string folder, MatchConfig cfg,
            Action<string> log, Action<int, int> progress)
        {
            List<BatchRecord> records = new List<BatchRecord>();
            return RunBatchWithRecords(folder, cfg, log, progress, records);
        }

        // 批量处理（带记录列表，供界面汇总用；日志与返回值与 RunBatch 一致）
        public static string RunBatchWithRecords(string folder, MatchConfig cfg,
            Action<string> log, Action<int, int> progress, List<BatchRecord> records)
        {
            List<string> files = ListBatchFiles(folder);
            string outDir = Path.Combine(folder, BatchOutputDirName);
            Directory.CreateDirectory(outDir);
            Stopwatch batchSw = Stopwatch.StartNew();
            for (int i = 0; i < files.Count; i++)
            {
                string path = files[i];
                if (progress != null)
                    progress(i + 1, files.Count);
                string name = Path.GetFileName(path);
                string outPath = OutputPathFor(path, outDir);
                Stopwatch fileSw = Stopwatch.StartNew();
                try
                {
                    MatchResult res = RunMatch(path, outPath, cfg, null, null);
                    fileSw.Stop();
                    records.Add(new BatchRecord
                    {
                        File = name, Ok = true, Result = res, Elapsed = res.ElapsedSeconds
                    });
                    if (log != null)
                    {
                        log("[" + (i + 1) + "/" + files.Count + "] " + name + "：匹配 " +
                            res.MatchedRows + "/" + res.TotalS1 +
                            "（正常 " + res.NormalRows + "，违规 " + res.ViolationRows + "），" +
                            "用时 " + HumanizeDuration(fileSw.Elapsed.TotalSeconds) + " -> " + outPath);
                    }
                }
                catch (Exception ex)
                {
                    fileSw.Stop();
                    records.Add(new BatchRecord
                    {
                        File = name, Ok = false, Error = ex.Message, Elapsed = fileSw.Elapsed.TotalSeconds
                    });
                    if (log != null)
                    {
                        log("[" + (i + 1) + "/" + files.Count + "] " + name + "：处理失败，已跳过" +
                            "（用时 " + HumanizeDuration(fileSw.Elapsed.TotalSeconds) + "） —— " + ex.Message);
                    }
                }
            }
            batchSw.Stop();
            int okN = 0;
            foreach (BatchRecord r in records)
            {
                if (r.Ok) okN++;
            }
            if (log != null)
            {
                log("批量完成：共 " + files.Count + " 个文件，成功 " + okN + " 个，失败 " +
                    (files.Count - okN) + " 个；总用时 " + HumanizeDuration(batchSw.Elapsed.TotalSeconds) +
                    "；结果都在 " + outDir);
            }
            return outDir;
        }
    }
}
