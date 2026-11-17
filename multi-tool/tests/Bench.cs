// 性能测试壳：计时 C# 版各阶段（选文件读表名、读表头、开始比对、缓存重跑），不用界面。
// 只用于 Linux 下验证，不进最终交付的 EXE。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using MultiTool;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Bench
{
    static class Program
    {
        static double Time(Action f)
        {
            Stopwatch sw = Stopwatch.StartNew();
            f();
            sw.Stop();
            return sw.Elapsed.TotalSeconds;
        }

        static string Short(string s) { return s.Length > 300 ? s.Substring(0, 300) + "...(len=" + s.Length + ")" : s; }

        static int Main(string[] args)
        {
            string path = args.Length > 0 ? args[0] : "/tmp/big_20k.xlsx";
            string outPath = args.Length > 1 ? args[1] : "/tmp/cs_big_out.xlsx";
            Console.WriteLine("file: " + path + " (" + new FileInfo(path).Length + " bytes)");

            double t = Time(delegate { ExcelMatcher.ReadSheetNames(path); });
            Console.WriteLine("ReadSheetNames: {0:F3} s", t);
            t = Time(delegate { ExcelMatcher.ReadSheetNames(path); });
            Console.WriteLine("ReadSheetNames again (warm): {0:F3} s", t);
            List<string> names = ExcelMatcher.ReadSheetNames(path);
            Console.WriteLine("sheets: " + string.Join(",", names.ToArray()));

            t = Time(delegate { ExcelMatcher.ReadHeaders(path, "登记表", 1); });
            Console.WriteLine("ReadHeaders 登记表: {0:F3} s", t);
            List<object> h1 = ExcelMatcher.ReadHeaders(path, "登记表", 1);
            Console.WriteLine("headers1 count={0}: {1}", h1.Count, Short(string.Join("|", h1.ConvertAll(delegate(object o) { return o == null ? "(null)" : o.ToString(); }).ToArray())));
            t = Time(delegate { ExcelMatcher.ReadHeaders(path, "消费记录", 1); });
            Console.WriteLine("ReadHeaders 消费记录: {0:F3} s", t);
            List<object> h2 = ExcelMatcher.ReadHeaders(path, "消费记录", 1);
            Console.WriteLine("headers2 count={0}: {1}", h2.Count, Short(string.Join("|", h2.ConvertAll(delegate(object o) { return o == null ? "(null)" : o.ToString(); }).ToArray())));

            t = Time(delegate {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
                { WorkbookFactory.Create(fs); }
            });
            Console.WriteLine("WorkbookFactory.Create only: {0:F3} s", t);
            t = Time(delegate {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
                { XSSFWorkbook x = new XSSFWorkbook(fs); }
            });
            Console.WriteLine("new XSSFWorkbook(fs) only: {0:F3} s", t);

            // 再跑一次全路径（含重新加载），确认第一次 RunMatch 的 elapsed 是否含首跑 JIT 成本
            {
                MatchConfig cfgJ = new MatchConfig();
                cfgJ.Sheet1 = "登记表"; cfgJ.Sheet2 = "消费记录";
                cfgJ.KeyPairs.Add(new int[] { 1, 4 });
                cfgJ.KeyPairs.Add(new int[] { 3, 5 });
                cfgJ.TimeValue = 10; cfgJ.TimeUnit = "秒";
                Stopwatch swJ = Stopwatch.StartNew();
                MatchResult rJ = ExcelMatcher.RunMatch(path, outPath.Replace(".xlsx", "_path2.xlsx"), cfgJ, delegate(string m) { }, null);
                swJ.Stop();
                Console.WriteLine("RunMatch path 2nd run wall: {0:F3} s (elapsed in result: {1:F3} s) matched={2} normal={3} viol={4}",
                    swJ.Elapsed.TotalSeconds, rJ.ElapsedSeconds, rJ.MatchedRows, rJ.NormalRows, rJ.ViolationRows);
            }

            MatchConfig cfg = new MatchConfig();
            cfg.Sheet1 = "登记表"; cfg.Sheet2 = "消费记录";
            cfg.KeyPairs.Add(new int[] { 1, 4 });
            cfg.KeyPairs.Add(new int[] { 3, 5 });
            cfg.TimeValue = 10; cfg.TimeUnit = "秒";
            Stopwatch sw = Stopwatch.StartNew();
            MatchResult r = ExcelMatcher.RunMatch(path, outPath, cfg, delegate(string m) { }, null);
            sw.Stop();
            Console.WriteLine("RunMatch wall: {0:F3} s (elapsed in result: {1:F3} s) total={2} matched={3} normal={4} viol={5}",
                sw.Elapsed.TotalSeconds, r.ElapsedSeconds, r.TotalS1, r.MatchedRows, r.NormalRows, r.ViolationRows);

            // 缓存复用：同一工作簿换容差重跑（第二次不应再解析文件）
            IWorkbook wbCache = null;
            t = Time(delegate { wbCache = ExcelMatcher.LoadWorkbookPublic(path); });
            Console.WriteLine("LoadWorkbookPublic: {0:F3} s", t);
            sw.Restart();
            MatchResult r2 = ExcelMatcher.RunMatch(wbCache, outPath.Replace(".xlsx", "_cached.xlsx"), cfg, delegate(string m) { }, null);
            sw.Stop();
            Console.WriteLine("RunMatch cached-wb 10s: {0:F3} s (elapsed: {1:F3} s) matched={2} normal={3} viol={4}",
                sw.Elapsed.TotalSeconds, r2.ElapsedSeconds, r2.MatchedRows, r2.NormalRows, r2.ViolationRows);
            MatchConfig cfg5 = new MatchConfig();
            cfg5.Sheet1 = "登记表"; cfg5.Sheet2 = "消费记录";
            cfg5.KeyPairs.Add(new int[] { 1, 4 });
            cfg5.KeyPairs.Add(new int[] { 3, 5 });
            cfg5.TimeValue = 5; cfg5.TimeUnit = "秒";
            sw.Restart();
            MatchResult r3 = ExcelMatcher.RunMatch(wbCache, outPath.Replace(".xlsx", "_cached5.xlsx"), cfg5, delegate(string m) { }, null);
            sw.Stop();
            Console.WriteLine("RunMatch cached-wb 5s (reuse, must strip prev results): {0:F3} s (elapsed: {1:F3} s) matched={2} normal={3} viol={4}",
                sw.Elapsed.TotalSeconds, r3.ElapsedSeconds, r3.MatchedRows, r3.NormalRows, r3.ViolationRows);

            // .xls 老路（全量解析）耗时
            string xls = "/tmp/老格式测试.xls";
            if (File.Exists(xls))
            {
                t = Time(delegate { ExcelMatcher.ReadSheetNames(xls); });
                Console.WriteLine("xls ReadSheetNames: {0:F3} s", t);
                t = Time(delegate { ExcelMatcher.ReadHeaders(xls, "登记表", 1); });
                Console.WriteLine("xls ReadHeaders: {0:F3} s", t);
            }
            return 0;
        }
    }
}
