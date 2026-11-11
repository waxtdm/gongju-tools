// 测试壳：用 C# 引擎跑与 Python V5 测试相同的场景，输出到 /tmp/cs_out/
// 只用于 Linux 下验证，不进最终交付的 EXE。
using System;
using System.Collections.Generic;
using System.IO;
using MultiTool;

namespace TestHarness
{
    static class Program
    {
        static int Main()
        {
            string outDir = "/tmp/cs_out";
            Directory.CreateDirectory(outDir);
            Action<string> quiet = delegate(string m) { };
            int fail = 0;

            // 1) 主场景：阀值 10 秒（与 make_sample_and_test.py 相同输入）
            string sample = "/home/hatch/workspace/excel_matcher_v5/sample/示例_待比对.xlsx";
            MatchConfig cfg10 = new MatchConfig();
            cfg10.Sheet1 = "登记表";
            cfg10.Sheet2 = "消费记录";
            cfg10.KeyPairs.Add(new int[] { 1, 4 });
            cfg10.KeyPairs.Add(new int[] { 3, 5 });
            cfg10.TimeValue = 10;
            cfg10.TimeUnit = "秒";
            MatchResult r = ExcelMatcher.RunMatch(sample, outDir + "/main_10s.xlsx", cfg10, Console.WriteLine, null);
            Console.WriteLine("main10: total={0} matched={1} normal={2} viol={3} rawN={4} rawV={5}",
                r.TotalS1, r.MatchedRows, r.NormalRows, r.ViolationRows, r.RawNormalRows, r.RawViolationRows);
            if (!(r.TotalS1 == 7 && r.MatchedRows == 4 && r.NormalRows == 3 && r.ViolationRows == 1
                && r.RawNormalRows == 1 && r.RawViolationRows == 3)) { Console.WriteLine("FAIL main10"); fail++; }

            // 2) 主场景：阀值 5 秒
            MatchConfig cfg5 = new MatchConfig();
            cfg5.Sheet1 = "登记表";
            cfg5.Sheet2 = "消费记录";
            cfg5.KeyPairs.Add(new int[] { 1, 4 });
            cfg5.KeyPairs.Add(new int[] { 3, 5 });
            cfg5.TimeValue = 5;
            cfg5.TimeUnit = "秒";
            r = ExcelMatcher.RunMatch(sample, outDir + "/main_5s.xlsx", cfg5, quiet, null);
            Console.WriteLine("main5: matched={0} normal={1} viol={2} rawN={3} rawV={4}",
                r.MatchedRows, r.NormalRows, r.ViolationRows, r.RawNormalRows, r.RawViolationRows);
            if (!(r.MatchedRows == 4 && r.NormalRows == 2 && r.ViolationRows == 2
                && r.RawNormalRows == 1 && r.RawViolationRows == 3)) { Console.WriteLine("FAIL main5"); fail++; }

            // 3) 边界：等于阀值 / 表2更早 / 跨天不关联
            MatchConfig cfgE = new MatchConfig();
            cfgE.Sheet1 = "一";
            cfgE.Sheet2 = "二";
            cfgE.KeyPairs.Add(new int[] { 1, 1 });
            cfgE.KeyPairs.Add(new int[] { 2, 2 });
            cfgE.TimeValue = 10;
            cfgE.TimeUnit = "秒";
            r = ExcelMatcher.RunMatch("/tmp/v5_edge.xlsx", outDir + "/edge.xlsx", cfgE, quiet, null);
            Console.WriteLine("edge: matched={0} normal={1} viol={2}", r.MatchedRows, r.NormalRows, r.ViolationRows);
            if (!(r.MatchedRows == 2 && r.NormalRows == 2 && r.ViolationRows == 0)) { Console.WriteLine("FAIL edge"); fail++; }

            // 4) 无时间列：只配姓名一对
            MatchConfig cfgN = new MatchConfig();
            cfgN.Sheet1 = "登记表";
            cfgN.Sheet2 = "消费记录";
            cfgN.KeyPairs.Add(new int[] { 1, 4 });
            r = ExcelMatcher.RunMatch(sample, outDir + "/nameonly.xlsx", cfgN, quiet, null);
            Console.WriteLine("nameonly: matched={0}", r.MatchedRows);
            if (r.MatchedRows != 5) { Console.WriteLine("FAIL nameonly"); fail++; }

            // 5) 单列纯文本：容差 10 秒与 999 天结果必须一致
            MatchConfig cfgA = new MatchConfig();
            cfgA.Sheet1 = "登记表";
            cfgA.Sheet2 = "消费记录";
            cfgA.KeyPairs.Add(new int[] { 1, 4 });
            cfgA.TimeValue = 10;
            cfgA.TimeUnit = "秒";
            r = ExcelMatcher.RunMatch(sample, outDir + "/single_a.xlsx", cfgA, quiet, null);
            Console.WriteLine("single_a: matched={0} unmatched={1} normal={2} viol={3}",
                r.MatchedRows, r.UnmatchedRows, r.NormalRows, r.ViolationRows);
            MatchConfig cfgB = new MatchConfig();
            cfgB.Sheet1 = "登记表";
            cfgB.Sheet2 = "消费记录";
            cfgB.KeyPairs.Add(new int[] { 1, 4 });
            cfgB.TimeValue = 999;
            cfgB.TimeUnit = "天";
            r = ExcelMatcher.RunMatch(sample, outDir + "/single_b.xlsx", cfgB, quiet, null);
            Console.WriteLine("single_b: matched={0}", r.MatchedRows);
            if (r.MatchedRows != 5) { Console.WriteLine("FAIL single"); fail++; }

            // 6) 批量：与 test_batch.py 相同的文件夹结构
            string folder = "/tmp/cs_batch_test";
            if (Directory.Exists(folder))
                Directory.Delete(folder, true);
            Directory.CreateDirectory(folder);
            File.Copy(sample, folder + "/甲.xlsx");
            File.Copy(sample, folder + "/乙.xlsx");
            File.Copy(sample, folder + "/~$甲.xlsx");
            File.Copy(sample, folder + "/旧的_匹配结果.xlsx");
            File.WriteAllText(folder + "/坏文件.xlsx", "not an excel");
            Directory.CreateDirectory(folder + "/子文件夹");
            File.Copy(sample, folder + "/子文件夹/丙.xlsx");
            List<string> names = ExcelMatcher.ListBatchFiles(folder);
            Console.WriteLine("batch files: " + string.Join(",", names.ToArray()));
            MatchConfig cfgBatch = new MatchConfig();
            cfgBatch.Sheet1 = "登记表";
            cfgBatch.Sheet2 = "消费记录";
            cfgBatch.KeyPairs.Add(new int[] { 1, 4 });
            cfgBatch.KeyPairs.Add(new int[] { 3, 5 });
            cfgBatch.TimeValue = 10;
            cfgBatch.TimeUnit = "秒";
            string batchOut = ExcelMatcher.RunBatch(folder, cfgBatch, Console.WriteLine, null);
            Console.WriteLine("batch out dir: " + batchOut);
            Console.WriteLine("batch files in out: " + string.Join(",", Directory.GetFiles(batchOut)));

            // 7) .xls 老格式
            MatchConfig cfgX = new MatchConfig();
            cfgX.Sheet1 = "登记表";
            cfgX.Sheet2 = "消费记录";
            cfgX.KeyPairs.Add(new int[] { 1, 1 });
            cfgX.KeyPairs.Add(new int[] { 2, 2 });
            cfgX.TimeValue = 10;
            cfgX.TimeUnit = "秒";
            string xlsOut = ExcelMatcher.OutputPathFor("/tmp/老格式测试.xls", "/tmp/cs_out");
            Console.WriteLine("xls out path: " + xlsOut);
            r = ExcelMatcher.RunMatch("/tmp/老格式测试.xls", xlsOut, cfgX, quiet, null);
            Console.WriteLine("xls: total={0} matched={1} normal={2} viol={3} rawN={4} rawV={5}",
                r.TotalS1, r.MatchedRows, r.NormalRows, r.ViolationRows, r.RawNormalRows, r.RawViolationRows);
            if (!(r.MatchedRows == 1 && r.TotalS1 == 2 && r.NormalRows == 1 && r.ViolationRows == 0
                && r.RawNormalRows == 0 && r.RawViolationRows == 1)) { Console.WriteLine("FAIL xls"); fail++; }

            // 8) 界面用的读表名/表头（.xls）
            List<string> sheetNames = ExcelMatcher.ReadSheetNames("/tmp/老格式测试.xls");
            Console.WriteLine("xls sheets: " + string.Join(",", sheetNames.ToArray()));
            List<object> headers = ExcelMatcher.ReadHeaders("/tmp/老格式测试.xls", "登记表", 1);
            List<string> hs = new List<string>();
            foreach (object h in headers)
                hs.Add(h == null ? "(null)" : h.ToString());
            Console.WriteLine("xls headers: " + string.Join(",", hs.ToArray()));

            Console.WriteLine(fail == 0 ? "HARNESS ALL PASS" : "HARNESS FAILURES: " + fail);
            return fail;
        }
    }
}
