// CSV 拆表测试壳：UTF-8  fixture 两种模式 + 编码探测 + 嗅探规则。
using System;
using System.Collections.Generic;
using MultiTool;

class SplitCsvTest
{
    static int failures = 0;
    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " | " + detail);
        if (!ok) failures++;
    }

    static void Main()
    {
        // 编码探测：UTF-8 无 BOM 文件应判成 utf-8
        System.Text.Encoding enc = CsvUtil.DetectEncoding("/tmp/csv_split_test.csv");
        Check("detect utf-8", enc.WebName == "utf-8", enc.WebName);

        // 嗅探规则（与导出工具一致）
        Check("sniff leading zero", CsvUtil.SniffValue("007") is string
            && (string)CsvUtil.SniffValue("007") == "007", "007");
        Check("sniff long id", CsvUtil.SniffValue("110101199001011234") is string, "18-digit");
        Check("sniff E-form", CsvUtil.SniffValue("1.23E+10") is string, "1.23E+10");
        Check("sniff number", CsvUtil.SniffValue("3.5") is double
            && (double)CsvUtil.SniffValue("3.5") == 3.5, "3.5");
        Check("sniff int", CsvUtil.SniffValue("10") is double, "10");
        Check("sniff empty", CsvUtil.SniffValue("") == null, "empty");
        Check("sniff text", CsvUtil.SniffValue("阿莫西林") is string, "text");

        // 表头
        string[] h = CsvUtil.ReadCsvHeaders("/tmp/csv_split_test.csv");
        Check("headers", h.Length == 5 && h[0] == "门店" && h[4] == "身份证号",
            string.Join(",", h));

        // 模式一：一个文件多个表
        ExcelSplitter.SplitResult r1 = ExcelSplitter.SplitCsv("/tmp/csv_split_test.csv", 1, false,
            delegate (string m) { Console.WriteLine("  LOG " + m); }, null);
        Check("csv single groups", r1.GroupCount == 4, "groups=" + r1.GroupCount);
        Check("csv single rows", r1.TotalRows == 9, "rows=" + r1.TotalRows);
        Check("csv single empty", r1.EmptyRows == 1, "empty=" + r1.EmptyRows);
        Check("csv single names", string.Join(",", r1.GroupNames.ToArray()) == "2507,2598,2510,空值",
            string.Join(",", r1.GroupNames.ToArray()));
        Check("csv single counts", string.Join(",", r1.GroupRows.ConvertAll(delegate (int n) { return n.ToString(); }).ToArray()) == "4,2,2,1",
            string.Join(",", r1.GroupRows.ConvertAll(delegate (int n) { return n.ToString(); }).ToArray()));

        // 模式二：多个文件
        ExcelSplitter.SplitResult r2 = ExcelSplitter.SplitCsv("/tmp/csv_split_test.csv", 1, true,
            delegate (string m) { Console.WriteLine("  LOG " + m); }, null);
        Check("csv multi groups", r2.GroupCount == 4 && r2.TotalRows == 9,
            "groups=" + r2.GroupCount + " rows=" + r2.TotalRows);
        Check("csv multi files", System.IO.File.Exists("/tmp/csv_split_test_拆分/2507.xlsx")
            && System.IO.File.Exists("/tmp/csv_split_test_拆分/空值.xlsx"), "2507.xlsx + 空值.xlsx");

        // 空 CSV 报错
        System.IO.File.WriteAllText("/tmp/empty.csv", "");
        bool threw = false;
        try { ExcelSplitter.SplitCsv("/tmp/empty.csv", 1, false, null, null); }
        catch (Exception) { threw = true; }
        Check("empty csv throws", threw, "threw=" + threw);

        Console.WriteLine(failures == 0 ? "CSV SPLIT ALL PASS" : "CSV SPLIT FAILURES: " + failures);
    }
}
