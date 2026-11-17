// 拆表引擎测试壳：对 /tmp/split_test.xlsx 按 A 列拆，两种模式各跑一遍。
using System;
using MultiTool;

class SplitTest
{
    static void Main()
    {
        ExcelSplitter.SplitResult r1 = ExcelSplitter.Split(
            "/tmp/split_test.xlsx", "结算明细", 1, false,
            delegate (string m) { Console.WriteLine("  LOG " + m); }, null);
        Console.WriteLine("SINGLE groups=" + r1.GroupCount + " rows=" + r1.TotalRows
            + " empty=" + r1.EmptyRows + " out=" + r1.OutputPath);
        for (int i = 0; i < r1.GroupNames.Count; i++)
            Console.WriteLine("  [" + r1.GroupNames[i] + "] " + r1.GroupRows[i] + " 行");

        ExcelSplitter.SplitResult r2 = ExcelSplitter.Split(
            "/tmp/split_test.xlsx", "结算明细", 1, true,
            delegate (string m) { Console.WriteLine("  LOG " + m); }, null);
        Console.WriteLine("MULTI groups=" + r2.GroupCount + " rows=" + r2.TotalRows
            + " empty=" + r2.EmptyRows + " out=" + r2.OutputPath);
        for (int i = 0; i < r2.GroupNames.Count; i++)
            Console.WriteLine("  [" + r2.GroupNames[i] + "] " + r2.GroupRows[i] + " 行");
    }
}
