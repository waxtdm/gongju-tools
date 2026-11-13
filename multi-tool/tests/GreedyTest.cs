using System;
using MultiTool;

// 贪心测试：2507.xls（日期对开贪心）+ 手工小文件（各级放宽/条件顺序/挑候选）
class ProgramGreedy
{
    static int failures = 0;
    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " | " + detail);
        if (!ok) failures++;
    }

    static MatchResult Run(string input, string output, string s1, string s2,
        int[][] pairs, bool[] greedy, double tol)
    {
        var cfg = new MatchConfig();
        cfg.Sheet1 = s1; cfg.Sheet2 = s2;
        cfg.TimeValue = tol; cfg.TimeUnit = "秒";
        foreach (int[] p in pairs) cfg.KeyPairs.Add(p);
        foreach (bool g in greedy) cfg.KeyGreedy.Add(g);
        return ExcelMatcher.RunMatch(input, output, cfg, null, null);
    }

    static int Main()
    {
        // ---- 2507.xls：日期对开贪心，期望 5565 匹配（只按姓名能找到 5565 行），其中贪心 1671 ----
        var r = Run("/home/hatch/workspace/user/files/2507.xls", "/tmp/2507_greedy.xlsx",
            "sheet1", "Sheet2",
            new int[][] { new int[] { 16, 2 }, new int[] { 5, 17 } },
            new bool[] { false, true }, 0);
        Check("2507 日期贪心 total", r.TotalS1 == 28304, "total=" + r.TotalS1);
        Check("2507 日期贪心 matched=5565", r.MatchedRows == 5565, "matched=" + r.MatchedRows);
        Check("2507 日期贪心 greedy=1671", r.GreedyRows == 1671, "greedy=" + r.GreedyRows);

        // ---- 2507.xls：贪心全关，回归 3894 ----
        var r0 = Run("/home/hatch/workspace/user/files/2507.xls", "/tmp/2507_nogreedy.xlsx",
            "sheet1", "Sheet2",
            new int[][] { new int[] { 16, 2 }, new int[] { 5, 17 } },
            new bool[] { false, false }, 0);
        Check("2507 全关回归 3894/0", r0.MatchedRows == 3894 && r0.GreedyRows == 0,
            "matched=" + r0.MatchedRows + " greedy=" + r0.GreedyRows);

        // ---- 手工小文件：三对（姓名，日期，商品），贪心 [F,T,T] ----
        var g = Run("/tmp/greedy_small.xlsx", "/tmp/greedy_small_out.xlsx",
            "sheet1", "Sheet2",
            new int[][] { new int[] { 1, 1 }, new int[] { 2, 2 }, new int[] { 3, 3 } },
            new bool[] { false, true, true }, 0);
        Check("小文件 matched=5", g.MatchedRows == 5, "matched=" + g.MatchedRows);
        Check("小文件 greedy=4", g.GreedyRows == 4, "greedy=" + g.GreedyRows);
        Check("小文件 正常=3 违规=2", g.NormalRows == 3 && g.ViolationRows == 2,
            "normal=" + g.NormalRows + " violation=" + g.ViolationRows);

        // ---- 同一小文件，只开商品贪心 [F,F,T]：R1 全匹配，R3->S3；R2 的唯一候选 S6 是梨、
        // 与香蕉一个字都对不上，相似度门槛拦住、留空 ----
        var g2 = Run("/tmp/greedy_small.xlsx", "/tmp/greedy_small_out2.xlsx",
            "sheet1", "Sheet2",
            new int[][] { new int[] { 1, 1 }, new int[] { 2, 2 }, new int[] { 3, 3 } },
            new bool[] { false, false, true }, 0);
        Check("只开商品贪心 matched=2", g2.MatchedRows == 2, "matched=" + g2.MatchedRows);
        Check("只开商品贪心 greedy=1", g2.GreedyRows == 1, "greedy=" + g2.GreedyRows);

        // ---- 三对全开贪心 [T,T,T]：没有必卡的锚，第二轮不跑，只剩 R1 全匹配 ----
        var g3 = Run("/tmp/greedy_small.xlsx", "/tmp/greedy_small_out3.xlsx",
            "sheet1", "Sheet2",
            new int[][] { new int[] { 1, 1 }, new int[] { 2, 2 }, new int[] { 3, 3 } },
            new bool[] { true, true, true }, 0);
        Check("三对全开 matched=1", g3.MatchedRows == 1, "matched=" + g3.MatchedRows);
        Check("三对全开 greedy=0", g3.GreedyRows == 0, "greedy=" + g3.GreedyRows);

        Console.WriteLine(failures == 0 ? "GREEDY ALL PASS" : "GREEDY FAILURES=" + failures);
        return failures == 0 ? 0 : 1;
    }
}
