using System;
using System.Collections.Generic;
using System.IO;
using MultiTool;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

// 多容差测试：2507.xls 上 [0秒,60秒]、[5分钟,10分钟]、[] 空列表、缓存重跑剥离
class MultiTolTest
{
    static int failures = 0;
    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " | " + detail);
        if (!ok) failures++;
    }

    static MatchConfig Cfg(params TolSetting[] tols)
    {
        var cfg = new MatchConfig();
        cfg.Sheet1 = "sheet1"; cfg.Sheet2 = "Sheet2";
        cfg.KeyPairs.Add(new int[] { 16, 2 });
        cfg.KeyPairs.Add(new int[] { 5, 17 });
        cfg.Tolerances = new List<TolSetting>(tols);
        return cfg;
    }

    static List<string> Headers(string path, string sheet)
    {
        using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
        {
            IWorkbook wb = new XSSFWorkbook(fs);
            ISheet ws = wb.GetSheet(sheet);
            IRow hdr = ws.GetRow(0);
            List<string> heads = new List<string>();
            for (int c = 0; c < hdr.LastCellNum; c++)
            {
                ICell cell = hdr.GetCell(c);
                heads.Add(cell == null ? "" : cell.ToString());
            }
            return heads;
        }
    }

    static bool TailIs(List<string> heads, params string[] tail)
    {
        if (heads.Count < tail.Length) return false;
        for (int i = 0; i < tail.Length; i++)
            if (heads[heads.Count - tail.Length + i] != tail[i]) return false;
        return true;
    }

    static int Main()
    {
        string src = "/home/hatch/workspace/user/files/2507.xls";
        // T1: [0秒, 60秒]
        var r1 = ExcelMatcher.RunMatch(src, "/tmp/multitol_0_60.xlsx", Cfg(new TolSetting(0, "秒"), new TolSetting(60, "秒")), null, null);
        Check("T1 matched=3894", r1.MatchedRows == 3894, "matched=" + r1.MatchedRows);
        Check("T1 容差0秒 583/3311", r1.NormalRowsList[0] == 583 && r1.ViolationRowsList[0] == 3311,
            "normal=" + r1.NormalRowsList[0] + " viol=" + r1.ViolationRowsList[0]);
        Check("T1 容差60秒 更多正常", r1.NormalRowsList[1] > 583 && r1.ViolationRowsList[1] < 3311,
            "normal=" + r1.NormalRowsList[1] + " viol=" + r1.ViolationRowsList[1]);
        Check("T1 每容差和=3894", r1.NormalRowsList[0] + r1.ViolationRowsList[0] == 3894 &&
            r1.NormalRowsList[1] + r1.ViolationRowsList[1] == 3894, "sums ok");
        Check("T1 兼容 NormalRows=583", r1.NormalRows == 583, "NormalRows=" + r1.NormalRows);
        List<string> h1 = Headers("/tmp/multitol_0_60.xlsx", "sheet1");
        Check("T1 表头末尾4列", TailIs(h1, "判断结果（容差0秒）", "判断结果（容差60秒）", "判断结果（无容差）", "匹配方式"),
            "tail=" + string.Join("|", h1.GetRange(h1.Count - 4, 4).ToArray()));
        // T2: [5分钟, 10分钟]（用户原场景）
        var r2 = ExcelMatcher.RunMatch(src, "/tmp/multitol_5_10.xlsx", Cfg(new TolSetting(5, "分钟"), new TolSetting(10, "分钟")), null, null);
        Check("T2 matched=3894", r2.MatchedRows == 3894, "matched=" + r2.MatchedRows);
        Check("T2 10分钟正常>=5分钟", r2.NormalRowsList[1] >= r2.NormalRowsList[0],
            "5min=" + r2.NormalRowsList[0] + " 10min=" + r2.NormalRowsList[1]);
        List<string> h2 = Headers("/tmp/multitol_5_10.xlsx", "sheet1");
        Check("T2 表头末尾4列", TailIs(h2, "判断结果（容差5分钟）", "判断结果（容差10分钟）", "判断结果（无容差）", "匹配方式"),
            "tail=" + string.Join("|", h2.GetRange(h2.Count - 4, 4).ToArray()));
        // T3: [] 空列表
        var r3 = ExcelMatcher.RunMatch(src, "/tmp/multitol_empty.xlsx", Cfg(), null, null);
        Check("T3 matched=3894", r3.MatchedRows == 3894, "matched=" + r3.MatchedRows);
        Check("T3 列表为空", r3.NormalRowsList.Length == 0, "len=" + r3.NormalRowsList.Length);
        List<string> h3 = Headers("/tmp/multitol_empty.xlsx", "sheet1");
        Check("T3 表头末尾2列", TailIs(h3, "判断结果（无容差）", "匹配方式"),
            "tail=" + string.Join("|", h3.GetRange(h3.Count - 2, 2).ToArray()));
        bool anyTol = false;
        foreach (string h in h3) if (h.StartsWith("判断结果（容差")) anyTol = true;
        Check("T3 无容差列", !anyTol, "anyTol=" + anyTol);
        // T4: 缓存重跑剥离（同一工作簿对象：先 [0秒,60秒] 再 [5分钟]）
        IWorkbook wb = ExcelMatcher.LoadWorkbookPublic(src);
        ExcelMatcher.RunMatch(wb, "/tmp/multitol_a.xlsx", Cfg(new TolSetting(0, "秒"), new TolSetting(60, "秒")), null, null);
        var rb = ExcelMatcher.RunMatch(wb, "/tmp/multitol_b.xlsx", Cfg(new TolSetting(5, "分钟")), null, null);
        List<string> ha = Headers("/tmp/multitol_a.xlsx", "sheet1");
        List<string> hb = Headers("/tmp/multitol_b.xlsx", "sheet1");
        Check("T4 B表头末尾3列", TailIs(hb, "判断结果（容差5分钟）", "判断结果（无容差）", "匹配方式"),
            "tail=" + string.Join("|", hb.GetRange(hb.Count - 3, 3).ToArray()));
        Check("T4 B比A少1列", hb.Count == ha.Count - 1, "A=" + ha.Count + " B=" + hb.Count);
        int tolCols = 0;
        foreach (string h in hb) if (h.StartsWith("判断结果（容差")) tolCols++;
        Check("T4 B只有1个容差列", tolCols == 1, "tolCols=" + tolCols);
        Check("T4 B 5分钟正常>=583", rb.NormalRowsList[0] >= 583, "normal=" + rb.NormalRowsList[0]);

        Console.WriteLine(failures == 0 ? "MULTITOL ALL PASS" : "MULTITOL FAILURES=" + failures);
        return failures == 0 ? 0 : 1;
    }
}
