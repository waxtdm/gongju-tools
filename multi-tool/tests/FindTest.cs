// 文件查找复制测试壳：递归/仅本层/多后缀解析/重名加后缀/目标在源内跳过。
using System;
using System.Collections.Generic;
using MultiTool;

class FindTest
{
    static int failures = 0;
    static void Check(string name, bool ok, string detail)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + " | " + detail);
        if (!ok) failures++;
    }

    static void Main()
    {
        // 后缀解析：混写、带点不带点、逗号分号空格
        HashSet<string> exts = FileFinder.ParseExtensions("py, .JS;txt py");
        Check("parse", exts.Count == 3 && exts.Contains(".py") && exts.Contains(".js")
            && exts.Contains(".txt"), "count=" + exts.Count);

        // 1) 递归 .py;.js -> 8 个（a.py b.js dup.py e.py dup.py g.JS h.py i.py），重名 1 个
        FileFinder.FindCopyResult r1 = FileFinder.FindAndCopy("/tmp/find_test/src",
            FileFinder.ParseExtensions(".py;.js"), "/tmp/find_test/out", true, null, null);
        Check("recursive found", r1.Found == 8, "found=" + r1.Found);
        Check("recursive copied", r1.Copied == 8, "copied=" + r1.Copied);
        Check("recursive renamed", r1.Renamed == 1, "renamed=" + r1.Renamed);
        Check("dup_1 exists", System.IO.File.Exists("/tmp/find_test/out/dup_1.py"), "dup_1.py");
        Check("upper JS copied", System.IO.File.Exists("/tmp/find_test/out/g.JS"), "g.JS");
        Check("txt excluded", !System.IO.File.Exists("/tmp/find_test/out/c.txt"), "no c.txt");
        Check("md excluded", !System.IO.File.Exists("/tmp/find_test/out/f.md"), "no f.md");

        // 2) 仅本层 py -> 只有 a.py
        FileFinder.FindCopyResult r2 = FileFinder.FindAndCopy("/tmp/find_test/src",
            FileFinder.ParseExtensions("py"), "/tmp/find_test/out2", false, null, null);
        Check("top-only found", r2.Found == 1 && r2.Copied == 1, "found=" + r2.Found);

        // 3) 目标在源文件夹内：第一遍 8 个；第二遍仍只找到 8 个（不把刚复制的又找出来）
        FileFinder.FindCopyResult r3a = FileFinder.FindAndCopy("/tmp/find_test/src",
            FileFinder.ParseExtensions(".py;.js"), "/tmp/find_test/src/collected", true, null, null);
        Check("dest-inside first", r3a.Found == 8 && r3a.Copied == 8, "found=" + r3a.Found);
        FileFinder.FindCopyResult r3b = FileFinder.FindAndCopy("/tmp/find_test/src",
            FileFinder.ParseExtensions(".py;.js"), "/tmp/find_test/src/collected", true, null, null);
        Check("dest-inside second", r3b.Found == 8, "found=" + r3b.Found + " (copies not re-found)");
        Check("dest-inside renamed", r3b.Renamed == 8, "renamed=" + r3b.Renamed);

        // 4) 空后缀报错
        bool threw = false;
        try { FileFinder.FindAndCopy("/tmp/find_test/src", FileFinder.ParseExtensions(""), "/tmp/find_test/out3", true, null, null); }
        catch (Exception) { threw = true; }
        Check("empty ext throws", threw, "threw=" + threw);

        Console.WriteLine(failures == 0 ? "FIND ALL PASS" : "FIND FAILURES: " + failures);
    }
}
