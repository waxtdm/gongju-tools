// 直连引擎单测：SQL 读法、值格式、CSV 引号、连接串、连不上时的干净报错（不崩、不建文件）。
// 真 Oracle 在沙箱里没有，实库验证留给用户真机；这里只验不依赖数据库的部分 + 失败路径。
using System;
using System.IO;
using System.Text;
using MultiTool;

class DirectExportTest
{
    static int fail = 0;
    static void Check(string name, bool ok, string extra)
    {
        Console.WriteLine((ok ? "PASS " : "FAIL ") + name + (extra.Length > 0 ? " | " + extra : ""));
        if (!ok) fail++;
    }

    [STAThread]
    static void Main()
    {
        // ---- LoadSql：文件不存在 -> 内置 SQL ----
        Check("loadsql missing -> inline", DirectOracleExport.LoadSql("/tmp/no_such_file_xyz.sql") == DirectOracleExport.SQL_INLINE, "");

        // ---- LoadSql：UTF-8 BOM + 末尾分号斜杠 ----
        string f1 = "/tmp/direct_sql_bom.sql";
        byte[] bom = new byte[] { 0xEF, 0xBB, 0xBF };
        byte[] body = new UTF8Encoding(false).GetBytes("SELECT 1 FROM DUAL;\n/\n");
        byte[] all = new byte[bom.Length + body.Length];
        Array.Copy(bom, all, bom.Length);
        Array.Copy(body, 0, all, bom.Length, body.Length);
        File.WriteAllBytes(f1, all);
        Check("loadsql bom + trailing ;/", DirectOracleExport.LoadSql(f1) == "SELECT 1 FROM DUAL", DirectOracleExport.LoadSql(f1));

        // ---- LoadSql：GBK 文件（Windows 上读出中文；mono 没 GBK 码表时给明白话） ----
        string f2 = "/tmp/direct_sql_gbk.sql";
        byte[] gbk = new byte[] { 0xD1, 0xA1, 0xD4, 0xF1, 0xC3, 0xC5, 0xB5, 0xEA }; // "选择门店" 的 GBK
        File.WriteAllBytes(f2, gbk);
        try
        {
            string r = DirectOracleExport.LoadSql(f2);
            Check("loadsql gbk reads chinese", r.IndexOf("门店") >= 0, r);
        }
        catch (Exception ex)
        {
            Check("loadsql gbk friendly error", ex.Message.IndexOf("UTF-8") >= 0, ex.Message);
        }

        // ---- CleanSql：粘贴的代码 / 空串 ----
        Check("cleansql trailing", DirectOracleExport.CleanSql("SELECT 1 FROM DUAL;\r\n/\r\n") == "SELECT 1 FROM DUAL", "");
        bool threw = false;
        try { DirectOracleExport.CleanSql("   \n;"); } catch { threw = true; }
        Check("cleansql empty throws", threw, "");
        File.WriteAllText("/tmp/direct_sql_empty.sql", "  ;\n", new UTF8Encoding(false));
        threw = false;
        try { DirectOracleExport.LoadSql("/tmp/direct_sql_empty.sql"); } catch { threw = true; }
        Check("loadsql empty file throws", threw, "");

        // ---- FormatValue：按 Python str() 的习惯 ----
        Check("fmt null", DirectOracleExport.FormatValue(null) == "", "");
        Check("fmt dbnull", DirectOracleExport.FormatValue(DBNull.Value) == "", "");
        Check("fmt string", DirectOracleExport.FormatValue("abc") == "abc", "");
        Check("fmt int", DirectOracleExport.FormatValue(42) == "42", "");
        Check("fmt decimal keeps scale", DirectOracleExport.FormatValue(123.4500m) == "123.4500", DirectOracleExport.FormatValue(123.4500m));
        Check("fmt double 1e20", DirectOracleExport.FormatValue(1e20) == "1e+20", DirectOracleExport.FormatValue(1e20));
        Check("fmt double 0.1", DirectOracleExport.FormatValue(0.1) == "0.1", DirectOracleExport.FormatValue(0.1));
        Check("fmt datetime", DirectOracleExport.FormatValue(new DateTime(2025, 11, 17, 14, 30, 0)) == "2025-11-17 14:30:00", "");
        Check("fmt datetime frac", DirectOracleExport.FormatValue(new DateTime(2025, 11, 17, 14, 30, 0).AddTicks(1234000)) == "2025-11-17 14:30:00.1234", DirectOracleExport.FormatValue(new DateTime(2025, 11, 17, 14, 30, 0).AddTicks(1234000)));
        Check("fmt datetime midnight", DirectOracleExport.FormatValue(new DateTime(2026, 12, 3, 0, 0, 0)) == "2026-12-03", DirectOracleExport.FormatValue(new DateTime(2026, 12, 3, 0, 0, 0)));
        Check("fmt datetime midnight frac", DirectOracleExport.FormatValue(new DateTime(2026, 12, 3, 0, 0, 0).AddTicks(1234000)) == "2026-12-03 00:00:00.1234", DirectOracleExport.FormatValue(new DateTime(2026, 12, 3, 0, 0, 0).AddTicks(1234000)));
        Check("fmt bool", DirectOracleExport.FormatValue(true) == "True", "");
        Check("fmt bytes", DirectOracleExport.FormatValue(new byte[] { 0x61, 0x62 }) == "ab", "");

        // ---- CsvEscape：Python csv.writer（QUOTE_MINIMAL） ----
        Check("csv plain", DirectOracleExport.CsvEscape("plain") == "plain", "");
        Check("csv comma", DirectOracleExport.CsvEscape("a,b") == "\"a,b\"", "");
        Check("csv quote", DirectOracleExport.CsvEscape("a\"b") == "\"a\"\"b\"", "");
        Check("csv newline", DirectOracleExport.CsvEscape("a\nb") == "\"a\nb\"", "");

        // ---- FormatElapsed ----
        Check("elapsed 45s", DirectOracleExport.FormatElapsed(TimeSpan.FromSeconds(45)) == "45 秒", "");
        Check("elapsed 125s", DirectOracleExport.FormatElapsed(TimeSpan.FromSeconds(125)) == "2 分 5 秒", "");

        // ---- BuildConnectionString ----
        string cs = DirectOracleExport.BuildConnectionString("h2", "pw", "172.16.18.13:1521/hydeehx", 30);
        Check("connstr basic", cs.IndexOf("Data Source=172.16.18.13:1521/hydeehx") >= 0 && cs.IndexOf("User Id=h2") >= 0, cs);
        string cs2 = DirectOracleExport.BuildConnectionString("h2", "a;b", "172.16.18.13:1521/hydeehx", 30);
        Check("connstr quoted password", cs2.IndexOf("Password=\"a;b\"") >= 0, cs2);

        // ---- 失败路径：连不上（127.0.0.1:1 拒绝连接）要干净报错，不崩 ----
        string badCs = DirectOracleExport.BuildConnectionString("u", "p", "127.0.0.1:1/x", 3);
        bool testThrew = false;
        string testMsg = "";
        try { DirectOracleExport.TestConnection(badCs, delegate(string s) { }); }
        catch (Exception ex) { testThrew = true; testMsg = ex.Message; }
        Check("testconnection refused throws", testThrew && testMsg.Length > 0, testMsg);
        string outCsv = "/tmp/direct_should_not_exist.csv";
        if (File.Exists(outCsv)) File.Delete(outCsv);
        bool runThrew = false;
        try
        {
            DirectExporter exp = new DirectExporter(badCs, "SELECT 1 FROM DUAL", outCsv, delegate(string s) { });
            exp.Run();
        }
        catch (Exception ex) { runThrew = true; Console.WriteLine("INFO export refused: " + ex.Message); }
        Check("export refused throws", runThrew, "");
        Check("export refused creates no file", !File.Exists(outCsv), "");

        Console.WriteLine(fail == 0 ? "DIRECT ALL PASS" : "DIRECT FAILURES: " + fail);
    }
}
