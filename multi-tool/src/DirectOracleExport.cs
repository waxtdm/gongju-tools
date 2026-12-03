// Oracle 直连导出引擎（第 7 页「SQL数据导出（直连）」用）。
// ODP.NET Managed Driver 纯托管直连：不用 Python、不用装 Oracle 客户端，
// 单一个 EXE 就能取数。行为与第 6 页的 PY 脚本（拉取机构v2_EXE版.py）对齐：
// 批量 10000 行、UTF-8 带 BOM 的 CSV、Python csv.writer 的引号规则、
// 值格式按 Python str() 的习惯（数字、日期、空值）。
// 驱动版本 Oracle.ManagedDataAccess 19.33.0，官方说明支持 Oracle 11.2.0.4 及以上，
// 与用户现用的 instantclient 19.33 同代。

using System;
using System.Globalization;
using System.IO;
using System.Text;
using Oracle.ManagedDataAccess.Client;
using Oracle.ManagedDataAccess.Types;

namespace MultiTool
{
    public static class DirectOracleExport
    {
        public const int BATCH = 10000;

        // 没有 SQL 文件时用的内置 SQL（与 PY 脚本的 SQL_INLINE 一致）。
        public const string SQL_INLINE = "SELECT busno, orgname FROM v_xyh_busi ORDER BY busno";

        // ---------- SQL 读法（与 PY 脚本的 load_sql 一致） ----------
        // 文件不存在 -> 用内置 SQL；文件存在 -> utf-8-sig 读，失败回落 GBK，
        // 去首尾空白、去掉末尾的分号和斜杠；读完是空的 -> 抛错。
        public static string LoadSql(string sqlFile)
        {
            if (sqlFile == null || sqlFile.Trim().Length == 0 || !File.Exists(sqlFile))
            {
                return SQL_INLINE;
            }
            string sql = null;
            try
            {
                // utf-8-sig（严格解码）：有 BOM 就去掉（记事本存的 UTF-8 常带 BOM，不去会 ORA-00911），没 BOM 和 utf-8 一样；
                // 不是合法 UTF-8 就抛 DecoderFallbackException，走下面的 GBK 回落。
                sql = File.ReadAllText(sqlFile, new UTF8Encoding(false, true));
                if (sql.Length > 0 && sql[0] == '\uFEFF') sql = sql.Substring(1);
            }
            catch (DecoderFallbackException)
            {
                try
                {
                    // PL/SQL Developer 存的 .sql 可能是 GBK 编码
                    sql = File.ReadAllText(sqlFile, Encoding.GetEncoding("GBK"));
                }
                catch (Exception)
                {
                    // 本机没有 GBK 码表时（如 Linux 沙箱）给一句明白话，不把乱码当 SQL 发出去。
                    throw new Exception("SQL 文件不是 UTF-8 编码，且本机没有 GBK 码表，请另存为 UTF-8 后再试。");
                }
            }
            return CleanSql(sql);
        }

        // 去首尾空白、去掉末尾的分号和斜杠；空的 -> 抛错。粘贴的 SQL 代码也走这里。
        public static string CleanSql(string sql)
        {
            if (sql == null) sql = "";
            sql = sql.Trim();
            while (sql.Length > 0 && (sql[sql.Length - 1] == ';' || sql[sql.Length - 1] == '/'))
            {
                // 注意：这里只能用 Trim()，不能用无参 TrimEnd()——mcs 编译会绑到 Mono 才有的无参重载，
                // 真机 .NET Framework 4.8 上没有那个方法，会报“找不到方法：TrimEnd()”（v15 的教训）。
                sql = sql.Substring(0, sql.Length - 1).Trim();
            }
            if (sql.Length == 0)
            {
                throw new Exception("SQL 文件是空的，请把 SQL 粘进去。");
            }
            return sql;
        }

        // ---------- 连接串 ----------
        // DSN 直接用第 6 页同款写法（IP:端口/服务名，走 EZ Connect），不用改。
        public static string BuildConnectionString(string user, string password, string dsn, int timeoutSeconds)
        {
            return "Data Source=" + dsn + ";User Id=" + QuoteConnValue(user)
                + ";Password=" + QuoteConnValue(password)
                + ";Connection Timeout=" + timeoutSeconds + ";";
        }

        private static string QuoteConnValue(string v)
        {
            if (v == null) v = "";
            if (v.IndexOf(';') >= 0 || v.IndexOf('"') >= 0 || v.IndexOf('\'') >= 0 || v.IndexOf('=') >= 0)
            {
                return "\"" + v.Replace("\"", "\"\"") + "\"";
            }
            return v;
        }

        // ---------- 测试连接（与第 6 页的测试脚本同款：SELECT 1 FROM DUAL） ----------
        public static void TestConnection(string connectionString, Action<string> log)
        {
            using (OracleConnection conn = new OracleConnection(connectionString))
            {
                conn.Open();
                using (OracleCommand cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "SELECT 1 FROM DUAL";
                    object r = cmd.ExecuteScalar();
                    if (log != null) log("查询结果：" + FormatValue(r));
                }
            }
            if (log != null) log("连接成功");
        }

        // ---------- 值格式：按 Python str() 的习惯 ----------
        public static string FormatValue(object v)
        {
            if (v == null || v is DBNull) return "";
            if (v is string) return (string)v;
            if (v is bool) return (bool)v ? "True" : "False";
            if (v is DateTime) return FormatDateTime((DateTime)v);
            if (v is decimal) return ((decimal)v).ToString(CultureInfo.InvariantCulture);
            if (v is double) return FormatDouble((double)v);
            if (v is float) return FormatDouble((float)v);
            if (v is OracleDecimal)
            {
                OracleDecimal od = (OracleDecimal)v;
                if (od.IsNull) return "";
                return od.Value.ToString(CultureInfo.InvariantCulture);
            }
            if (v is byte[])
            {
                // BLOB：销售取数里基本没有，万一有按 UTF-8 解出来，不抛错。
                return new UTF8Encoding(false).GetString((byte[])v);
            }
            if (v is IConvertible)
            {
                return Convert.ToString(v, CultureInfo.InvariantCulture);
            }
            return v.ToString();
        }

        private static string FormatDateTime(DateTime dt)
        {
            // PL/SQL 里 DATE 值为午夜 00:00:00 时只显示日期部分（ACCDATE 这类），
            // 导出也只写日期，与 PL/SQL 看到的一致；带时间的照常写全。
            if (dt.TimeOfDay == TimeSpan.Zero)
            {
                return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            }
            // Python str(datetime)：没小数部分就是 "2025-11-17 14:30:00"，有就是 6 位小数去尾零。
            if (dt.Ticks % 10000000L == 0)
            {
                return dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }
            // TrimEnd 必须显式传 char[]：TrimEnd('0') 会被 mcs 绑到 Mono 才有的单 char 重载，
            // 真机 .NET Framework 4.8 上没有，会报找不到方法（与上面 TrimEnd() 同一类问题）。
            string frac = dt.ToString("ffffff", CultureInfo.InvariantCulture).TrimEnd(new char[] { '0' });
            return dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) + "." + frac;
        }

        private static string FormatDouble(double d)
        {
            if (double.IsNaN(d)) return "nan";
            if (double.IsPositiveInfinity(d)) return "inf";
            if (double.IsNegativeInfinity(d)) return "-inf";
            // .NET 的 "R" 给 "1E+20"，Python 的 repr 给 "1e+20"，只差 E 的大小写。
            string s = d.ToString("R", CultureInfo.InvariantCulture);
            return s.Replace('E', 'e');
        }

        // ---------- CSV：Python csv.writer（QUOTE_MINIMAL）的引号规则，行尾一律 \r\n ----------
        public static string CsvEscape(string s)
        {
            if (s == null) return "";
            if (s.IndexOf(',') >= 0 || s.IndexOf('"') >= 0 || s.IndexOf('\r') >= 0 || s.IndexOf('\n') >= 0)
            {
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }
            return s;
        }

        public static string FormatElapsed(TimeSpan t)
        {
            int seconds = (int)t.TotalSeconds;
            if (seconds < 60) return seconds + " 秒";
            return (seconds / 60) + " 分 " + (seconds % 60) + " 秒";
        }
    }

    // 直连取数执行器：后台线程跑，Stop 时取消。日志走回调，由调用方发到界面。
    public sealed class DirectExporter
    {
        private readonly string connectionString;
        private readonly string sql;
        private readonly string outCsv;
        private readonly Action<string> log;
        private volatile bool cancelled;
        private OracleCommand runningCmd;

        public DirectExporter(string connectionString, string sql, string outCsv, Action<string> log)
        {
            this.connectionString = connectionString;
            this.sql = sql;
            this.outCsv = outCsv;
            this.log = log;
        }

        public void Cancel()
        {
            cancelled = true;
            try
            {
                OracleCommand cmd = runningCmd;
                if (cmd != null) cmd.Cancel();
            }
            catch { }
        }

        // 返回导出的总行数；被停止时抛 OperationCanceledException；失败时抛错（带 Oracle 的原始报错）。
        public long Run()
        {
            DateTime t0 = DateTime.Now;
            long total = 0;
            using (OracleConnection conn = new OracleConnection(connectionString))
            {
                conn.Open();
                using (OracleCommand cmd = conn.CreateCommand())
                {
                    runningCmd = cmd;
                    cmd.CommandText = sql;
                    cmd.CommandTimeout = 0; // 不设查询超时，跟 PY 脚本一致；停止靠 Cancel
                    cmd.BindByName = true;
                    cmd.FetchSize = 5 * 1024 * 1024; // 每批多拉点，少跑几趟
                    cmd.InitialLOBFetchSize = -1; // CLOB 整段取回来，GetValue 直接给字符串
                    using (OracleDataReader reader = cmd.ExecuteReader())
                    {
                        int cols = reader.FieldCount;
                        string[] names = new string[cols];
                        for (int i = 0; i < cols; i++) names[i] = reader.GetName(i);
                        string dir = Path.GetDirectoryName(Path.GetFullPath(outCsv));
                        if (dir.Length > 0) Directory.CreateDirectory(dir);
                        // utf-8-sig 带 BOM，Excel 打开中文不乱码（与 PY 脚本一致）
                        using (StreamWriter w = new StreamWriter(outCsv, false, new UTF8Encoding(true)))
                        {
                            w.Write(JoinRecord(names));
                            while (true)
                            {
                                int n = 0;
                                while (n < DirectOracleExport.BATCH && reader.Read())
                                {
                                    if (cancelled) throw new OperationCanceledException();
                                    object[] vals = new object[cols];
                                    reader.GetValues(vals);
                                    StringBuilder sb = new StringBuilder();
                                    for (int i = 0; i < cols; i++)
                                    {
                                        if (i > 0) sb.Append(',');
                                        sb.Append(DirectOracleExport.CsvEscape(DirectOracleExport.FormatValue(vals[i])));
                                    }
                                    sb.Append("\r\n");
                                    w.Write(sb.ToString());
                                    n++;
                                }
                                total += n;
                                if (n > 0 && log != null) log("已写入 " + total + " 行...");
                                if (n < DirectOracleExport.BATCH) break;
                                if (cancelled) throw new OperationCanceledException();
                            }
                            w.Flush();
                        }
                    }
                    runningCmd = null;
                }
            }
            if (log != null) log("完成，共 " + total + " 行，文件：" + outCsv + "，用时 " + DirectOracleExport.FormatElapsed(DateTime.Now - t0));
            return total;
        }

        private static string JoinRecord(string[] fields)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(DirectOracleExport.CsvEscape(fields[i]));
            }
            sb.Append("\r\n");
            return sb.ToString();
        }
    }
}
