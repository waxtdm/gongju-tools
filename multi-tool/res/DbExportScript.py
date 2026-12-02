# -*- coding: utf-8 -*-
"""
拉取机构数据，导出 CSV 到本机。【EXE版】
用法：由“取数导出工具”调用，或直接 python 拉取机构v2_EXE版.py
说明：
  * 与原 v2.py 逻辑完全相同，只改了配置来源：
    优先读环境变量（由取数导出工具从加密的 config.ini 里读出来再传进来），
    环境变量没有时用下面的默认值。
  * 数据库密码不在这个文件里：默认是空，必须由环境变量 EXE_DB_PASSWORD 传入。
    直接双击跑这个脚本会提示“未设置数据库密码”，请用取数导出工具运行。
  * 库是 Oracle 11g，python-oracledb thin 模式连不上（DPY-3010），
    必须用 thick 模式：先 init_oracle_client() 加载本机 Oracle 客户端。
  * 客户端须 19.1+（本机原 11.2 客户端报 DPI-1050），已验证 19.33 可用。
  * SQL 优先从同目录的 query.sql 读（100 行以上的大 SQL 放文件里），
    没有 query.sql 时用下面内置的简单 SQL。
  * 30 万行分批取（fetchmany），不一次性读进内存。
  * 跑完打印总用时。
"""

import csv
import os
import sys
import time

import oracledb

# ================= 需要改的地方 =================
# 1. Oracle 客户端目录：oci.dll 所在的目录
#    查找方法：在 cmd 里跑 where oci.dll；或看 PL/SQL Developer 的 Oracle Home。
#    如果客户端目录已经在系统 PATH 里，这行留空字符串 "" 也行。
ORACLE_CLIENT_DIR = r"D:\instantclient_64\instantclient_19_33"

# 2. 数据库账号密码
DB_USER = "h2"
DB_PASSWORD = ""          # ← 故意留空，必须由环境变量 EXE_DB_PASSWORD 传入

# 3. 连接串：IP:端口/服务名
DB_DSN = "172.16.18.13:1521/hydeehx"

# 4. 输出文件（本机路径）和每批行数
OUT_CSV = r"D:\data_out\崇仁25年销售.csv"
BATCH = 10000                    # 每批取多少行

# 5. SQL：优先读同目录的 sale_dd.sql，没有则用内置 SQL
SQL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sale_dd.sql")
SQL_INLINE = "SELECT busno, orgname FROM v_xyh_busi ORDER BY busno"
# =================================================

# ---- 环境变量覆盖（取数导出工具传入；没有则用上面的默认值）----
ORACLE_CLIENT_DIR = os.environ.get("EXE_ORACLE_CLIENT_DIR") or ORACLE_CLIENT_DIR
DB_USER = os.environ.get("EXE_DB_USER") or DB_USER
DB_PASSWORD = os.environ.get("EXE_DB_PASSWORD") or DB_PASSWORD
DB_DSN = os.environ.get("EXE_DB_DSN") or DB_DSN
OUT_CSV = os.environ.get("EXE_OUT_CSV") or OUT_CSV
SQL_FILE = os.environ.get("EXE_SQL_FILE") or SQL_FILE


def load_sql():
    """读 SQL：有 sale_dd.sql 就用文件里的，否则用内置 SQL。"""
    if not os.path.exists(SQL_FILE):
        return SQL_INLINE
    try:
        # utf-8-sig：有 BOM 就去掉（记事本存的 UTF-8 常带 BOM，不去会 ORA-00911），没 BOM 和 utf-8 一样
        with open(SQL_FILE, encoding="utf-8-sig") as f:
            sql = f.read()
    except UnicodeDecodeError:
        # PL/SQL Developer 存的 .sql 可能是 GBK 编码
        with open(SQL_FILE, encoding="gbk") as f:
            sql = f.read()
    sql = sql.strip()
    # 去掉末尾的分号、斜杠（从 PL/SQL Developer 复制过来常带这些）
    while sql and sql[-1] in ";/":
        sql = sql[:-1].rstrip()
    if not sql:
        print("SQL 文件是空的，请把 SQL 粘进去。")
        sys.exit(1)
    return sql


def fmt_time(seconds):
    """把秒数格式化成“X 秒”或“X 分 Y 秒”。"""
    seconds = int(seconds)
    if seconds < 60:
        return f"{seconds} 秒"
    minutes, secs = divmod(seconds, 60)
    return f"{minutes} 分 {secs} 秒"


def main():
    t0 = time.time()
    if not DB_PASSWORD:
        print("未设置数据库密码。")
        print("请用“取数导出工具”运行（密码存在加密的 config.ini 里，由工具传入）；")
        print("或直接跑时先设置环境变量 EXE_DB_PASSWORD。")
        sys.exit(1)
    SQL = load_sql()

    # ---- 1. 初始化 Oracle 客户端（thick 模式）----
    try:
        if ORACLE_CLIENT_DIR:
            if not os.path.isdir(ORACLE_CLIENT_DIR):
                print(f"找不到客户端目录：{ORACLE_CLIENT_DIR}")
                print("请在 cmd 里跑 where oci.dll，找到 oci.dll 所在的目录再填进来。")
                sys.exit(1)
            oracledb.init_oracle_client(lib_dir=ORACLE_CLIENT_DIR)
        else:
            oracledb.init_oracle_client()
    except Exception as e:
        print("初始化 Oracle 客户端失败：", e)
        print("如果是 DPI-1047，说明客户端和 Python 位数不匹配"
              "（32 位客户端 vs 64 位 Python），请下载 64 位 Instant Client。")
        print("如果是 DPI-1050，说明客户端版本太老（11.2），请下载 19.1 以上的 Instant Client。")
        sys.exit(1)

    # ---- 2. 连接并查询 ----
    conn = oracledb.connect(user=DB_USER, password=DB_PASSWORD, dsn=DB_DSN)
    try:
        cursor = conn.cursor()
        cursor.arraysize = BATCH
        cursor.execute(SQL)
        columns = [d[0] for d in cursor.description]

        # ---- 3. 分批写入 CSV（本机）----
        # 输出目录不存在时自动创建
        out_dir = os.path.dirname(OUT_CSV)
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        # utf-8-sig 带 BOM，Excel 打开中文不乱码
        total = 0
        os.makedirs(os.path.dirname(OUT_CSV), exist_ok=True)
        with open(OUT_CSV, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(columns)
            while True:
                rows = cursor.fetchmany(BATCH)
                if not rows:
                    break
                writer.writerows(rows)
                total += len(rows)
                print(f"已写入 {total} 行...")
        cursor.close()
    finally:
        conn.close()

    print(f"完成，共 {total} 行，文件：{OUT_CSV}，用时 {fmt_time(time.time() - t0)}")


if __name__ == "__main__":
    main()
