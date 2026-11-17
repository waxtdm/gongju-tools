# -*- coding: utf-8 -*-
# 造 CSV 拆表测试文件：门店列拆分，含引号内逗号、引号内换行、18 位身份证、前导零编号、E 形式编号、空值行、全空行。
import io

rows = [
    ["门店", "商品编码", "商品名称", "数量", "身份证号"],
    ["2507", "007", "阿莫西林胶囊", "10", "110101199001011234"],
    ["2507", "10112282", "阿莫西林,胶囊", "5", "110101199001011235"],
    ["2507", "1.23E+10", "维生素C", "20", "110101199001011236"],
    ["2507", "10112288", "多行\n说明", "1", "110101199001011242"],
    ["2598", "10112283", "板蓝根", "100", "110101199001011237"],
    ["2598", "10112284", "感冒灵", "3.5", "110101199001011238"],
    ["2510", "10112285", "布洛芬", "7", "110101199001011239"],
    ["2510", "10112286", "999感冒灵", "0", "110101199001011240"],
    ["", "10112287", "测试药", "1", "110101199001011241"],
    [],  # 全空行
]

with io.open("/tmp/csv_split_test.csv", "w", encoding="utf-8", newline="") as f:
    import csv
    w = csv.writer(f, lineterminator="\r\n")
    for r in rows:
        w.writerow(r)

# GBK 版（同内容）：mono 上没有 GBK 码表，C# 侧只能在 Windows 上验；这里只造文件备用。
with io.open("/tmp/csv_split_test_gbk.csv", "w", encoding="gbk", newline="") as f:
    import csv
    w = csv.writer(f, lineterminator="\r\n")
    for r in rows:
        w.writerow(r)

print("saved /tmp/csv_split_test.csv + _gbk.csv, data rows: 9 (2507x4, 2598x2, 2510x2, empty x1), 1 empty line")
