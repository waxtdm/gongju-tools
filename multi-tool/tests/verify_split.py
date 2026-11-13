# -*- coding: utf-8 -*-
"""验拆表输出：两种模式的表名、表头、行数、值类型、空行跳过、非法字符与超长截断。"""
import datetime
import os
import openpyxl

HEADERS = ["国家定点编码", "业务机构编码", "业务机构名称", "医保登记订单号",
           "ERP结算单号", "商品编码", "商品名称", "商品规格", "批准文号",
           "商品单位", "生产企业", "结算日期"]
LONG = "F36102400564" + "超长后缀" * 8
EXPECT = [("F36102400564", 3), ("F36102400569", 2), ("F36102400379", 2),
          ("空值", 1), ("A_B 测试", 1), (LONG[:31], 1)]

fails = []


def check(cond, msg):
    print(("OK  " if cond else "FAIL") + " " + msg)
    if not cond:
        fails.append(msg)


def check_workbook(path, expect):
    wb = openpyxl.load_workbook(path)
    check(wb.sheetnames == [n for n, _ in expect], path + " 表名与顺序正确: " + str(wb.sheetnames))
    for name, nrows in expect:
        ws = wb[name]
        check([c.value for c in ws[1]] == HEADERS, name + " 表头 12 列完整")
        check(ws.max_row == nrows + 1, name + " 行数 " + str(ws.max_row - 1) + "（期望 " + str(nrows) + "）")
    return wb


# 模式一：一个文件多个表
wb1 = check_workbook("/tmp/split_test_拆分.xlsx", EXPECT)
ws = wb1["F36102400564"]
check(isinstance(ws.cell(2, 2).value, str) and ws.cell(2, 2).value == "2513",
      "文本型业务机构编码 2513 保持文本")
check(isinstance(ws.cell(2, 6).value, int) and ws.cell(2, 6).value == 10112282,
      "数值型商品编码 10112282 保持数值")
check(isinstance(ws.cell(2, 12).value, datetime.datetime)
      and ws.cell(2, 12).value == datetime.datetime(2026, 11, 10, 9, 30, 0),
      "日期型结算日期保持日期")
check(ws.cell(4, 1).value == "F36102400564 ", "带尾空格的行仍归入同组（原值保留）")

# 模式二：多个文件（文件名用完整值，只替换禁字，不截 31 字；表名才截）
outdir = "/tmp/split_test_拆分"
files = sorted(os.listdir(outdir))
check(len(files) == 6, "多文件模式产出 6 个文件: " + str(files))
FILE_EXPECT = [("F36102400564", 3), ("F36102400569", 2), ("F36102400379", 2),
               ("空值", 1), ("A_B 测试", 1), (LONG, 1)]
for fname, nrows in FILE_EXPECT:
    fp = os.path.join(outdir, fname + ".xlsx")
    check(os.path.exists(fp), "文件存在: " + fname + ".xlsx")
    if os.path.exists(fp):
        wb = openpyxl.load_workbook(fp)
        sheetname = fname[:31] if fname == LONG else fname
        check(wb.sheetnames == [sheetname], fname + ".xlsx 里只有一个表，表名=值（超长截 31 字）")
        check(wb[sheetname].max_row == nrows + 1, fname + ".xlsx 行数 " + str(wb[sheetname].max_row - 1))

print()
print("FAILURES:" if fails else "ALL PASS")
for f in fails:
    print(" -", f)
