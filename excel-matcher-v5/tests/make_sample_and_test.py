# -*- coding: utf-8 -*-
"""V5 测试：
1) 关联只认 姓名精准 + 年月日：隔天不关联（陈九）、跨零点7秒也不关联、错字不关联（李小明）
2) 判断结果：用户原例 王五 19:15:26 vs 19:15:35，阀值10秒=正常、5秒=违规；等于阀值算正常；表2更早也算正常
3) 同名同日多条取时间差最小（赵六取+4秒的D005，不取排在前面的+24秒D004）
4) 行数不变、没匹配留空、无时间列时不加判断结果列、格式保留
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from matcher import MatchConfig, run_match

BASE = os.path.join(os.path.dirname(__file__), "..", "sample")
SRC = os.path.abspath(os.path.join(BASE, "示例_待比对.xlsx"))
OUT = os.path.abspath(os.path.join(BASE, "示例_待比对_匹配结果.xlsx"))
QUIET = lambda m: None


def build_sample():
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "登记表"
    ws1.append(["姓名", "性别", "登记时间", "城市", "备注"])
    for c in ws1[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    rows1 = [
        ("张三",   "男", dt.datetime(2024, 10, 1, 9, 30, 0),    "北京", "表2早5秒"),
        ("李小明", "男", dt.datetime(2024, 10, 2, 14, 0, 0),   "上海", "表2错字李小铭，不关联"),
        ("王五",   "女", dt.datetime(2024, 10, 5, 19, 15, 26), "广州", "用户原例：表2 19:15:35"),
        ("赵六",   "男", dt.datetime(2024, 10, 8, 19, 15, 26), "深圳", "同日两条，取最近的"),
        ("孙七",   "女", dt.datetime(2024, 10, 9, 8, 0, 0),    "北京", "表2没有"),
        ("周八",   "男", dt.datetime(2024, 10, 20, 10, 0, 0),  "成都", "同日+25秒"),
        ("陈九",   "男", dt.datetime(2024, 10, 21, 10, 0, 0),  "武汉", "表2在第二天，日期不同不关联"),
    ]
    for r in rows1:
        ws1.append(list(r))
    for row in ws1.iter_rows(min_row=2, max_row=8, min_col=3, max_col=3):
        row[0].number_format = "yyyy-mm-dd hh:mm:ss"
    ws2 = wb.create_sheet("消费记录")
    ws2.append(["订单号", "城市", "金额", "姓名", "消费时间"])
    for c in ws2[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFC000")
    rows2 = [
        ("D001", "北京", 128.5,  "张三",   dt.datetime(2024, 10, 1, 9, 29, 55)),
        ("D002", "上海", 66.0,   "李小铭", dt.datetime(2024, 10, 2, 14, 0, 0)),
        ("D003", "广州", 999.99, "王五",   dt.datetime(2024, 10, 5, 19, 15, 35)),
        ("D004", "深圳", 12.0,   "赵六",   dt.datetime(2024, 10, 8, 19, 15, 50)),
        ("D005", "深圳", 34.5,   "赵六",   dt.datetime(2024, 10, 8, 19, 15, 30)),
        ("D006", "成都", 50.0,   "周八",   dt.datetime(2024, 10, 20, 10, 0, 25)),
        ("D007", "武汉", 77.0,   "陈九",   dt.datetime(2024, 10, 22, 10, 0, 0)),
    ]
    for r in rows2:
        ws2.append(list(r))
    for row in ws2.iter_rows(min_row=2, max_row=8, min_col=3, max_col=3):
        row[0].font = Font(bold=True, color="FF0000")
        row[0].number_format = '¥#,##0.00'
    for row in ws2.iter_rows(min_row=2, max_row=8, min_col=5, max_col=5):
        row[0].number_format = "yyyy/m/d h:mm:ss"
    wb.save(SRC)
    print("示例已生成:", SRC)


def row_of(ws, name):
    return [r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == name][0]


def main():
    build_sample()
    cfg = MatchConfig(sheet1="登记表", sheet2="消费记录",
                      key_pairs=[(1, 4), (3, 5)], time_value=10, time_unit="秒")
    res = run_match(SRC, OUT, cfg, log=print)
    assert (res.total_s1, res.matched_rows, res.unmatched_rows) == (7, 4, 3), res
    assert (res.normal_rows, res.violation_rows) == (3, 1), res
    assert (res.raw_normal_rows, res.raw_violation_rows) == (1, 3), res
    assert res.elapsed_seconds >= 0

    wb = load_workbook(OUT)
    ws = wb["登记表"]
    assert ws.max_row == 8 and ws.max_column == 13, (ws.max_row, ws.max_column)  # 行数不变；5+5+两列判断+1列匹配方式
    assert ws.cell(1, 11).value == "判断结果（容差10秒）", ws.cell(1, 11).value
    assert ws.cell(1, 12).value == "判断结果（无容差）", ws.cell(1, 12).value
    assert ws.cell(1, 13).value == "匹配方式", ws.cell(1, 13).value
    # 张三：正常，格式原样
    r = row_of(ws, "张三")
    assert ws.cell(r, 6).value == "D001" and ws.cell(r, 11).value == "正常" and ws.cell(r, 12).value == "正常"
    amt = ws.cell(r, 8)
    assert amt.value == 128.5 and amt.number_format == '¥#,##0.00' and amt.font.bold
    # 王五：用户原例，10秒阀值 -> 正常
    r = row_of(ws, "王五")
    assert ws.cell(r, 6).value == "D003" and ws.cell(r, 11).value == "正常" and ws.cell(r, 12).value == "违规"
    # 赵六：取最近的 D005（+4秒），不是排在前面的 D004（+24秒）
    r = row_of(ws, "赵六")
    assert ws.cell(r, 6).value == "D005" and ws.cell(r, 11).value == "正常" and ws.cell(r, 12).value == "违规", ws.cell(r, 6).value
    # 周八：+25秒 > 10秒 -> 违规（但关联成功、数据照常加上）
    r = row_of(ws, "周八")
    assert ws.cell(r, 6).value == "D006" and ws.cell(r, 11).value == "违规" and ws.cell(r, 12).value == "违规"
    # 没关联上的：追加区、判断列和匹配方式列全空
    for name in ("李小明", "孙七", "陈九"):
        r = row_of(ws, name)
        assert all(ws.cell(r, c).value is None for c in range(6, 14)), name
    print("主场景（阀值10秒） 通过 ✅")

    # 阀值改 5 秒：张三(+8)、王五(+9) 变违规，赵六(+4) 仍正常，周八仍违规
    res = run_match(SRC, "/tmp/v5_5s.xlsx",
                    MatchConfig(sheet1="登记表", sheet2="消费记录",
                                key_pairs=[(1, 4), (3, 5)], time_value=5, time_unit="秒"), log=QUIET)
    assert (res.matched_rows, res.normal_rows, res.violation_rows) == (4, 2, 2), res
    assert (res.raw_normal_rows, res.raw_violation_rows) == (1, 3), res  # 无容差判断与阀值无关
    print("阀值5秒 通过 ✅")

    # 边界：表2恰好 = 表1+阀值 -> 正常；表2比表1早 -> 正常；跨零点7秒但不同日 -> 不关联
    wb2 = Workbook(); a = wb2.active; a.title = "一"
    a.append(["姓名", "时间"])
    a.append(["甲", dt.datetime(2024, 10, 1, 10, 0, 0)])
    a.append(["乙", dt.datetime(2024, 10, 1, 10, 0, 10)])
    a.append(["丙", dt.datetime(2024, 10, 5, 23, 59, 58)])
    b = wb2.create_sheet("二"); b.append(["姓名", "时间"])
    b.append(["甲", dt.datetime(2024, 10, 1, 10, 0, 10)])   # 恰好+10秒
    b.append(["乙", dt.datetime(2024, 10, 1, 10, 0, 0)])    # 早10秒
    b.append(["丙", dt.datetime(2024, 10, 6, 0, 0, 5)])     # 只差7秒但跨了天
    wb2.save("/tmp/v5_edge.xlsx")
    res = run_match("/tmp/v5_edge.xlsx", "/tmp/v5_edge_out.xlsx",
                    MatchConfig(sheet1="一", sheet2="二", key_pairs=[(1, 1), (2, 2)],
                                time_value=10, time_unit="秒"), log=QUIET)
    assert (res.matched_rows, res.normal_rows, res.violation_rows) == (2, 2, 0), res
    o = load_workbook("/tmp/v5_edge_out.xlsx")["一"]
    assert o.cell(2, 5).value == "正常" and o.cell(3, 5).value == "正常"      # 容差列在第5列
    assert o.cell(2, 6).value == "违规" and o.cell(3, 6).value == "正常"      # 无容差列在第6列：甲晚10秒=违规，乙早10秒=正常
    assert o.cell(4, 3).value is None  # 丙没关联上
    print("边界（等于阀值/表2更早/跨天不关联） 通过 ✅")

    # 只用姓名一对列（没有时间列）：不加判断结果列，按名字关联（陈九也能中）；
    # 但「匹配方式」列照样加在追加数据后
    res = run_match(SRC, "/tmp/v5_nameonly.xlsx",
                    MatchConfig(sheet1="登记表", sheet2="消费记录", key_pairs=[(1, 4)]), log=QUIET)
    assert res.matched_rows == 5, res
    ws = load_workbook("/tmp/v5_nameonly.xlsx")["登记表"]
    assert ws.max_column == 11, ws.max_column
    assert ws.cell(1, 11).value == "匹配方式", ws.cell(1, 11).value
    print("无时间列不加判断列 通过 ✅")
    print("\nV5 全部测试通过 ✅")


if __name__ == "__main__":
    main()
