# -*- coding: utf-8 -*-
""".xls 老格式专项：用 xlwt 造一个真 .xls，验证能读、能匹配、判断双列正确、输出为 .xlsx；
并验证界面用的 read_sheet_names / read_headers 对 .xls 可用。"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
import xlwt
from openpyxl import load_workbook
from matcher import (MatchConfig, run_match, output_path_for,
                     read_sheet_names, read_headers)

XLS = "/tmp/老格式测试.xls"


def main():
    wb = xlwt.Workbook()
    s1 = wb.add_sheet("登记表")
    s1.write(0, 0, "姓名"); s1.write(0, 1, "登记时间")
    s1.write(1, 0, "张三"); s1.write(1, 1, dt.datetime(2024, 10, 1, 9, 30, 0))
    s1.write(2, 0, "李四"); s1.write(2, 1, dt.datetime(2024, 10, 1, 10, 0, 0))
    s2 = wb.add_sheet("消费记录")
    s2.write(0, 0, "姓名"); s2.write(0, 1, "消费时间"); s2.write(0, 2, "金额")
    s2.write(1, 0, "张三"); s2.write(1, 1, dt.datetime(2024, 10, 1, 9, 30, 8)); s2.write(1, 2, 99.5)
    wb.save(XLS)

    # 界面侧读取
    assert read_sheet_names(XLS) == ["登记表", "消费记录"]
    assert read_headers(XLS, "登记表") == ["姓名", "登记时间"]
    print(".xls 工作表名/表头读取 通过")

    out = output_path_for(XLS)
    assert out.endswith("_匹配结果.xlsx"), out  # .xls 输入 -> 输出 .xlsx
    cfg = MatchConfig(sheet1="登记表", sheet2="消费记录", key_pairs=[(1, 1), (2, 2)],
                      time_value=10, time_unit="秒")
    res = run_match(XLS, out, cfg, log=lambda m: None)
    assert res.matched_rows == 1 and res.total_s1 == 2, res
    assert (res.normal_rows, res.violation_rows) == (1, 0), res          # +8秒在10秒容差内
    assert (res.raw_normal_rows, res.raw_violation_rows) == (0, 1), res   # 无容差：晚8秒=违规
    assert res.elapsed_seconds >= 0

    ws = load_workbook(out)["登记表"]
    assert ws.max_row == 3  # 行数不变（表头+2行）
    assert ws.cell(1, 6).value == "判断结果（容差10秒）" and ws.cell(1, 7).value == "判断结果（无容差）"
    assert ws.cell(2, 3).value == "张三" and ws.cell(2, 6).value == "正常" and ws.cell(2, 7).value == "违规"
    assert ws.cell(3, 3).value is None
    print(".xls 读取+匹配+双判断+输出xlsx 通过 ✅")


if __name__ == "__main__":
    main()
