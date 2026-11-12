# -*- coding: utf-8 -*-
"""回归：日期列前若干行是空内容时，判型必须跳过它们、继续找第一个真值。
真实案例：2507.xls 里 Sheet2 的 Q 列（处方开出时间）前 16 行都是 '' 文本格
（xlrd 读出来 ctype=TEXT、值=''），旧逻辑把 '' 当成第一个非空值、解析失败，
于是把日期对误判成文本对，整表 0 匹配。
xlwt 写不出 '' 文本格（会写成空白格），这里用 ' ' 空格格复现同一类问题：
空/空白字符串都不能算“非空值”。"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
import xlwt
from matcher import MatchConfig, run_match

XLS = "/tmp/空串判型测试.xls"


def main():
    wb = xlwt.Workbook()
    s1 = wb.add_sheet("登记表")
    s1.write(0, 0, "姓名"); s1.write(0, 1, "登记时间")
    s1.write(1, 0, "张三"); s1.write(1, 1, dt.datetime(2025, 7, 1, 9, 30, 0))
    s1.write(2, 0, "李四"); s1.write(2, 1, dt.datetime(2025, 7, 1, 10, 0, 0))
    s2 = wb.add_sheet("消费记录")
    s2.write(0, 0, "姓名"); s2.write(0, 1, "消费时间")
    for r in range(1, 17):  # 前 16 行：姓名有值，时间是空白字符串
        s2.write(r, 0, "路人甲"); s2.write(r, 1, " ")
    s2.write(17, 0, "张三"); s2.write(17, 1, dt.datetime(2025, 7, 1, 9, 30, 8))
    wb.save(XLS)

    cfg = MatchConfig(sheet1="登记表", sheet2="消费记录", key_pairs=[(1, 1), (2, 2)],
                      time_value=10, time_unit="秒")
    res = run_match(XLS, "/tmp/空串判型测试_匹配结果.xlsx", cfg, log=lambda m: None)
    assert res.matched_rows == 1, res  # 张三同日必须中；旧逻辑会是 0
    assert (res.normal_rows, res.violation_rows) == (1, 0), res
    print("空字符串判型回归 通过 ✅")


if __name__ == "__main__":
    main()
