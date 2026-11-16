# -*- coding: utf-8 -*-
"""单列比对专项：只配一对文本列（姓名↔姓名），不涉及时间——
容差填什么结果都应一致、不加任何判断列；同名多条取表2排最前的一条。
v6 起结果恒多一列「匹配方式」（与 C# 版一致，无时间列时也加，值全是“全匹配”）。"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from openpyxl import load_workbook
from matcher import MatchConfig, run_match

SAMPLE = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "sample", "示例_待比对.xlsx"))


def main():
    outs = []
    for tag, tv, tu in [("a", 10, "秒"), ("b", 999, "天")]:
        cfg = MatchConfig(sheet1="登记表", sheet2="消费记录", key_pairs=[(1, 4)],
                          time_value=tv, time_unit=tu)
        out = f"/tmp/single_col_{tag}.xlsx"
        res = run_match(SAMPLE, out, cfg, log=lambda m: None)
        assert res.matched_rows == 5 and res.unmatched_rows == 2, res
        assert res.normal_rows == res.violation_rows == 0, res  # 没有判断
        outs.append(out)

    def dump(path):
        ws = load_workbook(path)["登记表"]
        assert ws.max_column == 11, ws.max_column  # 5+5 列 + 1 列「匹配方式」，没有判断列
        assert ws.cell(1, 11).value == "匹配方式", ws.cell(1, 11).value
        modes = [ws.cell(r, 11).value for r in range(2, ws.max_row + 1)]
        assert modes.count("全匹配") == 5 and modes.count(None) == 2, modes
        return [(ws.cell(r, 1).value, ws.cell(r, 6).value) for r in range(2, ws.max_row + 1)]

    rows = dump(outs[0])
    assert rows == dump(outs[1]), "容差不同，结果必须完全一致"
    by_name = dict(rows)
    assert by_name["张三"] == "D001" and by_name["王五"] == "D003"
    assert by_name["赵六"] == "D004"   # 无时间可比时，同名多条取表2排最前的一条
    assert by_name["周八"] == "D006" and by_name["陈九"] == "D007"  # 不看时间，纯文本对上即中
    assert by_name["李小明"] is None and by_name["孙七"] is None     # 错字、无记录仍不中
    print("单列纯文本专项 通过 ✅")


if __name__ == "__main__":
    main()
