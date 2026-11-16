# -*- coding: utf-8 -*-
"""贪心匹配回归（与 C# 多功能工具 v6 的 GreedyTest.cs 同期望值）。

规则（Python 版与 C# v6 一致）：
- 每对条件可勾“启用贪心匹配”；第一轮全匹配后，没配上的行第二轮逐级放宽；
- 放宽的文本对须相似度 >= 阈值（默认 90%）才算，相似度=去空格/括号内容后
  相同字数 ÷ 较长一方字数（按去重字集算）；低于阈值留空；
- 结果多一列「匹配方式」（全匹配/贪心）；三对全勾时第二轮不跑。
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from matcher import MatchConfig, run_match  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

USER_FILES = "/home/hatch/workspace/user/files"
TMP = "/tmp"


def run(input_path, output, s1, s2, pairs, greedy, tol, threshold=0.9):
    cfg = MatchConfig(sheet1=s1, sheet2=s2, key_pairs=pairs,
                      time_value=tol, time_unit="秒",
                      key_greedy=list(greedy), greedy_sim_threshold=threshold)
    return run_match(input_path, output, cfg, log=lambda m: None)


def check(name, ok, detail=""):
    print(("PASS " if ok else "FAIL ") + name + (" | " + str(detail) if detail else ""))
    if not ok:
        check.failures += 1


check.failures = 0


def mode_of(output, serial_col=1, mode_col=23, serial=6):
    """从结果文件里取某序号行的「匹配方式」值（无时间列时 mode 列在追加数据后）。
    只读模式下未匹配行的元组会被截短（末尾空值不占位），先按长度补 None。"""
    wb = load_workbook(output, read_only=True, data_only=True)
    ws = wb["Sheet1"]  # 不能用 wb.active：输入文件的活动表可能是 Sheet2
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[serial_col - 1] == serial:
            vals = list(row) + [None] * max(0, mode_col - len(row))
            return vals[mode_col - 1]
    return None


def main():
    # ---- 2507.xls：日期对开贪心，期望 5565 匹配，其中贪心 1671 ----
    r = run(f"{USER_FILES}/2507.xls", f"{TMP}/2507_greedy_py.xlsx",
            "sheet1", "Sheet2", [(16, 2), (5, 17)], [False, True], 0)
    check("2507 日期贪心 total", r.total_s1 == 28304, f"total={r.total_s1}")
    check("2507 日期贪心 matched=5565", r.matched_rows == 5565, f"matched={r.matched_rows}")
    check("2507 日期贪心 greedy=1671", r.greedy_rows == 1671, f"greedy={r.greedy_rows}")

    # ---- 2507.xls：贪心全关，回归 3894 ----
    r0 = run(f"{USER_FILES}/2507.xls", f"{TMP}/2507_nogreedy_py.xlsx",
             "sheet1", "Sheet2", [(16, 2), (5, 17)], [False, False], 0)
    check("2507 全关回归 3894/0", r0.matched_rows == 3894 and r0.greedy_rows == 0,
          f"matched={r0.matched_rows} greedy={r0.greedy_rows}")

    # ---- 手工小文件：三对（姓名，日期，商品），贪心 [F,T,T] ----
    g = run(f"{TMP}/greedy_small.xlsx", f"{TMP}/greedy_small_py_out.xlsx",
            "sheet1", "Sheet2", [(1, 1), (2, 2), (3, 3)], [False, True, True], 0)
    check("小文件 matched=5", g.matched_rows == 5, f"matched={g.matched_rows}")
    check("小文件 greedy=4", g.greedy_rows == 4, f"greedy={g.greedy_rows}")
    check("小文件 正常=3 违规=2", g.normal_rows == 3 and g.violation_rows == 2,
          f"normal={g.normal_rows} violation={g.violation_rows}")

    # ---- 同一小文件，只开商品贪心 [F,F,T] ----
    g2 = run(f"{TMP}/greedy_small.xlsx", f"{TMP}/greedy_small_py_out2.xlsx",
             "sheet1", "Sheet2", [(1, 1), (2, 2), (3, 3)], [False, False, True], 0)
    check("只开商品贪心 matched=2", g2.matched_rows == 2, f"matched={g2.matched_rows}")
    check("只开商品贪心 greedy=1", g2.greedy_rows == 1, f"greedy={g2.greedy_rows}")

    # ---- 三对全开贪心 [T,T,T]：没有必卡的锚，第二轮不跑 ----
    g3 = run(f"{TMP}/greedy_small.xlsx", f"{TMP}/greedy_small_py_out3.xlsx",
             "sheet1", "Sheet2", [(1, 1), (2, 2), (3, 3)], [True, True, True], 0)
    check("三对全开 matched=1", g3.matched_rows == 1, f"matched={g3.matched_rows}")
    check("三对全开 greedy=0", g3.greedy_rows == 0, f"greedy={g3.greedy_rows}")

    # ---- 真实文件 test.xlsx：持卡人锚 + 商品名贪心，无时间列 ----
    # 注意：C# v6-test2（无相似度门槛时）报的是全匹配 2750、贪心 1144；那 1144 里有 3 行是
    # 错配（乙醇消毒液→地奈德乳膏、清喉利咽颗粒→薄荷、开塞露→磷酸奥司他韦胶囊，
    # 相似度都是 0），正是后来加 90% 门槛要拦掉的。所以最终版期望是 2750/1141。
    t = run(f"{USER_FILES}/test.xlsx", f"{TMP}/test_py.xlsx",
            "Sheet1", "Sheet2", [(11, 11), (2, 2)], [False, True], 0)
    check("test.xlsx matched=3891", t.matched_rows == 3891, f"matched={t.matched_rows}")
    check("test.xlsx greedy=1141", t.greedy_rows == 1141, f"greedy={t.greedy_rows}")
    check("test.xlsx exact=2750", t.matched_rows - t.greedy_rows == 2750,
          f"exact={t.matched_rows - t.greedy_rows}")

    # ---- 真实文件 test-2.xlsx：Sheet2 第 6/10 行改名后的同一配置 ----
    # 90% 时两行都留空（制黑顺片→制黑新片相似度 0.75，炙甘草→甘草 0.667，均 <0.9）；
    # 60% 时两行都配回相近行，另外 3 行零相似度错配行在 60% 下也会放回（相似度 0.714/0.667/0.6）。
    # 期望：90% matched=3889/greedy=1140（与 C# v6-test3 验证的“1140 个贪心行”一致，
    # 全匹配 2749：两处改名里只有炙甘草原来是全匹配）；60% matched=3894/greedy=1145
    out90 = f"{TMP}/test-2_py_90.xlsx"
    t90 = run(f"{USER_FILES}/test-2.xlsx", out90,
              "Sheet1", "Sheet2", [(11, 11), (2, 2)], [False, True], 0, threshold=0.9)
    check("test-2 90% matched=3889", t90.matched_rows == 3889, f"matched={t90.matched_rows}")
    check("test-2 90% greedy=1140", t90.greedy_rows == 1140, f"greedy={t90.greedy_rows}")
    check("test-2 90% 序号6留空", mode_of(out90, serial=6) is None,
          f"mode={mode_of(out90, serial=6)}")
    check("test-2 90% 序号10留空", mode_of(out90, serial=10) is None,
          f"mode={mode_of(out90, serial=10)}")

    out60 = f"{TMP}/test-2_py_60.xlsx"
    t60 = run(f"{USER_FILES}/test-2.xlsx", out60,
              "Sheet1", "Sheet2", [(11, 11), (2, 2)], [False, True], 0, threshold=0.6)
    check("test-2 60% matched=3894", t60.matched_rows == 3894, f"matched={t60.matched_rows}")
    check("test-2 60% greedy=1145", t60.greedy_rows == 1145, f"greedy={t60.greedy_rows}")
    check("test-2 60% 序号6贪心", mode_of(out60, serial=6) == "贪心",
          f"mode={mode_of(out60, serial=6)}")
    check("test-2 60% 序号10贪心", mode_of(out60, serial=10) == "贪心",
          f"mode={mode_of(out60, serial=10)}")

    print("GREEDY PY ALL PASS" if check.failures == 0
          else f"GREEDY PY FAILURES={check.failures}")
    return 0 if check.failures == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
