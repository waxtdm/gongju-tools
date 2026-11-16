# -*- coding: utf-8 -*-
"""Headless UI wiring test for app.py greedy controls.
Run under xvfb-run: xvfb-run -a python3 tests/test_app_greedy_ui.py
(needs a virtual display; plain python3 will fail to open Tk)."""
import os
import sys

sys.path.insert(0, "/home/hatch/workspace/excel_matcher_v5/src")
import tkinter as tk
from tkinter import messagebox

import app as appmod
from matcher import run_match

warnings = []
orig_warn = messagebox.showwarning
messagebox.showwarning = lambda *a, **k: warnings.append(a) or None

fails = []


def check(name, ok, detail=""):
    print(("PASS " if ok else "FAIL ") + name + ((" | " + str(detail)) if detail else ""))
    if not ok:
        fails.append(name)


root = appmod.App()
try:
    # Fake column maps matching 2507.xls test pairs [(16,2),(5,17)]
    root._col_maps = {"s1": {"P - a": 16, "E - b": 5},
                      "s2": {"B - a": 2, "Q - b": 17}}
    root.sheet1_var.set("sheet1")
    root.sheet2_var.set("Sheet2")
    root.pair_rows[0]["v1"].set("P - a")
    root.pair_rows[0]["v2"].set("B - a")
    root.pair_rows[1]["v1"].set("E - b")
    root.pair_rows[1]["v2"].set("Q - b")

    # Widgets exist: one greedy checkbox per pair row + threshold entry
    n_checks = sum(
        1 for it in root.pair_rows
        for w in it["frame"].winfo_children()
        if w.winfo_class() == "TCheckbutton")
    check("每对一行都有贪心勾选框", n_checks == 2, f"n={n_checks}")
    check("阈值输入框默认值 90", root.greedy_threshold_var.get() == "90")

    # Case A: only pair 2 greedy, threshold 90
    root.pair_rows[0]["greedy"].set(False)
    root.pair_rows[1]["greedy"].set(True)
    root.greedy_threshold_var.set("90")
    root.time_value_var.set("0")
    cfg = root._make_cfg()
    check("cfg 非空", cfg is not None)
    check("cfg.key_pairs", cfg.key_pairs == [(16, 2), (5, 17)], cfg.key_pairs)
    check("cfg.key_greedy", cfg.key_greedy == [False, True], cfg.key_greedy)
    check("cfg 阈值 0.9", abs(cfg.greedy_sim_threshold - 0.9) < 1e-9, cfg.greedy_sim_threshold)

    # End-to-end through the UI-built config: 2507.xls -> 5565 / 1671
    res = run_match("/home/hatch/workspace/user/files/2507.xls",
                    "/tmp/2507_ui_greedy.xlsx", cfg, log=lambda m: None)
    check("UI 配置跑 2507 matched=5565", res.matched_rows == 5565, res.matched_rows)
    check("UI 配置跑 2507 greedy=1671", res.greedy_rows == 1671, res.greedy_rows)

    # Case B: threshold 0 -> 0.0, greedy off -> default behaviour
    root.pair_rows[1]["greedy"].set(False)
    root.greedy_threshold_var.set("0")
    cfg0 = root._make_cfg()
    check("阈值 0 -> 0.0", cfg0 is not None and cfg0.greedy_sim_threshold == 0.0,
          cfg0.greedy_sim_threshold if cfg0 else None)
    check("全关 key_greedy", cfg0.key_greedy == [False, False], cfg0.key_greedy)

    # Case C: invalid threshold -> None + warning
    warnings.clear()
    root.greedy_threshold_var.set("abc")
    check("非法阈值返回 None", root._make_cfg() is None)
    check("非法阈值弹提示", len(warnings) == 1, warnings)

    # Case D: all greedy -> warning shown, cfg still returned (engine skips greedy)
    warnings.clear()
    root.greedy_threshold_var.set("90")
    root.pair_rows[0]["greedy"].set(True)
    root.pair_rows[1]["greedy"].set(True)
    cfg_all = root._make_cfg()
    check("全勾仍返回 cfg", cfg_all is not None and cfg_all.key_greedy == [True, True],
          cfg_all.key_greedy if cfg_all else None)
    check("全勾弹锚提示", len(warnings) == 1, warnings)
finally:
    root.destroy()

print("FAILURES:", fails if fails else "none")
sys.exit(1 if fails else 0)
