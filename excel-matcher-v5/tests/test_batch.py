# -*- coding: utf-8 -*-
"""批量处理专项测试：文件筛选（跳过 ~$ 临时文件/旧结果/子文件夹）、坏文件不中断、结果进子文件夹"""
import os
import shutil
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from openpyxl import load_workbook
from matcher import MatchConfig, list_batch_files, run_batch

SAMPLE = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "sample", "示例_待比对.xlsx"))
FOLDER = "/tmp/batch_test_v5"


def main():
    shutil.rmtree(FOLDER, ignore_errors=True)
    os.makedirs(FOLDER)
    shutil.copy(SAMPLE, f"{FOLDER}/甲.xlsx")
    shutil.copy(SAMPLE, f"{FOLDER}/乙.xlsx")
    shutil.copy(SAMPLE, f"{FOLDER}/~$甲.xlsx")           # Excel 临时文件，跳过
    shutil.copy(SAMPLE, f"{FOLDER}/旧的_匹配结果.xlsx")   # 旧结果，跳过
    open(f"{FOLDER}/坏文件.xlsx", "w").write("not an excel")  # 坏文件，失败但不中断
    os.makedirs(f"{FOLDER}/子文件夹")
    shutil.copy(SAMPLE, f"{FOLDER}/子文件夹/丙.xlsx")     # 子文件夹不处理

    names = {os.path.basename(f) for f in list_batch_files(FOLDER)}
    assert names == {"甲.xlsx", "乙.xlsx", "坏文件.xlsx"}, names

    cfg = MatchConfig(sheet1="登记表", sheet2="消费记录", key_pairs=[(1, 4), (3, 5)],
                      time_value=10, time_unit="秒")
    out_dir, records = run_batch(FOLDER, cfg, log=lambda m: None)
    ok = [r for r in records if r["ok"]]
    bad = [r for r in records if not r["ok"]]
    assert len(ok) == 2 and len(bad) == 1 and bad[0]["file"] == "坏文件.xlsx", records
    assert out_dir == os.path.join(FOLDER, "匹配结果")
    for r in ok:
        assert r["elapsed"] >= 0  # 每个文件都记录了耗时
        p = os.path.join(out_dir, f"{os.path.splitext(r['file'])[0]}_匹配结果.xlsx")
        ws = load_workbook(p)["登记表"]
        assert ws.max_row == 8 and ws.cell(1, 11).value == "判断结果（容差10秒）"
        assert r["result"].matched_rows == 4
    print("批量专项测试通过 ✅")


if __name__ == "__main__":
    main()
