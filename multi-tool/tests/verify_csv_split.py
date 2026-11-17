# -*- coding: utf-8 -*-
# 验证 CSV 拆表输出：单文件模式的 /tmp/csv_split_test_拆分.xlsx。
# openpyxl 普通模式读（NPOI 写的 xlsx，read_only 会因 dimension=A1 只读 1 格）。
from openpyxl import load_workbook

fails = []
def check(name, ok, detail=""):
    print(("PASS " if ok else "FAIL ") + name + (" | " + str(detail) if detail else ""))
    if not ok:
        fails.append(name)

wb = load_workbook("/tmp/csv_split_test_拆分.xlsx")
check("sheets", wb.sheetnames == ["2507", "2598", "2510", "空值"], wb.sheetnames)

ws = wb["2507"]
check("2507 rows", ws.max_row == 5, ws.max_row)  # 表头 + 4 行
hdr = [c.value for c in ws[1]]
check("header", hdr == ["门店", "商品编码", "商品名称", "数量", "身份证号"], hdr)
# 第 2 行：007 前导零、18 位身份证号、数量 10 是数字
r2 = [c.value for c in ws[2]]
check("row2 values", r2[0] == 2507 and r2[1] == "007" and r2[2] == "阿莫西林胶囊"
      and r2[3] == 10 and r2[4] == "110101199001011234", r2)
check("007 is text", ws["B2"].data_type == "s", ws["B2"].data_type)
check("id is text", ws["E2"].data_type == "s", ws["E2"].data_type)
check("qty is number", ws["D2"].data_type == "n", ws["D2"].data_type)
# 第 3 行：引号内逗号完整保留
r3 = [c.value for c in ws[3]]
check("quoted comma", r3[2] == "阿莫西林,胶囊", r3[2])
# 第 4 行：E 形式编号按文本
r4 = [c.value for c in ws[4]]
check("E-form is text", r4[1] == "1.23E+10" and ws["B4"].data_type == "s",
      (r4[1], ws["B4"].data_type))
# 第 5 行：引号内换行完整保留
r5 = [c.value for c in ws[5]]
check("quoted newline", r5[2] == "多行\n说明", repr(r5[2]))
# 2598 第 2 行：3.5 是数字
ws2 = wb["2598"]
check("2598 decimal", ws2["D3"].value == 3.5 and ws2["D3"].data_type == "n",
      (ws2["D3"].value, ws2["D3"].data_type))
# 空值组：1 行
ws3 = wb["空值"]
check("empty group rows", ws3.max_row == 2, ws3.max_row)

print("CSV SPLIT VERIFY ALL PASS" if not fails else "CSV SPLIT VERIFY FAILURES: " + str(fails))
