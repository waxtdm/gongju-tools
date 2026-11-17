# 生成贪心验证小文件 /tmp/greedy_small.xlsx（openpyxl）
# 规则（v6-test3 起）：放宽的文本对须相似度 >= 90%（默认阈值）才算贪心，
# 相似度 = 去空格/括号内容后，相同字数 ÷ 较长一方字数；一个字都对不上直接不配。
# 期望（贪心 [F,T,T]，容差 0 秒）：匹配 5、贪心 4、正常 3、违规 2
#   R1 张三 -> S1 全匹配；R2 李四 -> S2 贪心（放宽日期；S2 差 3 天胜过 S5 差 4 天）
#   R3 王五 -> S3 贪心（放宽商品；滴眼液/滴眼水 9/10=0.9，刚好过线）
#   R4 赵六 -> S4 贪心（放宽日期+商品，2 级；钾片/钾丸 9/10=0.9）
#   R5 陈七 -> S7 贪心（放宽日期）；R6 孙八 无同名，留空
# 期望（只开商品贪心 [F,F,T]）：匹配 2、贪心 1（R1 全匹配，R3 -> S3；
#   R2 的唯一候选 S6 是梨、与香蕉一个字都对不上，门槛拦住、留空）
# 期望（三对全开 [T,T,T]）：匹配 1、贪心 0（没有必卡的锚，第二轮不跑）
from openpyxl import Workbook
from datetime import datetime
wb = Workbook()
ws = wb.active; ws.title = "sheet1"
ws.append(["姓名", "日期", "商品"])
ws.append(["张三", datetime(2025, 1, 1), "苹果"])
ws.append(["李四", datetime(2025, 1, 2), "香蕉"])
ws.append(["王五", datetime(2025, 1, 3), "盐酸左氧氟沙星滴眼液"])
ws.append(["赵六", datetime(2025, 1, 4), "阿莫西林克拉维酸钾片"])
ws.append(["陈七", datetime(2025, 1, 2), "苹果"])
ws.append(["孙八", datetime(2025, 1, 1), "芒果"])
ws2 = wb.create_sheet("Sheet2")
ws2.append(["姓名", "日期", "商品"])
ws2.append(["张三", datetime(2025, 1, 1), "苹果"])
ws2.append(["李四", datetime(2025, 1, 5), "香蕉"])
ws2.append(["王五", datetime(2025, 1, 3), "盐酸左氧氟沙星滴眼水"])
ws2.append(["赵六", datetime(2025, 1, 9), "阿莫西林克拉维酸钾丸"])
ws2.append(["李四", datetime(2025, 1, 6), "香蕉"])
ws2.append(["李四", datetime(2025, 1, 2), "梨"])
ws2.append(["陈七", datetime(2025, 1, 1), "苹果"])
wb.save("/tmp/greedy_small.xlsx")
print("ok")
