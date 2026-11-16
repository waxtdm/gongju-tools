# -*- coding: utf-8 -*-
"""
Excel 双表比对工具 V5 —— 界面
关联：文本精准相等 + 日期只取年月日；判断：按两表时间先后+容差出「判断结果」列（正常/违规）。
支持两种模式：单个文件 / 文件夹批量（同一套配置逐个处理，结果放进「匹配结果」子文件夹）。
贪心：每对对比列后可勾「贪心」，第二轮放宽已勾的对；相似度阈值默认 90%，填 0 不卡名字。
"""
import os
import sys
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from matcher import (MatchConfig, run_match, list_batch_files, run_batch,  # noqa: E402
                     read_sheet_names, read_headers, output_path_for, humanize_duration)

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:
    load_workbook = None


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Excel 双表比对工具 V5")
        self.geometry("780x680")
        self.minsize(740, 640)

        self.mode_var = tk.StringVar(value="single")   # single | folder
        self.file_path = tk.StringVar()
        self.sheet1_var = tk.StringVar()
        self.sheet2_var = tk.StringVar()
        self.time_value_var = tk.StringVar(value="10")
        self.time_unit_var = tk.StringVar(value="秒")
        self.greedy_threshold_var = tk.StringVar(value="90")   # 贪心相似度阈值（%），默认 90；填 0 不卡名字
        self._col_maps = {"s1": {}, "s2": {}}
        self._headers = {"s1": [], "s2": []}
        self._structure_path = ""   # 用哪个文件来读工作表/表头（批量时=文件夹里的第一个文件）
        self.pair_rows = []

        self._build_ui()
        self._add_pair()
        self._add_pair()

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}
        frm = ttk.Frame(self); frm.pack(fill="both", expand=True, padx=10, pady=8)

        ttk.Label(frm, text="1）选择要处理的文件或文件夹", font=("", 10, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", **pad)
        mframe = ttk.Frame(frm); mframe.grid(row=1, column=0, columnspan=3, sticky="w", **pad)
        ttk.Radiobutton(mframe, text="单个文件", variable=self.mode_var, value="single",
                        command=self._on_mode_change).pack(side="left")
        ttk.Radiobutton(mframe, text="文件夹批量（文件夹里每个 Excel 都处理，配置只设一次）",
                        variable=self.mode_var, value="folder",
                        command=self._on_mode_change).pack(side="left", padx=12)
        ttk.Entry(frm, textvariable=self.file_path, width=74).grid(row=2, column=0, columnspan=2, sticky="ew", **pad)
        self.btn_browse = ttk.Button(frm, text="浏览…", command=self._pick)
        self.btn_browse.grid(row=2, column=2, **pad)

        ttk.Label(frm, text="2）选择工作表（批量时按文件夹里第一个文件的结构来选，其余文件需结构一致）",
                  font=("", 10, "bold")).grid(row=3, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(frm, text="表1（主表，数据加在它后面）：").grid(row=4, column=0, sticky="w", **pad)
        self.cb_s1 = ttk.Combobox(frm, textvariable=self.sheet1_var, state="readonly", width=28)
        self.cb_s1.grid(row=4, column=1, sticky="w", **pad)
        self.cb_s1.bind("<<ComboboxSelected>>", lambda e: self._refresh_columns())
        ttk.Label(frm, text="表2（被匹配表）：").grid(row=5, column=0, sticky="w", **pad)
        self.cb_s2 = ttk.Combobox(frm, textvariable=self.sheet2_var, state="readonly", width=28)
        self.cb_s2.grid(row=5, column=1, sticky="w", **pad)
        self.cb_s2.bind("<<ComboboxSelected>>", lambda e: self._refresh_columns())

        ttk.Label(frm, text="3）组合对比列：每行一对（表1一列 ↔ 表2一列），几列组合自己定",
                  font=("", 10, "bold")).grid(row=6, column=0, columnspan=3, sticky="w", **pad)
        self.pairs_frame = ttk.Frame(frm)
        self.pairs_frame.grid(row=7, column=0, columnspan=3, sticky="ew", **pad)
        ttk.Button(frm, text="＋ 增加一对对比列", command=self._add_pair).grid(row=8, column=0, sticky="w", **pad)
        ttk.Label(frm, text="文本列精准相等、日期时间列只取年月日，两样都对上才算关联成功",
                  foreground="#666").grid(row=8, column=1, columnspan=2, sticky="w", **pad)

        ttk.Label(frm, text="4）判断容差（不参与关联，只用于判断结果列）", font=("", 10, "bold")).grid(row=9, column=0, columnspan=3, sticky="w", **pad)
        tframe = ttk.Frame(frm); tframe.grid(row=10, column=0, columnspan=3, sticky="w", **pad)
        ttk.Entry(tframe, textvariable=self.time_value_var, width=9).pack(side="left", padx=8)
        ttk.Combobox(tframe, textvariable=self.time_unit_var, state="readonly", width=6,
                     values=["秒", "分钟", "小时", "天"]).pack(side="left")
        ttk.Label(tframe, text="判断规则：表2时间 <= 表1时间+容差 为【正常】，晚于它为【违规】；数值可带小数").pack(side="left", padx=6)

        gframe = ttk.Frame(frm); gframe.grid(row=11, column=0, columnspan=3, sticky="w", **pad)
        ttk.Label(gframe, text="贪心相似度阈值：").pack(side="left", padx=8)
        ttk.Entry(gframe, textvariable=self.greedy_threshold_var, width=6).pack(side="left")
        ttk.Label(gframe, text="%（默认 90，填 0 不卡名字；只对勾了贪心的文本对有效；三对全勾时贪心不跑，至少留一对当锚）").pack(side="left", padx=6)

        self.btn_run = ttk.Button(frm, text="开始比对", command=self._run)
        self.btn_run.grid(row=12, column=0, columnspan=3, pady=10)
        self.bar = ttk.Progressbar(frm, mode="determinate", length=700)
        self.bar.grid(row=13, column=0, columnspan=3, **pad)
        self.log_box = tk.Text(frm, height=8, width=94, state="disabled")
        self.log_box.grid(row=14, column=0, columnspan=3, **pad)
        frm.columnconfigure(1, weight=1)

    # ---------- 列对增删 ----------
    def _add_pair(self, v1_text=None, v2_text=None):
        row_frame = ttk.Frame(self.pairs_frame)
        row_frame.pack(fill="x", pady=2)
        ttk.Label(row_frame, text="第1对：  表1列").pack(side="left")
        v1, v2 = tk.StringVar(value=v1_text or ""), tk.StringVar(value=v2_text or "")
        cb1 = ttk.Combobox(row_frame, textvariable=v1, state="readonly", width=30, values=self._headers["s1"])
        cb1.pack(side="left", padx=4)
        ttk.Label(row_frame, text="↔  表2列").pack(side="left")
        cb2 = ttk.Combobox(row_frame, textvariable=v2, state="readonly", width=30, values=self._headers["s2"])
        cb2.pack(side="left", padx=4)
        gvar = tk.BooleanVar(value=False)
        ttk.Checkbutton(row_frame, text="贪心", variable=gvar).pack(side="left", padx=4)
        item = {"frame": row_frame, "v1": v1, "v2": v2, "cb1": cb1, "cb2": cb2, "greedy": gvar}
        ttk.Button(row_frame, text="删除", width=6,
                   command=lambda it=item: self._remove_pair(it)).pack(side="left", padx=4)
        self.pair_rows.append(item)
        self._renumber_pairs()
        if self._headers["s1"] and not v1_text:
            v1.set(self._headers["s1"][min(len(self.pair_rows) - 1, len(self._headers["s1"]) - 1)])
        if self._headers["s2"] and not v2_text:
            v2.set(self._headers["s2"][min(len(self.pair_rows) - 1, len(self._headers["s2"]) - 1)])

    def _remove_pair(self, item):
        if len(self.pair_rows) <= 1:
            messagebox.showwarning("提示", "至少保留 1 对对比列")
            return
        item["frame"].destroy()
        self.pair_rows.remove(item)
        self._renumber_pairs()

    def _renumber_pairs(self):
        for i, item in enumerate(self.pair_rows, start=1):
            item["frame"].winfo_children()[0].configure(text=f"第{i}对：  表1列")

    # ---------- 选择文件/文件夹 ----------
    def _on_mode_change(self):
        self.file_path.set("")
        self._structure_path = ""
        self.cb_s1["values"] = []
        self.cb_s2["values"] = []

    def _pick(self):
        if self.mode_var.get() == "folder":
            folder = filedialog.askdirectory(title="选择要批量处理的文件夹")
            if not folder:
                return
            files = list_batch_files(folder)
            if not files:
                messagebox.showwarning("提示", "这个文件夹里没有待处理的 Excel 文件（.xlsx/.xlsm/.xls）")
                return
            self.file_path.set(folder)
            self._structure_path = files[0]
            self._log(f"批量模式：共 {len(files)} 个文件待处理，结构按第一个文件 [{os.path.basename(files[0])}] 来选")
            self._load_sheets(self._structure_path)
        else:
            path = filedialog.askopenfilename(
                title="选择 Excel 文件",
                filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls"), ("所有文件", "*.*")])
            if not path:
                return
            self.file_path.set(path)
            self._structure_path = path
            self._load_sheets(path)

    def _load_sheets(self, path):
        try:
            names = read_sheet_names(path)
        except Exception as e:
            messagebox.showerror("打开失败", f"无法读取该文件：\n{e}")
            return
        self.cb_s1["values"] = names
        self.cb_s2["values"] = names
        if len(names) >= 2:
            self.sheet1_var.set(names[0]); self.sheet2_var.set(names[1])
        elif names:
            self.sheet1_var.set(names[0])
        self._log(f"已加载：{os.path.basename(path)}，工作表：{names}")
        self._refresh_columns()

    def _headers_of(self, sheet):
        vals = read_headers(self._structure_path, sheet)
        return [f"{get_column_letter(i + 1)} - {v if v is not None else '(无表头)'}"
                for i, v in enumerate(vals)]

    def _refresh_columns(self):
        if not self._structure_path or not self.sheet1_var.get() or not self.sheet2_var.get():
            return
        try:
            h1 = self._headers_of(self.sheet1_var.get())
            h2 = self._headers_of(self.sheet2_var.get())
        except Exception as e:
            self._log(f"读取表头失败：{e}")
            return
        self._headers = {"s1": h1, "s2": h2}
        self._col_maps = {"s1": {h: i + 1 for i, h in enumerate(h1)},
                          "s2": {h: i + 1 for i, h in enumerate(h2)}}
        for i, item in enumerate(self.pair_rows):
            item["cb1"]["values"] = h1
            item["cb2"]["values"] = h2
            if item["v1"].get() not in h1 and h1:
                item["v1"].set(h1[min(i, len(h1) - 1)])
            if item["v2"].get() not in h2 and h2:
                item["v2"].set(h2[min(i, len(h2) - 1)])

    def _log(self, msg):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", str(msg) + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    # ---------- 运行 ----------
    def _make_cfg(self):
        try:
            time_value = float(self.time_value_var.get().strip())
            if time_value < 0:
                raise ValueError
        except (ValueError, AttributeError):
            messagebox.showwarning("提示", "判断容差请填一个不小于 0 的数字（可带小数，如 1.5）")
            return None
        try:
            thr_pct = float(self.greedy_threshold_var.get().strip())
            if not (0 <= thr_pct <= 100):
                raise ValueError
        except (ValueError, AttributeError):
            messagebox.showwarning("提示", "贪心相似度阈值请填 0–100 的数字（默认 90，填 0 不卡名字）")
            return None
        try:
            pairs = [(self._col_maps["s1"][it["v1"].get()], self._col_maps["s2"][it["v2"].get()])
                     for it in self.pair_rows]
            key_greedy = [bool(it["greedy"].get()) for it in self.pair_rows]
            if key_greedy and all(key_greedy):
                messagebox.showwarning("提示", "贪心全勾了：至少留一对不勾当锚，全勾时第二轮贪心不跑、只做全匹配")
            return MatchConfig(sheet1=self.sheet1_var.get(), sheet2=self.sheet2_var.get(),
                               key_pairs=pairs, key_greedy=key_greedy,
                               greedy_sim_threshold=thr_pct / 100.0,
                               time_value=time_value,
                               time_unit=self.time_unit_var.get())
        except Exception:
            messagebox.showwarning("提示", "请把两个工作表和每一对对比列都选好")
            return None

    def _run(self):
        target = self.file_path.get()
        if not target:
            messagebox.showwarning("提示", "请先选择文件或文件夹")
            return
        cfg = self._make_cfg()
        if cfg is None:
            return
        self.btn_run.configure(state="disabled")
        self.bar["value"] = 0

        if self.mode_var.get() == "folder":
            self._run_batch(target, cfg)
        else:
            self._run_single(target, cfg)

    def _run_single(self, path, cfg):
        out_path = output_path_for(path)
        self._log("开始比对…")

        def progress(done, total):
            self.after(0, lambda: self.bar.configure(maximum=total, value=done))

        def worker():
            try:
                res = run_match(path, out_path, cfg,
                                log=lambda m: self.after(0, self._log, m),
                                progress=progress)
                greedy_line = (f"其中贪心 {res.greedy_rows} 行（结果里「匹配方式」列有标注）\n"
                               if res.greedy_rows else "")
                msg = (f"比对完成！用时 {humanize_duration(res.elapsed_seconds)}\n\n表1共 {res.total_s1} 行（行数不变）\n"
                       f"匹配上 {res.matched_rows} 行\n"
                       f"{greedy_line}"
                       f"容差判断：正常 {res.normal_rows} / 违规 {res.violation_rows}\n"
                       f"无容差判断：正常 {res.raw_normal_rows} / 违规 {res.raw_violation_rows}\n"
                       f"没匹配上 {res.unmatched_rows} 行（后面留空）\n\n结果文件：\n{out_path}")
                self.after(0, lambda: messagebox.showinfo("完成", msg))
            except Exception:
                self.after(0, self._log, traceback.format_exc())
                self.after(0, lambda: messagebox.showerror("出错", "比对失败，详情见下方日志"))
            finally:
                self.after(0, lambda: self.btn_run.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()

    def _run_batch(self, folder, cfg):
        self._log("开始批量处理…")

        def progress(i, total):
            self.after(0, lambda: self.bar.configure(maximum=total, value=i))

        def worker():
            try:
                out_dir, records = run_batch(
                    folder, cfg,
                    log=lambda m: self.after(0, self._log, m),
                    progress=progress)
                ok = [r for r in records if r["ok"]]
                bad = [r for r in records if not r["ok"]]
                tot_m = sum(r["result"].matched_rows for r in ok)
                tot_g = sum(r["result"].greedy_rows for r in ok)
                tot_n = sum(r["result"].normal_rows for r in ok)
                tot_v = sum(r["result"].violation_rows for r in ok)
                tot_t = sum(r.get("elapsed", 0) for r in records)
                msg = (f"批量处理完成！总用时 {humanize_duration(tot_t)}（每个文件的用时见下方日志）\n\n"
                       f"共 {len(records)} 个文件：成功 {len(ok)} 个，失败 {len(bad)} 个\n"
                       f"成功文件合计匹配 {tot_m} 行（其中贪心 {tot_g} 行，容差判断 正常 {tot_n} / 违规 {tot_v}）\n\n结果文件夹：\n{out_dir}")
                if bad:
                    msg += "\n\n失败文件（详情见下方日志）：" + "、".join(r["file"] for r in bad)
                self.after(0, lambda: messagebox.showinfo("批量完成", msg))
            except Exception:
                self.after(0, self._log, traceback.format_exc())
                self.after(0, lambda: messagebox.showerror("出错", "批量处理失败，详情见下方日志"))
            finally:
                self.after(0, lambda: self.btn_run.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    if load_workbook is None:
        tk.Tk().withdraw()
        messagebox.showerror("缺少依赖", "缺少 openpyxl，请先运行: pip install openpyxl")
        sys.exit(1)
    App().mainloop()
