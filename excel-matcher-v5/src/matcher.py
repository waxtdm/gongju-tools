# -*- coding: utf-8 -*-
"""
Excel 双表比对引擎 (V5 · 提速版，规则与 V5 完全一致)
--------------------------------
规则回顾：
1) 关联条件：文本列精准相等 + 日期时间列只取年月日（时分秒不参与关联）。
2) 两列判断：判断结果（容差X）= 表2时间 <= 表1时间+容差 ? 正常 : 违规；
   判断结果（无容差）= 只看先后，表2晚于表1即违规。没匹配上两列都留空。
3) 表1行数不变；同名同日多条取完整时间差最小一条。
4) .xls 老格式也能读（xlrd 转内存工作簿，只搬数据，输出统一 .xlsx）；
   每个文件的处理耗时会记入结果与日志。

提速做法（只换实现，不动规则）：
- 整表一次性批量读值（iter_rows），不再逐格 ws.cell 取值；
- 每个时间值只解析一次、每个文本键只算一次（带缓存）；
- 写回时源单元格样式只复制一次并缓存复用，不再每写一格复制五件样式；
- 进度回调节流（每 200 行一次），避免界面被进度消息淹没。

另带文件夹批量处理：list_batch_files / run_batch（见文件末尾）。
"""
from __future__ import annotations

import copy
import os
import re
import time
import datetime as _dt
from dataclasses import dataclass, field
from typing import Any, Callable, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# ---------- 日期时间解析（精确到秒；纯日期按 00:00:00） ----------
_DT_FORMATS = (
    "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y.%m.%d %H:%M:%S",
    "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M", "%Y.%m.%d %H:%M",
    "%Y-%m-%dT%H:%M:%S", "%Y年%m月%d日 %H:%M:%S", "%Y年%m月%d日 %H:%M",
    "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日",
)

def parse_datetime(value: Any) -> Optional[_dt.datetime]:
    if value is None:
        return None
    if isinstance(value, _dt.datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, _dt.date):
        return _dt.datetime(value.year, value.month, value.day)
    if isinstance(value, _dt.time):
        # 只有时分秒没有日期：统一挂到 2000-01-01 参与比较
        return _dt.datetime(2000, 1, 1, value.hour, value.minute, value.second)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20000 <= float(value) <= 60000:  # Excel 日期时间序列号
            return _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(value))
        if 0 <= float(value) < 1:  # Excel 纯时间序列号（小数部分）
            return _dt.datetime(2000, 1, 1) + _dt.timedelta(days=float(value))
        return None
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        if re.fullmatch(r"\d{8}", s):
            try:
                return _dt.datetime.strptime(s, "%Y%m%d")
            except ValueError:
                return None
        if re.fullmatch(r"\d{1,2}:\d{2}(:\d{2})?", s):  # 只有时间 19:15 / 19:15:26
            try:
                fmt = "%H:%M:%S" if s.count(":") == 2 else "%H:%M"
                t = _dt.datetime.strptime(s, fmt)
                return _dt.datetime(2000, 1, 1, t.hour, t.minute, t.second)
            except ValueError:
                return None
        for fmt in _DT_FORMATS:
            try:
                return _dt.datetime.strptime(s, fmt)
            except ValueError:
                continue
        try:
            return _dt.datetime.fromisoformat(s).replace(tzinfo=None)
        except ValueError:
            return None
    return None


# ---------- 文本精准相等 ----------
_FULLWIDTH = str.maketrans(
    "０１２３４５６７８９ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ　",
    "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz ",
)

def text_key(value: Any) -> str:
    """精准匹配用的键：去首尾空格、全角转半角，其余逐字相等。"""
    if value is None:
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return str(int(value)) if float(value) == int(float(value)) else str(value)
    return str(value).strip().translate(_FULLWIDTH)


# ---------- 配置 ----------
_UNIT_SECONDS = {"秒": 1, "分钟": 60, "分": 60, "小时": 3600, "天": 86400}

@dataclass
class MatchConfig:
    sheet1: str
    sheet2: str
    key_pairs: list = field(default_factory=list)  # [(表1列号, 表2列号), ...]
    header_row: int = 1
    time_value: float = 10     # 判断用的容差数值，可带小数，界面自由填写
    time_unit: str = "秒"      # 秒/分钟/小时/天

    @property
    def tolerance_seconds(self) -> float:
        unit = str(self.time_unit).strip()
        if unit not in _UNIT_SECONDS:
            raise ValueError(f"时间单位不支持：{self.time_unit}（可用：秒/分钟/小时/天）")
        return float(self.time_value) * _UNIT_SECONDS[unit]

    def tolerance_text(self) -> str:
        v = self.time_value
        v = int(v) if float(v) == int(float(v)) else v
        return f"{v}{self.time_unit}"

    def validate(self):
        if not self.key_pairs:
            raise ValueError("至少要指定 1 对对比列")
        if float(self.time_value) < 0:
            raise ValueError("时间容差不能为负")
        _ = self.tolerance_seconds


@dataclass
class MatchResult:
    total_s1: int = 0
    matched_rows: int = 0
    unmatched_rows: int = 0
    normal_rows: int = 0       # 带容差判断：正常行数
    violation_rows: int = 0    # 带容差判断：违规行数
    raw_normal_rows: int = 0   # 无容差判断：正常行数
    raw_violation_rows: int = 0  # 无容差判断：违规行数
    elapsed_seconds: float = 0.0  # 本文件处理耗时（秒）


def humanize_duration(sec: float) -> str:
    if sec < 60:
        return f"{sec:.1f} 秒"
    m, s = divmod(int(round(sec)), 60)
    return f"{m} 分 {s} 秒" if s else f"{m} 分钟"


# ---------- 样式缓存 ----------
def _style_tuple(cell):
    """把一个单元格的样式复制成元组缓存起来，之后同源格子反复写也不再重复复制。"""
    if cell is None or not cell.has_style:
        return None
    return (copy.copy(cell.font), copy.copy(cell.fill), copy.copy(cell.border),
            copy.copy(cell.alignment), cell.number_format, copy.copy(cell.protection))


def _apply_style(cell, style):
    if style is None:
        return
    cell.font, cell.fill, cell.border, cell.alignment, cell.number_format, cell.protection = style


# ---------- 读文件（含 .xls 老格式） ----------
def _is_xls(path: str) -> bool:
    return str(path).lower().endswith(".xls")


def _convert_xls(path: str):
    """把 .xls（二进制老格式）读成 openpyxl 工作簿：只搬数据值（含日期），
    老格式的样式 openpyxl 体系读不出来，不搬；后续流程与 .xlsx 完全一致，输出统一 .xlsx。"""
    import xlrd
    from openpyxl import Workbook as _WB
    book = xlrd.open_workbook(path)
    wb = _WB()
    wb.remove(wb.active)
    for si in range(book.nsheets):
        sh = book.sheet_by_index(si)
        ws = wb.create_sheet(title=sh.name)
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_ERROR):
                    continue
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                    except Exception:
                        continue
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                ws.cell(row=r + 1, column=c + 1, value=v)
    if not wb.sheetnames:
        wb.create_sheet("Sheet1")
    return wb


def _load_workbook(path: str):
    if _is_xls(path):
        return _convert_xls(path)
    return load_workbook(path)


def read_sheet_names(path: str) -> list:
    """给界面用：读工作表名列表，.xls 也能读。"""
    if _is_xls(path):
        import xlrd
        book = xlrd.open_workbook(path, on_demand=True)
        names = book.sheet_names()
        book.release_resources()
        return names
    wb = load_workbook(path, read_only=True)
    names = wb.sheetnames
    wb.close()
    return names


def read_headers(path: str, sheet: str, header_row: int = 1) -> list:
    """给界面用：读某表头行的原始值列表，.xls 也能读。"""
    if _is_xls(path):
        import xlrd
        book = xlrd.open_workbook(path, on_demand=True)
        sh = book.sheet_by_name(sheet)
        vals = []
        if sh.nrows >= header_row:
            for c in range(sh.ncols):
                v = sh.cell(header_row - 1, c).value
                vals.append(None if v == "" else v)
        book.release_resources()
        return vals
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    vals = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    wb.close()
    return vals


def output_path_for(input_path: str, out_dir: Optional[str] = None) -> str:
    """结果文件路径：原名_匹配结果；.xls 输入的结果统一存 .xlsx。"""
    folder = out_dir if out_dir is not None else os.path.dirname(os.path.abspath(input_path))
    stem = os.path.splitext(os.path.basename(input_path))[0]
    ext = ".xlsx" if _is_xls(input_path) else os.path.splitext(input_path)[1]
    return os.path.join(folder, f"{stem}_匹配结果{ext}")


# ---------- 主流程 ----------
def run_match(input_path: str, output_path: str, cfg: MatchConfig,
              log: Callable[[str], None] = print,
              progress: Optional[Callable[[int, int], None]] = None) -> MatchResult:
    _t0 = time.perf_counter()
    cfg.validate()
    wb = _load_workbook(input_path)
    if cfg.sheet1 not in wb.sheetnames or cfg.sheet2 not in wb.sheetnames:
        raise ValueError(f"找不到工作表：现有 {wb.sheetnames}，需要 {cfg.sheet1} / {cfg.sheet2}")
    ws1, ws2 = wb[cfg.sheet1], wb[cfg.sheet2]
    tol = cfg.tolerance_seconds
    data_start = cfg.header_row + 1

    # 整表批量读值（这是提速的大头：逐格取值的开销远大于比对本身）
    vals1 = list(ws1.iter_rows(min_row=data_start, max_row=ws1.max_row, values_only=True))
    raw2 = list(ws2.iter_rows(min_row=data_start, max_row=ws2.max_row, values_only=True))
    s1_rows = [data_start + i for i in range(len(vals1))]
    s2_rows, vals2 = [], []
    for i, rowvals in enumerate(raw2):
        if any(v is not None for v in rowvals):
            s2_rows.append(data_start + i)
            vals2.append(rowvals)
    s2_pos = {r: i for i, r in enumerate(s2_rows)}  # 表2行号 -> vals2 下标

    def col_first_nonempty(vals_list, col):
        # 空字符串/空白字符串不算“非空值”，必须跳过继续找（2507.xls 的教训：
        # 表2 日期列前 16 行是 '' 文本格，旧逻辑把它当第一个值、解析失败，
        # 把日期对误判成文本对，整表 0 匹配）
        for rv in vals_list:
            v = rv[col - 1] if col - 1 < len(rv) else None
            if v is None:
                continue
            if isinstance(v, str) and v.strip() == "":
                continue
            return v
        return None

    # 每对列判型：两边第一个非空值都是日期时间 -> 时间对，其余 -> 文本对
    pair_is_time = []
    for a, b in cfg.key_pairs:
        v1 = col_first_nonempty(vals1, a)
        v2 = col_first_nonempty(vals2, b)
        pair_is_time.append(parse_datetime(v1) is not None and parse_datetime(v2) is not None)
    time_pos = [i for i, t in enumerate(pair_is_time) if t]

    # 带缓存的取值：同一值只解析/只算键一次
    dt_cache: dict = {}
    tk_cache: dict = {}

    def get_dt(v):
        if v is None:
            return None
        try:
            if v in dt_cache:
                return dt_cache[v]
        except TypeError:
            return parse_datetime(v)
        d = parse_datetime(v)
        dt_cache[v] = d
        return d

    def get_tk(v):
        if v is None:
            return ""
        try:
            if v in tk_cache:
                return tk_cache[v]
        except TypeError:
            return text_key(v)
        t = text_key(v)
        tk_cache[v] = t
        return t

    def assoc_key(rowvals, cols):
        """关联键：文本列精准键 + 时间列的年月日。时间解析不出 -> None。"""
        parts = []
        for i, col in enumerate(cols):
            v = rowvals[col - 1] if col - 1 < len(rowvals) else None
            if pair_is_time[i]:
                d = get_dt(v)
                if d is None:
                    return None
                parts.append("D:" + d.date().isoformat())
            else:
                parts.append("T:" + get_tk(v))
        return tuple(parts)

    def times_of(rowvals, cols):
        # cols 已经只是时间对的列号（按 time_pos 顺序），直接逐个取
        return [get_dt(rowvals[c - 1]) if c - 1 < len(rowvals) else None
                for c in cols]

    s1_cols = [a for a, _ in cfg.key_pairs]
    s2_cols = [b for _, b in cfg.key_pairs]
    s1_time_cols = [cfg.key_pairs[i][0] for i in time_pos]
    s2_time_cols = [cfg.key_pairs[i][1] for i in time_pos]

    # 表2：关联键索引 + 每行完整时间（各只算一次）
    s2_times = [times_of(rv, s2_time_cols) for rv in vals2]
    index: dict = {}
    for idx, rv in enumerate(vals2):
        k = assoc_key(rv, s2_cols)
        if k is not None:
            index.setdefault(k, []).append(idx)

    result = MatchResult(total_s1=len(s1_rows))
    chosen = {}  # vals1 下标 -> (vals2 下标, 判断结果或None)
    total = len(vals1)
    for n, rv in enumerate(vals1):
        if progress and (n % 200 == 0 or n == total - 1):
            progress(n + 1, total)
        k = assoc_key(rv, s1_cols)
        if k is None:
            continue
        bucket = index.get(k)
        if not bucket:
            continue
        t1 = times_of(rv, s1_time_cols)
        best_idx, best_diff = None, None
        for idx in bucket:
            if time_pos:
                diff = sum(abs((a - b).total_seconds()) for a, b in zip(t1, s2_times[idx])
                           if a is not None and b is not None)
            else:
                diff = 0.0
            if best_diff is None or diff < best_diff:
                best_idx, best_diff = idx, diff
        # 两套判断：带容差（表2 <= 表1+容差 为正常）与无容差（只看先后，表2晚于表1即违规）
        verdict = verdict_raw = None
        if time_pos and t1[0] is not None and s2_times[best_idx][0] is not None:
            t2_first = s2_times[best_idx][0]
            verdict = "正常" if t2_first <= t1[0] + _dt.timedelta(seconds=tol) else "违规"
            verdict_raw = "正常" if t2_first <= t1[0] else "违规"
        chosen[n] = (best_idx, verdict, verdict_raw)

    result.matched_rows = len(chosen)
    result.unmatched_rows = result.total_s1 - result.matched_rows
    result.normal_rows = sum(1 for _, v, _ in chosen.values() if v == "正常")
    result.violation_rows = sum(1 for _, v, _ in chosen.values() if v == "违规")
    result.raw_normal_rows = sum(1 for _, _, v in chosen.values() if v == "正常")
    result.raw_violation_rows = sum(1 for _, _, v in chosen.values() if v == "违规")

    # 写回：先追加表头，再逐行写匹配到的数据，最后加判断结果列
    from openpyxl.styles import PatternFill, Font
    s2_max_col = ws2.max_column
    append_start = ws1.max_column + 1
    for c in range(1, s2_max_col + 1):
        src = ws2.cell(cfg.header_row, c)
        dst = ws1.cell(cfg.header_row, append_start + c - 1)
        dst.value = src.value
        _apply_style(dst, _style_tuple(src))
        letter1, letter2 = get_column_letter(c), get_column_letter(append_start + c - 1)
        if letter1 in ws2.column_dimensions and ws2.column_dimensions[letter1].width:
            ws1.column_dimensions[letter2].width = ws2.column_dimensions[letter1].width
    verdict_col = raw_col = None
    if time_pos:
        verdict_col = append_start + s2_max_col
        raw_col = verdict_col + 1
        for col, title, width in (
                (verdict_col, f"判断结果（容差{cfg.tolerance_text()}）", 18),
                (raw_col, "判断结果（无容差）", 15)):
            hcell = ws1.cell(cfg.header_row, col)
            hcell.value = title
            hcell.font = Font(bold=True)
            hcell.fill = PatternFill("solid", fgColor="FFF2CC")
            ws1.column_dimensions[get_column_letter(col)].width = width

    style_cache: dict = {}
    for n, (idx, verdict, verdict_raw) in chosen.items():
        r1 = s1_rows[n]
        r2 = s2_rows[idx]
        rowvals = vals2[idx]
        for c in range(1, s2_max_col + 1):
            dst = ws1.cell(r1, append_start + c - 1)
            dst.value = rowvals[c - 1] if c - 1 < len(rowvals) else None
            cache_key = (r2, c)
            if cache_key not in style_cache:
                style_cache[cache_key] = _style_tuple(ws2.cell(r2, c))
            _apply_style(dst, style_cache[cache_key])
        if verdict_col is not None and verdict is not None:
            ws1.cell(r1, verdict_col).value = verdict
        if raw_col is not None and verdict_raw is not None:
            ws1.cell(r1, raw_col).value = verdict_raw

    wb.save(output_path)
    result.elapsed_seconds = time.perf_counter() - _t0
    msg = (f"完成：表1共 {result.total_s1} 行，匹配上 {result.matched_rows} 行"
           f"（容差判断 正常 {result.normal_rows}，违规 {result.violation_rows}；"
           f"无容差 正常 {result.raw_normal_rows}，违规 {result.raw_violation_rows}），"
           f"没匹配上 {result.unmatched_rows} 行（后面留空）；行数不变；"
           f"用时 {humanize_duration(result.elapsed_seconds)}。已保存: {output_path}")
    log(msg)
    return result


# ---------- 文件夹批量处理 ----------
BATCH_OUTPUT_DIRNAME = "匹配结果"

def list_batch_files(folder: str) -> list:
    """列出文件夹（只看本层，不进子文件夹）里待处理的 Excel：
    跳过 Excel 临时文件(~$开头）和已经是结果的文件(_匹配结果结尾)。"""
    out = []
    for name in sorted(os.listdir(folder)):
        p = os.path.join(folder, name)
        if not os.path.isfile(p) or name.startswith("~$"):
            continue
        low = name.lower()
        if not (low.endswith(".xlsx") or low.endswith(".xlsm") or low.endswith(".xls")):
            continue
        if os.path.splitext(name)[0].endswith("_匹配结果"):
            continue
        out.append(p)
    return out


def run_batch(folder: str, cfg: MatchConfig,
              log: Callable[[str], None] = print,
              progress: Optional[Callable[[int, int], None]] = None):
    """按同一套配置（工作表名+列对+阀值）逐个处理文件夹里的文件。
    要求各文件结构一致（同一个模板出来的）。单个文件失败只记录、不中断。
    结果统一放进 folder/匹配结果/ 子文件夹。返回 (输出文件夹, 记录列表)。"""
    files = list_batch_files(folder)
    out_dir = os.path.join(folder, BATCH_OUTPUT_DIRNAME)
    os.makedirs(out_dir, exist_ok=True)
    records = []
    batch_t0 = time.perf_counter()
    for i, path in enumerate(files, start=1):
        if progress:
            progress(i, len(files))
        name = os.path.basename(path)
        out_path = output_path_for(path, out_dir)
        file_t0 = time.perf_counter()
        try:
            res = run_match(path, out_path, cfg, log=lambda m: None)
            elapsed = time.perf_counter() - file_t0
            records.append({"file": name, "ok": True, "result": res, "error": "",
                            "elapsed": res.elapsed_seconds})
            log(f"[{i}/{len(files)}] {name}：匹配 {res.matched_rows}/{res.total_s1}"
                f"（正常 {res.normal_rows}，违规 {res.violation_rows}），"
                f"用时 {humanize_duration(elapsed)} -> {out_path}")
        except Exception as e:
            elapsed = time.perf_counter() - file_t0
            records.append({"file": name, "ok": False, "result": None, "error": str(e),
                            "elapsed": elapsed})
            log(f"[{i}/{len(files)}] {name}：处理失败，已跳过"
                f"（用时 {humanize_duration(elapsed)}） —— {e}")
    ok_n = sum(1 for r in records if r["ok"])
    log(f"批量完成：共 {len(files)} 个文件，成功 {ok_n} 个，失败 {len(files) - ok_n} 个；"
        f"总用时 {humanize_duration(time.perf_counter() - batch_t0)}；结果都在 {out_dir}")
    return out_dir, records
