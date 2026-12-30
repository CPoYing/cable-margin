"""前段清整:每月原始檔(115XX報價毛利-1.xlsx)→ engine 可用的明細。

規則同「經銷報價毛利SOP」:
1. 取「自製」「其它」兩個工作表
2. 課別只留 經銷長約、經銷專案(「其它」表的欄名是「通路」,視同課別)
3. 刪除營業額 ≤ 0
4. 加上「年月」欄(例 115.10)
5. 合併;可再接上已整理好的總表
不依賴 Streamlit,可單獨測試。
"""
from __future__ import annotations

import io
import re
from collections import Counter
from dataclasses import dataclass, field

import pandas as pd

import engine as E

RAW_MAIN = "自製"
RAW_OTHER = ("其它", "其他")
KEEP = (E.LONG, E.PROJ)
ALIAS = {"通路": "課別"}
NEED = ["成品料號", "品名", "產品群", "課別", "營業額", "銅量"]     # 「其它」表沒有報價毛利


@dataclass
class Part:
    """一個上傳檔整理後的結果。rows 欄名為 (表頭, 第幾次出現)。"""
    file_name: str
    is_raw: bool
    rows: pd.DataFrame
    month: str = ""                       # 原始檔的年月;總表留空
    date_month: str = ""                  # 由過帳日期推得,供核對
    stats: dict = field(default_factory=dict)


def fmt_month(v) -> str:
    """115.1(數字或文字)→ 115.10;115.01 → 115.01。"""
    try:
        return f"{float(str(v).strip()):.2f}"
    except ValueError:
        return ""


def valid_month(s: str) -> bool:
    return bool(re.fullmatch(r"\d{3}\.(0[1-9]|1[0-2])", s))


def month_from_name(name: str) -> str:
    m = re.search(r"(?<!\d)(1\d{2})\.?(0[1-9]|1[0-2])(?!\d)", name)
    return f"{m.group(1)}.{m.group(2)}" if m else ""


def _month_from_dates(s: pd.Series) -> str:
    d = pd.to_datetime(s, errors="coerce").dropna()
    if d.empty:
        return ""
    p = d.dt.to_period("M").mode()[0]
    return f"{p.year - 1911}.{p.month:02d}"


def _keys(headers: list) -> list[tuple[str, int]]:
    seen: Counter = Counter()
    out = []
    for h in headers:
        k = "" if h is None or (not isinstance(h, str) and pd.isna(h)) else str(h).strip()
        k = ALIAS.get(k, k)
        seen[k] += 1
        out.append((k, seen[k]))
    return out


def _table(headers: list, rows: pd.DataFrame) -> pd.DataFrame:
    """欄名換成 (表頭, 次序);無表頭的欄(原檔右側的雜項)不帶入。"""
    t = rows.copy()
    t.columns = pd.Index(_keys(headers), tupleize_cols=False)
    return t[[c for c in t.columns if c[0]]].reset_index(drop=True)


def _clean_sheet(raw: pd.DataFrame, sheet: str) -> tuple[pd.DataFrame, dict]:
    t = _table(raw.iloc[0].tolist(), raw.iloc[1:])
    miss = [c for c in NEED + (["報價毛利"] if sheet == RAW_MAIN else []) if (c, 1) not in t.columns]
    if miss:
        raise ValueError(f"工作表「{sheet}」缺少欄位:{'、'.join(miss)}")
    has_pn = t[("成品料號", 1)].fillna("").astype(str).str.strip() != ""
    is_keep = t[("課別", 1)].astype(str).str.strip().isin(KEEP)
    val = t[("營業額", 1)]
    amt = pd.to_numeric(val, errors="coerce")
    bad = is_keep & amt.isna() & (has_pn | val.notna())
    if bad.any():
        raise ValueError(f"工作表「{sheet}」有 {int(bad.sum())} 筆經銷資料的營業額空白或不是數字,請先修正原始檔")
    no_pn = is_keep & (amt > 0) & ~has_pn
    if no_pn.any():
        raise ValueError(f"工作表「{sheet}」有 {int(no_pn.sum())} 筆經銷資料有營業額但沒有成品料號,請先修正原始檔")
    data = has_pn | (is_keep & amt.notna())                     # 其餘為空白列、合計列、殘留列
    out = t[is_keep & (amt > 0)].reset_index(drop=True)
    return out, {"原始": int(data.sum()), "非經銷": int((data & ~is_keep).sum()),
                 "營業額≤0": int((is_keep & (amt <= 0)).sum()), "保留": len(out)}


def load(data: bytes, name: str) -> Part:
    """自動辨識:有「自製」工作表 = 每月原始檔;否則視為已整理好的明細。"""
    xl = pd.ExcelFile(io.BytesIO(data), engine="openpyxl")
    names = {s.strip(): s for s in xl.sheet_names}
    if RAW_MAIN not in names:
        d = E.read_detail(xl)
        return Part(name, False, _table(d.headers, d.rows), stats={"保留": len(d.rows)})
    other = next((names[o] for o in RAW_OTHER if o in names), None)
    if other is None:
        raise ValueError("有「自製」但找不到「其它」工作表,請確認檔案是否完整")
    parts, stats = [], {}
    for sheet, actual in ((RAW_MAIN, names[RAW_MAIN]), ("其它", other)):
        t, stats[sheet] = _clean_sheet(pd.read_excel(xl, sheet_name=actual, header=None), sheet)
        parts.append(t)
    rows = _concat(parts)
    dm = _month_from_dates(rows[("過帳日期", 1)]) if ("過帳日期", 1) in rows.columns else ""
    return Part(name, True, rows, month_from_name(name) or dm, dm, stats)


def _concat(tables: list[pd.DataFrame]) -> pd.DataFrame:
    cols = list(dict.fromkeys(c for t in tables for c in t.columns))
    idx = pd.Index(cols, tupleize_cols=False)
    full = [t.reindex(columns=idx).astype(object) for t in tables if len(t)]
    return pd.concat(full, ignore_index=True) if full else pd.DataFrame(columns=idx)


def months_of(p: Part) -> list[str]:
    if p.is_raw:
        return [p.month]
    if ("年月", 1) not in p.rows.columns:
        return []
    return sorted({m for m in p.rows[("年月", 1)].map(fmt_month) if m})


def check(parts: list[Part]) -> list[str]:
    """會導致算錯的問題;有任何一項就不該往下做。"""
    errs = [f"「{p.file_name}」的年月「{p.month}」格式不對,請填成 115.10 這樣"
            for p in parts if p.is_raw and not valid_month(p.month)]
    seen: dict[str, str] = {}
    for p in parts:
        ms = months_of(p)
        if len(parts) > 1 and not p.is_raw and not ms:
            errs.append(f"「{p.file_name}」沒有年月欄,無法確認月份是否重複,不能和其他檔案合併")
        for m in ms:
            if m in seen:
                errs.append(f"{m} 重複:「{seen[m]}」和「{p.file_name}」都有這個月,會重複計算")
            seen[m] = p.file_name
    years = sorted({m.split(".")[0] for m in seen if valid_month(m)})
    if len(years) > 1:
        errs.append(f"同時有 {'、'.join(years)} 年的資料;每年重新統計,請一次只上傳同一年度的檔案")
    return errs


def missing_months(months: list[str]) -> list[str]:
    """累計報表應從 1 月連續到最後一個月;回傳中間缺的月份。"""
    have = {m for m in months if valid_month(m)}
    if not have:
        return []
    y, last = max(have).split(".")
    return [f"{y}.{i:02d}" for i in range(1, int(last) + 1) if f"{y}.{i:02d}" not in have]


def combine(parts: list[Part]) -> E.Detail:
    """合併成 engine 用的 Detail;年月在第一欄,依月份排序(總表在前)。"""
    ym = ("年月", 1)
    tables = []
    for p in sorted(parts, key=lambda p: (p.is_raw, p.month)):
        t = p.rows
        if p.is_raw:
            t = t.drop(columns=[c for c in t.columns if c == ym])
            t.insert(0, "_", p.month)
            t.columns = pd.Index([ym, *t.columns[1:]], tupleize_cols=False)
        tables.append(t)
    rows = _concat(tables)
    if rows.empty:
        raise ValueError("清整後沒有任何資料")
    headers = [c[0] for c in rows.columns]
    rows.columns = range(rows.shape[1])
    years = sorted({m.split(".")[0] for p in parts for m in months_of(p)})
    return E.Detail("-".join(years) or "合併", headers, rows, E._find_header_idx(headers))


def detail_xlsx(d: E.Detail) -> bytes:
    """清整後的總表(格式同人工的 報價毛利DATA),下個月可直接拿來接新資料。"""
    import xlsxwriter

    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"constant_memory": True, "strings_to_formulas": False,
                                   "strings_to_numbers": False, "strings_to_urls": False})
    ws = wb.add_worksheet(d.sheet_name[:31])
    hdr = wb.add_format({"bold": True, "bg_color": "#FFFF00", "text_wrap": True, "align": "center",
                         "valign": "vcenter", "border": 1})
    date = wb.add_format({"num_format": "yyyy/mm/dd"})
    for c, h in enumerate(d.headers):
        ws.set_column(c, c, {"品名": 42, "成品料號": 20, "設計卡號": 16, "客戶名稱": 24}.get(h, 12))
        ws.write_string(0, c, h, hdr)
    for r, row in enumerate(d.rows.itertuples(index=False, name=None), start=1):
        for c, v in enumerate(row):
            if v is None or pd.isna(v):
                continue
            if hasattr(v, "year"):
                ws.write_datetime(r, c, pd.Timestamp(v).to_pydatetime(), date)
            elif isinstance(v, str):
                ws.write_string(r, c, v)
            else:
                ws.write_number(r, c, v)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(d.rows), len(d.headers) - 1)
    wb.close()
    return buf.getvalue()
