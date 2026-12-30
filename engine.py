"""核心邏輯:讀取明細 → 套用料號對照表 → 彙總 → 產出 Excel。

不依賴 Streamlit,可單獨測試。
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field

import pandas as pd

# ---------------------------------------------------------------- 常數

MAP_COLS = ["成品料號", "品名", "線徑", "芯數", "產品群", "產品群細項", "來源", "更新日"]
EXCLUDE_GROUP = "其它"
LONG, PROJ = "經銷長約", "經銷專案"

# 明細分頁必須有的欄位(去頭尾空白後比對)
REQUIRED = ["成品料號", "品名", "產品群", "課別", "營業額", "銅量", "報價毛利"]

# 報表排列順序(同人工表);未列出的新群/新細項依營業額接在後面
GROUP_ORDER = ["PVC電線(IV)", "PVC電纜", "XLPE電纜", "耐火電纜", "耐熱電纜", "高壓", "LSNH電纜",
               "太陽能", "銅線", "橡膠電纜"]
SUB_ORDER = {
    "PVC電線(IV)": ["IV", "105℃"],
    "PVC電纜": ["VV小", "VV大", "VV隔離"],
    "XLPE電纜": ["CV", "CV多芯 2~8mm2", "CV多芯 14~38mm2", "CV銅帶"],
    "耐火電纜": ["950℃ 單", "950℃ 多芯", "840℃ 單", "840℃ 多芯"],
    "耐熱電纜": ["單芯", "多芯", "多芯遮蔽"],
    "高壓": ["25KV", "15KV", "2~8 KV"],
    "LSNH電纜": ["CL", "CL多芯"],
}

SHIELD_KW = ("遮", "隔離", "銅網", "鋁箔", "銅帶")


# ---------------------------------------------------------------- 品名解析

def _norm(s: str) -> str:
    """解析用:全大寫、乘號統一為 X、mm² → MM2。"""
    return (str(s).upper().replace("×", "X").replace("＊", "X").replace("*", "X").replace("Ｘ", "X")
            .replace("²", "2"))


_COLOR = r"(?:桃紅|分色|[黑白紅綠藍黃橙灰棕紫銅])"
_COLOR_TAIL = re.compile(rf"(?<=\S)\s*((?:分色\s*)?{_COLOR})(?:底({_COLOR})條?)?$")


# 顏色排序同人工表(筆畫順):白 灰 紅 … 藍
_COLOR_RANK = {c: i for i, c in enumerate(
    ["白", "灰", "紅", "桃紅", "紫", "棕", "黃", "黑", "綠", "銅", "橙", "藍", "分色"])}


def name_sort_key(name: str):
    """先比顏色以外的部分,再依顏色筆畫順;雙色(黑底白條)依底色、條色。"""
    m = _COLOR_TAIL.search(name)
    if not m:
        return (name, 99, 99)
    base = name[:m.start()].rstrip()
    c1 = m.group(1).replace(" ", "")
    r1 = _COLOR_RANK.get(c1, _COLOR_RANK.get(c1[-1], 50) + (50 if c1.startswith("分色") else 0))
    r2 = _COLOR_RANK.get(m.group(2), 50) if m.group(2) else -1
    return (base, r1, r2)


def normalize_name(name: str) -> str:
    """品名正規化(顯示用):
    - 數字後 MM2 / mm2 → mm²;數字後 MM → mm
    - 尺寸或括號與芯數之間的 X / x / * → ×(例 2mm²×1C、(F)×1C、1×6mm²)
    - ROHS / Rohs → RoHS
    - 結尾顏色前固定一個空白;「黑底白」補成「黑底白條」
    - 多個空白合併為一個
    """
    s = re.sub(r"\s+", " ", str(name).strip())
    s = _COLOR_TAIL.sub(lambda m: " " + m.group(1) + (f"底{m.group(2)}條" if m.group(2) else ""), s)
    s = s.strip()
    s = re.sub(r"(\d)\s*MM\s*[2²]", r"\1mm²", s, flags=re.I)
    s = re.sub(r"(\d)\s*MM(?![2²])", r"\1mm", s, flags=re.I)
    s = re.sub(r"(mm²|mm|MCM|AWG|\))\s*[xX×＊*]\s*(?=\d)", r"\1×", s)
    s = re.sub(r"(\d)\s*[xX×]\s*(?=\d+(?:\.\d+)?mm)", r"\1×", s)
    s = re.sub(r"\bROHS\b", "RoHS", s, flags=re.I)
    return s


def size_label(size: str) -> str:
    """線徑顯示:2MM2 → 2mm²、1.6MM → 1.6mm;AWG / MCM 不變。"""
    m = re.match(r"([\d.]+)(MM2|MM|MCM|AWG)$", _norm(size).strip())
    if not m:
        return str(size).strip()
    unit = {"MM2": "mm²", "MM": "mm"}.get(m.group(2), m.group(2))
    return f"{m.group(1)}{unit}"


_SIZE_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(MM2|MM|MCM|AWG)")


def extract_size(name: str) -> str:
    """品名中第一個「數字+MM2/MM/MCM/AWG」= 線徑。"""
    m = _SIZE_RE.search(_norm(name))
    return size_label(f"{m.group(1)}{m.group(2)}") if m else ""


def extract_cores(name: str) -> int | None:
    """芯數:X4C / X6T / X20P(對,×2) / PV CABLE1X6MM2。"""
    n = _norm(name)
    m = re.search(r"X\s*(\d+)\s*([CPT])", n)
    if m:
        return int(m.group(1)) * (2 if m.group(2) == "P" else 1)
    m = re.search(r"(\d+)\s*X\s*\d", n)
    return int(m.group(1)) if m else None


def size_mm2(size: str) -> float:
    """線徑換算截面積(mm²),供排序與規則判斷。"""
    m = re.match(r"([\d.]+)(MM2|MM|MCM|AWG)$", _norm(size).strip())
    if not m:
        return float("inf")
    v, u = float(m.group(1)), m.group(2)
    if u == "MM2":
        return v
    if u == "MM":  # 單線直徑
        return 3.14159 * (v / 2) ** 2
    if u == "MCM":
        return v * 0.5067
    return 0.012668 * 92 ** ((36 - v) / 19.5)  # AWG


_UNIT_RANK = {"MM": 0, "MM2": 1, "AWG": 2, "MCM": 3}


def size_sort_key(size: str):
    """排序同原表:單線(MM)在前,再絞線(MM2),各自由小到大。"""
    m = re.match(r"([\d.]+)(MM2|MM|MCM|AWG)$", _norm(size).strip())
    if not m:
        return (9, 0.0, str(size))
    v = float(m.group(1))
    return (_UNIT_RANK[m.group(2)], v, str(size))


def guess_group(name: str) -> str:
    """產品群空白時,依品名關鍵字推測。"""
    n = _norm(name)
    if re.search(r"\d+(\.\d+)?\s*KV", n):
        return "高壓"
    if re.search(r"840|950", n) or "耐燃" in name or "耐火" in name:
        return "耐火電纜"
    if "LSFH" in n:
        return "LSNH電纜"
    if "耐熱" in name:
        return "耐熱電纜"
    if "PV CABLE" in n or "PV WIRE" in n or "太陽能" in name:
        return "太陽能"
    if "XLPE" in n or re.search(r"(?<![A-Z])CV", n):
        return "XLPE電纜"
    if re.search(r"PVC(鍍錫)?電線", n):
        return "PVC電線(IV)"
    if "PVC電纜" in n or "控制電纜" in name or re.search(r"(?<![A-Z])(VV|VCT)", n):
        return "PVC電纜"
    if "海帕龍" in name or "EPR" in n or "橡膠" in name or "LHH" in n:
        return "橡膠電纜"
    if "銅絞線" in name:
        return "銅線"
    return ""


def suggest(name: str, group: str) -> tuple[str, str, str]:
    """新料號的建議 (產品群, 產品群細項, 備註)。產品群以明細原值為準,僅少數明顯誤植會改。"""
    n = _norm(name)
    g = (group or "").strip()
    cores = extract_cores(name) or 1
    area = size_mm2(extract_size(name))
    shield = any(k in name for k in SHIELD_KW)
    note = ""

    # LSFH 且無耐燃溫度、非高壓 → LSNH(使用者 2026-12-08 規則)
    if "LSFH" in n and not re.search(r"840|950", n) and "KV" not in n and g in ("", "耐火電纜", "橡膠電纜"):
        if g != "LSNH電纜":
            note = f"產品群由「{g or '空白'}」改為 LSNH電纜(LSFH 無耐燃溫度)"
        g = "LSNH電纜"

    if not g:
        g = guess_group(name)
        if not g:
            return "", "", "產品群空白,請手動指定"
        note = f"原產品群空白,依品名推測為 {g}"
    elif g not in GROUP_ORDER and g != EXCLUDE_GROUP:
        note = f"「{g}」不在現有產品群,請確認"

    if g == "PVC電線(IV)":
        sub = "105℃" if "105℃" in name else "IV"
    elif g == "PVC電纜":
        sub = "VV隔離" if shield else ("VV小" if area <= 8 else "VV大")
    elif g == "XLPE電纜":
        if shield:
            sub = "CV銅帶"
        elif cores == 1:
            sub = "CV"
        else:
            sub = "CV多芯 2~8mm2" if area <= 8 else "CV多芯 14~38mm2"
    elif g == "耐火電纜":
        t = re.search(r"(840|950)", n)
        if not t:
            return g, "", "品名無 840/950,請手動指定細項"
        sub = f"{t.group(1)}℃ " + ("單" if cores == 1 else "多芯")
    elif g == "耐熱電纜":
        sub = "單芯" if cores == 1 else ("多芯遮蔽" if shield else "多芯")
    elif g == "LSNH電纜":
        sub = "CL" if cores == 1 else "CL多芯"
    elif g == "高壓":
        kv = re.search(r"(\d+(?:\.\d+)?)\s*KV", n)
        if not kv:
            return g, "", "品名無 KV,請手動指定細項"
        k = float(kv.group(1))
        sub = "25KV" if k >= 25 else ("15KV" if k >= 15 else "2~8 KV")
    else:  # 太陽能、橡膠電纜、銅線、其它、未知新群
        sub = g
    return g, sub, note


# ---------------------------------------------------------------- 讀檔

@dataclass
class Detail:
    sheet_name: str
    headers: list[str]           # 原始表頭(保留空白、重複名稱)
    rows: pd.DataFrame           # 原始資料,欄名為位置 0..n-1
    idx: dict[str, int] = field(default_factory=dict)  # 去空白欄名 → 第一個位置


def _find_header_idx(headers: list) -> dict[str, int]:
    idx: dict[str, int] = {}
    for i, h in enumerate(headers):
        k = str(h).strip() if h is not None else ""
        if k and k not in idx:
            idx[k] = i
    return idx


def read_detail(file) -> Detail:
    """找出含明細欄位的分頁(名稱不限,例如 115、116)。"""
    xl = pd.ExcelFile(file, engine="openpyxl")
    cands = []
    for sh in xl.sheet_names:
        head = pd.read_excel(xl, sheet_name=sh, header=None, nrows=1)
        if head.empty:
            continue
        idx = _find_header_idx(list(head.iloc[0]))
        if all(r in idx for r in REQUIRED):
            cands.append(sh)
    if not cands:
        raise ValueError("找不到明細分頁:需要第一列含有 " + "、".join(REQUIRED) + " 等欄位")
    # 偏好名稱為民國年(3 位數字)的分頁
    cands.sort(key=lambda s: (not re.fullmatch(r"\d{3}", str(s).strip()), str(s)))
    sh = cands[0]
    raw = pd.read_excel(xl, sheet_name=sh, header=None)
    headers = [("" if pd.isna(h) else h) for h in raw.iloc[0].tolist()]
    rows = raw.iloc[1:].reset_index(drop=True)
    # 去掉整列空白
    key = _find_header_idx(headers)["成品料號"]
    rows = rows[rows[key].notna() & (rows[key].astype(str).str.strip() != "")].reset_index(drop=True)
    return Detail(str(sh), [str(h) for h in headers], rows, _find_header_idx(headers))


def frame(d: Detail) -> pd.DataFrame:
    """取出計算所需欄位。"""
    g = lambda k: d.rows[d.idx[k]]
    df = pd.DataFrame({
        "成品料號": g("成品料號").astype(str).str.strip(),
        "品名": g("品名").fillna("").astype(str).str.strip(),
        "原產品群": g("產品群").fillna("").astype(str).str.strip(),
        "課別": g("課別").fillna("").astype(str).str.strip(),
        "營業額": pd.to_numeric(g("營業額"), errors="coerce").fillna(0.0),
        "銅量": pd.to_numeric(g("銅量"), errors="coerce").fillna(0.0),
        "報價毛利": pd.to_numeric(g("報價毛利"), errors="coerce").fillna(0.0),
    })
    if "年月" in d.idx:
        df["年月"] = g("年月")
    if "過帳日期" in d.idx:
        df["過帳日期"] = pd.to_datetime(g("過帳日期"), errors="coerce")
    return df


# ---------------------------------------------------------------- 對照表

def normalize_mapping(m: pd.DataFrame) -> pd.DataFrame:
    m = m.copy()
    for c in MAP_COLS:
        if c not in m.columns:
            m[c] = ""
    m = m[MAP_COLS]
    for c in MAP_COLS:
        m[c] = m[c].fillna("").astype(str).str.strip()
    m["芯數"] = m["芯數"].str.replace(r"\.0$", "", regex=True)
    m["品名"] = m["品名"].map(normalize_name)
    m["線徑"] = m["線徑"].map(lambda z: size_label(z) if z else z)
    m = m[m["成品料號"] != ""].drop_duplicates("成品料號", keep="last").reset_index(drop=True)
    return m


def find_new_parts(df: pd.DataFrame, mapping: pd.DataFrame) -> pd.DataFrame:
    """明細中有、對照表沒有的料號,附建議分類。"""
    known = set(mapping["成品料號"])
    new = df[~df["成品料號"].isin(known)]
    if new.empty:
        return pd.DataFrame(columns=MAP_COLS + ["營業額", "備註"])
    agg = new.groupby("成品料號").agg(
        品名=("品名", lambda s: s.value_counts().index[0]),
        原產品群=("原產品群", lambda s: s.value_counts().index[0]),
        營業額=("營業額", "sum"),
    ).reset_index()
    out = []
    for r in agg.itertuples(index=False):
        g, sub, note = suggest(r.品名, r.原產品群)
        cores = extract_cores(r.品名)
        out.append({
            "成品料號": r.成品料號, "品名": normalize_name(r.品名), "線徑": extract_size(r.品名),
            "芯數": "" if cores is None else str(cores), "產品群": g, "產品群細項": sub,
            "來源": "規則建議", "更新日": "", "營業額": r.營業額, "備註": note,
        })
    return pd.DataFrame(out).sort_values("營業額", ascending=False).reset_index(drop=True)


def apply_mapping(df: pd.DataFrame, mapping: pd.DataFrame) -> pd.DataFrame:
    m = mapping.set_index("成品料號")
    df = df.copy()
    df["產品群"] = df["成品料號"].map(m["產品群"])
    df["產品群細項"] = df["成品料號"].map(m["產品群細項"])
    df["線徑"] = df["成品料號"].map(m["線徑"])
    df["原品名"] = df["品名"]
    df["品名"] = df["成品料號"].map(m["品名"]).fillna("")   # 一律用對照表的標準品名
    blank = df["品名"] == ""
    df.loc[blank, "品名"] = df.loc[blank, "原品名"].map(normalize_name)
    miss = df["產品群"].isna() | (df["產品群"] == "")
    if miss.any():
        raise ValueError(f"有 {df.loc[miss, '成品料號'].nunique()} 個料號尚未歸類,請先在「新料號」確認")
    empty_size = df["線徑"].fillna("") == ""
    df.loc[empty_size, "線徑"] = df.loc[empty_size, "品名"].map(extract_size)
    return df


# ---------------------------------------------------------------- 彙總

_NUM = ["營業額", "銅量", "報價毛利"]


def _sums(df: pd.DataFrame) -> dict:
    out = {}
    for tag, sub in (("總", df), ("長", df[df["課別"] == LONG]), ("專", df[df["課別"] == PROJ])):
        s = sub[_NUM].sum()
        out[tag] = (float(s["營業額"]), float(s["銅量"]), float(s["報價毛利"]), len(sub))
    return out


@dataclass
class Node:
    level: int        # 1 產品群, 2 細項, 3 線徑, 4 品名, 0 總計
    label: str
    s: dict           # _sums 結果


def _order(values, preferred: list[str], weight: pd.Series) -> list[str]:
    """依設定順序排;不在設定裡的依營業額由大到小接在後面。"""
    vals = list(dict.fromkeys(values))
    known = [v for v in preferred if v in vals]
    rest = sorted([v for v in vals if v not in preferred], key=lambda v: -weight.get(v, 0))
    return known + rest


def build_tree(df: pd.DataFrame, group_order: list[str] = GROUP_ORDER,
               sub_order: dict[str, list[str]] = SUB_ORDER) -> list[Node]:
    nodes: list[Node] = []
    gw = df.groupby("產品群")["營業額"].sum()
    for g in _order(df["產品群"], group_order, gw):
        dg = df[df["產品群"] == g]
        nodes.append(Node(1, g, _sums(dg)))
        sw = dg.groupby("產品群細項")["營業額"].sum()
        for sub in _order(dg["產品群細項"], sub_order.get(g, []), sw):
            ds = dg[dg["產品群細項"] == sub]
            same = sub == g
            if not same:
                nodes.append(Node(2, sub, _sums(ds)))
            for size in sorted(ds["線徑"].unique(), key=size_sort_key):
                dz = ds[ds["線徑"] == size]
                nodes.append(Node(3, size, _sums(dz)))
                for name in sorted(dz["品名"].unique(), key=name_sort_key):
                    nodes.append(Node(4, name, _sums(dz[dz["品名"] == name])))
    return nodes


# ---------------------------------------------------------------- 輸出 Excel

def _div(a, b):
    return a / b if b else None


FONT = "Microsoft JhengHei"     # 微軟正黑體

# 區塊色:深色 = 色帶,淺色 = 欄位名稱底色
SECTION = {
    "item": ("#203864", "#D6DCE5"),
    "tot": ("#2F5597", "#DAE3F3"),
    "long": ("#507E32", "#E2EFDA"),
    "proj": ("#C55A11", "#FBE5D6"),
}
# 各層級:底色、字色、粗體、縮排
LEVEL = {
    0: ("#FFF2CC", "#000000", True, 0),     # 總計
    1: ("#D9E1F2", "#1F3864", True, 0),     # 產品群
    2: ("#F2F2F2", "#262626", True, 1),     # 細項
    3: ("#FFFFFF", "#404040", False, 2),    # 線徑
    4: ("#FFFFFF", "#595959", False, 3),    # 品名
}
NUMFMT = {
    "num": "#,##0;[Red]-#,##0",
    "num2": "#,##0.00;[Red]-#,##0.00",
    "pct": "0.00%;[Red]-0.00%",
    "txt": "@",
}


class _Styles:
    def __init__(self, wb):
        self.wb = wb
        wb.formats[0].set_font_name(FONT)
        wb.formats[0].set_font_size(10)
        self._cache: dict = {}
        base = {"font_name": FONT, "font_size": 10}
        self.base = base
        self.title = wb.add_format({**base, "bold": True, "font_size": 15, "font_color": "#203864"})
        self.subtitle = wb.add_format({**base, "font_color": "#7F7F7F", "italic": True})
        self.date = wb.add_format({**base, "num_format": "yyyy/mm/dd"})
        self.note = wb.add_format({**base, "font_size": 8, "font_color": "#7F7F7F", "bold": False})
        self.edge = wb.add_format({"left": 1, "left_color": "#8C8C8C"})
        self.detail_hdr = wb.add_format({**base, "bold": True, "font_color": "#FFFFFF", "bg_color": "#203864",
                                         "text_wrap": True, "valign": "vcenter", "align": "center",
                                         "border": 1, "border_color": "#8497B0"})

    def cell(self, kind: str, level: int):
        key = (kind, level)
        if key not in self._cache:
            bg, fc, bold, ind = LEVEL[level]
            f = {**self.base, "num_format": NUMFMT[kind], "bg_color": bg, "font_color": fc, "bold": bold,
                 "bottom": 1, "bottom_color": "#E7E6E6", "valign": "vcenter"}
            if kind == "txt":
                f["indent"] = ind
            if level == 0:
                f.update({"top": 2, "top_color": "#7F6000", "bottom": 6, "bottom_color": "#7F6000"})
            elif level == 1:
                f.update({"top": 1, "top_color": "#8EA9DB"})
            self._cache[key] = self.wb.add_format(f)
        return self._cache[key]

    def band(self, sec: str):
        key = ("band", sec)
        if key not in self._cache:
            dark, _ = SECTION[sec]
            self._cache[key] = self.wb.add_format({**self.base, "bold": True, "font_size": 11, "font_color": "#FFFFFF",
                                                   "bg_color": dark, "align": "center", "valign": "vcenter",
                                                   "border": 1, "border_color": "#FFFFFF"})
        return self._cache[key]

    def hdr(self, sec: str):
        key = ("hdr", sec)
        if key not in self._cache:
            _, light = SECTION[sec]
            self._cache[key] = self.wb.add_format({**self.base, "bold": True, "font_color": "#262626",
                                                   "bg_color": light, "text_wrap": True, "align": "center",
                                                   "valign": "vcenter", "border": 1, "border_color": "#BFBFBF",
                                                   "bottom": 2, "bottom_color": "#595959"})
        return self._cache[key]

    def header(self, ws, band_row: int, hdr_row: int, labels: list[str], notes: dict[int, str], sections):
        """色帶列 + 欄位名稱列(名稱下方灰色小字為計算方式)。"""
        sec_of = {}
        for c0, c1, text, sec in sections:
            for c in range(c0, c1 + 1):
                sec_of[c] = sec
            if c1 > c0:
                ws.merge_range(band_row, c0, band_row, c1, text, self.band(sec))
            else:
                ws.write_string(band_row, c0, text, self.band(sec))
        bold = self.wb.add_format({**self.base, "bold": True, "font_color": "#262626"})
        for c, lab in enumerate(labels):
            f = self.hdr(sec_of.get(c, "item"))
            if c in notes and lab:
                ws.write_rich_string(hdr_row, c, bold, lab, self.note, "\n" + notes[c], f)
            else:
                ws.write_string(hdr_row, c, lab, f)
        ws.set_row(band_row, 22)
        ws.set_row(hdr_row, 44 if notes else 34)

    def finish(self, ws, first_row: int, last_row: int, last_col: int, edges: list[int]):
        """區塊分隔線、凍結窗格、隱藏格線、列印設定。"""
        for c in edges:
            ws.conditional_format(first_row, c, last_row, c,
                                  {"type": "formula", "criteria": "TRUE", "format": self.edge})
        ws.freeze_panes(first_row, 1)
        ws.hide_gridlines(2)
        ws.set_zoom(90)
        ws.set_landscape()
        ws.set_paper(9)          # A4
        ws.fit_to_pages(1, 0)
        ws.repeat_rows(0, first_row - 1)
        ws.set_tab_color("#203864")


def for_calc(df: pd.DataFrame) -> pd.DataFrame:
    """計算用資料:排除產品群=其它。"""
    return df[df["產品群"] != EXCLUDE_GROUP]


def build_workbook(d: Detail, df: pd.DataFrame, rate: float, title: str) -> bytes:
    """df = 套用對照表後的全部明細(含「其它」,明細分頁照原樣保留)。"""
    import xlsxwriter

    calc = for_calc(df)
    tree = build_tree(calc)

    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True, "strings_to_formulas": False,
                                   "strings_to_numbers": False})
    st = _Styles(wb)
    fmt = st.cell
    F = {"pct": st.cell("pct", 4), "date": st.date}

    total = _sums(calc)
    pct_txt = f"{rate * 100:g}%"

    # ============ 各線種細項 ============
    w3 = wb.add_worksheet("銷售平均表")
    w2 = wb.add_worksheet("線種整理")
    ws = wb.add_worksheet("各線種細項")
    w4 = wb.add_worksheet(f"{d.sheet_name} 明細"[:31])
    hdr = ["", "總營業額", "總銅量", "銅量占比", "總報價毛利", "總毛利率", "折扣後總毛利", "折扣後毛利金額占比",
           "每噸總毛利", "折扣後每噸總毛利", "折扣後每噸總毛利率",
           "營業額", "銅量", "銅量占比", "報價毛利", "報價毛利率", "每噸毛利", f"折讓 估{pct_txt}", "折扣後毛利",
           "折扣後毛利率", "折扣後每噸毛利",
           "營業額", "銅量", "銅量占比", "報價毛利", "毛利占比", "報價毛利率", "每噸毛利"]
    notes = {3: "=C/總計", 5: "=E/B", 6: "=S+Y", 7: "=G/總計", 8: "=E/C", 9: "=G/C", 10: "=G/B",
             13: "=M/總計", 15: "=O/L", 16: "=O/M", 17: f"=L×{pct_txt}", 18: "=O-R", 19: "=S/L", 20: "=S/M",
             23: "=W/總計", 25: "=Y/總計", 26: "=Y/V", 27: "=Y/W"}
    st.header(ws, 0, 1, hdr, notes,
              [(0, 0, "項目", "item"), (1, 10, "總計", "tot"), (11, 20, f"{LONG}(扣折讓 {pct_txt})", "long"),
               (21, 27, f"{PROJ}(不扣折讓)", "proj")])
    first = 2
    tot_row = first + len(tree)          # 0-based
    T = tot_row + 1                      # Excel 列號

    def write_detail_row(r: int, label: str, s: dict, level: int):
        R = r + 1
        tv, tc, tp, _ = s["總"]
        lv, lc, lp, ln = s["長"]
        pv, pc, pp, pn = s["專"]
        ld = lp - lv * rate
        g_tot = ld + pp
        T_ = total
        ttv, ttc, ttp, _ = T_["總"]
        tlv, tlc, tlp, _ = T_["長"]
        tpv, tpc, tpp, _ = T_["專"]
        g_all = (tlp - tlv * rate) + tpp
        ws.write_string(r, 0, label, fmt("txt", level))
        ws.write_number(r, 1, tv, fmt("num", level))
        ws.write_number(r, 2, tc, fmt("num2", level))
        ws.write_formula(r, 3, f"=IFERROR(C{R}/$C${T},\"\")", fmt("pct", level), _div(tc, ttc))
        ws.write_number(r, 4, tp, fmt("num", level))
        ws.write_formula(r, 5, f"=IFERROR(E{R}/B{R},\"\")", fmt("pct", level), _div(tp, tv))
        ws.write_formula(r, 6, f"=S{R}+Y{R}", fmt("num", level), g_tot)
        ws.write_formula(r, 7, f"=IFERROR(G{R}/$G${T},\"\")", fmt("pct", level), _div(g_tot, g_all))
        ws.write_formula(r, 8, f"=IFERROR(E{R}/C{R},\"\")", fmt("num2", level), _div(tp, tc))
        ws.write_formula(r, 9, f"=IFERROR(G{R}/C{R},\"\")", fmt("num2", level), _div(g_tot, tc))
        ws.write_formula(r, 10, f"=IFERROR(G{R}/B{R},\"\")", fmt("pct", level), _div(g_tot, tv))
        if ln:
            ws.write_number(r, 11, lv, fmt("num", level))
            ws.write_number(r, 12, lc, fmt("num2", level))
            ws.write_formula(r, 13, f"=IFERROR(M{R}/$M${T},\"\")", fmt("pct", level), _div(lc, tlc))
            ws.write_number(r, 14, lp, fmt("num", level))
            ws.write_formula(r, 15, f"=IFERROR(O{R}/L{R},\"\")", fmt("pct", level), _div(lp, lv))
            ws.write_formula(r, 16, f"=IFERROR(O{R}/M{R},\"\")", fmt("num2", level), _div(lp, lc))
            ws.write_formula(r, 17, f"=L{R}*{rate}", fmt("num", level), lv * rate)
            ws.write_formula(r, 18, f"=O{R}-R{R}", fmt("num", level), ld)
            ws.write_formula(r, 19, f"=IFERROR(S{R}/L{R},\"\")", fmt("pct", level), _div(ld, lv))
            ws.write_formula(r, 20, f"=IFERROR(S{R}/M{R},\"\")", fmt("num2", level), _div(ld, lc))
        else:
            for c in range(11, 21):
                ws.write_blank(r, c, None, fmt("txt", level))
        if pn:
            ws.write_number(r, 21, pv, fmt("num", level))
            ws.write_number(r, 22, pc, fmt("num2", level))
            ws.write_formula(r, 23, f"=IFERROR(W{R}/$W${T},\"\")", fmt("pct", level), _div(pc, tpc))
            ws.write_number(r, 24, pp, fmt("num", level))
            ws.write_formula(r, 25, f"=IFERROR(Y{R}/$Y${T},\"\")", fmt("pct", level), _div(pp, tpp))
            ws.write_formula(r, 26, f"=IFERROR(Y{R}/V{R},\"\")", fmt("pct", level), _div(pp, pv))
            ws.write_formula(r, 27, f"=IFERROR(Y{R}/W{R},\"\")", fmt("num2", level), _div(pp, pc))
        else:
            for c in range(21, 28):
                ws.write_blank(r, c, None, fmt("txt", level))

    detail_row: dict[int, int] = {}   # tree index → Excel 列號
    for i, n in enumerate(tree):
        write_detail_row(first + i, n.label, n.s, n.level)
        detail_row[i] = first + i + 1
    write_detail_row(tot_row, "總計", total, 0)
    tlv, tlc, tlp, _ = total["長"]
    g_all = (tlp - tlv * rate) + total["專"][2]
    ws.write_formula(tot_row + 1, 18, f"=IFERROR(S{T}/G{T},\"\")", F["pct"], _div(tlp - tlv * rate, g_all))
    ws.write_formula(tot_row + 1, 24, f"=IFERROR(Y{T}/G{T},\"\")", F["pct"], _div(total["專"][2], g_all))
    ws.set_column(0, 0, 46)
    ws.set_column(1, 27, 14)
    st.finish(ws, first, tot_row + 1, 27, edges=[1, 11, 21])
    for i, n in enumerate(tree):     # 大綱群組:可收合
        if n.level >= 2:
            ws.set_row(first + i, 18, None, {"level": n.level - 1, "hidden": False})

    # ============ 線種整理 ============
    h2 = ["列標籤", "營業額", "銅量", "報價毛利", "報價毛利率", "每噸毛利", f"折讓 估{pct_txt}", "折扣後毛利",
          "折扣後毛利金額占比", "折扣後毛利率", "折扣後每噸毛利",
          "營業額", "銅量", "報價毛利", "毛利金額占比", "報價毛利率", "每噸毛利",
          "總營業額", "總銅量", "銅量占比", "總報價毛利", "總毛利率", "折扣後總毛利", "折扣後毛利金額占比",
          "每噸總毛利", "每噸總毛利折扣後", "每噸總毛利率折扣後"]
    share_l = _div(tlc, total["總"][1]) or 0
    share_p = _div(total["專"][1], total["總"][1]) or 0
    st.header(w2, 0, 1, h2,
              {4: "=D/B", 5: "=D/C", 6: f"=B×{pct_txt}", 7: "=D-G", 8: "=H/總計", 9: "=H/B", 10: "=H/C",
               14: "=N/總計", 15: "=N/L", 16: "=N/M", 19: "=S/總計", 21: "=U/R", 22: "=H+N", 23: "=W/總計",
               24: "=U/S", 25: "=W/S", 26: "=W/R"},
              [(0, 0, "產品群", "item"),
               (1, 10, f"{LONG}(銅量占比 {share_l:.1%},扣折讓 {pct_txt})", "long"),
               (11, 16, f"{PROJ}(銅量占比 {share_p:.1%})", "proj"), (17, 26, "總計", "tot")])

    def write_summary_row(r: int, label: str, s: dict, level: int):
        R = r + 1
        lv, lc, lp, ln = s["長"]
        pv, pc, pp, pn = s["專"]
        tv, tc, tp, _ = s["總"]
        ld = lp - lv * rate
        top = level == 0
        for c in range(27):
            w2.write_blank(r, c, None, fmt("txt", level))
        w2.write_string(r, 0, label, fmt("txt", level))
        if ln:
            w2.write_number(r, 1, lv, fmt("num", level))
            w2.write_number(r, 2, lc, fmt("num2", level))
            w2.write_number(r, 3, lp, fmt("num", level))
            w2.write_formula(r, 4, f"=IFERROR(D{R}/B{R},\"\")", fmt("pct", level), _div(lp, lv))
            w2.write_formula(r, 5, f"=IFERROR(D{R}/C{R},\"\")", fmt("num2", level), _div(lp, lc))
            w2.write_formula(r, 6, f"=B{R}*{rate}", fmt("num", level), lv * rate)
            w2.write_formula(r, 7, f"=D{R}-G{R}", fmt("num", level), ld)
            if not top:
                w2.write_formula(r, 8, f"=IFERROR(H{R}/$H$3,\"\")", fmt("pct", level), _div(ld, tlp - tlv * rate))
            w2.write_formula(r, 9, f"=IFERROR(H{R}/B{R},\"\")", fmt("pct", level), _div(ld, lv))
            w2.write_formula(r, 10, f"=IFERROR(H{R}/C{R},\"\")", fmt("num2", level), _div(ld, lc))
        if pn:
            w2.write_number(r, 11, pv, fmt("num", level))
            w2.write_number(r, 12, pc, fmt("num2", level))
            w2.write_number(r, 13, pp, fmt("num", level))
            if not top:
                w2.write_formula(r, 14, f"=IFERROR(N{R}/$N$3,\"\")", fmt("pct", level), _div(pp, total["專"][2]))
            w2.write_formula(r, 15, f"=IFERROR(N{R}/L{R},\"\")", fmt("pct", level), _div(pp, pv))
            w2.write_formula(r, 16, f"=IFERROR(N{R}/M{R},\"\")", fmt("num2", level), _div(pp, pc))
        w2.write_number(r, 17, tv, fmt("num", level))
        w2.write_number(r, 18, tc, fmt("num2", level))
        if not top:
            w2.write_formula(r, 19, f"=IFERROR(S{R}/$S$3,\"\")", fmt("pct", level), _div(tc, total["總"][1]))
        w2.write_number(r, 20, tp, fmt("num", level))
        w2.write_formula(r, 21, f"=IFERROR(U{R}/R{R},\"\")", fmt("pct", level), _div(tp, tv))
        w2.write_formula(r, 22, f"=H{R}+N{R}", fmt("num", level), ld + pp)
        if not top:
            w2.write_formula(r, 23, f"=IFERROR(W{R}/$W$3,\"\")", fmt("pct", level), _div(ld + pp, g_all))
        w2.write_formula(r, 24, f"=IFERROR(U{R}/S{R},\"\")", fmt("num2", level), _div(tp, tc))
        w2.write_formula(r, 25, f"=IFERROR(W{R}/S{R},\"\")", fmt("num2", level), _div(ld + pp, tc))
        w2.write_formula(r, 26, f"=IFERROR(W{R}/R{R},\"\")", fmt("pct", level), _div(ld + pp, tv))

    write_summary_row(2, "總計", total, 0)
    r = 3
    for n in tree:
        if n.level == 1:
            write_summary_row(r, n.label, n.s, 1)
            r += 1
    w2.set_column(0, 0, 16)
    w2.set_column(1, 26, 14)
    st.finish(w2, 2, r - 1, 26, edges=[1, 11, 17])

    # ============ 銷售平均表(引用 各線種細項) ============
    w3.write_string(0, 0, title, st.title)
    w3.write_string(1, 0, f"長約折讓 {pct_txt}(專案不扣) · 已排除產品群「其它」 · 數字引用「各線種細項」分頁",
                    st.subtitle)
    st.header(w3, 2, 3, ["產品群 / 細項", "折扣後毛利率", "折扣後每噸毛利", "折扣後毛利金額占比", "銅量",
                         "噸數占比", "折扣後毛利率", "折扣後每噸毛利", "折扣後毛利金額占比", "銅量", "噸數占比",
                         "毛利率", "每噸毛利", "營業額", "毛利金額占比", "銅量", "噸數占比"], {},
              [(0, 0, "", "item"), (1, 5, "總計", "tot"), (6, 10, "長約", "long"), (11, 16, "專案", "proj")])
    # 欄 → (各線種細項欄, 格式)
    ref = {1: ("K", "pct"), 2: ("J", "num2"), 3: ("H", "pct"), 4: ("C", "num2"), 5: ("D", "pct"),
           6: ("T", "pct"), 7: ("U", "num2"), 9: ("M", "num2"), 10: ("N", "pct"),
           11: ("AA", "pct"), 12: ("AB", "num2"), 13: ("V", "num"), 14: ("Z", "pct"), 15: ("W", "num2"),
           16: ("X", "pct")}

    def val(s: dict, col: str):
        tv, tc, tp, _ = s["總"]
        lv, lc, lp, ln = s["長"]
        pv, pc, pp, pn = s["專"]
        ld = lp - lv * rate
        return {
            "K": _div(ld + pp, tv), "J": _div(ld + pp, tc), "H": _div(ld + pp, g_all), "C": tc,
            "D": _div(tc, total["總"][1]), "T": _div(ld, lv) if ln else None,
            "U": _div(ld, lc) if ln else None, "M": lc if ln else None,
            "N": _div(lc, tlc) if ln else None, "AA": _div(pp, pv) if pn else None,
            "AB": _div(pp, pc) if pn else None, "V": pv if pn else None,
            "Z": _div(pp, total["專"][2]) if pn else None, "W": pc if pn else None,
            "X": _div(pc, total["專"][1]) if pn else None,
        }[col]

    def write_avg_row(r: int, label: str, s: dict, level: int, src_row: int, is_total=False):
        for c in range(17):
            w3.write_blank(r, c, None, fmt("txt", level))
        w3.write_string(r, 0, label, fmt("txt", level))
        lv, lc, lp, ln = s["長"]
        for c, (col, k) in ref.items():
            if is_total and c == 3:
                continue
            v = val(s, col)
            if v is None:
                w3.write_blank(r, c, None, fmt("txt", level))
                continue
            w3.write_formula(r, c, f"=各線種細項!{col}{src_row}", fmt(k, level), v)
        # 長約 折扣後毛利金額占比:長約內占比(總計列 = 長約占全部)
        if is_total:
            w3.write_formula(r, 8, f"=各線種細項!S{T + 1}", fmt("pct", level), _div(tlp - tlv * rate, g_all))
            w3.write_formula(r, 14, f"=各線種細項!Y{T + 1}", fmt("pct", level), _div(total["專"][2], g_all))
            w3.write_number(r, 5, 1, fmt("pct", level))
            # 總計列的噸數占比 = 長約 / 專案 銅量占全部銅量(同人工表 =J/E、=P/E)
            R = r + 1
            w3.write_formula(r, 10, f"=IFERROR(J{R}/E{R},\"\")", fmt("pct", level), _div(tlc, total["總"][1]))
            w3.write_formula(r, 16, f"=IFERROR(P{R}/E{R},\"\")", fmt("pct", level),
                             _div(total["專"][1], total["總"][1]))
        elif ln:
            w3.write_formula(r, 8, f"=IFERROR(各線種細項!S{src_row}/各線種細項!S{T},\"\")", fmt("pct", level),
                             _div(lp - lv * rate, tlp - tlv * rate))
        else:
            w3.write_blank(r, 8, None, fmt("txt", level))

    write_avg_row(4, "總計", total, 0, T, is_total=True)
    r = 5
    for i, n in enumerate(tree):
        if n.level in (1, 2):
            write_avg_row(r, n.label, n.s, n.level, detail_row[i])
            r += 1
    w3.set_column(0, 0, 20)
    w3.set_column(1, 16, 13)
    w3.set_row(0, 26)
    st.finish(w3, 4, r - 1, 16, edges=[1, 6, 11])

    # ============ 明細(已覆寫 產品群/細項/線徑) ============
    headers = list(d.headers)
    data = d.rows.copy()
    data.columns = range(data.shape[1])
    gi = d.idx["產品群"]
    ni = d.idx["品名"]
    data[gi] = df["產品群"].values
    data[ni] = df["品名"].values          # 標準品名
    # 若原檔已有 線徑 / 產品群細項 欄就覆寫,沒有就插入
    if "產品群細項" in d.idx:
        data[d.idx["產品群細項"]] = df["產品群細項"].values
    if "線徑" in d.idx:
        data[d.idx["線徑"]] = df["線徑"].values
    cols = list(range(data.shape[1]))
    out_headers = list(headers)
    if "產品群細項" not in d.idx:
        pos = cols.index(gi) + 1
        cols.insert(pos, "細項")
        out_headers.insert(pos, "產品群細項")
        data["細項"] = df["產品群細項"].values
    if "線徑" not in d.idx:
        pos = cols.index(ni) + 1
        cols.insert(pos, "線徑")
        out_headers.insert(pos, "線徑")
        data["線徑"] = df["線徑"].values
    data = data[cols]
    # 去掉尾端全空欄
    while data.shape[1] and data.iloc[:, -1].isna().all() and not str(out_headers[-1]).strip():
        data = data.iloc[:, :-1]
        out_headers = out_headers[:-1]
    w4.write_row(0, 0, [str(h).strip() for h in out_headers], st.detail_hdr)
    w4.set_row(0, 32)
    w4.set_tab_color("#A6A6A6")
    for ci in range(data.shape[1]):
        colv = data.iloc[:, ci].tolist()
        for ri, v in enumerate(colv, start=1):
            if v is None or (isinstance(v, float) and pd.isna(v)) or v is pd.NaT:
                continue
            if isinstance(v, pd.Timestamp) or hasattr(v, "year") and hasattr(v, "month") and hasattr(v, "day"):
                try:
                    w4.write_datetime(ri, ci, pd.Timestamp(v).to_pydatetime(), F["date"])
                    continue
                except Exception:
                    pass
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                w4.write_number(ri, ci, v)
            else:
                w4.write_string(ri, ci, str(v))
    for ci, h in enumerate(out_headers):
        sample = data.iloc[:200, ci].dropna().astype(str)
        width = max([len(str(h).strip()) * 2] + [len(x) * (1.8 if not x.isascii() else 1.1)
                                                 for x in sample.head(200)])
        w4.set_column(ci, ci, min(max(width + 2, 8), 42))
    w4.freeze_panes(1, 0)
    w4.hide_gridlines(2)
    w4.set_zoom(90)
    w4.autofilter(0, 0, data.shape[0], data.shape[1] - 1)

    wb.close()
    return buf.getvalue()


def period_title(df: pd.DataFrame, unit: str) -> str:
    """例:2026/1~10月一課銷售平均。"""
    if "過帳日期" in df and df["過帳日期"].notna().any():
        d = df["過帳日期"].dropna()
        y, m1, m2 = d.min().year, d.min().month, d.max().month
        if d.max().year == y:
            span = f"{m1}" if m1 == m2 else f"{m1}~{m2}"
            return f"{y}/{span}月{unit}銷售平均"
        return f"{d.min():%Y/%m}~{d.max():%Y/%m}{unit}銷售平均"
    return f"{unit}銷售平均"
