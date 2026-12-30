"""記住已整理好的月份,讓每月只需上傳當月原始檔。

存在本機 history/<年>/<年月>.pkl(已列入 .gitignore,含客戶與毛利資料,不可上傳)。
只在本機模式使用;雲端部署時停用。
"""
from __future__ import annotations

import os
from pathlib import Path

import pandas as pd

import raw_clean as R

DIR = Path(os.environ.get("CABLE_MARGIN_HISTORY") or Path(__file__).parent / "history")
_CMP = ["參考文件", "項次", "成品料號", "課別", "營業額", "銅量", "報價毛利"]


def _path(month: str) -> Path:
    return DIR / month.split(".")[0] / f"{month}.pkl"


def saved_months(year: str | None = None) -> list[str]:
    ms = (p.stem for p in DIR.glob("*/*.pkl"))
    return sorted(m for m in ms if R.valid_month(m) and (year is None or m.startswith(year + ".")))


def signature(months: list[str]) -> tuple:
    return tuple((m, _path(m).stat().st_mtime_ns) for m in months)


def load_part(months: list[str]) -> R.Part:
    return R.Part("已記住的月份", False, R._concat([pd.read_pickle(_path(m)) for m in months]))


def split(p: R.Part) -> dict[str, pd.DataFrame]:
    """依年月拆開;每列都帶統一格式的年月。"""
    rows = p.rows.copy()
    ym = ("年月", 1)
    if p.is_raw:
        ms = pd.Series(p.month, index=rows.index)
    else:
        if ym not in rows.columns:
            return {}
        ms = rows[ym].map(R.fmt_month)
        if not ms.map(R.valid_month).all():
            return {}                       # 有年月不明的列,不記,以免漏資料
        rows = rows[[c for c in rows.columns if c != ym]]
    rows.insert(0, "_", ms)
    rows.columns = pd.Index([ym, *rows.columns[1:]], tupleize_cols=False)
    return {m: g.reset_index(drop=True) for m, g in rows.groupby(ms)}


def _content(t: pd.DataFrame) -> list[tuple]:
    def norm(v):
        if v is None or pd.isna(v):
            return ""
        try:
            return f"{float(v):.4f}"
        except (TypeError, ValueError):
            return str(v).strip()
    cols = [t[(c, 1)].map(norm) if (c, 1) in t.columns else pd.Series("", index=t.index) for c in _CMP]
    return sorted(zip(*cols))


def save(month: str, rows: pd.DataFrame) -> None:
    path = _path(month)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    rows.to_pickle(tmp)
    os.replace(tmp, path)


def remember(parts: list[R.Part]) -> tuple[list[str], dict[str, pd.DataFrame]]:
    """新月份直接記住;已記過但內容不同的不覆蓋,回傳給使用者決定。"""
    added, changed = [], {}
    for p in parts:
        if p.is_raw and p.date_month and p.date_month != p.month:
            continue                        # 年月與過帳日期不符,可能填錯,不記
        for m, rows in split(p).items():
            if not _path(m).exists():
                save(m, rows)
                added.append(m)
            elif _content(pd.read_pickle(_path(m))) != _content(rows):
                changed[m] = rows
    return sorted(added), changed
