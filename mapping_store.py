"""料號對照表的讀寫。

- 有設定 GitHub(st.secrets["github"])→ 讀寫 repo 內的 CSV,每次儲存都是一個 commit,
  所以大家改的都會留下紀錄,也不會因雲端主機重開而消失。
- 沒設定 → 讀寫本機 data/料號對照表.csv(本機開發用)。
"""
from __future__ import annotations

import base64
import io
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd
import requests

import engine as E

LOCAL_PATH = Path(__file__).parent / "data" / "料號對照表.csv"
TW = timezone(timedelta(hours=8))


def now_tw() -> datetime:
    return datetime.now(TW)


def _to_csv(df: pd.DataFrame) -> bytes:
    buf = io.StringIO()
    df.sort_values(["產品群", "產品群細項", "成品料號"]).to_csv(buf, index=False)
    return ("﻿" + buf.getvalue()).encode("utf-8")   # BOM:Excel 開中文不亂碼


def _from_csv(raw: bytes) -> pd.DataFrame:
    return E.normalize_mapping(pd.read_csv(io.BytesIO(raw), dtype=str, encoding="utf-8-sig", keep_default_na=False))


class ConflictError(RuntimeError):
    pass


@dataclass
class Snapshot:
    df: pd.DataFrame
    version: str | None      # GitHub 檔案 sha;本機為修改時間


class Store:
    def __init__(self, github: dict | None = None):
        self.gh = github if github and github.get("token") and github.get("repo") else None

    @property
    def backend(self) -> str:
        return f"GitHub:{self.gh['repo']}" if self.gh else "本機檔案"

    # ------------------------------------------------ GitHub
    def _url(self) -> str:
        path = self.gh.get("path", "data/料號對照表.csv")
        return f"https://api.github.com/repos/{self.gh['repo']}/contents/{path}"

    def _headers(self) -> dict:
        return {"Authorization": f"Bearer {self.gh['token']}", "Accept": "application/vnd.github+json",
                "X-GitHub-Api-Version": "2022-11-28"}

    def _branch(self) -> str:
        return self.gh.get("branch", "main")

    def load(self) -> Snapshot:
        if not self.gh:
            return Snapshot(_from_csv(LOCAL_PATH.read_bytes()), str(LOCAL_PATH.stat().st_mtime_ns))
        r = requests.get(self._url(), headers=self._headers(), params={"ref": self._branch()}, timeout=30)
        r.raise_for_status()
        j = r.json()
        if j.get("content") and j.get("encoding") == "base64":
            raw = base64.b64decode(j["content"])
        else:  # 檔案 > 1MB 時 API 不回 content,改抓 raw
            rr = requests.get(self._url(), headers={**self._headers(), "Accept": "application/vnd.github.raw"},
                              params={"ref": self._branch()}, timeout=60)
            rr.raise_for_status()
            raw = rr.content
        return Snapshot(_from_csv(raw), j["sha"])

    def _write(self, df: pd.DataFrame, version: str | None, message: str) -> str | None:
        body = _to_csv(df)
        if not self.gh:
            cur = str(LOCAL_PATH.stat().st_mtime_ns)
            if version and cur != version:
                raise ConflictError("對照表已被其他人更新")
            LOCAL_PATH.write_bytes(body)
            return str(LOCAL_PATH.stat().st_mtime_ns)
        payload = {"message": message, "content": base64.b64encode(body).decode(), "branch": self._branch(),
                   "sha": version}
        r = requests.put(self._url(), headers=self._headers(), json=payload, timeout=60)
        if r.status_code in (409, 422) and "sha" in r.text.lower():
            raise ConflictError("對照表已被其他人更新")
        r.raise_for_status()
        return r.json()["content"]["sha"]

    def upsert(self, rows: pd.DataFrame, base: Snapshot, who: str, source: str) -> Snapshot:
        """把 rows(以成品料號為鍵)寫進對照表。若期間有人改過,以最新版為底重新套用後再存。"""
        rows = E.normalize_mapping(rows.assign(
            來源=f"{source}({who})" if who else source,
            更新日=now_tw().strftime("%Y-%m-%d")))
        msg = f"料號對照表:{source} {len(rows)} 筆" + (f" by {who}" if who else "")
        snap = base
        for _ in range(3):
            merged = pd.concat([snap.df[~snap.df["成品料號"].isin(rows["成品料號"])], rows], ignore_index=True)
            try:
                ver = self._write(merged, snap.version, msg)
                return Snapshot(E.normalize_mapping(merged), ver)
            except ConflictError:
                snap = self.load()
        raise ConflictError("儲存失敗:對照表一直被同時修改,請重新整理後再試")
