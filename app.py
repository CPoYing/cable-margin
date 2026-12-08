"""民電業務 報價毛利分析工具(Streamlit)。

流程:上傳明細 → 新料號確認 → 依料號對照表覆寫 產品群/細項/線徑/品名 → 產出
銷售平均表、線種整理、各線種細項(+ 已整理明細)Excel。
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

import engine as E
from mapping_store import ConflictError, Store, now_tw

st.set_page_config(page_title="報價毛利分析", page_icon="📊", layout="wide")


# ------------------------------------------------------------------ 狀態

@st.cache_resource
def get_store() -> Store:
    try:
        gh = dict(st.secrets["github"]) if "github" in st.secrets else None
    except Exception:   # 本機沒有 secrets.toml → 用本機檔案
        gh = None
    return Store(gh)


store = get_store()
ss = st.session_state
if "snap" not in ss:
    ss.snap = store.load()


def reload_mapping():
    ss.snap = store.load()


def options():
    m = ss.snap.df
    groups = [g for g in E.GROUP_ORDER if g in set(m["產品群"])]
    groups += sorted(set(m["產品群"]) - set(groups))
    subs = {g: sorted(set(m.loc[m["產品群"] == g, "產品群細項"]),
                      key=lambda s: (E.SUB_ORDER.get(g, []).index(s) if s in E.SUB_ORDER.get(g, []) else 99, s))
            for g in groups}
    return groups, subs


def validate(rows: pd.DataFrame) -> list[str]:
    _, subs = options()
    msgs = []
    for r in rows.itertuples(index=False):
        if not str(r.產品群).strip() or not str(r.產品群細項).strip():
            msgs.append(f"❌ {r.成品料號}:產品群與細項都必填")
        elif r.產品群細項 not in subs.get(r.產品群, []):
            msgs.append(f"⚠️ {r.成品料號}:「{r.產品群} / {r.產品群細項}」是新的細項(會新增)")
    return msgs


# ------------------------------------------------------------------ 側邊欄

with st.sidebar:
    st.header("📊 報價毛利分析")
    who = st.text_input("你的名字(修改對照表時記錄用)", key="who")
    st.caption(f"對照表:{len(ss.snap.df):,} 個料號 · 存放於 {store.backend}")
    if st.button("🔄 重新載入對照表"):
        reload_mapping()
        st.rerun()

tab_run, tab_map, tab_help = st.tabs(["① 產出報表", "② 料號對照表", "說明"])


# ------------------------------------------------------------------ ① 產出報表

@st.cache_data(show_spinner=False, max_entries=2)
def read_upload(data: bytes, name: str):
    import io
    d = E.read_detail(io.BytesIO(data))
    return d, E.frame(d)


with tab_run:
    up = st.file_uploader("上傳明細 Excel(檔名不限;會自動找含「成品料號、產品群、課別、營業額…」欄位的分頁)",
                          type=["xlsx", "xlsm"])
    if up:
        try:
            with st.spinner("讀取中…(大檔約 10 秒)"):
                d, raw = read_upload(up.getvalue(), up.name)
        except Exception as e:
            st.error(f"讀取失敗:{e}")
            st.stop()

        mapping = ss.snap.df
        st.success(f"讀到分頁「{d.sheet_name}」:{len(raw):,} 筆、{raw['成品料號'].nunique():,} 個料號")

        # ---- 新料號
        new = E.find_new_parts(raw, mapping)
        if len(new):
            st.subheader(f"🆕 有 {len(new)} 個新料號,請確認分類")
            st.caption("已依品名規則預填建議;確認無誤後按「寫入對照表」,之後大家匯入就會直接套用。")
            groups, subs = options()
            all_subs = sorted({s for v in subs.values() for s in v})
            edited = st.data_editor(
                new[["成品料號", "品名", "線徑", "芯數", "產品群", "產品群細項", "營業額", "備註"]],
                hide_index=True, width="stretch", key="new_editor",
                disabled=["成品料號", "營業額", "備註"],
                column_config={
                    "產品群": st.column_config.SelectboxColumn(options=groups + ["其它"], required=True),
                    "產品群細項": st.column_config.TextColumn(help="現有細項:" + "、".join(all_subs)),
                    "營業額": st.column_config.NumberColumn(format="%,.0f"),
                },
            )
            msgs = validate(edited)
            for m_ in msgs:
                (st.error if m_.startswith("❌") else st.warning)(m_)
            if not who.strip():
                st.info("👈 請先在左側輸入你的名字,才能寫入對照表(會記錄是誰確認的)")
            if st.button("✅ 寫入對照表", type="primary",
                         disabled=not who.strip() or any(m_.startswith("❌") for m_ in msgs)):
                try:
                    ss.snap = store.upsert(edited.drop(columns=["營業額", "備註"]), ss.snap, who, "新料號確認")
                    st.toast(f"已寫入 {len(edited)} 個料號")
                    st.rerun()
                except ConflictError as e:
                    st.error(str(e))
            st.stop()

        # ---- 套用對照表
        df = E.apply_mapping(raw, mapping)
        calc = E.for_calc(df)
        excluded = len(df) - len(calc)

        with st.expander("對照表覆寫了哪些資料", expanded=False):
            chg_g = df[df["原產品群"] != df["產品群"]]
            chg_n = df[df["原品名"] != df["品名"]]
            st.write(f"- 產品群被更正:{len(chg_g):,} 筆({chg_g['成品料號'].nunique()} 個料號)")
            st.write(f"- 品名統一為標準寫法:{len(chg_n):,} 筆({chg_n['成品料號'].nunique()} 個料號)")
            st.write(f"- 排除「其它」(運費、原料轉售等):{excluded:,} 筆")
            if len(chg_g):
                st.dataframe(chg_g.groupby(["成品料號", "品名", "原產品群", "產品群"]).size()
                             .rename("筆數").reset_index(), hide_index=True, width="stretch")

        c1, c2 = st.columns(2)
        rate = c1.number_input("長約折讓率(%)", min_value=0.0, max_value=100.0, value=10.0, step=0.5) / 100
        unit = c2.text_input("單位名稱(標題用)", value="一課")
        title = st.text_input("銷售平均表標題", value=E.period_title(calc, unit))

        # ---- 預覽:線種整理
        tot = E._sums(calc)
        g_all = tot["長"][2] - tot["長"][0] * rate + tot["專"][2]
        rows = []
        for n in E.build_tree(calc):
            if n.level != 1:
                continue
            tv, tc, tp, _ = n.s["總"]
            lv, lc, lp, _ = n.s["長"]
            pv, pc, pp, _ = n.s["專"]
            dis = lp - lv * rate + pp
            rows.append({"產品群": n.label, "總營業額": tv, "總銅量": tc, "折扣後總毛利": dis,
                         "折扣後毛利率": dis / tv if tv else None, "折扣後每噸毛利": dis / tc if tc else None,
                         "毛利金額占比": dis / g_all if g_all else None})
        prev = pd.DataFrame(rows)
        m1, m2, m3 = st.columns(3)
        m1.metric("總營業額", f"{tot['總'][0]:,.0f}")
        m2.metric("折扣後毛利率", f"{g_all / tot['總'][0]:.2%}" if tot["總"][0] else "-")
        m3.metric("折扣後每噸毛利", f"{g_all / tot['總'][1]:,.2f}" if tot["總"][1] else "-")
        st.dataframe(prev, hide_index=True, width="stretch", column_config={
            "總營業額": st.column_config.NumberColumn(format="%,.0f"),
            "總銅量": st.column_config.NumberColumn(format="%,.0f"),
            "折扣後總毛利": st.column_config.NumberColumn(format="%,.0f"),
            "折扣後毛利率": st.column_config.NumberColumn(format="percent"),
            "折扣後每噸毛利": st.column_config.NumberColumn(format="%,.2f"),
            "毛利金額占比": st.column_config.NumberColumn(format="percent"),
        })

        if st.button("📥 產出 Excel", type="primary"):
            with st.spinner("產出中…(約 15 秒)"):
                ss.out = E.build_workbook(d, df, rate, title)
                ss.out_name = f"{title.replace('/', '-')}_{now_tw():%Y%m%d}.xlsx"
        if ss.get("out"):
            st.download_button("⬇️ 下載", ss.out, file_name=ss.out_name,
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ------------------------------------------------------------------ ② 料號對照表

with tab_map:
    m = ss.snap.df
    groups, subs = options()
    c1, c2, c3 = st.columns([2, 1, 1])
    q = c1.text_input("搜尋 料號 / 品名", placeholder="例:LSFH、G3515")
    fg = c2.selectbox("產品群", ["(全部)"] + groups + ["其它"])
    fs = c3.selectbox("細項", ["(全部)"] + (subs.get(fg, []) if fg != "(全部)" else []))
    view = m
    if q:
        view = view[view["成品料號"].str.contains(q, case=False, regex=False)
                    | view["品名"].str.contains(q, case=False, regex=False)]
    if fg != "(全部)":
        view = view[view["產品群"] == fg]
    if fs != "(全部)":
        view = view[view["產品群細項"] == fs]
    st.caption(f"顯示 {len(view):,} / {len(m):,} 筆。可直接修改 產品群、細項、品名、線徑,改完按「儲存修改」。")

    ed = st.data_editor(
        view, hide_index=True, width="stretch", key="map_editor", height=520,
        disabled=["成品料號", "芯數", "來源", "更新日"],
        column_config={
            "產品群": st.column_config.SelectboxColumn(options=groups + ["其它"], required=True),
            "產品群細項": st.column_config.TextColumn(required=True),
        },
    )
    cols = ["品名", "線徑", "產品群", "產品群細項"]
    diff = ed[(ed[cols].astype(str) != view[cols].astype(str)).any(axis=1)]
    if len(diff):
        st.info(f"有 {len(diff)} 筆修改尚未儲存")
        for m_ in validate(diff):
            (st.error if m_.startswith("❌") else st.warning)(m_)
    b1, b2 = st.columns([1, 5])
    if b1.button("💾 儲存修改", type="primary", disabled=not len(diff)):
        if not who.strip():
            st.error("請先在左側輸入你的名字")
        elif any(x.startswith("❌") for x in validate(diff)):
            st.error("有必填欄位空白")
        else:
            try:
                diff = diff.assign(芯數=diff["品名"].map(lambda n: str(E.extract_cores(n) or "")))
                ss.snap = store.upsert(diff, ss.snap, who, "人工修改")
                st.toast(f"已儲存 {len(diff)} 筆")
                st.rerun()
            except ConflictError as e:
                st.error(str(e))
    b2.download_button("⬇️ 下載對照表 CSV", ("﻿" + m.to_csv(index=False)).encode("utf-8"),
                       file_name=f"料號對照表_{now_tw():%Y%m%d}.csv", mime="text/csv")


# ------------------------------------------------------------------ 說明

with tab_help:
    st.markdown("""
**怎麼用**
1. 到「① 產出報表」上傳明細 Excel(檔名、分頁名稱都不限,例如 `115`、`116`)。
2. 如果有對照表裡沒有的新料號,畫面會列出來並預填建議分類,確認後按「寫入對照表」。
3. 設定長約折讓率(預設 10%)後按「產出 Excel」下載。

**程式會自動做的事**
- 依 **成品料號** 查對照表,覆寫 產品群、產品群細項、線徑,品名統一為標準寫法
  (`MM2→mm²`、`MM→mm`、`X→×`、`ROHS→RoHS`)。
- 排除產品群為「其它」的列(代墊運費、PE 粒/交連劑等),明細分頁仍保留。
- 折讓只算在「經銷長約」;專案不扣折讓。

**產出檔分頁**:銷售平均表、線種整理、各線種細項(可依層級收合)、明細(已整理)。比率欄位都是 Excel 公式,可追溯。

**新料號的建議規則**(依品名判斷)
| 產品群 | 細項規則 |
|---|---|
| PVC電線(IV) | 品名含 105℃ → 105℃,否則 IV |
| PVC電纜 | 有遮蔽 → VV隔離;≤8mm² → VV小;其餘 VV大 |
| XLPE電纜 | 有遮蔽 → CV銅帶;單芯 → CV;多芯 ≤8mm² → CV多芯 2~8mm2;其餘 CV多芯 14~38mm2 |
| 耐火電纜 | 840/950℃ × 單/多芯 |
| 耐熱電纜 | 單芯 / 多芯 / 多芯遮蔽 |
| LSNH電纜 | 單芯 CL / 多芯 CL多芯(LSFH 且無 840/950、非高壓者自動歸 LSNH) |
| 高壓 | 25KV / 15KV / 2~8 KV |
""")
