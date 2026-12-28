import base64
import html
import json
import os
import re
from pathlib import Path
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="PRO POKER｜撲洛德州撲克競技俱樂部 - 絕地求生手機爭奪戰",
    page_icon="♠️",
    layout="centered",
)

# ==============================================================================
# 【設定區】
# 1. 上線雲端版：若將雲端榜單放上 Google 試算表並公開共用，可將匯出 CSV 網址填入 GOOGLE_SHEET_CSV_URL
# 2. 本機／同步測試版：若留空，會依序尋找 G 槽雲端同步檔或本機公告榜 CSV
# ==============================================================================
GOOGLE_SHEET_CSV_URL = ""
LOCAL_CANDIDATE_FILES = [
    r"G:\我的雲端硬碟\絕地求生手機爭奪戰\絕地求生_每日公告排行榜.csv",
    "絕地求生_每日公告排行榜.csv",
]
WINNERS_PATH = Path("winners.json")


@st.cache_data
def get_logo_base64(img_path: str = "logo.png") -> str:
    if not os.path.exists(img_path):
        return ""
    with open(img_path, "rb") as f:
        return base64.b64encode(f.read()).decode("utf-8")


@st.cache_data(ttl=300)
def load_winners() -> list:
    if not WINNERS_PATH.exists():
        return []
    try:
        with open(WINNERS_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, list) else []
    except Exception:
        return []


SUIT_STRIP_HTML = (
    '<div class="suit-strip">'
    '<span class="suit-item"><svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 2L20 11C22 13.2 22 16.5 19.8 18.2C18 19.6 15.5 19.4 13.8 17.8L12 16L10.2 17.8C8.5 19.4 6 19.6 4.2 18.2C2 16.5 2 13.2 4 11L12 2Z" fill="currentColor"/><path d="M12 18.5L8.5 22H15.5L12 18.5Z" fill="currentColor"/></svg><span>黑桃</span></span>'
    '<span class="suit-item"><svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 2.5L20.5 11L12 18.5L3.5 11L12 2.5Z" fill="currentColor"/><path d="M12 19L9 22H15L12 19Z" fill="currentColor"/></svg><span>菱形</span></span>'
    '<span class="suit-item"><svg viewBox="0 0 24 24" class="suit-icon"><circle cx="12" cy="7.5" r="4" fill="currentColor"/><circle cx="7.5" cy="13.5" r="4" fill="currentColor"/><circle cx="16.5" cy="13.5" r="4" fill="currentColor"/><path d="M12 17.5L8.8 22H15.2L12 17.5Z" fill="currentColor"/></svg><span>梅花</span></span>'
    '<span class="suit-item"><svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 18.2C12 18.2 3.5 12.8 3.5 7.5C3.5 4.8 5.6 3 8.1 3C9.8 3 11.2 3.9 12 5.2C12.8 3.9 14.2 3 15.9 3C18.4 3 20.5 4.8 20.5 7.5C20.5 12.8 12 18.2 12 18.2Z" fill="currentColor"/><path d="M12 18.8L9.2 22H14.8L12 18.8Z" fill="currentColor"/></svg><span>愛心</span></span>'
    '</div>'
)

st.markdown(
    """<style>
.stApp {
    background: radial-gradient(circle at 50% 0%, rgba(212, 175, 55, 0.14) 0%, rgba(26, 20, 16, 0.96) 38%, #0e0c0a 100%);
    color: #f5f5f4;
}
.brand-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    background: rgba(24, 19, 15, 0.94);
    border: 1px solid rgba(212, 175, 55, 0.4);
    border-radius: 14px;
    padding: 12px 18px;
    margin-bottom: 14px;
    box-shadow: 0 8px 24px rgba(0, 0, 0, 0.45);
}
.brand-logo-img {
    height: 54px;
    width: auto;
    object-fit: contain;
    display: block;
}
.brand-tag {
    background: rgba(234, 179, 8, 0.16);
    color: #facc15;
    border: 1px solid rgba(234, 179, 8, 0.45);
    border-radius: 999px;
    padding: 5px 12px;
    font-size: 0.78rem;
    font-weight: 700;
    white-space: nowrap;
}
.hero-card {
    position: relative;
    overflow: hidden;
    background: linear-gradient(145deg, rgba(36, 28, 21, 0.96), rgba(17, 14, 12, 0.98));
    border: 1px solid rgba(212, 175, 55, 0.5);
    border-radius: 16px;
    padding: 20px 22px 16px 22px;
    margin-bottom: 16px;
    box-shadow: 0 12px 30px rgba(0, 0, 0, 0.55);
}
.hero-watermark {
    position: absolute;
    right: -10px;
    bottom: -16px;
    font-size: 6.5rem;
    color: rgba(212, 175, 55, 0.07);
    pointer-events: none;
    user-select: none;
    line-height: 1;
}
.hero-title {
    font-size: 1.55rem;
    font-weight: 800;
    color: #ffffff;
    margin: 0 0 8px 0;
    letter-spacing: 0.02em;
}
.hero-sub {
    color: #e7e5e4;
    font-size: 0.9rem;
    margin: 0 0 12px 0;
    line-height: 1.6;
}
.suit-strip {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    padding-top: 10px;
    border-top: 1px solid rgba(212, 175, 55, 0.25);
}
.suit-item {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: 0.78rem;
    color: #f5f5f4;
    background: rgba(255, 255, 255, 0.06);
    border: 1px solid rgba(212, 175, 55, 0.28);
    border-radius: 8px;
    padding: 4px 10px;
}
.suit-icon {
    width: 14px;
    height: 14px;
    color: #facc15;
}
div[data-testid="stTextInput"] label p {
    color: #f5f5f4 !important;
    font-weight: 600 !important;
    font-size: 0.95rem !important;
}
button[kind="primaryFormSubmit"] {
    background: linear-gradient(135deg, #d97706, #eab308) !important;
    color: #14110f !important;
    font-weight: 800 !important;
    border: none !important;
}
.winner-grid {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 12px;
    margin: 8px 0 16px 0;
}
@media (max-width: 640px) {
    .winner-grid {
        grid-template-columns: 1fr;
    }
}
.winner-card {
    background: linear-gradient(160deg, rgba(44, 34, 21, 0.96), rgba(18, 15, 12, 0.98));
    border: 1px solid rgba(212, 175, 55, 0.55);
    border-radius: 14px;
    padding: 14px;
    box-shadow: 0 10px 24px rgba(0, 0, 0, 0.45);
}
.winner-card.gold-1 {
    border-color: #facc15;
    box-shadow: 0 0 20px rgba(250, 204, 21, 0.22);
}
.winner-medal {
    font-size: 0.85rem;
    font-weight: 800;
    color: #facc15;
    margin-bottom: 4px;
}
.winner-name {
    font-size: 1.08rem;
    font-weight: 800;
    color: #ffffff;
    margin-bottom: 6px;
}
.winner-meta {
    font-size: 0.82rem;
    color: #e7e5e4;
    line-height: 1.5;
}
.winner-photo {
    width: 100%;
    max-height: 190px;
    object-fit: cover;
    border-radius: 10px;
    border: 1px solid rgba(212, 175, 55, 0.35);
    margin-bottom: 10px;
    display: block;
}
.podium-wrap {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin: 12px 0 16px 0;
}
.podium-card {
    background: rgba(26, 21, 17, 0.94);
    border: 1px solid rgba(212, 175, 55, 0.35);
    border-radius: 12px;
    padding: 12px 10px;
    text-align: center;
}
.podium-card.rank-1 {
    border-color: #facc15;
    box-shadow: 0 0 18px rgba(250, 204, 21, 0.2);
    background: linear-gradient(180deg, rgba(61, 47, 16, 0.5), rgba(24, 19, 15, 0.96));
}
.podium-rank {
    font-size: 0.8rem;
    font-weight: 700;
    color: #facc15;
    margin-bottom: 4px;
}
.podium-name {
    font-size: 0.95rem;
    font-weight: 700;
    color: #ffffff;
    margin-bottom: 4px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.podium-pts {
    font-size: 1.05rem;
    font-weight: 800;
    color: #fde047;
}
.pp-table-wrap {
    width: 100%;
    overflow-x: auto;
    border-radius: 12px;
    border: 1px solid rgba(212, 175, 55, 0.35);
    background: linear-gradient(180deg, rgba(32, 25, 19, 0.96), rgba(16, 13, 11, 0.98));
    box-shadow: 0 10px 24px rgba(0, 0, 0, 0.45);
}
.pp-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.88rem;
    color: #f5f5f4;
}
.pp-table th {
    background: rgba(212, 175, 55, 0.16);
    color: #fde047;
    font-weight: 700;
    padding: 10px 8px;
    text-align: center;
    border-bottom: 1px solid rgba(212, 175, 55, 0.35);
    white-space: nowrap;
}
.pp-table td {
    padding: 9px 8px;
    text-align: center;
    border-bottom: 1px solid rgba(255, 255, 255, 0.06);
    white-space: nowrap;
}
.pp-table tr:nth-child(even) td {
    background: rgba(255, 255, 255, 0.025);
}
.pp-table tr.top-row td:first-child {
    color: #facc15;
    font-weight: 800;
}
.pp-table td.games-col {
    color: #e7e5e4;
    font-weight: 600;
}
.pp-table td.pts-col {
    color: #facc15;
    font-weight: 800;
}
.pp-table td.tip-col {
    text-align: left;
    color: #e7e5e4;
}
div[data-testid="stMetric"] {
    background: rgba(26, 21, 17, 0.92);
    border: 1px solid rgba(212, 175, 55, 0.32);
    border-radius: 12px;
    padding: 12px 14px;
}
div[data-testid="stMetricLabel"] p {
    color: #e7e5e4 !important;
    font-weight: 600 !important;
}
div[data-testid="stMetricValue"] {
    color: #facc15 !important;
}
.pp-footer {
    text-align: center;
    color: #d6d3d1;
    font-size: 0.8rem;
    margin-top: 24px;
    padding-top: 12px;
    border-top: 1px solid rgba(212, 175, 55, 0.22);
}
</style>""",
    unsafe_allow_html=True,
)


def normalize_id(raw_val) -> str:
    if raw_val is None or (isinstance(raw_val, float) and pd.isna(raw_val)):
        return ""
    s = str(raw_val).strip()
    if s.lower() in ("", "nan", "none", "-"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s.upper()


def normalize_name_query(raw_val) -> str:
    if raw_val is None or (isinstance(raw_val, float) and pd.isna(raw_val)):
        return ""
    return re.sub(r"\s+", "", str(raw_val).strip()).lower()


def mask_name(name_val) -> str:
    s = str(name_val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return "選手"
    if len(s) == 1:
        return s
    if len(s) == 2:
        return s[0] + "＊"
    return s[0] + "＊" * (len(s) - 2) + s[-1]


def _fmt_num(val) -> str:
    f = float(val)
    return f"{f:,.1f}" if f % 1 != 0 else f"{f:,.0f}"


def _img_data_uri(path_str: str) -> str:
    p = Path(path_str)
    if not p.exists() or not p.is_file():
        return ""
    ext = p.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext or 'png'}"
    b64 = base64.b64encode(p.read_bytes()).decode("utf-8")
    return f"data:{mime};base64,{b64}"


@st.cache_data(ttl=60)
def load_board() -> tuple[pd.DataFrame, str]:
    df = pd.DataFrame()
    src = ""

    if GOOGLE_SHEET_CSV_URL.strip():
        df = pd.read_csv(GOOGLE_SHEET_CSV_URL.strip())
        src = "雲端試算表同步來源"
    else:
        for p in LOCAL_CANDIDATE_FILES:
            if os.path.exists(p):
                df = pd.read_csv(p)
                src = p
                break

    if df.empty:
        return pd.DataFrame(), "尚未找到榜單檔案"

    for col in (
        "目前排名",
        "本輪參賽場次",
        "三輪參賽場次",
        "上輪10%保留分",
        "本輪實得積分",
        "本輪核銷扣分",
        "本輪目前淨積分",
        "全季原始總積分",
        "本輪已領手機",
    ):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["_hp_id"] = df.get("HyperPoker ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_pf_id"] = df.get("Pokerfans ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_ply_id"] = df.get("系統歸戶編號", pd.Series([""] * len(df))).apply(normalize_id)
    df["_raw_name"] = df.get("會員姓名", pd.Series(["選手"] * len(df))).fillna("選手").astype(str).str.strip()
    df["_norm_name"] = df["_raw_name"].apply(normalize_name_query)
    df["_masked_name"] = df["_raw_name"].apply(mask_name)
    return df, src


logo_b64 = get_logo_base64("logo.png")
if logo_b64:
    brand_left_html = (
        f'<img src="data:image/png;base64,{logo_b64}" '
        f'class="brand-logo-img" alt="PRO POKER 撲洛德州撲克競技俱樂部">'
    )
else:
    brand_left_html = (
        '<div><div style="font-size:1.05rem;font-weight:800;color:#fff;">PRO POKER</div>'
        '<div style="font-size:0.8rem;color:#e7e5e4;">撲洛德州撲克競技俱樂部</div></div>'
    )

top_col_l, top_col_r = st.columns([5, 1.3])
with top_col_l:
    st.markdown(
        f'<div class="brand-header">{brand_left_html}<div class="brand-tag">♠️ 限時錦標賽專屬活動</div></div>',
        unsafe_allow_html=True,
    )
with top_col_r:
    st.write("")
    if st.button("🔄 刷新", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

header_html = (
    f'<div class="hero-card">'
    f'<div class="hero-watermark">♠</div>'
    f'<h1 class="hero-title">絕地求生手機爭奪戰｜積分即時查詢</h1>'
    f'<p class="hero-sub">本輪淨積分＝上輪10%保留分＋本輪實得積分－本輪核銷扣分<br>'
    f'輸入您的會員編號（HyperPoker ID / Pokerfans ID / 歸戶編號）或「會員姓名」即可查詢目前排名與衝刺進度。</p>'
    f'{SUIT_STRIP_HTML}'
    f'</div>'
)
st.markdown(header_html, unsafe_allow_html=True)

df_board, src_info = load_board()
if df_board.empty:
    st.warning(f"目前尚未讀取到榜單資料（{src_info}）。請先執行「一鍵讀取上傳公告榜.bat」或「自動執行.bat」。")
    st.stop()

if "榜單更新時間" in df_board.columns and df_board["榜單更新時間"].notna().any():
    latest_str = str(df_board["榜單更新時間"].dropna().iloc[0]).strip()
    st.caption(f"🕒 榜單資訊：{latest_str} ｜ 上榜選手：{len(df_board)} 人")

with st.form("query_form", clear_on_submit=False):
    raw_q = st.text_input("請輸入您的會員編號或姓名", placeholder="例如：439791、PLY008 或 王陽明")
    submitted = st.form_submit_button("🔍 查詢我的積分", type="primary", width="stretch")

q_text = str(raw_q or "").strip()
q_id = normalize_id(q_text)
q_name = normalize_name_query(q_text)

if submitted or q_text:
    if not q_text:
        st.error("請先輸入會員編號或姓名再查詢！")
    else:
        id_mask = pd.Series([False] * len(df_board), index=df_board.index)
        if q_id:
            id_mask = (
                (df_board["_hp_id"] == q_id)
                | (df_board["_pf_id"] == q_id)
                | (df_board["_ply_id"] == q_id)
            )
            if not id_mask.any() and q_id.isdigit():
                id_mask = df_board["_hp_id"].str.endswith(q_id) | df_board["_pf_id"].str.endswith(q_id)

        name_mask = pd.Series([False] * len(df_board), index=df_board.index)
        if q_name:
            exact_name_mask = df_board["_norm_name"] == q_name
            if exact_name_mask.any():
                name_mask = exact_name_mask
            else:
                name_mask = df_board["_norm_name"].str.contains(re.escape(q_name), na=False)

        matched = df_board[id_mask] if id_mask.any() else df_board[name_mask]

        if matched.empty:
            st.warning(f"查無「{q_text}」的積分紀錄，請確認編號或姓名是否正確，或於賽後結算完畢再查詢。")
        else:
            if len(matched) > 1:
                st.info(f"共找到 {len(matched)} 筆符合「{q_text}」的紀錄，以下為您逐筆顯示：")

            for _, r in matched.iterrows():
                net_pts = float(r.get("本輪目前淨積分", 0))
                season_pts = float(r.get("全季原始總積分", 0))
                rank_val = int(r.get("目前排名", 0))
                phone_cnt = int(r.get("本輪已領手機", 0))
                round_games = int(r.get("本輪參賽場次", 0))
                season_games = int(r.get("三輪參賽場次", 0))
                status_tip = str(r.get("衝刺狀態提示", "") or "").strip()
                raw_name_display = r.get("_raw_name", "選手")
                masked_name_display = r.get("_masked_name", "選手")

                st.success(
                    f"選手：**{raw_name_display}**（顯示名：`{masked_name_display}` ｜ "
                    f"本輪參賽 **{round_games}** 場｜三輪累計 **{season_games}** 場）"
                )
                c1, c2, c3 = st.columns(3)
                c1.metric("🔥 本輪目前淨積分", f"{_fmt_num(net_pts)} 分")
                c2.metric("🏆 目前排名", f"第 {rank_val} 名", f"共 {len(df_board)} 人")
                c3.metric("🌟 全季原始總積分", f"{_fmt_num(season_pts)} 分")

                if status_tip:
                    st.info(f"📌 衝刺狀態：**{status_tip}**（本輪已領手機：{phone_cnt} 台）")

with st.expander("🏆 查看目前前 10 名排行榜（點擊展開）", expanded=False):
    top3_rows = df_board.head(3)
    if len(top3_rows) >= 3:
        r1 = top3_rows.iloc[0]
        r2 = top3_rows.iloc[1]
        r3 = top3_rows.iloc[2]
        podium_html = (
            f'<div class="podium-wrap">'
            f'<div class="podium-card"><div class="podium-rank">♦️ No. 2</div>'
            f'<div class="podium-name">{html.escape(str(r2["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(r2.get("本輪目前淨積分", 0))} 分</div></div>'
            f'<div class="podium-card rank-1"><div class="podium-rank">♠️ No. 1</div>'
            f'<div class="podium-name">{html.escape(str(r1["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(r1.get("本輪目前淨積分", 0))} 分</div></div>'
            f'<div class="podium-card"><div class="podium-rank">♣️ No. 3</div>'
            f'<div class="podium-name">{html.escape(str(r3["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(r3.get("本輪目前淨積分", 0))} 分</div></div>'
            f'</div>'
        )
        st.markdown(podium_html, unsafe_allow_html=True)

    rows_html = []
    for _, tr in df_board.head(10).iterrows():
        rk = int(tr.get("目前排名", 0))
        r_cnt = int(tr.get("本輪參賽場次", 0))
        s_cnt = int(tr.get("三輪參賽場次", 0))
        row_cls = ' class="top-row"' if rk <= 3 else ""
        rows_html.append(
            f"<tr{row_cls}>"
            f"<td>{rk}</td>"
            f"<td class='games-col'>{r_cnt} / {s_cnt} 場</td>"
            f"<td>{html.escape(str(tr['_masked_name']))}</td>"
            f"<td class='pts-col'>{_fmt_num(tr.get('本輪目前淨積分', 0))}</td>"
            f"<td>{_fmt_num(tr.get('全季原始總積分', 0))}</td>"
            f"<td class='tip-col'>{html.escape(str(tr.get('衝刺狀態提示', '') or ''))}</td>"
            f"</tr>"
        )

    table_html = (
        '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
        '<th>排名</th><th>本輪/三輪場次</th><th>會員姓名</th><th>本輪淨積分</th><th>全季總積分</th><th>衝刺狀態</th>'
        '</tr></thead><tbody>' + "".join(rows_html) + '</tbody></table></div>'
    )
    st.markdown(table_html, unsafe_allow_html=True)

# ==============================================================================
# 【新增】前 10 位先抵達 50 分的玩家｜全額抵用券領取名單
# ==============================================================================
st.divider()
st.subheader("🎁 絕地求生搶先達標賞｜前 10 位抵達 50 分（各領 3 張全額抵用券）")
st.caption("依系統結算之「首次累積達 50 分營業日」先後排序，同日達標者以目前淨積分高者優先。")

if "達標50分日期" in df_board.columns:
    qualified_df = df_board[
        (df_board["達標50分日期"].notna())
        & (df_board["達標50分日期"].astype(str).str.strip() != "")
    ].copy()
    qualified_df = qualified_df.sort_values(
        by=["達標50分日期", "本輪目前淨積分", "系統歸戶編號"],
        ascending=[True, False, True],
    ).head(10)
else:
    qualified_df = df_board[df_board["本輪目前淨積分"] >= 50].sort_values(
        by=["本輪目前淨積分", "系統歸戶編號"],
        ascending=[False, True],
    ).head(10)

if qualified_df.empty:
    st.info("目前尚未有玩家累積達 50 分，敬請期待首位達標選手誕生！")
else:
    q_rows_html = []
    for idx, (_, qr) in enumerate(qualified_df.iterrows(), 1):
        reach_date = str(qr.get("達標50分日期", "") or "已達標").strip()
        q_rows_html.append(
            f"<tr class='top-row'>"
            f"<td>第 {idx} 位</td>"
            f"<td>{html.escape(str(qr['_masked_name']))}</td>"
            f"<td class='pts-col'>{_fmt_num(qr.get('本輪目前淨積分', 0))} 分</td>"
            f"<td>{html.escape(reach_date)}</td>"
            f"<td>3 張全額抵用券</td>"
            f"</tr>"
        )

    q_table_html = (
        '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
        '<th>達標順位</th><th>會員姓名</th><th>目前淨積分</th><th>達標日期</th><th>活動獎勵</th>'
        '</tr></thead><tbody>' + "".join(q_rows_html) + '</tbody></table></div>'
    )
    st.markdown(q_table_html, unsafe_allow_html=True)
    st.caption(f"目前已搶先達標：**{len(qualified_df)} / 10** 位")

# ==============================================================================
# 【新增】手機領取資格恭賀專區（最速達標 100 分前兩名 + 照片）
# ==============================================================================
winners = load_winners()

def _winner_card_html(medal: str, label: str, info: dict | None, is_first: bool) -> str:
    cls = "winner-card gold-1" if is_first else "winner-card"
    if not info:
        return (
            f'<div class="{cls}">'
            f'<div class="winner-medal">{medal} {label}</div>'
            f'<div class="winner-name">虛位以待</div>'
            f'<div class="winner-meta">本輪尚未有玩家達成 100 分</div>'
            f'</div>'
        )
    name_txt = html.escape(mask_name(info.get("name", "選手")))
    date_txt = html.escape(str(info.get("reached_100_at", "-")))
    score_txt = _fmt_num(info.get("score", 0))
    photo_uri = _img_data_uri(str(info.get("photo_path", "")))
    img_html = f'<img src="{photo_uri}" class="winner-photo" alt="{label}">' if photo_uri else ""
    return (
        f'<div class="{cls}">'
        f'{img_html}'
        f'<div class="winner-medal">{medal} {label}</div>'
        f'<div class="winner-name">{name_txt}</div>'
        f'<div class="winner-meta">達標日期：{date_txt}<br>目前淨積分：{score_txt} 分</div>'
        f'</div>'
    )

st.divider()
st.subheader("🎊 手機領取資格恭賀名單（最速達標 100 分前兩名）")
w1_info = winners[0] if len(winners) >= 1 else None
w2_info = winners[1] if len(winners) >= 2 else None
st.markdown(
    '<div class="winner-grid">'
    + _winner_card_html("🥇", "第一位領取", w1_info, True)
    + _winner_card_html("🥈", "第二位領取", w2_info, False)
    + '</div>',
    unsafe_allow_html=True,
)

st.markdown('<div class="pp-footer">♠️ ♦️ ♣️ ♥️ PRO POKER 撲洛德州撲克競技俱樂部</div>', unsafe_allow_html=True)