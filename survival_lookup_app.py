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
ROUNDS_HISTORY_PATH = Path("rounds_history.json")
SEASON_CHAMPION_PATH = Path("season_champion.json")

ROUND_PRIZE_LADDERS = {
    1: [20000, 15000, 12000, 10000, 8000, 6000, 4000, 4000],
    2: [15000, 12000, 10000, 8000, 6000, 4000, 4000],
    3: [12000, 10000, 6000, 6000, 4000, 4000],
}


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


@st.cache_data(ttl=60)
def load_rounds_history() -> dict:
    if not ROUNDS_HISTORY_PATH.exists():
        return {}
    try:
        with open(ROUNDS_HISTORY_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


@st.cache_data(ttl=60)
def load_season_champion() -> dict:
    if not SEASON_CHAMPION_PATH.exists():
        return {}
    try:
        with open(SEASON_CHAMPION_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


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
.round-banner {
    background: rgba(28, 22, 17, 0.94);
    border: 1px solid rgba(212, 175, 55, 0.38);
    border-radius: 12px;
    padding: 10px 14px;
    margin: 6px 0 14px 0;
    font-size: 0.85rem;
    color: #e7e5e4;
    line-height: 1.55;
}
.round-banner strong {
    color: #fde047;
}
div[data-testid="stRadio"] > div {
    background: rgba(24, 19, 15, 0.92);
    border: 1px solid rgba(212, 175, 55, 0.35);
    border-radius: 12px;
    padding: 6px 10px;
    gap: 8px;
}
div[data-testid="stRadio"] label p {
    color: #f5f5f4 !important;
    font-weight: 700 !important;
    font-size: 0.86rem !important;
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
.podium-prize {
    font-size: 0.76rem;
    font-weight: 700;
    color: #fbbf24;
    margin-top: 4px;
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
.pp-table td.prize-col {
    color: #fde047;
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


def _compute_fallback_prizes(df: pd.DataFrame, round_id: int = 1) -> pd.Series:
    """若舊版 CSV 尚未帶入本輪排行榜獎勵欄位，依海報規則即時補算"""
    ladder = ROUND_PRIZE_LADDERS.get(round_id, ROUND_PRIZE_LADDERS[1])
    claimed_cnt = int((pd.to_numeric(df.get("本輪已領手機", 0), errors="coerce").fillna(0) >= 1).sum())
    cash_slots = max(0, 10 - claimed_cnt)
    cash_list = [ladder[i] if i < len(ladder) else ladder[-1] for i in range(cash_slots)]
    cursor = 0
    out = []
    for _, r in df.iterrows():
        rk = int(pd.to_numeric(r.get("目前排名", 999), errors="coerce") or 999)
        clm = int(pd.to_numeric(r.get("本輪已領手機", 0), errors="coerce") or 0)
        pts = float(pd.to_numeric(r.get("本輪目前淨積分", 0), errors="coerce") or 0.0)
        gms = int(pd.to_numeric(r.get("本輪參賽場次", 0), errors="coerce") or 0)
        if clm >= 1:
            out.append("📱 頭獎手機（已領核銷）")
        elif rk <= 10 and cursor < len(cash_list):
            amt = cash_list[cursor]
            cursor += 1
            out.append(f"${amt:,}" if (pts > 0 or gms > 0) else f"預估 ${amt:,}（待參賽）")
        else:
            out.append("-")
    return pd.Series(out, index=df.index)


def _prepare_board_df(df: pd.DataFrame, round_id: int = 1) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.copy()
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

    df = df.sort_values("目前排名", ascending=True).reset_index(drop=True)
    if "本輪排行榜獎勵" not in df.columns:
        df["本輪排行榜獎勵"] = _compute_fallback_prizes(df, round_id=round_id)

    df["_hp_id"] = df.get("HyperPoker ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_pf_id"] = df.get("Pokerfans ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_ply_id"] = df.get("系統歸戶編號", pd.Series([""] * len(df))).apply(normalize_id)
    df["_raw_name"] = df.get("會員姓名", pd.Series(["選手"] * len(df))).fillna("選手").astype(str).str.strip()
    df["_norm_name"] = df["_raw_name"].apply(normalize_name_query)
    df["_masked_name"] = df["_raw_name"].apply(mask_name)
    return df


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

    rname_col = str(df["所屬輪次"].dropna().iloc[0]).strip() if "所屬輪次" in df.columns and df["所屬輪次"].notna().any() else "首輪"
    rid = 2 if rname_col == "次輪" else (3 if rname_col == "三輪" else 1)
    return _prepare_board_df(df, round_id=rid), src


def _winner_card_html(
    medal: str,
    label: str,
    info: dict | None,
    is_first: bool,
    round_name: str = "本輪",
    empty_hint: str = "",
) -> str:
    cls = "winner-card gold-1" if is_first else "winner-card"
    if not info:
        hint_txt = empty_hint or f"{round_name}尚未有玩家達成此手機名額"
        return (
            f'<div class="{cls}">'
            f'<div class="winner-medal">{medal} {label}</div>'
            f'<div class="winner-name">虛位以待</div>'
            f'<div class="winner-meta">{html.escape(hint_txt)}</div>'
            f'</div>'
        )
    is_prov = bool(info.get("provisional", False))
    name_txt = html.escape(mask_name(info.get("name", "選手")))
    if is_prov:
        name_txt = f"{name_txt}（暫居）"
    date_txt = html.escape(str(info.get("reached_100_at", "-")))
    score_txt = _fmt_num(info.get("score", 0))
    raw_val = info.get("raw_score", None)
    photo_uri = _img_data_uri(str(info.get("photo_path", "")))
    img_html = f'<img src="{photo_uri}" class="winner-photo" alt="{label}">' if photo_uri else ""
    if is_prov:
        q_num = int(info.get("quota", 3 if info.get("round_id") == 2 else 4))
        meta_html = f"破百日期：{date_txt}<br>目前累計積分：{score_txt} 分（最後一天結算鎖定前{q_num}名）"
    else:
        raw_line = f"（領機前累計 {_fmt_num(raw_val)} 分）" if raw_val is not None else ""
        meta_html = f"核銷／達標日期：{date_txt}<br>目前淨積分：{score_txt} 分{raw_line}"
    return (
        f'<div class="{cls}">'
        f'{img_html}'
        f'<div class="winner-medal">{medal} {label}</div>'
        f'<div class="winner-name">{name_txt}</div>'
        f'<div class="winner-meta">{meta_html}</div>'
        f'</div>'
    )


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
    if st.button("🔄 刷新", width="stretch"):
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

history_doc = load_rounds_history()
df_fallback, src_info = load_board()

if not history_doc and df_fallback.empty:
    st.warning(f"目前尚未讀取到榜單資料（{src_info}）。請先執行「STEP1」與「STEP2」批次檔同步榜單。")
    st.stop()

# 整理三輪與季末總積分王檢視選項（預設自動停在目前進行中輪次）
ROUND_LABELS = [
    "🔥 首輪（12/10~01/18）",
    "⚔️ 次輪（01/19~02/27）",
    "👑 三輪（02/28~04/08）",
    "🌟 季末總積分王",
]
active_rid = int(history_doc.get("active_round_id", 1)) if history_doc else 1
default_tab_idx = max(0, min(2, active_rid - 1))

updated_str = ""
if history_doc and history_doc.get("updated_at"):
    updated_str = str(history_doc["updated_at"]).strip()
elif not df_fallback.empty and "榜單更新時間" in df_fallback.columns and df_fallback["榜單更新時間"].notna().any():
    updated_str = str(df_fallback["榜單更新時間"].dropna().iloc[0]).strip()

if updated_str:
    total_players_cnt = len(history_doc.get("season_leaderboard", [])) if history_doc else len(df_fallback)
    st.caption(f"🕒 榜單資訊：{updated_str} ｜ 累計建檔選手：{total_players_cnt} 人")

selected_view = st.radio(
    "選擇檢視輪次",
    options=ROUND_LABELS,
    index=default_tab_idx,
    horizontal=True,
    label_visibility="collapsed",
)

# ==============================================================================
# 檢視模式 A：🌟 季末總積分王（跨三輪原始總生存點數）
# ==============================================================================
if selected_view == ROUND_LABELS[3]:
    st.markdown(
        '<div class="round-banner">'
        '<strong>🌟 季末總冠軍專屬手機 1 支</strong>（全季手機總配置：首輪 2 支 ＋ 次輪 3 支 ＋ 三輪 4 支 ＋ 總冠軍 1 支，各輪未送出名額不跨輪順延）<br>'
        '依三輪累計【原始總生存點數】最高者獲得（領機扣 100 分與跨輪 10% 保留分均不扣減亦不重複計入原始總分；同分依序比較 21500 → 11000 → 6600 → 3400 → 1200 高階參賽場次）。'
        '</div>',
        unsafe_allow_html=True,
    )

    if history_doc and history_doc.get("season_leaderboard"):
        df_season = pd.DataFrame(history_doc["season_leaderboard"])
    else:
        df_season = df_fallback.sort_values("全季原始總積分", ascending=False).reset_index(drop=True).copy()
        df_season["目前排名"] = df_season.index + 1
        df_season["季末獎勵"] = ["📱 季末總積分王加碼手機 1 支" if i == 0 else "-" for i in range(len(df_season))]

    df_season["_hp_id"] = df_season.get("HyperPoker ID", pd.Series([""] * len(df_season))).apply(normalize_id)
    df_season["_pf_id"] = df_season.get("Pokerfans ID", pd.Series([""] * len(df_season))).apply(normalize_id)
    df_season["_ply_id"] = df_season.get("系統歸戶編號", pd.Series([""] * len(df_season))).apply(normalize_id)
    df_season["_raw_name"] = df_season.get("會員姓名", pd.Series(["選手"] * len(df_season))).fillna("選手").astype(str).str.strip()
    df_season["_norm_name"] = df_season["_raw_name"].apply(normalize_name_query)
    df_season["_masked_name"] = df_season["_raw_name"].apply(mask_name)

    with st.form("query_form_season", clear_on_submit=False):
        raw_q_s = st.text_input("請輸入您的會員編號或姓名", placeholder="例如：439791、PLY008 或 王陽明")
        sub_s = st.form_submit_button("🔍 查詢我的全季總積分", type="primary", width="stretch")

    q_text_s = str(raw_q_s or "").strip()
    if sub_s or q_text_s:
        if not q_text_s:
            st.error("請先輸入會員編號或姓名再查詢！")
        else:
            q_id_s = normalize_id(q_text_s)
            q_name_s = normalize_name_query(q_text_s)
            id_m = (df_season["_hp_id"] == q_id_s) | (df_season["_pf_id"] == q_id_s) | (df_season["_ply_id"] == q_id_s) if q_id_s else pd.Series([False] * len(df_season))
            if not id_m.any() and q_id_s.isdigit():
                id_m = df_season["_hp_id"].str.endswith(q_id_s) | df_season["_pf_id"].str.endswith(q_id_s)
            nm_m = (df_season["_norm_name"] == q_name_s) if (q_name_s and (df_season["_norm_name"] == q_name_s).any()) else (df_season["_norm_name"].str.contains(re.escape(q_name_s), na=False) if q_name_s else pd.Series([False] * len(df_season)))
            matched_s = df_season[id_m] if id_m.any() else df_season[nm_m]
            if matched_s.empty:
                st.warning(f"查無「{q_text_s}」的全季積分紀錄。")
            else:
                for _, rs in matched_s.iterrows():
                    s_pts = float(rs.get("全季原始總積分", 0))
                    s_rk = int(rs.get("目前排名", 0))
                    s_gms = int(rs.get("三輪參賽場次", 0))
                    st.success(f"選手：**{rs['_raw_name']}**（顯示名：`{rs['_masked_name']}` ｜ 三輪累計參賽 **{s_gms}** 場）")
                    c1, c2 = st.columns(2)
                    c1.metric("🌟 全季原始總積分", f"{_fmt_num(s_pts)} 分")
                    c2.metric("👑 全季總積分排名", f"第 {s_rk} 名", f"共 {len(df_season)} 人")

    top3_s = df_season.head(3)
    if len(top3_s) >= 3:
        s1, s2, s3 = top3_s.iloc[0], top3_s.iloc[1], top3_s.iloc[2]
        st.markdown(
            f'<div class="podium-wrap">'
            f'<div class="podium-card"><div class="podium-rank">♦️ 全季 No. 2</div>'
            f'<div class="podium-name">{html.escape(str(s2["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(s2.get("全季原始總積分", 0))} 分</div></div>'
            f'<div class="podium-card rank-1"><div class="podium-rank">👑 總積分王 No. 1</div>'
            f'<div class="podium-name">{html.escape(str(s1["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(s1.get("全季原始總積分", 0))} 分</div>'
            f'<div class="podium-prize">📱 加碼手機 1 支</div></div>'
            f'<div class="podium-card"><div class="podium-rank">♣️ 全季 No. 3</div>'
            f'<div class="podium-name">{html.escape(str(s3["_masked_name"]))}</div>'
            f'<div class="podium-pts">{_fmt_num(s3.get("全季原始總積分", 0))} 分</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    s_rows_html = []
    for _, sr in df_season.head(15).iterrows():
        rk = int(sr.get("目前排名", 0))
        s_cnt = int(sr.get("三輪參賽場次", 0))
        hi_str = f"{int(sr.get('tier_21500', 0))}/{int(sr.get('tier_11000', 0))}/{int(sr.get('tier_6600', 0))}/{int(sr.get('tier_3400', 0))}" if "tier_3400" in sr else "-"
        rw_txt = str(sr.get("季末獎勵", "-") or "-")
        row_cls = ' class="top-row"' if rk <= 3 else ""
        s_rows_html.append(
            f"<tr{row_cls}>"
            f"<td>{rk}</td>"
            f"<td class='games-col'>{s_cnt} 場</td>"
            f"<td>{html.escape(str(sr['_masked_name']))}</td>"
            f"<td class='pts-col'>{_fmt_num(sr.get('全季原始總積分', 0))}</td>"
            f"<td>{html.escape(hi_str)}</td>"
            f"<td class='prize-col'>{html.escape(rw_txt)}</td>"
            f"</tr>"
        )
    st.markdown(
        '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
        '<th>全季排名</th><th>三輪累計場次</th><th>會員姓名</th><th>全季原始總積分</th><th>級別場次(215/110/66/34)</th><th>季末加碼獎勵</th>'
        '</tr></thead><tbody>' + "".join(s_rows_html) + '</tbody></table></div>',
        unsafe_allow_html=True,
    )

    champ_info = (history_doc.get("season_champion") if history_doc else None) or load_season_champion()
    st.divider()
    st.subheader("👑 季末總冠軍專屬手機得主（全季原始總積分第 1 名｜名額 1 支）")
    if champ_info and float(champ_info.get("season_raw_score", 0)) > 0:
        is_s_end = bool(champ_info.get("is_season_end", False))
        c_name = mask_name(champ_info.get("player_name", "選手"))
        c_pts = _fmt_num(champ_info.get("season_raw_score", 0))
        c_photo = _img_data_uri(str(champ_info.get("photo_path", "assets/winners/season_champion.jpg")))
        c_img_html = f'<img src="{c_photo}" class="winner-photo" alt="季末總冠軍">' if c_photo else ""
        c_status_lbl = "🏆 季末總冠軍得主（已結算定案）" if is_s_end else "🔥 目前暫居全季總積分領先（2027-04-08 三輪結束結算鎖定）"
        st.markdown(
            f'<div class="winner-card gold-1">'
            f'{c_img_html}'
            f'<div class="winner-medal">{c_status_lbl}</div>'
            f'<div class="winner-name">{html.escape(c_name)}</div>'
            f'<div class="winner-meta">全季原始總積分：{c_pts} 分｜專屬獎勵：📱 總冠軍手機 1 支</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
    else:
        st.info("全季賽事統計中，將於三輪結束（2027-04-08）結算總冠軍手機得主。")

# ==============================================================================
# 檢視模式 B：首輪 ／ 次輪 ／ 三輪 個別輪次排行榜、動態遞補獎金、前10名50分、手機賀卡
# ==============================================================================
else:
    sel_rid = ROUND_LABELS.index(selected_view) + 1
    r_info = None
    if history_doc and history_doc.get("rounds"):
        r_info = next((x for x in history_doc["rounds"] if int(x.get("round_id", 0)) == sel_rid), None)

    r_name = r_info["name"] if r_info else ("首輪" if sel_rid == 1 else ("次輪" if sel_rid == 2 else "三輪"))
    r_start = r_info["start_date"] if r_info else ("2026-12-10" if sel_rid == 1 else ("2027-01-19" if sel_rid == 2 else "2027-02-28"))
    r_end = r_info["end_date"] if r_info else ("2027-01-18" if sel_rid == 1 else ("2027-02-27" if sel_rid == 2 else "2027-04-08"))
    r_mult = float(r_info["multiplier"]) if r_info else (1.33 if sel_rid in (1, 3) else 1.00)
    strict_gt = bool(r_info.get("strict_gt_start", sel_rid in (2, 3))) if r_info else (sel_rid in (2, 3))
    award_mode = str(r_info.get("award_mode", "first_to_100" if sel_rid == 1 else "top_n_gt_100_end")) if r_info else ("first_to_100" if sel_rid == 1 else "top_n_gt_100_end")
    base_q = int(r_info["base_phone_quota"]) if r_info else (2 if sel_rid == 1 else (3 if sel_rid == 2 else 4))
    eff_q = int(r_info.get("effective_phone_quota", base_q)) if r_info else base_q
    claimed_q = int(r_info.get("phones_claimed_count", 0)) if r_info else 0
    r_status = r_info.get("status", "active" if sel_rid == 1 else "upcoming") if r_info else ("active" if sel_rid == 1 else "upcoming")

    status_badge = "🔥 進行中" if r_status == "active" else ("✅ 已結算封存" if r_status == "completed" else "⏳ 尚未開賽")
    if strict_gt and abs(r_mult - 1.00) < 1e-6:
        thr_txt = "高於起始碼（> 1.00 倍）"
    elif strict_gt:
        thr_txt = f"高於起始碼 {r_mult:.2f} 倍（> {r_mult:.2f} 倍）"
    else:
        thr_txt = f"起始碼 {r_mult:.2f} 倍"
    phone_rule_txt = "先達 100 分先領" if award_mode == "first_to_100" else f"須超過 100 分且最後一天取最高前 {eff_q} 名"

    st.markdown(
        f'<div class="round-banner">'
        f'<strong>{html.escape(r_name)}｜{status_badge}</strong>　'
        f'活動期間：{r_start} ～ {r_end} ｜ 過關門檻：<strong>{html.escape(thr_txt)}</strong> ｜ '
        f'手機名額：<strong>{eff_q} 支</strong>（{html.escape(phone_rule_txt)}，未滿額由本輪獎金遞補），已核銷 <strong>{claimed_q} 支</strong>'
        f'</div>',
        unsafe_allow_html=True,
    )

    df_board = pd.DataFrame()
    if r_status == "upcoming":
        st.info(
            f"📅 **{r_name}** 將於 **{r_start}** 正式開賽！單場結束計分牌 **{thr_txt}** 即可得分；手機名額固定 **{eff_q} 支**（**{phone_rule_txt}**，同分依當輪高階場次比序）。上一輪扣完 100 分後淨積分**超過 50 分**玩家將自動帶入 **10% 保留分**，並重新計算本輪前 10 位達標 50 分抵用券名單。"
        )
        ladder = ROUND_PRIZE_LADDERS.get(sel_rid, ROUND_PRIZE_LADDERS[1])
        start_rk = base_q + 1
        prev_rows = []
        for idx_p in range(1, 11):
            if idx_p <= base_q:
                p_txt = (
                    f"📱 先達 100 分領手機（上限 {base_q} 支，未領滿由當輪獎金遞補）"
                    if award_mode == "first_to_100"
                    else f"📱 超過 100 分且最後一天排名前 {base_q} 名領手機（未達標空缺由當輪獎金遞補）"
                )
            else:
                l_idx = idx_p - base_q - 1
                amt = ladder[l_idx] if l_idx < len(ladder) else ladder[-1]
                p_txt = f"${amt:,}（50%現金 + 50%錦標賽基金）"
            prev_rows.append(f"<tr class='top-row'><td>第 {idx_p} 名</td><td class='prize-col'>{html.escape(p_txt)}</td></tr>")
        st.subheader(f"💰 {r_name} LEADERBOARD 獎勵結構預覽（第 {start_rk}~10 名獎金｜手機未送出不跨輪順延，直接於本輪遞補保底 $4,000）")
        st.markdown(
            '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
            '<th>排行榜名次</th><th>對應獎項（本輪手機未送完不順延下輪，扣除手機得主後依序自首筆獎金遞補發放）</th>'
            '</tr></thead><tbody>' + "".join(prev_rows) + '</tbody></table></div>',
            unsafe_allow_html=True,
        )
    else:
        if r_info and r_info.get("leaderboard"):
            df_board = _prepare_board_df(pd.DataFrame(r_info["leaderboard"]), round_id=sel_rid)
        else:
            df_board = df_fallback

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
                        carry_pts = float(r.get("上輪10%保留分", 0))
                        earned_pts = float(r.get("本輪實得積分", 0))
                        ded_pts = float(r.get("本輪核銷扣分", 0))
                        net_pts = float(r.get("本輪目前淨積分", 0))
                        season_pts = float(r.get("全季原始總積分", 0))
                        rank_val = int(r.get("目前排名", 0))
                        phone_cnt = int(r.get("本輪已領手機", 0))
                        round_games = int(r.get("本輪參賽場次", 0))
                        season_games = int(r.get("三輪參賽場次", 0))
                        status_tip = str(r.get("衝刺狀態提示", "") or "").strip()
                        prize_est = str(r.get("本輪排行榜獎勵", "-") or "-").strip()
                        raw_name_display = r.get("_raw_name", "選手")
                        masked_name_display = r.get("_masked_name", "選手")

                        st.success(
                            f"選手：**{raw_name_display}**（顯示名：`{masked_name_display}` ｜ "
                            f"{r_name}參賽 **{round_games}** 場｜三輪累計 **{season_games}** 場）"
                        )
                        c1, c2, c3 = st.columns(3)
                        c1.metric(f"🔥 {r_name}目前淨積分", f"{_fmt_num(net_pts)} 分")
                        c2.metric(f"🏆 {r_name}目前排名", f"第 {rank_val} 名", f"共 {len(df_board)} 人")
                        c3.metric("🌟 全季原始總積分", f"{_fmt_num(season_pts)} 分")

                        detail_parts = []
                        if carry_pts > 0 or ded_pts > 0:
                            detail_parts.append(f"計分明細：上輪保留 {_fmt_num(carry_pts)} 分 ＋ 本輪實得 {_fmt_num(earned_pts)} 分 － 核銷扣分 {_fmt_num(ded_pts)} 分")
                        if prize_est and prize_est != "-":
                            detail_parts.append(f"💰 目前 LEADERBOARD 獎勵：**{prize_est}**" + ("（50%現金 + 50%錦標賽基金）" if prize_est.startswith("$") else ""))
                        if status_tip:
                            detail_parts.append(f"📌 衝刺狀態：**{status_tip}**（本輪已領手機：{phone_cnt} 台）")
                        if detail_parts:
                            st.info(" ｜ ".join(detail_parts))

        with st.expander(f"🏆 查看{r_name}前 10 名 LEADERBOARD 獎勵排行榜（點擊收合）", expanded=True):
            top3_rows = df_board.head(3)
            if len(top3_rows) >= 3:
                r1 = top3_rows.iloc[0]
                r2 = top3_rows.iloc[1]
                r3 = top3_rows.iloc[2]
                podium_html = (
                    f'<div class="podium-wrap">'
                    f'<div class="podium-card"><div class="podium-rank">♦️ No. 2</div>'
                    f'<div class="podium-name">{html.escape(str(r2["_masked_name"]))}</div>'
                    f'<div class="podium-pts">{_fmt_num(r2.get("本輪目前淨積分", 0))} 分</div>'
                    f'<div class="podium-prize">{html.escape(str(r2.get("本輪排行榜獎勵", "-")))}</div></div>'
                    f'<div class="podium-card rank-1"><div class="podium-rank">♠️ No. 1</div>'
                    f'<div class="podium-name">{html.escape(str(r1["_masked_name"]))}</div>'
                    f'<div class="podium-pts">{_fmt_num(r1.get("本輪目前淨積分", 0))} 分</div>'
                    f'<div class="podium-prize">{html.escape(str(r1.get("本輪排行榜獎勵", "-")))}</div></div>'
                    f'<div class="podium-card"><div class="podium-rank">♣️ No. 3</div>'
                    f'<div class="podium-name">{html.escape(str(r3["_masked_name"]))}</div>'
                    f'<div class="podium-pts">{_fmt_num(r3.get("本輪目前淨積分", 0))} 分</div>'
                    f'<div class="podium-prize">{html.escape(str(r3.get("本輪排行榜獎勵", "-")))}</div></div>'
                    f'</div>'
                )
                st.markdown(podium_html, unsafe_allow_html=True)

            rows_html = []
            for _, tr in df_board.head(10).iterrows():
                rk = int(tr.get("目前排名", 0))
                r_cnt = int(tr.get("本輪參賽場次", 0))
                s_cnt = int(tr.get("三輪參賽場次", 0))
                prz_txt = str(tr.get("本輪排行榜獎勵", "-") or "-")
                row_cls = ' class="top-row"' if rk <= 3 else ""
                rows_html.append(
                    f"<tr{row_cls}>"
                    f"<td>{rk}</td>"
                    f"<td class='games-col'>{r_cnt} / {s_cnt} 場</td>"
                    f"<td>{html.escape(str(tr['_masked_name']))}</td>"
                    f"<td class='pts-col'>{_fmt_num(tr.get('本輪目前淨積分', 0))}</td>"
                    f"<td>{_fmt_num(tr.get('全季原始總積分', 0))}</td>"
                    f"<td class='prize-col'>{html.escape(prz_txt)}</td>"
                    f"<td class='tip-col'>{html.escape(str(tr.get('衝刺狀態提示', '') or ''))}</td>"
                    f"</tr>"
                )

            table_html = (
                '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
                '<th>排名</th><th>本輪/三輪場次</th><th>會員姓名</th><th>本輪淨積分</th><th>全季總積分</th><th>排行榜獎勵</th><th>衝刺狀態</th>'
                '</tr></thead><tbody>' + "".join(rows_html) + '</tbody></table></div>'
            )
            st.markdown(table_html, unsafe_allow_html=True)
            st.caption("💡 排行榜獎金皆為 **50%現金 + 50%錦標賽基金**；若本輪手機未送出，**手機名額不順延至下一輪**，直接於本輪扣除手機得主後依名次自最高獎金遞補發放（尾端保底 $4,000）。")

    # ==============================================================================
    # 每輪獨立計算：前 10 位先抵達 50 分的玩家｜全額抵用券領取名單（含未開賽輪次預覽）
    # ==============================================================================
    st.divider()
    st.subheader(f"🎁 {r_name}搶先達標賞｜前 10 位抵達 50 分（各領 3 張全額抵用券）")
    st.caption("每輪獨立重新計算！依系統結算之「該輪首次累積達 50 分營業日」先後排序，同日達標者以達標當日積分高者優先。")

    if r_status == "upcoming":
        st.info(f"⏳ **{r_name}** 將於 **{r_start}** 開賽並從 0 重新起算！開賽後前 10 位累積達 50 分之選手將即時顯示於此。")
        st.caption(f"{r_name}目前已搶先達標：**0 / 10** 位")
    else:
        q50_records = r_info.get("qualified_50", []) if r_info else []
        if q50_records:
            q_rows_html = []
            for q_item in q50_records[:10]:
                q_ord = int(q_item.get("order", 1))
                q_mask = mask_name(q_item.get("name", "選手"))
                q_raw = q_item.get("round_raw_score", q_item.get("net_score", 0))
                q_date = str(q_item.get("reached_50_at", "已達標") or "已達標").strip()
                q_rows_html.append(
                    f"<tr class='top-row'>"
                    f"<td>第 {q_ord} 位</td>"
                    f"<td>{html.escape(q_mask)}</td>"
                    f"<td class='pts-col'>{_fmt_num(q_raw)} 分</td>"
                    f"<td>{html.escape(q_date)}</td>"
                    f"<td>3 張全額抵用券</td>"
                    f"</tr>"
                )
            q_cnt = len(q50_records[:10])
        elif not df_board.empty:
            if "達標50分日期" in df_board.columns:
                qualified_df = df_board[
                    (df_board["達標50分日期"].notna())
                    & (df_board["達標50分日期"].astype(str).str.strip() != "")
                ].copy()
                qualified_df = qualified_df.sort_values(
                    by=["達標50分日期", "本輪實得積分", "系統歸戶編號"],
                    ascending=[True, False, True],
                ).head(10)
            else:
                qualified_df = df_board[df_board["本輪目前淨積分"] >= 50].sort_values(
                    by=["本輪目前淨積分", "系統歸戶編號"],
                    ascending=[False, True],
                ).head(10)

            q_rows_html = []
            for idx, (_, qr) in enumerate(qualified_df.iterrows(), 1):
                reach_date = str(qr.get("達標50分日期", "") or "已達標").strip()
                round_cum = float(qr.get("上輪10%保留分", 0)) + float(qr.get("本輪實得積分", 0))
                disp_pts = round_cum if round_cum >= 50 else float(qr.get("本輪目前淨積分", 0))
                q_rows_html.append(
                    f"<tr class='top-row'>"
                    f"<td>第 {idx} 位</td>"
                    f"<td>{html.escape(str(qr['_masked_name']))}</td>"
                    f"<td class='pts-col'>{_fmt_num(disp_pts)} 分</td>"
                    f"<td>{html.escape(reach_date)}</td>"
                    f"<td>3 張全額抵用券</td>"
                    f"</tr>"
                )
            q_cnt = len(q_rows_html)
        else:
            q_rows_html = []
            q_cnt = 0

        if q_cnt == 0:
            st.info(f"{r_name}目前尚未有玩家累積達 50 分，敬請期待首位達標選手誕生！")
            st.caption(f"{r_name}目前已搶先達標：**0 / 10** 位")
        else:
            q_table_html = (
                '<div class="pp-table-wrap"><table class="pp-table"><thead><tr>'
                '<th>達標順位</th><th>會員姓名</th><th>本輪累計積分</th><th>達標日期</th><th>活動獎勵</th>'
                '</tr></thead><tbody>' + "".join(q_rows_html) + '</tbody></table></div>'
            )
            st.markdown(q_table_html, unsafe_allow_html=True)
            st.caption(f"{r_name}目前已搶先達標：**{q_cnt} / 10** 位")

    # ==============================================================================
    # 手機領取資格恭賀專區（首輪2支／次輪3支／三輪4支：含未開賽輪次虛位以待賀卡預覽）
    # ==============================================================================
    round_winners = r_info.get("winners", []) if r_info else (load_winners() if sel_rid == 1 else [])
    prov_winners = r_info.get("provisional_winners", []) if r_info else []
    display_winners = round_winners if round_winners else prov_winners

    st.divider()
    if award_mode == "first_to_100":
        st.subheader(f"🎊 {r_name}手機領取資格恭賀名單（最速達標 100 分｜名額 {eff_q} 支，未送出不順延下輪）")
    else:
        st.subheader(f"🎊 {r_name}手機得主名單（超過 100 分且最後一天最高前 {eff_q} 名｜名額 {eff_q} 支，未送出不順延下輪）")

    medals = ["🥇", "🥈", "🥉", "🏅", "🎖️", "🏆", "💎", "👑", "🌟"]
    cn_nums = ["一", "二", "三", "四", "五", "六", "七", "八", "九"]
    cards_html = []
    for slot_i in range(eff_q):
        m_icon = medals[slot_i] if slot_i < len(medals) else "🏅"
        if award_mode == "first_to_100":
            n_lbl = f"第{cn_nums[slot_i]}位領取" if slot_i < len(cn_nums) else f"第{slot_i + 1}位領取"
            empty_msg = (
                f"將於 {r_start} 開賽｜最速達標 100 分前 {eff_q} 名領取（未送出不順延下輪）"
                if r_status == "upcoming"
                else f"{r_name}尚未有玩家核銷此名額（未送出將由本輪獎金遞補，不順延下輪）"
            )
        else:
            n_lbl = f"手機席次 No.{slot_i + 1}"
            if r_status == "upcoming":
                empty_msg = f"將於 {r_start} 開賽｜須超過 100 分並於最後一天排名前 {eff_q} 名（未送出不順延下輪）"
            elif r_status == "completed":
                empty_msg = f"{r_name}結算未滿額（已由本輪排行榜獎金遞補，不順延下輪）"
            else:
                empty_msg = f"須超過 100 分並於最後一天排名前 {eff_q} 名（未送出不順延下輪）"
        w_item = display_winners[slot_i] if slot_i < len(display_winners) else None
        cards_html.append(
            _winner_card_html(m_icon, n_lbl, w_item, slot_i == 0, round_name=r_name, empty_hint=empty_msg)
        )

    st.markdown('<div class="winner-grid">' + "".join(cards_html) + '</div>', unsafe_allow_html=True)

st.markdown('<div class="pp-footer">♠️ ♦️ ♣️ ♥️ PRO POKER 撲洛德州撲克競技俱樂部</div>', unsafe_allow_html=True)
