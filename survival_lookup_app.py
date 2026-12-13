import os
import re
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

PP_LOGO_SVG = """
<svg width="44" height="44" viewBox="0 0 100 100" fill="none" xmlns="http://www.w3.org/2000/svg" aria-label="PRO POKER Logo">
  <path d="M50 8L85 45C92 52.5 92 64.5 84 71.5C77.5 77 68.5 76.5 62.5 70.5L56 64V52C56 46.5 51.5 42 46 42H41V32H50C55.5 32 60 27.5 60 22V18.5L50 8Z" fill="#F5F5F4"/>
  <path d="M50 8L15 45C8 52.5 8 64.5 16 71.5C22.5 77 31.5 76.5 37.5 70.5L54 54C57.5 50.5 57.5 44.5 54 41L43 30L33 40L41 48L26 63C23.5 65.5 19.5 65.5 17 63C14.5 60.5 14.5 56.5 17 54L50 19L50 8Z" fill="#EAB308"/>
  <path d="M50 74L34 92H66L50 74Z" fill="#F5F5F4"/>
</svg>
"""

SUIT_STRIP_HTML = """
<div class="suit-strip" aria-hidden="true">
  <span class="suit-item" title="黑桃">
    <svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 2L20 11C22 13.2 22 16.5 19.8 18.2C18 19.6 15.5 19.4 13.8 17.8L12 16L10.2 17.8C8.5 19.4 6 19.6 4.2 18.2C2 16.5 2 13.2 4 11L12 2Z" fill="currentColor"/><path d="M12 18.5L8.5 22H15.5L12 18.5Z" fill="currentColor"/></svg>
    <span>黑桃</span>
  </span>
  <span class="suit-item" title="菱形">
    <svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 2.5L20.5 11L12 18.5L3.5 11L12 2.5Z" fill="currentColor"/><path d="M12 19L9 22H15L12 19Z" fill="currentColor"/></svg>
    <span>菱形</span>
  </span>
  <span class="suit-item" title="梅花">
    <svg viewBox="0 0 24 24" class="suit-icon"><circle cx="12" cy="7.5" r="4" fill="currentColor"/><circle cx="7.5" cy="13.5" r="4" fill="currentColor"/><circle cx="16.5" cy="13.5" r="4" fill="currentColor"/><path d="M12 17.5L8.8 22H15.2L12 17.5Z" fill="currentColor"/></svg>
    <span>梅花</span>
  </span>
  <span class="suit-item" title="愛心">
    <svg viewBox="0 0 24 24" class="suit-icon"><path d="M12 18.2C12 18.2 3.5 12.8 3.5 7.5C3.5 4.8 5.6 3 8.1 3C9.8 3 11.2 3.9 12 5.2C12.8 3.9 14.2 3 15.9 3C18.4 3 20.5 4.8 20.5 7.5C20.5 12.8 12 18.2 12 18.2Z" fill="currentColor"/><path d="M12 18.8L9.2 22H14.8L12 18.8Z" fill="currentColor"/></svg>
    <span>愛心</span>
  </span>
</div>
"""

st.markdown(
    """
    <style>
        .stApp {
            background:
                radial-gradient(circle at 50% 0%, rgba(212, 175, 55, 0.14) 0%, rgba(26, 20, 16, 0.96) 38%, #0e0c0a 100%);
            color: #f5f5f4;
        }
        .brand-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
            background: rgba(24, 19, 15, 0.92);
            border: 1px solid rgba(212, 175, 55, 0.35);
            border-radius: 14px;
            padding: 12px 16px;
            margin-bottom: 14px;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.45);
        }
        .brand-left {
            display: flex;
            align-items: center;
            gap: 12px;
        }
        .brand-en {
            font-size: 1rem;
            font-weight: 800;
            letter-spacing: 0.08em;
            color: #f8fafc;
            line-height: 1.15;
        }
        .brand-zh {
            font-size: 0.78rem;
            color: #d6cbb8;
            letter-spacing: 0.04em;
            margin-top: 2px;
        }
        .brand-tag {
            background: rgba(234, 179, 8, 0.14);
            color: #facc15;
            border: 1px solid rgba(234, 179, 8, 0.45);
            border-radius: 999px;
            padding: 4px 10px;
            font-size: 0.75rem;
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
            right: -12px;
            bottom: -18px;
            font-size: 6.5rem;
            color: rgba(212, 175, 55, 0.06);
            pointer-events: none;
            user-select: none;
            line-height: 1;
        }
        .hero-title {
            font-size: 1.6rem;
            font-weight: 800;
            color: #ffffff;
            margin: 0 0 6px 0;
            letter-spacing: 0.02em;
        }
        .hero-sub {
            color: #d6d3d1;
            font-size: 0.9rem;
            margin: 0 0 12px 0;
            line-height: 1.55;
        }
        .suit-strip {
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
            padding-top: 10px;
            border-top: 1px solid rgba(212, 175, 55, 0.2);
        }
        .suit-item {
            display: inline-flex;
            align-items: center;
            gap: 5px;
            font-size: 0.76rem;
            color: #e7e5e4;
            background: rgba(255, 255, 255, 0.04);
            border: 1px solid rgba(212, 175, 55, 0.22);
            border-radius: 8px;
            padding: 3px 9px;
        }
        .suit-icon {
            width: 14px;
            height: 14px;
            color: #facc15;
        }
        .podium-wrap {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 10px;
            margin: 12px 0 16px 0;
        }
        .podium-card {
            background: rgba(26, 21, 17, 0.94);
            border: 1px solid rgba(212, 175, 55, 0.3);
            border-radius: 12px;
            padding: 12px 10px;
            text-align: center;
        }
        .podium-card.rank-1 {
            border-color: #facc15;
            box-shadow: 0 0 18px rgba(250, 204, 21, 0.18);
            background: linear-gradient(180deg, rgba(61, 47, 16, 0.45), rgba(24, 19, 15, 0.96));
        }
        .podium-rank {
            font-size: 0.78rem;
            font-weight: 700;
            color: #facc15;
            margin-bottom: 4px;
        }
        .podium-name {
            font-size: 0.95rem;
            font-weight: 700;
            color: #fafaf9;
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
        div[data-testid="stMetric"] {
            background: rgba(26, 21, 17, 0.9);
            border: 1px solid rgba(212, 175, 55, 0.28);
            border-radius: 12px;
            padding: 12px 14px;
        }
        div[data-testid="stMetricLabel"] {
            color: #a8a29e !important;
        }
        div[data-testid="stMetricValue"] {
            color: #facc15 !important;
        }
        .pp-footer {
            text-align: center;
            color: #a8a29e;
            font-size: 0.78rem;
            margin-top: 24px;
            padding-top: 12px;
            border-top: 1px solid rgba(212, 175, 55, 0.18);
        }
    </style>
    """,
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

    for col in ("目前排名", "上輪10%保留分", "本輪實得積分", "本輪核銷扣分", "本輪目前淨積分", "全季原始總積分", "本輪已領手機"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["_hp_id"] = df.get("HyperPoker ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_pf_id"] = df.get("Pokerfans ID", pd.Series([""] * len(df))).apply(normalize_id)
    df["_ply_id"] = df.get("系統歸戶編號", pd.Series([""] * len(df))).apply(normalize_id)
    df["_masked_name"] = df.get("會員姓名", pd.Series(["選手"] * len(df))).apply(mask_name)
    return df, src


st.markdown(
    f"""
    <div class="brand-header">
        <div class="brand-left">
            {PP_LOGO_SVG}
            <div>
                <div class="brand-en">PRO POKER</div>
                <div class="brand-zh">撲洛德州撲克競技俱樂部</div>
            </div>
        </div>
        <div class="brand-tag">♠️ 限時錦標賽專屬活動</div>
    </div>
    <div class="hero-card">
        <div class="hero-watermark">♠</div>
        <h1 class="hero-title">絕地求生手機爭奪戰｜積分即時查詢</h1>
        <p class="hero-sub">
            本輪淨積分＝上輪10%保留分＋本輪實得積分－本輪核銷扣分<br>
            輸入您的 HyperPoker ID、Pokerfans ID 或系統歸戶編號即可查詢目前排名與衝刺進度。
        </p>
        {SUIT_STRIP_HTML}
    </div>
    """,
    unsafe_allow_html=True,
)

df_board, src_info = load_board()
if df_board.empty:
    st.warning(f"目前尚未讀取到榜單資料（{src_info}）。請先執行「一鍵讀取上傳公告榜.bat」或「自動執行.bat」。")
    st.stop()

if "榜單更新時間" in df_board.columns and df_board["榜單更新時間"].notna().any():
    latest_str = str(df_board["榜單更新時間"].dropna().iloc[0]).strip()
    st.caption(f"🕒 榜單資訊：{latest_str} ｜ 上榜選手：{len(df_board)} 人")

with st.form("query_form", clear_on_submit=False):
    raw_q = st.text_input("請輸入您的會員編號", placeholder="例如：439791 或 PLY008")
    submitted = st.form_submit_button("🔍 查詢我的積分", type="primary", width="stretch")

q_id = normalize_id(raw_q)
if submitted or q_id:
    if not q_id:
        st.error("請先輸入會員編號再查詢！")
    else:
        mask = (
            (df_board["_hp_id"] == q_id)
            | (df_board["_pf_id"] == q_id)
            | (df_board["_ply_id"] == q_id)
        )
        matched = df_board[mask]
        if matched.empty and q_id.isdigit():
            matched = df_board[df_board["_hp_id"].str.endswith(q_id) | df_board["_pf_id"].str.endswith(q_id)]

        if matched.empty:
            st.warning(f"查無編號「{q_id}」的積分紀錄，請確認編號是否正確或於賽後結算完畢再查詢。")
        else:
            r = matched.iloc[0]
            net_pts = float(r.get("本輪目前淨積分", 0))
            season_pts = float(r.get("全季原始總積分", 0))
            rank_val = int(r.get("目前排名", 0))
            phone_cnt = int(r.get("本輪已領手機", 0))
            status_tip = str(r.get("衝刺狀態提示", "") or "").strip()

            st.success(f"選手：**{r['_masked_name']}**（歸戶編號：`{r.get('系統歸戶編號', '-')}`）")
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
        st.markdown(
            f"""
            <div class="podium-wrap">
                <div class="podium-card">
                    <div class="podium-rank">♦️ No. 2</div>
                    <div class="podium-name">{r2['_masked_name']}</div>
                    <div class="podium-pts">{_fmt_num(r2.get('本輪目前淨積分', 0))} 分</div>
                </div>
                <div class="podium-card rank-1">
                    <div class="podium-rank">♠️ No. 1</div>
                    <div class="podium-name">{r1['_masked_name']}</div>
                    <div class="podium-pts">{_fmt_num(r1.get('本輪目前淨積分', 0))} 分</div>
                </div>
                <div class="podium-card">
                    <div class="podium-rank">♣️ No. 3</div>
                    <div class="podium-name">{r3['_masked_name']}</div>
                    <div class="podium-pts">{_fmt_num(r3.get('本輪目前淨積分', 0))} 分</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    show_cols = [c for c in ["目前排名", "系統歸戶編號", "_masked_name", "本輪目前淨積分", "全季原始總積分", "衝刺狀態提示"] if c in df_board.columns]
    top10 = df_board.head(10)[show_cols].rename(columns={"_masked_name": "會員姓名"})
    st.dataframe(top10, width="stretch", hide_index=True)

st.markdown(
    """
    <div class="pp-footer">
        ♠️ ♦️ ♣️ ♥️ PRO POKER 撲洛德州撲克競技俱樂部
    </div>
    """,
    unsafe_allow_html=True,
)