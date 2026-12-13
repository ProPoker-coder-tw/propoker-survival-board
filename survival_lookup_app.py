import os
import re
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="撲洛競技撲克｜絕地求生手機爭奪戰 積分查詢",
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

st.markdown(
    """
    <style>
        .stApp {
            background: radial-gradient(circle at top, #1d2436 0%, #0d1017 65%);
            color: #f3f4f6;
        }
        .hero-card {
            background: linear-gradient(135deg, rgba(27, 42, 74, 0.92), rgba(18, 22, 33, 0.96));
            border: 1px solid rgba(212, 175, 55, 0.45);
            border-radius: 16px;
            padding: 20px 22px;
            margin-bottom: 16px;
            box-shadow: 0 10px 28px rgba(0, 0, 0, 0.45);
        }
        .hero-badge {
            display: inline-block;
            background: rgba(212, 175, 55, 0.16);
            color: #f5d061;
            border: 1px solid rgba(212, 175, 55, 0.45);
            border-radius: 999px;
            padding: 3px 12px;
            font-size: 0.82rem;
            font-weight: 600;
            margin-bottom: 8px;
        }
        .hero-title {
            font-size: 1.65rem;
            font-weight: 800;
            color: #ffffff;
            margin: 0 0 6px 0;
        }
        .hero-sub {
            color: #cbd5e1;
            font-size: 0.92rem;
            margin: 0;
            line-height: 1.55;
        }
        div[data-testid="stMetric"] {
            background: rgba(24, 30, 46, 0.88);
            border: 1px solid rgba(212, 175, 55, 0.25);
            border-radius: 12px;
            padding: 12px 14px;
        }
        div[data-testid="stMetricLabel"] {
            color: #94a3b8 !important;
        }
        div[data-testid="stMetricValue"] {
            color: #f5d061 !important;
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
    """
    <div class="hero-card">
        <div class="hero-badge">♠️ 撲洛競技撲克｜限時錦標賽專屬活動</div>
        <h1 class="hero-title">絕地求生手機爭奪戰｜積分即時查詢</h1>
        <p class="hero-sub">
            本輪淨積分＝上輪10%保留分＋本輪實得積分－本輪核銷扣分<br>
            輸入您的 HyperPoker ID、Pokerfans ID 或系統歸戶編號即可查詢目前排名與衝刺進度。
        </p>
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
    show_cols = [c for c in ["目前排名", "系統歸戶編號", "_masked_name", "本輪目前淨積分", "全季原始總積分", "衝刺狀態提示"] if c in df_board.columns]
    top10 = df_board.head(10)[show_cols].rename(columns={"_masked_name": "會員姓名"})
    st.dataframe(top10, width="stretch", hide_index=True)