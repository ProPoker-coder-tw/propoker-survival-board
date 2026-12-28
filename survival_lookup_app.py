import json
from pathlib import Path
import pandas as pd
import streamlit as st

st.set_page_config(page_title="絕地求生生存賽排行榜", page_icon="🏆", layout="wide")

CSV_PATH = Path("絕地求生_每日公告排行榜.csv")
WINNERS_PATH = Path("winners.json")
LOGO_PATH = Path("logo.png")


@st.cache_data(ttl=300)  # 每 5 分鐘自動重新讀取最新資料
def load_board() -> pd.DataFrame:
    if not CSV_PATH.exists():
        return pd.DataFrame()
    return pd.read_csv(CSV_PATH, encoding="utf-8-sig")


@st.cache_data(ttl=300)
def load_winners() -> list:
    if not WINNERS_PATH.exists():
        return []
    try:
        with open(WINNERS_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def render_winner_card(title: str, medal: str, info: dict):
    photo_path = Path(info.get("photo_path", ""))
    with st.container(border=True):
        st.markdown(f"### {medal} {title}：{info.get('name', '尚未產生')}")
        c_img, c_text = st.columns([1, 2])
        with c_img:
            if photo_path.exists():
                st.image(str(photo_path), use_container_width=True)
            elif LOGO_PATH.exists():
                st.image(str(LOGO_PATH), use_container_width=True)
                st.caption("尚未上傳得獎者照片")
            else:
                st.info("尚未上傳照片")
        with c_text:
            st.write(f"**輪次：** {info.get('round_name', '-')}")
            st.write(f"**達標 100 分日期：** {info.get('reached_100_at', '-')}")
            st.write(f"**目前總分：** {info.get('score', '-')}")
            st.success("🎉 恭喜最速達成 100 分，獲得手機領取資格！")


# ========================
# 頂部標題與手動刷新按鈕
# ========================
col_t, col_b = st.columns([5, 1])
with col_t:
    if LOGO_PATH.exists():
        st.image(str(LOGO_PATH), width=72)
    st.title("🏆 絕地求生生存賽排行榜")
with col_b:
    st.write("")
    if st.button("🔄 立即刷新", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

df = load_board()
winners = load_winners()

# ========================
# 恭賀專區（第 1、2 位領取手機）
# ========================
st.markdown("## 🎊 手機領取資格恭賀名單（最速達標 100 分前兩名）")
w1, w2 = st.columns(2)
with w1:
    if len(winners) >= 1:
        render_winner_card("第一位領取", "🥇", winners[0])
    else:
        with st.container(border=True):
            st.markdown("### 🥇 第一位領取：虛位以待")
            st.caption("本輪尚未有玩家達成 100 分")

with w2:
    if len(winners) >= 2:
        render_winner_card("第二位領取", "🥈", winners[1])
    else:
        with st.container(border=True):
            st.markdown("### 🥈 第二位領取：虛位以待")
            st.caption("等待第二位達標 100 分玩家誕生")

st.divider()

# ========================
# 排行榜與前 10 位達標 50 分
# ========================
if df.empty:
    st.warning("目前尚未讀取到 `絕地求生_每日公告排行榜.csv`，請先執行算分程式。")
    st.stop()

current_round = df["輪次"].iloc[0] if "輪次" in df.columns and len(df) > 0 else "目前輪次"
st.subheader(f"📊 {current_round} 排行榜")

if "前10位達標50分" in df.columns:
    top10 = df[df["前10位達標50分"].fillna("") != ""].copy()
    with st.expander("🏅 查看本輪前 10 位達成 50 分名單", expanded=True):
        if top10.empty:
            st.info("本輪目前尚無玩家達成 50 分。")
        else:
            st.dataframe(
                top10[["前10位達標50分", "玩家", "達標50分日期", "目前總分"]],
                hide_index=True,
                use_container_width=True,
            )

search_kw = st.text_input("🔍 搜尋玩家暱稱", placeholder="輸入玩家名稱...")
view_df = df.copy()
if search_kw.strip():
    view_df = view_df[view_df["玩家"].astype(str).str.contains(search_kw.strip(), case=False, na=False)]

st.dataframe(view_df, hide_index=True, use_container_width=True)