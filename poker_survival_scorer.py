import argparse
import json
import re
from pathlib import Path
from typing import Dict, List, Optional
import pandas as pd

# ==========================================
# 1. 輪次設定（之後開新輪次只要在這裡加一行）
# ==========================================
ROUNDS = [
    {
        "round_id": 1,
        "name": "第一輪",
        "start_date": "2026-12-01",
        "end_date": "2026-12-31",
    },
    {
        "round_id": 2,
        "name": "第二輪",
        "start_date": "2027-01-01",
        "end_date": "2027-01-31",
    },
]

# 保留分規則：上一輪最終總分 > 50 分的玩家，保留 10%
CARRYOVER_THRESHOLD = 50.0
CARRYOVER_RATE = 0.10


def extract_date_from_filename(filename: str) -> Optional[str]:
    """從檔名 member-tournament-records_2026-12-12_1400_to_2026-12-13_0700.csv 抓出日期 2026-12-12"""
    m = re.search(r"(\d{4}-\d{2}-\d{2})", filename)
    return m.group(1) if m else None


def guess_column(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    """自動比對常見欄位名稱，避免不同匯出格式報錯"""
    for c in candidates:
        if c in df.columns:
            return c
    for col in df.columns:
        for c in candidates:
            if c.lower() in str(col).lower():
                return col
    return None


def load_daily_records(folder: Path) -> pd.DataFrame:
    """讀取資料夾內所有戰報 CSV 並整理成統一格式"""
    files = sorted(folder.glob("member-tournament-records_*.csv"))
    rows = []

    for f in files:
        date_str = extract_date_from_filename(f.name)
        if not date_str:
            continue

        try:
            df = pd.read_csv(f, encoding="utf-8-sig")
        except Exception:
            df = pd.read_csv(f, encoding="cp950", errors="ignore")

        if df.empty:
            continue

        # 依你的實際 CSV 欄位自動偵測（找不到可自行補在陣列最前面）
        name_col = guess_column(df, ["玩家", "暱稱", "名稱", "會員", "name", "player", "nickname"])
        score_col = guess_column(df, ["積分", "分數", "得分", "總分", "score", "point", "pts"])

        if not name_col or not score_col:
            print(f"[略過] 找不到玩家或分數欄位：{f.name} -> {list(df.columns)}")
            continue

        for _, r in df.iterrows():
            player = str(r[name_col]).strip()
            if not player or player.lower() == "nan":
                continue
            try:
                pts = float(str(r[score_col]).replace(",", "").strip())
            except Exception:
                pts = 0.0

            rows.append({
                "date": date_str,
                "player": player,
                "daily_score": pts,
            })

    if not rows:
        return pd.DataFrame(columns=["date", "player", "daily_score"])

    result = pd.DataFrame(rows)
    result = result.groupby(["date", "player"], as_index=False)["daily_score"].sum()
    return result.sort_values(["date", "player"]).reset_index(drop=True)


def run_scoring(folder: Path):
    records = load_daily_records(folder)
    if records.empty:
        print("找不到任何有效的 member-tournament-records_*.csv 紀錄。")
        return

    # 存放各輪結算結果，供下一輪計算 10% 保留分
    prev_round_final_scores: Dict[str, float] = {}
    all_round_summaries = []
    latest_round_board = None
    latest_winners = []

    for r_cfg in ROUNDS:
        rid = r_cfg["round_id"]
        rname = r_cfg["name"]
        s_date = r_cfg["start_date"]
        e_date = r_cfg["end_date"]

        r_df = records[(records["date"] >= s_date) & (records["date"] <= e_date)].copy()
        if r_df.empty:
            continue

        # 1. 計算本輪初始保留分（上一輪最終分數 > 50 的玩家，保留 10%）
        carryover_map: Dict[str, float] = {}
        for player, prev_score in prev_round_final_scores.items():
            if prev_score > CARRYOVER_THRESHOLD:
                carryover_map[player] = round(prev_score * CARRYOVER_RATE, 2)

        # 2. 逐日累加本輪積分，追蹤首次達標 50 分 / 100 分的日期
        players = sorted(set(r_df["player"].unique()) | set(carryover_map.keys()))
        dates = sorted(r_df["date"].unique())

        current_scores = {p: carryover_map.get(p, 0.0) for p in players}
        base_scores = {p: 0.0 for p in players}
        reached_50_date: Dict[str, Optional[str]] = {
            p: (s_date if current_scores[p] >= 50 else None) for p in players
        }
        reached_100_date: Dict[str, Optional[str]] = {
            p: (s_date if current_scores[p] >= 100 else None) for p in players
        }

        for d in dates:
            day_df = r_df[r_df["date"] == d]
            for _, row in day_df.iterrows():
                p = row["player"]
                pts = float(row["daily_score"])
                base_scores[p] = round(base_scores[p] + pts, 2)
                current_scores[p] = round(current_scores[p] + pts, 2)

                if reached_50_date[p] is None and current_scores[p] >= 50:
                    reached_50_date[p] = d
                if reached_100_date[p] is None and current_scores[p] >= 100:
                    reached_100_date[p] = d

        # 3. 整理本輪排行榜 DataFrame
        summary_rows = []
        for p in players:
            summary_rows.append({
                "輪次": rname,
                "輪次編號": rid,
                "玩家": p,
                "上輪保留分(10%)": carryover_map.get(p, 0.0),
                "本輪新增積分": base_scores[p],
                "目前總分": current_scores[p],
                "達標50分日期": reached_50_date[p] or "",
                "達標100分日期": reached_100_date[p] or "",
            })

        board = pd.DataFrame(summary_rows)

        # 判斷本輪「前 10 位達成 50 分」
        hit_50 = board[board["達標50分日期"] != ""].sort_values(
            ["達標50分日期", "目前總分"], ascending=[True, False]
        )
        top10_50_players = list(hit_50.head(10)["玩家"])
        board["前10位達標50分"] = board["玩家"].apply(
            lambda x: f"第 {top10_50_players.index(x) + 1} 名" if x in top10_50_players else ""
        )

        # 判斷本輪「前 2 位最速達成 100 分（手機領取資格）」
        hit_100 = board[board["達標100分日期"] != ""].sort_values(
            ["達標100分日期", "目前總分"], ascending=[True, False]
        )
        top2_100_players = list(hit_100.head(2)["玩家"])
        board["手機領取資格"] = board["玩家"].apply(
            lambda x: f"第 {top2_100_players.index(x) + 1} 位" if x in top2_100_players else ""
        )

        board = board.sort_values("目前總分", ascending=False).reset_index(drop=True)
        board.insert(0, "排名", board.index + 1)

        # 儲存本輪最終分數，給下一輪計算 10% 保留分
        prev_round_final_scores = {
            row["玩家"]: float(row["目前總分"]) for _, row in board.iterrows()
        }

        all_round_summaries.append(board)
        latest_round_board = board

        # 準備本輪 winners.json 資料
        latest_winners = []
        for idx, p in enumerate(top2_100_players, start=1):
            prow = board[board["玩家"] == p].iloc[0]
            latest_winners.append({
                "rank": idx,
                "round_id": rid,
                "round_name": rname,
                "name": p,
                "reached_100_at": str(prow["達標100分日期"]),
                "score": float(prow["目前總分"]),
                "photo_path": f"assets/winners/round{rid}_{'1st' if idx == 1 else '2nd'}.jpg",
            })

    # 輸出最新一輪排行榜 CSV
    if latest_round_board is not None:
        out_csv = folder / "絕地求生_每日公告排行榜.csv"
        latest_round_board.to_csv(out_csv, index=False, encoding="utf-8-sig")
        print(f"已更新排行榜：{out_csv}")

    # 輸出 winners.json（恭賀專區讀取用）
    winners_file = folder / "winners.json"
    with open(winners_file, "w", encoding="utf-8") as f:
        json.dump(latest_winners, f, ensure_ascii=False, indent=2)
    print(f"已更新得獎名單：{winners_file}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", type=str, default=".")
    args = parser.parse_args()
    run_scoring(Path(args.folder))