import argparse
import json
import re
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional
import openpyxl
import pandas as pd

# ==============================================================================
# 1. 三輪賽制設定（2026/12/10 起，每輪 40 天；首輪 1.33，次輪/三輪 1.50）
# ==============================================================================
SEASON_START = datetime.strptime("2026-12-10", "%Y-%m-%d").date()

def build_rounds(start_date=SEASON_START) -> List[dict]:
    specs = [
        (1, "首輪", 1.33, 2),
        (2, "次輪", 1.50, 3),
        (3, "三輪", 1.50, 4),
    ]
    rounds = []
    cur = start_date
    for rid, name, mult, phones in specs:
        end = cur + timedelta(days=39)
        rounds.append({
            "round_id": rid,
            "name": name,
            "start_date": cur.strftime("%Y-%m-%d"),
            "end_date": end.strftime("%Y-%m-%d"),
            "multiplier": mult,
            "phone_quota": phones,
        })
        cur = end + timedelta(days=1)
    return rounds

ROUNDS = build_rounds()
CARRYOVER_THRESHOLD = 50.0
CARRYOVER_RATE = 0.10
PHONE_DEDUCTION = 100.0


def normalize_id(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if s.lower() in ("", "nan", "none", "-"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s.upper()


def get_round_for_date(date_str: str) -> Optional[dict]:
    for r in ROUNDS:
        if r["start_date"] <= date_str <= r["end_date"]:
            return r
    return None


def ensure_ending_chips_schema(folder: Path) -> pd.DataFrame:
    """確保 ending_chips.csv 保留既有資料並具備 手動加分、加分原因 欄位"""
    path = folder / "ending_chips.csv"
    if not path.exists():
        return pd.DataFrame()
    df = pd.read_csv(path, encoding="utf-8-sig")
    if "手動加分" not in df.columns:
        pos = df.columns.get_loc("實際結束計分牌") + 1 if "實際結束計分牌" in df.columns else len(df.columns)
        df.insert(pos, "手動加分", "")
    if "加分原因" not in df.columns:
        pos = df.columns.get_loc("手動加分") + 1 if "手動加分" in df.columns else len(df.columns)
        df.insert(pos, "加分原因", "")
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return df


def load_phone_claims(folder: Path) -> pd.DataFrame:
    """讀取領機登記表（只做標記，實際扣分由結算日旗標控制）"""
    path = folder / "phone_claims.csv"
    cols = [
        "round_id", "player_id", "player_name", "claimed",
        "claim_date", "deduct_on_round_end", "photo_file", "note",
    ]
    if not path.exists():
        return pd.DataFrame(columns=cols)
    df = pd.read_csv(path, encoding="utf-8-sig")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df["round_id"] = pd.to_numeric(df["round_id"], errors="coerce").fillna(0).astype(int)
    df["claimed"] = pd.to_numeric(df["claimed"], errors="coerce").fillna(0).astype(int)
    df["deduct_on_round_end"] = pd.to_numeric(df["deduct_on_round_end"], errors="coerce").fillna(1).astype(int)
    df["player_id_norm"] = df["player_id"].apply(normalize_id)
    return df


def settle_round_end(
    round_scores: Dict[str, float],
    claims_df: pd.DataFrame,
    round_id: int,
    is_round_end: bool,
) -> tuple[Dict[str, float], Dict[str, float]]:
    """
    輪次結算：
    - 未到輪次最後一天：不扣 100 分、不產生跨輪保留分
    - 輪次最後一天結算：對 claimed==1 且 deduct_on_round_end==1 者扣 100 分，
      再以 (raw_score - deduction) > 50 計算 10% 保留分
    """
    deductions: Dict[str, float] = {}
    carryovers: Dict[str, float] = {}

    claimed_cnt: Dict[str, int] = {}
    if claims_df is not None and not claims_df.empty:
        sub = claims_df[(claims_df["round_id"] == round_id) & (claims_df["claimed"] == 1)]
        for _, r in sub.iterrows():
            pid = normalize_id(r.get("player_id", ""))
            if pid and int(r.get("deduct_on_round_end", 1)) == 1:
                claimed_cnt[pid] = claimed_cnt.get(pid, 0) + 1

    for pid, raw_score in round_scores.items():
        deduct = PHONE_DEDUCTION * claimed_cnt.get(pid, 0) if is_round_end else 0.0
        deductions[pid] = round(deduct, 2)
        after_deduct = raw_score - deduct
        if is_round_end and after_deduct > CARRYOVER_THRESHOLD:
            carryovers[pid] = round(after_deduct * CARRYOVER_RATE, 2)
        else:
            carryovers[pid] = 0.0

    return deductions, carryovers


def sync_xlsx_milestones(xlsx_path: Path, board_df: pd.DataFrame):
    """將 所屬輪次、達標50分日期、達標100分日期 回寫至 5_每日公告排行榜"""
    if not xlsx_path.exists() or board_df.empty or "系統歸戶編號" not in board_df.columns:
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "5_每日公告排行榜" not in wb.sheetnames:
        return
    ws = wb["5_每日公告排行榜"]
    headers = [str(ws.cell(3, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    if "系統歸戶編號" not in headers:
        return
    ply_col = headers.index("系統歸戶編號") + 1

    col_map = {}
    cur_max = ws.max_column
    for nc in ("所屬輪次", "達標50分日期", "達標100分日期"):
        if nc in headers:
            col_map[nc] = headers.index(nc) + 1
        else:
            cur_max += 1
            col_map[nc] = cur_max
            ws.cell(3, cur_max, nc)

    lookup = board_df.set_index("系統歸戶編號").to_dict(orient="index")
    for r in range(4, ws.max_row + 1):
        pid = str(ws.cell(r, ply_col).value or "").strip()
        if pid in lookup:
            info = lookup[pid]
            ws.cell(r, col_map["所屬輪次"], info.get("所屬輪次", "首輪"))
            ws.cell(r, col_map["達標50分日期"], info.get("達標50分日期", ""))
            ws.cell(r, col_map["達標100分日期"], info.get("達標100分日期", ""))
    wb.save(xlsx_path)


def run_scoring(folder: Path, cutoff_date: Optional[str] = None):
    ensure_ending_chips_schema(folder)
    claims_df = load_phone_claims(folder)

    xlsx_path = folder / "絕地求生挑戰賽_Python自動戰報.xlsx"
    board_path = folder / "絕地求生_每日公告排行榜.csv"

    if not xlsx_path.exists():
        print(f"[警告] 找不到 {xlsx_path}；原始流水帳 CSV 沒有直接積分欄，請先跑原本的戰報產出流程。")
        return

    df_daily = pd.read_excel(xlsx_path, sheet_name="4_每日營業日彙總", header=2)
    df_daily["營業日"] = pd.to_datetime(df_daily["所屬營業日"], errors="coerce").dt.strftime("%Y-%m-%d")
    df_daily = df_daily.dropna(subset=["營業日"]).copy()
    if cutoff_date:
        df_daily = df_daily[df_daily["營業日"] <= cutoff_date].copy()

    latest_date = cutoff_date or (df_daily["營業日"].max() if not df_daily.empty else "")
    prev_carryover: Dict[str, float] = {}
    latest_board = pd.DataFrame()
    winners_payload = []

    for r_cfg in ROUNDS:
        rid = r_cfg["round_id"]
        rname = r_cfg["name"]
        s_date, e_date = r_cfg["start_date"], r_cfg["end_date"]

        r_df = df_daily[(df_daily["營業日"] >= s_date) & (df_daily["營業日"] <= e_date)].sort_values(["營業日", "系統歸戶編號"])
        if r_df.empty and rid > 1 and not prev_carryover:
            continue

        is_round_end = bool(latest_date and latest_date >= e_date)
        players = sorted(set(r_df["系統歸戶編號"].dropna().astype(str)) | set(prev_carryover.keys()))
        name_map = (
            r_df.groupby("系統歸戶編號")["會員姓名"].last().to_dict()
            if not r_df.empty else {}
        )

        cum_scores = {p: float(prev_carryover.get(p, 0.0)) for p in players}
        base_scores = {p: 0.0 for p in players}
        reach_50: Dict[str, str] = {p: (s_date if cum_scores[p] >= 50 else "") for p in players}
        reach_100: Dict[str, str] = {p: (s_date if cum_scores[p] >= 100 else "") for p in players}

        for d, grp in r_df.groupby("營業日", sort=True):
            for _, row in grp.iterrows():
                p = str(row["系統歸戶編號"]).strip()
                pts = float(pd.to_numeric(row.get("當日營業日實得總分", 0), errors="coerce") or 0.0)
                base_scores[p] = round(base_scores[p] + pts, 2)
                cum_scores[p] = round(cum_scores[p] + pts, 2)
                if not reach_50[p] and cum_scores[p] >= 50:
                    reach_50[p] = d
                if not reach_100[p] and cum_scores[p] >= 100:
                    reach_100[p] = d

        deductions, next_carryover = settle_round_end(cum_scores, claims_df, rid, is_round_end)

        rows = []
        for p in players:
            raw_round = cum_scores[p]
            ded = deductions.get(p, 0.0)
            net = round(raw_round - ded, 2)
            rows.append({
                "系統歸戶編號": p,
                "會員姓名": name_map.get(p, p),
                "所屬輪次": rname,
                "上輪10%保留分": round(prev_carryover.get(p, 0.0), 2),
                "本輪實得積分": base_scores[p],
                "本輪核銷扣分": ded,
                "本輪目前淨積分": net,
                "達標50分日期": reach_50[p],
                "達標100分日期": reach_100[p],
            })

        r_board = pd.DataFrame(rows)
        if board_path.exists():
            existing = pd.read_csv(board_path, encoding="utf-8-sig")
            keep_cols = [c for c in ["系統歸戶編號", "HyperPoker ID", "Pokerfans ID", "本輪參賽場次", "三輪參賽場次", "全季原始總積分", "本輪已領手機", "衝刺狀態提示", "榜單更新時間"] if c in existing.columns]
            if keep_cols:
                r_board = r_board.merge(existing[keep_cols].drop_duplicates("系統歸戶編號"), on="系統歸戶編號", how="left")

        r_board = r_board.sort_values("本輪目前淨積分", ascending=False).reset_index(drop=True)
        r_board.insert(0, "目前排名", r_board.index + 1)
        latest_board = r_board

        # 僅在已有實際領機登記（claimed==1）或達標 100 分時輸出 winners.json
        winners_payload = []
        if not claims_df.empty:
            claimed_sub = claims_df[(claims_df["round_id"] == rid) & (claims_df["claimed"] == 1)].head(r_cfg["phone_quota"])
            for idx, (_, cr) in enumerate(claimed_sub.iterrows(), 1):
                pid = normalize_id(cr.get("player_id", ""))
                prow = r_board[r_board["系統歸戶編號"].astype(str).str.upper() == pid]
                score_val = float(prow["本輪目前淨積分"].iloc[0]) if not prow.empty else 0.0
                winners_payload.append({
                    "rank": idx,
                    "round_id": rid,
                    "round_name": rname,
                    "name": str(cr.get("player_name", pid)),
                    "reached_100_at": str(cr.get("claim_date", "")),
                    "score": score_val,
                    "photo_path": str(cr.get("photo_file", "") or f"assets/winners/round{rid}_{'1st' if idx == 1 else '2nd'}.jpg"),
                })

        prev_carryover = next_carryover
        if latest_date and latest_date < e_date:
            break

    if not latest_board.empty:
        latest_board.to_csv(board_path, index=False, encoding="utf-8-sig")
        sync_xlsx_milestones(xlsx_path, latest_board)
        print(f"已更新排行榜：{board_path}")

    winners_file = folder / "winners.json"
    with open(winners_file, "w", encoding="utf-8") as f:
        json.dump(winners_payload, f, ensure_ascii=False, indent=2)
    print(f"已更新得獎名單：{winners_file}（共 {len(winners_payload)} 位）")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", type=str, default=".")
    parser.add_argument("--cutoff", type=str, default=None, help="指定結算營業日 YYYY-MM-DD")
    args = parser.parse_args()
    run_scoring(Path(args.folder), args.cutoff)