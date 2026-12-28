import argparse
import json
import re
import shutil
import tempfile
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional
import openpyxl
import pandas as pd

SEASON_START = datetime.strptime("2026-12-10", "%Y-%m-%d").date()


def build_rounds() -> List[dict]:
    specs = [
        (1, "首輪", 1.33, 2),
        (2, "次輪", 1.50, 3),
        (3, "三輪", 1.50, 4),
    ]
    rounds = []
    cur = SEASON_START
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


def to_biz_date(dt_str: str) -> str:
    dt = pd.to_datetime(dt_str, errors="coerce")
    if pd.isna(dt):
        return ""
    # 00:00 ~ 05:59 歸入前一日營業日
    if dt.hour < 6:
        dt = dt - timedelta(days=1)
    return dt.strftime("%Y-%m-%d")


def event_threshold(ev_name: str, mult: float) -> int:
    s = str(ev_name or "").strip()
    if s.startswith("1200") or s.startswith("3400"):
        start_chips = 30000
    elif s.startswith("6600"):
        start_chips = 60000
    else:
        start_chips = 100000
    return int(round(start_chips * mult))


def sync_ending_chips_from_records(folder: Path) -> pd.DataFrame:
    chips_path = folder / "ending_chips.csv"
    cols = [
        "所屬營業日", "賽事日期時間", "賽事名稱", "會員編號", "會員姓名",
        "實際結束計分牌", "手動加分", "加分原因", "當輪達標門檻",
        "基本獎金", "獎金反推預估碼", "系統初篩建議",
    ]

    existing_df = pd.DataFrame(columns=cols)
    saved_map = {}
    existing_keys = set()

    if chips_path.exists():
        existing_df = pd.read_csv(chips_path, encoding="utf-8-sig")
        for c in cols:
            if c not in existing_df.columns:
                existing_df[c] = ""
        for _, r in existing_df.iterrows():
            biz = str(r.get("所屬營業日", "")).strip()[:10]
            ev = str(r.get("賽事名稱", "")).strip()
            mid = normalize_id(r.get("會員編號", ""))
            pname = str(r.get("會員姓名", "")).strip()
            key4 = (biz, ev, mid, pname)
            existing_keys.add(key4)
            saved_map[key4] = (
                r.get("實際結束計分牌", ""),
                r.get("手動加分", ""),
                r.get("加分原因", ""),
            )

    rec_files = sorted(folder.glob("member-tournament-records_*.csv"))
    new_rows = []
    seen_rec = set()

    for f in rec_files:
        try:
            df = pd.read_csv(f, encoding="utf-8-sig")
        except Exception:
            df = pd.read_csv(f, encoding="cp950", errors="ignore")
        if df.empty:
            continue

        for _, r in df.iterrows():
            entry_type = str(r.get("入桌類型", "")).strip()
            if entry_type and entry_type != "初始報名":
                continue
            dt_raw = str(r.get("賽事日期時間", "")).strip()
            biz = to_biz_date(dt_raw)
            ev = str(r.get("賽事名稱", "")).strip()
            mid = normalize_id(r.get("會員編號", ""))
            pname = str(r.get("會員姓名", "")).strip()
            if not biz or not ev or not pname:
                continue

            key4 = (biz, ev, mid, pname)
            if key4 in existing_keys or key4 in seen_rec:
                continue
            seen_rec.add(key4)

            r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), ROUNDS[0])
            prize = float(pd.to_numeric(r.get("獲獎金額", 0), errors="coerce") or 0)
            new_rows.append({
                "所屬營業日": biz,
                "賽事日期時間": dt_raw,
                "賽事名稱": ev,
                "會員編號": mid,
                "會員姓名": pname,
                "實際結束計分牌": "",
                "手動加分": "",
                "加分原因": "",
                "當輪達標門檻": event_threshold(ev, r_cfg["multiplier"]),
                "基本獎金": int(prize) if prize % 1 == 0 else prize,
                "獎金反推預估碼": "",
                "系統初篩建議": "待填結束碼",
            })

    if new_rows:
        print(f"[補齊] 新增 {len(new_rows)} 筆初始報名場次至 ending_chips.csv")
        out_df = pd.concat([existing_df[cols], pd.DataFrame(new_rows)], ignore_index=True)
    else:
        print("[同步] ending_chips.csv 已包含所有初始報名場次，無缺漏。")
        out_df = existing_df[cols].copy()

    # 確保既有填寫不遺失
    for idx, r in out_df.iterrows():
        key4 = (
            str(r.get("所屬營業日", "")).strip()[:10],
            str(r.get("賽事名稱", "")).strip(),
            normalize_id(r.get("會員編號", "")),
            str(r.get("會員姓名", "")).strip(),
        )
        if key4 in saved_map:
            c_val, b_val, rs_val = saved_map[key4]
            if pd.isna(r["實際結束計分牌"]) or str(r["實際結束計分牌"]).strip() == "":
                out_df.at[idx, "實際結束計分牌"] = c_val
            if pd.isna(r["手動加分"]) or str(r["手動加分"]).strip() == "":
                out_df.at[idx, "手動加分"] = b_val
            if pd.isna(r["加分原因"]) or str(r["加分原因"]).strip() == "":
                out_df.at[idx, "加分原因"] = rs_val

    fd, tmp_path = tempfile.mkstemp(suffix=".tmp", dir=str(folder))
    os_close = __import__("os").close(fd)
    try:
        out_df.to_csv(tmp_path, index=False, encoding="utf-8-sig")
        shutil.move(tmp_path, chips_path)
    except Exception:
        if Path(tmp_path).exists():
            Path(tmp_path).unlink()
        raise
    return out_df


def load_phone_claims(folder: Path) -> pd.DataFrame:
    path = folder / "phone_claims.csv"
    cols = ["round_id", "player_id", "player_name", "claimed", "claim_date", "deduct_on_round_end", "photo_file", "note"]
    if not path.exists():
        return pd.DataFrame(columns=cols)
    df = pd.read_csv(path, encoding="utf-8-sig")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df["round_id"] = pd.to_numeric(df["round_id"], errors="coerce").fillna(0).astype(int)
    df["claimed"] = pd.to_numeric(df["claimed"], errors="coerce").fillna(0).astype(int)
    df["deduct_on_round_end"] = pd.to_numeric(df["deduct_on_round_end"], errors="coerce").fillna(1).astype(int)
    return df


def run_scoring(folder: Path, cutoff_date: Optional[str] = None):
    chips_df = sync_ending_chips_from_records(folder)
    claims_df = load_phone_claims(folder)

    xlsx_path = folder / "絕地求生挑戰賽_Python自動戰報.xlsx"
    board_path = folder / "絕地求生_每日公告排行榜.csv"
    if not xlsx_path.exists():
        print(f"[警告] 找不到 {xlsx_path}")
        return

    df_daily = pd.read_excel(xlsx_path, sheet_name="4_每日營業日彙總", header=2)
    df_daily["營業日"] = pd.to_datetime(df_daily["所屬營業日"], errors="coerce").dt.strftime("%Y-%m-%d")
    df_daily = df_daily.dropna(subset=["營業日"]).copy()
    if cutoff_date:
        df_daily = df_daily[df_daily["營業日"] <= cutoff_date].copy()

    # 合併 ending_chips.csv 的手動加分（依營業日＋會員編號/姓名）
    chips_df["營業日"] = pd.to_datetime(chips_df["所屬營業日"], errors="coerce").dt.strftime("%Y-%m-%d")
    chips_df["mb"] = pd.to_numeric(chips_df["手動加分"], errors="coerce").fillna(0.0)
    chips_df["mid_n"] = chips_df["會員編號"].apply(normalize_id)
    bonus_by_day_name = chips_df.groupby(["營業日", "會員姓名"])["mb"].sum().to_dict()

    latest_date = cutoff_date or (df_daily["營業日"].max() if not df_daily.empty else "")
    prev_carryover: Dict[str, float] = {}
    latest_board = pd.DataFrame()
    winners_payload = []

    for r_cfg in ROUNDS:
        rid, rname = r_cfg["round_id"], r_cfg["name"]
        s_date, e_date = r_cfg["start_date"], r_cfg["end_date"]
        r_df = df_daily[(df_daily["營業日"] >= s_date) & (df_daily["營業日"] <= e_date)].sort_values(["營業日", "系統歸戶編號"])
        if r_df.empty and rid > 1 and not prev_carryover:
            continue

        is_round_end = bool(latest_date and latest_date >= e_date)
        players = sorted(set(r_df["系統歸戶編號"].dropna().astype(str)) | set(prev_carryover.keys()))
        name_map = r_df.groupby("系統歸戶編號")["會員姓名"].last().to_dict() if not r_df.empty else {}

        cum_scores = {p: float(prev_carryover.get(p, 0.0)) for p in players}
        base_scores = {p: 0.0 for p in players}
        reach_50 = {p: (s_date if cum_scores[p] >= 50 else "") for p in players}
        reach_100 = {p: (s_date if cum_scores[p] >= 100 else "") for p in players}

        for d, grp in r_df.groupby("營業日", sort=True):
            for _, row in grp.iterrows():
                p = str(row["系統歸戶編號"]).strip()
                pname = str(row.get("會員姓名", "")).strip()
                pts = float(pd.to_numeric(row.get("當日營業日實得總分", 0), errors="coerce") or 0.0)
                mb = float(bonus_by_day_name.get((d, pname), 0.0))
                total_add = pts + mb
                base_scores[p] = round(base_scores[p] + total_add, 2)
                cum_scores[p] = round(cum_scores[p] + total_add, 2)
                if not reach_50[p] and cum_scores[p] >= 50:
                    reach_50[p] = d
                if not reach_100[p] and cum_scores[p] >= 100:
                    reach_100[p] = d

        claimed_cnt = {}
        if not claims_df.empty:
            sub = claims_df[(claims_df["round_id"] == rid) & (claims_df["claimed"] == 1)]
            for _, cr in sub.iterrows():
                if int(cr.get("deduct_on_round_end", 1)) == 1:
                    pid = normalize_id(cr.get("player_id", ""))
                    if pid:
                        claimed_cnt[pid] = claimed_cnt.get(pid, 0) + 1

        rows = []
        next_carryover = {}
        for p in players:
            raw_round = cum_scores[p]
            ded = PHONE_DEDUCTION * claimed_cnt.get(p, 0) if is_round_end else 0.0
            net = round(raw_round - ded, 2)
            next_carryover[p] = round(net * CARRYOVER_RATE, 2) if (is_round_end and net > CARRYOVER_THRESHOLD) else 0.0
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
        print(f"已更新排行榜：{board_path}")

    with open(folder / "winners.json", "w", encoding="utf-8") as f:
        json.dump(winners_payload, f, ensure_ascii=False, indent=2)
    print(f"已更新 winners.json（共 {len(winners_payload)} 位）")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", type=str, default=".")
    parser.add_argument("--cutoff", type=str, default=None)
    args = parser.parse_args()
    run_scoring(Path(args.folder), args.cutoff)