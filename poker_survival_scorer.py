import argparse
import datetime as dt_mod
import json
import os
import re
import shutil
import sys
import tempfile
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
import openpyxl
import pandas as pd

# ==============================================================================
# 1. 三輪賽制與海報計分規則設定（次輪1.10倍/55000碼、三輪>1.33倍，最後一天破百取前3/前4名領機）
# ==============================================================================
SEASON_START = datetime.strptime("2026-12-10", "%Y-%m-%d").date()
CARRYOVER_THRESHOLD = 50.0
CARRYOVER_RATE = 0.10
PHONE_DEDUCTION = 100.0
PRIZE_TO_CHIP_RATIO = 17.084

TIER_RULES = [
    (1200,  30000, 1.0, 4, 1.0),
    (3400,  50000, 1.0, 4, 1.0),
    (6600, 100000, 1.5, 3, 1.5),
    (11000, 150000, 2.5, 3, 2.5),
    (21500, 300000, 2.5, 3, 2.5),
]

DEFAULT_ADMIN_FEE = {
    1200: 200,
    3400: 200,
    6600: 600,
    11000: 1000,
    21500: 1500,
}

# 每輪前十名排行榜獎金階梯（50%現金 + 50%錦標賽基金；未領滿手機名額時扣除得主依序遞補，尾端保底 $4,000，不跨輪順延手機）
ROUND_PRIZE_LADDERS: Dict[int, List[int]] = {
    1: [20000, 15000, 12000, 10000, 8000, 6000, 4000, 4000],
    2: [15000, 12000, 10000, 8000, 6000, 4000, 4000],
    3: [12000, 10000, 6000, 6000, 4000, 4000],
}

# 手動刪除／作廢排除鍵：(所屬營業日, 賽事名稱, 會員編號, 會員姓名)
DELETED_CHIP_KEYS: Set[Tuple[str, str, str, str]] = {
    ("2026-12-13", "3400 限時錦標賽#2", "308100", "游智凱"),
    ("2026-12-13", "3400 限時錦標賽#2", "385575", "Yang Brian"),
    ("2026-12-14", "3400 限時錦標賽#4", "308100", "游智凱"),
    ("2026-12-14", "3400 限時錦標賽#1", "308100", "游智凱"),
    ("2026-12-19", "3400 限時錦標賽#3", "385575", "Yang Brian"),
    ("2026-12-19", "3400 限時錦標賽#2", "385575", "Yang Brian"),
}


def build_rounds() -> List[dict]:
    # 首輪：起始碼1.33倍（3400級別66,500碼），先達100分先領（上限2支）
    # 次輪：起始碼1.10倍（3400級別55,000碼），須超過100分且於最後一天取最高前3名（上限3支）
    # 三輪：高於起始碼1.33倍（> 1.33倍），須超過100分且於最後一天取最高前4名（上限4支）
    specs = [
        (1, "首輪", 1.33, 2, False, "first_to_100"),
        (2, "次輪", 1.10, 3, False, "top_n_gt_100_end"),
        (3, "三輪", 1.33, 4, True,  "top_n_gt_100_end"),
    ]
    rounds = []
    cur = SEASON_START
    for rid, name, mult, phones, strict_gt, award_mode in specs:
        end = cur + timedelta(days=39)
        rounds.append({
            "round_id": rid,
            "name": name,
            "start_date": cur.strftime("%Y-%m-%d"),
            "end_date": end.strftime("%Y-%m-%d"),
            "multiplier": mult,
            "phone_quota": phones,
            "strict_gt_start": strict_gt,
            "award_mode": award_mode,
        })
        cur = end + timedelta(days=1)
    return rounds


ROUNDS = build_rounds()


# ==============================================================================
# 2. 共用正規化、級別與門檻計算
# ==============================================================================
def _safe_float(val, default: float = 0.0) -> float:
    num = pd.to_numeric(val, errors="coerce")
    return float(default) if pd.isna(num) else float(num)


def normalize_id(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if s.lower() in ("", "nan", "none", "-"):
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s.upper()


def to_biz_date(dt_val) -> str:
    if dt_val is None or (isinstance(dt_val, float) and pd.isna(dt_val)):
        return ""
    if isinstance(dt_val, datetime):
        if dt_val.hour == 0 and dt_val.minute == 0 and dt_val.second == 0:
            return dt_val.strftime("%Y-%m-%d")
        dt = dt_val - timedelta(days=1) if dt_val.hour < 6 else dt_val
        return dt.strftime("%Y-%m-%d")
    if isinstance(dt_val, date):
        return dt_val.strftime("%Y-%m-%d")
    s = str(dt_val).strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    dt = pd.to_datetime(s, errors="coerce")
    if pd.isna(dt):
        return ""
    if ":" in s and dt.hour < 6:
        dt = dt - timedelta(days=1)
    return dt.strftime("%Y-%m-%d")


def detect_tier(ev_name: str, raw_tier=None) -> int:
    try:
        t = int(float(raw_tier))
        if t in (1200, 3400, 6600, 11000, 21500):
            return t
    except Exception:
        pass
    s = str(ev_name or "").strip()
    for t in (21500, 11000, 6600, 3400, 1200):
        if s.startswith(str(t)):
            return t
    return 3400


def get_tier_rule(tier: int) -> Tuple[int, float, int, float]:
    """回傳 (起始碼, 單場達標加分, 滿場門檻場數, 滿場額外加分)"""
    for t, start_chips, base_pt, full_cnt, full_bonus in TIER_RULES:
        if tier == t:
            return start_chips, base_pt, full_cnt, full_bonus
    return 100000, 2.5, 3, 2.5


def event_threshold(ev_name: str, mult: float, raw_tier=None, strict_gt_start: bool = False) -> int:
    tier = detect_tier(ev_name, raw_tier)
    start_chips, _, _, _ = get_tier_rule(tier)
    base_thr = int(round(start_chips * mult))
    if strict_gt_start:
        return base_thr + 1
    return base_thr


def is_chips_passed(chips: float, start_chips: int, mult: float, strict_gt_start: bool = False) -> Tuple[bool, int]:
    """判定單場計分牌是否過關，回傳 (是否過關, 門檻顯示值)"""
    base_thr = int(round(start_chips * mult))
    if strict_gt_start:
        return (base_thr > 0 and chips > float(base_thr)), base_thr + 1
    return (base_thr > 0 and chips >= float(base_thr)), base_thr


def load_exclusion_ids(xlsx_path: Path) -> Set[str]:
    if not xlsx_path.exists():
        return set()
    try:
        df = pd.read_excel(xlsx_path, sheet_name="6_排除名單_老闆與員工", header=2)
        if "會員編號" not in df.columns:
            return set()
        return set(df["會員編號"].apply(normalize_id)) - {""}
    except Exception:
        return set()


def classify_suggestion(mid: str, prize: float, threshold: int, excl_ids: Set[str]) -> str:
    if mid in excl_ids:
        return "內部排除(免填)"
    if prize <= 0:
        return "無獎金(多為淘汰/0碼)"
    est = int(round(prize * PRIZE_TO_CHIP_RATIO))
    ratio = est / threshold if threshold > 0 else 0
    if ratio >= 1.0:
        return "★高機率達標(建議優先核對)"
    if ratio >= 0.90:
        return "⚠️接近門檻邊緣(請核對實際碼)"
    return "有獎金但預估未達門檻"


def _copy_row_style(ws, src_row: int, dst_row: int, max_col: int) -> None:
    if ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(1, max_col + 1):
        src_c = ws.cell(src_row, c)
        dst_c = ws.cell(dst_row, c)
        if src_c.has_style:
            dst_c.font = copy(src_c.font)
            dst_c.fill = copy(src_c.fill)
            dst_c.border = copy(src_c.border)
            dst_c.alignment = copy(src_c.alignment)
            dst_c.number_format = src_c.number_format


def get_round_prize_list(round_id: int, phone_slots_taken: int, total_slots: int = 10) -> List[int]:
    """依該輪手機佔用名額動態計算前 10 名剩餘名額之現金+基金獎勵清單（尾端以最低獎金 $4,000 遞補）"""
    ladder = ROUND_PRIZE_LADDERS.get(round_id, ROUND_PRIZE_LADDERS[1])
    cash_slots = max(0, total_slots - int(phone_slots_taken))
    return [ladder[i] if i < len(ladder) else ladder[-1] for i in range(cash_slots)]


# ==============================================================================
# 3. 同步 ending_chips.csv（統一日期格式、去重、防舊列回生、保留既有填寫與手動加分）
# ==============================================================================
def sync_ending_chips_from_records(folder: Path, excl_ids: Set[str]) -> pd.DataFrame:
    chips_path = folder / "ending_chips.csv"
    double_ext_path = folder / "ending_chips.csv.csv"
    if not chips_path.exists() and double_ext_path.exists():
        shutil.move(str(double_ext_path), str(chips_path))
        print("[自動修復] 偵測到重複副檔名 ending_chips.csv.csv，已自動更正為 ending_chips.csv")

    if not chips_path.exists() and (folder / "絕地求生挑戰賽_Python自動戰報.xlsx").exists():
        print("[ERROR] 資料夾內找不到 ending_chips.csv（可能被誤移至備份資料夾，或檔名多了括號/數字）！")
        print("        為防止自動產生空白表把全體玩家單場積分洗成 0 分，已中止執行。請放回正確的 ending_chips.csv。")
        sys.exit(1)

    cols = [
        "所屬營業日", "賽事日期時間", "賽事名稱", "會員編號", "會員姓名",
        "實際結束計分牌", "手動加分", "加分原因", "當輪達標門檻",
        "基本獎金", "獎金反推預估碼", "系統初篩建議",
    ]

    existing_df = pd.DataFrame(columns=cols)
    saved_map: Dict[Tuple[str, str, str, str], Tuple] = {}
    existing_keys: Set[Tuple[str, str, str, str]] = set()
    skipped_deleted = 0

    if chips_path.exists():
        try:
            existing_df = pd.read_csv(chips_path, encoding="utf-8-sig")
        except Exception:
            existing_df = pd.read_csv(chips_path, encoding="cp950", errors="ignore")

        for c in cols:
            if c not in existing_df.columns:
                existing_df[c] = ""

        filled_pos = (pd.to_numeric(existing_df["實際結束計分牌"], errors="coerce").fillna(0) > 0).sum()
        if len(existing_df) >= 50 and filled_pos == 0 and (folder / "絕地求生挑戰賽_Python自動戰報.xlsx").exists():
            print(f"[ERROR] 目前的 ending_chips.csv 共有 {len(existing_df)} 筆紀錄，但「實際結束計分牌」全部是空白！")
            print("        這通常是先前找不到原檔而自動產生的空白表（會導致只剩滿場加碼，例如陳家興變成 11.0 分）。")
            print("        為保護戰報分數，已中止執行！請用已填寫計分牌的 ending_chips.csv 覆蓋後再試。")
            sys.exit(1)

        dedup_rows = []
        for _, r in existing_df.iterrows():
            biz = to_biz_date(r.get("所屬營業日", "")) or to_biz_date(r.get("賽事日期時間", ""))
            ev = str(r.get("賽事名稱", "")).strip()
            mid = normalize_id(r.get("會員編號", ""))
            pname = str(r.get("會員姓名", "")).strip()
            if not biz or not ev or not pname:
                continue

            key4 = (biz, ev, mid, pname)
            if key4 in DELETED_CHIP_KEYS:
                skipped_deleted += 1
                continue

            if key4 in existing_keys:
                old_c, old_b, old_rs = saved_map[key4]
                new_c = r.get("實際結束計分牌", "")
                new_b = r.get("手動加分", "")
                new_rs = r.get("加分原因", "")
                saved_map[key4] = (
                    new_c if (pd.isna(old_c) or str(old_c).strip() == "") and not (pd.isna(new_c) or str(new_c).strip() == "") else old_c,
                    new_b if (pd.isna(old_b) or str(old_b).strip() == "") and not (pd.isna(new_b) or str(new_b).strip() == "") else old_b,
                    new_rs if (pd.isna(old_rs) or str(old_rs).strip() == "") and not (pd.isna(new_rs) or str(new_rs).strip() == "") else old_rs,
                )
                continue

            existing_keys.add(key4)
            row_dict = {c: r.get(c, "") for c in cols}
            row_dict["所屬營業日"] = biz
            row_dict["會員編號"] = mid
            row_dict["賽事名稱"] = ev
            row_dict["會員姓名"] = pname

            r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), ROUNDS[0])
            thr = event_threshold(ev, r_cfg["multiplier"], strict_gt_start=r_cfg.get("strict_gt_start", False))
            prize = _safe_float(row_dict.get("基本獎金", 0), 0.0)
            row_dict["當輪達標門檻"] = thr
            row_dict["獎金反推預估碼"] = int(round(prize * PRIZE_TO_CHIP_RATIO)) if prize > 0 else 0

            cur_sug = str(row_dict.get("系統初篩建議", "") or "").strip()
            if not cur_sug or cur_sug.lower() == "nan" or cur_sug == "待填結束碼":
                row_dict["系統初篩建議"] = classify_suggestion(mid, prize, thr, excl_ids)

            saved_map[key4] = (
                row_dict.get("實際結束計分牌", ""),
                row_dict.get("手動加分", ""),
                row_dict.get("加分原因", ""),
            )
            dedup_rows.append(row_dict)

        existing_df = pd.DataFrame(dedup_rows, columns=cols)

    rec_files = sorted(folder.glob("member-tournament-records_*.csv"))
    new_rows = []
    seen_rec: Set[Tuple[str, str, str, str]] = set()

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
            if key4 in DELETED_CHIP_KEYS:
                continue
            if key4 in existing_keys or key4 in seen_rec:
                continue
            seen_rec.add(key4)

            r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), ROUNDS[0])
            thr = event_threshold(ev, r_cfg["multiplier"], strict_gt_start=r_cfg.get("strict_gt_start", False))
            prize = _safe_float(r.get("獲獎金額", 0), 0.0)
            est = int(round(prize * PRIZE_TO_CHIP_RATIO)) if prize > 0 else 0
            sug = classify_suggestion(mid, prize, thr, excl_ids)

            new_rows.append({
                "所屬營業日": biz,
                "賽事日期時間": dt_raw,
                "賽事名稱": ev,
                "會員編號": mid,
                "會員姓名": pname,
                "實際結束計分牌": "",
                "手動加分": "",
                "加分原因": "",
                "當輪達標門檻": thr,
                "基本獎金": int(prize) if prize % 1 == 0 else prize,
                "獎金反推預估碼": est,
                "系統初篩建議": sug,
            })

    if skipped_deleted:
        print(f"[排除回生] 已跳過 {skipped_deleted} 筆指定刪除的舊紀錄")

    if new_rows:
        print(f"[補齊] 新增 {len(new_rows)} 筆初始報名場次至 ending_chips.csv")
        out_df = pd.concat([existing_df[cols], pd.DataFrame(new_rows)], ignore_index=True)
    else:
        print("[同步] ending_chips.csv 已包含所有初始報名場次，無缺漏。")
        out_df = existing_df[cols].copy()

    for idx, r in out_df.iterrows():
        key4 = (
            to_biz_date(r.get("所屬營業日", "")),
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
    os.close(fd)
    try:
        out_df.to_csv(tmp_path, index=False, encoding="utf-8-sig")
        shutil.move(tmp_path, chips_path)
    except Exception:
        if Path(tmp_path).exists():
            Path(tmp_path).unlink()
        raise
    return out_df


# ==============================================================================
# 4. 依 ending_chips.csv 與流水帳重算（含自動擴充新營業日與新玩家）
# ==============================================================================
def load_records_fee_map(folder: Path) -> Dict[Tuple[str, str, str], float]:
    """保留舊版介面：彙總同場累計實收行政費"""
    _, fee_map_3, _, _ = load_records_detail_maps(folder)
    return fee_map_3


def load_records_detail_maps(folder: Path):
    """彙總同場累計實收行政費與總買入組數（僅對跨檔完全相同列去重，保留同分鐘多次重入）"""
    fee_map_4: Dict[Tuple[str, str, str, str], float] = {}
    fee_map_3: Dict[Tuple[str, str, str], float] = {}
    buyin_map_4: Dict[Tuple[str, str, str, str], int] = {}
    buyin_map_3: Dict[Tuple[str, str, str], int] = {}
    seen_file_row_counts: Dict[Tuple, int] = {}

    for f in sorted(folder.glob("member-tournament-records_*.csv")):
        try:
            df = pd.read_csv(f, encoding="utf-8-sig")
        except Exception:
            df = pd.read_csv(f, encoding="cp950", errors="ignore")
        if df.empty:
            continue
        local_counts: Dict[Tuple, int] = {}
        for _, r in df.iterrows():
            dt_raw = str(r.get("賽事日期時間", "")).strip()
            biz = to_biz_date(dt_raw)
            ev = str(r.get("賽事名稱", "")).strip()
            mid = normalize_id(r.get("會員編號", ""))
            pname = str(r.get("會員姓名", "")).strip()
            reg_time = str(r.get("報名時間", "")).strip()
            etype = str(r.get("入桌類型", "")).strip()
            if not biz or not ev or not pname:
                continue
            base_sig = (dt_raw, ev, mid, pname, reg_time, etype)
            local_counts[base_sig] = local_counts.get(base_sig, 0) + 1
            occ_idx = local_counts[base_sig]
            if occ_idx <= seen_file_row_counts.get(base_sig, 0):
                continue

            fee = _safe_float(r.get("實收行政費", 0), 0.0)
            grp_cnt = max(1, int(_safe_float(r.get("報名組數", 1), 1.0)))
            if mid:
                k4 = (biz, ev, mid, pname)
                fee_map_4[k4] = fee_map_4.get(k4, 0.0) + fee
                buyin_map_4[k4] = buyin_map_4.get(k4, 0) + grp_cnt
            k3 = (biz, ev, pname)
            fee_map_3[k3] = fee_map_3.get(k3, 0.0) + fee
            buyin_map_3[k3] = buyin_map_3.get(k3, 0) + grp_cnt

        for sig_k, cnt_v in local_counts.items():
            seen_file_row_counts[sig_k] = max(seen_file_row_counts.get(sig_k, 0), cnt_v)

    return fee_map_4, fee_map_3, buyin_map_4, buyin_map_3


def recalculate_workbook_from_chips(xlsx_path: Path, folder: Path, chips_df: pd.DataFrame, excl_ids: Set[str]) -> None:
    if not xlsx_path.exists():
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "3_全期單場去重明細" not in wb.sheetnames or "4_每日營業日彙總" not in wb.sheetnames:
        return

    ws3 = wb["3_全期單場去重明細"]
    h3 = [str(ws3.cell(3, c).value or "").strip() for c in range(1, ws3.max_column + 1)]
    idx3 = {name: i + 1 for i, name in enumerate(h3)}

    ws5 = wb["5_每日公告排行榜"] if "5_每日公告排行榜" in wb.sheetnames else None
    h5 = [str(ws5.cell(3, c).value or "").strip() for c in range(1, ws5.max_column + 1)] if ws5 else []
    idx5 = {name: i + 1 for i, name in enumerate(h5)} if ws5 else {}

    mid_to_pid: Dict[str, str] = {}
    name_to_pid: Dict[str, str] = {}
    pid_to_hp: Dict[str, str] = {}
    pid_to_pf: Dict[str, str] = {}
    pid_to_name: Dict[str, str] = {}
    ws5_pids: Set[str] = set()
    max_ply_num = 0

    def _track_ply(pid_str: str):
        nonlocal max_ply_num
        m = re.fullmatch(r"PLY(\d+)", pid_str.upper())
        if m:
            max_ply_num = max(max_ply_num, int(m.group(1)))

    if ws5 and "系統歸戶編號" in idx5:
        for r in range(4, ws5.max_row + 1):
            pid = normalize_id(ws5.cell(r, idx5["系統歸戶編號"]).value)
            if not pid:
                continue
            ws5_pids.add(pid)
            _track_ply(pid)
            hp = normalize_id(ws5.cell(r, idx5["HyperPoker ID"]).value) if "HyperPoker ID" in idx5 else ""
            pf = normalize_id(ws5.cell(r, idx5["Pokerfans ID"]).value) if "Pokerfans ID" in idx5 else ""
            nm = str(ws5.cell(r, idx5["會員姓名"]).value or "").strip()
            if hp:
                mid_to_pid[hp] = pid
                pid_to_hp[pid] = hp
            if pf:
                mid_to_pid[pf] = pid
                pid_to_pf[pid] = pf
            if nm:
                name_to_pid[nm] = pid
                pid_to_name[pid] = nm

    ws3_seen_4: Set[Tuple[str, str, str, str]] = set()
    ws3_seen_3: Set[Tuple[str, str, str]] = set()
    for r in range(4, ws3.max_row + 1):
        biz = to_biz_date(ws3.cell(r, idx3["所屬營業日"]).value)
        ev = str(ws3.cell(r, idx3["賽事名稱"]).value or "").strip()
        pid = normalize_id(ws3.cell(r, idx3["系統歸戶編號"]).value)
        mid = normalize_id(ws3.cell(r, idx3["原始會員編號"]).value if "原始會員編號" in idx3 else "")
        pname = str(ws3.cell(r, idx3["會員姓名"]).value or "").strip()
        if not biz or not pname:
            continue
        if pid:
            _track_ply(pid)
            if mid:
                mid_to_pid[mid] = pid
            if pname and pname not in name_to_pid:
                name_to_pid[pname] = pid
            pid_to_name.setdefault(pid, pname)
        ws3_seen_4.add((biz, ev, mid, pname))
        ws3_seen_3.add((biz, ev, pname))

    fee_map_4, fee_map_3, buyin_map_4, buyin_map_3 = load_records_detail_maps(folder)

    chip_map_4: Dict[Tuple[str, str, str, str], Optional[float]] = {}
    chip_map_3: Dict[Tuple[str, str, str], Optional[float]] = {}
    appended_ws3 = 0

    for _, r in chips_df.iterrows():
        biz = to_biz_date(r.get("所屬營業日", ""))
        ev = str(r.get("賽事名稱", "")).strip()
        mid = normalize_id(r.get("會員編號", ""))
        pname = str(r.get("會員姓名", "")).strip()
        if not biz or not ev or not pname:
            continue
        if (biz, ev, mid, pname) in DELETED_CHIP_KEYS:
            continue

        val = pd.to_numeric(r.get("實際結束計分牌"), errors="coerce")
        parsed_val = None if pd.isna(val) else float(val)
        if mid:
            chip_map_4[(biz, ev, mid, pname)] = parsed_val
        chip_map_3[(biz, ev, pname)] = parsed_val

        already_in_ws3 = ((biz, ev, mid, pname) in ws3_seen_4) if mid else ((biz, ev, pname) in ws3_seen_3)
        if not already_in_ws3 and (biz, ev, pname) not in ws3_seen_3:
            pid = (mid_to_pid.get(mid) if mid else None) or name_to_pid.get(pname)
            if not pid:
                max_ply_num += 1
                pid = f"PLY{max_ply_num:03d}"
            if mid:
                mid_to_pid[mid] = pid
                if mid.startswith("P") and mid != "PP":
                    pid_to_pf.setdefault(pid, mid)
                else:
                    pid_to_hp.setdefault(pid, mid)
            name_to_pid.setdefault(pname, pid)
            pid_to_name[pid] = pname

            tier = detect_tier(ev)
            r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), None)
            mult = r_cfg["multiplier"] if r_cfg else 1.33
            strict_gt = r_cfg.get("strict_gt_start", False) if r_cfg else False
            rname = r_cfg["name"] if r_cfg else "非活動期間"
            start_chips, _, _, _ = get_tier_rule(tier)
            _, thr = is_chips_passed(0.0, start_chips, mult, strict_gt_start=strict_gt)

            k4 = (biz, ev, mid, pname)
            k3 = (biz, ev, pname)
            if mid and k4 in fee_map_4:
                fee_val = fee_map_4[k4]
                buyin_cnt = buyin_map_4.get(k4, 1)
            elif k3 in fee_map_3:
                fee_val = fee_map_3[k3]
                buyin_cnt = buyin_map_3.get(k3, 1)
            else:
                fee_val = 0.0 if mid in excl_ids else float(DEFAULT_ADMIN_FEE.get(tier, 200))
                buyin_cnt = 1

            c_init = 0.0 if parsed_val is None else parsed_val
            new_r = ws3.max_row + 1
            if ws3.max_row >= 4:
                _copy_row_style(ws3, ws3.max_row, new_r, len(h3))
            ws3.cell(new_r, idx3["所屬營業日"], datetime.strptime(biz, "%Y-%m-%d"))
            if "所屬輪次" in idx3:
                ws3.cell(new_r, idx3["所屬輪次"], rname)
            ws3.cell(new_r, idx3["賽事名稱"], ev)
            if "參賽級別" in idx3:
                ws3.cell(new_r, idx3["參賽級別"], tier)
            ws3.cell(new_r, idx3["系統歸戶編號"], pid)
            if "原始會員編號" in idx3:
                ws3.cell(new_r, idx3["原始會員編號"], mid if mid else "-")
            ws3.cell(new_r, idx3["會員姓名"], pname)
            if "同場總買入組數" in idx3:
                ws3.cell(new_r, idx3["同場總買入組數"], buyin_cnt)
            if "同場累計行政費" in idx3:
                ws3.cell(new_r, idx3["同場累計行政費"], int(fee_val) if fee_val % 1 == 0 else fee_val)
            if "標準起始碼" in idx3:
                ws3.cell(new_r, idx3["標準起始碼"], start_chips)
            if "當輪達標倍數" in idx3:
                ws3.cell(new_r, idx3["當輪達標倍數"], mult)
            if "當輪達標門檻" in idx3:
                ws3.cell(new_r, idx3["當輪達標門檻"], thr)
            if "實際結束計分牌" in idx3:
                ws3.cell(new_r, idx3["實際結束計分牌"], int(c_init) if c_init % 1 == 0 else c_init)
            if "1%加成卡分" in idx3:
                ws3.cell(new_r, idx3["1%加成卡分"], 0)

            ws3_seen_4.add(k4)
            ws3_seen_3.add(k3)
            appended_ws3 += 1

    if appended_ws3 > 0:
        print(f"[戰報擴充] 已自動寫入 {appended_ws3} 筆新場次至 3_全期單場去重明細")

    daily_agg: Dict[Tuple[str, str], dict] = {}
    non_excl_pids: Set[str] = set()

    for r in range(4, ws3.max_row + 1):
        biz = to_biz_date(ws3.cell(r, idx3["所屬營業日"]).value)
        ev = str(ws3.cell(r, idx3["賽事名稱"]).value or "").strip()
        pid = normalize_id(ws3.cell(r, idx3["系統歸戶編號"]).value)
        mid = normalize_id(ws3.cell(r, idx3["原始會員編號"]).value if "原始會員編號" in idx3 else "")
        pname = str(ws3.cell(r, idx3["會員姓名"]).value or "").strip()
        if not biz or not pname or not pid:
            continue

        r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), None)
        mult = r_cfg["multiplier"] if r_cfg else 1.33
        strict_gt = r_cfg.get("strict_gt_start", False) if r_cfg else False
        rname = r_cfg["name"] if r_cfg else "非活動期間"

        tier = detect_tier(ev, ws3.cell(r, idx3["參賽級別"]).value if "參賽級別" in idx3 else None)
        start_chips, tier_base_pt, _, _ = get_tier_rule(tier)

        key4 = (biz, ev, mid, pname)
        key3 = (biz, ev, pname)
        if mid and key4 in chip_map_4:
            chips = 0.0 if chip_map_4[key4] is None else chip_map_4[key4]
            if "實際結束計分牌" in idx3:
                ws3.cell(r, idx3["實際結束計分牌"], int(chips) if chips % 1 == 0 else chips)
        elif key3 in chip_map_3:
            chips = 0.0 if chip_map_3[key3] is None else chip_map_3[key3]
            if "實際結束計分牌" in idx3:
                ws3.cell(r, idx3["實際結束計分牌"], int(chips) if chips % 1 == 0 else chips)
        else:
            chips = _safe_float(ws3.cell(r, idx3["實際結束計分牌"]).value, 0.0)

        passed, thr = is_chips_passed(chips, start_chips, mult, strict_gt_start=strict_gt)

        fee_sheet = _safe_float(ws3.cell(r, idx3["同場累計行政費"]).value, 0.0) if "同場累計行政費" in idx3 else 0.0
        if mid and key4 in fee_map_4:
            fee = fee_map_4[key4]
        elif not mid and key3 in fee_map_3:
            fee = fee_map_3[key3]
        else:
            fee = fee_sheet

        if "所屬輪次" in idx3:
            ws3.cell(r, idx3["所屬輪次"], rname)
        if "標準起始碼" in idx3:
            ws3.cell(r, idx3["標準起始碼"], start_chips)
        if "當輪達標倍數" in idx3:
            ws3.cell(r, idx3["當輪達標倍數"], mult)
        if "當輪達標門檻" in idx3:
            ws3.cell(r, idx3["當輪達標門檻"], thr)

        is_excl = (mid in excl_ids) or (str(ws3.cell(r, idx3["過關判定"]).value or "").startswith("內部排除"))
        card_pt = _safe_float(ws3.cell(r, idx3["1%加成卡分"]).value, 0.0) if "1%加成卡分" in idx3 else 0.0

        if is_excl:
            status = "內部排除(0分)"
            base_pt = 0.0
            paid_event = False
            hint = "老闆/員工排除名單（0分）"
        elif fee <= 0:
            status = "未付行政費(0分)"
            base_pt = 0.0
            paid_event = False
            hint = "未付行政費（0分）"
        else:
            paid_event = True
            status = "達標" if passed else "未達"
            base_pt = tier_base_pt if passed else 0.0
            hint = "結束碼=0（請確認是否淘汰）" if chips <= 0 else "正常"

        if not is_excl:
            non_excl_pids.add(pid)
            pid_to_name[pid] = pname
            if mid:
                if mid.startswith("P") and mid != "PP":
                    pid_to_pf.setdefault(pid, mid)
                else:
                    pid_to_hp.setdefault(pid, mid)

        if "過關判定" in idx3:
            ws3.cell(r, idx3["過關判定"], status)
        if "單場基礎分" in idx3:
            ws3.cell(r, idx3["單場基礎分"], base_pt)
        if "防呆檢核提示" in idx3 and ws3.cell(r, idx3["防呆檢核提示"]).value is None:
            ws3.cell(r, idx3["防呆檢核提示"], hint)

        dkey = (biz, pid)
        if dkey not in daily_agg:
            daily_agg[dkey] = {
                "pname": pname,
                "rname": rname,
                "paid_cnt": 0,
                "pass_cnt": 0,
                "tiers": [],
                "base_sum": 0.0,
                "card_sum": 0.0,
                "excluded": is_excl,
            }
        agg = daily_agg[dkey]
        if paid_event:
            agg["paid_cnt"] += 1
            agg["tiers"].append(tier)
        if status == "達標":
            agg["pass_cnt"] += 1
        agg["base_sum"] = round(agg["base_sum"] + base_pt, 2)
        agg["card_sum"] = round(agg["card_sum"] + card_pt, 2)

    ws4 = wb["4_每日營業日彙總"]
    h4 = [str(ws4.cell(3, c).value or "").strip() for c in range(1, ws4.max_column + 1)]
    idx4 = {name: i + 1 for i, name in enumerate(h4)}

    ws4_seen: Set[Tuple[str, str]] = set()
    for r in range(4, ws4.max_row + 1):
        biz = to_biz_date(ws4.cell(r, idx4["所屬營業日"]).value)
        pid = normalize_id(ws4.cell(r, idx4["系統歸戶編號"]).value)
        if biz and pid:
            ws4_seen.add((biz, pid))

    appended_ws4 = 0
    for (biz, pid), agg in sorted(daily_agg.items()):
        if agg["excluded"]:
            continue
        if (biz, pid) not in ws4_seen:
            new_r4 = ws4.max_row + 1
            if ws4.max_row >= 4:
                _copy_row_style(ws4, ws4.max_row, new_r4, len(h4))
            ws4.cell(new_r4, idx4["所屬營業日"], datetime.strptime(biz, "%Y-%m-%d"))
            ws4.cell(new_r4, idx4["系統歸戶編號"], pid)
            if "會員姓名" in idx4:
                ws4.cell(new_r4, idx4["會員姓名"], agg["pname"])
            if "所屬輪次" in idx4:
                ws4.cell(new_r4, idx4["所屬輪次"], agg["rname"])
            ws4_seen.add((biz, pid))
            appended_ws4 += 1

    if appended_ws4 > 0:
        print(f"[戰報擴充] 已自動新增 {appended_ws4} 筆營業日彙總至 4_每日營業日彙總")

    for r in range(4, ws4.max_row + 1):
        biz = to_biz_date(ws4.cell(r, idx4["所屬營業日"]).value)
        pid = normalize_id(ws4.cell(r, idx4["系統歸戶編號"]).value)
        if not biz or not pid:
            continue
        dkey = (biz, pid)
        if dkey not in daily_agg:
            continue
        agg = daily_agg[dkey]
        paid_cnt = agg["paid_cnt"]
        pass_cnt = agg["pass_cnt"]
        base_sum = agg["base_sum"]
        card_sum = agg["card_sum"]

        if agg["excluded"] or paid_cnt <= 0 or not agg["tiers"]:
            min_tier = int(_safe_float(ws4.cell(r, idx4["當日最低級別"]).value, 3400.0))
            full_bonus = 0.0
        else:
            min_tier = min(agg["tiers"])
            _, _, full_cnt, tier_full_bonus = get_tier_rule(min_tier)
            full_bonus = tier_full_bonus if paid_cnt >= full_cnt else 0.0

        total_day = round(base_sum + card_sum + full_bonus, 2)

        if "所屬輪次" in idx4:
            ws4.cell(r, idx4["所屬輪次"], agg["rname"])
        if "當日付費場次數" in idx4:
            ws4.cell(r, idx4["當日付費場次數"], paid_cnt)
        if "當日過線場次數" in idx4:
            ws4.cell(r, idx4["當日過線場次數"], pass_cnt)
        if "當日最低級別" in idx4:
            ws4.cell(r, idx4["當日最低級別"], min_tier)
        if "單場基礎分小計" in idx4:
            ws4.cell(r, idx4["單場基礎分小計"], base_sum)
        if "1%加成卡小計" in idx4:
            ws4.cell(r, idx4["1%加成卡小計"], card_sum)
        if "當日滿場加碼分" in idx4:
            ws4.cell(r, idx4["當日滿場加碼分"], full_bonus)
        if "當日營業日實得總分" in idx4:
            ws4.cell(r, idx4["當日營業日實得總分"], total_day)

    if ws5 and "系統歸戶編號" in idx5:
        new_pids = sorted(non_excl_pids - ws5_pids)
        for pid in new_pids:
            new_r5 = ws5.max_row + 1
            if ws5.max_row >= 4:
                _copy_row_style(ws5, ws5.max_row, new_r5, len(h5))
            ws5.cell(new_r5, idx5["目前排名"], new_r5 - 3)
            ws5.cell(new_r5, idx5["系統歸戶編號"], pid)
            if "HyperPoker ID" in idx5:
                ws5.cell(new_r5, idx5["HyperPoker ID"], pid_to_hp.get(pid, "-"))
            if "Pokerfans ID" in idx5:
                ws5.cell(new_r5, idx5["Pokerfans ID"], pid_to_pf.get(pid, "-"))
            if "會員姓名" in idx5:
                ws5.cell(new_r5, idx5["會員姓名"], pid_to_name.get(pid, pid))
            for zcol in ("本輪參賽場次", "三輪參賽場次", "上輪10%保留分", "本輪實得積分", "本輪核銷扣分", "本輪目前淨積分", "全季原始總積分", "本輪已領手機"):
                if zcol in idx5:
                    ws5.cell(new_r5, idx5[zcol], 0)
            ws5_pids.add(pid)
        if new_pids:
            print(f"[戰報擴充] 已自動註冊 {len(new_pids)} 位新玩家至 5_每日公告排行榜：{new_pids}")

    wb.save(xlsx_path)


# ==============================================================================
# 5. 領機判定、輪末扣 100 分後超過 50 分保留 10%、同分高階場次比序
# ==============================================================================
def load_phone_claims(folder: Path) -> pd.DataFrame:
    path = folder / "phone_claims.csv"
    cols = [
        "round_id", "player_id", "player_name", "claimed",
        "claim_date", "deduct_on_round_end", "photo_file", "note",
    ]
    if not path.exists():
        return pd.DataFrame(columns=cols)
    try:
        df = pd.read_csv(path, encoding="utf-8-sig")
    except Exception:
        df = pd.read_csv(path, encoding="cp950", errors="ignore")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df["round_id"] = pd.to_numeric(df["round_id"], errors="coerce").fillna(0).astype(int)
    df["claimed"] = pd.to_numeric(df["claimed"], errors="coerce").fillna(0).astype(int)
    df["deduct_on_round_end"] = pd.to_numeric(df["deduct_on_round_end"], errors="coerce").fillna(0).astype(int)
    return df


def resolve_round_claims(
    claims_df: pd.DataFrame,
    round_id: int,
    effective_quota: int,
    id_to_pid: Dict[str, str],
    name_to_pid: Dict[str, str],
) -> List[dict]:
    """解析 phone_claims.csv 中人工登記之領機紀錄（供首輪核銷或次/三輪上傳得主照片使用）"""
    if claims_df is None or claims_df.empty:
        return []
    sub = claims_df[(claims_df["round_id"] == round_id) & (claims_df["claimed"] == 1)]
    resolved = []
    seen_pids: Set[str] = set()
    for _, r in sub.iterrows():
        raw_id = normalize_id(r.get("player_id", ""))
        raw_nm = str(r.get("player_name", "") or "").strip()
        pid = ""
        if raw_id:
            pid = id_to_pid.get(raw_id, raw_id if raw_id.startswith("PLY") else "")
        if not pid and raw_nm:
            pid = name_to_pid.get(raw_nm, "")
        if not pid or pid in seen_pids:
            continue
        seen_pids.add(pid)
        photo_raw = str(r.get("photo_file", "") or "").strip()
        if photo_raw.lower() == "nan":
            photo_raw = ""
        c_date = to_biz_date(r.get("claim_date", "")) or str(r.get("claim_date", "") or "").strip()
        if c_date.lower() == "nan":
            c_date = ""
        resolved.append({
            "pid": pid,
            "player_name": raw_nm,
            "claim_date": c_date,
            "deduct_on_round_end": int(r.get("deduct_on_round_end", 0)),
            "photo_file": photo_raw,
            "note": str(r.get("note", "") or "").strip(),
        })
        if len(resolved) >= effective_quota:
            break
    return resolved


def get_period_tier_counts(
    xlsx_path: Path,
    pids: Set[str],
    start_date: str,
    end_date: Optional[str] = None,
) -> Dict[str, Dict[int, int]]:
    """統計指定期間內各玩家之各級別有效付費場次數，供同分比序（21500 -> 11000 -> 6600 -> 3400 -> 1200）"""
    tier_counts: Dict[str, Dict[int, int]] = {
        pid: {21500: 0, 11000: 0, 6600: 0, 3400: 0, 1200: 0}
        for pid in pids
    }
    if xlsx_path.exists():
        try:
            df3 = pd.read_excel(xlsx_path, sheet_name="3_全期單場去重明細", header=2)
            for _, r in df3.iterrows():
                pid = normalize_id(r.get("系統歸戶編號", ""))
                if pid not in tier_counts:
                    continue
                biz = to_biz_date(r.get("所屬營業日", ""))
                if not biz or biz < start_date:
                    continue
                if end_date and biz > end_date:
                    continue
                status = str(r.get("過關判定", "") or "").strip()
                if status.startswith("內部排除") or status.startswith("未付行政費"):
                    continue
                ev = str(r.get("賽事名稱", "") or "").strip()
                t = detect_tier(ev, r.get("參賽級別"))
                tier_counts[pid][t] = tier_counts[pid].get(t, 0) + 1
        except Exception:
            pass
    return tier_counts


def get_season_tier_counts(xlsx_path: Path, pids: Set[str], cutoff_date: Optional[str] = None) -> Dict[str, Dict[int, int]]:
    return get_period_tier_counts(xlsx_path, pids, start_date=ROUNDS[0]["start_date"], end_date=cutoff_date)


def settle_round_end(
    round_scores: Dict[str, float],
    claims_df: pd.DataFrame,
    round_id: int,
    is_round_end: bool,
    resolved_claims: Optional[List[dict]] = None,
) -> Tuple[Dict[str, float], Dict[str, float]]:
    deductions: Dict[str, float] = {}
    carryovers: Dict[str, float] = {}

    claim_map: Dict[str, dict] = {}
    if resolved_claims is not None:
        for item in resolved_claims:
            claim_map[item["pid"]] = item
    elif claims_df is not None and not claims_df.empty:
        sub = claims_df[(claims_df["round_id"] == round_id) & (claims_df["claimed"] == 1)]
        for _, r in sub.iterrows():
            pid = normalize_id(r.get("player_id", ""))
            if pid and pid not in claim_map:
                claim_map[pid] = {"pid": pid, "deduct_on_round_end": int(r.get("deduct_on_round_end", 0))}

    for pid, raw_score in round_scores.items():
        c_info = claim_map.get(pid)
        if c_info:
            wait_end = int(c_info.get("deduct_on_round_end", 0)) == 1
            deduct_now = PHONE_DEDUCTION if (not wait_end or is_round_end) else 0.0
            total_round_deduct = PHONE_DEDUCTION
        else:
            deduct_now = 0.0
            total_round_deduct = 0.0

        deductions[pid] = round(deduct_now, 2)
        after_full_deduct = round(raw_score - total_round_deduct, 2)
        # 確認規則：每輪都須扣完 100 分後，再去看有沒有「超過 50 分」，有超過才保留 10% 進下一輪
        carryovers[pid] = (
            round(after_full_deduct * CARRYOVER_RATE, 2)
            if (is_round_end and after_full_deduct > CARRYOVER_THRESHOLD)
            else 0.0
        )
    return deductions, carryovers


def compute_season_champion(
    xlsx_path: Path,
    season_totals: Dict[str, float],
    name_map: Dict[str, str],
    cutoff_date: Optional[str] = None,
) -> Optional[dict]:
    """依全季原始總積分排序，同分時比高階場次（21500 -> 11000 -> 6600 -> 3400 -> 1200）"""
    if not season_totals:
        return None
    tier_counts = get_season_tier_counts(xlsx_path, set(season_totals.keys()), cutoff_date=cutoff_date)
    ranked = sorted(
        season_totals.items(),
        key=lambda item: (
            item[1],
            tier_counts[item[0]].get(21500, 0),
            tier_counts[item[0]].get(11000, 0),
            tier_counts[item[0]].get(6600, 0),
            tier_counts[item[0]].get(3400, 0),
            tier_counts[item[0]].get(1200, 0),
        ),
        reverse=True,
    )
    top_pid, top_pts = ranked[0]
    return {
        "player_id": top_pid,
        "player_name": name_map.get(top_pid, top_pid),
        "season_raw_score": round(float(top_pts), 2),
        "tier_counts": tier_counts[top_pid],
    }


def sync_xlsx_milestones(
    xlsx_path: Path,
    board_df: pd.DataFrame,
    active_round_name: str = "首輪",
    cutoff_date: str = "",
):
    if not xlsx_path.exists() or board_df.empty or "系統歸戶編號" not in board_df.columns:
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "5_每日公告排行榜" not in wb.sheetnames:
        return
    ws = wb["5_每日公告排行榜"]

    if cutoff_date:
        ws.cell(1, 1, f"撲洛德州撲克競技俱樂部｜《絕地求生挑戰賽》{active_round_name}官方積分排行榜（截至：{cutoff_date}）")

    headers = [str(ws.cell(3, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    if "系統歸戶編號" not in headers:
        return
    col_map = {h: i + 1 for i, h in enumerate(headers) if h}
    cur_max = ws.max_column
    for nc in ("所屬輪次", "達標50分日期", "達標100分日期"):
        if nc not in col_map:
            cur_max += 1
            col_map[nc] = cur_max
            ws.cell(3, cur_max, nc)

    sorted_df = board_df.sort_values("目前排名", ascending=True).reset_index(drop=True)
    for idx_i, row in sorted_df.iterrows():
        r = 4 + idx_i
        if r > ws.max_row and ws.max_row >= 4:
            _copy_row_style(ws, ws.max_row, r, cur_max)

        def _set(cname: str, val):
            if cname in col_map:
                ws.cell(r, col_map[cname], val)

        _set("目前排名", int(row.get("目前排名", idx_i + 1)))
        _set("系統歸戶編號", str(row.get("系統歸戶編號", "")).strip())
        _set("HyperPoker ID", str(row.get("HyperPoker ID", "-") or "-").strip())
        _set("Pokerfans ID", str(row.get("Pokerfans ID", "-") or "-").strip())
        _set("會員姓名", str(row.get("會員姓名", "")).strip())
        _set("本輪參賽場次", int(_safe_float(row.get("本輪參賽場次", 0), 0.0)))
        _set("三輪參賽場次", int(_safe_float(row.get("三輪參賽場次", 0), 0.0)))
        _set("上輪10%保留分", round(_safe_float(row.get("上輪10%保留分", 0), 0.0), 2))
        _set("本輪實得積分", round(_safe_float(row.get("本輪實得積分", 0), 0.0), 2))
        _set("本輪核銷扣分", round(_safe_float(row.get("本輪核銷扣分", 0), 0.0), 2))
        _set("本輪目前淨積分", round(_safe_float(row.get("本輪目前淨積分", 0), 0.0), 2))
        _set("全季原始總積分", round(_safe_float(row.get("全季原始總積分", 0), 0.0), 2))
        _set("本輪已領手機", int(_safe_float(row.get("本輪已領手機", 0), 0.0)))
        _set("衝刺狀態提示", str(row.get("衝刺狀態提示", "") or ""))
        _set("所屬輪次", str(row.get("所屬輪次", active_round_name) or active_round_name))
        d50 = row.get("達標50分日期", "")
        d100 = row.get("達標100分日期", "")
        _set("達標50分日期", None if pd.isna(d50) or str(d50).strip() == "" else str(d50).strip())
        _set("達標100分日期", None if pd.isna(d100) or str(d100).strip() == "" else str(d100).strip())

    wb.save(xlsx_path)


# ==============================================================================
# 6. 主流程
# ==============================================================================
def run_scoring(folder: Path, cutoff_date: Optional[str] = None):
    xlsx_path = folder / "絕地求生挑戰賽_Python自動戰報.xlsx"
    board_path = folder / "絕地求生_每日公告排行榜.csv"

    excl_ids = load_exclusion_ids(xlsx_path)
    print(f"[排除名單] 共載入 {len(excl_ids)} 個內部帳號：{sorted(excl_ids)}")

    chips_df = sync_ending_chips_from_records(folder, excl_ids)
    claims_df = load_phone_claims(folder)

    if not xlsx_path.exists():
        print(f"[警告] 找不到 {xlsx_path}")
        return

    recalculate_workbook_from_chips(xlsx_path, folder, chips_df, excl_ids)

    df_daily = pd.read_excel(xlsx_path, sheet_name="4_每日營業日彙總", header=2)
    df_daily["營業日"] = pd.to_datetime(df_daily["所屬營業日"], errors="coerce").dt.strftime("%Y-%m-%d")
    df_daily = df_daily.dropna(subset=["營業日"]).copy()
    if cutoff_date:
        df_daily = df_daily[df_daily["營業日"] <= cutoff_date].copy()

    s5_meta: Dict[str, dict] = {}
    id_to_pid: Dict[str, str] = {}
    name_to_pid: Dict[str, str] = {}
    try:
        df5_base = pd.read_excel(xlsx_path, sheet_name="5_每日公告排行榜", header=2)
        for _, r5 in df5_base.iterrows():
            p5 = normalize_id(r5.get("系統歸戶編號", ""))
            if not p5:
                continue
            hp_raw = str(r5.get("HyperPoker ID", "-") or "-").strip()
            pf_raw = str(r5.get("Pokerfans ID", "-") or "-").strip()
            if hp_raw.lower() == "nan" or not hp_raw:
                hp_raw = "-"
            if pf_raw.lower() == "nan" or not pf_raw:
                pf_raw = "-"
            if re.fullmatch(r"\d+\.0+", hp_raw):
                hp_raw = hp_raw.split(".")[0]
            if re.fullmatch(r"\d+\.0+", pf_raw):
                pf_raw = pf_raw.split(".")[0]
            nm = str(r5.get("會員姓名", p5) or p5).strip()
            s5_meta[p5] = {"HyperPoker ID": hp_raw, "Pokerfans ID": pf_raw, "會員姓名": nm}
            id_to_pid[p5] = p5
            if normalize_id(hp_raw):
                id_to_pid[normalize_id(hp_raw)] = p5
            if normalize_id(pf_raw):
                id_to_pid[normalize_id(pf_raw)] = p5
            if nm:
                name_to_pid[nm] = p5
    except Exception:
        pass

    chips_df["營業日"] = chips_df["所屬營業日"].apply(to_biz_date)
    chips_df["mb"] = pd.to_numeric(chips_df["手動加分"], errors="coerce").fillna(0.0)
    bonus_by_day_name = chips_df.groupby(["營業日", "會員姓名"])["mb"].sum().to_dict()

    latest_date = cutoff_date or (df_daily["營業日"].max() if not df_daily.empty else ROUNDS[0]["start_date"])
    sync_ts = f"{latest_date}（同步：{dt_mod.datetime.now().strftime('%H:%M')}）"

    prev_carryover: Dict[str, float] = {}
    season_raw_totals: Dict[str, float] = {p: 0.0 for p in s5_meta}
    season_cum_games: Dict[str, int] = {p: 0 for p in s5_meta}
    all_name_map: Dict[str, str] = {p: info["會員姓名"] for p, info in s5_meta.items()}

    latest_board = pd.DataFrame()
    active_round_id = 1
    active_round_name = "首輪"
    active_winners_payload: List[dict] = []
    rounds_history_payload: List[dict] = []

    for r_cfg in ROUNDS:
        rid, rname = r_cfg["round_id"], r_cfg["name"]
        s_date, e_date = r_cfg["start_date"], r_cfg["end_date"]
        base_quota = int(r_cfg["phone_quota"])
        effective_quota = base_quota  # 取消跨輪順延，每輪獨立名額（2 / 3 / 4），空缺直接由當輪前10名獎金遞補
        strict_gt = bool(r_cfg.get("strict_gt_start", False))
        award_mode = str(r_cfg.get("award_mode", "first_to_100"))

        r_df = df_daily[(df_daily["營業日"] >= s_date) & (df_daily["營業日"] <= e_date)].sort_values(["營業日", "系統歸戶編號"])
        has_started = bool(latest_date >= s_date)
        is_round_end = bool(latest_date >= e_date)
        round_status = "completed" if is_round_end else ("active" if has_started else "upcoming")

        if not has_started:
            preview_prizes = get_round_prize_list(rid, effective_quota, total_slots=10)
            rounds_history_payload.append({
                "round_id": rid,
                "name": rname,
                "start_date": s_date,
                "end_date": e_date,
                "multiplier": r_cfg["multiplier"],
                "strict_gt_start": strict_gt,
                "award_mode": award_mode,
                "base_phone_quota": base_quota,
                "rollover_in": 0,
                "effective_phone_quota": effective_quota,
                "phones_claimed_count": 0,
                "status": "upcoming",
                "default_prize_ladder": ROUND_PRIZE_LADDERS.get(rid, []),
                "preview_prizes_if_phones_full": preview_prizes,
                "leaderboard": [],
                "qualified_50": [],
                "winners": [],
            })
            continue

        active_round_id = rid
        active_round_name = rname

        players = sorted(
            set(r_df["系統歸戶編號"].dropna().astype(str).map(normalize_id))
            | set(prev_carryover.keys())
            | set(s5_meta.keys())
            - {""}
        )
        name_map = dict(all_name_map)
        if not r_df.empty:
            for _, rr in r_df.iterrows():
                pp = normalize_id(rr.get("系統歸戶編號", ""))
                nn = str(rr.get("會員姓名", "") or "").strip()
                if pp and nn:
                    name_map[pp] = nn
                    name_to_pid.setdefault(nn, pp)
        all_name_map.update(name_map)

        round_end_clip = min(latest_date, e_date)
        round_tier_counts = get_period_tier_counts(xlsx_path, set(players), start_date=s_date, end_date=round_end_clip)

        cum_scores = {p: float(prev_carryover.get(p, 0.0)) for p in players}
        base_scores = {p: 0.0 for p in players}
        round_games = {p: 0 for p in players}
        reach_50 = {p: (s_date if cum_scores[p] >= 50.0 else "") for p in players}
        reach_50_pts = {p: (cum_scores[p] if cum_scores[p] >= 50.0 else 0.0) for p in players}
        threshold_100_check = (lambda sc: sc > 100.0) if award_mode in ("top_n_gt_100_end", "top3_gt_100_end") else (lambda sc: sc >= 100.0)
        reach_100 = {p: (s_date if threshold_100_check(cum_scores[p]) else "") for p in players}

        applied_mb: Set[Tuple[str, str]] = set()
        for d, grp in r_df.groupby("營業日", sort=True):
            for _, row in grp.iterrows():
                p = normalize_id(row["系統歸戶編號"])
                if not p:
                    continue
                pname = str(row.get("會員姓名", "")).strip()
                pts = _safe_float(row.get("當日營業日實得總分", 0), 0.0)
                p_cnt = int(_safe_float(row.get("當日付費場次數", 0), 0.0))
                mb = 0.0
                if (d, pname) in bonus_by_day_name and (d, p) not in applied_mb:
                    mb = float(bonus_by_day_name[(d, pname)])
                    applied_mb.add((d, p))

                total_add = round(pts + mb, 2)
                round_games[p] = round_games.get(p, 0) + p_cnt
                season_cum_games[p] = season_cum_games.get(p, 0) + p_cnt
                base_scores[p] = round(base_scores.get(p, 0.0) + total_add, 2)
                cum_scores[p] = round(cum_scores.get(p, 0.0) + total_add, 2)
                season_raw_totals[p] = round(season_raw_totals.get(p, 0.0) + total_add, 2)

                if not reach_50[p] and cum_scores[p] >= 50.0:
                    reach_50[p] = d
                    reach_50_pts[p] = cum_scores[p]
                if not reach_100[p] and threshold_100_check(cum_scores[p]):
                    reach_100[p] = d

        manual_claims = resolve_round_claims(claims_df, rid, effective_quota, id_to_pid, name_to_pid)
        manual_claim_by_pid = {c["pid"]: c for c in manual_claims}

        def _round_tiebreak_key(pid_k: str, score_val: float):
            tc = round_tier_counts.get(pid_k, {})
            d100_str = reach_100.get(pid_k, "") or "9999-99-99"
            return (
                -round(score_val, 2),
                -tc.get(21500, 0),
                -tc.get(11000, 0),
                -tc.get(6600, 0),
                -tc.get(3400, 0),
                -tc.get(1200, 0),
                d100_str,
                -round_games.get(pid_k, 0),
                pid_k,
            )

        if award_mode in ("top_n_gt_100_end", "top3_gt_100_end"):
            gt100_sorted = sorted(
                [p for p in players if cum_scores.get(p, 0.0) > 100.0],
                key=lambda p: _round_tiebreak_key(p, cum_scores.get(p, 0.0)),
            )
            provisional_phone_pids = gt100_sorted[:effective_quota]
            if is_round_end:
                resolved_claims = []
                for p_win in provisional_phone_pids:
                    mc = manual_claim_by_pid.get(p_win, {})
                    resolved_claims.append({
                        "pid": p_win,
                        "player_name": name_map.get(p_win, p_win),
                        "claim_date": mc.get("claim_date") or e_date,
                        "deduct_on_round_end": 0,
                        "photo_file": mc.get("photo_file", ""),
                        "note": mc.get("note", f"{rname}結算破百前{effective_quota}名"),
                    })
            else:
                # 次輪／三輪於最後一天才正式核銷最高前N名（次輪前3、三輪前4）並扣100分，輪中不提前扣分
                resolved_claims = []
        else:
            resolved_claims = manual_claims
            provisional_phone_pids = [c["pid"] for c in resolved_claims]

        claim_order_map = {item["pid"]: idx_c + 1 for idx_c, item in enumerate(resolved_claims)}
        provisional_set = set(provisional_phone_pids)

        deductions, next_carryover = settle_round_end(
            cum_scores, claims_df, rid, is_round_end, resolved_claims=resolved_claims
        )

        raw_rows = []
        for p in players:
            raw_round = round(cum_scores.get(p, 0.0), 2)
            ded = deductions.get(p, 0.0)
            net = round(raw_round - ded, 2)
            claimed_flag = 1 if p in claim_order_map else 0
            meta = s5_meta.get(p, {"HyperPoker ID": "-", "Pokerfans ID": "-", "會員姓名": name_map.get(p, p)})

            if claimed_flag >= 1:
                if rid < 3:
                    if net > 50.0:
                        tip = f"📱 已獲本輪手機｜扣100分後超過50分（保留 {net * 0.10:.2f} 分進下輪）"
                    else:
                        need_more = round(50.0 - net, 2)
                        tip = f"📱 已獲本輪手機｜扣100分後需超過50分始保留（尚需超過 {need_more:.2f} 分）"
                else:
                    tip = "📱 已獲本輪手機｜持續衝刺季末總積分王"
            elif award_mode in ("top_n_gt_100_end", "top3_gt_100_end"):
                if p in provisional_set:
                    pos_idx = provisional_phone_pids.index(p) + 1
                    tip = f"📱 已破百暫居手機區第 {pos_idx} 位（守住最後一天前{effective_quota}名即得機）"
                elif net > 100.0:
                    cutoff_3rd = cum_scores.get(provisional_phone_pids[-1], 100.0) if provisional_phone_pids else 100.0
                    gap_top3 = max(0.0, round(cutoff_3rd - net, 2))
                    tip = f"🔥 已超過100分｜距目前前{effective_quota}名手機線差 {gap_top3:.2f} 分"
                elif net > 50.0:
                    tip = f"已超過50分保留門檻｜距超過100分搶機門檻尚需超過 {max(0.0, 100.0 - net):.2f} 分"
                else:
                    tip = f"距50分門檻差 {max(0.0, 50.0 - net):.2f} 分"
            else:
                if net >= 100.0:
                    tip = "🎉 已達標100分（請洽櫃檯核銷領手機）"
                else:
                    tip = f"距50分門檻差 {max(0.0, 50.0 - net):.2f} 分"

            raw_rows.append({
                "系統歸戶編號": p,
                "HyperPoker ID": meta.get("HyperPoker ID", "-"),
                "Pokerfans ID": meta.get("Pokerfans ID", "-"),
                "會員姓名": name_map.get(p, meta.get("會員姓名", p)),
                "本輪參賽場次": int(round_games.get(p, 0)),
                "三輪參賽場次": int(season_cum_games.get(p, 0)),
                "上輪10%保留分": round(prev_carryover.get(p, 0.0), 2),
                "本輪實得積分": round(base_scores.get(p, 0.0), 2),
                "本輪核銷扣分": ded,
                "本輪目前淨積分": net,
                "全季原始總積分": round(season_raw_totals.get(p, 0.0), 2),
                "本輪已領手機": claimed_flag,
                "衝刺狀態提示": tip,
                "所屬輪次": rname,
                "達標50分日期": reach_50.get(p, ""),
                "達標50分當日積分": round(reach_50_pts.get(p, 0.0), 2),
                "達標100分日期": reach_100.get(p, ""),
                "_claim_order": claim_order_map.get(p, 9999),
                "_raw_round": raw_round,
            })

        raw_rows.sort(
            key=lambda x: (
                0 if x["本輪已領手機"] >= 1 else 1,
                x["_claim_order"],
                *_round_tiebreak_key(x["系統歸戶編號"], x["本輪目前淨積分"]),
            )
        )

        phone_holder_pids = set(claim_order_map.keys()) if (award_mode == "first_to_100" or is_round_end or claim_order_map) else provisional_set
        cash_prizes = get_round_prize_list(rid, len(phone_holder_pids), total_slots=10)
        cash_cursor = 0
        final_rows = []
        for rank_idx, item in enumerate(raw_rows, 1):
            row_clean = {k: v for k, v in item.items() if not k.startswith("_")}
            row_clean["目前排名"] = rank_idx
            pid_cur = item["系統歸戶編號"]
            if item["本輪已領手機"] >= 1:
                prize_label = "📱 頭獎手機（已核銷）"
            elif pid_cur in phone_holder_pids:
                prize_label = f"📱 暫居手機資格（破百前{effective_quota}）"
            elif rank_idx <= 10 and cash_cursor < len(cash_prizes):
                amt = cash_prizes[cash_cursor]
                cash_cursor += 1
                if item["本輪目前淨積分"] > 0 or item["本輪參賽場次"] > 0:
                    prize_label = f"${amt:,}"
                else:
                    prize_label = f"預估 ${amt:,}（待參賽）"
            else:
                prize_label = "-"
            row_clean["本輪排行榜獎勵"] = prize_label
            row_clean["榜單更新時間"] = sync_ts
            final_rows.append(row_clean)

        col_order = [
            "目前排名", "系統歸戶編號", "HyperPoker ID", "Pokerfans ID", "會員姓名",
            "本輪參賽場次", "三輪參賽場次", "上輪10%保留分", "本輪實得積分",
            "本輪核銷扣分", "本輪目前淨積分", "全季原始總積分", "本輪已領手機",
            "衝刺狀態提示", "所屬輪次", "達標50分日期", "達標100分日期",
            "本輪排行榜獎勵", "榜單更新時間",
        ]
        r_board = pd.DataFrame(final_rows)
        r_board = r_board[[c for c in col_order if c in r_board.columns]]
        latest_board = r_board

        q50_candidates = [
            x for x in raw_rows
            if x["達標50分日期"] and str(x["達標50分日期"]).strip() != ""
        ]
        q50_candidates.sort(
            key=lambda x: (x["達標50分日期"], -x["達標50分當日積分"], -x["_raw_round"], x["系統歸戶編號"])
        )
        qualified_50_list = []
        for q_idx, q_item in enumerate(q50_candidates[:10], 1):
            qualified_50_list.append({
                "order": q_idx,
                "player_id": q_item["系統歸戶編號"],
                "name": q_item["會員姓名"],
                "reached_50_at": q_item["達標50分日期"],
                "reached_50_score": q_item["達標50分當日積分"],
                "round_raw_score": q_item["_raw_round"],
                "net_score": q_item["本輪目前淨積分"],
                "reward": "3 張全額行政費抵用券",
            })

        round_winners = []
        for idx_w, c_item in enumerate(resolved_claims, 1):
            pid = c_item["pid"]
            prow = next((x for x in raw_rows if x["系統歸戶編號"] == pid), None)
            net_val = float(prow["本輪目前淨積分"]) if prow else 0.0
            raw_val = float(prow["_raw_round"]) if prow else 0.0
            d100_val = c_item["claim_date"] or (prow["達標100分日期"] if prow else "") or "-"
            default_photo = f"assets/winners/round{rid}_{idx_w}.jpg"
            if idx_w in (1, 2) and not Path(folder / default_photo).exists():
                legacy_photo = f"assets/winners/round{rid}_{'1st' if idx_w == 1 else '2nd'}.jpg"
                photo_path = c_item["photo_file"] or legacy_photo
            else:
                photo_path = c_item["photo_file"] or default_photo

            round_winners.append({
                "rank": idx_w,
                "round_id": rid,
                "round_name": rname,
                "player_id": pid,
                "name": (prow["會員姓名"] if prow else c_item["player_name"]) or pid,
                "reached_100_at": d100_val,
                "score": net_val,
                "raw_score": raw_val,
                "photo_path": photo_path,
            })

        provisional_winners = []
        if award_mode in ("top_n_gt_100_end", "top3_gt_100_end") and not is_round_end:
            for idx_p, pid_p in enumerate(provisional_phone_pids, 1):
                prow_p = next((x for x in raw_rows if x["系統歸戶編號"] == pid_p), None)
                mc_p = manual_claim_by_pid.get(pid_p, {})
                provisional_winners.append({
                    "rank": idx_p,
                    "round_id": rid,
                    "round_name": rname,
                    "player_id": pid_p,
                    "name": (prow_p["會員姓名"] if prow_p else pid_p),
                    "reached_100_at": (prow_p["達標100分日期"] if prow_p else "") or "-",
                    "score": float(prow_p["本輪目前淨積分"]) if prow_p else 0.0,
                    "raw_score": float(prow_p["_raw_round"]) if prow_p else 0.0,
                    "photo_path": mc_p.get("photo_file", ""),
                    "provisional": True,
                    "quota": effective_quota,
                })

        active_winners_payload = round_winners
        rounds_history_payload.append({
            "round_id": rid,
            "name": rname,
            "start_date": s_date,
            "end_date": e_date,
            "multiplier": r_cfg["multiplier"],
            "strict_gt_start": strict_gt,
            "award_mode": award_mode,
            "base_phone_quota": base_quota,
            "rollover_in": 0,
            "effective_phone_quota": effective_quota,
            "phones_claimed_count": len(resolved_claims),
            "provisional_phones_count": len(phone_holder_pids),
            "status": round_status,
            "active_cash_prizes": cash_prizes,
            "leaderboard": final_rows,
            "qualified_50": qualified_50_list,
            "winners": round_winners,
            "provisional_winners": provisional_winners,
        })

        prev_carryover = next_carryover

    if not latest_board.empty:
        csv_cols = [c for c in latest_board.columns if c != "本輪排行榜獎勵"]
        latest_board[csv_cols].to_csv(board_path, index=False, encoding="utf-8-sig")
        sync_xlsx_milestones(
            xlsx_path,
            latest_board,
            active_round_name=active_round_name,
            cutoff_date=latest_date,
        )
        print(f"已更新排行榜：{board_path}（目前輪次：{active_round_name}｜截至：{latest_date}）")

    tier_counts_all = get_season_tier_counts(xlsx_path, set(season_raw_totals.keys()), cutoff_date=latest_date)
    season_ranked_pids = sorted(
        season_raw_totals.keys(),
        key=lambda pid: (
            season_raw_totals.get(pid, 0.0),
            tier_counts_all.get(pid, {}).get(21500, 0),
            tier_counts_all.get(pid, {}).get(11000, 0),
            tier_counts_all.get(pid, {}).get(6600, 0),
            tier_counts_all.get(pid, {}).get(3400, 0),
            tier_counts_all.get(pid, {}).get(1200, 0),
            season_cum_games.get(pid, 0),
        ),
        reverse=True,
    )

    season_leaderboard = []
    for s_rank, pid in enumerate(season_ranked_pids, 1):
        tc = tier_counts_all.get(pid, {21500: 0, 11000: 0, 6600: 0, 3400: 0, 1200: 0})
        meta = s5_meta.get(pid, {"HyperPoker ID": "-", "Pokerfans ID": "-"})
        season_leaderboard.append({
            "目前排名": s_rank,
            "系統歸戶編號": pid,
            "HyperPoker ID": meta.get("HyperPoker ID", "-"),
            "Pokerfans ID": meta.get("Pokerfans ID", "-"),
            "會員姓名": all_name_map.get(pid, pid),
            "三輪參賽場次": int(season_cum_games.get(pid, 0)),
            "全季原始總積分": round(float(season_raw_totals.get(pid, 0.0)), 2),
            "tier_21500": tc.get(21500, 0),
            "tier_11000": tc.get(11000, 0),
            "tier_6600": tc.get(6600, 0),
            "tier_3400": tc.get(3400, 0),
            "tier_1200": tc.get(1200, 0),
            "季末獎勵": "📱 季末總積分王加碼手機 1 支" if s_rank == 1 and season_raw_totals.get(pid, 0.0) > 0 else "-",
        })

    champion = compute_season_champion(xlsx_path, season_raw_totals, all_name_map, cutoff_date=latest_date)
    if champion:
        champion["is_season_end"] = bool(latest_date >= ROUNDS[-1]["end_date"])
        champion["end_date"] = ROUNDS[-1]["end_date"]
        champion["photo_path"] = "assets/winners/season_champion.jpg"
        with open(folder / "season_champion.json", "w", encoding="utf-8") as f:
            json.dump(champion, f, ensure_ascii=False, indent=2)
        print(f"已更新 season_champion.json：{champion['player_name']}（{champion['season_raw_score']} 分）")

    with open(folder / "winners.json", "w", encoding="utf-8") as f:
        json.dump(active_winners_payload, f, ensure_ascii=False, indent=2)
    print(f"已更新 winners.json（本輪已領手機：{len(active_winners_payload)} 位）")

    history_doc = {
        "active_round_id": active_round_id,
        "active_round_name": active_round_name,
        "latest_date": latest_date,
        "updated_at": sync_ts,
        "rounds": rounds_history_payload,
        "season_champion": champion,
        "season_leaderboard": season_leaderboard,
    }
    with open(folder / "rounds_history.json", "w", encoding="utf-8") as f:
        json.dump(history_doc, f, ensure_ascii=False, indent=2)
    print(f"已更新 rounds_history.json（共涵蓋 {len(rounds_history_payload)} 輪排行榜與獎勵明細）")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", type=str, default=".")
    parser.add_argument("--cutoff", type=str, default=None, help="指定結算營業日 YYYY-MM-DD")
    args = parser.parse_args()
    run_scoring(Path(args.folder), args.cutoff)
