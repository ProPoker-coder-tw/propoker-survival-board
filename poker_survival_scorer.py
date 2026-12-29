import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple
import openpyxl
import pandas as pd

# ==============================================================================
# 1. 三輪賽制與海報計分規則設定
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


def event_threshold(ev_name: str, mult: float, raw_tier=None) -> int:
    tier = detect_tier(ev_name, raw_tier)
    start_chips, _, _, _ = get_tier_rule(tier)
    return int(round(start_chips * mult))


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
            thr = event_threshold(ev, r_cfg["multiplier"])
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
            thr = event_threshold(ev, r_cfg["multiplier"])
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
# 4. 依 ending_chips.csv 與流水帳重算 3_全期單場去重明細 與 4_每日營業日彙總
# ==============================================================================
def load_records_fee_map(folder: Path) -> Dict[Tuple[str, str, str], float]:
    """彙總同場累計實收行政費（含初始報名與重新報名/加購/add-on）"""
    fee_map: Dict[Tuple[str, str, str], float] = {}
    for f in sorted(folder.glob("member-tournament-records_*.csv")):
        try:
            df = pd.read_csv(f, encoding="utf-8-sig")
        except Exception:
            df = pd.read_csv(f, encoding="cp950", errors="ignore")
        if df.empty:
            continue
        for _, r in df.iterrows():
            biz = to_biz_date(r.get("賽事日期時間", ""))
            ev = str(r.get("賽事名稱", "")).strip()
            pname = str(r.get("會員姓名", "")).strip()
            if not biz or not ev or not pname:
                continue
            fee = _safe_float(r.get("實收行政費", 0), 0.0)
            key = (biz, ev, pname)
            fee_map[key] = fee_map.get(key, 0.0) + fee
    return fee_map


def recalculate_workbook_from_chips(xlsx_path: Path, folder: Path, chips_df: pd.DataFrame, excl_ids: Set[str]) -> None:
    if not xlsx_path.exists():
        return
    wb = openpyxl.load_workbook(xlsx_path)
    if "3_全期單場去重明細" not in wb.sheetnames or "4_每日營業日彙總" not in wb.sheetnames:
        return

    ws3 = wb["3_全期單場去重明細"]
    h3 = [str(ws3.cell(3, c).value or "").strip() for c in range(1, ws3.max_column + 1)]
    idx3 = {name: i + 1 for i, name in enumerate(h3)}

    chip_map_4: Dict[Tuple[str, str, str, str], Optional[float]] = {}
    chip_map_3: Dict[Tuple[str, str, str], Optional[float]] = {}
    for _, r in chips_df.iterrows():
        biz = to_biz_date(r.get("所屬營業日", ""))
        ev = str(r.get("賽事名稱", "")).strip()
        mid = normalize_id(r.get("會員編號", ""))
        pname = str(r.get("會員姓名", "")).strip()
        if not biz or not ev or not pname:
            continue
        val = pd.to_numeric(r.get("實際結束計分牌"), errors="coerce")
        parsed_val = None if pd.isna(val) else float(val)
        if mid:
            chip_map_4[(biz, ev, mid, pname)] = parsed_val
        chip_map_3[(biz, ev, pname)] = parsed_val

    rec_fee_map = load_records_fee_map(folder)
    daily_agg: Dict[Tuple[str, str], dict] = {}

    for r in range(4, ws3.max_row + 1):
        biz = to_biz_date(ws3.cell(r, idx3["所屬營業日"]).value)
        ev = str(ws3.cell(r, idx3["賽事名稱"]).value or "").strip()
        pid = str(ws3.cell(r, idx3["系統歸戶編號"]).value or "").strip()
        mid = normalize_id(ws3.cell(r, idx3["原始會員編號"]).value if "原始會員編號" in idx3 else "")
        pname = str(ws3.cell(r, idx3["會員姓名"]).value or "").strip()
        if not biz or not pname:
            continue

        r_cfg = next((x for x in ROUNDS if x["start_date"] <= biz <= x["end_date"]), None)
        mult = r_cfg["multiplier"] if r_cfg else 1.33
        rname = r_cfg["name"] if r_cfg else "非活動期間"

        tier = detect_tier(ev, ws3.cell(r, idx3["參賽級別"]).value if "參賽級別" in idx3 else None)
        start_chips, tier_base_pt, _, _ = get_tier_rule(tier)
        thr = int(round(start_chips * mult))

        key4 = (biz, ev, mid, pname)
        key3 = (biz, ev, pname)
        if mid and key4 in chip_map_4:
            chips = 0.0 if chip_map_4[key4] is None else chip_map_4[key4]
            if "實際結束計分牌" in idx3:
                ws3.cell(r, idx3["實際結束計分牌"], chips)
        elif key3 in chip_map_3:
            chips = 0.0 if chip_map_3[key3] is None else chip_map_3[key3]
            if "實際結束計分牌" in idx3:
                ws3.cell(r, idx3["實際結束計分牌"], chips)
        else:
            chips = _safe_float(ws3.cell(r, idx3["實際結束計分牌"]).value, 0.0)

        fee_sheet = _safe_float(ws3.cell(r, idx3["同場累計行政費"]).value, 0.0) if "同場累計行政費" in idx3 else 0.0
        fee_csv = rec_fee_map.get(key3, 0.0)
        fee = fee_csv if key3 in rec_fee_map else fee_sheet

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
        elif fee <= 0:
            status = "未付行政費(0分)"
            base_pt = 0.0
            paid_event = False
        else:
            paid_event = True
            passed = (thr > 0 and chips >= thr)
            status = "達標" if passed else "未達"
            base_pt = tier_base_pt if passed else 0.0

        if "過關判定" in idx3:
            ws3.cell(r, idx3["過關判定"], status)
        if "單場基礎分" in idx3:
            ws3.cell(r, idx3["單場基礎分"], base_pt)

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

    for r in range(4, ws4.max_row + 1):
        biz = to_biz_date(ws4.cell(r, idx4["所屬營業日"]).value)
        pid = str(ws4.cell(r, idx4["系統歸戶編號"]).value or "").strip()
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

    wb.save(xlsx_path)


# ==============================================================================
# 5. 領機登記表、輪次結算與季末總積分王
# ==============================================================================
def load_phone_claims(folder: Path) -> pd.DataFrame:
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
    return df


def settle_round_end(
    round_scores: Dict[str, float],
    claims_df: pd.DataFrame,
    round_id: int,
    is_round_end: bool,
) -> Tuple[Dict[str, float], Dict[str, float]]:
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
        carryovers[pid] = (
            round(after_deduct * CARRYOVER_RATE, 2)
            if (is_round_end and after_deduct > CARRYOVER_THRESHOLD)
            else 0.0
        )
    return deductions, carryovers


def compute_season_champion(xlsx_path: Path, season_totals: Dict[str, float], name_map: Dict[str, str]) -> Optional[dict]:
    """依全季原始總積分排序，同分時比高階場次（21500 -> 11000 -> 6600 -> 3400 -> 1200）"""
    if not season_totals:
        return None

    tier_counts: Dict[str, Dict[int, int]] = {
        pid: {21500: 0, 11000: 0, 6600: 0, 3400: 0, 1200: 0}
        for pid in season_totals
    }
    if xlsx_path.exists():
        try:
            df3 = pd.read_excel(xlsx_path, sheet_name="3_全期單場去重明細", header=2)
            for _, r in df3.iterrows():
                pid = str(r.get("系統歸戶編號", "") or "").strip()
                if pid not in tier_counts:
                    continue
                ev = str(r.get("賽事名稱", "") or "").strip()
                t = detect_tier(ev, r.get("參賽級別"))
                tier_counts[pid][t] = tier_counts[pid].get(t, 0) + 1
        except Exception:
            pass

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


def sync_xlsx_milestones(xlsx_path: Path, board_df: pd.DataFrame):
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
    for nc in (
        "目前排名", "所屬輪次", "本輪實得積分", "本輪核銷扣分",
        "本輪目前淨積分", "全季原始總積分", "衝刺狀態提示", "達標50分日期", "達標100分日期",
    ):
        if nc in headers:
            col_map[nc] = headers.index(nc) + 1
        elif nc in ("所屬輪次", "達標50分日期", "達標100分日期"):
            cur_max += 1
            col_map[nc] = cur_max
            ws.cell(3, cur_max, nc)

    lookup = board_df.set_index("系統歸戶編號").to_dict(orient="index")
    for r in range(4, ws.max_row + 1):
        pid = str(ws.cell(r, ply_col).value or "").strip()
        if pid in lookup:
            info = lookup[pid]
            if "目前排名" in col_map:
                ws.cell(r, col_map["目前排名"], int(info.get("目前排名", r - 3)))
            if "所屬輪次" in col_map:
                ws.cell(r, col_map["所屬輪次"], info.get("所屬輪次", "首輪"))
            if "本輪實得積分" in col_map:
                ws.cell(r, col_map["本輪實得積分"], info.get("本輪實得積分", 0))
            if "本輪核銷扣分" in col_map:
                ws.cell(r, col_map["本輪核銷扣分"], info.get("本輪核銷扣分", 0))
            if "本輪目前淨積分" in col_map:
                ws.cell(r, col_map["本輪目前淨積分"], info.get("本輪目前淨積分", 0))
            if "全季原始總積分" in col_map:
                ws.cell(r, col_map["全季原始總積分"], info.get("全季原始總積分", 0))
            if "衝刺狀態提示" in col_map and "衝刺狀態提示" in info:
                ws.cell(r, col_map["衝刺狀態提示"], info.get("衝刺狀態提示", ""))
            if "達標50分日期" in col_map:
                d50 = info.get("達標50分日期", "")
                ws.cell(r, col_map["達標50分日期"], None if pd.isna(d50) or str(d50).strip() == "" else d50)
            if "達標100分日期" in col_map:
                d100 = info.get("達標100分日期", "")
                ws.cell(r, col_map["達標100分日期"], None if pd.isna(d100) or str(d100).strip() == "" else d100)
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

    chips_df["營業日"] = chips_df["所屬營業日"].apply(to_biz_date)
    chips_df["mb"] = pd.to_numeric(chips_df["手動加分"], errors="coerce").fillna(0.0)
    bonus_by_day_name = chips_df.groupby(["營業日", "會員姓名"])["mb"].sum().to_dict()

    latest_date = cutoff_date or (df_daily["營業日"].max() if not df_daily.empty else "")
    prev_carryover: Dict[str, float] = {}
    season_raw_totals: Dict[str, float] = {}
    all_name_map: Dict[str, str] = {}
    latest_board = pd.DataFrame()
    winners_payload = []

    for r_cfg in ROUNDS:
        rid, rname = r_cfg["round_id"], r_cfg["name"]
        s_date, e_date = r_cfg["start_date"], r_cfg["end_date"]
        r_df = df_daily[(df_daily["營業日"] >= s_date) & (df_daily["營業日"] <= e_date)].sort_values(["營業日", "系統歸戶編號"])
        if r_df.empty and rid > 1 and not prev_carryover:
            continue

        s5_name_map = {}
        try:
            df5_base = pd.read_excel(xlsx_path, sheet_name="5_每日公告排行榜", header=2)
            for _, r5 in df5_base.iterrows():
                p5 = str(r5.get("系統歸戶編號", "") or "").strip()
                if p5 and p5.lower() != "nan":
                    s5_name_map[p5] = str(r5.get("會員姓名", p5) or p5).strip()
        except Exception:
            pass

        is_round_end = bool(latest_date and latest_date >= e_date)
        players = sorted(set(r_df["系統歸戶編號"].dropna().astype(str)) | set(prev_carryover.keys()) | set(s5_name_map.keys()))
        name_map = dict(s5_name_map)
        if not r_df.empty:
            name_map.update(r_df.groupby("系統歸戶編號")["會員姓名"].last().to_dict())
        all_name_map.update(name_map)

        cum_scores = {p: float(prev_carryover.get(p, 0.0)) for p in players}
        base_scores = {p: 0.0 for p in players}
        reach_50 = {p: (s_date if cum_scores[p] >= 50 else "") for p in players}
        reach_100 = {p: (s_date if cum_scores[p] >= 100 else "") for p in players}

        for d, grp in r_df.groupby("營業日", sort=True):
            for _, row in grp.iterrows():
                p = str(row["系統歸戶編號"]).strip()
                pname = str(row.get("會員姓名", "")).strip()
                pts = _safe_float(row.get("當日營業日實得總分", 0), 0.0)
                mb = float(bonus_by_day_name.get((d, pname), 0.0))
                total_add = pts + mb
                base_scores[p] = round(base_scores[p] + total_add, 2)
                cum_scores[p] = round(cum_scores[p] + total_add, 2)
                season_raw_totals[p] = round(season_raw_totals.get(p, 0.0) + total_add, 2)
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
                "全季原始總積分": season_raw_totals.get(p, raw_round),
                "衝刺狀態提示": "已達標100分（可領手機）" if net >= 100.0 else f"距50分門檻差 {max(0.0, 50.0 - net):.2f} 分",
                "達標50分日期": reach_50[p],
                "達標100分日期": reach_100[p],
            })

        r_board = pd.DataFrame(rows)
        if board_path.exists():
            existing = pd.read_csv(board_path, encoding="utf-8-sig")
            keep_cols = [
                c for c in [
                    "系統歸戶編號", "HyperPoker ID", "Pokerfans ID",
                    "本輪參賽場次", "三輪參賽場次",
                    "本輪已領手機", "榜單更新時間",
                ]
                if c in existing.columns
            ]
            if keep_cols:
                r_board = r_board.merge(
                    existing[keep_cols].drop_duplicates("系統歸戶編號"),
                    on="系統歸戶編號",
                    how="left",
                )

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
        sync_xlsx_milestones(xlsx_path, latest_board)
        print(f"已更新排行榜：{board_path}")

    champion = compute_season_champion(xlsx_path, season_raw_totals, all_name_map)
    if champion:
        with open(folder / "season_champion.json", "w", encoding="utf-8") as f:
            json.dump(champion, f, ensure_ascii=False, indent=2)
        print(f"已更新 season_champion.json：{champion['player_name']}（{champion['season_raw_score']} 分）")

    with open(folder / "winners.json", "w", encoding="utf-8") as f:
        json.dump(winners_payload, f, ensure_ascii=False, indent=2)
    print(f"已更新 winners.json（共 {len(winners_payload)} 位）")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--folder", type=str, default=".")
    parser.add_argument("--cutoff", type=str, default=None, help="指定結算營業日 YYYY-MM-DD")
    args = parser.parse_args()
    run_scoring(Path(args.folder), args.cutoff)