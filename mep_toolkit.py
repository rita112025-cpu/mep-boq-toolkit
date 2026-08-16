"""
mep_toolkit.py
機電成本控管常用作業的 Python 範例（純標準庫 + pandas + openpyxl）

模組對應 JD:
  1. clean_boq()          -> 機電標單內容清整與分析
  2. verify_amount()      -> 工程預算計算與覆核
  3. cost_breakdown()     -> 機電單坪造價與各系統造價分析
  4. diff_boq()           -> 機電設計變更項目檢核

環境需求:
  pip install pandas openpyxl
"""

from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------- 共用工具

FULLWIDTH = str.maketrans("０１２３４５６７８９．，（）－＄", "0123456789.,()-$")
NULL_TOKENS = {"", "-", "—", "－", "n/a", "na", "nan", "none", "無"}


def to_number(v) -> float | None:
    """把儲存格內容轉成數字。處理全形、千分位、括號負數、貨幣符號。

    無法轉換時回傳 None（不丟例外，不猜 0）。
    """
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return None if pd.isna(v) else float(v)

    s = str(v).strip().translate(FULLWIDTH)
    if s.lower() in NULL_TOKENS:
        return None

    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    s = re.sub(r"[,\s$元NT]", "", s, flags=re.IGNORECASE)
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def isna(v) -> bool:
    """None 與 NaN 一律視為缺值（pandas 讀入的空白是 NaN，不是 None）。"""
    if v is None:
        return True
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def first_valid(*vals):
    """回傳第一個非缺值；全部缺值回傳 None。"""
    for v in vals:
        if not isna(v):
            return v
    return None


def round_half_up(x: float, digits: int = 0) -> float:
    """四捨五入（Python 內建 round() 是銀行家捨入，工程計價通常不適用）。"""
    q = Decimal(1).scaleb(-digits)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 1. 標單清整

COLUMN_ALIASES: dict[str, list[str]] = {
    "item_no": ["項次", "序號", "編號", "no", "no."],
    "name": ["品名", "名稱", "工程項目", "項目名稱", "工作項目", "說明"],
    "spec": ["規格", "規範", "型號", "規格說明"],
    "unit": ["單位"],
    "qty": ["數量", "工程數量", "數 量"],
    "unit_price": ["單價", "單 價"],
    "amount": ["複價", "金額", "小計", "合計", "總價"],
}

HEADER_HINTS = [a for v in COLUMN_ALIASES.values() for a in v]


def _norm(s) -> str:
    return re.sub(r"\s+", "", str(s)).lower()


def find_header_row(raw: pd.DataFrame, max_scan: int = 30) -> int:
    """在前 max_scan 列中找出命中欄位關鍵字最多的一列，視為表頭列。"""
    best_row, best_hits = -1, 0
    for i in range(min(max_scan, len(raw))):
        cells = [_norm(c) for c in raw.iloc[i].tolist()]
        hits = sum(any(h in c for h in HEADER_HINTS) for c in cells if c and c != "nan")
        if hits > best_hits:
            best_row, best_hits = i, hits
    if best_hits < 3:
        raise ValueError(f"找不到表頭列（最高命中數 {best_hits} < 3），需人工確認檔案格式")
    return best_row


def map_columns(header: list[str]) -> dict[str, int]:
    """把實際表頭對應到標準欄名。先做完全比對，再做包含比對，避免『工程項目』被誤判成『項次』。"""
    norm = [_norm(h) for h in header]
    mapping: dict[str, int] = {}
    used: set[int] = set()

    for field, aliases in COLUMN_ALIASES.items():          # pass 1: 完全相等
        for idx, h in enumerate(norm):
            if idx in used or not h:
                continue
            if h in [_norm(a) for a in aliases]:
                mapping[field] = idx
                used.add(idx)
                break

    for field, aliases in COLUMN_ALIASES.items():          # pass 2: 包含
        if field in mapping:
            continue
        for idx, h in enumerate(norm):
            if idx in used or not h:
                continue
            if any(_norm(a) in h for a in aliases):
                mapping[field] = idx
                used.add(idx)
                break
    return mapping


def clean_boq(path: str | Path, sheet_name: int | str = 0) -> pd.DataFrame:
    """讀入雜亂標單 Excel，輸出標準化 DataFrame。

    回傳欄位: item_no, name, spec, unit, qty, unit_price, amount, row_type, src_row
    row_type: 'item'（可計價項目）/ 'section'（章節標題）/ 'blank'
    src_row : 原始 Excel 列號（1-based），供追溯用
    """
    raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object)
    h = find_header_row(raw)
    mapping = map_columns(raw.iloc[h].tolist())

    missing = {"name", "qty", "unit_price"} - set(mapping)
    if missing:
        raise ValueError(f"缺少必要欄位 {sorted(missing)}；實際對應到 {sorted(mapping)}")

    records = []
    for i in range(h + 1, len(raw)):
        row = raw.iloc[i]
        rec = {f: (row.iloc[idx] if idx < len(row) else None) for f, idx in mapping.items()}
        rec = {f: (None if pd.isna(v) else v) for f, v in rec.items()}

        for f in ("qty", "unit_price", "amount"):
            rec[f] = to_number(rec.get(f))
        for f in ("item_no", "name", "spec", "unit"):
            v = rec.get(f)
            rec[f] = None if v is None else re.sub(r"\s+", " ", str(v)).strip()

        has_text = bool(rec.get("name"))
        has_money = rec.get("qty") is not None or rec.get("unit_price") is not None
        rec["row_type"] = "item" if (has_text and has_money) else ("section" if has_text else "blank")
        rec["src_row"] = i + 1
        records.append(rec)

    cols = ["item_no", "name", "spec", "unit", "qty", "unit_price", "amount", "row_type", "src_row"]
    df = pd.DataFrame(records)
    for c in cols:
        if c not in df.columns:
            df[c] = None
    return df[cols]


# ---------------------------------------------------------------- 2. 預算覆核

def verify_amount(df: pd.DataFrame, tol: float = 1.0) -> pd.DataFrame:
    """覆核「數量 × 單價 = 複價」。

    tol: 容許誤差（元）。1.0 用來吸收小數進位差；要嚴格比對就設 0.0。
    回傳只含 row_type == 'item' 的列，並附 calc_amount / diff / flag。
    """
    items = df[df["row_type"] == "item"].copy()
    items["calc_amount"] = [
        None if (isna(q) or isna(p)) else round_half_up(q * p, 0)
        for q, p in zip(items["qty"], items["unit_price"])
    ]
    items["diff"] = [
        None if (isna(a) or isna(c)) else round_half_up(a - c, 2)
        for a, c in zip(items["amount"], items["calc_amount"])
    ]

    def flag(r):
        if isna(r["qty"]) or isna(r["unit_price"]):
            return "缺數量或單價"
        if isna(r["amount"]):
            return "缺複價（可由數量×單價補算）"
        return "OK" if abs(r["diff"]) <= tol else "複價不符"

    items["flag"] = items.apply(flag, axis=1)
    return items


# ---------------------------------------------------------------- 3. 造價分析

SYSTEM_KEYWORDS: dict[str, list[str]] = {
    # 注意: 關鍵字不可過度泛用。例如「配線」同時出現在「電力配線」與「網路配線」，
    # 會造成誤判，故只保留「電力配線」。新增關鍵字前務必檢查是否與其他系統衝突。
    "電氣": ["配電盤", "電纜", "電線", "導線管", "開關", "插座", "燈具", "變壓器",
             "發電機", "匯流排", "接地", "電錶", "電力配線"],
    "給排水衛生": ["給水", "排水", "污水", "廢水", "衛生器材", "水管", "泵浦", "水錶",
                   "化糞", "馬桶", "面盆", "熱水"],
    "消防": ["消防", "撒水", "泡沫", "滅火", "警報", "受信總機", "消防栓", "排煙"],
    "空調": ["空調", "冰水", "風管", "送風機", "箱型", "冷媒", "vrf", "ahu", "fcu",
             "冷卻水塔", "分離式"],
    "弱電": ["電話", "網路", "對講", "監視", "門禁", "廣播", "cctv", "光纖", "資訊插座"],
    "昇降設備": ["電梯", "昇降機", "手扶梯"],
}


# 關鍵字長度相同時的決勝順序（越前面越優先）
SYSTEM_PRIORITY = ["弱電", "消防", "昇降設備", "空調", "給排水衛生", "電氣"]


def classify_system(text: str | None) -> str:
    """以關鍵字判斷系統別。無法判斷回傳『未分類』，不硬塞。"""
    if not text:
        return "未分類"
    t = _norm(text)
    # (關鍵字長度, -系統優先序) 取最大值：長關鍵字較具體；長度相同時依 SYSTEM_PRIORITY 決勝，
    # 避免因中文字碼大小造成不可預期的分類結果。
    order = {s: i for i, s in enumerate(SYSTEM_PRIORITY)}
    hits = [(len(k), -order.get(sys, 99), sys)
            for sys, kws in SYSTEM_KEYWORDS.items() for k in kws if _norm(k) in t]
    if not hits:
        return "未分類"
    return max(hits)[2]


def cost_breakdown(df: pd.DataFrame, floor_area_m2: float) -> dict[str, pd.DataFrame | float]:
    """系統別造價 + 單坪造價。

    floor_area_m2: 總樓地板面積（平方公尺）。1 坪 = 3.305785 m^2。
    金額優先取原始 amount；amount 缺漏時才用 qty*unit_price 補算，並標示來源。
    """
    if floor_area_m2 is None or floor_area_m2 <= 0:
        raise ValueError("floor_area_m2 必須為正數")

    ping = floor_area_m2 / 3.305785

    items = df[df["row_type"] == "item"].copy()
    amt, src = [], []
    for _, r in items.iterrows():
        if not isna(r["amount"]):
            amt.append(float(r["amount"]))
            src.append("原始複價")
        elif not isna(r["qty"]) and not isna(r["unit_price"]):
            amt.append(round_half_up(r["qty"] * r["unit_price"], 0))
            src.append("補算")
        else:
            amt.append(None)
            src.append("無法計算")
    items["use_amount"] = amt
    items["amount_source"] = src
    items["system"] = [
        classify_system(f"{n or ''} {s or ''}") for n, s in zip(items["name"], items["spec"])
    ]

    usable = items[items["use_amount"].notna()]
    total = float(usable["use_amount"].sum())

    by_sys = (
        usable.groupby("system", as_index=False)["use_amount"].sum()
        .rename(columns={"use_amount": "金額"})
        .sort_values("金額", ascending=False)
    )
    by_sys["佔比%"] = (by_sys["金額"] / total * 100).round(2) if total else 0.0
    by_sys["單坪造價"] = (by_sys["金額"] / ping).round(0)

    return {
        "by_system": by_sys.reset_index(drop=True),
        "total_amount": total,
        "floor_area_ping": round(ping, 2),
        "cost_per_ping": round_half_up(total / ping, 0) if ping else 0.0,
        "uncomputable_rows": items[items["use_amount"].isna()][["src_row", "name"]],
    }


# ---------------------------------------------------------------- 4. 設計變更檢核

def _key(r) -> str:
    """比對鍵：優先用項次；項次缺漏時退回 品名|規格|單位。"""
    if r["item_no"]:
        return f"NO:{_norm(r['item_no'])}"
    return "TX:" + "|".join(_norm(r[c]) if r[c] else "" for c in ("name", "spec", "unit"))


def diff_boq(old: pd.DataFrame, new: pd.DataFrame, price_tol: float = 0.01) -> pd.DataFrame:
    """比對兩版標單，輸出變更明細與金額差額。

    change_type: 新增 / 刪除 / 數量變更 / 單價變更 / 數量及單價變更 / 無變更
    """
    o = old[old["row_type"] == "item"].copy()
    n = new[new["row_type"] == "item"].copy()
    o["_k"] = o.apply(_key, axis=1)
    n["_k"] = n.apply(_key, axis=1)

    if o["_k"].duplicated().any() or n["_k"].duplicated().any():
        raise ValueError("比對鍵重複，無法一對一比對；請先確認項次唯一性")

    m = o.merge(n, on="_k", how="outer", suffixes=("_old", "_new"), indicator=True)

    rows = []
    for _, r in m.iterrows():
        if r["_merge"] == "left_only":
            ctype = "刪除"
        elif r["_merge"] == "right_only":
            ctype = "新增"
        else:
            qo = 0.0 if isna(r["qty_old"]) else float(r["qty_old"])
            qn = 0.0 if isna(r["qty_new"]) else float(r["qty_new"])
            po = 0.0 if isna(r["unit_price_old"]) else float(r["unit_price_old"])
            pn = 0.0 if isna(r["unit_price_new"]) else float(r["unit_price_new"])
            dq = qo != qn
            dp = abs(po - pn) > price_tol
            ctype = {(True, True): "數量及單價變更", (True, False): "數量變更",
                     (False, True): "單價變更", (False, False): "無變更"}[(dq, dp)]

        def amt(q, p, a):
            if not isna(a):
                return float(a)
            if not isna(q) and not isna(p):
                return round_half_up(q * p, 0)
            return 0.0

        a_old = amt(r.get("qty_old"), r.get("unit_price_old"), r.get("amount_old"))
        a_new = amt(r.get("qty_new"), r.get("unit_price_new"), r.get("amount_new"))

        rows.append({
            "change_type": ctype,
            "item_no": first_valid(r.get("item_no_new"), r.get("item_no_old")),
            "name": first_valid(r.get("name_new"), r.get("name_old")),
            "unit": first_valid(r.get("unit_new"), r.get("unit_old")),
            "qty_old": r.get("qty_old"), "qty_new": r.get("qty_new"),
            "price_old": r.get("unit_price_old"), "price_new": r.get("unit_price_new"),
            "amount_old": a_old, "amount_new": a_new,
            "amount_delta": round_half_up(a_new - a_old, 0),
        })

    out = pd.DataFrame(rows)
    order = ["新增", "刪除", "數量及單價變更", "數量變更", "單價變更", "無變更"]
    out["_o"] = out["change_type"].map({k: i for i, k in enumerate(order)})
    return out.sort_values(["_o", "item_no"], na_position="last").drop(columns="_o").reset_index(drop=True)
