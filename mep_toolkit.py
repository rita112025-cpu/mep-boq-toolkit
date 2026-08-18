"""
mep_toolkit.py
機電成本控管常用作業的 Python 範例（純標準庫 + pandas + openpyxl）

模組對應 JD:
  1. clean_boq()          -> 機電標單內容清整與分析
  2. verify_amount()      -> 工程預算計算與覆核
     verify_section_totals() -> 章節「小計／合計」列與明細加總的核對
     compare_totals()        -> 總表大項 vs 明細章節的交叉核對
  3. cost_breakdown()     -> 機電單坪造價與各系統造價分析
  4. diff_boq()           -> 機電設計變更項目檢核

  pick_boq_sheet()        -> 自動挑出「明細」分頁（避免誤讀只有大項的總表）

環境需求:
  pip install pandas openpyxl
"""

from __future__ import annotations

import re
from datetime import date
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
    "item_no": ["項次", "序號", "編號", "項目", "no", "no.", "item"],
    # 「項目」同時放進 item_no 與 name：常見兩種寫法都要吃——
    #   A) 只有「項目」一欄，兼當編號：如 項目｜項目名稱｜數量…（此時「項目」= item_no）
    #   B) 「項次」與「項目」分開兩欄：如 項次｜項目｜單位｜數量…（此時「項目」= name）
    # map_columns 依 COLUMN_ALIASES 的 dict 順序逐欄位比對，item_no 排在 name 前面，
    # 且每個欄位只認「第一個」符合的欄，所以「項次」存在時 item_no 會先搶走它，
    # 「項目」才輪到 name；「項次」不存在時「項目」本身就會被 item_no 取走，維持原行為。
    #
    # 英文標單同樣有「no」的歧義：有些檔案 "No." 欄本身就是項次（此時沒有另一個
    # "Item" 欄），有些檔案 "ITEM" 才是項次、"NO" 其實是數量（用實際數字驗證過：
    # NO × UNIT RATE = TOTAL 逐列成立，例如 472×420=198,240、2×3200=6,400）。
    # 處理方式跟「項目」一樣靠欄位比對順序消歧：item_no 先掃過所有欄位找「item」，
    # 若同一份表頭有 "ITEM" 又有 "NO"，"ITEM" 會先被 item_no 取走，"NO" 才輪到 qty；
    # 若只有 "NO" 沒有 "ITEM"，item_no 仍會照舊取走 "NO"（維持原本行為，因為單獨的
    # "No." 欄在英文標單裡多數情況下就是項次）。
    "name": ["品名", "名稱", "工程項目", "項目名稱", "工作項目", "說明", "項目",
             "description"],
    "spec": ["規格", "規範", "型號", "規格說明", "remark", "remarks"],
    "unit": ["單位", "unit"],
    "qty": ["數量", "工程數量", "數 量", "no", "no.", "qty", "quantity"],
    # 「unit rate」「unit price」正規化後（去空白）都變成 unitrate/unitprice，
    # 跟下面的寫法是同一組，不用重複列。
    "unit_price": ["單價", "單 價", "unitrate", "unitprice"],
    "amount": ["複價", "金額", "小計", "合計", "總價", "total", "amount"],
}

HEADER_HINTS = [a for v in COLUMN_ALIASES.values() for a in v]

# 「小計／合計」列：必須整格就是這些字，不能用包含比對，否則「設計變更費」也會被當成合計。
SUBTOTAL_RE = re.compile(r"^(本頁|本項|本節|本章|以上|累|總|該)?(小計|合計|總計|小結|計)$")

# Excel 公式錯誤代碼。廠商編輯時刪列/搬動列把公式參照弄斷，儲存格會留下這種字串當
# 快取值，跟「本來就是空白」是完全不同的問題：空白是沒填資料，公式錯誤是檔案結構
# 被破壞，需要回頭找廠商，不是催他補資料。用字串比對就能 100% 抓到，不用理解公式。
FORMULA_ERROR_CODES = ["#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NULL!", "#NUM!"]


def find_formula_error(v) -> str | None:
    """檢查儲存格原始值是否帶有 Excel 公式錯誤代碼；沒有就回傳 None。"""
    if not isinstance(v, str):
        return None
    for code in FORMULA_ERROR_CODES:
        if code in v:
            return code
    return None


def _col_letter(idx: int) -> str:
    """0-based 欄位索引轉 Excel 欄名（0->A，25->Z，26->AA）。"""
    idx += 1
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def scan_formula_errors(path: str | Path | pd.ExcelFile) -> pd.DataFrame:
    """掃描整份活頁簿的每一格，找出所有帶公式錯誤代碼的儲存格。

    跟 clean_boq() 內建的 formula_error 欄位不一樣：clean_boq 只檢查對應到
    item_no/name/spec/unit/qty/unit_price/amount 這幾欄的儲存格；這裡不管
    欄位、掃過整份檔案，連標單結構之外的輔助欄、加總欄都查得到，而且不需要
    先通過表頭偵測——檔案結構壞到 clean_boq 解析不出來時，這個函式仍然能跑，
    適合在開始清整標單前先做一次快速健檢。

    path 除了檔案路徑，也接受已開啟的 pd.ExcelFile（與 clean_boq／pick_boq_sheet
    共用同一份，避免同一份活頁簿被重複開檔解析——見 clean_boq 的說明）；這種
    情況下不會關閉呼叫端傳入的 ExcelFile，由呼叫端自行負責。

    回傳: sheet, cell, error_code, value
    """
    rows = []
    xf = path if isinstance(path, pd.ExcelFile) else pd.ExcelFile(path)
    try:
        for sheet in xf.sheet_names:
            raw = xf.parse(sheet, header=None, dtype=object)
            for i in range(len(raw)):
                for j in range(raw.shape[1]):
                    v = raw.iat[i, j]
                    code = find_formula_error(v)
                    if code:
                        rows.append({"sheet": sheet, "cell": f"{_col_letter(j)}{i + 1}",
                                     "error_code": code, "value": v})
    finally:
        if xf is not path:
            xf.close()
    return pd.DataFrame(rows, columns=["sheet", "cell", "error_code", "value"])

# 大項項次（壹貳參…／一二三…）。<一>、(1)、補列 等一律視為次階章節。
L1_ITEM_NO_RE = re.compile(r"^[壹貳參叁弎肆伍陸柒捌玖拾一二三四五六七八九十]+$")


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
    # 別名正規化只需算一次，不必在比對每個表頭欄位時重算（欄位數 x 別名數 才做一次，而不是
    # 欄位數 x 表頭寬度 x 別名數）。
    norm_aliases = {field: [_norm(a) for a in aliases] for field, aliases in COLUMN_ALIASES.items()}

    for field, aliases in norm_aliases.items():          # pass 1: 完全相等
        for idx, h in enumerate(norm):
            if idx in used or not h:
                continue
            if h in aliases:
                mapping[field] = idx
                used.add(idx)
                break

    for field, aliases in norm_aliases.items():          # pass 2: 包含
        if field in mapping:
            continue
        for idx, h in enumerate(norm):
            if idx in used or not h:
                continue
            if any(a in h for a in aliases):
                mapping[field] = idx
                used.add(idx)
                break
    return mapping


def clean_boq(path: str | Path | pd.ExcelFile, sheet_name: int | str = 0) -> pd.DataFrame:
    """讀入雜亂標單 Excel，輸出標準化 DataFrame。

    path 除了檔案路徑，也接受已開啟的 pd.ExcelFile。逐分頁掃描整份活頁簿時
    （例如 pick_boq_sheet／batch_clean_and_verify）如果每個分頁都重新用路徑
    開一次檔，pandas 會把整份檔案的 zip/XML 結構重新解析一次；實測一份
    22 分頁、1.2MB 的標單這樣跑要 339 秒（沒回應等級），改成同一個 ExcelFile
    重複 parse() 之後只要 12 秒，因為開檔只做一次。呼叫端如果要連續讀同一份
    活頁簿的多個分頁，務必自己開好 pd.ExcelFile 傳進來，不要每次都傳路徑。

    回傳欄位: item_no, name, spec, unit, qty, unit_price, amount,
             row_type, section_path, formula_error, src_row
    formula_error: 該列任一標準欄位若帶有 #REF!／#VALUE! 等公式錯誤代碼，
                   會記成 "欄位:錯誤代碼"（多個以「; 」分隔）；沒有則為 None。
                   有這個欄位的列一律歸類成 row_type='item'，不會因為
                   qty/unit_price 被錯誤代碼蓋掉而誤判成 section 或 blank。
    row_type:
        'item'     可計價項目
        'subtotal' 小計／合計列（金額留在 amount，不計入明細加總）
        'section'  章節標題
        'note'     規格續行列（已併入上一筆 item 的 spec，保留原列供追溯）
        'blank'    空白列
    section_path: 該列所屬章節，格式「大項 > 次項」，供合計核對與系統別判斷使用
    src_row : 原始 Excel 列號（1-based），供追溯用
    """
    if isinstance(path, pd.ExcelFile):
        raw = path.parse(sheet_name=sheet_name, header=None, dtype=object)
    else:
        raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object)
    h = find_header_row(raw)
    mapping = map_columns(raw.iloc[h].tolist())

    missing = {"name", "qty", "unit_price"} - set(mapping)
    if missing:
        raise ValueError(f"缺少必要欄位 {sorted(missing)}；實際對應到 {sorted(mapping)}")

    records = []
    l1 = l2 = None          # 目前所在的大項／次項名稱
    last_item_idx = None    # 最近一筆 item 在 records 中的位置（供規格續行併入）
    last_type = None        # 最近一筆非空白列的型態

    for i in range(h + 1, len(raw)):
        row = raw.iloc[i]
        rec = {f: (row.iloc[idx] if idx < len(row) else None) for f, idx in mapping.items()}
        rec = {f: (None if pd.isna(v) else v) for f, v in rec.items()}

        # 公式錯誤要在 to_number() 把儲存格洗成 None 之前抓，不然錯誤代碼就跟
        # 「本來就是空白」沒兩樣了。
        errors = {f: e for f, v in rec.items() if (e := find_formula_error(v))}

        for f in ("qty", "unit_price", "amount"):
            rec[f] = to_number(rec.get(f))
        for f in ("item_no", "name", "spec", "unit"):
            v = rec.get(f)
            rec[f] = None if v is None else re.sub(r"\s+", " ", str(v)).strip()

        name = rec.get("name")
        has_error = bool(errors)
        # 複價也要算進「有金額」：標單常見「一式」類項目（臨時假設工程、其他費用）
        # 只填複價、數量與單價留白，只看 qty/unit_price 會把這種列誤判成章節標題，
        # 導致該筆金額從覆核／造價／對帳／設計變更裡靜默消失，不會有任何錯誤訊息。
        has_money = (rec.get("qty") is not None or rec.get("unit_price") is not None
                     or rec.get("amount") is not None)
        no_number = not has_money

        if not name:
            rtype = "blank"
        elif SUBTOTAL_RE.match(_norm(name)):
            rtype = "subtotal"
        elif has_money or has_error:
            rtype = "item"
        elif (no_number and not rec.get("item_no") and not rec.get("unit")
              and last_type == "item" and last_item_idx is not None):
            # 無項次、無單位、無任何數字，且緊接在項目之後 -> 視為該項目的規格續行
            rtype = "note"
            prev = records[last_item_idx]
            prev["spec"] = f"{prev['spec']}；{name}" if prev.get("spec") else name
        else:
            rtype = "section"

        if rtype == "section":
            if L1_ITEM_NO_RE.match(_norm(rec.get("item_no") or "")):
                l1, l2 = name, None
            else:
                l2 = name

        rec["row_type"] = rtype
        rec["section_path"] = " > ".join(x for x in (l1, l2) if x)
        rec["formula_error"] = "; ".join(f"{f}:{e}" for f, e in errors.items()) if errors else None
        rec["src_row"] = i + 1
        records.append(rec)

        if rtype == "item":
            last_item_idx = len(records) - 1
        if rtype != "blank":
            last_type = rtype

    cols = ["item_no", "name", "spec", "unit", "qty", "unit_price", "amount",
            "row_type", "section_path", "formula_error", "src_row"]
    df = pd.DataFrame(records)
    for c in cols:
        if c not in df.columns:
            df[c] = None
    return df[cols]


def _row_amount(r) -> float | None:
    """取該列可用金額：優先原始複價，缺漏時以數量×單價補算。"""
    if not isna(r.get("amount")):
        return float(r["amount"])
    if not isna(r.get("qty")) and not isna(r.get("unit_price")):
        return round_half_up(r["qty"] * r["unit_price"], 0)
    return None


def pick_boq_sheet(path: str | Path | pd.ExcelFile) -> tuple[str | None, pd.DataFrame]:
    """掃描所有分頁，挑出「可計價項目最多」的一張當作明細分頁。

    標單常見「總表 + 細項」兩張分頁，總表每項都是「1 式 × 總價」，
    數量×單價恆等於複價，直接讀第一張分頁會讓覆核永遠是 0 筆異常。

    path 除了檔案路徑，也接受已開啟的 pd.ExcelFile（呼叫端接下來還要對同一份
    活頁簿做其他操作，例如 clean_boq／scan_formula_errors，可以自己開好
    ExcelFile 傳進來共用，避免重複開檔——見 clean_boq 的說明）；這種情況下
    這裡不會關閉呼叫端傳入的 ExcelFile，由呼叫端自行負責。

    回傳 (最佳分頁名稱, 掃描結果 DataFrame)。全部解析失敗時第一個值為 None。
    """
    rows = []
    xf = path if isinstance(path, pd.ExcelFile) else pd.ExcelFile(path)
    try:
        for sheet in xf.sheet_names:
            try:
                df = clean_boq(xf, sheet_name=sheet)
            except Exception as e:
                rows.append({"sheet": sheet, "item_count": 0, "section_count": 0,
                             "total_amount": None, "note": f"解析失敗：{e}"})
                continue
            items = df[df.row_type == "item"]
            amounts = [a for a in (_row_amount(r) for _, r in items.iterrows()) if a is not None]
            rows.append({
                "sheet": sheet,
                "item_count": len(items),
                "section_count": int((df.row_type == "section").sum()),
                "total_amount": round_half_up(sum(amounts), 0) if amounts else None,
                "note": "" if len(items) else "無可計價項目",
            })
    finally:
        if xf is not path:
            xf.close()

    scan = pd.DataFrame(rows)
    usable = scan[scan.item_count > 0]
    best = str(usable.sort_values("item_count", ascending=False).iloc[0]["sheet"]) if len(usable) else None
    return best, scan


def multi_sheet_warning(scan: pd.DataFrame, best: str | None, threshold: float = 0.3) -> str | None:
    """檢查「自動選一張分頁」是否可能漏掉大量內容；能就回傳警告訊息，不需要就回傳 None。

    很多真實標單是「電氣／空調／消防／給排水…各系統各自一個分頁」，跟「總表 + 單一細項」
    完全不同結構。這種情況下 pick_boq_sheet 選出的「最大分頁」只是其中一個系統，
    其餘系統會被整批漏掉，而且不會有任何錯誤訊息——比解析失敗更危險，因為報表看起來完全正常。

    判斷方式：扣掉選中的分頁後，其餘可用分頁的項目數仍佔全部的一定比例（預設 30%）以上，
    就代表內容分散在多張分頁，不應該只挑一張。
    """
    if best is None:
        return None
    usable = scan[scan.item_count > 0]
    if len(usable) < 2:
        return None
    total = int(usable["item_count"].sum())
    if total <= 0:
        return None
    best_count = int(usable.loc[usable.sheet == best, "item_count"].sum())
    remaining = total - best_count
    frac = remaining / total
    if frac < threshold:
        return None

    others = usable[usable.sheet != best].sort_values("item_count", ascending=False)
    top = "、".join(f"{r.sheet}({r.item_count})" for r in others.itertuples())
    return (
        f"偵測到 {len(usable)} 個分頁都有可計價項目，選定的「{best}」之外還有 {remaining} 筆"
        f"（佔全部 {frac:.0%}）分散在其他分頁：{top}。"
        "這通常代表各分頁是不同機電系統（電氣/空調/消防/給排水…各自一頁），也可能是"
        "同一份清單的成本版／數量版重複兩份——兩種情況都不能自動合併或只挑一張，"
        "否則會嚴重低估總金額，或把同一批項目算兩次。"
        "請改用批次模式（勾選全部分頁）逐一或合併分析，或用 --sheet 明確指定要分析哪一張。"
    )


def list_sheet_names(path: str | Path) -> list[str]:
    """列出 Excel 檔案中所有工作表名稱（唯讀開啟，不載入完整資料，適合大檔案）。

    舊版 .xls 走 xlrd、.xlsx 走 openpyxl；用 pandas.ExcelFile 讓引擎依副檔名
    自動選擇，避免遇到 .xls 時因為寫死 openpyxl 而直接丟例外。
    """
    with pd.ExcelFile(path) as xf:
        return list(xf.sheet_names)


def compare_sheet_structure(path_a: str | Path, path_b: str | Path,
                             threshold: float = 0.3) -> pd.DataFrame:
    """比對兩份 Excel 檔案（例如「發出去的基準版」vs「廠商回覆版」）的分頁結構落差。

    只看列數／欄數這種粗粒度訊號，不比對儲存格內容，也不知道「少的那些列是
    本來就沒有，還是被刪掉」——落差不等於錯誤，只是值得人工核對的訊號，不判斷
    對錯。常見情境：發標單模板給多家廠商回填報價，廠商複製貼上／刪列時把結構
    弄壞；這種粗粒度掃描不需要先通過表頭偵測，clean_boq 解析不出來的殘破檔案
    這裡照樣能跑，適合在深入解析前先做一次快速健檢。

    threshold: 列數或欄數變動幅度超過這個比例（預設 0.3＝30%）就標記提醒。

    回傳: sheet, in_a, in_b, rows_a, rows_b, row_change_pct,
          cols_a, cols_b, col_change_pct, flag
    flag: 'OK' / '僅存在於A' / '僅存在於B' / '結構落差超過門檻'
    """
    def stats(path):
        with pd.ExcelFile(path) as xf:
            return {name: xf.parse(name, header=None, dtype=object).shape
                    for name in xf.sheet_names}

    a, b = stats(path_a), stats(path_b)
    all_sheets = list(dict.fromkeys(list(a) + list(b)))

    def pct(base, new):
        return None if base == 0 else (new - base) / base

    rows = []
    for sn in all_sheets:
        in_a, in_b = sn in a, sn in b
        if in_a and not in_b:
            rows.append({"sheet": sn, "in_a": True, "in_b": False,
                         "rows_a": a[sn][0], "rows_b": None, "row_change_pct": None,
                         "cols_a": a[sn][1], "cols_b": None, "col_change_pct": None,
                         "flag": "僅存在於A"})
            continue
        if in_b and not in_a:
            rows.append({"sheet": sn, "in_a": False, "in_b": True,
                         "rows_a": None, "rows_b": b[sn][0], "row_change_pct": None,
                         "cols_a": None, "cols_b": b[sn][1], "col_change_pct": None,
                         "flag": "僅存在於B"})
            continue

        ra, ca = a[sn]
        rb, cb = b[sn]
        row_pct, col_pct = pct(ra, rb), pct(ca, cb)
        # base 為 0 時 pct() 只能回傳 None（除以零無法算百分比），但「一邊是 0、
        # 另一邊不是 0」本身就是最極端的結構落差（整張表從空變成有內容，或反過來），
        # 不能因為算不出百分比就放過，一定要標記，不能只靠下面的門檻比較。
        zero_flip_row = (ra == 0) != (rb == 0)
        zero_flip_col = (ca == 0) != (cb == 0)
        row_flag = zero_flip_row or (row_pct is not None and abs(row_pct) >= threshold)
        col_flag = zero_flip_col or (col_pct is not None and abs(col_pct) >= threshold)
        rows.append({
            "sheet": sn, "in_a": True, "in_b": True,
            "rows_a": ra, "rows_b": rb,
            "row_change_pct": None if row_pct is None else round(row_pct, 3),
            "cols_a": ca, "cols_b": cb,
            "col_change_pct": None if col_pct is None else round(col_pct, 3),
            "flag": "結構落差超過門檻" if (row_flag or col_flag) else "OK",
        })

    cols = ["sheet", "in_a", "in_b", "rows_a", "rows_b", "row_change_pct",
            "cols_a", "cols_b", "col_change_pct", "flag"]
    return pd.DataFrame(rows, columns=cols)


def batch_clean_and_verify(
    path: str | Path,
    sheet_names: list[str],
    tol: float = 1.0,
) -> dict[str, "pd.DataFrame | list[str]"]:
    """對多個分頁批次執行 clean_boq + verify_amount。

    單一分頁解析失敗不會中斷整批，只記錄該分頁的錯誤訊息並繼續處理下一頁
    （這點與逐頁手動操作不同：手動操作一頁失敗只影響那一頁，批次也維持同樣的隔離性）。

    回傳 dict，五個 key：
      "summary"       DataFrame，每個分頁一列：
                       sheet, status, item_count, section_count,
                       ok_count, mismatch_count, missing_qty_price_count,
                       missing_amount_count, subtotal_bad_count,
                       sheet_total_amount, error_message
      "items"         DataFrame，所有成功分頁的清整結果合併，第一欄為 "sheet"
      "bad"           DataFrame，所有成功分頁的覆核異常合併，第一欄為 "sheet"
      "subtotals"     DataFrame，所有成功分頁的章節合計核對結果，第一欄為 "sheet"
      "failed_sheets" list[str]，解析失敗的分頁名稱（詳細原因見 summary 的 error_message）
    """
    summary_rows = []
    all_items = []
    all_bad = []
    all_sub = []
    failed_sheets = []

    xf = pd.ExcelFile(path)   # 開一次檔，所有分頁共用（見 clean_boq 的說明；批次動輒十幾個分頁）
    for sheet in sheet_names:
        try:
            df = clean_boq(xf, sheet_name=sheet)
        except Exception as e:
            summary_rows.append({
                "sheet": sheet, "status": "解析失敗",
                "item_count": 0, "section_count": 0,
                "ok_count": 0, "mismatch_count": 0,
                "missing_qty_price_count": 0, "missing_amount_count": 0,
                "subtotal_bad_count": 0,
                "sheet_total_amount": None, "error_message": str(e),
            })
            failed_sheets.append(sheet)
            continue

        n_item = int((df.row_type == "item").sum())
        n_section = int((df.row_type == "section").sum())

        if n_item == 0:
            summary_rows.append({
                "sheet": sheet, "status": "解析出 0 筆可計價項目",
                "item_count": 0, "section_count": n_section,
                "ok_count": 0, "mismatch_count": 0,
                "missing_qty_price_count": 0, "missing_amount_count": 0,
                "subtotal_bad_count": 0,
                "sheet_total_amount": None, "error_message": "欄位對應可能不符，請檢查表頭",
            })
            failed_sheets.append(sheet)
            continue

        chk = verify_amount(df, tol=tol)
        flag_counts = chk.flag.value_counts().to_dict()
        items_tagged = df.copy()
        items_tagged.insert(0, "sheet", sheet)
        all_items.append(items_tagged)

        bad = chk[chk.flag != "OK"].copy()
        if len(bad):
            bad.insert(0, "sheet", sheet)
            all_bad.append(bad)

        sub = verify_section_totals(df, tol=tol)
        n_sub_bad = int((sub.flag == "合計不符").sum()) if len(sub) else 0
        if len(sub):
            sub.insert(0, "sheet", sheet)
            all_sub.append(sub)

        item_rows = df[df.row_type == "item"]
        # 逐列取「原始複價 → 數量×單價」，兩者皆缺的列會被排除並在覆核異常中另行列出。
        amounts = [a for a in (_row_amount(r) for _, r in item_rows.iterrows()) if a is not None]

        summary_rows.append({
            "sheet": sheet, "status": "成功",
            "item_count": n_item, "section_count": n_section,
            "ok_count": flag_counts.get("OK", 0),
            "mismatch_count": flag_counts.get("複價不符", 0),
            "missing_qty_price_count": flag_counts.get("缺數量或單價", 0),
            "missing_amount_count": flag_counts.get("缺複價（可由數量×單價補算）", 0),
            "subtotal_bad_count": n_sub_bad,
            "sheet_total_amount": round_half_up(sum(amounts), 0),
            "error_message": "",
        })

    xf.close()

    summary = pd.DataFrame(summary_rows)
    items = pd.concat(all_items, ignore_index=True) if all_items else pd.DataFrame()
    bad = pd.concat(all_bad, ignore_index=True) if all_bad else pd.DataFrame()
    subtotals = pd.concat(all_sub, ignore_index=True) if all_sub else pd.DataFrame()

    return {"summary": summary, "items": items, "bad": bad,
            "subtotals": subtotals, "failed_sheets": failed_sheets}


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
        if not isna(r.get("formula_error")):
            # 排最前面：這不是「資料沒填」，是檔案結構被破壞，兩者處理方式完全不同
            # （回頭找廠商 vs. 催他補資料），不能跟一般的缺值混在同一個理由裡。
            return f"公式錯誤（{r['formula_error']}）"
        if isna(r["qty"]) or isna(r["unit_price"]):
            return "缺數量或單價"
        if isna(r["amount"]):
            return "缺複價（可由數量×單價補算）"
        return "OK" if abs(r["diff"]) <= tol else "複價不符"

    items["flag"] = items.apply(flag, axis=1)
    return items


def verify_section_totals(df: pd.DataFrame, tol: float = 1.0) -> pd.DataFrame:
    """核對每個「小計／合計」列的金額與其涵蓋範圍內的明細加總。

    這是逐列覆核（verify_amount）抓不到的錯誤型態：明細被改過、合計沒跟著改，
    每一列的數量×單價都對，只有合計對不起來。

    合計的涵蓋範圍有兩種常見寫法，兩種都試，取對得上的那一種：
      區塊 = 上一個合計列之後的所有明細（適用逐節小計）
      大項 = 目前大項開始後的所有明細（適用大項底下先小計再合計）

    回傳: src_row, l1, covers_rows, label, stated_amount, item_count,
          block_sum, section_sum, basis, diff, flag
    covers_rows 標明實際加總了原檔的哪個列區間，異常時可直接回原檔對照。
    """
    block: list[float] = []
    section: list[float] = []
    block_from: int | None = None
    l1_name = ""
    rows = []

    for _, r in df.iterrows():
        rtype = r["row_type"]
        sec = "" if isna(r.get("section_path")) else str(r.get("section_path") or "")
        if rtype == "section" and " > " not in sec:
            section = []                      # 進入新的大項
            l1_name = r["name"]
        elif rtype == "item":
            a = _row_amount(r)
            if a is not None:
                if block_from is None:
                    block_from = int(r["src_row"])
                block.append(a)
                section.append(a)
        elif rtype == "subtotal":
            stated = None if isna(r.get("amount")) else float(r["amount"])
            bsum, ssum = round_half_up(sum(block), 0), round_half_up(sum(section), 0)

            if stated is None:
                basis, diff, flag = "", None, "合計列無金額"
            elif not block:
                basis, diff, flag = "", None, "無明細可比對"
            elif abs(stated - bsum) <= tol:
                basis, diff, flag = "區塊", round_half_up(stated - bsum, 2), "OK"
            elif abs(stated - ssum) <= tol:
                basis, diff, flag = "大項", round_half_up(stated - ssum, 2), "OK"
            else:
                basis, diff, flag = "區塊", round_half_up(stated - bsum, 2), "合計不符"

            rows.append({
                "src_row": r["src_row"],
                "l1": l1_name,
                "covers_rows": f"{block_from}-{int(r['src_row']) - 1}" if block_from else "",
                "label": r["name"],
                "stated_amount": stated,
                "item_count": len(block),
                "block_sum": bsum,
                "section_sum": ssum,
                "basis": basis,
                "diff": diff,
                "flag": flag,
            })
            block = []
            block_from = None

    cols = ["src_row", "l1", "covers_rows", "label", "stated_amount", "item_count",
            "block_sum", "section_sum", "basis", "diff", "flag"]
    return pd.DataFrame(rows, columns=cols)


def compare_totals(summary: pd.DataFrame, detail: pd.DataFrame, tol: float = 1.0) -> pd.DataFrame:
    """交叉核對「總表的大項金額」與「明細分頁同名大項的逐項加總」。

    summary: 總表分頁的 clean_boq 結果（每個大項一列）
    detail : 明細分頁的 clean_boq 結果（用 section_path 的第一段當大項名稱）

    回傳: name, summary_amount, detail_amount, detail_item_count, diff, flag
    """
    s_amt: dict[str, tuple[str, float]] = {}
    for _, r in summary[summary.row_type == "item"].iterrows():
        a = _row_amount(r)
        if r["name"] and a is not None:
            s_amt[_norm(r["name"])] = (r["name"], a)

    d_amt: dict[str, list] = {}
    for _, r in detail[detail.row_type == "item"].iterrows():
        l1 = (r.get("section_path") or "").split(" > ")[0].strip()
        a = _row_amount(r)
        if not l1 or a is None:
            continue
        k = _norm(l1)
        cur = d_amt.setdefault(k, [l1, 0.0, 0])
        cur[1] += a
        cur[2] += 1

    rows = []
    for k in list(s_amt) + [k for k in d_amt if k not in s_amt]:
        name = s_amt[k][0] if k in s_amt else d_amt[k][0]
        sa = s_amt[k][1] if k in s_amt else None
        da = round_half_up(d_amt[k][1], 0) if k in d_amt else None
        n = d_amt[k][2] if k in d_amt else 0

        if sa is None:
            diff, flag = None, "僅見於明細（總表漏列）"
        elif da is None:
            diff, flag = None, "僅見於總表（明細漏列）"
        else:
            diff = round_half_up(sa - da, 2)
            flag = "OK" if abs(diff) <= tol else "總表與明細不符"

        rows.append({"name": name, "summary_amount": sa, "detail_amount": da,
                     "detail_item_count": n, "diff": diff, "flag": flag})

    cols = ["name", "summary_amount", "detail_amount", "detail_item_count", "diff", "flag"]
    return pd.DataFrame(rows, columns=cols)


# ---------------------------------------------------------------- 3. 造價分析

SYSTEM_KEYWORDS: dict[str, list[str]] = {
    # 注意: 關鍵字不可過度泛用。例如「配線」同時出現在「電力配線」與「網路配線」，
    # 會造成誤判，故只保留「電力配線」。新增關鍵字前務必檢查是否與其他系統衝突。
    # 每個系統務必包含「系統自己的名稱」，否則像「電氣設備工程」這種章節名反而會落入未分類。
    "電氣": ["電氣", "電力", "配電盤", "電纜", "電線", "導線管", "開關", "插座", "燈具",
             "照明", "變壓器", "發電機", "不斷電", "ups", "匯流排", "接地", "電錶", "電力配線"],
    "給排水衛生": ["給排水", "給水", "排水", "衛生", "污水", "廢水", "衛生器材", "水管",
                   "泵浦", "水錶", "化糞", "馬桶", "面盆", "熱水"],
    # 「探測器」「交換器」這類詞刻意不收：熱交換器屬空調、溫度探測器屬空調，
    # 收了會誤判。這類靠 classify_system 的章節 fallback 處理即可。
    "消防": ["消防", "撒水", "泡沫", "滅火", "警報", "受信總機", "消防栓", "排煙",
             "偵煙", "火警"],
    "空調": ["空調", "冷氣", "通風", "冰水", "風管", "送風機", "箱型", "冷媒", "vrf",
             "ahu", "fcu", "冷卻水塔", "分離式"],
    "弱電": ["弱電", "電話", "網路", "對講", "監視", "門禁", "廣播", "cctv", "光纖",
             "資訊插座"],
    "昇降設備": ["昇降", "電梯", "昇降機", "手扶梯"],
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


def classify_items(items: pd.DataFrame) -> tuple[list[str], list[str]]:
    """對明細列判系統別：先用品名＋規格，判不出來時退回該列所屬章節名稱。

    像「UPS 主機」「核心交換器」「保溫材料」這種從品名看不出系統別的項目，
    靠章節（壹 電氣設備工程 / 貳 弱電設備工程 …）就能正確歸位，
    這比不斷往關鍵字表塞新詞安全得多。

    回傳 (systems, sources)，sources 為「品名規格」或「章節」或「未分類」。
    """
    systems, sources = [], []
    for _, r in items.iterrows():
        sys_ = classify_system(f"{r.get('name') or ''} {r.get('spec') or ''}")
        src = "品名規格"
        if sys_ == "未分類":
            sec = r.get("section_path")
            if not isna(sec) and sec:
                sys_ = classify_system(str(sec))
                src = "章節" if sys_ != "未分類" else "未分類"
            else:
                src = "未分類"
        systems.append(sys_)
        sources.append(src)
    return systems, sources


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
    items["system"], items["system_source"] = classify_items(items)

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


# ---------------------------------------------------------- 3b. 歷史單價比對

# 這類品名是財務彙總／人工費用科目，不是實際材料或設備，不該拿去跟材料單價比。
# 「工資」這種標籤在歷史資料庫裡本來就可能來自不同專案、不同規模的工程各自彙總,
# 隨便一筆標單自己的工資總額（動輒百萬）除以資料庫裡某筆工資中位數,比出來的
# 倍數毫無意義卻長得很像真的異常，必須先排除，不能等使用者自己看出來是誤判。
GENERIC_COST_LABELS = {
    "工資", "人工費", "人工", "運雜費", "運什費", "運費", "雜費", "雜項", "管理費",
    "利潤", "稅金", "營業稅", "保險費", "工程保險費", "規費", "清運費",
    "假設工程", "安全衛生費", "勞工安全衛生費", "施工費", "包商利潤", "合計", "小計", "總計",
}


def _is_generic_cost_label(name: str) -> bool:
    """判斷品名是不是財務彙總／人工費用科目，而不只是「剛好等於」。

    標單裡常見「排煙機安裝工資」「風管製作工資」甚至「冷媒管配管工資（含無氧
    焊工料）」這種複合詞、還帶備註，本質上還是工資（人力費用），只是前後加了
    任務描述——用「包含」而不是「結尾符合」來判斷，因為這是排除名單，判斷錯了
    頂多是少比對一筆（覆蓋率降低），不會像比對邏輯那樣把不相關的東西湊成一個
    錯誤數字，用寬鬆一點的比對安全，不需要像歷史資料庫比對那樣嚴格。
    「運什費」是「運雜費」常見的另一種寫法（什／雜），實測真實標單有這種寫法，
    兩個都收進清單，不做同音／形近字模糊比對——模糊比對容易誤傷真正的材料品名。
    """
    n = _norm(name)
    return any(lbl in n for lbl in GENERIC_COST_LABELS)


# 章節彙總列的項次常用角括號（<一>、<二>、<三>…）跟真正的項次區分，
# 這種列即使有填單價，代表的也是「整個子項目彙總成一筆」，不是單一材料的單價
# ——實測「緊急廣播設備工程 <三> 式 1 11,185,085」比對到歷史資料庫裡某筆單一元件
# 的中位數 15,858，比值 705 倍，看起來像離譜的異常，其實是拿彙總金額跟單價比，
# 範疇就不對，跟財務彙總科目是同一種錯誤，只是判斷依據不同（這裡看 item_no 格式
# 而不是品名）。
CATEGORY_ROLLUP_ITEM_NO_RE = re.compile(r"^[<〈][^<>〈〉]+[>〉]$")
LUMP_SUM_UNITS = {"式", "批"}   # 台灣標單常見的「整批/整項」單位，跟「只/支/台/組」這種
                                 # 實體計數單位不同；只有跟角括號項次同時出現才視為彙總列，
                                 # 避免誤傷「施工防護費 式 1」這種本來就是單一小項的列。


def _is_category_rollup(item_no, unit) -> bool:
    """判斷是不是「章節彙總列」而非單一材料/設備——item_no 用角括號包住，
    且單位是「式/批」這種整批單位，兩個條件同時成立才排除，避免過度排除。
    """
    if not item_no or not unit or not CATEGORY_ROLLUP_ITEM_NO_RE.match(str(item_no).strip()):
        return False
    return _norm(unit) in LUMP_SUM_UNITS


def load_price_history(path: str | Path) -> pd.DataFrame:
    """讀取歷史報價資料庫 CSV（批次報價整理工具的產出，例如「機電工程材料歷史價格資料庫」）。

    必要欄位：品名、未稅單價。選用欄位 系統大類 有的話會拿來縮小 check_price_outliers
    的比對範圍、提高準確度；沒有就退回全庫比對。單價一律吃 to_number()，跟標單共用
    同一套數字解析（全形、千分位、貨幣符號、殘留文字一律拒收），不是另外刻一套。
    """
    df = pd.read_csv(path, encoding="utf-8-sig", dtype=object)
    if "品名" not in df.columns or "未稅單價" not in df.columns:
        raise ValueError(f"歷史價格資料庫缺少必要欄位（品名／未稅單價）；實際欄位為 {list(df.columns)}")
    df = df.copy()
    df["未稅單價"] = df["未稅單價"].apply(to_number)
    return df[df["未稅單價"].notna() & df["品名"].notna()].reset_index(drop=True)


def check_price_outliers(
    df: pd.DataFrame,
    price_db: pd.DataFrame,
    low_ratio: float = 0.5,
    high_ratio: float = 2.0,
    min_history: int = 2,
) -> pd.DataFrame:
    """拿標單項目的單價，跟歷史報價資料庫比對，抓出明顯偏離行情的項目。

    比對方式是關鍵字比對，不是精確料號比對，只能抓出「差很多、值得多看一眼」的訊號：
      1. 品名正規化後完全相等 -> 直接命中，不分系統。
      2. 沒有完全相等時，退到「同系統別」（用 classify_system 判斷這個標單項目屬於
         哪個機電系統，縮小比對範圍，避免電氣項目比對到空調的同名零件）的歷史記錄裡，
         找「歷史品名是這個項目品名的子字串，或反過來」的記錄——資料庫沒有 系統大類
         欄位時退回全庫比對。

    命中的歷史記錄取未稅單價的中位數當「行情」，用 unit_price/中位數 的比值判斷：
    低於 low_ratio 標「單價明顯偏低」，高於 high_ratio 標「單價明顯偏高」。
    命中筆數 < min_history 時中位數不具代表性，一律標「歷史筆數過少」不判定；
    完全比對不到就標「無歷史資料」——不會硬湊一個判斷出來，比對覆蓋率本來就有限，
    比對不到是常態，不是程式錯誤。品名是「工資」「運雜費」這類財務彙總科目的
    （見 GENERIC_COST_LABELS）直接跳過，不納入比對——這種標籤在資料庫裡可能
    來自完全不同規模的專案，拿標單自己的分項總額去除歷史單筆中位數，比出來的
    倍數長得像異常，其實是拿彙總金額跟單價比，範疇就不對。

    回傳: src_row, item_no, name, spec, unit_price,
          hist_median, hist_min, hist_max, hist_count, matched_names, ratio, flag
    matched_names: 命中的歷史品名（去重，最多列 3 個），方便判斷比對是否合理，
                   不要求使用者盲目相信一個比值。
    """
    price_db = price_db.copy()
    price_db["_name_norm"] = price_db["品名"].map(_norm)
    has_system = "系統大類" in price_db.columns

    exact_idx: dict[str, list[tuple[str, float]]] = {}
    for hn, hname, p in zip(price_db["_name_norm"], price_db["品名"], price_db["未稅單價"]):
        exact_idx.setdefault(hn, []).append((hname, p))

    all_pool = list(zip(price_db["_name_norm"], price_db["品名"], price_db["未稅單價"]))
    system_pools: dict[str, list[tuple[str, str, float]]] = {}
    unlabeled_pool: list[tuple[str, str, float]] = []
    if has_system:
        sys_col = price_db["系統大類"]
        has_label = sys_col.notna() & (sys_col.astype(str).str.strip() != "")
        # 系統大類是空白/NaN 的歷史列不知道屬於哪個系統，groupby 預設會把它們整批丟掉；
        # 與其讓它們完全比對不到（只能靠精確比對撿到），不如當成「不限系統」，
        # 讓每個系統的模糊比對都納入考慮。
        for sys_name, grp in price_db[has_label].groupby("系統大類"):
            system_pools[sys_name] = list(zip(grp["_name_norm"], grp["品名"], grp["未稅單價"]))
        unlabeled_pool = list(zip(
            price_db.loc[~has_label, "_name_norm"],
            price_db.loc[~has_label, "品名"],
            price_db.loc[~has_label, "未稅單價"],
        ))

    def find_matches(name: str, system: str) -> list[tuple[str, float]]:
        n = _norm(name)
        if n in exact_idx:
            return exact_idx[n]
        pool = system_pools.get(system, []) + unlabeled_pool if has_system else all_pool
        return [(hname, p) for hn, hname, p in pool if len(hn) >= 2 and (hn in n or n in hn)]

    rows = []
    for _, r in df[df["row_type"] == "item"].iterrows():
        name = r.get("name")
        if not name:
            continue
        if _is_generic_cost_label(name):
            rows.append({
                "src_row": r.get("src_row"), "item_no": r.get("item_no"),
                "name": name, "spec": r.get("spec"), "unit_price": r.get("unit_price"),
                "hist_median": None, "hist_min": None, "hist_max": None,
                "hist_count": 0, "matched_names": "", "ratio": None,
                "flag": "財務彙總科目，不納入比對",
            })
            continue
        if _is_category_rollup(r.get("item_no"), r.get("unit")):
            rows.append({
                "src_row": r.get("src_row"), "item_no": r.get("item_no"),
                "name": name, "spec": r.get("spec"), "unit_price": r.get("unit_price"),
                "hist_median": None, "hist_min": None, "hist_max": None,
                "hist_count": 0, "matched_names": "", "ratio": None,
                "flag": "章節彙總列（整項/式），非單一材料單價，不納入比對",
            })
            continue

        system = classify_system(f"{name or ''} {r.get('spec') or ''}")
        matches = find_matches(name, system)
        prices = [p for _, p in matches]
        up = r.get("unit_price")

        if not prices:
            flag, median, ratio = "無歷史資料", None, None
        else:
            median = float(pd.Series(prices).median())
            if len(prices) < min_history:
                flag, ratio = f"歷史筆數過少（n={len(prices)}）", None
            elif isna(up):
                flag, ratio = "缺單價無法比對", None
            elif median == 0:
                # 中位數剛好是 0（例如免費供料、資料佔位）時 up/median 會除以零，
                # 且比值本身不具意義；但確實有比對到歷史記錄，不能跟「無歷史資料」混為一談。
                ratio = None
                flag = "歷史單價為 0，比值不具意義，需人工複核"
            else:
                ratio = round(up / median, 2)
                if ratio < low_ratio:
                    flag = "單價明顯偏低"
                elif ratio > high_ratio:
                    flag = "單價明顯偏高"
                else:
                    flag = "OK（行情內）"

        matched_names = "、".join(dict.fromkeys(hn for hn, _ in matches).keys())
        if len(set(hn for hn, _ in matches)) > 3:
            shown = list(dict.fromkeys(hn for hn, _ in matches))[:3]
            matched_names = "、".join(shown) + f" 等 {len(set(hn for hn, _ in matches))} 種品名"

        rows.append({
            "src_row": r.get("src_row"), "item_no": r.get("item_no"),
            "name": name, "spec": r.get("spec"), "unit_price": up,
            "hist_median": round_half_up(median, 0) if median is not None else None,
            "hist_min": round_half_up(min(prices), 0) if prices else None,
            "hist_max": round_half_up(max(prices), 0) if prices else None,
            "hist_count": len(prices), "matched_names": matched_names,
            "ratio": ratio, "flag": flag,
        })

    cols = ["src_row", "item_no", "name", "spec", "unit_price", "hist_median",
            "hist_min", "hist_max", "hist_count", "matched_names", "ratio", "flag"]
    return pd.DataFrame(rows, columns=cols)


# ------------------------------------------------------------ 3c. 標單轉 WBS 格式

# 系統別 -> WBS 字首代碼。跟 sap_reconcile.py / test_gui_logic.py demo 資料裡
# 既有的 E-01／P-01／F-01／A-01 命名習慣一致（電氣/給排水/消防/空調），
# 弱電與昇降設備是本函式新增的兩類，沿用同一套「英文字母 + 流水號」風格。
WBS_SYSTEM_CODE: dict[str, str] = {
    "電氣": "E", "給排水衛生": "P", "消防": "F", "空調": "A",
    "弱電": "T", "昇降設備": "L", "未分類": "X",
}


def boq_to_wbs(df: pd.DataFrame, project_code: str = "WBS") -> pd.DataFrame:
    """把 clean_boq() 的明細列轉成「WBS 格式」的示意性資料表。

    WBS_ELEMENT 是本函式依「系統別 + 該系統內第幾筆」自動產生的示意編碼
    （例如 WBS-E-001、WBS-P-002），不是任何公司既有的 WBS 編碼規則，正式
    使用前必須依專案實際 WBS 規則調整（見 boq_to_wbs 呼叫端的說明）。

    標單階段還沒有廠商／採購單（決標後才有），PURCHASING_DOC / VENDOR_NAME
    欄位保留空白，只轉換標單本身就有的資訊：品名規格、數量、單位、單價。

    回傳欄位: WBS_ELEMENT, MATERIAL_DESCRIPTION, QUANTITY, BASE_UNIT_OF_MEASURE,
             UNIT_PRICE, AMOUNT, CURRENCY, SYSTEM, PURCHASING_DOC, VENDOR_NAME,
             SRC_ITEM_NO, SRC_SECTION, SRC_ROW
    """
    cols = ["WBS_ELEMENT", "MATERIAL_DESCRIPTION", "QUANTITY", "BASE_UNIT_OF_MEASURE",
            "UNIT_PRICE", "AMOUNT", "CURRENCY", "SYSTEM", "PURCHASING_DOC", "VENDOR_NAME",
            "SRC_ITEM_NO", "SRC_SECTION", "SRC_ROW"]

    items = df[df["row_type"] == "item"].copy()
    if items.empty:
        return pd.DataFrame(columns=cols)

    items["system"], _src = classify_items(items)

    seq: dict[str, int] = {}
    codes = []
    for sys_ in items["system"]:
        letter = WBS_SYSTEM_CODE.get(sys_, "X")
        seq[letter] = seq.get(letter, 0) + 1
        codes.append(f"{project_code}-{letter}-{seq[letter]:03d}")

    names = items["name"].fillna("").astype(str)
    specs = items["spec"].fillna("").astype(str)
    desc = [f"{n.strip()} {s.strip()}".strip() for n, s in zip(names, specs)]

    out = pd.DataFrame({
        "WBS_ELEMENT": codes,
        "MATERIAL_DESCRIPTION": desc,
        "QUANTITY": items["qty"].values,
        "BASE_UNIT_OF_MEASURE": items["unit"].values,
        "UNIT_PRICE": items["unit_price"].values,
        "AMOUNT": items["amount"].values,
        "CURRENCY": "TWD",
        "SYSTEM": items["system"].values,
        "PURCHASING_DOC": None,
        "VENDOR_NAME": None,
        "SRC_ITEM_NO": items["item_no"].values,
        "SRC_SECTION": items["section_path"].values,
        "SRC_ROW": items["src_row"].values,
    }, columns=cols)
    return out


# ------------------------------------------------------------ 3d. 標單轉歷史價格資料庫

# 目標欄位對照到「機電工程材料歷史價格資料庫」既有 CSV 範本的欄名與順序。
# 這是配合使用者既有表格格式設計的匯入功能，不是通用 schema——換一份範本時
# 這裡跟著改就好，不需要另外弄一套 field_mapping.yaml 那種可設定檔案。
PRICE_DB_COLUMNS = [
    "序號", "更新時間", "系統大類", "系統子類", "廠商簡稱", "廠商全名", "報價編號",
    "品名", "規格", "未稅單價", "含稅單價", "單位", "品牌備註", "來源檔案",
]


def boq_to_price_db(
    df: pd.DataFrame,
    source_filename: str = "",
    update_date: str | None = None,
    tax_rate: float = 0.05,
) -> pd.DataFrame:
    """把 clean_boq() 的明細列，填入「機電工程材料歷史價格資料庫」既有 CSV 範本的欄位。

    對照關係：
      系統大類   - 沿用 classify_items() 的系統別判斷（跟「系統別造價」同一套邏輯）
      系統子類   - section_path 的第二層章節名稱（沒有次層時留空）
      未稅單價   - 標單原始單價
      含稅單價   - 未稅單價 × (1 + tax_rate)，四捨五入到整數
      品牌備註   - 借用 spec（規格續行文字常包含「同等品」廠牌列表）
      廠商簡稱／廠商全名／報價編號 - 標單階段本來就沒有這些資訊，留空，不編造
      序號       - 依明細列順序流水編號
      更新時間   - 預設當天日期，可用 update_date 覆寫（例如展示/測試要固定日期時）
      來源檔案   - 呼叫端傳入的檔名，供追溯這筆資料是哪份標單填進來的

    回傳欄位順序固定為 PRICE_DB_COLUMNS，跟現有 CSV 範本一致，可直接 append 進既有資料庫。
    """
    items = df[df["row_type"] == "item"].copy()
    if items.empty:
        return pd.DataFrame(columns=PRICE_DB_COLUMNS)

    items["system"], _src = classify_items(items)
    sub_system = items["section_path"].fillna("").apply(
        lambda s: s.split(" > ")[1].strip() if " > " in s else ""
    )

    def taxed(v):
        return None if isna(v) else round_half_up(float(v) * (1 + tax_rate), 0)

    out = pd.DataFrame({
        "序號": range(1, len(items) + 1),
        "更新時間": update_date or date.today().isoformat(),
        "系統大類": items["system"].values,
        "系統子類": sub_system.values,
        "廠商簡稱": "",
        "廠商全名": "",
        "報價編號": "",
        "品名": items["name"].values,
        "規格": items["spec"].fillna("").values,
        "未稅單價": items["unit_price"].values,
        "含稅單價": [taxed(v) for v in items["unit_price"]],
        "單位": items["unit"].values,
        "品牌備註": items["spec"].fillna("").values,
        "來源檔案": source_filename,
    }, columns=PRICE_DB_COLUMNS)
    return out


# ---------------------------------------------------------------- 4. 設計變更檢核

def _key(r) -> str:
    """比對鍵：章節 + 項次；項次缺漏時退回 章節 + 品名|規格|單位。

    中式標單的項次只在章節內唯一（每個 <一><二> 底下都從 1 重新編），
    只用項次當鍵一定會撞號，整份比對會直接被判定為「項次不唯一」而失敗，
    所以一律加上 section_path 當前綴。
    """
    sec = r.get("section_path")
    sec = "" if isna(sec) else _norm(sec)
    if r["item_no"]:
        return f"{sec}#NO:{_norm(r['item_no'])}"
    return f"{sec}#{_text_key(r)}"


def _text_key(r) -> str:
    """不含章節的文字鍵，供第二輪救援配對使用。"""
    return "TX:" + "|".join(_norm(r[c]) if r[c] else "" for c in ("name", "spec", "unit"))


def diff_boq(old: pd.DataFrame, new: pd.DataFrame, price_tol: float = 0.01) -> pd.DataFrame:
    """比對兩版標單，輸出變更明細與金額差額。

    change_type: 無法比對（項次重複） / 新增 / 刪除 / 數量變更 / 單價變更 /
                 數量及單價變更 / 無變更

    「無法比對（項次重複）」：同一版標單裡（舊版或新版任一邊）有多筆項目共用
    同一個比對鍵——常見於設備清單用「·」「無」這類佔位符當項次、或多筆項目
    的品名規格單位剛好完全相同——這種情況沒辦法判斷哪一筆對應到哪一筆。
    做法是把這些模糊的項目原樣列出來交給人工看，不會用猜的配對，也不會因為
    一小部分模糊項目（實測真實標單曾佔全部項目的 7%）就讓其餘能唯一辨識的
    項目也一起比對不出來。
    """
    o = old[old["row_type"] == "item"].copy()
    n = new[new["row_type"] == "item"].copy()
    o["_k"] = o.apply(_key, axis=1)
    n["_k"] = n.apply(_key, axis=1)

    def amt(q, p, a):
        """算不出金額時回傳 None，不能硬湊 0——湊成 0 會讓「金額不明」的項目在
        amount_delta 裡看起來像是「變更成 0 元」，跟真的降價到 0 元混在一起分不出來。
        """
        if not isna(a):
            return float(a)
        if not isna(q) and not isna(p):
            return round_half_up(q * p, 0)
        return None

    # 同一版內部就重複的鍵，直接歸類成「無法比對」，不進入下面的合併／救援流程，
    # 避免被誤配到另一版某一筆剛好同鍵的項目上。
    unresolved_rows = []
    o_dup, n_dup = o["_k"].duplicated(keep=False), n["_k"].duplicated(keep=False)
    for df_side, side, label in ((o[o_dup], "old", "舊版"), (n[n_dup], "new", "新版")):
        counts = df_side["_k"].value_counts()
        for _, r in df_side.iterrows():
            a = amt(r.get("qty"), r.get("unit_price"), r.get("amount"))
            unresolved_rows.append({
                "change_type": "無法比對（項次重複）",
                "section_path": r.get("section_path"),
                "item_no": r.get("item_no"),
                "name": r.get("name"),
                "unit": r.get("unit"),
                "qty_old": r.get("qty") if side == "old" else None,
                "qty_new": r.get("qty") if side == "new" else None,
                "price_old": r.get("unit_price") if side == "old" else None,
                "price_new": r.get("unit_price") if side == "new" else None,
                "amount_old": a if side == "old" else 0.0,
                "amount_new": a if side == "new" else 0.0,
                "amount_delta": None,
                "note": (f"「{label}」同一鍵值重複出現 {int(counts[r['_k']])} 次，"
                         "項次／描述不足以判斷對應到哪一筆，需人工比對"),
            })
    o, n = o[~o_dup], n[~n_dup]

    # 第二輪救援：章節改名／整併或項次重編時，同一個項目的鍵會在新舊版對不起來，
    # 直接輸出會變成「刪除一筆 + 新增一筆」。對配不到的殘餘列，改用不含章節的
    # 品名|規格|單位 再配一次；只在新舊兩邊都唯一時才認定，避免誤配。
    matched = set(o["_k"]) & set(n["_k"])
    o_left = o[~o["_k"].isin(matched)]
    n_left = n[~n["_k"].isin(matched)]
    rescued: set[str] = set()
    if len(o_left) and len(n_left):
        ot, nt = o_left.apply(_text_key, axis=1), n_left.apply(_text_key, axis=1)
        oc, nc = ot.value_counts(), nt.value_counts()
        o_by_text = {t: i for i, t in ot.items()}
        for idx, t in nt.items():
            if oc.get(t, 0) == 1 and nc.get(t, 0) == 1:
                k = o.at[o_by_text[t], "_k"]
                n.at[idx, "_k"] = k
                rescued.add(k)

    m = o.merge(n, on="_k", how="outer", suffixes=("_old", "_new"), indicator=True)

    rows = list(unresolved_rows)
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

        # 「新增」／「刪除」的那一側本來就不存在，金額是確定的 0（不是資料缺漏），
        # 只有兩版都真的有這筆項目、但缺數量/單價/複價時，才是 amt() 該回傳 None
        # 的「金額不明」情況——這兩種狀況混在一起算會導致新增/刪除的差額整筆消失。
        if r["_merge"] == "left_only":
            a_old = amt(r.get("qty_old"), r.get("unit_price_old"), r.get("amount_old"))
            a_new = 0.0
        elif r["_merge"] == "right_only":
            a_old = 0.0
            a_new = amt(r.get("qty_new"), r.get("unit_price_new"), r.get("amount_new"))
        else:
            a_old = amt(r.get("qty_old"), r.get("unit_price_old"), r.get("amount_old"))
            a_new = amt(r.get("qty_new"), r.get("unit_price_new"), r.get("amount_new"))
        amount_delta = None if (a_old is None or a_new is None) else round_half_up(a_new - a_old, 0)

        notes = []
        if r["_k"] in rescued:
            notes.append("章節或項次異動（以品名規格單位配對）")
        if amount_delta is None:
            notes.append("金額缺失（缺複價，且數量或單價至少一項缺漏），無法計算變更差額")

        rows.append({
            "change_type": ctype,
            "section_path": first_valid(r.get("section_path_new"), r.get("section_path_old")),
            "item_no": first_valid(r.get("item_no_new"), r.get("item_no_old")),
            "name": first_valid(r.get("name_new"), r.get("name_old")),
            "unit": first_valid(r.get("unit_new"), r.get("unit_old")),
            "qty_old": r.get("qty_old"), "qty_new": r.get("qty_new"),
            "price_old": r.get("unit_price_old"), "price_new": r.get("unit_price_new"),
            "amount_old": a_old, "amount_new": a_new,
            "amount_delta": amount_delta,
            "note": "；".join(notes),
        })

    out = pd.DataFrame(rows)
    order = ["無法比對（項次重複）", "新增", "刪除", "數量及單價變更", "數量變更", "單價變更", "無變更"]
    out["_o"] = out["change_type"].map({k: i for i, k in enumerate(order)})
    return (out.sort_values(["_o", "section_path", "item_no"], na_position="last")
               .drop(columns="_o").reset_index(drop=True))
