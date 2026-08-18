"""
sap_reconcile.py — SAP 匯出報表清整與「預算 vs 實際」差異比對

適用情境: 由 SAP 前台（例如專案實際成本明細、採購訂單清單）匯出 XLSX/CSV，
          用 Python 與自建預算表對帳，找出超支/未請款的 WBS。

為什麼走「匯出檔」這條路:
  - 不需要 RFC 權限或連線帳號，資安風險最低，最容易在公司環境落地。
  - SAP 官方的 Python RFC 綁定 PyRFC 已停止維護（見回覆說明），不建議新專案採用。

環境需求: pip install pandas openpyxl
"""

from __future__ import annotations

import re
from pathlib import Path

import pandas as pd

from mep_toolkit import to_number

# SAP 匯出常見的數字格式：尾隨負號（1,234.56-）、全形空白、全形負號（併入 to_number 處理）
TRAILING_MINUS = re.compile(r"^(.*?)\s*-$")

# 匯出檔常在底部帶「小計／合計／總計／Total」列，這種列的 wbs 欄位有字，
# 不會被「wbs 空白」的過濾條件擋掉；若不額外過濾會被當成一筆真實成本，
# 讓對應（或整份）金額被重複計入一次。
TOTAL_ROW_RE = re.compile(r"^(小計|合計|總計|grand[\s]?total|total)$", re.IGNORECASE)


def is_total_row(text: str | None) -> bool:
    """判斷一段文字是否是「小計／合計／總計／Total」這類彙總列標籤。"""
    if not text:
        return False
    return bool(TOTAL_ROW_RE.match(re.sub(r"\s+", "", str(text))))


def sap_number(v, decimal_comma: bool = False) -> float | None:
    """解析 SAP 匯出的金額字串。

    核心數字解析（全形數字/符號、千分位、貨幣符號、殘留文字一律拒收）交給
    mep_toolkit.to_number 處理，這裡只疊加 SAP 匯出特有的兩種格式：
      - 尾隨負號（1,234.56-），直接 float() 會失敗，to_number 也不吃這個格式
      - decimal_comma=True 時的歐陸格式（1.234.567,89）

    改用共用解析器後，殘留非數字字元（例如「小計 2,340,000」）會回傳 None，
    不會像舊版 re.sub(r"[^\d.]","",s) 那樣把文字默默吃掉、湊出一個錯誤的數字；
    全形負號「－」與全形括號負數也一併吃得到（舊版只矇到全形數字）。
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)

    s = str(v).strip().replace("\u3000", "").replace(" ", "")
    s = s.replace("\uff0d", "-")   # \u5168\u5f62\u8ca0\u865f\u300c\uff0d\u300d-> \u534a\u5f62\uff0c\u8b93\u4e0b\u9762\u7684\u5224\u65b7\u6293\u5f97\u5230
    if s.lower() in {"", "-", "--"}:
        return None

    neg = False
    m = TRAILING_MINUS.match(s)
    if m:
        neg, s = True, m.group(1)
    if s.startswith("-"):
        neg, s = True, s[1:]

    if decimal_comma:
        s = s.replace(".", "").replace(",", ".")

    x = to_number(s)
    if x is None:
        return None
    return -x if neg else x


def load_sap_export(
    path: str | Path,
    col_map: dict[str, str],
    amount_cols: tuple[str, ...] = ("actual",),
    decimal_comma: bool = False,
    header_row: int = 0,
) -> pd.DataFrame:
    """讀入 SAP 匯出檔並改成標準欄名。

    col_map: {SAP 匯出的原始欄名: 標準欄名}，例如
             {"WBS 要素": "wbs", "成本項目": "cost_element", "實際金額": "actual"}
    header_row: SAP 匯出常在上方帶標題列，用這個參數指定真正的表頭在第幾列（0-based）。
    """
    path = Path(path)
    if path.suffix.lower() in {".csv", ".txt"}:
        df = pd.read_csv(path, header=header_row, dtype=object, encoding="utf-8-sig")
    else:
        df = pd.read_excel(path, header=header_row, dtype=object)

    df.columns = [re.sub(r"\s+", "", str(c)) for c in df.columns]
    cm = {re.sub(r"\s+", "", k): v for k, v in col_map.items()}

    missing = [k for k in cm if k not in df.columns]
    if missing:
        raise ValueError(f"匯出檔缺少欄位 {missing}；實際欄位為 {list(df.columns)}")

    out = df[list(cm)].rename(columns=cm).copy()
    for c in amount_cols:
        if c in out.columns:
            out[c] = [sap_number(v, decimal_comma) for v in out[c]]
    for c in out.columns:
        if c not in amount_cols:
            out[c] = [None if pd.isna(v) else str(v).strip() for v in out[c]]

    # 剔除 wbs 空白／缺漏的列（常見於檔案底部的空白列或附註文字），
    # 避免這類列被當成一筆合法的資料列進入後續彙總與對帳。
    if "wbs" in out.columns:
        out = out[out["wbs"].notna() & (out["wbs"] != "")]

        # 剔除「小計／合計／總計／Total」這類彙總列：這種列的 wbs 欄位不是空白，
        # 而是直接寫著彙總字樣（常見於匯出檔底部），不會被上面的空白過濾擋掉；
        # 若放進後續彙總，該筆金額會被當成一筆真實成本，等於把總額算了兩次。
        out = out[~out["wbs"].map(is_total_row)]
        out = out.reset_index(drop=True)

    return out


def _norm_key(v) -> str:
    """WBS 代碼正規化：去除前後空白、統一大寫。避免『E-01 』『e-01』被當成兩個不同 WBS。"""
    return re.sub(r"\s+", "", str(v)).upper()


def reconcile(
    budget: pd.DataFrame,
    actual: pd.DataFrame,
    key: str = "wbs",
    tol: float = 1.0,
    minor_pct: float = 5.0,
    detail_col: str | None = "text",
) -> pd.DataFrame:
    """預算 vs SAP 實際的差異比對。

    budget: 需含 key 與 'budget' 欄
    actual: 需含 key 與 'actual' 欄（同一 key 多列會先加總）
    tol: 差額容許誤差（元），在此範圍內視為「在預算內」，用來吸收小數進位差
    minor_pct: 超支幅度超過幾 % 才算「顯著超支」；沒超過但確實超支的算「輕微超支」，
               同一個「超支」標籤看不出是超 0.5% 還是超 50%，兩種狀況該做的事完全不同
    detail_col: actual 裡標示成本項目內容的欄名（例如 'text' 或 'cost_element'）；
                有給且 actual 裡真的有這欄時，會在結果附上該 WBS 金額最大的一筆成本項目，
                方便直接看出「超支/差異是哪一筆造成的」，不必再另外去查明細。
                欄位不存在時安靜跳過，不報錯。

    回傳: key / budget / actual / variance / exec_rate% / status（/ top_item）
    """
    for name, df, col in (("budget", budget, "budget"), ("actual", actual, "actual")):
        for need in (key, col):
            if need not in df.columns:
                raise ValueError(f"{name} 缺少欄位 '{need}'")

    budget = budget.copy()
    actual = actual.copy()
    budget[key] = budget[key].map(_norm_key)
    actual[key] = actual[key].map(_norm_key)

    b = budget.groupby(key, as_index=False)["budget"].sum()
    a = actual.groupby(key, as_index=False)["actual"].sum()

    m = b.merge(a, on=key, how="outer").fillna({"budget": 0.0, "actual": 0.0})
    m["variance"] = (m["actual"] - m["budget"]).round(0)
    m["exec_rate%"] = [
        None if bd == 0 else round(ac / bd * 100, 1) for bd, ac in zip(m["budget"], m["actual"])
    ]

    def status(r):
        if r["budget"] == 0 and r["actual"] > 0:
            return "無預算卻已發生（需查證）"
        if r["actual"] == 0:
            return "尚未發生"
        if r["variance"] <= tol:
            return "在預算內"
        over_pct = (r["variance"] / r["budget"] * 100) if r["budget"] else None
        if over_pct is not None and over_pct <= minor_pct:
            return "輕微超支"
        return "顯著超支"

    m["status"] = m.apply(status, axis=1)

    if detail_col and detail_col in actual.columns and "actual" in actual.columns:
        # 每個 WBS 底下金額最大的一筆成本項目：不是「總金額對不對」，
        # 而是直接回答「差異是哪一筆造成的」，省去再另外查明細的一步。
        priced = actual.dropna(subset=["actual"])
        if len(priced):
            top = (priced.sort_values("actual", ascending=False)
                         .groupby(key, as_index=False).first())
            top_map = {r[key]: f"{r[detail_col]} {r['actual']:,.0f}" for _, r in top.iterrows()}
            m["top_item"] = m[key].map(top_map).fillna("")

    return m.sort_values("variance", ascending=False).reset_index(drop=True)


if __name__ == "__main__":
    import os
    out = Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo")
    out.mkdir(parents=True, exist_ok=True)

    # --- 合成一份「像 SAP 匯出」的檔案：上方兩列標題、尾隨負號、千分位 ---
    raw = pd.DataFrame([
        ["專案實際成本明細表", None, None, None],
        ["期間: 2026.01 - 2026.07", None, None, None],
        ["WBS 要素", "成本項目", "說明", "實際金額"],
        ["E-01", "5101000", "低壓配電盤", "740,000"],
        ["E-01", "5101000", "電力電纜", "1,612,500"],
        ["E-02", "5102000", "LED 燈具", "449,500"],
        ["P-01", "5201000", "泵浦", "216,000"],
        ["P-01", "5201000", "退貨沖銷", "18,000-"],      # 尾隨負號
        ["F-01", "5301000", "撒水頭", "238,700"],
        ["X-99", "5901000", "臨時電力", "60,000"],        # 預算表中沒有的 WBS
    ])
    sap_file = out / "sap_actual.xlsx"
    raw.to_excel(sap_file, index=False, header=False)

    actual = load_sap_export(
        sap_file,
        col_map={"WBS 要素": "wbs", "成本項目": "cost_element", "說明": "text", "實際金額": "actual"},
        amount_cols=("actual",),
        header_row=2,
    )
    print("SAP 匯出解析結果")
    print(actual.to_string(index=False))

    budget = pd.DataFrame({
        "wbs": ["E-01", "E-02", "P-01", "F-01", "A-01"],
        "budget": [2_340_000, 551_000, 192_000, 238_700, 300_000],
    })

    print("\n預算 vs 實際 對帳")
    print(reconcile(budget, actual).to_string(index=False))
