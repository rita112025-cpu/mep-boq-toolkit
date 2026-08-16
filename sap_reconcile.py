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

# SAP 匯出常見的數字格式：尾隨負號、千分位、全形空白
TRAILING_MINUS = re.compile(r"^(.*?)\s*-$")


def sap_number(v, decimal_comma: bool = False) -> float | None:
    """解析 SAP 匯出的金額字串。

    decimal_comma=True 時，套用歐陸格式（1.234.567,89）。
    處理尾隨負號（1,234.56-），這是 SAP 常見輸出，直接 float() 會失敗。
    """
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)

    s = str(v).strip().replace("\u3000", "").replace(" ", "")
    if s in {"", "-", "--"}:
        return None

    neg = False
    m = TRAILING_MINUS.match(s)
    if m:
        neg, s = True, m.group(1)
    if s.startswith("-"):
        neg, s = True, s[1:]

    if decimal_comma:
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", "")

    s = re.sub(r"[^\d.]", "", s)
    if s.count(".") > 1 or s == "":
        return None
    try:
        x = float(s)
    except ValueError:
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
    return out


def reconcile(budget: pd.DataFrame, actual: pd.DataFrame, key: str = "wbs") -> pd.DataFrame:
    """預算 vs SAP 實際的差異比對。

    budget: 需含 key 與 'budget' 欄
    actual: 需含 key 與 'actual' 欄（同一 key 多列會先加總）
    回傳: budget / actual / variance / exec_rate% / status
    """
    for name, df, col in (("budget", budget, "budget"), ("actual", actual, "actual")):
        for need in (key, col):
            if need not in df.columns:
                raise ValueError(f"{name} 缺少欄位 '{need}'")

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
        if r["variance"] > 0:
            return "超支"
        return "在預算內"

    m["status"] = m.apply(status, axis=1)
    return m.sort_values("variance", ascending=False).reset_index(drop=True)


if __name__ == "__main__":
    out = Path("/home/claude/demo")
    out.mkdir(exist_ok=True)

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
