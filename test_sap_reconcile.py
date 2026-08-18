"""test_sap_reconcile.py — 測試 sap_reconcile.py 的 SAP 匯入清洗邏輯（純邏輯，不需要圖形環境）。

涵蓋範圍：
  - sap_number()：SAP 匯出常見的數字格式（尾隨負號、全形負號、千分位、貨幣符號、
    歐陸小數點格式、殘留文字一律拒收）
  - is_total_row()：小計／合計／總計／Total 等彙總列判斷
  - load_sap_export()：欄位對應、表頭列位移、小計列與空白 wbs 列過濾、CSV/XLSX 皆可讀

不依賴 demo_run.py 產生的資料，自己合成測試檔案，可獨立執行。
"""
import os
from pathlib import Path

import pandas as pd

from sap_reconcile import is_total_row, load_sap_export, sap_number

D = Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo") / "sap_test_fixtures"
D.mkdir(parents=True, exist_ok=True)
ok_cnt = fail_cnt = 0


def check(label, cond, detail=""):
    global ok_cnt, fail_cnt
    if cond:
        ok_cnt += 1
        print(f"  PASS  {label}")
    else:
        fail_cnt += 1
        print(f"  FAIL  {label}  {detail}")


print("[A] sap_number — 基本情況")
check("None -> None", sap_number(None) is None)
check("空字串 -> None", sap_number("") is None)
check("單一減號 -> None", sap_number("-") is None)
check("數字型別直接轉 float", sap_number(1234.5) == 1234.5)
check("整數型別直接轉 float", sap_number(18000) == 18000.0)

print("[B] sap_number — 千分位與貨幣符號")
r = sap_number("1,234.56")
check("千分位逗號", r == 1234.56, r)
r = sap_number("NT$1,000")
check("貨幣符號 NT$", r == 1000.0, r)
r = sap_number("  740,000  ")
check("前後空白", r == 740000.0, r)
r = sap_number("　449,500　")
check("全形空白", r == 449500.0, r)

print("[C] sap_number — 尾隨負號／全形負號（SAP 匯出特有格式）")
r = sap_number("18,000-")
check("尾隨負號", r == -18000.0, r)
r = sap_number("－1,234")
check("全形負號", r == -1234.0, r)
r = sap_number("-500")
check("一般前置負號", r == -500.0, r)

print("[D] sap_number — 歐陸格式 decimal_comma")
r = sap_number("1.234.567,89", decimal_comma=True)
check("千分位用句點、小數用逗號", r == 1234567.89, r)

print("[E] sap_number — 殘留非數字文字一律拒收（不可默默吃掉字元湊數字）")
r = sap_number("小計 2,340,000")
check("彙總列文字混數字 -> None", r is None, r)
r = sap_number("約 1000 元整")
check("夾雜中文字的金額 -> None", r is None, r)

print("[F] is_total_row — 彙總列判斷")
for s in ("小計", "合計", "總計", "Total", "GRAND TOTAL", "Grandtotal"):
    check(f"「{s}」判定為彙總列", is_total_row(s) is True)
check("一般 WBS 代碼不誤判", is_total_row("E-01") is False)
check("None 不誤判", is_total_row(None) is False)
check("空字串不誤判", is_total_row("") is False)
check("彙總列文字夾雜全形/半形空白仍判斷得出", is_total_row("  小 計  ") is True)

print("[G] load_sap_export — 合成一份「像 SAP 匯出」的檔案（上方帶標題列、尾隨負號、小計列）")
raw = pd.DataFrame([
    ["專案實際成本明細表", None, None, None],
    ["期間: 2026.01 - 2026.07", None, None, None],
    ["WBS 要素", "成本項目", "說明", "實際金額"],
    ["E-01", "5101000", "低壓配電盤", "740,000"],
    ["E-01", "5101000", "電力電纜", "1,612,500"],
    ["E-02", "5102000", "LED 燈具", "449,500"],
    ["P-01", "5201000", "泵浦", "216,000"],
    ["P-01", "5201000", "退貨沖銷", "18,000-"],
    [None, None, None, None],                      # 底部空白列
    ["小計", None, None, "3,000,000"],              # 底部彙總列（不應被當成資料）
])
xlsx_path = D / "sap_export_sample.xlsx"
raw.to_excel(xlsx_path, index=False, header=False)

col_map = {"WBS 要素": "wbs", "成本項目": "cost_element", "說明": "text", "實際金額": "actual"}
df = load_sap_export(xlsx_path, col_map=col_map, amount_cols=("actual",), header_row=2)

check("讀到正確列數（空白列與小計列被過濾）", len(df) == 5, len(df))
check("欄名已改成標準欄名", list(df.columns) == ["wbs", "cost_element", "text", "actual"], list(df.columns))
check("金額欄轉成 float", df["actual"].dtype.kind == "f", df["actual"].dtype)
check("尾隨負號正確轉負數", float(df.loc[df["text"] == "退貨沖銷", "actual"].iloc[0]) == -18000.0)
check("非金額欄為去除空白的字串", df["cost_element"].iloc[0] == "5101000", df["cost_element"].iloc[0])
check("小計列未混入資料", not (df["wbs"] == "小計").any())
check("金額加總正確", abs(df["actual"].sum() - (740000 + 1612500 + 449500 + 216000 - 18000)) < 1e-6,
      df["actual"].sum())

print("[H] load_sap_export — 欄位對應缺漏要丟 ValueError")
try:
    load_sap_export(xlsx_path, col_map={"不存在的欄位": "wbs"}, header_row=2)
    check("缺漏欄位應丟例外", False)
except ValueError as e:
    check("缺漏欄位丟出 ValueError", True); print("        ->", e)

print("[I] load_sap_export — CSV 檔（utf-8-sig 編碼）也能讀")
csv_path = D / "sap_export_sample.csv"
raw.iloc[2:8].to_csv(csv_path, index=False, header=False, encoding="utf-8-sig")
df_csv = load_sap_export(csv_path, col_map=col_map, amount_cols=("actual",), header_row=0)
check("CSV 讀取列數正確", len(df_csv) == 5, len(df_csv))
check("CSV 金額欄也正確轉負數", float(df_csv.loc[df_csv["text"] == "退貨沖銷", "actual"].iloc[0]) == -18000.0)

print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
