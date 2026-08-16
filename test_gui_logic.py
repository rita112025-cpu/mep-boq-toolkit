"""test_gui_logic.py — 測試 gui_app.Controller（純邏輯，不需要圖形環境）。"""
from pathlib import Path
import pandas as pd
from gui_app import Controller

D = Path("/home/claude/demo")
ok_cnt = fail_cnt = 0


def check(label, cond, detail=""):
    global ok_cnt, fail_cnt
    if cond:
        ok_cnt += 1
        print(f"  PASS  {label}")
    else:
        fail_cnt += 1
        print(f"  FAIL  {label}  {detail}")


c = Controller()

print("[A] 匯入標單")
ok, msg, _ = c.load_boq(str(D / "boq_v1.xlsx"))
check("載入成功", ok, msg); print("        ->", msg)
ok, msg, _ = c.load_boq(str(D / "boq_v2.xlsx"), is_old=False)
c.load_boq(str(D / "boq_v1.xlsx"), is_old=True)

print("[B] 錯誤路徑處理")
ok, msg, _ = c.load_boq(str(D / "不存在.xlsx"))
check("不存在檔案回傳 False 不丟例外", ok is False, msg); print("        ->", msg)

print("[C] 未匯入就執行")
c2 = Controller()
ok, msg, _ = c2.run_verify()
check("未匯入時覆核回傳提示", ok is False and "請先匯入" in msg, msg)
ok, msg, _ = c2.run_diff()
check("未匯入時比對回傳提示", ok is False, msg)
ok, msg, _ = c2.run_reconcile()
check("未載入時對帳回傳提示", ok is False, msg)
ok, msg, _ = c2.export_all(str(D / "空.xlsx"))
check("無結果時匯出回傳提示", ok is False, msg)

print("[D] 覆核 / 造價 / 變更")
ok, msg, df = c.run_verify(tol=1.0)
check("覆核執行", ok, msg); print("        ->", msg)
ok, msg, _ = c.run_breakdown("abc")
check("面積非數字被擋下", ok is False, msg)
ok, msg, _ = c.run_breakdown(-5)
check("面積負數被擋下", ok is False, msg)
ok, msg, df = c.run_breakdown(8500)
check("造價執行", ok, msg); print("        ->", msg)
ok, msg, dd = c.run_diff()
check("變更比對執行", ok, msg); print("        ->", msg)
check("變更總差額 = 246000", abs(dd.amount_delta.sum() - 246000) < 1, dd.amount_delta.sum())

print("[E] SAP")
ok, msg, _ = c.load_sap_actual(
    str(D / "sap_actual.xlsx"),
    "WBS 要素=wbs\n實際金額=actual\n成本項目=cost_element\n說明=text",
    header_row=2)
check("SAP 匯出解析", ok, msg); print("        ->", msg)
ok, msg, _ = c.load_sap_actual(str(D / "sap_actual.xlsx"), "說明=text", header_row=2)
check("欄位對應不完整被擋下", ok is False, msg)

bud = pd.DataFrame({"WBS": ["E-01", "E-02", "P-01", "F-01", "A-01"],
                    "Budget": [2340000, 551000, 192000, 238700, 300000]})
bud.to_excel(D / "budget.xlsx", index=False)
ok, msg, _ = c.load_budget(str(D / "budget.xlsx"))
check("預算表載入（欄名大小寫不敏感）", ok, msg); print("        ->", msg)
ok, msg, m = c.run_reconcile()
check("對帳執行", ok, msg); print("        ->", msg)
check("抓到無預算卻已發生", (m.status.str.startswith("無預算")).sum() == 1)

print("[F] DXF")
ok, msg, blocks = c.run_dxf(str(D / "sample_mep.dxf"))
check("DXF 清點", ok, msg); print("        ->", msg)
ok, msg, _ = c.run_dxf(str(D / "boq_v1.xlsx"))
check("非 dxf 副檔名被擋下", ok is False, msg)

print("[G] 匯出")
out_all = D / "gui_全部報表.xlsx"
ok, msg, _ = c.export_all(str(out_all))
check("匯出完整報表", ok and out_all.exists(), msg); print("        ->", msg)
import openpyxl
wb = openpyxl.load_workbook(out_all)
print("        分頁:", wb.sheetnames)
check("分頁數 >= 7", len(wb.sheetnames) >= 7, wb.sheetnames)

out_csv = D / "單頁.csv"
ok, msg, _ = c.export_one("系統別造價", str(out_csv))
check("匯出單頁 CSV", ok and out_csv.exists(), msg)
ok, msg, _ = c.export_one("不存在的表", str(out_csv))
check("匯出不存在分頁被擋下", ok is False, msg)

print("[H] 清除")
ok, msg, _ = c.clear()
check("清除後 results 為空", ok and c.results == {} and c.df is None, msg)

print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
