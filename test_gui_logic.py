"""test_gui_logic.py — 測試 gui_app.Controller（純邏輯，不需要圖形環境）。"""
import os
from pathlib import Path
import pandas as pd
from gui_app import Controller

# 與 demo_run.py 共用同一個產出目錄（先跑 demo_run.py 產生測試資料）
D = Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo")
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

print("[E2] 資料庫匯入")
ok, msg, _ = c2.run_db_import()
check("未匯入時資料庫匯入回傳提示", ok is False and "請先匯入" in msg, msg)

ok, msg, dbdf = c.run_db_import(update_date="115/01/01")
check("資料庫匯入執行", ok, msg); print("        ->", msg)
check("欄位順序符合既有 CSV 範本", list(dbdf.columns) == [
    "序號", "更新時間", "系統大類", "系統子類", "廠商簡稱", "廠商全名", "報價編號",
    "品名", "規格", "未稅單價", "含稅單價", "單位", "品牌備註", "來源檔案",
], list(dbdf.columns))
check("列數等於標單可計價項目數", len(dbdf) == int((c.df.row_type == "item").sum()))
check("更新時間套用傳入值", (dbdf["更新時間"] == "115/01/01").all())
check("來源檔案帶入標單檔名", (dbdf["來源檔案"] == Path(c.boq_path).name).all(), dbdf["來源檔案"].iloc[0])
check("含稅單價 = 未稅單價 * 1.05（四捨五入）",
      abs(dbdf["含稅單價"].iloc[0] - round(dbdf["未稅單價"].iloc[0] * 1.05)) < 1)
check("廠商簡稱/廠商全名/報價編號留空，不編造", (dbdf["廠商簡稱"] == "").all() and (dbdf["報價編號"] == "").all())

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

print("[I] 批次多分頁")
c4 = Controller()
ok, msg, names = c4.list_batch_sheets(str(D / "boq_v1.xlsx"))
check("列出分頁清單", ok and "Sheet" in "".join(names), msg); print("        ->", msg, names)

ok, msg, _bad_names = c4.list_batch_sheets(str(D / "不存在.xlsx"))
check("批次-檔案不存在被擋下", ok is False, msg)

ok, msg, summary = c4.run_batch(str(D / "boq_v1.xlsx"), [], tol=1.0)
check("批次-空分頁清單被擋下", ok is False, msg)

ok, msg, summary = c4.run_batch(str(D / "boq_v1.xlsx"), names, tol=1.0)
check("批次執行成功", ok, msg); print("        ->", msg)
check("批次總覽已產生", "批次總覽" in c4.results)
check("批次清整標單已產生", "批次清整標單" in c4.results)
check("批次覆核異常已產生（v1 有埋錯誤列）", "批次覆核異常" in c4.results)

# 用去識別測試標單（多分頁：總表 + 細項）測合併系統別造價
deid = Path(os.environ.get("MEP_DEID_BOQ") or D / "去識別測試標單.xlsx")
if deid.exists():
    c5 = Controller()
    ok, msg, names5 = c5.list_batch_sheets(str(deid))
    check("去識別檔分頁清單含 細項", ok and "細項" in names5, names5)
    ok, msg, _ = c5.run_batch(str(deid), ["細項"], tol=1.0, area_m2="3000")
    check("批次含面積時產生系統別造價", ok and "批次系統別造價" in c5.results, msg)
    print("        ->", msg)
    ok, msg, _ = c5.run_batch(str(deid), ["細項"], tol=1.0, area_m2="abc")
    check("批次面積填非數字時仍成功但略過造價", ok, msg)
    print("        ->", msg)

print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
