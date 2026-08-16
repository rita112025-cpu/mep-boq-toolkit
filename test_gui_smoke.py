"""test_gui_smoke.py — 在虛擬顯示（Xvfb）下實際建立視窗、模擬按鈕點擊。

執行: xvfb-run -a python3 test_gui_smoke.py
"""
from pathlib import Path
import tkinter.filedialog as fd
import tkinter.messagebox as mb

import gui_app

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


# --- 攔截所有對話框，讓測試可自動跑 ---
_queue = []
fd.askopenfilename = lambda **k: _queue.pop(0) if _queue else ""
fd.asksaveasfilename = lambda **k: _queue.pop(0) if _queue else ""
mb.showwarning = lambda *a, **k: None
mb.showerror = lambda *a, **k: None
mb.showinfo = lambda *a, **k: None
mb.askyesno = lambda *a, **k: True

App = gui_app.build_app()
app = App()
app.update()
check("視窗建立成功", app.winfo_exists() == 1)

# 統計按鈕數量
def count_buttons(w):
    n = 1 if w.winfo_class() == "TButton" else 0
    for c in w.winfo_children():
        n += count_buttons(c)
    return n

nb = count_buttons(app)
print(f"        介面按鈕總數: {nb}")
check("按鈕數 >= 12", nb >= 12, nb)

print("[1] 匯入標單（新版）")
_queue.append(str(D / "boq_v2.xlsx"))
app.on_import_boq(); app.update()
check("df 已載入", app.ctrl.df is not None)
check("Treeview 有列", len(app.tree.get_children()) > 0)
check("下拉選單有值", "清整後標單" in app.sheet_sel["values"])

print("[2] 匯入舊版標單")
_queue.append(str(D / "boq_v1.xlsx"))
app.on_import_old(); app.update()
check("old_df 已載入", app.ctrl.old_df is not None)

print("[3] 覆核按鈕")
app.tol_var.set("1.0")
app.on_verify(); app.update()
check("覆核異常已產生", "覆核異常" in app.ctrl.results)

print("[4] 造價按鈕 — 先測空白面積")
app.area_var.set("")
app.on_breakdown(); app.update()
check("空白面積未產生結果", "系統別造價" not in app.ctrl.results)
app.area_var.set("8500")
app.on_breakdown(); app.update()
check("正常面積產生結果", "系統別造價" in app.ctrl.results)
check("未分類明細也產生", "未分類明細" in app.ctrl.results)

print("[5] 設計變更按鈕")
app.on_diff(); app.update()
check("設計變更已產生", "設計變更" in app.ctrl.results)

print("[6] 全部執行按鈕")
app.on_run_all(); app.update()
check("全部執行不報錯", len(app.ctrl.results) >= 5)

print("[7] SAP 分頁按鈕")
_queue.append(str(D / "budget.xlsx"))
app.on_import_budget(); app.update()
check("預算表載入", app.ctrl.sap_budget is not None)
app.hdr_var.set("2")
_queue.append(str(D / "sap_actual.xlsx"))
app.on_import_sap(); app.update()
check("SAP 匯出載入", app.ctrl.sap_actual is not None)
app.on_reconcile(); app.update()
check("對帳結果產生", "預算vs實際" in app.ctrl.results)

print("[8] 圖說分頁按鈕")
_queue.append(str(D / "sample_mep.dxf"))
app.on_dxf(); app.update()
check("圖塊清點產生", "圖塊清點" in app.ctrl.results)

print("[9] 切換顯示表格")
for name in list(app.ctrl.results.keys()):
    app.sheet_sel.set(name)
    app.show_table(name)
    app.update()
check("所有分頁皆可渲染不報錯", True)

print("[10] 匯出按鈕")
out1 = D / "gui_smoke_全部.xlsx"
_queue.append(str(out1))
app.on_export_all(); app.update()
check("匯出完整報表", out1.exists())

out2 = D / "gui_smoke_單頁.csv"
app.sheet_sel.set("系統別造價")
_queue.append(str(out2))
app.on_export_one(); app.update()
check("匯出單頁", out2.exists())

print("[11] 取消對話框（使用者按取消）")
app.on_export_all()   # _queue 空 -> 回傳 ""
app.update()
check("取消不報錯", True)

print("[12] 清除按鈕")
app.on_clear(); app.update()
check("清除後無結果", app.ctrl.results == {} and app.ctrl.df is None)
check("Treeview 已清空", len(app.tree.get_children()) == 0)

app.destroy()
print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
