"""test_gui_smoke.py — 在虛擬顯示（Xvfb）下實際建立視窗、模擬按鈕點擊。

執行: xvfb-run -a python3 test_gui_smoke.py
"""
import os
import time
from pathlib import Path
import tkinter.filedialog as fd
import tkinter.messagebox as mb

import gui_app


def wait_idle(app, timeout=20):
    """匯入標單／批次執行改成背景執行緒後（見 gui_app.App.run_async），
    按下按鈕會立刻返回、實際運算另外用 after(120,...) 輪詢完成。
    呼叫這類按鈕之後要用這個等到 app._busy 變回 False，
    否則畫面／ctrl.results 都還沒更新，緊接著的檢查會全部落空。"""
    t0 = time.time()
    while app._busy and time.time() - t0 < timeout:
        app.update()
        time.sleep(0.05)
    app.update()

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
app.on_import_boq(); wait_idle(app)
check("df 已載入", app.ctrl.df is not None)
check("Treeview 有列", len(app.tree.get_children()) > 0)
check("下拉選單有值", "清整後標單" in app.sheet_sel["values"])
check("公式錯誤分頁隨匯入自動產生", "公式錯誤" in app.ctrl.results)

print("[2] 匯入舊版標單")
_queue.append(str(D / "boq_v1.xlsx"))
app.on_import_old(); wait_idle(app)
check("old_df 已載入", app.ctrl.old_df is not None)
check("舊版公式錯誤分頁也自動產生", "公式錯誤（舊版）" in app.ctrl.results)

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
check("系統別待確認也產生", "系統別待確認" in app.ctrl.results)

print("[5] 設計變更按鈕")
app.on_diff(); app.update()
check("設計變更已產生", "設計變更" in app.ctrl.results)
check("結構比對隨設計變更自動產生", "結構比對" in app.ctrl.results)

print("[5.5] 歷史單價比對按鈕")
_price_db_env = os.environ.get("MEP_PRICE_DB")
price_db = Path(_price_db_env) if _price_db_env else None
if price_db is not None and price_db.exists():
    app.price_db_var.set(str(price_db))
    app.on_price_check(); app.update()
    check("單價比對已產生", "單價比對" in app.ctrl.results)
else:
    print("        [略過] 未設定 MEP_PRICE_DB 環境變數指向歷史報價資料庫 CSV")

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

print("[7.5] 批次跑多分頁視窗")
_queue.append(str(D / "boq_v1.xlsx"))
app.on_batch_open()
app.update()

def find_toplevel(widget):
    import tkinter as _tk
    for w in widget.winfo_children():
        if isinstance(w, _tk.Toplevel):
            return w
    return None

batch_win = find_toplevel(app)
check("批次視窗已開啟", batch_win is not None)

def find_button(widget, text):
    for w in widget.winfo_children():
        if w.winfo_class() == "TButton" and w.cget("text") == text:
            return w
        found = find_button(w, text)
        if found:
            return found
    return None

if batch_win is not None:
    run_btn = find_button(batch_win, "開始批次執行")
    check("找到「開始批次執行」按鈕", run_btn is not None)
    if run_btn is not None:
        run_btn.invoke()
        wait_idle(app)
    check("批次總覽已產生（分頁預設全選）", "批次總覽" in app.ctrl.results)
    check("批次視窗執行後自動關閉", find_toplevel(app) is None)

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
