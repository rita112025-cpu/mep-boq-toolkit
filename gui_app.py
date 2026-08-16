"""
gui_app.py — 機電標單工具的圖形介面（Tkinter，Python 內建，不需額外安裝）

設計原則:
    Controller 類別 = 純邏輯，不碰 tkinter，可獨立測試
    App        類別 = 只做介面與按鈕接線，不含商業邏輯

啟動:
    python gui_app.py

環境需求:
    pandas, openpyxl（必要）
    ezdxf（選用，只有「圖說清點」分頁需要；沒裝時該分頁會顯示提示但程式仍可啟動）

已知限制:
    處理採同步執行，讀取超大檔案期間視窗會暫時無回應，這是預期行為不是當掉。
"""

from __future__ import annotations

import traceback
from pathlib import Path

import pandas as pd

from mep_toolkit import (
    clean_boq, verify_amount, cost_breakdown, diff_boq, classify_system,
)
from sap_reconcile import load_sap_export, reconcile

try:
    from dxf_takeoff import count_blocks, sum_line_length
    HAS_EZDXF = True
except ImportError:
    HAS_EZDXF = False


# =====================================================================
#  邏輯層：不含任何 tkinter，可用 pytest 直接測
# =====================================================================

class Controller:
    """持有所有狀態與運算。每個方法回傳 (ok: bool, msg: str, df: DataFrame | None)。"""

    def __init__(self) -> None:
        self.boq_path: Path | None = None
        self.old_path: Path | None = None
        self.df: pd.DataFrame | None = None
        self.old_df: pd.DataFrame | None = None
        self.results: dict[str, pd.DataFrame] = {}   # 分頁名稱 -> 表格
        self.sap_actual: pd.DataFrame | None = None
        self.sap_budget: pd.DataFrame | None = None

    # ---------------- 標單 ----------------

    def load_boq(self, path: str, sheet: str | int = 0, is_old: bool = False):
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", None
        if isinstance(sheet, str) and sheet.strip().isdigit():
            sheet = int(sheet.strip())
        elif isinstance(sheet, str) and not sheet.strip():
            sheet = 0
        try:
            df = clean_boq(p, sheet_name=sheet)
        except Exception as e:
            return False, f"解析失敗：{e}", None

        n_item = int((df.row_type == "item").sum())
        n_sec = int((df.row_type == "section").sum())
        if n_item == 0:
            return False, "解析出 0 筆可計價項目，欄位對應可能錯誤，請檢查 COLUMN_ALIASES。", None

        if is_old:
            self.old_path, self.old_df = p, df
            return True, f"已載入舊版：{p.name}（項目 {n_item}、章節 {n_sec}）", df

        self.boq_path, self.df = p, df
        self.results["清整後標單"] = df
        return True, f"已載入：{p.name}（項目 {n_item}、章節 {n_sec}）", df

    def run_verify(self, tol: float = 1.0):
        if self.df is None:
            return False, "請先匯入標單。", None
        chk = verify_amount(self.df, tol=tol)
        bad = chk[chk.flag != "OK"]
        self.results["覆核異常"] = bad
        counts = ", ".join(f"{k} {v} 列" for k, v in bad.flag.value_counts().items()) or "無"
        return True, f"覆核完成：異常 {len(bad)} / {len(chk)} 列（{counts}）", bad

    def run_breakdown(self, area_m2: float):
        if self.df is None:
            return False, "請先匯入標單。", None
        try:
            area = float(area_m2)
        except (TypeError, ValueError):
            return False, "樓地板面積必須是數字（平方公尺）。", None
        if area <= 0:
            return False, "樓地板面積必須大於 0。", None

        rpt = cost_breakdown(self.df, floor_area_m2=area)
        by_sys = rpt["by_system"]
        self.results["系統別造價"] = by_sys

        items = self.df[self.df.row_type == "item"].copy()
        items["system"] = [classify_system(f"{n or ''} {s or ''}")
                           for n, s in zip(items["name"], items["spec"])]
        unc_df = items[items.system == "未分類"][
            ["src_row", "item_no", "name", "spec", "unit", "qty", "unit_price", "amount"]]
        self.results["未分類明細"] = unc_df

        row = by_sys[by_sys.system == "未分類"]["佔比%"]
        unc_pct = float(row.iloc[0]) if len(row) else 0.0
        warn = "   ⚠ 未分類超過 5%，建議先補 SYSTEM_KEYWORDS" if unc_pct > 5 else ""
        msg = (f"總額 {rpt['total_amount']:,.0f} 元 / {rpt['floor_area_ping']:,.2f} 坪 "
               f"= {rpt['cost_per_ping']:,.0f} 元/坪；未分類 {unc_pct}%{warn}")
        return True, msg, by_sys

    def run_diff(self):
        if self.df is None or self.old_df is None:
            return False, "需同時匯入「新版標單」與「舊版標單」。", None
        try:
            dd = diff_boq(self.old_df, self.df)
        except ValueError as e:
            return False, f"比對失敗：{e}", None
        self.results["設計變更"] = dd
        changed = dd[dd.change_type != "無變更"]
        return True, (f"變更 {len(changed)} 項，總差額 {dd.amount_delta.sum():,.0f} 元"), dd

    # ---------------- SAP ----------------

    def load_sap_actual(self, path: str, col_map_text: str, header_row: int = 0):
        """col_map_text 格式：每行一組『SAP欄名=標準欄名』"""
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", None

        col_map = {}
        for line in col_map_text.splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            col_map[k.strip()] = v.strip()
        if "actual" not in col_map.values() or "wbs" not in col_map.values():
            return False, "欄位對應必須至少包含對到 wbs 與 actual 的兩行。", None

        try:
            df = load_sap_export(p, col_map=col_map, amount_cols=("actual",),
                                 header_row=int(header_row))
        except Exception as e:
            return False, f"解析失敗：{e}", None

        self.sap_actual = df
        self.results["SAP實際"] = df
        return True, f"已載入 SAP 實際 {len(df)} 列，合計 {df['actual'].sum():,.0f} 元", df

    def load_budget(self, path: str):
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", None
        try:
            df = pd.read_csv(p) if p.suffix.lower() in {".csv", ".txt"} else pd.read_excel(p)
        except Exception as e:
            return False, f"讀取失敗：{e}", None

        cols = {str(c).strip().lower(): c for c in df.columns}
        if "wbs" not in cols or "budget" not in cols:
            return False, f"預算表需含 wbs 與 budget 兩欄，實際欄位：{list(df.columns)}", None

        df = df.rename(columns={cols["wbs"]: "wbs", cols["budget"]: "budget"})
        df["budget"] = pd.to_numeric(df["budget"], errors="coerce").fillna(0.0)
        self.sap_budget = df[["wbs", "budget"]]
        return True, f"已載入預算 {len(df)} 列，合計 {df['budget'].sum():,.0f} 元", self.sap_budget

    def run_reconcile(self):
        if self.sap_budget is None or self.sap_actual is None:
            return False, "需同時載入「預算表」與「SAP 實際」。", None
        m = reconcile(self.sap_budget, self.sap_actual)
        self.results["預算vs實際"] = m
        over = m[m.status == "超支"]
        nobudget = m[m.status.str.startswith("無預算")]
        return True, (f"對帳完成：超支 {len(over)} 項、無預算卻已發生 {len(nobudget)} 項"), m

    # ---------------- 圖說 ----------------

    def run_dxf(self, path: str, layer_filter: str = ""):
        if not HAS_EZDXF:
            return False, "未安裝 ezdxf，無法使用圖說清點。請執行 pip install ezdxf", None
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", None
        if p.suffix.lower() != ".dxf":
            return False, "只支援 .dxf。DWG 需先用 ODA File Converter 轉檔。", None

        lf = layer_filter.strip() or None
        try:
            blocks = count_blocks(p, layer_filter=lf)
            lines = sum_line_length(p, layer_filter=lf)
        except Exception as e:
            return False, f"讀取 DXF 失敗：{e}", None

        self.results["圖塊清點"] = blocks
        self.results["線段長度"] = lines
        total = int(blocks["count"].sum()) if len(blocks) else 0
        return True, f"圖塊 {len(blocks)} 種、共 {total} 個；線段圖層 {len(lines)} 個", blocks

    # ---------------- 匯出 ----------------

    def export_all(self, path: str):
        if not self.results:
            return False, "目前沒有可匯出的結果。", None
        p = Path(path)
        try:
            with pd.ExcelWriter(p, engine="openpyxl") as w:
                for name, df in self.results.items():
                    df.to_excel(w, sheet_name=name[:31], index=False)
        except PermissionError:
            return False, f"無法寫入（檔案可能正被 Excel 開啟）：{p}", None
        except Exception as e:
            return False, f"匯出失敗：{e}", None
        return True, f"已匯出 {len(self.results)} 個分頁：{p}", None

    def export_one(self, sheet_name: str, path: str):
        if sheet_name not in self.results:
            return False, f"沒有這個結果：{sheet_name}", None
        p = Path(path)
        df = self.results[sheet_name]
        try:
            if p.suffix.lower() == ".csv":
                df.to_csv(p, index=False, encoding="utf-8-sig")
            else:
                df.to_excel(p, index=False)
        except PermissionError:
            return False, f"無法寫入（檔案可能正被開啟）：{p}", None
        except Exception as e:
            return False, f"匯出失敗：{e}", None
        return True, f"已匯出「{sheet_name}」{len(df)} 列：{p}", None

    def clear(self):
        self.__init__()
        return True, "已清除全部資料。", None


# =====================================================================
#  介面層
# =====================================================================

def build_app():
    """延後 import tkinter，讓 Controller 在無圖形環境也能被測試。"""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    XLSX = [("Excel 檔", "*.xlsx *.xlsm *.xls"), ("所有檔案", "*.*")]
    TABULAR = [("表格檔", "*.xlsx *.xlsm *.xls *.csv"), ("所有檔案", "*.*")]
    DXF = [("DXF 圖檔", "*.dxf"), ("所有檔案", "*.*")]

    class App(tk.Tk):
        def __init__(self) -> None:
            super().__init__()
            self.title("機電標單工具")
            self.geometry("1080x720")
            self.minsize(900, 600)
            self.ctrl = Controller()

            self._build_tabs()
            self._build_preview()
            self._build_log()
            self.log("就緒。請先在「標單」分頁匯入標單檔。")
            if not HAS_EZDXF:
                self.log("提示：未安裝 ezdxf，「圖說」分頁功能停用。")

        # -------- 版面 --------
        def _build_tabs(self):
            nb = ttk.Notebook(self)
            nb.pack(fill="x", padx=8, pady=(8, 4))

            # 分頁 1：標單
            t1 = ttk.Frame(nb, padding=8)
            nb.add(t1, text="標單")

            r0 = ttk.Frame(t1); r0.pack(fill="x", pady=2)
            ttk.Button(r0, text="匯入標單（新版）", width=18,
                       command=self.on_import_boq).pack(side="left", padx=2)
            ttk.Button(r0, text="匯入舊版標單", width=16,
                       command=self.on_import_old).pack(side="left", padx=2)
            ttk.Label(r0, text="工作表").pack(side="left", padx=(12, 2))
            self.sheet_var = tk.StringVar(value="")
            ttk.Entry(r0, textvariable=self.sheet_var, width=14).pack(side="left")
            ttk.Label(r0, text="（留空＝第一張）").pack(side="left", padx=2)

            r1 = ttk.Frame(t1); r1.pack(fill="x", pady=6)
            ttk.Label(r1, text="樓地板面積 m²").pack(side="left", padx=(0, 2))
            self.area_var = tk.StringVar(value="")
            ttk.Entry(r1, textvariable=self.area_var, width=12).pack(side="left", padx=2)
            ttk.Label(r1, text="容差 元").pack(side="left", padx=(12, 2))
            self.tol_var = tk.StringVar(value="1.0")
            ttk.Entry(r1, textvariable=self.tol_var, width=8).pack(side="left", padx=2)

            r2 = ttk.Frame(t1); r2.pack(fill="x", pady=2)
            ttk.Button(r2, text="① 覆核複價", width=16,
                       command=self.on_verify).pack(side="left", padx=2)
            ttk.Button(r2, text="② 造價分析", width=16,
                       command=self.on_breakdown).pack(side="left", padx=2)
            ttk.Button(r2, text="③ 設計變更比對", width=16,
                       command=self.on_diff).pack(side="left", padx=2)
            ttk.Button(r2, text="全部執行", width=12,
                       command=self.on_run_all).pack(side="left", padx=12)

            # 分頁 2：SAP
            t2 = ttk.Frame(nb, padding=8)
            nb.add(t2, text="SAP 對帳")

            s0 = ttk.Frame(t2); s0.pack(fill="x", pady=2)
            ttk.Button(s0, text="匯入預算表", width=16,
                       command=self.on_import_budget).pack(side="left", padx=2)
            ttk.Button(s0, text="匯入 SAP 匯出檔", width=18,
                       command=self.on_import_sap).pack(side="left", padx=2)
            ttk.Button(s0, text="執行對帳", width=12,
                       command=self.on_reconcile).pack(side="left", padx=2)
            ttk.Label(s0, text="表頭列(0起)").pack(side="left", padx=(12, 2))
            self.hdr_var = tk.StringVar(value="0")
            ttk.Entry(s0, textvariable=self.hdr_var, width=6).pack(side="left")

            ttk.Label(t2, text="SAP 欄位對應（每行一組：SAP欄名=標準欄名）").pack(
                anchor="w", pady=(8, 2))
            self.map_text = tk.Text(t2, height=5, width=70)
            self.map_text.insert("1.0", "WBS 要素=wbs\n實際金額=actual\n成本項目=cost_element\n說明=text")
            self.map_text.pack(fill="x")
            ttk.Label(t2, text="預算表需含 wbs 與 budget 兩欄。",
                      foreground="#666").pack(anchor="w", pady=2)

            # 分頁 3：圖說
            t3 = ttk.Frame(nb, padding=8)
            nb.add(t3, text="圖說清點")
            d0 = ttk.Frame(t3); d0.pack(fill="x", pady=2)
            ttk.Button(d0, text="匯入 DXF 並清點", width=20,
                       command=self.on_dxf).pack(side="left", padx=2)
            ttk.Label(d0, text="圖層過濾").pack(side="left", padx=(12, 2))
            self.layer_var = tk.StringVar(value="")
            ttk.Entry(d0, textvariable=self.layer_var, width=20).pack(side="left")
            ttk.Label(t3, text="只支援 .dxf；DWG 需先用 ODA File Converter 轉檔。"
                              "長度單位為圖檔繪圖單位，須自行確認是 mm 或 m。",
                      foreground="#666", wraplength=900).pack(anchor="w", pady=6)

            # 共用工具列
            bar = ttk.Frame(self, padding=(8, 0))
            bar.pack(fill="x")
            ttk.Label(bar, text="顯示結果").pack(side="left", padx=(0, 4))
            self.sheet_sel = ttk.Combobox(bar, state="readonly", width=20, values=[])
            self.sheet_sel.pack(side="left")
            self.sheet_sel.bind("<<ComboboxSelected>>",
                                lambda e: self.show_table(self.sheet_sel.get()))
            ttk.Button(bar, text="匯出目前表格", width=14,
                       command=self.on_export_one).pack(side="left", padx=(12, 2))
            ttk.Button(bar, text="匯出完整報表", width=14,
                       command=self.on_export_all).pack(side="left", padx=2)
            ttk.Button(bar, text="清除全部", width=10,
                       command=self.on_clear).pack(side="right", padx=2)

        def _build_preview(self):
            frame = ttk.Frame(self, padding=8)
            frame.pack(fill="both", expand=True)
            self.tree = ttk.Treeview(frame, show="headings", height=14)
            ysb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
            xsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
            self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
            self.tree.grid(row=0, column=0, sticky="nsew")
            ysb.grid(row=0, column=1, sticky="ns")
            xsb.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

        def _build_log(self):
            f = ttk.Frame(self, padding=(8, 0, 8, 8))
            f.pack(fill="x")
            self.log_box = tk.Text(f, height=7, wrap="word")
            self.log_box.pack(fill="x")
            self.log_box.configure(state="disabled")

        # -------- 共用 --------
        def log(self, msg: str, level: str = "info"):
            prefix = {"info": "", "ok": "✔ ", "err": "✘ "}.get(level, "")
            self.log_box.configure(state="normal")
            self.log_box.insert("end", f"{prefix}{msg}\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")

        def handle(self, result, table_name: str | None = None):
            ok, msg, _ = result
            self.log(msg, "ok" if ok else "err")
            if not ok:
                messagebox.showwarning("處理未完成", msg)
                return False
            self.refresh_sheets()
            if table_name:
                self.sheet_sel.set(table_name)
                self.show_table(table_name)
            return True

        def refresh_sheets(self):
            names = list(self.ctrl.results.keys())
            self.sheet_sel["values"] = names
            if names and self.sheet_sel.get() not in names:
                self.sheet_sel.set(names[-1])

        def show_table(self, name: str, max_rows: int = 500):
            df = self.ctrl.results.get(name)
            self.tree.delete(*self.tree.get_children())
            if df is None or df.empty:
                self.tree["columns"] = ("訊息",)
                self.tree.heading("訊息", text="訊息")
                self.tree.column("訊息", width=400)
                self.tree.insert("", "end", values=("（此結果沒有資料列）",))
                return
            cols = [str(c) for c in df.columns]
            self.tree["columns"] = cols
            for c in cols:
                self.tree.heading(c, text=c)
                self.tree.column(c, width=max(80, min(240, len(c) * 14 + 60)), anchor="w")
            for _, r in df.head(max_rows).iterrows():
                self.tree.insert("", "end", values=[
                    "" if pd.isna(v) else v for v in r.tolist()])
            if len(df) > max_rows:
                self.log(f"「{name}」共 {len(df)} 列，畫面只顯示前 {max_rows} 列；"
                         f"完整內容請用匯出按鈕。")

        def guard(self, fn):
            """把未預期的例外顯示在畫面上，不讓視窗默默關掉。"""
            try:
                fn()
            except Exception as e:
                self.log(f"未預期錯誤：{e}", "err")
                self.log(traceback.format_exc())
                messagebox.showerror("未預期錯誤", str(e))

        # -------- 按鈕 --------
        def on_import_boq(self):
            def go():
                p = filedialog.askopenfilename(title="選擇標單（新版）", filetypes=XLSX)
                if not p:
                    return
                self.handle(self.ctrl.load_boq(p, self.sheet_var.get()), "清整後標單")
            self.guard(go)

        def on_import_old(self):
            def go():
                p = filedialog.askopenfilename(title="選擇舊版標單", filetypes=XLSX)
                if not p:
                    return
                self.handle(self.ctrl.load_boq(p, self.sheet_var.get(), is_old=True))
            self.guard(go)

        def on_verify(self):
            def go():
                try:
                    tol = float(self.tol_var.get() or 1.0)
                except ValueError:
                    messagebox.showwarning("輸入錯誤", "容差必須是數字。")
                    return
                self.handle(self.ctrl.run_verify(tol), "覆核異常")
            self.guard(go)

        def on_breakdown(self):
            self.guard(lambda: self.handle(
                self.ctrl.run_breakdown(self.area_var.get()), "系統別造價"))

        def on_diff(self):
            self.guard(lambda: self.handle(self.ctrl.run_diff(), "設計變更"))

        def on_run_all(self):
            def go():
                if self.ctrl.df is None:
                    messagebox.showwarning("尚未匯入", "請先匯入標單。")
                    return
                self.handle(self.ctrl.run_verify(float(self.tol_var.get() or 1.0)))
                self.handle(self.ctrl.run_breakdown(self.area_var.get()))
                if self.ctrl.old_df is not None:
                    self.handle(self.ctrl.run_diff())
                self.refresh_sheets()
            self.guard(go)

        def on_import_budget(self):
            def go():
                p = filedialog.askopenfilename(title="選擇預算表", filetypes=TABULAR)
                if not p:
                    return
                self.handle(self.ctrl.load_budget(p))
            self.guard(go)

        def on_import_sap(self):
            def go():
                p = filedialog.askopenfilename(title="選擇 SAP 匯出檔", filetypes=TABULAR)
                if not p:
                    return
                try:
                    hdr = int(self.hdr_var.get() or 0)
                except ValueError:
                    messagebox.showwarning("輸入錯誤", "表頭列必須是整數。")
                    return
                self.handle(self.ctrl.load_sap_actual(
                    p, self.map_text.get("1.0", "end"), hdr), "SAP實際")
            self.guard(go)

        def on_reconcile(self):
            self.guard(lambda: self.handle(self.ctrl.run_reconcile(), "預算vs實際"))

        def on_dxf(self):
            def go():
                p = filedialog.askopenfilename(title="選擇 DXF", filetypes=DXF)
                if not p:
                    return
                self.handle(self.ctrl.run_dxf(p, self.layer_var.get()), "圖塊清點")
            self.guard(go)

        def on_export_one(self):
            def go():
                name = self.sheet_sel.get()
                if not name:
                    messagebox.showwarning("尚無結果", "目前沒有可匯出的表格。")
                    return
                p = filedialog.asksaveasfilename(
                    title="匯出目前表格", defaultextension=".xlsx",
                    initialfile=f"{name}.xlsx",
                    filetypes=[("Excel 檔", "*.xlsx"), ("CSV 檔", "*.csv")])
                if not p:
                    return
                self.handle(self.ctrl.export_one(name, p))
            self.guard(go)

        def on_export_all(self):
            def go():
                stem = self.ctrl.boq_path.stem if self.ctrl.boq_path else "機電檢查報表"
                p = filedialog.asksaveasfilename(
                    title="匯出完整報表", defaultextension=".xlsx",
                    initialfile=f"{stem}_檢查報表.xlsx",
                    filetypes=[("Excel 檔", "*.xlsx")])
                if not p:
                    return
                self.handle(self.ctrl.export_all(p))
            self.guard(go)

        def on_clear(self):
            def go():
                if not messagebox.askyesno("確認", "將清除所有已載入的資料與結果，確定嗎？"):
                    return
                self.handle(self.ctrl.clear())
                self.tree.delete(*self.tree.get_children())
                self.sheet_sel["values"] = []
                self.sheet_sel.set("")
            self.guard(go)

    return App


def main() -> int:
    App = build_app()
    App().mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
