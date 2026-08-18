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
    大部分處理仍是同步執行，只有「匯入標單」與「批次執行」（最容易遇到大檔案、
    多分頁）改成背景執行緒跑，避免掃描十幾二十個分頁時整個視窗被系統標記為
    「沒有回應」。跑的時候標題列會顯示「（運算中…）」，此時不要重複點擊同一顆按鈕。
"""

from __future__ import annotations

import sys
import traceback
from pathlib import Path

import pandas as pd

from mep_toolkit import (
    clean_boq, verify_amount, verify_section_totals, cost_breakdown, diff_boq,
    classify_items, pick_boq_sheet, multi_sheet_warning,
    list_sheet_names, batch_clean_and_verify,
    scan_formula_errors, compare_sheet_structure, load_price_history, check_price_outliers,
    boq_to_price_db,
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
        picked = ""
        if isinstance(sheet, str) and sheet.strip().isdigit():
            sheet = int(sheet.strip())

        # 整個載入流程（自動選分頁時的全分頁掃描／實際清整／公式健檢）都可能要碰同一份
        # 活頁簿好幾次；開一次 ExcelFile 全程共用，不要各自傳路徑各自重開——mep_toolkit.py
        # clean_boq() 的文件說明過，22 分頁 1.2MB 的檔案重複開檔要 339 秒，共用同一個
        # ExcelFile 只要 12 秒。
        with pd.ExcelFile(p) as xf:
            if isinstance(sheet, str) and not sheet.strip():
                # 分頁欄位留白時自動挑「可計價項目最多」的分頁。
                # 標單常見「總表 + 細項」，總表每項都是 1 式 × 總價，
                # 逕自讀第一張會讓覆核永遠是 0 筆異常。
                best, scan = pick_boq_sheet(xf)
                if best is None:
                    return False, "所有分頁都解析不出可計價項目，請檢查表頭或指定分頁。", None
                warn = multi_sheet_warning(scan, best)
                if warn:
                    return False, warn, None
                sheet, picked = best, f"，自動選用分頁「{best}」"
            try:
                df = clean_boq(xf, sheet_name=sheet)
            except Exception as e:
                return False, f"解析失敗：{e}", None

            n_item = int((df.row_type == "item").sum())
            n_sec = int((df.row_type == "section").sum())
            if n_item == 0:
                return False, "解析出 0 筆可計價項目，欄位對應可能錯誤，請檢查 COLUMN_ALIASES。", None

            # 公式健檢：不管檔案結構解不解得開都能跑，這裡順便做一次，成本很低
            # （實測真實大檔案也在 1 秒內），廠商編輯時刪列弄斷公式參照會留下
            # #REF! 這類錯誤代碼，跟儲存格本來就是空白是完全不同的問題。
            errs = scan_formula_errors(xf)
        err_note = f"；發現 {len(errs)} 處公式錯誤，請至「公式錯誤」分頁確認" if len(errs) else ""

        if is_old:
            self.old_path, self.old_df = p, df
            self.results["公式錯誤（舊版）"] = errs
            return True, f"已載入舊版：{p.name}（項目 {n_item}、章節 {n_sec}）{picked}{err_note}", df

        self.boq_path, self.df = p, df
        self.results["清整後標單"] = df
        self.results["公式錯誤"] = errs
        return True, f"已載入：{p.name}（項目 {n_item}、章節 {n_sec}）{picked}{err_note}", df

    def run_verify(self, tol: float = 1.0):
        if self.df is None:
            return False, "請先匯入標單。", None
        chk = verify_amount(self.df, tol=tol)
        bad = chk[chk.flag != "OK"]
        self.results["覆核異常"] = bad
        counts = ", ".join(f"{k} {v} 列" for k, v in bad.flag.value_counts().items()) or "無"

        # 章節合計核對：明細被改過但合計沒跟著改時，逐列覆核每列都是 OK，只有合計對不起來。
        sub = verify_section_totals(self.df, tol=tol)
        extra = ""
        if len(sub):
            self.results["章節合計核對"] = sub
            n_sub_bad = int((sub.flag != "OK").sum())
            extra = f"；章節合計 {len(sub)} 個，異常 {n_sub_bad} 個"
        return True, f"覆核完成：異常 {len(bad)} / {len(chk)} 列（{counts}）{extra}", bad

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
        items["system"], items["system_source"] = classify_items(items)
        # 未分類 + 靠章節推定的，都放進同一張待確認表供人工抽查
        pending = items[items.system_source != "品名規格"][
            ["src_row", "item_no", "name", "spec", "section_path",
             "unit", "qty", "unit_price", "amount", "system", "system_source"]]
        self.results["系統別待確認"] = pending

        row = by_sys[by_sys.system == "未分類"]["佔比%"]
        unc_pct = float(row.iloc[0]) if len(row) else 0.0
        warn = "   ⚠ 未分類超過 5%，建議先補 SYSTEM_KEYWORDS" if unc_pct > 5 else ""
        n_guess = int((items.system_source == "章節").sum())
        guess = f"；依章節推定 {n_guess} 筆待抽查" if n_guess else ""
        msg = (f"總額 {rpt['total_amount']:,.0f} 元 / {rpt['floor_area_ping']:,.2f} 坪 "
               f"= {rpt['cost_per_ping']:,.0f} 元/坪；未分類 {unc_pct}%{guess}{warn}")
        return True, msg, by_sys

    def run_diff(self):
        if self.df is None or self.old_df is None:
            return False, "需同時匯入「新版標單」與「舊版標單」。", None

        # 粗粒度結構比對先跑：逐項比對前先看列數/欄數落差大不大，落差很大時
        # 下面的逐項比對會列出一大堆新增/刪除，那是預期現象，不是 diff_boq 壞了。
        struct_note = ""
        if self.boq_path and self.old_path:
            try:
                struct_cmp = compare_sheet_structure(self.old_path, self.boq_path)
                self.results["結構比對"] = struct_cmp
                n_struct_bad = int((struct_cmp.flag != "OK").sum())
                if n_struct_bad:
                    struct_note = f"；結構比對：{n_struct_bad} 個分頁落差超過門檻（詳見「結構比對」分頁）"
            except Exception:
                pass  # 結構比對是額外的輔助資訊，失敗不影響主要的逐項比對

        try:
            dd = diff_boq(self.old_df, self.df)
        except ValueError as e:
            return False, f"比對失敗：{e}", None
        self.results["設計變更"] = dd
        unresolved = dd[dd.change_type == "無法比對（項次重複）"]
        changed = dd[~dd.change_type.isin(["無變更", "無法比對（項次重複）"])]
        note = f"；另有 {len(unresolved)} 筆項次重複無法自動比對，需人工確認" if len(unresolved) else ""
        return True, (f"變更 {len(changed)} 項，總差額 {dd.amount_delta.sum():,.0f} 元{note}{struct_note}"), dd

    def run_price_check(self, price_db_path: str):
        """拿目前已匯入的標單（新版）跟歷史報價資料庫比對，抓出明顯偏離行情的單價。

        歷史報價資料庫是外部 CSV（例如批次報價整理工具的產出），需含
        品名／未稅單價兩欄；系統大類欄位有的話會用來縮小比對範圍。
        """
        if self.df is None:
            return False, "請先匯入標單。", None
        p = Path(price_db_path)
        if not p.exists():
            return False, f"找不到歷史報價資料庫：{p}", None
        try:
            price_db = load_price_history(p)
        except ValueError as e:
            return False, f"歷史報價資料庫格式不符：{e}", None
        except Exception as e:
            return False, f"讀取失敗：{e}", None

        out = check_price_outliers(self.df, price_db)
        self.results["單價比對"] = out
        out_flags = out[out.flag.isin(["單價明顯偏低", "單價明顯偏高"])]
        covered = out[~out.flag.isin(["無歷史資料", "財務彙總科目，不納入比對"])]
        return True, (f"歷史資料庫 {len(price_db)} 筆；標單 {len(out)} 項中 {len(covered)} 項"
                      f"有比對到歷史記錄，其中 {len(out_flags)} 項明顯偏離行情"
                      f"（這是關鍵字比對，不是精確料號比對，請對照 matched_names 欄自行核對）"), out

    # ---------------- 批次多分頁 ----------------

    def list_batch_sheets(self, path: str):
        """列出檔案內所有分頁名稱，供批次視窗建立勾選清單。"""
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", []
        try:
            names = list_sheet_names(p)
        except Exception as e:
            return False, f"讀取分頁清單失敗：{e}", []
        if not names:
            return False, "檔案內沒有任何工作表。", []
        return True, f"共 {len(names)} 個分頁", names

    def run_batch(self, path: str, sheet_names: list[str], tol: float = 1.0,
                  area_m2: str | float | None = None):
        """對多個分頁批次執行清整＋覆核，選填樓地板面積時額外合併算系統別造價。"""
        p = Path(path)
        if not p.exists():
            return False, f"找不到檔案：{p}", None
        if not sheet_names:
            return False, "請至少勾選一個分頁。", None

        result = batch_clean_and_verify(p, sheet_names, tol=tol)
        summary, items, bad = result["summary"], result["items"], result["bad"]
        self.results["批次總覽"] = summary
        if len(items):
            self.results["批次清整標單"] = items
        if len(bad):
            self.results["批次覆核異常"] = bad
        if len(result["subtotals"]):
            self.results["批次章節合計核對"] = result["subtotals"]

        area_note = ""
        if area_m2 not in (None, ""):
            try:
                area = float(area_m2)
            except (TypeError, ValueError):
                area = None
            if area and area > 0 and len(items):
                rpt = cost_breakdown(items, floor_area_m2=area)
                self.results["批次系統別造價"] = rpt["by_system"]
                item_rows = items[items.row_type == "item"].copy()
                item_rows["system"], item_rows["system_source"] = classify_items(item_rows)
                self.results["批次系統別待確認"] = item_rows[
                    item_rows.system_source != "品名規格"][
                    ["sheet", "src_row", "item_no", "name", "spec", "section_path",
                     "unit", "qty", "unit_price", "amount", "system", "system_source"]]
                area_note = (f"；合併造價 {rpt['total_amount']:,.0f} 元 / "
                            f"{rpt['floor_area_ping']:,.2f} 坪 = {rpt['cost_per_ping']:,.0f} 元/坪")
            elif area_m2:
                area_note = "；樓地板面積需為正數，已略過系統別造價"

        n_ok = len(summary) - len(result["failed_sheets"])
        msg = (f"批次完成：{n_ok}/{len(summary)} 分頁成功，"
              f"項目共 {len(items)} 筆，覆核異常 {len(bad)} 筆{area_note}")
        if result["failed_sheets"]:
            msg += f"；失敗分頁：{result['failed_sheets']}"
        return True, msg, summary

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

        # 先剔除 wbs 空白／缺漏的列（常見於檔案底部的說明文字、空白列），
        # 避免這類列的 budget 被 fillna(0.0) 誤當成「金額為 0 的合法項目」收進來。
        wbs_str = df["wbs"].astype(str).str.strip()
        valid = df["wbs"].notna() & (wbs_str != "") & (wbs_str.str.lower() != "nan")
        dropped = int((~valid).sum())
        df = df[valid].copy()

        df["budget"] = pd.to_numeric(df["budget"], errors="coerce").fillna(0.0)
        self.sap_budget = df[["wbs", "budget"]].reset_index(drop=True)

        note = f"（已略過 {dropped} 列缺少 wbs 的空白/說明列）" if dropped else ""
        return True, (f"已載入預算 {len(self.sap_budget)} 列，"
                      f"合計 {self.sap_budget['budget'].sum():,.0f} 元{note}"), self.sap_budget

    def run_reconcile(self, tol: float = 1.0, minor_pct: float = 5.0):
        if self.sap_budget is None or self.sap_actual is None:
            return False, "需同時載入「預算表」與「SAP 實際」。", None
        m = reconcile(self.sap_budget, self.sap_actual, tol=tol, minor_pct=minor_pct)
        self.results["預算vs實際"] = m
        major = m[m.status == "顯著超支"]
        minor = m[m.status == "輕微超支"]
        nobudget = m[m.status.str.startswith("無預算")]
        return True, (f"對帳完成：顯著超支 {len(major)} 項、輕微超支 {len(minor)} 項、"
                      f"無預算卻已發生 {len(nobudget)} 項"), m

    # ---------------- 資料庫匯入 ----------------

    def run_db_import(self, update_date: str = ""):
        """把目前已匯入的標單（新版）填入「機電工程材料歷史價格資料庫」既有欄位格式。

        直接用已經清整好的標單（self.df），不是另外讀一份原始檔案——
        品名/規格/數量/單位/單價都已經在清整階段解析好了，不需要再猜欄位對應。
        系統大類欄位沿用 classify_items() 的判斷（跟「系統別造價」同一套邏輯，
        兩邊分類結果一定一致）。廠商簡稱/廠商全名/報價編號留空：標單階段本來
        就沒有這些資訊（要等決標後才有），不編造假資料。
        """
        if self.df is None:
            return False, "請先匯入標單。", None
        source_name = self.boq_path.name if self.boq_path else ""
        out = boq_to_price_db(self.df, source_filename=source_name,
                               update_date=update_date.strip() or None)
        self.results["歷史價格資料庫"] = out
        n_no_price = int(out["未稅單價"].isna().sum())
        note = f"；{n_no_price} 筆缺單價" if n_no_price else ""
        return True, f"已填入 {len(out)} 筆{note}", out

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
            icon_path = Path(__file__).resolve().parent / "app_icon.ico"
            if icon_path.exists():
                try:
                    self.iconbitmap(str(icon_path))
                except Exception:
                    pass  # 部分平台/主題下 iconbitmap 可能失敗，不影響程式其餘功能
            self.ctrl = Controller()
            self._busy = False
            self._base_title = self.title()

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
            ttk.Button(r2, text="批次跑多分頁...", width=16,
                       command=self.on_batch_open).pack(side="left", padx=2)

            r3 = ttk.Frame(t1); r3.pack(fill="x", pady=2)
            ttk.Button(r3, text="④ 歷史單價比對", width=16,
                       command=self.on_price_check).pack(side="left", padx=2)
            ttk.Label(r3, text="歷史報價資料庫 CSV").pack(side="left", padx=(12, 2))
            self.price_db_var = tk.StringVar(value="")
            ttk.Entry(r3, textvariable=self.price_db_var, width=40).pack(side="left", padx=2)
            ttk.Button(r3, text="選擇...", width=8,
                       command=self.on_pick_price_db).pack(side="left", padx=2)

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

            # 分頁 4：資料庫匯入
            t4 = ttk.Frame(nb, padding=8)
            nb.add(t4, text="資料庫匯入")

            i0 = ttk.Frame(t4); i0.pack(fill="x", pady=2)
            ttk.Button(i0, text="填入歷史價格資料庫格式", width=20,
                       command=self.on_db_import).pack(side="left", padx=2)
            ttk.Label(i0, text="更新時間").pack(side="left", padx=(12, 2))
            self.db_import_date_var = tk.StringVar(value="")
            ttk.Entry(i0, textvariable=self.db_import_date_var, width=14).pack(side="left")
            ttk.Label(i0, text="（留空＝今天）").pack(side="left", padx=2)

            ttk.Label(t4, text="直接用「標單」分頁已匯入、已清整的資料，填入「機電工程材料歷史"
                              "價格資料庫」既有欄位格式（序號/更新時間/系統大類/系統子類/"
                              "廠商簡稱/廠商全名/報價編號/品名/規格/未稅單價/含稅單價/單位/"
                              "品牌備註/來源檔案），欄位順序跟既有 CSV 範本一致，可直接沿用。",
                      foreground="#666", wraplength=900, justify="left").pack(anchor="w", pady=6)
            ttk.Label(t4, text="廠商簡稱/廠商全名/報價編號留空：標單階段還沒有這些資訊"
                              "（決標後才有），不會編造假資料。",
                      foreground="#666", wraplength=900, justify="left").pack(anchor="w", pady=2)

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
            """把未預期的例外顯示在畫面上，不讓視窗默默關掉。

            所有按鈕都經過這裡，所以也在這裡統一擋「背景運算還在跑時按下其他按鈕」：
            匯入標單／批次執行丟到背景執行緒後，會直接在該執行緒修改 self.ctrl 的狀態
            （見 run_async），如果背景還沒跑完使用者又點了覆核／造價／對帳這類同步按鈕，
            兩邊會同時讀寫同一份 Controller 狀態（self.ctrl.df、self.ctrl.results 等），
            理論上可能讀到寫到一半的殘缺資料。原本只有「重複點同一顆背景按鈕」會被擋
            （run_async 內部的 _busy 檢查），這裡把防線往外拉，涵蓋所有按鈕。
            """
            if self._busy:
                messagebox.showinfo("處理中", "上一個操作還在背景執行，請稍候再試。")
                return
            try:
                fn()
            except Exception as e:
                self.log(f"未預期錯誤：{e}", "err")
                self.log(traceback.format_exc())
                messagebox.showerror("未預期錯誤", str(e))

        def run_async(self, work, on_done, busy_msg="運算中，請稍候…"):
            """在背景執行緒跑 work()（純運算，內部不可碰任何 Tk 元件），完成後
            把結果送回主執行緒呼叫 on_done(result)，讓後續的畫面更新照舊在主執行緒進行。

            用途：像「自動選分頁」這種要整份活頁簿逐分頁解析一遍才能判斷的操作，
            碰到十幾二十個分頁的大檔案還是要跑好幾秒；同步做的話 Tk 事件迴圈整段
            時間沒被抽空處理，Windows 就會把視窗標成「沒有回應」。丟到背景執行緒
            後主迴圈能持續回應，改用標題列的「（運算中…）」提示使用者。

            work() 裡只能呼叫 Controller 方法（純 Python／pandas 運算，不含任何
            tkinter 呼叫）；on_done 才是真正碰 self.tree／self.log 等元件的地方。
            """
            if self._busy:
                messagebox.showinfo("處理中", "上一個操作還在執行，請稍候。")
                return
            import threading
            import queue

            q: queue.Queue = queue.Queue()

            def worker():
                try:
                    q.put(("ok", work()))
                except Exception as e:  # noqa: BLE001 — 例外要送回主執行緒顯示，不能在背景執行緒吞掉
                    q.put(("err", (e, traceback.format_exc())))

            self._busy = True
            self.title(f"{self._base_title}（運算中…）")
            self.log(busy_msg)
            threading.Thread(target=worker, daemon=True).start()

            def poll():
                try:
                    status, payload = q.get_nowait()
                except queue.Empty:
                    self.after(120, poll)
                    return
                self._busy = False
                self.title(self._base_title)
                if status == "err":
                    e, tb = payload
                    self.log(f"未預期錯誤：{e}", "err")
                    self.log(tb)
                    messagebox.showerror("未預期錯誤", str(e))
                    return
                on_done(payload)

            self.after(120, poll)

        # -------- 按鈕 --------
        def on_import_boq(self):
            def go():
                p = filedialog.askopenfilename(title="選擇標單（新版）", filetypes=XLSX)
                if not p:
                    return
                sheet = self.sheet_var.get()
                self.run_async(
                    lambda: self.ctrl.load_boq(p, sheet),
                    lambda result: self.handle(result, "清整後標單"),
                    busy_msg=f"讀取「{Path(p).name}」中…（分頁留空時要先掃過整份活頁簿，大檔案可能要幾秒到十幾秒）",
                )
            self.guard(go)

        def on_import_old(self):
            def go():
                p = filedialog.askopenfilename(title="選擇舊版標單", filetypes=XLSX)
                if not p:
                    return
                sheet = self.sheet_var.get()
                self.run_async(
                    lambda: self.ctrl.load_boq(p, sheet, is_old=True),
                    self.handle,
                    busy_msg=f"讀取「{Path(p).name}」中…",
                )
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

        def on_pick_price_db(self):
            def go():
                p = filedialog.askopenfilename(title="選擇歷史報價資料庫 CSV",
                                               filetypes=[("CSV 檔", "*.csv"), ("所有檔案", "*.*")])
                if p:
                    self.price_db_var.set(p)
            self.guard(go)

        def on_price_check(self):
            def go():
                p = self.price_db_var.get()
                if not p:
                    messagebox.showwarning("尚未選擇", "請先選擇歷史報價資料庫 CSV。")
                    return
                self.handle(self.ctrl.run_price_check(p), "單價比對")
            self.guard(go)

        def on_run_all(self):
            def go():
                if self.ctrl.df is None:
                    messagebox.showwarning("尚未匯入", "請先匯入標單。")
                    return
                try:
                    tol = float(self.tol_var.get() or 1.0)
                except ValueError:
                    messagebox.showwarning("輸入錯誤", "容差必須是數字。")
                    return
                self.handle(self.ctrl.run_verify(tol))
                self.handle(self.ctrl.run_breakdown(self.area_var.get()))
                if self.ctrl.old_df is not None:
                    self.handle(self.ctrl.run_diff())
                self.refresh_sheets()
            self.guard(go)

        def on_batch_open(self):
            """開啟批次多分頁視窗：選檔案 → 勾選分頁 → 設定容差/面積 → 執行。"""
            def go():
                path = filedialog.askopenfilename(title="選擇要批次處理的 Excel 檔", filetypes=XLSX)
                if not path:
                    return
                ok, msg, names = self.ctrl.list_batch_sheets(path)
                if not ok:
                    self.log(msg, "err")
                    messagebox.showwarning("無法讀取分頁", msg)
                    return

                win = tk.Toplevel(self)
                win.title(f"批次跑多分頁 — {Path(path).name}")
                win.geometry("420x560")
                win.transient(self)

                ttk.Label(win, text=f"檔案：{Path(path).name}",
                         wraplength=380).pack(anchor="w", padx=10, pady=(10, 4))
                ttk.Label(win, text=f"共 {len(names)} 個分頁，勾選要處理的分頁：",
                         foreground="#666").pack(anchor="w", padx=10)

                list_frame = ttk.Frame(win)
                list_frame.pack(fill="both", expand=True, padx=10, pady=6)
                canvas = tk.Canvas(list_frame, highlightthickness=0)
                scroll = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
                inner = ttk.Frame(canvas)
                inner.bind("<Configure>",
                          lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
                canvas.create_window((0, 0), window=inner, anchor="nw")
                canvas.configure(yscrollcommand=scroll.set)
                canvas.pack(side="left", fill="both", expand=True)
                scroll.pack(side="right", fill="y")

                check_vars: dict[str, tk.BooleanVar] = {}
                for name in names:
                    v = tk.BooleanVar(value=True)
                    check_vars[name] = v
                    ttk.Checkbutton(inner, text=name, variable=v).pack(anchor="w", pady=1)

                btn_row = ttk.Frame(win)
                btn_row.pack(fill="x", padx=10, pady=(0, 6))
                ttk.Button(btn_row, text="全選",
                          command=lambda: [v.set(True) for v in check_vars.values()]
                          ).pack(side="left", padx=2)
                ttk.Button(btn_row, text="取消全選",
                          command=lambda: [v.set(False) for v in check_vars.values()]
                          ).pack(side="left", padx=2)

                opt_row = ttk.Frame(win)
                opt_row.pack(fill="x", padx=10, pady=4)
                ttk.Label(opt_row, text="容差 元").pack(side="left")
                batch_tol = tk.StringVar(value="1.0")
                ttk.Entry(opt_row, textvariable=batch_tol, width=8).pack(side="left", padx=(2, 12))
                ttk.Label(opt_row, text="樓地板 m²（選填，填了會合併算系統別造價）").pack(side="left")

                opt_row2 = ttk.Frame(win)
                opt_row2.pack(fill="x", padx=10, pady=(0, 8))
                batch_area = tk.StringVar(value="")
                ttk.Entry(opt_row2, textvariable=batch_area, width=14).pack(side="left")

                def do_run():
                    chosen = [n for n, v in check_vars.items() if v.get()]
                    if not chosen:
                        messagebox.showwarning("尚未勾選", "請至少勾選一個分頁。")
                        return
                    try:
                        tol = float(batch_tol.get() or 1.0)
                    except ValueError:
                        messagebox.showwarning("輸入錯誤", "容差必須是數字。")
                        return
                    area = batch_area.get()

                    def on_done(result):
                        ok2, msg2, _ = result
                        self.log(msg2, "ok" if ok2 else "err")
                        if not ok2:
                            messagebox.showwarning("處理未完成", msg2)
                            return
                        self.refresh_sheets()
                        self.sheet_sel.set("批次總覽")
                        self.show_table("批次總覽")
                        win.destroy()

                    self.run_async(
                        lambda: self.ctrl.run_batch(path, chosen, tol=tol, area_m2=area),
                        on_done,
                        busy_msg=f"批次處理 {len(chosen)} 個分頁中…",
                    )

                ttk.Button(win, text="開始批次執行", command=lambda: self.guard(do_run)
                          ).pack(pady=(4, 10))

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

        def on_db_import(self):
            def go():
                self.handle(self.ctrl.run_db_import(self.db_import_date_var.get()), "歷史價格資料庫")
            self.guard(go)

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
