"""
batch_run.py — 對單一 Excel 檔案內多個分頁批次執行清整 + 覆核（可選：合併系統別造價）

用法:
    # 列出檔案內所有分頁名稱（先看有哪些頁可選）
    python batch_run.py --boq 標單.xlsx --list-sheets

    # 批次跑指定分頁
    python batch_run.py --boq 標單.xlsx --sheets "P1電氣,P1空調,P1消防"

    # 批次跑「全部」分頁
    python batch_run.py --boq 標單.xlsx --all-sheets

    # 加上樓地板面積，額外產生合併後的系統別造價分頁（適合各分頁本身就是各系統的標單）
    python batch_run.py --boq 標單.xlsx --all-sheets --area 45000

輸出：<標單檔名>_批次報表.xlsx，固定包含：
    批次總覽      每個分頁一列：狀態、項目數、覆核異常統計、分頁小計金額
    批次清整標單   所有成功分頁的清整結果合併，第一欄標示來源分頁
    批次覆核異常   所有成功分頁的覆核異常合併，第一欄標示來源分頁
    批次章節合計核對 各分頁小計／合計列 vs 該範圍明細加總（逐列覆核抓不到的錯）
    批次系統別造價 （只在有給 --area 時產生）合併全部分頁的項目後，依系統分類統計
    批次系統別待確認（只在有給 --area 時產生）未分類、以及靠章節推定的項目

單一分頁解析失敗不會中斷整批，會記在「批次總覽」的 status／error_message 欄位，
其餘分頁照常處理完畢。

環境需求: pip install pandas openpyxl
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

from mep_toolkit import (
    list_sheet_names, batch_clean_and_verify, cost_breakdown, classify_items,
)


def main() -> int:
    ap = argparse.ArgumentParser(description="多分頁批次清整與覆核")
    ap.add_argument("--boq", required=True, help="標單 Excel 路徑")
    ap.add_argument("--sheets", default=None, help="要處理的分頁名稱，以逗號分隔")
    ap.add_argument("--all-sheets", action="store_true", help="處理檔案內全部分頁")
    ap.add_argument("--list-sheets", action="store_true", help="只列出分頁名稱，不執行批次")
    ap.add_argument("--area", type=float, default=None, help="總樓地板面積（m²），給了才合併算系統別造價")
    ap.add_argument("--tol", type=float, default=1.0, help="複價容差（元），預設 1.0")
    args = ap.parse_args()

    boq_path = Path(args.boq)
    if not boq_path.exists():
        print(f"[錯誤] 找不到檔案: {boq_path}", file=sys.stderr)
        return 1

    try:
        names = list_sheet_names(boq_path)
    except Exception as e:
        print(f"[錯誤] 無法讀取分頁清單: {e}", file=sys.stderr)
        return 2

    if args.list_sheets:
        print(f"共 {len(names)} 個分頁：")
        for n in names:
            print(f"  - {n!r}")
        return 0

    if args.all_sheets:
        sheets = names
    elif args.sheets:
        sheets = [s.strip() for s in args.sheets.split(",") if s.strip()]
        unknown = [s for s in sheets if s not in names]
        if unknown:
            print(f"[錯誤] 檔案中沒有這些分頁: {unknown}", file=sys.stderr)
            print(f"       實際分頁清單: {names}", file=sys.stderr)
            return 3
    else:
        print("[錯誤] 請指定 --sheets 或 --all-sheets（或用 --list-sheets 先看有哪些頁）",
              file=sys.stderr)
        return 4

    print(f"[1/2] 批次處理 {len(sheets)} 個分頁...")
    result = batch_clean_and_verify(boq_path, sheets, tol=args.tol)
    summary = result["summary"]

    for _, row in summary.iterrows():
        mark = "✔" if row["status"] == "成功" else "✘"
        print(f"  {mark} {row['sheet']}：{row['status']}"
              + (f"（項目 {row['item_count']}，異常 "
                 f"{row['mismatch_count'] + row['missing_qty_price_count'] + row['missing_amount_count']}）"
                 if row["status"] == "成功" else f" — {row['error_message']}"))

    if result["failed_sheets"]:
        print(f"\n[警告] {len(result['failed_sheets'])} 個分頁處理失敗：{result['failed_sheets']}")

    items = result["items"]
    bad = result["bad"]
    print(f"\n[2/2] 合計：成功分頁 {len(summary) - len(result['failed_sheets'])} / {len(summary)}，"
          f"項目總數 {len(items)}，覆核異常 {len(bad)}")

    subtotals = result["subtotals"]
    if len(subtotals):
        n_sub_bad = int((subtotals.flag != "OK").sum())
        print(f"       章節合計核對：{len(subtotals)} 個合計列，異常 {n_sub_bad} 個")

    by_sys = unc = None
    if args.area:
        if len(items):
            rpt = cost_breakdown(items, floor_area_m2=args.area)
            by_sys = rpt["by_system"]
            item_rows = items[items.row_type == "item"].copy()
            item_rows["system"], item_rows["system_source"] = classify_items(item_rows)
            unc = item_rows[item_rows.system_source != "品名規格"][
                ["sheet", "src_row", "item_no", "name", "spec", "section_path",
                 "unit", "qty", "unit_price", "amount", "system", "system_source"]]
            print(f"       合併系統別造價：總額 {rpt['total_amount']:,.0f} 元 / "
                  f"{rpt['floor_area_ping']:,.2f} 坪 = {rpt['cost_per_ping']:,.0f} 元/坪")
        else:
            print("       [警告] 沒有任何成功解析的項目，略過系統別造價")

    out = boq_path.with_name(f"{boq_path.stem}_批次報表.xlsx")
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="批次總覽", index=False)
        items.to_excel(w, sheet_name="批次清整標單", index=False)
        bad.to_excel(w, sheet_name="批次覆核異常", index=False)
        if len(subtotals):
            subtotals.to_excel(w, sheet_name="批次章節合計核對", index=False)
        if by_sys is not None:
            by_sys.to_excel(w, sheet_name="批次系統別造價", index=False)
            unc.to_excel(w, sheet_name="批次系統別待確認", index=False)

    print(f"\n報表已輸出: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
