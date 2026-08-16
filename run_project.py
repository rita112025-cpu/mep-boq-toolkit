"""
run_project.py — 對「一份真實標單」跑完整套檢查，輸出一個多分頁 Excel 報表。

用法:
    python run_project.py --boq 標單.xlsx --area 8500
    python run_project.py --boq 標單.xlsx --area 8500 --sheet "機電標單"
    python run_project.py --boq 新版.xlsx --old 舊版.xlsx --area 8500   # 加做設計變更比對

輸出:
    <標單檔名>_檢查報表.xlsx
      分頁1 清整後標單   全部列，含 src_row 可回溯原檔
      分頁2 覆核異常     數量×單價≠複價、缺數量單價、缺複價
      分頁3 系統別造價   金額、佔比、單坪造價
      分頁4 未分類明細   關鍵字沒命中的項目（必看）
      分頁5 設計變更     只有帶 --old 時才產生

環境需求: pip install pandas openpyxl
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

from mep_toolkit import clean_boq, verify_amount, cost_breakdown, diff_boq, classify_system


def main() -> int:
    ap = argparse.ArgumentParser(description="機電標單清整 / 覆核 / 造價分析")
    ap.add_argument("--boq", required=True, help="標單 Excel 路徑")
    ap.add_argument("--area", type=float, required=True, help="總樓地板面積（平方公尺）")
    ap.add_argument("--sheet", default=0, help="工作表名稱或索引，預設第一張")
    ap.add_argument("--old", default=None, help="舊版標單路徑（要做設計變更比對時才給）")
    ap.add_argument("--tol", type=float, default=1.0, help="複價容差（元），預設 1.0")
    args = ap.parse_args()

    boq_path = Path(args.boq)
    if not boq_path.exists():
        print(f"[錯誤] 找不到檔案: {boq_path}", file=sys.stderr)
        return 1

    sheet = args.sheet
    if isinstance(sheet, str) and sheet.isdigit():
        sheet = int(sheet)

    # ---------- 1. 清整 ----------
    try:
        df = clean_boq(boq_path, sheet_name=sheet)
    except ValueError as e:
        print(f"[錯誤] 標單解析失敗: {e}", file=sys.stderr)
        print("       請檢查表頭是否在前 30 列內，或補 COLUMN_ALIASES 欄位別名。", file=sys.stderr)
        return 2

    n_item = int((df.row_type == "item").sum())
    n_sec = int((df.row_type == "section").sum())
    print(f"[1/4] 清整完成：可計價項目 {n_item} 列、章節列 {n_sec} 列")
    if n_item == 0:
        print("[錯誤] 沒有解析出任何可計價項目，欄位對應可能錯誤。", file=sys.stderr)
        return 3

    # ---------- 2. 覆核 ----------
    chk = verify_amount(df, tol=args.tol)
    bad = chk[chk.flag != "OK"]
    print(f"[2/4] 覆核完成：異常 {len(bad)} 列 / 共 {len(chk)} 列")
    for f, c in bad.flag.value_counts().items():
        print(f"        - {f}: {c} 列")

    # ---------- 3. 造價 ----------
    rpt = cost_breakdown(df, floor_area_m2=args.area)
    by_sys = rpt["by_system"]
    unc = by_sys[by_sys.system == "未分類"]["佔比%"]
    unc_pct = float(unc.iloc[0]) if len(unc) else 0.0
    print(f"[3/4] 造價完成：總額 {rpt['total_amount']:,.0f} 元 / "
          f"{rpt['floor_area_ping']:,.2f} 坪 = {rpt['cost_per_ping']:,.0f} 元/坪")
    print(f"        未分類佔比 {unc_pct}%" + ("   <<< 超過 5%，關鍵字表需補充" if unc_pct > 5 else ""))

    items = df[df.row_type == "item"].copy()
    items["system"] = [classify_system(f"{n or ''} {s or ''}")
                       for n, s in zip(items["name"], items["spec"])]
    unclassified = items[items.system == "未分類"][
        ["src_row", "item_no", "name", "spec", "unit", "qty", "unit_price", "amount"]]

    # ---------- 4. 設計變更（選用） ----------
    dd = None
    if args.old:
        old_path = Path(args.old)
        if not old_path.exists():
            print(f"[錯誤] 找不到舊版檔案: {old_path}", file=sys.stderr)
            return 1
        try:
            old_df = clean_boq(old_path, sheet_name=sheet)
            dd = diff_boq(old_df, df)
            changed = dd[dd.change_type != "無變更"]
            print(f"[4/4] 變更比對完成：{len(changed)} 項變更，"
                  f"總差額 {dd.amount_delta.sum():,.0f} 元")
        except ValueError as e:
            print(f"[警告] 變更比對失敗，略過此分頁: {e}", file=sys.stderr)
    else:
        print("[4/4] 未提供 --old，略過設計變更比對")

    # ---------- 輸出 ----------
    out = boq_path.with_name(f"{boq_path.stem}_檢查報表.xlsx")
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="清整後標單", index=False)
        bad.to_excel(w, sheet_name="覆核異常", index=False)
        by_sys.to_excel(w, sheet_name="系統別造價", index=False)
        unclassified.to_excel(w, sheet_name="未分類明細", index=False)
        if dd is not None:
            dd.to_excel(w, sheet_name="設計變更", index=False)

    print(f"\n報表已輸出: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
