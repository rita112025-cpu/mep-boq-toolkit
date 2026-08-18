"""
run_project.py — 對「一份真實標單」跑完整套檢查，輸出一個多分頁 Excel 報表。

用法:
    python run_project.py --boq 標單.xlsx --area 8500
    python run_project.py --boq 標單.xlsx --area 8500 --sheet "機電標單"
    python run_project.py --boq 新版.xlsx --old 舊版.xlsx --area 8500   # 加做設計變更比對
    python run_project.py --boq 標單.xlsx --area 8500 --price-db 歷史報價.csv  # 加做單價比對

不給 --sheet 時會掃描全部分頁，自動挑「可計價項目最多」的那張當明細。
標單常見「總表 + 細項」的寫法，總表每項都是「1 式 × 總價」，
數量×單價恆等於複價，若逕自讀第一張分頁，覆核會永遠回報 0 筆異常。

輸出:
    <標單檔名>_檢查報表.xlsx
      分頁1 清整後標單    全部列，含 src_row 可回溯原檔、formula_error 標公式錯誤
      分頁2 覆核異常      數量×單價≠複價、缺數量單價、缺複價、公式錯誤
      分頁3 章節合計核對  小計／合計列 vs 該範圍明細加總（逐列覆核抓不到的錯）
      分頁4 總表對明細    總表大項 vs 明細章節加總（有兩張以上分頁時才產生）
      分頁5 系統別造價    金額、佔比、單坪造價
      分頁6 系統別待確認  未分類、以及靠章節推定而非品名判定的項目（必看）
      分頁7 分頁掃描      各分頁解析結果，說明為什麼選這一張
      分頁8 設計變更      只有帶 --old 時才產生
      分頁9 結構比對      只有帶 --old 時才產生，粗粒度列數/欄數落差，先於逐項比對
      分頁10 單價比對     只有帶 --price-db 時才產生，跟歷史報價資料庫比對抓離群單價

環境需求: pip install pandas openpyxl
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

import pandas as pd

from mep_toolkit import (
    clean_boq, verify_amount, verify_section_totals, compare_totals,
    cost_breakdown, diff_boq, classify_items, pick_boq_sheet, multi_sheet_warning,
    scan_formula_errors, compare_sheet_structure, load_price_history, check_price_outliers,
)


def main() -> int:
    ap = argparse.ArgumentParser(description="機電標單清整 / 覆核 / 造價分析")
    ap.add_argument("--boq", required=True, help="標單 Excel 路徑")
    ap.add_argument("--area", type=float, required=True, help="總樓地板面積（平方公尺）")
    ap.add_argument("--sheet", default=None, help="工作表名稱或索引；不給則自動挑明細分頁")
    ap.add_argument("--old", default=None, help="舊版標單路徑（要做設計變更比對時才給）")
    ap.add_argument("--tol", type=float, default=1.0, help="複價容差（元），預設 1.0")
    ap.add_argument("--price-db", default=None,
                     help="歷史報價資料庫 CSV 路徑（要做單價離群比對時才給，需含 品名／未稅單價 欄）")
    args = ap.parse_args()

    boq_path = Path(args.boq)
    if not boq_path.exists():
        print(f"[錯誤] 找不到檔案: {boq_path}", file=sys.stderr)
        return 1

    # ---------- 公式健檢 ----------
    # 不管檔案結構解不解得開都能跑，適合在深入解析前先做一次快速確認：
    # 廠商編輯時刪列/搬動列把公式參照弄斷，會留下 #REF! 這類錯誤代碼。
    errs = scan_formula_errors(boq_path)
    if len(errs):
        print(f"[公式健檢] 發現 {len(errs)} 處公式錯誤（例如廠商編輯時刪列弄斷了公式參照）：")
        for _, r in errs.head(5).iterrows():
            print(f"        {r['sheet']}!{r['cell']}  {r['error_code']}")
        if len(errs) > 5:
            print(f"        ... 其餘 {len(errs) - 5} 處請見報表「公式錯誤」分頁")
    else:
        print("[公式健檢] 未發現公式錯誤代碼。")

    # ---------- 0. 選分頁 ----------
    scan = pd.DataFrame()
    summary_sheet = None
    if args.sheet is None:
        sheet, scan = pick_boq_sheet(boq_path)
        if sheet is None:
            print("[錯誤] 所有分頁都解析不出可計價項目：", file=sys.stderr)
            print(scan.to_string(index=False), file=sys.stderr)
            return 2
        print("[0/5] 分頁掃描：")
        for _, r in scan.iterrows():
            mark = " <<< 採用" if r["sheet"] == sheet else ""
            print(f"        {r['sheet']}: 項目 {r['item_count']} 列 / "
                  f"合計 {r['total_amount'] or 0:,.0f} 元 {r['note']}{mark}")

        warn = multi_sheet_warning(scan, sheet)
        if warn:
            print(f"\n[錯誤] {warn}", file=sys.stderr)
            return 4

        # 項目數最少的另一張分頁，通常就是總表，拿來跟明細交叉核對
        others = scan[(scan.item_count > 0) & (scan.sheet != sheet)]
        if len(others):
            summary_sheet = str(others.sort_values("item_count").iloc[0]["sheet"])
    else:
        sheet = int(args.sheet) if str(args.sheet).isdigit() else args.sheet
        print(f"[0/5] 指定分頁：{sheet}")

    # ---------- 1. 清整 ----------
    try:
        df = clean_boq(boq_path, sheet_name=sheet)
    except ValueError as e:
        print(f"[錯誤] 標單解析失敗: {e}", file=sys.stderr)
        print("       請檢查表頭是否在前 30 列內，或補 COLUMN_ALIASES 欄位別名。", file=sys.stderr)
        return 2

    counts = df.row_type.value_counts().to_dict()
    n_item = counts.get("item", 0)
    print(f"[1/5] 清整完成：可計價項目 {n_item} 列、章節 {counts.get('section', 0)} 列、"
          f"合計列 {counts.get('subtotal', 0)} 列、規格續行 {counts.get('note', 0)} 列")
    if n_item == 0:
        print("[錯誤] 沒有解析出任何可計價項目，欄位對應可能錯誤。", file=sys.stderr)
        return 3

    # ---------- 2. 逐列覆核 ----------
    chk = verify_amount(df, tol=args.tol)
    bad = chk[chk.flag != "OK"]
    print(f"[2/5] 逐列覆核：異常 {len(bad)} 列 / 共 {len(chk)} 列")
    for f, c in bad.flag.value_counts().items():
        print(f"        - {f}: {c} 列")

    # ---------- 3. 合計核對 ----------
    sub = verify_section_totals(df, tol=args.tol)
    sub_bad = sub[sub.flag != "OK"] if len(sub) else sub
    print(f"[3/5] 章節合計核對：{len(sub)} 個合計列，異常 {len(sub_bad)} 個")
    for _, r in sub_bad.iterrows():
        print(f"        - 原檔第 {r['src_row']} 列「{r['l1']}」表列 {r['stated_amount']:,.0f}"
              f" / 明細({r['covers_rows']}) {r['block_sum']:,.0f}"
              f" / 差 {r['diff']:+,.0f} 元")

    cmp_df = pd.DataFrame()
    if summary_sheet:
        try:
            cmp_df = compare_totals(clean_boq(boq_path, sheet_name=summary_sheet), df, tol=args.tol)
            cmp_bad = cmp_df[cmp_df.flag != "OK"]
            print(f"        總表「{summary_sheet}」對明細：{len(cmp_df)} 個大項，異常 {len(cmp_bad)} 個")
            for _, r in cmp_bad.iterrows():
                print(f"        - {r['name']}：總表 {r['summary_amount'] or 0:,.0f}"
                      f" / 明細 {r['detail_amount'] or 0:,.0f}"
                      f" -> {r['flag']}")
        except ValueError as e:
            print(f"        [警告] 總表分頁「{summary_sheet}」無法解析，略過交叉核對：{e}",
                  file=sys.stderr)

    # ---------- 4. 造價 ----------
    rpt = cost_breakdown(df, floor_area_m2=args.area)
    by_sys = rpt["by_system"]
    unc = by_sys[by_sys.system == "未分類"]["佔比%"]
    unc_pct = float(unc.iloc[0]) if len(unc) else 0.0
    print(f"[4/5] 造價完成：總額 {rpt['total_amount']:,.0f} 元 / "
          f"{rpt['floor_area_ping']:,.2f} 坪 = {rpt['cost_per_ping']:,.0f} 元/坪")
    print(f"        未分類佔比 {unc_pct}%" + ("   <<< 超過 5%，關鍵字表需補充" if unc_pct > 5 else ""))

    items = df[df.row_type == "item"].copy()
    items["system"], items["system_source"] = classify_items(items)

    # 靠章節推定的項目要人工抽查：章節結束後的零星列（臨時假設、雜項）會繼承
    # 前一個章節，看起來有系統別但其實是推定出來的，不攤開就會被當成已確認。
    n_guess = int((items.system_source == "章節").sum())
    if n_guess:
        print(f"        其中 {n_guess} 筆是依章節推定（非品名判定），請至「系統別待確認」分頁抽查")

    pending = items[items.system_source != "品名規格"][
        ["src_row", "item_no", "name", "spec", "section_path",
         "unit", "qty", "unit_price", "amount", "system", "system_source"]]

    # ---------- 5. 設計變更（選用） ----------
    dd = None
    struct_cmp = pd.DataFrame()
    if args.old:
        old_path = Path(args.old)
        if not old_path.exists():
            print(f"[錯誤] 找不到舊版檔案: {old_path}", file=sys.stderr)
            return 1

        # 粗粒度結構比對先跑：逐項比對前先看列數/欄數落差大不大，
        # 落差很大時逐項比對會出現一大堆新增/刪除，這是預期會發生的事，
        # 不是 diff_boq 的邏輯有問題。
        try:
            struct_cmp = compare_sheet_structure(old_path, boq_path)
            struct_bad = struct_cmp[struct_cmp.flag != "OK"]
            if len(struct_bad):
                print(f"        結構比對：{len(struct_bad)} 個分頁落差超過門檻，"
                      f"下面的設計變更比對可能會列出大量新增/刪除，屬預期現象：")
                for _, r in struct_bad.iterrows():
                    print(f"        - {r['sheet']}：{r['flag']}")
        except Exception as e:
            print(f"        [警告] 結構比對失敗，略過：{e}", file=sys.stderr)

        try:
            old_sheet = sheet
            if args.sheet is None:
                old_sheet = pick_boq_sheet(old_path)[0] or sheet
            old_df = clean_boq(old_path, sheet_name=old_sheet)
            dd = diff_boq(old_df, df)
            unresolved = dd[dd.change_type == "無法比對（項次重複）"]
            changed = dd[~dd.change_type.isin(["無變更", "無法比對（項次重複）"])]
            print(f"[5/5] 變更比對完成（舊版分頁：{old_sheet}）：{len(changed)} 項變更，"
                  f"總差額 {dd.amount_delta.sum():,.0f} 元")
            if len(unresolved):
                print(f"        另有 {len(unresolved)} 筆因項次在同一版標單裡重複，"
                      f"無法自動比對，需人工確認（詳見「設計變更」分頁）")
        except ValueError as e:
            print(f"[警告] 變更比對失敗，略過此分頁: {e}", file=sys.stderr)
    else:
        print("[5/5] 未提供 --old，略過設計變更比對")

    # ---------- 單價比對（選用） ----------
    price_out = pd.DataFrame()
    if args.price_db:
        price_db_path = Path(args.price_db)
        if not price_db_path.exists():
            print(f"[警告] 找不到歷史報價資料庫: {price_db_path}，略過單價比對", file=sys.stderr)
        else:
            try:
                price_db = load_price_history(price_db_path)
                price_out = check_price_outliers(df, price_db)
                out_flags = price_out[price_out.flag.isin(["單價明顯偏低", "單價明顯偏高"])]
                covered = price_out[~price_out.flag.isin(["無歷史資料", "財務彙總科目，不納入比對"])]
                print(f"[單價比對] 歷史資料庫 {len(price_db)} 筆；標單 {len(price_out)} 項中"
                      f" {len(covered)} 項有比對到歷史記錄，其中 {len(out_flags)} 項明顯偏離行情：")
                for _, r in out_flags.head(10).iterrows():
                    print(f"        - {r['name']}：單價 {r['unit_price']:,.0f} / "
                          f"歷史中位數 {r['hist_median']:,.0f}（比對到：{r['matched_names']}）"
                          f" -> {r['flag']}")
                if len(out_flags) > 10:
                    print(f"        ... 其餘 {len(out_flags) - 10} 項請見報表「單價比對」分頁")
                print("        提醒：這是關鍵字比對，不是精確料號比對，比對到的品名"
                      "（matched_names 欄）務必自己核對是否真的是同一種材料。")
            except ValueError as e:
                print(f"[警告] 歷史報價資料庫格式不符，略過單價比對：{e}", file=sys.stderr)

    # ---------- 輸出 ----------
    out = boq_path.with_name(f"{boq_path.stem}_檢查報表.xlsx")
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="清整後標單", index=False)
        if len(errs):
            errs.to_excel(w, sheet_name="公式錯誤", index=False)
        bad.to_excel(w, sheet_name="覆核異常", index=False)
        sub.to_excel(w, sheet_name="章節合計核對", index=False)
        if len(cmp_df):
            cmp_df.to_excel(w, sheet_name="總表對明細", index=False)
        by_sys.to_excel(w, sheet_name="系統別造價", index=False)
        pending.to_excel(w, sheet_name="系統別待確認", index=False)
        if len(scan):
            scan.to_excel(w, sheet_name="分頁掃描", index=False)
        if dd is not None:
            dd.to_excel(w, sheet_name="設計變更", index=False)
        if len(struct_cmp):
            struct_cmp.to_excel(w, sheet_name="結構比對", index=False)
        if len(price_out):
            price_out.to_excel(w, sheet_name="單價比對", index=False)

    total_bad = len(bad) + len(sub_bad) + (len(cmp_df[cmp_df.flag != "OK"]) if len(cmp_df) else 0)
    print(f"\n報表已輸出: {out}")
    print(f"合計異常 {total_bad} 筆" if total_bad else "\n未發現異常。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
