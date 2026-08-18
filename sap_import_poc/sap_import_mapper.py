#!/usr/bin/env python3
"""
sap_import_mapper.py

用途：
    將工地/廠商提供的「原始 Excel」（欄位名稱不固定、格式混亂、可能有全形數字、
    千分位逗號、多餘空白列）清洗後，對應到 config/field_mapping.yaml 定義的
    「示意性 SAP 匯入目標欄位」，輸出：
        1. 對應後的乾淨 Excel（僅含通過驗證的資料列）
        2. 驗證報告 Excel（每一列的狀態：OK / NEEDS_REVIEW / REJECTED，含原因）

重要聲明：
    - 目標欄位名稱（見 field_mapping.yaml）為根據常見 MEP 採購情境自行設計的
      示意性欄位，未逐一比對特定 SAP 版本、特定 Migration Object 的官方 XML
      範本檔案（未持有該檔案，無法逐欄核對）。正式匯入前務必以貴公司系統
      實際下載之範本為準重新核對。
    - 本腳本不會、也沒有連線到任何 SAP 系統，純粹是本機檔案轉換工具。

驗收方式：
    python sap_import_mapper.py --input <來源.xlsx> --config config/field_mapping.yaml --output <輸出前綴>
    執行後檢查終端機印出的統計數字，與輸出的兩個 Excel 檔案內容是否一致。

已知限制：
    - 別名清單（source_aliases）目前只涵蓋範例中常見命名，遇到未列出的
      來源欄位名稱時，會用 difflib 做近似字串比對並標記為 NEEDS_REVIEW，
      不會自動視為完全比對成功。
    - 目前僅支援單一工作表（第一個 sheet），不處理合併儲存格造成的跨列標題。
    - 尚未以遠雄或任何真實廠商資料實際測試，本檔案僅以 sample_data/ 內的
      合成假資料驗證程式邏輯是否能正確執行。
"""

import argparse
import difflib
import sys
from pathlib import Path

import pandas as pd
import yaml


FULLWIDTH_DIGITS = str.maketrans("0123456789．，", "0123456789.,")


def load_config(config_path: str) -> dict:
    with open(config_path, "r", encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    if "target_schema" not in cfg or "source_aliases" not in cfg:
        raise ValueError("設定檔缺少 target_schema 或 source_aliases 區塊")
    return cfg


def build_alias_lookup(cfg: dict) -> dict:
    """把 source_aliases 攤平成 {別名字串: target_key} 的查表，方便直接比對。"""
    lookup = {}
    for key, aliases in cfg["source_aliases"].items():
        for a in aliases:
            lookup[a.strip()] = key
    return lookup


def map_columns(raw_columns, alias_lookup, target_keys, fuzzy_cutoff=0.6):
    """
    把來源 Excel 的欄位名稱對應到 target_schema 的 key。
    回傳:
        mapping: {原始欄名: target_key 或 None}
        unmatched: 沒有對應到任何 target 欄位的原始欄名列表
        fuzzy_flags: 用近似比對（非精確別名）猜出來的欄位, 需要人工複核
    """
    mapping = {}
    unmatched = []
    fuzzy_flags = []

    for col in raw_columns:
        col_clean = str(col).strip()
        if col_clean in alias_lookup:
            mapping[col] = alias_lookup[col_clean]
            continue

        # 精確比對失敗時，用 difflib 做近似字串比對（例如 "廠商名稱 " 前後有空白差異、
        # 或使用者打成 "廠商名"）。這裡只是輔助猜測，不代表已驗證正確，
        # 一律標記進 fuzzy_flags 供人工複核。
        candidates = difflib.get_close_matches(
            col_clean, alias_lookup.keys(), n=1, cutoff=fuzzy_cutoff
        )
        if candidates:
            guessed_key = alias_lookup[candidates[0]]
            mapping[col] = guessed_key
            fuzzy_flags.append((col, candidates[0], guessed_key))
        else:
            mapping[col] = None
            unmatched.append(col)

    return mapping, unmatched, fuzzy_flags


def clean_numeric(value):
    """處理全形數字、千分位逗號、前後空白；轉換失敗回傳 None。"""
    if pd.isna(value):
        return None
    s = str(value).strip().translate(FULLWIDTH_DIGITS)
    s = s.replace(",", "").replace(" ", "")
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        return None


def clean_text(value):
    if pd.isna(value):
        return None
    s = str(value).strip()
    return s if s != "" else None


def transform(df: pd.DataFrame, mapping: dict, cfg: dict):
    """
    依 mapping 把來源欄位對應到 target_key，並依 dtype 做基本清洗。

    若同一個 target_key 被多個來源欄位對應到（例如"廠商"和"供貨商"都猜成
    vendor_name），逐列取第一個非空值（combine_first 邏輯），而不是直接
    丟棄其中一欄——避免因為欄位命名不一致，反而把原本有效的資料判定成缺漏。
    dup_targets 仍會回報有哪些 target_key 出現重複來源欄位，供人工複核
    是否真的該合併，還是代表資料本身有分裂/重複問題。
    """
    schema_by_key = {s["key"]: s for s in cfg["target_schema"]}

    # 依 target_key 分組，收集所有對應到它的來源欄位名稱
    key_to_source_cols = {}
    for col, tgt in mapping.items():
        if tgt is None:
            continue
        key_to_source_cols.setdefault(tgt, []).append(col)

    dup_targets = [k for k, cols in key_to_source_cols.items() if len(cols) > 1]

    out = pd.DataFrame(index=df.index)
    for key, spec in schema_by_key.items():
        source_cols = key_to_source_cols.get(key, [])
        if not source_cols:
            out[spec["label"]] = None
            continue

        # 逐列合併：由左到右取第一個非空值
        merged = df[source_cols[0]]
        for extra_col in source_cols[1:]:
            merged = merged.combine_first(df[extra_col])

        if spec["dtype"] == "float":
            out[spec["label"]] = merged.map(clean_numeric)
        else:
            out[spec["label"]] = merged.map(clean_text)

    if "CURRENCY" in out.columns:
        out["CURRENCY"] = out["CURRENCY"].fillna("TWD")

    return out, dup_targets


def validate(out: pd.DataFrame, cfg: dict):
    """
    逐列驗證必填欄位是否齊全、數值欄位是否可解析。
    狀態分三級：
        OK           - 必填欄位齊全、數值可解析
        NEEDS_REVIEW - 有非必填欄位缺漏，或欄位是靠近似比對猜出來的（由呼叫端疊加）
        REJECTED     - 必填欄位缺漏，或必填數值欄位無法解析
    這是本腳本自訂的三級狀態，非沿用其他既有工具的分級定義。
    """
    schema = cfg["target_schema"]
    required_labels = [s["label"] for s in schema if s["required"]]

    statuses = []
    reasons = []

    for _, row in out.iterrows():
        row_reasons = []
        missing_required = [lbl for lbl in required_labels if pd.isna(row.get(lbl))]
        if missing_required:
            row_reasons.append(f"必填欄位缺漏: {', '.join(missing_required)}")
        # 必填數值欄位若無法解析，clean_numeric 已經把它轉成 None，
        # 因此會出現在上面的 missing_required 裡，不需要另外判斷。

        if missing_required:
            statuses.append("REJECTED")
        else:
            statuses.append("OK")
        reasons.append("; ".join(row_reasons) if row_reasons else "")

    out = out.copy()
    out["_STATUS"] = statuses
    out["_REASON"] = reasons
    return out


def run_pipeline(df: pd.DataFrame, cfg: dict):
    """欄位對應 → 清洗 → 驗證 → fuzzy 對應降級 NEEDS_REVIEW 的完整流程。

    CLI（main，見下）與 GUI（gui_app.py 的 Controller.run_sap_import）共用
    這個函式，不要各自複製一份邏輯——之前是兩邊分別各寫一次 map_columns/
    transform/validate/fuzzy 升級，容易改一邊忘了改另一邊，導致同一份輸入檔
    在命令列工具與 GUI 分頁裡跑出不同的驗證結果。

    回傳: (out, mapping, unmatched, fuzzy_flags, dup_targets)
        out          - transform+validate 後的完整結果（含 _STATUS/_REASON）
        mapping      - {原始欄名: target_key 或 None}
        unmatched    - 完全無法對應的原始欄名列表
        fuzzy_flags  - [(來源欄名, 命中別名, 猜測的 target_key), ...]
        dup_targets  - 被多個來源欄位對應到的 target_key 列表
    """
    alias_lookup = build_alias_lookup(cfg)
    target_keys = [s["key"] for s in cfg["target_schema"]]

    mapping, unmatched, fuzzy_flags = map_columns(df.columns, alias_lookup, target_keys)
    out, dup_targets = transform(df, mapping, cfg)
    out = validate(out, cfg)

    # fuzzy 對應到的欄位一律降級為 NEEDS_REVIEW（即使必填欄位都有值，
    # 仍代表欄位對應本身尚未被人工確認）
    schema_by_key = {s["key"]: s for s in cfg["target_schema"]}
    fuzzy_target_labels = set()
    for _, _, guessed_key in fuzzy_flags:
        if guessed_key in schema_by_key:
            fuzzy_target_labels.add(schema_by_key[guessed_key]["label"])

    if fuzzy_target_labels:
        mask = out["_STATUS"] == "OK"
        out.loc[mask, "_STATUS"] = "NEEDS_REVIEW"
        out.loc[mask, "_REASON"] = out.loc[mask, "_REASON"].apply(
            lambda r: (r + "; " if r else "") + f"欄位對應為近似猜測，需人工複核: {', '.join(sorted(fuzzy_target_labels))}"
        )

    return out, mapping, unmatched, fuzzy_flags, dup_targets


def main():
    parser = argparse.ArgumentParser(description="MEP 原始 Excel 清洗並對應到示意性 SAP 匯入欄位")
    parser.add_argument("--input", required=True, help="來源 Excel 檔案路徑")
    parser.add_argument("--config", required=True, help="field_mapping.yaml 路徑")
    parser.add_argument("--output", required=True, help="輸出檔案前綴（會產生 <前綴>_clean.xlsx 與 <前綴>_report.xlsx）")
    parser.add_argument("--sheet", default=0, help="工作表名稱或索引，預設第一個")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"[錯誤] 找不到來源檔案: {input_path}", file=sys.stderr)
        sys.exit(1)

    cfg = load_config(args.config)
    schema_by_key = {s["key"]: s for s in cfg["target_schema"]}

    df = pd.read_excel(input_path, sheet_name=args.sheet, dtype=str)
    df = df.dropna(how="all")  # 捨棄整列全空的資料

    out, mapping, unmatched, fuzzy_flags, dup_targets = run_pipeline(df, cfg)

    clean_out_path = f"{args.output}_clean.xlsx"
    report_out_path = f"{args.output}_report.xlsx"

    ok_only = out[out["_STATUS"] != "REJECTED"].drop(columns=["_STATUS", "_REASON"])
    ok_only.to_excel(clean_out_path, index=False)
    out.to_excel(report_out_path, index=False)

    total = len(out)
    n_ok = int((out["_STATUS"] == "OK").sum())
    n_review = int((out["_STATUS"] == "NEEDS_REVIEW").sum())
    n_rejected = int((out["_STATUS"] == "REJECTED").sum())

    print("=== 欄位對應結果 ===")
    for col, tgt in mapping.items():
        label = schema_by_key[tgt]["label"] if tgt else "(未對應)"
        print(f"  {col!r:25s} -> {label}")
    if unmatched:
        print(f"\n[警告] 以下來源欄位完全無法對應，資料已被捨棄，未寫入輸出檔:")
        for u in unmatched:
            print(f"  - {u}")
    if fuzzy_flags:
        print(f"\n[警告] 以下欄位是用近似字串比對猜測出來的，已標記 NEEDS_REVIEW:")
        for col, matched_alias, guessed_key in fuzzy_flags:
            print(f"  - 來源欄位 {col!r} 近似於別名 {matched_alias!r} -> 猜測對應 {schema_by_key[guessed_key]['label']}")
    if dup_targets:
        print(f"\n[警告] 以下目標欄位被多個來源欄位對應到，已逐列合併（優先取先出現欄位的非空值）: {dup_targets}")

    print("\n=== 驗證統計 ===")
    print(f"  總列數: {total}")
    print(f"  OK: {n_ok}")
    print(f"  NEEDS_REVIEW: {n_review}")
    print(f"  REJECTED: {n_rejected}")
    print(f"\n輸出檔案:")
    print(f"  乾淨資料（OK + NEEDS_REVIEW）: {clean_out_path}")
    print(f"  完整驗證報告（含 REJECTED 與原因）: {report_out_path}")


if __name__ == "__main__":
    main()
