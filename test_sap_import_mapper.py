"""test_sap_import_mapper.py — 測試 sap_import_poc/sap_import_mapper.py 的
「SAP 匯入清洗」邏輯（純邏輯，不需要圖形環境）。

gui_app.py 的「SAP 匯入清洗」分頁已改為「資料庫匯入」（Controller.run_db_import，
見 mep_toolkit.boq_to_price_db()），不再呼叫這裡的 run_pipeline()；這個模組與
測試仍保留，作為「原始 Excel 清洗、對應到示意性 SAP 匯入目標欄位」這段邏輯的
獨立單元測試，可用 sap_import_poc/sap_import_mapper.py 的命令列版本單獨執行。
跟 sap_reconcile.py（SAP 匯出 vs 預算對帳，見 test_sap_reconcile.py）是不同方向
的兩件事。

涵蓋範圍：
  - clean_numeric() / clean_text()：全形數字、千分位、空白清洗
  - map_columns()：精確別名比對、fuzzy 近似比對、完全無法對應
  - transform()：同一目標欄位被多來源欄位對應到時的逐列合併（combine_first）
  - validate()：必填欄位缺漏 -> REJECTED
  - run_pipeline()：完整流程，用跟 make_sample_data.py 相同的合成假資料重現
    README 記錄的「總列數 4 / OK 0 / NEEDS_REVIEW 3 / REJECTED 1」結果

不依賴既有的 sample_input.xlsx（該檔案是這次跑出來的產出物存證，重跑
sap_import_mapper.py 會覆寫它），自己在記憶體中合成資料，可獨立執行。
"""
import sys
from pathlib import Path

import pandas as pd

POC_DIR = Path(__file__).resolve().parent / "sap_import_poc"
if str(POC_DIR) not in sys.path:
    sys.path.insert(0, str(POC_DIR))

import sap_import_mapper as sim  # noqa: E402  （見上方 sys.path 註解，import 順序如此）

ok_cnt = fail_cnt = 0


def check(label, cond, detail=""):
    global ok_cnt, fail_cnt
    if cond:
        ok_cnt += 1
        print(f"  PASS  {label}")
    else:
        fail_cnt += 1
        print(f"  FAIL  {label}  {detail}")


CFG_PATH = POC_DIR / "field_mapping.yaml"

print("[A] load_config — 讀取實際使用中的 field_mapping.yaml")
cfg = sim.load_config(str(CFG_PATH))
check("含 target_schema", "target_schema" in cfg)
check("含 source_aliases", "source_aliases" in cfg)
required_keys = {s["key"] for s in cfg["target_schema"] if s["required"]}
check("必填欄位含 wbs_element/material_description/quantity/unit_of_measure/unit_price/vendor_name",
      required_keys == {"wbs_element", "material_description", "quantity",
                         "unit_of_measure", "unit_price", "vendor_name"},
      required_keys)

print("[B] load_config — 設定檔缺區塊要丟 ValueError")
bad_cfg_path = Path(__file__).parent / "_bad_field_mapping_for_test.yaml"
bad_cfg_path.write_text("target_schema: []\n", encoding="utf-8")
try:
    sim.load_config(str(bad_cfg_path))
    check("缺 source_aliases 應丟例外", False)
except ValueError:
    check("缺 source_aliases 丟出 ValueError", True)
finally:
    bad_cfg_path.unlink(missing_ok=True)

print("[C] clean_numeric — 全形數字／千分位／空白")
check("全形數字 １２０ -> 120.0", sim.clean_numeric("１２０") == 120.0)
check("千分位逗號 1,250 -> 1250.0", sim.clean_numeric("1,250") == 1250.0)
check("前後空白 ' 45 ' -> 45.0", sim.clean_numeric(" 45 ") == 45.0)
check("空字串 -> None", sim.clean_numeric("") is None)
check("無法解析的文字 -> None", sim.clean_numeric("abc") is None)
check("NaN -> None", sim.clean_numeric(float("nan")) is None)

print("[D] clean_text — 去除空白／空值")
check("前後空白被去除", sim.clean_text("  測試廠商A  ") == "測試廠商A")
check("空字串 -> None", sim.clean_text("") is None)
check("NaN -> None", sim.clean_text(float("nan")) is None)

print("[E] map_columns — 精確比對／fuzzy 比對／完全無法對應")
alias_lookup = sim.build_alias_lookup(cfg)
target_keys = [s["key"] for s in cfg["target_schema"]]
mapping, unmatched, fuzzy_flags = sim.map_columns(
    ["WBS編碼", "供貨商", "備註不相干欄位XYZ"], alias_lookup, target_keys
)
check("精確別名比對成功", mapping["WBS編碼"] == "wbs_element", mapping)
check("「供貨商」用 fuzzy 猜成 vendor_name", mapping["供貨商"] == "vendor_name", mapping)
check("「供貨商」被標記進 fuzzy_flags", any(c == "供貨商" for c, *_ in fuzzy_flags), fuzzy_flags)
check("完全無關的欄名對應不到、進 unmatched",
      mapping["備註不相干欄位XYZ"] is None and "備註不相干欄位XYZ" in unmatched, unmatched)

print("[F] transform — 同一目標欄位被多來源欄位對應到時逐列合併")
df_dup = pd.DataFrame({
    "廠商": ["測試廠商A", None, None],
    "供貨商": [None, "測試廠商C", None],
})
mapping_dup = {"廠商": "vendor_name", "供貨商": "vendor_name"}
out_dup, dup_targets = sim.transform(df_dup, mapping_dup, cfg)
check("dup_targets 抓到 vendor_name", "vendor_name" in dup_targets, dup_targets)
check("逐列合併：第一列取「廠商」的值", out_dup["VENDOR_NAME"].iloc[0] == "測試廠商A")
check("逐列合併：第二列取「供貨商」的值", out_dup["VENDOR_NAME"].iloc[1] == "測試廠商C")
check("兩欄都空的第三列合併後仍是缺值", pd.isna(out_dup["VENDOR_NAME"].iloc[2]))
check("CURRENCY 沒對應到來源欄位時預設 TWD", (out_dup["CURRENCY"] == "TWD").all(), out_dup["CURRENCY"].tolist())

print("[G] validate — 必填欄位缺漏 -> REJECTED")
out_val = pd.DataFrame({
    "WBS_ELEMENT": ["WBS-1", "WBS-2"],
    "MATERIAL_DESCRIPTION": ["PVC管", None],
    "QUANTITY": [120.0, 10.0],
    "BASE_UNIT_OF_MEASURE": ["M", "式"],
    "UNIT_PRICE": [1250.0, 9999.0],
    "VENDOR_NAME": ["測試廠商A", "測試廠商B"],
})
validated = sim.validate(out_val, cfg)
check("必填欄位齊全 -> OK", validated["_STATUS"].iloc[0] == "OK", validated["_STATUS"].tolist())
check("缺 MATERIAL_DESCRIPTION -> REJECTED", validated["_STATUS"].iloc[1] == "REJECTED")
check("REJECTED 原因提及缺漏欄位", "MATERIAL_DESCRIPTION" in validated["_REASON"].iloc[1],
      validated["_REASON"].iloc[1])

print("[H] run_pipeline — 端到端重現 README 記錄的合成測試資料結果")
rows = [
    {  # 全形數字 + 千分位逗號，欄位皆齊全
        "WBS編碼": "WBS-A-001", "PO單號": "PO20260801", "PO項次": "10",
        "品名規格": "PVC管 4吋", "數量": "１２０", "單位": "M", "單價": "1,250",
        "廠商": "測試廠商A",
    },
    {  # 正常一列
        "WBS編碼": "WBS-A-002", "PO單號": "PO20260801", "PO項次": "20",
        "品名規格": "電纜 2.0mm²", "數量": "500", "單位": "M", "單價": "38",
        "廠商": "測試廠商A",
    },
    {  # 品名規格缺漏 -> 必填欄位缺漏 -> REJECTED
        "WBS編碼": "WBS-A-003", "PO單號": "PO20260802", "PO項次": "10",
        "品名規格": None, "數量": "10", "單位": "式", "單價": "9999",
        "廠商": "測試廠商B",
    },
    {  # 廠商欄用別名清單沒列到的「供貨商」-> fuzzy 比對
        "WBS編碼": "WBS-A-004", "PO單號": "PO20260803", "PO項次": "10",
        "品名規格": "端子台 10P", "數量": "30", "單位": "只", "單價": "45",
        "供貨商": "測試廠商C",
    },
    {  # 整列全空，測 dropna
        "WBS編碼": None, "PO單號": None, "PO項次": None, "品名規格": None,
        "數量": None, "單位": None, "單價": None, "廠商": None,
    },
]
df = pd.DataFrame(rows).dropna(how="all")
check("dropna 後剩 4 列", len(df) == 4, len(df))

out, mapping, unmatched, fuzzy_flags, dup_targets = sim.run_pipeline(df, cfg)
n_ok = int((out["_STATUS"] == "OK").sum())
n_review = int((out["_STATUS"] == "NEEDS_REVIEW").sum())
n_rejected = int((out["_STATUS"] == "REJECTED").sum())

check("總列數 4", len(out) == 4, len(out))
check("OK = 0（fuzzy 對應到的欄位讓全部 OK 列降級為 NEEDS_REVIEW）", n_ok == 0, n_ok)
check("NEEDS_REVIEW = 3", n_review == 3, n_review)
check("REJECTED = 1", n_rejected == 1, n_rejected)
check("REJECTED 的是 WBS-A-003（品名規格缺漏）",
      out.loc[out["_STATUS"] == "REJECTED", "WBS_ELEMENT"].iloc[0] == "WBS-A-003")
check("全形數字正確轉換 １２０ -> 120.0",
      float(out.loc[out["WBS_ELEMENT"] == "WBS-A-001", "QUANTITY"].iloc[0]) == 120.0)
check("千分位逗號正確轉換 1,250 -> 1250.0",
      float(out.loc[out["WBS_ELEMENT"] == "WBS-A-001", "UNIT_PRICE"].iloc[0]) == 1250.0)
check("「供貨商」欄位仍正確合併進 VENDOR_NAME",
      out.loc[out["WBS_ELEMENT"] == "WBS-A-004", "VENDOR_NAME"].iloc[0] == "測試廠商C")
check("dup_targets 抓到 vendor_name（廠商／供貨商 兩欄併用）", "vendor_name" in dup_targets, dup_targets)
check("unmatched 為空（所有來源欄位都對應得到）", unmatched == [], unmatched)

clean_only = out[out["_STATUS"] != "REJECTED"]
check("乾淨資料（OK+NEEDS_REVIEW）剩 3 列", len(clean_only) == 3, len(clean_only))

print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
