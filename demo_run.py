"""demo_run.py — 產生合成標單，實際執行 mep_toolkit 四個模組。"""
import os
from pathlib import Path
import pandas as pd
from mep_toolkit import clean_boq, verify_amount, cost_breakdown, diff_boq

# 產出目錄：預設放使用者家目錄下，可用環境變數 MEP_DEMO_DIR 覆寫。
# （原本寫死 /home/claude/demo，在 Windows 上無法建立）
OUT = Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo")
OUT.mkdir(parents=True, exist_ok=True)


def make_xlsx(path, rows):
    junk = [
        ["○○大樓新建工程 機電工程標單", None, None, None, None, None, None],
        ["工程編號：DEMO-001", None, None, None, None, None, None],
        [None, None, None, None, None, None, None],
    ]
    header = ["項次", "工程項目", "規格", "單位", "數量", "單價", "複價"]
    df = pd.DataFrame(junk + [header] + rows)
    df.to_excel(path, index=False, header=False)


rows_v1 = [
    ["壹", "電氣設備工程", None, None, None, None, None],          # 章節列
    ["1-1", "低壓配電盤", "600V 3P 400A", "面", 4, 185000, 740000],
    ["1-2", "電力電纜", "PVC 3C-38mm2", "M", 1250, "1,280", "1,600,000"],
    ["1-3", "LED 燈具", "T-BAR 2尺2燈", "組", 380, 1450, 551000],
    ["貳", "給排水衛生工程", None, None, None, None, None],
    ["2-1", "沉水式抽水泵浦", "5HP 3φ220V", "台", 2, 96000, 192000],
    ["2-2", "給水管", "PVC-U 100A", "M", 460, 520, "239,300"],       # 蓄意錯誤: 應為 239,200
    ["參", "消防工程", None, None, None, None, None],
    ["3-1", "自動撒水頭", "向下型 68℃", "只", 620, 385, 238700],
    ["3-2", "消防受信總機", "P型1級 30回路", "台", 1, "２１０，０００", None],  # 全形 + 缺複價
    ["肆", "空調工程", None, None, None, None, None],
    ["4-1", "箱型冷氣機", "10RT 氣冷式", "台", 6, 168000, 1008000],
    ["4-2", "鍍鋅鐵板風管", "厚 0.6mm", "KG", 3200, 145, 464000],
    ["伍", "弱電工程", None, None, None, None, None],
    ["5-1", "網路配線", "CAT.6 UTP", "M", 2800, 38, 106400],
    [None, "臨時假設工程", None, "式", 1, 250000, 250000],           # 無項次
]

# v2: 變更設計 — 1-3 數量減少、2-1 單價調漲、刪除 5-1、新增 3-3
rows_v2 = [
    ["壹", "電氣設備工程", None, None, None, None, None],
    ["1-1", "低壓配電盤", "600V 3P 400A", "面", 4, 185000, 740000],
    ["1-2", "電力電纜", "PVC 3C-38mm2", "M", 1250, 1280, 1600000],
    ["1-3", "LED 燈具", "T-BAR 2尺2燈", "組", 310, 1450, 449500],
    ["貳", "給排水衛生工程", None, None, None, None, None],
    ["2-1", "沉水式抽水泵浦", "5HP 3φ220V", "台", 2, 108000, 216000],
    ["2-2", "給水管", "PVC-U 100A", "M", 460, 520, 239200],
    ["參", "消防工程", None, None, None, None, None],
    ["3-1", "自動撒水頭", "向下型 68℃", "只", 620, 385, 238700],
    ["3-2", "消防受信總機", "P型1級 30回路", "台", 1, 210000, 210000],
    ["3-3", "泡沫滅火設備", "局部放出方式", "式", 1, 430000, 430000],
    ["肆", "空調工程", None, None, None, None, None],
    ["4-1", "箱型冷氣機", "10RT 氣冷式", "台", 6, 168000, 1008000],
    ["4-2", "鍍鋅鐵板風管", "厚 0.6mm", "KG", 3200, 145, 464000],
    [None, "臨時假設工程", None, "式", 1, 250000, 250000],
]

f1, f2 = OUT / "boq_v1.xlsx", OUT / "boq_v2.xlsx"
make_xlsx(f1, rows_v1)
make_xlsx(f2, rows_v2)

pd.set_option("display.width", 200, "display.max_columns", 30)

print("=" * 72)
print("[1] clean_boq — 標單清整")
d1 = clean_boq(f1)
print(d1[d1.row_type == "item"][["item_no", "name", "unit", "qty", "unit_price", "amount", "src_row"]].to_string(index=False))
print("\nrow_type 統計:", d1.row_type.value_counts().to_dict())

print("\n" + "=" * 72)
print("[2] verify_amount — 預算覆核（只列出非 OK）")
v = verify_amount(d1)
print(v[v.flag != "OK"][["src_row", "item_no", "name", "qty", "unit_price", "amount", "calc_amount", "diff", "flag"]].to_string(index=False))
print("\nflag 統計:", v.flag.value_counts().to_dict())

print("\n" + "=" * 72)
print("[3] cost_breakdown — 系統別 / 單坪造價（樓地板 8,500 m²）")
r = cost_breakdown(d1, floor_area_m2=8500)
print(r["by_system"].to_string(index=False))
print(f"\n總金額 = {r['total_amount']:,.0f} 元")
print(f"樓地板 = {r['floor_area_ping']:,.2f} 坪")
print(f"機電單坪造價 = {r['cost_per_ping']:,.0f} 元/坪")
print("無法計算金額之列:\n", r["uncomputable_rows"].to_string(index=False))

print("\n" + "=" * 72)
print("[4] diff_boq — 設計變更檢核")
d2 = clean_boq(f2)
dd = diff_boq(d1, d2)
print(dd[dd.change_type != "無變更"][["change_type", "item_no", "name", "qty_old", "qty_new", "price_old", "price_new", "amount_delta"]].to_string(index=False))
print(f"\n變更總差額 = {dd.amount_delta.sum():,.0f} 元")
print("變更類型統計:", dd.change_type.value_counts().to_dict())
