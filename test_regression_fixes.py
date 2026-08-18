"""test_regression_fixes.py — 三個回歸案例的單元測試（純邏輯，不需要圖形環境）。

涵蓋範圍：
  1. clean_boq()：只有複價、沒有數量/單價的列（常見「一式」報價項目）
     要被歸為 row_type='item'，不能誤判成章節標題，否則金額會從覆核／
     造價／對帳／設計變更裡靜默消失。
  2. compare_sheet_structure()：base 為 0（某分頁從空變成有內容，或反過來）
     時不能因為除以零算不出百分比就放過，要明確標記「結構落差超過門檻」。
  3. diff_boq()：
     a. 兩版都有的項目缺數量/單價/複價時，amount_delta 要回傳 None
        （金額不明），不能硬湊成 0（看起來像是「變更成 0 元」）。
     b. 但「新增」／「刪除」的那一側本來就不存在，金額是確定的 0，
        不是資料缺漏——這兩種狀況不能用同一套邏輯處理，否則新增/刪除
        項目的差額會被誤判成「無法計算」而整筆消失。

不依賴 demo_run.py 產生的資料，自己合成測試檔案，可獨立執行。
"""
import os
from pathlib import Path

import pandas as pd

from mep_toolkit import clean_boq, compare_sheet_structure, diff_boq

# 跟其他 test_*.py 一致，產出檔案放專案目錄外，不要弄髒專案資料夾。
SCRATCH = (Path(os.environ.get("MEP_DEMO_DIR") or Path.home() / "mep_demo") / "regression_fixes")
SCRATCH.mkdir(parents=True, exist_ok=True)
ok_cnt = fail_cnt = 0


def check(label, cond, detail=""):
    global ok_cnt, fail_cnt
    if cond:
        ok_cnt += 1
        print(f"  PASS  {label}")
    else:
        fail_cnt += 1
        print(f"  FAIL  {label}  {detail}")


print("[1] clean_boq — 只有複價、沒有數量單價的列要判成 item")
junk = [["某某工程標單", None, None, None, None, None, None], [None] * 7]
header = ["項次", "工程項目", "規格", "單位", "數量", "單價", "複價"]
rows = [
    ["壹", "臨時假設工程", None, None, None, None, None],      # 章節列（正常）
    ["1-1", "安全衛生設施", None, "式", None, None, 250000],    # 只有複價 -> 應判為 item
    ["1-2", "一般插座", None, "只", 620, 350, 217000],          # 正常 item（對照組）
]
p1 = SCRATCH / "only_amount.xlsx"
pd.DataFrame(junk + [header] + rows).to_excel(p1, index=False, header=False)
df = clean_boq(p1)

only_amount_row = df[df["item_no"] == "1-1"].iloc[0]
check("只有複價的列判為 item（不是 section）", only_amount_row["row_type"] == "item",
      only_amount_row["row_type"])
check("該列複價正確保留", only_amount_row["amount"] == 250000)
check("對照組正常 item 不受影響", df[df["item_no"] == "1-2"].iloc[0]["row_type"] == "item")
check("章節列本身仍正確判為 section", df[df["name"] == "臨時假設工程"].iloc[0]["row_type"] == "section")


print("[2] compare_sheet_structure — base=0 時要能標記落差")
p_empty = SCRATCH / "struct_empty.xlsx"
p_many = SCRATCH / "struct_many.xlsx"
p_empty2 = SCRATCH / "struct_empty2.xlsx"
pd.DataFrame().to_excel(p_empty, sheet_name="細項", index=False, header=False)
pd.DataFrame([[i, "x"] for i in range(100)]).to_excel(p_many, sheet_name="細項", index=False, header=False)
pd.DataFrame().to_excel(p_empty2, sheet_name="細項", index=False, header=False)

out = compare_sheet_structure(p_empty, p_many)
row = out[out["sheet"] == "細項"].iloc[0]
check("0 -> 100 列被標記為結構落差", row["flag"] == "結構落差超過門檻", row["flag"])
check("row_change_pct 除以零時誠實回傳 None（不硬湊 inf/0）", row["row_change_pct"] is None)

out2 = compare_sheet_structure(p_empty, p_empty2)
row2 = out2[out2["sheet"] == "細項"].iloc[0]
check("0 -> 0（兩邊都空）不誤報為落差", row2["flag"] == "OK", row2["flag"])

out3 = compare_sheet_structure(p_many, p_empty)
row3 = out3[out3["sheet"] == "細項"].iloc[0]
check("反方向 100 -> 0 本來就正確（非零除數，用一般門檻判斷），確認沒被改壞",
      row3["flag"] == "結構落差超過門檻", row3["flag"])


print("[3] diff_boq — 金額缺漏回傳 None，但新增/刪除的那一側是確定的 0")

def make_boq_df(rows_):
    """rows_: [(item_no, name, qty, unit_price, amount), ...]，組成 clean_boq() 輸出格式。"""
    return pd.DataFrame([{
        "item_no": r[0], "name": r[1], "spec": None, "unit": "式",
        "qty": r[2], "unit_price": r[3], "amount": r[4],
        "row_type": "item", "section_path": "測試章節", "formula_error": None, "src_row": i + 1,
    } for i, r in enumerate(rows_)])

old = make_boq_df([
    ("A1", "兩版都有但新版缺資料的項目", 10, 500, 5000),
    ("A2", "只在舊版出現（刪除）", 4, 20000, 80000),
])
new = make_boq_df([
    ("A1", "兩版都有但新版缺資料的項目", None, None, None),   # 新版缺數量/單價/複價
    ("A3", "只在新版出現（新增）", 2, 150000, 300000),
])
dd = diff_boq(old, new)

a1 = dd[dd["item_no"] == "A1"].iloc[0]
check("兩版都有、新版缺資料 -> amount_delta 為 None（金額不明，不是變成 0）",
      pd.isna(a1["amount_delta"]), a1["amount_delta"])
check("金額缺漏有附上說明", "無法計算變更差額" in (a1["note"] or ""), a1["note"])

a2 = dd[dd["item_no"] == "A2"].iloc[0]
check("刪除項目：舊版金額完整保留", a2["amount_old"] == 80000, a2["amount_old"])
check("刪除項目：新版金額是確定的 0（不是 None）", a2["amount_new"] == 0.0, a2["amount_new"])
check("刪除項目：amount_delta 正確算出 -80000（不是 None）",
      a2["amount_delta"] == -80000, a2["amount_delta"])

a3 = dd[dd["item_no"] == "A3"].iloc[0]
check("新增項目：舊版金額是確定的 0（不是 None）", a3["amount_old"] == 0.0, a3["amount_old"])
check("新增項目：amount_delta 正確算出 +300000（不是 None）",
      a3["amount_delta"] == 300000, a3["amount_delta"])

print(f"\n總計 PASS={ok_cnt}  FAIL={fail_cnt}")
raise SystemExit(1 if fail_cnt else 0)
