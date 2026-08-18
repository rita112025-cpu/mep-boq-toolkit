# sap_import_mapper.py — MEP 採購 Excel 清洗與 SAP 匯入欄位對應 PoC

## 用途

把工地/廠商提供、欄位命名不固定的「原始 Excel」，清洗後對應到一組
**示意性的 SAP 匯入目標欄位**（WBS、PO、品名、數量、單價、廠商等），
輸出：

1. `<前綴>_clean.xlsx` — 只保留驗證通過（OK / NEEDS_REVIEW）的資料列
2. `<前綴>_report.xlsx` — 所有資料列 + `_STATUS` / `_REASON`，含被拒絕的列與原因

## ⚠️ 欄位命名依據（必讀）

`config/field_mapping.yaml` 裡的 `target_schema`（`WBS_ELEMENT`、
`PURCHASING_DOC`、`MATERIAL_DESCRIPTION`...）是我根據 MEP 採購/成本控制
常見情境**自行設計**的欄位名稱，**不是**逐欄核對自某個特定 SAP S/4HANA
版本、特定 Migration Object 的官方 XML 範本檔案——因為我沒有那份檔案可以
核對。正式要接 SAP 匯入流程前，必須以貴公司系統實際下載的範本為準，
重新核對欄位名稱、必填規則、資料型別，並修改 `field_mapping.yaml`。

這個 PoC 展示的是「清洗＋對應＋驗證」這段邏輯架構本身，不是聲稱已經對接
某個真實 SAP 系統的匯入格式。

## 使用方式

```bash
pip install pandas openpyxl pyyaml --break-system-packages

python sap_import_mapper.py \
  --input 來源.xlsx \
  --config config/field_mapping.yaml \
  --output 輸出前綴
```

## 驗證邏輯

- **欄位對應**：先比對 `field_mapping.yaml` 裡列出的別名（精確比對）；
  沒對到的話用 `difflib` 做近似字串比對，猜到的一律標記 `NEEDS_REVIEW`，
  不會靜默當成已確認。
- **同一目標欄位被多個來源欄位對應到**時（例如「廠商」和「供貨商」都猜成
  `VENDOR_NAME`），逐列取第一個非空值合併，並回報有哪些欄位發生這種情況，
  供人工判斷是否合理。
- **數值清洗**：處理全形數字（１２０→120）、千分位逗號（1,250→1250）。
- **必填欄位缺漏** → 該列標記 `REJECTED`，不會進入 `_clean.xlsx`。

## 實際測試結果（2026-08-17，本機執行，非模擬）

用 `sample_data/make_sample_data.py` 產生的**純合成假資料**（5 列，故意混入
全形數字、千分位逗號、非標準欄位名稱「供貨商」、必填欄位缺漏、整列全空）
實際執行 `sap_import_mapper.py` 後的終端機輸出：

```
=== 驗證統計 ===
  總列數: 4
  OK: 0
  NEEDS_REVIEW: 3
  REJECTED: 1
```

- 4 列（整列全空的第 5 列被 `dropna` 正確捨棄，未計入）
- 3 列因「供貨商」欄位是近似猜測對應，被降級為 `NEEDS_REVIEW`（欄位對應
  本身猜對了，但邏輯上仍要求人工複核）
- 1 列因 `品名規格` 缺漏，正確判定 `REJECTED` 並排除在 `_clean.xlsx` 外
- 全形數字 `１２０` 正確轉換為 `120`；千分位 `1,250` 正確轉換為 `1250`

**開發過程中發現並修正的問題**：第一版邏輯在同一目標欄位被多個來源欄位
對應到時，用「保留第一欄、丟棄其餘」的方式處理，實際測試後發現這會誤刪
用非標準欄名（如「供貨商」）填寫的合法資料，導致該列被誤判 `REJECTED`。
已改為逐列合併（取第一個非空值）並修正，重新測試通過。

## 已知限制

- `source_aliases` 目前只涵蓋範例中出現的命名方式，不是窮舉清單，遇到真實
  資料時需持續擴充。
- 目前只讀取第一個工作表，不處理合併儲存格造成的跨列標題。
- **尚未用任何真實廠商或專案資料測試**，本檔案的測試結果全部來自
  `sample_data/` 內的合成假資料，用途是驗證程式邏輯能否正確執行，
  不代表已驗證能處理遠雄或任何實際客戶的資料格式。
