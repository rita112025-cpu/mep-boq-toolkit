# 機電標單工具（MEP BOQ Toolkit）

機電（MEP）標單清整、預算覆核、系統別造價分析、設計變更比對、SAP 預算對帳、資料庫匯入、DXF 圖說清點的 Python 工具集，含圖形介面（Tkinter）。

> 這個工具是為了解決我在機電（MEP）工程採購與標單分析工作中，
> 反覆需要手動核對「數量 × 單價 = 複價」、手動分類系統別造價、
> 手動比對新舊版標單差異等重複性作業而開發的。

## 這個專案展示的能力

- 用 pandas 處理格式不統一的真實世界 Excel 資料（欄位命名不一致、
  全形/半形數字混用、章節列與資料列混雜）
- 用 Tkinter 建立輕量、無需額外安裝的桌面 GUI，並將邏輯層與介面層分離，
  讓核心功能可獨立於圖形環境進行自動化測試
- 撰寫回歸測試（`test_gui_logic.py`、`test_gui_smoke.py`、`test_sap_reconcile.py`、
  `test_sap_import_mapper.py`、`test_regression_fixes.py`，統一由 `run_tests.py` 執行），
  在無圖形環境（CI / 虛擬顯示）下驗證 GUI 行為，並用實測重現的真實案例
  （而非猜測）驅動 bug 修復
- 處理領域特定的資料清整規則（工程計價的四捨五入慣例、
  SAP 匯出檔常見的尾隨負號格式）
- 把已清整的標單資料，直接填入既有的內部表格格式（例如歷史報價資料庫的
  CSV 欄位），作為「原始資料 → 標準化格式」這段清洗邏輯的示範

---

## 檔案結構

放在同一個資料夾內，彼此以 `import` 互相依賴，**不可分散存放**：

```
機電標單工具/
├── gui_app.py               圖形介面入口（雙擊或 python gui_app.py 啟動）
├── run_project.py            命令列入口（不開視窗，跑完直接輸出 Excel 報表）
├── run_tests.py               統一測試入口，依序跑完全部 test_*.py 並彙總結果
├── mep_toolkit.py             核心邏輯：標單清整／覆核／系統分類／造價／
│                               設計變更比對／轉 WBS 格式／轉歷史價格資料庫格式
├── sap_reconcile.py           SAP 匯出檔解析與預算對帳
├── dxf_takeoff.py              DXF 圖塊清點與線段長度統計（需 ezdxf）
├── demo_run.py                 用合成測試資料驗證 mep_toolkit 三個模組
├── test_gui_logic.py           Controller 邏輯層自動化測試（不需圖形環境）
├── test_gui_smoke.py           GUI 冒煙測試（需圖形環境，模擬按鈕點擊）
├── test_sap_reconcile.py       sap_reconcile.py 的清洗邏輯單元測試
├── test_sap_import_mapper.py   sap_import_poc/ 的獨立單元測試（見下方說明）
├── test_regression_fixes.py    三個已修復 bug 的回歸測試
├── sap_import_poc/             原始 Excel 清洗 PoC，GUI 已不再呼叫（見下方說明）
├── requirements.txt            套件相依清單
├── 啟動介面.bat                Windows 雙擊啟動用批次檔
├── app_icon.ico                桌面捷徑圖示（gui_app.py 實際載入的檔案）
└── 使用手冊.md                  給實際操作者看的逐步說明
```

`gui_app.py`、`run_project.py`、`demo_run.py`、`test_gui_logic.py`、`test_gui_smoke.py` 都會 `import mep_toolkit` / `sap_reconcile` / `dxf_takeoff`，缺一個都無法執行。

`sap_import_poc/` 是一個獨立的 PoC：把工地/廠商原始 Excel（欄位不固定、可能有 WBS/PO/廠商等採購欄位）清洗、對應到示意性欄位格式，跟標單清整是不同方向的兩件事。GUI 的「資料庫匯入」分頁已改用 `mep_toolkit.boq_to_price_db()` 直接處理已匯入的標單，不再呼叫這個模組——保留它是因為這段「欄位對應＋驗證＋fuzzy 降級」的邏輯本身仍是可獨立運作、有測試覆蓋的東西，未來若要接手真正的採購資料清洗需求可以直接拿來用。

---

## 安裝

```bash
python -m pip install -r requirements.txt
```

| 套件 | 用途 | 必要性 |
|---|---|---|
| pandas | 表格處理核心 | 必要 |
| openpyxl | 讀寫 .xlsx | 必要 |
| ezdxf | DXF 圖說清點 | 選用（沒裝時圖說分頁自動停用，其餘功能不受影響） |
| pyyaml | `sap_import_poc/` 獨立 PoC 用 | 選用（GUI 主要功能已不依賴，只有要跑 `sap_import_poc/sap_import_mapper.py` 或其測試才需要） |

已實測環境：Python 3.12.3、pandas 3.0.2（後續使用者實測為 3.0.5）、openpyxl 3.1.5、ezdxf 1.4.4。

未鎖定套件版本上限，理論上向後相容的次要版本更新應可正常運作，但未逐一驗證。

---

## 三種啟動方式

### 1. 圖形介面（一般使用建議此方式）

```bash
python gui_app.py
```

或雙擊 `啟動介面.bat`。四個分頁：

- **標單**：匯入標單／覆核複價／系統別造價／設計變更比對
- **SAP 對帳**：匯入預算表＋SAP 匯出檔，跑預算 vs 實際對帳
- **資料庫匯入**：把已匯入的標單直接填入「機電工程材料歷史價格資料庫」既有的
  CSV 欄位格式（序號/更新時間/系統大類/系統子類/廠商簡稱/廠商全名/報價編號/
  品名/規格/未稅單價/含稅單價/單位/品牌備註/來源檔案），不用另外選檔或設定
  欄位對應——標單匯入時已經清整好的資料直接拿來填，廠商/報價編號這類標單
  階段本來就沒有的資訊留空，不編造
- **圖說清點**：DXF 圖塊數量與線段長度統計

按鈕對應各項功能，結果可匯出 Excel/CSV。詳見 `使用手冊.md`。

### 2. 命令列（單一標單、批次執行、排程用）

```bash
python run_project.py --boq 標單.xlsx --area 8500
python run_project.py --boq 新版.xlsx --old 舊版.xlsx --area 8500   # 加做設計變更比對
python run_project.py --boq 標單.xlsx --area 8500 --price-db 歷史報價.csv  # 加做單價比對
```

| 參數 | 必填 | 說明 |
|---|---|---|
| `--boq` | ✅ | 標單 Excel 路徑 |
| `--area` | ✅ | 總樓地板面積，**平方公尺** |
| `--sheet` | | 工作表名稱或索引，不給則自動掃描全部分頁、挑可計價項目最多的那張 |
| `--old` | | 舊版標單路徑，給了才做設計變更比對＋結構比對 |
| `--tol` | | 複價容差（元），預設 1.0 |
| `--price-db` | | 歷史報價資料庫 CSV 路徑（需含「品名」「未稅單價」欄），給了才做單價離群比對 |

輸出：`<標單檔名>_檢查報表.xlsx`，固定含清整後標單／覆核異常／章節合計核對／系統別造價／系統別待確認／分頁掃描，另有公式錯誤（有錯才產生）、總表對明細（有總表分頁才產生）、設計變更＋結構比對（帶 `--old` 才產生）、單價比對（帶 `--price-db` 才產生）。

### 3. 當函式庫直接呼叫（寫自己的腳本）

```python
from mep_toolkit import clean_boq, verify_amount, cost_breakdown, diff_boq

df = clean_boq("標單.xlsx")
chk = verify_amount(df, tol=1.0)
rpt = cost_breakdown(df, floor_area_m2=8500)
```

---

## 模組介面

### `mep_toolkit.py`

| 函式 | 簽名 | 說明 |
|---|---|---|
| `clean_boq` | `(path, sheet_name=0) -> DataFrame` | 讀入標單，自動找表頭、對欄位、正規化數字。回傳欄位：`item_no, name, spec, unit, qty, unit_price, amount, row_type, src_row` |
| `verify_amount` | `(df, tol=1.0) -> DataFrame` | 覆核數量×單價=複價，回傳只含 `row_type=='item'` 的列，附 `calc_amount, diff, flag` |
| `cost_breakdown` | `(df, floor_area_m2) -> dict` | 系統別造價與單坪造價。回傳 `{"by_system", "total_amount", "floor_area_ping", "cost_per_ping", "uncomputable_rows"}` |
| `diff_boq` | `(old, new, price_tol=0.01) -> DataFrame` | 兩版標單比對，`change_type` 為新增／刪除／數量變更／單價變更／數量及單價變更／無變更。`amount_delta` 在兩版都有該筆但缺數量/單價/複價時回傳 `None`（金額不明，不會硬湊成 0）；新增/刪除項目不存在的那一側是確定的 0，不受此影響 |
| `compare_sheet_structure` | `(path_a, path_b, threshold=0.3) -> DataFrame` | 兩份 Excel 的分頁結構（列數/欄數）粗粒度落差掃描，不比對儲存格內容。某分頁從 0 列變成有內容（或反過來）一律標記，不會因為除以零算不出百分比就放過 |
| `boq_to_wbs` | `(df, project_code="WBS") -> DataFrame` | 把清整後的明細列轉成 WBS 格式（`WBS_ELEMENT`／`MATERIAL_DESCRIPTION`／`QUANTITY`／`UNIT_PRICE`…）。WBS 編碼是依系統別＋序號自動產生的**示意編碼**，不是任何公司既有規則，正式使用前需依實際 WBS 規則調整 |
| `boq_to_price_db` | `(df, source_filename="", update_date=None, tax_rate=0.05) -> DataFrame` | 把清整後的明細列填入「機電工程材料歷史價格資料庫」既有 CSV 範本欄位；廠商/報價編號等標單階段沒有的資訊留空，不編造 |
| `classify_system` | `(text) -> str` | 依 `SYSTEM_KEYWORDS` 關鍵字判斷系統別，找不到回傳「未分類」 |
| `to_number` | `(v) -> float | None` | 數字正規化：全形轉半形、去千分位、括號負數 |
| `round_half_up` | `(x, digits=0) -> float` | 四捨五入（非 Python 內建的銀行家捨入，工程計價金額一律用這個，不用內建 `round()`） |

需要客製的地方：

- `COLUMN_ALIASES`（第 81 行）：業主標單欄位名稱對應表，每案格式不同時在此增修
- `SYSTEM_KEYWORDS`（第 211 行）／`SYSTEM_PRIORITY`（第 227 行）：系統別分類關鍵字，新增前務必確認不會與既有關鍵字衝突（過短的關鍵字容易誤判，例如「配線」會同時命中「電力配線」與「網路配線」）

### `sap_reconcile.py`

| 函式 | 簽名 | 說明 |
|---|---|---|
| `sap_number` | `(v, decimal_comma=False) -> float | None` | 解析 SAP 匯出格式，含尾隨負號（`18,000-` → `-18000`） |
| `load_sap_export` | `(path, col_map, amount_cols=("actual",), decimal_comma=False, header_row=0) -> DataFrame` | 讀入 SAP 匯出檔並改標準欄名 |
| `reconcile` | `(budget, actual, key="wbs") -> DataFrame` | 預算 vs 實際對帳，`status` 為超支／在預算內／尚未發生／無預算卻已發生（需查證） |

SAP 官方 Python 綁定 PyRFC 已於 2026 年 5 月由 SAP 停止維護（GitHub repo 已封存），本工具走「處理 SAP 匯出檔」路線，不依賴 PyRFC 或 RFC 連線。

### `dxf_takeoff.py`

| 函式 | 簽名 | 說明 |
|---|---|---|
| `count_blocks` | `(path, layer_filter=None) -> DataFrame` | 統計圖塊（INSERT）數量，含 MINSERT 陣列插入的列數×行數 |
| `sum_line_length` | `(path, layer_filter=None) -> DataFrame` | 統計 LINE/LWPOLYLINE 長度，單位為**圖檔繪圖單位**，需自行確認是 mm 或 m |

限制：只能讀 `.dxf`，DWG 需先用 ODA File Converter 轉檔（本工具未包含轉檔功能）。

---

## 測試

```bash
python run_tests.py   # 統一入口：依序跑完下面全部測試檔並彙總結果
```

或個別執行：

| 測試檔 | 需要圖形環境 | 內容 |
|---|---|---|
| `test_gui_logic.py` | 否 | Controller 邏輯層，39 項檢查 |
| `test_gui_smoke.py` | 是（Linux 下可用 `xvfb-run -a python test_gui_smoke.py`） | 模擬按鈕點擊，29 項檢查 |
| `test_sap_reconcile.py` | 否 | SAP 匯出檔清洗邏輯，35 項檢查 |
| `test_sap_import_mapper.py` | 否 | `sap_import_poc/` 獨立單元測試，37 項檢查 |
| `test_regression_fixes.py` | 否 | 三個已修復 bug 的回歸測試，15 項檢查 |

全部測試皆使用程式自動產生或內嵌合成的測試資料（預設放 `~/mep_demo`，可用環境變數 `MEP_DEMO_DIR` 覆寫），不需要提供真實標單即可驗證環境是否正常。

---

## 已知限制

- 分類引擎是關鍵字比對，非語意理解，遇到陌生用詞一律歸入「未分類」，需人工檢查後補關鍵字
- GUI 為同步執行，處理大型檔案時視窗會暫時無回應（非當機）
- GUI 表格畫面僅顯示前 500 列，完整內容需用匯出功能取得
- 自動化測試皆用合成資料；另外用過一份真實大型標單（2700+ 筆品項、去識別化後才使用）手動實測，過程中抓到並修復了 3 個邊界案例 bug（`clean_boq` 誤判只有複價的列、`compare_sheet_structure` 除以零時放過真正的結構落差、`diff_boq` 金額不明時硬湊成 0），已補進 `test_regression_fixes.py`；但合併儲存格、多層章節、跨頁小計這類情形仍未逐一驗證，第一次使用真實檔案時可能需要調整 `COLUMN_ALIASES`
- `diff_boq` 在真實大型標單上實測過：規格續行常用「-」當項次佔位符、同一章節下大量重複，這類列會被誠實標記「無法比對（項次重複）」交給人工看，不會用猜的配對——真的跑起來這類列可能佔比不低，屬於資料本身的限制，不是程式錯誤
