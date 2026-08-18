# 機電標單工具（MEP BOQ Toolkit）

機電（MEP）標單清整、預算覆核、系統別造價分析、設計變更比對、SAP 預算對帳、DXF 圖說清點的 Python 工具集，含圖形介面（Tkinter）。

> 這個工具是為了解決我在機電（MEP）工程採購與標單分析工作中，
> 反覆需要手動核對「數量 × 單價 = 複價」、手動分類系統別造價、
> 手動比對新舊版標單差異等重複性作業而開發的。

## 這個專案展示的能力

- 用 pandas 處理格式不統一的真實世界 Excel 資料（欄位命名不一致、
  全形/半形數字混用、章節列與資料列混雜）
- 用 Tkinter 建立輕量、無需額外安裝的桌面 GUI，並將邏輯層與介面層分離，
  讓核心功能可獨立於圖形環境進行自動化測試
- 撰寫回歸測試（test_gui_logic.py、test_gui_smoke.py），
  在無圖形環境（CI / 虛擬顯示）下驗證 GUI 行為
- 處理領域特定的資料清整規則（工程計價的四捨五入慣例、
  SAP 匯出檔常見的尾隨負號格式）

---

## 檔案結構

放在同一個資料夾內，彼此以 `import` 互相依賴，**不可分散存放**：

```
機電標單工具/
├── gui_app.py           圖形介面入口（雙擊或 python gui_app.py 啟動）
├── run_project.py        命令列入口（不開視窗，跑完直接輸出 Excel 報表）
├── mep_toolkit.py         核心邏輯：標單清整／覆核／系統分類／設計變更比對
├── sap_reconcile.py       SAP 匯出檔解析與預算對帳
├── dxf_takeoff.py          DXF 圖塊清點與線段長度統計（需 ezdxf）
├── demo_run.py             用合成測試資料驗證 mep_toolkit 三個模組
├── test_gui_logic.py       Controller 邏輯層自動化測試（不需圖形環境）
├── test_gui_smoke.py       GUI 冒煙測試（需圖形環境，模擬按鈕點擊）
├── requirements.txt        套件相依清單
├── 啟動介面.bat            Windows 雙擊啟動用批次檔
├── 機電標單工具.ico         桌面捷徑圖示
└── 使用手冊.md              給實際操作者看的逐步說明
```

`gui_app.py`、`run_project.py`、`demo_run.py`、`test_gui_logic.py`、`test_gui_smoke.py` 都會 `import mep_toolkit` / `sap_reconcile` / `dxf_takeoff`，缺一個都無法執行。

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

已實測環境：Python 3.12.3、pandas 3.0.2（後續使用者實測為 3.0.5）、openpyxl 3.1.5、ezdxf 1.4.4。

未鎖定套件版本上限，理論上向後相容的次要版本更新應可正常運作，但未逐一驗證。

---

## 三種啟動方式

### 1. 圖形介面（一般使用建議此方式）

```bash
python gui_app.py
```

或雙擊 `啟動介面.bat`。三個分頁：標單／SAP 對帳／圖說清點，按鈕對應各項功能，結果可匯出 Excel/CSV。詳見 `使用手冊.md`。

### 2. 命令列（單一標單、批次執行、排程用）

```bash
python run_project.py --boq 標單.xlsx --area 8500
python run_project.py --boq 新版.xlsx --old 舊版.xlsx --area 8500   # 加做設計變更比對
```

| 參數 | 必填 | 說明 |
|---|---|---|
| `--boq` | ✅ | 標單 Excel 路徑 |
| `--area` | ✅ | 總樓地板面積，**平方公尺** |
| `--sheet` | | 工作表名稱或索引，預設第一張 |
| `--old` | | 舊版標單路徑，給了才做設計變更比對 |
| `--tol` | | 複價容差（元），預設 1.0 |

輸出：`<標單檔名>_檢查報表.xlsx`，含清整後標單／覆核異常／系統別造價／未分類明細／（設計變更，選用）五個分頁。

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
| `diff_boq` | `(old, new, price_tol=0.01) -> DataFrame` | 兩版標單比對，`change_type` 為新增／刪除／數量變更／單價變更／數量及單價變更／無變更 |
| `classify_system` | `(text) -> str` | 依 `SYSTEM_KEYWORDS` 關鍵字判斷系統別，找不到回傳「未分類」 |
| `to_number` | `(v) -> float | None` | 數字正規化：全形轉半形、去千分位、括號負數 |
| `round_half_up` | `(x, digits=0) -> float` | 四捨五入（非 Python 內建的銀行家捨入） |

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
python test_gui_logic.py    # 邏輯層，任何環境可跑，24 項檢查
python demo_run.py          # mep_toolkit 三模組整合測試，用合成資料
python test_gui_smoke.py    # 需圖形環境；Linux 下可用 xvfb-run -a python test_gui_smoke.py
```

三支測試皆使用程式自動產生的合成資料（`demo/` 資料夾），不需要提供真實標單即可驗證環境是否正常。

---

## 已知限制

- 分類引擎是關鍵字比對，非語意理解，遇到陌生用詞一律歸入「未分類」，需人工檢查後補關鍵字
- GUI 為同步執行，處理大型檔案時視窗會暫時無回應（非當機）
- GUI 表格畫面僅顯示前 500 列，完整內容需用匯出功能取得
- 目前僅在合成資料上完整測試過；真實標單常見的合併儲存格、多層章節、跨頁小計等情形尚未逐一驗證，第一次使用真實檔案時可能需要調整 `COLUMN_ALIASES`
