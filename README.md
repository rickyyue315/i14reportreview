# I14 報表轉換與分析系統

自動化 I14 庫存報表轉換與多維度數據分析工具，支援 **Overstock Review**（庫存過賸審查）、**OOS Review**（缺貨審查）、**Carry SKU Review**（在售品項盤點）、**SKU 精簡 Review**（ND SKU 退倉建議）、**店舖精簡SKU模式**（店舖×SKU 精簡回覆表，含每店件數／金額 Top N% 與四象限對比；另設指定店舖變體）、**Safety Stock Review**（安全庫存審查）、**Safety Stock x NetStock Review**（調貨事件 Review Safety 設定）、**Safety Stock 月度變化分析**（每月 Safety 變化對生意影響）與 **Forecast Review**（SKU 級建議訂貨量）、**RAW 明細轉化**（純粹轉化 RAW 明細，分「含 Value」與「不含 Value」兩個變體）等多種模式。

## 功能概述

| 功能 | 說明 |
|------|------|
| 檔案上傳與驗證 | 上傳 By SKUxShop Excel (.xlsx)，自動檢核必要欄位 |
| 資料清理 | 全部模式共用：剔除表格尾部的 `Total` 合計列與 `Applied filters` 註腳（以 Column A 判定，不依賴第一欄標題）、`117 - Marketing` 列與 Buyer 空白列；首屏「有效資料行數」顯示剔除後行數及剔除數量，Total 列不參與任何統計與分配 |
| 模式選擇 | Overstock Review / OOS Review / Carry SKU Review / SKU 精簡 Review / 店舖精簡SKU模式 / 店舖精簡SKU模式（指定店舖） / NDRF 月份對比 / Safety Stock Review / Stock Impact Analysis / Stock Impact Analysis（簡化）/ Past 90 Days 0 Sales / P90D 0 Sales Review(Shop回覆) / P90D 0 Sales Review(個別店舖) / P90D 0 Sales Review（轉貨模式） / ND SKU with Stock Review（轉貨模式） / ND 清貨轉貨（同 OM）（轉貨模式） / 強制清貨（全 SKU）（轉貨模式） / Stock Checking / Safety Stock x NetStock Review / Safety Stock 月度變化分析 / Forecast Review / RAW 明細轉化 / RAW 明細轉化 (不含 Value) |
| Overstock 分析 | 篩選 P90D 零銷售及超過月均兩倍之庫存過賸品項 |
| OOS 分析 | 篩選缺貨（0 Stock）、潛在缺貨（Turnday < 7）及 Safety Qty 不足 |
| SKU 精簡分析 | 針對 RP Type = ND 的 SKU 建議退倉（Warehouse 可退倉、Vendor 另有安排），依 Supply Source × Shop Stock Status 雙層分類 |
| 店舖精簡 Top 80% | 原模式每間店各自判定「是否該店的Top N%」：按所選分組（**MCH2 中類（預設）／MC 小類／Adj. SST 陳列分類**）在每個分類內以 Sold Qty (P90D) 累計，每店每個分類各自一條線（同一銷量整組納入或排除、分類之間不互相擠佔），不設同 Nature 判定；可自選 **Top 80%（預設）／Top 70%**，同時輸出**件數**（Sold Qty (P90D)）與**金額**（Net Sales MTD＋M-1＋M-2，欄名如 `Net Sales (P73D)`）兩組判定，再加一欄「該店 件數 vs 該店 金額 Top N%」四象限對比（兩者皆是／僅店舖件數／僅店舖金額／兩者皆非）；指定店舖（如 HA21）變體只輸出該店 SKU，同樣可選 Top 比例，判定改為「是否該店 Top N%（件數）」＋「是否同 Shop Nature Top N%（件數）」及兩欄同名加「（金額）」（同 Nature 全部店舖按 MC 分類加總，缺 MC 時退回 Adj. SST），再加兩欄「店舖 vs 同 Nature」四象限對比（兩者皆是／僅店舖／僅同Nature／兩者皆非）；每組「兩項皆非」即精簡候選（SKU 空白的列不計入 Top N% 分組、判定一律非 Top，並列警告） |
| Stock Checking 分析 | D001 倉庫少貨且 Tourist 店舖 Turnday < 門檻 → 標示調貨需求（只排除 RP Type＝ND 店舖；ND 店已停補貨不作需求方仍可作來源，RP Type 空白或其他值按可補貨處理並列警告），從 Mix / Non Tourist 店舖分配可轉出貨量（Non Tourist 優先；0 銷售有庫存須符合 90 日真坐貨才全數可轉出）；Summary 另以佔比差額標示「存貨偏重」的 Nature（存貨集中但銷量不高，偏重數值以醒目橘底加強顯示，偏低數值以淺藍底標示）；RAW 按可讀性重排欄序，不顯示 Item_Shop 與 Value 金額欄；另附「店舖問題 SKU」（每間店舖需行動列：需要調入／可轉出供應，問題＋建議方法；建議方法只計涉及來源店舖數量，不重複列出店號）；可選擇**分類維度**（七選一，與 Safety Stock x NetStock Review 同一組選項；只改 Summary 分組，調貨計算不變）；RAW／店舖問題 SKU 恆附「銷量帶」與「銷量存貨分類」顯示欄 |
| Safety Stock x NetStock | 沿用 Stock Checking 調貨引擎，以 **Safety 基準周轉天數（按 Nature，預設 Tourist 10 / Mix 9 / Non Tourist 7，可調 7–10）** Review 調貨事件是否因 Safety Stock 設定不足／過高，輸出店舖×SKU Review 主表與建議調整量（下調建議補底 3 件——SAP MOQ 下 Safety 1–2 件難補貨；現有 1–2 件不強制上調、零銷售歸零不受保底）；Safety 基準與調貨的 14 日線互相獨立；調貨分不限OM與同OM兩套對照（OM 限制不影響 Safety 建議）；可選擇**分類維度**（預設 Shop Nature，可改 RP Type、Shop Nature＋RP Type、OM、Shop Nature＋OM、銷量（高銷／中銷／低銷／零銷四帶）或銷量＋Shop Nature（Nature×銷量帶 12 組）；OM／銷量／銷量＋Shop Nature 維度計算與預設相同、僅分組顯示不同；ND 列一律不作調貨需求方、仍可作供應）；可勾選「允許雙向調貨」讓任何 Nature 缺貨皆可調入、遊客區店舖亦可轉出；可勾選「ND 優先轉出」（同一 Shop Nature 池內 ND 店先於 RF 店轉出，池間順序與轉出資格不變，不影響 Safety Review 與建議調整量）；可勾選「啟用銷量再平衡」（高銷缺貨的 RF 店舖列即使所屬 Nature 池不缺貨亦可調入、積壓列提供來源，跟隨單向／雙向框架，守衛不放寬，預設關閉）；可勾選「建議退D001」（退貨基準為 Safety Stock (現時)：中銷／低銷／零銷列退回超出 Safety 的庫存；高銷列原則上不退，僅當庫存 ≥ 3×Safety（高於 Safety 200%）時退至 2×Safety；調貨優先、需要調貨列不退；只有 Supply Source＝Warehouse 的列納入（Vendor 直送不經 D001），RP Type＝ND 列不保留舊 Safety、庫存全數可退；接收目標 D001 Warehouse 可無限接收，故不跑分配；不影響調貨分配與 Safety 計算；開啟時 Excel 另加「退D001 建議」工作表，預設關閉）；RAW／主表恆附「銷量帶」與「銷量存貨分類」顯示欄（同 SKU 內排名分帶＋店舖周轉日數門檻判定）；「Review 摘要」另提供 **Safety 調整方向分類**（增加／減少／不變）、**SKU 級 Safety 調整明細**與**銷量 × 存貨分類交叉表**（統計範圍為全部列）；另附**全列預防性 Safety 設定建議**（統計範圍為全部店舖×SKU 列，不依賴調貨事件，建議一次過設定，減少日後調貨次數；Excel 另加「Safety 設定建議 (全列)」工作表） |
| 自定義參數 | Shop Nature 過濾、安全庫存倍率、Safety Qty 計算模式、調貨門檻、Safety 基準周轉天數（按 Nature）、分類維度（Shop Nature／RP Type／Shop Nature＋RP Type／OM／Shop Nature＋OM／銷量／銷量＋Shop Nature）、允許雙向調貨、ND 優先轉出、建議退D001、缺貨深度優先、池健康度排除 ND 死庫存、有貨可調改用實際可轉出量 |
| 視覺化儀表板 | 即時顯示統計指標與交叉分析表 |
| Excel 匯出 | 一鍵下載含 RAW、Shop Stock Status、By Shop、分析摘要之美化報表 |
| Forecast 分析 | 以 SKU 級計算建議訂貨量（v2 加權混合：缺貨還原＋開賣折算後，標準情境＝月均基準／M-1／MTD 調整月化按可調權重混合、樂觀情境＝趨勢外推設增速上限；爆升 SKU 用樂觀情境、其餘用標準情境；目標覆蓋量平穩類按目標天數、爆升類按爆升目標覆蓋月數（預設 2 個月）；Warehouse（D001）貨由 D001 向 Vendor 下單補貨（D001 PO）、Vendor 貨由店舖向供應商下單（Shop PO）；建議訂量＝min(缺口, 上限空間)防 Overstock；全 ND 的 SKU 不建議訂貨），另附店舖覆蓋檢視（有訂量 SKU 的每店可用日數與風險旗；只計 RF 店舖，ND 店不納入） |

## 系統架構

```
├── app.py              # 導航入口（頁面設定、共用 CSS、多頁導航）
├── views/
│   ├── analyzer_page.py    # 分析工具主頁（上傳、模式、執行、儀表板）
│   └── usage_page.py       # 使用說明頁（各模式說明與核心計算規則）
├── transformer.py      # 資料轉換、計算與 Excel 產生邏輯
├── version.py          # 版本號
├── requirements.txt    # Python 依賴
├── Dockerfile          # Docker 容器映像
└── .streamlit/
    └── config.toml     # Streamlit 設定
```

## 快速開始

### 本機執行

```bash
pip install -r requirements.txt
streamlit run app.py
```

### Docker

```bash
docker build -t i14-report-review .
docker run -p 8080:8080 i14-report-review
```

### 部署至雲端平台

專案已預設 `Dockerfile`，任何支援 Docker 的平台（或 Streamlit Cloud 直連 GitHub 倉庫）皆可直接部署。

**容器部署機制**：倉庫根目錄有 `Dockerfile` 時，平台會自動以 Docker 建構；`requirements.txt` 已固定版本（`==`），確保每次建構可重現、提升快取命中率。

**運作效能優化（已內建）**：

| 項目 | 設定 | 說明 |
|------|------|------|
| PORT 綁定 | `--server.port=${PORT:-8080}` | 自動配合平台注入的 PORT，未注入時用 8080，監聽 0.0.0.0 |
| 健康檢查 | `/_stcore/health` | Docker HEALTHCHECK 以 Python 內建模組檢查（無需 curl，映像更小） |
| 檔案監視 | `--server.fileWatcherType=none` | 生產環境關閉程式碼監視，節省記憶體與 CPU |
| WebSocket 壓縮 | `--server.enableWebsocketCompression=false` | 大數據表傳輸時降低 CPU 負擔 |
| 遙測 | `--browser.gatherUsageStats=false` | 停用對外統計請求，加快載入 |
| 日誌 | `PYTHONUNBUFFERED=1` | 即時輸出到容器日誌 |

**容量建議（實測）**：應用會把整份 DataFrame 與產生的 Excel 留在**每個使用者的 session** 記憶體中（Streamlit 不會跨 session 共用），上傳檔的原始位元組亦由 Streamlit 保留：

| 檔案規模 | 每個 session 常駐 | 執行峰值 | 建議伺服器 RAM |
|------|------|------|------|
| 8.4 萬行（約 22MB，實測） | 約 0.4GB | 約 0.8GB | 2GB |
| 80 萬行（約 200–220MB，實測 83.7 萬行） | 約 1.6–1.8GB | 約 2.3–2.6GB | 8GB（2–3 人同時使用） |

- 同一時間 **N 人**各自處理大檔，記憶體約需 **N × 峰值**：80 萬行 2 人同時執行約 5GB，記憶體不足會令容器被 OOM 重啟。
- 每次點按任何控制項都會重跑整頁；已解析的 DataFrame 存在 session 內不會重讀（`count_valid_source_rows` 已按檔案快取），但大檔互動仍比小檔慢。
- 表格預覽一律只送 `head(200)` 給前端；整份 80 萬行直接 `st.dataframe` 會額外產生約 480MB Arrow 資料，故不做全表預覽。
- 上傳上限 300MB、`server.maxMessageSize` 亦放寬至 300MB（下載大檔 Excel 用）。
- 用完請按側欄頂端（品牌卡下方）「🧹 釋放記憶體」，清除 session 與 `st.cache_data` 快取並把頁面還給 OS；該卡片同時顯示目前行程的 Memory Usage（Linux／容器），方便監察。若服務無故重啟，通常是 OOM（記憶體不足）。

## 必要欄位

共用必要欄位（依模式檢核，hybrid 模式不要求未參與計算的 `Shop Stock Status`）：

| 欄位 | 說明 | 模式 |
|------|------|------|
| Buyer | 採購人員 | 全部 |
| Brand | 品牌名稱 | 全部 |
| SKU | 品號編碼 | 全部 |
| Shop Stock Status | 庫存狀態明細 | 除 Safety Stock x NetStock Review 外全部 |

OOS Review 建議額外包含：

| 欄位 | 說明 |
|------|------|
| Sold Qty (CM - MTD) | 月度銷售數量 |
| Adj. Safety Stock | 現有安全庫存量（報表內顯示為 Safety Stock (現時)，並非系統建議值；輸入欄名兩名皆接受，語意相同） |
| Shop Nature | 店舖性質（Tourist / Mix / Non Tourist） |

Safety Stock x NetStock Review 另建議包含 `RP Type`（RF＝可補貨／ND＝不可補貨）——ND 列不作調貨需求方、RP Type／混合分類維度與「ND 優先轉出」均依賴此欄；缺失時全部列按 RF 處理並退回 Shop Nature 維度（列 warning，不停止），「ND 優先轉出」同時自動失效。

Forecast Review 額外必要欄位（缺少時停止並提示）：`Site Code／Sold Qty (M-2)／Sold Qty (M-1)／Sold Qty (CM - MTD)／Sold Qty (P90D)／Shop Stock Qty (CM)`；`Shop Stock Qty (M-2)／Shop Stock Qty (M-1)` 為選填（缺欄時該期缺貨還原略過並列 warning）；`D001 On Order PO Qty (CM)／Shop On Order PO Qty (CM)／Shop Pending Receive (±7 days)` 缺欄時計 0 並列 warning。

店舖精簡SKU模式（含指定店舖變體）額外必要欄位（缺少時停止並提示）：`Sold Qty (P90D)`、以及 `Shop Stock Qty (LLM)／(LM)／(CM)` 至少一個（三個庫存欄同時缺失才停止；缺其中任何欄位列 warning，以其餘欄位判定）。指定店舖變體另須 `Site Code`；兩個模式均按所選分組計算 Top N%（`MCH2` 中類為預設，可選 `MC` 小類或 `Adj. SST` 陳列分類），所選欄缺欄時按 `MCH2` → `MC` → `Adj. SST` 退回並列 warning，三者皆缺才退回單一分組（不停止）；指定店舖變體另於 `Shop Nature` 缺失時把 Nature 判定欄留空。金額口徑須 `Net Sales (M-2)`／`(M-1)`／`(CM - MTD)` 三欄齊全，缺任一欄時只輸出件數判定並列 warning（指定店舖變體為件數兩欄＋件數對比）。

Safety Stock 月度變化分析額外必要欄位（缺少時停止並提示）：`MONTH／YEAR`（位於來源檔案尾部，日後此模式恒為必要欄位）`／Site Code／Adj. Safety Stock／RP Type／Sold Qty (CM - MTD)／Net Sales (CM - MTD)／Shop Stock Qty (CM)`；`Adj. MCH1／Adj. SST` 為選填（缺欄時對應樞紐以「空白」列示並列 warning）。

選用欄位（2026-10-26 起來源報表新增，舊月份檔案沒有）：`D001 Stock Qty (LLM)／Shop Stock Qty (LLM)／Shop Stock Value (LLM)`——M-2（上上月）庫存，語意對照 LLM＝上上月、LM＝上月、CM＝當月。全部模式皆不檢核、不要求；存在時完整保留於 RAW 明細（「不含 Value」類輸出仍依既有規則刪除／隱藏 `Shop Stock Value (LLM)` 金額欄），缺失時行為完全不變。系統於上載時自動偵測並提示。自 v1.93.0 起 LLM 已納入相關計算：P90D 0 Sales 相關模式（Past 90 Days 0 Sales、P90D 0 Sales Review(Shop回覆／個別店舖)、Safety Stock x NetStock Review 與 Stock Checking 的「Past 90 Days 0 Sales 轉 ND」判定）在三個月快照皆有大於 0 時才算 90 日真坐貨：LM 與 CM 須大於 0（P90D 0 Sales Review(Shop回覆／個別店舖) 的 CM > 0 為 v1.93.0 新增檢查），LLM 欄存在時另須 `Shop Stock Qty (LLM) > 0`（任何一個月為 0＝期間曾有調貨／派貨移動：LM 或 LLM 為 0＝曾調走後再派貨、CM 為 0＝現時已無貨可能已調離；排除並列 warning；來源檔 Shop Stock Status 不改自身邏輯，此類列仍標 P90D 0 Sales）；Forecast Review 缺 `Shop Stock Qty (M-2)` 欄時以 LLM 代理 M-2 期缺貨還原；店舖精簡SKU模式存貨判定擴為「過去90日有無存貨」＝ LLM／LM／CM 任一大於 0（欄名定義集中於 `modes/common.py` 的 `M2_STOCK_LLM_COLUMNS`）。自 v1.94.0 起，90 日有貨準則進一步套用至調貨供給側：Safety Stock x NetStock Review 的「90 日 0 零售全數可轉出」須為真坐貨（LM／LLM 欄存在時皆 > 0、Launch Date 90 天內新品除外），P90D 0 Sales Review(轉貨模式) 的轉出候選同受 LM／LLM 與新品除外約束（ND SKU with Stock 轉貨模式不看銷售記錄，不受約束）。自 v1.94.2 起，P90D 0 Sales Review(Shop回覆) 的 Top 10 與 P90D 0 Sales Review(個別店舖) 的「店舖90日零銷售ALL SKU」明細會在 `Shop Stock Qty (LM)` 之前顯示 `Shop Stock Qty (LLM)`（LLM 欄存在時；舊檔缺欄時不顯示），方便對照三個月快照。

`Shop Blocked Qty (CM)`（2026-11-24 起來源報表新增，選用）：店舖已安排退貨、但 PowerBI 尚未由 `Shop Stock Qty (CM)` 扣減的件數。所有模式在清理階段一律先由 `Shop Stock Qty (CM)` 扣走此欄（下限 0，扣減後為 0 的列不會再被當作有貨），`Shop Stock Value (CM)` 按「扣減後件數 ÷ 原件數」同一比例自動調減（來源 Value 不會自動扣減）；`Shop Blocked Qty (CM)` 欄本身原樣保留於 RAW／Export 供對帳，RAW 欄序緊隨 `Shop Stock Qty (CM)`。欄位不存在或全為 0 時，行為與舊檔完全相同。上載後介面會顯示扣減列數、件數與金額；`Blocked` 大於現有件數的異常列按 0 件計並另行提示。注意：PowerBI 自行計算的 `Shop Stock Status`／`Excess Stock Qty`／`Turnday (P90D Qty)` 等衍生欄不會跟隨重算。

## 分析模式

### Overstock Review

針對 `Shop Stock Status` 欄位篩選以下庫存過賸條件：

1. **P90D 0 Sales** — 過去 90 天內零銷售
2. **Overstock (>2\*Monthly Sold Qty & >2pcs)** — 庫存超過月均銷售兩倍且大於 2 件

系統自動計算新的 Safety Qty 建議，並產出可轉出貨量。

### OOS Review

針對 `Shop Stock Status` 欄位篩選以下缺貨條件：

1. **OOS (0 Stock)** — 現有庫存為 0
2. **Potential OOS (<7 Turnday)** — Turnday 不足 7 天
3. **Normal (Safety Qty Insufficient)** — 庫存正常但 Safety Qty 不足以覆蓋預估銷售

支援 MTD 日期選擇，自動推算月度預估銷售量（Projected Monthly Sold Qty）。

### SKU 精簡 Review

針對 RP Type 為 **ND** 的 SKU 建議退倉，區分 Supply Source（只有 Warehouse 貨可退倉）：

1. 篩選 `RP Type = ND` 的所有 SKU（不分 Shop Stock Status）
2. **Warehouse 貨**：建議全數退倉 `transfer = Shop Stock Qty (CM)`
3. **Vendor 貨**：標記「另有安排」，不可退倉 `transfer = 0`
4. ND SKU 依 Supply Source × Shop Stock Status 雙層動態分類（如 Warehouse - Overstock、Vendor - Normal）

輸出包含 RAW、Shop Stock Status、By Shop、ND SKU數據分析摘要共 4 個工作表。

### 店舖精簡SKU模式

按店舖×SKU 列出精簡回覆表，保留來源檔全部欄位，並在最後附加八個固定欄位（另加一個金額計算欄），供店舖填寫（`SCT建議` 由系統預先填寫作參考）。側欄可自選 **Top 80%（預設）** 或 **Top 70%**、**Top N% 分組**（MCH2 中類（預設）／MC 小類／Adj. SST 陳列分類），並選數據截止日決定金額視窗：

1. **過去90日有無賣過** — `Sold Qty (P90D) > 0` →「有」；等於 0、負數或空白 →「無賣」
2. **過去90日有無存貨** — `Shop Stock Qty (LLM)`、`(LM)` 或 `(CM)` 任一 `> 0` →「有存貨」；三者同時為 0（或空白／負數）→「無存貨」（LLM 欄自 2026-10-26 起來源報表提供，舊檔缺欄時以其餘庫存欄判定並列 warning；v1.92 前本欄為「過去60日有無存貨」，只以 LM／CM 判定）
3. **是否該店的Top N%（件數）** — 每間店按所選分組（`MCH2` 中類為預設／`MC` 小類／`Adj. SST` 陳列分類），在每個分類內按 `Sold Qty (P90D)` 由高至低累計，累計銷量首次達該店該分類總銷量 N% 的 SKU 為「是」；同一銷量的 SKU 整組納入或整組排除，分類之間不互相擠佔；缺 `Site Code` 時全表單一分組，所選分組欄缺失時按 `MCH2` → `MC` → `Adj. SST` 退回並列 warning（本模式不設同 Shop Nature 判定）
4. **是否該店的Top N%（金額）** — 同一分組與同一 N%，改按 `Net Sales (P{N}D)`＝`Net Sales (M-2)`＋`Net Sales (M-1)`＋`Net Sales (CM - MTD)` 累計，負數（退貨）視為 0；金額欄緊接 `Sold Qty (P90D)`，`N` 由數據截止日決定（MTD 日數＋M-1 全月＋M-2 全月；例：11 月 12 日 → 12＋31＋30＝73 日 → 欄名 `Net Sales (P73D)`）
5. **該店 件數 vs 該店 金額 Top N%** — 由同一間店的上述兩個判定合成四象限：`兩者皆是`（兩種口徑同為核心，優先保留）／`僅店舖件數`（賣得多但金額貢獻未達門檻）／`僅店舖金額`（金額貢獻高但件數不多，高單價）／`兩者皆非`（兩種口徑都不是核心，精簡候選）；缺三個月 Net Sales 欄時不加入金額欄與對比欄
6. **SCT建議／Shop 回覆新的NDRF／如果RF的Safety Qty** — 一律留空；來源檔已有這些欄位時以本次結果覆蓋，舊回覆不會保留（本模式可在側欄啟用 SCT建議 自動填寫，見第 14 點；指定店舖變體見其章節第 13 點）
7. **不篩選列** — 全店全 SKU 輸出；清理規則與其他模式一致（剔除合計列與 117 - Marketing），Shop Nature 篩選為選填
8. **SKU Desc／Shop Name** — 由 `Item_Shop` 以 `Site Code` 解析；`SKU Desc` 排於 `Brand` 之後、`Shop Name` 排於 `Site Code` 之後，`Item_Shop` 缺欄時兩欄留空並列 warning
9. **刪除 Value 欄** — 所有欄名含「Value」的欄位（金額欄，如 `Shop Stock Value (LM)`／`(CM)`、`Excess Stock Value`）一律刪除；判定為大小寫敏感的「含 Value」字串比對，故 `Valuation Class` 不會被刪除
10. **排序與輸出** — 依 `Brand`、`SKU`（文字）升序；輸出 `Summary`（以 `Adj. MCH1` 為列，逐個維度統計 SKU 數：`Item Status`／`Item Status × RP Type`（每個狀態再分 RF／ND）／`RP Type`／四個 Top N% 判定欄（店舖件數、同Nature件數、店舖金額、同Nature金額）／四個 `RF-ND × Top N%` 四象限（店舖件數、同Nature件數、店舖金額、同Nature金額各一個），零值留空、每區塊底部有總計列）＋ `Export`（回覆明細，八個固定欄位排最後）三個工作表（`說明` 排第一）
11. **Export 格式** — 凍結 F2、縮放 85%、指定欄寬與隱藏欄；表頭列高 70.5 並自動換行；`RP Type`／`Shop Stock Qty (CM)` 綠色、四個 Top N% 判定欄（店舖／同Nature × 件數／金額）值為「是」時亦以綠色底標示、`Sold Qty (P90D)` 紫色、「無賣」列淡紅、`Item Status`＝`Discontinued`／`RP Type`＝`ND`／`過去90日有無存貨`＝`無存貨` 紅色底（比對忽略大小寫與前後空白，ND 的紅色底蓋過該欄綠色）；對比欄 `兩者皆是` 青綠底、`兩者皆非` 粉紅底；`Shop Monthly Sold Qty (P90D)`、`Safety VS Monthly Sold Qty`、`Turnday`、`Sold Qty (M-2／M-1／CM - MTD)`、`Net Sales (M-2／M-1／CM - MTD／P{N}D)` 套用指定數字格式；`Adj. SST` 含「03 - Private Label」字眼時以醒目橙色底（#FFC000）標示
12. **比例與視窗切換** — 欄名隨 Top 比例與數據截止日改變，重跑會自動移除舊判定欄與舊 `Net Sales (PxxD)`，不會兩套並存；已執行後在側欄改設定但未重算時，結果頁以結果檔欄名標示並提示重新執行
13. **來源工作表** — 多工作表檔案優先讀取 `Export`；沒有 Export 時沿用第一個工作表（例如手動另加樞紐的 HA20 工作檔可直接上傳）
14. **SCT建議自動填寫（v1.109.5）** — 側欄「SCT建議」提供一張 **4 情況表**（本模式每間店只有「件數 Top」「金額 Top」兩個判定，對比欄由判定自動合成，故 2×2＝4 種）：`兩者皆是 → 首選RF`／`只有件數 Top → 次選RF`／`只有金額 Top → 建議RF`／`兩者皆非 → 留空`。逐格下拉可改（首選RF／次選RF／建議RF／留空），自動填寫**預設開啟**；取消勾選則 SCT建議 一律留空（原本行為）。填寫後 `Summary` 會多三個 SCT建議 區塊（× `SCT建議`、× `Item Status`、× `RP Type`，按建議值填色）；Item Status＝`Discontinued` 的 SKU 一律留空（不套用情況表），由 Shop/OM 自行判斷；Buyer＝`123 - Cara Tsoi` 且 RP Type＝`ND` 的 SKU 改標示「需由Buyer決定」（淺黃底 `#FFF2CC`），不自動建議轉 RF（該 Buyer 的貨品有機會屬受限制 SKU，例如只限澳門出售）。
15. **說明工作表（v1.113.0）** — 匯出檔第一張工作表為 `說明`，以店舖為讀者：先講店舖只需填 `Shop 回覆新的NDRF`（RF／ND）與 `如果RF的Safety Qty`（只限 RF）、`SCT建議` 怎樣看（參考，不是指令；留空由 Shop/OM 判斷，`Discontinued` 一律留空）、各值的意思；再列本次輸出概況（列數、店舖數目、Top 比例、金額視窗）、本檔判定組合（4 種，含每個組合的 SKU 數與實際寫入的建議）、Top N% 判定與對比欄的口徑、顏色對照（含 `Adj. SST` 的 Private Label 橙色）、`Summary` 用途與回覆欄注意事項；數值按每次輸出的資料重新計算，換比例或改規則後說明同步更新

### 店舖精簡SKU模式（指定店舖）

在店舖精簡SKU模式的基礎上，只輸出一個指定店舖（`Site Code`，例如 HA21）的 SKU 列，同時輸出**件數**與**金額**兩組 Top N% 判定（四欄；件數欄以「（件數）」結尾、金額欄以「（金額）」結尾），再加兩欄「店舖 vs 同 Nature」四象限對比；側欄可自選 **Top 80%（預設）** 或 **Top 70%**，並可選數據截止日決定金額視窗。另可改為勾選幾間店舖合併成一個「群組」（視為同一區域）計算，適合新舖銷量未夠時借用同區老舖做分母（見第 15 點）：

1. **Top 比例、指定方式與數據截止日** — 「🏪 指定方式」可選 **單一店舖**（原有：一個 `Site Code`）或 **多店舖群組**（勾選 2 間或以上；所選店舖合併成一個池計算，見第 15 點）；「🎯 Top 比例」可選 Top 80%（預設）或 Top 70%；「📅 數據截止日（T-1）」預設昨日，系統按截止日自動計出 MTD 日數＋M-1 全月＋M-2 全月（例：11 月 13 日執行 → 截止 11 月 12 日 → 12＋31＋30＝**73 日**，金額欄名 `Net Sales (P73D)`）。切換比例、指定方式或日期後須按「⚙️ 執行報表轉換與分析」重新計算；結果頁會以實際欄名標示已算出的比例與視窗並提示
2. **件數口徑** — `是否{店舖}的Top N%（件數）`／`是否同Shop Nature的Top N%（件數）`，按 `Sold Qty (P90D)`；每個所選分組內由高至低累計（`MCH2` 預設／`MC`／`Adj. SST`），首次達該分類銷量 N% 即屬 Top N%，同一銷量整組納入或排除
3. **金額口徑** — `是否{店舖}的Top N%（金額）`／`是否同Shop Nature的Top N%（金額）`，按 `Net Sales (P{N}D)`＝`Net Sales (M-2)`＋`Net Sales (M-1)`＋`Net Sales (CM - MTD)`（先按原值相加，容許退貨抵銷同品項其他月份銷貨，總和下限為 0）；同一分類內累計至該分類金額 N% 即屬 Top N%。金額欄緊接 `Sold Qty (P90D)`，方便與件數對照
4. **店舖 vs 同 Nature 對比** — `{店舖} vs 同Nature Top N%（件數）`／`（金額）`，由同口徑的兩個判定欄合成四象限：`兩者皆是`（兩邊都核心，優先保留）／`僅店舖`（本店賣得動、同 Nature 其他店不普及）／`僅同Nature`（同 Nature 核心但本店未達，可考慮補貨或引入）／`兩者皆非`（兩邊都不是核心，精簡候選）；同口徑比例相同（同為 Top N%），故可直接比較。結果頁另設四象限計數表，件數／金額並排；Excel 與預覽的對比欄以底色標示：`兩者皆是`＝青綠（#99E6CC）、`兩者皆非`＝粉紅（#FFC7CE），其餘兩態不著色
5. **分組可選（MCH2／MC／Adj. SST）** — 兩組判定都在每個所選分組內獨立累計，分類之間不互相擠佔（`MCH2` 如 FACE & NECK、`MC` 如 AMPOULES & SERUM、`Adj. SST` 如 Local 各自有自己的 N% 線）；所選欄缺欄時按 `MCH2` → `MC` → `Adj. SST` 退回並列 warning，三者皆缺則退回全店／全 Nature 單一分組
6. **輸出範圍** — 只輸出指定店舖（多店群組時為所選全部店舖）的列，其他店舖不列入；其餘清理、`Item_Shop` 解析、刪除 Value 欄、`Brand／SKU` 排序、`Summary`＋`Export` 兩個工作表與三個回覆欄留空規則，與店舖精簡SKU模式完全相同；原模式的「是否該店的Top N%」與「該店 件數 vs 該店 金額」不另加（避免重複）
7. **欄序** — `Sold Qty (P90D)`／`Net Sales (P{N}D)`（新增）／…／`過去90日有無存貨`／件數店舖 Top／件數同 Nature Top／`{店舖} vs 同Nature Top N%（件數）`／金額店舖 Top／金額同 Nature Top／`{店舖} vs 同Nature Top N%（金額）`／`SCT建議`／`Shop 回覆新的NDRF`／`如果RF的Safety Qty`
8. **特殊情況** — 缺三個月 Net Sales 欄時只輸出件數兩欄（連同件數對比欄）並列 warning（金額欄不加入）；缺 `Shop Nature` 或該店 Nature 空白 → Nature 與對比欄留空；任一分類總額為 0 → 該組判定全部「否」並列 warning；同 Nature 只有一間店舖 → 列 warning；指定店舖不存在 → 停止並提示；多店群組時個別店舖在來源檔沒有資料列 → 略過該店並列 warning（判定欄名只用實際存在的店碼），全部所選店舖都找不到才停止；群組跨多個 Shop Nature → 每列按自己的 Nature 判定並列 warning
9. **判定用途** — 件數與金額可交叉比對（HA21 實測 Top 80%：件數 1,205、金額 1,089，只有 808 個重疊）；四象限再細分為兩者皆是 1,052／僅店舖 153／僅同Nature 431／兩者皆非 2,197（件數），金額則為 946／143／555／2,189。結果頁設「件數兩項皆非／件數 Top／金額兩項皆非／金額 Top」四個預覽分頁，下載檔名為 `I14 店舖精簡SKU模式_{店舖}_Top{N}_{PxxD}_指定店舖_{YYYYMMDD_HHMM}.xlsx`
10. **大檔效能** — 全表只做向量化清理（Site Code／SKU／Shop Nature／MCH2／MC／Sold Qty／三個月 Net Sales），`Item_Shop` 逐列解析與排序只套用在指定店舖的列；83.7 萬行模擬轉換約 6.7 秒（另加讀檔時間，8.37 萬行／22.5MB 約 2.5 秒，線性外推 80 萬行約 25 秒）。上傳上限已放寬至 **300MB**（80 萬行以現有欄位密度估算約 200–220MB）
11. **底色標示** — 對比欄：`兩者皆是` 青綠底、`兩者皆非` 粉紅底；`Item Status`＝`Discontinued`、`RP Type`＝`ND`、`過去90日有無存貨`＝`無存貨` 三類值以紅色底標示，方便一眼挑出精簡對象；四個 Top N% 判定欄（店舖／同Nature × 件數／金額）值為「是」時以綠色底標示，「否」不著色；與店舖精簡SKU模式共用同一匯出引擎（該模式一併生效）；`Adj. SST` 含「03 - Private Label」字眼（大小寫、前後空白不拘）時以**醒目橙色底（#FFC000）**標示，方便一眼分出 Private Label 貨品
12. **預設顯示欄（v1.107.0）** — `Export` 一打開只顯示回覆表所需的 30 欄：`SKU`／`Brand`／`SKU Desc`／`Buyer`／`Adj. SST`／`Vendor MC`／`Adj. MCH1`／`Item Status`／`Launch Date`／`Item Class`／`Supply Source`／`Site Code`／`RP Type`／`Adj. Safety Stock`／`D001 Net Stock Qty (CM)`／`Shop Stock Qty (CM)`／`Sold Qty (P90D)`／`Net Sales (P{N}D)`／`Sold Qty (CM - MTD)`／`Net Sales (CM - MTD)`／`過去90日有無賣過`／`過去90日有無存貨`／六欄 Top 判定與對比（件數＋金額）／`Shop 回覆新的NDRF`／`如果RF的Safety Qty`；其餘欄位（`Item_Shop`／`Valuation Class`／`MCH2`／`MC`／`Shop Name`／`OM`／`Shop Nature`／`Shop Type`／`Shop Monthly Sold Qty (P90D)`／`Safety VS Monthly Sold Qty`／`D001` 各庫存欄／`Shop Stock Qty (LLM)`／`(LM)`／`Sold Qty (M-2)`／`(M-1)`／`Net Sales (M-2)`／`(M-1)`／`Shop Stock Status`／`Excess Stock Qty`／兩欄在途／`SCT建議`）一律隱藏。欄名、欄序、顏色、數字格式與 `Summary` 完全不變，需要時在 Excel 內取消隱藏即可；原模式（多店輸出）維持原有檢視（只隱藏範本指定的欄）
13. **SCT建議自動填寫（v1.109.3）** — 側欄「SCT建議」只有一張 **16 情況表**：四個判定各只有「是／否」、對比欄由判定自動合成，故全部情況＝2×2×2×2＝**16 種**。表格逐格下拉指定 `首選RF`／`次選RF`／`建議RF`／留空（預設帶入三級建議作起點：兩者皆是→首選RF、僅同Nature→次選RF、只有本店 Top→建議RF、四項皆非→留空），可直接改任何一格，即時用於下一次匯出。自動填寫**預設開啟**；取消勾選則除 Must Carry 清單內的 SKU 外，`SCT建議` 一律留空（原本行為）。`SCT建議` 一經填寫，`Export` 會由隱藏改為顯示，`Summary` 亦多三個 SCT建議 區塊（× `SCT建議`、× `Item Status`、× `RP Type`，按建議值填色）；Item Status＝`Discontinued` 的 SKU 一律留空（不套用情況表），由 Shop/OM 自行判斷；Buyer＝`123 - Cara Tsoi` 且 RP Type＝`ND` 的 SKU 改標示「需由Buyer決定」（淺黃底 `#FFF2CC`），不自動建議轉 RF（該 Buyer 的貨品有機會屬受限制 SKU，例如只限澳門出售）；另附 `SCT建議_16種情況設定表_YYYYMMDD.xlsx`（由 `scripts/make_sct_suggestion_matrix.py` 產生）供離線逐格規劃；另可上載 **Must Carry SKU List（非必須，.xlsx）**：只讀取 `SKU` 欄（找不到時用 `Adj. SKU`），清單內的 SKU 在 `SCT建議` 標示 **`必需RF`**（優先於 16 情況表，`Summary` 以淺藍底 `#BDD7EE` 標示、`說明` 亦會列出），代表公司指定必須繼續售賣；Item Status＝`Discontinued` 與 Buyer 限制的 ND 貨品仍按上述規則留空／由 Buyer 決定；未上載時行為完全不變
14. **說明工作表（v1.113.0）** — 匯出檔第一張工作表為 `說明`，以店舖為讀者：先講店舖只需填 `Shop 回覆新的NDRF`（RF／ND）與 `如果RF的Safety Qty`（只限 RF）、`SCT建議` 怎樣看（參考，不是指令；留空由 Shop/OM 判斷，`Discontinued` 一律留空）、各值的意思；再列本次輸出概況（列數、店舖數目、Top 比例、金額視窗）、本檔判定組合（16 種，含每個組合的 SKU 數與實際寫入的建議）、Top N% 判定與對比欄的口徑、顏色對照（含 `Adj. SST` 的 Private Label 橙色）、`Summary` 用途與回覆欄注意事項；數值按每次輸出的資料重新計算，換比例或改規則後說明同步更新
15. **多店舖群組（v1.112.0）** — 「🏪 指定方式」選 **多店舖群組（視為同一區域）** 後可勾選 2 間或以上店舖（例如新舖＋同區老舖），所選店舖的銷量／金額**先合併成一個池**，再按所選分組累計 Top N%：同一 SKU 在多間所選店舖的數字會先加總，四條判定欄都用同一個池的結果，故新舖不會因銷量太少而把全部 SKU 判成 Top。輸出包含所選店舖的全部 SKU 列（以 `Site Code` 區分），判定欄名預設以「+」串接店碼（`是否HA21+HA47的Top 80%（件數）`、`HA21+HA47 vs 同Nature Top 80%`），亦可在「🏷️ 群組名稱」輸入自訂名稱（如「柴灣區」，欄名即用該名稱）。同 Shop Nature 判定預設仍按**每列店舖自己的 Nature** 計算（群組跨 Tourist／Non Tourist 亦不會混淆）；若所選店舖跨多於一個 Nature，側欄會出現「🧭 同 Shop Nature 判定以哪一類計」，可改選某一類（如 Non Tourist）統一計算——全部列的「是否同Shop Nature的Top N%」與「vs 同Nature」對比都與來源檔內該 Nature 的全部店舖比較，判定欄名不變，`Summary` A2、`說明` 與下載檔名（`…_同Non Tourist_…`）會標示所用的基準；單選一間時自訂名稱不生效，欄名與行為與舊版完全相同。`Summary` A2 與 `說明` 概況會列出「指定店舖 N 間（店碼…）」；下載檔名多店時為 `I14 店舖精簡SKU模式_{群組名}_Top{N}_…_多店群組_{YYYYMMDD_HHMM}.xlsx`。側欄另可勾選 **整合為每個 SKU 一列（預設開啟；v1.117.0，v1.118.0 起店舖資料取主打店舖）**：同一 SKU 在多間所選店舖只輸出一列；除新增的 `資料來源店舖`／`混合店舖數`／`混合店舖` 外，其餘欄位（Site Code／Shop Name／OM／Shop Nature／Item Status／`Sold Qty (P90D)`／`Shop Stock Qty (CM)`／`Adj. Safety Stock`／`過去90日有無賣過`／`過去90日有無存貨` 等）**一律取「主打店舖」的資料，不取平均**；`Summary` A2 與 `說明` 標示整合與主打店舖，`Summary` 另加「× 混合店舖數」區塊；主打店舖沒有某 SKU 時，該列改用首間有資料的店舖，並以 `資料來源店舖` 標示及列 warning；關閉則維持每間店一列（原本行為），下載檔名多 `_整合`

### Safety Stock Review

全面審查各 SKU×Shop 的安全庫存設定，支援四種計算基準（可切換，預設月銷倍率）：月銷倍率（Overstock Cap／OOS Floor）、周轉天數（Safety 周轉所需量，與 Safety Stock x NetStock Review 同口徑）、雙基準包絡（取兩者較大）、服務水平統計（平均需求＋z × σ 波動緩衝）；四種基準恆並列計算供對照：

1. **Overstock Cap (X)** — 基於月均銷售與 Overstock Rate 計算庫存上限，上限不超過現有 Safety 設定（Safety Stock (現時)，即來源檔案的 Adj. Safety Stock）；有銷量或 90 天內上市的新品時另設保底件數（預設最低 3 件，開啟銷量帶分級保底後按銷量帶為 5／3／2／0；舊品零銷量 X＝0，與 OOS Floor (Y) 同一保底準則）
2. **OOS Floor (Y)** — 基於月銷預估與 OOS Rate 計算缺貨底線；有銷量或 90 天內上市的新品時按保底件數（預設最低 3 件，開啟分級保底後按銷量帶；舊品零銷量維持 0，不為滯銷品項設安全庫存）；月銷預估 = MTD 實績 + 剩餘日數 × P90D 月均（加權混合：月初以穩定的 P90D 為主，避免頭幾日線性外推失真，月尾收斂至 MTD；P90D 缺值時退回純 MTD 線性外推）
3. **Safety 周轉所需量** = ceil(Sold Qty (P90D) ÷ **有效統計日數** × Safety 基準天數)；有效統計日數 = min(90, max(Launch Date 至參考日天數, 3))，上市滿 90 日或 Launch Date 缺值／無法解析時為 90。有銷量或 90 天內上市的新品時按保底件數（預設最低 3 件），舊品零銷量維持 0（基準天數預設 Tourist 10／Mix 9／Non Tourist 7 日，可調 7–10；負數 P90D 按 0 計算）
   - 分母修正理由：`Sold Qty (P90D)` 是近 90 日累計，但新品上市不足 90 日時累計只涵蓋上市後的日子（例如 11 月 13 日上市、數據截至 11 月 15 日 → 只有 3 日）。固定除以 90 會把日均銷量按比例低估（3 日即低估 30 倍），令周轉所需量全線撞 3 件保底，賣得越快的店舖被削得越深。
   - 下限 3 日只防治以 1–2 日尖峰外推，不改變「按實際日數」的口徑；`sold_days_floor` 參數可逐次覆寫，設 14 即額外假設上市初期銷量會回落（保守口徑），設 1 則完全按實際日數。
3a. **建議 Safety Stock**（月銷倍率基準）= max(Y, Z if Z ≤ X else X)；**建議 Safety Stock**（周轉天數基準）= Safety 周轉所需量；**建議 Safety Stock**（雙基準包絡）= max(月銷倍率建議值, 周轉所需量)，同一列同時滿足缺貨底線與 N 日周轉（較保守，零新資料需求）；**建議 Safety Stock**（服務水平統計）= ceil(日均銷 × 基準天數 + z × σ 日均 × √基準天數)，z 按服務水平 90%（1.2816）／95%（1.6449）／97.5%（1.9600）／99%（2.3263）換算，σ 由 Sold Qty (M-2)／(M-1)／(CM - MTD 折月) 三個月銷量估月標準差、可用月份少於兩個或三個月相同時退回 Poisson √月均，RAW 另附「需求標準差 (月)」「服務水平 z」「變異緩衝 (件)」三欄供稽核（只在選用服務水平基準時輸出）；其中 Z = 現有 Safety 設定（Safety Stock (現時)，即來源檔案的 Adj. Safety Stock）
4. **Recommend Safety Stock Turnday** — 建議值的周轉日數 = 建議值 ÷ (P90D 月均 ÷ 30)，與來源「Turnday (P90D Qty)」同一準則；P90D 月均 = 0 時留空（啟用需求動能調整時以調整後月均為分母）。店舖問題 SKU 的建議方法以「增加／減少 X 件」標明調整方向，並會顯示「建議周轉約 X 日」；當最終建議值 = 該列保底件數且未套保底前低於該件數（建議值由保底決定）時，建議方法加註「為保障自動補貨，最低建議設定為 N 件（最低 N 件保底）」（N 預設 3，開啟銷量帶分級保底後按銷量帶）
5. **Safety Qty Change** = 建議值 − Z（正數=增加、負數=減少、零=不變）
6. **New SKU 保護** — Launch Date 距今 90 天內的列排除「P90D 0 Sales → Safety=0/ND」override，改走正常基準計算，並在「Recommendation of new Safety Qty / ND」標記 New SKU (3 Month)（Launch Date 缺失或無法解析時視為非新品）
7. **計算模式** — 「只可增加」：全表只有增加或保持原有 Safety，且 RP Type＝ND 的列一律不作上調（ND＝不執行自動補貨，Safety 不能 > 0 件，建議值維持現有設定），ND / P90D 0 Sales 的歸零+ND 退場建議不套用（ND 欄僅保留 New SKU 標記）；「可加可減」：允許減少並套用退場建議（ND 列 → 0；P90D 0 Sales 舊品 → ND 建議，並依 Adj. MCH1 / Adj. SST 加註：02 - MAKE UP → ND(02 - MAKE UP)、03 - Private Label 系 → ND(Private Label)、兩者皆是 → ND(Private Label - MAKE UP)）

8. **指定總量分配（Target Safety，選用）** — 公司強制大幅加減 Safety 時（例如配合大堆頭陳列、推廣期），可**上載 Target 清單**（每個 SKU 一列：Brand／SKU／SKU Desc／Vendor MC／Buyer／現時Safety／「我想輸入的Safety Qty」，只有 SKU 與數量為必要）或在表格填寫（表格會自動帶入來源檔每個 SKU 的 Brand／SKU Desc／Vendor MC／Buyer／現時Safety Qty，只需填 Target；來源檔尾部的 Total／Applied filters 列會自動略過），指定該 SKU 的**全線 Safety 合計件數**，由系統分配到每間 RF 店：各店權重 = 50% ×（該店 Sold Qty (P90D) ÷ 同 SKU 合計）＋ 50% ×（該店現有 Safety ÷ 同 SKU 合計），再按指定總量以**最大餘數法**分配整數件，分配總和恆等於指定值（與調貨段 R7 同一取整準則；某一半合計為 0 時該半不參與，兩半皆為 0 時退回均分）。**只覆寫被指定的 SKU**，其餘 SKU 一律按上方計算基準計算，兩者可同時使用；RP Type＝ND 的店舖不參與（Safety 必須為 0）。分配值直接取代該 SKU 的建議值，不受 Overstock Cap／OOS Floor 限制，亦不受「只可增加」限制（否則指定值永遠達不到），逐店落差寫入 RAW 的「Target 分配提示」（超出庫存上限／低於缺貨底線）；RAW 另附「Target Safety (全線合計)」與「Safety 分配佔比」兩欄，SUMMARY 區塊 ④ 逐 SKU 對帳（Target／已分配／差額／參與店舖數／超上限與低於底線店數）。此類 Safety 屬臨時性質，陳列期完結後需自行調回，否則下一次 Review 會計出「需減少」。上載範本見 `Target Safety 清單範本_20261124.xlsx`（`Target` 頁 7 欄、`填寫說明` 頁）。

品項分為 Overstock / OOS / Balanced (Safety Adjusted) 三類，標示調整原因。

9. **需求動能調整（選用開關，預設關閉）** — P90D 是 90 日平均，正在起飛或下滑的 SKU 要三個月才追上。啟用後月均／日均先乘動能係數 `m = clip(近兩個月（M-1＋CM-MTD 折月）÷ 前兩個月（M-2＋M-1）, 下限, 上限)`，夾限預設 0.7–1.3（UI 可調 0.5–1.5），套用於月銷倍率的 X／Y、周轉天數與服務水平基準的全部需求項；係數逐列寫入 RAW「月銷動能係數」。分母為 0（無銷售）時係數為 1；缺「Sold Qty (M-2)」或「(M-1)」時全部係數為 1 並列 warning。未啟用時不輸出該欄、輸出與舊版逐格相同。
10. **銷量帶分級保底（選用開關，預設關閉）** — 一刀切 3 件對高銷店可能不足一日銷售、對低銷店可能過多。啟用後保底件數按同 SKU 銷量帶取值（預設 高銷 5／中銷 3／低銷 2／零銷 0 件，UI 可調），帶的判定與 RAW「銷量帶」完全相同（同 SKU 平均排名，有銷店舖少於 4 間一律中銷）；只適用於有銷量或 90 天內新品，舊品零銷量維持 0。只影響原本撞保底的列，受影響的店舖問題列註記實際件數。
輸出包含 **說明（首頁導讀：Review 邏輯＋本次執行參數＋工作表導讀，開啟 Excel 時預設顯示本頁）**、RAW、Shop Stock Status、By Shop、店舖問題 SKU（每間店舖需行動列：Safety 需增加／減少、ND 退場，問題＋建議方法（調整量以「增加／減少 X 件」標明方向；附建議值周轉日數，受最低 3 件保底影響時加註保底原因）；表末另附「銷量帶」「銷量存貨分類」兩欄）、SUMMARY、Safety Stock 數據分析摘要共 **7 個工作表**。
SUMMARY 工作表統計 Safety Qty Change 分類（增加 / 減少 / 不變）與 Recommendation of new Safety Qty / ND 分類（空白維持 / New SKU / 0 已是 ND / ND 系列加註）的行數、SKU 數與調整量合計；另附 **③ Safety Qty Change 分類 × 分類維度交叉表**（見下）；有指定總量分配時再加 **④ 逐 SKU 對帳**（Target 全線合計／已分配／差額／參與店舖數／超出庫存上限店數／低於缺貨底線店數，差額應為 0）；最後 **⑤ 影響範圍統計** 以 Brand／Buyer／店舖（以 Site Code 計）為單位，統計有多少個有 **ND 退場／Safety 設定不足／Safety 設定過高**（只計「店舖問題 SKU」的需行動列；有任何一列屬該問題類型即計入，同一對象可同時計入多欄；「無需行動」＝該表沒有任何列），並附兩張仿樞紐分析表的 **⑥ 按 Buyer／Brand**（每個 Buyer 一列黃底小計，其下為 Brand 明細，可按左側「−」收合）與 **⑦ 按店舖**（Site Code／Shop Name，表頭設自動篩選）：欄為 問題類型 × 量值（行數／加總 - Safety Qty Change）再加總計，只列出有需行動列的對象，沒有列的問題類型留白。問題類型與「店舖問題 SKU」相同（Safety Qty Change > 0 → Safety 設定不足；< 0 → Safety 設定過高；＝ 0 而有 ND 建議或已是 ND → ND 退場），故數字與該表、以及自行以該表做成的樞紐分析一致。

可選擇 **分類維度**（七選一，選項與 Safety Stock x NetStock Review 相同：Shop Nature／RP Type／Shop Nature＋RP Type／OM／Shop Nature＋OM／銷量／銷量＋Shop Nature；預設 Shop Nature）——本模式所有維度**只改分組顯示**（SUMMARY 區塊 ③），計算基準、倍率、MTD 月銷預估、退場建議等 Safety 計算一律不變。RAW 恆附「銷量帶」與「銷量存貨分類」顯示欄（門檻缺貨線 7 日／積壓線 30 日／保底 2 件，UI 可調，準則與 Safety Stock x NetStock Review 相同；銷量帶按本次上傳資料內同 SKU 排名計算，篩選範圍不同時分帶結果會不同）。來源缺「Sold Qty (P90D)」時不輸出銷量兩欄並列 warning；缺「Shop Stock Qty (CM)」時只輸出銷量帶並列 warning；缺「Shop Monthly Sold Qty (P90D)」時店舖周轉日數以 Sold Qty (P90D) ÷ 90 × 30.5 換算並列 warning；OM 兩個維度缺「OM」欄或全欄空白時退回 Shop Nature。結果頁「🧮 分類交叉表」tab 即時顯示區塊 ③、銷量 × 存貨分類分佈（統計範圍為全部店舖×SKU 列），以及區塊 ⑤–⑦（影響範圍統計、Buyer／Brand 與店舖的問題類型樞紐分析）。

### Stock Checking（調貨檢查）

上傳 `By SKUxShop_Stock Checking_<日期>.xlsx`（D001 倉庫少貨且遊客區店舖缺貨時的檢查），計算 Tourist 鋪 SKU 的調貨需求，並從 Mix / Non Tourist 鋪分配可轉出貨量（調貨方向固定單向——只向遊客區調入；「允許雙向調貨」只適用於 Safety Stock x NetStock Review 模式）：

1. **觸發條件（SKU 級，同時符合才標示）** — 該 SKU 的「Tourist 加總 TurnDay」（各 Tourist 店 Shop Stock Qty (CM) 加總 ÷ Shop Monthly Sold Qty (P90D) 加總 × 30.5，與 Summary 同一準則）< 門檻（預設 14 日，UI 可調），且 D001 Net Stock Qty (CM) < 門檻（預設 100 件，UI 可調），且 Mix / Non Tourist 至少一個 Nature 的加總 TurnDay ≥ 門檻（有貨可調）；Tourist 加總 TurnDay ≥ 門檻的 SKU 一律無須調貨；Mix 與 Non Tourist 加總 TurnDay 皆低於門檻時視為無貨可調、不標示。只有已標示 SKU 才在 RAW 計算調貨數量（個別 Tourist 店補到 14 日周轉的需求 > 0）
2. **調入需求量** = ceil(P90D / 90 × 14) − Shop Stock Qty (CM)，補到 14 日周轉
3. **可轉出貨量（來源店）** = max(0, Shop Stock Qty (CM) − P90D / 90 × 14)；「無銷售但有存貨」全數可釋放；RP Type 為 RF 與 ND 的店皆可作為來源；該 Nature 的 SKU 級加總 TurnDay < 門檻時視為無貨可調（可轉出量歸零）
4. **分配** — 按 SKU 彙總需求，Non Tourist 店優先轉出，不足由 Mix 店補足；需求量大→小依序分配；來源店與需求店同為一店（Site Code 相同）時一律排除，防止自我調貨
5. **分類維度與銷量分類** — 可選擇 **分類維度**（七選一，選項與 Safety Stock x NetStock Review 相同；預設 Shop Nature）決定 Summary 的分組欄位；**調貨觸發、分配與數量一律按 Shop Nature 準則計算，不隨維度改變**。RAW／店舖問題 SKU 恆附「銷量帶」與「銷量存貨分類」顯示欄（門檻缺貨線 7 日／積壓線 30 日／保底 2 件，UI 可調，準則與 Safety Stock x NetStock Review 相同；銷量帶按本次上傳資料內同 SKU 排名計算，篩選範圍不同時分帶結果會不同）；來源缺「Sold Qty (P90D)」或「Shop Stock Qty (CM)」時對應欄不輸出並列 warning。存貨偏重提示門檻按維度切換（與 Safety Stock x NetStock Review 同表：nature／rp／both 40%／20pp、om 25%／12pp、sales 30%／15pp、nature_om／sales_nature 12%／8pp）

輸出包含 **說明（首頁導讀：調貨邏輯＋本次執行參數＋工作表導讀，開啟 Excel 時預設顯示本頁）**、Summary、RAW、店舖問題 SKU（每間店舖需行動列：需要調入／可轉出供應，問題＋建議方法；表末另附「銷量帶」「銷量存貨分類」兩欄）與調貨分析摘要共 **5 個工作表**：

- **Summary** — SKU 級彙總（每 SKU 一列，按 Brand / SKU 排序；**按所選分類維度分組**，nature 三組為 A–AC 契約欄序且與 Safety Stock x NetStock Review 同格式同值）：Brand / SKU / SKU Desc / Buyer / Adj. SST / Supply Source / D001 Net Stock Qty (CM)；各分組加總 Shop Stock Qty (CM) 與 Shop Monthly Sold Qty (P90D)（取整）、TurnDay = ROUND(加總庫存 ÷ 加總月銷 × 30.5, 0)（取整，月銷 0 留空）、涉及店舖數（同 SKU 同組 Site Code 不重複計數，空白不計，置於該組 TurnDay 之後）、各分組佔比 (%)（庫存/月銷各 N 欄，活公式 + 0.00% 顯示，合計 0 留空）；強制調貨提示（該 SKU 有 Tourist 店需要調貨時標示）、由各分組店舖預計調出數量（nature 維度為 Non Tourist / Mix 兩欄固定順序）；存貨偏重提示（某分組庫存佔比 ≥ 門檻且庫存佔比 − 銷量佔比 ≥ 差距門檻 →「存貨偏重 {分組}（庫存 x% / 銷量 y%）」，多個分組以；分隔、差距大者在前；偏重提示欄與偏重分組的庫存佔比欄以醒目橘底加強顯示，Streamlit 同步）；文字欄靠左、數值置中、間隔列底紋、凍結表頭 + 自動篩選
- **RAW** — 按可讀性重排欄序（識別→品項屬性→庫存與銷售→SKU 級判定→調貨執行→其他原始欄），不顯示「Item_Shop」與所有含「Value」的金額欄；新增：Tourist / Mix / Non Tourist 加總 TurnDay / 需要調貨 / 調入需求量 (補到14日) / 實際調入量 / 調入缺口 / 可轉出貨量 (Mix) / 可轉出貨量 (Non Tourist) / 轉出量 / 調貨來源 (Site Code)
- **店舖問題 SKU** — 每間店舖需行動列（只收需要調入／可轉出供應，缺口在同一列加註），按店舖分組、店內按嚴重度排序，逐列顯示問題說明與建議方法（數量＋行動指引）；另顯示 Supply Source 與 D001 Net Stock Qty (CM)；缺口跟進按供貨來源分支 — Warehouse＋D001 有貨由 D001 補貨、Warehouse＋D001 無貨寫 D001缺貨、Vendor 貨向供應商追貨（Vendor 由供應商直送店舖，不經 D001）
- **調貨分析摘要** — Dashboard 指標卡（與 Streamlit 儀表板同一準則）：需要調貨列數 / 需調貨 SKU 數 / 調入需求量 / 實際調入量 / Non Tourist 轉出量 / Mix 轉出量 / 無法足額缺口 / 總明細行數

### Safety Stock x NetStock Review（調貨事件 Review Safety 設定）

以「調貨事件」為入口，Review Safety Stock 設定是否為缺貨／過剩的成因（**Safety 基準周轉天數按 Shop Nature 分別設定**，預設 Tourist 10 / Mix 9 / Non Tourist 7 日，可調 7–10；與調貨段的 14 日線**互相獨立**）；不再執行 Safety Stock Review 引擎（無建議值 / Rate / MTD 參數）：

0. **分類維度（UI 七選一，預設「以 Shop Nature 分類」）** — 決定調貨需求方過濾與 Summary／Review 摘要交叉表的分組欄位；**TurnDay 池與 Safety 基準天數恆按 Shop Nature，不隨維度改變**（RP Type 語意＝該店舖可否補貨：RF＝可補貨、ND＝不可補貨）。RP Type 正規化：其他／空白值歸入 ND 並列 warning（保守視為不可補貨）；**需求方一律排除 ND 列（ND 仍可作供應方轉出）——七種維度皆適用**（預設模式下 Tourist-ND 缺貨列不再標示需要調貨，屬 v1.20.0 破壞性變更）：
   - **以 Shop Nature 分類**（預設）：需求方＝Tourist 且 RF；供應方＝Mix／Non Tourist（有貨即可轉出，不論 RF／ND）；其餘規則與現行完全相同（含池級歸零與「需求 Nature 自身除外」守衛）
   - **以 RP Type 分類**：需求方擴展為**任何 Nature 的 RF 列**（該 Nature 加總 TurnDay < 門檻），並取消池級歸零與同 Nature 守衛（允許同 Nature 店間再平衡，可轉出貨量按逐列 14 日超額計；有貨可調＝同 SKU 任一列有超額）；供應方維持 Mix／Non Tourist（雙向時另加 Tourist）；Summary 與交叉表按 RF／ND 兩組分欄
    - **以 Shop Nature＋RP Type 分類**：調貨計算與預設完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按 6 組（Tourist-RF／Tourist-ND／Mix-RF／Mix-ND／Non Tourist-RF／Non Tourist-ND）分欄呈現
    - **以 OM 分類**：調貨計算與預設完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按來源 OM 欄的不重複值分組呈現（去除前後空格，空白自成「空白」組，大小寫不敏感，按字串排序）
    - **以 Shop Nature＋OM 分類**：調貨計算與預設完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按 Nature×OM 組合（如 Tourist-XXX）分欄呈現
    - **以銷量分類**：調貨計算與預設完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按銷量帶（高銷／中銷／低銷／零銷）分欄呈現；銷量帶為常開產出欄（見調貨段第 1 點子項）
    - **以銷量＋Shop Nature分類**：調貨計算與預設完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按 Nature×銷量帶 12 組（Tourist-高銷／Tourist-中銷／…／Non Tourist-零銷，Nature 外層固定順序、帶內層固定順序）分欄呈現；銷量帶準則與「以銷量分類」相同（常開產出欄，分帶結果隨本次上傳資料的篩選範圍而變）
    - 來源缺「RP Type」欄時全部列按 RF 處理（ND 排除規則無法套用）；rp／both 維度退回 nature 並列 warning（om／nature_om／sales／sales_nature 維度不退回）；來源缺「OM」欄或全欄空白時 om／nature_om 維度退回 nature 並列 warning；非法維度值退回 nature 不拋錯
1. **調貨段** — 與 Stock Checking 同規則，並疊加本模式特有的資料品質補正（Shop Nature 正規化、月銷空白／為 0 但 P90D 有銷售時逐列回補、D001 逐列 Net→Stock 回補；同檔與 Stock Checking 的結果可能有細微差異）：SKU 級 Tourist 加總 TurnDay < 門檻（預設 14）且 D001 < 門檻（預設 100）且有貨可調 → 標示需要調貨（需求列另須 RP Type＝RF）；補到 14 日周轉，Non Tourist 優先再由 Mix 補足（目標日數固定 14）。「90 日 0 零售全數可轉出」自 v1.94.0 起須為**真坐貨**：四個銷售期皆 ≤ 0 之外，`Shop Stock Qty (LM)`／`(LLM)` 欄存在時皆須 > 0（M-2／M-1 無貨＝期間剛調入／派貨，非全程有貨）、`Launch Date` 欄存在時排除距參考日期 90 天內新品（與轉 ND 提示共用同一參考日期）；0 零售但非真坐貨的列可轉出貨量按 0 計並列 warning，欄不存在時視為準則成立（舊檔行為不變）。分配跑兩遍：**不限OM**（現行契約欄位）與**同OM**（來源店須與需求店同 OM 才可轉出，欄位加「(同OM)」後綴；公司規定某些情況只允許同 OM 店舖調貨，例 Ivy HBA6 → Ivy HB94）；來源店與需求店同為一店（Site Code 相同）時一律排除，防止自我調貨
    - **允許雙向調貨（UI 勾選，預設關閉）** — 針對「存貨偏重遊客區而其他區域缺貨」場景：任何 Nature 缺貨（該 Nature 加總 TurnDay < 門檻 且 D001 < 門檻 且個別店補到 14 日需求 > 0 且該列 RP Type＝RF）且其他任一 Nature 有貨（加總 TurnDay ≥ 門檻）即標示需要調貨；RAW 另加「可轉出貨量 (Tourist)」，遊客區店舖亦可轉出，來源優先序固定 **Non Tourist → Mix → Tourist**，需求 Nature 自身一律排除（分配層顯式守衛＋池級歸零雙重保證；「以 RP Type 分類」維度例外——允許同 Nature 互調）；缺貨 Nature 的超額列一律不可轉出（池級歸零）；未勾選時輸出欄位與數值與單向完全一致。雙向只適用於本模式，Stock Checking 仍為單向（只向遊客區調入）
    - **ND 優先轉出（UI 勾選，預設關閉）** — 針對「不可補貨（ND）店舖的滯留貨先清走」場景：**同一 Shop Nature 池內**，RP Type＝ND 的來源列先於 RF 列取用，池間順序仍為 Non Tourist → Mix → Tourist（雙向時才含 Tourist），展開為 **Non Tourist-ND → Non Tourist-RF → Mix-ND → Mix-RF → Tourist-ND → Tourist-RF** 六段；ND 段與 RF 段各自維持來源檔列序（不按可轉出貨量重排）。**轉出資格一律不放寬**（仍須該池加總 TurnDay ≥ 門檻、該列有 14 日超額（零銷售真坐貨列為全數庫存——LM／LLM 欄存在時皆 > 0、Launch Date 90 天內新品除外，見下）、非自我調貨、非同 Nature（「以 RP Type 分類」維度允許同 Nature 互調）、同OM變體另須同 OM），ND 列仍不作調貨需求方；「ND」的定義為正規化後非 RF（含無法辨識而歸入 ND 的列）。因轉出列範圍與分配順序無關，本開關**只改變調貨分配結果**（`轉出量` / `調貨來源` / `事件類型` / `調貨後庫存` / `調貨後 TurnDay`），**不影響 Safety Review、建議 Safety 設定值與調整量；各 Nature 轉出合計與調入總量在正常一店×一SKU 一列的資料下不變（若同一 Site Code 同時出現在需求與來源端——「Site Code × SKU」重複列異常，系統會列 warning——自我調貨守衛會令池內取用順序影響合計與缺口）**；來源檔缺「RP Type」欄時自動失效並列 warning；未勾選時輸出與現行完全一致。Review 摘要第 5 排另加「ND 來源轉出量」／「ND 來源轉出量 (同OM)」兩卡（開啟且有實際 ND 轉出時顯示），店號見「簡易調貨明細」的 `Supply RP Type` 欄。只適用於本模式，Stock Checking 無此開關
    - **缺貨深度優先（UI 勾選，預設關閉）** — 針對「供給不足時，0 庫存的斷貨店舖反被需求量較大的快滿店舖蓋過而分文未得」：同一 SKU 內需求列的分配次序由現行「需求量由大→小」改為 **「該列周轉日數由淺至深 → 需求量由大→小 → 來源檔列序」**，周轉日數＝該列調貨前 `Shop Stock Qty (CM)` ÷ 生效月銷 × 30.5（與店舖問題 SKU、銷量存貨分類同一準則）；月銷 0 的列不會成為需求方。**只改變同 SKU 內需求列的分配次序**：總調入量、來源店轉出量、可轉出量、轉出資格、觸發判定與 Safety Review／建議調整量全部不變，被改變者為 `實際調入量` / `調入缺口` / `調貨來源 (Site Code)` / `調貨後庫存` / `調貨後 TurnDay` 及其同OM 對應欄；不限OM 與同OM 兩次分配使用同一排序鍵；同周轉日數時仍以需求量為次要鍵，故同深度行為與現行一致；未勾選時輸出與現行完全一致。只適用於本模式
    - **池健康度排除 ND 死庫存（UI 勾選，預設關閉）** — 針對「不可補貨（ND）店舖的死庫存灌高池 TurnDay，令該池真實缺貨的 RF 店舖不被標示」：ND 店舖永不補貨、庫存不會再進來，計入 SKU 級加總 TurnDay 會令池看來健康（例如 Tourist-ND 店持 300 件 → Tourist 池 TurnDay 300 → 同 SKU 的 0 庫存 RF 店舖連同可用的 26 件 Non Tourist 供應完全未被觸發）。**需求側門檻**（判定該 Nature 是否缺貨——單向的 Tourist 加總 TurnDay、雙向的各 Nature 加總 TurnDay、rp 維度的所屬 Nature 加總 TurnDay）改以**只計 RP Type＝RF 列**的加總 TurnDay 為準，並另存 `Tourist 加總 TurnDay (RF)` / `Mix 加總 TurnDay (RF)` / `Non Tourist 加總 TurnDay (RF)` 三欄供稽核。**契約不動**：原有全列 `X 加總 TurnDay` 三欄值完全不變（Summary 與店舖問題 SKU 亦維持全列口徑）。**供給側（可轉出池級門檻）刻意維持計全部列（含 ND）**——ND 死庫存正是最該清走的貨，「池看來健康」在此是正確訊號；若一併排除反而會把池判為不足而鎖死，與「ND 優先轉出」的用意相反。因此觸發面只會**擴大不會收縮**，需求、分配與 Safety 計算邏輯一律不變；來源檔缺「RP Type」欄時排除前後恆等，開關自動失效並列 warning；未勾選時輸出與現行完全一致。只適用於本模式
    - **有貨可調改用實際可轉出量（UI 勾選，預設關閉）** — 針對「標示需要調貨但實際調入量 0、缺口＝全部需求」的假陽性事件列：現行「有貨可調」以 Nature 池加總 TurnDay 判定，但 (i) 池內可能沒有任何一列有 14 日超額；(ii) 某 Nature 完全沒有列時其加總 TurnDay 為 `inf` 而令門檻**空過**（該欄於 RAW 顯示為空白，稽核軌跡看不出觸發原因）。兩者在下游與真正「部分補足」的需求列完全無法區分。**開啟後「有貨可調」一律改以 SKU 級 `sum(可轉出貨量) > 0` 判定**，與「以 RP Type 分類」維度及銷量再平衡通道的既有寫法一致（七種維度同一口徑）；此條件**隱含**池級門檻（可轉出量已按池門檻逐列歸零），故池門檻仍然生效，但不再單獨作為「有貨可調」的依據。無需另行扣除需求列自身 Nature 的供給額度——可轉出量已按池門檻歸零，而需求門檻本身要求該列所屬 Nature 的池 TurnDay < 門檻（該池必被歸零、超額恆為 0），故任一需求列的供給額度天然只來自其他 Nature，與分配層「需求 Nature 自身除外」契約一致（雙向模式亦同）。**觸發面只收縮不擴大**（已加測試斷言），總調入量與需求／分配演算法不變；連帶被移除 SKU 的「可轉出未使用」來源列亦不進 Review，Safety Review 與建議調整量只隨事件列範圍收縮而變動。同時新增 **`調貨補足狀態`** 欄（僅開啟時輸出，主表 29→30 欄、該欄不在 `_HYBRID_DIAG_COLUMNS` 契約內）：`已補足`（調入缺口 0）／`部分補足`（0 < 實際調入量 < 需求量）／`無貨可調`（實際調入量 0），非需求列留空，以不限OM 分配實績為準——開啟後「無貨可調」只剩真實的供給競爭／守衛阻擋（同 SKU 多個需求列爭用同一批貨、自我調貨守衛，非 RP 維度另有同 Nature 守衛——不限OM 分配不受 OM 限制，「同OM 無來源」不可能是其成因）；`店舖問題 SKU` 的缺口說明據此分流（無貨可調者改建議由 D001／供應商補貨或依建議值調整 Safety Stock），指標卡末尾加補足狀態概況一排（已補足／部分補足／無貨可調列數／無貨可調 SKU 數），stats 另記 `real_supply_gate`／`fulfill_full_rows`／`fulfill_partial_rows`／`no_supply_need_rows`／`no_supply_need_skus`；未勾選時輸出與現行完全一致。只適用於本模式
    - **銷量帶與銷量存貨分類（恆輸出的顯示欄）** — `銷量帶`：同 SKU 內按 `Sold Qty (P90D)` 的店舖**平均排名**分帶——排名超過 75%＝高銷、排名在最低 25% 內＝低銷、其餘＝中銷、P90D≤0＝零銷（有銷店舖少於 4 間時不產生高銷／低銷，全歸中銷，避免小樣本假區分；並列同值同帶；按本次上傳資料內同 SKU 排名，篩選範圍不同時結果會不同）。`銷量存貨分類`：以店舖周轉日數（`Shop Stock Qty (CM)` ÷ 生效月銷 × 30.5）與三條 UI 可調門檻判定——高銷且周轉 < 缺貨線（預設 7 日，可調 1–14）→ `高銷缺貨`；低銷且周轉 ≥ 積壓線（預設 30 日，可調 15–90）且庫存 ≥ 積壓保底件數（預設 2 件，可調 1–100）→ `低銷積壓`；零銷且庫存 ≥ 保底件數 → `零銷積壓`；其餘 → `正常`（邊界：缺貨用「低於」、積壓用「不少於」）。兩欄與調貨 14 日線及 Safety 基準天數**互相獨立**，不受任何開關影響恆輸出；零銷有存但未達保底件數的列歸正常，仍由「店舖問題 SKU」的 Past 90 Days 0 Sales 轉 ND 提示涵蓋
    - **銷量再平衡（UI 勾選，預設關閉）** — 針對「店舖銷量高但缺貨、銷量低或 0 銷售卻存著大量存貨」場景：需求方在原判定之外**增列**`高銷缺貨` 列——豁免所屬 Nature 池加總 TurnDay 門檻（本通道存在目的），但仍須 RP Type＝RF、補到 14 日需求 > 0、D001 < 門檻且同 SKU 有可轉出量；積壓列（低銷／零銷積壓）經既有轉出判定提供來源（轉出量公式與池級歸零不變——需求方擴大後更多 SKU 進入調貨，健康池內積壓列自動入事件表）。**跟隨單向／雙向框架**：單向時銷量需求方仍限 Tourist 列、轉出池仍限 Mix／Non Tourist；雙向時兩端放寬至任何 Nature。自我調貨／同 Nature／同OM 守衛與 ND 不作需求方一律不放寬；新事件列自動流入 Safety Review、店舖問題 SKU、Buyer 統計與簡易調貨明細；stats 另記 `sales_need_rows`（僅由本通道新增的需求列數）；開啟時指標卡末尾另加銷量分類概況一排（高銷缺貨列數／SKU 數、積壓列數／積壓庫存件數；無第 5 排時該排為第 5 排）；未勾選時輸出欄位與數值與現行完全一致（新增的兩個銷量顯示欄除外）。只適用於本模式
 2. **Review 基準** — `Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 該列 Nature 的基準天數)`（無銷售列為 0）；基準天數按 Nature 於 UI 分別設定（預設 Tourist 10 / Mix 9 / Non Tourist 7，可調 7–10），與調貨觸發門檻及 14 日調貨線**完全無關** — 改變基準天數不會影響任何調貨欄位（`調入需求量 (補到14日)` / `實際調入量` / `調入缺口` / `轉出量` / `可轉出貨量` / `調貨後庫存` / `調貨後 TurnDay` 及其同OM變體）；RAW 與主表另逐列顯示 `Safety 基準天數` 供稽核
3. **事件列與 Review**：
   - `需要調入`（需要調貨=是 的列；單向只出現在 Tourist-RF，雙向任何 Nature 的 RF，rp 維度任何 Nature 的 RF）：現有 Safety Stock (現時) < 所需量 → `Safety 設定不足`；否則 `設定正常—缺貨非設定因素`
    - `實際轉出`／`可轉出未使用`（已標示調貨 SKU 的有貨列——單向為 Mix / Non Tourist 列，雙向含 Tourist 列，ND 列亦可為來源——轉出量 > 0 或可轉出貨量 > 0）：現有設定 > 生效基準（所需量按下調補底後的值，見下）→ `Safety 設定過高`；否則 `設定正常—過剩非設定因素`；等於邊界一律視為正常；未標示調貨的 SKU 不入 Review
    - **下調補底 3 件（SAP MOQ）** — Safety 1–2 件難以補貨而 I14 原檔無 MOQ 欄，故「設定過高」列的生效基準：所需量 ≥ 1 且現有設定 ≥ 3 件者取 `max(所需量, 3)`（補底不高於現值——現有 3 件而所需 1–2 件者補底後相等，改判設定正常，不出現調整量 0 的假動作列）；現有設定本身只有 1–2 件者維持原所需量（**不強制上調到 3**）；所需量 = 0（P90D 零銷售）的歸零建議屬退場，不受保底影響；「設定不足」列屬 TurnDay 驅動上調，一律照原所需量（含上調至 1–2 件），不受保底影響。建議值受保底影響（建議值 3 件 > 所需量 ≥ 1 件）時，店舖問題 SKU 的建議方法加註「為保障自動補貨，最低建議設定為 3 件（SAP MOQ：Safety 1–2 件難以補貨）」
    - `建議 Safety 設定值` = 不足列取所需量、過高列取生效基準（僅不足／過高列）；`建議 Safety 設定值 Turnday` = 建議值 ÷ (P90D 月均 ÷ 30)（1 位小數；月均 0 或非建議列留空；與來源「Turnday (P90D Qty)」及 Safety Stock Review 的 `Recommend Safety Stock Turnday` 同一準則）；`Safety 建議調整量 = 建議值 − 現有設定`（正=增加、負=減少）；`Safety 周轉所需量` 欄維持原所需量供稽核，保底只體現在建議值與調整量；店舖問題 SKU 的建議方法以「增加／減少 X 件」標明調整方向，並會顯示「建議周轉約 X 日」，受保底影響時另加註保底原因
4. **上下文欄位** — `調貨後庫存 = Shop Stock Qty (CM) + 實際調入量 − 轉出量`；`調貨後 TurnDay = 調貨後庫存 ÷ Shop Monthly Sold Qty (P90D) × 30.5`（月銷 0 留空；月銷為回補後值，實際採用值另存 `Effective Shop Monthly Sold Qty (P90D)` 稽核欄）；同OM變體另存「(同OM)」後綴欄。OM 限制只影響調貨分配與事件標籤（實際轉出／可轉出未使用），**Safety Review 與建議調整量兩變體完全相同**（不受調貨限制影響）
5. **OM 欄位** — 選填；來源檔案缺「OM」欄時「同OM調貨」退化為與不限OM相同（全部店舖同一群組）並列 warning；OM 空白列自成「空白」群組（大小寫不敏感）
6. **Shop Nature** — 固定保留三種；Other / 空白 / 大小寫差異一律正規化為 Non Tourist（映射列數列入 warning）；不做範圍篩選 — 調貨供需需要同時看到 Tourist 需求與 Mix/Non Tourist 來源
7. **輸入檢核** — 混合必要欄位嚴格檢核：`Buyer / Brand / SKU / Shop Nature / Site Code / Shop Stock Qty (CM) / Sold Qty (P90D) / Safety Stock (現時) 或 Adj. Safety Stock（兩名皆接受，語意相同：Safety Stock (現時) ＝ 來源檔案的 Adj. Safety Stock；報表內一律顯示 Safety Stock (現時)） / Shop Monthly Sold Qty (P90D)`，不要求未參與計算的 `Shop Stock Status`，缺任一即停止；`RP Type` 為選填欄位（缺失時 ND 排除規則無法套用、全部列按 RF 處理並退回 Shop Nature 維度，列 warning）；欄名前後空格自動正規化。`Shop Stock Qty (CM)` 必須為非負整數件數（小數、負數、非有限值即拒絕）；店舖銷售、月銷及 Safety 設定的非有限值即拒絕，負數銷售按 0 處理並列 warning。月銷空白／非數值／負數，以及月銷為 0 但 P90D 有正數銷售時，逐列以 `Sold Qty (P90D) ÷ 90 × 30.5` 回補並列 warning；D001 逐列以 Net → Stock 回補（兩者皆空白或非有限值視為 0，負 Net 值保留），Summary 顯示實際採用的有效值；Safety Stock (現時) 空白或非數值時，Review 視為 0 並列 warning；「Site Code × SKU」重複列、同店 Shop Nature 不一致、OM 全欄空白均列 warning（正常輸入應為一店×一SKU一列）
8. **RAW 稽核欄位** — 新增 `D001 Effective Stock Qty (CM)`（實際採用的 D001 值）與原始 D001 Stock，以便核查 fallback

輸出包含 **9 個工作表**：說明（首頁導讀——列出本次執行參數（分類維度／調貨門檻／D001 門檻／Safety 基準天數／雙向／ND 優先轉出／銷量分類門檻／銷量再平衡／參考日期）、核心邏輯（調貨段 14 日線、Review 段 Safety 基準天數、銷量帶與銷量存貨分類、Past 90 Days 0 Sales 轉 ND）與工作表導讀（每頁內容與建議留意的部分）＋實用提示；開啟 Excel 時預設顯示本頁）、RAW（按可讀性重排欄序——識別→品項屬性→庫存與銷售（含銷量帶／銷量存貨分類）→SKU 級判定→Review 結果→調貨 (不限OM)→調貨 (同OM)→其他原始欄；不顯示「Item_Shop」與所有含「Value」的金額欄；非事件列 Review 欄留空；雙向時另含「可轉出貨量 (Tourist)」）、Summary（SKU 級彙總，按所選分類維度分組——nature 三組與 Stock Checking 同格式同值（A–AC 契約欄序：各組加總庫存／加總月銷／TurnDay／涉及店舖數，店舖數為同 SKU 同組 Site Code 不重複計數，空白不計）、rp 兩組（RF／ND）、both 六組、om（動態 OM 名單）、nature_om（三 Nature × OM）、sales（高銷／中銷／低銷／零銷 四帶）、sales_nature（三 Nature × 四帶 12 組）：各組庫存/月銷加總、TurnDay、涉及店舖數、佔比、強制調貨提示、存貨偏重提示（門檻按維度切換：nature／rp／both 為庫存佔比 ≥40% 且差距 ≥20 個百分點，om 為 ≥25% 且差距 ≥12 個百分點，nature_om／sales_nature 為 ≥12% 且差距 ≥8 個百分點，sales 為 ≥30% 且差距 ≥15 個百分點），偏重提示欄與偏重分組的庫存佔比欄以醒目橘底加強顯示；以銷量／銷量＋Shop Nature 分類時，零銷組的「加總 - Shop Stock Qty (CM) %」大於 0%（即零銷組仍有庫存）另以醒目紅底標示——零銷售而仍有存貨，理論上全屬 Overstock，不設佔比門檻一律標示，同格與橘底重疊時以紅底優先；nature 雙向時末尾另加「由Tourist 店舖預計調出數量」欄）、調貨 Review Safety Stock (不限OM) 與 調貨 Review Safety Stock (同OM)（店舖×SKU 逐列主表，含 Site Code／OM／Shop Nature／RP Type、建議值 Turnday 欄與銷量帶／銷量存貨分類，按 Brand / SKU / 事件類型 / Site Code 排序；Safety Review 欄兩表相同）、店舖問題 SKU（每間店舖需行動列：Safety 設定不足／過高＋Past 90 Days 0 Sales 轉 ND 候選（M-2／M-1／CM-MTD／P90D 皆零銷售且有庫存——LLM 欄存在時須 LLM 亦有貨（M-2 無貨者不算 90 日真坐貨），距參考日期 90 天內新品、需要調貨列與 ND 列除外；重疊列保留原問題類型並加註）；按店舖分組、店內按嚴重度排序；主表以不限OM為準，另附 Supply Source、D001 Net Stock Qty (CM) 與三個同OM對照欄；建議方法以「增加／減少 X 件」標明調整方向並附建議值周轉日數，調入缺口與受保底 3 件影響時加註，缺口跟進按供貨來源分支 — Warehouse＋D001 有貨由 D001 補貨、Warehouse＋D001 無貨寫 D001缺貨、Vendor 貨向供應商追貨；參考日期由「📅 參考日期」輸入決定，預設昨日）、Review 摘要（指標卡——第 4 排為同OM調貨對照、雙向時另加第 5 排 Tourist 轉出量、銷量再平衡開啟時末尾另加銷量分類概況一排 + Safety Review × 分類維度交叉表（欄位按維度切換：nature 三組／rp 兩組／both 六組／om 動態 OM 名單／nature_om 三 Nature × OM／sales 四銷量帶／sales_nature 12 組）：列數 / SKU 數 / 建議調整量合計，含總計列；其下另加 **Safety 調整方向分類**（增加 / 減少 / 不變 × 列數 / SKU 數 / Safety 建議調整量合計，含總計列）與 **Safety 調整明細（SKU 級彙總）**：Brand / SKU / SKU Desc / Buyer / Review 列數 / 需增加店舖數 / 需減少店舖數 / 設定正常店舖數 / 現有 Safety 設定合計（調整列）/ 建議 Safety 設定合計（調整列）/ 淨調整量，按 Brand / SKU 排序；兩個 Safety 統計區塊與交叉表同範圍（事件類型非空的列），且不受 OM 限制、調貨方向與分類維度影響）；最後為 **銷量 × 存貨分類交叉表**（統計範圍為全部店舖×SKU 列，有別於 ①–④ 的事件列範圍：各分類 × Shop Nature 列數、總計列數／SKU 數／店舖數、庫存與 P90D 銷量合計，含總計列；無調貨事件時仍輸出）、簡易調貨明細 (不限OM) 與 簡易調貨明細 (同OM)（一列一筆「來源店舖 → 接收店舖」調貨：Brand / SKU / SKU Desc / Supply Site Code(調貨來源) / Supply Shop Name / Supply RP Type / Supply OM / 調貨數量 / Target Site Code(接收店舖) / Target Shop Name / Target RP Type / Target OM；RP Type 緊接對應 Shop Name，調貨數量置於接收欄前分隔 Supply 與 Target；調貨來源如「HB30:2; HB49:3」會拆成兩行；只收錄實際有調入的列）。

### P90D 0 Sales Review（轉貨模式）

由指定轉出店舖（0 Sales 且有庫存）轉貨至有銷售記錄的店舖；不分 OM 群組，轉貨數量不設上限：

1. **候選轉出店舖** — 讀取檔案後列出 Sold Qty (P90D) ≤ 0 且 Shop Stock Qty (CM) > 0 的店舖（Site Code｜Shop Name），由使用者勾選指定轉出店舖；未勾選不能執行。`Shop Stock Qty (LM)`／`(LLM)` 欄存在時另須大於 0（90 日有貨準則，v1.94.0：M-2／M-1 無貨＝期間剛調入／派貨，不算真坐貨，排除並列 warning）；`Launch Date` 欄存在時排除 90 天內新品（銷售尚未起步）
2. **MCH 篩選（執行前）** — 可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除任何分類即為排除該分類），被排除的分類不會轉出、亦不會作為接收店
3. **轉出** — 已選店舖中符合上述 0 Sales 準則（含 90 日有貨準則與新品除外）且有庫存的列，轉出數量為 Shop Stock Qty (CM) 全數
4. **接收** — 同 SKU、非轉出店舖、Sold Qty (P90D) > 0 的店舖，不論有無庫存；`RP Type` 欄存在時排除 RP Type＝ND 的店舖（ND 不再補貨，調入只會形成新的積壓，排除並列 warning；缺欄時不檢查）
5. **分配** — 同 SKU 的轉出總量：只有一間接收店時全數給該店；「不限」時有多間接收店按 Sold Qty (P90D) 銷售比例分配（最大餘數法取整數件，力求全數接收）；無接收店的 SKU 不轉出，列入未分配
5a. **接收店舖集中模式（預設「按件數自動集中」）** — 每個 SKU 的接收店數目按同 SKU 轉出總量決定：**3 件或以下集中 1 間、4–6 件 2 間**，**10–30 件最多 5 間**，之後每 30 件加 1 間（31–60 件 6 間、61–90 件 7 間），避免件數越多、店數線性膨脹；每間以 2–3 件為目標，**MCH2＝`0302 - MINIATURE` 每間 4 件（4 件或以下集中 1 間）**。只取 Sold Qty (P90D) 最高的店舖（同銷量以 Site Code 排序）；分配時每間先保底 2 件，餘量再按這批店舖的銷售比例分配（件數不足時均分），確保不出現只收 1 件的碎片（如 5 件→3＋2、10 件→3＋3＋2＋2）。集中後其餘有銷售店舖不獲該 SKU 的分配，以減少出貨分箱；可改為「不限」（全數有銷售店舖按比例分配）或固定「集中 1–2 間／3–4 間」
5b. **接收量上限（可選，預設不限；可與集中模式併用）** — 勾選「補到 14 日」封頂時，每間接收店最多接收其 14 日需求（Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0）；按銷售比例分配後超出上限的餘量，會在尚有需求的接收店之間重新分配，仍未派完者列未分配（狀態「接收店 14 日需求已滿（保留原店）」）
6. **轉貨單** — 同 SKU 內，轉出店依 Site Code、接收店依分配量由大至小依序配對，輸出「轉出店 → 接收店」行；另附 `Adj. MCH1` 與 `Supply Source`（供貨來源，取自來源檔；缺欄時留空）欄；**新增「轉出店 Sold Qty (P90D)」與「接收店 14 日需求 (件)」兩欄**（後者恆計算，供稽核 14 日需求基準）；欄位按分組著色：黃色＝轉出店與轉貨數量（轉貨數量加粗）、淺藍色＝接收店相關欄位，表頭附篩選
7. **資料粒度** — 「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與銷售），與調貨段同一準則（v1.94.0 起，過往為合併加總並列 warning）

輸出六個工作表：說明、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）。

### ND SKU with Stock Review（轉貨模式）

由指定轉出店舖（RP Type＝ND 且有庫存）轉貨至有銷售記錄的 RF 店舖；不分 OM 群組，轉貨數量不設上限。
判定與輸出結構與 P90D 0 Sales Review（轉貨模式）相同，只把轉出條件由「0 Sales」換成「RP Type＝ND」，並把接收店收窄為 RP Type＝RF：

1. **候選轉出店舖** — 讀取檔案後列出 RP Type＝ND 且 Shop Stock Qty (CM) > 0 的店舖（Site Code｜Shop Name），由使用者勾選指定轉出店舖；未勾選不能執行；候選清單另附「有銷售 ND SKU 數」＝該店 ND 列中 Sold Qty (P90D) > 0 的 SKU 數，供核對仍錄得銷售的轉出列（v1.94.0 新增）
2. **MCH 篩選（執行前）** — 可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除任何分類即為排除該分類），被排除的分類不會轉出、亦不會作為接收店
3. **轉出** — 已選店舖中 RP Type＝ND 且有庫存的列，轉出數量為 Shop Stock Qty (CM) 全數（不看銷售記錄，即使該列仍有銷售亦照轉；轉貨單「轉出店 Sold Qty (P90D)」欄列明該列銷量供核對，v1.94.0 新增；ND 模式不受 90 日有貨準則約束）
4. **接收** — 同 SKU、非轉出店舖、RP Type＝RF 且 Sold Qty (P90D) > 0 的店舖，不論有無庫存
5. **分配** — 同 SKU 的轉出總量：只有一間接收店時全數給該店；「不限」時有多間 RF 接收店按 Sold Qty (P90D) 銷售比例分配（最大餘數法取整數件，力求全數接收）；無接收店的 SKU 不轉出，列入未分配
6. **接收店舖集中模式（預設「按件數自動集中」）** — 每個 SKU 的接收店數目按同 SKU 轉出總量決定：**3 件或以下集中 1 間、4–6 件 2 間**，**10–30 件最多 5 間**，之後每 30 件加 1 間（31–60 件 6 間、61–90 件 7 間）；每間以 2–3 件為目標，**MCH2＝`0302 - MINIATURE` 每間 4 件（4 件或以下集中 1 間）**。只取 Sold Qty (P90D) 最高的 RF 店舖（同銷量以 Site Code 排序）；分配時每間先保底 2 件，餘量再按這批店舖的銷售比例分配（件數不足時均分），確保不出現只收 1 件的碎片。集中後其餘有銷售店舖不獲該 SKU 的分配，以減少出貨分箱；可改為「不限」（全數有銷售 RF 店舖按比例分配）或固定「集中 1–2 間／3–4 間」
6a. **接收量上限（可選，預設不限；可與集中模式併用）** — 勾選「補到 14 日」封頂時，每間接收店最多接收其 14 日需求（Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0）；按銷售比例分配後超出上限的餘量，會在尚有需求的接收店之間重新分配，仍未派完者列未分配（狀態「接收店 14 日需求已滿（保留原店）」）
7. **RP Type 檢核** — 去除前後空格、大小寫不敏感比對 ND／RF；`RP Type` 為必要欄位，來源缺欄即停止計算；空白或其他非 RF／ND 的值一律不納入轉出與接收（列 warning）
8. **資料粒度** — 「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與銷售），與 P90D 模式及調貨段同一準則（v1.94.0 起，過往為合併加總並列 warning）

輸出六個工作表：說明（ND 模式措辭）、轉貨單（欄位按分組著色：黃色＝轉出店與轉貨數量、淺藍色＝接收店相關欄位；附 `Adj. MCH1` 與 `Supply Source` 欄）、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）。

### ND 清貨轉貨（同 OM）

參照「D 清貨轉貨／D2 清貨轉貨（ND 限定）」的邏輯新增：同樣由指定 ND 店舖清往 RF 缺貨店，但**只配同一個 OM 的店舖**，接收量按該店的 **Safety Stock 缺口**決定（不再是按銷售比例全數派完）。與 ND SKU with Stock Review（轉貨模式）的分別是「配給誰、派多少」的準則不同；輸入、步驟與六個工作表的結構相同：

1. **清貨範圍（UI 二選一，預設「只清無銷量 ND」）** — 「只清無銷量 ND」＝D2 清貨轉貨（ND 限定）邏輯：只轉 RP Type＝ND、`Sold Qty (P90D)` ≤ 0 且 `Shop Stock Qty (CM)` > 0 的列，有銷量的 ND 完全不動（即使積壓嚴重）；「全部 ND」＝D 清貨轉貨邏輯：ND 淨庫存 > 0 即全數轉出，無銷量者先清（來源類型「ND清貨轉出」）、有銷量者隨後照轉（來源類型「ND轉出」）
2. **缺貨判定口徑（A2，UI 勾選，預設開）** — 接收需求與「幾乎無貨」判定改用 **總庫存 = `Shop Stock Qty (CM)` + `Shop On Order PO Qty (CM)` + `Shop Pending Receive`**，避免向已在補貨途中的店重複補貨；來源檔沒有在途欄時總庫存＝淨庫存並列 warning（等同只用 `Shop Stock Qty (CM)`）。取消勾選則只看淨庫存
3. **Shop Nature 限制（A4，選填）** — 兩個與整體 Shop Nature 篩選分開的控制：
   - **不作來源的 Shop Nature**（多選，預設不選）— 只影響來源側：被選的 Nature 即使有庫存亦不轉出（最常用是 Tourist 遊客店只收不出，對應 B2a／E1），但仍可作為接收店；被排除的列數與件數見 warning
   - **接收優先次序 Tourist → Mix → Non Tourist**（勾選，預設關）— 只在「緊急缺貨」「潛在缺貨」同級之內生效（對應 E1b「先補遊客區」），同 Nature 仍按 `Sold Qty (P90D)` 降序；關閉時一律按銷量降序
4. **候選轉出店舖** — 讀取檔案後列出 RP Type＝ND 且有庫存的店舖（Site Code｜Shop Name），由使用者勾選；未勾選不能執行。候選清單附「ND SKU 數」「無銷量 ND SKU 數」「有銷量 ND SKU 數」「可轉出庫存 (件)」，供核對清貨範圍（切換清貨範圍時候選清單即時重算）；開啟 A1 時另列出 RF 過剩店舖，並多一欄「RF 過剩 SKU 數」；被 A4 排除的 Nature 不計入候選清單
5. **MCH 篩選（執行前）** — 可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除即為排除），被排除的分類不會轉出、亦不會作為接收店
6. **接收（需求方）** — 同 SKU、非轉出店舖、**同一個 OM**、RP Type＝RF，且有以下兩級缺口（以**總（或淨）庫存**判斷，口徑見第 2 點）：
   - **緊急缺貨（優先 1）** — 總（或淨）庫存 = 0 且有銷量 → 需求 = `max(Safety Stock, 2)`
   - **潛在缺貨（優先 2）** — 總（或淨）庫存 < Safety Stock → 需求 = `Safety Stock − 總（或淨）庫存`
   - 排序：緊急先於潛在；同級按第 3 點的 Nature 優先（開啟時）或 `Sold Qty (P90D)` 降序，再按 Site Code 升序
   - `OM` 欄空白自成「空白」組（大小寫不敏感、去前後空格）；來源檔沒有 `OM` 欄時全部店舖視為同一組並列 warning（等同不限 OM）
7. **RF 過剩作來源（A1，UI 勾選，預設關，只在「全部 ND」時有效）** — 已選店舖中的 RF 店若總庫存 > Safety 亦可出貨：可轉量 = `min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)`（來源類型「RF過剩轉出」）；同組（SKU × OM）銷量最高的 RF 店受保護，同組銷量全部相同或全為 0 時保護失效；「只清無銷量 ND」模式下自動停用（RF 只收不出）；A4 的 Nature 排除同樣套用於 RF 來源
8. **配對** — 逐個來源清貨（無銷量 ND 先、有銷量 ND 後、RF 過剩最後，同級按 Site Code），把該來源的貨按接收店優先次序填滿，再處理下一個來源；ND 轉出量為 `Shop Stock Qty (CM)` 全數，RF 轉出量按第 7 點的 B 規則上限，兩者均只受接收需求限制
9. **每個來源的接收店數（UI 三選一，預設不限）** — 對應 D2 的「接收店數」參數：不限（每間最多收其需求）／最多 2 間（貨集中但可能清不完）／最多 2 間（優化版，見下一點）
10. **優化版接收上限（A3）** — 選「最多 2 間（優化版）」後可再設：
    - **倍數** 1×／1.5×／2×（預設 2×）：每間接收店上限 = `需求 × 倍數`（1.5× 遇 0.5 件向上取整，如需求 5 → 8 件）
    - **最少 3 件**（勾選，預設關）：上限改為 `max(需求 × 倍數, 3)`，Safety 很小的店舖也可一次收 3 件，減少只收 1–2 件（E 家族口徑）
    - 兩者只在優化版生效；「不限」「最多 2 間」一律以需求為上限
11. **合併轉貨單（A5，UI 勾選，預設關）** — 勾選後另出一張「合併轉貨單」工作表：同一接收店、同一 SKU 的多條來源線合併成一行，`轉出明細（Site Code:件）` 以「HA301:2；HA303:3」列出各來源與件數，並附 `轉出店數`；主表「轉貨單」仍保留逐個來源的明細，兩表數量合計相同
12. **避免來源剩 1 件（只適用 ND 來源）** — 某來源轉出後只剩 1 件時，先試多轉 1 件（全數轉出）；若接收店已無缺口，則少轉 1 件（保留 2 件）並列 warning
13. **檢核** — `RP Type`、`Adj. Safety Stock`（Safety Stock (現時)）為必要欄位，缺欄即停止；`Shop On Order PO Qty (CM)` 與 `Shop Pending Receive` 為選填（缺欄時 A2 自動退回淨庫存）；非 RF／ND 的值一律不納入轉出與接收（列 warning）；「Site Code × SKU」重複列一律停止計算

輸出六個工作表（勾選 A5 時另加「合併轉貨單」共七個）：說明（列出清貨範圍、A1／A2／A3／A4 設定、缺貨判定口徑與本次結果）、轉貨單（欄位按分組著色：黃色＝轉出店與轉貨數量、淺藍色＝接收店相關欄位；含 `來源類型`、`接收類型`、`轉出店總庫存 (件)`、`轉出店可轉出量 (件)`、`接收店 Safety Stock (現時)`、`接收店總庫存 (件)`、`接收店需求 (件)`、`接收後庫存 (件)`、`接收後需求餘額 (件)`）、轉出店舖彙總、接收店舖彙總（另附需求合計與需求餘額）、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）。

### 強制清貨（全 SKU）

對應 KiLo 30 模式文件的 **E 家族「強制清貨清單」**：退倉、換季、轉陳列時，把指定店舖的貨**全數清走**，不只看 ND、也不看銷量。**清單就是上載的整份 I14 檔**（每個 `Site Code × SKU` 一列），不需要額外的 `ALL` 欄或清單檔：

1. **配對範圍（UI 二選一，預設同一個 OM）** — 「同一個 OM」：只有與來源同一個 OM 的 RF 店可接收（避免跨區長途調貨）；「跨 OM」：不限 OM，全港 RF 店都可接收（清貨最徹底，但需先確認物流安排）
2. **指定清貨店舖** — 候選清單列出所有有庫存的店舖（不分 RP Type；顯示 `RP Type`＝ND／RF、SKU 數、無銷量 SKU 數、可轉出件數），由使用者勾選；未勾選不能執行
3. **MCH 篩選（執行前）** — 可排除 `Adj. MCH1` 分類，被排除的分類不會清出、亦不會作為接收店
4. **來源（清貨方）** — 已選店舖、有庫存、RP Type＝ND 或 RF：
   - **ND**：`Shop Stock Qty (CM)` 全數清出，**不看 `Sold Qty (P90D)`**（無銷量者先清，有銷量者隨後，來源類型分別為「強制清貨（無銷量）」／「強制清貨（有銷量）」）
   - **RF**：只出「`Shop Stock Qty (CM)` − `Adj. Safety Stock`」以上部分，保留其 Safety 水平（Safety 空白視為 0，即全清；來源類型「RF保留Safety」）
   - RP Type 空白或其他值不納入（列 warning）
5. **接收（收貨方）** — RP Type＝RF、非清貨店舖、未達接收上限；**不必有 Safety 缺口**，即已有庫存的店也可收貨
6. **接收上限（固定）** — 每間接收店上限 = **`max(Safety Stock × 2, 3)` 件**（E 家族口徑），已收數量會扣減剩餘容量
7. **接收次序** — ① 無貨優先（總庫存 = 0 且有銷量）→ ② 低於 Safety → ③ 容量內接收；同級按 `Sold Qty (P90D)` 降序，再按 Site Code
8. **缺口口徑** — 以**總庫存**（`Shop Stock Qty (CM)` + `Shop On Order PO Qty (CM)` + `Shop Pending Receive`）判斷「無貨」與「低於 Safety」，避免向已在補貨途中的店重複推貨；缺在途欄時總庫存＝淨庫存並列 warning
9. **配對** — 逐個來源清貨（ND 無銷量 → ND 有銷量 → RF），把該來源的貨按接收次序填入有空位的店舖，再處理下一個來源
10. **檢核** — `RP Type`、`Adj. Safety Stock` 為必要欄位；「Site Code × SKU」重複列一律停止計算；清不完的貨留在原店，列於「SKU 轉貨彙總」的未分配量

輸出六個工作表：說明（列出模式用途、清貨清單、配對範圍、來源與接收規則、接收上限與本次結果）、轉貨單（欄位與 ND 清貨轉貨相同；黃色＝轉出店與轉貨數量、淺藍色＝接收店相關欄位）、轉出店舖彙總、接收店舖彙總（另附需求合計與需求餘額）、SKU 轉貨彙總（狀態為「已全數分配」／「無可接收店舖（保留原店）」／「接收容量已滿（保留原店）」）、MCH1 分類彙總（按 Adj. MCH1；無 RAW）。

與「ND 清貨轉貨（同 OM）」的分別：

| 環節 | ND 清貨轉貨（同 OM） | 強制清貨（全 SKU） |
| --- | --- | --- |
| 來源 RP Type | 只限 ND | 不限（ND 全清；RF 保留 Safety） |
| 銷售條件 | 可選只清無銷量 | 不看銷量，一律清出 |
| 接收店需求 | 必須有 Safety 缺口 | 不必有缺口，只受上限限制 |
| 接收上限 | 需求（優化版 ×2） | `max(Safety × 2, 3)` 件 |
| 配對範圍 | 只配同一個 OM | 可切換同 OM／跨 OM |

### Safety Stock 月度變化分析

追蹤店舖每月 Safety Stock 原始值變化對生意的影響（主鍵 `Site Code × SKU × YEAR-MONTH`，相容多店舖檔案）：

1. **YEAR-MONTH** — 由 `YEAR × 100 ＋ MONTH` 排序；`MONTH` 須為 1–12 整數，無效列略過並列警告；至少需 2 個月份方可作環比
2. **月化** — 除上載當月外，其餘月份的 `CM - MTD` 已是足月實績；最新月份按數據截止日月化（係數＝當月總日數 ÷ 截止日日號，僅套用於 `Sold Qty (CM - MTD)` 與 `Net Sales (CM - MTD)` 兩欄；`Shop Stock Qty (CM)` 與 `Adj. Safety Stock` 為快照不月化）
3. **Safety Stock Qty 變化** — 只看原始值增減：`Safety Stock Qty 變化量＝本月 Adj. Safety Stock − 上月`（正數為增加、負數為減少、零為不變，不作建議值計算）
4. **RP Type 轉變** — 記錄上月→本月（如 `RF→ND`）；Sold Qty／Net Sales 變化量以月化基準計算，變化率＝變化量 ÷ 上月絕對值（上月為 0 留空）
5. **維度樞紐（三段式）** — `Adj. MCH1`、`Adj. SST`、`MCH1×SST`、`Site Code`；四項指標全稱：Sold Qty／Net Sales／Net Stock Qty（店舖存貨 `Shop Stock Qty (CM)` 合計）／Safety Stock Qty；四項指標區塊左右並排（每區塊各含項目、各月與全部合計欄），每段一列一維度、總計列置段末：每月合計 → 月環比% → 月環比絕對值；表尾另附 RF→ND SKU數／ND→RF SKU數 兩個分月份區塊（當月發生轉變的不重複 SKU 數，按轉變的「本月」歸月；全部合計為整個期間）
6. **生意視角（三項）** — RP轉變生意對比（按 RP Type 轉變 × 本月分組，隔離 RF→ND 群組與持續群組的生意變化）／店舖精簡成效（每店每月 RF／ND／總 SKU 數、淨精簡數、被精簡生意基數與留存 RF 組對比）／轉變前後追蹤(T0)（RF→ND 與 ND→RF 事件以轉變本月為 T0 的 T-1／T0／T+1 對比與去化狀態）；RF 代表執行自動補貨，ND 代表不執行自動補貨

輸出包含 **12 個工作表**：說明（首頁導讀：月化邏輯＋本次執行參數＋工作表導讀；開啟 Excel 時預設顯示本頁）、SKU月度變化（每組相鄰月份環比事件）、By Adj. MCH1、By Adj. SST、By MCH1×SST、By Shop、RP Type 變化（RP Type 轉變 × 月份配對 事件數／SKU數，重點為 RF→ND 與 ND→RF）、RP轉變生意對比、店舖精簡成效、轉變前後追蹤(T0)、月度摘要（指標卡含 RF→ND／ND→RF 一排＋每月合計）、RAW（含 YEAR-MONTH 與月化估算欄）。

### Forecast Review（SKU 級建議訂貨量）

以 **SKU 級**計算建議訂貨量（v2 加權混合需求模型；第二維度防缺貨），另附**店舖覆蓋檢視**確保店舖不斷貨：

1. **缺貨還原（取代式，逐列；只限 RF 列）** — M-2／M-1／CM 期缺貨（該期庫存 ≤ 0）且月均基準 > 0 的列，取該期實績與該店月均基準（Shop Monthly Sold Qty (P90D)，缺欄時以 Sold Qty (P90D) ÷ 90 × 30.5 換算並列 warning）孰高；還原上限為該店月均，不疊加；CM 期先月化再還原。ND 列不還原；`Shop Stock Qty (M-2)`／`(M-1)` 為選填（M-2 缺欄但有 `Shop Stock Qty (LLM)` 時以 LLM 代理 M-2 期還原；M-1 缺欄但有 `Shop Stock Qty (LM)` 時以 LM 代理；兩期欄皆缺則該期還原略過；均列 warning）
2. **開賣日折算（SKU 級）** — 最早 Launch Date 落在 M-2／M-1 時，按期內有效日數折算為整月規模（`factor = 期間日數 ÷ max(開賣後日數, 7)`），先折算後才與月均基準取孰高還原（避免還原後再乘折算因子重複放大）；落在本月時 MTD 月化以開賣後有效日數為分母（最少 7 日）。無 Launch Date 或無效 MTD 日期時不折算
3. **情境（SKU 級聚合後計算）** — MTD 月化＝Sold Qty (CM - MTD) ÷ 有效日數 × 當月日數；MTD 調整月化＝按已過日數把 MTD 月化與月均基準混合（`r = MTD 日數 ÷ 當月日數`；MTD 日期無效時退回 max(M-1, 月均基準)並列 warning）；標準情境＝月均基準 × 權重 ＋ M-1 折算後 × 權重 ＋ MTD 調整月化 × 權重（預設 0.4／0.3／0.3，自動正規化）；保守情境＝月均基準（只作參考欄，不用於訂量）；樂觀情境＝max(M-1 折算後, MTD 調整月化) × (1 ＋ 衰減係數（預設 0.8）× 趨勢增速) 且不低於標準，趨勢增速 `g = max(0, M-1 ÷ M-2 − 1)` 設上限（預設 1.0 倍，可調 0.2–3.0）
4. **爆升分類（SKU 級；輸入為還原＋折算後數值）** — 新起量（M-2＋M-1 合計 ≤ 新起量基數（預設 10 件）且近期有量）／加速中（M-1 ≥ 加速倍數（預設 1.15）× M-2 且 MTD 月化 ≥ 加速倍數 × M-1）／爆升（max(M-1, MTD 月化) ÷ max(M-2, 基數) ≥ 爆升倍數（預設 1.5））用樂觀情境；其餘平穩用標準情境；月預估為採用情境無條件捨去取整
5. **位置分流** — Warehouse 貨＝店舖庫存合計＋D001 庫存 (Net)＋D001 PO＋在途；Vendor 貨＝店舖庫存合計＋Shop PO 合計＋在途（在途＝Shop Pending Receive (±7 days)，實檔別名相容；缺欄計 0 並列 warning）。Supply Source 缺欄全視 Warehouse，RP Type 缺欄全視 RF；同 SKU 多個 Supply Source 以眾數為準並列 warning
6. **建議訂量** — 目標覆蓋量：平穩類＝ceil(月預估 ÷ 30.5 × 目標天數（預設 30 日）)；爆升類（新起量／加速中／爆升）＝ceil(月預估 × 爆升目標覆蓋月數（預設 2.0 個月，可調 0.5–6.0）)；缺口＝max(0, 目標覆蓋量 − 位置）；上限空間＝max(0, ceil(月預估 × 上限月數（預設 2.0 個月）) − 位置）；建議訂量＝min(缺口, 上限空間）；缺口大於上限空間時狀態標「建議訂貨（已封頂）」；全 ND 的 SKU 建議訂量為 0（狀態「ND 不建議訂貨」）。建議訂貨：Warehouse（D001）貨由 D001 向 Vendor 下單補貨（D001 PO）；Vendor 貨由店舖向供應商下單（Shop PO）
7. **店舖覆蓋（範圍：建議訂量＞0 的 SKU，每店一列；只收錄 RF 店舖）** — 店舖日銷＝MTD ÷ 有效日數（無 MTD 銷售時退回 Sold Qty (P90D) ÷ 90，皆 0 則可用日數留空）；可用日數＝(店舖庫存＋該店在途) ÷ 店舖日銷（1 位小數）；風險旗：已缺貨（庫存 0）／≤7日／≤目標天數／足夠；按 SKU＋風險＋日數排序。主表另計缺貨風險店數（可用日數 ≤7 日）／現已缺貨店數／鋪貨店數——三者只計 RF 店舖；ND 店已停補貨、庫存為 0 屬正常，不計入統計亦不納入覆蓋表
8. **輸入檢核** — 共用必要欄位另加本模式嚴格欄（Site Code／三期銷售／P90D／店舖庫存 CM，缺任一即停止）；`Shop Stock Qty (M-2)`／`(M-1)`、D001 PO／Shop PO／在途欄為選填（缺欄計 0、略過該期還原、以 `Shop Stock Qty (LLM)` 代理 M-2 或以 `Shop Stock Qty (LM)` 代理 M-1，並列 warning）；負銷售按 0、負數或非數值庫存按 0（列 warning，不拒絕）

輸出包含 **6 個工作表**：說明（首頁導讀＋本次參數照錄，含 v2 權重與趨勢上限；開啟 Excel 時預設顯示本頁）、Forecast 主表（SKU 級，含 MTD 調整月化與趨勢增速欄；建議訂量欄醒目底色；按 Buyer／Brand／SKU 排序）、店舖覆蓋、按 Buyer 彙總（建議訂量合計分 D001 PO／Shop PO 兩欄）、RAW（重排欄序，不顯示 Item_Shop 與 Value 金額欄；含還原值欄與逐列訊號欄）與 Forecast 摘要（指標卡 8 項＋按 Buyer 表）。

### RAW 明細轉化

純粹把來源 By SKUxShop 轉化為 RAW 明細，不作任何 OOS／Overstock／P90D 0 Sales 等統計或判定，亦不篩選列。分兩個變體，計算與清理規則完全相同，只差在 Value 欄：

1. **保留欄位** — 保留來源檔案全部欄位（欄序依可讀性重排），並另加 **SKU Desc** 與 **Shop Name**（由 Item_Shop 以 Site Code 解析；原 I14 沒有獨立的品項描述與店舖名稱欄位）
2. **清理** — 與其他模式一致，剔除合計列（Total／Applied filters）與 117 - Marketing 行；SKU 統一為文字格式
3. **篩選** — 只沿用側邊欄 Shop Nature 篩選（預設全選，即不篩選）
4. **兩個變體** — `RAW 明細轉化` 保留全部欄位；`RAW 明細轉化 (不含 Value)` 刪除所有欄名含「Value」的欄位（金額欄，例如 Shop Stock Value (LM)／(CM)、Excess Stock Value）。判定為大小寫敏感的「含 Value」字串比對，與其他模式 RAW 隱藏金額欄的規則一致，故 `Valuation Class` 不會被刪除；來源檔沒有此類欄位時列 warning
5. 輸出：單一工作表 **RAW**（不含說明、統計或摘要工作表）

## Excel 輸出結構

| 工作表 | 說明 |
|--------|------|
| 說明 | 首頁導讀（混合模式、Safety Stock Review、Stock Checking 與 Forecast Review）— 列出本次執行參數、講解模式核心邏輯（如調貨段 14 日線／Review 段 Safety 基準／銷量帶與銷量存貨分類／0 Sales 轉 ND），並逐頁說明各工作表內容與建議留意的部分（其他模式開啟 Excel 時預設顯示本頁）；店舖精簡SKU模式的「說明」則按本檔實際結果列出 SCT建議 情況表（16／4 種，含各情況 SKU 數）、三個值的分佈、Top N% 與顏色說明（該模式開啟時仍預設顯示 `Export`）|
| RAW | 完整明細資料（含所有原始及計算欄位；Stock Checking 與混合模式另重排欄序，不顯示 Item_Shop 與 Value 金額欄） |
| Export | 店舖精簡SKU模式 — 店舖×SKU 明細（已刪除含 Value 的欄位；來源欄位＋SKU Desc／Shop Name（由 Item_Shop 解析）＋`Net Sales (P{N}D)`（緊接 Sold Qty (P90D)，＝三個月 Net Sales 相加、容許退貨抵銷同品項其他月份銷貨，總和下限為 0）＋八個固定欄位：過去90日有無賣過／過去90日有無存貨／是否該店的Top N%（件數）／是否該店的Top N%（金額）／該店 件數 vs 該店 金額 Top N%／SCT建議／Shop 回覆新的NDRF／如果RF的Safety Qty；依 Brand／SKU 排序，固定欄位排最後，凍結 F2；N＝執行時所選的 70 或 80，三個月欄缺失時只加件數判定）；指定店舖變體只含該店列，不設原模式的店舖判定，另加 `Net Sales (P{N}D)` 及四欄判定：`是否{店舖}的Top N%（件數）`／`是否同Shop Nature的Top N%（件數）`／`是否{店舖}的Top N%（金額）`／`是否同Shop Nature的Top N%（金額）`，再加兩欄對比：`{店舖} vs 同Nature Top N%（件數）`／`（金額）`（值為兩者皆是／僅店舖／僅同Nature／兩者皆非；三個月欄缺失時只加件數兩欄及件數對比） |
| Summary | 店舖精簡SKU模式 — 以 `Adj. MCH1` 為列逐個維度統計 SKU 數（含總計；零值留空）：① × `Item Status`（原版面，固定於 A3／A4）② `Item Status × RP Type`（每個狀態再分 RF／ND，另有其他值時加「其他」）③ × `RP Type`（RF／ND／其他，比對忽略大小寫）④ × 四個 Top N% 判定欄（店舖件數／同Nature件數／店舖金額／同Nature金額，欄名取實際輸出欄故 70%／80% 與店舖代號自動跟隨）⑤ 四個 `RF／ND × Top N%` 四象限（店舖件數／同Nature件數／店舖金額／同Nature金額各一個，欄為 RF-Top／RF-非Top／ND-Top／ND-非Top；非Top 含「否」及未判定）；`SCT建議` 有值時另加三個區塊——⑥ × `SCT建議`（欄名按建議值填色：首選RF 綠／次選RF 黃／建議RF 橙）⑦ `SCT建議 × Item Status`（列＝各建議值，連「（留空）」一行，列名按值填色）⑧ `SCT建議 × RP Type`（同上）；來源缺該欄時自動略過；每個計數區塊之後緊接同一區塊的「佔比 - SKU：…」版本（欄名與版面相同，數值為佔該區塊總計的百分比，格式 0.0%，合計 100.0%）；指定店舖變體只計該店 SKU；A1／A2 為標題與本次輸出概況，每格加框線、數值置中、總計列加粗，表頭按分類填色（是／RF 綠、Discontinued／ND 淡紅、否／非Top 灰、SCT建議 用其分類色；計數區塊藍底、佔比區塊灰底），欄寬按內容自動調整、A 欄凍結 |
| 店舖問題 SKU | 每間店舖需行動列（問題＋建議方法；Stock Checking／Safety Stock Review／混合模式；Safety Stock Review 與混合模式的建議方法附建議值周轉日數，建議值受最低 3 件保底影響時另加註保底原因；Stock Checking 與 Safety Stock Review 表末另附「銷量帶」「銷量存貨分類」兩欄） |
| Shop Stock Status | 採購人員 x 品牌之庫存異常交叉統計表 |
| By Shop | 各店舖層級之彙總分析 |
| Block 數統計 | P90D 0 Sales Review(Shop回覆) — 按 SKU 彙總店舖已安排退貨的件數（出現店舖數／行數／Shop Blocked Qty (CM) 總數／待退後 Shop Stock Qty (CM) 總數／全數待退店舖數）；只計 P90D 0 Sales 且待退件數大於 0 的列，包括待退後 CM 為 0（全數待退）而被主表剔除的列；來源缺欄或無待退列時不輸出此工作表 |
| SUMMARY | 分類統計 — ① Safety Qty Change 分類（增加/減少/不變）與 ② ND 建議分類，另附 ③ Safety Qty Change 分類 × 分類維度交叉表（列數／SKU 數／Safety Qty Change 合計，含總計列；分組按所選分類維度切換）、④ 指定總量分配逐 SKU 對帳（僅有指定 SKU 時）、⑤ 影響範圍統計（多少個 Brand／Buyer／店舖有 ND 退場／Safety 設定不足／Safety 設定過高），以及兩張「店舖問題 SKU」的樞紐分析表：⑥ Buyer＞Brand（黃底小計，可收合）、⑦ Site Code／Shop Name（表頭可篩選），欄為 問題類型 × 行數／加總 - Safety Qty Change（Safety Stock Review） |
| 分析摘要 | 儀表板 — 關鍵指標總覽 |
| Summary | SKU 級調貨彙總 — 庫存/月銷加總、TurnDay、涉及店舖數、佔比、調貨提示、存貨偏重提示（門檻按維度切換：nature／rp／both 為分組庫存佔比 ≥40% 且較銷量佔比高 ≥20 個百分點，om 為 ≥25% 且差距 ≥12 個百分點，nature_om／sales_nature 為 ≥12% 且差距 ≥8 個百分點，sales 為 ≥30% 且差距 ≥15 個百分點；店舖數為同 SKU 同組 Site Code 不重複計數，空白不計；混合模式按所選分類維度分組——nature 三組／rp 兩組 RF／ND／both 六組／om 動態 OM 名單／nature_om 三 Nature × OM／sales 四銷量帶／sales_nature 三 Nature × 四帶 12 組；Stock Checking 與混合模式的 Summary 均以醒目橘底加強顯示偏重提示與偏重分組的庫存佔比欄；混合模式另於以銷量／銷量＋Shop Nature 分類時以醒目紅底標示零銷組庫存佔比大於 0% 的儲存格（零銷售而仍有存貨，理論上全屬 Overstock））（Stock Checking 及混合模式均按所選分類維度分組——Stock Checking 於 v1.37.0 起支援七選一維度，調貨計算不隨維度改變） |
| 調貨分析摘要 | 調貨 Dashboard — 需求/調入/轉出/缺口（Stock Checking） |
| 調貨 Review Safety Stock (不限OM)／(同OM) | 店舖×SKU Review 主表兩版（僅混合模式）— 需要調入／實際轉出／可轉出未使用事件列，按 Nature 的 Safety 基準天數（預設 7 / 9 / 10）Review 與建議調整量，逐列含「Safety 基準天數」「Safety 周轉所需量」「建議 Safety 設定值 Turnday」及 RP Type、銷量帶、銷量存貨分類；同OM版來源店須與需求店同 OM |
| Review 摘要 | 混合模式 — 指標卡（第 4 排為同OM調貨對照；第 5 排為轉出來源對照——雙向調貨時含 Tourist 轉出量兩卡，「ND 優先轉出」開啟且 ND 店舖有實際轉出時另加「ND 來源轉出量」／「ND 來源轉出量 (同OM)」兩卡，該排 2–4 卡；「銷量再平衡」開啟時末尾另加銷量分類概況一排 4 卡）+ Safety Review × 分類維度交叉表（欄位按維度切換：nature 三組／rp 兩組／both 六組／om 動態 OM 名單／nature_om 三 Nature × OM／sales 四銷量帶／sales_nature 三 Nature × 四帶 12 組；列數 / SKU 數 / 建議調整量合計，含總計列）+ Safety 調整方向分類（增加 / 減少 / 不變 × 列數 / SKU 數 / Safety 建議調整量合計，含總計列）+ Safety 調整明細（SKU 級彙總：Review 列數 / 需增加店舖數 / 需減少店舖數 / 設定正常店舖數 / 現有與建議 Safety 設定合計（調整列）/ 淨調整量）＋ 銷量 × 存貨分類交叉表（統計範圍為全部店舖×SKU 列：各分類 × Shop Nature 列數、總計列數／SKU 數／店舖數、庫存與 P90D 銷量合計，含總計列；無調貨事件時仍輸出）；①–④ 同範圍（事件類型非空的列），不受 OM 限制影響 |
| 簡易調貨明細 (不限OM)／(同OM) | 混合模式 — 一列一筆「來源店舖 → 接收店舖」調貨（Brand / SKU / SKU Desc / Supply Site Code(調貨來源) / Supply Shop Name / Supply RP Type / Supply OM / 調貨數量 / Target Site Code(接收店舖) / Target Shop Name / Target RP Type / Target OM）；來源如「HB30:2; HB49:3」拆成兩行；只收錄實際有調入的列；Streamlit 結果頁另有同名 tab（可切換兩版） |
| Forecast 主表 | Forecast Review — SKU 級建議訂貨主表（一 SKU 一列）：識別／三期銷售＋月化（還原及開賣折算後）／爆升分類／三情境＋MTD 調整月化＋趨勢增速＋採用月預估／位置分項與合計／目標覆蓋量／缺口／上限空間／建議訂量（醒目底色）／建議訂貨對象（D001 PO／Shop PO）／SKU 狀態／風險店數；按 Buyer／Brand／SKU 排序 |
| 店舖覆蓋 | Forecast Review — 有訂量 SKU 的每店可用日數與風險旗（按 SKU＋風險＋日數排序） |
| 按 Buyer 彙總 | Forecast Review — 各 Buyer 的建議訂量合計（分 D001 PO／Shop PO 兩欄） |
| Forecast 摘要 | Forecast Review Dashboard — 指標卡（SKU 數／爆升 SKU 數／建議總訂量／其中 D001 PO／其中 Shop PO／已封頂 SKU 數／ND 不訂 SKU 數／店舖覆蓋列數）＋按 Buyer 表 |
| SKU月度變化 | Safety Stock 月度變化分析 — 每組相鄰月份環比事件（上月／本月值＋變化量＋變化率；Safety Stock Qty 只看原始值；Sold Qty／Net Sales 以月化基準） |
| By Adj. MCH1／By Adj. SST／By MCH1×SST | Safety Stock 月度變化分析 — 三段式樞紐（每月合計／月環比%／月環比絕對值），四項指標全稱區塊左右並排，每區塊各含項目、各月與全部合計欄；每段一列一維度，總計列（粗體灰底）置段末；表尾另附 RF→ND SKU數／ND→RF SKU數 分月份區塊（全部合計為整個期間不重複 SKU） |
| By Shop | Safety Stock 月度變化分析 — 每間店舖每月合計＋環比變化＋RF→ND SKU數／ND→RF SKU數（當月發生轉變的不重複 SKU 數，按轉變的本月歸月） |
| RP Type 變化 | Safety Stock 月度變化分析 — 上半：RP Type 轉變 × 月份配對（事件數／SKU數）；下半：首尾月份對比明細（最早與最新月份皆有資料的組合，有轉變列置前；重點為 RF→ND 與 ND→RF；含最早／最新月份 Sold Qty 月化、Net Sales 月化與 Safety Stock Qty 值＋變化量，變化率以最早月份絕對值為分母，為 0 留空） |
| 月度摘要 | Safety Stock 月度變化分析 Dashboard — 指標卡（環比事件數／Safety Stock Qty 增加／減少／不變／淨變化量／SKU 數／店舖數／月份數／RF→ND 事件／ND→RF 事件／RF→ND SKU數／ND→RF SKU數）＋每月合計（全稱欄＋每月 RF→ND／ND→RF 事件數） |

## 跨專案共用規範（接收店集中規則）

兩個轉貨模式的「接收店開幾間、每間分幾件」已抽成獨立規範，可整份帶到其他調貨程式：

| 檔案 | 角色 |
|------|------|
| `TRANSFER_RULES_SPEC.md` | 規範本體：R1–R9 規則、pseudocode、不變量、參數表、邊界情況、跨專案接入方式 |
| `transfer_rules.py` | 零依賴參考實作（只用標準庫，不碰 pandas／Streamlit），可直接 import 或整檔複製 |
| `transfer_rules_golden.json` | 781 個驗收向量（輸入 → 期望輸出），任何語言都可用它驗證自己的實作 |
| `scripts/gen_transfer_rules_golden.py` | 由轉貨引擎重算向量並比對；`--check` 只驗不寫 |

```python
from transfer_rules import plan_allocation

result = plan_allocation(13, [("S02", 9, 0), ("S03", 7, 0), ("S04", 5, 0)], mode="auto")
result.lines          # (("S02", 5), ("S03", 4), ("S04", 4))
result.summary()      # auto：3 間接收店，已分配 13 件…（規則 v1.0／0bb5cf16）
```

本專案的 `modes/transfer_p90d.py` 已改為委派此模組（`_TRANSFER_POLICY` 只保留參數值），
避免同一套規則出現兩份實作。改規則時：只調數值 → 改 `transfer_rules.ReceiverPolicy`；
改公式 → 遞增 `RULES_VERSION`、更新規範文件、重跑向量產生器。
契約測試：`py -3.14 -m pytest tests/test_transfer_rules.py -q`（另會檢查規範文件的分檔表與程式一致）。

## 版本

查看 [VERSION.md](VERSION.md) 了解完整版本歷史。

## 技術棧

- **前端/框架**: Streamlit
- **資料處理**: Pandas, NumPy
- **Excel 產生**: OpenPyXL（安裝 lxml 時改用 lxml 寫出器加速存檔）
- **部署**: Docker, Streamlit Cloud
