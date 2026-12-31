# 版本記錄

## v1.127.12 (2026-12-31)

- 

## v1.127.11 (2026-12-22)

- 

## v1.127.10 (2026-12-21)

- 

## v1.127.9 (2026-12-18)

全系統介面外觀統一、防跳動穩定排版與高對比專業配色優化（純視覺與版面調整，所有計算邏輯與 Excel 輸出契約不變）：

- **消除頁面跳動** — 步驟 1（選擇分析模式）與步驟 2（上傳來源檔案）摺疊區改為穩定預設展開，消除執行分析或切換模式後首次點擊篩選／分頁時因 `expanded` 動態翻轉引致的整頁大幅跳動；全面移除按鈕、單選膠囊、情景卡與指標卡的 `translateY` 懸浮位移，並固定單選膠囊與分頁頁籤字重（`font-weight: 600`），避免點選時寬度變化擠壓換行
- **按鈕與選擇器尺寸統一** — 全域統一 `primary`、`secondary` 與下載按鈕高度（`min-height: 42px`）、內距與 `1.5px` 邊框（消除切換按鈕狀態時因內距不同造成的忽大忽小）；下拉選單、多選框、文字／數值／日期輸入框統一白底邊框、`40px` 高度與藍色焦點光環；模式選擇器分類膠囊與關鍵字搜尋框改為頂端對齊，轉貨選店「全選／清空」按鈕列垂直置中並調整欄寬比例防換行
- **五大模式情景卡統一等高** — 將 `Safety Stock Review`、`智能情景調撥`、`Safety Stock x NetStock Review`、`店舖精簡SKU模式` 及 `店舖精簡SKU模式(指定店舖)` 全部情景卡納入同一全域等高樣式（`84px` 等高、粗體主標＋副標置中、選中藍底配右上角 `✓` 徽章），移除選中時動態附加「（已套用）／（已選）」導致的換行變高；各模式情景摘要框與選店提示框補齊穩定最小高度（`min-height`），切換預設與自訂參數時版面不再上下彈跳
- **結果區等高指標卡與配色優化** — 以 `:has(.metric-card)`／`:has(.ss-kpi-card)`／`:has(.ss-shop-block)` 打通 Streamlit 欄位內部容器高度，確保所有模式結果儀表板的指標卡同行嚴格等高（`min-height: 126px`）且多列間距一致；網頁背景微調至柔和灰藍（`#f4f7fb`）突顯白底卡片層次，並新增 `harmonize_metric_color` 將網頁指標卡低對比亮黃／亮青／螢光紫統一映射至高對比柔和專業色階（只影響網頁顯示，Excel 報表配色完全不變）
- **測試** — `tests/test_ui_components.py` 新增 3 個（色階映射、使用說明頁 AppTest 冒煙、五大情景卡與防跳動靜態檢核）；全套 2057 passed、1 skipped

## v1.127.8 (2026-12-18)

Safety Stock Review Excel「店舖問題 SKU」指定店舖「Safety 設定不足」列加註及橘色標示（HB87／HC72／HB41）：

- **Excel 橘色標示** — 指定店舖且問題類型為「Safety 設定不足」的列，問題類型、Safety Qty Change、Recommend Safety Stock 由綠底改為橘底深橘字（`F8CBAD`／`843C0B`）；圖例新增「橘底＝HB87／HC72／HB41 增加 Safety(需向OM查詢)」
- **建議方法加註** — `_build_combined_shop_issues` 對指定店舖的增加 Safety 列於建議方法末尾加註「(需向OM查詢)」；減少、其他店舖及 ND 退場不加註（串流介面共用同一建議方法文字）
- **適用範圍** — 橘色只套用於 Safety Stock Review（以 `Safety Qty Change` 欄辨識），Hybrid／Stock Checking 表不受影響
- **測試** — `tests/test_shop_issues.py` 新增 2 個（建議方法加註只在指定店舖增加列、Excel 橘色與綠色／紅色對照及圖例）；全套 2048 passed、1 skipped

## v1.127.7 (2026-12-18)

- **試算結果正負配色** — Safety Stock Review「步驟 3：執行前本檔試算預計結果」統一顏色語言：正數／上調用青綠色（`#0f766e`）、負數／下調用紅色（`#dc2626`）、零／不變／無變動用灰色（`#64748b`）。套用於：頂部摘要句、四張 KPI 卡（改為自訂卡片，統一 132px 等高，含 +件數／−件數／淨變動膠囊）、按店舖性質表格（上調件數、下調件數、淨變動件數按正負著色；表格改為自訂 HTML 以逐格上色）、店舖層面摘要與增幅／減幅最大店舖清單；數值或件數為 0 時自動轉灰。只改顯示樣式，試算統計、數字與文字內容不變。

## v1.127.6 (2026-12-18)

- **情境卡介面美化** — Safety Stock Review「步驟 1：選擇營運情境」兩排 8 張情境卡改用同一組 5 欄格線（原本 5 欄＋4 欄，卡片寬度不一），並以 CSS 統一卡片高度（78px）、置中排版（粗體標題＋小字副標）、圓角陰影與 hover 效果；選中卡改以藍底＋右上角 ✓ 徽章標示（不再在標題後加「（已套用）」造成換行），特別情境最後一格加入「💡 未確定？可用下方三問幫手」提示卡平衡版面；窄螢幕自動縮小字體。只改顯示樣式與按鈕文字排版，情境參數、按鍵 key 與計算邏輯不變。

## v1.127.5 (2026-12-18)

- **主要圖示** — 瀏覽器分頁圖示（favicon）由 `📊` emoji 改為 RP Team 標誌 `assets/rp_icon.png`（64×64 PNG）；`app.py` 以本檔位置解析路徑載入，任何工作目錄啟動均有效，檔案缺失時退回 `📊`；側邊欄頁面導航圖示（`st.Page(icon=...)`）只支援 emoji／Material 圖示，維持不變

## v1.127.4 (2026-12-17)

Safety Stock Review 新增指定店舖加大 Safety 網頁重點提示（HB87／HC72／HB41）：

- **結果頁重點提示** — 只要結果涉及 HB87、HC72、HB41 且 `Safety Qty Change > 0`（建議增加 Safety），結果頁頂部顯示橙色提醒框，逐店列明 OM、受影響 SKU 數與增加件數，提醒需要特別留意、最好先向相關 OM 查詢；只作提示，不影響任何建議值計算與 Excel 匯出
- **表內標示** — 「店舖問題 SKU」及「By Shop」表涉及上述店舖的加大 Safety 列／店舖另加顯示欄「特別提示」（⚠️ 特別留意：加大 Safety 前請先向相關 OM 查詢）；「店舖問題 SKU」tab 另顯示警告條列出涉及店舖
- **實作** — `views/analyzer_helpers.py` 新增 `SSR_OM_CONSULT_SITES`、`SSR_OM_CONSULT_NOTE`、`ssr_om_consult_mask`、`ssr_om_consult_summary`（Site Code 去空白、大小寫不計；多 OM 以「、」連接）；`views/analyzer_page.py` 新增 `_render_ssr_om_consult_notice` 及結果頁／表格標示；README 與 README.public 補充說明
- **測試** — `tests/test_analyzer_helpers.py` 新增 4 個（站點常數、加大判定與空值、彙總排序／OM 合併／重複 SKU 計數、無命中空表）；相關測試 69 passed

## v1.127.3 (2026-12-16)

目標轉走清單支援以 `CONFIRMED` 作為目標件數欄：

- **欄名別名** — 目標欄新增識別 `CONFIRMED`、`Confirmed Qty`、`Confirmed Quantity`、`Confirm Qty`、`確認件數`、`確認數量`、`覆實件數`、`覆實數量`（店舖確認後以 `CONFIRMED` 欄回覆件數的清單可直接上載；實測 `複本 may 過多存貨.xlsx` 與 `.xls` 兩個版本均讀取 64 行、店舖 HC71、目標合計 404 件）
- **介面提示** — 上載清單說明補上 `CONFIRMED／確認件數／目標轉出件數` 欄名提示
- **測試** — `tests/test_transfer_nd.py` 的欄名相容測試加入 `CONFIRMED` 欄案例；ND 與 P90D 轉貨測試 118 passed

## v1.127.2 (2026-12-16)

目標轉走清單支援舊版 `.xls`（Docker／雲端只裝 python-calamine 的環境亦可讀取）：

- **引擎後備** — `parse_target_out_file` 讀取 Excel 時依次試預設引擎（.xlsx＝openpyxl、.xls＝xlrd）→ `calamine` → `xlrd`；缺少 xlrd 時自動改用 python-calamine，兩者皆缺才提示「缺少可讀取 .xls 的引擎…請安裝 xlrd 或另存為 .xlsx」
- **依賴** — `requirements.txt` 新增 `xlrd>=2.0.1`（讀取舊版 .xls 目標清單）
- **本機環境** — 已於 Python 3.14 環境安裝 `xlrd 2.0.2`；以 `複本 may 過多存貨.xls` 實測成功讀取 64 行、店舖 HC71、目標合計 404 件
- **測試** — `tests/test_transfer_nd.py` 新增 1 個（模擬沒有 xlrd 時退回 `calamine` 引擎）；ND 與 P90D 轉貨測試 118 passed

## v1.127.1 (2026-12-16)

目標轉走清單上載強化（修正「找不到必要欄位：目標轉走件數（已識別：SKU）」）：

- **店舖欄別名** — 目標清單的店舖欄新增識別 `LOCATION`、`Location Code`、`LOC`、`Store`／`Store Code`、`Shop`／`Shop Code`、`店號`、`分店`、`店舖代號`、`門市`（例如 `LOCATION｜SKU｜目標轉走件數` 的過多存貨清單可直接上載，逐店對應目標，不會被誤當成 SKU 合計目標）
- **目標欄別名與欄名清理** — 目標件數欄新增「目標轉出件數／目標數量／轉走數量／轉出數量／目標轉走數量」及簡體寫法；欄名比對前清除零寬字元（`\u200b` 等）與全形空白，避免 Excel 匯出的隱形字元令欄名對不上
- **錯誤訊息** — 缺欄時一併列出現有全部欄位名稱（「檔案欄位：…；已識別：…」），方便核對檔頭
- **測試** — `tests/test_transfer_nd.py` 新增 1 個（`LOCATION` 欄、零寬字元欄名、簡體欄名）；ND 與 P90D 轉貨測試 117 passed

## v1.127.0 (2026-12-16)

ND SKU with Stock Review（轉貨模式）新增選用「目標轉走件數」（步驟五；不設定時輸出與舊版相同，只多兩欄核對欄位）：

- **用途** — 除指定轉出店舖外，可為個別 SKU 或「Site Code × SKU」指定想轉走的件數：例如 SKU 現有 10 件、目標轉走 4 件，系統只會轉走 4 件，餘下 6 件保留原店舖；未指定者照舊全數轉走
- **介面** — 「🎯 步驟五：目標轉走件數（可選，預設全數轉走）」：可上載清單（`.xlsx`／`.csv`；欄位 `SKU`、`目標轉走件數`，`Site Code` 選填：填寫＝只限該店該 SKU，留空＝已選店舖合計；接受「目標轉出件數」等別字），或直接在自動帶入的表格修改「目標轉走件數」（預設＝現有庫存；可切換「按 SKU（已選店舖合計）」／「按店舖 × SKU」）；表格只列已選店舖、目前 Shop Nature／MCH 篩選下的 ND 有庫存列
- **規則** — 店舖層目標＝`min(現有庫存, 目標)`；SKU 合計目標按各店可轉出庫存比例分配（最大餘數法）；同一 SKU 同時有店舖層與 SKU 合計目標時先保留店舖層目標、餘額按未指定店舖比例分配（合計目標更低時才按店舖層目標比例一併收窄）；目標高於可轉出庫存以庫存為上限、目標 0 即不轉出（列 warning）；找不到對應列的目標略過並列 warning。接收店分配、集中模式與 14 日封頂沿用目標後的轉出總量
- **輸出** — ND 模式轉貨單新增「轉出店 Shop Stock Qty (CM) 調前」「轉出店目標轉走件數 (件)」欄（黃色組，供核對）；`stats` 新增 `target_out_enabled`、`target_out_instructions`、`target_out_before_qty`、`target_out_reduced`；結果頁參數列顯示目標設定、說明頁與模式卡／使用說明文字更新
- **實作** — `modes/transfer_p90d.py` 新增 `parse_target_out_file`、目標正規化與套用；`modes/transfer_nd.py` 新增 `build_nd_transfer_target_rows`（模板：按店舖 × SKU 或按 SKU）；`views/analyzer_page.py` 新增 `_ndtr_target_out_selector`；P90D 模式不傳目標時輸出完全不變（僅共用引擎的 `stats` 多四個中性預設鍵）
- **測試** — `tests/test_transfer_nd.py` 新增 12 個（單店目標 10→4、SKU 合計比例分配 8:2→3+1、店舖層與合計併用、超庫存封頂、未知店舖／SKU 警告、目標 0 與全 0 空結果、非法值、預設全數、填寫模板、上載清單解析（CSV／Excel）、Excel 說明與欄位）；ND 與 P90D 轉貨測試 116 passed

## v1.126.9 (2026-12-16)

智能情景調撥「允許澳門調貨至香港」選項移到步驟一正下方常駐卡片（不再藏在收起的步驟四），並加結果診斷：

- **位置** — 勾選項「🌉 澳門調貨至香港（選用，預設關閉）」由「步驟四：進階設定」移到步驟一情景摘要正下方，開啟後即顯示「只限指定 SKU」輸入框
- **結果診斷** — `stats` 新增 `macau_source_qty`（適用 SKU 的澳門來源可轉出量）、`macau_to_hk_lines`、`macau_to_hk_qty`；結果頁開啟選項後，有配對時以綠色提示列明筆數／件數，0 配對時以藍色提示列明原因（澳門來源可轉出量 vs 香港接收店無未滿足需求），不再「見不到效果」
- **測試** — `tests/test_transfer_smart.py` 補 4 個統計斷言（澳門→香港 15 件、1 筆、來源量 > 0、預設關閉為 0）；18 passed；`tests/test_ui_components.py` 11 passed

## v1.126.8 (2026-12-16)

智能情景調撥（轉貨模式）新增選用「允許澳門調貨至香港」選項（預設關閉；不開啟時輸出與舊版完全相同）：

- **原因** — 個別 SKU 澳門大幅落後，需要由澳門調回香港；原本「澳門 HD／Windy 不去香港」硬性守衛令該批貨無法配對
- **開關** — 「🛠️ 步驟四：進階設定」新增勾選項「允許澳門調貨至香港」（`transform_smart_transfer(..., allow_macau_to_hk=True)`），可另填「只限指定 SKU」（`macau_to_hk_skus`，支援換行／逗號／空白分隔，留空＝全部 SKU；名單以外的 SKU 仍維持原「澳門不去香港」限制）；指定 SKU 不在目前資料範圍時列 warning
- **規則** — 只放寬「澳門來源（`HD*` 或 `OM=Windy`）→ 香港接收店（`HA*`／`HB*`／`HC*`）」；只於跨 OM 階段生效，同 OM 優先、Safety 底線、最高銷量保護、單一角色守衛與後處理全部不變
- **輸出** — `stats` 新增 `allow_macau_to_hk`、`macau_to_hk_skus`；方案對比摘要合規列備註、Excel 說明頁參數與核心邏輯按開關顯示；結果頁參數列同步顯示「已開啟澳門→香港（全部／指定 SKU）」；使用說明、模式卡與教學參數表文字一併更新
- **測試** — `tests/test_transfer_smart.py` 新增 1 個（覆蓋預設關閉、指定 SKU 名單、全部 SKU、不存在 SKU 警告與 Excel 說明頁）；`tests/test_transfer_smart.py` 18 passed、`test_ui_components.py`／`test_guide_image.py` 11 passed

## v1.126.7 (2026-12-14)

- 

## v1.126.6 (2026-12-12)

- 

## v1.126.5 (2026-12-10)

- 

## v1.126.4 (2026-12-07)

- 

## v1.126.3 (2026-12-06)

- 

## v1.126.2 (2026-12-05)

- 

## v1.126.1 (2026-12-04)

- 

## v1.126.0 (2026-12-03)

**Breaking**：移除 **Forecast Review**（SKU 級建議訂貨量）模式；其餘模式的計算、欄位、欄序零變動：

- **原因** — 使用者從未使用此模式；移除前的邏輯審查發現多項直接影響建議訂量的問題（店舖覆蓋表在檔案中間有列被剔除時以列標籤當陣列位置取在途量、上月開賣的新品被判爆升並放大、開賣前的期數被當作缺貨還原、月均基準未按開賣日折算、店舖日銷未跟隨缺貨還原、MTD 日期與檔案截止日不符時沒有提示），評估後決定整個模式移除而非逐項修復
- **依賴** — 其他模式沒有引用 `modes/forecast.py` 的任何程式碼；`transformer.py` 墊片與 `modes/__init__.py` 註冊表只移除 Forecast 項目，共用核心（`modes/common.py`／`issues`／`framework`／`stock_impact.py`）不變
- **程式** — 刪除 `modes/forecast.py`；`views/analyzer_page.py` 移除模式選項、分類標籤、參數面板、執行分支與結果頁；`views/usage_page.py` 移除模式說明與必要欄位條目
- **工具** — `scripts/modtools/moved.json` 移除 64 筆 forecast 登記、`move_mode.py` 移除 `forecast` SPECS、工具 README 的依賴鐵律只餘 `hybrid → stock_checking`
- **文件** — README、README.public 移除 Forecast 章節、功能表列、模式清單、額外必要欄位說明與 Excel 結構表四列
- **測試** — 刪除 `tests/test_forecast_review.py`（69 項）、`tests/test_forecast_cen_file.py`（3 項，實檔不存在時本已略過）；`tests/test_llm_90day_rule.py` 移除 Forecast 代理還原 3 項、`tests/test_v106_fixes.py` 移除 1 項、`tests/_smoke_pipeline.py` 移除 Forecast 段；全套 `1968 passed, 1 skipped`（移除前 `2041 passed, 4 skipped`）；Streamlit AppTest 載入「分析工具」與「使用說明」兩頁並逐一切換 22 個模式選項，沒有例外
- **還原** — 程式碼保留於 git 歷史（v1.125.2 及之前版本），需要時可恢復

## v1.125.2 (2026-12-03)

- 

## v1.125.1 (2026-12-02)

補回「服務水平」在 Excel「說明」工作表的解釋（v1.124.0 只印出 z 數值，沒有說明它的意思、對照與適用範圍）。計算、欄位、工作表一律不變。

- ① 參數表由一行拆兩行：
  - **服務水平（統計基準用）**——寫明百分比的意思（補貨週期內不缺貨的機率，其餘即缺貨風險）、可選 90%／95%／97.5%／99%、越高緩衝與庫存越多，並標示「本次已套用／本次未套用（其他基準不受影響）」
  - **服務水平 z（統計基準用）**——列出四個檔位的標準常態分位數對照（90% 1.2816／95% 1.6449／97.5% 1.9600／99% 2.3263）、說明 z 只乘「需求波動緩衝」（σ 日均 × √基準天數）、不改變平均需求項，並寫明 σ 的估法（M-2／M-1／CM-MTD 三個月、ddof=1）與退回 Poisson √月均的兩個條件
- ② 核心邏輯的服務水平段落補「選法」：90% 較積極（缺貨風險約 10%）、95% 為預設、97.5%／99% 較保守（適合高毛利、補貨週期長或陳列不能斷貨的店），並建議先由 90% 試行、抽 10–20 個 SKU 核對
- ④ 提示加一句：服務水平與 z 只在「服務水平（統計）」基準生效；改用其他基準後兩列照錄但不影響任何建議值
- 同一段落其他「最低 3 件」字眼統一改為「保底件數（預設最低 3 件，可切換銷量帶分級）」，與 v1.124.0 的分級保底一致
- 使用說明頁第 4 點補「服務水平即補貨週期內不缺貨的機率，95% 則缺貨風險約 5%」
- 新增 `_ssr_service_level()`（百分比／z 正規化為四個檔位之一，供說明頁顯示）並加入 `__all__`
- 測試：`tests/test_safety_extra_basis.py` 加 1 個（共 23 個，驗證兩列文字、z 對照表、已套用／未套用標示）；全套 `2040 passed, 4 skipped`（專案環境 pandas 2.3.3）

## v1.125.0 (2026-12-01)

P90D 0 Sales Review(Shop回覆) 新增「Block 數統計」工作表，按 SKU 列出店舖已安排退貨（`Shop Blocked Qty (CM)`）的件數。

### 背景

自 2026-11-24 起來源報表新增 `Shop Blocked Qty (CM)`（店舖已安排退貨、系統尚未扣減），本模式在清理階段已由 `Shop Stock Qty (CM)` 扣走此欄。副作用是待退件數在主表完全看不到：扣減後 CM 為 0 的列（全數待退）更會被「CM > 0」準則剔除，既不在 By Shop 也不在 By SKU——店舖回覆時無法分辨「已安排退貨」與「仍待回覆」。

### 新增工作表

- 只計 `Shop Stock Status` 為 Overstock (P90D 0 Sales) 且 `Shop Blocked Qty (CM)` 大於 0 的列，**包括扣減後 CM 為 0 而被主表剔除的列**
- 每個 SKU 一列：排名、SKU 屬性（SKU Desc／Brand／Buyer／MAKE UP 分類／Adj. MCH1／Item Class／Item Status／Launch Date）、出現店舖數、P90D 0 Sales 行數、Shop Blocked Qty (CM) 總數、待退後 Shop Stock Qty (CM) 總數、全數待退店舖數（待退後剩餘為 0 的店舖）
- 按待退件數由大至小排序（同件數按出現店舖數、再按 SKU），末列「總計」
- 來源檔沒有該欄、或沒有 P90D 0 Sales 待退列時不輸出此工作表（維持原有頁數）
- 位置在「By SKU」之後、「By Buyer」之前；欄位同樣不含 Value／COGS／GP

### 介面

- 結果頁新增「🚫 Block 數統計」分頁；摘要第二排加第 4 張卡「待退件數（Blocked）」（件數＋SKU 數／店舖數），無待退資料時顯示「—」
- CM 排除 warning 加註「其中 N 列為全數待退：Shop Blocked Qty (CM) 已扣至 0，可於「Block 數統計」查看」，不再一律寫成「現時無貨，可能已調離」

### 實作

- `modes/overstock_p90d.py`：新增 `_OP90D_BLOCKED_SHEET`／`_OP90D_BLOCKED_COLUMNS`／`_OP90D_BLOCKED_EXTRA_KEY`、`_op90d_blocked_detail()`、`_build_op90d_blocked_by_sku()`；`_prepare_filtered()` 改為回傳 `(raw, blocked_detail)`；`transform_overstock_p90d()` 加 `extra_outputs` 參數（原有六個回傳值不變，舊呼叫不受影響）；`generate_excel_overstock_p90d()` 加 `blocked_by_sku`
- `views/analyzer_page.py`：transform 傳入 `extra_outputs`、新增分頁與摘要卡、session state 加 `op90d_blocked_by_sku`
- `views/usage_page.py`：模式說明與判定準則第 6 點同步

### 驗證

- 新增 `tests/test_op90d_blocked_stats.py` 12 項：按 SKU 彙總（同店多列、跨店、全數待退）、只計 P90D 0 Sales 狀態、零待退不入表、全數待退列主表剔除但統計保留、待退大於庫存按 0 件計、缺欄空表、Excel 有／無此頁與欄名、原有六個回傳值不變
- 以 `By SKUxShop_110940603001_Blocked SKU_24Nov2026.xlsx` 實測：25 列待退、合計 135 件、涉及 25 間店舖（其中 24 間全數待退），與來源檔逐列核對一致；全套測試 `2039 passed, 4 skipped`

## v1.124.0 (2026-12-01)

Safety Stock Review 新增四種計算邏輯，全部以「新增選項」形式加入（預設不選用／不勾選）：**雙基準包絡**、**服務水平統計**、**需求動能調整**、**銷量帶分級保底**。原有兩條基準（月銷倍率、周轉天數）與全部欄名、工作表、排序、數值一律不變——四項全部關閉時，輸出與 v1.123.0 逐格相同（已有回歸測試斷言）。

### 計算基準：由兩選一改為四選一

- **雙基準包絡（`envelope`）** — 建議值 = max(月銷倍率建議值, Safety 周轉所需量)：同一列同時滿足「不低於缺貨底線的上限推論」與「不少於 N 日周轉」。兩條口徑原本已並列計算，零新資料需求；代價是整體較保守
- **服務水平統計（`service`）** — 建議值 = ceil(日均銷 × 基準天數 + z × σ 日均 × √基準天數)：前半為基準天數的平均需求（與周轉天數基準同口徑），後半為需求波動緩衝。z 按服務水平 90%（1.2816）／95%（1.6449）／97.5%（1.9600）／99%（2.3263）；σ 由 `Sold Qty (M-2)`／`(M-1)`／`(CM - MTD 折月)` 三個月銷量估月標準差（`ddof=1`），可用月份少於兩個或三個月相同（σ=0）時退回 Poisson √月均，不會讓整批緩衝歸零
- 新增 RAW 稽核欄（只在選用服務水平基準時輸出）：「需求標準差 (月)」「服務水平 z」「變異緩衝 (件)」
- UI 的「Safety 基準天數」三格在 `rate` 以外的三種基準下均可編輯（服務水平基準下即為覆蓋日數／前置期）；選 `rate` 時維持原本的「僅供對照」提示

### 兩個選用開關（可套用於任何基準）

- **需求動能調整（`demand_momentum`）** — P90D 是 90 日平均，正在起飛或下滑的 SKU 要三個月才追上。月均／日均先乘 `m = clip(近兩個月（M-1＋CM-MTD 折月）÷ 前兩個月（M-2＋M-1）, 下限, 上限)`，夾限預設 0.7–1.3（UI 可調 0.5–1.5）；係數逐列寫入 RAW「月銷動能係數」。分母為 0 時係數 1；缺 M-2／M-1 欄時全部係數 1 並列 warning
- **銷量帶分級保底（`band_floor`）** — 保底件數按同 SKU 銷量帶取值（預設 高銷 5／中銷 3／低銷 2／零銷 0），取代一刀切 3 件；帶的判定直接重用 `_hybrid_sales_bands`，與 RAW「銷量帶」完全相同。只影響原本撞保底的列；`_safety_floor_units` 逐列記錄實際件數，「店舖問題 SKU」的保底註記改為按該件數組句（預設 3 件時文字與舊版一字不差）

### 說明與說明圖

- 新增 `assets/safety_basis_guide.png`（由 `scripts/make_safety_basis_chart.py` 產生，Python 3.11 + matplotlib 3.10）：四張基準卡（公式、適合情況）、兩張開關卡（動能公式與夾限、分級保底 5／3／2／0 件），以及「同一 SKU 在四種基準下的結果」對照表（Tourist 店、P90D 90 件、Z＝5：月銷倍率 15／周轉 7／包絡 15／服務水平 95% 12）
- Safety Stock Review 的「說明」工作表改為兩張圖：⑤ 維持原 X／Y 兩步圖（標題註明「月銷倍率基準」）、⑥ 新增「四種計算基準與兩個選用開關」；`_write_guide_sheet` 加 `images` 多圖介面與 `_guide_image_rows`（按實際 PNG 比例預留列高，避免下一節標題壓在圖上），單圖舊介面（其他模式）行為不變
- 使用說明頁「🔒 Safety Stock Review」同一位置加第二張圖（排在核心計算規則之後），caption 說明四張卡與對照表的讀法
- 說明文字同步：第 4 點改為四種基準並列（含 z 值與 σ 估法）、第 5 點保底改為「該列保底件數」、新增第 13 點（兩個開關）；Excel「說明」的參數表、核心邏輯、提示與 RAW 導讀亦加註新欄

### 實作

- `modes/safety_review.py`：新增 `_SSR_SAFETY_BASIS_ENVELOPE`／`_SSR_SAFETY_BASIS_SERVICE` 與 `_SSR_SAFETY_BASIS_LABELS` 兩項；`_normalize_ssr_safety_basis` 接受 `envelope`／`service` 及中文別名（未知值仍退回 `rate`）；新增 `_ssr_service_z`、`_ssr_demand_sigma`、`_ssr_momentum_factor`、`_ssr_band_floor_array`、`_normalize_ssr_band_floor`、`_normalize_momentum_bounds`、`_nanaverage`；`_add_combined_recommendation_columns` 加 `service_level`／`demand_momentum`／`momentum_bounds`／`band_floor` 四個參數，並把三處 `np.maximum(..., 3)` 統一改為逐列 `_floor_arr`；`transform_combined` 同步加參數與三條缺欄 warning；`_write_combined_guide_sheet` 的參數表、核心邏輯、提示、RAW 導讀與 ⑤／⑥ 兩張圖同步
- `modes/common.py`：`_write_guide_sheet` 新增 `images`（多圖）與 `_guide_image_rows`（按圖檔比例換算列高）；`image` 單圖介面保持原樣
- `modes/issues.py`：新增 `_safety_floor_ssr_note(units)`，保底註記按 `_safety_floor_units` 組句（缺欄時沿用 3 件）
- `views/analyzer_page.py`：計算基準 radio 增至四項、服務水平下拉（僅服務水平基準顯示）、「🚀 需求調整與保底」收合區（動能開關＋夾限滑桿、分級保底開關＋三個件數輸入），並把參數傳入 transform 與說明頁 stats；結果頁加一行「本次計算基準／已啟用開關」
- `views/usage_page.py`、`README.md`、`README.public.md` 同步（public 版沿用其化名寫法；兩張圖以圖片清單呈現）
- `scripts/make_safety_basis_chart.py` → `assets/safety_basis_guide.png`
- 測試：`tests/test_safety_extra_basis.py` 22 個（基準正規化、包絡＝兩者較大、σ 三個月估法與 Poisson 退回、服務水平公式與單調性、動能係數與夾限、分級保底對應與保底註記、說明頁兩張圖與 ⑤／⑥ 段、四項全關時逐格回歸）；`tests/test_guide_image.py` 改為驗證 ⑤／⑥ 兩張圖的錨點與不重疊；全套 `2027 passed, 4 skipped`

### 順帶修正

- `_ssr_read_target_file` 的千分位清理改為同時處理 `pandas 3.x` 的文字 `str` dtype（原本只判斷 `dtype == object`，「3,000」會被視為非數值而整列略過，導致 Target 清單讀取失敗）——此為 pandas 升級後已存在的問題，`tests/test_safety_target.py` 3 個測試因此由失敗回復通過

## v1.123.0 (2026-12-01)

使用說明頁新增「🚚 轉貨模式選型對照」，把四個轉貨模式並排，先選型再看細則：

- 表格七個維度並列：轉出來源、轉出量、接收店、每店收幾多、排序與 OM、清不完、適合場景；表頭以藍（派貨型）／橙（需求型）分族，標明各自定位
- 下方「選型三步」：情境一／二／三各對應一個模式，另加一列「留意」（強制清貨不要求缺口、RF 來源保留 Safety）
- 頁腳列四個模式的共通步驟與六張輸出工作表（ND 清貨另有合併轉貨單）
- 新增 `usage-cmp`／`usage-pick` 兩組樣式（`app.py`），窄螢幕可橫向捲動，不影響其他頁面
- 內容與同期產出的 `四個轉貨模式對比表.xlsx` 同源同文，只改顯示、不動任何計算

## v1.122.0 (2026-12-01)

模式名稱補回「(轉貨模式)」字眼，主顯示一眼可辨：兩個清貨類模式原本只叫「ND 清貨轉貨(同 OM)」「強制清貨（全 SKU）」，與另外兩個轉貨模式（P90D 0 Sales Review、ND SKU with Stock Review）並列時看不出同屬轉貨家族。

- 模式選單改為「**ND 清貨轉貨(同 OM) (轉貨模式)**」「**強制清貨（全 SKU） (轉貨模式)**」，模式用途橫幅、上方「🔄 調貨與補貨」分類提示同步
- 模式鍵值（`MODE_KEYS`）改用 `_NDCLR_MODE`／`_FCLR_MODE` 常量，日後改名只改一處
- 使用說明頁兩個模式的標題與「各模式額外必要欄位」一覽同步加註；README／README.public 的模式清單同步
- 只改顯示名稱，模式邏輯、Excel 工作表、欄名與檔名前綴（`I14 強制清貨(全SKU)`／`I14 ND 清貨轉貨(同OM)`）一律不變

## v1.121.0 (2026-12-01)

照 KiLo 30 模式文件的建議次序補上 **A4 → B（強制清貨清單）→ A3／A5**。A4、A3、A5 為「ND 清貨轉貨（同 OM）」的新增開關；B 為全新模式。

### A4：Shop Nature 保護與接收優先

- 新增「**不作來源的 Shop Nature**」（多選，預設不選）：只作用於來源側，被選的 Nature 即使有庫存亦不轉出（最常用是 Tourist 遊客店只收不出），但仍可作為接收店；被排除的列數與件數列 warning，候選店舖清單亦不計入
- 新增「**接收優先次序 Tourist → Mix → Non Tourist**」（勾選，預設關）：只在「緊急缺貨」「潛在缺貨」同級之內生效（對應 E1b「先補遊客區」），同 Nature 仍按 `Sold Qty (P90D)` 降序；關閉時沿用銷量降序
- A4 的 Nature 排除同樣套用於 A1 的 RF 過剩來源；Excel 說明頁新增「不作來源的 Shop Nature（A4）」與「接收優先次序（A4）」兩列

### B：新模式「強制清貨（全 SKU）」

對應 E 家族「強制清貨清單」，退倉／換季／轉陳列時全數清走指定店舖的貨：

- **清單＝上載的整份 I14 檔**（每個 Site Code × SKU 一列），不需要額外 `ALL` 欄或清單檔；程式另留 `sku_list` 選填參數，日後要收窄只需加一行 UI
- **來源**：不限 RP Type——ND 全數清出（不看銷量）、RF 只出「`Shop Stock Qty (CM)` − `Adj. Safety Stock`」以上（保留 Safety，空白視為 0）；來源次序 ND 無銷量 → ND 有銷量 → RF
- **接收**：RP Type＝RF、非清貨店舖、未達上限即可，**不必有 Safety 缺口**；每間上限 `max(Safety Stock × 2, 3)` 件
- **配對範圍**：可切換同一個 OM（預設）／跨 OM
- **接收次序**：無貨優先 → 低於 Safety → 容量內接收，同級按 `Sold Qty (P90D)` 降序
- 輸出六個工作表（說明、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總），欄位與 ND 清貨轉貨相同

### A3：優化版接收上限的倍數與最少件數

- 「最多 2 間（優化版）」可再設 **倍數 1×／1.5×／2×**（預設 2×）與 **最少 3 件**（預設關）
- 上限改為 `max(需求 × 倍數, 最少件數)`；1.5× 遇 0.5 件向上取整（需求 5 → 8 件）
- 兩者只在優化版生效；「不限」「最多 2 間」一律以需求為上限
- 新增 `clear_receiver_cap_label()` 統一顯示（例：「最多 2 間（優化版：每間可收 max(需求 × 1.5, 3) 件）」）

### A5：合併轉貨單

- 新增 `build_merged_plan()`：同一接收店、同一 SKU 的多條來源線合併成一行，`轉出明細（Site Code:件）` 以「HA301:2；HA303:3」列出各來源，並附 `轉出店數`
- 介面勾選後另出「合併轉貨單」工作表（主表「轉貨單」保留逐個來源明細，兩表數量合計相同），說明頁工作表導讀同步加一行

### 實作

- `modes/transfer_nd_clear.py`：A4 `_normalize_natures`／`_nature_labels`／`_excluded_source_warning`、A3 `_normalize_receiver_mult`／`_normalize_receiver_floor`／`clear_receiver_cap_label`、A5 `build_merged_plan`；`transform_nd_clear_transfer` 與 `generate_excel_nd_clear_transfer` 加對應參數與說明頁
- 新增 `modes/transfer_force_clear.py`（`build_force_clear_candidates`／`transform_force_clear_transfer`／`generate_excel_force_clear_transfer`／`force_scope_label`／`force_capacity_label`），以 `import modes.transfer_nd_clear as _ndclr` 重用欄位定義與來源清理
- `transformer.py` 加墊片；`views/analyzer_page.py` 加模式選單／說明／參數（配對範圍、候選店舖、MCH 篩選、接收上限）、session、執行分支與結果儀表板；`views/usage_page.py`、`README.md`、`README.public.md` 同步
- 測試：`tests/test_transfer_force_clear.py` 19 個；`tests/test_transfer_nd_clear.py` 37 → 46 個（A4 六個、A3 六個、A5 三個）

### 驗證

- `python -m pytest tests` → 2005 passed、4 skipped
- `python scripts/modtools/check_modes.py` → 41 errors（全部為改動前已存在的引用缺口，新增模組零錯誤）
- 分析頁 bare mode 可完整執行


## v1.120.0 (2026-11-30)

「ND 清貨轉貨（同 OM）」新增兩個可選開關，把 KiLo 30 模式文件裏 D／B 家族的兩個關鍵規則補上（改動集中於 `modes/transfer_nd_clear.py`，UI 只加兩個勾選框）。

### A1：RF 過剩作來源（預設關，只在「全部 ND」時有效）

- 已選店舖中的 RF 店若**總庫存 > Safety Stock** 亦可作來源，來源類型標示「RF過剩轉出」
- 可轉量按 B 規則：`min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)`（下限 2 件只作用於比例項，不會令可轉量超過 總 − Safety）
- 同組（SKU × OM）銷量最高的 RF 店受保護；同組銷量全部相同或全為 0 時保護失效（與 D／B 一致）
- 配對次序：ND 清貨 → ND 轉出 → RF 過剩；「避免來源剩 1 件」只適用 ND 來源
- 候選轉出店舖清單新增「RF 過剩 SKU 數」欄，並把 RF 過剩店舖一併列出供勾選
- 「只清無銷量 ND」（D2）模式下自動停用（RF 只收不出）

### A2：缺貨判定改用總庫存（預設開）

- 接收需求與「幾乎無貨」判定改用 **總庫存 = `Shop Stock Qty (CM)` + `Shop On Order PO Qty (CM)` + `Shop Pending Receive`**，避免向已在補貨途中的店重複補貨（對應 B／C／E 的「總 < Safety」口徑）
- 來源檔沒有在途欄時總庫存＝淨庫存，行為與只用淨庫存完全相同，並列 warning
- 可取消勾選，回到只看淨庫存（`use_total_stock=False`）

### 輸出

- 轉貨單新增 `轉出店總庫存 (件)`、`轉出店可轉出量 (件)`、`接收店總庫存 (件)` 三欄（RF 來源的「淨 ≠ 可轉量」可直接核對）
- 說明頁與結果頁標示本次的缺貨口徑、RF 來源設定與 RF 過剩轉出件數

### 實作

- `modes/transfer_nd_clear.py`：新增 `_top_rf_sellers`／`_rf_source_rows`、`_prepare_clear_base` 加在途欄、`_demand_table` 加 `use_total`、`transform_nd_clear_transfer` 加 `allow_rf_source`／`use_total_stock`、候選清單加 `include_rf`
- `views/analyzer_page.py`：兩個勾選框、候選清單按開關重算、結果頁口徑說明
- `views/usage_page.py`、`README.md`、`README.public.md`：同步規則
- `tests/test_transfer_nd_clear.py`：18 → 31 個測試（A1 七個、A2 四個、欄位一個）

### 說明文件

- `README.md`／`README.public.md`：章節步驟重排為「清貨範圍 → 缺貨判定口徑（A2）→ 候選店舖 → MCH 篩選 → 接收 → RF 過剩作來源（A1）→ 配對 → 接收店數 → 剩 1 件 → 檢核」，接收需求、配對次序與候選清單描述改為總／淨庫存雙口徑並補上 RF 來源；輸出說明加入三欄稽核欄與說明頁內容
- `views/usage_page.py`：同步重排（兩個開關緊接清貨範圍之後）、補「在途欄選填、缺欄退回淨庫存」與「RF 轉出量受 50%／2 件上限，核對以可轉出量為準」
- `views/analyzer_page.py`：模式卡片說明加入兩個開關一句；Excel「說明」工作表已列 A1／A2 參數與口徑

### 驗證

- `python -m pytest tests` → 1971 passed、4 skipped

## v1.119.0 (2026-11-30)

新增模式 **ND 清貨轉貨（同 OM）**：參照「D 清貨轉貨／D2 清貨轉貨（ND 限定）」的邏輯，由指定 ND 店舖清往**同一個 OM** 的 RF 缺貨店，接收量按該店的 **Safety Stock 缺口**決定。輸入、步驟與六個工作表結構與 ND SKU with Stock Review（轉貨模式）相同，只換配對準則。

### 規則

- **清貨範圍（二選一，預設「只清無銷量 ND」）**：「只清無銷量 ND」＝D2 邏輯（RP Type＝ND、`Sold Qty (P90D)` ≤ 0、`Shop Stock Qty (CM)` > 0）；「全部 ND」＝D 邏輯（ND 淨庫存 > 0 全轉，無銷量者先清、有銷量者隨後照轉，來源類型分別為「ND清貨轉出」／「ND轉出」）
- **接收（需求方）**：同 SKU、非轉出店舖、同一個 OM、RP Type＝RF，且有以下兩級缺口——緊急缺貨（淨 0 且有銷量）→ 補 `max(Safety Stock, 2)`；潛在缺貨（淨 < Safety Stock）→ 補至 Safety Stock；緊急先於潛在，同級按 `Sold Qty (P90D)` 降序再按 Site Code
- **配對**：逐個來源清貨（無銷量先、有銷量後），把該來源的貨按接收店優先次序填滿；轉出量＝淨庫存全數，只受接收需求限制
- **每個來源的接收店數（三選一，預設不限）**：不限／最多 2 間／最多 2 間（優化版：每間可收需求 ×2），對應 D2 的「接收店數」參數
- **避免來源剩 1 件**：轉出後只剩 1 件時先試多轉 1 件（全數轉出），接收店已無缺口時少轉 1 件（保留 2 件）並列 warning
- `RP Type` 與 `Adj. Safety Stock`（Safety Stock (現時)）為必要欄位；`OM` 選填（缺欄時全部店舖視為同一組並列 warning）；MCH 篩選、`Site Code × SKU` 重複列停止計算與其他轉貨模式一致
- 本模式不做周轉天數／14 日線判斷，也不按銷售比例分配或設 14 日封頂

### 實作

- 新增 `modes/transfer_nd_clear.py`（`build_nd_clear_candidates`／`transform_nd_clear_transfer`／`generate_excel_nd_clear_transfer`），沿用 `modes/transfer_p90d.py` 的清理、MCH 篩選、彙總與寫表工具；`transformer.py` 加墊片 re-export
- `views/analyzer_page.py`：模式選單與說明、四步參數（清貨範圍／指定轉出店舖／MCH 篩選／每個來源的接收店數）、Session State、執行分支與共用結果儀表板（轉貨單不再顯示銷售佔比欄）
- `views/usage_page.py`、`README.md`、`README.public.md`：新增模式說明與必要欄位
- 新增 `tests/test_transfer_nd_clear.py`（18 個測試）

### 驗證

- `python -m pytest tests` → 1958 passed、4 skipped

## v1.118.1 (2026-11-30)

全系統用語檢視：清除簡體字及非香港書面語，只改顯示文字、註釋與文件；計算邏輯、欄名、工作表名與資料契約完全不變。

### 用語

- 簡體字：`views/analyzer_page.py` 一處（「貨」誤作簡體）、`VERSION.md` 三處、`tests/test_v106_fixes.py` 一處，全部改回繁體
- 大陸用語：控件→控制項、運行→運作、代碼→程式碼、窗口（時間區間）→日內、報錯→顯示錯誤、分類代碼→分類代號、設置→設定、揪出→找出
- 粵語／台灣用語：裡→裏、函式→函數、嘅→的、幾多／係／唔→多少／是／不；「每隻 SKU」→「每個 SKU」
- 重新生成 `assets/safety_logic_guide.png`（圖中「高到幾多」→「高到多少」）
- 保留：`VERSION.md` 舊記錄、`tests/` 註釋、Excel 固定欄名「低存貨SKU隻數」等資料契約

### 驗證

- `py -m pytest tests` → 1940 passed、4 skipped

## v1.118.0 (2026-11-30)

多店舖群組「整合為每個 SKU 一列」改為**店舖資料取主打店舖**：不再就各店數字取平均；`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`Adj. Safety Stock`、`過去90日有無賣過`、`過去90日有無存貨`、Net Sales、D001、Turnday 等一律用主打店舖的數字，並新增 **`資料來源店舖`** 欄清楚註明每列實際採用的店舖。

### 規則

- 整合後仍為每個 SKU 一列；除新增的 `資料來源店舖`／`混合店舖數`／`混合店舖` 外，其餘欄位（店舖識別、商品屬性、銷量、金額、庫存、Safety、有無賣過／有無存貨等）**全部取主打店舖的列**，不取平均
- `資料來源店舖`：該列實際採用的店舖（正常＝主打店舖）；主打店舖沒有某 SKU 時改用首間有資料的店舖，該欄如實標示並列 warning
- `混合店舖數`／`混合店舖`：實際有該 SKU 的店舖數與店碼清單（與資料來源無關）；空白 SKU 的列不合併
- Top N% 仍以所選店舖合併池計算；SCT建議、Must Carry 照常
- 畫面與文件用語由「數值為各店平均」改為「店舖資料取主打店舖」：側欄說明、結果頁指標卡／說明、Summary A2、說明頁第一／五節
- 未整合（關閉）時行為完全不變

### 實作

- `modes/shop_simplify.py`：`_shop_simplify_consolidate_sites()` 移除數值平均，改為主打店舖列＋`資料來源店舖` 欄；新增 `_SHOP_SIMPLIFY_SOURCE_SITE_COLUMN` 並納入指定店舖預設顯示欄與欄寬；Summary A2、說明頁、warning 文字同步
- `views/analyzer_page.py`：整合選項說明、結果頁指標卡與說明文字更新
- `views/usage_page.py`、`README.md`、`README.public.md`：同步為主打店舖資料

### 驗證

- `py -m pytest tests` → 1940 passed、4 skipped（整合測試改為驗證主打店舖數值與 `資料來源店舖`；新增店舖層旗標測試：主打店舖 Sold＝0、其他店有銷 → `過去90日有無賣過`＝無賣，主打店舖有貨、其他店無貨 → `有存貨`）
- 以測試資料核對：主打 HA21（Sold 10、Stock 4、Safety 2）＋其他店（20／6／4、30／8／6）→ 整合列為主打店舖的 10／4／2，`資料來源店舖`＝HA21；主打店舖沒有的 SKU 用首間有資料店舖並標示

## v1.117.0 (2026-11-30)

指定店舖模式的**多店舖群組**新增「**整合為每個 SKU 一列**」：同一 SKU 在多間所選店舖只輸出一列，店舖只需回覆一次；數值欄取各店平均，店舖欄用使用者指定的**主打店舖**，並加「混合店舖數」「混合店舖」兩欄，清楚標示混合了幾間店。Summary 同步顯示整合與混合店舖數分佈。預設開啟，可關閉回復每間店一列（原本行為）。

### 規則

- **整合（預設開啟，僅多店舖群組）**：同一 SKU 只輸出一列；單一店舖模式不受影響
- **數值平均**：所有數值欄（銷量、Net Sales、Shop Stock、D001、Safety、Turnday 等）取同一 SKU 在所選店舖的**平均**；`SKU` 與 `Launch Date` 不平均。D001 等全店相同的欄位平均後不變
- **主打店舖**：其餘欄位（Site Code／Shop Name／OM／Shop Nature／Item Status／RP Type／商品屬性等）取「🏬 主打店舖」的列；主打店舖沒有某 SKU 時，該列改用首間有資料的店舖並列 warning（warning 同時列出數目）
- **混合標示**：新增「混合店舖數」（實際有該 SKU 的店舖數，不是所選店舖總數）與「混合店舖」（店碼清單，以「、」分隔）；空白 SKU 的列不合併，每列保留
- **判定與建議**：Top N% 仍以所選店舖合併池計算；整合後每 SKU 一列顯示該列的判定與 SCT建議（同 Nature 按主打店舖的 Nature），Must Carry 照常套用
- **Summary**：A2 概況改以「混合店舖」聯集顯示「指定店舖 N 間（店碼…）」並加「整合為每個 SKU 一列（數值為各店平均；主打店舖 X）」；新增「× 混合店舖數」區塊（1 間／2 間／…的 SKU 數與佔比）
- **說明頁**：第一、五節說明已整合、數值平均、主打店舖與混合店舖欄
- **結果頁與檔名**：指標卡顯示「N 間店舖整合 SKU 數」，說明加「已整合為每 SKU 一列（混合 a–b 間店舖、數值平均；主打店舖 X）」；下載檔名多 `_整合`
- **warning**：「已整合為每個 SKU 一列：X 列 → Y 列（K 個 SKU；數值為各店平均，店舖欄用主打店舖「Z」）」

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN`／`_SHOP_SIMPLIFY_MIXED_SITES_COLUMN` 與 `_shop_simplify_consolidate_sites()`（按 SKU 分組、數值平均、主打店舖列、混合店舖數／清單；空白 SKU 不合併）；`transform_shop_simplify_site()` 新增 `consolidate`／`primary_site`，在 SCT建議 前整合並把實際主打店舖記入 `df.attrs["shop_simplify_consolidation"]`；`shop_simplify_site_stats()` 新增 `consolidated`／`primary_site`／`mixed_min`／`mixed_max` 並保留原所選店舖清單；`_write_shop_simplify_summary()` 加整合說明與「× 混合店舖數」區塊；`_write_shop_simplify_guide()` 加整合說明；`generate_excel_shop_simplify()` 新增 `primary_site`；「混合店舖數」「混合店舖」納入指定店舖預設顯示欄與欄寬
- `views/analyzer_page.py`：群組模式新增「整合為每個 SKU 一列」（預設開啟）與「主打店舖」選擇器；結果頁指標卡、說明與下載檔名同步
- `views/usage_page.py`、`README.md`、`README.public.md`：同步說明

### 驗證

- `py -m pytest tests` → 1939 passed、4 skipped（新增 10 項：每 SKU 一列與數值平均、D001／Launch Date 不平均、主打店舖欄與缺 SKU 退回、合併池判定與 SCT建議、預設關閉、空白 SKU 不合併、數值 SKU 不平均、主打店舖無效退回、單店不生效、統計／Summary／說明／匯出顯示欄）
- 以 Streamlit AppTest 跑三店群組（HA21 主打、HA47、HA20；1001 在 3 店、1002 只在 HA47）：整合後 2 列；1001 為 Site HA21、Sold 20、Stock 6、Safety 4、混合 3 間（HA21、HA47、HA20）；1002 為 Site HA47、混合 1 間；warning、統計與說明正確；關閉整合後回復 4 列且無混合欄，全程無例外

## v1.116.0 (2026-11-30)

店舖精簡SKU模式(指定店舖) 的「SCT建議」新增**非必須的 Must Carry SKU List 上載**：清單內的 SKU 一律標示 **必需RF**，優先於 16 情況表；停售（Discontinued）與 Buyer 限制的 ND 貨品仍按既有規則處理。未上載時行為完全不變。

### 規則

- **上載位置**：側欄「SCT建議」區內的「📋 Must Carry SKU List（非必須，.xlsx）」；只讀取 `SKU` 欄（找不到時接受 `Adj. SKU`），其餘欄位（Brand／Item Class／SKU Desc／SST／MCH1／MCH2／MCH／Current Item Class／Status／Launch Date）不使用
- **SKU 比對**：去除前後空白、Excel 數值尾綴 `.0` 與文字格式前置撇號，大小寫不敏感；空白列略過、重複 SKU 只計一次（均列 warning）
- **優先次序**：Must Carry `必需RF` ＞ 16 情況表 ＞ 留空；Item Status＝`Discontinued` 一律留空、Buyer＝`123 - Cara Tsoi` 且 RP Type＝`ND` 一律標示「需由Buyer決定」（兩者為既有資料／權限守衛，不被 Must Carry 覆蓋）
- **未啟用情況表時**：只標示 Must Carry 清單內的 SKU，其餘列維持留空（原本「SCT建議 全空」的行為只放寬至清單內的 SKU）
- **標示**：`Export` 的 `SCT建議` 顯示 `必需RF`；`Summary` 的 SCT建議 區塊以淺藍底 `#BDD7EE` 標示，A2 概況加「Must Carry 必需RF N 列」；`說明` 第二、三、四、六節說明必需RF、組合表的「另有 N 列必需RF」與顏色
- **warning**：列出清單 SKU 數、命中列數、標示必需RF 列數、沒有對應列的 SKU 數，以及因停售／Buyer 限制未套用的列數；清單缺 `SKU` 欄或沒有有效 SKU 時，介面顯示錯誤但不影響其他功能
- **不影響**：Top N% 判定、金額／件數、同日群組與同 Shop Nature 基準、欄名、欄序、其他工作表

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_MUST_CARRY`（必需RF）／`_SHOP_SIMPLIFY_SCT_MUST_CARRY_FILL`（BDD7EE）／`_SHOP_SIMPLIFY_MUST_CARRY_COLUMNS`、`_shop_simplify_sku_key()`、`read_must_carry_skus()`（DataFrame／.xlsx 位元組）、`_shop_simplify_must_carry_mask()`；`transform_shop_simplify_site()` 新增 `must_carry_skus` 並接入 SCT 填寫流程與 warning；`_write_shop_simplify_summary()`、`_write_shop_simplify_guide()` 加必需RF 標示
- `views/analyzer_page.py`：SCT建議 區新增上載器與讀取結果提示，傳入 `must_carry_skus`；結果頁說明加「Must Carry 必需RF N 列」
- `views/usage_page.py`、`README.md`、`README.public.md`：同步說明

### 驗證

- `py -m pytest tests` → 1929 passed、4 skipped（新增 9 項：SKU 鍵正規化、DataFrame／Excel 讀取與工作表選擇、缺 SKU 欄與無有效 SKU、優先於情況表、未啟用情況表時只標示清單列、停售與 Buyer 限制、數值 SKU 與 `.0` 文字比對、Summary／說明標示）
- 以 Streamlit AppTest 上載記憶體內建來源檔（HA21：1001 高銷、1002 低銷）＋ Must Carry 清單（1002、9999）：SCT建議 為 `首選RF`／`必需RF`，warning 顯示「2 個 SKU；1 列命中、1 列標示必需RF；1 個 SKU 沒有對應列」，結果頁顯示「Must Carry 必需RF 1 列」，全程無例外

## v1.115.0 (2026-11-30)

指定店舖模式的**多店舖群組**新增「同 Shop Nature 判定基準」：所選店舖跨多於一個 Shop Nature（如 Tourist 與 Non Tourist）時，原本每列按自己店舖的 Nature 判定「是否同Shop Nature的Top N%」與「vs 同Nature」對比，同一群組會同時對照兩個參照池。現可在側欄「🧭 同 Shop Nature 判定以哪一類計」改選某一類，全部列統一與該 Nature 的全部店舖比較。預設行為、欄名與數值完全不變。

### 規則

- **顯示條件**：多店舖群組（2 間或以上）且所選店舖的有效資料列跨 2 個或以上 Shop Nature 時才出現；選項＝「每間店自己的 Shop Nature（預設）」加群組內各 Nature（按 Tourist／Mix／Non Tourist 次序）。單選一間或只有一個 Nature 時不顯示
- **計算**：選定 Nature 後，「是否同Shop Nature的Top N%」（件數、金額）與「{群組} vs 同Nature Top N%」對比，全部列都與來源檔內該 Nature 的全部店舖（按所選分組）比較，Nature 空白的列亦一併判定；「是否{群組}的Top N%」不受影響
- **欄名不變**：仍為「是否同Shop Nature的Top N%」與「{群組} vs 同Nature Top N%」；所用基準標示於 `Summary` A2 與 `說明` 第五節，下載檔名加上 `_同{Nature}`（如 `…_多店群組_同Non Tourist_…`）
- **防呆**：候選清單與計算一律以有效資料列為準（剔除合計／註腳列與 117 - Marketing），故介面所列的 Nature 與計算所見一致；結果頁若側欄基準已改而未重新執行，會提示「請按 ⚙️ 執行報表轉換與分析」
- **應用內說明**：「使用說明」頁的指定店舖段落補充多店舖群組與同 Shop Nature 判定基準

### 實作

- `modes/shop_simplify.py`：`transform_shop_simplify_site()` 新增 `nature_basis`（預設 `None`＝原行為）；`shop_simplify_site_stats()` 新增 `nature_basis` 並記入 `stats["nature_basis"]`；`generate_excel_shop_simplify()` 新增 `nature_basis`，Summary A2 與說明第五節標示基準；新增 `shop_simplify_group_natures()`（介面用，列出所選店舖在有效列中的 Nature），經 `__all__` 由 `transformer.py` 轉出
- `modes/common.py`：抽出 `_valid_source_row_mask()`，`count_valid_source_rows()` 改用同一函式（行為不變）
- `views/analyzer_page.py`：群組模式新增 `shopslimsite_nature_pick` 選擇器；「目前設定」說明、結果頁指標卡說明、基準不一致提示、置頂與底部下載檔名同步
- `views/usage_page.py`、`README.md`、`README.public.md`：同步多店舖群組與同 Shop Nature 判定基準的說明

### 驗證

- `py -m pytest tests` → 1920 passed、4 skipped（新增 9 項：統一基準後的同 Nature 判定與對比欄、群組自身判定不受影響、預設仍為每列判定、統一以 Tourist 計、空白 Nature 列的判定、基準不在群組內時拋錯、Nature 候選次序與註腳／117 列排除、統計與 Excel 標示）
- 以 Streamlit AppTest（以樣本檔替換上傳元件）走完「指定店舖 → 多店舖群組 → 選 HA21＋HA02 → 執行」流程：選擇器只列出有效 Nature（Tourist、Non Tourist）與預設項；選定後執行，警告與結果卡片標示正確；改選基準未重算時出現不一致提示，改回預設並重算後提示與統一標示消失；切回單一店舖時選擇器隱藏，全部無例外
- 以 `By SKUxShop_110940603001_Blocked SKU_24Nov2026.xlsx` 跑 HA21＋HA02 的預設、Tourist、Non Tourist 三種情況並產生 Excel，統計、警告與 Summary A2 標示均正確

## v1.114.0 (2026-11-27)

Safety Stock Review 的 `SUMMARY` 工作表新增三個統計區塊，以 **Brand／Buyer／店舖** 為單位總結「店舖問題 SKU」：一眼看出多少個 Brand、Buyer、店舖有 ND 退場／Safety 設定不足／Safety 設定過高，再以兩張仿樞紐分析表的版面（列＝Buyer＞Brand、Site Code／Shop Name；欄＝問題類型 × 行數／加總 - Safety Qty Change）列出明細，代替人手以該表做樞紐分析。現有區塊 ①–④ 的欄位、次序與數字不變。

### 規則

- **統計來源**：三個區塊一律以「店舖問題 SKU」工作表同一批需行動列、同一「問題類型」為準——`Safety Qty Change > 0` → Safety 設定不足；`< 0` → Safety 設定過高；`= 0` 而有 ND 建議或已是 ND → ND 退場。故數字與該表、以及自行以該表做成的樞紐分析一致（三類互斥，相加等於總計）
- **⑤ 影響範圍統計（Brand／Buyer／店舖）**：三列 × 五欄——`總數`（統計範圍內不重複對象數）、`ND 退場`、`Safety 設定不足`、`Safety 設定過高`（有任何一列屬該類即計入，同一對象可同時計入多欄，故各欄相加不等於總數）、`無需行動`（該表沒有任何列）
- **對象鍵**：Brand／Buyer 以 `Brand`／`Buyer` 欄計（去首尾空白），店舖以 `Site Code` 計（與 `By Shop` 同一鍵）；鍵空白的列不計入該維度的對象數
- **⑥ 按 Buyer／Brand 統計**：每個 Buyer 一列小計（黃底粗體），其下按 Brand 分列明細（縮排、列入摺疊群組，Excel 左側可按「−」收合）；Buyer 與 Brand 各依名稱排序，缺值顯示「（空白）」
- **⑦ 按店舖統計**：每個 Site Code 一列（Shop Name 取該店第一個可解析名稱），依 Site Code 排序；表頭設自動篩選（範圍至最後一間店舖，總計列不在內，篩選時仍會顯示）
- **欄位**：ND 退場／Safety 設定不足／Safety 設定過高 各佔「行數」「加總 - Safety Qty Change」兩欄，最後一組為 `總計`（淺黃底）；只列出有需行動列的對象，沒有列的問題類型留白（與樞紐分析表相同）；末列 `總計`（淺藍底粗體）
- **篩選限制**：Excel 每張工作表只容許一個自動篩選範圍，故只設在列數較多的店舖表
- **欄寬**：SUMMARY 各區塊共用欄寬，`說明` 長句與區塊標題原本把 A／D／E 欄撐至 47–50；改設上限（A 欄 36、其餘 30），長句以自動換行顯示，令 ⑥⑦ 各欄均勻
- **畫面同步**：結果頁「🧮 分類交叉表」tab 顯示同三個區塊（Buyer 小計列黃底粗體）；「店舖問題 SKU」改為只建立一次，供樞紐分析與明細表共用

### 實作

- `modes/safety_review.py`：新增 `_ssr_entity_keys()`（Brand／Buyer／Site Code 鍵）、`_ssr_issue_frame()`／`_ssr_issue_wide()`（問題類型樞紐的底表與彙總）、`_build_combined_impact_summary()`（⑤，新增選用參數 `issues`）、`_build_combined_issue_pivot()`（⑥⑦，以 `by="buyer_brand"／"shop"` 切換）與 `_write_issue_pivot_block()`（兩層表頭、黃底小計、摺疊群組、自動篩選）；`_write_summary_sheet()` 新增 `impact_summary`／`buyer_brand_pivot`／`shop_pivot` 三個選用參數，未提供時只寫 ①②③④（舊呼叫方式相容），並在自動欄寬後套用欄寬上限；`generate_excel_combined()` 把 `_build_combined_shop_issues()` 的結果同時用於「店舖問題 SKU」與 SUMMARY ⑤–⑦
- `views/analyzer_page.py`：「🧮 分類交叉表」tab 在銷量 × 存貨分類之後顯示三個新統計
- `views/usage_page.py`、`README.md`、`README.public.md`：同步 SUMMARY 區塊說明

### 驗證

- `py -m pytest tests` → 1911 passed、4 skipped（新增 20 項：樞紐每列等於直接 groupby「店舖問題 SKU」、三層級對象數與樞紐表互相對照、只可增加模式、已是 ND／New SKU、空白鍵、空表與缺欄、Buyer＞Brand 小計結構、店舖表排序與 Shop Name、亂序或重複 index、版面（兩層表頭／黃底小計／摺疊群組／自動篩選範圍／欄寬上限）、端到端 Excel 與「店舖問題 SKU」對帳）
- 以 Streamlit AppTest 走一次上載 → 執行 → 結果頁流程，確認三個新區塊可渲染且無例外（過程中發現並修正 `Styler.apply` 不接受非唯一 index 的問題）
- 重新產生 `Safety SUMMARY 預覽_20261127.xlsx` 核對排版：⑥⑦ 總計等於「店舖問題 SKU」的列數與 Safety Qty Change 合計

## v1.113.0 (2026-11-26)

`說明` 工作表改寫為**店舖導向的填寫指引**：`SCT建議` 定位為「方便店舖判斷 RF／ND 的參考」，說明集中講店舖要填哪兩欄、怎樣看建議、留空怎樣處理，不再以 SCT 的設定情況表為主軸。

### 規則

- **讀者與語氣**：全頁以店舖為讀者，開首新增「一、店舖要做甚麼」，講明只需在 `Export` 填 `Shop 回覆新的NDRF`（RF／ND）與 `如果RF的Safety Qty`（只在 RF 時填），其餘欄位只供參考
- **SCT建議 的定位**：改寫為「參考，不是指令」，最終以 `Shop 回覆新的NDRF` 為準；三個值的意思改以店舖行動描述（建議優先／其次回覆 RF、可考慮回覆 RF）
- **留空**：由「由 SCT 按實際情況判斷」改為「由 Shop/OM 按實際情況判斷（例如 ND）」；`Item Status＝Discontinued` 一律留空維持不變
- **判定組合**：原「情況表」改為「三、SCT建議 的判定組合（本檔實際採用）」，明確標示供核對由來、店舖回覆時不用填；表格內容（4／16 種、SKU 數、實際寫入值）不變
- **段落次序**：一、店舖要做甚麼 → 二、SCT建議 是甚麼 → 三、判定組合 → 四、各值的意思 → 五、Top N% 判定與對比欄 → 六、顏色說明 → 七、Summary → 八、填寫回覆欄的注意事項
- **回覆欄注意事項**：改為店舖檢查清單（NDRF 只填 RF／ND、留空＝未回覆；Safety Qty 只限 RF；SCT建議 不需修改）
- **對比欄口徑**：原模式（兩個判定）的對比欄值改寫為「兩者皆是／僅店舖件數／僅店舖金額／兩者皆非」，不再誤用指定店舖模式的「僅店舖／僅同 Shop Nature」
- **顏色說明**：對比欄含意改為「兩個判定都屬 Top」，兩個模式通用
- **Summary 一節**：精簡為兩三句講用途（店舖不需要填寫），不再逐個區塊列出次序與配色（配色已在顏色說明覆蓋），減少店舖閱讀負擔
- 應用程式側欄「SCT建議」、執行 warning、使用說明與離線 16 情況設定表的「由 SCT 自行判斷」同步改為「由 Shop/OM 自行判斷」

### 實作

- `modes/shop_simplify.py`：重寫 `_write_shop_simplify_guide()` 的章節與文案（段落由 7 節增至 8 節）；`_shop_simplify_sct_series()` 等填寫邏輯不變
- `views/analyzer_page.py`、`views/usage_page.py`、`scripts/make_sct_suggestion_matrix.py`：同步留空語義與說明頁描述
- `tests/test_shop_simplify.py`：`test_guide_sheet_documents_sct_cases_and_colours` 新增店舖導向斷言（標題、參考定位、NDRF 填法、Shop/OM 判斷、不再出現「由 SCT 按實際情況判斷」）

### 驗證

- `py -m pytest tests/test_shop_simplify.py` → 150 passed
- 重新產生 `說明頁預覽_20261126.xlsx` 核對排版（HKT 頁尾、版本 1.113.0）

## v1.112.0 (2026-11-26)

「店舖精簡SKU模式(指定店舖)」新增**多店舖群組**：可勾選幾間店舖（例如新舖＋同區老舖），合併成一個池計算 Top N%，代替只能指定單一店舖——新舖銷量未夠時，不會把全部 SKU 判成 Top。

### 規則

- **指定方式**：側欄新增「🏪 指定方式」，可選 **單一店舖**（原有行為，預設）或 **多店舖群組（視為同一區域）**；後者以多選列出 `Site Code`（可輸入篩選），至少 2 間，選 1 間時計算方式與單一店舖相同
- **合併計算**：所選店舖的 `Sold Qty (P90D)`（件數）與 `Net Sales (P{N}D)`（金額）先按 `(所選分組, SKU)` **加總**，再按分組累計 Top N%——同一 SKU 在多間所選店舖的數字會先合併，四條判定欄（店舖／同Nature × 件數／金額）都用同一個池；分類之間仍不互相擠佔，同一銷量／金額整組納入或排除
- **輸出範圍**：所選店舖的全部 SKU 列（以 `Site Code` 區分），其餘店舖不列入
- **欄名**：預設以「+」串接實際店碼（`是否HA21+HA47的Top 80%（件數）`、`HA21+HA47 vs 同Nature Top 80%（件數）`）；可輸入「🏷️ 群組名稱」（如「柴灣區」）自訂，判定欄與對比欄即用該名稱。單一店舖（或只選 1 間）時自訂名稱不生效，欄名一律用店碼，既有欄名契約完全不變
- **同 Shop Nature 判定**：改為按**每列店舖自己的 Shop Nature** 取值（單店時只有一個 Nature，結果與舊版相同）；群組跨多個 Nature 時各店按自己的 Nature 比較，並列 warning；該列 Nature 空白時，同 Nature 與對比欄留空（不再整欄留空）
- **找不到的店舖**：所選店碼在清理後沒有資料列時**略過該店**並列 warning（判定欄名只用實際存在的店碼），不再整體報錯；全部所選店舖都找不到才停止並提示；店碼大小寫不敏感比對沿用原有做法並列 warning
- **Summary／說明頁**：`Summary` A2 與 `說明` 概況在多店時列為「指定店舖 N 間（HA21、HA47）」（超過 5 間以「…」收尾），單店維持「指定店舖 HA21」
- **下載檔名**：多店時為 `I14 店舖精簡SKU模式_{群組名}_Top{N}_{PxxD}_多店群組_{YYYYMMDD_HHMM}.xlsx`，單店仍為 `…_指定店舖_…`；群組名含 `\ / : * ? " < > |` 時以「-」取代，避免存檔失敗

### 實作

- `modes/shop_simplify.py`：新增 `_shop_simplify_site_codes()`（店碼清單正規化：去空白、大小寫不敏感去重）、`_shop_simplify_site_label()`（單店用店碼、多店用自訂名或「+」串接）、`_shop_simplify_site_scope_text()`（warning 用的範圍文字）、`_shop_simplify_site_codes_text()`（Summary／說明頁短標示）與 `_SHOP_SIMPLIFY_SITE_SEPARATOR`
- `transform_shop_simplify_site()`：`site_code` 改為接受單一店碼或店碼清單，新增 `group_label`；逐個店碼比對（精確 → 大小寫不敏感 → 略過並列 warning），以 `sites.str.upper().isin(...)` 一次篩出所選店舖；同 Nature 判定改為 `nature_keys_by_value` / `nature_value_keys_by_value` 逐個 Nature 計算，再按每列的 `Shop Nature` 映射，Nature 空白列以 `Series.where` 留空
- `shop_simplify_site_stats()`：接受店碼清單與 `group_label`；新增 `sites`（結果檔實際店碼）與 `site_count`，`site` 改為判定欄使用的群組名；`nature` 改為列出不重複值（>3 個以「…」收尾）
- `views/analyzer_page.py`：側欄加「指定方式」電台鈕與多選店舖、群組名稱輸入（`shopslimsite_scope`／`shopslimsite_sites_pick`／`shopslimsite_group_name`）；結果頁標題、指標卡、說明文字與下載檔名按單店／多店切換，檔名加 `re.sub` 過濾非法字元

### 驗證

- `py -m pytest tests` → 1891 passed、4 skipped（新增 15 項：合併池判定、單店 vs 群組的 D 反轉、金額口徑同一池、同 Nature 全 Nature 分母、跨 Nature 逐列映射、空白 Nature 留空、自訂群組名、只選一間保留店碼、缺店略過、全部缺店報錯、大小寫重複去重（轉換與統計各一）、stats 店碼清單、Excel 判定欄保持顯示、Summary／說明頁列店碼與分組口徑）
- 手動核對 `說明` B2 與 `Summary` A2：多店時顯示「2 間店舖（HA21、HA47）」且無重複店碼

## v1.111.0 (2026-11-24)

`Summary` 版面美化：加顏色分類、格線與按內容自動換算的欄寬，令十幾個區塊一眼分得開、捲動時不會迷路（資料、欄名、列次序、零值留空與百分比口徑完全不變）。

### 版面

- **標題**：A1 為「店舖精簡SKU模式 — Summary」（15pt 深藍 `1F3864`），A2 為本次輸出概況——`共 N 列 SKU｜指定店舖 HA21（多店時為「N 間店舖」）｜Top 80%｜金額視窗 Net Sales (P85D)（85 日）｜每個區塊先列計數、再列佔比`；A3／A4 的第一個區塊位置不變（既有版面與測試依賴）
- **區塊標題**：11.5pt 深藍加粗、列高 20，仍寫在 A 欄並向右跨越空白欄，長標題不被截斷
- **表頭顏色分類**（與 `Export` 同一顏色語言）：計數區塊藍底 `D9E2F3`、佔比區塊灰底 `E7E6E6`；欄標籤「是／RF」綠 `CCFF99`、「否／非Top」灰 `F2F2F2`、「Discontinued／ND」淡紅 `FFC7CE`、四象限另分 `RF - 非Top` 淺綠 `EAF7DD`／`ND - 非Top` 淺粉 `FBE2E5`；`SCT建議` 沿用既有分類色（首選RF `CCFF99`／次選RF `FFEB9C`／建議RF `FFCC99`／需由Buyer決定 `FFF2CC`／留空 `D9D9D9`）；交叉區塊的複合欄名（如「Active - ND」）按結尾的 RF／ND 上色
- **格線**：所有表頭與資料格加四面細框線（`BFBFBF`），零值留空的格照樣畫框線，令每個區塊是一張完整的表；關閉預設格線避免與框線重疊
- **數值**：置中、計數用千分位 `#,##0`、佔比維持 `0.0%`；總計列加粗並在頂部加一條較粗框線（`808080`），不填色以免與分類色混淆
- **欄寬**：A 欄按最長列標籤換算（32–48 字元，預設 32）；其餘各欄按該欄最長表頭換算（11–22 字元），長欄名（如「Discontinued - 其他」）自動加闊並靠換行顯示，不再出現 8.29 這種夾硬塞的窄欄
- **檢視**：凍結 A 欄（捲動到右邊仍見 `Adj. MCH1`）、縮放 90%、分頁標籤用 Summary 表頭藍色

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SUMMARY_*` 版面常數、`_shop_simplify_summary_text_width()`（中日韓字元以 1.9 字元計）、`_shop_simplify_summary_fill()`、`_shop_simplify_summary_border()`、`_shop_simplify_summary_column_fill()`（含複合欄名的 RF／ND 後綴比對）
- `_shop_simplify_summary_block()` 新增 `widths`／`header_fill` 兩個參數：逐格上框線、填色、對齊與數字格式，並累計每欄最長顯示寬度；`row_fills`（SCT建議 分類）優先於欄標籤分類色，總計列不填色
- `_write_shop_simplify_summary()`：加 A1／A2 標題列、記錄欄寬、移除舊的固定欄寬清單、關閉預設格線、凍結 `B1`、設定縮放與分頁顏色；第一個區塊（× Item Status）保留 A3／B3／A4 既有位置，只套用同一套表頭與框線樣式（B3 的「欄標籤」改為 9pt 灰色斜體小標註）

### 驗證

- 259 列模擬資料（10 個 `Adj. MCH1` 分類、Active／Discontinued、RF／ND／空白、SCT建議 157 列）匯出後以 Excel 轉 PDF 逐頁檢視：8 欄交叉區塊與四象限區塊的表頭全部完整顯示，無截字或疊字；欄寬 A 32、其餘 11–21.3
- `py -m pytest tests` → 1875 passed、4 skipped（新增 1 項：標題列、表頭分類色、框線、數值對齊與格式、總計列樣式、佔比區塊底色、複合欄名上色、欄寬範圍與凍結）

## v1.110.3 (2026-11-24)

`Summary` 在每個計數區塊之後新增同名「佔比 - SKU：…」區塊，直接看分佈百分比，毋須自行用計數換算。

### 規則

- 每個計數區塊緊接一個佔比區塊：欄名、列次序、顏色標註與版面完全相同，數值改為百分比（格式 `0.0%`）
- 分母＝該區塊總計（該區塊全部列 × 全部欄的 SKU 數），故總計列各欄為該欄佔比、右下角恆為 `100.0%`
- 零值照舊留空（不顯示 `0.0%`），與計數區塊一致；計數區塊本身完全不變
- 套用全部區塊：`Item Status`、`Item Status × RP Type`、`RP Type`、`SCT建議` 三個、四個 Top N% 判定、四個四象限

### 實作

- `_shop_simplify_summary_block()` 新增 `as_percent=False`：同一版面按 `count / grand` 寫入並設 `number_format = "0.0%"`（`grand` 先由 counts 計出，故總計列可正確顯示各欄佔比）
- `_write_shop_simplify_summary()` 新增內部 `block_pair()`，一次寫計數與佔比兩個區塊；SCT 交叉區塊以 `rows=sct_row_order` 保留「列＝各建議值」的次序
- 說明頁第六節加註佔比區塊的版面、分母與格式；README×2、`views/usage_page.py` 三處說明同步

### 驗證

- 4 列實測（3 Active／1 Discontinued）：`佔比 - SKU` 為 `75.0%`／`25.0%`、總計列 `75.0%`／`25.0%`／`100.0%`，全部 `0.0%` 格式；計數區塊維持 `3／1／4`
- `py -m pytest tests` → 1875 passed、4 skipped（新增 1 項：佔比區塊版面、數值、格式與每個計數區塊均有對應佔比版本）

## v1.110.2 (2026-11-24)

修正填寫表把來源檔尾部雜列當成 SKU：使用者忘記刪除 Column A 的 `Total` 合計列與 `Applied filters: …` 註腳列時，`SKU` 為空白的列經 `astype(str)` 變成字串 `nan`，被當成一個叫「nan」的 SKU 寫入下表（截圖可見 SKU=`nan`、SKU Desc=`Applied filters: Brand is GBS`、現時Safety Qty=0）。

### 修正

- `modes/safety_review.py`：新增 `_SSR_TARGET_SKIP_LABELS`／`_SSR_TARGET_SKIP_NOTE_KEYWORD`／`_ssr_junk_row_mask()`——以原 series 的 `isna()`（不再靠 `astype(str)`）判斷空白，並涵蓋 `nan／None／<NA>／Total／Grand Total／Subtotal／總計／合計／小計` 與含 `Applied filters` 的文字
- `_build_combined_target_template()`：改為 `_ssr_junk_row_mask(SKU) | _footer_row_mask(df)`。後者為全系統原有準則（檢查 Buyer／Item_Shop／Column A），且不會誤刪「Total Care 洗髮水」這類品名；另在組合後再檢查 Brand／SKU Desc／Buyer／Vendor MC 是否含 `Applied filters`，作第二重保險
- 略過的列數寫入 `DataFrame.attrs["dropped_rows"]`，介面顯示「已略過 N 列空白／Total 合計／Applied filters 註腳列」
- `_ssr_read_target_file()`：同樣改用 `_ssr_junk_row_mask()`，上載的清單尾部有 Total／註腳列亦不會產生「目標數量空白」的假 warning

### 驗證

- `py -m pytest tests` → 1874 passed、4 skipped（新增 2 項：範本略過 Total／Applied filters 列且保留「Total Care 洗髮水」；清單讀取略過註腳列）
- 以截圖情境實測：3 列來源（Total／正常 SKU／Applied filters）→ 只餘 1 隻 SKU，現時Safety Qty 1,990，`dropped_rows=2`

## v1.110.1 (2026-11-24)

指定總量分配的「方法二」改為**自動帶入來源檔的 SKU**：此前是一張空白表，要使用者自己抄 SKU、再自己查現時 Safety。現在上傳 By SKUxShop 檔後，表格直接列出每個 SKU 的 Brand／SKU／SKU Desc／Vendor MC／Buyer／現時Safety Qty，只留最後一欄「Target Safety (全線合計)」可編輯。

### 規則

- 一個 SKU 一列（同一 SKU 跨店舖只出現一次），按 Brand、SKU 排序
- `現時Safety Qty` ＝ 該 SKU 在**本次上傳資料全部店舖**的 `Adj. Safety Stock` 合計，與分配所用口徑一致
- `Brand`／`Vendor MC`／`Buyer` 取該 SKU 首個非空值；來源寫成字串 `None`／`nan` 者視作空白
- `SKU Desc`：來源已有「SKU Desc」欄時直接沿用；否則由 `Item_Shop` 解析。Item_Shop 有兩種寫法——`{Desc}-{SiteCode}` 走共用 `_extract_sku_desc`，`(Brand) {SKU}-{Desc}-{Shop}` 沒有 Site Code，故新增後備：去掉「(品牌)」與前置 SKU、再去掉最後一段（店舖名）
- `Target Safety (全線合計)` 預設 0；只有這一欄可編輯，其餘欄位唯讀
- SKU 空白或無法辨識的列不納入；來源缺欄時對應欄留空
- 上載 Target 清單時（方法一），方法二表格不再顯示，避免兩邊數值混淆

### 效能

- 表格按上傳檔快取（`last_uploaded_key|len(df_input)`），同一份檔只建一次，互動時不重跑 groupby
- SKU 正規化與「現時 Safety」合計全走向量化；`SKU Desc` 只解析不重複 SKU，成本與店舖數無關
- SKU 超過 1,000 隻時提示改用方法一（表格過大難以操作）

### 實作

- `modes/safety_review.py`：新增 `_SSR_TARGET_CURRENT_QTY_COLUMN`、`_SSR_TARGET_TEMPLATE_COLUMNS`、`_ssr_target_desc()`、`_build_combined_target_template()`
- `views/analyzer_page.py`：方法二改為讀取快取模板；`disabled` 只開放 `SKU` 與 Target 欄（其餘唯讀）；讀回時改用向量化篩選（只取 Target > 0 的列），不再逐列 `iterrows`

### 驗證

- `py -m pytest tests` → 1871 passed、4 skipped（`tests/test_safety_target.py` 加 3 項：自動帶入欄位與合計、SKU Desc 兩種寫法、空來源）
- 以截圖格式實測：`(GBS) 107072302002-HONLUNG ZUOGU SHENGJING TONG Oi, V2, 40MLHB83-新加坡專` → SKU Desc 正確取出、兩間店 Safety 合計 200、Vendor MC 的 `None` 顯示為空白

## v1.110.0 (2026-11-24)

**Shop Blocked Qty (CM) 全模式自動扣減**：店舖投訴已完成退貨，但係統計算的 `Shop Stock Qty (CM)` 未扣數（例如 HB97 有 16 件待退，仍然當作有貨）。PowerBI 已於 `By SKUxShop` 新增 `Shop Blocked Qty (CM)`（店舖已安排退貨的件數），本版改為所有模式在清理階段自動扣減，並同步調整 `Shop Stock Value (CM)`。

### 計算規則

- **件數**：`Shop Stock Qty (CM)` 淨值 ＝ max(0, `Shop Stock Qty (CM)` − `Shop Blocked Qty (CM)`)，扣減後為 0 的列不會再被任何模式當作有貨
- **金額**：`Shop Stock Value (CM)` 按「扣減後件數 ÷ 原件數」同一比例調減（單位成本不變）；原件數為 0 或負數時 Value 原樣保留，交由介面提示核對
- **異常**：`Blocked` 大於現有件數時按 0 件計（Value 同步按比例調至 0；原件數為 0 時 Value 不變），並於上載後另行提示（不靜默處理）
- **原欄保留**：`Shop Blocked Qty (CM)` 不改動，RAW／Export 原樣帶出供與 PowerBI 對帳；RAW 欄序緊隨 `Shop Stock Qty (CM)`
- **相容**：欄位不存在或全為 0 時，行為與舊檔完全相同；PowerBI 自行計算的 `Shop Stock Status`／`Excess Stock Qty`／`Turnday (P90D Qty)` 等衍生欄不會跟隨重算（已在 README 註明）

### 實作

- `modes/common.py`：新增 `_SHOP_BLOCKED_QTY_COLUMN／_SHOP_STOCK_QTY_COLUMN／_SHOP_STOCK_VALUE_COLUMN`、`_shop_blocked_qty_parts()`、`_apply_shop_blocked_qty()`、`shop_blocked_qty_summary()`；`_clean_dataframe()` 新增 `apply_shop_blocked=True`，在篩選後原地扣減（避免 80 萬行寬表再複製一份），並將 `Shop Blocked Qty (CM)` 加入 `RAW_COLUMN_ORDER_NAMES`
- `modes/shop_simplify.py`：`transform_shop_simplify()` 新增 `apply_shop_blocked=True`；指定店舖變體外層已扣一次，內層呼叫傳 `False`，避免重複扣減；說明頁第七節加註本檔扣減列數、件數與 Value 處理
- `views/analyzer_page.py`：上載後新增提示卡（扣減列數、件數、金額；異常列 warning）
- `views/usage_page.py`：操作流程下加全域說明

### 驗證

- 新增 `tests/test_shop_blocked_qty.py` 11 項：比例扣減、無欄／全 0 不變、缺 Value 欄、Blocked 大於庫存、Summary 統計（含剔除 Total／註腳列）、P90D 0 Sales 排除全數待退列、RAW 輸出淨值並保留原欄、指定店舖不重複扣減
- `py -m pytest tests` → 1868 passed、4 skipped
- 用 `By SKUxShop_110940603001_Blocked SKU_24Nov2026.xlsx` 實測：51 個明細列中 49 列有待退，合計 224 件；`Shop Stock Qty (CM)` 234 → 10 件，`Shop Stock Value (CM)` $34,620.30 → $1,479.50，無異常列（尾部 Total 列已剔除，不重複計算）
- 未 commit／未 push

## v1.109.13 (2026-11-24)

指定總量分配（Target Safety）改為**上載清單為主**：前線慣常逐隻 SKU 輸入 Target（一行一隻），並已有一份含 `Brand／SKU／SKU Desc／Vendor MC／Buyer／現時Safety／我想輸入的Safety Qty` 的檔案，逐格在網頁填寫不現實。上載後系統即時讀取並核對，確認無誤才執行計算。

### 上載與讀取

- 側欄「🎯 指定總量分配」新增 `📄 上載 Target 清單（.xlsx／.csv）`；下方原表格保留，但上載成功時停用（以清單為準）
- **欄名自動辨認**：先經 `_ssr_column_key` 正規化（NFKC 全形轉半形、去空白與括號等標點、轉小寫），故「現時 Safety」「現時Safety」「Safety Stock (現時)」「Adj. Safety Stock」都命中同一欄；`我想輸入的Safety Qty` 亦接受 `Target Safety`／`目標Safety`／`新Safety` 等寫法
- **只有 `SKU` 與目標數量為必要**；`Brand／SKU Desc／Vendor MC／Buyer` 只作顯示，`現時Safety` 只作核對
- **Excel 逐頁尋找**：不假設資料在第一頁，改為逐個工作表找同時具備 `SKU` 與目標數量欄的一頁，故可另加「填寫說明」頁（範本檔示範）
- **CSV 編碼**：UTF-8 失敗自動試 UTF-8-SIG 與 Big5（Excel 另存的繁體 CSV 常見）
- **清理**：容許千分位逗號；略過 SKU 空白或「總計／合計／Total／Grand Total」列；目標數量空白、非數值或 ≤ 0 的列略過；同一 SKU 重複出現以最後一筆為準。各項均列 warning，不是靜靜丟棄

### 上載後的核對（執行前）

- 讀取摘要：隻數、目標合計、實際識別到的欄位
- 預覽前 20 列
- **SKU 覆蓋**：`N／M 隻在本次資料找到`，找不到的逐隻列出（可能寫錯 SKU、全線為 ND、或被 Shop Nature 篩選剔除）
- **現時Safety 差異**：清單合計 vs 本次資料全線合計、幾隻不同；有差異時展開可看差異最大的 50 隻（按絕對值排序），提示可能來自不同快照
- 核對結果只作顯示，不影響分配；分配一律以清單的目標數量為準

### 其他

- 說明頁 ① 參數加註來源（上載清單／表格填寫）
- 新增範本 `Target Safety 清單範本_20261124.xlsx`（`Target` 頁 7 欄＋3 列示例、`填寫說明` 頁 11 條）
- `modes/safety_review.py` 新增 `_SSR_TARGET_FILE_CURRENT_COLUMN`、`_SSR_TARGET_FILE_ALIASES`、`_ssr_column_key()`、`_ssr_normalize_target_columns()`、`_ssr_read_target_file()`
- `views/analyzer_page.py`：上載區、讀取摘要、SKU 覆蓋與現時Safety 核對、表格停用邏輯；`stats` 帶入 `target_safety_source`

### 驗證

- `py -m pytest tests` → 1857 passed、4 skipped（`tests/test_safety_target.py` 加 5 項：欄名正規化、CSV 別名與清理、xlsx 多頁選頁、缺欄訊息、清單驅動分配）
- 用範本檔實測讀取：3 隻 SKU 全數識別，`現時Safety` 與目標數量正確，無 warning

## v1.109.12 (2026-11-24)

Safety Stock Review 新增 **指定總量分配（Target Safety）**：公司強制大幅增加／減少 Safety 時（例如配合大堆頭陳列、推廣期），可直接指定某 SKU 的**全線 Safety 合計件數**，由系統分配到每間 RF 店。此前的引擎是由下而上計（每店按自己銷量計，全線加起來是多少就多少），無法指定總數；用現有參數亦到不到指定值（例：現時 Safety 500、月銷 2,000 → 建議值最多 1,000，要到 3,000 只能把 OOS Rate 拉到 150%，但那是全線所有 SKU 一齊變）。

### 規則

- **只覆寫被指定的 SKU**，其餘 SKU 一律按原有計算基準（月銷倍率／周轉天數）計算，兩者可同時使用
- **分配權重＝各半**：50% ×（該店 `Sold Qty (P90D)` ÷ 同 SKU 合計）＋ 50% ×（該店現有 `Adj. Safety Stock` ÷ 同 SKU 合計）；某一半合計為 0 時該半不參與，兩半皆為 0 時退回均分
- **取整用最大餘數法**（與調貨段 R7 同一準則），每個 SKU 的分配總和恆等於指定值
- **RP Type＝ND 的店舖不參與**（ND＝不執行自動補貨，Safety 必須為 0）
- 分配值**直接取代**該 SKU 的建議值：不受 Overstock Cap／OOS Floor 上限限制，亦不受「只可增加」限制（否則指定值永遠達不到）；逐店落差寫入 `Target 分配提示`（`超出庫存上限 X=…`／`低於缺貨底線 Y=…`，兩者皆有時以「；」分隔）
- 指定總量分配的列不再同時給「轉 ND／歸零」建議（兩者互相矛盾），`New SKU (3 Month)` 標記保留
- 指定總量分配的列不標示「最低 3 件保底」原因（建議值由公司指定，非保底決定）

### 介面與輸出

- 側欄新增「🎯 指定總量分配（Target Safety，選用）」展開區：兩欄表格（`SKU`／`Target Safety (全線合計)`），可動態增行；收合後仍顯示「已指定 N 個 SKU，合計 X 件」
- `RAW` 新增三欄（置於 `Recommend Safety Stock Turnday` 之後，原有欄序不變）：`Target Safety (全線合計)`、`Safety 分配佔比`（%）、`Target 分配提示`；未啟用時三欄不出現，不留空欄
- `SUMMARY` 新增區塊 **④ 指定總量分配（Target Safety）逐 SKU 對帳**（只在有指定 SKU 時出現）：SKU／Target 全線合計／已分配／差額／參與店舖數／超出庫存上限店數／低於缺貨底線店數＋總計列
- `說明` 頁：① 參數新增「指定總量分配 (Target Safety)」（列出 SKU 與件數）、② 核心邏輯新增分配公式、③ 工作表導讀更新 SUMMARY 與 RAW、④ 提示新增臨時性質提醒

### 實作

- `modes/safety_review.py`：新增 `_SSR_TARGET_TOTAL_COLUMN／_SSR_TARGET_SHARE_COLUMN／_SSR_TARGET_NOTE_COLUMN／_SSR_TARGET_WEIGHT_SOLD／_SSR_TARGET_WEIGHT_SAFETY／_SSR_TARGET_BASIS_LABEL`；`_ssr_normalize_target_map()`（接受 dict／tuple 清單／DataFrame，SKU 以 `_safe_sku` 正規化）、`_ssr_largest_remainder()`、`_ssr_target_weight_series()`、`_apply_target_safety()`、`_build_combined_target_summary()`；`_add_combined_recommendation_columns()` 與 `transform_combined()` 新增 `target_safety` 參數（預設 `None`，舊呼叫完全不變）；`_write_summary_sheet()` 新增 `target_summary`；`_CHANGE_CAT_DESC["減少"]` 加註「或指定總量分配的列」
- `views/analyzer_page.py`：新增指定總量輸入表與摘要 caption；`stats` 帶入 `target_safety` 供說明頁照錄
- 未指定 SKU 的既有輸出（含欄序、數值、warning）完全不變

### 驗證

- `py -m pytest tests` → 1852 passed、4 skipped（新增 `tests/test_safety_target.py` 13 項：最大餘數法、各半權重與退化情況、輸入正規化、只覆寫指定 SKU、ND 排除、低於現有 Safety 的「減少」、ND 建議清理、提示欄、SUMMARY ④、端到端 warning）
- 15 列合成資料實測：SKU `100001` 8 間 RF 店分配 849／566／453／340／283／226／170／113＝3,000（ND 店不參與）；SKU `100003` 指定 200 → 91／67／42＝200 並正確顯示「減少」；未指定的 SKU `100002` 數值完全不變
- 預覽檔：`Target Safety 分配預覽_20261124.xlsx`

### 已知限制

- 此類 Safety 屬臨時性質，陳列期完結後需自行調回；否則下一次 Review 會計出「需減少」（本期未做有效期與還原清單，經確認暫不需要）

## v1.109.11 (2026-11-24)

Buyer 為 `123 - Cara Tsoi` 且 `RP Type`＝`ND` 的 SKU，`SCT建議` 不再自動建議轉 RF，改為標示「需由Buyer決定」並以淺黃底標示。該 Buyer 旗下貨品有機會屬受限制 SKU（例如只限澳門出售），須由 Buyer 拍板。

### 規則

- `Buyer`＝`123 - Cara Tsoi`（比對忽略大小寫、前後空白與「-」兩側空白）且 `RP Type`＝`ND`（忽略大小寫）→ `SCT建議` 寫入「需由Buyer決定」，不套用 16／4 情況表
- 兩個模式（店舖精簡SKU模式、指定店舖變體）同時生效；`Item Status`＝`Discontinued` 仍然優先留空
- `Export` 該格填淺黃底 `#FFF2CC`；`Summary` 的 `SCT建議`、`SCT建議 × Item Status`、`SCT建議 × RP Type` 三個區塊會自動多出「需由Buyer決定」欄／列，同樣以淺黃底標示
- 說明頁：第一節、第二節註解、第三節（改成「SCT建議 的值與留空」，數值改由實際欄位統計）、第五節顏色表、第七節注意事項均加註此規則

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER／_VALUE／_FILL`、`_shop_simplify_buyer_nd_mask()`、`_shop_simplify_sct_mark_buyer_nd()`；兩個 transform 在情況表之後、停售品留空之前套用；warning 加註標示列數
- 移除說明頁已無用的 `case_rows` 收集（第三節改由 `sct_series` 直接統計）

### 驗證

- `py -m pytest tests` → 1839 passed、4 skipped（新增 2 項：兩個模式的值與顏色、Buyer 比對容錯）
- 5 列實測：Cara Tsoi＋ND→「需由Buyer決定」（`FFF2CC`）、Cara Tsoi＋RF→首選RF、其他 Buyer＋ND→首選RF、Cara Tsoi＋ND＋Discontinued→留空；`Summary` 區塊 首選RF `[2]`、需由Buyer決定 `[2]`、總計 4

## v1.109.10 (2026-11-24)

說明頁的時間改用香港時間（HKT）。此前頁尾以 `datetime.now()` 取伺服器所在時區，部署在雲端（UTC）時會比香港慢 8 小時；同一原因亦令 HKT 凌晨執行的金額視窗退回一日。

### 修正

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_HKT_TZ`（固定 UTC+8，香港不設夏令時間，亦不依賴 `tzdata`）與 `_shop_simplify_now_hkt()`
- 說明頁頁尾改為「本頁由系統自動產生：YYYY-MM-DD HH:MM（HKT）｜版本 x.y.z」，時間明確標示 HKT
- `_shop_simplify_net_sales_window()` 未指定 `data_date` 時改用 HKT 的「今天減一日」：HKT 00:00–08:00 執行時（UTC 仍是前一日），金額視窗日數不再少一日（例如 HKT 12 月 1 日 00:30 執行仍為 `P91D`）

### 驗證

- `py -m pytest tests` → 1837 passed、4 skipped（新增 2 項：HKT 時區偏移；固定 HKT 時刻下頁尾與預設數據截止日）
- 重新產生 `說明頁預覽_20261124.xlsx`，頁尾為「本頁由系統自動產生：2026-11-24 11:17（HKT）｜版本 1.109.10」

## v1.109.9 (2026-11-24)

`Summary` 的 SCT建議 統計由一個區塊擴為三個，並以顏色標註建議等級：新增「SCT建議 × Item Status」與「SCT建議 × RP Type」兩個交叉區塊，直接看出每個 MCH1 內首選RF／次選RF／建議RF／留空各有多少 Active、多少停售、多少 RF／ND。

### Summary 新增

- ⑥ × `SCT建議`：欄名按建議值填色（首選RF 綠 `#CCFF99`、次選RF 黃 `#FFEB9C`、建議RF 橙 `#FFCC99`）
- ⑦ `SCT建議 × Item Status`：列＝各建議值（另加「（留空）」一行，灰 `#D9D9D9`），欄＝區塊①的狀態（Active／Discontinued／Pending／Pending-S），列名按值填色
- ⑧ `SCT建議 × RP Type`：同上，欄為 RF／ND（有其他值時加「其他」）
- 三個區塊只在 `SCT建議` 有值時出現；零值照舊留空、每區塊底部有「總計」列；`SCT建議` 全空（未啟用自動填寫）時 `Summary` 與之前完全相同
- 其餘區塊（Item Status／Item Status × RP Type／RP Type／四個 Top 判定／四個四象限）與 `Export` 完全不變

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_FILLS`（建議值 → 底色）與 `_SHOP_SIMPLIFY_SCT_BLANK_LABEL = "（留空）"`；`_shop_simplify_summary_block` 加選填 `row_fills`／`column_fills`（按標籤填色，未列出的標籤不著色）；`_write_shop_simplify_summary` 的 2b 改為 2b＋2c＋2d，以 `_shop_simplify_summary_counts` 按建議值分組
- `_write_shop_simplify_guide`：顏色表加四行 SCT 分類色；第六節區塊次序加入兩個交叉區塊

### 驗證

- 6 個 SKU（4 Active／2 Discontinued、4 RF／2 ND）實測：× Item Status 區塊 首選RF `[2, —]`＝2、（留空）`[2, 2]`＝4、總計 `[4, 2]`＝6；× RP Type 區塊 首選RF `[2, —]`、（留空）`[2, 2]`、總計 `[4, 2]`＝6
- 顏色：首選RF 的列名與欄名為 `CCFF99`、留空列名 `D9D9D9`、總計列不填色
- `py -m pytest tests` → 1835 passed、4 skipped（新增 1 項：兩個交叉區塊的數值、欄序與填色）

## v1.109.8 (2026-11-24)

側邊欄頁尾署名調整，計算邏輯、資料契約與匯出報表零變動：

- **UI: 側邊欄頁尾卡片** — `views/analyzer_page.py` 依次顯示「I14 報表計算工具 v1.109.8」／「最後更新：YYYY-MM-DD HH:MM (HKT)」／「Developed by Ricky Yue」；移除「Powered by Streamlit」
- **頁尾「最後更新」時間** — 新增 `views/analyzer_helpers.py::app_last_updated_hkt()`：取根目錄、`views`、`modes` 內 `.py` 最新的修改時間並轉為香港時間（UTC+8）；不寫死日期，換版後頁尾自動更新；容器映像的 COPY 保留來源檔案時間，雲端部署則為 checkout 時間；讀不到任何 `.py` 時退回目前時間（HKT），頁尾不會留空
- **UI: 主頁底部頁尾** — 同一頁最底部的一行署名移除「Streamlit」，只保留系統名稱、版本與作者
- **測試** — `tests/test_analyzer_helpers.py` 新增 2 項：取最新 `.py` 修改時間且忽略非程式碼檔案；無 `.py` 時按傳入時間退回
- **驗證** — `py -m pytest tests` → 1834 passed、4 skipped；Streamlit AppTest 實際渲染頁尾為「I14 報表計算工具 v1.109.8 ／ 最後更新：2026-11-24 10:49 (HKT) ／ Developed by Ricky Yue」，全頁不再出現「Streamlit」字眼
- Change: `version.py` 1.109.7 → 1.109.8

## v1.109.7 (2026-11-24)

`SCT建議` 新規則：**Item Status＝`Discontinued` 的 SKU 一律留空**，不套用情況表（即使 Top 判定命中首選RF／次選RF／建議RF）。停售品交由 SCT 按實際情況另行判斷，避免自動建議把已停售貨品推向 RF。兩個模式（多店輸出、指定店舖）同時生效。

### 規則

- 比對忽略大小寫與前後空白（`Discontinued`／`discontinued`／`  discontinued  ` 均命中），與 Export 紅色底的判定同一準則
- 只影響 `SCT建議` 一欄；Top 判定、對比欄、顏色與 `Summary` 其他區塊完全不變
- `Summary` 的「計數 - SKU：SCT建議」只計有值的列，故停售品不會出現在該區塊
- 沒有 `Item Status` 欄、或該欄沒有 Discontinued 時，行為與之前完全相同
- 匯出後的 warning 會列出被留空的列數；若全部列都是停售品，warning 改為提示「一律留空，由 SCT 自行判斷」

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_SKIP_STATUS = "Discontinued"` 與 `_shop_simplify_sct_skip_discontinued(df, series)`（回傳新序列與被留空列數）；`transform_shop_simplify` 與 `transform_shop_simplify_site` 在填寫後套用，warning 加入停售列數
- `_write_shop_simplify_guide`：情況表註解補「Item Status＝Discontinued 的 SKU 不套用情況表，一律留空，故該情況會顯示『（部分留空）』」，「留空」一項亦註明停售品
- 兩個轉換函數的 docstring 同步說明此規則

### 驗證

- 四個 SKU（A `Active`、B `Discontinued`、C `  discontinued  `、D `Active`）實測：兩個模式都是 A 首選RF、B／C 留空；warning「共 1 列（Item Status＝Discontinued 的 2 列一律留空）」
- `Summary` 的 SCT建議 區塊總計 1，與實際有值列數相同
- `py -m pytest tests` → 1832 passed、4 skipped（新增 1 項：兩個模式的停售留空、大小寫與空白比對、warning 與 Summary 計數）

## v1.109.6 (2026-11-24)

店舖精簡SKU模式的匯出檔新增**第一張工作表「說明」**：按本檔實際結果列出 SCT建議 的填寫規則（16 種／4 種情況，每種情況的 SKU 數與實際寫入值）、三個值的分佈、Top N% 與對比欄口徑、顏色對照、`Summary` 區塊次序與回覆欄注意事項，並在頂部列出本次輸出的列數、店舖數目、Top 比例與金額視窗。兩個模式（多店輸出、指定店舖）共用；`Export` 與 `Summary` 的欄位、顏色、隱藏欄與數值完全不變。

### 說明頁內容

- **標題與概況**：`店舖精簡SKU模式 — 輸出說明`；第二行列「本次輸出：N 列｜X 間店舖｜Top 80%｜金額視窗 Net Sales (P78D)（78 日）｜SCT建議 已填寫 N 列（xx.x%）」，全部按本次資料即時計算
- **一、SCT建議 是甚麼**：自動填寫的目的、規則來源（側欄 16／4 情況表）、留空的含意（由 SCT 判斷，例如 ND）
- **二、情況表（本檔實際採用）**：按輸出實際有的 Top 判定欄生成（指定店舖四個判定＝16 種、原模式兩個判定＝4 種）；逐列列出「是／否」＋`本檔 SKU 數`＋`本檔 SCT建議`；同一情況若曾在 Excel 內手動改成不同值，會以「／」列出
- **三、三個值**：`首選RF`（最高優先）／`次選RF`（次一級）／`建議RF`（可考慮）／留空；每個值另列本檔的情況數與 SKU 數
- **四、Top N% 判定與對比欄**：件數與金額的累計口徑、對比欄四值、非 Top 含「否」及未判定、兩種模式的分組方式
- **五、顏色說明**：橙色 `#FFC000`（`Adj. SST` 含 03 - Private Label）、綠色 `#CCFF99`（Top 判定「是」／重點欄）、紫色 `#E4DFEC`（`Sold Qty (P90D)`）、淡紅 `#F2DCDB`（無賣整列）、紅色 `#FF9999`（Discontinued／ND／無存貨）、青綠 `#99E6CC`（兩者皆是）、粉紅 `#FFC7CE`（兩者皆非）、淺藍 `#D9E2F3`（一般表頭）；左欄以色塊顯示實際顏色
- **六、Summary 工作表**：按模式列出區塊次序（`SCT建議` 有值時多一個 × `SCT建議` 區塊）
- **七、回覆欄與其他注意事項**：兩個回覆欄留空、`SCT建議` 只用三個值、指定店舖的 30 欄檢視、顏色只影響顯示、數值按每次輸出新算
- **頁尾**：產生時間與工具版本

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_GUIDE_SHEET = "說明"`、`_shop_simplify_guide_flags()`（判定欄與其簡短標籤）、`_write_shop_simplify_guide()`（說明頁內容）；`generate_excel_shop_simplify` 先建立「說明」再建 `Summary`／`Export`，並在 `Summary` 之後寫入說明頁，進度回呼加 0.90 一步
- 工作表次序改為 `說明｜Summary｜Export`（說明排第一，與其他模式一致）；開啟檔案仍預設顯示 `Export`

### 驗證

- 以合成資料（4 列、1 間店舖、Top 80%、P73D）實測：說明頁 63 列、情況表 16 列；概況行「SCT建議 已填寫 3 列（75.0%）」；三個值合計 2＋0＋1＋1＝4 個 SKU，與 `Export` 列數相同
- 原模式（4 種情況）與指定店舖（16 種）各跑一次，說明頁表頭、情況數目與 SKU 數合計均正確
- `py -m pytest tests` → 1831 passed、4 skipped（新增 2 項：說明頁 16 情況表與概況行、原模式 4 情況表；既有 2 個工作表清單斷言加入「說明」）

## v1.109.5 (2026-11-24)

「店舖精簡SKU模式」（多店輸出）也加入 **SCT建議自動填寫**：本模式每間店只有「件數 Top」「金額 Top」兩個判定，對比欄由判定自動合成，故全部情況＝2×2＝**4 種**——`兩者皆是 → 首選RF`／`只有件數 Top → 次選RF`／`只有金額 Top → 建議RF`／`兩者皆非 → 留空`。側欄「SCT建議」一張 4 列小表，逐格可改，自動填寫**預設開啟**。

### 兩個模式的 SCT建議 對照

| 模式 | 判定維度 | 情況數 | 表格位置 |
| --- | --- | --- | --- |
| 店舖精簡SKU模式（多店） | 件數 Top／金額 Top | **4 種** | 側欄「SCT建議」 |
| 店舖精簡SKU模式(指定店舖) | 件數／金額 × 店舖／同Nature | **16 種** | 側欄「SCT建議」 |

- 原模式的情況鍵為 `YY`／`YN`／`NY`／`NN`；金額欄缺失（缺三個月 Net Sales）時金額一律視為非 Top，只會出現 `YN`／`NN`
- 兩者填寫後 `SCT建議` 欄都保持顯示（原模式本來就不隱藏），`Summary` 亦多一個「計數 - SKU：SCT建議」區塊
- 未勾選時兩個模式的行為都回到原本（一律留空）

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_SHOP_CASES`（`("YY","YN","NY","NN")`）、`_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT`、`_shop_simplify_sct_shop_case_text()`、`_shop_simplify_sct_shop_series()`；`transform_shop_simplify(..., sct_rules=None)` 在回覆欄留空之後按 4 情況填寫
- `views/analyzer_page.py`：原模式側欄加「SCT建議」展開區（4 列 `st.data_editor`、預設開啟、摘要顯示各級情況數），只在該模式生效；widget key 與指定店舖分開（`shopslim_sct_editor`／`shopslimsite_sct_editor`）
- 文件：README×2 原模式章節第 6 點＋新第 14 點；`views/usage_page.py` 原模式 bullet、第 6 點＋新第 12 點

### 驗證

- 新增 `test_original_mode_sct_four_cases()`：以件數／金額刻意錯位的 5 個 SKU 造出 `YY`（E）／`YN`（A）／`NY`（C）／`NN`（B、D）四種情況，核對預設四級、自訂升至首選、未傳規則時全留空，以及 `Summary` 出現 SCT建議 區塊
- `py -m pytest tests` → 1829 passed、4 skipped

## v1.109.4 (2026-11-24)

`Export` 的 `Adj. SST` 欄若含 **「03 - Private Label」** 字眼（大小寫、前後空白不拘），該資料格以**醒目橙色底（#FFC000）**標示，方便一眼分出 Private Label 貨品。只加底色，欄名、欄序、數值與其他格式完全不變；與店舖精簡SKU模式共用同一匯出引擎，兩個模式一併生效。

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_PRIVATE_LABEL_KEYWORD = "03 - private label"` 與 `_SHOP_SIMPLIFY_PRIVATE_LABEL_FILL = "FFC000"`；`generate_excel_shop_simplify` 在資料格迴圈前以 `str.contains(..., regex=False)` 建立遮罩（先 strip 再轉小寫），命中即填橙色
- 橙色與既有配色不重疊（紅＝Discontinued／ND／無存貨、綠＝Top「是」、青綠／粉紅＝對比、淡紅＝無賣），同一列可與其他欄的顏色並存
- 涵蓋寫法如 `03 - Private Label -(1)Major`、`03 - Private Label -(2)Health`、`03 - PRIVATE LABEL`（含前後空白）

### 驗證

- 新增 `test_adj_sst_private_label_cells_are_orange()`：四個 Adj. SST 值（兩個命中、兩個不命中）逐格核對底色，並確認 `RP Type` 的綠色不受影響
- `py -m pytest tests` → 1828 passed、4 skipped

## v1.109.3 (2026-11-24)

側欄的 SCT建議 設定簡化為**只有一張 16 情況表**：移除「規則來源」與五個內建方案選項，逐格下拉指定即可；自動填寫改為**預設開啟**；面板名稱由「📝 SCT建議（依四個 Top 判定自動填寫）」改為**「SCT建議」**。

### 變更

- 側欄「SCT建議」展開區：勾選框預設 **True**（取消勾選才回復「一律留空」）
- 移除規則來源 radio；表格直接顯示 16 種情況，`SCT建議` 欄可逐格選 `首選RF`／`次選RF`／`建議RF`／留空
- 表格預設值仍用三級建議作起點（兩者皆是→首選RF、僅同Nature→次選RF、只有本店 Top→建議RF、四項皆非→留空），可直接改任何一格
- 目前設定摘要（首選RF／次選RF／建議RF 各幾種、其餘留空）移到展開區之外，收起時仍可看到
- 模組內五個方案字典保留（作表格預設值與離線設定表參考），只是介面不再提供切換
- 設定表說明同步：使用步驟改為「開啟 SCT建議 → 在 16 情況表逐格照填」，並注明應用程式只提供該表

### 驗證

- AppTest 渲染：展開區標籤為「SCT建議」、勾選框預設 `True`、表格 16 列、摘要顯示「首選RF 7 種」，無 exception
- `py -m pytest tests` → 1827 passed、4 skipped（模組行為未變，`sct_rules` 仍由呼叫方傳入）

## v1.109.2 (2026-11-24)

`SCT建議` 不再預設「建議ND」：**「無 Top」一律留空**，由 SCT 自行判斷。四級方案改名為**「三級建議」（並保持為預設）**——**兩者皆是 → 首選RF**、**僅同Nature → 次選RF**、**只有本店 Top → 建議RF**、**四項皆非 → 留空**。可選值同時收窄為 `首選RF`／`次選RF`／`建議RF`／留空。

### 變更

- 移除值 `建議ND`（連同 `_SHOP_SIMPLIFY_SCT_REJECT` 常數）；`_SHOP_SIMPLIFY_SCT_OPTIONS` 改為 `""`／`首選RF`／`次選RF`／`建議RF`
- 三級建議的 16 種情況分佈：首選RF **7 種**、次選RF **5 種**、建議RF **3 種**、留空 **1 種**（`NNNN`）
- 其餘四個方案（件數優先／雙重把關／店舖優先／命中項數分級）不變；「自訂 16 種情況」的下拉同步只有三個值＋留空
- 側欄摘要改為「首選RF X 種／次選RF Y 種／建議RF Z 種，其餘 N 種留空（由 SCT 判斷）」
- `Summary` 的「計數 - SKU：SCT建議」只會出現三欄（首選RF／次選RF／建議RF），無值不留欄
- 設定表重新產生：下拉改為 `首選RF,次選RF,建議RF`，方案說明更新為「無Top→留空」，移除紅色圖例

### 驗證

- 測試更新：三級 16 種情況逐格核對（`NNNN` → 空字串）、指定店舖填寫測試 D／E 期望改為留空、確認 `建議ND` 不在選項內
- `py -m pytest tests` → 1827 passed、4 skipped
- 10 列合成資料實測：`YYYY`→首選RF、`YNNN`→建議RF、`NYYY`→次選RF、`NNNN`→留空；`Summary` 標題為 列標籤／首選RF／次選RF／建議RF／總計

## v1.109.1 (2026-11-24)

`SCT建議` 的建議值由三個擴為**四級**（`首選RF`／`次選RF`／`建議RF`／`建議ND`），並新增**「四級建議」內建方案並設為預設**：件數與金額各判一次，取兩者之中較高的一級——**兩者皆是 → 首選RF**、**僅同Nature → 次選RF**、**只有本店 Top → 建議RF**、**四項皆非 → 建議ND**。

### 四級建議（預設方案）

- 判定次序：件數對比與金額對比各自屬「兩者皆是／僅同Nature／僅店舖／兩者皆非」，取較高的一級（兩者皆是 ＞ 僅同Nature ＞ 僅店舖 ＞ 兩者皆非）
- 16 種情況的分佈：首選RF **7 種**、次選RF **5 種**、建議RF **3 種**、建議ND **1 種**
- 混合情況以較高級為準：例如「件數＝兩者皆是、金額＝兩者皆非」→ 首選RF；「件數＝僅店舖、金額＝僅同Nature」→ 次選RF
- 其餘四個方案（件數優先／雙重把關／店舖優先／命中項數分級）保留，可即場切換比較；「自訂 16 種情況」仍可逐格改

### 值與顯示

- `_SHOP_SIMPLIFY_SCT_OPTIONS` 改為 `""`／`首選RF`／`次選RF`／`建議RF`／`建議ND`（原「不建議RF」改為「建議ND」）
- `Summary` 的「計數 - SKU：SCT建議」區塊按上述四個值分欄（只列有值的欄）
- 側欄摘要顯示四級各佔幾種情況與留空數；`Export` 顯示／隱藏邏輯不變（有值才顯示）
- `SCT建議_16種情況設定表_YYYYMMDD.xlsx` 重新產生：預設方案表增至 5 欄，建議RF 以橙色標示

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_RF`、`_SHOP_SIMPLIFY_SCT_TIER_RANK`、`_SHOP_SIMPLIFY_SCT_TIER_LABELS`、`_shop_simplify_sct_tier_label()`；`_SHOP_SIMPLIFY_SCT_REJECT` 值改為「建議ND」；「四級建議」排於 `_SHOP_SIMPLIFY_SCT_PRESETS` 首位並成為 `_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET`
- `views/analyzer_page.py`：側欄摘要改為四級計數（不再用選項索引）
- `scripts/make_sct_suggestion_matrix.py`：方案說明加四級方案、建議RF 橙色、下拉加入建議RF／建議ND

### 驗證

- 新增 `test_sct_tier_preset_is_default_and_maps_four_levels()`（逐個核對 16 種情況的四級結果）；指定店舖填寫測試改按四級期望（A 首選RF／B、C 建議RF／D、E 建議ND）
- `py -m pytest tests` → 1827 passed、4 skipped
- 以 10 列合成資料實測：`YYYY`／`YNNN`／`NYYY`／`NNNN` 分別得 首選RF／建議RF／次選RF／建議ND，`Summary` 顯示四欄分佈

## v1.109.0 (2026-11-24)

「店舖精簡SKU模式(指定店舖)」新增**SCT建議初步設定**：側欄可依四個 Top N% 判定自動寫入 `SCT建議`。四個判定各只有「是／否」，兩個對比欄由判定自動合成，故全部情況＝2×2×2×2＝**16 種**；可即場用四個內建方案，或「自訂 16 種情況」逐格指定，讓 SCT 分配「甚麼情況下給首選RF」。

### SCT建議設定

- **情況鍵**：`件數－店舖`／`件數－同Shop Nature`／`金額－店舖`／`金額－同Shop Nature` 四個「是／否」組成 16 種（例如 `YNYY`＝只有本店件數不是 Top）
- **可選值**：`首選RF`／`次選RF`／`不建議RF`／留空（留空＝不自動填寫，由 SCT 判斷）
- **四個內建方案**
  - 件數優先：任一件數 Top → 首選RF（12 種情況）
  - 雙重把關：件數與金額都有 Top → 首選RF；只中一組 → 次選RF
  - 店舖優先：店舖件數 Top → 首選RF；只有店舖金額 Top → 次選RF
  - 命中項數分級：命中 4～3 項 → 首選RF；2 項 → 次選RF
- **自訂 16 種情況**：`st.data_editor` 列出 16 列（四個判定、兩個對比、情況說明為唯讀），最後一欄下拉選建議；修改即用於下一次匯出
- 未勾選時行為完全不變（`SCT建議` 一律留空），`Shop 回覆新的NDRF`／`如果RF的Safety Qty` 永遠留空

### 輸出

- `Export`：`SCT建議` 一經填寫便**由隱藏改為顯示**（原本在「預設顯示欄」檢視中隱藏）；未填寫時維持隱藏，其餘 30 欄檢視完全不變
- `Summary`：多一個「計數 - SKU：SCT建議」區塊（Adj. MCH1 × 首選RF／次選RF／不建議RF，零值留空、底部總計），只在該欄有值時出現
- 結果頁 warning 會列出已填寫的列數；規則沒有命中任何情況時提示檢查情況表

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SCT_PREFERRED／SECONDARY／REJECT`、`_SHOP_SIMPLIFY_SCT_OPTIONS`、`_SHOP_SIMPLIFY_SCT_CASES`（itertools.product 產生 16 個情況鍵）、`_SHOP_SIMPLIFY_SCT_PRESETS`（四個方案）、`_shop_simplify_sct_case_text()`、`_shop_simplify_sct_case_compare()`、`_shop_simplify_sct_series()`；`transform_shop_simplify_site(..., sct_rules=None)` 在判定欄完成後按情況填寫；`generate_excel_shop_simplify` 以「SCT建議 是否有值」決定是否顯示該欄；`_write_shop_simplify_summary` 加 2b 區塊
- `views/analyzer_page.py`：指定店舖側欄新增「📝 SCT建議（依四個 Top 判定自動填寫）」展開區（開關、方案／自訂、16 列編輯器、目前設定摘要），只在此模式生效
- `scripts/make_sct_suggestion_matrix.py`：產生 `SCT建議_16種情況設定表_YYYYMMDD.xlsx`（情況一覽＋下拉選單／四個方案逐格對照／方案說明與使用步驟），供離線逐格規劃
- `views/usage_page.py`、`README.md`／`README.public.md` 同步說明

### 驗證

- 新增 5 項測試：16 個情況鍵與四個方案的完整性、情況文字與對比標籤、`_shop_simplify_sct_series` 逐列映射（含前後空白與未涵蓋情況）、指定店舖填寫＋`Export` 顯示＋另外兩個回覆欄仍留空、`Summary` 的 SCT建議 區塊（有值才出現）
- `py -m pytest tests` → 1826 passed、4 skipped（4 項因資料夾無 `.xlsx` 實檔而自動跳過）
- 現有行為不變：未傳 `sct_rules` 時 `SCT建議` 仍一律留空，`Summary` 區塊數與「預設顯示欄」30 欄檢視不受影響

## v1.108.4 (2026-11-23)

`Export` 的四個 Top N% 判定欄（`是否{店舖}的Top N%（件數）`、`是否同Shop Nature的Top N%（件數）`、同兩欄的（金額）版本）值為**「是」時以綠色底標示**，一眼掃出核心 SKU；「否」保持不著色。只加底色，欄名、欄序、數值與其他格式完全不變。

### 底色

- 綠色沿用報表既有的 `CCFF99`（與 `RP Type`／`Shop Stock Qty (CM)` 同一隻綠），不新增第三種綠色
- 比對忽略前後空白與大小寫（`" 是 "`、`YES` 之外的雜值不命中）；空白不著色
- 套用次序：綠色重點欄／紫色 Sold Qty → Top「是」綠色 → 對比欄（青綠／粉紅）→ 紅色底（Discontinued／ND／無存貨）。四類底色互不重疊（Top 欄不會同時是對比欄或紅色底欄），故不會互相覆蓋
- 原模式（多店輸出）的 `是否該店的Top N%（件數／金額）` 同樣套用（同一判定函數）

### 實作

- `modes/shop_simplify.py`：`_shop_simplify_red_mask` 改名為 `_shop_simplify_cell_mask`（通用「值等於目標」比對，紅色底與綠色底共用）；`generate_excel_shop_simplify` 新增 `top_yes_rules`，逐欄預先算好「是」的遮罩，再在寫入迴圈套 `fill_green`

### 驗證

- `py -m pytest tests` → 1821 passed、4 skipped（4 項仍因資料夾無 `.xlsx` 實檔而略過）
- 新增 1 項測試 `test_top_judgement_yes_cells_are_green`：四個判定欄「是」＝`CCFF99`、「否」無填色
- 另產生 `Export 綠色標示預覽_20261123.xlsx`（8 列合成資料，涵蓋四欄「是／否」四種組合）供核對

## v1.108.3 (2026-11-23)

`Summary` 在原本的「× Item Status」之後新增交叉區塊 **「計數 - SKU：Item Status × RP Type」**：每個 Item Status 再分 RF／ND（有 RF／ND 以外的值時另加「其他」），一眼看出「Active 之中多少是 ND」、「Discontinued 之中多少仍是 RF」這類組合。其餘區塊、`Export`、欄名與計算結果完全不變。

### 交叉區塊

- 欄標籤：`{狀態} - RF`、`{狀態} - ND`（另有其他值時加 `{狀態} - 其他`）＋`總計`；狀態次序與第一個區塊相同（文字升序、`(空白)` 排最後）
- 各欄相加＝該列總計，與 Item Status 區塊逐列對得上
- `RP Type` 比對改為**忽略大小寫**（`nd` 亦計入 ND），與 Export 的紅色底判定一致；空白及不明值歸「其他」
- 只計 `SKU` 非空白的列；零值留空（與其他區塊一致）
- 表頭支援自動換行、列高 30；第 7 欄起欄寬由 12 調為 15，避免「Discontinued - ND」被裁
- 區塊總數：指定店舖變體 11 個（Item Status＋交叉＋RP Type＋四個是／否＋四個四象限）；原模式 7 個（Item Status＋交叉＋RP Type＋兩個是／否＋兩個四象限）

### 實作

- `modes/shop_simplify.py`：`_write_shop_simplify_summary` 在區塊①之後加區塊①b；沿用 `_shop_simplify_summary_counts`／`_shop_simplify_summary_block`，另把 RP Type 正規化為大寫再比對
- `_shop_simplify_summary_block`：表頭置中＋自動換行、列高 30；Summary 第 7 欄起欄寬 15
- 版面取自使用者提供的三個方案，選定「另加交叉區塊」（原表不動）

### 驗證

- `py -m pytest tests` → 1820 passed、4 skipped（4 項仍因資料夾無 `.xlsx` 實檔而略過）
- 新增 2 項測試：交叉區塊的欄標籤／逐列數值與總計；`RP Type` 有空白值時加「其他」欄且各欄相加等於總計
- 另產生 `Summary 預覽_ItemStatus_RF-ND_20261123.xlsx`（以使用者提供的 Item Status 數字重建，只含前三類區塊，供核對版面）

## v1.108.2 (2026-11-23)

用語統一：使用者可見文字中的**「母體」全部改為香港書面語**。「母體」屬台灣統計用語（內地寫「總體」），香港書面語不通行；按語意分拆為「分組」（分組維度）、「分母」（百分比基數）與「統計範圍」（全部列）。只改顯示文字與說明，欄名、工作表名、資料契約與計算結果完全不變。

### 對照

| 原本 | 改為 |
| --- | --- |
| 所選母體（MCH2／MC／Adj. SST）、Top N% 母體 | 所選分組、Top N% 分組 |
| 每個所選母體分類內獨立累計 | 每個所選分組內獨立累計 |
| 母體可選（MCH2／MC／Adj. SST） | 分組可選（MCH2／MC／Adj. SST） |
| 所選母體缺欄時按 MCH2 → MC → Adj. SST 退回 | 所選分組欄缺失時按 MCH2 → MC → Adj. SST 退回 |
| SKU 空白列不計入母體、Top N% 母體（分母不含該等列） | SKU 空白列不計入分母 |
| 首次達該分類母體／母體合計為 0 | 首次達該分類總額／分類總額為 0 |
| 金額母體欄、金額母體日數、📅 金額母體：… | 金額計算欄、金額覆蓋日數、📅 金額計算範圍：… |
| 母體為全部店舖×SKU 列、母體為全部列、全母體計算 | 統計範圍為全部店舖×SKU 列、統計範圍為全部列、以全部列計算 |
| 調貨事件列母體、轉出列母體、事件列母體 | 調貨事件列範圍、轉出列範圍、事件列範圍 |
| 母體越細、不做母體篩選、篩選只收窄母體 | 分組越細、不做範圍篩選、篩選只收窄範圍 |
| 母體：建議訂量＞0、需調整母體為 Safety… | 範圍：建議訂量＞0、需調整範圍為 Safety… |

### 覆蓋範圍

- 186 處全部清除：`modes/`（shop_simplify 41、hybrid 26、transfer_p90d 4、forecast 2、safety_monthly 2，stock_checking／oos／framework／issues／overstock_p90d 各 1）、`views/`（analyzer_page 35、usage_page 23）、`README.md` 與 `README.public.md` 各 24
- 同時潤飾機械替換後不通順的句子：「每個所選分組分類內」→「每個所選分組內」、「以所選分組為分組」→「按所選分組」、「以 MCH2 分類為分組」→「以 MCH2 為分組」、「都按所選分組分組」→「都按所選分組」
- `tests/test_hybrid_mode.py` 同步一個被斷言的 Excel 文字（「無符合資料（①–④ 統計區塊以調貨事件列為**範圍**）」）；其餘測試的開發註釋保留舊寫法
- `AGENTS.md` 香港用語表新增一列：「母體（台灣統計用語）→ 分組／分母／統計範圍」，供日後新增文字沿用

### 驗證

- `py -m pytest tests` → 1819 passed、4 skipped（`test_forecast_cen_file` 3 項與 `test_m2_llm_columns` 1 項因資料夾內已無 `.xlsx` 實檔而自動跳過，與本次改動無關）；`import app`／`views.analyzer_page`／`views.usage_page` 正常
- 全庫（除 `tests/` 註釋與 `VERSION.md` 舊記錄）已無「母體」字樣

## v1.108.1 (2026-11-23)

`Summary` 的四象限由一個擴為**四個**：原本只有「RF／ND × 是否{店舖}的Top N%（件數）」，現按四個 Top N% 判定欄各出一個區塊——店舖件數、同Shop Nature件數、店舖金額、同Shop Nature金額。其餘區塊（Item Status／RP Type／四個 Top 判定欄的是否分佈）與 `Export` 完全不變。

### Summary 四象限

- 新增區塊：`計數 - SKU：RF／ND × 是否同Shop Nature的Top N%（件數）（非Top 含「否」及未判定）`、`… × 是否{店舖}的Top N%（金額）（…）`、`… × 是否同Shop Nature的Top N%（金額）（…）`
- 原有「店舖件數」區塊位置不變（四個 是／否 區塊之後緊接第一個四象限），其後依次為同Nature件數、店舖金額、同Nature金額
- 欄位一律 `RF - Top`／`RF - 非Top`／`ND - Top`／`ND - 非Top`（`RP Type` 有其他值時再加 `其他 - Top`／`其他 - 非Top`）＋`總計`；非Top 含「否」及未判定（空白／非標準值）
- 標題沿用實際輸出欄名，故 Top 70%／80%、店舖代號與金額視窗（P73D／P78D）自動跟隨；金額口徑不可用時只有兩個件數四象限
- 指定店舖變體四象限總數 4 個；原模式（多店輸出）自動改用 `是否該店的Top N%（件數／金額）`，四象限 2 個
- `Summary` 因而由 7 個區塊增至 10 個（Item Status＋RP Type＋四個是／否＋四個四象限），欄寬與零值留空規則不變

### 實作

- `modes/shop_simplify.py`：`_write_shop_simplify_summary` 的四象限改為走訪 `top_columns`（即 `_shop_simplify_summary_top_columns()` 的四個判定欄），逐欄產生區塊；移除原本只挑「店舖件數」一欄的邏輯
- 其餘計算、`Export` 格式、隱藏欄與 `site_view` 行為完全不動

### 驗證

- 以 `By SKUxShop_HA21_22Oct2026.xlsx`（4,703 列）實測十個區塊：
  - 件數四象限 RF-Top 1,470／RF-非Top 2,035／ND-Top 131／ND-非Top 1,067＝4,703，且 1,470＋131＝1,601 與「Top 80%（件數）是」一致
  - 金額四象限 1,375／2,130／91／1,107＝4,703，且 1,375＋91＝1,466 與「Top 80%（金額）是」一致
  - 該檔只有 HA21 一間店，故「同Shop Nature」與「店舖」兩個四象限數值相同（單店 Nature 的必然結果）
- `py -m pytest tests` → 1823 項全部通過（既有 3 個 Summary 測試改為逐個四象限核對，並確認區塊數由 7 增至 10）

## v1.108.0 (2026-11-18)

`Summary` 由單一「Adj. MCH1 × Item Status」擴為**多區塊分類統計**：同一張表向下依次加「× RP Type」、「× 四個 Top N% 判定欄」（店舖件數／同Nature件數／店舖金額／同Nature金額）與「RF／ND × 店舖 Top（件數）」四象限，一眼看出每個中類有多少 RF／ND、多少屬 Top，以及「ND 且非 Top」這類精簡候選的數量。原有 Item Status 區塊位置與數值完全不變。

### Summary 新增區塊

- 版面：每個區塊＝標題列（`計數 - SKU：{維度}`）＋表頭（`列標籤`／各分類／`總計`）＋各 `Adj. MCH1` 一列＋底部 `總計` 列；區塊之間空兩行；零值一律留空（與原區塊一致）
- ① `× Item Status`：原版面不動（A3「計數 - SKU」、A4「列標籤」），測試與既有使用者習慣不受影響
- ② `× RP Type`：欄為 `RF`／`ND`；來源出現其他值或空白時另加 `其他` 欄（無則不加）
- ③ `× 是否{店舖}的Top N%（件數）`、`× 是否同Shop Nature的Top N%（件數）`、同名兩欄的（金額）版本：欄為 `是`／`否`（有空白或非標準值時另加 `其他`）；標題直接採用實際輸出欄名，故 Top 70%／80%、店舖代號（HA21／HA40…）與金額視窗（P73D／P78D）全部自動跟隨，毋須改程式
- ④ `RF／ND × 是否{店舖}的Top N%（件數）（非Top 含「否」及未判定）`：欄為 `RF - Top`／`RF - 非Top`／`ND - Top`／`ND - 非Top`（RP Type 有其他值時再加 `其他 - Top`／`其他 - 非Top`）
- 缺欄自動略過：來源沒有 `Item Status` 時只跳過區塊①（其餘照出），沒有 `RP Type` 時跳過②④，金額口徑不可用時只有兩個件數判定區塊
- 只計 `SKU` 非空白的列（與原樞紐的 `count` 語意一致）；分組次序沿用文字升序、空白組排最後

### 實作

- `modes/shop_simplify.py`：`_write_shop_simplify_summary` 重構為「計算 + 通用區塊寫入」，新增 `_shop_simplify_summary_levels`（正規化分組值）、`_shop_simplify_summary_row_order`、`_shop_simplify_summary_counts`、`_shop_simplify_summary_block`、`_shop_simplify_summary_top_columns`（按「店舖件數→同Nature件數→店舖金額→同Nature金額」排序）
- 原模式（多店輸出）同樣受惠：其 `是否該店的Top N%（件數／金額）` 會各自出一個區塊，四象限改用該欄；指定店舖變體則用「是否{店舖}的Top N%」
- 欄寬沿用原設定；四象限區塊欄數多於 4 個時，第 7 欄起用 12

### 驗證

- 以 `By SKUxShop_HA21_22Oct2026.xlsx`（4,703 列）實測：RP Type 總計 RF 3,505＋ND 1,198＝4,703；Top 80%（件數）是 1,601／否 3,102；四象限 RF-Top 1,470＋RF-非Top 2,035＋ND-Top 131＋ND-非Top 1,067＝4,703，且 1,470＋131＝1,601 與 Top 判定區塊吻合
- 該檔只有 HA21 一個店舖，故「同Shop Nature」與「店舖」兩個區塊數值相同（單店 Nature 的必然結果，非計算錯誤）；上傳含同 Nature 其他店舖的檔案時兩者會分開
- `py -m pytest tests` → 1823 項全部通過（新增 2 項：`test_summary_adds_rp_type_top_and_quadrant_blocks` 逐區塊核對欄標籤、首列與總計；`test_summary_blocks_survive_missing_item_status` 驗證缺 Item Status 時其餘區塊照出）

## v1.107.0 (2026-11-18)

「店舖精簡SKU模式(指定店舖)」的匯出檔改用**預設顯示欄**檢視：一打開只顯示回覆表真正需要的 30 欄（識別／庫存／銷量／六欄 Top 判定與對比／兩個回覆欄），其餘 26 欄一律隱藏，毋須每次橫向捲動。欄名、欄序、顏色、數字格式與 Summary 工作表完全不變，原模式（多店輸出）維持原有檢視。

### 預設顯示欄（指定店舖變體）

- 可見 30 欄：`SKU`／`Brand`／`SKU Desc`／`Buyer`／`Adj. SST`／`Vendor MC`／`Adj. MCH1`／`Item Status`／`Launch Date`／`Item Class`／`Supply Source`／`Site Code`／`RP Type`／`Adj. Safety Stock`／`D001 Net Stock Qty (CM)`／`Shop Stock Qty (CM)`／`Sold Qty (P90D)`／`Net Sales (P{N}D)`／`Sold Qty (CM - MTD)`／`Net Sales (CM - MTD)`／`過去90日有無賣過`／`過去90日有無存貨`／`是否{店舖}的Top N%（件數）`／`是否同Shop Nature的Top N%（件數）`／`{店舖} vs 同Nature Top N%（件數）`／同組三欄的（金額）版本／`Shop 回覆新的NDRF`／`如果RF的Safety Qty`
- 隱藏 26 欄：`Item_Shop`／`Valuation Class`／`MCH2`／`MC`／`Shop Name`／`OM`／`Shop Nature`／`Shop Type`／`Shop Monthly Sold Qty (P90D)`／`Safety VS Monthly Sold Qty`／`D001 Stock Qty (LLM)`／`(LM)`／`(CM)`／`D001 Blocked Qty (CM)`／`D001 QI Qty (CM)`／`Shop Stock Qty (LLM)`／`(LM)`／`Turnday (P90D Qty)`／`Sold Qty (M-2)`／`(M-1)`／`Net Sales (M-2)`／`(M-1)`／`Shop Stock Status`／`Excess Stock Qty`／`D001 On Order PO Qty (CM)`／`Shop On Order PO Qty (CM)`／`Shop Pending Receive (±7 days)`／`SCT建議`
- `SCT建議` 不在使用者指定的清單內，故同樣隱藏；如要恢復顯示，把它加入 `_SHOP_SIMPLIFY_SITE_VISIBLE_COLUMNS` 即可
- 隱藏只影響「開啟時的檢視」，資料照常寫入；需要時在 Excel 選取相鄰欄「取消隱藏」便看到完整明細，篩選與排序不受影響

### 實作

- `modes/shop_simplify.py`：新增 `_SHOP_SIMPLIFY_SITE_VISIBLE_COLUMNS`（23 個固定欄名）與 `_is_shop_simplify_site_visible_column()`；後者另以樣式比對 `Net Sales (P{N}D)`、`是否{店舖}的Top N%`（件數／金額）、`是否同Shop Nature的Top N%`、`{店舖} vs 同Nature Top N%`，故切換 Top 70%／80% 或改數據截止日（P73D／P78D）毋須改清單；原模式的 `是否該店的Top N%` 與 `該店 件數 vs 該店 金額` 明確排除
- `generate_excel_shop_simplify(..., site_view: bool = False)`：新增旗標，只影響表頭迴圈的隱藏判斷（既有隱藏欄清單照舊生效），其餘格式、顏色、數字格式與 Summary 完全不動
- `views/analyzer_page.py`：只在 `_SHOP_SIMPLIFY_SITE_MODE` 分支傳 `site_view=True`；原模式與其他模式不受影響
- `views/usage_page.py`：指定店舖模式的說明加一句「預設只顯示 30 欄」與第 11 點「預設顯示欄」；`README.md`／`README.public.md` 指定店舖章節加第 12 點

### 驗證

- 以 `By SKUxShop_HA21_22Oct2026.xlsx`（4,706 列 → 清理後 4,703 列、56 欄）實測：可見 30 欄、隱藏 26 欄，可見欄的順序與使用者提供的清單逐欄相同；`freeze_panes`、縮放、欄寬、顏色與 Summary 數值不變
- `py -m pytest tests` → 1821 項全部通過（新增 2 項：`test_site_mode_default_view_hides_non_essential_columns` 驗證可見／隱藏清單與欄序不變，`test_original_mode_keeps_full_column_view` 驗證原模式不受影響）

## v1.106.6 (2026-11-18)

Safety 計算邏輯圖改為「兩步」直線流程（先壓上限、再同底線取較大），回應「為何好像永遠都是 X」的疑問；只改圖與圖上文字，計算邏輯、Excel 欄名與工作表完全不變。

### Safety 計算邏輯圖

- 舊版的「④ 決策（Z 有否超過 X0？）→ ⑤ 情況 A／B」改為兩條連續橫幅，每一步一條：
  - **④ 第一步**：`X 欄 = min(X0, Z)`——Z 未超上限保留 Z、超出則只保留到上限；並註明 `X 欄` 就是 RAW 的「Overstock Cap (X)」欄
  - **⑤ 第二步**：`建議值 = max(Y, X 欄)`——Y 較大用 Y、X 欄較大用 X 欄
- 這個寫法與程式等價：因為 RAW 的 `Overstock Cap (X)` 本身已夾至不超過 Z，原式 `Z ≤ X0 → max(Y, Z)`／`Z > X0 → max(Y, X0)` 兩支化簡後就是 `max(Y, min(X0, Z))`
- ⑤ 補上「Tourist 上限 30% < 底線 50% → 必用 Y」，直接解答預設參數下「為何多數情況由底線決定」
- 例子表第 2 欄由「有否超過上限」改為「第一步 X 欄」，五行逐格對應兩個步驟（Z＝10／32／33／40／60 → X 欄＝10／32／32／32／32 → 建議值 40）
- 「一句話」改為「先將現時設定壓到不超過上限（得出 X 欄），再同缺貨底線比較——哪個大，就用哪個」；不再寫「兩者之間不動」，因底線高過上限時並不存在該區間，舊寫法會誤導

### 驗證

- `tests/test_guide_image.py` 4 項通過；圖片尺寸維持 1750×2100，Excel「說明」工作表的 900×1080 縮放不受影響
- 使用說明頁與 Excel「說明」工作表共用同一張圖，兩處同步更新，無需另行改動

## v1.106.5 (2026-11-18)

對齊部署環境與本機版本：Streamlit 由 1.52.0 升至 1.55.0（消除「本機可行、容器報錯」的版本漂移），並把兩處已棄用的 `use_container_width=True` 改為新寫法 `width="stretch"`；另把 RAW 衍生欄位的快取份數由 1 調為 2，減少多人先後上傳時互相擠掉快取。計算邏輯、Excel 欄名、工作表名稱與輸出結果完全不變。

### 依賴與 API 對齊

- `requirements.txt`：`streamlit==1.52.0` → `streamlit==1.55.0`，與本機開發／測試環境一致；1.52 不認識 `st.cache_data` 的 `scope`，正是 v1.106.4 事故的成因
- 已核對 Streamlit 1.55 的依賴約束：`pandas<3`（現 2.3.3）、`numpy<3`（現 2.3.4）、`pyarrow>=7`（現 22.0.0）、`protobuf<7` 全部相容，其餘釘版無需改動
- `views/analyzer_page.py`：側欄「🧹 釋放記憶體」按鈕與置頂「下載分析報表」按鈕，`use_container_width=True` → `width="stretch"`；全庫已無 `use_container_width` 殘留，避免 1.55 的棄用警告

### 快取

- `modes/common.py`：`_compute_raw_extra_columns` 的 `st.cache_data` 由 `max_entries=1` 改為 `max_entries=2`（`ttl=1800` 不變）
- 原設定只有一份快取，兩位使用者先後上傳不同檔案會互相擠掉，令先後都要重算；兩份可讓最近兩個來源各自命中
- 不取 3 份：每份是整份衍生欄位 DataFrame 的 pickled 副本，README 已記載 80 萬行 2 人同時執行約需 5GB，三份以上容易觸發 OOM；大檔用完仍建議按「🧹 釋放記憶體」即時回收
- 仍然**不**使用 `scope="session"`（原因見 v1.106.4）

### 驗證

- `py -m pytest tests` → 1819 項全部通過
- `import views.analyzer_page` / `views.usage_page` 正常；以 `AppTest` 執行 `app.py` 0 exception，側欄按鈕正常渲染
- 本機以 Streamlit 1.55.0 啟動服務，健康端點 200，日誌無 deprecation 或 traceback
- 容器重建由 Railway 於 push 後自動執行（Docker 本機未安裝，未做本地映像構建）

## v1.106.4 (2026-11-18)

修正 v1.106.3 令線上服務無法啟動的問題：`st.cache_data` 不支援 `scope` 參數，`modes/common.py` 於 import 階段即拋 `TypeError`，整個應用起不來。現撤銷該參數、回復全域快取；v1.106.3 的側欄「🧹 釋放記憶體」位置改動全部保留，計算邏輯、Excel 欄名與工作表名稱完全不變。

### 修正

- `modes/common.py`：`_compute_raw_extra_columns_impl` 的 `st.cache_data` 回復為 `max_entries=1, ttl=1800`（與 v1.106.2 相同），移除 `scope="session"`
- 原因一（線上事故）：`scope` 由 Streamlit 1.53 起才提供；本機開發環境為 1.55.0（接受此參數），容器依 requirements.txt 鎖在 1.52.0（不接受），故本機測試通過、Railway 部署後全站報錯
- 原因二（設計風險）：即使在 1.53 以上，session-scoped 快取在 app 執行緒以外讀取會拋 `StreamlitAPIException`（A session-scoped cache was accessed outside of the app execution thread）；以 pytest 直接呼叫 `_compute_raw_extra_columns` 已重現，背景／非渲染流程同樣有同類風險
- 驗證：`py -m pytest tests` 共 1819 項全部通過

### 其他

- 多人同時使用如仍覺重複計算明顯，建議改為調高 `max_entries`（例如 2 至 3）並同步觀察容器記憶體用量，而非使用 session scope
- `requirements.txt` 未改動（streamlit 維持 1.52.0）；是否升級至本機的 1.55.0 屬獨立決定，需另做一輪迴歸測試

## v1.106.3 (2026-11-18)

多人同時使用時的快取作用域修正與釋放記憶體入口優化：RAW 衍生欄位的計算快取由「全程式共用一份」改為「每個使用者 session 一份」，避免多人先後上傳不同檔案時互相擠掉快取、導致重複計算；同時把「🧹 釋放記憶體」按鈕由側欄底部移至頂端品牌卡下方並顯示即時記憶體用量。Excel 欄名、工作表名稱、計算邏輯與輸出結果完全不變。

### 分析工具頁（Sidebar）

- 「🧹 釋放記憶體」由兩個摺疊區之下的側欄底部，移至**側欄頂端品牌卡正下方**的邊框卡片，並在按鈕上方顯示目前行程 Memory Usage；改為 primary 按鈕提高可見度，方便 5–10 人同時使用時隨時釋放
- 按鈕邏輯完全不變（清 `session_state` → `st.cache_data.clear()` → 更換 uploader key → 歸還 OS 記憶體 → rerun）；底部 footer 的重複用量顯示移除，用量只在頂端卡片出現
- README.md 與 README.public.md 的容量建議段落同步更新按鈕位置描述

### 其他

- `modes/common.py`：`_compute_raw_extra_columns_impl` 的 `st.cache_data` 新增 `scope="session"`（保留原有 `max_entries=1, ttl=1800`）；各 session 獨立命中自己的快取，且隨 WebSocket 連線中斷自動回收，無需等待全域 TTL 到期
- 背景：原設定在全域 scope 下只有一份快取，兩人以上的 session 先後上傳不同 DataFrame 會互換該份快取，令前一位使用者下次點擊控件時重新計算；1 萬行等小檔影響輕微，但 5–10 人常態使用時會累積成可見延遲
- 此改動只影響快取的存放範圍，不涉及任何資料契約或 UI 文字；早前已設定的 `st.cache_data.clear()`（「釋放記憶體」按鈕）行為不變

## v1.106.2 (2026-11-17)

新增「Safety 計算邏輯圖」，同時放入使用說明頁與 Safety Stock Review 輸出的「說明」工作表，供首批試用 Safety Stock Review 的 Buyer 先看圖後看文字；計算邏輯、Excel 欄名與工作表名稱完全不變（只在「說明」工作表加圖）。

### Safety Stock Review

- **新增 Safety 計算邏輯圖**（`assets/safety_logic_guide.png`，由 `scripts/make_safety_logic_chart.py` 生成）：單頁流程圖，順序為「讀入三個數字（銷售數據／現時設定 Z／店舖屬性）→ 月銷預估 → 上限 X0 與底線 Y → Z 與 X0 比較 → 兩種情況的建議值 → 調整量分類」；另附五行例子（同一間 Mix 店 10／32／33／40／60 件，其中 Z=33 一列專門示範「已超出上限 X0=32，但仍在底線 Y=40 之下，因此照樣上調至 40（+7）」）與「保底與特殊情況」「周轉天數基準」兩張說明卡
- 圖中公式與 `_add_combined_recommendation_columns` 同一準則：`X0 = floor(P90D 月均 × Overstock Rate)`、`Y = ceil(月銷預估 × OOS Rate)`、建議值 = `Z ≤ X0 → max(Y, Z)`／`Z > X0 → max(Y, X0)`、周轉所需量 = `ceil(P90D ÷ 有效日數 × 基準天數)`；保底 3 件、舊品零銷量、RP Type＝ND 與新品保護均已在圖上標示
- 使用說明頁「🔒 Safety Stock Review」區塊在「模式說明」之後直接顯示該圖（不入收合區），核心計算規則緊隨其後
- Excel 輸出：圖插入「說明」工作表 ④ 實用提示之後新增的 ⑤ 段（900 px 寬、等比縮放），副標題補一句「最下方的 ⑤ 為 Safety 計算邏輯圖」

### Excel「說明」工作表

- `_write_guide_sheet` 新增選填 `image`／`image_section`／`image_width_px`：在既有四段之後另開一節插入圖片，錨在該節標題下一列
- 新增 `_add_guide_image()`：按指定寬度等比縮放、置中於 A–C 文字欄；**缺檔、缺 Pillow 或任何繪圖錯誤一律靜默略過**，確保報告照常匯出
- 只有 Safety Stock Review 傳圖；其餘模式（Stock Checking、Safety Stock 月度變化分析、P90D 轉貨等）的說明表輸出完全不變（維持 A–C 三欄、無圖）

### 使用說明頁

- 模式說明圖的傳入規格擴充為三種：路徑字串、路徑元組（現有的銷量帶分類說明圖）、dict（可指定 `title`／`caption`／`first`／`inline`）；`first` 決定插在核心計算規則之前或之後，`inline` 決定直接顯示或收入收合區塊
- 銷量帶分類說明圖行為不變（仍在核心計算規則之後、收合顯示）

### 其他

- 新增 `scripts/make_safety_logic_chart.py`（離線生成圖表，非應用程式元件）；執行需本機具備 matplotlib 與微軟正黑體，輸出固定為 `assets/safety_logic_guide.png`
- 新增 `tests/test_guide_image.py`（4 項）：縮放與錨點、缺檔靜默略過、Safety 說明表確實在 ⑤ 段後帶圖、未傳圖時維持三欄無圖

## v1.106.1 (2026-11-16)

Safety Stock Review 周轉天數基準的分母修正（新品上市不足 90 日時 Safety 被全線削至 3 件保底）；Excel 表頭、欄名、工作表名等資料契約不變。

### Safety Stock Review

- **分母修正**：`Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 有效統計日數 × 基準天數)`，有效統計日數 = `min(90, max(Launch Date 至參考日天數, 3))`（上市滿 90 日、Launch Date 缺值／無法解析、上市日為未來時一律 90，舊品行為完全不變）
  - 修正前：`Sold Qty (P90D)` 是近 90 日累計，新品上市 3 日時仍除以 90，日均銷量被低估約 30 倍，令 `Safety 周轉所需量` 全表撞 3 件保底（實例：430 列全部 = 3，建議值只有 3／0 兩種取值；整體覆蓋由 28.6 日塌至 3.9 日）
  - 修正後：按實際可售日數換算日均，賣得快的店舖不再與零銷店同得 3 件
  - 新增 `sold_days_floor` 參數（預設 3；設 14 為額外假設上市初期銷量回落的保守口徑，設 1 即完全按實際日數），可經 `transform_combined` 逐次覆寫；`_add_combined_recommendation_columns` 同步接受
  - 新增 `_sold_days_denominator` 輔助函數與 `_SSR_SOLD_DAYS_MAX`／`_SSR_SOLD_DAYS_FLOOR_DEFAULT` 常數
- 說明（首頁導讀）「Safety 基準天數」「Safety 周轉所需量」兩段文字同步改為新公式；README 安全庫存審查章節補上分母修正理由
- 新增 5 項回歸測試（`tests/test_safety_turnday.py`）：輔助函式日數換算（含未來上市日、缺值）、新品按實際日數、`sold_days_floor=1`、`sold_days_floor=14` 保守口徑、舊品維持 90

## v1.106.0 (2026-11-15)

全模式邏輯審查後的批次修復（高風險數字失真、口徑矛盾、說明文字與實作不一致），並新增 17 項回歸測試（`tests/test_v106_fixes.py`）；Excel 表頭、欄名、工作表名等資料契約不變。

### OOS Review（高風險修復）

- 修復「新品保底 3 件」從未生效：`_parse_launch_dates` 漏 import 令 NameError 被靜默吞掉、新品判定恆為 False——90 天內上市零銷量新品曾被建議把 Safety 清零，現恢復保留 3 件
- 新品判定新增 `ref_date` 參數（預設今天），`transform_oos` 由 UI 的 MTD 日期傳入，與 Safety Stock Review 同源
- Shop Nature 比對前先去前後空格（帶空格的「 Tourist 」不再誤套 default 倍率）；`Projected Monthly Sold Qty` 負值下限 0

### Stock Impact Analysis（含簡化）

- 修復簡化版「New」工作表三期店舖SOH Tier 區塊欄名碰撞：三期欄名相同令 merge 後 M-2／M-1 區塊恆顯示 CM 期數值，現欄名一律帶期別後綴（如 `a 0 (M-2)`）
- D001 倉庫與 Joseph 擴充欄的 M-2／M-1 改經 `_resolve_period_stock_column`（新增 `prefix` 參數）以 LLM／LM 代理：`Total Stock Qty (M-2/M-1)`、`D001_Stock_M2/M1`、`有貨店舖 (M-2/M-1)`、`SOH Tier (M-2/M-1)` 不再恆為 0／空白
- OOS Impact Detail 明細改為只計 RF 店舖，與 Dashboard／彙總同一口徑；RAW／明細納入 `Shop Stock Qty (LLM)/(LM)` 供核對
- B2 對比表邊界統一（缺貨 `<= 0`、過剩 `>= 30` 日）；負庫存不入 SOH Tier（留空）；負 Turnday 不再當「無銷售有存貨」全數計入可釋放；B3 註解、docstring、缺欄 warning（M-2／M-1 與代理欄二擇一才警告）同步修正；`sku_allocation` 死碼不再計算（回傳空表，簽名不變）

### Safety Stock Review／Overstock Review／ND／P90D／Overstock P90D

- Safety Review：Overstock Cap (X) 的最低 3 件保底與 OOS Floor (Y) 統一——只適用於有銷量或新品的列，舊品零銷量 X＝0（可加可減下建議值可歸零）；Shop Nature 與 Shop Stock Status 比對前去空格；刪除死碼 `cond_2x`；「只可增加」模式的 ND 新品標記與「可加可減」一致（ND 列維持 0）；`Projected Monthly Sold Qty` 負值下限 0
- OOS／Overstock 儀表板「影響採購人員／品牌／SKU 總數」改為只計有異常（總計 > 0）者（與 nd.py 同一準則）
- ND（SKU 精簡）：ND＋Warehouse 負庫存轉出量下限 0，不再以負數拉低退倉合計
- Past 90 Days 0 Sales：缺 `Sold Qty (P90D)` 時列 warning（準則退化為三期）
- P90D 0 Sales Review(Shop回覆)：空白組提示改為獨立檢查，不再被 LLM 排除列的 elif 鏈吞掉

### Safety Stock x NetStock Review（hybrid）／店舖問題 SKU

- Excel「Review 摘要」指標卡支援第 8 排：雙向＋銷量再平衡＋有貨可調＋退D001 全開時，退D001 概況排不再被靜默丟棄（`_write_metric_cards` 新增 `row8_metrics`）
- 「Safety 建議調整量」合計口徑統一：stats 先逐列捨入至 1 位再合計（事件版與全列版共四處），與交叉表／方向分類／Buyer 統計同一口徑
- 「無貨可調」成因文字修正：不限OM 分配不受 OM 限制，「同OM 無來源」不可能是其成因，改為「供給被爭用／自我調貨或同 Nature 守衛阻擋」（指標卡、warning、說明頁、README、issues 同步）
- 「已轉出保留店舖件數」指標卡改為「可退D001 貨量合計 − 建議退D001 合計」（只計本身有可退額度的來源列）
- 退D001 缺 Supply Source 欄時全視 Warehouse 的行為補入說明文字；店舖問題 SKU 缺 D001 Net 欄時說明欄沿用 Effective→Net→Stock 後援值，不再出現「D001 僅 未能確認 件」與建議自相矛盾

### Stock Checking

- Shop Nature 沿用混合模式正規化（strip＋大小寫不敏感、其他值歸 Non Tourist 並列 warning）：「MIX」等非標準值不再靜默退出供需兩側與全部分組
- rp／both 維度的 RF／ND 分組改為「只排除 ND」（空白歸 RF），與需求判定同一口徑；說明文字同步為「只排除 RP Type＝ND」

### Forecast Review

- D001 庫存／PO「首個非空值」修復：`fillna(0)` 後才 `groupby.first()` 令首列空白的 SKU 取 0，現保留 NaN 取真正的首個非空值（位置與建議訂量不再被高估）
- RAW 風險旗只標 RF 列（ND 店庫存 0 屬正常，與說明一致）；內部欄 `_fc_cover_days` 不再泄入 RAW；「建議訂貨（已封頂）」說明補充上限空間為 0 時訂量可為 0 件

### 店舖精簡SKU模式（兩變體）

- SKU 空白（NaN／空字串）的列不再以字串 "nan" 計入 Top N% 母體（分母虛增、判定線被推移），改為剔除並列 warning，該等列判定一律非 Top
- 長尾保護（cutoff ≤ 1）只套用件數口徑；金額口徑不套用（單位是元，語意不同）；兩處 docstring 修正為「三個月先按原值相加，總和下限為 0」

### Safety Stock 月度變化分析

- Net Sales 月化與 Sold 同一準則：浮點貫穿至月度彙總後才捨入；RAW 的「Sold Qty (CM-月化估算)」改為 1 位小數顯示，令 RAW 加總可與樞紐對平
- 每月合計表「SKU 數」欄名改為「店舖×SKU 組合數」（與指標卡「涉及 SKU 數」口徑區分）；重複主鍵 warning 加強提示統計會虛增
- UI 說明修正：月化係數＝當月總日數 ÷ 截止日日號（資料含截止日當日），移除與實作矛盾的「前一日」表述

### NDRF 月份對比

- 缺「Adj. MCH1」欄不再整個模式崩潰：略過該樞紐並列 warning（後備路徑同樣引用缺欄的缺陷一併消除）
- Month 比對雙端轉字串：數字／日期型月份不再靜默輸出全零對比表；空月份子表列 warning
- ND 負庫存列不再被樞紐 `default="RF"` 計入 RF_Total；Carry 口徑兩表統一（ND 且庫存 ≤ 0 不算 Carry）
- 店舖對比以 Site Code 為準合併（店名變更不再拆行）；金額欄先四捨五入再轉整數（不再無條件截斷）

### 轉貨模式（P90D／ND）

- 集中規則帶界文字修正為「31–60 件 6 間、61–90 件 7 間」（實作與 SPEC／golden 一致，原「30–60／60–90」差 1 件）
- 全滿倉分支註解更正（「可接收店舖數」沿用集中規則入選店數）

### 測試與文件

- 新增 `tests/test_v106_fixes.py`（17 項回歸測試）；README、使用說明、各模式 docstring／說明工作表同步更新
- Change: `version.py` 1.105.0 → 1.106.0

## v1.105.0 (2026-11-15)

各模式邏輯修正（第一優先：高風險失真；第二優先：準則矛盾及選項漏洞），並同步更新說明文字與回歸測試；Excel 表頭、欄名、工作表名等資料契約不變。

### Forecast Review

- 店舖日銷無 MTD 銷售時由 `Sold Qty (P90D) ÷ 30.5` 改為 `÷ 90`（90 日總量換算日均）
- `FC 缺貨風險店數`／`FC 現已缺貨店數`／`FC 鋪貨店數` 及「店舖覆蓋」只計 RF 店舖；ND 店已停補貨，不納入
- 開賣日折算先於缺貨還原：先按有效日數折算 M-2／M-1 為整月規模，再與月均基準取孰高，避免還原後再乘折算因子重複放大；`restored_rows_*` 同步按折算後實績比較

### Stock Impact Analysis

- Mix／Non Tourist 的 14 日理想線改用 `Sold Qty (P90D) ÷ 90 × 14`（缺欄時才以月均 ÷ 30.5 × 14）；`{Nature}_P90D總量` 同步為 90 日總量
- M-2／M-1 店舖庫存缺欄時以 `Shop Stock Qty (LLM)`／`(LM)` 代理（缺貨判定、SKU 診斷、月度分析共用 `_resolve_period_stock_column`）；原生與代理皆缺時該期不計缺貨

### Stock Checking

- 調入需求方只限 RF 店舖；RP Type＝ND 店舖不作需求方（仍可作來源），RP Type 空白列另列 warning
- 0 銷售有庫存須符合 90 日真坐貨（四期零銷售、LM／LLM 有貨、非 90 天內新品）才全數可轉出，否則按 0 計
- 空 Nature 池的加總 TurnDay 回傳 0（無貨可調），不再以 inf 令門檻空過

### Safety Stock x NetStock Review

- 「有貨可調」扣除自身 Nature 超額（含銷量再平衡通道）；`pool_nd_exclude` 令自身池看似健康時不再產生假陽性事件列
- 小數超額先無條件捨去取整，消除「可轉出貨量 = 0」的假事件列
- 建議退D001 只納入 `Supply Source＝Warehouse`（Vendor／空白／其他值排除）；RP Type＝ND 列不保留舊 Safety，庫存全數可退

### Safety Stock Review／OOS Review

- 最低 3 件保底只適用於有銷量或 90 天內上市的新品；舊品零銷量維持 0
- Safety Review 的 Y／周轉所需量與「P90D 0 Sales → ND」override 共用同一新品判定，避免重複計算與定義漂移

### 店舖精簡SKU模式

- 三個月 Net Sales 先按原值相加，最後才將總和下限為 0，令跨月退貨可抵銷同品項其他月份銷貨
- Top N% 長尾保護：達標點落在 1 件長尾且整組納入會令分類 100% 入選時，只保留 > 1 件者；全組同為 1 件時維持整組納入，避免清空分類

### Safety Stock 月度變化分析

- 月化先保留浮點精度，彙總至月度粒度後才四捨五入取整，避免 1 件長尾品項逐列取整失真

### 轉貨（P90D 0 Sales／ND SKU with Stock）

- 「補到 14 日」封頂時，集中選店先排除已滿倉（14 日需求 0）的候選店；「auto」所選店舖需求不足時依銷量向後遞補；全部候選店皆滿倉時仍按原集中規則選店，狀態標示「接收店 14 日需求已滿（保留原店）」

### 其他

- 修正頁尾合計／註腳列判斷在 `Total` 首字母大寫時漏剔除（`Series.str.match` 傳入已編譯正則時忽略 `IGNORECASE`）
- 使用說明、模式說明、Excel 說明頁與 README 同步更新
- 新增 12 項回歸測試；全量 `python -m pytest -q` **1,792 項通過**
- Change: `version.py` 1.104.0 → 1.105.0

## v1.104.0 (2026-11-13)

Top N% 母體改為可選：側欄新增「🏷️ Top N% 母體」下拉（`MCH2` 中類（預設）／`MC` 小類／`Adj. SST` 陳列分類），兩個模式共用；同一份來源可即時比較不同母體：

- **預設** — `MCH2`（如「0101 - FACE & NECK」）；切換後重跑即按新母體重算，欄名不變（判定欄名不含母體），不會兩套並存
- **退回鏈** — 所選欄缺欄時按 `MCH2` → `MC` → `Adj. SST` 逐級退回並列 warning；三者皆缺才單一分組；選 `MC` 時只退 `Adj. SST`
- **介面** — 原模式與指定店舖模式的側欄各加母體下拉；結果頁指標卡、說明與「母體已切換但未重算」提示都會顯示實際使用的母體（`stats.group_column`）
- **實測（`By SKUxShop_HA21_12Nov2026.xlsx`，153,053 行、34 店、HA21 3,830 SKU、Top 80%、P73D）**

  | 母體 | 分類數（全表／HA21） | HA21 件數 | HA21 同 Nature 件數 | HA21 金額 | 全表件數 | 全表金額 | 全表轉換 |
  | --- | --- | --- | --- | --- | --- | --- | --- |
  | Adj. SST | 10／10 | 1,205 | 1,505 | — | 47,514 | 42,066 | 3.3 秒 |
  | MCH2（預設） | 78／67 | 1,423 | 1,751 | 1,264 | 55,452 | 47,686 | 4.9 秒 |
  | MC | 212／169 | 1,559 | 1,890 | 1,384 | 60,951 | 52,913 | 9.7 秒 |

- **測試** — 新增 6 項（預設 MCH2、`group_by` 選 MC／Adj. SST、退回鏈、指定店舖切換母體、母體選擇正規化），`test_shop_simplify.py` 110 項通過
- **文件** — README、使用說明、模式說明全部改為「母體可選，MCH2 預設」
- Change: `version.py` 1.103.0 → 1.104.0

## v1.103.0 (2026-11-13)

Top N% 的母體由 `Adj. SST` 改為 `MC`（品類，如「0101004 - AMPOULES & SERUM」）：店舖主管發現舊口徑用錯分組，改用 MC 後每個品類各自一條 N% 線（兩個模式共用同一引擎）：

- **改動** — `MC` 為預設母體分組欄（`_SHOP_SIMPLIFY_TOP80_GROUP_COLUMN`）；原模式的件數／金額兩欄、「該店 件數 vs 該店 金額」對比，以及指定店舖變體的店舖／同 Nature 四欄與兩欄對比，全部改按 MC 分組；統計卡的「分類數」同步改為 MC 品類數（`group_count`／`group_column`）
- **缺欄處理** — 來源缺 `MC` → 退回 `Adj. SST` 並列 warning（舊檔行為不變）；`MC` 與 `Adj. SST` 皆缺 → 單一分組並列 warning；不停止計算
- **實測（`By SKUxShop_HA21_12Nov2026.xlsx`，153,053 行、34 店、HA21 3,830 SKU）** — 指定店舖（Top 80%、P73D）：件數店舖 **1,559**（Adj. SST 1,205）、同 Nature **1,890**（1,505）、金額店舖 **1,384**，轉換 1.5 秒；原模式全表：件數 60,951（47,514）、金額 52,913（42,066），轉換 9.7 秒（MC 分組較細，較 SST 多約 6 秒）
- **介面／文件** — 模式說明、側欄說明、結果頁指標卡與說明、使用說明、README 全部改寫為「MC 分類（缺欄時退回 Adj. SST）」
- **測試** — 新增 3 項（同時有 MC／Adj. SST 時以 MC 為母體、缺 MC 退回 Adj. SST、指定店舖店舖＋同 Nature 雙母體）、更新 3 項（缺欄 warning、統計鍵、測試名稱）；`test_shop_simplify.py` 106 項通過
- Change: `version.py` 1.102.0 → 1.103.0

## v1.102.0 (2026-11-13)

店舖精簡SKU模式（多店輸出）補齊金額口徑：與指定店舖變體一樣同時輸出件數與金額判定，並加一欄「該店 件數 vs 該店 金額 Top N%」四象限對比；Top 比例可選 80%（預設）或 70%：

- **新增三欄** — `是否該店的Top N%（件數）`、`是否該店的Top N%（金額）`、`該店 件數 vs 該店 金額 Top N%`；對比值為 `兩者皆是`／`僅店舖件數`／`僅店舖金額`／`兩者皆非`，一眼看出同一間店的件數與金額是否同為核心；位置在「過去90日有無存貨」之後，三個回覆欄維持最後
- **金額母體** — `Net Sales (P{N}D)`＝`Net Sales (M-2)`＋`(M-1)`＋`(CM - MTD)`，負數（退貨）視為 0；欄名帶實際覆蓋日數，緊接 `Sold Qty (P90D)`；`N` 由數據截止日（T-1）的 MTD 日數＋兩個整月日數決定（例：11 月 12 日 → 12＋31＋30＝73 日 → `P73D`）
- **介面** — 原模式側欄新增「🎯 Top 比例」與「📅 數據截止日（T-1）」（預設昨日），切換後須重新執行；結果頁新增金額／對比指標卡、四象限計數表、件數 Top／金額 Top／僅店舖件數／僅店舖金額／兩者皆非五個預覽分頁，下載檔名帶 Top 比例與視窗
- **母體** — 每間店自己的 `(Site Code, Adj. SST)`：每個分類內由高至低累計，首次達該店該分類 N% 即屬 Top N%；同一銷量／金額整組納入或排除，分類之間不互相擠佔；不設同 Shop Nature 判定
- **比例與視窗切換** — 欄名隨比例與截止日改變，重跑自動移除舊判定欄、舊對比欄與舊 `Net Sales (PxxD)`（含 v1.101 以前無後綴的 `是否該店的Top 80%`），不會兩套並存
- **缺欄處理** — 三個月 Net Sales 任一缺失 → 只輸出件數判定並列 warning（不加金額欄與對比欄）；逐店金額合計為 0 → 該店金額判定全「否」，並彙總成一條 warning（不逐店洗版）
- **Excel** — 件數／金額判定欄寬 22.0、對比欄 26.0；`Net Sales (P{N}D)` 套用與三個月 Net Sales 相同的數字格式；對比欄底色 `兩者皆是`＝青綠（#99E6CC）、`兩者皆非`＝粉紅（#FFC7CE），與指定店舖變體共用同一比對與著色規則
- **實測（`By SKUxShop_HA21_22Oct2026.xlsx`，4,704 列、P82D、轉換 0.5–0.6 秒）** — Top 80%：件數 813／金額 694，對比 兩者皆是 510／僅店舖件數 303／僅店舖金額 184／兩者皆非 3,707（件數 813 與 v1.98.0 的「是否該店的Top 80%」完全一致）；Top 70%：524／484，308／216／176／4,004
- **測試** — 新增 10 項（金額判定四態、逐店金額母體獨立、金額欄位置與視窗、負數 clip、缺欄退回、70% 欄名與判定、換比例與視窗去重、統計、對比底色、標籤契約）；`test_shop_simplify.py` 103 項通過，全套 **1,767 項通過**（6 項既有失敗：`_clean_dataframe` 合計列與 CEN 檔相關，HEAD 基準同樣失敗，與本改動無關）
- Change: `version.py` 1.101.1 → 1.102.0

## v1.101.1 (2026-11-13)

對比欄加底色，讓四象限在 Excel 一眼可讀：

- **兩者皆是** — 青綠底 `#99E6CC`（核心，優先保留）
- **兩者皆非** — 粉紅底 `#FFC7CE`（精簡候選）
- **其餘兩態** — 僅店舖／僅同Nature 不著色，避免全表花花綠綠
- **範圍** — 只作用於 `{店舖} vs 同Nature Top N%（件數）`／`（金額）` 兩欄；原有「無賣」淡紅、紅色底規則（Discontinued／ND／無存貨）與綠色／紫色重點欄不變
- **同步** — Excel `Export` 與結果頁預覽（`Styler`）用同一組顏色與同一比對規則（去前後空白）
- **測試** — 新增 2 項（件數／金額對比欄底色，並確認僅店舖、僅同Nature 不著色），`test_shop_simplify.py` 93 項、全套 **1,763 項通過**（0 失敗）
- Change: `version.py` 1.101.0 → 1.101.1

## v1.101.0 (2026-11-13)

指定店舖變體新增「店舖 vs 同 Nature」四象限對比欄（件數／金額各一），讓 SCT 直接看同一 SKU 在兩邊是否同為 Top N%（主管要求：不要分兩欄自己對，要一眼看出「兩邊都核心」與「只有一邊」）：

- **新增欄** — `{店舖} vs 同Nature Top N%（件數）`、`{店舖} vs 同Nature Top N%（金額）`；值為 `兩者皆是`／`僅店舖`／`僅同Nature`／`兩者皆非`
- **同一口徑同一比例** — 對比只用同口徑（件數或金額）與同一 N%（70 或 80）的兩個判定欄合成，不會拿件數店舖 Top 比金額同 Nature Top
- **欄序** — 每個口徑依次為「店舖 Top → 同 Nature Top → 對比」，件數在前、金額在後；回覆欄維持最後
- **結果頁** — 指標卡下新增四象限計數表（件數／金額並排），附「兩者皆是＝核心優先保留／僅店舖＝本店特色／僅同Nature＝可考慮補貨／兩者皆非＝精簡候選」說明
- **邊界** — 缺 `Shop Nature` 或該店 Nature 空白時對比欄留空；缺三個月 Net Sales 時只加件數對比；換比例或截止日重跑會自動移除舊對比欄
- **Excel** — 對比欄寬 26.0、表頭自動換行；`Summary` 不變
- **實測 HA21（3,833 SKU、Top 80%、P73D）** — 件數：兩者皆是 1,052／僅店舖 153／僅同Nature 431／兩者皆非 2,197；金額：946／143／555／2,189；轉換 0.68 秒
- **測試** — 新增 6 項（四態齊備、金額用金額旗標、缺 Nature 留空、統計計數、換比例去重、缺金額只出件數對比），`test_shop_simplify.py` 91 項、全套 **1,761 項通過**（0 失敗）
- Change: `version.py` 1.100.1 → 1.101.0

## v1.100.1 (2026-11-13)

指定店舖變體的四個判定欄一律標示口徑：件數欄加「（件數）」、金額欄維持「（金額）」，避免四欄並排時同名混淆：

- **欄名** — `是否HA21的Top 80%（件數）`／`是否同Shop Nature的Top 80%（件數）`／`是否HA21的Top 80%（金額）`／`是否同Shop Nature的Top 80%（金額）`；比例與口徑都寫在欄名上，貼到回覆表或轉寄都不會失義
- **原模式不變** — 「店舖精簡SKU模式」（多店輸出）只有件數一種口徑，欄名維持 `是否該店的Top 80%`，不加後綴；同一份來源重跑時舊欄（含未加後綴的舊版欄）會自動移除
- **Excel 欄寬** — 兩組判定欄同為 22.0（店舖）／26.0（同 Nature），四欄並排整齊；表頭自動換行
- **相容** — 欄名解析改為「含 Top N% 即屬判定欄」，`（件數）`／`（金額）` 後綴都認得，統計、去重、預覽分頁與下載不受影響
- **測試** — 新增 1 項（四欄後綴、不得疊字、原模式不加後綴），`test_shop_simplify.py` 85 項、全套 **1,755 項通過**（0 失敗）
- Change: `version.py` 1.100.0 → 1.100.1

## v1.100.0 (2026-11-13)

店舖精簡SKU模式(指定店舖) 同時輸出「件數」與「金額」兩組 Top N% 判定（共四欄），並可自選數據截止日決定金額視窗（店舖主管要求：件數看動銷、金額看貢獻，兩張清單交叉比對）：

- **金額母體** — 來源只有月欄，故以 `Net Sales (M-2)`＋`Net Sales (M-1)`＋`Net Sales (CM - MTD)` 相加，負數（退貨）一律視為 0；欄名帶實際覆蓋日數，如 `Net Sales (P73D)`，緊接 `Sold Qty (P90D)` 之後
- **數據截止日（T-1）** — 側欄新增「📅 數據截止日」，預設昨日；系統按截止日自動計 MTD 日數＋M-1 全月＋M-2 全月（11 月 13 日執行 → 截止 11 月 12 日 → 12＋31＋30＝**73 日** → `P73D`）；上傳舊月份檔案可改選該檔截止日
- **四欄判定** — 件數：`是否{店舖}的Top N%`／`是否同Shop Nature的Top N%`；金額：同上加「（金額）」後綴；N 可選 80%（預設）／70%，四欄同步
- **母體** — 兩組都按 `Adj. SST` 分類獨立累計（同一銷量／金額整組納入或排除、分類之間不互相擠佔）；同 Nature 母體為來源檔內同 Nature 全部店舖按分類加總
- **結果頁** — 分「📦 件數口徑」「💰 金額口徑」兩組指標卡（件數 4 張、金額 3 張），預覽分頁增至 5 個（全部／件數兩項皆非／件數 Top／金額兩項皆非／金額 Top）；切換比例或截止日未重算時以結果檔欄名標示並提示
- **缺欄處理** — 三個月 Net Sales 任一缺失 → 只輸出件數兩欄並列 warning；任一母體合計為 0 → 該組全部「否」並列 warning；更換截止日重跑會自動移除舊 `Net Sales (PxxD)` 與舊（金額）欄
- **實測（`By SKUxShop_HA21_12Nov2026.xlsx`，3,833 個 SKU、10 個 Adj. SST 分類、Top 80%、P73D）** — 件數：店舖 1,205／同 Nature 1,483／兩項皆非 2,197；金額：**1,089／1,501／2,189**；兩者店舖層只 **808 個重疊**（件數獨有 397 個中位單價 $25.9、金額獨有 281 個中位單價 $204）；轉換 0.7 秒
- **測試** — 新增 9 項（視窗日數含閏年、四欄判定、負數 clip、缺欄退回、零母體、統計、Excel 欄寬、換視窗去重），`test_shop_simplify.py` 84 項、全套 **1,754 項通過**（0 失敗）
- Change: `version.py` 1.99.0 → 1.100.0

## v1.99.0 (2026-11-13)

店舖精簡SKU模式(指定店舖) 的 Top 比例改為可自選 70%／80%（店舖主管要求：可視乎精簡力度選擇門檻）：

- **介面** — 側欄「🎯 Top 比例」可選 **Top 80%（預設）** 或 **Top 70%**；判定門檻、欄名、結果頁指標卡／分頁／下載檔名同步（`是否HA21的Top 70%`、`是否同Shop Nature的Top 70%`、`I14 店舖精簡SKU模式_HA21_Top70_指定店舖_…`）
- **判定** — 兩個判定欄改為接收 `top_ratio`：在每個 `Adj. SST` 分類內累計至該分類 N% 即屬 Top N%；同一銷量整組納入或排除，分類之間不互相擠佔
- **比例寫法** — `transform_shop_simplify_site(..., top_ratio=...)` 接受 `0.7`／`70`／`"70%"`；未提供時維持 `0.8`，故舊呼叫端與欄名完全不變；超出 (0, 1] 或非數值會拋 `ValueError`
- **切換比例** — 欄名隨比例改變，重跑時自動移除舊比例判定欄（不會同時存在 Top 80% 與 Top 70%）；已執行 70% 後在側欄改回 80% 但未重算時，結果頁仍以實際欄名標示 Top 70%，並提示按「⚙️ 執行報表轉換與分析」重新計算
- **統計** — `shop_simplify_site_stats` 由欄名取回實際比例（新增 `ratio`），介面參數與結果檔不一致時以結果檔為準
- **Excel** — 判定欄寬度：店舖欄 14.0、同 Nature 欄 16.0（70% 與 80% 一致）
- **原模式不變** — 店舖精簡SKU模式（多店輸出）仍固定 80%，欄名 `是否該店的Top 80%` 與行為不變
- **實測（`By SKUxShop_HA21_12Nov2026.xlsx`，3,833 個 SKU、10 個 Adj. SST 分類）** — Top 80%：店舖 1,205／同 Nature 1,483／兩項皆非 2,197；Top 70%：**822／1,042／2,656**；轉換 0.3–0.6 秒
- **測試** — 新增 12 項（70% 欄名與判定、同 Nature 只計同 Nature、比例寫法與非法值、每分類獨立累計、切換比例去重、統計比例、Excel 欄寬）；`test_shop_simplify.py` 75 項、全套 **1,745 項通過**（0 失敗）
- Change: `version.py` 1.98.0 → 1.99.0

## v1.98.0 (2026-11-12)

店舖精簡SKU模式（原模式）加上「是否該店的Top 80%」：只算每間店自己的 Top 80%，不設同 Shop Nature 判定（店舖主管要求：多店輸出也要一眼看出核心 SKU）：

- **判定** — 以 `(Site Code, Adj. SST)` 為母體，每間店每個分類各自一條 80% 線；分類內按 `Sold Qty (P90D)` 由高至低累計，累計首次達該店該分類總銷量 80% 的 SKU 為「是」；同一銷量整組納入或排除，分類之間不互相擠佔（與指定店舖變體的店舖判定同一引擎）
- **欄位** — `是否該店的Top 80%`，位置在「過去90日有無存貨」之後、三個回覆欄之前；Export 由五個固定欄位變六個，欄寬 14.0（沿用 Top 80% 欄的寬度規則）
- **不設同 Nature 判定** — 原模式不加「是否同Shop Nature的Top 80%」；指定店舖變體仍用「是否{店舖}的Top 80%」＋「是否同Shop Nature的Top 80%」，並以 `include_shop_top80=False` 關閉原模式的新欄，避免重複
- **缺欄處理** — 缺 `Site Code` → 全表視為單一店舖並列 warning；缺 `Adj. SST` → 每店單一分組並列 warning；不停止計算
- **實測（By SKUxShop_HA21_22Oct2026，4,704 列）** — 「是」813 個，與指定店舖變體「是否HA21的Top 80%」逐列完全相同；Summary 與紅色底規則不變
- **測試** — 新增 6 項（每店各自 80% 線、同店 Adj. SST 分類不互擠、零銷全「否」、缺 SST／缺 Site Code 退回並列 warning、匯出欄寬與不含 Nature 欄），`test_shop_simplify.py` 63 項通過，全套 **1,733 項**（其中 6 項為既有失敗，與本改動無關）
- **文件** — README（模式說明、Export 欄位、工作表一覽）、使用說明、模組 docstring
- Change: `version.py` 1.97.0 → 1.98.0

## v1.97.0 (2026-11-12)

店舖精簡SKU模式的 Export 加紅色底標示：把「應優先精簡」的列值一眼挑出來（店舖主管要求）：

- **紅色底條件** — `Item Status`＝`Discontinued`、`RP Type`＝`ND`、`過去90日有無存貨`＝`無存貨` 三類值以紅色底（FF9999）標示於該欄的儲存格；三項可同時出現在同一列（各自標示各自的欄）
- **比對方式** — 去除前後空白、忽略大小寫（`discontinued `、`nd` 同樣命中）；來源缺該欄時該條件自動略過，不影響其他條件
- **與既有顏色並存** — `RP Type` 原本整欄綠色，ND 列的紅色底最後套用故會蓋過綠色；`過去90日有無賣過`＝`無賣` 的淡紅（F2DCDB）維持不變，與新紅色底並列可同時出現
- **適用範圍** — 兩個模式共用同一匯出引擎（`generate_excel_shop_simplify`），故店舖精簡SKU模式與指定店舖變體一併生效；Summary 工作表不變
- **文件** — 使用說明、README 的 Export 格式段落補上紅色底規則
- **測試** — 新增 3 項（三條件同時命中／大小寫與空白變體、缺欄時略過、指定店舖變體生效），全套 **1,727 項**（其中 6 項為本次改動前已存在的既有失敗：`test_transformer` 合計列、`test_p90d_transfer` 合計列、`test_forecast_cen_file` 兩項，與本改動無關）
- Change: `version.py` 1.96.2 → 1.97.0

## v1.96.2 (2026-11-12)

Streamlit 執行 80 萬行的實測與配套（回答「在 Streamlit 跑」的容量問題）：

- **實測（HA21 來源檔複製 10 份、字串不共用，83.7 萬行）** — 載入後行程 RSS **1.57GB**；執行 `transform_shop_simplify_site` 峰值 **2.33GB**，轉換 3.4 秒；8.37 萬行則為 RSS 0.40GB／峰值 0.77GB
- **每個 session 各自保留** — Streamlit 不跨 session 共用 `df_input`，上傳檔位元組亦由 upload manager 保留（80 萬行約 200–220MB），故單一使用者常駐約 1.6–1.8GB、峰值約 2.3–2.6GB；2 人同時執行約 5GB
- **rerun 成本** — `count_valid_source_rows` 每次重跑約 0.51 秒，改為按檔案 key 快取（同一檔案只算一次）；表格預覽仍只送 `head(200)`（整表 Arrow 需 483MB／0.52 秒，故不做全表預覽）
- **設定** — `server.maxMessageSize` 由預設 200MB 放寬至 300MB，與 `maxUploadSize` 一致，避免大檔 Excel 下載失敗
- **介面** — 上傳 30 萬行以上檔案時顯示大檔提示（估算常駐／峰值記憶體、同時使用人數、釋放記憶體建議）
- **文件** — README 容量建議改為實測數字表（8.4 萬行／80 萬行的常駐、峰值與建議 RAM）
- Change: `version.py` 1.96.1 → 1.96.2

## v1.96.1 (2026-11-12)

店舖精簡SKU模式(指定店舖) 的大檔效能：全表只做向量化清理，`Item_Shop` 逐列解析、排序與回覆欄處理延後至篩選店舖後才做（輸出結果不變）：

- **改動** — `transform_shop_simplify_site()` 改為：全表 `_clean_dataframe` → 以 `(Adj. SST, SKU)` 算好同 Nature 的 Top 80% → 篩選指定店舖 → 才呼叫原模式轉換（逐列解析、排序、加欄）。全表清理結果與中間 Series 及早 `del` + `gc.collect()`，避免 80 萬行時同時保留多份全表
- **實測（以 HA21 來源檔複製成多店模擬）** — 41.8 萬行：15.1s → **3.7s**，Python 記憶體峰值 1.06GB → **0.45GB**；83.7 萬行：**6.7s**、峰值 0.90GB（另加輸入全表約 1.3GB）；HA21 輸出仍是 3,833 行、店舖 Top 80% 1,205、同 Nature 1,483、兩項皆非 2,197，逐欄比對與優化前一致（浮點差異 < 1e-11，屬 Excel 讀回精度）
- **整體流程參考** — 8.37 萬行／22.5MB 以 calamine 讀取 2.5 秒，線性外推 80 萬行約 25 秒；全表 DataFrame 約 1.3GB。上傳上限由 **200MB 放寬至 300MB**（80 萬行以現有欄位密度估算約 200–220MB）
- **測試** — 新增 1 項效能契約（只解析指定店舖的列，`calls == [2]`），全套 **1,724 項通過**
- Change: `version.py` 1.96.0 → 1.96.1

## v1.96.0 (2026-11-12)

店舖精簡SKU模式新增「指定店舖」變體：只為一間指定店舖（如 HA21）列出 SKU，並判斷每個 SKU 是否屬該店 Top 80%、是否屬同 Shop Nature Top 80%——兩個判定均以 **Adj. SST 分類為母體**，在每個分類內獨立累計（店舖主管要求：一眼看出哪些 SKU 是核心、哪些是精簡候選）：

- **新模式** — `店舖精簡SKU模式(指定店舖)`；介面以 Site Code 下拉選單指定店舖，不設 Shop Nature 篩選（母體由該店 Shop Nature 決定），輸出只含該店列
- **Top 80% 判定（按 Adj. SST 分類）** — 在每個 `Adj. SST` 分類內按 `Sold Qty (P90D)` 由高至低累計，累計銷量首次達該分類總銷量 80% 即屬 Top 80%；同一銷量的 SKU 整組納入或整組排除，避免同銷量被隨意切開；分類之間不互相擠佔（Local、Private Label、Sole Agent 等各自有自己的 80% 線）
- **兩個母體** — 店舖層為該店每個 Adj. SST 分類；Nature 層為來源檔內同 `Shop Nature` 全部店舖的同 SKU 銷量**按 Adj. SST 分類**加總（其他 Nature 不計入）
- **欄序** — `過去90日有無賣過`／`過去90日有無存貨`／`是否{店舖}的Top 80%`／`是否同Shop Nature的Top 80%`／`SCT建議`／`Shop 回覆新的NDRF`／`如果RF的Safety Qty`；兩個判定欄只加在指定店舖的列，三個回覆欄維持最後並一律留空
- **沿用規則** — 清理（剔除 Total／Applied filters／117 - Marketing）、`Item_Shop` 解析 SKU Desc／Shop Name、刪除欄名含 Value 的欄位、Brand／SKU 文字排序、`Summary`（Adj. MCH1 × Item Status）＋`Export` 兩個工作表與原模式完全相同；重跑舊輸出時自動移除舊 Top 80% 欄，不重複
- **邊界情況** — 缺 `Shop Nature` 或該店 Nature 空白 → Nature 欄留空並列 warning；缺 `Adj. SST` → 退回全店／全 Nature 單一分組並列 warning；該店 `Sold Qty (P90D)` 合計為 0 → 兩個判定欄全部「否」並列 warning；同 Nature 在來源檔只有一間店舖 → 列 warning（Nature 判定與店舖判定相同）；指定店舖不存在 → 停止並提示；Site Code 大小寫不敏感比對
- **結果頁** — 指標卡（SKU 數／店舖 Top 80%／同 Nature Top 80%／兩項皆非）＋「全部明細」「兩項皆非」「店舖 Top 80%」三個預覽分頁；下載檔名帶店舖（`I14 店舖精簡SKU模式_HA21_指定店舖_YYYYMMDD_HHMM.xlsx`）
- **實測（`By SKUxShop_HA21_12Nov2026.xlsx`）** — 清洗後 3,833 個 SKU、10 個 Adj. SST 分類；店舖 Top 80% 1,205 個、同 Nature Top 80% 1,483 個、兩項皆非 2,197 個（例：`01 - Local` 1,519 個 SKU 中 512 個屬店舖 Top 80%、656 個屬同 Nature Top 80%；`03 - Private Label - (1)Major` 720 個中 221／230 個）；轉換耗時 1.3 秒（不含 Excel 匯出）
- **測試** — `tests/test_shop_simplify.py` 新增 20 項（註冊、只輸出指定店舖、累計 80% 與同銷量整組、Adj. SST 各分類獨立、Nature 只計同 Nature、零銷量、缺 Nature／Nature 空白、缺 Adj. SST 退回、無效店舖、大小寫、單店 Nature、重跑去重、統計、Excel 欄位與欄寬），全套 **1,723 項通過**
- Change: `version.py` 1.95.4 → 1.96.0

## v1.95.4 (2026-11-12)

轉貨接收店集中規則抽成獨立規範，供其他調貨專案共用（本次不改任何計算結果）：

- **共用規範三件套** — `TRANSFER_RULES_SPEC.md`（R1–R9 規則、pseudocode、不變量、參數表、邊界情況、跨專案接入方式）、`transfer_rules.py`（零依賴參考實作，只用標準庫）、`transfer_rules_golden.json`（781 個驗收向量，任何語言可用）
- **`transfer_rules.py`** — `ReceiverPolicy`（每間目標件數／分類覆寫／件數上限階梯／保底件數）、`select_pool`（選店次序：銷量 desc、Site Code asc）、`allocate_proportional`／`allocate_concentrated`／`allocate_with_caps`、`daily_demand`（14 日需求）、`plan_allocation` 入口、`fingerprint()`（參數指紋，供追溯）、`format_rule_table()`（分檔表由程式產生，文件與 UI 不再手抄）
- **引擎改為委派** — `modes/transfer_p90d.py` 保留原本常數作為參數來源（`_TRANSFER_POLICY`），`_auto_receiver_count`／`_auto_receiver_cap`／`_auto_receiver_target`／`_allocate_*`／`_receiver_cap`／選店一律呼叫共用模組，同一套規則不再有兩份實作；P90D 與 ND 兩個轉貨模式共用
- **參數驗證統一** — 非整數浮點（如 `3.5`）不再悄悄截斷成 3 間，改為與 `0`／負數／亂字串同樣報 `ValueError`
- **驗收** — `scripts/gen_transfer_rules_golden.py` 由引擎重算向量並比對，`--check` 只驗不寫；`tests/test_transfer_rules.py` 816 項（黃金向量、引擎委派同值、R1–R9 不變量隨機測試、邊界、參數覆寫、規範文件分檔表不得漂移），全數 **1,703 項通過**
- Change: `version.py` 1.95.3 → 1.95.4

## v1.95.3 (2026-11-12)

轉貨模式「按件數自動集中」再收緊（店舖主管要求：10 件以上也盡量減少接收店；0302 迷你裝更集中）：

- **件數上限（新增）** — 10–30 件最多 **5 間**、30–60 件 **6 間**、60–90 件 **7 間**，之後每 30 件加 1 間；3 件或以下 1 間、4–6 件 2 間、7–9 件 3 間維持不變。過往按 ceil(件數 ÷ 3) 線性增長（30 件＝10 間），件數越多店數越失控
- **`0302 - MINIATURE` 每間 4 件（MCH2 判定）** — 迷你裝 4 件或以下集中 1 間、5–8 件 2 間、9–12 件 3 間，之後每間 4 件，再受同一件數上限約束；`0303 - MINIATURE SET` 及其他分類維持每間 3 件；來源檔缺 MCH2 欄時不套用（行為與舊版相同）
- **實測（By SKUxShop_HC44to EvaLine_NDSKU，HC44 轉出 1,287 件、341 SKU）** — 最多接收店 9 → 6 間；13–20 件 SKU 平均 5.7 → 4.8 間、21 件以上 8.7 → 5.3 間；轉貨行數 497 → 479；1,287 件仍全數分配（未分配 111 件同前，屬無 RF 有銷售店可接收）。0302 迷你裝 23 個 SKU：平均 2.1 間（不限）→ 1.1 間
- **介面與文件** — 兩個轉貨模式的步驟三說明、即時摘要、Excel 說明頁（參數、集中規則、提示）、模式說明橫幅、使用說明頁與 README 同步
- **測試** — 新增 6 項（件數上限階梯、MCH2 目標件數、0302 四件一間、0303 不受影響、缺 MCH2 欄行為不變），全數 887 項通過
- Change: `version.py` 1.95.2 → 1.95.3

## v1.95.2 (2026-11-12)

來源檔尾部合計列（Column A＝`Total`）與 `Applied filters` 註腳的剔除加固，並在首屏如實顯示有效行數（店舖主管回報「Total 列好像被計入」）：

- **背景** — 上載 `By SKUxShop_HC44to EvaLine_NDSKU_12Nov2026.xlsx`（4,953 行）時，首屏「總資料行數」顯示 4,953，而 Excel 有效明細為 4,950，相差的正是尾部 `Total` 合計列、全空白列與 `Applied filters` 註腳，容易被理解為 Total 列已計入計算
- **核實** — 轉貨等所有模式的計算本來已剔除該列：同一檔案含 Total 與完全剔除後跑出的轉貨計畫完全相同（HC44：ND 1,287 件／341 SKU／850 行、P90D 367 件／122 SKU／233 行），Total 列的 Site Code／SKU 也沒有進入候選或重複列檢核
- **顯示修正（本次主改動）** — 首屏卡片由「總資料行數」改為「**有效資料行數**」，說明文字顯示「原始 4,953 行｜已剔除 3 行合計／註腳與空白列」；「預覽前 20 筆原始資料」摺疊區加註 Total 與 Applied filters 已自動剔除、不參與計算
- **清理加固** — `_footer_row_mask` 不再依賴 `Buyer` 有值或第一欄名為 `Item_Shop`：改為同時檢查 `Buyer`、`Item_Shop` 與**表格第一欄（Excel Column A）**，匯出工具改掉第一欄標題時仍能剔除；先剔除合計／註腳列再處理 `Buyer` 空白列（Total 列的 Buyer 可能有值，只靠 `dropna` 不足）
- **避免誤刪** — 品項欄與第一欄只認純 `Total`／`Grand Total`（可帶冒號）與 `Applied filters`，不再用 `startswith("total")`，避免把「Total Care 洗髮水」這類以 Total 開頭的商品名一併刪掉；`Buyer` 欄維持原有寬鬆比對以免回歸
- **影響範圍** — 20 個模式共用同一清理器（`_clean_dataframe`），全部一致；計算結果對現有檔案不變
- **測試** — 新增 7 項（Total 列的 Buyer 有值、第一欄改名、Applied filters 註腳、正常商品名不被誤刪、有效行數統計、轉貨候選與計畫不受 Total 列影響 ×2），全數 882 項通過
- Change: `version.py` 1.95.1 → 1.95.2

## v1.95.1 (2026-11-12)

ND SKU with Stock Review(轉貨模式) 同步啟用「按件數自動集中」（店舖主管同一訴求：原本按銷售比例分給全部有銷售 RF 店舖，太分散、出貨要多箱）：

- **介面預設改為「按件數自動集中」** — 步驟三「接收店舖集中模式」新增此選項並設為預設（index 0），保留「不限（原有：全數按比例）／集中 1–2 間／集中 3–4 間」；說明文字與即時摘要同步
- **規則與 P90D 模式一致** — 接收店數＝ceil(同 SKU 轉出總量 ÷ 3)：3 件或以下集中 1 間、4–6 件 2 間、7–9 件 3 間，如此類推（每間以 2–3 件為目標）；只取 Sold Qty (P90D) 最高的 RF 店舖（同銷量以 Site Code 排序），ND 店即使銷量更高亦不接收；分配時每間先保底 2 件、餘量按銷售比例（件數不足時均分），不出現只收 1 件的碎片
- **說明頁** — 集中規則加入保底描述；按件數自動集中改用專門提示（不列「超出上限」warning），固定上限模式維持原提示
- **實測（By SKUxShop_Stock Checking_03Sep2026，58 間轉出店、3011 件）** — ≤3 件 SKU 平均接收店 1.8 → 1.0、4–6 件 4.4 → 2.0、7–9 件 7.4 → 3.0；轉貨行數 1130 → 779（−31%）；每個「轉出店 × SKU」平均送往 5.5 → 3.8 間。轉出總量 3011 件全數分配，未分配 0
- **文件** — README、使用說明頁、模組說明（transfer_nd.py）同步；函式預設值仍為 `None`（程式呼叫行為不變，只有介面預設改變）
- **測試** — 新增 4 項（≤3 件 1 間、4–6 件 2 間、只在 RF 店中選店、說明頁措辭），全數 875 項通過
- Change: `version.py` 1.95.0 → 1.95.1

## v1.95.0 (2026-11-12)

P90D 轉貨模式新增「按件數自動集中」接收店安排（店舖主管反映原有按銷售比例分配過於分散，出貨要分多箱）：

- **按件數自動集中（P90D 0 Sales Review(轉貨模式) 預設啟用）** — 每個 SKU 的接收店數目改由同 SKU 轉出總量決定：**3 件或以下集中 1 間、4–6 件 2 間、7–9 件 3 間**，如此類推（接收店數＝ceil(轉出總量 ÷ 3)，令每間店以 2–3 件為目標）；只取 Sold Qty (P90D) 最高的店舖（同銷量以 Site Code 排序），集中後其餘有銷售店舖不獲該 SKU 的分配
- **每間保底 2 件，消除 1 件碎片** — 自動集中模式下先為每間接收店保底 2 件，餘量才按這批店舖的銷售比例以最大餘數法分配；件數不足時均分。例如 5 件分 2 間為 3＋2、10 件分 4 間為 3＋3＋2＋2，不會出現某店只收 1 件
- **選項保留** — 介面「步驟三：接收店舖集中模式」可選「按件數自動集中（建議）／不限（原有全數按比例）／集中 1–2 間／集中 3–4 間」；「不限」與固定上限的行為、數值完全不變（P90D 過往沒有集中選項，預設即為「不限」的舊行為）
- **可與 14 日封頂併用** — 集中模式先按件數選店，再套用「補到 14 日」上限（保底讓位於上限），仍未派完者列未分配；ND SKU with Stock Review(轉貨模式) 共用同一引擎，`receiver_limit="auto"` 於引擎層同樣可用（該模式介面維持原有「不限／1–2 間／3–4 間」選項）
- **說明與提示** — Excel 說明頁（兩個轉貨模式）新增「接收店舖集中模式」參數、集中規則與保底說明；結果頁顯示本次採用的集中方式；按件數自動集中不列「超出上限」warning（屬預期行為），固定上限模式維持原 warning
- **文件與介面** — README、使用說明頁、模式說明橫幅同步；`receiver_limit` 參數擴展為接受 `"auto"`（原 `None`／整數介面不變）
- **測試** — 新增 10 項（件數→店數公式、≤3 件 1 間、4–6 件 2 間、7–12 件 3–4 間、可用店舖不足、與 14 日封頂併用、保底不變量與極端權重、非法值、說明頁措辭、標籤），全數 871 項通過
- Change: `version.py` 1.94.2 → 1.95.0

## v1.94.2 (2026-11-11)

P90D 0 Sales 明細補回 M-2 快照庫存欄（`Shop Stock Qty (LLM)`）：

- **P90D 0 Sales Review(個別店舖)** — 匯出的「店舖90日零銷售ALL SKU」工作表新增 `Shop Stock Qty (LLM)` 欄，置於 `Shop Stock Qty (LM)` 之前（次序 LLM → LM → CM），方便店舖對照三個月快照；來源有 LLM 欄時才輸出，舊檔缺欄時不出現該欄，其餘欄位、排序與計算完全不變
- **P90D 0 Sales Review(Shop回覆)** — 兩版共用同一欄位契約，Top 10 明細同步顯示 `Shop Stock Qty (LLM)`（LLM 缺欄時不顯示），兩個版本對照一致
- **不影響** — 篩選準則、90 日有貨判定、By Shop／By Nature／By OM／By SKU／By Buyer 統計與其他工作表不變；LLM 仍屬選用欄位
- **文件** — 模組說明、使用說明頁（兩個模式的欄位說明）、README 選用欄位章節同步
- **測試** — 新增 3 項（ALL SKU 顯示 LLM 及 LLM→LM→CM 次序、舊檔缺欄不輸出、Excel 表頭次序；Top 10 顯示 LLM），全數 861 項通過
- Change: `version.py` 1.94.1 → 1.94.2

## v1.94.1 (2026-11-01)

用語統一（香港寫法）：把介面、Excel 說明文字與文件中的大陸商業／科技用語改回香港慣用寫法，計算邏輯、欄位與 Excel 固定表頭一律不變：

- **介面與說明文字** — 導出→匯出（30 處）、看板→儀表板（30 處）、存儲量→存量、配置決策→分配決策（18 處）、反饋→回饋、缺省→預設／未提供時、店鋪→店舖、支持→支援
- **技術用詞** — 緩存→快取、校驗→檢核、兼容→相容、自動適配→自動配合
- **措辭微調** — 「SKU 月銷量和存儲量分析」→「SKU 月銷量和存量分析」（含 tab 標籤與 Excel 區塊標題）；「釋放記憶體」提示改寫為「清除所有快取資料（含 st.cache_data 快取）…」，避免同句重複「快取」
- **不受影響** — 所有 DataFrame 欄名、Excel 固定表頭（如「調入需求量 (補到14日)」「需要調貨」「調貨後庫存」）、工作表名稱與計算結果完全不變；「庫存」經確認維持原樣（以不影響運作為先，且部分已屬 Excel 表頭）
- **文件** — AGENTS.md 新增「香港用語（避免大陸商業／科技用語）」對照表，供日後落筆依循；README、VERSION、AI_Decisions、JEV 風險評估同步
- **測試** — 858 項全數通過（僅註解與訊息文字改動，無邏輯變更）
- Change: `version.py` 1.94.0 → 1.94.1

## v1.94.0 (2026-10-29)

調貨邏輯風險修補（R1–R5）：對齊《跨OM組別調貨指引》與 v1.93.0 的 90 日有貨準則，補足調貨供給側與轉貨模式的缺口：

- **Safety Stock x NetStock Review「90 日 0 零售全數可轉出」須為真坐貨（R1）** — 供給側全數轉出由「Sold Qty (P90D) ≤ 0 且有庫存」收緊為：四個銷售期皆 ≤ 0 之外，Shop Stock Qty (LM)／(LLM) 欄存在時皆須 > 0（M-2／M-1 無貨＝期間剛調入／派貨，非全程有貨）、Launch Date 欄存在時排除距參考日期 90 天內新品（與「Past 90 Days 0 Sales 轉 ND」提示共用同一參考日期，實現指引規則三的除外條款）；0 零售但非真坐貨的列可轉出貨量按 0 計並列 warning（附排除原因：期別銷售不一致／M-2、M-1 無貨／90 天內新品）；欄不存在時視為準則成立（舊檔行為不變）。指引文件（§2 名詞、§4.2 供應方、§13 對照表、版本對應 v1.94.0）與 docx 已同步
- **P90D 0 Sales Review(轉貨模式) 轉出候選同受 90 日有貨準則與新品除外約束（R1）** — 候選與轉出判定由「P90D ≤ 0 且 CM > 0」增為：Shop Stock Qty (LM)／(LLM) 欄存在時另須 > 0、Launch Date 欄存在時排除 90 天內新品（各項排除列數分別列 warning；欄不存在時不生效）；MCH 分佈表與候選清單共用同一準則（新函數 build_mch_breakdown），介面各步驟數字一致；ND 轉貨模式不看銷售記錄，不受約束
- **P90D 轉貨模式接收店排除 ND（R2）** — RP Type 欄存在時，RP Type＝ND 的店舖不作接收（ND 不再補貨，調入只會形成新的積壓，與指引 4.1 同一原則；排除列數列 warning）；欄不存在時維持原有接收定義
- **轉貨模式「Site Code × SKU」重複列改為停止計算（R3）** — 過往「合併加總＋warning」改為直接停止並提示修正來源資料（與調貨段、指引第 3 節執行前檢核同一準則），避免重複匯出令轉出量倍增
- **轉貨單透明化（R4）** — 轉貨單新增「轉出店 Sold Qty (P90D)」欄（ND 模式仍在售亦照轉，銷量一目了然）與「接收店 14 日需求 (件)」欄（恆計算，供稽核）；ND 候選清單新增「有銷售 ND SKU 數」欄（＝ND 列中 P90D > 0 的 SKU 數）
- **接收量「補到 14 日」封頂（R5，兩個轉貨模式皆可選）** — 每間接收店最多接收其 14 日需求（P90D ÷ 90 × 14 無條件進位 − 調前庫存，最低 0，與調貨段「調入需求量」同一公式）；按銷售比例分配後超出上限的餘量在尚有需求的接收店之間重新分配，仍未派完者列未分配（狀態「接收店 14 日需求已滿（保留原店）」＋warning）；UI 於 P90D 模式新增步驟三、ND 模式於集中模式下新增勾選（可併用），Excel 說明頁同步
- **測試** — 重複列改期望停止、P90D 說明頁措辭測試更新（接收店 ND 排除為正式行為）、hybrid 零銷售捐贈測試補真坐貨前提；新增 90 日有貨／新品除外（轉貨模式＋hybrid，含欄不存在行為不變）、ND 接收排除（含缺欄不檢查）、轉出店銷量欄、有銷售 ND SKU 數、14 日封頂（上限、重分配、關閉零變動、_allocate_with_caps 不變量）與 LLM 整合延伸（hybrid 全數轉出＋轉貨模式）等 19 項；全數 858 項測試通過
- **範圍備註** — Stock Checking 模式自有的「無銷售但有存貨全數可釋放」規則（modes/stock_checking.py）本次未改（與 v1.93.0 範圍一致），如需對齊另行處理
- Change: version.py 1.93.0 → 1.94.0

## v1.93.0 (2026-10-26)

LLM（M-2 上上月庫存）納入 90 日有貨準則：來源檔含 `Shop Stock Qty (LLM)` 欄時，P90D 0 Sales 相關篩選另須 LLM 大於 0——M-2 無貨的列 90 日窗口內非全程有貨，不算真坐貨（解決過往只有 LM／CM 快照、60 日證據強當 90 日判斷的問題）。欄位仍屬選用：舊月份檔案（無 LLM 欄）所有行為不變：

- **過往背景** — 來源檔 `Shop Stock Status` 不改自身邏輯：LLM＝0、LM＞0、CM＞0 又無賣過的列仍標 P90D 0 Sales，由本系統篩選層按 LLM 準則排除並列 warning，對應模式如下
- **Past 90 Days 0 Sales** — 篩選由「四期銷售 ≤ 0 且 LM／CM 皆 > 0」增為 LLM 欄存在時 LLM 亦須 > 0；被排除列數列 warning
- **P90D 0 Sales Review(Shop回覆／個別店舖)** — 篩選增為「狀態＋LM > 0＋**CM > 0**（本次新增，過往只查 LM）」，LLM 欄存在時 LLM 亦須 > 0；三個月快照任何一個為 0 都代表期間曾有調貨／派貨移動（LM 或 LLM 為 0＝曾調走後再派貨；CM 為 0＝現時已無貨，可能已調離），不算真坐貨；排除列數按 CM／LLM 原因分別列 warning；模式說明、指標卡與使用說明文字同步更新
- **Safety Stock x NetStock Review／Stock Checking 的「Past 90 Days 0 Sales 轉 ND」判定** — `_hybrid_p90d_zero_sales_mask` 同步增為 LLM 欄存在時 LLM 亦須 > 0
- **Forecast Review** — 缺 `Shop Stock Qty (M-2)` 欄但有 LLM 欄時，M-2 期缺貨還原改以 LLM 代理（LLM ≤ 0 視為 M-2 缺貨，列 warning）；M-2 期還原由「永遠略過」變為新格式檔案可用；說明頁與 `stats` 新增 `m2_llm_proxy`
- **店舖精簡SKU模式** — 「過去60日有無存貨」擴為「**過去90日有無存貨**」＝ LLM／LM／CM 任一大於 0（Excel 固定表頭一併改名，屬經確認的資料契約變更）；三個庫存欄同時缺失才停止，缺任何欄位列 warning 說明以實際存在的欄位判定；結果頁指標卡與說明同步更新
- **文件與 UI** — README、使用說明頁、分析頁上載提示（v1.92 的「計算暫未使用」文字改為已納入說明）同步更新
- **測試** — 新增 `tests/test_llm_90day_rule.py` 18 項（五處準則、LLM＝0／NaN／負數排除、無 LLM 欄行為不變、排除列數 warning、CM＝0 排除與 CM 優先於 LLM 的歸因、LM＝0 靜默排除、Forecast LLM 代理還原與否、店舖精簡 90 日判定與缺欄提示）；`tests/test_shop_simplify.py` 更新欄名契約；全數 839 項測試通過
- Change: `version.py` 1.92.0 → 1.93.0

## v1.92.0 (2026-10-26)

系統加入 2026-10-26 起來源報表（By SKUxShop）新增 M-2（上上月，LLM）庫存欄位的認知；欄位一律為選用，任何計算邏輯暫不改動：

- **新增欄位** — `D001 Stock Qty (LLM)`／`Shop Stock Qty (LLM)`／`Shop Stock Value (LLM)`（M-2＝上上月庫存；語意對照 LLM＝上上月、LM＝上月、CM＝當月）；舊月份檔案沒有這些欄位，只有 2026-10-26 起的報表才有
- **中央定義** — 欄名集中定義於 `modes/common.py` 的 `M2_STOCK_LLM_COLUMNS`（生效日 `M2_STOCK_LLM_EFFECTIVE_DATE`），配 `available_m2_stock_columns(df)` 偵測檔案實際存在的 M-2 欄（前後空格容許）；之後各模式調整 M-2 計算時一律經此取欄，不另寫死欄名
- **非必須** — 全部模式的必要欄位檢核皆不要求這些欄位；存在時完整保留（清理、RAW 欄序重排、無欄位過濾的模式輸出一概帶出），缺失時行為與舊檔完全相同
- **既有規則互動** — `Shop Stock Value (LLM)` 屬金額欄：「RAW 明細轉化 (不含 Value)」與店舖精簡SKU模式依既有規則刪除、hybrid RAW 依既有規則隱藏，與其他 Value 欄一致，不另作處理
- **UI** — 上載後偵測到 M-2 欄位時顯示提示（已識別、將完整保留、計算暫未使用）；「必要欄位檢核標準」說明（分析頁 expander 與使用說明頁）加入選用欄位說明；舊月份檔案不顯示任何提示
- **文件** — README 必要欄位章節加入選用欄位說明
- **測試** — 新增 `tests/test_m2_llm_columns.py` 12 項（中央定義、非必要、偵測全／缺／部分／空格容許、檢核不受影響、清理與欄序重排保留、RAW 明細轉化端對端保留、不含 Value 變體只刪 Value 欄、實際 2026-10-26 檔案偵測）；全數 821 項測試通過
- Change: `version.py` 1.91.0 → 1.92.0

## v1.91.0 (2026-10-23)

P90D 0 Sales Review(Shop回覆) 新增「最多店舖無銷售 SKU」檢視，補足原有只按店舖顯示 Top 10 的角度；以公司店舖總數為分母計算無銷售店舖佔比：

- **母體與分母** — 店舖總數＝清理及 Shop Nature 篩選後的上載資料店舖數（Site Code 已刪除重複、空白不計），不是只有 P90D 0 Sales 的店舖數；例如公司 90 間舖、某 SKU 有 9 間無銷售，佔比＝9 ÷ 90＝10%
- **By SKU 增強** — 新增「排名」、「店舖總數 (分母)」、「無銷售店舖佔比」欄；佔比以 0-1 小數儲存，Excel 以 0.0% 顯示；總計列的排名與佔比留空
- **新增工作表** — 「最多店舖無銷售SKU」：按無銷售店舖數由大至小取前 20 個 SKU，附 SKU 屬性、無銷售店舖數、店舖總數 (分母)、無銷售店舖佔比及庫存總數；完整清單仍保留於 By SKU
- **UI** — By SKU 分頁改為「🏆 最多店舖無銷售 SKU」，顯示前 20 個 SKU 及百分比，另以 expander 提供全部 SKU；新增指標卡顯示最高 SKU 的「無銷售店舖數 / 店舖總數（佔比）」
- **範圍** — 個別店舖模式的 By SKU 亦同步新增分母及佔比欄；Top 10、By Shop、By Nature、By OM、By Buyer 的計算與欄位不變
- **效能** — 修正 `_build_op90d_by_sku` 預彙總路徑因 `np` 未匯入而長期退回逐 SKU 掃描的問題；改用 `pd.NA` 後啟用預彙總，數值與排序不變
- **測試** — `tests/test_overstock_p90d.py` 新增 6 項（分母、Shop Nature 篩選、分母覆寫、Top N 排名、空結果、Excel 工作表與 0.0% 格式）；全數 809 項測試通過
- Change: `version.py` 1.90.0 → 1.91.0

## v1.90.0 (2026-10-23)

ND SKU with Stock Review（轉貨模式）新增「接收店舖集中模式」選項，解決部分接收店舖只獲分配 1 件、過於分散的問題：

- **選項** — 步驟三可選「不限（原有）」、「集中 1–2 間」或「集中 3–4 間」；預設不限，原有分配結果不變
- **集中規則** — 每個 SKU 只取 Sold Qty (P90D) 最高的 2 間或 4 間 RF 接收店（同銷量以 Site Code 排序），再按這批店舖的銷售比例以最大餘數法分配；轉出總量仍力求全數接收
- **報表** — 說明頁新增「接收店舖集中模式」參數與計算說明；集中模式下 warning 列明未納入的「SKU × 有銷售接收店」組合數；結果儀表板顯示目前模式
- **範圍** — 只套用於 ND SKU with Stock Review（轉貨模式）；P90D 0 Sales Review（轉貨模式）行為與輸出完全不變
- **驗證** — `tests/test_transfer_nd.py` 新增 7 項集中模式測試（取最高銷量、4 間上限、單一接收店、同銷量 Site Code 排序、不限對照、無效參數、Excel 說明頁）；全套 803 項測試通過
- Change: `version.py` 1.89.0 → 1.90.0

## v1.89.0 (2026-10-22)

店舖精簡SKU模式輸出格式全面對齊店舖精簡回覆表範本（`I14 店舖精簡SKU模式_20261022_1136.xlsx`）：新增 Summary 工作表、Brand／SKU 排序與範本樣式，計算規則與三個留空回覆欄不變：

- **排序** — Export 依 `Brand`、`SKU`（文字）升序（SKU 以字串排序，故 "1000" 排在 "999" 前，與範本一致）
- **工作表** — `Summary`（`Adj. MCH1` × `Item Status` 的 SKU 列數，含總計；零值留空）＋ `Export`（回覆明細）；開啟檔案預設顯示 Export
- **Export 格式** — 表頭列高 70.5、自動換行、粗體、細框、置中置頂；凍結 F2、縮放 85%；套用範本欄寬與 15 個隱藏欄；`RP Type`／`Shop Stock Qty (CM)` 綠色（表頭＋資料）、`Sold Qty (P90D)` 紫色、`Shop 回覆新的NDRF`／`如果RF的Safety Qty` 綠色表頭、「無賣」列淡紅（F2DCDB）；指定數字格式（Shop Monthly Sold Qty (P90D)、Safety VS Monthly Sold Qty、Turnday (P90D Qty)、Sold Qty (M-2／M-1／CM - MTD)、Net Sales (M-2／M-1／CM - MTD)）
- **資料整理** — Launch Date 統一為 YYYYMMDD 整數（與範本 Excel 儲存格型別一致）；Turnday 的 inf 一律留空；浮點數保留完整精度（不再四捨五入）
- **驗證** — 以 `By SKUxShop_HA21_22Oct2026.xlsx`（4,706 列 → 清理後 4,703 列）實測：與範本 49 欄完全相同、逐欄資料 0 差異（SCT建議 依規格留空）、Summary 數值完全相同，凍結／縮放／列高／欄寬／隱藏欄／數字格式／顏色（Excel 實際渲染）全部一致
- **文件** — README 與使用說明頁更新輸出格式說明
- **測試** — `tests/test_shop_simplify.py` 新增 6 項並更新 Excel 相關測試（Summary、空白組排序、Brand／SKU 文字排序、Launch Date 整數、inf 留空、不四捨五入、範本樣式、凍結位置、雙工作表）；全數 796 項測試通過
- Change: `version.py` 1.88.0 → 1.89.0

## v1.88.0 (2026-10-22)

店舖精簡SKU模式改為同時刪除欄名含「Value」的欄位（金額欄），與「RAW 明細轉化 (不含 Value)」同一判定；其餘欄序、解析欄、兩個判定規則與三個留空回覆欄不變：

- **刪除 Value 欄** — 所有欄名含「Value」的欄位（如 `Shop Stock Value (LM)`／`(CM)`、`Excess Stock Value`）一律刪除；判定為大小寫敏感的「含 Value」字串比對（沿用 `_is_raw_convert_value_column`），故 `Valuation Class` 不會被刪除
- **輸出** — 以 `By SKUxShop_JDU_12Oct2026.xlsx` 實測：來源 45 欄 → 刪 3 個 Value 欄（42）＋SKU Desc／Shop Name（44）＋五個固定欄位＝**49 欄**；`HA20_21Oct2026.xlsx` 本身已無 Value 欄，維持 47 欄
- **文件** — README 與使用說明頁加入 Value 欄刪除規則；結果頁說明文字同步標示
- **測試** — `tests/test_shop_simplify.py` 新增 1 項（刪除三個 Value 欄、保留 Valuation Class、Excel 表頭無 Value）；全數 790 項測試通過
- Change: `version.py` 1.87.0 → 1.88.0

## v1.87.0 (2026-10-22)

店舖精簡SKU模式加入 `Item_Shop` 解析欄：由 `Item_Shop` 以 `Site Code` 拆出 **SKU Desc** 與 **Shop Name**，插入慣用位置；其餘欄序、兩個判定規則與三個留空回覆欄不變：

- **解析欄** — `SKU Desc` 排於 `Brand` 之後（缺 Brand 時依序退回 SKU／Item_Shop），`Shop Name` 排於 `Site Code` 之後（缺 Site Code 時依序退回 OM／Shop Nature／SKU Desc）；沿用共用 `_compute_raw_extra_columns`，與其他模式同一解析準則
- **缺欄處理** — 來源缺 `Item_Shop` 時兩欄留空並列 warning，其餘輸出不受影響
- **輸出** — 仍為單一工作表 `Export`；五個固定欄位（過去90日有無賣過／過去60日有無存貨／SCT建議／Shop 回覆新的NDRF／如果RF的Safety Qty）維持排最後，凍結窗格同步改設於回覆欄之前
- **文件** — README 與使用說明頁的模式章節加入解析欄說明
- **測試** — `tests/test_shop_simplify.py` 新增 2 項（Item_Shop 解析、缺 Item_Shop 警告）並更新欄序與凍結窗格測試；全數 789 項測試通過
- Change: `version.py` 1.86.0 → 1.87.0

## v1.86.0 (2026-10-22)

新增 **店舖精簡SKU模式**：把 By SKUxShop 明細轉化為店舖×SKU 精簡回覆表，自動判定兩個狀態並留空三個回覆欄；既有模式輸出零變動：

- **New: 店舖精簡SKU模式** — 新模組 `modes/shop_simplify.py`（`transform_shop_simplify`／`generate_excel_shop_simplify`），已登記於 `MODE_REGISTRY` 並由 `transformer.py` 墊片轉出
- **判定規則** — 過去90日有無賣過：`Sold Qty (P90D) > 0` →「有」，等於 0、負數或空白 →「無賣」；過去60日有無存貨：`Shop Stock Qty (LM) > 0` 或 `Shop Stock Qty (CM) > 0` →「有存貨」，兩者同時為 0（或空白／負數）→「無存貨」
- **回覆欄留空** — `SCT建議`、`Shop 回覆新的NDRF`、`如果RF的Safety Qty` 一律留空；來源檔已有這些欄位時以本次結果覆蓋，舊回覆不保留（列 warning）
- **輸出** — 單一工作表 `Export`：保留來源檔全部欄位與欄序，五個固定欄位排最後；SKU 統一為文字；凍結窗格設於回覆欄之前；清理規則沿用 `_clean_dataframe`（剔除合計列與 117 - Marketing），Shop Nature 篩選為選填
- **讀取來源工作表** — 多工作表檔案優先讀取 `Export`（By SKUxShop 資料表），避免誤讀第一個樞紐／摘要工作表（例如手動加樞紐的 `HA20_21Oct2026.xlsx` 可直接上傳）；沒有 Export 時沿用第一個工作表。全模式共用，各模式輸出零變動
- **UI** — 「選擇分析模式」新增該模式（置於 SKU 精簡 Review 之後）、分類提示與模式用途說明；結果頁顯示列數／無賣／無存貨／同時無賣且無存貨四張指標卡、全部明細與精簡候選兩個預覽分頁、置頂與底部下載；本模式不提供「略過 RAW 明細」選項
- **文件** — README 新增模式章節與必要欄位說明；使用說明頁新增模式條目與必要欄位
- **測試** — 新增 `tests/test_shop_simplify.py` 24 項（註冊與欄名契約、輸入不被修改、兩個判定規則含 0／負數／空白邊界、回覆欄留空與舊值覆蓋、欄序與清理、必要欄位與缺欄警告、統計、Excel 單一工作表／儲存格值／凍結窗格），另於 `tests/test_analyzer_helpers.py` 新增 3 項來源工作表選擇與讀取測試；全數 787 項測試通過
- Change: `version.py` 1.85.0 → 1.86.0

## v1.85.0 (2026-10-22)

**RAW 明細轉化** 拆分為「含 Value」與「不含 Value」兩個模式，計算與清理規則完全相同，只差在是否刪除金額欄；既有模式（包括 v1.84.0 的 RAW 明細轉化）輸出零變動：

- **New: RAW 明細轉化 (不含 Value)** — 與 RAW 明細轉化相同（不作任何統計或判定、不篩選列、保留全部欄位並另加 SKU Desc 與 Shop Name），額外刪除所有欄名含「Value」的欄位；判定為**大小寫敏感**的「含 Value」字串比對（與其他模式 RAW 隱藏金額欄的規則一致），故「Valuation Class」不會被刪除；來源檔沒有此類欄位時列 warning。以 `By SKUxShop_Stock Checking_03Sep2026.xlsx` 實測：含 Value 47 欄（3 個 Value 欄）／不含 Value 44 欄
- **實作** — `modes/raw_convert.py` 的 `transform_raw_convert` 新增 `include_value=True` 參數（預設 True，v1.84.0 行為不變），另新增 `_is_raw_convert_value_column()` 與 `_RAW_CONVERT_NO_VALUE_SUFFIX` 並列入 `__all__`；`MODE_REGISTRY` 新增第二個變體條目（同一模組與函數）
- **UI** — 「選擇分析模式」新增第二個模式（置於 RAW 明細轉化之後，分類提示同步標示「含／不含 Value」）；兩變體共用同一 session 狀態前綴 `rawc_`（切換模式不重算已產生的結果），結果頁標題、置頂與底部下載檔名／按鈕文字按模式名稱動態顯示，說明文字標明是否已刪除 Value 欄；兩者同樣不提供「略過 RAW 明細」選項
- **文件** — README 的 RAW 明細轉化章節改為兩個變體（新增第 4 點 Value 欄規則）；使用說明頁新增「RAW 明細轉化 (不含 Value)」條目，必要欄位說明同步標示兩變體差異
- **測試** — `tests/test_raw_convert.py` 新增 6 項（Value 欄判定含大小寫敏感與 Valuation Class、預設保留全部欄位、只刪 Value 欄、列與值不受影響、缺 Value 欄警告、Excel 無 Value 表頭），另註冊測試改為覆蓋兩個變體；全數 760 項測試通過
- Change: `version.py` 1.84.0 → 1.85.0

## v1.84.0 (2026-10-21)

新增 **RAW 明細轉化** 模式：純粹把來源檔轉化為 RAW 明細工作表，不作任何 OOS／Overstock／P90D 0 Sales 統計，亦不依銷量、庫存或統計條件篩選列；既有模式輸出零變動：

- **New: RAW 明細轉化** — 新模組 `modes/raw_convert.py`（`transform_raw_convert`／`generate_excel_raw_convert`），已登記於 `MODE_REGISTRY` 並由 `transformer.py` 墊片轉出。清理規則沿用 `_clean_dataframe`（剔除合計列與 117 - Marketing）；Shop Nature 篩選為選填（預設全選，即不篩選）
- **輸出** — 單一工作表 `RAW`：保留來源檔全部欄位（欄序沿用 RAW 可讀性重排）；由 Item_Shop 以 Site Code 解析 **SKU Desc** 與 **Shop Name**（原 I14 沒有獨立的品項描述與店舖名稱欄位）；SKU 統一為文字格式；Item_Shop 缺欄時兩欄留空並列 warning
- **UI** — 「選擇分析模式」末位新增該模式，並列入「✂️ 商品與對比」分類提示；結果頁顯示轉化列數與欄數、RAW 前 200 筆預覽、置頂與底部下載；本模式不提供「略過 RAW 明細」選項（產出即為 RAW）
- **文件** — README 新增模式說明；使用說明頁新增模式條目與必要欄位說明
- **測試** — `tests/test_raw_convert.py` 新增 14 項（註冊、不篩選列、保留欄位、Item_Shop 解析、合計列剔除、SKU 文字化、Shop Nature 篩選、必要欄位與缺欄警告、空結果、Excel 單一工作表與儲存格值）；全數 754 項測試通過
- Change: `version.py` 1.83.0 → 1.84.0

## v1.83.0 (2026-10-20)

調貨預設規則微調：Safety 基準天數按 Shop Nature 改為**本地舖 7 日／混合舖 9 日／遊客舖 10 日**（原為本地 10／混合 9／遊客 7，即本地舖與遊客舖對調），指引與系統預設值同步對齊；調貨段（14 日線、可轉出量、分配結果）零變動：

- **Change: Safety 基準天數預設值** — `modes/framework.py` 的 `_HYBRID_SAFETY_DAYS_DEFAULT` 改為 `{"Tourist": 10, "Mix": 9, "Non Tourist": 7}`；可調範圍維持 7–10 日，超出範圍箝制與 warning 行為不變。Safety 周轉所需量、Safety Review、建議 Safety 設定值與調整量、全列預防性 Safety 建議、店舖問題 SKU 的數值隨之更新（下調補底 3 件規則不變）
- **Fix: 逐 Nature fallback 天數** — `modes/safety_review.py` 兩處 `_ssr_days.get(...)` 的預設值同步改為 Tourist 10／Non Tourist 7，避免缺參數時退回舊天數而與介面預設不一致
- **UI／文件文字** — `views/analyzer_page.py` 三個輸入的 `value` 直接取自常數（自動跟隨），只更新說明文字（Tourist 預設 10 日、Non Tourist 預設 7 日）；`views/usage_page.py` 與 `README.md` 的基準天數說明同步改為 Tourist 10／Mix 9／Non Tourist 7；`modes/hybrid.py` docstring 同步
- **指引（md＋docx）** — `跨OM組別調貨指引.md` 第 2 節名詞定義、第 5 節七點速覽規則五至七、第 5.6 節對照表與第 6.4 節示例同步改為 7／9／10（示例所需量算式改為 9 ÷ 90 × 7，結果仍為 1 件），文件狀態、編訂日期與對應系統版本更新為 v1.83.0；以 `scripts/make_om_transfer_guide_docx.py` 重新產生 Word 檔（含七點速覽單頁版）
- **測試** — `tests/test_hybrid_mode.py`（預設值與標籤、normalizer、Nature 天數情境、全列 Safety、補底 3 件邊界）與 `tests/test_safety_turnday.py`（未傳 `safety_days` 的 backward-compat 期望值）按新基準重算：T01 Tourist 10 日 → 所需 40 件、N01 Non Tourist 7 日 → 所需 7 件（調整 −23）、N07 所需 1 件（補底後等於現值 3 件 → 設定正常）；全數 740 項測試通過
- Change: `version.py` 1.82.2 → 1.83.0

## v1.82.2 (2026-10-20)

移除所有部署平台相關字眼（該平台已停止服務），改為中性的容器／雲端平台描述；計算邏輯、資料契約與匯出報表零變動：

- **UI: 頁尾與側邊欄署名** — `views/analyzer_page.py` 側邊欄底部的平台署名只保留「Powered by Streamlit」，頁尾亦只保留「Streamlit」
- **註解與文件措辭** — `Dockerfile`、`requirements.txt`、`README.md` 及記憶體用量函式 docstring 內的平台名稱一律改為「容器」／「Docker」；README「部署」章節改為「部署至雲端平台」，說明 Docker 映像與 Streamlit Cloud 兩種方式，運行優化表與容量建議內容不變
- **移除平台配置檔** — 刪除平台專用的 YAML 部署配置檔（平台已結業，配置失效）；`Dockerfile` 已完整涵蓋建置與運行命令，Docker／Streamlit Cloud 部署不受影響
- **版本記錄** — `VERSION.md` 舊版本條目內的平台名稱同步改為中性描述，事件與數值不變
- Change: `version.py` 1.82.1 → 1.82.2

## v1.82.1 (2026-10-15)

美化系統介面（全域主題、互動元件、分析工具主頁與使用說明頁），計算邏輯、資料契約與匯出報表零變動：

- **UI: 全域淺色專業主題與字型系統** — `.streamlit/config.toml` 與 `app.py` 升級為淺灰藍背景（`#f8fafc`）配純白卡片（`#ffffff`），引入 `Inter`、`Noto Sans TC` 與等寬數字字型 `JetBrains Mono`（`tabular-nums`）；頁首橫幅加入版本與系統標籤（`.header-badge`）與左側強調色條；修正橫向單選按鈕（`div[data-testid="stRadio"] > div[role="radiogroup"]`）膠囊化樣式與頁籤（`.stTabs`）分段膠囊列設計
- **Fix: 消除儀表板上方空白卡片與螢光色低對比問題** — `views/analyzer_page.py` 原有 16 處跨 `st.markdown` 拆開的 `<div class="custom-card">...</div>` 改為獨立 `.section-banner` 標題橫幅；舊版螢光指標卡色碼（`#00ff88`、`#ff44ff`、`#00d4ff` 等）全面替換為高對比專業色系；新增 4 欄模式分類導覽網格（`.mode-category-grid`）、當前模式用途橫幅（`.mode-desc-banner`）及未上傳檔案引導卡片
- **UI: 使用說明頁視覺升級** — `views/usage_page.py` 系統操作流程改為五欄步驟卡片網格（`.usage-steps-grid`），必要與建議欄位加上等寬代碼標籤（`.col-badge`）
- Change: `version.py` 1.82.0 → 1.82.1

## v1.82.0 (2026-10-15)

轉貨模式（P90D 0 Sales／ND SKU with Stock）的「轉貨單」把 `MCH2` 欄改為 `Supply Source`（供貨來源），欄序、其餘欄位與所有數值零變動：

- **Change: 轉貨單 `MCH2` → `Supply Source`** — 轉貨單（`_TRANSFER_PLAN_COLUMNS`）第 10 欄由 `MCH2` 改為 `Supply Source`（位置不變，緊接 `Adj. MCH1` 之後），取該 SKU 轉出列的來源檔 `Supply Source` 值（同 SKU 多列時取首個非空值）；來源檔缺 `Supply Source` 欄時該欄留空，不中斷計算。`MCH2` 不再出現在任何轉貨模式輸出（SKU 轉貨彙總與 MCH1 分類彙總本來就沒有此欄，格式不變）
- **說明頁** — 轉貨單導讀列同步標明欄位內容（含 Adj. MCH1 與 Supply Source）
- **測試** — `tests/test_p90d_transfer.py`：`test_mch_columns_in_plan_and_sku` 擴充為斷言 Supply Source 值、欄序與 MCH2 不再出現，新增 `test_plan_supply_source_blank_when_missing_column`（缺欄留空不拋錯）、著色測試的未著色欄清單改列 Supply Source；`tests/test_transfer_nd.py`：轉出情境加斷言 Supply Source 值與 MCH2 移除；全數 740 項測試通過
- Change: `version.py` 1.81.0 → 1.82.0

## v1.81.0 (2026-10-15)

轉貨模式（P90D 0 Sales／ND SKU with Stock）的 Excel「轉貨單」工作表加入欄位分組著色，配合首列篩選大幅提升可讀性；欄位名稱、欄序與所有數值零變動：

- **New: 轉貨單欄位分組著色** — 轉出店欄位（轉出 Site Code／轉出 Shop Name）與轉貨數量 (件)＝黃色表頭 FFD966／黃色資料底色 FFF2CC（轉貨數量資料加粗）；接收店欄位（接收 Site Code／接收 Shop Name／接收店 Shop Nature／接收店 OM／接收店 Sold Qty (P90D)／接收店銷售佔比 (同 SKU)／接收店同 SKU 分配總量 (件)／接收店 Shop Stock Qty (CM) 調前）＝淺藍表頭 9DC3E6／淺藍資料底色 DDEBF7；著色欄的識別欄字色改黑字，其餘欄位（Brand／SKU／SKU Desc／Buyer／Adj. MCH1／MCH2）維持預設深藍表頭 4472C4 白字與無底色
- **版面** — 轉貨單表頭列高固定 30（配合換行與篩選箭頭）、維持首列凍結與自動篩選；欄寬沿用原自動欄寬；其他四個工作表（轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總）格式完全不變
- **實作** — `_write_transfer_table()` 新增 `column_styles`（欄名 → 表頭／資料底色）與 `bold_data_columns` 關鍵字參數；著色映射集中於 `_TRANSFER_PLAN_STYLES` / `_TRANSFER_PLAN_BOLD_DATA_COLUMNS`，兩個轉貨模式共用同一引擎（說明頁亦同步加入「轉貨單欄位分組著色」導讀提示）
- **測試** — `tests/test_p90d_transfer.py` 新增 2 項（著色映射逐欄斷言：轉出／轉貨數量／接收店／未著色欄的表頭與資料底色、字色與加粗；空轉貨單仍保留著色表頭）、`tests/test_transfer_nd.py` 新增 1 項（ND 模式共用同一著色格式）；全數 739 項測試通過
- Change: `version.py` 1.80.0 → 1.81.0

## v1.80.0 (2026-10-15)

新增 **ND SKU with Stock Review(轉貨模式)**：由指定轉出店舖（RP Type＝ND 且有庫存）轉貨至有銷售記錄的 RF 店舖。判定與輸出結構沿用 P90D 0 Sales Review(轉貨模式)，只把轉出條件由「0 Sales」換成「RP Type＝ND」、接收店收窄為 RP Type＝RF；既有模式輸出零變動：

- **New: ND SKU with Stock Review(轉貨模式)** — 新模組 `modes/transfer_nd.py`（對外介面）＋ `modes/transfer_p90d.py` 內新增 `nd_mode=True` 共用引擎（分配、配對、彙總、Excel 產生全部共用），已登記於 `MODE_REGISTRY` 並由 `transformer.py` 墊片轉出。轉出為已選店舖中 RP Type＝ND 且 Shop Stock Qty (CM) > 0 的列，數量為全數（不看銷售記錄，即使該列仍有銷售亦照轉）；接收為同 SKU、非轉出店舖、RP Type＝RF 且 Sold Qty (P90D) > 0 的店舖（不論有無庫存）。同 SKU 轉出總量按接收店 Sold Qty (P90D) 比例以最大餘數法分配整數件，全數分完；只有一間接收店時全數給該店；無接收店的 SKU 不轉出，列為未分配。
- **New: RP Type 檢核** — 去除前後空格、大小寫不敏感比對 ND／RF；`RP Type` 為必要欄位（缺失即停止計算，UI 另先顯示明確錯誤訊息）；空白或其他非 RF／ND 的值一律不納入轉出與接收，排除列數列 warning。`build_nd_transfer_candidates()` 的候選店舖一覽欄名為「ND SKU 數」（P90D 模式維持「0 Sales SKU 數」）。
- **輸出** — 六個工作表：說明（ND 模式措辭：ND 定義＝RP Type＝ND、轉出數量全數不看銷售、接收店＝RF 且有銷售記錄）、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（無 RAW）；轉貨單／彙總欄位與 MCH1 篩選行為與 P90D 模式完全一致。
- **UI** — 「選擇分析模式」新增該模式（置於 P90D 0 Sales Review(轉貨模式) 之後，同屬「🔄 調貨與補貨」群組）；步驟一沿用候選轉出店舖勾選（ND 模式以 RP Type＝ND 且有庫存判定，MCH 分佈表同步改用「ND SKU 數」）、步驟二沿用 MCH 篩選；結果儀表板（摘要卡片、五個分頁、置頂與底部下載）由 P90D 模式抽出共用渲染器 `_render_transfer_results()`，兩模式僅文案不同，未選取轉出店舖不能執行。
- **文件** — README 新增模式說明；使用說明頁新增模式條目與必要欄位（RP Type 缺失即停止）。
- **測試** — 新增 `tests/test_transfer_nd.py`（25 項）：候選判定（RP＝ND 且有庫存、非 RF／ND 排除）、ND 有銷售仍轉出、RF 有庫存不轉出、接收店限 RF 且有銷售、多接收店比例分配、無接收店未分配、選定店舖自我排除、OM 忽略、Shop Nature 篩選、RP Type 缺欄即以 ValueError 停止、大小寫與前後空格正規化、非標準值排除與 warning、P90D 模式不要求 RP Type、重複列合併、未納入轉出與空結果、MCH1 篩選與候選清單收窄、彙總與轉貨計畫加總一致、Excel 結構與 ND 說明措辭、P90D 說明措辭零變動、墊片與登記；全數 736 項測試通過。
- **維護** — `scripts/modtools/moved.json` 補登記轉貨模式兩模組的對外名稱（先前 P90D 轉貨模式建立時遺漏，`check_modes.py` 的 A／E 檢查因此對轉貨模組零錯誤零警告；其餘既有錯誤維持不變）。
- Change: `version.py` 1.79.0 → 1.80.0

## v1.79.0 (2026-10-14)

新增 **P90D 0 Sales Review(轉貨模式)**：由指定轉出店舖（0 Sales 且有庫存）轉貨至有銷售記錄的店舖。讀取檔案後先列出候選轉出店舖供勾選，不分 OM 群組，轉貨數量不設上限；接收多間時按銷售比例分配，力求全數接收。既有模式輸出零變動：

- **New: P90D 0 Sales Review(轉貨模式)** — 新模組 `modes/transfer_p90d.py`，已登記於 `MODE_REGISTRY` 並由 `transformer.py` 墊片轉出。轉出為已選店舖中 Sold Qty (P90D) ≤ 0 且 Shop Stock Qty (CM) > 0 的列，數量為全數；接收為同 SKU、非轉出店舖、Sold Qty (P90D) > 0 的店舖（不論有無庫存）。同 SKU 轉出總量按接收店 Sold Qty (P90D) 比例以最大餘數法分配整數件，全數分完；只有一間接收店時全數給該店；無接收店的 SKU 不轉出，列為未分配。
- **New: MCH 分類與執行前 MCH 篩選** — 報表加入 MCH 分類：轉貨單附 `Adj. MCH1` 與 `MCH2` 欄、SKU 轉貨彙總附 `Adj. MCH1` 欄，另加「MCH1 分類彙總」工作表（按 Adj. MCH1 統計轉出／接收 SKU 數與件數、未分配件數，含總計列；空白分類以「(空白)」列示）。執行前可選擇包含的 Adj. MCH1 分類（預設全部包含，移除即排除），被排除的分類不會轉出、亦不會作為接收店；篩選只收窄母體，不改變已選分類內的分配結果，排除列數列 warning；來源缺 `Adj. MCH1` 時自動略過。
- **輸出** — 六個工作表：說明、轉貨單（轉出店 → 接收店配對行，含接收店銷售佔比與分配總量）、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（無 RAW）。
- **UI** — 「選擇分析模式」新增該模式；讀取後於步驟一列出候選轉出店舖（Site Code｜Shop Name，附 0 Sales SKU 數與可轉出庫存），步驟二為 MCH 篩選（附按 Adj. MCH1 的 0 Sales 有庫存分佈供參考），未選取轉出店舖不能執行；結果頁含摘要卡片與五個分頁。Shop Nature 篩選沿用側邊欄設定，對轉出與接收兩側同時生效。
- **文件** — README 新增模式說明；使用說明頁新增模式條目與必要欄位。
- **測試** — 新增 `tests/test_p90d_transfer.py`（28 項）：候選判定、單一與多間接收店分配、多轉出店配對、無接收店未分配、選定店舖自我排除、OM 忽略、Shop Nature 篩選、重複列合併、MCH 欄位與分類彙總、MCH 空白分類、MCH1 篩選、MCH 篩選空白 token、篩選全排除、預設全部包含零變動、候選清單隨 MCH 篩選收窄、MCH 選項清單、分配加總恆等（隨機 300 組）、彙總與轉貨計畫加總一致、Excel 結構與百分比格式、墊片與登記。
- Change: `version.py` 1.78.1 → 1.79.0

## v1.78.1 (2026-10-12)

- 

## v1.78.0 (2026-10-09)

Safety Stock Review「只可增加」模式下 RP Type＝ND 的列不再被建議增加 Safety Stock Qty（ND＝不執行自動補貨，Safety Qty 不能 > 0 件）；RF 列與「可加可減」模式輸出零變動：

- **Fix: ND 列在「只可增加」模式下不作上調** — 一般 ND 列的現有 Safety 為 0，照 X/Y（或周轉天數）基準正常計算會得出「建議由 0 件增加至 3 件或以上」的相反建議，並令該店舖×SKU 以「Safety 設定不足」進入「店舖問題 SKU」（實測 `By SKUxShop_Stock Checking_03Sep2026.xlsx`：205 個 ND 列全部出現增加建議，問題列 3,511 列中 205 列屬 ND 列）。現於 `_add_combined_recommendation_columns()` 對 ND 列一律維持現有設定（`Recommend Safety Stock` = 現時 Safety、`Safety Qty Change` = 0、分類＝不變），既不出現增加建議，亦不在本模式歸零（退場決策仍留待「可加可減」模式：ND 列 → 0，ND 欄標記「0」）；與 Safety Stock x NetStock Review「ND 列不作上調（不可補貨）」及 OOS Review（`increase[is_nd] = 0`）同一準則
- **驗證** — 同一實檔修正後兩種計算基準（月銷倍率／周轉天數）的 ND 列增加建議皆為 0 列、建議值沒有一列 > 0，問題列 3,511 → 3,306 列（差異恰為 205 列 ND）；「可加可減」模式 ND 列仍為建議 0／Change 0（與修正前逐列一致）
- **Update: 說明文字** — 說明工作表①參數（計算模式）與②核心邏輯（計算模式條）、④實用提示（新增一條）、RAW 導讀，以及 UI「Safety Qty 計算模式」help、使用說明頁第 8 點與 README 同步標明「ND 列不作上調（ND＝不執行自動補貨，Safety 不能 > 0 件）」；`_build_combined_shop_issues()` docstring 補上同一準則
- **測試** — `tests/test_safety_turnday.py` 原 `test_turnday_nd_no_override_increase_only`（斷言 ND 列照常上調至周轉所需量）改為 `test_turnday_nd_no_increase_increase_only`，並新增 ND 列現有 Safety 0 不上調（含空店舖問題表）；`tests/test_transformer.py` 新增 Fix #16 ×6（月銷倍率基準的 0 件與非 0 件情境、店舖問題 SKU 不含 ND 列、RF 列不受影響、大小寫／空白正規化為 ND、可加可減仍歸零、SUMMARY 分類計入「不變」）；共 681 項測試與 15 項煙霧情境通過
- Change: `version.py` → 1.78.0

## v1.77.0 (2026-10-01)

Safety Stock x NetStock Review 調貨建議的資料完整性與輸出正確性加固；既有調貨計算（14 日目標、來源優先次序、固定欄名與 Excel 表頭）零變動：

- **New: 調貨識別碼嚴格檢核（停止計算）** — 「Site Code × SKU」重複列會令同一店舖的庫存與銷量被多次計入，可轉出貨量按重複列翻倍（實測：庫存 25 件、14 日需求 14 件的來源店正確可調出 11 件，重複列後建議調出 22 件）；小數／非有限值 SKU 會被共用 `_safe_sku()` 截斷合併（`300.1`、`300.9` 同時變 `300` 而互相調貨）；空白店號會產生「`:11`」等無來源店的調貨建議。現於計算前拒絕上述輸入並列明具體店號與 SKU，不再自行合併或加總；編號前後空格統一清理（與「Buyer 」帶空白的既有 canonicalization 一致）
- **Fix: 同OM比對改用來源原值** — 空白 OM 的顯示名「空白」原被用作同OM比對鍵，與真正名為「空白」的 OM 碰撞而繞過同OM限制；現按來源欄原值（去空格、大小寫不敏感）比對，顯示值不變，空白 OM 與同名 OM 不再互認
- **Fix: 簡易調貨明細的來源 RP Type** — 原只按 Site Code 查找首個非空值，同一店舖不同 SKU 的 RF／ND 設定會互相套用（實測：M21 於 SKU820 為 ND 並實際轉出，明細表與 Excel 卻顯示 RF）；現按 Site Code × SKU 查找，店名與 OM 仍按店舖查找（契約不變），RAW 完全不受影響
- **Fix: 置頂下載按鈕缺少過期保護** — 參數變更後底部下載會停用，置頂按鈕沒有相同保護，可下載與畫面設定不符的舊報表；`_top_download_button()` 新增 `disabled` 關鍵字參數，兩入口同用 `hybrid_is_stale`
- **Update: 導讀與說明頁** — 「以 RP Type 分類」維度的說明改為正確描述（需求可為任何 Nature 的 RF 列、允許同 Nature 調貨、不套用池級歸零、Tourist 僅雙向開啟時可作來源），不再與實際結果矛盾；退D001 建議明示只扣除**不限OM**轉出量，不可直接與同OM調貨合併執行（同OM來源店不同時，調貨與退倉合計可能超過庫存），UI 與 Excel 說明頁均加警告
- **測試** — 新增重複列／空白與非法編號拒絕、編號清理不變更來源檔、同OM「空白」碰撞、跨 SKU 來源 RP（正反列序 × 不限OM／同OM × UI builder／Excel）、RP 維度導讀一致性，以及七種分類維度 × 單向／雙向 × 銷量再平衡 × ND 優先的隨機資料庫存守恆測試（總調入＝總轉出、來源庫存不少於 14 日保留量、ND 不作接收、來源字串可逐段對帳）
- Change: `version.py` → 1.77.0

## v1.76.0 (2026-10-01)

Safety Stock x NetStock Review「有貨可調」判定改用實際可轉出量（新增開關 `real_supply_gate`，**預設關閉＝輸出零變動**）：

- **New: `real_supply_gate`（UI 勾選，預設關閉）** — 消除「標示需要調貨、實際調入量 0、調入缺口＝全部需求」而無任何可調出貨的**假陽性事件列**
  - **問題一：池內零超額仍過門檻** — 現行「有貨可調」以 Nature 池加總 TurnDay 判定，但池內可能沒有任何一列有 14 日超額（例：Non Tourist 池每店剛好 14 日 → 池 TurnDay 14 達門檻，逐列超額全為 0；同時段 Tourist 店 0 庫存、需求 14 件）
  - **問題二：空 Nature 池令門檻空過** — `_sku_nature_turnday` 以 0 月銷回傳 `inf`，某 Nature 完全沒有列時其加總 TurnDay ≥ 門檻恆成立（「有貨可調」在完全無供給下通過）；該值於 RAW 寫為 `NaN`（顯示空白），稽核軌跡看不出觸發原因
  - **計算** — 開啟後「有貨可調」一律改以 SKU 級 `sum(可轉出貨量) > 0` 判定，與「以 RP Type 分類」維度及銷量再平衡通道的既有寫法一致（七種維度同一口徑）。此條件**隱含**池級門檻（可轉出量已按池門檻逐列歸零），故池門檻仍然生效但不再單獨作為「有貨可調」的依據
  - **不需扣除需求列自身 Nature 的供給額度** — 可轉出量已按池門檻逐列歸零，而需求門檻本身要求該列所屬 Nature 的池 TurnDay < 門檻（該池必被歸零、超額恆為 0），故任一需求列的 SKU 供給額度天然只來自其他 Nature，與分配層「需求 Nature 自身除外」契約一致（雙向模式亦同）
  - **影響面** — 觸發面**只收縮不擴大**（測試逐列斷言）；總調入量與需求／分配演算法不變；連帶被移除 SKU 的「可轉出未使用」來源列亦不進 Review，Safety Review 與建議調整量只隨事件列母體收縮而變動。`rp` 維度本已採此口徑，故兩種開關狀態完全一致
- **New: `調貨補足狀態` 欄（僅開啟時輸出）** — 三態區分「一件都調不到」與「部分補足」，兩者在現行「調入缺口」（只分有／無缺口）下無法區分：
  - `已補足`＝調入缺口 0；`部分補足`＝0 < 實際調入量 < 需求量；`無貨可調`＝實際調入量 0；非需求列留空
  - 以**不限OM 分配實績**為準（同OM 變體無同 OM 來源時仍為「已補足」）；月銷 0 的列不會成為需求方
  - 開啟後「無貨可調」只剩**真實的供給競爭／守衛阻擋**：同 SKU 多個需求列爭用同一批貨、同OM 變體無同 OM 來源、自我調貨守衛
  - 主表「調貨 Review Safety Stock」29→30 欄（插入於「調入需求量 (補到14日)」之後）；**該欄刻意不在 `_HYBRID_DIAG_COLUMNS` 契約內**（由 `_build_hybrid_diagnosis` 動態插入），故 29 欄基準契約與既有測試完全不動
- **Change: `店舖問題 SKU` 缺口說明分流** — `_build_hybrid_shop_issues` 新增 `_gap_clause()`：補足狀態為「無貨可調」時改述「本次無任何店舖可調出貨品……無法以店舖間調貨解決，建議改由 D001 或供應商補貨，或依上方建議值調整 Safety Stock 以減少日後缺貨」，否則維持現行 `_d001_gap_advice` 文案；開關關閉時逐字一致
- **Change: 指標卡** — 開啟時末尾加補足狀態概況一排（已補足列數／部分補足列數／無貨可調列數／無貨可調 SKU 數，4 卡）；關閉時版面零變動
- **Change: `transform_hybrid()` 新增 `real_supply_gate` 關鍵字參數**（預設 False，置於 `pool_nd_exclude` 之後，全部呼叫端為關鍵字傳故位置相容）；`transferable_np` 提前至 need_mask 之前計算（原本於 Review 段重算），供「有貨可調」與 `donor_mask` 共用
- **New: stats** `real_supply_gate`／`fulfill_full_rows`／`fulfill_partial_rows`／`no_supply_need_rows`／`no_supply_need_skus`；補足狀態可由 RAW 反推（`_hybrid_stats_from_raw()` 回退路徑補算四個計數），開關狀態不可反推故該路徑不列 `real_supply_gate`（與 `nd_priority` 準則一致）
- **Update:** 說明工作表 ① 參數區新增一列、② 核心邏輯於開啟時加一條說明；UI 參數區新增 checkbox（附完整 help）；`build_hybrid_params()` 與 `hybrid_params_changed()` 補齊新鍵；`modes/framework.py` 新增 `_HYBRID_FULFILL_COLUMN`／`_HYBRID_FULFILL_FULL`／`_HYBRID_FULFILL_PARTIAL`／`_HYBRID_FULFILL_NONE` 契約常數與 RAW 顯示欄序；README／使用說明頁同步
- **測試** — 新增 `tests/test_hybrid_real_supply_gate.py` ×22（關閉契約與預設值、零超額與空池兩類假陽性消除、真實供給不受影響、觸發面只收縮與總調入量守恆、rp 維度一致、雙向兩情境、三態逐列一致與非需求列留空、同OM 變體口徑、stats／指標卡／回退路徑、店舖問題分流、說明表）；`tests/_smoke_pipeline.py` 加「Hybrid Real Supply」情境；共 580 項測試與煙霧測試通過
- Change: `version.py` → 1.76.0

## v1.75.0 (2026-10-01)

Safety Stock x NetStock Review 調貨邏輯優化（兩項新開關，**均預設關閉＝輸出零變動**）：

- **New: `urgent_first`（缺貨深度優先，UI 勾選，預設關閉）** — 解決「供給不足時，0 庫存的斷貨店舖反被需求量較大的快滿店舖蓋過而分文未得」。同一 SKU 內需求列的分配次序由現行「需求量由大→小」改為 **「該列周轉日數由淺至深 → 需求量由大→小 → 來源檔列序」**，周轉日數＝該列調貨前 Shop Stock Qty (CM) ÷ 生效月銷 × 30.5（與店舖問題 SKU、銷量存貨分類同一準則）；月銷 0 的列不會成為需求方（需求 > 0 前提），非有限值視為最不急排最後
  - 實測（NT 池健康、超額 6 件；總需求 8 > 供給 6）：關閉時 T_A（周轉 5.6 日、需求 6）全額滿足、T_B（周轉 0 日、需求 2）分文未得；開啟後 T_B 全額滿足、T_A 部分補足（4／缺口 2）
  - **只改變同 SKU 內需求列的分配次序**：總調入量與各來源店轉出量守恆；可轉出量、觸發判定、轉出資格與 Safety Review／建議調整量逐列不變；被改變者為 `實際調入量` / `調入缺口` / `調貨來源 (Site Code)` / `調貨後庫存` / `調貨後 TurnDay` 及其同OM 對應欄；不限OM 與同OM 兩次分配使用同一排序鍵
  - 同周轉日數時以需求量為次要鍵，故同深度行為與現行逐欄一致
- **New: `pool_nd_exclude`（池健康度排除 ND 死庫存，UI 勾選，預設關閉）** — 解決「不可補貨（ND）店舖的死庫存灌高池 TurnDay，掩蓋該池真實缺貨的 RF 店舖」。ND 店舖永不補貨、庫存不會再進來，計入 SKU 級加總 TurnDay 會令池看來健康
  - 實測（Tourist-ND 店持 300 件、90 日零銷售；同 SKU 另有 0 庫存 RF 店舖與 26 件可用 Non Tourist 供應）：關閉時 Tourist 池 TurnDay 300 → 真實缺貨的 RF 店舖完全未被觸發；開啟後被正確標示並實際調入 14 件
  - **需求側門檻**（判定該 Nature 是否缺貨——單向的 Tourist 加總 TurnDay、雙向的各 Nature 加總 TurnDay、rp 維度的所屬 Nature 加總 TurnDay）改以**只計 RP Type＝RF 列**的加總 TurnDay 為準，並另存 `Tourist 加總 TurnDay (RF)` / `Mix 加總 TurnDay (RF)` / `Non Tourist 加總 TurnDay (RF)` 三欄供稽核
  - **契約不動**：原有全列 `X 加總 TurnDay` 三欄值完全不變（Summary 由庫存／月銷另行彙總、店舖問題 SKU 說明亦維持全列口徑）
  - **供給側（可轉出池級門檻）刻意維持計全部列（含 ND）**：ND 死庫存正是最該清走的貨，「池看來健康」在此是正確訊號；若一併排除反而會把池判為不足而鎖死，與「ND 優先轉出」的既有用意相反。故觸發面只會**擴大不會收縮**（已加測試斷言原本標示的列不會變成不標示）
  - 缺「RP Type」欄時排除前後恆等，開關自動失效並列 warning
- **Change: `_hybrid_allocate_transfers()` 新增 `urgency_arr` 關鍵字參數**（預設 None）— 非 None 時需求列改依缺貨深度排序（`np.lexsort`，末段以列序 tie-break 維持原 stable 契約）；None 時與現行 `np.argsort(-demand, kind="stable")` 完全等價
- **Change: `transform_hybrid()` 新增 `urgent_first` / `pool_nd_exclude` 關鍵字參數**（置於 `return_to_d001` 之後，全部呼叫端為關鍵字傳故位置相容）；`_sku_nature_turnday()` 內部 helper 新增選擇性的列遮罩參數以支援 RF 準則
- **New: stats** `urgent_first` / `pool_nd_exclude` 記錄兩項開關狀態（皆無法由 RAW 反推，`_hybrid_stats_from_raw()` 回退路徑不列，與 `nd_priority` 準則一致）
- **Update:** 說明工作表 ① 參數區新增兩列、② 核心邏輯於開啟時各加一條說明（含供給側維持全列的理由）；UI 參數區新增「🚚 調貨分配順序與池健康度口徑」區塊（兩個 checkbox，各附完整 help）；`build_hybrid_params()` 與 `hybrid_params_changed()` 補齊新鍵（舊快照以預設值向後相容）；README／使用說明頁／RAW 顯示欄序分組同步
- **測試** — 新增 `tests/test_hybrid_alloc_optim.py` ×26（關閉契約與預設值、開關守恆、同深度等價、同OM 同步、分配器層級 4 項含 inf 防呆與 tie-break、觸發擴大不收縮、雙向／rp 維度、缺 RP 欄自動失效、契約欄位不變、供給側仍可清走、RAW 欄序、說明表、stats 回退）；`tests/_smoke_pipeline.py` 加「Hybrid Alloc Optim」情境；共 558 項測試與煙霧測試通過
- Change: `version.py` → 1.75.0

## v1.74.0 (2026-09-30)

全模式執行速度優化，輸出零變動（報表轉換與 Excel 逐格內容、數字格式、對齊完全等價）：

- **共用基礎** — 店舖名稱與品項描述改不重複鍵快取（同一店舖×品項只執行一次正則）；SKU 正規化加記憶化；新增共用 `itertuples` 表格列走訪，取代 `iterrows` 逐列重建 Series
- **Excel 階段** — 各模式摘要及明細改 `itertuples`＋共用對齊／字型，取代逐格新建 Alignment／Font；Carry 公式欄索引預算；Forecast 訂量欄字型預建；Hybrid 文字欄集合查詢；Stock Checking 公式欄字母預算
- **轉換階段（個別模式）** — Forecast 識別欄改空遮＋內建 `first`、買家計數向量化、SKU 聚合 9 次掃描合併單次 `agg`；Stock Checking／Hybrid 買家統計改空遮＋`first`、調貨分配預建 SKU 索引；Hybrid 診斷交叉表單次 `groupby`；NDRF 樞紐單次 `groupby`、店名去重建表；P90D By Shop 及 By SKU 預彙總；Safety Monthly By Shop 及 RP 摘要單次彙總；Stock Impact 數值轉換欄快取
- **等價驗證** — 全量 529 項通過，3 項略過
- Change: `version.py` → 1.74.0

## v1.73.0 (2026-09-30)

Safety Stock 月度變化分析新增三個生意視角（RP 轉變群組生意對比／店舖精簡成效／轉變前後追蹤 T0）；其餘模式零變動：

- **RP轉變生意對比** — 新增 `_build_safm_rp_cohort()`：按 RP Type 轉變 × 本月分組加總上月與本月生意（事件數／SKU數／Sold／Net Sales／存貨／Safety，變化率以群組上月合計為分母）；重點比較 RF→ND 群組與 RF→RF 群組同期變化率，避免與持續群組混合
- **店舖精簡成效** — 新增 `_build_safm_shop_effect()`：每店每月 RF／ND／總 SKU 數及其環比變化、淨精簡數（RF→ND 減 ND→RF）、被精簡掉的上月生意基數與留存 RF 組（RF→RF 事件）對比；首月無上月可比，轉變計數恆為 0；總 SKU 下降而留存組上升即其餘 SKU 承接生意
- **轉變前後追蹤(T0)** — 新增 `_build_safm_t0_track()`：只收 RF→ND 與 ND→RF 事件，以轉變本月為 T0 列示 T-1／T0／T+1 生意、存貨與 Safety；T+1 取資料內下一個月份，缺資料者標示未有次月資料；RF→ND 預期去化（已清空／去化中／持平滯留），ND→RF 預期回升
- **輸出** — Excel 由 9 表增至 12 表（說明／SKU月度變化／By Adj. MCH1／By Adj. SST／By MCH1×SST／By Shop／RP Type 變化／RP轉變生意對比／店舖精簡成效／轉變前後追蹤(T0)／月度摘要／RAW）；既有工作表名稱、欄位、數值與排序零變動
- **介面與文件** — Streamlit 新增三個分頁（含轉變、店舖與去化狀態篩選）；說明頁導讀、使用說明頁、README 同步
- **測試** — 工作表斷言更新為 12 表；新增群組隔離、留存與被精簡對照、T+1 去化三項測試；全量 532 項通過
- Change: `version.py` → 1.73.0

## v1.72.0 (2026-09-30)

Safety Stock 月度變化分析的 RF→ND SKU數／ND→RF SKU數 統計改為分月份；其餘模式零變動：

- **樞紐（三表）** — 原表尾兩欄（整段期間合計）改為兩個分月份區塊（RF→ND SKU數／ND→RF SKU數，各含項目＋各月＋全部合計，結構同指標區塊）：各月為該月發生轉變的不重複 SKU 數（按轉變的「本月」歸月），全部合計為整個期間不重複 SKU 數（非各月相加——同一 SKU 可在不同月份多次轉變）；僅列於每月合計段，月環比%／月環比兩段留白
- **By Shop** — 表尾兩欄由「整個期間（各月重複）」改為當月統計（該店當月發生轉變的不重複 SKU 數）
- **寫表** — Excel 寫表改以六個區塊輸出（RP 區塊於環比段寫空白保留邊框）；欄寬函式改按區塊數計算（未額外調整寬度）
- **介面與文件** — Streamlit 分頁說明、說明頁導讀、使用說明頁、README 同步
- **測試** — 分月份統計測試改寫（各月計數、全部合計不重複口徑、By Shop 當月值）；樞紐 14 項目與 Excel 版面斷言同步；全量 532 項通過；HA19 樣本程式化核對（01 - Local：RF→ND 分月份 0／290／37／30／63＝全部合計 417；總計 1,195）
- Change: `version.py` → 1.72.0

## v1.71.0 (2026-09-30)

Safety Stock 月度變化分析三個樞紐（By Adj. MCH1／By Adj. SST／By MCH1×SST）與 By Shop 加入 RF→ND SKU數／ND→RF SKU數 統計；其餘模式零變動：

- **統計欄** — 新增 `_safm_rp_sku_counts()`：按維度（Adj. MCH1／Adj. SST／MCH1×SST）或店舖（Site Code）統計整個期間發生 RF→ND／ND→RF 轉變的不重複 SKU 數（取自 SKU月度變化事件；樞紐總計列為全檔不重複 SKU 數，各維度相加可大於總計——同一 SKU 可在多個維度轉變）
- **樞紐** — 四項指標區塊之後附加「RF→ND SKU數」「ND→RF SKU數」兩欄，同一維度各段列顯示同一值，總計列為全檔數；Excel 寫表改以「全部合計」欄位定位，支援區塊後附加欄
- **By Shop** — 表尾新增同兩欄，同店各月份列重複顯示同一值
- **欄寬** — `_safm_cjk_len()` 將模糊寬度字元（如「→」「×」）計為 2 個字元寬，表頭預留按鈕寬度加大至 4.5，修復新欄表頭「數」字被自動篩選按鈕遮尾
- **介面與文件** — Streamlit 三個樞紐與 By Shop 分頁說明文字、說明頁導讀、使用說明頁、README 同步
- **測試** — 新增 `test_rp_sku_counts_in_pivots_and_shop`（各維度／店舖計數、總計列全檔不重複、By Shop 重複顯示）；樞紐欄序與 Excel 版面測試同步；全量 532 項通過；HA19 樣本視覺複核通過（01 - Local：RF→ND 417 SKU／ND→RF 75 SKU；全檔 1,195／165）
- Change: `version.py` → 1.71.0

## v1.70.1 (2026-09-30)

Safety Stock 月度變化分析執行速度優化，輸出零變動（報表轉換與 Excel 逐格內容、數字格式、對齊完全等價）：

- **轉換階段（HA19 五個月樣本 19.4 秒 → 0.8 秒）** — 三處熱點改寫：
  - 月度彙總文字欄「首個非空值」改以空字串遮成 NaN＋pandas 內建 `first` 聚合（Cython 快速路徑），取代自訂 Python 函數 `_first_nonempty`（自訂函數令 pandas 放棄快速路徑、逐組逐欄呼叫，為最大瓶頸）
  - SKU月度變化環比事件改以原生 list 相鄰列配對，取代 groupby＋逐列 `.iloc`（每次 `.iloc` 皆重建 Series）
  - 維度樞紐（By Adj. MCH1／By Adj. SST／By MCH1×SST）改單次 groupby 聚合，取代逐維度×逐月全表布林掃描；首尾月份 RP 對比改鍵值直查，取代逐組 `Series.loc`
- **Excel 階段（22.1 秒 → 16.3 秒）** — 表格區塊（SKU月度變化／By Shop／RP Type 變化）寫出按欄位 dtype 預先判定數字格式與對齊、全區塊共用 Alignment／Border、NaN 一次性行轉 None（原為逐格 isinstance／pd.isna 分支且每格新建 Alignment）；RAW 預先四捨五入只處理 float 欄。餘下耗時主要為 `wb.save`（與有框線儲存格總數成正比，屬版面外觀契約）
- **部署** — requirements.txt 新增 lxml：openpyxl 偵測到 lxml 時改用 lxml 寫出器，大報表存檔明顯較快；缺失時自動退回純 Python 寫出器（本機已裝、雲端此前未裝）
- **等價驗證** — 改碼前後以 HA19 樣本比對：9 個工作表共 163 萬儲存格（值／數字格式／對齊）、欄寬、凍結與篩選範圍、全部 DataFrame／stats／警告，零差異；多店規模（10 店 20 萬列）轉換僅 5.5 秒（原實作同規模逾 3 分鐘）
- **測試** — 全量 531 項通過
- Change: `version.py` → 1.70.1

## v1.70.0 (2026-09-30)

Safety Stock 月度變化分析「RP Type 變化」下半首尾月份對比明細加入最早／最新月份的生意與 Safety 對比欄；其餘模式零變動：

- **對比欄** — 新增 11 欄：最早／最新 Sold Qty 月化、Sold Qty 變化量(月化基準)／變化率、最早／最新 Net Sales 月化、Net Sales 變化量(月化基準)／變化率、最早／最新 Safety Stock Qty、Safety Stock Qty 變化量（Sold Qty／Net Sales 以月化基準，Safety Stock Qty 為原始值；變化率＝變化量 ÷ 最早月份絕對值，最早為 0 留空，與 SKU月度變化同一規則）
- **輸出** — Excel「RP Type 變化」下半明細由 14 欄增至 25 欄；Streamlit「🔀 RP Type 變化」分頁首尾對比明細同步顯示新欄（是否轉變／首尾轉變篩選照舊）
- **介面與文件** — 說明頁導讀、使用說明頁與 README 同步
- **測試** — 新增首尾對比數值與最早月份為 0 時變化率留空兩項測試；全量 531 項通過；HA19 樣本報表視覺複核通過（無 ######## 溢位、無欄寬截斷）
- Change: `version.py` → 1.70.0

## v1.69.0 (2026-09-30)

Safety Stock 月度變化分析三個樞紐工作表（By Adj. MCH1／By Adj. SST／By MCH1×SST）版面重排，照報告設計改為四項指標區塊左右並排；其餘模式零變動：

- **並排區塊** — 維度欄置最左且只出現一次，其後 Sold Qty／Net Sales／Net Stock Qty／Safety Stock Qty 各成一個區塊，每區塊自帶「項目」＋各 YEAR-MONTH＋「全部合計」欄（此前為每項指標連續三列垂直堆疊，一維度要掃十二列才能看齊四項指標）
- **三段式不變** — 上中下三段仍為每月合計 → 月環比%（上月為 0 或首月留空）→ 月環比絕對值，每段一列一維度、總計列（粗體灰底）置於段末；「項目」欄按圖稿改白底黑字（取消按指標配色），文字靠左、數值靠右
- **欄寬** — 新增 `_safm_fit_pivot_columns()`：按格式化後顯示字元數（含千分位／小數）計算欄寬，表頭預留自動篩選按鈕寬度，修復 Net Sales 大數出現 ########## 與月份表頭被篩選按鈕遮尾
- **凍結窗格** — 改為只凍結維度欄與表頭列（By MCH1×SST 凍結兩欄維度），橫向瀏覽四個區塊時維度常駐
- **介面與文件** — 說明頁導讀、使用說明頁與 README 同步；Streamlit 預覽表與樞紐資料結構不變（長格式，「指標篩選」照舊）
- **測試** — 新增 `test_excel_pivot_side_by_side_layout`（表頭結構、四區塊位置、三段順序、總計列樣式、凍結窗格、雙維度版面）；全量 529 項通過
- Change: `version.py` → 1.69.0

## v1.68.0 (2026-09-30)

Safety Stock 月度變化分析報表全面改用指標全稱，不再出現簡稱（Sold→Sold Qty、Net→Net Sales、Stock→Net Stock Qty、Safety→Safety Stock Qty、RP轉變→RP Type 轉變）；其餘模式零變動：

- **SKU月度變化** — 欄名改全稱：Safety Stock Qty 變化量／變化分類、上月／本月 Sold Qty 月化、Sold Qty 變化量(月化基準)／變化率、上月／本月 Net Sales 月化、Net Sales 變化量(月化基準)／變化率、Net Stock Qty 變化量／變化率、RP Type 轉變
- **By Shop** — 欄名改全稱：Safety Stock Qty 合計、Sold Qty 原始合計／月化合計、Net Sales 原始合計／月化合計、Net Stock Qty 合計、Sold Qty／Net Sales／Safety Stock Qty 環比變化（月度摘要每月合計表同步改讀全稱欄）
- **月度摘要** — 指標卡標題改全稱（Safety Stock Qty 增加／減少／不變事件、Safety Stock Qty 淨變化量）
- **修復** — 三個樞紐「項目」欄配色比對殘留簡稱邏輯（`split(" ")[0]` 取得「Sold」無法對應「Sold Qty」色碼），v1.64.0 起配色實際未生效，改按 `_SAFM_PIVOT_METRICS` 全稱前綴比對後恢復
- **介面與文件** — SKU月度變化分頁篩選（Safety Stock Qty 變化篩選／RP Type 轉變篩選）、摘要說明文字、使用說明頁與 README 同步；測試改用全稱欄名並新增 By Shop 欄序斷言
- Change: `version.py` → 1.68.0

## v1.67.0 (2026-09-29)

Safety Stock 月度變化分析「RP Type 變化」新增下半「首尾月份對比」（最早月份 vs 最新月份）；其餘模式零變動：

- **對比** — 新增 `_build_safm_rp_endpoints()`：每組取最早與最新月份 RP 比較（首尾轉變＋是否轉變，有轉變列置前）；只收錄首尾皆有資料的組合，其餘計入 excluded
- **輸出** — 「RP Type 變化」工作表改為上下兩區塊（上半轉變 × 配對統計，下半首尾明細，明細區設自動篩選）
- **介面** — RP 分頁新增首尾對比明細（含是否轉變／首尾轉變篩選）；使用說明頁、README 同步
- **測試** — 新增首尾對比與空表測試；全量通過
- Change: `version.py` → 1.67.0

## v1.66.0 (2026-09-29)

Safety Stock 月度變化分析「月度摘要」每月合計表加入每月 RF→ND／ND→RF 事件數，欄名改用全稱；其餘模式零變動：

- **摘要表** — 每月合計欄改為全稱（Safety Stock Qty 合計／Sold Qty 合計 (月化)／Net Sales 合計 (月化)／Net Stock Qty 合計），新增「RF→ND 事件數」「ND→RF 事件數」兩欄（按「本月」統計環比事件）
- **文件** — README 同步
- Change: `version.py` → 1.66.0

## v1.65.0 (2026-09-29)

Safety Stock 月度變化分析加入 RP Type 轉變統計（重點為 RF→ND 與 ND→RF）；其餘模式零變動：

- **統計** — 新增 `_build_safm_rp_summary()`：RP轉變 × 月份配對的事件數／SKU數＋總計列；`stats` 新增 `rp_rf_to_nd／rp_nd_to_rf` 事件數與 SKU 數
- **輸出** — Excel 新增「RP Type 變化」工作表（8→9 表）；月度摘要指標卡新增 RF→ND／ND→RF 第三排，每月合計表移至第 16 列
- **介面** — SKU月度變化分頁新增 RP轉變篩選；新增「🔀 RP Type 變化」分頁；使用說明頁、README 同步
- **測試** — `tests/test_safety_monthly.py` 新增轉變統計與空表測試；全量通過
- Change: `version.py` → 1.65.0

## v1.64.0 (2026-09-29)

Safety Stock 月度變化分析三個樞紐改為三段式（每月合計 → 月環比% → 月環比絕對值），四項指標改用全稱；其餘模式零變動：

- **版面** — `modes/safety_monthly.py` `_build_safm_metric_pivot()`：每個指標連續三列（項目＝「{指標} 每月合計」「{指標} 月環比%」「{指標} 月環比」），欄為維度欄＋項目＋各 YEAR-MONTH＋全部合計（環比兩列的全部合計留空）；月環比% 為顯示字串（上月為 0 或首月留空，零變動顯示 0.0%）
- **指標全稱** — Sold Qty（Sold Qty (CM - MTD) 月化合計）／Net Sales（Net Sales (CM - MTD) 月化合計）／Net Stock Qty（店舖存貨 Shop Stock Qty (CM) 合計）／Safety Stock Qty（Adj. Safety Stock 合計）；SKU 數欄移除
- **樣式** — 新增 `_write_safm_pivot_sheet()`：項目欄按指標配色分段（Sold 藍／Net 綠／Stock 橙／Safety 紫），總計列加粗灰底，凍結至 C2 欄
- **介面** — 三個樞紐分頁新增指標篩選；使用說明頁、README 同步
- **測試** — `tests/test_safety_monthly.py` 改寫樞紐測試並新增零基數留空測試；全量通過
- Change: `version.py` → 1.64.0

## v1.63.0 (2026-09-29)

新增第 15 個分析模式**Safety Stock 月度變化分析**——追蹤店舖每月 Safety Stock 原始值變化對生意的影響；其餘 14 個模式計算、欄位、欄序零變動：

- **輸入** — `MONTH／YEAR` 為恒為必要欄位（位於來源檔案尾部，大小寫皆接受，缺任一即停止）；另需 `Site Code／Adj. Safety Stock／RP Type／Sold Qty (CM - MTD)／Net Sales (CM - MTD)／Shop Stock Qty (CM)`；`Adj. MCH1／Adj. SST` 為選填（缺欄時對應樞紐以「空白」列示）
- **計算** — `modes/safety_monthly.py`：主鍵 `Site Code × SKU × YEAR-MONTH`（相容多店舖）→ 相鄰月份環比事件（上月缺資料者不計變化）→ Safety 只看原始值增減（增加／減少／不變）→ RP 轉變（RF→RF／ND→ND／RF→ND／ND→RF）→ 最新月份按數據截止日月化（係數＝當月總日數 ÷ 截止日日號，Sold 與 Net 兩欄同時月化；舊月份係數為 1）→ Sold／Net 變化以月化基準計算
- **輸出** — 說明／SKU月度變化／By Adj. MCH1／By Adj. SST／By MCH1×SST／By Shop／月度摘要／RAW 共 8 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_safety_monthly.py` ×11；共 520 項測試通過，3 項略過
- Validation: 實檔 `By SKUxShop_HA19_May-Sep2026.xlsx`（20,468 列，HA19 單店舖 5 個月）——環比事件 15,404 列／Safety 增加 221／減少 1,238／不變 13,945／淨變化 −5,526 件；Excel 正常產生
- Change: `version.py` → 1.63.0

## v1.62.0 (2026-09-29)

P90D 0 Sales Review(Shop回覆) 分類維度新增兩個交叉維度——**MAKE UP × Item Class** 與 **MAKE UP × Adj. MCH1**：以 MAKE UP／Non-MAKE UP 為主分類逐列，欄為次分類分項 SKU 數與小計（樞紐式長表，取代先前已移除的三行階層合併設計）；三個單一維度與其餘模式零變動：

- **分組** — `modes/overstock_p90d.py`：新增 `_OP90D_BREAKDOWN_MAKEUP_ITEM`（`makeup_item`）與 `_OP90D_BREAKDOWN_MAKEUP_MCH1`（`makeup_mch1`）及 `_op90d_cross_sub()`；新增 `_build_op90d_by_shop_cross()`／`_build_distribution_cross()`：By Shop 為每個店舖一欄「MAKE UP 分類」標示主分類（店舖無該主分類資料者不列該列），次分類欄沿用既有分項順序（Item Class 按 A1→D、MCH1 按編號排序，空白組置末），每列附「小計 SKU 數」（該列主分類小計）與庫存總數，另保留店舖層級「P90D 0 Sales SKU 總數」；排序按店舖 SKU 總數由大至小，店內 MAKE UP 在前；By Nature／By OM 同為主分類逐列長表；總計按主分類各一列（Site Code／分組欄為「總計」，粗體）
- **容錯** — `makeup_item` 缺 Item Class 欄時抛錯（與 `item_class` 同）；次分類空白值歸入「空白」組並列 warning
- **介面** — 分類維度選項新增「🧩 MAKE UP × Item Class」「🧩 MAKE UP × Adj. MCH1」；分頁標題、模式說明與使用說明頁同步
- **測試** — 新增 `tests/test_overstock_p90d.py` ×6（長表欄序與主分類逐列、缺主分類不列空列、小計與總計、MCH1 交叉、Item Class 缺欄抛錯、空白組警告、Excel 單行表頭無合併）；共 555 項測試通過
- Change: `version.py` → 1.62.0

## v1.61.0 (2026-09-28)

P90D 0 Sales Review(Shop回覆) 取消「三類合併」分類維度，分類維度恢復只限 MAKE UP 分類／Item Class／Adj. MCH1 三個單一維度；三個單一維度與其餘模式零變動（行為與 v1.58.0 相同）：

- **移除** — `modes/overstock_p90d.py`：刪除 `_OP90D_BREAKDOWN_ALL` 及合併維度相關代碼（`_build_op90d_by_shop_all()`／`_build_distribution_all()`／`_op90d_header_layout()`／`_op90d_all_block_spec()` 等）；`generate_excel_overstock_p90d()` 移除 `breakdown` 參數，Excel 四表恢復單行表頭
- **介面** — 分類維度選項刪去「🧩 三類合併（MAKE UP 為主分類）」，恢復三項；模式說明與使用說明頁同步
- **測試** — 刪去 5c 節合併維度測試 ×5；共 549 項測試通過
- Change: `version.py` → 1.61.0

## v1.60.0 (2026-09-28)

P90D 0 Sales Review(Shop回覆)「三類合併」維度改為階層式——以 MAKE UP／Non-MAKE UP 為主分類，其下再分 Item Class 與 Adj. MCH1（取代 v1.59.0 的三節平鋪顯示）；單一維度與其餘模式零變動：

- **分組** — `modes/overstock_p90d.py`：`_build_op90d_by_shop()`／`_build_distribution()` 的合併路徑拆為專屬函數 `_build_op90d_by_shop_all()`／`_build_distribution_all()`；每個主分類（MAKE UP／Non-MAKE UP）先列小計欄，再列「主分類｜Item Class 分項」與「主分類｜Adj. MCH1 分項」欄（如「MAKE UP｜Item Class A1 SKU 數」「Non-MAKE UP｜01 - SKIN CARE SKU 數」），主分類小計＝其下分項之和；兩個主分類共用同一套分項欄（無資料者顯示 0）；Item Class 分項保留「Item Class」前綴避免與 Adj. MCH1 的「空白」欄相撞
- **輸出** — Excel 表頭由兩行改為三行階層（第 1 行主分類橫跨整塊：MAKE UP 粉紅／Non-MAKE UP 紫色；第 2 行次分類：Item Class 藍綠／Adj. MCH1 綠色，主分類小計欄垂直合併第 2–3 行；第 3 行分項表頭；前後基礎欄貫穿三行；資料由第 4 行開始）；表頭版面由 `_op90d_header_layout()` 統一計算，合併範圍按連續段切分保證不重疊（Excel 拒收重疊合併）
- **容錯** — 合併維度下 Item Class 欄缺席不抛錯（整欄歸入「空白」組並列 warning），與 v1.59.0 相同
- **介面** — 分類維度選項改名「🧩 三類合併（MAKE UP 為主分類）」；分頁標題與說明同步；使用說明頁同步
- **測試** — 5c 節測試改寫為階層版（欄序與計數、小計加總一致性、空白欄名不相撞、Item Class 缺席容錯、Excel 三行階層表頭與合併不重疊）；共 554 項測試通過
- Change: `version.py` → 1.60.0

## v1.59.0 (2026-09-28)

P90D 0 Sales Review(Shop回覆) 分類維度新增「全部（三類合併顯示）」選項——MAKE UP 分類、Item Class、Adj. MCH1 三節並列；其餘維度與模式計算、欄位、欄序零變動：

- **分組** — `modes/overstock_p90d.py`：新增 `_OP90D_BREAKDOWN_ALL`（`all`），加入 `_OP90D_BREAKDOWNS`；`_build_op90d_by_shop()`／`_build_distribution()` 依 `_OP90D_ALL_SECTIONS` 次序（MAKE UP 分類 → Item Class → Adj. MCH1）逐節產生分組欄；合併維度下 Item Class 分項欄名加「Item Class 」前綴（如「Item Class 空白 SKU 數」），避免與 Adj. MCH1 的「空白 SKU 數」欄名相撞；單一維度行為與欄序不變
- **輸出** — `generate_excel_overstock_p90d()` 新增 `breakdown` 參數；合併維度時 By Shop／By Nature／By OM 採兩行合併表頭（第一行分節標題水平合併並按節配色：MAKE UP 分類粉紅／Item Class 藍綠／Adj. MCH1 綠色，前後欄上下合併兩行；第二行分項表頭；資料由第三行開始）；Top 10 店舖回覆維持單行表頭不受影響
- **容錯** — 合併維度下 Item Class 欄缺席不抛錯，整欄歸入「空白」組並列 warning 提示（逐分類檢查空白）
- **介面** — 分類維度選項新增「🧩 全部（三類合併顯示）」；By Shop 等分頁標題顯示「三類合併顯示」並加說明；模式說明同步
- **文件** — 使用說明頁同步
- **測試** — 新增 `tests/test_overstock_p90d.py` ×4（分節欄序與計數、空白欄名不相撞、Item Class 缺席容錯、Excel 兩行合併表頭）；共 553 項測試通過
- Change: `version.py` → 1.59.0

## v1.58.0 (2026-09-28)

Safety Stock Review 新增 Safety 計算基準可切換選項（預設月銷倍率，舊行為不變）；其餘模式計算、欄位、欄序零變動：

- **計算** — `modes/safety_review.py`：`_add_combined_recommendation_columns()`／`transform_combined()` 新增 `safety_basis`（`rate`／`turnday`，未知值退回 `rate`）與 `safety_days` 參數；周轉天數基準與 Safety Stock x NetStock Review 同口徑（Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 基準天數)，含最低 3 件保底，負數 P90D 按 0 計算）；兩種基準恆並列計算供對照，建議值按所選基準取值；計算模式、新品保護、ND／P90D 0 Sales 退場規則兩種基準共用
- **參數** — Safety 基準天數預設 Tourist 7／Mix 9／Non Tourist 10 日，可調 7–10（經 `_hybrid_safety_days()` 驗證，超出範圍箝制並列 warning）
- **輸出** — RAW 新增「Safety 基準天數」「Safety 周轉所需量」欄（店舖問題 SKU 同步）；說明工作表新增計算基準與基準天數參數及邏輯；店舖問題保底加註改為中性文字「最低 3 件保底」（兩種基準共用）
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_safety_turnday.py` ×14；`tests/test_transformer.py` 保底加註斷言同步；共 528 項測試通過
- Change: `version.py` → 1.58.0

## v1.57.1 (2026-09-28)

修正來源檔 `Launch Date` 為 YYYYMMDD 數字（讀入後為浮點數，如 `20260925.0`）時無法解析，導致新品判定失效；其餘計算、欄位、欄序零變動：

- **修正** — `modes/common.py` `_parse_launch_dates()`：首輪解析維持原行為，未解析者先去除浮點數尾綴再以 `%Y%m%d` 等固定格式重試；來源檔 Launch Date 現可正確辨識
- **影響** — 新品追蹤 Review（原本 0 列）恢復輸出正確新品列數；Safety Stock Review 新品保護、Stock Impact Analysis「Is New SKU (3mo)」、Forecast Review 開賣日折算、Safety Stock x NetStock Review 零銷轉 ND 新品排除同步恢復
- **測試** — `tests/test_new_sku.py` 新增 ×2（YYYYMMDD 數字辨識、共用解析器常見格式）；共 511 項測試通過，3 項略過
- Change: `version.py` → 1.57.1

## v1.57.0 (2026-09-28)

新增第 20 個分析模式**績效儀表板 Review**——按 Buyer、Brand、OM 彙總銷售、缺貨與過剩表現；其餘 19 個模式計算、欄位、欄序零變動：

- **計算** — `modes/perf_dashboard.py`：全量列為母體 → By Buyer／By Brand／By OM（銷售合計、銷售佔比、ABC、SKU 數、缺貨率、過剩率、庫存合計，按銷售排序）
- **輸出** — By Buyer／By Brand／By OM／RAW 共 4 個工作表（比率欄百分比顯示），支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_perf_dashboard.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 509 項測試通過，3 項略過
- Change: `version.py` → 1.57.0

## v1.56.0 (2026-09-28)

新增第 19 個分析模式**銷售趨勢 Review**——比較近兩個完整月份銷量變動，找出上升與下跌品項；其餘 18 個模式計算、欄位、欄序零變動：

- **計算** — `modes/sales_trend.py`：SKU 級彙總（M-2／M-1／CM-MTD 合計）→ 趨勢分類（M-2 為 0 且 M-1 有量或增長 20% 以上 → 上升；下跌 20% 以上 → 下跌；其餘持平；三期皆零不納入）→ By SKU（變動率、P90D 月均、覆蓋日數）→ By Shop
- **輸出** — RAW（含趨勢分類欄）／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_sales_trend.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 502 項測試通過，3 項略過
- Change: `version.py` → 1.56.0

## v1.55.0 (2026-09-28)

新增第 18 個分析模式**退場清倉 Review**——找出已停產或疑似應退場品項的殘留庫存，建議清倉安排；其餘 17 個模式計算、欄位、欄序零變動：

- **計算** — `modes/phaseout.py`：狀態退場（Item Status 關鍵字＋有庫存 → Warehouse 貨建議退倉、Vendor 貨另有安排）→ ND 長期零銷售有庫存 → 檢視退場 → By SKU（庫存與退倉量合計）→ By Shop
- **輸出** — RAW（含清倉建議欄）／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_phaseout.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 495 項測試通過，3 項略過
- Change: `version.py` → 1.55.0

## v1.54.0 (2026-09-27)

新增第 17 個分析模式**新品追蹤 Review**——追蹤上市 90 天內新品的鋪貨與起量情況；其餘 16 個模式計算、欄位、欄序零變動：

- **計算** — `modes/new_sku.py`：新品判定（Launch Date 可解析且參考日期 − 上市日為 0 至 90 天；未來日期與無法解析視為非新品）→ 起量狀態（四期任一期有銷售 → 已起量）→ By SKU（鋪貨店舖數、有銷店舖數、總庫存、P90D 總銷量，按上市日期排序）→ By Shop（新品／已起量／未起量 SKU 數）
- **參數** — 參考日期（預設昨日）；Shop Nature 篩選沿用共用選項
- **輸出** — RAW（含上市日數與起量狀態欄）／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_new_sku.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 488 項測試通過，3 項略過
- Change: `version.py` → 1.54.0

## v1.53.0 (2026-09-27)

補記兩個已合併但未記錄的變更；既有計算、欄位、欄序零變動（UI 優化不涉及任何計算）：

- **Safety Stock x NetStock Review 新增「全列預防性 Safety 設定建議」** — 母體為全部店舖×SKU 列，不依賴調貨事件：RAW 新增「全列」欄（全列 Safety Review／全列建議 Safety 設定值／全列 Safety 建議調整量／全列建議 Safety 設定值 Turnday），Excel 新增「Safety 設定建議 (全列)」工作表，結果頁新增三個分頁（全列調整統計／SKU 明細／逐列建議）；計算口徑與 Safety Review 段相同（含下調補底 3 件）；ND 列不作轉出；調貨分配與原 Review 欄零變動
- **UI 優化** — 頂端步驟條、可收合側欄與參數區、頂部下載按鈕；計算零變動
- **維護** — `scripts/modtools/moved.json` 補登記 14 個新名稱，`check_modes.py` 恢復 0 錯誤 0 警告
- **測試** — 共 481 項測試通過，3 項略過
- Change: `version.py` → 1.53.0

## v1.52.0 (2026-09-27)

新增第 16 個分析模式**D001 健康檢查 Review**——檢查倉庫備貨與店舖需求是否脫節；其餘 15 個模式計算、欄位、欄序零變動：

- **計算** — `modes/d001_health.py`：SKU 級彙總（D001 取最大值、在途在訂加總、店舖總庫存與總月銷）→ 三類結論（D001 缺貨需補／倉庫積壓／覆蓋偏低；Vendor 貨不納入）→ D001 檢查表（按嚴重度與覆蓋日數排序）→ By Buyer
- **輸出** — D001 檢查／By Buyer／RAW（需跟進 SKU 的店舖列）共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_d001_health.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 478 項測試通過，3 項略過
- Change: `version.py` → 1.52.0

## v1.51.0 (2026-09-27)

新增第 15 個分析模式**RP Type 覆核 Review**——檢查可補貨與不可補貨設定與實際銷量是否相符；其餘 14 個模式計算、欄位、欄序零變動：

- **計算** — `modes/rp_review.py`：三類疑似誤設（ND 但近期有銷量→疑似應轉 RF；RF 但長期零銷售且有庫存→疑似應轉 ND；ND 且已缺貨→跟進供貨安排，優先於轉 RF）→ RAW（含覆核建議欄）→ By SKU（各類店數）→ By Shop（各類 SKU 數）
- **輸出** — RAW／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_rp_review.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 471 項測試通過，3 項略過
- Change: `version.py` → 1.51.0

## v1.50.0 (2026-09-27)

新增第 14 個分析模式**積壓資金 Review**——彙總佔用資金最多的滯銷存貨，排列去庫存優先次序；其餘 13 個模式計算、欄位、欄序零變動：

- **計算** — `modes/excess_capital.py`：積壓判定（Excess Stock Qty 或 Excess Stock Value 大於 0）→ RAW（限定 23 個欄位）→ By SKU（影響店舖數、超額存貨合計、積壓資金合計，按資金排序）→ By Shop（影響 SKU 數、超額存貨總數、資金總值，按資金排序）
- **輸出** — RAW／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_excess_capital.py` ×6；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 464 項測試通過，3 項略過
- Change: `version.py` → 1.50.0

## v1.49.0 (2026-09-27)

新增第 13 個分析模式**銷售損失量化 Review**——彙總缺貨造成的銷售損失，排列補貨優先次序；其餘 12 個模式計算、欄位、欄序零變動：

- **計算** — `modes/sales_loss.py`：受影響判定（Is Stock Impacted 為真，或 Total Sales Loss (M-2)／(P90D) 大於 0；文字 TRUE／Y／YES／1／是亦視為真）→ RAW（限定 25 個欄位）→ By SKU（影響店舖數、OOS 期數合計、兩種基準損失合計，按 P90D 損失排序）→ By Shop（影響 SKU 數、兩種基準損失總數，按 P90D 損失排序）
- **輸出** — RAW／By SKU／By Shop 共 3 個工作表，支援略過 RAW 選項
- **UI** — 模式選擇器維持單列不分組，下方新增各模式用途註解；結果頁新增指標卡 4 項與三個分頁
- **文件** — 使用說明頁、README 同步
- **測試** — 新增 `tests/test_sales_loss.py` ×7；`scripts/modtools/moved.json` 登記新名稱；`check_modes.py` 0 錯誤 0 警告；共 458 項測試通過，3 項略過
- Change: `version.py` → 1.49.0

## v1.48.1 (2026-09-27)

- 

## v1.48.0 (2026-09-25)

Safety Stock x NetStock Review 與 Stock Checking「Summary」新增**存貨偏低淺藍底標示**——某分組「加總 - Shop Stock Qty (CM) %」明顯低於「加總 - Shop Monthly Sold Qty (P90D) %」時，以淺藍底（BDD7EE）加粗深藍字標示該分組的庫存佔比欄。原因：現時超額側有橘底（存貨偏重）與紅底（零銷有貨）提示，缺貨側卻無對應標示：

- **新標示** — 銷量佔比達標且銷量佔比 − 庫存佔比達差距門檻即標示，只標示儲存格，不新增文字欄；門檻與偏重側對稱但較寬鬆（nature／rp／both 為銷量佔比 ≥30% 且差距 ≥10 個百分點，om 為 ≥20% 且差距 ≥8 個百分點，sales 為 ≥20% 且差距 ≥10 個百分點，nature_om／sales_nature 為 ≥10% 且差距 ≥5 個百分點）；總月銷為 0 時不標示；與橘底／紅底互斥（已標示橘底／紅底的儲存格不重疊）；新 helper `_hybrid_shortage_thresholds()`／`_hybrid_shortage_hint_text()`，`_write_stock_checking_summary_sheet()` 新參數 `highlight_shortage` 預設開啟
- **不變** — 計算、欄位、數值與排序一律不變（純標示）；兩模式全維度生效（共用同一 Summary 產生函數）
- **Streamlit 同步** — 兩模式「Summary」分頁 `_style_inventory_skew()` 加 `dimension`／`shortage` 參數同式淺藍底，caption 與模式說明文字同步
- **文件** — Excel「說明」表（Summary 導讀與實用提示，兩模式同步）、README 同步
- **測試** — `tests/test_shortage_highlight.py` 新增 7 項（門檻 registry、提示文字、Stock Checking 藍底與欄位契約、與橘底互斥、均衡不標示、無銷量不標示、混合模式藍底與說明表）；共 454 項測試通過
- Change: `version.py` → 1.48.0

## v1.47.0 (2026-09-24)

Safety Stock x NetStock Review「Summary」新增**零銷有貨紅底標示**——以「以銷量分類」或「以銷量＋Shop Nature分類」執行時，零銷組的「加總 - Shop Stock Qty (CM) %」只要大於 0%（即零銷組仍有庫存）即以醒目紅底（FFC7CE）加粗深紅字標示。原因：零銷售而仍有存貨，理論上全屬 Overstock，不應只靠存貨偏重門檻攔截：

- **新標示** — `sales` 維度標示「零銷」組、`sales_nature` 維度標示「Tourist-零銷」「Mix-零銷」「Non Tourist-零銷」三組（各自獨立判定）的庫存佔比欄；觸發條件＝該組 Shop Stock Qty (CM) 加總 > 0（即庫存佔比 > 0%），無存貨不標示、**不設佔比門檻**；同格同時觸發存貨偏重橘底時以紅底優先（「存貨偏重提示」欄維持橘底）；新 helper `_hybrid_zero_sales_groups()`（sales 回傳（零銷,）、sales_nature 回傳三 Nature 的零銷組、其餘維度回傳空元組）
- **不變** — 其餘維度（nature／rp／both／om／nature_om）與 Stock Checking 輸出零變動（`_write_stock_checking_summary_sheet()` 新參數 `highlight_zero_sales` 預設 False，僅 `generate_excel_hybrid()` 傳 True）；計算、欄位、數值與排序一律不變（純標示）
- **Streamlit 同步** — 混合模式「📋 Summary（SKU 存貨偏重）」分頁 `_style_inventory_skew()` 加 `zero_sales` 參數同式紅底（僅銷量兩維度傳入），caption 與模式說明文字同步；Stock Checking 分頁零變動
- **文件** — Excel「說明」表（Summary 導讀與實用提示，僅銷量兩維度顯示紅底說明）、README 同步
- **測試** — `tests/test_hybrid_sales.py` 新增 7 項（零銷組名 registry、sales 紅底與其他帶不標示、sales_nature 三組各自判定、無存貨不標示、與存貨偏重重疊時紅底優先、nature 維度零變動、說明表提示按維度顯示）；`tests/test_stock_checking.py` 新增 1 項（Stock Checking sales 維度零變動）；共 447 項測試與煙霧測試通過
- Change: `version.py` → 1.47.0

## v1.46.1 (2026-09-24)

修復 Streamlit Cloud（`i14reportreview.streamlit.app`）依賴安裝失敗，同時保持 Docker 容器部署不受影響——兩個平台共用同一組 `requirements.txt` 版本：

- **問題** — Streamlit Cloud 已改用 Python 3.14.7 建置環境，而 streamlit 1.51.0 限定 `pyarrow>=7.0,<22`；pyarrow 21.0.0 沒有 Python 3.14 的預建 wheel，雲端在無 cmake 的環境下嘗試以原始碼編譯失敗，依賴安裝中止、應用無法啟動
- **修復** — `requirements.txt` 兩處：streamlit `1.51.0` → `1.52.0`（1.52.0 起解除 pyarrow 版本上限），並新增 `pyarrow==22.0.0` 鎖定版本（pyarrow 22.0.0 為首個提供 Python 3.14 wheel 的版本，同時保有 Python 3.13 wheel）
- **兩平台共用** — Docker 容器（`Dockerfile` 的 `python:3.13-slim`，安裝 cp313 wheel）與 Streamlit Cloud（Python 3.14.7，安裝 cp314 wheel）皆直接取用預建 wheel，無需編譯；容器部署設定零變動
- **不變** — 應用程式碼、Excel 輸出與 RAW 欄序契約零變動
- **測試** — streamlit 1.52.0 + pyarrow 22.0.0 環境下共 439 項測試通過
- Change: `version.py` → 1.46.1

## v1.46.0 (2026-09-15)

Forecast Review 新增 **4 個月 FC 拆分參考欄**（本月 M／M+1／M+2／M+3）——把單一月度需求率按月展開，方便對照本月與未來三個月的需求走勢；建議訂量邏輯零變動：

- **新欄** — 「Forecast 主表」於「FC 月預估 (採用)」之後插入 4 欄：
  - **FC 本月 (M)**＝MTD 調整月化（MTD 日期所在月份的預期全月銷量，含可信度混合與開賣折算）
  - **FC M+1 預估**＝FC 月預估 (採用)（爆升類＝樂觀情境、平穩類＝標準情境）
  - **FC M+2 預估／FC M+3 預估**— 爆升類（新起量／加速中／爆升）按趨勢增速 × 衰減係數逐月遞推（M+n＝M+1 × (1＋衰減係數 × 趨勢增速)^(n−1)）；平穩類與 M+1 相同（平推）
- **不變** — 「FC 建議訂量」「FC 缺口」「FC 上限空間」等訂量計算與既有欄位零變動；4 欄僅供參考，建議訂量仍按月預估 (採用) 計算；RAW 工作表欄序契約不變
- **文件** — Excel 說明表（核心邏輯 bullet＋工作表導讀）、`transform_forecast` docstring、UI 主表說明文字同步
- **測試** — `tests/test_forecast_review.py` 新增 3 項（平穩類平推、爆升類遞推、契約欄序）；共 439 項測試通過
- Change: `version.py` → 1.46.0

## v1.45.0 (2026-09-15)

「建議退D001」退貨基準重新設計——由「14 日超額剩餘」改為 **Safety Stock (現時) × 銷量帶**（回應實際使用回饋：Safety 6／庫存 12 應退 6，且高銷店舖不宜退貨）。開關與輸出位置不變（RAW 欄／「退D001 建議」工作表與 tab／指標卡排）：

- **新規則** — 退貨基準為 Safety Stock (現時)（與調貨段的 14 日線及池級門檻脫鉤，逐列判定）：
  - **中銷／低銷／零銷**列：可退＝max(0, Shop Stock Qty (CM) − Adj. Safety Stock)——退至 Safety
  - **高銷**列：原則上不退，僅當 Safety > 0 且庫存 ≥ 3×Safety（**高於 Safety 200%**）時可退＝庫存 − 2×Safety（退至 2 倍 Safety）
  - **調貨優先**：建議退D001 量＝可退額度 − 轉出量（不限OM 分配實績）；「需要調貨」列一律不退（即使高銷達門檻，以 14 日周轉線為準）
- **清單欄位** — 「退D001 建議」工作表／tab 以「**可退D001 貨量**」（扣除已轉出前的可退額度）取代原「可轉出貨量」對照欄，與「轉出量」並列對帳（可退 − 轉出 = 建議退回）；可退額度另存內部欄 `_hybrid_return_d001_gross`（RAW 顯示不輸出）
- **例子** — Safety 6／庫存 12（中銷）→ 退 6；Safety 6／庫存 18（高銷，恰高於 Safety 200%）→ 退 6；Safety 6／庫存 15（高銷，未達門檻）→ 不退
- **不變** — 開關關閉時輸出與現行完全一致；調貨分配、Safety Review、建議調整量、兩張 Review 主表與 RAW 欄序契約零變動
- **文件** — UI 開關說明／caption／tab 描述、Excel 說明表、使用說明頁、README 同步
- **測試** — `tests/test_hybrid_return_d001.py` 改寫為 16 項（中低零銷退至 Safety、高銷 200% 門檻與 Safety 0 防呆、需求列不退、池級門檻脫鉤、單向／雙向各 Nature 皆可退、ND 列、缺 RP 欄與維度無關、開關不影響調貨與 Safety、builder 欄序與可退額度、Excel 10 表與空表、指標卡與 stats 回退、說明表）；共 436 項測試與煙霧測試通過
- Validation: 實檔 `By SKUxShop_Stock Checking_03Sep2026.xlsx`（22,735 列）——退量 > 0 共 10,700 列／268 SKU／204,101 件（中銷 100,389／低銷 26,132／零銷 474／高銷 77,106）；逐列公式對帳一致；高銷退量 > 0 列全部滿足庫存 ≥ 3×Safety；未退的達門檻高銷列 65 列全部為需要調貨列（規則正確）；需要調貨列退量合計 0
- Change: `version.py` → 1.45.0

## v1.44.1 (2026-09-15)

「退D001 建議」清單新增 **Safety Stock (現時)** 欄（來源檔的 Adj. Safety Stock）——檢視退倉建議時同時看到該店×SKU 的現有 Safety 設定；只加顯示欄，計算零變動：

- **欄序** — `_HYBRID_RETURN_D001_COLUMNS` 於「Shop Stock Qty (CM)」之後插入「Adj. Safety Stock」：Buyer／Brand／SKU／SKU Desc／Site Code／Shop Name／OM／Shop Nature／RP Type／Shop Stock Qty (CM)／Adj. Safety Stock／可轉出貨量／轉出量／建議退D001 量／銷量帶／銷量存貨分類（Excel 工作表顯示來源名「Adj. Safety Stock」，結果頁 tab 沿用既有顯示名轉換為「Safety Stock (現時)」，與兩張 Review 主表同一慣例）
- **不變** — 退D001 建議的列集合、數值、排序與所有計算零變動；RAW 欄序契約不變
- **測試** — `tests/test_hybrid_return_d001.py` builder 測試加斷言新欄位置與數值；共 433 項測試與煙霧測試通過
- Change: `version.py` → 1.44.1

## v1.44.0 (2026-09-15)

Safety Stock x NetStock Review 新增 **「建議退D001」選項**（預設關閉）——在店舖間調貨建議之外，新增以 **D001（Warehouse，可無限接收貨量）** 為接收目標的退倉建議：各列可轉出量扣除已轉出後的剩餘全數建議退回，不跑分配。開關關閉時輸出與現行完全一致（9 工作表）：

- **計算** — `transform_hybrid()` 新增 `return_to_d001` 參數（預設 False）；開啟時 RAW 新增欄「建議退D001 量」＝該列可轉出量（池級門檻通過的 14 日超額；雙向時含「可轉出貨量 (Tourist)」）−「轉出量」（不限OM 分配實績），取整、下限 0——**調貨優先、剩餘全數退回**；D001 可無限接收，故不跑分配；池級門檻不通過的 Nature 池一律不建議退貨（該池自身缺貨）；ND 列可作供應方，同樣適用；零銷有存在所屬池健康時全數庫存計為可退；不以有調貨需求為前提（無人調走的超額更應退回）；缺「RP Type」欄、OM 限制與分類維度均不影響本欄；本欄只作退倉建議，**調貨分配、Safety Review、建議調整量與兩張 Review 主表零變動**
- **輸出** — Excel 開啟時另加第 10 張工作表「退D001 建議」（置於「店舖問題 SKU」之後）：只列建議退D001 量 > 0 的店舖×SKU 列，欄位 Buyer／Brand／SKU／SKU Desc／Site Code／Shop Name／OM／Shop Nature／RP Type／Shop Stock Qty (CM)／可轉出貨量（三 Nature 欄加總）／轉出量／建議退D001 量／銷量帶／銷量存貨分類，按 Site Code / Brand / SKU 排序；空表寫「無符合資料」；關閉時維持 9 工作表契約
- **UI** — 新增「📤 建議退D001（超額庫存扣除已轉出後退回倉庫 D001）」開關與說明 caption；結果頁新增「📤 退D001 建議」tab（未開啟時提示先勾選開關）；Review 摘要與結果頁指標卡另加退D001 概況一排 4 卡（退D001 列數／SKU 數／合計件數／已轉出保留店舖件數；RAW 含欄即顯示，stats 回退路徑亦可推定）；參數快照新增 `return_to_d001`（舊快照向後相容）
- **說明** — Excel 說明表加「建議退D001」參數列、核心邏輯、工作表導讀與實用提示（(同OM) 變體轉出較少時實際可退量可能更多）；使用說明頁與 README 同步
- **測試** — 新增 `tests/test_hybrid_return_d001.py` ×13（計算與 stats、關閉契約 9 表、零銷全數退、池級門檻阻退＋無可退 warning、雙向含 Tourist 池／單向不含、ND 列可退、缺 RP 欄與 rp 維度無關、開關不影響調貨與 Safety、RAW 欄序與 builder 欄序排序、Excel 10 表契約與空表、指標卡與 stats 回退、說明表參數與導讀）；`tests/_smoke_pipeline.py` 加「Hybrid Return D001」情境；共 433 項測試與煙霧測試通過
- Validation: 實檔 `By SKUxShop_Stock Checking_03Sep2026.xlsx`（22,735 列）——開啟後 return_rows 10,513／return_skus 238／return_units 140,072（Mix 66,620＋NT 73,452）；對帳成立：可轉出合計 149,505 − 轉出合計 9,433 = 140,072；開／關兩次執行既有欄位（實際調入量／轉出量／事件類型／Safety Review／建議值／調整量）逐欄零差異；Excel 開啟 10 表（「退D001 建議」10,513 列）、關閉 9 表
- Change: `version.py` → 1.44.0

## v1.42.3 (2026-09-11)

店舖問題 SKU 建議方法的 Safety 調整量標明方向——回應「（4；建議周轉約 7 日）」未寫明增加或減少的意見；只改建議方法文字，欄位、欄序、數值與統計零變動：

- **文字** — 新增 `_safety_delta_text()`：正數輸出「增加 X 件」、負數輸出「減少 X 件」（未能計算輸出「未能確認」）；SSR 不足／過高與 Hybrid 不足／過高四處建議方法的「（＋4；建議周轉約 7 日）」（增加）、「（-4；…）」（減少）與「（4；…）」一律改為「（增加 4 件；建議周轉約 7 日）」／「（減少 4 件；建議周轉約 7 日）」；周轉子句、保底句與調入缺口句維持不變
- **文件** — README（SSR 第 4 點與輸出描述、Hybrid 建議調整與輸出描述）、使用說明頁（SSR 條目／規則 4、Hybrid 條目／規則 6／輸出描述）、`_build_combined_shop_issues()` 與 `_build_hybrid_shop_issues()` docstring 同步
- Update: `tests/test_transformer.py` 建議方法測試新增過高列並斷言「增加 3 件／增加 1 件／減少 2 件」；`tests/test_hybrid_mode.py` 保底建議方法測試加斷言「減少 7 件／減少 1 件／增加 2 件」；共 420 項測試與煙霧測試通過
- Change: `version.py` → 1.42.3

## v1.42.2 (2026-09-11)

還原 v1.43.0 的 Safety Stock x NetStock Review「ND 可調出規劃（參考）」——經實際檢視後認為 ND 店舖可調出規劃效果不理想，整項功能撤回，程式與文件回復至 v1.42.1 狀態；其他模式零變動：

- **撤回內容** — RAW 欄「ND 建議調出量（參考）」、`_build_hybrid_nd_clearance()`、Excel 第 10 張工作表「ND 可調出規劃」、結果頁「📤 ND 可調出規劃」tab、說明表相關參數列／核心邏輯／導讀／實用提示，以及 `_write_shop_issue_sheet` 的 `decimal_keys` 參數全部移除；Excel 回復 9 工作表；「調貨 Review Safety Stock」主表與所有既有欄位、數值、統計不變（v1.43.0 本來即未改動）
- **測試** — 刪除 `tests/test_hybrid_nd_clearance.py`；`tests/test_hybrid_mode.py`／`tests/test_shop_issues.py` sheet 契約回復 9 表
- Change: `version.py` → 1.42.2（功能基準回復 v1.42.1）
- Update: 共 420 項測試與煙霧測試通過
- Validation: 以 `git revert` 完整撤回已推送的 v1.43.0（`43e5e52`）；任務相關 9 個檔案與 `72f66ae`（v1.42.1）逐檔 `git diff` 零差異；工作樹只餘工具檔 `.commandcode/taste/` 與未追蹤圖片

## v1.42.1 (2026-09-10)

Forecast Review **訂貨路徑字眼修正**——D001 即 Warehouse 倉庫，Supply Source 寫 Warehouse 是指店舖向 D001 取貨；故 Warehouse 貨的正確落單動作是 **D001 向 Vendor 下單補貨（D001 PO）**，原「Warehouse 貨向 D001 下單」為誤述。只改文字，計算、欄位、欄序、數值零變動：

- **Excel** — 說明表 ② 位置分流條文改為「建議訂貨：Warehouse（D001）貨由 D001 向 Vendor 下單補貨（D001 PO）；Vendor 貨由店舖向 Vendor 下單（Shop PO）」；④ 實用提示同義修訂；Forecast 摘要「其中 D001 PO」指標卡說明改為「Warehouse(D001) 貨向 Vendor 下單（件）」
- **UI** — Streamlit 摘要「其中 D001 PO」卡說明同步；參數摘要 caption 改為「Warehouse(D001) 貨位置＝…，落單：D001 向 Vendor 下單補貨（D001 PO）；Vendor 貨位置＝…，落單：店舖向供應商下單（Shop PO）」
- **文件** — 使用說明頁 Forecast 概述、README 功能概述與 Forecast 章節第 6 點同步；契約標籤 `D001 PO`／`Shop PO`（表頭與欄值）維持不變
- Change: `version.py` → 1.42.1

## v1.42.0 (2026-09-10)

Forecast Review 新增 **爆升類目標覆蓋月數** 參數——回應採購（Planner）對爆升 SKU 備貨不足的意見（CEN 案例：建議訂量 5,591 → 12,345 件）：爆升類（新起量／加速中／爆升）不再只用 30 日目標覆蓋，改按可調月數預留較長覆蓋；平穩類、其他模式、欄位與欄序零變動：

- **計算** — `transform_forecast()` 新增 `surge_cover_months`（預設 2.0 個月，範圍 0.5–6.0）；目標覆蓋量：平穩類＝ceil(月預估 ÷ 30.5 × `target_days`)，爆升類＝ceil(月預估 × `surge_cover_months`)；缺口／上限空間／建議訂量／狀態規則不變（`建議訂量＝min(缺口, 上限空間)`，爆升覆蓋大於上限月數時照樣標「建議訂貨（已封頂）」）。店舖覆蓋風險旗的「≤目標天數」亦按 SKU 類別：平穩類用目標覆蓋天數、爆升類用爆升目標覆蓋月數換算
- **UI** — 參數區第一排改三欄，新增「🔥 爆升目標覆蓋月數 (個月)」（0.5–6.0、step 0.25、預設 2.0）；參數摘要 caption 同步
- **文件** — Excel 說明表 ① 新增「爆升目標覆蓋月數」列、② 缺口與上限與店舖覆蓋條文更新；使用說明頁 Forecast 條目（概述與規則 6）、README（功能概述、Forecast 章節第 6 點）同步
- Update: `tests/test_forecast_review.py` 更新與新增（爆升預設 2 個月覆蓋、自訂月數、上限封頂仍生效、平穩類不變、覆蓋風險旗按類別天數、stats 照錄）；`tests/test_forecast_cen_file.py` CEN 實檔建議訂量回歸改為 ≥12,000 並列明 12,345；煙霧測試通過
- Validation: CEN 實檔（SKU 111143702001，爆升、位置 947）——月預估 6,646、目標覆蓋量 13,292、建議訂量 12,345（＝min(13,292−947, ceil(6,646×2)−947)），符合 Planner「訂購 12,000 或以上」要求；平穩類 SKU 目標覆蓋量不變
- Change: `version.py` → 1.42.0

## v1.41.0 (2026-09-10)

Safety Stock Review 與 Stock Checking 輸出新增首頁「說明」導讀工作表（與 Safety Stock x NetStock Review／Forecast Review 同格局）——只新增首頁說明，其餘工作表名稱、欄位、數值與排序零變動：

- **Safety Stock Review（6→7 工作表）** — `generate_excel_combined()` 尾加可選 `stats` 參數（`views/analyzer_page.py` 傳入本次 safety_mode／Overstock 與 OOS Rate／MTD／參考日期／銷量分類門檻），新增 `_write_combined_guide_sheet()`：① 本次執行參數（分類維度／計算模式／各 Nature 倍率／MTD／參考日期／銷量分類門檻）＋② 核心邏輯（Overstock Cap／OOS Floor／建議值與調整量／Turnday／只可增加 vs 可加可減／New SKU 保護／銷量帶與銷量存貨分類／最低 3 件保底）＋③ 工作表導讀＋④ 實用提示。工作表序：說明（預設開啟頁）／RAW／Shop Stock Status／By Shop／店舖問題 SKU／SUMMARY／Safety Stock 數據分析摘要
- **Stock Checking（4→5 工作表）** — `generate_excel_stock_checking()` 以既有 stats 產生 `_write_stock_checking_guide_sheet()`：① 分類維度／調貨門檻／D001 門檻／單向調貨方向／銷量分類門檻＋② 觸發條件、調入需求、可轉出與分配、分類維度、存貨偏重提示邏輯＋③ 工作表導讀＋④ 實用提示。工作表序：說明（預設開啟頁）／Summary／RAW／店舖問題 SKU／調貨分析摘要
- **通用 writer** — 新增 `_write_guide_sheet()`（版面與 `_write_hybrid_guide_sheet` 相同）供兩個新導讀表共用；hybrid／forecast 既有導讀表實作不動。無 stats 的直接呼叫照樣輸出導讀表（顯示預設值，向後相容）
- **文件** — README（兩模式輸出描述與 Excel 結構表）、使用說明頁（兩模式輸出條目）、本檔同步
- Update: `tests/test_transformer.py`／`tests/test_dimension_other_modes.py`／`tests/test_shop_issues.py`／`tests/test_stock_checking.py` 工作表契約更新為 7／5 表；`tests/test_transformer.py` 與 `tests/test_stock_checking.py` 各新增導讀表測試兩項（首位且為預設開啟頁、本次參數照錄、②③④ 區塊齊備、無 stats 相容路徑）；共 416 項測試與煙霧測試通過
- Validation: 實檔 `By SKUxShop_Stock Checking_03Sep2026.xlsx`（22,735 列）——兩模式輸出首頁皆為「說明」且為預設開啟頁，① 參數與呼叫參數一致（SC：門檻 14／100、銷量門檻 7／30／2；SSR：只可增加、30/40/50%、50/50/50%、MTD 15/30 日），其餘工作表（SC 4 表／SSR 6 表）名稱與內容零變動
- Change: `version.py` → 1.41.0

## v1.40.0 (2026-09-10)

Safety Stock Review 與 Safety Stock x NetStock Review 同步新增**建議值 Turnday**與**保底 3 件說明**——建議值、調整量、調貨數字與統計全部不變，只加顯示欄與建議方法文字：

- **建議值 Turnday** — 混合模式 RAW 與兩張 Review 主表新增「建議 Safety 設定值 Turnday」欄（`_HYBRID_SUGGEST_TURNDAY_COLUMN`，緊隨「建議 Safety 設定值」；主表欄序 28 → 29 欄、缺 RP Type 時 27 → 28 欄）：建議值 ÷ (P90D 月均 ÷ 30)，1 位小數，月均 0 或非建議列留空；與來源「Turnday (P90D Qty)」及 SSR 既有 `Recommend Safety Stock Turnday` 同一準則（混合模式月均為回補後 Effective 值）；Excel 兩張主表以 `0.0` 格式顯示，不會四捨五入成整數。SSR RAW 既有 `Recommend Safety Stock Turnday` 維持不變
- **SSR 保底偵測** — `_add_combined_recommendation_columns` 以未套 OOS 底線保底前的 `y_preclip` 重算 `combined_pre`／`recommend_pre`（「只可增加」模式再取 `max(現有設定, recommend_pre)`），新增內部欄 `_safety_floor3 = 最終建議值 == 3 且未保底前 < 3`；`y_values`（clip min=3）與既有輸出數值零變動；內部欄只供店舖問題 SKU 使用，Excel RAW 白名單天然過濾、Streamlit RAW 預覽同步過濾底線開頭欄
- **建議方法加註** — 兩模式的店舖問題 SKU 建議方法：所有「Safety 設定不足／過高」列附「建議周轉約 X 日」（月均 0 時略去，`_suggest_turnday_clause`）；受保底影響列另加註——SSR「為保障自動補貨，最低建議設定為 3 件（OOS 底線最低 3 件）」、Hybrid「為保障自動補貨，最低建議設定為 3 件（SAP MOQ：Safety 1–2 件難以補貨）」。Hybrid 保底於計算層一次判定（內部旗標 `_hybrid_safety_floor3 = over_mask & (eff_line > safety_line)`），店舖問題只讀旗標、不再由顯示欄反推，與 SSR `_safety_floor3` 同一模式；`_hybrid_raw_display_columns` 過濾底線開頭內部欄，RAW／主表不顯示；ND 退場列不加註
- **文件** — README（SSR 第 4 點與店舖問題／Excel 結構表、Hybrid 下調補底與建議值段、輸出與主表描述）、使用說明頁（兩模式條目與輸出描述）、結果頁 caption（SSR Rate 說明、SSR／Hybrid 店舖問題說明、Hybrid Review 基準）、混合模式 Excel「說明」表（核心邏輯與工作表導讀）同步
- Update: `tests/test_hybrid_mode.py` 主表欄數 27→28 與契約欄序更新＋新增 Turnday（含 Excel `0.0` 格式）／內部旗標不外露／保底建議方法測試；`tests/test_transformer.py` 新增 `_safety_floor3` 五項偵測、`Recommend Safety Stock Turnday` 不變與兩模式建議方法加註測試；`tests/test_shop_issues.py` 新增內部欄不寫入 Excel RAW 測試；共 412 項測試與煙霧測試通過
- Validation: 實檔 `By SKUxShop_Stock Checking_03Sep2026.xlsx`（22,735 列）——Hybrid 過高列 463 列中 152 列受保底影響（建議值 3 > 所需量 1–2），新欄數值、Excel 1 位小數格式與建議方法加註正確；SSR（allow_both、MTD 10 日）`_safety_floor3` 命中 3 列並只在該等列加註；兩模式 Excel 均可正常產生；SSR `_safety_floor3` 與 Hybrid `_hybrid_safety_floor3` 均不出現在 Excel RAW 或 Streamlit RAW 預覽

## v1.39.0 (2026-09-10)

Forecast Review 需求模型升級為 **v2（SKU 級加權混合＋趨勢外推）**，提升 SKU 級月需求預估準確度——其餘 11 個模式計算、欄位、欄序零變動；本模式位置／缺口／封頂／狀態／店舖覆蓋／Buyer 彙總規則不變：

- **計算（六項改造）** — ① **SKU 聚合後預估**：情境與爆升分類改以 SKU 聚合後計算，取消 v1「逐店 max 相加」（店舖趨勢相反時的高估來源）；② **加權混合取代 max**：標準情境＝月均基準 × 權重 ＋ M-1 折算後 × 權重 ＋ MTD 調整月化 × 權重（預設 0.4／0.3／0.3，自動正規化）；③ **趨勢外推增速**：樂觀情境＝max(M-1 折算後, MTD 調整月化) × (1 ＋ 衰減係數 × g)，g＝max(0, M-1 ÷ M-2 − 1) 設增速上限（預設 1.0 倍，0.2–3.0），樂觀不低於標準；④ **MTD 可信度加權**：MTD 調整月化＝按已過日數把 MTD 月化與月均基準混合（r＝MTD 日數 ÷ 當月日數），MTD 日期無效時退回 max(M-1, 月均基準) 並列 warning；⑤ **損失基準還原**：M-2／M-1／CM 期缺貨（該期庫存 ≤ 0）且 RF 的列，取該期實績與該店月均孰高（取代式、上限為月均不疊加），ND 列不還原；`Shop Stock Qty (M-2)／(M-1)` 為選填——實檔只有 `Shop Stock Qty (LM)`，M-1 期自動以 LM 代理（來源同時有 (M-1) 欄時優先），M-2 期缺欄則略過，均列 warning（避免引擎缺欄補 0 令 Is OOS 全真）；⑥ **新 SKU 開賣日折算**：最早 Launch Date 落在 M-2／M-1 時按期內有效日數折算整月規模（最少按 7 日計），落在本月時 MTD 月化以開賣後有效日數為分母；爆升分類輸入改用還原＋折算後數值
- **UI** — 參數區新增「⚙️ 進階模型設定 (v2 加權混合)」收合區：三項權重（0–1 step 0.05）與趨勢增速上限（0.2–3.0 step 0.1）；`fc_damp` 語意改為趨勢衰減係數；MTD caption 與參數摘要 caption 同步 v2 說明；`transform_forecast()` 新增 `w_p90d／w_m1／w_mtd／trend_cap／mtd_date` 關鍵字參數（全部帶預設，舊呼叫零影響）
- **契約新增** — 主表於「FC 樂觀情境」後新增 `FC MTD 調整月化`、`FC 趨勢增速` 兩欄（`FC M-2 合計`／`FC M-1 合計` 語意改為還原＋折算後月規模、`FC MTD 月化` 改用有效日數，欄名不變）；RAW 顯示欄新增 `FC M-2 還原值`、`FC M-1 還原值`、`FC MTD 還原月化`（三情境欄改為 SKU 級數值廣播，供稽核）；stats 新增 `model`／三權重／`trend_cap`／`mtd_date`／`launch_prorated_skus`／`restored_rows_m2/m1/cm`／`m2m1_stock_missing`／`m2_stock_missing`／`m1_stock_missing`／`m1_lm_proxy`
- **文件** — Excel 說明表（① 參數照錄加模型版本／權重／趨勢上限／還原列數／開賣折算；② 核心邏輯與 ④ 實用提示改寫 v2）、使用說明頁 Forecast 條目 9 點、README Forecast 章節與輸入檢核／Excel 結構表同步
- Update: `tests/test_forecast_review.py` 全面更新 v2 斷言並新增（SKU 聚合 vs 逐店 max、權重正規化與退回、MTD 可信度、趨勢上限與樂觀不低於標準、還原與缺 stock 欄守衛、LM 代理、ND 不還原、開賣折算含本月有效日數、契約欄位與 stats）；`tests/test_forecast_cen_file.py` 實檔回歸重跑更新；`tests/_smoke_pipeline.py` 通過
- Validation: 實檔對照（v1.38.0 → v1.39.0，同一輸入、UI 預設參數）——`By SKUxShop_26Aug2026.xlsx`（548 SKU）建議訂量同為 0 件；`By SKUxShop_CEN_09Sep2026.xlsx`（SKU 111143702001，爆升、D001 PO）建議訂量 3621 → 5591 件（+1970，主因 S2＝0 的新起量趨勢外推取上限 1.0 倍；可用「趨勢增速上限／衰減係數」下調），店舖覆蓋風險旗完全相同。此兩檔缺 `Shop Stock Qty (M-2)／(M-1)`：M-2 期還原未觸發、M-1 期自動以 LM 代理

## v1.38.0 (2026-09-09)

新增第 12 個分析模式 **Forecast Review（SKU 級建議訂貨量；第二維度防缺貨）**——現有 11 個模式計算、欄位、欄序零變動：

- **計算** — `transform_forecast()`：逐列月規模訊號（保守＝月均基準、標準＝max(月均, M-1)、樂觀＝max(MTD 月化 × 衰減係數 0.8, 月均, M-1)；MTD 無效退回 max(M-1, 月均)；缺 Shop Monthly 欄退回 P90D ÷ 90 × 30.5）→ SKU 級爆升分類（新起量／加速中／爆升用樂觀、平穩用標準）→ 缺貨還原（取代式：缺貨列取情境訊號與 MTD 實績孰高，重用 Stock Impact 引擎 Is OOS 欄，公式準則一致）→ 位置分流（Warehouse＝店存＋D001 Net＋D001 PO＋在途；Vendor＝店存＋Shop PO＋在途；在途欄實檔別名 `Shop Pending Receive (±7 days)` 相容）→ 缺口與上限封頂（建議訂量＝min(缺口, 上限空間)；全 ND 的 SKU 為 0）→ SKU 主表＋店舖覆蓋表（有訂量 SKU 每店可用日數與風險旗）＋Buyer 彙總＋stats
- **輸出** — `generate_excel_forecast()`：說明（首頁，參數照錄＋導讀）／Forecast 主表（建議訂量欄醒目底色）／店舖覆蓋／按 Buyer 彙總（分 D001 PO／Shop PO）／RAW（重排欄序，不顯示 Item_Shop 與 Value 金額欄）／Forecast 摘要（指標卡 8 項＋按 Buyer 表）共 6 個工作表
- **UI** — 模式清單、參數區（MTD 日期／目標覆蓋天數 30／上限月數 2.0／爆升倍數 1.5＋新起量基數 10／加速倍數 1.15／衰減係數 0.8／只顯示爆升 SKU 預設開）、結果 tabs（主表／店舖覆蓋／RAW）與下載鍵；本模式不做 Shop Nature 篩選與 Rate 設定
- **文件** — 使用說明頁 MODES 條目（用途＋8 點計算規則）、必要欄位檢核（本模式嚴格欄 6 項）、README（功能概述／Forecast 章節／Excel 結構表）、固定表頭（建議訂量、建議訂貨對象等）納入資料契約
- New: `tests/test_forecast_review.py`（情境訊號／爆升四類邊界／缺貨還原／位置分流／別名相容／缺欄守衛／封頂／全 ND／覆蓋表／Excel 六表與說明首頁）；`tests/test_forecast_cen_file.py`（CEN 實檔回歸：缺檔 skip；SKU 111143702001 判新起量、位置 947、對象 D001 PO）；`tests/_smoke_pipeline.py` 加 forecast 案例
- Change: `version.py` → 1.38.0

Safety Stock x NetStock Review 的分類引入 **Stock Checking** 與 **Safety Stock Review** 兩個模式（調貨與 Safety 建議計算一律不變，只加分類顯示）：

- **Stock Checking** — 參數區新增「🗂️ 分類維度」七選一（Shop Nature／RP Type／Shop Nature＋RP Type／OM／Shop Nature＋OM／銷量／銷量＋Shop Nature）與「📈 銷量存貨分類門檻」三項（缺貨線 7 日／積壓線 30 日／保底 2 件，與 hybrid 同一準則可調）。Summary 按所選維度分組（與 hybrid 同一 builder，nature 預設的 A–AC 契約欄序不變）；RAW 恆附「銷量帶」與「銷量存貨分類」顯示欄；「店舖問題 SKU」表末尾新增兩欄。調貨觸發、分配與數量**完全不隨維度改變**；存貨偏重提示門檻按維度切換（與 hybrid 同表）
- **Safety Stock Review** — 參數區新增同一組「🗂️ 分類維度」與門檻輸入。SUMMARY 工作表原 ①② 區塊下方新增 **③ Safety Qty Change 分類 × 分類維度交叉表**（列數／SKU 數／Safety Qty Change 合計，含總計列；總計列 SKU 數為全表不重複 SKU，與 ① 同一準則；非標準 Shop Nature 值如 Other 不佔分組欄、只計入合計）；RAW 恆附「銷量帶」與「銷量存貨分類」；「店舖問題 SKU」表末尾新增兩欄；結果頁新增「🧮 分類交叉表」tab（區塊 ③ 即時數據＋銷量 × 存貨分類分佈，後者母體為全部店舖×SKU 列）。Safety 建議值、倍率、MTD 月銷預估與退場建議**完全不變**；①② 表頭與 RAW 原有欄序不動
- **資料守衛** — 兩模式來源缺「Sold Qty (P90D)」時不輸出銷量兩欄並列 warning；缺「Shop Stock Qty (CM)」時只輸出銷量帶並列 warning；Safety Stock Review 缺「Shop Monthly Sold Qty (P90D)」時店舖周轉日數以 Sold Qty (P90D) ÷ 90 × 30.5 換算（與 Stock Checking 同一準則）並列 warning；OM 兩個維度缺「OM」欄或全欄空白時退回 Shop Nature（與 hybrid 同）
- New: `_attach_sales_classification_columns()`（兩模式共用的銷量帶／銷量存貨分類附加函數，hybrid 不經此函數）；`_build_combined_dimension_cross_tab()`（SUMMARY 區塊 ③，分組鍵與 hybrid 同一 `_hybrid_group_key_series`）；`_sales_threshold_inputs()`／`_DIMENSION_OPTIONS`（UI 共用）
- Change: `transform_stock_checking()` 新增 `dimension`／`sales_*` 參數，stats 記錄 `dimension`／`om_groups`／三項銷量門檻；`generate_excel_stock_checking()` 按 stats 維度寫 Summary；`transform_combined()` 新增 `sales_*` 參數；`generate_excel_combined()` 新增 `dimension`／`om_groups` 參數並寫區塊 ③；`_COMBINED_RAW_COLS` 於 Sold Qty (P90D) 後插入銷量兩欄
- Update: `tests/test_dimension_other_modes.py` 新增 14 項測試（預設契約不變、sales／om 維度分組、調貨計算零變動對照、店舖問題 SKU 兩欄、缺欄守衛、交叉表分組與總計、Excel 區塊 ③）；共 337 項測試通過

## v1.36.0 (2026-09-08)

Safety Stock x NetStock Review「積壓保底件數」預設值由 5 件下調為 **2 件**——低銷／零銷且庫存 2–4 件的店舖×SKU 列，預設門檻下即判為低銷積壓／零銷積壓（此前須達 5 件；庫存 0–1 件仍歸正常）。UI「🧱 積壓保底件數 (件)」預設顯示 2，仍可調 1–100；已明確輸入過參數的執行不受影響（僅無輸入時落到新預設）。**行為變更限銷量存貨分類及其統計**（分類欄、區塊⑤、銷量分類概況指標卡）——調貨 14 日線、Safety 基準天數及再平衡通道的守衛邏輯不變。

- Change: `_HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT` 5→2；`transform_hybrid()` 經 `_hybrid_sales_params()` 採用新預設（簽名不變，未傳值時落到新預設）；`build_hybrid_params()` 預設與 `hybrid_params_changed()` 舊快照補齊值同步 2；Excel「說明」表回退預設同步
- Change: 全站說明同步——README、使用說明頁（兩處）、結果頁側欄 caption 改「保底 2 件」
- Update: `tests/test_hybrid_sales.py` 參數快照相容測試改用新預設 2（`_PARAMS` 純函數測試夾具維持顯式 5 不變，屬固定輸入而非預設斷言）；其餘場景斷言不受影響；共 323 項測試與煙霧測試通過

## v1.35.1 (2026-09-08)

說明字眼優化為香港繁體書面語，避免大陸用語：Safety Stock x NetStock Review「說明」工作表全文、使用說明頁與 README 的相關描述、銷量帶分類說明圖——「回顯」→「列出／照錄」、「關注」→「留意」、「打開 Excel 預設停在此頁」→「開啟 Excel 時預設顯示本頁」、「速查提示」→「實用提示」、「邊界口徑」→「邊界準則」、「尾列／前列店舖」→「銷量最少／最高的店舖」、「由此頁入手」→「從這一頁著手」、「照此表」→「按此表進行」、「口徑」→「準則／定義」、「數據口徑」→「資料基準」、「運行」→「運作／執行」；另修正兩處既有文字（「逐列回顯 Safety 基準天數」→「逐列顯示」、「重點關注 Tourist 店舖」→「重點留意」）。僅文字變更，計算、欄位與版面零變動。

- Change: `_write_hybrid_guide_sheet()` 各區塊標題與導讀文字（③ 導讀標題改「先看哪一頁、應留意什麼」、欄首「建議留意」、④ 改「實用提示」）；`generate_excel_hybrid()` 與 `_write_hybrid_guide_sheet()` docstring 同步
- Change: `scripts/make_sales_band_chart.py` 判定條件表「說明」欄與備註用語，重新生成 `assets/sales_band_guide.png`
- Change: transformer.py／測試檔／圖表腳本的代碼註釋與 docstring 同步掃描（約 50 處「口徑／回顯／運行」等）——僅註釋文字，所有欄名、工作表名、警告訊息、UI 字串與計算邏輯零變動，323 項測試與煙霧測試全數通過驗證
- Change: README（9 工作表段落、「說明」列、Review 基準段）、使用說明頁（輸出 9 工作表描述、Review 基準、圖片 caption）與結果頁 Overstock 模式 caption（「重點留意」）
- Update: `tests/test_hybrid_mode.py` 說明表測試斷言同步新標題；共 323 項測試通過

## v1.35.0 (2026-09-08)

Safety Stock x NetStock Review 輸出 Excel 由 8 個工作表擴為 **9 個工作表**，新增首頁「說明」導讀表——列出本次執行參數（分類維度／調貨門檻／D001 門檻／Safety 基準周轉天數／雙向調貨／ND 優先轉出／銷量分類門檻／銷量再平衡／參考日期）、講解核心邏輯（調貨段 14 日線、Review 段 Safety 基準、銷量帶與銷量存貨分類、Past 90 Days 0 Sales 轉 ND），並逐頁說明各工作表的內容與用家應留意的部分（含實用提示）。開啟 Excel 時預設顯示「說明」頁。**非破壞性**——原 8 個工作表的欄位、數值與排序零變動，僅新增說明頁；使用說明頁另於本模式收合區塊加入「銷量帶分類說明圖」（高銷／中銷／低銷／零銷判定與例子，口徑與說明表一致）。

- New: `_write_hybrid_guide_sheet()`——「說明」工作表撰寫（① 本次執行參數列出：由 `stats` 還原分類維度／門檻／基準天數／開關狀態；② 核心邏輯五點；③ 工作表導讀八列（工作表／內容／建議留意）；④ 實用提示四點；含換行高度估算，全文字面語繁體中文）；`generate_excel_hybrid()` 接入（`wb.active = 0` 預設停於說明頁）
- New: 使用說明頁「🔀 Safety Stock x NetStock Review」收合區塊新增「🖼️ 銷量帶分類說明圖」子區塊（`assets/sales_band_guide.png`，由 `scripts/make_sales_band_chart.py` 生成，規則口徑與 `_hybrid_sales_bands()` 一致）；`MODES` 元組支援第 4 位可選圖片路徑
- Change: 全站說明同步——README／使用說明頁輸出工作表描述 8→9（含首頁「說明」）、Excel 輸出結構表加「說明」列
- Update: `tests/test_hybrid_mode.py` 三處 `sheetnames` 斷言前置「說明」，新增 `test_guide_sheet_first_with_params_echo`（說明表為首位且為開啟預設頁、參數按 stats 還原列出、導讀與實用提示區塊齊備）；共 323 項測試通過

## v1.34.0 (2026-09-08)

Safety Stock x NetStock Review 分類維度由六選一擴為**七選一**，新增「以銷量＋Shop Nature分類」（`sales_nature`）——Summary 與 Review 摘要交叉表改按 Nature×銷量帶 12 組（Tourist-高銷／Tourist-中銷／…／Non Tourist-零銷，Nature 外層固定順序、帶內層固定順序）分欄呈現。**非破壞性**——計算與預設完全相同（需求方 Tourist-RF，池級歸零與同 Nature 守衛照舊；TurnDay 池與 Safety 基準天數恆按 Shop Nature），銷量帶口徑與「以銷量分類」相同（常開產出欄，分帶結果隨本次上傳資料的篩選範圍而變）；舊六維度輸出欄位與數值零變動；缺 RP Type／OM 欄時不退回（銷量帶分組不依賴兩者）。

- New: 分類維度第七選項 `sales_nature`（以銷量＋Shop Nature分類）——`_HYBRID_DIMENSIONS`／`_HYBRID_DIMENSION_LABELS`（「銷量＋Shop Nature」）／新常數 `_HYBRID_SALES_NATURE_GROUPS`（3 Nature×4 帶＝12 組）；`_hybrid_dimension_groups()`／`_hybrid_group_key_series()`／`_build_stock_checking_summary()` 支援合併分組（每列鍵值＝Shop Nature-銷量帶；銷量帶欄缺失時顯式退回 Shop Nature 鍵，正常輸入不會觸發）；Summary 每組各一欄「由{Nature-帶} 店舖預計調出數量」；存貨偏重門檻 sales_nature 為 ≥12% 且差距 ≥8 個百分點（12 組，與 nature_om 同門檻）
- New: 結果頁參數區「🗂️ 分類維度」radio 加「🧮 以銷量＋Shop Nature分類」＋help 文字與維度 caption 說明；存貨偏重門檻完整對照 caption 加 sales_nature 門檻
- Change: 全站說明同步——README（分類維度七選一、銷量＋Shop Nature 維度規則、輸出工作表描述與門檻對照）、使用說明頁（分類維度 ①–⑦ 與輸出 8 工作表描述）
- Update: `tests/test_hybrid_sales.py` 新增 sales_nature 維度測試區（註冊與門檻、Summary／交叉表分組欄位與分組加總對帳、逐列分組鍵值、缺銷量帶欄退回 Shop Nature 鍵、計算與預設零變動、Excel Summary 群組標籤與 Review 摘要交叉表標題）；共 324 項測試通過

## v1.33.0 (2026-09-08)

Safety Stock x NetStock Review 新增「以銷量分類」：RAW／主表恆附**銷量帶**與**銷量存貨分類**兩個顯示欄（同 SKU 內按 Sold Qty (P90D) 平均排名分高銷／中銷／低銷／零銷四帶；以店舖周轉日數與缺貨線／積壓線／保底件數三條可調門檻分類高銷缺貨／低銷積壓／零銷積壓／正常），分類維度由五選一擴為**六選一**（新增「以銷量分類」），並新增預設關閉的「⚖️ 啟用銷量再平衡」開關——高銷缺貨的 RF 店舖列即使所屬 Nature 池不缺貨亦可加入調貨需求方、積壓列經既有轉出判定提供來源。**非破壞性**——再平衡開關未勾選時調貨欄位與數值與 v1.32.0 完全一致（僅新增兩個恆輸出的銷量顯示欄，主表 26→28 欄）；分類維度舊五選項計算零變動；銷量分類與調貨 14 日線及 Safety 基準天數互相獨立。

- New: 銷量分類常數與計算函數——`_HYBRID_SALES_BANDS`／`_HYBRID_SALES_CLASS_ORDER`、`_hybrid_sales_bands()`（同 SKU 有銷列平均排名分帶，有銷列 < 4 不產生高銷／低銷避免小樣本假區分，並列同值同帶）、`_hybrid_sales_classification()`（店舖 TurnDay = 庫存 ÷ 生效月銷 × 30.5；缺貨用「低於」、積壓用「不少於」；零銷有存未達保底歸正常，仍由 Past 90 Days 0 Sales 轉 ND 提示涵蓋）、`_hybrid_sales_params()`（缺貨線預設 7 日可調 1–14、積壓線預設 30 日可調 15–90、保底預設 5 件可調 1–100；非整數拒絕、範圍外箝制列 warning，風格同 `_hybrid_safety_days`）
- New: `transform_hybrid()` 新增 `sales_rebalance`／`sales_oos_days`／`sales_overstock_days`／`sales_overstock_min_units` 關鍵字參數（全部帶預設值，舊呼叫零影響）；銷量帶／銷量存貨分類兩欄恆寫入 RAW 並加入「調貨 Review Safety Stock」主表（`_HYBRID_DIAG_COLUMNS` 26→28 欄，置於 `Shop Monthly Sold Qty (P90D)` 之後）與 RAW 顯示欄序
- New: **銷量再平衡通道**（`sales_rebalance=True`）——需求方在原判定外**增列**高銷缺貨 RF 列：豁免所屬 Nature 池加總 TurnDay 門檻，仍須補到 14 日需求 > 0、D001 < 門檻、同 SKU 有可轉出量；跟隨單向／雙向框架（單向需求仍限 Tourist、轉出池仍限 Mix／Non Tourist）；供應方轉出量公式與池級歸零不變，需求擴大後健康池內積壓列經既有 donor 判定自動入事件表；自我調貨／同 Nature／同OM 守衛與 ND 不作需求方全部保留；stats 新增 `sales_rebalance`／三個門檻／`sales_oos_rows`／`sales_oos_skus`／`sales_overstock_rows`／`sales_overstock_units`／`sales_need_rows`（僅本通道新增需求列數），`_hybrid_stats_from_raw()` 以同口徑補算四個分類統計（開關狀態無法由 RAW 反推，回退路徑不列）
- New: 分類維度第六選項 `sales`（以銷量分類）——`_HYBRID_DIMENSIONS`／`_HYBRID_DIMENSION_LABELS`／`_hybrid_dimension_groups()`／`_hybrid_group_key_series()`／`_build_stock_checking_summary()` 支援銷量帶分組；存貨偏重門檻 sales 為 ≥30% 且差距 ≥15 個百分點；計算與預設完全相同（僅分組顯示不同）；新區塊 `_build_hybrid_sales_summary()`——「銷量 × 存貨分類交叉表」（母體為**全部店舖×SKU 列**，有別於 ①–④ 的事件列母體；各分類 × Shop Nature 列數、總計列數／SKU 數／店舖數、庫存與 P90D 銷量合計，含總計列）掛入「Review 摘要」工作表（⑤，恆寫入——無調貨事件時 ①–④ 顯示「無符合資料（①–④ 統計區塊以調貨事件列為母體）」而 ⑤ 照常輸出）與 Streamlit「Review 摘要」tab
- New: 指標卡末尾另加「銷量分類概況」一排（高銷缺貨列數／高銷缺貨 SKU 數／積壓列數／積壓庫存件數，僅 `sales_rebalance=True` 時，無第 5 排時該排為第 5 排；`_write_metric_cards()` 新增 `row6_metrics`，Review 摘要 table_start 改按排數動態計算 4×排數＋4，舊排版面零變動）；結果頁參數區新增「⚖️ 啟用銷量再平衡」核選（key `hy_sales_reb`）＋缺貨線／積壓線／保底件數三個數值輸入＋開啟時 caption 說明；分類維度 radio 加「📈 以銷量分類」；`build_hybrid_params()` 納入新開關與三參數，`hybrid_params_changed()` 舊快照補齊預設值（向後相容）
- Change: 全站說明同步——README（分類維度六選一、銷量分類與再平衡規則、輸出欄位描述）、使用說明頁（模式說明與核心計算規則）、結果頁模式說明 caption、存貨偏重門檻完整對照 caption 加 sales 門檻
- Update: 新增 `tests/test_hybrid_sales.py` ×25（銷量帶分帶規則與小樣本守衛、分類邊界與保底件數、參數正規化、再平衡通道單向／雙向／ND／池級歸零守衛、sales 維度 Summary／交叉表／門檻、區塊⑤版面與無事件時輸出、銷量分類概況指標卡排、params 向後相容）；`tests/test_hybrid_mode.py` 主表欄數斷言 25→27／26→28 更新、①–④ 空母體提示與區塊⑤恆輸出斷言更新；`tests/_smoke_pipeline.py` 加銷量再平衡＋sales 維度案例；共 317 項測試通過

## v1.32.0 (2026-09-07)

Safety Stock x NetStock Review OM 正規化：空白 OM 自成「空白」群組，OM 大小寫不敏感。RAW「OM」欄空白值改顯示「空白」（舊版顯示「(未填OM)」），大小寫變體合併為一組（顯示沿用首見原值）；舊維度計算零變動。

- New: 新增 `_HYBRID_OM_BLANK_LABEL`（「空白」）與 `_normalize_hybrid_om()`（去空格、空白成組、大小寫不敏感、顯示沿用首見原值）；同OM調貨比對改用小寫鍵（Ivy＝ivy 跨大小寫可互調）；`_hybrid_om_groups_from_values()` 等佔位字串統一改用常數
- Change: om／nature_om 退回條件改按來源是否全空判斷（缺欄或全欄空白才退回），真實 OM 名恰為「空白」時不再誤退回；部分空白只列一次歸組 warning（全欄空白時由退回 warning 涵蓋，不再重複）
- Fix: Streamlit 存貨偏重高亮改由欄位反推群組名（不再以正則解析提示文字，群組名含全形括號時仍可正確高亮，與 Excel 同步）
- Update: 新增第 22 節測試 ×4（正規化規則、空白成組不退回、大小寫合併與跨大小寫同OM調貨、保留字不誤退回）＋既有佔位斷言更新；README／使用說明頁同步

## v1.31.1 (2026-09-07)

Safety Stock x NetStock Review 參數區新增存貨偏重提示門檻說明（隨分類維度即時切換＋完整對照），避免日後忘記各維度門檻。

- New: 結果頁參數區分類維度下方新增「📦 存貨偏重提示門檻」caption——前半為目前所選維度的門檻（`_hybrid_skew_hint_text()`），後半為五個維度的完整對照；計算邏輯與輸出零變動

## v1.31.0 (2026-09-07)

Safety Stock x NetStock Review 分類維度由三選一擴為五選一，新增「以 OM 分類」（`om`）與「以 Shop Nature＋OM 分類」（`nature_om`）。**非破壞性**——兩個新維度計算與預設完全相同（需求方 Tourist-RF，池級歸零與同 Nature 守衛照舊；TurnDay 池與 Safety 基準天數恆按 Shop Nature），僅 Summary 與 Review 摘要交叉表改按 OM 或 Nature×OM 動態分組；舊維度輸出欄位與數值零變動。

- New: `_HYBRID_DIMENSIONS` 新增 `om`／`nature_om`，`_HYBRID_DIMENSION_LABELS` 新增 `om: OM`／`nature_om: Shop Nature＋OM`；新增 `_hybrid_om_groups_from_values()`（OM 欄去除前後空格、空白歸入「(未填OM)」、按字串排序）、`_hybrid_skew_thresholds()`／`_hybrid_skew_hint_text()`（存貨偏重門檻按維度切換：nature／rp／both 沿用 40%／20pp，om 用 25%／12pp，nature_om 用 12%／8pp）；`_hybrid_dimension_groups()` 新增 `om_groups` 參數（om 回傳動態名單，nature_om 回傳完整笛卡兒積 Nature 外層×OM 內層）
- New: `_hybrid_group_key_series()`、`_hybrid_diag_summary_columns()`、`_build_hybrid_diag_summary()`、`_stock_checking_summary_columns()`、`_build_stock_checking_summary()`、`_write_stock_checking_summary_sheet()` 新增 `om_groups` 參數（未提供時由 raw 即時推導；寫入層另由 Summary 欄位反推 `_hybrid_om_groups_from_summary_columns()`）；`transform_hybrid()` stats 新增 `om_groups`（排序後名單），`generate_excel_hybrid()` 由 stats 還原、缺失時由 raw 推導；`_hybrid_stats_from_raw()` 同步補算
- Change: 來源缺「RP Type」欄時僅 rp／both 維度退回 nature（om／nature_om 分組不依賴 RP Type，不退回）；來源缺「OM」欄或全欄空白時 om／nature_om 退回 nature 並列 warning；非法維度值維持退回 nature
- New: 結果頁參數區「🗂️ 分類維度」擴為五選一（預設維持 Shop Nature，新選項置後）＋ OM 維度 caption 說明；存貨偏重提示 caption 改按所選維度顯示門檻；`build_hybrid_params()` 無需改簽名（dimension 為字串透傳，過期偵測自動涵蓋新值）
- Update: 新增 `tests/test_hybrid_mode.py` 第 21 節 OM 維度測試 ×11（正規化與動態分組、OM 名單規則、門檻與提示文字、om／nature_om 與 nature 數值一致性、笛卡兒積欄位、缺 OM 欄與全空白退回、缺 RP 欄不退回、新門檻觸發、Excel 版面與回退重建）；共 288 項測試通過；README／使用說明頁同步

## v1.30.0 (2026-09-07)

Safety Stock x NetStock Review 新增「ND 優先轉出」開關（預設關閉）：同一 Shop Nature 池內，RP Type＝ND（不可補貨）的來源店先於 RF 店轉出。**非破壞性**——未勾選時輸出欄位與數值與 v1.29.0 完全一致。

- New: `_hybrid_allocate_transfers()` 新增 `nd_priority` 參數（bool 陣列，True＝該列為 ND 來源）——池內改依 ND 列先於 RF 列取用（池 dict 建立時以 `_nd_first()` 前置，dict 保序故內層取用即依此順序），池間順序仍為 Non Tourist → Mix → Tourist（雙向時才含 Tourist），展開為 NT-ND → NT-RF → Mix-ND → Mix-RF → Tourist-ND → Tourist-RF 六段；ND／RF 兩段各自維持來源檔列序（不按可轉出貨量重排）；三道守衛（自我調貨／需求 Nature 自身除外／同OM）與需求列「量大→小」排序全部不變
- New: `transform_hybrid()` 新增 `nd_priority: bool = False` 關鍵字參數（置於 `dimension` 之後，全部呼叫端為關鍵字傳故位置相容）；來源旗標 `_src_nd = ~is_rf`（ND 口徑＝正規化後非 RF，含無法辨識而歸入 ND 的列），同時套用於不限OM與同OM兩次分配；缺「RP Type」欄時開關自動失效並列 warning；轉出資格一律不放寬（池級歸零、逐列 14 日超額、零銷售有貨列全數可轉出均照舊），ND 列仍不作調貨需求方
- New: stats 新增 `nd_priority`（UI 請求狀態）、`nd_transfer`／`nd_transfer_om`（RP Type＝ND 來源列的轉出量合計）；`_hybrid_stats_from_raw()` 以同口徑補算兩個轉出量（`nd_priority` 無法由 RAW 反推，故回退路徑不列）
- New: `_hybrid_dashboard_metrics()` 第 5 排改為「轉出來源對照」——雙向時含 Tourist 轉出量兩卡，`nd_priority` 為 True 且 ND 有實際轉出時另加「ND 來源轉出量」／「ND 來源轉出量 (同OM)」兩卡（該排 2–4 卡）；排數上限仍為 5，`_write_metric_cards()` 與 `table_start`（20／24）邏輯零變動；ND 卡以開關狀態為前提，故 RAW 回退路徑不顯示（維持 `_hybrid_dashboard_metrics(raw, stats) == _hybrid_dashboard_metrics(raw, None)` 對現行預設情境成立）
- New: 結果頁參數區新增「🥇 ND 優先轉出」核選（預設關閉，key `hy_nd_priority`）＋開啟時的 caption 說明六段順序與「正常一店×一SKU 資料下池級合計不變、Safety Review 與建議調整量不變」；`build_hybrid_params()` 新增末位 `nd_priority` 參數並寫入快照，`hybrid_params_changed()` 舊快照補齊由只補 `ref_date` 改為同時補 `nd_priority`（避免 session 內誤報過期）
- Change（**設計要點**）: 因 `donor_mask` 只取決於「可轉出貨量 > 0」（轉出量恆 ≤ 可轉出量），轉出列母體與分配順序無關——本開關只改變 `轉出量`／`調貨來源`／`事件類型`／`調貨後庫存`／`調貨後 TurnDay`（含同OM變體）與店舖問題表的涉及來源店舖計數，**`Safety Review`、`建議 Safety 設定值`、`Safety 建議調整量`、①②③④ 統計與交叉表逐列不變**；各 Nature 轉出合計與調入總量在正常一店×一SKU 一列的資料下不變（若同一 Site Code 同時出現在需求與來源端——「Site Code × SKU」重複列異常，系統會列 warning——自我調貨守衛會令池內取用順序影響合計與缺口）
- Change: Stock Checking、Safety Stock Review 與 Overstock Review 輸出零變動（Stock Checking 的分配迴圈為獨立實作，且其輸入契約不要求 `RP Type`，本輪不加開關）；ND 庫存仍計入 Shop Nature 池的加總 TurnDay（有貨可調／存貨偏重判定維持現行口徑）
- Update: 新增 `tests/test_hybrid_mode.py` 第 20 節 ND 優先轉出測試 ×14（關閉＝現行契約、池內 ND 先、不跨池搶 ND、Safety 欄與池級合計不變、事件標籤與調貨後庫存變動、缺 RP Type 欄退化、正規化 ND 列入優先、rp 維度適用、指標卡第 5 排、Excel 版面第 19／23 列、`_hybrid_allocate_transfers` 池內與 Tourist 池單元測試）；`tests/test_analyzer_helpers.py` 新增 `nd_priority` 快照與舊向後相容測試 ×1；共 277 項測試通過；README／使用說明頁／結果頁 caption 同步

## v1.29.0 (2026-09-07)

Safety Stock x NetStock Review「Safety 設定過高」列的下調建議補底 3 件（SAP MOQ：Safety 1–2 件難以補貨，I14 原檔無 MOQ 欄）。

- New: `transform_hybrid()` 過高列改以**生效基準**判定與給建議——所需量 ≥ 1 且現有設定 ≥ 3 件者生效基準 = max(所需量, 3)（補底不高於現值：現有 3 件而所需 1–2 件者補底後相等，改判「設定正常—過剩非設定因素」，不出現調整量 0 的假動作列）；現有設定本身只有 1–2 件者維持原所需量（不強制上調到 3）；所需量 = 0（P90D 零銷售）的歸零建議屬退場，不受保底影響；「Safety 設定不足」列屬 TurnDay 驅動上調，一律照原所需量（含上調至 1–2 件）
- Change: 新增常數 `_HYBRID_SAFETY_MIN_KEEP = 3`；「Safety 周轉所需量」欄維持原所需量作稽核口徑，保底只體現在「建議 Safety 設定值／Safety 建議調整量」；stats（under/over/normal 列數與合計）、① 交叉表、② 調整方向分類、③ SKU 級調整明細、④ Buyer 統計、店舖問題 SKU 建議文字與指標卡說明均由 RAW 欄／新 mask 彙算自動跟隨；Safety Stock Review、Stock Checking 與 Overstock Review 輸出零變動（SSR 下調建議原已經 Overstock 上限 X 保底 3 件，維持現行「計算結果最低 3 件」口徑；Stock Checking 無 Safety 建議欄）
- Update: 新增 `tests/test_hybrid_mode.py` 第 19 節保底測試 ×6（補底至 3／補底後相等改判正常／現有 1–2 件保留原建議／上調不受保底／列集合與合計對帳／②③ 統計一致性）；`test_no_sale_donor_suggests_zero` 加註歸零不受保底；共 263 項測試通過；README／使用說明頁／結果頁 caption 同步

## v1.28.0 (2026-09-07)

「Adj. Safety Stock」於所有報表與頁面統一顯示為「Safety Stock (現時)」，避免誤會為系統建議值。

- Change: 新增名稱契約常數 `_ADJ_SAFETY_SOURCE_COL`／`_ADJ_SAFETY_DISPLAY_COL` 與 `_display_safety_header()`／`_standardize_safety_column()`（transformer 頂部）——來源檔案欄名 `Adj. Safety Stock` 為內部正規欄名（所有運算與 dataframe 讀取沿用），使用者可見輸出（Excel 表頭／Streamlit 表格／警告文字）一律顯示 `Safety Stock (現時)`；`Safety Stock (現時) ＝ 來源檔案的 Adj. Safety Stock` 語意固定
- New: 輸入別名相容——`_clean_dataframe()` 與 `_canonicalize_hybrid_columns()` 入口先正規化：上傳檔只有「Safety Stock (現時)」時自動改回來源名運算，兩名並存時保留來源名；`_resolve_column_name()` 支援雙名互認（缺欄報錯訊息亦用顯示名）
- Update: 表頭顯示名套用至 `_write_raw_sheet`（全部模式 RAW）、`_write_hybrid_diagnosis_sheet`（調貨 Review 主表）、`_write_shop_issue_sheet`（店舖問題 SKU）；`views/analyzer_page.py` 各 RAW／主表／店舖問題預覽以 `rename(columns=_display_safety_header)` 顯示；缺少可選欄位／空白非數值等 warning 改用顯示名
- Update: README／使用說明頁／側欄檢核標準同步標明「Safety Stock (現時) ＝ 來源檔案的 Adj. Safety Stock（並非系統建議值；系統建議值為『建議 Safety 設定值』欄）」；`tests/test_hybrid_mode.py` 空白 warning 斷言改查顯示名；共 257 項測試通過

## v1.27.0 (2026-09-05)

New SKU 判定改以 MTD 截止日期為基準（Safety Stock Review 與 Safety Stock x NetStock Review 同步）。

- Change: Safety Stock Review 沿用既有「📅 MTD 日期」作為新品保護參考日期（`transform_combined()`／`_add_combined_recommendation_columns()` 新增 `ref_date` 參數；預設今天，向後相容）；混合模式新增「📅 參考日期」輸入（預設昨日，`transform_hybrid()`／`_hybrid_p90d_zero_sales_mask()`／`_build_hybrid_shop_issues()` 新增 `ref_date` 參數，`stats["ref_date"]` 回顯，`build_hybrid_params()` 納入過期偵測；`generate_excel_hybrid()` 由 stats 還原）
- Update: 新增 `_normalize_ref_date()`（None 退回今天；date／datetime／Timestamp／字串皆可；非法值報錯）；新增測試 ×6（combined 邊界位移與非法值、hybrid 遮罩位移／stats 回顯／問題表、params 過期偵測與舊快照相容）；共 257 項測試通過；README／使用說明頁同步

## v1.26.0 (2026-09-05)

Safety Stock x NetStock Review 店舖問題表新增 Past 90 Days 0 Sales 轉 ND 提示。

- New: `_build_hybrid_shop_issues()` 另收零銷售轉 ND 候選（M-2／M-1／CM-MTD／P90D 皆零銷售且有庫存，LM 欄存在時須雙＞0；上市 90 天內新品、需要調貨列與 ND 列除外；重疊於 Safety 不足／過高列時保留原問題類型並加註，否則以「ND 退場」收錄，每店×SKU 最多一列）；`transform_hybrid()` 缺銷售欄與候選列數列 warning（不改 7 元組簽名與主表欄序）
- Update: 新增 `_hybrid_p90d_zero_sales_mask()`（NaN 視為 0、負數視為 ≤0，重用 `_parse_launch_dates` 新品保護）；新增 `tests/test_hybrid_p90d_nd.py`（×6：四欄口徑、LM／NaN／負數、缺欄 warning、新品／ND／需求排除、ND 單列、重疊加註不重複計列）；`tests/test_hybrid_mode.py` BASE 補 M-2／M-1 銷售欄（維持零 warning 口徑）；共 251 項測試通過；README／使用說明頁／結果頁 caption 同步

## v1.25.1 (2026-09-05)

店舖問題 SKU 顯示 Supply Source 與 D001 Net Stock Qty (CM)，缺口跟進按供貨來源分支。

- New: Stock Checking 與 Hybrid 店舖問題表新增「Supply Source」與「D001 Net Stock Qty (CM)」欄（置於店舖庫存之前）；D001 數量取與觸發判定一致的實際採用值（Hybrid 用逐列 Effective 值）
- Change: 調入缺口的跟進行動不再一律寫追蹤 D001 補貨 — Warehouse＋D001 有貨才由 D001 補貨；Warehouse＋D001 無貨寫 D001缺貨；Vendor 貨不經 D001 改為向供應商追貨（Vendor 由供應商直送店舖，D001 有無貨與其無關）
- Update: 新增 `_d001_available_qty()`／`_is_warehouse_supply()`／`_d001_gap_advice()` 共用分支；`tests/test_shop_issues.py` 新增 Warehouse／Vendor 分支測試（×1）；共 245 項測試通過；README／使用說明頁同步

## v1.25.0 (2026-09-05)

使用說明頁新增「圖解操作流程」（實際畫面擷圖：先選模式，再上傳檔案）。

- New: `views/usage_page.py` 新增「🖼️ 圖解操作流程」區塊（`st.image` ×2：步驟 1 選擇分析模式、步驟 2 拖曳 By SKUxShop Excel 至上傳區域），系統操作流程同步改為先選模式再上傳（與實際 UI 順序一致）
- New: 新增 `assets/guide/` 實際擷圖（`01_mode_select_annotated.png`／`02_upload_annotated.png` 紅框＋繁體中文標籤）與 `scripts/annotate_guide.py` 標註腳本（Pillow＋微軟正黑體，重跑即可更新標註）
- Update: 共 244 項測試通過；README／使用說明頁同步

## v1.24.1 (2026-09-05)

店舖問題 SKU 的建議方法不再重複列出調貨來源店號，只計涉及來源店舖數量（店號留給「調貨來源 (Site Code)」／「調貨來源 (同OM)」欄）。

- Change: Stock Checking 與 Hybrid 店舖問題表的建議方法改為「涉及 N 間來源店舖」，並指引用家查閱調貨來源欄；新增 `_count_transfer_sources()`（「HB30:2; HB49:3」計 2 間，空白計 0）
- Update: `tests/test_shop_issues.py` 新增去重複測試（×1：店號不出現在建議方法；Safety 表同步斷言）；共 244 項測試通過

## v1.24.0 (2026-09-05)

Stock Checking、Safety Stock Review、Safety Stock x NetStock Review 各新增「店舖問題 SKU」分析（每間店舖需行動列：問題＋建議方法）。

- New: 三模式各加一個「店舖問題 SKU」衍生表（只收需行動列，按店舖分組，店內按嚴重度排序；問題說明與建議方法為數量＋行動指引）——Stock Checking（需要調入／可轉出供應，缺口在同一列加註）、Safety Stock Review（Safety 需增加／減少、ND 退場；New SKU 標記不收錄）、Hybrid（只收 Safety 設定不足／過高，設定正常列排除；主表以不限OM為準，另附三個同OM對照欄）
- New: `transformer.py` 新增 `_build_stock_checking_shop_issues()`／`_build_combined_shop_issues()`／`_build_hybrid_shop_issues()` 與三組欄序常數、共用 `_write_shop_issue_sheet()`（表頭、凍結、篩選、隔列底紋與 Review 主表同式；空表寫「無符合資料」）；`generate_excel_stock_checking()`／`generate_excel_combined()`／`generate_excel_hybrid()` 各加一個「店舖問題 SKU」工作表（Hybrid 置於兩個 Review 主表之後、Review 摘要之前，8 表；另兩模式置於 By Shop／Summary 之後、分析摘要之前）；現有計算、固定表頭與欄序零變動
- New: Streamlit 三模式結果頁各加「🏪 店舖問題 SKU」分頁（即時由 raw 彙算，不新增持久化大表；空表顯示「無符合資料」）
- Update: 新增 `tests/test_shop_issues.py`（×10：只收行動列、數量對帳、按店排序、缺口加註、空輸入、Excel 工作表契約）；既有 Excel 契約同步（Stock Checking 4 表、Safety 6 表、Hybrid 8 表）；共 242 項測試通過；README／使用說明頁同步

## v1.23.0 (2026-09-05)

Summary 每個分類加入涉及店舖數量統計（三種分類維度同步，Stock Checking 亦同步）。

- Change（**破壞性**）: `_build_stock_checking_summary()` 每組加總區新增「涉及店舖數」欄（置於該組 TurnDay 之後；同 SKU 同組 Site Code 不重複計數，空白 Site Code 不計，與加總同母體）——nature 加 3 欄（29 欄，A–AC）、rp 加 2 欄、both 加 6 欄；`_stock_checking_summary_columns()`／`_STOCK_CHECKING_SUMMARY_COLUMNS`／`_write_stock_checking_summary_sheet()` 同步（加總區由每組 3 欄改為 4 欄，佔比／提示／調出欄位自動後移；TurnDay 與佔比活公式不受影響；雙向 Tourist 欄改為 AD）
- Update: Excel 第 5 列按現行格式輸出簡短欄名「涉及店舖數」（各組重複）；第 4 列各分組合併改為 4 欄；Streamlit 結果頁 Summary 標題與使用說明頁同步；README／使用說明頁同步
- Update: `tests/test_stock_checking.py` 同步（店舖數值、空白排除、29 欄契約、欄位位置、橘底欄號）＋ `tests/test_hybrid_mode.py` 同步（三維度欄位切換、Excel 欄號、等價對帳）；共 232 項測試通過；README／使用說明頁同步

## v1.22.0 (2026-09-05)

簡易調貨明細新增 Target／Supply RP Type 欄並調整欄序。

- Update: 欄序改為 12 欄 `Brand / SKU / SKU Desc / Target Site Code(接收店舖) / Target Shop Name / Target RP Type / Target OM / 調貨數量 / Supply Site Code(調貨來源) / Supply Shop Name / Supply RP Type / Supply OM`——RP Type 緊接對應 Shop Name 之後；調貨數量移到 Supply Site Code(調貨來源) 前，分隔 Target 與 Supply 兩組欄位（Streamlit tab 與 Excel 兩工作表同步）
- Update: `_build_hybrid_transfer_detail()` 新增 Site Code→RP Type 查找表（與 Shop Name／OM 同口徑，來源店查不到留空；接收店取自身列值），`_HYBRID_TRANSFER_DETAIL_COLUMNS` 契約同步
- Update: `tests/test_hybrid_mode.py` 同步（欄序契約、ND 來源店 RP Type 帶出、缺 RP Type 欄留空、Excel 表頭／自動篩選 A1:L／調貨數量第 8 欄）；README／使用說明頁同步

## v1.21.0 (2026-09-05)

Safety Stock x NetStock Review Buyer 合併表補回貨量與佔比欄。

- Fix: ④ Buyer 統計合併表補回「調入需求量合計」（各 Buyer 名下需調貨 SKU 的調入需求量列合計，取整，與指標卡總需求對帳）與「需調貨 SKU 佔比」／「需調整 Safety SKU 佔比」（0.0%，總計列 100%）；欄位為 Buyer／需調貨 SKU 數／需調貨 SKU 佔比／調入需求量合計／需調整 Safety SKU 數／需調整 Safety SKU 佔比／Safety 建議調整量合計＋總計列
- Update: 新增 `_hybrid_buyer_combined_detail(raw)`（同 SKU 全表首個非空 Buyer 歸屬，調入需求量與 Safety 調整量同步合計；舊 `_hybrid_buyer_combined_stats` 保留相容）；Excel 與 Streamlit 合併表同步七欄；Buyer 統計跟隨現行分類維度與調貨結果
- Update: `tests/test_hybrid_buyer_stats.py` 同步（×9，含貨量對帳與七欄位置／總計）；使用說明頁同步

## v1.20.0 (2026-09-05)

Safety Stock x NetStock Review 新增分類維度選擇（Shop Nature／RP Type／Shop Nature＋RP Type，預設 Shop Nature），並加入 ND 列不作調貨需求方規則。

- New: 結果頁參數區新增「🗂️ 分類維度」三選一（預設「以 Shop Nature 分類」）——決定調貨需求方過濾與 Summary／Review 摘要交叉表的分組欄位；**TurnDay 池與 Safety 基準周轉天數恆按 Shop Nature（Tourist／Mix／Non Tourist）設定，不隨維度改變**（RP Type 語意＝該店舖可否補貨：RF＝可補貨、ND＝不可補貨）
- Change（**破壞性**）: 調貨需求方一律排除 RP Type＝ND 的店舖列（ND 不作調入方，仍可作供應方轉出）——三種維度皆適用；預設 Shop Nature 模式下 Tourist-ND 缺貨列由「會標示需要調貨」改為「不標示」；RP Type 其他／空白值歸入 ND 並列 warning（保守視為不可補貨）
- New: 「以 RP Type 分類」維度——需求方擴展為任何 Nature 的 RF 列（Mix／Non Tourist 缺貨亦可調入），並取消「需求 Nature 自身除外」分配守衛與池級歸零（允許同 Nature 店間再平衡，可轉出貨量按逐列 14 日超額計）；供應方維持 Mix／Non Tourist（雙向時另加 Tourist）
- New: 「以 Shop Nature＋RP Type 分類」維度——調貨計算與預設模式完全相同（需求方 Tourist-RF），僅 Summary 與交叉表改按 6 組（Tourist-RF／Tourist-ND／Mix-RF／Mix-ND／Non Tourist-RF／Non Tourist-ND）分組呈現
- Change: Summary 欄位按維度切換分組（nature 三組＝現行 A–Z 契約欄序零變動；rp 兩組；both 六組），存貨偏重提示與橘底高亮同步支援新分組名稱；Review 摘要 ① 交叉表標題與欄位按維度切換（「Safety Review × RP Type 交叉表」／「× Shop Nature＋RP Type」）；「調貨 Review Safety Stock」主表新增 `RP Type` 欄（25→26 欄；來源缺「RP Type」欄時主表退回 25 欄）
- Change: 來源缺「RP Type」欄時全部列按 RF 處理（ND 排除規則無法套用）、維度退回 nature 並列 warning；非法維度值退回 nature 不拋錯
- Update: `transform_hybrid()` 新增 `dimension` 參數（位於 `progress_callback` 之前、以關鍵字傳入；回傳仍 7 元組，stats 新增 `dimension`／`mapped_rp_rows`）；新增 `_hybrid_dimension()`／`_hybrid_dimension_groups()`／`_normalize_hybrid_rp_type()`／`_stock_checking_summary_columns()` 與 `_HYBRID_DIMENSIONS`／`_HYBRID_DIMENSION_LABELS`／`_HYBRID_RP_GROUPS`／`_HYBRID_COMBINED_GROUPS` 常數；`_build_hybrid_diag_summary()`／`_build_stock_checking_summary()`／`_write_stock_checking_summary_sheet()` 新增 `dimension` 參數（預設 nature，Stock Checking 輸出零變動）；`generate_excel_hybrid()` 簽名不變（維度由 stats 推定）；`build_hybrid_params()` 納入維度並參與過期偵測
- Update: Streamlit——hybrid 區新增維度 radio（key `hy_dim`）與各維度觸發說明 caption、模式總說明與 Summary／交叉表分頁標題按維度顯示；`_style_inventory_skew()` 改為解析提示文字中的分組名稱（三維度通用）
- Update: tests/test_hybrid_mode.py 新增第 18 節 ×11（維度正規化、RP 正規化規則、預設模式 ND 不作需求／仍可供應、未知 RP 值 warning、缺 RP 欄退回、rp 同 Nature 再平衡與全 RF 需求、rp 維度 ND 永不需求、rp／both 分組欄位切換、both 計算對帳 nature、nature 契約欄序零變動、Excel 三維度欄位配置）；test_analyzer_helpers.py 新增維度偵測 ×1；共 230 項測試通過；README／使用說明頁同步

## v1.19.0 (2026-09-05)

Safety Stock x NetStock Review Buyer 統計合併為單一對照表。

- Change: ④ Buyer 需調貨 SKU 統計與 ⑤ Buyer 需調整 Safety SKU 統計合併為單一 ④ Buyer 統計（需調貨＋需調整 Safety）：同一 Buyer 的需調貨 SKU 數、需調整 Safety SKU 數與 Safety 建議調整量合計並列顯示（外連接，缺席以 0 補齊；按需調貨數降序、再按需調整數降序）
- Update: 新增 `_hybrid_buyer_combined_stats` 與 `_write_hybrid_buyer_combined_table`（欄位 Buyer／需調貨 SKU 數／需調整 Safety SKU 數／Safety 建議調整量合計＋總計列）；`transform_hybrid` stats 維持 `buyer_need_skus` 與 `buyer_safety_fix` 作為組合輸入；Excel Review 摘要由 ①②③④⑤ 五表改為 ①②③④ 四表；Streamlit 儀表板與分頁同步改為單表
- Update: `tests/test_hybrid_buyer_stats.py` 同步（×8，含外連接與合併表位置／總計）；使用說明頁同步

## v1.18.0 (2026-09-05)

Safety Stock x NetStock Review 新增 Buyer 統計與需要修改 Safety 統計。

- New: 沿用 Stock Checking 的 Buyer 需調貨 SKU 統計（同 SKU 首個非空 Buyer，已刪除重複，按數量降序），於 Hybrid 儀表板、Review 摘要分頁與 Excel Review 摘要同步顯示
- New: 新增 Buyer 需調整 Safety SKU 統計（母體為 Safety 設定不足＋過高，即有建議 Safety 設定值的列；同 SKU 首個非空 Buyer，已刪除重複；另含各 Buyer 的 Safety 建議調整量合計，淨額正=增加、負=減少），與需調貨統計並列顯示
- Update: `transform_hybrid` stats 新增 `buyer_need_skus` 與 `buyer_safety_fix`（`_hybrid_stats_from_raw` 回退同口徑）；`generate_excel_hybrid` 的 Review 摘要在既有 ①②③ 區塊後另加 ④⑤ Buyer 表（7 工作表數目與既有區塊列位置不變）；Streamlit Hybrid 儀表板與 Review 摘要分頁同步新增兩表
- Update: 新增 `tests/test_hybrid_buyer_stats.py`（×7：需調貨口徑等價、空白 Buyer 歸組、Safety 計數與金額對帳、空母體、回退一致、Excel 兩表位置與總計、空表不寫入）；共 216 項測試通過；使用說明頁同步

## v1.17.2 (2026-09-05)

Safety Stock x NetStock Review 代碼審查修正（文獻一致性、統計口徑、顯式守衛與稽核欄）。

- Fix: 「調貨段與 Stock Checking 完全同規則」宣稱改正為「同規則＋資料品質補正」——明列三處分岔（Shop Nature 正規化、月銷逐列回補、D001 逐列 Net→Stock fallback），同一份輸入在兩個模式的調貨結果可能有細微差異（本模式補正較嚴謹）；`transform_hybrid` docstring、Streamlit 模式說明與使用說明頁／README 同步
- Fix: 「Review 摘要」① Safety Review × Shop Nature 交叉表的「建議調整量合計」由 `int()` 截斷改為四捨五入（round-half-even），與 ② Safety 調整方向分類／stats 合計同口徑（小數 Safety 設定時不再出現 ±1 差異）
- Change: 「需求 Nature 自身除外」由池級歸零的隱式推論改為 `_hybrid_allocate_transfers` 的顯式守衛（新增選填 `nature_arr` 引數，預設 `None` 維持舊行為；`transform_hybrid` 不限OM／同OM 兩處呼叫傳入）；現行輸出零變化，屬防未來改動之防呆
- New: RAW 新增 `Effective Shop Monthly Sold Qty (P90D)` 稽核欄（與 D001 Effective 欄同口徑）——月銷回補後的實際採用值，覆寫前原始值保留於原欄；加入 RAW 顯示欄序「庫存與銷售」組（Effective Shop… 置於 D001 欄前）
- Change: `Site Code × SKU` 重複列 warning 補說明——重複列 Site Code 不同時，自我調貨守衛（以 Site Code 比對）無法辨識同店，同一實體店舖可能同時出現在調貨來源與接收端；`_build_hybrid_diagnosis` docstring 的「可轉出貨量」加總欄數改正為三 Nature（Tourist 欄僅雙向時存在）
- Update: tests/test_hybrid_mode.py 新增第 17 節回歸測試 ×4（Effective 欄數值與欄序、交叉表 ±1.5 四捨五入對帳、同 Nature 來源守衛直測與向後相容、重複列 warning 文案）；共 209 項測試通過，README／使用說明頁同步
## v1.17.1 (2026-09-04)

Safety Stock x NetStock Review 全面資料品質與結果一致性修正。

- Fix: hybrid 輸入不再要求未參與計算的 `Shop Stock Status`；店舖庫存、銷售、月銷及 Safety 設定拒絕非有限值，店舖庫存與 Safety 設定另拒絕負數，小數庫存仍拒絕；負數銷售按 0 處理並列 warning，避免錯誤釋放供應
- Fix: 月銷空白／非數值／負數，以及月銷為 0 但 P90D 有正數銷售時，按 P90D 換算月銷並列 warning，避免加總 TurnDay 變 `inf` 反而擋掉調貨；Summary D001 改顯示實際採用的有效值，與觸發判定一致
- Change: Safety 基準天數維持 7–10 建議範圍：越界數值箝制並列 warning；非整數浮點直接拒絕，不再靜默截斷；Nature 警告改為店舖層級描述，新增 OM 全欄空白 warning
- Fix: Streamlit 保存執行時參數 snapshot；設定變更後顯示 warning 並停用下載，結果標籤使用最後一次執行的基準；Site Code 選項與篩選統一字串 canonical 化
- Update: tests/test_hybrid_mode.py（`_SD14` 改合法 `_SD10` 並重算期望；新增第 16 節輸入邊界測試；Safety days 箝制／拒絕測試）、新增 tests/test_analyzer_helpers.py；README／使用說明頁同步

## v1.17.0 (2026-09-04)

Safety Stock x NetStock Review：**Safety 設定不再跟隨存貨（調貨）周轉天數**，改為按 Shop Nature 的可調基準天數。

- New: Safety Review 基準由固定 14 日改為**按 Nature 的「Safety 基準周轉天數」** — 結果頁左側新增三個輸入（🧳 Tourist／🔀 Mix／🏪 Non Tourist，範圍 7–10 日），預設 **Tourist 7 / Mix 9 / Non Tourist 10**；`Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 該列 Nature 的基準天數)`
- New: **調貨段完全不受影響** — `調入需求量 (補到14日)`、`實際調入量`、`調入缺口`、`轉出量`、`可轉出貨量 (Mix/Non Tourist/Tourist)`、`調貨後庫存`、`調貨後 TurnDay` 及其同OM變體一律沿用 14 日口徑（測試 `test_transfers_unchanged_by_safety_days` 逐欄比較預設與 14/14/14 兩種設定，要求完全相同）
- Change: **欄位改名（破壞性）** — `14日周轉所需量` → `Safety 周轉所需量`（數值已非固定 14 日）；影響 RAW、兩個「調貨 Review Safety Stock」主表、Review 摘要三個統計區塊與相關測試
- New: RAW 與主表新增 **`Safety 基準天數`** 欄（逐列回顯實際採用的 Nature 基準，供匯出檔稽核，並讓 stats 回退路徑可還原基準）；主表由 24 欄改為 25 欄
- Update: `transform_hybrid()` 新增 `safety_days` 參數（**位於 `progress_callback` 之前、以關鍵字傳入**；回傳仍為 7 元組）；新增 `_hybrid_safety_days()`（未知 Nature／非數值／非正數一律退回預設，不拋錯）、`_hybrid_safety_days_label()`、`_hybrid_safety_days_from_raw()` 與 `_HYBRID_SAFETY_DAYS_DEFAULT`／`_MIN`／`_MAX`／`_HYBRID_SAFETY_LINE_COLUMN`／`_HYBRID_SAFETY_DAYS_COLUMN` 常數；`generate_excel_hybrid()` 簽名不變
- Update: 指標卡第 3 排說明與「Review 摘要」工作表標題改為顯示實際採用的基準（如「…｜Safety 基準 Tourist 7 日 / Mix 9 日 / Non Tourist 10 日」）；指標卡文字不再內嵌日數，維持 `stats` 有無時輸出一致
- Update: tests/test_hybrid_mode.py — 既有的 Review 數值測試改傳 `safety_days=_SD14`（三個 Nature 統一 14 日＝v1.16.0 口徑，數值斷言原樣保留）；欄名斷言全域改名；新增第 15 節 ×7（預設值與範圍、正規化無效輸入、Nature 基準逐列判定與 不足/過高/正常 反轉、**調貨欄位不受 safety_days 影響**、基準回顯與回退還原、主表 25 欄契約、Excel 標題含基準）；共 193 項測試通過
- Update: README／使用說明頁同步（模式說明、Review 基準規則第 3 點、輸出欄序與工作表結構表）

## v1.16.0 (2026-09-04)

- New: Safety Stock x NetStock Review 的「Review 摘要」新增 **② Safety 調整方向分類** — 以有調貨事件的店舖×SKU 列為母體（與 ① Safety Review × Shop Nature 交叉表相同），按「Safety 建議調整量」正負分 增加／減少／不變，各列 列數、SKU 數、Safety 建議調整量合計，末列「總計」（SKU 數不重複計算，合計為淨調整量）；四捨五入後為 0 的列歸「不變」；正常情況下三類列數即等於 stats 的 under_rows／over_rows／normal_rows
- New: 同時新增 **③ Safety 調整明細（SKU 級彙總）** — 每個有事件的 SKU 一列：`Brand / SKU / SKU Desc / Buyer / Review 列數 / 需增加店舖數 / 需減少店舖數 / 設定正常店舖數 / 現有 Safety 設定合計（調整列）/ 建議 Safety 設定合計（調整列）/ 淨調整量`；三個店舖數按 Site Code 不重複計算，兩個合計只累加「Safety 設定不足＋過高」列，淨調整量為該 SKU 各列「Safety 建議調整量」加總；只有「設定正常」列的 SKU 仍納入（淨調整量 0）；按 Brand / SKU 排序
- Update: 兩個統計**延伸在同一「Review 摘要」工作表**（① 交叉表下方，依序 ② ③，各區塊隔一空白列）與 Streamlit「📊 Review 摘要（Safety 調整統計）」分頁（原標籤「Review 摘要（Review × Shop Nature）」因內容已擴展而改名）；Excel 仍 7 個工作表、結果頁仍 6 個分頁，① 交叉表與指標卡的列位置零變動
- Update: Safety 建議不受 OM 限制與「允許雙向調貨」影響，故 ②③ 為 不限OM／同OM 共用的一份統計；`transform_hybrid()` 回傳與 `generate_excel_hybrid()` 簽名**皆不變**（②③ 由 RAW 即時彙算），新增 `_build_hybrid_safety_change_summary()`、`_build_hybrid_safety_sku_detail()`、`_hybrid_safety_event_frame()`、`_write_hybrid_summary_block()`（三個區塊共用樣式：合併標題、4472C4 表頭、總計列粗體灰底、數字 #,##0）與 `_HYBRID_SAFETY_CHANGE_*`／`_HYBRID_SAFETY_SKU_COLUMNS` 契約常數
- Update: tests/test_hybrid_mode.py 新增第 14 節「Safety 調整統計」測試 ×11（分類表與 stats 等價 ×2、明細欄序契約與分組、逐列加總對帳、店舖數按 Site Code 不重複、與 OM 限制無關、雙向母體對齊交叉表、空輸入、Excel 區塊位置（單向 ② 於第 27 列／雙向於第 31 列）、空母體僅寫「無符合資料」）；共 186 項測試通過
- Update: README／使用說明頁同步（模式說明、輸出規則第 12 點、Excel 輸出結構表）

## v1.15.0 (2026-09-04)

- New: Safety Stock x NetStock Review 新增「🧾 簡易調貨明細」— 結果頁新 tab（置於 Review 摘要與 RAW 之間，radio 切換**不限OM／同OM**），下載 Excel 同步新增「簡易調貨明細 (不限OM)／(同OM)」兩個工作表（共 7 表，附於最後，既有 5 表零變動）
- New: 簡易版一列一筆「來源店舖 → 接收店舖」調貨，欄位固定 `Brand / SKU / SKU Desc / Target Site Code(接收店舖) / Target Shop Name / Target OM / Supply Site Code(調貨來源) / Supply Shop Name / Supply OM / 調貨數量`；調貨來源字串（如「HB30:2; HB49:3」）按分號逐段拆行，同一接收列同一來源店重複出現時合併加總；只收錄「需要調貨=是」且實際有調入（實際調入量 > 0）的列，無貨可調的缺口列不進簡易版；來源店 Shop Name／OM 以 RAW 全量 Site Code 查找表補回（查不到留空）；按 Brand / SKU / 接收店 / 來源店排序；凍結表頭 + 自動篩選；無資料時顯示「無符合資料」
- Update: `transformer.py` 新增 `_HYBRID_TRANSFER_DETAIL_COLUMNS`、`_build_hybrid_transfer_detail(raw, variant)`、`_write_hybrid_transfer_detail_sheet()`；`generate_excel_hybrid()` 簽名不變、末尾追加兩表（progress 區間 0.90–0.95）
- Update: tests/test_hybrid_mode.py Excel 契約更新為 7 工作表 ×2，新增簡易版測試 ×7（拆行與 10 欄契約、同OM變體、缺口列排除、重複來源合併、空輸入、雙向來源、Excel 兩表格式）；共 175 項測試通過
- Update: README／使用說明頁同步（簡易調貨明細 tab 與兩工作表說明）

## v1.14.3 (2026-09-04)

- Change: Stock Checking 的 Summary 出現存貨偏重數值時，同步以**醒目橘底（FFC000）加粗體**加強顯示（與 Safety Stock x NetStock Review 同式）——Excel「Summary」工作表的「存貨偏重提示」欄（Z）與偏重 Nature 的庫存佔比欄（Q/S/U）底色；Streamlit「📊 Summary (SKU 彙總)」分頁以 `_style_inventory_skew()` Styler 同步高亮（`generate_excel_stock_checking()` 傳 `highlight_skew=True`）
- Change: Stock Checking 的 RAW 工作表優化顯示 — **不顯示「Item_Shop」與所有含「Value」的金額欄**（僅工作表層面移除，RAW dataframe 保留原欄供稽核；SKU Desc / Shop Name 仍由 Item_Shop 衍生顯示）
- New: RAW 欄序按可讀性重排 — 識別（Buyer / Brand / SKU / SKU Desc / Site Code / Shop Name / OM / Shop Nature）→ 品項屬性（Adj. SST / Vendor MC / Item Status / Item Class / RP Type / Shop Stock Status / Supply Source / Launch Date 等）→ 庫存與銷售（店舖庫存 / Safety Stock / P90D 銷售 / 月銷 / D001 三欄）→ SKU 級判定（各 Nature 加總 TurnDay / 需要調貨 / 調入需求量）→ 調貨執行（可轉出貨量 NT/Mix / 實際調入量 / 調入缺口 / 轉出量 / 調貨來源）→ 其他原始欄按原序；新增 `_stock_checking_raw_display_columns()`（transformer.py，Excel 與 Streamlit 共用）；Streamlit「RAW 完整明細」分頁改用共用函數（移除舊 `_base`/`_rest` 排列）
- Update: tests/test_stock_checking.py 偏重底色測試反轉斷言（Stock Checking 現在高亮）、新增欄序測試 ×2（helper 去重／移除斷言與分組順序、Excel RAW 表頭無 Item_Shop 與 Value 欄且分組順序正確）；README／使用說明頁同步；共 168 項測試通過

## v1.14.2 (2026-09-04)

- Change: Safety Stock x NetStock Review 的 RAW 工作表優化顯示 — **不顯示「Item_Shop」與所有含「Value」的金額欄**（僅工作表層面移除，RAW dataframe 保留原欄供稽核；SKU Desc / Shop Name 仍由 Item_Shop 衍生顯示）
- New: RAW 欄序按可讀性重排 — 識別（Buyer / Brand / SKU / SKU Desc / Site Code / Shop Name / OM / Shop Nature）→ 品項屬性（Adj. SST / Vendor MC / Item Status / Item Class / RP Type / Shop Stock Status / Supply Source / Launch Date 等）→ 庫存與銷售（店舖庫存 / Safety Stock / P90D 銷售 / 月銷 / D001 三欄）→ SKU 級判定（各 Nature 加總 TurnDay / 需要調貨 / 調入需求量）→ **Review 結果**（事件類型 / 14日周轉所需量 / Safety Review / 建議 Safety 設定值 / Safety 建議調整量）→ 調貨 (不限OM) → 調貨 (同OM) → 其他原始欄按原序；Streamlit「📄 RAW 完整明細」分頁與 Excel 同口徑
- Update: 新增 `_hybrid_raw_display_columns()`（transformer.py，Excel 與 Streamlit 共用）；`generate_excel_hybrid()` 的 `_write_raw_sheet()` 呼叫加 `columns=` 參數；analyzer_page.py RAW tab 改用共用函數（移除舊 `_hyb_cols`/`_base`/`_rest` 排列）
- Update: tests/test_hybrid_mode.py 新增欄序測試 ×2（helper 去重／移除斷言、Excel RAW 表頭無 Item_Shop 與 Value 欄且分組順序正確）；共 166 項測試通過

## v1.14.1 (2026-09-04)

- New: Safety Stock x NetStock Review 的 Summary 出現存貨偏重數值時，以**醒目橘底（FFC000）加粗體**加強顯示——Excel「Summary」工作表的「存貨偏重提示」欄（Z）與偏重 Nature 的庫存佔比欄（Q/S/U）同步底色；Streamlit「📋 Summary（SKU 存貨偏重）」分頁的偏重提示與偏重 Nature 庫存佔比儲存格同步橘底高亮
- Update: `_write_stock_checking_summary_sheet()` 加 `highlight_skew` 參數（預設 False，僅混合模式傳 True；Stock Checking 輸出零變動）；analyzer_page.py 新增 `_style_inventory_skew()` Styler
- Update: tests/test_hybrid_mode.py 新增偏重底色測試 ×1、test_stock_checking.py 新增預設不底色測試 ×1；共 164 項測試通過

## v1.14.0 (2026-09-04)

- New: Safety Stock x NetStock Review 新增「允許雙向調貨」選項（UI checkbox `hy_bidir`，預設關閉）— 針對「存貨偏重遊客區而其他區域賣得好出現缺貨」場景，調貨由單向（只向遊客區調入）改為**完全對稱三向**：任何 Nature 缺貨（該 Nature 加總 TurnDay < 門檻 且 D001 < 門檻 且個別店補到 14 日需求 > 0）且其他任一 Nature 有貨（加總 TurnDay ≥ 門檻）即標示需要調貨；來源優先序固定 **Non Tourist → Mix → Tourist**（需求 Nature 自身除外）；缺貨 Nature 的超額列一律不可轉出（池級歸零）；自我調貨與同OM守衛不變
- New: 雙向時 RAW 另加「可轉出貨量 (Tourist)」欄；Summary 末尾另加「由Tourist 店舖預計調出數量」欄（AA 欄，A–Z 契約欄序不動）；Review 事件對稱擴展——`需要調入` 可出現在任何 Nature 列、`實際轉出`／`可轉出未使用` 可出現在 Tourist 列（事件與診斷文字不變）；主表「可轉出貨量」含 Tourist；Review 摘要與 Streamlit 儀表板另加第 5 排指標卡（Tourist 轉出量／Tourist 轉出量 (同OM)）；stats 新增 tourist_transfer / tourist_transfer_om / bidirectional
- Change: 未勾選雙向時輸出欄位、數值與工作表結構與 v1.13.3 完全一致（零契約變動）；雙向只適用於本模式，**Stock Checking 維持單向**（兩模式調貨引擎自此分岔）
- Update: `transform_hybrid()` 加 `bidirectional` 參數；`_hybrid_allocate_transfers()` 加 `tourist_avail0` 來源池；`_build_stock_checking_summary()`／`_write_stock_checking_summary_sheet()` 加 `bidirectional` 參數；`_write_metric_cards()` 加 `row5_metrics`；`generate_excel_hybrid()` 以 RAW 是否含「可轉出貨量 (Tourist)」推定雙向
- Update: tests/test_hybrid_mode.py 新增雙向測試 ×8（逆向轉出、來源序、雙缺競爭、同店／同OM守衛、全池不足不標示、單向契約零變動、第 5 排指標卡與 stats 回退、Excel 27 欄契約）；_smoke_pipeline.py 加雙向一輪；共 162 項測試通過
- Update: README／使用說明頁同步（雙向規則、Stock Checking 單向限制註明）

## v1.13.3 (2026-09-04)

- Change: 全站字眼修正 — 「診斷」一律改為「Review」（「Review」的書面語對應並非診斷）；影響欄位名 `Safety 診斷` → `Safety Review`、工作表名 `調貨診斷 Safety Stock (不限OM)／(同OM)` → `調貨 Review Safety Stock (不限OM)／(同OM)`、`診斷摘要` → `Review 摘要`，以及 Streamlit 介面、進度訊息、README／使用說明頁同義文字
- Update: tests/test_hybrid_mode.py、test_stock_impact_pipeline.py、_smoke_pipeline.py 同步新欄位與工作表名稱；共 154 項測試通過（既有歷史版本記錄保留原用字）

## v1.13.2 (2026-09-04)

- Fix: 調貨分配自我調貨防護 — 來源店與需求店同為一店（Site Code 相同）時一律排除（`_hybrid_allocate_transfers` 與 Stock Checking 分配迴圈）；過去輸入檔若同一店×同一 SKU 出現重複列且 Shop Nature 不一致（如一行 Tourist、一行 Non Tourist），該店會同時成為調入方與調出方，甚至出現「調貨來源＝自己店舖」的自我調貨
- New: 調貨模式輸入一致性檢核（`_transfer_input_consistency_warnings()`，調貨診斷與 Stock Checking 共用，只列 warning 不拒絕）— ①「Site Code × SKU」重複列（組數與列數，正常輸入應為一店×一SKU一列）；②同一店舖的 Shop Nature 在不同列之間不一致（列出店號，最多 5 間）
- Update: tests/test_hybrid_mode.py 新增重複列與自我調貨回歸測試 ×3（warning 檢核、同 Nature 重複不誤報 Nature 不一致、店級同時調入+調出＝0／調貨來源不含自己店號／守恆）；test_stock_checking.py 新增 ×2；共 154 項測試通過
- Update: 真實來源檔實測 — 正常輸入（22,732 列）修復前後調入／轉出合計完全相同（不限OM 9,433／同OM 4,784），新檢核無誤報；異常輸入合成案例（同店 Tourist＋Non Tourist 衝突列）修復後同店來源被排除、改列缺口並出現 warning
- Update: README／使用說明頁同步（分配規則與輸入檢核兩節）

## v1.13.1 (2026-09-04)

- New: Safety Stock x NetStock Review 引入 Stock Checking 的 SKU 級 Summary — 於混合模式輸出新增第 2 工作表「Summary」（與 Stock Checking 同格式同值：各 Nature 庫存/月銷加總、TurnDay、佔比、強制調貨提示、存貨偏重提示），供查閱哪些 SKU 存貨偏重哪個 Nature；Excel 由 4 工作表改為 5（RAW／Summary／調貨診斷 (不限OM)／調貨診斷 (同OM)／診斷摘要）
- New: Streamlit 混合模式新增「📋 Summary（SKU 存貨偏重）」分頁 — 先列存貨偏重 SKU 清單，再列全部 SKU Summary；session 鍵 hybrid_sc_summary
- Update: `transform_hybrid()` 回傳改 7 元組 (raw, sc_summary, diagnosis, diagnosis_om, diag_summary, stats, warnings)；`generate_excel_hybrid()` 第二參數為 sc_summary（None 時自動由 raw 建立，全部參數可省略回退）；README／使用說明頁同步
- Update: tests/test_hybrid_mode.py 解包改 7 元組、5 表契約、Summary 與 Stock Checking 等價斷言（含存貨偏重提示欄）；_smoke_pipeline.py 輸出 skew 計數；共 149 項測試通過

## v1.13.0 (2026-09-04)

- New: 調貨診斷 Safety Stock 分「不限OM」與「同OM」兩套 — 公司規定某些情況只允許同 OM 店舖調貨（例 Ivy HBA6 → Ivy HB94），同OM變體來源店須與需求店同 OM 才可轉出；分配抽為共用函數 `_hybrid_allocate_transfers()`（om_arr 參數），跑兩遍；同OM結果以「(同OM)」後綴欄存於 RAW（實際調入量 / 調入缺口 / 轉出量 / 調貨來源 / 調貨後庫存 / 調貨後 TurnDay），診斷主表輸出兩份工作表「調貨診斷 Safety Stock (不限OM)／(同OM)」，事件類型（實際轉出／可轉出未使用）按變體重算；**Safety 診斷與建議調整量兩變體完全相同（OM 限制不影響建議）**；OM 為選填欄位：缺失時同OM退化為不限OM＋warning（RAW／主表補「(未填OM)」欄），空白列歸入「(未填OM)」群組
- New: 診斷主表新增「OM」欄（Site Code 後，共 24 欄）— 同OM對照時可直接核對店群；OM 缺失時以「(未填OM)」補入
- New: 診斷摘要與 Streamlit 儀表板加第 4 排指標卡（同OM對照）：實際調入量 (同OM) / 無法足額缺口 (同OM) / Non Tourist 轉出量 (同OM) / Mix 轉出量 (同OM)（共 16 卡）；混合模式 Excel 由 3 工作表改為 4（RAW／不限OM 主表／同OM 主表／診斷摘要）；stats 新增 total_actual_om / total_gap_om / nt_transfer_om / mix_transfer_om / donated_rows_om；`transform_hybrid()` 回傳改 6 元組
- New: Stock Checking Summary 新增「存貨偏重提示」欄（Z 欄，25→26 欄）— 個別 Nature 庫存佔比 ≥ 40% 且（庫存佔比 − 銷量佔比）≥ 20 個百分點 →「存貨偏重 {Nature}（庫存 x% / 銷量 y%）」，識別存貨集中但銷量不高的 Nature；全 SKU 月銷 0 時銷量佔比以 0 計；多 Nature 符合以；分隔、差距大者在前；總庫存 0 不提示
- Update: README / 使用說明頁同步；真實來源檔（22,735 列 × 45 欄、275 SKU）實測：不限OM 實際調入 9,433／缺口 8,338 對比同OM 4,784／12,987，存貨偏重提示命中 14 個 SKU，Excel 生成約 12 秒
- Update: tests/test_hybrid_mode.py 新增同OM測試 ×6 與主表 OM 欄斷言；test_stock_checking.py 新增存貨偏重提示測試 ×4 並更新 26 欄 Excel 契約；共 149+ 項測試通過

## v1.13.0 (2026-09-04)

- New: Safety Stock x NetStock Review 調貨分配分「不限OM」與「同OM」兩變體 — 來源店須與需求店同 OM 才可轉出（公司規定某些情況只允許同 OM 店舖調貨，例 Ivy HBA6 → Ivy HB94）；同OM結果以「(同OM)」後綴欄存於 RAW（實際調入量 / 調入缺口 / 轉出量 / 調貨來源 / 調貨後庫存 / 調貨後 TurnDay），診斷主表輸出兩份工作表「調貨診斷 Safety Stock (不限OM)／(同OM)」，事件類型（實際轉出／可轉出未使用）按變體重算；Safety 診斷與建議調整量兩變體完全相同（OM 限制不影響建議）；OM 為選填欄位：缺失時同OM退化為不限OM＋warning，空白列歸入「(未填OM)」群組
- New: 診斷摘要加第 4 排指標卡（同OM對照）：實際調入量 (同OM) / 無法足額缺口 (同OM) / Non Tourist 轉出量 (同OM) / Mix 轉出量 (同OM)；Streamlit 儀表板同步 4 排 16 卡 + 診斷主表分兩頁籤；stats 新增 total_actual_om / total_gap_om / nt_transfer_om / mix_transfer_om / donated_rows_om；混合模式 Excel 由 3 工作表改為 4（RAW／不限OM 主表／同OM 主表／診斷摘要）
- New: Stock Checking Summary 新增「存貨偏重提示」欄（Z 欄，25→26 欄）— 個別 Nature 庫存佔比 ≥ 40% 且（庫存佔比 − 銷量佔比）≥ 20 個百分點 →「存貨偏重 {Nature}（庫存 x% / 銷量 y%）」；全 SKU 月銷 0 時銷量佔比以 0 計；多 Nature 符合以；分隔、差距大者在前；總庫存 0 不提示
- Update: 調貨分配抽為共用函數 `_hybrid_allocate_transfers()`（om_arr 參數控制同OM限制）；`_build_hybrid_diagnosis()` 加 variant 參數（free／om）；`transform_hybrid()` 回傳改 6 元組 (raw, diagnosis, diagnosis_om, diag_summary, stats, warnings)；`generate_excel_hybrid()` 改 4 表簽名
- Update: tests/test_hybrid_mode.py 新增同OM測試 ×6（來源切換、同OM缺口、診斷兩版一致、OM 缺失／空白、RAW 同OM欄、row4 指標卡對照）；test_stock_checking.py 新增存貨偏重提示測試 ×4 並更新 26 欄契約；共 149 項測試通過

## v1.12.0 (2026-09-04)

- Change: 「Safety Stock x NetStock Review」由「兩報告並排 + 回饋欄」完全轉換為「調貨事件診斷 Safety 設定」格式 — 以 14 日周轉線（14日周轉所需量 = ceil(P90D ÷ 90 × 14)，與調貨邏輯同口徑）診斷：Tourist 需調入列現有 Adj. Safety Stock < 所需量 → 「Safety 設定不足」；已標示調貨 SKU 的 Mix / Non Tourist 有貨列（轉出量 > 0 或可轉出貨量 > 0）現有設定 > 所需量 → 「Safety 設定過高」；等於邊界視為正常；建議 Safety 設定值 = 所需量、Safety 建議調整量 = 建議值 − 現有設定（正=增加、負=減少）
- Change: 移除混合模式內的安全庫存引擎段 — 不再計算 Recommend Safety Stock / X cap / Y floor；UI 刪除 MTD 日期、Overstock/OOS Rate、只可增加/可加可減參數（僅保留調貨兩門檻）；輸入檢核不再要求 Sold Qty (CM - MTD)；Adj. Safety Stock 空白或非數值診斷視為 0 並列 warning
- Change: Excel 輸出由 8 工作表精簡為 3 — RAW（全部欄位 + 診斷欄：14日周轉所需量 / 事件類型 / Safety 診斷 / 建議 Safety 設定值 / Safety 建議調整量 / 調貨後庫存 / 調貨後 TurnDay，非事件列留空）、調貨診斷 Safety Stock（店舖×SKU 主表，按 Brand / SKU / 事件類型 / Site Code 排序）、診斷摘要（指標卡 12 項 + Safety 診斷 × Shop Nature 交叉表含總計列）；刪除 Shop Stock Status / By Shop / SUMMARY / Safety 數據分析摘要 / 調貨 Summary / 調貨分析摘要 / Hybrid Summary
- Change: Streamlit 混合模式儀表板改為診斷指標卡（3 排 × 4：需調貨 SKU 數、需要調入列數、轉出來源列數、調入需求量、實際調入量、無法足額缺口、NT/Mix 轉出量、設定不足列數、建議增加合計、設定過高列數、建議減少合計）+ 3 個分頁（診斷主表 / 交叉表 / RAW）
- Update: `transform_hybrid()` 簽名精簡（移除 rates / mtd / safety_mode 參數）回傳 (raw, diagnosis, diag_summary, stats, warnings)；新增 `_build_hybrid_diagnosis()`、`_build_hybrid_diag_summary()`、`_hybrid_dashboard_metrics()`、`_hybrid_stats_from_raw()`、`_write_hybrid_diagnosis_sheet()`、`_write_hybrid_diag_summary_sheet()`；刪除 `_hybrid_build_safety_summary()`、`_build_hybrid_summary()`、`_write_hybrid_summary_sheet()`；`generate_excel_hybrid()` 改 3 表
- Update: tests/test_hybrid_mode.py 重寫為診斷契約（判定規則、事件類型、主表範圍、交叉表、3 表 Excel 契約等）；_smoke_pipeline.py 同步；README / 使用說明頁同步


## v1.11.1 (2026-09-04)

- New: Stock Checking Dashboard 加入「Buyer 需調貨 SKU 統計」— 統計各 Buyer 涉及多少個需調貨的去重 SKU（Buyer 取同 SKU 首個非空值、空白歸入「(未填 Buyer)」，按需調貨 SKU 數降序），Streamlit 指標卡下方顯示統計表（含佔比），Excel「調貨分析摘要」工作表指標卡下方同步輸出統計表（含總計列）；`transform_stock_checking` stats 新增 `buyer_need_skus`，呼叫端未帶 stats 時由 raw 自動匯總
- Change: Buyer 需調貨 SKU 統計「佔比」改顯示 1 位小數百分比（Streamlit `%.1f%%`、Excel `0.0%`）
- Change: 全站字眼優化（書面語繁體）—「去重」改為「已刪除重複」（Stock Checking / Hybrid / Past 90 Days 0 Sales 卡標題與描述、Excel 指標說明、使用說明頁）；「Non Tourist 鋪／Mix 鋪」改為「店舖」；「至少一邊」改為「至少一個 Nature」；新增 `AGENTS.md` 記錄語言規範（欄位名稱與 Excel 固定表頭屬資料契約，維持不動）

## v1.11.0 (2026-09-03)

- New: 改為 Streamlit 多頁架構（`st.navigation`）— 新增獨立「📖 使用說明」頁，側邊欄的「分析模式說明」與「核心計算規則」兩大段長文移至該頁，並按模式重組為 11 個收合區塊（每模式一塊，模式說明 🎯 + 核心計算規則 ⚙️ 合併呈現）；側邊欄僅留操作流程、欄位檢核與記憶體釋放按鈕，並加提示導向說明頁
- Change: `app.py` 改為導航入口（頁面設定 + 共用 CSS + `st.navigation`）；分析工具主體移至 `views/analyzer_page.py`，說明頁為 `views/usage_page.py`（內容逐字保留自原側邊欄，僅重新編排）
- Fix: 補齊全頁面 widget `key`（模式選擇、MTD 日期、Shop Nature、Safety 模式、Rate 滑桿、Site Code、月份對比、調貨門檻等 24 處）— 切換至說明頁再返回時，選擇與參數不會被重置；切頁不會清空已產生的分析結果

## v1.10.1 (2026-09-03)

- Fix: 混合模式入檔欄名統一 canonicalize（strip 前後空白，「偵測通過但取值 KeyError」不再發生；去空白後重複欄名明確報錯）
- Fix: D001 改為逐列有效值（`D001 Effective Stock Qty (CM)` = Net 優先、Stock 回補、空白視為 0，附 warning）；RAW 新增 Effective / D001 Stock 稽核欄位
- Fix: Shop Monthly Sold Qty (P90D) 單列空白改以 Sold Qty (P90D) ÷ 90 × 30.5 逐列換算（修復加總 TurnDay 誤判 inf 而不觸發調貨），並列 warning
- Fix: Shop Stock Qty (CM) 要求整數件數，小數值 fail-closed 明確報錯（避免 astype(int) 造成守恆失真）
- Fix: Hybrid UI Dashboard 補足 20 卡（Safety 8 + 調貨 8 + 回饋 4：含影響 Buyers/Brands、Overstock/OOS/調整行數、需要調貨列數、總明細行數）；「改善件數」改名「Safety 缺口改善量」並支援負值紅字顯示
- Fix: Excel 生成 progress bar 全程單調不倒退（`_write_stock_checking_summary_sheet` 區間參數化）
- Fix: SKU Desc 欄存在但全空白時以 Item_Shop 補正，摘要 groupby 不塌陷
- Fix: tests/_smoke_pipeline.py 可直接 `python tests/_smoke_pipeline.py` 執行（self 加入 repo root 至 path）
- Update: tests/test_hybrid_mode.py 新增回歸測試 ×8（header canonicalization、D001/monthly 逐列 fallback、整數檢核、SKU Desc 補正、progress 單調、RAW Effective 欄位）；共 131 項測試通過

## v1.10.0 (2026-09-03)

- New: 新增「Safety Stock x NetStock Review」混合模式 — 同一次執行 Safety Stock Review + Stock Checking，調貨結果只回饋為 Safety 診斷（不改寫 Recommend Safety Stock）
- New: `transform_hybrid()`、`generate_excel_hybrid()`、`validate_hybrid_input()`、`_normalize_hybrid_nature()`、`_hybrid_build_safety_summary()`、`_build_hybrid_summary()`、`_write_hybrid_summary_sheet()` in transformer.py
- New: 回饋欄位 — 調貨後庫存 = Shop Stock Qty (CM) + 實際調入量 − 轉出量；調貨前/後 Safety 缺口 = max(0, Recommend Safety Stock − 庫存)；調貨後 TurnDay = 調貨後庫存 ÷ Shop Monthly Sold Qty (P90D) × 30.5（月銷 0 留空）
- New: 參數合併兩模式 — MTD 日期、Overstock/OOS Rate（Tourist/Mix/Non Tourist）、Safety Qty 模式（只可增加/可加可減）、Tourist 加總 TurnDay 門檻（預設 14）、D001 門檻（預設 100）；調貨目標固定 14 日
- New: Shop Nature 固定三種；Other/空白/大小寫差異一律正規化為 Non Tourist（映射列數列入 warning）；混合必要欄位（基礎四欄 + Shop Nature / Site Code / Shop Stock Qty (CM) / Sold Qty (P90D) / Adj. Safety Stock / Shop Monthly Sold Qty (P90D) / Sold Qty (CM - MTD)）嚴格檢核；D001 沿用 Net→Stock fallback
- New: Excel 8 工作表 — RAW / Shop Stock Status / By Shop / SUMMARY / Safety Stock 數據分析摘要 / Summary（調貨）/ 調貨分析摘要 / Hybrid Summary（調貨回饋 Safety）
- Update: Streamlit 新增模式分支（指標卡 ×3 排 + 4 tabs + 下載，檔名 I14 Safety Stock x NetStock Review_<時間戳>.xlsx）；Sidebar 說明與核心計算規則同步
- Update: tests/test_hybrid_mode.py 新增（×20：輸入檢核、等價性、回饋公式、Nature 正規化、D001 fallback、Hybrid/Safety Summary、Excel 契約）；_smoke_pipeline.py 新增 hybrid 項目；共 123 項測試通過

## v1.9.6 (2026-09-03)

- New: Stock Checking Summary 在 SKU Desc 後新增 **Buyer、Adj. SST** 欄（同 SKU 取首個非空值；共 25 欄 A-Y）
- Change: Summary 除佔比 (%) 外一律取整 — 加總庫存/月銷 `#,##0`（月銷四捨五入）、TurnDay 改活公式 `=ROUND(加總庫存/加總月銷*30.5,0)`（`#,##0`，月銷 0 留空）；summary DataFrame 同步取整，佔比維持 0-1 小數（Excel `0.00%`）
- Style: Summary 可讀性優化 — 文字欄靠左、數值置中、間隔列淺灰底紋、表頭列高（3/4/5 列）+ 自動換行、合併儲存格完整邊框、空白 TurnDay 保留邊框網格；凍結表頭 + 自動篩選維持
- Update: tests/test_stock_checking.py 更新（TurnDay 取整、Buyer/Adj. SST 位置、佔比值、Excel 格式/公式/群組標題斷言），共 103 項測試通過

## v1.9.5 (2026-09-03)

- New: Stock Checking Summary 新增 **各 Nature 佔比 (%)**（6 欄）— 每個 SKU 按 Shop Nature 計算「加總 - Shop Stock Qty (CM)」佔比與「加總 - Shop Monthly Sold Qty (P90D)」佔比分母 = Tourist + Mix + Non Tourist 三者合計（合計 0 留空）；summary DataFrame 存 0-1 小數，Excel 以活公式 `=IF(合計=0,"",該Nature加總/合計)` + `0.00%` 格式顯示
- Change: Summary 工作表由 17 欄擴至 23 欄 — F-N（加總/TurnDay，欄位號不動）+ O-T（佔比，綠色群組標題「各 Nature 佔比 (%)」）+ U-W（強制調貨提示/調出量，由原 O-Q 右移）；Streamlit Summary 分頁同步顯示
- Update: tests 全數通過（103 項）

## v1.9.4 (2026-09-03)

- New: Stock Checking 輸出新增 **調貨分析摘要** 工作表（Dashboard，主題色指標卡，與 Streamlit Transfer Analysis Dashboard 同口徑）— 兩排共 8 卡：需要調貨列數 / 需調貨 SKU 數 / 調入需求量 / 實際調入量 / Non Tourist 轉出量 / Mix 轉出量 / 無法足額缺口 / 總明細行數；沿用 `_write_metric_cards()` 格局（其餘模式的「分析摘要」工作表同式）
- Change: `generate_excel_stock_checking()` 新增 `stats` 參數（由 `transform_stock_checking()` 回傳的統計直傳；未提供時由 RAW 匯總，舊呼叫相容）；工作表順序為 Summary → RAW → 調貨分析摘要
- Update: app.py 傳入 `_stats`、Sidebar 說明與核心計算規則同步；tests/test_stock_checking.py 更新 Excel 期望（×2：三表結構 + Dashboard 指標值校對），共 103 項測試通過

- Change: Stock Checking 新增供應端門檻（SKU 級）— 該 SKU 的 Mix 加總 TurnDay 與 Non Tourist 加總 TurnDay **皆低於門檻**（UI 可調，預設 14 日）時，理論上無貨可調，整個 SKU **無須標示「需要調貨」**；此前只檢查 Tourist 加總 TurnDay 與 D001
- Change: 單一 Nature 的 SKU 級加總 TurnDay < 門檻時，該 Nature 視為無貨可調 — 其店列「可轉出貨量」歸零、不參與調出分配（即使個別店有 14 日超額）；「無銷售但有存貨」的店不受影響（加總月銷 0 → TurnDay 無限 → 視為可釋放）
- New: RAW 新增「Mix 加總 TurnDay」「Non Tourist 加總 TurnDay」欄（SKU 級，與 Summary 同值），連同「Tourist 加總 TurnDay」方便核對標示與供應判定
- Update: Sidebar 說明、核心計算規則、README 同步；tests/test_stock_checking.py 新增供應門檻測試（×2：兩 Nature 皆低於門檻不標示 / 單一 Nature 低於門檻被歸零另一 Nature 正常調出），共 102 項測試通過

## v1.9.2 (2026-09-03)

- Change: Stock Checking 觸發條件改為 **SKU 級判定** — 以 Summary 同口徑的「Tourist 加總 TurnDay」（各 Tourist 店 Shop Stock Qty (CM) 加總 ÷ Shop Monthly Sold Qty (P90D) 加總 × 30.5）< 門檻（UI 可調，預設 14 日）且 D001 Net Stock Qty (CM) < 門檻（UI 可調，預設 100 件），**同時符合才標示「需要調貨」**；此前以每列 Turnday (P90D Qty) 個別判定，會出現「個別店 TurnDay 低但該 SKU Tourist 加總 TurnDay 達標（無須調貨）」卻被標示的情況
- Change: 加總 TurnDay ≥ 門檻的 SKU 一律無須調貨；只有已標示 SKU 才在 RAW 計算調入需求量 / 實際調入量 / 調入缺口與來源分配（個別 Tourist 店補到 14 日周轉的需求 > 0 才標示）
- New: RAW 新增「Tourist 加總 TurnDay」欄（SKU 級，與 Summary 同值），方便核對標示原因；缺「Shop Monthly Sold Qty (P90D)」欄位時以 Sold Qty (P90D) / 90 × 30.5 換算並發 warning
- Update: Sidebar 說明、核心計算規則、README 同步；tests/test_stock_checking.py 更新觸發條件測試並新增加總 TurnDay 判定測試（多 Tourist 店合併判定 / 個別店低但加總達標不標示），共 100 項測試通過

## v1.9.1 (2026-09-03)

- New: Stock Checking 輸出新增 **Summary** 工作表（參考 By SKUxShop_Stock Checking_Output 樞紐佈局，置於 RAW 之前）— 每 SKU 一列（按 Brand / SKU 排序）：Brand / SKU / SKU Desc / Supply Source / D001 Net Stock Qty (CM)；各 Shop Nature（Tourist / Mix / Non Tourist）加總 Shop Stock Qty (CM) 與 Shop Monthly Sold Qty (P90D)，TurnDay 以活公式 = 加總庫存 ÷ 加總月銷 × 30.5（月銷 0 時留空）；強制調貨提示（該 SKU 有 Tourist 店需要調貨時標示「需要調貨」）；由 Non Tourist / Mix 店舖預計調出數量 = 該 SKU 對應 Nature 來源店「轉出量」加總；凍結表頭 + 自動篩選
- New: `transform_stock_checking()` 改為回傳 `(raw, summary, stats, warnings)`；`_build_stock_checking_summary()`、`_write_stock_checking_summary_sheet()` in transformer.py；`generate_excel_stock_checking()` 新增 summary 參數
- New: Streamlit Stock Checking 結果新增「Summary (SKU 彙總)」分頁（Excel Summary 即時數據）
- Update: tests/test_stock_checking.py 新增 Summary 測試（×3：每 SKU 一列與 Nature 加總 / 提示與調出量彙總 / 排序），共 98 項測試通過
- Update: Sidebar 說明與 README 同步 Summary 輸出結構

## v1.9.0 (2026-09-03)

- New: 新增「Stock Checking（調貨檢查）」分析模式 — D001 倉庫少貨且遊客區（Tourist）店舖缺貨時的檢查：上傳 By SKUxShop_Stock Checking 檔案，計算 Tourist 鋪調貨需求並從 Mix / Non Tourist 鋪分配可轉出貨量（Non Tourist 優先）
- New: `transform_stock_checking()`、`generate_excel_stock_checking()`（單一 RAW 工作表）、`_stock_checking_new_columns()` in transformer.py
- New: 觸發條件 — Tourist 店 SKU 的 Turnday (P90D Qty) ≥ 0 且 < 門檻（UI 可調，預設 14 日）且 D001 Net Stock Qty (CM) < 門檻（UI 可調，預設 100 件）且需求 > 0 → 標示「需要調貨」
- New: 調入需求量 = 補到 14 日周轉（ceil(P90D / 90 × 14) − Shop Stock Qty (CM)）；來源可轉出量 = 14 日超額（max(0, 庫存 − P90D/90 × 14)，無銷售有存貨全數可釋放）；RP Type RF 與 ND 店皆可作為來源
- New: 分配規則 — 按 SKU 彙總需求，Non Tourist 店優先轉出，不足由 Mix 店補足；需求量大→小依序分配
- New: RAW 新增欄位 — 需要調貨 / 調入需求量 (補到14日) / 實際調入量 / 調入缺口 / 可轉出貨量 (Mix) / 可轉出貨量 (Non Tourist) / 轉出量 / 調貨來源 (Site Code)
- New: D001 欄位容錯 — 優先 D001 Net Stock Qty (CM)，退用 D001 Stock Qty (CM)，兩者皆缺視為 0 並發 warning
- New: Streamlit 新增模式選項、Turnday / D001 門檻參數、調貨分析摘要 dashboard、RAW 預覽與下載（檔名 By SKUxShop_Stock Checking_Output_<時間戳>.xlsx）
- New: 新增 tests/test_stock_checking.py（×13），涵蓋觸發條件、需求量、NT 優先 / Mix 補足分配、無銷售全釋放、ND 來源店、自訂門檻、D001 容錯與 Excel 輸出

## v1.8.17 (2026-09-02)

- New: Safety Stock Review 輸出 Excel 新增 **SUMMARY** 工作表（位於 By Shop 之後）— 兩個分類統計區塊：① Safety Qty Change 分類（增加 / 減少 / 不變）統計 行數 / SKU 數 / Safety Qty Change 合計；② Recommendation of new Safety Qty / ND 分類統計 行數 / SKU 數，固定順序涵蓋 (空白) 維持 Safety Stock、New SKU (3 Month)、0（已是 ND）、ND、ND(02 - MAKE UP)、ND(Private Label)、ND(Private Label - MAKE UP)，每類附中文說明；總計列 SKU 數採全表不重複 SKU（同一 SKU 可跨分類，避免加總虛增）；「只可增加」模式下減少類仍輸出但恆為 0
- Update: Sidebar 分析模式說明與核心計算規則、README 同步；新增回歸測試 Fix #15（×4），共 82 項測試通過

## v1.8.16 (2026-09-02)

- New: Safety Stock Review RAW 新增「Safety Qty Change 分類」欄（緊隨「Safety Qty Change」之後）— 按最終 Change 值分類：>0「增加」、<0「減少」、=0「不變」，方便直接篩選/樞紐；「只可增加」模式下不會出現「減少」；白名單增至 35 欄
- Update: Sidebar 核心計算規則同步；新增回歸測試 Fix #14（×3），共 78 項測試通過

## v1.8.15 (2026-09-02)

- Update: Safety Stock Review「自定義 Shop Nature Rate」設定區加註解說明，解決用家不知如何選值的問題 — 頂部說明兩組倍率的角色與換算直覺（Overstock Rate 30% ≈ 保留 9 日銷售量；OOS Rate 50% ≈ 覆蓋 15 日）與建議值公式；新增「如何選擇合適數值」指引（減庫存 → 調低 Overstock Rate 需配「可加可減」、減缺貨 → 調高 OOS Rate、按補貨週期長短分配各 Nature 的值），並標注「只可增加」模式下 Overstock Rate 無壓縮效果的陷阱；六個 slider 的 help 同步補上換算日數與設定傾向
- Update: Shop Nature 多選框說明補充 — Non Tourist 選項涵蓋「Other」類型（與倍率歸類一致）、部分選取會剔除其他類型、全取消會無資料

## v1.8.14 (2026-09-02)

- New: Safety Stock Review「Recommendation of new Safety Qty / ND」的 ND 轉換建議依類別加註 — Adj. MCH1 = 02 - MAKE UP → **ND(02 - MAKE UP)**；Adj. SST 為 03 - Private Label 系（(1)Major / (2)Health）→ **ND(Private Label)**；兩者皆是 → **ND(Private Label - MAKE UP)**；比對以 strip + 小寫正規化，Private Label 用「03 - Private Label」前綴比對（涵蓋未來新增子類）；僅加註「ND」轉換建議，「0」列（本來已是 ND）與 New SKU 標記列不受影響；Adj. MCH1 / Adj. SST 缺欄位時維持純「ND」
- Update: Safety Stock Review RAW 白名單加回「Adj. MCH1」欄位（緊隨 Adj. SST 之後，33 → 34 欄），方便 buyer 核對 MAKE UP 標示；新增回歸測試 Fix #13（×7），共 75 項測試通過

## v1.8.13 (2026-09-02)

- Change: Safety Stock Review「只可增加」模式語意收緊 — 全表不得出現任何扣減：ND 列與 P90D 0 Sales 舊品的「歸零 + ND」退場 override 改為只在「可加可減」模式套用；「只可增加」下這些列一律保持原有 Safety（Change = 0），ND 欄僅保留 New SKU (3 Month) 資訊標記。此前「只可增加」下一般列雖只增不減，但 ND / P90D 0 Sales 列仍會出現 Safety 歸零（Change = −Z）的扣減建議，與模式名稱矛盾
- Update: Sidebar 模式說明、核心計算規則與 README 同步；新增回歸測試 Fix #12（×4：ND / P90D0 / 新品 / 全表無負數），4 個退場 override 測試改為鎖定「可加可減」模式，共 68 項測試通過

## v1.8.12 (2026-09-02)

- New: Safety Stock Review RAW 新增「Recommend Safety Stock Turnday」欄位（緊隨「Recommend Safety Stock」之後）— 建議值的周轉日數 = Recommend Safety Stock ÷ (Shop Monthly Sold Qty (P90D) ÷ 30)，與來源「Turnday (P90D Qty)」同口徑（P90D 日均），用家可直接對比現時與建議的周轉日數（如建議後是否脫離 <7 Turnday 的 Potential OOS 區、落入 Mix 7-14 日標準帶）；P90D 月均 = 0 時留空（無周轉意義，來源為 inf），建議值 = 0 顯示 0（零覆蓋）；白名單增至 33 欄
- Update: Sidebar 核心計算規則與 README 同步；新增回歸測試 Fix #11（×5），共 64 項測試通過

## v1.8.11 (2026-09-02)

- New: Safety Stock Review 新品保護 — Launch Date 距今 90 天內（≈3 個月）的列排除「P90D 0 Sales → Safety=0/ND」override（新品未出單屬上架時間問題，過去會被建議歸零並標 ND 判死），改走正常 X/Y 計算，並在「Recommendation of new Safety Qty / ND」欄標記 **New SKU (3 Month)**；RP Type=ND 列仍維持 Safety=0 與「0」建議（ND 規則優先於標記）；Launch Date 缺欄位、缺值或無法解析時視為非新品（維持原行為）。該欄位在 Safety Stock Review 為純輸出（summary 與 Excel 均不讀取），標記不影響任何計算；日期解析抽成共用 `_parse_launch_dates()` 與 Stock Impact 的 `_add_launch_info()` 一致
- Update: Sidebar 核心計算規則與 README 同步新品保護說明；新增回歸測試 Fix #10（×5），共 59 項測試通過

## v1.8.10 (2026-09-02)

- Fix: Shop Nature 倍率對應改為精確比對 — 舊版 `str.contains("tourist")` 會把「Non Tourist」誤套 Tourist 倍率（Non Tourist 店 Overstock 上限被 30% 而非 50% 計算），同時 Shop Nature 篩選選「Non Tourist」時實際會排除 Non Tourist 列、誤留 Other 列；修正範圍含 Safety Stock Review（Overstock Cap / OOS Floor）、Overstock Review、OOS Review 與 `_clean_dataframe` 共 5 處，新增共用 `_nature_rate_arr()`
- Change: Safety Stock Review 的月銷預估（Projected Monthly Sold Qty）改為加權混合 — 舊版以 MTD 線性外推（MTD Sold ÷ MTD日數 × 當月日數），月初只有頭幾日數據時嚴重失真且 increase_only 模式下高估永不回落；新公式 = MTD 實績 + 剩餘日數 × P90D 月均（等價 w×MTD外推 + (1−w)×P90D，w = MTD日數/當月日數；P90D 已是月均直接使用），月初以穩定的 P90D 為主、月尾收斂至 MTD；P90D 欄位缺失或個別列缺值時退回純 MTD 線性外推（舊行為）。OOS Review 不受影響（維持 mtd / p90d 手動切換）
- Update: Safety Stock Review RAW 欄序調整 —「Recommendation of new Safety Qty / ND」移至「Safety Qty Change」與「Buyer reply」之間（原本在「Projected Monthly Sold Qty」之後）
- Update: Sidebar 設定、核心計算規則與 README 同步新公式說明；新增回歸測試 Fix #8（倍率精確比對 ×4）與 Fix #9（混合預估 ×4），共 54 項測試通過

## v1.8.9 (2026-09-01)

- Change: Safety Stock Review RAW 改為固定 32 欄白名單 — Brand / SKU / SKU Desc / Buyer / Adj. SST / Vendor MC / Item Status / Launch Date / Item Class / Site Code / Shop Name / OM / Shop Nature / RP Type / Safety Stock (現時) / Recommend Safety Stock / Safety Qty Change / Buyer reply / Shop Monthly Sold Qty (P90D) / Safety VS Monthly Sold Qty / Projected Monthly Sold Qty / Recommendation of new Safety Qty / ND / Overstock Cap (X) / OOS Floor (Y) / D001 Net Stock Qty (CM) / Shop Stock Qty (CM) / Sold Qty (P90D) / Turnday (P90D Qty) / Sold Qty (M-2) / Sold Qty (M-1) / Sold Qty (CM - MTD) / Supply Source；移除 Item_Shop、MCH2、Net Sales、Excess、PO 等欄位

## v1.8.7 (2026-08-28)

- Change: Past 90 Days 0 Sales 篩選定義新增條件 — Sold Qty (P90D) > 0 的記錄一律排除，避免「過去 90 天其實有銷售」造成混淆；無此欄位的輸入檔視同 0（維持原行為）

## v1.8.6 (2026-08-28)

- Change: Past 90 Days 0 Sales 的 RAW 改為固定欄位白名單（23 欄）— Site Code / Shop Name / OM / Shop Nature / Brand / SKU / SKU Desc / Vendor MC / Item Status / Launch Date / Item Class / RP Type / Shop Stock Status / Safety Stock (現時) / Sold Qty (M-2) / Sold Qty (M-1) / Sold Qty (CM - MTD) / Sold Qty (P90D) / Shop Stock Qty (CM) / Shop Stock Qty (LM) / Excess Stock Qty / Shop On Order PO Qty (CM) / Buyer；輸入缺少選填欄位時自動略過不報錯
- Update: 首頁模式說明同步新欄位定義

## v1.8.5 (2026-08-28)

- Fix: 「🧹 釋放記憶體」按鈕修復 — 過去刪除 session_state 後檔案仍掛在 file_uploader 上，st.rerun() 時會即時重新讀取整個 Excel，導致每按一次記憶體不減反增；現以更換 uploader widget key 徹底釋放已上傳檔案
- Fix: 按鈕新增 `st.cache_data.clear()` — transformer 的 `_compute_raw_extra_columns` 模組級快取過去無 TTL／無 max_entries（無限累積 DataFrame 拷貝）且按鈕從未清除
- Fix: `_release_os_memory()` — gc 後呼叫 `malloc_trim` 將已釋放記憶體真正歸還作業系統（單靠 gc.collect() RSS 不會下降），令 Memory Usage 顯示如實反映
- Update: transformer.py 快取加上 `max_entries=4, ttl=3600`，限制長時間運行下的記憶體增長

## v1.8.4 (2026-08-28)

- New: 容器執行優化 — Dockerfile 移除 curl/apt 層，健康檢查改用 Python 內建模組（映像更細、構建更快）
- New: 生產環境運行旗標 — `--server.fileWatcherType=none`（節省記憶體）、`--server.enableWebsocketCompression=false`（降低大數據表傳輸 CPU）、`--browser.gatherUsageStats=false`（停用遙測）
- New: `PYTHONUNBUFFERED=1` — 日誌即時輸出到容器日誌
- New: requirements.txt 固定版本（streamlit==1.51.0 / pandas==2.3.3 / numpy==2.3.4 / openpyxl==3.1.5），確保 Docker 構建可重現
- New: Sidebar 底部新增 Memory Usage 顯示（讀取 /proc/self/status，僅 Linux 容器生效），方便監察容器資源
- Update: 容器運行命令與 Dockerfile 同步；README 擴充容器部署機制與容量建議（≥1GB RAM）

## v1.8.3 (2026-08-28)

- Update: Past 90 Days 0 Sales 定義更新 — Sold Qty (M-2) / (M-1) / (CM - MTD) 三期皆 ≤ 0（0 件或少於 0 件）且 Shop Stock Qty (LM) 與 (CM) 皆 > 0
- Remove: Past 90 Days 0 Sales 模式移除 Excel「Shop SKU」工作表（Site 下拉篩選頁無用）及隱藏的「_SiteList」頁 — 現在只輸出 RAW、Summary by Shop 兩頁
- Update: Streamlit 對應移除 Shop SKU 分頁，Sidebar 說明與摘要卡文字同步新定義

## v1.8.2 (2026-08-27)

- Fix: Past 90 Days 0 Sales 模式 Excel Shop SKU 頁開啟時被 Excel 修復移除公式 — FILTER 動態陣列公式加上 `_xlfn.` 前綴（Excel 檔格式中 2007 後新增函數必需），避免開啟時被當作未定義 UDF 而移除

## v1.8.1 (2026-08-26)

- New: 新增「Past 90 Days 0 Sales」分析模式 — 篩選「過去 90 日零銷售且店舖仍有存貨（Shop Stock Qty LM 與 CM 皆 > 0）」之 SKU×Shop 記錄
- New: `transform_p90d_zero_sales()`, `_build_p90d_zero_sales_by_shop_summary()`, `_p90d_raw_columns()`, `generate_excel_p90d_zero_sales()` in transformer.py
- New: 輸出 3 個工作表 — RAW（移除所有 Value 及 D001 欄位，保留 SKU Desc/Shop Name）、Summary by Shop（各店去重 SKU 數 + LM/CM 店舖庫存總數 + 總計列）、Shop SKU（頂部 Site 下拉篩選，以 FILTER 動態陣列隨選擇更新）
- New: Streamlit 新增模式選項、三頁結果表與下載按鈕、Sidebar 說明

## v1.8.0 (2026-07-24)

- New: 簡化版 Dashboard 新增有賣VS有貨指標 — CM <50% / <30% SKU 數卡 + CM 完全無貨 SKU 卡 + 三期（M-2/M-1/CM）比率區間分佈表（Excel + Streamlit）
- New: `_build_sell_through_band_summary()` in transformer.py — 有賣VS有貨比率區間分佈表（<30%/30-50%/50-70%/≥70%/無貨，三期並排）
- Fix: New sheet `Low 有賣VS有貨 (CM<50%)` 標記口徑 — 無貨 SKU（有貨店舖=0）不再當 0% 標 Y，只標有貨且比率<50%（實測 21Jul 數據 Y 由 692 → 651）
- Update: 簡化版 Excel + Streamlit Dashboard row3 擴充為 4 卡（低存貨 SKU 總數／<50%／<30%／完全無貨），Item Class 分類表下移
- Update: `generate_excel_stock_impact_simplified()` 新增 `sku_soh_summary` 參數，避免重複 enrich
- Update: `_write_stock_impact_dashboard_simplified()` 新增 `sku_soh_summary` 參數；分佈表放 row 15，Item Class 表移至分佈表之後

## v1.7.9 (2026-07-24)

- Update: 簡化版 Excel 對齊 Joseph 格式 — RAW 擴充至 38 欄（Total Stock Qty/有貨店舖/有賣店舖/Eff Price/Price Tier/SOH Tier）
- New: 簡化版新增「New」sheet（SKU 級 SOH Tier 分佈 + 有賣VS有貨比率），移除 NDRF Status 欄
- Update: 低存貨門檻預設 300 → 1000（完整版 + 簡化版，使用者仍可在 UI 調整）
- Update: Dashboard 低存貨卡文字改為動態顯示實際門檻
- New: `_enrich_raw_joseph()`, `_build_sku_soh_tier_summary()`, `_write_new_sheet()` in transformer.py

## v1.7.8 (2026-07-22)

- New: Stock Impact Dashboard & 簡化版 — 新增低存貨分析：🔴 低存貨 SKU 總數指標卡 + 按 Item Class 分類的低存貨 SKU 隻數表格（空白 Item Class 歸入「New SKU」）
- Excel 完整版: Dashboard 新增第四排指標卡 + Item Class 分類表（在 Top 5 Buyer 之後）
- Excel 簡化版: Dashboard 新增第三排指標卡 + Item Class 分類表
- Streamlit: 兩個 Dashboard 模式均同步顯示低存貨指標卡與 Item Class 分類表

## v1.7.7 (2026-07-21)

- 

## v1.7.6 (2026-07-11)

- 

## v1.7.5 (2026-07-10)

- 

## v1.7.4 (2026-07-09)

- New: NDRF 月份對比模式 — 對比兩個月份各店舖的 Carry SKU、RF SKU、ND With Stock SKU 數量
- New: `transform_ndrf_comparison()`, `generate_excel_ndrf_comparison()` in transformer.py
- New: 支援單一檔案含 Month 欄位，使用者選取兩個月份做對比
- New: 輸出 Excel — 月份對比 (By Shop)、Adj. SST 樞紐表 (x2)、SKU 明細、RAW
- New: SKU 明細包含 SKU Desc、Shop Name、Adj. SST 及兩月份 RP Type/Stock Qty 對照

## v1.7.3 (2026-07-09)

- 

## v1.7.2 (2026-07-08)

- 

## v1.7.0 (2026-07-07)

- Breaking: 取消 Site 層級缺貨影響分析 — Excel 及 UI 移除 By Site
- Simplify: Brand/Buyer/Category 彙總移除 4 個損失欄位（最大銷售損失(M-2)、最大銷售損失(P90D)、總銷售損失(M-2)、總銷售損失(P90D)）
- Simplify: SKU 跨 Nature 調貨建議移除 Tourist損失_M2、Tourist損失_P90D
- Simplify: by-SKU 缺貨診斷移除 Tourist損失_M2、Tourist損失_P90D、Mix損失_M2、Mix損失_P90D
- Fix: Dashboard 「Mix 可釋放總量」重複 → 改為「Tourist 平均Turnday」; 「總缺貨影響行數」→「Mix 平均Turnday」
- Update: Excel sheets 10→9; Streamlit tabs 7→6
- Update: `version.py` 1.6.2 → 1.7.0

## v1.6.2 (2026-07-07)

- Fix: Stock Impact Analysis 在 98%「調整格式中...」crash — 修復 progress bar 倒退問題
- Root cause: `_write_inventory_distribution_sheet` 內部 progress 推進到 0.93，但外層下一個步驟設為 0.82，導致進度倒退（97.2% → 92.8%），可能觸發 Streamlit 內部例外
- Fix: 將 `_write_inventory_distribution_sheet` 內部 progress 限制在 [0.79, 0.819] 範圍
- Fix: 將 `_write_sku_allocation_sheet` progress 從 0.78 修正為 0.76（不得超越外層 0.77）
- Fix: 將 `_write_sku_stock_diagnosis_sheet` 內部 progress 從 [0.74, 0.77] 移位至 [0.771, 0.789]
- Fix: 所有 `generate_excel_*` 函式在 `wb.save()` 前新增「正在儲存 Excel 檔案...」進度提示
- Fix: `_write_metric_cards` 的 progress 值改為可配置參數 `progress_pct`（預設 0.95）
- Update: `version.py` 1.6.1 → 1.6.2

## v1.6.1 (2026-07-07)

- Upgrade: Stock Impact Dashboard 從「缺貨焦點」升級為「存貨分佈分析」
- Why: 高銷售 Tourist 店無貨、Non Tourist 店卻大量囤積；Mix 店舖只需保留 7-14 日 Turnday 存貨。資料驗證 Mix `>30日` 過剩存貨 96,834 件，按 14 日標準可釋放 84,320 件；688 個 SKU 同時 Tourist 缺貨 + Non Tourist 過剩
- New: 每列新增 `Turnday (Days)`、`Mix Turnday Band`（<7日/7-14日/14-30日/>30日/無銷售有存貨）、`Mix Excess Stock`（Mix 可釋放存貨 = max(0, Shop Stock − P90D/30×14)）
- New: `_build_inventory_distribution_summary()` — 3 表存貨分佈彙總（Mix Turnday 分級 / Nature 存貨對比 / 存貨失衡 SKU）
- Upgrade: `_build_sku_allocation_summary()` 改用「過剩存貨」(Mix>14日 / Non Tourist>30日) 而非全部存貨；新增可調貨建議量 = min(Tourist 缺貨損失, 其他過剩存貨)
- Upgrade: Dashboard metric cards 重做為「存貨分佈焦點」（Tourist 缺貨 / Non Tourist 過剩 / Mix 可釋放 / 存貨失衡 SKU 數）
- New: Excel 新增「Inventory Distribution」工作表（Mix Turnday 分級 + Nature 對比 + 失衡 SKU），共 10 個工作表
- New: UI 新增「📊 存貨分佈」tab（優先顯示）
- Update: `version.py` 1.6.0 → 1.6.1

## v1.6.0 (2026-07-07)

- Breaking: **Sales Decline Detection 模式完全移除**，改為全新「Stock Impact Analysis」模式 — 缺貨銷售影響分析
- Why: 舊模式只比對 Sold Qty 三期時間序列，完全未使用任何 Stock 欄位，無法回答「為何衰退」。資料驗證證實 Tourist 店舖 Shop Stock (CM)=0 時，平均 Sold 從 5.58 降至 0.31（無貨就無銷售）
- New: `transform_stock_impact()`, `_add_stock_impact_columns()`, `_build_stock_impact_summary()`, `_build_sku_allocation_summary()`, `generate_excel_stock_impact()`, `_write_oos_detail_sheet()`, `_write_sku_allocation_sheet()`, `_write_stock_impact_dashboard()` in transformer.py
- New: 分析 Shop Stock Qty (M-2/M-1/CM) = 0 對 Sold Qty 的影響，判定缺貨模式（長期缺貨/間歇缺貨/恢復供貨/無缺貨）
- New: 缺貨銷售損失雙基準並列 — 以 Sold Qty (M-2) 為需求基準 vs 以 Shop Monthly Sold Qty (P90D) 90 天月均為基準
- New: Shop Nature 優先級 — Tourist > Mix > Non Tourist，所有彙總按 Tourist 缺貨嚴重度排序
- New: SKU 級跨 Nature 調貨建議 — Tourist 店舖缺貨但 Non-Tourist/Mix 仍有存貨的 SKU，揪出存貨配置不當
- New: 預設只分析 Warehouse SKU（Vendor 無 D001 倉庫概念），提供 checkbox 可關閉篩選
- New: 影響判定只計算 RP Type = RF 的店舖（排除 ND 店舖），符合「只計 RF 店舖」需求；RP Type 正規化（strip + upper）容錯髒資料
- New: Excel 輸出包含 RAW、OOS Impact Detail、By Site、By Brand、By Buyer、By Category、SKU Allocation、SKU Stock Diagnosis、Stock Impact Dashboard 共 9 個工作表
- New: SKU Stock Diagnosis 工作表 — by-SKU 缺貨診斷（Tourist + Mix 缺貨 SKU），含 D001 倉庫三期貨量 (M-2/M-1/CM)、店舖總存貨三期、D001 狀態分類（🟧 倉庫有貨但店舖缺貨 = 補貨問題｜⬜ 源頭斷貨 = 倉庫也斷貨）
- Remove: `transform_decline()`, `_add_decline_columns()`, `_build_decline_summary()`, `generate_excel_decline()`, `_write_decline_*()`, `DECLINE_CATEGORIES`, `_classify_severity`, `_DECLINE_WARNING_COLS` 全數移除
- Update: `version.py` 1.4.17 → 1.6.0

## v1.5.1 (2026-07-06)

- New: Sales Decline Detection 模式 — 銷售趨勢衰退分析
- New: `transform_decline()`, `_add_decline_columns()`, `_build_decline_summary()`, `generate_excel_decline()`, `_write_decline_detail_sheet()`, `_write_decline_dashboard()` in transformer.py
- New: 比對 Sold Qty (M-2) → (M-1) → 預估 MTD 三期的銷售趨勢，判定連續衰退
- New: 分級警告 — 輕度 (10-20%) / 中度 (20-50%) / 重度 (≥50%)
- New: 多維度分析 — By Site / By Brand / By Buyer / By Category (Adj. MCH1)，以 Tab 切換
- New: Excel 輸出包含 RAW、Decline Warning Detail、By Site、By Brand、By Buyer、By Category、Sales Decline Dashboard 共 7 個工作表
- New: MTD 日期選擇與自動正規化（Sold Qty CM-MTD → 預估全月銷售）
- Update: RAW_COLUMN_ORDER_NAMES 新增 6 個衰退相關欄位

## v1.4.17 (2026-06-24)

- Fix: ND SKU Dashboard 的影響採購人員數/品牌總數/SKU總數改為只計 ND 受影響列（不再計入非 ND 列，避免重複或虛增）
- New: 新增「預計另有安排總數量」指標（Vendor 另有安排之庫存數量總和），與「預計可退倉總數量」並列

## v1.4.16 (2026-06-24)

- Update: SKU 精簡 Review 區分 Supply Source — 只有 Warehouse 貨可退倉，Vendor 貨標記「另有安排」(transfer=0)
- Update: 彙總表分類改為 Supply Source × Shop Stock Status 雙層（如 Warehouse - Overstock、Vendor - Normal）
- Update: By Shop 新增 Warehouse 退倉行數 / Vendor 另有安排行數 / Warehouse SKU 數量欄位
- Update: Dashboard 與 UI metric cards 新增 Warehouse 可退倉 / Vendor 另有安排行數指標

## v1.4.15 (2026-06-24)

- New: SKU 精簡 Review 模式 — 針對 RP Type 為 ND 的 SKU 建議全數退倉（不再限定 Overstock 狀態）
- New: `transform_nd()`、`_add_nd_recommendation_columns()`、`_build_nd_by_shop_summary()`、`generate_excel_nd()` in transformer.py
- New: 彙總表依 ND SKU 的實際 Shop Stock Status 動態分類（如 ND - Overstock / ND - Normal / ND - OOS）
- New: 輸出 RAW、Shop Stock Status、By Shop、ND SKU 數據分析摘要四張工作表
- 保留 RP Type=ND 但 Shop Stock Qty=0 的列（退倉量為 0），資訊透明不漏列

## v1.4.14 (2026-06-23)

- 

## v1.4.13 (2026-06-18)

- 

## v1.4.11 (2026-06-17)

- 

## v1.4.10 (2026-06-15)

- 

## v1.4.9 (2026-06-11)

- 

## v1.4.8 (2026-06-09)

- 

## v1.4.7 (2026-06-08)

- Rename: "Combined Review" mode renamed to "Safety Stock Review" across UI and docs
- Update: Sidebar「分析模式說明」與「核心計算規則」補充 Safety Stock Review 功能描述
- Update: README.md 同步更新模式名稱與說明 

## v1.4.6 (2026-06-04)

- 

## v1.4.5 (2026-06-03)

- 

## v1.4.4 (2026-06-02)

- 

## v1.4.3 (2026-06-01)

- 

## v1.4.2 (2026-05-31)

- 

## v1.4.1 (2026-05-29)

- 

## v1.5.0 (2026-05-28)

- New: Comprehensive README.md with full project documentation
- Update: Sidebar now reflects all three analysis modes (Overstock Review, OOS Review, Combined Review)
- Update: Sidebar adds OOS-specific required fields and calculation rules
- Update: Sidebar操作流程 extended to 6 steps covering mode selection and parameter tuning

- New: OOS Review mode — analyze OOS (0 Stock), Potential OOS (<7 Turnday), and Normal (Safety Qty Insufficient) conditions
- New: Mode selector (Overstock Review / OOS Review / Combined Review) at top of UI
- New: MTD date input for OOS projected monthly sold calculation
- New: OOS-specific output sheets (RAW, Shop Stock Status, By Shop, OOS庫存數據分析摘要)
- New: `transform_oos()`, `_add_oos_recommendation_columns()`, `_build_oos_by_shop_summary()`, `generate_excel_oos()` in transformer.py
- Chore: Session state separation between Overstock and OOS processing
- Chore: Combined Review mode placeholder with "Coming Soon" message

## v1.3.1 (2026-05-28)

- 

## v1.2.1 (2026-05-26)

- 

## v1.1.4 (2026-05-25)

- 

## v1.1.3 (2026-05-24)

- 

## v1.1.2 (2026-05-23)

- Fix: Streamlit deployment on Python 3.14 (use `>=` deps, update deploy `python_version` to 3.14, upgrade Docker to 3.13-slim)
- Fix: File-switch upload does not reload data when same file name is re-uploaded
- Fix: SKU float-string conversion retains decimal place (e.g. `"123.0"`)
- Fix: Progress bar regression — `_cb_transform` no longer prints before transform
- Fix: Align deploy `python_version` with Dockerfile base image
- Fix: numpy deprecation warning on `np.full` without explicit dtype
- Fix: Missing optional column warning only shown in dashboard, not on initial transform
- Fix: Empty filter result raises clear error instead of crashing
- Fix: SKU conversion crash on non-numeric values (safe int parsing)
- Fix: Empty file handling with clear error message
- Fix: IndexError when summary total row is missing (both app.py and transformer.py)
- Fix: Redundant session state condition in file loading
- Fix: Column prefix matching ambiguity (sorted + exact-space matching)
- Fix: Overlapping mask safety in transfer quantity calculation (explicit mutual exclusion)
- Fix: Transfer total consistency between dashboard and Excel (read from summary total row)
- Fix: Excel write performance with batched row appends
- Fix: Progress bar duplicate trigger at boundary
- Cleanup: Remove outdated i14-calculator/ directory
- Chore: Pin dependency versions in requirements.txt

## v1.0.1 (2026-05-22)

- 初始版本
- I14 報表計算工具上線
- 支援 SKUxShop 資料上傳、驗證、分類統計、樞紐分析與 Excel 下載
