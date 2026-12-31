# -*- coding: utf-8 -*-
"""使用說明頁的任務導向選型資料、30 秒速覽與易混淆模式對照表。

僅存放顯示與導覽文案，不涉及任何資料計算或 Excel 輸出契約。
"""

CATEGORY_TRANSFER = "🚚 調貨與轉貨"
CATEGORY_SAFETY = "🔒 安全庫存"
CATEGORY_SIMPLIFY = "✂️ 商品精簡與退倉"
CATEGORY_HEALTH = "📦 庫存健康與零銷售"
CATEGORY_TOOLS = "📊 月份對比與 RAW 工具"

CATEGORY_OPTIONS = [
    "全部模式（25）",
    CATEGORY_TRANSFER,
    CATEGORY_SAFETY,
    CATEGORY_SIMPLIFY,
    CATEGORY_HEALTH,
    CATEGORY_TOOLS,
]

# 鍵值與 views/usage_page.py 的 MODES 標題完全一致
MODE_QUICK_INFO = {
    "📦 Overstock Review": {
        "mode_name": "Overstock Review",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "查過剩庫存",
        "when": "快速找出 P90D 零銷售或庫存超過月均銷量兩倍的過剩品項，並估算可轉出貨量。",
        "diff": "只看過剩品項；若要全面同時調整高／低 Safety Stock，請改用「Safety Stock Review」。",
        "input_tip": "需含共用必要欄位（Buyer／Brand／SKU／Shop Stock Status）。",
        "first_sheet": "異常庫存數據分析摘要 → By Shop",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。",
    },
    "🚨 OOS Review": {
        "mode_name": "OOS Review",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "查缺貨與潛在缺貨",
        "when": "快速篩選 0 庫存、周轉不足 7 天及 Safety 不足的缺貨品項，支援 MTD 月度預估。",
        "diff": "著重列出缺貨清單；若要追查缺貨造成的銷售損失與倉庫斷貨原因，請用「Stock Impact Analysis」。",
        "input_tip": "建議包含 `Sold Qty (CM - MTD)`、`Adj. Safety Stock`、`Shop Nature`。",
        "first_sheet": "OOS庫存數據分析摘要 → By Shop",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。\n建議欄位（缺少時顯示提示）：`Sold Qty (CM - MTD)`、`Adj. Safety Stock`、`Shop Nature`。",
    },
    "📋 Carry SKU Review": {
        "mode_name": "Carry SKU Review",
        "category": CATEGORY_TOOLS,
        "accent": "accent-slate",
        "pill_class": "pill-slate",
        "tag": "單月經營 SKU 結構",
        "when": "盤點各店舖實際 Carry SKU 數（自動排除 ND 且 0 庫存誤差列），按 RF／ND 與零銷售交叉統計。",
        "diff": "只看單一月份；若要比較兩個月份的 Carry／RF／ND 增減，請用「NDRF 月份對比」。",
        "input_tip": "上傳單一月份的 By SKUxShop 報表即可。",
        "first_sheet": "Carry SKU 分析摘要 → Summary",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。",
    },
    "✂️ SKU 精簡 Review": {
        "mode_name": "SKU 精簡 Review",
        "category": CATEGORY_SIMPLIFY,
        "accent": "accent-violet",
        "pill_class": "pill-violet",
        "tag": "ND 貨品退倉清單",
        "when": "針對所有 RP Type＝ND 的品項評估退倉：Warehouse 貨建議全數退倉，Vendor 貨標記「另有安排」。",
        "diff": "只做退倉判斷、不出調貨單；若要把 ND 貨轉去其他 RF 店舖，請用「ND SKU with Stock Review(轉貨模式)」或「ND 清貨轉貨(同 OM)」。",
        "input_tip": "來源檔需有 `RP Type` 與 `Supply Source`。",
        "first_sheet": "ND SKU數據分析摘要 → By Shop",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。",
    },
    "✂️ 店舖精簡SKU模式": {
        "mode_name": "店舖精簡SKU模式",
        "category": CATEGORY_SIMPLIFY,
        "accent": "accent-violet",
        "pill_class": "pill-violet",
        "tag": "全店精簡回覆表",
        "when": "為全線或多間店舖製作精簡 SKU 回覆表，依每間店自身的件數與金額 Top 80%／70% 給出 SCT 參考建議。",
        "diff": "不含「同 Shop Nature 對比」；若只想針對單一店舖（或指定多店群組）並與同 Nature 比較，請用「店舖精簡SKU模式(指定店舖)」。",
        "input_tip": "側欄可選 Top 80%／70%、分組維度（預設 MCH2）、數據截止日及 SCT 建議自動填寫。",
        "first_sheet": "說明 → Summary → Export",
        "required_cols": "共用必要欄位 + `Sold Qty (P90D)` + `Shop Stock Qty (LLM)／(LM)／(CM)` 至少一欄。\n金額口徑需 `Net Sales (M-2)／(M-1)／(CM - MTD)`（缺欄時只輸出件數判定並列 warning）。",
    },
    "🏪 店舖精簡SKU模式(指定店舖)": {
        "mode_name": "店舖精簡SKU模式(指定店舖)",
        "category": CATEGORY_SIMPLIFY,
        "accent": "accent-violet",
        "pill_class": "pill-violet",
        "tag": "單店／群組＋同 Nature 對比",
        "when": "只輸出指定單店（或合併多間同區店舖成群組）的精簡回覆表，同時比對「本店 Top N%」與「同 Shop Nature Top N%」。",
        "diff": "會額外計算 16 種情況表與支援上載 Must Carry 清單；全線一次過出表請用「店舖精簡SKU模式」。",
        "input_tip": "須指定 Site Code（單店或多店群組），可選上傳 Must Carry SKU List（.xlsx）。",
        "first_sheet": "說明 → Summary → Export（預設只顯示回覆所需 30 欄）",
        "required_cols": "同「店舖精簡SKU模式」+ `Site Code`。\n`Shop Nature` 缺欄時 Nature 判定留空不停止；分組欄（MCH2／MC／Adj. SST）缺欄時自動按序退回。",
    },
    "🏬 Shop Nature SKU結構分析": {
        "mode_name": "Shop Nature SKU結構分析",
        "category": CATEGORY_SIMPLIFY,
        "accent": "accent-violet",
        "pill_class": "pill-violet",
        "tag": "Tourist／Mix／Non Tourist 寬度與區域限定",
        "when": "內部管理層專用：拆解 Tourist／Mix／Non Tourist 三類店舖理想 SKU 寬度、找出單一 Nature 集中 SKU 及其他 Nature 錯配庫存，並附 Adj. SST（Private Label 優先）、Cate／MCH2 與三期平均庫存估算 GMROI。",
        "diff": "善用 By SKUxShop 逐店明細做跨 Shop Nature 結構分析（全公司總盤與真實 GP$ 請用 By SKU 專案；發給前線店舖填表請用不含成本毛利的「店舖精簡SKU模式」）。",
        "input_tip": "支援一次上傳全線 80 萬行，亦推薦按 Cate／MCH 分批上傳全線約 90 間店舖（約 10 萬行，含 Value 欄，結果 100% 一致且更快）。",
        "first_sheet": "說明 → Shop Nature 總覽 → Shop Nature × MCH2 → 區域／Nature限定 SKU",
        "required_cols": "共用必要欄位 + 建議含 `Shop Nature`、`Shop Stock Value (CM)/(LM)/(LLM)`、`D001 Stock Qty`、`Net Sales (M-2)/(M-1)/(CM - MTD)`、`Adj. SST`、`Adj. MCH1`、`MCH2`、`Launch Date`。",
    },
    "📊 NDRF 月份對比": {
        "mode_name": "NDRF 月份對比",
        "category": CATEGORY_TOOLS,
        "accent": "accent-slate",
        "pill_class": "pill-slate",
        "tag": "兩月份 RF／ND 變化",
        "when": "對比兩個月份各店舖的 Carry SKU、RF SKU 與 ND With Stock SKU 數量變化，附 Adj. SST 及 MCH1 交叉對比。",
        "diff": "只看 SKU 數量的 RF／ND 結構變化；若要追蹤多月份 Safety Stock 數值與生意影響，請用「Safety Stock 月度變化分析」。",
        "input_tip": "來源檔需包含兩個月份資料及 `Month` 欄。",
        "first_sheet": "月份對比 (By Shop) → Adj. SST 樞紐對比",
        "required_cols": "共用必要欄位 + `Month`、`RP Type`、`Shop Stock Qty (CM)`、`Adj. SST`、`Site Code`。",
    },
    "🔒 Safety Stock Review": {
        "mode_name": "Safety Stock Review",
        "category": CATEGORY_SAFETY,
        "accent": "accent-emerald",
        "pill_class": "pill-emerald",
        "tag": "全面調整 Safety 首選",
        "when": "全面檢視全線店舖×SKU 的安全庫存是否過高或不足，支援五種情景預設（平季／推廣前後／旺季前後）與指定全線總量分配。",
        "diff": "日常檢討及調整 Safety 的主力模式；若想先由「調貨事件」切入追查 Safety 成因，請用「Safety Stock x NetStock Review」。",
        "input_tip": "可直接套用情景預設，或調整「只可增加／可加可減」與三類店舖目標周轉天數即可執行。",
        "first_sheet": "店務同事先看「店舖問題 SKU」；管理層／採購先看「SUMMARY」",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`（建議含 `Adj. Safety Stock`、`Shop Nature`、`Launch Date`）。",
    },
    "💰 GMROI Safety Review": {
        "mode_name": "GMROI Safety Review",
        "category": CATEGORY_SAFETY,
        "accent": "accent-emerald",
        "pill_class": "pill-emerald",
        "tag": "GMROI DOS 封頂 × 4 大紅燈監察",
        "when": "支援以約 500 隻 SKU × 95 間店舖分批檢視：反推估算 GP% 與全線 GMROI，對超過目標 DOS 上限的店舖 Safety 封頂，並自動列出 4 大風險警示 Top 30。",
        "diff": "比「Safety Stock Review」多出 GMROI 財務紅線封頂、D001 緩衝池比率檢查及 RP／Buyer／店舖三方行動清單；只要完整 SKU 帶齊全線店舖，分批與全盤結果 100% 一致。",
        "input_tip": "推薦按 Buyer／Brand／MCH2 匯出約 300–600 隻 SKU（含全線約 95 店）上傳，速度極快。",
        "first_sheet": "說明與工作表指引 → 紅燈異常總覽 Top 30 → SKU級 GMROI與D001摘要",
        "required_cols": "共用必要欄位 + 建議含 `Shop Stock Value (CM)/(LM)/(LLM)`、`D001 Stock Qty`、三個月 `Net Sales`、`Adj. Safety Stock`、`RP Type`、`Shop Nature`。",
    },
    "📦 Stock Impact Analysis": {
        "mode_name": "Stock Impact Analysis",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "完整缺貨損失與配置診斷",
        "when": "深入分析三期缺貨對銷售造成的損失、區分倉庫斷貨與補貨問題，並找出低存貨與跨 Nature 配置失衡的 SKU。",
        "diff": "分析維度最齊全但報表較大；若只需快速看各 SKU 三期存貨與銷售趨勢，請用「Stock Impact Analysis (簡化)」。",
        "input_tip": "預設只分析 Warehouse SKU，可在參數區切換納入 Vendor。",
        "first_sheet": "Dashboard → SKU 月銷量和存量分析 → by-SKU 缺貨 Review",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`（以及三期庫存／銷量與 D001 欄位）。",
    },
    "📦 Stock Impact Analysis (簡化)": {
        "mode_name": "Stock Impact Analysis (簡化)",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "快速看三期存貨與銷售",
        "when": "輕量版缺貨影響分析，快速檢視各 SKU 的 M-2／M-1／MTD 三期 D001 存貨、店舖總存貨及總銷售趨勢。",
        "diff": "只輸出 4 張精簡工作表、運算較快；需要詳細跨 Nature 調貨與低存貨分配決策時，請用完整版「Stock Impact Analysis」。",
        "input_tip": "上傳標準 By SKUxShop 來源檔即可。",
        "first_sheet": "Stock Impact Dashboard → SKU Monthly Sales&Store",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。",
    },
    "📉 Past 90 Days 0 Sales": {
        "mode_name": "Past 90 Days 0 Sales",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "嚴格四期零銷售清單",
        "when": "匯出精簡 23 欄明細，嚴格篩選 M-2／M-1／MTD／P90D 全部 ≤ 0 且 LM 與 CM 皆有存貨的記錄。",
        "diff": "純粹列出明細＋按店彙總；若要給店舖填寫 Top 10 回覆表，請用「P90D 0 Sales Review(Shop回覆)」。",
        "input_tip": "須包含三個月銷量欄與 LM／CM 庫存欄。",
        "first_sheet": "Summary by Shop → RAW",
        "required_cols": "共用必要欄位 + `Sold Qty (M-2)`、`Sold Qty (M-1)`、`Sold Qty (CM - MTD)`、`Shop Stock Qty (LM)`、`Shop Stock Qty (CM)`、`Site Code`。",
    },
    "📦 P90D 0 Sales Review(Shop回覆)": {
        "mode_name": "P90D 0 Sales Review(Shop回覆)",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "店舖 Top 10 回覆表",
        "when": "統計各店 90 日真坐貨零銷售，自動抽出每間店庫存最高 Top 10（附空白回覆欄），並列出最多店舖積壓的 Top 20 SKU 與 Block 數統計。",
        "diff": "只抽每店 Top 10 給店舖回覆；若店舖想查閱自身全部零銷售 SKU，請用「P90D 0 Sales Review(個別店舖)」。",
        "input_tip": "可切換分類維度（MAKE UP／Item Class／Adj. MCH1 及交叉維度），Top 10 預設不含 MAKE UP。",
        "first_sheet": "By Shop → 店舖90日零銷售Top 10 SKU回覆 → 最多店舖無銷售SKU",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`（另需 `Shop Stock Qty (LM)`／`(CM)`；`LLM` 欄存在時一併納入 90 日真坐貨準則）。",
    },
    "📦 P90D 0 Sales Review(個別店舖)": {
        "mode_name": "P90D 0 Sales Review(個別店舖)",
        "category": CATEGORY_HEALTH,
        "accent": "",
        "pill_class": "",
        "tag": "單店全部零銷售明細",
        "when": "供個別店舖查閱自身全部 90 日零銷售 SKU（包括 MAKE UP 與 Non-MAKE UP，不設 Top 10 上限與回覆欄）。",
        "diff": "不設 Top 10 上限、固定按 MAKE UP 統計；若要收店舖 Top 10 回覆或看 Block 數統計，請用「(Shop回覆)」版。",
        "input_tip": "適合直接匯出給單店或區經理查閱完整滯銷清單。",
        "first_sheet": "By Shop → 店舖90日零銷售ALL SKU",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`（另需 `Shop Stock Qty (LM)`／`(CM)`；`LLM` 欄存在時一併檢核）。",
    },
    "🚚 P90D 0 Sales Review(轉貨模式)": {
        "mode_name": "P90D 0 Sales Review(轉貨模式)",
        "category": CATEGORY_TRANSFER,
        "accent": "",
        "pill_class": "",
        "tag": "派貨型 · 清 0 銷售死貨",
        "when": "把指定店舖的「90 日真坐貨零銷售」庫存全數轉出，按銷量比例派給全線有銷售記錄的非 ND 店舖（不分 OM）。",
        "diff": "只轉「零銷售」且非 90 天內新品；若要清走 ND 貨品（即使仍有少量銷售），請用「ND SKU with Stock Review(轉貨模式)」。",
        "input_tip": "上傳後須先勾選轉出店舖；預設「按件數自動集中」避免分拆太多箱，可選「補到 14 日」封頂。",
        "first_sheet": "說明 → 轉貨單 → SKU 轉貨彙總",
        "required_cols": "共用必要欄位 + `Site Code`、`SKU`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`（`Site Code × SKU` 不可重複）。",
    },
    "🚚 ND SKU with Stock Review(轉貨模式)": {
        "mode_name": "ND SKU with Stock Review(轉貨模式)",
        "category": CATEGORY_TRANSFER,
        "accent": "",
        "pill_class": "",
        "tag": "派貨型 · 清 ND（不分 OM）",
        "when": "把指定店舖的「RP Type＝ND」有庫存貨品全數轉出（不論有無銷量），按銷量比例派給全線有銷售的 RF 店舖（不分 OM）。",
        "diff": "屬派貨型、不分 OM；若只希望配給「同一個 OM」且真正有 Safety 缺口的 RF 店，請改用「ND 清貨轉貨(同 OM)」。",
        "input_tip": "上傳後須勾選轉出店舖，必要時可先用 MCH 篩選排除特定大類；如只想轉走部分庫存，可於步驟五指定「目標轉走件數」（例如現有 10 件、只轉 4 件）。",
        "first_sheet": "說明 → 轉貨單 → SKU 轉貨彙總",
        "required_cols": "共用必要欄位 + `Site Code`、`SKU`、`RP Type`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`（`RP Type` 缺失即停止；`Site Code × SKU` 不可重複）。",
    },
    "🚚 ND 清貨轉貨(同 OM) (轉貨模式)": {
        "mode_name": "ND 清貨轉貨(同 OM) (轉貨模式)",
        "category": CATEGORY_TRANSFER,
        "accent": "accent-amber",
        "pill_class": "pill-amber",
        "tag": "需求型 · 同 OM 清 ND 補缺",
        "when": "清理指定店舖的 ND 庫存，並只補貨給「同一個 OM」內真正有 Safety 缺口（含在途計算）的 RF 店舖，避免跨 OM 調貨。",
        "diff": "接收店必須有缺口（否則保留原店）；若是退倉／換季必須強行清空全店 SKU，請改用「強制清貨（全 SKU）」。",
        "input_tip": "預設「只清無銷量 ND」；可切換「全部 ND」、勾選 RF 過剩作來源、設定每來源最多接收店數及合併轉貨單。",
        "first_sheet": "說明 → 轉貨單（或合併轉貨單）→ 接收店舖彙總",
        "required_cols": "共用必要欄位 + `Site Code`、`SKU`、`RP Type`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`Adj. Safety Stock`（`OM` 選填，缺欄時全部視為同組）。",
    },
    "🧹 強制清貨（全 SKU） (轉貨模式)": {
        "mode_name": "強制清貨（全 SKU） (轉貨模式)",
        "category": CATEGORY_TRANSFER,
        "accent": "accent-amber",
        "pill_class": "pill-amber",
        "tag": "需求型 · 退倉／換季強制清空",
        "when": "退倉、換季或轉陳列時，把指定店舖的庫存盡量清空（ND 全清、RF 出 Safety 以上），接收店無須有缺口，只要未達容量上限即可收貨。",
        "diff": "接收店可能收到高於 Safety 的貨量；日常常規清 ND 而不擾亂正常店舖庫存，請用「ND 清貨轉貨(同 OM)」。",
        "input_tip": "配對範圍預設「同一個 OM」，若清不完可切換「跨 OM」提高清出率。",
        "first_sheet": "說明 → 轉貨單 → 轉出店舖彙總",
        "required_cols": "共用必要欄位 + `Site Code`、`SKU`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`RP Type`、`Adj. Safety Stock`（`OM` 選填）。",
    },
    "✨ 智能情景調撥 (轉貨模式)": {
        "mode_name": "智能情景調撥 (轉貨模式)",
        "category": CATEGORY_TRANSFER,
        "accent": "accent-fuchsia",
        "pill_class": "pill-fuchsia",
        "tag": "智能分流 · 已引入 AI 協助 · 同步對比同／跨 OM",
        "when": "無須手動挑轉出店，由系統按每個 SKU 的 D001 有貨／無貨自動分流四大情景（守 Safety 均衡、破 Safety 均衡、集中銷售、均分件數不看銷量），已引入 AI 協助為 D001 無貨 SKU 建議合適情景，並一次比較「純同 OM」與「跨 OM（同 OM 優先）」。",
        "diff": "結合 KiLo Reallocation 規則與 I14 倉庫／在途欄位：情景 1 嚴守調後（淨＋在途）≥ Safety 防返貨；情景 2 破 Safety 均衡留 2 件保底；情景 3 零銷全出、低銷標準集中予高銷店；情景 4 不看銷量按件數均分（達上限件數預設 10 件一律不接收、同層級轉出店按 Turnday 由高至低輪流出貨，每輪最多出給 2 間便輪到下一間、未開業新店不參與）；預設限制澳門 HD／Windy 不去香港，可選開啟「允許澳門調貨至香港」（全部或指定 SKU）由澳門調回香港。",
        "input_tip": "D001 門檻預設 0 件（可自訂），無貨策略可選平均分配或集中銷售，亦可手動鎖定單一情景試算或指定關注優先店舖；預設每間轉出店每個 SKU 最多轉出至 2 間接收店（硬上限，可調 3／5 間或不限），多 SKU 時優先併箱複用已配對路線。",
        "first_sheet": "方案對比摘要 → SKU 情景與對比總表 → 轉貨單（同OM版／跨OM版-同OM優先）",
        "required_cols": "共用必要欄位 + `Site Code`、`SKU`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`RP Type`、`Adj. Safety Stock`（建議含 `D001 Net Stock Qty (CM)`、`OM`、`Shop On Order PO Qty (CM)`、`Shop Pending Receive`）。",
    },
    "🔄 Stock Checking（調貨檢查）": {
        "mode_name": "Stock Checking",
        "category": CATEGORY_TRANSFER,
        "accent": "",
        "pill_class": "",
        "tag": "遊客區缺貨自動調撥",
        "when": "當 D001 貨量偏低且遊客區（Tourist）整體周轉不足 14 日時，自動由 Non Tourist → Mix 店舖調撥超額庫存補足。",
        "diff": "專注單向調貨檢查、不審查 Safety 設定；若要同時審查 Safety、比較「不限 OM vs 同 OM」、開啟雙向調貨或退 D001，請用「Safety Stock x NetStock Review」。",
        "input_tip": "可調周轉門檻（預設 14 日）、D001 門檻（預設 100 件）及 Summary 分類維度。",
        "first_sheet": "說明 → 店舖問題 SKU → Summary",
        "required_cols": "共用必要欄位 + `Shop Nature`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`Site Code`。",
    },
    "🔀 Safety Stock x NetStock Review": {
        "mode_name": "Safety Stock x NetStock Review",
        "category": CATEGORY_TRANSFER,
        "accent": "accent-emerald",
        "pill_class": "pill-emerald",
        "tag": "調貨＋Safety 雙重審查",
        "when": "以調貨事件作切入點，同時跑出「不限 OM」與「同 OM」兩套調貨方案，並追查缺貨／過剩是否源於 Safety Stock 設定不當。",
        "diff": "不要求 `Shop Stock Status`，功能最進階（支援雙向調貨、ND 優先轉出、銷量再平衡、建議退 D001）；只需純調貨請用「Stock Checking」，只需純調 Safety 請用「Safety Stock Review」。",
        "input_tip": "可自訂三類店舖 Safety 基準天數（預設 10／9／7 日）及按需開啟進階開關。",
        "first_sheet": "說明 → 店舖問題 SKU → 簡易調貨明細（不限OM／同OM）",
        "required_cols": "`Buyer`、`Brand`、`SKU`、`Shop Nature`、`Site Code`、`Shop Stock Qty (CM)`、`Sold Qty (P90D)`、`Adj. Safety Stock`（或 `Safety Stock (現時)`）、`Shop Monthly Sold Qty (P90D)`（不要求 `Shop Stock Status`；`RP Type` 與 `OM` 為選填）。",
    },
    "📅 Safety Stock 月度變化分析": {
        "mode_name": "Safety Stock 月度變化分析",
        "category": CATEGORY_SAFETY,
        "accent": "accent-emerald",
        "pill_class": "pill-emerald",
        "tag": "跨月追蹤 Safety 與生意",
        "when": "追蹤多個月的 Safety Stock 原始值增減及 RF ↔ ND 轉變，驗證調整後對月化銷量、金額與店舖精簡成效的影響。",
        "diff": "只做歷史變化回顧、不計算新建議值；若要產生新的 Safety 建議設定，請用「Safety Stock Review」。",
        "input_tip": "來源檔必須至少有 2 個月份，且尾部必須包含 `MONTH` 與 `YEAR` 欄。",
        "first_sheet": "說明 → 月度摘要 → RP轉變生意對比 → 店舖精簡成效",
        "required_cols": "共用必要欄位 + `MONTH`、`YEAR`（必要）、`Site Code`、`Adj. Safety Stock`、`RP Type`、`Sold Qty (CM - MTD)`、`Net Sales (CM - MTD)`、`Shop Stock Qty (CM)`。",
    },
    "🧾 RAW 明細轉化": {
        "mode_name": "RAW 明細轉化",
        "category": CATEGORY_TOOLS,
        "accent": "accent-slate",
        "pill_class": "pill-slate",
        "tag": "純清理＋拆出 SKU Desc／Shop Name",
        "when": "純粹把 By SKUxShop 來源檔清理（剔除合計列與 Marketing）並由 `Item_Shop` 解析出 `SKU Desc` 與 `Shop Name`，保留全部欄位。",
        "diff": "會保留金額（Value）欄；若檔案要發給店舖或不需要金額欄，請用「RAW 明細轉化 (不含 Value)」。",
        "input_tip": "不做任何 OOS／Overstock／調貨計算，原樣匯出單一 RAW 工作表。",
        "first_sheet": "RAW（單一工作表）",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`（`Item_Shop` 缺欄時 SKU Desc／Shop Name 留空並列 warning）。",
    },
    "🧾 RAW 明細轉化 (不含 Value)": {
        "mode_name": "RAW 明細轉化 (不含 Value)",
        "category": CATEGORY_TOOLS,
        "accent": "accent-slate",
        "pill_class": "pill-slate",
        "tag": "純清理＋自動移除金額欄",
        "when": "與「RAW 明細轉化」完全相同，但會自動刪除所有欄名含 `Value` 的金額欄（`Valuation Class` 不受影響）。",
        "diff": "適合需要隱藏金額資訊、直接轉發給前線店舖或外部協作時使用。",
        "input_tip": "只輸出單一 RAW 工作表，其餘清理與欄位解析規則與「RAW 明細轉化」相同。",
        "first_sheet": "RAW（單一工作表）",
        "required_cols": "共用必要欄位：`Buyer`、`Brand`、`SKU`、`Shop Stock Status`。",
    },
}


# ── 各任務組的「易混淆模式一眼分清」精簡對照表 ──

_CMP_TRANSFER_4 = """
<div class="usage-cmp-wrap">
<table class="usage-cmp">
<thead>
<tr>
<th>比較項目</th>
<th class="cmp-push">P90D 0 Sales Review<br>(轉貨模式)<span class="cmp-tag">派貨型 · 清 0 銷售</span></th>
<th class="cmp-push">ND SKU with Stock Review<br>(轉貨模式)<span class="cmp-tag">派貨型 · 清 ND</span></th>
<th class="cmp-pull">ND 清貨轉貨(同 OM)<br>(轉貨模式)<span class="cmp-tag">需求型 · 清 ND＋補缺</span></th>
<th class="cmp-pull">強制清貨（全 SKU）<br>(轉貨模式)<span class="cmp-tag">需求型 · 強制清空</span></th>
</tr>
</thead>
<tbody>
<tr>
<td class="cmp-dim">轉出來源</td>
<td>已選店舖、90 日真坐貨 0 銷售（非 90 天內新品）</td>
<td>已選店舖、RP Type＝ND 且有庫存（不看銷量）</td>
<td>已選店舖 ND（預設只清無銷量，可切全部 ND；可選加 RF 過剩）</td>
<td>已選店舖全部有庫存 SKU（ND 全清；RF 只出 Safety 以上）</td>
</tr>
<tr>
<td class="cmp-dim">接收店條件</td>
<td>同 SKU、P90D 有銷量、非 ND</td>
<td>同 SKU、RP Type＝RF、P90D 有銷量</td>
<td>同 SKU、同一個 OM、RF，且總庫存有 Safety 缺口</td>
<td>同 SKU、RF、非清貨店，未達容量上限即可（不必有缺口）</td>
</tr>
<tr>
<td class="cmp-dim">分配方式</td>
<td>按 P90D 銷量比例派完（預設自動集中，可封 14 日）</td>
<td>同左（同一派貨引擎）</td>
<td>按 Safety 缺口分配（緊急先於潛在；可設每來源最多 2 間）</td>
<td>上限 max(Safety × 2, 3) 件；無貨優先 → 低於 Safety → 容量內</td>
</tr>
<tr>
<td class="cmp-dim">OM 限制</td>
<td>不分 OM</td>
<td>不分 OM</td>
<td>只配同一個 OM</td>
<td>預設同一個 OM，可切跨 OM</td>
</tr>
<tr>
<td class="cmp-dim">清不完處理</td>
<td>保留原店</td>
<td>保留原店</td>
<td>需求已滿保留原店（避免剩 1 件）</td>
<td>容量已滿／無接收店保留原店</td>
</tr>
</tbody>
</table>
</div>
<div class="usage-pick">
    <div class="usage-pick-row"><b>快速選擇</b><span>① 純清死貨／ND、有賣就分 → <b>P90D 0 Sales／ND SKU with Stock（轉貨模式）</b>　② 清 ND 但只補同 OM 缺貨 → <b>ND 清貨轉貨(同 OM)</b>　③ 退倉／換季強制清空 → <b>強制清貨（全 SKU）</b></span></div>
    <div class="usage-pick-row"><b>自動調撥</b><span>若不想手動勾選轉出店，而是由系統按 <b>Tourist 缺貨＋D001 偏低</b> 自動找出需要調貨的 SKU → 請用 <b>Stock Checking</b>（單向調撥）或 <b>Safety Stock x NetStock Review</b>（調貨＋Safety 雙重審查）。</span></div>
    <div class="usage-pick-row warn"><b>留意</b><span>「強制清貨」不要求接收店有缺口，個別店舖可能收到高於 Safety 的貨；且 RF 來源只轉出 Safety 以上，要連 Safety 一併清走須先轉為 ND。</span></div>
</div>
"""

_CMP_SAFETY_3 = """
<div class="usage-cmp-wrap">
<table class="usage-cmp">
<thead>
<tr>
<th>比較項目</th>
<th class="cmp-push">Safety Stock Review<span class="cmp-tag">日常全面檢討首選</span></th>
<th class="cmp-push">GMROI Safety Review<span class="cmp-tag">GMROI 封頂＋4 大紅燈</span></th>
<th class="cmp-pull">Safety Stock x NetStock Review<span class="cmp-tag">調貨＋Safety 聯動審查</span></th>
<th class="cmp-push">Safety Stock 月度變化分析<span class="cmp-tag">跨月成效回顧</span></th>
</tr>
</thead>
<tbody>
<tr>
<td class="cmp-dim">核心目的</td>
<td>全面計算全線各店舖×SKU 的新 Safety 建議值</td>
<td>疊加 GMROI DOS 上限封頂與 4 大風險警示，分批／全線監察並分拆 RP／Buyer／店舖行動</td>
<td>先找出調貨事件，再追查缺貨／過剩是否源於 Safety 設定</td>
<td>追蹤過往多個月 Safety 原始值與 RF↔ND 轉變對生意的影響</td>
</tr>
<tr>
<td class="cmp-dim">會否算新建議值</td>
<td>會（支援 5 種情景預設、4 種計算方式、Target Safety 分配）</td>
<td>會（沿用 Safety 引擎＋GMROI DOS 上限封頂＋可選高 GP 慢流收緊）</td>
<td>會（依三類店舖基準天數，附全列預防性建議）</td>
<td>不會（只比較歷史月份原始值增減）</td>
</tr>
<tr>
<td class="cmp-dim">會否出調貨單</td>
<td>不會</td>
<td>不會（紅燈 1A／4 標出需補派／調撥警示，並附店舖行動清單）</td>
<td>會（同時輸出「不限 OM」與「同 OM」兩套簡易調貨明細）</td>
<td>不會</td>
</tr>
<tr>
<td class="cmp-dim">輸入檔要求</td>
<td>單月 By SKUxShop</td>
<td>單月 By SKUxShop（支援 500 SKU × 95 店分批，建議含 Value 與 Net Sales）</td>
<td>單月 By SKUxShop（不要求 Shop Stock Status）</td>
<td>多月份合併檔（必須含 MONTH 與 YEAR 欄）</td>
</tr>
</tbody>
</table>
</div>
"""

_CMP_SIMPLIFY_3 = """
<div class="usage-cmp-wrap">
<table class="usage-cmp">
<thead>
<tr>
<th>比較項目</th>
<th class="cmp-push">SKU 精簡 Review<span class="cmp-tag">ND 退倉評估</span></th>
<th class="cmp-pull">店舖精簡SKU模式<span class="cmp-tag">全店精簡回覆表</span></th>
<th class="cmp-pull">店舖精簡SKU模式(指定店舖)<span class="cmp-tag">單店／群組＋同 Nature 對比</span></th>
</tr>
</thead>
<tbody>
<tr>
<td class="cmp-dim">篩選範圍</td>
<td>只看 RP Type＝ND 的 SKU</td>
<td>全線所有店舖全部 SKU</td>
<td>只輸出指定單店，或合併多間同區店舖成一個群組</td>
</tr>
<tr>
<td class="cmp-dim">核心輸出</td>
<td>Warehouse 建議退倉 vs Vendor 另有安排</td>
<td>每店各自件數／金額 Top N% ＋ SCT 建議（4 情況表）</td>
<td>本店 Top N% vs 同 Shop Nature Top N% ＋ SCT 建議（16 情況表）＋ Must Carry 清單</td>
</tr>
<tr>
<td class="cmp-dim">誰會填表</td>
<td>採購／庫存團隊評估退倉</td>
<td>店舖／OM 填寫「Shop 回覆新的NDRF」與「如果RF的Safety Qty」</td>
<td>指定店舖／OM 填寫回覆（預設隱藏非必要欄，打開即見 30 欄）</td>
</tr>
</tbody>
</table>
</div>
"""

_CMP_P90D_4 = """
<div class="usage-cmp-wrap">
<table class="usage-cmp">
<thead>
<tr>
<th>比較項目</th>
<th class="cmp-push">Past 90 Days 0 Sales<span class="cmp-tag">嚴格 23 欄明細</span></th>
<th class="cmp-push">P90D 0 Sales Review<br>(Shop回覆)<span class="cmp-tag">每店 Top 10 回覆</span></th>
<th class="cmp-push">P90D 0 Sales Review<br>(個別店舖)<span class="cmp-tag">單店全部明細</span></th>
<th class="cmp-pull">P90D 0 Sales Review<br>(轉貨模式)<span class="cmp-tag">直接出轉貨單</span></th>
</tr>
</thead>
<tbody>
<tr>
<td class="cmp-dim">用途定位</td>
<td>匯出精簡 23 欄零銷售明細與按店彙總</td>
<td>給各店回覆最高庫存 Top 10 滯銷品，另看 Top 20 SKU 與 Block 數統計</td>
<td>給個別店舖查閱自身全部 0 銷售 SKU（無 Top 10 上限）</td>
<td>勾選轉出店舖，把 0 銷售貨品直接分配至有銷量店舖</td>
</tr>
<tr>
<td class="cmp-dim">含回覆欄／轉貨單</td>
<td>兩者皆無</td>
<td>有空白「店舖回覆」欄</td>
<td>無回覆欄</td>
<td>有「轉貨單」及六張轉貨彙總表</td>
</tr>
<tr>
<td class="cmp-dim">MAKE UP 處理</td>
<td>全部包含</td>
<td>Top 10 預設排除 MAKE UP（可勾選包含）</td>
<td>全部包含，固定按 MAKE UP 分類統計</td>
<td>執行前可用 MCH 篩選排除任意大類</td>
</tr>
</tbody>
</table>
</div>
"""

_CMP_TOOLS_4 = """
<div class="usage-cmp-wrap">
<table class="usage-cmp">
<thead>
<tr>
<th>比較項目</th>
<th class="cmp-push">Carry SKU Review</th>
<th class="cmp-push">NDRF 月份對比</th>
<th class="cmp-pull">RAW 明細轉化</th>
<th class="cmp-pull">RAW 明細轉化 (不含 Value)</th>
</tr>
</thead>
<tbody>
<tr>
<td class="cmp-dim">輸入月份</td>
<td>單月份</td>
<td>兩個月份（須含 Month 欄）</td>
<td>單月份（或多月份原樣轉出）</td>
<td>同左</td>
</tr>
<tr>
<td class="cmp-dim">主要用途</td>
<td>統計單月各店實際 Carry SKU 與 RF／ND 結構</td>
<td>對比兩個月份各店 Carry／RF／ND 數量增減</td>
<td>純清理（剔除合計與 Marketing）並拆出 SKU Desc／Shop Name</td>
<td>同左，並自動刪除所有含 Value 的金額欄</td>
</tr>
</tbody>
</table>
</div>
"""

TASK_GROUPS = [
    {
        "key": "🚚 調貨／清貨轉貨",
        "heading": "🚚 我要做調貨／清貨轉貨（7 個模式）",
        "subtitle": "可選「按 D001 自動分流三大情景並同步對比同／跨 OM」（智能情景調撥）、「手動指定轉出店清貨」（4 個轉貨模式），或「遊客區缺貨自動調撥」（後 2 個）。",
        "mode_labels": [
            "✨ 智能情景調撥 (轉貨模式)",
            "🚚 P90D 0 Sales Review(轉貨模式)",
            "🚚 ND SKU with Stock Review(轉貨模式)",
            "🚚 ND 清貨轉貨(同 OM) (轉貨模式)",
            "🧹 強制清貨（全 SKU） (轉貨模式)",
            "🔄 Stock Checking（調貨檢查）",
            "🔀 Safety Stock x NetStock Review",
        ],
        "compare_title": "📊 一眼分清：4 個指定轉出店清貨模式怎樣選？",
        "compare_html": _CMP_TRANSFER_4,
    },
    {
        "key": "🔒 檢討／調整 Safety",
        "heading": "🔒 我要檢討／調整 Safety Stock（4 個模式）",
        "subtitle": "日常調 Safety 用「Safety Stock Review」；要疊加 GMROI DOS 封頂與 4 大紅燈監察（支援 500 SKU × 95 店分批）用「GMROI Safety Review」；連同調貨事件一併看用「Safety Stock x NetStock Review」；回顧跨月成效用「月度變化分析」。",
        "mode_labels": [
            "🔒 Safety Stock Review",
            "💰 GMROI Safety Review",
            "🔀 Safety Stock x NetStock Review",
            "📅 Safety Stock 月度變化分析",
        ],
        "compare_title": "📊 一眼分清：4 個 Safety 相關模式怎樣選？",
        "compare_html": _CMP_SAFETY_3,
    },
    {
        "key": "✂️ 店舖精簡／ND 退倉",
        "heading": "✂️ 我要做公司／店舖精簡 SKU 或 ND 退倉（4 個模式）",
        "subtitle": "拆解 Tourist／Mix／Non Tourist 理想 SKU 寬度與區域限定錯配庫存，選「Shop Nature SKU結構分析」；要給店舖填寫精簡回覆表，選「店舖精簡SKU模式」或其「(指定店舖)」版；只需評估 ND 退倉則選「SKU 精簡 Review」。",
        "mode_labels": [
            "🏬 Shop Nature SKU結構分析",
            "✂️ 店舖精簡SKU模式",
            "🏪 店舖精簡SKU模式(指定店舖)",
            "✂️ SKU 精簡 Review",
        ],
        "compare_title": "📊 一眼分清：精簡相關模式怎樣選？",
        "compare_html": _CMP_SIMPLIFY_3,
    },
    {
        "key": "📦 缺貨／過剩／零銷售",
        "heading": "📦 我要查缺貨／過剩／90 日零銷售（7 個模式）",
        "subtitle": "日常盤點異常庫存或追查缺貨影響。若目標是直接把滯銷貨轉去其他店舖，請切換到「🚚 調貨／清貨轉貨」。",
        "mode_labels": [
            "📦 Overstock Review",
            "🚨 OOS Review",
            "📦 Stock Impact Analysis",
            "📦 Stock Impact Analysis (簡化)",
            "📉 Past 90 Days 0 Sales",
            "📦 P90D 0 Sales Review(Shop回覆)",
            "📦 P90D 0 Sales Review(個別店舖)",
        ],
        "compare_title": "📊 一眼分清：4 個「90 日零銷售」模式怎樣選？",
        "compare_html": _CMP_P90D_4,
    },
    {
        "key": "📊 對比／Carry／RAW",
        "heading": "📊 我要做月份對比／Carry SKU／純轉 RAW（4 個模式）",
        "subtitle": "用於盤點經營品項數、對比兩月份 RF／ND 結構，或單純清理檔案並拆出 SKU Desc 與 Shop Name。",
        "mode_labels": [
            "📋 Carry SKU Review",
            "📊 NDRF 月份對比",
            "🧾 RAW 明細轉化",
            "🧾 RAW 明細轉化 (不含 Value)",
        ],
        "compare_title": "📊 一眼分清：4 個結構對比與 RAW 工具",
        "compare_html": _CMP_TOOLS_4,
    },
]
