# -*- coding: utf-8 -*-
import html
import streamlit as st
from version import __version__
from transformer import (
    get_smart_examples_df,
    get_smart_formula_df,
    get_smart_params_guide_df,
)
from views.usage_guide_data import CATEGORY_OPTIONS, MODE_QUICK_INFO, TASK_GROUPS

# 1. 頁首橫幅
st.markdown(f"""
<div class="header-container">
    <div class="header-badge">USER GUIDE &amp; MODE SELECTOR · v{__version__}</div>
    <h1 class="header-title">📖 使用說明與選模式指南</h1>
    <p class="header-subtitle">不知道選哪個模式？先按「今日要做甚麼」快速定位；需要核對詳細公式或必要欄位時，再展開下方各模式的完整規格。</p>
</div>
""", unsafe_allow_html=True)

# 2. 任務導向速選器（置頂：先幫用家選對模式，再按需看細節）
st.markdown("### 🧭 我想做甚麼？快速選模式")
_task_keys = [g["key"] for g in TASK_GROUPS]
_selected_task_key = st.radio(
    "點選你今日的目標，系統只顯示相關模式與易混淆對照：",
    _task_keys,
    horizontal=True,
    index=0,
    key="usage_task_selector",
)
_active_task = next(g for g in TASK_GROUPS if g["key"] == _selected_task_key)
st.caption(_active_task["subtitle"])


def _build_mode_cards_html(labels):
    cards = []
    for lbl in labels:
        info = MODE_QUICK_INFO.get(lbl)
        if not info:
            continue
        accent = f" {info['accent']}" if info.get("accent") else ""
        pill_cls = f" {info['pill_class']}" if info.get("pill_class") else ""
        cards.append(
            f'<div class="guide-mode-card{accent}">'
            f'<div class="guide-card-head">'
            f'<span class="guide-card-title">{html.escape(info["mode_name"])}</span>'
            f'<span class="guide-card-pill{pill_cls}">{html.escape(info["tag"])}</span>'
            f'</div>'
            f'<div class="guide-card-when"><b>何時用：</b>{html.escape(info["when"])}</div>'
            f'<div class="guide-card-diff"><b>留意：</b>{html.escape(info["diff"])}</div>'
            f'<div class="guide-card-out">📄 <b>先看工作表：</b>{html.escape(info["first_sheet"])}</div>'
            f'</div>'
        )
    return '<div class="guide-cards-grid">' + "".join(cards) + "</div>"


st.markdown(_build_mode_cards_html(_active_task["mode_labels"]), unsafe_allow_html=True)

with st.expander(_active_task["compare_title"], expanded=True):
    st.markdown(_active_task["compare_html"], unsafe_allow_html=True)

# 3. 各模式完整說明資料（渲染區位於清單之後，支援分類篩選、搜尋與三段分頁）

MODES = [
    ("📦 Overstock Review",
     """
- 篩選庫存過剩品項（P90D 零銷售 / 超過月均兩倍）
- 計算新 Safety Qty 與可轉出貨量
- 輸出：RAW、Shop Stock Status、By Shop、異常庫存數據分析摘要
     """,
     """
針對 `Shop Stock Status` 過濾以下庫存過剩條件：
1. **P90D 0 Sales** — 過去 90 天內零銷售
2. **Overstock (>2*Monthly Qty & >2pcs)** — 庫存超過月均銷售兩倍且大於 2 件
     """),

    ("🚨 OOS Review",
     """
- 篩選缺貨（0 Stock）及潛在缺貨（Turnday < 7）
- 偵測 Safety Qty 不足之正常庫存品項
- 支援 MTD 日期選擇與月度預估銷售計算
- 輸出：RAW、Shop Stock Status、By Shop、OOS庫存數據分析摘要
     """,
     """
針對 `Shop Stock Status` 過濾以下缺貨條件：
1. **OOS (0 Stock)** — 現有庫存為 0
2. **Potential OOS (<7 Turnday)** — Turnday 不足 7 天
3. **Normal (Safety Qty Insufficient)** — 庫存正常但 Safety Qty 不足以覆蓋預估銷售
     """),

    ("📋 Carry SKU Review",
     """
- 檢視各店舖的 Carry SKU 數量（扣除 ND 且庫存為 0 之誤差列）
- 按 RP Type（ND / RF）與 P90D 0 Sales 交叉統計
- 輸出：RAW、Summary（雙區塊樞紐：Adj. MCH1 × Adj. SST）、Carry SKU 分析摘要
     """,
     """
檢視各店舖實際 Carry SKU 數量：
1. 先清理無效列（刪除 RP Type 為 ND 且 Shop Stock Qty 為 0 之誤差列）
2. 依 RP Type (ND / RF) 與 P90D 0 Sales 狀態做雙維度交叉統計
3. 雙區塊樞紐：左 (Adj. MCH1) + 右 (Adj. SST)
     """),

    ("✂️ SKU 精簡 Review",
     """
- 針對 RP Type 為 ND 的 SKU 建議退倉，區分 Supply Source
- Warehouse 貨：建議全數退倉；Vendor 貨：標記「另有安排」不可退倉
- 依 Supply Source × Shop Stock Status 雙層動態分類
- 輸出：RAW、Shop Stock Status、By Shop、ND SKU數據分析摘要
     """,
     """
針對 ND SKU 建議退倉（區分 Supply Source）：
1. 篩選 RP Type = ND 的所有 SKU（不分 Shop Stock Status）
2. **Warehouse 貨**：建議全數退倉 `transfer = Shop Stock Qty (CM)`
3. **Vendor 貨**：標記「另有安排」，不可退倉 `transfer = 0`
4. ND SKU 依 Supply Source × Shop Stock Status 雙層動態分類（如 Warehouse - Overstock、Vendor - Normal）
     """),

    ("✂️ 店舖精簡SKU模式",
     """
- 按店舖×SKU 列出精簡回覆表，保留來源檔全部欄位
- 由 Item_Shop 解析 SKU Desc 與 Shop Name（SKU Desc 排於 Brand 之後、Shop Name 排於 Site Code 之後）
- 刪除欄名含 Value 的欄位（Valuation Class 不受影響）
- 自動判定過去90日有無賣過（Sold Qty (P90D) > 0＝有，否則無賣）
- 自動判定過去90日有無存貨（Shop Stock Qty (LLM)／(LM)／(CM) 任一 > 0＝有存貨，三者同時為 0＝無存貨；LLM 欄自 2026-10-26 起來源報表提供，舊檔缺欄時以其餘庫存欄判定並列 warning）
- 側欄「🎯 Top 比例」可選 Top 80%（預設）或 Top 70%；「🏷️ Top N% 分組」可選 MCH2 中類（預設）／MC 小類／Adj. SST 陳列分類；「📅 數據截止日（T-1）」預設昨日
- 同時判定「是否該店的Top N%（件數）」與「是否該店的Top N%（金額）」：每間店按所選分組（MCH2／MC／Adj. SST）分類各自累計（所選欄缺失時按 MCH2 → MC → Adj. SST 退回並列 warning；同一銷量／金額整組納入或整組排除；分類之間不互相擠佔；不設同 Shop Nature 判定）
- 另加「該店 件數 vs 該店 金額 Top N%」四象限對比：兩者皆是／僅店舖件數／僅店舖金額／兩者皆非
- 金額按 Net Sales（MTD＋M-1＋M-2，欄名自動標示覆蓋日數如 P73D，三個月先按原值相加、容許退貨抵銷同品項其他月份銷貨，總和下限為 0）
- SCT建議、Shop 回覆新的NDRF、如果RF的Safety Qty 三欄預設留空；SCT建議 可在側欄「SCT建議」啟用自動填寫（供店舖判斷 RF／ND 時參考），Shop 回覆新的NDRF 與如果RF的Safety Qty 由店舖填寫
- 側欄「SCT建議」提供 4 情況表（件數 Top／金額 Top 各自是或否），預設兩者皆是→首選RF、只有件數→次選RF、只有金額→建議RF、兩者皆非→留空，自動填寫預設開啟
- 側欄「SCT建議」提供 16 情況表逐格指定（首選RF／次選RF／建議RF／留空），預設帶入三級建議作起點，自動填寫預設開啟
- 輸出：Summary（Adj. MCH1 為列，逐個維度統計 SKU 數：Item Status／Item Status × RP Type（每個狀態再分 RF／ND）／RP Type／四個 Top N% 判定欄／四個 RF-ND × Top N% 四象限；每個區塊之後緊接同名「佔比 - SKU：…」版本，數值為佔該區塊總計的百分比）＋ Export（依 Brand／SKU 排序，套用範本欄寬、隱藏欄與顏色標示）
- Summary 版面：每格加框線（等同格線）、數值置中、總計列加粗；表頭按分類填色——是／RF 綠、Discontinued／ND 淡紅、否／非Top 灰、SCT建議 用其分類色，計數區塊藍底、佔比區塊灰底；欄寬按內容自動調整，A 欄凍結
- 匯出檔第一張工作表為「說明」，以店舖為讀者：先講店舖只需填「Shop 回覆新的NDRF」與「如果RF的Safety Qty」、SCT建議 怎樣看（參考，不是指令；留空由 Shop/OM 判斷）、各值的意思，再按本檔結果列出判定組合、Top N% 與顏色說明
     """,
     """
1. **過去90日有無賣過** = Sold Qty (P90D) > 0 →「有」；等於 0、負數或空白 →「無賣」
2. **過去90日有無存貨** = Shop Stock Qty (LLM) > 0 或 Shop Stock Qty (LM) > 0 或 Shop Stock Qty (CM) > 0 →「有存貨」；三者同時為 0（或空白／負數）→「無存貨」（LLM 欄缺欄時以其餘庫存欄判定並列 warning；v1.92 前本欄為「過去60日有無存貨」，只以 LM／CM 判定）
3. **是否該店的Top N%（件數）** = 每間店按所選分組（MCH2 中類為預設／MC 小類／Adj. SST 陳列分類），在每個分類內按 Sold Qty (P90D) 由高至低累計，累計銷量首次達該店該分類總銷量 N% 的 SKU 為「是」，其餘「否」；同一銷量的 SKU 整組納入或整組排除，分類之間不互相擠佔；缺 Site Code 時全表單一分組，所選分組欄缺失時按 MCH2 → MC → Adj. SST 退回並列 warning，三者皆缺則每店單一分組
4. **是否該店的Top N%（金額）** = 同一分組與同一 N%，改按 `Net Sales (P{N}D)`＝`Net Sales (M-2)`＋`(M-1)`＋`(CM - MTD)`（三個月先按原值相加，容許退貨抵銷同品項其他月份銷貨，總和下限為 0）；`N` 由數據截止日決定（MTD 日數＋M-1 全月＋M-2 全月，例：11 月 12 日 → 12＋31＋30＝73 日 → 欄名 `Net Sales (P73D)`），金額欄緊接 Sold Qty (P90D)
5. **件數 vs 金額對比** = `該店 件數 vs 該店 金額 Top N%`：`兩者皆是`（兩種口徑同為核心，優先保留）／`僅店舖件數`（賣得多但金額貢獻未達門檻）／`僅店舖金額`（金額貢獻高但件數不多，高單價）／`兩者皆非`（兩種口徑都不是核心，精簡候選）；缺三個月 Net Sales 欄時不加入金額欄與對比欄
6. **回覆欄留空** — SCT建議、Shop 回覆新的NDRF、如果RF的Safety Qty 一律留空；來源檔已有這些欄位時以本次結果覆蓋，舊回覆不會保留（SCT建議 可在側欄啟用自動填寫，見第 12 點）
7. **不篩選列** — 全店全 SKU 輸出，清理規則與其他模式一致（剔除合計列與 117 - Marketing）；Shop Nature 篩選為選填
8. **SKU Desc／Shop Name** — 由 Item_Shop 以 Site Code 解析；SKU Desc 排於 Brand 之後、Shop Name 排於 Site Code 之後；Item_Shop 缺欄時兩欄留空並列 warning
9. **刪除 Value 欄** — 所有欄名含「Value」的欄位（金額欄）一律刪除；大小寫敏感，Valuation Class 不會被刪除
10. **排序與格式** — 依 Brand、SKU（文字）升序；Summary 以 Adj. MCH1 為列，第一個區塊為 × Item Status 的 SKU 列數，其後依次加 Item Status × RP Type（每個狀態再分 RF／ND，另有其他值時加「其他」）、× RP Type（RF／ND／其他，比對忽略大小寫）、SCT建議 有值時加 × SCT建議 與 SCT建議 × Item Status／RP Type 兩個交叉區塊（按建議值填色）、× 四個 Top N% 判定欄（店舖件數、同Nature件數、店舖金額、同Nature金額；70%／80% 與店舖代號自動跟隨）與四個 RF／ND × Top N% 四象限（店舖件數、同Nature件數、店舖金額、同Nature金額各一個，欄為 RF-Top／RF-非Top／ND-Top／ND-非Top；非Top 含「否」及未判定），零值留空、每區塊底部有總計，每個計數區塊之後緊接同一區塊的「佔比 - SKU：…」版本（數值為佔該區塊總計的百分比 0.0%，合計 100.0%）；Export 凍結 F2、縮放 85%，套用範本欄寬、隱藏欄、數字格式與顏色（RP Type／Shop Stock Qty (CM) 綠色、Sold Qty (P90D) 紫色、四個 Top N% 判定欄值為「是」時綠色底（「否」不著色）、「無賣」列淡紅、Item Status＝Discontinued／RP Type＝ND／過去90日有無存貨＝無存貨 紅色底；對比欄兩者皆是青綠、兩者皆非粉紅）；Adj. SST 含「03 - Private Label」字眼時以醒目橙色底（#FFC000）標示
11. **比例與視窗切換** — 欄名隨 Top 比例與數據截止日改變，重跑會自動移除舊判定欄與舊 `Net Sales (PxxD)`，不會兩套並存；已執行後在側欄改設定但未重算時，結果頁以結果檔欄名標示並提示重新執行
12. **SCT建議自動填寫** — 側欄「SCT建議」提供 4 情況表（件數 Top／金額 Top 各自是或否），預設：兩者皆是→首選RF、只有件數 Top→次選RF、只有金額 Top→建議RF、兩者皆非→留空；逐格可改（首選RF／次選RF／建議RF／留空），自動填寫預設開啟，取消勾選則一律留空；填寫後 Summary 會多三個 SCT建議 區塊（× SCT建議、× Item Status、× RP Type，按建議值填色）；Item Status＝Discontinued 的 SKU 一律留空（不套用情況表），由 Shop/OM 自行判斷；Buyer＝123 - Cara Tsoi 且 RP Type＝ND 的 SKU 改標示「需由Buyer決定」（淺黃底），不自動建議轉 RF（該 Buyer 的貨品有機會屬受限制 SKU，例如只限澳門出售）
13. **說明工作表** — 匯出檔第一張工作表為「說明」，以店舖為讀者：先講店舖只需填「Shop 回覆新的NDRF」（RF／ND）與「如果RF的Safety Qty」（只限 RF）、SCT建議 怎樣看（參考，不是指令；留空由 Shop/OM 判斷，Discontinued 一律留空）、各值的意思，再列本次輸出概況（列數、店舖、Top 比例、金額視窗）、本檔判定組合（含各組合 SKU 數與實際寫入的建議）、Top N% 與對比欄口徑、顏色對照（含 Adj. SST 的 Private Label 橙色）、Summary 用途與回覆欄注意事項
     """),

    ("🏪 店舖精簡SKU模式(指定店舖)",
     """
- 只輸出指定店舖（Site Code，例如 HA21）的 SKU 列，其他店舖不列入
- 「🎯 指定方式」可選單一店舖，或「多店舖群組（視為同一區域）」（勾選 2 間或以上店舖，例如新舖＋同區老舖）：所選店舖的銷量／金額合併成一個池計算 Top N%，輸出所選店舖的全部 SKU；可於「🏷️ 群組名稱」自訂判定欄名（如「柴灣區」）
- 群組跨多於一個 Shop Nature 時，「🧭 同 Shop Nature 判定以哪一類計」可統一以所選 Nature 計「是否同Shop Nature的Top N%」與對比欄（全部列都與來源檔內該 Nature 的全部店舖比較）；預設＝每列按自己店舖的 Shop Nature 判定
- 「整合為每個 SKU 一列（預設開啟）」：同一 SKU 在多間所選店舖只輸出一列；除「資料來源店舖」「混合店舖數」「混合店舖」外，其餘欄位（銷量／金額／庫存／Safety／過去90日有無賣過／有無存貨等）一律取「🏬 主打店舖」的資料；Summary 加「× 混合店舖數」區塊；關閉則維持每間店一列
- 側欄「🎯 Top 比例」可選 Top 80%（預設）或 Top 70%；「🏷️ Top N% 分組」可選 MCH2 中類（預設）／MC 小類／Adj. SST 陳列分類；「📅 數據截止日（T-1）」預設昨日
- 同時輸出**件數**（Sold Qty (P90D)）與**金額**（Net Sales MTD＋M-1＋M-2，欄名如 P73D）兩組判定，共四欄；件數欄以「（件數）」結尾、金額欄以「（金額）」結尾
- 另加兩欄「店舖 vs 同Nature Top N%」四象限對比：兩者皆是／僅店舖／僅同Nature／兩者皆非，直接看兩邊是否同為核心
- 對比欄底色：兩者皆是＝青綠、兩者皆非＝粉紅（Excel 與預覽同步）
- 金額覆蓋日數＝MTD 日數＋M-1 全月＋M-2 全月（例：11 月 12 日 → 12＋31＋30＝73 日）
- 「兩項皆非」即精簡候選；其餘欄位、Item_Shop 解析、刪除 Value 欄與回覆欄留空規則同店舖精簡SKU模式
- 匯出檔預設只顯示回覆表需要的 30 欄（識別、庫存、銷量、六欄 Top 判定與對比、回覆欄），其餘欄位（Shop Name／OM／三個月庫存與銷量明細／Shop Stock Status／SCT建議 等）預設隱藏，需要時可在 Excel 內取消隱藏
- 輸出：Summary（Adj. MCH1 為列：Item Status／Item Status × RP Type（每個狀態再分 RF／ND）／RP Type／SCT建議（有值時）／四個 Top N% 判定欄／四個 RF-ND × Top N% 四象限；每個區塊之後緊接同名「佔比 - SKU：…」版本，數值為佔該區塊總計的百分比 0.0%）＋Export（Sold Qty 後加 Net Sales (PxxD)，存貨判定欄後加四欄判定＋兩欄對比，回覆欄維持最後）
- Summary 版面：每格加框線（等同格線）、數值置中、總計列加粗；表頭按分類填色——是／RF 綠、Discontinued／ND 淡紅、否／非Top 灰、SCT建議 用其分類色，計數區塊藍底、佔比區塊灰底；欄寬按內容自動調整，A 欄凍結
- 匯出檔第一張工作表為「說明」，以店舖為讀者：先講店舖只需填「Shop 回覆新的NDRF」與「如果RF的Safety Qty」、SCT建議 怎樣看（參考，不是指令；留空由 Shop/OM 判斷）、各值的意思，再按本檔結果列出判定組合、Top N% 與顏色說明
     """,
     """
1. **件數口徑** — `是否{店舖}的Top N%（件數）` 與 `是否同Shop Nature的Top N%（件數）`：按所選分組（MCH2 預設／MC／Adj. SST）分類，在每個分類內按 Sold Qty (P90D) 由高至低累計，累計銷量首次達該分類總銷量 N% 的 SKU 為「是」，其餘「否」；同一銷量整組納入或排除（實際覆蓋率可能略高於 N%）
2. **金額口徑** — `是否{店舖}的Top N%（金額）` 與 `是否同Shop Nature的Top N%（金額）`：按 `Net Sales (P{N}D)`（＝Net Sales (M-2)＋(M-1)＋(CM - MTD)，三個月先按原值相加，容許退貨抵銷同品項其他月份銷貨，總和下限為 0）；同一分類內累計至該分類金額 N% 即屬 Top N%
3. **數據截止日與視窗** — 來源數據為 T-1，側欄預設昨日；系統自動計 MTD 日數＋M-1 全月＋M-2 全月，例如 11 月 13 日執行 → 截止 11 月 12 日 → 12＋31＋30＝73 日 → 欄名 `Net Sales (P73D)`。上傳舊月份檔案時請改選該檔的數據截止日
4. **Top 比例可選** — 側欄可選 Top 80%（預設）或 Top 70%；六欄欄名隨比例改變，切換比例或日期後須重新執行；同一份來源重跑會自動移除舊比例與舊視窗的欄位，不會兩套並存
5. **店舖 vs 同 Nature 四象限** — `{店舖} vs 同Nature Top N%（件數）`／`（金額）`：`兩者皆是`（兩邊核心，優先保留）／`僅店舖`（本店特色）／`僅同Nature`（同 Nature 核心但本店未達，可考慮補貨）／`兩者皆非`（精簡候選）；結果頁有四象限計數表，件數／金額並排
6. **分組可選（MCH2／MC／Adj. SST）** — 件數與金額都在每個所選分組內獨立累計（MCH2 如 FACE & NECK、MC 如 AMPOULES & SERUM、Adj. SST 如 Local 各自有自己的 N% 線）；所選欄缺欄時按 MCH2 → MC → Adj. SST 退回並列 warning，三者皆缺則退回全店／全 Nature 單一分組
7. **分組與範圍** — 只有指定店舖的列會輸出，六欄判定亦只加在這些列；Summary 只計該店 SKU
8. **特殊情況** — 缺三個月 Net Sales 欄 → 只輸出件數兩欄（連同件數對比欄）並列 warning；缺 Shop Nature 或該店 Nature 空白 → Nature 欄留空；任一分類總額為 0 → 該組全部「否」並列 warning；同 Nature 只有一間店舖 → 列 warning；指定店舖不存在 → 停止並提示
9. **沿用規則** — 清理（剔除合計列與 117 - Marketing）、Item_Shop 解析 SKU Desc／Shop Name、刪除欄名含 Value 的欄位、Brand／SKU 排序、SCT建議／Shop 回覆新的NDRF／如果RF的Safety Qty 三欄留空，全部與店舖精簡SKU模式相同（SCT建議 另可在側欄啟用自動填寫，見第 12 點）；原模式的「是否該店的Top N%」與「該店 件數 vs 該店 金額」不另加（避免重複）
10. **底色標示** — 對比欄：兩者皆是＝青綠底（#99E6CC）、兩者皆非＝粉紅底（#FFC7CE），僅店舖／僅同Nature 不著色；Export 的 Item Status＝Discontinued、RP Type＝ND、過去90日有無存貨＝無存貨 三類值以紅色底標示；四個 Top N% 判定欄值為「是」時綠色底（「否」不著色）（比對忽略大小寫與前後空白；RP Type 的紅色底蓋過該欄綠色；兩個模式共用同一匯出引擎）；Adj. SST 含「03 - Private Label」字眼時以醒目橙色底（#FFC000）標示
11. **預設顯示欄** — Export 一打開只顯示回覆表所需的 30 欄，順序為：SKU／Brand／SKU Desc／Buyer／Adj. SST／Vendor MC／Adj. MCH1／Item Status／Launch Date／Item Class／Supply Source／Site Code／RP Type／Adj. Safety Stock／D001 Net Stock Qty (CM)／Shop Stock Qty (CM)／Sold Qty (P90D)／Net Sales (P{N}D)／Sold Qty (CM - MTD)／Net Sales (CM - MTD)／過去90日有無賣過／過去90日有無存貨／是否{店舖}的Top N%（件數）／是否同Shop Nature的Top N%（件數）／{店舖} vs 同Nature Top N%（件數）／同一組三欄的（金額）版本／Shop 回覆新的NDRF／如果RF的Safety Qty；其餘欄位（Item_Shop／Valuation Class／MCH2／MC／Shop Name／OM／Shop Nature／Shop Type／Shop Monthly Sold Qty (P90D)／Safety VS Monthly Sold Qty／D001 各庫存欄／Shop Stock Qty (LLM)／(LM)／Sold Qty (M-2)／(M-1)／Net Sales (M-2)／(M-1)／Shop Stock Status／Excess Stock Qty／在途各欄／SCT建議）一律隱藏，欄名與欄序不變，需要時在 Excel 內取消隱藏即可；原模式（多店輸出）維持原有檢視
12. **SCT建議自動填寫** — 側欄「SCT建議」提供一張 16 情況表：四個判定各只有是／否、對比欄由判定自動合成，故全部情況＝2×2×2×2＝16 種；逐格下拉指定首選RF／次選RF／建議RF／留空，預設帶入三級建議作起點（兩者皆是→首選RF、僅同Nature→次選RF、只有本店 Top→建議RF、四項皆非→留空），可直接改任何一格。自動填寫預設開啟；取消勾選則除 Must Carry 清單內的 SKU 外，SCT建議 一律留空（原本行為）。另可在同一區上載 **Must Carry SKU List（非必須，.xlsx）**：只讀取 `SKU` 欄（找不到時用 `Adj. SKU`），清單內的 SKU 在 SCT建議 標示 **必需RF**（優先於 16 情況表；Summary 以淺藍底標示、說明頁亦會列出），代表公司指定必須繼續售賣；Item Status＝Discontinued 與 Buyer 限制的 ND 貨品仍按既有規則留空／由 Buyer 決定。SCT建議 一經填寫，Export 會由隱藏改為顯示，Summary 亦多三個 SCT建議 區塊（× SCT建議、× Item Status、× RP Type，按建議值填色）；Item Status＝Discontinued 的 SKU 一律留空（不套用情況表），由 Shop/OM 自行判斷；Buyer＝123 - Cara Tsoi 且 RP Type＝ND 的 SKU 改標示「需由Buyer決定」（淺黃底），不自動建議轉 RF（該 Buyer 的貨品有機會屬受限制 SKU，例如只限澳門出售）
13. **說明工作表** — 匯出檔第一張工作表為「說明」，以店舖為讀者：先講店舖只需填「Shop 回覆新的NDRF」（RF／ND）與「如果RF的Safety Qty」（只限 RF）、SCT建議 怎樣看（參考，不是指令；留空由 Shop/OM 判斷，Discontinued 一律留空）、各值的意思，再列本次輸出概況（列數、店舖、Top 比例、金額視窗）、本檔判定組合（含各組合 SKU 數與實際寫入的建議）、Top N% 與對比欄口徑、顏色對照（含 Adj. SST 的 Private Label 橙色）、Summary 用途與回覆欄注意事項
     """),

    ("🏬 Shop Nature SKU結構分析",
     """
- **內部管理層專用**（含反推成本與估算毛利，切勿轉發店舖）：善用 By SKUxShop 逐店明細，拆解 **Tourist／Mix／Non Tourist** 三類店舖各自的理想 SKU 寬度、店均 Carry SKU 數與店舖估算 GMROI
- **支援按 Cate／MCH 分批上傳（約 10 萬行）**：所有核心判定與 Shop Nature 分析都在各 MCH2 內獨立計算，只要包含該 MCH 全線約 90 間店舖，分批上傳與一次上傳 80 萬行結果 100% 一致，且速度更快
- 自動抓出 **區域／Nature限定 SKU**（單一 Shop Nature 佔銷售 ≥ 80%），並量化「其他 Nature 店舖」佔壓的現有庫存成本，協助收縮鋪貨而非全線淘汰
- 同步輸出 **Adj. SST（Private Label 優先）**、**Cate（Adj. MCH1）**、**MCH（MCH2）** 及三期平均庫存（LLM／LM／CM）估算 GMROI（含 D001 與純店舖對照）
- 輸出 10 張工作表：`說明` → `GMROI 說明與範例`（附圖解、4 款虛擬美妝 SKU 對比與四大核心參數設定影響）→ `Shop Nature 總覽` → `Shop Nature × MCH2` → `區域／Nature限定 SKU` → `Adj. SST 分析` → `Cate 理想數量 (Adj. MCH1)` → `MCH 理想數量 (MCH2)` → `MCH × Adj. SST 交叉` → `SKU 保留建議明細`
     """,
     """
1. **單位成本與估算毛利（Est. GP）** — 每個 SKU 依 CM → LM → LLM 優先序由 `Shop Stock Value ÷ Shop Stock Qty` 反推移動平均單位成本（逐月對齊），配合同視窗（M-2＋M-1＋CM-MTD，共 D 日）計算 `期間估算 GP = 期間 Net Sales − 估算銷貨成本`，再以 `365 ÷ D` 年化；屬前台估算毛利，不含供應商後返（Back Margin／Rebate）
2. **全線估算 GMROI（含 D001）與對照口徑** — `平均全線庫存成本`＝店舖平均庫存成本＋D001 倉庫平均庫存件數 × 單位成本（D001 按 SKU 取單一值，不隨店舖列重複加總）；`全線估算 GMROI`＝年化估算 GP ÷ 平均全線庫存成本，並附純店舖口徑對照。各彙總表（SST／Cate／MCH）一律採加權口徑（全組年化 GP 合計 ÷ 全組平均庫存成本合計）
3. **SKU 保留分級（於每個 MCH2 內判定）** — `停售待清 (Discontinued)` → `必留 (Must Carry)` → `新品保護 (≤N日)` → `核心保留`（MCH2 內金額或毛利 Top 核心線且 GMROI 達標）→ `高毛利／PL策略保護`（Private Label 放寬門檻後達標，或毛利率高於同 MCH2 中位數且 GMROI ≥ 1.2× 門檻）→ `區域／Nature限定`（單一 Shop Nature 佔銷售 ≥ 80%）→ `觀察優化` → `長尾精簡候選`（落於最後 5% 或成熟零銷售）
4. **理想 SKU 數量區間與加總一致性** — 每個 MCH2 的下限＝（必留＋核心保留＋高毛利／PL策略保護）× (1＋新品預留額度%)，上限再納入「區域／Nature限定」；Cate（Adj. MCH1）與全公司總計由下屬 MCH2 精確加總，確保各層級 100% 對齊
     """),

    ("📊 NDRF 月份對比",
     """
- 對比兩個月份（如 Mar2026 vs Jul2026）各店舖的 Carry SKU、RF SKU、ND With Stock SKU 數量
- 支援按 Adj. SST 與 Adj. MCH1 交叉分析（兩月份並列）
- 輸出：月份對比 (By Shop)、Adj. SST 樞紐對比、Adj. MCH1 樞紐對比、RAW
     """,
     None),

    ("🔒 Safety Stock Review",
     """
- **用途**：全面檢視各店舖每件貨品的安全庫存（Safety Stock）設定是否過高或不足，自動計算建議調整量。
- **情境卡主導（無須逐項設定）**：進入即預設套用 **「⚖️ 平季日常」**，可一鍵切換 5 個日常／季節情境（平季日常／推廣前／推廣後／旺季前／旺季後）及 3 個特別情境（只加不減（先觀察）／經常缺貨／熱賣爆單／清貨／加快收緊），另設「🎯 公司指定全線總量」入口與「三問幫手」。
- **透明化計算邏輯與執行前預計結果**：選定情境卡後，主畫面會即時列出分步計算公式、具體試算例子及規則預計結果；上載資料 ≤ 30,000 列時更會**自動試算本檔預計增減、歸零與封頂件數**（> 30,000 列改為按鈕觸發），確認合預期再匯出。
- **進階微調與報表顯示按需展開**：原有人手設定（調整方向、計算方式、三類店舖目標天數、趨勢微調、分級保底、緩衝帶、單次下調上限、店舖性質篩選）均收於「✏️ 自訂／進階微調」；改動任何一項會即時將情境標籤標示為「自訂（由某情境微調）」，絕不脫節。
- **匯出 Excel 先看哪一頁**：共 7 個工作表——店務同事建議先看 **「店舖問題 SKU」**（已按店舖整理好需加減的貨品及原因）；管理層與採購同事可先看 **「SUMMARY」** 及 **「By Shop」** 掌握整體影響與調整總量。
     """,
     """
### 一、日常預設計算方式（周轉天數）
1. **核心公式**：**建議安全庫存 ＝ 平均每日銷量 × 目標周轉天數**（向上取整至整數件）。
   - **一般貨品**：平均每日銷量 ＝ 過去 90 日銷量（Sold Qty P90D）÷ 90 日。
   - **上市未滿 90 日的新品**：改以實際上架日數計算日均銷量（最少按 3 日計），避免因上架時間短而低估需求。
   - **目標天數預設值**：Tourist 10 日、Mix 9 日、Non Tourist 7 日（可調範圍放寬至 **5–21 日**，方便因應推廣前／旺季前備貨或推廣後／旺季後去庫調整）。
2. **保底與零銷量規則（配合貨倉 MOQ 2 件操作）**：
   - 有銷量或 90 日內上市的新品，建議值最少保底 **3 件**（因貨倉補貨 MOQ 大多至少 2 件，保底低於 3 件會令店舖跌至 SOH 0 件才觸發補貨；受保底影響的項目會在「店舖問題 SKU」加註說明）。
   - 過去 90 日零銷量的舊品不會觸發保底，維持 **0 件**，避免為滯銷貨品囤貨。

### 二、內置情境卡與調整方向
3. **兩層共八種內置情境卡（預設套用「平季日常」，載入後仍可於進階區微調）**：
   - **日常／季節（5 種）**：
     - **平季日常（基準，預設）**：可加可減、周轉 10／9／7 日、統一 3 件保底、±1 件緩衝帶、單次下調上限 60%。
     - **推廣前（備貨）**：只可增加、周轉 14／12／10 日、單向上升趨勢微調（1.0–1.3）、高／中／低銷保底 6／4／3 件。
     - **推廣後（回落去庫）**：可加可減、周轉 8／7／6 日、關閉趨勢微調、±1 件緩衝帶、單次下調上限 60%。
     - **旺季前（提早蓄水）**：只可增加、服務水平（95%）配 14／12／10 日、趨勢微調（0.9–1.35）、高／中／低銷保底 6／4／3 件。
     - **旺季後（收水降倉）**：可加可減、周轉 9／8／6 日、單向下修趨勢微調（0.7–1.0）、±1 件緩衝帶、單次下調上限 60%。
   - **特別情境（3 種 ＋ 1 入口）**：
     - **只加不減（先觀察）**：只可增加、周轉 10／9／7 日、統一 3 件保底、±1 件緩衝帶；不削減現有設定，亦不對 ND 或 90 日零銷舊品歸零。
     - **經常缺貨／熱賣爆單**：只可增加、服務水平（97.5%）配 12／11／9 日、趨勢微調（0.9–1.35）、高／中／低銷保底 6／4／3 件。
     - **清貨／加快收緊**：可加可減、周轉 6／6／5 日、單向下修趨勢微調（0.7–1.0）、關閉緩衝帶、單次下調上限 80%。
     - **公司指定全線總量（入口）**：一鍵展開「指定全線總量分配（Target Safety）」區塊。
4. **只可增加 vs 可加可減**：
   - **只可增加**：只會建議調高不足的貨品，不會削減任何現有設定，亦不會建議將貨品轉為 ND 停補貨；已是 ND 的店舖不會被調高。
   - **可加可減**：同時削減設定過高的貨品；已是 ND 的店舖及過去 90 日零銷量的舊品會建議將安全庫存歸零，並對零銷量舊品標示建議轉為 ND（若屬彩妝 02 - MAKE UP 或自家品牌 Private Label 會一併加註提醒）。
4. **新品保護（上市 90 日內）**：
   - 上市日期（Launch Date）距離報表截止日期 90 日內的新品，即使暫未有銷量，亦不會被建議歸零或轉為 ND，並在報表標記為 `New SKU (3 Month)` 以便跟進。

### 三、四種計算方式與進階設定
5. **四種計算方式**（主畫面預設顯示，點選即顯示說明與簡易例子）：
   - **周轉天數（預設）**：按「日均銷量 × 目標天數」向上取整，最直觀且與 Safety Stock x NetStock Review 口徑一致。
   - **月銷倍率（舊版相容）**：按店舖性質以 Overstock 上限比率與 OOS 底線比率推算合理區間，方便與過往報表對帳。
   - **雙基準包絡（較保守）**：同時計算「周轉天數」與「月銷倍率」，取兩者較高者，防缺貨保護較強。
   - **服務水平（統計緩衝）**：在周轉天數基礎上，按過去三個月（M-2／M-1／本月）銷量波動額外加上安全緩衝；可選 90%／95%／97.5%／99% 保護水平，比率越高緩衝越多。
6. **趨勢微調與分級保底**（收於「⚙️ 進階設定」，預設關閉）：
   - **近期銷量趨勢微調**：對比最近兩個月與前兩個月的銷量走勢，正在上升的貨品適度調高建議量、下滑的適度調低（預設上下限 ±30%）。
   - **按銷量分級保底**：取代統一最少 3 件，同一貨品按各店銷量高低設不同保底（預設高銷 5 件、中銷 3 件、低銷 3 件、零銷 0 件；有銷量店舖強制不少於 3 件以配合貨倉 MOQ 2 件操作）。
   - **變動緩衝帶（Deadband）**：當 `|建議值 − 現時值| ≤ 設定件數`（預設 1 件）時視為不變，減少店舖細碎調整（不影響 ND 歸零、零銷量退場及 Target Safety）。
   - **單次下調上限**：可加可減模式下限制單次減幅不超過設定百分比（預設 60%），並於 RAW「原公式建議 Safety」「下調上限提示」及「店舖問題 SKU」保留原本公式建議件數，由用家決定最終數字（不影響 ND 歸零、零銷量退場及 Target Safety）。
7. **指定全線總量分配（Target Safety，選用）**：
   - 適用於推廣期或大堆頭陳列：可上載 Excel／CSV 清單或於表格填寫指定貨品的**全線合計件數**，系統會按「過去 90 日銷量佔比 50% ＋ 現有安全庫存佔比 50%」分配至各間 RF 店舖（ND 店舖不參與）。
   - 指定總量會直接覆寫該貨品的建議值（不受「只可增加」限制），其餘未指定貨品照常以公式計算。推廣期完結後請記得調回一般設定。

### 四、匯出 Excel 工作表導讀（共 7 頁）
- **說明**：列明本次執行參數、計算規則及圖解，開啟檔案時預設顯示本頁。
- **店舖問題 SKU**：店務同事首選——按店舖整理所有需行動項目（安全庫存不足、過高或建議轉 ND），逐列附白話原因、建議加減件數及建議後預計可售日數。
- **SUMMARY**：管理層總覽——涵蓋增減分類、ND 退場統計、分類交叉表、影響範圍（受影響品牌／採購／店舖數）及仿樞紐分析表（按 Buyer／Brand 及按店舖）。
- **By Shop**：各店舖層級的調整件數與受影響 SKU 數彙總。
- **Shop Stock Status**：採購人員 × 品牌的庫存異常分佈。
- **Safety Stock 數據分析摘要**：關鍵指標總覽。
- **RAW**：全線店舖 × SKU 逐列明細，保留現時設定、建議值、建議周轉日數、銷量帶與銷量存貨分類等全部對照欄位。
     """,
     ({"path": "assets/safety_basis_guide.png", "inline": True, "first": True,
       "caption": "🖼️ **圖一：四種計算方式與進階開關對照（預設：周轉天數）** — 左上為日常預設公式，其餘三種方式與兩個微調開關均收於「進階設定」；最下方以同一件貨品示範四種方式的結果差異。"},
      {"path": "assets/safety_logic_guide.png", "inline": True,
       "caption": "🖼️ **圖二：舊版「月銷倍率」兩步計算圖解（進階參考）** — 詳解進階設定中舊版上限與底線公式的運算步驟；右下角綠框附日常預設「周轉天數」公式速覽。點擊圖片可放大檢視。"})),

    ("💰 GMROI Safety Review",
     """
- **支援分批檢視（500 隻 SKU × 95 間店舖）**：只要每隻 SKU 帶齊全線店舖，全部商品定位、GMROI DOS 上限封頂與 4 大風險警示皆採絕對門檻與逐 SKU 獨立計算，分批與全盤結果 100% 一致
- **反推估算 GP% 與全線 GMROI**：沿用 By SKUxShop 移動平均單位成本反推前台估算 GP%（未含後返 Back Margin）及含 D001 總倉的全線估算 GMROI
- **疊加 GMROI DOS 上限封頂**：按「目標 GMROI」反推每隻 SKU 的最高平均存貨天數，並按佔比封頂店舖 Safety（保留 3 件 MOQ 保底及單次下調上限保護）
- **4 大風險警示例外管理**：自動區分 `1A 快流缺貨 (D001有貨-RP補派)`、`1B 快流缺貨 (D001見底-Buyer追貨)`、`2 低 GP 超 DOS 上限`、`3 高 GP 慢流高 Safety 低周轉`、`4 店舖積壓但 D001 見底`
- **輸出 7 張工作表（附清晰用途說明）**：`說明與工作表指引` → `紅燈異常總覽 Top 30` → `SKU級 GMROI與D001摘要` → `Buyer與類別彙總` → `Buyer行動清單` → `店舖行動清單`（已隱藏成本） → `SKU×Shop Safety明細`
     """,
     """
1. **什麼是 GMROI 與 DOS 上限**：`GMROI ＝ 年化毛利額 ÷ 平均全線存貨成本 ＝ GP% ÷ (1 − GP%) × 存貨周轉率`（反映每 $1 存貨一年賺回多少毛利；低 GP 名牌快流可憑高周轉跑贏高 GP 慢流）。由目標 GMROI 反推：`最高平均 DOS 上限 ＝ 365 × GP% ÷ ((1 − GP%) × 目標 GMROI)`；例如 15% GP 在 2.5x 目標 GMROI 下全公司上限僅 25.8 日。店舖端按設定佔比（預設 25%，最低 4.0 日）計算 Safety 上限件數並封頂，其餘緩衝留於 D001（D001 → 店舖僅需 2 日）。
2. **如何決定調整 Safety（三步決策法）**：① 先守 GMROI DOS 上限封頂（嚴守 3 件 MOQ 保底，舊品零銷量歸零）；② 再看 D001 有無貨分責——快流缺貨而 D001 有貨（警示 1A）才由 RP 調高店舖 Safety 並補派，D001 見底（警示 1B）則由 Buyer 追貨補池；③ 高 GP 慢流（DOS ≥ 90 日）收緊至 Min Display（3 件）釋放現金，並配合「店舖自行申請 Safety 調整機制」由前線實測回饋微調。
3. **商品定位（絕對門檻，不隨批次改變）**：依估算 GP%（低 GP ≤ 20%／高 GP ≥ 40%）與動銷速度（快流 ≥ 3.0 件/店/月或全線 DOS ≤ 45 日；慢流 ≥ 90 日）劃分，確保任一 500 SKU 批次與全盤結果一致。
4. **保密隔離**：管理層頁含反推成本與估算毛利；`店舖行動清單`已自動移除成本、GP% 與毛利欄位，可直接轉發店舖或 OM 執行（`HB87／HC72／HB41` 加大 Safety 標橙提示向 OM 查詢）。
     """),

    ("📦 Stock Impact Analysis",
     """
- 以 Shop Stock Qty = 0（缺貨）為核心，分析存貨對 Sold Qty 的因果影響（無貨就無銷售）
- 缺貨模式判別：長期缺貨（≥2 期）/ 間歇缺貨（1 期）/ 恢復供貨 / 無缺貨
- 銷售損失雙基準並列：M-2 Sold 為需求基準 vs P90D 90 天月均為基準（只計 RF 店）
- 📦 **SKU 月銷量和存量分析**：按 SKU 計算各 Nature（Tourist/Mix/NT）月均銷售與庫存，低存貨優先
- 🎯 **存貨分佈分析**：Mix / Non Tourist Turnday 分級（7-14 日標準）、Nature 存貨對比
- ⚠️ **存貨失衡 SKU 判定**：Tourist 缺貨 + Non Tourist/Mix 過剩 → 找出配置不當
- 🔄 **跨 Nature 調貨建議**：Tourist 缺貨但 Mix/NT 有可釋放件數 → 可調貨優先清單
- ⚖️ **低存貨 SKU 分配決策**：D001 + Shop Stock < N 件時分析 NT RF 浪費與 ND 囤積
- 🔍 **by-SKU 缺貨 Review**：含 D001 倉庫三期貨量 → 區分「倉庫有貨（補貨問題）」vs「源頭斷貨」
- 📊 **多維度彙總**：By Brand / Buyer / Category (Adj. MCH1) 缺貨影響
- 門檻只影響低存貨分配決策，不限制整體分析的 SKU 範圍
- 預設只分析 Warehouse SKU，可切換納入 Vendor
     """,
     """
缺貨銷售影響分析判別：
1. **缺貨判定** = Shop Stock Qty = 0（嚴格標準，三期 M-2 / M-1 / CM 各自判定）
2. **缺貨模式**：長期缺貨（≥2 期）/ 間歇缺貨（1 期）/ 恢復供貨（前期缺貨 → CM 有貨）/ 無缺貨
3. **銷售損失（M-2 基準）** = max(0, Sold Qty M-2 − 缺貨當期 Sold)，以 M-2 銷售為需求基準
4. **銷售損失（P90D 基準）** = max(0, Shop Monthly Sold Qty P90D − 缺貨當期 Sold)，以 90 天月均為基準
5. **影響判定** = 任一期缺貨且有需求證據（M-2 Sold 或 P90D > 0），且只計算 RP Type = RF 的店舖
6. **Shop Nature 優先級**：Tourist > Mix > Non Tourist（彙總按 Tourist 缺貨嚴重度排序）
7. **SKU 調貨建議**：Tourist 缺貨但同 SKU 在 Non-Tourist/Mix 仍有存貨 → 找出存貨配置不當
8. 預設只分析 Warehouse SKU；支援多維度彙總：By Brand / Buyer / Category (Adj. MCH1) / Item Class
     """),

    ("📦 Stock Impact Analysis (簡化)",
     """
- 簡化版缺貨銷售影響分析，輸出 RAW、SKU Monthly Sales&Store、New、Stock Impact Dashboard 四個工作表
- SKU Monthly Sales&Store **保留原版所有欄位**（含 Vendor MC/Adj. MCH1/Item Status/Launch Date/Item Class/Is New SKU），並 **新增** M-2, M-1 的 D001 存貨、店舖總存貨及 M-2, M-1, MTD 的店舖總銷售量（不分 Shop Nature，D001_MTD/ShopStock_MTD 已存在於原版不重複）
- New 工作表為 SKU 級 SOH Tier 分佈及有賣與有貨比率；Dashboard 另加低存貨 SKU 及有賣與有貨比率指標
- 適合快速查看各 SKU 三期存貨與銷售趨勢
     """,
     None),

    ("📉 Past 90 Days 0 Sales",
     """
- 篩選「過去 90 日零銷售（Sold Qty M-2 / M-1 / CM-MTD 及 Sold Qty (P90D) 皆 ≤ 0）、但店舖仍有存貨（Shop Stock Qty LM 與 CM 皆 > 0）」的 SKU×Shop 記錄
- RAW 只輸出 23 個指定欄位（Site Code / Shop Name / OM / Shop Nature / Brand / SKU / SKU Desc / Vendor MC / Item Status / Launch Date / Item Class / RP Type / Shop Stock Status / Safety Stock (現時) / Sold Qty M-2 / M-1 / CM-MTD / P90D / Shop Stock Qty CM / LM / Excess Stock Qty / Shop On Order PO Qty (CM) / Buyer）
- 輸出：RAW、Summary by Shop
     """,
     None),

    ("📦 P90D 0 Sales Review(Shop回覆)",
     """
- 篩選 `Shop Stock Status` 為 P90D 0 Sales 狀態且 `Shop Stock Qty (LM)` 大於 0 的 SKU×Shop 記錄（LM 或 CM 為 0 者不計算；LLM 欄存在時另須 `(LLM)` 大於 0，排除列數列 warning）
- 按店舖統計 P90D 0 Sales SKU 總數（已刪除重複）及庫存總數，各分類同時顯示 SKU 數與庫存總數，分類維度可切換：MAKE UP（Adj. MCH1 為 02 - MAKE UP）／Non-MAKE UP、Item Class（A1／A2／A3／B／C／D）、Adj. MCH1（15 個大類），或交叉維度：MAKE UP × Item Class、MAKE UP × Adj. MCH1（每個店舖／分組按 MAKE UP／Non-MAKE UP 逐列，欄為次分類分項 SKU 數及「小計 SKU 數」，無該主分類資料者不列該列）；空白值歸入「空白」組
- 各店舖按 Shop Stock Qty (CM) 由大至小取前 10 列（預設只限 Non-MAKE UP；勾選「包括 MAKE UP SKU」後一併計算），附店內庫存排名及空白「店舖回覆」欄供店舖填寫
- Top 10 欄位不含 Shop Stock Status（全表皆為 P90D 0 Sales 狀態），改為顯示 Supply Source；另以 Shop Stock Qty (LLM)／(LM) 依次置於 Shop Stock Qty (CM) 之前，對照三個月快照的坐貨情況（LLM 欄存在時；舊檔缺欄則不顯示）
- 按 Shop Nature 及 OM 統計分佈（涉及店舖數、SKU 數、行數、分類分項 SKU 數、庫存總數，分組欄隨分類維度變動）
- 按 SKU 統計出現 P90D 0 Sales 的店舖數（已刪除重複），另計算「店舖總數 (分母)」（本次上載資料經 Shop Nature 篩選後的店舖總數）、「無銷售店舖佔比」（無銷售店舖數 ÷ 店舖總數）及排名，按無銷售店舖數由大至小排序，方便識別最多店舖積壓的 SKU
- 另設「最多店舖無銷售SKU」摘要工作表：按無銷售店舖數取前 20 個 SKU，附 SKU 屬性、無銷售店舖數、店舖總數 (分母)、無銷售店舖佔比及庫存總數；完整清單仍保留於 By SKU
- 按 Buyer 統計出現 P90D 0 Sales 的店舖數（已刪除重複），按出現店舖數由大至小排序，方便識別最多店舖積壓的採購負責人
- **Block 數統計**：來源檔有 `Shop Blocked Qty (CM)`（店舖已安排退貨）且有 P90D 0 Sales 待退列時另加一頁，按 SKU 彙總待退件數——出現店舖數、行數、待退件數合計、待退後剩餘庫存合計、全數待退店舖數；只計 P90D 0 Sales 且待退件數大於 0 的列，**包括待退後 Shop Stock Qty (CM) 已扣至 0（全數待退）而被主表剔除的列**——這些列在主表完全看不到，須靠此頁核對
- 所有工作表均不含 Value／COGS／GP 欄位
- 輸出：By Shop、店舖90日零銷售Top 10 SKU回覆、最多店舖無銷售SKU、By Nature、By OM、By SKU、By Buyer（有 P90D 0 Sales 待退資料時另加「Block 數統計」）
     """,
     """
針對 `Shop Stock Status` 去除前後空格後完全相符者收錄：
1. 只收錄 P90D 0 Sales 狀態的列（且 Shop Stock Qty (LM) 及 (CM) 須大於 0，LM 或 CM 為 0 者不計算；LLM 欄存在時另須 Shop Stock Qty (LLM) 大於 0——三個月快照皆有貨才算 90 日真坐貨，排除列數按 CM／LLM 原因分別列 warning），其他狀態一律排除
2. MAKE UP 分類＝Adj. MCH1 去除前後空格後等於 02 - MAKE UP，其餘（含空白）為 Non-MAKE UP
3. SKU 數一律已刪除重複；庫存總數為 Shop Stock Qty (CM) 加總
4. 以 Item Class 或 Adj. MCH1 分類時，分組欄按固定順序排列（Item Class：A1→D；MCH1：編號排序），空白值歸入「空白」組
5. 店舖總數（分母）＝清理及 Shop Nature 篩選後的上載資料店舖數（Site Code 已刪除重複、空白不計），不是只有 P90D 0 Sales 的店舖數；無銷售店舖佔比＝出現店舖數 ÷ 店舖總數，Excel 以 0.0% 顯示
6. Block 數統計只計 Shop Stock Status 為 P90D 0 Sales 且 Shop Blocked Qty (CM) 大於 0 的列，不受主表「Shop Stock Qty (CM) 大於 0」準則限制（待退件數已於清理階段由 Shop Stock Qty (CM) 扣走，全數待退的列在主表會被剔除）；來源檔沒有該欄時不輸出此頁
     """),

    ("📦 P90D 0 Sales Review(個別店舖)",
     """
- 供個別店舖查閱自身 P90D 0 Sales 情況，篩選準則與店舖回覆版相同（`Shop Stock Status` 為 P90D 0 Sales 狀態且 `Shop Stock Qty (LM)` 及 `(CM)` 大於 0；LLM 欄存在時另須 `(LLM)` 大於 0）
- 分類固定以 MAKE UP 分類統計（MAKE UP／Non-MAKE UP 同時顯示 SKU 數與庫存總數），適合個別店舖原始資料
- 各店舖全部列按 Shop Stock Qty (CM) 由大至小排序，包括 MAKE UP 與 Non-MAKE UP 全部 SKU，不設「店舖回覆」欄，供店舖查閱自身其他零銷售 SKU 情況
- ALL SKU 明細欄位不含 Shop Stock Status（全表皆為 P90D 0 Sales 狀態），改為顯示 Supply Source；另以 Shop Stock Qty (LLM)／(LM) 依次置於 Shop Stock Qty (CM) 之前，對照三個月快照的坐貨情況（LLM 欄存在時；舊檔缺欄則不顯示）
- 按 Shop Nature 及 OM 統計分佈（涉及店舖數、SKU 數、行數、分類分項 SKU 數、庫存總數）
- 按 SKU 統計出現 P90D 0 Sales 的店舖數（已刪除重複），另計算店舖總數（分母）及無銷售店舖佔比，按出現店舖數由大至小排序
- 按 Buyer 統計出現 P90D 0 Sales 的店舖數（已刪除重複），按出現店舖數由大至小排序
- 六個工作表均不含 Value／COGS／GP 欄位
- 輸出：By Shop、店舖90日零銷售ALL SKU、By SKU、By Buyer、By Nature、By OM
     """,
     """
篩選與店舖回覆版相同：
1. 只收錄 P90D 0 Sales 狀態的列（且 Shop Stock Qty (LM) 及 (CM) 須大於 0，LM 或 CM 為 0 者不計算；LLM 欄存在時另須 Shop Stock Qty (LLM) 大於 0——三個月快照皆有貨才算 90 日真坐貨，排除列數按 CM／LLM 原因分別列 warning），其他狀態一律排除
2. MAKE UP 分類＝Adj. MCH1 去除前後空格後等於 02 - MAKE UP，其餘（含空白）為 Non-MAKE UP
3. SKU 數一律已刪除重複；庫存總數為 Shop Stock Qty (CM) 加總
     """),

    ("🚚 P90D 0 Sales Review(轉貨模式)",
     """
- 讀取檔案後先列出候選轉出店舖（Sold Qty (P90D) ≤ 0 且 Shop Stock Qty (CM) > 0；`Shop Stock Qty (LM)`／`(LLM)` 欄存在時另須 > 0——90 日有貨準則；`Launch Date` 欄存在時排除 90 天內新品），由使用者勾選指定轉出店舖（Site Code｜Shop Name）；未勾選轉出店舖不能執行
- **MCH 篩選（執行前）**：可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除任何分類即為排除該分類），被排除的分類不會轉出，亦不會作為接收店；篩選只收窄範圍，不改變已選分類內的分配結果，排除列數會列 warning；來源缺 `Adj. MCH1` 時自動略過並顯示提示
- 轉出：已選店舖中符合上述 0 Sales 準則（含 90 日有貨準則與新品除外）且有庫存的列，轉出數量為 Shop Stock Qty (CM) 全數，不設上限，不分 OM 群組
- 接收：同 SKU、非轉出店舖、Sold Qty (P90D) > 0 的店舖（有銷售記錄），不論有無庫存；`RP Type` 欄存在時排除 RP Type＝ND 的店舖（ND 不再補貨，調入只會形成新的積壓，排除列數列 warning）；接收後庫存＝調前庫存＋分配數量
- **接收店舖集中模式（預設「按件數自動集中」）**：同 SKU 轉出 3 件或以下集中 1 間、4–6 件 2 間；10–30 件最多 5 間，之後每 30 件加 1 間（30–60 件 6 間、60–90 件 7 間）；每間以 2–3 件為目標，MCH2＝`0302 - MINIATURE` 迷你裝每間 4 件（4 件或以下集中 1 間）。只取 Sold Qty (P90D) 最高的店舖（同銷量以 Site Code 排序）；分配時每間先保底 2 件，餘量再按銷售比例分配，避免每店只收到 1 件、出貨要分多箱；可改為「不限」（全數有銷售店舖按比例分配）或固定「集中 1–2 間／3–4 間」
- 分配：只有一間接收店時全數給該店；「不限」時有多間接收店按各店 Sold Qty (P90D) 的銷售比例分配（最大餘數法取整數件），力求轉出總量全數被接收
- **接收量上限（可選，預設不限）**：勾選「補到 14 日」封頂時，每間接收店最多接收其 14 日需求（Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0）；集中選店會先排除 14 日需求已為 0（已滿倉）的候選店，「按件數自動集中」所選店舖需求不足時依銷量次序向後遞補仍有空間的店舖；超出上限的餘量在尚有需求的接收店之間重新分配，仍未派完者列未分配（狀態「接收店 14 日需求已滿（保留原店）」；全部候選店皆滿倉時亦標示此狀態，而非「無接收店舖」）
- 同 SKU 沒有接收店舖時不轉出，保留於原店舖，列於「SKU 轉貨彙總」的未分配量
- 轉貨單另附 `Adj. MCH1` 與 `Supply Source`（供貨來源，取自來源檔；缺欄時留空）欄，並有「轉出店 Sold Qty (P90D)」與「接收店 14 日需求 (件)」兩欄供稽核；SKU 轉貨彙總附 `Adj. MCH1` 欄；轉貨單欄位按分組著色（黃色＝轉出店與轉貨數量（加粗）、淺藍色＝接收店相關欄位，表頭附篩選）
- 輸出：說明、轉貨單（轉出店 → 接收店）、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）
     """,
     """
1. 0 Sales ＝ Sold Qty (P90D) ≤ 0；有庫存 ＝ Shop Stock Qty (CM) > 0；有銷售記錄 ＝ Sold Qty (P90D) > 0；90 日有貨準則與新品除外於對應欄位（LM／LLM／Launch Date）存在時生效，欄不存在時不檢查
2. 轉出與接收均套用側邊欄的 Shop Nature 篩選；本模式不做 Safety、周轉天數或調貨觸發判斷
3. MCH 篩選於執行前設定（預設全部 Adj. MCH1 都包含）；被排除分類的列既不轉出，也不接收，排除列數見 warning
4. 轉貨單配對：同 SKU 內，轉出店依 Site Code 排序，接收店依分配量由大至小排序，依序配對成「轉出店 → 接收店」行，各行數量合計與分配一致
5. 「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與銷售），請先修正來源資料
     """),

    ("🚚 ND SKU with Stock Review(轉貨模式)",
     """
- 讀取檔案後先列出候選轉出店舖（RP Type＝ND 且 Shop Stock Qty (CM) > 0，另附「有銷售 ND SKU 數」＝ND 列中 Sold Qty (P90D) > 0 的 SKU 數），由使用者勾選指定轉出店舖（Site Code｜Shop Name）；未勾選轉出店舖不能執行
- **MCH 篩選（執行前）**：可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除任何分類即為排除該分類），被排除的分類不會轉出，亦不會作為接收店；篩選只收窄範圍，不改變已選分類內的分配結果，排除列數會列 warning；來源缺 `Adj. MCH1` 時自動略過並顯示提示
- 轉出：已選店舖中 RP Type＝ND 且有庫存的列，轉出數量為 Shop Stock Qty (CM) 全數，不設上限，不分 OM 群組（即使該列仍有銷售記錄亦照轉——ND 店不補貨，庫存最終只會積壓在該店舖；轉貨單「轉出店 Sold Qty (P90D)」欄列明銷量供核對）
- 接收：同 SKU、非轉出店舖、RP Type＝RF 且 Sold Qty (P90D) > 0 的店舖（有銷售記錄），不論有無庫存；接收後庫存＝調前庫存＋分配數量
- **接收店舖集中模式（預設「按件數自動集中」）**：同 SKU 轉出 3 件或以下集中 1 間、4–6 件 2 間；10–30 件最多 5 間，之後每 30 件加 1 間（30–60 件 6 間、60–90 件 7 間）；每間以 2–3 件為目標，MCH2＝`0302 - MINIATURE` 迷你裝每間 4 件（4 件或以下集中 1 間）。只取 Sold Qty (P90D) 最高的 RF 店舖（同銷量以 Site Code 排序）；分配時每間先保底 2 件，餘量再按銷售比例分配，避免每店只收到 1 件、出貨要分多箱；可改為「不限」（全數有銷售 RF 店舖按比例分配）或固定「集中 1–2 間／3–4 間」，其餘有銷售店舖不獲該 SKU 的分配；轉出總量仍力求全數接收
- **接收量上限（可選，預設不限；可與集中模式併用）**：勾選「補到 14 日」封頂時，每間接收店最多接收其 14 日需求（Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0）；集中選店會先排除 14 日需求已為 0（已滿倉）的候選店，「按件數自動集中」所選店舖需求不足時依銷量次序向後遞補仍有空間的店舖；超出上限的餘量在尚有需求的接收店之間重新分配，仍未派完者列未分配（狀態「接收店 14 日需求已滿（保留原店）」；全部候選店皆滿倉時亦標示此狀態，而非「無接收店舖」）
- 分配：只有一間接收店時全數給該店；有多間時按各店 Sold Qty (P90D) 的銷售比例分配（最大餘數法取整數件），力求轉出總量全數被接收；集中模式下按獲選店舖的銷售比例重新分配
- 同 SKU 沒有接收店舖時不轉出，保留於原店舖，列於「SKU 轉貨彙總」的未分配量
- 轉貨單另附 `Adj. MCH1` 與 `Supply Source`（供貨來源，取自來源檔；缺欄時留空）欄，並有「轉出店 Sold Qty (P90D)」與「接收店 14 日需求 (件)」兩欄供稽核；SKU 轉貨彙總附 `Adj. MCH1` 欄；轉貨單欄位按分組著色（黃色＝轉出店與轉貨數量（加粗）、淺藍色＝接收店相關欄位，表頭附篩選）
- 輸出：說明、轉貨單（轉出店 → 接收店）、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）
     """,
     """
1. RP Type＝ND（轉出列）與 RP Type＝RF（接收店）為去除前後空格、大小寫不敏感的比對；`RP Type` 為必要欄位，缺失即停止計算；空白或其他非 RF／ND 的值一律不納入轉出與接收（列 warning）
2. 有庫存 ＝ Shop Stock Qty (CM) > 0；有銷售記錄 ＝ Sold Qty (P90D) > 0；轉出列不看銷售記錄，接收店必須有銷售記錄
3. 轉出與接收均套用側邊欄的 Shop Nature 篩選；本模式不做 Safety、周轉天數或調貨觸發判斷
4. MCH 篩選於執行前設定（預設全部 Adj. MCH1 都包含）；被排除分類的列既不轉出，也不接收，排除列數見 warning
5. 轉貨單配對：同 SKU 內，轉出店依 Site Code 排序，接收店依分配量由大至小排序，依序配對成「轉出店 → 接收店」行，各行數量合計與分配一致
6. 「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與銷售），請先修正來源資料
7. 接收店舖集中模式只影響每個 SKU 的接收店數目與分配，不改變轉出總量；被排除的有銷售店舖不會收到該 SKU 的轉貨，警告訊息會列出未納入的「SKU × 有銷售接收店」組合數
8. 本模式不看銷售記錄（90 日有貨準則與新品除外不適用）；轉貨單「轉出店 Sold Qty (P90D)」欄供核對仍在售的轉出列
     """),

    ("🚚 ND 清貨轉貨(同 OM) (轉貨模式)",
     """
- 參照「D 清貨轉貨／D2 清貨轉貨（ND 限定）」的邏輯：由指定 ND 店舖清往 **同一個 OM** 的 RF 缺貨店，接收量按該店的 **Safety Stock 缺口**決定（不按銷售比例派完）
- 讀取檔案後先列出候選轉出店舖（RP Type＝ND 且 Shop Stock Qty (CM) > 0；清貨範圍選「只清無銷量 ND」時另須 Sold Qty (P90D) ≤ 0），由使用者勾選指定轉出店舖（Site Code｜Shop Name）；未勾選轉出店舖不能執行
- **① 清貨範圍（二選一，預設「只清無銷量 ND」）**：「只清無銷量 ND」＝D2 邏輯，只轉 Sold Qty (P90D) ≤ 0 的 ND 有庫存列，有銷量的 ND 完全不動；「全部 ND」＝D 邏輯，ND 淨庫存 > 0 即全數轉出，無銷量者先清（來源類型「ND清貨轉出」）、有銷量者隨後照轉（來源類型「ND轉出」）
- **不作來源的 Shop Nature（A4，多選，預設不選）**：只影響來源側，被選的 Nature 即使有庫存亦不轉出（最常用是 Tourist 遊客店只收不出），但仍可作為接收店；被排除的列數與件數見 warning，候選店舖清單亦不計入
- **接收優先次序（A4，勾選，預設關）**：開啟後在「緊急缺貨」「潛在缺貨」兩級之內先補 Tourist，再 Mix，再 Non Tourist（其他 Nature 最後），同 Nature 仍按 Sold Qty (P90D) 降序；關閉時一律按銷量降序
- **總庫存（A2，可勾選，預設開）**：缺貨判定改用總庫存 = `Shop Stock Qty (CM)` + `Shop On Order PO Qty (CM)` + `Shop Pending Receive`，避免向已在補貨途中的店重複補貨；來源檔沒有在途欄時總庫存＝淨庫存並列 warning。取消勾選則只看淨庫存
- **RF 過剩作來源（A1，可勾選，預設關，只在「全部 ND」時有效）**：已選店舖中的 RF 店若總庫存 > Safety 亦可出貨，可轉量 = min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)（來源類型「RF過剩轉出」）；同組（SKU × OM）銷量最高的 RF 店受保護（同組銷量全部相同或全為 0 時保護失效）；配對次序為 ND 清貨 → ND 轉出 → RF 過剩；開啟後候選清單會一併列出 RF 過剩店舖，並多一欄「RF 過剩 SKU 數」
- **② 指定轉出店舖**：候選清單附「ND SKU 數」「無銷量 ND SKU 數」「有銷量 ND SKU 數」「可轉出庫存 (件)」（開啟 A1 時另有「RF 過剩 SKU 數」），切換清貨範圍或兩個開關時候選清單即時重算
- **③ MCH 篩選（執行前）**：可選擇包含的 `Adj. MCH1` 分類（預設全部包含；移除任何分類即為排除），被排除的分類不會轉出，亦不會作為接收店，排除列數列 warning
- **接收（需求方）**：同 SKU、非轉出店舖、**同一個 OM**、RP Type＝RF，且有其中一級缺口（以總（或淨）庫存判斷，口徑見上方「總庫存」）：
  - **緊急缺貨（優先 1）**：總（或淨）庫存 = 0 且有銷量 → 需求 = max(Safety Stock, 2)
  - **潛在缺貨（優先 2）**：總（或淨）庫存 < Safety Stock → 需求 = Safety Stock − 總（或淨）庫存
  - 排序：緊急先於潛在；同級按上述「接收優先次序」（開啟時）或 Sold Qty (P90D) 降序，再按 Site Code
- **配對**：逐個來源清貨（無銷量 ND 先、有銷量 ND 後、RF 過剩最後，同級按 Site Code），把該來源的貨按接收店優先次序填滿，再處理下一個來源；ND 轉出量為 Shop Stock Qty (CM) 全數，RF 轉出量按上述 B 規則上限，兩者均只受接收需求限制
- **④ 每個來源的接收店數（三選一，預設不限）**：不限（每間最多收其需求）／最多 2 間（貨集中但可能清不完）／最多 2 間（優化版）
- **優化版接收上限（A3）**：選優化版後可設「倍數 1×／1.5×／2×」（預設 2×，1.5× 遇 0.5 件向上取整）與「最少 3 件」（預設關，勾選後上限 = max(需求 × 倍數, 3)，Safety 小的店也可一次收 3 件）；兩者只在優化版生效
- **合併轉貨單（A5，勾選，預設關）**：另出一張「合併轉貨單」工作表，同一接收店同一 SKU 合併成一行，`轉出明細（Site Code:件）` 以「HA301:2；HA303:3」列出各來源；主表「轉貨單」仍保留逐個來源明細，兩表數量合計相同
- **避免來源剩 1 件（只適用 ND 來源）**：轉出後只剩 1 件時，先試多轉 1 件（全數轉出）；接收店已無缺口時少轉 1 件（保留 2 件）並列 warning
- 轉貨單另附 `Adj. MCH1`、`Supply Source`、`來源類型`、`接收類型`、`轉出店總庫存 (件)`、`轉出店可轉出量 (件)`、`接收店 Safety Stock (現時)`、`接收店總庫存 (件)`、`接收店需求 (件)`、`接收後庫存 (件)`、`接收後需求餘額 (件)` 欄；欄位按分組著色（黃色＝轉出店與轉貨數量（加粗）、淺藍色＝接收店相關欄位，表頭附篩選）
- 輸出：說明（列出清貨範圍、A1／A2／A3／A4 設定、缺貨判定口徑與本次結果）、轉貨單（轉出店 → 接收店）、轉出店舖彙總、接收店舖彙總（另附需求合計與需求餘額）、SKU 轉貨彙總、MCH1 分類彙總（按 Adj. MCH1；無 RAW）；勾選 A5 時另加「合併轉貨單」
     """,
     """
1. RP Type＝ND（轉出列）與 RP Type＝RF（接收店）為去除前後空格、大小寫不敏感的比對；`RP Type` 與 `Adj. Safety Stock`（Safety Stock (現時)）為必要欄位，缺失即停止計算；空白或其他非 RF／ND 的值一律不納入轉出與接收（列 warning）
2. OM 為選填：空白自成「空白」組（大小寫不敏感、去前後空格）；來源檔沒有 OM 欄時全部店舖視為同一組（等同不限 OM）並列 warning——跨 OM 需求要靠其他模式處理
3. 有庫存 ＝ Shop Stock Qty (CM) > 0；庫存（預設總庫存，含在途）＝ 0 或低於 Safety Stock 才會有缺口；`Shop On Order PO Qty (CM)` 與 `Shop Pending Receive` 為選填，缺欄時 A2 自動退回淨庫存並列 warning；本模式不做周轉天數或 14 日線判斷
4. 轉出與接收均套用側邊欄的 Shop Nature 篩選
5. MCH 篩選於執行前設定（預設全部 Adj. MCH1 都包含）；被排除分類的列既不轉出，也不接收，排除列數見 warning
6. 「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與需求），請先修正來源資料
7. 接收店的 Safety Stock 直接決定可收量：出現大量「接收店需求已滿（保留原店）」時，應先檢視同 OM 的 Safety 設定是否偏低
8. 優化版的倍數與「最少 3 件」只在「最多 2 間（優化版）」時生效；「不限」「最多 2 間」一律以需求為上限，設定不會偷偷放大
9. 合併轉貨單只是輸出格式，不改配對結果；核對總量時以轉貨單或 SKU 轉貨彙總為準（兩表合計相同）
10. A4 的「不作來源的 Shop Nature」只作用於來源側（被排除的店舖仍可收貨），與側邊欄的整體 Shop Nature 篩選（兩側同時生效）是兩回事；兩者同時使用時以較窄者為準
11. RF 過剩作來源只在「全部 ND」時生效（「只清無銷量 ND」下 RF 只收不出）；RF 轉出量受 50%／2 件上限約束，故「轉出店 Shop Stock Qty (CM) 調前」與「轉出店可轉出量 (件)」可能不同，核對時以後者為準
     """),
    ("🧹 強制清貨（全 SKU） (轉貨模式)",
     """
- 對應 KiLo E 家族「強制清貨清單」：退倉、換季、轉陳列時把指定店舖的貨**全數清走**，不只看 ND、也不看銷量
- **清單＝上載的整份 I14 檔**（每個 Site Code × SKU 一列），不需要額外的 ALL 欄或清單檔
- **① 配對範圍（二選一，預設同一個 OM）**：「同一個 OM」只配同 OM 的 RF 店，避免跨 OM 調貨；「跨 OM」不限 OM，清貨最徹底
- **② 指定清貨店舖**：候選清單列出所有有庫存的店舖（不分 RP Type），顯示 RP Type（ND／RF）、SKU 數、無銷量 SKU 數與可轉出件數；未勾選不能執行
- **③ MCH 篩選（執行前）**：可排除 `Adj. MCH1` 分類，被排除的分類不會清出、亦不會作為接收店
- **來源**：ND 全數清出（`Shop Stock Qty (CM)`，不看 `Sold Qty (P90D)`）；RF 只出「Shop Stock Qty (CM) − Adj. Safety Stock」以上部分（保留 Safety，Safety 空白視為 0）
- **接收**：RP Type＝RF、非清貨店舖、未達接收上限——**不必有 Safety 缺口**，已有庫存的店也可收貨
- **接收上限（固定）**：每間接收店上限 = `max(Safety Stock × 2, 3)` 件，已收數量會扣減剩餘容量
- **接收次序**：① 無貨優先（總庫存 = 0 且有銷量）→ ② 低於 Safety → ③ 容量內接收；同級按 Sold Qty (P90D) 降序，再按 Site Code
- **配對**：逐個來源清貨（ND 無銷量 → ND 有銷量 → RF），把該來源的貨按接收次序填入有空位的店舖，再處理下一個來源
- 轉貨單、彙總表欄位與「ND 清貨轉貨（同 OM）」相同；SKU 狀態為「已全數分配」／「無可接收店舖（保留原店）」／「接收容量已滿（保留原店）」
- 輸出：說明（列出模式用途、清貨清單、配對範圍、來源與接收規則、接收上限與本次結果）、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（無 RAW）
     """,
     """
1. `RP Type` 與 `Adj. Safety Stock` 為必要欄位，缺失即停止計算；RP Type 空白或其他值不納入清貨與接收（列 warning）
2. `OM` 為選填：選「同一個 OM」時，OM 空白自成「空白」組；來源檔沒有 OM 欄時全部店舖視為同一組（等同不限 OM）並列 warning
3. 缺口與排序以總庫存判斷（`Shop Stock Qty (CM)` + `Shop On Order PO Qty (CM)` + `Shop Pending Receive`）；缺在途欄時總庫存＝淨庫存並列 warning
4. 本模式**不要求**接收店有 Safety 缺口，只受 `max(Safety × 2, 3)` 上限約束——個別店舖可能收到高於 Safety 的貨，清貨前請確認接收店真的需要該 SKU
5. 大量「無可接收店舖（保留原店）」通常代表沒有 RF 店或全部接收店已滿上限；可改用跨 OM，或先清理其他店舖庫存
6. 轉出與接收均套用側邊欄的 Shop Nature 篩選；MCH 篩選於執行前設定，被排除分類的列既不轉出也不接收
7. 「Site Code × SKU」重複列一律停止計算，請先修正來源資料
     """),
    ("✨ 智能情景調撥 (轉貨模式)",
     """
- 參考 KiLo Reallocation 並善用 I14 倉庫／在途欄位：**無須手動勾選轉出店**，系統按每個 SKU 的 `D001 Net Stock Qty (CM)`（與自訂門檻比較，預設 0 件）自動分流三大情景，並一次同步計算「純同 OM」與「跨 OM（同 OM 優先）」對照方案
- **共用基礎量（每列 `Site Code × SKU`，已自動扣減 `Shop Blocked Qty (CM)`）**：
  - 可用淨庫存 $N = \\max(0,\\ \\text{Shop Stock Qty (CM)} - \\text{Shop Blocked Qty (CM)})$
  - 在途庫存 $P = \\text{Shop On Order PO Qty (CM)} + \\text{Shop Pending Receive (±7 days)}$
  - 總可用庫存 $A = N + P$；日均銷量 $r = \\text{Sold Qty (P90D)} \\div 90$（可切換近月口徑）；現時周轉天數 $T = A \\div r$
- **情景 1（D001 有貨 — 嚴守 Safety 均衡調撥）**：均衡水位 $D_{\\text{eq}} = \\min(D_{\\text{target}},\\ \\sum A_i / \\sum r_i)$（預設 14 日）；ND 全數轉出；RF 低銷多貨店以「總可用庫存（淨＋在途）」計入底線，保留 $\\max(\\text{Safety}_i, \\lceil r_i \\times D_{\\text{eq}} \\rceil)$、可轉出 $\\max(0, \\min(A_i - \\text{保留底線}, N_i))$，**調後總可用庫存嚴格 $\\ge \\text{Safety}_i$** 防觸發自動返貨；接收端以水位拉平法平均分配
- **情景 2（D001 無貨 — 破 Safety 均衡調撥）**：池內均衡水位 $D_{\\text{eq}} = \\min(30\\text{ 日},\\ \\sum A_i / \\sum r_i)$；倉庫無返貨來源，解除 Safety 硬鎖，ND 與 0 銷 RF（非新品）預設全數轉出；有銷量低銷 RF 店（$T_i > D_{\\text{eq}} \\times 1.2$）保留 $\\max(2\\text{ 件保底}, \\lceil r_i \\times D_{\\text{eq}} \\rceil)$，其餘以水位拉平法平均分配給緊張高銷店
- **情景 3（D001 無貨 — 集中銷售調撥）**：ND 與無銷售 RF 店全數轉出；低銷 RF 店依「標準集中」（預設：極低銷 $\\le 2$ 件全出、一般低銷按 `floor(Safety×50%)` 與 7 日銷量較小值保留）或「極致集中」盡量轉出，按 `transfer_rules` 階梯集中配予高銷量 RF 店舖（可開 `Tourist → Mix → Non Tourist` 優先與單店上限）
- **雙軌同時計算（同 OM 優先）**：方案 A＝純 Phase 1（同 OM）；方案 B＝100% 沿用方案 A 作 Phase 1（`同OM優先`）＋ Phase 2 以剩餘可轉出補足同 OM 缺口（`跨OM補足`）
- **硬性區域與安全守衛**：預設限制澳門 `HD*` 不去香港（`HA*`／`HB*`／`HC*`）且 `Windy` 來源僅限 `Windy` 內部流轉；如需由澳門調回香港（例如個別 SKU 澳門大幅落後），可於「步驟四：進階設定」開啟 **「允許澳門調貨至香港」**（選用、預設關閉；可留空＝全部 SKU，或填寫指定 SKU 名單只放行該批 SKU；放寬後上述澳門→香港邊界只對適用 SKU 解除，其餘安全守衛一律不變）；最高銷量 RF 店不轉出；ND 與 0 銷店不接收；同一 SKU 內不兼任轉出與接收；後處理消除單件與餘 1 件（情景 1 帶 Cap Guard 零違規）
- 輸出 9 張工作表：說明（內嵌 3 張教學圖解）、方案對比摘要（含 OM 互調矩陣）、SKU 情景與對比總表、轉貨單（同OM版）、轉貨單（跨OM版-同OM優先）、跨OM增量明細、店舖彙總、MCH1 分類彙總、待跟進清單
     """,
     """
1. `Site Code`、`SKU`、`Sold Qty (P90D)`、`Shop Stock Qty (CM)`、`RP Type`、`Adj. Safety Stock` 為必要欄位；`D001 Net Stock Qty (CM)` 缺欄時一律視為 0 件並列 warning
2. 情景 1 採用「在途庫存計入底線」口徑（`可用淨庫存 + Shop On Order PO Qty (CM) + Shop Pending Receive − 轉出量 ≥ Safety Stock`），且實際轉出量絕不超過可用淨庫存
3. `Shop Blocked Qty (CM)` 已自動由淨庫存扣減，防止把已安排退貨的貨列入調撥
4. 請同時檢視「待跟進清單」：列出情景 1 中仍為 RF 的 90 日零銷店（建議先轉 ND 再清貨）與 D001 無貨但有在途 PO 的 SKU
5. 「Site Code × SKU」重複列一律停止計算，請先修正來源資料
     """,
     (
         {
             "path": "assets/smart_transfer_overview.png",
             "inline": True,
             "first": True,
             "caption": "🖼️ **圖一：30 秒對號入座 — 甚麼情況，按哪個調貨情景按鈕？** — 不用背規則，直接按日常業務情景點選 5 個一鍵按鈕即可。",
         },
         {
             "path": "assets/smart_transfer_waterfill.png",
             "inline": True,
             "caption": "🖼️ **圖二：看圖秒懂範例 1 — 倉庫「有貨」vs「無貨」平均分配對比** — 左圖展示守住 Safety（計入在途）防返貨＋平分，右圖展示倉庫無貨破 Safety 留 2 件保底多釋放 4 倍貨源。",
         },
         {
             "path": "assets/smart_transfer_examples.png",
             "inline": True,
             "caption": "🖼️ **圖三：看圖秒懂範例 2 —「斷貨集中銷售」長條圖 ＋「先同 OM 再跨 OM・澳門不調往香港」流向圖**。",
         },
         {
             "path": "assets/smart_transfer_ai_decision.png",
             "inline": True,
             "caption": "🖼️ **圖四：白話看懂「選用 AI 幫手」** — 以匿名選擇題考卷示範為何公司機密（品牌／貨號／店名／金額）100% 鎖在本機不外洩，以及 AI 與本機規則的分工。",
         },
     )),
    ("🔄 Stock Checking（調貨檢查）",
     """
- 觸發條件：該 SKU 的 **Tourist 加總 TurnDay**（各 Tourist 店 Shop Stock Qty (CM) 加總 ÷ Shop Monthly Sold Qty (P90D) 加總 × 30.5，與 Summary 同一準則）< 14 日（UI 可調）**且** D001 Net Stock Qty (CM) < 100 件（UI 可調）**且** Mix / Non Tourist 至少一個 Nature 的加總 TurnDay ≥ 14 日（有貨可調）→ 標示「需要調貨」；加總 TurnDay ≥ 門檻一律無須調貨；RP Type＝ND 店舖不作調入需求方（仍可作來源；空白或其他值按可補貨處理並列警告）
- 供應門檻：SKU 級 Mix / Non Tourist 加總 TurnDay < 14 日時，該 Nature 視為無貨可調（可轉出量歸零）；兩個 Nature 皆低於門檻時整個 SKU 無須標示
- 調入需求量 = 補到 14 日周轉：ceil(P90D 日均 × 14) − 現有店舖庫存
- Mix / Non Tourist 店舖可轉出貨量 = 超過 14 日周轉的部分（「無銷售但有存貨」須符合 90 日真坐貨——三個月快照皆無銷售、LM／LLM 有貨、非 90 天內新品——才全數可釋放；RF 與 ND 店皆可作來源）
- 分配優先性：同一 SKU 的調貨需求先由 Non Tourist 店舖轉出，不足再由 Mix 店舖補足
- 可選擇 **分類維度**（七選一，預設「以 Shop Nature 分類」，選項與 Safety Stock x NetStock Review 相同）：決定 Summary 的分組欄位；**調貨觸發、分配與數量一律按 Shop Nature 準則計算，不隨維度改變**
- RAW／店舖問題 SKU 恆附 **銷量帶** 與 **銷量存貨分類** 兩個顯示欄：銷量帶＝同 SKU 內按 Sold Qty (P90D) 排名分帶（前 25%＝高銷、最低 25%＝低銷、其餘＝中銷、P90D≤0＝零銷；有銷店舖少於 4 間時不區分高低，全歸中銷）；銷量存貨分類＝高銷且店舖周轉日數低於缺貨線（預設 7 日）→「高銷缺貨」；低銷且周轉日數達積壓線（預設 30 日）且庫存達保底件數（預設 2 件）→「低銷積壓」；零銷且庫存達保底件數→「零銷積壓」；其餘→「正常」。三條門檻於參數區可調，與調貨 14 日線互相獨立；分帶按本次上傳資料計算，篩選範圍不同時結果會不同
- 存貨偏重提示：某 Nature 庫存佔比 ≥ 40% 且庫存佔比 − 銷量佔比 ≥ 20 個百分點 →「存貨偏重 {Nature}（庫存 x% / 銷量 y%）」，多個 Nature 以；分隔（差距大者在前）；偏重提示欄與偏重 Nature 的庫存佔比欄以醒目橘底加強顯示（Streamlit 與 Excel 同步）；門檻隨分類維度切換（與 Safety Stock x NetStock Review 同表）
- 新增「🏪 店舖問題 SKU」：每間店舖需行動列（需要調入／可轉出供應，缺口在同一列加註），按店舖分組、店內按嚴重度排序，逐列顯示問題說明與建議方法（數量＋行動指引；建議方法只計涉及來源店舖數量，不重複列出店號，店號請查閱「調貨來源 (Site Code)」欄）；另顯示 Supply Source 與 D001 Net Stock Qty (CM)；缺口跟進按供貨來源分支 — Warehouse＋D001 有貨由 D001 補貨、Warehouse＋D001 無貨寫 D001缺貨、Vendor 貨向供應商追貨（Vendor 由供應商直送店舖，不經 D001）
- 輸出：說明（首頁導讀：調貨邏輯＋本次執行參數＋工作表導讀；開啟 Excel 時預設顯示本頁）+ Summary（SKU 彙總：Brand / SKU / SKU Desc / Buyer / Adj. SST / Supply Source / D001、各 Nature 庫存/月銷加總（取整）、TurnDay（取整）、涉及店舖數（同 SKU 同組 Site Code 不重複計數，空白不計，置於該組 TurnDay 之後）、各 Nature 庫存/月銷佔比 (%)（0.00%）、強制調貨提示、NT/Mix 預計調出量、存貨偏重提示）+ RAW（欄位按可讀性重排——識別→品項屬性→庫存與銷售→SKU 級判定→調貨執行→其他；不顯示「Item_Shop」與所有含「Value」的金額欄；調貨計算欄位附於每一列）+ 店舖問題 SKU + 調貨分析摘要（Dashboard：8 項指標卡 + Buyer 需調貨 SKU 統計表）共 5 個工作表
     """,
     """
Tourist 缺貨、Mix/NT 調撥計算：
1. **觸發條件（SKU 級，同時符合才標示）** = 該 SKU 的「Tourist 加總 TurnDay」（各 Tourist 店 Shop Stock Qty (CM) 加總 ÷ Shop Monthly Sold Qty (P90D) 加總 × 30.5，與 Summary 同一準則）< 門檻（預設 14 日，UI 可調），且 D001 Net Stock Qty (CM) < 門檻（預設 100 件，UI 可調），且 Mix / Non Tourist 至少一個 Nature 的加總 TurnDay ≥ 門檻（有貨可調）；Tourist 加總 TurnDay ≥ 門檻一律無須調貨，Mix 與 Non Tourist 加總 TurnDay 皆低於門檻時視為無貨可調、不標示；調入需求方只排除 RP Type＝ND 店舖（ND 已停補貨，即使缺貨亦不標示需要調貨，仍可作來源；RP Type 空白或其他值按可補貨處理並列 warning 提醒核對）
2. **調入需求量** = ceil(P90D / 90 × 14) − Shop Stock Qty (CM)（P90D = Sold Qty (P90D)，90 日總量換算日均 × 14 日）；只為已標示「需要調貨」的 SKU 計算，個別 Tourist 店需求 ≤ 0 不標示
3. **可轉出貨量（Mix / Non Tourist 來源店）** = max(0, Shop Stock Qty (CM) − P90D / 90 × 14)；「無銷售但有存貨」須符合 90 日真坐貨（M-2／M-1／CM 皆無銷售、LM／LLM 有貨、非 90 天內新品）才全數可釋放，否則按 0 計；RP Type 為 RF 與 ND 的店皆可作為來源；該 Nature 的 SKU 級加總 TurnDay < 門檻時視為無貨可調（可轉出量歸零）
4. **分配優先** = 按 SKU 彙總調入需求，Non Tourist 店可轉出量優先，不足部分由 Mix 店補足；需求列按需求量大→小依序分配；來源店與需求店同為一店（Site Code 相同）時一律排除，防止自我調貨
5. **存貨偏重提示（Summary）** = 個別分組的庫存佔比 ≥ 門檻且（庫存佔比 − 銷量佔比）≥ 差距門檻 →「存貨偏重 {分組}（庫存 x% / 銷量 y%）」；全 SKU 月銷為 0 時銷量佔比以 0 計；多個分組符合時以；分隔、差距大者在前；總庫存為 0 的 SKU 不提示；偏重提示欄與偏重分組的庫存佔比欄以醒目橘底（FFC000）加粗體加強顯示（Excel 與 Streamlit 同步）；門檻按分類維度切換（nature／rp／both 為 40%／20 個百分點，om 為 25%／12 個百分點，sales 為 30%／15 個百分點，nature_om／sales_nature 為 12%／8 個百分點）
6. **店舖問題 SKU** = 每間店舖需行動列（需要調入／可轉出供應，缺口在同一列加註），按店舖分組、店內按嚴重度排序，逐列顯示問題說明與建議方法（數量＋行動指引；建議方法只計涉及來源店舖數量，不重複列出店號，店號請查閱「調貨來源 (Site Code)」欄）；表末另附「銷量帶」「銷量存貨分類」兩欄
7. **分類維度與銷量分類** = 分類維度七選一（Shop Nature／RP Type／Shop Nature＋RP Type／OM／Shop Nature＋OM／銷量／銷量＋Shop Nature），只改 Summary 分組與顯示欄，調貨觸發、分配與數量一律按 Shop Nature 準則（同第 1–4 點）；來源缺「OM」欄或全欄空白時 OM 兩個維度退回 Shop Nature。RAW／店舖問題 SKU 恆附「銷量帶」與「銷量存貨分類」：銷量帶＝同 SKU 內按 Sold Qty (P90D) 排名分帶（前 25%＝高銷、最低 25%＝低銷、其餘＝中銷、P90D≤0＝零銷；有銷店舖少於 4 間時不區分高低）；銷量存貨分類＝高銷且店舖周轉日數低於缺貨線（預設 7 日，UI 可調 1–14）→「高銷缺貨」；低銷且周轉日數達積壓線（預設 30 日，可調 15–90）且庫存達保底件數（預設 2 件，可調 1–100）→「低銷積壓」；零銷且庫存達保底件數→「零銷積壓」；其餘→「正常」（缺貨用「低於」、積壓用「不少於」）；來源缺「Sold Qty (P90D)」時兩欄不輸出並列 warning；缺「Shop Stock Qty (CM)」時只輸出銷量帶並列 warning
8. **輸出** = Summary（SKU 級彙總：Brand / SKU / SKU Desc / Buyer / Adj. SST / Supply Source / D001；各分組庫存/月銷加總（取整）、TurnDay = ROUND(加總庫存 ÷ 加總月銷 × 30.5, 0)、涉及店舖數（同 SKU 同組 Site Code 不重複計數，空白不計，置於該組 TurnDay 之後）、各分組庫存/月銷佔比 (%)（0.00%）、強制調貨提示、由各分組店舖預計調出數量（nature 維度為 NT/Mix 兩欄固定順序）、存貨偏重提示——偏重提示欄與偏重分組的庫存佔比欄以醒目橘底加強顯示）+ RAW 完整明細（欄序按可讀性重排：識別（Buyer/Brand/SKU/SKU Desc/Site Code/Shop Name/OM/Shop Nature）→品項屬性→庫存與銷售（含銷量帶／銷量存貨分類與 D001 三欄）→SKU 級判定（各 Nature 加總 TurnDay／需要調貨／調入需求量）→調貨執行（可轉出貨量 NT/Mix／實際調入量／調入缺口／轉出量／調貨來源）→其他原始欄按原序；不顯示「Item_Shop」與所有含「Value」的金額欄，RAW dataframe 仍保留原欄供稽核），RAW 新增：需要調貨 / 調入需求量 (補到14日) / 實際調入量 / 調入缺口 / 可轉出貨量 (Mix) / 可轉出貨量 (Non Tourist) / 轉出量 / 調貨來源 (Site Code) / 銷量帶 / 銷量存貨分類 + 調貨分析摘要（Dashboard：需要調貨列數 / 需調貨 SKU 數 / 調入需求量 / 實際調入量 / NT 轉出量 / Mix 轉出量 / 無法足額缺口 / 總明細行數 + Buyer 需調貨 SKU 統計表：各 Buyer 涉及需調貨的 SKU 數（已刪除重複）與佔比）
     """),

    ("🔀 Safety Stock x NetStock Review",
      """
- 以「調貨事件」為入口 Review Safety Stock 設定是否為成因（**Safety 基準周轉天數按 Shop Nature 分別設定**，預設 Tourist 10 / Mix 9 / Non Tourist 7 日，可調 7–10；與調貨段的 14 日線互相獨立）
- 調貨段沿用 Stock Checking 規則（14 日目標、NT 優先→Mix 補足、D001/TurnDay 門檻），並疊加本模式的資料品質補正（Shop Nature 正規化、月銷逐列回補至 Effective 稽核欄、D001 逐列 Net→Stock 回補），同檔與 Stock Checking 模式的結果可能有細微差異；分配跑兩遍：**不限OM** 與 **同OM**（來源店須與需求店同 OM，例 Ivy HBA6 → Ivy HB94）；不再執行 Safety Stock Review 引擎（無建議值 / Rate / MTD 參數）
- 可選擇 **分類維度**（預設「以 Shop Nature 分類」）：① 以 Shop Nature 分類——需求方＝Tourist 且 RP Type＝RF；② 以 RP Type 分類——需求方＝任何 Nature 的 RF 列（Mix／Non Tourist 缺貨亦可調入，允許同 Nature 店間再平衡）；③ 以 Shop Nature＋RP Type 分類——計算同 ①，Summary／交叉表按 6 組（如 Tourist-RF、Mix-ND）呈現；④ 以 OM 分類——計算同 ①，Summary／交叉表按來源 OM 欄的不重複值分組呈現；⑤ 以 Shop Nature＋OM 分類——計算同 ①，Summary／交叉表按 Nature×OM 組合（如 Tourist-XXX）呈現；⑥ 以銷量分類——計算同 ①，Summary／交叉表按銷量帶（高銷／中銷／低銷／零銷）分組呈現；⑦ 以銷量＋Shop Nature分類——計算同 ①，Summary／交叉表按 Nature×銷量帶 12 組（如 Tourist-高銷、Mix-低銷）呈現，銷量帶準則與 ⑥ 相同。RP Type 語意＝該店舖可否補貨（RF＝可補貨、ND＝不可補貨）；**ND 列一律不作調貨需求方（仍可作供應方）**；TurnDay 池與 Safety 基準天數恆按 Shop Nature，不隨維度改變；來源缺「OM」欄或全欄空白時，④⑤ 退回 Shop Nature 維度
- RAW／主表恆附 **銷量帶** 與 **銷量存貨分類** 兩個顯示欄（全列覆蓋，與「銷量再平衡」開關無關）：銷量帶＝同 SKU 內按 Sold Qty (P90D) 排名分帶（前 25%＝高銷、最低 25%＝低銷、其餘＝中銷、P90D≤0＝零銷；有銷店舖少於 4 間時不區分高低，全歸中銷；並列以平均排名同帶處理）；銷量存貨分類＝高銷且店舖周轉日數（Shop Stock Qty (CM) ÷ 生效月銷 × 30.5）低於缺貨線（預設 7 日）→「高銷缺貨」；低銷且周轉日數達積壓線（預設 30 日）且庫存達保底件數（預設 2 件）→「低銷積壓」；零銷且庫存達保底件數→「零銷積壓」；其餘→「正常」。三條門檻於參數區可調，與調貨 14 日線及 Safety 基準天數互相獨立；銷量帶按本次上傳資料內同 SKU 排名計算，篩選範圍不同時分帶結果會不同
- 可勾選 **「啟用銷量再平衡」**（預設關閉）：高銷缺貨的 RF 店舖列即使所屬 Nature 池不缺貨，亦可加入調貨需求方（仍須補到 14 日需求 > 0、D001 < 門檻且同 SKU 有貨可調）；積壓列（低銷／零銷積壓）經既有轉出判定提供來源（轉出量公式與池級歸零不變——需求方擴大後更多 SKU 進入調貨，健康池內積壓列自動入事件表）。跟隨單向／雙向框架：單向時銷量需求方仍限 Tourist 列、轉出池仍限 Mix／Non Tourist；雙向時兩端放寬至任何 Nature。自我調貨／同 Nature／同OM 守衛與 ND 不作需求方全部不放寬；新事件列自動流入 Safety Review、店舖問題 SKU、Buyer 統計與簡易調貨明細；未勾選時輸出欄位與數值與現行完全一致（銷量分類兩欄除外，屬新增顯示欄）；本選項只適用於本模式
- 可勾選 **「允許雙向調貨」**（預設關閉）：存貨偏重遊客區而其他區域賣得好時，任何 Nature 缺貨店舖均可調入、遊客區店舖亦可轉出（來源固定 Non Tourist → Mix → Tourist，需求 Nature 自身一律排除；「以 RP Type 分類」維度例外——允許同 Nature 互調）；本選項只適用於本模式，Stock Checking 仍為單向
- 可勾選 **「ND 優先轉出」**（預設關閉）：**同一 Shop Nature 池內**，RP Type＝ND（不可補貨）的來源店先於 RF 店轉出，池間順序仍為 Non Tourist → Mix → Tourist（雙向時才含 Tourist），展開為 Non Tourist-ND → Non Tourist-RF → Mix-ND → Mix-RF → Tourist-ND → Tourist-RF 六段，ND／RF 兩段各自維持來源檔列序；**轉出資格一律不放寬**（池級 TurnDay 門檻、14 日超額、自我調貨／同 Nature／同OM 守衛全部照舊，ND 列仍不作調貨需求方），一店×一SKU 一列的資料下各 Nature 轉出合計與調入總量不變，只改變逐列轉出量、調貨來源、事件類型與調貨後庫存／TurnDay，**不影響 Safety Review 與建議調整量**；來源檔缺「RP Type」欄時自動失效並列 warning；本模式會拒絕「Site Code × SKU」重複列，避免重複計算庫存及需求；本選項只適用於本模式
- 可勾選 **「建議退D001」**（預設關閉）：接收目標為 **D001（Warehouse，可無限接收貨量）**，故不跑分配。退貨基準為 **Safety Stock (現時)**（非調貨段的 14 日線，與池級門檻脫鉤，逐列判定）：**中銷／低銷／零銷**列退回超出 Safety 的庫存（庫存 − Safety）；**高銷**列原則上不退，僅當 Safety > 0 且**庫存 ≥ 3×Safety（高於 Safety 200%）**時退至 2×Safety（庫存 − 2×Safety）。調貨優先——建議退D001 量＝可退D001 貨量 − 轉出量（不限OM），需要調貨列一律不退；只有 **Supply Source＝Warehouse** 的列納入退倉（Vendor 直送不經 D001，空白或其他值同告排除；來源檔缺 Supply Source 欄時全部列視為 Warehouse 納入），**RP Type＝ND** 列不保留舊 Safety、庫存全數可退；本欄只作退倉建議，**不影響調貨分配、Safety Review 與建議調整量**（OM 限制與分類維度亦不影響）；開啟時 Excel 另加「退D001 建議」工作表（共 9→10 個工作表）、結果頁另設「📤 退D001 建議」tab；本選項只適用於本模式
- 另附 **「全列預防性 Safety 設定建議」**：統計範圍為全部店舖×SKU 列，不依賴調貨事件，建議一次過設定 Safety Stock，減少日後調貨次數（計算口徑與 Safety Review 段相同，含下調補底 3 件；ND 列不作轉出；Excel 另加「Safety 設定建議 (全列)」工作表）
- 需調入列：現有 Safety Stock (現時)（即來源檔案的 Adj. Safety Stock）< Safety 周轉所需量 → 「Safety 設定不足」；有貨可轉出列（實際轉出或可轉出未使用）：現有設定 > 生效基準（所需量按下調補底 3 件後的值）→ 「Safety 設定過高」，並給出建議調整值與調整量（下調建議補底 3 件——受限 SAP MOQ，Safety 1–2 件難以補貨：現有 ≥ 3 件而下調至 1–2 件者建議最低 3 件；現有本身 1–2 件不強制上調；零銷售歸零建議不受保底；上調建議照常）；OM 限制只影響調貨分配，**Safety Review 與建議調整兩變體相同**。RAW 與兩張主表另附「建議 Safety 設定值 Turnday」（建議值 ÷ (P90D 月均 ÷ 30)，月均 0 留空）；店舖問題 SKU 的建議方法顯示建議周轉日數，受下調補底影響時加註保底原因
- 新增「🏪 店舖問題 SKU」：每間店舖需行動列（只收 Safety 設定不足／過高，另加 Past 90 Days 0 Sales 轉 ND 候選——M-2／M-1／CM-MTD／P90D 皆零銷售且有庫存，距參考日期 90 天內新品、需要調貨列與 ND 列除外；設定正常列排除；調入缺口在建議方法加註，建議方法只計涉及來源店舖數量，不重複列出店號），按店舖分組、店內按嚴重度排序；建議方法以「增加／減少 X 件」標明調整方向並附建議值周轉日數，受下調補底 3 件影響時加註「為保障自動補貨，最低建議設定為 3 件（SAP MOQ：Safety 1–2 件難以補貨）」；主表以不限OM為準，另顯示 Supply Source、D001 Net Stock Qty (CM) 與三個同OM對照欄；缺口跟進按供貨來源分支 — Warehouse＋D001 有貨由 D001 補貨、Warehouse＋D001 無貨寫 D001缺貨、Vendor 貨向供應商追貨
- 參考日期：新增「📅 參考日期」輸入（預設昨日），New SKU 判定（Launch Date 起 90 天內視為新品）以此日期起計，與報表資料基準一致
- Shop Nature 固定全三種；Other/空白/大小寫差異一律正規化為 Non Tourist；RP Type 其他/空白值歸入 ND 並列 warning（來源缺「RP Type」欄時全部列按 RF 處理；rp／both 維度退回 Shop Nature，om／nature_om 維度不退回）；混合必要欄位嚴格檢核（不再要求 Sold Qty (CM - MTD)）；OM 為選填欄位（缺失時同OM＝不限OM＋warning；om／nature_om 維度另退回 Shop Nature）
- 調貨安全檢核：Site Code／SKU 不得空白；數值 SKU 不得含小數或非有限值；去除前後空格及正規化後的「Site Code × SKU」重複列會停止計算，不會自行合併庫存或需求。更改參數後，置頂與底部下載均停用，須重新執行。退D001 建議只扣除不限OM轉出量，不可直接與同OM調貨合併執行，須按同OM來源店舖逐店重新核算可退量。
- 輸出：RAW（欄位按可讀性重排——識別→品項屬性→庫存與銷售（含銷量帶／銷量存貨分類與 D001 三欄）→SKU 級判定→Review 結果→調貨 (不限OM)→調貨 (同OM)→其他；不顯示「Item_Shop」與所有含「Value」的金額欄）/ Summary（SKU 級彙總，按所選分類維度分組：nature 三組／rp 兩組 RF／ND／both 六組／om 動態 OM 名單／nature_om 三 Nature × OM／sales 四銷量帶／sales_nature 三 Nature × 四帶 12 組，各組庫存/月銷加總、TurnDay、涉及店舖數（同 SKU 同組 Site Code 不重複計數，空白不計）、佔比，含存貨偏重提示（門檻按維度切換：nature／rp／both 為庫存佔比 ≥40% 且差距 ≥20 個百分點，om 為 ≥25% 且差距 ≥12 個百分點，nature_om／sales_nature 為 ≥12% 且差距 ≥8 個百分點，sales 為 ≥30% 且差距 ≥15 個百分點）——偏重提示欄與偏重分組的庫存佔比欄以醒目橘底加強顯示；nature 雙向時另加「由Tourist 店舖預計調出數量」欄）/ 調貨 Review Safety Stock (不限OM) / 調貨 Review Safety Stock (同OM)（店舖×SKU 主表含 RP Type、建議值 Turnday 與銷量帶／銷量存貨分類欄）/ 店舖問題 SKU（每間店舖需行動列：問題＋建議方法；建議方法以「增加／減少 X 件」標明調整方向並附建議值周轉，受保底影響時加註保底原因）/ Review 摘要（指標卡 16 項（雙向或「ND 優先轉出」有實際轉出時 18–20 項；「銷量再平衡」開啟時末尾另加銷量分類概況一排 4 項；「建議退D001」開啟時再加退D001 概況一排 4 項）+ ① Review × 分類維度交叉表 + ② Safety 調整方向分類（增加／減少／不變）+ ③ Safety 調整明細（SKU 級彙總）+ ④ Buyer 統計（需調貨＋需調整 Safety 合併表）+ ⑤ 銷量 × 存貨分類交叉表（統計範圍為全部店舖×SKU 列，無調貨事件時仍輸出））/ 退D001 建議（「建議退D001」開啟時輸出：退回超出 Safety 的庫存至 D001 的店舖×SKU 清單，含可退D001 貨量／轉出量對照；空表寫「無符合資料」）/ 簡易調貨明細 (不限OM) / 簡易調貨明細 (同OM)（一列一筆來源店→接收店調貨，來源如「HB30:2; HB49:3」拆成兩行）共 9–10 個工作表（含首頁「說明」導讀；開啟「建議退D001」時 10 表）；結果頁另有「🏪 店舖問題 SKU」tab、「📤 退D001 建議」tab（開啟時）與「🧾 簡易調貨明細」tab（可切換不限OM／同OM）與「📊 Review 摘要（Safety 調整統計）」tab（①–⑤ 五張表）
      """,
      """
調貨事件 Review Safety 設定：
1. **調貨段** = 與 Stock Checking 同規則（SKU 級加總 TurnDay 門檻、D001 門檻、14 日需求/供應、NT 優先→Mix 補足、需求量大→小），並疊加本模式特有的資料品質補正：① Shop Nature 正規化（大小寫不敏感、無法辨識值歸 Non Tourist；Stock Checking 為原值精確比對）、② 月銷空白／為 0 但 P90D 有銷售時逐列以 P90D ÷ 90 × 30.5 回補（實際採用值另存「Effective Shop Monthly Sold Qty (P90D)」稽核欄，Stock Checking 以 0 計）、③ D001 逐列 Net 空白時回退 Stock 欄（Stock Checking 為整欄級 fallback）——同一份輸入在兩個模式的調貨結果可能出現細微差異，本模式的補正屬較嚴謹的正確化處理；分配跑兩遍——**不限OM**（契約欄位：實際調入量 / 調入缺口 / 轉出量 / 調貨來源 (Site Code) / 調貨後庫存 / 調貨後 TurnDay）與**同OM**（同欄位加「(同OM)」後綴；來源店 OM 與需求店 OM 相同才可轉出，公司規定某些情況只允許同 OM 店舖調貨）；來源店與需求店同為一店（Site Code 相同）時一律排除，防止自我調貨
2. **分類維度（預設 Shop Nature）** = 決定調貨需求方過濾與 Summary／交叉表分組；**TurnDay 池與 Safety 基準天數恆按 Shop Nature，不隨維度改變**。RP Type 正規化：strip＋大寫後 RF→RF、ND→ND，其他／空白→ND（保守視為不可補貨）並列 warning；**需求方一律排除 ND 列（ND 仍可作供應方）**——① nature：需求方＝Tourist 且 RF（其餘同現行規則，含池級歸零與「需求 Nature 自身除外」守衛）；② rp：需求方＝任何 Nature 且 RF（該 Nature 加總 TurnDay < 門檻），供應方維持 Mix／Non Tourist（雙向時另加 Tourist），並取消池級歸零與同 Nature 守衛（可轉出貨量按逐列 14 日超額計，允許同 Nature 店間再平衡；有貨可調＝同 SKU 任一列有超額）；③ both：計算與 ① 完全相同，Summary／交叉表按 6 組（Tourist-RF、Tourist-ND、Mix-RF、Mix-ND、Non Tourist-RF、Non Tourist-ND）分組；④ om：計算與 ① 完全相同，Summary／交叉表按來源 OM 欄的不重複值分組（去除前後空格，空白自成「空白」組，大小寫不敏感，按字串排序）；⑤ nature_om：計算與 ① 完全相同，Summary／交叉表按 Nature×OM 組合（如 Tourist-XXX）分組；⑥ sales：計算與 ① 完全相同，Summary／交叉表按銷量帶（高銷／中銷／低銷／零銷）分組（銷量帶為常開產出欄，缺欄時顯式退回 Shop Nature 鍵，正常輸入不會觸發）；⑦ sales_nature：計算與 ① 完全相同，Summary／交叉表按 Nature×銷量帶 12 組（如 Tourist-高銷、Mix-低銷）分組，銷量帶準則與 ⑥ 相同。來源缺「RP Type」欄時全部列按 RF 處理（ND 排除規則無法套用），僅 ②③ 退回 nature 維度＋warning（④⑤⑥⑦ 不退回）；來源缺「OM」欄或全欄空白時 ④⑤ 退回 nature 維度＋warning；非法維度值退回 nature 不拋錯
3. **雙向調貨（勾選後，預設不勾）** = 任何 Nature 缺貨皆可調入：該 SKU 的該 Nature 加總 TurnDay < 門檻 且 D001 < 門檻 且個別店補到 14 日需求 > 0，且**其他任一 Nature** 加總 TurnDay ≥ 門檻（有貨可調）即標示需要調貨（需求列另須 RP Type＝RF）；新增 RAW 欄「可轉出貨量 (Tourist)」，遊客區店舖亦可轉出，來源優先序固定 **Non Tourist → Mix → Tourist**，需求 Nature 自身一律排除（分配層顯式守衛＋池級歸零雙重保證：缺貨 Nature 的超額列可轉出歸零、不進入來源池，亦不作同 Nature 互調；「以 RP Type 分類」維度則取消此兩項限制，允許同 Nature 互調）；未勾選時維持單向（只向遊客區調入），輸出欄位與數值完全不變
   - **ND 優先轉出（勾選後，預設不勾）** = 只改**池內**取用順序：同一 Shop Nature 池內 RP Type＝ND 的來源列先於 RF 列，池間順序仍為 Non Tourist → Mix → Tourist（雙向時才含 Tourist），展開為 Non Tourist-ND → Non Tourist-RF → Mix-ND → Mix-RF → Tourist-ND → Tourist-RF；ND 段與 RF 段各自維持來源檔列序（不按可轉出貨量重排）。「ND」的定義＝正規化後非 RF（含無法辨識而歸入 ND 的列）；轉出資格一律不放寬（池級歸零、逐列 14 日超額、自我調貨／同 Nature／同OM 守衛照舊），ND 列仍不作需求方。因轉出列範圍與分配順序無關，本開關只改變 `轉出量`／`調貨來源`／`事件類型`／`調貨後庫存`／`調貨後 TurnDay`（含同OM變體），**Safety Review、建議 Safety 設定值與調整量、各 Nature 轉出合計與調入總量全部不變**；缺「RP Type」欄時自動失效並列 warning；未勾選時輸出與現行完全一致；第 5 排另加「ND 來源轉出量」／「ND 來源轉出量 (同OM)」兩卡（開啟且 ND 確實轉出時）
   - **銷量再平衡（勾選後，預設不勾）** = 需求方在原判定之外**增列**「高銷缺貨」列：同 SKU 內屬高銷帶且店舖周轉日數低於缺貨線的 RF 列，豁免所屬 Nature 池加總 TurnDay 門檻（本通道存在目的），但仍須補到 14 日需求 > 0、D001 < 門檻、同 SKU 有可轉出量；單向模式需求方仍限 Tourist 列、轉出池仍限 Mix／Non Tourist（跟隨方向框架；雙向／rp 維度任何 Nature）。供應方轉出量公式不變（逐列 14 日超額＋池級歸零）——需求方擴大後更多 SKU 進入調貨，健康池內積壓列經既有 donor 判定自動入事件表；自我調貨／同 Nature／同OM 守衛與 ND 不作需求方全部保留。stats 另記 `sales_need_rows`（僅由本通道新增的需求列數）；開啟時指標卡末尾另加銷量分類概況一排（高銷缺貨列數／SKU 數、積壓列數／積壓庫存件數）
   - **建議退D001（勾選後，預設不勾）** = 接收目標為 **D001（Warehouse，可無限接收貨量）**，故不跑分配：新增 RAW 欄「建議退D001 量」。退貨基準為 **Safety Stock (現時)**（非調貨段的 14 日線，與池級門檻脫鉤，逐列判定）：**中銷／低銷／零銷**列可退＝max(0, Shop Stock Qty (CM) − Adj. Safety Stock)；**高銷**列原則上不退，僅當 Safety > 0 且庫存 ≥ 3×Safety（高於 Safety 200%）時可退＝庫存 − 2×Safety。調貨優先——建議退D001 量＝可退額度 − 轉出量（不限OM 分配實績），取整、下限 0，「需要調貨」列一律不退；另存內部欄 `_hybrid_return_d001_gross`（可退額度毛額，RAW 顯示不輸出）供清單對照。只有 **Supply Source＝Warehouse** 的列納入（Vendor 直送不經 D001，空白或其他值同告排除；來源檔缺 Supply Source 欄時全部列視為 Warehouse 納入）；**RP Type＝ND** 列不保留舊 Safety（保留線 0，庫存全數可退）。缺「RP Type」欄、OM 限制與分類維度均不影響本欄；本欄只作退倉建議，**不改變調貨分配、Safety Review 與建議調整量**。stats 另記 `return_to_d001`／`return_rows`／`return_skus`／`return_units`；開啟時 RAW 含本欄、Excel 另加「退D001 建議」工作表（只列建議退D001 量 > 0 的列，含 Buyer／Brand／SKU／SKU Desc／Site Code／Shop Name／OM／Shop Nature／RP Type／Shop Stock Qty (CM)／Safety Stock (現時)（Adj. Safety Stock）／可退D001 貨量／轉出量／建議退D001 量／銷量帶／銷量存貨分類，按 Site Code / Brand / SKU 排序）、Review 摘要與結果頁指標另加退D001 概況一排（列數／SKU 數／合計件數／已轉出保留店舖件數——後者＝可退D001 貨量合計 − 建議退D001 合計，只計本身有可退額度的來源列）、結果頁另設「📤 退D001 建議」tab；未勾選時輸出欄位與數值與現行完全一致
   - **缺貨深度優先（勾選後，預設不勾）** = 同一 SKU 內需求列的分配次序由「需求量由大→小」改為「**該列周轉日數由淺至深 → 需求量由大→小 → 來源檔列序**」，周轉日數＝該列調貨前 Shop Stock Qty (CM) ÷ 生效月銷 × 30.5（與店舖周轉日數同一準則）。解決「供給不足時，0 庫存的斷貨店舖被需求量較大的快滿店舖蓋過而分文未得」的問題；同周轉日數時仍以需求量為次要鍵，故同深度行為與現行一致。**只改變分配次序**——總調入量、來源店轉出量、可轉出量、觸發判定、轉出資格與 Safety Review／建議調整量全部不變，被改變者為實際調入量／調入缺口／調貨來源／調貨後庫存與 TurnDay（及同OM 對應欄）；不限OM 與同OM 兩次分配使用同一排序鍵
   - **池健康度排除 ND 死庫存（勾選後，預設不勾）** = ND 店舖永不補貨、庫存不會再進來，計入 SKU 級加總 TurnDay 會令池看來健康而**掩蓋該池真實缺貨的 RF 店舖**（例如 Tourist-ND 店持 300 件 → Tourist 池 TurnDay 300 → 同 SKU 的 0 庫存 RF 店舖連同可用的 26 件 Non Tourist 供應完全未被觸發）。開啟後**需求側門檻**（判定該 Nature 是否缺貨：單向的 Tourist 加總 TurnDay、雙向的各 Nature、rp 維度的所屬 Nature）改以**只計 RP Type＝RF 列**的加總 TurnDay 為準，門檻所用數值另存「Tourist／Mix／Non Tourist 加總 TurnDay (RF)」三欄供稽核；**原有全列「加總 TurnDay」欄位值完全不變**（Summary 與店舖問題 SKU 亦維持全列口徑）。**供給側（可轉出池級門檻）維持計全部列（含 ND）**——ND 死庫存正是最該清走的貨，「池看來健康」在此是正確訊號；若一併排除反而會把池判為不足而鎖死，與「ND 優先轉出」用意相反。因此觸發面只會擴大不會收縮，需求與 Safety 計算邏輯一律不變；缺「RP Type」欄時自動失效並列 warning
   - **有貨可調改用實際可轉出量（勾選後，預設不勾）** = 解決「標示需要調貨但實際調入量 0、缺口＝全部需求」的假陽性事件列：現行「有貨可調」以 Nature 池加總 TurnDay 判定，但池內可能沒有任何一列有 14 日超額，且某 Nature 完全沒有列時其加總 TurnDay 為無窮大而令門檻**空過**（該欄於 RAW 顯示為空白，稽核軌跡看不出觸發原因）；兩者在下游與真正「部分補足」的需求列完全無法區分。開啟後「有貨可調」一律改以 **SKU 級實際可轉出量 > 0** 判定，與「以 RP Type 分類」維度及銷量再平衡通道同一口徑（七種維度統一）；此條件隱含池級門檻（可轉出量已按池門檻逐列歸零），故池門檻仍然生效但不再單獨作為「有貨可調」的依據。無需另行扣除需求列自身 Nature 的供給額度——需求門檻本身要求該列所屬 Nature 的池 TurnDay < 門檻（該池必被歸零、超額恆為 0），故供給額度天然只來自其他 Nature，與分配層「需求 Nature 自身除外」契約一致。**觸發面只收縮不擴大**，總調入量與需求／分配演算法不變；連帶被移除 SKU 的「可轉出未使用」來源列亦不進 Review。另新增「**調貨補足狀態**」欄（主表 29→30 欄）區分三態：已補足（缺口 0）／部分補足（0 < 實際調入量 < 需求量）／無貨可調（實際調入量 0），非需求列留空、以不限OM 實績為準；開啟後「無貨可調」只剩真實的供給競爭／守衛阻擋（同 SKU 多個需求列爭用同一批貨、自我調貨守衛，非 RP 維度另有同 Nature 守衛），「店舖問題 SKU」的缺口說明據此分流（無貨可調者改建議由 D001／供應商補貨或依建議值調整 Safety Stock），指標卡末尾加補足狀態概況一排
   - **銷量帶與銷量存貨分類（常開顯示欄）** = 「銷量帶」按同 SKU 內 Sold Qty (P90D) 的店舖**平均排名**分帶：排名超過 75%＝高銷、排名在最低 25% 內＝低銷、其餘＝中銷、P90D≤0＝零銷（有銷店舖少於 4 間時不產生高銷／低銷，全歸中銷，避免小樣本假區分；並列同值同帶）；「銷量存貨分類」以店舖周轉日數（Shop Stock Qty (CM) ÷ 生效月銷 × 30.5）與三條可調門檻判定：高銷缺貨＝高銷且周轉 < 缺貨線（預設 7 日，可調 1–14）；低銷積壓＝低銷且周轉 ≥ 積壓線（預設 30 日，可調 15–90）且庫存 ≥ 保底件數（預設 2 件，可調 1–100）；零銷積壓＝零銷且庫存 ≥ 保底件數；其餘＝正常。邊界準則：缺貨用「低於」、積壓用「不少於」。兩欄恆輸出（不受銷量再平衡開關影響），與調貨 14 日線及 Safety 基準天數互相獨立；零銷有存但未達保底件數的列歸正常，仍由「店舖問題 SKU」的 Past 90 Days 0 Sales 轉 ND 提示涵蓋
4. **Review 基準** = Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 該列 Nature 的基準天數)（無銷售列為 0——該列為轉出列時，任何大於 0 的現有設定都會判「Safety 設定過高」並建議降至 0，與調貨段 P90D 的準則一致，屬設計取捨）；基準天數按 Nature 於左側分別設定（預設 Tourist 10 / Mix 9 / Non Tourist 7，可調 7–10），與調貨觸發門檻及調貨的 14 日線完全無關 — 改變基準天數不會影響任何調貨欄位；RAW 與主表逐列顯示「Safety 基準天數」供稽核，另附「建議 Safety 設定值 Turnday」欄（= 建議值 ÷ (P90D 月均 ÷ 30)，與來源「Turnday (P90D Qty)」同一準則；月均 0 或非建議列留空）
5. **事件列與 Review** = ①「需要調入」：需要調貨=是 的列（單向只出現在 Tourist-RF；雙向任何 Nature 的 RF；rp 維度任何 Nature 的 RF）——現有 Safety Stock (現時) < 所需量 → 「Safety 設定不足」，否則「設定正常—缺貨非設定因素」；②「實際轉出」／「可轉出未使用」：已標示調貨 SKU 且有轉出量或可轉出貨量的列（單向為 Mix / Non Tourist；雙向含 Tourist；ND 列亦可為來源）——現有設定 > 生效基準（所需量按下調補底後的值，見第 6 點）→ 「Safety 設定過高」，否則「設定正常—過剩非設定因素」；等於邊界一律視為正常；未標示調貨的 SKU 不入 Review；個別店缺貨但其 Nature 加總 TurnDay ≥ 門檻時不列為需求（同 Nature 店間再平衡不在範圍內，與 Stock Checking 採用同一準則；「以 RP Type 分類」維度與「銷量再平衡」開啟時的高銷缺貨列除外）；入表列集合兩變體相同，僅事件標籤與調貨數值按變體計算
6. **建議調整（不受 OM 限制影響）** = 建議 Safety 設定值：不足列 = Safety 周轉所需量（上調屬 TurnDay 驅動，照常給足，含上調至 1–2 件）；過高列 = 生效基準（**下調補底 3 件**——受限 SAP MOQ，Safety 1–2 件難以補貨而 I14 原檔無 MOQ 欄：所需量 ≥ 1 且現有設定 ≥ 3 件時生效基準 = max(所需量, 3)，補底不高於現值，現有 3 件而所需 1–2 件者補底後相等 → 改判設定正常；現有設定本身只有 1–2 件者維持原所需量，不強制上調到 3；所需量 = 0 的歸零建議屬退場，不受保底影響）；僅「不足／過高」列給建議；Safety 建議調整量 = 建議值 − 現有設定（正=增加、負=減少；正常列留空）；「Safety 周轉所需量」欄維持原所需量供稽核，保底只體現在建議值與調整量與「建議 Safety 設定值 Turnday」欄（建議值 ÷ (P90D 月均 ÷ 30)，僅不足／過高列有值）；店舖問題 SKU 的建議方法以「增加／減少 X 件」標明調整方向並附建議周轉日數，受保底影響（建議值 3 件且未套保底前 < 3）時加註「為保障自動補貨，最低建議設定為 3 件（SAP MOQ：Safety 1–2 件難以補貨）」；Safety Stock (現時) 空白或非數值時 Review 視為 0 並列 warning
7. **上下文欄位** = 調貨後庫存 = Shop Stock Qty (CM) + 實際調入量 − 轉出量；調貨後 TurnDay = 調貨後庫存 ÷ Shop Monthly Sold Qty (P90D) × 30.5（月銷 0 留空；月銷為回補後值，實際採用值另存「Effective Shop Monthly Sold Qty (P90D)」稽核欄）；同OM變體另存「(同OM)」後綴欄
8. **OM 欄位** = 選填；缺「OM」欄時同OM調貨退化為與不限OM相同（全部店舖同一群組）並列 warning；OM 空白列自成「空白」群組（大小寫不敏感）；om／nature_om 分類維度的分組名單即此欄的不重複值（排序固定），缺欄或全欄空白時該兩維度退回 Shop Nature
9. **Shop Nature** = 固定三種；Other/空白/大小寫差異一律正規化為 Non Tourist，映射列數列 warning；不做 Nature 篩選（避免破壞調貨供需基礎）
10. **輸入檢核** = `Buyer / Brand / SKU / Shop Nature / Site Code / Shop Stock Qty (CM) / Sold Qty (P90D) / Safety Stock (現時)／Adj. Safety Stock（兩名皆接受，語意相同：Safety Stock (現時) ＝ 來源檔案的 Adj. Safety Stock） / Shop Monthly Sold Qty (P90D)` 皆為混合必要欄位，不要求未參與計算的 `Shop Stock Status`，缺任一即停止；`RP Type` 為選填欄位（缺失時 ND 排除規則無法套用；rp／both 維度退回 nature 並列 warning）；`OM` 為選填欄位（缺失或全欄空白時 om／nature_om 維度退回 nature 並列 warning）；`Shop Stock Qty (CM)` 必須為非負整數件數，小數、負數及非有限值即拒絕；店舖銷售、月銷及 Safety 設定的非有限值即拒絕，負數銷售按 0 處理並列 warning。月銷空白／非數值／負數，以及月銷為 0 但 P90D 有正數銷售時，逐列以 P90D 換算並列 warning；D001 沿用 Net→Stock→0 fallback，非有限 D001 視為空白，負 Net 值保留，Summary 顯示實際採用值；Site Code／SKU 空白、數值 SKU 小數或非有限值，以及正規化後的 `Site Code × SKU` 重複列均停止計算；同店 Shop Nature 不一致及 OM 全欄空白仍列 warning（輸入應為一店×一SKU一列）
11. **簡易調貨明細（tab 與 Excel）** = 一列一筆「來源店舖 → 接收店舖」調貨，欄位固定 Brand / SKU / SKU Desc / Supply Site Code(調貨來源) / Supply Shop Name / Supply RP Type / Supply OM / 調貨數量 / Target Site Code(接收店舖) / Target Shop Name / Target RP Type / Target OM（RP Type 緊接對應 Shop Name 之後，調貨數量放在接收 Site Code 前作 Supply／Target 分隔）；調貨來源字串（如「HB30:2; HB49:3」）按分號逐段拆行，同一接收列同一來源店重複出現時合併加總；只收錄「需要調貨=是」且實際有調入（實際調入量 > 0）的列，無貨可調的缺口列不進簡易版；來源店的 Shop Name／OM／RP Type 以 RAW 全量 Site Code 查找表補回（查不到留空）；按 Brand / SKU / 來源店 / 接收店排序；結果頁 tab 可切換不限OM／同OM，Excel 則固定輸出兩個工作表各一套
12. **輸出 9–10 工作表（「建議退D001」開啟時 10 表）** = 說明（首頁導讀：列出本次執行參數（分類維度／調貨門檻／D001 門檻／Safety 基準天數／各開關／銷量分類門檻／參考日期）＋核心邏輯（調貨段 14 日線、Review 段 Safety 基準、銷量帶與銷量存貨分類、0 Sales 轉 ND）＋工作表導讀（每頁內容與建議留意的部分）＋實用提示；開啟 Excel 時預設顯示本頁）/ RAW（欄序按可讀性重排：識別（Buyer/Brand/SKU/SKU Desc/Site Code/Shop Name/OM/Shop Nature）→品項屬性（含 RP Type）→庫存與銷售（含銷量帶／銷量存貨分類與 D001 三欄）→SKU 級判定（各 Nature 加總 TurnDay／需要調貨／調入需求量）→Review 結果（事件類型 / Safety 基準天數 / Safety 周轉所需量 / Safety Review / 建議 Safety 設定值 / 建議 Safety 設定值 Turnday / Safety 建議調整量）→調貨 (不限OM)→調貨 (同OM)→其他原始欄，非事件列 Review 欄留空；不顯示「Item_Shop」與所有含「Value」的金額欄；雙向時另含「可轉出貨量 (Tourist)」，「建議退D001」開啟時另含「建議退D001 量」（置於「轉出量」之後））/ Summary（SKU 級彙總，按所選分類維度分組：nature 三組＝與 Stock Checking 同格式同值（A–AC 契約欄序：各組加總庫存／加總月銷／TurnDay／涉及店舖數，店舖數為同 SKU 同組 Site Code 不重複計數，空白不計）、rp 兩組（RF／ND）、both 六組、om（動態 OM 名單）、nature_om（三 Nature × OM）、sales（高銷／中銷／低銷／零銷 四帶）、sales_nature（三 Nature × 四帶 12 組）；各組庫存/月銷加總、TurnDay、涉及店舖數、佔比、強制調貨提示、存貨偏重提示（門檻按維度切換：nature／rp／both 為庫存佔比 ≥40% 且差距 ≥20 個百分點，om 為 ≥25% 且差距 ≥12 個百分點，nature_om／sales_nature 為 ≥12% 且差距 ≥8 個百分點，sales 為 ≥30% 且差距 ≥15 個百分點）——偏重提示欄與偏重分組的庫存佔比欄以醒目橘底（Streamlit 與 Excel 同步）加強顯示；nature 雙向時末尾另加「由Tourist 店舖預計調出數量」欄）/ 調貨 Review Safety Stock (不限OM) / 調貨 Review Safety Stock (同OM)（店舖×SKU 主表，含 Site Code／OM／Shop Nature／RP Type 與銷量帶／銷量存貨分類，按 Brand / SKU / 事件類型 / Site Code 排序）/ 店舖問題 SKU（每間店舖需行動列：Safety 設定不足／過高＋Past 90 Days 0 Sales 轉 ND 候選（四期皆零銷售且有庫存，新品除外；重疊列保留原問題類型並加註）；按店舖分組、店內按嚴重度排序；主表以不限OM為準，另附三個同OM對照欄；建議方法附建議值周轉日數，調入缺口與受保底 3 件影響時在建議方法加註）/ 退D001 建議（「建議退D001」開啟時輸出，見第 3 點同名子項；只列建議退D001 量 > 0 的店舖×SKU 列，按 Site Code / Brand / SKU 排序；空表寫「無符合資料」）/ Review 摘要（指標卡——第 4 排為同OM調貨對照、第 5 排為轉出來源對照（雙向時含 Tourist 轉出量兩卡，「ND 優先轉出」開啟且 ND 店舖有實際轉出時另加「ND 來源轉出量」兩卡，該排 2–4 卡）、末尾為銷量分類概況一排（「銷量再平衡」開啟時：高銷缺貨列數／高銷缺貨 SKU 數／積壓列數／積壓庫存件數；無第 5 排時該排為第 5 排；「建議退D001」開啟時再加退D001 概況一排：退D001 列數／退D001 SKU 數／退D001 合計件數／已轉出保留店舖件數） + Safety Review × 分類維度交叉表（欄位按維度切換）：列數 / SKU 數 / 建議調整量合計，含總計列；其下另加「Safety 調整方向分類」（增加 / 減少 / 不變 × 列數 / SKU 數 / Safety 建議調整量合計，含總計列）與「Safety 調整明細（SKU 級彙總）」，最後為「銷量 × 存貨分類交叉表」（統計範圍為全部店舖×SKU 列：各分類 × Shop Nature 列數、總計列數／SKU 數／店舖數、庫存與 P90D 銷量合計，含總計列；無調貨事件時仍輸出））/ 簡易調貨明細 (不限OM) / 簡易調貨明細 (同OM)（見第 11 點；凍結表頭 + 自動篩選；無實際調貨時顯示「無符合資料」）
13. **Safety 調整統計（「Review 摘要」與同名 tab）** = 以有調貨事件的店舖×SKU 列為範圍（與 Safety Review × 分類維度交叉表相同），統計「調整 Safety」的影響：① **Safety 調整方向分類** — 按「Safety 建議調整量」的正負分為 增加／減少／不變，各列 列數、SKU 數、Safety 建議調整量合計，末列「總計」（SKU 數為不重複計算，同一 SKU 可跨分類；合計為淨調整量）；四捨五入後調整量為 0 的列歸「不變」。② **Safety 調整明細（SKU 級彙總）** — 每個有事件的 SKU 一列：Review 列數、需增加店舖數、需減少店舖數、設定正常店舖數（三者的店舖數按 Site Code 不重複計算）、現有 Safety 設定合計（調整列）、建議 Safety 設定合計（調整列）（兩個合計只累加「Safety 設定不足＋過高」的列）與 淨調整量（= 該 SKU 各列「Safety 建議調整量」加總），按 Brand / SKU 排序。兩個統計不受 OM 限制、「允許雙向調貨」、「ND 優先轉出」與分類維度影響（Safety 建議與調貨分配順序無關）
 14. **Buyer 統計（需調貨＋需調整 Safety 合併表）** = 與 Stock Checking 採用同一準則：同 SKU 取全表首個非空 Buyer（空白歸入「(未填 Buyer)」），已刪除重複；需調貨與需調整 Safety 按 Buyer 外連接合併為同一列（缺席以 0 補齊），按需調貨數降序、再按需調整數降序。欄位為 Buyer／需調貨 SKU 數／需調貨 SKU 佔比／調入需求量合計／需調整 Safety SKU 數／需調整 Safety SKU 佔比／Safety 建議調整量合計（需調整範圍為 Safety 設定不足＋過高；調入需求量與調整量為淨額，分別與指標卡總需求及調整合計對帳）。合併表跟隨現行分類維度與調貨結果，不受 OM 限制影響，空集合時不輸出
      """, ("assets/sales_band_guide.png",)),

    ("📅 Safety Stock 月度變化分析",
     """
- 追蹤店舖每月 Safety Stock 原始值變化對生意的影響；主鍵為 Site Code × SKU × YEAR-MONTH，相容多店舖檔案
- 此模式必須包含 MONTH 與 YEAR 欄位（位於來源檔案尾部），用以分類每個月的變化；缺少任一即停止
- 分析欄固定五項：Adj. Safety Stock（只看原始值增減）／RP Type 轉變／Sold Qty (CM - MTD)／Net Sales (CM - MTD)／Shop Stock Qty (CM)
- 相鄰月份環比；最新月份按數據截止日月化（Sold Qty 與 Net Sales 同時月化，係數＝當月總日數 ÷ 截止日日號）
- 維度：Adj. MCH1、Adj. SST、MCH1×SST、Site Code；另附 RP Type 轉變統計（逐月配對，重點為 RF→ND 與 ND→RF）＋首尾月份對比（含最早／最新月份 Sold Qty 月化、Net Sales 月化與 Safety Stock Qty 值＋變化量對比）
- 生意視角：RP轉變生意對比（按轉變群組隔離生意變化）／店舖精簡成效（驗證減少 SKU 後留存 SKU 是否承接生意）／轉變前後追蹤(T0)（以轉變本月為 T0 的去化路徑）；RF 代表執行自動補貨，ND 代表不執行自動補貨
- 輸出：說明、SKU月度變化、By Adj. MCH1、By Adj. SST、By MCH1×SST、By Shop、RP Type 變化、RP轉變生意對比、店舖精簡成效、轉變前後追蹤(T0)、月度摘要、RAW 共 12 個工作表
     """,
     """
Safety Stock 月度變化計算：
1. **YEAR-MONTH** = YEAR × 100 ＋ MONTH 排序；MONTH 須為 1–12 整數，無效列略過並列警告；至少需 2 個月份
2. **月化** = 最新月份 Sold Qty 月化＝Sold Qty (CM - MTD) × 係數、Net Sales 月化＝Net Sales (CM - MTD) × 係數；舊月份係數為 1；Shop Stock Qty 與 Adj. Safety Stock 為快照不月化
3. **Safety Stock Qty 變化量** = 本月 Adj. Safety Stock − 上月；正數為增加、負數為減少、零為不變（只看原始值，不作建議值計算）
4. **RP Type 轉變** = 上月→本月（如 RF→ND）；Sold Qty／Net Sales 變化量以月化基準計算，變化率＝變化量 ÷ 上月絕對值（上月為 0 留空）
5. **樞紐（三段式，四項指標全稱）** = Sold Qty（Sold Qty (CM - MTD) 月化合計）／Net Sales（Net Sales (CM - MTD) 月化合計）／Net Stock Qty（店舖存貨 Shop Stock Qty (CM) 合計）／Safety Stock Qty（Adj. Safety Stock 合計）；四項指標區塊左右並排（每區塊各含項目、各月與全部合計欄），每段一列一維度、總計列置段末：每月合計 → 月環比%（上月為 0 或首月留空）→ 月環比絕對值；表尾另附 RF→ND SKU數／ND→RF SKU數 分月份統計（當月發生轉變的不重複 SKU 數，按轉變的「本月」歸月；全部合計為整個期間）
6. **RP轉變生意對比** = 按 RP Type 轉變 × 本月分組加總上月與本月生意，重點比較 RF→ND 群組與 RF→RF 群組的同期變化率
7. **店舖精簡成效** = 每店每月 RF／ND／總 SKU 數、淨精簡數（RF→ND 減 ND→RF）、被精簡掉的上月生意基數與留存 RF 組對比；首月無上月可比，轉變計數恆為 0
8. **轉變前後追蹤(T0)** = 只收 RF→ND 與 ND→RF 事件，以轉變本月為 T0 列示 T-1／T0／T+1；T+1 取資料內下一個月份，缺資料者標示未有次月資料
     """),

    ("🧾 RAW 明細轉化",
     """
- 純粹把 By SKUxShop 來源檔轉化為 RAW 明細工作表，不作任何 OOS／Overstock／P90D 0 Sales 等統計或判定，亦不篩選列
- 保留來源檔案全部欄位（欄序依可讀性重排：識別→品項屬性→庫存與銷售→其他），並另加 **SKU Desc** 與 **Shop Name**（由 Item_Shop 解析；原 I14 沒有獨立的品項描述與店舖名稱欄位）
- 清理規則與其他模式一致：剔除合計列（Total／Applied filters）與 117 - Marketing 行
- 輸出：RAW（單一工作表）
     """,
     """
1. **SKU Desc／Shop Name** = 由 `Item_Shop`（格式為「品名…{Site Code}-{店名}」）以 Site Code 解析：Shop Name 取 Site Code 之後的文字；SKU Desc 取 Site Code 之前的文字（去除前導編號與括號）；Item_Shop 缺欄時兩欄留空並列 warning
2. **SKU** 統一為文字格式（數值如 1.0 轉為 1）
3. 不作 Safety、周轉、銷量帶或調貨計算；數值沿用其他模式 RAW 的寫入規則（浮點數保留至小數一位）
4. Shop Nature 篩選沿用側邊欄設定（預設全選，即不篩選）
5. 不提供「略過 RAW 明細」選項（本模式的產出即為 RAW）
     """,
     None),

    ("🧾 RAW 明細轉化 (不含 Value)",
     """
- 與「RAW 明細轉化」完全相同（不作任何統計或判定、不篩選列、保留全部欄位並另加 SKU Desc 與 Shop Name）
- 唯一差別：**刪除所有欄名含「Value」的欄位**（金額欄），輸出不含 Value 的 RAW 明細
- 輸出：RAW（單一工作表）
     """,
     """
1. Value 欄判定 = 欄名含「Value」（大小寫敏感，與其他模式 RAW 隱藏金額欄的規則一致）；「Valuation Class」不含「Value」，**不會**被刪除
2. 其餘規則（SKU Desc／Shop Name 解析、清理、SKU 文字化、Shop Nature 篩選、不提供「略過 RAW 明細」）與「RAW 明細轉化」完全相同
3. 來源檔沒有欄名含「Value」的欄位時，刪除步驟沒有實際作用並列 warning，輸出與「RAW 明細轉化」相同
     """,
     None),

]


# 3b. 模式說明圖（第 4 個元素可為路徑字串、路徑元組或圖片規格 dict；dict 支援 title／caption／first／inline）
def _sales_band_fig(path):
    return {
        "path": path,
        "title": "🖼️ 銷量帶分類說明圖（高銷／中銷／低銷／零銷）",
        "caption": "同 SKU 內按店舖 Sold Qty (P90D) 排名分帶；與輸出 Excel「說明」工作表的準則一致。",
    }


def _figures_of(extra, first=False):
    """把 MODES 第 4 個元素正規化為圖片規格清單，並按插入位置（公式前／後）篩選。"""
    if not extra or not extra[0]:
        return []
    spec = extra[0]
    if isinstance(spec, str):
        specs = [_sales_band_fig(spec)]
    elif isinstance(spec, dict):
        specs = [spec]
    elif isinstance(spec, (list, tuple)):
        specs = [_sales_band_fig(s) if isinstance(s, str) else s for s in spec
                 if isinstance(s, (str, dict))]
    else:
        specs = []
    return [s for s in specs if bool(s.get("first")) == first]


def _render_figures(specs):
    for _fig in specs:
        if _fig.get("inline"):
            st.image(_fig["path"], width="stretch")
            if _fig.get("caption"):
                st.caption(_fig["caption"])
        else:
            with st.expander(_fig.get("title", "🖼️ 說明圖"), expanded=False):
                st.image(_fig["path"], width="stretch")
                if _fig.get("caption"):
                    st.caption(_fig["caption"])


st.markdown("### 📚 各模式詳細說明與計算規則")
st.caption("按分類或關鍵字快速篩選；點開任一模式，預設先看「📌 30 秒速覽」，需要核對公式或欄位時再切換分頁。")

_fcol1, _fcol2 = st.columns([1.2, 2])
with _fcol1:
    _selected_cat = st.selectbox(
        "按分類篩選",
        CATEGORY_OPTIONS,
        index=0,
        key="usage_mode_cat_filter",
    )
with _fcol2:
    _search_kw = st.text_input(
        "🔎 搜尋模式名稱、用途或關鍵字",
        placeholder="例如：ND、Safety、OM、Top 80%、Must Carry、RAW...",
        key="usage_mode_search",
    ).strip().lower()

_filtered_modes = []
for _item in MODES:
    _label, _desc, _rules, *_extra = _item
    _info = MODE_QUICK_INFO.get(_label, {})
    if _selected_cat != CATEGORY_OPTIONS[0] and _info.get("category") != _selected_cat:
        continue
    if _search_kw:
        _haystack = " ".join([
            _label,
            _info.get("mode_name", ""),
            _info.get("tag", ""),
            _info.get("when", ""),
            _info.get("diff", ""),
            _info.get("first_sheet", ""),
            _info.get("required_cols", ""),
            _desc or "",
            _rules or "",
        ]).lower()
        if _search_kw not in _haystack:
            continue
    _filtered_modes.append(_item)

st.caption(f"目前顯示 **{len(_filtered_modes)} / {len(MODES)}** 個模式。")

if not _filtered_modes:
    st.info("找不到符合條件的模式，請清除關鍵字或改選「全部模式（23）」。")
else:
    for _label, _desc, _rules, *_extra in _filtered_modes:
        _info = MODE_QUICK_INFO.get(_label, {})
        _tag = _info.get("tag", "")
        _exp_title = f"{_label}　·　{_tag}" if _tag else _label
        with st.expander(_exp_title, expanded=False):
            _t_quick, _t_detail, _t_cols = st.tabs([
                "📌 30 秒速覽",
                "⚙️ 詳細說明與計算規則（稽核參考）",
                "📋 必要欄位",
            ])
            with _t_quick:
                if _info:
                    st.markdown(
                        f'<div class="guide-quick-box">'
                        f'<div class="guide-quick-row"><b>適合情境：</b>{html.escape(_info["when"])}</div>'
                        f'<div class="guide-quick-row warn"><b>不要選錯：</b>{html.escape(_info["diff"])}</div>'
                        f'<div class="guide-quick-row"><b>關鍵前提：</b>{html.escape(_info["input_tip"])}</div>'
                        f'<div class="guide-quick-row"><b>匯出後先看：</b>{html.escape(_info["first_sheet"])}</div>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                _render_figures(_figures_of(_extra, first=True))
            with _t_detail:
                st.markdown("#### 🎯 詳細功能說明")
                st.markdown(_desc)
                if _rules:
                    st.markdown("#### ⚙️ 核心計算規則")
                    st.markdown(_rules)
                _render_figures(_figures_of(_extra, first=False))
                if _label == "✨ 智能情景調撥 (轉貨模式)":
                    st.markdown("#### 📐 核心公式速查表")
                    st.dataframe(get_smart_formula_df(), width="stretch", hide_index=True)
                    st.markdown("#### 💡 五大實戰虛擬範例對照表（100% 虛擬示範數據）")
                    st.dataframe(get_smart_examples_df(), width="stretch", hide_index=True)
                    st.markdown("#### 🎚️ 常用參數調校影響對照")
                    st.dataframe(get_smart_params_guide_df(), width="stretch", hide_index=True)
            with _t_cols:
                if _info.get("required_cols"):
                    st.markdown(_info["required_cols"])
                st.caption("註：所有模式均自動先從 `Shop Stock Qty (CM)` 扣減 `Shop Blocked Qty (CM)`（如有該欄）。")

# 4. 操作流程、畫面擷圖與共用資料規則（收合於底部，保持首屏清爽）
st.markdown("### 🛠️ 新手操作指引與共用資料規則")

with st.expander("📋 第一次使用？5 步操作流程與實際畫面擷圖", expanded=False):
    st.markdown("""
    <div class="usage-steps-grid" style="margin-top: 0.25rem; margin-bottom: 1rem;">
        <div class="usage-step-card"><b>1. 🎯 選擇模式</b>於「分析工具」頁主頁面頂端選擇要執行的分析模式。</div>
        <div class="usage-step-card"><b>2. 📂 上傳檔案</b>將 Excel 拖曳至主頁面的上傳區域（上限 300MB）。</div>
        <div class="usage-step-card"><b>3. 🔧 設定參數</b>根據模式需要，調整 MTD 日期、周轉天數等選項。</div>
        <div class="usage-step-card"><b>4. ⚙️ 執行轉換</b>點擊「執行報表轉換與分析」，系統自動過濾、計算並產生彙總表。</div>
        <div class="usage-step-card"><b>5. 💾 下載成果</b>於儀表板即時查閱統計資料，並一鍵匯出美化後的 Excel 報表。</div>
    </div>
    """, unsafe_allow_html=True)
    st.caption("以下為實際操作畫面：先選模式，再上傳檔案。")
    st.image("assets/guide/01_mode_select_annotated.png", caption="步驟 1：於主頁面頂端選擇分析模式", width="stretch")
    st.image("assets/guide/02_upload_annotated.png", caption="步驟 2：將 By SKUxShop Excel 拖曳至上傳區域", width="stretch")

with st.expander("ℹ️ 共用資料處理規則（Shop Blocked Qty 扣減、LLM 欄位、全模式必要欄位總表）", expanded=False):
    st.info(
        "ℹ️ 2026-11-24 起來源檔新增 `Shop Blocked Qty (CM)`（店舖已安排退貨）：所有模式計算 "
        "`Shop Stock Qty (CM)` 時會先自動扣減此欄，`Shop Stock Value (CM)` 亦按同一比例調低；"
        "扣減後為 0 的列不會再被當作有貨。原欄位會保留在 RAW／Export 供對帳，"
        "上載後主頁面會顯示扣減列數、件數與金額。"
    )
    st.markdown("""
<div class="custom-card">
    <h3 style="margin-top: 0;">🔍 必要欄位檢核標準</h3>
    <p style="font-weight: 600; color: #1e293b; margin-bottom: 0.4rem;">共用必要欄位（依模式檢核，混合模式不要求未參與計算的 Shop Stock Status）：</p>
    <ul style="line-height: 1.8;">
        <li>✅ <span class="col-badge">Buyer</span> <span style="color:#0369a1;font-size:0.84em">(採購人員，全部模式)</span></li>
        <li>✅ <span class="col-badge">Brand</span> <span style="color:#0369a1;font-size:0.84em">(品牌名稱，全部模式)</span></li>
        <li>✅ <span class="col-badge">SKU</span> <span style="color:#0369a1;font-size:0.84em">(品號編碼，全部模式)</span></li>
        <li>✅ <span class="col-badge">Shop Stock Status</span> <span style="color:#0369a1;font-size:0.84em">(庫存狀態明細；除 Safety Stock x NetStock Review 外全部模式)</span></li>
    </ul>
    <p style="font-weight: 600; color: #1e293b; margin-top: 1rem; margin-bottom: 0.4rem;">各模式額外必要欄位（缺少時停止並提示）：</p>
    <ul style="line-height: 1.8;">
        <li>✅ <b>Stock Checking</b> <span style="color:#0369a1;font-size:0.84em">(Shop Nature／Sold Qty (P90D)／Shop Stock Qty (CM)／Site Code)</span></li>
        <li>✅ <b>Safety Stock x NetStock Review</b> <span style="color:#0369a1;font-size:0.84em">(Shop Nature／Site Code／Shop Stock Qty (CM)／Sold Qty (P90D)／Safety Stock (現時) 或 Adj. Safety Stock／Shop Monthly Sold Qty (P90D))</span></li>
        <li>✅ <b>NDRF 月份對比</b> <span style="color:#0369a1;font-size:0.84em">(Month／RP Type／Shop Stock Qty (CM)／Adj. SST／Site Code)</span></li>
        <li>✅ <b>Past 90 Days 0 Sales</b> <span style="color:#0369a1;font-size:0.84em">(Sold Qty (M-2)／Sold Qty (M-1)／Sold Qty (CM - MTD)／Shop Stock Qty (LM)／Shop Stock Qty (CM)／Site Code)</span></li>
        <li>✅ <b>P90D 0 Sales Review(轉貨模式)</b> <span style="color:#0369a1;font-size:0.84em">(Site Code／SKU／Sold Qty (P90D)／Shop Stock Qty (CM)；Item_Shop 缺欄時 Shop Name 留空並列 warning)</span></li>
        <li>✅ <b>ND SKU with Stock Review(轉貨模式)</b> <span style="color:#0369a1;font-size:0.84em">(Site Code／SKU／RP Type／Sold Qty (P90D)／Shop Stock Qty (CM)；RP Type 缺失即停止；Item_Shop 缺欄時 Shop Name 留空並列 warning)</span></li>
        <li>✅ <b>強制清貨（全 SKU） (轉貨模式)</b> <span style="color:#0369a1;font-size:0.84em">(Site Code／SKU／Sold Qty (P90D)／Shop Stock Qty (CM)／RP Type／Adj. Safety Stock；OM 選填)</span></li>
        <li>✅ <b>智能情景調撥 (轉貨模式)</b> <span style="color:#0369a1;font-size:0.84em">(Site Code／SKU／Sold Qty (P90D)／Shop Stock Qty (CM)／RP Type／Adj. Safety Stock；建議含 D001 Net Stock Qty (CM)／OM／在途 PO 及 Pending)</span></li>
        <li>✅ <b>ND 清貨轉貨(同 OM) (轉貨模式)</b> <span style="color:#0369a1;font-size:0.84em">(Site Code／SKU／RP Type／Sold Qty (P90D)／Shop Stock Qty (CM)／Adj. Safety Stock 或 Safety Stock (現時)；RP Type 或 Safety 缺失即停止；OM 為選填，缺欄時全部店舖視為同一組並列 warning)</span></li>
        <li>✅ <b>Safety Stock 月度變化分析</b> <span style="color:#0369a1;font-size:0.84em">(MONTH／YEAR（尾部欄位，恆為必要）／Site Code／Adj. Safety Stock／RP Type／Sold Qty (CM - MTD)／Net Sales (CM - MTD)／Shop Stock Qty (CM))</span></li>
        <li>✅ <b>店舖精簡SKU模式</b> <span style="color:#0369a1;font-size:0.84em">(Sold Qty (P90D)／Shop Stock Qty (LLM)、(LM) 或 (CM) 至少一個；三者同時缺失才停止；金額口徑須 Net Sales (M-2)／(M-1)／(CM - MTD)，缺欄時只出件數判定並列 warning；Top 比例可選 70%／80%)</span></li>
        <li>✅ <b>店舖精簡SKU模式(指定店舖)</b> <span style="color:#0369a1;font-size:0.84em">(同上＋Site Code；Top 比例可選 70%／80%；金額口徑須 Net Sales (M-2)／(M-1)／(CM - MTD)，缺欄時只出件數兩欄並列 warning；Shop Nature 缺失時 Nature 判定欄留空，不停止；Top N% 分組可選 MCH2（預設）／MC／Adj. SST，所選欄缺失時按 MCH2 → MC → Adj. SST 退回（再缺則單一分組）並列 warning)</span></li>
        <li>✅ <b>Shop Nature SKU結構分析</b> <span style="color:#0369a1;font-size:0.84em">(建議按 Cate／MCH 上傳含 Value 欄位之全線約 90 間店舖明細（約 10 萬行），或一次上傳全線 80 萬行：`Shop Nature`、`Shop Stock Value (CM)/(LM)/(LLM)`、`D001 Stock Qty`、`Net Sales (M-2)/(M-1)/(CM - MTD)`、`Adj. SST`、`Adj. MCH1`、`MCH2`、`Launch Date`)</span></li>
        <li>✅ <b>GMROI Safety Review</b> <span style="color:#0369a1;font-size:0.84em">(支援按 Buyer／Brand／MCH2 分批上傳約 500 隻 SKU × 95 間店舖，每批須帶齊全線店舖；建議含 `Shop Stock Value (CM)/(LM)/(LLM)`、`D001 Stock Qty`、三個月 `Net Sales`、`Adj. Safety Stock`、`RP Type`、`Shop Nature`、`Launch Date`)</span></li>
        <li>✅ <b>RAW 明細轉化</b>／<b>RAW 明細轉化 (不含 Value)</b> <span style="color:#0369a1;font-size:0.84em">(無額外必要欄位，沿用共用必要欄位；Item_Shop 缺欄時 SKU Desc／Shop Name 留空並列 warning；兩變體只差在是否刪除欄名含「Value」的欄位)</span></li>
    </ul>
    <p style="font-weight: 600; color: #1e293b; margin-top: 1rem; margin-bottom: 0.4rem;">OOS Review 額外建議欄位（非必要，缺少時將顯示提示）：</p>
    <ul style="line-height: 1.8;">
        <li>📌 <span class="col-badge">Sold Qty (CM - MTD)</span> <span style="color:#d97706;font-size:0.84em">(月度銷售)</span></li>
        <li>📌 <span class="col-badge">Adj. Safety Stock</span> <span style="color:#d97706;font-size:0.84em">(現有安全庫存；報表內顯示為 Safety Stock (現時)，並非系統建議值——系統建議值另見「建議 Safety 設定值」欄)</span></li>
        <li>📌 <span class="col-badge">Shop Nature</span> <span style="color:#d97706;font-size:0.84em">(店舖性質)</span></li>
    </ul>
    <p style="color: #475569; font-size: 0.88rem; margin-top: 0.8rem; margin-bottom: 0;">Safety Stock x NetStock Review 另建議包含 <span class="col-badge">RP Type</span>（RF＝可補貨／ND＝不可補貨）——ND 列不作調貨需求方；缺失時全部列按 RF 處理並退回 Shop Nature 維度（列 warning，不停止）。</p>
    <p style="color: #475569; font-size: 0.88rem; margin-top: 0.8rem; margin-bottom: 0;">📌 選用欄位（<b>2026-10-26</b> 起來源報表新增，舊月份檔案沒有）：<span class="col-badge">D001 Stock Qty (LLM)</span>／<span class="col-badge">Shop Stock Qty (LLM)</span>／<span class="col-badge">Shop Stock Value (LLM)</span>——M-2（上上月）庫存，語意對照 LLM＝上上月、LM＝上月、CM＝當月。全部模式皆不檢核、不要求：存在時完整保留於 RAW 明細，缺失時行為不變（沿用 LM／CM 準則）。P90D 0 Sales 相關模式已將 LLM 納入 90 日有貨準則（欄存在時須大於 0，M-2 無貨者排除）；店舖精簡SKU模式的存貨判定擴為 LLM／LM／CM 任一大於 0。</p>
</div>
""", unsafe_allow_html=True)

# 5. 頁尾
st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
st.caption(f"💡 所有模式均自動生成採購與品牌的交叉匯總樞紐分析表。｜I14 報表計算工具 v{__version__}")
