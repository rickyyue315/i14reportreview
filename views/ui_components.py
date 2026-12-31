# -*- coding: utf-8 -*-
"""I14 報表系統共用介面元件與模式目錄。

純介面呈現與導覽輔助模組，不涉及任何資料計算邏輯或 Excel 輸出契約。
"""
from __future__ import annotations

import html
from datetime import datetime
from zoneinfo import ZoneInfo

import streamlit as st

_HKT = ZoneInfo("Asia/Hong_Kong")

# 5 大任務分類（與「使用說明」頁齊一，外加「全部模式」）
CAT_ALL = "ALL"
CAT_TRANSFER = "TRANSFER"
CAT_SAFETY = "SAFETY"
CAT_SIMPLIFY = "SIMPLIFY"
CAT_HEALTH = "HEALTH"
CAT_TOOLS = "TOOLS"

MODE_CATEGORIES: list[dict[str, str]] = [
    {"id": CAT_ALL, "label": "⭐ 全部模式"},
    {"id": CAT_TRANSFER, "label": "🚚 調貨與轉貨"},
    {"id": CAT_SAFETY, "label": "🔒 安全庫存"},
    {"id": CAT_SIMPLIFY, "label": "✂️ 商品精簡與結構"},
    {"id": CAT_HEALTH, "label": "📦 庫存健康與零銷售"},
    {"id": CAT_TOOLS, "label": "📊 月份對比與 RAW 工具"},
]

# 25 個模式的分類、標語、差異提醒、先看工作表、必要欄位與搜尋關鍵字
MODE_CATALOG: dict[str, dict[str, str]] = {
    "Overstock Review": {
        "category": CAT_HEALTH,
        "tag": "查過剩庫存",
        "desc": "篩選過剩庫存品項（90 日零銷售或超月均兩倍），估算可轉出貨量。",
        "diff": "只看過剩品項；若要全面同時調整高／低 Safety Stock，請改用「Safety Stock Review」。",
        "first_sheet": "異常庫存數據分析摘要 → By Shop",
        "req_cols": "共用必要欄位：Buyer、Brand、SKU、Shop Stock Status。",
        "keywords": "overstock 過剩 積壓 異常 轉出",
        "accent": "#0284c7",
    },
    "OOS Review": {
        "category": CAT_HEALTH,
        "tag": "查缺貨與潛在缺貨",
        "desc": "篩選 0 庫存、周轉不足 7 天及 Safety 不足的缺貨品項，支援 MTD 月度預估。",
        "diff": "著重列出缺貨清單；若要追查缺貨銷售損失與倉庫斷貨原因，請改用「Stock Impact Analysis」。",
        "first_sheet": "OOS庫存數據分析摘要 → By Shop",
        "req_cols": "共用必要欄位（Buyer、Brand、SKU、Shop Stock Status）；建議含 Sold Qty (CM - MTD)、Adj. Safety Stock、Shop Nature。",
        "keywords": "oos 缺貨 0庫存 mtd 潛在缺貨",
        "accent": "#dc2626",
    },
    "Carry SKU Review": {
        "category": CAT_HEALTH,
        "tag": "單月經營 SKU 結構",
        "desc": "統計單一月份各店舖實際 Carry SKU 數（排除 ND 且 0 庫存誤差列）及 RF／ND 結構。",
        "diff": "只看單一月份；若要比較兩個月份的增減，請用「NDRF 月份對比」。",
        "first_sheet": "Carry SKU 分析摘要 → Summary",
        "req_cols": "共用必要欄位（Buyer、Brand、SKU、Shop Stock Status）及 RP Type、Shop Stock Qty (CM)。",
        "keywords": "carry sku rf nd 單月 結構",
        "accent": "#475569",
    },
    "SKU 精簡 Review": {
        "category": CAT_SIMPLIFY,
        "tag": "ND 貨品退倉清單",
        "desc": "針對 RP Type＝ND 的品項評估退倉（Warehouse 建議退倉、Vendor 標記另有安排）。",
        "diff": "只做退倉判斷、不出調貨單；若要把 ND 貨轉去其他 RF 店舖，請改用 ND 轉貨模式。",
        "first_sheet": "ND SKU數據分析摘要 → By Shop",
        "req_cols": "共用必要欄位 ＋ RP Type、Supply Source。",
        "keywords": "sku 精簡 nd 退倉 warehouse vendor",
        "accent": "#7c3aed",
    },
    "店舖精簡SKU模式": {
        "category": CAT_SIMPLIFY,
        "tag": "全店精簡回覆表",
        "desc": "為全線店舖匯出精簡回覆表，按每間店自身的件數與金額 Top 80%／70% 給出 SCT 參考建議。",
        "diff": "不含同 Shop Nature 對比；若只想針對單店或指定多店群組並對比同 Nature，請用「店舖精簡SKU模式(指定店舖)」。",
        "first_sheet": "說明 → Summary → Export",
        "req_cols": "共用必要欄位 ＋ Sold Qty (P90D) ＋ Shop Stock Qty (LLM)/(LM)/(CM) 至少一欄；金額口徑需三個月 Net Sales。",
        "keywords": "店舖 精簡 sku top 80 70 sct 回覆",
        "accent": "#7c3aed",
    },
    "店舖精簡SKU模式(指定店舖)": {
        "category": CAT_SIMPLIFY,
        "tag": "單店／群組＋同 Nature 對比",
        "desc": "只輸出指定單店（或合併多店群組）的精簡回覆表，同時比對「本店 Top N%」與「同 Shop Nature Top N%」，支援 16 情況表及 Must Carry 清單。",
        "diff": "專為單店或同區多店群組評估；全線一次出表請用「店舖精簡SKU模式」。",
        "first_sheet": "說明 → Summary → Export（預設顯示回覆所需 30 欄）",
        "req_cols": "同「店舖精簡SKU模式」＋ Site Code（Shop Nature 選填；可另上載 Must Carry 清單 .xlsx）。",
        "keywords": "店舖 精簡 指定 群組 nature must carry 16",
        "accent": "#7c3aed",
    },
    "Shop Nature SKU結構分析": {
        "category": CAT_SIMPLIFY,
        "tag": "管理層專用 · 寬度與估算 GMROI",
        "desc": "內部管理層專用：拆解 Tourist／Mix／Non Tourist 三類店舖理想 SKU 寬度、找出區域限定 SKU 與錯配庫存，並附三期估算 GMROI。",
        "diff": "含反推成本與估算毛利，切勿轉發店舖；推薦按 Cate／MCH 分批上傳全線約 10 萬行分析。",
        "first_sheet": "說明 → Shop Nature 總覽 → 區域／Nature限定 SKU",
        "req_cols": "共用必要欄位 ＋ 建議含 Shop Nature、Shop Stock Value (CM/LM/LLM)、D001 Stock Qty、三個月 Net Sales、Adj. SST、MCH2、Launch Date。",
        "keywords": "gmroi nature 結構 寬度 區域限定 private label 管理層 assortment",
        "accent": "#6d28d9",
    },
    "NDRF 月份對比": {
        "category": CAT_TOOLS,
        "tag": "兩月份 RF／ND 變化",
        "desc": "對比兩個月份各店舖的 Carry、RF 與 ND With Stock SKU 數量變化，附 Adj. SST 及 MCH1 交叉對比。",
        "diff": "只看 SKU 數增減；若要追蹤多月 Safety 與生意影響，請用「Safety Stock 月度變化分析」。",
        "first_sheet": "月份對比 (By Shop) → Adj. SST 樞紐對比",
        "req_cols": "共用必要欄位 ＋ Month（須含兩個月份）、RP Type、Shop Stock Qty (CM)、Adj. SST、Site Code。",
        "keywords": "ndrf 月份 對比 兩月 carry rf nd",
        "accent": "#475569",
    },
    "Safety Stock Review": {
        "category": CAT_SAFETY,
        "tag": "全面調整 Safety 首選",
        "desc": "全面檢視各店舖安全庫存是否過高或不足，支援五種營運情景預設與指定全線總量分配（日常調 Safety 首選）。",
        "diff": "若想由調貨事件切入同時追查 Safety 並對比同 OM／不限 OM，請改用「Safety Stock x NetStock Review」。",
        "first_sheet": "店務先看「店舖問題 SKU」；管理層／採購先看「SUMMARY」",
        "req_cols": "共用必要欄位（Buyer、Brand、SKU、Shop Stock Status）；建議含 Adj. Safety Stock、Shop Nature、Launch Date。",
        "keywords": "safety stock 安全庫存 情景 推廣 旺季 調整 target",
        "accent": "#059669",
    },
    "GMROI Safety Review": {
        "category": CAT_SAFETY,
        "tag": "GMROI 監察 · 分批 Safety 檢討",
        "desc": "支援按 500 隻 SKU × 95 店分批檢視：沿用 Safety Stock 引擎並疊加 GMROI DOS 上限封頂與 4 大風險警示（1A/1B/2/3/4），輸出 7 張工作表。",
        "diff": "與「Safety Stock Review」相比，額外反推估算 GP%、計算全線 GMROI、對超過目標 DOS 上限的店舖 Safety 封頂，並分出 RP／Buyer／店舖行動清單；店舖行動清單已自動隱藏成本。",
        "first_sheet": "說明與工作表指引 → 紅燈異常總覽 Top 30 → SKU級 GMROI與D001摘要",
        "req_cols": "共用必要欄位（Buyer、Brand、SKU）＋ 建議含 Shop Stock Value (CM/LM/LLM)、D001 Stock Qty、三個月 Net Sales、Adj. Safety Stock、RP Type、Shop Nature。",
        "keywords": "gmroi safety 安全庫存 dos 封頂 紅燈 警示 d001 監察 分批",
        "accent": "#0f766e",
    },
    "Stock Impact Analysis": {
        "category": CAT_HEALTH,
        "tag": "完整缺貨損失與配置診斷",
        "desc": "深入分析三期缺貨對銷售造成的損失、區分倉庫斷貨與補貨問題，並找出低存貨與跨 Nature 失衡 SKU。",
        "diff": "分析維度最齊全但報表較大；只需快速看三期存貨與銷售趨勢可用「Stock Impact Analysis (簡化)」。",
        "first_sheet": "Dashboard → SKU 月銷量和存量分析 → by-SKU 缺貨 Review",
        "req_cols": "共用必要欄位 ＋ 三期庫存／銷量（M-2／M-1／CM）與 D001 欄位。",
        "keywords": "stock impact 缺貨 損失 斷貨 失衡 低存貨",
        "accent": "#0284c7",
    },
    "Stock Impact Analysis (簡化)": {
        "category": CAT_HEALTH,
        "tag": "快速看三期存貨與銷售",
        "desc": "輕量版缺貨影響分析，快速檢視各 SKU 三期 D001 存貨、店舖總存貨與銷售趨勢（共 4 張工作表）。",
        "diff": "運算較快、工作表精簡；需要完整跨 Nature 調貨與低存貨分配決策時請用完整版。",
        "first_sheet": "Stock Impact Dashboard → SKU Monthly Sales&Store",
        "req_cols": "共用必要欄位（Buyer、Brand、SKU、Shop Stock Status）。",
        "keywords": "stock impact 簡化 三期 趨勢 soh",
        "accent": "#0284c7",
    },
    "Past 90 Days 0 Sales": {
        "category": CAT_HEALTH,
        "tag": "嚴格四期零銷售清單",
        "desc": "匯出精簡 23 欄明細，嚴格篩選過去四期零銷售且 LM／CM 皆有貨的記錄。",
        "diff": "純粹列出明細；若要給店舖填寫 Top 10 回覆表與看 Block 數統計，請用「P90D 0 Sales Review(Shop回覆)」。",
        "first_sheet": "Summary by Shop → RAW",
        "req_cols": "共用必要欄位 ＋ Sold Qty (M-2/M-1/CM-MTD) ＋ Shop Stock Qty (LM/CM) ＋ Site Code。",
        "keywords": "past 90 零銷售 零銷 23欄",
        "accent": "#0284c7",
    },
    "P90D 0 Sales Review(Shop回覆)": {
        "category": CAT_HEALTH,
        "tag": "店舖 Top 10 回覆表＋Block 統計",
        "desc": "統計 90 日真坐貨零銷售，自動抽出每店最高庫存 Top 10（附空白回覆欄）、Top 20 積壓 SKU 與 Block 數統計。",
        "diff": "只抽每店 Top 10 給店舖回覆；查單店全部零銷售明細請用「P90D 0 Sales Review(個別店舖)」。",
        "first_sheet": "By Shop → 店舖90日零銷售Top 10 SKU回覆 → Block 數統計",
        "req_cols": "共用必要欄位 ＋ Shop Stock Qty (LM)/(CM)（來源有 LLM 欄時一併納入 90 日真坐貨準則）。",
        "keywords": "p90d 90 零銷 shop 回覆 top 10 block",
        "accent": "#0284c7",
    },
    "P90D 0 Sales Review(個別店舖)": {
        "category": CAT_HEALTH,
        "tag": "單店全部零銷售明細",
        "desc": "供個別店舖查閱自身全部 90 日真坐貨零銷售 SKU（含 MAKE UP 與 Non-MAKE UP，不設 Top 10 上限與回覆欄）。",
        "diff": "無回覆欄與 Top 10 限制；要收店舖 Top 10 回覆表或 Block 數統計請用「(Shop回覆)」版。",
        "first_sheet": "By Shop → 店舖90日零銷售ALL SKU",
        "req_cols": "共用必要欄位 ＋ Shop Stock Qty (LM)/(CM)（來源有 LLM 欄時一併檢核）。",
        "keywords": "p90d 90 零銷 個別店舖 all",
        "accent": "#0284c7",
    },
    "P90D 0 Sales Review(轉貨模式)": {
        "category": CAT_TRANSFER,
        "tag": "🟠 派貨型 · 清 90 日零銷死貨",
        "desc": "派貨型轉貨：選出轉出店舖後，把 90 日零銷積壓貨品（非新上架）集中派給全線銷量最高且有正常補貨的店舖（不限 OM）。",
        "diff": "只轉零銷售舊品；若要清走已停補 (ND) 貨品（即使有少量銷售），請用 ND 轉貨模式。",
        "first_sheet": "說明 → 轉貨單 → SKU 轉貨彙總",
        "req_cols": "共用必要欄位 ＋ Site Code、Sold Qty (P90D)、Shop Stock Qty (CM)（Site Code × SKU 不可重複）。",
        "keywords": "p90d 90 零銷 轉貨 派貨 死貨 滯銷",
        "accent": "#ea580c",
    },
    "ND SKU with Stock Review(轉貨模式)": {
        "category": CAT_TRANSFER,
        "tag": "🟢 派貨型 · 清 ND（不分 OM）",
        "desc": "派貨型轉貨：選出轉出店舖後，把已停補 (ND) 但仍有庫存的貨品集中派給全線有銷量的 RF 店舖（不限 OM）；可選填目標轉走件數，只轉走部分庫存。",
        "diff": "不分 OM；若只想補同一個 OM 內真正有缺口的 RF 店舖，請改用「ND 清貨轉貨(同 OM)」。",
        "first_sheet": "說明 → 轉貨單 → SKU 轉貨彙總",
        "req_cols": "共用必要欄位 ＋ Site Code、RP Type（必要）、Sold Qty (P90D)、Shop Stock Qty (CM)。",
        "keywords": "nd 停補 轉貨 派貨",
        "accent": "#059669",
    },
    "ND 清貨轉貨(同 OM) (轉貨模式)": {
        "category": CAT_TRANSFER,
        "tag": "🟣 需求型 · 同 OM 清 ND 補缺",
        "desc": "補缺型轉貨：清走指定店舖的已停補 (ND) 庫存，只補「同一個 OM」內有安全庫存缺口的常規店舖，避免跨 OM 調貨。",
        "diff": "接收店必須有缺口；若是退倉／換季必須強制清空全店 SKU，請改用「強制清貨（全 SKU）」。",
        "first_sheet": "說明 → 轉貨單（或合併轉貨單）→ 接收店舖彙總",
        "req_cols": "共用必要欄位 ＋ Site Code、RP Type、Sold Qty (P90D)、Shop Stock Qty (CM)、Adj. Safety Stock（OM 選填）。",
        "keywords": "nd 清貨 同om 補缺 缺口 轉貨",
        "accent": "#7c3aed",
    },
    "強制清貨（全 SKU） (轉貨模式)": {
        "category": CAT_TRANSFER,
        "tag": "🔴 退倉／換季強制清空",
        "desc": "退倉／換季強制清空：停補貨品 (ND) 全清、常規貨品 (RF) 只留安全庫存，接收店不必有缺口（預設同 OM，可改跨 OM）。",
        "diff": "接收店可能收到高於 Safety 的貨量；日常只補缺口請用「ND 清貨轉貨(同 OM)」。",
        "first_sheet": "說明 → 轉貨單 → 轉出店舖彙總",
        "req_cols": "共用必要欄位 ＋ Site Code、RP Type、Sold Qty (P90D)、Shop Stock Qty (CM)、Adj. Safety Stock。",
        "keywords": "強制 清貨 退倉 換季 轉貨 全sku",
        "accent": "#e11d48",
    },
    "智能情景調撥 (轉貨模式)": {
        "category": CAT_TRANSFER,
        "tag": "✨ 智能分流 · 已引入 AI 協助",
        "desc": "無須手動挑轉出店，按 D001 有貨／無貨自動分流三大情景（守 Safety 均衡、破 Safety 均衡、集中銷售），已引入 AI 協助情景判斷（選用，全脫敏），同步輸出「純同 OM」與「跨 OM（同 OM 優先）」對比。",
        "diff": "預設限制澳門 HD／Windy 不跨往香港（可選開啟「允許澳門調貨至香港」並以 SKU 名單指定放行）；情景 1 嚴守調後（淨＋在途）≥ Safety 防返貨；步驟三 B 可開啟 AI 協助判斷 D001 無貨情景。",
        "first_sheet": "方案對比摘要 → SKU 情景與對比總表 → 轉貨單",
        "req_cols": "共用必要欄位 ＋ Site Code、Sold Qty (P90D)、Shop Stock Qty (CM)、RP Type、Adj. Safety Stock（建議含 D001 Net Stock、OM、在途欄）。",
        "keywords": "智能 情景 調撥 轉貨 d001 om 澳門 ai 預設",
        "accent": "#9333ea",
    },
    "Stock Checking": {
        "category": CAT_TRANSFER,
        "tag": "遊客區缺貨自動調撥",
        "desc": "自動偵測遊客區（Tourist）缺貨且 D001 偏低的 SKU，由 Non Tourist → Mix 單向調撥補足。",
        "diff": "只做單向調貨、不審查 Safety；若要同時審查 Safety 或對比同 OM／不限 OM，請用「Safety Stock x NetStock Review」。",
        "first_sheet": "說明 → 店舖問題 SKU → Summary",
        "req_cols": "共用必要欄位 ＋ Shop Nature、Sold Qty (P90D)、Shop Stock Qty (CM)、Site Code。",
        "keywords": "stock checking 調貨 遊客 tourist",
        "accent": "#0284c7",
    },
    "Safety Stock x NetStock Review": {
        "category": CAT_TRANSFER,
        "tag": "調貨＋Safety 雙重審查",
        "desc": "以調貨事件同時審查 Safety Stock 設定，並列「不限 OM」與「同 OM」兩套調貨明細（支援雙向調貨、ND 優先、銷量再平衡與退 D001）。",
        "diff": "不要求 Shop Stock Status；只需純調 Safety 請用「Safety Stock Review」，純單向調貨請用「Stock Checking」。",
        "first_sheet": "說明 → 店舖問題 SKU → 簡易調貨明細（不限OM／同OM）",
        "req_cols": "Buyer、Brand、SKU、Shop Nature、Site Code、Shop Stock Qty (CM)、Sold Qty (P90D)、Adj. Safety Stock、Shop Monthly Sold Qty (P90D)（不要求 Shop Stock Status；RP Type／OM 選填）。",
        "keywords": "hybrid netstock safety 調貨 雙向 退d001 om",
        "accent": "#059669",
    },
    "Safety Stock 月度變化分析": {
        "category": CAT_SAFETY,
        "tag": "跨月追蹤 Safety 與生意",
        "desc": "追蹤多個月 Safety Stock 原始值與 RF↔ND 轉變對月化生意的影響（須含 MONTH／YEAR 欄，不計算新建議值）。",
        "diff": "只做歷史變化回顧；若要計算最新建議安全庫存，請用「Safety Stock Review」。",
        "first_sheet": "說明 → 月度摘要 → RP轉變生意對比 → 店舖精簡成效",
        "req_cols": "共用必要欄位 ＋ MONTH、YEAR（必要，至少 2 個月）、Site Code、Adj. Safety Stock、RP Type、Sold Qty (CM - MTD)、Net Sales (CM - MTD)、Shop Stock Qty (CM)。",
        "keywords": "月度 變化 safety 歷史 month year rf nd",
        "accent": "#059669",
    },
    "RAW 明細轉化": {
        "category": CAT_TOOLS,
        "tag": "純清理＋拆出 SKU Desc／Shop Name",
        "desc": "純清理來源檔（剔除合計與 Marketing）並由 Item_Shop 解析出 SKU Desc 與 Shop Name，保留全部欄位（含 Value 金額欄）。",
        "diff": "會保留 Value 金額欄；若要發給前線店舖，請改用「RAW 明細轉化 (不含 Value)」。",
        "first_sheet": "RAW（單一工作表）",
        "req_cols": "共用必要欄位（Item_Shop 存在時自動解析 SKU Desc 與 Shop Name）。",
        "keywords": "raw 明細 轉化 清理 value",
        "accent": "#475569",
    },
    "RAW 明細轉化 (不含 Value)": {
        "category": CAT_TOOLS,
        "tag": "純清理（移除金額欄，適合發前線）",
        "desc": "與「RAW 明細轉化」相同，但自動刪除所有欄名含 Value 的金額欄（Valuation Class 保留），方便轉發前線。",
        "diff": "不含金額欄，適合轉發店舖或前線同事。",
        "first_sheet": "RAW（單一工作表）",
        "req_cols": "共用必要欄位（不含 Value 金額輸出）。",
        "keywords": "raw 明細 轉化 不含 value 前線 店舖",
        "accent": "#475569",
    },
}


def get_mode_meta(mode_name: str) -> dict[str, str]:
    """回傳指定模式的 UI 描述資料（找不到時回傳安全預設值）。"""
    return MODE_CATALOG.get(
        mode_name,
        {
            "category": CAT_HEALTH,
            "tag": "分析模式",
            "desc": "",
            "diff": "",
            "first_sheet": "請參閱匯出 Excel 工作表",
            "req_cols": "共用必要欄位：Buyer、Brand、SKU、Shop Stock Status。",
            "keywords": "",
            "accent": "#0284c7",
        },
    )


def get_category_for_mode(mode_name: str) -> str:
    """回傳模式所屬分類 ID。"""
    return get_mode_meta(mode_name)["category"]


def count_modes_by_category(mode_options: list[str]) -> dict[str, int]:
    """統計各任務分類下的模式數量。"""
    counts: dict[str, int] = {c["id"]: 0 for c in MODE_CATEGORIES}
    counts[CAT_ALL] = len(mode_options)
    for m in mode_options:
        cid = get_category_for_mode(m)
        if cid in counts:
            counts[cid] += 1
    return counts


def filter_modes(mode_options: list[str], category_id: str, query: str = "") -> list[str]:
    """依分類 ID 或搜尋關鍵字過濾模式清單（有輸入關鍵字時跨全部分類搜尋）。"""
    q = (query or "").strip().lower()
    if q:
        matched = []
        for m in mode_options:
            meta = get_mode_meta(m)
            hay = " ".join([m, meta["tag"], meta["desc"], meta["keywords"]]).lower()
            if q in hay:
                matched.append(m)
        return matched
    if category_id == CAT_ALL:
        return list(mode_options)
    return [m for m in mode_options if get_category_for_mode(m) == category_id]


def is_mode_processed(mode_name: str, session_state, mode_keys: dict) -> bool:
    """判斷目前選擇的模式是否已有已產出的分析結果。"""
    cfg = mode_keys.get(mode_name)
    if not cfg:
        return False
    prefix = cfg.get("prefix", "")
    if not bool(session_state.get(f"{prefix}processed", False)):
        return False
    # RAW 明細轉化兩個子模式共用 prefix="rawc_"，須額外比對 output_mode
    if prefix == "rawc_":
        return session_state.get("rawc_output_mode") == mode_name
    return True


def current_workflow_stage(has_file: bool, is_processed: bool) -> int:
    """回傳目前工作流程階段：1=選模式、2=已上傳待設定/執行、3=已出結果。"""
    if is_processed:
        return 3
    if has_file:
        return 2
    return 1


def now_hkt_time_str() -> str:
    """回傳目前香港時間 HH:MM（供結果狀態列顯示）。"""
    try:
        return datetime.now(_HKT).strftime("%H:%M")
    except Exception:
        return datetime.now().strftime("%H:%M")


def params_snapshot_is_stale(applied: dict | None, current: dict | None) -> bool:
    """比對最後一次執行快照與目前 UI 參數是否不同（純值比較）。"""
    if applied is None or current is None:
        return False
    return applied != current


def harmonize_metric_color(color: str) -> str:
    """將網頁指標卡色碼統一映射至高對比、柔和專業色階（只影響網頁顯示，不影響 Excel）。"""
    c = (color or "#0284c7").strip()
    if not c.startswith("#"):
        c = f"#{c}"
    mapping = {
        "#ef4444": "#dc2626",
        "#f59e0b": "#d97706",
        "#10b981": "#059669",
        "#3b82f6": "#0284c7",
        "#0ea5e9": "#0284c7",
        "#8b5cf6": "#7c3aed",
        "#06b6d4": "#0891b2",
        "#14b8a6": "#0d9488",
        "#f97316": "#ea580c",
        "#db2777": "#be185d",
        "#c026d3": "#9333ea",
        "#6b7280": "#475569",
    }
    return mapping.get(c.lower(), c)


# ---------------------------------------------------------------------------
# UI 渲染元件
# ---------------------------------------------------------------------------

def render_sidebar_workspace_card(
    current_mode: str,
    file_name: str | None,
    valid_rows: int | None,
    is_processed: bool,
    rss_mb: float | None,
    low_memory: bool = False,
) -> None:
    """側邊欄頂端：即時工作狀態卡（模式、檔案、行數、階段與記憶體用量）。"""
    if is_processed:
        badge_cls = "ws-badge-done"
        badge_txt = "✅ 已完成"
    elif file_name:
        badge_cls = "ws-badge-ready"
        badge_txt = "⚙️ 待執行"
    else:
        badge_cls = "ws-badge-idle"
        badge_txt = "🎯 選模式中"

    file_disp = html.escape(file_name) if file_name else "尚未上傳"
    rows_disp = f"{int(valid_rows):,} 行" if valid_rows is not None else "—"
    mem_disp = f"{rss_mb:.0f} MB" if rss_mb is not None else "不支援"
    mode_disp = html.escape(current_mode)
    low_mem_badge = (
        ' · <span style="color:#0284c7;font-weight:600;">⚡ 低記憶體模式</span>'
        if low_memory
        else ""
    )

    st.markdown(
        f'<div class="sidebar-ws-card">'
        f'<div class="sidebar-ws-head">'
        f'<span class="sidebar-ws-title">📍 目前工作狀態</span>'
        f'<span class="sidebar-ws-badge {badge_cls}">{badge_txt}</span>'
        f'</div>'
        f'<div class="sidebar-ws-row"><span>分析模式</span><b title="{mode_disp}">{mode_disp}</b></div>'
        f'<div class="sidebar-ws-row"><span>來源檔案</span><b class="mono" title="{file_disp}">{file_disp}</b></div>'
        f'<div class="sidebar-ws-row"><span>有效行數</span><b class="mono">{rows_disp}</b></div>'
        f'<div class="sidebar-ws-mem">記憶體用量 · <b style="color:#0369a1;">{mem_disp}</b>{low_mem_badge}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def render_sidebar_required_cols(current_mode: str, m2_cols_note: str) -> None:
    """側邊欄：按目前模式動態顯示必要欄位（取代 24 模式混寫的靜態文字）。"""
    meta = get_mode_meta(current_mode)
    with st.expander("🔍 本模式必要欄位", expanded=False):
        st.markdown(
            f"**目前模式**：{current_mode}\n\n"
            f"{meta['req_cols']}\n\n"
            f"---\n"
            f"<span style='font-size:0.78rem;color:#64748b;'>{m2_cols_note}</span>",
            unsafe_allow_html=True,
        )


def render_dynamic_stepper(
    current_mode: str,
    *,
    has_file: bool,
    file_name: str | None = None,
    valid_rows: int | None = None,
    is_processed: bool = False,
) -> None:
    """動態 4 步驟進度條：即時呈現已完成（綠勾）、進行中（藍框）與待進行（灰）。"""
    stage = current_workflow_stage(has_file, is_processed)
    file_desc = (
        f"已載入 {int(valid_rows):,} 行"
        if (has_file and valid_rows is not None)
        else (f"已載入 {file_name}" if has_file and file_name else ".xlsx，上限 300MB")
    )
    steps = [
        (1, "選擇模式", current_mode, "done" if stage >= 2 else "active"),
        (2, "上傳檔案", file_desc, "done" if stage >= 2 else "pending"),
        (3, "設定參數", "已套用並可隨時修改" if stage == 3 else "只顯示與模式相關選項", "done" if stage == 3 else ("active" if stage == 2 else "pending")),
        (4, "檢視與匯出", "結果已就緒，可下載" if stage == 3 else "儀表板預覽＋一鍵匯出", "active" if stage == 3 else "pending"),
    ]
    cards = []
    for num, title, desc, status in steps:
        icon = "✓" if status == "done" else str(num)
        cards.append(
            f'<div class="step step-{status}">'
            f'<span class="n n-{status}">{icon}</span>'
            f'<b>{html.escape(title)}</b>'
            f'<small title="{html.escape(desc)}">{html.escape(desc)}</small>'
            f'</div>'
        )
    st.markdown(f'<div class="steps-bar">{"".join(cards)}</div>', unsafe_allow_html=True)


def render_mode_picker(
    mode_options: list[str],
    transfer_theme: dict[str, dict],
    default_mode: str | None = None,
) -> str:
    """兩段式模式選擇器：5 大任務分類＋關鍵字快搜＋單一聚焦摘要卡。

    回傳目前選定的模式名稱，與原有 `current_mode` 介面完全相容。
    """
    counts = count_modes_by_category(mode_options)

    # 確保 active_mode 有效（未設定時優先套用 default_mode）
    fallback_mode = default_mode if default_mode in mode_options else mode_options[0]
    cur_saved = st.session_state.get("ui_active_mode")
    if cur_saved not in mode_options:
        cur_saved = st.session_state.get("mode") if st.session_state.get("mode") in mode_options else fallback_mode
        st.session_state["ui_active_mode"] = cur_saved

    # 初始化分類選擇（預設為當前模式所屬分類，讓畫面一開始只看 2–8 個模式）
    if "ui_mode_category" not in st.session_state:
        st.session_state["ui_mode_category"] = get_category_for_mode(cur_saved)

    cat_id_to_label = {c["id"]: f"{c['label']} ({counts[c['id']]})" for c in MODE_CATEGORIES}
    cat_label_to_id = {v: k for k, v in cat_id_to_label.items()}
    cat_labels = [cat_id_to_label[c["id"]] for c in MODE_CATEGORIES]

    # 頂部橫列：分類膠囊 + 關鍵字搜尋框（頂端對齊，分類換行時搜尋框不上下跳動）
    c_left, c_right = st.columns([3.2, 1.3], vertical_alignment="top")
    with c_left:
        saved_cat_id = st.session_state.get("ui_mode_category", get_category_for_mode(fallback_mode))
        default_cat_idx = next(
            (i for i, c in enumerate(MODE_CATEGORIES) if c["id"] == saved_cat_id),
            0,
        )
        picked_cat_label = st.radio(
            "🎯 步驟 1：按工作目標選擇分類（或右側輸入關鍵字快搜）",
            options=cat_labels,
            index=default_cat_idx,
            horizontal=True,
            key="ui_mode_cat_radio",
        )
        selected_cat_id = cat_label_to_id[picked_cat_label]
        st.session_state["ui_mode_category"] = selected_cat_id
    with c_right:
        search_q = st.text_input(
            "🔍 關鍵字快搜模式",
            value="",
            placeholder="輸入：缺貨、ND、OM、GMROI、90...",
            key="ui_mode_search",
        )

    filtered = filter_modes(mode_options, selected_cat_id, search_q)
    if not filtered:
        st.info(f"找不到符合「{search_q}」的模式，以下顯示全部分類供挑選。")
        filtered = list(mode_options)

    # 若目前模式在過濾清單中，保留選取；否則切換至清單首項
    if cur_saved in filtered:
        mode_idx = filtered.index(cur_saved)
    else:
        mode_idx = 0

    def _format_mode_label(m: str) -> str:
        tm = transfer_theme.get(m)
        if tm:
            return f"{tm['short']}｜{m}"
        meta = get_mode_meta(m)
        return f"{m} · {meta['tag']}"

    # 讓無線電按鈕只顯示已篩選後的 2–8 個模式，徹底消除 24 顆擠壓感
    # 使用固定 key 並預先同步有效值，避免切換分類時 Streamlit 報不在 options 內
    if st.session_state.get("mode_selector") not in filtered:
        st.session_state["mode_selector"] = filtered[mode_idx]

    caption_hint = (
        f"🔍 搜尋「{search_q.strip()}」找到 {len(filtered)} 個模式："
        if search_q.strip()
        else f"📂 {cat_id_to_label[selected_cat_id]} — 點選下方模式："
    )
    current_mode = st.radio(
        caption_hint,
        options=filtered,
        index=filtered.index(st.session_state["mode_selector"]),
        format_func=_format_mode_label,
        horizontal=True,
        key="mode_selector",
    )
    st.session_state["ui_active_mode"] = current_mode

    # 單一聚焦的「已選模式摘要卡」
    meta = get_mode_meta(current_mode)
    tm = transfer_theme.get(current_mode)
    accent = tm["accent"] if tm else meta["accent"]
    bg_style = tm["bg_light"] if tm else "linear-gradient(90deg, #f0f9ff 0%, #ffffff 100%)"
    border_col = tm["border"] if tm else "#bae6fd"
    tag_text = tm["short"] if tm else meta["tag"]

    diff_html = (
        f'<div class="mode-summary-diff"><b>💡 留意區別：</b>{html.escape(meta["diff"])}</div>'
        if meta.get("diff")
        else ""
    )
    st.markdown(
        f'<div class="mode-summary-card" style="background:{bg_style};border-color:{border_col};border-left-color:{accent};">'
        f'<div class="mode-summary-top">'
        f'<div><span class="mode-tag" style="background:{accent};">{html.escape(tag_text)}</span>'
        f'<b class="mode-summary-name">{html.escape(current_mode)}</b></div>'
        f'<span class="mode-summary-sheet">📄 匯出後先看：<b>{html.escape(meta["first_sheet"])}</b></span>'
        f'</div>'
        f'<div class="mode-summary-desc"><b>用途：</b>{html.escape(meta["desc"])}</div>'
        f'{diff_html}'
        f'</div>',
        unsafe_allow_html=True,
    )

    return current_mode


def render_upload_summary_bar(
    *,
    file_name: str,
    raw_rows: int,
    valid_rows: int,
    excluded_rows: int,
    col_count: int,
    read_seconds: float | None,
    m2_cols: list[str],
    m2_effective_date: str,
    blocked_info: dict,
    blocked_col_name: str,
    df_preview,
) -> None:
    """精簡版「來源檔案載入摘要列」：以徽章取代 3 張卡片＋3 個大型藍色方塊，詳情收於單一摺疊區。"""
    row_note = (
        f"已自動剔除 {excluded_rows:,} 行合計／註腳"
        if excluded_rows
        else "全部為有效明細列"
    )
    time_note = f" · 讀取 {read_seconds:.1f}s" if read_seconds is not None else ""

    badges = ['<span class="up-badge up-badge-ok">✅ 必要欄位檢核通過</span>']
    if raw_rows >= 300_000:
        badges.append(f'<span class="up-badge up-badge-warn">📦 大檔（{raw_rows:,} 行）</span>')
    if m2_cols:
        badges.append(f'<span class="up-badge up-badge-info">✓ 已偵測 M-2（LLM）庫存欄</span>')
    if blocked_info.get("available"):
        if blocked_info.get("rows"):
            badges.append(
                f'<span class="up-badge up-badge-warn">'
                f'✓ 已扣減 Blocked Qty（{blocked_info["rows"]:,} 列 · {blocked_info["blocked_qty"]:,.0f} 件）'
                f'</span>'
            )
        else:
            badges.append('<span class="up-badge up-badge-neutral">✓ Blocked Qty 全部為 0</span>')

    st.markdown(
        f'<div class="upload-summary-bar">'
        f'<div class="upload-summary-main">'
        f'<div class="upload-summary-title">📂 {html.escape(file_name)}</div>'
        f'<div class="upload-summary-meta">有效明細 <b>{valid_rows:,}</b> 行（{html.escape(row_note)}）· {col_count} 欄{html.escape(time_note)}</div>'
        f'</div>'
        f'<div class="upload-summary-badges">{"".join(badges)}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # 真正資料異常（Blocked Qty > 現有庫存）仍即時醒目警告，不隱藏
    if blocked_info.get("available") and blocked_info.get("over_rows"):
        st.warning(
            f"⚠️ 有 {blocked_info['over_rows']:,} 列的「{blocked_col_name}」大於「Shop Stock Qty (CM)」，"
            "計算時已按 0 件處理（不會出現負數）；Shop Stock Value (CM) 按可扣減比例調減，請向 PowerBI 核對來源數據。"
        )

    with st.expander("🔍 展開資料偵測詳情與預覽前 20 筆原始資料", expanded=False):
        notes = []
        if raw_rows >= 300_000:
            est_steady = raw_rows * 1.9e-6
            est_peak = raw_rows * 2.9e-6
            notes.append(
                f"📦 **大檔記憶體提示**：此檔 {raw_rows:,} 行，實測約需 **{est_steady:.1f} GB 常駐、{est_peak:.1f} GB 峰值**記憶體。"
                "建議下載後按側欄「🧹 釋放記憶體」，同一時間 1–2 人執行。"
            )
        if m2_cols:
            notes.append(
                f"📅 **M-2（上上月）庫存欄**（{m2_effective_date} 起新增）：已偵測 {', '.join(f'`{c}`' for c in m2_cols)}，"
                "RAW 明細完整保留；P90D 零銷與店舖精簡模式已自動納入 90 日有貨準則。"
            )
        if blocked_info.get("available") and blocked_info.get("rows"):
            val_txt = (
                f"「Shop Stock Value (CM)」已按同比例調減 **${blocked_info['value_deduction']:,.2f}**。"
                if blocked_info.get("value_available")
                else ""
            )
            notes.append(
                f"🚫 **自動扣減 `{blocked_col_name}`**：共 **{blocked_info['rows']:,} 列、{blocked_info['blocked_qty']:,.0f} 件**。"
                f"所有模式的「Shop Stock Qty (CM)」計算前已先扣減；{val_txt}原欄保留於 RAW／Export 供核對。"
            )
        for n in notes:
            st.markdown(n)
        st.dataframe(df_preview, width="stretch")
        st.caption(
            f"目前顯示第 1 至第 {len(df_preview)} 筆原始資料（共 {raw_rows:,} 行；"
            + (f"已剔除 {excluded_rows:,} 行合計與註腳；" if excluded_rows else "")
            + ("預覽顯示原始未扣減值，計算時已扣減 Blocked Qty）。" if blocked_info.get("rows") else "全部為有效明細）。")
        )


def render_result_context_bar(
    *,
    mode_name: str,
    file_name: str | None = None,
    valid_rows: int | None = None,
    param_chips: list[str] | None = None,
    run_time_hkt: str | None = None,
    blocked_qty: float = 0,
    is_stale: bool = False,
    stale_msg: str | None = None,
) -> None:
    """結果頁頂部「📍 目前檢視狀態列（Context Bar）」：一眼掌握模式、檔案、參數與是否過期。"""
    meta = get_mode_meta(mode_name)
    accent = "#d97706" if is_stale else meta["accent"]
    border_cls = "ctx-bar-stale" if is_stale else "ctx-bar-fresh"

    chips_html = []
    if file_name:
        r_txt = f"（{int(valid_rows):,} 行）" if valid_rows is not None else ""
        chips_html.append(f'<span class="ctx-chip ctx-chip-file">📂 {html.escape(file_name)}{html.escape(r_txt)}</span>')
    for chip in (param_chips or []):
        if chip:
            chips_html.append(f'<span class="ctx-chip">{html.escape(str(chip))}</span>')
    if blocked_qty and blocked_qty > 0:
        chips_html.append(f'<span class="ctx-chip ctx-chip-warn">已扣 Blocked {blocked_qty:,.0f} 件</span>')

    stale_pill = (
        '<span class="ctx-stale-pill">⚠️ 參數已變更（結果尚未更新）</span>'
        if is_stale
        else ""
    )
    time_html = (
        f'<span class="ctx-time">執行時間：{html.escape(run_time_hkt)} HKT</span>'
        if run_time_hkt
        else ""
    )
    stale_note_html = ""
    if is_stale:
        msg = stale_msg or "目前參數設定已與最後一次執行結果不同，下方仍顯示舊結果；請展開上方設定重新執行後再下載。"
        stale_note_html = f'<div class="ctx-stale-note">⚠️ {html.escape(msg)}</div>'

    st.markdown(
        f'<div class="ctx-bar {border_cls}" style="border-left-color:{accent};">'
        f'<div class="ctx-bar-head">'
        f'<div class="ctx-bar-left">'
        f'<span class="ctx-mode-pill" style="background:{accent};">👁️ 目前檢視：{html.escape(mode_name)}</span>'
        f'{stale_pill}'
        f'</div>'
        f'{time_html}'
        f'</div>'
        f'<div class="ctx-chips">{"".join(chips_html)}</div>'
        f'{stale_note_html}'
        f'</div>',
        unsafe_allow_html=True,
    )


def render_secondary_stats_strip(items: list[tuple[str, str]]) -> None:
    """緊湊單列輔助統計條（避免次要指標與核心決策卡平權搶焦點）。"""
    if not items:
        return
    parts = [
        f'<span class="sec-stat-item"><span>{html.escape(label)}</span><b>{html.escape(str(val))}</b></span>'
        for label, val in items
    ]
    st.markdown(
        f'<div class="sec-stats-strip"><span class="sec-stat-lead">影響範圍：</span>{"".join(parts)}</div>',
        unsafe_allow_html=True,
    )


def render_table_guide_card(
    title: str,
    *,
    sheet_name: str,
    granularity: str,
    audience: str,
    scope_text: str | None = None,
    note: str | None = None,
) -> None:
    """每個結果分頁頂部的「👁️ 你正在看什麼」表格導讀卡。"""
    scope_val = scope_text or "本次分析全部符合條件之資料"
    note_html = (
        f'<div class="tguide-note">{html.escape(note)}</div>'
        if note
        else ""
    )
    st.markdown(
        f'<div class="table-guide-card">'
        f'<div class="tguide-head">'
        f'<span class="tguide-title">👁️ 你正在看：{html.escape(title)}</span>'
        f'<span class="tguide-sheet">📑 對應 Excel 工作表：「{html.escape(sheet_name)}」</span>'
        f'</div>'
        f'<div class="tguide-meta">'
        f'<div><span>每行粒度：</span><b>{html.escape(granularity)}</b></div>'
        f'<div><span>適合讀者：</span><b>{html.escape(audience)}</b></div>'
        f'<div><span>目前範圍：</span><b class="tguide-scope">{html.escape(scope_val)}</b></div>'
        f'</div>'
        f'{note_html}'
        f'</div>',
        unsafe_allow_html=True,
    )
