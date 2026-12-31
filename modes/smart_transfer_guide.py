# -*- coding: utf-8 -*-
"""智能情景調撥模式（Smart Reallocation）圖文教學與虛擬範例模組。

供「分析主頁（參數教學摺疊區與儀表板教學分頁）」、「使用說明頁」及「Excel 說明工作表」共用。
所有範例均為 100% 虛擬示範數據，全部文字採香港書面語繁體中文。
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

__all__ = [
    "SMART_GUIDE_IMG_OVERVIEW",
    "SMART_GUIDE_IMG_WATERFILL",
    "SMART_GUIDE_IMG_EXAMPLES",
    "SMART_GUIDE_IMG_AI",
    "get_smart_formula_df",
    "get_smart_examples_df",
    "get_smart_params_guide_df",
    "render_smart_transfer_guide_streamlit",
]

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
_ASSETS_DIR = _PROJECT_ROOT / "assets"

SMART_GUIDE_IMG_OVERVIEW = _ASSETS_DIR / "smart_transfer_overview.png"
SMART_GUIDE_IMG_WATERFILL = _ASSETS_DIR / "smart_transfer_waterfill.png"
SMART_GUIDE_IMG_EXAMPLES = _ASSETS_DIR / "smart_transfer_examples.png"
SMART_GUIDE_IMG_AI = _ASSETS_DIR / "smart_transfer_ai_decision.png"


def get_smart_formula_df() -> pd.DataFrame:
    """回傳共用基礎量與三大情景核心公式對照表。"""
    return pd.DataFrame([
        {
            "環節": "共用基礎量",
            "項目": "可用淨庫存 N",
            "計算公式": "max(0, Shop Stock Qty (CM) − Shop Blocked Qty (CM))",
            "業務意義": "先扣走已安排退貨的鎖定件數，避免誤調退倉貨",
        },
        {
            "環節": "共用基礎量",
            "項目": "在途庫存 P",
            "計算公式": "Shop On Order PO Qty (CM) + Shop Pending Receive (±7 days)",
            "業務意義": "計入在途補貨量，防止對補貨中店舖重複調入，並作為情景 1 底線依據",
        },
        {
            "環節": "共用基礎量",
            "項目": "總可用庫存 A",
            "計算公式": "A = N + P",
            "業務意義": "店舖實質可用水位（淨庫存加在途）",
        },
        {
            "環節": "共用基礎量",
            "項目": "日均銷量 r 與周轉天數 T",
            "計算公式": "r = Sold Qty (P90D) ÷ 90（或近月口徑）；T = A ÷ r",
            "業務意義": "量度每間店現時庫存可支撐日數（r = 0 且 A > 0 視為 ∞）",
        },
        {
            "環節": "情景 1（D001 有貨）",
            "項目": "均衡水位 Deq 與來源底線",
            "計算公式": "Deq = min(Dtarget, ΣA ÷ Σr)；RF 保留底線 = max(Safety, ceil(r × Deq))；Qout = max(0, min(A − 保留底線, N))",
            "業務意義": "在途計入底線，確保調後 (N + P − 轉出) ≥ Safety，杜絕調出後觸發自動返貨",
        },
        {
            "環節": "情景 1（D001 有貨）",
            "項目": "接收需求與分配",
            "計算公式": "Target = max(Safety, ceil(r × Deq))；Qneed = max(0, Target − A)；緊急 0 貨 → 周轉最短 → 水位拉平",
            "業務意義": "讓存貨最緊張的店舖優先且均衡地補齊水位",
        },
        {
            "環節": "情景 2（D001 無貨）",
            "項目": "池內均衡水位與破 Safety 底線",
            "計算公式": "Deq = min(Dcap, ΣA ÷ Σr)；低銷 RF（T > Deq × 1.2）保留 = max(2 件保底, ceil(r × Deq))；Qout = max(0, min(A − 保留, N))",
            "業務意義": "倉庫無貨不會返貨，解除 Safety 鎖釋放貨源，預設保留 2 件陳列保底",
        },
        {
            "環節": "情景 2（D001 無貨）",
            "項目": "接收需求與分配",
            "計算公式": "Target = ceil(r × Deq)（0 貨有銷店至少補至 2 件）；Qneed = max(0, Target − A)；水位拉平分配",
            "業務意義": "按銷量拉平各店可售天數，並於 D001 有在途 PO 時自動提示風險",
        },
        {
            "環節": "情景 3（D001 無貨）",
            "項目": "集中轉出（預設：標準集中）",
            "計算公式": "ND 全出；0 銷 RF 全出；極低銷 (≤2 件) 全出；一般低銷保留 min(floor(Safety×50%), ceil(7r))",
            "業務意義": "放棄長尾零散陳列，把零銷與低銷庫存盡量抽調（亦可切「極致集中」）",
        },
        {
            "環節": "情景 3（D001 無貨）",
            "項目": "集中接收（transfer_rules）",
            "計算公式": "按件數階梯選 Top K 高銷 RF（≤3件 1間、4-6件 2間、10-30件最多 5間…）；上限 max(Safety×2, ceil(30r), 3) − A",
            "業務意義": "集中火力補滿高銷主力店，避免每間只收 1 件碎片",
        },
        {
            "環節": "情景 4（D001 無貨）",
            "項目": "均分件數（不看銷量）",
            "計算公式": "Target = min(上限 N 件, floor(可分配總量 ÷ 有銷已開業 RF 店數))；A ≥ N 不接收；A > Target 出 A − Target",
            "業務意義": "以件數拉平各店存貨（預設上限 10 件），高銷店達上限不接收；同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多出給 2 間便輪到下一間）；0 銷量 RF 不接收（超上限可出）；ND 只出不進；未開業新店不參與",
        },
    ])


def get_smart_examples_df() -> pd.DataFrame:
    """回傳 5 個實戰虛擬範例總表（100% 虛擬示範數據）。"""
    return pd.DataFrame([
        {
            "範例": "範例 A｜情景 1（在途計入守 Safety）",
            "D001 狀態": "50 件（有貨）",
            "店舖原始數據（虛擬）": "HA01（IVY｜RF 低銷）：淨 5 ＋ 在途 4 ＝ 總可用 9，Safety 6，P90D 3｜HA02（IVY｜RF 高銷）：淨 0，Safety 6，P90D 90",
            "核心計算過程": "Deq = min(14, 9÷1.033) = 8.7 日；HA01 保留 = max(6, 1) = 6 件；可轉出 = min(9 − 6, 5) = 3 件",
            "調撥結果與教學重點": "HA01 → HA02 轉 3 件。HA01 調後「淨 2 ＋ 在途 4 ＝ 6 ≥ Safety 6」，成功善用在途庫存又不觸發 SAP 返貨。",
        },
        {
            "範例": "範例 B｜情景 1（水位拉平平均分配）",
            "D001 狀態": "30 件（有貨）",
            "店舖原始數據（虛擬）": "HA01（RF 低銷）：淨 15，Safety 5（可轉 10 件）｜HA02、HA03（兩間同等高銷）：皆 0 貨、P90D 90、各缺 14 件",
            "核心計算過程": "可供給 10 件 < 總需求 28 件 → 啟動水位拉平二分搜尋，求出共同可達水位 d* = 5 日",
            "調撥結果與教學重點": "HA02 收 5 件（5 日）、HA03 收 5 件（5 日），兩間緊張店平均受惠，而非全塞 10 件給第一間店。",
        },
        {
            "範例": "範例 C｜情景 2（破 Safety 留 2 件）",
            "D001 狀態": "0 件（在途 PO 20）",
            "店舖原始數據（虛擬）": "HA01（RF 低銷）：淨 10，原 Safety 8，P90D 9｜HA02、HA03（高銷 0 貨）：淨 0，Safety 10，P90D 90",
            "核心計算過程": "Deq = 10÷2.1 = 4.76 日；HA01 周轉 100 日 > 4.76×1.2 → 破 Safety 留 max(2 件保底, 1) = 2 件 → 釋放 8 件",
            "調撥結果與教學重點": "比情景 1（只出 2 件）多釋放 4 倍！HA02、HA03 各獲 4 件救活，HA01 留 2 件陳列；系統同步於待跟進清單提示 D001 有在途 PO。",
        },
        {
            "範例": "範例 D｜情景 3（標準集中銷售）",
            "D001 狀態": "0 件（無貨）",
            "店舖原始數據（虛擬）": "HA01（零銷 RF 淨 5）＋ HA02（極低銷 P90D=2 淨 4）＋ HA03（一般低銷 P90D=9 Safety 6 淨 7）｜主力 HB01（P90D 180）、HB02（P90D 120）",
            "核心計算過程": "HA01 全出 5 件、HA02 全出 4 件、HA03 留 min(3, 1)=1 件出 6 件 → 共動員 15 件按 180:120 比例集中派發",
            "調撥結果與教學重點": "HB01 收 9 件、HB02 收 6 件。無銷售店 0 保留全清，低銷店大幅縮減，火力集中予高銷主力店。",
        },
        {
            "範例": "範例 E｜雙軌同跨 OM ＋ 澳門 HD 守衛",
            "D001 狀態": "0 件（無貨）",
            "店舖原始數據（虛擬）": "香港 HA01（IVY ND 10 件）、HA02（IVY 缺 4）、HB01（EVA 缺 6）；澳門 HD02（Windy ND 20 件）、HD03（Windy 缺 5）；香港 HC05（Candy 缺 15）",
            "核心計算過程": "Phase 1（＝方案 A 同 OM）：HA01→HA02 4 件、HD02→HD03 5 件；Phase 2（跨 OM）：HA01 餘 6 件→EVA HB01；HD02 餘 15 件被守衛攔截",
            "調撥結果與教學重點": "方案 A＝9 件、方案 B＝15 件（跨 OM 增量 +6 件）。同 OM 優先 100% 一致，且澳門 HD02 絕不跨往香港 HC05。",
        },
    ])


def get_smart_params_guide_df() -> pd.DataFrame:
    """回傳關鍵參數調高／調低對調撥結果的影響。"""
    return pd.DataFrame([
        {
            "參數": "D001 有貨門檻（預設 0 件）",
            "調高影響": "更多低倉存 SKU（如 D001 ≤ 10 件）提早視作「無貨」，改走情景 2／3 破 Safety 或集中銷售",
            "調低影響": "嚴格按 D001 = 0 才視作無貨，只要倉庫有 1 件以上即守 Safety",
        },
        {
            "參數": "情景 1 目標均衡天數（預設 14 日）",
            "調高影響": "接收店補貨目標提高（更積極補齊高銷店），但 RF 來源店的自身保留量也會略升",
            "調低影響": "只補最急缺口（以 Safety 與較短天數為準），調撥總件數較溫和",
        },
        {
            "參數": "情景 2 低銷店最低保底（預設 2 件）",
            "調高影響": "低銷店保留較多陳列存貨（如 3 件），但可釋放給缺貨高銷店的貨源減少",
            "調低影響": "設為 1 件或 0 件可釋放最大貨量救缺貨店，但低銷店陳列量更薄",
        },
        {
            "參數": "情景 3 集中強度（預設標準集中）",
            "調高（改極致集中）": "除 Top K 高銷店外，所有非新品店舖一律盡量清零，集中度最高",
            "調低（維持標準集中）": "無銷與極低銷全出，一般低銷仍保留少量 Safety／7 日銷量，較平穩",
        },
        {
            "參數": "情景 4 均分件數上限（預設 10 件）",
            "調高影響": "允許更多店舖接收補貨（提高上限），但會抽調較少高存貨店舖的餘量",
            "調低影響": "更快把高存貨店舖超出部分釋放出來，優先把 0 件／極低存貨店舖拉齊至目標件數",
        },
        {
            "參數": "銷量計算口徑（預設 P90D）",
            "切換為近月（M-1 + CM-MTD）": "更快反映季節性新品或近期爆品趨勢，適合換季或促銷期",
            "維持 P90D": "90 日平均最穩定，不易受單月缺貨或偶發團購波動干擾",
        },
        {
            "參數": "轉出店轉出上限（每 SKU，預設最多 2 間）",
            "調高影響": "調高（3／5 間或不限）讓單一來源店可同時寄往更多店舖，較易一次用盡單店餘量",
            "調低影響": "維持「最多 2 間」硬上限（同 OM＋跨 OM 合計）可避免轉出店舖變成搬運工，剩餘需求改由其他店或跨 OM 補足",
        },
        {
            "參數": "多 SKU 併箱配對（預設開啟）",
            "調高影響": "開啟時在守住關注優先與緊急 0 貨店舖的前提下，優先複用已建立的轉出→接收路線以減少打包對象",
            "調低影響": "關閉時每個 SKU 獨立依原排序配對（單一 SKU 時開關結果完全一致）",
        },
        {
            "參數": "允許澳門調貨至香港（選用，預設關閉）",
            "開啟（可留空＝全部 SKU，或只限指定 SKU 名單）": "澳門 HD／Windy 來源可調往香港 HA／HB／HC 店舖，適合個別 SKU 澳門存貨大幅落後、需要由澳門調回香港；其餘地區限制與安全守衛不變",
            "維持關閉": "沿用原本「澳門不去香港」硬性限制，Windy 來源只限 Windy 內部流轉",
        },
    ])


def render_smart_transfer_guide_streamlit(
    st_module,
    *,
    d001_threshold: int = 0,
    target_days: int = 14,
    s2_min_keep: int = 2,
) -> None:
    """在 Streamlit 介面中渲染「先看圖秒懂範例、進階公式收合」的智能情景調撥教學。"""
    st_module.markdown(
        f"""
### 1️⃣ 30 秒對號入座：甚麼情況，按哪個調貨情景按鈕？
無須背公式、無須手動挑選轉出店舖：按日常情況點選上方 5 個一鍵情景按鈕，系統會自動按每個 SKU 的倉庫存量（目前門檻：`> {int(d001_threshold)} 件` 為有貨）分流計算，並**一次輸出「純同 OM」與「跨 OM（同 OM 優先）」兩套方案**讓你直接對比。
        """
    )

    if SMART_GUIDE_IMG_OVERVIEW.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_OVERVIEW),
            caption="圖 1：不用背規則！5 大營運情景按鈕 30 秒對號入座（附白話範例與三大自動把關）",
            width="stretch",
        )

    st_module.markdown(
        """
---
### 2️⃣ 看圖秒懂範例 1：倉庫「有貨」vs「無貨」怎樣平均分配？
        """
    )
    if SMART_GUIDE_IMG_WATERFILL.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_WATERFILL),
            caption="圖 2：左圖示範倉庫有貨時「在途計入守 Safety 防返貨＋缺貨店平分」；右圖示範倉庫無貨時「打破 Safety 留 2 件保底」多釋放 4 倍貨源",
            width="stretch",
        )

    st_module.markdown(
        """
---
### 3️⃣ 看圖秒懂範例 2：「斷貨集中銷售」與「先同 OM 再跨 OM・澳門不調往香港」
        """
    )
    if SMART_GUIDE_IMG_EXAMPLES.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_EXAMPLES),
            caption="圖 3：左圖示範斷貨集中衝銷前後變化（零銷全轉、慢店縮減、集中主力店）；右圖示範「先同 OM 再跨 OM」及系統自動攔截澳門調往香港",
            width="stretch",
        )

    st_module.markdown(
        """
---
### 4️⃣ 白話看懂「選用 AI 幫手」：AI 負責甚麼？為何公司資料不會外洩？
        """
    )
    if SMART_GUIDE_IMG_AI.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_AI),
            caption="圖 4：紅綠對照一看懂「資料不外洩」（只送匿名數字選擇題，絕不送品牌／貨號／店名／金額）及 AI 與本機規則分工",
            width="stretch",
        )

    st_module.markdown(
        """
---
### 5️⃣ 五大實戰虛擬範例文字速查表（100% 虛擬示範數據）
        """
    )
    st_module.dataframe(get_smart_examples_df(), width="stretch", hide_index=True)

    with st_module.expander("📐 進階稽核參考：完整數學公式與參數影響表（一般用家無須展開）", expanded=False):
        st_module.markdown(
            f"""
- **共用基礎量**：可用淨庫存 $N = \\max(0,\\ \\text{{Shop Stock}} - \\text{{Blocked}})$；在途 $P = \\text{{PO}} + \\text{{Pending}}$；總可用 $A = N + P$；日均銷量 $r = \\text{{P90D}} \\div 90$；周轉天數 $T = A \\div r$。
- **情景 1（D001 有貨）**：$D_{{\\text{{eq}}}} = \\min({int(target_days)},\\ \\sum A_i / \\sum r_i)$；RF 來源保留 $\\max(\\text{{Safety}}_i, \\lceil r_i \\times D_{{\\text{{eq}}}} \\rceil)$，可轉出 $\\max(0, \\min(A_i - \\text{{保留}}, N_i))$（調後 $A \\ge \\text{{Safety}}$）。
- **情景 2（D001 無貨平均）**：$D_{{\\text{{eq}}}} = \\min(30,\\ \\sum A_i / \\sum r_i)$；低銷 RF 打破 Safety，保留 $\\max({int(s2_min_keep)}\\text{{ 件}}, \\lceil r_i \\times D_{{\\text{{eq}}}} \\rceil)$，水位拉平平均分配。
- **情景 3（D001 無貨集中）**：ND 與零銷全出；標準集中下極低銷（$\\le 2$ 件）全出、一般低銷保留 $\\min(\\lfloor \\text{{Safety}}\\times 50\\% \\rfloor, \\max(1, \\lceil 7r \\rceil))$，按 `transfer_rules` 階梯集中配予高銷主力店。
- **情景 4（D001 無貨均分件數・不看銷量）**：目標件數 $= \\min(N_{{\\text{{上限}}}},\\ \\lfloor \\text{{可分配總量}} / \\text{{有銷已開業 RF 店數}} \\rfloor)$（預設上限 10 件）；總可用 $\\ge N_{{\\text{{上限}}}}$ 一律不接收，高於目標件數者轉出超出部分；同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多出給 2 間便輪到下一間）；0 銷量 RF 不接收（超上限可轉出）；ND 維持只出不進；未開業新店不參與。
            """
        )
        st_module.dataframe(get_smart_formula_df(), width="stretch", hide_index=True)
        st_module.dataframe(get_smart_params_guide_df(), width="stretch", hide_index=True)
