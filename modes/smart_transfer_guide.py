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
            "參數": "銷量計算口徑（預設 P90D）",
            "切換為近月（M-1 + CM-MTD）": "更快反映季節性新品或近期爆品趨勢，適合換季或促銷期",
            "維持 P90D": "90 日平均最穩定，不易受單月缺貨或偶發團購波動干擾",
        },
    ])


def render_smart_transfer_guide_streamlit(
    st_module,
    *,
    d001_threshold: int = 0,
    target_days: int = 14,
    s2_min_keep: int = 2,
) -> None:
    """在 Streamlit 介面中渲染完整的智能情景調撥圖文教學與多個實戰範例。"""
    st_module.markdown(
        f"""
### 1️⃣ 總覽與自動分流流程（一圖看懂三大情景 ＋ 雙軌同 OM 優先）
本模式針對 `By SKUxShop` 的 I14 現有欄位設計，無須人手逐個 SKU 檢查倉庫存貨：系統會按每個 SKU 的 **`D001 Net Stock Qty (CM)`**（目前門檻：`> {int(d001_threshold)} 件` 為有貨）自動分流三大情景，並在**同一次執行內同步計算「方案 A：純同 OM」與「方案 B：跨 OM（同 OM 優先）」**。
        """
    )

    if SMART_GUIDE_IMG_OVERVIEW.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_OVERVIEW),
            caption="圖 1：智能情景調撥共用基礎量、三大情景公式分流、雙軌同 OM 優先與五大硬性營運守衛",
            width="stretch",
        )

    st_module.markdown(
        f"""
---
### 2️⃣ 共用基礎量與三大情景精確計算邏輯

先對每列 `Site Code × SKU` 計算五個共用基礎量（已預先扣減 `Shop Blocked Qty (CM)`）：
- **可用淨庫存**：$N = \\max\\bigl(0,\\ \\text{{Shop Stock Qty (CM)}} - \\text{{Shop Blocked Qty (CM)}}\\bigr)$
- **在途庫存**：$P = \\text{{Shop On Order PO Qty (CM)}} + \\text{{Shop Pending Receive (±7 days)}}$
- **總可用庫存**：$A = N + P$
- **日均銷量**：$r = \\text{{Sold Qty (P90D)}} \\div 90$（預設 90 日口徑；進階可切換為 `M-1 + CM-MTD`）
- **現時周轉天數**：$T = A \\div r$（當 $r = 0$ 且 $A > 0$ 時視為 $\\infty$）

#### 🔵 情景 1：D001 有貨 — 嚴守 Safety 均衡調撥（在途計入底線）
- **均衡水位**：$D_{{\\text{{eq}}}} = \\min\\Bigl(D_{{\\text{{target}}}},\\ \\dfrac{{\\sum A_i}}{{\\sum r_i}}\\Bigr)$（目前 $D_{{\\text{{target}}}} = {int(target_days)}$ 日）
- **ND 店（Tier 1）**：$Q_{{\\text{{out}}}} = N$（全數轉出，ND 不會自動返貨）
- **低銷多貨 RF 店（Tier 2）**：
  $$\\text{{保留底線}} = \\max\\bigl(\\text{{Safety}}_i,\\ \\lceil r_i \\times D_{{\\text{{eq}}}} \\rceil\\bigr), \\qquad Q_{{\\text{{out}}}} = \\max\\bigl(0,\\ \\min(A_i - \\text{{保留底線}},\\ N_i)\\bigr)$$
  > **防返貨鐵律（在途計入底線）**：調出後必滿足 **總可用庫存 $(N_i + P_i - \\text{{轉出量}}) \\ge \\text{{Safety}}_i$**，且實際轉出不超過現時淨庫存 $N_i$；若為 90 日零銷 RF 店仍會守住 Safety，並於「待跟進清單」建議先轉 ND 再清出。
- **接收端（RF 有銷）**：$\\text{{Target}}_j = \\max\\bigl(\\text{{Safety}}_j,\\ \\lceil r_j \\times D_{{\\text{{eq}}}} \\rceil\\bigr)$、$Q_{{\\text{{need}},j}} = \\max(0,\\ \\text{{Target}}_j - A_j)$；按 **緊急 0 貨 → 周轉天數最短 → 銷量降序** 以**水位拉平法**平均分配。

#### 🟢 情景 2：D001 無貨 — 破 Safety 均衡調撥（預設低銷留 {int(s2_min_keep)} 件）
- **池內均衡水位**：$D_{{\\text{{eq}}}} = \\min\\Bigl(D_{{\\text{{cap}}}},\\ \\dfrac{{\\sum A_i}}{{\\sum r_i}}\\Bigr)$（上限預設 30 日，計入可轉出 ND 存貨）
- **ND 店（Tier 1）**：$Q_{{\\text{{out}}}} = N$；**0 銷量 RF 店（Tier 2，非 90 天內新品）**：預設全數轉出
- **低銷多貨 RF 店（Tier 3）**：當周轉天數 $T_i > D_{{\\text{{eq}}}} \\times 1.2$（設 20% 緩衝帶防無謂互調）時打破 Safety 限制：
  $$\\text{{保留底線}} = \\max\\bigl({int(s2_min_keep)}\\text{{ 件保底}},\\ \\lceil r_i \\times D_{{\\text{{eq}}}} \\rceil\\bigr), \\qquad Q_{{\\text{{out}}}} = \\max\\bigl(0,\\ \\min(A_i - \\text{{保留底線}},\\ N_i)\\bigr)$$
- **接收端（RF 有銷）**：$\\text{{Target}}_j = \\lceil r_j \\times D_{{\\text{{eq}}}} \\rceil$（0 貨緊急店至少補至 2 件），同樣以**水位拉平法**平均分配；若 `D001 On Order PO > 0` 自動寫入「待跟進清單」提醒到貨後留意。

#### 🟣 情景 3：D001 無貨 — 集中銷售調撥（預設「標準集中」）
- **三級抽調**：① ND 店全數轉出 → ② 無銷售 RF 店（非新品）**全數轉出（0 保留）** → ③ 低銷售 RF 店：
  - **標準集中（預設）**：極低銷（銷量 $\\le 2$ 件）全數轉出；一般低銷保留 $\\min\\bigl(\\lfloor \\text{{Safety}}_i \\times 50\\% \\rfloor,\\ \\max(1, \\lceil r_i \\times 7 \\rceil)\\bigr)$ 其餘盡量轉出。
  - **極致集中（可選）**：先依總量鎖定 Top $K$ 高銷店，其餘非新品店舖一律盡量清出。
- **集中接收**：銜接 I14 共用 `transfer_rules` 階梯（$\\le 3$ 件 1 間、4–6 件 2 間、10–30 件最多 5 間……），按銷量權重比例分配，可開 `Tourist → Mix → Non Tourist` 優先與單店封頂 `max(Safety×2, ceil(30r), 3)`。
        """
    )

    st_module.dataframe(get_smart_formula_df(), width="stretch", hide_index=True)

    st_module.markdown(
        """
---
### 3️⃣ 水位拉平（平均分配）視覺對比：為何「情景 1 守 Safety」與「情景 2 破 Safety」差異這麼大？
        """
    )
    if SMART_GUIDE_IMG_WATERFILL.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_WATERFILL),
            caption="圖 2：左圖展示情景 1「在途計入底線防返貨＋平均分配」；右圖展示情景 2「D001 無貨破 Safety 留 2 件保底」多釋放 4 倍貨源",
            width="stretch",
        )

    st_module.markdown(
        """
---
### 4️⃣ 五大實戰虛擬範例（逐一對照公式與報表結果）
以下全部採用 100% 虛擬店舖與示範數字，涵蓋三大情景、水位拉平、雙軌同 OM 優先與澳門 `HD` 邊界守衛：
        """
    )
    if SMART_GUIDE_IMG_EXAMPLES.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_EXAMPLES),
            caption="圖 3：四大實戰計算範例速查卡（情景 1／情景 2／情景 3 標準集中／雙軌同跨 OM 與澳門 HD 限制）",
            width="stretch",
        )

    st_module.dataframe(get_smart_examples_df(), width="stretch", hide_index=True)

    st_module.markdown(
        """
---
### 5️⃣ 常用參數調校指南（調高 vs 調低的實際效果）
        """
    )
    st_module.dataframe(get_smart_params_guide_df(), width="stretch", hide_index=True)

    st_module.markdown(
        """
---
### 6️⃣ OpenRouter AI Decision Model（選用）：為何資料不會外洩？AI 做甚麼決策？
本模式支援以**用家自選開關（預設關閉）**啟用 OpenRouter Decision Model（System One 機率決策模型），針對 `D001 無貨` 且具供需的 SKU 輔助選擇策略：

1. **為何公司機密資料不會外洩？**
   - **預設關閉**：未勾選啟用時，100% 純本機運算，零資料離開系統。
   - **嚴格白名單脫敏**：系統於發送前會徹底剝離 **SKU 編號、品牌（Brand）、商品名稱（SKU Desc）、Buyer、Site Code、店舖名稱、OM 姓名、金額／成本／毛利、供應商**；只送出匿名代號（如 `ITEM_0001`）與純英文抽象統計數值（件數、周轉天數、Top 3 集中度 %、三期走勢枚舉）。
   - **自動英文化發問**：系統自動把問題與選項轉成英文發送（提升 Decision Model 準確度），回傳後再轉成繁體中文顯示於報表。
   - **API 金鑰隔離**：金鑰僅存於 Streamlit Secrets 或 Render.com 環境變數，絕不寫入程式碼或匯出檔；付費模型請求另自動附上 `data_collection: deny`。
2. **AI 負責甚麼決策？（與本機規則嚴格分工）**
   - **AI 只做策略路由**：為每個 D001 無貨 SKU 平行回答 3 條原子問題——① 情景 2（平均分配）vs 情景 3（集中銷售）、② 標準集中 vs 極致集中、③ 是否推薦跨 OM；僅當 **Confidence ≥ 信心門檻（預設 70%）** 才自動套用，否則保留預設策略並標示「待人工覆核」。
   - **模型自動備援**：預設使用免費的 `perplexity/pplx-decider-v1.3:free`，若遇 429 限速或免費模型失效，可自動切換至 `google/gemini-decision-1`（另支援 `perplexity/pplx-decider-flash-v1.2`、`typesafe/jev-1.14` 及自訂 OpenRouter Model ID）；如全部不可用，無縫降級回本機規則。
   - **本機程式碼 100% 把關**：所有算數、Safety 底線（含在途）、低銷留 2 件、水位拉平、同 OM 優先與澳門 `HD` 邊界守衛，永遠由本機程式碼嚴格執行。
        """
    )
    if SMART_GUIDE_IMG_AI.exists():
        st_module.image(
            str(SMART_GUIDE_IMG_AI),
            caption="圖 4：OpenRouter AI Decision Model 決策原理、自動英文化隔離與資料不外洩架構圖",
            width="stretch",
        )
