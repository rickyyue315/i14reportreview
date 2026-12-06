# -*- coding: utf-8 -*-
"""GMROI 教學說明、營運影響與虛擬 SKU 範例（供 Shop Nature SKU結構分析 介面與 Excel 報表共用）。

所有範例均為 100% 虛擬產品與模擬數字，不包含任何真實 SKU、品牌或公司機密數據。
全部使用者可見文字均採香港書面語繁體中文。
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

__all__ = [
    "GMROI_IMAGE_CONCEPT",
    "GMROI_IMAGE_EXAMPLES",
    "GMROI_IMAGE_IMPACT",
    "GMROI_IMAGE_PARAMS",
    "get_params_guide_df",
    "get_virtual_gmroi_examples_df",
    "render_gmroi_guide_streamlit",
]

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = _PROJECT_ROOT / "assets"

GMROI_IMAGE_CONCEPT = ASSETS_DIR / "gmroi_concept.png"
GMROI_IMAGE_EXAMPLES = ASSETS_DIR / "gmroi_virtual_examples.png"
GMROI_IMAGE_IMPACT = ASSETS_DIR / "gmroi_impact_matrix.png"
GMROI_IMAGE_PARAMS = ASSETS_DIR / "gmroi_params_guide.png"


def get_params_guide_df() -> pd.DataFrame:
    """回傳四大核心參數定義與調高／調低影響對照表。"""
    return pd.DataFrame([
        {
            "參數名稱": "🎯 核心線（Top %）",
            "預設值": "Top 80%（可選 70%–85%）",
            "是什麼（系統邏輯）": "在每個 MCH2 內，按同期銷售額及估算毛利由高至低累計，首次達到此比例的頭部主力（二八法則）。金額或毛利任一入圍且全線估算 GMROI 達標即列為「核心保留」。",
            "調高設定的影響": "核心範圍擴大 → 保留更多中段 SKU → 建議理想 SKU 上下限提高、建議精簡數減少（較寬鬆）。",
            "調低設定的影響": "只保留最頭部主力 → 更多 SKU 移入「觀察優化」→ 理想下限收緊、精簡更嚴格。",
            "直接影響項目": "「核心保留」SKU 數、建議理想 SKU 下限",
        },
        {
            "參數名稱": "📉 效率分界線（Top %）",
            "預設值": "Top 95%（最後 5% 為長尾）",
            "是什麼（系統邏輯）": "在每個 MCH2 內，累計貢獻曲線明顯趨平的邊際效率分界線。金額與估算毛利皆跌出此線（預設最後 5%）的成熟 SKU，直接列為「長尾精簡候選」。",
            "調高設定的影響": "長尾縮窄（如 90% → 95%，只清理最後 5%）→ 精簡較溫和、保留品項較齊全。",
            "調低設定的影響": "長尾擴大（如 95% → 90%，清理最後 10%）→ 長尾精簡候選大增、釋放更多庫存資金與貨架空間。",
            "直接影響項目": "「長尾精簡候選」SKU 數、釋放之長尾庫存成本",
        },
        {
            "參數名稱": "⚖️ 店均月銷門檻（件／店／月）",
            "預設值": "1.0 件／店／月",
            "是什麼（系統邏輯）": "每間有貨店舖平均每月銷量（月銷 ÷ 有貨店數）。用於把關「區域／Nature限定」動銷表現，以及 Private Label 策略保護門檻（開啟保護時折讓至 50%）。",
            "調高設定的影響": "單店動銷要求變嚴 → 較少品項獲納入策略保護或區域限定 → 建議理想上限下降、精簡數上升。",
            "調低設定的影響": "容許較慢單店銷量（如高單價專櫃品）→ 更多品項獲保留、理想區間變寬。",
            "直接影響項目": "PL 策略保護門檻、區域限定動銷判定",
        },
        {
            "參數名稱": "💰 最低全線估算 GMROI（含 D001）",
            "預設值": "1.00",
            "是什麼（系統邏輯）": "單品全線資金回報底線（年化估算 GP ÷ 平均全線庫存成本）。核心保留守門員：即使打入核心線，未達標亦降格為「觀察優化」；非 PL 高毛利保護須達 1.2 倍（PL 開啟保護時折讓至 50%）。",
            "調高設定的影響": "資金回報要求變嚴 → D001 壓貨過重或薄利的「偽主力」被降格 → 理想下限收緊、揭露積壓庫存問題。",
            "調低設定的影響": "容許較多薄利引流品或高庫存品留在核心 → 保留數較多，但整體庫存資金回報偏低。",
            "直接影響項目": "「核心保留」把關、高毛利保護線、報表紅綠標色",
        },
    ])


def get_virtual_gmroi_examples_df() -> pd.DataFrame:
    """回傳 4 款虛擬美妝 SKU 對比表（100% 虛擬示範數據）。"""
    return pd.DataFrame([
        {
            "虛擬 SKU": "SKU-A",
            "虛擬產品名稱": "自家品牌水感保濕面膜 5片裝",
            "商品類型": "Private Label（自家品牌）",
            "年化銷售額 (HK$)": "$500,000",
            "估算 GP%": "70.0%",
            "年化估算 GP": "$350,000",
            "店舖庫存成本": "$30,000",
            "D001 庫存成本": "$20,000",
            "全線庫存成本": "$50,000",
            "全線估算 GMROI": 7.00,
            "店舖估算 GMROI": 11.67,
            "保留建議與解讀": "🌟 重點保護：每 $1 庫存年賺 $7.00 毛利，高毛利放大資金回報",
        },
        {
            "虛擬 SKU": "SKU-B",
            "虛擬產品名稱": "人氣修護精華 50ml",
            "商品類型": "皇牌核心護膚",
            "年化銷售額 (HK$)": "$800,000",
            "估算 GP%": "45.0%",
            "年化估算 GP": "$360,000",
            "店舖庫存成本": "$60,000",
            "D001 庫存成本": "$40,000",
            "全線庫存成本": "$100,000",
            "全線估算 GMROI": 3.60,
            "店舖估算 GMROI": 6.00,
            "保留建議與解讀": "✅ 核心保留：周轉快（約 83 日）且毛利健康，資金效率優良",
        },
        {
            "虛擬 SKU": "SKU-C",
            "虛擬產品名稱": "熱門話題粉底液 30ml",
            "商品類型": "薄利話題彩妝",
            "年化銷售額 (HK$)": "$900,000",
            "估算 GP%": "22.0%",
            "年化估算 GP": "$198,000",
            "店舖庫存成本": "$100,000",
            "D001 庫存成本": "$150,000",
            "全線庫存成本": "$250,000",
            "全線估算 GMROI": 0.79,
            "店舖估算 GMROI": 1.98,
            "保留建議與解讀": "⚠️ 觀察優化（<1.0）：雖營業額最高，但毛利薄加上 D001 囤貨 $15 萬拖低回報，須減倉",
        },
        {
            "虛擬 SKU": "SKU-D",
            "虛擬產品名稱": "限定四色眼影盤 #09",
            "商品類型": "冷門色號長尾",
            "年化銷售額 (HK$)": "$40,000",
            "估算 GP%": "40.0%",
            "年化估算 GP": "$16,000",
            "店舖庫存成本": "$30,000",
            "D001 庫存成本": "$10,000",
            "全線庫存成本": "$40,000",
            "全線估算 GMROI": 0.40,
            "店舖估算 GMROI": 0.53,
            "保留建議與解讀": "🔴 長尾精簡候選：雖有 40% 毛利率，但周轉逾 600 日，長期佔用貨架與現金",
        },
    ])


def render_gmroi_guide_streamlit(
    st_module,
    *,
    core_pct: float = 0.80,
    knee_pct: float = 0.95,
    min_monthly_qty_per_shop: float = 1.0,
    min_gmroi: float = 1.0,
) -> None:
    """在 Streamlit 畫面中渲染圖文並茂的 GMROI、Shop Nature 與四大核心參數說明。"""
    st_module.markdown(
        """
### 1️⃣ 什麼是估算 GMROI？（毛利投資回報率）
**GMROI**（Gross Margin Return on Inventory Investment）以淺白方式理解即為：
> **「每投入 HK$1 採購並存放在店舖及 D001 倉庫的存貨，一年可為公司賺取多少 HK$ 毛利？」**

- **主指標｜全線估算 GMROI（含 D001）** ＝ `年化估算 GP ÷ 三期平均全線庫存成本`（由 `Shop Stock Value ÷ Qty` 反推移動平均單位成本，並以 `LLM／LM／CM` 三期快照平均計算店舖與 D001 倉庫庫存成本）
- **對照指標｜店舖估算 GMROI（不含 D001）** ＝ `年化估算 GP ÷ 三期平均店舖庫存成本`（亦用於對比 `Tourist`／`Mix`／`Non Tourist` 三類店舖的資金效率）
- **底層邏輯**：`GMROI ≈ 毛利率 (GP%) × 庫存周轉效率` —— 同時兼顧**「盈利能力」**與**「周轉速度」**，避免單憑營業額或單憑毛利率判斷而產生盲點。
- **口徑提醒**：本模式由移動平均成本反推，屬**前台估算毛利（未含供應商後返 Back Margin／Rebate）**；如需公司總盤真實 `GP$` 口徑，請使用 By SKU 專用系統。
        """
    )

    if GMROI_IMAGE_CONCEPT.exists():
        st_module.image(
            str(GMROI_IMAGE_CONCEPT),
            caption="圖 1：GMROI 核心概念、計算口徑與健康區間參考",
            width="stretch",
        )

    st_module.markdown("---")
    st_module.markdown(
        """
### 2️⃣ 實戰範例：4 款虛擬美妝 SKU 對比（不涉及真實 SKU 數據）
以下為模擬常見美妝零售結構設計的 **4 款虛擬產品**，說明為何「銷售額最高」或「毛利率看似不錯」亦未必代表資金回報高：
        """
    )

    if GMROI_IMAGE_EXAMPLES.exists():
        st_module.image(
            str(GMROI_IMAGE_EXAMPLES),
            caption="圖 2：4 款虛擬美妝 SKU（SKU-A 至 SKU-D）全線 GMROI 與店舖／倉庫結構對比",
            width="stretch",
        )

    examples_df = get_virtual_gmroi_examples_df()
    st_module.dataframe(
        examples_df,
        width="stretch",
        hide_index=True,
        column_config={
            "全線估算 GMROI": st_module.column_config.NumberColumn(format="%.2f"),
            "店舖估算 GMROI": st_module.column_config.NumberColumn(format="%.2f"),
        },
    )
    st_module.caption("⚠️ 以上 SKU-A 至 SKU-D 均為 100% 虛擬產品與教學示範數字，並不代表任何真實 SKU 或公司機密數據。")

    st_module.markdown("---")
    st_module.markdown(
        f"""
### 3️⃣ GMROI 與 Shop Nature 分析對公司的 4 大營運影響
1. **現金流與資金效率**：同樣 HK$1,000,000 庫存預算，投在平均 GMROI `0.80` 的積壓品一年只賺回 `$80 萬` 毛利；投在 GMROI `3.50` 的健康主力一年可賺回 `$350 萬`（相差 **4.4 倍**）。
2. **揪出 D001 隱性囤貨**：若某 SKU 的「店舖估算 GMROI」正常但「全線估算 GMROI」偏低（例如虛擬 **SKU-C**：店舖 `1.98` vs 全線 `0.79`），即代表 **D001 倉庫壓貨過重**。
3. **拆解 Shop Nature 寬度與區域限定錯配庫存**：善用逐店明細識別單一 Nature（如 Tourist）佔銷 ≥ 80% 的 SKU，把貨源集中保留於主力 Nature 店舖，並收回其他 Nature 的錯配庫存，避免誤砍或浪費貨架。
4. **品牌組合與 Private Label 策略**：自家品牌（PL）通常毛利率顯著較高，資金回報遠勝薄利品（如虛擬 **SKU-A** 達 `7.00`），因此系統優先對比 Private Label 並提供門檻保護。

📌 **與本頁面參數的連動**：目前設定的「最低全線估算 GMROI（含 D001）」門檻為 **`{min_gmroi:.2f}`**。單品即使進入銷售／毛利核心區，若全線估算 GMROI 低於門檻，仍會標示為「觀察優化」，提醒採購檢討倉庫水位、鋪貨店數或毛利結構。
        """
    )

    if GMROI_IMAGE_IMPACT.exists():
        st_module.image(
            str(GMROI_IMAGE_IMPACT),
            caption="圖 3：GMROI 決策四象限、四大營運影響與 HK$100 萬資金效率對比",
            width="stretch",
        )

    core_int = int(round(core_pct * 100))
    knee_int = int(round(knee_pct * 100))
    tail_int = max(1, 100 - knee_int)

    st_module.markdown("---")
    st_module.markdown(
        f"""
### 4️⃣ 四大核心參數說明與設定影響（目前設定連動）
上方調整的四個核心參數，會直接決定每個 `MCH2` 內如何切分「核心保留／高毛利或 PL 保護／區域限定／觀察優化／長尾精簡候選」以及最終的「建議理想 SKU 區間」：

- **🎯 核心線（Top %）**（目前：**`Top {core_int}%`**）：決定每個 `MCH2` 內貢獻前 `{core_int}%` 銷售額或估算毛利的頭部主力範圍。調高會令理想 SKU 下限及上限變寬（保留較多）；調低則只保最頭部主力。
- **📉 效率分界線（Top %）**（目前：**`Top {knee_int}%`**，最後 **`{tail_int}%`** 為長尾）：當累計貢獻超過此分界線後，曲線明顯趨平——往後增加大量 SKU 只帶來最後 `{tail_int}%` 業績。跌出此線的成熟 SKU 會列為「長尾精簡候選」；**調低分界線（如 95% → 90%）會明顯加大精簡力度與釋放庫存資金**。
- **⚖️ 店均月銷門檻（件／店／月）**（目前：**`{min_monthly_qty_per_shop:.1f}` 件／店／月**）：衡量每間有貨店舖平均每月動銷速度，用來把關區域限定動銷表現，並作為 Private Label 策略保護門檻（開啟 PL 保護時自動折讓）。
- **💰 最低全線估算 GMROI（含 D001）**（目前：**`{min_gmroi:.2f}`**）：單品全線資金回報守門員。即使 SKU 銷售額打入 `Top {core_int}%`，只要全線估算 GMROI 低於 `{min_gmroi:.2f}` 仍會被降格為「觀察優化」，提醒採購減倉或重議成本。
        """
    )

    if GMROI_IMAGE_PARAMS.exists():
        st_module.image(
            str(GMROI_IMAGE_PARAMS),
            caption="圖 4：Pareto 累計貢獻曲線示意圖與四大核心參數調高／調低設定影響",
            width="stretch",
        )

    st_module.dataframe(
        get_params_guide_df(),
        width="stretch",
        hide_index=True,
    )
