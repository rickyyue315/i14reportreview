from pathlib import Path

import streamlit as st

# 主要圖示（RP Team 標誌）；以本檔位置解析路徑，任何工作目錄啟動均載入到；檔案缺失時退回 emoji
_APP_ICON = Path(__file__).resolve().parent / "assets" / "rp_icon.png"

# 1. 設定網頁基本資訊（多頁架構：本檔為導航入口，所有頁面共用頁面設定與 CSS）
st.set_page_config(
    page_title="I14 報表轉換與分析系統",
    page_icon=str(_APP_ICON) if _APP_ICON.exists() else "📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# 2. 注入自定義進階 CSS 樣式以實現統一幾何尺寸、防跳動排版與淺色專業配色（所有頁面共用）
st.markdown("""
<style>
/* 載入 Google 字型（含等寬數字字型 JetBrains Mono） */
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@500;600;700&family=Noto+Sans+TC:wght@400;500;600;700&display=swap');

:root {
    --bg-app: #f4f7fb;
    --bg-card: #ffffff;
    --bg-subtle: #f8fafc;
    --bg-muted: #eef2f6;
    --border-light: #e2e8f0;
    --border-card: #dce4ee;
    --border-strong: #cbd5e1;
    --text-primary: #0f172a;
    --text-secondary: #334155;
    --text-muted: #64748b;
    --brand-50: #f0f9ff;
    --brand-100: #e0f2fe;
    --brand-200: #bae6fd;
    --brand-500: #0284c7;
    --brand-600: #0369a1;
    --brand-700: #075985;
    --pos-text: #0f766e;
    --pos-bg: #f0fdfa;
    --pos-border: #99f6e4;
    --neg-text: #dc2626;
    --neg-bg: #fef2f2;
    --neg-border: #fecaca;
    --warn-text: #b45309;
    --warn-bg: #fffbeb;
    --warn-border: #fde68a;
    --radius-sm: 8px;
    --radius-md: 10px;
    --radius-lg: 12px;
    --radius-xl: 14px;
    --shadow-xs: 0 1px 2px rgba(15, 23, 42, 0.04);
    --shadow-sm: 0 2px 6px -1px rgba(15, 23, 42, 0.05), 0 1px 2px -1px rgba(15, 23, 42, 0.03);
    --shadow-md: 0 6px 16px -4px rgba(15, 23, 42, 0.08), 0 2px 6px -2px rgba(15, 23, 42, 0.04);
}

/* 全域字型與背景微調 (淺色專業主題) */
html, body, [class*="css"] {
    font-family: 'Inter', 'Noto Sans TC', -apple-system, BlinkMacSystemFont, sans-serif;
    color: var(--text-primary);
    -webkit-font-smoothing: antialiased;
}

.stApp {
    background-color: var(--bg-app);
}

/* 主容器間距調整 */
.main .block-container {
    padding-top: 1.35rem;
    padding-bottom: 3.5rem;
    max-width: 1360px;
}

/* Streamlit 原生有框容器（st.container(border=True)）白底卡片化，與背景清晰分層 */
[data-testid="stVerticalBlockBorderWrapper"] {
    background-color: var(--bg-card);
    border: 1px solid var(--border-card) !important;
    border-radius: var(--radius-xl) !important;
    box-shadow: var(--shadow-sm);
}

/* 側邊欄外觀優化 */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #ffffff 0%, #f4f7fb 100%);
    border-right: 1px solid var(--border-card);
}
[data-testid="stSidebarNav"] {
    padding-top: 0.75rem;
}
[data-testid="stSidebarNav"] a {
    border-radius: var(--radius-sm);
    margin: 2px 8px;
    font-weight: 600;
    transition: background-color 0.16s ease, color 0.16s ease;
}
[data-testid="stSidebarNav"] a[aria-current="page"] {
    background-color: var(--brand-100) !important;
    color: var(--brand-600) !important;
    font-weight: 700 !important;
}

/* 側邊欄品牌卡片與底部狀態卡 */
.sidebar-brand-card {
    background: linear-gradient(135deg, #f0f9ff 0%, #e0f2fe 100%);
    border: 1px solid var(--brand-200);
    border-radius: var(--radius-lg);
    padding: 0.95rem 0.9rem;
    text-align: center;
    margin-bottom: 0.55rem;
    box-shadow: 0 2px 6px rgba(2, 132, 199, 0.08);
}
.sidebar-brand-title {
    color: var(--brand-600);
    margin: 0;
    font-weight: 700;
    font-size: 1.32rem;
    letter-spacing: -0.02em;
}
.sidebar-brand-sub {
    color: #475569;
    font-size: 0.8rem;
    margin: 4px 0 0 0;
    font-weight: 500;
}
.sidebar-footer-card {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 0.7rem 0.8rem;
    margin-top: 0.6rem;
    color: #475569;
    font-size: 0.75rem;
    text-align: center;
    line-height: 1.6;
    box-shadow: var(--shadow-xs);
}

/* 專業漸層 Header Banner */
.header-container {
    position: relative;
    overflow: hidden;
    background: linear-gradient(135deg, #ffffff 0%, #f0f9ff 62%, #e0f2fe 100%);
    padding: 1.15rem 1.5rem;
    border-radius: var(--radius-xl);
    color: var(--text-primary);
    margin-bottom: 0.85rem;
    box-shadow: 0 4px 14px -4px rgba(2, 132, 199, 0.12), var(--shadow-xs);
    border: 1px solid var(--brand-200);
    border-left: 5px solid var(--brand-500);
}
.header-badge {
    display: inline-block;
    background: rgba(2, 132, 199, 0.1);
    color: var(--brand-600);
    border: 1px solid rgba(2, 132, 199, 0.22);
    font-size: 0.7rem;
    font-weight: 700;
    letter-spacing: 0.06em;
    padding: 2px 9px;
    border-radius: 999px;
    margin-bottom: 5px;
}
.header-title {
    font-size: 1.48rem;
    font-weight: 700;
    margin: 0;
    letter-spacing: -0.02em;
    display: flex;
    align-items: center;
    gap: 8px;
    color: var(--text-primary);
}
.header-subtitle {
    font-size: 0.85rem;
    color: #475569;
    margin-top: 4px;
    margin-bottom: 0;
    font-weight: 400;
    line-height: 1.45;
}

/* 區塊標題橫幅 */
.section-banner {
    background: linear-gradient(90deg, #f0f9ff 0%, #ffffff 78%);
    border: 1px solid var(--brand-200);
    border-left: 5px solid var(--brand-500);
    border-radius: var(--radius-lg);
    padding: 0.8rem 1.2rem;
    margin: 1.15rem 0 0.85rem 0;
    box-shadow: var(--shadow-xs);
}
.section-banner h3 {
    margin: 0 !important;
    padding: 0 !important;
    font-size: 1.15rem !important;
    font-weight: 700 !important;
    color: var(--text-primary) !important;
    letter-spacing: -0.01em;
}

/* 自定義卡片樣式 */
.custom-card {
    background-color: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-xl);
    padding: 1.45rem 1.65rem;
    margin-bottom: 1.25rem;
    box-shadow: var(--shadow-sm);
    color: var(--text-primary);
}

/* ---- 結果區：數據指標卡片 (Metric Cards) 嚴格等高、防跳動排版 ---- */
[data-testid="stHorizontalBlock"]:has(.metric-card),
[data-testid="stHorizontalBlock"]:has(.ss-kpi-card),
[data-testid="stHorizontalBlock"]:has(.ss-shop-block) {
    align-items: stretch !important;
}
[data-testid="stColumn"]:has(.metric-card) > div,
[data-testid="stColumn"]:has(.metric-card) [data-testid="stVerticalBlock"],
[data-testid="stColumn"]:has(.metric-card) [data-testid="stElementContainer"],
[data-testid="stColumn"]:has(.metric-card) [data-testid="stMarkdown"],
[data-testid="stColumn"]:has(.metric-card) [data-testid="stMarkdownContainer"],
[data-testid="stColumn"]:has(.ss-kpi-card) > div,
[data-testid="stColumn"]:has(.ss-kpi-card) [data-testid="stVerticalBlock"],
[data-testid="stColumn"]:has(.ss-kpi-card) [data-testid="stElementContainer"],
[data-testid="stColumn"]:has(.ss-kpi-card) [data-testid="stMarkdown"],
[data-testid="stColumn"]:has(.ss-kpi-card) [data-testid="stMarkdownContainer"],
[data-testid="stColumn"]:has(.ss-shop-block) > div,
[data-testid="stColumn"]:has(.ss-shop-block) [data-testid="stVerticalBlock"],
[data-testid="stColumn"]:has(.ss-shop-block) [data-testid="stElementContainer"],
[data-testid="stColumn"]:has(.ss-shop-block) [data-testid="stMarkdown"],
[data-testid="stColumn"]:has(.ss-shop-block) [data-testid="stMarkdownContainer"] {
    height: 100% !important;
    display: flex !important;
    flex-direction: column !important;
}
[data-testid="stColumn"]:has(.metric-card) [data-testid="stMarkdownContainer"] > .metric-card,
[data-testid="stColumn"]:has(.ss-kpi-card) [data-testid="stMarkdownContainer"] > .ss-kpi-card,
[data-testid="stColumn"]:has(.ss-shop-block) [data-testid="stMarkdownContainer"] > .ss-shop-block {
    flex: 1 1 auto !important;
}

.metric-card {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-left: 5px solid var(--brand-500);
    border-radius: var(--radius-lg);
    padding: 1rem 1.15rem;
    margin-bottom: 0.45rem;
    min-height: 126px;
    height: 100%;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    box-shadow: var(--shadow-sm);
    transition: border-color 0.16s ease, box-shadow 0.16s ease;
    color: var(--text-primary);
}
.metric-card:hover {
    border-top-color: var(--brand-200);
    border-right-color: var(--brand-200);
    border-bottom-color: var(--brand-200);
    box-shadow: var(--shadow-md);
}
.metric-title {
    font-size: 0.82rem;
    color: #475569;
    font-weight: 600;
    margin-bottom: 6px;
    line-height: 1.35;
    letter-spacing: 0.01em;
}
.metric-value {
    font-family: 'JetBrains Mono', 'Inter', 'Noto Sans TC', sans-serif;
    font-size: 1.62rem;
    color: var(--brand-500);
    font-weight: 700;
    line-height: 1.2;
    letter-spacing: -0.02em;
    font-variant-numeric: tabular-nums;
}
.metric-desc {
    font-size: 0.77rem;
    color: var(--text-muted);
    margin-top: 8px;
    line-height: 1.4;
}

/* ---- Streamlit Tabs 頁籤樣式優化（固定字重防寬度跳動） ---- */
.stTabs [data-baseweb="tab-list"] {
    gap: 6px;
    background-color: #e2e8f085;
    padding: 6px;
    border-radius: var(--radius-lg);
    border-bottom: none;
    flex-wrap: wrap;
}
.stTabs [data-baseweb="tab"] {
    height: 38px;
    background-color: transparent;
    border-radius: var(--radius-sm);
    padding: 6px 14px;
    color: #475569;
    font-size: 0.86rem;
    font-weight: 600 !important;
    border: none !important;
    transition: background-color 0.16s ease, color 0.16s ease, box-shadow 0.16s ease;
}
.stTabs [data-baseweb="tab"]:hover {
    color: var(--brand-600);
    background-color: rgba(255, 255, 255, 0.72);
}
.stTabs [aria-selected="true"] {
    background-color: var(--bg-card) !important;
    color: var(--brand-600) !important;
    font-weight: 600 !important;
    box-shadow: 0 1px 4px rgba(15, 23, 42, 0.09), inset 0 0 0 1px var(--brand-200) !important;
}
.stTabs [data-baseweb="tab-highlight"] {
    display: none !important;
}

/* ---- 全域按鈕統一尺寸與防跳動（Primary / Secondary / Download 完全等高同框） ---- */
[data-testid="stButton"] > button,
[data-testid="stDownloadButton"] > button,
button[kind="primary"],
button[kind="secondary"] {
    min-height: 42px !important;
    padding: 0.5rem 1.15rem !important;
    border-radius: var(--radius-md) !important;
    font-size: 0.88rem !important;
    font-weight: 600 !important;
    line-height: 1.35 !important;
    border-width: 1.5px !important;
    border-style: solid !important;
    box-sizing: border-box !important;
    transform: none !important;
    transition: background-color 0.16s ease, border-color 0.16s ease, color 0.16s ease, box-shadow 0.16s ease, filter 0.16s ease !important;
}
button[kind="primary"],
[data-testid="stDownloadButton"] button[kind="primary"] {
    background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
    border-color: #0369a1 !important;
    color: #ffffff !important;
    box-shadow: 0 2px 6px rgba(2, 132, 199, 0.24) !important;
}
button[kind="primary"]:hover:not(:disabled),
[data-testid="stDownloadButton"] button[kind="primary"]:hover:not(:disabled) {
    box-shadow: 0 4px 14px rgba(2, 132, 199, 0.34) !important;
    filter: brightness(1.04);
}
button[kind="secondary"],
[data-testid="stDownloadButton"] button[kind="secondary"] {
    background-color: #ffffff !important;
    border-color: var(--border-strong) !important;
    color: var(--text-secondary) !important;
    box-shadow: var(--shadow-xs) !important;
}
button[kind="secondary"]:hover:not(:disabled),
[data-testid="stDownloadButton"] button[kind="secondary"]:hover:not(:disabled) {
    border-color: var(--brand-500) !important;
    color: var(--brand-600) !important;
    background-color: var(--brand-50) !important;
    box-shadow: 0 2px 8px rgba(2, 132, 199, 0.12) !important;
}
[data-testid="stButton"] > button:disabled,
[data-testid="stDownloadButton"] > button:disabled,
button[kind="primary"]:disabled,
button[kind="secondary"]:disabled {
    background: #f1f5f9 !important;
    border-color: #e2e8f0 !important;
    color: #94a3b8 !important;
    box-shadow: none !important;
    filter: none !important;
    opacity: 1 !important;
}

/* ---- 全域統一情景卡系統（涵蓋 Safety / 智能情景調撥 / Hybrid / 店舖精簡 全部情景卡） ---- */
[data-testid="stHorizontalBlock"]:has([class*="st-key-ss_sc_btn_"]:not([class*="reset_base"])),
[data-testid="stHorizontalBlock"]:has([class*="st-key-smart_preset_btn_"]),
[data-testid="stHorizontalBlock"]:has([class*="st-key-hy_sc_btn_"]:not([class*="_custom"])),
[data-testid="stHorizontalBlock"]:has([class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"])),
[data-testid="stHorizontalBlock"]:has([class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"])) {
    align-items: stretch !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"],
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"],
[class*="st-key-smart_preset_btn_"] button[kind="primary"],
[class*="st-key-smart_preset_btn_"] button[kind="secondary"],
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] {
    position: relative !important;
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
    width: 100% !important;
    height: 84px !important;
    min-height: 84px !important;
    padding: 10px 12px !important;
    border-radius: var(--radius-lg) !important;
    line-height: 1.35 !important;
    text-align: center !important;
    box-sizing: border-box !important;
    transform: none !important;
    transition: background-color 0.16s ease, border-color 0.16s ease, box-shadow 0.16s ease, filter 0.16s ease !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"],
[class*="st-key-smart_preset_btn_"] button[kind="secondary"],
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] {
    background: #ffffff !important;
    border: 1.5px solid #d5dee8 !important;
    color: #1e293b !important;
    box-shadow: var(--shadow-xs) !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"]:hover:not(:disabled),
[class*="st-key-smart_preset_btn_"] button[kind="secondary"]:hover:not(:disabled),
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled),
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled),
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled) {
    border-color: #38bdf8 !important;
    background: #f0f9ff !important;
    box-shadow: 0 4px 12px rgba(2, 132, 199, 0.14) !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"],
[class*="st-key-smart_preset_btn_"] button[kind="primary"],
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] {
    background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%) !important;
    border: 1.5px solid #0369a1 !important;
    color: #ffffff !important;
    box-shadow: 0 4px 12px rgba(2, 132, 199, 0.28) !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button p,
[class*="st-key-smart_preset_btn_"] button p,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button p,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button p,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button p {
    display: flex !important;
    flex-direction: column !important;
    align-items: center !important;
    justify-content: center !important;
    gap: 3px !important;
    margin: 0 !important;
    width: 100% !important;
    font-size: 11.5px !important;
    font-weight: 500 !important;
    line-height: 1.35 !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button strong,
[class*="st-key-smart_preset_btn_"] button strong,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button strong,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button strong,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button strong {
    font-size: 13.8px !important;
    font-weight: 700 !important;
    letter-spacing: 0.1px !important;
    line-height: 1.35 !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"] p,
[class*="st-key-smart_preset_btn_"] button[kind="secondary"] p,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] p,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] p,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] p {
    color: #64748b !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"] strong,
[class*="st-key-smart_preset_btn_"] button[kind="secondary"] strong,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] strong,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] strong,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] strong {
    color: #0f172a !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"]:hover:not(:disabled) strong,
[class*="st-key-smart_preset_btn_"] button[kind="secondary"]:hover:not(:disabled) strong,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled) strong,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled) strong,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"]:hover:not(:disabled) strong {
    color: #0369a1 !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"] p,
[class*="st-key-smart_preset_btn_"] button[kind="primary"] p,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] p,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] p,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] p {
    color: rgba(255, 255, 255, 0.9) !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"] strong,
[class*="st-key-smart_preset_btn_"] button[kind="primary"] strong,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] strong,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] strong,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"] strong {
    color: #ffffff !important;
}
[class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"]::after,
[class*="st-key-smart_preset_btn_"] button[kind="primary"]::after,
[class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"]::after,
[class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"]::after,
[class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"]::after {
    content: "✓";
    position: absolute;
    top: 7px;
    right: 7px;
    width: 18px;
    height: 18px;
    border-radius: 50%;
    background: #ffffff;
    color: #0369a1;
    font-size: 11px;
    font-weight: 800;
    line-height: 18px;
    text-align: center;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.18);
}
@media (max-width: 1120px) {
    [class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="primary"],
    [class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button[kind="secondary"],
    [class*="st-key-smart_preset_btn_"] button[kind="primary"],
    [class*="st-key-smart_preset_btn_"] button[kind="secondary"],
    [class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
    [class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
    [class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
    [class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"],
    [class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="primary"],
    [class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button[kind="secondary"] {
        height: auto !important;
        min-height: 78px !important;
        padding: 8px 6px !important;
    }
    [class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button p,
    [class*="st-key-smart_preset_btn_"] button p,
    [class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button p,
    [class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button p,
    [class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button p {
        font-size: 10.5px !important;
    }
    [class*="st-key-ss_sc_btn_"]:not([class*="reset_base"]) button strong,
    [class*="st-key-smart_preset_btn_"] button strong,
    [class*="st-key-hy_sc_btn_"]:not([class*="_custom"]) button strong,
    [class*="st-key-shopslim_sc_btn_"]:not([class*="_custom"]) button strong,
    [class*="st-key-shopslimsite_sc_btn_"]:not([class*="_custom"]) button strong {
        font-size: 12.5px !important;
    }
}

/* 情景區共用標題列與穩定高度狀態摘要框（切換預設／自訂時不跳動） */
.scenario-header-bar {
    border-left: 4px solid var(--brand-500);
    background: linear-gradient(90deg, #f0f9ff 0%, #f8fafc 100%);
    border-top: 1px solid var(--brand-200);
    border-right: 1px solid var(--brand-200);
    border-bottom: 1px solid var(--brand-200);
    padding: 10px 14px;
    border-radius: var(--radius-md);
    margin-bottom: 8px;
}
.scenario-header-bar.accent-teal {
    border-left-color: #0d9488;
    border-top-color: #99f6e4;
    border-right-color: #99f6e4;
    border-bottom-color: #99f6e4;
    background: linear-gradient(90deg, #f0fdfa 0%, #f8fafc 100%);
}
.scenario-header-bar.accent-indigo {
    border-left-color: #2563eb;
    border-top-color: #bfdbfe;
    border-right-color: #bfdbfe;
    border-bottom-color: #bfdbfe;
    background: linear-gradient(90deg, #eff6ff 0%, #f8fafc 100%);
}
.scenario-header-bar.accent-plum {
    border-left-color: #9333ea;
    border-top-color: #e9d5ff;
    border-right-color: #e9d5ff;
    border-bottom-color: #e9d5ff;
    background: linear-gradient(90deg, #faf5ff 0%, #f8fafc 100%);
}
.scenario-header-title {
    font-size: 15.5px;
    font-weight: 700;
    color: #0f172a;
    line-height: 1.35;
}
.scenario-header-sub {
    font-size: 12.8px;
    color: #475569;
    margin-top: 2px;
    line-height: 1.45;
}
.scenario-status-box {
    background: #f8fafc;
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 10px 14px;
    margin-top: 8px;
    min-height: 66px;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
    justify-content: center;
}
.scenario-status-box.status-active-blue {
    background: #f0f9ff;
    border-color: #bae6fd;
}
.scenario-status-box.status-active-teal {
    background: #f0fdfa;
    border-color: #99f6e4;
}
.scenario-status-box.status-active-plum {
    background: #faf5ff;
    border-color: #e9d5ff;
}
.scenario-status-title {
    font-size: 13.8px;
    font-weight: 700;
    color: #0f172a;
    line-height: 1.4;
}
.scenario-status-desc {
    font-weight: 400;
    color: #475569;
    font-size: 12.8px;
    margin-left: 6px;
}
.scenario-chip {
    display: inline-block;
    padding: 3px 10px;
    margin: 4px 6px 0 0;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 500;
    background: #ffffff;
    color: #334155;
    border: 1px solid #dce4ee;
}
.scenario-chip.hi-blue {
    background: #dbeafe;
    color: #1d4ed8;
    border-color: #93c5fd;
    font-weight: 600;
}
.scenario-chip.hi-teal {
    background: #ccfbf1;
    color: #0f766e;
    border-color: #5eead4;
    font-weight: 600;
}

/* ---- 全域選擇器與輸入控制項統一尺寸與邊框（Select / MultiSelect / Input / Number / Date） ---- */
[data-testid="stWidgetLabel"] p {
    font-size: 0.85rem !important;
    font-weight: 600 !important;
    color: #1e293b !important;
}
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
div[data-testid="stTextInput"] div[data-baseweb="input"],
div[data-testid="stNumberInput"] div[data-baseweb="input"],
div[data-testid="stDateInput"] div[data-baseweb="input"] {
    background-color: #ffffff !important;
    border: 1px solid var(--border-strong) !important;
    border-radius: var(--radius-md) !important;
    min-height: 40px !important;
    box-shadow: var(--shadow-xs) !important;
    transition: border-color 0.16s ease, box-shadow 0.16s ease !important;
}
div[data-testid="stTextArea"] div[data-baseweb="textarea"] {
    background-color: #ffffff !important;
    border: 1px solid var(--border-strong) !important;
    border-radius: var(--radius-md) !important;
    box-shadow: var(--shadow-xs) !important;
    transition: border-color 0.16s ease, box-shadow 0.16s ease !important;
}
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div:hover,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div:hover,
div[data-testid="stTextInput"] div[data-baseweb="input"]:hover,
div[data-testid="stNumberInput"] div[data-baseweb="input"]:hover,
div[data-testid="stDateInput"] div[data-baseweb="input"]:hover,
div[data-testid="stTextArea"] div[data-baseweb="textarea"]:hover {
    border-color: #94a3b8 !important;
}
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div:focus-within,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div:focus-within,
div[data-testid="stTextInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stNumberInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stDateInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stTextArea"] div[data-baseweb="textarea"]:focus-within {
    border-color: var(--brand-500) !important;
    box-shadow: 0 0 0 3px rgba(2, 132, 199, 0.14) !important;
}

/* 檔案上傳框外觀優化 */
[data-testid="stFileUploader"] {
    border: 2px dashed #7dd3fc;
    border-radius: var(--radius-xl);
    padding: 1.2rem 1.4rem;
    background: linear-gradient(180deg, #ffffff 0%, #f0f9ff 100%);
    color: var(--text-primary);
    box-shadow: var(--shadow-xs);
    transition: border-color 0.18s ease, box-shadow 0.18s ease;
}
[data-testid="stFileUploader"]:hover {
    border-color: var(--brand-500);
    box-shadow: 0 4px 14px rgba(2, 132, 199, 0.1);
}

/* 摺疊區塊 (Expander) 與資料表 (DataFrame) 優化 */
[data-testid="stExpander"] {
    background-color: var(--bg-card);
    border: 1px solid var(--border-card) !important;
    border-radius: var(--radius-lg) !important;
    box-shadow: var(--shadow-xs);
    overflow: hidden;
    margin-bottom: 0.7rem;
}
[data-testid="stExpander"] summary {
    font-weight: 600;
    color: #1e293b;
    padding-top: 0.65rem !important;
    padding-bottom: 0.65rem !important;
}
[data-testid="stExpander"] summary:hover {
    color: var(--brand-500);
}
[data-testid="stDataFrame"] {
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    overflow: hidden;
    background-color: var(--bg-card);
    box-shadow: var(--shadow-xs);
}

/* 自定義漸層分隔線 */
.custom-divider {
    border: none;
    height: 1px;
    background: linear-gradient(90deg, transparent, rgba(2, 132, 199, 0.2) 20%, rgba(2, 132, 199, 0.2) 80%, transparent);
    margin: 1.25rem 0;
}

/* ---- 介面優化：步驟條（首頁流程可視化，固定單行高度不跳動） ---- */
.steps-bar {
    display: flex;
    gap: 0;
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-lg);
    overflow: hidden;
    margin-bottom: 0.9rem;
    box-shadow: var(--shadow-xs);
}
.steps-bar .step {
    flex: 1;
    min-width: 0;
    padding: 0.72rem 1rem;
    font-size: 0.84rem;
    border-right: 1px solid #eef2f6;
    color: #1e293b;
    transition: background-color 0.16s ease;
}
.steps-bar .step:hover {
    background-color: var(--bg-subtle);
}
.steps-bar .step:last-child { border-right: none; }
.steps-bar .step .n {
    display: inline-block;
    width: 24px;
    height: 24px;
    border-radius: 50%;
    background: linear-gradient(135deg, #0284c7 0%, #0369a1 100%);
    color: #fff;
    text-align: center;
    font-size: 0.75rem;
    line-height: 24px;
    margin-right: 8px;
    font-weight: 700;
    box-shadow: 0 2px 4px rgba(2, 132, 199, 0.22);
}
.steps-bar .step small {
    display: block;
    color: var(--text-muted);
    margin-top: 3px;
    margin-left: 32px;
    font-size: 0.74rem;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}

/* ---- 模式分類導覽列與當前模式說明卡 ---- */
.mode-category-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
    margin-bottom: 0.85rem;
}
@media (max-width: 992px) {
    .mode-category-grid { grid-template-columns: repeat(2, 1fr); }
}
.mode-cat-chip {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 0.55rem 0.75rem;
    font-size: 0.76rem;
    color: #475569;
    line-height: 1.45;
    box-shadow: var(--shadow-xs);
}
.mode-cat-chip b {
    display: block;
    color: var(--text-primary);
    font-size: 0.8rem;
    margin-bottom: 2px;
}
.mode-desc-banner {
    background: linear-gradient(90deg, #f0f9ff 0%, #ffffff 100%);
    border: 1px solid var(--brand-200);
    border-left: 4px solid var(--brand-500);
    border-radius: var(--radius-md);
    padding: 0.65rem 1rem;
    margin-top: 0.35rem;
    margin-bottom: 1rem;
    font-size: 0.86rem;
    color: #1e293b;
    line-height: 1.5;
}
.mode-tag,
.mode-desc-banner .mode-tag {
    display: inline-block;
    background: var(--brand-500);
    color: #ffffff;
    font-weight: 600;
    font-size: 0.75rem;
    padding: 2px 10px;
    border-radius: 999px;
    margin-right: 8px;
    vertical-align: middle;
}
.mode-desc-banner .mode-guide-hint {
    color: var(--text-muted);
    font-size: 0.78rem;
    margin-left: 6px;
    white-space: nowrap;
}

/* ---- 介面優化：橫向單選按鈕 (Radio Group) 膠囊卡片化（等高、固定字重不擠壓跳動） ---- */
div[data-testid="stRadio"] > div[role="radiogroup"] {
    flex-wrap: wrap !important;
    gap: 8px !important;
    padding: 3px 0;
    align-items: center !important;
}
div[data-testid="stRadio"] > div[role="radiogroup"] > label {
    display: inline-flex !important;
    align-items: center !important;
    min-height: 36px !important;
    box-sizing: border-box !important;
    background: #ffffff !important;
    border: 1px solid var(--border-strong) !important;
    border-radius: 999px !important;
    padding: 5px 14px 5px 10px !important;
    font-size: 0.84rem !important;
    font-weight: 600 !important;
    line-height: 1.25 !important;
    color: var(--text-secondary) !important;
    box-shadow: var(--shadow-xs) !important;
    transition: background-color 0.16s ease, border-color 0.16s ease, color 0.16s ease, box-shadow 0.16s ease !important;
    transform: none !important;
    margin-right: 0 !important;
}
div[data-testid="stRadio"] > div[role="radiogroup"] > label p {
    font-weight: 600 !important;
    font-size: 0.84rem !important;
    margin: 0 !important;
}
div[data-testid="stRadio"] > div[role="radiogroup"] > label:hover {
    border-color: #38bdf8 !important;
    background-color: var(--brand-50) !important;
    color: var(--brand-600) !important;
}
div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked) {
    background: linear-gradient(135deg, #e0f2fe 0%, #dbeafe 100%) !important;
    border-color: var(--brand-500) !important;
    color: var(--brand-600) !important;
    font-weight: 600 !important;
    box-shadow: inset 0 0 0 0.5px var(--brand-500), 0 2px 6px rgba(2, 132, 199, 0.16) !important;
}

/* ---- 使用說明頁：步驟網格與欄位標籤 ---- */
.usage-steps-grid {
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 10px;
    margin-top: 0.85rem;
}
@media (max-width: 992px) {
    .usage-steps-grid { grid-template-columns: repeat(2, 1fr); }
}
.usage-step-card {
    background: var(--bg-subtle);
    border: 1px solid var(--border-card);
    border-top: 3px solid var(--brand-500);
    border-radius: var(--radius-md);
    padding: 0.85rem 0.9rem;
    font-size: 0.82rem;
    color: var(--text-secondary);
    line-height: 1.5;
}
.usage-step-card b {
    display: block;
    color: var(--text-primary);
    font-size: 0.9rem;
    margin-bottom: 4px;
}

/* ---- 使用說明頁：轉貨模式選型對照表 ---- */
.usage-cmp-wrap {
    overflow-x: auto;
    margin-top: 0.5rem;
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-lg);
}
.usage-cmp {
    width: 100%;
    min-width: 880px;
    border-collapse: collapse;
    font-size: 0.8rem;
}
.usage-cmp th,
.usage-cmp td {
    padding: 0.55rem 0.65rem;
    border-bottom: 1px solid #eef2f7;
    border-right: 1px solid #eef2f7;
    vertical-align: top;
    text-align: left;
    line-height: 1.5;
    color: var(--text-secondary);
}
.usage-cmp th:last-child,
.usage-cmp td:last-child { border-right: 0; }
.usage-cmp tbody tr:last-child td { border-bottom: 0; }
.usage-cmp thead th {
    font-weight: 600;
    font-size: 0.8rem;
    background: var(--bg-subtle);
    color: var(--text-primary);
}
.usage-cmp th.cmp-push { background: #e0f2fe; color: #0369a1; }
.usage-cmp th.cmp-pull { background: #ffedd5; color: #9a3412; }
.usage-cmp td.cmp-dim {
    background: var(--bg-subtle);
    font-weight: 600;
    color: var(--text-primary);
    white-space: nowrap;
}
.usage-cmp tbody tr:hover td { background: #f8fbff; }
.usage-cmp tbody tr:hover td.cmp-dim { background: #f1f5f9; }
.cmp-tag {
    display: block;
    font-size: 0.72rem;
    font-weight: 400;
    opacity: 0.85;
    margin-top: 2px;
}
.usage-pick {
    margin-top: 0.8rem;
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-lg);
    overflow: hidden;
}
.usage-pick-row {
    display: flex;
    gap: 0.9rem;
    padding: 0.6rem 0.85rem;
    border-bottom: 1px solid #eef2f7;
    font-size: 0.82rem;
    color: var(--text-secondary);
    line-height: 1.55;
}
.usage-pick-row:last-child { border-bottom: 0; }
.usage-pick-row b {
    flex: 0 0 64px;
    color: var(--text-primary);
    font-size: 0.82rem;
}
.usage-pick-row.warn { background: #fffbeb; }
.usage-pick-row.warn b { color: #9a3412; }

/* ---- 使用說明頁：任務導向速選卡與模式速覽卡（Grid 等高） ---- */
.guide-cards-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(275px, 1fr));
    gap: 12px;
    margin: 0.65rem 0 0.9rem 0;
    align-items: stretch;
}
.guide-mode-card {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-top: 4px solid var(--brand-500);
    border-radius: var(--radius-lg);
    padding: 0.9rem 1rem;
    box-shadow: var(--shadow-sm);
    display: flex;
    flex-direction: column;
    gap: 6px;
    height: 100%;
    box-sizing: border-box;
}
.guide-mode-card.accent-amber { border-top-color: #d97706; }
.guide-mode-card.accent-emerald { border-top-color: #059669; }
.guide-mode-card.accent-violet { border-top-color: #7c3aed; }
.guide-mode-card.accent-slate { border-top-color: #475569; }
.guide-mode-card.accent-fuchsia { border-top-color: #9333ea; }
.guide-card-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    flex-wrap: wrap;
}
.guide-card-title {
    font-weight: 700;
    font-size: 0.92rem;
    color: var(--text-primary);
}
.guide-card-pill {
    font-size: 0.72rem;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 999px;
    background: #f0f9ff;
    color: #0369a1;
    border: 1px solid #bae6fd;
}
.guide-card-pill.pill-amber { background: #fff7ed; color: #9a3412; border-color: #fed7aa; }
.guide-card-pill.pill-emerald { background: #ecfdf5; color: #065f46; border-color: #a7f3d0; }
.guide-card-pill.pill-violet { background: #f5f3ff; color: #5b21b6; border-color: #ddd6fe; }
.guide-card-pill.pill-slate { background: #f1f5f9; color: #334155; border-color: #cbd5e1; }
.guide-card-pill.pill-fuchsia { background: #faf5ff; color: #7e22ce; border-color: #e9d5ff; }
.guide-card-when {
    font-size: 0.84rem;
    color: #1e293b;
    line-height: 1.5;
}
.guide-card-diff {
    font-size: 0.78rem;
    color: #9a3412;
    background: #fffbeb;
    border-left: 3px solid #f59e0b;
    padding: 4px 8px;
    border-radius: 4px;
    line-height: 1.45;
}
.guide-card-out {
    font-size: 0.77rem;
    color: #475569;
    margin-top: auto;
    padding-top: 6px;
    border-top: 1px dashed var(--border-light);
}
.guide-quick-box {
    background: var(--bg-subtle);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 0.8rem 1rem;
    margin-bottom: 0.75rem;
    font-size: 0.86rem;
    line-height: 1.65;
    color: #1e293b;
}
.guide-quick-row {
    margin-bottom: 0.35rem;
}
.guide-quick-row:last-child { margin-bottom: 0; }
.guide-quick-row b {
    color: var(--brand-600);
    margin-right: 4px;
}
.guide-quick-row.warn b { color: #b45309; }

.col-badge {
    display: inline-block;
    font-family: 'JetBrains Mono', monospace;
    background: #f0f9ff;
    color: #0369a1;
    border: 1px solid #bae6fd;
    border-radius: 6px;
    padding: 1px 7px;
    font-size: 0.8rem;
    font-weight: 600;
}

/* ---- 介面優化：頂部下載列 ---- */
.result-topbar {
    position: sticky;
    top: 0;
    z-index: 5;
    background: rgba(255, 255, 255, 0.96);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 0.6rem 0.9rem;
    margin-bottom: 1rem;
    box-shadow: var(--shadow-sm);
}

/* ---- 動態步驟條狀態（done / active / pending） ---- */
.steps-bar .step.step-done {
    background: linear-gradient(180deg, #f0fdf4 0%, #ffffff 100%);
}
.steps-bar .step.step-active {
    background: linear-gradient(180deg, #f0f9ff 0%, #ffffff 100%);
    box-shadow: inset 0 -3px 0 var(--brand-500);
}
.steps-bar .step.step-pending {
    opacity: 0.75;
}
.steps-bar .step .n.n-done {
    background: linear-gradient(135deg, #10b981 0%, #059669 100%);
    box-shadow: 0 2px 4px rgba(16, 185, 129, 0.25);
}
.steps-bar .step .n.n-pending {
    background: #cbd5e1;
    color: #475569;
    box-shadow: none;
}

/* ---- 側邊欄即時工作狀態卡 ---- */
.sidebar-ws-card {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-lg);
    padding: 0.75rem 0.85rem;
    margin-bottom: 0.6rem;
    box-shadow: var(--shadow-xs);
}
.sidebar-ws-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
    margin-bottom: 0.5rem;
}
.sidebar-ws-title {
    font-size: 0.78rem;
    font-weight: 700;
    color: var(--text-primary);
}
.sidebar-ws-badge {
    font-size: 0.7rem;
    font-weight: 700;
    padding: 2px 8px;
    border-radius: 999px;
    white-space: nowrap;
}
.ws-badge-done { background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; }
.ws-badge-ready { background: #eff6ff; color: #0369a1; border: 1px solid #bae6fd; }
.ws-badge-idle { background: #f8fafc; color: #475569; border: 1px solid #e2e8f0; }
.sidebar-ws-row {
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    gap: 8px;
    font-size: 0.76rem;
    margin-bottom: 4px;
    color: var(--text-muted);
}
.sidebar-ws-row b {
    color: var(--text-primary);
    font-weight: 600;
    text-align: right;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    max-width: 66%;
}
.sidebar-ws-row b.mono {
    font-family: 'JetBrains Mono', 'Inter', monospace;
    font-size: 0.73rem;
}
.sidebar-ws-mem {
    margin-top: 6px;
    padding-top: 6px;
    border-top: 1px dashed var(--border-light);
    font-size: 0.74rem;
    color: var(--text-muted);
}

/* ---- 單一聚焦模式摘要卡（固定最小高度，切換模式不上下彈跳） ---- */
.mode-summary-card {
    border: 1px solid var(--brand-200);
    border-left: 5px solid var(--brand-500);
    border-radius: var(--radius-lg);
    padding: 0.85rem 1.05rem;
    margin: 0.4rem 0 0.5rem 0;
    min-height: 98px;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
    justify-content: center;
    color: #1e293b;
    box-shadow: var(--shadow-xs);
}
.mode-summary-top {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 6px;
}
.mode-summary-name {
    font-size: 0.94rem;
    color: var(--text-primary);
    vertical-align: middle;
}
.mode-summary-sheet {
    font-size: 0.78rem;
    color: #475569;
    background: rgba(255, 255, 255, 0.88);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-sm);
    padding: 2px 9px;
}
.mode-summary-desc {
    font-size: 0.85rem;
    line-height: 1.5;
    color: #1e293b;
}
.mode-summary-diff {
    font-size: 0.79rem;
    line-height: 1.45;
    color: #475569;
    margin-top: 4px;
}

/* ---- 精簡檔案載入摘要列 ---- */
.upload-summary-bar {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-left: 5px solid #0d9488;
    border-radius: var(--radius-lg);
    padding: 0.75rem 1.05rem;
    margin: 0.5rem 0 0.65rem 0;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    box-shadow: var(--shadow-xs);
}
.upload-summary-title {
    font-size: 0.92rem;
    font-weight: 700;
    color: var(--text-primary);
}
.upload-summary-meta {
    font-size: 0.8rem;
    color: #475569;
    margin-top: 2px;
}
.upload-summary-badges {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    align-items: center;
}
.up-badge {
    display: inline-block;
    font-size: 0.75rem;
    font-weight: 600;
    padding: 3px 10px;
    border-radius: 999px;
    border: 1px solid transparent;
    white-space: nowrap;
}
.up-badge-ok { background: #ecfdf5; color: #047857; border-color: #a7f3d0; }
.up-badge-info { background: #f0f9ff; color: #0369a1; border-color: #bae6fd; }
.up-badge-warn { background: #fffbeb; color: #b45309; border-color: #fde68a; }
.up-badge-neutral { background: #f8fafc; color: #475569; border-color: #e2e8f0; }

/* ---- 結果頁置頂「目前檢視狀態列 (Context Bar)」 ---- */
.ctx-bar {
    background: var(--bg-card);
    border: 1px solid var(--brand-200);
    border-left: 5px solid var(--brand-500);
    border-radius: var(--radius-lg);
    padding: 0.8rem 1.05rem;
    margin: 0.35rem 0 0.75rem 0;
    box-shadow: var(--shadow-sm);
}
.ctx-bar.ctx-bar-stale {
    background: #fffbeb;
    border-color: #f59e0b;
    box-shadow: 0 4px 12px -4px rgba(217, 119, 6, 0.14);
}
.ctx-bar-head {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 7px;
}
.ctx-bar-left {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
}
.ctx-mode-pill {
    display: inline-block;
    color: #ffffff;
    font-size: 0.8rem;
    font-weight: 700;
    padding: 3px 11px;
    border-radius: 999px;
}
.ctx-stale-pill {
    display: inline-block;
    background: #fef3c7;
    color: #92400e;
    border: 1px solid #f59e0b;
    font-size: 0.76rem;
    font-weight: 700;
    padding: 2px 10px;
    border-radius: 999px;
}
.ctx-time {
    font-size: 0.76rem;
    color: var(--text-muted);
    font-family: 'JetBrains Mono', 'Inter', monospace;
}
.ctx-chips {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
}
.ctx-chip {
    display: inline-block;
    font-size: 0.76rem;
    font-weight: 600;
    color: var(--text-secondary);
    background: #f1f5f9;
    border: 1px solid var(--border-light);
    border-radius: 7px;
    padding: 2px 9px;
}
.ctx-chip-file {
    background: #f0f9ff;
    color: #0369a1;
    border-color: #bae6fd;
}
.ctx-chip-warn {
    background: #fffbeb;
    color: #b45309;
    border-color: #fde68a;
}
.ctx-stale-note {
    margin-top: 8px;
    padding: 6px 10px;
    border-radius: var(--radius-sm);
    background: #fef3c7;
    border: 1px solid #fcd34d;
    color: #92400e;
    font-size: 0.8rem;
    font-weight: 600;
}

/* ---- 次要影響範圍單列 ---- */
.sec-stats-strip {
    background: var(--bg-card);
    border: 1px solid var(--border-card);
    border-radius: var(--radius-md);
    padding: 0.6rem 1rem;
    margin: 0.45rem 0 0.35rem 0;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 16px;
    font-size: 0.8rem;
    color: #475569;
    box-shadow: var(--shadow-xs);
}
.sec-stat-lead {
    font-weight: 700;
    color: var(--text-muted);
}
.sec-stat-item {
    display: inline-flex;
    align-items: baseline;
    gap: 5px;
}
.sec-stat-item b {
    color: var(--text-primary);
    font-family: 'JetBrains Mono', 'Inter', monospace;
    font-weight: 700;
}

/* ---- 結果分頁「👁️ 你正在看什麼」表格導讀卡 ---- */
.table-guide-card {
    background: linear-gradient(90deg, #f0f9ff 0%, #f8fafc 100%);
    border: 1px solid var(--brand-200);
    border-left: 4px solid var(--brand-500);
    border-radius: 11px;
    padding: 0.72rem 1rem;
    margin: 0.3rem 0 0.75rem 0;
}
.tguide-head {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 6px;
}
.tguide-title {
    font-size: 0.88rem;
    font-weight: 700;
    color: var(--text-primary);
}
.tguide-sheet {
    font-size: 0.75rem;
    font-weight: 600;
    color: var(--brand-600);
    background: var(--bg-card);
    border: 1px solid var(--brand-200);
    border-radius: 999px;
    padding: 2px 10px;
}
.tguide-meta {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 8px;
    font-size: 0.79rem;
    color: #475569;
}
@media (max-width: 900px) {
    .tguide-meta { grid-template-columns: 1fr; gap: 4px; }
}
.tguide-meta b {
    color: var(--text-primary);
}
.tguide-meta b.tguide-scope {
    color: var(--brand-600);
}
.tguide-note {
    margin-top: 5px;
    padding-top: 5px;
    border-top: 1px dashed var(--border-strong);
    font-size: 0.78rem;
    color: #475569;
    line-height: 1.45;
}
</style>
""", unsafe_allow_html=True)

# 3. 多頁導航（切換頁面不會清空已產生的分析結果，widget 狀態以 session_state 保留）
pages = [
    st.Page("views/analyzer_page.py", title="分析工具", icon="📊", default=True),
    st.Page("views/usage_page.py", title="使用說明", icon="📖"),
]
pg = st.navigation(pages)
pg.run()
