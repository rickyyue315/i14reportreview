import streamlit as st
import pandas as pd
import numpy as np
import hashlib
import html
import calendar
import math
import re
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
from transformer import (
    transform, generate_excel, validate_input, _resolve_column_name,
    _display_safety_header,
    M2_STOCK_LLM_COLUMNS, M2_STOCK_LLM_EFFECTIVE_DATE, available_m2_stock_columns,
    transform_oos, generate_excel_oos,
    transform_carry, generate_excel_carry,
    transform_combined, generate_excel_combined,
    _SSR_TARGET_BASIS_LABEL, _SSR_TARGET_FILE_CURRENT_COLUMN, _ssr_read_target_file,
    _build_combined_target_template,
    transform_nd, generate_excel_nd,
    transform_stock_impact, generate_excel_stock_impact,
    _build_sku_monthly_analysis_simplified, generate_excel_stock_impact_simplified,
    _build_low_stock_item_class_summary, _build_sku_soh_tier_summary,
    _build_sell_through_band_summary,
    transform_ndrf_comparison, generate_excel_ndrf_comparison,
    transform_p90d_zero_sales, generate_excel_p90d_zero_sales,
    transform_stock_checking, generate_excel_stock_checking,
    _stock_checking_raw_display_columns,
    transform_hybrid, generate_excel_hybrid, _hybrid_dashboard_metrics,
    _hybrid_raw_display_columns, _build_hybrid_transfer_detail,
    _build_hybrid_safety_change_summary, _build_hybrid_safety_sku_detail,
    _build_hybrid_full_safety_change_summary, _build_hybrid_full_safety_sku_detail,
    _build_hybrid_full_safety_detail,
    _build_hybrid_sales_summary,
    _hybrid_buyer_need_stats, _hybrid_buyer_safety_stats,
    _hybrid_buyer_combined_stats, _hybrid_buyer_combined_detail,
    _build_stock_checking_shop_issues, _build_combined_shop_issues,
    _build_hybrid_shop_issues,
    _build_hybrid_return_d001,
    _HYBRID_RETURN_D001_COLUMN, _HYBRID_RETURN_D001_SHEET, _HYBRID_RETURN_D001_COLUMNS,
    _build_combined_dimension_cross_tab,
    _build_combined_impact_summary,
    _build_combined_issue_pivot,
    _SSR_PIVOT_LEVEL_COL,
    _STOCK_CHECKING_SHOP_ISSUE_COLUMNS, _COMBINED_SHOP_ISSUE_COLUMNS,
    _HYBRID_SHOP_ISSUE_COLUMNS,
    _HYBRID_SAFETY_DAYS_DEFAULT, _HYBRID_SAFETY_DAYS_MIN, _HYBRID_SAFETY_DAYS_MAX,
    _SSR_SAFETY_DAYS_DEFAULT, _SSR_SAFETY_DAYS_MIN, _SSR_SAFETY_DAYS_MAX,
    _SSR_RATES_OVERSTOCK_DEFAULT, _SSR_RATES_OOS_DEFAULT,
    _SSR_SCENARIO_PRESETS, _SSR_BAND_FLOOR_MIN_ACTIVE,
    _hybrid_safety_days_label,
    _HYBRID_DIMENSION_LABELS,
    _hybrid_skew_hint_text,
    _hybrid_shortage_hint_text,
    _HYBRID_SALES_OOS_DAYS_DEFAULT, _HYBRID_SALES_OOS_DAYS_MIN, _HYBRID_SALES_OOS_DAYS_MAX,
    _HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT, _HYBRID_SALES_OVERSTOCK_DAYS_MIN, _HYBRID_SALES_OVERSTOCK_DAYS_MAX,
    _HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT, _HYBRID_SALES_OVERSTOCK_MIN_UNITS_MIN, _HYBRID_SALES_OVERSTOCK_MIN_UNITS_MAX,
    _optimize_input_dtypes, _clear_module_caches, _is_low_memory_mode,
    transform_overstock_p90d, generate_excel_overstock_p90d,
    transform_overstock_p90d_shop, generate_excel_overstock_p90d_shop,
    transform_p90d_transfer, generate_excel_p90d_transfer, build_transfer_candidates, build_mch_options,
    build_mch_breakdown,
    transform_nd_transfer, generate_excel_nd_transfer, build_nd_transfer_candidates, receiver_limit_label,
    build_nd_transfer_target_rows, parse_target_out_file,
    transform_nd_clear_transfer, generate_excel_nd_clear_transfer, build_nd_clear_candidates,
    clear_scope_label, clear_receiver_limit_label, clear_receiver_cap_label,
    transform_force_clear_transfer, generate_excel_force_clear_transfer,
    build_force_clear_candidates, force_scope_label, force_capacity_label,
    SMART_TRANSFER_MODE_NAME,
    SMART_RUN_MODE_LABELS, SMART_OOS_STRATEGY_LABELS,
    SMART_S3_INTENSITY_LABELS, SMART_SALES_BASIS_LABELS,
    SMART_SCENARIO_S1, SMART_SCENARIO_S2, SMART_SCENARIO_S3, SMART_SCENARIO_S4,
    smart_run_mode_label, smart_oos_strategy_label,
    smart_s3_intensity_label, smart_sales_basis_label,
    transform_smart_transfer, generate_excel_smart_transfer,
    render_smart_transfer_guide_streamlit,
    DECISION_MODEL_FREE_DEFAULT, DECISION_MODEL_FALLBACK,
    DECISION_MODEL_OPTIONS, DECISION_MODEL_LABELS, DECISION_MODEL_CUSTOM,
    has_openrouter_api_key,
    _clean_dataframe, _cached_safe_sku_series, _safe_numeric,
    _SHOP_BLOCKED_QTY_COLUMN, shop_blocked_qty_summary,
    count_valid_source_rows,
    _build_op90d_by_sku, _build_op90d_by_buyer,
    _build_op90d_top_no_sales_sku, _build_op90d_blocked_by_sku,
    _HYBRID_FULL_SAFETY_SHEET,
    transform_safety_monthly, generate_excel_safety_monthly,
    safety_monthly_dashboard_metrics, _SAFM_PIVOT_METRICS,
    transform_raw_convert, generate_excel_raw_convert,
    transform_shop_simplify, generate_excel_shop_simplify, shop_simplify_stats,
    transform_shop_simplify_site, shop_simplify_site_stats, shop_simplify_group_natures,
    read_must_carry_skus,
    _SHOP_SIMPLIFY_SOLD_COLUMN, _SHOP_SIMPLIFY_STOCK_COLUMN, _SHOP_SIMPLIFY_SCT_COLUMN,
    _SHOP_SIMPLIFY_SOLD_NO, _SHOP_SIMPLIFY_STOCK_NO,
    _SHOP_SIMPLIFY_TOP80_YES, _SHOP_SIMPLIFY_TOP80_NO,
    _SHOP_SIMPLIFY_COMPARE_LABELS,
    _SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS,
    _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY, _SHOP_SIMPLIFY_MEASURE_COMPARE_VALUE_ONLY,
    _SHOP_SIMPLIFY_COMPARE_BOTH, _SHOP_SIMPLIFY_COMPARE_NEITHER,
    _shop_simplify_shop_qty_top_column, _shop_simplify_shop_value_top_column,
    _shop_simplify_shop_compare_column,
    _shop_simplify_site_top80_column, _shop_simplify_nature_top_column,
    _shop_simplify_value_site_top_column, _shop_simplify_value_nature_top_column,
    _shop_simplify_net_sales_window,
    _SHOP_SIMPLIFY_SCT_PRESETS, _SHOP_SIMPLIFY_SCT_CASES, _SHOP_SIMPLIFY_SCT_OPTIONS,
    _SHOP_SIMPLIFY_SCT_DEFAULT_PRESET,
    _SHOP_SIMPLIFY_SCT_PREFERRED, _SHOP_SIMPLIFY_SCT_SECONDARY,
    _SHOP_SIMPLIFY_SCT_RF, _SHOP_SIMPLIFY_SCT_MUST_CARRY,
    _SHOP_SIMPLIFY_SCT_SHOP_CASES, _SHOP_SIMPLIFY_SCT_SHOP_DEFAULT,
    _shop_simplify_sct_shop_case_text,
    _shop_simplify_sct_case_text, _shop_simplify_sct_case_compare,
    SKU_ASSORTMENT_MODE_NAME,
    _ASSORT_TIER_ORDER,
    transform_sku_assortment, generate_excel_sku_assortment,
    render_gmroi_guide_streamlit,
    GMROI_SAFETY_MODE_NAME,
    GMROI_ROLE_ORDER,
    render_gmroi_safety_quick_guide,
    transform_gmroi_safety, generate_excel_gmroi_safety,
)
import time
import traceback
import gc
from openpyxl import load_workbook
from io import BytesIO
from version import __version__
from views.analyzer_helpers import (
    SSR_AUTO_PREVIEW_MAX_ROWS,
    SSR_OM_CONSULT_NOTE,
    TempExcelRef,
    app_last_updated_hkt,
    build_hybrid_params,
    canonical_site_codes,
    cleanup_excel_ref,
    download_button_data,
    filter_by_site_code,
    hybrid_params_changed,
    pick_source_sheet,
    preview_dataframe,
    read_source_excel,
    ssr_build_logic_and_expectation,
    ssr_om_consult_mask,
    ssr_om_consult_summary,
    ssr_resolve_scenario_status,
    ssr_summarize_preview_raw,
    store_excel_result,
)
from views.ui_components import (
    harmonize_metric_color,
    is_mode_processed,
    now_hkt_time_str,
    params_snapshot_is_stale,
    render_dynamic_stepper,
    render_mode_picker,
    render_result_context_bar,
    render_secondary_stats_strip,
    render_sidebar_required_cols,
    render_sidebar_workspace_card,
    render_table_guide_card,
    render_upload_summary_bar,
)

def _ensure_widget_defaults(defaults: dict) -> None:
    """為受情景按鈕控制的 widget 初始化並同步 session_state 預設值，避免與 widget default value 衝突。

    Streamlit 條件式顯示的 widget（例如切換至「月銷倍率 (X/Y)」才首次出現的滑桿）
    若 key 僅在前一次 rerun 透過 setdefault 寫入 session_state，首次掛載時
    register_widget 的 value_changed 會為 False，導致前端只顯示 min_value（如 0）
    而忽略 session_state 內的預設值。每次 rerun 重新寫回同名 key 可確保前端收到
    set_value=True 並正確顯示預設／情景值，同時在切換分頁或模式時保留使用者設定。
    """
    for _k, _v in defaults.items():
        st.session_state[_k] = st.session_state[_k] if _k in st.session_state else _v


def _process_rss_mb():
    """讀取目前行程的實體記憶體用量 (MB)。僅 Linux（如 Docker 容器）有效，其他平台回傳 None。"""
    try:
        with open("/proc/self/status", "r") as f:
            for line in f:
                if line.startswith("VmRSS:"):
                    return int(line.split()[1]) / 1024
    except Exception:
        pass
    return None

def _release_os_memory():
    """gc 後再呼叫 malloc_trim 將已釋放記憶體真正歸還作業系統。
    單靠 gc.collect() 只會把物件還給 Python 堆，glibc 不會主動還頁給 OS，RSS 不會下降。"""
    gc.collect()
    try:
        import ctypes
        ctypes.CDLL("libc.so.6").malloc_trim(0)
    except Exception:
        pass


def _store_excel(state_key: str, buf) -> None:
    """存入 Excel 匯出結果：低記憶體模式寫入暫存檔，其餘維持 BytesIO；寫入前先清舊暫存檔。"""
    cleanup_excel_ref(st.session_state.get(state_key))
    st.session_state[state_key] = store_excel_result(buf, low_memory=_is_low_memory_mode())


def _top_download_button(excel_data, prefix, key, *, disabled=False):
    """結果頁置頂下載按鈕（內容與底部下載按鈕相同，免捲動；計算邏輯不變）。"""
    if excel_data is None:
        return
    try:
        _hk = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
    except Exception:
        _hk = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button(
        label=f"📥 下載{prefix}分析報表 (.xlsx)（置頂）",
        data=(excel_data.read_bytes if hasattr(excel_data, "read_bytes") else excel_data),
        file_name=f"{prefix}_{_hk}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width="stretch",
        key=key,
        disabled=disabled,
    )


def _style_inventory_skew(df: pd.DataFrame, zero_sales: bool = False, dimension: str = "nature", shortage: bool = True):
    """Summary 顯示：存貨偏重提示非空時，以醒目橘底加強顯示提示欄與偏重分組的庫存佔比欄。
    分組名稱按提示文字解析（Shop Nature 三組／RP Type 兩組／Nature＋RP Type 六組通用）。
    zero_sales=True 時（僅銷量兩維度傳入）另以醒目紅底標示零銷組庫存佔比大於 0% 的儲存格
    （零銷售而仍有存貨，理論上全屬 Overstock；同格與橘底重疊時以紅底優先）。
    shortage=True 時（預設開啟，兩模式全維度生效）另以淺藍底標示存貨偏低分組的庫存佔比欄——
    銷量佔比達標且銷量佔比 − 庫存佔比達差距門檻（門檻較偏重側寬鬆，只標示儲存格，不新增文字欄）；
    與橘底／紅底互斥。
    P0：列數超過 3000 時略過逐列樣式，直接回傳原表，避免 apply(axis=1) 卡頓。"""
    from transformer import _hybrid_shortage_thresholds as _short_thr
    hint_col = "存貨偏重提示"
    suffix = " 加總 - Shop Stock Qty (CM) %"
    if df is None or df.empty:
        return df
    if len(df) > 3000:
        return df
    if hint_col not in df.columns and not zero_sales and not shortage:
        return df
    try:
        _short_share, _short_gap = _short_thr(dimension)
    except Exception:
        _short_share, _short_gap = (0.30, 0.10)

    def _row_styles(row):
        hint = str(row.get(hint_col, "") or "")
        styles = [""] * len(row)
        targets = {}
        if hint.strip():
            targets[hint_col] = "background-color: #FFC000; font-weight: 700"
        # 由欄位反推群組名（不以正則解析提示文字，避免群組名含全形括號時截斷）
        # 先收集各組庫存／月銷加總，供偏低判定計算佔比
        _groups = []
        for col in row.index:
            if isinstance(col, str) and col.endswith(suffix):
                _groups.append(col[:-len(suffix)])
        _stock_sums = {}
        _sold_sums = {}
        for gname in _groups:
            try:
                _s = row.get(f"{gname} 加總 - Shop Stock Qty (CM)")
                _m = row.get(f"{gname} 加總 - Shop Monthly Sold Qty (P90D)")
                _stock_sums[gname] = 0.0 if _s is None or pd.isna(_s) else float(_s)
                _sold_sums[gname] = 0.0 if _m is None or pd.isna(_m) else float(_m)
            except (TypeError, ValueError):
                _stock_sums[gname] = 0.0
                _sold_sums[gname] = 0.0
        _total_stock = sum(_stock_sums.values())
        _total_sold = sum(_sold_sums.values())
        for col in row.index:
            if not (isinstance(col, str) and col.endswith(suffix)):
                continue
            gname = col[:-len(suffix)]
            if hint.strip() and f"存貨偏重 {gname}" in hint:
                targets[col] = "background-color: #FFC000; font-weight: 700"
            if zero_sales and (gname == "零銷" or gname.endswith("-零銷")):
                stock = row.get(f"{gname} 加總 - Shop Stock Qty (CM)")
                if stock is not None and pd.notna(stock):
                    try:
                        if float(stock) > 0:
                            targets[col] = "background-color: #FFC7CE; font-weight: 700; color: #9C0006"
                    except (TypeError, ValueError):
                        pass
            if shortage and col not in targets and _total_sold > 0:
                s_share = (_stock_sums.get(gname, 0.0) / _total_stock) if _total_stock > 0 else 0.0
                v_share = _sold_sums.get(gname, 0.0) / _total_sold
                if v_share >= _short_share and (v_share - s_share) >= _short_gap:
                    targets[col] = "background-color: #BDD7EE; font-weight: 700; color: #1F4E78"
        for i, col in enumerate(row.index):
            if col in targets:
                styles[i] = targets[col]
        return pd.Series(styles, index=row.index)

    return df.style.apply(_row_styles, axis=1)


def _render_summary_legend(dimension: str, zero_sales: bool = False, shortage: bool = True):
    """Summary 表格上方的底色圖例（與 Excel Summary 第 1–2 列圖例同式，僅列出本次會啟用的顏色）。"""
    _chip = "display:inline-block;padding:3px 10px;border-radius:6px;font-weight:700;margin-right:8px;font-size:0.8rem;"
    chips = [f'<span style="{_chip}background-color:#FFC000;color:#000000;">存貨偏重</span>']
    notes = [f"橘底＝存貨偏重（{_hybrid_skew_hint_text(dimension)}），留意積壓風險"]
    if shortage:
        chips.append(f'<span style="{_chip}background-color:#BDD7EE;color:#1F4E78;">存貨偏低</span>')
        notes.append(f"淺藍底＝存貨偏低（{_hybrid_shortage_hint_text(dimension)}），留意缺貨風險")
    if zero_sales:
        chips.append(f'<span style="{_chip}background-color:#FFC7CE;color:#9C0006;">零銷仍有庫存</span>')
        notes.append("紅底＝零銷組仍有庫存（零銷售而仍有存貨，理論上全屬 Overstock）")
    st.markdown(
        f'<div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:10px 14px;margin:6px 0 10px 0;">{"".join(chips)}'
        f'<div style="font-size: 0.84rem; color: #475569; margin-top: 6px;">顏色說明：{"；".join(notes)}</div></div>',
        unsafe_allow_html=True,
    )

# 1. 側邊欄設計 (Sidebar) — 頂端放即時工作狀態卡與釋放記憶體，下方動態顯示本模式必要欄位
with st.sidebar:
    st.markdown(f"""
    <div class="sidebar-brand-card">
        <h2 class="sidebar-brand-title">📊 I14 Analyzer</h2>
        <p class="sidebar-brand-sub">自動化報表與數據轉換引擎</p>
    </div>
    """, unsafe_allow_html=True)

    # 即時工作狀態卡（於下方決定模式、載入檔案及完成計算後同步更新）
    _sb_ws_ph = st.empty()

    # v1.106.3：「釋放記憶體」維持置頂當眼處，配合多人同時使用
    if st.button("🧹 釋放記憶體", type="primary", width="stretch",
                 help="清除所有快取資料（含 st.cache_data 快取），並移除已上傳的 Excel 檔案，將記憶體歸還系統。清除後需重新上傳檔案。"):
        for _key in list(st.session_state.keys()):
            cleanup_excel_ref(st.session_state.get(_key))
            del st.session_state[_key]
        st.cache_data.clear()
        _clear_module_caches()
        st.session_state.uploader_reset = st.session_state.get("uploader_reset", 0) + 1
        _release_os_memory()
        st.rerun()

    st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

    # 動態必要欄位（按目前所選模式即時更新，不再 24 模式混寫）
    _sb_req_ph = st.empty()

    with st.expander("📋 系統操作流程", expanded=False):
        st.markdown("""
        1. 🎯 **選擇模式**：按工作目標點選分類或關鍵字快搜。
        2. 📂 **上傳檔案**：將 By SKUxShop Excel 拖曳至上傳區域。
        3. 🔧 **設定參數**：只調整與本模式相關的必要項目。
        4. ⚙️ **執行分析**：點擊「執行報表轉換與分析」。
        5. 💾 **檢視與匯出**：透過狀態列與分頁導讀卡核對後下載報表。
        """)

    st.info("📖 詳細計算公式與易混淆模式對照，見左側「📖 使用說明」。")

    st.markdown(
        '<div class="sidebar-footer-card">'
        f'<b>I14 報表計算工具 v{__version__}</b><br>'
        f'最後更新：{app_last_updated_hkt()} (HKT)<br>'
        'Developed by Ricky Yue'
        '</div>',
        unsafe_allow_html=True
    )

# 2. 主介面標頭 (Header)
st.markdown(f"""
<div class="header-container">
    <div class="header-badge">INVENTORY &amp; REPLENISHMENT ANALYTICS · v{__version__}</div>
    <h1 class="header-title">📊 I14 報表轉換與分析系統</h1>
    <p class="header-subtitle">按工作目標選模式 → 上傳 By SKUxShop 來源檔 → 一鍵分析並匯出標準 Excel 報表。</p>
</div>
""", unsafe_allow_html=True)

# 動態 4 步驟進度條佔位（會隨選擇模式、載入檔案與完成分析即時刷新狀態）
_stepper_ph = st.empty()

# 3. 模式清單與 5 款轉貨模式視覺主題
mode_options = [SMART_TRANSFER_MODE_NAME, "Overstock Review", "OOS Review", "Carry SKU Review", "SKU 精簡 Review", "店舖精簡SKU模式", "店舖精簡SKU模式(指定店舖)", "Shop Nature SKU結構分析", "NDRF 月份對比", "Safety Stock Review", "GMROI Safety Review", "Stock Impact Analysis", "Stock Impact Analysis (簡化)", "Past 90 Days 0 Sales", "P90D 0 Sales Review(Shop回覆)", "P90D 0 Sales Review(個別店舖)", "P90D 0 Sales Review(轉貨模式)", "ND SKU with Stock Review(轉貨模式)", "ND 清貨轉貨(同 OM) (轉貨模式)", "強制清貨（全 SKU） (轉貨模式)", "Stock Checking", "Safety Stock x NetStock Review", "Safety Stock 月度變化分析", "RAW 明細轉化", "RAW 明細轉化 (不含 Value)"]

_TRANSFER_MODE_THEME = {
    "P90D 0 Sales Review(轉貨模式)": {
        "short": "🟠 90 日零銷轉貨",
        "accent": "#ea580c",
        "border": "#fdba74",
        "bg_light": "linear-gradient(135deg, #fffbeb 0%, #fff7ed 100%)",
        "bg_active": "linear-gradient(135deg, #f59e0b 0%, #ea580c 100%)",
        "text_dark": "#9a3412",
        "shadow": "rgba(234, 88, 12, 0.24)",
        "purpose": "清走「90 日完全無賣出」的積壓貨品",
        "when": "想把滯銷舊貨全數調去全線賣得最好的店舖（不限 OM）",
        "how": "您只需選出「轉出店舖」，系統會自動把該店 90 日零銷貨品（不包括新上架貨品）集中派給全線銷量最高的店舖。",
    },
    "ND SKU with Stock Review(轉貨模式)": {
        "short": "🟢 ND 停補派貨轉貨",
        "accent": "#059669",
        "border": "#6ee7b7",
        "bg_light": "linear-gradient(135deg, #ecfdf5 0%, #f0fdf4 100%)",
        "bg_active": "linear-gradient(135deg, #10b981 0%, #059669 100%)",
        "text_dark": "#065f46",
        "shadow": "rgba(5, 150, 105, 0.24)",
        "purpose": "清走「已停補 (ND)」但仍有庫存的貨品",
        "when": "某店舖已停補某款貨品，想把餘貨全數派給全線仍有正常補貨 (RF) 且有銷量的店舖（不限 OM）；亦可指定個別 SKU 只轉走部分件數",
        "how": "您只需選出「轉出店舖」，系統會把該店所有 ND 庫存（不論有否銷量）按銷量集中派給全線 RF 店舖；如只想轉走部分庫存，可於步驟五填寫「目標轉走件數」（例如現有 10 件、只轉 4 件）。",
    },
    "ND 清貨轉貨(同 OM) (轉貨模式)": {
        "short": "🟣 同 OM 清 ND 補缺",
        "accent": "#7c3aed",
        "border": "#c4b5fd",
        "bg_light": "linear-gradient(135deg, #f5f3ff 0%, #faf5ff 100%)",
        "bg_active": "linear-gradient(135deg, #8b5cf6 0%, #7c3aed 100%)",
        "text_dark": "#5b21b6",
        "shadow": "rgba(124, 58, 237, 0.24)",
        "purpose": "只在同一個 OM 內，用停補貨品 (ND) 補缺貨店",
        "when": "不想跨 OM 協調調貨，只想把「已停補 (ND)」的貨優先補給同一個 OM 內正在缺貨的店舖",
        "how": "系統只會把選定店舖的 ND 貨品，配對給同一 OM 內有安全庫存缺口的店舖（緊急缺貨優先）。",
    },
    "強制清貨（全 SKU） (轉貨模式)": {
        "short": "🔴 強制清貨（退倉／換季）",
        "accent": "#e11d48",
        "border": "#fda4af",
        "bg_light": "linear-gradient(135deg, #fff1f2 0%, #fef2f2 100%)",
        "bg_active": "linear-gradient(135deg, #f43f5e 0%, #e11d48 100%)",
        "text_dark": "#9f1239",
        "shadow": "rgba(225, 29, 72, 0.24)",
        "purpose": "退倉、換季或轉陳列時，強制清空指定店舖庫存",
        "when": "需要把某間店舖的貨品強制清走（停補貨品全清、常規補貨貨品只保留安全庫存，接收店不必缺貨）",
        "how": "選出要清貨的店舖後，系統會盡量把貨清出至其他有容量的常規店舖（預設同 OM，可改跨 OM）。",
    },
    SMART_TRANSFER_MODE_NAME: {
        "short": "✨ 智能情景調撥（D001 自動分流 · 已引入 AI 協助）",
        "accent": "#9333ea",
        "border": "#d8b4fe",
        "bg_light": "linear-gradient(135deg, #faf5ff 0%, #f3e8ff 100%)",
        "bg_active": "linear-gradient(135deg, #a855f7 0%, #7e22ce 100%)",
        "text_dark": "#6b21a8",
        "shadow": "rgba(147, 51, 234, 0.24)",
        "purpose": "按 D001 有無貨自動分流三大情景（已引入 AI 協助），同步對比「同 OM」與「跨 OM（同 OM 優先）」",
        "when": "想按倉庫 D001 有貨／無貨自動做平均分配或集中銷售（已引入 AI 協助為 D001 無貨 SKU 建議合適情景），並一次比較不跨 OM 與跨 OM（同 OM 優先）的調撥成效",
        "how": "無須手動勾選轉出店，系統按 D001 存量自動切分情景 1（守 Safety 均衡）、情景 2（破 Safety 均衡）及情景 3（集中銷售），並可於步驟三 B 啟用 AI Decision Model 協助判斷 D001 無貨情景（全脫敏，算數與守衛 100% 由本機執行），同步產出兩套方案對照（澳門 HD 限制不跨往香港）。",
    },
}

st.markdown("""
<style>
.transfer-pill-badge {
    display: inline-block;
    padding: 1px 7px;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 700;
    margin: 2px 3px 2px 0;
    vertical-align: middle;
}
.transfer-guide-box {
    border-radius: 12px;
    padding: 0.85rem 1.05rem;
    margin: 0.5rem 0 0.85rem 0;
    border-left: 5px solid #0284c7;
}
.transfer-guide-title {
    font-size: 0.96rem;
    font-weight: 700;
    margin-bottom: 0.35rem;
}
.transfer-guide-row {
    font-size: 0.85rem;
    line-height: 1.55;
    margin: 0.18rem 0;
}
.site-picker-box {
    border-radius: 12px;
    padding: 0.72rem 1rem;
    margin: 0.45rem 0 0.45rem 0;
    min-height: 64px;
    box-sizing: border-box;
    display: flex;
    flex-direction: column;
    justify-content: center;
}
.site-picker-empty {
    background: linear-gradient(135deg, #fff7ed 0%, #fffbeb 100%);
    border: 1.5px solid #fb923c;
}
.site-picker-ready {
    background: linear-gradient(135deg, #ecfdf5 0%, #f0fdf4 100%);
    border: 1.5px solid #34d399;
}
.ssr-om-consult-box {
    background: linear-gradient(135deg, #fff7ed 0%, #fef2f2 100%);
    border: 1.5px solid #fb923c;
    border-left: 6px solid #dc2626;
    border-radius: 12px;
    padding: 0.85rem 1.05rem;
    margin: 0.6rem 0 0.9rem 0;
}
.ssr-om-consult-title {
    font-size: 0.96rem;
    font-weight: 800;
    color: #b91c1c;
    margin-bottom: 0.35rem;
}
.ssr-om-consult-row {
    font-size: 0.87rem;
    line-height: 1.65;
    color: #7c2d12;
}
.ssr-om-consult-foot {
    font-size: 0.8rem;
    color: #9a3412;
    margin-top: 0.35rem;
}
</style>
""", unsafe_allow_html=True)

# 步驟 1 維持固定預設展開（避免執行分析或切換模式後因 expanded 動態翻轉而引致整頁上下跳動）
with st.expander("🎯 步驟 1：選擇分析模式（可點此收合）", expanded=True):
    current_mode = render_mode_picker(
        mode_options,
        _TRANSFER_MODE_THEME,
        default_mode=SMART_TRANSFER_MODE_NAME,
    )

# 3a. 分類維度選項（Safety Stock x NetStock Review／Stock Checking／Safety Stock Review 共用）
_DIMENSION_OPTIONS = {
    "🏬 以 Shop Nature 分類（預設）": "nature",
    "🏷️ 以 RP Type 分類": "rp",
    "🔀 以 Shop Nature＋RP Type 分類": "both",
    "🗺️ 以 OM 分類": "om",
    "🧩 以 Shop Nature＋OM 分類": "nature_om",
    "📈 以銷量分類": "sales",
    "🧮 以銷量＋Shop Nature分類": "sales_nature",
}
_DIMENSION_HELP_COMMON = (
    "決定 Summary／交叉表的分組欄位；非法值自動退回 Shop Nature，不影響任何建議與調貨計算。\n"
    "以 Shop Nature 分類：按 Tourist／Mix／Non Tourist 三組呈現。\n"
    "以 RP Type 分類：按 RF（可補貨）／ND（不可補貨）兩組呈現。\n"
    "以 Shop Nature＋RP Type 分類：按 6 組（如 Tourist-RF、Mix-ND）呈現。\n"
    "以 OM 分類：按來源 OM 欄的不重複值分組呈現（空白自成「空白」組）。\n"
    "以 Shop Nature＋OM 分類：按 Nature×OM 組合（如 Tourist-XXX）呈現。\n"
    "以銷量分類：按銷量帶分組——同 SKU 內按 Sold Qty (P90D) 排名，排名超過 75%＝高銷、"
    "排名在最低 25% 內＝低銷、其餘＝中銷、P90D≤0＝零銷（有銷店舖少於 4 間時不區分高低，全歸中銷）。\n"
    "以銷量＋Shop Nature分類：按 Nature×銷量帶 12 組（如 Tourist-高銷、Mix-低銷）呈現；"
    "銷量帶準則與「以銷量分類」相同，分帶結果隨本次上傳資料的篩選範圍而變。\n"
    "來源缺「OM」欄或全欄空白時，OM 兩個維度退回 Shop Nature 維度。"
)


def _sales_threshold_inputs(prefix: str):
    """銷量存貨分類三條門檻輸入（多模式共用；回傳 缺貨線／積壓線／保底件數）。"""
    st.markdown("**📈 銷量存貨分類門檻**（店舖周轉日數 = Shop Stock Qty (CM) ÷ 月銷 × 30.5）")
    _cols = st.columns(3)
    with _cols[0]:
        _oos = st.number_input(
            "📉 高銷缺貨線 (日)",
            min_value=_HYBRID_SALES_OOS_DAYS_MIN, max_value=_HYBRID_SALES_OOS_DAYS_MAX,
            value=_HYBRID_SALES_OOS_DAYS_DEFAULT, step=1, key=f"{prefix}_sales_oos",
            help="店舖周轉日數低於此值且銷量帶＝高銷 → 「高銷缺貨」。預設 7 日。",
        )
    with _cols[1]:
        _over = st.number_input(
            "📦 低銷積壓線 (日)",
            min_value=_HYBRID_SALES_OVERSTOCK_DAYS_MIN, max_value=_HYBRID_SALES_OVERSTOCK_DAYS_MAX,
            value=_HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT, step=1, key=f"{prefix}_sales_over",
            help="銷量帶＝低銷且店舖周轉日數不少於此值且庫存達保底件數 → 「低銷積壓」（零銷不計周轉，只看保底件數）。預設 30 日。",
        )
    with _cols[2]:
        _minu = st.number_input(
            "🧱 積壓保底件數 (件)",
            min_value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_MIN, max_value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_MAX,
            value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT, step=1, key=f"{prefix}_sales_minu",
            help="低銷／零銷積壓分類要求庫存不少於此件數，避免尾數庫存誤報積壓。預設 2 件。",
        )
    return int(_oos), int(_over), int(_minu)

_OP90DT_MODE = "P90D 0 Sales Review(轉貨模式)"
_NDTR_MODE = "ND SKU with Stock Review(轉貨模式)"
_NDCLR_MODE = "ND 清貨轉貨(同 OM) (轉貨模式)"
_FCLR_MODE = "強制清貨（全 SKU） (轉貨模式)"
_SMART_TR_MODE = SMART_TRANSFER_MODE_NAME
_RAW_CONVERT_MODE = "RAW 明細轉化"
_RAW_CONVERT_NO_VALUE_MODE = "RAW 明細轉化 (不含 Value)"
_RAW_CONVERT_MODES = (_RAW_CONVERT_MODE, _RAW_CONVERT_NO_VALUE_MODE)
_SHOP_SIMPLIFY_MODE = "店舖精簡SKU模式"
_SHOP_SIMPLIFY_SITE_MODE = "店舖精簡SKU模式(指定店舖)"
_SKU_ASSORTMENT_MODE = SKU_ASSORTMENT_MODE_NAME
_GMROI_SAFETY_MODE = GMROI_SAFETY_MODE_NAME
# 指定店舖變體的兩種指定方式：單一店舖（原有）／多店舖群組（合併為同一區域計算）
_SHOP_SIMPLIFY_SITE_SINGLE = "單一店舖"
_SHOP_SIMPLIFY_SITE_GROUP = "多店舖群組（視為同一區域）"


def _render_ssr_om_consult_notice(om_summary) -> None:
    """Safety Stock Review：如結果涉及指定店舖（HB87／HC72／HB41）建議加大 Safety，顯示重點提示。"""
    if om_summary is None or om_summary.empty:
        return
    _rows = []
    for _, _r in om_summary.iterrows():
        _site = html.escape(str(_r.get("Site Code", "")).strip())
        _name = html.escape(str(_r.get("Shop Name", "")).strip())
        _om = html.escape(str(_r.get("OM", "")).strip() or "未提供")
        _skus = int(_r.get("增加 Safety SKU 數", 0) or 0)
        _qty = int(_r.get("Safety Qty Change 合計", 0) or 0)
        _label = f"{_site} {_name}".strip()
        _rows.append(
            f'<div class="ssr-om-consult-row">・<b>{_label}</b>（OM：{_om}）：'
            f'{_skus:,} 個 SKU 建議加大 Safety，合計 <b>+{_qty:,} 件</b></div>'
        )
    st.markdown(
        '<div class="ssr-om-consult-box">'
        '<div class="ssr-om-consult-title">⚠️ 重點提示：以下店舖建議加大 Safety，需要特別留意 — 最好先向相關 OM 查詢</div>'
        + "".join(_rows)
        + f'<div class="ssr-om-consult-foot">此提示只作提醒，不影響建議值計算；{html.escape(SSR_OM_CONSULT_NOTE)}後再提交或執行。</div>'
        '</div>',
        unsafe_allow_html=True,
    )


def _render_transfer_mode_guide(mode_key: str) -> None:
    """在轉貨模式參數區頂部顯示淺白、亮色的模式指引卡，協助無 IT 經驗的 Buyer 快速上手。"""
    _tm = _TRANSFER_MODE_THEME.get(mode_key)
    if not _tm:
        return
    _next_hint = (
        "請設定下方情景與門檻參數（無須手動勾選轉出店），再按底部的藍色「執行報表轉換與分析」按鈕。"
        if mode_key == _SMART_TR_MODE else
        "請依序完成下方步驟（<b>務必先選擇「轉出店舖」</b>），再按底部的藍色「執行報表轉換與分析」按鈕。"
    )
    st.markdown(
        f'<div class="transfer-guide-box" style="background:{_tm["bg_light"]};border:1.5px solid {_tm["border"]};border-left:6px solid {_tm["accent"]};">'
        f'<div class="transfer-guide-title" style="color:{_tm["text_dark"]};">{_tm["short"]} — 操作指引</div>'
        f'<div class="transfer-guide-row"><b>📌 適合情況：</b>{_tm["when"]}</div>'
        f'<div class="transfer-guide-row"><b>⚙️ 運作方式：</b>{_tm["how"]}</div>'
        f'<div class="transfer-guide-row"><b>👉 下一步：</b>{_next_hint}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def _render_site_picker_callout(
    _cand,
    *,
    prefix: str,
    step_title: str,
    plain_desc: str,
    tech_detail: str,
    select_label: str,
    help_text: str,
    expander_label: str,
):
    """4 款轉貨模式共用的顯眼選店元件：含狀態提示、全選／清空捷徑、簡潔說明與技術規則摺疊。"""
    st.markdown(f"#### {step_title}")
    _label_to_site = {}
    for _site, _name in zip(_cand["Site Code"], _cand["Shop Name"]):
        _label_to_site[f"{_site}｜{_name}" if _name else str(_site)] = _site
    _all_labels = list(_label_to_site.keys())

    _prev = st.session_state.get(f"{prefix}sites", [])
    _valid = [x for x in _prev if x in _label_to_site]
    if _valid != _prev:
        st.session_state[f"{prefix}sites"] = _valid

    _is_empty = (len(_valid) == 0)
    _box_cls = "site-picker-empty" if _is_empty else "site-picker-ready"
    _border_col = "#f97316" if _is_empty else "#10b981"
    _bg_col = "#fffaf0" if _is_empty else "#f0fdf4"

    # 為此 multiselect 加上動態外框色，未選時以醒目橙紅框提醒，已選時轉為綠色
    st.markdown(
        f"""<style>
        .st-key-{prefix}sites div[data-baseweb="select"] > div {{
            border: 2px solid {_border_col} !important;
            background-color: {_bg_col} !important;
            border-radius: 10px !important;
        }}
        </style>""",
        unsafe_allow_html=True,
    )

    _qty_col = next((c for c in ("可轉出庫存 (件)", "可轉出 (件)") if c in _cand.columns), None)
    if _is_empty:
        st.markdown(
            f'<div class="site-picker-box {_box_cls}">'
            f'<b style="color:#c2410c;font-size:0.95rem;">⚠️ 【必填步驟】請先在下方選擇至少 1 間「轉出店舖」</b><br>'
            f'<span style="color:#431407;font-size:0.84rem;">{plain_desc}（未選擇前，下方的「執行報表轉換與分析」按鈕會暫時鎖定。）</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
    else:
        _sel_sites = {_label_to_site[x] for x in _valid}
        _qty_msg = ""
        if _qty_col:
            _est_qty = int(_cand.loc[_cand["Site Code"].isin(_sel_sites), _qty_col].sum())
            _qty_msg = f"，預計可轉出約 <b>{_est_qty:,}</b> 件"
        st.markdown(
            f'<div class="site-picker-box {_box_cls}">'
            f'<b style="color:#065f46;font-size:0.95rem;">✅ 已選擇 {len(_valid):,} 間轉出店舖{_qty_msg}</b><br>'
            f'<span style="color:#064e3b;font-size:0.84rem;">{plain_desc}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )

    def _select_all_cb(_k=f"{prefix}sites", _opts=_all_labels):
        st.session_state[_k] = list(_opts)

    def _clear_all_cb(_k=f"{prefix}sites"):
        st.session_state[_k] = []

    _btn_c1, _btn_c2, _btn_c3 = st.columns([1.75, 1.05, 2.2], vertical_alignment="center")
    with _btn_c1:
        st.button(
            f"☑️ 全選全部候選店舖（{len(_all_labels):,} 間）",
            key=f"{prefix}btn_select_all",
            on_click=_select_all_cb,
            disabled=(len(_valid) == len(_all_labels)),
            use_container_width=True,
        )
    with _btn_c2:
        st.button(
            "🗑️ 清空已選",
            key=f"{prefix}btn_clear_all",
            on_click=_clear_all_cb,
            disabled=_is_empty,
            use_container_width=True,
        )
    with _btn_c3:
        st.caption("💡 提示：可直接在下方輸入店舖編號或名稱搜尋，或按左側「全選」。")

    _picked = st.multiselect(
        select_label,
        options=_all_labels,
        key=f"{prefix}sites",
        placeholder="👆 請點此選擇要轉出貨品的店舖（可輸入店號或店名搜尋）",
        help=help_text,
    )

    with st.expander(f"{expander_label}（共 {len(_cand):,} 間，可點此查看各店可轉出件數）", expanded=False):
        st.dataframe(_cand, width='stretch', hide_index=True)
    with st.expander("📖 查看詳細篩選與配對規則（供核對用）", expanded=False):
        st.caption(tech_detail)
    return [_label_to_site[x] for x in _picked]


def _transfer_site_selector(df_input, shop_natures, *, prefix, nd_mode):
    """轉貨模式步驟一：列出候選轉出店舖（P90D：0 Sales 且有庫存／ND：RP Type＝ND 且有庫存），
    由使用者勾選指定轉出店舖；回傳已選 Site Code。"""
    _natures_key = tuple(shop_natures) if shop_natures is not None else None
    _builder = build_nd_transfer_candidates if nd_mode else build_transfer_candidates
    if st.session_state[f"{prefix}candidates"] is None or st.session_state[f"{prefix}candidates_key"] != _natures_key:
        st.session_state[f"{prefix}candidates"] = _builder(df_input, shop_natures=shop_natures)
        st.session_state[f"{prefix}mch_breakdown"] = _transfer_mch_breakdown(df_input, shop_natures, nd_mode=nd_mode)
        st.session_state[f"{prefix}candidates_key"] = _natures_key
    _cand = st.session_state[f"{prefix}candidates"]
    if nd_mode:
        _step_title = "🚚 步驟一：選擇「要轉出停補貨品 (ND)」的店舖（必填）"
        _empty_msg = "⚠️ 讀取後沒有符合「RP Type＝ND 且有庫存」的店舖，無法轉貨。"
        _help = "未選取轉出店舖前不能執行。候選店舖的 ND SKU 數與可轉出庫存可於下方一覽查看。"
        _plain = f"共有 {len(_cand):,} 間店舖有已停補 (ND) 的庫存。選出店舖後，系統會自動把這些餘貨派給全線有銷量的常規 (RF) 店舖。" if _cand is not None else ""
        _tech = (
            "已選店舖只計入其 RP Type＝ND 且有庫存的列（不看銷售記錄），轉出數量為全數，不分 OM 群組；"
            "「有銷售 ND SKU 數」大於 0 表示該店仍錄得銷售的 ND 列會照轉（轉貨單附轉出店銷量供核對）；"
            "接收店由系統自動判定（同 SKU、非轉出店舖、RP Type＝RF 且有銷售記錄）。"
        )
    else:
        _step_title = "🚚 步驟一：選擇「要轉出 90 日零銷貨品」的店舖（必填）"
        _empty_msg = "⚠️ 讀取後沒有符合「90 日零銷且有庫存」的店舖，無法轉貨。"
        _help = "未選取轉出店舖前不能執行。候選店舖的 0 Sales SKU 數與可轉出庫存可於下方一覽查看。"
        _plain = f"共有 {len(_cand):,} 間店舖有 90 日完全無賣出的積壓貨品。選出店舖後，系統會自動把貨品派給全線賣得最好的其他店舖。" if _cand is not None else ""
        _tech = (
            "已選店舖只計入其 Sold Qty (P90D) ≤ 0 且有庫存的列，轉出數量為全數，不分 OM 群組；"
            "Shop Stock Qty (LM)／(LLM) 欄存在時另須大於 0（90 日有貨準則：M-2／M-1 無貨＝期間剛調入／派貨，不算真坐貨）、"
            "Launch Date 欄存在時排除 90 天內新品；接收店由系統自動判定（同 SKU、非轉出店舖、有銷售記錄；"
            "RP Type 欄存在時排除 ND 店）。"
        )
    if _cand is None or _cand.empty:
        st.markdown(f"#### {_step_title}")
        st.warning(_empty_msg)
        return []
    return _render_site_picker_callout(
        _cand,
        prefix=prefix,
        step_title=_step_title,
        plain_desc=_plain,
        tech_detail=_tech,
        select_label="🏪 選擇轉出店舖（Site Code｜Shop Name，可輸入篩選）",
        help_text=_help,
        expander_label="📋 候選轉出店舖一覽",
    )


def _nd_clear_site_selector(df_input, shop_natures, scope, *, prefix,
                            include_rf: bool = False, use_total_stock: bool = True,
                            exclude_source_natures=None):
    """ND 清貨轉貨步驟二：列出候選轉出店舖（RP Type＝ND 且有庫存；只清無銷量時另限 0 Sales；
    啟用 RF 來源時另列 RF 過剩的店舖），由使用者勾選指定轉出店舖；回傳已選 Site Code。

    ``exclude_source_natures``（A4）＝不作來源的 Shop Nature，該 Nature 的列不計入候選清單。
    """
    _excl = tuple(sorted(str(n) for n in (exclude_source_natures or [])))
    _key = ((tuple(shop_natures) if shop_natures is not None else None), str(scope),
            bool(include_rf), _excl)
    if st.session_state[f"{prefix}candidates"] is None or st.session_state[f"{prefix}candidates_key"] != _key:
        st.session_state[f"{prefix}candidates"] = build_nd_clear_candidates(
            df_input, shop_natures=shop_natures, scope=scope,
            include_rf=include_rf, use_total_stock=use_total_stock,
            exclude_source_natures=list(_excl) or None,
        )
        st.session_state[f"{prefix}mch_breakdown"] = _transfer_mch_breakdown(df_input, shop_natures, nd_mode=True)
        st.session_state[f"{prefix}candidates_key"] = _key
    _cand = st.session_state[f"{prefix}candidates"]
    _step_title = "🏪 步驟二：選擇「要清出停補貨品 (ND)」的店舖（必填）"
    if _cand is None or _cand.empty:
        st.markdown(f"#### {_step_title}")
        if scope == "zero":
            st.warning(
                "⚠️ 讀取後沒有符合「停補 (ND)、90 日零銷且有庫存」的店舖，無法轉貨；"
                "如要連有銷量的 ND 貨品一併清走，請把上方清貨範圍改為「全部 ND」。"
            )
        else:
            st.warning("⚠️ 讀取後沒有符合「停補 (ND) 且有庫存」的店舖，無法轉貨。")
        return []
    _plain = (
        f"共有 {len(_cand):,} 間店舖有可轉出的貨品。選出店舖後，系統只會把貨品配對給「同一個 OM」內正在缺貨的常規店舖。"
    )
    _tech = (
        "已選店舖只計入其 ND 且有庫存的列，轉出數量為全數；"
        "只配同一個 OM 的 RF 缺貨店，接收量按該店 Safety Stock 缺口決定（緊急缺貨優先、潛在缺貨其次）。"
        + ("「RF 過剩 SKU 數」大於 0 的店舖為 RF 來源（按過剩規則只出超過 Safety 的上限部分）。" if include_rf else "")
        + "「無銷量 ND SKU 數」與「有銷量 ND SKU 數」可核對清貨範圍。"
    )
    return _render_site_picker_callout(
        _cand,
        prefix=prefix,
        step_title=_step_title,
        plain_desc=_plain,
        tech_detail=_tech,
        select_label="🏪 選擇轉出店舖（Site Code｜Shop Name，可輸入篩選）",
        help_text="未選取轉出店舖前不能執行。候選店舖的 ND SKU 數（含無銷量與有銷量）與可轉出庫存可於下方一覽查看。",
        expander_label="📋 候選轉出店舖一覽",
    )


def _force_clear_site_selector(df_input, shop_natures, *, prefix):
    """強制清貨步驟二：列出所有有庫存的店舖（不分 RP Type），由使用者勾選；回傳已選 Site Code。"""
    _key = (tuple(shop_natures) if shop_natures is not None else None,)
    if st.session_state[f"{prefix}candidates"] is None or st.session_state[f"{prefix}candidates_key"] != _key:
        st.session_state[f"{prefix}candidates"] = build_force_clear_candidates(
            df_input, shop_natures=shop_natures,
        )
        st.session_state[f"{prefix}mch_breakdown"] = _transfer_mch_breakdown(df_input, shop_natures, nd_mode=True)
        st.session_state[f"{prefix}candidates_key"] = _key
    _cand = st.session_state[f"{prefix}candidates"]
    _step_title = "🏪 步驟二：選擇「要強制清貨」的店舖（必填，不限 RP Type）"
    if _cand is None or _cand.empty:
        st.markdown(f"#### {_step_title}")
        st.warning(
            "⚠️ 讀取後沒有任何有庫存的店舖，無法清貨；請確認 Shop Stock Qty (CM) 是否有值，"
            "或側邊欄的 Shop Nature 篩選是否過窄。"
        )
        return []
    _plain = (
        f"共有 {len(_cand):,} 間店舖有可清貨的庫存。選出店舖後，停補貨品 (ND) 會全數清出，常規貨品 (RF) 只保留安全庫存。"
    )
    _tech = (
        "已選店舖的 ND 列全數清出（不看銷量），RF 列只出「Shop Stock Qty (CM) − Safety Stock」以上部分；"
        "接收店不必有缺口，只受上限 max(Safety Stock × 2, 3) 件限制。"
    )
    return _render_site_picker_callout(
        _cand,
        prefix=prefix,
        step_title=_step_title,
        plain_desc=_plain,
        tech_detail=_tech,
        select_label="🏪 選擇清貨店舖（Site Code｜Shop Name，可輸入篩選）",
        help_text="未選取店舖前不能執行。候選清單的 RP Type 顯示該店是 ND、RF 或混合；"
                  "「可轉出 (件)」為該店可清出的件數合計（RF 已扣 Safety）。",
        expander_label="📋 候選清貨店舖一覽",
    )


def _transfer_mch_filter(df_input, shop_natures, *, prefix, step_label="步驟二"):
    """轉貨模式執行前的 MCH1 篩選（預設全部包含）；回傳 mch1_filter。"""
    _blank = "__BLANK__"
    _blank_label = "（空白）"
    if "Adj. MCH1" not in df_input.columns:
        st.caption("ℹ️ 來源檔沒有「Adj. MCH1」欄位，品類篩選自動略過。")
        return None
    _natures_key = tuple(shop_natures) if shop_natures is not None else None
    if st.session_state[f"{prefix}mch_options"] is None or st.session_state[f"{prefix}mch_key"] != _natures_key:
        st.session_state[f"{prefix}mch_options"] = build_mch_options(df_input, shop_natures=shop_natures)
        st.session_state[f"{prefix}mch_key"] = _natures_key
    _mch1_opts = st.session_state[f"{prefix}mch_options"] or []
    if not _mch1_opts:
        st.caption("ℹ️ 沒有可用的 MCH 分類，品類篩選自動略過。")
        return None
    st.markdown(f"#### 🏷️ {step_label}：篩選商品分類（預設全部包含，一般無須更改）")
    st.caption("預設已包含所有商品分類；如只想轉出個別大類，可把不需要的分類按「×」移除。")

    def _label(v):
        return _blank_label if v == _blank else str(v)

    _opts = [_label(v) for v in _mch1_opts]
    _picked = st.multiselect(
        "🏷️ 包含的 Adj. MCH1 分類",
        options=_opts,
        default=_opts,
        key=f"{prefix}mch1",
        help="預設全部包含。移除任何分類即為「排除該分類」；被排除的分類不會轉出，亦不會作為接收店。",
    )
    _sel = {v for v in _mch1_opts if _label(v) in _picked}
    if _sel == set(_mch1_opts):
        st.caption("目前包含全部 Adj. MCH1 分類（未排除任何分類）。")
        mch1_filter = None
    else:
        st.caption(f"⚠️ 目前篩選 → Adj. MCH1：{', '.join(_label(v) for v in sorted(_sel)) or '（無）'}。")
        mch1_filter = list(_sel) or ["__NO_MATCH__"]
    with st.expander("📊 按 Adj. MCH1 的可轉出列分佈（供選擇篩選參考）", expanded=False):
        _stats = st.session_state.get(f"{prefix}mch_breakdown")
        if _stats is None or _stats.empty:
            st.info("無符合資料（或本模式無須預先選擇轉出店舖）")
        else:
            st.dataframe(_stats, width='stretch', hide_index=True)
    return mch1_filter


def _ndtr_target_out_selector(df_input, sites, shop_natures, mch1_filter, *, prefix="ndtr_"):
    """ND 轉貨步驟五：目標轉走件數（可選；預設全數轉走）。

    方法一：上載清單（.xlsx／.xls／.csv，欄位 SKU、目標轉走件數，Site Code 選填）優先；
    方法二：直接在自動帶入的表格修改「目標轉走件數」（預設＝現有庫存）。
    回傳 ``(target_df, upload_invalid)``：``target_df`` 為 canonical DataFrame（Site Code、SKU、目標轉走件數）
    或 None（未指定）；``upload_invalid`` 為 True 代表已上載檔案但讀取失敗或沒有有效目標列。
    """
    _src_cols = ["Site Code", "SKU", "目標轉走件數"]
    st.markdown("#### 🎯 步驟五：目標轉走件數（可選，預設全數轉走）")
    st.caption(
        "如只想轉走部分庫存（例如 SKU 現有 10 件、只轉走 4 件），可在此指定「目標轉走件數」；"
        "未設定的 SKU 照舊全數轉走（Shop Stock Qty (CM)）。目標 0＝不轉走該 SKU；"
        "目標高於現有庫存會以現有庫存為上限；未轉走部分保留於原店舖。"
    )
    if not sites:
        st.caption("ℹ️ 請先於步驟一選擇轉出店舖，系統會按已選店舖的 ND 庫存列出可設定目標的 SKU。")
        return None, False

    with st.expander("🎯 設定目標轉走件數（可選；不設定＝全數轉走）", expanded=False):
        _upload = st.file_uploader(
            "📄 上載目標清單（.xlsx／.xls／.csv，選填）",
            type=["xlsx", "xls", "csv"],
            key=f"{prefix}target_file",
            help="欄位：SKU（必要）、目標轉走件數（必要；亦接受 CONFIRMED／確認件數／目標轉出件數）；"
                 "Site Code（選填；亦接受 LOCATION／店舖／Shop Code／Store 欄名；填寫＝只限該店該 SKU，"
                 "留空＝已選轉出店舖合計）。如只填 SKU 而該 SKU 分佈於多間已選店舖，"
                 "會按各店可轉出庫存比例分配至各店。",
        )
        _uploaded_df = None
        if _upload is not None:
            try:
                _uploaded_df, _target_warns = parse_target_out_file(_upload.getvalue(), _upload.name)
            except Exception as _target_err:
                st.error(f"❌ 目標清單讀取失敗：{_target_err}")
                return None, True
            for _w in _target_warns:
                st.warning(_w)
            if _uploaded_df is None or _uploaded_df.empty:
                st.caption("⚠️ 上載清單沒有可用的目標列；請修正後重新上載，或移除檔案改用下方表格。")
                return None, True
            _n_site_rows = int((_uploaded_df["Site Code"].astype(str).str.strip() != "").sum())
            st.caption(
                f"已讀取 **{len(_uploaded_df):,} 項目標**（涉及 **{_uploaded_df['SKU'].nunique():,} 個 SKU**；"
                f"其中 {_n_site_rows:,} 項指定個別店舖、{len(_uploaded_df) - _n_site_rows:,} 項為已選店舖合計），"
                f"目標合計 **{int(_uploaded_df['目標轉走件數'].sum()):,} 件**。"
            )
            st.dataframe(_uploaded_df.head(20), hide_index=True, width="stretch")
            if len(_uploaded_df) > 20:
                st.caption(f"（只預覽前 20 列，實際讀取 {len(_uploaded_df):,} 列）")
            st.caption("已上載目標清單：以清單為準，下方表格不再顯示；如要改用表格修改，請先移除上載檔案。")
            return _uploaded_df, False

        st.markdown("**或直接在下方修改「目標轉走件數」（預設＝現有庫存，即全數轉走）**")
        _gran_options = {
            "按 SKU（已選轉出店舖合計）": False,
            "按店舖 × SKU（逐店指定）": True,
        }
        _gran = st.radio(
            "指定方式",
            options=list(_gran_options),
            index=0,
            horizontal=True,
            key=f"{prefix}target_granularity",
            help="「按 SKU」：每個 SKU 只填一個目標件數（已選轉出店舖合計），系統按各店庫存比例分配至各店；"
                 "「按店舖 × SKU」：逐間店逐個 SKU 指定轉走件數。",
        )
        _by_site = _gran_options[_gran]
        _tpl_key = (
            str(st.session_state.get("last_uploaded_key")),
            len(df_input),
            tuple(sorted(str(x) for x in sites)),
            tuple(str(x) for x in (shop_natures or ())),
            tuple(str(x) for x in (mch1_filter or ())),
            bool(_by_site),
        )
        _tpl_cache_key = f"{prefix}target_tpl_key"
        if st.session_state.get(_tpl_cache_key) != _tpl_key:
            st.session_state[f"{prefix}target_tpl"] = build_nd_transfer_target_rows(
                df_input, list(sites), shop_natures=shop_natures,
                mch1_filter=mch1_filter, by_site=_by_site,
            )
            st.session_state[_tpl_cache_key] = _tpl_key
        _tpl = st.session_state.get(f"{prefix}target_tpl")
        if _tpl is None or _tpl.empty:
            st.info("已選店舖（按目前 Shop Nature／MCH 篩選）沒有符合條件的 ND 有庫存列，無須設定目標轉走件數。")
            return None, False
        if len(_tpl) > 1000:
            st.warning(
                f"共 {len(_tpl):,} 列，表格較大，載入與編輯會較慢；建議改用上方的清單上載方式。"
            )
        _sig = hashlib.md5(repr(_tpl_key).encode("utf-8")).hexdigest()[:10]
        _edited = st.data_editor(
            _tpl,
            hide_index=True,
            width="stretch",
            height=420,
            key=f"{prefix}target_editor_{'site' if _by_site else 'sku'}_{_sig}",
            disabled=[c for c in _tpl.columns if c != "目標轉走件數"],
            column_config={
                "現有庫存 (件)": st.column_config.NumberColumn(
                    "現有庫存 (件)", format="%d", width="small",
                    help="已選轉出店舖中該 SKU 的 RP Type＝ND 庫存（Shop Stock Qty (CM)）；只作對照，不可修改",
                ),
                "目標轉走件數": st.column_config.NumberColumn(
                    "目標轉走件數", min_value=0, step=1, format="%d", width="medium",
                    help="想轉走的件數（預設＝現有庫存，即全數轉走）；改細即只轉走指定件數；填 0 即不轉走",
                ),
            },
        )
        if _edited is None or _edited.empty:
            return None, False
        _edited = _edited.reset_index(drop=True)
        _orig = pd.to_numeric(_edited["現有庫存 (件)"], errors="coerce").fillna(0).round().astype(int)
        _target_num = pd.to_numeric(_edited["目標轉走件數"], errors="coerce")
        _blank_mask = _target_num.isna()
        _target_int = _target_num.fillna(_orig).round().astype(int)
        _changed_mask = (~_blank_mask) & (_target_int != _orig)
        if not bool(_changed_mask.any()):
            st.caption("目前未修改任何列 → 全部 SKU 照舊全數轉走（無須設定）。")
            return None, False
        _changed = _edited[_changed_mask].copy()
        _changed_targets = _target_int[_changed_mask].clip(lower=0)
        _neg_n = int((_target_int[_changed_mask] < 0).sum())
        if _neg_n:
            st.caption(f"⚠️ 有 {_neg_n:,} 列目標轉走件數為負數，已視為 0（不轉走）。")
        _over_n = int((_changed_targets > _orig[_changed_mask]).sum())
        if _over_n:
            st.caption(f"⚠️ 有 {_over_n:,} 列目標轉走件數高於現有庫存，執行時會以現有庫存為上限。")
        _rows = []
        for _i, (_idx, _rec) in enumerate(_changed.iterrows()):
            _qty = int(_changed_targets.iloc[_i])
            _rows.append({
                "Site Code": str(_rec["轉出 Site Code"]).strip() if _by_site else "",
                "SKU": str(_rec["SKU"]).strip(),
                "目標轉走件數": _qty,
            })
        _out = pd.DataFrame(_rows, columns=_src_cols)
        _orig_sum = int(_orig[_changed_mask].sum())
        _tgt_sum = int(_out["目標轉走件數"].sum())
        if _tgt_sum <= _orig_sum:
            _diff_txt = f"少轉 {_orig_sum - _tgt_sum:,} 件"
        else:
            _diff_txt = f"目標較原庫存多 {_tgt_sum - _orig_sum:,} 件（會以庫存為上限）"
        st.caption(
            f"✅ 已指定 **{len(_out):,} 項**目標轉走件數（原庫存 {_orig_sum:,} 件 → 目標轉走 {_tgt_sum:,} 件，"
            f"{_diff_txt}）；未修改的列照舊全數轉走。"
        )
        return _out, False


def _transfer_mch_breakdown(df_input, shop_natures, *, nd_mode):
    """候選轉出店舖可轉出列按 Adj. MCH1 的分佈（供篩選參考）。

    委由 modes.transfer_p90d.build_mch_breakdown 計算，與候選清單、執行轉換共用
    同一準則（P90D 模式含 90 日有貨準則與新品除外），確保各步驟數字一致。
    """
    return build_mch_breakdown(df_input, shop_natures=shop_natures, nd_mode=nd_mode)


# 轉貨模式兩變體的顯示設定（結果儀表板共用同一渲染器）
_TRANSFER_MODES = {
    _OP90DT_MODE: {
        "prefix": "op90dt_",
        "widget_key": "op90dt",
        "title": "🚚 P90D 0 Sales 轉貨分析摘要",
        "top_prefix": "I14 P90D 0 Sales Review(轉貨模式)",
        "bottom_label": "📥 下載 P90D 0 Sales 轉貨報表 (.xlsx)",
        "file_prefix": "I14 P90D 0 Sales Review(轉貨模式)",
        "cards": [
            ("轉出店舖數", "out_sites", "已選且有 0 Sales 有庫存列的店舖", "#ef4444"),
            ("轉出 SKU 數", "out_skus", "轉出庫存的 SKU（已刪除重複）", "#f59e0b"),
            ("轉出總量（件）", "out_qty", "0 Sales 有庫存列的 Shop Stock Qty (CM) 全數合計", "#3b82f6"),
            ("已分配總量（件）", "alloc_qty", "全數分配予同 SKU 的接收店舖", "#10b981"),
            ("接收店舖數", "in_sites", "同 SKU 有銷售記錄（Sold Qty (P90D) > 0）且獲分配的店舖", "#8b5cf6"),
            ("轉貨行數", "plan_lines", "轉出店 → 接收店 的配對行數（見轉貨單）", "#06b6d4"),
            ("未分配 SKU 數", "unalloc_skus", "同 SKU 無接收店舖，未能轉出", "#f97316"),
            ("未分配量（件）", "unalloc_qty", "保留於原店舖", "#6b7280"),
        ],
    },
    _NDTR_MODE: {
        "prefix": "ndtr_",
        "widget_key": "ndtr",
        "title": "🚚 ND SKU with Stock 轉貨分析摘要",
        "top_prefix": "I14 ND SKU with Stock Review(轉貨模式)",
        "bottom_label": "📥 下載 ND SKU 轉貨報表 (.xlsx)",
        "file_prefix": "I14 ND SKU with Stock Review(轉貨模式)",
        "cards": [
            ("轉出店舖數", "out_sites", "已選且有 ND 有庫存列的店舖", "#ef4444"),
            ("轉出 SKU 數", "out_skus", "轉出庫存的 SKU（已刪除重複）", "#f59e0b"),
            ("轉出總量（件）", "out_qty", "ND 有庫存列轉出件數合計（預設全數，可設目標轉走件數）", "#3b82f6"),
            ("已分配總量（件）", "alloc_qty", "全數分配予同 SKU 的接收店舖", "#10b981"),
            ("接收店舖數", "in_sites", "同 SKU 的 RF 店舖（Sold Qty (P90D) > 0）且獲分配", "#8b5cf6"),
            ("轉貨行數", "plan_lines", "轉出店 → 接收店 的配對行數（見轉貨單）", "#06b6d4"),
            ("未分配 SKU 數", "unalloc_skus", "同 SKU 無接收店舖，未能轉出", "#f97316"),
            ("未分配量（件）", "unalloc_qty", "保留於原店舖", "#6b7280"),
        ],
    },
    _FCLR_MODE: {
        "prefix": "fclr_",
        "widget_key": "fclr",
        "title": "🧹 強制清貨（全 SKU）分析摘要",
        "top_prefix": "I14 強制清貨(全SKU)",
        "bottom_label": "📥 下載強制清貨報表 (.xlsx)",
        "file_prefix": "I14 強制清貨(全SKU)",
        "cards": [
            ("轉出店舖數", "out_sites", "已選且有可清貨列的店舖", "#ef4444"),
            ("轉出 SKU 數", "out_skus", "清出庫存的 SKU（已刪除重複）", "#f59e0b"),
            ("轉出總量（件）", "out_qty", "ND 全數 ＋ RF 高於 Safety 的合計", "#3b82f6"),
            ("已分配總量（件）", "alloc_qty", "按接收上限 max(Safety × 2, 3) 分配", "#10b981"),
            ("接收店舖數", "in_sites", "獲分配的 RF 店舖", "#8b5cf6"),
            ("轉貨行數", "plan_lines", "轉出店 → 接收店 的配對行數（見轉貨單）", "#06b6d4"),
            ("未分配 SKU 數", "unalloc_skus", "沒有可接收店舖或容量已滿", "#f97316"),
            ("未分配量（件）", "unalloc_qty", "保留於原店舖", "#6b7280"),
        ],
    },
    _NDCLR_MODE: {
        "prefix": "ndclr_",
        "widget_key": "ndclr",
        "title": "🚚 ND 清貨轉貨（同 OM）分析摘要",
        "top_prefix": "I14 ND 清貨轉貨(同OM)",
        "bottom_label": "📥 下載 ND 清貨轉貨報表 (.xlsx)",
        "file_prefix": "I14 ND 清貨轉貨(同OM)",
        "cards": [
            ("轉出店舖數", "out_sites", "已選且有可轉出 ND 有庫存列的店舖", "#ef4444"),
            ("轉出 SKU 數", "out_skus", "轉出庫存的 SKU（已刪除重複）", "#f59e0b"),
            ("轉出總量（件）", "out_qty", "ND 有庫存列的 Shop Stock Qty (CM) 合計", "#3b82f6"),
            ("已分配總量（件）", "alloc_qty", "配給同 OM 的 RF 缺貨店", "#10b981"),
            ("接收店舖數", "in_sites", "同 OM 的 RF 缺貨店且獲分配", "#8b5cf6"),
            ("轉貨行數", "plan_lines", "轉出店 → 接收店 的配對行數（見轉貨單）", "#06b6d4"),
            ("未分配 SKU 數", "unalloc_skus", "同 OM 無缺貨店或缺口已滿，未能轉出", "#f97316"),
            ("未分配量（件）", "unalloc_qty", "保留於原店舖", "#6b7280"),
        ],
    },
}


def _render_transfer_results(mode_key: str) -> None:
    """轉貨模式（P90D 0 Sales／ND SKU with Stock／ND 清貨轉貨）共用的結果儀表板：摘要卡、五個分頁與下載。"""
    _cfg = _TRANSFER_MODES[mode_key]
    _prefix = _cfg["prefix"]
    _plan_df = st.session_state[f"{_prefix}plan_df"]
    _out_df = st.session_state[f"{_prefix}out_shop_df"]
    _in_df = st.session_state[f"{_prefix}in_shop_df"]
    _sku_df = st.session_state[f"{_prefix}sku_df"]
    _mch_df = st.session_state[f"{_prefix}mch_df"]
    _stats = st.session_state[f"{_prefix}stats"] or {}
    _excel_data = st.session_state[f"{_prefix}excel_data"]

    def _card(title, value, desc, color):
        _c_hex = harmonize_metric_color(color)
        st.markdown(f"""
        <div class="metric-card" style="border-left-color: {_c_hex};">
            <div class="metric-title">{title}</div>
            <div class="metric-value" style="color: {_c_hex};">{value}</div>
            <div class="metric-desc">{desc}</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown(f'<div class="section-banner"><h3>{_cfg["title"]}</h3></div>', unsafe_allow_html=True)

    # 組合本次套用參數晶片（取代多行散落 caption）
    _tr_chips = []
    if mode_key in (_NDTR_MODE, _OP90DT_MODE):
        _tr_chips.append(f"接收店上限：{receiver_limit_label(_stats.get('receiver_limit'))}")
    if mode_key == _NDTR_MODE:
        if _stats.get("target_out_enabled"):
            _tr_chips.append(
                f"目標轉走：{int(_stats.get('target_out_instructions', 0)):,} 項"
                f"（少轉 {int(_stats.get('target_out_reduced', 0)):,} 件）"
            )
        else:
            _tr_chips.append("目標轉走：未指定（全數轉走）")
    if mode_key == _FCLR_MODE:
        _tr_chips.append(f"配對範圍：{force_scope_label(_stats.get('match_scope'))}")
        _tr_chips.append("缺口判定：總庫存（含在途）" if _stats.get("use_total_stock") else "缺口判定：淨庫存")
        _tr_chips.append(f"ND {int(_stats.get('nd_out_qty', 0)):,} 件 · RF {int(_stats.get('rf_out_qty', 0)):,} 件")
        if _stats.get("sku_list_size"):
            _tr_chips.append(f"指定 SKU：{int(_stats.get('sku_list_size', 0)):,} 款")
    if mode_key == _NDCLR_MODE:
        _tr_chips.append(f"清貨範圍：{clear_scope_label(_stats.get('scope'))}")
        _tr_chips.append("缺貨判定：總庫存（含在途）" if _stats.get("use_total_stock") else "缺貨判定：淨庫存")
        if _stats.get("allow_rf_source"):
            _tr_chips.append(f"含 RF 過剩來源（{int(_stats.get('rf_out_qty', 0)):,} 件）")
        if _stats.get("merge_lines"):
            _tr_chips.append("含「合併轉貨單」")
        _tr_chips.append("優先：Tourist→Mix→NT" if _stats.get("receiver_priority") else "優先：按 P90D 銷量")
    if _stats.get("receiver_cap"):
        _tr_chips.append("接收封頂：補到 14 日")

    render_result_context_bar(
        mode_name=mode_key,
        file_name=st.session_state.get("_ui_file_name"),
        valid_rows=st.session_state.get("_ui_valid_rows"),
        param_chips=_tr_chips,
        blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
    )
    _top_download_button(_excel_data, _cfg["top_prefix"], f"dl_top_{_cfg['widget_key']}")

    # 精細規則補充摺疊保留，確保資訊零遺漏
    with st.expander("📋 檢視本次轉貨參數細項", expanded=False):
        if mode_key in (_NDTR_MODE, _OP90DT_MODE):
            st.caption(f"🎯 每個 SKU 接收店舖：{receiver_limit_label(_stats.get('receiver_limit'))}。")
        if mode_key == _NDTR_MODE:
            if _stats.get("target_out_enabled"):
                _t_before = int(_stats.get("target_out_before_qty", 0))
                _t_reduced = int(_stats.get("target_out_reduced", 0))
                st.caption(
                    f"🎯 目標轉走件數：已指定 {int(_stats.get('target_out_instructions', 0)):,} 項；"
                    f"轉出總量由 {_t_before:,} 件調整為 {_t_before - _t_reduced:,} 件"
                    f"（少轉 {_t_reduced:,} 件），未轉走部分保留於原店舖。"
                )
            else:
                st.caption("🎯 目標轉走件數：未指定（全部 ND 有庫存列全數轉走）。")
        if mode_key == _FCLR_MODE:
            st.caption(f"🗂️ 配對範圍：{force_scope_label(_stats.get('match_scope'))}。")
            st.caption(f"📦 接收上限：{force_capacity_label()}。")
            st.caption(
                "📦 缺口判定：總庫存（淨 + 在途 PO／Pending Receive）。"
                if _stats.get("use_total_stock") else
                "📦 缺口判定：淨庫存（Shop Stock Qty (CM)）。"
            )
        if mode_key == _NDCLR_MODE:
            st.caption(f"🎯 清貨範圍：{clear_scope_label(_stats.get('scope'))}。")
            st.caption(
                "🎯 每個來源的接收店數："
                f"{clear_receiver_cap_label(_stats.get('receiver_limit'), _stats.get('receiver_mult'), _stats.get('receiver_floor'))}。"
            )
            _ndclr_excl = list(_stats.get("exclude_source_natures") or [])
            st.caption(
                "🚫 不作來源的 Shop Nature：" + "、".join(_ndclr_excl) + "（仍可接收）。"
                if _ndclr_excl else
                "🚫 不作來源的 Shop Nature：無（所有 Nature 均可作來源）。"
            )
        if _stats.get("receiver_cap"):
            st.caption("📦 接收量上限：接收店按「補到 14 日」需求封頂（Sold Qty (P90D) ÷ 90 × 14 − 調前庫存，最低 0）；超出部分保留於原店舖。")

    # 分層 KPI：突出 4 個核心轉貨數量指標，其餘覆蓋統計收為緊湊單列
    _card_map = {k: (t, d, c) for (t, k, d, c) in _cfg["cards"]}
    _primary_keys = ["out_qty", "alloc_qty", "unalloc_qty", "plan_lines"]
    _p_cols = st.columns(4)
    for _col, _pk in zip(_p_cols, _primary_keys):
        _t, _d, _c = _card_map[_pk]
        with _col:
            _card(_t, f"{int(_stats.get(_pk, 0)):,}", _d, _c)

    render_secondary_stats_strip([
        ("🏪 轉出店舖", f"{int(_stats.get('out_sites', 0)):,} 間"),
        ("📦 轉出 SKU", f"{int(_stats.get('out_skus', 0)):,} 款"),
        ("🛒 接收店舖", f"{int(_stats.get('in_sites', 0)):,} 間"),
        ("⚠️ 未分配 SKU", f"{int(_stats.get('unalloc_skus', 0)):,} 款"),
    ])

    st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

    tab_plan, tab_out, tab_in, tab_sku, tab_mch = st.tabs([
        "⭐ 轉貨單（建議先看）", "🏪 轉出店舖彙總", "🛒 接收店舖彙總", "🔢 SKU 轉貨彙總", "🏷️ MCH1 分類彙總",
    ])
    with tab_plan:
        _plan_n = len(_plan_df) if _plan_df is not None else 0
        render_table_guide_card(
            "轉出店 → 接收店 轉貨單",
            sheet_name="轉貨單",
            granularity="每行 ＝ 1 筆配對（轉出店 × 接收店 × SKU）",
            audience="店務／物流安排執貨與收貨",
            scope_text=(f"預覽前 2,000 行／共 {_plan_n:,} 行（完整見 Excel）" if _plan_n > 2000 else f"共 {_plan_n:,} 筆配對行"),
            note="按轉出店舖與 SKU 排序，方便轉出店直接按清單執貨。",
        )
        if _plan_df is not None and not _plan_df.empty:
            _plan_show = _plan_df.copy()
            if "接收店銷售佔比 (同 SKU)" in _plan_show.columns:
                _plan_show["接收店銷售佔比 (同 SKU)"] = (_plan_show["接收店銷售佔比 (同 SKU)"] * 100).round(1).astype(str) + "%"
            st.dataframe(_plan_show.head(2000), width='stretch', hide_index=True)
        else:
            st.info("無符合資料")
    with tab_out:
        _out_n = len(_out_df) if _out_df is not None else 0
        render_table_guide_card(
            "轉出店舖彙總",
            sheet_name="轉出店舖彙總",
            granularity="每行 ＝ 1 間轉出店舖總計",
            audience="區經理／轉出店核對總執貨件數與未清出餘量",
            scope_text=f"共 {_out_n:,} 間店舖",
        )
        if _out_df is not None and not _out_df.empty:
            st.dataframe(_out_df, width='stretch', hide_index=True)
        else:
            st.info("無符合資料")
    with tab_in:
        _in_n = len(_in_df) if _in_df is not None else 0
        render_table_guide_card(
            "接收店舖彙總",
            sheet_name="接收店舖彙總",
            granularity="每行 ＝ 1 間接收店舖總計",
            audience="區經理／接收店核對預計收貨件數與調後庫存",
            scope_text=f"共 {_in_n:,} 間店舖",
        )
        if _in_df is not None and not _in_df.empty:
            st.dataframe(_in_df, width='stretch', hide_index=True)
        else:
            st.info("無符合資料")
    with tab_sku:
        _sku_n = len(_sku_df) if _sku_df is not None else 0
        render_table_guide_card(
            "SKU 轉貨彙總",
            sheet_name="SKU 轉貨彙總",
            granularity="每行 ＝ 1 個 SKU 全線轉出／分配／未分配合計",
            audience="採購人員追查未能全數清出的滯銷／ND 貨品",
            scope_text=f"共 {_sku_n:,} 個 SKU（按未分配量由大至小排序）",
        )
        if _sku_df is not None and not _sku_df.empty:
            st.dataframe(_sku_df, width='stretch', hide_index=True)
        else:
            st.info("無符合資料")
    with tab_mch:
        _mch_n = len(_mch_df) if _mch_df is not None else 0
        render_table_guide_card(
            "MCH1 分類彙總",
            sheet_name="MCH1 分類彙總",
            granularity="每行 ＝ 1 個 Adj. MCH1 大類彙總",
            audience="管理層快速掌握各大類清貨與分配進度",
            scope_text=f"共 {_mch_n:,} 個大類",
        )
        if _mch_df is not None and not _mch_df.empty:
            st.dataframe(_mch_df, width='stretch', hide_index=True)
        else:
            st.info("無符合資料")

    st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

    hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
    st.download_button(
        label=_cfg["bottom_label"],
        data=download_button_data(_excel_data),
        file_name=f"{_cfg['file_prefix']}_{hk_time}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        width='stretch',
        key=f"dl_bottom_{_cfg['widget_key']}",
    )


# 4. 初始化 Session State (確保下載與重整時狀態持久化)
MODE_KEYS = {
    "Overstock Review": {"prefix": "", "processed": False, "summary_df": None, "raw_df": None, "categories": None, "excel_data": None, "warnings": []},
    "OOS Review": {"prefix": "oos_", "processed": False, "summary_df": None, "raw_df": None, "categories": None, "excel_data": None, "warnings": []},
    "Carry SKU Review": {"prefix": "carry_", "processed": False, "summary_left": None, "summary_right": None, "dashboard_df": None, "raw_df": None, "excel_data": None, "warnings": []},
    "SKU 精簡 Review": {"prefix": "nd_", "processed": False, "summary_df": None, "raw_df": None, "categories": None, "excel_data": None, "warnings": []},
    "店舖精簡SKU模式": {"prefix": "shopslim_", "processed": False, "raw_df": None, "stats": None, "excel_data": None, "warnings": []},
    "店舖精簡SKU模式(指定店舖)": {"prefix": "shopslimsite_", "processed": False, "raw_df": None, "stats": None, "excel_data": None, "warnings": []},
    SKU_ASSORTMENT_MODE_NAME: {"prefix": "assort_", "processed": False, "bundle": None, "excel_data": None, "warnings": []},
    "NDRF 月份對比": {"prefix": "ndrf_comp_", "processed": False, "comparison_by_shop": None, "adj_sst_pivot": None, "mch2_pivot": None, "raw_df": None, "excel_data": None, "warnings": []},
    "Safety Stock Review": {"prefix": "combined_", "processed": False, "summary_df": None, "raw_df": None, "categories": None, "excel_data": None, "warnings": [], "dimension": "nature", "sales_oos_days": _HYBRID_SALES_OOS_DAYS_DEFAULT, "sales_overstock_days": _HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT, "sales_overstock_min_units": _HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT},
    GMROI_SAFETY_MODE_NAME: {"prefix": "gmroi_ss_", "processed": False, "bundle": None, "excel_data": None, "warnings": []},
	    "Stock Impact Analysis": {"prefix": "stock_impact_", "processed": False, "summary_brand": None, "summary_buyer": None, "summary_category": None, "sku_diagnosis": None, "inv_distribution": None, "raw_slim": None, "excel_data": None, "warnings": []},
    "Stock Impact Analysis (簡化)": {"prefix": "stock_impact_simp_", "processed": False, "raw_df": None, "raw_slim": None, "sku_monthly_analysis": None, "sku_soh_summary": None, "excel_data": None, "warnings": []},
    "Past 90 Days 0 Sales": {"prefix": "p90ds_", "processed": False, "summary_df": None, "raw_df": None, "excel_data": None, "warnings": []},
    "P90D 0 Sales Review(Shop回覆)": {"prefix": "op90d_", "processed": False, "raw_df": None, "by_shop": None, "top10": None, "by_nature": None, "by_om": None, "by_sku": None, "top_no_sales_sku": None, "by_buyer": None, "blocked_by_sku": None, "excel_data": None, "warnings": [], "include_makeup": False, "breakdown_value": "makeup"},
    "P90D 0 Sales Review(個別店舖)": {"prefix": "op90ds_", "processed": False, "raw_df": None, "by_shop": None, "top10": None, "by_nature": None, "by_om": None, "by_sku": None, "by_buyer": None, "excel_data": None, "warnings": []},
    "P90D 0 Sales Review(轉貨模式)": {"prefix": "op90dt_", "processed": False, "candidates": None, "candidates_key": None, "mch_options": None, "mch_key": None, "mch_breakdown": None, "plan_df": None, "out_shop_df": None, "in_shop_df": None, "sku_df": None, "mch_df": None, "stats": None, "excel_data": None, "warnings": []},
    "ND SKU with Stock Review(轉貨模式)": {"prefix": "ndtr_", "processed": False, "candidates": None, "candidates_key": None, "mch_options": None, "mch_key": None, "mch_breakdown": None, "plan_df": None, "out_shop_df": None, "in_shop_df": None, "sku_df": None, "mch_df": None, "stats": None, "excel_data": None, "warnings": []},
    _FCLR_MODE: {"prefix": "fclr_", "processed": False, "candidates": None, "candidates_key": None, "mch_options": None, "mch_key": None, "mch_breakdown": None, "plan_df": None, "out_shop_df": None, "in_shop_df": None, "sku_df": None, "mch_df": None, "stats": None, "excel_data": None, "warnings": []},
    _NDCLR_MODE: {"prefix": "ndclr_", "processed": False, "candidates": None, "candidates_key": None, "mch_options": None, "mch_key": None, "mch_breakdown": None, "plan_df": None, "out_shop_df": None, "in_shop_df": None, "sku_df": None, "mch_df": None, "stats": None, "excel_data": None, "warnings": []},
    _SMART_TR_MODE: {"prefix": "smarttr_", "processed": False, "mch_options": None, "mch_key": None, "mch_breakdown": None, "bundle": None, "excel_data": None, "warnings": []},
    "Stock Checking": {"prefix": "stock_chk_", "processed": False, "summary_df": None, "raw_df": None, "stats": None, "excel_data": None, "warnings": []},
    "Safety Stock x NetStock Review": {"prefix": "hybrid_", "processed": False, "raw_df": None, "sc_summary": None, "diagnosis": None, "diagnosis_om": None, "diag_summary": None, "stats": None, "excel_data": None, "params": None, "warnings": []},
    "Safety Stock 月度變化分析": {"prefix": "safm_", "processed": False, "change_df": None, "mch1_df": None, "sst_df": None, "cross_df": None, "shop_df": None, "raw_df": None, "stats": None, "excel_data": None, "warnings": []},
    "RAW 明細轉化": {"prefix": "rawc_", "processed": False, "output_mode": None, "raw_df": None, "excel_data": None, "warnings": []},
    "RAW 明細轉化 (不含 Value)": {"prefix": "rawc_", "processed": False, "output_mode": None, "raw_df": None, "excel_data": None, "warnings": []},
}

for cfg in MODE_KEYS.values():
    for attr, default in cfg.items():
        if attr == "prefix":
            continue
        key = f"{cfg['prefix']}{attr}"
        if key not in st.session_state:
            st.session_state[key] = [] if isinstance(default, list) else default

if "last_uploaded_key" not in st.session_state:
    st.session_state.last_uploaded_key = None

# 5. 模式切換狀態清理
prev_mode = st.session_state.get("mode")
if prev_mode is not None and prev_mode != current_mode:
    for cfg in MODE_KEYS.values():
        for attr, default in cfg.items():
            if attr == "prefix":
                continue
            key = f"{cfg['prefix']}{attr}"
            cleanup_excel_ref(st.session_state.get(key))
            st.session_state[key] = [] if isinstance(default, list) else default
    st.session_state.pop("last_uploaded_key", None)
    st.session_state.pop("ss_preview_cache", None)
    _release_os_memory()
st.session_state.mode = current_mode
mode = current_mode

_is_curr_processed = is_mode_processed(mode, st.session_state, MODE_KEYS)

# 6. 檔案上傳區域（維持固定預設展開，避免執行分析後首次點擊結果分頁或篩選時整頁因自動收摺而跳動）
with st.expander("📂 步驟 2：上傳來源 Excel 檔案（可點此收合）", expanded=True):
    uploaded_file = st.file_uploader(
        "📂 上傳 By SKUxShop 原始 Excel 檔案 (.xlsx)",
        type=["xlsx"],
        key=f"src_uploader_{st.session_state.get('uploader_reset', 0)}",
        help="支援標準 Excel (.xlsx) 格式，檔案上限 300MB；店舖精簡SKU模式(指定店舖) 已針對 80 萬行大數據優化"
    )

_M2_SIDEBAR_NOTE = (
    f"另有選用欄位 `{'／'.join(M2_STOCK_LLM_COLUMNS)}`（{M2_STOCK_LLM_EFFECTIVE_DATE} 起新增）："
    "全部模式皆不要求，存在時自動保留於 RAW 並參與 90 日有貨準則。"
)


def _sync_live_chrome() -> None:
    """同步刷新頂部動態進度條、側邊欄工作狀態卡與動態必要欄位。"""
    _fn = uploaded_file.name if uploaded_file is not None else None
    _vr = st.session_state.get("_ui_valid_rows") if uploaded_file is not None else None
    _proc = is_mode_processed(mode, st.session_state, MODE_KEYS)
    with _stepper_ph.container():
        render_dynamic_stepper(
            mode,
            has_file=(uploaded_file is not None),
            file_name=_fn,
            valid_rows=_vr,
            is_processed=_proc,
        )
    with _sb_ws_ph.container():
        render_sidebar_workspace_card(
            mode,
            file_name=_fn,
            valid_rows=_vr,
            is_processed=_proc,
            rss_mb=_process_rss_mb(),
            low_memory=_is_low_memory_mode(),
        )
    with _sb_req_ph.container():
        render_sidebar_required_cols(mode, _M2_SIDEBAR_NOTE)


_sync_live_chrome()

# 7. 處理上傳的檔案
if uploaded_file is not None:
    # 當上傳了新檔案，自動重設所有先前的處理狀態
    _file_key = f"{uploaded_file.name}_{uploaded_file.size}"
    if st.session_state.get("last_uploaded_key") != _file_key:
        st.session_state.last_uploaded_key = _file_key
        for cfg in MODE_KEYS.values():
            for attr, default in cfg.items():
                if attr == "prefix":
                    continue
                key = f"{cfg['prefix']}{attr}"
                cleanup_excel_ref(st.session_state.get(key))
                st.session_state[key] = [] if isinstance(default, list) else default
        st.session_state.pop("df_input", None)
        st.session_state.pop("op90dt_sites", None)
        st.session_state.pop("ndtr_sites", None)
        st.session_state.pop("ndclr_sites", None)
        st.session_state.pop("fclr_sites", None)
        st.session_state.pop("ss_preview_cache", None)
        _release_os_memory()

    # 若尚未載入資料，則執行讀取
    if "df_input" not in st.session_state:
        _prog = st.progress(0, text="讀取檔案中... 0% | 初始化中...")
        _t0 = time.time()
        try:
            _t_read0 = time.time()
            df_input = None
            # P0：優先 Rust 向量化解析（calamine，較 openpyxl 快 6 至 10 倍），
            # 直接傳入 uploaded_file 串流讀取，免先 .read() 複製一整份位元組；
            # 未安裝或解析失敗時退回 pandas＋openpyxl，最後才用逐列 iter_rows 相容特殊格式
            try:
                _prog.progress(0.3, text="讀取檔案中... 30% | 向量化解析中...")
                df_input = read_source_excel(uploaded_file)
            except Exception:
                df_input = None
            if df_input is None:
                # 後備：逐列讀取（相容特殊格式）
                uploaded_file.seek(0)
                _wb = load_workbook(uploaded_file, data_only=True, read_only=True)
                _sheet_pick = pick_source_sheet(_wb.sheetnames)
                _ws = _wb[_sheet_pick] if isinstance(_sheet_pick, str) else _wb.active
                _hdr = list(next(_ws.iter_rows(min_row=1, max_row=1, values_only=True)))
                _rows = []
                _i = 0
                for _i, _r in enumerate(_ws.iter_rows(min_row=2, values_only=True), start=1):
                    _rows.append(list(_r))
                    if _i % 2000 == 0:
                        _elapsed = time.time() - _t0
                        _prog.progress(min(_i / (_i + 2000), 0.99), text=f"讀取檔案中... {_i} 行 | 已用: {_elapsed:.0f}s")
                if _i == 0:
                    _prog.empty()
                    _wb.close()
                    del _wb, _rows, _hdr
                    st.error("❌ 上傳的 Excel 檔案沒有資料列（僅含標題或完全空白），請確認檔案內容後再試。")
                    st.stop()
                df_input = pd.DataFrame(_rows, columns=_hdr)
                _wb.close()
                del _wb, _rows, _hdr
            if df_input is None or df_input.empty:
                _prog.empty()
                st.error("❌ 上傳的 Excel 檔案沒有資料列（僅含標題或完全空白），請確認檔案內容後再試。")
                st.stop()
            _prog.progress(0.8, text=f"讀取檔案中... 80% | 瘦身優化中（{len(df_input):,} 行）...")
            # P0：上傳後一次瘦身（去全空 Unnamed 欄＋整數降精度＋字串駐留），不改欄名與數值
            try:
                df_input = _optimize_input_dtypes(df_input)
            except Exception:
                pass
            _release_os_memory()
            _read_s = time.time() - _t_read0
            st.session_state.df_read_seconds = round(_read_s, 2)
            st.session_state.df_input = df_input
        except Exception as e:
            _prog.empty()
            st.error(f"❌ 讀取檔案失敗: {e}")
            st.stop()
        _prog.empty()
    else:
        df_input = st.session_state.df_input

    # 必要欄位驗證
    missing = validate_input(df_input)
    if missing:
        st.markdown(f"""
        <div style="background-color: #fff5f5; border: 1px solid #ff4444; padding: 15px; border-radius: 8px; margin-bottom: 1.5rem;">
            <h4 style="color: #c0392b; margin-top: 0; margin-bottom: 8px;">❌ 來源檔案欄位檢驗未通過</h4>
            <p style="color: #922b21; margin-bottom: 0; font-size: 0.9rem;">
                檔案內缺少必要欄位：<b>{', '.join(missing)}</b>。<br>
                請確認您上傳的 Excel 檔案包含以下欄位：Buyer, Brand, SKU, Shop Stock Status。
            </p>
        </div>
        """, unsafe_allow_html=True)
        st.stop()

    # Streamlit 每次互動（任何 widget 變更）都會重跑整頁；80 萬行時 count_valid_source_rows
    # 約 0.5 秒，以檔案 key 快取結果，避免每次點擊、每次切換模式都重算一次。
    _counts_cache = st.session_state.get("valid_row_counts")
    if (
        not isinstance(_counts_cache, dict)
        or _counts_cache.get("key") != st.session_state.get("last_uploaded_key")
    ):
        _valid_rows, _excluded_rows = count_valid_source_rows(df_input)
        _m2_cols = available_m2_stock_columns(df_input)
        _blocked_info = shop_blocked_qty_summary(df_input)
        st.session_state.valid_row_counts = {
            "key": st.session_state.get("last_uploaded_key"),
            "valid": _valid_rows,
            "excluded": _excluded_rows,
            "m2_cols": _m2_cols,
            "blocked_info": _blocked_info,
        }
    else:
        _valid_rows = _counts_cache["valid"]
        _excluded_rows = _counts_cache["excluded"]
        _m2_cols = _counts_cache.get("m2_cols")
        if _m2_cols is None:
            _m2_cols = available_m2_stock_columns(df_input)
        _blocked_info = _counts_cache.get("blocked_info")
        if _blocked_info is None:
            _blocked_info = shop_blocked_qty_summary(df_input)

    st.session_state["_ui_file_name"] = uploaded_file.name
    st.session_state["_ui_valid_rows"] = int(_valid_rows)
    st.session_state["_ui_blocked_qty"] = float(_blocked_info.get("blocked_qty", 0) or 0)

    # 精簡檔案載入摘要列（以狀態徽章取代三個大型藍色方塊，詳情與前 20 筆預覽收於單一摺疊區）
    render_upload_summary_bar(
        file_name=uploaded_file.name,
        raw_rows=len(df_input),
        valid_rows=int(_valid_rows),
        excluded_rows=int(_excluded_rows),
        col_count=len(df_input.columns),
        read_seconds=st.session_state.get("df_read_seconds"),
        m2_cols=_m2_cols,
        m2_effective_date=M2_STOCK_LLM_EFFECTIVE_DATE,
        blocked_info=_blocked_info,
        blocked_col_name=_SHOP_BLOCKED_QTY_COLUMN,
        df_preview=df_input.head(20),
    )

    _sync_live_chrome()

    # P0：全域匯出選項（各模式共用，略過 RAW 明細可省三至七成匯出時間）
    # RAW 明細轉化（含／不含 Value）的產出即為 RAW 工作表、店舖精簡SKU模式的產出即為 Export 明細、公司級SKU理想數量分析按 SKU 彙總，不提供略過選項
    if mode in _RAW_CONVERT_MODES or mode in (_SHOP_SIMPLIFY_MODE, _SKU_ASSORTMENT_MODE):
        _include_raw = True
    else:
        _skip_raw = st.checkbox(
            "⚡ 略過 RAW 明細工作表（匯出較快、檔案較小）",
            value=_is_low_memory_mode(),
            key="perf_skip_raw",
            help="勾選後 Excel 仍保留 RAW 工作表名稱，但只寫入一行說明，不寫入逐列明細。摘要與主表不受影響。",
        )
        _include_raw = not _skip_raw

    if mode == "Safety Stock Review":
        SHOP_NATURE_OPTIONS = ["Tourist", "Mix", "Non Tourist"]
        _SS_BASIS_OPTIONS = {
            "周轉天數 (按 Nature)": "turnday",
            "月銷倍率 (X/Y)": "rate",
            "雙基準包絡 (取較嚴)": "envelope",
            "服務水平 (統計)": "service",
        }
        _SS_BASIS_TO_LABEL = {v: k for k, v in _SS_BASIS_OPTIONS.items()}
        _SS_SERVICE_LEVEL_OPTIONS = {
            90.0: "90%（基本保護，緩衝較少）",
            95.0: "95%（標準保護，建議）",
            97.5: "97.5%（較高保護，防斷貨）",
            99.0: "99%（極高保護，緩衝最多）",
        }
        _SS_SERVICE_LEVEL_Z = {90.0: 1.2816, 95.0: 1.6449, 97.5: 1.9600, 99.0: 2.3263}

        _SS_SCENARIO_UI_META = {
            "normal": ("⚖️ 平季日常", "可加可減 · 一般月份"),
            "pre_promo": ("📣 推廣前（備貨）", "只加不減 · 提早備貨"),
            "post_promo": ("📉 推廣後（回落）", "可加可減 · 有序回落"),
            "pre_peak": ("🔥 旺季前（蓄水）", "只加不減 · 95% 防斷貨"),
            "post_peak": ("❄️ 旺季後（降倉）", "可加可減 · 加快降倉"),
            "cautious": ("🛡️ 只加不減（先觀察）", "只補不足 · 不削不清零"),
            "hot_stock": ("🚨 經常缺貨／熱賣爆單", "只加不減 · 97.5% 高緩衝"),
            "clearance": ("🧹 清貨／加快收緊", "可加可減 · 最多減 80%"),
        }
        _SS_REGULAR_KEYS = [k for k, v in _SSR_SCENARIO_PRESETS.items() if v.get("group", "regular") == "regular"]
        _SS_SPECIAL_KEYS = [k for k, v in _SSR_SCENARIO_PRESETS.items() if v.get("group") == "special"]

        # 預設套用「平季日常（基準）」，讓使用者進入即以情境卡作基準，無須手動逐項填寫
        _normal_cfg = _SSR_SCENARIO_PRESETS["normal"]
        if "ss_scenario_key" not in st.session_state:
            st.session_state["ss_scenario_key"] = "normal"
        _ensure_widget_defaults({
            "ss_safety_mode": "只可增加" if _normal_cfg["safety_mode"] == "increase_only" else "可加可減",
            "ss_safety_basis": _SS_BASIS_TO_LABEL[_normal_cfg["safety_basis"]],
            "ss_sd_tourist": int(_normal_cfg["safety_days"]["Tourist"]),
            "ss_sd_mix": int(_normal_cfg["safety_days"]["Mix"]),
            "ss_sd_nt": int(_normal_cfg["safety_days"]["Non Tourist"]),
            "os_tourist_cb": int(round(_normal_cfg["rates_overstock"]["tourist"] * 100)),
            "os_mix_cb": int(round(_normal_cfg["rates_overstock"]["mix"] * 100)),
            "os_non_tourist_cb": int(round(_normal_cfg["rates_overstock"]["default"] * 100)),
            "oos_tourist_cb": int(round(_normal_cfg["rates_oos"]["tourist"] * 100)),
            "oos_mix_cb": int(round(_normal_cfg["rates_oos"]["mix"] * 100)),
            "oos_non_tourist_cb": int(round(_normal_cfg["rates_oos"]["default"] * 100)),
            "ss_service_level": float(_normal_cfg["service_level"]),
            "ss_momentum_on": bool(_normal_cfg["demand_momentum"]),
            "ss_momentum_bounds": tuple(_normal_cfg["momentum_bounds"]),
            "ss_band_floor_on": bool(_normal_cfg["band_floor_on"]),
            "ss_bf_high": int(_normal_cfg["band_floor"]["高銷"]),
            "ss_bf_mid": int(_normal_cfg["band_floor"]["中銷"]),
            "ss_bf_low": int(_normal_cfg["band_floor"]["低銷"]),
            "ss_deadband_on": bool(_normal_cfg["deadband_on"]),
            "ss_deadband_units": max(1, int(_normal_cfg["deadband_units"])) if _normal_cfg["deadband_on"] else 1,
            "ss_max_drop_on": bool(_normal_cfg["max_drop_on"]),
            "ss_max_drop_pct": int(_normal_cfg["max_drop_pct"]),
            "ss_target_expanded": False,
        })

        def _apply_ssr_scenario_key(sc_key):
            if not sc_key or sc_key not in _SSR_SCENARIO_PRESETS:
                st.session_state["ss_scenario_key"] = None
                st.toast("已切換為自訂參數模式，可於下方展開「自訂／進階微調」調整。", icon="🛠️")
                return
            cfg = _SSR_SCENARIO_PRESETS[sc_key]
            st.session_state["ss_scenario_key"] = sc_key
            st.session_state["ss_safety_mode"] = (
                "只可增加" if cfg["safety_mode"] == "increase_only" else "可加可減"
            )
            st.session_state["ss_safety_basis"] = _SS_BASIS_TO_LABEL[cfg["safety_basis"]]
            st.session_state["ss_sd_tourist"] = int(cfg["safety_days"]["Tourist"])
            st.session_state["ss_sd_mix"] = int(cfg["safety_days"]["Mix"])
            st.session_state["ss_sd_nt"] = int(cfg["safety_days"]["Non Tourist"])
            st.session_state["os_tourist_cb"] = int(round(cfg["rates_overstock"]["tourist"] * 100))
            st.session_state["os_mix_cb"] = int(round(cfg["rates_overstock"]["mix"] * 100))
            st.session_state["os_non_tourist_cb"] = int(round(cfg["rates_overstock"]["default"] * 100))
            st.session_state["oos_tourist_cb"] = int(round(cfg["rates_oos"]["tourist"] * 100))
            st.session_state["oos_mix_cb"] = int(round(cfg["rates_oos"]["mix"] * 100))
            st.session_state["oos_non_tourist_cb"] = int(round(cfg["rates_oos"]["default"] * 100))
            st.session_state["ss_service_level"] = float(cfg["service_level"])
            st.session_state["ss_momentum_on"] = bool(cfg["demand_momentum"])
            st.session_state["ss_momentum_bounds"] = tuple(cfg["momentum_bounds"])
            st.session_state["ss_band_floor_on"] = bool(cfg["band_floor_on"])
            st.session_state["ss_bf_high"] = int(cfg["band_floor"]["高銷"])
            st.session_state["ss_bf_mid"] = int(cfg["band_floor"]["中銷"])
            st.session_state["ss_bf_low"] = int(cfg["band_floor"]["低銷"])
            st.session_state["ss_deadband_on"] = bool(cfg["deadband_on"])
            st.session_state["ss_deadband_units"] = max(1, int(cfg["deadband_units"])) if cfg["deadband_on"] else 1
            st.session_state["ss_max_drop_on"] = bool(cfg["max_drop_on"])
            st.session_state["ss_max_drop_pct"] = int(cfg["max_drop_pct"])
            st.toast(f"已載入情境：{cfg['label']}", icon="✅")

        def _open_ssr_target_section():
            st.session_state["ss_target_expanded"] = True
            st.toast("已展開下方「指定全線總量分配（Target Safety）」區塊，請上載清單或直接填寫。", icon="🎯")

        # 由實際 session_state 讀取目前有效參數（而非讀死 preset 常數），確保情境標籤與摘要永遠一致
        _cur_mode_val = "increase_only" if st.session_state.get("ss_safety_mode") == "只可增加" else "allow_both"
        _cur_basis_val = _SS_BASIS_OPTIONS.get(st.session_state.get("ss_safety_basis", "周轉天數 (按 Nature)"), "turnday")
        _cur_params_snapshot = {
            "safety_mode": _cur_mode_val,
            "safety_basis": _cur_basis_val,
            "safety_days": {
                "Tourist": int(st.session_state.get("ss_sd_tourist", 10)),
                "Mix": int(st.session_state.get("ss_sd_mix", 9)),
                "Non Tourist": int(st.session_state.get("ss_sd_nt", 7)),
            },
            "rates_overstock": {
                "tourist": int(st.session_state.get("os_tourist_cb", 35)) / 100.0,
                "mix": int(st.session_state.get("os_mix_cb", 30)) / 100.0,
                "default": int(st.session_state.get("os_non_tourist_cb", 25)) / 100.0,
            },
            "rates_oos": {
                "tourist": int(st.session_state.get("oos_tourist_cb", 30)) / 100.0,
                "mix": int(st.session_state.get("oos_mix_cb", 25)) / 100.0,
                "default": int(st.session_state.get("oos_non_tourist_cb", 20)) / 100.0,
            },
            "service_level": float(st.session_state.get("ss_service_level", 95.0)),
            "demand_momentum": bool(st.session_state.get("ss_momentum_on", False)),
            "momentum_bounds": tuple(st.session_state.get("ss_momentum_bounds", (0.7, 1.3))),
            "band_floor_on": bool(st.session_state.get("ss_band_floor_on", False)),
            "band_floor": {
                "高銷": int(st.session_state.get("ss_bf_high", 5)),
                "中銷": int(st.session_state.get("ss_bf_mid", 3)),
                "低銷": int(st.session_state.get("ss_bf_low", 3)),
                "零銷": 0,
            },
            "deadband_on": bool(st.session_state.get("ss_deadband_on", False)),
            "deadband_units": int(st.session_state.get("ss_deadband_units", 1)) if st.session_state.get("ss_deadband_on") else 0,
            "max_drop_on": bool(st.session_state.get("ss_max_drop_on", False)),
            "max_drop_pct": int(st.session_state.get("ss_max_drop_pct", 60)),
        }
        _ss_status = ssr_resolve_scenario_status(
            _cur_params_snapshot,
            st.session_state.get("ss_scenario_key"),
            _SSR_SCENARIO_PRESETS,
        )
        _sel_sc_key = _ss_status["matched_key"]
        _ss_scenario_label = _ss_status["label"]

        # ── 主畫面步驟 1：兩層情境卡（日常／季節 5 張 ＋ 特別情境 3 張 ＋ 指定總量入口 1 張；樣式由全域情景卡 CSS 統一提供）──
        with st.container(border=True):
            st.markdown(
                """
                <div class="scenario-header-bar">
                    <div class="scenario-header-title">⚡ 步驟 1：選擇營運情境（無須手動設定繁複參數）</div>
                    <div class="scenario-header-sub">
                        點選最貼近目前營運狀況的情境卡，系統即自動套用建議公式與保護規則，並於下方清晰列出計算邏輯與預計結果；如無特別情況，維持預設「平季日常」即可。
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            _ss_grid_n = max(len(_SS_REGULAR_KEYS), len(_SS_SPECIAL_KEYS) + 1)

            st.markdown(
                """
                <div style="display: flex; align-items: center; gap: 8px; margin: 14px 0 7px;">
                    <span style="font-size: 13.5px; font-weight: 700; color: #0f172a; letter-spacing: 0.2px;">日常／季節情境（常用）</span>
                    <span style="font-size: 11px; font-weight: 700; color: #0369a1; background: #e0f2fe; border-radius: 999px; padding: 2px 9px;">5 種</span>
                </div>
                """,
                unsafe_allow_html=True,
            )
            _reg_cols = st.columns(_ss_grid_n)
            for _idx, _sc_k in enumerate(_SS_REGULAR_KEYS):
                _sc_cfg = _SSR_SCENARIO_PRESETS[_sc_k]
                _btn_title, _btn_sub = _SS_SCENARIO_UI_META[_sc_k]
                _is_active = (_sel_sc_key == _sc_k)
                _btn_label = f"**{_btn_title}**  \n{_btn_sub}"
                with _reg_cols[_idx]:
                    st.button(
                        _btn_label,
                        key=f"ss_sc_btn_{_sc_k}",
                        type="primary" if _is_active else "secondary",
                        width="stretch",
                        on_click=_apply_ssr_scenario_key,
                        args=(_sc_k,),
                        help=f"適用時機：{_sc_cfg.get('when', '')}\n{_sc_cfg['desc']}",
                    )

            st.markdown(
                """
                <div style="display: flex; align-items: center; gap: 8px; margin: 14px 0 7px;">
                    <span style="font-size: 13.5px; font-weight: 700; color: #0f172a; letter-spacing: 0.2px;">特別情境（按需選用）</span>
                    <span style="font-size: 11px; font-weight: 700; color: #9a3412; background: #ffedd5; border-radius: 999px; padding: 2px 9px;">3 種</span>
                </div>
                """,
                unsafe_allow_html=True,
            )
            _sp_cols = st.columns(_ss_grid_n)
            for _idx, _sc_k in enumerate(_SS_SPECIAL_KEYS):
                _sc_cfg = _SSR_SCENARIO_PRESETS[_sc_k]
                _btn_title, _btn_sub = _SS_SCENARIO_UI_META[_sc_k]
                _is_active = (_sel_sc_key == _sc_k)
                _btn_label = f"**{_btn_title}**  \n{_btn_sub}"
                with _sp_cols[_idx]:
                    st.button(
                        _btn_label,
                        key=f"ss_sc_btn_{_sc_k}",
                        type="primary" if _is_active else "secondary",
                        width="stretch",
                        on_click=_apply_ssr_scenario_key,
                        args=(_sc_k,),
                        help=f"適用時機：{_sc_cfg.get('when', '')}\n{_sc_cfg['desc']}",
                    )
            with _sp_cols[len(_SS_SPECIAL_KEYS)]:
                st.button(
                    "**🎯 公司指定全線總量**  \n推廣／陳列 · 覆寫指定 SKU",
                    key="ss_sc_btn_target_entry",
                    type="secondary",
                    width="stretch",
                    on_click=_open_ssr_target_section,
                    help="如公司已指定個別 SKU 的全線 Safety 總件數，按此展開下方「指定全線總量分配（Target Safety）」區塊上載或填寫；其餘 SKU 仍按上方所選情境計算。",
                )
            if _ss_grid_n > len(_SS_SPECIAL_KEYS) + 1:
                with _sp_cols[-1]:
                    st.markdown(
                        """
                        <div style="height: 84px; min-height: 84px; box-sizing: border-box; border: 1.5px dashed #cbd5e1; border-radius: 12px;
                                    display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 3px;
                                    background: #f8fafc; text-align: center; line-height: 1.35;">
                            <span style="font-size: 13.8px; font-weight: 700; color: #475569;">💡 未確定？</span>
                            <span style="font-size: 11.5px; color: #64748b;">可用下方三問幫手</span>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

            _help_c1, _help_c2 = st.columns(2)
            with _help_c1:
                with st.expander("🧭 不確定如何選擇？（三問幫手）", expanded=False):
                    _q1 = st.radio(
                        "1. 公司有否指定個別 SKU 的全線 Safety 合計件數？",
                        options=["沒有", "有（推廣／大堆頭指定總量）"],
                        horizontal=True,
                        key="ss_helper_q1",
                    )
                    if _q1 != "沒有":
                        st.info("建議點選 **「🎯 公司指定全線總量」** 展開 Target Safety 區塊輸入指定總數；其餘未指定的 SKU 維持「平季日常」或按需要選擇底稿情境。")
                        st.button(
                            "🎯 展開指定全線總量區塊",
                            key="ss_helper_apply_target",
                            on_click=_open_ssr_target_section,
                        )
                    else:
                        _q2 = st.selectbox(
                            "2. 目前最接近哪種營運時期或狀況？",
                            options=[
                                "一般月份（無大型推廣或旺季）",
                                "即將推出推廣或促銷活動（須提早備貨）",
                                "推廣剛完結（須有序回落）",
                                "節日旺季或長假期前（須提早蓄水防斷貨）",
                                "旺季完結後（須加快降倉）",
                                "近期經常缺貨／暢銷品熱賣爆單",
                                "清貨期或換季（須加快收緊安全庫存）",
                            ],
                            key="ss_helper_q2",
                        )
                        _rec_sc_key = "normal"
                        if _q2 == "一般月份（無大型推廣或旺季）":
                            _q3 = st.radio(
                                "3. 今次是否只想補齊不足，暫不削減任何現有設定？",
                                options=["否，可同時上調不足與回收過高", "是，只想上調、不想減少或清零"],
                                horizontal=True,
                                key="ss_helper_q3",
                            )
                            _rec_sc_key = "cautious" if _q3.startswith("是") else "normal"
                        elif _q2.startswith("即將推出推廣"):
                            _rec_sc_key = "pre_promo"
                        elif _q2.startswith("推廣剛完結"):
                            _rec_sc_key = "post_promo"
                        elif _q2.startswith("節日旺季"):
                            _rec_sc_key = "pre_peak"
                        elif _q2.startswith("旺季完結"):
                            _rec_sc_key = "post_peak"
                        elif _q2.startswith("近期經常缺貨"):
                            _rec_sc_key = "hot_stock"
                        else:
                            _rec_sc_key = "clearance"
                        _rec_cfg = _SSR_SCENARIO_PRESETS[_rec_sc_key]
                        st.success(f"建議情境：**{_rec_cfg['label']}** — {_rec_cfg.get('expected', _rec_cfg['desc'])}")
                        st.button(
                            f"✅ 一鍵套用「{_rec_cfg['label']}」",
                            key="ss_helper_apply_rec",
                            type="primary",
                            on_click=_apply_ssr_scenario_key,
                            args=(_rec_sc_key,),
                        )
            with _help_c2:
                with st.expander("📊 比較全部 8 個情境的計算邏輯與保護規則", expanded=False):
                    _cmp_rows = []
                    for _ck, _cc in _SSR_SCENARIO_PRESETS.items():
                        _cmp_rows.append({
                            "分類": "日常／季節" if _cc.get("group") == "regular" else "特別情境",
                            "情境名稱": _cc["label"],
                            "調整方向": "只可增加" if _cc["safety_mode"] == "increase_only" else "可加可減",
                            "計算方式": (
                                f"服務水平 ({_cc['service_level']:g}%)"
                                if _cc["safety_basis"] == "service"
                                else _SS_BASIS_TO_LABEL[_cc["safety_basis"]].split(" ")[0]
                            ),
                            "目標天數 (T/M/NT)": f"{_cc['safety_days']['Tourist']}/{_cc['safety_days']['Mix']}/{_cc['safety_days']['Non Tourist']} 日",
                            "趨勢微調": f"{_cc['momentum_bounds'][0]:g}–{_cc['momentum_bounds'][1]:g}" if _cc["demand_momentum"] else "關閉",
                            "保底": (
                                f"{_cc['band_floor']['高銷']}/{_cc['band_floor']['中銷']}/{_cc['band_floor']['低銷']} 件"
                                if _cc["band_floor_on"] else "統一 3 件"
                            ),
                            "緩衝帶": f"±{_cc['deadband_units']} 件" if _cc["deadband_on"] else "關閉",
                            "單次下調上限": f"{_cc['max_drop_pct']}%" if (_cc["safety_mode"] == "allow_both" and _cc["max_drop_on"]) else "不適用",
                            "ND／零銷舊品": "不歸零" if _cc["safety_mode"] == "increase_only" else "歸零",
                        })
                    st.dataframe(pd.DataFrame(_cmp_rows), hide_index=True, width="stretch")

        # ── 必核事實項：報表數據截止日期（精簡列）──
        _dt_c1, _dt_c2 = st.columns([2, 3], vertical_alignment="bottom")
        with _dt_c1:
            mtd_date = st.date_input(
                "📅 報表數據截止日期（預設昨日）",
                value=datetime.now().date() - timedelta(days=1),
                key="ss_mtd_date",
                help="請選擇所上載 I14 報表的數據截止日期（通常為昨日），用作判斷貨品是否 90 日內上市的新品，以及推算當月銷售進度。",
            )
        mtd_days = mtd_date.day
        month_total_days = calendar.monthrange(mtd_date.year, mtd_date.month)[1]
        with _dt_c2:
            st.caption(f"已選截止日期：**{mtd_date}**（本月已過 {mtd_days}／{month_total_days} 日；用於判斷 90 日內新品及報表對照欄）")

        # ── 摺疊區 1：指定全線總量分配（Target Safety，由特別情境卡可一鍵展開）──
        with st.expander(
            "🎯 指定全線總量分配（Target Safety，推廣／陳列用，選用）",
            expanded=bool(st.session_state.get("ss_target_expanded", False)),
        ):
            st.caption(
                "**何時使用**：如公司因應推廣期或大堆頭陳列，指定某件貨品**全線合計**須設定多少件安全庫存，"
                "可在此輸入該貨品的總件數，系統會自動分派到每間可補貨（RF）店舖。\n\n"
                "**分配原則**：50% 按過去 90 日銷量佔比、50% 按現有安全庫存佔比平均分配並取整，確保各店加總完全等於指定總數。"
                "已停補貨（ND）店舖不參與分配；未列於清單內的貨品仍按上方情境公式計算。指定總量屬公司指令，不受「只可增加」限制。"
            )

            st.markdown("**方法一：上載 Target 清單（每個 SKU 一列）**")
            _ss_target_file = st.file_uploader(
                "📄 上載 Target 清單（.xlsx／.xls／.csv）",
                type=["xlsx", "xls", "csv"],
                key="ss_target_file",
                help=(
                    "欄位：Brand、SKU、SKU Desc、Vendor MC、Buyer、現時Safety、我想輸入的Safety Qty。"
                    "只有 SKU 與「我想輸入的Safety Qty」為必要；數量填該 SKU 的全線合計（不是每店）。"
                    "「現時Safety」只作核對，不參與計算。系統會自動辨認欄名（空白、全半形、括號寫法不拘）。"
                ),
            )
            _ss_target_file_df = None
            _ss_target_file_src = ""
            _ss_target_upload_invalid = False
            if _ss_target_file is not None:
                try:
                    _ss_target_file_df, _ss_tf_warnings = _ssr_read_target_file(
                        _ss_target_file.getvalue(), _ss_target_file.name
                    )
                except Exception as _ss_tf_err:
                    st.error(f"❌ Target 清單讀取失敗：{_ss_tf_err}")
                    _ss_target_file_df = None
                    _ss_target_upload_invalid = True
                else:
                    for _w in _ss_tf_warnings:
                        st.warning(_w)
                    if _ss_target_file_df is None or _ss_target_file_df.empty:
                        st.caption("⚠️ 上載清單沒有可用的 Target SKU；請修正後重新上載，或移除該檔案。")
                        _ss_target_file_df = None
                        _ss_target_upload_invalid = True
                    else:
                        _ss_tf_total = int(_ss_target_file_df["Target Safety (全線合計)"].sum())
                        st.caption(
                            f"已讀取 **{len(_ss_target_file_df):,} 個 SKU**，目標合計 **{_ss_tf_total:,} 件**；"
                            f"識別欄位：{'、'.join(str(c) for c in _ss_target_file_df.columns)}。"
                        )
                        st.dataframe(_ss_target_file_df.head(20), hide_index=True, width="stretch")
                        if len(_ss_target_file_df) > 20:
                            st.caption(f"（只預覽前 20 列，實際讀取 {len(_ss_target_file_df):,} 列）")

                        try:
                            _cur_key = f"{st.session_state.get('last_uploaded_key')}|{len(df_input)}"
                            if st.session_state.get("ss_target_cur_key") != _cur_key:
                                _sku_txt = (
                                    df_input["SKU"].astype(str).str.strip()
                                    .str.replace(r"\.0$", "", regex=True)
                                )
                                _adj_col = _resolve_column_name(
                                    "Adj. Safety Stock", set(df_input.columns)
                                )
                                _z_ser = (
                                    _safe_numeric(df_input[_adj_col]) if _adj_col
                                    else pd.Series(0, index=df_input.index)
                                )
                                _totals = _z_ser.groupby(_sku_txt).sum()
                                st.session_state["ss_target_cur_key"] = _cur_key
                                st.session_state["ss_target_cur_totals"] = _totals.to_dict()
                                st.session_state["ss_target_cur_skus"] = set(_totals.index)
                            _cur_totals = st.session_state.get("ss_target_cur_totals") or {}
                            _cur_skus = st.session_state.get("ss_target_cur_skus") or set()

                            _ss_file_skus = list(_ss_target_file_df["SKU"].astype(str))
                            _ss_miss = sorted({s for s in _ss_file_skus if s not in _cur_skus})
                            st.caption(
                                f"SKU 核對：**{len(_ss_file_skus) - len(_ss_miss)}／{len(_ss_file_skus)}** 個在本次資料找到"
                                + (f"；**{len(_ss_miss)} 個找不到**（不會分配，見下）" if _ss_miss else "")
                            )
                            if _ss_miss:
                                with st.expander(f"⚠️ {len(_ss_miss)} 個 SKU 在本次資料找不到", expanded=False):
                                    st.write("、".join(_ss_miss[:100]) + ("…" if len(_ss_miss) > 100 else ""))
                                    st.caption("請核對 SKU 寫法；若該 SKU 全線為 ND 或已被 Shop Nature 篩選剔除，亦會找不到。")

                            if _SSR_TARGET_FILE_CURRENT_COLUMN in _ss_target_file_df.columns:
                                _cmp = _ss_target_file_df[["SKU", _SSR_TARGET_FILE_CURRENT_COLUMN]].copy()
                                _cmp["本次資料合計"] = _cmp["SKU"].map(_cur_totals)
                                _cmp["差異"] = _cmp[_SSR_TARGET_FILE_CURRENT_COLUMN] - _cmp["本次資料合計"]
                                _diff = _cmp[_cmp["差異"].abs() >= 1]
                                st.caption(
                                    f"現時Safety 核對：檔案合計 **{int(_ss_target_file_df[_SSR_TARGET_FILE_CURRENT_COLUMN].sum()):,} 件**、"
                                    f"本次資料合計 **{int(_cmp['本次資料合計'].sum()):,} 件**；"
                                    f"**{len(_diff)} 個不同**"
                                    + ("（可能來自不同快照，建議先核對）" if len(_diff) else "（一致）")
                                )
                                if len(_diff):
                                    with st.expander(f"⚠️ {len(_diff)} 個 SKU 的現時Safety 與本次資料不同", expanded=False):
                                        _diff_sorted = _diff.reindex(
                                            _diff["差異"].abs().sort_values(ascending=False).index
                                        )
                                        st.dataframe(_diff_sorted.head(50), hide_index=True, width="stretch")
                                        if len(_diff) > 50:
                                            st.caption(f"（只列差異最大的 50 個，實際 {len(_diff)} 個）")
                        except Exception:
                            pass
                        _ss_target_file_src = "上載清單"

            st.markdown("**方法二：直接填寫（自動帶入來源檔的 SKU）**")
            _ss_target_df = None
            if _ss_target_file_df is not None:
                st.caption("已上載清單，下表不再顯示；如要改用表格填寫，請先移除上載檔案。")
            else:
                _ss_tpl_key = f"{st.session_state.get('last_uploaded_key')}|{len(df_input)}|tpl"
                if st.session_state.get("ss_target_tpl_key") != _ss_tpl_key:
                    st.session_state["ss_target_tpl"] = _build_combined_target_template(df_input)
                    st.session_state["ss_target_tpl_key"] = _ss_tpl_key
                _ss_template = st.session_state.get("ss_target_tpl")
                if _ss_template is None or _ss_template.empty:
                    _ss_template = pd.DataFrame({
                        "Brand": [""], "SKU": [""], "SKU Desc": [""], "Vendor MC": [""],
                        "Buyer": [""], "現時Safety Qty": [0], "Target Safety (全線合計)": [0],
                    })
                    st.caption("來源檔沒有可用的 SKU，請直接在表格輸入。")
                elif len(_ss_template) > 1000:
                    st.warning(
                        f"共 {len(_ss_template):,} 個 SKU，表格較大，載入與編輯會較慢；"
                        "建議改用方法一上載清單。"
                    )
                else:
                    st.caption(
                        f"已自動帶入 **{len(_ss_template):,} 個 SKU**（Brand／SKU／SKU Desc／Vendor MC／Buyer／"
                        "現時Safety Qty）；只需在最後一欄填「Target Safety (全線合計)」。"
                    )
                _ss_dropped = int((getattr(_ss_template, "attrs", {}) or {}).get("dropped_rows", 0) or 0)
                if _ss_dropped:
                    st.caption(
                        f"已略過 **{_ss_dropped:,} 列**空白／Total 合計／Applied filters 註腳列（不納入填寫表）。"
                    )
                _ss_target_df = st.data_editor(
                    _ss_template,
                    hide_index=True,
                    num_rows="dynamic",
                    width="stretch",
                    height=420,
                    key="ss_target_editor",
                    disabled=[c for c in _ss_template.columns if c not in ("SKU", "Target Safety (全線合計)")],
                    column_config={
                        "SKU": st.column_config.TextColumn("SKU", width="small"),
                        "SKU Desc": st.column_config.TextColumn("SKU Desc", width="large"),
                        "Buyer": st.column_config.TextColumn("Buyer", width="medium"),
                        "現時Safety Qty": st.column_config.NumberColumn(
                            "現時Safety Qty", format="%d", width="small",
                            help="該 SKU 在本次資料全部店舖的 Safety 合計（只作參考，不參與計算）",
                        ),
                        "Target Safety (全線合計)": st.column_config.NumberColumn(
                            "Target Safety (全線合計)",
                            min_value=0, step=1, format="%d", width="medium",
                            help="該 SKU 在全線 RF 店的 Safety 合計件數（不是每店件數）；填 0 或留空即不啟用",
                        ),
                    },
                )
        _ss_target_map = {}
        if _ss_target_file_df is not None and len(_ss_target_file_df):
            _ss_target_map = {
                str(_row["SKU"]): int(_row["Target Safety (全線合計)"])
                for _, _row in _ss_target_file_df.iterrows()
            }
        elif _ss_target_df is not None and len(_ss_target_df):
            _ss_qty = pd.to_numeric(
                _ss_target_df["Target Safety (全線合計)"], errors="coerce"
            ).fillna(0)
            _ss_picked = _ss_target_df[_ss_qty > 0]
            for _sku_val, _qty_val in zip(
                _ss_picked["SKU"].astype(str).str.strip(), _ss_qty[_ss_qty > 0].astype(int)
            ):
                if _sku_val and _sku_val.lower() != "nan":
                    _ss_target_map[_sku_val] = int(_qty_val)
            _ss_target_file_src = "表格填寫（自動帶入 SKU）"
        if _ss_target_map:
            st.caption(
                f"🎯 已指定 **{len(_ss_target_map)} 個 SKU**（{_ss_target_file_src}），"
                f"合計 **{sum(_ss_target_map.values()):,} 件**；其餘 SKU 按所選情境計算。"
            )

        # ── 摺疊區 2：自訂／進階微調（所有原有技術參數均保留於此，日常無須展開）──
        _custom_exp_label = (
            f"✏️ 自訂／進階微調（已微調：{'、'.join(_ss_status['changed_fields'])}；點此檢視或修改）"
            if _ss_status["is_modified"]
            else "✏️ 自訂／進階微調（選用，日常無須展開：方向、計算方式、目標天數、保護開關、店舖範圍）"
        )
        with st.expander(_custom_exp_label, expanded=False):
            st.caption("以上情境卡已自動帶入全套建議參數；如需個別微調，可於下方修改，情境標籤會即時標示為「自訂微調」。")

            st.markdown("**A. 核心計算設定**")
            SAFETY_MODE_OPTIONS = ["只可增加", "可加可減"]
            safety_mode = st.radio(
                "🔒 1. 安全庫存調整方向",
                options=SAFETY_MODE_OPTIONS,
                horizontal=True,
                key="ss_safety_mode",
                help="只可增加：只調高安全庫存不足的貨品，不會削減任何現有設定（ND 店舖亦不會被調高）。"
                     "可加可減：同時調低安全庫存過高的貨品；已停補貨（ND）或過去 90 日零銷量的舊品會建議歸零（上市 90 日內新品除外）。",
            )
            safety_mode_value = "increase_only" if safety_mode == "只可增加" else "allow_both"

            _ss_basis_label = st.radio(
                "📐 2. 安全庫存計算方式",
                options=list(_SS_BASIS_OPTIONS),
                horizontal=True,
                key="ss_safety_basis",
                help="• 周轉天數（預設）：按「日均銷量 × 目標天數」計算，最簡單直觀。\n"
                     "• 月銷倍率（舊版）：沿用舊版上限／底線百分比公式，方便與過往報表對帳。\n"
                     "• 雙基準包絡：同時比較「周轉天數」與「月銷倍率」，取較高者（較保守、防缺貨優先）。\n"
                     "• 服務水平（統計）：在周轉天數基礎上，按過去三個月銷量波動額外加設安全緩衝，適合銷量忽高忽低的貨品。",
            )
            _ss_safety_basis = _SS_BASIS_OPTIONS[_ss_basis_label]
            _ss_days_disabled = (_ss_safety_basis == "rate")

            _ss_service_key = float(st.session_state.get("ss_service_level", 95.0))
            if _ss_safety_basis == "service":
                _ss_service_key = st.selectbox(
                    "🎯 目標不缺貨比率（服務水平）",
                    options=list(_SS_SERVICE_LEVEL_OPTIONS),
                    format_func=lambda v: _SS_SERVICE_LEVEL_OPTIONS[v],
                    key="ss_service_level",
                    help="比率越高，系統額外預留的緩衝件數越多，越不易缺貨但佔用庫存亦較高；建議由 90% 或 95% 開始試用。",
                )

            if _ss_safety_basis in ("rate", "envelope"):
                col_os1, col_os2, col_os3 = st.columns(3)
                with col_os1:
                    os_rate_tourist = st.slider("Overstock 上限比率 - Tourist (%)", 0, 100, step=1, key="os_tourist_cb")
                with col_os2:
                    os_rate_mix = st.slider("Overstock 上限比率 - Mix (%)", 0, 100, step=1, key="os_mix_cb")
                with col_os3:
                    os_rate_non_tourist = st.slider("Overstock 上限比率 - Non Tourist (%)", 0, 100, step=1, key="os_non_tourist_cb")
                col_oos1, col_oos2, col_oos3 = st.columns(3)
                with col_oos1:
                    oos_rate_tourist = st.slider("OOS 底線比率 - Tourist (%)", 0, 100, step=1, key="oos_tourist_cb")
                with col_oos2:
                    oos_rate_mix = st.slider("OOS 底線比率 - Mix (%)", 0, 100, step=1, key="oos_mix_cb")
                with col_oos3:
                    oos_rate_non_tourist = st.slider("OOS 底線比率 - Non Tourist (%)", 0, 100, step=1, key="oos_non_tourist_cb")
            else:
                os_rate_tourist = int(st.session_state.get("os_tourist_cb", int(round(_SSR_RATES_OVERSTOCK_DEFAULT["tourist"] * 100))))
                os_rate_mix = int(st.session_state.get("os_mix_cb", int(round(_SSR_RATES_OVERSTOCK_DEFAULT["mix"] * 100))))
                os_rate_non_tourist = int(st.session_state.get("os_non_tourist_cb", int(round(_SSR_RATES_OVERSTOCK_DEFAULT["default"] * 100))))
                oos_rate_tourist = int(st.session_state.get("oos_tourist_cb", int(round(_SSR_RATES_OOS_DEFAULT["tourist"] * 100))))
                oos_rate_mix = int(st.session_state.get("oos_mix_cb", int(round(_SSR_RATES_OOS_DEFAULT["mix"] * 100))))
                oos_rate_non_tourist = int(st.session_state.get("oos_non_tourist_cb", int(round(_SSR_RATES_OOS_DEFAULT["default"] * 100))))

            st.markdown("**🎯 3. 各類店舖目標周轉天數（可調範圍 5–21 日）**")
            if _ss_days_disabled:
                st.caption("現時選用了「月銷倍率 (X/Y)」，以下天數只作報表對照參考，不影響建議值。")
            _ss_sd_cols = st.columns(3)
            with _ss_sd_cols[0]:
                _ss_sd_tourist = st.number_input(
                    "🧳 Tourist 店舖 (日)", min_value=_SSR_SAFETY_DAYS_MIN, max_value=_SSR_SAFETY_DAYS_MAX,
                    step=1, key="ss_sd_tourist",
                    help="遊客區店舖希望保留的安全庫存日數，預設 10 日（可調範圍 5–21 日）。",
                    disabled=_ss_days_disabled,
                )
            with _ss_sd_cols[1]:
                _ss_sd_mix = st.number_input(
                    "🔀 Mix 店舖 (日)", min_value=_SSR_SAFETY_DAYS_MIN, max_value=_SSR_SAFETY_DAYS_MAX,
                    step=1, key="ss_sd_mix",
                    help="混合型店舖希望保留的安全庫存日數，預設 9 日（可調範圍 5–21 日）。",
                    disabled=_ss_days_disabled,
                )
            with _ss_sd_cols[2]:
                _ss_sd_nt = st.number_input(
                    "🏪 Non Tourist 店舖 (日)", min_value=_SSR_SAFETY_DAYS_MIN, max_value=_SSR_SAFETY_DAYS_MAX,
                    step=1, key="ss_sd_nt",
                    help="本地／其他類型店舖希望保留的安全庫存日數，預設 7 日（可調範圍 5–21 日）。",
                    disabled=_ss_days_disabled,
                )
            _ss_safety_days = {
                "Tourist": int(_ss_sd_tourist), "Mix": int(_ss_sd_mix), "Non Tourist": int(_ss_sd_nt),
            }

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            st.markdown("**B. 保護與微調開關**")
            _ss_momentum_on = st.checkbox(
                "啟用近期銷量趨勢微調（反映升跌勢）",
                key="ss_momentum_on",
                help="比較最近兩個月與前兩個月的銷量變化：銷量正在上升的貨品會適度調高建議量，下滑的會適度調低，避免 90 日平均反應過慢。",
            )
            _ss_momentum_bounds = (0.7, 1.3)
            if _ss_momentum_on:
                _ss_momentum_bounds = st.slider(
                    "趨勢微調上下限（倍數）",
                    min_value=0.5, max_value=1.5, step=0.05,
                    key="ss_momentum_bounds",
                    help="限制最大調整幅度，避免單月促銷或退貨造成過度波動。預設 0.7–1.3 代表最多下調 30% 或上調 30%。",
                )
            _ss_band_floor_on = st.checkbox(
                "按銷量高低分級設定保底件數（受貨倉 MOQ 2 件操作影響，有銷量店舖最低保底 3 件）",
                key="ss_band_floor_on",
                help="同一貨品按各店舖銷量高低分別設定最低保底件數（預設高銷 5 件、中銷 3 件、低銷 3 件、零銷 0 件）。受貨倉補貨操作及 MOQ 2 件影響，有銷量店舖保底不得少於 3 件，否則 SOH 跌至 0 件才會補貨。",
            )
            _ss_band_floor = {}
            if _ss_band_floor_on:
                _bf1, _bf2, _bf3 = st.columns(3)
                with _bf1:
                    _bf_high = st.number_input("高銷店舖最低件數", _SSR_BAND_FLOOR_MIN_ACTIVE, 20, step=1, key="ss_bf_high")
                with _bf2:
                    _bf_mid = st.number_input("中銷店舖最低件數", _SSR_BAND_FLOOR_MIN_ACTIVE, 20, step=1, key="ss_bf_mid")
                with _bf3:
                    _bf_low = st.number_input("低銷店舖最低件數", _SSR_BAND_FLOOR_MIN_ACTIVE, 20, step=1, key="ss_bf_low")
                _ss_band_floor = {
                    "高銷": int(_bf_high), "中銷": int(_bf_mid), "低銷": int(_bf_low), "零銷": 0,
                }

            _ss_deadband_on = st.checkbox(
                "啟用變動緩衝帶（細微變動視為不變）",
                key="ss_deadband_on",
                help="當 |建議值 − 現時值| ≤ 設定件數時維持現有安全庫存，減少店舖細碎調整。ND 歸零、零銷量退場及公司指定總量分配不受此限制。",
            )
            _ss_deadband_units = 0
            if _ss_deadband_on:
                _ss_deadband_units = int(st.number_input(
                    "緩衝帶件數（±件內視為不變）",
                    min_value=1, max_value=20, step=1,
                    key="ss_deadband_units",
                    help="例如設為 1 件時，原本需增加或減少 1 件的貨品將維持現時設定。",
                ))

            _ss_max_drop_on = st.checkbox(
                "限制單次下調幅度上限（保留原公式建議件數，由用家決定最終數字）",
                key="ss_max_drop_on",
                help="只適用於「可加可減」模式下的一般公式列：單次減幅不會超過所設百分比（預設 60%），並會於 RAW「原公式建議 Safety」「下調上限提示」及店舖問題 SKU 註明原本公式建議件數，供用家決定最終數字。ND 歸零、零銷量退場及指定總量分配不受此限制。",
            )
            _ss_max_drop_pct = None
            if _ss_max_drop_on:
                _ss_max_drop_pct_ui = st.slider(
                    "單次最大下調幅度 (%)",
                    min_value=10, max_value=90, step=5,
                    key="ss_max_drop_pct",
                    help="預設 60%：例如現時 Safety 為 10 件、原公式建議為 3 件（減幅 70%），系統會暫調至 4 件（減幅 60%），同時提示原本想改到 3 件。",
                )
                _ss_max_drop_pct = _ss_max_drop_pct_ui / 100.0

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            st.markdown("**C. 店舖範圍篩選**")
            selected_shop_natures = st.multiselect(
                "🏷️ 只處理指定店舖性質（Shop Nature）",
                options=SHOP_NATURE_OPTIONS,
                default=SHOP_NATURE_OPTIONS,
                key="ss_natures",
                help="預設處理全部店舖；如只想檢視個別類型（例如只看 Tourist），可取消其他選項。Non Tourist 同時包含「Other」類型店舖。",
            )

        # ── 摺疊區 3：報表顯示設定（與 Safety 建議無關，獨立分層免干擾）──
        with st.expander("🗂️ 報表顯示設定（選用，只影響摘要分組與分類統計，不影響 Safety 建議）", expanded=False):
            _ss_dim_label = st.radio(
                "摘要報表分組方式（分類維度）",
                options=list(_DIMENSION_OPTIONS),
                index=0,
                horizontal=True,
                key="ss_dim",
                help="只影響 SUMMARY 工作表交叉表的分組顯示方式，不會改變安全庫存建議數值。" + _DIMENSION_HELP_COMMON,
            )
            _ss_dimension = _DIMENSION_OPTIONS[_ss_dim_label]
            _ss_sales_oos, _ss_sales_over, _ss_sales_minu = _sales_threshold_inputs("ss")

        rates_overstock = {
            "tourist": os_rate_tourist / 100.0,
            "mix": os_rate_mix / 100.0,
            "default": os_rate_non_tourist / 100.0,
        }
        rates_oos = {
            "tourist": oos_rate_tourist / 100.0,
            "mix": oos_rate_mix / 100.0,
            "default": oos_rate_non_tourist / 100.0,
        }

        # ── 步驟 2：清晰計算邏輯與預計結果確認卡（100% 讀取實際參數，絕不與設定脫節）──
        _live_params = {
            "safety_mode": safety_mode_value,
            "safety_basis": _ss_safety_basis,
            "safety_days": dict(_ss_safety_days),
            "rates_overstock": dict(rates_overstock),
            "rates_oos": dict(rates_oos),
            "service_level": _ss_service_key,
            "demand_momentum": bool(_ss_momentum_on),
            "momentum_bounds": tuple(_ss_momentum_bounds),
            "band_floor_on": bool(_ss_band_floor_on),
            "band_floor": dict(_ss_band_floor) if _ss_band_floor_on else {"高銷": 5, "中銷": 3, "低銷": 3, "零銷": 0},
            "deadband_on": bool(_ss_deadband_on),
            "deadband_units": int(_ss_deadband_units),
            "max_drop_on": bool(_ss_max_drop_on),
            "max_drop_pct": int(round(_ss_max_drop_pct * 100)) if _ss_max_drop_pct is not None else 60,
            "target_sku_count": len(_ss_target_map),
            "target_total_qty": int(sum(_ss_target_map.values())) if _ss_target_map else 0,
        }
        _ss_status = ssr_resolve_scenario_status(
            _live_params,
            st.session_state.get("ss_scenario_key"),
            _SSR_SCENARIO_PRESETS,
        )
        _sel_sc_key = _ss_status["matched_key"]
        _ss_scenario_label = _ss_status["label"]
        _logic_info = ssr_build_logic_and_expectation(_live_params)

        with st.container(border=True):
            _hdr_l, _hdr_r = st.columns([4.8, 1.2], vertical_alignment="center")
            with _hdr_l:
                _when_txt = (
                    f"適用時機：{_SSR_SCENARIO_PRESETS[_sel_sc_key].get('when', '')}"
                    if _sel_sc_key else (
                        f"已微調項目：{'、'.join(_ss_status['changed_fields'])}"
                        if _ss_status["is_modified"] else "已自訂計算參數"
                    )
                )
                _hdr_bg = "#FFFBEB" if _ss_status["is_modified"] else "#F0F9FF"
                _hdr_bd = "#FDE68A" if _ss_status["is_modified"] else "#BAE6FD"
                _hdr_fg = "#92400E" if _ss_status["is_modified"] else "#0C4A6E"
                st.markdown(
                    f"""
                    <div style="background:{_hdr_bg}; border:1px solid {_hdr_bd}; border-radius:10px; padding:10px 14px; margin-bottom:4px;">
                        <div style="font-size:15px; font-weight:700; color:{_hdr_fg};">
                            📋 步驟 2：目前套用 — {html.escape(_ss_scenario_label)}
                        </div>
                        <div style="font-size:13px; color:#334155; margin-top:2px;">{html.escape(_when_txt)}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with _hdr_r:
                _can_reset_ss = bool(_ss_status["is_modified"] and _ss_status["base_key"])
                st.button(
                    "↩️ 恢復情境預設",
                    key="ss_sc_btn_reset_base",
                    type="secondary",
                    width="stretch",
                    disabled=not _can_reset_ss,
                    on_click=_apply_ssr_scenario_key,
                    args=(_ss_status.get("base_key") or "normal",),
                    help="還原為所選情境的原始建議參數。",
                )

            _col_logic, _col_exp = st.columns([3, 2])
            with _col_logic:
                st.markdown("**📐 計算邏輯（系統如何得出建議）**")
                for _i, _step_md in enumerate(_logic_info["formula_steps"], 1):
                    st.markdown(f"{_i}. {_step_md}")
                st.info(f"💡 **具體例子**：{_logic_info['worked_example']}")
            with _col_exp:
                st.markdown("**🎯 規則預計結果**")
                for _exp_md in _logic_info["rule_expectation"]:
                    st.markdown(f"- {_exp_md}")
                if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS):
                    st.markdown(f"- **店舖範圍篩選**：只處理 **{'、'.join(selected_shop_natures) or '未選'}**。")
                if _ss_dimension != "nature":
                    st.markdown(f"- **報表分組方式**：SUMMARY 交叉表按 **{_ss_dim_label}** 分組（不影響建議數值）。")

        # ── 步驟 3：執行前本檔試算預計結果（≤ 3 萬列自動試算，> 3 萬列按鈕觸發）──
        _ss_preview_key = (
            str(st.session_state.get("last_uploaded_key") or ""),
            int(len(df_input)),
            tuple(sorted(selected_shop_natures)),
            tuple(sorted((k, round(float(v), 6)) for k, v in rates_overstock.items())),
            tuple(sorted((k, round(float(v), 6)) for k, v in rates_oos.items())),
            int(mtd_days),
            int(month_total_days),
            str(mtd_date),
            str(safety_mode_value),
            str(_ss_safety_basis),
            tuple(sorted((k, int(v)) for k, v in _ss_safety_days.items())),
            float(_ss_service_key),
            bool(_ss_momentum_on),
            tuple(round(float(x), 4) for x in (_ss_momentum_bounds or (0.7, 1.3))),
            tuple(sorted((k, int(v)) for k, v in (_ss_band_floor or {}).items())),
            int(_ss_deadband_units),
            round(float(_ss_max_drop_pct), 4) if _ss_max_drop_pct is not None else None,
            int(_ss_sales_oos),
            int(_ss_sales_over),
            int(_ss_sales_minu),
            tuple(sorted((str(k), int(v)) for k, v in (_ss_target_map or {}).items())),
        )

        def _run_ssr_preview_transform():
            _pt0 = time.time()
            _p_sum, _p_raw, _p_cats, _p_warns = transform_combined(
                df_input,
                shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                rates_overstock=rates_overstock,
                rates_oos=rates_oos,
                mtd_days=mtd_days,
                month_total_days=month_total_days,
                safety_mode=safety_mode_value,
                ref_date=mtd_date,
                sales_oos_days=_ss_sales_oos,
                sales_overstock_days=_ss_sales_over,
                sales_overstock_min_units=_ss_sales_minu,
                safety_basis=_ss_safety_basis,
                safety_days=_ss_safety_days,
                target_safety=_ss_target_map or None,
                service_level=_ss_service_key,
                demand_momentum=_ss_momentum_on,
                momentum_bounds=_ss_momentum_bounds,
                band_floor=_ss_band_floor or None,
                deadband_units=_ss_deadband_units,
                max_drop_pct=_ss_max_drop_pct,
            )
            _p_elapsed = time.time() - _pt0
            _p_stats = ssr_summarize_preview_raw(_p_raw, _p_warns)
            st.session_state["ss_preview_cache"] = {
                "key": _ss_preview_key,
                "summary_df": _p_sum,
                "raw_df": _p_raw,
                "categories": _p_cats,
                "warnings": _p_warns,
                "stats": _p_stats,
                "elapsed": _p_elapsed,
            }

        _p_cache = st.session_state.get("ss_preview_cache")
        _p_hit = isinstance(_p_cache, dict) and (_p_cache.get("key") == _ss_preview_key)
        _low_mem = _is_low_memory_mode()
        _is_auto_preview = (not _low_mem) and (len(df_input) <= SSR_AUTO_PREVIEW_MAX_ROWS)

        with st.container(border=True):
            st.markdown("**🔍 步驟 3：執行前本檔試算預計結果（與正式執行同一引擎）**")
            if not _p_hit:
                if _is_auto_preview:
                    try:
                        with st.spinner("正在按目前情境試算本檔預計結果..."):
                            _run_ssr_preview_transform()
                        _p_cache = st.session_state.get("ss_preview_cache")
                        _p_hit = True
                    except Exception as _pe:
                        st.warning(f"⚠️ 執行前試算暫時未能完成（{_pe}），仍可直接按下方按鈕執行完整分析。")
                else:
                    if _low_mem:
                        st.caption(
                            f"⚡ 低記憶體模式：本檔共 **{len(df_input):,} 列**，為節省記憶體不自動試算；"
                            "可按下方按鈕試算預計結果，或直接執行完整報表。"
                        )
                    else:
                        st.caption(
                            f"本檔共 **{len(df_input):,} 列**（超過 {SSR_AUTO_PREVIEW_MAX_ROWS:,} 列自動試算門檻）；"
                            "為免切換情境卡時延遲，可按下方按鈕快速試算預計結果，或直接執行完整報表。"
                        )
                    if st.button("🔍 試算本檔預計結果", key="ss_btn_manual_preview", type="secondary"):
                        try:
                            with st.spinner("正在試算本檔預計結果（不產生 Excel）..."):
                                _run_ssr_preview_transform()
                            _p_cache = st.session_state.get("ss_preview_cache")
                            _p_hit = True
                        except Exception as _pe:
                            st.warning(f"⚠️ 執行前試算失敗：{_pe}")

            if _p_hit and _p_cache:
                _ps = _p_cache["stats"]
                _changed_cnt = _ps["up_rows"] + _ps["down_rows"]
                _net_sign = "+" if _ps["net_change"] > 0 else ""
                _net_pct_sign = "+" if _ps["net_pct"] > 0 else ""
                # 顏色約定：正數＝青綠（#0f766e）、負數＝紅（#dc2626）、零／不變＝灰（#64748b）
                _ss_pos_hex, _ss_neg_hex, _ss_mut_hex = "#0f766e", "#dc2626", "#64748b"

                def _ss_sign_cls(_v):
                    if _v > 0:
                        return "ss-num-pos"
                    if _v < 0:
                        return "ss-num-neg"
                    return "ss-num-mut"

                def _ss_signed_txt(_v, _with_plus=True):
                    if _v > 0:
                        return f"+{_v:,}" if _with_plus else f"{_v:,}"
                    return f"{_v:,}"

                st.markdown(
                    """
                    <style>
                    .ss-kpi-card {
                        border: 1px solid #dce4ee;
                        background: #ffffff;
                        border-radius: 12px;
                        padding: 13px 16px;
                        min-height: 136px;
                        height: 100%;
                        box-sizing: border-box;
                        display: flex;
                        flex-direction: column;
                        justify-content: space-between;
                        box-shadow: 0 2px 6px -1px rgba(15, 23, 42, 0.04);
                    }
                    .ss-kpi-label {
                        font-size: 0.82rem;
                        font-weight: 600;
                        color: #475569;
                        line-height: 1.3;
                    }
                    .ss-kpi-value {
                        font-family: 'JetBrains Mono', 'Inter', 'Noto Sans TC', sans-serif;
                        font-size: 1.65rem;
                        font-weight: 700;
                        color: #0f172a;
                        line-height: 1.25;
                        margin: 4px 0 6px;
                        font-variant-numeric: tabular-nums;
                    }
                    .ss-kpi-delta {
                        display: inline-block;
                        align-self: flex-start;
                        font-size: 12px;
                        font-weight: 700;
                        border-radius: 999px;
                        padding: 2px 10px;
                        line-height: 1.45;
                        white-space: normal;
                    }
                    .ss-delta-pos { color: #0f766e; background: #ccfbf1; border: 1px solid #99f6e4; }
                    .ss-delta-neg { color: #b91c1c; background: #fee2e2; border: 1px solid #fecaca; }
                    .ss-delta-mut { color: #475569; background: #f1f5f9; border: 1px solid #e2e8f0; }
                    .ss-preview-table {
                        width: 100%;
                        border-collapse: separate;
                        border-spacing: 0;
                        font-size: 13px;
                        border: 1px solid #dce4ee;
                        border-radius: 10px;
                        overflow: hidden;
                        background: #ffffff;
                        margin-top: 8px;
                    }
                    .ss-preview-table th {
                        background: #f8fafc;
                        color: #475569;
                        font-weight: 600;
                        text-align: left;
                        padding: 9px 14px;
                        border-bottom: 1px solid #e2e8f0;
                        white-space: nowrap;
                    }
                    .ss-preview-table td {
                        padding: 9px 14px;
                        border-bottom: 1px solid #f1f5f9;
                        color: #334155;
                        white-space: nowrap;
                        font-variant-numeric: tabular-nums;
                    }
                    .ss-preview-table tr:last-child td { border-bottom: none; }
                    .ss-num-pos { color: #0f766e; font-weight: 700; }
                    .ss-num-neg { color: #dc2626; font-weight: 700; }
                    .ss-num-mut { color: #94a3b8; font-weight: 600; }
                    .ss-shop-block {
                        font-size: 0.85rem;
                        color: #475569;
                        line-height: 1.7;
                        background: #f8fafc;
                        border: 1px solid #e2e8f0;
                        border-radius: 10px;
                        padding: 10px 14px;
                        margin-top: 10px;
                        height: 100%;
                        box-sizing: border-box;
                    }
                    .ss-shop-block .ss-shop-title {
                        font-size: 0.9rem;
                        font-weight: 700;
                        color: #0f172a;
                        margin-bottom: 4px;
                    }
                    </style>
                    """,
                    unsafe_allow_html=True,
                )

                _up_col = _ss_pos_hex if _ps["up_qty"] > 0 else _ss_mut_hex
                _dn_col = _ss_neg_hex if _ps["down_qty"] < 0 else _ss_mut_hex
                _up_sum = f"+{_ps['up_qty']:,}" if _ps["up_qty"] > 0 else "0"
                _dn_sum = f"{_ps['down_qty']:,}" if _ps["down_qty"] < 0 else "0"
                st.markdown(
                    f"預計改動 **{_changed_cnt:,} 個（店 × SKU）**："
                    f"上調 <b style='color:{_up_col}'>{_ps['up_rows']:,} 個（{_up_sum} 件）</b>、"
                    f"下調 <b style='color:{_dn_col}'>{_ps['down_rows']:,} 個（{_dn_sum} 件）</b>，"
                    f"其餘 <b style='color:{_ss_mut_hex}'>{_ps['unchanged_rows']:,} 個維持不變</b>"
                    f"（試算耗時 {_p_cache['elapsed']:.2f} 秒）。",
                    unsafe_allow_html=True,
                )

                _net_dir = "pos" if _ps["net_change"] > 0 else ("neg" if _ps["net_change"] < 0 else "mut")
                _net_arrow = "↑" if _ps["net_change"] > 0 else ("↓" if _ps["net_change"] < 0 else "→")
                _zero_dir = "neg" if _ps["zeroed_rows"] > 0 else "mut"

                _pm1, _pm2, _pm3, _pm4 = st.columns(4)
                with _pm1:
                    st.markdown(
                        f"""
                        <div class="ss-kpi-card">
                            <div class="ss-kpi-label">▲ 預計上調</div>
                            <div class="ss-kpi-value">{_ps['up_rows']:,} 個</div>
                            <div class="ss-kpi-delta ss-delta-{'pos' if _ps['up_qty'] > 0 else 'mut'}">↑ +{_ps['up_qty']:,} 件</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                with _pm2:
                    st.markdown(
                        f"""
                        <div class="ss-kpi-card">
                            <div class="ss-kpi-label">▼ 預計下調</div>
                            <div class="ss-kpi-value">{_ps['down_rows']:,} 個</div>
                            <div class="ss-kpi-delta ss-delta-{'neg' if _ps['down_qty'] < 0 else 'mut'}">↓ {_ps['down_qty']:,} 件</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                with _pm3:
                    _zero_txt = f"涉 {_ps['zeroed_qty']:,} 件" if _ps["zeroed_rows"] > 0 else "無清零"
                    st.markdown(
                        f"""
                        <div class="ss-kpi-card">
                            <div class="ss-kpi-label">🧹 預計歸零</div>
                            <div class="ss-kpi-value">{_ps['zeroed_rows']:,} 個</div>
                            <div class="ss-kpi-delta ss-delta-{_zero_dir}">{_zero_txt}</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                with _pm4:
                    st.markdown(
                        f"""
                        <div class="ss-kpi-card">
                            <div class="ss-kpi-label">📦 全線 Safety 合計</div>
                            <div class="ss-kpi-value">{_ps['rec_total']:,} 件</div>
                            <div class="ss-kpi-delta ss-delta-{_net_dir}">{_net_arrow} {_net_sign}{_ps['net_change']:,} 件（{_net_pct_sign}{_ps['net_pct']:.1f}%，現有 {_ps['cur_total']:,}）</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

                if _ps["by_nature"]:
                    _nat_tr = []
                    for _nr in _ps["by_nature"]:
                        _up_q = _nr["up_qty"]
                        _dn_q = _nr["down_qty"]
                        _net_c = _nr["net_change"]
                        _up_q_txt = f"+{_up_q:,}" if _up_q > 0 else "0"
                        _dn_q_txt = f"{_dn_q:,}" if _dn_q != 0 else "0"
                        _net_txt = _ss_signed_txt(_net_c)
                        _nat_tr.append(
                            "<tr>"
                            f"<td>{html.escape(str(_nr['nature']))}</td>"
                            f"<td>{_nr['up_rows']:,}</td>"
                            f"<td class='{_ss_sign_cls(_up_q)}'>{_up_q_txt}</td>"
                            f"<td>{_nr['down_rows']:,}</td>"
                            f"<td class='{_ss_sign_cls(_dn_q)}'>{_dn_q_txt}</td>"
                            f"<td>{_nr['unchanged_rows']:,}</td>"
                            f"<td class='{_ss_sign_cls(_net_c)}'>{_net_txt}</td>"
                            "</tr>"
                        )
                    _nat_html = f"""
                        <table class="ss-preview-table">
                            <thead><tr>
                                <th>店舖性質</th><th>上調（個）</th><th>上調件數</th>
                                <th>下調（個）</th><th>下調件數</th><th>維持不變</th><th>淨變動件數</th>
                            </tr></thead>
                            <tbody>{''.join(_nat_tr)}</tbody>
                        </table>
                    """
                    st.markdown(_nat_html, unsafe_allow_html=True)

                if _ps["total_shops"] > 0:
                    _sh_c1, _sh_c2, _sh_c3 = st.columns(3)
                    with _sh_c1:
                        _up_sh_col = _ss_pos_hex if _ps["net_up_shops"] > 0 else _ss_mut_hex
                        _dn_sh_col = _ss_neg_hex if _ps["net_down_shops"] > 0 else _ss_mut_hex
                        st.markdown(
                            f"""
                            <div class="ss-shop-block">
                                <div class="ss-shop-title">店舖層面（共 {_ps['total_shops']:,} 間店）</div>
                                <span style="white-space:nowrap">受影響 <b style="color:#334155">{_ps['affected_shops']:,}</b> 間</span>｜
                                <span style="white-space:nowrap">淨增 <b style="color:{_up_sh_col}">{_ps['net_up_shops']:,}</b> 間</span>｜
                                <span style="white-space:nowrap">淨減 <b style="color:{_dn_sh_col}">{_ps['net_down_shops']:,}</b> 間</span>｜
                                <span style="white-space:nowrap">無變動 <b style="color:{_ss_mut_hex}">{_ps['flat_shops']:,}</b> 間</span>
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                    with _sh_c2:
                        if _ps["top_up_shops"]:
                            _up_lines = "<br>".join(
                                f"{html.escape(str(s['site_code']))} {html.escape(str(s['shop_name']))} "
                                f"<b style='color:{_ss_pos_hex}'>+{s['net_change']:,} 件</b>"
                                f"（{s['changed_skus']} SKU）"
                                for s in _ps["top_up_shops"]
                            )
                            _up_body = _up_lines
                        else:
                            _up_body = "本次無淨增店舖"
                        st.markdown(
                            f"""
                            <div class="ss-shop-block">
                                <div class="ss-shop-title">增幅最大店舖</div>
                                {_up_body}
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                    with _sh_c3:
                        if _ps["top_down_shops"]:
                            _dn_lines = "<br>".join(
                                f"{html.escape(str(s['site_code']))} {html.escape(str(s['shop_name']))} "
                                f"<b style='color:{_ss_neg_hex}'>{s['net_change']:,} 件</b>"
                                f"（{s['changed_skus']} SKU）"
                                for s in _ps["top_down_shops"]
                            )
                            _dn_body = _dn_lines
                        else:
                            _dn_body = "本次無淨減店舖"
                        st.markdown(
                            f"""
                            <div class="ss-shop-block">
                                <div class="ss-shop-title">減幅最大店舖</div>
                                {_dn_body}
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                if _ps["capped_rows"] > 0:
                    st.warning(
                        f"⚠️ 預計有 **{_ps['capped_rows']:,} 個**下調項目受單次下調上限封頂；"
                        "報表會同時保留「原公式建議 Safety」與「下調上限提示」，供用家決定最終數字。"
                    )
                st.caption("＊以上數字代表安全庫存（Safety Stock）設定的預計變動，並非實際銷量或即時存貨變動。")

        _all_site_codes = canonical_site_codes(df_input["Site Code"]) if "Site Code" in df_input.columns else []

        if _ss_target_upload_invalid:
            st.error("🚫 已上載的「Target 清單」讀取失敗或沒有有效資料列：請修正後重新上載，或移除該檔案後再執行。")
        if st.button("⚙️ 執行報表轉換與分析", type="primary", width='stretch',
                     disabled=_ss_target_upload_invalid):
            _prog2 = st.progress(0, text="處理中... 0% | 開始處理...")
            _t0_2 = time.time()

            def _cb(pct, msg):
                _e = time.time() - _t0_2
                _eta2 = (_e / pct) - _e if pct > 0 else 0
                _prog2.progress(min(pct, 1.0), text=f"處理中... {pct*100:.0f}% | {msg} | 已用: {_e:.0f}s | 預計剩餘: {_eta2:.0f}s")

            try:
                def _cb_transform(pct, msg):
                    _cb(0.6 * pct, msg)

                def _cb_excel(pct, msg):
                    _cb(0.6 + 0.4 * pct, msg)

                _exec_cache = st.session_state.get("ss_preview_cache")
                if isinstance(_exec_cache, dict) and (_exec_cache.get("key") == _ss_preview_key):
                    summary_df = _exec_cache["summary_df"]
                    raw_df = _exec_cache["raw_df"]
                    categories = _exec_cache["categories"]
                    _warnings = _exec_cache["warnings"]
                    _cb(0.6, "已沿用本檔試算結果，正在產生 Excel 報表...")
                else:
                    summary_df, raw_df, categories, _warnings = transform_combined(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        rates_overstock=rates_overstock,
                        rates_oos=rates_oos,
                        mtd_days=mtd_days,
                        month_total_days=month_total_days,
                        safety_mode=safety_mode_value,
                        ref_date=mtd_date,
                        sales_oos_days=_ss_sales_oos,
                        sales_overstock_days=_ss_sales_over,
                        sales_overstock_min_units=_ss_sales_minu,
                        safety_basis=_ss_safety_basis,
                        safety_days=_ss_safety_days,
                        target_safety=_ss_target_map or None,
                        service_level=_ss_service_key,
                        demand_momentum=_ss_momentum_on,
                        momentum_bounds=_ss_momentum_bounds,
                        band_floor=_ss_band_floor or None,
                        deadband_units=_ss_deadband_units,
                        max_drop_pct=_ss_max_drop_pct,
                    )
                buf = generate_excel_combined(
                    summary_df, raw_df, categories, progress_callback=_cb_excel,
                    dimension=_ss_dimension,
                    stats={
                        "scenario_label": _ss_scenario_label,
                        "safety_mode": safety_mode_value,
                        "safety_basis": _ss_safety_basis,
                        "safety_days": _ss_safety_days,
                        "service_level": _ss_service_key,
                        "demand_momentum": _ss_momentum_on,
                        "momentum_bounds": _ss_momentum_bounds,
                        "band_floor": dict(_ss_band_floor),
                        "deadband_units": _ss_deadband_units,
                        "max_drop_pct": _ss_max_drop_pct,
                        "target_safety": dict(_ss_target_map),
                        "target_safety_source": _ss_target_file_src,
                        "rates_overstock": rates_overstock,
                        "rates_oos": rates_oos,
                        "mtd_date": str(mtd_date),
                        "mtd_days": mtd_days,
                        "month_total_days": month_total_days,
                        "ref_date": str(mtd_date),
                        "sales_oos_days": _ss_sales_oos,
                        "sales_overstock_days": _ss_sales_over,
                        "sales_overstock_min_units": _ss_sales_minu,
                    },
                    include_raw=_include_raw,
                )
                st.session_state.combined_processed = True
                st.session_state.combined_basis = _ss_safety_basis
                st.session_state.combined_momentum = bool(_ss_momentum_on)
                st.session_state.combined_band_floor = bool(_ss_band_floor)
                st.session_state.combined_summary_df = summary_df
                st.session_state.combined_raw_df = raw_df
                st.session_state.combined_categories = categories
                _store_excel("combined_excel_data", buf)
                st.session_state.combined_warnings = _warnings
                st.session_state.pop("ss_preview_cache", None)
                _release_os_memory()
                st.session_state.combined_dimension = _ss_dimension
                st.session_state.combined_sales_oos_days = _ss_sales_oos
                st.session_state.combined_sales_overstock_days = _ss_sales_over
                st.session_state.combined_sales_overstock_min_units = _ss_sales_minu
                st.session_state.combined_run_time = now_hkt_time_str()
                st.session_state.combined_params_snapshot = {
                    "scenario": _ss_scenario_label,
                    "safety_mode": safety_mode_value,
                    "safety_basis": _ss_safety_basis,
                    "safety_days": dict(_ss_safety_days),
                    "service_level": _ss_service_key,
                    "rates_overstock": dict(rates_overstock or {}),
                    "rates_oos": dict(rates_oos or {}),
                    "target_safety": sorted((str(k), int(v)) for k, v in (_ss_target_map or {}).items()),
                    "dimension": _ss_dimension,
                    "momentum": bool(_ss_momentum_on),
                    "momentum_bounds": tuple(_ss_momentum_bounds) if _ss_momentum_bounds is not None else None,
                    "band_floor": dict(_ss_band_floor or {}),
                    "deadband_units": int(_ss_deadband_units or 0),
                    "max_drop_pct": _ss_max_drop_pct,
                    "sales_oos_days": _ss_sales_oos,
                    "sales_overstock_days": _ss_sales_over,
                    "sales_overstock_min_units": _ss_sales_minu,
                    "mtd_date": str(mtd_date),
                    "shop_natures": sorted(selected_shop_natures),
                }
            except Exception as e:
                _prog2.empty()
                _tb = traceback.format_exc()
                print(f"❌ Safety Stock Review 處理失敗: {e}\n{_tb}")
                st.error(f"❌ Safety Stock Review 處理失敗: {e}\n\n詳細錯誤: {_tb}")
                st.stop()

            _prog2.empty()
            st.success("🎉 Safety Stock Review 報表產生成功！數據彙總已完成。")
            if _warnings:
                for _w in _warnings:
                    st.warning(f"⚠️ {_w}")

        if st.session_state.combined_processed:
            summary_df = st.session_state.combined_summary_df
            raw_df = st.session_state.combined_raw_df
            categories = st.session_state.combined_categories
            excel_data = st.session_state.combined_excel_data
            _ss_om_summary = ssr_om_consult_summary(raw_df)
            _ss_om_sites = set(_ss_om_summary["Site Code"]) if not _ss_om_summary.empty else set()

            _ss_cur_snap = {
                "scenario": _ss_scenario_label,
                "safety_mode": safety_mode_value,
                "safety_basis": _ss_safety_basis,
                "safety_days": dict(_ss_safety_days),
                "service_level": _ss_service_key,
                "rates_overstock": dict(rates_overstock or {}),
                "rates_oos": dict(rates_oos or {}),
                "target_safety": sorted((str(k), int(v)) for k, v in (_ss_target_map or {}).items()),
                "dimension": _ss_dimension,
                "momentum": bool(_ss_momentum_on),
                "momentum_bounds": tuple(_ss_momentum_bounds) if _ss_momentum_bounds is not None else None,
                "band_floor": dict(_ss_band_floor or {}),
                "deadband_units": int(_ss_deadband_units or 0),
                "max_drop_pct": _ss_max_drop_pct,
                "sales_oos_days": _ss_sales_oos,
                "sales_overstock_days": _ss_sales_over,
                "sales_overstock_min_units": _ss_sales_minu,
                "mtd_date": str(mtd_date),
                "shop_natures": sorted(selected_shop_natures),
            }
            _ss_applied_snap = st.session_state.get("combined_params_snapshot") or _ss_cur_snap
            _ss_is_stale = params_snapshot_is_stale(st.session_state.get("combined_params_snapshot"), _ss_cur_snap)

            st.markdown('<div class="section-banner"><h3>📈 Safety Stock 數據分析摘要 (Safety Stock Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            _run_basis_label = {
                "rate": "月銷倍率 (X/Y)", "turnday": "周轉天數 (按 Nature)",
                "envelope": "雙基準包絡 (取較嚴)", "service": "服務水平 (統計)",
                "target": "目標總量重分配 (Target)",
            }.get(st.session_state.get("combined_basis", "turnday"), "周轉天數 (按 Nature)")
            _ss_applied_days = _ss_applied_snap.get("safety_days") or _ss_safety_days
            _ss_applied_dir = "只可增加" if _ss_applied_snap.get("safety_mode") == "increase_only" else "可加可減"
            _ss_applied_dim_lbl = _HYBRID_DIMENSION_LABELS.get(st.session_state.get("combined_dimension") or "nature", "Shop Nature")
            _ss_chips = [
                f"情景：{_ss_applied_snap.get('scenario', '自訂參數')}",
                f"方向：{_ss_applied_dir}",
                f"基準：{_run_basis_label}",
                f"天數：{_ss_applied_days.get('Tourist', 10)}/{_ss_applied_days.get('Mix', 9)}/{_ss_applied_days.get('Non Tourist', 7)}日",
                f"分組：{_ss_applied_dim_lbl}",
            ]
            if st.session_state.get("combined_momentum"):
                _ss_chips.append("已啟用：需求動能調整")
            if st.session_state.get("combined_band_floor"):
                _ss_chips.append("已啟用：銷量帶分級保底")

            render_result_context_bar(
                mode_name="Safety Stock Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=_ss_chips,
                run_time_hkt=st.session_state.get("combined_run_time"),
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
                is_stale=_ss_is_stale,
            )
            _top_download_button(excel_data, "I14 Safety Stock Review", "dl_top_combined", disabled=_ss_is_stale)

            _render_ssr_om_consult_notice(_ss_om_summary)

            _total_row = summary_df[summary_df["Buyer"] == "總計"]
            if _total_row.empty:
                st.error("❌ 摘要資料中未找到總計列，無法顯示分析儀表板。")
                st.stop()
            total_combined = int(_total_row["總計"].values[0])
            total_buyers = len(summary_df[summary_df["Buyer"] != "總計"]["Buyer"].dropna().unique())
            total_brands = len(summary_df[summary_df["Buyer"] != "總計"]["Brand"].dropna().unique())
            total_skus = raw_df["SKU"].dropna().nunique()

            cat_counts = {}
            for cat in categories:
                cat_counts[cat] = int(_total_row[cat].values[0]) if cat in _total_row.columns else 0

            safety_change_total = int(pd.to_numeric(raw_df.get("Safety Qty Change", pd.Series(0, index=raw_df.index)), errors="coerce").fillna(0).sum())

            # 分層 KPI：突出 4 個核心決策數字，覆蓋範圍改以單列輔助條呈現
            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">總 Safety Stock 審查行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_combined:,}</div>
                    <div class="metric-desc">所有 Safety Stock 審查之總計行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">Overstock 分類行數</div>
                    <div class="metric-value" style="color: #d97706;">{int(cat_counts.get(categories[0], 0)):,}</div>
                    <div class="metric-desc">庫存過剩分類行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #be185d;">
                    <div class="metric-title">OOS 分類行數</div>
                    <div class="metric-value" style="color: #be185d;">{int(cat_counts.get(categories[1], 0)):,}</div>
                    <div class="metric-desc">缺貨分類行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                _chg_col = "#0f766e" if safety_change_total > 0 else ("#dc2626" if safety_change_total < 0 else "#475569")
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: {_chg_col};">
                    <div class="metric-title">Safety 調整總量</div>
                    <div class="metric-value" style="color: {_chg_col};">{safety_change_total:+,}</div>
                    <div class="metric-desc">Safety Qty Change 淨總和</div>
                </div>
                """, unsafe_allow_html=True)

            render_secondary_stats_strip([
                ("👤 影響採購 (Buyers)", f"{total_buyers:,} 位"),
                ("🏷️ 影響品牌 (Brands)", f"{total_brands:,} 個"),
                ("📦 影響 SKU", f"{total_skus:,} 款"),
                ("⚖️ Balanced 調整行數", f"{int(cat_counts.get(categories[2], 0)):,} 行"),
            ])

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            selected_site_code = st.selectbox(
                "🏪 選擇 Site Code 檢視明細",
                options=["全部"] + _all_site_codes,
                index=0,
                key="ss_site",
                help="選擇特定 Site Code 過濾「店舖問題 SKU」與「RAW 原始明細」預覽。"
            )

            # 「店舖問題 SKU」只建立一次：分類交叉表 tab 的樞紐分析與店舖問題 SKU tab 的明細表共用
            try:
                _ss_issues = _build_combined_shop_issues(raw_df)
            except Exception:
                _ss_issues = None

            tab3, tab_cross, tab2, tab1, tab4 = st.tabs([
                "⭐ 店舖問題 SKU（建議先看）",
                "🧮 分類交叉表 (SUMMARY)",
                "🏪 By Shop 明細",
                "📋 統計彙總表 (Shop Stock Status)",
                "📄 RAW 原始明細",
            ])

            with tab1:
                render_table_guide_card(
                    "採購人員 × 品牌之 Safety Stock 交叉統計表",
                    sheet_name="Shop Stock Status",
                    granularity="每行 ＝ 1 個 Buyer × Brand 組合",
                    audience="採購主管檢視各品牌庫存異常分佈",
                    scope_text=f"全部店舖彙總（共 {len(summary_df):,} 列；不受單店篩選影響）",
                )
                st.dataframe(summary_df, width='stretch', hide_index=True)

            with tab_cross:
                _ss_applied_dim = st.session_state.get("combined_dimension") or "nature"
                _ss_dim_txt = _HYBRID_DIMENSION_LABELS.get(_ss_applied_dim, "Shop Nature")
                _ss_oos_txt = int(st.session_state.get("combined_sales_oos_days") or _HYBRID_SALES_OOS_DAYS_DEFAULT)
                _ss_over_txt = int(st.session_state.get("combined_sales_overstock_days") or _HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT)
                _ss_minu_txt = int(st.session_state.get("combined_sales_overstock_min_units") or _HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT)
                render_table_guide_card(
                    f"SUMMARY 管理層總覽（按 {_ss_dim_txt} 分組）",
                    sheet_name="SUMMARY",
                    granularity="涵蓋分類交叉、銷量×存貨分佈、影響範圍及 Buyer/店舖樞紐",
                    audience="管理層與採購主管掌握整體調整規模與影響面",
                    scope_text="全線彙總（不受單店篩選影響）",
                )
                st.markdown(f"#### ① Safety Qty Change 分類 × {_ss_dim_txt} 交叉表（列數 / SKU 數 / Safety Qty Change 合計）")
                st.markdown("即為 Excel 匯出檔 SUMMARY 工作表區塊 ③ 之即時數據（只改分組顯示，Safety 建議計算不變）：")
                try:
                    _ss_cross = _build_combined_dimension_cross_tab(raw_df, dimension=_ss_applied_dim)
                except Exception:
                    _ss_cross = None
                if _ss_cross is not None and not _ss_cross.empty:
                    st.dataframe(_ss_cross, width='stretch', hide_index=True)
                    st.caption("增加／減少／不變按「Safety Qty Change」正負分行；非標準 Shop Nature 值（如 Other／空白）不佔分組欄、只計入合計；"
                               "總計列 SKU 數為全表不重複 SKU（同一 SKU 可跨分類）。")
                else:
                    st.info("無符合資料")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                st.markdown("#### ② 銷量 × 存貨分類分佈（統計範圍為全部店舖×SKU 列）")
                try:
                    _ss_sales_block = _build_hybrid_sales_summary(raw_df)
                except Exception:
                    _ss_sales_block = None
                if _ss_sales_block is not None and not _ss_sales_block.empty:
                    st.dataframe(_ss_sales_block, width='stretch', hide_index=True)
                    st.caption(f"分類準則：高銷缺貨＝同 SKU 內屬高銷帶且店舖周轉日數 < {_ss_oos_txt} 日；"
                               f"低銷積壓＝低銷帶且周轉日數 ≥ {_ss_over_txt} 日且庫存 ≥ {_ss_minu_txt} 件；"
                               f"零銷積壓＝P90D 零銷售且庫存 ≥ {_ss_minu_txt} 件；其餘為正常。"
                               "銷量帶按本次上傳資料內同 SKU 排名計算，篩選範圍不同時結果會不同。")
                else:
                    st.info("無符合資料（來源檔缺少「Sold Qty (P90D)」或「Shop Stock Qty (CM)」時不產生銷量存貨分類）")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                st.markdown("#### 影響範圍統計：多少個 Brand／Buyer／店舖有 Safety 設定不足、設定過高或 ND 退場（SUMMARY 區塊 ⑤）")
                try:
                    _ss_impact = _build_combined_impact_summary(raw_df, issues=_ss_issues)
                    _ss_bb_tab = _build_combined_issue_pivot(_ss_issues, "buyer_brand")
                    _ss_shop_tab = _build_combined_issue_pivot(_ss_issues, "shop")
                except Exception:
                    _ss_impact = _ss_bb_tab = _ss_shop_tab = None
                if _ss_impact is not None and not _ss_impact.empty:
                    st.dataframe(_ss_impact, width='stretch', hide_index=True)
                    st.caption("只計「店舖問題 SKU」的需行動列；有任何一列屬該問題類型即計入，同一對象可同時計入多欄；"
                               "「無需行動」＝該表沒有任何列；店舖以 Site Code 計。")
                else:
                    st.info("無符合資料")

                def _ss_show_pivot(table):
                    """樞紐分析表的畫面版：隱藏「層級」欄，Buyer 小計列黃底粗體、總計列淺藍底粗體（與 Excel 匯出相同）。"""
                    if table is None or table.empty:
                        st.info("無符合資料")
                        return
                    view = table.drop(columns=[_SSR_PIVOT_LEVEL_COL]).rename(
                        columns=lambda c: c.replace(" 加總 - Safety Qty Change", " Safety Qty Change")
                    )
                    # Styler.apply 不接受非唯一 index，故以列位置查「層級」
                    levels = table[_SSR_PIVOT_LEVEL_COL].tolist()

                    def _paint(row):
                        level = levels[row.name]
                        if level == "Buyer":
                            return ["background-color: #FFFF99; font-weight: bold"] * len(row)
                        if level == "總計":
                            return ["background-color: #DDEBF7; font-weight: bold"] * len(row)
                        return [""] * len(row)

                    try:
                        st.dataframe(view.style.apply(_paint, axis=1), width='stretch', hide_index=True)
                    except Exception:
                        st.dataframe(view, width='stretch', hide_index=True)

                st.markdown("##### 按 Buyer／Brand 統計（SUMMARY 區塊 ⑥）")
                st.caption("即「店舖問題 SKU」的樞紐分析：列＝Buyer 小計（黃底）＞Brand；欄＝問題類型 × 行數／Safety Qty Change。"
                           "問題類型：Safety 設定不足＝Safety Qty Change > 0；Safety 設定過高＝< 0；"
                           "ND 退場＝Safety Qty Change 為 0 而有 ND 建議或已是 ND")
                _ss_show_pivot(_ss_bb_tab)

                st.markdown("##### 按店舖統計（Site Code／Shop Name；SUMMARY 區塊 ⑦）")
                _ss_show_pivot(_ss_shop_tab)

            with tab2:
                _by_shop_display = None
                try:
                    from transformer import _build_combined_by_shop_summary
                    _by_shop_display = _build_combined_by_shop_summary(raw_df)
                except Exception:
                    pass
                render_table_guide_card(
                    "各店舖層級調整彙總",
                    sheet_name="By Shop",
                    granularity="每行 ＝ 1 間店舖總計",
                    audience="區經理 (OM) 掌握各店舖調整件數與受影響 SKU 數",
                    scope_text=(f"全部店舖彙總（共 {len(_by_shop_display):,} 列）" if _by_shop_display is not None else "全部店舖彙總"),
                )
                if _by_shop_display is not None:
                    _by_shop_show = _by_shop_display.copy()
                    _by_site = (
                        _by_shop_show.get("Site Code", pd.Series("", index=_by_shop_show.index))
                        .fillna("").astype(str).str.strip().str.upper()
                    )
                    _by_inc = pd.to_numeric(
                        _by_shop_show.get(
                            "需增加Safety_SKU數量", pd.Series(0, index=_by_shop_show.index)
                        ),
                        errors="coerce",
                    ).fillna(0)
                    _by_hit = _by_site.isin(_ss_om_sites) & (_by_inc > 0)
                    if bool(_by_hit.any()):
                        _by_ins_at = (
                            list(_by_shop_show.columns).index("OM") + 1
                            if "OM" in _by_shop_show.columns else 0
                        )
                        _by_shop_show.insert(
                            _by_ins_at,
                            "特別提示",
                            np.where(
                                _by_hit.to_numpy(dtype=bool),
                                f"⚠️ 特別留意：{SSR_OM_CONSULT_NOTE}",
                                "",
                            ),
                        )
                    st.dataframe(_by_shop_show, width='stretch', hide_index=True)
                else:
                    st.info("By Shop 明細無法產生，請檢查資料。")

            with tab3:
                _ss_issues_view = _ss_issues
                if _ss_issues_view is not None and not _ss_issues_view.empty and selected_site_code != "全部":
                    _ss_issues_view = filter_by_site_code(_ss_issues_view, selected_site_code)
                _tot_iss = len(_ss_issues) if _ss_issues is not None else 0
                _vis_iss = len(_ss_issues_view) if _ss_issues_view is not None else 0
                _iss_scope = (
                    f"全部店舖（共 {_tot_iss:,} 列需行動）"
                    if selected_site_code == "全部"
                    else f"已篩選 Site Code = {selected_site_code}（顯示 {_vis_iss:,} / {_tot_iss:,} 列）"
                )
                render_table_guide_card(
                    "每間店舖需行動 SKU（問題＋建議方法）",
                    sheet_name="店舖問題 SKU",
                    granularity="每行 ＝ 1 間店舖 × 1 個需行動 SKU",
                    audience="店務同事／區經理優先跟進清單",
                    scope_text=_iss_scope,
                    note="只收錄 Safety 需增加／減少或 ND 退場項目，按店舖與嚴重度排序；受最低 3 件保底影響時附保底原因（舊品零銷量維持 0）。",
                )
                if _ss_issues_view is not None and not _ss_issues_view.empty:
                    _ss_cols = [c for c in _COMBINED_SHOP_ISSUE_COLUMNS if c in _ss_issues_view.columns]
                    _ss_issue_disp = _ss_issues_view[_ss_cols].rename(columns=_display_safety_header).copy()
                    _ss_issue_hit = ssr_om_consult_mask(_ss_issues_view)
                    if bool(_ss_issue_hit.any()):
                        _om_hit_sites = list(dict.fromkeys(
                            str(_v).strip().upper()
                            for _v in _ss_issues_view.loc[_ss_issue_hit, "Site Code"]
                            if str(_v).strip()
                        ))
                        _ss_iss_ins_at = (
                            list(_ss_issue_disp.columns).index("Shop Name") + 1
                            if "Shop Name" in _ss_issue_disp.columns else 0
                        )
                        _ss_issue_disp.insert(
                            _ss_iss_ins_at,
                            "特別提示",
                            np.where(
                                _ss_issue_hit.to_numpy(dtype=bool),
                                f"⚠️ 特別留意：{SSR_OM_CONSULT_NOTE}",
                                "",
                            ),
                        )
                        st.warning(
                            f"⚠️ 本表涉及 {'、'.join(_om_hit_sites)} 建議加大 Safety："
                            "需要特別留意，最好先向相關 OM 查詢。"
                        )
                    _ss_iss_view, _ss_iss_trunc = preview_dataframe(_ss_issue_disp, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_ss_iss_view, width='stretch', hide_index=True)
                    if _ss_iss_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_ss_issue_disp):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無符合資料")

            with tab4:
                _vis_raw_cols = [c for c in raw_df.columns if not str(c).startswith("_")]
                if selected_site_code != "全部" and "Site Code" in raw_df.columns:
                    _site_mask = raw_df["Site Code"].fillna("").astype(str).str.strip() == str(selected_site_code).strip()
                    _filtered_raw_count = int(_site_mask.sum())
                    _filtered_raw_head = raw_df.loc[_site_mask, _vis_raw_cols].head(50)
                else:
                    _filtered_raw_count = len(raw_df)
                    _filtered_raw_head = raw_df[_vis_raw_cols].head(50)
                _raw_scope = (
                    f"預覽前 50 筆／全線共 {len(raw_df):,} 筆（完整見 Excel）"
                    if selected_site_code == "全部"
                    else f"已篩選 Site Code = {selected_site_code}（預覽前 50 筆／該店共 {_filtered_raw_count:,} 筆）"
                )
                render_table_guide_card(
                    "RAW 原始資料庫存明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU（全量明細）",
                    audience="進階核對與樞紐分析",
                    scope_text=_raw_scope,
                )
                st.dataframe(_filtered_raw_head.rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Safety Stock Review_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Safety Stock Review 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
                disabled=_ss_is_stale,
            )
    elif mode == "Safety Stock x NetStock Review":
        _ensure_widget_defaults({
            "hy_ttd": 14,
            "hy_d001": 100,
            "hy_sd_tourist": int(_HYBRID_SAFETY_DAYS_DEFAULT["Tourist"]),
            "hy_sd_mix": int(_HYBRID_SAFETY_DAYS_DEFAULT["Mix"]),
            "hy_sd_nt": int(_HYBRID_SAFETY_DAYS_DEFAULT["Non Tourist"]),
            "hy_bidir": False,
            "hy_nd_priority": False,
            "hy_sales_reb": False,
            "hy_urgent_first": False,
            "hy_pool_nd_ex": False,
            "hy_real_supply": False,
            "hy_return_d001": False,
            "hy_donor_sort": False,
            "hy_min_qty": 1,
            "hy_rf_min_keep": 0,
            "hy_same_om_first": False,
            "hy_transfer_days": 14,
        })
        _HY_SCENARIO_PRESETS = {
            "standard": {
                "label": "標準單向補貨",
                "btn_title": "🧭 標準單向補貨",
                "btn_sub": "只補遊客區 · 14 日 / D001<100",
                "desc": "沿用日常標準：只向遊客區補貨（Non Tourist → Mix），TurnDay 14 日、D001 門檻 100 件，Safety 基準 10／9／7 日。",
                "ttd": 14, "d001": 100, "sd": (10, 9, 7),
                "bidir": False, "nd_priority": False, "sales_reb": False,
                "urgent": False, "pool_nd_ex": False, "real_supply": False, "return_d001": False,
                "donor_sort": False, "min_qty": 1, "rf_min_keep": 0, "same_om_first": False, "transfer_days": 14,
            },
            "bidirectional": {
                "label": "全線雙向平衡",
                "btn_title": "🔁 全線雙向平衡",
                "btn_sub": "雙向 ＋ 同OM優先 ＋ 防碎單",
                "desc": "允許雙向調貨，開啟大來源優先、單筆 ≥2 件、RF 來源保留 3 件及同 OM 優先，減少拆單與跨 OM 協調。",
                "ttd": 14, "d001": 100, "sd": (10, 9, 7),
                "bidir": True, "nd_priority": True, "sales_reb": False,
                "urgent": True, "pool_nd_ex": False, "real_supply": True, "return_d001": False,
                "donor_sort": True, "min_qty": 2, "rf_min_keep": 3, "same_om_first": True, "transfer_days": 14,
            },
            "sales_rescue": {
                "label": "暢銷店救缺貨",
                "btn_title": "⚖️ 暢銷店救缺貨",
                "btn_sub": "銷量再平衡 ＋ 防碎單 ＋ 保底3件",
                "desc": "高銷缺貨店優先調入，排除 ND 死庫存干擾；開啟大來源優先、單筆 ≥2 件、RF 來源保留 3 件及同 OM 優先。",
                "ttd": 14, "d001": 100, "sd": (10, 9, 7),
                "bidir": False, "nd_priority": True, "sales_reb": True,
                "urgent": True, "pool_nd_ex": True, "real_supply": True, "return_d001": False,
                "donor_sort": True, "min_qty": 2, "rf_min_keep": 3, "same_om_first": True, "transfer_days": 14,
            },
            "peak_tight": {
                "label": "旺季緊密調貨",
                "btn_title": "🔥 旺季緊密調貨",
                "btn_sub": "10 日 / 補到 18 日 ＋ 雙向 ＋ 防碎單",
                "desc": "旺季提早觸發調貨（TurnDay 10 日、D001 200 件、補貨目標 18 日），全開雙向調貨、銷量再平衡及全套執貨物流優化。",
                "ttd": 10, "d001": 200, "sd": (10, 10, 8),
                "bidir": True, "nd_priority": True, "sales_reb": True,
                "urgent": True, "pool_nd_ex": True, "real_supply": True, "return_d001": False,
                "donor_sort": True, "min_qty": 2, "rf_min_keep": 3, "same_om_first": True, "transfer_days": 18,
            },
        }

        def _apply_hy_scenario(sc_key):
            if not sc_key or sc_key not in _HY_SCENARIO_PRESETS:
                st.session_state["hy_scenario_key"] = None
                st.toast("已切換為自訂參數模式，可於下方自由微調。", icon="🛠️")
                return
            cfg = _HY_SCENARIO_PRESETS[sc_key]
            st.session_state["hy_scenario_key"] = sc_key
            st.session_state["hy_ttd"] = int(cfg["ttd"])
            st.session_state["hy_d001"] = int(cfg["d001"])
            st.session_state["hy_sd_tourist"] = int(cfg["sd"][0])
            st.session_state["hy_sd_mix"] = int(cfg["sd"][1])
            st.session_state["hy_sd_nt"] = int(cfg["sd"][2])
            st.session_state["hy_bidir"] = bool(cfg["bidir"])
            st.session_state["hy_nd_priority"] = bool(cfg["nd_priority"])
            st.session_state["hy_sales_reb"] = bool(cfg["sales_reb"])
            st.session_state["hy_urgent_first"] = bool(cfg["urgent"])
            st.session_state["hy_pool_nd_ex"] = bool(cfg["pool_nd_ex"])
            st.session_state["hy_real_supply"] = bool(cfg["real_supply"])
            st.session_state["hy_return_d001"] = bool(cfg["return_d001"])
            st.session_state["hy_donor_sort"] = bool(cfg["donor_sort"])
            st.session_state["hy_min_qty"] = int(cfg["min_qty"])
            st.session_state["hy_rf_min_keep"] = int(cfg["rf_min_keep"])
            st.session_state["hy_same_om_first"] = bool(cfg["same_om_first"])
            st.session_state["hy_transfer_days"] = int(cfg["transfer_days"])
            st.toast(f"已載入情景：{cfg['label']}", icon="✅")

        _hy_sc_key = st.session_state.get("hy_scenario_key")
        if _hy_sc_key not in _HY_SCENARIO_PRESETS:
            _hy_sc_key = None

        with st.container(border=True):
            _hy_hl, _hy_hr = st.columns([4.8, 1.2], vertical_alignment="center")
            with _hy_hl:
                st.markdown(
                    """
                    <div class="scenario-header-bar accent-indigo">
                        <div class="scenario-header-title">⚡ 步驟 0：選擇調貨與安全庫存檢視情景（一鍵載入建議組合）</div>
                        <div class="scenario-header-sub">
                            一鍵自動設定雙向調貨、ND 優先轉出、銷量再平衡及 TurnDay／D001 門檻；載入後仍可於下方微調。
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            with _hy_hr:
                st.button(
                    "↩️ 恢復自訂參數",
                    key="hy_sc_btn_custom",
                    type="secondary",
                    width="stretch",
                    disabled=(_hy_sc_key is None),
                    on_click=_apply_hy_scenario,
                    args=(None,),
                    help="保留目前數值並取消情景標籤，方便自由手動調整。",
                )

            _hy_cols = st.columns(len(_HY_SCENARIO_PRESETS))
            for _idx, (_hk, _hcfg) in enumerate(_HY_SCENARIO_PRESETS.items()):
                _active = (_hy_sc_key == _hk)
                _blbl = f"**{_hcfg['btn_title']}**  \n{_hcfg['btn_sub']}"
                with _hy_cols[_idx]:
                    st.button(
                        _blbl,
                        key=f"hy_sc_btn_{_hk}",
                        type="primary" if _active else "secondary",
                        width="stretch",
                        on_click=_apply_hy_scenario,
                        args=(_hk,),
                        help=_hcfg["desc"],
                    )

            if _hy_sc_key:
                _hcfg = _HY_SCENARIO_PRESETS[_hy_sc_key]
                _hchips = [
                    (f"TurnDay 門檻：{_hcfg['ttd']} 日", _hcfg["ttd"] != 14),
                    (f"調貨目標：{_hcfg['transfer_days']} 日", _hcfg["transfer_days"] != 14),
                    (f"D001 門檻：{_hcfg['d001']} 件", _hcfg["d001"] != 100),
                    (f"雙向調貨：{'開啟' if _hcfg['bidir'] else '關閉'}", bool(_hcfg["bidir"])),
                    (f"大來源優先：{'開啟' if _hcfg['donor_sort'] else '關閉'}", bool(_hcfg["donor_sort"])),
                    (f"單筆最低：{_hcfg['min_qty']} 件" if _hcfg["min_qty"] > 1 else "單筆最低：不限", _hcfg["min_qty"] > 1),
                    (f"RF 來源保底：{_hcfg['rf_min_keep']} 件" if _hcfg["rf_min_keep"] > 0 else "RF 來源保底：無", _hcfg["rf_min_keep"] > 0),
                    (f"同 OM 優先：{'開啟' if _hcfg['same_om_first'] else '關閉'}", bool(_hcfg["same_om_first"])),
                ]
                _hchips_html = "".join(
                    f"<span class='scenario-chip{' hi-blue' if _hi else ''}'>{_txt}</span>"
                    for _txt, _hi in _hchips
                )
                st.markdown(
                    f"""
                    <div class="scenario-status-box status-active-blue">
                        <div class="scenario-status-title">
                            目前套用：{_hcfg['label']}
                            <span class="scenario-status-desc">{_hcfg['desc']}</span>
                        </div>
                        <div>{_hchips_html}</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    """
                    <div class="scenario-status-box">
                        <div class="scenario-status-title">
                            目前為「自訂參數」
                            <span class="scenario-status-desc">可點選上方任一情景卡一鍵載入建議設定，或直接於下方手動微調各項門檻與開關。</span>
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        with st.expander("🔀 調貨事件 Review Safety 設定說明（點選展開）", expanded=False):
            st.caption("🔀 **調貨事件 Review Safety 設定**：沿用 Stock Checking 調貨規則（14 日目標、NT 優先→Mix 補足）後，以 **Safety 基準周轉天數**（按 Shop Nature 分別設定，預設 Tourist 10 / Mix 9 / Non Tourist 7 日，可調 7–10）Review Safety Stock 設定 — 需調入列若現有設定低於所需量 → 「Safety 設定不足」；有貨可轉出列若現有設定高於生效基準 → 「Safety 設定過高」，並給出建議調整值與調整量（**下調建議補底 3 件**——受限 SAP MOQ，Safety 1–2 件難以補貨：現有 ≥ 3 件而下調至 1–2 件者建議最低 3 件；現有本身 1–2 件不強制上調；零銷售歸零建議不受保底；上調建議照常）。另附 **全列預防性 Safety 設定建議**（統計範圍為全部店舖×SKU 列，不依賴調貨事件；ND 列不作上調）：RAW「全列」五欄與「🛡️ Safety 設定建議 (全列)」分頁供一次過設定適合的 Safety Stock，減少日後調貨次數。主表另附「建議 Safety 設定值 Turnday」（建議值 ÷ (P90D 月均 ÷ 30)，月均 0 留空），受保底影響的建議在店舖問題 SKU 建議方法加註保底原因。Safety 基準與調貨的 14 日線**互相獨立**（調整 Safety 天數不會改變任何調貨數字）。調貨結果分 **不限OM** 與 **同OM**（來源店須與需求店同 OM）兩套對照；OM 限制只影響調貨分配，不影響 Safety Review 與建議調整。調貨段除 Stock Checking 規則外，另含本模式的資料品質補正（Shop Nature 正規化、月銷空白／為 0 但有 P90D 銷售時逐列回補、D001 逐列 Net→Stock 回補），同檔與 Stock Checking 模式的結果可能有細微差異。可勾選 **允許雙向調貨**：存貨偏重遊客區時，Mix / Non Tourist 缺貨店舖亦可調入、遊客區店舖可轉出。可選擇 **分類維度**（預設 Shop Nature）：改以 RP Type（RF＝可補貨／ND＝不可補貨）、Shop Nature＋RP Type、OM、Shop Nature＋OM、銷量（高銷／中銷／低銷／零銷 四帶）或 銷量＋Shop Nature（Nature×銷量帶 12 組）分類；其中 OM／銷量／銷量＋Shop Nature 維度計算與預設相同，僅 Summary／交叉表改按 OM、Nature×OM、銷量帶或 Nature×銷量帶分組（TurnDay 與 Safety 基準天數恆按 Shop Nature）；**RP Type 為 ND 的店舖列一律不作調貨需求方（仍可作供應方轉出）**。來源缺「OM」欄或全欄空白時，OM 兩個維度退回 Shop Nature。可勾選 **ND 優先轉出**（預設關閉）：同一 Shop Nature 池內 **RP Type＝ND 的店舖先於 RF 店舖轉出**（池間順序仍為 Non Tourist → Mix → Tourist，轉出資格一律不放寬），只改變逐列轉出量與調貨來源，**不影響 Safety Review 與建議調整量**。RAW／主表恆附 **銷量帶**（同 SKU 內按 Sold Qty (P90D) 排名分帶）與 **銷量存貨分類**（高銷缺貨／低銷積壓／零銷積壓／正常；店舖周轉日數門檻預設缺貨 7 日、積壓 30 日、保底 2 件，與調貨 14 日線及 Safety 基準天數互相獨立）；「Review 摘要」另附 **⑤ 銷量 × 存貨分類交叉表**（統計範圍為全部店舖×SKU 列）與 **⑥ 全列 Safety 調整方向分類／明細**。可勾選 **啟用銷量再平衡**（預設關閉）：高銷缺貨的 RF 店舖列即使所屬 Nature 池不缺貨亦可加入調貨需求方（仍須 D001 低於門檻、補到 14 日需求 > 0 且同 SKU 有貨可調），積壓列經既有轉出判定提供來源；跟隨單向／雙向框架，自我調貨／同 Nature／同OM 守衛與池級歸零不放寬。另附 SKU 級 **Summary**（按所選維度分組的庫存/銷量佔比與「存貨偏重提示」，偏重數值以醒目橘色底色加強顯示，存貨偏低分組另以淺藍底標示庫存佔比欄；以銷量／銷量＋Shop Nature 分類時，零銷組「加總 - Shop Stock Qty (CM) %」大於 0% 另以醒目紅底標示——零銷售而仍有存貨，理論上全屬 Overstock）。")

        sc_top = st.columns(2)
        with sc_top[0]:
            turnday_threshold = st.number_input(
                "🔁 Tourist 加總 TurnDay 門檻 (日)",
                min_value=1, max_value=365, step=1, key="hy_ttd",
                help="該 SKU 的 Tourist 加總 TurnDay（庫存加總 ÷ 月銷加總 × 30.5）低於此值時才列入調貨候選；"
                     "勾選雙向調貨後，此門檻同樣套用於各 Nature 的加總 TurnDay 判定。Safety Review 基準另行設定（見下方）。"
            )
        with sc_top[1]:
            d001_threshold = st.number_input(
                "🏭 D001 庫存門檻 (件)",
                min_value=0, max_value=1000000, step=10, key="hy_d001",
                help="當 D001 Net Stock Qty (CM) 低於此值且需求 Nature 加總 TurnDay 低於門檻時，才標示需要調貨。"
            )
        _hybrid_dim_options = _DIMENSION_OPTIONS
        _hybrid_dim_label = st.radio(
            "🗂️ 分類維度",
            options=list(_hybrid_dim_options),
            index=0,
            horizontal=True,
            key="hy_dim",
            help="決定調貨需求方過濾與 Summary／Review 摘要交叉表的分組欄位；"
                 "TurnDay 池與 Safety 基準天數恆按 Shop Nature（Tourist／Mix／Non Tourist）設定，不隨維度改變。\n"
                 "以 Shop Nature 分類：需求方＝Tourist 且 RP Type＝RF 的店舖；供應方＝Mix／Non Tourist（有貨即可轉出，不論 RF／ND）。\n"
                 "以 RP Type 分類：需求方＝任何 Nature 且 RF 的店舖（Mix／Non Tourist 缺貨亦可調入，含同 Nature 店間再平衡）；"
                 "供應方維持 Mix／Non Tourist。\n"
                 "以 Shop Nature＋RP Type 分類：計算與預設相同，Summary／交叉表按 6 組（如 Tourist-RF、Mix-ND）呈現。\n"
                 "以 OM 分類：計算與預設相同，Summary／交叉表按來源 OM 欄的不重複值分組呈現。\n"
                 "以 Shop Nature＋OM 分類：計算與預設相同，Summary／交叉表按 Nature×OM 組合（如 Tourist-XXX）呈現。\n"
                 "以銷量分類：計算與預設相同，Summary／交叉表按銷量帶分組——同 SKU 內按 Sold Qty (P90D) 排名，"
                 "排名超過 75%＝高銷、排名在最低 25% 內＝低銷、其餘＝中銷、P90D≤0＝零銷（有銷店舖少於 4 間時不區分高低，全歸中銷）。\n"
                 "以銷量＋Shop Nature分類：計算與預設相同，Summary／交叉表按 Nature×銷量帶 12 組（如 Tourist-高銷、Mix-低銷）呈現；"
                 "銷量帶準則與「以銷量分類」相同，分帶結果隨本次上傳資料的篩選範圍而變。\n"
                 "RP Type 為 ND（不可補貨）的店舖列一律不作需求方（仍可作供應方）；其他／空白值歸入 ND 並列 warning；"
                 "來源缺「RP Type」欄時全部列按 RF 處理並退回 Shop Nature 維度（OM／銷量維度不退回）。"
                 "來源缺「OM」欄或全欄空白時，OM 兩個維度退回 Shop Nature 維度。"
        )
        _dimension = _hybrid_dim_options[_hybrid_dim_label]
        st.markdown("**🛡️ Safety 基準周轉天數（按 Shop Nature 分別設定；與調貨段的 14 日線互不影響）**")
        _sd_cols = st.columns(3)
        _sd_help = ("Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 此天數)。此天數只決定 Safety Stock 的 Review 基準線，"
                    "不影響調貨需求與可轉出貨量（兩者固定補到／扣除 14 日周轉）。")
        with _sd_cols[0]:
            sd_tourist = st.number_input(
                "🧳 Tourist (日)", min_value=_HYBRID_SAFETY_DAYS_MIN, max_value=_HYBRID_SAFETY_DAYS_MAX,
                step=1, key="hy_sd_tourist",
                help=_sd_help + " 預設 10 日。",
            )
        with _sd_cols[1]:
            sd_mix = st.number_input(
                "🔀 Mix (日)", min_value=_HYBRID_SAFETY_DAYS_MIN, max_value=_HYBRID_SAFETY_DAYS_MAX,
                step=1, key="hy_sd_mix",
                help=_sd_help + " 預設 9 日。",
            )
        with _sd_cols[2]:
            sd_nt = st.number_input(
                "🏪 Non Tourist (日)", min_value=_HYBRID_SAFETY_DAYS_MIN, max_value=_HYBRID_SAFETY_DAYS_MAX,
                step=1, key="hy_sd_nt",
                help=_sd_help + " 預設 7 日。",
            )
        _safety_days = {
            "Tourist": int(sd_tourist), "Mix": int(sd_mix), "Non Tourist": int(sd_nt),
        }
        hy_ref_date = st.date_input(
            "📅 參考日期（New SKU 判定基準；Launch Date 起 90 天內視為新品）",
            value=datetime.now().date() - timedelta(days=1),
            key="hy_ref_date",
            help="Past 90 Days 0 Sales 轉 ND 候選的新品保護以此日期起計 90 天（Launch Date 在此日期前 90 天內視為新品，不作 ND 提示）。預設為昨日，與報表資料基準一致。",
        )

        # ── 進階調貨與篩選設定（收折，標題列同步顯示已啟用開關）──
        _hy_adv_tags = []
        if st.session_state.get("hy_bidir"):
            _hy_adv_tags.append("雙向調貨")
        if st.session_state.get("hy_nd_priority"):
            _hy_adv_tags.append("ND 優先轉出")
        if st.session_state.get("hy_sales_reb"):
            _hy_adv_tags.append("銷量再平衡")
        if st.session_state.get("hy_urgent_first"):
            _hy_adv_tags.append("缺貨深度優先")
        if st.session_state.get("hy_pool_nd_ex"):
            _hy_adv_tags.append("池排除 ND")
        if st.session_state.get("hy_real_supply"):
            _hy_adv_tags.append("實際可轉出量")
        if st.session_state.get("hy_return_d001"):
            _hy_adv_tags.append("建議退D001")
        if st.session_state.get("hy_donor_sort"):
            _hy_adv_tags.append("大來源優先")
        if int(st.session_state.get("hy_min_qty", 1)) > 1:
            _hy_adv_tags.append(f"單筆≥{int(st.session_state.get('hy_min_qty', 1))}件")
        if int(st.session_state.get("hy_rf_min_keep", 0)) > 0:
            _hy_adv_tags.append(f"RF來源保留{int(st.session_state.get('hy_rf_min_keep', 0))}件")
        if st.session_state.get("hy_same_om_first"):
            _hy_adv_tags.append("同OM優先")
        if int(st.session_state.get("hy_transfer_days", 14)) != 14:
            _hy_adv_tags.append(f"目標{int(st.session_state.get('hy_transfer_days', 14))}日")
        _hy_adv_label = (
            f"⚙️ 進階調貨與口徑設定（已啟用：{'、'.join(_hy_adv_tags)}；點此展開微調）"
            if _hy_adv_tags
            else "⚙️ 進階調貨與口徑設定（選用：雙向調貨、ND 優先、銷量再平衡、分配順序、退D001 與銷量門檻）"
        )
        with st.expander(_hy_adv_label, expanded=False):
            bidirectional = st.checkbox(
                "🔁 允許雙向調貨（任何 Nature 缺貨皆可調入，遊客區店舖亦可轉出）",
                key="hy_bidir",
                help="預設關閉：維持現行規則（只向遊客區調入，來源 Mix / Non Tourist）。"
                     "開啟後任何 Nature 加總 TurnDay 低於門檻且其他任一 Nature 有貨即標示需要調貨；"
                     "新增「可轉出貨量 (Tourist)」與 Summary「由Tourist 店舖預計調出數量」欄位，"
                     "來源優先序固定 Non Tourist → Mix → Tourist。"
            )
            nd_priority = st.checkbox(
                "🥇 ND 優先轉出（同一 Shop Nature 池內，RP Type＝ND 的店舖先於 RF 轉出）",
                key="hy_nd_priority",
                help="預設關閉：池內按來源檔列序取用（現行規則）。"
                     "開啟後「同一 Shop Nature 池內」RP Type＝ND 的來源列先於 RF 列被取用，"
                     "池間順序仍為 Non Tourist → Mix → Tourist（雙向時才含 Tourist），"
                     "展開為 Non Tourist-ND → Non Tourist-RF → Mix-ND → Mix-RF → Tourist-ND → Tourist-RF；"
                     "ND／RF 兩段各自維持來源檔列序（不按可轉出貨量重排）。\n"
                     "轉出資格一律不放寬：仍須該池加總 TurnDay ≥ 門檻、該列有 14 日超額（零銷售有貨列為全數庫存）、"
                     "非自我調貨、非同 Nature（「以 RP Type 分類」維度允許同 Nature 互調）、同OM 變體另須同 OM；"
                     "ND 列仍不作調貨需求方。\n"
                     "本開關只改變調貨分配結果（轉出量／調貨來源／事件類型／調貨後庫存與 TurnDay），"
                     "不影響 Safety Review、建議 Safety 設定值與調整量。"
                      "「ND」的定義為正規化後非 RF（含無法辨識而歸入 ND 的列）；來源檔缺「RP Type」欄時自動失效並列 warning。"
             )
            st.markdown("**📈 銷量分類與銷量再平衡**")
            _sales_hint = (
                "「銷量帶」與「銷量存貨分類」兩個顯示欄位恆輸出（RAW／主表，全列覆蓋），不受本開關影響；"
                "開關只控制是否讓「高銷缺貨」店舖列加入調貨需求方與積壓列經既有來源判定轉出。"
            )
            sales_rebalance = st.checkbox(
                "⚖️ 啟用銷量再平衡（高銷缺貨店舖可調入＋低銷／零銷積壓列可轉出）",
                key="hy_sales_reb",
                help="預設關閉：調貨需求判定維持現行規則（按 Nature 池加總 TurnDay）。"
                     "開啟後，同 SKU 內銷量屬高銷帶且店舖周轉日數低於缺貨線的店舖×SKU 列，"
                     "即使所屬 Nature 池整體不缺貨，也可加入調貨需求方（仍須 RP Type＝RF、"
                     "補到 14 日需求 > 0、D001 < 門檻且同 SKU 有貨可調）；"
                     "積壓列（低銷／零銷且達積壓線與保底件數）經既有轉出判定提供來源。"
                     "單向模式需求方仍限 Tourist 列、轉出池仍限 Mix／Non Tourist（跟隨「允許雙向調貨」框架）；"
                     "自我調貨／同 Nature／同OM 守衛與池級歸零全部保留；"
                     "Safety 分類欄位屬觀察層，與調貨的 14 日線及 Safety 基準天數互相獨立。"
            )
            _sales_cols = st.columns(3)
            with _sales_cols[0]:
                sales_oos_days = st.number_input(
                    "📉 高銷缺貨線 (日)",
                    min_value=_HYBRID_SALES_OOS_DAYS_MIN, max_value=_HYBRID_SALES_OOS_DAYS_MAX,
                    value=_HYBRID_SALES_OOS_DAYS_DEFAULT, step=1, key="hy_sales_oos",
                    help="店舖周轉日數（Shop Stock Qty (CM) ÷ 生效月銷 × 30.5）低於此值且銷量帶＝高銷 → 「高銷缺貨」。"
                         + _sales_hint
                )
            with _sales_cols[1]:
                sales_overstock_days = st.number_input(
                    "📦 低銷積壓線 (日)",
                    min_value=_HYBRID_SALES_OVERSTOCK_DAYS_MIN, max_value=_HYBRID_SALES_OVERSTOCK_DAYS_MAX,
                    value=_HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT, step=1, key="hy_sales_over",
                    help="銷量帶＝低銷且店舖周轉日數不少於此值且庫存達保底件數 → 「低銷積壓」（零銷不計周轉，只看保底件數）。"
                         + _sales_hint
                )
            with _sales_cols[2]:
                sales_overstock_min_units = st.number_input(
                    "🧱 積壓保底件數 (件)",
                    min_value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_MIN, max_value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_MAX,
                    value=_HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT, step=1, key="hy_sales_minu",
                    help="低銷／零銷積壓分類要求庫存不少於此件數，避免尾數庫存誤報積壓。"
                         + _sales_hint
                )
            st.markdown("**🚚 調貨分配順序與池健康度口徑**")
            urgent_first = st.checkbox(
                "🆘 缺貨深度優先（供給不足時先補周轉日數最淺的店舖）",
                key="hy_urgent_first",
                help="預設關閉：同一 SKU 內需求列按需求量由大→小分配（現行規則）。"
                     "開啟後改為按**店舖周轉日數由淺至深**分配——周轉日數＝該列調貨前 "
                     "Shop Stock Qty (CM) ÷ 生效月銷 × 30.5，數值越低＝缺貨越深。\n"
                     "解決的問題：供給不足時，0 庫存的斷貨店舖會被需求量較大的「快滿」店舖蓋過，"
                     "結果分文未得仍舊斷貨；開啟後最深缺貨者先獲調入。\n"
                     "同周轉日數時仍以需求量為次要鍵，故同深度行為與現行一致。\n"
                     "只改變同 SKU 內需求列的分配次序（實際調入量／調入缺口／調貨來源／調貨後庫存與 TurnDay）；"
                     "觸發判定、轉出資格、池門檻與 Safety Review、建議調整量全部不變。"
            )
            pool_nd_exclude = st.checkbox(
                "🎯 池健康度排除 ND 死庫存（ND 店舖不會再補貨，其庫存不計入需求側門檻）",
                key="hy_pool_nd_ex",
                help="預設關閉：該 Nature 的 SKU 級加總 TurnDay 計全部列（含 ND）。\n"
                     "問題：ND 店舖永不補貨，其庫存不會再進來，卻會灌高加總 TurnDay，"
                     "令該池真實缺貨的 RF 店舖因「池看來健康」而不被標示需要調貨"
                     "（例如 Tourist-ND 店持有 300 件 → Tourist 池 TurnDay 300 → "
                     "同 SKU 的 0 庫存 RF 店舖連同可用的 Non Tourist 供應完全未被觸發）。\n"
                     "開啟後**需求側門檻**（判定該 Nature 是否缺貨）只計 RP Type＝RF 列，"
                     "門檻所用數值另存「加總 TurnDay (RF)」三欄供稽核；"
                     "原有全列「加總 TurnDay」欄位值不變（資料契約），Summary 與店舖問題 SKU 亦維持全列口徑。\n"
                     "**供給側（可轉出池級門檻）維持計全部列（含 ND）**——ND 死庫存正是最該清走的貨，"
                     "「池看來健康」在此是正確訊號；若一併排除反而會把池判為不足而鎖死，"
                     "與「ND 優先轉出」的用意相反。\n"
                     "因此觸發面只會擴大不會收縮。缺「RP Type」欄時自動失效並列 warning。"
            )
            real_supply_gate = st.checkbox(
                "📦 有貨可調改用實際可轉出量（消除「標示需要調貨但一件都調不到」的假陽性列）",
                key="hy_real_supply",
                help="預設關閉：該 Nature 池加總 TurnDay 達門檻即視為有貨可調。\n"
                     "問題：池內可能沒有任何一列有 14 日超額；且某 Nature 完全沒有列時其加總 TurnDay "
                     "為無窮大而令門檻**空過**。兩者都會產生「標示需要調貨、實際調入量 0、"
                     "調入缺口＝全部需求」而無任何可調出貨的假陽性事件列，與真正「部分補足」的需求列"
                     "在下游完全無法區分。\n"
                     "開啟後「有貨可調」一律改以 **SKU 級實際可轉出量 > 0** 判定，與「以 RP Type 分類」"
                     "維度及銷量再平衡通道同一口徑（七種維度統一）；此條件隱含池級門檻（可轉出量已按"
                     "池門檻逐列歸零），故池門檻仍然生效。供給額度排除需求列自身所屬的 Nature，配合分配層"
                     "「需求 Nature 自身除外」契約。\n"
                     "**觸發面只會收縮**（原本標示但實際無貨可調的列不再進入事件表，連帶其可轉出未使用"
                     "來源列亦不進 Review），總調入量與需求／分配演算法不變。\n"
                     "同時新增「**調貨補足狀態**」欄區分三態：已補足（缺口 0）／部分補足／"
                     "無貨可調（實際調入量 0），非需求列留空；開啟後「無貨可調」只剩真實的供給競爭／"
                     "守衛阻擋（同 SKU 多個需求列爭用同一批貨、自我調貨守衛，非 RP 維度另有同 Nature 守衛），"
                     "「店舖問題 SKU」的缺口說明按補足狀態分流（無貨可調者改建議由 D001／供應商補貨），"
                     "指標卡加無貨可調概況一排。"
            )
            return_to_d001 = st.checkbox(
                "📤 建議退D001（中銷／低銷／零銷退回超出 Safety 的庫存；高銷須庫存高於 Safety 200%）",
                key="hy_return_d001",
                help="預設關閉：只輸出店舖間調貨建議。"
                     "開啟後新增 RAW 欄「建議退D001 量」與「退D001 建議」工作表："
                     "接收目標為 D001（Warehouse，可無限接收貨量），故不跑分配。"
                     "退貨基準為 Safety Stock (現時)（非調貨段的 14 日線，與池級門檻脫鉤，逐列判定）："
                     "中銷／低銷／零銷列退回超出 Safety 的庫存（庫存 − Safety）；"
                     "高銷列原則上不退，僅當 Safety > 0 且庫存 ≥ 3×Safety（高於 Safety 200%）時退至 2×Safety。"
                     "調貨優先：先扣已轉出量，需要調貨列一律不退。"
                     "只有 Supply Source＝Warehouse 的列納入退倉（Vendor 直送不經 D001，空白或其他值同告排除）；"
                     "RP Type＝ND 列不保留舊 Safety，庫存全數可退。"
                     "本欄只作退倉建議，不影響調貨分配、Safety Review 與建議調整量。"
            )
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            st.markdown("**✨ 調貨執貨與物流優化（減少拆單、防碎單、保護 RF 來源店與同 OM 優先）**")
            donor_sort_by_excess = st.checkbox(
                "🏆 來源店大額／積壓優先（先抽可轉出最多、周轉最長的店舖，減少拆單）",
                key="hy_donor_sort",
                help="預設關閉：同一池內按來源檔列序抽貨。開啟後按「可轉出貨量由大至小 → 周轉日數由長至短」排序（維持 ND 先於 RF），優先清理嚴重積壓店並減少把一張單拆給多間來源店。",
            )
            same_om_first = st.checkbox(
                "🤝 同 OM 優先，不足才跨 OM 補足（不限OM 分配先由同 OM 店舖消化）",
                key="hy_same_om_first",
                help="預設關閉：不限OM 分配直接不限 OM 按 Nature 池順序取貨。開啟後先在全部來源池內抽取同 OM 店舖，不足才由跨 OM 店舖補足，一張單同時減少跨 OM 協調又不浪費貨源。",
            )
            _hy_opt_cols = st.columns(3)
            with _hy_opt_cols[0]:
                min_transfer_qty = st.number_input(
                    "📦 單筆最低調貨件數 (件)",
                    min_value=1, max_value=10, step=1, key="hy_min_qty",
                    help="預設 1 件（不限）；設為 2 件可略過 RF 來源店的 1 件碎單以減省物流與執貨成本（ND 及真坐貨零銷清貨不受限制，仍可清走最後 1 件）。",
                )
            with _hy_opt_cols[1]:
                rf_donor_min_keep = st.number_input(
                    "🛡️ RF 來源店最低保留件數 (件)",
                    min_value=0, max_value=10, step=1, key="hy_rf_min_keep",
                    help="預設 0 件（只扣留目標周轉日數）。設為 3 件可配合貨倉 MOQ 2 件操作，避免有銷量的 RF 來源店被抽剩 1–2 件影響陳列或觸發補貨；ND 及真坐貨零銷店維持保留 0 件。",
                )
            with _hy_opt_cols[2]:
                transfer_target_days = st.number_input(
                    "📅 調貨目標周轉天數 (日)",
                    min_value=7, max_value=30, step=1, key="hy_transfer_days",
                    help="預設 14 日（與現行契約一致）；旺季前或推廣期可酌量調高至 18–21 日，同時影響調入補貨目標及來源店保留基準。",
                )
        _current_hybrid_params = build_hybrid_params(
            turnday_threshold, d001_threshold, _safety_days, bidirectional, _dimension,
            hy_ref_date, nd_priority,
            sales_rebalance, sales_oos_days, sales_overstock_days, sales_overstock_min_units,
            return_to_d001, urgent_first, pool_nd_exclude, real_supply_gate,
            donor_sort_by_excess, min_transfer_qty, rf_donor_min_keep, same_om_first, transfer_target_days,
        )
        if bidirectional:
            st.caption(
                f"🔁 雙向調貨觸發：該 SKU **任一 Nature 加總 TurnDay < {int(turnday_threshold)} 日** 且 **D001 < {int(d001_threshold)} 件**，"
                "且**其他任一 Nature 加總 TurnDay ≥ 門檻**（有貨可調）→ 該 Nature 缺貨店舖（RP Type＝RF）標示需要調貨；"
                "調入補到 14 日周轉，來源固定 Non Tourist → Mix → Tourist 依序轉出（需求 Nature 自身一律排除——池級歸零與分配層守衛雙重保證；"
                "「以 RP Type 分類」維度例外——允許同 Nature 店間再平衡）。"
            )
        else:
            st.caption(
                f"🔁 調貨觸發（同 Stock Checking）：該 SKU 的 **Tourist 加總 TurnDay < {int(turnday_threshold)} 日** 且 **D001 < {int(d001_threshold)} 件**，"
                "且 Mix / Non Tourist 至少一個 Nature 加總 TurnDay ≥ 門檻（有貨可調）。調入補到 14 日周轉，NT 優先再由 Mix 補足。"
            )
        if nd_priority:
            st.caption(
                "🥇 ND 優先轉出已開啟：來源取用順序為 **Non Tourist-ND → Non Tourist-RF → Mix-ND → Mix-RF**"
                + ("** → Tourist-ND → Tourist-RF**（雙向已開啟，故含 Tourist 池）" if bidirectional else "（未開雙向時不取 Tourist 貨）")
                + "；池間順序與轉出資格（池級加總 TurnDay 門檻、逐列 14 日超額、自我調貨／同 Nature／同OM 守衛）完全不變，"
                "ND 列仍不作調貨需求方。正常一店×一SKU 一列的資料下，各 Nature 轉出合計與調入總量不變"
                "（若同一 Site Code 同時出現在需求與來源端——「Site Code × SKU」重複列異常，系統會列 warning——"
                "自我調貨守衛會令池內取用順序影響合計與缺口），"
                "**變動的是逐列轉出量、調貨來源、事件類型與調貨後庫存／TurnDay**；"
                "Safety Review、建議 Safety 設定值與調整量不受影響。"
            )
        if sales_rebalance:
            st.caption(
                f"⚖️ 銷量再平衡已開啟：同 SKU 內屬**高銷帶**且店舖周轉日數 < 缺貨線 {int(sales_oos_days)} 日 的 RF 列"
                f"（補到 14 日需求 > 0、D001 < {int(d001_threshold)} 件且同 SKU 有貨可調）即使所屬 Nature 池不缺貨也可調入；"
                f"積壓列（低銷且周轉 ≥ {int(sales_overstock_days)} 日，或零銷，且庫存 ≥ {int(sales_overstock_min_units)} 件）"
                "經既有轉出判定提供來源。"
                + ("目前已勾選雙向：兩端放寬至任何 Nature。" if bidirectional
                   else "未勾選雙向：需求方仍限 Tourist 列、轉出池仍限 Mix／Non Tourist。")
                + "自我調貨／同 Nature／同OM 守衛與池級歸零全部保留；ND 列仍不作需求方。"
            )
        if return_to_d001:
            st.caption(
                f"📤 建議退D001 已開啟：接收目標為 **D001（Warehouse，可無限接收貨量）**，故不跑分配。"
                "退貨基準為 **Safety Stock (現時)**（非調貨段的 14 日線，與池級門檻脫鉤，逐列判定）："
                "**中銷／低銷／零銷**列退回超出 Safety 的庫存（庫存 − Safety）；"
                "**高銷**列原則上不退，僅當 Safety > 0 且**庫存 ≥ 3×Safety（高於 Safety 200%）**時退至 2×Safety。"
                "調貨優先：建議退D001 量＝可退D001 貨量 − 轉出量（不限OM），需要調貨列一律不退。"
                "只納入 Supply Source＝Warehouse 的列（Vendor 直送不經 D001，空白或其他值同告排除）；"
                "RP Type＝ND 列不保留舊 Safety，庫存全數可退。"
                "本欄只作退倉建議，不影響調貨分配、Safety Review 與建議調整量；"
                "OM 限制與分類維度均不影響本欄。"
            )
        if _dimension == "rp":
            st.caption(
                f"🏷️ 目前維度＝以 RP Type 分類：需求方＝**任何 Nature 且 RP Type＝RF** 的缺貨店舖"
                f"（該 Nature 加總 TurnDay < {int(turnday_threshold)} 日 且 D001 < {int(d001_threshold)} 件 且補到 14 日需求 > 0 且同 SKU 有貨可調，"
                "允許同 Nature 店間再平衡）；供應方維持 Mix／Non Tourist（ND 店可轉出）；"
                "ND 列一律不作需求方。Summary 與交叉表按 RF／ND 分組。"
            )
        elif _dimension == "both":
            st.caption(
                "🔀 目前維度＝Shop Nature＋RP Type：調貨計算與預設相同（需求 Tourist-RF、供應 Mix／Non Tourist），"
                "Summary 與交叉表按 6 組（Tourist-RF、Tourist-ND、Mix-RF、Mix-ND、Non Tourist-RF、Non Tourist-ND）呈現。"
            )
        elif _dimension == "om":
            st.caption(
                "🗺️ 目前維度＝以 OM 分類：調貨計算與預設相同（需求 Tourist-RF、供應 Mix／Non Tourist），"
                "Summary 與交叉表按來源 OM 欄的不重複值分組呈現；來源缺「OM」欄或全欄空白時退回 Shop Nature 維度。"
            )
        elif _dimension == "nature_om":
            st.caption(
                "🧩 目前維度＝Shop Nature＋OM：調貨計算與預設相同（需求 Tourist-RF、供應 Mix／Non Tourist），"
                "Summary 與交叉表按 Nature×OM 組合（如 Tourist-XXX）呈現；來源缺「OM」欄或全欄空白時退回 Shop Nature 維度。"
            )
        elif _dimension == "sales":
            st.caption(
                "📈 目前維度＝以銷量分類：調貨計算與預設相同（需求 Tourist-RF、供應 Mix／Non Tourist），"
                "Summary 與交叉表按銷量帶（高銷／中銷／低銷／零銷）分組呈現；"
                "銷量帶按本次上傳資料內同 SKU 各店舖 Sold Qty (P90D) 排名計算，篩選範圍不同時分帶結果會不同。"
            )
        elif _dimension == "sales_nature":
            st.caption(
                "🧮 目前維度＝以銷量＋Shop Nature分類：調貨計算與預設相同（需求 Tourist-RF、供應 Mix／Non Tourist），"
                "Summary 與交叉表按 Nature×銷量帶 12 組（Tourist-高銷／中銷／低銷／零銷、Mix-…、Non Tourist-…）呈現；"
                "銷量帶準則與「以銷量分類」相同——按本次上傳資料內同 SKU 各店舖 Sold Qty (P90D) 排名計算，"
                "篩選範圍不同時分帶結果會不同。"
            )
        else:
            st.caption(
                "🏬 目前維度＝以 Shop Nature 分類（預設）：需求方僅 Tourist 且 RP Type＝RF 的店舖"
                "（ND 列不作需求方，仍可作供應方）；Summary 與交叉表按 Tourist／Mix／Non Tourist 分組。"
            )
        st.caption(
            f"📦 存貨偏重提示門檻（隨分類維度切換，目前維度：{_hybrid_skew_hint_text(_dimension)}；"
            "觸發的分組以醒目橘底加強顯示）——完整對照：Shop Nature／RP Type／Nature＋RP Type 為庫存佔比 ≥ 40% 且差距 ≥ 20 個百分點；"
            "OM 為 ≥ 25% 且差距 ≥ 12 個百分點；Nature＋OM／銷量＋Shop Nature 為 ≥ 12% 且差距 ≥ 8 個百分點；銷量 為 ≥ 30% 且差距 ≥ 15 個百分點。"
        )
        st.caption(
            f"🔵 存貨偏低標示門檻（隨分類維度切換，目前維度：{_hybrid_shortage_hint_text(_dimension)}；"
            "觸發的分組以淺藍底標示庫存佔比欄，只標示儲存格）——完整對照：Shop Nature／RP Type／Nature＋RP Type 為銷量佔比 ≥ 30% 且差距 ≥ 10 個百分點；"
            "OM 為 ≥ 20% 且差距 ≥ 8 個百分點；銷量為 ≥ 20% 且差距 ≥ 10 個百分點；Nature＋OM／銷量＋Shop Nature 為 ≥ 10% 且差距 ≥ 5 個百分點。"
        )
        st.caption(
            f"🧭 Review 基準：Safety 周轉所需量 = ceil(Sold Qty (P90D) ÷ 90 × 基準天數)，"
            f"目前基準 = {_hybrid_safety_days_label(_safety_days)}；"
            "調入列現有設定 < 所需量 → 「Safety 設定不足」；"
            "轉出列現有設定 > 生效基準 → 「Safety 設定過高」；建議 Safety 設定值 = 不足列取所需量、"
            "過高列取生效基準（僅不足／過高列給建議）。下調生效基準補底 3 件（SAP MOQ：Safety 1–2 件難補貨）："
            "現有 ≥ 3 件者最低建議 3 件、現有 1–2 件不強制上調、零銷售歸零不受保底；上調建議照常。"
            "主表與 RAW 另附「建議 Safety 設定值 Turnday」欄（建議值 ÷ (P90D 月均 ÷ 30)，月均 0 留空）；"
            "受保底影響的建議會在店舖問題 SKU 的建議方法加註保底原因。"
            "此基準不影響調貨需求與可轉出貨量（固定 14 日）。"
        )

        if st.button("⚙️ 執行報表轉換與分析", type="primary", width='stretch'):
            _prog2 = st.progress(0, text="處理中... 0% | 開始處理...")
            _t0_2 = time.time()

            def _cb(pct, msg):
                _e = time.time() - _t0_2
                _eta2 = (_e / pct) - _e if pct > 0 else 0
                _prog2.progress(min(pct, 1.0), text=f"處理中... {pct*100:.0f}% | {msg} | 已用: {_e:.0f}s | 預計剩餘: {_eta2:.0f}s")

            try:
                def _cb_transform(pct, msg):
                    _cb(0.55 * pct, msg)

                def _cb_excel(pct, msg):
                    _cb(0.55 + 0.45 * pct, msg)

                raw_df, sc_summary, diagnosis, diagnosis_om, diag_summary, _stats, _warnings = transform_hybrid(
                    df_input,
                    turnday_threshold=int(turnday_threshold),
                    d001_threshold=int(d001_threshold),
                    bidirectional=bool(bidirectional),
                    safety_days=_safety_days,
                    dimension=_dimension,
                    nd_priority=bool(nd_priority),
                    progress_callback=_cb_transform,
                    ref_date=hy_ref_date,
                    sales_rebalance=bool(sales_rebalance),
                    sales_oos_days=int(sales_oos_days),
                    sales_overstock_days=int(sales_overstock_days),
                    sales_overstock_min_units=int(sales_overstock_min_units),
                    return_to_d001=bool(return_to_d001),
                    urgent_first=bool(urgent_first),
                    pool_nd_exclude=bool(pool_nd_exclude),
                    real_supply_gate=bool(real_supply_gate),
                    donor_sort_by_excess=bool(donor_sort_by_excess),
                    min_transfer_qty=int(min_transfer_qty),
                    rf_donor_min_keep=int(rf_donor_min_keep),
                    same_om_first=bool(same_om_first),
                    transfer_target_days=int(transfer_target_days),
                )
                buf = generate_excel_hybrid(
                    raw_df, sc_summary, diagnosis, diagnosis_om, diag_summary, _stats,
                    progress_callback=_cb_excel,
                    include_raw=_include_raw,
                )
                st.session_state.hybrid_processed = True
                st.session_state.hybrid_raw_df = raw_df
                st.session_state.hybrid_sc_summary = sc_summary
                st.session_state.hybrid_diagnosis = diagnosis
                st.session_state.hybrid_diagnosis_om = diagnosis_om
                st.session_state.hybrid_diag_summary = diag_summary
                st.session_state.hybrid_stats = _stats
                _store_excel("hybrid_excel_data", buf)
                st.session_state.hybrid_params = _current_hybrid_params
                st.session_state.hybrid_warnings = _warnings
                _release_os_memory()
            except Exception as e:
                _prog2.empty()
                _tb = traceback.format_exc()
                print(f"❌ Safety Stock x NetStock Review 處理失敗: {e}\n{_tb}")
                st.error(f"❌ Safety Stock x NetStock Review 處理失敗: {e}\n\n詳細錯誤: {_tb}")
                st.stop()

            _prog2.empty()
            st.success("🎉 Safety Stock x NetStock Review 報表產生成功！數據彙總已完成。")
            if _warnings:
                for _w in _warnings:
                    st.warning(f"⚠️ {_w}")

        if st.session_state.hybrid_processed:
            raw_df = st.session_state.hybrid_raw_df
            sc_summary = st.session_state.hybrid_sc_summary
            diagnosis = st.session_state.hybrid_diagnosis
            diagnosis_om = st.session_state.hybrid_diagnosis_om
            diag_summary = st.session_state.hybrid_diag_summary
            stats = st.session_state.hybrid_stats
            excel_data = st.session_state.hybrid_excel_data
            applied_hybrid_days = (stats or {}).get("safety_days") or _safety_days
            applied_hybrid_dimension = (stats or {}).get("dimension") or _dimension
            try:
                applied_hybrid_ref = pd.to_datetime((stats or {}).get("ref_date")).date() if (stats or {}).get("ref_date") else hy_ref_date
            except (TypeError, ValueError):
                applied_hybrid_ref = hy_ref_date
            applied_hybrid_params = st.session_state.get("hybrid_params") or build_hybrid_params(
                (stats or {}).get("turnday_threshold", turnday_threshold),
                (stats or {}).get("d001_threshold", d001_threshold),
                applied_hybrid_days,
                (stats or {}).get("bidirectional", bidirectional),
                applied_hybrid_dimension,
                applied_hybrid_ref,
                (stats or {}).get("nd_priority", nd_priority),
                (stats or {}).get("sales_rebalance", sales_rebalance),
                (stats or {}).get("sales_oos_days", sales_oos_days),
                (stats or {}).get("sales_overstock_days", sales_overstock_days),
                (stats or {}).get("sales_overstock_min_units", sales_overstock_min_units),
                return_to_d001=(stats or {}).get("return_to_d001", return_to_d001),
                urgent_first=(stats or {}).get("urgent_first", urgent_first),
                pool_nd_exclude=(stats or {}).get("pool_nd_exclude", pool_nd_exclude),
                real_supply_gate=(stats or {}).get("real_supply_gate", real_supply_gate),
            )
            hybrid_is_stale = hybrid_params_changed(applied_hybrid_params, _current_hybrid_params)

            st.markdown('<div class="section-banner"><h3>🔀 Safety Stock x NetStock Review 分析摘要 (Hybrid Dashboard)</h3></div>', unsafe_allow_html=True)
            _hy_chips = [
                f"周轉門檻：{int(applied_hybrid_params.get('turnday_threshold', 14))} 日",
                f"D001 門檻：{int(applied_hybrid_params.get('d001_threshold', 100))} 件",
                f"Safety 基準：{_hybrid_safety_days_label(applied_hybrid_days)}",
                f"分組：{_HYBRID_DIMENSION_LABELS.get(applied_hybrid_dimension, 'Shop Nature')}",
            ]
            if applied_hybrid_params.get("bidirectional"):
                _hy_chips.append("雙向調貨")
            if applied_hybrid_params.get("nd_priority"):
                _hy_chips.append("ND 優先轉出")
            if applied_hybrid_params.get("return_to_d001"):
                _hy_chips.append("含退D001建議")
            render_result_context_bar(
                mode_name="Safety Stock x NetStock Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=_hy_chips,
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
                is_stale=hybrid_is_stale,
                stale_msg="目前設定已與最後一次執行結果不同，請重新執行後再下載報表；以下結果仍為最後一次執行內容。",
            )
            _top_download_button(
                excel_data, "I14 Safety Stock x NetStock Review", "dl_top_hybrid",
                disabled=hybrid_is_stale,
            )

            _hyb_rows = _hybrid_dashboard_metrics(raw_df, stats)

            for _row_m in _hyb_rows:
                _cols = st.columns(4)
                for _c, (_name, _val, _desc, _color) in zip(_cols, _row_m):
                    _c_hex = harmonize_metric_color(_color)
                    with _c:
                        st.markdown(f"""
                        <div class="metric-card" style="border-left-color: {_c_hex};">
                            <div class="metric-title">{_name}</div>
                            <div class="metric-value" style="color: {_c_hex};">{_val:,}</div>
                            <div class="metric-desc">{_desc}</div>
                        </div>
                        """, unsafe_allow_html=True)

            try:
                _hyb_buyer_combined = _hybrid_buyer_combined_detail(raw_df)
            except Exception:
                _hyb_buyer_combined = []
            if _hyb_buyer_combined:
                st.markdown("#### 👤 Buyer 統計（需調貨＋需調整 Safety）")
                _b_total_need = sum(n for _, n, _, _, _ in _hyb_buyer_combined)
                _b_total_fix = sum(f for _, _, _, f, _ in _hyb_buyer_combined)
                _b_df = pd.DataFrame(
                    _hyb_buyer_combined,
                    columns=["Buyer", "需調貨 SKU 數", "調入需求量合計", "需調整 Safety SKU 數", "Safety 建議調整量合計"],
                )
                _b_df["需調貨 SKU 佔比"] = (_b_df["需調貨 SKU 數"] / _b_total_need * 100) if _b_total_need else 0.0
                _b_df["需調整 Safety SKU 佔比"] = (_b_df["需調整 Safety SKU 數"] / _b_total_fix * 100) if _b_total_fix else 0.0
                _b_df = _b_df[["Buyer", "需調貨 SKU 數", "需調貨 SKU 佔比", "調入需求量合計",
                               "需調整 Safety SKU 數", "需調整 Safety SKU 佔比", "Safety 建議調整量合計"]]
                st.dataframe(
                    _b_df, width='stretch', hide_index=True,
                    column_config={
                        "需調貨 SKU 佔比": st.column_config.NumberColumn("需調貨 SKU 佔比", format="%.1f%%"),
                        "需調整 Safety SKU 佔比": st.column_config.NumberColumn("需調整 Safety SKU 佔比", format="%.1f%%"),
                    },
                )
                st.caption(f"共 {len(_hyb_buyer_combined):,} 個 Buyer（已刪除重複；Buyer 取同 SKU 首個非空值，空白歸入「(未填 Buyer)」；需調整範圍為 Safety 設定不足＋過高，貨量與調整量為淨額）。")

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_diag, tab_diag_om, tab_sc, tab_issue, tab_return, tab_cross, tab_full, tab_detail, tab_raw = st.tabs([
                "🧭 調貨 Review Safety（不限OM）",
                "🔗 調貨 Review Safety（同OM）",
                "📋 Summary（存貨偏重）",
                "⭐ 店舖問題 SKU（建議先看）",
                "📤 退D001 建議",
                "📊 Review 摘要",
                "🛡️ Safety 設定建議 (全列)",
                "🧾 簡易調貨明細",
                "📄 RAW 完整明細",
            ])
            with tab_diag:
                render_table_guide_card(
                    "調貨 Review Safety Stock（不限OM）",
                    sheet_name="調貨 Review Safety Stock (不限OM)",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU（僅含調貨事件列）",
                    audience="採購／營運核對不限區調貨與 Safety 成因",
                    scope_text=f"共 {len(diagnosis):,} 列（Safety 基準 {_hybrid_safety_days_label(applied_hybrid_days)}）" if diagnosis is not None else "無資料",
                )
                if diagnosis is not None and not diagnosis.empty:
                    _diag_view, _diag_trunc = preview_dataframe(diagnosis, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_diag_view.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    if _diag_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(diagnosis):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無符合資料")
            with tab_diag_om:
                render_table_guide_card(
                    "調貨 Review Safety Stock（同OM）",
                    sheet_name="調貨 Review Safety Stock (同OM)",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU（來源須與需求同 OM）",
                    audience="OM／採購對比同 OM 調貨方案",
                    scope_text=f"共 {len(diagnosis_om):,} 列（Safety 建議不受 OM 限制影響）" if diagnosis_om is not None else "無資料",
                )
                if diagnosis_om is not None and not diagnosis_om.empty:
                    _diag_om_view, _diag_om_trunc = preview_dataframe(diagnosis_om, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_diag_om_view.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    if _diag_om_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(diagnosis_om):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無符合資料")
            _dim_label_applied = _HYBRID_DIMENSION_LABELS.get(applied_hybrid_dimension, "Shop Nature")
            with tab_sc:
                render_table_guide_card(
                    f"SKU 級存貨偏重彙總（按 {_dim_label_applied} 分組）",
                    sheet_name="Summary",
                    granularity="每行 ＝ 1 個 SKU 全線彙總",
                    audience="管理層／採購快速辨識存貨偏重與存貨偏低 SKU",
                    scope_text=f"共 {len(sc_summary):,} 個 SKU" if sc_summary is not None else "無資料",
                )
                _hy_zero_on = applied_hybrid_dimension in ("sales", "sales_nature")
                if sc_summary is not None and not sc_summary.empty:
                    _render_summary_legend(applied_hybrid_dimension, zero_sales=_hy_zero_on)
                    _skewed = sc_summary[sc_summary["存貨偏重提示"].fillna("").astype(str) != ""] if "存貨偏重提示" in sc_summary.columns else sc_summary.iloc[0:0]
                    if not _skewed.empty:
                        st.markdown(f"**存貨偏重 SKU（{len(_skewed):,} 個）**")
                        _skewed_view, _skewed_trunc = preview_dataframe(_skewed, limit=500, low_memory=_is_low_memory_mode())
                        st.dataframe(_style_inventory_skew(_skewed_view, zero_sales=_hy_zero_on, dimension=applied_hybrid_dimension), width='stretch', hide_index=True)
                        if _skewed_trunc:
                            st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_skewed):,} 列；完整明細請下載 Excel 報表）")
                    st.markdown("**全部 SKU Summary**")
                    _sc_view, _sc_trunc = preview_dataframe(sc_summary, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_style_inventory_skew(_sc_view, zero_sales=_hy_zero_on, dimension=applied_hybrid_dimension), width='stretch', hide_index=True)
                    if _sc_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(sc_summary):,} 列；完整明細請下載 Excel 報表）")
                    _hy_zero_txt = "；零銷組庫存佔比大於 0% 以紅底標示（零銷售而仍有存貨，理論上全屬 Overstock）" if _hy_zero_on else ""
                    st.caption(f"共 {len(sc_summary):,} 個 SKU（按 Brand / SKU 排序）；存貨偏重提示 = {_hybrid_skew_hint_text(applied_hybrid_dimension)}；偏重數值以橘色底色加強顯示{_hy_zero_txt}；存貨偏低（{_hybrid_shortage_hint_text(applied_hybrid_dimension)}）以淺藍底標示庫存佔比欄（Excel 同步）。")
                else:
                    st.info("無符合資料")
            with tab_issue:
                try:
                    _hy_ref_txt = pd.to_datetime((stats or {}).get("ref_date")).date().isoformat()
                except (TypeError, ValueError):
                    _hy_ref_txt = ""
                _hy_ref_note = f"參考日期 {_hy_ref_txt} 起 90 天內上市視為新品" if _hy_ref_txt else ""
                try:
                    _hy_issues = _build_hybrid_shop_issues(raw_df, ref_date=(stats or {}).get("ref_date"))
                except Exception:
                    _hy_issues = None
                render_table_guide_card(
                    "每間店舖需行動 SKU（問題＋建議方法）",
                    sheet_name="店舖問題 SKU",
                    granularity="每行 ＝ 1 間店舖 × 1 個需行動 SKU",
                    audience="店務同事／區經理優先跟進清單",
                    scope_text=f"共 {len(_hy_issues):,} 列需行動（Safety 不足＋過高＋ND 退場）" if _hy_issues is not None else "無資料",
                    note=f"已過濾正常列，按店舖與嚴重度排序；同 OM 數值附作對照欄。{_hy_ref_note}",
                )
                if _hy_issues is not None and not _hy_issues.empty:
                    _hy_cols = [c for c in _HYBRID_SHOP_ISSUE_COLUMNS if c in _hy_issues.columns]
                    _hy_iss_view, _hy_iss_trunc = preview_dataframe(_hy_issues[_hy_cols], limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_hy_iss_view.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    if _hy_iss_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_hy_issues):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無符合資料")
            with tab_return:
                render_table_guide_card(
                    "退D001 建議（退回倉庫超額庫存）",
                    sheet_name="退D001 建議",
                    granularity="每行 ＝ 1 間店舖 × 1 個建議退倉 SKU",
                    audience="店務／物流安排退回 D001 倉庫",
                    scope_text="已扣除不限 OM 轉出量（只可與不限 OM 調貨合併執行）",
                )
                if _HYBRID_RETURN_D001_COLUMN in raw_df.columns:
                    st.markdown(
                        "接收目標為 **D001（Warehouse，可無限接收貨量）**，故不跑分配。"
                        "退貨基準為 **Safety Stock (現時)**：**中銷／低銷／零銷**列可退＝庫存 − Safety；"
                        "**高銷**列原則上不退，僅當 Safety > 0 且**庫存 ≥ 3×Safety（高於 Safety 200%）**時"
                        "可退＝庫存 − 2×Safety。"
                        "**調貨優先**：「建議退D001 量」＝可退D001 貨量 − 轉出量（不限OM），需要調貨列一律不退。"
                        "本表只作退倉建議，實際調貨仍按「調貨 Review Safety Stock」的分配結果。"
                    )
                    st.warning(
                        "退D001 建議已扣除不限OM的轉出量，只可與不限OM調貨直接合併執行。"
                        "如採用同OM調貨，來源店舖可能不同，必須按各店同OM轉出量重新核算可退量，避免超額調出。"
                    )
                    try:
                        _ret_df = _build_hybrid_return_d001(raw_df)
                    except Exception:
                        _ret_df = None
                    if _ret_df is not None and not _ret_df.empty:
                        _ret_cols = [c for c in _HYBRID_RETURN_D001_COLUMNS if c in _ret_df.columns]
                        _ret_view, _ret_trunc = preview_dataframe(_ret_df[_ret_cols], limit=500, low_memory=_is_low_memory_mode())
                        st.dataframe(_ret_view.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                        if _ret_trunc:
                            st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_ret_df):,} 列；完整明細請下載 Excel 報表）")
                        _ret_sku_n = _ret_df["SKU"].nunique() if "SKU" in _ret_df.columns else 0
                        _ret_total = int(_ret_df[_HYBRID_RETURN_D001_COLUMN].sum())
                        st.caption(
                            f"共 {len(_ret_df):,} 列 / {_ret_sku_n:,} 個 SKU / 建議退回合計 {_ret_total:,} 件"
                            "（按 Site Code / Brand / SKU 排序；與 Excel「退D001 建議」工作表同一份清單）。"
                        )
                    else:
                        st.info("無符合資料（僅中銷／低銷／零銷列退回超出 Safety 的庫存；高銷列須庫存高於 Safety 200%；需要調貨列一律不退）")
                else:
                    st.info("未開啟「建議退D001」：本次結果不含退倉建議；請勾選開關後重新執行。")
            with tab_cross:
                st.markdown(f"#### ① Safety Review × {_dim_label_applied} 交叉表（列數 / SKU 數 / 建議調整量合計）")
                if diag_summary is not None and not diag_summary.empty:
                    st.dataframe(diag_summary, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                st.markdown("#### ② Safety 調整方向分類（增加 / 減少 / 不變）")
                _saf_change = _build_hybrid_safety_change_summary(raw_df)
                if not _saf_change.empty:
                    st.dataframe(_saf_change, width='stretch', hide_index=True)
                    st.caption("統計範圍為有調貨事件的店舖×SKU 列（與上方交叉表相同）；分類以「Safety 建議調整量」的正負為準"
                               "（正=增加、負=減少）；總計列的 SKU 數為不重複 SKU（同一 SKU 可跨分類），合計為淨調整量。")
                else:
                    st.info("無符合資料")

                st.markdown("#### ③ Safety 調整明細（SKU 級彙總）")
                _saf_sku = _build_hybrid_safety_sku_detail(raw_df)
                if not _saf_sku.empty:
                    st.dataframe(_saf_sku, width='stretch', hide_index=True)
                    st.caption(f"共 {len(_saf_sku):,} 個 SKU（含調貨事件列，按 Brand / SKU 排序；店舖數按 Site Code 不重複計算）；"
                               "「現有／建議 Safety 設定合計」只累加需要調整的列（Safety 設定不足＋過高）；"
                               "淨調整量 = 該 SKU 各列「Safety 建議調整量」加總。")
                else:
                    st.info("無符合資料")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                st.markdown("#### ④ Buyer 統計（需調貨＋需調整 Safety 合併表）")
                try:
                    _hyb_buyer_combined_tab = _hybrid_buyer_combined_detail(raw_df)
                except Exception:
                    _hyb_buyer_combined_tab = []
                if _hyb_buyer_combined_tab:
                    _bt_total_need = sum(n for _, n, _, _, _ in _hyb_buyer_combined_tab)
                    _bt_total_fix = sum(f for _, _, _, f, _ in _hyb_buyer_combined_tab)
                    _bt_df = pd.DataFrame(
                        _hyb_buyer_combined_tab,
                        columns=["Buyer", "需調貨 SKU 數", "調入需求量合計", "需調整 Safety SKU 數", "Safety 建議調整量合計"],
                    )
                    _bt_df["需調貨 SKU 佔比"] = (_bt_df["需調貨 SKU 數"] / _bt_total_need * 100) if _bt_total_need else 0.0
                    _bt_df["需調整 Safety SKU 佔比"] = (_bt_df["需調整 Safety SKU 數"] / _bt_total_fix * 100) if _bt_total_fix else 0.0
                    _bt_df = _bt_df[["Buyer", "需調貨 SKU 數", "需調貨 SKU 佔比", "調入需求量合計",
                                     "需調整 Safety SKU 數", "需調整 Safety SKU 佔比", "Safety 建議調整量合計"]]
                    st.dataframe(
                        _bt_df, width='stretch', hide_index=True,
                        column_config={
                            "需調貨 SKU 佔比": st.column_config.NumberColumn("需調貨 SKU 佔比", format="%.1f%%"),
                            "需調整 Safety SKU 佔比": st.column_config.NumberColumn("需調整 Safety SKU 佔比", format="%.1f%%"),
                        },
                    )
                    st.caption("同一 Buyer 的需調貨與需調整 Safety 並列顯示（已刪除重複；需調貨按 Stock Checking 同一準則；需調整範圍為 Safety 設定不足＋過高，貨量與調整量為淨額）。")
                else:
                    st.info("無符合條件的 Buyer 統計")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                _soos = int((stats or {}).get("sales_oos_days") or _HYBRID_SALES_OOS_DAYS_DEFAULT)
                _sover = int((stats or {}).get("sales_overstock_days") or _HYBRID_SALES_OVERSTOCK_DAYS_DEFAULT)
                _sminu = int((stats or {}).get("sales_overstock_min_units") or _HYBRID_SALES_OVERSTOCK_MIN_UNITS_DEFAULT)
                st.markdown("#### ⑤ 銷量 × 存貨分類交叉表（統計範圍為全部店舖×SKU 列）")
                _sales_block = _build_hybrid_sales_summary(raw_df)
                if not _sales_block.empty:
                    st.dataframe(_sales_block, width='stretch', hide_index=True)
                    st.caption(f"分類準則：高銷缺貨＝同 SKU 內屬高銷帶且店舖周轉日數 < {_soos} 日；"
                               f"低銷積壓＝低銷帶且周轉日數 ≥ {_sover} 日且庫存 ≥ {_sminu} 件；"
                               f"零銷積壓＝P90D 零銷售且庫存 ≥ {_sminu} 件；其餘為正常。"
                               "統計範圍為全部店舖×SKU 列（有別於 ①–④ 的調貨事件列範圍），無調貨事件時仍可查閱；"
                               "銷量帶按本次上傳資料內同 SKU 排名計算，篩選範圍不同時結果會不同。")
                else:
                    st.info("無符合資料")

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                st.markdown("#### ⑥ 全列 Safety 調整方向分類（增加 / 減少 / 不變；統計範圍為全部列）")
                _full_change = _build_hybrid_full_safety_change_summary(raw_df)
                if not _full_change.empty:
                    st.dataframe(_full_change, width='stretch', hide_index=True)
                    st.caption("統計範圍為全部店舖×SKU 列（預防性建議，不依賴調貨事件；ND 列不作上調）；"
                               "分類以「全列 Safety 建議調整量」的正負為準（正=增加、負=減少）；"
                               "總計列的 SKU 數為不重複 SKU，合計為淨調整量。")
                else:
                    st.info("無符合資料")

                st.markdown("#### ⑥ 全列 Safety 調整明細（SKU 級彙總）")
                _full_sku = _build_hybrid_full_safety_sku_detail(raw_df)
                if not _full_sku.empty:
                    st.dataframe(_full_sku, width='stretch', hide_index=True)
                    st.caption(f"共 {len(_full_sku):,} 個 SKU（全部 SKU，按 Brand / SKU 排序；店舖數按 Site Code 不重複計算）；"
                               "「現有／建議 Safety 設定合計」只累加需要調整的列；"
                               "淨調整量 = 該 SKU 各列「全列 Safety 建議調整量」加總。")
                else:
                    st.info("無符合資料")
            with tab_full:
                st.markdown("#### 全列預防性 Safety 設定建議 — 一次過設定適合的 Safety Stock，減少日後調貨次數")
                st.caption("統計範圍為全部店舖×SKU 列，不依賴調貨事件；與事件版同口徑（Safety 周轉所需量＋下調補底 3 件）；"
                           "ND 列不作上調，只可下調；以下只列出需要調整的列（設定正常列不佔版面）。")
                _full_detail = _build_hybrid_full_safety_detail(raw_df)
                if _full_detail is not None and not _full_detail.empty:
                    _full_view, _full_trunc = preview_dataframe(_full_detail, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_full_view.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    if _full_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_full_detail):,} 列；完整明細請下載 Excel 報表）")
                    _full_inc = int((stats or {}).get("full_under_rows", 0))
                    _full_dec = int((stats or {}).get("full_over_rows", 0))
                    st.caption(f"共 {len(_full_detail):,} 列需調整（需增加 {_full_inc:,} 列／需減少 {_full_dec:,} 列；"
                               "按 Brand / SKU / Site Code 排序；與 Excel「Safety 設定建議 (全列)」工作表同一份清單）。")
                else:
                    st.info("無符合資料（全部列設定正常，無須調整）")
            with tab_detail:
                _dv = st.radio(
                    "調貨方式", ["不限OM", "同OM"], horizontal=True, key="hy_detail_variant",
                    help="不限OM：來源固定 Non Tourist → Mix → Tourist 依序分配；"
                         "同OM：來源店須與接收店同 OM。Safety Review 與建議調整不受 OM 限制影響。"
                )
                _detail_df = _build_hybrid_transfer_detail(raw_df, variant="om" if _dv == "同OM" else "free")
                render_table_guide_card(
                    f"簡易調貨明細（{_dv}）",
                    sheet_name=f"簡易調貨明細 ({_dv})",
                    granularity="每行 ＝ 1 筆來源店 → 接收店調貨配對",
                    audience="店務／物流直接按表執貨",
                    scope_text=f"目前方案：{_dv}（共 {len(_detail_df):,} 筆配對行）",
                )
                if not _detail_df.empty:
                    _det_view, _det_trunc = preview_dataframe(_detail_df, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_det_view, width='stretch', hide_index=True)
                    if _det_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_detail_df):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無實際調貨資料")
            with tab_raw:
                _display_cols = [c for c in _hybrid_raw_display_columns(raw_df) if c in raw_df.columns]
                _display = raw_df[_display_cols]
                render_table_guide_card(
                    "RAW 完整明細（附所有調貨與 Safety 計算欄）",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU（全量明細）",
                    audience="進階對帳與樞紐分析",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel；不含 Item_Shop 與 Value 欄）",
                )
                st.dataframe(_display.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Safety Stock x NetStock Review_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Safety Stock x NetStock Review 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                disabled=hybrid_is_stale,
                width='stretch',
            )
    elif mode == "Stock Impact Analysis":
        st.caption("📦 以 **Shop Stock Qty = 0（缺貨）** 為核心，分析存貨對 Sold Qty 的因果影響（無貨就無銷售）。重點留意 Tourist 店舖。")

        warehouse_only = st.checkbox(
            "🏗️ 只分析 Warehouse SKU（建議）",
            value=True,
            key="si_warehouse_only",
            help="Warehouse SKU 受 D001 倉庫補貨影響，缺貨分析最具意義。取消勾選可納入 Vendor SKU。"
        )
        st.caption("💡 Vendor SKU 無 D001 倉庫概念，缺貨多為供應商因素而非存貨配置問題。")

        mtd_date = st.date_input(
            "📅 參考日期 (Sold Qty CM-MTD 的截止日期)",
            value=datetime.now().date() - timedelta(days=1),
            key="si_mtd_date",
            help="僅作 Sold Qty (CM-MTD) 語意參考。本模式直接使用原始 CM-MTD 數值，不做全月預估投射。"
        )
        st.caption(f"參考日期: {mtd_date.strftime('%Y-%m-%d')}（CM = 當月至今 {mtd_date.day} 日）")

        stock_threshold = st.number_input(
            "📦 低存貨門檻（只影響低存貨分配決策，不限制整體分析範圍）",
            value=1000,
            min_value=0,
            step=10,
            key="si_stock_threshold",
            help="設定為 0 時不標記低存貨 SKU。\n"
            "當設定為 N（N > 0），系統會在「SKU 月銷量和存量分析」\n"
            "和「低存貨 SKU 分配決策」中標記 D001 + Shop Stock < N 的低存貨 SKU。\n"
            "整體分析（缺貨、Brand/Buyer 彙總等）不受此門檻限制，涵蓋所有 SKU。"
        )
        st.caption(f"當前門檻: {stock_threshold} 件 — 只影響低存貨標記與分配決策，不限制報表範圍。")

        st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

        if st.button("⚙️ 執行缺貨銷售影響分析", type="primary", width='stretch'):
            _prog2 = st.progress(0, text="處理中... 0% | 開始處理...")
            _t0_2 = time.time()

            def _cb(pct, msg):
                _e = time.time() - _t0_2
                _eta2 = (_e / pct) - _e if pct > 0 else 0
                _prog2.progress(min(pct, 1.0), text=f"處理中... {pct*100:.0f}% | {msg} | 已用: {_e:.0f}s | 預計剩餘: {_eta2:.0f}s")

            try:
                def _cb_transform(pct, msg):
                    _cb(0.6 * pct, msg)

                def _cb_excel(pct, msg):
                    _cb(0.6 + 0.4 * pct, msg)

                _, summary_brand, summary_buyer, summary_category, summary_item_class, _, sku_diagnosis, inv_distribution, sku_monthly_analysis, raw_df, _warnings = transform_stock_impact(
                    df_input,
                    progress_callback=_cb_transform,
                    warehouse_only=warehouse_only,
                    stock_threshold=stock_threshold,
                    ref_date=mtd_date,
                )
                buf = generate_excel_stock_impact(summary_brand, summary_buyer, summary_category, summary_item_class, sku_diagnosis, inv_distribution, raw_df, progress_callback=_cb_excel, sku_monthly_analysis=sku_monthly_analysis, stock_threshold=stock_threshold, include_raw=_include_raw)

                st.session_state.stock_impact_processed = True
                st.session_state.stock_impact_summary_brand = summary_brand
                st.session_state.stock_impact_summary_buyer = summary_buyer
                st.session_state.stock_impact_summary_category = summary_category
                st.session_state.stock_impact_sku_diagnosis = sku_diagnosis
                st.session_state.stock_impact_inv_distribution = inv_distribution
                st.session_state.stock_impact_sku_monthly_analysis = sku_monthly_analysis
                # 只存 Dashboard 需要的欄位（節省 ~90% 記憶體）
                _slim_cols = ["Is Stock Impacted", "Shop Nature", "Shop Stock Qty (CM)",
                              "Turnday (Days)", "Mix Excess Stock", "Non Tourist Excess Stock",
                              "Adj. Safety Stock"]
                _available = [c for c in _slim_cols if c in raw_df.columns]
                st.session_state.stock_impact_raw_slim = raw_df[_available].copy() if _available else pd.DataFrame()
                _store_excel("stock_impact_excel_data", buf)
                st.session_state.stock_impact_warnings = _warnings
                _release_os_memory()
            except Exception as e:
                _prog2.empty()
                _tb = traceback.format_exc()
                print(f"❌ Stock Impact Analysis 處理失敗: {e}\n{_tb}")
                st.error(f"❌ Stock Impact Analysis 處理失敗: {e}\n\n詳細錯誤: {_tb}")
                st.stop()

            _prog2.empty()
            st.success("🎉 缺貨銷售影響分析完成！")
            if _warnings:
                for _w in _warnings:
                    st.warning(f"⚠️ {_w}")

        if st.session_state.stock_impact_processed:
            summary_brand = st.session_state.stock_impact_summary_brand
            summary_buyer = st.session_state.stock_impact_summary_buyer
            summary_category = st.session_state.stock_impact_summary_category
            sku_diagnosis = st.session_state.stock_impact_sku_diagnosis
            inv_distribution = st.session_state.stock_impact_inv_distribution
            sku_monthly_analysis = st.session_state.stock_impact_sku_monthly_analysis
            raw_slim = st.session_state.stock_impact_raw_slim
            excel_data = st.session_state.stock_impact_excel_data

            from transformer import _safe_numeric, _safe_default_series
            import pandas as _pd

            # 存貨分佈指標計算（使用 raw_slim 節省記憶體）
            nature_s = raw_slim["Shop Nature"].fillna("").astype(str) if "Shop Nature" in raw_slim.columns else _pd.Series([""]*len(raw_slim))
            cm_stock_s = _safe_numeric(raw_slim.get("Shop Stock Qty (CM)", _safe_default_series(0, raw_slim.index)))
            turnday_s = _pd.to_numeric(raw_slim.get("Turnday (Days)", _safe_default_series(0, raw_slim.index)), errors="coerce")
            impacted_mask = raw_slim["Is Stock Impacted"] if "Is Stock Impacted" in raw_slim.columns else _pd.Series([False]*len(raw_slim))

            # Tourist 缺貨行數（高銷售店無貨）
            tourist_oos_rows = int(((nature_s == "Tourist") & (cm_stock_s <= 0) & impacted_mask).sum())
            # Tourist 缺貨數量（缺失件數 = max(0, Adj. Safety Stock - Shop Stock Qty (CM))）
            _adj_ss_s = _safe_numeric(raw_slim.get("Adj. Safety Stock", _safe_default_series(0, raw_slim.index)))
            _oos_mask = (nature_s == "Tourist") & (cm_stock_s <= 0) & impacted_mask
            tourist_oos_qty = int(np.maximum(0, (_adj_ss_s - cm_stock_s))[_oos_mask].sum())
            # 曾缺貨 Tourist 行數（含已恢復，不限 CM 當期缺貨）
            tourist_oos_broader = int(((nature_s == 'Tourist') & impacted_mask).sum())
            # Non Tourist 可釋存貨（>14日標準，與 Mix 一致）
            nt_excess_total = int(_safe_numeric(raw_slim.get("Non Tourist Excess Stock", _safe_default_series(0, raw_slim.index))).sum())
            # Mix 可釋放存貨件數（>14日標準）
            mix_excess_total = int(_safe_numeric(raw_slim.get("Mix Excess Stock", _safe_default_series(0, raw_slim.index))).sum())
            # 存貨失衡 SKU 數
            imbalance_sku = inv_distribution.get("imbalance_sku", _pd.DataFrame()) if inv_distribution else _pd.DataFrame()
            imbalance_count = len(imbalance_sku)
            # 可調貨優先分析（Tourist缺貨 + 同SKU在Mix/NT有可釋放件數）
            tp_data = inv_distribution.get("transfer_priority", {}) if inv_distribution else {}
            tp_summary = tp_data.get("summary", _pd.DataFrame()) if isinstance(tp_data, dict) else _pd.DataFrame()
            tp_detail = tp_data.get("detail", _pd.DataFrame()) if isinstance(tp_data, dict) else _pd.DataFrame()
            transferrable_tourist_rows = 0
            transferrable_sku_count = 0
            if tp_summary is not None and not tp_summary.empty:
                _s = tp_summary.iloc[0]
                transferrable_tourist_rows = int(_s.get("可調貨Tourist行數", 0))
                transferrable_sku_count = int(_s.get("可調貨SKU數", 0))
            # 各 Nature 平均 Turnday
            tourist_td = turnday_s[nature_s == "Tourist"]
            tourist_avg_td = round(float(tourist_td.mean()), 1) if tourist_td.notna().any() and len(tourist_td) else 0
            mix_td = turnday_s[nature_s == "Mix"]
            mix_avg_td = round(float(mix_td.mean()), 1) if mix_td.notna().any() and len(mix_td) else 0
            # Non Tourist 平均 Turnday
            nt_td = turnday_s[nature_s == "Non Tourist"]
            nt_avg_td = round(float(nt_td.mean()), 1) if nt_td.notna().any() and len(nt_td) else 0
            # 受影響最嚴重 Buyer
            top_buyer_name = "—"
            top_buyer_loss = 0
            if summary_buyer is not None and not summary_buyer.empty and "Buyer" in summary_buyer.columns:
                _buyer_data = summary_buyer[~summary_buyer["Buyer"].isin(["總計", ""])]
                if not _buyer_data.empty and "Tourist 缺貨行數" in _buyer_data.columns:
                    _top = _buyer_data.sort_values("Tourist 缺貨行數", ascending=False).iloc[0]
                    top_buyer_name = str(_top["Buyer"])
                    top_buyer_loss = int(_top.get("Tourist 缺貨行數", 0))

            st.markdown('<div class="section-banner"><h3>📦 存貨分佈分析摘要 (Stock Impact Dashboard)</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="Stock Impact Analysis",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    "範圍：僅 Warehouse SKU" if warehouse_only else "範圍：Warehouse＋Vendor",
                    f"低存貨門檻：< {stock_threshold:,} 件" if stock_threshold else "低存貨標記：關閉",
                    f"參考日：{mtd_date.strftime('%Y-%m-%d')}",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 Stock Impact Analysis", "dl_top_impact")

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #DC2626;">
                    <div class="metric-title">⭐ Tourist 缺貨行數</div>
                    <div class="metric-value" style="color: #DC2626;">{tourist_oos_rows:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">行</span></div>
                    <div class="metric-desc">高銷售店無貨（只計 RF）｜單位：行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">Non Tourist 可釋存貨</div>
                    <div class="metric-value" style="color: #d97706;">{nt_excess_total:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                    <div class="metric-desc">超過14日標準可釋放｜單位：件數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #ea580c;">
                    <div class="metric-title">Mix 可釋放存貨</div>
                    <div class="metric-value" style="color: #ea580c;">{mix_excess_total:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                    <div class="metric-desc">超過14日標準可釋放｜單位：件數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">存貨失衡 SKU 數</div>
                    <div class="metric-value" style="color: #dc2626;">{imbalance_count:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                    <div class="metric-desc">Tourist缺貨+其他過剩｜單位：SKU數</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">Tourist 平均Turnday</div>
                    <div class="metric-value" style="color: #7c3aed;">{tourist_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                    <div class="metric-desc">Tourist 平均存貨天數｜單位：日</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">Mix 平均Turnday</div>
                    <div class="metric-value" style="color: #0284c7;">{mix_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                    <div class="metric-desc">Mix 平均存貨天數｜單位：日</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">Non Tourist 平均Turnday</div>
                    <div class="metric-value" style="color: #0891b2;">{nt_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                    <div class="metric-desc">Non Tourist 平均存貨天數｜單位：日</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #1E40AF;">
                    <div class="metric-title">受影響最嚴重 Buyer</div>
                    <div class="metric-value" style="color: #1E40AF; font-size: 1.1rem;">{top_buyer_name}</div>
                    <div class="metric-desc">Tourist 缺貨行數: {top_buyer_loss:,} 行</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r3_col1, r3_col2, r3_col3, r3_col4 = st.columns(4)
            with r3_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">🔄 可調貨Tourist行數</div>
                    <div class="metric-value" style="color: #059669;">{transferrable_tourist_rows:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">行</span></div>
                    <div class="metric-desc">Tourist缺貨+同SKU在Mix/NT有可釋放件數｜單位：行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r3_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0D9488;">
                    <div class="metric-title">📦 可調貨SKU數</div>
                    <div class="metric-value" style="color: #0D9488;">{transferrable_sku_count:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                    <div class="metric-desc">涉及的不重複SKU｜單位：SKU數</div>
                </div>
                """, unsafe_allow_html=True)
            with r3_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #DC2626;">
                    <div class="metric-title">📉 Tourist 缺貨數量</div>
                    <div class="metric-value" style="color: #DC2626;">{tourist_oos_qty:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                    <div class="metric-desc">缺失件數 = Safety − Shop Net Stock｜單位：件數</div>
                </div>
                """, unsafe_allow_html=True)

            with r3_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #6366F1;">
                    <div class="metric-title">🕐 曾缺貨Tourist行數(含已恢復)</div>
                    <div class="metric-value" style="color: #6366F1;">{tourist_oos_broader:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">行</span></div>
                    <div class="metric-desc">任何一期曾缺貨的Tourist RF行數｜含已恢復供貨</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            low_stock_total = 0
            low_stock_item_class = pd.DataFrame()
            if sku_monthly_analysis is not None and not sku_monthly_analysis.empty and "低存貨" in sku_monthly_analysis.columns:
                low_stock_total = int(sku_monthly_analysis["低存貨"].sum())
                low_stock_item_class = _build_low_stock_item_class_summary(sku_monthly_analysis)

            r4_col1, r4_col2, r4_col3, r4_col4 = st.columns(4)
            with r4_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #DC2626;">
                    <div class="metric-title">🔴 低存貨 SKU 總數</div>
                    <div class="metric-value" style="color: #DC2626;">{low_stock_total:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                    <div class="metric-desc">D001+店舖存貨&lt;{stock_threshold}件｜單位：SKU數</div>
                </div>
                """, unsafe_allow_html=True)

            if low_stock_item_class is not None and not low_stock_item_class.empty:
                st.markdown("#### 🔴 低存貨 SKU 按 Item Class 分類")
                st.dataframe(low_stock_item_class, width='stretch', hide_index=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            impact_tabs = st.tabs(["⭐ 存貨分佈（建議先看）", "📦 SKU月銷量和存量", "🏷️ By Brand", "👤 By Buyer", "📦 By Category", "🔍 SKU 缺貨 Review"])

            with impact_tabs[0]:
                render_table_guide_card(
                    "存貨分佈、失衡 SKU 與低存貨分配決策",
                    sheet_name="Stock Impact Dashboard / 存貨分佈",
                    granularity="含 Mix/NT Turnday 分級、Shop Nature 對比、失衡 SKU 清單與低存貨決策",
                    audience="營運與採購主管診斷跨 Nature 配置失衡",
                    scope_text=f"Tourist 缺貨 {tourist_oos_rows:,} 行 · 失衡 SKU {imbalance_count:,} 款",
                )
                if inv_distribution:
                    mix_td = inv_distribution.get("mix_turnday")
                    nt_td = inv_distribution.get("nt_turnday")
                    nat_cmp = inv_distribution.get("nature_compare")
                    imb = inv_distribution.get("imbalance_sku")
                    if mix_td is not None and not mix_td.empty:
                        st.markdown("**Mix 店舖 Turnday 分級**")
                        st.dataframe(mix_td, width='stretch', hide_index=True)
                    if nt_td is not None and not nt_td.empty:
                        st.markdown("**Non Tourist 店舖 Turnday 分級**")
                        st.dataframe(nt_td, width='stretch', hide_index=True)
                    if nat_cmp is not None and not nat_cmp.empty:
                        st.markdown("**各 Shop Nature 存貨分佈對比**")
                        st.dataframe(nat_cmp, width='stretch', hide_index=True)
                    if imb is not None and not imb.empty:
                        st.markdown(f"**存貨失衡 SKU 清單**（{len(imb):,} 個 SKU，Tourist 缺貨 + Non Tourist/Mix 過剩）")
                        st.dataframe(imb, width='stretch', hide_index=True)
                        # 註解（計算方式說明）
                        if hasattr(imb, "attrs") and "annotation" in imb.attrs:
                            with st.expander("📝 計算方式說明"):
                                st.caption(imb.attrs["annotation"])
                    else:
                        st.info("無存貨失衡 SKU")
                    # B4: 低存貨 SKU 分配決策
                    low_alloc = inv_distribution.get("low_stock_allocation")
                    if low_alloc is not None and not low_alloc.empty:
                        st.markdown(f"**⚖️ 低存貨 SKU 分配決策**（D001 + Shop Stock < {int(low_alloc.iloc[0]['低存貨門檻(件)'])} 件 → 是否減少 Non Tourist RF 店舖）")
                        st.caption("NT_RF 無銷售有存貨 = 浪費應減店；ND 囤積 = 計畫淘汰佔用存貨")
                        # 轉置為 2 欄（指標/數值）方便閱讀
                        la_display = low_alloc.T.reset_index()
                        la_display.columns = ["指標", "數值"]
                        st.dataframe(la_display, width='stretch', hide_index=True)
                    else:
                        st.info("無低存貨 SKU 分配決策數據")
                    # B5: 可調貨優先 SKU 清單
                    if tp_detail is not None and not tp_detail.empty:
                        summary_text = f"可調貨Tourist行數: {transferrable_tourist_rows:,} 行｜可調貨SKU數: {transferrable_sku_count:,} 個"
                        st.markdown(f"**🔄 可調貨優先 SKU 清單**（Tourist缺貨 + 同SKU在Mix/NT有可釋放件數 → 優先調貨）")
                        st.caption(summary_text)
                        st.dataframe(tp_detail, width='stretch', hide_index=True)
                    else:
                        st.info("無可調貨優先 SKU（所有Tourist缺貨SKU在Mix/NT均無可釋放存貨）")
                else:
                    st.info("無存貨分佈數據")

            with impact_tabs[1]:
                st.markdown("#### 📦 SKU 月銷量和存量分析（按 Shop Nature）")
                st.caption("各 SKU 在 Tourist/Mix/Non Tourist 店舖的月均銷售（P90D/3）與當期庫存（CM Shop Stock）。低存貨 SKU 優先顯示。")
                if sku_monthly_analysis is not None and not sku_monthly_analysis.empty:
                    low_count = int(sku_monthly_analysis["低存貨"].sum()) if "低存貨" in sku_monthly_analysis.columns else 0
                    st.markdown(f"**共 {len(sku_monthly_analysis):,} 個 SKU** — 🔴 低存貨 SKU: {low_count:,} 個（D001 + Shop Stock < {stock_threshold} 件）")
                    _si_m_view, _si_m_trunc = preview_dataframe(sku_monthly_analysis, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_si_m_view, width='stretch', hide_index=True)
                    if _si_m_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(sku_monthly_analysis):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無 SKU 月銷量/存量數據")

            with impact_tabs[2]:
                st.markdown("#### Brand 層級缺貨影響分析")
                st.caption("💡 「Tourist 缺貨行數」含已恢復供貨的店舖（不限當期 CM 缺貨）。Dashboard 的 ⭐「Tourist 缺貨行數」僅計當期仍在缺貨的店舖。")
                if summary_brand is not None and not summary_brand.empty:
                    st.dataframe(summary_brand, width='stretch', hide_index=True)
                else:
                    st.info("無 Brand 層級缺貨影響數據")

            with impact_tabs[3]:
                st.markdown("#### Buyer 層級缺貨影響分析")
                st.caption("💡 「Tourist 缺貨行數」含已恢復供貨的店舖（不限當期 CM 缺貨）。Dashboard 的 ⭐「Tourist 缺貨行數」僅計當期仍在缺貨的店舖。")
                if summary_buyer is not None and not summary_buyer.empty:
                    st.dataframe(summary_buyer, width='stretch', hide_index=True)
                else:
                    st.info("無 Buyer 層級缺貨影響數據")

            with impact_tabs[4]:
                st.markdown("#### Category (Adj. MCH1) 層級缺貨影響分析")
                st.caption("💡 「Tourist 缺貨行數」含已恢復供貨的店舖（不限當期 CM 缺貨）。Dashboard 的 ⭐「Tourist 缺貨行數」僅計當期仍在缺貨的店舖。")
                if summary_category is not None and not summary_category.empty:
                    st.dataframe(summary_category, width='stretch', hide_index=True)
                else:
                    st.info("無 Category 層級缺貨影響數據（若缺少 Adj. MCH1 欄位則無法產出）")

            with impact_tabs[5]:
                st.markdown("#### 🔍 by-SKU 缺貨 Review（Tourist + Mix + Non Tourist）")
                st.caption("每個缺貨 SKU 的 Tourist/Mix/Non Tourist 缺貨店數、D001 倉庫三期貨量與店舖總存貨。🟧 **倉庫有貨** = 補貨流程問題；⬜ **源頭斷貨** = 倉庫也斷貨需上游補貨。")
                if sku_diagnosis is not None and not sku_diagnosis.empty:
                    # 統計摘要
                    d001_restock = int((sku_diagnosis["D001 狀態"] == "倉庫有貨").sum())
                    d001_source = int((sku_diagnosis["D001 狀態"] == "源頭斷貨").sum())
                    st.markdown(f"**共 {len(sku_diagnosis):,} 個缺貨 SKU** — 🟧 補貨問題: {d001_restock:,} 個｜⬜ 源頭斷貨: {d001_source:,} 個")
                    _si_d_view, _si_d_trunc = preview_dataframe(sku_diagnosis, limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_si_d_view, width='stretch', hide_index=True)
                    if _si_d_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(sku_diagnosis):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無 Tourist / Mix / Non Tourist 缺貨 SKU")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Stock Impact Analysis_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載缺貨銷售影響分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )
    elif mode == "Stock Impact Analysis (簡化)":
        st.caption("📦 簡化版缺貨銷售影響分析 — 輸出 **RAW**（含 Total Stock/SOH Tier 等擴充欄位）、**SKU Monthly Sales&Store**、**New**（店舖 SOH Tier 分佈）、**Stock Impact Dashboard** 四個工作表。")

        warehouse_only = st.checkbox(
            "🏗️ 只分析 Warehouse SKU（建議）",
            value=True,
            key="sir_warehouse_only",
            help="Warehouse SKU 受 D001 倉庫補貨影響，缺貨分析最具意義。取消勾選可納入 Vendor SKU。"
        )

        mtd_date = st.date_input(
            "📅 參考日期 (Sold Qty CM-MTD 的截止日期)",
            value=datetime.now().date() - timedelta(days=1),
            key="sir_mtd_date",
            help="僅作 Sold Qty (CM-MTD) 語意參考。"
        )

        stock_threshold = st.number_input(
            "📦 低存貨門檻",
            value=1000,
            min_value=0,
            step=10,
            key="sir_stock_threshold",
            help="設定為 0 時不標記低存貨 SKU。"
        )

        st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

        if st.button("⚙️ 執行簡化版缺貨銷售影響分析", type="primary", width='stretch'):
            _prog3 = st.progress(0, text="處理中... 0% | 開始處理...")
            _t0_3 = time.time()

            def _cb(pct, msg):
                _e = time.time() - _t0_3
                _eta3 = (_e / pct) - _e if pct > 0 else 0
                _prog3.progress(min(pct, 1.0), text=f"處理中... {pct*100:.0f}% | {msg} | 已用: {_e:.0f}s | 預計剩餘: {_eta3:.0f}s")

            try:
                def _cb_transform(pct, msg):
                    _cb(0.6 * pct, msg)

                def _cb_excel(pct, msg):
                    _cb(0.6 + 0.4 * pct, msg)

                _, _, _, _, _, _, _, _, _, raw_df, _warnings = transform_stock_impact(
                    df_input,
                    progress_callback=_cb_transform,
                    warehouse_only=warehouse_only,
                    stock_threshold=stock_threshold,
                    ref_date=mtd_date,
                )
                sku_monthly_simp = _build_sku_monthly_analysis_simplified(raw_df, stock_threshold=stock_threshold)
                sku_soh_summary = _build_sku_soh_tier_summary(raw_df)
                buf = generate_excel_stock_impact_simplified(raw_df, progress_callback=_cb_excel, sku_monthly_analysis=sku_monthly_simp, stock_threshold=stock_threshold, sku_soh_summary=sku_soh_summary, include_raw=_include_raw)

                # 儲存 Dashboard 需要的精簡欄位（節省 ~90% 記憶體）
                _slim_cols = ["Is Stock Impacted", "Shop Nature", "Shop Stock Qty (CM)",
                              "Turnday (Days)", "Mix Excess Stock", "Non Tourist Excess Stock",
                              "Adj. Safety Stock"]
                _available = [c for c in _slim_cols if c in raw_df.columns]
                st.session_state.stock_impact_simp_raw_slim = raw_df[_available].copy() if _available else pd.DataFrame()

                del raw_df

                st.session_state.stock_impact_simp_processed = True
                st.session_state.stock_impact_simp_sku_monthly_analysis = sku_monthly_simp
                st.session_state.stock_impact_simp_sku_soh_summary = sku_soh_summary
                _store_excel("stock_impact_simp_excel_data", buf)
                st.session_state.stock_impact_simp_warnings = _warnings
                _release_os_memory()
            except Exception as e:
                _prog3.empty()
                _tb = traceback.format_exc()
                print(f"❌ Stock Impact Analysis (簡化) 處理失敗: {e}\n{_tb}")
                st.error(f"❌ Stock Impact Analysis (簡化) 處理失敗: {e}\n\n詳細錯誤: {_tb}")
                st.stop()

            _prog3.empty()
            st.success("🎉 簡化版缺貨銷售影響分析完成！")
            if _warnings:
                for _w in _warnings:
                    st.warning(f"⚠️ {_w}")

        if st.session_state.stock_impact_simp_processed:
            sku_monthly_simp = st.session_state.stock_impact_simp_sku_monthly_analysis
            excel_data = st.session_state.stock_impact_simp_excel_data
            raw_slim = st.session_state.stock_impact_simp_raw_slim

            # ── 簡化版 Dashboard：8 個指標（全從 raw_df 計算） ──
            if raw_slim is not None and not raw_slim.empty:
                from transformer import _safe_numeric, _safe_default_series
                import pandas as _pd

                nature_s = raw_slim["Shop Nature"].fillna("").astype(str) if "Shop Nature" in raw_slim.columns else _pd.Series([""]*len(raw_slim))
                cm_stock_s = _safe_numeric(raw_slim.get("Shop Stock Qty (CM)", _safe_default_series(0, raw_slim.index)))
                turnday_s = _pd.to_numeric(raw_slim.get("Turnday (Days)", _safe_default_series(0, raw_slim.index)), errors="coerce")
                impacted_mask = raw_slim["Is Stock Impacted"] if "Is Stock Impacted" in raw_slim.columns else _pd.Series([False]*len(raw_slim))

                # 指標計算
                tourist_oos_rows = int(((nature_s == "Tourist") & (cm_stock_s <= 0) & impacted_mask).sum())
                _adj_ss_s = _safe_numeric(raw_slim.get("Adj. Safety Stock", _safe_default_series(0, raw_slim.index)))
                _oos_mask = (nature_s == "Tourist") & (cm_stock_s <= 0) & impacted_mask
                tourist_oos_qty = int(np.maximum(0, (_adj_ss_s - cm_stock_s))[_oos_mask].sum())
                tourist_oos_broader = int(((nature_s == 'Tourist') & impacted_mask).sum())
                nt_excess_total = int(_safe_numeric(raw_slim.get("Non Tourist Excess Stock", _safe_default_series(0, raw_slim.index))).sum())
                mix_excess_total = int(_safe_numeric(raw_slim.get("Mix Excess Stock", _safe_default_series(0, raw_slim.index))).sum())
                tourist_td = turnday_s[nature_s == "Tourist"]
                tourist_avg_td = round(float(tourist_td.mean()), 1) if tourist_td.notna().any() and len(tourist_td) else 0
                mix_td = turnday_s[nature_s == "Mix"]
                mix_avg_td = round(float(mix_td.mean()), 1) if mix_td.notna().any() and len(mix_td) else 0
                nt_td = turnday_s[nature_s == "Non Tourist"]
                nt_avg_td = round(float(nt_td.mean()), 1) if nt_td.notna().any() and len(nt_td) else 0

                st.markdown('<div class="section-banner"><h3>📦 存貨分佈分析摘要 (Stock Impact Dashboard - 簡化)</h3></div>', unsafe_allow_html=True)
                render_result_context_bar(
                    mode_name="Stock Impact Analysis (簡化)",
                    file_name=st.session_state.get("_ui_file_name"),
                    valid_rows=st.session_state.get("_ui_valid_rows"),
                    param_chips=["輕量 4 表版：RAW / SKU Monthly / New / Dashboard"],
                    blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
                )
                _top_download_button(excel_data, "I14 Stock Impact Analysis (Simplified)", "dl_top_impact_simp")

                r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
                with r1_col1:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #DC2626;">
                        <div class="metric-title">⭐ Tourist 缺貨行數</div>
                        <div class="metric-value" style="color: #DC2626;">{tourist_oos_rows:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">行</span></div>
                        <div class="metric-desc">高銷售店無貨（只計 RF）｜單位：行數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r1_col2:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #d97706;">
                        <div class="metric-title">Non Tourist 可釋存貨</div>
                        <div class="metric-value" style="color: #d97706;">{nt_excess_total:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                        <div class="metric-desc">超過14日標準可釋放｜單位：件數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r1_col3:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #ea580c;">
                        <div class="metric-title">Mix 可釋放存貨</div>
                        <div class="metric-value" style="color: #ea580c;">{mix_excess_total:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                        <div class="metric-desc">超過14日標準可釋放｜單位：件數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r1_col4:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #DC2626;">
                        <div class="metric-title">📉 Tourist 缺貨數量</div>
                        <div class="metric-value" style="color: #DC2626;">{tourist_oos_qty:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">件</span></div>
                        <div class="metric-desc">缺失件數 = Safety − Shop Net Stock｜單位：件數</div>
                    </div>
                    """, unsafe_allow_html=True)

                st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

                r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
                with r2_col1:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #7c3aed;">
                        <div class="metric-title">Tourist 平均Turnday</div>
                        <div class="metric-value" style="color: #7c3aed;">{tourist_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                        <div class="metric-desc">Tourist 平均存貨天數｜單位：日</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r2_col2:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #0284c7;">
                        <div class="metric-title">Mix 平均Turnday</div>
                        <div class="metric-value" style="color: #0284c7;">{mix_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                        <div class="metric-desc">Mix 平均存貨天數｜單位：日</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r2_col3:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #0891b2;">
                        <div class="metric-title">Non Tourist 平均Turnday</div>
                        <div class="metric-value" style="color: #0891b2;">{nt_avg_td:.1f}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">日</span></div>
                        <div class="metric-desc">Non Tourist 平均存貨天數｜單位：日</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r2_col4:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #6366F1;">
                        <div class="metric-title">🕐 曾缺貨Tourist行數(含已恢復)</div>
                        <div class="metric-value" style="color: #6366F1;">{tourist_oos_broader:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">行</span></div>
                        <div class="metric-desc">任何一期曾缺貨的Tourist RF行數｜含已恢復供貨</div>
                    </div>
                    """, unsafe_allow_html=True)
                st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

                low_stock_total_s = 0
                low_stock_item_class_s = pd.DataFrame()
                if sku_monthly_simp is not None and not sku_monthly_simp.empty and "低存貨" in sku_monthly_simp.columns:
                    low_stock_total_s = int(sku_monthly_simp["低存貨"].sum())
                    low_stock_item_class_s = _build_low_stock_item_class_summary(sku_monthly_simp)

                # 有賣VS有貨新指標（從 sku_soh_summary 計算）
                cm_lt50_s = 0
                cm_lt30_s = 0
                cm_no_stock_s = 0
                band_df_s = pd.DataFrame()
                sku_soh = st.session_state.get("stock_impact_simp_sku_soh_summary")
                if sku_soh is not None and not sku_soh.empty:
                    cm_oh = pd.to_numeric(sku_soh.get("有貨店舖 (CM)", pd.Series(0)), errors="coerce").fillna(0)
                    cm_ratio = pd.to_numeric(sku_soh.get("有賣VS有貨 (CM)", pd.Series(np.nan)), errors="coerce")
                    cm_lt50_s = int(((cm_oh > 0) & (cm_ratio < 0.5)).sum())
                    cm_lt30_s = int(((cm_oh > 0) & (cm_ratio < 0.3)).sum())
                    cm_no_stock_s = int((cm_oh == 0).sum())
                    band_df_s = _build_sell_through_band_summary(sku_soh)

                r3_col1, r3_col2, r3_col3, r3_col4 = st.columns(4)
                with r3_col1:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #DC2626;">
                        <div class="metric-title">🔴 低存貨 SKU 總數</div>
                        <div class="metric-value" style="color: #DC2626;">{low_stock_total_s:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                        <div class="metric-desc">D001+店舖存貨&lt;{stock_threshold}件｜單位：SKU數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r3_col2:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #ea580c;">
                        <div class="metric-title">📉 CM 有賣/有貨&lt;50% SKU</div>
                        <div class="metric-value" style="color: #ea580c;">{cm_lt50_s:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                        <div class="metric-desc">有貨店舖>0 且 有賣÷有貨&lt;50%｜單位：SKU數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r3_col3:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #DC2626;">
                        <div class="metric-title">🔻 CM 有賣/有貨&lt;30% SKU</div>
                        <div class="metric-value" style="color: #DC2626;">{cm_lt30_s:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                        <div class="metric-desc">有貨店舖>0 且 有賣÷有貨&lt;30%｜單位：SKU數</div>
                    </div>
                    """, unsafe_allow_html=True)
                with r3_col4:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: #475569;">
                        <div class="metric-title">⬜ CM 完全無貨 SKU</div>
                        <div class="metric-value" style="color: #475569;">{cm_no_stock_s:,}<span style="font-size:0.45em; font-weight:normal; margin-left:4px;">個</span></div>
                        <div class="metric-desc">有貨店舖 (CM)=0｜單位：SKU數</div>
                    </div>
                    """, unsafe_allow_html=True)

                # 有賣VS有貨比率分佈表
                if band_df_s is not None and not band_df_s.empty:
                    st.markdown("#### 📊 有賣VS有貨比率分佈（按 SKU 數）")
                    st.dataframe(band_df_s, width='stretch', hide_index=True)

                if low_stock_item_class_s is not None and not low_stock_item_class_s.empty:
                    st.markdown("#### 🔴 低存貨 SKU 按 Item Class 分類")
                    st.dataframe(low_stock_item_class_s, width='stretch', hide_index=True)

                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            if sku_monthly_simp is not None and not sku_monthly_simp.empty:
                low_count = int(sku_monthly_simp["低存貨"].sum()) if "低存貨" in sku_monthly_simp.columns else 0
                st.markdown(f"**共 {len(sku_monthly_simp):,} 個 SKU** — 🔴 低存貨 SKU: {low_count:,} 個")
                _si_s_view, _si_s_trunc = preview_dataframe(sku_monthly_simp, limit=500, low_memory=_is_low_memory_mode())
                st.dataframe(_si_s_view, width='stretch', hide_index=True)
                if _si_s_trunc:
                    st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(sku_monthly_simp):,} 列；完整明細請下載 Excel 報表）")
            else:
                st.info("無 SKU 月銷量/存量數據")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Stock Impact Analysis (Simplified)_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載簡化版缺貨銷售影響分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )
    else:
        if mode == "OOS Review":
            oos_calc_mode = st.radio(
                "📊 Safety Qty 計算基準",
                options=["MTD (Sold Qty CM-MTD)", "P90D (Shop Monthly Sold Qty)"],
                index=0,
                horizontal=True,
                key="oos_calc_mode",
                help="MTD：使用本月至今銷售（CM-MTD）推算全月；P90D：使用過去90天月均銷售（P90D）"
            )
            oos_calc_mode_value = "mtd" if oos_calc_mode.startswith("MTD") else "p90d"

            if oos_calc_mode_value == "mtd":
                mtd_date = st.date_input(
                    "📅 MTD 日期 (Sold Qty CM-MTD 的截止日期)",
                    value=datetime.now().date() - timedelta(days=1),
                    key="oo_mtd_date",
                    help="選擇 MTD (Month-To-Date) 截止日期，系統將據此推算月度預估銷售量。"
                )
            else:
                mtd_date = st.date_input(
                    "📅 MTD 日期 (僅供 Projected Monthly 顯示)",
                    value=datetime.now().date() - timedelta(days=1),
                    key="oo_mtd_date",
                    help="Projected Monthly Sold Qty 欄位顯示用，不影響 Safety Qty 建議計算。"
                )
            mtd_days = mtd_date.day
            month_total_days = calendar.monthrange(mtd_date.year, mtd_date.month)[1]
            st.caption(f"MTD: {mtd_days}日，當月共 {month_total_days} 日")

        if mode == "NDRF 月份對比":
            _all_months = sorted(df_input["Month"].dropna().unique())
            if len(_all_months) < 2:
                st.error(f"❌ 來源檔案的「Month」欄位至少需有 2 個不同月份值，目前僅有: {_all_months}")
                st.stop()
            col_month_a, col_month_b = st.columns(2)
            with col_month_a:
                month_a_selected = st.selectbox(
                    "📅 選擇對比月份 A",
                    options=_all_months,
                    index=0,
                    key="ndrf_month_a",
                    help="選擇月份 A（對比的基準月份）"
                )
            with col_month_b:
                month_b_selected = st.selectbox(
                    "📅 選擇對比月份 B",
                    options=_all_months,
                    index=min(1, len(_all_months) - 1),
                    key="ndrf_month_b",
                    help="選擇月份 B（對比的比較月份）"
                )
            if month_a_selected == month_b_selected:
                st.warning("⚠️ 月份 A 與月份 B 相同，對比將無差異。請選擇不同月份。")

        if mode == "Safety Stock 月度變化分析":
            st.warning("⚠️ 此模式必須包含 MONTH 與 YEAR 欄位（位於來源檔案尾部），用以分類每個月的變化；缺少任一欄即停止。")
            _safm_cols = [str(c) for c in df_input.columns]
            _safm_has_my = any(c.strip().lower() == "month" for c in _safm_cols if isinstance(c, str)) and any(c.strip().lower() == "year" for c in _safm_cols if isinstance(c, str))
            if not _safm_has_my:
                st.error("❌ 來源檔案缺少 MONTH／YEAR 欄位，此模式無法執行。請確認檔案尾部包含 MONTH 與 YEAR 後再上載。")
                st.stop()
            _safm_ym_preview = []
            try:
                _m_num = pd.to_numeric(df_input[[c for c in df_input.columns if isinstance(c, str) and c.strip().lower() == "month"][0]], errors="coerce")
                _y_num = pd.to_numeric(df_input[[c for c in df_input.columns if isinstance(c, str) and c.strip().lower() == "year"][0]], errors="coerce")
                _valid = _m_num.notna() & _y_num.notna()
                _safm_ym_preview = sorted(((_y_num[_valid].round().astype(int).astype(str) + "-" + _m_num[_valid].round().astype(int).astype(str).str.zfill(2)).unique().tolist()))
            except (IndexError, KeyError, ValueError):
                _safm_ym_preview = []
            if _safm_ym_preview:
                st.caption(f"偵測到月份：{'、'.join(_safm_ym_preview)}（至少需 2 個月份方可作相鄰月份環比）")
            safm_ref_date = st.date_input(
                "📅 數據截止日（最新月份月化基準；預設昨日）",
                value=datetime.now().date() - timedelta(days=1),
                key="safm_ref_date",
                help="除上載當月外，其餘月份的 CM - MTD 已是足月實績；上載當月的 CM - MTD 含至「數據截止日」當日的資料。月化係數＝當月總日數 ÷ 截止日日號，僅套用於最新月份的 Sold Qty 與 Net Sales（兩欄同時月化）；截止日與最新月份不一致時不作月化。",
            )
            try:
                _safm_mt = calendar.monthrange(safm_ref_date.year, safm_ref_date.month)[1]
                st.caption(f"數據截止日：{safm_ref_date.isoformat()}（當月共 {_safm_mt} 日；最新月份按此月化，舊月份係數為 1）")
            except (TypeError, ValueError):
                pass

        if mode == "Stock Checking":
            sc_top = st.columns(2)
            with sc_top[0]:
                turnday_threshold = st.number_input(
                    "🔁 Tourist 加總 TurnDay 門檻 (日)",
                    min_value=1, max_value=365, value=14, step=1,
                    key="sc_ttd",
                    help="該 SKU 所有 Tourist 店的庫存加總 ÷ 月銷加總 × 30.5（與 Summary 同一準則）低於此值時，才列入調貨候選。"
                )
            with sc_top[1]:
                d001_threshold = st.number_input(
                    "🏭 D001 庫存門檻 (件)",
                    min_value=0, max_value=1000000, value=100, step=10,
                    key="sc_d001",
                    help="當 D001 Net Stock Qty (CM) 低於此值且 Tourist 加總 TurnDay 低於門檻時，才標示需要調貨。"
                )
            st.caption(
                f"🔄 觸發條件（同時符合）：該 SKU 的 **Tourist 加總 TurnDay < {int(turnday_threshold)} 日** "
                f"且 **D001 Net Stock < {int(d001_threshold)} 件**，且 **Mix / Non Tourist 至少一個 Nature 的加總 TurnDay ≥ {int(turnday_threshold)} 日**（有貨可調）。"
                "加總 TurnDay ≥ 門檻的 SKU 一律無須調貨；Mix 與 Non Tourist 加總 TurnDay 皆低於門檻時視為無貨可調，不標示。"
                "只有已標示 SKU 的 RAW 才計算調貨數量；調入需求補到 14 日周轉，來源優先 Non Tourist 店舖，再由 Mix 店舖補足（RF 與 ND 店皆可轉出）。"
            )
            _sc_dim_label = st.radio(
                "🗂️ 分類維度",
                options=list(_DIMENSION_OPTIONS),
                index=0,
                horizontal=True,
                key="sc_dim",
                help="決定 Summary 的分組欄位。" + _DIMENSION_HELP_COMMON +
                     "\n本模式的調貨計算一律按 Shop Nature 準則（上述觸發條件），不隨維度改變。"
                     "RAW／店舖問題 SKU 另恆附「銷量帶」與「銷量存貨分類」顯示欄（見下方門檻）。"
            )
            _sc_dimension = _DIMENSION_OPTIONS[_sc_dim_label]
            _sc_sales_oos, _sc_sales_over, _sc_sales_minu = _sales_threshold_inputs("sc")

        if mode == "P90D 0 Sales Review(Shop回覆)":
            st.checkbox(
                "💄 店舖90日零銷售Top 10 SKU回覆包括 MAKE UP SKU",
                value=False,
                key="op90d_include_makeup",
                help="預設只取 Non-MAKE UP 列；勾選後 Top 10 會一併計算 MAKE UP SKU（By Shop、By Nature、By OM 不受影響，維持分類分項統計）。"
            )
            _op90d_bd_options = {
                "📊 以 MAKE UP 分類（預設）": "makeup",
                "🔤 以 Item Class 分類": "item_class",
                "🏷️ 以 Adj. MCH1 分類": "mch1",
                "🧩 MAKE UP × Item Class": "makeup_item",
                "🧩 MAKE UP × Adj. MCH1": "makeup_mch1",
            }
            _op90d_bd_label = st.radio(
                "🗂️ 分類維度",
                options=list(_op90d_bd_options),
                index=0,
                horizontal=True,
                key="op90d_breakdown",
                help="決定 By Shop、By Nature、By OM 的分組欄位；選擇交叉維度（MAKE UP × …）時，每個店舖／分組按 MAKE UP／Non-MAKE UP 逐列，欄為次分類分項 SKU 數與小計；店舖90日零銷售Top 10 SKU回覆不受影響。",
            )

        st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

        _shopslim_ratio = 0.8
        _shopslim_group = None
        _shopslimsite_group = None
        _shopslim_data_date = None
        _shopslim_window = None
        _shopslim_sct_rules = None
        _SHOPSLIM_GROUP_OPTIONS = {
            "MCH2（中類，預設）": "MCH2",
            "MC（小類）": "MC",
            "Adj. SST（陳列分類）": "Adj. SST",
        }
        if mode == _SHOP_SIMPLIFY_MODE:
            _ensure_widget_defaults({
                "shopslim_top_ratio": "Top 80%（預設）",
                "shopslim_group": "MCH2（中類，預設）",
                "shopslim_sct_on": True,
            })
            _SS_SLIM_PRESETS = {
                "standard": {
                    "label": "標準精簡",
                    "btn_title": "⚖️ 標準精簡",
                    "btn_sub": "Top 80% · MCH2 · 自動 SCT",
                    "desc": "預設平衡力度：按 MCH2 中類保留 Top 80% 核心貨品，並自動填入 SCT 建議。",
                    "ratio_label": "Top 80%（預設）",
                    "group_label": "MCH2（中類，預設）",
                    "sct_on": True,
                },
                "aggressive": {
                    "label": "積極精簡",
                    "btn_title": "✂️ 積極精簡",
                    "btn_sub": "Top 70% · MCH2 · 嚴格去冗",
                    "desc": "門檻收緊至 Top 70%，加大精簡力度、更快識別低貢獻貨品。",
                    "ratio_label": "Top 70%",
                    "group_label": "MCH2（中類，預設）",
                    "sct_on": True,
                },
                "fine_mc": {
                    "label": "精細小類檢視",
                    "btn_title": "🔬 精細小類檢視",
                    "btn_sub": "Top 80% · MC 小類 · 保品類寬度",
                    "desc": "改按 MC 小類獨立計算 Top 80%，避免誤刪細分品類內的暢銷款。",
                    "ratio_label": "Top 80%（預設）",
                    "group_label": "MC（小類）",
                    "sct_on": True,
                },
            }

            def _apply_shopslim_preset(sc_key):
                if not sc_key or sc_key not in _SS_SLIM_PRESETS:
                    st.session_state["shopslim_scenario_key"] = None
                    st.toast("已切換為自訂參數模式，可於下方自由微調。", icon="🛠️")
                    return
                cfg = _SS_SLIM_PRESETS[sc_key]
                st.session_state["shopslim_scenario_key"] = sc_key
                st.session_state["shopslim_top_ratio"] = cfg["ratio_label"]
                st.session_state["shopslim_group"] = cfg["group_label"]
                st.session_state["shopslim_sct_on"] = bool(cfg["sct_on"])
                st.toast(f"已載入情景：{cfg['label']}", icon="✅")

            _sl_sc_key = st.session_state.get("shopslim_scenario_key")
            if _sl_sc_key not in _SS_SLIM_PRESETS:
                _sl_sc_key = None

            with st.container(border=True):
                _sl_hl, _sl_hr = st.columns([4.8, 1.2], vertical_alignment="center")
                with _sl_hl:
                    st.markdown(
                        """
                        <div class="scenario-header-bar accent-teal">
                            <div class="scenario-header-title">⚡ 步驟 0：選擇精簡力度與分組情景（一鍵載入建議設定）</div>
                            <div class="scenario-header-sub">
                                一鍵配齊 Top 比例、分類粒度與 SCT 建議開關；載入後仍可於下方自由修改。
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                with _sl_hr:
                    st.button(
                        "↩️ 恢復自訂參數",
                        key="shopslim_sc_btn_custom",
                        type="secondary",
                        width="stretch",
                        disabled=(_sl_sc_key is None),
                        on_click=_apply_shopslim_preset,
                        args=(None,),
                    )
                _sl_cols = st.columns(len(_SS_SLIM_PRESETS))
                for _idx, (_sk, _scfg) in enumerate(_SS_SLIM_PRESETS.items()):
                    _act = (_sl_sc_key == _sk)
                    _lbl = f"**{_scfg['btn_title']}**  \n{_scfg['btn_sub']}"
                    with _sl_cols[_idx]:
                        st.button(
                            _lbl,
                            key=f"shopslim_sc_btn_{_sk}",
                            type="primary" if _act else "secondary",
                            width="stretch",
                            on_click=_apply_shopslim_preset,
                            args=(_sk,),
                            help=_scfg["desc"],
                        )
                if _sl_sc_key:
                    _scfg = _SS_SLIM_PRESETS[_sl_sc_key]
                    _sl_chips = [
                        (f"Top 比例：{_scfg['ratio_label'].split('（')[0]}", _scfg["ratio_label"] == "Top 70%"),
                        (f"分組維度：{_scfg['group_label'].split('（')[0]}", _scfg["group_label"].startswith("MC")),
                        ("SCT 建議：自動填寫（4 種情況）", True),
                    ]
                    _sl_chips_html = "".join(
                        f"<span class='scenario-chip{' hi-teal' if _hi else ''}'>{_txt}</span>"
                        for _txt, _hi in _sl_chips
                    )
                    st.markdown(
                        f"""
                        <div class="scenario-status-box status-active-teal">
                            <div class="scenario-status-title">
                                目前套用：{_scfg['label']}
                                <span class="scenario-status-desc">{_scfg['desc']}</span>
                            </div>
                            <div>{_sl_chips_html}</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        """
                        <div class="scenario-status-box">
                            <div class="scenario-status-title">
                                目前為「自訂參數」
                                <span class="scenario-status-desc">可點選上方情景卡一鍵載入建議設定，或直接於下方手動微調。</span>
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

            st.markdown("#### 🎯 Top 比例與金額視窗")
            _SHOPSLIM_RATIO_OPTIONS = {"Top 80%（預設）": 0.8, "Top 70%": 0.7}
            _shopslim_ratio_label = st.radio(
                "🎯 Top 比例",
                options=list(_SHOPSLIM_RATIO_OPTIONS),
                horizontal=True,
                key="shopslim_top_ratio",
                help="決定每間店兩條判定線的累計門檻：Top 80% 為預設；Top 70% 門檻更緊、"
                     "保留的 SKU 更少。件數與金額兩組都按所選分組（MCH2／MC／Adj. SST）"
                     "獨立累計，同一銷量／金額的 SKU 整組納入或整組排除。",
            )
            _shopslim_ratio = _SHOPSLIM_RATIO_OPTIONS[_shopslim_ratio_label]
            _shopslim_pct = int(round(_shopslim_ratio * 100))
            _shopslim_group_label = st.selectbox(
                "🏷️ Top N% 分組",
                options=list(_SHOPSLIM_GROUP_OPTIONS),
                key="shopslim_group",
                help="決定每店每組 N% 線的分組欄：MCH2 為中類（如 0101 - FACE & NECK）、"
                     "MC 為小類（如 0101004 - AMPOULES & SERUM）、Adj. SST 為陳列分類（舊口徑）。"
                     "分組越細，入選 SKU 越多；所選欄缺失時按 MCH2 → MC → Adj. SST 退回並列 warning。",
            )
            _shopslim_group = _SHOPSLIM_GROUP_OPTIONS[_shopslim_group_label]
            _shopslim_data_date = st.date_input(
                "📅 數據截止日（T-1）",
                value=date.today() - timedelta(days=1),
                max_value=date.today() - timedelta(days=1),
                key="shopslim_data_date",
                help="來源報表數據為 T-1，預設昨日（例如 11 月 13 日執行 → 數據截止 11 月 12 日）。"
                     "金額口徑＝MTD 日數＋M-1 全月＋M-2 全月，系統會自動換算實際覆蓋日數並寫入欄名，"
                     "如上例 12＋31＋30＝73 日 → Net Sales (P73D)。",
            )
            _shopslim_window = _shop_simplify_net_sales_window(_shopslim_data_date)
            st.caption(
                f"📅 金額計算範圍：MTD **{_shopslim_window['mtd_days']}** 日 ＋ "
                f"**{int(_shopslim_window['m1'].split('-')[1])} 月 {_shopslim_window['m1_days']}** 日 ＋ "
                f"**{int(_shopslim_window['m2'].split('-')[1])} 月 {_shopslim_window['m2_days']}** 日 "
                f"＝ **Net Sales ({_shopslim_window['label']})**（合共 {_shopslim_window['total_days']} 日）。"
                f"每間店按 {_shopslim_group} 分類各自判定 Top {_shopslim_pct}%（件數與金額），"
                "對比欄值為兩者皆是／僅店舖件數／僅店舖金額／兩者皆非。"
            )

            with st.expander("SCT建議", expanded=False):
                st.caption(
                    "本模式每間店只有「件數 Top」「金額 Top」兩個判定，對比欄由判定自動合成，"
                    "所以全部情況＝2×2＝**4 種**。逐格指定 **首選RF**／**次選RF**／**建議RF**／留空，"
                    "匯出時自動寫入 `SCT建議`；留空的情況維持空白，由 Shop/OM 自行判斷。"
                    "`SCT建議` 供店舖判斷 RF／ND 時參考，最終以「Shop 回覆新的NDRF」為準。"
                )
                _shopslim_sct_on = st.checkbox(
                    "依 Top 判定自動填寫 SCT建議",
                    key="shopslim_sct_on",
                    help="預設開啟。取消勾選後 SCT建議 一律留空（原本行為）。",
                )
                if _shopslim_sct_on:
                    _sct_shop_rows = []
                    for _i, _case in enumerate(_SHOP_SIMPLIFY_SCT_SHOP_CASES, start=1):
                        _sct_shop_rows.append({
                            "編號": _i,
                            "情況": _case,
                            "件數 Top": "是" if _case[0] == "Y" else "否",
                            "金額 Top": "是" if _case[1] == "Y" else "否",
                            "對比": (
                                _SHOP_SIMPLIFY_COMPARE_BOTH if _case == "YY"
                                else _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY if _case == "YN"
                                else _SHOP_SIMPLIFY_MEASURE_COMPARE_VALUE_ONLY if _case == "NY"
                                else _SHOP_SIMPLIFY_COMPARE_NEITHER
                            ),
                            "說明": _shop_simplify_sct_shop_case_text(_case),
                            "SCT建議": _SHOP_SIMPLIFY_SCT_SHOP_DEFAULT.get(_case, ""),
                        })
                    _sct_shop_editor = st.data_editor(
                        pd.DataFrame(_sct_shop_rows),
                        hide_index=True,
                        width="stretch",
                        key="shopslim_sct_editor",
                        disabled=["編號", "情況", "件數 Top", "金額 Top", "對比", "說明"],
                        column_config={
                            "SCT建議": st.column_config.SelectboxColumn(
                                "SCT建議",
                                options=list(_SHOP_SIMPLIFY_SCT_OPTIONS),
                                required=False,
                                help="留空＝不自動填寫，由 Shop/OM 自行判斷",
                            ),
                        },
                    )
                    _shopslim_sct_rules = {
                        str(_row["情況"]): str(_row["SCT建議"] or "").strip()
                        for _, _row in _sct_shop_editor.iterrows()
                    }

            if _shopslim_sct_rules:
                _shop_counts = {
                    label: sum(1 for v in _shopslim_sct_rules.values() if v == label)
                    for label in (
                        _SHOP_SIMPLIFY_SCT_PREFERRED, _SHOP_SIMPLIFY_SCT_SECONDARY,
                        _SHOP_SIMPLIFY_SCT_RF,
                    )
                }
                _shop_blank = 4 - sum(_shop_counts.values())
                st.caption(
                    f"目前設定：**首選RF {_shop_counts[_SHOP_SIMPLIFY_SCT_PREFERRED]} 種情況**、"
                    f"**次選RF {_shop_counts[_SHOP_SIMPLIFY_SCT_SECONDARY]} 種**、"
                    f"**建議RF {_shop_counts[_SHOP_SIMPLIFY_SCT_RF]} 種**，其餘 {_shop_blank} 種留空（由 Shop/OM 判斷）。"
                )

        _shopslimsite_site = None
        _shopslimsite_sites: list[str] = []
        _shopslimsite_group_name = ""
        _shopslimsite_nature_basis = None
        _shopslimsite_must_carry: set[str] = set()
        _shopslimsite_consolidate = False
        _shopslimsite_primary = ""
        _shopslimsite_ratio = 0.8
        _shopslimsite_data_date = None
        _shopslimsite_window = None
        _shopslimsite_sct_rules = None
        if mode == _SHOP_SIMPLIFY_SITE_MODE:
            _ensure_widget_defaults({
                "shopslimsite_top_ratio": "Top 80%（預設）",
                "shopslimsite_group": "MCH2（中類，預設）",
                "shopslimsite_scope": _SHOP_SIMPLIFY_SITE_SINGLE,
                "shopslimsite_consolidate": True,
                "shopslimsite_sct_on": True,
            })
            _SS_SITE_PRESETS = {
                "standard": {
                    "label": "標準精簡",
                    "btn_title": "⚖️ 標準精簡",
                    "btn_sub": "Top 80% · MCH2 · 單店檢視",
                    "desc": "日常單店檢視：按 MCH2 中類保留 Top 80% 核心貨品，並自動填入 16 種情況 SCT 建議。",
                    "ratio_label": "Top 80%（預設）",
                    "group_label": "MCH2（中類，預設）",
                    "scope": _SHOP_SIMPLIFY_SITE_SINGLE,
                    "consolidate": True,
                    "sct_on": True,
                },
                "aggressive": {
                    "label": "積極精簡",
                    "btn_title": "✂️ 積極精簡",
                    "btn_sub": "Top 70% · MCH2 · 嚴格去冗",
                    "desc": "門檻收緊至 Top 70%，加大單店精簡力度，快速聚焦最核心暢銷貨品。",
                    "ratio_label": "Top 70%",
                    "group_label": "MCH2（中類，預設）",
                    "scope": _SHOP_SIMPLIFY_SITE_SINGLE,
                    "consolidate": True,
                    "sct_on": True,
                },
                "fine_mc": {
                    "label": "精細小類檢視",
                    "btn_title": "🔬 精細小類檢視",
                    "btn_sub": "Top 80% · MC 小類 · 保品類寬度",
                    "desc": "按 MC 小類獨立計算 Top 80%，保留各細分品類的代表貨品。",
                    "ratio_label": "Top 80%（預設）",
                    "group_label": "MC（小類）",
                    "scope": _SHOP_SIMPLIFY_SITE_SINGLE,
                    "consolidate": True,
                    "sct_on": True,
                },
                "new_shop_ref": {
                    "label": "新舖參考老舖",
                    "btn_title": "🆕 新舖參考老舖",
                    "btn_sub": "多店合併池 ＋ 整合每 SKU 一列",
                    "desc": "自動切換至「多店舖群組」並整合為每 SKU 一列，適合新舖銷量未夠、須合併同區老舖計算 Top 80% 時使用。",
                    "ratio_label": "Top 80%（預設）",
                    "group_label": "MCH2（中類，預設）",
                    "scope": _SHOP_SIMPLIFY_SITE_GROUP,
                    "consolidate": True,
                    "sct_on": True,
                },
            }

            def _apply_shopslimsite_preset(sc_key):
                if not sc_key or sc_key not in _SS_SITE_PRESETS:
                    st.session_state["shopslimsite_scenario_key"] = None
                    st.toast("已切換為自訂參數模式，可於下方自由微調。", icon="🛠️")
                    return
                cfg = _SS_SITE_PRESETS[sc_key]
                st.session_state["shopslimsite_scenario_key"] = sc_key
                st.session_state["shopslimsite_top_ratio"] = cfg["ratio_label"]
                st.session_state["shopslimsite_group"] = cfg["group_label"]
                st.session_state["shopslimsite_scope"] = cfg["scope"]
                st.session_state["shopslimsite_consolidate"] = bool(cfg["consolidate"])
                st.session_state["shopslimsite_sct_on"] = bool(cfg["sct_on"])
                st.toast(f"已載入情景：{cfg['label']}", icon="✅")

            _sls_sc_key = st.session_state.get("shopslimsite_scenario_key")
            if _sls_sc_key not in _SS_SITE_PRESETS:
                _sls_sc_key = None

            with st.container(border=True):
                _sls_hl, _sls_hr = st.columns([4.8, 1.2], vertical_alignment="center")
                with _sls_hl:
                    st.markdown(
                        """
                        <div class="scenario-header-bar accent-teal">
                            <div class="scenario-header-title">⚡ 步驟 0：選擇精簡力度與檢視情景（一鍵載入 Top 比例、分組及合併方式）</div>
                            <div class="scenario-header-sub">
                                無須再逐項設定 Top 80%/70%、MCH2/MC 分組、多店合併與 SCT 建議開關；載入後仍可於下方自由微調。
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                with _sls_hr:
                    st.button(
                        "↩️ 恢復自訂參數",
                        key="shopslimsite_sc_btn_custom",
                        type="secondary",
                        width="stretch",
                        disabled=(_sls_sc_key is None),
                        on_click=_apply_shopslimsite_preset,
                        args=(None,),
                    )
                _sls_cols = st.columns(len(_SS_SITE_PRESETS))
                for _idx, (_sk, _scfg) in enumerate(_SS_SITE_PRESETS.items()):
                    _act = (_sls_sc_key == _sk)
                    _lbl = f"**{_scfg['btn_title']}**  \n{_scfg['btn_sub']}"
                    with _sls_cols[_idx]:
                        st.button(
                            _lbl,
                            key=f"shopslimsite_sc_btn_{_sk}",
                            type="primary" if _act else "secondary",
                            width="stretch",
                            on_click=_apply_shopslimsite_preset,
                            args=(_sk,),
                            help=_scfg["desc"],
                        )
                if _sls_sc_key:
                    _scfg = _SS_SITE_PRESETS[_sls_sc_key]
                    _is_grp = (_scfg["scope"] == _SHOP_SIMPLIFY_SITE_GROUP)
                    _sls_chips = [
                        (f"Top 比例：{_scfg['ratio_label'].split('（')[0]}", _scfg["ratio_label"] == "Top 70%"),
                        (f"分組維度：{_scfg['group_label'].split('（')[0]}", _scfg["group_label"].startswith("MC")),
                        (f"指定方式：{'多店舖群組' if _is_grp else '單一店舖'}", _is_grp),
                        (f"整合每 SKU 一列：{'開啟' if (_is_grp and _scfg['consolidate']) else '不適用'}", _is_grp),
                        ("SCT 建議：自動填寫（16 種情況）", True),
                    ]
                    _sls_chips_html = "".join(
                        f"<span class='scenario-chip{' hi-teal' if _hi else ''}'>{_txt}</span>"
                        for _txt, _hi in _sls_chips
                    )
                    st.markdown(
                        f"""
                        <div class="scenario-status-box status-active-teal">
                            <div class="scenario-status-title">
                                目前套用：{_scfg['label']}
                                <span class="scenario-status-desc">{_scfg['desc']}</span>
                            </div>
                            <div>{_sls_chips_html}</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        """
                        <div class="scenario-status-box">
                            <div class="scenario-status-title">
                                目前為「自訂參數」
                                <span class="scenario-status-desc">可點選上方情景卡一鍵載入建議設定，或直接於下方手動微調。</span>
                            </div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

            st.markdown("#### 🏪 指定店舖（Top 比例與判定）")
            _SHOPSLIM_RATIO_OPTIONS = {"Top 80%（預設）": 0.8, "Top 70%": 0.7}
            _shopslimsite_ratio_label = st.radio(
                "🎯 Top 比例",
                options=list(_SHOPSLIM_RATIO_OPTIONS),
                horizontal=True,
                key="shopslimsite_top_ratio",
                help="決定四條判定欄的累計門檻：Top 80% 為預設；Top 70% 門檻更緊、保留的 SKU 更少，"
                     "精簡力度更大。件數與金額兩組都按所選分組（MCH2／MC／Adj. SST）獨立累計，"
                     "同一銷量／金額的 SKU 整組納入或整組排除。",
            )
            _shopslimsite_ratio = _SHOPSLIM_RATIO_OPTIONS[_shopslimsite_ratio_label]
            _shopslimsite_pct = int(round(_shopslimsite_ratio * 100))
            _shopslimsite_group_label = st.selectbox(
                "🏷️ Top N% 分組",
                options=list(_SHOPSLIM_GROUP_OPTIONS),
                key="shopslimsite_group",
                help="決定店舖與同 Nature 兩條 N% 線的分組欄：MCH2 為中類（如 0101 - FACE & NECK）、"
                     "MC 為小類（如 0101004 - AMPOULES & SERUM）、Adj. SST 為陳列分類（舊口徑）。"
                     "分組越細，入選 SKU 越多；所選欄缺失時按 MCH2 → MC → Adj. SST 退回並列 warning。",
            )
            _shopslimsite_group = _SHOPSLIM_GROUP_OPTIONS[_shopslimsite_group_label]
            _shopslimsite_data_date = st.date_input(
                "📅 數據截止日（T-1）",
                value=date.today() - timedelta(days=1),
                max_value=date.today() - timedelta(days=1),
                key="shopslimsite_data_date",
                help="來源報表數據為 T-1，預設昨日（例如 11 月 13 日執行 → 數據截止 11 月 12 日）。"
                     "金額口徑＝MTD 日數＋M-1 全月＋M-2 全月，系統會自動換算實際覆蓋日數並寫入欄名，"
                     "如上例 12＋31＋30＝73 日 → Net Sales (P73D)。如上傳舊月份檔案，請改選該檔的數據截止日。",
            )
            _shopslimsite_window = _shop_simplify_net_sales_window(_shopslimsite_data_date)
            st.caption(
                f"📅 金額計算範圍：MTD **{_shopslimsite_window['mtd_days']}** 日 ＋ "
                f"**{int(_shopslimsite_window['m1'].split('-')[1])} 月 {_shopslimsite_window['m1_days']}** 日 ＋ "
                f"**{int(_shopslimsite_window['m2'].split('-')[1])} 月 {_shopslimsite_window['m2_days']}** 日 "
                f"＝ **Net Sales ({_shopslimsite_window['label']})**（合共 {_shopslimsite_window['total_days']} 日）"
            )
            _site_options = canonical_site_codes(
                df_input["Site Code"] if "Site Code" in df_input.columns else []
            )
            if not _site_options:
                st.error("❌ 來源檔案缺少「Site Code」或全欄空白，無法指定店舖。")
                st.stop()
            _site_scope = st.radio(
                "🏪 指定方式",
                options=[_SHOP_SIMPLIFY_SITE_SINGLE, _SHOP_SIMPLIFY_SITE_GROUP],
                horizontal=True,
                key="shopslimsite_scope",
                help="「單一店舖」＝原本做法，只輸出一間店，Top N% 以該店為分母。"
                     "「多店舖群組」＝勾選幾間店舖（例如新舖＋同區老舖），合併成一個池計算 Top N%，"
                     "輸出所選店舖的全部 SKU 列；適合新舖銷量未夠、單店計 Top N% 會失真時使用。",
            )
            _shopslimsite_site = ""
            _shopslimsite_sites: list[str] = []
            _shopslimsite_group_name = ""
            if _site_scope == _SHOP_SIMPLIFY_SITE_SINGLE:
                if st.session_state.get("shopslimsite_site") not in _site_options:
                    st.session_state.pop("shopslimsite_site", None)
                _shopslimsite_site = st.selectbox(
                    "🏪 指定店舖 (Site Code)",
                    options=_site_options,
                    index=0,
                    key="shopslimsite_site",
                    help=f"只輸出此店舖的 SKU 列，並判定該店與同 Shop Nature 的 Top {_shopslimsite_pct}%，"
                         "件數用 Sold Qty (P90D)、金額用 Net Sales（MTD＋M-1＋M-2）；"
                         f"兩者均以 {_shopslimsite_group} 為分組，每個分類獨立累計。",
                )
                _shopslimsite_sites = [_shopslimsite_site]
            else:
                _prev_pick = st.session_state.get("shopslimsite_sites_pick", [])
                _valid_pick = [x for x in _prev_pick if x in _site_options]
                if _valid_pick != _prev_pick:
                    st.session_state["shopslimsite_sites_pick"] = _valid_pick
                _shopslimsite_sites = list(st.multiselect(
                    "🏪 指定店舖（可選多間，輸入可篩選）",
                    options=_site_options,
                    key="shopslimsite_sites_pick",
                    help=f"所選店舖會合併為同一個池計算 Top {_shopslimsite_pct}%（件數與金額），"
                         "輸出包含所選店舖的全部 SKU 列；與單一店舖一樣不設 Shop Nature 篩選。",
                ))
                _auto_name = "+".join(_shopslimsite_sites)
                _shopslimsite_group_name = st.text_input(
                    "🏷️ 群組名稱（用於判定欄名，可留空）",
                    key="shopslimsite_group_name",
                    placeholder=f"留空＝{_auto_name}" if _auto_name else "留空＝以「+」串接所選店碼",
                    help="例如輸入「柴灣區」，判定欄會顯示「是否柴灣區的Top 80%（件數）」，方便日後核對。",
                )
                if len(_shopslimsite_sites) > 1:
                    _shopslimsite_natures = shop_simplify_group_natures(df_input, _shopslimsite_sites)
                    if len(_shopslimsite_natures) > 1:
                        _NATURE_DEFAULT_LABEL = "每間店自己的 Shop Nature（預設）"
                        _nature_options = [_NATURE_DEFAULT_LABEL] + _shopslimsite_natures
                        if st.session_state.get("shopslimsite_nature_pick") not in _nature_options:
                            st.session_state.pop("shopslimsite_nature_pick", None)
                        _nature_pick = st.radio(
                            "🧭 同 Shop Nature 判定以哪一類計（所選店舖跨多於一個 Nature）",
                            options=_nature_options,
                            index=0,
                            horizontal=True,
                            key="shopslimsite_nature_pick",
                            help="所選店舖的 Shop Nature 不一致時，「是否同Shop Nature的Top N%」與「vs 同Nature」對比"
                                 "只能有一個參照池。預設＝每列按自己店舖的 Shop Nature 判定；改選某一類後，"
                                 "全部列都與來源檔內該 Nature 的全部店舖比較（如選 Non Tourist，即看是否屬 Non Tourist 的核心 SKU）。",
                        )
                        if _nature_pick != _NATURE_DEFAULT_LABEL:
                            _shopslimsite_nature_basis = _nature_pick
                    _shopslimsite_consolidate = st.checkbox(
                        "整合為每個 SKU 一列（同一 SKU 只回覆一次）",
                        key="shopslimsite_consolidate",
                        help="把所選店舖的同一 SKU 合併為一列：除新增的「資料來源店舖」「混合店舖數」"
                             "「混合店舖」外，其餘欄位（銷量／金額／Shop Stock／Adj. Safety Stock／"
                             "過去90日有無賣過／有無存貨等）一律取主打店舖的資料；"
                             "關閉則維持每間店一列（原本行為）。",
                    )
                    if _shopslimsite_consolidate:
                        _primary_options = list(_shopslimsite_sites)
                        if st.session_state.get("shopslimsite_primary") not in _primary_options:
                            st.session_state.pop("shopslimsite_primary", None)
                        _shopslimsite_primary = st.selectbox(
                            "🏬 主打店舖（主要參考）",
                            options=_primary_options,
                            index=0,
                            key="shopslimsite_primary",
                            help="整合後的店舖欄與 Shop Nature 取此店；若此店沒有某個 SKU，"
                                 "會改用首間有資料的店舖作該列的店舖。",
                        )
                if len(_shopslimsite_sites) < 2:
                    st.info("請至少選擇 2 間店舖；只選 1 間時計算方式與「單一店舖」相同。")
            _slim_pct = _shopslimsite_pct
            if len(_shopslimsite_sites) > 1:
                _slim_tag = str(_shopslimsite_group_name or "").strip() or "+".join(_shopslimsite_sites)
                _slim_scope = f"{len(_shopslimsite_sites)} 間店舖（{'、'.join(_shopslimsite_sites)}）"
                _slim_prefix = "輸出所選店舖的全部 SKU（合併為一個池），並加四欄判定與兩欄對比——"
                _slim_pool_note = (
                    f" 四條判定都以所選 {len(_shopslimsite_sites)} 間店舖合併計算"
                    f"（判定欄標示為「{_slim_tag}」）：同一 SKU 在多間所選店舖的銷量／金額會先加總，"
                    "再按分組累計；"
                    + (
                        f"同 Shop Nature 判定統一以「{_shopslimsite_nature_basis}」計"
                        "（全部列都與該 Nature 的全部店舖比較）。"
                        if _shopslimsite_nature_basis
                        else "同 Shop Nature 判定則按每列店舖自己的 Nature 計算。"
                    )
                    + (
                        f" 已整合為每個 SKU 一列（店舖資料取主打店舖「{_shopslimsite_primary}」）。"
                        if _shopslimsite_consolidate else ""
                    )
                )
            else:
                _slim_tag = _shopslimsite_sites[0] if _shopslimsite_sites else "（未選店舖）"
                _slim_scope = _slim_tag
                _slim_prefix = "輸出該店全部 SKU，並加四欄判定與兩欄對比——"
                _slim_pool_note = ""
            _slim_nature_txt = (
                "同 Shop Nature 判定統一以所選 Nature 計（不設 Nature 篩選）；"
                if _shopslimsite_nature_basis and len(_shopslimsite_sites) > 1
                else "Shop Nature 由來源檔每間店的值決定（不設 Nature 篩選）；"
            )
            st.caption(
                f"目前設定 → **{_slim_scope}**、**Top {_slim_pct}%**、分組 **{_shopslimsite_group}**、金額 **{_shopslimsite_window['label']}**："
                + _slim_prefix
                + f"「是否{_slim_tag}的Top {_slim_pct}%（件數）」、「是否同Shop Nature的Top {_slim_pct}%（件數）」、"
                f"「是否{_slim_tag}的Top {_slim_pct}%（金額）」、「是否同Shop Nature的Top {_slim_pct}%（金額）」，"
                f"以及「{_slim_tag} vs 同Nature Top {_slim_pct}%（件數）」、「…（金額）」；"
                + _slim_nature_txt
                + f"每個 {_shopslimsite_group} 分類內累計首次達該分類 {_slim_pct}% 即屬 Top {_slim_pct}%（同一銷量／金額整組納入或排除）。"
                + _slim_pool_note
            )

            with st.expander("SCT建議", expanded=False):
                st.caption(
                    "四個判定各只有「是／否」，兩欄對比由判定自動合成，所以全部情況＝2×2×2×2＝**16 種**。"
                    "逐格指定 **首選RF**／**次選RF**／**建議RF**／留空，匯出時自動寫入 `SCT建議`；"
                    "留空的情況維持空白，由 Shop/OM 自行判斷（例如 ND）。"
                    "另可上載 **Must Carry SKU List（非必須）**，清單內的 SKU 一律標示 **必需RF**。"
                    "`SCT建議` 供店舖判斷 RF／ND 時參考，最終以「Shop 回覆新的NDRF」為準。"
                )
                _must_carry_file = st.file_uploader(
                    "📋 Must Carry SKU List（非必須，.xlsx；清單內的 SKU 標示「必需RF」）",
                    type=["xlsx"],
                    key="shopslimsite_must_carry",
                    help="只讀取「SKU」欄（找不到時用「Adj. SKU」），其餘欄位（Brand／SST／MCH1 等）不使用。"
                         "清單內的 SKU 會標示「必需RF」，優先於 16 情況表；"
                         "Item Status＝Discontinued 與 Buyer 限制的 ND 貨品仍按既有規則留空／由 Buyer 決定。",
                )
                if _must_carry_file is not None:
                    try:
                        _shopslimsite_must_carry, _must_carry_warns = read_must_carry_skus(
                            _must_carry_file.getvalue()
                        )
                    except Exception as _exc:
                        _shopslimsite_must_carry = set()
                        st.error(f"❌ Must Carry SKU List 讀取失敗：{_exc}")
                    else:
                        for _w in _must_carry_warns:
                            st.warning(f"⚠️ {_w}")
                        st.caption(
                            f"已載入 **{len(_shopslimsite_must_carry):,}** 個 Must Carry SKU；"
                            "清單內的 SKU 會標示「必需RF」。"
                        )
                _shopslimsite_sct_on = st.checkbox(
                    "依 Top 判定自動填寫 SCT建議",
                    key="shopslimsite_sct_on",
                    help="預設開啟。取消勾選後，除 Must Carry SKU List 內的 SKU 外，SCT建議 一律留空（原本行為）。",
                )
                if _shopslimsite_sct_on:
                    _sct_default = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
                    _sct_rows = []
                    for _i, _case in enumerate(_SHOP_SIMPLIFY_SCT_CASES, start=1):
                        _qty_cmp, _val_cmp = _shop_simplify_sct_case_compare(_case)
                        _sct_rows.append({
                            "編號": _i,
                            "情況": _case,
                            "件數－店舖": "是" if _case[0] == "Y" else "否",
                            "件數－同Nature": "是" if _case[1] == "Y" else "否",
                            "件數對比": _qty_cmp,
                            "金額－店舖": "是" if _case[2] == "Y" else "否",
                            "金額－同Nature": "是" if _case[3] == "Y" else "否",
                            "金額對比": _val_cmp,
                            "說明": _shop_simplify_sct_case_text(_case),
                            "SCT建議": _sct_default.get(_case, ""),
                        })
                    _sct_editor = st.data_editor(
                        pd.DataFrame(_sct_rows),
                        hide_index=True,
                        height=430,
                        width="stretch",
                        key="shopslimsite_sct_editor",
                        disabled=[c for c in ("編號", "情況", "件數－店舖", "件數－同Nature", "件數對比",
                                              "金額－店舖", "金額－同Nature", "金額對比", "說明")],
                        column_config={
                            "SCT建議": st.column_config.SelectboxColumn(
                                "SCT建議",
                                options=list(_SHOP_SIMPLIFY_SCT_OPTIONS),
                                required=False,
                                help="留空＝不自動填寫，由 Shop/OM 自行判斷",
                            ),
                        },
                    )
                    _shopslimsite_sct_rules = {
                        str(_row["情況"]): str(_row["SCT建議"] or "").strip()
                        for _, _row in _sct_editor.iterrows()
                    }

            if _shopslimsite_sct_rules:
                _counts = {
                    label: sum(1 for v in _shopslimsite_sct_rules.values() if v == label)
                    for label in (
                        _SHOP_SIMPLIFY_SCT_PREFERRED, _SHOP_SIMPLIFY_SCT_SECONDARY,
                        _SHOP_SIMPLIFY_SCT_RF,
                    )
                }
                _blank = 16 - sum(_counts.values())
                st.caption(
                    f"目前設定：**首選RF {_counts[_SHOP_SIMPLIFY_SCT_PREFERRED]} 種情況**、"
                    f"**次選RF {_counts[_SHOP_SIMPLIFY_SCT_SECONDARY]} 種**、"
                    f"**建議RF {_counts[_SHOP_SIMPLIFY_SCT_RF]} 種**，其餘 {_blank} 種留空（由 Shop/OM 判斷）。"
                    "匯出後 Summary 會多一個「計數 - SKU：SCT建議」區塊，可直接核對分佈。"
                )

        SHOP_NATURE_OPTIONS = ["Tourist", "Mix", "Non Tourist"]
        if mode in ("Stock Checking", _SHOP_SIMPLIFY_SITE_MODE):
            # 調貨分配需要完整涵蓋所有 Shop Nature；指定店舖模式由該店 Shop Nature 決定分組，
            # 兩者皆不做 Nature 篩選
            selected_shop_natures = SHOP_NATURE_OPTIONS
        else:
            selected_shop_natures = st.multiselect(
                "🏷️ 選擇要處理的 Shop Nature 類型",
                options=SHOP_NATURE_OPTIONS,
                default=SHOP_NATURE_OPTIONS,
                key="oo_natures",
                help="選擇要處理的店舖性質。預設全選所有類型。"
            )

        _op90dt_sites = []
        _op90dt_mch1_filter = None
        _op90dt_receiver_limit = "auto"
        _op90dt_receiver_cap = False
        _ndtr_sites = []
        _ndtr_mch1_filter = None
        _ndtr_receiver_limit = "auto"
        _ndtr_receiver_cap = False
        _ndtr_target_out = None
        _ndtr_target_invalid = False
        _ndclr_sites = []
        _ndclr_mch1_filter = None
        _ndclr_scope = "zero"
        _ndclr_receiver_limit = None
        _ndclr_allow_rf = False
        _ndclr_use_total = True
        _ndclr_exclude_natures = []
        _ndclr_receiver_priority = False
        _fclr_sites = []
        _fclr_scope = "om"
        _fclr_mch1_filter = None
        _smart_run_mode = "auto"
        _smart_oos_strategy = "balance"
        _smart_d001_threshold = 0
        _smart_target_days = 14
        _smart_balance_cap_days = 30
        _smart_s2_min_keep = 2
        _smart_s2_zero_keep = 0
        _smart_s3_intensity = "standard"
        _smart_s3_receiver_mode = "auto"
        _smart_s3_nature_priority = False
        _smart_s3_cap_enabled = True
        _smart_s4_max_qty = 10
        _smart_sales_basis = "p90d"
        _smart_protect_new = True
        _smart_max_recv = 2
        _smart_consolidate_pairs = True
        _smart_avoid_single = True
        _smart_avoid_rem1 = True
        _smart_priority_sites_text = ""
        _smart_allow_macau_hk = False
        _smart_macau_hk_skus = ""
        _smart_mch1_filter = None
        _smart_ai_enabled = False
        _smart_ai_model = DECISION_MODEL_FREE_DEFAULT
        _smart_ai_fallback_model = DECISION_MODEL_FALLBACK
        _smart_ai_conf = 0.70
        _smart_ai_max_skus = 100
        _smart_ai_api_key = ""
        _ndclr_receiver_mult = 2.0
        _assort_data_date = None
        _assort_new_sku_days = 90
        _assort_new_sku_buffer_pct = 0.12
        _assort_core_pct = 0.80
        _assort_knee_pct = 0.95
        _assort_min_qty = 1.0
        _assort_min_gmroi = 1.0
        _assort_protect_pl = True
        _assort_pl_relax = 0.5
        _assort_must_carry = set()
        if mode == _SKU_ASSORTMENT_MODE:
            st.markdown("#### 🎯 Shop Nature SKU 結構與估算 GMROI 參數")
            st.info(
                "💡 **上傳建議**：支援一次上傳全線 80 萬行，亦**推薦按 Cate／MCH 分批上傳全線約 90 間店舖（約 10 萬行）**——"
                "所有核心判定與 Shop Nature 分析都在各 MCH2 內獨立計算，分批結果與 80 萬行 100% 一致，速度更快且省記憶體。（本報表含反推成本與估算毛利，僅供內部管理層檢視，切勿直接轉發店舖）"
            )
            _ac1, _ac2, _ac3 = st.columns(3)
            with _ac1:
                _assort_data_date = st.date_input(
                    "📅 數據截止日（T-1）",
                    value=date.today() - timedelta(days=1),
                    max_value=date.today() - timedelta(days=1),
                    key="assort_data_date",
                    help="用於換算 M-2＋M-1＋CM-MTD 實際覆蓋日數（年化銷售額與估算毛利用）及新品上市天數基準。",
                )
            with _ac2:
                _assort_new_sku_days = int(st.number_input(
                    "🛡️ 新品保護天數（日）",
                    min_value=0, max_value=365, value=90, step=15,
                    key="assort_new_sku_days",
                    help="沿用系統預設 90 日：Launch Date 距截止日不超過此天數的 SKU 歸為「新品保護」，不納入長尾精簡。",
                ))
            with _ac3:
                _assort_new_sku_buffer_pct = st.slider(
                    "📈 新品預留額度（%）",
                    min_value=0, max_value=30, value=12, step=1,
                    key="assort_buffer_pct",
                    help="理想 SKU 數量中為上新預留的滾動空間（建議 10%–15%，預設 12%），配合「一進一出」機制。",
                ) / 100.0

            _assort_win = _shop_simplify_net_sales_window(_assort_data_date)
            st.caption(
                f"📅 金額與毛利計算視窗：**{_assort_win['label']}**（MTD {_assort_win['mtd_days']} 日＋M-1 {_assort_win['m1_days']} 日＋M-2 {_assort_win['m2_days']} 日＝{_assort_win['total_days']} 日，年化係數 {365.0 / max(_assort_win['total_days'], 1):.2f}）。"
                "主指標為 **全線估算 GMROI（含 D001 倉庫）**，並附純店舖口徑對照；報表優先呈現 **Adj. SST（Private Label 優先）**，再按 **Cate（Adj. MCH1）** 與 **MCH（MCH2）** 彙總。"
            )

            _ac4, _ac5, _ac6, _ac7 = st.columns(4)
            with _ac4:
                _assort_core_pct = st.selectbox(
                    "🎯 核心線（Top %）",
                    options=[0.70, 0.75, 0.80, 0.85],
                    index=2,
                    format_func=lambda v: f"Top {int(round(v * 100))}%",
                    key="assort_core_pct",
                    help="在每個 MCH2 內累計銷售額或估算毛利達此比例者，列為核心候選（預設 Top 80%）。",
                )
            with _ac5:
                _knee_opts = [v for v in (0.90, 0.95) if v > _assort_core_pct]
                if not _knee_opts:
                    _knee_opts = [0.95]
                _assort_knee_pct = st.selectbox(
                    "📉 效率分界線（Top %）",
                    options=_knee_opts,
                    index=len(_knee_opts) - 1,
                    format_func=lambda v: f"Top {int(round(v * 100))}%（最後 {int(round((1 - v) * 100))}% 為長尾）",
                    key="assort_knee_pct",
                    help="超過此累計線的品項（預設最後 5%）視為長尾精簡候選。",
                )
            with _ac6:
                _assort_min_qty = float(st.number_input(
                    "⚖️ 店均月銷門檻（件／店／月）",
                    min_value=0.0, max_value=20.0, value=1.0, step=0.5,
                    key="assort_min_qty",
                    help="平均每間有貨店舖每月銷量及格線（預設 1.0 件／店／月）。",
                ))
            with _ac7:
                _assort_min_gmroi = float(st.number_input(
                    "💰 最低全線估算 GMROI",
                    min_value=0.0, max_value=10.0, value=1.0, step=0.25,
                    key="assort_min_gmroi",
                    help="年化估算 GP ÷ 平均全線庫存成本（含 D001）之及格線（預設 1.0，代表每 $1 庫存一年賺回至少 $1 毛利）。",
                ))

            with st.expander("🏷️ Private Label 策略保護與 Must Carry 清單（可自訂）", expanded=False):
                _pl_c1, _pl_c2 = st.columns([1.2, 1])
                with _pl_c1:
                    _assort_protect_pl = st.checkbox(
                        "放寬 Private Label 門檻並優先保護（Adj. SST 含 Private Label）",
                        value=True,
                        key="assort_protect_pl",
                        help="Private Label 通常毛利率較高且具差異化；開啟後放寬其店均月銷與 GMROI 門檻，有銷售且未落長尾者納入「高毛利／PL策略保護」。",
                    )
                with _pl_c2:
                    _assort_pl_relax = st.slider(
                        "Private Label 門檻折讓比例（%）",
                        min_value=20, max_value=100, value=50, step=10,
                        disabled=not _assort_protect_pl,
                        key="assort_pl_relax",
                        help="預設 50%：Private Label 的店均月銷與 GMROI 門檻只需一般貨品的一半。",
                    ) / 100.0
                _assort_mc_file = st.file_uploader(
                    "📋 上載 Must Carry SKU List（選填，.xlsx；讀取 SKU 或 Adj. SKU 欄）",
                    type=["xlsx"],
                    key="assort_must_carry_file",
                    help="清單內的非 Discontinued SKU 將直接歸類為「必留 (Must Carry)」，計入理想 SKU 基數，不納入精簡候選。",
                )
                if _assort_mc_file is not None:
                    try:
                        _assort_must_carry = read_must_carry_skus(_assort_mc_file)
                        st.success(f"✅ 已讀取 Must Carry 清單：**{len(_assort_must_carry):,}** 個 SKU")
                    except Exception as _mc_err:
                        st.error(f"❌ 讀取 Must Carry 清單失敗：{_mc_err}")
                        _assort_must_carry = set()

            with st.expander(
                "📘 什麼是 GMROI？四大核心參數與 Shop Nature 設定影響說明（附圖解與虛擬產品範例）",
                expanded=False,
            ):
                render_gmroi_guide_streamlit(
                    st,
                    core_pct=_assort_core_pct,
                    knee_pct=_assort_knee_pct,
                    min_monthly_qty_per_shop=_assort_min_qty,
                    min_gmroi=_assort_min_gmroi,
                )

        _gmroi_ss_data_date = None
        _gmroi_ss_target_gmroi = 2.5
        _gmroi_ss_enable_cap = True
        _gmroi_ss_store_dos_share = 0.25
        _gmroi_ss_store_min_days = 4.0
        _gmroi_ss_safety_mode = "allow_both"
        _gmroi_ss_safety_basis = "turnday"
        _gmroi_ss_days = {"Tourist": 10, "Mix": 9, "Non Tourist": 7}
        _gmroi_ss_service_level = 95.0
        _gmroi_ss_momentum = False
        _gmroi_ss_deadband = 1
        _gmroi_ss_max_drop = 0.60
        _gmroi_ss_low_gp = 0.20
        _gmroi_ss_high_gp = 0.40
        _gmroi_ss_fast_monthly = 3.0
        _gmroi_ss_slow_dos = 90.0
        _gmroi_ss_oos_rate = 0.15
        _gmroi_ss_d001_min = 0.15
        _gmroi_ss_tighten_slow = False
        _gmroi_ss_min_display = 3
        _gmroi_ss_top_n = 30
        if mode == _GMROI_SAFETY_MODE:
            st.markdown("#### 💰 GMROI 監察 × SKU × Shop Safety 檢討參數")
            st.info(
                "💡 **分批檢視指引（500 隻 SKU × 95 間店舖）**：本模式全部商品定位、GMROI DOS 上限封頂與 4 大風險警示均採絕對門檻與逐 SKU／逐列獨立計算。"
                "請按 **Buyer／Brand／MCH2 拆批（每批每隻 SKU 須帶齊全線店舖，不可只抽部分店舖）**，分批與全盤結果 100% 一致。管理層頁面含反推成本，**「店舖行動清單」已自動隱藏成本與毛利**。"
            )
            _gc1, _gc2, _gc3, _gc4 = st.columns(4)
            with _gc1:
                _gmroi_ss_data_date = st.date_input(
                    "📅 數據截止日（T-1）",
                    value=date.today() - timedelta(days=1),
                    max_value=date.today() - timedelta(days=1),
                    key="gmroi_ss_data_date",
                )
            with _gc2:
                _gmroi_ss_target_gmroi = float(st.number_input(
                    "🎯 目標全線 GMROI",
                    min_value=0.5, max_value=10.0, value=2.5, step=0.25,
                    key="gmroi_ss_target_gmroi",
                    help="用於反推每隻 SKU 的最高平均存貨天數（DOS 上限 ＝ 365 × GP% ÷ ((1−GP%) × 目標 GMROI)）。",
                ))
            with _gc3:
                _gmroi_ss_enable_cap = st.checkbox(
                    "🔒 啟用 GMROI DOS 上限封頂",
                    value=True,
                    key="gmroi_ss_enable_cap",
                    help="開啟後，若基礎 Safety 建議件數高於 GMROI 容許的店舖上限，將自動封頂（保留 3 件 MOQ 保底）。",
                )
            with _gc4:
                _gmroi_ss_store_dos_share = st.slider(
                    "🏬 店舖 DOS 上限佔比（%）",
                    min_value=10, max_value=60, value=25, step=5,
                    disabled=not _gmroi_ss_enable_cap,
                    key="gmroi_ss_store_dos_share",
                    help="將全線目標 DOS 上限按比例分配給店舖（預設 25%，餘下留給 D001 緩衝池及 Cycle Stock；店舖最低保底 4 日）。",
                ) / 100.0

            _gb1, _gb2, _gb3, _gb4, _gb5 = st.columns(5)
            with _gb1:
                _gmroi_ss_dir_lbl = st.selectbox(
                    "🔄 Safety 調整方向",
                    options=["可加可減", "只可增加"],
                    index=0,
                    key="gmroi_ss_dir",
                )
                _gmroi_ss_safety_mode = "increase_only" if _gmroi_ss_dir_lbl == "只可增加" else "allow_both"
            with _gb2:
                _g_basis_map = {
                    "周轉天數 (按 Nature)": "turnday",
                    "服務水平 (統計)": "service",
                    "月銷倍率 (X/Y)": "rate",
                    "雙基準包絡 (取較嚴)": "envelope",
                }
                _g_basis_lbl = st.selectbox(
                    "📐 基礎計算方式",
                    options=list(_g_basis_map.keys()),
                    index=0,
                    key="gmroi_ss_basis",
                )
                _gmroi_ss_safety_basis = _g_basis_map[_g_basis_lbl]
            with _gb3:
                _g_t_days = int(st.number_input("Tourist 基準日", min_value=5, max_value=21, value=10, step=1, key="gmroi_ss_d_t"))
            with _gb4:
                _g_m_days = int(st.number_input("Mix 基準日", min_value=5, max_value=21, value=9, step=1, key="gmroi_ss_d_m"))
            with _gb5:
                _g_nt_days = int(st.number_input("Non Tourist 基準日", min_value=5, max_value=21, value=7, step=1, key="gmroi_ss_d_nt"))
            _gmroi_ss_days = {"Tourist": _g_t_days, "Mix": _g_m_days, "Non Tourist": _g_nt_days}

            with st.expander("⚙️ 進階設定：4 大紅燈門檻、高 GP 慢流收緊與安全保護", expanded=False):
                _ga1, _ga2, _ga3, _ga4 = st.columns(4)
                with _ga1:
                    _gmroi_ss_low_gp = st.slider("低 GP 門檻 (%)", 5, 35, 20, 1, key="gmroi_ss_low_gp") / 100.0
                with _ga2:
                    _gmroi_ss_high_gp = st.slider("高 GP 門檻 (%)", 25, 70, 40, 1, key="gmroi_ss_high_gp") / 100.0
                with _ga3:
                    _gmroi_ss_fast_monthly = float(st.number_input("快流門檻（件／店／月）", min_value=0.5, max_value=30.0, value=3.0, step=0.5, key="gmroi_ss_fast_m"))
                with _ga4:
                    _gmroi_ss_slow_dos = float(st.number_input("慢流 DOS 門檻（日）", min_value=30, max_value=365, value=90, step=15, key="gmroi_ss_slow_dos"))

                _ga5, _ga6, _ga7, _ga8 = st.columns(4)
                with _ga5:
                    _gmroi_ss_oos_rate = st.slider("警示 1 缺貨率門檻 (%)", 5, 50, 15, 5, key="gmroi_ss_oos_r") / 100.0
                with _ga6:
                    _gmroi_ss_d001_min = st.slider("警示 4 D001 最低佔比 (%)", 5, 40, 15, 5, key="gmroi_ss_d001_m") / 100.0
                with _ga7:
                    _gmroi_ss_top_n = int(st.selectbox("紅燈異常總覽筆數", options=[20, 30, 50], index=1, key="gmroi_ss_top_n"))
                with _ga8:
                    _gmroi_ss_store_min_days = float(st.number_input("店舖封頂最低天數（日）", min_value=1.0, max_value=10.0, value=4.0, step=0.5, key="gmroi_ss_min_days"))

                _ga9, _ga10, _ga11, _ga12 = st.columns(4)
                with _ga9:
                    _gmroi_ss_tighten_slow = st.checkbox("高 GP 慢流收緊至 Min Display", value=False, key="gmroi_ss_tighten")
                with _ga10:
                    _gmroi_ss_min_display = int(st.number_input("Min Display 底量（件）", min_value=3, max_value=10, value=3, step=1, key="gmroi_ss_min_disp"))
                with _ga11:
                    _gmroi_ss_deadband = int(st.number_input("變動緩衝帶（±件）", min_value=0, max_value=5, value=1, step=1, key="gmroi_ss_deadband"))
                with _ga12:
                    _gmroi_ss_max_drop = st.slider("單次下調上限 (%)", 20, 100, 60, 10, key="gmroi_ss_max_drop") / 100.0

                _ga13, _ga14 = st.columns(2)
                with _ga13:
                    _gmroi_ss_service_level = float(st.selectbox("服務水平（統計模式適用）", options=[90.0, 95.0, 97.5, 99.0], index=1, key="gmroi_ss_svc"))
                with _ga14:
                    _gmroi_ss_momentum = st.checkbox("啟用月銷動能趨勢微調（修正 P90D 滯後）", value=False, key="gmroi_ss_mom")

            with st.expander(
                "📘 簡約解讀：什麼是 GMROI、DOS 上限與如何決定調整 Safety？",
                expanded=False,
            ):
                render_gmroi_safety_quick_guide(
                    st,
                    target_gmroi=_gmroi_ss_target_gmroi,
                    store_dos_share=_gmroi_ss_store_dos_share,
                    store_cap_min_days=_gmroi_ss_store_min_days,
                )

        _ndclr_receiver_floor = 0
        _ndclr_merge_lines = False
        if mode == _OP90DT_MODE:
            _render_transfer_mode_guide(_OP90DT_MODE)
            _op90dt_sites = _transfer_site_selector(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="op90dt_",
                nd_mode=False,
            )
            _op90dt_mch1_filter = _transfer_mch_filter(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="op90dt_",
                step_label="步驟二",
            )
            st.markdown("#### 🎯 步驟三：接收店舖分配方式（集中 vs 均衡）")
            _op90dt_receiver_options = {
                "按件數自動集中（建議）": "auto",
                "均衡分攤（避免集中單一高銷店）": "balanced",
                "不限（原有：全數按比例）": None,
                "集中 1–2 間": 2,
                "集中 3–4 間": 4,
            }
            _op90dt_receiver_choice = st.radio(
                "🎯 每款貨品怎樣分配給接收店舖？",
                options=list(_op90dt_receiver_options),
                index=0,
                horizontal=True,
                key="op90dt_receiver_limit_mode",
                help="「按件數自動集中」（建議）：按轉出件數自動集中派給銷量最高的少數店舖，減少分箱出貨。\n"
                     "「均衡分攤」：只派給常規 (RF) 且有銷售記錄的店舖，並將貨量平均分攤（每店件數差異最多 1 件），避免賣得最好的店舖一次收太多貨。\n"
                     "「集中 1–2 間／3–4 間」：固定上限；「不限」：全數有銷售記錄的店舖按銷量比例分配。",
            )
            _op90dt_receiver_limit = _op90dt_receiver_options[_op90dt_receiver_choice]
            if _op90dt_receiver_limit == "auto":
                st.caption("目前設定 → 系統會自動把貨品集中派給銷量最高的少數店舖，減少分箱（建議保持預設）。")
            elif _op90dt_receiver_limit == "balanced":
                st.caption("目前設定 → 均衡分攤：將貨品平均派給所有有銷售的常規 (RF) 店舖（每店差異最多 1 件），避免賣得最好的店舖被集中派貨。")
            elif _op90dt_receiver_limit is None:
                st.caption("目前設定 → 不限接收店數目，全數有銷售記錄的店舖按銷量比例分配。")
            else:
                st.caption(f"目前設定 → {receiver_limit_label(_op90dt_receiver_limit)}。")

            st.markdown("#### 📦 步驟四：接收店封頂設定（可選，預設不設上限）")
            _op90dt_receiver_cap = st.checkbox(
                "📦 限制每間接收店最多只收「補到 14 日銷量」的貨量",
                key="op90dt_receiver_cap",
                help="勾選後，每間接收店最多只會收到足夠其未來 14 日銷售的貨量（以免收太多貨積壓）；超出部分會留在原店舖。"
                     "不勾選時，系統會把轉出貨品按比例全數派完。",
            )
            if _op90dt_receiver_cap:
                st.caption("目前設定 → 每間接收店最多收其 14 日需求量；派不完的餘貨保留於原店舖。")
            else:
                st.caption("目前設定 → 不設上限，盡量把轉出貨品全數派完（建議）。")
        elif mode == _NDTR_MODE:
            if _resolve_column_name("RP Type", set(df_input.columns)) is None:
                st.error(
                    "❌ 來源檔案缺少必要欄位：RP Type。本模式需要透過 RP Type 區分「已停補 (ND)」與「常規補貨 (RF)」店舖，"
                    "請補回欄位後重新上傳檔案。"
                )
                st.stop()
            _render_transfer_mode_guide(_NDTR_MODE)
            _ndtr_sites = _transfer_site_selector(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="ndtr_",
                nd_mode=True,
            )
            _ndtr_mch1_filter = _transfer_mch_filter(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="ndtr_",
                step_label="步驟二",
            )
            st.markdown("#### 🎯 步驟三：接收店舖分配方式（集中 vs 均衡）")
            _ndtr_receiver_options = {
                "按件數自動集中（建議）": "auto",
                "均衡分攤（避免集中單一高銷店）": "balanced",
                "不限（原有：全數按比例）": None,
                "集中 1–2 間": 2,
                "集中 3–4 間": 4,
            }
            _ndtr_receiver_choice = st.radio(
                "🎯 每款貨品怎樣分配給接收店舖？",
                options=list(_ndtr_receiver_options),
                index=0,
                horizontal=True,
                key="ndtr_receiver_limit_mode",
                help="「按件數自動集中」（建議）：按轉出件數自動集中派給銷量最高的少數 RF 店舖，減少分箱出貨。\n"
                     "「均衡分攤」：只派給常規 (RF) 且有銷售記錄的店舖，並將貨量平均分攤（每店件數差異最多 1 件），避免賣得最好的店舖一次收太多貨。\n"
                     "「集中 1–2 間／3–4 間」：固定上限；「不限」：全數有銷售記錄的 RF 店舖按銷量比例分配。",
            )
            _ndtr_receiver_limit = _ndtr_receiver_options[_ndtr_receiver_choice]
            if _ndtr_receiver_limit == "auto":
                _ndtr_receiver_caption = "目前設定 → 系統會自動把貨品集中派給銷量最高的少數 RF 店舖，減少分箱（建議保持預設）。"
            elif _ndtr_receiver_limit == "balanced":
                _ndtr_receiver_caption = "目前設定 → 均衡分攤：將貨品平均派給所有有銷售的常規 (RF) 店舖（每店差異最多 1 件），避免賣得最好的店舖被集中派貨。"
            elif _ndtr_receiver_limit is None:
                _ndtr_receiver_caption = "目前設定 → 不限接收店數目，全數有銷售記錄的 RF 店舖按銷量比例分配。"
            else:
                _ndtr_receiver_caption = f"目前設定 → {receiver_limit_label(_ndtr_receiver_limit)}；其餘店舖不會收到該貨品。"
            st.caption(_ndtr_receiver_caption)
            st.markdown("#### 📦 步驟四：接收店封頂設定（可選，預設不設上限）")
            _ndtr_receiver_cap = st.checkbox(
                "📦 限制每間接收店最多只收「補到 14 日銷量」的貨量",
                key="ndtr_receiver_cap",
                help="勾選後，每間接收店最多只會收到足夠其未來 14 日銷售的貨量（以免收太多貨積壓）；超出部分會留在原店舖。"
                     "不勾選時，系統會把轉出貨品按比例全數派完。",
            )
            if _ndtr_receiver_cap:
                st.caption("目前設定 → 每間接收店最多收其 14 日需求量；派不完的餘貨保留於原店舖。")
            else:
                st.caption("目前設定 → 不設上限，盡量把轉出貨品全數派完（建議）。")
            _ndtr_target_out, _ndtr_target_invalid = _ndtr_target_out_selector(
                df_input,
                _ndtr_sites,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                _ndtr_mch1_filter,
            )
        elif mode == _NDCLR_MODE:
            _ndclr_missing = [
                _c for _c in ("RP Type", "Adj. Safety Stock", "OM")
                if _c != "OM" and _resolve_column_name(_c, set(df_input.columns)) is None
            ]
            if _ndclr_missing:
                st.error(
                    f"❌ 來源檔案缺少必要欄位：{'、'.join(_ndclr_missing)}。本模式需要透過 RP Type 區分 ND／RF 店舖，"
                    "並以 Adj. Safety Stock（安全庫存）計算缺口；請補回欄位後重新上傳檔案。"
                )
                st.stop()
            if _resolve_column_name("OM", set(df_input.columns)) is None:
                st.warning(
                    "⚠️ 來源檔案沒有「OM」欄位：無法按 OM 分組，全部店舖會視為同一個 OM 配對；如要嚴格限制同 OM 調貨，請補回 OM 欄。"
                )
            _render_transfer_mode_guide(_NDCLR_MODE)
            st.markdown("#### 🧹 步驟一：選擇清貨範圍（預設只清零銷量貨品）")
            _ndclr_scope_options = {
                "只清無銷量 ND（D2 清貨轉貨（ND 限定）邏輯）": "zero",
                "全部 ND（D 清貨轉貨邏輯：無銷量先清、有銷量照轉）": "all",
            }
            _ndclr_scope_choice = st.radio(
                "🧹 要清走哪些「已停補 (ND)」貨品？",
                options=list(_ndclr_scope_options),
                index=0,
                horizontal=True,
                key="ndclr_scope_mode",
                help="「只清無銷量 ND」（預設）：只轉出過去 90 日完全無賣出的停補貨品，仍有銷量的貨品保留不動。\n"
                     "「全部 ND」：只要該店標記為已停補 (ND) 且有庫存，無論有否銷量一律轉出（無銷量優先清出）。",
            )
            _ndclr_scope = _ndclr_scope_options[_ndclr_scope_choice]
            if _ndclr_scope == "zero":
                st.caption("目前設定 → 只清無銷量 ND：仍有銷量的 ND 貨品會保留在原店。")
            else:
                st.caption("目前設定 → 全部 ND：無銷量的 ND 貨品先清，有銷量的 ND 貨品隨後照轉。")

            with st.expander("⚙️ 進階條件設定（已預設最常用組合，一般無須更改）", expanded=False):
                _ndclr_has_transit = (
                    _resolve_column_name("Shop On Order PO Qty (CM)", set(df_input.columns)) is not None
                    or _resolve_column_name("Shop Pending Receive", set(df_input.columns)) is not None
                )
                _ndclr_use_total = st.checkbox(
                    "📦 計算缺貨時把「在途貨量」計算在內（建議）",
                    value=True,
                    key="ndclr_use_total_stock",
                    help="開啟後，若接收店舖已有訂貨在途 (PO／Pending Receive)，系統不會重複補貨。"
                         + ("" if _ndclr_has_transit else "（目前檔案無在途欄位，將直接按店舖現有庫存計算。）"),
                )
                _ndclr_allow_rf = st.checkbox(
                    "🔁 同時從常規補貨 (RF) 店舖抽調多餘庫存（只出超過安全庫存部分）",
                    value=False,
                    key="ndclr_allow_rf_source",
                    disabled=(_ndclr_scope != "all"),
                    help="只在步驟一選擇「全部 ND」時可用。開啟後，已選店舖中 RF 貨品若多於安全庫存，亦會抽調多餘部分協助補缺。",
                )
                if _ndclr_scope != "all":
                    _ndclr_allow_rf = False
                _ndclr_nature_options = (
                    list(selected_shop_natures) if selected_shop_natures else list(SHOP_NATURE_OPTIONS)
                )
                _ndclr_exclude_natures = st.multiselect(
                    "🚫 保護特定類型店舖只收不出（例如 Tourist 遊客店）",
                    options=_ndclr_nature_options,
                    default=[],
                    key="ndclr_source_exclude_natures",
                    help="被選取的 Shop Nature 店舖只會接收貨品，不會被抽調庫存轉出；未選擇時所有類型皆可轉出。",
                )
                _ndclr_receiver_priority = st.checkbox(
                    "🎯 優先補貨給遊客區（Tourist → Mix → Non Tourist）",
                    value=False,
                    key="ndclr_receiver_priority",
                    help="開啟後，在同級缺貨中會先補 Tourist 店舖，再補 Mix，最後 Non Tourist；關閉時一律按銷量高低配對。",
                )

            _ndclr_sites = _nd_clear_site_selector(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                _ndclr_scope,
                prefix="ndclr_",
                include_rf=_ndclr_allow_rf,
                use_total_stock=_ndclr_use_total,
                exclude_source_natures=_ndclr_exclude_natures,
            )
            _ndclr_mch1_filter = _transfer_mch_filter(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="ndclr_",
                step_label="步驟三",
            )
            st.markdown("#### 🎯 步驟四：接收店舖數量與報表格式（可選）")
            _ndclr_receiver_options = {
                "不限（每間最多收其需求）": None,
                "最多 2 間": 2,
                "最多 2 間（優化版：每間可收需求 ×2）": "optimized",
            }
            _ndclr_receiver_choice = st.radio(
                "🎯 每個轉出項目最多配給幾間接收店？",
                options=list(_ndclr_receiver_options),
                index=0,
                horizontal=True,
                key="ndclr_receiver_limit_mode",
                help="「不限」（預設）：只要同一個 OM 有缺貨店即可接收，每間最多收到剛好補足安全庫存。\n"
                     "「最多 2 間」：只配缺口最大的 2 間，減少分箱但可能無法全數清完。\n"
                     "「最多 2 間（優化版）」：同樣限 2 間，但每間可多收至需求的 2 倍，讓貨品更易清完。",
            )
            _ndclr_receiver_limit = _ndclr_receiver_options[_ndclr_receiver_choice]
            _ndclr_c1, _ndclr_c2 = st.columns(2)
            with _ndclr_c1:
                _ndclr_mult_label = st.selectbox(
                    "📐 優化版接收上限倍數",
                    options=["1×（不放大）", "1.5×", "2×（預設）"],
                    index=2,
                    key="ndclr_receiver_mult",
                    disabled=(_ndclr_receiver_limit != "optimized"),
                    help="只在選擇「最多 2 間（優化版）」時生效。",
                )
            _ndclr_receiver_mult = {"1×（不放大）": 1.0, "1.5×": 1.5, "2×（預設）": 2.0}[_ndclr_mult_label]
            with _ndclr_c2:
                _ndclr_floor_on = st.checkbox(
                    "📦 每間至少可收 3 件（避免只收 1–2 件）",
                    value=False,
                    key="ndclr_receiver_floor_on",
                    disabled=(_ndclr_receiver_limit != "optimized"),
                    help="只在選擇「最多 2 間（優化版）」時生效：即使該店安全庫存很小，也可一次收滿 3 件。",
                )
            _ndclr_receiver_floor = 3 if _ndclr_floor_on else 0
            st.caption(f"目前設定 → {clear_receiver_cap_label(_ndclr_receiver_limit, _ndclr_receiver_mult, _ndclr_receiver_floor)}。")
            _ndclr_merge_lines = st.checkbox(
                "🧾 另附「合併轉貨單」分頁（同一接收店同一 SKU 合併成一行，方便揀貨）",
                value=False,
                key="ndclr_merge_lines",
                help="主表「轉貨單」維持逐店一列方便核對；勾選後會額外附上一張合併表，方便物流直接揀貨。",
            )

        if mode == _FCLR_MODE:
            _fclr_missing = [
                _c for _c in ("RP Type", "Adj. Safety Stock")
                if _resolve_column_name(_c, set(df_input.columns)) is None
            ]
            if _fclr_missing:
                st.error(
                    f"❌ 來源檔案缺少必要欄位：{'、'.join(_fclr_missing)}。"
                    "本模式需要透過 RP Type 區分「ND 全清」與「RF 保留安全庫存」，並以 Adj. Safety Stock 計算接收上限，"
                    "請補回欄位後重新上載。"
                )
            _render_transfer_mode_guide(_FCLR_MODE)
            st.markdown("#### 🗂️ 步驟一：選擇調貨區域範圍")
            _fclr_scope_options = {
                "同一個 OM（預設，不跨 OM 調貨）": "om",
                "跨 OM（全港清貨，不限 OM）": "global",
            }
            _fclr_scope_choice = st.radio(
                "🗂️ 允許貨品調往哪些店舖？",
                options=list(_fclr_scope_options),
                index=0,
                horizontal=True,
                key="fclr_match_scope",
                help="「同一個 OM」（預設）：只調給同一個 OM 內的常規 (RF) 店舖，減少跨 OM 協調。\n"
                     "「跨 OM」：全港常規 (RF) 店舖皆可接收，清貨最徹底，請先確認物流安排。",
            )
            _fclr_scope = _fclr_scope_options[_fclr_scope_choice]
            st.caption(
                "目前設定 → 只調給同一個 OM 的常規店舖。"
                if _fclr_scope == "om" else
                "目前設定 → 跨 OM 調貨（不限 OM），清貨最徹底。"
            )
            _fclr_sites = _force_clear_site_selector(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="fclr_",
            )
            _fclr_mch1_filter = _transfer_mch_filter(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="fclr_",
                step_label="步驟三",
            )
            st.markdown("#### 🎯 步驟四：接收店容量上限（系統自動保護）")
            st.caption(
                f"為避免接收店舖積壓，每間接收店最多收到「{force_capacity_label()}」；"
                "若所有接收店已達上限，未能清出的貨品會留在原店並於報表註明。"
            )

        if mode == _SMART_TR_MODE:
            _smart_missing = [
                c for c in ("Site Code", "SKU", "Sold Qty (P90D)", "Shop Stock Qty (CM)", "RP Type")
                if c not in df_input.columns
            ]
            if "Adj. Safety Stock" not in df_input.columns and "Safety Stock (現時)" not in df_input.columns:
                _smart_missing.append("Adj. Safety Stock")
            if _smart_missing:
                st.error(
                    f"❌ 來源檔案缺少必要欄位：{'、'.join(_smart_missing)}。"
                    "智能情景調撥需要店舖、SKU、RP Type、銷量、庫存與 Safety Stock 欄位才能執行。"
                )
            _render_transfer_mode_guide(_SMART_TR_MODE)
            with st.expander("📘 教學與範例：點擊查看核心公式、流程圖解與 5 個實戰虛擬範例", expanded=False):
                render_smart_transfer_guide_streamlit(st)

            # ── 情境化一鍵預設（讓不懂技術參數的 Buyer 3 秒選好情景）──────────
            _s3_rcv_opts = {
                "按件數自動集中（推薦：transfer_rules 階梯）": "auto",
                "固定集中 Top 3 高銷店": 3,
                "固定集中 Top 5 高銷店": 5,
                "不限店數（全數高銷 RF 按比例）": None,
            }
            _s3_rcv_val_to_label = {v: k for k, v in _s3_rcv_opts.items()}

            _SMART_UI_PRESETS = {
                "balanced_auto": {
                    "title": "🔄 日常智能均衡",
                    "sub": "有貨守 Safety · 無貨平均分",
                    "desc": "最常用！D001 有貨時嚴守 Safety 絕不觸發自動返貨；D001 無貨時自動打破 Safety 並留 2 件保底，把緊張店舖水位拉平。",
                    "plain_rule": "D001 有貨 → 守 Safety 均衡（14 日）｜D001 無貨 → 破 Safety 平均分配（低銷留 2 件保底）",
                    "run_mode": "auto",
                    "oos_strategy": "balance",
                    "d001_threshold": 0,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "standard",
                    "s3_receiver_mode": "auto",
                    "s3_nature_priority": False,
                    "s3_cap_enabled": True,
                    "s4_max_qty": 10,
                },
                "equal_qty_oos": {
                    "title": "⚖️ 均分件數（不看銷量）",
                    "sub": "達上限不收 · 按件數拉平",
                    "desc": "針對 D001 無貨時只看件數平衡的情景：總可用庫存已達上限（預設 10 件）的店舖不論銷量高低一律不接收；只抽高於目標件數的店舖，同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多出給 2 間便輪到下一間），ND 維持正常只出不進，未開業新店不參與。",
                    "plain_rule": "D001 有貨 → 守 Safety 均衡｜D001 無貨 → 不看銷量均分件數（目標＝min(上限, 店均件數)，高 Turnday 輪流出貨・每輪最多 2 間）",
                    "run_mode": "auto",
                    "oos_strategy": "equal_qty",
                    "d001_threshold": 0,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "standard",
                    "s3_receiver_mode": "auto",
                    "s3_nature_priority": False,
                    "s3_cap_enabled": True,
                    "s4_max_qty": 10,
                },
                "concentrate_oos": {
                    "title": "🎯 斷貨集中衝銷",
                    "sub": "無銷全出 · 集中高銷店",
                    "desc": "D001 無貨時放棄零散陳列：無銷售店舖全數轉出、低銷店盡量抽調，集中火力補滿高銷主力店（有貨 SKU 仍自動守 Safety）。",
                    "plain_rule": "D001 有貨 → 守 Safety 均衡｜D001 無貨 → 零銷全出、低銷標準集中，按件數階梯集中給高銷店",
                    "run_mode": "auto",
                    "oos_strategy": "concentrate",
                    "d001_threshold": 0,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "standard",
                    "s3_receiver_mode": "auto",
                    "s3_nature_priority": False,
                    "s3_cap_enabled": True,
                },
                "tourist_priority": {
                    "title": "🧳 遊客區重點搶貨",
                    "sub": "低倉存即啟動 · 優先 Tourist",
                    "desc": "旺季或貨源緊張時（D001 ≤ 10 件即視為低倉存），優先集中支援遊客區（Tourist）→ 混合區（Mix）高銷店，同時避免單店爆倉。",
                    "plain_rule": "D001 ≤ 10 件即啟動集中支援｜優先 Tourist → Mix → Non Tourist 高銷店（帶單店上限保護）",
                    "run_mode": "auto",
                    "oos_strategy": "concentrate",
                    "d001_threshold": 10,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "standard",
                    "s3_receiver_mode": "auto",
                    "s3_nature_priority": True,
                    "s3_cap_enabled": True,
                },
                "strict_safety": {
                    "title": "🛡️ 保守防返貨",
                    "sub": "全場絕不跌破 Safety",
                    "desc": "倉庫即將大規模到貨或不想任何店舖觸發補貨時使用：全部 SKU 一律嚴守「調後淨庫存＋在途 ≥ Safety」才調出。",
                    "plain_rule": "全部 SKU 強制守住 Safety 底線（在途計入底線），絕不跌破、0 觸發自動返貨",
                    "run_mode": "s1",
                    "oos_strategy": "balance",
                    "d001_threshold": 0,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "standard",
                    "s3_receiver_mode": "auto",
                    "s3_nature_priority": False,
                    "s3_cap_enabled": True,
                },
                "aggressive_clear": {
                    "title": "🔥 尾貨極致集中",
                    "sub": "鎖定 Top 5 店 · 其餘全清",
                    "desc": "針對停產／斷貨尾貨想大幅收窄陳列店數：只集中保留銷量最高的 5 間主力店（不設單店封頂），其餘非新品店舖盡量清出。",
                    "plain_rule": "全部 SKU 鎖定 Top 5 高銷店極致集中（不封頂），無銷與非核心店舖盡量清空",
                    "run_mode": "s3",
                    "oos_strategy": "concentrate",
                    "d001_threshold": 0,
                    "target_days": 14,
                    "balance_cap_days": 30,
                    "s2_min_keep": 2,
                    "s3_intensity": "aggressive",
                    "s3_receiver_mode": 5,
                    "s3_nature_priority": False,
                    "s3_cap_enabled": False,
                },
            }

            def _apply_smart_preset(preset_k: str) -> None:
                _p = _SMART_UI_PRESETS[preset_k]
                st.session_state["smart_preset_key"] = preset_k
                st.session_state["smart_run_mode"] = SMART_RUN_MODE_LABELS[_p["run_mode"]]
                st.session_state["smart_oos_strategy"] = SMART_OOS_STRATEGY_LABELS[_p["oos_strategy"]]
                st.session_state["smart_d001_threshold"] = int(_p["d001_threshold"])
                st.session_state["smart_target_days"] = int(_p["target_days"])
                st.session_state["smart_balance_cap_days"] = int(_p["balance_cap_days"])
                st.session_state["smart_s2_min_keep"] = int(_p["s2_min_keep"])
                st.session_state["smart_s3_intensity"] = SMART_S3_INTENSITY_LABELS[_p["s3_intensity"]]
                st.session_state["smart_s3_receiver_mode"] = _s3_rcv_val_to_label[_p["s3_receiver_mode"]]
                st.session_state["smart_s3_nature_priority"] = bool(_p["s3_nature_priority"])
                st.session_state["smart_s3_cap_enabled"] = bool(_p["s3_cap_enabled"])
                st.session_state["smart_s4_max_qty"] = int(_p.get("s4_max_qty", 10))

            _smart_required_widget_keys = (
                "smart_run_mode", "smart_oos_strategy", "smart_d001_threshold",
                "smart_target_days", "smart_balance_cap_days", "smart_s2_min_keep",
                "smart_s3_intensity", "smart_s3_receiver_mode",
                "smart_s3_nature_priority", "smart_s3_cap_enabled", "smart_s4_max_qty",
            )
            if (
                st.session_state.get("smart_preset_key") not in _SMART_UI_PRESETS
                or any(k not in st.session_state for k in _smart_required_widget_keys)
            ):
                _init_pk = st.session_state.get("smart_preset_key")
                _apply_smart_preset(_init_pk if _init_pk in _SMART_UI_PRESETS else "balanced_auto")

            _cur_smart_preset = st.session_state["smart_preset_key"]
            with st.container(border=True):
                st.markdown(
                    """
                    <div class="scenario-header-bar accent-plum">
                        <div class="scenario-header-title">⚡ 步驟一：選擇你的營運情景（一鍵套用，毋須懂技術參數）</div>
                        <div class="scenario-header-sub">
                            點選最符合目前需要的情景卡，系統即自動填好所有規則；每次執行都會<b>同時計算「純同 OM」與「跨 OM（同 OM 優先）」</b>供直接對比。澳門 HD／Windy 預設不去香港；如個別 SKU 需要由澳門調回香港，可於下方勾選<b>「允許澳門調貨至香港」</b>。
                        </div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                _sp_items = list(_SMART_UI_PRESETS.items())
                _sp_per_row = 3
                for _row_start in range(0, len(_sp_items), _sp_per_row):
                    _row_slice = _sp_items[_row_start:_row_start + _sp_per_row]
                    _sp_cols = st.columns(_sp_per_row)
                    for _sp_idx, (_sp_k, _sp_cfg) in enumerate(_row_slice):
                        _is_act = (_cur_smart_preset == _sp_k)
                        _lbl = f"**{_sp_cfg['title']}**  \n{_sp_cfg['sub']}"
                        with _sp_cols[_sp_idx]:
                            st.button(
                                _lbl,
                                key=f"smart_preset_btn_{_sp_k}",
                                type="primary" if _is_act else "secondary",
                                width="stretch",
                                on_click=_apply_smart_preset,
                                args=(_sp_k,),
                                help=_sp_cfg["desc"],
                            )

                _act_cfg = _SMART_UI_PRESETS[_cur_smart_preset]
                _is_s4_quick = (
                    _cur_smart_preset == "equal_qty_oos"
                    or st.session_state.get("smart_run_mode") == SMART_RUN_MODE_LABELS["s4"]
                    or (
                        st.session_state.get("smart_run_mode") == SMART_RUN_MODE_LABELS["auto"]
                        and st.session_state.get("smart_oos_strategy") == SMART_OOS_STRATEGY_LABELS["equal_qty"]
                    )
                )
                if _is_s4_quick:
                    _sum_col1, _sum_col2, _sum_col3 = st.columns([2.5, 1.1, 1.1], vertical_alignment="center")
                else:
                    _sum_col1, _sum_col2 = st.columns([3.1, 1.2], vertical_alignment="center")
                    _sum_col3 = None
                with _sum_col1:
                    st.markdown(
                        f'<div class="scenario-status-box status-active-plum">'
                        f'<div class="scenario-status-title">目前情景：{_act_cfg["title"]} — {_act_cfg["plain_rule"]}</div>'
                        f'<div style="color:#475569;font-size:12.8px;margin-top:3px;line-height:1.45;">{_act_cfg["desc"]}</div></div>',
                        unsafe_allow_html=True,
                    )
                with _sum_col2:
                    _smart_d001_threshold = int(st.number_input(
                        "D001 剩幾件以下當「無貨」？",
                        min_value=0,
                        max_value=500,
                        step=1,
                        key="smart_d001_threshold",
                        help="預設 0（只有 D001 = 0 件才當無貨）；如想把倉存很低的貨（例如 ≤ 10 件）提早視作無貨來破 Safety 或集中銷售，可直接調高此數。",
                    ))
                if _sum_col3 is not None:
                    with _sum_col3:
                        _smart_s4_max_qty = int(st.number_input(
                            "存貨達幾件以上不接收？",
                            min_value=1,
                            max_value=200,
                            step=1,
                            key="smart_s4_max_qty",
                            help="情景 4（均分件數）上限件數，預設 10 件：凡總可用庫存（淨庫存＋在途）≥ 此件數的店舖，不論銷量高低均不產生需求；目標件數 = min(此上限, 全線店均件數)。同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多出給 2 間便輪到下一間）。",
                        ))

            with st.container(border=True):
                _macau_opt_col1, _macau_opt_col2 = st.columns([1.5, 2])
                with _macau_opt_col1:
                    st.markdown(
                        '<div style="font-size:14px;font-weight:700;color:#0f766e;margin-bottom:2px;">🌉 澳門調貨至香港（選用，預設關閉）</div>',
                        unsafe_allow_html=True,
                    )
                    _smart_allow_macau_hk = st.checkbox(
                        "允許澳門調貨至香港（放寬澳門 HD／Windy 來源 → 香港 HA／HB／HC 店舖）",
                        value=False,
                        key="smart_allow_macau_hk",
                        help="針對個別 SKU 澳門大幅落後、需要由澳門調回香港的情況。開啟後，全部 SKU（或右方指定 SKU）可突破原本「澳門不去香港」限制；Safety、最高銷量保護、單一角色等安全守衛維持不變。",
                    )
                with _macau_opt_col2:
                    if _smart_allow_macau_hk:
                        _smart_macau_hk_skus = st.text_area(
                            "只限指定 SKU（選填；留空＝全部 SKU）",
                            value="",
                            height=88,
                            placeholder="輸入或貼上 SKU，以換行、逗號或空格分隔，例如：110940603001, 110940604002",
                            key="smart_macau_hk_skus_text",
                            help="只限名單內的 SKU 可由澳門調往香港；未列入的 SKU 維持原本「澳門不去香港」限制。",
                        )
                    else:
                        st.caption(
                            "維持原本「澳門 HD／Windy 不去香港」限制。如個別 SKU 因澳門大幅落後需要由澳門調回香港，"
                            "可勾選左方選項；勾選後可再填指定 SKU，只放行該批貨。"
                        )
                        _smart_macau_hk_skus = ""

            with st.container(border=True):
                _max_recv_col1, _max_recv_col2 = st.columns([1.5, 2])
                with _max_recv_col1:
                    st.markdown(
                        '<div style="font-size:14px;font-weight:700;color:#7c2d12;margin-bottom:2px;">📦 轉出店舖出貨次數限制（避免單店成為搬運工，預設最多 2 間）</div>',
                        unsafe_allow_html=True,
                    )
                    _max_recv_opts = {"最多 2 間（推薦）": 2, "最多 3 間": 3, "最多 5 間": 5, "不限": None}
                    _max_recv_choice = st.selectbox(
                        "每間轉出店舖每個 SKU 最多轉出至幾間接收店",
                        options=list(_max_recv_opts.keys()),
                        index=0,
                        key="smart_max_recv",
                        help="硬上限：同一 SKU 內（同 OM＋跨 OM 合計）每間轉出店舖最多只會寄往此數目的接收店；若來源店貨源未用盡，剩餘需求改由其他來源店或跨 OM 補足。",
                    )
                    _smart_max_recv = _max_recv_opts[_max_recv_choice]
                with _max_recv_col2:
                    _smart_consolidate_pairs = st.checkbox(
                        "多 SKU 時優先併箱配對（優先複用已配對的「轉出店 → 接收店」路線）",
                        value=True,
                        key="smart_consolidate_pairs",
                        help="開啟後，當檔案包含多個 SKU 時，在守住關注優先店與緊急 0 庫存店的前提下，優先沿用同批次先前 SKU 已建立的轉出→接收店路線，減少每間店的總打包對象數；單一 SKU 時不影響原排序。",
                    )
                    st.caption(
                        "單一 SKU 時嚴格限制每間轉出店最多出貨至所選店數（預設最多 2 間）；"
                        "多 SKU 時配合併箱配對偏好，優先讓同一轉出店對相同接收店集中出貨。"
                    )

            with st.expander("⚙️ 步驟二：進階情景微調（已按所選情景自動填好，一般用家無須展開）", expanded=False):
                st.caption("如需手動覆寫上述情景的個別細節（例如調整均衡天數、低銷最低保底件數或集中上限），可在此微調。")
                _sc1, _sc2 = st.columns(2)
                with _sc1:
                    _run_label_to_code = {v: k for k, v in SMART_RUN_MODE_LABELS.items()}
                    _run_choice = st.selectbox(
                        "運行方式",
                        options=list(_run_label_to_code.keys()),
                        key="smart_run_mode",
                        help="預設「全自動情景分流」：按各 SKU 的 D001 淨庫存自動切換情景 1 與無貨情景；亦可鎖定單一情景試算。",
                    )
                    _smart_run_mode = _run_label_to_code[_run_choice]
                with _sc2:
                    _oos_label_to_code = {v: k for k, v in SMART_OOS_STRATEGY_LABELS.items()}
                    _oos_choice = st.selectbox(
                        "D001 無貨時策略（自動分流適用）",
                        options=list(_oos_label_to_code.keys()),
                        key="smart_oos_strategy",
                        disabled=(_smart_run_mode != "auto"),
                    )
                    _smart_oos_strategy = _oos_label_to_code[_oos_choice]

                _p1, _p2, _p3, _p4 = st.columns(4)
                with _p1:
                    st.markdown("**情景 1：D001 有貨（守 Safety）**")
                    _smart_target_days = int(st.slider(
                        "目標均衡周轉天數 (日)",
                        min_value=7,
                        max_value=30,
                        step=1,
                        key="smart_target_days",
                    ))
                with _p2:
                    st.markdown("**情景 2：D001 無貨（平均分配）**")
                    _smart_s2_min_keep = int(st.number_input(
                        "有銷量低銷店最低保底 (件)",
                        min_value=0,
                        max_value=5,
                        step=1,
                        key="smart_s2_min_keep",
                    ))
                    _smart_balance_cap_days = int(st.slider(
                        "池內均衡水位上限 (日)",
                        min_value=14,
                        max_value=60,
                        step=1,
                        key="smart_balance_cap_days",
                    ))
                with _p3:
                    st.markdown("**情景 3：D001 無貨（集中銷售）**")
                    _s3_int_map = {v: k for k, v in SMART_S3_INTENSITY_LABELS.items()}
                    _s3_int_choice = st.selectbox(
                        "集中強度",
                        options=list(_s3_int_map.keys()),
                        key="smart_s3_intensity",
                    )
                    _smart_s3_intensity = _s3_int_map[_s3_int_choice]
                    _s3_rcv_choice = st.selectbox(
                        "接收店集中方式",
                        options=list(_s3_rcv_opts.keys()),
                        key="smart_s3_receiver_mode",
                    )
                    _smart_s3_receiver_mode = _s3_rcv_opts[_s3_rcv_choice]
                    _smart_s3_nature_priority = st.checkbox(
                        "優先 Tourist → Mix → Non Tourist",
                        key="smart_s3_nature_priority",
                    )
                    _smart_s3_cap_enabled = st.checkbox(
                        "啟用單店接收上限（max(Safety×2, 30日銷量, 3)）",
                        key="smart_s3_cap_enabled",
                    )
                with _p4:
                    st.markdown("**情景 4：D001 無貨（均分件數）**")
                    if _is_s4_quick:
                        st.caption(f"目前上限：**{_smart_s4_max_qty} 件**（可於上方步驟一直接調整）。")
                    else:
                        _smart_s4_max_qty = int(st.number_input(
                            "存貨上限（≥ 此件數不接收）",
                            min_value=1,
                            max_value=200,
                            step=1,
                            key="smart_s4_max_qty",
                            help="情景 4（不看銷量均分件數）上限件數，預設 10 件；同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多出給 2 間便輪到下一間）。",
                        ))
                    st.caption("目標＝min(上限, 店均件數)；同層級轉出店按 Turnday 由高至低輪流出貨（每輪最多 2 間）；0 銷量 RF 不接收（超上限可轉出）；未開業新店不參與。")

            _smart_mch1_filter = _transfer_mch_filter(
                df_input,
                selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                prefix="smarttr_",
                step_label="步驟三",
            )

            with st.expander("🤖 步驟三 B：OpenRouter AI Decision Model 情景路由（選用・預設關閉）", expanded=False):
                st.caption(
                    "🔒 **資料不外洩設計**：系統會自動脫敏並轉成英文發問，**絕不傳送** SKU 編號、品牌、商品名稱、Buyer、店舖名、OM 或任何金額／成本；"
                    "AI 只負責為「D001 無貨」SKU 建議情景 2（平均）或情景 3（集中），所有算數與守衛 100% 由本機程式碼執行。"
                )
                _smart_ai_disabled = (_smart_run_mode != "auto") or (_smart_oos_strategy == "equal_qty")
                _smart_ai_enabled = st.checkbox(
                    "啟用 OpenRouter AI Decision Model（僅於「全自動情景分流」對 D001 無貨 SKU 生效）",
                    value=False,
                    key="smart_ai_enabled",
                    disabled=_smart_ai_disabled,
                )
                if _smart_run_mode == "auto" and _smart_oos_strategy == "equal_qty":
                    st.caption("ℹ️ 目前已選用「情景 4：均分件數（不看銷量）」，AI 只用於分流情景 2 與情景 3，因此此選項已停用。")
                if _smart_ai_enabled and not _smart_ai_disabled:
                    _has_env_key = has_openrouter_api_key()
                    if _has_env_key:
                        st.success("✅ 已自動偵測到系統設定之 `OPENROUTER_API_KEY`（Streamlit Secrets／Render 環境變數）。")
                    else:
                        st.info("ℹ️ 尚未偵測到環境變數或 Streamlit Secrets 中的 `OPENROUTER_API_KEY`，可於下方臨時填入測試（不會儲存至磁碟）。")

                    _aic1, _aic2 = st.columns([2, 1])
                    with _aic1:
                        _m_label_to_id = {DECISION_MODEL_LABELS[m]: m for m in DECISION_MODEL_OPTIONS}
                        _m_choice = st.selectbox(
                            "選擇 OpenRouter Decision Model",
                            options=list(_m_label_to_id.keys()),
                            index=0,
                            key="smart_ai_model_pick",
                        )
                        _picked_id = _m_label_to_id[_m_choice]
                        if _picked_id == DECISION_MODEL_CUSTOM:
                            _smart_ai_model = st.text_input(
                                "輸入自訂 OpenRouter Decision Model ID",
                                value="typesafe/jev-1.16",
                                placeholder="例如：typesafe/jev-1.16 或 perplexity/pplx-decider-v1.3",
                                key="smart_ai_custom_model",
                            ).strip() or DECISION_MODEL_FREE_DEFAULT
                        else:
                            _smart_ai_model = _picked_id
                    with _aic2:
                        _auto_fb = st.checkbox(
                            "免費失效自動改用 google/gemini-decision-2",
                            value=True,
                            key="smart_ai_auto_fallback",
                            help="當免費模型遇 429 限速、額度用罄或失效時，自動切換至 google/gemini-decision-2；若仍失敗則無縫降級回本機規則。",
                        )
                        _smart_ai_fallback_model = DECISION_MODEL_FALLBACK if _auto_fb else None

                    _aic3, _aic4, _aic5 = st.columns(3)
                    with _aic3:
                        _smart_ai_conf = st.slider(
                            "高信心採納門檻 (%)",
                            min_value=50,
                            max_value=95,
                            value=70,
                            step=5,
                            key="smart_ai_conf_pct",
                            help="Confidence 達此門檻才自動切換該 SKU 情景；低於門檻則保留原設定並標示「AI低信心待覆核」。",
                        ) / 100.0
                    with _aic4:
                        _smart_ai_max_skus = int(st.number_input(
                            "單次最多評分 SKU 數",
                            min_value=5,
                            max_value=1000,
                            value=100,
                            step=10,
                            key="smart_ai_max_skus",
                            help="只針對 D001 無貨且有供需的最高影響 SKU 呼叫 AI，超出上限的 SKU 沿用預設策略。",
                        ))
                    with _aic5:
                        _smart_ai_api_key = st.text_input(
                            "臨時 OpenRouter API Key（選填）",
                            value="",
                            type="password",
                            placeholder="已設 Secrets／Render 時請留空",
                            key="smart_ai_api_key_override",
                        )

            with st.expander("🛠️ 步驟四：進階設定（銷量口徑、關注優先店舖、後處理優化）", expanded=False):
                _adv1, _adv2 = st.columns(2)
                with _adv1:
                    _sb_map = {v: k for k, v in SMART_SALES_BASIS_LABELS.items()}
                    _sb_choice = st.radio(
                        "銷量計算口徑",
                        options=list(_sb_map.keys()),
                        index=0,
                        key="smart_sales_basis",
                    )
                    _smart_sales_basis = _sb_map[_sb_choice]
                    _smart_s2_zero_keep = int(st.number_input(
                        "情景 2 零銷售 RF 店保留件數 (件)",
                        min_value=0,
                        max_value=2,
                        value=0,
                        step=1,
                        key="smart_s2_zero_keep",
                    ))
                    st.caption("ℹ️ 轉出店舖轉出次數上限與多 SKU 併箱配對已移至上方顯眼設定區。")
                with _adv2:
                    _smart_priority_sites_text = st.text_area(
                        "⭐ 關注優先店舖（選填，不作轉出且優先接收）",
                        value="",
                        height=88,
                        placeholder="輸入或貼上 Site Code，以換行、逗號或空格分隔，例如：HA15, HB29, HB97",
                        key="smart_priority_sites_text",
                    )
                    _smart_protect_new = st.checkbox(
                        "保護 90 天內上市新品（不作 0 銷售全數轉出）",
                        value=True,
                        key="smart_protect_new",
                    )
                    _smart_avoid_single = st.checkbox(
                        "後處理：盡量消除 1 件零碎轉貨行（帶 Safety 保護）",
                        value=True,
                        key="smart_avoid_single",
                    )
                    _smart_avoid_rem1 = st.checkbox(
                        "後處理：盡量避免來源調後剩 1 件（情景 1 絕不低於 Safety）",
                        value=True,
                        key="smart_avoid_rem1",
                    )

        _is_overstock_mode = (mode == "Overstock Review")
        _is_carry_mode = (mode == "Carry SKU Review")
        # Modes that don't use the Shop Nature Rate sliders (no Safety Qty calculation):
        # Carry SKU Review, SKU 精簡 Review, NDRF 月份對比 (pivot/comparison only).
        _skip_rates_mode = _is_carry_mode or (mode == "SKU 精簡 Review") or (mode in (_SHOP_SIMPLIFY_MODE, _SHOP_SIMPLIFY_SITE_MODE, _SKU_ASSORTMENT_MODE, _GMROI_SAFETY_MODE)) or (mode == "NDRF 月份對比") or (mode == "Stock Checking") or (mode == "P90D 0 Sales Review(Shop回覆)") or (mode == "P90D 0 Sales Review(個別店舖)") or (mode == _OP90DT_MODE) or (mode == _NDTR_MODE) or (mode == _NDCLR_MODE) or (mode == _FCLR_MODE) or (mode == _SMART_TR_MODE) or (mode == "Safety Stock 月度變化分析") or (mode in _RAW_CONVERT_MODES)

        if not _skip_rates_mode:
            _tourist_default = 30 if _is_overstock_mode else 50
            _mix_default = 40 if _is_overstock_mode else 50
            _non_tourist_default = 50

            with st.expander("⚙️ 自定義 Shop Nature Rate (進階設定)", expanded=False):
                st.markdown("調整各 Shop Nature 類型的安全庫存建議倍率（% of Monthly Sold Qty）。")
                _rate_cols = st.columns(3)
                with _rate_cols[0]:
                    rate_tourist = st.slider("Tourist Rate (%)", 0, 100, _tourist_default, 1,
                        key="oo_rate_tourist",
                        help="Tourist 類型：安全庫存建議 = floor(Monthly Sold × Rate)，最低 3（OOS Review 只為有銷量或 90 天內上市的新品保底，舊品零銷量維持 0）")
                with _rate_cols[1]:
                    rate_mix = st.slider("Mix Rate (%)", 0, 100, _mix_default, 1,
                        key="oo_rate_mix",
                        help="Mix 類型：安全庫存建議 = floor(Monthly Sold × Rate)，最低 3（OOS Review 只為有銷量或 90 天內上市的新品保底，舊品零銷量維持 0）")
                with _rate_cols[2]:
                    rate_non_tourist = st.slider("Non Tourist Rate (%)", 0, 100, _non_tourist_default, 1,
                        key="oo_rate_non_tourist",
                        help="Non Tourist 及其他類型：安全庫存建議 = floor(Monthly Sold × Rate)，最低 3（OOS Review 只為有銷量或 90 天內上市的新品保底，舊品零銷量維持 0）")
                st.caption(f"目前設定 → Tourist: **{rate_tourist}%** | Mix: **{rate_mix}%** | Non Tourist: **{rate_non_tourist}%**")

            rates = {
                "tourist": rate_tourist / 100.0,
                "mix": rate_mix / 100.0,
                "default": rate_non_tourist / 100.0,
            }
        else:
            rates = {"tourist": 0.5, "mix": 0.5, "default": 0.5}

        safety_mode_value = "increase_only"
        if mode == "OOS Review":
            SAFETY_MODE_OPTIONS = ["只可增加", "可加可減"]
            safety_mode = st.radio(
                "🔒 Safety Qty 計算模式",
                options=SAFETY_MODE_OPTIONS,
                index=0,
                horizontal=True,
                key="oo_safety_mode",
                help="只可增加：Safety Qty 只增不減（不處理 Overstock 的 Safety）；可加可減：同步處理 Overstock 的 Safety，可升可降。"
            )
            safety_mode_value = "increase_only" if safety_mode == "只可增加" else "allow_both"

        # P0 全域選項已於檔案預覽後定義（_include_raw），此處直接沿用
        _missing_transfer_sites = (
            mode in (_OP90DT_MODE, _NDTR_MODE, _NDCLR_MODE, _FCLR_MODE)
            and not (_op90dt_sites or _ndtr_sites or _ndclr_sites or _fclr_sites)
        )
        _invalid_ndtr_target = (mode == _NDTR_MODE and _ndtr_target_invalid)
        if _missing_transfer_sites:
            st.error("🚫 尚未選擇「轉出／清貨店舖」：請先回到上方橙框位置點選至少 1 間店舖（或按「全選全部候選店舖」），下方的執行按鈕才會解鎖。")
        if _invalid_ndtr_target:
            st.error("🚫 已上載的「目標轉走清單」讀取失敗或沒有有效資料列：請修正後重新上載，或移除該檔案以改為全數轉走。")
        if st.button("⚙️ 執行報表轉換與分析", type="primary", width='stretch',
                     disabled=(_missing_transfer_sites or _invalid_ndtr_target)):
            _prog2 = st.progress(0, text="處理中... 0% | 開始處理...")
            _t0_2 = time.time()

            def _cb(pct, msg):
                _e = time.time() - _t0_2
                _eta2 = (_e / pct) - _e if pct > 0 else 0
                _prog2.progress(min(pct, 1.0), text=f"處理中... {pct*100:.0f}% | {msg} | 已用: {_e:.0f}s | 預計剩餘: {_eta2:.0f}s")

            try:
                def _cb_transform(pct, msg):
                    _cb(0.6 * pct, msg)

                def _cb_excel(pct, msg):
                    _cb(0.6 + 0.4 * pct, msg)

                if mode == "Overstock Review":
                    summary_df, raw_df, categories, _warnings = transform(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        rates=rates,
                    )
                    buf = generate_excel(summary_df, raw_df, categories, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.processed = True
                    st.session_state.summary_df = summary_df
                    st.session_state.raw_df = raw_df
                    st.session_state.categories = categories
                    _store_excel("excel_data", buf)
                    st.session_state.warnings = _warnings
                elif mode == "Carry SKU Review":
                    summary_left, summary_right, dashboard_df, raw_df, _warnings = transform_carry(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    buf = generate_excel_carry(summary_left, summary_right, dashboard_df, raw_df, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.carry_processed = True
                    st.session_state.carry_summary_left = summary_left
                    st.session_state.carry_summary_right = summary_right
                    st.session_state.carry_dashboard_df = dashboard_df
                    st.session_state.carry_raw_df = raw_df
                    _store_excel("carry_excel_data", buf)
                    st.session_state.carry_warnings = _warnings
                elif mode == "SKU 精簡 Review":
                    summary_df, raw_df, categories, _warnings = transform_nd(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    buf = generate_excel_nd(summary_df, raw_df, categories, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.nd_processed = True
                    st.session_state.nd_summary_df = summary_df
                    st.session_state.nd_raw_df = raw_df
                    st.session_state.nd_categories = categories
                    _store_excel("nd_excel_data", buf)
                    st.session_state.nd_warnings = _warnings
                elif mode == "NDRF 月份對比":
                    comparison_by_shop, adj_sst_pivot, mch2_pivot, raw_df, _warnings = transform_ndrf_comparison(
                        df_input,
                        month_a=month_a_selected,
                        month_b=month_b_selected,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    buf = generate_excel_ndrf_comparison(
                        comparison_by_shop, adj_sst_pivot, mch2_pivot, raw_df,
                        month_a_selected, month_b_selected, progress_callback=_cb_excel,
                        include_raw=_include_raw,
                    )
                    st.session_state.ndrf_comp_processed = True
                    st.session_state.ndrf_comp_comparison_by_shop = comparison_by_shop
                    st.session_state.ndrf_comp_adj_sst_pivot = adj_sst_pivot
                    st.session_state.ndrf_comp_mch2_pivot = mch2_pivot
                    st.session_state.ndrf_comp_raw_df = raw_df
                    _store_excel("ndrf_comp_excel_data", buf)
                    st.session_state.ndrf_comp_warnings = _warnings
                elif mode == "OOS Review":  # OOS Review
                    summary_df, raw_df, categories, _warnings = transform_oos(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        rates=rates,
                        mtd_days=mtd_days,
                        month_total_days=month_total_days,
                        safety_mode=safety_mode_value,
                        oos_calc_mode=oos_calc_mode_value,
                        ref_date=mtd_date,
                    )
                    buf = generate_excel_oos(summary_df, raw_df, categories, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.oos_processed = True
                    st.session_state.oos_summary_df = summary_df
                    st.session_state.oos_raw_df = raw_df
                    st.session_state.oos_categories = categories
                    _store_excel("oos_excel_data", buf)
                    st.session_state.oos_warnings = _warnings
                elif mode == "Past 90 Days 0 Sales":
                    raw_df, summary_df, _warnings = transform_p90d_zero_sales(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    buf = generate_excel_p90d_zero_sales(raw_df, summary_df, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.p90ds_processed = True
                    st.session_state.p90ds_summary_df = summary_df
                    st.session_state.p90ds_raw_df = raw_df
                    _store_excel("p90ds_excel_data", buf)
                    st.session_state.p90ds_warnings = _warnings
                elif mode == "P90D 0 Sales Review(Shop回覆)":
                    _op90d_breakdown = _op90d_bd_options.get(_op90d_bd_label, "makeup")
                    _op90d_extra = {}
                    raw_df, by_shop_df, top10_df, by_nature_df, by_om_df, _warnings = transform_overstock_p90d(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        include_makeup=bool(st.session_state.get("op90d_include_makeup", False)),
                        breakdown=_op90d_breakdown,
                        extra_outputs=_op90d_extra,
                    )
                    by_sku_df = _build_op90d_by_sku(raw_df)
                    top_no_sales_df = _build_op90d_top_no_sales_sku(by_sku=by_sku_df)
                    by_buyer_df = _build_op90d_by_buyer(raw_df)
                    blocked_by_sku_df = _op90d_extra.get("blocked_by_sku")
                    buf = generate_excel_overstock_p90d(by_shop_df, top10_df, by_nature_df, by_om_df, progress_callback=_cb_excel, include_raw=_include_raw, by_sku=by_sku_df, by_buyer=by_buyer_df, top_no_sales_sku=top_no_sales_df, blocked_by_sku=blocked_by_sku_df)
                    st.session_state.op90d_processed = True
                    st.session_state.op90d_raw_df = raw_df
                    st.session_state.op90d_by_shop = by_shop_df
                    st.session_state.op90d_top10 = top10_df
                    st.session_state.op90d_by_nature = by_nature_df
                    st.session_state.op90d_by_om = by_om_df
                    st.session_state.op90d_by_sku = by_sku_df
                    st.session_state.op90d_top_no_sales_sku = top_no_sales_df
                    st.session_state.op90d_by_buyer = by_buyer_df
                    st.session_state.op90d_blocked_by_sku = blocked_by_sku_df
                    _store_excel("op90d_excel_data", buf)
                    st.session_state.op90d_warnings = _warnings
                    st.session_state.op90d_breakdown_value = _op90d_breakdown
                elif mode == "P90D 0 Sales Review(個別店舖)":
                    raw_df, by_shop_df, top10_df, by_nature_df, by_om_df, _warnings = transform_overstock_p90d_shop(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    by_sku_df = _build_op90d_by_sku(raw_df)
                    by_buyer_df = _build_op90d_by_buyer(raw_df)
                    buf = generate_excel_overstock_p90d_shop(by_shop_df, top10_df, by_nature_df, by_om_df, progress_callback=_cb_excel, include_raw=_include_raw, by_sku=by_sku_df, by_buyer=by_buyer_df)
                    st.session_state.op90ds_processed = True
                    st.session_state.op90ds_raw_df = raw_df
                    st.session_state.op90ds_by_shop = by_shop_df
                    st.session_state.op90ds_top10 = top10_df
                    st.session_state.op90ds_by_nature = by_nature_df
                    st.session_state.op90ds_by_om = by_om_df
                    st.session_state.op90ds_by_sku = by_sku_df
                    st.session_state.op90ds_by_buyer = by_buyer_df
                    _store_excel("op90ds_excel_data", buf)
                    st.session_state.op90ds_warnings = _warnings
                elif mode == _OP90DT_MODE:
                    _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats, _warnings = transform_p90d_transfer(
                        df_input,
                        transfer_out_sites=_op90dt_sites,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        mch1_filter=_op90dt_mch1_filter,
                        receiver_limit=_op90dt_receiver_limit,
                        receiver_cap=_op90dt_receiver_cap,
                    )
                    buf = generate_excel_p90d_transfer(
                        _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats,
                        nature_label="全部" if set(selected_shop_natures) == set(SHOP_NATURE_OPTIONS) else "、".join(selected_shop_natures),
                        mch_filter_label="全部（未排除）" if _op90dt_mch1_filter is None else "已排除部分分類",
                        progress_callback=_cb_excel,
                        receiver_limit=_op90dt_receiver_limit,
                        receiver_cap=_op90dt_receiver_cap,
                    )
                    st.session_state.op90dt_processed = True
                    st.session_state.op90dt_plan_df = _plan_df
                    st.session_state.op90dt_out_shop_df = _out_df
                    st.session_state.op90dt_in_shop_df = _in_df
                    st.session_state.op90dt_sku_df = _sku_df
                    st.session_state.op90dt_mch_df = _mch_df
                    st.session_state.op90dt_stats = _stats
                    _store_excel("op90dt_excel_data", buf)
                    st.session_state.op90dt_warnings = _warnings
                elif mode == _NDTR_MODE:
                    _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats, _warnings = transform_nd_transfer(
                        df_input,
                        transfer_out_sites=_ndtr_sites,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        mch1_filter=_ndtr_mch1_filter,
                        receiver_limit=_ndtr_receiver_limit,
                        receiver_cap=_ndtr_receiver_cap,
                        target_out_qty=_ndtr_target_out,
                    )
                    buf = generate_excel_nd_transfer(
                        _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats,
                        nature_label="全部" if set(selected_shop_natures) == set(SHOP_NATURE_OPTIONS) else "、".join(selected_shop_natures),
                        mch_filter_label="全部（未排除）" if _ndtr_mch1_filter is None else "已排除部分分類",
                        progress_callback=_cb_excel,
                        receiver_limit=_ndtr_receiver_limit,
                        receiver_cap=_ndtr_receiver_cap,
                    )
                    st.session_state.ndtr_processed = True
                    st.session_state.ndtr_plan_df = _plan_df
                    st.session_state.ndtr_out_shop_df = _out_df
                    st.session_state.ndtr_in_shop_df = _in_df
                    st.session_state.ndtr_sku_df = _sku_df
                    st.session_state.ndtr_mch_df = _mch_df
                    st.session_state.ndtr_stats = _stats
                    _store_excel("ndtr_excel_data", buf)
                    st.session_state.ndtr_warnings = _warnings
                elif mode == _NDCLR_MODE:
                    _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats, _warnings = transform_nd_clear_transfer(
                        df_input,
                        transfer_out_sites=_ndclr_sites,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        mch1_filter=_ndclr_mch1_filter,
                        scope=_ndclr_scope,
                        receiver_limit=_ndclr_receiver_limit,
                        allow_rf_source=_ndclr_allow_rf,
                        use_total_stock=_ndclr_use_total,
                        exclude_source_natures=_ndclr_exclude_natures,
                        receiver_priority=_ndclr_receiver_priority,
                        receiver_mult=_ndclr_receiver_mult,
                        receiver_floor=_ndclr_receiver_floor,
                    )
                    _stats["merge_lines"] = bool(_ndclr_merge_lines)
                    buf = generate_excel_nd_clear_transfer(
                        _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats,
                        nature_label="全部" if set(selected_shop_natures) == set(SHOP_NATURE_OPTIONS) else "、".join(selected_shop_natures),
                        mch_filter_label="全部（未排除）" if _ndclr_mch1_filter is None else "已排除部分分類",
                        scope=_ndclr_scope,
                        receiver_limit=_ndclr_receiver_limit,
                        allow_rf_source=_ndclr_allow_rf,
                        use_total_stock=_ndclr_use_total,
                        exclude_source_natures=_ndclr_exclude_natures,
                        receiver_priority=_ndclr_receiver_priority,
                        receiver_mult=_ndclr_receiver_mult,
                        receiver_floor=_ndclr_receiver_floor,
                        merge_lines=_ndclr_merge_lines,
                        progress_callback=_cb_excel,
                    )
                    st.session_state.ndclr_processed = True
                    st.session_state.ndclr_plan_df = _plan_df
                    st.session_state.ndclr_out_shop_df = _out_df
                    st.session_state.ndclr_in_shop_df = _in_df
                    st.session_state.ndclr_sku_df = _sku_df
                    st.session_state.ndclr_mch_df = _mch_df
                    st.session_state.ndclr_stats = _stats
                    _store_excel("ndclr_excel_data", buf)
                    st.session_state.ndclr_warnings = _warnings
                elif mode == _FCLR_MODE:
                    _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats, _warnings = transform_force_clear_transfer(
                        df_input,
                        transfer_out_sites=_fclr_sites,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        mch1_filter=_fclr_mch1_filter,
                        match_scope=_fclr_scope,
                        use_total_stock=True,
                    )
                    buf = generate_excel_force_clear_transfer(
                        _plan_df, _out_df, _in_df, _sku_df, _mch_df, _stats,
                        nature_label="全部" if set(selected_shop_natures) == set(SHOP_NATURE_OPTIONS) else "、".join(selected_shop_natures),
                        mch_filter_label="全部（未排除）" if _fclr_mch1_filter is None else "已排除部分分類",
                        match_scope=_fclr_scope,
                        use_total_stock=True,
                        progress_callback=_cb_excel,
                    )
                    st.session_state.fclr_processed = True
                    st.session_state.fclr_plan_df = _plan_df
                    st.session_state.fclr_out_shop_df = _out_df
                    st.session_state.fclr_in_shop_df = _in_df
                    st.session_state.fclr_sku_df = _sku_df
                    st.session_state.fclr_mch_df = _mch_df
                    st.session_state.fclr_stats = _stats
                    _store_excel("fclr_excel_data", buf)
                    st.session_state.fclr_warnings = _warnings
                elif mode == _SMART_TR_MODE:
                    _smart_bundle, _warnings = transform_smart_transfer(
                        df_input,
                        run_mode=_smart_run_mode,
                        oos_strategy=_smart_oos_strategy,
                        d001_threshold=_smart_d001_threshold,
                        target_days=_smart_target_days,
                        balance_cap_days=_smart_balance_cap_days,
                        s2_min_keep=_smart_s2_min_keep,
                        s2_zero_sales_keep=_smart_s2_zero_keep,
                        s3_intensity=_smart_s3_intensity,
                        s3_receiver_mode=_smart_s3_receiver_mode,
                        s3_nature_priority=_smart_s3_nature_priority,
                        s3_cap_enabled=_smart_s3_cap_enabled,
                        s4_max_qty=_smart_s4_max_qty,
                        sales_basis=_smart_sales_basis,
                        protect_new_product=_smart_protect_new,
                        max_receive_sites_per_source=_smart_max_recv,
                        consolidate_multi_sku_pairs=_smart_consolidate_pairs,
                        avoid_single_piece=_smart_avoid_single,
                        avoid_one_remainder=_smart_avoid_rem1,
                        priority_sites=_smart_priority_sites_text,
                        allow_macau_to_hk=_smart_allow_macau_hk,
                        macau_to_hk_skus=_smart_macau_hk_skus,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        mch1_filter=_smart_mch1_filter,
                        ai_enabled=(_smart_ai_enabled and not _smart_ai_disabled),
                        ai_model=_smart_ai_model,
                        ai_fallback_model=_smart_ai_fallback_model,
                        ai_confidence_threshold=_smart_ai_conf,
                        ai_max_skus=_smart_ai_max_skus,
                        ai_api_key=_smart_ai_api_key or None,
                        progress_callback=_cb_transform,
                    )
                    buf = generate_excel_smart_transfer(
                        _smart_bundle,
                        nature_label="全部" if set(selected_shop_natures) == set(SHOP_NATURE_OPTIONS) else "、".join(selected_shop_natures),
                        mch_filter_label="全部（未排除）" if _smart_mch1_filter is None else "已排除部分分類",
                        progress_callback=_cb_excel,
                    )
                    st.session_state.smarttr_processed = True
                    st.session_state.smarttr_bundle = _smart_bundle
                    _store_excel("smarttr_excel_data", buf)
                    st.session_state.smarttr_warnings = _warnings
                elif mode == "Stock Checking":
                    raw_df, summary_df, _stats, _warnings = transform_stock_checking(
                        df_input,
                        turnday_threshold=int(turnday_threshold),
                        d001_threshold=int(d001_threshold),
                        progress_callback=_cb_transform,
                        dimension=_sc_dimension,
                        sales_oos_days=_sc_sales_oos,
                        sales_overstock_days=_sc_sales_over,
                        sales_overstock_min_units=_sc_sales_minu,
                    )
                    buf = generate_excel_stock_checking(raw_df, summary_df, _stats, progress_callback=_cb_excel, include_raw=_include_raw)
                    st.session_state.stock_chk_processed = True
                    st.session_state.stock_chk_summary_df = summary_df
                    st.session_state.stock_chk_raw_df = raw_df
                    st.session_state.stock_chk_stats = _stats
                    _store_excel("stock_chk_excel_data", buf)
                    st.session_state.stock_chk_warnings = _warnings
                elif mode == "Safety Stock 月度變化分析":
                    _safm_change, _safm_mch1, _safm_sst, _safm_cross, _safm_shop, _safm_raw, _safm_stats, _warnings = transform_safety_monthly(
                        df_input,
                        ref_date=safm_ref_date,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                    )
                    buf = generate_excel_safety_monthly(
                        _safm_change, _safm_mch1, _safm_sst, _safm_cross, _safm_shop, _safm_raw, _safm_stats,
                        progress_callback=_cb_excel,
                        include_raw=_include_raw,
                    )
                    st.session_state.safm_processed = True
                    st.session_state.safm_change_df = _safm_change
                    st.session_state.safm_mch1_df = _safm_mch1
                    st.session_state.safm_sst_df = _safm_sst
                    st.session_state.safm_cross_df = _safm_cross
                    st.session_state.safm_shop_df = _safm_shop
                    st.session_state.safm_raw_df = _safm_raw
                    st.session_state.safm_stats = _safm_stats
                    _store_excel("safm_excel_data", buf)
                    st.session_state.safm_warnings = _warnings
                elif mode in _RAW_CONVERT_MODES:
                    raw_df, _warnings = transform_raw_convert(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        include_value=(mode != _RAW_CONVERT_NO_VALUE_MODE),
                    )
                    buf = generate_excel_raw_convert(raw_df, progress_callback=_cb_excel)
                    st.session_state.rawc_processed = True
                    st.session_state.rawc_output_mode = mode
                    st.session_state.rawc_raw_df = raw_df
                    _store_excel("rawc_excel_data", buf)
                    st.session_state.rawc_warnings = _warnings
                elif mode == _SHOP_SIMPLIFY_MODE:
                    raw_df, _warnings = transform_shop_simplify(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        top_ratio=_shopslim_ratio,
                        data_date=_shopslim_data_date,
                        group_by=_shopslim_group,
                        sct_rules=_shopslim_sct_rules,
                    )
                    buf = generate_excel_shop_simplify(raw_df, progress_callback=_cb_excel)
                    st.session_state.shopslim_processed = True
                    st.session_state.shopslim_raw_df = raw_df
                    st.session_state.shopslim_stats = shop_simplify_stats(raw_df, _shopslim_group)
                    _store_excel("shopslim_excel_data", buf)
                    st.session_state.shopslim_warnings = _warnings
                elif mode == _SHOP_SIMPLIFY_SITE_MODE:
                    raw_df, _warnings = transform_shop_simplify_site(
                        df_input,
                        site_code=_shopslimsite_sites,
                        progress_callback=_cb_transform,
                        top_ratio=_shopslimsite_ratio,
                        data_date=_shopslimsite_data_date,
                        group_by=_shopslimsite_group,
                        sct_rules=_shopslimsite_sct_rules,
                        group_label=_shopslimsite_group_name,
                        nature_basis=_shopslimsite_nature_basis,
                        must_carry_skus=_shopslimsite_must_carry or None,
                        consolidate=_shopslimsite_consolidate,
                        primary_site=_shopslimsite_primary or None,
                    )
                    _consolidation_info = (raw_df.attrs or {}).get(
                        "shop_simplify_consolidation"
                    ) or {}
                    _primary_actual = (
                        _consolidation_info.get("primary_site")
                        or _shopslimsite_primary or None
                    )
                    buf = generate_excel_shop_simplify(
                        raw_df, progress_callback=_cb_excel, site_view=True,
                        nature_basis=_shopslimsite_nature_basis,
                        primary_site=_primary_actual,
                    )
                    st.session_state.shopslimsite_processed = True
                    st.session_state.shopslimsite_raw_df = raw_df
                    st.session_state.shopslimsite_stats = shop_simplify_site_stats(
                        raw_df, _shopslimsite_sites, _shopslimsite_ratio,
                        group_by=_shopslimsite_group, group_label=_shopslimsite_group_name,
                        nature_basis=_shopslimsite_nature_basis,
                        primary_site=_primary_actual,
                    )
                    st.session_state.shopslimsite_output_ratio = _shopslimsite_ratio
                    _store_excel("shopslimsite_excel_data", buf)
                    st.session_state.shopslimsite_warnings = _warnings
                elif mode == _SKU_ASSORTMENT_MODE:
                    _bundle, _warnings = transform_sku_assortment(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        data_date=_assort_data_date,
                        new_sku_days=_assort_new_sku_days,
                        new_sku_buffer_pct=_assort_new_sku_buffer_pct,
                        core_pct=_assort_core_pct,
                        knee_pct=_assort_knee_pct,
                        min_monthly_qty_per_shop=_assort_min_qty,
                        min_gmroi=_assort_min_gmroi,
                        protect_private_label=_assort_protect_pl,
                        pl_relax_factor=_assort_pl_relax,
                        must_carry_skus=_assort_must_carry or None,
                    )
                    buf = generate_excel_sku_assortment(_bundle, progress_callback=_cb_excel)
                    st.session_state.assort_processed = True
                    st.session_state.assort_bundle = _bundle
                    _store_excel("assort_excel_data", buf)
                    st.session_state.assort_warnings = _warnings
                elif mode == _GMROI_SAFETY_MODE:
                    _bundle, _warnings = transform_gmroi_safety(
                        df_input,
                        progress_callback=_cb_transform,
                        shop_natures=selected_shop_natures if set(selected_shop_natures) != set(SHOP_NATURE_OPTIONS) else None,
                        data_date=_gmroi_ss_data_date,
                        target_gmroi=_gmroi_ss_target_gmroi,
                        enable_gmroi_cap=_gmroi_ss_enable_cap,
                        store_dos_share=_gmroi_ss_store_dos_share,
                        store_cap_min_days=_gmroi_ss_store_min_days,
                        low_gp_threshold=_gmroi_ss_low_gp,
                        high_gp_threshold=_gmroi_ss_high_gp,
                        fast_mover_monthly_per_shop=_gmroi_ss_fast_monthly,
                        slow_mover_dos=_gmroi_ss_slow_dos,
                        oos_rate_threshold=_gmroi_ss_oos_rate,
                        d001_min_share=_gmroi_ss_d001_min,
                        tighten_high_gp_slow=_gmroi_ss_tighten_slow,
                        min_display_qty=_gmroi_ss_min_display,
                        top_red_flags_n=_gmroi_ss_top_n,
                        safety_mode=_gmroi_ss_safety_mode,
                        safety_basis=_gmroi_ss_safety_basis,
                        safety_days=_gmroi_ss_days,
                        service_level=_gmroi_ss_service_level,
                        demand_momentum=_gmroi_ss_momentum,
                        deadband_units=_gmroi_ss_deadband,
                        max_drop_pct=_gmroi_ss_max_drop,
                    )
                    buf = generate_excel_gmroi_safety(_bundle, include_raw=_include_raw, progress_callback=_cb_excel)
                    st.session_state.gmroi_ss_processed = True
                    st.session_state.gmroi_ss_bundle = _bundle
                    _store_excel("gmroi_ss_excel_data", buf)
                    st.session_state.gmroi_ss_warnings = _warnings
            except Exception as e:
                _prog2.empty()
                _tb = traceback.format_exc()
                print(f"❌ 報表處理失敗: {e}\n{_tb}")
                st.error(f"❌ 報表處理失敗: {e}\n\n詳細錯誤: {_tb}")
                st.stop()

            _prog2.empty()
            _total_s = time.time() - _t0_2
            _rss_after = _process_rss_mb()
            _rss_txt = f"｜記憶體 {_rss_after:.0f} MB" if _rss_after else ""
            _raw_txt = "（已略過 RAW）" if not _include_raw else ""
            st.success(f"🎉 報表產生成功！數據彙總已完成。耗時 {_total_s:.1f} 秒{_raw_txt}{_rss_txt}")
            st.session_state.last_run_seconds = round(_total_s, 2)
            _release_os_memory()
            if _warnings:
                for _w in _warnings:
                    st.warning(f"⚠️ {_w}")

        # 顯示轉換成果區塊
        if mode == "Overstock Review" and st.session_state.processed:
            summary_df = st.session_state.summary_df
            raw_df = st.session_state.raw_df
            categories = st.session_state.categories
            excel_data = st.session_state.excel_data

            st.markdown('<div class="section-banner"><h3>📈 異常庫存數據分析摘要 (Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="Overstock Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["條件：P90D 0 Sales 或 >2×月均且 >2件"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 by SKUxShop_To Buyer", "dl_top_overstock")

            _total_row = summary_df[summary_df["Buyer"] == "總計"]
            if _total_row.empty:
                st.error("❌ 摘要資料中未找到總計列，無法顯示分析儀表板。")
                st.stop()
            total_overstock = int(_total_row["總計"].values[0])
            total_buyers = len(summary_df[summary_df["Buyer"] != "總計"]["Buyer"].dropna().unique())
            total_brands = len(summary_df[summary_df["Buyer"] != "總計"]["Brand"].dropna().unique())
            total_skus = raw_df["SKU"].dropna().nunique()

            cat_counts = {}
            for cat in categories:
                cat_counts[cat] = int(_total_row[cat].values[0])

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">總 Overstock 行數</div>
                    <div class="metric-value" style="color: #dc2626;">{int(total_overstock):,}</div>
                    <div class="metric-desc">所有庫存異常之總計行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">影響採購人員數 (Buyers)</div>
                    <div class="metric-value" style="color: #0284c7;">{total_buyers:,}</div>
                    <div class="metric-desc">位採購人員名下有異常品項</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">影響品牌總數 (Brands)</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_brands:,}</div>
                    <div class="metric-desc">個品牌包含異常庫存商品</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">影響SKU總數</div>
                    <div class="metric-value" style="color: #059669;">{total_skus:,}</div>
                    <div class="metric-desc">個包含異常庫存商品(SKUs)</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            _transfer_col_name = "After new Safety Qty / ND can transfer out of QTY"
            transfer_col_resolved = _resolve_column_name(_transfer_col_name, set(summary_df.columns))
            if transfer_col_resolved is not None and transfer_col_resolved in _total_row.columns:
                transfer_qty_total = int(_total_row[transfer_col_resolved].values[0])
            elif transfer_col_resolved is not None and transfer_col_resolved in raw_df.columns:
                transfer_qty_total = int(pd.to_numeric(raw_df[transfer_col_resolved], errors="coerce").fillna(0).sum())
            else:
                transfer_qty_total = 0

            r2_col1, r2_col2, r2_col3 = st.columns(3)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">P90D 0 Sales</div>
                    <div class="metric-value" style="color: #d97706;">{int(cat_counts.get(categories[0], 0)):,}</div>
                    <div class="metric-desc">「過去 90 天內零銷售」之異常行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #be185d;">
                    <div class="metric-title">Overstock (>2*Monthly Sold Qty & >2pcs)</div>
                    <div class="metric-value" style="color: #be185d;">{int(cat_counts.get(categories[1], 0)):,}</div>
                    <div class="metric-desc">「大於月均銷售量兩倍且庫存大於 2 件」之異常行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">調整後的預計可退倉總數</div>
                    <div class="metric-value" style="color: #0891b2;">{transfer_qty_total:,}</div>
                    <div class="metric-desc">After new Safety Qty / ND can transfer out of TOTAL QTY</div>
                </div>
                """, unsafe_allow_html=True)

        
            tab1, tab2 = st.tabs(["⭐ 統計彙總表 (Shop Stock Status)", "📄 原始明細資料預覽 (RAW)"])

            with tab1:
                render_table_guide_card(
                    "採購人員 × 品牌過剩庫存交叉統計表",
                    sheet_name="Shop Stock Status",
                    granularity="每行 ＝ 1 個 Buyer × Brand 組合",
                    audience="採購人員檢視名下過剩與可轉出貨量",
                    scope_text=f"共 {len(summary_df):,} 列（全線彙總）",
                )
                st.dataframe(summary_df, width='stretch', hide_index=True)

            with tab2:
                render_table_guide_card(
                    "RAW 過剩庫存逐列明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU",
                    audience="明細核對與樞紐分析",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel）",
                )
                st.dataframe(raw_df.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 by SKUxShop_To Buyer_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載完整分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "OOS Review" and st.session_state.oos_processed:
            summary_df = st.session_state.oos_summary_df
            raw_df = st.session_state.oos_raw_df
            categories = st.session_state.oos_categories
            excel_data = st.session_state.oos_excel_data

            st.markdown('<div class="section-banner"><h3>📈 OOS 庫存數據分析摘要 (OOS Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="OOS Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["條件：0 Stock / <7 Turnday / Safety 不足"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 OOS Review", "dl_top_oos")

            _total_row = summary_df[summary_df["Buyer"] == "總計"]
            if _total_row.empty:
                st.error("❌ 摘要資料中未找到總計列，無法顯示分析儀表板。")
                st.stop()
            total_oos = int(_total_row["總計"].values[0])
            total_buyers = len(summary_df[summary_df["Buyer"] != "總計"]["Buyer"].dropna().unique())
            total_brands = len(summary_df[summary_df["Buyer"] != "總計"]["Brand"].dropna().unique())
            total_skus = raw_df["SKU"].dropna().nunique()

            cat_counts = {}
            for cat in categories:
                cat_counts[cat] = int(_total_row[cat].values[0])

            safety_increase_total = int(pd.to_numeric(raw_df.get("Safety Qty Increase", pd.Series(0, index=raw_df.index)), errors="coerce").fillna(0).sum())

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">總 OOS 行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_oos:,}</div>
                    <div class="metric-desc">所有 OOS 異常之總計行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">影響採購人員數 (Buyers)</div>
                    <div class="metric-value" style="color: #0284c7;">{total_buyers:,}</div>
                    <div class="metric-desc">位採購人員名下有 OOS 品項</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">影響品牌總數 (Brands)</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_brands:,}</div>
                    <div class="metric-desc">個品牌包含 OOS 商品</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">影響SKU總數</div>
                    <div class="metric-value" style="color: #059669;">{total_skus:,}</div>
                    <div class="metric-desc">個包含 OOS 商品(SKUs)</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">OOS (0 Stock)</div>
                    <div class="metric-value" style="color: #d97706;">{int(cat_counts.get(categories[0], 0)):,}</div>
                    <div class="metric-desc">現有庫存為 0 之 OOS 行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #be185d;">
                    <div class="metric-title">Potential OOS (<7 Turnday)</div>
                    <div class="metric-value" style="color: #be185d;">{int(cat_counts.get(categories[1], 0)):,}</div>
                    <div class="metric-desc">Turnday 不足 7 之潛在 OOS 行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">Normal (Safety Qty Insufficient)</div>
                    <div class="metric-value" style="color: #0891b2;">{int(cat_counts.get(categories[2], 0)):,}</div>
                    <div class="metric-desc">正常庫存但安全庫存不足行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">建議 Safety Qty 修改</div>
                    <div class="metric-value" style="color: #7c3aed;">{safety_increase_total:,}</div>
                    <div class="metric-desc">建議 Safety Qty 修改 之總量</div>
                </div>
                """, unsafe_allow_html=True)

            tab1, tab2 = st.tabs(["⭐ 統計彙總表 (Shop Stock Status)", "📄 原始明細資料預覽 (RAW)"])

            with tab1:
                render_table_guide_card(
                    "採購人員 × 品牌缺貨交叉統計表",
                    sheet_name="Shop Stock Status",
                    granularity="每行 ＝ 1 個 Buyer × Brand 組合",
                    audience="採購人員檢視名下缺貨與 Safety 不足分佈",
                    scope_text=f"共 {len(summary_df):,} 列（全線彙總）",
                )
                st.dataframe(summary_df, width='stretch', hide_index=True)

            with tab2:
                render_table_guide_card(
                    "RAW 缺貨逐列明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU",
                    audience="明細核對與樞紐分析",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel）",
                )
                st.dataframe(raw_df.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 OOS Review_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 OOS 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "SKU 精簡 Review" and st.session_state.nd_processed:
            summary_df = st.session_state.nd_summary_df
            raw_df = st.session_state.nd_raw_df
            categories = st.session_state.nd_categories
            excel_data = st.session_state.nd_excel_data

            st.markdown('<div class="section-banner"><h3>📈 ND SKU 數據分析摘要 (ND SKU Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="SKU 精簡 Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["篩選：RP Type = ND", "Warehouse 建議退倉 · Vendor 另有安排"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 SKU 精簡 Review", "dl_top_nd")

            _total_row = summary_df[summary_df["Buyer"] == "總計"]
            if _total_row.empty:
                st.error("❌ 摘要資料中未找到總計列，無法顯示分析儀表板。")
                st.stop()
            total_nd = int(_total_row["總計"].values[0])

            # Warehouse (可退倉) vs Vendor (另有安排) breakdown.
            _nd_rp = raw_df.get("RP Type", pd.Series("", index=raw_df.index)).fillna("").astype(str).str.strip().str.upper()
            _nd_ss = raw_df.get("Supply Source", pd.Series("", index=raw_df.index)).fillna("").astype(str).str.strip().str.lower()
            _nd_mask = (_nd_rp == "ND")
            _nd_wh_mask = _nd_mask & (_nd_ss == "warehouse")
            _nd_vendor_mask = _nd_mask & (_nd_ss == "vendor")
            nd_warehouse_rows = int(_nd_wh_mask.sum())
            nd_vendor_rows = int(_nd_vendor_mask.sum())

            # Buyers / Brands / SKU totals must count ONLY affected ND rows (raw_df keeps
            # all cleaned rows incl. non-ND, so counting over raw_df would over-count).
            _nd_df = raw_df[_nd_mask]
            total_buyers = _nd_df["Buyer"].dropna().nunique() if len(_nd_df) else 0
            total_brands = _nd_df["Brand"].dropna().nunique() if len(_nd_df) else 0
            total_skus = _nd_df["SKU"].dropna().nunique() if len(_nd_df) else 0

            _transfer_col_name = "After new Safety Qty / ND can transfer out of QTY"
            transfer_col_resolved = _resolve_column_name(_transfer_col_name, set(summary_df.columns))
            if transfer_col_resolved is not None and transfer_col_resolved in _total_row.columns:
                transfer_qty_total = int(_total_row[transfer_col_resolved].values[0])
            elif transfer_col_resolved is not None and transfer_col_resolved in raw_df.columns:
                transfer_qty_total = int(pd.to_numeric(raw_df[transfer_col_resolved], errors="coerce").fillna(0).sum())
            else:
                transfer_qty_total = 0

            # 另有安排 total qty = sum of Shop Stock Qty over ND+Vendor rows (cannot be returned).
            _shop_stock_col = _resolve_column_name("Shop Stock Qty (CM)", set(raw_df.columns))
            other_arranged_qty_total = 0
            if _shop_stock_col:
                other_arranged_qty_total = int(pd.to_numeric(raw_df.loc[_nd_vendor_mask, _shop_stock_col], errors="coerce").fillna(0).sum())

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">總 ND SKU 行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_nd:,}</div>
                    <div class="metric-desc">所有 ND SKU 總計行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">Warehouse 可退倉行數</div>
                    <div class="metric-value" style="color: #059669;">{nd_warehouse_rows:,}</div>
                    <div class="metric-desc">Supply Source=Warehouse 可退倉之 ND 行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">Vendor 另有安排行數</div>
                    <div class="metric-value" style="color: #d97706;">{nd_vendor_rows:,}</div>
                    <div class="metric-desc">Supply Source=Vendor 不可退倉、另有安排之 ND 行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">影響採購人員數 (Buyers)</div>
                    <div class="metric-value" style="color: #0284c7;">{total_buyers:,}</div>
                    <div class="metric-desc">位採購人員名下有 ND SKU</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">影響品牌總數 (Brands)</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_brands:,}</div>
                    <div class="metric-desc">個品牌包含 ND SKU</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">影響SKU總數</div>
                    <div class="metric-value" style="color: #059669;">{total_skus:,}</div>
                    <div class="metric-desc">個包含 ND SKU (SKUs)</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">預計可退倉總數量</div>
                    <div class="metric-value" style="color: #0891b2;">{transfer_qty_total:,}</div>
                    <div class="metric-desc">Warehouse 可退倉數量總和</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #ea580c;">
                    <div class="metric-title">預計另有安排總數量</div>
                    <div class="metric-value" style="color: #ea580c;">{other_arranged_qty_total:,}</div>
                    <div class="metric-desc">Vendor 另有安排之庫存數量總和</div>
                </div>
                """, unsafe_allow_html=True)

        
            _all_site_codes = canonical_site_codes(df_input["Site Code"]) if "Site Code" in df_input.columns else []
            selected_site_code = st.selectbox(
                "🏪 選擇 Site Code 檢視明細",
                options=["全部"] + _all_site_codes,
                index=0,
                key="oo_site",
                help="選擇特定 Site Code 過濾下方 RAW 明細。僅影響 RAW 明細預覽。"
            )

            tab1, tab2 = st.tabs(["⭐ 統計彙總表 (Shop Stock Status)", "📄 原始明細資料預覽 (RAW)"])

            with tab1:
                render_table_guide_card(
                    "採購人員 × 品牌之 ND SKU 交叉統計表",
                    sheet_name="Shop Stock Status",
                    granularity="每行 ＝ 1 個 Buyer × Brand（依 Supply Source × 庫存狀態分類）",
                    audience="採購與營運區分 Warehouse 可退倉與 Vendor 另有安排",
                    scope_text=f"共 {len(summary_df):,} 列（全線彙總）",
                )
                st.dataframe(summary_df, width='stretch', hide_index=True)

            with tab2:
                _filtered_raw = raw_df.copy()
                if selected_site_code != "全部" and "Site Code" in _filtered_raw.columns:
                    _filtered_raw = filter_by_site_code(_filtered_raw, selected_site_code)
                _nd_scope = (
                    f"預覽前 50 筆／全線共 {len(raw_df):,} 筆（完整見 Excel）"
                    if selected_site_code == "全部"
                    else f"已篩選 Site Code = {selected_site_code}（預覽前 50 筆／該店共 {len(_filtered_raw):,} 筆）"
                )
                render_table_guide_card(
                    "RAW 明細預覽（含退倉／另有安排判定）",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU",
                    audience="店務與採購核對逐項退倉建議",
                    scope_text=_nd_scope,
                )
                st.dataframe(_filtered_raw.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 SKU 精簡 Review_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 SKU 精簡 Review 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "NDRF 月份對比" and st.session_state.ndrf_comp_processed:
            comparison_by_shop = st.session_state.ndrf_comp_comparison_by_shop
            adj_sst_pivot = st.session_state.ndrf_comp_adj_sst_pivot
            mch2_pivot = st.session_state.ndrf_comp_mch2_pivot
            raw_df = st.session_state.ndrf_comp_raw_df
            excel_data = st.session_state.ndrf_comp_excel_data

            st.markdown('<div class="section-banner"><h3>📊 NDRF 月份對比分析摘要</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="NDRF 月份對比",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["對比指標：Carry / RF / ND With Stock"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 NDRF 月份對比", "dl_top_ndrf")

            _total_row = comparison_by_shop[comparison_by_shop["Site Code"] == "總計"]
            tr = _total_row.iloc[0] if not _total_row.empty else None

            _cols = list(comparison_by_shop.columns)
            _carry_cols = [c for c in _cols if c.startswith("Carry (")]
            _rf_cols = [c for c in _cols if c.startswith("RF (")]
            _nd_cols = [c for c in _cols if c.startswith("ND With Stock (")]

            shop_count = len(comparison_by_shop[comparison_by_shop["Site Code"] != "總計"])
            total_carry_a = int(tr[_carry_cols[0]]) if tr is not None and _carry_cols else 0
            total_carry_b = int(tr[_carry_cols[1]]) if tr is not None and len(_carry_cols) > 1 else 0
            total_rf_a = int(tr[_rf_cols[0]]) if tr is not None and _rf_cols else 0
            total_rf_b = int(tr[_rf_cols[1]]) if tr is not None and len(_rf_cols) > 1 else 0
            total_nd_a = int(tr[_nd_cols[0]]) if tr is not None and _nd_cols else 0
            total_nd_b = int(tr[_nd_cols[1]]) if tr is not None and len(_nd_cols) > 1 else 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">影響店舖數</div>
                    <div class="metric-value" style="color: #059669;">{shop_count:,}</div>
                    <div class="metric-desc">個店舖含有 Carry SKU</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                _dc = total_carry_b - total_carry_a
                _sc = "+" if _dc >= 0 else ""
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">Carry SKU 變化</div>
                    <div class="metric-value" style="color: #0284c7;">{total_carry_a:,} → {total_carry_b:,}</div>
                    <div class="metric-desc" style="color: {'#ef4444' if _dc > 0 else '#10b981'};">變化: {_sc}{_dc:,}</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                _dc = total_rf_b - total_rf_a
                _sc = "+" if _dc >= 0 else ""
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">RF SKU 變化</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_rf_a:,} → {total_rf_b:,}</div>
                    <div class="metric-desc" style="color: {'#ef4444' if _dc > 0 else '#10b981'};">變化: {_sc}{_dc:,}</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                _dc = total_nd_b - total_nd_a
                _sc = "+" if _dc >= 0 else ""
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">ND With Stock 變化</div>
                    <div class="metric-value" style="color: #d97706;">{total_nd_a:,} → {total_nd_b:,}</div>
                    <div class="metric-desc" style="color: {'#ef4444' if _dc > 0 else '#10b981'};">變化: {_sc}{_dc:,}</div>
                </div>
                """, unsafe_allow_html=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            st.markdown("#### 店舖級月份對比總覽")
            st.dataframe(comparison_by_shop, width='stretch', hide_index=True)

            tab1, tab2, tab3, tab4 = st.tabs(["⭐ 月份對比 (By Shop)", "Adj. SST 樞紐對比", "Adj. MCH1 樞紐對比", "📄 RAW (前50筆)"])
            with tab1:
                render_table_guide_card(
                    "各店舖兩月份 Carry／RF／ND 對比",
                    sheet_name="月份對比 (By Shop)",
                    granularity="每行 ＝ 1 間店舖（含總計列）",
                    audience="區經理與營運檢視店舖 SKU 增減",
                    scope_text=f"共 {len(comparison_by_shop):,} 列",
                )
                st.dataframe(comparison_by_shop, width='stretch', hide_index=True)
            with tab2:
                render_table_guide_card(
                    "Adj. SST 樞紐月份對比",
                    sheet_name="Adj. SST 樞紐對比",
                    granularity="每行 ＝ 1 間店舖（跨兩月份各 Adj. SST 欄並列）",
                    audience="營運／採購檢視 Private Label 與品牌結構變化",
                    scope_text=f"共 {len(adj_sst_pivot):,} 列" if adj_sst_pivot is not None else "無資料",
                )
                if adj_sst_pivot is not None and not adj_sst_pivot.empty:
                    st.dataframe(adj_sst_pivot, width='stretch', hide_index=True)
                else:
                    st.info("無 Adj. SST 樞紐資料")
            with tab3:
                render_table_guide_card(
                    "Adj. MCH1 樞紐月份對比",
                    sheet_name="Adj. MCH1 樞紐對比",
                    granularity="每行 ＝ 1 間店舖（跨兩月份各品類並列）",
                    audience="品類主管檢視各大類 Carry 變化",
                    scope_text=f"共 {len(mch2_pivot):,} 列" if mch2_pivot is not None else "無資料",
                )
                if mch2_pivot is not None and not mch2_pivot.empty:
                    st.dataframe(mch2_pivot, width='stretch', hide_index=True)
                else:
                    st.info("無 Adj. MCH1 樞紐資料")
            with tab4:
                render_table_guide_card(
                    "RAW 清理後原始明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 個月份 × 1 間店舖 × 1 個 SKU",
                    audience="進階核對與樞紐分析",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel）",
                )
                st.dataframe(raw_df.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 NDRF 月份對比_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 NDRF 月份對比分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "Carry SKU Review" and st.session_state.carry_processed:
            summary_left = st.session_state.carry_summary_left
            summary_right = st.session_state.carry_summary_right
            dashboard_df = st.session_state.carry_dashboard_df
            raw_df = st.session_state.carry_raw_df
            excel_data = st.session_state.carry_excel_data

            st.markdown('<div class="section-banner"><h3>📈 Carry SKU 分析摘要 (Carry SKU Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="Carry SKU Review",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["口徑：已自動排除 ND 且 0 庫存誤差列"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 Carry SKU Review", "dl_top_carry")

            _total_row = dashboard_df[dashboard_df["Site Code"] == "總計"]
            if not _total_row.empty:
                tr = _total_row.iloc[0]
            else:
                tr = None

            shop_count = len(dashboard_df[dashboard_df["Site Code"] != "總計"])
            total_sku = int(tr["SKU 總數"]) if tr is not None else 0
            total_rf = int(tr["RF SKU 總數"]) if tr is not None else 0
            total_nd = int(tr["ND SKU 總數"]) if tr is not None else 0
            total_p90d0 = int(tr["P90D 0 Sales SKU 總數"]) if tr is not None else 0
            total_stock_val = tr["SKU Stock Value (CM)"] if tr is not None else 0
            total_p90d0_stock_val = tr["P90D 0 Sales Stock Value (CM)"] if tr is not None else 0
            total_suggested_nd = int(tr.get("建議ND SKU 總數", 0)) if tr is not None else 0
            total_suggested_nd_stock_val = tr.get("建議ND Stock Value (CM)", 0) if tr is not None else 0
            total_suggested_nd_stock_qty = tr.get("建議ND Shop Stock Qty (CM)", 0) if tr is not None else 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">影響店舖數</div>
                    <div class="metric-value" style="color: #dc2626;">{shop_count:,}</div>
                    <div class="metric-desc">個店舖含有 Carry SKU</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">Carry SKU 總數</div>
                    <div class="metric-value" style="color: #0284c7;">{total_sku:,}</div>
                    <div class="metric-desc">所有店舖 Carry SKU 總列數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">RF SKU 總數</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_rf:,}</div>
                    <div class="metric-desc">RP Type 為 RF 的 Carry SKU</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">ND SKU 總數</div>
                    <div class="metric-value" style="color: #059669;">{total_nd:,}</div>
                    <div class="metric-desc">RP Type 為 ND 的 Carry SKU</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3 = st.columns(3)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">P90D 0 Sales SKU 總數</div>
                    <div class="metric-value" style="color: #d97706;">{total_p90d0:,}</div>
                    <div class="metric-desc">「過去 90 天內零銷售」之 SKU 行數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #be185d;">
                    <div class="metric-title">SKU Stock Value (CM)</div>
                    <div class="metric-value" style="color: #be185d;">{total_stock_val:,.0f}</div>
                    <div class="metric-desc">所有 Carry SKU 庫存金額總和</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">P90D 0 Sales Stock Value (CM)</div>
                    <div class="metric-value" style="color: #0891b2;">{total_p90d0_stock_val:,.0f}</div>
                    <div class="metric-desc">P90D 0 Sales SKU 的庫存金額總和</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r3_col1, r3_col2, r3_col3 = st.columns(3)
            with r3_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">建議ND SKU 總數</div>
                    <div class="metric-value" style="color: #059669;">{total_suggested_nd:,}</div>
                    <div class="metric-desc">建議轉 ND 的 SKU 行數 (RF + P90D 0 Sales)</div>
                </div>
                """, unsafe_allow_html=True)
            with r3_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #ea580c;">
                    <div class="metric-title">建議ND Stock Value (CM)</div>
                    <div class="metric-value" style="color: #ea580c;">{total_suggested_nd_stock_val:,.0f}</div>
                    <div class="metric-desc">建議轉 ND 的 SKU 庫存金額總和</div>
                </div>
                """, unsafe_allow_html=True)
            with r3_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">建議ND Shop Stock Qty (CM)</div>
                    <div class="metric-value" style="color: #0891b2;">{total_suggested_nd_stock_qty:,.0f}</div>
                    <div class="metric-desc">建議轉 ND 的 SKU 庫存數量總和</div>
                </div>
                """, unsafe_allow_html=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            st.markdown("#### 各店舖 Carry SKU 指標總覽")
            st.dataframe(dashboard_df, width='stretch', hide_index=True)

            tab1, tab2 = st.tabs(["⭐ Summary 樞紐表預覽", "📄 RAW 明細（前 50 筆）"])
            with tab1:
                render_table_guide_card(
                    "雙區塊 Carry SKU 樞紐（左：Adj. MCH1 ／ 右：Adj. SST）",
                    sheet_name="Summary",
                    granularity="每行 ＝ 1 間店舖（交叉統計各分類 Carry SKU 數）",
                    audience="管理層與區經理檢視各店品類寬度",
                    scope_text=f"共 {len(summary_left):,} 列",
                )
                st.markdown("#### 左區塊 (Site Code × Adj. MCH1)")
                st.dataframe(summary_left, width='stretch', hide_index=True)
                st.markdown("#### 右區塊 (Site Code × Adj. SST)")
                st.dataframe(summary_right, width='stretch', hide_index=True)
            with tab2:
                render_table_guide_card(
                    "RAW 有效 Carry SKU 明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個有效 Carry SKU",
                    audience="明細核對",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel）",
                )
                st.dataframe(raw_df.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Carry SKU Review_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Carry SKU 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "Past 90 Days 0 Sales" and st.session_state.p90ds_processed:
            summary_df = st.session_state.p90ds_summary_df
            raw_df = st.session_state.p90ds_raw_df
            excel_data = st.session_state.p90ds_excel_data

            st.markdown('<div class="section-banner"><h3>📉 Past 90 Days 0 Sales 分析摘要</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="Past 90 Days 0 Sales",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["嚴格條件：四期銷量 ≤ 0 且 LM/CM 皆有貨", "精簡 23 欄輸出"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 Past 90 Days 0 Sales", "dl_top_p90d")

            _total_row = summary_df[summary_df["Site Code"] == "總計"] if summary_df is not None and not summary_df.empty else None
            if _total_row is not None and not _total_row.empty:
                _tr = _total_row.iloc[0]
                total_skus = int(_tr.get("Past 90 Days 0 Sales SKU 數量", 0))
                total_stock_lm = float(_tr.get("Shop Stock Qty (LM) 總數", 0))
                total_stock_cm = float(_tr.get("Shop Stock Qty (CM) 總數", 0))
            else:
                total_skus = int(raw_df["SKU"].dropna().nunique()) if raw_df is not None and not raw_df.empty else 0
                total_stock_lm = 0.0
                total_stock_cm = 0.0
            total_rows = len(raw_df) if raw_df is not None else 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">符合行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_rows:,}</div>
                    <div class="metric-desc">Sold Qty 三期(M-2/M-1/MTD)皆≤0 且庫存LM/CM>0</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">SKU 數（已刪除重複）</div>
                    <div class="metric-value" style="color: #d97706;">{total_skus:,}</div>
                    <div class="metric-desc">符合條件的 SKU 總數（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">店舖庫存 (LM)</div>
                    <div class="metric-value" style="color: #0284c7;">{total_stock_lm:,.0f}</div>
                    <div class="metric-desc">Shop Stock Qty (LM) 總數</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">店舖庫存 (CM)</div>
                    <div class="metric-value" style="color: #059669;">{total_stock_cm:,.0f}</div>
                    <div class="metric-desc">Shop Stock Qty (CM) 總數</div>
                </div>
                """, unsafe_allow_html=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_shop, tab_raw = st.tabs(["⭐ Summary by Shop", "📄 RAW（23 欄明細）"])
            with tab_raw:
                render_table_guide_card(
                    "精簡 23 欄零銷售明細",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個四期零銷售 SKU",
                    audience="採購／店務逐列查核",
                    scope_text=f"預覽前 50 筆／共 {len(raw_df):,} 筆（完整見 Excel）" if raw_df is not None else "無資料",
                )
                if raw_df is not None and not raw_df.empty:
                    st.dataframe(raw_df.head(50).rename(columns=_display_safety_header), width='stretch')
                else:
                    st.info("無符合資料")
            with tab_shop:
                render_table_guide_card(
                    "各店舖 Past 90 Days 0 Sales 彙總",
                    sheet_name="Summary by Shop",
                    granularity="每行 ＝ 1 間店舖總計",
                    audience="區經理掌握各店滯銷件數",
                    scope_text=f"共 {len(summary_df):,} 列" if summary_df is not None else "無資料",
                )
                if summary_df is not None and not summary_df.empty:
                    st.dataframe(summary_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Past 90 Days 0 Sales_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Past 90 Days 0 Sales 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "P90D 0 Sales Review(Shop回覆)" and st.session_state.op90d_processed:
            raw_df = st.session_state.op90d_raw_df
            by_shop_df = st.session_state.op90d_by_shop
            top10_df = st.session_state.op90d_top10
            by_nature_df = st.session_state.op90d_by_nature
            by_om_df = st.session_state.op90d_by_om
            by_sku_df = st.session_state.get("op90d_by_sku")
            _by_sku_cols = getattr(by_sku_df, "columns", [])
            if (by_sku_df is None or "店舖總數 (分母)" not in _by_sku_cols) and raw_df is not None and not raw_df.empty:
                try:
                    by_sku_df = _build_op90d_by_sku(raw_df)
                except Exception:
                    by_sku_df = None
            top_no_sales_df = st.session_state.get("op90d_top_no_sales_sku")
            _top_ns_cols = getattr(top_no_sales_df, "columns", [])
            if (top_no_sales_df is None or "無銷售店舖數" not in _top_ns_cols) and by_sku_df is not None and not by_sku_df.empty:
                try:
                    top_no_sales_df = _build_op90d_top_no_sales_sku(by_sku=by_sku_df)
                except Exception:
                    top_no_sales_df = None
            by_buyer_df = st.session_state.get("op90d_by_buyer")
            if by_buyer_df is None and raw_df is not None and not raw_df.empty:
                try:
                    by_buyer_df = _build_op90d_by_buyer(raw_df)
                except Exception:
                    by_buyer_df = None
            blocked_by_sku_df = st.session_state.get("op90d_blocked_by_sku")
            excel_data = st.session_state.op90d_excel_data

            st.markdown('<div class="section-banner"><h3>📦 P90D 0 Sales 分析摘要</h3></div>', unsafe_allow_html=True)
            _op90d_bd_lbl_bar = {"makeup": "MAKE UP 分類", "item_class": "Item Class", "mch1": "Adj. MCH1",
                                 "makeup_item": "MAKE UP × Item Class", "makeup_mch1": "MAKE UP × Adj. MCH1"}.get(
                st.session_state.get("op90d_breakdown_value", "makeup"), "MAKE UP 分類")
            render_result_context_bar(
                mode_name="P90D 0 Sales Review(Shop回覆)",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"分類維度：{_op90d_bd_lbl_bar}",
                    "Top 10：含 MAKE UP" if st.session_state.get("op90d_include_makeup", False) else "Top 10：只限 Non-MAKE UP",
                    "不含 Value 金額欄",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 P90D 0 Sales Review(Shop回覆)", "dl_top_op90d")

            total_rows = len(raw_df) if raw_df is not None else 0
            if raw_df is not None and not raw_df.empty:
                total_skus = int(raw_df["SKU"].dropna().astype(str).nunique())
                mk_mask = raw_df.get("MAKE UP 分類", pd.Series("", index=raw_df.index)).astype(str) == "MAKE UP"
                mk_rows = int(mk_mask.sum())
                mk_skus = int(raw_df.loc[mk_mask, "SKU"].dropna().astype(str).nunique()) if mk_rows else 0
                nm_rows = int(total_rows - mk_rows)
                nm_skus = int(raw_df.loc[~mk_mask, "SKU"].dropna().astype(str).nunique()) if nm_rows else 0
                total_shops = int(raw_df["Site Code"].fillna("").astype(str).str.strip().replace("", pd.NA).dropna().nunique())
            else:
                total_skus = 0
                mk_rows = 0
                mk_skus = 0
                nm_rows = 0
                nm_skus = 0
                total_shops = 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">P90D 0 Sales 行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_rows:,}</div>
                    <div class="metric-desc">P90D 0 Sales 狀態且 Shop Stock Qty (LM)／(CM) 大於 0 的列數（LLM 欄存在時另須 (LLM) 大於 0）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">P90D 0 Sales SKU 數</div>
                    <div class="metric-value" style="color: #d97706;">{total_skus:,}</div>
                    <div class="metric-desc">符合條件的 SKU 總數（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">MAKE UP 行數／SKU 數</div>
                    <div class="metric-value" style="color: #0284c7;">{mk_rows:,}</div>
                    <div class="metric-desc">其中 MAKE UP SKU {mk_skus:,} 個（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">Non-MAKE UP 行數／SKU 數</div>
                    <div class="metric-value" style="color: #059669;">{nm_rows:,}</div>
                    <div class="metric-desc">其中 Non-MAKE UP SKU {nm_skus:,} 個（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">涉及店舖數</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_shops:,}</div>
                    <div class="metric-desc">有 P90D 0 Sales SKU 的店舖數目</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">店舖回覆列數</div>
                    <div class="metric-value" style="color: #0891b2;">{len(top10_df) if top10_df is not None else 0:,}</div>
                    <div class="metric-desc">各店舖最高庫存 Top 10 合計列數</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                _top_ns = top_no_sales_df.iloc[0] if top_no_sales_df is not None and not top_no_sales_df.empty else None
                if _top_ns is not None:
                    _top_ns_count = int(_top_ns.get("無銷售店舖數")) if pd.notna(_top_ns.get("無銷售店舖數")) else 0
                    _top_ns_denom = int(_top_ns.get("店舖總數 (分母)")) if pd.notna(_top_ns.get("店舖總數 (分母)")) else 0
                    _top_ns_pct = _top_ns.get("無銷售店舖佔比")
                    _top_ns_pct_txt = f"{float(_top_ns_pct):.1%}" if pd.notna(_top_ns_pct) else "—"
                    _top_ns_value = f"{_top_ns_count:,} / {_top_ns_denom:,}" if _top_ns_denom > 0 else f"{_top_ns_count:,}"
                    _top_ns_desc = f"SKU {_top_ns.get('SKU', '')}（{_top_ns_pct_txt}）"
                else:
                    _top_ns_value = "—"
                    _top_ns_desc = "無符合資料"
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #ea580c;">
                    <div class="metric-title">最多店舖無銷售 SKU</div>
                    <div class="metric-value" style="color: #ea580c;">{_top_ns_value}</div>
                    <div class="metric-desc">{_top_ns_desc}</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col4:
                _blk_total = None
                if blocked_by_sku_df is not None and not blocked_by_sku_df.empty:
                    _blk_total_rows = blocked_by_sku_df[
                        blocked_by_sku_df["SKU"].astype(str).str.strip() == "總計"
                    ]
                    if not _blk_total_rows.empty:
                        _blk_total = _blk_total_rows.iloc[0]
                    _blk_skus = len(blocked_by_sku_df) - (0 if _blk_total is None else 1)
                else:
                    _blk_skus = 0
                if _blk_total is not None:
                    _blk_qty_val = _blk_total.get("Shop Blocked Qty (CM) 總數")
                    _blk_shops_val = _blk_total.get("出現店舖數")
                    _blk_qty = int(_blk_qty_val) if pd.notna(_blk_qty_val) else 0
                    _blk_shops = int(_blk_shops_val) if pd.notna(_blk_shops_val) else 0
                    _blk_value = f"{_blk_qty:,}"
                    _blk_desc = f"{_blk_skus:,} 個 SKU／{_blk_shops:,} 間店舖已安排退貨"
                else:
                    _blk_value = "—"
                    _blk_desc = "來源檔無「Shop Blocked Qty (CM)」或全部為 0"
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0d9488;">
                    <div class="metric-title">待退件數（Blocked）</div>
                    <div class="metric-value" style="color: #0d9488;">{_blk_value}</div>
                    <div class="metric-desc">{_blk_desc}</div>
                </div>
                """, unsafe_allow_html=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_shop, tab_top, tab_sku, tab_block, tab_buyer, tab_nature, tab_om = st.tabs(["⭐ By Shop（店舖統計）", "📝 店舖 Top 10 SKU 回覆", "🏆 最多店舖無銷售 SKU", "🚫 Block 數統計", "👤 By Buyer", "🏬 By Nature", "🗺️ By OM"])
            _op90d_bd_name = {"makeup": "MAKE UP 分類", "item_class": "Item Class", "mch1": "Adj. MCH1",
                              "makeup_item": "MAKE UP × Item Class", "makeup_mch1": "MAKE UP × Adj. MCH1"}.get(
                st.session_state.get("op90d_breakdown_value", "makeup"), "MAKE UP 分類")
            with tab_shop:
                render_table_guide_card(
                    f"各店舖 P90D 0 Sales SKU 統計（{_op90d_bd_name}）",
                    sheet_name="By Shop",
                    granularity="每行 ＝ 1 間店舖（SKU 數已刪除重複）",
                    audience="區經理／管理層比較各店坐貨規模",
                    scope_text=f"共 {len(by_shop_df):,} 列" if by_shop_df is not None else "無資料",
                )
                if by_shop_df is not None and not by_shop_df.empty:
                    st.dataframe(by_shop_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_top:
                _t10_mk_txt = "包括 MAKE UP" if st.session_state.get("op90d_include_makeup", False) else "只限 Non-MAKE UP"
                render_table_guide_card(
                    f"各店舖最高庫存 Top 10 回覆表（{_t10_mk_txt}）",
                    sheet_name="店舖90日零銷售Top 10 SKU回覆",
                    granularity="每行 ＝ 1 間店舖 × 1 個 Top 10 滯銷 SKU（附空白店舖回覆欄）",
                    audience="發送給前線店舖填寫跟進回覆",
                    scope_text=f"預覽前 100 筆／共 {len(top10_df):,} 筆（完整見 Excel）" if top10_df is not None else "無資料",
                )
                if top10_df is not None and not top10_df.empty:
                    st.dataframe(top10_df.head(100).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_nature:
                st.markdown(f"#### Shop Nature 分佈（{_op90d_bd_name}）")
                if by_nature_df is not None and not by_nature_df.empty:
                    st.dataframe(by_nature_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_om:
                st.markdown(f"#### OM 分佈（{_op90d_bd_name}）")
                if by_om_df is not None and not by_om_df.empty:
                    st.dataframe(by_om_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_sku:
                st.markdown("#### 最多店舖無銷售的 SKU（按無銷售店舖數由大至小排序）")
                st.caption(
                    "無銷售店舖數＝該 SKU 在多少間店舖出現 P90D 0 Sales（且 Shop Stock Qty (LM)／(CM) 大於 0；LLM 欄存在時另須 (LLM) 大於 0）；"
                    "分母＝本次上載資料經 Shop Nature 篩選後的店舖總數；"
                    "無銷售店舖佔比＝無銷售店舖數 ÷ 店舖總數。"
                )
                if top_no_sales_df is not None and not top_no_sales_df.empty:
                    _top_ns_display = top_no_sales_df.copy()
                    _top_ns_display["無銷售店舖佔比"] = (
                        pd.to_numeric(_top_ns_display["無銷售店舖佔比"], errors="coerce") * 100
                    ).round(1)
                    st.dataframe(
                        _top_ns_display, width='stretch', hide_index=True,
                        column_config={
                            "無銷售店舖佔比": st.column_config.NumberColumn(
                                "無銷售店舖佔比", format="%.1f%%"
                            ),
                        },
                    )
                    st.caption(
                        f"顯示前 {len(_top_ns_display):,} 個 SKU；完整清單見下方「By SKU 完整清單（預覽）」或 Excel 報表的「By SKU」工作表。"
                    )
                    with st.expander("查看 By SKU 完整清單（預覽）", expanded=False):
                        if by_sku_df is not None and not by_sku_df.empty:
                            _by_sku_display = by_sku_df.head(500).copy()
                            _by_sku_display["無銷售店舖佔比"] = (
                                pd.to_numeric(_by_sku_display["無銷售店舖佔比"], errors="coerce") * 100
                            ).round(1)
                            st.dataframe(
                                _by_sku_display, width='stretch', hide_index=True,
                                column_config={
                                    "無銷售店舖佔比": st.column_config.NumberColumn(
                                        "無銷售店舖佔比", format="%.1f%%"
                                    ),
                                },
                            )
                            if len(by_sku_df) > 500:
                                st.caption(
                                    f"僅預覽前 500 筆；完整 {len(by_sku_df):,} 筆請見下載 Excel 的「By SKU」工作表。"
                                )
                        else:
                            st.info("無符合資料")
                else:
                    st.info("無符合資料")
            with tab_block:
                st.markdown("#### 待退件數（Shop Blocked Qty (CM)）— 按 SKU 彙總")
                st.caption(
                    "只計 Shop Stock Status 為 P90D 0 Sales 且「Shop Blocked Qty (CM)」大於 0 的列；"
                    "包括待退後 Shop Stock Qty (CM) 為 0（全數待退）而被主表剔除的列。"
                    "「待退後 Shop Stock Qty (CM) 總數」為扣走待退件數後的剩餘庫存；"
                    "「全數待退店舖數」為待退後剩餘為 0 的店舖數。"
                )
                if blocked_by_sku_df is not None and not blocked_by_sku_df.empty:
                    st.dataframe(blocked_by_sku_df, width='stretch', hide_index=True)
                    st.caption(
                        f"共 {len(blocked_by_sku_df) - 1:,} 個 SKU；完整資料見下載 Excel 的「Block 數統計」工作表。"
                    )
                else:
                    st.info(
                        "無待退資料：來源檔沒有「Shop Blocked Qty (CM)」欄，或沒有 P90D 0 Sales 而待退件數大於 0 的列。"
                    )
            with tab_buyer:
                st.markdown("#### 各 Buyer 出現 P90D 0 Sales 的店舖數（按出現店舖數由大至小排序）")
                if by_buyer_df is not None and not by_buyer_df.empty:
                    st.dataframe(by_buyer_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 P90D 0 Sales Review(Shop回覆)_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 P90D 0 Sales 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "P90D 0 Sales Review(個別店舖)" and st.session_state.op90ds_processed:
            raw_df = st.session_state.op90ds_raw_df
            by_shop_df = st.session_state.op90ds_by_shop
            top10_df = st.session_state.op90ds_top10
            by_nature_df = st.session_state.op90ds_by_nature
            by_om_df = st.session_state.op90ds_by_om
            by_sku_df = st.session_state.get("op90ds_by_sku")
            if by_sku_df is None and raw_df is not None and not raw_df.empty:
                try:
                    by_sku_df = _build_op90d_by_sku(raw_df)
                except Exception:
                    by_sku_df = None
            by_buyer_df = st.session_state.get("op90ds_by_buyer")
            if by_buyer_df is None and raw_df is not None and not raw_df.empty:
                try:
                    by_buyer_df = _build_op90d_by_buyer(raw_df)
                except Exception:
                    by_buyer_df = None
            excel_data = st.session_state.op90ds_excel_data

            st.markdown('<div class="section-banner"><h3>📦 P90D 0 Sales 分析摘要（個別店舖）</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name="P90D 0 Sales Review(個別店舖)",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=["全數輸出（含 MAKE UP，不設 Top 10 上限）", "固定 MAKE UP 分類"],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 P90D 0 Sales Review(個別店舖)", "dl_top_op90ds")

            total_rows = len(raw_df) if raw_df is not None else 0
            if raw_df is not None and not raw_df.empty:
                total_skus = int(raw_df["SKU"].dropna().astype(str).nunique())
                mk_mask = raw_df.get("MAKE UP 分類", pd.Series("", index=raw_df.index)).astype(str) == "MAKE UP"
                mk_rows = int(mk_mask.sum())
                mk_skus = int(raw_df.loc[mk_mask, "SKU"].dropna().astype(str).nunique()) if mk_rows else 0
                nm_rows = int(total_rows - mk_rows)
                nm_skus = int(raw_df.loc[~mk_mask, "SKU"].dropna().astype(str).nunique()) if nm_rows else 0
                total_shops = int(raw_df["Site Code"].fillna("").astype(str).str.strip().replace("", pd.NA).dropna().nunique())
            else:
                total_skus = 0
                mk_rows = 0
                mk_skus = 0
                nm_rows = 0
                nm_skus = 0
                total_shops = 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">P90D 0 Sales 行數</div>
                    <div class="metric-value" style="color: #dc2626;">{total_rows:,}</div>
                    <div class="metric-desc">P90D 0 Sales 狀態且 Shop Stock Qty (LM)／(CM) 大於 0 的列數（LLM 欄存在時另須 (LLM) 大於 0）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">P90D 0 Sales SKU 數</div>
                    <div class="metric-value" style="color: #d97706;">{total_skus:,}</div>
                    <div class="metric-desc">符合條件的 SKU 總數（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">MAKE UP 行數／SKU 數</div>
                    <div class="metric-value" style="color: #0284c7;">{mk_rows:,}</div>
                    <div class="metric-desc">其中 MAKE UP SKU {mk_skus:,} 個（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">Non-MAKE UP 行數／SKU 數</div>
                    <div class="metric-value" style="color: #059669;">{nm_rows:,}</div>
                    <div class="metric-desc">其中 Non-MAKE UP SKU {nm_skus:,} 個（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2 = st.columns(2)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">涉及店舖數</div>
                    <div class="metric-value" style="color: #7c3aed;">{total_shops:,}</div>
                    <div class="metric-desc">有 P90D 0 Sales SKU 的店舖數目</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">ALL SKU 列數</div>
                    <div class="metric-value" style="color: #0891b2;">{len(top10_df) if top10_df is not None else 0:,}</div>
                    <div class="metric-desc">各店舖全部 SKU 合計列數（包括全部 SKU）</div>
                </div>
                """, unsafe_allow_html=True)

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_shop, tab_top, tab_sku, tab_buyer, tab_nature, tab_om = st.tabs(["🏪 By Shop（店舖統計）", "📝 店舖90日零銷售ALL SKU", "🔢 By SKU（出現店舖數）", "👤 By Buyer（出現店舖數）", "🏬 By Nature", "🗺️ By OM"])
            with tab_shop:
                st.markdown("#### 各店舖 P90D 0 Sales SKU 統計（MAKE UP 分類）")
                if by_shop_df is not None and not by_shop_df.empty:
                    st.dataframe(by_shop_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_top:
                st.markdown("#### 各店舖全部 SKU（按 Shop Stock Qty (CM) 由大至小排序，包括全部 SKU，供店舖查閱）")
                if top10_df is not None and not top10_df.empty:
                    st.dataframe(top10_df.head(100).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption(f"僅顯示前 100 筆，完整 {len(top10_df):,} 筆資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")
            with tab_nature:
                st.markdown("#### Shop Nature 分佈（MAKE UP 分類）")
                if by_nature_df is not None and not by_nature_df.empty:
                    st.dataframe(by_nature_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_om:
                st.markdown("#### OM 分佈（MAKE UP 分類）")
                if by_om_df is not None and not by_om_df.empty:
                    st.dataframe(by_om_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")
            with tab_sku:
                st.markdown("#### 各 SKU 出現 P90D 0 Sales 的店舖數（按出現店舖數由大至小排序）")
                if by_sku_df is not None and not by_sku_df.empty:
                    st.dataframe(by_sku_df.head(200), width='stretch', hide_index=True)
                    st.caption(f"僅顯示前 200 筆，完整 {len(by_sku_df):,} 筆資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")
            with tab_buyer:
                st.markdown("#### 各 Buyer 出現 P90D 0 Sales 的店舖數（按出現店舖數由大至小排序）")
                if by_buyer_df is not None and not by_buyer_df.empty:
                    st.dataframe(by_buyer_df, width='stretch', hide_index=True)
                else:
                    st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 P90D 0 Sales Review(個別店舖)_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 P90D 0 Sales 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == _OP90DT_MODE and st.session_state.op90dt_processed:
            _render_transfer_results(_OP90DT_MODE)

        if mode == _NDTR_MODE and st.session_state.ndtr_processed:
            _render_transfer_results(_NDTR_MODE)

        if mode == _NDCLR_MODE and st.session_state.ndclr_processed:
            _render_transfer_results(_NDCLR_MODE)
        if mode == _FCLR_MODE and st.session_state.fclr_processed:
            _render_transfer_results(_FCLR_MODE)

        if mode == _SMART_TR_MODE and st.session_state.smarttr_processed:
            _sb = st.session_state.smarttr_bundle or {}
            _sst = _sb.get("stats") or {}
            _sexcel = st.session_state.smarttr_excel_data
            _swarns = st.session_state.smarttr_warnings or []

            st.markdown('<div class="section-banner"><h3>✨ 智能情景調撥分析摘要（同 OM vs 跨 OM 同 OM 優先對比）</h3></div>', unsafe_allow_html=True)
            render_result_context_bar(
                mode_name=_SMART_TR_MODE,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"運行方式：{smart_run_mode_label(_sst.get('run_mode'))}",
                    f"D001 門檻：> {int(_sst.get('d001_threshold', 0)):,} 件有貨",
                    f"情景分佈：S1({int(_sst.get('s1_skus', 0)):,}) · S2({int(_sst.get('s2_skus', 0)):,}) · S3({int(_sst.get('s3_skus', 0)):,}) · S4({int(_sst.get('s4_skus', 0)):,})",
                    (
                        (f"轉出上限：每 SKU 最多 {int(_sst['max_receive_sites_per_source'])} 間" if _sst.get("max_receive_sites_per_source") else "轉出上限：不限")
                        + (" · 多 SKU 併箱" if _sst.get("consolidate_multi_sku_pairs", True) else "")
                    ),
                    (
                        "已開啟澳門→香港" + ("（指定 SKU）" if _sst.get("macau_to_hk_skus") else "（全部 SKU）")
                        if _sst.get("allow_macau_to_hk") else "澳門 HD／Windy 不跨港"
                    ),
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(_sexcel, "I14 智能情景調撥", "dl_top_smarttr")
            if _swarns:
                with st.expander(f"⚠️ 執行提示與警告（{len(_swarns)} 項）", expanded=False):
                    for _w in _swarns:
                        st.warning(_w)
            _ai_st = _sst.get("ai") or {}
            if _sst.get("allow_macau_to_hk"):
                _m2h_qty = int(_sst.get("macau_to_hk_qty", 0))
                _m2h_lines = int(_sst.get("macau_to_hk_lines", 0))
                _macau_src_qty = int(_sst.get("macau_source_qty", 0))
                _m2h_scope = (
                    f"只限指定 {len(_sst.get('macau_to_hk_skus') or [])} 個 SKU"
                    if _sst.get("macau_to_hk_skus") else "全部 SKU"
                )
                if _m2h_qty > 0:
                    st.success(
                        f"🌉 **已開啟「允許澳門調貨至香港」（{_m2h_scope}）**：本次共有 **{_m2h_lines:,} 筆、{_m2h_qty:,} 件**"
                        "由澳門 HD／Windy 調往香港 HA／HB／HC 店舖（可在轉貨單以轉出／接收 Site Code 篩選核對）。"
                    )
                else:
                    st.info(
                        f"🌉 **已開啟「允許澳門調貨至香港」（{_m2h_scope}），但本次沒有澳門→香港配對。**"
                        f"澳門來源可轉出（已計入情景規則）**{_macau_src_qty:,} 件**，"
                        "但香港接收店在本次情景下沒有未滿足需求（已由同 OM／其他店補足，或已計入在途 PO 與均衡水位），"
                        "所以無須由澳門調回香港。如要針對指定 SKU 試算，請在 SKU 名單只填該批 SKU 並改用其他情景／調低均衡水位再試。"
                    )
            if _ai_st.get("enabled"):
                _ai_usd = float(_ai_st.get("estimated_cost_usd", 0.0))
                _ai_hkd = _ai_usd * 7.8
                _ai_eval_n = int(_ai_st.get("evaluated_skus", 0))
                _ai_zero_reason = ""
                if _ai_eval_n == 0:
                    if int(_sst.get("s2_skus", 0)) == 0 and int(_sst.get("s3_skus", 0)) == 0 and int(_sst.get("s4_skus", 0)) == 0:
                        _ai_zero_reason = (
                            f"\n\nℹ️ **為何評分 0 個 SKU？** 本次檔案全部 {int(_sst.get('total_skus', 0)):,} 個 SKU 的 "
                            f"`D001 Net Stock` 均高於門檻（{int(_sst.get('d001_threshold', 0)):,} 件），全數進入「情景 1（D001 有貨）」；"
                            "AI 僅針對 D001 無貨 SKU 判定平均或集中策略，故本次自動略過以節省額度。"
                            "（如需對低倉存 SKU 啟用 AI，可於上方調高「D001 剩幾件以下當無貨」。）"
                        )
                    elif int(_ai_st.get("failed_skus", 0)) > 0:
                        _ai_zero_reason = "\n\n⚠️ 本次 AI 呼叫失敗（詳見上方警告），已自動降級沿用本機規則。"
                st.info(
                    f"🤖 **OpenRouter AI Decision Model 已啟用**｜首選：`{_ai_st.get('requested_model', '')}`"
                    + (f"（⚠️ 已觸發自動備援：`{_ai_st.get('fallback_model', '')}`）" if _ai_st.get("fallback_triggered") else "")
                    + f"｜已評分 **{_ai_eval_n:,}** SKU（高信心採納 **{int(_ai_st.get('applied_skus', 0)):,}**・低信心待覆核 **{int(_ai_st.get('low_confidence_skus', 0)):,}**）"
                    + f"｜Input Tokens：`{int(_ai_st.get('total_prompt_tokens', 0)):,}`（估算 **USD {_ai_usd:.4f} / HKD {_ai_hkd:.2f}**）"
                    + _ai_zero_reason
                )

            def _scard(title, val, desc, color):
                _c_hex = harmonize_metric_color(color)
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: {_c_hex};">
                    <div class="metric-title">{title}</div>
                    <div class="metric-value" style="color: {_c_hex};">{val}</div>
                    <div class="metric-desc">{desc}</div>
                </div>
                """, unsafe_allow_html=True)

            _r1 = st.columns(4)
            with _r1[0]:
                _scard("方案 A：純同 OM 調撥（件）", f"{int(_sst.get('same_om_qty', 0)):,}",
                       f"共 {int(_sst.get('same_om_lines', 0)):,} 筆單｜滿足率 {float(_sst.get('same_om_fulfill_rate', 0.0))*100:.1f}%", "#0284c7")
            with _r1[1]:
                _scard("方案 B：跨 OM 合計（件）", f"{int(_sst.get('cross_om_qty', 0)):,}",
                       f"共 {int(_sst.get('cross_om_lines', 0)):,} 筆單｜滿足率 {float(_sst.get('cross_om_fulfill_rate', 0.0))*100:.1f}%", "#10b981")
            with _r1[2]:
                _delta_pct = (float(_sst.get("cross_om_fulfill_rate", 0.0)) - float(_sst.get("same_om_fulfill_rate", 0.0))) * 100
                _scard("跨 OM 純增量（件）", f"+{int(_sst.get('cross_delta_qty', 0)):,}",
                       f"額外 {int(_sst.get('cross_delta_lines', 0)):,} 筆跨組單｜滿足率 +{_delta_pct:.1f}pp", "#7c3aed")
            with _r1[3]:
                _scard("救回 0 庫存緊急店（次）",
                       f"{int(_sst.get('same_om_rescued_zero', 0)):,} → {int(_sst.get('cross_om_rescued_zero', 0)):,}",
                       f"跨 OM 多救 {int(_sst.get('cross_om_rescued_zero', 0)) - int(_sst.get('same_om_rescued_zero', 0)):,} 次緊急缺貨", "#f59e0b")

            _v_cnt = int(_sst.get("s1_safety_violations", 0))
            render_secondary_stats_strip([
                ("📦 有調撥 SKU（同→跨）", f"{int(_sst.get('same_om_skus', 0)):,} → {int(_sst.get('cross_om_skus', 0)):,} / {int(_sst.get('total_skus', 0)):,}"),
                ("📊 總需求／可轉出", f"{int(_sst.get('total_need_qty', 0)):,} ／ {int(_sst.get('total_supply_qty', 0)):,} 件"),
                ("🛡️ 情景 1 合規檢查", "0 違規（100% 合規）" if _v_cnt == 0 else f"⚠️ {_v_cnt} 違規"),
                ("⚠️ 待跟進風險／建議", f"{int(_sst.get('followup_count', 0)):,} 筆"),
            ])

            _stab1, _stab2, _stab3, _stab4, _stab5, _stab6, _stab7, _stab8 = st.tabs([
                "⭐ 方案對比 & OM 矩陣（建議先看）",
                "📦 SKU 情景與對比總表",
                "📋 轉貨單（同OM版）",
                "🌐 轉貨單（跨OM版-同OM優先）",
                "🔀 跨OM增量明細",
                "🏪 店舖彙總 & MCH1",
                "⚠️ 待跟進清單",
                "📘 邏輯圖解與範例教學",
            ])

            with _stab1:
                render_table_guide_card(
                    "方案 A（純同 OM）vs 方案 B（跨 OM・同 OM 優先）對照與互調矩陣",
                    sheet_name="方案對比摘要",
                    granularity="上表＝兩套方案核心指標對照；下表＝轉出 OM × 接收 OM 件數矩陣",
                    audience="管理層與營運主管決定採用純同 OM 或跨 OM 方案",
                    scope_text="全線所有已分流 SKU 合計",
                )
                st.markdown("##### ① 方案 A（純同 OM）vs 方案 B（跨 OM・同 OM 優先）核心對照")
                st.dataframe(_sb.get("compare_df", pd.DataFrame()), width="stretch", hide_index=True)
                st.markdown("##### ② OM 互調矩陣（跨 OM 版・單位：件｜橫列＝轉出 OM、直欄＝接收 OM）")
                st.dataframe(_sb.get("om_matrix_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _stab2:
                _sku_cmp_df = _sb.get("sku_compare_df", pd.DataFrame())
                _sf1, _sf2 = st.columns(2)
                with _sf1:
                    _scen_opts = [SMART_SCENARIO_S1, SMART_SCENARIO_S2, SMART_SCENARIO_S3]
                    _scen_pick = st.multiselect("篩選套用情景", options=_scen_opts, default=_scen_opts, key="smart_filter_scen")
                with _sf2:
                    _only_cross_gain = st.checkbox("只看「有跨 OM 增量」的 SKU", value=False, key="smart_filter_cross_only")
                _view_sku_cmp = _sku_cmp_df
                if not _view_sku_cmp.empty:
                    if _scen_pick:
                        _view_sku_cmp = _view_sku_cmp[_view_sku_cmp["套用情景"].isin(_scen_pick)]
                    if _only_cross_gain:
                        _view_sku_cmp = _view_sku_cmp[_view_sku_cmp["跨OM增量 (件)"] > 0]
                render_table_guide_card(
                    "SKU 情景分流與同／跨 OM 對比總表",
                    sheet_name="SKU 情景與對比總表",
                    granularity="每行 ＝ 1 個 SKU（含套用情景與兩套方案件數對比）",
                    audience="採購／營運檢視個別 SKU 的分流邏輯與跨 OM 效益",
                    scope_text=f"篩選後 {len(_view_sku_cmp):,} / {len(_sku_cmp_df):,} 個 SKU（預覽前 500 筆；完整見 Excel）",
                )
                st.dataframe(_view_sku_cmp.head(500), width="stretch", hide_index=True)

            with _stab3:
                _same_df = _sb.get("plan_same_om_df", pd.DataFrame())
                render_table_guide_card(
                    "轉貨單（純同 OM 版）",
                    sheet_name="轉貨單（同OM版）",
                    granularity="每行 ＝ 1 筆同 OM 轉出店 → 接收店配對",
                    audience="店務／物流執行同 OM 調撥",
                    scope_text=f"預覽前 500 行／共 {len(_same_df):,} 行（完整見 Excel）",
                )
                st.dataframe(_same_df.head(500), width="stretch", hide_index=True)

            with _stab4:
                _cross_df = _sb.get("plan_cross_om_df", pd.DataFrame())
                _stage_pick = st.radio(
                    "篩選調撥階段",
                    options=["全部（同OM優先＋跨OM補足）", "只看同OM優先", "只看跨OM補足"],
                    index=0,
                    horizontal=True,
                    key="smart_cross_stage_filter",
                )
                _view_cross = _cross_df
                if not _view_cross.empty:
                    if _stage_pick == "只看同OM優先":
                        _view_cross = _view_cross[_view_cross["調撥階段"] == "同OM優先"]
                    elif _stage_pick == "只看跨OM補足":
                        _view_cross = _view_cross[_view_cross["調撥階段"] == "跨OM補足"]
                render_table_guide_card(
                    "轉貨單（跨 OM 版・同 OM 優先）",
                    sheet_name="轉貨單（跨OM版-同OM優先）",
                    granularity="每行 ＝ 1 筆轉出店 → 接收店配對（標註同OM優先／跨OM補足）",
                    audience="店務／物流執行跨 OM 補足方案",
                    scope_text=f"階段：{_stage_pick}（篩選後 {len(_view_cross):,} / {len(_cross_df):,} 行；預覽前 500 行）",
                )
                st.dataframe(_view_cross.head(500), width="stretch", hide_index=True)

            with _stab5:
                _delta_df = _sb.get("plan_cross_delta_df", pd.DataFrame())
                render_table_guide_card(
                    "跨 OM 純增量明細（僅含 Phase 2 跨 OM 單）",
                    sheet_name="跨OM增量明細",
                    granularity="每行 ＝ 1 筆跨 OM 調撥配對",
                    audience="營運主管快速審批額外跨 OM 調貨單",
                    scope_text=f"共 {len(_delta_df):,} 行（預覽前 500 行）",
                )
                st.dataframe(_delta_df.head(500), width="stretch", hide_index=True)

            with _stab6:
                render_table_guide_card(
                    "各店舖與 MCH1 大類彙總",
                    sheet_name="店舖彙總 / MCH1 彙總",
                    granularity="上表＝每間店舖總計（附防返貨合規檢查）；下表＝Adj. MCH1 彙總",
                    audience="區經理與品類主管核對各店收發負荷",
                    scope_text="全線彙總",
                )
                st.markdown("##### ① 各店舖彙總（含情景 1 低於 Safety 違規檢查）")
                st.dataframe(_sb.get("shop_summary_df", pd.DataFrame()), width="stretch", hide_index=True)
                st.markdown("##### ② MCH1 分類彙總")
                st.dataframe(_sb.get("mch_summary_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _stab7:
                _fup_df = _sb.get("followup_df", pd.DataFrame())
                render_table_guide_card(
                    "待跟進風險與建議清單",
                    sheet_name="待跟進清單",
                    granularity="每行 ＝ 1 筆需人工跟進項目（零銷 RF 轉 ND 或在途 PO 提醒）",
                    audience="採購人員逐項檢視與處理",
                    scope_text=f"共 {len(_fup_df):,} 筆（預覽前 500 筆）",
                )
                st.dataframe(_fup_df.head(500), width="stretch", hide_index=True)
                if _fup_df.empty:
                    st.success("本次分析無需額外跟進的風險或轉 ND 提醒。")

            with _stab8:
                render_smart_transfer_guide_streamlit(
                    st,
                    d001_threshold=int(_sst.get("d001_threshold", 0)),
                    target_days=int(_sst.get("target_days", 14)),
                    s2_min_keep=int(_sst.get("s2_min_keep", 2)),
                )

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            _hk_smart = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            st.download_button(
                label="📥 下載智能情景調撥完整對比報表 (.xlsx)",
                data=download_button_data(_sexcel),
                file_name=f"I14 智能情景調撥_{_hk_smart}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
                key="dl_bottom_smarttr",
            )

        if mode == "Stock Checking" and st.session_state.stock_chk_processed:
            raw_df = st.session_state.stock_chk_raw_df
            summary_df = st.session_state.stock_chk_summary_df
            stats = st.session_state.stock_chk_stats
            excel_data = st.session_state.stock_chk_excel_data

            st.markdown('<div class="section-banner"><h3>🔄 Stock Checking 調貨分析摘要 (Transfer Analysis Dashboard)</h3></div>', unsafe_allow_html=True)
            _sc_applied_dim_bar = (stats or {}).get("dimension") or "nature"
            render_result_context_bar(
                mode_name="Stock Checking",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"周轉門檻：{int((stats or {}).get('turnday_threshold', 14))} 日",
                    f"D001 門檻：{int((stats or {}).get('d001_threshold', 100))} 件",
                    f"分組：{_HYBRID_DIMENSION_LABELS.get(_sc_applied_dim_bar, 'Shop Nature')}",
                    "來源優先：Non Tourist → Mix",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 Stock Checking", "dl_top_stockchk")

            total_rows = len(raw_df) if raw_df is not None else 0
            need_rows = int(stats.get("need_rows", 0)) if stats else 0
            need_skus = int(stats.get("need_skus", 0)) if stats else 0
            total_demand = int(stats.get("total_demand", 0)) if stats else 0
            total_actual = int(stats.get("total_actual", 0)) if stats else 0
            total_gap = int(stats.get("total_gap", 0)) if stats else 0
            nt_transfer = int(stats.get("nt_transfer", 0)) if stats else 0
            mix_transfer = int(stats.get("mix_transfer", 0)) if stats else 0

            r1_col1, r1_col2, r1_col3, r1_col4 = st.columns(4)
            with r1_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #dc2626;">
                    <div class="metric-title">需要調貨列數</div>
                    <div class="metric-value" style="color: #dc2626;">{need_rows:,}</div>
                    <div class="metric-desc">Tourist 加總 TurnDay &amp; D001 皆低於門檻的 SKU</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #d97706;">
                    <div class="metric-title">需調貨 SKU 數</div>
                    <div class="metric-value" style="color: #d97706;">{need_skus:,}</div>
                    <div class="metric-desc">符合條件的 SKU 總數（已刪除重複）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0284c7;">
                    <div class="metric-title">調入需求量</div>
                    <div class="metric-value" style="color: #0284c7;">{total_demand:,}</div>
                    <div class="metric-desc">補到 14 日周轉的總需求（件）</div>
                </div>
                """, unsafe_allow_html=True)
            with r1_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #059669;">
                    <div class="metric-title">實際調入量</div>
                    <div class="metric-value" style="color: #059669;">{total_actual:,}</div>
                    <div class="metric-desc">NT 優先、Mix 補足後的總調入（件）</div>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)

            r2_col1, r2_col2, r2_col3, r2_col4 = st.columns(4)
            with r2_col1:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #7c3aed;">
                    <div class="metric-title">Non Tourist 轉出量</div>
                    <div class="metric-value" style="color: #7c3aed;">{nt_transfer:,}</div>
                    <div class="metric-desc">優先由 Non Tourist 店舖轉出（件）</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col2:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #0891b2;">
                    <div class="metric-title">Mix 轉出量</div>
                    <div class="metric-value" style="color: #0891b2;">{mix_transfer:,}</div>
                    <div class="metric-desc">NT 不足時由 Mix 店舖補足（件）</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col3:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #ea580c;">
                    <div class="metric-title">無法足額缺口</div>
                    <div class="metric-value" style="color: #ea580c;">{total_gap:,}</div>
                    <div class="metric-desc">來源可轉出量不足的缺口（件）</div>
                </div>
                """, unsafe_allow_html=True)
            with r2_col4:
                st.markdown(f"""
                <div class="metric-card" style="border-left-color: #64748b;">
                    <div class="metric-title">總明細行數</div>
                    <div class="metric-value" style="color: #64748b;">{total_rows:,}</div>
                    <div class="metric-desc">RAW 完整明細總行數</div>
                </div>
                """, unsafe_allow_html=True)

            buyer_stats = (stats or {}).get("buyer_need_skus") or []
            st.markdown("<div style='margin-top: 6px;'></div>", unsafe_allow_html=True)
            st.markdown("#### 👤 Buyer 需調貨 SKU 統計")
            if buyer_stats:
                _b_total = sum(c for _, c in buyer_stats)
                _b_df = pd.DataFrame(buyer_stats, columns=["Buyer", "需調貨 SKU 數"])
                _b_df["佔比"] = (_b_df["需調貨 SKU 數"] / _b_total * 100) if _b_total else 0.0
                _b_df = _b_df.sort_values(["需調貨 SKU 數", "Buyer"], ascending=[False, True], kind="stable")
                st.dataframe(
                    _b_df, width='stretch', hide_index=True,
                    column_config={"佔比": st.column_config.NumberColumn("佔比", format="%.1f%%")},
                )
                st.caption(f"共 {len(buyer_stats)} 個 Buyer 涉及 {_b_total:,} 個需調貨 SKU（已刪除重複；Buyer 取同 SKU 首個非空值，空白歸入「(未填 Buyer)」）。")
            else:
                st.info("無符合調貨條件的 Buyer 統計")

        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_issue, tab_sum, tab_raw = st.tabs(["⭐ 店舖問題 SKU（建議先看）", "📊 Summary (SKU 彙總)", "📄 RAW 完整明細"])
            with tab_sum:
                _sc_applied_dim = (stats or {}).get("dimension") or "nature"
                _sc_dim_txt = _HYBRID_DIMENSION_LABELS.get(_sc_applied_dim, "Shop Nature")
                render_table_guide_card(
                    f"SKU 級 Summary（按 {_sc_dim_txt} 分組）",
                    sheet_name="Summary",
                    granularity="每行 ＝ 1 個 SKU 全線彙總",
                    audience="採購／管理層檢視存貨偏重與跨 Nature 調貨量",
                    scope_text=f"共 {len(summary_df):,} 個 SKU（按 Brand / SKU 排序）" if summary_df is not None else "無資料",
                )
                if summary_df is not None and not summary_df.empty:
                    _render_summary_legend(_sc_applied_dim)
                    st.dataframe(_style_inventory_skew(summary_df, dimension=_sc_applied_dim), width='stretch', hide_index=True)
                    st.caption(f"共 {len(summary_df):,} 個 SKU（按 Brand / SKU 排序）；存貨偏重提示 = {_hybrid_skew_hint_text(_sc_applied_dim)}；偏重數值以橘色底色加強顯示；存貨偏低（{_hybrid_shortage_hint_text(_sc_applied_dim)}）以淺藍底標示庫存佔比欄（Excel 同步）。")
                else:
                    st.info("無符合資料")
            with tab_issue:
                try:
                    _sc_issues = _build_stock_checking_shop_issues(
                        raw_df,
                        turnday_threshold=int((stats or {}).get("turnday_threshold", 14)),
                        d001_threshold=int((stats or {}).get("d001_threshold", 100)),
                    )
                except Exception:
                    _sc_issues = None
                render_table_guide_card(
                    "每間店舖需行動 SKU（需要調入／可轉出供應）",
                    sheet_name="店舖問題 SKU",
                    granularity="每行 ＝ 1 間店舖 × 1 個需調貨 SKU",
                    audience="店務同事／區經理優先跟進清單",
                    scope_text=f"共 {len(_sc_issues):,} 列需行動（按店舖與嚴重度排序）" if _sc_issues is not None else "無資料",
                )
                if _sc_issues is not None and not _sc_issues.empty:
                    _sc_cols = [c for c in _STOCK_CHECKING_SHOP_ISSUE_COLUMNS if c in _sc_issues.columns]
                    _sc_iss_view, _sc_iss_trunc = preview_dataframe(_sc_issues[_sc_cols], limit=500, low_memory=_is_low_memory_mode())
                    st.dataframe(_sc_iss_view, width='stretch', hide_index=True)
                    if _sc_iss_trunc:
                        st.caption(f"⚡ 低記憶體模式：僅預覽前 500 列（共 {len(_sc_issues):,} 列；完整明細請下載 Excel 報表）")
                else:
                    st.info("無符合資料")
            with tab_raw:
                _display_cols = [c for c in _stock_checking_raw_display_columns(raw_df) if c in raw_df.columns]
                _display = raw_df[_display_cols]
                render_table_guide_card(
                    "RAW 完整明細（附調貨計算欄位）",
                    sheet_name="RAW",
                    granularity="每行 ＝ 1 間店舖 × 1 個 SKU（全量明細）",
                    audience="進階對帳與樞紐分析",
                    scope_text=f"預覽前 50 筆／共 {total_rows:,} 筆（完整見 Excel；不含 Item_Shop 與 Value 欄）",
                )
                st.dataframe(_display.head(50).rename(columns=_display_safety_header), width='stretch')

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"By SKUxShop_Stock Checking_Output_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Stock Checking 分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == "Safety Stock 月度變化分析" and st.session_state.safm_processed:
            change_df = st.session_state.safm_change_df
            mch1_df = st.session_state.safm_mch1_df
            sst_df = st.session_state.safm_sst_df
            cross_df = st.session_state.safm_cross_df
            shop_df = st.session_state.safm_shop_df
            raw_df = st.session_state.safm_raw_df
            stats = st.session_state.safm_stats or {}
            excel_data = st.session_state.safm_excel_data

            st.markdown('<div class="section-banner"><h3>📅 Safety Stock 月度變化分析摘要 (Monthly Safety Review Dashboard)</h3></div>', unsafe_allow_html=True)
            _ym_txt_bar = "、".join(stats.get("ym_list", []))
            render_result_context_bar(
                mode_name="Safety Stock 月度變化分析",
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"覆蓋月份：{_ym_txt_bar}",
                    f"最新月月化係數：{stats.get('annual_factor', 1.0)}",
                    f"截止日：{stats.get('ref_date', '')}",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, "I14 Safety Stock 月度變化分析", "dl_top_safm")

            _safm_rows = safety_monthly_dashboard_metrics(change_df, stats)
            for _row_m in _safm_rows:
                _cols = st.columns(4)
                for _c, (_name, _val, _desc, _color) in zip(_cols, _row_m):
                    _c_hex = harmonize_metric_color(_color)
                    with _c:
                        st.markdown(f"""
                        <div class="metric-card" style="border-left-color: {_c_hex};">
                            <div class="metric-title">{_name}</div>
                            <div class="metric-value" style="color: {_c_hex};">{_val:,}</div>
                            <div class="metric-desc">{_desc}</div>
                        </div>
                        """, unsafe_allow_html=True)
            _ym_txt = "、".join(stats.get("ym_list", []))
            _factor_txt = stats.get("annual_factor", 1.0)
            st.caption(f"覆蓋月份：{_ym_txt}；最新月份 {stats.get('latest_ym', '')} 月化係數 {_factor_txt}（Sold Qty 與 Net Sales 同時月化；數據截止日 {stats.get('ref_date', '')}）。Safety Stock Qty 只看原始值增減；Sold Qty／Net Sales 變化以月化基準計算。")
        
            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            tab_change, tab_mch1, tab_sst, tab_cross, tab_shop, tab_rp, tab_cohort, tab_effect, tab_t0, tab_raw = st.tabs([
                "📋 SKU月度變化", "By Adj. MCH1", "By Adj. SST", "By MCH1×SST", "By Shop", "🔀 RP Type 變化",
                "📊 RP轉變生意對比", "🏪 店舖精簡成效", "⏳ 轉變前後追蹤", "📄 RAW 明細",
            ])
            with tab_change:
                st.markdown("#### 每組相鄰月份環比事件（Safety Stock Qty 只看原始值增減；Sold Qty／Net Sales 以月化基準）")
                if change_df is not None and not change_df.empty:
                    _fcol1, _fcol2 = st.columns(2)
                    with _fcol1:
                        _safm_filter = st.selectbox(
                            "Safety Stock Qty 變化篩選",
                            options=["全部", "增加", "減少", "不變"],
                            index=0, key="safm_change_filter",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    with _fcol2:
                        _safm_rp_filter = st.selectbox(
                            "RP Type 轉變篩選",
                            options=["全部", "RF→RF", "ND→ND", "RF→ND", "ND→RF"],
                            index=0, key="safm_rp_filter",
                            help="只影響下方預覽，不影響 Excel 匯出；重點觀察 RF→ND 與 ND→RF。",
                        )
                    _disp = change_df
                    if _safm_filter != "全部":
                        _disp = _disp[_disp["Safety Stock Qty 變化分類"] == _safm_filter]
                    if _safm_rp_filter != "全部":
                        _disp = _disp[_disp["RP Type 轉變"] == _safm_rp_filter]
                    st.dataframe(_disp.head(200).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_disp):,} 列環比事件（按 Brand／SKU／Site Code／本月排序；僅顯示前 200 筆）。")
                else:
                    st.info("無符合資料")
            with tab_mch1:
                st.markdown("#### By Adj. MCH1 三段式樞紐（每月合計 → 月環比% → 月環比）")
                _safm_m = st.selectbox("指標篩選", options=["全部"] + list(_SAFM_PIVOT_METRICS), index=0, key="safm_mch1_metric")
                if mch1_df is not None and not mch1_df.empty:
                    _mch1_disp = mch1_df if _safm_m == "全部" else mch1_df[mch1_df["項目"].str.startswith(_safm_m)]
                    st.dataframe(_mch1_disp.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption("Net Sales 以月化基準加總（2 位小數）；Net Stock Qty 為店舖存貨 Shop Stock Qty (CM) 合計；月環比% 上月為 0 或首月留空；RF→ND SKU數／ND→RF SKU數 分月份統計當月發生轉變的不重複 SKU 數，全部合計為整個期間。")
                else:
                    st.info("無符合資料")
            with tab_sst:
                st.markdown("#### By Adj. SST 三段式樞紐（每月合計 → 月環比% → 月環比）")
                _safm_s = st.selectbox("指標篩選", options=["全部"] + list(_SAFM_PIVOT_METRICS), index=0, key="safm_sst_metric")
                if sst_df is not None and not sst_df.empty:
                    _sst_disp = sst_df if _safm_s == "全部" else sst_df[sst_df["項目"].str.startswith(_safm_s)]
                    st.dataframe(_sst_disp.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption("Net Sales 以月化基準加總（2 位小數）；Net Stock Qty 為店舖存貨 Shop Stock Qty (CM) 合計；月環比% 上月為 0 或首月留空；RF→ND SKU數／ND→RF SKU數 分月份統計當月發生轉變的不重複 SKU 數，全部合計為整個期間。")
                else:
                    st.info("無符合資料")
            with tab_cross:
                st.markdown("#### By MCH1×SST 三段式樞紐")
                _safm_c = st.selectbox("指標篩選", options=["全部"] + list(_SAFM_PIVOT_METRICS), index=0, key="safm_cross_metric")
                if cross_df is not None and not cross_df.empty:
                    _cross_disp = cross_df if _safm_c == "全部" else cross_df[cross_df["項目"].str.startswith(_safm_c)]
                    st.dataframe(_cross_disp.head(200).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_cross_disp):,} 列；僅顯示前 200 筆；RF→ND SKU數／ND→RF SKU數 分月份統計當月發生轉變的不重複 SKU 數，全部合計為整個期間。")
                else:
                    st.info("無符合資料")
            with tab_shop:
                st.markdown("#### By Shop 每月合計＋環比變化")
                if shop_df is not None and not shop_df.empty:
                    st.dataframe(shop_df.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption("RF→ND SKU數／ND→RF SKU數 為該店舖當月發生轉變的不重複 SKU 數（按轉變的本月歸月）。")
                else:
                    st.info("無符合資料")
            with tab_rp:
                st.markdown("#### RP Type 轉變 × 月份配對（事件數／SKU數）")
                _rp_summary = (stats or {}).get("rp_summary")
                if _rp_summary is None:
                    try:
                        from transformer import _build_safm_rp_summary
                        _rp_summary = _build_safm_rp_summary(change_df)
                    except (ImportError, AttributeError):
                        _rp_summary = None
                if _rp_summary is not None and not _rp_summary.empty:
                    st.dataframe(_rp_summary, width='stretch', hide_index=True)
                    st.caption(
                        f"重點觀察 RF→ND（{int(stats.get('rp_rf_to_nd', 0)):,} 事件／{int(stats.get('rp_rf_to_nd_skus', 0)):,} SKU）"
                        f"與 ND→RF（{int(stats.get('rp_nd_to_rf', 0)):,} 事件／{int(stats.get('rp_nd_to_rf_skus', 0)):,} SKU）；"
                        "總計列 SKU 數為不重複 SKU；轉變明細見「📋 SKU月度變化」分頁（RP Type 轉變篩選）。"
                    )
                else:
                    st.info("無符合資料")
                st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
                _rp_end_info = (stats or {}).get("rp_end_info") or {}
                _rp_first = _rp_end_info.get("first", "")
                _rp_last = _rp_end_info.get("last", "")
                st.markdown(f"#### 首尾月份對比（{_rp_first}→{_rp_last}，有轉變列置前）")
                _rp_endpoints = (stats or {}).get("rp_endpoints")
                if _rp_endpoints is not None and not _rp_endpoints.empty:
                    _echo, _ecol = st.columns(2)
                    with _echo:
                        _end_changed = st.selectbox(
                            "是否轉變篩選", options=["全部", "是", "否"], index=0,
                            key="safm_end_changed",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    with _ecol:
                        _end_trans = st.selectbox(
                            "首尾轉變篩選",
                            options=["全部", "RF→RF", "ND→ND", "RF→ND", "ND→RF"],
                            index=0, key="safm_end_trans",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    _edisp = _rp_endpoints
                    if _end_changed != "全部":
                        _edisp = _edisp[_edisp["是否轉變"] == _end_changed]
                    if _end_trans != "全部":
                        _edisp = _edisp[_edisp["首尾轉變"] == _end_trans]
                    st.dataframe(_edisp.head(200).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption(
                        f"共 {len(_edisp):,} 組（{_rp_first}與{_rp_last}皆有資料；僅顯示前 200 筆）；"
                        f"另有 {int(_rp_end_info.get('excluded', 0)):,} 組缺首尾月份資料未納入；"
                        f"首尾 RF→ND {int(_rp_end_info.get('rf_to_nd', 0)):,} 組、ND→RF {int(_rp_end_info.get('nd_to_rf', 0)):,} 組。"
                    )
                else:
                    st.info("無符合資料")
            with tab_cohort:
                st.markdown("#### RP 轉變群組生意對比（隔離轉變群組，避免與持續群組混合）")
                _cohort_df = (stats or {}).get("rp_cohort")
                if _cohort_df is not None and not _cohort_df.empty:
                    _ccol1, _ccol2 = st.columns(2)
                    with _ccol1:
                        _cohort_trans = st.selectbox(
                            "RP Type 轉變篩選",
                            options=["全部", "RF→RF", "ND→ND", "RF→ND", "ND→RF", "總計"],
                            index=0, key="safm_cohort_trans",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    with _ccol2:
                        _cohort_months = ["全部"] + sorted(_cohort_df["本月"].fillna("").astype(str).unique().tolist())
                        _cohort_month = st.selectbox(
                            "本月篩選", options=_cohort_months, index=0, key="safm_cohort_month",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    _cdisp = _cohort_df
                    if _cohort_trans != "全部":
                        _cdisp = _cdisp[_cdisp["RP Type 轉變"] == _cohort_trans]
                    if _cohort_month != "全部":
                        _cdisp = _cdisp[_cdisp["本月"] == _cohort_month]
                    st.dataframe(_cdisp.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption("每列一組轉變 × 本月；變化率以該群組上月合計為分母（為 0 留空）。判斷轉 ND 對生意有無影響時，以 RF→ND 群組與 RF→RF 群組的同期變化率對照為準，而非全店合計。")
                else:
                    st.info("無符合資料")
            with tab_effect:
                st.markdown("#### 店舖精簡成效（總 SKU 下降而留存 RF 組上升，即其餘 SKU 承接生意）")
                _effect_df = (stats or {}).get("shop_effect")
                if _effect_df is not None and not _effect_df.empty:
                    _ecol1, _ecol2 = st.columns(2)
                    with _ecol1:
                        _effect_sites = ["全部"] + sorted(_effect_df["Site Code"].fillna("").astype(str).unique().tolist())
                        _effect_site = st.selectbox(
                            "店舖篩選", options=_effect_sites, index=0, key="safm_effect_site",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    with _ecol2:
                        _effect_months = ["全部"] + sorted(_effect_df["本月"].fillna("").astype(str).unique().tolist())
                        _effect_month = st.selectbox(
                            "本月篩選", options=_effect_months, index=0, key="safm_effect_month",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    _edisp2 = _effect_df
                    if _effect_site != "全部":
                        _edisp2 = _edisp2[_edisp2["Site Code"].fillna("").astype(str) == _effect_site]
                    if _effect_month != "全部":
                        _edisp2 = _edisp2[_edisp2["本月"] == _effect_month]
                    st.dataframe(_edisp2.rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption("淨精簡SKU數＝RF→ND 減 ND→RF；留存RF組＝同一店舖同一 SKU 上月與本月皆為 RF；首月無上月可比，轉變計數恆為 0。RF 代表執行自動補貨，ND 代表不執行自動補貨。")
                else:
                    st.info("無符合資料")
            with tab_t0:
                st.markdown("#### 轉變前後追蹤（以轉變本月為 T0，觀察次月去化）")
                _t0_df = (stats or {}).get("t0_track")
                if _t0_df is not None and not _t0_df.empty:
                    _tcol1, _tcol2 = st.columns(2)
                    with _tcol1:
                        _t0_trans = st.selectbox(
                            "轉變類型篩選", options=["全部", "RF→ND", "ND→RF"], index=0, key="safm_t0_trans",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    with _tcol2:
                        _t0_statuses = ["全部"] + sorted(_t0_df["去化狀態"].fillna("").astype(str).unique().tolist())
                        _t0_status = st.selectbox(
                            "去化狀態篩選", options=_t0_statuses, index=0, key="safm_t0_status",
                            help="只影響下方預覽，不影響 Excel 匯出。",
                        )
                    _tdisp = _t0_df
                    if _t0_trans != "全部":
                        _tdisp = _tdisp[_tdisp["轉變類型"] == _t0_trans]
                    if _t0_status != "全部":
                        _tdisp = _tdisp[_tdisp["去化狀態"] == _t0_status]
                    st.dataframe(_tdisp.head(200).rename(columns=_display_safety_header), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_tdisp):,} 列轉變事件（僅顯示前 200 筆）。T+1 為資料內下一個月份；缺資料者標示未有次月資料。RF→ND 預期去化（已清空／去化中），ND→RF 預期回升。")
                else:
                    st.info("無符合資料")
            with tab_raw:
                st.markdown("#### RAW 原始明細（含 YEAR-MONTH 與月化估算欄）")
                if raw_df is not None and not raw_df.empty:
                    _raw_disp = raw_df[[c for c in raw_df.columns if not str(c).startswith("_")]]
                    st.dataframe(_raw_disp.head(50).rename(columns=_display_safety_header), width='stretch')
                    st.caption(f"僅顯示前 50 筆，完整 {len(raw_df):,} 筆資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"I14 Safety Stock 月度變化分析_{hk_time}.xlsx"

            st.download_button(
                label="📥 下載 Safety Stock 月度變化分析報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == _SHOP_SIMPLIFY_MODE and st.session_state.shopslim_processed:
            raw_df = st.session_state.shopslim_raw_df
            _stats = st.session_state.shopslim_stats or {}
            excel_data = st.session_state.shopslim_excel_data
            # 比例與金額視窗都以結果檔的欄名為準（上次執行時的設定），避免切換後把舊結果當新結果
            _pct_used = int(_stats.get("ratio") or 80)
            _pct_selected = int(round(float(_shopslim_ratio or 0.8) * 100))
            _window_used = str(_stats.get("window") or "")
            _window_selected = str((_shopslim_window or {}).get("label") or "")
            _group_used = str(_stats.get("group_column") or "MCH2")
            _group_selected = str(_shopslim_group or "MCH2")
            _value_ok = bool(_stats.get("value_available"))
            _qty_col = _shop_simplify_shop_qty_top_column(_pct_used / 100)
            _value_col = _shop_simplify_shop_value_top_column(_pct_used / 100)
            _compare_col = _shop_simplify_shop_compare_column(_pct_used / 100)
            _window_txt = f"、金額 {_window_used}" if _value_ok and _window_used else ""

            st.markdown(
                f'<div class="section-banner"><h3>✂️ 店舖精簡 SKU 分析摘要'
                f'（Top {_pct_used}%{_window_txt}）</h3></div>',
                unsafe_allow_html=True,
            )
            _shopslim_stale_reasons = []
            if _pct_selected != _pct_used:
                _shopslim_stale_reasons.append(f"Top 比例已改為 Top {_pct_selected}%（目前結果為 Top {_pct_used}%）")
            if raw_df is not None and _qty_col not in raw_df.columns:
                _shopslim_stale_reasons.append(f"結果為舊版（缺「{_qty_col}」欄）")
            if _value_ok and _window_selected and _window_used and _window_selected != _window_used:
                _shopslim_stale_reasons.append(f"金額視窗已改為 {_window_selected}（目前結果為 {_window_used}）")
            if _group_selected != _group_used:
                _shopslim_stale_reasons.append(f"分組已改為 {_group_selected}（目前結果為 {_group_used}）")
            _shopslim_is_stale = bool(_shopslim_stale_reasons)
            render_result_context_bar(
                mode_name=_SHOP_SIMPLIFY_MODE,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"門檻：Top {_pct_used}%",
                    f"分組：{_group_used}",
                    f"金額視窗：{_window_used}" if (_value_ok and _window_used) else "僅件數口徑",
                    f"店舖：{int(_stats.get('sites', 0)):,} 間 · SKU：{int(_stats.get('skus', 0)):,} 款",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
                is_stale=_shopslim_is_stale,
                stale_msg=("；".join(_shopslim_stale_reasons) + "。請重新執行以更新判定欄與 Excel。") if _shopslim_is_stale else None,
            )
            _dl_prefix = f"I14 店舖精簡SKU模式_Top{_pct_used}" + (
                f"_{_window_used}" if _value_ok and _window_used else ""
            )
            _top_download_button(excel_data, _dl_prefix, "dl_top_shopslim")

            _shop_cards = [
                ("總明細行數", _stats.get("rows", 0), "店舖 × SKU 列數（全數輸出，不篩選）", "#3b82f6"),
                ("過去90日無賣", _stats.get("sold_no", 0), "Sold Qty (P90D) 等於 0 或少於 0", "#ef4444"),
                ("過去90日無存貨", _stats.get("stock_no", 0), "Shop Stock Qty (LLM)／(LM)／(CM) 同時為 0（缺欄者不計）", "#f59e0b"),
                ("同時無賣且無存貨", _stats.get("both_no", 0), "精簡候選（兩個條件同時成立）", "#8b5cf6"),
            ]
            _shop_cols = st.columns(4)
            for _col, (_title, _value, _desc, _color) in zip(_shop_cols, _shop_cards):
                _c_hex = harmonize_metric_color(_color)
                with _col:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: {_c_hex};">
                        <div class="metric-title">{_title}</div>
                        <div class="metric-value" style="color: {_c_hex};">{int(_value):,}</div>
                        <div class="metric-desc">{_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)

            if _value_ok:
                _cmp = _stats.get("compare") or {}
                _shop_cards_2 = [
                    (f"件數 Top {_pct_used}%", _stats.get("qty_top80", 0), f"每間店每個 {_group_used} 分類內累計達該分類件數門檻", "#8b5cf6"),
                    (f"金額 Top {_pct_used}%", _stats.get("value_top80", 0), f"金額口徑 {_window_used}，同一分組與門檻", "#0ea5e9"),
                    ("件數金額皆是", _cmp.get(_SHOP_SIMPLIFY_COMPARE_BOTH, 0), "同一間店的件數與金額同為核心（優先保留）", "#10b981"),
                    ("件數金額皆非", _cmp.get(_SHOP_SIMPLIFY_COMPARE_NEITHER, 0), "兩種口徑都不是核心（精簡候選）", "#f97316"),
                ]
                _shop_cols_2 = st.columns(4)
                for _col, (_title, _value, _desc, _color) in zip(_shop_cols_2, _shop_cards_2):
                    _c_hex = harmonize_metric_color(_color)
                    with _col:
                        st.markdown(f"""
                        <div class="metric-card" style="border-left-color: {_c_hex};">
                            <div class="metric-title">{_title}</div>
                            <div class="metric-value" style="color: {_c_hex};">{int(_value):,}</div>
                            <div class="metric-desc">{_desc}</div>
                        </div>
                        """, unsafe_allow_html=True)

                st.markdown(f"##### 🔀 件數 vs 金額 對比（Top {_pct_used}%・{_window_used}）")
                _cmp_rows = [
                    {"對比結果": _label, "SKU 列數": int(_cmp.get(_label, 0))}
                    for _label in _SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS
                ]
                st.dataframe(pd.DataFrame(_cmp_rows), width="stretch", hide_index=True)
                st.caption(
                    "「兩者皆是」＝件數與金額同為該店 Top（核心，優先保留）；"
                    "「僅店舖件數」＝賣得多但單價低／金額貢獻未達門檻；"
                    "「僅店舖金額」＝金額貢獻高但件數不多（高單價）；"
                    "「兩者皆非」＝兩種口徑都不是核心（精簡候選）。"
                )
            else:
                st.info(
                    "來源檔缺少三個月 Net Sales 欄（`Net Sales (M-2)`／`(M-1)`／`(CM - MTD)`），"
                    "本次只輸出件數判定；如需金額口徑與對比欄，請補回這些欄位再上傳。"
                )

            st.caption(
                f"共 {int(_stats.get('sites', 0)):,} 間店舖、{int(_stats.get('skus', 0)):,} 個 SKU。"
                f"件數與金額都以 (Site Code, {_group_used}) 為分組：每個分類內由高至低累計，"
                f"首次達該分類 {_pct_used}% 即屬 Top {_pct_used}%；同一銷量／金額的 SKU 整組納入或整組排除，"
                "分類之間不互相擠佔（故實際覆蓋率可能略高於門檻）。"
                + (
                    f"金額口徑＝MTD＋M-1＋M-2 三個月 Net Sales 相加（可跨月抵銷退貨，總和下限為 0），"
                    f"欄名 {_window_used} 代表實際覆蓋日數。"
                    if _value_ok else ""
                )
                + "已由 Item_Shop 解析 SKU Desc 與 Shop Name，並刪除欄名含 Value 的欄位；"
                "輸出 說明、Summary 與 Export 三個工作表（依 Brand／SKU 排序；說明頁以店舖為讀者，列出填寫指引、SCT建議 判定組合與顏色說明）。"
                "「Shop 回覆新的NDRF」「如果RF的Safety Qty」兩欄一律留空，供店舖填寫；"
                "「SCT建議」按側欄 SCT建議 表自動填寫（預設開啟，可取消）。"
            )

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            def _measure_css(value):
                text = "" if pd.isna(value) else str(value).strip()
                if text == _SHOP_SIMPLIFY_COMPARE_BOTH:
                    return "background-color: #99E6CC"
                if text == _SHOP_SIMPLIFY_COMPARE_NEITHER:
                    return "background-color: #FFC7CE"
                return ""

            def _style_measure_compare(df):
                """預覽時把「件數 vs 金額」對比欄按與 Excel 相同的規則著色。"""
                if df is None or df.empty or _compare_col not in df.columns:
                    return df
                return df.style.map(_measure_css, subset=[_compare_col])

            _tab_labels = ["📄 全部明細（前 200 筆）", "🎯 同時無賣且無存貨（前 200 筆）"]
            if _value_ok:
                _tab_labels += [
                    f"🏆 件數 Top {_pct_used}%（前 200 筆）",
                    f"💰 金額 Top {_pct_used}%（前 200 筆）",
                    "🔀 僅店舖件數（前 200 筆）",
                    "🔀 僅店舖金額（前 200 筆）",
                    "🎯 兩者皆非（前 200 筆）",
                ]
            _tab_objs = st.tabs(_tab_labels)

            def _pick(df, column, value):
                if df is None or df.empty or column not in df.columns:
                    return None
                return df[df[column].fillna("").astype(str).str.strip() == value]

            with _tab_objs[0]:
                if raw_df is not None and not raw_df.empty:
                    st.dataframe(_style_measure_compare(raw_df.head(200)), width='stretch', hide_index=True)
                    st.caption(f"僅顯示前 200 筆，完整 {len(raw_df):,} 筆資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")
            with _tab_objs[1]:
                _cand_df = raw_df
                if raw_df is not None and _SHOP_SIMPLIFY_SOLD_COLUMN in raw_df.columns:
                    _cand_df = raw_df[
                        (raw_df[_SHOP_SIMPLIFY_SOLD_COLUMN].astype(str) == _SHOP_SIMPLIFY_SOLD_NO)
                        & (raw_df[_SHOP_SIMPLIFY_STOCK_COLUMN].astype(str) == _SHOP_SIMPLIFY_STOCK_NO)
                    ]
                if _cand_df is not None and not _cand_df.empty:
                    st.dataframe(_cand_df.head(200), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_cand_df):,} 筆精簡候選；僅顯示前 200 筆，完整資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料（沒有同時「無賣」且「無存貨」的列）")

            if _value_ok:
                for _idx, (_flag_value, _label) in enumerate([
                    (_SHOP_SIMPLIFY_TOP80_YES, f"件數 Top {_pct_used}%"),
                    (_SHOP_SIMPLIFY_TOP80_YES, f"金額 Top {_pct_used}%"),
                    (_SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS[1], "僅店舖件數"),
                    (_SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS[2], "僅店舖金額"),
                    (_SHOP_SIMPLIFY_COMPARE_NEITHER, "兩者皆非"),
                ], start=2):
                    with _tab_objs[_idx]:
                        _column = (
                            _compare_col if _label.startswith("僅店舖") or _label == "兩者皆非"
                            else (_qty_col if "件數" in _label else _value_col)
                        )
                        _sub = _pick(raw_df, _column, _flag_value)
                        if _sub is not None and not _sub.empty:
                            st.dataframe(_style_measure_compare(_sub.head(200)), width='stretch', hide_index=True)
                            st.caption(f"共 {len(_sub):,} 筆；僅顯示前 200 筆，完整資料將包含在下載的 Excel 報表中。")
                        else:
                            st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            _hk_time_slim = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            st.download_button(
                label=f"📥 下載店舖精簡SKU報表（Top {_pct_used}%{('、' + _window_used) if _value_ok and _window_used else ''}）(.xlsx)",
                data=download_button_data(excel_data),
                file_name=f"{_dl_prefix}_{_hk_time_slim}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
                key="dl_bottom_shopslim",
            )

        if mode == _SHOP_SIMPLIFY_SITE_MODE and st.session_state.shopslimsite_processed:
            raw_df = st.session_state.shopslimsite_raw_df
            _stats = st.session_state.shopslimsite_stats or {}
            excel_data = st.session_state.shopslimsite_excel_data
            _site = str(_stats.get("site") or "").strip()
            _sites = [str(s).strip() for s in (_stats.get("sites") or []) if str(s).strip()]
            if not _sites and _site:
                _sites = [part for part in _site.split("+") if part]
            _site_count = int(_stats.get("site_count") or len(_sites) or 1)
            _is_group = _site_count > 1
            # 結果頁顯示用：多店舖時列出店碼（超過 5 間以「…」收尾），單店時即店碼
            _scope = (
                "、".join(_sites[:5]) + ("…" if len(_sites) > 5 else "")
                if _is_group else _site
            )
            # 檔名不能含 \ / : * ? " < > |
            _site_tag = re.sub(r'[\\/:*?"<>|]', "-", _site).strip() or "group"
            # 比例與金額視窗都以結果檔的欄名為準（上次執行時的設定），避免切換後把舊結果當新結果
            _pct_used = int(_stats.get("ratio") or 80)
            _pct_selected = int(round(float(_shopslimsite_ratio or 0.8) * 100))
            _window_used = str(_stats.get("window") or "")
            _window_selected = str((_shopslimsite_window or {}).get("label") or "")
            _group_used = str(_stats.get("group_column") or "MCH2")
            _group_selected = str(_shopslimsite_group or "MCH2")
            _value_ok = bool(_stats.get("value_available"))
            _site_qty_col = _shop_simplify_site_top80_column(_site, _pct_used / 100)
            _nature_qty_col = _shop_simplify_nature_top_column(_pct_used / 100)
            _site_value_col = _shop_simplify_value_site_top_column(_site, _pct_used / 100)
            _nature_value_col = _shop_simplify_value_nature_top_column(_pct_used / 100)
            _nature_label = str(_stats.get("nature") or "（未能判定）")
            _basis_used = str(_stats.get("nature_basis") or "")
            _basis_suffix = f"_同{_basis_used}" if _basis_used else ""
            _nature_desc = (
                f"同 Shop Nature 統一以 {_basis_used} 計" if _basis_used else f"Shop Nature＝{_nature_label}"
            )
            _must_carry_used = 0
            if _SHOP_SIMPLIFY_SCT_COLUMN in raw_df.columns:
                _must_carry_used = int(
                    (
                        raw_df[_SHOP_SIMPLIFY_SCT_COLUMN].fillna("").astype(str).str.strip()
                        == _SHOP_SIMPLIFY_SCT_MUST_CARRY
                    ).sum()
                )
            _consolidated = bool(_stats.get("consolidated"))
            _primary_used = str(_stats.get("primary_site") or "")

            _window_txt = f"、金額 {_window_used}" if _value_ok and _window_used else ""
            st.markdown(
                f'<div class="section-banner"><h3>✂️ 店舖精簡 SKU 分析摘要'
                f'（指定店舖：{_scope}、Top {_pct_used}%{_window_txt}）</h3></div>',
                unsafe_allow_html=True,
            )
            _site_stale_reasons = []
            if _pct_selected != _pct_used:
                _site_stale_reasons.append(f"Top 比例已改為 Top {_pct_selected}%（目前結果為 Top {_pct_used}%）")
            if _value_ok and _window_selected and _window_used and _window_selected != _window_used:
                _site_stale_reasons.append(f"金額視窗已改為 {_window_selected}（目前結果為 {_window_used}）")
            if _group_selected != _group_used:
                _site_stale_reasons.append(f"分組已改為 {_group_selected}（目前結果為 {_group_used}）")
            _basis_selected = str(_shopslimsite_nature_basis or "")
            if _basis_selected != _basis_used:
                _site_stale_reasons.append(
                    f"同 Nature 口徑已改為「{_basis_selected or '每列按自己的 Shop Nature'}」"
                )
            _site_is_stale = bool(_site_stale_reasons)
            _site_chips = [
                f"指定範圍：{_scope}",
                f"門檻：Top {_pct_used}%",
                f"分組：{_group_used}",
                _nature_desc,
            ]
            if _value_ok and _window_used:
                _site_chips.append(f"金額視窗：{_window_used}")
            if _must_carry_used:
                _site_chips.append(f"Must Carry：{_must_carry_used:,} 列")
            render_result_context_bar(
                mode_name=_SHOP_SIMPLIFY_SITE_MODE,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=_site_chips,
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
                is_stale=_site_is_stale,
                stale_msg=("；".join(_site_stale_reasons) + "。請重新執行以更新判定欄與 Excel。") if _site_is_stale else None,
            )
            _top_download_button(
                excel_data,
                f"I14 店舖精簡SKU模式_{_site_tag}_Top{_pct_used}"
                + (f"_{_window_used}" if _value_ok and _window_used else "")
                + ("_多店群組" if _is_group else "_指定店舖")
                + ("_整合" if _consolidated else "")
                + _basis_suffix,
                "dl_top_shopslimsite",
            )

            def _render_cards(cards, columns=4):
                _cols = st.columns(columns)
                for _col, (_title, _value, _desc, _color) in zip(_cols, cards):
                    _c_hex = harmonize_metric_color(_color)
                    with _col:
                        st.markdown(f"""
                        <div class="metric-card" style="border-left-color: {_c_hex};">
                            <div class="metric-title">{_title}</div>
                            <div class="metric-value" style="color: {_c_hex};">{int(_value):,}</div>
                            <div class="metric-desc">{_desc}</div>
                        </div>
                        """, unsafe_allow_html=True)

            st.markdown("##### 📦 件數口徑（Sold Qty (P90D)）")
            _sku_card_title = (
                f"{_site_count} 間店舖整合 SKU 數" if _consolidated
                else (f"{_site_count} 間店舖 SKU 數" if _is_group else "指定店舖 SKU 數")
            )
            _sku_card_desc = f"只輸出 {_scope} 的 SKU；其他店舖不列入" + (
                "（每 SKU 一列，店舖資料取主打店舖）" if _consolidated else ""
            )
            _render_cards([
                (_sku_card_title, _stats.get("rows", 0), _sku_card_desc, "#3b82f6"),
                (f"{_site} 件數 Top {_pct_used}%", _stats.get("site_top80", 0),
                 f"每個 {_group_used} 分類內累計達該分類 {_pct_used}%" + ("（所選店舖合併計算）" if _is_group else ""), "#8b5cf6"),
                (f"同 Nature 件數 Top {_pct_used}%", _stats.get("nature_top80", 0), f"{_nature_desc}，同 Nature 按 {_group_used} 分類合計", "#10b981"),
                ("件數兩項皆非", _stats.get("neither", 0), f"既非店舖 Top {_pct_used}%，亦非同 Nature Top {_pct_used}%", "#f59e0b"),
            ])

            if _value_ok:
                st.markdown(f"##### 💰 金額口徑（Net Sales ({_window_used})）")
                _render_cards([
                    (f"{_site} 金額 Top {_pct_used}%", _stats.get("value_site_top80", 0),
                     f"每個 {_group_used} 分類內累計達該分類 {_pct_used}% 金額" + ("（所選店舖合併計算）" if _is_group else ""), "#0ea5e9"),
                    (f"同 Nature 金額 Top {_pct_used}%", _stats.get("value_nature_top80", 0), f"{_nature_desc}，同 Nature 按 {_group_used} 分類合計", "#14b8a6"),
                    ("金額兩項皆非", _stats.get("value_neither", 0), f"既非店舖金額 Top {_pct_used}%，亦非同 Nature 金額 Top {_pct_used}%", "#f97316"),
                ], columns=3)
            else:
                st.info(
                    "來源檔缺少三個月 Net Sales 欄（`Net Sales (M-2)`／`(M-1)`／`(CM - MTD)`），"
                    "本次只輸出件數判定；如需金額口徑，請補回這些欄位再上傳。"
                )

            # 店舖 vs 同 Nature 四象限：件數／金額並排，直接看該 SKU 兩邊是否同為核心
            _cmp_qty = _stats.get("compare_qty") or {}
            _cmp_val = _stats.get("compare_value") or {}
            if _cmp_qty:
                st.markdown(f"##### 🔀 {_site} vs 同Nature 對比（Top {_pct_used}%）")
                _cmp_rows = []
                for _label in _SHOP_SIMPLIFY_COMPARE_LABELS:
                    _cmp_row = {"對比結果": _label, "件數 SKU 數": int(_cmp_qty.get(_label, 0))}
                    if _value_ok:
                        _cmp_row["金額 SKU 數"] = int(_cmp_val.get(_label, 0))
                    _cmp_rows.append(_cmp_row)
                st.dataframe(pd.DataFrame(_cmp_rows), width="stretch", hide_index=True)
                st.caption(
                    "「兩者皆是」＝店舖與同 Nature 都是 Top（核心，優先保留）；"
                    "「僅店舖」＝本店賣得動、同 Nature 其他店不普及（本店特色）；"
                    "「僅同Nature」＝同 Nature 核心但本店未達（可考慮補貨／引入）；"
                    "「兩者皆非」＝兩邊都不是核心（精簡候選）。"
                )

            st.caption(
                f"共 {int(_stats.get('rows', 0)):,} 個 SKU（{_scope}）、{int(_stats.get('group_count', 0)):,} 個 {_stats.get('group_column', 'MC')} 分類；"
                f"過去90日無賣 {int(_stats.get('sold_no', 0)):,} 個、無存貨 {int(_stats.get('stock_no', 0)):,} 個。"
                f"件數與金額都以 {_group_used} 為分組：每個分類內由高至低累計，首次達該分類 {_pct_used}% 即屬 Top {_pct_used}%；"
                "同一銷量／金額的 SKU 整組納入或整組排除，分類之間不互相擠佔（故實際覆蓋率可能略高於門檻）。"
                + (
                    f"金額口徑＝MTD＋M-1＋M-2 三個月 Net Sales 相加（可跨月抵銷退貨，總和下限為 0），"
                    f"欄名 {_window_used} 代表實際覆蓋日數；與真正的滾動 90 日略有差異。"
                    if _value_ok else ""
                )
                + (
                    f"另附「{_site} vs 同Nature Top {_pct_used}%」對比欄（件數／金額），"
                    "值為兩者皆是／僅店舖／僅同Nature／兩者皆非。"
                )
                + (f"Must Carry 必需RF {_must_carry_used:,} 列；" if _must_carry_used else "")
                + (
                    f"已整合為每 SKU 一列（混合 {int(_stats.get('mixed_min', 0))}–"
                    f"{int(_stats.get('mixed_max', 0))} 間店舖、店舖資料取主打店舖 {_primary_used}）；"
                    if _consolidated else ""
                )
                + "其餘欄位、Item_Shop 解析、刪除 Value 欄與三個回覆欄留空的規則與店舖精簡SKU模式相同。"
            )

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            def _two_no(df, site_column, nature_column):
                if df is None or df.empty or site_column not in df.columns:
                    return df
                _nat = (
                    df[nature_column].astype(str).str.strip()
                    if nature_column in df.columns
                    else pd.Series("", index=df.index, dtype=object)
                )
                return df[
                    (df[site_column].astype(str).str.strip() == _SHOP_SIMPLIFY_TOP80_NO)
                    & (_nat == _SHOP_SIMPLIFY_TOP80_NO)
                ]

            def _yes(df, column):
                if df is None or df.empty or column not in df.columns:
                    return df
                return df[df[column].astype(str).str.strip() == _SHOP_SIMPLIFY_TOP80_YES]

            def _compare_css(value):
                text = "" if pd.isna(value) else str(value).strip()
                if text == _SHOP_SIMPLIFY_COMPARE_BOTH:
                    return "background-color: #99E6CC"
                if text == _SHOP_SIMPLIFY_COMPARE_NEITHER:
                    return "background-color: #FFC7CE"
                return ""

            def _style_compare(df):
                """預覽時把對比欄按與 Excel 相同的規則著色（兩者皆是青綠、兩者皆非粉紅）。"""
                if df is None or df.empty:
                    return df
                columns = [c for c in df.columns if " vs 同Nature Top " in str(c)]
                if not columns:
                    return df
                return df.style.map(_compare_css, subset=columns)

            _tab_labels = [
                "📄 全部明細（前 200 筆）",
                f"🎯 件數兩項皆非（前 200 筆）",
                f"🏆 {_site} 件數 Top {_pct_used}%（前 200 筆）",
            ]
            if _value_ok:
                _tab_labels += [
                    "🎯 金額兩項皆非（前 200 筆）",
                    f"💰 {_site} 金額 Top {_pct_used}%（前 200 筆）",
                ]
            _tab_objs = st.tabs(_tab_labels)

            with _tab_objs[0]:
                if raw_df is not None and not raw_df.empty:
                    st.dataframe(_style_compare(raw_df.head(200)), width='stretch', hide_index=True)
                    st.caption(f"僅顯示前 200 筆，完整 {len(raw_df):,} 筆資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")

            with _tab_objs[1]:
                _cut_df = _two_no(raw_df, _site_qty_col, _nature_qty_col)
                if _cut_df is not None and not _cut_df.empty:
                    st.dataframe(_style_compare(_cut_df.head(200)), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_cut_df):,} 個精簡候選；僅顯示前 200 筆，完整資料將包含在下載的 Excel 報表中。")
                else:
                    st.info(f"無符合資料（沒有件數兩個 Top {_pct_used}% 皆非的 SKU）")

            with _tab_objs[2]:
                _top_df = _yes(raw_df, _site_qty_col)
                if _top_df is not None and not _top_df.empty:
                    st.dataframe(_style_compare(_top_df.head(200)), width='stretch', hide_index=True)
                    st.caption(f"共 {len(_top_df):,} 個 SKU 屬 {_site} 件數 Top {_pct_used}%；僅顯示前 200 筆，完整資料將包含在下載的 Excel 報表中。")
                else:
                    st.info("無符合資料")

            if _value_ok:
                with _tab_objs[3]:
                    _vcut_df = _two_no(raw_df, _site_value_col, _nature_value_col)
                    if _vcut_df is not None and not _vcut_df.empty:
                        st.dataframe(_style_compare(_vcut_df.head(200)), width='stretch', hide_index=True)
                        st.caption(
                            f"共 {len(_vcut_df):,} 個金額精簡候選（{_window_used}）；僅顯示前 200 筆，"
                            "完整資料將包含在下載的 Excel 報表中。"
                        )
                    else:
                        st.info(f"無符合資料（沒有金額兩個 Top {_pct_used}% 皆非的 SKU）")
                with _tab_objs[4]:
                    _vtop_df = _yes(raw_df, _site_value_col)
                    if _vtop_df is not None and not _vtop_df.empty:
                        st.dataframe(_style_compare(_vtop_df.head(200)), width='stretch', hide_index=True)
                        st.caption(
                            f"共 {len(_vtop_df):,} 個 SKU 屬 {_site} 金額 Top {_pct_used}%（{_window_used}）；"
                            "僅顯示前 200 筆，完整資料將包含在下載的 Excel 報表中。"
                        )
                    else:
                        st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            _hk_time_site = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            _dl_suffix = f"_Top{_pct_used}" + (f"_{_window_used}" if _value_ok and _window_used else "")
            st.download_button(
                label=f"📥 下載店舖精簡SKU報表（{_scope}、Top {_pct_used}%{('、' + _window_used) if _value_ok and _window_used else ''}）(.xlsx)",
                data=download_button_data(excel_data),
                file_name=(
                    f"I14 店舖精簡SKU模式_{_site_tag}{_dl_suffix}"
                    f"{'_多店群組' if _is_group else '_指定店舖'}"
                    f"{'_整合' if _consolidated else ''}{_basis_suffix}_{_hk_time_site}.xlsx"
                ),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
                key="dl_bottom_shopslimsite",
            )

        # 兩變體共用同一份結果；輸出模式須與當前模式一致，避免切換模式後顯示另一變體的舊結果
        if (
            mode in _RAW_CONVERT_MODES
            and st.session_state.rawc_processed
            and st.session_state.get("rawc_output_mode") == mode
        ):
            raw_df = st.session_state.rawc_raw_df
            excel_data = st.session_state.rawc_excel_data

            st.markdown(f'<div class="section-banner"><h3>🧾 {mode}結果</h3></div>', unsafe_allow_html=True)
            _rawc_rows = len(raw_df) if raw_df is not None else 0
            _rawc_cols = len(raw_df.columns) if raw_df is not None else 0
            render_result_context_bar(
                mode_name=mode,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"輸出規模：{_rawc_rows:,} 列 × {_rawc_cols} 欄",
                    "已移除 Value 金額欄" if mode == _RAW_CONVERT_NO_VALUE_MODE else "保留全部欄位（含 Value）",
                    "已解析 SKU Desc & Shop Name",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_prefix = (
                "I14 RAW 明細轉化 (不含 Value)"
                if mode == _RAW_CONVERT_NO_VALUE_MODE
                else "I14 RAW 明細轉化"
            )
            _top_download_button(excel_data, _top_prefix, "dl_top_rawc")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            render_table_guide_card(
                "清理後 RAW 明細（已拆出 SKU Desc 與 Shop Name）",
                sheet_name="RAW",
                granularity="每行 ＝ 1 間店舖 × 1 個 SKU（全量不篩選）",
                audience="前線轉發或進階樞紐分析",
                scope_text=f"預覽前 200 筆／共 {_rawc_rows:,} 筆（完整見 Excel）",
            )
            if raw_df is not None and not raw_df.empty:
                st.dataframe(raw_df.head(200).rename(columns=_display_safety_header), width='stretch')
            else:
                st.info("無符合資料")

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)

            hk_time = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            download_name = f"{_top_prefix}_{hk_time}.xlsx"

            st.download_button(
                label=f"📥 下載{mode}報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width='stretch',
            )

        if mode == _SKU_ASSORTMENT_MODE and st.session_state.assort_processed:
            _bundle = st.session_state.assort_bundle or {}
            _ast = _bundle.get("stats") or {}
            excel_data = st.session_state.assort_excel_data
            _w_lbl = str(_ast.get("window_label") or "")
            _dl_prefix = f"I14 Shop Nature SKU結構分析_{_w_lbl}" if _w_lbl else "I14 Shop Nature SKU結構分析"

            st.markdown(
                f'<div class="section-banner"><h3>🏬 Shop Nature SKU 結構與估算 GMROI 分析摘要（視窗 {_w_lbl}）</h3></div>',
                unsafe_allow_html=True,
            )
            render_result_context_bar(
                mode_name=_SKU_ASSORTMENT_MODE,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"銷售視窗：{_w_lbl}" if _w_lbl else "銷售視窗：三期",
                    f"庫存平均：{int(_ast.get('stock_snapshots_used', 0))} 期快照",
                    f"核心線：{int(round(float(_ast.get('core_pct', 0.80))*100))}% · GMROI 門檻：{float(_ast.get('min_gmroi', 1.0)):.2f}",
                    "管理層內部專用（含成本與估算毛利）",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, _dl_prefix, "dl_top_assort")

            _cut_pct = _ast.get("cut_pct_hi")
            _cut_pct_txt = f"{_cut_pct * 100:.1f}%" if (_cut_pct is not None and not pd.isna(_cut_pct)) else "—"
            _a_cards_1 = [
                ("現有活躍 SKU 數", f"{int(_ast.get('active_skus', 0)):,}", f"總計 {int(_ast.get('total_skus', 0)):,}（停售 {int(_ast.get('discontinued_skus', 0)):,}；PL {int(_ast.get('pl_active_skus', 0)):,}）", "#3b82f6"),
                ("建議理想 SKU 區間", f"{int(_ast.get('ideal_lo', 0)):,} – {int(_ast.get('ideal_hi', 0)):,}", f"由各 MCH2 精確加總（含 +{int(round(float(_ast.get('new_sku_buffer_pct', 0.12)) * 100))}% 新品額度）", "#10b981"),
                ("區域／Nature限定 SKU", f"{int(_ast.get('regional_skus', 0)):,}", f"單一 Nature 佔銷 ≥80%｜其他 Nature 錯配庫存 ${float(_ast.get('regional_misalloc_stock_cm', 0.0)):,.0f}", "#8b5cf6"),
                ("長尾現有庫存成本 (CM)", f"${float(_ast.get('tail_stock_cm', 0.0)):,.0f}", f"長尾精簡候選 {int(_ast.get('tail_skus', 0)):,} 個（建議精簡 {_cut_pct_txt}）", "#ef4444"),
            ]
            _acols_1 = st.columns(4)
            for _col, (_title, _val, _desc, _color) in zip(_acols_1, _a_cards_1):
                _c_hex = harmonize_metric_color(_color)
                with _col:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: {_c_hex};">
                        <div class="metric-title">{_title}</div>
                        <div class="metric-value" style="color: {_c_hex};">{_val}</div>
                        <div class="metric-desc">{_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)

            def _fmt_num(v, fmt="{:.2f}", empty="—"):
                return fmt.format(v) if (v is not None and not pd.isna(v)) else empty

            def _fmt_pct(v):
                return f"{v * 100:.1f}%" if (v is not None and not pd.isna(v)) else "—"

            _a_cards_2 = [
                ("全線估算 GMROI (含D001)", _fmt_num(_ast.get("gmroi_full")), "主指標：年化估算 GP ÷ 平均全線庫存成本", "#0ea5e9"),
                ("店舖估算 GMROI (對照)", _fmt_num(_ast.get("gmroi_shop")), "不含 D001 倉庫庫存之純店舖口徑對照", "#6366f1"),
                ("全公司估算 GP%", _fmt_pct(_ast.get("est_gp_pct")), f"年化估算 GP ${_ast.get('ann_est_gp', 0.0):,.0f}" if pd.notna(_ast.get("ann_est_gp")) else "缺庫存金額或銷售額，無法推算", "#14b8a6"),
                ("Private Label vs 非 PL GP%", f"{_fmt_pct(_ast.get('pl_gp_pct'))} vs {_fmt_pct(_ast.get('non_pl_gp_pct'))}", f"全線 GMROI：PL {_fmt_num(_ast.get('pl_gmroi_full'))} vs 非 PL {_fmt_num(_ast.get('non_pl_gmroi_full'))}", "#f97316"),
            ]
            _acols_2 = st.columns(4)
            for _col, (_title, _val, _desc, _color) in zip(_acols_2, _a_cards_2):
                _c_hex = harmonize_metric_color(_color)
                with _col:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: {_c_hex};">
                        <div class="metric-title">{_title}</div>
                        <div class="metric-value" style="color: {_c_hex};">{_val}</div>
                        <div class="metric-desc">{_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)

            st.caption(
                f"📌 口徑說明：估算 GP 由系統移動平均單位成本（Shop Stock Value ÷ Qty）反推，屬前台毛利（未含供應商後返）；"
                f"各分組 GMROI 採「全組年化估算 GP 合計 ÷ 全組平均庫存成本合計」加權計算（本次使用 {int(_ast.get('stock_snapshots_used', 0))} 期庫存快照平均）。"
            )

            _atab_nat, _atab_nm, _atab_reg, _atab1, _atab2, _atab3, _atab4, _atab5, _atab_guide = st.tabs([
                "⭐ Shop Nature 總覽（建議先看）",
                "🔀 Nature × MCH2",
                "📍 區域限定與錯配庫存",
                "🏷️ Adj. SST（PL 優先）",
                "📂 Cate (Adj. MCH1)",
                "📦 MCH (MCH2)",
                "🧩 MCH × Adj. SST",
                "📋 SKU 保留明細",
                "📘 GMROI 與參數說明",
            ])

            with _atab_nat:
                render_table_guide_card(
                    "各 Shop Nature（Tourist／Mix／Non Tourist）理想 SKU 寬度與店舖估算 GMROI",
                    sheet_name="Shop Nature 總覽",
                    granularity="每行 ＝ 1 類 Shop Nature 彙總",
                    audience="管理層檢視三類店舖寬度與資本回報",
                    scope_text="全線 Tourist / Mix / Non Tourist 彙總",
                )
                st.dataframe(_bundle.get("nature_summary_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _atab_nm:
                _nm_df = _bundle.get("nature_mch2_df", pd.DataFrame())
                render_table_guide_card(
                    "Shop Nature × MCH2 寬度對比",
                    sheet_name="Shop Nature × MCH2",
                    granularity="每行 ＝ 1 個 Shop Nature × MCH2 組合",
                    audience="品類主管比較各區店舖在各中類的 SKU 寬度",
                    scope_text=f"預覽前 300 列／共 {len(_nm_df):,} 列（完整見 Excel）" if len(_nm_df) > 300 else f"共 {len(_nm_df):,} 列",
                )
                st.dataframe(_nm_df.head(300), width="stretch", hide_index=True)

            with _atab_reg:
                _reg_df = _bundle.get("regional_sku_df", pd.DataFrame())
                render_table_guide_card(
                    "區域／Nature限定 SKU 與其他 Nature 錯配庫存",
                    sheet_name="區域／Nature限定 SKU",
                    granularity="每行 ＝ 1 個單一 Nature 佔銷 ≥ 80% 的 SKU",
                    audience="管理層／採購收縮鋪貨範圍而非全線淘汰",
                    scope_text=f"共 {len(_reg_df):,} 個 SKU（錯配庫存成本合計 ${float(_ast.get('regional_misalloc_stock_cm', 0.0)):,.0f}）",
                )
                st.dataframe(_reg_df.head(300), width="stretch", hide_index=True)

            with _atab1:
                st.markdown("##### ① Private Label vs 非 Private Label 總覽")
                st.dataframe(_bundle.get("pl_compare_df", pd.DataFrame()), width="stretch", hide_index=True)
                st.markdown("##### ② 各 Adj. SST 明細分析")
                st.dataframe(_bundle.get("sst_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _atab2:
                st.markdown("##### 各 Cate（Adj. MCH1）理想 SKU 數量與全線估算 GMROI")
                st.caption("註：各 Cate 的「建議理想 SKU 下限／上限」由下屬 MCH2 精確加總，保證 MCH2 合計＝Cate 合計＝全公司總計。")
                st.dataframe(_bundle.get("cate_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _atab3:
                st.markdown("##### 各 MCH（MCH2）理想 SKU 數量、Pareto 分界與管理行動建議")
                st.dataframe(_bundle.get("mch2_df", pd.DataFrame()), width="stretch", hide_index=True)

            with _atab4:
                st.markdown("##### MCH2 × Adj. SST 交叉矩陣（哪類商品結構與定位應保留／精簡）")
                _cross_df = _bundle.get("cross_df", pd.DataFrame())
                st.dataframe(_cross_df.head(300), width="stretch", hide_index=True)
                if len(_cross_df) > 300:
                    st.caption(f"僅預覽前 300 列，完整 {len(_cross_df):,} 列見匯出 Excel。")

            with _atab5:
                st.markdown("##### 全公司 SKU 保留建議明細（每 SKU 一列，MC 欄保留作細項參考）")
                _sku_df = _bundle.get("sku_df", pd.DataFrame())
                _fc1, _fc2 = st.columns([2, 1])
                with _fc1:
                    _tier_pick = st.multiselect(
                        "篩選保留分級",
                        options=_ASSORT_TIER_ORDER,
                        default=_ASSORT_TIER_ORDER,
                        key="assort_tier_filter",
                    )
                with _fc2:
                    _pl_only_pick = st.selectbox(
                        "篩選 Private Label",
                        options=["全部", "只看 Private Label", "只看非 Private Label"],
                        index=0,
                        key="assort_pl_filter",
                    )
                _view_sku = _sku_df
                if not _view_sku.empty:
                    if _tier_pick:
                        _view_sku = _view_sku[_view_sku["保留分級"].isin(_tier_pick)]
                    if _pl_only_pick == "只看 Private Label":
                        _view_sku = _view_sku[_view_sku["是否 Private Label"] == "是"]
                    elif _pl_only_pick == "只看非 Private Label":
                        _view_sku = _view_sku[_view_sku["是否 Private Label"] == "否"]
                st.dataframe(_view_sku.head(300), width="stretch", hide_index=True)
                st.caption(f"篩選後共 {len(_view_sku):,} 個 SKU（預覽前 300 筆；完整 {len(_sku_df):,} 個 SKU 見匯出 Excel）。")

            with _atab_guide:
                render_gmroi_guide_streamlit(
                    st,
                    core_pct=float(_ast.get("core_pct", 0.80)),
                    knee_pct=float(_ast.get("knee_pct", 0.95)),
                    min_monthly_qty_per_shop=float(_ast.get("min_monthly_qty_per_shop", 1.0)),
                    min_gmroi=float(_ast.get("min_gmroi", 1.0)),
                )

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            _hk_assort = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            st.download_button(
                label="📥 下載 Shop Nature SKU 結構與估算 GMROI 報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=f"{_dl_prefix}_{_hk_assort}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
                key="dl_bottom_assort",
            )

        if mode == _GMROI_SAFETY_MODE and st.session_state.gmroi_ss_processed:
            _gb = st.session_state.gmroi_ss_bundle or {}
            _gst = _gb.get("stats") or {}
            excel_data = st.session_state.gmroi_ss_excel_data
            _gw_lbl = str(_gst.get("window_label") or "")
            _g_dl_prefix = f"I14 GMROI Safety Review_{_gw_lbl}" if _gw_lbl else "I14 GMROI Safety Review"

            st.markdown(
                f'<div class="section-banner"><h3>💰 GMROI Safety Review 分析摘要（視窗 {_gw_lbl}）</h3></div>',
                unsafe_allow_html=True,
            )
            render_result_context_bar(
                mode_name=_GMROI_SAFETY_MODE,
                file_name=st.session_state.get("_ui_file_name"),
                valid_rows=st.session_state.get("_ui_valid_rows"),
                param_chips=[
                    f"規模：{int(_gst.get('total_skus', 0)):,} SKU × {int(_gst.get('total_shops', 0)):,} 店",
                    f"目標 GMROI：{float(_gst.get('target_gmroi', 2.5)):.2f}x",
                    "GMROI DOS 封頂：開啟" if _gst.get("enable_gmroi_cap", True) else "GMROI DOS 封頂：關閉",
                    "管理層／RP／Buyer 專用（店舖清單已隱藏成本）",
                ],
                blocked_qty=st.session_state.get("_ui_blocked_qty", 0),
            )
            _top_download_button(excel_data, _g_dl_prefix, "dl_top_gmroi_ss")

            def _g_fmt_num(v, fmt="{:.2f}", empty="—"):
                return fmt.format(v) if (v is not None and not pd.isna(v)) else empty

            def _g_fmt_pct(v):
                return f"{v * 100:.1f}%" if (v is not None and not pd.isna(v)) else "—"

            _g_cards_1 = [
                ("全線估算 GMROI (含D001)", _g_fmt_num(_gst.get("gmroi_full")), f"綜合毛利率 {_g_fmt_pct(_gst.get('blended_gp_pct'))}｜店舖對照 {_g_fmt_num(_gst.get('gmroi_shop'))}", "#0ea5e9"),
                ("觸發紅燈 SKU 數", f"{int(_gst.get('red_flag_skus', 0)):,}", f"共 {int(_gst.get('total_skus', 0)):,} 隻 SKU（1A: {_gst.get('alert_1a_skus', 0)}｜1B: {_gst.get('alert_1b_skus', 0)}）", "#ef4444"),
                ("GMROI 封頂觸發列數", f"{int(_gst.get('cap_hit_rows', 0)):,}", f"封頂節省 {int(_gst.get('cap_saved_units', 0)):,} 件 Safety", "#8b5cf6"),
                ("預估 Safety 調整資金", f"${float(_gst.get('net_fund_change_hkd', 0.0)):+,.0f}", f"Safety 淨調整 {int(_gst.get('net_safety_change', 0)):+,} 件（負數代表釋放資金）", "#10b981"),
            ]
            _gcols_1 = st.columns(4)
            for _col, (_title, _val, _desc, _color) in zip(_gcols_1, _g_cards_1):
                _c_hex = harmonize_metric_color(_color)
                with _col:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: {_c_hex};">
                        <div class="metric-title">{_title}</div>
                        <div class="metric-value" style="color: {_c_hex};">{_val}</div>
                        <div class="metric-desc">{_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)

            _g_cards_2 = [
                ("警示 1A / 1B（快流缺貨）", f"{int(_gst.get('alert_1a_skus', 0)) + int(_gst.get('alert_1b_skus', 0)):,}", f"1A D001有貨(RP)：{_gst.get('alert_1a_skus', 0)}｜1B 見底(Buyer)：{_gst.get('alert_1b_skus', 0)}", "#dc2626"),
                ("警示 2（低 GP 超 DOS）", f"{int(_gst.get('alert_2_skus', 0)):,}", "低毛利快流實際 DOS 超出目標 GMROI 上限", "#f97316"),
                ("警示 3（高 GP 慢流高 Safety）", f"{int(_gst.get('alert_3_skus', 0)):,}", "高毛利慢流高 Safety 低周轉，建議收緊", "#d97706"),
                ("警示 4（店舖積壓但倉見底）", f"{int(_gst.get('alert_4_skus', 0)):,}", f"D001 緩衝池不足且店舖兩極錯配｜Buyer 需跟進 {_gst.get('buyer_action_skus', 0)} 隻", "#6366f1"),
            ]
            _gcols_2 = st.columns(4)
            for _col, (_title, _val, _desc, _color) in zip(_gcols_2, _g_cards_2):
                _c_hex = harmonize_metric_color(_color)
                with _col:
                    st.markdown(f"""
                    <div class="metric-card" style="border-left-color: {_c_hex};">
                        <div class="metric-title">{_title}</div>
                        <div class="metric-value" style="color: {_c_hex};">{_val}</div>
                        <div class="metric-desc">{_desc}</div>
                    </div>
                    """, unsafe_allow_html=True)

            _g_om_df = _gb.get("om_consult_summary_df")
            if _g_om_df is not None and not _g_om_df.empty:
                _render_ssr_om_consult_notice(_g_om_df)

            _g_top_n = int(_gst.get("top_red_flags_n", 30))
            _gt1, _gt2, _gt3, _gt4, _gt5, _gt6, _gt7 = st.tabs([
                f"🚨 紅燈異常總覽 Top {_g_top_n}",
                "📊 SKU級 GMROI 與 D001",
                "👥 Buyer 與類別彙總",
                "🛒 Buyer 行動清單",
                "🏬 店舖行動清單（不含成本）",
                "📋 SKU×Shop Safety 明細",
                "📘 工作表用途與規則說明",
            ])

            with _gt1:
                _rf_df = _gb.get("red_flag_top_df", pd.DataFrame())
                render_table_guide_card(
                    f"紅燈異常總覽 Top {_g_top_n}",
                    sheet_name=f"紅燈異常總覽 Top {_g_top_n}",
                    granularity="每行 ＝ 1 隻觸發風險警示的高影響 SKU",
                    audience="RP Team ＋ Buyer 月初聯合對數拍板",
                    scope_text=f"顯示前 {len(_rf_df):,} 隻（全批共 {int(_gst.get('red_flag_skus', 0)):,} 隻紅燈 SKU）",
                )
                st.dataframe(_rf_df, width="stretch", hide_index=True)

            with _gt2:
                _sk_df = _gb.get("sku_summary_df", pd.DataFrame())
                render_table_guide_card(
                    "SKU 級 GMROI、目標 DOS 上限與 D001 緩衝池摘要",
                    sheet_name="SKU級 GMROI與D001摘要",
                    granularity="每行 ＝ 1 隻 SKU（匯總全線店舖與 D001 倉庫）",
                    audience="管理層／採購／RP（含成本與毛利，勿轉發店舖）",
                    scope_text=f"共 {len(_sk_df):,} 隻 SKU",
                )
                _gf1, _gf2 = st.columns(2)
                with _gf1:
                    _g_role_pick = st.multiselect("篩選商品定位", options=GMROI_ROLE_ORDER, default=GMROI_ROLE_ORDER, key="gmroi_ss_role_f")
                with _gf2:
                    _g_red_only = st.checkbox("只看觸發紅燈警示 SKU", value=False, key="gmroi_ss_red_only")
                _sk_view = _sk_df
                if not _sk_view.empty:
                    if _g_role_pick:
                        _sk_view = _sk_view[_sk_view["商品定位"].isin(_g_role_pick)]
                    if _g_red_only:
                        _sk_view = _sk_view[_sk_view["觸發警示數"] > 0]
                st.dataframe(_sk_view.head(300), width="stretch", hide_index=True)
                st.caption(f"篩選後共 {len(_sk_view):,} 隻 SKU（預覽前 300 筆；完整見匯出 Excel）。")

            with _gt3:
                render_table_guide_card(
                    "Buyer、商品定位與類別（Adj. MCH1 × MCH2）加權彙總",
                    sheet_name="Buyer與類別彙總",
                    granularity="各分組彙總列（Blended GP% 與 GMROI 均採加權口徑）",
                    audience="管理層與採購主管檢視毛利組合與資金效率",
                )
                st.markdown("##### ① 按 Buyer 彙總")
                st.dataframe(_gb.get("buyer_summary_df", pd.DataFrame()), width="stretch", hide_index=True)
                st.markdown("##### ② 按商品定位彙總")
                st.dataframe(_gb.get("role_summary_df", pd.DataFrame()), width="stretch", hide_index=True)
                st.markdown("##### ③ 按 Adj. MCH1 × MCH2 彙總")
                st.dataframe(_gb.get("category_summary_df", pd.DataFrame()).head(300), width="stretch", hide_index=True)

            with _gt4:
                _ba_df = _gb.get("buyer_action_df", pd.DataFrame())
                render_table_guide_card(
                    "Buyer 行動清單",
                    sheet_name="Buyer行動清單",
                    granularity="每行 ＝ 1 隻需 Buyer 介入的紅燈 SKU",
                    audience="採購部 Buyer 跟進追貨（1B）、煞停 PO（2）或促銷清貨（3）",
                    scope_text=f"共 {len(_ba_df):,} 隻 SKU",
                )
                st.dataframe(_ba_df.head(300), width="stretch", hide_index=True)

            with _gt5:
                _sa_df = _gb.get("shop_action_df", pd.DataFrame())
                render_table_guide_card(
                    "店舖行動清單（已隱藏單位成本與毛利敏感欄位）",
                    sheet_name="店舖行動清單",
                    granularity="每行 ＝ 1 間店舖 × 1 隻需調整 Safety 或補派／調撥的 SKU",
                    audience="營運／店舖／OM（可直接派發，不含成本）",
                    scope_text=f"共 {len(_sa_df):,} 列（預覽前 300 筆）",
                )
                st.dataframe(_sa_df.head(300), width="stretch", hide_index=True)

            with _gt6:
                _dt_df = _gb.get("detail_df", pd.DataFrame())
                render_table_guide_card(
                    "SKU × Shop Safety 調整完整明細",
                    sheet_name="SKU×Shop Safety明細",
                    granularity="每行 ＝ 1 間店舖 × 1 隻 SKU",
                    audience="RP Team 進階核數與系統匯入對帳",
                    scope_text=f"共 {len(_dt_df):,} 列（預覽前 200 筆）",
                )
                st.dataframe(_dt_df.head(200).rename(columns=_display_safety_header), width="stretch", hide_index=True)

            with _gt7:
                render_gmroi_safety_quick_guide(
                    st,
                    target_gmroi=float(_gst.get("target_gmroi", 2.5)),
                    store_dos_share=float(_gst.get("store_dos_share", 0.25)),
                    store_cap_min_days=float(_gst.get("store_cap_min_days", 4.0)),
                )
                st.markdown("---")
                st.markdown("""
### 📑 Excel 7 張工作表用途說明
1. **`說明與工作表指引`**：列出本次執行參數、GMROI DOS 反推公式、4 大紅燈門檻、RP / Buyer / 店舖三方月度分工與所有工作表用途導讀。
2. **`紅燈異常總覽 Top N`**：聚焦最急迫的 Top 20–30 紅燈 SKU，明確區分 **1A (D001有貨-RP補派)** 與 **1B (D001見底-Buyer追貨)**、**2 (低GP超DOS上限)**、**3 (高GP慢流高Safety)**、**4 (店舖積壓倉見底)**。
3. **`SKU級 GMROI與D001摘要`**：逐隻 SKU 呈現反推單位成本、估算 GP%、全線／店舖估算 GMROI、實際 vs 目標 DOS、D001 緩衝池佔比及封頂節省件數。
4. **`Buyer與類別彙總`**：以加權口徑彙總各 Buyer、商品定位及 `Adj. MCH1 × MCH2` 的綜合毛利率（Blended GP%）與全線 GMROI。
5. **`Buyer行動清單`**：只列需採購部介入的紅燈 SKU（附「Buyer 回覆／決定」與「預計完成日」空白欄）。
6. **`店舖行動清單`**：只列需調整 Safety 或補派／調撥的店舖明細，**已自動隱藏單位成本、GP% 與毛利欄位**（`HB87／HC72／HB41` 加大 Safety 會提示先向 OM 查詢）。
7. **`SKU×Shop Safety明細`**：完整逐店 Safety 計算明細，並列原 Safety 建議、GMROI 店舖上限（件）、最終建議 Safety 與銷量存貨分類。
                """)

            st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
            _hk_gmroi_ss = datetime.now(ZoneInfo("Asia/Hong_Kong")).strftime("%Y%m%d_%H%M")
            st.download_button(
                label="📥 下載 GMROI Safety Review 報表 (.xlsx)",
                data=download_button_data(excel_data),
                file_name=f"{_g_dl_prefix}_{_hk_gmroi_ss}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
                key="dl_bottom_gmroi_ss",
            )
else:
    st.markdown("""
    <div class="custom-card" style="text-align: center; padding: 2rem 1.5rem; margin-top: 0.5rem;">
        <div style="font-size: 2.2rem; margin-bottom: 0.4rem;">📂</div>
        <h4 style="margin: 0 0 0.4rem 0; color: #0f172a; font-size: 1.05rem;">請先於上方上傳 By SKUxShop 原始 Excel 檔案 (.xlsx)</h4>
        <p style="margin: 0; color: #64748b; font-size: 0.86rem; line-height: 1.6;">
            上傳成功後，系統將自動檢核必要欄位、顯示對應模式的參數選項與即時分析儀表板。<br>
            如需查閱各模式的核心計算規則與必要欄位清單，請點擊左側選單的「<b>📖 使用說明</b>」。
        </p>
    </div>
    """, unsafe_allow_html=True)

# 8. 同步最終工作狀態與底部頁尾資訊
_sync_live_chrome()
st.markdown("<hr class='custom-divider'>", unsafe_allow_html=True)
st.markdown(
    '<div style="text-align: center; color: #64748b; font-size: 0.8rem; padding: 10px 0;">'
    '<b>I14 報表轉換與分析系統</b> &nbsp;&nbsp;•&nbsp;&nbsp; '
    f'v{__version__} &nbsp;&nbsp;•&nbsp;&nbsp; Developed by Ricky Yue'
    '</div>',
    unsafe_allow_html=True,
)




