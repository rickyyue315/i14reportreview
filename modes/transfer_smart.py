# -*- coding: utf-8 -*-
"""智能情景調撥模式（Smart Reallocation）：參考 KiLo Reallocation 與 I14 欄位設計。

核心能力：
1. 按 SKU 自動偵測 D001 倉庫存量（``D001 Net Stock Qty (CM)`` vs 自訂門檻 ``d001_threshold``，預設 0），
   結合用家策略自動分流為三大情景（亦可手動鎖定單一情景試算）：
   - **情景 1（D001 有貨 — 嚴守 Safety 均衡調撥）**：
     低銷多貨店調往存貨緊張店作水位拉平（平均分配）；**調出後「總可用庫存（淨庫存＋在途）」
     絕不低於 ``Adj. Safety Stock``**，避免調出後又觸發自動返貨。
   - **情景 2（D001 無貨 — 破 Safety 均衡調撥）**：
     倉庫無返貨來源，解除 Safety 硬鎖，改按池內均衡周轉天數作水位拉平；有銷量低銷 RF 店
     預設保留最低陳列保底 **2 件**（可調 0–5 件），90 日真零銷售 RF 店預設全數轉出（新品除外）。
   - **情景 3（D001 無貨 — 集中銷售調撥）**：
     無銷售店舖全數轉出（新品保護可開關），低銷售店舖按 Safety／銷量盡量轉出（預設「標準集中」，
     另可選「極致集中」），集中火力配予高銷量 RF 店舖（銜接 ``transfer_rules.py`` 集中選店規則）。
2. **雙軌同時計算「同 OM」與「跨 OM（同 OM 優先）」**：
   - **方案 A（同 OM 版）**＝僅執行 Phase 1（同 SKU × 同 OM 內部配對）。
   - **方案 B（跨 OM 版・同 OM 優先）**＝100% 沿用方案 A 作為 Phase 1（標記「同OM優先」），
     再以 Phase 1 結束後剩餘可轉出量補足 Phase 1 剩餘需求缺口作為 Phase 2（標記「跨OM補足」）。
   - 兩套方案同一次計算輸出，並附 KPI 對比摘要、OM 互調矩陣、SKU 對比總表與待跟進風險清單。
3. **硬性營運守衛**：
   - 澳門／香港邊界：``HD*`` 店舖不可調往香港（``HA*``／``HB*``／``HC*``），
     ``OM = Windy`` 來源只限調往 ``Windy`` 店舖。
   - **可選放行「允許澳門調貨至香港」**（預設關閉，``allow_macau_to_hk``）：針對澳門存貨
     大幅落後、需由澳門調回香港的 SKU，可選擇性放寬上述澳門→香港邊界（可再以
     ``macau_to_hk_skus`` 限定只限指定 SKU；留空＝全部 SKU）；其餘守衛不變。
   - 單一角色守衛：同 SKU 內任何店舖不可同時為轉出與接收方。
   - 最高銷量保護：同 SKU 最高銷量 RF 店不作轉出來源；ND 店只作轉出、永不接收；0 銷量店不接收。
   - ``Shop Blocked Qty (CM)`` 沿用 ``_clean_dataframe`` 自動扣減；``Site Code × SKU`` 重複列即停止計算。
   - 後處理消除單件碎片與避免來源剩 1 件（嚴格加設 Cap Guard，確保情景 1 零違規）。

只引用 ``modes.common``、``modes.transfer_p90d`` 與 ``transfer_rules``，不引入循環引用。
"""
from __future__ import annotations

import math
import re
from io import BytesIO
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import Workbook

import transfer_rules as _rules
from modes.common import (
    _clean_dataframe,
    _compute_raw_extra_columns,
    _normalize_ref_date,
    _parse_launch_dates,
    _resolve_column_name,
    _safe_default_series,
    _safe_numeric,
    _safe_sku,
    _write_guide_sheet,
    validate_input,
)
from modes.transfer_p90d import (
    _TRANSFER_MCH1_COL,
    _TRANSFER_RP_ND,
    _TRANSFER_RP_RF,
    _apply_mch_filter,
    _first_nonblank,
    _mch_excluded_warning,
    _mode_nonblank,
    _text_column,
    _with_total_row,
    _write_transfer_table,
    build_mch_options,
)
from modes.openrouter_decisions import (
    DECISION_MODEL_FALLBACK,
    DECISION_MODEL_FREE_DEFAULT,
    build_deidentified_sku_state,
    evaluate_skus_with_openrouter,
    resolve_openrouter_api_key,
)

__all__ = [
    "SMART_TRANSFER_MODE_NAME",
    "SMART_RUN_MODE_LABELS",
    "SMART_OOS_STRATEGY_LABELS",
    "SMART_S3_INTENSITY_LABELS",
    "SMART_SALES_BASIS_LABELS",
    "SMART_SCENARIO_S1",
    "SMART_SCENARIO_S2",
    "SMART_SCENARIO_S3",
    "SMART_SCENARIO_S4",
    "smart_run_mode_label",
    "smart_oos_strategy_label",
    "smart_s3_intensity_label",
    "smart_sales_basis_label",
    "parse_priority_sites",
    "parse_sku_list",
    "build_smart_mch_options",
    "transform_smart_transfer",
    "generate_excel_smart_transfer",
]

# ─── 模式名稱與常數 ────────────────────────────────────────────────────────────

SMART_TRANSFER_MODE_NAME = "智能情景調撥 (轉貨模式)"

_SMART_REQUIRED = [
    "Site Code",
    "SKU",
    "Sold Qty (P90D)",
    "Shop Stock Qty (CM)",
    "RP Type",
    "Adj. Safety Stock",
]

_SMART_D001_NET_COL = "D001 Net Stock Qty (CM)"
_SMART_D001_PO_COL = "D001 On Order PO Qty (CM)"
_SMART_PO_COL = "Shop On Order PO Qty (CM)"
_SMART_PENDING_COL = "Shop Pending Receive"
_SMART_PENDING_ALT_COL = "Shop Pending Receive (±7 days)"
_SMART_LM_COL = "Shop Stock Qty (LM)"
_SMART_LLM_COL = "Shop Stock Qty (LLM)"
_SMART_LAUNCH_COL = "Launch Date"
_SMART_M1_SALES_COL = "Sold Qty (M-1)"
_SMART_MTD_SALES_COL = "Sold Qty (CM - MTD)"
_SMART_NEW_PRODUCT_DAYS = 90

# 運行方式與情景代碼
SMART_RUN_AUTO = "auto"
SMART_RUN_S1 = "s1"
SMART_RUN_S2 = "s2"
SMART_RUN_S3 = "s3"
SMART_RUN_S4 = "s4"

SMART_RUN_MODE_LABELS = {
    SMART_RUN_AUTO: "全自動情景分流（按 D001 存量自動切換情景 1 與無貨情景）",
    SMART_RUN_S1: "鎖定情景 1（D001 有貨 — 嚴守 Safety 均衡調撥）",
    SMART_RUN_S2: "鎖定情景 2（D001 無貨 — 破 Safety 均衡調撥）",
    SMART_RUN_S3: "鎖定情景 3（D001 無貨 — 集中銷售調撥）",
    SMART_RUN_S4: "鎖定情景 4（D001 無貨 — 均分件數，不看銷量）",
}

SMART_OOS_BALANCE = "balance"
SMART_OOS_CONCENTRATE = "concentrate"
SMART_OOS_EQUAL_QTY = "equal_qty"
SMART_OOS_STRATEGY_LABELS = {
    SMART_OOS_BALANCE: "平均分配（情景 2：破 Safety 水位拉平，低銷店留保底）",
    SMART_OOS_CONCENTRATE: "集中銷售（情景 3：零銷全出、低銷盡出，集中予高銷店）",
    SMART_OOS_EQUAL_QTY: "均分件數（情景 4：不看銷量按件數拉平，達上限件數不接收）",
}

SMART_S3_STANDARD = "standard"
SMART_S3_AGGRESSIVE = "aggressive"
SMART_S3_INTENSITY_LABELS = {
    SMART_S3_STANDARD: "標準集中（無銷全出；低銷按 Safety 折讓與 7 日銷量保留其餘轉出）",
    SMART_S3_AGGRESSIVE: "極致集中（只鎖定 Top 高銷店，其餘非新品店舖盡量清出）",
}

SMART_SALES_P90D = "p90d"
SMART_SALES_RECENT = "recent"
SMART_SALES_BASIS_LABELS = {
    SMART_SALES_P90D: "90 日穩定銷量（Sold Qty (P90D) ÷ 90）",
    SMART_SALES_RECENT: "近期銷量（Sold Qty (M-1) + Sold Qty (CM - MTD)）",
}

SMART_SCENARIO_S1 = "情景1：D001有貨-嚴守Safety均衡"
SMART_SCENARIO_S2 = "情景2：D001無貨-破Safety均衡"
SMART_SCENARIO_S3 = "情景3：D001無貨-集中銷售"
SMART_SCENARIO_S4 = "情景4：D001無貨-均分件數(不看銷量)"

_PHASE_SAME_OM = "同OM優先"
_PHASE_CROSS_OM = "跨OM補足"

_NATURE_PRIORITY = {"tourist": 0, "mix": 1, "non tourist": 2}

# 預設參數
_DEFAULT_D001_THRESHOLD = 0
_DEFAULT_TARGET_DAYS = 14
_DEFAULT_BALANCE_CAP_DAYS = 30
_DEFAULT_S2_MIN_KEEP = 2
_DEFAULT_S2_ZERO_KEEP = 0
_DEFAULT_S2_SURPLUS_BUFFER = 1.20
_DEFAULT_S3_CAP_DAYS = 30
_DEFAULT_S4_MAX_QTY = 10
_DEFAULT_RECENT_DAYS = 45

# 集中選店政策（與 I14 TRANSFER_RULES_SPEC.md 一致）
_SMART_CONCENTRATE_POLICY = _rules.ReceiverPolicy(
    per_shop_target=3,
    target_by_category={"0302": 4},
    cap_from=10,
    base_cap=5,
    cap_step=30,
    min_per_receiver=2,
)

# ─── 輸出欄位定義 ──────────────────────────────────────────────────────────────

_SMART_PLAN_COLUMNS = [
    "套用情景",
    "調撥階段",
    "轉出 Site Code",
    "轉出 Shop Name",
    "轉出店 OM",
    "轉出店 Shop Nature",
    "轉出店 RP Type",
    "轉出店銷量 (口徑)",
    "轉出店 Safety Stock (現時)",
    "轉出店淨庫存 (調前)",
    "轉出店在途庫存 (件)",
    "轉出店總可用庫存 (調前)",
    "轉出店可轉出量 (件)",
    "轉貨數量 (件)",
    "轉出店淨庫存 (調後)",
    "轉出店總可用庫存 (調後)",
    "接收 Site Code",
    "接收 Shop Name",
    "接收店 OM",
    "接收店 Shop Nature",
    "接收店銷量 (口徑)",
    "接收店 Safety Stock (現時)",
    "接收店淨庫存 (調前)",
    "接收店在途庫存 (件)",
    "接收店總可用庫存 (調前)",
    "接收店需求 (件)",
    "接收店調前周轉天數",
    "接收店調後總可用庫存",
    "接收店調後周轉天數",
    "Brand",
    "SKU",
    "SKU Desc",
    "Buyer",
    "Adj. MCH1",
    "Supply Source",
    "D001 Net Stock Qty (CM)",
    "來源類型",
    "接收類型",
    "備註",
]

_SMART_COMPARE_COLUMNS = [
    "指標",
    "方案 A：純同 OM",
    "方案 B：跨 OM（同 OM 優先）",
    "跨 OM 增量／變化",
    "說明",
]

_SMART_SKU_COMPARE_COLUMNS = [
    "Brand",
    "SKU",
    "SKU Desc",
    "Buyer",
    "Adj. MCH1",
    "D001 Net Stock Qty (CM)",
    "D001 On Order PO Qty (CM)",
    "套用情景",
    "決策來源",
    "AI 建議情景",
    "AI 信心度",
    "AI 跨OM建議",
    "均衡水位 (日)",
    "總可轉出量 (件)",
    "總需求量 (件)",
    "同OM調撥量 (件)",
    "跨OM增量 (件)",
    "跨OM合計調撥量 (件)",
    "同OM滿足率",
    "跨OM滿足率",
    "滿足率提升",
    "同OM救回0貨店數",
    "跨OM救回0貨店數",
    "同OM單數",
    "跨OM增量單數",
    "建議採納方案",
]

_SMART_SHOP_SUMMARY_COLUMNS = [
    "Site Code",
    "Shop Name",
    "Shop Nature",
    "OM",
    "同OM轉出SKU數",
    "同OM轉出件數",
    "同OM轉出目標店數",
    "同OM接收SKU數",
    "同OM接收件數",
    "跨OM總轉出SKU數",
    "跨OM總轉出件數",
    "跨OM總轉出目標店數",
    "跨OM總接收SKU數",
    "跨OM總接收件數",
    "情景1低於Safety違規數",
]

_SMART_FOLLOWUP_COLUMNS = [
    "提醒類別",
    "套用情景",
    "Brand",
    "SKU",
    "SKU Desc",
    "Buyer",
    "Site Code",
    "Shop Name",
    "OM",
    "RP Type",
    "D001 Net Stock Qty (CM)",
    "D001 On Order PO Qty (CM)",
    "Safety Stock (現時)",
    "可用淨庫存 (件)",
    "在途庫存 (件)",
    "銷量 (口徑)",
    "建議行動",
]

_SMART_MCH_SUMMARY_COLUMNS = [
    "Adj. MCH1",
    "涉及SKU數",
    "總可轉出量 (件)",
    "總需求量 (件)",
    "同OM調撥量 (件)",
    "跨OM增量 (件)",
    "跨OM合計調撥量 (件)",
    "同OM滿足率",
    "跨OM滿足率",
]

_SMART_PCT_COLUMNS = frozenset({"同OM滿足率", "跨OM滿足率", "滿足率提升", "AI 信心度"})
_SMART_DECIMAL_COLUMNS = frozenset({"均衡水位 (日)", "接收店調前周轉天數", "接收店調後周轉天數"})

# 表頭／資料分組底色（與現有轉貨單一致：黃＝轉出與數量、淺藍＝接收、淡紫＝跨 OM 階段）
_HEAD_OUT = "FFD966"
_TINT_OUT = "FFF2CC"
_HEAD_IN = "9DC3E6"
_TINT_IN = "DDEBF7"
_HEAD_META = "E2EFDA"
_TINT_META = "F4FAEE"

_SMART_PLAN_STYLES = {
    "套用情景": (_HEAD_META, _TINT_META),
    "調撥階段": (_HEAD_META, _TINT_META),
    "轉出 Site Code": (_HEAD_OUT, _TINT_OUT),
    "轉出 Shop Name": (_HEAD_OUT, _TINT_OUT),
    "轉出店 OM": (_HEAD_OUT, _TINT_OUT),
    "轉出店 Shop Nature": (_HEAD_OUT, _TINT_OUT),
    "轉出店 RP Type": (_HEAD_OUT, _TINT_OUT),
    "轉出店銷量 (口徑)": (_HEAD_OUT, _TINT_OUT),
    "轉出店 Safety Stock (現時)": (_HEAD_OUT, _TINT_OUT),
    "轉出店淨庫存 (調前)": (_HEAD_OUT, _TINT_OUT),
    "轉出店在途庫存 (件)": (_HEAD_OUT, _TINT_OUT),
    "轉出店總可用庫存 (調前)": (_HEAD_OUT, _TINT_OUT),
    "轉出店可轉出量 (件)": (_HEAD_OUT, _TINT_OUT),
    "轉貨數量 (件)": (_HEAD_OUT, _TINT_OUT),
    "轉出店淨庫存 (調後)": (_HEAD_OUT, _TINT_OUT),
    "轉出店總可用庫存 (調後)": (_HEAD_OUT, _TINT_OUT),
    "接收 Site Code": (_HEAD_IN, _TINT_IN),
    "接收 Shop Name": (_HEAD_IN, _TINT_IN),
    "接收店 OM": (_HEAD_IN, _TINT_IN),
    "接收店 Shop Nature": (_HEAD_IN, _TINT_IN),
    "接收店銷量 (口徑)": (_HEAD_IN, _TINT_IN),
    "接收店 Safety Stock (現時)": (_HEAD_IN, _TINT_IN),
    "接收店淨庫存 (調前)": (_HEAD_IN, _TINT_IN),
    "接收店在途庫存 (件)": (_HEAD_IN, _TINT_IN),
    "接收店總可用庫存 (調前)": (_HEAD_IN, _TINT_IN),
    "接收店需求 (件)": (_HEAD_IN, _TINT_IN),
    "接收店調前周轉天數": (_HEAD_IN, _TINT_IN),
    "接收店調後總可用庫存": (_HEAD_IN, _TINT_IN),
    "接收店調後周轉天數": (_HEAD_IN, _TINT_IN),
}
_SMART_PLAN_BOLD_COLUMNS = ("轉貨數量 (件)", "調撥階段")


# ─── 公開標籤與解析工具 ────────────────────────────────────────────────────────

def _normalize_run_mode(value) -> str:
    txt = str(value or SMART_RUN_AUTO).strip().lower()
    return txt if txt in SMART_RUN_MODE_LABELS else SMART_RUN_AUTO


def _normalize_oos_strategy(value) -> str:
    txt = str(value or SMART_OOS_BALANCE).strip().lower()
    return txt if txt in SMART_OOS_STRATEGY_LABELS else SMART_OOS_BALANCE


def _normalize_s3_intensity(value) -> str:
    txt = str(value or SMART_S3_STANDARD).strip().lower()
    return txt if txt in SMART_S3_INTENSITY_LABELS else SMART_S3_STANDARD


def _normalize_sales_basis(value) -> str:
    txt = str(value or SMART_SALES_P90D).strip().lower()
    return txt if txt in SMART_SALES_BASIS_LABELS else SMART_SALES_P90D


def smart_run_mode_label(value) -> str:
    return SMART_RUN_MODE_LABELS[_normalize_run_mode(value)]


def smart_oos_strategy_label(value) -> str:
    return SMART_OOS_STRATEGY_LABELS[_normalize_oos_strategy(value)]


def smart_s3_intensity_label(value) -> str:
    return SMART_S3_INTENSITY_LABELS[_normalize_s3_intensity(value)]


def smart_sales_basis_label(value) -> str:
    return SMART_SALES_BASIS_LABELS[_normalize_sales_basis(value)]


def parse_priority_sites(raw) -> set[str]:
    """解析使用者輸入的關注優先店舖清單（支援換行、逗號、分號、空白分隔）。"""
    if raw is None:
        return set()
    if isinstance(raw, str):
        tokens = re.split(r"[\s,，;；、]+", raw.strip())
        return {t.strip().upper() for t in tokens if t.strip()}
    out: set[str] = set()
    for item in raw:
        if item is None:
            continue
        s = str(item).strip().upper()
        if s:
            out.add(s)
    return out


def parse_sku_list(raw) -> set[str]:
    """解析使用者輸入的 SKU 清單（支援換行、逗號、分號、空白分隔；大小寫不敏感）。"""
    if raw is None:
        return set()
    if isinstance(raw, str):
        tokens = re.split(r"[\s,，;；、]+", raw.strip())
        return {t.strip().upper() for t in tokens if t.strip()}
    out: set[str] = set()
    for item in raw:
        if item is None:
            continue
        s = str(item).strip().upper()
        if s:
            out.add(s)
    return out


def build_smart_mch_options(df_input: pd.DataFrame, shop_natures: list[str] | None = None) -> list[str]:
    """列出可篩選的 Adj. MCH1 選項（供介面使用）。"""
    return build_mch_options(df_input, shop_natures=shop_natures)


# ─── 區域邊界守衛（澳門 HD / Windy 不可調往香港）──────────────────────────────

def _is_hd_site(site: str) -> bool:
    return str(site or "").strip().upper().startswith("HD")


def _is_hk_site(site: str) -> bool:
    return str(site or "").strip().upper().startswith(("HA", "HB", "HC"))


def _is_windy_om(om: str) -> bool:
    return str(om or "").strip().upper() == "WINDY"


def _is_macau_source(src_site: str, src_om: str) -> bool:
    return _is_hd_site(src_site) or _is_windy_om(src_om)


def _is_cross_om_blocked(
    src_site: str,
    src_om: str,
    dst_site: str,
    dst_om: str,
    *,
    allow_macau_to_hk: bool = False,
) -> bool:
    """澳門／香港硬性限制（沿用 KiLo Reallocation）：
    - HD 店舖不可調往香港（HA／HB／HC）店舖；
    - Windy（澳門區）來源只可調往 Windy 店舖。
    可選 ``allow_macau_to_hk`` 放行「澳門來源 → 香港店舖」（只針對適用 SKU 傳入 True）。
    """
    if allow_macau_to_hk and _is_macau_source(src_site, src_om) and _is_hk_site(dst_site):
        return False
    if _is_hd_site(src_site) and _is_hk_site(dst_site):
        return True
    if _is_windy_om(src_om) and not _is_windy_om(dst_om):
        return True
    return False


# ─── 欄位解析與資料準備 ────────────────────────────────────────────────────────

def _resolve_pending_column(avail: set[str]) -> str | None:
    for candidate in (_SMART_PENDING_COL, _SMART_PENDING_ALT_COL):
        found = _resolve_column_name(candidate, avail)
        if found:
            return found
    for col in sorted(c for c in avail if isinstance(c, str)):
        if col.strip().lower().startswith("shop pending receive"):
            return col
    return None


def _check_smart_columns(df_input: pd.DataFrame) -> None:
    missing = validate_input(df_input)
    if missing:
        raise ValueError(f"缺少必要欄位: {', '.join(missing)}")
    avail = set(df_input.columns)
    missing_req = [c for c in _SMART_REQUIRED if _resolve_column_name(c, avail) is None]
    if missing_req:
        raise ValueError(f"缺少必需欄位: {', '.join(missing_req)}")


def _compute_recent_days(ref_date) -> int:
    """計算近月口徑分母天數：上月日曆天數 + 參考日期當月已過天數。"""
    ref_d = _normalize_ref_date(ref_date)
    if ref_d is None:
        return _DEFAULT_RECENT_DAYS
    ref_ts = pd.Timestamp(ref_d)
    first_of_month = ref_ts.replace(day=1)
    prev_month_end = first_of_month - pd.Timedelta(days=1)
    days = int(prev_month_end.day) + int(ref_ts.day)
    return max(days, 1)


def _prepare_smart_base(
    df_input: pd.DataFrame,
    shop_natures: list[str] | None = None,
    sales_basis: str = SMART_SALES_P90D,
    ref_date=None,
    progress_callback=None,
) -> tuple[pd.DataFrame, list[str], dict[str, Any]]:
    _check_smart_columns(df_input)
    warnings: list[str] = []
    df = _clean_dataframe(df_input, shop_natures=shop_natures, progress_callback=progress_callback)
    df = df.reset_index(drop=True)
    avail = set(df.columns)

    d001_net_col = _resolve_column_name(_SMART_D001_NET_COL, avail)
    d001_po_col = _resolve_column_name(_SMART_D001_PO_COL, avail)
    po_col = _resolve_column_name(_SMART_PO_COL, avail)
    pending_col = _resolve_pending_column(avail)
    om_col = _resolve_column_name("OM", avail)
    safety_col = _resolve_column_name("Adj. Safety Stock", avail)
    mch2_col = _resolve_column_name("MCH2", avail)
    lm_col = _resolve_column_name(_SMART_LM_COL, avail)
    llm_col = _resolve_column_name(_SMART_LLM_COL, avail)
    launch_col = _resolve_column_name(_SMART_LAUNCH_COL, avail)
    m2_sales_col = _resolve_column_name("Sold Qty (M-2)", avail)
    m1_sales_col = _resolve_column_name(_SMART_M1_SALES_COL, avail)
    mtd_sales_col = _resolve_column_name(_SMART_MTD_SALES_COL, avail)
    item_status_col = _resolve_column_name("Item Status", avail)
    shop_status_col = _resolve_column_name("Shop Stock Status", avail)

    meta: dict[str, Any] = {
        "has_d001_net": d001_net_col is not None,
        "has_d001_po": d001_po_col is not None,
        "has_om": om_col is not None,
        "has_pending": (po_col is not None) or (pending_col is not None),
        "has_lm": lm_col is not None,
        "has_llm": llm_col is not None,
        "has_launch": launch_col is not None,
        "sales_basis": _normalize_sales_basis(sales_basis),
        "sales_days": 90,
    }

    if df.empty:
        return pd.DataFrame(), warnings, meta

    if not d001_net_col:
        warnings.append("來源缺少「D001 Net Stock Qty (CM)」欄位：D001 淨庫存將一律視為 0 件（視作 D001 無貨）。")
    if not om_col:
        warnings.append("來源缺少「OM」欄位：全部店舖將視為同一 OM 組別，無法區分同 OM 與跨 OM。")
    if "Item_Shop" not in df.columns:
        warnings.append("來源缺少 Item_Shop 欄位，Shop Name 與 SKU Desc 留空。")

    df = _compute_raw_extra_columns(df)

    # 銷量口徑
    p90d_sales = _safe_numeric(df["Sold Qty (P90D)"]).clip(lower=0.0)
    if meta["sales_basis"] == SMART_SALES_RECENT:
        if m1_sales_col or mtd_sales_col:
            s_m1 = _safe_numeric(df[m1_sales_col]).clip(lower=0.0) if m1_sales_col else pd.Series(0.0, index=df.index)
            s_mtd = _safe_numeric(df[mtd_sales_col]).clip(lower=0.0) if mtd_sales_col else pd.Series(0.0, index=df.index)
            eff_sales = s_m1 + s_mtd
            meta["sales_days"] = _compute_recent_days(ref_date)
        else:
            warnings.append("來源缺少「Sold Qty (M-1)」與「Sold Qty (CM - MTD)」欄位，已自動退回使用 Sold Qty (P90D)。")
            eff_sales = p90d_sales
            meta["sales_basis"] = SMART_SALES_P90D
            meta["sales_days"] = 90
    else:
        eff_sales = p90d_sales
        meta["sales_days"] = 90

    stock_net = np.floor(_safe_numeric(df["Shop Stock Qty (CM)"]).clip(lower=0.0) + 1e-9).astype(int)
    po_qty = (
        np.floor(_safe_numeric(df[po_col]).clip(lower=0.0) + 1e-9).astype(int)
        if po_col else pd.Series(0, index=df.index, dtype=int)
    )
    pending_qty = (
        np.floor(_safe_numeric(df[pending_col]).clip(lower=0.0) + 1e-9).astype(int)
        if pending_col else pd.Series(0, index=df.index, dtype=int)
    )
    in_transit = po_qty + pending_qty
    total_avail = stock_net + in_transit

    safety_qty = (
        np.floor(_safe_numeric(df[safety_col]).clip(lower=0.0) + 1e-9).astype(int)
        if safety_col else pd.Series(0, index=df.index, dtype=int)
    )
    d001_net = (
        np.floor(_safe_numeric(df[d001_net_col]).clip(lower=0.0) + 1e-9).astype(int)
        if d001_net_col else pd.Series(0, index=df.index, dtype=int)
    )
    d001_po = (
        np.floor(_safe_numeric(df[d001_po_col]).clip(lower=0.0) + 1e-9).astype(int)
        if d001_po_col else pd.Series(0, index=df.index, dtype=int)
    )

    # 90 日真坐貨判定（LM／LLM 欄存在時須 > 0）
    lm_ok = (_safe_numeric(df[lm_col]) > 0) if lm_col else pd.Series(True, index=df.index)
    llm_ok = (_safe_numeric(df[llm_col]) > 0) if llm_col else pd.Series(True, index=df.index)
    is_true_zero = (p90d_sales <= 0) & (stock_net > 0) & lm_ok & llm_ok

    # 90 天內新品判定
    if launch_col:
        ref_d = _normalize_ref_date(ref_date)
        ref_ts = pd.Timestamp(ref_d) if ref_d is not None else pd.Timestamp.today().normalize()
        parsed_launch = _parse_launch_dates(df[launch_col])
        age_days = (ref_ts - parsed_launch).dt.days
        is_new_product = parsed_launch.notna() & (age_days >= 0) & (age_days <= _SMART_NEW_PRODUCT_DAYS)
    else:
        is_new_product = pd.Series(False, index=df.index)

    if shop_status_col:
        _ss_norm = _text_column(df, shop_status_col).str.strip().str.lower()
        is_unopened = _ss_norm.str.contains("not yet opened", regex=False)
    else:
        is_unopened = pd.Series(False, index=df.index)

    om_raw = _text_column(df, om_col) if om_col else _safe_default_series("同組", df.index)
    om_display = om_raw.where(om_raw != "", "(空白)")
    om_key = om_display.str.strip().str.upper()

    base = pd.DataFrame({
        "_site": _text_column(df, "Site Code"),
        "_site_key": _text_column(df, "Site Code").str.upper(),
        "_sku": df["SKU"].apply(_safe_sku).fillna("").astype(str).str.strip(),
        "_name": _text_column(df, "Shop Name"),
        "_nature": _text_column(df, "Shop Nature"),
        "_nature_key": _text_column(df, "Shop Nature").str.strip().str.lower(),
        "_om": om_display,
        "_om_key": om_key,
        "_rp": _text_column(df, "RP Type").str.upper(),
        "_stock": stock_net,
        "_in_transit": in_transit,
        "_total": total_avail,
        "_safety": safety_qty,
        "_p90d": p90d_sales,
        "_sales": eff_sales,
        "_daily": eff_sales / float(meta["sales_days"]),
        "_m2_sales": _safe_numeric(df[m2_sales_col]).clip(lower=0.0) if m2_sales_col else pd.Series(0.0, index=df.index),
        "_m1_sales": _safe_numeric(df[m1_sales_col]).clip(lower=0.0) if m1_sales_col else pd.Series(0.0, index=df.index),
        "_mtd_sales": _safe_numeric(df[mtd_sales_col]).clip(lower=0.0) if mtd_sales_col else pd.Series(0.0, index=df.index),
        "_item_status": _text_column(df, item_status_col) if item_status_col else _safe_default_series("", df.index),
        "_d001_net": d001_net,
        "_d001_po": d001_po,
        "_is_true_zero": is_true_zero.astype(bool),
        "_is_new": is_new_product.astype(bool),
        "_is_unopened": is_unopened.astype(bool),
        "Brand": _text_column(df, "Brand"),
        "Buyer": _text_column(df, "Buyer"),
        "SKU Desc": _text_column(df, "SKU Desc"),
        "Adj. MCH1": _text_column(df, _TRANSFER_MCH1_COL),
        "_mch2": _text_column(df, mch2_col) if mch2_col else _safe_default_series("", df.index),
        "Supply Source": _text_column(df, "Supply Source"),
    })

    keep = (base["_site"] != "") & (base["_sku"] != "")
    skipped = int((~keep).sum())
    if skipped:
        warnings.append(f"{skipped:,} 列因 Site Code 或 SKU 空白已略過。")
    base = base[keep].reset_index(drop=True)

    dup_n = int(base.duplicated(["_site_key", "_sku"]).sum())
    if dup_n:
        dup_keys = base.loc[base.duplicated(["_site_key", "_sku"], keep=False), ["_site", "_sku"]].drop_duplicates()
        examples = "、".join(
            f"{site} / {sku}" for site, sku in dup_keys.head(5).itertuples(index=False, name=None)
        )
        raise ValueError(
            f"偵測到「Site Code × SKU」重複列 {dup_n} 列、{len(dup_keys)} 組（例如：{examples}），"
            "可能重複計算庫存與需求；每間店舖的每個 SKU 必須只有一列，請修正來源資料後再執行。"
        )

    nonstd = int((~base["_rp"].isin([_TRANSFER_RP_RF, _TRANSFER_RP_ND])).sum())
    if nonstd:
        warnings.append(f"有 {nonstd:,} 列 RP Type 非 RF／ND（空白或其他值），一律不納入轉出與接收。")

    return base, warnings, meta


# ─── 水位拉平配額計算（平均分配核心）──────────────────────────────────────────

def _turnday(avail: float, daily: float) -> float:
    if daily <= 0:
        return float("inf") if avail > 0 else 0.0
    return avail / daily


def _water_fill_quotas(
    receivers: list[dict[str, Any]],
    supply_total: int,
    *,
    allow_single_piece: bool = False,
) -> dict[str, int]:
    """在供不應求時以水位拉平法分配各接收店配額，避免全數集中於第一間店。

    - 若總可供給 >= 總需求：每間接收店全額取得 ``needed_qty``。
    - 若總可供給 < 總需求：以二分搜尋找出可共同達到的均衡周轉天數 ``d_star``，
      使所有接收店補後周轉天數趨近一致；若可供給件數極少，則先聚焦最緊急店舖避免 1 件碎片。
    """
    active = [r for r in receivers if r["needed_qty"] > 0]
    if not active or supply_total <= 0:
        return {}

    total_need = sum(r["needed_qty"] for r in active)
    if supply_total >= total_need:
        return {r["site"]: int(r["needed_qty"]) for r in active}

    # 件數極少時避免每間只分 1 件（優先關注店／緊急 0 貨／周轉最短／銷量高）
    if not allow_single_piece and supply_total < len(active) * 2:
        max_shops = max(1, supply_total // 2)
        active = active[:max_shops]
        total_need = sum(r["needed_qty"] for r in active)
        if supply_total >= total_need:
            return {r["site"]: int(r["needed_qty"]) for r in active}

    # 先按優先級分群：關注優先店舖（priority_rank == 0）先保證滿足，再平均拉平其餘店舖
    quotas: dict[str, int] = {r["site"]: 0 for r in active}
    rem = int(supply_total)

    prio_group = [r for r in active if r.get("is_priority_site")]
    normal_group = [r for r in active if not r.get("is_priority_site")]

    def _fill_group(group: list[dict[str, Any]], budget: int) -> int:
        if not group or budget <= 0:
            return budget
        g_need = sum(r["needed_qty"] for r in group)
        if budget >= g_need:
            for r in group:
                quotas[r["site"]] = int(r["needed_qty"])
            return budget - g_need

        # 二分搜尋均衡水位 d_star（日）
        max_td = max(
            _turnday(r["total_avail"] + r["needed_qty"], max(r["daily_sales"], 1e-6))
            for r in group
        )
        lo, hi = 0.0, max(max_td, 1.0)
        for _ in range(32):
            mid = (lo + hi) * 0.5
            used = 0
            for r in group:
                want = int(math.floor(r["daily_sales"] * mid)) - r["total_avail"]
                used += max(0, min(r["needed_qty"], want))
            if used <= budget:
                lo = mid
            else:
                hi = mid

        used_total = 0
        for r in group:
            want = int(math.floor(r["daily_sales"] * lo)) - r["total_avail"]
            q = max(0, min(r["needed_qty"], want))
            quotas[r["site"]] = q
            used_total += q

        left = budget - used_total
        # 逐件補齊餘數：每次挑「目前調後周轉天數最短 → 0 貨優先 → 銷量最高 → Site Code」者
        while left > 0:
            best = None
            best_key = None
            for r in group:
                q_cur = quotas[r["site"]]
                if q_cur >= r["needed_qty"]:
                    continue
                after_avail = r["total_avail"] + q_cur
                after_td = _turnday(after_avail, max(r["daily_sales"], 1e-6))
                # 優先給仍為 0 貨或 1 件的店（減少碎片）
                one_piece_boost = 0 if q_cur == 1 else (1 if after_avail == 0 else 2)
                key = (one_piece_boost, round(after_td, 6), -r["sales"], r["site"])
                if best_key is None or key < best_key:
                    best_key = key
                    best = r
            if best is None:
                break
            quotas[best["site"]] += 1
            left -= 1

        return left

    rem = _fill_group(prio_group, rem)
    _fill_group(normal_group, rem)
    return {k: v for k, v in quotas.items() if v > 0}


def _water_fill_quotas_by_qty(
    receivers: list[dict[str, Any]],
    supply_total: int,
    *,
    allow_single_piece: bool = False,
) -> dict[str, int]:
    """情景 4 專用：按「調後總可用庫存件數」拉平分配（完全不看銷量與周轉天數）。

    - 若總可供給 >= 總需求：每間接收店全額取得 ``needed_qty``。
    - 若總可供給 < 總需求：優先滿足關注優先店舖，其餘店舖逐件補予「目前調後件數最少」者，
      令各接收店調後件數趨近一致；件數極少時聚焦最少貨店舖以減少 1 件碎片。
    """
    active = [r for r in receivers if r["needed_qty"] > 0]
    if not active or supply_total <= 0:
        return {}

    total_need = sum(r["needed_qty"] for r in active)
    if supply_total >= total_need:
        return {r["site"]: int(r["needed_qty"]) for r in active}

    if not allow_single_piece and supply_total < len(active) * 2:
        max_shops = max(1, supply_total // 2)
        active = active[:max_shops]
        total_need = sum(r["needed_qty"] for r in active)
        if supply_total >= total_need:
            return {r["site"]: int(r["needed_qty"]) for r in active}

    quotas: dict[str, int] = {r["site"]: 0 for r in active}
    rem = int(supply_total)

    prio_group = [r for r in active if r.get("is_priority_site")]
    normal_group = [r for r in active if not r.get("is_priority_site")]

    def _fill_group_qty(group: list[dict[str, Any]], budget: int) -> int:
        if not group or budget <= 0:
            return budget
        g_need = sum(r["needed_qty"] for r in group)
        if budget >= g_need:
            for r in group:
                quotas[r["site"]] = int(r["needed_qty"])
            return budget - g_need

        left = budget
        while left > 0:
            best = None
            best_key = None
            for r in group:
                q_cur = quotas[r["site"]]
                if q_cur >= r["needed_qty"]:
                    continue
                after_avail = r["total_avail"] + q_cur
                # 若啟用避免單件碎片，稍微優先把已配 1 件者湊成 2 件（僅在沒有更少貨店舖時）
                one_piece_tie = 0 if (not allow_single_piece and q_cur == 1) else 1
                key = (after_avail, one_piece_tie, -r["needed_qty"], -r["sales"], r["site"])
                if best_key is None or key < best_key:
                    best_key = key
                    best = r
            if best is None:
                break
            quotas[best["site"]] += 1
            left -= 1
        return left

    rem = _fill_group_qty(prio_group, rem)
    _fill_group_qty(normal_group, rem)
    return {k: v for k, v in quotas.items() if v > 0}


# ─── 單個 SKU 的情景分類、來源與接收店識別 ────────────────────────────────────

def _resolve_sku_scenario(
    d001_net: int,
    run_mode: str,
    oos_strategy: str,
    d001_threshold: int,
) -> tuple[str, str]:
    """回傳 (scenario_code, scenario_label)。"""
    if run_mode == SMART_RUN_S1:
        return SMART_RUN_S1, SMART_SCENARIO_S1
    if run_mode == SMART_RUN_S2:
        return SMART_RUN_S2, SMART_SCENARIO_S2
    if run_mode == SMART_RUN_S3:
        return SMART_RUN_S3, SMART_SCENARIO_S3
    if run_mode == SMART_RUN_S4:
        return SMART_RUN_S4, SMART_SCENARIO_S4
    if d001_net > d001_threshold:
        return SMART_RUN_S1, SMART_SCENARIO_S1
    if oos_strategy == SMART_OOS_CONCENTRATE:
        return SMART_RUN_S3, SMART_SCENARIO_S3
    if oos_strategy == SMART_OOS_EQUAL_QTY:
        return SMART_RUN_S4, SMART_SCENARIO_S4
    return SMART_RUN_S2, SMART_SCENARIO_S2


def _nature_rank(nature_key: str) -> int:
    return _NATURE_PRIORITY.get(nature_key, 2)


def _identify_sku_roles(
    rows: list[dict[str, Any]],
    *,
    scenario_code: str,
    scenario_label: str,
    target_days: int,
    balance_cap_days: int,
    s2_min_keep: int,
    s2_zero_sales_keep: int,
    s3_intensity: str,
    s3_receiver_mode: int | str | None,
    s3_nature_priority: bool,
    s3_cap_enabled: bool,
    s4_max_qty: int = _DEFAULT_S4_MAX_QTY,
    protect_new_product: bool,
    priority_sites: set[str],
    mch2: str,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], float, list[dict[str, Any]]]:
    """識別單個 SKU 的轉出來源、接收店、均衡水位與待跟進建議。"""
    followups: list[dict[str, Any]] = []
    valid_rows = [r for r in rows if r["rp"] in (_TRANSFER_RP_RF, _TRANSFER_RP_ND)]
    if not valid_rows:
        return [], [], 0.0, followups

    rf_rows = [r for r in valid_rows if r["rp"] == _TRANSFER_RP_RF]
    nd_rows = [r for r in valid_rows if r["rp"] == _TRANSFER_RP_ND]

    # 最高銷量 RF 店保護（同 SKU 銷量最高者不作轉出來源）
    max_rf_sales = max((r["sales"] for r in rf_rows), default=0.0)
    protected_sites = set(priority_sites)
    if max_rf_sales > 0:
        for r in rf_rows:
            if r["sales"] == max_rf_sales:
                protected_sites.add(r["site_key"])

    # ── 情景 1：D001 有貨 — 嚴守 Safety 均衡調撥（在途計入底線）──────────────
    if scenario_code == SMART_RUN_S1:
        nd_pool_avail = sum(r["net_stock"] for r in nd_rows if r["net_stock"] > 0 and r["site_key"] not in priority_sites)
        sum_avail = sum(r["total_avail"] for r in rf_rows) + nd_pool_avail
        sum_daily = sum(r["daily_sales"] for r in rf_rows)
        if sum_daily > 0:
            eq_days = min(float(target_days), sum_avail / sum_daily)
        else:
            eq_days = float(target_days)

        sources: list[dict[str, Any]] = []
        receivers: list[dict[str, Any]] = []

        # Tier 1: ND 店（不觸發自動補貨，淨庫存全數可轉出）
        for r in nd_rows:
            if r["net_stock"] <= 0 or r["site_key"] in priority_sites:
                continue
            src_type = "ND零銷轉出" if r["sales"] <= 0 else "ND有銷轉出"
            sources.append(_make_source_entry(
                r,
                transferable_qty=r["net_stock"],
                safety_floor_strict=False,
                floor_avail=0,
                tier=0 if r["sales"] <= 0 else 1,
                source_type=src_type,
            ))

        # RF 店：先判定接收與來源（嚴格分離，避免雙重角色）
        for r in rf_rows:
            demand_target = max(r["safety"], int(math.ceil(r["daily_sales"] * eq_days))) if r["daily_sales"] > 0 else 0
            need = max(0, demand_target - r["total_avail"]) if r["daily_sales"] > 0 else 0

            # 記錄 90 日真零銷 RF 店（因仍為 RF、情景 1 須守 Safety，提示先轉 ND 再清貨）
            if r["is_true_zero"] and (not protect_new_product or not r["is_new"]) and r["safety"] > 0:
                followups.append(_make_followup_row(
                    r,
                    category="情景1：90日零銷RF店（建議先轉ND）",
                    scenario_label=scenario_label,
                    action=(
                        f"目前為 RF 且 Safety={r['safety']} 件，為免調出後觸發自動返貨，本次僅可轉出超出 Safety 部分；"
                        "建議同步將該店此 SKU 轉為 ND 並歸零 Safety，再清出全數庫存。"
                    ),
                ))

            if need > 0:
                is_urgent = (r["net_stock"] == 0 and r["total_avail"] == 0)
                if is_urgent:
                    rcv_type = "緊急缺貨(0庫存)"
                    rcv_tier = 1
                elif r["total_avail"] < r["safety"]:
                    rcv_type = "低於Safety補貨"
                    rcv_tier = 2
                else:
                    rcv_type = "低於均衡水位補貨"
                    rcv_tier = 3
                receivers.append(_make_receiver_entry(
                    r,
                    needed_qty=need,
                    target_qty=demand_target,
                    tier=0 if r["site_key"] in priority_sites else rcv_tier,
                    is_priority_site=(r["site_key"] in priority_sites),
                    dest_type=rcv_type,
                ))
            elif r["site_key"] not in protected_sites and r["net_stock"] > 0:
                # 在途計入底線：保留底線 = max(Safety, ceil(r * eq_days))，可轉出 = min(總可用 - 底線, 淨庫存)
                keep_floor = max(r["safety"], int(math.ceil(r["daily_sales"] * eq_days)))
                avail_excess = r["total_avail"] - keep_floor
                q_out = max(0, min(avail_excess, r["net_stock"]))
                if q_out > 0:
                    src_type = "RF零銷超額(守Safety)" if r["sales"] <= 0 else "RF低銷超額(守Safety)"
                    sources.append(_make_source_entry(
                        r,
                        transferable_qty=q_out,
                        safety_floor_strict=True,
                        floor_avail=r["safety"],
                        tier=2 if r["sales"] <= 0 else 3,
                        source_type=src_type,
                    ))

        _sort_sources_balanced(sources)
        _sort_receivers_balanced(receivers)
        return sources, receivers, eq_days, followups

    # ── 情景 2：D001 無貨 — 破 Safety 均衡調撥（預設低銷留 2 件）──────────────
    if scenario_code == SMART_RUN_S2:
        nd_pool_avail = sum(r["net_stock"] for r in nd_rows if r["net_stock"] > 0 and r["site_key"] not in priority_sites)
        sum_avail = sum(r["total_avail"] for r in rf_rows) + nd_pool_avail
        sum_daily = sum(r["daily_sales"] for r in rf_rows)
        if sum_daily > 0:
            eq_days = min(float(balance_cap_days), sum_avail / sum_daily)
        else:
            eq_days = 0.0

        # D001 無貨但有在途 PO：記錄風險提醒（每 SKU 一筆）
        first_row = valid_rows[0]
        if first_row["d001_po"] > 0:
            followups.append(_make_followup_row(
                first_row,
                category="D001無貨但有在途PO",
                scenario_label=scenario_label,
                action=(
                    f"D001 淨庫存={first_row['d001_net']} 件，但有在途 PO={first_row['d001_po']} 件；"
                    "破 Safety 調出後待倉庫到貨可能觸發補貨，請按到貨期覆核。"
                ),
                sku_level=True,
            ))

        sources = []
        receivers = []

        # Tier 1: ND 店全數轉出
        for r in nd_rows:
            if r["net_stock"] <= 0 or r["site_key"] in priority_sites:
                continue
            src_type = "ND零銷轉出" if r["sales"] <= 0 else "ND有銷轉出"
            sources.append(_make_source_entry(
                r,
                transferable_qty=r["net_stock"],
                safety_floor_strict=False,
                floor_avail=0,
                tier=0 if r["sales"] <= 0 else 1,
                source_type=src_type,
            ))

        for r in rf_rows:
            if r["daily_sales"] > 0 and eq_days > 0:
                eq_target = int(math.ceil(r["daily_sales"] * eq_days))
                if r["net_stock"] == 0 and r["total_avail"] == 0:
                    eq_target = max(2, eq_target)
                need = max(0, eq_target - r["total_avail"])
            else:
                eq_target = 0
                need = 0

            if need > 0:
                is_urgent = (r["net_stock"] == 0 and r["total_avail"] == 0)
                rcv_type = "緊急缺貨(0庫存)" if is_urgent else "低於均衡水位補貨"
                rcv_tier = 1 if is_urgent else 2
                receivers.append(_make_receiver_entry(
                    r,
                    needed_qty=need,
                    target_qty=eq_target,
                    tier=0 if r["site_key"] in priority_sites else rcv_tier,
                    is_priority_site=(r["site_key"] in priority_sites),
                    dest_type=rcv_type,
                ))
            elif r["site_key"] not in protected_sites and r["net_stock"] > 0:
                if r["sales"] <= 0:
                    # 0 銷量 RF 店：若啟用新品保護則 90 天內新品不強制轉出
                    if protect_new_product and r["is_new"]:
                        continue
                    keep_zero = max(0, int(s2_zero_sales_keep))
                    q_out = max(0, min(r["total_avail"] - keep_zero, r["net_stock"]))
                    if q_out > 0:
                        sources.append(_make_source_entry(
                            r,
                            transferable_qty=q_out,
                            safety_floor_strict=False,
                            floor_avail=keep_zero,
                            tier=2,
                            source_type="RF零銷轉出(破Safety)",
                        ))
                else:
                    # 低銷多貨 RF 店：周轉天數須高於均衡水位 1.2 倍，並保留 max(最低保底, 均衡水位件數)
                    cur_td = _turnday(r["total_avail"], r["daily_sales"])
                    if eq_days > 0 and cur_td <= eq_days * _DEFAULT_S2_SURPLUS_BUFFER:
                        continue
                    keep_floor = max(int(s2_min_keep), int(math.ceil(r["daily_sales"] * eq_days)))
                    q_out = max(0, min(r["total_avail"] - keep_floor, r["net_stock"]))
                    if q_out > 0:
                        sources.append(_make_source_entry(
                            r,
                            transferable_qty=q_out,
                            safety_floor_strict=False,
                            floor_avail=keep_floor,
                            tier=3,
                            source_type="RF低銷破Safety轉出",
                        ))

        _sort_sources_balanced(sources)
        _sort_receivers_balanced(receivers)
        return sources, receivers, eq_days, followups

    # ── 情景 4：D001 無貨 — 均分件數（不看銷量，達上限不接收）────────────────
    if scenario_code == SMART_RUN_S4:
        first_row = valid_rows[0]
        if first_row["d001_po"] > 0:
            followups.append(_make_followup_row(
                first_row,
                category="D001無貨但有在途PO",
                scenario_label=scenario_label,
                action=(
                    f"D001 淨庫存={first_row['d001_net']} 件，但有在途 PO={first_row['d001_po']} 件；"
                    "均分件數調出後待倉庫到貨可能觸發補貨，請按到貨期覆核。"
                ),
                sku_level=True,
            ))

        max_qty_cap = max(1, int(s4_max_qty))
        open_rf = [r for r in rf_rows if not r.get("is_unopened")]
        selling_rf = [r for r in open_rf if r["sales"] > 0]
        zero_rf = [r for r in open_rf if r["sales"] <= 0]

        if not selling_rf:
            return [], [], 0.0, followups

        # 計算可分配池：有銷量已開業 RF 存貨 + ND 可轉出 + 0 銷量 RF 超出上限部分
        nd_pool_avail = sum(
            r["net_stock"] for r in nd_rows
            if r["net_stock"] > 0 and r["site_key"] not in priority_sites and not r.get("is_unopened")
        )
        zero_rf_excess = sum(
            max(0, min(r["total_avail"] - max_qty_cap, r["net_stock"]))
            for r in zero_rf
            if r["net_stock"] > 0 and r["site_key"] not in priority_sites and r["total_avail"] > max_qty_cap
        )
        pool_avail = sum(r["total_avail"] for r in selling_rf) + nd_pool_avail + zero_rf_excess
        avg_qty = pool_avail / float(len(selling_rf))
        target_qty = min(max_qty_cap, max(1, int(math.floor(avg_qty))))

        sources = []
        receivers = []

        # Tier 0/1: ND 店（正常限制：全數可轉出、永不接收；未開業新店不參與）
        for r in nd_rows:
            if r["net_stock"] <= 0 or r["site_key"] in priority_sites or r.get("is_unopened"):
                continue
            src_type = "ND零銷轉出" if r["sales"] <= 0 else "ND有銷轉出"
            sources.append(_make_source_entry(
                r,
                transferable_qty=r["net_stock"],
                safety_floor_strict=False,
                floor_avail=0,
                tier=0 if r["sales"] <= 0 else 1,
                source_type=src_type,
            ))

        # Tier 2: 0 銷量已開業 RF 店 — 永不接收；超過上限 N 件可轉出超出部分，低於或等於 N 件不抽貨
        for r in zero_rf:
            if r["site_key"] in priority_sites or r["net_stock"] <= 0:
                continue
            if r["total_avail"] > max_qty_cap:
                q_out = max(0, min(r["total_avail"] - max_qty_cap, r["net_stock"]))
                if q_out > 0:
                    sources.append(_make_source_entry(
                        r,
                        transferable_qty=q_out,
                        safety_floor_strict=False,
                        floor_avail=max_qty_cap,
                        tier=2,
                        source_type=f"RF零銷超上限({max_qty_cap}件)轉出",
                    ))

        # 有銷量已開業 RF 店：低於目標件數即補至目標（達上限 N 件以上一律需求為 0）；高於目標件數則轉出超出部分
        for r in selling_rf:
            if r["total_avail"] < target_qty:
                need = target_qty - r["total_avail"]
                is_urgent = (r["net_stock"] == 0 and r["total_avail"] == 0)
                rcv_type = "緊急缺貨(0庫存)" if is_urgent else f"低於均分目標({target_qty}件)補貨"
                rcv_tier = 1 if is_urgent else 2
                receivers.append(_make_receiver_entry(
                    r,
                    needed_qty=need,
                    target_qty=target_qty,
                    tier=0 if r["site_key"] in priority_sites else rcv_tier,
                    is_priority_site=(r["site_key"] in priority_sites),
                    dest_type=rcv_type,
                ))
            elif r["total_avail"] > target_qty and r["site_key"] not in protected_sites and r["net_stock"] > 0:
                q_out = max(0, min(r["total_avail"] - target_qty, r["net_stock"]))
                if q_out > 0:
                    sources.append(_make_source_entry(
                        r,
                        transferable_qty=q_out,
                        safety_floor_strict=False,
                        floor_avail=target_qty,
                        tier=3,
                        source_type=f"RF高於均分目標({target_qty}件)轉出",
                    ))

        _sort_sources_equal_qty(sources)
        _sort_receivers_equal_qty(receivers)
        return sources, receivers, 0.0, followups

    # ── 情景 3：D001 無貨 — 集中銷售調撥（標準集中／極致集中）───────────────
    first_row = valid_rows[0]
    if first_row["d001_po"] > 0:
        followups.append(_make_followup_row(
            first_row,
            category="D001無貨但有在途PO",
            scenario_label=scenario_label,
            action=(
                f"D001 淨庫存={first_row['d001_net']} 件，但有在途 PO={first_row['d001_po']} 件；"
                "集中轉出後若原店仍為 RF 且到倉補貨，建議視需要同步檢視轉 ND 或調整 Safety。"
            ),
            sku_level=True,
        ))

    # 先找出有銷量 RF 店，作為集中接收候選池
    selling_rf = [r for r in rf_rows if r["sales"] > 0]
    if not selling_rf:
        return [], [], 0.0, followups

    # 計算總可用動員量（供 transfer_rules 決定集中接收店數 K）
    est_nd_out = sum(r["net_stock"] for r in nd_rows if r["net_stock"] > 0 and r["site_key"] not in priority_sites)
    est_zero_rf_out = sum(
        r["net_stock"] for r in rf_rows
        if r["sales"] <= 0 and r["net_stock"] > 0 and r["site_key"] not in priority_sites
        and not (protect_new_product and r["is_new"])
    )

    # 排序有銷量 RF 店以選出高銷集中接收池
    def _s3_rank_key(r: dict[str, Any]):
        prio_flag = 0 if r["site_key"] in priority_sites else 1
        nat_flag = _nature_rank(r["nature_key"]) if s3_nature_priority else 0
        return (prio_flag, nat_flag, -r["sales"], r["site"])

    ranked_selling_rf = sorted(selling_rf, key=_s3_rank_key)

    # 估計可能集中總量：ND + 0銷RF + 後段低銷店可轉出估算
    n_sell = len(ranked_selling_rf)
    low_cutoff_idx = max(1, (n_sell + 1) // 2)  # 銷量排名前半為高銷候選，後半為低銷來源候選
    est_low_out = sum(max(0, r["net_stock"] - 1) for r in ranked_selling_rf[low_cutoff_idx:] if r["site_key"] not in protected_sites)
    est_total_pool = max(est_nd_out + est_zero_rf_out + est_low_out, 1)

    # 用共用規範 transfer_rules 決定集中接收店數 K
    norm_mode = _rules.normalize_mode(s3_receiver_mode)
    if norm_mode == "auto":
        take_k = _SMART_CONCENTRATE_POLICY.receiver_count(est_total_pool, category=mch2)
    elif isinstance(norm_mode, int):
        take_k = norm_mode
    else:
        take_k = n_sell

    # 若啟用「極致集中」，優先店舖與前 take_k 間為集中接收池，其餘店舖皆可轉出
    # 若為「標準集中」，集中接收池為前 max(take_k, 1) 間（不超過有銷店總數）
    take_k = max(1, min(take_k, n_sell))
    # 確保有銷量店只有 1 間時，該 1 間為接收店
    selected_receivers_rows = ranked_selling_rf[:take_k]
    selected_receiver_keys = {r["site_key"] for r in selected_receivers_rows}
    # 保護所有關注優先店舖也進入接收池（若其為有銷量 RF 店）
    for r in ranked_selling_rf[take_k:]:
        if r["site_key"] in priority_sites:
            selected_receivers_rows.append(r)
            selected_receiver_keys.add(r["site_key"])

    # 建立來源清單（Tier 1 ND → Tier 2 無銷售 RF → Tier 3 低銷售 RF）
    sources = []
    for r in nd_rows:
        if r["net_stock"] <= 0 or r["site_key"] in priority_sites:
            continue
        src_type = "ND零銷轉出" if r["sales"] <= 0 else "ND有銷轉出"
        sources.append(_make_source_entry(
            r,
            transferable_qty=r["net_stock"],
            safety_floor_strict=False,
            floor_avail=0,
            tier=0 if r["sales"] <= 0 else 1,
            source_type=src_type,
        ))

    for r in rf_rows:
        if r["site_key"] in selected_receiver_keys or r["site_key"] in protected_sites:
            continue
        if r["net_stock"] <= 0:
            continue
        if r["sales"] <= 0:
            if protect_new_product and r["is_new"]:
                continue
            # 無銷售 RF 店舖全數轉出
            sources.append(_make_source_entry(
                r,
                transferable_qty=r["net_stock"],
                safety_floor_strict=False,
                floor_avail=0,
                tier=2,
                source_type="RF零銷全數轉出",
            ))
        else:
            # 低銷售 RF 店舖：依「標準集中」vs「極致集中」決定保留量
            if s3_intensity == SMART_S3_AGGRESSIVE:
                # 極致集中：所有非入選高銷店盡量全清（僅對非新品極少留 0 件）
                if protect_new_product and r["is_new"]:
                    continue
                keep_qty = 0
                src_type = "RF非核心店全數集中轉出"
            else:
                # 標準集中（預設）：
                # - 極低銷（銷量 <= 2 件）：全數轉出（保留 0 件）
                # - 一般低銷：按 Safety 折讓（floor(Safety * 0.5)）與 7 日銷量取較小值保留，其餘盡量轉出
                if r["sales"] <= 2:
                    if protect_new_product and r["is_new"]:
                        continue
                    keep_qty = 0
                    src_type = "RF極低銷全數轉出"
                else:
                    safety_half = int(math.floor(r["safety"] * 0.5))
                    seven_day = max(1, int(math.ceil(r["daily_sales"] * 7.0)))
                    keep_qty = min(safety_half, seven_day) if r["safety"] > 0 else min(1, seven_day)
                    src_type = "RF低銷集中轉出"
            q_out = max(0, min(r["total_avail"] - keep_qty, r["net_stock"]))
            if q_out > 0:
                sources.append(_make_source_entry(
                    r,
                    transferable_qty=q_out,
                    safety_floor_strict=False,
                    floor_avail=keep_qty,
                    tier=3 if keep_qty == 0 else 4,
                    source_type=src_type,
                ))

    total_src_qty = sum(s["transferable_qty"] for s in sources)
    receivers = []
    if total_src_qty > 0 and selected_receivers_rows:
        # 計算每間高銷接收店的接收需求上限
        for r in selected_receivers_rows:
            if s3_cap_enabled:
                cap_target = max(
                    r["safety"] * 2,
                    int(math.ceil(r["daily_sales"] * float(_DEFAULT_S3_CAP_DAYS))),
                    3,
                )
                need = max(0, cap_target - r["total_avail"])
            else:
                cap_target = r["total_avail"] + total_src_qty
                need = total_src_qty
            if need <= 0:
                continue
            is_urgent = (r["net_stock"] == 0 and r["total_avail"] == 0)
            rcv_type = "高銷集中接收(0庫存優先)" if is_urgent else "高銷集中接收"
            receivers.append(_make_receiver_entry(
                r,
                needed_qty=need,
                target_qty=cap_target,
                tier=0 if r["site_key"] in priority_sites else (1 if is_urgent else 2),
                is_priority_site=(r["site_key"] in priority_sites),
                dest_type=rcv_type,
            ))

    _sort_sources_concentrate(sources)
    _sort_receivers_concentrate(receivers, nature_priority=s3_nature_priority)
    return sources, receivers, 0.0, followups


def _make_source_entry(
    row: dict[str, Any],
    *,
    transferable_qty: int,
    safety_floor_strict: bool,
    floor_avail: int,
    tier: int,
    source_type: str,
) -> dict[str, Any]:
    return {
        **row,
        "tier": tier,
        "source_type": source_type,
        "initial_transferable": int(transferable_qty),
        "transferable_qty": int(transferable_qty),
        "safety_floor_strict": bool(safety_floor_strict),
        "floor_avail": int(floor_avail),
        "transferred_out": 0,
    }


def _make_receiver_entry(
    row: dict[str, Any],
    *,
    needed_qty: int,
    target_qty: int,
    tier: int,
    is_priority_site: bool,
    dest_type: str,
) -> dict[str, Any]:
    return {
        **row,
        "tier": tier,
        "dest_type": dest_type,
        "is_priority_site": bool(is_priority_site),
        "initial_needed": int(needed_qty),
        "needed_qty": int(needed_qty),
        "target_qty": int(target_qty),
        "received_in": 0,
    }


def _make_followup_row(
    row: dict[str, Any],
    *,
    category: str,
    scenario_label: str,
    action: str,
    sku_level: bool = False,
) -> dict[str, Any]:
    return {
        "提醒類別": category,
        "套用情景": scenario_label,
        "Brand": row["brand"],
        "SKU": row["sku"],
        "SKU Desc": row["sku_desc"],
        "Buyer": row["buyer"],
        "Site Code": "(全SKU)" if sku_level else row["site"],
        "Shop Name": "" if sku_level else row["name"],
        "OM": "" if sku_level else row["om"],
        "RP Type": "" if sku_level else row["rp"],
        "D001 Net Stock Qty (CM)": int(row["d001_net"]),
        "D001 On Order PO Qty (CM)": int(row["d001_po"]),
        "Safety Stock (現時)": 0 if sku_level else int(row["safety"]),
        "可用淨庫存 (件)": 0 if sku_level else int(row["net_stock"]),
        "在途庫存 (件)": 0 if sku_level else int(row["in_transit"]),
        "銷量 (口徑)": 0 if sku_level else round(float(row["sales"]), 1),
        "建議行動": action,
    }


def _sort_sources_balanced(sources: list[dict[str, Any]]) -> None:
    # 來源優先：Tier（ND零銷 → ND有銷 → RF零銷 → RF低銷）→ 銷量由低至高 → 周轉天數由長至短 → 可轉出量由大至小 → Site
    sources.sort(
        key=lambda s: (
            s["tier"],
            s["sales"],
            -_turnday(s["total_avail"], s["daily_sales"]) if s["daily_sales"] > 0 else -1e9,
            -s["transferable_qty"],
            s["site"],
        )
    )


def _sort_receivers_balanced(receivers: list[dict[str, Any]]) -> None:
    # 接收優先：關注優先店 → 緊急0貨 → 周轉天數由短至長 → 銷量由高至低 → Site
    receivers.sort(
        key=lambda d: (
            d["tier"],
            _turnday(d["total_avail"], d["daily_sales"]),
            -d["sales"],
            d["site"],
        )
    )


def _sort_sources_concentrate(sources: list[dict[str, Any]]) -> None:
    sources.sort(
        key=lambda s: (
            s["tier"],
            s["sales"],
            -s["transferable_qty"],
            s["site"],
        )
    )


def _sort_receivers_concentrate(receivers: list[dict[str, Any]], *, nature_priority: bool) -> None:
    receivers.sort(
        key=lambda d: (
            0 if d["is_priority_site"] else 1,
            _nature_rank(d["nature_key"]) if nature_priority else 0,
            d["tier"],
            -d["sales"],
            d["site"],
        )
    )


_S4_MAX_DESTS_PER_TURN = 2


def _sort_sources_equal_qty(sources: list[dict[str, Any]]) -> None:
    # 情景 4 來源優先：Tier（ND → 0銷超上限RF → 一般超目標RF）→ 周轉天數由長至短（高 Turnday 優先；零銷量視為最高）→ 可轉出量最多 → 總可用庫存最多 → Site
    sources.sort(
        key=lambda s: (
            s["tier"],
            -_turnday(s["total_avail"], s["daily_sales"]) if s["daily_sales"] > 0 else -1e9,
            -s["transferable_qty"],
            -s["total_avail"],
            s["site"],
        )
    )


def _sort_receivers_equal_qty(receivers: list[dict[str, Any]]) -> None:
    # 情景 4 接收優先：關注優先店 → 0庫存緊急 → 總可用庫存最少優先 → 缺口最大 → 銷量平手決勝 → Site
    receivers.sort(
        key=lambda d: (
            d["tier"],
            d["total_avail"],
            -d["needed_qty"],
            -d["sales"],
            d["site"],
        )
    )


# ─── 配對引擎（支援同 OM Phase 1 ＋ 跨 OM Phase 2，以及後處理優化）─────────────

def _match_phase(
    sources: list[dict[str, Any]],
    receivers: list[dict[str, Any]],
    *,
    scenario_code: str,
    scenario_label: str,
    same_om_only: bool,
    transfer_sites: set[str],
    receive_sites: set[str],
    source_to_dests: dict[str, set[str]],
    max_receive_sites_per_source: int | None,
    avoid_single_piece: bool,
    allow_macau_to_hk: bool = False,
    batch_pair_counts: dict[tuple[str, str], int] | None = None,
) -> list[dict[str, Any]]:
    """執行單一階段配對（Phase 1 同 OM 或 Phase 2 跨 OM），回傳本階段產生的轉貨行。"""
    phase_label = _PHASE_SAME_OM if same_om_only else _PHASE_CROSS_OM
    lines: list[dict[str, Any]] = []

    active_sources = [s for s in sources if s["transferable_qty"] > 0]
    active_receivers = [d for d in receivers if d["needed_qty"] > 0]
    if not active_sources or not active_receivers:
        return lines

    def _receivers_for_source(src: dict[str, Any]) -> list[dict[str, Any]]:
        if not batch_pair_counts:
            return active_receivers
        s_key = src["site_key"]
        if not any(batch_pair_counts.get((s_key, d["site_key"]), 0) > 0 for d in active_receivers):
            return active_receivers
        indexed = sorted(
            enumerate(active_receivers),
            key=lambda item: (
                0 if item[1].get("is_priority_site") else (1 if int(item[1].get("tier", 2)) <= 1 else 2),
                0 if batch_pair_counts.get((s_key, item[1]["site_key"]), 0) > 0 else 1,
                -batch_pair_counts.get((s_key, item[1]["site_key"]), 0),
                item[0],
            ),
        )
        return [item[1] for item in indexed]

    def _pair_allowed(src: dict[str, Any], dst: dict[str, Any]) -> bool:
        if src["site_key"] == dst["site_key"]:
            return False
        if same_om_only and src["om_key"] != dst["om_key"]:
            return False
        if not same_om_only and src["om_key"] == dst["om_key"]:
            return False
        # 單一角色守衛
        if dst["site_key"] in transfer_sites or src["site_key"] in receive_sites:
            return False
        # 澳門 HD / Windy 跨區硬性限制（可選：指定 SKU 放行澳門→香港）
        if not same_om_only and _is_cross_om_blocked(
            src["site"], src["om"], dst["site"], dst["om"],
            allow_macau_to_hk=allow_macau_to_hk,
        ):
            return False
        if max_receive_sites_per_source is not None:
            used = source_to_dests.get(src["site_key"], set())
            if dst["site_key"] not in used and len(used) >= max_receive_sites_per_source:
                return False
        return True

    # 計算本階段各接收店的均衡配額（情景 1/2 用水位拉平；情景 3 用銷量比例集中分配）
    if same_om_only:
        om_groups = sorted({d["om_key"] for d in active_receivers})
        phase_quotas: dict[str, int] = {}
        for om_k in om_groups:
            om_srcs = [s for s in active_sources if s["om_key"] == om_k and s["site_key"] not in receive_sites]
            om_dsts = [d for d in active_receivers if d["om_key"] == om_k and d["site_key"] not in transfer_sites]
            sup = sum(s["transferable_qty"] for s in om_srcs)
            if sup <= 0 or not om_dsts:
                continue
            if scenario_code in (SMART_RUN_S1, SMART_RUN_S2):
                q_map = _water_fill_quotas(om_dsts, sup, allow_single_piece=not avoid_single_piece)
            elif scenario_code == SMART_RUN_S4:
                q_map = _water_fill_quotas_by_qty(om_dsts, sup, allow_single_piece=not avoid_single_piece)
            else:
                q_map = _concentrate_quotas(om_dsts, sup)
            phase_quotas.update(q_map)
    else:
        # 跨 OM 階段：排除被澳門邊界阻擋後仍可配對的總供給
        eligible_dsts = [
            d for d in active_receivers
            if d["site_key"] not in transfer_sites
            and any(_pair_allowed(s, d) for s in active_sources)
        ]
        eligible_srcs = [
            s for s in active_sources
            if s["site_key"] not in receive_sites
            and any(_pair_allowed(s, d) for d in eligible_dsts)
        ]
        sup = sum(s["transferable_qty"] for s in eligible_srcs)
        if scenario_code in (SMART_RUN_S1, SMART_RUN_S2):
            phase_quotas = _water_fill_quotas(eligible_dsts, sup, allow_single_piece=not avoid_single_piece)
        elif scenario_code == SMART_RUN_S4:
            phase_quotas = _water_fill_quotas_by_qty(eligible_dsts, sup, allow_single_piece=not avoid_single_piece)
        else:
            phase_quotas = _concentrate_quotas(eligible_dsts, sup)

    if not phase_quotas:
        return lines

    # 逐一配對：將每個來源店的貨依序分配給仍有 phase_quota 的接收店
    # 情景 4 採用同 Tier 內輪流出貨：每間轉出店每輪最多出貨給 2 間接收店便輪到下一間，
    # 避免單一高 Turnday 或高存貨店連續出貨給多間店舖。
    remaining_quota = dict(phase_quotas)
    line_index: dict[tuple[str, str], dict[str, Any]] = {}

    def _record_line(src: dict[str, Any], dst: dict[str, Any], qty: int, *, deduct_quota: bool) -> None:
        key = (src["site_key"], dst["site_key"])
        existing = line_index.get(key)
        if existing is not None:
            existing["qty"] += int(qty)
        else:
            ln = {
                "_src": src,
                "_dst": dst,
                "scenario_code": scenario_code,
                "scenario_label": scenario_label,
                "phase": phase_label,
                "qty": int(qty),
            }
            lines.append(ln)
            line_index[key] = ln
        src["transferable_qty"] -= qty
        src["transferred_out"] += qty
        dst["needed_qty"] -= qty
        dst["received_in"] += qty
        if deduct_quota:
            remaining_quota[dst["site"]] = remaining_quota.get(dst["site"], 0) - qty
        transfer_sites.add(src["site_key"])
        receive_sites.add(dst["site_key"])
        source_to_dests.setdefault(src["site_key"], set()).add(dst["site_key"])

    def _run_round_robin_pass(*, use_quota: bool, max_dests_per_turn: int) -> None:
        tier_order: list[int] = []
        tier_sources: dict[int, list[dict[str, Any]]] = {}
        for s in active_sources:
            t = int(s["tier"])
            if t not in tier_sources:
                tier_order.append(t)
                tier_sources[t] = []
            tier_sources[t].append(s)

        for t in tier_order:
            group = tier_sources[t]
            while True:
                made_progress = False
                for src in group:
                    if src["transferable_qty"] <= 0:
                        continue
                    sent_dests_this_turn = 0
                    turn_cap = (
                        min(max_dests_per_turn, max_receive_sites_per_source)
                        if max_receive_sites_per_source is not None
                        else max_dests_per_turn
                    )
                    for dst in _receivers_for_source(src):
                        if src["transferable_qty"] <= 0 or sent_dests_this_turn >= turn_cap:
                            break
                        if dst["needed_qty"] <= 0:
                            continue
                        if use_quota:
                            q_rem = remaining_quota.get(dst["site"], 0)
                            if q_rem <= 0:
                                continue
                        if not _pair_allowed(src, dst):
                            continue
                        qty = (
                            min(src["transferable_qty"], remaining_quota.get(dst["site"], 0), dst["needed_qty"])
                            if use_quota
                            else min(src["transferable_qty"], dst["needed_qty"])
                        )
                        if qty <= 0:
                            continue
                        _record_line(src, dst, qty, deduct_quota=use_quota)
                        sent_dests_this_turn += 1
                        made_progress = True
                if not made_progress:
                    break

    if scenario_code == SMART_RUN_S4:
        _run_round_robin_pass(use_quota=True, max_dests_per_turn=_S4_MAX_DESTS_PER_TURN)
        _run_round_robin_pass(use_quota=False, max_dests_per_turn=_S4_MAX_DESTS_PER_TURN)
        return lines

    for src in active_sources:
        if src["transferable_qty"] <= 0:
            continue
        for dst in _receivers_for_source(src):
            if src["transferable_qty"] <= 0:
                break
            q_rem = remaining_quota.get(dst["site"], 0)
            if q_rem <= 0 or dst["needed_qty"] <= 0:
                continue
            if not _pair_allowed(src, dst):
                continue

            qty = min(src["transferable_qty"], q_rem, dst["needed_qty"])
            if qty <= 0:
                continue

            _record_line(src, dst, qty, deduct_quota=True)

    # 若配額分配因 OM／邊界約束仍有剩餘可配對空間，做一次補漏（保持同規則）
    for src in active_sources:
        if src["transferable_qty"] <= 0:
            continue
        for dst in _receivers_for_source(src):
            if src["transferable_qty"] <= 0:
                break
            if dst["needed_qty"] <= 0 or not _pair_allowed(src, dst):
                continue
            # 只有當該接收店尚未獲配且情景允許，或已有配對可追加時才補漏
            qty = min(src["transferable_qty"], dst["needed_qty"])
            if qty <= 0:
                continue
            _record_line(src, dst, qty, deduct_quota=False)

    return lines


def _concentrate_quotas(receivers: list[dict[str, Any]], supply_total: int) -> dict[str, int]:
    """情景 3 接收配額：按銷量權重比例分配（含封頂重新分攤），大餘數法取整數。"""
    active = [r for r in receivers if r["needed_qty"] > 0]
    if not active or supply_total <= 0:
        return {}
    total_need = sum(r["needed_qty"] for r in active)
    if supply_total >= total_need:
        return {r["site"]: int(r["needed_qty"]) for r in active}

    weights = [max(float(r["sales"]), 0.0001) for r in active]
    caps = [int(r["needed_qty"]) for r in active]
    alloc, _ = _rules.allocate_with_caps(int(supply_total), weights, caps)
    return {r["site"]: int(q) for r, q in zip(active, alloc) if q > 0}


def _post_process_phase_lines(
    lines: list[dict[str, Any]],
    *,
    avoid_single_piece: bool,
    avoid_one_remainder: bool,
) -> list[dict[str, Any]]:
    """單階段安全後處理（嚴格帶 Cap Guard，不跨階段改動、不令情景 1 跌破 Safety）：

    1. **消除單件轉貨行（qty == 1）**：
       - 策略 A（勻 1 件）：同來源店若有另一行 ``qty >= 3`` 且目標店仍可收（不影響優先店），由該行勻 1 件過來湊成 2 件；
       - 策略 B（合併）：若無可勻行，把非優先店的 1 件行併入同來源店銷量最高且尚有需求的接收行；
       - 若該來源店本階段只有這 1 行且總轉出為 1 件，保留原行（不強行刪除）。
    2. **避免來源調後剩 1 件**：
       - 若某來源店調後淨庫存剛好為 1 件：
         - 優先嘗試對本階段最高銷接收行 **+1 件**（須滿足 Cap Guard：`src["transferable_qty"] >= 1`、
           `dst["needed_qty"] >= 1`，且若為情景 1 須確保 `total_avail - (transferred_out + 1) >= safety`）；
         - 否則若某行 `qty >= 3`（或 `qty == 2` 且非單件衝突）可 **-1 件**讓來源保留 2 件（僅在非全清 ND／零銷時考慮）。
    """
    if not lines:
        return lines

    # 按來源分組處理單件優化
    if avoid_single_piece:
        by_src: dict[str, list[dict[str, Any]]] = {}
        for ln in lines:
            by_src.setdefault(ln["_src"]["site_key"], []).append(ln)

        to_remove: set[int] = set()
        for src_lines in by_src.values():
            if len(src_lines) < 2:
                continue
            for ln in list(src_lines):
                if id(ln) in to_remove or ln["qty"] != 1:
                    continue
                # 策略 A：由同來源其他 qty >= 3 的行勻 1 件（須確保目標店仍有未滿足需求，且不影響關注優先店舖）
                if ln["_dst"]["needed_qty"] >= 1:
                    donor = next(
                        (
                            other for other in src_lines
                            if id(other) != id(ln)
                            and id(other) not in to_remove
                            and other["qty"] >= 3
                            and not other["_dst"].get("is_priority_site")
                        ),
                        None,
                    )
                    if donor is not None:
                        donor["qty"] -= 1
                        donor["_dst"]["received_in"] -= 1
                        donor["_dst"]["needed_qty"] += 1
                        ln["qty"] += 1
                        ln["_dst"]["received_in"] += 1
                        ln["_dst"]["needed_qty"] -= 1
                        continue

                # 策略 B：非關注優先店的 1 件行併入同來源銷量最高且尚有需求的接收行
                if ln["_dst"].get("is_priority_site"):
                    continue
                candidates = [
                    other for other in src_lines
                    if id(other) != id(ln)
                    and id(other) not in to_remove
                    and other["_dst"]["needed_qty"] >= 1
                ]
                if not candidates:
                    continue
                candidates.sort(key=lambda o: (-o["_dst"]["sales"], o["_dst"]["site"]))
                target_ln = candidates[0]
                target_ln["qty"] += 1
                target_ln["_dst"]["received_in"] += 1
                target_ln["_dst"]["needed_qty"] -= 1
                ln["_dst"]["received_in"] -= 1
                ln["_dst"]["needed_qty"] += 1
                ln["qty"] = 0
                to_remove.add(id(ln))

        if to_remove:
            lines = [ln for ln in lines if id(ln) not in to_remove and ln["qty"] > 0]

    # 避免來源調後剩 1 件（嚴格 Cap Guard）
    if avoid_one_remainder:
        by_src2: dict[str, list[dict[str, Any]]] = {}
        for ln in lines:
            by_src2.setdefault(ln["_src"]["site_key"], []).append(ln)

        for src_lines in by_src2.values():
            src = src_lines[0]["_src"]
            rem_net = src["net_stock"] - src["transferred_out"]
            if rem_net != 1:
                continue
            # 嘗試 +1（清成 0 件）：必須嚴格通過 Cap Guard
            can_boost = (
                src["transferable_qty"] >= 1
                and (src["transferred_out"] + 1) <= src["net_stock"]
                and (
                    not src["safety_floor_strict"]
                    or (src["total_avail"] - (src["transferred_out"] + 1)) >= src["safety"]
                )
            )
            if can_boost:
                boost_targets = [
                    ln for ln in src_lines if ln["_dst"]["needed_qty"] >= 1
                ]
                if boost_targets:
                    boost_targets.sort(key=lambda o: (-o["_dst"]["sales"], o["_dst"]["site"]))
                    chosen = boost_targets[0]
                    chosen["qty"] += 1
                    src["transferable_qty"] -= 1
                    src["transferred_out"] += 1
                    chosen["_dst"]["received_in"] += 1
                    chosen["_dst"]["needed_qty"] -= 1
                    continue

            # 無法 +1 時：若為非全清來源，嘗試對最大接收行 -1 件（令來源保留 2 件，且接收行仍 >= 2 件）
            shrink_targets = [ln for ln in src_lines if ln["qty"] >= 3]
            if shrink_targets:
                shrink_targets.sort(key=lambda o: (-o["qty"], o["_dst"]["sales"], o["_dst"]["site"]))
                chosen = shrink_targets[0]
                chosen["qty"] -= 1
                src["transferable_qty"] += 1
                src["transferred_out"] -= 1
                chosen["_dst"]["received_in"] -= 1
                chosen["_dst"]["needed_qty"] += 1

    return lines


def _materialize_plan_rows(
    raw_lines: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """將內部配對行轉換為報表輸出列（含逐筆累計調後庫存與周轉天數）。"""
    src_cum: dict[tuple[str, str], int] = {}
    dst_cum: dict[tuple[str, str], int] = {}
    out: list[dict[str, Any]] = []

    for ln in raw_lines:
        src = ln["_src"]
        dst = ln["_dst"]
        qty = int(ln["qty"])
        if qty <= 0:
            continue

        s_key = (src["sku"], src["site_key"])
        d_key = (dst["sku"], dst["site_key"])

        s_after_cum = src_cum.get(s_key, 0) + qty
        src_cum[s_key] = s_after_cum
        d_before_cum = dst_cum.get(d_key, 0)
        d_after_cum = d_before_cum + qty
        dst_cum[d_key] = d_after_cum

        s_net_after = src["net_stock"] - s_after_cum
        s_avail_after = src["total_avail"] - s_after_cum
        d_avail_before = dst["total_avail"] + d_before_cum
        d_avail_after = dst["total_avail"] + d_after_cum

        td_before = round(_turnday(d_avail_before, dst["daily_sales"]), 1) if dst["daily_sales"] > 0 else 0.0
        td_after = round(_turnday(d_avail_after, dst["daily_sales"]), 1) if dst["daily_sales"] > 0 else 0.0

        note = (
            f"【{ln['phase']}】{src['site']}({src['om']}) → {dst['site']}({dst['om']}) {qty} 件"
        )
        if ln["scenario_code"] == SMART_RUN_S1 and src["rp"] == _TRANSFER_RP_RF:
            note += f"｜調後總可用 {s_avail_after} ≥ Safety {src['safety']}"
        elif ln["scenario_code"] == SMART_RUN_S2 and src["rp"] == _TRANSFER_RP_RF and s_avail_after < src["safety"]:
            note += f"｜D001無貨破Safety(原{src['safety']}→調後{s_avail_after})"
        elif ln["scenario_code"] == SMART_RUN_S4 and src["rp"] == _TRANSFER_RP_RF:
            note += f"｜D001無貨均分件數(調後保留{s_avail_after}件)"

        out.append({
            "套用情景": ln["scenario_label"],
            "調撥階段": ln["phase"],
            "轉出 Site Code": src["site"],
            "轉出 Shop Name": src["name"],
            "轉出店 OM": src["om"],
            "轉出店 Shop Nature": src["nature"],
            "轉出店 RP Type": src["rp"],
            "轉出店銷量 (口徑)": round(float(src["sales"]), 1),
            "轉出店 Safety Stock (現時)": int(src["safety"]),
            "轉出店淨庫存 (調前)": int(src["net_stock"]),
            "轉出店在途庫存 (件)": int(src["in_transit"]),
            "轉出店總可用庫存 (調前)": int(src["total_avail"]),
            "轉出店可轉出量 (件)": int(src["initial_transferable"]),
            "轉貨數量 (件)": qty,
            "轉出店淨庫存 (調後)": int(s_net_after),
            "轉出店總可用庫存 (調後)": int(s_avail_after),
            "接收 Site Code": dst["site"],
            "接收 Shop Name": dst["name"],
            "接收店 OM": dst["om"],
            "接收店 Shop Nature": dst["nature"],
            "接收店銷量 (口徑)": round(float(dst["sales"]), 1),
            "接收店 Safety Stock (現時)": int(dst["safety"]),
            "接收店淨庫存 (調前)": int(dst["net_stock"]),
            "接收店在途庫存 (件)": int(dst["in_transit"]),
            "接收店總可用庫存 (調前)": int(dst["total_avail"]),
            "接收店需求 (件)": int(dst["initial_needed"]),
            "接收店調前周轉天數": td_before,
            "接收店調後總可用庫存": int(d_avail_after),
            "接收店調後周轉天數": td_after,
            "Brand": src["brand"],
            "SKU": src["sku"],
            "SKU Desc": src["sku_desc"],
            "Buyer": src["buyer"],
            "Adj. MCH1": src["mch1"],
            "Supply Source": src["supply_source"],
            "D001 Net Stock Qty (CM)": int(src["d001_net"]),
            "來源類型": src["source_type"],
            "接收類型": dst["dest_type"],
            "備註": note,
        })

    return out


# ─── 主轉換函式 ────────────────────────────────────────────────────────────────

def transform_smart_transfer(
    df_input: pd.DataFrame,
    *,
    run_mode: str = SMART_RUN_AUTO,
    oos_strategy: str = SMART_OOS_BALANCE,
    d001_threshold: int = _DEFAULT_D001_THRESHOLD,
    target_days: int = _DEFAULT_TARGET_DAYS,
    balance_cap_days: int = _DEFAULT_BALANCE_CAP_DAYS,
    s2_min_keep: int = _DEFAULT_S2_MIN_KEEP,
    s2_zero_sales_keep: int = _DEFAULT_S2_ZERO_KEEP,
    s3_intensity: str = SMART_S3_STANDARD,
    s3_receiver_mode: int | str | None = "auto",
    s3_nature_priority: bool = False,
    s3_cap_enabled: bool = True,
    s4_max_qty: int = _DEFAULT_S4_MAX_QTY,
    sales_basis: str = SMART_SALES_P90D,
    protect_new_product: bool = True,
    max_receive_sites_per_source: int | None = None,
    consolidate_multi_sku_pairs: bool = True,
    avoid_single_piece: bool = True,
    avoid_one_remainder: bool = True,
    priority_sites=None,
    allow_macau_to_hk: bool = False,
    macau_to_hk_skus=None,
    shop_natures: list[str] | None = None,
    mch1_filter: list[str] | None = None,
    ref_date=None,
    ai_enabled: bool = False,
    ai_model: str = DECISION_MODEL_FREE_DEFAULT,
    ai_fallback_model: str | None = DECISION_MODEL_FALLBACK,
    ai_confidence_threshold: float = 0.70,
    ai_max_skus: int = 100,
    ai_api_key: str | None = None,
    ai_request_fn=None,
    progress_callback=None,
) -> tuple[dict[str, Any], list[str]]:
    """執行智能情景調撥計算，一次同時產出「純同 OM」與「跨 OM（同 OM 優先）」對照結果。

    回傳 ``(bundle, warnings)``，其中 ``bundle`` 包含：
    - ``compare_df``：方案 A（純同 OM）vs 方案 B（跨 OM・同 OM 優先）KPI 對比表
    - ``om_matrix_df``：跨 OM 互調矩陣（橫軸轉出 OM × 縱軸接收 OM）
    - ``sku_compare_df``：逐 SKU 情景歸類與同／跨 OM 對比總表
    - ``plan_same_om_df``：轉貨單（純同 OM 版，即 Phase 1）
    - ``plan_cross_om_df``：轉貨單（跨 OM 版・同 OM 優先，即 Phase 1 ＋ Phase 2）
    - ``plan_cross_delta_df``：跨 OM 增量明細（僅 Phase 2）
    - ``shop_summary_df``：店舖彙總（含情景 1 防返貨合規驗證）
    - ``mch_summary_df``：MCH1 分類彙總
    - ``followup_df``：待跟進清單（情景 1 零銷 RF 建議轉 ND、D001 在途 PO 提醒等）
    - ``stats``：完整儀表板統計與本次執行參數快照
    """
    norm_run = _normalize_run_mode(run_mode)
    norm_oos = _normalize_oos_strategy(oos_strategy)
    norm_s3_int = _normalize_s3_intensity(s3_intensity)
    norm_sales = _normalize_sales_basis(sales_basis)
    d001_thr = max(0, int(d001_threshold))
    tgt_days = max(3, min(60, int(target_days)))
    cap_days = max(7, min(90, int(balance_cap_days)))
    min_keep_s2 = max(0, int(s2_min_keep))
    zero_keep_s2 = max(0, int(s2_zero_sales_keep))
    max_qty_s4 = max(1, int(s4_max_qty))
    max_recv = int(max_receive_sites_per_source) if max_receive_sites_per_source and int(max_receive_sites_per_source) > 0 else None
    prio_set = parse_priority_sites(priority_sites)
    allow_macau_hk = bool(allow_macau_to_hk)
    macau_hk_sku_set = parse_sku_list(macau_to_hk_skus) if allow_macau_hk else set()

    if progress_callback:
        progress_callback(0.05, "檢核與清理 I14 資料...")

    base, warnings, meta = _prepare_smart_base(
        df_input,
        shop_natures=shop_natures,
        sales_basis=norm_sales,
        ref_date=ref_date,
        progress_callback=progress_callback,
    )

    if not base.empty and mch1_filter is not None:
        base, mch_excluded = _apply_mch_filter(base, mch1_filter)
        if mch_excluded:
            warnings.append(_mch_excluded_warning(mch_excluded))

    if prio_set and not base.empty:
        known_sites = set(base["_site_key"].unique())
        missing_prio = sorted(prio_set - known_sites)
        if missing_prio:
            warnings.append(f"關注優先店舖中有 {len(missing_prio)} 間不在目前資料範圍內：{', '.join(missing_prio[:10])}。")

    if allow_macau_hk and macau_hk_sku_set and not base.empty:
        known_skus = {str(x).strip().upper() for x in base["_sku"].unique()}
        missing_macau_skus = sorted(macau_hk_sku_set - known_skus)
        if missing_macau_skus:
            warnings.append(
                f"「允許澳門調貨至香港」指定 SKU 中有 {len(missing_macau_skus)} 個不在目前資料範圍內："
                f"{'、'.join(missing_macau_skus[:10])}。"
            )

    if base.empty:
        empty_bundle = _empty_bundle(
            run_mode=norm_run,
            oos_strategy=norm_oos,
            d001_threshold=d001_thr,
            target_days=tgt_days,
            balance_cap_days=cap_days,
            s2_min_keep=min_keep_s2,
            s2_zero_sales_keep=zero_keep_s2,
            s3_intensity=norm_s3_int,
            s3_receiver_mode=s3_receiver_mode,
            s3_nature_priority=bool(s3_nature_priority),
            s3_cap_enabled=bool(s3_cap_enabled),
            s4_max_qty=max_qty_s4,
            sales_basis=meta["sales_basis"],
            sales_days=meta["sales_days"],
            protect_new_product=bool(protect_new_product),
            max_receive_sites_per_source=max_recv,
            consolidate_multi_sku_pairs=bool(consolidate_multi_sku_pairs),
            same_om_max_dests_per_source_sku=0,
            cross_om_max_dests_per_source_sku=0,
            same_om_max_dests_per_source_total=0,
            cross_om_max_dests_per_source_total=0,
            avoid_single_piece=bool(avoid_single_piece),
            avoid_one_remainder=bool(avoid_one_remainder),
            priority_sites=sorted(prio_set),
            allow_macau_to_hk=allow_macau_hk,
            macau_to_hk_skus=sorted(macau_hk_sku_set),
            ai={
                "enabled": bool(ai_enabled),
                "requested_model": str(ai_model or DECISION_MODEL_FREE_DEFAULT),
                "fallback_model": str(ai_fallback_model or ""),
                "fallback_triggered": False,
                "evaluated_skus": 0,
                "applied_skus": 0,
                "low_confidence_skus": 0,
                "failed_skus": 0,
                "skipped_cap_skus": 0,
                "total_prompt_tokens": 0,
                "estimated_cost_usd": 0.0,
                "models_used": {},
            },
        )
        return empty_bundle, warnings

    if progress_callback:
        progress_callback(0.20, "整理各 SKU 結構並準備調撥計算...")

    # 按 SKU 預先切片，供可選 AI Decision Model 評分與主迴圈共用
    grouped = list(base.groupby("_sku", sort=True))
    total_skus = max(len(grouped), 1)
    prepared_skus: list[dict[str, Any]] = []
    for sku, gdf in grouped:
        sku_d001_net = int(gdf["_d001_net"].max())
        sku_d001_po = int(gdf["_d001_po"].max())
        brand = _first_nonblank(gdf["Brand"])
        buyer = _first_nonblank(gdf["Buyer"])
        sku_desc = _first_nonblank(gdf["SKU Desc"])
        mch1 = _mode_nonblank(gdf["Adj. MCH1"])
        mch2 = _first_nonblank(gdf["_mch2"])
        item_status = _first_nonblank(gdf["_item_status"])
        m2_tot = float(gdf["_m2_sales"].sum())
        m1_tot = float(gdf["_m1_sales"].sum())
        mtd_tot = float(gdf["_mtd_sales"].sum())

        row_dicts: list[dict[str, Any]] = [
            {
                "sku": sku,
                "brand": brand,
                "buyer": buyer,
                "sku_desc": sku_desc,
                "mch1": mch1,
                "mch2": mch2,
                "supply_source": ss_v,
                "site": s_v,
                "site_key": sk_v,
                "name": nm_v,
                "nature": nt_v,
                "nature_key": nk_v,
                "om": om_v,
                "om_key": ok_v,
                "rp": rp_v,
                "net_stock": int(st_v),
                "in_transit": int(tr_v),
                "total_avail": int(tt_v),
                "safety": int(sf_v),
                "p90d": float(p9_v),
                "sales": float(sl_v),
                "daily_sales": float(dl_v),
                "d001_net": sku_d001_net,
                "d001_po": sku_d001_po,
                "is_true_zero": bool(tz_v),
                "is_new": bool(nw_v),
                "is_unopened": bool(uo_v),
            }
            for (
                ss_v, s_v, sk_v, nm_v, nt_v, nk_v, om_v, ok_v, rp_v,
                st_v, tr_v, tt_v, sf_v, p9_v, sl_v, dl_v, tz_v, nw_v, uo_v,
            ) in zip(
                gdf["Supply Source"].tolist(),
                gdf["_site"].tolist(),
                gdf["_site_key"].tolist(),
                gdf["_name"].tolist(),
                gdf["_nature"].tolist(),
                gdf["_nature_key"].tolist(),
                gdf["_om"].tolist(),
                gdf["_om_key"].tolist(),
                gdf["_rp"].tolist(),
                gdf["_stock"].tolist(),
                gdf["_in_transit"].tolist(),
                gdf["_total"].tolist(),
                gdf["_safety"].tolist(),
                gdf["_p90d"].tolist(),
                gdf["_sales"].tolist(),
                gdf["_daily"].tolist(),
                gdf["_is_true_zero"].tolist(),
                gdf["_is_new"].tolist(),
                gdf["_is_unopened"].tolist(),
            )
        ]
        prepared_skus.append({
            "sku": sku,
            "d001_net": sku_d001_net,
            "d001_po": sku_d001_po,
            "brand": brand,
            "buyer": buyer,
            "sku_desc": sku_desc,
            "mch1": mch1,
            "mch2": mch2,
            "item_status": item_status,
            "m2_tot": m2_tot,
            "m1_tot": m1_tot,
            "mtd_tot": mtd_tot,
            "rows": row_dicts,
        })

    # 可選：OpenRouter Decision Model（僅於全自動分流且用家明確開啟時，對 D001 無貨具供需 SKU 脫敏評分）
    ai_decisions: dict[str, dict[str, Any]] = {}
    ai_stats: dict[str, Any] = {
        "enabled": bool(ai_enabled),
        "requested_model": str(ai_model or DECISION_MODEL_FREE_DEFAULT),
        "fallback_model": str(ai_fallback_model or ""),
        "fallback_triggered": False,
        "evaluated_skus": 0,
        "applied_skus": 0,
        "low_confidence_skus": 0,
        "failed_skus": 0,
        "skipped_cap_skus": 0,
        "total_prompt_tokens": 0,
        "estimated_cost_usd": 0.0,
        "models_used": {},
    }
    if ai_enabled and norm_run == SMART_RUN_AUTO and norm_oos != SMART_OOS_EQUAL_QTY:
        candidates_for_ai: list[tuple[int, str, dict[str, Any]]] = []
        for idx_i, item in enumerate(prepared_skus, start=1):
            if item["d001_net"] > d001_thr:
                continue  # D001 有貨固定走情景 1（嚴守 Safety），無需浪費 AI 額度
            rf_r = [r for r in item["rows"] if r["rp"] == _TRANSFER_RP_RF]
            nd_r = [r for r in item["rows"] if r["rp"] == _TRANSFER_RP_ND]
            tot_stk = sum(r["net_stock"] for r in (rf_r + nd_r))
            has_sell = any(r["sales"] > 0 for r in rf_r)
            if tot_stk <= 0 or not has_sell:
                continue
            zero_dem = sum(1 for r in rf_r if r["net_stock"] == 0 and r["total_avail"] == 0 and r["sales"] > 0)
            impact = tot_stk + zero_dem * 5
            state = build_deidentified_sku_state(
                item_index=idx_i,
                item_status=item["item_status"],
                mch1=item["mch1"],
                d001_net=item["d001_net"],
                d001_po=item["d001_po"],
                rf_rows=rf_r,
                nd_rows=nd_r,
                m2_total=item["m2_tot"],
                m1_total=item["m1_tot"],
                mtd_total=item["mtd_tot"],
            )
            candidates_for_ai.append((impact, item["sku"], state))

        # 優先評分高影響（存量與缺貨多）的 D001 無貨 SKU
        candidates_for_ai.sort(key=lambda t: (-t[0], t[1]))
        sku_states = {sku: st_obj for _, sku, st_obj in candidates_for_ai}
        if sku_states:
            resolved_key = resolve_openrouter_api_key(ai_api_key)
            def _ai_cb(p: float, msg: str):
                if progress_callback:
                    progress_callback(0.22 + 0.18 * p, msg)
            ai_decisions, ai_stats, ai_warns = evaluate_skus_with_openrouter(
                sku_states,
                api_key=resolved_key,
                model=str(ai_model or DECISION_MODEL_FREE_DEFAULT),
                fallback_model=ai_fallback_model,
                confidence_threshold=float(ai_confidence_threshold),
                max_skus=int(ai_max_skus),
                request_fn=ai_request_fn,
                progress_callback=_ai_cb,
            )
            warnings.extend(ai_warns)
    elif ai_enabled and norm_run == SMART_RUN_AUTO and norm_oos == SMART_OOS_EQUAL_QTY:
        ai_stats["enabled"] = False
        warnings.append(
            "已選用情景 4（均分件數，不看銷量）：AI Decision Model 只協助分流情景 2（平均）與情景 3（集中），本次未呼叫 AI，維持按情景 4 計算。"
        )
    elif ai_enabled and norm_run != SMART_RUN_AUTO:
        warnings.append("已鎖定單一情景運行：AI Decision Model 只於「全自動情景分流」時為 D001 無貨 SKU 判定策略，本次未呼叫 AI。")

    if progress_callback:
        progress_callback(0.40, "按 SKU 判別情景並同步計算同 OM／跨 OM 調撥...")

    # 按 SKU 批次處理
    phase1_all: list[dict[str, Any]] = []
    phase2_all: list[dict[str, Any]] = []
    sku_compare_rows: list[dict[str, Any]] = []
    followup_rows: list[dict[str, Any]] = []
    scenario_sku_counts = {SMART_RUN_S1: 0, SMART_RUN_S2: 0, SMART_RUN_S3: 0, SMART_RUN_S4: 0}
    s1_violations_by_site: dict[str, int] = {}
    macau_source_qty_total = 0
    macau_to_hk_lines_total = 0
    macau_to_hk_qty_total = 0

    # 預先組出各店基本資料供店舖彙總使用
    site_meta_map: dict[str, tuple[str, str, str, str]] = {}
    for s_code, s_key, s_name, s_nat, s_om in zip(
        base["_site"], base["_site_key"], base["_name"], base["_nature"], base["_om"]
    ):
        if s_key not in site_meta_map:
            site_meta_map[s_key] = (s_code, s_name, s_nat, s_om)

    # 批次路線計數表（保持雙軌獨立，用於多 SKU 併箱配對偏好）
    batch_same_om_pairs: dict[tuple[str, str], int] = {}
    batch_cross_om_pairs: dict[tuple[str, str], int] = {}

    for idx, item in enumerate(prepared_skus):
        if progress_callback and (idx % 200 == 0 or idx == total_skus - 1):
            progress_callback(0.40 + 0.42 * (idx + 1) / total_skus, f"計算調撥方案（{idx + 1}/{total_skus} SKU）...")

        sku = item["sku"]
        sku_d001_net = item["d001_net"]
        sku_d001_po = item["d001_po"]
        brand = item["brand"]
        buyer = item["buyer"]
        sku_desc = item["sku_desc"]
        mch1 = item["mch1"]
        mch2 = item["mch2"]
        row_dicts = item["rows"]

        sku_oos_strategy = norm_oos
        sku_s3_intensity = norm_s3_int
        decision_source = "本機規則"
        ai_suggest_scen = ""
        ai_conf_val: float | None = None
        ai_cross_hint = ""

        ai_rec = ai_decisions.get(sku)
        if ai_rec:
            ai_conf_val = round(float(ai_rec.get("oos_confidence", 0.0)), 4)
            ai_strat = ai_rec.get("oos_strategy")
            ai_suggest_scen = "情景2：平均分配" if ai_strat == SMART_OOS_BALANCE else ("情景3：集中銷售" if ai_strat == SMART_OOS_CONCENTRATE else "")
            if ai_rec.get("recommend_cross_om") is True:
                ai_cross_hint = f"建議跨OM ({float(ai_rec.get('cross_om_confidence', 0.0))*100:.0f}%)"
            elif ai_rec.get("recommend_cross_om") is False:
                ai_cross_hint = f"同OM為主 ({float(ai_rec.get('cross_om_confidence', 0.0))*100:.0f}%)"
            decision_source = str(ai_rec.get("decision_source") or "AI評分")
            if ai_rec.get("applied") and ai_strat in (SMART_OOS_BALANCE, SMART_OOS_CONCENTRATE):
                sku_oos_strategy = ai_strat
                if (
                    sku_oos_strategy == SMART_OOS_CONCENTRATE
                    and ai_rec.get("s3_intensity") in (SMART_S3_STANDARD, SMART_S3_AGGRESSIVE)
                    and float(ai_rec.get("s3_confidence", 0.0)) >= float(ai_confidence_threshold)
                ):
                    sku_s3_intensity = ai_rec["s3_intensity"]

        # 澳門→香港放行：未指定 SKU 名單＝全部 SKU；有指定時只限名單內的 SKU
        sku_allow_macau_hk = allow_macau_hk and (
            not macau_hk_sku_set or str(sku).strip().upper() in macau_hk_sku_set
        )

        scenario_code, scenario_label = _resolve_sku_scenario(
            sku_d001_net, norm_run, sku_oos_strategy, d001_thr
        )
        scenario_sku_counts[scenario_code] += 1

        sources, receivers, eq_days, sku_followups = _identify_sku_roles(
            row_dicts,
            scenario_code=scenario_code,
            scenario_label=scenario_label,
            target_days=tgt_days,
            balance_cap_days=cap_days,
            s2_min_keep=min_keep_s2,
            s2_zero_sales_keep=zero_keep_s2,
            s3_intensity=sku_s3_intensity,
            s3_receiver_mode=s3_receiver_mode,
            s3_nature_priority=bool(s3_nature_priority),
            s3_cap_enabled=bool(s3_cap_enabled),
            s4_max_qty=max_qty_s4,
            protect_new_product=bool(protect_new_product),
            priority_sites=prio_set,
            mch2=mch2,
        )
        followup_rows.extend(sku_followups)

        total_src_init = sum(s["initial_transferable"] for s in sources)
        total_dst_init = sum(d["initial_needed"] for d in receivers)
        if sku_allow_macau_hk:
            macau_source_qty_total += sum(
                s["initial_transferable"] for s in sources
                if _is_macau_source(s["site"], s["om"])
            )
        urgent_zero_sites = {
            d["site_key"] for d in receivers if d["net_stock"] == 0 and d["total_avail"] == 0
        }

        transfer_sites: set[str] = set()
        receive_sites: set[str] = set()
        source_to_dests: dict[str, set[str]] = {}

        # Phase 1：純同 OM（同時也是跨 OM 版的第一階段）
        p1_lines = _match_phase(
            sources,
            receivers,
            scenario_code=scenario_code,
            scenario_label=scenario_label,
            same_om_only=True,
            transfer_sites=transfer_sites,
            receive_sites=receive_sites,
            source_to_dests=source_to_dests,
            max_receive_sites_per_source=max_recv,
            avoid_single_piece=bool(avoid_single_piece),
            allow_macau_to_hk=sku_allow_macau_hk,
            batch_pair_counts=(batch_same_om_pairs if consolidate_multi_sku_pairs else None),
        )
        p1_lines = _post_process_phase_lines(
            p1_lines,
            avoid_single_piece=bool(avoid_single_piece),
            avoid_one_remainder=bool(avoid_one_remainder),
        )

        # 以存活的 Phase 1 行重建已用店舖與來源配對名額，避免被後處理合併的 1 件行殘留佔用
        transfer_sites = {ln["_src"]["site_key"] for ln in p1_lines if ln["qty"] > 0}
        receive_sites = {ln["_dst"]["site_key"] for ln in p1_lines if ln["qty"] > 0}
        source_to_dests = {}
        for ln in p1_lines:
            if ln["qty"] > 0:
                s_k = ln["_src"]["site_key"]
                d_k = ln["_dst"]["site_key"]
                source_to_dests.setdefault(s_k, set()).add(d_k)
                batch_same_om_pairs[(s_k, d_k)] = batch_same_om_pairs.get((s_k, d_k), 0) + 1

        # 記錄 Phase 1 完成後的快照統計
        p1_qty = sum(ln["qty"] for ln in p1_lines)
        p1_rescued_zero = len({
            ln["_dst"]["site_key"] for ln in p1_lines
            if ln["_dst"]["site_key"] in urgent_zero_sites and ln["qty"] > 0
        })

        # Phase 2：跨 OM 補足（僅動用 Phase 1 剩餘可轉出與剩餘需求）
        p2_lines = _match_phase(
            sources,
            receivers,
            scenario_code=scenario_code,
            scenario_label=scenario_label,
            same_om_only=False,
            transfer_sites=transfer_sites,
            receive_sites=receive_sites,
            source_to_dests=source_to_dests,
            max_receive_sites_per_source=max_recv,
            avoid_single_piece=bool(avoid_single_piece),
            allow_macau_to_hk=sku_allow_macau_hk,
            batch_pair_counts=(batch_cross_om_pairs if consolidate_multi_sku_pairs else None),
        )
        p2_lines = _post_process_phase_lines(
            p2_lines,
            avoid_single_piece=bool(avoid_single_piece),
            avoid_one_remainder=bool(avoid_one_remainder),
        )
        for ln in (p1_lines + p2_lines):
            if ln["qty"] > 0:
                s_k = ln["_src"]["site_key"]
                d_k = ln["_dst"]["site_key"]
                batch_cross_om_pairs[(s_k, d_k)] = batch_cross_om_pairs.get((s_k, d_k), 0) + 1

        p2_qty = sum(ln["qty"] for ln in p2_lines)
        p12_qty = p1_qty + p2_qty
        p12_rescued_zero = len({
            ln["_dst"]["site_key"] for ln in (p1_lines + p2_lines)
            if ln["_dst"]["site_key"] in urgent_zero_sites and ln["qty"] > 0
        })
        macau_to_hk_lines = [
            ln for ln in (p1_lines + p2_lines)
            if _is_macau_source(ln["_src"]["site"], ln["_src"]["om"])
            and _is_hk_site(ln["_dst"]["site"])
        ]
        macau_to_hk_lines_total += len(macau_to_hk_lines)
        macau_to_hk_qty_total += sum(ln["qty"] for ln in macau_to_hk_lines)

        # 情景 1 自我稽核：驗證沒有任何 RF 來源在調後總可用庫存低於 Safety
        if scenario_code == SMART_RUN_S1:
            for s in sources:
                if s["rp"] == _TRANSFER_RP_RF and s["transferred_out"] > 0:
                    if (s["total_avail"] - s["transferred_out"]) < s["safety"]:
                        s1_violations_by_site[s["site_key"]] = s1_violations_by_site.get(s["site_key"], 0) + 1

        phase1_all.extend(p1_lines)
        phase2_all.extend(p2_lines)

        # 只有有來源或有需求的 SKU 才列出於 SKU 對比表（保留完整決策焦點）
        if total_src_init > 0 or total_dst_init > 0:
            same_rate = (p1_qty / total_dst_init) if total_dst_init > 0 else 0.0
            cross_rate = (p12_qty / total_dst_init) if total_dst_init > 0 else 0.0
            if p12_qty == 0:
                advice = "無可配對調撥（缺來源或需求）"
            elif p2_qty == 0:
                advice = "同 OM 已足夠（毋須跨 OM）"
            elif p1_qty == 0:
                advice = "建議跨 OM（同 OM 無法解決）"
            elif (p12_rescued_zero > p1_rescued_zero) or ((cross_rate - same_rate) >= 0.15):
                advice = "建議跨 OM（同 OM 優先＋跨組補足）"
            else:
                advice = "可視物流成本選用同 OM 或跨 OM"

            sku_compare_rows.append({
                "Brand": brand,
                "SKU": sku,
                "SKU Desc": sku_desc,
                "Buyer": buyer,
                "Adj. MCH1": mch1,
                "D001 Net Stock Qty (CM)": sku_d001_net,
                "D001 On Order PO Qty (CM)": sku_d001_po,
                "套用情景": scenario_label,
                "決策來源": decision_source,
                "AI 建議情景": ai_suggest_scen,
                "AI 信心度": ai_conf_val,
                "AI 跨OM建議": ai_cross_hint,
                "均衡水位 (日)": round(eq_days, 1) if eq_days > 0 else 0.0,
                "總可轉出量 (件)": int(total_src_init),
                "總需求量 (件)": int(total_dst_init),
                "同OM調撥量 (件)": int(p1_qty),
                "跨OM增量 (件)": int(p2_qty),
                "跨OM合計調撥量 (件)": int(p12_qty),
                "同OM滿足率": round(same_rate, 4),
                "跨OM滿足率": round(cross_rate, 4),
                "滿足率提升": round(cross_rate - same_rate, 4),
                "同OM救回0貨店數": int(p1_rescued_zero),
                "跨OM救回0貨店數": int(p12_rescued_zero),
                "同OM單數": int(len(p1_lines)),
                "跨OM增量單數": int(len(p2_lines)),
                "建議採納方案": advice,
            })

    if progress_callback:
        progress_callback(0.85, "彙總同 OM／跨 OM 對比報表...")

    # 物化三份轉貨單：純同 OM（Phase 1）、跨 OM 完整版（Phase 1 + Phase 2）、跨 OM 增量版（Phase 2）
    same_rows = _materialize_plan_rows(phase1_all)
    cross_rows = _materialize_plan_rows(phase1_all + phase2_all)
    delta_rows = [r for r in cross_rows if r["調撥階段"] == _PHASE_CROSS_OM]

    plan_same_om_df = pd.DataFrame(same_rows, columns=_SMART_PLAN_COLUMNS)
    plan_cross_om_df = pd.DataFrame(cross_rows, columns=_SMART_PLAN_COLUMNS)
    plan_cross_delta_df = pd.DataFrame(delta_rows, columns=_SMART_PLAN_COLUMNS)

    sku_compare_df = pd.DataFrame(sku_compare_rows, columns=_SMART_SKU_COMPARE_COLUMNS)
    if not sku_compare_df.empty:
        sku_compare_df = sku_compare_df.sort_values(
            ["跨OM增量 (件)", "跨OM合計調撥量 (件)", "SKU"],
            ascending=[False, False, True],
        ).reset_index(drop=True)

    followup_df = pd.DataFrame(followup_rows, columns=_SMART_FOLLOWUP_COLUMNS)
    shop_summary_df = _build_shop_summary(
        plan_same_om_df, plan_cross_om_df, site_meta_map, s1_violations_by_site
    )
    om_matrix_df = _build_om_matrix(plan_cross_om_df)
    mch_summary_df = _build_smart_mch_summary(sku_compare_df)

    # 計算總覽 KPI 與對比表
    total_need_all = int(sku_compare_df["總需求量 (件)"].sum()) if not sku_compare_df.empty else 0
    total_supply_all = int(sku_compare_df["總可轉出量 (件)"].sum()) if not sku_compare_df.empty else 0
    same_qty_all = int(plan_same_om_df["轉貨數量 (件)"].sum()) if not plan_same_om_df.empty else 0
    cross_qty_all = int(plan_cross_om_df["轉貨數量 (件)"].sum()) if not plan_cross_om_df.empty else 0
    delta_qty_all = cross_qty_all - same_qty_all

    same_lines_n = len(plan_same_om_df)
    cross_lines_n = len(plan_cross_om_df)
    delta_lines_n = len(plan_cross_delta_df)

    same_fulfill_rate = (same_qty_all / total_need_all) if total_need_all > 0 else 0.0
    cross_fulfill_rate = (cross_qty_all / total_need_all) if total_need_all > 0 else 0.0

    same_rescued_zero_all = int(sku_compare_df["同OM救回0貨店數"].sum()) if not sku_compare_df.empty else 0
    cross_rescued_zero_all = int(sku_compare_df["跨OM救回0貨店數"].sum()) if not sku_compare_df.empty else 0

    same_skus_moved = int(plan_same_om_df["SKU"].nunique()) if not plan_same_om_df.empty else 0
    cross_skus_moved = int(plan_cross_om_df["SKU"].nunique()) if not plan_cross_om_df.empty else 0

    same_out_sites = int(plan_same_om_df["轉出 Site Code"].nunique()) if not plan_same_om_df.empty else 0
    cross_out_sites = int(plan_cross_om_df["轉出 Site Code"].nunique()) if not plan_cross_om_df.empty else 0
    same_in_sites = int(plan_same_om_df["接收 Site Code"].nunique()) if not plan_same_om_df.empty else 0
    cross_in_sites = int(plan_cross_om_df["接收 Site Code"].nunique()) if not plan_cross_om_df.empty else 0

    s1_violations_total = int(sum(s1_violations_by_site.values()))
    same_max_dests_sku, same_max_dests_batch = _max_dests_stats(plan_same_om_df)
    cross_max_dests_sku, cross_max_dests_batch = _max_dests_stats(plan_cross_om_df)

    if allow_macau_hk:
        if macau_hk_sku_set:
            _macau_compare_note = f"已開啟澳門→香港選項（只限 {len(macau_hk_sku_set)} 個指定 SKU）"
        else:
            _macau_compare_note = "已開啟澳門→香港選項（全部 SKU）"
    else:
        _macau_compare_note = "澳門 HD／Windy 已限制不跨往香港"

    compare_df = pd.DataFrame(
        [
            {
                "指標": "總調撥件數 (件)",
                "方案 A：純同 OM": f"{same_qty_all:,}",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_qty_all:,}",
                "跨 OM 增量／變化": f"+{delta_qty_all:,} 件（佔跨 OM 合計 {(delta_qty_all / cross_qty_all * 100):.1f}%）" if cross_qty_all > 0 else "0 件",
                "說明": "方案 B 完整保留方案 A 的同 OM 調撥，僅以剩餘貨源跨 OM 補足缺口",
            },
            {
                "指標": "調貨單行數 (筆)",
                "方案 A：純同 OM": f"{same_lines_n:,}",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_lines_n:,}",
                "跨 OM 增量／變化": f"+{delta_lines_n:,} 筆跨組單",
                "說明": "反映跨 OM 所需的額外跨區物流與審批工作量",
            },
            {
                "指標": "整體需求滿足率",
                "方案 A：純同 OM": f"{same_fulfill_rate * 100:.1f}%",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_fulfill_rate * 100:.1f}%",
                "跨 OM 增量／變化": f"+{(cross_fulfill_rate - same_fulfill_rate) * 100:.1f} 個百分點",
                "說明": f"總需求 {total_need_all:,} 件；總可轉出 {total_supply_all:,} 件",
            },
            {
                "指標": "救回 0 庫存緊急店舖次數",
                "方案 A：純同 OM": f"{same_rescued_zero_all:,}",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_rescued_zero_all:,}",
                "跨 OM 增量／變化": f"+{cross_rescued_zero_all - same_rescued_zero_all:,} 次",
                "說明": "淨庫存與在途皆為 0 但有銷量的店舖 × SKU 獲調入救援次數",
            },
            {
                "指標": "有產生調撥的 SKU 數",
                "方案 A：純同 OM": f"{same_skus_moved:,}",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_skus_moved:,}",
                "跨 OM 增量／變化": f"+{cross_skus_moved - same_skus_moved:,} SKU",
                "說明": f"全檔共 {len(grouped):,} 個 SKU（情景1：{scenario_sku_counts[SMART_RUN_S1]:,}｜情景2：{scenario_sku_counts[SMART_RUN_S2]:,}｜情景3：{scenario_sku_counts[SMART_RUN_S3]:,}｜情景4：{scenario_sku_counts[SMART_RUN_S4]:,}）",
            },
            {
                "指標": "涉及轉出店舖數／接收店舖數",
                "方案 A：純同 OM": f"{same_out_sites:,} 轉出 ／ {same_in_sites:,} 接收",
                "方案 B：跨 OM（同 OM 優先）": f"{cross_out_sites:,} 轉出 ／ {cross_in_sites:,} 接收",
                "跨 OM 增量／變化": f"+{cross_out_sites - same_out_sites:,} 轉出 ／ +{cross_in_sites - same_in_sites:,} 接收",
                "說明": "同一個 SKU 內任何店舖不重疊擔任轉出與接收",
            },
            {
                "指標": "情景 1 防返貨合規檢查（低於 Safety 違規數）",
                "方案 A：純同 OM": "0（100% 合規）" if s1_violations_total == 0 else f"{s1_violations_total}（異常）",
                "方案 B：跨 OM（同 OM 優先）": "0（100% 合規）" if s1_violations_total == 0 else f"{s1_violations_total}（異常）",
                "跨 OM 增量／變化": _macau_compare_note,
                "說明": "情景 1 所有 RF 轉出店調後「淨庫存＋在途」嚴格不低於 Safety Stock",
            },
            {
                "指標": "轉出店最多寄往店數（防搬運工檢核）",
                "方案 A：純同 OM": f"單 SKU 最多 {same_max_dests_sku} 間（整批最多 {same_max_dests_batch} 間）",
                "方案 B：跨 OM（同 OM 優先）": f"單 SKU 最多 {cross_max_dests_sku} 間（整批最多 {cross_max_dests_batch} 間）",
                "跨 OM 增量／變化": f"硬上限：每 SKU 最多 {max_recv} 間" if max_recv else "未設硬上限（不限）",
                "說明": (
                    "每間轉出店舖在同一 SKU 內嚴格不超過上限店數；多 SKU 時優先併箱複用已配對路線"
                    if consolidate_multi_sku_pairs
                    else "每間轉出店舖在同一 SKU 內嚴格不超過上限店數"
                ),
            },
        ],
        columns=_SMART_COMPARE_COLUMNS,
    )

    stats = {
        "total_skus": len(grouped),
        "s1_skus": scenario_sku_counts[SMART_RUN_S1],
        "s2_skus": scenario_sku_counts[SMART_RUN_S2],
        "s3_skus": scenario_sku_counts[SMART_RUN_S3],
        "s4_skus": scenario_sku_counts[SMART_RUN_S4],
        "total_supply_qty": total_supply_all,
        "total_need_qty": total_need_all,
        "same_om_qty": same_qty_all,
        "cross_om_qty": cross_qty_all,
        "cross_delta_qty": delta_qty_all,
        "same_om_lines": same_lines_n,
        "cross_om_lines": cross_lines_n,
        "cross_delta_lines": delta_lines_n,
        "same_om_fulfill_rate": same_fulfill_rate,
        "cross_om_fulfill_rate": cross_fulfill_rate,
        "same_om_rescued_zero": same_rescued_zero_all,
        "cross_om_rescued_zero": cross_rescued_zero_all,
        "same_om_skus": same_skus_moved,
        "cross_om_skus": cross_skus_moved,
        "same_om_out_sites": same_out_sites,
        "cross_om_out_sites": cross_out_sites,
        "same_om_in_sites": same_in_sites,
        "cross_om_in_sites": cross_in_sites,
        "s1_safety_violations": s1_violations_total,
        "followup_count": len(followup_df),
        "macau_source_qty": int(macau_source_qty_total),
        "macau_to_hk_lines": int(macau_to_hk_lines_total),
        "macau_to_hk_qty": int(macau_to_hk_qty_total),
        # 參數快照
        "run_mode": norm_run,
        "oos_strategy": norm_oos,
        "d001_threshold": d001_thr,
        "target_days": tgt_days,
        "balance_cap_days": cap_days,
        "s2_min_keep": min_keep_s2,
        "s2_zero_sales_keep": zero_keep_s2,
        "s3_intensity": norm_s3_int,
        "s3_receiver_mode": s3_receiver_mode,
        "s3_nature_priority": bool(s3_nature_priority),
        "s3_cap_enabled": bool(s3_cap_enabled),
        "s4_max_qty": max_qty_s4,
        "sales_basis": meta["sales_basis"],
        "sales_days": meta["sales_days"],
        "protect_new_product": bool(protect_new_product),
        "max_receive_sites_per_source": max_recv,
        "consolidate_multi_sku_pairs": bool(consolidate_multi_sku_pairs),
        "same_om_max_dests_per_source_sku": same_max_dests_sku,
        "cross_om_max_dests_per_source_sku": cross_max_dests_sku,
        "same_om_max_dests_per_source_total": same_max_dests_batch,
        "cross_om_max_dests_per_source_total": cross_max_dests_batch,
        "avoid_single_piece": bool(avoid_single_piece),
        "avoid_one_remainder": bool(avoid_one_remainder),
        "priority_sites": sorted(prio_set),
        "allow_macau_to_hk": allow_macau_hk,
        "macau_to_hk_skus": sorted(macau_hk_sku_set),
        "ai": ai_stats,
    }

    if progress_callback:
        progress_callback(1.0, "智能情景調撥分析完成")

    bundle = {
        "compare_df": compare_df,
        "om_matrix_df": om_matrix_df,
        "sku_compare_df": sku_compare_df,
        "plan_same_om_df": plan_same_om_df,
        "plan_cross_om_df": plan_cross_om_df,
        "plan_cross_delta_df": plan_cross_delta_df,
        "shop_summary_df": shop_summary_df,
        "mch_summary_df": mch_summary_df,
        "followup_df": followup_df,
        "stats": stats,
    }
    return bundle, warnings


def _empty_bundle(**params) -> dict[str, Any]:
    stats = {
        "total_skus": 0,
        "s1_skus": 0,
        "s2_skus": 0,
        "s3_skus": 0,
        "s4_skus": 0,
        "total_supply_qty": 0,
        "total_need_qty": 0,
        "same_om_qty": 0,
        "cross_om_qty": 0,
        "cross_delta_qty": 0,
        "same_om_lines": 0,
        "cross_om_lines": 0,
        "cross_delta_lines": 0,
        "same_om_fulfill_rate": 0.0,
        "cross_om_fulfill_rate": 0.0,
        "same_om_rescued_zero": 0,
        "cross_om_rescued_zero": 0,
        "same_om_skus": 0,
        "cross_om_skus": 0,
        "same_om_out_sites": 0,
        "cross_om_out_sites": 0,
        "same_om_in_sites": 0,
        "cross_om_in_sites": 0,
        "s1_safety_violations": 0,
        "followup_count": 0,
        "macau_source_qty": 0,
        "macau_to_hk_lines": 0,
        "macau_to_hk_qty": 0,
        **params,
    }
    return {
        "compare_df": pd.DataFrame(columns=_SMART_COMPARE_COLUMNS),
        "om_matrix_df": pd.DataFrame(columns=["轉出 OM \\ 接收 OM", "總轉出 (件)"]),
        "sku_compare_df": pd.DataFrame(columns=_SMART_SKU_COMPARE_COLUMNS),
        "plan_same_om_df": pd.DataFrame(columns=_SMART_PLAN_COLUMNS),
        "plan_cross_om_df": pd.DataFrame(columns=_SMART_PLAN_COLUMNS),
        "plan_cross_delta_df": pd.DataFrame(columns=_SMART_PLAN_COLUMNS),
        "shop_summary_df": pd.DataFrame(columns=_SMART_SHOP_SUMMARY_COLUMNS),
        "mch_summary_df": pd.DataFrame(columns=_SMART_MCH_SUMMARY_COLUMNS),
        "followup_df": pd.DataFrame(columns=_SMART_FOLLOWUP_COLUMNS),
        "stats": stats,
    }


def _max_dests_stats(plan_df: pd.DataFrame) -> tuple[int, int]:
    """回傳 (單一 SKU 轉出店最多寄往店數, 整批單一轉出店最多寄往不同店數)。"""
    if plan_df.empty:
        return 0, 0
    src_norm = plan_df["轉出 Site Code"].astype(str).str.upper()
    dst_norm = plan_df["接收 Site Code"].astype(str).str.upper()
    sku_norm = plan_df["SKU"].astype(str)
    per_sku = dst_norm.groupby([sku_norm, src_norm], sort=False).nunique()
    per_batch = dst_norm.groupby(src_norm, sort=False).nunique()
    return int(per_sku.max()) if not per_sku.empty else 0, int(per_batch.max()) if not per_batch.empty else 0


def _build_shop_summary(
    plan_same_df: pd.DataFrame,
    plan_cross_df: pd.DataFrame,
    site_meta_map: dict[str, tuple[str, str, str, str]],
    s1_violations: dict[str, int],
) -> pd.DataFrame:
    def _agg(df: pd.DataFrame, site_col: str, dest_col: str | None = None) -> dict[str, tuple[int, int, int]]:
        if df.empty:
            return {}
        df_tmp = pd.DataFrame({
            "_key": df[site_col].astype(str).str.upper(),
            "SKU": df["SKU"],
            "qty": df["轉貨數量 (件)"],
            "_dst": df[dest_col].astype(str).str.upper() if dest_col else "",
        })
        g = df_tmp.groupby("_key", sort=False).agg(
            skus=("SKU", "nunique"),
            qty=("qty", "sum"),
            dests=("_dst", "nunique"),
        )
        return {k: (int(v.skus), int(v.qty), int(v.dests) if dest_col else 0) for k, v in g.iterrows()}

    same_out = _agg(plan_same_df, "轉出 Site Code", "接收 Site Code")
    same_in = _agg(plan_same_df, "接收 Site Code")
    cross_out = _agg(plan_cross_df, "轉出 Site Code", "接收 Site Code")
    cross_in = _agg(plan_cross_df, "接收 Site Code")

    involved = sorted(
        set(same_out) | set(same_in) | set(cross_out) | set(cross_in) | set(s1_violations)
    )
    rows = []
    for sk in involved:
        s_code, s_name, s_nat, s_om = site_meta_map.get(sk, (sk, "", "", ""))
        so_sku, so_qty, so_dests = same_out.get(sk, (0, 0, 0))
        si_sku, si_qty, _ = same_in.get(sk, (0, 0, 0))
        co_sku, co_qty, co_dests = cross_out.get(sk, (0, 0, 0))
        ci_sku, ci_qty, _ = cross_in.get(sk, (0, 0, 0))
        rows.append({
            "Site Code": s_code,
            "Shop Name": s_name,
            "Shop Nature": s_nat,
            "OM": s_om,
            "同OM轉出SKU數": so_sku,
            "同OM轉出件數": so_qty,
            "同OM轉出目標店數": so_dests,
            "同OM接收SKU數": si_sku,
            "同OM接收件數": si_qty,
            "跨OM總轉出SKU數": co_sku,
            "跨OM總轉出件數": co_qty,
            "跨OM總轉出目標店數": co_dests,
            "跨OM總接收SKU數": ci_sku,
            "跨OM總接收件數": ci_qty,
            "情景1低於Safety違規數": int(s1_violations.get(sk, 0)),
        })
    df = pd.DataFrame(rows, columns=_SMART_SHOP_SUMMARY_COLUMNS)
    if not df.empty:
        df = df.sort_values(["OM", "Site Code"]).reset_index(drop=True)
    return df


def _build_om_matrix(plan_cross_df: pd.DataFrame) -> pd.DataFrame:
    """建立 OM 互調矩陣（橫列＝轉出 OM、直欄＝接收 OM），一眼看出同組與跨組流向。"""
    if plan_cross_df.empty:
        return pd.DataFrame(columns=["轉出 OM \\ 接收 OM", "同OM調撥 (件)", "跨OM流出 (件)", "總轉出 (件)"])
    oms = sorted(set(plan_cross_df["轉出店 OM"]).union(set(plan_cross_df["接收店 OM"])))
    piv = (
        plan_cross_df.pivot_table(
            index="轉出店 OM",
            columns="接收店 OM",
            values="轉貨數量 (件)",
            aggfunc="sum",
            fill_value=0,
        )
        .reindex(index=oms, columns=oms, fill_value=0)
    )
    rows = []
    for src_om in oms:
        row: dict[str, Any] = {"轉出 OM \\ 接收 OM": src_om}
        same_q = int(piv.loc[src_om, src_om])
        total_q = int(piv.loc[src_om].sum())
        for dst_om in oms:
            row[dst_om] = int(piv.loc[src_om, dst_om])
        row["同OM調撥 (件)"] = same_q
        row["跨OM流出 (件)"] = total_q - same_q
        row["總轉出 (件)"] = total_q
        rows.append(row)
    # 合計列
    tot_row: dict[str, Any] = {"轉出 OM \\ 接收 OM": "合計"}
    for dst_om in oms:
        tot_row[dst_om] = int(piv[dst_om].sum())
    tot_row["同OM調撥 (件)"] = sum(r["同OM調撥 (件)"] for r in rows)
    tot_row["跨OM流出 (件)"] = sum(r["跨OM流出 (件)"] for r in rows)
    tot_row["總轉出 (件)"] = sum(r["總轉出 (件)"] for r in rows)
    rows.append(tot_row)
    return pd.DataFrame(rows)


def _build_smart_mch_summary(sku_compare_df: pd.DataFrame) -> pd.DataFrame:
    if sku_compare_df.empty:
        return pd.DataFrame(columns=_SMART_MCH_SUMMARY_COLUMNS)
    df = sku_compare_df.copy()
    df["_mch"] = df["Adj. MCH1"].replace("", "(空白)")
    g = df.groupby("_mch", sort=True).agg(
        skus=("SKU", "nunique"),
        supply=("總可轉出量 (件)", "sum"),
        need=("總需求量 (件)", "sum"),
        same_q=("同OM調撥量 (件)", "sum"),
        delta_q=("跨OM增量 (件)", "sum"),
        cross_q=("跨OM合計調撥量 (件)", "sum"),
    ).reset_index()
    g["同OM滿足率"] = np.where(g["need"] > 0, (g["same_q"] / g["need"]).round(4), 0.0)
    g["跨OM滿足率"] = np.where(g["need"] > 0, (g["cross_q"] / g["need"]).round(4), 0.0)
    out = pd.DataFrame({
        "Adj. MCH1": g["_mch"],
        "涉及SKU數": g["skus"].astype(int),
        "總可轉出量 (件)": g["supply"].astype(int),
        "總需求量 (件)": g["need"].astype(int),
        "同OM調撥量 (件)": g["same_q"].astype(int),
        "跨OM增量 (件)": g["delta_q"].astype(int),
        "跨OM合計調撥量 (件)": g["cross_q"].astype(int),
        "同OM滿足率": g["同OM滿足率"],
        "跨OM滿足率": g["跨OM滿足率"],
    }, columns=_SMART_MCH_SUMMARY_COLUMNS)
    return out.sort_values("跨OM合計調撥量 (件)", ascending=False).reset_index(drop=True)


# ─── Excel 報表匯出 ────────────────────────────────────────────────────────────

def _append_sum_total_row(df: pd.DataFrame, sum_cols: list[str]) -> pd.DataFrame:
    if df.empty:
        return df
    total = {c: int(df[c].sum()) for c in sum_cols if c in df.columns}
    return _with_total_row(df, total)


def _write_smart_table(
    ws,
    df: pd.DataFrame,
    *,
    col_styles: dict[str, tuple[str, str]] | None = None,
    bold_columns: tuple[str, ...] = (),
    auto_filter: bool = True,
) -> None:
    """複用轉貨表寫入工具，並為智能調撥專用百分比與小數欄位套用格式。"""
    _write_transfer_table(
        ws,
        df,
        auto_filter=auto_filter,
        column_styles=col_styles,
        bold_data_columns=bold_columns,
    )
    if df.empty:
        return
    headers = list(df.columns)
    for col_idx, h in enumerate(headers, start=1):
        if h in _SMART_PCT_COLUMNS:
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(row=r, column=col_idx)
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    cell.number_format = "0.0%"
        elif h in _SMART_DECIMAL_COLUMNS:
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(row=r, column=col_idx)
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    cell.number_format = "0.0"


def generate_excel_smart_transfer(
    bundle: dict[str, Any],
    *,
    nature_label: str = "全部",
    mch_filter_label: str = "全部（未排除）",
    progress_callback=None,
) -> BytesIO:
    """產生智能情景調撥 Excel 報表（9 張工作表）：
    1. 說明
    2. 方案對比摘要（KPI 對照 ＋ OM 互調矩陣）
    3. SKU 情景與對比總表
    4. 轉貨單（同OM版）
    5. 轉貨單（跨OM版-同OM優先）
    6. 跨OM增量明細
    7. 店舖彙總
    8. MCH1 分類彙總
    9. 待跟進清單
    """
    stats = dict(bundle.get("stats") or {})
    if progress_callback:
        progress_callback(0.05, "建立智能調撥 Excel 工作簿...")

    wb = Workbook()

    # 1. 說明頁
    ws_guide = wb.active
    ws_guide.title = "說明"
    prio_list = stats.get("priority_sites") or []
    ai_info = stats.get("ai") or {}
    if ai_info.get("enabled"):
        _ai_summary = (
            f"已開啟（首選：{ai_info.get('requested_model', '')}；"
            f"備援：{ai_info.get('fallback_model', '') or '無'}"
            + ("【已觸發備援】" if ai_info.get("fallback_triggered") else "")
            + f"；已評分 {int(ai_info.get('evaluated_skus', 0)):,} SKU、"
            f"高信心採納 {int(ai_info.get('applied_skus', 0)):,}、"
            f"估算 US${float(ai_info.get('estimated_cost_usd', 0.0)):.4f}）"
        )
    else:
        _ai_summary = "未開啟（純本機規則運算，0 資料外傳）"
    if stats.get("allow_macau_to_hk"):
        _macau_skus = [str(x) for x in (stats.get("macau_to_hk_skus") or [])]
        if _macau_skus:
            _macau_preview = "、".join(_macau_skus[:10])
            if len(_macau_skus) > 10:
                _macau_preview += f" 等 {len(_macau_skus)} 個"
            _macau_desc = (
                f"已開啟「允許澳門調貨至香港」選項：只限指定 {len(_macau_skus)} 個 SKU"
                f"（{_macau_preview}）可由澳門 HD／Windy 調往香港 HA／HB／HC；其餘 SKU 仍禁止"
            )
        else:
            _macau_desc = "已開啟「允許澳門調貨至香港」選項：全部 SKU 可由澳門 HD／Windy 來源調往香港 HA／HB／HC"
    else:
        _macau_desc = "已啟用（HD 店舖禁止調往香港 HA／HB／HC；Windy 來源只限 Windy 內部流轉）"
    _max_recv_val = stats.get("max_receive_sites_per_source")
    _params = [
        ("運行模式", smart_run_mode_label(stats.get("run_mode"))),
        ("AI Decision Model 情景路由", _ai_summary),
        ("D001 無貨預設策略", smart_oos_strategy_label(stats.get("oos_strategy"))),
        ("D001 有貨判定門檻", f"D001 Net Stock Qty (CM) > {int(stats.get('d001_threshold', 0)):,} 件視為有貨；≤ 此值視為無貨"),
        ("情景 1 目標均衡天數", f"{int(stats.get('target_days', _DEFAULT_TARGET_DAYS))} 日（嚴守調後「淨庫存＋在途」≥ Safety Stock）"),
        ("情景 2 破 Safety 保底", f"有銷量低銷 RF 店最低保留 {int(stats.get('s2_min_keep', _DEFAULT_S2_MIN_KEEP))} 件；均衡水位上限 {int(stats.get('balance_cap_days', _DEFAULT_BALANCE_CAP_DAYS))} 日；零銷 RF 留 {int(stats.get('s2_zero_sales_keep', 0))} 件"),
        ("情景 3 集中強度", smart_s3_intensity_label(stats.get("s3_intensity"))),
        ("情景 4 均分件數上限", f"{int(stats.get('s4_max_qty', _DEFAULT_S4_MAX_QTY))} 件（D001 無貨不看銷量按件數拉平；總可用 ≥ 此值不接收；未開業新店不參與）"),
        ("轉出店轉出上限（每 SKU）", f"最多 {int(_max_recv_val)} 間接收店（硬上限，同 OM＋跨 OM 合計）" if _max_recv_val else "不限（可自由配對多間接收店）"),
        ("多 SKU 併箱配對偏好", "已開啟（多 SKU 時優先複用已配對的轉出店→接收店路線）" if stats.get("consolidate_multi_sku_pairs", True) else "未開啟"),
        ("銷量計算口徑", f"{smart_sales_basis_label(stats.get('sales_basis'))}（分母 {int(stats.get('sales_days', 90))} 日）"),
        ("澳門／香港區域限制", _macau_desc),
        ("關注優先店舖", "、".join(prio_list) if prio_list else "未指定"),
        ("Shop Nature 篩選", nature_label),
        ("MCH 篩選", mch_filter_label),
    ]
    _logic = [
        "【雙軌同時計算（同 OM 優先）】系統一次同步輸出「方案 A：純同 OM」與「方案 B：跨 OM（同 OM 優先）」。方案 B 的 Phase 1 與方案 A 100% 一致，Phase 2 只動用同 OM 配對後剩餘的可轉出量去補足同 OM 尚未滿足的需求，確保同組內能解決的絕不跨組。",
        "【情景 1：D001 有貨 — 嚴守 Safety 均衡調撥】ND 店全數優先轉出；RF 來源店以「總可用庫存（淨庫存＋在途）」計入底線，調出後總可用庫存嚴格不低於 Adj. Safety Stock，杜絕調出後又觸發自動返貨。接收端以水位拉平法平均分配。",
        "【情景 2：D001 無貨 — 破 Safety 均衡調撥】倉庫無返貨來源，打破 Safety 限制，改以全線 RF 池均衡周轉天數作水位拉平；有銷量低銷店舖預設保留最低 2 件陳列保底，零銷售 RF 店（非 90 天內新品）預設全數轉出。",
        "【情景 3：D001 無貨 — 集中銷售調撥】ND 與無銷售 RF 店全數轉出（新品保護可開關）；低銷售 RF 店依「標準集中」（極低銷全出、一般低銷取 Safety×50% 與 7 日銷量較小值保留）或「極致集中」盡量轉出，按 transfer_rules 階梯集中配給高銷量 RF 店舖。",
        "【情景 4：D001 無貨 — 均分件數（不看銷量）】以件數拉平全線存貨（目標＝min(上限件數, 全線店均件數)，預設上限 10 件）：已達上限件數的店舖不論銷量高低一律不接收；有銷量 RF 店只抽高於目標件數部分（低於或等於目標件數不抽貨）；同層級轉出店按周轉天數（Turnday）由高至低排序出貨，並輪流出貨（每間店每輪最多出給 2 間接收店便輪到下一間）；0 銷量 RF 店不接收（低於或等於上限不抽貨，超過上限才轉出）；ND 維持正常限制（只出不進）；未開業新店不參與調撥。",
        "【安全守衛與後處理】同 SKU 最高銷量 RF 店不作轉出；ND 永不接收；0 銷量店不接收；同一店舖不兼任轉出與接收；Shop Blocked Qty (CM) 已預先扣減；可設每間轉出店舖每個 SKU 最多轉出至幾間接收店（預設最多 2 間硬上限，同 OM＋跨 OM 合計，避免單店做搬運工），多 SKU 時優先併箱複用已配對路線；後處理消除 1 件零碎轉貨並避免來源剩 1 件（情景 1 帶 Cap Guard，零違規）。",
    ]
    if stats.get("allow_macau_to_hk"):
        _logic.append(
            "【澳門調貨至香港（選用）】已按選項放寬澳門→香港邊界：澳門 HD／Windy 來源可調往香港 HA／HB／HC"
            + ("（只限本檔指定 SKU）" if stats.get("macau_to_hk_skus") else "（全部 SKU）")
            + "；其餘地區限制（Windy 來源只限 Windy 內部流轉的其餘情況）與所有安全守衛不變。"
        )
    _tips = [
        "先看「方案對比摘要」與「SKU 情景與對比總表」，判斷跨 OM 帶來的滿足率提升是否值得額外跨區物流。",
        "若採納同 OM 方案，直接執行「轉貨單（同OM版）」；若採納跨 OM 方案，執行「轉貨單（跨OM版-同OM優先）」，並可把「跨OM增量明細」獨立交予主管審批。",
        "請留意「待跟進清單」：當中列出情景 1 中仍為 RF 的 90 日零銷店（建議轉 ND 後清出）及 D001 無貨但有在途 PO 的 SKU。",
    ]
    _write_guide_sheet(
        ws_guide,
        title="智能情景調撥模式（Smart Reallocation）說明",
        subtitle="按 D001 存量自動分流三大情景，同步對比「同 OM」與「跨 OM（同 OM 優先）」調撥方案",
        params=_params,
        logic=_logic,
        sheet_rows=[
            ("方案對比摘要", "同 OM vs 跨 OM 關鍵 KPI 對照表（下方附 OM 互調矩陣）", "先比較滿足率提升與額外跨組單數，決定採納同 OM 或跨 OM"),
            ("SKU 情景與對比總表", "逐 SKU 列出套用情景、D001 存量、同／跨 OM 滿足率與建議", "優先篩選「建議跨 OM」與「滿足率提升」較高的 SKU"),
            ("轉貨單（同OM版）", "純 Phase 1 同組內調撥執行單（不跨 OM）", "可直接下發各 OM 執行，完全不涉及跨區調撥"),
            ("轉貨單（跨OM版-同OM優先）", "完整 Phase 1（同OM優先）＋ Phase 2（跨OM補足）執行單", "「調撥階段」標註同OM優先／跨OM補足，Phase 1 與同OM版 100% 一致"),
            ("跨OM增量明細", "僅列 Phase 2 跨區調撥單", "方便營運主管單獨審批跨 OM 調貨"),
            ("店舖彙總", "各店同／跨 OM 轉出與接收統計", "核對「情景1低於Safety違規數」必為 0"),
            ("MCH1 分類彙總", "按 Adj. MCH1 彙總同／跨 OM 調撥量與滿足率", "從大類視角檢視調撥覆蓋度"),
            ("待跟進清單", "情景 1 零銷 RF 店建議轉 ND 與 D001 在途 PO 風險提示", "搭配調貨同步做 ND 退場與到貨覆核"),
        ],
        tips=_tips,
        images=[
            {
                "path": "assets/smart_transfer_overview.png",
                "section": "⑤ 30 秒對號入座：甚麼情況，按哪個調貨情景按鈕？",
                "width_px": 920,
            },
            {
                "path": "assets/smart_transfer_waterfill.png",
                "section": "⑥ 看圖秒懂範例 1：倉庫有貨（守 Safety）vs 倉庫無貨（破 Safety 留 2 件）平均分配",
                "width_px": 920,
            },
            {
                "path": "assets/smart_transfer_examples.png",
                "section": "⑦ 看圖秒懂範例 2：斷貨集中銷售前後變化 ＋ 先同 OM 再跨 OM（澳門不調往香港）",
                "width_px": 920,
            },
            {
                "path": "assets/smart_transfer_ai_decision.png",
                "section": "⑧ 白話看懂「選用 AI 幫手」：AI 負責甚麼？為何公司資料不會外洩？",
                "width_px": 920,
            },
        ],
    )

    # 2. 方案對比摘要（KPI 對照 ＋ OM 互調矩陣）
    if progress_callback:
        progress_callback(0.20, "寫入方案對比摘要...")
    ws_cmp = wb.create_sheet("方案對比摘要")
    compare_df = bundle.get("compare_df", pd.DataFrame(columns=_SMART_COMPARE_COLUMNS))
    _write_smart_table(ws_cmp, compare_df, auto_filter=False)

    om_matrix_df = bundle.get("om_matrix_df", pd.DataFrame())
    if not om_matrix_df.empty:
        start_row = ws_cmp.max_row + 3
        ws_cmp.cell(row=start_row - 1, column=1, value="OM 互調矩陣（跨 OM 版・單位：件｜橫列＝轉出 OM、直欄＝接收 OM）")
        for c_idx, col_name in enumerate(om_matrix_df.columns, start=1):
            ws_cmp.cell(row=start_row, column=c_idx, value=col_name)
        for r_off, row_vals in enumerate(om_matrix_df.itertuples(index=False, name=None), start=1):
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws_cmp.cell(row=start_row + r_off, column=c_idx, value=val)
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell.number_format = "#,##0"

    # 3. SKU 情景與對比總表
    if progress_callback:
        progress_callback(0.35, "寫入 SKU 情景與對比總表...")
    ws_sku = wb.create_sheet("SKU 情景與對比總表")
    sku_df = bundle.get("sku_compare_df", pd.DataFrame(columns=_SMART_SKU_COMPARE_COLUMNS))
    _write_smart_table(ws_sku, sku_df)

    # 4. 轉貨單（同OM版）
    if progress_callback:
        progress_callback(0.50, "寫入轉貨單（同OM版）...")
    ws_same = wb.create_sheet("轉貨單（同OM版）")
    same_df = bundle.get("plan_same_om_df", pd.DataFrame(columns=_SMART_PLAN_COLUMNS))
    _write_smart_table(
        ws_same,
        _append_sum_total_row(same_df, ["轉貨數量 (件)"]),
        col_styles=_SMART_PLAN_STYLES,
        bold_columns=_SMART_PLAN_BOLD_COLUMNS,
    )

    # 5. 轉貨單（跨OM版-同OM優先）
    if progress_callback:
        progress_callback(0.65, "寫入轉貨單（跨OM版-同OM優先）...")
    ws_cross = wb.create_sheet("轉貨單（跨OM版-同OM優先）")
    cross_df = bundle.get("plan_cross_om_df", pd.DataFrame(columns=_SMART_PLAN_COLUMNS))
    _write_smart_table(
        ws_cross,
        _append_sum_total_row(cross_df, ["轉貨數量 (件)"]),
        col_styles=_SMART_PLAN_STYLES,
        bold_columns=_SMART_PLAN_BOLD_COLUMNS,
    )

    # 6. 跨OM增量明細
    if progress_callback:
        progress_callback(0.78, "寫入跨OM增量明細...")
    ws_delta = wb.create_sheet("跨OM增量明細")
    delta_df = bundle.get("plan_cross_delta_df", pd.DataFrame(columns=_SMART_PLAN_COLUMNS))
    _write_smart_table(
        ws_delta,
        _append_sum_total_row(delta_df, ["轉貨數量 (件)"]),
        col_styles=_SMART_PLAN_STYLES,
        bold_columns=_SMART_PLAN_BOLD_COLUMNS,
    )

    # 7. 店舖彙總
    ws_shop = wb.create_sheet("店舖彙總")
    shop_df = bundle.get("shop_summary_df", pd.DataFrame(columns=_SMART_SHOP_SUMMARY_COLUMNS))
    _write_smart_table(
        ws_shop,
        _append_sum_total_row(
            shop_df,
            [
                "同OM轉出件數", "同OM接收件數", "跨OM總轉出件數", "跨OM總接收件數", "情景1低於Safety違規數",
            ],
        ),
    )

    # 8. MCH1 分類彙總
    ws_mch = wb.create_sheet("MCH1 分類彙總")
    mch_df = bundle.get("mch_summary_df", pd.DataFrame(columns=_SMART_MCH_SUMMARY_COLUMNS))
    _write_smart_table(ws_mch, mch_df)

    # 9. 待跟進清單
    ws_follow = wb.create_sheet("待跟進清單")
    follow_df = bundle.get("followup_df", pd.DataFrame(columns=_SMART_FOLLOWUP_COLUMNS))
    _write_smart_table(ws_follow, follow_df)

    wb.properties.title = SMART_TRANSFER_MODE_NAME
    if progress_callback:
        progress_callback(0.95, "輸出 Excel 檔案...")
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    if progress_callback:
        progress_callback(1.0, "完成")
    return buf
