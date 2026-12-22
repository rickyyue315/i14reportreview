# -*- coding: utf-8 -*-
"""GMROI Safety Review 模式：SKU × Shop 安全庫存檢討＋GMROI DOS 上限封頂＋4 大風險警示。

專為「500 隻 SKU × 95 間店舖（約 4.75 萬行）分批檢視」及全線檔案設計：
- 全部定位門檻、GMROI DOS 上限封頂與 4 大風險警示均採絕對門檻與逐 SKU／逐列獨立計算，
  只要同一 SKU 帶齊全線店舖，分批執行與全線執行的結果 100% 一致。
- 沿用 Safety Stock Review 計算引擎，疊加「GMROI 店舖 DOS 上限封頂」與「4 大風險警示標記」。
- 產出 7 張工作表，首頁及介面皆附清晰用途說明；「店舖行動清單」自動隱藏成本與毛利敏感欄位。
"""
from __future__ import annotations

import calendar
import datetime
import math
from io import BytesIO
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from modes.common import (
    _auto_width,
    _cached_safe_sku_series,
    _cached_shop_names,
    _clean_dataframe,
    _display_safety_header,
    _extract_sku_desc,
    _normalize_ref_date,
    _parse_launch_dates,
    _resolve_column_name,
    _safe_default_series,
    _safe_numeric,
    _standardize_safety_column,
    _write_guide_sheet,
    _write_raw_placeholder,
)
from modes.framework import _attach_sales_classification_columns, _hybrid_sales_params
from modes.shop_simplify import _shop_simplify_net_sales_window

__all__ = [
    "GMROI_SAFETY_MODE_NAME",
    "GMROI_ROLE_ORDER",
    "build_gmroi_dos_reference_df",
    "build_safety_decision_guide_df",
    "render_gmroi_safety_quick_guide",
    "transform_gmroi_safety",
    "generate_excel_gmroi_safety",
]

GMROI_SAFETY_MODE_NAME = "GMROI Safety Review"

GMROI_ROLE_ORDER = [
    "低 GP 快流（引流引擎）",
    "高 GP 主力（利潤引擎）",
    "中 GP 常銷主力",
    "高 GP 慢流（防積壓）",
    "低 GP 慢流（高風險）",
    "新品觀察（≤90日）",
    "零銷量／滯銷待清",
    "未能推算 GP（缺成本）",
]


def build_gmroi_dos_reference_df(
    target_gmroi: float = 2.5,
    store_dos_share: float = 0.25,
    store_cap_min_days: float = 4.0,
) -> pd.DataFrame:
    """回傳不同 GP% 下的全線最高 DOS 上限與店舖 Safety 上限速查表。"""
    tg = max(0.1, float(target_gmroi))
    share = min(max(float(store_dos_share), 0.10), 0.80)
    min_d = max(1.0, float(store_cap_min_days))
    presets = [
        ("名牌快流（引流款）", 0.15, "上限極緊，切忌在店舖囤貨；緩衝留於 D001，靠 2 日補貨周轉"),
        ("品牌主力快流", 0.20, "維持高頻率補貨，店舖只留短期緩衝，避免壓貨拖低 GMROI"),
        ("中低毛利常銷", 0.25, "約 7 週全線上限；須留意推廣前提前入貨會拉高平均存貨"),
        ("均衡常銷主力", 0.30, "緩衝空間較充裕，保持穩定補貨節奏"),
        ("中高 GP 利潤款", 0.40, "避免過度鋪貨至低人流分店，按實銷精準配置"),
        ("高 GP 慢流 / 獨家", 0.45, "雖有近 4 個月上限，為防滯銷切忌用盡額度，建議採 Min Display"),
    ]
    rows: list[dict[str, Any]] = []
    for label, gp, note in presets:
        full_dos = round(365.0 * gp / ((1.0 - gp) * tg), 1)
        store_dos = round(max(min_d, full_dos * share), 1)
        rows.append({
            "商品類型示例": label,
            "估算 GP%": gp,
            "全線最高 DOS 上限 (日)": full_dos,
            "店舖 Safety 上限 (日)": store_dos,
            "管理解讀": note,
        })
    return pd.DataFrame(rows)


def build_safety_decision_guide_df() -> pd.DataFrame:
    """回傳「如何決定調整 Safety」五大實戰情境速查決策表。"""
    return pd.DataFrame([
        {
            "常見情境": "1A. 快流缺貨，但 D001 有貨",
            "先看哪些指標": "RF 缺貨率、D001 現貨 > 0、店舖周轉天數",
            "如何決定調整 Safety": "適度上調高銷缺貨店舖 Safety（以 GMROI 店舖上限為天花板，不盲目大加）",
            "RP / Buyer / 店舖配合動作": "RP 主責由 D001 於 2 日內動態補派；店舖核查貨架陳列與實際客流",
        },
        {
            "常見情境": "1B. 快流缺貨，且 D001 見底",
            "先看哪些指標": "RF 缺貨率、D001 現貨 = 0",
            "如何決定調整 Safety": "暫不盲目大幅上調店舖 Safety（倉無貨時調高亦無補），維持合理目標水位",
            "RP / Buyer / 店舖配合動作": "Buyer 主責緊急追貨或提前 PO 補回 D001 緩衝池；RP 暫先調撥餘貨",
        },
        {
            "常見情境": "2. 低 GP 快流 DOS 超出上限",
            "先看哪些指標": "估算 GP%、全線實際 DOS ＞ 目標 DOS 上限",
            "如何決定調整 Safety": "下調過高店舖 Safety（套用 GMROI 上限封頂，嚴守 3 件 MOQ 保底）",
            "RP / Buyer / 店舖配合動作": "Buyer 煞停新 PO；RP 停止一次派清，將安全緩衝集中留於 D001",
        },
        {
            "常見情境": "3. 高 GP 慢流「高 Safety ＋ 低周轉」",
            "先看哪些指標": "估算 GP% ≥ 40%、全線 DOS ≥ 90 日、現時 Safety 偏高",
            "如何決定調整 Safety": "下調 Safety 至 Min Display（保底 3 件），釋放被鎖死的現金與貨架",
            "RP / Buyer / 店舖配合動作": "RP 抽紅燈調低 Safety 並安排跨店調撥／回倉；Buyer 評估捆綁促銷或清貨",
        },
        {
            "常見情境": "4. 店舖兩極積壓，但 D001 見底",
            "先看哪些指標": "D001 佔全線存貨 < 15%、同時有店缺貨與有店 DOS > 45 日",
            "如何決定調整 Safety": "下調弱店與零銷店 Safety（零銷舊品歸零），把額度集中至核心旺店",
            "RP / Buyer / 店舖配合動作": "RP 停止平均首派、將積壓店多餘存貨調往缺貨店或回倉重建 D001 緩衝池",
        },
    ])


def render_gmroi_safety_quick_guide(
    st_module,
    *,
    target_gmroi: float = 2.5,
    store_dos_share: float = 0.25,
    store_cap_min_days: float = 4.0,
) -> None:
    """在 Streamlit 介面渲染簡約版 GMROI、DOS 與 Safety 調整決策解讀。"""
    tg = max(0.1, float(target_gmroi))
    share_pct = int(round(min(max(float(store_dos_share), 0.10), 0.80) * 100))
    min_d = max(1.0, float(store_cap_min_days))
    ex_full_dos = round(365.0 * 0.15 / (0.85 * tg), 1)
    ex_store_dos = round(max(min_d, ex_full_dos * (share_pct / 100.0)), 1)

    st_module.markdown(
        f"""
### 1️⃣ 什麼是 GMROI？（毛利投資回報率）
> **一句話理解：每投入 HK$1 存貨成本於 D001 總倉及全線店舖一年，可為公司賺取多少 HK$ 毛利？**

- **公式**：`GMROI ＝ 年化毛利額 ÷ 平均全線存貨成本 ＝ GP% ÷ (1 − GP%) × 存貨周轉率`
- **為何要看 GMROI 而不只看 GP%**：`GP%` 只反映單件貨品售出時的毛利比例；**低毛利名牌快流（如 15% GP、年轉 12 次 → GMROI 2.12x）**，資金回報可跑贏 **高毛利慢流（如 45% GP、年轉 2 次 → GMROI 1.64x）**，更遠勝高毛利滯銷貨（0.80x 虧蝕現金流）。

---

### 2️⃣ 什麼是 DOS 與 GMROI DOS 上限？
- **DOS（Days of Supply，存貨可售天數）**：現有存貨（D001 ＋ 店舖）按現時日均銷量計算，足夠售賣多少日。
- **反推公式**：`全線最高平均 DOS 上限 ＝ 365 × GP% ÷ ((1 − GP%) × 目標 GMROI)`
- **倉店分工邏輯**：D001 總倉 → 店舖僅需 **2 日** 補貨，因此毋須將全部緩衝塞在店舖。系統按 **「店舖 DOS 上限佔比 {share_pct}%（最低 {min_d:.1f} 日）」** 封頂店舖 Safety，把其餘空間留於 D001 總倉作 Risk Pooling 動態補派（例：15% GP 在目標 **{tg:.2f}x** 下，全線上限 **{ex_full_dos:.1f} 日**，店舖 Safety 上限為 **{ex_store_dos:.1f} 日**）。
        """
    )

    dos_df = build_gmroi_dos_reference_df(tg, store_dos_share, min_d)
    dos_disp = dos_df.copy()
    dos_disp["估算 GP%"] = dos_disp["估算 GP%"] * 100.0
    st_module.dataframe(
        dos_disp,
        width="stretch",
        hide_index=True,
        column_config={
            "估算 GP%": st_module.column_config.NumberColumn(format="%.1f%%"),
            "全線最高 DOS 上限 (日)": st_module.column_config.NumberColumn(format="%.1f"),
            "店舖 Safety 上限 (日)": st_module.column_config.NumberColumn(format="%.1f"),
        },
    )
    st_module.caption(
        f"📌 上表已按目前設定（目標 GMROI **{tg:.2f}x**、店舖佔比 **{share_pct}%**、最低 **{min_d:.1f} 日**）即時換算。"
    )

    st_module.markdown(
        """
---

### 3️⃣ 如何決定調整 Safety？（三步決策法 ＋ 5 大情境速查）
1. **第一步｜先守 GMROI 紅線（防過度囤貨）**：若基礎建議（周轉天數／服務水平）高於該商品 GP% 所容許的店舖 DOS 上限，系統自動封頂（同時嚴守貨倉補貨 MOQ **最低 3 件**保底，舊品零銷量則歸零）。
2. **第二步｜再看 D001 有無貨（分清 RP 與 Buyer 責任）**：同為快流缺貨，**D001 有貨（警示 1A）** 才由 RP 上調急需店 Safety 並補派；**D001 見底（警示 1B）** 則由 Buyer 追貨補池，切忌盲目推高店舖 Safety。
3. **第三步｜按毛利 × 周轉決定收放**：高 GP 慢流（DOS ≥ 90 日）不可靠高 Safety 掩蓋預測偏差，應收緊至 **Min Display（3 件）**；若遇店舖前線實測確需調整，可經「店舖自行申請 Safety 調整機制」提交實測由 RP 覆核。
        """
    )

    st_module.dataframe(
        build_safety_decision_guide_df(),
        width="stretch",
        hide_index=True,
    )


def _resolve_any(avail: set[str], *candidates: str) -> str | None:
    for c in candidates:
        r = _resolve_column_name(c, avail)
        if r is not None:
            return r
    return None


def _safe_ratio(num: float, den: float) -> float:
    if den is None or not np.isfinite(den) or den <= 0.0:
        return np.nan
    if num is None or not np.isfinite(num):
        return np.nan
    return float(num) / float(den)


def _clean_text_series(df: pd.DataFrame, col_name: str | None, fallback: str = "") -> pd.Series:
    if col_name is None or col_name not in df.columns:
        return pd.Series(fallback, index=df.index, dtype="object")
    s = df[col_name].fillna("").astype(str).str.strip()
    return s.where((s != "") & (s.str.lower() != "nan"), fallback)


def _compute_role_and_alerts(
    sku_agg: pd.DataFrame,
    *,
    target_gmroi: float,
    low_gp_threshold: float,
    high_gp_threshold: float,
    fast_mover_monthly_per_shop: float,
    slow_mover_dos: float,
    oos_rate_threshold: float,
    d001_min_share: float,
    min_display_qty: int,
    has_d001_col: bool,
) -> pd.DataFrame:
    """為 SKU 級彙總表計算商品定位、目標 DOS 上限與 4 大風險警示。"""
    n = len(sku_agg)
    est_gp_pct = sku_agg["__est_gp_pct__"].to_numpy(dtype="float64")
    unit_cost = sku_agg["__unit_cost__"].to_numpy(dtype="float64")
    unit_price = sku_agg["__unit_price__"].to_numpy(dtype="float64")
    is_new = sku_agg["__is_new__"].to_numpy(dtype=bool)
    period_sold = sku_agg["__sq_period__"].to_numpy(dtype="float64")
    sold_p90d = sku_agg["__sq_p90d__"].to_numpy(dtype="float64")
    monthly_per_shop = sku_agg["__monthly_per_shop__"].to_numpy(dtype="float64")
    full_dos = sku_agg["__full_dos__"].to_numpy(dtype="float64")
    daily_qty = sku_agg["__daily_qty__"].to_numpy(dtype="float64")
    cm_full_val = sku_agg["__cm_full_val__"].to_numpy(dtype="float64")
    cm_full_qty = sku_agg["__cm_full_qty__"].to_numpy(dtype="float64")
    cm_shop_qty = sku_agg["__sh_q_cm__"].to_numpy(dtype="float64")
    cm_d001_qty = sku_agg["__d001_q_cm__"].to_numpy(dtype="float64")
    rf_shops = sku_agg["__is_rf__"].to_numpy(dtype="int64")
    rf_oos_shops = sku_agg["__rf_oos_shops__"].to_numpy(dtype="int64")
    polar_mismatch = sku_agg["__polar_mismatch__"].to_numpy(dtype=bool)
    excess_cost_4 = sku_agg["__excess_cost_4__"].to_numpy(dtype="float64")
    is_wh_sku = sku_agg["__is_wh__"].to_numpy(dtype=bool)
    cur_safety_sum = sku_agg["__cur_safety_sum__"].to_numpy(dtype="float64")
    rec_safety_sum = sku_agg["__rec_safety_sum__"].to_numpy(dtype="float64")
    rf_avg_cur_safety = sku_agg["__rf_avg_cur_safety__"].to_numpy(dtype="float64")

    # 目標全線 DOS 上限
    target_dos_cap = np.full(n, np.nan, dtype="float64")
    valid_gp_pos = np.isfinite(est_gp_pct) & (est_gp_pct > 0.0) & (est_gp_pct < 0.99)
    target_dos_cap[valid_gp_pos] = (
        365.0 * est_gp_pct[valid_gp_pos]
        / ((1.0 - est_gp_pct[valid_gp_pos]) * max(float(target_gmroi), 0.1))
    )
    zero_or_neg_gp = np.isfinite(est_gp_pct) & (est_gp_pct <= 0.0)
    target_dos_cap[zero_or_neg_gp] = 0.0

    # 商品定位（絕對門檻，100% 批次不變）
    roles = np.empty(n, dtype="object")
    has_sales = (period_sold > 0.0) | (sold_p90d > 0.0)
    is_fast = (monthly_per_shop >= fast_mover_monthly_per_shop) | (
        np.isfinite(full_dos) & (full_dos <= 45.0) & has_sales
    )
    is_slow = (monthly_per_shop < fast_mover_monthly_per_shop) | (
        np.isfinite(full_dos) & (full_dos >= slow_mover_dos)
    )

    for i in range(n):
        if is_new[i]:
            roles[i] = "新品觀察（≤90日）"
        elif not np.isfinite(est_gp_pct[i]):
            roles[i] = "未能推算 GP（缺成本）"
        elif not has_sales[i]:
            roles[i] = "零銷量／滯銷待清"
        elif est_gp_pct[i] <= low_gp_threshold:
            roles[i] = "低 GP 快流（引流引擎）" if is_fast[i] else "低 GP 慢流（高風險）"
        elif est_gp_pct[i] >= high_gp_threshold:
            roles[i] = "高 GP 慢流（防積壓）" if is_slow[i] else "高 GP 主力（利潤引擎）"
        else:
            roles[i] = "中 GP 常銷主力"

    # RF 缺貨率與 D001 緩衝池佔比
    rf_oos_rate = np.where(rf_shops > 0, rf_oos_shops / np.maximum(rf_shops, 1), 0.0)
    d001_share = np.where(cm_full_qty > 0.0, cm_d001_qty / np.maximum(cm_full_qty, 1.0), np.nan)

    # 4 大風險警示
    alert_1a = np.zeros(n, dtype=bool)
    alert_1b = np.zeros(n, dtype=bool)
    alert_2 = np.zeros(n, dtype=bool)
    alert_3 = np.zeros(n, dtype=bool)
    alert_4 = np.zeros(n, dtype=bool)

    impact_1 = np.zeros(n, dtype="float64")
    impact_2 = np.zeros(n, dtype="float64")
    impact_3 = np.zeros(n, dtype="float64")
    impact_4 = np.zeros(n, dtype="float64")

    alert_count = np.zeros(n, dtype="int32")
    alert_detail = np.full(n, "", dtype="object")
    owner_dept = np.full(n, "正常監察", dtype="object")
    action_rec = np.full(n, "維持現有補貨及 Safety", dtype="object")

    for i in range(n):
        tags: list[str] = []
        owners: set[str] = set()
        actions: list[str] = []

        # 警示 1：快流／核心缺貨（1A D001有貨 vs 1B D001見底）
        fast_or_core = roles[i] in ("低 GP 快流（引流引擎）", "高 GP 主力（利潤引擎）") or (
            monthly_per_shop[i] >= fast_mover_monthly_per_shop
        )
        if fast_or_core and rf_shops[i] > 0 and rf_oos_rate[i] >= oos_rate_threshold:
            px = unit_price[i] if np.isfinite(unit_price[i]) else (unit_cost[i] if np.isfinite(unit_cost[i]) else 0.0)
            impact_1[i] = max(0.0, rf_oos_shops[i] * max(monthly_per_shop[i], 0.5) * px)
            if cm_d001_qty[i] > 0.0:
                alert_1a[i] = True
                tags.append("警示1A：快流缺貨(D001有貨-RP補派)")
                owners.add("RP Team")
                actions.append("調高急需店 Safety 並由 D001 動態補派")
            else:
                alert_1b[i] = True
                tags.append("警示1B：快流缺貨(D001見底-Buyer追貨)")
                owners.add("Buyer")
                actions.append("追貨／提前 PO 補回 D001 緩衝池")

        # 警示 2：低 GP 貨品 DOS 超出目標上限
        if np.isfinite(est_gp_pct[i]) and est_gp_pct[i] <= low_gp_threshold:
            over_cap = (
                (np.isfinite(full_dos[i]) and np.isfinite(target_dos_cap[i]) and full_dos[i] > target_dos_cap[i])
                or (est_gp_pct[i] <= 0.0 and cm_full_qty[i] > 0.0)
            )
            if over_cap:
                alert_2[i] = True
                tags.append("警示2：低GP超DOS上限")
                owners.add("Buyer")
                owners.add("RP Team")
                actions.append("煞停 PO 並以 GMROI 上限封頂店舖 Safety")
                if np.isfinite(unit_cost[i]) and np.isfinite(target_dos_cap[i]):
                    allow_cost = max(0.0, daily_qty[i] * target_dos_cap[i] * unit_cost[i])
                    impact_2[i] = max(0.0, cm_full_val[i] - allow_cost)
                else:
                    impact_2[i] = max(0.0, cm_full_val[i])

        # 警示 3：高 GP 慢流「高 Safety ＋ 低周轉」
        if np.isfinite(est_gp_pct[i]) and est_gp_pct[i] >= high_gp_threshold:
            is_slow_or_zero = (
                (np.isfinite(full_dos[i]) and full_dos[i] >= slow_mover_dos)
                or ((not has_sales[i]) and cm_shop_qty[i] > 0.0)
            )
            high_safety = (cur_safety_sum[i] > rec_safety_sum[i]) or (rf_avg_cur_safety[i] > float(min_display_qty))
            if is_slow_or_zero and high_safety:
                alert_3[i] = True
                tags.append("警示3：高GP慢流高Safety低周轉")
                owners.add("RP Team")
                owners.add("Buyer")
                actions.append("調低 Safety 至 Min Display 並檢討促銷／跨店調撥")
                if np.isfinite(unit_cost[i]):
                    diff_units = max(0.0, cur_safety_sum[i] - rec_safety_sum[i])
                    if diff_units <= 0.0 and rf_shops[i] > 0:
                        diff_units = max(0.0, cur_safety_sum[i] - rf_shops[i] * float(min_display_qty))
                    impact_3[i] = diff_units * unit_cost[i]

        # 警示 4：店舖積壓但 D001 見底（只計 Warehouse 供貨）
        if (
            has_d001_col
            and is_wh_sku[i]
            and cm_full_qty[i] > 0.0
            and np.isfinite(d001_share[i])
            and d001_share[i] < d001_min_share
            and polar_mismatch[i]
        ):
            alert_4[i] = True
            tags.append("警示4：店舖積壓但D001見底")
            owners.add("RP Team")
            actions.append("停止平均首派、保留 D001 池並對積壓店跨店調撥／回倉")
            impact_4[i] = max(0.0, excess_cost_4[i])

        cnt = len(tags)
        alert_count[i] = cnt
        if cnt > 0:
            alert_detail[i] = "；".join(tags)
            if "Buyer" in owners and "RP Team" in owners:
                owner_dept[i] = "RP＋Buyer"
            elif "Buyer" in owners:
                owner_dept[i] = "Buyer"
            elif "RP Team" in owners:
                owner_dept[i] = "RP Team"
            action_rec[i] = "；".join(dict.fromkeys(actions))

    total_impact = impact_1 + impact_2 + impact_3 + impact_4

    out = sku_agg.copy()
    out["商品定位"] = roles
    out["目標全線 DOS 上限"] = np.round(target_dos_cap, 1)
    out["RF 缺貨率"] = np.where(rf_shops > 0, rf_oos_rate, np.nan)
    out["D001 緩衝池佔比"] = d001_share
    out["警示1A_D001有貨缺貨"] = alert_1a
    out["警示1B_D001見底缺貨"] = alert_1b
    out["警示2_低GP超DOS"] = alert_2
    out["警示3_高GP慢流高Safety"] = alert_3
    out["警示4_店堆倉空"] = alert_4
    out["觸發警示數"] = alert_count
    out["風險警示明細"] = alert_detail
    out["主要負責部門"] = owner_dept
    out["建議行動（四選一）"] = action_rec
    out["綜合影響金額 (HK$)"] = np.round(total_impact, 0)
    return out


def _build_group_table(
    sku_df: pd.DataFrame,
    group_cols: list[str],
    *,
    sort_by_impact: bool = True,
    order_map: dict[str, int] | None = None,
) -> pd.DataFrame:
    """按指定維度以加權口徑彙總 Blended GP%、全線 GMROI、紅燈數與資金釋放。"""
    if sku_df.empty:
        return pd.DataFrame()

    total_sales = float(sku_df["年化 Net Sales"].fillna(0.0).sum())
    has_any_gp = sku_df["年化估算 GP"].notna().any()
    total_gp = float(sku_df["年化估算 GP"].fillna(0.0).sum()) if has_any_gp else np.nan
    total_avg_stock = float(sku_df["平均全線庫存成本 (含D001)"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    for key, g in sku_df.groupby(group_cols, dropna=False, sort=False):
        if not isinstance(key, tuple):
            key = (key,)
        row: dict[str, Any] = {col: val for col, val in zip(group_cols, key)}
        ann_s = float(g["年化 Net Sales"].fillna(0.0).sum())
        has_g = g["年化估算 GP"].notna().any()
        ann_g = float(g["年化估算 GP"].fillna(0.0).sum()) if has_g else np.nan
        avg_full = float(g["平均全線庫存成本 (含D001)"].fillna(0.0).sum())
        avg_shop = float(g["平均店舖庫存成本"].fillna(0.0).sum())
        cm_full = float(g["現有全線庫存成本 (CM)"].fillna(0.0).sum())

        row["SKU 數"] = int(len(g))
        row["紅燈 SKU 數"] = int((g["觸發警示數"] > 0).sum())
        row["警示 1A/1B (快流缺貨)"] = int((g["警示1A_D001有貨缺貨"] | g["警示1B_D001見底缺貨"]).sum())
        row["警示 2 (低GP超DOS)"] = int(g["警示2_低GP超DOS"].sum())
        row["警示 3 (高GP慢流高Safety)"] = int(g["警示3_高GP慢流高Safety"].sum())
        row["警示 4 (店舖積壓倉見底)"] = int(g["警示4_店堆倉空"].sum())
        row["年化 Net Sales"] = round(ann_s, 0)
        row["綜合毛利率 (Blended GP%)"] = _safe_ratio(ann_g, ann_s) if has_g else np.nan
        row["全線估算 GMROI (含D001)"] = round(_safe_ratio(ann_g, avg_full), 2) if (has_g and avg_full > 0) else np.nan
        row["店舖估算 GMROI (對照)"] = round(_safe_ratio(ann_g, avg_shop), 2) if (has_g and avg_shop > 0) else np.nan
        row["現有全線庫存成本 (CM)"] = round(cm_full, 0)
        row["全線現時 Safety 合計"] = int(g["全線現時 Safety 合計"].sum())
        row["全線最終建議 Safety 合計"] = int(g["全線最終建議 Safety 合計"].sum())
        row["Safety 淨調整 (件)"] = int(g["Safety 淨調整 (件)"].sum())
        row["GMROI 封頂節省 (件)"] = int(g["GMROI 封頂節省 (件)"].sum())
        row["預估調整資金 (HK$)"] = round(float(g["預估調整資金 (HK$)"].fillna(0.0).sum()), 0)
        row["綜合影響金額 (HK$)"] = round(float(g["綜合影響金額 (HK$)"].fillna(0.0).sum()), 0)
        rows.append(row)

    out = pd.DataFrame(rows)
    if order_map and len(group_cols) == 1:
        col0 = group_cols[0]
        out["__ord__"] = out[col0].map(lambda x: order_map.get(x, 99))
        out = out.sort_values(["__ord__", "綜合影響金額 (HK$)"], ascending=[True, False], kind="mergesort").drop(columns=["__ord__"])
    elif sort_by_impact:
        out = out.sort_values(["綜合影響金額 (HK$)", "年化 Net Sales"], ascending=[False, False], kind="mergesort")
    out = out.reset_index(drop=True)

    # 總計列
    tot: dict[str, Any] = {group_cols[0]: "總計"}
    for extra in group_cols[1:]:
        tot[extra] = ""
    tot.update({
        "SKU 數": int(out["SKU 數"].sum()),
        "紅燈 SKU 數": int(out["紅燈 SKU 數"].sum()),
        "警示 1A/1B (快流缺貨)": int(out["警示 1A/1B (快流缺貨)"].sum()),
        "警示 2 (低GP超DOS)": int(out["警示 2 (低GP超DOS)"].sum()),
        "警示 3 (高GP慢流高Safety)": int(out["警示 3 (高GP慢流高Safety)"].sum()),
        "警示 4 (店舖積壓倉見底)": int(out["警示 4 (店舖積壓倉見底)"].sum()),
        "年化 Net Sales": round(total_sales, 0),
        "綜合毛利率 (Blended GP%)": _safe_ratio(total_gp, total_sales) if has_any_gp else np.nan,
        "全線估算 GMROI (含D001)": round(_safe_ratio(total_gp, total_avg_stock), 2) if (has_any_gp and total_avg_stock > 0) else np.nan,
        "店舖估算 GMROI (對照)": round(
            _safe_ratio(total_gp, float(sku_df["平均店舖庫存成本"].fillna(0.0).sum())), 2
        ) if has_any_gp else np.nan,
        "現有全線庫存成本 (CM)": round(float(sku_df["現有全線庫存成本 (CM)"].fillna(0.0).sum()), 0),
        "全線現時 Safety 合計": int(out["全線現時 Safety 合計"].sum()),
        "全線最終建議 Safety 合計": int(out["全線最終建議 Safety 合計"].sum()),
        "Safety 淨調整 (件)": int(out["Safety 淨調整 (件)"].sum()),
        "GMROI 封頂節省 (件)": int(out["GMROI 封頂節省 (件)"].sum()),
        "預估調整資金 (HK$)": round(float(out["預估調整資金 (HK$)"].sum()), 0),
        "綜合影響金額 (HK$)": round(float(out["綜合影響金額 (HK$)"].sum()), 0),
    })
    return pd.concat([out, pd.DataFrame([tot])], ignore_index=True)


def transform_gmroi_safety(
    df: pd.DataFrame,
    *,
    progress_callback=None,
    shop_natures: list[str] | None = None,
    data_date: datetime.date | None = None,
    target_gmroi: float = 2.5,
    enable_gmroi_cap: bool = True,
    store_dos_share: float = 0.25,
    store_cap_min_days: float = 4.0,
    low_gp_threshold: float = 0.20,
    high_gp_threshold: float = 0.40,
    fast_mover_monthly_per_shop: float = 3.0,
    slow_mover_dos: float = 90.0,
    oos_rate_threshold: float = 0.15,
    d001_min_share: float = 0.15,
    tighten_high_gp_slow: bool = False,
    min_display_qty: int = 3,
    top_red_flags_n: int = 30,
    # 基礎 Safety Stock Review 參數
    safety_mode: str = "allow_both",
    safety_basis: str = "turnday",
    safety_days: dict[str, int] | None = None,
    service_level: float = 95.0,
    demand_momentum: bool = False,
    deadband_units: int = 1,
    max_drop_pct: float | None = 0.60,
) -> tuple[dict[str, Any], list[str]]:
    """執行 GMROI 監察 × SKU × Shop Safety Stock Review 分析。"""

    def _prog(p: float, msg: str):
        if progress_callback:
            progress_callback(p, msg)

    warnings: list[str] = []
    _prog(0.05, "清理來源資料並檢核必要欄位...")

    work = _clean_dataframe(df)
    work = _standardize_safety_column(work)
    avail = set(work.columns)

    sku_col = _resolve_column_name("SKU", avail)
    if sku_col is None:
        raise ValueError("來源檔案缺少必要欄位「SKU」，無法執行 GMROI Safety Review。")

    nature_col = _resolve_column_name("Shop Nature", avail)
    if shop_natures and nature_col is not None:
        allowed = {str(x).strip() for x in shop_natures}
        all_3 = {"Tourist", "Mix", "Non Tourist"}
        if allowed != all_3:
            warnings.append(
                "已套用 Shop Nature 篩選，全線估算 GMROI、全線 DOS 及 D001 緩衝池佔比僅反映所選 Nature，建議全選全部 Nature 以免分母失真。"
            )
        work = work[work[nature_col].fillna("").astype(str).str.strip().isin(allowed)].copy()
        if work.empty:
            raise ValueError("套用所選 Shop Nature 篩選後沒有任何資料列，請調整篩選條件。")

    sku_series = _cached_safe_sku_series(work[sku_col])
    blank_sku_cnt = int((sku_series == "").sum())
    if blank_sku_cnt > 0:
        warnings.append(f"來源檔有 {blank_sku_cnt:,} 列 SKU 空白，已略過不計入分析。")
        work = work[sku_series != ""].copy()
        sku_series = sku_series[sku_series != ""]

    if work.empty:
        raise ValueError("清理後沒有有效的 SKU 資料列，無法執行分析。")

    work = work.copy()
    work["SKU"] = sku_series.values
    work["__sku__"] = sku_series.values

    # 確保基礎 Safety 所需欄位存在
    if _resolve_column_name("Shop Stock Status", set(work.columns)) is None:
        work["Shop Stock Status"] = ""
        warnings.append("來源檔缺少「Shop Stock Status」欄，已按空白處理（不影響周轉天數法計算）。")
    if "Adj. Safety Stock" not in work.columns:
        work["Adj. Safety Stock"] = 0
        warnings.append("來源檔缺少「Adj. Safety Stock」欄，現時 Safety 按 0 件處理。")

    # 日期與時間視窗
    ref_date = _normalize_ref_date(data_date) if data_date is not None else (
        datetime.date.today() - datetime.timedelta(days=1)
    )
    window_info = _shop_simplify_net_sales_window(ref_date)
    window_days = max(int(window_info["total_days"]), 1)
    mtd_days = max(int(window_info["mtd_days"]), 1)
    month_total_days = calendar.monthrange(ref_date.year, ref_date.month)[1]
    window_label = str(window_info["label"])
    ann_factor = 365.0 / float(window_days)

    # 參數正規化
    target_gmroi = max(0.5, float(target_gmroi))
    store_dos_share = min(max(float(store_dos_share), 0.10), 0.80)
    store_cap_min_days = max(1.0, float(store_cap_min_days))
    low_gp_threshold = min(max(float(low_gp_threshold), 0.01), 0.60)
    high_gp_threshold = min(max(float(high_gp_threshold), low_gp_threshold + 0.05), 0.90)
    fast_mover_monthly_per_shop = max(0.5, float(fast_mover_monthly_per_shop))
    slow_mover_dos = max(30.0, float(slow_mover_dos))
    oos_rate_threshold = min(max(float(oos_rate_threshold), 0.01), 1.0)
    d001_min_share = min(max(float(d001_min_share), 0.01), 0.80)
    min_display_qty = max(3, int(min_display_qty))
    top_red_flags_n = max(5, int(top_red_flags_n))

    avail = set(work.columns)
    brand_col = _resolve_column_name("Brand", avail)
    buyer_col = _resolve_column_name("Buyer", avail)
    sst_col = _resolve_column_name("Adj. SST", avail)
    mch1_col = _resolve_column_name("Adj. MCH1", avail)
    mch2_col = _resolve_column_name("MCH2", avail)
    status_col = _resolve_column_name("Item Status", avail)
    launch_col = _resolve_column_name("Launch Date", avail)
    rp_col = _resolve_column_name("RP Type", avail)
    site_col = _resolve_column_name("Site Code", avail)
    om_col = _resolve_column_name("OM", avail)
    supply_col = _resolve_column_name("Supply Source", avail)
    item_shop_col = _resolve_column_name("Item_Shop", avail)
    sku_desc_col = _resolve_column_name("SKU Desc", avail)

    ns_m2_col = _resolve_column_name("Net Sales (M-2)", avail)
    ns_m1_col = _resolve_column_name("Net Sales (M-1)", avail)
    ns_cm_col = _resolve_column_name("Net Sales (CM - MTD)", avail)
    net_sales_complete = all(c is not None for c in (ns_m2_col, ns_m1_col, ns_cm_col))
    if not net_sales_complete:
        warnings.append(
            "來源檔缺少部分 Net Sales 欄（M-2／M-1／CM - MTD），將以現有 Net Sales 欄位合計；若全缺則無法推算 GP% 與 GMROI 封頂。"
        )

    sq_m2_col = _resolve_column_name("Sold Qty (M-2)", avail)
    sq_m1_col = _resolve_column_name("Sold Qty (M-1)", avail)
    sq_cm_col = _resolve_column_name("Sold Qty (CM - MTD)", avail)
    sq_p90d_col = _resolve_column_name("Sold Qty (P90D)", avail)
    monthly_sold_complete = all(c is not None for c in (sq_m2_col, sq_m1_col, sq_cm_col))

    sh_q_llm_col = _resolve_any(avail, "Shop Stock Qty (LLM)", "Shop Stock Qty (M-2)")
    sh_q_lm_col = _resolve_any(avail, "Shop Stock Qty (LM)", "Shop Stock Qty (M-1)")
    sh_q_cm_col = _resolve_column_name("Shop Stock Qty (CM)", avail)

    sh_v_llm_col = _resolve_any(avail, "Shop Stock Value (LLM)", "Shop Stock Value (M-2)")
    sh_v_lm_col = _resolve_any(avail, "Shop Stock Value (LM)", "Shop Stock Value (M-1)")
    sh_v_cm_col = _resolve_column_name("Shop Stock Value (CM)", avail)

    d001_q_llm_col = _resolve_any(avail, "D001 Stock Qty (LLM)", "D001 Stock Qty (M-2)")
    d001_q_lm_col = _resolve_any(avail, "D001 Stock Qty (LM)", "D001 Stock Qty (M-1)")
    d001_q_cm_col = _resolve_any(avail, "D001 Stock Qty (CM)", "D001 Net Stock Qty (CM)")

    has_any_stock_value = any(c is not None for c in (sh_v_cm_col, sh_v_lm_col, sh_v_llm_col))
    if not has_any_stock_value:
        warnings.append(
            "來源檔缺少「Shop Stock Value (CM)／(LM)／(LLM)」金額欄，無法反推單位成本、估算 GP% 與套用 GMROI 封頂（仍可輸出基礎 Safety 建議與警示 1、4）。"
        )
    has_d001_col = d001_q_cm_col is not None
    if not has_d001_col:
        warnings.append("來源檔缺少 D001 倉庫存貨欄（D001 Stock Qty (CM) / D001 Net Stock Qty (CM)），全線 GMROI 將等同店舖口徑且不觸發警示 4。")

    # 若缺 Shop Monthly Sold Qty (P90D) 則由 Sold Qty (P90D) 推算
    if "Shop Monthly Sold Qty (P90D)" not in work.columns:
        if sq_p90d_col is not None:
            work["Shop Monthly Sold Qty (P90D)"] = _safe_numeric(work[sq_p90d_col]) / 3.0
        else:
            work["Shop Monthly Sold Qty (P90D)"] = 0.0

    # 確保 Site Code、Shop Name、SKU Desc 齊備
    work["Site Code"] = _clean_text_series(work, site_col, "")
    work["OM"] = _clean_text_series(work, om_col, "")
    work["Shop Nature"] = _clean_text_series(work, nature_col, "")
    work["Brand"] = _clean_text_series(work, brand_col, "")
    work["Buyer"] = _clean_text_series(work, buyer_col, "")
    work["RP Type"] = _clean_text_series(work, rp_col, "")
    if sku_desc_col is not None:
        work["SKU Desc"] = _clean_text_series(work, sku_desc_col, "")
    elif item_shop_col is not None:
        first_item = work.groupby("__sku__", sort=False)[item_shop_col].first()
        first_site = work.groupby("__sku__", sort=False)["Site Code"].first()
        desc_map = {
            k: _extract_sku_desc(first_item.get(k, ""), first_site.get(k, ""))
            for k in first_item.index
        }
        work["SKU Desc"] = work["__sku__"].map(desc_map).fillna("")
    else:
        work["SKU Desc"] = ""

    if "Shop Name" not in work.columns:
        if item_shop_col is not None:
            work["Shop Name"] = _cached_shop_names(work[item_shop_col], work["Site Code"])
        else:
            work["Shop Name"] = ""

    _prog(0.22, "按 SKU 彙總銷售、反推成本、估算 GP% 與 D001 緩衝池...")

    def _num(col_name: str | None) -> pd.Series:
        if col_name is None:
            return pd.Series(0.0, index=work.index, dtype="float64")
        return _safe_numeric(work[col_name])

    work["__ns_m2__"] = _num(ns_m2_col)
    work["__ns_m1__"] = _num(ns_m1_col)
    work["__ns_cm__"] = _num(ns_cm_col)
    work["__ns_period__"] = work["__ns_m2__"] + work["__ns_m1__"] + work["__ns_cm__"]

    work["__sq_m2__"] = _num(sq_m2_col)
    work["__sq_m1__"] = _num(sq_m1_col)
    work["__sq_cm__"] = _num(sq_cm_col)
    work["__sq_p90d__"] = _num(sq_p90d_col)
    work["__sq_period__"] = (
        work["__sq_m2__"] + work["__sq_m1__"] + work["__sq_cm__"]
        if monthly_sold_complete
        else work["__sq_p90d__"]
    )

    work["__sh_q_llm__"] = _num(sh_q_llm_col).clip(lower=0.0)
    work["__sh_q_lm__"] = _num(sh_q_lm_col).clip(lower=0.0)
    work["__sh_q_cm__"] = _num(sh_q_cm_col).clip(lower=0.0)

    work["__sh_v_llm__"] = _num(sh_v_llm_col).clip(lower=0.0)
    work["__sh_v_lm__"] = _num(sh_v_lm_col).clip(lower=0.0)
    work["__sh_v_cm__"] = _num(sh_v_cm_col).clip(lower=0.0)

    work["__d001_q_llm__"] = _num(d001_q_llm_col).clip(lower=0.0)
    work["__d001_q_lm__"] = _num(d001_q_lm_col).clip(lower=0.0)
    work["__d001_q_cm__"] = _num(d001_q_cm_col).clip(lower=0.0)

    work["__sst__"] = _clean_text_series(work, sst_col, "(空白)")
    work["__mch1__"] = _clean_text_series(work, mch1_col, "(空白)")
    work["__mch2__"] = _clean_text_series(work, mch2_col, "(空白)") if mch2_col is not None else work["__mch1__"]
    work["__status__"] = _clean_text_series(work, status_col, "")
    work["__launch__"] = work[launch_col] if launch_col is not None else pd.NaT

    rp_upper = work["RP Type"].str.upper()
    is_rf_row = rp_upper == "RF"
    # 若完全無 RP Type 值，按可補貨處理
    if (rp_upper == "").all():
        is_rf_row = pd.Series(True, index=work.index)
    status_clean = work["Shop Stock Status"].fillna("").astype(str).str.strip()
    is_oos_row = (work["__sh_q_cm__"] <= 0.0) | (status_clean == "OOS (0 Stock)")

    work["__is_rf__"] = is_rf_row.astype("int32")
    work["__rf_oos__"] = (is_rf_row & is_oos_row).astype("int32")
    work["__has_stock_90d__"] = (
        (work["__sh_q_llm__"] > 0) | (work["__sh_q_lm__"] > 0) | (work["__sh_q_cm__"] > 0)
    ).astype("int32")
    work["__has_stock_cm__"] = (work["__sh_q_cm__"] > 0).astype("int32")

    if supply_col is not None:
        sup_low = work[supply_col].fillna("").astype(str).str.strip().str.lower()
        work["__is_wh__"] = sup_low.str.contains("warehouse", regex=False) | (sup_low == "wh")
    else:
        work["__is_wh__"] = True

    # 單店周轉天數與兩極錯配旗標（缺貨 RF 店 vs 高 DOS 積壓店）
    shop_monthly_s = _safe_numeric(work["Shop Monthly Sold Qty (P90D)"]).clip(lower=0.0)
    shop_daily_s = shop_monthly_s / 30.5
    shop_dos = np.where(shop_daily_s > 0.0, work["__sh_q_cm__"].to_numpy() / shop_daily_s, np.where(work["__sh_q_cm__"].to_numpy() > 0.0, 999.0, 0.0))
    cur_safety_arr = _safe_numeric(work["Adj. Safety Stock"]).clip(lower=0.0).to_numpy()
    work["__shop_dos__"] = shop_dos
    work["__rf_need_polar__"] = (is_rf_row.to_numpy() & ((work["__sh_q_cm__"].to_numpy() <= 0.0) | (shop_dos < 7.0))).astype("int32")
    is_over_polar = (work["__sh_q_cm__"].to_numpy() > 0.0) & (
        (shop_dos > 45.0)
        | ((work["__sq_p90d__"].to_numpy() <= 0.0) & (work["__sh_q_cm__"].to_numpy() >= 2.0))
        | ((cur_safety_arr > 0.0) & (work["__sh_q_cm__"].to_numpy() >= np.maximum(cur_safety_arr * 2.0, 4.0)))
    )
    work["__over_polar__"] = is_over_polar.astype("int32")
    work["__over_polar_excess_val__"] = np.where(
        is_over_polar & (work["__sh_q_cm__"].to_numpy() > 0.0),
        work["__sh_v_cm__"].to_numpy() * np.maximum(0.0, work["__sh_q_cm__"].to_numpy() - cur_safety_arr) / np.maximum(work["__sh_q_cm__"].to_numpy(), 1.0),
        0.0,
    )
    work["__cur_safety_rf__"] = np.where(is_rf_row.to_numpy(), cur_safety_arr, 0.0)

    agg_dict: dict[str, Any] = {
        "Brand": "first",
        "SKU Desc": "first",
        "Buyer": "first",
        "__sst__": "first",
        "__mch1__": "first",
        "__mch2__": "first",
        "__status__": "first",
        "__launch__": "first",
        "__ns_period__": "sum",
        "__sq_m2__": "sum",
        "__sq_m1__": "sum",
        "__sq_cm__": "sum",
        "__sq_p90d__": "sum",
        "__sq_period__": "sum",
        "__sh_q_llm__": "sum",
        "__sh_q_lm__": "sum",
        "__sh_q_cm__": "sum",
        "__sh_v_llm__": "sum",
        "__sh_v_lm__": "sum",
        "__sh_v_cm__": "sum",
        # D001 倉庫存貨為 SKU 級數值（重複出現在各店列），必須取 max！
        "__d001_q_llm__": "max",
        "__d001_q_lm__": "max",
        "__d001_q_cm__": "max",
        "__is_rf__": "sum",
        "__rf_oos__": "sum",
        "__has_stock_90d__": "sum",
        "__has_stock_cm__": "sum",
        "__is_wh__": "max",
        "__rf_need_polar__": "sum",
        "__over_polar__": "sum",
        "__over_polar_excess_val__": "sum",
        "__cur_safety_rf__": "sum",
        "Site Code": "nunique",
    }

    sku_agg = work.groupby("__sku__", sort=False).agg(agg_dict).reset_index()

    # 反推單位成本（CM → LM → LLM）
    def _unit_cost(val_s: pd.Series, qty_s: pd.Series) -> np.ndarray:
        v = val_s.to_numpy(dtype="float64")
        q = qty_s.to_numpy(dtype="float64")
        return np.where((q > 0.0) & (v > 0.0), v / np.where(q > 0.0, q, 1.0), np.nan)

    cost_cm = _unit_cost(sku_agg["__sh_v_cm__"], sku_agg["__sh_q_cm__"])
    cost_lm = _unit_cost(sku_agg["__sh_v_lm__"], sku_agg["__sh_q_lm__"])
    cost_llm = _unit_cost(sku_agg["__sh_v_llm__"], sku_agg["__sh_q_llm__"])

    unit_cost = np.where(np.isfinite(cost_cm), cost_cm, np.where(np.isfinite(cost_lm), cost_lm, cost_llm))
    c_for_cm = np.where(np.isfinite(cost_cm), cost_cm, unit_cost)
    c_for_lm = np.where(np.isfinite(cost_lm), cost_lm, unit_cost)
    c_for_llm = np.where(np.isfinite(cost_llm), cost_llm, unit_cost)

    period_net_sales = sku_agg["__ns_period__"].to_numpy(dtype="float64").clip(min=0.0)
    period_sold_qty = sku_agg["__sq_period__"].to_numpy(dtype="float64").clip(min=0.0)
    sold_p90d = sku_agg["__sq_p90d__"].to_numpy(dtype="float64").clip(min=0.0)
    unit_price = np.where(period_sold_qty > 0.0, period_net_sales / np.where(period_sold_qty > 0.0, period_sold_qty, 1.0), np.nan)

    has_net_sales_any = any(c is not None for c in (ns_m2_col, ns_m1_col, ns_cm_col))
    if has_any_stock_value and has_net_sales_any:
        if monthly_sold_complete:
            raw_cogs = (
                sku_agg["__sq_m2__"].to_numpy(dtype="float64") * c_for_llm
                + sku_agg["__sq_m1__"].to_numpy(dtype="float64") * c_for_lm
                + sku_agg["__sq_cm__"].to_numpy(dtype="float64") * c_for_cm
            )
            est_cogs = np.where(period_sold_qty <= 0.0, 0.0, np.clip(raw_cogs, 0.0, None))
        else:
            est_cogs = (period_sold_qty * (float(window_days) / 90.0)) * unit_cost
        est_gp_period = np.where(np.isfinite(unit_cost), period_net_sales - est_cogs, np.nan)
        est_gp_pct = np.where(
            (period_net_sales > 0.0) & np.isfinite(est_gp_period),
            est_gp_period / np.where(period_net_sales > 0.0, period_net_sales, 1.0),
            np.nan,
        )
        ann_est_gp = est_gp_period * ann_factor
    else:
        est_gp_period = np.full(len(sku_agg), np.nan, dtype="float64")
        est_gp_pct = np.full(len(sku_agg), np.nan, dtype="float64")
        ann_est_gp = np.full(len(sku_agg), np.nan, dtype="float64")

    ann_net_sales = period_net_sales * ann_factor

    shop_val_snaps: list[np.ndarray] = []
    d001_val_snaps: list[np.ndarray] = []
    if sh_v_llm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_llm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(np.where(np.isfinite(c_for_llm), sku_agg["__d001_q_llm__"].to_numpy(dtype="float64") * c_for_llm, 0.0))
    if sh_v_lm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_lm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(np.where(np.isfinite(c_for_lm), sku_agg["__d001_q_lm__"].to_numpy(dtype="float64") * c_for_lm, 0.0))
    if sh_v_cm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_cm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(np.where(np.isfinite(c_for_cm), sku_agg["__d001_q_cm__"].to_numpy(dtype="float64") * c_for_cm, 0.0))

    if shop_val_snaps:
        avg_shop_val = np.mean(np.vstack(shop_val_snaps), axis=0)
        avg_d001_val = np.mean(np.vstack(d001_val_snaps), axis=0)
        avg_full_val = avg_shop_val + avg_d001_val
    else:
        avg_shop_val = np.zeros(len(sku_agg), dtype="float64")
        avg_d001_val = np.zeros(len(sku_agg), dtype="float64")
        avg_full_val = np.zeros(len(sku_agg), dtype="float64")

    cm_shop_val = sku_agg["__sh_v_cm__"].to_numpy(dtype="float64")
    cm_d001_val = np.where(np.isfinite(c_for_cm), sku_agg["__d001_q_cm__"].to_numpy(dtype="float64") * c_for_cm, 0.0)
    cm_full_val = cm_shop_val + cm_d001_val
    cm_full_qty = sku_agg["__sh_q_cm__"].to_numpy(dtype="float64") + sku_agg["__d001_q_cm__"].to_numpy(dtype="float64")

    gmroi_full = np.where((avg_full_val > 0.0) & np.isfinite(ann_est_gp), ann_est_gp / np.where(avg_full_val > 0.0, avg_full_val, 1.0), np.nan)
    gmroi_shop = np.where((avg_shop_val > 0.0) & np.isfinite(ann_est_gp), ann_est_gp / np.where(avg_shop_val > 0.0, avg_shop_val, 1.0), np.nan)

    carrying_shops = sku_agg["__has_stock_90d__"].to_numpy(dtype="int64")
    months_in_window = float(window_days) / 30.0 if monthly_sold_complete else 3.0
    monthly_qty_total = period_sold_qty / max(months_in_window, 0.1)
    monthly_per_shop = np.where(carrying_shops > 0, monthly_qty_total / np.maximum(carrying_shops, 1), 0.0)
    daily_qty = period_sold_qty / (float(window_days) if monthly_sold_complete else 90.0)
    full_dos = np.where(daily_qty > 0.0, cm_full_qty / np.where(daily_qty > 0.0, daily_qty, 1.0), np.nan)

    if launch_col is not None:
        parsed_launch = _parse_launch_dates(sku_agg["__launch__"])
        age_days = (pd.Timestamp(ref_date) - parsed_launch).dt.days
        is_new_sku = (age_days.notna() & (age_days >= 0) & (age_days <= 90)).to_numpy(dtype=bool)
    else:
        is_new_sku = np.zeros(len(sku_agg), dtype=bool)

    sku_agg["__unit_cost__"] = unit_cost
    sku_agg["__unit_price__"] = unit_price
    sku_agg["__est_gp_pct__"] = est_gp_pct
    sku_agg["__ann_net_sales__"] = ann_net_sales
    sku_agg["__ann_est_gp__"] = ann_est_gp
    sku_agg["__avg_shop_val__"] = avg_shop_val
    sku_agg["__avg_d001_val__"] = avg_d001_val
    sku_agg["__avg_full_val__"] = avg_full_val
    sku_agg["__cm_full_val__"] = cm_full_val
    sku_agg["__cm_full_qty__"] = cm_full_qty
    sku_agg["__gmroi_full__"] = gmroi_full
    sku_agg["__gmroi_shop__"] = gmroi_shop
    sku_agg["__monthly_per_shop__"] = monthly_per_shop
    sku_agg["__daily_qty__"] = daily_qty
    sku_agg["__full_dos__"] = full_dos
    sku_agg["__is_new__"] = is_new_sku
    sku_agg["__rf_oos_shops__"] = sku_agg["__rf_oos__"]
    sku_agg["__polar_mismatch__"] = (sku_agg["__rf_need_polar__"] > 0) & (sku_agg["__over_polar__"] > 0)
    sku_agg["__excess_cost_4__"] = sku_agg["__over_polar_excess_val__"]

    # 計算目標 DOS 上限以供逐店封頂
    target_dos_cap = np.full(len(sku_agg), np.nan, dtype="float64")
    valid_gp_pos = np.isfinite(est_gp_pct) & (est_gp_pct > 0.0) & (est_gp_pct < 0.99)
    target_dos_cap[valid_gp_pos] = 365.0 * est_gp_pct[valid_gp_pos] / ((1.0 - est_gp_pct[valid_gp_pos]) * target_gmroi)
    target_dos_cap[np.isfinite(est_gp_pct) & (est_gp_pct <= 0.0)] = 0.0
    store_cap_days_sku = np.where(np.isfinite(target_dos_cap), np.maximum(store_cap_min_days, target_dos_cap * store_dos_share), np.nan)

    # 先取得商品定位標籤（用於可選高 GP 慢流收緊）
    sku_agg["__cur_safety_sum__"] = 0.0
    sku_agg["__rec_safety_sum__"] = 0.0
    sku_agg["__rf_avg_cur_safety__"] = 0.0
    pre_role_df = _compute_role_and_alerts(
        sku_agg,
        target_gmroi=target_gmroi,
        low_gp_threshold=low_gp_threshold,
        high_gp_threshold=high_gp_threshold,
        fast_mover_monthly_per_shop=fast_mover_monthly_per_shop,
        slow_mover_dos=slow_mover_dos,
        oos_rate_threshold=oos_rate_threshold,
        d001_min_share=d001_min_share,
        min_display_qty=min_display_qty,
        has_d001_col=has_d001_col,
    )
    sku_role_map = dict(zip(pre_role_df["__sku__"], pre_role_df["商品定位"]))
    sku_cost_map = dict(zip(sku_agg["__sku__"], unit_cost))
    sku_gp_map = dict(zip(sku_agg["__sku__"], est_gp_pct))
    sku_gmroi_map = dict(zip(sku_agg["__sku__"], gmroi_full))
    sku_target_dos_map = dict(zip(sku_agg["__sku__"], target_dos_cap))
    sku_store_cap_map = dict(zip(sku_agg["__sku__"], store_cap_days_sku))

    # ── 2) 呼叫既有 Safety Stock Review 計算引擎 ──────────────────────────
    from modes.safety_review import (
        _SSR_SAFETY_DAYS_DEFAULT,
        _add_combined_recommendation_columns,
        _sold_days_denominator,
    )

    _prog(0.45, "執行基礎 Safety Stock Review 計算並疊加 GMROI DOS 封頂...")
    _days_use = dict(_SSR_SAFETY_DAYS_DEFAULT)
    if safety_days:
        _days_use.update(safety_days)

    # 剔除純內部輔助欄再送入 Safety 引擎，避免污染輸出
    helper_cols = [c for c in work.columns if c.startswith("__")]
    ss_input = work.drop(columns=helper_cols)
    ss_raw = _add_combined_recommendation_columns(
        ss_input,
        rates_overstock=None,
        rates_oos=None,
        mtd_days=mtd_days,
        month_total_days=month_total_days,
        safety_mode=safety_mode,
        ref_date=ref_date,
        safety_basis=safety_basis,
        safety_days=_days_use,
        service_level=service_level,
        demand_momentum=demand_momentum,
        deadband_units=deadband_units,
        max_drop_pct=max_drop_pct,
    )
    _, _sales_p, _ = _hybrid_sales_params(False)
    ss_raw, _sc_warn = _attach_sales_classification_columns(ss_raw, _sales_p)
    if _sc_warn:
        warnings.extend(_sc_warn)

    # 疊加 GMROI DOS 上限封頂
    n_rows = len(ss_raw)
    z_values = _safe_numeric(ss_raw["Adj. Safety Stock"]).astype(int).to_numpy()
    base_rec = _safe_numeric(ss_raw["Recommend Safety Stock"]).astype(int).to_numpy()
    ss_raw["原 Safety 建議 (未封頂)"] = base_rec

    sku_keys = ss_raw["SKU"].values
    row_unit_cost = pd.Series(sku_keys).map(sku_cost_map).to_numpy(dtype="float64")
    row_gp_pct = pd.Series(sku_keys).map(sku_gp_map).to_numpy(dtype="float64")
    row_gmroi = pd.Series(sku_keys).map(sku_gmroi_map).to_numpy(dtype="float64")
    row_target_dos = pd.Series(sku_keys).map(sku_target_dos_map).to_numpy(dtype="float64")
    row_store_cap_days = pd.Series(sku_keys).map(sku_store_cap_map).to_numpy(dtype="float64")
    row_role = pd.Series(sku_keys).map(sku_role_map).fillna("").to_numpy(dtype="object")

    sold_p90d_row = _safe_numeric(ss_raw.get("Sold Qty (P90D)", _safe_default_series(0.0, ss_raw.index))).clip(lower=0.0).to_numpy()
    sold_days_row = _sold_days_denominator(ss_raw, ref_date)
    momentum_row = (
        _safe_numeric(ss_raw["月銷動能係數"]).to_numpy(dtype="float64")
        if "月銷動能係數" in ss_raw.columns
        else np.ones(n_rows, dtype="float64")
    )
    daily_sold_row = (sold_p90d_row * momentum_row) / np.maximum(sold_days_row, 1.0)

    if "Launch Date" in ss_raw.columns:
        _l_dt = _parse_launch_dates(ss_raw["Launch Date"].fillna("").astype(str).str.strip())
        is_new_row = (_l_dt.notna() & (_l_dt >= pd.Timestamp(ref_date) - pd.Timedelta(days=90))).to_numpy(dtype=bool)
    else:
        is_new_row = np.zeros(n_rows, dtype=bool)
    is_nd_row = (ss_raw["RP Type"].fillna("").astype(str).str.strip().str.upper() == "ND").to_numpy(dtype=bool)
    is_p90d_0_row = (ss_raw["Shop Stock Status"].fillna("").astype(str).str.strip() == "Overstock (P90D 0 Sales)").to_numpy(dtype=bool) & ~is_new_row
    has_sold_row = (sold_p90d_row > 0.0) | is_new_row

    valid_cap_row = np.isfinite(row_store_cap_days)
    gmroi_cap_qty = np.full(n_rows, np.nan, dtype="float64")
    raw_cap = np.ceil(daily_sold_row * np.where(valid_cap_row, row_store_cap_days, 0.0))
    cap_active = np.where(has_sold_row, np.maximum(raw_cap, 3.0), 0.0)
    gmroi_cap_qty[valid_cap_row] = cap_active[valid_cap_row]

    final_rec = base_rec.copy()
    cap_status = np.full(n_rows, "否", dtype="object")
    cap_status[~valid_cap_row] = "未能推算 GP"

    min_after_drop = (
        np.ceil(z_values * (1.0 - float(max_drop_pct)) - 1e-9).astype(int)
        if (max_drop_pct is not None and safety_mode != "increase_only")
        else np.zeros(n_rows, dtype=int)
    )

    if enable_gmroi_cap:
        eligible = valid_cap_row & (~is_nd_row) & (~(is_p90d_0_row & (safety_mode != "increase_only")))
        need_cap = eligible & (base_rec > gmroi_cap_qty)
        if need_cap.any():
            cand = gmroi_cap_qty[need_cap].astype(int)
            if safety_mode == "increase_only":
                cand = np.maximum(z_values[need_cap], cand)
            elif max_drop_pct is not None:
                cand = np.where(z_values[need_cap] > 0, np.maximum(cand, min_after_drop[need_cap]), cand)
            reduced = cand < final_rec[need_cap]
            idx_cap = np.flatnonzero(need_cap)[reduced]
            final_rec[idx_cap] = cand[reduced]
            cap_status[idx_cap] = "是（GMROI封頂）"

    if tighten_high_gp_slow:
        shop_dos_row = work["__shop_dos__"].to_numpy(dtype="float64")
        slow_gp_mask = (
            (row_role == "高 GP 慢流（防積壓）")
            & (~is_new_row)
            & (~is_nd_row)
            & ((shop_dos_row >= slow_mover_dos) | (sold_p90d_row <= 0.0))
            & (final_rec > min_display_qty)
        )
        if slow_gp_mask.any():
            cand_s = np.full(int(slow_gp_mask.sum()), min_display_qty, dtype=int)
            if safety_mode == "increase_only":
                cand_s = np.maximum(z_values[slow_gp_mask], cand_s)
            elif max_drop_pct is not None:
                cand_s = np.where(z_values[slow_gp_mask] > 0, np.maximum(cand_s, min_after_drop[slow_gp_mask]), cand_s)
            reduced_s = cand_s < final_rec[slow_gp_mask]
            idx_s = np.flatnonzero(slow_gp_mask)[reduced_s]
            final_rec[idx_s] = cand_s[reduced_s]
            cap_status[idx_s] = "是（高GP慢流收緊）"

    final_delta = final_rec - z_values
    cap_saved = final_rec - base_rec  # <= 0 表示被封頂減少的件數

    ss_raw["Recommend Safety Stock"] = final_rec
    ss_raw["Safety Qty Change"] = final_delta
    ss_raw["Safety Qty Change 分類"] = np.where(final_delta > 0, "增加", np.where(final_delta < 0, "減少", "不變"))

    shop_monthly_arr = _safe_numeric(ss_raw.get("Shop Monthly Sold Qty (P90D)", _safe_default_series(0.0, ss_raw.index))).to_numpy(dtype="float64") * momentum_row
    rec_turnday = np.full(n_rows, np.nan, dtype="float64")
    pos_m = shop_monthly_arr > 0.0
    rec_turnday[pos_m] = final_rec[pos_m] / (shop_monthly_arr[pos_m] / 30.0)
    ss_raw["Recommend Safety Stock Turnday"] = np.round(rec_turnday, 1)

    ss_raw["商品定位"] = row_role
    ss_raw["估算 GP%"] = row_gp_pct
    ss_raw["全線估算 GMROI (含D001)"] = np.round(row_gmroi, 2)
    ss_raw["目標全線 DOS 上限"] = np.round(row_target_dos, 1)
    ss_raw["GMROI 店舖上限天數"] = np.round(row_store_cap_days, 1)
    ss_raw["GMROI 店舖上限 (件)"] = np.where(np.isfinite(gmroi_cap_qty), np.round(gmroi_cap_qty, 0), np.nan)
    ss_raw["GMROI 封頂調整 (件)"] = cap_saved
    ss_raw["是否觸發 GMROI 封頂"] = cap_status
    ss_raw["預估調整資金 (HK$)"] = np.where(
        np.isfinite(row_unit_cost), np.round(final_delta * row_unit_cost, 0), np.nan
    )

    # ── 3) 將最終 Safety 統計回寫 SKU 彙總表並完成 4 大風險警示 ──────────
    _prog(0.68, "產生 4 大風險警示、Buyer 與店舖行動清單...")
    ss_raw["__cur_s__"] = z_values
    ss_raw["__rec_s__"] = final_rec
    ss_raw["__chg_s__"] = final_delta
    ss_raw["__cap_saved__"] = np.maximum(0, -cap_saved)
    ss_raw["__cap_hit__"] = np.isin(cap_status, ("是（GMROI封頂）", "是（高GP慢流收緊）")).astype("int32")
    ss_raw["__fund_chg__"] = np.where(np.isfinite(row_unit_cost), final_delta * row_unit_cost, 0.0)
    ss_raw["__rf_cur_s__"] = np.where(is_rf_row.to_numpy(), z_values, np.nan)

    sku_safety_agg = ss_raw.groupby("SKU", sort=False).agg(
        __cur_safety_sum__=("__cur_s__", "sum"),
        __rec_safety_sum__=("__rec_s__", "sum"),
        __chg_safety_sum__=("__chg_s__", "sum"),
        __cap_saved_sum__=("__cap_saved__", "sum"),
        __cap_hit_cnt__=("__cap_hit__", "sum"),
        __fund_chg_sum__=("__fund_chg__", "sum"),
        __rf_avg_cur_safety__=("__rf_cur_s__", "mean"),
    )
    sku_agg["__cur_safety_sum__"] = sku_agg["__sku__"].map(sku_safety_agg["__cur_safety_sum__"]).fillna(0.0)
    sku_agg["__rec_safety_sum__"] = sku_agg["__sku__"].map(sku_safety_agg["__rec_safety_sum__"]).fillna(0.0)
    sku_agg["__rf_avg_cur_safety__"] = sku_agg["__sku__"].map(sku_safety_agg["__rf_avg_cur_safety__"]).fillna(0.0)

    alerted = _compute_role_and_alerts(
        sku_agg,
        target_gmroi=target_gmroi,
        low_gp_threshold=low_gp_threshold,
        high_gp_threshold=high_gp_threshold,
        fast_mover_monthly_per_shop=fast_mover_monthly_per_shop,
        slow_mover_dos=slow_mover_dos,
        oos_rate_threshold=oos_rate_threshold,
        d001_min_share=d001_min_share,
        min_display_qty=min_display_qty,
        has_d001_col=has_d001_col,
    )

    sku_summary_df = pd.DataFrame({
        "SKU": alerted["__sku__"],
        "Brand": alerted["Brand"],
        "SKU Desc": alerted["SKU Desc"],
        "Buyer": alerted["Buyer"],
        "Adj. SST": alerted["__sst__"],
        "Adj. MCH1": alerted["__mch1__"],
        "MCH2": alerted["__mch2__"],
        "商品定位": alerted["商品定位"],
        "供貨來源": np.where(alerted["__is_wh__"], "Warehouse", "Vendor"),
        "總店舖數": alerted["Site Code"].astype(int),
        "RF 店舖數": alerted["__is_rf__"].astype(int),
        "RF 缺貨店數": alerted["__rf_oos__"].astype(int),
        "RF 缺貨率": alerted["RF 缺貨率"],
        "年化 Net Sales": np.round(alerted["__ann_net_sales__"], 0),
        "反推單位成本": np.round(alerted["__unit_cost__"], 2),
        "估算 GP%": alerted["__est_gp_pct__"],
        "年化估算 GP": np.round(alerted["__ann_est_gp__"], 0),
        "平均店舖庫存成本": np.round(alerted["__avg_shop_val__"], 0),
        "平均D001庫存成本": np.round(alerted["__avg_d001_val__"], 0),
        "平均全線庫存成本 (含D001)": np.round(alerted["__avg_full_val__"], 0),
        "現有全線庫存成本 (CM)": np.round(alerted["__cm_full_val__"], 0),
        "現有店舖庫存 (CM)": alerted["__sh_q_cm__"].round(0).astype(int),
        "現有D001庫存 (CM)": alerted["__d001_q_cm__"].round(0).astype(int),
        "D001 緩衝池佔比": alerted["D001 緩衝池佔比"],
        "全線實際 DOS": np.round(alerted["__full_dos__"], 1),
        "目標全線 DOS 上限": alerted["目標全線 DOS 上限"],
        "全線估算 GMROI (含D001)": np.round(alerted["__gmroi_full__"], 2),
        "店舖估算 GMROI (對照)": np.round(alerted["__gmroi_shop__"], 2),
        "全線現時 Safety 合計": alerted["__cur_safety_sum__"].astype(int),
        "全線最終建議 Safety 合計": alerted["__rec_safety_sum__"].astype(int),
        "Safety 淨調整 (件)": alerted["__sku__"].map(sku_safety_agg["__chg_safety_sum__"]).fillna(0).astype(int),
        "GMROI 封頂節省 (件)": alerted["__sku__"].map(sku_safety_agg["__cap_saved_sum__"]).fillna(0).astype(int),
        "預估調整資金 (HK$)": np.round(alerted["__sku__"].map(sku_safety_agg["__fund_chg_sum__"]).fillna(0.0), 0),
        "觸發警示數": alerted["觸發警示數"].astype(int),
        "風險警示明細": alerted["風險警示明細"],
        "主要負責部門": alerted["主要負責部門"],
        "建議行動（四選一）": alerted["建議行動（四選一）"],
        "綜合影響金額 (HK$)": alerted["綜合影響金額 (HK$)"],
        "警示1A_D001有貨缺貨": alerted["警示1A_D001有貨缺貨"].astype(bool),
        "警示1B_D001見底缺貨": alerted["警示1B_D001見底缺貨"].astype(bool),
        "警示2_低GP超DOS": alerted["警示2_低GP超DOS"].astype(bool),
        "警示3_高GP慢流高Safety": alerted["警示3_高GP慢流高Safety"].astype(bool),
        "警示4_店堆倉空": alerted["警示4_店堆倉空"].astype(bool),
    })

    sku_summary_df = sku_summary_df.sort_values(
        ["觸發警示數", "綜合影響金額 (HK$)", "年化 Net Sales"],
        ascending=[False, False, False],
        kind="mergesort",
    ).reset_index(drop=True)

    # 紅燈異常總覽（全部與 Top N）
    red_flag_all = sku_summary_df[sku_summary_df["觸發警示數"] > 0].copy()
    red_cols = [
        "SKU", "Brand", "SKU Desc", "Buyer", "Adj. MCH1", "MCH2", "商品定位",
        "觸發警示數", "風險警示明細", "主要負責部門", "建議行動（四選一）",
        "綜合影響金額 (HK$)", "估算 GP%", "全線估算 GMROI (含D001)",
        "全線實際 DOS", "目標全線 DOS 上限", "RF 缺貨店數", "RF 缺貨率",
        "現有D001庫存 (CM)", "D001 緩衝池佔比", "Safety 淨調整 (件)",
        "GMROI 封頂節省 (件)", "跟進拍板／完成日",
    ]
    if not red_flag_all.empty:
        red_flag_all["跟進拍板／完成日"] = ""
        red_flag_df = red_flag_all[red_cols].reset_index(drop=True)
    else:
        red_flag_df = pd.DataFrame(columns=red_cols)
    red_flag_top_df = red_flag_df.head(top_red_flags_n).copy()

    # Buyer 與類別彙總
    buyer_summary_df = _build_group_table(sku_summary_df, ["Buyer"], sort_by_impact=True)
    role_order_map = {r: i for i, r in enumerate(GMROI_ROLE_ORDER)}
    role_summary_df = _build_group_table(sku_summary_df, ["商品定位"], sort_by_impact=False, order_map=role_order_map)
    category_summary_df = _build_group_table(sku_summary_df, ["Adj. MCH1", "MCH2"], sort_by_impact=True)

    # Buyer 行動清單（需 Buyer 介入的紅燈 SKU）
    buyer_mask = (
        sku_summary_df["警示1B_D001見底缺貨"]
        | sku_summary_df["警示2_低GP超DOS"]
        | sku_summary_df["警示3_高GP慢流高Safety"]
        | (sku_summary_df["警示4_店堆倉空"] & (sku_summary_df["主要負責部門"] != "RP Team"))
    )
    buyer_sub = sku_summary_df[buyer_mask].copy()
    buyer_action_cols = [
        "Buyer", "Brand", "SKU", "SKU Desc", "Adj. MCH1", "MCH2", "商品定位",
        "風險警示明細", "建議行動（四選一）", "綜合影響金額 (HK$)",
        "估算 GP%", "全線估算 GMROI (含D001)", "全線實際 DOS", "目標全線 DOS 上限",
        "現有D001庫存 (CM)", "現有全線庫存成本 (CM)", "Safety 淨調整 (件)",
        "Buyer 回覆／決定", "預計完成日",
    ]
    if not buyer_sub.empty:
        buyer_sub["Buyer 回覆／決定"] = ""
        buyer_sub["預計完成日"] = ""
        buyer_action_df = buyer_sub.sort_values(
            ["Buyer", "觸發警示數", "綜合影響金額 (HK$)"],
            ascending=[True, False, False],
            kind="mergesort",
        )[buyer_action_cols].reset_index(drop=True)
    else:
        buyer_action_df = pd.DataFrame(columns=buyer_action_cols)

    # 店舖行動清單（嚴格排除成本、GP%、估算毛利與資金欄位，避免外流敏感資訊）
    from modes.issues import _SSR_OM_CONSULT_ADVICE_NOTE, _SSR_OM_CONSULT_SITES

    sku_alert_text_map = dict(zip(sku_summary_df["SKU"], sku_summary_df["風險警示明細"]))
    sku_is_1a_map = dict(zip(sku_summary_df["SKU"], sku_summary_df["警示1A_D001有貨缺貨"]))
    sku_is_4_map = dict(zip(sku_summary_df["SKU"], sku_summary_df["警示4_店堆倉空"]))

    row_is_1a = pd.Series(sku_keys).map(sku_is_1a_map).fillna(False).to_numpy(dtype=bool)
    row_is_4 = pd.Series(sku_keys).map(sku_is_4_map).fillna(False).to_numpy(dtype=bool)
    row_shop_qty = _safe_numeric(ss_raw.get("Shop Stock Qty (CM)", _safe_default_series(0.0, ss_raw.index))).to_numpy(dtype="float64")
    row_shop_dos = work["__shop_dos__"].to_numpy(dtype="float64")

    need_shop_action = (
        (final_delta != 0)
        | (row_is_1a & is_rf_row.to_numpy() & is_oos_row.to_numpy())
        | (row_is_4 & (work["__over_polar__"].to_numpy() > 0))
    )

    shop_action_cols = [
        "OM", "Site Code", "Shop Name", "Shop Nature", "Brand", "SKU", "SKU Desc",
        "Buyer", "RP Type", "行動類型", "行動說明與建議",
        "店舖現有庫存 (CM)", "店舖周轉天數", "Safety Stock (現時)",
        "原 Safety 建議", "最終建議 Safety", "Safety Qty Change",
        "是否觸發 GMROI 封頂", "銷量帶", "銷量存貨分類", "OM 查詢備註",
    ]
    if need_shop_action.any():
        sa_raw = ss_raw.loc[need_shop_action].copy()
        sa_delta = final_delta[need_shop_action]
        sa_site = sa_raw["Site Code"].fillna("").astype(str).str.strip().str.upper()
        sa_1a = row_is_1a[need_shop_action] & is_rf_row.to_numpy()[need_shop_action] & is_oos_row.to_numpy()[need_shop_action]
        sa_4 = row_is_4[need_shop_action] & (work["__over_polar__"].to_numpy()[need_shop_action] > 0)
        sa_cap = cap_status[need_shop_action]

        act_type = np.full(len(sa_raw), "Safety 調整", dtype="object")
        act_note = np.full(len(sa_raw), "", dtype="object")
        om_note = np.full(len(sa_raw), "", dtype="object")

        for k in range(len(sa_raw)):
            notes: list[str] = []
            if sa_delta[k] > 0 and sa_1a[k]:
                act_type[k] = "上調 Safety＋急補貨"
                notes.append(f"快流缺貨（D001 有貨），建議 Safety 調高 +{int(sa_delta[k])} 件並安排 D001 補派")
            elif sa_delta[k] > 0:
                act_type[k] = "上調 Safety"
                notes.append(f"建議調高 Safety +{int(sa_delta[k])} 件（覆蓋店舖需求波動）")
            elif sa_delta[k] < 0:
                act_type[k] = "下調 Safety"
                if str(sa_cap[k]).startswith("是"):
                    notes.append(f"受 GMROI DOS 上限或慢流收緊，建議下調 Safety {int(sa_delta[k])} 件")
                else:
                    notes.append(f"建議下調 Safety {int(sa_delta[k])} 件（回收多餘安全庫存）")
            elif sa_1a[k]:
                act_type[k] = "急補貨（D001 有貨）"
                notes.append("快流店舖缺貨而 D001 有貨，請核查補貨／架面陳列")
            if sa_4[k]:
                if act_type[k] == "Safety 調整":
                    act_type[k] = "過剩調撥／回倉"
                notes.append("分店高庫存而 D001 見底，建議安排跨店調撥或回倉")
            act_note[k] = "；".join(notes)
            if sa_site.iloc[k] in _SSR_OM_CONSULT_SITES and sa_delta[k] > 0:
                om_note[k] = _SSR_OM_CONSULT_ADVICE_NOTE

        shop_action_df = pd.DataFrame({
            "OM": sa_raw["OM"].values,
            "Site Code": sa_raw["Site Code"].values,
            "Shop Name": sa_raw["Shop Name"].values,
            "Shop Nature": sa_raw["Shop Nature"].values,
            "Brand": sa_raw["Brand"].values,
            "SKU": sa_raw["SKU"].values,
            "SKU Desc": sa_raw["SKU Desc"].values,
            "Buyer": sa_raw["Buyer"].values,
            "RP Type": sa_raw["RP Type"].values,
            "行動類型": act_type,
            "行動說明與建議": act_note,
            "店舖現有庫存 (CM)": np.round(row_shop_qty[need_shop_action], 0).astype(int),
            "店舖周轉天數": np.round(row_shop_dos[need_shop_action], 1),
            "Safety Stock (現時)": z_values[need_shop_action],
            "原 Safety 建議": base_rec[need_shop_action],
            "最終建議 Safety": final_rec[need_shop_action],
            "Safety Qty Change": sa_delta,
            "是否觸發 GMROI 封頂": sa_cap,
            "銷量帶": sa_raw.get("銷量帶", ""),
            "銷量存貨分類": sa_raw.get("銷量存貨分類", ""),
            "OM 查詢備註": om_note,
        })
        shop_action_df = shop_action_df.sort_values(
            ["Site Code", "Safety Qty Change", "SKU"],
            ascending=[True, True, True],
            kind="mergesort",
        ).reset_index(drop=True)
    else:
        shop_action_df = pd.DataFrame(columns=shop_action_cols)

    # 重點關注店舖（HB87 / HC72 / HB41）加大 Safety 彙總
    site_up = ss_raw["Site Code"].fillna("").astype(str).str.strip().str.upper()
    om_mask = site_up.isin(_SSR_OM_CONSULT_SITES) & (final_delta > 0)
    if om_mask.any():
        om_sub = ss_raw.loc[om_mask].copy()
        om_sub["__site_u__"] = site_up.loc[om_mask].values
        om_consult_summary_df = (
            om_sub.groupby(["__site_u__", "Shop Name", "OM"], dropna=False, sort=False)
            .agg(
                **{
                    "增加 Safety SKU 數": ("SKU", "nunique"),
                    "Safety Qty Change 合計": ("Safety Qty Change", "sum"),
                }
            )
            .reset_index()
            .rename(columns={"__site_u__": "Site Code"})
        )
        om_consult_summary_df["增加 Safety SKU 數"] = om_consult_summary_df["增加 Safety SKU 數"].astype(int)
        om_consult_summary_df["Safety Qty Change 合計"] = om_consult_summary_df["Safety Qty Change 合計"].astype(int)
    else:
        om_consult_summary_df = pd.DataFrame(
            columns=["Site Code", "Shop Name", "OM", "增加 Safety SKU 數", "Safety Qty Change 合計"]
        )

    # 整理 SKU×Shop Safety 明細輸出欄位（清除內部運算欄）
    drop_internal = [c for c in ss_raw.columns if c.startswith("__") or c.startswith("_safety_")]
    detail_df = ss_raw.drop(columns=drop_internal, errors="ignore")
    detail_df["SKU 風險警示"] = pd.Series(sku_keys, index=detail_df.index).map(sku_alert_text_map).fillna("")

    # 整理 SKU 級對外摘要（移除布林內部警示標記欄，以免重複）
    sku_export_df = sku_summary_df.drop(
        columns=[
            "警示1A_D001有貨缺貨", "警示1B_D001見底缺貨",
            "警示2_低GP超DOS", "警示3_高GP慢流高Safety", "警示4_店堆倉空",
        ]
    )

    # 全局統計 KPI
    tot_ann_sales = float(sku_summary_df["年化 Net Sales"].fillna(0.0).sum())
    has_gp_any = sku_summary_df["年化估算 GP"].notna().any()
    tot_ann_gp = float(sku_summary_df["年化估算 GP"].fillna(0.0).sum()) if has_gp_any else np.nan
    tot_avg_full = float(sku_summary_df["平均全線庫存成本 (含D001)"].fillna(0.0).sum())
    tot_avg_shop = float(sku_summary_df["平均店舖庫存成本"].fillna(0.0).sum())

    stats: dict[str, Any] = {
        "total_rows": int(n_rows),
        "total_skus": int(len(sku_summary_df)),
        "total_shops": int(ss_raw["Site Code"].nunique()),
        "red_flag_skus": int(len(red_flag_df)),
        "alert_1a_skus": int(sku_summary_df["警示1A_D001有貨缺貨"].sum()),
        "alert_1b_skus": int(sku_summary_df["警示1B_D001見底缺貨"].sum()),
        "alert_2_skus": int(sku_summary_df["警示2_低GP超DOS"].sum()),
        "alert_3_skus": int(sku_summary_df["警示3_高GP慢流高Safety"].sum()),
        "alert_4_skus": int(sku_summary_df["警示4_店堆倉空"].sum()),
        "gmroi_full": round(_safe_ratio(tot_ann_gp, tot_avg_full), 2) if (has_gp_any and tot_avg_full > 0) else np.nan,
        "gmroi_shop": round(_safe_ratio(tot_ann_gp, tot_avg_shop), 2) if (has_gp_any and tot_avg_shop > 0) else np.nan,
        "blended_gp_pct": _safe_ratio(tot_ann_gp, tot_ann_sales) if has_gp_any else np.nan,
        "ann_net_sales": round(tot_ann_sales, 0),
        "ann_est_gp": round(tot_ann_gp, 0) if (has_gp_any and pd.notna(tot_ann_gp)) else np.nan,
        "cap_hit_rows": int((ss_raw["是否觸發 GMROI 封頂"].isin(("是（GMROI封頂）", "是（高GP慢流收緊）"))).sum()),
        "cap_saved_units": int(np.maximum(0, -cap_saved).sum()),
        "cur_safety_total": int(z_values.sum()),
        "rec_safety_total": int(final_rec.sum()),
        "net_safety_change": int(final_delta.sum()),
        "net_fund_change_hkd": round(float(sku_summary_df["預估調整資金 (HK$)"].fillna(0.0).sum()), 0),
        "shop_action_rows": int(len(shop_action_df)),
        "buyer_action_skus": int(len(buyer_action_df)),
        # 參數記錄
        "window_label": window_label,
        "window_days": window_days,
        "target_gmroi": target_gmroi,
        "enable_gmroi_cap": bool(enable_gmroi_cap),
        "store_dos_share": store_dos_share,
        "store_cap_min_days": store_cap_min_days,
        "low_gp_threshold": low_gp_threshold,
        "high_gp_threshold": high_gp_threshold,
        "fast_mover_monthly_per_shop": fast_mover_monthly_per_shop,
        "slow_mover_dos": slow_mover_dos,
        "oos_rate_threshold": oos_rate_threshold,
        "d001_min_share": d001_min_share,
        "tighten_high_gp_slow": bool(tighten_high_gp_slow),
        "min_display_qty": min_display_qty,
        "top_red_flags_n": top_red_flags_n,
        "safety_mode": safety_mode,
        "safety_basis": safety_basis,
        "safety_days": _days_use,
        "service_level": service_level,
        "demand_momentum": bool(demand_momentum),
        "deadband_units": deadband_units,
        "max_drop_pct": max_drop_pct,
        "has_any_stock_value": has_any_stock_value,
        "has_d001_col": has_d001_col,
    }

    _prog(0.95, "已完成 GMROI Safety Review 運算。")
    return {
        "red_flag_df": red_flag_df,
        "red_flag_top_df": red_flag_top_df,
        "sku_summary_df": sku_export_df,
        "sku_summary_full_df": sku_summary_df,
        "buyer_summary_df": buyer_summary_df,
        "role_summary_df": role_summary_df,
        "category_summary_df": category_summary_df,
        "buyer_action_df": buyer_action_df,
        "shop_action_df": shop_action_df,
        "detail_df": detail_df,
        "om_consult_summary_df": om_consult_summary_df,
        "stats": stats,
    }, warnings


# ─── Excel 美化匯出 ──────────────────────────────────────────────────────────

_HDR_FILL = PatternFill("solid", start_color="1F4E78")
_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_SUB_FILL = PatternFill("solid", start_color="0077A3")
_SUB_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TOT_FILL = PatternFill("solid", start_color="D9E1F2")
_TOT_FONT = Font(name="Calibri", size=10, bold=True, color="1A1A2E")
_BODY_FONT = Font(name="Calibri", size=10)
_BOLD_FONT = Font(name="Calibri", size=10, bold=True)
_RED_FILL = PatternFill("solid", start_color="FFC7CE")
_AMBER_FILL = PatternFill("solid", start_color="FCE4D6")
_GREEN_FILL = PatternFill("solid", start_color="C6EFCE")
_BLUE_FILL = PatternFill("solid", start_color="DDEBF7")
_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def _fmt_for_col(col_name: str) -> str | None:
    if col_name.endswith("%") or "佔比" in col_name or "率" in col_name:
        return "0.0%"
    if "GMROI" in col_name or col_name in ("反推單位成本",):
        return "#,##0.00"
    if "DOS" in col_name or "周轉天數" in col_name or "上限天數" in col_name or "Turnday" in col_name or col_name.endswith("(日)"):
        return "#,##0.0"
    if any(k in col_name for k in ("Net Sales", "估算 GP", "庫存成本", "影響金額", "調整資金")):
        return "#,##0"
    if any(k in col_name for k in ("SKU 數", "店舖數", "店數", "合計", "調整", "節省", "上限 (件)", "Safety", "現有", "庫存 (CM)", "警示數")):
        return "#,##0"
    return None


def _write_table_block(
    ws,
    df: pd.DataFrame,
    *,
    start_row: int = 1,
    section_title: str | None = None,
    freeze_cell: str | None = None,
    highlight_om_consult: bool = False,
) -> int:
    """將 DataFrame 寫入工作表並套用統一格式，回傳下一可用列號。"""
    from modes.issues import _SSR_OM_CONSULT_SITES

    r = start_row
    ncols = max(len(df.columns), 1)
    if section_title:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        c = ws.cell(row=r, column=1, value=section_title)
        c.fill = _SUB_FILL
        c.font = _SUB_FONT
        c.alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[r].height = 24
        r += 1

    if df.empty:
        ws.cell(row=r, column=1, value="（本批次無符合項目）").font = _BODY_FONT
        return r + 2

    hdr_row = r
    cols = [_display_safety_header(c) for c in df.columns]
    for ci, col_name in enumerate(cols, 1):
        cell = ws.cell(row=hdr_row, column=ci, value=col_name)
        cell.fill = _HDR_FILL
        cell.font = _HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER
    ws.row_dimensions[hdr_row].height = 32
    r += 1

    fmts = [_fmt_for_col(c) for c in cols]
    col_pos = {c: i for i, c in enumerate(cols)}
    alert_cnt_i = col_pos.get("觸發警示數")
    gmroi_i = col_pos.get("全線估算 GMROI (含D001)")
    cap_i = col_pos.get("是否觸發 GMROI 封頂")
    chg_i = col_pos.get("Safety Qty Change")
    site_i = col_pos.get("Site Code")

    for row_vals in df.itertuples(index=False, name=None):
        is_total = str(row_vals[0]).strip() == "總計"
        is_om_orange = False
        if highlight_om_consult and site_i is not None and chg_i is not None:
            site_u = str(row_vals[site_i] or "").strip().upper()
            chg_v = row_vals[chg_i]
            if site_u in _SSR_OM_CONSULT_SITES and isinstance(chg_v, (int, float)) and chg_v > 0:
                is_om_orange = True

        for ci, raw_v in enumerate(row_vals, 1):
            val = None if (isinstance(raw_v, float) and np.isnan(raw_v)) else raw_v
            cell = ws.cell(row=r, column=ci, value=val)
            cell.border = _THIN_BORDER
            cell.font = _TOT_FONT if is_total else _BODY_FONT
            if fmts[ci - 1] is not None and val is not None:
                cell.number_format = fmts[ci - 1]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if is_total:
                cell.fill = _TOT_FILL
            elif is_om_orange:
                cell.fill = _AMBER_FILL
            else:
                idx0 = ci - 1
                if alert_cnt_i is not None and idx0 == alert_cnt_i and isinstance(val, (int, float)) and val >= 2:
                    cell.fill = _RED_FILL
                    cell.font = _BOLD_FONT
                elif alert_cnt_i is not None and idx0 == alert_cnt_i and isinstance(val, (int, float)) and val == 1:
                    cell.fill = _AMBER_FILL
                    cell.font = _BOLD_FONT
                elif gmroi_i is not None and idx0 == gmroi_i and isinstance(val, (int, float)):
                    if val >= 2.5:
                        cell.fill = _GREEN_FILL
                    elif val < 1.0:
                        cell.fill = _RED_FILL
                elif cap_i is not None and idx0 == cap_i and str(val).startswith("是"):
                    cell.fill = _BLUE_FILL
                    cell.font = _BOLD_FONT
        ws.row_dimensions[r].height = 20
        r += 1

    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(ncols)}{r - 1}"
    return r + 1


def generate_excel_gmroi_safety(
    bundle: dict[str, Any],
    *,
    include_raw: bool = True,
    progress_callback=None,
) -> BytesIO:
    """產出 GMROI Safety Review 7 張工作表美化 Excel 報表。"""

    def _prog(p: float, msg: str):
        if progress_callback:
            progress_callback(p, msg)

    from modes.safety_review import _SSR_SAFETY_BASIS_LABELS, _SSR_SAFETY_DAYS_DEFAULT

    stats = bundle.get("stats") or {}
    top_n = int(stats.get("top_red_flags_n", 30))
    wb = Workbook()
    # 移除預設空白頁
    wb.remove(wb.active)

    # 1. 說明與工作表指引
    _prog(0.10, "產生「說明與工作表指引」...")
    ws_guide = wb.create_sheet("說明與工作表指引")
    basis_lbl = _SSR_SAFETY_BASIS_LABELS.get(str(stats.get("safety_basis", "turnday")), "周轉天數")
    mode_lbl = "只可增加" if stats.get("safety_mode") == "increase_only" else "可加可減"
    sdays = stats.get("safety_days") or _SSR_SAFETY_DAYS_DEFAULT

    params = [
        ("分析視窗與口徑", f"{stats.get('window_label', '')}（共 {stats.get('window_days', 0)} 日）；反推移動平均單位成本與前台估算 GP%（未含後返 Back Margin）"),
        ("批次規模", f"{stats.get('total_skus', 0):,} 隻 SKU × {stats.get('total_shops', 0):,} 間店舖（共 {stats.get('total_rows', 0):,} 列）"),
        ("目標 GMROI 與封頂", f"目標全線 GMROI = {stats.get('target_gmroi', 2.5):.2f}x；GMROI DOS 封頂 = {'開啟' if stats.get('enable_gmroi_cap', True) else '關閉'}（店舖上限佔比 {stats.get('store_dos_share', 0.25)*100:.0f}%，最低 {stats.get('store_cap_min_days', 4.0):.1f} 日）"),
        ("基礎 Safety 設定", f"{mode_lbl}｜{basis_lbl}（Tourist {sdays.get('Tourist', 10)} / Mix {sdays.get('Mix', 9)} / Non Tourist {sdays.get('Non Tourist', 7)} 日）｜MOQ 保底 3 件｜緩衝帶 ±{stats.get('deadband_units', 1)} 件"),
        ("4 大風險警示門檻", f"低 GP ≤ {stats.get('low_gp_threshold', 0.20)*100:.0f}%｜高 GP ≥ {stats.get('high_gp_threshold', 0.40)*100:.0f}%｜快流 ≥ {stats.get('fast_mover_monthly_per_shop', 3.0):.1f} 件/店/月｜慢流 ≥ {stats.get('slow_mover_dos', 90):.0f} 日｜缺貨率 ≥ {stats.get('oos_rate_threshold', 0.15)*100:.0f}%｜D001 池 < {stats.get('d001_min_share', 0.15)*100:.0f}%"),
    ]
    logic = [
        "【拆批鐵律】支援以約 500 隻 SKU × 95 間店舖分批檢視（推薦按 Buyer／Brand／MCH2 拆批）。只要同一 SKU 帶齊全線店舖，估算 GP%、全線 GMROI、DOS 上限與 4 大警示與全盤 80 萬行結果 100% 一致。",
        "【DOS 上限反推】最高平均 DOS = 365 × GP% ÷ ((1 − GP%) × 目標 GMROI)。例如 15% GP @ 2.5x 目標 GMROI → 全公司（D001＋店舖）上限僅 25.8 日；店舖端按佔比封頂（至少 4 日，並嚴守貨倉 MOQ 3 件保底）。",
        "【4 大風險警示】1A 快流缺貨但 D001 有貨（RP 主責補派）；1B 快流缺貨且 D001 見底（Buyer 追貨）；2 低 GP 實際 DOS 超上限；3 高 GP 慢流高 Safety 低周轉；4 店舖兩極積壓但 D001 緩衝池見底。",
        "【RP / Buyer / 店舖三方月度分工】月初 1–3 號：RP 匯出紅燈總覽 Top 20–30；4–5 號：RP 與 Buyer 30 分鐘聯合拍板（調 Safety / 跨店調撥 / 追停 PO / 促銷清貨）；月中 15 號：RP 結合店舖自行申請 Safety 調整實測紀錄覆核。",
    ]
    sheet_rows = [
        ("說明與工作表指引", "匯總本次執行參數、核心公式、4 大警示邏輯與各工作表閱讀次序。", "全部使用者：執行後請先讀此頁，快速掌握本批重點。"),
        (f"紅燈異常總覽 Top {top_n}", f"只列觸發風險警示最高的前 {top_n} 隻 SKU（按警示數及影響金額排序），區分 1A/1B/2/3/4。", "RP Team ＋ Buyer 月初聯合對數會可直接依此表審閱並拍板。"),
        ("SKU級 GMROI與D001摘要", "每 SKU 一列，顯示估算 GP%、全線/店舖 GMROI、實際 vs 目標 DOS、D001 佔比、封頂節省件數及資金。", "管理層／採購／RP：檢視單品資金回報與 D001 緩衝池健康度。（含成本，勿外發店舖）"),
        ("Buyer與類別彙總", "分 ① Buyer、② 商品定位、③ Adj. MCH1×MCH2 三個區塊，以加權口徑呈現 Blended GP% 與 GMROI。", "管理層／採購主管：評估各 Buyer 與類別綜合毛利平衡與資金釋放潛力。（含成本，勿外發店舖）"),
        ("Buyer行動清單", "篩出需 Buyer 介入的紅燈 SKU（1B 追貨、2 煞停 PO、3 促銷清貨、4 調整首派），附回覆與完成日空白欄。", "採購部 Buyer：按各自名單跟進 PO、促銷或淘汰。"),
        ("店舖行動清單", "只列需調整 Safety 或處理缺貨／積壓的店舖×SKU；已自動隱藏單位成本、GP% 與毛利等敏感欄。", "營運／店務同事／OM：直接派發給前線店舖或 OM 執行（HB87/HC72/HB41 加大 Safety 標橙提示）。"),
        ("SKU×Shop Safety明細", "本批完整 SKU×Shop 明細，並列未封頂建議、GMROI 上限、最終建議 Safety、變化量與銷量存貨分類。", "RP Team 進階稽核與系統匯入調整對帳用。"),
    ]
    tips = [
        "【保密提醒】「SKU級 GMROI與D001摘要」、「Buyer與類別彙總」及「SKU×Shop Safety明細」包含反推單位成本與估算毛利，僅供管理層、Buyer 與 RP 內部使用；需要發給前線店舖請只節錄「店舖行動清單」。",
        "【店舖自行申請 Safety 調整機制】若店舖對調低 Safety 有前線實測回饋（例如陳列面要求或局部人流急升），可透過現有店舖申請機制提交實測，由 RP 於月中覆核。",
    ]
    _write_guide_sheet(
        ws_guide,
        title="GMROI Safety Review — 工作表用途與監察指南",
        subtitle="以 GMROI DOS 上限封頂 Safety，並以 4 大紅燈例外管理對齊 RP Team、Buyer 與店舖行動",
        params=params,
        logic=logic,
        sheet_rows=sheet_rows,
        tips=tips,
    )
    guide_next_r = ws_guide.max_row + 2
    tg_val = float(stats.get("target_gmroi", 2.5))
    dos_ref_df = build_gmroi_dos_reference_df(
        target_gmroi=tg_val,
        store_dos_share=float(stats.get("store_dos_share", 0.25)),
        store_cap_min_days=float(stats.get("store_cap_min_days", 4.0)),
    )
    guide_next_r = _write_table_block(
        ws_guide,
        dos_ref_df,
        start_row=guide_next_r,
        section_title=f"⑤ DOS 上限速查表（按本次目標 GMROI {tg_val:.2f}x 計算：最高平均 DOS ＝ 365 × GP% ÷ ((1 − GP%) × 目標 GMROI)）",
    )
    _write_table_block(
        ws_guide,
        build_safety_decision_guide_df(),
        start_row=guide_next_r + 1,
        section_title="⑥ 如何決定調整 Safety：5 大實戰情境速查決策表",
    )
    ws_guide.column_dimensions["D"].width = 24
    ws_guide.column_dimensions["E"].width = 48

    # 2. 紅燈異常總覽 Top N
    _prog(0.25, "產生「紅燈異常總覽」...")
    ws_red = wb.create_sheet(f"紅燈異常總覽 Top {top_n}"[:31])
    _cards = [
        ("警示 1A (D001有貨缺貨)", f"{stats.get('alert_1a_skus', 0):,} SKU", "RP 補派優先", "FCE4D6"),
        ("警示 1B (D001見底缺貨)", f"{stats.get('alert_1b_skus', 0):,} SKU", "Buyer 追貨優先", "FFC7CE"),
        ("警示 2 (低GP超DOS上限)", f"{stats.get('alert_2_skus', 0):,} SKU", "停 PO ＋ GMROI 封頂", "FCE4D6"),
        ("警示 3／4 (慢流積壓／倉見底)", f"{stats.get('alert_3_skus', 0) + stats.get('alert_4_skus', 0):,} SKU", f"3: {stats.get('alert_3_skus', 0)}｜4: {stats.get('alert_4_skus', 0)}", "DDEBF7"),
    ]
    ws_red.merge_cells("A1:D1")
    _tcell = ws_red.cell(row=1, column=1, value=f"GMROI Safety Review — 紅燈異常總覽 Top {top_n}")
    _tcell.font = Font(name="Calibri", size=14, bold=True, color="1F4E78")
    _tcell.alignment = Alignment(horizontal="left", vertical="center")
    ws_red.row_dimensions[1].height = 24
    for _ci, (_ct, _cv, _cd, _cfill) in enumerate(_cards, 1):
        _fill = PatternFill("solid", start_color=_cfill)
        c1 = ws_red.cell(row=2, column=_ci, value=_ct)
        c2 = ws_red.cell(row=3, column=_ci, value=_cv)
        c3 = ws_red.cell(row=4, column=_ci, value=_cd)
        c1.font = Font(name="Calibri", size=9, bold=True, color="334155")
        c2.font = Font(name="Calibri", size=13, bold=True, color="1A1A2E")
        c3.font = Font(name="Calibri", size=9, color="475569")
        for _cc in (c1, c2, c3):
            _cc.fill = _fill
            _cc.border = _THIN_BORDER
            _cc.alignment = Alignment(horizontal="center", vertical="center")
    red_top_df = bundle.get("red_flag_top_df", pd.DataFrame())
    _write_table_block(
        ws_red,
        red_top_df,
        start_row=6,
        section_title=f"紅燈異常總覽 Top {top_n}（共 {stats.get('red_flag_skus', 0):,} 隻紅燈 SKU；完整名單見「SKU級 GMROI與D001摘要」）",
        freeze_cell="B8",
    )
    _auto_width(ws_red)

    # 3. SKU級 GMROI與D001摘要
    _prog(0.42, "產生「SKU級 GMROI與D001摘要」...")
    ws_sku = wb.create_sheet("SKU級 GMROI與D001摘要")
    _write_table_block(ws_sku, bundle.get("sku_summary_df", pd.DataFrame()), start_row=1, freeze_cell="D2")
    _auto_width(ws_sku)

    # 4. Buyer與類別彙總
    _prog(0.55, "產生「Buyer與類別彙總」...")
    ws_grp = wb.create_sheet("Buyer與類別彙總")
    next_r = _write_table_block(
        ws_grp,
        bundle.get("buyer_summary_df", pd.DataFrame()),
        start_row=1,
        section_title="① 按 Buyer 彙總（加權 Blended GP% 與全線 GMROI）",
    )
    next_r = _write_table_block(
        ws_grp,
        bundle.get("role_summary_df", pd.DataFrame()),
        start_row=next_r + 1,
        section_title="② 按商品定位彙總（低 GP 快流 vs 高 GP 慢流比重檢視）",
    )
    _write_table_block(
        ws_grp,
        bundle.get("category_summary_df", pd.DataFrame()),
        start_row=next_r + 1,
        section_title="③ 按 Adj. MCH1 × MCH2 彙總",
        freeze_cell="B3",
    )
    _auto_width(ws_grp)

    # 5. Buyer行動清單
    _prog(0.68, "產生「Buyer行動清單」...")
    ws_buyer = wb.create_sheet("Buyer行動清單")
    _write_table_block(
        ws_buyer,
        bundle.get("buyer_action_df", pd.DataFrame()),
        start_row=1,
        section_title="Buyer 需介入紅燈清單（1B 追貨 / 2 煞停 PO / 3 促銷清貨 / 4 調整首派）",
        freeze_cell="D3",
    )
    _auto_width(ws_buyer)

    # 6. 店舖行動清單（不含成本與毛利敏感欄位）
    _prog(0.80, "產生「店舖行動清單」...")
    ws_shop = wb.create_sheet("店舖行動清單")
    _write_table_block(
        ws_shop,
        bundle.get("shop_action_df", pd.DataFrame()),
        start_row=1,
        section_title="店舖行動清單（已自動隱藏成本與毛利欄位；橙底代表 HB87／HC72／HB41 建議加大 Safety，請先向 OM 查詢）",
        freeze_cell="G3",
        highlight_om_consult=True,
    )
    _auto_width(ws_shop)

    # 7. SKU×Shop Safety明細
    _prog(0.92, "產生「SKU×Shop Safety明細」...")
    ws_raw = wb.create_sheet("SKU×Shop Safety明細")
    if include_raw:
        _write_table_block(ws_raw, bundle.get("detail_df", pd.DataFrame()), start_row=1, freeze_cell="D2")
        _auto_width(ws_raw)
    else:
        _write_raw_placeholder(ws_raw, reason="已略過逐列明細（匯出選項：只匯出摘要與行動清單）")

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    _prog(1.0, "Excel 報表已產生。")
    return buf
