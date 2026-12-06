# -*- coding: utf-8 -*-
"""Shop Nature SKU 結構與理想數量分析（By Shop Nature / Adj. SST / Adj. MCH1 / MCH2）。

專為 By SKUxShop 報表設計（與 By SKU 公司總盤工具互補）：
- **支援分批上傳**：支援一次上傳全線 80 萬行，亦**推薦按 Cate／MCH 上傳全線約 90 間店舖（約 10 萬行）**——
  因所有核心判定與 Pareto 皆在各 MCH2 內獨立計算，分批上傳的 MCH2 與 Shop Nature 結果與 80 萬行 100% 一致，且速度大幅提升。
- **核心獨家價值（By SKU 報表無法提供）**：
  1. **Shop Nature 總覽與 Shop Nature × MCH2**：拆解 Tourist／Mix／Non Tourist 三類店舖各自的理想 SKU 寬度、店均 Carry SKU 數與店舖估算 GMROI。
  2. **區域／Nature限定 SKU 與錯配庫存清單**：找出銷售 ≥80% 集中在單一 Shop Nature 的 SKU，量化「其他 Nature 店舖」佔壓的現有庫存成本，協助收縮鋪貨而非誤砍。
  3. **三期平均庫存（LLM／LM／CM）反推估算 GP 與全線／店舖估算 GMROI**（含 D001 倉庫，不隨店舖列重複加總）。
"""
from __future__ import annotations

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
    _clean_dataframe,
    _extract_sku_desc,
    _normalize_ref_date,
    _parse_launch_dates,
    _resolve_column_name,
    _safe_numeric,
    _write_guide_sheet,
)
from modes.shop_simplify import _shop_simplify_net_sales_window
from modes.gmroi_guide import (
    GMROI_IMAGE_CONCEPT,
    GMROI_IMAGE_EXAMPLES,
    GMROI_IMAGE_IMPACT,
    GMROI_IMAGE_PARAMS,
    get_params_guide_df,
    get_virtual_gmroi_examples_df,
    render_gmroi_guide_streamlit,
)

__all__ = [
    "SKU_ASSORTMENT_MODE_NAME",
    "_ASSORT_TIER_MUST_CARRY",
    "_ASSORT_TIER_CORE",
    "_ASSORT_TIER_PL_HIGH_GP",
    "_ASSORT_TIER_REGIONAL",
    "_ASSORT_TIER_NEW",
    "_ASSORT_TIER_WATCH",
    "_ASSORT_TIER_TAIL",
    "_ASSORT_TIER_DISCONTINUED",
    "_ASSORT_TIER_ORDER",
    "transform_sku_assortment",
    "generate_excel_sku_assortment",
    "render_gmroi_guide_streamlit",
]

SKU_ASSORTMENT_MODE_NAME = "Shop Nature SKU結構分析"

_ASSORT_TIER_MUST_CARRY = "必留 (Must Carry)"
_ASSORT_TIER_CORE = "核心保留"
_ASSORT_TIER_PL_HIGH_GP = "高毛利／PL策略保護"
_ASSORT_TIER_REGIONAL = "區域／Nature限定"
_ASSORT_TIER_NEW = "新品保護"
_ASSORT_TIER_WATCH = "觀察優化"
_ASSORT_TIER_TAIL = "長尾精簡候選"
_ASSORT_TIER_DISCONTINUED = "停售待清 (Discontinued)"

_ASSORT_TIER_ORDER = [
    _ASSORT_TIER_MUST_CARRY,
    _ASSORT_TIER_CORE,
    _ASSORT_TIER_PL_HIGH_GP,
    _ASSORT_TIER_REGIONAL,
    _ASSORT_TIER_NEW,
    _ASSORT_TIER_WATCH,
    _ASSORT_TIER_TAIL,
    _ASSORT_TIER_DISCONTINUED,
]

_PRIVATE_LABEL_TOKENS = ("03 - private label", "private label")


def _is_private_label_series(s: pd.Series) -> pd.Series:
    low = s.fillna("").astype(str).str.strip().str.lower()
    mask = pd.Series(False, index=s.index)
    for tok in _PRIVATE_LABEL_TOKENS:
        mask = mask | low.str.contains(tok, regex=False)
    return mask


def _first_non_empty(series: pd.Series) -> str:
    for v in series:
        if pd.notna(v):
            t = str(v).strip()
            if t and t.lower() != "nan":
                return t
    return ""


def _resolve_any(avail: set[str], *candidates: str) -> str | None:
    for c in candidates:
        r = _resolve_column_name(c, avail)
        if r is not None:
            return r
    return None


def _compute_pareto_flags(
    df_active: pd.DataFrame,
    group_col: str | None,
    metric_col: str,
    threshold: float,
) -> pd.Series:
    """在各分組內由高至低累計，首次達到門檻（threshold）的列標記 True。

    - 負值／缺值按 0 計，不參與累計（一律 False）。
    - 同數值整組納入或整組排除，確保排序穩定一致。
    - 分組總額 <= 0 時全組 False。
    """
    result = pd.Series(False, index=df_active.index, dtype=bool)
    if df_active.empty or metric_col not in df_active.columns:
        return result

    vals = pd.to_numeric(df_active[metric_col], errors="coerce").fillna(0.0).clip(lower=0.0)
    if group_col is None or group_col not in df_active.columns:
        groups = [df_active.index]
    else:
        groups = [idx for _, idx in df_active.groupby(df_active[group_col], sort=False).groups.items()]

    for idx in groups:
        gvals = vals.loc[idx]
        total = float(gvals.sum())
        if total <= 0.0:
            continue
        pos_mask = gvals > 0.0
        pos = gvals[pos_mask]
        if pos.empty:
            continue
        # 按數值由高至低分組累計，確保相同數值整組納入或排除
        val_sums = pos.groupby(pos, sort=False).sum().sort_index(ascending=False)
        cum = val_sums.cumsum()
        target = total * float(threshold)
        # 首次 >= target 的位置
        reached = cum >= target - 1e-12
        if reached.any():
            cutoff_val = float(val_sums.index[reached.to_numpy().argmax()])
        else:
            cutoff_val = float(val_sums.index[-1])
        picked = pos.index[pos >= cutoff_val - 1e-12]
        result.loc[picked] = True
    return result


def _agg_pareto_count(df_sub: pd.DataFrame, metric_col: str, threshold: float) -> int:
    if df_sub.empty or metric_col not in df_sub.columns:
        return 0
    flags = _compute_pareto_flags(df_sub, None, metric_col, threshold)
    return int(flags.sum())


def _safe_ratio(num: float, den: float) -> float:
    if den is None or not np.isfinite(den) or den <= 0.0:
        return np.nan
    if num is None or not np.isfinite(num):
        return np.nan
    return float(num) / float(den)


def _mch2_action_hint(
    active_cnt: int,
    tail_cnt: int,
    ideal_hi: int,
    gmroi_full: float,
    pl_cnt: int,
) -> str:
    if active_cnt <= 0:
        return "無活躍 SKU"
    tail_share = tail_cnt / active_cnt
    cut_cnt = max(0, active_cnt - ideal_hi)
    if cut_cnt == 0:
        return "結構精簡，保留新品擴充空間"
    if tail_share >= 0.35 and (np.isnan(gmroi_full) or gmroi_full < 1.5):
        return "長尾偏重且資金效率偏低，建議優先精簡"
    if tail_share >= 0.30:
        return "長尾佔比高，建議分批精簡並推行一進一出"
    if not np.isnan(gmroi_full) and gmroi_full >= 2.5:
        return "資金回報優良，穩守核心並汰弱留強"
    if pl_cnt > 0 and not np.isnan(gmroi_full) and gmroi_full >= 1.5:
        return "毛利表現穩健，保護核心與 Private Label，精簡尾部"
    return "適度精簡長尾，優化庫存周轉"


def _cross_action_tag(
    is_pl: bool,
    active_cnt: int,
    core_cnt: int,
    tail_cnt: int,
    gmroi_full: float,
    gp_pct: float,
    min_gmroi: float,
) -> str:
    if active_cnt <= 0:
        return "無活躍 SKU"
    tail_share = tail_cnt / active_cnt
    if is_pl and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 0.5):
        return "高毛利／Private Label 重點保護"
    if is_pl:
        return "Private Label 需檢討周轉"
    if core_cnt > 0 and (not np.isnan(gmroi_full) and gmroi_full >= min_gmroi * 1.5) and tail_share < 0.35:
        return "核心主力，建議保留"
    if tail_share >= 0.45 or (not np.isnan(gmroi_full) and gmroi_full < min_gmroi):
        return "效率偏低／長尾偏重，優先精簡"
    return "選擇性保留，汰弱留強"


def _build_group_summary(
    sku_df: pd.DataFrame,
    group_cols: list[str],
    *,
    core_pct: float,
    knee_pct: float,
    new_sku_buffer_pct: float,
    min_gmroi: float,
    mch2_targets: dict[tuple[str, str], tuple[int, int]] | None = None,
    include_pl_flag: bool = False,
    include_pl_counts: bool = True,
    include_action_col: str | None = None,  # "mch2" | "cross" | None
) -> pd.DataFrame:
    """按指定分組維度彙總公司級 SKU 理想數量與 GMROI 指標。"""
    if sku_df.empty:
        return pd.DataFrame()

    core_pct_int = int(round(core_pct * 100))
    knee_pct_int = int(round(knee_pct * 100))
    tail_pct_int = max(1, 100 - knee_pct_int)

    total_ann_sales = float(sku_df["年化 Net Sales"].fillna(0.0).sum())
    total_ann_gp = float(sku_df["年化估算 GP"].fillna(0.0).sum())
    total_avg_stock = float(sku_df["平均全線庫存成本 (含D001)"].fillna(0.0).sum())

    rows: list[dict[str, Any]] = []
    grouped = sku_df.groupby(group_cols, dropna=False, sort=False)

    for key, g in grouped:
        if not isinstance(key, tuple):
            key = (key,)
        row: dict[str, Any] = {}
        for col_name, key_val in zip(group_cols, key):
            row[col_name] = key_val

        is_pl_group = False
        if include_pl_flag and "Adj. SST" in group_cols:
            sst_val = str(row.get("Adj. SST", "")).strip().lower()
            is_pl_group = any(tok in sst_val for tok in _PRIVATE_LABEL_TOKENS)
            row["是否 Private Label"] = "是" if is_pl_group else "否"

        total_skus = int(len(g))
        disc_mask = g["保留分級"] == _ASSORT_TIER_DISCONTINUED
        disc_cnt = int(disc_mask.sum())
        active = g[~disc_mask]
        active_cnt = int(len(active))
        rf_cnt = int((active["RF 店舖數"] > 0).sum())
        pl_cnt = int((active["是否 Private Label"] == "是").sum())

        ann_sales = float(g["年化 Net Sales"].fillna(0.0).sum())
        has_gp = g["年化估算 GP"].notna().any()
        ann_gp = float(g["年化估算 GP"].fillna(0.0).sum()) if has_gp else np.nan
        gp_pct = _safe_ratio(ann_gp, ann_sales) if has_gp else np.nan

        avg_shop_val = float(g["平均店舖庫存成本"].fillna(0.0).sum())
        avg_d001_val = float(g["平均D001庫存成本"].fillna(0.0).sum())
        avg_full_val = float(g["平均全線庫存成本 (含D001)"].fillna(0.0).sum())
        cm_full_val = float(g["現有全線庫存成本 (CM)"].fillna(0.0).sum())

        gmroi_full = _safe_ratio(ann_gp, avg_full_val) if has_gp else np.nan
        gmroi_shop = _safe_ratio(ann_gp, avg_shop_val) if has_gp else np.nan

        # Pareto（以本分組內活躍 SKU 獨立計算）
        top_core_sales = _agg_pareto_count(active, "期間 Net Sales", core_pct)
        gp_pareto_metric = "期間估算 GP" if active["期間估算 GP"].notna().any() else "期間銷量"
        top_core_gp = _agg_pareto_count(active, gp_pareto_metric, core_pct)
        f_knee_sales = _compute_pareto_flags(active, None, "期間 Net Sales", knee_pct)
        f_knee_gp = _compute_pareto_flags(active, None, gp_pareto_metric, knee_pct)
        knee_union = f_knee_sales | f_knee_gp
        top_knee_cnt = int(knee_union.sum())
        tail_pareto_mask = ~knee_union
        tail_pareto_cnt = int(tail_pareto_mask.sum())
        tail_pareto_stock = float(active.loc[tail_pareto_mask, "現有全線庫存成本 (CM)"].fillna(0.0).sum())
        active_cm_stock = float(active["現有全線庫存成本 (CM)"].fillna(0.0).sum())

        # 保留分級計數（按 SKU 級分級彙總，各層級保證 100% 一致）
        tier_counts = g["保留分級"].value_counts().to_dict()
        cnt_mc = int(tier_counts.get(_ASSORT_TIER_MUST_CARRY, 0))
        cnt_core = int(tier_counts.get(_ASSORT_TIER_CORE, 0))
        cnt_pl_gp = int(tier_counts.get(_ASSORT_TIER_PL_HIGH_GP, 0))
        cnt_reg = int(tier_counts.get(_ASSORT_TIER_REGIONAL, 0))
        cnt_new = int(tier_counts.get(_ASSORT_TIER_NEW, 0))
        cnt_watch = int(tier_counts.get(_ASSORT_TIER_WATCH, 0))
        cnt_tail = int(tier_counts.get(_ASSORT_TIER_TAIL, 0))

        # 理想 SKU 數量（下限＝全線核心＋高毛利／PL＋必留 × (1+新品額度)；上限再納入區域限定）
        if mch2_targets is not None and group_cols == ["Adj. MCH1"]:
            # Cate 層級由下屬 MCH2 精確加總，保證 MCH2 合計＝Cate 合計＝全公司總計
            mch1_val = row["Adj. MCH1"]
            sub_mch2s = [k for k in mch2_targets if k[0] == mch1_val]
            ideal_lo = sum(mch2_targets[k][0] for k in sub_mch2s)
            ideal_hi = sum(mch2_targets[k][1] for k in sub_mch2s)
        else:
            base_lo = cnt_mc + cnt_core + cnt_pl_gp
            base_hi = base_lo + cnt_reg
            buf_mult = 1.0 + float(new_sku_buffer_pct)
            ideal_lo = int(math.ceil(base_lo * buf_mult)) if base_lo > 0 else (min(cnt_new, active_cnt))
            ideal_hi = int(math.ceil(base_hi * buf_mult)) if base_hi > 0 else ideal_lo
            if ideal_hi < ideal_lo:
                ideal_hi = ideal_lo

        cut_by_hi = max(0, active_cnt - ideal_hi)
        cut_by_lo = max(0, active_cnt - ideal_lo)
        cut_pct_hi = _safe_ratio(cut_by_hi, active_cnt)

        row["現有總 SKU 數"] = total_skus
        row["停售 SKU 數"] = disc_cnt
        row["現有活躍 SKU 數"] = active_cnt
        row["RF 活躍 SKU 數"] = rf_cnt
        if include_pl_counts:
            row["Private Label 活躍數"] = pl_cnt
            row["Private Label 佔比 %"] = _safe_ratio(pl_cnt, active_cnt)

        row["年化 Net Sales"] = round(ann_sales, 2)
        row["年化估算 GP"] = round(ann_gp, 2) if pd.notna(ann_gp) else np.nan
        row["估算 GP%"] = gp_pct
        row["平均全線庫存成本 (含D001)"] = round(avg_full_val, 2)
        row["平均店舖庫存成本"] = round(avg_shop_val, 2)
        row["平均D001庫存成本"] = round(avg_d001_val, 2)
        row["全線估算 GMROI (含D001)"] = round(gmroi_full, 2) if pd.notna(gmroi_full) else np.nan
        row["店舖估算 GMROI (對照)"] = round(gmroi_shop, 2) if pd.notna(gmroi_shop) else np.nan

        row["銷售佔比 %"] = _safe_ratio(ann_sales, total_ann_sales)
        row["估算 GP 佔比 %"] = _safe_ratio(ann_gp, total_ann_gp) if has_gp else np.nan
        row["庫存成本佔比 %"] = _safe_ratio(avg_full_val, total_avg_stock)

        row[f"Top {core_pct_int}% 金額 SKU 數"] = top_core_sales
        row[f"Top {core_pct_int}% 毛利 SKU 數"] = top_core_gp
        row[f"Top {knee_pct_int}% 效率分界 SKU 數"] = top_knee_cnt
        row[f"長尾 SKU 數 (最後{tail_pct_int}%)"] = tail_pareto_cnt
        row["長尾佔活躍 %"] = _safe_ratio(tail_pareto_cnt, active_cnt)
        row["長尾現有庫存成本 (CM)"] = round(tail_pareto_stock, 2)
        row["長尾庫存佔比 %"] = _safe_ratio(tail_pareto_stock, active_cm_stock)

        row[_ASSORT_TIER_MUST_CARRY] = cnt_mc
        row[_ASSORT_TIER_CORE] = cnt_core
        row[_ASSORT_TIER_PL_HIGH_GP] = cnt_pl_gp
        row[_ASSORT_TIER_REGIONAL] = cnt_reg
        row[_ASSORT_TIER_NEW] = cnt_new
        row[_ASSORT_TIER_WATCH] = cnt_watch
        row[_ASSORT_TIER_TAIL] = cnt_tail

        row["建議理想 SKU 下限"] = ideal_lo
        row["建議理想 SKU 上限"] = ideal_hi
        row["建議精簡 SKU 數 (按上限)"] = cut_by_hi
        row["建議精簡 SKU 數 (按下限)"] = cut_by_lo
        row["建議精簡幅度 % (按上限)"] = cut_pct_hi
        row["現有全線庫存成本 (CM)"] = round(cm_full_val, 2)

        if include_action_col == "mch2":
            row["管理行動建議"] = _mch2_action_hint(active_cnt, cnt_tail, ideal_hi, gmroi_full, pl_cnt)
        elif include_action_col == "cross":
            row["保留評估建議"] = _cross_action_tag(
                is_pl_group, active_cnt, cnt_core, cnt_tail, gmroi_full, gp_pct, min_gmroi
            )

        rows.append(row)

    out = pd.DataFrame(rows)
    if not out.empty:
        out = out.sort_values("年化 Net Sales", ascending=False, kind="mergesort").reset_index(drop=True)

        # 底部加入「總計」列（比率／GMROI 一律重新加權計算，絕不直接平均）
        tot: dict[str, Any] = {}
        for i, col_name in enumerate(group_cols):
            tot[col_name] = "總計" if i == 0 else ""
        if include_pl_flag and "是否 Private Label" in out.columns:
            tot["是否 Private Label"] = ""

        sum_int_cols = [
            "現有總 SKU 數", "停售 SKU 數", "現有活躍 SKU 數", "RF 活躍 SKU 數",
            "Private Label 活躍數",
            f"Top {core_pct_int}% 金額 SKU 數", f"Top {core_pct_int}% 毛利 SKU 數",
            f"Top {knee_pct_int}% 效率分界 SKU 數", f"長尾 SKU 數 (最後{tail_pct_int}%)",
            _ASSORT_TIER_MUST_CARRY, _ASSORT_TIER_CORE, _ASSORT_TIER_PL_HIGH_GP,
            _ASSORT_TIER_REGIONAL, _ASSORT_TIER_NEW, _ASSORT_TIER_WATCH, _ASSORT_TIER_TAIL,
            "建議理想 SKU 下限", "建議理想 SKU 上限",
            "建議精簡 SKU 數 (按上限)", "建議精簡 SKU 數 (按下限)",
        ]
        sum_float_cols = [
            "年化 Net Sales", "年化估算 GP",
            "平均全線庫存成本 (含D001)", "平均店舖庫存成本", "平均D001庫存成本",
            "長尾現有庫存成本 (CM)", "現有全線庫存成本 (CM)",
        ]
        for c in sum_int_cols:
            if c in out.columns:
                tot[c] = int(out[c].fillna(0).sum())
        for c in sum_float_cols:
            if c in out.columns:
                if c == "年化估算 GP" and out[c].isna().all():
                    tot[c] = np.nan
                else:
                    tot[c] = round(float(out[c].fillna(0.0).sum()), 2)

        t_act = tot.get("現有活躍 SKU 數", 0)
        t_sales = tot.get("年化 Net Sales", 0.0)
        t_gp = tot.get("年化估算 GP", np.nan)
        t_full = tot.get("平均全線庫存成本 (含D001)", 0.0)
        t_shop = tot.get("平均店舖庫存成本", 0.0)
        t_active_cm = float(sku_df.loc[sku_df["保留分級"] != _ASSORT_TIER_DISCONTINUED, "現有全線庫存成本 (CM)"].fillna(0.0).sum())

        if include_pl_counts and "Private Label 佔比 %" in out.columns:
            tot["Private Label 佔比 %"] = _safe_ratio(tot.get("Private Label 活躍數", 0), t_act)
        tot["估算 GP%"] = _safe_ratio(t_gp, t_sales) if pd.notna(t_gp) else np.nan
        tot["全線估算 GMROI (含D001)"] = round(_safe_ratio(t_gp, t_full), 2) if pd.notna(t_gp) and t_full > 0 else np.nan
        tot["店舖估算 GMROI (對照)"] = round(_safe_ratio(t_gp, t_shop), 2) if pd.notna(t_gp) and t_shop > 0 else np.nan
        tot["銷售佔比 %"] = 1.0 if t_sales > 0 else np.nan
        tot["估算 GP 佔比 %"] = 1.0 if pd.notna(t_gp) and t_gp > 0 else np.nan
        tot["庫存成本佔比 %"] = 1.0 if t_full > 0 else np.nan
        tot["長尾佔活躍 %"] = _safe_ratio(tot.get(f"長尾 SKU 數 (最後{tail_pct_int}%)", 0), t_act)
        tot["長尾庫存佔比 %"] = _safe_ratio(tot.get("長尾現有庫存成本 (CM)", 0.0), t_active_cm)
        tot["建議精簡幅度 % (按上限)"] = _safe_ratio(tot.get("建議精簡 SKU 數 (按上限)", 0), t_act)
        if include_action_col == "mch2":
            tot["管理行動建議"] = ""
        elif include_action_col == "cross":
            tot["保留評估建議"] = ""

        out = pd.concat([out, pd.DataFrame([tot])], ignore_index=True)

    return out


def transform_sku_assortment(
    df: pd.DataFrame,
    *,
    progress_callback=None,
    shop_natures: list[str] | None = None,
    data_date: datetime.date | None = None,
    new_sku_days: int = 90,
    new_sku_buffer_pct: float = 0.12,
    core_pct: float = 0.80,
    knee_pct: float = 0.95,
    min_monthly_qty_per_shop: float = 1.0,
    min_gmroi: float = 1.0,
    protect_private_label: bool = True,
    pl_relax_factor: float = 0.5,
    must_carry_skus: set[str] | list[str] | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """執行公司級 SKU 理想數量與保留分析。

    回傳 ``(result_bundle, warnings)``，其中 ``result_bundle`` 包含：
    - ``sku_df``: 全公司每個 SKU 一列的保留建議明細
    - ``pl_compare_df``: Private Label vs 非 Private Label 兩大類對比
    - ``sst_df``: 按 Adj. SST 彙總
    - ``cate_df``: 按 Cate（Adj. MCH1）彙總（理想 SKU 數由 MCH2 精確加總）
    - ``mch2_df``: 按 MCH（MCH2）彙總
    - ``cross_df``: 按 MCH2 × Adj. SST 交叉彙總
    - ``stats``: 儀表板關鍵 KPI 與本次執行參數摘要
    """
    def _prog(p: float, msg: str):
        if progress_callback:
            progress_callback(p, msg)

    warnings: list[str] = []
    _prog(0.05, "清理來源資料並檢核欄位...")

    work = _clean_dataframe(df)
    avail = set(work.columns)

    sku_col = _resolve_column_name("SKU", avail)
    if sku_col is None:
        raise ValueError("來源檔案缺少必要欄位「SKU」，無法進行公司級 SKU 理想數量分析。")

    # 選填 Shop Nature 篩選
    nature_col = _resolve_column_name("Shop Nature", avail)
    if shop_natures and nature_col is not None:
        allowed = {str(x).strip() for x in shop_natures}
        work = work[work[nature_col].fillna("").astype(str).str.strip().isin(allowed)].copy()
        if work.empty:
            raise ValueError("套用所選 Shop Nature 篩選後沒有任何資料列，請調整篩選條件。")

    # 剔除空白 SKU
    sku_series = _cached_safe_sku_series(work[sku_col])
    blank_sku_cnt = int((sku_series == "").sum())
    if blank_sku_cnt > 0:
        warnings.append(f"來源檔有 {blank_sku_cnt:,} 列 SKU 空白，已略過不計入公司級分析。")
        work = work[sku_series != ""].copy()
        sku_series = sku_series[sku_series != ""]

    if work.empty:
        raise ValueError("清理後沒有有效的 SKU 資料列，無法執行分析。")

    work = work.copy()
    work["__sku__"] = sku_series.values

    # 時間視窗
    ref_date = _normalize_ref_date(data_date) if data_date is not None else (
        datetime.date.today() - datetime.timedelta(days=1)
    )
    window_info = _shop_simplify_net_sales_window(ref_date)
    window_days = max(int(window_info["total_days"]), 1)
    window_label = str(window_info["label"])
    ann_factor = 365.0 / float(window_days)

    # 參數正規化
    new_sku_days = max(0, int(new_sku_days))
    new_sku_buffer_pct = min(max(float(new_sku_buffer_pct), 0.0), 0.50)
    core_pct = min(max(float(core_pct), 0.50), 0.95)
    knee_pct = min(max(float(knee_pct), core_pct + 0.05), 0.99)
    min_monthly_qty_per_shop = max(0.0, float(min_monthly_qty_per_shop))
    min_gmroi = max(0.0, float(min_gmroi))
    pl_relax_factor = min(max(float(pl_relax_factor), 0.1), 1.0)
    mc_set = {str(x).strip() for x in (must_carry_skus or []) if str(x).strip()}

    # 偵測各欄位
    brand_col = _resolve_column_name("Brand", avail)
    buyer_col = _resolve_column_name("Buyer", avail)
    sst_col = _resolve_column_name("Adj. SST", avail)
    mch1_col = _resolve_column_name("Adj. MCH1", avail)
    mch2_col = _resolve_column_name("MCH2", avail)
    mc_col = _resolve_column_name("MC", avail)
    status_col = _resolve_column_name("Item Status", avail)
    launch_col = _resolve_column_name("Launch Date", avail)
    rp_col = _resolve_column_name("RP Type", avail)
    site_col = _resolve_column_name("Site Code", avail)
    item_shop_col = _resolve_column_name("Item_Shop", avail)
    sku_desc_col = _resolve_column_name("SKU Desc", avail)

    if sst_col is None:
        warnings.append("來源檔缺少「Adj. SST」欄，Adj. SST 歸類為「(空白)」，Private Label 識別將無命中。")
    if mch1_col is None:
        warnings.append("來源檔缺少「Adj. MCH1」欄，Cate 分組歸類為「(空白)」。")
    if mch2_col is None:
        warnings.append("來源檔缺少「MCH2」欄，將退回以 Adj. MCH1 作為 MCH 分組。")

    # 銷售與庫存欄位
    ns_m2_col = _resolve_column_name("Net Sales (M-2)", avail)
    ns_m1_col = _resolve_column_name("Net Sales (M-1)", avail)
    ns_cm_col = _resolve_column_name("Net Sales (CM - MTD)", avail)
    net_sales_complete = all(c is not None for c in (ns_m2_col, ns_m1_col, ns_cm_col))
    if not net_sales_complete:
        warnings.append(
            "來源檔缺少部分 Net Sales 欄（M-2／M-1／CM - MTD），將以現有 Net Sales 欄位合計計算；"
            "若全部缺失則估算 GP 與 GMROI 無法計算。"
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
            "來源檔缺少「Shop Stock Value (CM)／(LM)／(LLM)」金額欄（可能誤上傳了不含 Value 的版本），"
            "無法反推單位成本、估算 GP 與估算 GMROI。"
        )
    if d001_q_cm_col is None:
        warnings.append("來源檔缺少 D001 倉庫存貨欄（D001 Stock Qty (CM)），全線估算 GMROI 將等同店舖口徑。")

    _prog(0.25, "按 SKU 彙總全公司銷售、成本與庫存（含 D001）...")

    # 準備向量化數值欄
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

    # 店舖狀態旗標（向量化，大檔快速彙總）
    work["__is_rf__"] = (
        (work[rp_col].fillna("").astype(str).str.strip().str.upper() == "RF").astype("int32")
        if rp_col is not None
        else 0
    )
    work["__has_stock_90d__"] = (
        (work["__sh_q_llm__"] > 0) | (work["__sh_q_lm__"] > 0) | (work["__sh_q_cm__"] > 0)
    ).astype("int32")
    work["__has_stock_cm__"] = (work["__sh_q_cm__"] > 0).astype("int32")
    work["__has_sold__"] = (
        (work["__sq_p90d__"] > 0) | (work["__sq_period__"] > 0)
    ).astype("int32")

    # SKU 描述解析（先按 SKU 刪除重複後再解析，對 80 萬行大幅省時）
    if sku_desc_col is not None:
        work["__sku_desc_raw__"] = work[sku_desc_col].fillna("").astype(str).str.strip()
    elif item_shop_col is not None and site_col is not None:
        work["__sku_desc_raw__"] = ""
    else:
        work["__sku_desc_raw__"] = ""

    # 屬性欄位統一字串化（只取每個 SKU 首列有效值）
    def _clean_text_col(col_name: str | None, fallback: str = "(空白)") -> pd.Series:
        if col_name is None:
            return pd.Series(fallback, index=work.index, dtype="object")
        s = work[col_name].fillna("").astype(str).str.strip()
        return s.where((s != "") & (s.str.lower() != "nan"), fallback)

    work["__brand__"] = _clean_text_col(brand_col, "")
    work["__buyer__"] = _clean_text_col(buyer_col, "")
    work["__sst__"] = _clean_text_col(sst_col, "(空白)")
    work["__mch1__"] = _clean_text_col(mch1_col, "(空白)")
    work["__mch2__"] = _clean_text_col(mch2_col, "(空白)") if mch2_col is not None else work["__mch1__"]
    work["__mc__"] = _clean_text_col(mc_col, "")
    work["__status__"] = _clean_text_col(status_col, "")
    work["__launch__"] = work[launch_col] if launch_col is not None else pd.NaT

    # 1) 數值聚合（向量化 groupby，80 萬行約 0.5–1 秒）
    agg_dict: dict[str, Any] = {
        "__brand__": "first",
        "__buyer__": "first",
        "__sst__": "first",
        "__mch1__": "first",
        "__mch2__": "first",
        "__mc__": "first",
        "__status__": "first",
        "__launch__": "first",
        "__ns_m2__": "sum",
        "__ns_m1__": "sum",
        "__ns_cm__": "sum",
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
        # D001 倉庫存貨為 SKU 級數值（重複出現在每間店舖列），必取 max 而非 sum！
        "__d001_q_llm__": "max",
        "__d001_q_lm__": "max",
        "__d001_q_cm__": "max",
        "__is_rf__": "sum",
        "__has_stock_90d__": "sum",
        "__has_stock_cm__": "sum",
        "__has_sold__": "sum",
    }
    if site_col is not None:
        agg_dict[site_col] = "nunique"
    if sku_desc_col is not None:
        agg_dict["__sku_desc_raw__"] = "first"
    elif item_shop_col is not None and site_col is not None:
        agg_dict[item_shop_col] = "first"

    sku_agg = work.groupby("__sku__", sort=False).agg(agg_dict).reset_index()

    # 若來源沒有 SKU Desc 欄但有 Item_Shop + Site Code，只對已刪除重複的每個 SKU 解析一次
    if sku_desc_col is not None:
        sku_desc_series = sku_agg["__sku_desc_raw__"].fillna("").astype(str)
    elif item_shop_col is not None and site_col is not None:
        first_sites = work.groupby("__sku__", sort=False)[site_col].first().reindex(sku_agg["__sku__"]).values
        sku_desc_series = pd.Series(
            [
                _extract_sku_desc(item_s, site_c)
                for item_s, site_c in zip(sku_agg[item_shop_col].values, first_sites)
            ],
            index=sku_agg.index,
        )
    else:
        sku_desc_series = pd.Series("", index=sku_agg.index)

    # 2) Shop Nature 銷售分佈（找出各 SKU 主力 Nature 與跨 Nature 動銷數）
    _prog(0.45, "計算各 SKU 的 Shop Nature 覆蓋、單位成本與估算 GMROI...")
    if nature_col is not None:
        nat_clean = work[nature_col].fillna("").astype(str).str.strip()
        nat_clean = nat_clean.where(nat_clean != "", "(空白)")
        nat_metric = work["__ns_period__"].clip(lower=0.0) if (ns_m2_col or ns_m1_col or ns_cm_col) else work["__sq_period__"].clip(lower=0.0)
        nat_tbl = (
            pd.DataFrame({"__sku__": work["__sku__"].values, "__nat__": nat_clean.values, "__m__": nat_metric.values})
            .groupby(["__sku__", "__nat__"], sort=False)["__m__"]
            .sum()
            .unstack(fill_value=0.0)
        )
        nat_tbl = nat_tbl.reindex(sku_agg["__sku__"].values, fill_value=0.0)
        nat_total = nat_tbl.sum(axis=1)
        nat_active_cnt = (nat_tbl > 0).sum(axis=1).to_numpy()
        nat_max_val = nat_tbl.max(axis=1).to_numpy()
        nat_top_name = nat_tbl.idxmax(axis=1).where(nat_total > 0, "").to_numpy()
        nat_top_share = np.where(nat_total.to_numpy() > 0, nat_max_val / np.where(nat_total.to_numpy() > 0, nat_total.to_numpy(), 1.0), np.nan)
    else:
        nat_active_cnt = np.zeros(len(sku_agg), dtype="int32")
        nat_top_name = np.full(len(sku_agg), "", dtype="object")
        nat_top_share = np.full(len(sku_agg), np.nan, dtype="float64")

    # 3) 反推單位成本（CM → LM → LLM 優先，逐月成本可用時精準對齊）
    def _unit_cost(val_s: pd.Series, qty_s: pd.Series) -> np.ndarray:
        v = val_s.to_numpy(dtype="float64")
        q = qty_s.to_numpy(dtype="float64")
        return np.where((q > 0) & (v > 0), v / np.where(q > 0, q, 1.0), np.nan)

    cost_cm = _unit_cost(sku_agg["__sh_v_cm__"], sku_agg["__sh_q_cm__"])
    cost_lm = _unit_cost(sku_agg["__sh_v_lm__"], sku_agg["__sh_q_lm__"])
    cost_llm = _unit_cost(sku_agg["__sh_v_llm__"], sku_agg["__sh_q_llm__"])

    # 最新可用單位成本：CM → LM → LLM
    unit_cost = np.where(np.isfinite(cost_cm), cost_cm, np.where(np.isfinite(cost_lm), cost_lm, cost_llm))
    c_for_cm = np.where(np.isfinite(cost_cm), cost_cm, unit_cost)
    c_for_lm = np.where(np.isfinite(cost_lm), cost_lm, unit_cost)
    c_for_llm = np.where(np.isfinite(cost_llm), cost_llm, unit_cost)

    # 期間淨銷售與銷量（容許跨月退貨抵銷，下限 0）
    period_net_sales = sku_agg["__ns_period__"].to_numpy(dtype="float64").clip(min=0.0)
    period_sold_qty = sku_agg["__sq_period__"].to_numpy(dtype="float64").clip(min=0.0)
    sold_p90d = sku_agg["__sq_p90d__"].to_numpy(dtype="float64").clip(min=0.0)

    # 估算銷貨成本（Est. COGS）
    has_net_sales_any = any(c is not None for c in (ns_m2_col, ns_m1_col, ns_cm_col))
    if has_any_stock_value and has_net_sales_any:
        if monthly_sold_complete:
            raw_cogs = (
                sku_agg["__sq_m2__"].to_numpy(dtype="float64") * c_for_llm
                + sku_agg["__sq_m1__"].to_numpy(dtype="float64") * c_for_lm
                + sku_agg["__sq_cm__"].to_numpy(dtype="float64") * c_for_cm
            )
            # 若個別月份有退貨令總銷量 clip 到 0，COGS 亦對齊下限 0
            est_cogs = np.where(period_sold_qty <= 0, 0.0, np.clip(raw_cogs, 0.0, None))
        else:
            # 缺逐月 Sold Qty 時改用 P90D 按視窗日數折算
            est_cogs = (period_sold_qty * (float(window_days) / 90.0)) * unit_cost
        est_gp_period = np.where(np.isfinite(unit_cost), period_net_sales - est_cogs, np.nan)
        est_gp_pct = np.where((period_net_sales > 0) & np.isfinite(est_gp_period), est_gp_period / np.where(period_net_sales > 0, period_net_sales, 1.0), np.nan)
        ann_est_gp = est_gp_period * ann_factor
    else:
        est_gp_period = np.full(len(sku_agg), np.nan, dtype="float64")
        est_gp_pct = np.full(len(sku_agg), np.nan, dtype="float64")
        ann_est_gp = np.full(len(sku_agg), np.nan, dtype="float64")

    ann_net_sales = period_net_sales * ann_factor

    # 4) 平均庫存成本（Shop + D001，依實際存在月份快照取平均）
    shop_val_snaps: list[np.ndarray] = []
    d001_val_snaps: list[np.ndarray] = []
    if sh_v_llm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_llm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(
            np.where(np.isfinite(c_for_llm), sku_agg["__d001_q_llm__"].to_numpy(dtype="float64") * c_for_llm, 0.0)
        )
    if sh_v_lm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_lm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(
            np.where(np.isfinite(c_for_lm), sku_agg["__d001_q_lm__"].to_numpy(dtype="float64") * c_for_lm, 0.0)
        )
    if sh_v_cm_col is not None:
        shop_val_snaps.append(sku_agg["__sh_v_cm__"].to_numpy(dtype="float64"))
        d001_val_snaps.append(
            np.where(np.isfinite(c_for_cm), sku_agg["__d001_q_cm__"].to_numpy(dtype="float64") * c_for_cm, 0.0)
        )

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

    gmroi_full = np.where(
        (avg_full_val > 0) & np.isfinite(ann_est_gp),
        ann_est_gp / np.where(avg_full_val > 0, avg_full_val, 1.0),
        np.nan,
    )
    gmroi_shop = np.where(
        (avg_shop_val > 0) & np.isfinite(ann_est_gp),
        ann_est_gp / np.where(avg_shop_val > 0, avg_shop_val, 1.0),
        np.nan,
    )

    # 鋪貨與周轉指標
    total_shops = (
        sku_agg[site_col].to_numpy(dtype="int32")
        if site_col is not None
        else np.ones(len(sku_agg), dtype="int32")
    )
    rf_shops = sku_agg["__is_rf__"].to_numpy(dtype="int32")
    carrying_shops = sku_agg["__has_stock_90d__"].to_numpy(dtype="int32")
    cm_stock_shops = sku_agg["__has_stock_cm__"].to_numpy(dtype="int32")
    selling_shops = sku_agg["__has_sold__"].to_numpy(dtype="int32")

    sell_through_shop_rate = np.where(
        carrying_shops > 0,
        np.minimum(selling_shops / np.where(carrying_shops > 0, carrying_shops, 1.0), 1.0),
        np.nan,
    )
    months_in_window = float(window_days) / 30.0 if monthly_sold_complete else 3.0
    monthly_qty_total = period_sold_qty / max(months_in_window, 0.1)
    monthly_qty_per_shop = np.where(
        carrying_shops > 0,
        monthly_qty_total / np.where(carrying_shops > 0, carrying_shops, 1.0),
        0.0,
    )
    cm_full_qty = sku_agg["__sh_q_cm__"].to_numpy(dtype="float64") + sku_agg["__d001_q_cm__"].to_numpy(dtype="float64")
    daily_qty = period_sold_qty / (float(window_days) if monthly_sold_complete else 90.0)
    full_turnday = np.where(daily_qty > 0, cm_full_qty / np.where(daily_qty > 0, daily_qty, 1.0), np.nan)

    # 5) 新品保護與 Private Label / Discontinued / Must Carry 判定
    is_pl = _is_private_label_series(sku_agg["__sst__"]).to_numpy()
    is_disc = (sku_agg["__status__"].str.strip().str.lower() == "discontinued").to_numpy()
    is_must_carry = sku_agg["__sku__"].isin(mc_set).to_numpy()

    if launch_col is not None and new_sku_days > 0:
        parsed_launch = _parse_launch_dates(sku_agg["__launch__"])
        ref_ts = pd.Timestamp(ref_date)
        age_days = (ref_ts - parsed_launch).dt.days
        is_new_sku = (age_days.notna() & (age_days >= 0) & (age_days <= new_sku_days)).to_numpy()
        launch_str = parsed_launch.dt.strftime("%Y-%m-%d").fillna("")
    else:
        is_new_sku = np.zeros(len(sku_agg), dtype=bool)
        launch_str = pd.Series("", index=sku_agg.index)

    # 組裝 SKU 明細表（尚未寫入 Pareto 與分級）
    sku_df = pd.DataFrame({
        "SKU": sku_agg["__sku__"].values,
        "Brand": sku_agg["__brand__"].values,
        "SKU Desc": sku_desc_series.values,
        "Buyer": sku_agg["__buyer__"].values,
        "Adj. SST": sku_agg["__sst__"].values,
        "是否 Private Label": np.where(is_pl, "是", "否"),
        "Adj. MCH1": sku_agg["__mch1__"].values,
        "MCH2": sku_agg["__mch2__"].values,
        "MC": sku_agg["__mc__"].values,
        "Item Status": sku_agg["__status__"].values,
        "Launch Date": launch_str.values,
        "是否新品保護": np.where(is_new_sku, f"是 (≤{new_sku_days}日)", "否"),
        "總列出店舖數": total_shops,
        "RF 店舖數": rf_shops,
        "有貨店舖數": carrying_shops,
        "現有貨店舖數 (CM)": cm_stock_shops,
        "動銷店舖數": selling_shops,
        "動銷店舖率": sell_through_shop_rate,
        "店均月銷量": np.round(monthly_qty_per_shop, 2),
        "主力 Shop Nature": nat_top_name,
        "主力 Nature 銷售佔比": nat_top_share,
        "跨 Nature 動銷數": nat_active_cnt,
        "期間銷量": np.round(period_sold_qty, 0),
        "Sold Qty (P90D)": np.round(sold_p90d, 0),
        "期間 Net Sales": np.round(period_net_sales, 2),
        "年化 Net Sales": np.round(ann_net_sales, 2),
        "反推單位成本": np.round(unit_cost, 2),
        "期間估算 GP": np.round(est_gp_period, 2),
        "年化估算 GP": np.round(ann_est_gp, 2),
        "估算 GP%": est_gp_pct,
        "平均店舖庫存成本": np.round(avg_shop_val, 2),
        "平均D001庫存成本": np.round(avg_d001_val, 2),
        "平均全線庫存成本 (含D001)": np.round(avg_full_val, 2),
        "現有全線庫存成本 (CM)": np.round(cm_full_val, 2),
        "現有店舖庫存件數 (CM)": np.round(sku_agg["__sh_q_cm__"].to_numpy(dtype="float64"), 0),
        "現有D001庫存件數 (CM)": np.round(sku_agg["__d001_q_cm__"].to_numpy(dtype="float64"), 0),
        "全線周轉天數": np.round(full_turnday, 1),
        "全線估算 GMROI (含D001)": np.round(gmroi_full, 2),
        "店舖估算 GMROI (對照)": np.round(gmroi_shop, 2),
    })

    # 6) 於每個 MCH2 內對活躍 SKU 計算 Pareto（銷售額 & 估算毛利）及各 MCH2 的 GP% 中位數
    _prog(0.62, "於各 MCH2 計算 Pareto 效率分界與 SKU 保留分級...")
    active_idx = sku_df.index[~is_disc]
    active_view = sku_df.loc[active_idx]

    core_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    core_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_sales_flags = pd.Series(False, index=sku_df.index, dtype=bool)
    knee_gp_flags = pd.Series(False, index=sku_df.index, dtype=bool)

    gp_metric = "期間估算 GP" if active_view["期間估算 GP"].notna().any() else "期間銷量"
    core_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "期間 Net Sales", core_pct)
    core_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", gp_metric, core_pct)
    knee_sales_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", "期間 Net Sales", knee_pct)
    knee_gp_flags.loc[active_idx] = _compute_pareto_flags(active_view, "MCH2", gp_metric, knee_pct)

    mch2_median_gp_pct = (
        active_view.groupby("MCH2", sort=False)["估算 GP%"]
        .median()
        .reindex(sku_df["MCH2"].values)
        .to_numpy(dtype="float64")
    )

    # 逐 SKU 判定唯一保留分級與原因
    tiers = np.empty(len(sku_df), dtype="object")
    reasons = np.empty(len(sku_df), dtype="object")

    cs_arr = core_sales_flags.to_numpy()
    cg_arr = core_gp_flags.to_numpy()
    ks_arr = knee_sales_flags.to_numpy()
    kg_arr = knee_gp_flags.to_numpy()
    in_knee = ks_arr | kg_arr

    core_pct_int = int(round(core_pct * 100))
    knee_pct_int = int(round(knee_pct * 100))

    for i in range(len(sku_df)):
        if is_disc[i]:
            tiers[i] = _ASSORT_TIER_DISCONTINUED
            reasons[i] = "Item Status 為 Discontinued，不計入理想 SKU，建議清理餘貨"
            continue
        if is_must_carry[i]:
            tiers[i] = _ASSORT_TIER_MUST_CARRY
            reasons[i] = "列於公司 Must Carry 清單，強制保留"
            continue
        if is_new_sku[i]:
            tiers[i] = _ASSORT_TIER_NEW
            reasons[i] = f"上市不滿 {new_sku_days} 日，處於新品保護觀察期"
            continue

        pl_i = bool(is_pl[i])
        eff_min_qty = min_monthly_qty_per_shop * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)
        eff_min_gmroi = min_gmroi * (pl_relax_factor if (protect_private_label and pl_i) else 1.0)

        g_val = gmroi_full[i]
        has_g = bool(np.isfinite(g_val))
        gmroi_ok = (g_val >= eff_min_gmroi) if has_g else True
        qty_ok = monthly_qty_per_shop[i] >= eff_min_qty
        has_sales = (period_net_sales[i] > 0) or (period_sold_qty[i] > 0)

        # 1. 核心保留：MCH2 內銷售額或估算毛利 Top core_pct 且 GMROI 達標（或無成本資料）
        if (cs_arr[i] or cg_arr[i]) and has_sales and gmroi_ok:
            tiers[i] = _ASSORT_TIER_CORE
            parts = []
            if cs_arr[i]:
                parts.append(f"金額 Top {core_pct_int}%")
            if cg_arr[i]:
                parts.append(f"毛利 Top {core_pct_int}%")
            if has_g:
                parts.append(f"全線 GMROI {g_val:.2f} 達標")
            reasons[i] = "MCH2 內核心主力（" + "、".join(parts) + "）"
            continue

        # 2. 高毛利／PL 策略保護
        gp_i = est_gp_pct[i]
        med_gp_i = mch2_median_gp_pct[i]
        pl_protected = (
            protect_private_label
            and pl_i
            and has_sales
            and (qty_ok or gmroi_ok)
            and in_knee[i]
        )
        high_gp_protected = (
            in_knee[i]
            and has_sales
            and np.isfinite(gp_i)
            and np.isfinite(med_gp_i)
            and gp_i >= med_gp_i
            and has_g
            and g_val >= min_gmroi * 1.2
        )
        if pl_protected or high_gp_protected:
            tiers[i] = _ASSORT_TIER_PL_HIGH_GP
            if pl_protected:
                reasons[i] = "Private Label 策略保護（放寬門檻後達標，高毛利差異化品項）"
            else:
                reasons[i] = f"毛利率（{gp_i * 100:.1f}%）高於同 MCH2 中位數且全線 GMROI（{g_val:.2f}）優良"
            continue

        # 3. 區域／Nature 限定：單一 Shop Nature 佔銷售 >= 80%，且在該區有持續動銷
        nat_share_i = nat_top_share[i]
        if (
            in_knee[i]
            and has_sales
            and np.isfinite(nat_share_i)
            and nat_share_i >= 0.80
            and nat_top_name[i]
            and (selling_shops[i] >= 2 or qty_ok)
        ):
            tiers[i] = _ASSORT_TIER_REGIONAL
            reasons[i] = f"銷售集中於 {nat_top_name[i]}（佔 {nat_share_i * 100:.0f}%），建議縮減鋪貨改作區域限定"
            continue

        # 4. 觀察優化：在 Top knee_pct 內但未達核心／GMROI 或店均銷量不足
        if in_knee[i] and has_sales:
            tiers[i] = _ASSORT_TIER_WATCH
            if (cs_arr[i] or cg_arr[i]) and has_g and not gmroi_ok:
                reasons[i] = f"雖入 Top {core_pct_int}% 但全線 GMROI（{g_val:.2f}）低於門檻（{eff_min_gmroi:.2f}），需檢討庫存或毛利"
            else:
                reasons[i] = f"位於 Top {core_pct_int}%–{knee_pct_int}% 過渡區，建議縮減鋪貨店數或檢討周轉"
            continue

        # 5. 長尾精簡候選：最後 5% 或成熟零銷售
        tiers[i] = _ASSORT_TIER_TAIL
        if not has_sales:
            reasons[i] = "成熟 SKU 期間零銷售，建議列為精簡淘汰候選"
        else:
            reasons[i] = f"落於 MCH2 最後 {100 - knee_pct_int}% 長尾（金額與毛利皆未入 Top {knee_pct_int}%），建議精簡"

    sku_df.insert(12, "保留分級", tiers)
    sku_df.insert(13, "保留／精簡原因", reasons)
    sku_df[f"MCH2 金額 Top {core_pct_int}%"] = np.where(cs_arr, "是", "否")
    sku_df[f"MCH2 毛利 Top {core_pct_int}%"] = np.where(cg_arr, "是", "否")
    sku_df[f"MCH2 效率分界 Top {knee_pct_int}%"] = np.where(in_knee, "是", "否")

    # 按保留分級優先順序＋年化 Net Sales 降序排列
    tier_rank = {t: idx for idx, t in enumerate(_ASSORT_TIER_ORDER)}
    sku_df["__tr__"] = sku_df["保留分級"].map(tier_rank).fillna(99)
    sku_df = sku_df.sort_values(["__tr__", "年化 Net Sales"], ascending=[True, False], kind="mergesort").drop(columns=["__tr__"]).reset_index(drop=True)

    # 7) 產生各維度彙總表（優先順序：Private Label對比 → Adj. SST → Cate(Adj. MCH1) → MCH(MCH2) → MCH2×Adj. SST）
    _prog(0.78, "產生 Adj. SST、Cate (Adj. MCH1)、MCH (MCH2) 與交叉彙總表...")

    # 先算 MCH2，取得每個 (Adj. MCH1, MCH2) 的理想 SKU 上下限，再供 Cate 精確加總
    mch2_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1", "MCH2"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
    )
    mch2_targets: dict[tuple[str, str], tuple[int, int]] = {}
    if not mch2_df.empty:
        for _, r in mch2_df.iterrows():
            if r["Adj. MCH1"] == "總計":
                continue
            mch2_targets[(str(r["Adj. MCH1"]), str(r["MCH2"]))] = (
                int(r["建議理想 SKU 下限"]),
                int(r["建議理想 SKU 上限"]),
            )

    cate_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        mch2_targets=mch2_targets,
        include_pl_flag=False,
        include_pl_counts=True,
        include_action_col="mch2",
    )

    sst_df = _build_group_summary(
        sku_df,
        ["Adj. SST"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=True,
        include_pl_counts=False,
        include_action_col=None,
    )

    # Private Label vs 非 Private Label 兩大類對比表
    sku_pl_tagged = sku_df.copy()
    sku_pl_tagged["Private Label 分類"] = np.where(
        sku_pl_tagged["是否 Private Label"] == "是",
        "Private Label（自家品牌）",
        "非 Private Label（代理／其他）",
    )
    pl_compare_df = _build_group_summary(
        sku_pl_tagged,
        ["Private Label 分類"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=False,
        include_pl_counts=False,
        include_action_col=None,
    )

    cross_df = _build_group_summary(
        sku_df,
        ["Adj. MCH1", "MCH2", "Adj. SST"],
        core_pct=core_pct,
        knee_pct=knee_pct,
        new_sku_buffer_pct=new_sku_buffer_pct,
        min_gmroi=min_gmroi,
        include_pl_flag=True,
        include_pl_counts=False,
        include_action_col="cross",
    )

    # 8) Shop Nature 結構分析（Tourist / Mix / Non Tourist 總覽、Nature × MCH2、區域／Nature限定錯配庫存清單）
    _prog(0.88, "計算 Shop Nature 總覽、Nature × MCH2 寬度與區域限定錯配庫存...")
    nature_order = {"Tourist": 0, "Mix": 1, "Non Tourist": 2}
    if nature_col is not None:
        nat_s = work[nature_col].fillna("").astype(str).str.strip()
        nat_s = nat_s.where(nat_s != "", "(空白)")
        work["__nat__"] = nat_s.values

        # 各 Shop Nature 的店舖數
        nat_site_cnts = (
            work.groupby("__nat__", sort=False)[site_col].nunique().to_dict()
            if site_col is not None
            else {n: 1 for n in work["__nat__"].unique()}
        )

        # (Shop Nature, SKU) 層級聚合
        nat_sku_agg = work.groupby(["__nat__", "__sku__"], sort=False).agg(
            ns_period=("__ns_period__", "sum"),
            sq_period=("__sq_period__", "sum"),
            sh_v_llm=("__sh_v_llm__", "sum"),
            sh_v_lm=("__sh_v_lm__", "sum"),
            sh_v_cm=("__sh_v_cm__", "sum"),
            carry_shops=("__has_stock_90d__", "sum"),
            cm_shops=("__has_stock_cm__", "sum"),
            sell_shops=("__has_sold__", "sum"),
            rf_shops=("__is_rf__", "sum"),
        ).reset_index()

        # 帶入 SKU 層級屬性與單位成本
        sku_meta = sku_df[[
            "SKU", "Brand", "SKU Desc", "Buyer", "Adj. SST", "是否 Private Label",
            "Adj. MCH1", "MCH2", "保留分級", "反推單位成本", "主力 Shop Nature",
            "主力 Nature 銷售佔比", "全線估算 GMROI (含D001)",
        ]].copy()
        nat_sku = nat_sku_agg.merge(sku_meta, left_on="__sku__", right_on="SKU", how="left")

        nat_sku["ns_period"] = nat_sku["ns_period"].clip(lower=0.0)
        nat_sku["sq_period"] = nat_sku["sq_period"].clip(lower=0.0)
        nat_sku["ann_sales"] = nat_sku["ns_period"] * ann_factor

        uc_arr = pd.to_numeric(nat_sku["反推單位成本"], errors="coerce").to_numpy(dtype="float64")
        if has_any_stock_value and has_net_sales_any:
            nat_gp_period = np.where(
                np.isfinite(uc_arr),
                nat_sku["ns_period"].to_numpy(dtype="float64") - nat_sku["sq_period"].to_numpy(dtype="float64") * uc_arr,
                np.nan,
            )
            nat_sku["gp_period"] = nat_gp_period
            nat_sku["ann_gp"] = nat_gp_period * ann_factor
        else:
            nat_sku["gp_period"] = np.nan
            nat_sku["ann_gp"] = np.nan

        # 該 Nature 平均店舖庫存成本
        snap_cols = []
        if sh_v_llm_col is not None:
            snap_cols.append("sh_v_llm")
        if sh_v_lm_col is not None:
            snap_cols.append("sh_v_lm")
        if sh_v_cm_col is not None:
            snap_cols.append("sh_v_cm")
        nat_sku["avg_shop_val"] = nat_sku[snap_cols].mean(axis=1) if snap_cols else 0.0
        nat_sku["is_active"] = (
            (nat_sku["保留分級"] != _ASSORT_TIER_DISCONTINUED)
            & ((nat_sku["carry_shops"] > 0) | (nat_sku["ns_period"] > 0) | (nat_sku["sq_period"] > 0))
        )

        # (A) Shop Nature × MCH2 明細表
        nm_rows: list[dict[str, Any]] = []
        nat_ideal_totals: dict[str, int] = {}
        buf_mult = 1.0 + float(new_sku_buffer_pct)
        gp_col_nat = "gp_period" if nat_sku["gp_period"].notna().any() else "sq_period"

        for (nat_name, mch1_v, mch2_v), g in nat_sku.groupby(["__nat__", "Adj. MCH1", "MCH2"], sort=False):
            act_g = g[g["is_active"]]
            act_cnt = int(len(act_g))
            if act_cnt == 0 and float(g["ann_sales"].sum()) == 0.0:
                continue
            n_sites = max(int(nat_site_cnts.get(nat_name, 1)), 1)
            avg_carry_per_shop = float(act_g["carry_shops"].sum()) / n_sites
            top_core_s = _agg_pareto_count(act_g, "ns_period", core_pct)
            f_cs = _compute_pareto_flags(act_g, None, "ns_period", core_pct)
            f_cg = _compute_pareto_flags(act_g, None, gp_col_nat, core_pct)
            core_union_cnt = int((f_cs | f_cg).sum())
            f_ks = _compute_pareto_flags(act_g, None, "ns_period", knee_pct)
            f_kg = _compute_pareto_flags(act_g, None, gp_col_nat, knee_pct)
            top_knee_cnt = int((f_ks | f_kg).sum())

            ideal_nat = int(math.ceil(core_union_cnt * buf_mult)) if core_union_cnt > 0 else 0
            cut_nat = max(0, act_cnt - ideal_nat)
            nat_ideal_totals[nat_name] = nat_ideal_totals.get(nat_name, 0) + ideal_nat

            ann_s = float(g["ann_sales"].sum())
            has_g = g["ann_gp"].notna().any()
            ann_g = float(g["ann_gp"].fillna(0.0).sum()) if has_g else np.nan
            avg_sv = float(g["avg_shop_val"].sum())
            dom_cnt = int(((act_g["主力 Shop Nature"] == nat_name) & (act_g["主力 Nature 銷售佔比"] >= 0.80)).sum())

            nm_rows.append({
                "Shop Nature": nat_name,
                "Adj. MCH1": mch1_v,
                "MCH2": mch2_v,
                "店舖數": n_sites,
                "該區活躍 SKU 數": act_cnt,
                "店均 Carry SKU 數": round(avg_carry_per_shop, 1),
                f"Top {core_pct_int}% 金額 SKU 數": top_core_s,
                f"Top {knee_pct_int}% 效率分界 SKU 數": top_knee_cnt,
                "該區建議理想 SKU 數": ideal_nat,
                "建議精簡 SKU 數": cut_nat,
                "建議精簡幅度 %": _safe_ratio(cut_nat, act_cnt),
                "主力限定本區 SKU 數": dom_cnt,
                "年化 Net Sales": round(ann_s, 2),
                "年化估算 GP": round(ann_g, 2) if pd.notna(ann_g) else np.nan,
                "估算 GP%": _safe_ratio(ann_g, ann_s) if has_g else np.nan,
                "平均店舖庫存成本": round(avg_sv, 2),
                "店舖估算 GMROI": round(_safe_ratio(ann_g, avg_sv), 2) if has_g and avg_sv > 0 else np.nan,
            })

        nature_mch2_df = pd.DataFrame(nm_rows)
        if not nature_mch2_df.empty:
            nature_mch2_df["__no__"] = nature_mch2_df["Shop Nature"].map(lambda x: nature_order.get(x, 99))
            nature_mch2_df = nature_mch2_df.sort_values(
                ["__no__", "年化 Net Sales"], ascending=[True, False], kind="mergesort"
            ).drop(columns=["__no__"]).reset_index(drop=True)

        # (B) Shop Nature 總覽表
        tot_nat_sales = float(nat_sku["ann_sales"].sum())
        tot_nat_gp = float(nat_sku["ann_gp"].fillna(0.0).sum()) if nat_sku["ann_gp"].notna().any() else np.nan
        tot_nat_stock = float(nat_sku["avg_shop_val"].sum())

        ns_rows: list[dict[str, Any]] = []
        for nat_name, g in nat_sku.groupby("__nat__", sort=False):
            act_g = g[g["is_active"]]
            act_cnt = int(len(act_g))
            n_sites = max(int(nat_site_cnts.get(nat_name, 1)), 1)
            avg_carry_per_shop = float(act_g["carry_shops"].sum()) / n_sites
            pl_act = int((act_g["是否 Private Label"] == "是").sum())
            top_core_s = _agg_pareto_count(act_g, "ns_period", core_pct)
            f_ks = _compute_pareto_flags(act_g, None, "ns_period", knee_pct)
            f_kg = _compute_pareto_flags(act_g, None, gp_col_nat, knee_pct)
            top_knee_cnt = int((f_ks | f_kg).sum())
            ideal_n = int(nat_ideal_totals.get(nat_name, 0))
            cut_n = max(0, act_cnt - ideal_n)
            dom_cnt = int(((act_g["主力 Shop Nature"] == nat_name) & (act_g["主力 Nature 銷售佔比"] >= 0.80)).sum())

            ann_s = float(g["ann_sales"].sum())
            has_g = g["ann_gp"].notna().any()
            ann_g = float(g["ann_gp"].fillna(0.0).sum()) if has_g else np.nan
            avg_sv = float(g["avg_shop_val"].sum())

            ns_rows.append({
                "Shop Nature": nat_name,
                "店舖數": n_sites,
                "該區活躍 SKU 數": act_cnt,
                "店均 Carry SKU 數": round(avg_carry_per_shop, 1),
                "Private Label 活躍數": pl_act,
                f"Top {core_pct_int}% 金額 SKU 數": top_core_s,
                f"Top {knee_pct_int}% 效率分界 SKU 數": top_knee_cnt,
                "該區建議理想 SKU 數": ideal_n,
                "建議精簡 SKU 數": cut_n,
                "建議精簡幅度 %": _safe_ratio(cut_n, act_cnt),
                "主力限定本區 SKU 數": dom_cnt,
                "年化 Net Sales": round(ann_s, 2),
                "年化估算 GP": round(ann_g, 2) if pd.notna(ann_g) else np.nan,
                "估算 GP%": _safe_ratio(ann_g, ann_s) if has_g else np.nan,
                "平均店舖庫存成本": round(avg_sv, 2),
                "店舖估算 GMROI": round(_safe_ratio(ann_g, avg_sv), 2) if has_g and avg_sv > 0 else np.nan,
                "銷售佔比 %": _safe_ratio(ann_s, tot_nat_sales),
                "估算 GP 佔比 %": _safe_ratio(ann_g, tot_nat_gp) if has_g and pd.notna(tot_nat_gp) and tot_nat_gp > 0 else np.nan,
                "店舖庫存佔比 %": _safe_ratio(avg_sv, tot_nat_stock),
            })

        nature_summary_df = pd.DataFrame(ns_rows)
        if not nature_summary_df.empty:
            nature_summary_df["__no__"] = nature_summary_df["Shop Nature"].map(lambda x: nature_order.get(x, 99))
            nature_summary_df = nature_summary_df.sort_values("__no__", kind="mergesort").drop(columns=["__no__"]).reset_index(drop=True)

        # (C) 區域／Nature限定 SKU 與錯配庫存清單（主力 Nature 佔銷售 >= 80% 的活躍 SKU）
        dom_skus = sku_df[
            (sku_df["保留分級"] != _ASSORT_TIER_DISCONTINUED)
            & sku_df["主力 Nature 銷售佔比"].notna()
            & (sku_df["主力 Nature 銷售佔比"] >= 0.80)
            & (sku_df["主力 Shop Nature"] != "")
        ].copy()

        if not dom_skus.empty:
            dom_set = set(dom_skus["SKU"].values)
            sub_ns = nat_sku[nat_sku["SKU"].isin(dom_set)]
            # 各 Nature 銷售額透視
            piv_sales = sub_ns.pivot_table(index="SKU", columns="__nat__", values="ns_period", aggfunc="sum", fill_value=0.0)
            is_main = sub_ns["__nat__"] == sub_ns["主力 Shop Nature"]
            main_shops_s = sub_ns[is_main].groupby("SKU")["cm_shops"].sum()
            other_shops_s = sub_ns[~is_main].groupby("SKU")["cm_shops"].sum()
            other_val_cm_s = sub_ns[~is_main].groupby("SKU")["sh_v_cm"].sum()

            reg_rows: list[dict[str, Any]] = []
            for _, sr in dom_skus.iterrows():
                sk = sr["SKU"]
                main_n = sr["主力 Shop Nature"]
                m_sh = int(main_shops_s.get(sk, 0))
                o_sh = int(other_shops_s.get(sk, 0))
                o_val = round(float(other_val_cm_s.get(sk, 0.0)), 2)
                t_s = round(float(piv_sales.loc[sk, "Tourist"]), 2) if (sk in piv_sales.index and "Tourist" in piv_sales.columns) else 0.0
                mx_s = round(float(piv_sales.loc[sk, "Mix"]), 2) if (sk in piv_sales.index and "Mix" in piv_sales.columns) else 0.0
                nt_s = round(float(piv_sales.loc[sk, "Non Tourist"]), 2) if (sk in piv_sales.index and "Non Tourist" in piv_sales.columns) else 0.0
                if o_sh > 0:
                    action_txt = f"集中保留於 {main_n}，逐步退出其他 Nature {o_sh} 間店舖（可釋放庫存 ${o_val:,.0f}）"
                else:
                    action_txt = f"已集中於 {main_n} 鋪貨，維持區域限定"
                reg_rows.append({
                    "SKU": sk,
                    "Brand": sr["Brand"],
                    "SKU Desc": sr["SKU Desc"],
                    "Buyer": sr["Buyer"],
                    "Adj. SST": sr["Adj. SST"],
                    "是否 Private Label": sr["是否 Private Label"],
                    "Adj. MCH1": sr["Adj. MCH1"],
                    "MCH2": sr["MCH2"],
                    "保留分級": sr["保留分級"],
                    "主力 Shop Nature": main_n,
                    "主力 Nature 銷售佔比": sr["主力 Nature 銷售佔比"],
                    "Tourist 期間銷售": t_s,
                    "Mix 期間銷售": mx_s,
                    "Non Tourist 期間銷售": nt_s,
                    "主力 Nature 現有貨店數": m_sh,
                    "其他 Nature 現有貨店數": o_sh,
                    "其他 Nature 現有庫存成本 (CM)": o_val,
                    "全線估算 GMROI (含D001)": sr["全線估算 GMROI (含D001)"],
                    "建議鋪貨行動": action_txt,
                })
            regional_sku_df = pd.DataFrame(reg_rows).sort_values(
                ["其他 Nature 現有庫存成本 (CM)", "主力 Nature 銷售佔比"],
                ascending=[False, False],
                kind="mergesort",
            ).reset_index(drop=True)
        else:
            regional_sku_df = pd.DataFrame()
    else:
        nature_summary_df = pd.DataFrame()
        nature_mch2_df = pd.DataFrame()
        regional_sku_df = pd.DataFrame()

    # 全公司關鍵統計 KPI（直接取 Cate 總計列以保證 100% 一致）
    cate_tot = cate_df.iloc[-1] if not cate_df.empty else {}
    active_total = int(cate_tot.get("現有活躍 SKU 數", 0)) if len(cate_tot) else 0
    ideal_lo_total = int(cate_tot.get("建議理想 SKU 下限", 0)) if len(cate_tot) else 0
    ideal_hi_total = int(cate_tot.get("建議理想 SKU 上限", 0)) if len(cate_tot) else 0
    cut_hi_total = int(cate_tot.get("建議精簡 SKU 數 (按上限)", 0)) if len(cate_tot) else 0
    tail_cnt_total = int((sku_df["保留分級"] == _ASSORT_TIER_TAIL).sum())
    tail_stock_total = float(sku_df.loc[sku_df["保留分級"] == _ASSORT_TIER_TAIL, "現有全線庫存成本 (CM)"].fillna(0.0).sum())
    pl_active_total = int(((sku_df["是否 Private Label"] == "是") & (sku_df["保留分級"] != _ASSORT_TIER_DISCONTINUED)).sum())
    regional_cnt_total = int(len(regional_sku_df))
    regional_misalloc_stock = float(regional_sku_df["其他 Nature 現有庫存成本 (CM)"].fillna(0.0).sum()) if not regional_sku_df.empty else 0.0

    # Private Label 與非 PL 的毛利率／GMROI 速覽
    pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("Private Label")]
    non_pl_row = pl_compare_df[pl_compare_df["Private Label 分類"].str.startswith("非 Private Label")]

    stats = {
        "total_skus": int(len(sku_df)),
        "active_skus": active_total,
        "discontinued_skus": int((sku_df["保留分級"] == _ASSORT_TIER_DISCONTINUED).sum()),
        "pl_active_skus": pl_active_total,
        "ideal_lo": ideal_lo_total,
        "ideal_hi": ideal_hi_total,
        "cut_by_hi": cut_hi_total,
        "cut_pct_hi": _safe_ratio(cut_hi_total, active_total),
        "tail_skus": tail_cnt_total,
        "tail_stock_cm": round(tail_stock_total, 2),
        "regional_skus": regional_cnt_total,
        "regional_misalloc_stock_cm": round(regional_misalloc_stock, 2),
        "ann_net_sales": float(cate_tot.get("年化 Net Sales", 0.0)) if len(cate_tot) else 0.0,
        "ann_est_gp": float(cate_tot.get("年化估算 GP", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("年化估算 GP")) else np.nan,
        "est_gp_pct": float(cate_tot.get("估算 GP%", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("估算 GP%")) else np.nan,
        "gmroi_full": float(cate_tot.get("全線估算 GMROI (含D001)", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("全線估算 GMROI (含D001)")) else np.nan,
        "gmroi_shop": float(cate_tot.get("店舖估算 GMROI (對照)", np.nan)) if len(cate_tot) and pd.notna(cate_tot.get("店舖估算 GMROI (對照)")) else np.nan,
        "avg_full_stock": float(cate_tot.get("平均全線庫存成本 (含D001)", 0.0)) if len(cate_tot) else 0.0,
        "pl_gp_pct": float(pl_row["估算 GP%"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["估算 GP%"].iloc[0]) else np.nan,
        "pl_gmroi_full": float(pl_row["全線估算 GMROI (含D001)"].iloc[0]) if not pl_row.empty and pd.notna(pl_row["全線估算 GMROI (含D001)"].iloc[0]) else np.nan,
        "non_pl_gp_pct": float(non_pl_row["估算 GP%"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["估算 GP%"].iloc[0]) else np.nan,
        "non_pl_gmroi_full": float(non_pl_row["全線估算 GMROI (含D001)"].iloc[0]) if not non_pl_row.empty and pd.notna(non_pl_row["全線估算 GMROI (含D001)"].iloc[0]) else np.nan,
        "tier_counts": {t: int((sku_df["保留分級"] == t).sum()) for t in _ASSORT_TIER_ORDER},
        "window_label": window_label,
        "window_days": window_days,
        "ref_date": ref_date.strftime("%Y-%m-%d"),
        "new_sku_days": new_sku_days,
        "new_sku_buffer_pct": new_sku_buffer_pct,
        "core_pct": core_pct,
        "knee_pct": knee_pct,
        "min_monthly_qty_per_shop": min_monthly_qty_per_shop,
        "min_gmroi": min_gmroi,
        "protect_private_label": protect_private_label,
        "pl_relax_factor": pl_relax_factor,
        "must_carry_count": len(mc_set),
        "shop_natures": list(shop_natures) if shop_natures else None,
        "has_gp_data": bool(has_any_stock_value and has_net_sales_any),
        "has_d001_data": bool(d001_q_cm_col is not None),
        "stock_snapshots_used": len(shop_val_snaps),
        "n_sst": int(sst_df["Adj. SST"].nunique() - 1) if len(sst_df) > 1 else 0,
        "n_cate": int(cate_df["Adj. MCH1"].nunique() - 1) if len(cate_df) > 1 else 0,
        "n_mch2": int(len(mch2_df) - 1) if len(mch2_df) > 1 else 0,
    }

    _prog(1.0, "Shop Nature SKU 結構分析完成！")
    return {
        "nature_summary_df": nature_summary_df,
        "nature_mch2_df": nature_mch2_df,
        "regional_sku_df": regional_sku_df,
        "sku_df": sku_df,
        "pl_compare_df": pl_compare_df,
        "sst_df": sst_df,
        "cate_df": cate_df,
        "mch2_df": mch2_df,
        "cross_df": cross_df,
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
_PL_FILL = PatternFill("solid", start_color="FFC000")
_GMROI_GOOD_FILL = PatternFill("solid", start_color="C6EFCE")
_GMROI_LOW_FILL = PatternFill("solid", start_color="FFC7CE")
_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

_TIER_FILLS = {
    _ASSORT_TIER_MUST_CARRY: PatternFill("solid", start_color="BDD7EE"),
    _ASSORT_TIER_CORE: PatternFill("solid", start_color="C6EFCE"),
    _ASSORT_TIER_PL_HIGH_GP: PatternFill("solid", start_color="FFE699"),
    _ASSORT_TIER_REGIONAL: PatternFill("solid", start_color="E2EFDA"),
    _ASSORT_TIER_NEW: PatternFill("solid", start_color="DDEBF7"),
    _ASSORT_TIER_WATCH: PatternFill("solid", start_color="FCE4D6"),
    _ASSORT_TIER_TAIL: PatternFill("solid", start_color="FFC7CE"),
    _ASSORT_TIER_DISCONTINUED: PatternFill("solid", start_color="D9D9D9"),
}


def _col_num_fmt(col_name: str) -> str | None:
    if col_name.endswith("%") or "佔比" in col_name or "率" in col_name:
        return "0.0%"
    if "GMROI" in col_name or col_name in ("店均月銷量", "反推單位成本"):
        return "#,##0.00"
    if "周轉天數" in col_name or col_name == "店均 Carry SKU 數":
        return "#,##0.0"
    if any(k in col_name for k in ("Net Sales", "估算 GP", "庫存成本", "期間銷售")):
        return "#,##0"
    if any(k in col_name for k in ("SKU 數", "活躍數", "店舖數", "店數", "銷量", "件數", "Sold Qty", "下限", "上限", "動銷數")) or col_name in _ASSORT_TIER_ORDER:
        return "#,##0"
    return None


def _write_styled_table(
    ws,
    df: pd.DataFrame,
    *,
    start_row: int = 1,
    section_title: str | None = None,
    highlight_pl_row: bool = False,
    highlight_gmroi: bool = True,
    highlight_tier_col: bool = False,
    min_gmroi: float = 1.0,
    freeze_cell: str | None = None,
) -> int:
    """將 DataFrame 寫入工作表並套用統一格式，回傳下一可用列號。"""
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
        ws.cell(row=r, column=1, value="（無資料）").font = _BODY_FONT
        return r + 2

    hdr_row = r
    cols = list(df.columns)
    for ci, col_name in enumerate(cols, 1):
        cell = ws.cell(row=hdr_row, column=ci, value=col_name)
        cell.fill = _HDR_FILL
        cell.font = _HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER
    ws.row_dimensions[hdr_row].height = 34
    r += 1

    fmts = [_col_num_fmt(c) for c in cols]
    gmroi_idx = {ci for ci, c in enumerate(cols, 1) if "GMROI" in c}
    tier_idx = cols.index("保留分級") + 1 if (highlight_tier_col and "保留分級" in cols) else None
    sst_idx = cols.index("Adj. SST") + 1 if "Adj. SST" in cols else None
    pl_flag_idx = cols.index("是否 Private Label") + 1 if "是否 Private Label" in cols else None

    for row_vals in df.itertuples(index=False, name=None):
        is_total = str(row_vals[0]).strip() == "總計"
        is_pl_line = False
        if highlight_pl_row:
            if pl_flag_idx is not None and str(row_vals[pl_flag_idx - 1]).strip() == "是":
                is_pl_line = True
            elif "Private Label" in str(row_vals[0]) and not str(row_vals[0]).startswith("非 "):
                is_pl_line = True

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
            else:
                if is_pl_line and ci in (1, sst_idx, pl_flag_idx):
                    cell.fill = _PL_FILL
                    cell.font = _BOLD_FONT
                if tier_idx is not None and ci == tier_idx and val in _TIER_FILLS:
                    cell.fill = _TIER_FILLS[val]
                    cell.font = _BOLD_FONT
                if highlight_gmroi and ci in gmroi_idx and isinstance(val, (int, float)):
                    if val >= min_gmroi * 1.5:
                        cell.fill = _GMROI_GOOD_FILL
                    elif val < min_gmroi:
                        cell.fill = _GMROI_LOW_FILL
        ws.row_dimensions[r].height = 20
        r += 1

    if freeze_cell:
        ws.freeze_panes = freeze_cell
    ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(ncols)}{r - 1}"
    return r + 1


def _write_gmroi_guide_sheet(ws, stats: dict[str, Any] | None = None, min_gmroi: float = 1.0) -> None:
    """建立「GMROI 說明與範例」工作表，含文字摘要、虛擬 SKU 範例表、四大參數設定影響與嵌入式圖解。"""
    stats = stats or {}
    core_int = int(round(float(stats.get("core_pct", 0.80)) * 100))
    knee_int = int(round(float(stats.get("knee_pct", 0.95)) * 100))
    tail_int = max(1, 100 - knee_int)
    min_qty = float(stats.get("min_monthly_qty_per_shop", 1.0))

    col_widths = {
        "A": 18, "B": 28, "C": 22, "D": 15, "E": 12, "F": 15,
        "G": 14, "H": 14, "I": 14, "J": 15, "K": 15, "L": 44,
    }
    for col_letter, w in col_widths.items():
        ws.column_dimensions[col_letter].width = w

    r = 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    c = ws.cell(row=r, column=1, value="GMROI 是什麼？四大核心參數與 Shop Nature 設定影響說明（附圖解與虛擬產品範例）")
    c.font = Font(name="Calibri", size=15, bold=True, color="1A1A2E")
    ws.row_dimensions[r].height = 28
    r += 1

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
    c = ws.cell(row=r, column=1, value="⚠️ 本頁所有產品與數字均為 100% 虛擬教學範例，不涉及任何真實 SKU 或公司機密數據。")
    c.font = Font(name="Calibri", size=10, italic=True, color="B3541E")
    ws.row_dimensions[r].height = 20
    r += 2

    def _sec(title: str):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=title)
        cell.fill = _SUB_FILL
        cell.font = _SUB_FONT
        cell.alignment = Alignment(vertical="center", horizontal="left")
        ws.row_dimensions[r].height = 24
        r += 1

    _sec("① 什麼是估算 GMROI？（毛利投資回報率）")
    intro_lines = [
        "• 核心意義：每投入 HK$1 庫存成本（置於店舖及 D001 倉庫的存貨），一年可為公司賺取多少 HK$ 毛利。數值愈高代表資金回報愈強；低於 1.0 代表一年未能收回本金。",
        "• 本報表公式：全線估算 GMROI（含 D001，主指標）＝ 年化估算 GP ÷ 三期平均全線庫存成本；對照：店舖估算 GMROI ＝ 年化估算 GP ÷ 三期平均店舖庫存成本。",
        "• 底層驅動：GMROI ≈ 毛利率 (GP%) × 庫存周轉效率 —— 同時檢視「盈利能力」與「周轉速度」，避免單憑營業額或毛利率判斷的盲點。",
    ]
    for line in intro_lines:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1

    _sec("② GMROI 與 Shop Nature 分析對公司的 4 大直接影響")
    impact_lines = [
        "1. 現金流與資金效率：同樣 HK$1,000,000 庫存預算，投在 GMROI 0.80 產品一年只賺 $80 萬毛利；投在 GMROI 3.50 主力一年賺 $350 萬（相差 4.4 倍）。",
        "2. 揭露 D001 倉庫隱性積壓：對比「全線估算 GMROI」vs「店舖估算 GMROI」，可即時找出店舖表現尚可但 D001 囤貨過重的品項（如虛擬 SKU-C）。",
        "3. 拆解 Shop Nature 寬度與錯配庫存：找出單一 Nature 佔銷 ≥80% 的 SKU，把貨源集中於主力 Nature 並收回其他 Nature 錯配庫存，避免誤砍或浪費貨架。",
        f"4. 優化品牌組合（Private Label vs 代理）：高毛利自家品牌資金回報遠勝薄利品；本次分析最低全線估算 GMROI 門檻為 {min_gmroi:.2f}。",
    ]
    for line in impact_lines:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
        cell = ws.cell(row=r, column=1, value=line)
        cell.font = _BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 24
        r += 1
    r += 1

    examples_df = get_virtual_gmroi_examples_df()
    r = _write_styled_table(
        ws,
        examples_df,
        start_row=r,
        section_title="③ 4 款虛擬美妝 SKU 實戰對比（100% 虛擬產品，僅作教學示範）",
        highlight_pl_row=False,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )

    _sec(
        f"④ 四大核心參數說明與設定影響（本次設定：核心線 Top {core_int}%｜效率分界線 Top {knee_int}%（長尾 {tail_int}%）｜"
        f"店均月銷 ≥ {min_qty:.1f} 件／店／月｜最低全線估算 GMROI ≥ {min_gmroi:.2f}）"
    )
    params_df = get_params_guide_df()
    col_spans = [(1, 2), (3, 3), (4, 6), (7, 8), (9, 10), (11, 12)]
    p_cols = list(params_df.columns)
    for (c_start, c_end), h_txt in zip(col_spans, p_cols):
        if c_end > c_start:
            ws.merge_cells(start_row=r, start_column=c_start, end_row=r, end_column=c_end)
        hc = ws.cell(row=r, column=c_start, value=h_txt)
        hc.fill = _HDR_FILL
        hc.font = _HDR_FONT
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for ci in range(c_start, c_end + 1):
            ws.cell(row=r, column=ci).border = _THIN_BORDER
    ws.row_dimensions[r].height = 26
    r += 1

    for row_vals in params_df.itertuples(index=False, name=None):
        for idx_c, ((c_start, c_end), val) in enumerate(zip(col_spans, row_vals)):
            if c_end > c_start:
                ws.merge_cells(start_row=r, start_column=c_start, end_row=r, end_column=c_end)
            sc = ws.cell(row=r, column=c_start, value=val)
            sc.font = _BOLD_FONT if idx_c == 0 else _BODY_FONT
            sc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if idx_c == 0:
                sc.fill = PatternFill("solid", start_color="E4EEF5")
            for ci in range(c_start, c_end + 1):
                ws.cell(row=r, column=ci).border = _THIN_BORDER
        ws.row_dimensions[r].height = 54
        r += 1
    r += 1

    imgs = [
        ("圖 1：什麼是 GMROI？公式與健康區間圖解", GMROI_IMAGE_CONCEPT),
        ("圖 2：4 款虛擬美妝 SKU 全線 GMROI 實戰對比", GMROI_IMAGE_EXAMPLES),
        ("圖 3：GMROI 決策四象限、四大營運影響與 HK$100 萬資金效率對比", GMROI_IMAGE_IMPACT),
        ("圖 4：Pareto 累計貢獻曲線示意圖與四大核心參數調高／調低設定影響", GMROI_IMAGE_PARAMS),
    ]
    try:
        from openpyxl.drawing.image import Image as XLImage
        from PIL import Image as PILImage

        _sec("⑤ 視覺圖解（GMROI 概念 × 虛擬產品範例 × 營運影響 × 四大核心參數與 Pareto 曲線）")
        target_w_px = 920
        for cap, img_path in imgs:
            if not img_path.exists():
                continue
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
            cc = ws.cell(row=r, column=1, value=cap)
            cc.font = _BOLD_FONT
            ws.row_dimensions[r].height = 22
            r += 1

            with PILImage.open(img_path) as im:
                orig_w, orig_h = im.size
            scale = target_w_px / float(orig_w)
            disp_w = int(round(orig_w * scale))
            disp_h = int(round(orig_h * scale))

            xl_img = XLImage(str(img_path))
            xl_img.width = disp_w
            xl_img.height = disp_h
            ws.add_image(xl_img, f"A{r}")

            rows_needed = max(1, int(math.ceil(disp_h / 20.0)) + 2)
            r += rows_needed
    except Exception:
        pass


def generate_excel_sku_assortment(
    bundle: dict[str, Any],
    *,
    progress_callback=None,
) -> BytesIO:
    """將公司級 SKU 理想數量分析結果匯出為多工作表美化 Excel。"""
    def _prog(p: float, msg: str):
        if progress_callback:
            progress_callback(p, msg)

    stats = bundle.get("stats") or {}
    nature_summary_df = bundle.get("nature_summary_df", pd.DataFrame())
    nature_mch2_df = bundle.get("nature_mch2_df", pd.DataFrame())
    regional_sku_df = bundle.get("regional_sku_df", pd.DataFrame())
    pl_compare_df = bundle.get("pl_compare_df", pd.DataFrame())
    sst_df = bundle.get("sst_df", pd.DataFrame())
    cate_df = bundle.get("cate_df", pd.DataFrame())
    mch2_df = bundle.get("mch2_df", pd.DataFrame())
    cross_df = bundle.get("cross_df", pd.DataFrame())
    sku_df = bundle.get("sku_df", pd.DataFrame())

    core_pct_int = int(round(float(stats.get("core_pct", 0.80)) * 100))
    knee_pct_int = int(round(float(stats.get("knee_pct", 0.95)) * 100))
    tail_pct_int = max(1, 100 - knee_pct_int)
    new_days = int(stats.get("new_sku_days", 90))
    buf_pct_int = int(round(float(stats.get("new_sku_buffer_pct", 0.12)) * 100))
    min_qty = float(stats.get("min_monthly_qty_per_shop", 1.0))
    min_gmroi = float(stats.get("min_gmroi", 1.0))
    pl_on = bool(stats.get("protect_private_label", True))
    pl_relax = float(stats.get("pl_relax_factor", 0.5))

    wb = Workbook()

    # 1) 說明頁
    _prog(0.08, "建立「說明」管理層導讀工作表...")
    ws_guide = wb.active
    ws_guide.title = "說明"
    params_rows = [
        ("建議上傳方式", "支援一次上傳全線 80 萬行，亦推薦按 Cate／MCH 分批上傳全線約 90 間店舖（約 10 萬行，各 MCH2 獨立計算，結果 100% 一致且更快）"),
        ("數據截止日與金額視窗", f"{stats.get('ref_date', '')}（視窗 {stats.get('window_label', '')}，共 {stats.get('window_days', 0)} 日，年化係數 365 ÷ {stats.get('window_days', 1)}）"),
        ("Shop Nature 統計範圍", "全部" if not stats.get("shop_natures") else "、".join(stats["shop_natures"])),
        ("GMROI 主指標口徑", "全線估算 GMROI（含 D001 倉庫＋店舖 3 期平均庫存成本），另附純店舖口徑及各 Shop Nature 店舖估算 GMROI"),
        ("新品保護期與新品預留額度", f"上市 ≤ {new_days} 日納入新品保護；理想 SKU 數量預留 +{buf_pct_int}% 新品滾動空間（配合一進一出）"),
        ("Pareto 核心線／效率分界線", f"核心線 Top {core_pct_int}%（銷售額／估算毛利）；效率分界線 Top {knee_pct_int}%（最後 {tail_pct_int}% 為長尾）"),
        ("單品最低產出門檻", f"店均月銷量 ≥ {min_qty:.1f} 件／店／月；全線估算 GMROI ≥ {min_gmroi:.2f}"),
        ("Private Label 策略保護", f"{'開啟' if pl_on else '關閉'}" + (f"（Adj. SST 含 Private Label 者門檻放寬為 {int(round(pl_relax * 100))}%）" if pl_on else "")),
        ("本次分析總覽", f"活躍 SKU {int(stats.get('active_skus', 0)):,} 個（PL {int(stats.get('pl_active_skus', 0)):,} 個）→ 理想區間 {int(stats.get('ideal_lo', 0)):,}–{int(stats.get('ideal_hi', 0)):,} 個；單一 Nature 集中 SKU {int(stats.get('regional_skus', 0)):,} 個（其他 Nature 錯配庫存 ${float(stats.get('regional_misalloc_stock_cm', 0.0)):,.0f}）"),
    ]
    logic_lines = [
        "【1. 本模式定位（與 By SKU 公司總盤工具互補）】By SKU 工具用於全公司總盤與真實 GP$ 決策；本模式善用 By SKUxShop 的逐店明細，專門拆解 Tourist／Mix／Non Tourist 三類店舖的理想 SKU 寬度、辨識「區域／Nature限定」SKU 並量化其他 Nature 的錯配庫存。",
        "【2. 支援按 Cate／MCH 分批上傳（約 10 萬行）】每個 MCH2 內的 Pareto、毛利率中位數、Shop Nature 80% 集中度與理想 SKU 數均獨立計算，不同 MCH 互不影響；只需確保該 MCH 包含全線店舖（約 90 間），分批上傳結果與全線 80 萬行 100% 一致。",
        "【3. 無須外部成本表反推估算 GP 與 3 期平均庫存 GMROI】以 Shop Stock Value ÷ Qty 反推移動平均單位成本，結合同期 Net Sales 與 Sold Qty 推算估算毛利（Est. GP）並年化；以 LLM／LM／CM 三期平均庫存成本計算全線估算 GMROI（含 D001）與各 Shop Nature 店舖估算 GMROI。",
        f"【4. 區域／Nature限定與理想寬度】當活躍 SKU 有 ≥80% 銷售集中於單一 Shop Nature 時，自動列入「區域／Nature限定 SKU」表並計算其於其他 Nature 店舖仍佔壓的現有庫存成本，協助收縮鋪貨而非全線淘汰。各 Cate（Adj. MCH1）理想區間由下屬 MCH2 精確加總，保證三層對齊。",
    ]
    sheet_guide = [
        ("GMROI 說明與範例", "圖解什麼是估算 GMROI、四大營運影響、4 款虛擬美妝 SKU 對比，以及核心線／效率分界線／店均月銷／最低 GMROI 設定影響。", "會議簡報或同事初次閱讀報表時，可先參閱此頁以掌握核心概念與參數邏輯。"),
        ("Shop Nature 總覽", "Tourist／Mix／Non Tourist 三類店舖的活躍 SKU 數、店均 Carry SKU 數、理想寬度、估算 GP% 與店舖估算 GMROI。", "首看三類店舖的理想 SKU 寬度差異與資金效率。"),
        ("Shop Nature × MCH2", "拆解每類 Shop Nature 在各 MCH2 的活躍數、Top 80%/95% 效率分界、理想 SKU 數與精簡空間。", "決定遊客區 vs 民生區店舖在各中類應保留的寬度。"),
        ("區域／Nature限定 SKU", "列出銷售 ≥80% 集中於單一 Nature 的活躍 SKU，並量化「其他 Nature 現有庫存成本 (CM)」。", "按錯配庫存金額由高至低排序，優先退出非主力 Nature 店舖。"),
        ("Adj. SST 分析", "Private Label vs 非 Private Label 總覽對比與各 Adj. SST 明細（橙底標示 Private Label）。", "確認 Private Label 的高毛利與 GMROI 表現。"),
        ("Cate 理想數量 (Adj. MCH1)", "按大類（Cate）彙總理想 SKU 區間與全線估算 GMROI（由下屬 MCH2 精確加總）。", "檢視本次上傳大類的總體精簡幅度與長尾庫存。"),
        ("MCH 理想數量 (MCH2)", "按中類（MCH2）拆解集中度、GMROI、各分級 SKU 數與管理行動建議。", "配合採購部訂立各 MCH2 的 SKU 上限（Cap）。"),
        ("MCH × Adj. SST 交叉", "MCH2 × Adj. SST 雙軸矩陣，標示哪類商品結構與定位應保留／精簡。", "定位高毛利保護與低效長尾重災區。"),
        ("SKU 保留建議明細", "每個 SKU 一列（已刪除重複店舖維度），含 8 類保留分級、全線／店舖 GMROI、主力 Nature 與原因。", "保留 MC 欄作細項參考，供內部團隊逐批檢討。"),
    ]
    tips_lines = [
        "【內部管理層專用】本報表含反推成本與估算毛利（Est. GP），切勿直接轉發前線店舖；發給店舖填寫 RF／ND 請使用「店舖精簡SKU模式」（已刪除全部 Value 欄）。",
        "【口徑提醒】估算 GP 屬前台毛利（不含供應商後返 Back Margin／Rebate）；各彙總表 GMROI 一律採加權計算（全組年化估算 GP 合計 ÷ 全組平均庫存成本合計）。",
    ]
    _write_guide_sheet(
        ws_guide,
        title="Shop Nature SKU 結構與理想數量分析（內部管理層報表）",
        subtitle="拆解 Tourist／Mix／Non Tourist 理想 SKU 寬度、區域限定錯配庫存，以及 Adj. SST／Cate／MCH 估算 GMROI（支援按 MCH 約 10 萬行分批上傳）",
        params=params_rows,
        logic=logic_lines,
        sheet_rows=sheet_guide,
        tips=tips_lines,
    )

    # 2) GMROI 說明與範例（含文字摘要、4 款虛擬 SKU 對比、四大參數設定影響與嵌入式圖解）
    _prog(0.14, "建立「GMROI 說明與範例」工作表...")
    ws_gmroi = wb.create_sheet("GMROI 說明與範例")
    _write_gmroi_guide_sheet(ws_gmroi, stats=stats, min_gmroi=min_gmroi)

    # 3) Shop Nature 總覽
    _prog(0.18, "建立「Shop Nature 總覽」工作表...")
    ws_nat = wb.create_sheet("Shop Nature 總覽")
    _write_styled_table(
        ws_nat,
        nature_summary_df,
        start_row=1,
        section_title="各 Shop Nature（Tourist／Mix／Non Tourist）理想 SKU 寬度與店舖估算 GMROI",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="B3",
    )
    _auto_width(ws_nat, max_width=28)

    # 3) Shop Nature × MCH2
    _prog(0.28, "建立「Shop Nature × MCH2」工作表...")
    ws_nm = wb.create_sheet("Shop Nature × MCH2")
    _write_styled_table(
        ws_nm,
        nature_mch2_df,
        start_row=1,
        section_title="Shop Nature × MCH2 寬度對比（各類店舖在每個 MCH2 的理想 SKU 數與精簡空間）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="D3",
    )
    _auto_width(ws_nm, max_width=32)

    # 4) 區域／Nature限定 SKU
    _prog(0.38, "建立「區域／Nature限定 SKU」工作表...")
    ws_reg = wb.create_sheet("區域／Nature限定 SKU")
    _write_styled_table(
        ws_reg,
        regional_sku_df,
        start_row=1,
        section_title="區域／Nature限定 SKU（單一 Nature 銷售佔比 ≥ 80%；依「其他 Nature 錯配庫存成本」由高至低排序）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
        freeze_cell="E3",
    )
    _auto_width(ws_reg, max_width=38)

    # 5) Adj. SST 分析（先放 Private Label 對比，再放完整 Adj. SST 明細）
    _prog(0.50, "建立「Adj. SST 分析」工作表...")
    ws_sst = wb.create_sheet("Adj. SST 分析")
    next_r = _write_styled_table(
        ws_sst,
        pl_compare_df,
        start_row=1,
        section_title="① Private Label vs 非 Private Label 總覽（優先檢視毛利率與全線估算 GMROI）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
    )
    _write_styled_table(
        ws_sst,
        sst_df,
        start_row=next_r,
        section_title="② 各 Adj. SST 詳細分析（橙底標示 Private Label）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell=f"B{next_r + 2}",
    )
    _auto_width(ws_sst, max_width=28)

    # 6) Cate 理想數量 (Adj. MCH1)
    _prog(0.62, "建立「Cate 理想數量 (Adj. MCH1)」工作表...")
    ws_cate = wb.create_sheet("Cate 理想數量 (Adj. MCH1)")
    _write_styled_table(
        ws_cate,
        cate_df,
        start_row=1,
        section_title="各 Cate（Adj. MCH1）理想 SKU 數量與全線估算 GMROI（理想區間由下屬 MCH2 精確加總）",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="B3",
    )
    _auto_width(ws_cate, max_width=32)

    # 7) MCH 理想數量 (MCH2)
    _prog(0.72, "建立「MCH 理想數量 (MCH2)」工作表...")
    ws_mch2 = wb.create_sheet("MCH 理想數量 (MCH2)")
    _write_styled_table(
        ws_mch2,
        mch2_df,
        start_row=1,
        section_title="各 MCH（MCH2）理想 SKU 數量、Pareto 分界與管理行動建議",
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="C3",
    )
    _auto_width(ws_mch2, max_width=34)

    # 8) MCH × Adj. SST 交叉
    _prog(0.80, "建立「MCH × Adj. SST 交叉」工作表...")
    ws_cross = wb.create_sheet("MCH × Adj. SST 交叉")
    _write_styled_table(
        ws_cross,
        cross_df,
        start_row=1,
        section_title="MCH2 × Adj. SST 交叉矩陣（判斷哪類商品結構與定位應保留／精簡）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        min_gmroi=min_gmroi,
        freeze_cell="D3",
    )
    _auto_width(ws_cross, max_width=32)

    # 9) SKU 保留建議明細
    _prog(0.90, "建立「SKU 保留建議明細」工作表...")
    ws_sku = wb.create_sheet("SKU 保留建議明細")
    _write_styled_table(
        ws_sku,
        sku_df,
        start_row=1,
        section_title="全線 SKU 保留建議明細（每 SKU 一列；保留 MC 欄作細項參考）",
        highlight_pl_row=True,
        highlight_gmroi=True,
        highlight_tier_col=True,
        min_gmroi=min_gmroi,
        freeze_cell="E3",
    )
    _auto_width(ws_sku, max_width=36)

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    _prog(1.0, "Excel 報表產生完成！")
    return buf
