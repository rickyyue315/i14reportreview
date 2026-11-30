# -*- coding: utf-8 -*-
"""強制清貨（全 SKU）—— 對應 KiLo E 家族「強制清貨清單」。

用途：退倉、換季、轉陳列時，把指定店舖的貨**全數清走**，不只看 ND、不只看無銷量。
清單＝上載的整份 I14 檔（``sku_list`` 可另行收窄，預設 None＝全檔 SKU）。

與「ND 清貨轉貨（同 OM）」的分別：

| 環節 | ND 清貨轉貨 | 強制清貨（全 SKU） |
| --- | --- | --- |
| 來源 RP Type | 只限 ND | 不限（ND 全清；RF 只出「庫存 − Safety」以上） |
| 來源銷售條件 | 可選只清無銷量 | 不看銷量，一律全清 |
| 接收店需求 | 必須有 Safety 缺口 | 不必有缺口，只需未達接收上限 |
| 接收上限 | 需求（可 ×2） | ``max(Safety Stock × 2, 3)`` 件 |
| 配對範圍 | 只配同一個 OM | 可切換同 OM／跨 OM |

只引用 modes.common、modes.transfer_p90d（清理、MCH 篩選、彙總與寫表工具）
與同族的 modes.transfer_nd_clear（來源清理與轉貨單欄位定義），不引入循環引用。
"""
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl import Workbook

from modes.common import _write_guide_sheet
# 轉貨單欄位與來源清理沿用「ND 清貨轉貨（同 OM）」的定義（以模組別名引用，
# 避免 check_modes 把私有名稱的跨模組引用誤判為缺口）
import modes.transfer_nd_clear as _ndclr

_IN_COLUMNS = _ndclr._CLEAR_IN_COLUMNS
_OUT_COLUMNS = _ndclr._CLEAR_OUT_COLUMNS
_PLAN_BOLD = _ndclr._CLEAR_PLAN_BOLD_COLUMNS
_PLAN_COLUMNS = _ndclr._CLEAR_PLAN_COLUMNS
_PLAN_STYLES = _ndclr._CLEAR_PLAN_STYLES
_SKU_COLUMNS = _ndclr._CLEAR_SKU_COLUMNS
_prepare_base = _ndclr._prepare_clear_base

from modes.transfer_p90d import (
    _TRANSFER_MCH_SHEET,
    _TRANSFER_MCH_SUMMARY_COLUMNS,
    _TRANSFER_RP_ND,
    _TRANSFER_RP_RF,
    _apply_mch_filter,
    _build_mch_summary,
    _first_nonblank,
    _mch_excluded_warning,
    _mode_nonblank,
    _site_meta,
    _with_total_row,
    _write_transfer_table,
    build_mch_options,
)

__all__ = [
    "build_force_clear_candidates",
    "build_mch_options",
    "force_capacity_label",
    "force_scope_label",
    "generate_excel_force_clear_transfer",
    "transform_force_clear_transfer",
]

# 配對範圍：om＝只配同一個 OM（預設）；global＝跨 OM
_FORCE_SCOPE_OM = "om"
_FORCE_SCOPE_GLOBAL = "global"
_FORCE_SCOPE_LABELS = {
    _FORCE_SCOPE_OM: "同一個 OM（不跨 OM 調貨）",
    _FORCE_SCOPE_GLOBAL: "跨 OM（全港清貨，不限 OM）",
}
_FORCE_SCOPE_VALUES = (_FORCE_SCOPE_OM, _FORCE_SCOPE_GLOBAL)

# 來源類型
_FORCE_SRC_ND_ZERO = "強制清貨（無銷量）"
_FORCE_SRC_ND_SALES = "強制清貨（有銷量）"
_FORCE_SRC_RF = "RF保留Safety"
_FORCE_SRC_ORDER = {
    _FORCE_SRC_ND_ZERO: 0,
    _FORCE_SRC_ND_SALES: 1,
    _FORCE_SRC_RF: 2,
}

# 接收類型（依缺口程度排序，只用於顯示與排序）
_FORCE_RCV_URGENT = "無貨優先"
_FORCE_RCV_LOW = "低於 Safety"
_FORCE_RCV_NORMAL = "容量內接收"

# 接收上限 = max(Safety Stock × 2, 3) 件（E 家族）
_FORCE_CAP_MULT = 2
_FORCE_CAP_FLOOR = 3

_FORCE_CANDIDATE_COLUMNS = [
    "Site Code", "Shop Name", "Shop Nature", "OM", "RP Type",
    "SKU 數", "無銷量 SKU 數", "可轉出 (件)",
]
# NFC 正規化後仍以原字串顯示
_FORCE_STATUS_ALLOCATED = "已全數分配"
_FORCE_STATUS_NO_RECEIVER = "無可接收店舖（保留原店）"
_FORCE_STATUS_CAP_FULL = "接收容量已滿（保留原店）"


def normalize_force_scope(value) -> str:
    """正規化配對範圍：未知值一律視為同一個 OM。"""
    txt = str(value or "").strip().lower()
    return txt if txt in _FORCE_SCOPE_VALUES else _FORCE_SCOPE_OM


def force_scope_label(value) -> str:
    """配對範圍的顯示文字。"""
    return _FORCE_SCOPE_LABELS[normalize_force_scope(value)]


def force_capacity_label() -> str:
    """接收上限的顯示文字。"""
    return (
        f"每間接收店上限 = max(Safety Stock × {_FORCE_CAP_MULT}, {_FORCE_CAP_FLOOR}) 件"
        "（不必有缺口，只受此上限限制）"
    )


def _normalize_sku_list(sku_list) -> set[str] | None:
    """把 SKU 清單正規化為大寫集合；None／空集合＝全檔 SKU（不篩選）。"""
    if not sku_list:
        return None
    out = {str(s).strip().upper() for s in sku_list if str(s).strip()}
    return out or None


def _source_frame(base: pd.DataFrame, sites: set[str],
                  sku_filter: set[str] | None) -> pd.DataFrame:
    """組出來源列：已選店舖、有庫存，ND 全清、RF 只出「庫存 − Safety」。"""
    src = base[base["_site"].isin(sites) & (base["_stock"] > 0)].copy()
    src = src[src["_rp"].isin([_TRANSFER_RP_ND, _TRANSFER_RP_RF])]
    if sku_filter:
        src = src[src["_sku"].str.upper().isin(sku_filter)]
    if src.empty:
        src["qty"] = pd.Series(dtype=int)
        src["src_type"] = pd.Series(dtype=object)
        return src
    safety = src["_safety"].clip(lower=0)
    is_rf = src["_rp"] == _TRANSFER_RP_RF
    stock = src["_stock"].clip(lower=0)
    qty = np.where(is_rf, np.maximum(stock - np.floor(safety + 1e-9), 0), stock)
    src["qty"] = np.floor(np.asarray(qty, dtype=float) + 1e-9).astype(int)
    src["src_type"] = np.where(
        is_rf,
        _FORCE_SRC_RF,
        np.where(src["_sales"] > 0, _FORCE_SRC_ND_SALES, _FORCE_SRC_ND_ZERO),
    )
    return src[src["qty"] > 0].reset_index(drop=True)


def _receiver_frame(base: pd.DataFrame, exclude_sites: set[str],
                    use_total_stock: bool) -> pd.DataFrame:
    """接收店：RF、非轉出店舖；需求＝Safety 缺口，容量＝max(Safety × 2, 3)。

    回傳欄位：_sku / _site / _sales / _stock / _total / _safety / _om / _nature /
    tier / demand / cap / rcv_type。
    """
    rows = base[(base["_rp"] == _TRANSFER_RP_RF) & (~base["_site"].isin(exclude_sites))].copy()
    if rows.empty:
        return rows.assign(tier=pd.Series(dtype=int), demand=pd.Series(dtype=int),
                           cap=pd.Series(dtype=int), rcv_type=pd.Series(dtype=object))
    safety = rows["_safety"].clip(lower=0).round()
    basis = (rows["_total"] if use_total_stock else rows["_stock"]).clip(lower=0)
    sales = rows["_sales"]
    no_stock = basis <= 0
    urgent = no_stock & (sales > 0)
    below = basis < safety
    demand = np.where(urgent, np.maximum(safety, _FORCE_CAP_FLOOR), (safety - basis).clip(lower=0))
    cap = np.maximum(safety * _FORCE_CAP_MULT, _FORCE_CAP_FLOOR)
    rows["tier"] = np.where(urgent, 1, np.where(below, 2, 3)).astype(int)
    rows["demand"] = np.floor(np.asarray(demand, dtype=float) + 1e-9).astype(int)
    rows["cap"] = np.floor(np.asarray(cap, dtype=float) + 1e-9).astype(int)
    rows["rcv_type"] = np.where(urgent, _FORCE_RCV_URGENT,
                                np.where(below, _FORCE_RCV_LOW, _FORCE_RCV_NORMAL))
    return rows[rows["cap"] > 0].reset_index(drop=True)


def build_force_clear_candidates(df_input: pd.DataFrame, shop_natures: list[str] | None = None,
                                 mch1_filter=None, sku_list=None) -> pd.DataFrame:
    """候選轉出店舖一覽：已選條件下所有有庫存的店舖（不分 RP Type）。"""
    base, _warnings, _meta = _prepare_base(df_input, shop_natures=shop_natures)
    if base.empty:
        return pd.DataFrame(columns=_FORCE_CANDIDATE_COLUMNS)
    base = _apply_mch_filter(base, mch1_filter=mch1_filter)
    src = _source_frame(base, set(base["_site"]), _normalize_sku_list(sku_list))
    if src.empty:
        return pd.DataFrame(columns=_FORCE_CANDIDATE_COLUMNS)
    g = src.groupby("_site", sort=True)
    out = pd.DataFrame({
        "Site Code": g.size().index,
        "Shop Name": g["_name"].agg(_first_nonblank).values,
        "Shop Nature": g["_nature"].agg(_mode_nonblank).values,
        "OM": g["_om"].agg(_mode_nonblank).values,
        "RP Type": g["_rp"].agg(lambda s: "ND" if (s == _TRANSFER_RP_ND).all() else "RF"),
        "SKU 數": g["_sku"].nunique().astype(int).values,
        "可轉出 (件)": g["qty"].sum().round().astype(int).values,
    })
    zero = src[src["_sales"] <= 0].groupby("_site")["_sku"].nunique()
    out["無銷量 SKU 數"] = out["Site Code"].map(zero).fillna(0).astype(int)
    return out[_FORCE_CANDIDATE_COLUMNS].reset_index(drop=True)


def _empty_result(warnings: list[str], match_scope: str, use_total_stock: bool,
                  sku_list_size: int = 0):
    stats = {
        "out_sites": 0, "out_skus": 0, "out_qty": 0, "in_sites": 0,
        "plan_lines": 0, "alloc_qty": 0, "unalloc_qty": 0, "unalloc_skus": 0,
        "urgent_lines": 0, "low_lines": 0, "normal_lines": 0,
        "rf_out_qty": 0, "rf_src_skus": 0, "nd_out_qty": 0,
        "match_scope": match_scope, "use_total_stock": bool(use_total_stock),
        "sku_list_size": int(sku_list_size),
    }
    return (
        pd.DataFrame(columns=_PLAN_COLUMNS),
        pd.DataFrame(columns=_OUT_COLUMNS),
        pd.DataFrame(columns=_IN_COLUMNS),
        pd.DataFrame(columns=_SKU_COLUMNS),
        pd.DataFrame(columns=_TRANSFER_MCH_SUMMARY_COLUMNS),
        stats,
        warnings,
    )


def transform_force_clear_transfer(
    df_input: pd.DataFrame,
    transfer_out_sites: list[str],
    progress_callback=None,
    shop_natures: list[str] | None = None,
    mch1_filter=None,
    match_scope: str = _FORCE_SCOPE_OM,
    use_total_stock: bool = True,
    sku_list=None,
):
    """產生強制清貨計畫（E 家族邏輯）。

    ``match_scope``：``"om"``＝只配同一個 OM（預設）、``"global"``＝跨 OM。
    ``use_total_stock``：以總庫存（淨 + 在途）判斷接收店缺口與排序，預設開。
    ``sku_list``：選填 SKU 清單；None＝以整份來源檔的 SKU 為清單。

    回傳 (plan_df, out_shop_df, in_shop_df, sku_df, mch_df, stats, warnings)。
    """
    if progress_callback:
        progress_callback(0.0, "驗證輸入資料...")
    sites = {str(s).strip() for s in (transfer_out_sites or []) if str(s).strip()}
    if not sites:
        raise ValueError("請至少選擇一間轉出店舖。")
    match_scope = normalize_force_scope(match_scope)
    use_total_stock = bool(use_total_stock)
    sku_filter = _normalize_sku_list(sku_list)
    sku_list_size = len(sku_filter) if sku_filter else 0

    base, warnings, _meta = _prepare_base(df_input, shop_natures=shop_natures,
                                                progress_callback=progress_callback)
    if base.empty:
        warnings.append("過濾後無有效資料列，沒有可清貨的記錄。")
        return _empty_result(warnings, match_scope, use_total_stock, sku_list_size)
    filtered = _apply_mch_filter(base, mch1_filter=mch1_filter)
    _mch_note = _mch_excluded_warning(base, filtered)
    if _mch_note:
        warnings.append(_mch_note)
    base = filtered
    if base.empty:
        warnings.append("MCH 篩選後無有效資料列，本次沒有清貨。")
        return _empty_result(warnings, match_scope, use_total_stock, sku_list_size)
    if use_total_stock and not (_meta.get("po_col") or _meta.get("pending_col")):
        warnings.append(
            "來源檔沒有「Shop On Order PO Qty (CM)」或「Shop Pending Receive」欄，"
            "總庫存＝淨庫存（等同只用 Shop Stock Qty (CM) 判斷缺口）。"
        )

    if progress_callback:
        progress_callback(0.25, "辨識清貨來源與接收店舖...")
    meta = _site_meta(base)
    src = _source_frame(base, sites, sku_filter)
    if sku_filter:
        _hit_skus = set(src["_sku"].str.upper()) if not src.empty else set()
        _miss = sorted(sku_filter - _hit_skus)
        if _miss:
            warnings.append(
                f"SKU 清單中有 {len(_miss):,} 個 SKU 在所選店舖沒有可清貨的庫存（例如："
                f"{'、'.join(_miss[:5])}）。"
            )
    if src.empty:
        warnings.append("已選轉出店舖沒有符合條件的可清貨列（有庫存，RF 另需高於 Safety），本次沒有清貨。")
        return _empty_result(warnings, match_scope, use_total_stock, sku_list_size)
    missing_sites = sorted(sites - set(src["_site"]))
    if missing_sites:
        warnings.append(
            "以下已選店舖沒有可清貨的列（沒有庫存，或 RF 的庫存未高於 Safety），未納入轉出："
            f"{'、'.join(missing_sites)}"
        )

    demand = _receiver_frame(base, sites, use_total_stock)
    if demand.empty:
        warnings.append("沒有任何 RF 店舖可接收（全部是轉出店舖，或 Safety 與庫存皆為 0）。")

    out_agg = src.groupby(["_sku", "_site"], sort=True).agg(
        qty=("qty", "sum"),
        sales=("_sales", "sum"),
        om=("_om", _first_nonblank),
        stock=("_stock", "sum"),
        total=("_total", "sum"),
        src_type=("src_type", _first_nonblank),
        **{"Adj. MCH1": ("Adj. MCH1", _first_nonblank), "Supply Source": ("Supply Source", _first_nonblank)},
    ).reset_index()
    sku_info = src.groupby("_sku", sort=True).agg(
        Brand=("Brand", _first_nonblank),
        Buyer=("Buyer", _first_nonblank),
        **{
            "SKU Desc": ("SKU Desc", _first_nonblank),
            "Adj. MCH1": ("Adj. MCH1", _first_nonblank),
            "Supply Source": ("Supply Source", _first_nonblank),
        },
    ).to_dict("index")

    in_map: dict[str, list[tuple[str, float, float]]] = {}
    demand_by_sku: dict[str, list[dict]] = {}
    if not demand.empty:
        for (_sku, _site, _sales, _stock, _total, _safety, _om, _tier, _demand, _cap, _rtype) in zip(
            demand["_sku"], demand["_site"], demand["_sales"], demand["_stock"], demand["_total"],
            demand["_safety"], demand["_om"], demand["tier"], demand["demand"], demand["cap"],
            demand["rcv_type"],
        ):
            in_map.setdefault(_sku, []).append((_site, float(_sales), float(_stock)))
            demand_by_sku.setdefault(_sku, []).append({
                "site": _site, "sales": float(_sales), "stock": float(_stock),
                "total": float(_total), "safety": float(_safety), "om": _om,
                "tier": int(_tier), "demand": int(_demand), "cap": int(_cap),
                "rcv_type": _rtype,
            })

    if progress_callback:
        progress_callback(0.45, "按接收容量配對清貨...")
    plan_rows: list[dict] = []
    sku_rows: list[dict] = []
    pool_rows: list[dict] = []
    no_receiver_skus = 0
    cap_full_skus = 0

    for sku, sku_out in out_agg.groupby("_sku", sort=True):
        info = sku_info.get(sku, {})
        sources = [
            {"site": site, "qty": int(round(q)), "sales": float(s), "om": str(om or "").strip(),
             "src_type": src_type, "stock": float(st), "total": float(tot)}
            for site, q, s, om, src_type, st, tot in zip(
                sku_out["_site"], sku_out["qty"], sku_out["sales"], sku_out["om"],
                sku_out["src_type"], sku_out["stock"], sku_out["total"],
            )
        ]
        # 來源次序：ND 無銷量 → ND 有銷量 → RF 保留 Safety；同級按 Site Code
        sources.sort(key=lambda r: (_FORCE_SRC_ORDER.get(r["src_type"], 9), r["site"]))

        receivers = sorted(
            demand_by_sku.get(sku, []),
            key=lambda r: (r["tier"], -r["sales"], r["site"]),
        )
        cap_left = {r["site"]: r["cap"] for r in receivers}
        need_left = {r["site"]: r["demand"] for r in receivers}
        remain_meta = {r["site"]: r for r in receivers}
        allocated_by_receiver: dict[str, int] = {}
        matched_any = False

        for src_row in sources:
            left = src_row["qty"]
            cand = receivers if match_scope == _FORCE_SCOPE_GLOBAL else [
                r for r in receivers if str(r["om"] or "").strip() == src_row["om"]
            ]
            alloc: list[tuple[str, int]] = []
            for r in cand:
                if left <= 0:
                    break
                take = min(left, cap_left[r["site"]])
                if take <= 0:
                    continue
                alloc.append((r["site"], int(take)))
                left -= int(take)
                cap_left[r["site"]] -= int(take)
                need_left[r["site"]] = max(0, need_left[r["site"]] - int(take))
            if alloc:
                matched_any = True
            for site, qty in alloc:
                r = remain_meta[site]
                allocated_by_receiver[site] = allocated_by_receiver.get(site, 0) + qty
                plan_rows.append({
                    "轉出 Site Code": src_row["site"],
                    "轉出 Shop Name": meta.get(src_row["site"], {}).get("name", ""),
                    "轉出店 OM": src_row["om"],
                    "轉出店 Sold Qty (P90D)": int(round(src_row["sales"])),
                    "轉出店 Shop Stock Qty (CM) 調前": int(round(src_row["stock"])),
                    "轉出店總庫存 (件)": int(round(src_row["total"])),
                    "轉出店可轉出量 (件)": int(src_row["qty"]),
                    "接收 Site Code": site,
                    "接收 Shop Name": meta.get(site, {}).get("name", ""),
                    "接收店 OM": str(r["om"] or "").strip(),
                    "接收店 Shop Nature": meta.get(site, {}).get("nature", ""),
                    "Brand": info.get("Brand", ""),
                    "SKU": sku,
                    "SKU Desc": info.get("SKU Desc", ""),
                    "Buyer": info.get("Buyer", ""),
                    "Adj. MCH1": info.get("Adj. MCH1", ""),
                    "Supply Source": info.get("Supply Source", ""),
                    "轉貨數量 (件)": int(qty),
                    "來源類型": src_row["src_type"],
                    "接收類型": r["rcv_type"],
                    "接收店 Safety Stock (現時)": int(round(r["safety"])),
                    "接收店 Shop Stock Qty (CM) 調前": int(round(r["stock"])),
                    "接收店總庫存 (件)": int(round(r["total"])),
                    "接收店需求 (件)": int(r["demand"]),
                    "接收後庫存 (件)": int(round(r["stock"])) + int(allocated_by_receiver[site]),
                    "接收後需求餘額 (件)": int(need_left[site]),
                })
        total = sum(s["qty"] for s in sources)
        allocated = sum(allocated_by_receiver.values())
        if total - allocated == 0:
            status = _FORCE_STATUS_ALLOCATED
        elif not matched_any:
            status = _FORCE_STATUS_NO_RECEIVER
            no_receiver_skus += 1
        else:
            status = _FORCE_STATUS_CAP_FULL
            cap_full_skus += 1
        sku_rows.append({
            "Brand": info.get("Brand", ""),
            "SKU": sku,
            "SKU Desc": info.get("SKU Desc", ""),
            "Buyer": info.get("Buyer", ""),
            "Adj. MCH1": info.get("Adj. MCH1", ""),
            "轉出店舖數": len(sources),
            "轉出總量 (件)": int(total),
            "需求店舖數": len(receivers),
            "實際接收店舖數": len([site for site, q in allocated_by_receiver.items() if q > 0]),
            "已分配總量 (件)": int(allocated),
            "未分配量 (件)": int(total - allocated),
            "狀態": status,
        })
        for r in receivers:
            pool_rows.append({
                "接收 Site Code": r["site"], "SKU": sku, "sales": r["sales"], "stock": r["stock"],
                "demand": r["demand"], "need_left": need_left[r["site"]],
                "alloc": allocated_by_receiver.get(r["site"], 0), "tier": r["tier"],
            })

    if progress_callback:
        progress_callback(0.7, "建立轉貨單與彙總表...")
    plan_df = pd.DataFrame(plan_rows, columns=_PLAN_COLUMNS)
    if not plan_df.empty:
        plan_df = plan_df.sort_values(
            ["轉出 Site Code", "Brand", "SKU", "接收 Site Code"], kind="stable"
        ).reset_index(drop=True)

    sku_df = pd.DataFrame(sku_rows, columns=_SKU_COLUMNS)
    if not sku_df.empty:
        sku_df = sku_df.sort_values(
            ["未分配量 (件)", "轉出總量 (件)", "SKU"], ascending=[False, False, True], kind="stable"
        ).reset_index(drop=True)
        sku_df = _with_total_row(sku_df, {
            "轉出總量 (件)": int(sku_df["轉出總量 (件)"].sum()),
            "已分配總量 (件)": int(sku_df["已分配總量 (件)"].sum()),
            "未分配量 (件)": int(sku_df["未分配量 (件)"].sum()),
        })

    out_qty_total = int(out_agg["qty"].sum())
    alloc_qty = int(plan_df["轉貨數量 (件)"].sum()) if not plan_df.empty else 0
    alloc_by_site = plan_df.groupby("轉出 Site Code")["轉貨數量 (件)"].sum() if not plan_df.empty else pd.Series(dtype=int)
    to_count_by_site = plan_df.groupby("轉出 Site Code")["接收 Site Code"].nunique() if not plan_df.empty else pd.Series(dtype=int)
    out_site_df = out_agg.groupby("_site", sort=True).agg(
        sku_n=("_sku", "nunique"), qty=("qty", "sum")
    ).reset_index().rename(columns={"_site": "Site Code"})
    out_site_df["qty"] = out_site_df["qty"].round().astype(int)
    out_site_df["Shop Name"] = out_site_df["Site Code"].map(lambda s: meta.get(s, {}).get("name", ""))
    out_site_df["Shop Nature"] = out_site_df["Site Code"].map(lambda s: meta.get(s, {}).get("nature", ""))
    out_site_df["OM"] = out_site_df["Site Code"].map(lambda s: meta.get(s, {}).get("om", ""))
    out_site_df["已分配"] = out_site_df["Site Code"].map(alloc_by_site).fillna(0).astype(int)
    out_site_df["未分配"] = out_site_df["qty"] - out_site_df["已分配"]
    out_site_df["接收店舖數"] = out_site_df["Site Code"].map(to_count_by_site).fillna(0).astype(int)
    out_shop_df = out_site_df.rename(columns={
        "sku_n": "轉出 SKU 數", "qty": "轉出總量 (件)", "已分配": "已分配 (件)", "未分配": "未分配 (件)",
    })[_OUT_COLUMNS]
    out_shop_df = _with_total_row(out_shop_df, {
        "轉出 SKU 數": int(out_agg["_sku"].nunique()),
        "轉出總量 (件)": out_qty_total,
        "已分配 (件)": alloc_qty,
        "未分配 (件)": out_qty_total - alloc_qty,
        "接收店舖數": int(plan_df["接收 Site Code"].nunique()) if not plan_df.empty else 0,
    })

    pool_df = pd.DataFrame(pool_rows)
    if not pool_df.empty:
        pool_df = pool_df[pool_df["alloc"] > 0]
    if not pool_df.empty:
        in_site_df = pool_df.groupby("接收 Site Code", sort=True).agg(
            sku_n=("SKU", "nunique"), alloc=("alloc", "sum"),
            before=("stock", "sum"), demand=("demand", "sum"), need_left=("need_left", "sum"),
        ).reset_index()
        from_count = plan_df.groupby("接收 Site Code")["轉出 Site Code"].nunique()
        in_site_df["Shop Name"] = in_site_df["接收 Site Code"].map(lambda s: meta.get(s, {}).get("name", ""))
        in_site_df["Shop Nature"] = in_site_df["接收 Site Code"].map(lambda s: meta.get(s, {}).get("nature", ""))
        in_site_df["OM"] = in_site_df["接收 Site Code"].map(lambda s: meta.get(s, {}).get("om", ""))
        in_site_df["涉及轉出店舖數"] = in_site_df["接收 Site Code"].map(from_count).fillna(0).astype(int)
        in_site_df["接收後庫存 (件)"] = (in_site_df["before"] + in_site_df["alloc"]).round().astype(int)
        in_site_df = in_site_df.rename(columns={
            "接收 Site Code": "Site Code", "sku_n": "接收 SKU 數", "alloc": "接收總量 (件)",
            "before": "接收前庫存 (件)", "demand": "需求合計 (件)", "need_left": "需求餘額 (件)",
        })
        for _c in ("接收 SKU 數", "接收總量 (件)", "接收前庫存 (件)", "需求合計 (件)", "需求餘額 (件)"):
            in_site_df[_c] = in_site_df[_c].round().astype(int)
        in_shop_df = in_site_df[_IN_COLUMNS]
        in_shop_df = _with_total_row(in_shop_df, {
            "接收 SKU 數": int(pool_df["SKU"].nunique()),
            "接收總量 (件)": int(pool_df["alloc"].sum()),
            "接收前庫存 (件)": int(in_site_df["接收前庫存 (件)"].sum()),
            "接收後庫存 (件)": int(in_site_df["接收後庫存 (件)"].sum()),
            "需求合計 (件)": int(in_site_df["需求合計 (件)"].sum()),
            "需求餘額 (件)": int(in_site_df["需求餘額 (件)"].sum()),
            "涉及轉出店舖數": int(plan_df["轉出 Site Code"].nunique()),
        })
    else:
        in_shop_df = pd.DataFrame(columns=_IN_COLUMNS)

    if progress_callback:
        progress_callback(0.8, "建立 MCH1 分類彙總...")
    mch_df = _build_mch_summary(out_agg, in_map, plan_df)

    def _count(rcv_type: str) -> int:
        return int((plan_df["接收類型"] == rcv_type).sum()) if not plan_df.empty else 0

    rf_plan = plan_df[plan_df["來源類型"] == _FORCE_SRC_RF] if not plan_df.empty else plan_df
    nd_plan = plan_df[plan_df["來源類型"] != _FORCE_SRC_RF] if not plan_df.empty else plan_df
    stats = {
        "out_sites": int(len(out_site_df)),
        "out_skus": int(out_agg["_sku"].nunique()),
        "out_qty": out_qty_total,
        "in_sites": int(plan_df["接收 Site Code"].nunique()) if not plan_df.empty else 0,
        "plan_lines": int(len(plan_df)),
        "alloc_qty": alloc_qty,
        "unalloc_qty": out_qty_total - alloc_qty,
        "unalloc_skus": sum(1 for r in sku_rows if r["未分配量 (件)"] > 0),
        "urgent_lines": _count(_FORCE_RCV_URGENT),
        "low_lines": _count(_FORCE_RCV_LOW),
        "normal_lines": _count(_FORCE_RCV_NORMAL),
        "rf_out_qty": int(rf_plan["轉貨數量 (件)"].sum()) if not rf_plan.empty else 0,
        "rf_src_skus": int(rf_plan["SKU"].nunique()) if not rf_plan.empty else 0,
        "nd_out_qty": int(nd_plan["轉貨數量 (件)"].sum()) if not nd_plan.empty else 0,
        "match_scope": match_scope,
        "use_total_stock": use_total_stock,
        "sku_list_size": sku_list_size,
        "no_receiver_skus": no_receiver_skus,
        "cap_full_skus": cap_full_skus,
    }
    if progress_callback:
        progress_callback(0.95, "完成")
    return plan_df, out_shop_df, in_shop_df, sku_df, mch_df, stats, warnings


def generate_excel_force_clear_transfer(
    plan_df: pd.DataFrame,
    out_shop_df: pd.DataFrame,
    in_shop_df: pd.DataFrame,
    sku_df: pd.DataFrame,
    mch_df: pd.DataFrame | None = None,
    stats: dict | None = None,
    nature_label: str = "全部",
    mch_filter_label: str = "全部（未排除）",
    match_scope: str = _FORCE_SCOPE_OM,
    use_total_stock: bool = True,
    progress_callback=None,
) -> BytesIO:
    """產生六個工作表：說明、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總。"""
    stats = dict(stats or {})
    match_scope = normalize_force_scope(stats.get("match_scope", match_scope))
    use_total_stock = bool(stats.get("use_total_stock", use_total_stock))
    if progress_callback:
        progress_callback(0.0, "建立 Excel 結構...")
    wb = Workbook()
    ws_guide = wb.active
    ws_guide.title = "說明"

    _basis_txt = (
        "總庫存（Shop Stock Qty (CM) + Shop On Order PO Qty (CM) + Shop Pending Receive，缺在途欄時＝淨庫存）"
        if use_total_stock else "淨庫存（Shop Stock Qty (CM)）"
    )
    _params = [
        ("模式用途", "強制清貨（全 SKU）：退倉、換季、轉陳列時把指定店舖的貨全數清走"),
        ("清貨清單", (
            f"上載檔全部 SKU（未另行收窄）" if not stats.get("sku_list_size")
            else f"自訂 SKU 清單：{int(stats.get('sku_list_size', 0)):,} 個 SKU"
        )),
        ("轉出店舖", f"已選店舖中共 {int(stats.get('out_sites', 0)):,} 間有可清貨的列（未納入者見警告）"),
        ("配對範圍", force_scope_label(match_scope)),
        ("Shop Nature 篩選", nature_label),
        ("MCH 篩選（執行前）", mch_filter_label),
        ("來源範圍", "不限 RP Type：ND 全數清出；RF 只出「Shop Stock Qty (CM) − Safety Stock」以上（保留 Safety）"),
        ("來源銷售條件", "不看 Sold Qty (P90D)，有銷量與無銷量一律清出（有銷量者排在無銷量之後）"),
        ("接收店定義", "RP Type＝RF、非轉出店舖、未達接收上限；不限 OM 或同 OM 見上一行「配對範圍」"),
        ("接收上限", force_capacity_label()),
        ("缺口口徑", _basis_txt),
        ("本次結果", (
            f"轉出 {int(stats.get('out_qty', 0)):,} 件｜已分配 {int(stats.get('alloc_qty', 0)):,} 件｜"
            f"未分配 {int(stats.get('unalloc_qty', 0)):,} 件（{int(stats.get('unalloc_skus', 0)):,} 個 SKU）｜"
            f"ND {int(stats.get('nd_out_qty', 0)):,} 件、RF {int(stats.get('rf_out_qty', 0)):,} 件"
        )),
    ]
    _logic = [
        "清貨清單：預設為上載檔的全部 SKU（每個 Site Code × SKU 一列）；不退貨、不設百分比或件數上限，"
        "唯一限制來自接收店容量。來源檔的 SKU 就是清單，不需要額外 ALL 欄。",
        f"配對範圍：{force_scope_label(match_scope)}。"
        + ("只有與來源同一個 OM 的 RF 店可接收（OM 空白自成「空白」組）。" if match_scope == _FORCE_SCOPE_OM
           else "不限 OM，全港 RF 店都可接收；跨區長途調貨請先確認物流安排。"),
        "來源：ND 店舖即使有銷量亦全數清出；RF 店舖只出「Shop Stock Qty (CM) − Safety Stock」以上部分，"
        "保留其 Safety 水平（Safety 空白視為 0，即全清）。",
        "接收容量：每間接收店上限 = max(Safety Stock × 2, 3) 件，不必先有缺口；"
        "已收數量會扣減該店剩餘容量。",
        f"接收次序：① 無貨優先（{_basis_txt} = 0 且有銷量）→ ② 低於 Safety → ③ 容量內接收；"
        "同級按 Sold Qty (P90D) 降序，再按 Site Code。",
        "配對：逐個來源清貨（ND 無銷量 → ND 有銷量 → RF），把該來源的貨按接收次序填入有空位的店舖，"
        "再處理下一個來源；同一個 SKU 的多間來源店會依次序接力。",
        "「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與容量），請先修正來源資料。",
        "MCH 篩選（執行前）：按 Adj. MCH1 排除分類；被排除的分類不會清出，亦不會作為接收店。",
        "本模式不做周轉天數、14 日線判斷，也不按銷售比例分配或設 Safety 缺口上限——"
        "清不完的貨留在原店，並列於「SKU 轉貨彙總」的未分配量。",
    ]
    _tips = [
        "轉出店舖須於網頁先勾選；只有勾選店舖的貨會被清出，其他店舖不受影響。",
        "清貨前請確認接收店真的需要該 SKU：本模式不要求接收店有缺口，只受 max(Safety × 2, 3) 上限約束，"
        "個別店舖可能收到高於 Safety 的貨。",
        "出現大量「無可接收店舖（保留原店）」時，通常是沒有 RF 店或全部接收店已滿上限；"
        "可改用跨 OM，或先清理其他店舖的庫存。",
        "RF 來源只出 Safety 以上部分；如要連 Safety 一併清走，請改用「ND 清貨轉貨（同 OM）」或其他模式。",
        "分配後可於轉貨單直接修改數量，修改後請重新核對各 SKU 的轉出與接收總量。",
    ]
    _write_guide_sheet(
        ws_guide,
        title="強制清貨（全 SKU）說明",
        subtitle="E 家族強制清貨清單：指定店舖的貨全清，接收店按 max(Safety × 2, 3) 容量吸收",
        params=_params,
        logic=_logic,
        sheet_rows=[
            ("轉貨單", "每行一筆：轉出店（含 OM、Sold Qty (P90D)、淨庫存、總庫存、可轉出量）→ 接收店（含 OM、Nature、Safety Stock、淨庫存、總庫存、需求、接收後庫存與需求餘額）、來源類型、接收類型與轉貨數量（黃色＝轉出店與轉貨數量、淺藍色＝接收店相關欄位）", "執行清貨的依據；同一接收店若有多行，代表多間轉出店供貨"),
            ("轉出店舖彙總", "每間轉出店的轉出 SKU 數、轉出總量、已分配與未分配", "未分配 > 0 表示沒有可接收店舖或容量已滿，需人工確認"),
            ("接收店舖彙總", "每間接收店的接收 SKU 數、接收總量、接收前後庫存、需求合計與需求餘額", "接收後庫存可用來核對是否超出 max(Safety × 2, 3)"),
            ("SKU 轉貨彙總", "每個 SKU 的轉出店數、轉出總量、可接收店數與分配結果", f"狀態為「{_FORCE_STATUS_NO_RECEIVER}」或「{_FORCE_STATUS_CAP_FULL}」者不會全數清出"),
            ("MCH1 分類彙總", "按 Adj. MCH1 的分類：轉出／接收 SKU 數與件數、未分配件數", "未分配 > 0 的分類表示接收容量不足；「(空白)」表示來源檔該欄空白"),
        ],
        tips=_tips,
    )

    if progress_callback:
        progress_callback(0.3, "建立轉貨單...")
    ws_plan = wb.create_sheet(title="轉貨單")
    _write_transfer_table(
        ws_plan, plan_df, auto_filter=True,
        column_styles=_PLAN_STYLES,
        bold_data_columns=_PLAN_BOLD,
    )

    if progress_callback:
        progress_callback(0.5, "建立轉出店舖彙總...")
    ws_out = wb.create_sheet(title="轉出店舖彙總")
    _write_transfer_table(ws_out, out_shop_df)

    if progress_callback:
        progress_callback(0.6, "建立接收店舖彙總...")
    ws_in = wb.create_sheet(title="接收店舖彙總")
    _write_transfer_table(ws_in, in_shop_df)

    if progress_callback:
        progress_callback(0.7, "建立 SKU 轉貨彙總...")
    ws_sku = wb.create_sheet(title="SKU 轉貨彙總")
    _write_transfer_table(ws_sku, sku_df, auto_filter=True)

    if progress_callback:
        progress_callback(0.8, "建立 MCH1 分類彙總...")
    ws_mch = wb.create_sheet(title=_TRANSFER_MCH_SHEET)
    _write_transfer_table(
        ws_mch,
        mch_df if mch_df is not None else pd.DataFrame(columns=_TRANSFER_MCH_SUMMARY_COLUMNS),
        auto_filter=True,
    )
    wb.properties.title = "強制清貨（全 SKU）"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    if progress_callback:
        progress_callback(1.0, "完成")
    return buf
