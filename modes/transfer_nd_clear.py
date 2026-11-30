# -*- coding: utf-8 -*-
"""ND 清貨轉貨（同 OM）：照「D 清貨轉貨／D2 清貨轉貨（ND 限定）」的邏輯，
由指定 ND 店舖把貨清往同一個 OM 的 RF 缺貨店。

與 ND SKU with Stock Review（轉貨模式）的分別：
- 舊模式不分 OM、接收店按 Sold Qty (P90D) 的銷售比例分配，只求全數出貨。
- 本模式按 D／D2 的清貨邏輯：只配同一個 OM 的 RF 店，接收量按該店的
  **Safety Stock 缺口**（緊急缺貨／潛在缺貨兩級）決定，並刻意避免來源轉後剩 1 件。

規則：
1. 來源（``scope`` 控制清貨範圍）
   - ``"zero"``（預設，＝D2 清貨轉貨（ND 限定））：RP Type＝ND、Sold Qty (P90D) ≤ 0、
     Shop Stock Qty (CM) > 0 的列，全數轉出（標示「ND清貨轉出」）。
   - ``"all"``（＝D 清貨轉貨）：RP Type＝ND、Shop Stock Qty (CM) > 0 的列全數轉出；
     其中無銷量者標示「ND清貨轉出」、有銷量者標示「ND轉出」，無銷量者優先清走。
2. 可轉量 = 全數淨庫存（Shop Stock Qty (CM)），不設上限，只受接收需求限制。
3. 接收（需求方）
   - RP Type＝RF、非已選轉出店舖，且與來源同一個 OM（``OM`` 欄空白時自成「空白」組，
     全體空白視為同一個 OM；來源檔沒有 OM 欄時全部店舖同一組，並列 warning）。
   - 緊急缺貨（優先 1）：淨庫存 = 0 且有銷量 → 需求 = max(Safety Stock, 2)。
   - 潛在缺貨（優先 2）：淨庫存 < Safety Stock → 需求 = Safety Stock − 淨庫存。
   - 排序：緊急先於潛在；同級按 Sold Qty (P90D) 降序，再按 Site Code 升序。
4. 配對：逐個來源清貨（無銷量 ND 先、有銷量 ND 後，同級按 Site Code），
   把該來源的貨按接收店優先次序填滿；``receiver_limit`` 控制每個來源最多配幾間接收店：
   - ``None``：不限（每間最多收其需求）；
   - ``2``：每個來源最多 2 間，每間最多收其需求；
   - ``"optimized"``：每個來源最多 2 間，每間可收需求 × 2（＝200%，補償店數減少）。
5. 避免來源剩 1 件：某來源轉出後只剩 1 件時，先試多轉 1 件（全數轉出）；
   若接收店已無需求，則少轉 1 件（保留 2 件）。
6. MCH 篩選（選填）：執行前可按 Adj. MCH1 排除分類，對轉出與接收兩側同時生效。
7. 「Site Code × SKU」重複列一律停止計算；RP Type 非 RF／ND 的列不納入轉出與接收。
8. A1 — RF 亦可作來源（``allow_rf_source``，只在「全部 ND」時生效）：已選店舖中
   RF 總庫存 > Safety 且非同組最高銷量者，可轉量 = min(總 − Safety, max(總×50%, 2), 淨)，
   來源類型標示「RF過剩轉出」，配對次序排在兩種 ND 來源之後（對應 D 的 RF 過剩轉出／B 規則）。
9. A2 — 缺貨判定口徑（``use_total_stock``，預設開）：接收需求與「幾乎無貨」判定改用
   **總庫存 = 淨庫存 + 在途**（``Shop On Order PO Qty (CM)`` + ``Shop Pending Receive``），
   避免向已在補貨途中的店重複補；來源檔沒有在途欄時總庫存＝淨庫存（行為與只用淨庫存相同）。
   轉貨單另列「轉出店總庫存 (件)」「轉出店可轉出量 (件)」「接收店總庫存 (件)」供稽核。

本模式不做周轉天數或 14 日線判斷，也不設銷量比例分配與 14 日封頂——
接收量一律以 Safety Stock 缺口為準（與 D／D2 一致）。

只引用 modes.common 與同族的 modes.transfer_p90d（沿用其清理、MCH 篩選、
彙總與寫表工具），不引入新的模式間循環引用。
"""
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl import Workbook

from modes.common import (
    _clean_dataframe,
    _compute_raw_extra_columns,
    _resolve_column_name,
    _safe_default_series,
    _safe_numeric,
    _safe_sku,
    _write_guide_sheet,
    validate_input,
)
from modes.transfer_p90d import (
    _TRANSFER_MCH1_COL,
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
    _text_column,
    _with_total_row,
    _write_transfer_table,
    build_mch_options,
)

__all__ = [
    "build_merged_plan",
    "build_nd_clear_candidates",
    "build_mch_options",
    "clear_scope_label",
    "clear_receiver_cap_label",
    "clear_receiver_limit_label",
    "transform_nd_clear_transfer",
    "generate_excel_nd_clear_transfer",
]

_CLEAR_REQUIRED = ["Site Code", "SKU", "Sold Qty (P90D)", "Shop Stock Qty (CM)", "RP Type", "Adj. Safety Stock"]

# 清貨範圍：zero＝只清無銷量 ND（D2）；all＝全部 ND（D）
_CLEAR_SCOPE_ZERO = "zero"
_CLEAR_SCOPE_ALL = "all"
_CLEAR_SCOPE_LABELS = {
    _CLEAR_SCOPE_ZERO: "只清無銷量 ND（D2 清貨轉貨（ND 限定）邏輯）",
    _CLEAR_SCOPE_ALL: "全部 ND（D 清貨轉貨邏輯：無銷量先清，有銷量照轉）",
}
# 來源類型（寫入轉貨單）：無銷量＝清貨、有銷量＝ND 轉出
_CLEAR_SRC_TYPE_ZERO = "ND清貨轉出"
_CLEAR_SRC_TYPE_SALES = "ND轉出"
# A1：RF 過剩亦可作來源（D 邏輯的「RF 過剩轉出」，按 B 規則）
_CLEAR_SRC_TYPE_RF = "RF過剩轉出"
# 來源清貨次序：無銷量 ND → 有銷量 ND → RF 過剩（與 D 家族的配對次序一致）
_CLEAR_SRC_ORDER = {
    _CLEAR_SRC_TYPE_ZERO: 0,
    _CLEAR_SRC_TYPE_SALES: 1,
    _CLEAR_SRC_TYPE_RF: 2,
}
# B 規則：RF 可轉量 = min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)
_CLEAR_RF_MAX_RATIO = 0.5
_CLEAR_RF_FLOOR = 2
# A2：總庫存 = 淨庫存 + 在途（Shop On Order PO Qty (CM) + Shop Pending Receive）
_CLEAR_PO_COL = "Shop On Order PO Qty (CM)"
_CLEAR_PENDING_COL = "Shop Pending Receive"
# A4：接收優先次序 Tourist → Mix → Non Tourist（對應 E1b 的 T → M → 其他）
_CLEAR_NATURE_PRIORITY = {"Tourist": 0, "Mix": 1, "Non Tourist": 2}
_CLEAR_NATURE_PRIORITY_LABEL = "Tourist → Mix → Non Tourist"
# 接收類型：緊急缺貨優先 1、潛在缺貨優先 2
_CLEAR_RCV_TYPE_URGENT = "緊急缺貨補貨"
_CLEAR_RCV_TYPE_POTENTIAL = "潛在缺貨補貨"
_CLEAR_URGENT_FLOOR = 2
# 每個來源最多配幾間接收店：None＝不限、2＝最多 2 間、"optimized"＝最多 2 間且每間 target ×2
_CLEAR_RECEIVER_LIMITED = 2
_CLEAR_RECEIVER_OPTIMIZED = "optimized"
_CLEAR_RECEIVER_OPTIMIZED_MULT = 2
_CLEAR_RECEIVER_LIMIT_LABELS = {
    _CLEAR_RECEIVER_OPTIMIZED: "最多 2 間（優化版：每間可收需求 ×2）",
}
# A3：優化版的接收上限倍數（1×／1.5×／2×）與最少件數（0＝不設，3＝E 家族口徑）
_CLEAR_RECEIVER_MULTS = (1.0, 1.5, 2.0)
_CLEAR_RECEIVER_FLOOR_OPTIONS = (0, 3)

_CLEAR_STATUS_ALLOCATED = "已全數分配"
_CLEAR_STATUS_NO_RECEIVER = "無同 OM 的 RF 缺貨店（保留原店）"
_CLEAR_STATUS_DEMAND_FULL = "接收店需求已滿（保留原店）"

_CLEAR_CANDIDATE_COLUMNS = [
    "Site Code", "Shop Name", "Shop Nature", "OM",
    "ND SKU 數", "無銷量 ND SKU 數", "有銷量 ND SKU 數", "RF 過剩 SKU 數", "可轉出庫存 (件)",
]

_CLEAR_PLAN_COLUMNS = [
    "轉出 Site Code", "轉出 Shop Name", "轉出店 OM", "轉出店 Sold Qty (P90D)",
    "轉出店 Shop Stock Qty (CM) 調前", "轉出店總庫存 (件)", "轉出店可轉出量 (件)",
    "接收 Site Code", "接收 Shop Name", "接收店 OM", "接收店 Shop Nature",
    "Brand", "SKU", "SKU Desc", "Buyer", "Adj. MCH1", "Supply Source",
    "轉貨數量 (件)", "來源類型", "接收類型",
    "接收店 Safety Stock (現時)", "接收店 Shop Stock Qty (CM) 調前", "接收店總庫存 (件)",
    "接收店需求 (件)", "接收後庫存 (件)", "接收後需求餘額 (件)",
]

_CLEAR_OUT_COLUMNS = [
    "Site Code", "Shop Name", "Shop Nature", "OM",
    "轉出 SKU 數", "轉出總量 (件)", "已分配 (件)", "未分配 (件)", "接收店舖數",
]

_CLEAR_MERGED_SHEET = "合併轉貨單"
_CLEAR_MERGED_COLUMNS = [
    "接收 Site Code", "接收 Shop Name", "接收店 OM", "接收店 Shop Nature",
    "Brand", "SKU", "SKU Desc", "Buyer", "Adj. MCH1", "Supply Source",
    "轉貨數量 (件)", "轉出店數", "轉出明細（Site Code:件）", "來源類型", "接收類型",
    "接收店 Safety Stock (現時)", "接收店總庫存 (件)", "接收店需求 (件)",
    "接收後庫存 (件)", "接收後需求餘額 (件)",
]

_CLEAR_IN_COLUMNS = [
    "Site Code", "Shop Name", "Shop Nature", "OM",
    "接收 SKU 數", "接收總量 (件)", "接收前庫存 (件)", "接收後庫存 (件)",
    "需求合計 (件)", "需求餘額 (件)", "涉及轉出店舖數",
]

_CLEAR_SKU_COLUMNS = [
    "Brand", "SKU", "SKU Desc", "Buyer", "Adj. MCH1",
    "轉出店舖數", "轉出總量 (件)", "需求店舖數", "實際接收店舖數", "已分配總量 (件)", "未分配量 (件)", "狀態",
]

# 「轉貨單」欄位分組著色（表頭底色、資料底色）：黃＝轉出店與轉貨數量、淺藍＝接收店相關欄位。
# 色值與 modes/transfer_p90d.py 的兩個轉貨模式一致，令三張轉貨單看起來同一套。
_CLEAR_PLAN_HEAD_OUT = "FFD966"
_CLEAR_PLAN_TINT_OUT = "FFF2CC"
_CLEAR_PLAN_HEAD_IN = "9DC3E6"
_CLEAR_PLAN_TINT_IN = "DDEBF7"

_CLEAR_PLAN_STYLES = {
    "轉出 Site Code": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出 Shop Name": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出店 OM": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出店 Sold Qty (P90D)": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出店 Shop Stock Qty (CM) 調前": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出店總庫存 (件)": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉出店可轉出量 (件)": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "轉貨數量 (件)": (_CLEAR_PLAN_HEAD_OUT, _CLEAR_PLAN_TINT_OUT),
    "接收 Site Code": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收 Shop Name": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店 OM": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店 Shop Nature": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收類型": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店 Safety Stock (現時)": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店 Shop Stock Qty (CM) 調前": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店總庫存 (件)": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收店需求 (件)": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收後庫存 (件)": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
    "接收後需求餘額 (件)": (_CLEAR_PLAN_HEAD_IN, _CLEAR_PLAN_TINT_IN),
}
_CLEAR_PLAN_BOLD_COLUMNS = ("轉貨數量 (件)",)


def clear_scope_label(scope) -> str:
    """清貨範圍的顯示文字。"""
    return _CLEAR_SCOPE_LABELS.get(str(scope or _CLEAR_SCOPE_ZERO).strip().lower() or _CLEAR_SCOPE_ZERO,
                                   _CLEAR_SCOPE_LABELS[_CLEAR_SCOPE_ZERO])


def clear_receiver_cap_label(receiver_limit, receiver_mult=None, receiver_floor=None) -> str:
    """A3：優化版的接收上限說明（倍數＋最少件數）；非優化版沿用原標籤。"""
    if _normalize_receiver_limit(receiver_limit) != _CLEAR_RECEIVER_OPTIMIZED:
        return clear_receiver_limit_label(receiver_limit)
    mult = _normalize_receiver_mult(receiver_mult if receiver_mult is not None
                                    else _CLEAR_RECEIVER_OPTIMIZED_MULT)
    floor = _normalize_receiver_floor(receiver_floor)
    if mult == 1.0:
        body = f"每間可收 max(需求, {floor}) 件" if floor else "每間可收需求（不放大）"
    elif floor:
        body = f"每間可收 max(需求 × {mult:g}, {floor}) 件"
    else:
        body = f"每間可收需求 × {mult:g}"
    return f"最多 2 間（優化版：{body}）"


def clear_receiver_limit_label(receiver_limit=None) -> str:
    """每個來源的接收店數上限顯示文字（None＝不限、2＝最多 2 間、"optimized"＝最多 2 間且 target ×2）。"""
    if receiver_limit is None:
        return "不限（每個來源可配多間同 OM 的 RF 缺貨店，每間最多收其需求）"
    if isinstance(receiver_limit, str) and receiver_limit.strip().lower() == _CLEAR_RECEIVER_OPTIMIZED:
        return _CLEAR_RECEIVER_LIMIT_LABELS[_CLEAR_RECEIVER_OPTIMIZED]
    return f"最多 {int(receiver_limit)} 間（每間最多收其需求）"


def _normalize_scope(scope) -> str:
    txt = str(scope or _CLEAR_SCOPE_ZERO).strip().lower()
    if txt in (_CLEAR_SCOPE_ALL, "d", "全部", "all"):
        return _CLEAR_SCOPE_ALL
    return _CLEAR_SCOPE_ZERO


def _normalize_receiver_mult(value) -> float:
    """A3：優化版接收上限倍數，只接受 1／1.5／2，其他值回到 2。"""
    try:
        num = float(value)
    except (TypeError, ValueError):
        return float(_CLEAR_RECEIVER_OPTIMIZED_MULT)
    return num if num in _CLEAR_RECEIVER_MULTS else float(_CLEAR_RECEIVER_OPTIMIZED_MULT)


def _normalize_receiver_floor(value) -> int:
    """A3：優化版的最少接收件數（0 或 3）。"""
    try:
        num = int(value)
    except (TypeError, ValueError):
        return 0
    return num if num in _CLEAR_RECEIVER_FLOOR_OPTIONS else 0


def _normalize_receiver_limit(receiver_limit):
    if receiver_limit is None:
        return None
    if isinstance(receiver_limit, str):
        txt = receiver_limit.strip().lower()
        if txt in ("", "none", "unlimited"):
            return None
        if txt in (_CLEAR_RECEIVER_OPTIMIZED, "opt", "2opt"):
            return _CLEAR_RECEIVER_OPTIMIZED
        receiver_limit = int(txt)
    limit = int(receiver_limit)
    if limit <= 0:
        return None
    return limit


def _receiver_limit_count(receiver_limit) -> int | None:
    """每個來源最多可配幾間接收店（None＝不限；"optimized" 同為 2 間）。"""
    if receiver_limit is None:
        return None
    if isinstance(receiver_limit, str):
        return _CLEAR_RECEIVER_LIMITED
    return int(receiver_limit)


def _check_columns(df_input: pd.DataFrame) -> None:
    missing = validate_input(df_input)
    if missing:
        raise ValueError(f"缺少必要欄位: {', '.join(missing)}")
    avail = set(df_input.columns)
    missing = [c for c in _CLEAR_REQUIRED if _resolve_column_name(c, avail) is None]
    if missing:
        raise ValueError(f"缺少必需欄位: {', '.join(missing)}")


def _prepare_clear_base(df_input: pd.DataFrame, shop_natures: list[str] | None = None,
                        progress_callback=None) -> tuple[pd.DataFrame, list[str], dict]:
    """清理輸入並組出本模式的基礎欄位；回傳 (base, warnings, meta)。

    ``Site Code × SKU`` 重複列一律停止計算（與其他轉貨模式同一準則），
    因為重複列會重複計算庫存與需求。
    """
    _check_columns(df_input)
    warnings: list[str] = []
    df = _clean_dataframe(df_input, shop_natures=shop_natures, progress_callback=progress_callback)
    df = df.reset_index(drop=True)
    avail = set(df.columns)
    meta = {
        "rp_col": _resolve_column_name("RP Type", avail),
        "om_col": _resolve_column_name("OM", avail),
        "safety_col": _resolve_column_name("Adj. Safety Stock", avail),
        "mch2_col": _resolve_column_name("MCH2", avail),
        "po_col": _resolve_column_name(_CLEAR_PO_COL, avail),
        "pending_col": _resolve_column_name(_CLEAR_PENDING_COL, avail),
    }
    if df.empty:
        return pd.DataFrame(), warnings, meta
    if not meta.get("om_col"):
        warnings.append("來源缺少「OM」欄位：無法按 OM 分組，全部店舖視為同一個 OM（等同不限 OM）配對。")
    if "Item_Shop" not in df.columns:
        warnings.append("來源缺少 Item_Shop 欄位，Shop Name 與 SKU Desc 留空。")
    df = _compute_raw_extra_columns(df)
    _stock = np.floor(_safe_numeric(df["Shop Stock Qty (CM)"]) + 1e-9)
    _po = _safe_numeric(df[meta["po_col"]]) if meta.get("po_col") else pd.Series(0.0, index=df.index)
    _pending = _safe_numeric(df[meta["pending_col"]]) if meta.get("pending_col") else pd.Series(0.0, index=df.index)
    base = pd.DataFrame({
        "_site": _text_column(df, "Site Code"),
        "_sku": df["SKU"].apply(_safe_sku).fillna("").astype(str).str.strip(),
        "_sales": _safe_numeric(df["Sold Qty (P90D)"]),
        "_stock": _stock,
        # 總庫存（A2）＝ 淨庫存 + 在途；來源檔沒有在途欄時恆等於淨庫存
        "_total": (_stock + np.floor(_po + 1e-9) + np.floor(_pending + 1e-9)).clip(lower=0),
        "_safety": _safe_numeric(df[meta["safety_col"]]) if meta.get("safety_col") else pd.Series(0.0, index=df.index),
        "_nature": _text_column(df, "Shop Nature"),
        "_om": _text_column(df, "OM"),
        "_name": _text_column(df, "Shop Name"),
        "_rp": _text_column(df, "RP Type").str.upper(),
        "Brand": _text_column(df, "Brand"),
        "Buyer": _text_column(df, "Buyer"),
        "SKU Desc": _text_column(df, "SKU Desc"),
        "Adj. MCH1": _text_column(df, _TRANSFER_MCH1_COL),
        "_mch2": (
            _text_column(df, meta["mch2_col"]) if meta.get("mch2_col")
            else _safe_default_series("", df.index)
        ),
        "Supply Source": _text_column(df, "Supply Source"),
    })
    keep = (base["_site"] != "") & (base["_sku"] != "")
    skipped = int((~keep).sum())
    if skipped:
        warnings.append(f"{skipped} 列因 Site Code 或 SKU 空白已略過。")
    base = base[keep].reset_index(drop=True)
    dup_n = int(base.duplicated(["_site", "_sku"]).sum())
    if dup_n:
        dup_keys = base.loc[base.duplicated(["_site", "_sku"], keep=False), ["_site", "_sku"]].drop_duplicates()
        examples = "、".join(
            f"{site} / {sku}" for site, sku in dup_keys.head(5).itertuples(index=False, name=None)
        )
        raise ValueError(
            f"偵測到「Site Code × SKU」重複列 {dup_n} 列、{len(dup_keys)} 組（例如：{examples}），"
            "可能重複計算庫存與需求；每間店舖的每個 SKU 必須只有一列，請修正來源資料後再執行。"
        )
    _nonstd = int((~base["_rp"].isin([_TRANSFER_RP_RF, _TRANSFER_RP_ND])).sum())
    if _nonstd:
        warnings.append(
            f"有 {_nonstd:,} 列 RP Type 非 RF／ND（空白或其他值），一律不納入轉出與接收。"
        )
    return base, warnings, meta


def _source_pool(base: pd.DataFrame, scope: str,
                 exclude_natures: tuple[str, ...] | None = None) -> pd.DataFrame:
    """可轉出來源：RP Type＝ND 且有庫存；``scope="zero"`` 時只收無銷量 ND。

    ``exclude_natures``（A4）為不作來源的 Shop Nature（已正規化為小寫、去空格）。
    """
    pool = base[(base["_rp"] == _TRANSFER_RP_ND) & (base["_stock"] > 0)]
    if scope == _CLEAR_SCOPE_ZERO:
        pool = pool[pool["_sales"] <= 0]
    if exclude_natures:
        pool = pool[~pool["_nature"].str.strip().str.lower().isin(exclude_natures)]
    return pool


def _normalize_natures(natures) -> tuple[str, ...]:
    """把 Shop Nature 清單正規化為小寫、去前後空格、去重（A4 比對用）。"""
    if not natures:
        return ()
    out: list[str] = []
    for n in natures:
        txt = str(n).strip().lower()
        if txt and txt not in out:
            out.append(txt)
    return tuple(out)


def _nature_labels(natures) -> list[str]:
    """把已正規化的 Nature 還原為慣用寫法（Tourist／Mix／Non Tourist），其餘保留原字。"""
    canon = {k.lower(): k for k in _CLEAR_NATURE_PRIORITY}
    return [canon.get(n, n) for n in _normalize_natures(natures)]


def _excluded_source_warning(base: pd.DataFrame, sites: set[str],
                            exclude_natures: tuple[str, ...]) -> str:
    """A4：列出因 Shop Nature 被排除、未作來源的列數與件數。"""
    if not exclude_natures:
        return ""
    hit = base[
        base["_site"].isin(sites)
        & (base["_rp"] == _TRANSFER_RP_ND)
        & (base["_stock"] > 0)
        & base["_nature"].str.strip().str.lower().isin(exclude_natures)
    ]
    if hit.empty:
        return ""
    names = "、".join(sorted({n for n in base["_nature"].unique()
                              if str(n).strip().lower() in exclude_natures})) or "、".join(
        _nature_labels(exclude_natures))
    return (
        f"Shop Nature＝{names} 已設為不作來源：共 {len(hit):,} 列、"
        f"{int(hit['_stock'].sum()):,} 件不轉出（其他 Nature 不受影響）。"
    )


def _top_rf_sellers(base: pd.DataFrame) -> set[tuple[str, str]]:
    """同組（SKU × OM）銷量最高的 RF 店舖，不可作 RF 來源（B 規則）。

    同組 RF 銷量全部相同或全為 0 時最高銷量保護失效（無法分辨誰是主力店），
    該組不設限制——與 D／B 的實際行為一致。
    """
    rf = base[base["_rp"] == _TRANSFER_RP_RF]
    if rf.empty:
        return set()
    protected: set[tuple[str, str]] = set()
    for (sku, om), grp in rf.groupby(["_sku", "_om"], sort=False):
        sales = grp["_sales"]
        if sales.nunique(dropna=False) <= 1:
            continue
        top = sales.max()
        for site, s in zip(grp["_site"], sales):
            if s == top:
                protected.add((sku, site))
    return protected


def _rf_source_rows(base: pd.DataFrame, sites: set[str], scope: str, use_total: bool,
                    exclude_natures: tuple[str, ...] | None = None) -> pd.DataFrame:
    """A1：RF 過剩來源（D 邏輯）。只收已選店舖中符合 B 規則的 RF 列。

    可轉量 qty = min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)；
    總庫存 > Safety 才可出，且同組銷量最高的 RF 店舖受保護。
    只清無銷量 ND（D2 邏輯）時不啟用 RF 來源。
    """
    if scope != _CLEAR_SCOPE_ALL:
        return base.iloc[0:0].assign(qty=pd.Series(dtype=int))
    basis_col = "_total" if use_total else "_stock"
    rf = base[(base["_rp"] == _TRANSFER_RP_RF) & (base["_site"].isin(sites))].copy()
    if exclude_natures and not rf.empty:
        rf = rf[~rf["_nature"].str.strip().str.lower().isin(exclude_natures)]
    if rf.empty:
        return rf.assign(qty=pd.Series(dtype=int))
    basis = rf[basis_col]
    safety = rf["_safety"].clip(lower=0)
    qty = np.minimum(
        (basis - safety).clip(lower=0),
        np.maximum(np.floor(basis * _CLEAR_RF_MAX_RATIO + 1e-9), _CLEAR_RF_FLOOR),
    )
    qty = np.minimum(qty, rf["_stock"].clip(lower=0))
    rf["qty"] = np.floor(np.asarray(qty, dtype=float) + 1e-9).astype(int)
    rf = rf[(basis > safety) & (rf["qty"] > 0)]
    if rf.empty:
        return rf
    protected = _top_rf_sellers(base)
    if protected:
        keep = [
            (sku, site) not in protected
            for sku, site in zip(rf["_sku"], rf["_site"])
        ]
        rf = rf[keep]
    return rf


def _demand_table(base: pd.DataFrame, exclude_sites: set[str], use_total: bool = True,
                  prioritize_nature: bool = False) -> pd.DataFrame:
    """接收店需求表：RF、非轉出店舖，緊急缺貨／潛在缺貨兩級。

    ``use_total=True``（A2）時以**總庫存**（淨 + 在途）判斷缺貨，避免向已在
    補貨途中的店重複補貨；``False`` 時沿用淨庫存（＝來源檔沒有在途欄時的行為）。

    ``prioritize_nature=True``（A4）時，同級缺口內再按 Shop Nature 排序
    （Tourist → Mix → Non Tourist → 其他），對應 E1b 的「先補遊客區」。

    回傳欄位：_sku / _site / _sales / _stock / _total / _safety / _om / _nature /
    tier / priority / demand / rcv_type。
    """
    rows = base[(base["_rp"] == _TRANSFER_RP_RF) & (~base["_site"].isin(exclude_sites))].copy()
    if rows.empty:
        return rows.assign(tier=pd.Series(dtype=int), priority=pd.Series(dtype=int),
                           demand=pd.Series(dtype=float),
                           rcv_type=pd.Series(dtype=object))
    safety = rows["_safety"].clip(lower=0)
    stock = rows["_stock"]
    basis = rows["_total"] if use_total else stock
    sales = rows["_sales"]
    urgent = (basis <= 0) & (sales > 0)
    urgent_demand = np.maximum(safety, _CLEAR_URGENT_FLOOR)
    potential = (~urgent) & (basis < safety)
    potential_demand = (safety - basis).clip(lower=0)
    demand = np.where(urgent, urgent_demand, np.where(potential, potential_demand, 0))
    rows["tier"] = np.where(urgent, 1, 2).astype(int)
    rows["demand"] = np.floor(np.asarray(demand, dtype=float) + 1e-9).astype(int)
    rows["rcv_type"] = np.where(urgent, _CLEAR_RCV_TYPE_URGENT,
                                np.where(potential, _CLEAR_RCV_TYPE_POTENTIAL, ""))
    if prioritize_nature:
        rows["priority"] = rows["_nature"].str.strip().map(
            lambda n: _CLEAR_NATURE_PRIORITY.get(str(n), 3)
        ).astype(int)
    else:
        rows["priority"] = 0
    return rows[rows["demand"] > 0].reset_index(drop=True)


def build_nd_clear_candidates(df_input: pd.DataFrame, shop_natures: list[str] | None = None,
                              scope: str = _CLEAR_SCOPE_ZERO, mch1_filter=None,
                              include_rf: bool = False,
                              use_total_stock: bool = True,
                              exclude_source_natures: list[str] | None = None) -> pd.DataFrame:
    """候選轉出店舖一覽（RP Type＝ND 且有庫存；``scope="zero"`` 只列無銷量 ND 的店舖）。

    ``include_rf=True``（A1，只清無銷量 ND 時不生效）時，另把「RF 過剩」可轉出的店舖
    一併列出（可轉量按 B 規則），令使用者可以勾選它們作來源。

    ``exclude_source_natures``（A4）為不作來源的 Shop Nature，該 Nature 的列不計入候選清單。

    ``mch1_filter`` 為執行前的 MCH1 篩選（None 或包含全部值＝不排除）。
    """
    scope = _normalize_scope(scope)
    exclude_natures = _normalize_natures(exclude_source_natures)
    base, _warnings, _meta = _prepare_clear_base(df_input, shop_natures=shop_natures)
    if base.empty:
        return pd.DataFrame(columns=_CLEAR_CANDIDATE_COLUMNS)
    base = _apply_mch_filter(base, mch1_filter=mch1_filter)
    pool = _source_pool(base, scope, exclude_natures)
    frames: list[pd.DataFrame] = []
    if not pool.empty:
        g = pool.groupby("_site", sort=True)
        nd = pd.DataFrame({
            "Site Code": g.size().index,
            "Shop Name": g["_name"].agg(_first_nonblank).values,
            "Shop Nature": g["_nature"].agg(_mode_nonblank).values,
            "OM": g["_om"].agg(_mode_nonblank).values,
            "ND SKU 數": g["_sku"].nunique().astype(int).values,
            "可轉出庫存 (件)": g["_stock"].sum().round().astype(int).values,
        })
        zero_sites = pool[pool["_sales"] <= 0].groupby("_site")["_sku"].nunique()
        sales_sites = pool[pool["_sales"] > 0].groupby("_site")["_sku"].nunique()
        nd["無銷量 ND SKU 數"] = nd["Site Code"].map(zero_sites).fillna(0).astype(int)
        nd["有銷量 ND SKU 數"] = nd["Site Code"].map(sales_sites).fillna(0).astype(int)
        nd["RF 過剩 SKU 數"] = 0
        frames.append(nd)
    if include_rf and scope == _CLEAR_SCOPE_ALL:
        rf = _rf_source_rows(base, set(base["_site"]), scope, use_total_stock, exclude_natures)
        if not rf.empty:
            g2 = rf.groupby("_site", sort=True)
            rf_df = pd.DataFrame({
                "Site Code": g2.size().index,
                "Shop Name": g2["_name"].agg(_first_nonblank).values,
                "Shop Nature": g2["_nature"].agg(_mode_nonblank).values,
                "OM": g2["_om"].agg(_mode_nonblank).values,
                "ND SKU 數": 0,
                "無銷量 ND SKU 數": 0,
                "有銷量 ND SKU 數": 0,
                "RF 過剩 SKU 數": g2["_sku"].nunique().astype(int).values,
                "可轉出庫存 (件)": g2["qty"].sum().round().astype(int).values,
            })
            frames.append(rf_df)
    if not frames:
        return pd.DataFrame(columns=_CLEAR_CANDIDATE_COLUMNS)
    out = pd.concat(frames, ignore_index=True)
    for _c in ("ND SKU 數", "無銷量 ND SKU 數", "有銷量 ND SKU 數", "RF 過剩 SKU 數", "可轉出庫存 (件)"):
        out[_c] = out[_c].fillna(0).astype(int)
    out = out.groupby("Site Code", sort=True, as_index=False).agg({
        "Shop Name": "first", "Shop Nature": "first", "OM": "first",
        "ND SKU 數": "sum", "無銷量 ND SKU 數": "sum", "有銷量 ND SKU 數": "sum",
        "RF 過剩 SKU 數": "sum", "可轉出庫存 (件)": "sum",
    })
    return out[_CLEAR_CANDIDATE_COLUMNS].reset_index(drop=True)


def _empty_result(warnings: list[str], scope: str, receiver_limit,
                  allow_rf_source: bool = False, use_total_stock: bool = True,
                  exclude_source_natures: tuple[str, ...] = (),
                  receiver_priority: bool = False,
                  receiver_mult: float = _CLEAR_RECEIVER_OPTIMIZED_MULT,
                  receiver_floor: int = 0):
    stats = {
        "out_sites": 0, "out_skus": 0, "out_qty": 0, "in_sites": 0,
        "plan_lines": 0, "alloc_qty": 0, "unalloc_qty": 0, "unalloc_skus": 0,
        "urgent_lines": 0, "potential_lines": 0,
        "rf_out_qty": 0, "rf_src_skus": 0,
        "scope": scope, "receiver_limit": receiver_limit,
        "allow_rf_source": bool(allow_rf_source), "use_total_stock": bool(use_total_stock),
        "exclude_source_natures": tuple(_nature_labels(exclude_source_natures)),
        "receiver_priority": bool(receiver_priority),
        "receiver_mult": float(receiver_mult),
        "receiver_floor": int(receiver_floor),
    }
    return (
        pd.DataFrame(columns=_CLEAR_PLAN_COLUMNS),
        pd.DataFrame(columns=_CLEAR_OUT_COLUMNS),
        pd.DataFrame(columns=_CLEAR_IN_COLUMNS),
        pd.DataFrame(columns=_CLEAR_SKU_COLUMNS),
        pd.DataFrame(columns=_TRANSFER_MCH_SUMMARY_COLUMNS),
        stats,
        warnings,
    )


def transform_nd_clear_transfer(
    df_input: pd.DataFrame,
    transfer_out_sites: list[str],
    progress_callback=None,
    shop_natures: list[str] | None = None,
    mch1_filter=None,
    scope: str = _CLEAR_SCOPE_ZERO,
    receiver_limit=None,
    allow_rf_source: bool = False,
    use_total_stock: bool = True,
    exclude_source_natures: list[str] | None = None,
    receiver_priority: bool = False,
    receiver_mult: float = _CLEAR_RECEIVER_OPTIMIZED_MULT,
    receiver_floor: int = 0,
):
    """依指定轉出店舖產生清貨轉貨計畫（D／D2 清貨邏輯）。

    ``scope``：``"zero"``＝只清無銷量 ND（D2 邏輯）、``"all"``＝全部 ND（D 邏輯）。
    ``receiver_limit``：None＝每個來源不限接收店數、2＝最多 2 間、
    ``"optimized"``＝最多 2 間且每間可收需求 ×2。

    ``allow_rf_source``（A1，只在 ``scope="all"`` 時生效）：已選店舖中的 RF 店亦可作來源，
    可轉量按 B 規則 = min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)，
    同組（SKU × OM）銷量最高的 RF 店受保護；配對次序排在兩種 ND 來源之後。

    ``use_total_stock``（A2）：以總庫存（淨 + 在途 PO／Pending Receive）判定接收店缺貨，
    避免向已在補貨途中的店重複補；來源檔沒有在途欄時與淨庫存判定完全相同。

    ``exclude_source_natures``（A4）：不作來源的 Shop Nature（例如 Tourist 遊客店只收不出），
    只作用於來源側，接收店不受影響。

    ``receiver_mult``／``receiver_floor``（A3）：只在 ``receiver_limit="optimized"`` 時生效，
    每間接收店上限 = ``max(需求 × receiver_mult, receiver_floor)``（倍數預設 2、最少件數預設 0）。

    ``receiver_priority``（A4）：同級缺口內改按 Shop Nature 排序（Tourist → Mix →
    Non Tourist → 其他），對應 E1b「先補遊客區」；關閉時沿用銷量降序。

    回傳 (plan_df, out_shop_df, in_shop_df, sku_df, mch_df, stats, warnings)。
    """
    if progress_callback:
        progress_callback(0.0, "驗證輸入資料...")
    sites = {str(s).strip() for s in (transfer_out_sites or []) if str(s).strip()}
    if not sites:
        raise ValueError("請至少選擇一間轉出店舖。")
    scope = _normalize_scope(scope)
    receiver_limit = _normalize_receiver_limit(receiver_limit)
    allow_rf_source = bool(allow_rf_source) and scope == _CLEAR_SCOPE_ALL
    use_total_stock = bool(use_total_stock)
    exclude_natures = _normalize_natures(exclude_source_natures)
    receiver_priority = bool(receiver_priority)
    receiver_mult = _normalize_receiver_mult(receiver_mult)
    receiver_floor = _normalize_receiver_floor(receiver_floor)
    base, warnings, _meta = _prepare_clear_base(df_input, shop_natures=shop_natures,
                                                progress_callback=progress_callback)
    if base.empty:
        warnings.append("過濾後無有效資料列，沒有可轉貨的記錄。")
        return _empty_result(warnings, scope, receiver_limit, allow_rf_source, use_total_stock,
                             exclude_natures, receiver_priority, receiver_mult, receiver_floor)
    filtered = _apply_mch_filter(base, mch1_filter=mch1_filter)
    _mch_note = _mch_excluded_warning(base, filtered)
    if _mch_note:
        warnings.append(_mch_note)
    base = filtered
    if base.empty:
        warnings.append("MCH 篩選後無有效資料列，本次沒有轉出。")
        return _empty_result(warnings, scope, receiver_limit, allow_rf_source, use_total_stock,
                             exclude_natures, receiver_priority, receiver_mult, receiver_floor)
    if use_total_stock and not (_meta.get("po_col") or _meta.get("pending_col")):
        warnings.append(
            "來源檔沒有「Shop On Order PO Qty (CM)」或「Shop Pending Receive」欄，"
            "總庫存＝淨庫存（等同只用 Shop Stock Qty (CM) 判定缺貨）。"
        )

    if progress_callback:
        progress_callback(0.25, "辨識轉出與接收店舖...")
    meta = _site_meta(base)
    pool = _source_pool(base, scope, exclude_natures)
    nd_rows = pool[pool["_site"].isin(sites)].copy()
    nd_rows["qty"] = nd_rows["_stock"].round().astype(int)
    nd_rows["src_type"] = np.where(nd_rows["_sales"] > 0, _CLEAR_SRC_TYPE_SALES, _CLEAR_SRC_TYPE_ZERO)
    rf_rows = (_rf_source_rows(base, sites, scope, use_total_stock, exclude_natures)
               if allow_rf_source else base.iloc[0:0])
    if not rf_rows.empty:
        rf_rows = rf_rows.copy()
        rf_rows["src_type"] = _CLEAR_SRC_TYPE_RF
    out_rows = pd.concat([nd_rows, rf_rows], ignore_index=True) if not rf_rows.empty else nd_rows
    _nature_note = _excluded_source_warning(base, sites, exclude_natures)
    if _nature_note:
        warnings.append(_nature_note)
    missing_sites = sorted(sites - set(out_rows["_site"]))
    if missing_sites:
        if scope == _CLEAR_SCOPE_ZERO:
            warnings.append(
                "以下已選轉出店舖沒有「RP Type＝ND、無銷量且有庫存」的列，未納入轉出："
                f"{'、'.join(missing_sites)}"
            )
        elif allow_rf_source:
            warnings.append(
                "以下已選轉出店舖沒有「RP Type＝ND 且有庫存」或「RF 過剩（總庫存 > Safety）」的列，未納入轉出："
                f"{'、'.join(missing_sites)}"
            )
        else:
            warnings.append(
                "以下已選轉出店舖沒有「RP Type＝ND 且有庫存」的列，未納入轉出："
                f"{'、'.join(missing_sites)}"
            )
    if out_rows.empty:
        if scope == _CLEAR_SCOPE_ZERO:
            warnings.append(
                "已選轉出店舖沒有符合「RP Type＝ND、Sold Qty (P90D) ≤ 0 且有庫存」的資料，本次沒有轉出。"
            )
        else:
            warnings.append(
                "已選轉出店舖沒有符合「RP Type＝ND 且有庫存（Shop Stock Qty (CM) > 0）」的資料，本次沒有轉出。"
            )
        return _empty_result(warnings, scope, receiver_limit, allow_rf_source, use_total_stock,
                             exclude_natures, receiver_priority, receiver_mult, receiver_floor)

    demand = _demand_table(base, sites, use_total=use_total_stock,
                           prioritize_nature=receiver_priority)
    if demand.empty:
        warnings.append(
            "全部 RF 店舖都沒有 Safety Stock 缺口（或沒有同 SKU 的 RF 店舖），本次沒有可接收的店舖。"
        )

    out_agg = pd.DataFrame({
        "_sku": out_rows["_sku"].values,
        "_site": out_rows["_site"].values,
        "qty": out_rows["qty"].astype(int).values,
        "sales": out_rows["_sales"].astype(float).values,
        "om": out_rows["_om"].fillna("").astype(str).str.strip().values,
        "src_type": out_rows["src_type"].values,
        "stock": out_rows["_stock"].astype(float).values,
        "total": out_rows["_total"].astype(float).values,
        "Adj. MCH1": out_rows["Adj. MCH1"].values,
        "Supply Source": out_rows["Supply Source"].values,
    })
    out_agg = out_agg[out_agg["qty"] > 0].reset_index(drop=True)
    if out_agg.empty:
        warnings.append("已選轉出店舖的可轉出量均為 0，本次沒有轉出。")
        return _empty_result(warnings, scope, receiver_limit, allow_rf_source, use_total_stock,
                             exclude_natures, receiver_priority, receiver_mult, receiver_floor)
    sku_info = out_rows.groupby("_sku", sort=True).agg(
        Brand=("Brand", _first_nonblank),
        Buyer=("Buyer", _first_nonblank),
        **{
            "SKU Desc": ("SKU Desc", _first_nonblank),
            "Adj. MCH1": ("Adj. MCH1", _first_nonblank),
            "Supply Source": ("Supply Source", _first_nonblank),
        },
    ).to_dict("index")
    sku_mch_data = out_rows.groupby("_sku", sort=True).agg(
        **{"Adj. MCH1": ("Adj. MCH1", _first_nonblank), "MCH2": ("_mch2", _first_nonblank)}
    ).to_dict("index")

    in_map: dict[str, list[tuple[str, float, float]]] = {}
    if not demand.empty:
        for sku, site, sales, stock in demand[["_sku", "_site", "_sales", "_stock"]].itertuples(index=False, name=None):
            in_map.setdefault(sku, []).append((site, float(sales), float(stock)))
    demand_by_sku: dict[str, list[dict]] = {}
    if not demand.empty:
        for _sku, _site, _sales, _stock, _total, _safety, _om, _tier, _prio, _demand, _rtype in zip(
            demand["_sku"], demand["_site"], demand["_sales"], demand["_stock"], demand["_total"],
            demand["_safety"], demand["_om"], demand["tier"], demand["priority"],
            demand["demand"], demand["rcv_type"],
        ):
            demand_by_sku.setdefault(_sku, []).append({
                "site": _site, "sales": float(_sales), "stock": float(_stock), "total": float(_total),
                "safety": float(_safety), "om": _om,
                "tier": int(_tier), "priority": int(_prio),
                "demand": int(_demand), "rcv_type": _rtype,
            })

    if progress_callback:
        progress_callback(0.45, "按 Safety 缺口配對清貨...")
    plan_rows: list[dict] = []
    sku_rows: list[dict] = []
    pool_rows: list[dict] = []
    no_receiver_skus = 0
    no_receiver_qty = 0
    demand_full_skus = 0
    demand_full_qty = 0
    adjusted_pairs = 0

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
        # 來源次序：無銷量 ND（清貨）→ 有銷量 ND（ND 轉出）→ RF 過剩（D 邏輯）；同級按 Site Code
        sources.sort(key=lambda r: (_CLEAR_SRC_ORDER.get(r["src_type"], 9), r["site"]))

        # A4：同級缺口內按 Nature 優先（Tourist → Mix → Non Tourist）；關閉時沿用銷量降序
        _prio = (lambda r: r.get("priority", 0)) if receiver_priority else (lambda r: 0)
        receivers = sorted(
            demand_by_sku.get(sku, []),
            key=lambda r: (r["tier"], _prio(r), -r["sales"], r["site"]),
        )
        need_left = {r["site"]: r["demand"] for r in receivers}
        if receiver_limit == _CLEAR_RECEIVER_OPTIMIZED:
            cap_left = {
                r["site"]: max(int(np.floor(r["demand"] * receiver_mult + 0.5)), receiver_floor)
                for r in receivers
            }
        else:
            cap_left = {r["site"]: r["demand"] for r in receivers}
        remain_meta = {r["site"]: r for r in receivers}
        allocated_by_receiver: dict[str, int] = {}

        for src in sources:
            left = src["qty"]
            same_om = [r for r in receivers if str(r["om"] or "").strip() == src["om"]]
            cand = [r for r in same_om if cap_left[r["site"]] > 0]
            _limit_count = _receiver_limit_count(receiver_limit)
            if _limit_count is not None:
                cand = cand[:_limit_count]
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
            # 避免來源轉後剩 1 件：先試多轉 1 件（全數轉出），無接收空間時少轉 1 件（保留 2 件）。
            # 只適用 ND 來源（D 家族的後處理）；RF 來源按 B 規則已受 50%／2 件上限約束。
            if left == 1 and src["src_type"] != _CLEAR_SRC_TYPE_RF:
                extra = next((r for r in same_om if cap_left[r["site"]] > 0), None)
                if extra is not None:
                    site = extra["site"]
                    for i, (s, q) in enumerate(alloc):
                        if s == site:
                            alloc[i] = (s, q + 1)
                            break
                    else:
                        alloc.append((site, 1))
                    cap_left[site] -= 1
                    need_left[site] = max(0, need_left[site] - 1)
                    left = 0
                elif alloc:
                    last_site, last_qty = alloc[-1]
                    if last_qty > 1:
                        alloc[-1] = (last_site, last_qty - 1)
                    else:
                        alloc.pop()
                    cap_left[last_site] += 1
                    need_left[last_site] += 1
                    left = 2
                    adjusted_pairs += 1
            for site, qty in alloc:
                r = remain_meta[site]
                allocated_by_receiver[site] = allocated_by_receiver.get(site, 0) + qty
                plan_rows.append({
                    "轉出 Site Code": src["site"],
                    "轉出 Shop Name": meta.get(src["site"], {}).get("name", ""),
                    "轉出店 OM": src["om"],
                    "轉出店 Sold Qty (P90D)": int(round(src["sales"])),
                    "轉出店 Shop Stock Qty (CM) 調前": int(round(src["stock"])),
                    "轉出店總庫存 (件)": int(round(src["total"])),
                    "轉出店可轉出量 (件)": int(src["qty"]),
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
                    "來源類型": src["src_type"],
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
        _src_oms = {s["om"] for s in sources}
        _has_same_om = any(str(r["om"] or "").strip() in _src_oms for r in receivers)
        if total - allocated == 0:
            status = _CLEAR_STATUS_ALLOCATED
        elif not _has_same_om:
            status = _CLEAR_STATUS_NO_RECEIVER
            no_receiver_skus += 1
            no_receiver_qty += total - allocated
        else:
            status = _CLEAR_STATUS_DEMAND_FULL
            demand_full_skus += 1
            demand_full_qty += total - allocated
        sku_rows.append({
            "Brand": info.get("Brand", ""),
            "SKU": sku,
            "SKU Desc": info.get("SKU Desc", ""),
            "Buyer": info.get("Buyer", ""),
            "Adj. MCH1": info.get("Adj. MCH1", ""),
            "轉出店舖數": len(sources),
            "轉出總量 (件)": int(total),
            "需求店舖數": len(receivers),
            "實際接收店舖數": len([s for s, q in allocated_by_receiver.items() if q > 0]),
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
    plan_df = pd.DataFrame(plan_rows, columns=_CLEAR_PLAN_COLUMNS)
    if not plan_df.empty:
        plan_df = plan_df.sort_values(
            ["轉出 Site Code", "Brand", "SKU", "接收 Site Code"], kind="stable"
        ).reset_index(drop=True)

    sku_df = pd.DataFrame(sku_rows, columns=_CLEAR_SKU_COLUMNS)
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
    })[_CLEAR_OUT_COLUMNS]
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
        in_shop_df = in_site_df[_CLEAR_IN_COLUMNS]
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
        in_shop_df = pd.DataFrame(columns=_CLEAR_IN_COLUMNS)

    if progress_callback:
        progress_callback(0.8, "建立 MCH1 分類彙總...")
    mch_df = _build_mch_summary(out_agg, in_map, plan_df)

    urgent_lines = int((plan_df["接收類型"] == _CLEAR_RCV_TYPE_URGENT).sum()) if not plan_df.empty else 0
    potential_lines = int((plan_df["接收類型"] == _CLEAR_RCV_TYPE_POTENTIAL).sum()) if not plan_df.empty else 0
    rf_plan = plan_df[plan_df["來源類型"] == _CLEAR_SRC_TYPE_RF] if not plan_df.empty else plan_df
    stats = {
        "out_sites": int(len(out_site_df)),
        "out_skus": int(out_agg["_sku"].nunique()),
        "out_qty": out_qty_total,
        "in_sites": int(plan_df["接收 Site Code"].nunique()) if not plan_df.empty else 0,
        "plan_lines": int(len(plan_df)),
        "alloc_qty": alloc_qty,
        "unalloc_qty": out_qty_total - alloc_qty,
        "unalloc_skus": sum(1 for r in sku_rows if r["未分配量 (件)"] > 0),
        "urgent_lines": urgent_lines,
        "potential_lines": potential_lines,
        "rf_out_qty": int(rf_plan["轉貨數量 (件)"].sum()) if not rf_plan.empty else 0,
        "rf_src_skus": int(rf_plan["SKU"].nunique()) if not rf_plan.empty else 0,
        "scope": scope,
        "receiver_limit": receiver_limit,
        "allow_rf_source": allow_rf_source,
        "use_total_stock": use_total_stock,
        "exclude_source_natures": _nature_labels(exclude_natures),
        "receiver_priority": receiver_priority,
        "receiver_mult": receiver_mult,
        "receiver_floor": receiver_floor,
    }
    if no_receiver_skus:
        warnings.append(
            f"有 {no_receiver_skus:,} 個 SKU（共 {no_receiver_qty:,} 件）在已選轉出店舖有可轉出庫存，"
            "但同 OM 沒有 RF 缺貨店可接收，本次未能轉出，保留於原店舖；詳見「SKU 轉貨彙總」。"
        )
    if demand_full_skus:
        warnings.append(
            f"有 {demand_full_skus:,} 個 SKU（共 {demand_full_qty:,} 件）超出同 OM 接收店的 Safety Stock 缺口"
            "（已按每個來源的接收店數上限配對），未能全數轉出，保留於原店舖；詳見「SKU 轉貨彙總」。"
        )
    if adjusted_pairs:
        warnings.append(
            f"有 {adjusted_pairs:,} 個「來源 × SKU」轉出後只剩 1 件，已少轉 1 件（保留 2 件）以避開剩 1 件的孤件。"
        )

    if progress_callback:
        progress_callback(0.9, "清貨轉貨計畫完成...")
    return plan_df, out_shop_df, in_shop_df, sku_df, mch_df, stats, warnings


def build_merged_plan(plan_df: pd.DataFrame) -> pd.DataFrame:
    """A5：把同一接收店（同一 SKU）的多條來源線合併成一行。

    主表（轉貨單）保留逐個來源的明細；本表方便出貨時每店只印一行，
    「轉出明細」以「HA301:2；HA303:3」列出各來源與件數。
    """
    if plan_df is None or plan_df.empty:
        return pd.DataFrame(columns=_CLEAR_MERGED_COLUMNS)
    rows: list[dict] = []
    for (sku, site), grp in plan_df.groupby(["SKU", "接收 Site Code"], sort=True):
        first = grp.iloc[0]
        detail = "；".join(
            f"{s}:{int(q)}" for s, q in zip(grp["轉出 Site Code"], grp["轉貨數量 (件)"])
        )
        rows.append({
            "接收 Site Code": site,
            "接收 Shop Name": first["接收 Shop Name"],
            "接收店 OM": first["接收店 OM"],
            "接收店 Shop Nature": first["接收店 Shop Nature"],
            "Brand": first["Brand"],
            "SKU": sku,
            "SKU Desc": first["SKU Desc"],
            "Buyer": first["Buyer"],
            "Adj. MCH1": first["Adj. MCH1"],
            "Supply Source": first["Supply Source"],
            "轉貨數量 (件)": int(grp["轉貨數量 (件)"].sum()),
            "轉出店數": int(grp["轉出 Site Code"].nunique()),
            "轉出明細（Site Code:件）": detail,
            "來源類型": "＋".join(sorted({str(v) for v in grp["來源類型"]})),
            "接收類型": "＋".join(sorted({str(v) for v in grp["接收類型"]})),
            "接收店 Safety Stock (現時)": int(first["接收店 Safety Stock (現時)"]),
            "接收店總庫存 (件)": int(first["接收店總庫存 (件)"]),
            "接收店需求 (件)": int(first["接收店需求 (件)"]),
            "接收後庫存 (件)": int(first["接收後庫存 (件)"]),
            "接收後需求餘額 (件)": int(first["接收後需求餘額 (件)"]),
        })
    return pd.DataFrame(rows, columns=_CLEAR_MERGED_COLUMNS)


def generate_excel_nd_clear_transfer(
    plan_df: pd.DataFrame,
    out_shop_df: pd.DataFrame,
    in_shop_df: pd.DataFrame,
    sku_df: pd.DataFrame,
    mch_df: pd.DataFrame | None = None,
    stats: dict | None = None,
    nature_label: str = "全部",
    mch_filter_label: str = "全部（未排除）",
    scope: str = _CLEAR_SCOPE_ZERO,
    receiver_limit=None,
    allow_rf_source: bool = False,
    use_total_stock: bool = True,
    exclude_source_natures: list[str] | None = None,
    receiver_priority: bool = False,
    receiver_mult: float = _CLEAR_RECEIVER_OPTIMIZED_MULT,
    receiver_floor: int = 0,
    merge_lines: bool = False,
    progress_callback=None,
) -> BytesIO:
    """產生六個工作表：說明、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（無 RAW）。

    ``allow_rf_source``／``use_total_stock`` 只影響說明頁顯示的參數與規則段落。
    """
    stats = dict(stats or {})
    scope = _normalize_scope(scope)
    receiver_limit = _normalize_receiver_limit(receiver_limit)
    allow_rf_source = bool(stats.get("allow_rf_source", allow_rf_source)) and scope == _CLEAR_SCOPE_ALL
    use_total_stock = bool(stats.get("use_total_stock", use_total_stock))
    exclude_natures = _normalize_natures(
        stats.get("exclude_source_natures", exclude_source_natures)
    )
    receiver_priority = bool(stats.get("receiver_priority", receiver_priority))
    receiver_mult = _normalize_receiver_mult(stats.get("receiver_mult", receiver_mult))
    receiver_floor = _normalize_receiver_floor(stats.get("receiver_floor", receiver_floor))
    merge_lines = bool(stats.get("merge_lines", merge_lines))
    if progress_callback:
        progress_callback(0.0, "建立 Excel 結構...")
    wb = Workbook()
    ws_guide = wb.active
    ws_guide.title = "說明"

    _scope_txt = clear_scope_label(scope)
    _basis_txt = (
        "總庫存（Shop Stock Qty (CM) + Shop On Order PO Qty (CM) + Shop Pending Receive，缺在途欄時＝淨庫存）"
        if use_total_stock else "淨庫存（Shop Stock Qty (CM)）"
    )
    _params = [
        ("清貨範圍", _scope_txt),
        ("轉出店舖", f"已選店舖中共 {int(stats.get('out_sites', 0)):,} 間有可轉出的列（未納入者見警告）"),
        ("Shop Nature 篩選", nature_label),
        ("MCH 篩選（執行前）", mch_filter_label),
        ("ND 定義", "RP Type＝ND（去除前後空格、大小寫不敏感）"),
        ("RF 來源（A1）", (
            "啟用：RF 店總庫存 > Safety 亦可作來源，可轉量 = min(總−Safety, max(總×50%, 2), 淨)；"
            "同組（SKU × OM）銷量最高的 RF 店受保護，配對次序排在兩種 ND 來源之後"
            if allow_rf_source else "未啟用（RF 只收不出，D2 邏輯）"
        )),
        ("缺貨判定口徑（A2）", _basis_txt),
        ("不作來源的 Shop Nature（A4）", (
            "、".join(_nature_labels(exclude_natures)) + "（該 Nature 的列不轉出，仍可接收）"
            if exclude_natures else "無（所有 Nature 均可作來源）"
        )),
        ("接收優先次序（A4）", (
            f"{_CLEAR_NATURE_PRIORITY_LABEL}（同級缺口先補前者）"
            if receiver_priority else "不設 Nature 優先（同級按 Sold Qty (P90D) 降序）"
        )),
        ("轉出數量", "ND：Shop Stock Qty (CM) 全數；RF：按上述 B 規則上限；兩者均只受接收店缺口限制"),
        ("接收店定義", "同 SKU、同一個 OM、非轉出店舖、RP Type＝RF，且有 Safety Stock 缺口"),
        ("接收需求（緊急）", f"{'總' if use_total_stock else '淨'}庫存 = 0 且有銷量 → 補 max(Safety Stock, {_CLEAR_URGENT_FLOOR}) 件"),
        ("接收需求（潛在）", f"{'總' if use_total_stock else '淨'}庫存 < Safety Stock → 補至 Safety Stock"),
        ("每個來源的接收店數", clear_receiver_limit_label(receiver_limit)),
        ("接收上限（A3）", clear_receiver_cap_label(receiver_limit, receiver_mult, receiver_floor)),
        ("合併轉貨單（A5）", "已輸出（同一接收店同一 SKU 合併成一行，主表明細保留）" if merge_lines else "未輸出"),
        ("本次結果", (
            f"轉出 {int(stats.get('out_qty', 0)):,} 件｜已分配 {int(stats.get('alloc_qty', 0)):,} 件｜"
            f"未分配 {int(stats.get('unalloc_qty', 0)):,} 件（{int(stats.get('unalloc_skus', 0)):,} 個 SKU）"
            + (f"｜其中 RF 過剩轉出 {int(stats.get('rf_out_qty', 0)):,} 件" if allow_rf_source else "")
        )),
    ]
    _logic = [
        f"清貨範圍：{_scope_txt}。只清無銷量 ND 時，Sold Qty (P90D) > 0 的 ND 列一律不動；選「全部 ND」時，無銷量列先清（來源類型「{_CLEAR_SRC_TYPE_ZERO}」），有銷量列隨後照轉（來源類型「{_CLEAR_SRC_TYPE_SALES}」）。",
        "分組為 SKU × OM：只有與來源同一個 OM 的店舖才可接收（OM 欄空白自成「空白」組；來源檔沒有 OM 欄時全部店舖視為同一組並列警告）。跨 OM 的需求請用其他模式處理。",
        f"接收需求分兩級（以{_basis_txt}判斷）：① 緊急缺貨（優先 1）——{'總' if use_total_stock else '淨'}庫存 = 0 且有銷量，需求 = max(Safety Stock, {_CLEAR_URGENT_FLOOR})；② 潛在缺貨（優先 2）——{'總' if use_total_stock else '淨'}庫存 < Safety Stock，需求 = Safety Stock − {'總' if use_total_stock else '淨'}庫存。同級按 Sold Qty (P90D) 降序，再按 Site Code 排序。",
        ("配對：逐個來源清貨（無銷量的 ND 先清、有銷量的隨後、RF 過剩最後），把該來源的貨按接收店優先次序填滿，再處理下一個來源；ND 轉出數量 = Shop Stock Qty (CM) 全數（只受接收需求限制，不設百分比或件數上限）。"
         + ("接收店次序：緊急／潛在兩級之內，先補 Tourist，再 Mix，再 Non Tourist，其餘 Nature 最後。" if receiver_priority else "接收店次序：緊急／潛在兩級之內按 Sold Qty (P90D) 降序，不設 Nature 優先。")
         + ("不作來源的 Nature：" + "、".join(_nature_labels(exclude_natures)) + "，其列不轉出但仍可接收。" if exclude_natures else "")),
        ("RF 來源按 B 規則：可轉 = min(總庫存 − Safety, max(總庫存 × 50%, 2), 淨庫存)，同組銷量最高的 RF 店不作來源。" if allow_rf_source else "RF 店只收不出。"),
        "避免來源剩 1 件（只適用 ND 來源）：某來源轉出後只剩 1 件時，先試多轉 1 件（全數轉出）；若接收店已無缺口，則少轉 1 件（保留 2 件）。",
        f"每個來源的接收店數：{clear_receiver_cap_label(receiver_limit, receiver_mult, receiver_floor)}。「優化版」把每間接收店的可收量放大為需求的指定倍數（另可設最少件數），補償店數減少；代價是個別店舖可能超出 Safety Stock 水平。",
        ("合併轉貨單：同一接收店、同一 SKU 的多條來源線會合併成一行，「轉出明細」以「Site Code:件」列出各來源；"
         "主表「轉貨單」仍保留逐個來源的明細，兩表數量合計相同。" if merge_lines else "合併轉貨單：未輸出（轉貨單逐個來源一列）。"),
        "同 SKU 沒有同 OM 的 RF 缺貨店（或缺口已滿）時不轉出，保留於原店舖，並列於「SKU 轉貨彙總」的未分配量。",
        "RP Type 與 Adj. Safety Stock（Safety Stock (現時)）為必要欄位，來源檔缺少即停止計算；空白或其他非 RF／ND 的值一律不納入轉出與接收（列警告）。",
        "「Site Code × SKU」重複列一律停止計算（重複列會重複計算庫存與需求），請先修正來源資料。",
        "MCH 篩選（執行前）：按 Adj. MCH1 排除分類；被排除的分類不會轉出，亦不會作為接收店；篩選只收窄範圍，不改變已選分類內的配對結果。",
        "本模式不做周轉天數、14 日線判斷，也不按銷售比例分配；接收量一律以 Safety Stock 缺口為準（與 D／D2 清貨轉貨一致）。",
    ]
    _tips = [
        "轉出店舖須於網頁先勾選；只有勾選店舖中符合清貨範圍且有庫存的 ND 列會轉出，其他列不會被轉出或作為接收店。",
        "候選清單的「無銷量 ND SKU 數」「有銷量 ND SKU 數」與「RF 過剩 SKU 數」可核對清貨範圍與來源種類。",
        "接收店的 Safety Stock 設定直接決定可收量：Safety 設得越高，可接收越多；如出現大量「需求已滿（保留原店）」，應先檢視同 OM 的 Safety 設定是否偏低。",
        "缺貨判定用總庫存（含在途 PO／Pending Receive）時，已在補貨途中的店不會再被重複補貨；來源檔缺在途欄時自動退回淨庫存並列警告。",
        "MCH 篩選於執行前設定（預設全部 Adj. MCH1 都包含）；被排除分類的列既不轉出，也不接收，排除列數見警告。",
        "分配後可於轉貨單直接修改數量，修改後請重新核對各 SKU 的轉出與接收總量。",
    ]
    _write_guide_sheet(
        ws_guide,
        title="ND 清貨轉貨（同 OM）說明",
        subtitle="照 D／D2 清貨轉貨邏輯：指定 ND 店舖清往同一個 OM 的 RF 缺貨店，按 Safety Stock 缺口配對",
        params=_params,
        logic=_logic,
        sheet_rows=[
            ("轉貨單", "每行一筆：轉出店（含 OM、Sold Qty (P90D)、淨庫存、總庫存、可轉出量）→ 接收店（含 OM、Nature、Safety Stock、淨庫存、總庫存、需求、接收後庫存與需求餘額）、來源類型、接收類型與轉貨數量（黃色＝轉出店與轉貨數量、淺藍色＝接收店相關欄位）", "執行轉貨的依據；同一接收店若有多行，代表多間轉出店供貨"),
            ("轉出店舖彙總", "每間轉出店的轉出 SKU 數、轉出總量、已分配與未分配", "未分配 > 0 表示同 OM 無缺貨店或缺口已滿，需人工確認"),
            ("接收店舖彙總", "每間接收店的接收 SKU 數、接收總量、接收前後庫存、需求合計與需求餘額", "需求餘額 > 0 表示該店仍缺貨，可考慮由 D001 補貨"),
            ("SKU 轉貨彙總", "每個 SKU 的轉出店數、轉出總量、缺貨店數與分配結果", f"狀態為「{_CLEAR_STATUS_NO_RECEIVER}」或「{_CLEAR_STATUS_DEMAND_FULL}」者不會全數轉出"),
            ("MCH1 分類彙總", "按 Adj. MCH1 的分類：轉出／接收 SKU 數與件數、未分配件數", "未分配 > 0 的分類表示同 OM 缺口不足；「(空白)」表示來源檔該欄空白"),
        ] + ([
            (_CLEAR_MERGED_SHEET, "同一接收店、同一 SKU 合併成一行：接收店資料、合計轉貨數量、轉出店數與轉出明細（Site Code:件）", "出貨時每店每 SKU 只需看一行；數量合計與「轉貨單」相同"),
        ] if merge_lines else []),
        tips=_tips,
    )

    if progress_callback:
        progress_callback(0.3, "建立轉貨單...")
    ws_plan = wb.create_sheet(title="轉貨單")
    _write_transfer_table(
        ws_plan, plan_df, auto_filter=True,
        column_styles=_CLEAR_PLAN_STYLES,
        bold_data_columns=_CLEAR_PLAN_BOLD_COLUMNS,
    )

    if merge_lines:
        if progress_callback:
            progress_callback(0.4, f"建立 {_CLEAR_MERGED_SHEET}...")
        ws_merged = wb.create_sheet(title=_CLEAR_MERGED_SHEET)
        _write_transfer_table(
            ws_merged, build_merged_plan(plan_df), auto_filter=True,
            column_styles=_CLEAR_PLAN_STYLES,
            bold_data_columns=_CLEAR_PLAN_BOLD_COLUMNS,
        )

    if progress_callback:
        progress_callback(0.5, "建立轉出店舖彙總...")
    ws_out = wb.create_sheet(title="轉出店舖彙總")
    _write_transfer_table(ws_out, out_shop_df)

    if progress_callback:
        progress_callback(0.7, "建立接收店舖彙總...")
    ws_in = wb.create_sheet(title="接收店舖彙總")
    _write_transfer_table(ws_in, in_shop_df)

    if progress_callback:
        progress_callback(0.85, "建立 SKU 轉貨彙總...")
    ws_sku = wb.create_sheet(title="SKU 轉貨彙總")
    _write_transfer_table(ws_sku, sku_df, auto_filter=True)

    if progress_callback:
        progress_callback(0.9, f"建立 {_TRANSFER_MCH_SHEET}...")
    ws_mch = wb.create_sheet(title=_TRANSFER_MCH_SHEET)
    _write_transfer_table(
        ws_mch,
        mch_df if mch_df is not None else pd.DataFrame(columns=_TRANSFER_MCH_SUMMARY_COLUMNS),
        auto_filter=True,
    )

    if progress_callback:
        progress_callback(0.95, "正在儲存 Excel 檔案...")
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    if progress_callback:
        progress_callback(1.0, "完成!")
    return buf
