# -*- coding: utf-8 -*-
"""店舖問題 SKU 共用（Stock Checking／Safety Review／Hybrid 共用）：由 transformer.py 拆分而來的共用核心。
transformer 以墊片 re-export，舊有 import 路徑不變。
"""
import datetime
import gc
import re
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


from transformer import (
    _HYBRID_P90D_ZERO_SALES_ANNOTATION,
)


from modes.common import (
    _auto_width,
    _cached_shop_names,
    _display_safety_header,
    _extract_shop_name,
    _iter_header_rows,
    _resolve_column_name,
    _safe_default_series,
    _safe_numeric,
)


from modes.framework import (
    _HYBRID_DIAG_OVER,
    _HYBRID_DIAG_UNDER,
    _HYBRID_FULFILL_COLUMN,
    _HYBRID_FULFILL_NONE,
    _HYBRID_SAFETY_DAYS_COLUMN,
    _HYBRID_SAFETY_LINE_COLUMN,
    _HYBRID_SUGGEST_TURNDAY_COLUMN,
    _hybrid_p90d_zero_sales_mask,
)
__all__ = [
    "_COMBINED_SHOP_ISSUE_COLUMNS",
    "_COMBINED_SHOP_ISSUE_NUM_COLUMNS",
    "_HYBRID_SHOP_ISSUE_COLUMNS",
    "_HYBRID_SHOP_ISSUE_NUM_COLUMNS",
    "_SAFETY_FLOOR3_HYBRID_NOTE",
    "_SAFETY_FLOOR3_SSR_NOTE",
    "_SSR_OM_CONSULT_ADVICE_NOTE",
    "_SSR_OM_CONSULT_SITES",
    "_SHOP_ISSUE_BASE_COLUMNS",
    "_SHOP_ISSUE_SEVERITY",
    "_STOCK_CHECKING_SHOP_ISSUE_COLUMNS",
    "_STOCK_CHECKING_SHOP_ISSUE_NUM_COLUMNS",
    "_build_combined_shop_issues",
    "_build_hybrid_shop_issues",
    "_build_stock_checking_shop_issues",
    "_count_transfer_sources",
    "_d001_available_qty",
    "_d001_gap_advice",
    "_is_warehouse_supply",
    "_safety_delta_text",
    "_shop_issue_base_frame",
    "_shop_name_lookup",
    "_suggest_turnday_clause",
    "_write_shop_issue_sheet",
]


# 三張新表欄序（新契約：固定表頭，未經明確要求不得改動）
_SHOP_ISSUE_BASE_COLUMNS = [
    "Site Code", "Shop Name", "OM", "Shop Nature",
    "Brand", "SKU", "SKU Desc", "Buyer",
    "問題類型", "問題說明", "建議方法",
]



_STOCK_CHECKING_SHOP_ISSUE_NUM_COLUMNS = [
    "Supply Source", "D001 Net Stock Qty (CM)",
    "Shop Stock Qty (CM)", "Shop Monthly Sold Qty (P90D)",
    "調入需求量 (補到14日)", "實際調入量", "調入缺口",
    "可轉出貨量 (Mix)", "可轉出貨量 (Non Tourist)", "轉出量",
    "調貨來源 (Site Code)",
    "銷量帶", "銷量存貨分類",
]



_COMBINED_SHOP_ISSUE_NUM_COLUMNS = [
    "Shop Stock Qty (CM)", "Shop Monthly Sold Qty (P90D)", "Turnday (P90D Qty)",
    "Adj. Safety Stock", "Recommend Safety Stock", "Safety Qty Change",
    "Overstock Cap (X)", "OOS Floor (Y)",
    "Safety 基準天數", "Safety 周轉所需量",
    "Recommendation of new Safety Qty / ND",
    "銷量帶", "銷量存貨分類",
]



_HYBRID_SHOP_ISSUE_NUM_COLUMNS = [
    "Supply Source", "D001 Net Stock Qty (CM)",
    "Shop Stock Qty (CM)", "Shop Monthly Sold Qty (P90D)",
    "Safety 基準天數", "Safety 周轉所需量",
    "Adj. Safety Stock", "建議 Safety 設定值", "Safety 建議調整量",
    "調入需求量 (補到14日)", "實際調入量", "調入缺口",
    "可轉出貨量", "轉出量", "調貨來源 (Site Code)",
    "實際調入量 (同OM)", "調入缺口 (同OM)", "轉出量 (同OM)",
]



_STOCK_CHECKING_SHOP_ISSUE_COLUMNS = _SHOP_ISSUE_BASE_COLUMNS + _STOCK_CHECKING_SHOP_ISSUE_NUM_COLUMNS



_COMBINED_SHOP_ISSUE_COLUMNS = _SHOP_ISSUE_BASE_COLUMNS + _COMBINED_SHOP_ISSUE_NUM_COLUMNS



_HYBRID_SHOP_ISSUE_COLUMNS = _SHOP_ISSUE_BASE_COLUMNS + _HYBRID_SHOP_ISSUE_NUM_COLUMNS



# Safety Stock Review：指定店舖（HB87／HC72／HB41）「Safety 設定不足」列需特別標示，
# 建議方法加註先向相關 OM 查詢（比對前去除前後空白、轉大寫）
_SSR_OM_CONSULT_SITES = ("HB87", "HC72", "HB41")
_SSR_OM_CONSULT_ADVICE_NOTE = "(需向OM查詢)"

# 店內問題嚴重度（數字越小越優先；缺口最緊急）
_SHOP_ISSUE_SEVERITY = {
    "調入缺口（來源不足）": 0,
    "需要調入": 1,
    "Safety 設定不足": 1,
    "Safety 設定過高": 2,
    "可轉出供應": 3,
    "ND 退場": 3,
}



def _shop_name_lookup(raw: pd.DataFrame) -> dict[str, str]:
    """Site Code → Shop Name 查找表（RAW 已由 Item_Shop 衍生 Shop Name；缺欄時回退解析）。"""
    lookup: dict[str, str] = {}
    if raw is None or raw.empty or "Site Code" not in raw.columns:
        return lookup
    site = raw["Site Code"].fillna("").astype(str).str.strip()
    if "Shop Name" in raw.columns:
        names = raw["Shop Name"].fillna("").astype(str).str.strip()
    elif "Item_Shop" in raw.columns:
        # P0：快取解析（同一店舖×品項只執行一次正則），輸出與逐列解析完全一致
        names = pd.Series(
            _cached_shop_names(raw["Item_Shop"], site),
            index=raw.index,
        )
    else:
        return lookup
    for site_v, name_v in zip(site.to_numpy(), names.to_numpy()):
        if site_v and name_v and site_v not in lookup:
            lookup[site_v] = str(name_v)
    return lookup



def _shop_issue_base_frame(raw: pd.DataFrame, mask: pd.Series) -> pd.DataFrame:
    """新表共用底：篩出需行動列並帶出識別欄（Site Code／Shop Name／OM／Nature／品項）。"""
    sel = raw.loc[mask].copy()
    if sel.empty:
        return sel
    if "Site Code" not in sel.columns:
        sel["Site Code"] = ""
    site = sel["Site Code"].fillna("").astype(str).str.strip()
    sel["Site Code"] = site
    names = _shop_name_lookup(raw)
    if "Shop Name" in sel.columns:
        own = sel["Shop Name"].fillna("").astype(str).str.strip()
        sel["Shop Name"] = [o if o else names.get(s, "") for o, s in zip(own.to_numpy(), site.to_numpy())]
    else:
        sel["Shop Name"] = site.map(names).fillna("")
    if "OM" not in sel.columns:
        sel["OM"] = ""
    else:
        sel["OM"] = sel["OM"].fillna("").astype(str).str.strip()
    if "Shop Nature" not in sel.columns:
        sel["Shop Nature"] = ""
    return sel



def _count_transfer_sources(src: str) -> int:
    """計算調貨來源店舖數量：「HB30:2; HB49:3」→ 2；空白／無法解析 → 0。"""
    if not src:
        return 0
    count = 0
    for part in str(src).split(";"):
        part = part.strip()
        if not part:
            continue
        supply_site, sep, _qty_text = part.rpartition(":")
        if sep and supply_site.strip():
            count += 1
    return count



def _d001_available_qty(raw: pd.DataFrame) -> pd.Series:
    """店舖問題表共用：逐列實際採用的 D001 數量。

    優先序與觸發判定一致 — Stock Checking 用 Net→Stock→0；Hybrid 用逐列
    Net→Stock→0 的 Effective 值（缺欄時退回 Net→0）。非數值視為 0。
    """
    idx = raw.index
    if "D001 Effective Stock Qty (CM)" in raw.columns:
        return pd.to_numeric(raw["D001 Effective Stock Qty (CM)"], errors="coerce").fillna(0.0)
    net_col = _resolve_column_name("D001 Net Stock Qty (CM)", set(raw.columns))
    stock_col = _resolve_column_name("D001 Stock Qty (CM)", set(raw.columns))
    net = pd.to_numeric(raw[net_col], errors="coerce") if net_col else _safe_default_series(np.nan, idx)
    stock = pd.to_numeric(raw[stock_col], errors="coerce") if stock_col else _safe_default_series(np.nan, idx)
    return net.where(net.notna(), stock).fillna(0.0)



def _is_warehouse_supply(raw: pd.DataFrame) -> pd.Series:
    """店舖問題表共用：Supply Source 是否為 Warehouse（大小寫與前後空白不敏感）。

    只有 Warehouse 由 D001 供貨；Vendor 由供應商直送店舖，D001 有無貨與其無關；
    缺欄或空白一律視為非 Warehouse（保守：不作 D001 相關建議）。
    """
    if "Supply Source" not in raw.columns:
        return pd.Series(False, index=raw.index)
    return raw["Supply Source"].fillna("").astype(str).str.strip().str.lower() == "warehouse"



def _d001_gap_advice(d001_qty: float, gap_n: int, is_warehouse: bool) -> str:
    """店舖問題表共用：調入缺口的跟進行動（只在缺口 > 0 時呼叫）。

    - Warehouse＋D001 有貨：可由 D001 補貨。
    - Warehouse＋D001 無貨：D001缺貨。
    - Vendor：不經 D001，請向供應商追貨。
    """
    if not is_warehouse:
        return "Vendor 貨不經 D001 請向供應商追貨"
    if d001_qty > 0:
        return f"D001 尚有 {d001_qty:g} 件可補貨，缺口部分請由 D001 補貨"
    return "D001缺貨"



# 建議方法加註：建議值受保底件數影響時，說明保底原因（保障自動補貨之最低設定）。
# SSR 的保底件數預設 3（月銷倍率 OOS 底線或周轉天數所需量 clip）；開啟「銷量帶分級保底」後
# 逐列不同（高銷 5 件等），故按 `_safety_floor_units` 逐列取實際件數；Hybrid 的 3 件來自 SAP MOQ 下調補底。
_SAFETY_FLOOR3_SSR_NOTE = "；為保障自動補貨，最低建議設定為 3 件（最低 3 件保底）"


def _safety_floor_ssr_note(units=3) -> str:
    """SSR 保底註記：件數沿用該列實際保底（預設 3 件，與 _SAFETY_FLOOR3_SSR_NOTE 同文）。"""
    try:
        _units = int(units)
    except (TypeError, ValueError):
        _units = 3
    return f"；為保障自動補貨，最低建議設定為 {_units} 件（最低 {_units} 件保底）"



_SAFETY_FLOOR3_HYBRID_NOTE = "；為保障自動補貨，最低建議設定為 3 件（SAP MOQ：Safety 1–2 件難以補貨）"



def _suggest_turnday_clause(turnday) -> str:
    """建議值的周轉子句（供店舖問題 SKU 建議方法用）。

    月均為 0／未能計算（NaN）時回傳空字串；否則回傳「；建議周轉約 X 日」。
    """
    if turnday is None or pd.isna(turnday):
        return ""
    return f"；建議周轉約 {float(turnday):g} 日"



def _safety_delta_text(delta) -> str:
    """Safety 調整量的文字（供店舖問題 SKU 建議方法用）。

    正數回傳「增加 X 件」、負數回傳「減少 X 件」；未能計算（NaN）回傳「未能確認」。
    """
    if delta is None or pd.isna(delta):
        return "未能確認"
    val = float(delta)
    if val > 0:
        return f"增加 {val:g} 件"
    if val < 0:
        return f"減少 {abs(val):g} 件"
    return f"{val:g} 件"



def _build_stock_checking_shop_issues(
    raw: pd.DataFrame,
    turnday_threshold: int = 14,
    d001_threshold: int = 100,
) -> pd.DataFrame:
    """Stock Checking 店舖問題表：只收需行動列（需要調入／可轉出供應）。

    - 需要調入：`需要調貨 == 是`；調入缺口 > 0 時問題類型記為「調入缺口（來源不足）」。
    - 可轉出供應：可轉出貨量或轉出量 > 0 且非需求列。
    - 問題說明帶 SKU 級 Tourist 加總 TurnDay 與 D001 觸發原因；建議方法帶數量與行動指引。
    - 排序：Site Code → 嚴重度 → Brand／SKU；門檻僅用於問題說明文字，不重算判定。
    """
    cols = _STOCK_CHECKING_SHOP_ISSUE_COLUMNS
    if raw is None or raw.empty or "需要調貨" not in raw.columns:
        return pd.DataFrame(columns=cols)
    need = raw["需要調貨"].fillna("").astype(str).str.strip() == "是"
    mix_avail = _safe_numeric(raw.get("可轉出貨量 (Mix)", _safe_default_series(0, raw.index)))
    nt_avail = _safe_numeric(raw.get("可轉出貨量 (Non Tourist)", _safe_default_series(0, raw.index)))
    donated = _safe_numeric(raw.get("轉出量", _safe_default_series(0, raw.index)))
    gap = _safe_numeric(raw.get("調入缺口", _safe_default_series(0, raw.index)))
    supply = (~need) & ((mix_avail > 0) | (nt_avail > 0) | (donated > 0))
    mask = need | supply
    if not bool(mask.any()):
        return pd.DataFrame(columns=cols)
    work = _shop_issue_base_frame(raw, mask)
    if "Supply Source" not in work.columns:
        work["Supply Source"] = raw.get("Supply Source", _safe_default_series("", work.index))
    if "D001 Net Stock Qty (CM)" not in work.columns:
        net_col = _resolve_column_name("D001 Net Stock Qty (CM)", set(raw.columns))
        if net_col is not None:
            work["D001 Net Stock Qty (CM)"] = raw[net_col]
        else:
            # 來源只有 D001 Stock Qty (CM)（無 Net 欄）時，說明欄沿用與觸發判定／建議方法
            # 同一的後援值（Effective → Net → Stock），避免說明寫「未能確認」而建議卻
            # 依後援值給出「D001 尚有 N 件可補貨」的自相矛盾
            work["D001 Net Stock Qty (CM)"] = _d001_available_qty(raw).loc[work.index]
    need_w = work["需要調貨"].fillna("").astype(str).str.strip() == "是"
    gap_w = _safe_numeric(work.get("調入缺口", _safe_default_series(0, work.index)))
    ttd_w = pd.to_numeric(work.get("Tourist 加總 TurnDay", _safe_default_series(np.nan, work.index)), errors="coerce")
    d001_qty_w = _d001_available_qty(raw).loc[work.index]
    d001_w = work.get("D001 Net Stock Qty (CM)", _safe_default_series("", work.index))
    warehouse_w = _is_warehouse_supply(raw).loc[work.index]
    demand_w = _safe_numeric(work.get("調入需求量 (補到14日)", _safe_default_series(0, work.index))).astype(int)
    actual_w = _safe_numeric(work.get("實際調入量", _safe_default_series(0, work.index))).astype(int)
    src_w = work.get("調貨來源 (Site Code)", _safe_default_series("", work.index)).fillna("").astype(str).str.strip()
    mix_w = _safe_numeric(work.get("可轉出貨量 (Mix)", _safe_default_series(0, work.index))).astype(int)
    nt_w = _safe_numeric(work.get("可轉出貨量 (Non Tourist)", _safe_default_series(0, work.index))).astype(int)
    out_w = _safe_numeric(work.get("轉出量", _safe_default_series(0, work.index))).astype(int)

    issue, desc, advice, sev = [], [], [], []
    for i in range(len(work)):
        if bool(need_w.iloc[i]):
            ttd_txt = f"{float(ttd_w.iloc[i]):.1f} 日" if pd.notna(ttd_w.iloc[i]) else "未能計算"
            d001_txt = str(d001_w.iloc[i]).strip() or "未能確認"
            gap_n = int(gap_w.iloc[i])
            if gap_n > 0:
                issue.append("調入缺口（來源不足）")
                desc.append(
                    f"Tourist 加總 TurnDay {ttd_txt}低於門檻 {int(turnday_threshold)} 日，"
                    f"D001 僅 {d001_txt} 件（門檻 {int(d001_threshold)} 件），需調入卻無足額來源"
                )
                src_n = _count_transfer_sources(str(src_w.iloc[i]))
                advice.append(
                    f"建議調入 {int(demand_w.iloc[i])} 件（實際可調入 {int(actual_w.iloc[i])} 件，"
                    f"缺口 {gap_n} 件，涉及 {src_n} 間來源店舖）；"
                    f"{_d001_gap_advice(float(d001_qty_w.iloc[i]), gap_n, bool(warehouse_w.iloc[i]))}"
                )
                sev.append(_SHOP_ISSUE_SEVERITY["調入缺口（來源不足）"])
            else:
                issue.append("需要調入")
                desc.append(
                    f"Tourist 加總 TurnDay {ttd_txt}低於門檻 {int(turnday_threshold)} 日，"
                    f"D001 僅 {d001_txt} 件（門檻 {int(d001_threshold)} 件），店舖庫存不足 14 日周轉"
                )
                src_n = _count_transfer_sources(str(src_w.iloc[i]))
                advice.append(
                    f"建議調入 {int(demand_w.iloc[i])} 件（實際可調入 {int(actual_w.iloc[i])} 件，"
                    f"涉及 {src_n} 間來源店舖），詳見「調貨來源 (Site Code)」欄"
                )
                sev.append(_SHOP_ISSUE_SEVERITY["需要調入"])
        else:
            issue.append("可轉出供應")
            desc.append("店舖庫存超過 14 日周轉，可向缺貨店舖供應")
            advice.append(
                f"可轉出 Non Tourist {int(nt_w.iloc[i])} 件、Mix {int(mix_w.iloc[i])} 件"
                f"（實際轉出 {int(out_w.iloc[i])} 件），詳見「調貨來源 (Site Code)」欄"
            )
            sev.append(_SHOP_ISSUE_SEVERITY["可轉出供應"])
    work["問題類型"] = issue
    work["問題說明"] = desc
    work["建議方法"] = advice
    work["_sev"] = sev
    if "Brand" not in work.columns:
        work["Brand"] = ""
    if "SKU" not in work.columns:
        work["SKU"] = ""
    work = work.sort_values(["Site Code", "_sev", "Brand", "SKU"], kind="stable").drop(columns=["_sev"])
    return work[[c for c in cols if c in work.columns]].reset_index(drop=True)



def _build_combined_shop_issues(raw: pd.DataFrame) -> pd.DataFrame:
    """Safety Stock Review 店舖問題表：只收 Safety 需調整與 ND 退場列。

    - Safety 需增加／減少：`Safety Qty Change != 0`（RP Type＝ND 的列在「只可增加」模式下不作上調，
      故不會以「Safety 設定不足」出現；「可加可減」模式下 ND 列以歸零建議列出）。
    - ND 退場：`Recommendation of new Safety Qty / ND` 為 ND 系列或 0（已是 ND）；
      `New SKU (3 Month)` 屬資訊標記，不收錄。
    - Overstock／OOS 只作問題說明上下文，不單獨成列。
    - 建議方法以「增加／減少 X 件」標明調整方向，並附「建議周轉約 X 日」（`Recommend Safety Stock Turnday`；月均 0 略去）；
      `_safety_floor3` 為 True（建議值受最低 3 件保底影響）時加註保底原因。
    """
    cols = _COMBINED_SHOP_ISSUE_COLUMNS
    if raw is None or raw.empty:
        return pd.DataFrame(columns=cols)
    chg = pd.to_numeric(raw.get("Safety Qty Change", _safe_default_series(np.nan, raw.index)), errors="coerce").fillna(0)
    nd_rec = raw.get("Recommendation of new Safety Qty / ND", _safe_default_series("", raw.index)).fillna("").astype(str).str.strip()
    is_new_sku = nd_rec == "New SKU (3 Month)"
    is_nd_exit = nd_rec.str.startswith("ND") | (nd_rec == "0")
    mask = ((chg != 0) | (is_nd_exit & ~is_new_sku)).fillna(False)
    if not bool(mask.any()):
        return pd.DataFrame(columns=cols)
    work = _shop_issue_base_frame(raw, mask)
    chg_w = pd.to_numeric(work.get("Safety Qty Change", _safe_default_series(0, work.index)), errors="coerce").fillna(0)
    nd_w = work.get("Recommendation of new Safety Qty / ND", _safe_default_series("", work.index)).fillna("").astype(str).str.strip()
    adj_w = pd.to_numeric(work.get("Adj. Safety Stock", _safe_default_series(np.nan, work.index)), errors="coerce")
    rec_w = pd.to_numeric(work.get("Recommend Safety Stock", _safe_default_series(np.nan, work.index)), errors="coerce")
    rec_td_w = pd.to_numeric(
        work.get("Recommend Safety Stock Turnday", _safe_default_series(np.nan, work.index)), errors="coerce"
    )
    floor_w = (
        work.get("_safety_floor3", _safe_default_series(False, work.index))
        .fillna(False)
        .astype(bool)
    )
    # 保底件數逐列取實際值（預設 3；開啟銷量帶分級保底後按銷量帶），缺欄時沿用 3 件
    floor_units_w = pd.to_numeric(
        work.get("_safety_floor_units", _safe_default_series(3, work.index)), errors="coerce"
    ).fillna(3)
    status_w = work.get("Shop Stock Status", _safe_default_series("", work.index)).fillna("").astype(str).str.strip()
    reason_w = work.get("_safety_reason", _safe_default_series("", work.index)).fillna("").astype(str).str.strip()
    drop_cap_w = (
        work.get("_safety_drop_capped", _safe_default_series(False, work.index))
        .fillna(False)
        .astype(bool)
    )
    uncapped_w = pd.to_numeric(
        work.get("_safety_uncapped_rec", _safe_default_series(np.nan, work.index)), errors="coerce"
    )
    max_drop_w = pd.to_numeric(
        work.get("_safety_max_drop_pct", _safe_default_series(np.nan, work.index)), errors="coerce"
    )
    site_w = work.get("Site Code", _safe_default_series("", work.index)).fillna("").astype(str).str.strip().str.upper()

    issue, desc, advice, sev = [], [], [], []
    for i in range(len(work)):
        delta = float(chg_w.iloc[i])
        reason_txt = f"；變更原因：{reason_w.iloc[i]}" if reason_w.iloc[i] else ""
        rec_txt = nd_w.iloc[i]
        adj_txt = f"{float(adj_w.iloc[i]):g}" if pd.notna(adj_w.iloc[i]) else "未能確認"
        rec_val_txt = f"{float(rec_w.iloc[i]):g}" if pd.notna(rec_w.iloc[i]) else "未能確認"
        td_clause = _suggest_turnday_clause(rec_td_w.iloc[i])
        floor_note = _safety_floor_ssr_note(floor_units_w.iloc[i]) if bool(floor_w.iloc[i]) else ""
        drop_cap_note = ""
        if bool(drop_cap_w.iloc[i]) and pd.notna(uncapped_w.iloc[i]):
            _pct_txt = f" {float(max_drop_w.iloc[i]) * 100:g}%" if pd.notna(max_drop_w.iloc[i]) else ""
            drop_cap_note = (
                f"；※ 受單次下調上限{_pct_txt}限制，原公式建議為 {int(uncapped_w.iloc[i])} 件，"
                "最終數字請由用家決定"
            )
        status_txt = str(status_w.iloc[i]).strip()
        status_tag = f"（狀態：{status_txt}）" if status_txt else ""
        if delta > 0:
            issue.append("Safety 設定不足")
            desc.append(f"現時 Safety {adj_txt} 件不足{status_tag}{reason_txt}")
            _advice_txt = f"建議調高至 {rec_val_txt} 件（{_safety_delta_text(delta)}{td_clause}）{floor_note}"
            if str(site_w.iloc[i]).strip().upper() in _SSR_OM_CONSULT_SITES:
                _advice_txt += _SSR_OM_CONSULT_ADVICE_NOTE
            advice.append(_advice_txt)
            sev.append(_SHOP_ISSUE_SEVERITY["Safety 設定不足"])
        elif delta < 0:
            issue.append("Safety 設定過高")
            desc.append(f"現時 Safety {adj_txt} 件偏高{status_tag}{reason_txt}")
            advice.append(
                f"建議調低至 {rec_val_txt} 件（{_safety_delta_text(delta)}{td_clause}）{floor_note}{drop_cap_note}"
            )
            sev.append(_SHOP_ISSUE_SEVERITY["Safety 設定過高"])
        elif rec_txt.startswith("ND"):
            issue.append("ND 退場")
            desc.append(f"過去 90 日零銷售，現時 Safety {adj_txt} 件{status_tag}")
            advice.append(f"建議轉為 {rec_txt} 停補貨，現有庫存全數轉出或退倉")
            sev.append(_SHOP_ISSUE_SEVERITY["ND 退場"])
        else:
            issue.append("ND 退場")
            desc.append(f"RP Type 已是 ND，現時 Safety {adj_txt} 件{status_tag}")
            advice.append("維持 Safety 0 件（無須補貨）；現有庫存請按退倉建議處理")
            sev.append(_SHOP_ISSUE_SEVERITY["ND 退場"])
    work["問題類型"] = issue
    work["問題說明"] = desc
    work["建議方法"] = advice
    work["_sev"] = sev
    if "Brand" not in work.columns:
        work["Brand"] = ""
    if "SKU" not in work.columns:
        work["SKU"] = ""
    work = work.sort_values(["Site Code", "_sev", "Brand", "SKU"], kind="stable").drop(columns=["_sev"])
    return work[[c for c in cols if c in work.columns]].reset_index(drop=True)



def _build_hybrid_shop_issues(raw: pd.DataFrame, ref_date=None) -> pd.DataFrame:
    """Safety Stock x NetStock Review 店舖問題表：Safety 設定不足／過高＋ND 退場列。

    - 範圍為 Safety 需調整列（不足／過高）加上 Past 90 Days 0 Sales 轉 ND 候選
      （四期銷售皆 ≤ 0 且有庫存、距參考日期 90 天內新品與需要調貨列除外，見
      `_hybrid_p90d_zero_sales_mask`；參考日期預設為今天，建議傳入 MTD 截止日期）；設定正常列一律排除。
    - 已屬不足／過高且同時符合零銷售的列保留原問題類型，建議方法末尾加註；
      僅零銷售的列以「ND 退場」收錄（每店×SKU 最多一列）。
    - 主表以不限OM事件為準，另附三個同OM對照欄；調入缺口 > 0 時在建議方法加註。
    - 建議方法以「增加／減少 X 件」標明調整方向，並附「建議周轉約 X 日」（`建議 Safety 設定值 Turnday`；月均 0 略去）；
      `_hybrid_safety_floor3` 為 True（計算層判定受下調補底 3 件影響）時加註保底原因。
    """
    cols = _HYBRID_SHOP_ISSUE_COLUMNS
    if raw is None or raw.empty:
        return pd.DataFrame(columns=cols)
    diag = raw.get("Safety Review", _safe_default_series("", raw.index)).fillna("").astype(str)
    mask = diag.isin([_HYBRID_DIAG_UNDER, _HYBRID_DIAG_OVER])
    zero_mask, _ = _hybrid_p90d_zero_sales_mask(raw, ref_date=ref_date)
    zero_mask = zero_mask.reindex(raw.index, fill_value=False).fillna(False).astype(bool)
    nd_only_mask = zero_mask & ~mask.fillna(False).to_numpy()
    combined = mask.fillna(False).to_numpy() | nd_only_mask.to_numpy()
    if not bool(combined.any()):
        return pd.DataFrame(columns=cols)
    work = _shop_issue_base_frame(raw, pd.Series(combined, index=raw.index))
    if "Supply Source" not in work.columns:
        work["Supply Source"] = raw.get("Supply Source", _safe_default_series("", work.index))
    if "D001 Net Stock Qty (CM)" not in work.columns:
        net_col = _resolve_column_name("D001 Net Stock Qty (CM)", set(raw.columns))
        if net_col is not None:
            work["D001 Net Stock Qty (CM)"] = raw[net_col]
        else:
            # 來源只有 D001 Stock Qty (CM)（無 Net 欄）時，說明欄沿用與觸發判定／建議方法
            # 同一的後援值（Effective → Net → Stock），避免說明寫「未能確認」而建議卻
            # 依後援值給出「D001 尚有 N 件可補貨」的自相矛盾
            work["D001 Net Stock Qty (CM)"] = _d001_available_qty(raw).loc[work.index]
    diag_w = work.get("Safety Review", _safe_default_series("", work.index)).fillna("").astype(str)
    days_w = pd.to_numeric(work.get(_HYBRID_SAFETY_DAYS_COLUMN, _safe_default_series(np.nan, work.index)), errors="coerce")
    line_w = pd.to_numeric(work.get(_HYBRID_SAFETY_LINE_COLUMN, _safe_default_series(np.nan, work.index)), errors="coerce")
    adj_w = pd.to_numeric(work.get("Adj. Safety Stock", _safe_default_series(np.nan, work.index)), errors="coerce")
    sugg_w = pd.to_numeric(work.get("建議 Safety 設定值", _safe_default_series(np.nan, work.index)), errors="coerce")
    sugg_td_w = pd.to_numeric(
        work.get(_HYBRID_SUGGEST_TURNDAY_COLUMN, _safe_default_series(np.nan, work.index)), errors="coerce"
    )
    floor_w = (
        work.get("_hybrid_safety_floor3", _safe_default_series(False, work.index))
        .fillna(False)
        .astype(bool)
    )
    chg_w = pd.to_numeric(work.get("Safety 建議調整量", _safe_default_series(np.nan, work.index)), errors="coerce")
    evt_w = work.get("事件類型", _safe_default_series("", work.index)).fillna("").astype(str)
    gap_w = _safe_numeric(work.get("調入缺口", _safe_default_series(0, work.index))).astype(int)
    actual_w = _safe_numeric(work.get("實際調入量", _safe_default_series(0, work.index))).astype(int)
    demand_w = _safe_numeric(work.get("調入需求量 (補到14日)", _safe_default_series(0, work.index))).astype(int)
    out_w = _safe_numeric(work.get("轉出量", _safe_default_series(0, work.index))).astype(int)
    src_w = work.get("調貨來源 (Site Code)", _safe_default_series("", work.index)).fillna("").astype(str).str.strip()
    d001_qty_w = _d001_available_qty(raw).loc[work.index]
    warehouse_w = _is_warehouse_supply(raw).loc[work.index]
    zero_w = zero_mask.reindex(work.index, fill_value=False).fillna(False).astype(bool)
    stock_cm_w = _safe_numeric(work.get("Shop Stock Qty (CM)", _safe_default_series(0, work.index))).astype(int)
    # 補足狀態欄僅 `real_supply_gate` 開啟時存在——用於把「一件都調不到」與「部分補足」
    # 在建議方法中分開說明，避免下游把兩種截然不同的行動混為一談
    _HAS_FULFILL = _HYBRID_FULFILL_COLUMN in work.columns
    ful_w = work[_HYBRID_FULFILL_COLUMN] if _HAS_FULFILL else _safe_default_series("", work.index)

    def _gap_clause(i) -> str:
        """缺口說明：無貨可調（實際調入 0）與部分補足分開表述。"""
        gap_i = int(gap_w.iloc[i])
        if gap_i <= 0:
            return ""
        if _HAS_FULFILL and str(ful_w.iloc[i]).strip() == _HYBRID_FULFILL_NONE:
            return (
                f"；惟本次無任何店舖可調出貨品（需要 {int(demand_w.iloc[i])} 件、實際調入 0 件，"
                "同 SKU 供給已被其他需求列取用，或受自我調貨／同 Nature 守衛阻擋），"
                f"尚缺 {gap_i} 件，無法以店舖間調貨解決——建議改由 D001 或供應商補貨，"
                "或依上方建議值調整 Safety Stock 以減少日後缺貨"
            )
        return (
            f"；尚有缺口 {gap_i} 件，"
            f"{_d001_gap_advice(float(d001_qty_w.iloc[i]), gap_i, bool(warehouse_w.iloc[i]))}"
        )

    issue, desc, advice, sev = [], [], [], []
    for i in range(len(work)):
        days_txt = f"{float(days_w.iloc[i]):g} 日" if pd.notna(days_w.iloc[i]) else "未能確認"
        line_txt = f"{float(line_w.iloc[i]):g}" if pd.notna(line_w.iloc[i]) else "未能確認"
        adj_txt = f"{float(adj_w.iloc[i]):g}" if pd.notna(adj_w.iloc[i]) else "未能確認"
        sugg_txt = f"{float(sugg_w.iloc[i]):g}" if pd.notna(sugg_w.iloc[i]) else "未能確認"
        delta_txt = _safety_delta_text(chg_w.iloc[i])
        td_clause = _suggest_turnday_clause(sugg_td_w.iloc[i])
        evt_txt = str(evt_w.iloc[i]).strip()
        is_zero = bool(zero_w.iloc[i])
        if diag_w.iloc[i] == _HYBRID_DIAG_UNDER:
            issue.append("Safety 設定不足")
            desc.append(f"現時 Safety {adj_txt} 件低於周轉所需 {line_txt} 件（基準 {days_txt}；事件：{evt_txt}）")
            text = f"建議將 Safety 由 {adj_txt} 件調整為 {sugg_txt} 件（{delta_txt}{td_clause}）"
            if int(demand_w.iloc[i]) > 0:
                src_n = _count_transfer_sources(str(src_w.iloc[i]))
                text += f"；另需調入 {int(demand_w.iloc[i])} 件（實際可調入 {int(actual_w.iloc[i])} 件，涉及 {src_n} 間來源店舖）"
            if int(gap_w.iloc[i]) > 0:
                text += _gap_clause(i)
            if is_zero:
                text += f"；{_HYBRID_P90D_ZERO_SALES_ANNOTATION}"
            advice.append(text)
            sev.append(_SHOP_ISSUE_SEVERITY["Safety 設定不足"])
        elif diag_w.iloc[i] == _HYBRID_DIAG_OVER:
            issue.append("Safety 設定過高")
            desc.append(f"現時 Safety {adj_txt} 件高於周轉所需 {line_txt} 件（基準 {days_txt}；事件：{evt_txt}）")
            text = (
                f"建議將 Safety 由 {adj_txt} 件調整為 {sugg_txt} 件（{delta_txt}{td_clause}），"
                f"多餘存貨可轉出（實際轉出 {int(out_w.iloc[i])} 件），詳見「調貨來源 (Site Code)」欄"
            )
            if is_zero:
                text += f"；{_HYBRID_P90D_ZERO_SALES_ANNOTATION}"
            # 計算層已判定受下調補底影響（`_hybrid_safety_floor3`）：加註最低建議 3 件
            # 為保障自動補貨的保底設定（SAP MOQ）
            if bool(floor_w.iloc[i]):
                text += _SAFETY_FLOOR3_HYBRID_NOTE
            advice.append(text)
            sev.append(_SHOP_ISSUE_SEVERITY["Safety 設定過高"])
        else:
            stock_txt = f"{int(stock_cm_w.iloc[i])}"
            issue.append("ND 退場")
            desc.append("過去 90 日（M-2／M-1／CM-MTD／P90D）皆零銷售，店舖仍有庫存，建議檢視是否轉 ND 停補貨")
            text = f"建議轉為 ND，現有庫存全數轉出或退倉（現時 Safety {adj_txt} 件；店舖庫存 {stock_txt} 件）"
            if int(gap_w.iloc[i]) > 0:
                text += _gap_clause(i)
            advice.append(text)
            sev.append(_SHOP_ISSUE_SEVERITY["ND 退場"])
    work["問題類型"] = issue
    work["問題說明"] = desc
    work["建議方法"] = advice
    work["_sev"] = sev
    avail_w = _safe_numeric(work.get("可轉出貨量 (Mix)", _safe_default_series(0, work.index)))
    avail_nt = _safe_numeric(work.get("可轉出貨量 (Non Tourist)", _safe_default_series(0, work.index)))
    avail_t = _safe_numeric(work.get("可轉出貨量 (Tourist)", _safe_default_series(0, work.index)))
    work["可轉出貨量"] = (avail_w + avail_nt + avail_t).astype(int)
    if "Brand" not in work.columns:
        work["Brand"] = ""
    if "SKU" not in work.columns:
        work["SKU"] = ""
    work = work.sort_values(["Site Code", "_sev", "Brand", "SKU"], kind="stable").drop(columns=["_sev"])
    return work[[c for c in cols if c in work.columns]].reset_index(drop=True)



def _fit_shop_issue_row_heights(ws, start_row: int, col_widths: dict[int, float], wrap_cols: set[int], line_pt: float = 15.0):
    """依換行欄的顯示寬度自動調整列高，確保「問題說明（含變更原因）」與「建議方法」完整顯示。"""
    if not wrap_cols:
        return
    for r in range(start_row, ws.max_row + 1):
        max_lines = 1
        for c in wrap_cols:
            val = ws.cell(row=r, column=c).value
            if val is None or val == "":
                continue
            width = max(col_widths.get(c, 16.0) - 2.0, 8.0)
            lines = 0
            for seg in str(val).split("\n"):
                disp = sum(1.9 if ord(ch) > 0x2E80 else 1.0 for ch in seg)
                lines += max(1, int(np.ceil(disp / width)))
            if lines > max_lines:
                max_lines = lines
        ws.row_dimensions[r].height = max(20.0, max_lines * line_pt + 6.0)


def _write_shop_issue_sheet(ws, issue_df, *, title, progress_callback=None, progress_start=0.0, progress_end=0.0):
    """店舖問題 SKU 工作表：店舖×SKU 逐列（僅含需行動列），問題類型置中、說明／建議靠左換行。

    視覺配色對齊「店舖精簡SKU模式」：
    - 綠底深綠字：增加 Safety（Safety 設定不足／正數調整）
    - 紅底深紅字：減少 Safety（Safety 設定過高／負數調整）
    - 黃底深棕字：ND 退場
    - 橘底深橘字：指定店舖（HB87／HC72／HB41）之 Safety 設定不足（需向 OM 查詢）
    - 另設適當欄寬、自動換行列高、淺灰格線與 85% 檢視縮放，方便直接閱讀變更原因。
    """
    grid_side = Side(style="thin", color="BFBFBF")
    thin_border = Border(left=grid_side, right=grid_side, top=grid_side, bottom=grid_side)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    band_fill = PatternFill(start_color="F7F9FC", end_color="F7F9FC", fill_type="solid")
    # 增加＝綠、減少＝紅、ND 退場＝黃（對齊店舖精簡SKU顏色語言）
    inc_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    inc_font = Font(bold=True, color="006100", size=11)
    dec_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    dec_font = Font(bold=True, color="9C0006", size=11)
    nd_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    nd_font = Font(bold=True, color="7F6000", size=11)
    # 指定店舖（HB87／HC72／HB41）Safety 設定不足＝橘底深橘字
    consult_fill = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")
    consult_font = Font(bold=True, color="843C0B", size=11)
    # 調貨問題類型（Stock Checking / Hybrid 共用）
    gap_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    gap_font = Font(bold=True, color="9C0006", size=11)
    in_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    in_font = Font(bold=True, color="1F4E78", size=11)
    out_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    out_font = Font(bold=True, color="375623", size=11)
    rec_header_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    rec_header_font = Font(bold=True, color="1F3864", size=11)

    _issue_styles = {
        "Safety 設定不足": (inc_fill, inc_font),
        "Safety 設定過高": (dec_fill, dec_font),
        "ND 退場": (nd_fill, nd_font),
        "調入缺口（來源不足）": (gap_fill, gap_font),
        "需要調入": (in_fill, in_font),
        "可轉出供應": (out_fill, out_font),
    }

    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_wrap = Alignment(horizontal="left", vertical="center", wrap_text=True)
    _text_keys = ["Brand", "SKU Desc", "Buyer", "問題說明", "建議方法", "調貨來源 (Site Code)"]
    _delta_cols = {"Safety Qty Change", "Safety 建議調整量"}
    _rec_cols = {"Recommend Safety Stock", "建議 Safety 設定值"}
    _safety_highlight_headers = {
        "Adj. Safety Stock", "Recommend Safety Stock", "Safety Qty Change",
        "建議 Safety 設定值", "Safety 建議調整量",
    }

    if issue_df is None or issue_df.empty:
        ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=12, color="1E40AF")
        ws.cell(row=3, column=1, value="無符合資料").font = Font(size=12)
        _auto_width(ws)
        return
    headers = list(issue_df.columns)
    header_labels = [_display_safety_header(h) for h in headers]
    ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=12, color="1E40AF")
    ws.row_dimensions[1].height = 22
    has_safety_cols = bool(_delta_cols & set(headers))
    _is_ssr_sheet = "Safety Qty Change" in headers
    _has_consult_rows = False
    if _is_ssr_sheet and "Site Code" in headers and "問題類型" in headers:
        _site_s = issue_df["Site Code"].fillna("").astype(str).str.strip().str.upper()
        _type_s = issue_df["問題類型"].fillna("").astype(str).str.strip()
        _has_consult_rows = bool(
            (_site_s.isin(_SSR_OM_CONSULT_SITES) & (_type_s == "Safety 設定不足")).any()
        )
    if has_safety_cols:
        legend_text = "圖例：綠底＝增加 Safety（設定不足）｜紅底＝減少 Safety（設定過高）｜黃底＝ND 退場"
        if _has_consult_rows:
            legend_text += (
                f"｜橘底＝{'／'.join(_SSR_OM_CONSULT_SITES)} 增加 Safety{_SSR_OM_CONSULT_ADVICE_NOTE}"
            )
        legend = ws.cell(row=2, column=1, value=legend_text)
        legend.font = Font(size=9.5, italic=True, color="4B5563")
        ws.row_dimensions[2].height = 18
    for col_idx, (raw_h, disp_h) in enumerate(zip(headers, header_labels), 1):
        cell = ws.cell(row=3, column=col_idx, value=disp_h)
        if raw_h in _safety_highlight_headers:
            cell.font = rec_header_font
            cell.fill = rec_header_fill
        else:
            cell.font = header_font
            cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border
    ws.row_dimensions[3].height = 32
    total = len(issue_df)
    # P0：itertuples＋set 查詢取代 iterrows＋list 查詢；值與格式語意不變
    _text_set = set(_text_keys)
    _issue_col_idx = headers.index("問題類型") if "問題類型" in headers else None
    _site_col_idx = headers.index("Site Code") if "Site Code" in headers else None
    for r_idx, _vals in enumerate(_iter_header_rows(issue_df, headers)):
        excel_row = r_idx + 4
        is_band = (r_idx % 2 == 1)
        row_issue_type = str(_vals[_issue_col_idx]).strip() if _issue_col_idx is not None and pd.notna(_vals[_issue_col_idx]) else ""
        row_site = (
            str(_vals[_site_col_idx]).strip().upper()
            if _site_col_idx is not None and pd.notna(_vals[_site_col_idx]) else ""
        )
        is_consult_row = bool(
            _is_ssr_sheet
            and row_site in _SSR_OM_CONSULT_SITES
            and row_issue_type == "Safety 設定不足"
        )
        for col_idx, h in enumerate(headers, 1):
            val = _vals[col_idx - 1]
            cell = ws.cell(row=excel_row, column=col_idx, value=None if pd.isna(val) else val)
            cell.border = thin_border
            cell.alignment = left_wrap if h in _text_set else center
            is_num = isinstance(val, (int, float)) and not isinstance(val, bool)
            if is_num and h not in _text_set:
                cell.number_format = "+#,##0;-#,##0;0" if h in _delta_cols else "#,##0"
            if is_band:
                cell.fill = band_fill
            if h == "問題類型" and row_issue_type in _issue_styles:
                if is_consult_row:
                    c_fill, c_font = consult_fill, consult_font
                else:
                    c_fill, c_font = _issue_styles[row_issue_type]
                cell.fill = c_fill
                cell.font = c_font
            elif h in _delta_cols and is_num:
                if val > 0:
                    cell.fill = consult_fill if is_consult_row else inc_fill
                    cell.font = consult_font if is_consult_row else inc_font
                elif val < 0:
                    cell.fill = dec_fill
                    cell.font = dec_font
            elif h in _rec_cols and is_num:
                if row_issue_type == "Safety 設定不足":
                    cell.fill = consult_fill if is_consult_row else inc_fill
                    cell.font = consult_font if is_consult_row else inc_font
                elif row_issue_type == "Safety 設定過高":
                    cell.fill = dec_fill
                    cell.font = dec_font
                elif row_issue_type == "ND 退場":
                    cell.fill = nd_fill
                    cell.font = nd_font
        if progress_callback and (r_idx % 200 == 0 or r_idx == total - 1):
            p = progress_start + (progress_end - progress_start) * ((r_idx + 1) / max(total, 1))
            progress_callback(p, f"寫入店舖問題 SKU ({r_idx+1}/{total})...")

    # 設定合適欄寬（避免「問題說明／變更原因」與「建議方法」被預設欄寬截斷）
    _preferred_widths = {
        "Site Code": 11.0,
        "Shop Name": 20.0,
        "OM": 14.0,
        "Shop Nature": 14.0,
        "Brand": 16.0,
        "SKU": 13.0,
        "SKU Desc": 34.0,
        "Buyer": 16.0,
        "問題類型": 18.0,
        "問題說明": 54.0,
        "建議方法": 44.0,
        "調貨來源 (Site Code)": 24.0,
        "Recommendation of new Safety Qty / ND": 22.0,
        "銷量帶": 11.0,
        "銷量存貨分類": 14.0,
    }
    col_widths: dict[int, float] = {}
    wrap_cols: set[int] = set()
    for col_idx, (raw_h, disp_h) in enumerate(zip(headers, header_labels), 1):
        w = _preferred_widths.get(raw_h)
        if w is None:
            disp_len = sum(1.9 if ord(ch) > 0x2E80 else 1.0 for ch in str(disp_h))
            w = max(13.0, min(disp_len + 4.0, 22.0))
        ws.column_dimensions[get_column_letter(col_idx)].width = w
        col_widths[col_idx] = w
        if raw_h in _text_set:
            wrap_cols.add(col_idx)
    _fit_shop_issue_row_heights(ws, 4, col_widths, wrap_cols)

    ws.freeze_panes = "A4"
    ws.sheet_view.zoomScale = 85
    ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{3 + total}"
    _auto_width(ws)

