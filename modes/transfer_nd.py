# -*- coding: utf-8 -*-
"""ND SKU with Stock Review(轉貨模式)：指定轉出店舖（RP Type＝ND 且有庫存）轉貨至有銷售記錄的 RF 店舖。

流程與 P90D 0 Sales Review(轉貨模式) 相同，只把轉出條件由「0 Sales」換成「RP Type＝ND」，
並把接收店收窄為 RP Type＝RF：
1. ``build_nd_transfer_candidates``：列出候選轉出店舖（RP Type＝ND 且 Shop Stock Qty (CM) > 0，
   另附「有銷售 ND SKU 數」＝其中 Sold Qty (P90D) > 0 的 SKU 數），供介面勾選指定轉出店舖。
2. ``transform_nd_transfer``：依勾選的轉出店舖產生轉貨單與四張彙總表。
3. ``generate_excel_nd_transfer``：產生六個工作表（說明、轉貨單、轉出店舖彙總、接收店舖彙總、
   SKU 轉貨彙總、MCH1 分類彙總；無 RAW）。

規則（不分 OM 群組，轉貨數量不設上限）：
- 轉出：已選轉出店舖中 RP Type＝ND 且有庫存的列，轉出數量為 Shop Stock Qty (CM) 全數
  （不看銷售記錄，即使該列仍有銷售亦照轉；轉出店銷量已列於轉貨單「轉出店 Sold Qty (P90D)」欄供核對）。
- 接收：同 SKU、非轉出店舖、RP Type＝RF 且 Sold Qty (P90D) > 0 的列（有銷售記錄），不論有無庫存。
- 分配：同 SKU 的轉出總量按接收店 Sold Qty (P90D) 比例分配，以最大餘數法取整數件、全數分完；
  只有一間接收店時全數給該店；無接收店時該 SKU 不轉出，列入未分配。
- 接收店舖集中模式（介面預設「按件數自動集中」）：每個 SKU 可只分配給 Sold Qty (P90D) 最高的
  1–2 間或 3–4 間 RF 接收店，或按件數自動集中（3 件或以下 1 間、4–6 件 2 間、7–9 件 3 間，
  每間以 2–3 件為目標，每間先保底 2 件），減少每店只收到 1 件、出貨要分多箱的情況；
  轉出總量仍力求全數接收。
- 接收量上限（可選，「補到 14 日」封頂）：每間接收店最多接收其 14 日需求
  （Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0）；超出上限的餘量在尚有
  需求的接收店之間按銷售比例重新分配，仍未派完者列未分配（保留原店）。
- RP Type 比對為去除前後空格、大小寫不敏感；``RP Type`` 為必要欄位，缺欄即停止計算，
  空白或其他非 RF／ND 的值一律不納入轉出與接收（列 warning）。
- 「Site Code × SKU」重複列一律停止計算（與 P90D 模式及調貨段同一準則）。
- MCH 篩選（選填）：執行前可按 Adj. MCH1 排除部分分類（傳 None 或包含全部值＝不排除），
  對轉出與接收兩側同時生效；報表另附 MCH1 分類彙總（按 Adj. MCH1）。
- 目標轉走件數（可選，``target_out_qty``）：除指定轉出店舖外，可按「Site Code × SKU」或只按
  SKU（已選轉出店舖合計）指定轉走件數（例如 SKU 現有 10 件、目標轉走 4 件）；未指定者全數轉出，
  目標高於庫存時以庫存為上限，目標 0 即不轉出；轉貨單另附「轉出店 Shop Stock Qty (CM) 調前」
  與「轉出店目標轉走件數 (件)」欄供核對。

90 日有貨準則（LM／LLM）與新品除外只適用 P90D 模式的轉出判定；ND 模式不看銷售記錄，
不受此準則約束。分配、配對與彙總沿用 modes/transfer_p90d.py 的同一引擎（``nd_mode=True``），
本模組只提供對外介面。
"""
import pandas as pd

from modes.transfer_p90d import (
    _apply_mch_filter,
    _first_nonblank,
    _normalize_sites,
    _prepare_transfer_base,
    _source_pool,
    build_mch_options,
    build_transfer_candidates,
    generate_excel_p90d_transfer,
    parse_target_out_file,
    receiver_limit_label,
    transform_p90d_transfer,
)

__all__ = [
    "build_nd_transfer_candidates",
    "build_nd_transfer_target_rows",
    "build_mch_options",
    "parse_target_out_file",
    "receiver_limit_label",
    "transform_nd_transfer",
    "generate_excel_nd_transfer",
]


def build_nd_transfer_candidates(df_input, shop_natures: list[str] | None = None, mch1_filter=None):
    """候選轉出店舖一覽：RP Type＝ND 且 Shop Stock Qty (CM) > 0 的列，依店舖彙總。

    ``mch1_filter`` 為執行前的 MCH1 篩選（None 或包含全部值＝不排除）。
    """
    return build_transfer_candidates(
        df_input, shop_natures=shop_natures, mch1_filter=mch1_filter, nd_mode=True,
    )


def transform_nd_transfer(
    df_input,
    transfer_out_sites: list[str],
    progress_callback=None,
    shop_natures: list[str] | None = None,
    mch1_filter=None,
    receiver_limit: int | str | None = None,
    receiver_cap: bool = False,
    target_out_qty=None,
):
    """依指定轉出店舖產生轉貨計畫（RP Type＝ND 且有庫存 → RP Type＝RF 且有銷售記錄的店舖）。

    ``mch1_filter`` 為執行前的 MCH 篩選（None 或包含全部值＝不排除），
    對轉出與接收兩側同時生效。

    ``receiver_limit`` 為每個 SKU 的接收店舖集中方式（None＝不限，原有行為）：
    - ``"auto"``：按件數自動集中——接收店數＝ceil(同 SKU 轉出總量 ÷ 3)，
      3 件或以下 1 間、4–6 件 2 間、7–9 件 3 間，每間以 2–3 件為目標；
    - 2／4：固定只取 Sold Qty (P90D) 最高的 1–2／3–4 間 RF 接收店。
    集中後再按這批店舖的銷售比例分配，轉出總量仍力求全數接收。

    ``receiver_cap=True`` 時啟用接收量「補到 14 日」封頂：每間接收店最多接收其
    14 日需求（Sold Qty (P90D) ÷ 90 × 14 無條件進位 − 調前庫存，最低 0），
    超出的餘量在尚有需求的接收店之間重新分配，仍未派完者列未分配（保留原店）。

    ``target_out_qty``（可選）為目標轉走件數：可傳 DataFrame（欄位 Site Code〔選填〕、
    SKU、目標轉走件數）、dict（key 為 ``(site, sku)`` 或 ``sku``）或序列；
    未指定者全數轉出，目標高於庫存時以庫存為上限，目標 0 即不轉出。

    回傳 (plan_df, out_shop_df, in_shop_df, sku_df, mch_df, stats, warnings)。
    """
    return transform_p90d_transfer(
        df_input,
        transfer_out_sites,
        progress_callback=progress_callback,
        shop_natures=shop_natures,
        mch1_filter=mch1_filter,
        nd_mode=True,
        receiver_limit=receiver_limit,
        receiver_cap=receiver_cap,
        target_out_qty=target_out_qty,
    )


_TARGET_ROWS_BY_SITE_COLUMNS = [
    "轉出 Site Code", "Shop Name", "SKU", "SKU Desc", "現有庫存 (件)", "目標轉走件數",
]
_TARGET_ROWS_BY_SKU_COLUMNS = [
    "SKU", "SKU Desc", "轉出店舖（Site Code）", "現有庫存 (件)", "目標轉走件數",
]


def build_nd_transfer_target_rows(
    df_input,
    transfer_out_sites: list[str],
    shop_natures: list[str] | None = None,
    mch1_filter=None,
    by_site: bool = True,
):
    """目標轉走件數的填寫模板：已選轉出店舖的 RP Type＝ND 且有庫存列。

    受 ``shop_natures`` 與 ``mch1_filter`` 影響（與執行時的轉出範圍同一口徑）。
    ``by_site=True``：每個「Site Code × SKU」一列（欄位：轉出 Site Code、Shop Name、SKU、
    SKU Desc、現有庫存 (件)、目標轉走件數）；``by_site=False``：每個 SKU 一列（欄位：SKU、
    SKU Desc、轉出店舖（Site Code）、現有庫存 (件)、目標轉走件數，現有庫存＝已選店舖合計）。
    「目標轉走件數」預設＝現有庫存（即全數轉走），使用者改細即只轉走指定件數。
    """
    columns = _TARGET_ROWS_BY_SITE_COLUMNS if by_site else _TARGET_ROWS_BY_SKU_COLUMNS
    sites = _normalize_sites(transfer_out_sites)
    if not sites:
        return pd.DataFrame(columns=columns)
    base, _warnings, meta = _prepare_transfer_base(df_input, shop_natures=shop_natures, require_rp=True)
    if base.empty:
        return pd.DataFrame(columns=columns)
    base = _apply_mch_filter(base, mch1_filter=mch1_filter)
    if base.empty:
        return pd.DataFrame(columns=columns)
    pool = _source_pool(base, True, meta)
    pool = pool[pool["_site"].isin(sites)]
    if pool.empty:
        return pd.DataFrame(columns=columns)
    if by_site:
        g = pool.groupby(["_site", "_sku"], sort=True)
        out = pd.DataFrame({
            "轉出 Site Code": g.size().index.get_level_values(0),
            "Shop Name": g["_name"].agg(_first_nonblank).values,
            "SKU": g.size().index.get_level_values(1),
            "SKU Desc": g["SKU Desc"].agg(_first_nonblank).values,
            "現有庫存 (件)": g["_stock"].sum().round().astype(int).values,
        })
    else:
        g = pool.groupby("_sku", sort=True)
        out = pd.DataFrame({
            "SKU": g.size().index,
            "SKU Desc": g["SKU Desc"].agg(_first_nonblank).values,
            "轉出店舖（Site Code）": g["_site"].agg(lambda s: "、".join(sorted(set(s)))).values,
            "現有庫存 (件)": g["_stock"].sum().round().astype(int).values,
        })
    out["目標轉走件數"] = out["現有庫存 (件)"].astype(int)
    return out[columns].reset_index(drop=True)


def generate_excel_nd_transfer(
    plan_df,
    out_shop_df,
    in_shop_df,
    sku_df,
    mch_df=None,
    stats: dict | None = None,
    nature_label: str = "全部",
    mch_filter_label: str = "全部（未排除）",
    progress_callback=None,
    receiver_limit: int | str | None = None,
    receiver_cap: bool = False,
):
    """產生六個工作表：說明、轉貨單、轉出店舖彙總、接收店舖彙總、SKU 轉貨彙總、MCH1 分類彙總（無 RAW）。

    ``receiver_limit`` 只影響說明頁的「接收店舖集中模式」參數
    （None＝不限、"auto"＝按件數自動集中、2／4＝固定集中）。
    ``receiver_cap`` 只影響說明頁的「接收量上限」參數（False＝不限、True＝補到 14 日封頂）。
    """
    return generate_excel_p90d_transfer(
        plan_df,
        out_shop_df,
        in_shop_df,
        sku_df,
        mch_df=mch_df,
        stats=stats,
        nature_label=nature_label,
        mch_filter_label=mch_filter_label,
        progress_callback=progress_callback,
        nd_mode=True,
        receiver_limit=receiver_limit,
        receiver_cap=receiver_cap,
    )
