# -*- coding: utf-8 -*-
"""Safety Stock x NetStock Review 五項轉貨優化測試：
1. donor_sort_by_excess：來源店大額／積壓優先（維持 ND 先於 RF）
2. min_transfer_qty：單筆最低調貨件數（防 RF 1 件碎單，ND／零銷清貨豁免）
3. rf_donor_min_keep：RF 有銷量來源店最低保留件數（ND 及零銷不受限）
4. same_om_first：不限OM 分配先由同 OM 補足，不足才跨 OM 補足
5. transfer_target_days：可調調貨目標周轉天數（預設 14 日，可調 7–30 日）
"""

import pandas as pd
from openpyxl import Workbook

import transformer as t
from modes.hybrid import _write_hybrid_guide_sheet


def _row(**kw):
    row = {
        "Buyer": "B1",
        "Brand": "BrandA",
        "SKU": "1001",
        "Site Code": "S01",
        "Item_Shop": "Test Product-S01",
        "Shop Nature": "Tourist",
        "RP Type": "RF",
        "OM": "OM_A",
        "Adj. Safety Stock": 5,
        "Shop Stock Qty (CM)": 0,
        "Shop Monthly Sold Qty (P90D)": 30.0,
        "Sold Qty (P90D)": 90.0,
        "D001 Net Stock Qty (CM)": 10,
        "Supply Source": "Warehouse",
    }
    row.update(kw)
    return row


def _df(rows):
    return pd.DataFrame([_row(**r) for r in rows])


def test_donor_sort_by_excess_picks_largest_donor_first():
    df = _df([
        # 需求店：Tourist, 庫存 0, P90D=90 -> 需求 14 件
        {"Site Code": "T01", "Shop Nature": "Tourist", "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # 小來源店排在前面：NT, 庫存 16, P90D=90 (14日=14) -> 超額 2 件
        {"Site Code": "N01", "Shop Nature": "Non Tourist", "Shop Stock Qty (CM)": 16, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # 大來源店排在後面：NT, 庫存 34, P90D=90 (14日=14) -> 超額 20 件
        {"Site Code": "N02", "Shop Nature": "Non Tourist", "Shop Stock Qty (CM)": 34, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
    ])
    raw_old, _, _, _, _, _, _ = t.transform_hybrid(df, donor_sort_by_excess=False)
    raw_new, _, _, _, _, stats_new, _ = t.transform_hybrid(df, donor_sort_by_excess=True)

    # 舊行為：按檔案列序先抽 N01:2 再抽 N02:12（拆 2 間）
    assert raw_old.loc[raw_old["Site Code"] == "T01", "調貨來源 (Site Code)"].iloc[0] == "N01:2; N02:12"
    # 新行為：大來源優先，直接 N02:14 一次過補齊（只用 1 間）
    assert raw_new.loc[raw_new["Site Code"] == "T01", "調貨來源 (Site Code)"].iloc[0] == "N02:14"
    assert stats_new["donor_sort_by_excess"] is True


def test_min_transfer_qty_skips_rf_1_piece_but_allows_nd_clearance():
    df = _df([
        # 需求店：需要 14 件
        {"Site Code": "T01", "Shop Nature": "Tourist", "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # RF 小碎單來源：超額僅 1 件（庫存 15，14日=14）
        {"Site Code": "N01", "Shop Nature": "Non Tourist", "RP Type": "RF", "Shop Stock Qty (CM)": 15, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # ND 清貨來源：超額僅 1 件（豁免最低件數，仍應清走）
        {"Site Code": "N02", "Shop Nature": "Non Tourist", "RP Type": "ND", "Shop Stock Qty (CM)": 15, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # RF 正常來源：超額 5 件
        {"Site Code": "N03", "Shop Nature": "Non Tourist", "RP Type": "RF", "Shop Stock Qty (CM)": 19, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
    ])
    raw, _, _, _, _, stats, _ = t.transform_hybrid(df, min_transfer_qty=2)
    src = raw.loc[raw["Site Code"] == "T01", "調貨來源 (Site Code)"].iloc[0]
    assert "N01:" not in src       # RF 1 件碎單被略過
    assert "N02:1" in src          # ND 1 件豁免照常清走
    assert "N03:5" in src          # RF 5 件正常轉出
    assert int(raw.loc[raw["Site Code"] == "T01", "實際調入量"].iloc[0]) == 6
    assert stats["min_transfer_qty"] == 2


def test_rf_donor_min_keep_protects_rf_but_not_nd_or_zero_sales():
    df = _df([
        {"Site Code": "T01", "Shop Nature": "Tourist", "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # RF 慢銷來源：P90D=6 -> 14日=0.93，現存 4 件 -> 原本可轉 3 件（剩 1 件）；設保底 3 件後只能轉 1 件（剩 3 件）
        {"Site Code": "N01", "Shop Nature": "Non Tourist", "RP Type": "RF", "Shop Stock Qty (CM)": 4, "Sold Qty (P90D)": 6.0, "Shop Monthly Sold Qty (P90D)": 2.0},
        # ND 慢銷來源：P90D=6 -> 14日=0.93，現存 4 件 -> ND 不受 RF 保底影響，仍可轉 3 件
        {"Site Code": "N02", "Shop Nature": "Non Tourist", "RP Type": "ND", "Shop Stock Qty (CM)": 4, "Sold Qty (P90D)": 6.0, "Shop Monthly Sold Qty (P90D)": 2.0},
        # RF 真坐貨零銷來源：現存 4 件 -> 真坐貨全數可轉出 4 件，不受保底影響
        {"Site Code": "N03", "Shop Nature": "Non Tourist", "RP Type": "RF", "Shop Stock Qty (CM)": 4, "Sold Qty (P90D)": 0.0, "Shop Monthly Sold Qty (P90D)": 0.0},
    ])
    raw_0, _, _, _, _, _, _ = t.transform_hybrid(df, rf_donor_min_keep=0)
    raw_3, _, _, _, _, stats_3, _ = t.transform_hybrid(df, rf_donor_min_keep=3)

    assert int(raw_0.loc[raw_0["Site Code"] == "N01", "可轉出貨量 (Non Tourist)"].iloc[0]) == 3
    assert int(raw_3.loc[raw_3["Site Code"] == "N01", "可轉出貨量 (Non Tourist)"].iloc[0]) == 1
    assert int(raw_3.loc[raw_3["Site Code"] == "N02", "可轉出貨量 (Non Tourist)"].iloc[0]) == 3
    assert int(raw_3.loc[raw_3["Site Code"] == "N03", "可轉出貨量 (Non Tourist)"].iloc[0]) == 4
    assert stats_3["rf_donor_min_keep"] == 3


def test_same_om_first_prefers_same_om_then_falls_back_cross_om():
    df = _df([
        # 需求店：OM_A，需要 14 件
        {"Site Code": "T01", "Shop Nature": "Tourist", "OM": "OM_A", "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # 跨 OM 來源（NT，排在前面）：OM_B，超額 20 件
        {"Site Code": "N01", "Shop Nature": "Non Tourist", "OM": "OM_B", "Shop Stock Qty (CM)": 34, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        # 同 OM 來源（Mix，排在後面）：OM_A，超額 6 件
        {"Site Code": "M01", "Shop Nature": "Mix", "OM": "OM_A", "Shop Stock Qty (CM)": 20, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
    ])
    raw_off, _, _, _, _, _, _ = t.transform_hybrid(df, same_om_first=False)
    raw_on, _, _, _, _, stats_on, _ = t.transform_hybrid(df, same_om_first=True)

    # 關閉：直接從跨 OM 的 NT 店拿滿 14 件
    assert raw_off.loc[raw_off["Site Code"] == "T01", "調貨來源 (Site Code)"].iloc[0] == "N01:14"
    # 開啟：先拿同 OM 的 M01:6，不足的 8 件再由跨 OM 的 N01:8 補足
    assert raw_on.loc[raw_on["Site Code"] == "T01", "調貨來源 (Site Code)"].iloc[0] == "M01:6; N01:8"
    assert stats_on["same_om_first"] is True


def test_transfer_target_days_adjusts_demand_and_excess():
    df = _df([
        {"Site Code": "T01", "Shop Nature": "Tourist", "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
        {"Site Code": "N01", "Shop Nature": "Non Tourist", "Shop Stock Qty (CM)": 30, "Sold Qty (P90D)": 90.0, "Shop Monthly Sold Qty (P90D)": 30.0},
    ])
    raw_14, _, _, _, _, _, _ = t.transform_hybrid(df, transfer_target_days=14)
    raw_20, _, _, _, _, stats_20, _ = t.transform_hybrid(df, transfer_target_days=20)

    # 14日：需求 14，N01 超額 30-14=16 -> 調入 14
    assert int(raw_14.loc[raw_14["Site Code"] == "T01", "調入需求量 (補到14日)"].iloc[0]) == 14
    assert int(raw_14.loc[raw_14["Site Code"] == "N01", "可轉出貨量 (Non Tourist)"].iloc[0]) == 16
    # 20日：需求 20，N01 超額 30-20=10 -> 調入 10，缺口 10
    assert int(raw_20.loc[raw_20["Site Code"] == "T01", "調入需求量 (補到14日)"].iloc[0]) == 20
    assert int(raw_20.loc[raw_20["Site Code"] == "N01", "可轉出貨量 (Non Tourist)"].iloc[0]) == 10
    assert int(raw_20.loc[raw_20["Site Code"] == "T01", "實際調入量"].iloc[0]) == 10
    assert stats_20["transfer_target_days"] == 20


def test_hybrid_guide_sheet_echoes_five_optimizations():
    wb = Workbook()
    ws = wb.active
    _write_hybrid_guide_sheet(ws, {
        "transfer_target_days": 18,
        "donor_sort_by_excess": True,
        "min_transfer_qty": 2,
        "rf_donor_min_keep": 3,
        "same_om_first": True,
    })
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)
    assert "18 日" in text
    assert "來源店大額／積壓優先" in text
    assert "≥ 2 件" in text
    assert "至少保留 3 件" in text
    assert "同 OM 優先" in text
