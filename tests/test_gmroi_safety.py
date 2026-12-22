# -*- coding: utf-8 -*-
"""GMROI Safety Review 模式單元測試與整合測試。"""
from __future__ import annotations

import datetime
import math
import sys
from pathlib import Path

import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook

_ROOT = Path(__file__).resolve().parents[1]
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

from modes import MODE_REGISTRY  # noqa: E402
from modes.gmroi_safety import (  # noqa: E402
    GMROI_SAFETY_MODE_NAME,
    build_gmroi_dos_reference_df,
    build_safety_decision_guide_df,
    generate_excel_gmroi_safety,
    transform_gmroi_safety,
)
import transformer  # noqa: E402


def _make_row(
    sku: str,
    site: str,
    *,
    buyer: str = "B1 - Alice",
    brand: str = "BrandA",
    nature: str = "Tourist",
    om: str = "OM1",
    rp: str = "RF",
    supply: str = "Warehouse",
    safety: int = 5,
    shop_qty: float = 10.0,
    unit_cost: float = 100.0,
    d001_qty: float = 50.0,
    sold_p90d: float = 90.0,
    sold_m2: float = 30.0,
    sold_m1: float = 30.0,
    sold_cm: float = 15.0,
    unit_price: float = 120.0,
    status: str = "Normal",
    launch_date: str = "2024-01-01",
    blocked_qty: float = 0.0,
) -> dict:
    # 讓 Net Sales 反推接近 unit_price
    return {
        "Buyer": buyer,
        "Brand": brand,
        "SKU": sku,
        "SKU Desc": f"Desc {sku}",
        "Adj. SST": "01 - Major",
        "Adj. MCH1": "01 - SKIN CARE",
        "MCH2": "FACE & NECK",
        "Item Status": "Active",
        "Launch Date": launch_date,
        "Site Code": site,
        "Item_Shop": f"{sku}_{site} 店舖{site}",
        "OM": om,
        "Shop Nature": nature,
        "RP Type": rp,
        "Supply Source": supply,
        "Shop Stock Status": status,
        "Adj. Safety Stock": safety,
        "Shop Stock Qty (LLM)": shop_qty,
        "Shop Stock Qty (LM)": shop_qty,
        "Shop Stock Qty (CM)": shop_qty,
        "Shop Stock Value (LLM)": shop_qty * unit_cost,
        "Shop Stock Value (LM)": shop_qty * unit_cost,
        "Shop Stock Value (CM)": shop_qty * unit_cost,
        "D001 Stock Qty (LLM)": d001_qty,
        "D001 Stock Qty (LM)": d001_qty,
        "D001 Stock Qty (CM)": d001_qty,
        "Sold Qty (M-2)": sold_m2,
        "Sold Qty (M-1)": sold_m1,
        "Sold Qty (CM - MTD)": sold_cm,
        "Sold Qty (P90D)": sold_p90d,
        "Shop Monthly Sold Qty (P90D)": sold_p90d / 3.0,
        "Net Sales (M-2)": sold_m2 * unit_price,
        "Net Sales (M-1)": sold_m1 * unit_price,
        "Net Sales (CM - MTD)": sold_cm * unit_price,
        "Shop Blocked Qty (CM)": blocked_qty,
    }


def test_registry_and_shim_exports():
    assert GMROI_SAFETY_MODE_NAME in MODE_REGISTRY
    entry = MODE_REGISTRY[GMROI_SAFETY_MODE_NAME]
    assert entry["module"] == "modes.gmroi_safety"
    assert entry["transform"] == "transform_gmroi_safety"
    assert entry["generate_excel"] == "generate_excel_gmroi_safety"
    assert hasattr(transformer, "transform_gmroi_safety")
    assert hasattr(transformer, "generate_excel_gmroi_safety")


def test_gp_and_gmroi_dos_cap_math_and_moq_floor():
    # 15% GP：cost=85, price=100 => GP%=15%
    # 目標 GMROI=2.5 => 全線 DOS 上限 = 365 * 0.15 / (0.85 * 2.5) = 25.76 ≈ 25.8 日
    # 店舖 DOS 上限 (25%) = 6.44 日 (高於下限 4.0 日)
    # Tourist 基礎 10 日：日均 3 件 => 原建議 30 件；封頂 ceil(3 * 6.44) = 20 件
    rows = [
        _make_row(
            "SKU_LOW_GP", "S001",
            nature="Tourist", safety=10,
            shop_qty=30.0, unit_cost=85.0, unit_price=100.0,
            d001_qty=200.0, sold_p90d=270.0, sold_m2=90.0, sold_m1=90.0, sold_cm=45.0,
        ),
        # 低銷店：日均 0.1 件 => 原建議 ceil(0.1*10)=1 -> 保底 3 件；封頂仍保底 3 件
        _make_row(
            "SKU_LOW_GP", "S002",
            nature="Tourist", safety=5,
            shop_qty=5.0, unit_cost=85.0, unit_price=100.0,
            d001_qty=200.0, sold_p90d=9.0, sold_m2=3.0, sold_m1=3.0, sold_cm=1.5,
        ),
    ]
    df = pd.DataFrame(rows)
    bundle, warnings = transform_gmroi_safety(
        df,
        data_date=datetime.date(2026, 12, 15),
        target_gmroi=2.5,
        enable_gmroi_cap=True,
        store_dos_share=0.25,
        store_cap_min_days=4.0,
        safety_mode="allow_both",
        safety_basis="turnday",
        deadband_units=0,
        max_drop_pct=None,
    )
    assert not warnings
    sku_df = bundle["sku_summary_df"]
    assert len(sku_df) == 1
    assert sku_df.loc[0, "估算 GP%"] == pytest.approx(0.15, abs=1e-4)
    assert sku_df.loc[0, "目標全線 DOS 上限"] == pytest.approx(25.8, abs=0.2)

    det = bundle["detail_df"].set_index("Site Code")
    # S001 被 GMROI 封頂由 30 降至 20
    assert det.loc["S001", "原 Safety 建議 (未封頂)"] == 30
    assert det.loc["S001", "Recommend Safety Stock"] == 20
    assert det.loc["S001", "是否觸發 GMROI 封頂"] == "是（GMROI封頂）"
    # S002 保留 3 件 MOQ 保底
    assert det.loc["S002", "Recommend Safety Stock"] == 3


def test_batch_invariance_full_vs_sku_subset():
    """500 SKU 拆批（每隻 SKU 帶齊全線店舖）與全盤一起跑的結果必須 100% 一致。"""
    rows = []
    # SKU_A: 低 GP 快流 + 缺貨 + D001 有貨
    for i, (nat, qty, sold) in enumerate([("Tourist", 0, 120), ("Mix", 20, 90), ("Non Tourist", 30, 60)], 1):
        rows.append(_make_row(
            "SKU_A", f"H0{i}", nature=nat, shop_qty=qty,
            unit_cost=85.0, unit_price=100.0, d001_qty=40.0,
            sold_p90d=sold, sold_m2=sold / 3, sold_m1=sold / 3, sold_cm=sold / 6,
            status="OOS (0 Stock)" if qty == 0 else "Normal",
        ))
    # SKU_B: 高 GP 慢流
    for i, nat in enumerate(["Tourist", "Mix", "Non Tourist"], 1):
        rows.append(_make_row(
            "SKU_B", f"H0{i}", nature=nat, safety=12, shop_qty=40,
            unit_cost=40.0, unit_price=100.0, d001_qty=100.0,
            sold_p90d=6.0, sold_m2=2.0, sold_m1=2.0, sold_cm=1.0,
        ))
    # SKU_C: 另一隻干擾 SKU
    for i, nat in enumerate(["Tourist", "Mix", "Non Tourist"], 1):
        rows.append(_make_row(
            "SKU_C", f"H0{i}", nature=nat, safety=6, shop_qty=15,
            unit_cost=65.0, unit_price=100.0, d001_qty=30.0,
            sold_p90d=45.0, sold_m2=15.0, sold_m1=15.0, sold_cm=7.5,
        ))

    full_df = pd.DataFrame(rows)
    sub_df = full_df[full_df["SKU"].isin(["SKU_A", "SKU_B"])].copy()

    kw = dict(data_date=datetime.date(2026, 12, 15), target_gmroi=2.5, deadband_units=0)
    full_bundle, _ = transform_gmroi_safety(full_df, **kw)
    sub_bundle, _ = transform_gmroi_safety(sub_df, **kw)

    f_sku = full_bundle["sku_summary_df"].set_index("SKU").loc[["SKU_A", "SKU_B"]]
    s_sku = sub_bundle["sku_summary_df"].set_index("SKU").loc[["SKU_A", "SKU_B"]]
    for col in ("估算 GP%", "全線估算 GMROI (含D001)", "目標全線 DOS 上限", "商品定位", "風險警示明細", "全線最終建議 Safety 合計"):
        pd.testing.assert_series_equal(f_sku[col], s_sku[col], check_names=False)

    f_det = full_bundle["detail_df"]
    f_det = f_det[f_det["SKU"].isin(["SKU_A", "SKU_B"])].sort_values(["SKU", "Site Code"]).reset_index(drop=True)
    s_det = sub_bundle["detail_df"].sort_values(["SKU", "Site Code"]).reset_index(drop=True)
    pd.testing.assert_series_equal(f_det["Recommend Safety Stock"], s_det["Recommend Safety Stock"])


def test_four_red_flags_and_vendor_exclusion_and_tighten():
    rows = [
        # 1) 警示 1A：快流缺貨但 D001 有貨
        _make_row("SKU_1A", "S1", shop_qty=0.0, status="OOS (0 Stock)", d001_qty=80.0, sold_p90d=120.0, sold_m2=40, sold_m1=40, sold_cm=20, unit_cost=60, unit_price=100),
        _make_row("SKU_1A", "S2", shop_qty=20.0, status="Normal", d001_qty=80.0, sold_p90d=120.0, sold_m2=40, sold_m1=40, sold_cm=20, unit_cost=60, unit_price=100),
        # 2) 警示 1B：快流缺貨且 D001 見底
        _make_row("SKU_1B", "S1", shop_qty=0.0, status="OOS (0 Stock)", d001_qty=0.0, sold_p90d=120.0, sold_m2=40, sold_m1=40, sold_cm=20, unit_cost=60, unit_price=100),
        _make_row("SKU_1B", "S2", shop_qty=20.0, status="Normal", d001_qty=0.0, sold_p90d=120.0, sold_m2=40, sold_m1=40, sold_cm=20, unit_cost=60, unit_price=100),
        # 3) 警示 2：低 GP (15%) 超 DOS 上限 (25.8 日)
        _make_row("SKU_2", "S1", shop_qty=60.0, d001_qty=100.0, sold_p90d=90.0, sold_m2=30, sold_m1=30, sold_cm=15, unit_cost=85, unit_price=100),
        # 4) 警示 3：高 GP (60%) 慢流高 Safety (15 件)，基礎建議 5 件 → 開啟收緊後壓至 3 件
        _make_row("SKU_3", "S1", safety=15, shop_qty=100.0, d001_qty=40.0, sold_p90d=45.0, sold_m2=15, sold_m1=15, sold_cm=7.5, unit_cost=40, unit_price=100),
        # 5) 警示 4：Warehouse SKU，D001=0 (<15%)，S1 缺貨、S2 積壓
        _make_row("SKU_4_WH", "S1", supply="Warehouse", safety=5, shop_qty=0.0, status="OOS (0 Stock)", d001_qty=0.0, sold_p90d=30.0, sold_m2=10, sold_m1=10, sold_cm=5, unit_cost=65, unit_price=100),
        _make_row("SKU_4_WH", "S2", supply="Warehouse", safety=5, shop_qty=40.0, status="Overstock", d001_qty=0.0, sold_p90d=3.0, sold_m2=1, sold_m1=1, sold_cm=0.5, unit_cost=65, unit_price=100),
        # 6) Vendor 直送 SKU 不應觸發警示 4
        _make_row("SKU_4_VD", "S1", supply="Vendor", safety=5, shop_qty=0.0, status="OOS (0 Stock)", d001_qty=0.0, sold_p90d=30.0, sold_m2=10, sold_m1=10, sold_cm=5, unit_cost=65, unit_price=100),
        _make_row("SKU_4_VD", "S2", supply="Vendor", safety=5, shop_qty=40.0, status="Overstock", d001_qty=0.0, sold_p90d=3.0, sold_m2=1, sold_m1=1, sold_cm=0.5, unit_cost=65, unit_price=100),
    ]
    df = pd.DataFrame(rows)
    bundle, _ = transform_gmroi_safety(
        df,
        data_date=datetime.date(2026, 12, 15),
        tighten_high_gp_slow=True,
        min_display_qty=3,
        max_drop_pct=None,
    )
    full_sku = bundle["sku_summary_full_df"].set_index("SKU")
    assert bool(full_sku.loc["SKU_1A", "警示1A_D001有貨缺貨"]) is True
    assert full_sku.loc["SKU_1A", "主要負責部門"] == "RP Team"
    assert bool(full_sku.loc["SKU_1B", "警示1B_D001見底缺貨"]) is True
    assert "Buyer" in full_sku.loc["SKU_1B", "主要負責部門"]
    assert bool(full_sku.loc["SKU_2", "警示2_低GP超DOS"]) is True
    assert bool(full_sku.loc["SKU_3", "警示3_高GP慢流高Safety"]) is True
    assert bool(full_sku.loc["SKU_4_WH", "警示4_店堆倉空"]) is True
    assert bool(full_sku.loc["SKU_4_VD", "警示4_店堆倉空"]) is False

    # 高 GP 慢流開啟收緊至 Min Display=3 後，SKU_3 應被收緊至 3 件
    det = bundle["detail_df"].set_index("SKU")
    assert det.loc["SKU_3", "Recommend Safety Stock"] == 3
    assert det.loc["SKU_3", "是否觸發 GMROI 封頂"] == "是（高GP慢流收緊）"


def test_degraded_no_value_increase_only_privacy_and_om_consult_and_excel():
    rows = [
        _make_row("SKU_X", "HB87", om="OM_SPECIAL", safety=2, shop_qty=0.0, status="OOS (0 Stock)", sold_p90d=90.0, sold_m2=30, sold_m1=30, sold_cm=15),
        _make_row("SKU_X", "S002", om="OM_NORMAL", safety=20, shop_qty=30.0, status="Normal", sold_p90d=90.0, sold_m2=30, sold_m1=30, sold_cm=15),
    ]
    df_full = pd.DataFrame(rows)

    # 1) 缺 Value 欄時不當機且列 warning
    df_no_val = df_full.drop(columns=["Shop Stock Value (LLM)", "Shop Stock Value (LM)", "Shop Stock Value (CM)"])
    b_nv, w_nv = transform_gmroi_safety(df_no_val, data_date=datetime.date(2026, 12, 15))
    assert any("金額欄" in w for w in w_nv)
    assert len(b_nv["sku_summary_df"]) == 1

    # 2) increase_only 不會出現負變動
    b_inc, _ = transform_gmroi_safety(df_full, data_date=datetime.date(2026, 12, 15), safety_mode="increase_only")
    assert (b_inc["detail_df"]["Safety Qty Change"] >= 0).all()

    # 3) 店舖行動清單不含成本／GP%／毛利欄位，且 HB87 有 OM 查詢提示
    shop_act = b_inc["shop_action_df"]
    for forbidden in ("反推單位成本", "估算 GP%", "年化估算 GP", "預估調整資金 (HK$)"):
        assert forbidden not in shop_act.columns
    hb87_rows = shop_act[shop_act["Site Code"] == "HB87"]
    assert not hb87_rows.empty
    assert "(需向OM查詢)" in hb87_rows.iloc[0]["OM 查詢備註"]
    assert not b_inc["om_consult_summary_df"].empty

    # 4) Excel 輸出 7 張工作表（include_raw=True 與 False）
    bio_full = generate_excel_gmroi_safety(b_inc, include_raw=True)
    wb_full = load_workbook(bio_full)
    expected_sheets = [
        "說明與工作表指引",
        "紅燈異常總覽 Top 30",
        "SKU級 GMROI與D001摘要",
        "Buyer與類別彙總",
        "Buyer行動清單",
        "店舖行動清單",
        "SKU×Shop Safety明細",
    ]
    assert wb_full.sheetnames == expected_sheets
    for sname in wb_full.sheetnames:
        assert len(sname) <= 31

    # 說明工作表包含所有工作表用途說明
    guide_text = "\n".join(
        str(cell.value or "")
        for row in wb_full["說明與工作表指引"].iter_rows()
        for cell in row
    )
    for target_name in ("紅燈異常總覽", "SKU級 GMROI與D001摘要", "Buyer與類別彙總", "Buyer行動清單", "店舖行動清單", "SKU×Shop Safety明細"):
        assert target_name in guide_text

    # 店舖行動清單 HB87 列有橙色填滿
    ws_shop = wb_full["店舖行動清單"]
    site_col_idx = [c.value for c in ws_shop[2]].index("Site Code") + 1
    hb87_fill = None
    for r_idx in range(3, ws_shop.max_row + 1):
        if ws_shop.cell(row=r_idx, column=site_col_idx).value == "HB87":
            hb87_fill = ws_shop.cell(row=r_idx, column=site_col_idx).fill.start_color.rgb
            break
    assert hb87_fill is not None and hb87_fill.endswith("FCE4D6")

    bio_noraw = generate_excel_gmroi_safety(b_inc, include_raw=False)
    wb_noraw = load_workbook(bio_noraw)
    assert wb_noraw.sheetnames == expected_sheets
    assert "已略過" in str(wb_noraw["SKU×Shop Safety明細"].cell(row=2, column=1).value)


def test_quick_guide_tables_and_excel_guide_sections():
    dos_df = build_gmroi_dos_reference_df(target_gmroi=2.5, store_dos_share=0.25, store_cap_min_days=4.0)
    assert len(dos_df) == 6
    row_15 = dos_df.loc[np.isclose(dos_df["估算 GP%"], 0.15)].iloc[0]
    assert row_15["全線最高 DOS 上限 (日)"] == pytest.approx(25.8, abs=0.1)
    assert row_15["店舖 Safety 上限 (日)"] == pytest.approx(6.4, abs=0.1)

    guide_df = build_safety_decision_guide_df()
    assert len(guide_df) == 5
    joined_txt = " ".join(guide_df.astype(str).to_numpy().ravel())
    assert "門市" not in joined_txt
    assert "門店" not in joined_txt

    df = pd.DataFrame([_make_row("SKU_G1", "S1")])
    bundle, _ = transform_gmroi_safety(df, data_date=datetime.date(2026, 12, 15))
    wb = load_workbook(generate_excel_gmroi_safety(bundle, include_raw=False))
    guide_text = "\n".join(
        str(cell.value or "")
        for row in wb["說明與工作表指引"].iter_rows()
        for cell in row
    )
    assert "DOS 上限速查表" in guide_text
    assert "如何決定調整 Safety" in guide_text
