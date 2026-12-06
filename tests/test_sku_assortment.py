# -*- coding: utf-8 -*-
"""公司級 SKU 理想數量與保留分析（modes/sku_assortment.py）自動化測試。"""
from __future__ import annotations

import datetime
import importlib
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

from modes import MODE_REGISTRY
import transformer as tr
from modes.sku_assortment import (
    SKU_ASSORTMENT_MODE_NAME,
    _ASSORT_TIER_CORE,
    _ASSORT_TIER_DISCONTINUED,
    _ASSORT_TIER_MUST_CARRY,
    _ASSORT_TIER_NEW,
    _ASSORT_TIER_PL_HIGH_GP,
    _ASSORT_TIER_REGIONAL,
    _ASSORT_TIER_TAIL,
    _ASSORT_TIER_WATCH,
    generate_excel_sku_assortment,
    transform_sku_assortment,
)


def _make_row(
    sku: str,
    site: str,
    *,
    brand: str = "BRAND_A",
    buyer: str = "101 - Alice",
    sst: str = "01 - Local",
    mch1: str = "01 - SKIN CARE",
    mch2: str = "0101 - FACE & NECK",
    mc: str = "0101001 - CREAM",
    status: str = "Active",
    launch: str = "2024-01-01",
    nature: str = "Mix",
    rp: str = "RF",
    unit_cost: float = 50.0,
    shop_qty_llm: float = 10.0,
    shop_qty_lm: float = 10.0,
    shop_qty_cm: float = 10.0,
    blocked_cm: float = 0.0,
    d001_qty_llm: float = 20.0,
    d001_qty_lm: float = 20.0,
    d001_qty_cm: float = 20.0,
    sold_m2: float = 5.0,
    sold_m1: float = 5.0,
    sold_cm: float = 5.0,
    price: float = 100.0,
) -> dict:
    return {
        "Item_Shop": f"{sku} Test Item {site} Shop {site}",
        "SKU": sku,
        "Brand": brand,
        "Buyer": buyer,
        "Adj. SST": sst,
        "Adj. MCH1": mch1,
        "MCH2": mch2,
        "MC": mc,
        "Item Status": status,
        "Launch Date": launch,
        "Site Code": site,
        "Shop Nature": nature,
        "RP Type": rp,
        "Shop Stock Status": "Normal",
        "D001 Stock Qty (LLM)": d001_qty_llm,
        "D001 Stock Qty (LM)": d001_qty_lm,
        "D001 Stock Qty (CM)": d001_qty_cm,
        "D001 Net Stock Qty (CM)": d001_qty_cm,
        "Shop Stock Qty (LLM)": shop_qty_llm,
        "Shop Stock Qty (LM)": shop_qty_lm,
        "Shop Stock Qty (CM)": shop_qty_cm,
        "Shop Blocked Qty (CM)": blocked_cm,
        "Shop Stock Value (LLM)": shop_qty_llm * unit_cost,
        "Shop Stock Value (LM)": shop_qty_lm * unit_cost,
        "Shop Stock Value (CM)": shop_qty_cm * unit_cost,
        "Sold Qty (P90D)": sold_m2 + sold_m1 + sold_cm,
        "Sold Qty (M-2)": sold_m2,
        "Sold Qty (M-1)": sold_m1,
        "Sold Qty (CM - MTD)": sold_cm,
        "Net Sales (M-2)": sold_m2 * price,
        "Net Sales (M-1)": sold_m1 * price,
        "Net Sales (CM - MTD)": sold_cm * price,
    }


def test_registry_and_transformer_reexports():
    assert SKU_ASSORTMENT_MODE_NAME in MODE_REGISTRY
    entry = MODE_REGISTRY[SKU_ASSORTMENT_MODE_NAME]
    mod = importlib.import_module(entry["module"])
    assert callable(getattr(mod, entry["transform"]))
    assert callable(getattr(mod, entry["generate_excel"]))
    assert hasattr(tr, "transform_sku_assortment")
    assert hasattr(tr, "generate_excel_sku_assortment")


def test_unit_cost_d001_no_double_count_and_gmroi_math():
    """D001 倉庫存貨出現在多間店舖列上時，只能計一次（不可乘以店舖數）。"""
    # 1 SKU across 2 shops:
    # Unit cost = 50, price = 100 -> GP/unit = 50 (GP% = 50%)
    # Shop A: qty=10 (val=500), sold=10+10+10=30 -> sales=3000, gp=1500
    # Shop B: qty=10 (val=500), sold=10+10+10=30 -> sales=3000, gp=1500
    # Total Period: sold=60, sales=6000, est_gp=3000
    # Ref date: 2026-11-30 -> MTD=30, M-1(Oct)=31, M-2(Sep)=30 -> D=91 days
    # Annualized GP = 3000 * 365 / 91 = 12032.967...
    # Avg Shop Stock Cost = 500 + 500 = 1000
    # D001 Qty = 20 (repeated on both rows -> must be 20, NOT 40!) -> D001 Cost = 1000
    # Avg Full Stock Cost = 1000 + 1000 = 2000
    # Full GMROI = 12032.967 / 2000 = 6.02; Shop GMROI = 12032.967 / 1000 = 12.03
    df = pd.DataFrame([
        _make_row("SKU001", "S01", unit_cost=50, shop_qty_llm=10, shop_qty_lm=10, shop_qty_cm=10,
                  d001_qty_llm=20, d001_qty_lm=20, d001_qty_cm=20, sold_m2=10, sold_m1=10, sold_cm=10, price=100),
        _make_row("SKU001", "S02", unit_cost=50, shop_qty_llm=10, shop_qty_lm=10, shop_qty_cm=10,
                  d001_qty_llm=20, d001_qty_lm=20, d001_qty_cm=20, sold_m2=10, sold_m1=10, sold_cm=10, price=100),
    ])
    res, warns = transform_sku_assortment(df, data_date=datetime.date(2026, 11, 30))
    assert warns == []
    sku_row = res["sku_df"].iloc[0]
    assert sku_row["反推單位成本"] == pytest.approx(50.0, abs=0.01)
    assert sku_row["估算 GP%"] == pytest.approx(0.50, abs=0.001)
    assert sku_row["平均店舖庫存成本"] == pytest.approx(1000.0, abs=0.01)
    assert sku_row["平均D001庫存成本"] == pytest.approx(1000.0, abs=0.01)
    assert sku_row["平均全線庫存成本 (含D001)"] == pytest.approx(2000.0, abs=0.01)
    expected_ann_gp = 3000.0 * 365.0 / 91.0
    assert sku_row["全線估算 GMROI (含D001)"] == pytest.approx(expected_ann_gp / 2000.0, abs=0.02)
    assert sku_row["店舖估算 GMROI (對照)"] == pytest.approx(expected_ann_gp / 1000.0, abs=0.02)


def test_blocked_qty_preserves_unit_cost_and_fallback_to_lm():
    """Blocked Qty 扣減不影響單位成本；當月 0 庫存自動退回 LM 反推成本。"""
    df = pd.DataFrame([
        # SKU_BLK: CM qty=10, blocked=4 -> net CM qty=6, net CM val=300 -> unit cost still 50
        _make_row("SKU_BLK", "S01", unit_cost=50, shop_qty_cm=10, blocked_cm=4, d001_qty_cm=0),
        # SKU_LM: CM qty=0 (OOS), LM qty=8 (val=640) -> unit cost falls back to 80
        _make_row("SKU_LM", "S01", unit_cost=80, shop_qty_llm=8, shop_qty_lm=8, shop_qty_cm=0, d001_qty_cm=0),
    ])
    res, _ = transform_sku_assortment(df, data_date=datetime.date(2026, 11, 24))
    by_sku = res["sku_df"].set_index("SKU")
    assert by_sku.loc["SKU_BLK", "反推單位成本"] == pytest.approx(50.0, abs=0.01)
    assert by_sku.loc["SKU_BLK", "現有店舖庫存件數 (CM)"] == 6
    assert by_sku.loc["SKU_LM", "反推單位成本"] == pytest.approx(80.0, abs=0.01)


def test_tiers_private_label_new_sku_must_carry_and_cate_mch2_tie_out():
    """驗證八類保留分級、Private Label 保護、新品保護、Must Carry，以及 MCH2 合計＝Cate 合計＝全公司總計。"""
    ref = datetime.date(2026, 11, 24)
    rows = [
        # MCH2 A: Core SKU (high sales, good GMROI)
        _make_row("CORE_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  sold_m2=100, sold_m1=100, sold_cm=80, price=200, unit_cost=100, shop_qty_cm=20, d001_qty_cm=10),
        # MCH2 A: Private Label SKU (modest sales, lower GMROI but PL protected -> 高毛利／PL策略保護)
        _make_row("PL_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="03 - Private Label",
                  sold_m2=8, sold_m1=8, sold_cm=6, price=150, unit_cost=45, shop_qty_cm=30, d001_qty_cm=20),
        # MCH2 A: Regional Tourist-only SKU (not core, 100% Tourist sales, 2 selling shops)
        _make_row("REG_1", "T01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  nature="Tourist", sold_m2=6, sold_m1=6, sold_cm=4, price=100, unit_cost=65, shop_qty_cm=20, d001_qty_cm=10),
        _make_row("REG_1", "T02", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  nature="Tourist", sold_m2=6, sold_m1=6, sold_cm=4, price=100, unit_cost=65, shop_qty_cm=20, d001_qty_cm=10),
        # MCH2 A: New SKU launched 30 days ago (0 sales, protected)
        _make_row("NEW_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  launch="2026-10-25", sold_m2=0, sold_m1=0, sold_cm=0, shop_qty_cm=5, d001_qty_cm=10),
        # MCH2 A: Must Carry SKU (low sales, forced keep)
        _make_row("MC_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  sold_m2=0, sold_m1=0, sold_cm=1, price=80, unit_cost=50, shop_qty_cm=10, d001_qty_cm=5),
        # MCH2 A: Mature 0-sales tail SKU
        _make_row("TAIL_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  sold_m2=0, sold_m1=0, sold_cm=0, shop_qty_cm=15, d001_qty_cm=10),
        # MCH2 A: Discontinued SKU
        _make_row("DISC_1", "S01", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK", sst="01 - Local",
                  status="Discontinued", sold_m2=1, sold_m1=0, sold_cm=0, shop_qty_cm=5, d001_qty_cm=0),
        # MCH2 B under same Cate (01 - SKIN CARE)
        _make_row("CORE_2", "S01", mch1="01 - SKIN CARE", mch2="0102 - MASK", sst="03 - Private Label",
                  sold_m2=80, sold_m1=80, sold_cm=60, price=120, unit_cost=36, shop_qty_cm=15, d001_qty_cm=10),
        _make_row("TAIL_2", "S01", mch1="01 - SKIN CARE", mch2="0102 - MASK", sst="01 - Local",
                  sold_m2=0, sold_m1=0, sold_cm=0, shop_qty_cm=12, d001_qty_cm=0),
        # Cate 2 (02 - MAKE UP)
        _make_row("MK_1", "S01", mch1="02 - MAKE UP", mch2="0201 - LIP", sst="02 - Exclusive",
                  sold_m2=50, sold_m1=50, sold_cm=40, price=150, unit_cost=60, shop_qty_cm=10, d001_qty_cm=5),
    ]
    df = pd.DataFrame(rows)
    res, _ = transform_sku_assortment(
        df,
        data_date=ref,
        new_sku_days=90,
        new_sku_buffer_pct=0.12,
        protect_private_label=True,
        must_carry_skus={"MC_1"},
    )
    by_sku = res["sku_df"].set_index("SKU")
    assert by_sku.loc["CORE_1", "保留分級"] == _ASSORT_TIER_CORE
    assert by_sku.loc["PL_1", "保留分級"] == _ASSORT_TIER_PL_HIGH_GP
    assert by_sku.loc["REG_1", "保留分級"] == _ASSORT_TIER_REGIONAL
    assert by_sku.loc["NEW_1", "保留分級"] == _ASSORT_TIER_NEW
    assert by_sku.loc["MC_1", "保留分級"] == _ASSORT_TIER_MUST_CARRY
    assert by_sku.loc["TAIL_1", "保留分級"] == _ASSORT_TIER_TAIL
    assert by_sku.loc["DISC_1", "保留分級"] == _ASSORT_TIER_DISCONTINUED

    # 驗證 Private Label GP% 高於非 Private Label
    st_dict = res["stats"]
    assert st_dict["pl_gp_pct"] > st_dict["non_pl_gp_pct"]

    # 驗證 MCH2 合計 === Cate 合計 === 全公司總計（完全對齊）
    mch2_df = res["mch2_df"]
    cate_df = res["cate_df"]
    mch2_non_tot = mch2_df[mch2_df["Adj. MCH1"] != "總計"]
    cate_non_tot = cate_df[cate_df["Adj. MCH1"] != "總計"]

    for col in ("現有活躍 SKU 數", "建議理想 SKU 下限", "建議理想 SKU 上限"):
        assert int(mch2_non_tot[col].sum()) == int(cate_non_tot[col].sum())
        assert int(cate_df.iloc[-1][col]) == int(mch2_df.iloc[-1][col])

    # 驗證各 Cate 的理想 SKU 數等於其下屬 MCH2 加總
    for _, cr in cate_non_tot.iterrows():
        sub = mch2_non_tot[mch2_non_tot["Adj. MCH1"] == cr["Adj. MCH1"]]
        assert int(cr["建議理想 SKU 下限"]) == int(sub["建議理想 SKU 下限"].sum())
        assert int(cr["建議理想 SKU 上限"]) == int(sub["建議理想 SKU 上限"].sum())


def test_custom_new_sku_days_and_missing_value_graceful():
    """自訂新品保護天數生效；缺少 Shop Stock Value 時優雅降級並列 warning，不中斷。"""
    ref = datetime.date(2026, 11, 24)
    df = pd.DataFrame([
        _make_row("SKU_45D", "S01", launch="2026-10-10", sold_m2=0, sold_m1=0, sold_cm=0),
    ])
    # 90 天保護 → 新品保護；30 天保護 → 長尾精簡候選
    res90, _ = transform_sku_assortment(df, data_date=ref, new_sku_days=90)
    assert res90["sku_df"].iloc[0]["保留分級"] == _ASSORT_TIER_NEW
    res30, _ = transform_sku_assortment(df, data_date=ref, new_sku_days=30)
    assert res30["sku_df"].iloc[0]["保留分級"] == _ASSORT_TIER_TAIL

    # 刪掉全部 Stock Value 欄
    df_no_val = df.drop(columns=["Shop Stock Value (LLM)", "Shop Stock Value (LM)", "Shop Stock Value (CM)"])
    res_nv, warns_nv = transform_sku_assortment(df_no_val, data_date=ref)
    assert any("Shop Stock Value" in w for w in warns_nv)
    assert res_nv["stats"]["has_gp_data"] is False
    assert pd.isna(res_nv["sku_df"].iloc[0]["全線估算 GMROI (含D001)"])


def test_excel_workbook_structure_and_pl_highlight():
    """匯出 Excel 必含 6 張工作表（依 Adj. SST → Cate → MCH2 優先序），並為 Private Label 著橙色底。"""
    df = pd.DataFrame([
        _make_row("PL_SKU", "S01", sst="03 - Private Label", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  sold_m2=40, sold_m1=40, sold_cm=30, price=150, unit_cost=45),
        _make_row("LOC_SKU", "S01", sst="01 - Local", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  sold_m2=20, sold_m1=20, sold_cm=15, price=100, unit_cost=60),
    ])
    res, _ = transform_sku_assortment(df, data_date=datetime.date(2026, 11, 24))
    buf = generate_excel_sku_assortment(res)
    wb = openpyxl.load_workbook(buf)

    assert wb.sheetnames == [
        "說明",
        "GMROI 說明與範例",
        "Shop Nature 總覽",
        "Shop Nature × MCH2",
        "區域／Nature限定 SKU",
        "Adj. SST 分析",
        "Cate 理想數量 (Adj. MCH1)",
        "MCH 理想數量 (MCH2)",
        "MCH × Adj. SST 交叉",
        "SKU 保留建議明細",
    ]
    # 確認「Adj. SST 分析」中有標記 Private Label 橙底 (#FFC000)
    ws_sst = wb["Adj. SST 分析"]
    pl_orange_found = False
    for row in ws_sst.iter_rows():
        for cell in row:
            if cell.value and "Private Label" in str(cell.value) and not str(cell.value).startswith("非 "):
                if cell.fill and cell.fill.start_color and str(cell.fill.start_color.rgb).endswith("FFC000"):
                    pl_orange_found = True
    assert pl_orange_found

    # 確認 SKU 明細保留 MC 欄作為參考，且無重複 SKU
    ws_sku = wb["SKU 保留建議明細"]
    headers = [c.value for c in ws_sku[2]]
    assert "MC" in headers
    assert "全線估算 GMROI (含D001)" in headers
    assert "店舖估算 GMROI (對照)" in headers


def test_real_sample_file_end_to_end():
    """使用工作區實際 I14 樣本檔驗證單位成本與 GMROI 推算無誤。"""
    sample_path = Path("By SKUxShop_110940603001_Blocked SKU_24Nov2026.xlsx")
    if not sample_path.exists():
        pytest.skip("樣本 Excel 不存在")
    df = pd.read_excel(sample_path)
    res, warns = transform_sku_assortment(df, data_date=datetime.date(2026, 11, 24))
    assert warns == []
    assert len(res["sku_df"]) == 1
    row = res["sku_df"].iloc[0]
    assert row["SKU"] == "110940603001"
    assert row["反推單位成本"] == pytest.approx(147.95, abs=0.01)
    assert row["估算 GP%"] == pytest.approx(0.4147, abs=0.01)
    assert row["全線估算 GMROI (含D001)"] == pytest.approx(1.06, abs=0.05)
    buf = generate_excel_sku_assortment(res)
    assert len(buf.getvalue()) > 5000


def test_shop_nature_tables_misallocated_stock_and_mch_batch_invariance():
    """驗證 Shop Nature 總覽、Nature × MCH2、區域限定錯配庫存，以及按 MCH 分批上傳與全表結果一致。"""
    ref = datetime.date(2026, 11, 24)
    rows = [
        # Tourist-heavy SKU sitting on Non Tourist stock (misallocated stock = 10 * 50 = 500)
        _make_row("T_ONLY", "T01", nature="Tourist", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  unit_cost=50, shop_qty_cm=20, sold_m2=30, sold_m1=30, sold_cm=20, price=120),
        _make_row("T_ONLY", "NT01", nature="Non Tourist", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  unit_cost=50, shop_qty_cm=10, sold_m2=0, sold_m1=0, sold_cm=0, price=120),
        # Balanced SKU across Tourist and Non Tourist
        _make_row("BAL_1", "T01", nature="Tourist", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  unit_cost=40, shop_qty_cm=15, sold_m2=20, sold_m1=20, sold_cm=15, price=100),
        _make_row("BAL_1", "NT01", nature="Non Tourist", mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK",
                  unit_cost=40, shop_qty_cm=15, sold_m2=20, sold_m1=20, sold_cm=15, price=100),
        # Another unrelated MCH2 (should NOT affect 0101 - FACE & NECK results)
        _make_row("OTHER_MCH", "T01", nature="Tourist", mch1="02 - MAKE UP", mch2="0204 - LIP",
                  unit_cost=30, shop_qty_cm=10, sold_m2=50, sold_m1=50, sold_cm=40, price=90),
    ]
    df_all = pd.DataFrame(rows)
    df_mch1_only = df_all[df_all["MCH2"] == "0101 - FACE & NECK"].copy()

    res_all, _ = transform_sku_assortment(df_all, data_date=ref)
    res_batch, _ = transform_sku_assortment(df_mch1_only, data_date=ref)

    # 1) 區域／Nature限定表必含 T_ONLY，且「其他 Nature 現有庫存成本 (CM)」精準為 500
    reg = res_all["regional_sku_df"].set_index("SKU")
    assert "T_ONLY" in reg.index
    assert reg.loc["T_ONLY", "主力 Shop Nature"] == "Tourist"
    assert reg.loc["T_ONLY", "其他 Nature 現有貨店數"] == 1
    assert reg.loc["T_ONLY", "其他 Nature 現有庫存成本 (CM)"] == pytest.approx(500.0, abs=0.01)

    # 2) Shop Nature 總覽順序必為 Tourist 在 Non Tourist 之前
    nat_names = list(res_all["nature_summary_df"]["Shop Nature"])
    assert nat_names.index("Tourist") < nat_names.index("Non Tourist")

    # 3) 分批只上傳 0101 - FACE & NECK 時，該 MCH2 的理想區間與 Shop Nature × MCH2 數值與全表完全一致
    mch_all = res_all["mch2_df"].set_index("MCH2").loc["0101 - FACE & NECK"]
    mch_bat = res_batch["mch2_df"].set_index("MCH2").loc["0101 - FACE & NECK"]
    assert int(mch_all["建議理想 SKU 下限"]) == int(mch_bat["建議理想 SKU 下限"])
    assert int(mch_all["建議理想 SKU 上限"]) == int(mch_bat["建議理想 SKU 上限"])
    nm_all = res_all["nature_mch2_df"]
    nm_bat = res_batch["nature_mch2_df"]
    nm_all_sub = nm_all[nm_all["MCH2"] == "0101 - FACE & NECK"].reset_index(drop=True)
    assert list(nm_all_sub["該區建議理想 SKU 數"]) == list(nm_bat["該區建議理想 SKU 數"])

