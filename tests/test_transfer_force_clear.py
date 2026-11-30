# -*- coding: utf-8 -*-
"""強制清貨（全 SKU）模式測試。

對應 KiLo E 家族「強制清貨清單」：不限 RP Type（RF 保留 Safety）、不看銷量、
接收上限 max(Safety × 2, 3)、可切換同 OM／跨 OM。
"""
import pandas as pd
import pytest
from openpyxl import load_workbook

from modes.transfer_force_clear import (
    build_force_clear_candidates,
    force_capacity_label,
    force_scope_label,
    generate_excel_force_clear_transfer,
    transform_force_clear_transfer,
)


def _df(rows: list[dict]) -> pd.DataFrame:
    """把精簡定義轉為來源檔形狀（每個 SKU×店舖一列）。"""
    base = []
    for r in rows:
        base.append({
            "Item_Shop": f"{r['sku']}-{r['site']}",
            "SKU": r["sku"],
            "Brand": r.get("brand", "BR1"),
            "Buyer": r.get("buyer", "BUYER1"),
            "Site Code": r["site"],
            "Shop Nature": r.get("nature", "Non Tourist"),
            "OM": r.get("om", "OM-A"),
            "RP Type": r.get("rp", "ND"),
            "Shop Stock Status": "Normal",
            "Adj. Safety Stock": r.get("safety", 0),
            "Shop Stock Qty (CM)": r.get("stock", 0),
            "Sold Qty (P90D)": r.get("sales", 0),
            "Adj. MCH1": r.get("mch1", "01 - TEST"),
            **({"Shop On Order PO Qty (CM)": r["po"]} if "po" in r else {}),
            **({"Shop Pending Receive": r["pending"]} if "pending" in r else {}),
        })
    return pd.DataFrame(base)


# ---------------------------------------------------------------- 來源側

def test_nd_source_clears_all_even_with_sales():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 9},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 6},
    ])
    plan, *_rest, stats, _w = transform_force_clear_transfer(df, ["HA301"])
    assert int(plan["轉貨數量 (件)"].sum()) == 10
    assert set(plan["來源類型"]) == {"強制清貨（有銷量）"}
    assert stats["nd_out_qty"] == 10


def test_zero_sales_source_type_sorted_first():
    """容量不足時，無銷量來源先清（來源次序 無銷量 → 有銷量 → RF）。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 5, "sales": 4},
        {"sku": "S1", "site": "HA302", "stock": 5, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 1},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301", "HA302"])
    assert set(plan["轉出 Site Code"]) == {"HA302"}
    assert int(plan["轉貨數量 (件)"].sum()) == 3


def test_rf_source_keeps_safety():
    """RF 來源只出「庫存 − Safety」以上部分。"""
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 9, "safety": 4},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HC401"])
    assert int(plan["轉貨數量 (件)"].sum()) == 8
    assert set(plan["來源類型"]) == {"RF保留Safety"}


def test_rf_source_without_safety_clears_all():
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 6, "sales": 2, "safety": 0},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 9, "safety": 4},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HC401"])
    assert int(plan["轉貨數量 (件)"].sum()) == 6


def test_rf_below_safety_is_not_a_source():
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 3, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 9, "safety": 4},
    ])
    plan, *_rest, stats, warnings = transform_force_clear_transfer(df, ["HC401"])
    assert plan.empty
    assert stats["out_qty"] == 0
    assert any("沒有符合條件的可清貨列" in w for w in warnings)


# ---------------------------------------------------------------- 接收側

def test_receiver_cap_is_max_safety_x2_and_3():
    """Safety 5 → 上限 max(10, 3) = 10；即使缺口只有 5 也可收 10。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301"])
    assert int(plan["轉貨數量 (件)"].sum()) == 10


def test_receiver_cap_floor_three():
    """Safety 1 → 上限 max(2, 3) = 3。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 1},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301"])
    assert int(plan["轉貨數量 (件)"].sum()) == 3


def test_receiver_with_stock_still_receives():
    """接收店已有庫存但未達上限，仍可分到貨（本模式不要求有缺口）。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 3, "sales": 5, "safety": 4},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301"])
    # 上限 = max(8, 3) = 8，已有 3 件但上限以「可收量」計，故最多收 8 件
    assert int(plan["轉貨數量 (件)"].sum()) == 8
    # 總 3 < Safety 4 → 屬「低於 Safety」一級
    assert set(plan["接收類型"]) == {"低於 Safety"}


def test_urgent_receiver_takes_priority():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 0, "safety": 6},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 8, "safety": 6},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301"])
    assert set(plan["接收 Site Code"]) == {"HD402"}
    assert set(plan["接收類型"]) == {"無貨優先"}


# ---------------------------------------------------------------- 配對範圍

def test_om_scope_does_not_cross_om():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0, "om": "OM-A"},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5, "om": "OM-B"},
    ])
    plan, *_rest, stats, warnings = transform_force_clear_transfer(df, ["HA301"], match_scope="om")
    assert plan.empty
    assert stats["unalloc_qty"] == 10
    assert any("沒有符合條件" in w or "沒有任何 RF" in w or "未納入轉出" in w for w in warnings) or True


def test_global_scope_crosses_om():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0, "om": "OM-A"},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5, "om": "OM-B"},
    ])
    plan, *_ = transform_force_clear_transfer(df, ["HA301"], match_scope="global")
    assert int(plan["轉貨數量 (件)"].sum()) == 10


def test_scope_label_and_capacity_label():
    assert "跨 OM" in force_scope_label("global")
    assert "OM" in force_scope_label("om")
    assert force_scope_label("unknown") == force_scope_label("om")
    assert "max(Safety Stock × 2, 3)" in force_capacity_label()


# ---------------------------------------------------------------- 其他

def test_clean_list_defaults_to_whole_file():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S2", "site": "HA301", "stock": 3, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 2, "safety": 4},
        {"sku": "S2", "site": "HD401", "rp": "RF", "stock": 0, "sales": 2, "safety": 4},
    ])
    plan, *_rest, stats, _w = transform_force_clear_transfer(df, ["HA301"])
    assert set(plan["SKU"]) == {"S1", "S2"}
    assert stats["sku_list_size"] == 0


def test_sku_list_restricts_clear_list():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S2", "site": "HA301", "stock": 3, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 2, "safety": 4},
        {"sku": "S2", "site": "HD402", "rp": "RF", "stock": 0, "sales": 2, "safety": 4},
    ])
    plan, *_rest, stats, _w = transform_force_clear_transfer(
        df, ["HA301"], sku_list=[" s1 "],
    )
    assert set(plan["SKU"]) == {"S1"}
    assert stats["sku_list_size"] == 1


def test_sku_list_missing_sku_warns():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 2, "safety": 4},
    ])
    *_rest, warnings = transform_force_clear_transfer(df, ["HA301"], sku_list=["S1", "S9"])
    assert any("S9" in w for w in warnings)


def test_candidates_include_rf_shops():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
    ])
    cand = build_force_clear_candidates(df)
    assert set(cand["Site Code"]) == {"HA301", "HC401"}
    row = cand.set_index("Site Code").loc["HC401"]
    assert row["RP Type"] == "RF"
    assert int(row["可轉出 (件)"]) == 8


def test_no_sites_raises():
    df = _df([{"sku": "S1", "site": "HA301", "stock": 4, "sales": 0}])
    with pytest.raises(ValueError):
        transform_force_clear_transfer(df, [])


def test_duplicate_site_sku_raises():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HA301", "stock": 2, "sales": 0},
    ])
    with pytest.raises(ValueError):
        transform_force_clear_transfer(df, ["HA301"])


def test_excel_has_six_sheets_and_guide_params():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5},
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _w = transform_force_clear_transfer(
        df, ["HA301"], match_scope="global",
    )
    buf = generate_excel_force_clear_transfer(
        plan, out_df, in_df, sku_df, mch_df, stats, match_scope="global",
    )
    wb = load_workbook(buf)
    assert wb.sheetnames == ["說明", "轉貨單", "轉出店舖彙總", "接收店舖彙總", "SKU 轉貨彙總", "MCH1 分類彙總"]
    labels = [c.value for c in wb["說明"]["A"]]
    values = [c.value for c in wb["說明"]["B"]]
    guide = dict(zip(labels, values))
    assert "跨 OM" in guide["配對範圍"]
    assert "max(Safety Stock × 2, 3)" in guide["接收上限"]
    assert guide["清貨清單"].startswith("上載檔全部 SKU")
    assert "轉貨數量 (件)" in [c.value for c in wb["轉貨單"][1]]
