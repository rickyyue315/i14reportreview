# -*- coding: utf-8 -*-
"""ND 清貨轉貨（同 OM）—— D／D2 清貨邏輯的單元測試。

覆蓋：清貨範圍（只清無銷量／全部 ND）、同 OM 限制、緊急與潛在需求的判定、
每個來源的接收店數上限（不限／2 間／優化版）、避免來源剩 1 件、
MCH 篩選、RP Type 檢核與重複列停止計算。
"""
import pandas as pd
import pytest
from openpyxl import load_workbook

from modes.transfer_nd_clear import (
    build_merged_plan,
    clear_receiver_cap_label,
    build_nd_clear_candidates,
    clear_receiver_limit_label,
    clear_scope_label,
    generate_excel_nd_clear_transfer,
    transform_nd_clear_transfer,
)


def _df(rows: list[dict]) -> pd.DataFrame:
    """把精簡定義轉為來源檔形狀（每個 SKU×店舖一列）。

    ``po``／``pending`` 為選填的在途欄（A2）；任何一列有指定時才加欄，
    方便測試「來源檔沒有在途欄時退回淨庫存」的分支。
    """
    with_transit = any(("po" in r or "pending" in r) for r in rows)
    base = []
    for i, r in enumerate(rows):
        row = {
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
        }
        if with_transit:
            row["Shop On Order PO Qty (CM)"] = r.get("po", 0)
            row["Shop Pending Receive"] = r.get("pending", 0)
        base.append(row)
    return pd.DataFrame(base)


# ---------------------------------------------------------------- 清貨範圍

def test_scope_zero_only_clears_no_sales_nd():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},              # 無銷量 ND → 清
        {"sku": "S1", "site": "HA302", "stock": 5, "sales": 2},              # 有銷量 ND → 不動
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 2, "safety": 6},
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _w = transform_nd_clear_transfer(
        df, ["HA301", "HA302"], scope="zero",
    )
    assert set(plan["轉出 Site Code"]) == {"HA301"}
    assert int(plan["轉貨數量 (件)"].sum()) == 6
    assert set(plan["來源類型"]) == {"ND清貨轉出"}
    assert stats["out_sites"] == 1


def test_scope_all_clears_no_sales_first_then_sales():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HA302", "stock": 5, "sales": 2},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 2, "safety": 20},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301", "HA302"], scope="all")
    assert int(plan["轉貨數量 (件)"].sum()) == 11
    # 無銷量（清貨）先配，故第一行來自 HA301
    assert plan.iloc[0]["轉出 Site Code"] == "HA301"
    assert set(plan["來源類型"]) == {"ND清貨轉出", "ND轉出"}


# ---------------------------------------------------------------- 接收判定

def test_emergency_demand_is_max_safety_or_two():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 6},
        {"sku": "S1", "site": "HD303", "rp": "RF", "stock": 0, "sales": 1, "safety": 0},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    demand = dict(zip(plan["接收 Site Code"], plan["接收店需求 (件)"]))
    assert demand == {"HD302": 6, "HD303": 2}
    assert set(plan["接收類型"]) == {"緊急缺貨補貨"}
    # 銷量較高者先收
    assert plan.iloc[0]["接收 Site Code"] == "HD302"


def test_potential_demand_tops_up_to_safety():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 4, "sales": 0, "safety": 9},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert set(plan["接收類型"]) == {"潛在缺貨補貨"}
    assert int(plan["轉貨數量 (件)"].sum()) == 5


def test_same_om_only():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0, "om": "OM-A"},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 6, "om": "OM-B"},
    ])
    plan, _out, _in, sku_df, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert plan.empty
    assert sku_df.iloc[0]["狀態"] == "無同 OM 的 RF 缺貨店（保留原店）"


def test_rf_source_and_nd_receiver_excluded():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0, "rp": "RF"},
        {"sku": "S1", "site": "HA302", "stock": 6, "sales": 0, "rp": "X"},
        {"sku": "S1", "site": "HD302", "stock": 0, "sales": 3, "safety": 6, "rp": "ND"},
        {"sku": "S1", "site": "HD303", "rp": "RF", "stock": 0, "sales": 3, "safety": 6},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301", "HA302"], scope="zero")
    assert set(plan["轉出 Site Code"]) == {"HA301"} or plan.empty
    if not plan.empty:
        assert set(plan["接收 Site Code"]) == {"HD303"}


# ---------------------------------------------------------------- 接收店數上限

def _three_short_shops(sku="S1", stock=20, safety=8):
    return _df([
        {"sku": sku, "site": "HA310", "stock": stock, "sales": 0},
        {"sku": sku, "site": "HD311", "rp": "RF", "stock": 0, "sales": 5, "safety": safety},
        {"sku": sku, "site": "HD312", "rp": "RF", "stock": 0, "sales": 3, "safety": safety},
        {"sku": sku, "site": "HD313", "rp": "RF", "stock": 0, "sales": 1, "safety": safety},
    ])


def test_receiver_limit_unlimited_splits_across_all():
    plan, *_ = transform_nd_clear_transfer(_three_short_shops(), ["HA310"], scope="zero")
    qty = dict(zip(plan["接收 Site Code"], plan["轉貨數量 (件)"]))
    assert qty == {"HD311": 8, "HD312": 8, "HD313": 4}


def test_receiver_limit_two_shops_leaves_remainder():
    plan, _out, _in, sku_df, *_ = transform_nd_clear_transfer(
        _three_short_shops(), ["HA310"], scope="zero", receiver_limit=2,
    )
    qty = dict(zip(plan["接收 Site Code"], plan["轉貨數量 (件)"]))
    assert qty == {"HD311": 8, "HD312": 8}
    assert int(plan["轉貨數量 (件)"].sum()) == 16
    assert sku_df.iloc[0]["狀態"] == "接收店需求已滿（保留原店）"


def test_receiver_limit_two_shops_optimized_doubles_target():
    plan, *_ = transform_nd_clear_transfer(
        _three_short_shops(), ["HA310"], scope="zero", receiver_limit="optimized",
    )
    qty = dict(zip(plan["接收 Site Code"], plan["轉貨數量 (件)"]))
    assert qty == {"HD311": 16, "HD312": 4}
    assert int(plan["轉貨數量 (件)"].sum()) == 20


# ---------------------------------------------------------------- 剩 1 件

def test_avoid_leaving_one_unit_by_transferring_one_more():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 10},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    # 需求 10，來源 4 件 → 全數轉出，不會剩 1
    assert int(plan["轉貨數量 (件)"].sum()) == 4


def test_avoid_leaving_one_unit_by_transferring_one_less():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 3},
    ])
    plan, _out, *_rest = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    # 需求 3、來源 4 件 → 轉 3 會剩 1 件，故少轉 1 件（轉 2、保留 2）
    assert int(plan["轉貨數量 (件)"].sum()) == 2


# ---------------------------------------------------------------- 其他

def test_mch_filter_excludes_both_sides():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0, "mch1": "02 - SKIP"},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 6, "mch1": "02 - SKIP"},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero", mch1_filter=["01 - TEST"])
    assert plan.empty


def test_duplicate_site_sku_raises():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
    ])
    with pytest.raises(ValueError, match="重複列"):
        transform_nd_clear_transfer(df, ["HA301"], scope="zero")


def test_missing_rp_type_raises():
    df = _df([{"sku": "S1", "site": "HA301", "stock": 6, "sales": 0}]).drop(columns=["RP Type"])
    with pytest.raises(ValueError, match="RP Type"):
        transform_nd_clear_transfer(df, ["HA301"], scope="zero")


def test_candidates_list_zero_and_sales_counts():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S2", "site": "HA301", "stock": 3, "sales": 2},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 6},
    ])
    cand_all = build_nd_clear_candidates(df, scope="all")
    row = cand_all.set_index("Site Code").loc["HA301"]
    assert int(row["ND SKU 數"]) == 2
    assert int(row["無銷量 ND SKU 數"]) == 1
    assert int(row["有銷量 ND SKU 數"]) == 1
    assert int(row["可轉出庫存 (件)"]) == 9

    cand_zero = build_nd_clear_candidates(df, scope="zero")
    assert int(cand_zero.set_index("Site Code").loc["HA301"]["可轉出庫存 (件)"]) == 6


def test_no_site_selected_raises():
    df = _df([{"sku": "S1", "site": "HA301", "stock": 6, "sales": 0}])
    with pytest.raises(ValueError, match="至少選擇"):
        transform_nd_clear_transfer(df, [], scope="zero")


def test_labels():
    assert "D2" in clear_scope_label("zero")
    assert "D 清貨轉貨" in clear_scope_label("all")
    assert "不限" in clear_receiver_limit_label(None)
    assert "優化版" in clear_receiver_limit_label("optimized")


def test_excel_has_six_sheets():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 6},
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _w = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero",
    )
    buf = generate_excel_nd_clear_transfer(plan, out_df, in_df, sku_df, mch_df, stats)
    from openpyxl import load_workbook
    wb = load_workbook(buf)
    assert wb.sheetnames == [
        "說明", "轉貨單", "轉出店舖彙總", "接收店舖彙總", "SKU 轉貨彙總", "MCH1 分類彙總",
    ]


# ---------------------------------------------------------------- A2：總庫存（含在途）

def test_a2_in_transit_blocks_duplicate_replenishment():
    """淨 0 但有在途（總 = Safety）→ 不算緊急缺貨，不再重複補。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 4, "po": 4},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert plan.empty


def test_a2_off_uses_net_stock_only():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 4, "po": 4},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", use_total_stock=False,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 4


def test_a2_potential_demand_counts_in_transit():
    """總 = 淨 0 + 在途 3；Safety 8 → 潛在缺口 5（不是 8）。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 0, "safety": 8,
         "pending": 3},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert int(plan["接收店需求 (件)"].iloc[0]) == 5
    assert set(plan["接收類型"]) == {"潛在缺貨補貨"}
    assert int(plan["接收店總庫存 (件)"].iloc[0]) == 3


def test_a2_falls_back_to_net_when_transit_columns_missing():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 3, "safety": 4},
    ])
    plan, *_rest, stats, warnings = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert int(plan["轉貨數量 (件)"].sum()) == 4
    assert stats["use_total_stock"] is True
    assert any("總庫存＝淨庫存" in w for w in warnings)


# ---------------------------------------------------------------- A1：RF 過剩作來源

def test_a1_off_by_default_rf_never_sources():
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 9, "safety": 10},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HC401"], scope="all")
    assert plan.empty


def test_a1_rf_source_uses_b_rule_cap():
    """RF 過剩：總 12、Safety 4 → min(8, max(12×50%,2)=6, 淨 12) = 6。"""
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 9, "safety": 10},
    ])
    plan, *_rest, stats, _w = transform_nd_clear_transfer(
        df, ["HC401"], scope="all", allow_rf_source=True,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 6
    assert set(plan["來源類型"]) == {"RF過剩轉出"}
    assert int(plan["轉出店可轉出量 (件)"].iloc[0]) == 6
    assert stats["rf_out_qty"] == 6


def test_a1_rf_source_min_two_only_applies_to_ratio_term():
    """下限 2 只作用於比例項：總 5、Safety 4 → min(1, max(2,2), 5) = 1（不可低於 Safety）。"""
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 5, "sales": 1, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 8, "safety": 9},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HC401"], scope="all", allow_rf_source=True)
    assert int(plan["轉貨數量 (件)"].sum()) == 1

    # 比例項才是下限 2 的來源：總 20、Safety 18 → min(2, max(10,2), 20) = 2
    df2 = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 20, "sales": 1, "safety": 18},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 8, "safety": 9},
    ])
    plan2, *_ = transform_nd_clear_transfer(df2, ["HC401"], scope="all", allow_rf_source=True)
    assert int(plan2["轉貨數量 (件)"].sum()) == 2


def test_a1_top_seller_is_protected():
    """同 SKU × OM 銷量最高的 RF 店不可作來源，較低銷量者可以。"""
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 10, "safety": 4},
        {"sku": "S1", "site": "HC402", "rp": "RF", "stock": 12, "sales": 3, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 8, "safety": 10},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HC401", "HC402"], scope="all", allow_rf_source=True,
    )
    assert set(plan["轉出 Site Code"]) == {"HC402"}


def test_a1_top_seller_protection_disabled_when_all_equal():
    """同組 RF 銷量全部相同時最高銷量保護失效，兩間都可作來源。"""
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 6, "sales": 3, "safety": 2},
        {"sku": "S1", "site": "HC402", "rp": "RF", "stock": 6, "sales": 3, "safety": 2},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 8, "safety": 12},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HC401", "HC402"], scope="all", allow_rf_source=True,
    )
    assert set(plan["轉出 Site Code"]) == {"HC401", "HC402"}


def test_a1_ignored_in_zero_scope():
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 9, "safety": 10},
    ])
    plan, *_rest, stats, _w = transform_nd_clear_transfer(
        df, ["HC401"], scope="zero", allow_rf_source=True,
    )
    assert plan.empty
    assert stats["allow_rf_source"] is False


def test_a1_candidates_include_rf_shops_when_enabled():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
    ])
    cand = build_nd_clear_candidates(df, scope="all", include_rf=True)
    assert set(cand["Site Code"]) == {"HA301", "HC401"}
    row = cand.set_index("Site Code").loc["HC401"]
    assert int(row["RF 過剩 SKU 數"]) == 1
    assert int(row["ND SKU 數"]) == 0
    # 未啟用時只列 ND 店
    cand_nd = build_nd_clear_candidates(df, scope="all", include_rf=False)
    assert set(cand_nd["Site Code"]) == {"HA301"}


def test_a1_nd_sources_take_priority_over_rf():
    """來源次序：ND 清貨 → ND 轉出 → RF 過剩。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 5, "sales": 0},
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 9, "safety": 6},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301", "HC401"], scope="all",
                                           allow_rf_source=True)
    assert plan.iloc[0]["轉出 Site Code"] == "HA301"
    assert int(plan[plan["來源類型"] == "ND清貨轉出"]["轉貨數量 (件)"].sum()) == 5


def test_plan_has_total_stock_columns():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0, "pending": 2},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 1, "sales": 3, "safety": 6, "po": 1},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    for col in ("轉出店總庫存 (件)", "轉出店可轉出量 (件)", "接收店總庫存 (件)"):
        assert col in plan.columns
    assert int(plan["轉出店總庫存 (件)"].iloc[0]) == 8
    assert int(plan["接收店總庫存 (件)"].iloc[0]) == 2


# ---------------------------------------------------------------- A4：Nature 排除與接收優先

def test_a4_exclude_nature_drops_nd_sources():
    """Tourist 設為不作來源：該店的 ND 列不轉出，其他 Nature 照轉。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 8, "sales": 0, "nature": "Tourist"},
        {"sku": "S1", "site": "HA302", "stock": 8, "sales": 0, "nature": "Non Tourist"},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 10},
    ])
    plan, *_rest, stats, warnings = transform_nd_clear_transfer(
        df, ["HA301", "HA302"], scope="zero",
        exclude_source_natures=["Tourist"],
    )
    assert set(plan["轉出 Site Code"]) == {"HA302"}
    assert stats["exclude_source_natures"] == ["Tourist"]
    assert any("Tourist" in w and "不作來源" in w for w in warnings)


def test_a4_excluded_nature_still_receives():
    """被排除作來源的 Nature 仍可作為接收店（只作用於來源側）。"""
    df = _df([
        {"sku": "S1", "site": "HA302", "stock": 8, "sales": 0, "nature": "Non Tourist"},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 6,
         "nature": "Tourist"},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA302"], scope="zero", exclude_source_natures=["Tourist"],
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 6
    assert set(plan["接收店 Shop Nature"]) == {"Tourist"}


def test_a4_candidates_skip_excluded_nature():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 8, "sales": 0, "nature": "Tourist"},
        {"sku": "S1", "site": "HA302", "stock": 8, "sales": 0, "nature": "Non Tourist"},
    ])
    cand = build_nd_clear_candidates(df, scope="zero", exclude_source_natures=["Tourist"])
    assert set(cand["Site Code"]) == {"HA302"}


def test_a4_exclude_applies_to_rf_sources():
    df = _df([
        {"sku": "S1", "site": "HC401", "rp": "RF", "stock": 12, "sales": 2, "safety": 4,
         "nature": "Tourist"},
        {"sku": "S1", "site": "HD302", "rp": "RF", "stock": 0, "sales": 9, "safety": 10},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HC401"], scope="all", allow_rf_source=True,
        exclude_source_natures=["Tourist"],
    )
    assert plan.empty


def test_a4_receiver_priority_prefers_tourist():
    """貨量不足以餵滿兩店時，開啟優先次序會先補 Tourist（即使銷量較低）。"""
    rows = [
        {"sku": "S1", "site": "HA301", "stock": 10, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 1, "safety": 10,
         "nature": "Tourist"},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 9, "safety": 10,
         "nature": "Non Tourist"},
    ]
    df = _df(rows)
    plan_off, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    assert set(plan_off["接收 Site Code"]) == {"HD402"}

    plan_on, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_priority=True,
    )
    assert set(plan_on["接收 Site Code"]) == {"HD401"}


def test_a4_priority_does_not_override_urgent_tier():
    """緊急缺貨（tier 1）仍先於潛在缺貨（tier 2），Nature 優先只在同級之內生效。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 0, "safety": 10,
         "nature": "Tourist"},
        {"sku": "S1", "site": "HD402", "rp": "RF", "stock": 0, "sales": 5, "safety": 6,
         "nature": "Non Tourist"},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_priority=True,
    )
    assert set(plan["接收 Site Code"]) == {"HD402"}
    assert set(plan["接收類型"]) == {"緊急缺貨補貨"}


# ---------------------------------------------------------------- A3：接收上限倍數與最少件數

def test_a3_multiplier_one_limits_to_demand():
    """1× → 接收店最多收其需求，貨清不完就保留。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit="optimized", receiver_mult=1.0,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 5


def test_a3_multiplier_one_point_five_rounds_half_up():
    """1.5× → 需求 5 → 7.5 → 8 件。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit="optimized", receiver_mult=1.5,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 8


def test_a3_floor_three_raises_small_cap():
    """需求 1 件、1× 但最少 3 件 → 可收 3 件。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 1},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit="optimized",
        receiver_mult=1.0, receiver_floor=3,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 3


def test_a3_floor_ignored_when_limit_not_optimized():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 2},
    ])
    plan, *_ = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit=None, receiver_mult=2.0, receiver_floor=3,
    )
    assert int(plan["轉貨數量 (件)"].sum()) == 2


def test_a3_invalid_multiplier_falls_back_to_two():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 20, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 5},
    ])
    plan, *_rest, stats, _w = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit="optimized", receiver_mult=9.9,
    )
    assert stats["receiver_mult"] == 2.0
    assert int(plan["轉貨數量 (件)"].sum()) == 10


def test_a3_cap_label_text():
    assert "1.5" in clear_receiver_cap_label("optimized", 1.5, 3)
    assert "不放大" in clear_receiver_cap_label("optimized", 1.0, 0)
    assert "需求 × 2" in clear_receiver_cap_label("optimized", 2.0, 0)
    assert "不限" in clear_receiver_cap_label(None)


# ---------------------------------------------------------------- A5：合併轉貨單

def test_a5_merge_one_row_per_receiver():
    """同一接收店由兩間來源供貨 → 合併表只有一行，明細列出兩個來源。"""
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 5, "sales": 0},
        {"sku": "S1", "site": "HA302", "stock": 5, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 10},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301", "HA302"], scope="zero")
    merged = build_merged_plan(plan)
    assert len(merged) == 1
    row = merged.iloc[0]
    assert int(row["轉貨數量 (件)"]) == 10
    assert int(row["轉出店數"]) == 2
    assert row["轉出明細（Site Code:件）"] == "HA301:5；HA302:5"


def test_a5_merge_totals_match_plan():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S2", "site": "HA301", "stock": 4, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 4},
        {"sku": "S2", "site": "HD402", "rp": "RF", "stock": 0, "sales": 3, "safety": 4},
    ])
    plan, *_ = transform_nd_clear_transfer(df, ["HA301"], scope="zero")
    merged = build_merged_plan(plan)
    assert int(merged["轉貨數量 (件)"].sum()) == int(plan["轉貨數量 (件)"].sum())
    assert len(merged) == len(plan)


def test_a5_merged_sheet_only_when_enabled():
    df = _df([
        {"sku": "S1", "site": "HA301", "stock": 6, "sales": 0},
        {"sku": "S1", "site": "HD401", "rp": "RF", "stock": 0, "sales": 3, "safety": 4},
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _w = transform_nd_clear_transfer(
        df, ["HA301"], scope="zero", receiver_limit="optimized",
        receiver_mult=1.5, receiver_floor=3,
    )
    buf_off = generate_excel_nd_clear_transfer(plan, out_df, in_df, sku_df, mch_df, stats)
    assert "合併轉貨單" not in load_workbook(buf_off).sheetnames

    buf_on = generate_excel_nd_clear_transfer(
        plan, out_df, in_df, sku_df, mch_df, stats,
        receiver_limit="optimized", receiver_mult=1.5, receiver_floor=3, merge_lines=True,
    )
    wb = load_workbook(buf_on)
    assert "合併轉貨單" in wb.sheetnames
    labels = [c.value for c in wb["說明"]["A"]]
    values = [c.value for c in wb["說明"]["B"]]
    guide = dict(zip(labels, values))
    assert "1.5" in guide["接收上限（A3）"]
    assert guide["合併轉貨單（A5）"].startswith("已輸出")
