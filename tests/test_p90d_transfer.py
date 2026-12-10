"""Validation tests for P90D 0 Sales Review(轉貨模式).

規則：
- 候選轉出店舖：Sold Qty (P90D) ≤ 0 且 Shop Stock Qty (CM) > 0
- 轉出：已選轉出店舖中符合上述條件的列，數量為 Shop Stock Qty (CM) 全數，不分 OM、不設上限
- 接收：同 SKU、非轉出店舖、Sold Qty (P90D) > 0 的列，不論有無庫存
- 分配：同 SKU 轉出總量按接收店 Sold Qty (P90D) 比例分配（最大餘數法取整數件、全數分完）
- MCH 篩選（執行前）：可按 Adj. MCH1 排除分類（預設全部包含），對轉出與接收兩側同時生效
"""
import random
import warnings

warnings.filterwarnings("ignore")

import pandas as pd
from openpyxl import load_workbook

from modes.transfer_p90d import (
    _allocate_concentrated,
    _allocate_proportional,
    _auto_receiver_cap,
    _auto_receiver_count,
    _auto_receiver_target,
    build_mch_options,
    build_transfer_candidates,
    generate_excel_p90d_transfer,
    receiver_limit_label,
    transform_p90d_transfer,
)
from modes.transfer_nd import build_nd_transfer_candidates, transform_nd_transfer
import transformer as shim
from modes import MODE_REGISTRY

BASE = {
    "Buyer": "B1", "Brand": "A", "SKU": 1,
    "Item_Shop": "Prod-S01-ShopHK", "Site Code": "S01", "OM": "OM1",
    "Shop Nature": "Mix", "RP Type": "RF",
    "Shop Stock Status": "Overstock (P90D 0 Sales)",
    "Adj. Safety Stock": 3.0, "Adj. MCH1": "01 - SKIN CARE",
    "Supply Source": "Warehouse",
    "Sold Qty (M-2)": 0.0, "Sold Qty (M-1)": 0.0, "Sold Qty (CM - MTD)": 0.0,
    "Sold Qty (P90D)": 0.0,
    "Shop Stock Qty (CM)": 5.0, "Shop Stock Qty (LM)": 4.0,
}


def _row(site, sku=1, sales=0.0, stock=5.0, name=None, om="OM1", nature="Mix",
         brand="A", buyer="B1", mch1="01 - SKIN CARE", mch2=None, supply_source=None):
    r = dict(BASE)
    r.update({
        "Site Code": site,
        "SKU": sku,
        "Item_Shop": f"Prod-{site}-{name or 'Shop' + site}",
        "Sold Qty (P90D)": float(sales),
        "Sold Qty (CM - MTD)": float(sales),
        "Shop Stock Qty (CM)": float(stock),
        "OM": om,
        "Shop Nature": nature,
        "Brand": brand,
        "Buyer": buyer,
        "Adj. MCH1": mch1,
    })
    if mch2 is not None:
        r["MCH2"] = mch2
    if supply_source is not None:
        r["Supply Source"] = supply_source
    return r


def _df(rows):
    return pd.DataFrame(rows)


def _lines(plan):
    return {
        (r["轉出 Site Code"], str(r["SKU"]), r["接收 Site Code"]): int(r["轉貨數量 (件)"])
        for _, r in plan.iterrows()
    }


def test_candidates_only_zero_sales_with_stock():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=3, stock=5),
        _row("S03", sku=2, sales=0, stock=0),
        _row("S01", sku=2, sales=0, stock=2),
    ])
    cand = build_transfer_candidates(df)
    assert list(cand["Site Code"]) == ["S01"]
    row = cand.iloc[0]
    assert row["Shop Name"] == "ShopS01"
    assert int(row["0 Sales SKU 數"]) == 2
    assert int(row["可轉出庫存 (件)"]) == 7


def test_single_receiver_gets_full_stock():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=4, stock=1),
        _row("S03", sku=1, sales=0, stock=9),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, warnings = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    line = plan.iloc[0]
    assert int(line["接收店 Shop Stock Qty (CM) 調前"]) == 1
    assert int(line["接收店同 SKU 分配總量 (件)"]) == 5
    assert float(line["接收店銷售佔比 (同 SKU)"]) == 1.0
    assert stats["alloc_qty"] == 5 and stats["unalloc_qty"] == 0
    assert stats["unalloc_skus"] == 0


def test_multi_receiver_proportional_by_sales():
    df = _df([
        _row("S01", sku=1, sales=0, stock=10),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S03", sku=1, sales=1, stock=0),
    ])
    plan, _, in_df, _, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 8, ("S01", "1", "S03"): 2}
    assert stats["alloc_qty"] == 10 and stats["unalloc_qty"] == 0
    shares = dict(zip(plan["接收 Site Code"], plan["接收店銷售佔比 (同 SKU)"]))
    assert abs(shares["S02"] - 0.75) < 1e-9 and abs(shares["S03"] - 0.25) < 1e-9


def test_multi_out_sites_pooled_and_paired():
    df = _df([
        _row("S01", sku=1, sales=0, stock=4),
        _row("S05", sku=1, sales=0, stock=6),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S03", sku=1, sales=1, stock=0),
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01", "S05"])
    assert _lines(plan) == {
        ("S01", "1", "S02"): 4,
        ("S05", "1", "S02"): 4,
        ("S05", "1", "S03"): 2,
    }
    assert stats["out_qty"] == 10 and stats["alloc_qty"] == 10


def test_no_receiver_stays_unallocated():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=0, stock=3),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, warnings = transform_p90d_transfer(df, ["S01"])
    assert plan.empty
    assert stats["unalloc_qty"] == 5 and stats["unalloc_skus"] == 1
    body = sku_df[sku_df["SKU"].astype(str) == "1"].iloc[0]
    assert int(body["未分配量 (件)"]) == 5
    assert body["狀態"] == "無接收店舖（保留原店）"
    assert any("未能轉出" in w for w in warnings)


def test_selected_site_sales_rows_are_neither_source_nor_receiver():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S01", sku=2, sales=2, stock=4),
        _row("S02", sku=2, sales=1, stock=0),
    ])
    plan, _, _, sku_df, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert plan.empty
    assert stats["out_skus"] == 1
    body = sku_df[sku_df["Brand"] != "總計"]
    assert set(body["SKU"].astype(str)) == {"1"}


def test_om_ignored_for_transfer():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, om="OM1"),
        _row("S02", sku=1, sales=2, stock=0, om="OM2"),
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert plan.iloc[0]["接收店 OM"] == "OM2"


def test_shop_nature_filter_applies_to_both_sides():
    df = _df([
        _row("S01", sku=1, sales=0, stock=6, nature="Mix"),
        _row("S02", sku=1, sales=5, stock=0, nature="Tourist"),
        _row("S03", sku=1, sales=5, stock=0, nature="Non Tourist"),
    ])
    plan, _, _, _, _, _, _ = transform_p90d_transfer(
        df, ["S01"], shop_natures=["Mix", "Non Tourist"]
    )
    assert _lines(plan) == {("S01", "1", "S03"): 6}


def test_duplicate_site_sku_stops_execution():
    """重複列一律停止計算（與調貨段同一準則），不得自行合併庫存或銷售。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=2),
        _row("S01", sku=1, sales=0, stock=3),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    try:
        transform_p90d_transfer(df, ["S01"])
    except ValueError as exc:
        assert "重複" in str(exc) and "S01" in str(exc)
    else:
        raise AssertionError("expected ValueError for duplicate Site Code × SKU")
    try:
        build_transfer_candidates(df)
    except ValueError as exc:
        assert "重複" in str(exc)
    else:
        raise AssertionError("expected ValueError for duplicates in candidates")


def test_selected_site_without_zero_stock_is_reported():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S09", sku=1, sales=2, stock=3),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    plan, _, _, _, _, _, warnings = transform_p90d_transfer(df, ["S01", "S09"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert any("未納入轉出" in w and "S09" in w for w in warnings)


def test_no_zero_stock_rows_returns_empty_with_warning():
    df = _df([
        _row("S09", sku=1, sales=2, stock=3),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, warnings = transform_p90d_transfer(df, ["S09"])
    assert plan.empty and out_df.empty and in_df.empty and sku_df.empty and mch_df.empty
    assert stats["out_qty"] == 0
    assert any("沒有符合" in w for w in warnings)


def test_empty_selection_raises():
    df = _df([_row("S01", sku=1, sales=0, stock=5), _row("S02", sku=1, sales=1, stock=0)])
    try:
        transform_p90d_transfer(df, [])
    except ValueError as exc:
        assert "轉出店舖" in str(exc)
    else:
        raise AssertionError("expected ValueError for empty selection")


def test_missing_required_column_raises():
    df = _df([_row("S01", sku=1, sales=0, stock=5)]).drop(columns=["Sold Qty (P90D)"])
    try:
        transform_p90d_transfer(df, ["S01"])
    except ValueError as exc:
        assert "Sold Qty (P90D)" in str(exc)
    else:
        raise AssertionError("expected ValueError for missing column")


# 1. MCH 欄位與分類彙總（只用 Adj. MCH1）

def test_mch_columns_in_plan_and_sku():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="02 - MAKE UP", mch2="0201 - FACE",
             supply_source="Vendor"),
        _row("S02", sku=1, sales=3, stock=0),
    ])
    plan, _, _, sku_df, mch_df, _, _ = transform_p90d_transfer(df, ["S01"])
    assert "Adj. MCH1" in plan.columns
    assert plan.iloc[0]["Adj. MCH1"] == "02 - MAKE UP"
    # 轉貨單分類欄：MCH2 已由 Supply Source 取代（欄序不變，仍在 Adj. MCH1 之後）
    assert "Supply Source" in plan.columns
    assert "MCH2" not in plan.columns
    assert plan.iloc[0]["Supply Source"] == "Vendor"
    assert list(plan.columns).index("Supply Source") == list(plan.columns).index("Adj. MCH1") + 1
    body = sku_df[sku_df["Brand"] != "總計"]
    assert body.iloc[0]["Adj. MCH1"] == "02 - MAKE UP"
    assert "MCH2" not in mch_df.columns


def test_plan_supply_source_blank_when_missing_column():
    """來源檔缺 Supply Source 欄時，轉貨單該欄留空（不拋錯）。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=3, stock=0),
    ]).drop(columns=["Supply Source"])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert "Supply Source" in plan.columns
    assert (plan["Supply Source"] == "").all()
    assert stats["alloc_qty"] == 5


def test_mch_summary_single_level_with_total():
    df = _df([
        _row("S01", sku=1, sales=0, stock=4, mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK"),
        _row("S01", sku=2, sales=0, stock=6, mch1="02 - MAKE UP", mch2="0201 - FACE"),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S03", sku=2, sales=1, stock=0),
    ])
    plan, _, _, _, mch_df, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert list(mch_df.columns) == [
        "Adj. MCH1", "轉出 SKU 數", "接收 SKU 數",
        "轉出總量 (件)", "接收總量 (件)", "未分配量 (件)",
    ]
    assert set(mch_df["Adj. MCH1"]) == {"01 - SKIN CARE", "02 - MAKE UP", "總計"}
    skin = mch_df[mch_df["Adj. MCH1"] == "01 - SKIN CARE"].iloc[0]
    assert int(skin["轉出 SKU 數"]) == 1 and int(skin["轉出總量 (件)"]) == 4
    assert int(skin["接收總量 (件)"]) == 4 and int(skin["未分配量 (件)"]) == 0
    total = mch_df.iloc[-1]
    assert total["Adj. MCH1"] == "總計"
    assert int(total["轉出總量 (件)"]) == 10
    assert int(total["接收總量 (件)"]) == 10
    assert int(total["未分配量 (件)"]) == 0


def test_mch_blank_group():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1=""),
        _row("S02", sku=1, sales=2, stock=0),
    ])
    _, _, _, _, mch_df, _, _ = transform_p90d_transfer(df, ["S01"])
    blank = mch_df[mch_df["Adj. MCH1"] == "(空白)"]
    assert len(blank) == 1
    assert int(blank.iloc[0]["轉出總量 (件)"]) == 5


# 2. MCH 執行前篩選

def test_mch1_filter_excludes_out_and_receive():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE"),
        _row("S01", sku=2, sales=0, stock=7, mch1="02 - MAKE UP"),
        _row("S02", sku=1, sales=3, stock=0, mch1="02 - MAKE UP"),
        _row("S03", sku=2, sales=3, stock=0, mch1="01 - SKIN CARE"),
    ])
    plan, _, _, _, _, stats, warnings = transform_p90d_transfer(
        df, ["S01"], mch1_filter=["01 - SKIN CARE"]
    )
    # SKU 1 屬 SKIN CARE 可轉出，但其接收店 S02 屬 MAKE UP 已被排除 → 未分配
    assert plan.empty
    assert stats["out_qty"] == 5 and stats["unalloc_qty"] == 5
    assert any("MCH 篩選已排除" in w for w in warnings)


def test_mch1_filter_keeps_selected_only():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE"),
        _row("S01", sku=2, sales=0, stock=7, mch1="02 - MAKE UP"),
        _row("S02", sku=1, sales=3, stock=0, mch1="01 - SKIN CARE"),
        _row("S02", sku=2, sales=3, stock=0, mch1="02 - MAKE UP"),
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(
        df, ["S01"], mch1_filter=["01 - SKIN CARE"]
    )
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert stats["out_qty"] == 5


def test_mch_filter_blank_token():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1=""),
        _row("S01", sku=2, sales=0, stock=7, mch1="01 - SKIN CARE"),
        _row("S02", sku=1, sales=3, stock=0, mch1=""),
        _row("S02", sku=2, sales=3, stock=0, mch1="01 - SKIN CARE"),
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(
        df, ["S01"], mch1_filter=["__BLANK__"]
    )
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert stats["out_qty"] == 5


def test_mch_filter_excludes_all_returns_empty():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE"),
        _row("S02", sku=1, sales=3, stock=0),
    ])
    plan, _, _, _, _, stats, warnings = transform_p90d_transfer(
        df, ["S01"], mch1_filter=["99 - NOT EXIST"]
    )
    assert plan.empty and stats["out_qty"] == 0
    assert any("MCH 篩選後無有效資料列" in w for w in warnings)


def test_mch_filter_none_means_all():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE"),
        _row("S02", sku=1, sales=3, stock=0),
    ])
    plan_all, _, _, _, _, stats_all, warns_all = transform_p90d_transfer(df, ["S01"])
    plan_none, _, _, _, _, stats_none, _ = transform_p90d_transfer(df, ["S01"], mch1_filter=None)
    assert _lines(plan_all) == _lines(plan_none)
    assert stats_all == stats_none
    assert not any("MCH 篩選" in w for w in warns_all)


def test_candidates_respect_mch_filter():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE"),
        _row("S02", sku=2, sales=0, stock=9, mch1="02 - MAKE UP"),
    ])
    cand = build_transfer_candidates(df, mch1_filter=["01 - SKIN CARE"])
    assert list(cand["Site Code"]) == ["S01"]


def test_build_mch_options():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5, mch1="01 - SKIN CARE", mch2="0101 - FACE & NECK"),
        _row("S01", sku=2, sales=0, stock=5, mch1="01 - SKIN CARE", mch2="0102 - EYES"),
        _row("S02", sku=3, sales=0, stock=5, mch1="02 - MAKE UP", mch2="0201 - FACE"),
        _row("S03", sku=4, sales=0, stock=5, mch1=""),
    ])
    assert build_mch_options(df) == ["01 - SKIN CARE", "02 - MAKE UP", "__BLANK__"]


def test_allocate_proportional_sums_to_total():
    assert _allocate_proportional(10, [3, 1]) == [8, 2]
    alloc = _allocate_proportional(7, [1, 1, 1])
    assert sum(alloc) == 7 and max(alloc) - min(alloc) <= 1
    assert _allocate_proportional(0, [1, 2]) == [0, 0]
    assert _allocate_proportional(5, []) == []
    rng = random.Random(20261014)
    for _ in range(300):
        total = rng.randint(1, 500)
        weights = [float(rng.randint(1, 60)) for _ in range(rng.randint(1, 8))]
        alloc = _allocate_proportional(total, weights)
        assert sum(alloc) == total
        wsum = sum(weights)
        for a, w in zip(alloc, weights):
            ideal = total * w / wsum
            assert abs(a - ideal) < 1.0 + 1e-9


def test_summary_totals_match_plan():
    df = _df([
        _row("S01", sku=1, sales=0, stock=4),
        _row("S05", sku=1, sales=0, stock=6),
        _row("S05", sku=2, sales=0, stock=3),
        _row("S02", sku=1, sales=3, stock=2),
        _row("S03", sku=1, sales=1, stock=0),
        _row("S03", sku=2, sales=0, stock=0),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(df, ["S01", "S05"])
    out_total = out_df[out_df["Site Code"] == "總計"].iloc[0]
    in_total = in_df[in_df["Site Code"] == "總計"].iloc[0]
    sku_total = sku_df[sku_df["Brand"] == "總計"].iloc[0]
    assert int(out_total["轉出總量 (件)"]) == 13
    assert int(out_total["已分配 (件)"]) == 10
    assert int(out_total["未分配 (件)"]) == 3
    assert int(plan["轉貨數量 (件)"].sum()) == 10
    assert int(in_total["接收總量 (件)"]) == 10
    assert int(in_total["接收前庫存 (件)"]) == 2
    assert int(in_total["接收後庫存 (件)"]) == 12
    assert int(sku_total["已分配總量 (件)"]) == 10
    assert int(sku_total["未分配量 (件)"]) == 3
    mch_total = mch_df[mch_df["Adj. MCH1"] == "總計"].iloc[0]
    assert int(mch_total["轉出總量 (件)"]) == 13
    assert int(mch_total["接收總量 (件)"]) == 10
    assert int(mch_total["未分配量 (件)"]) == 3


def test_excel_structure_and_percent_format():
    df = _df([
        _row("S01", sku=1, sales=0, stock=10),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S03", sku=1, sales=1, stock=0),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(df, ["S01"])
    buf = generate_excel_p90d_transfer(
        plan, out_df, in_df, sku_df, mch_df, stats, nature_label="全部"
    )
    wb = load_workbook(buf)
    assert wb.sheetnames == [
        "說明", "轉貨單", "轉出店舖彙總", "接收店舖彙總", "SKU 轉貨彙總", "MCH1 分類彙總",
    ]
    ws = wb["轉貨單"]
    headers = [c.value for c in ws[1]]
    assert headers == list(plan.columns)
    share_col = headers.index("接收店銷售佔比 (同 SKU)") + 1
    assert ws.cell(row=2, column=share_col).number_format == "0.0%"
    qty_col = headers.index("轉貨數量 (件)") + 1
    assert ws.cell(row=2, column=qty_col).value == 8


def test_excel_plan_group_colors():
    """轉貨單欄位分組著色：黃＝轉出店與轉貨數量（表頭 FFD966／資料 FFF2CC、數量加粗）、
    淺藍＝接收店相關欄位（表頭 9DC3E6／資料 DDEBF7）；其餘欄位維持預設深藍表頭、無資料底色。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=10),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S03", sku=1, sales=1, stock=0),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(df, ["S01"])
    buf = generate_excel_p90d_transfer(plan, out_df, in_df, sku_df, mch_df, stats)
    wb = load_workbook(buf)
    ws = wb["轉貨單"]
    headers = [c.value for c in ws[1]]
    out_cols = ["轉出 Site Code", "轉出 Shop Name", "轉貨數量 (件)"]
    in_cols = [
        "接收 Site Code", "接收 Shop Name", "接收店 Shop Nature", "接收店 OM",
        "接收店 Sold Qty (P90D)", "接收店銷售佔比 (同 SKU)",
        "接收店同 SKU 分配總量 (件)", "接收店 Shop Stock Qty (CM) 調前",
    ]
    plain_cols = ["Brand", "SKU", "SKU Desc", "Buyer", "Adj. MCH1", "Supply Source"]
    for c in out_cols:
        i = headers.index(c) + 1
        assert ws.cell(row=1, column=i).fill.start_color.rgb.endswith("FFD966"), c
        assert ws.cell(row=1, column=i).font.color.rgb.endswith("000000"), c
        assert ws.cell(row=2, column=i).fill.start_color.rgb.endswith("FFF2CC"), c
    for c in in_cols:
        i = headers.index(c) + 1
        assert ws.cell(row=1, column=i).fill.start_color.rgb.endswith("9DC3E6"), c
        assert ws.cell(row=1, column=i).font.color.rgb.endswith("000000"), c
        assert ws.cell(row=2, column=i).fill.start_color.rgb.endswith("DDEBF7"), c
    for c in plain_cols:
        i = headers.index(c) + 1
        assert ws.cell(row=1, column=i).fill.start_color.rgb.endswith("4472C4"), c
        assert ws.cell(row=1, column=i).font.color.rgb.endswith("FFFFFF"), c
        assert ws.cell(row=2, column=i).fill.fill_type is None, c
    # 轉貨數量資料列加粗；其餘著色欄資料列不加粗
    qty_i = headers.index("轉貨數量 (件)") + 1
    assert ws.cell(row=2, column=qty_i).font.bold is True
    assert ws.cell(row=2, column=headers.index("接收店 OM") + 1).font.bold is not True
    # 其他工作表維持預設格式（不受分組著色影響）
    for name in ["轉出店舖彙總", "接收店舖彙總", "SKU 轉貨彙總", "MCH1 分類彙總"]:
        assert wb[name].cell(row=1, column=1).fill.start_color.rgb.endswith("4472C4"), name
        assert wb[name].cell(row=2, column=1).fill.fill_type is None, name


def test_excel_plan_group_colors_when_plan_empty():
    """空轉貨單仍保留著色表頭與「無符合資料」提示，不應拋錯。"""
    df = _df([_row("S01", sku=1, sales=0, stock=5), _row("S02", sku=1, sales=0, stock=3)])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert plan.empty
    buf = generate_excel_p90d_transfer(plan, out_df, in_df, sku_df, mch_df, stats)
    wb = load_workbook(buf)
    ws = wb["轉貨單"]
    headers = [c.value for c in ws[1]]
    assert ws.cell(row=1, column=headers.index("轉出 Site Code") + 1).fill.start_color.rgb.endswith("FFD966")
    assert ws.cell(row=2, column=1).value == "無符合資料"


def test_excel_empty_plan_writes_placeholder():
    df = _df([_row("S01", sku=1, sales=0, stock=5), _row("S02", sku=1, sales=0, stock=3)])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(df, ["S01"])
    buf = generate_excel_p90d_transfer(plan, out_df, in_df, sku_df, mch_df, stats)
    wb = load_workbook(buf)
    assert wb["轉貨單"].cell(row=2, column=1).value == "無符合資料"
    assert wb["MCH1 分類彙總"].cell(row=1, column=1).value == "Adj. MCH1"


def test_transformer_shim_and_registry():
    assert shim.build_transfer_candidates is build_transfer_candidates
    assert shim.build_mch_options is build_mch_options
    assert shim.transform_p90d_transfer is transform_p90d_transfer
    assert shim.generate_excel_p90d_transfer is generate_excel_p90d_transfer
    entry = MODE_REGISTRY["P90D 0 Sales Review(轉貨模式)"]
    assert entry["module"] == "modes.transfer_p90d"
    assert entry["transform"] == "transform_p90d_transfer"
    assert entry["generate_excel"] == "generate_excel_p90d_transfer"


# 3. 90 日有貨準則與新品除外（欄存在時生效；ND 模式不受約束）

def test_lm_zero_rows_excluded_with_warning():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    df["Shop Stock Qty (LM)"] = [0.0, 0.0]
    assert build_transfer_candidates(df).empty
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"])
    assert plan.empty and stats["out_qty"] == 0
    assert any("Shop Stock Qty (LM) 為 0" in w for w in warns)


def test_lm_column_absent_keeps_old_behaviour():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=1, stock=0),
    ]).drop(columns=["Shop Stock Qty (LM)"])
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert not any("90 日有貨準則" in w for w in warns)


def test_llm_zero_rows_excluded_when_lm_ok():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    df["Shop Stock Qty (LM)"] = [4.0, 4.0]
    df["Shop Stock Qty (LLM)"] = [0.0, 4.0]
    cand = build_transfer_candidates(df)
    assert cand.empty
    plan, _, _, _, _, _, warns = transform_p90d_transfer(df, ["S01"])
    assert plan.empty
    assert any("Shop Stock Qty (LLM) 為 0" in w for w in warns)


def test_recent_launch_new_product_excluded():
    import datetime
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    df["Launch Date"] = [
        (datetime.date.today() - datetime.timedelta(days=5)).isoformat(),
        "2024-01-01",
    ]
    plan, _, _, _, _, _, warns = transform_p90d_transfer(df, ["S01"])
    assert plan.empty
    assert any("新品" in w for w in warns)
    # 舊 Launch Date 不受影響
    df["Launch Date"] = ["2024-01-01", "2024-01-01"]
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert stats["alloc_qty"] == 5
    # 缺 Launch Date 欄時不檢查
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df.drop(columns=["Launch Date"]), ["S01"])
    assert stats["alloc_qty"] == 5


def test_nd_mode_unaffected_by_stock_history_criteria():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=1, stock=0),
    ])
    df.loc[df["Site Code"] == "S01", "RP Type"] = "ND"
    df["Shop Stock Qty (LM)"] = [0.0, 0.0]
    df["Shop Stock Qty (LLM)"] = [0.0, 0.0]
    plan, _, _, _, _, stats, warns = transform_nd_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert not any("90 日有貨準則" in w for w in warns)


# 4. 接收店排除 ND（RP Type 欄存在時）

def test_nd_shops_excluded_from_receivers():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=2, stock=0),
        _row("S03", sku=1, sales=3, stock=0),
    ])
    df.loc[df["Site Code"] == "S02", "RP Type"] = "ND"
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"])
    assert set(plan["接收 Site Code"]) == {"S03"}
    assert stats["alloc_qty"] == 5
    assert any("RP Type＝ND" in w and "排除接收" in w for w in warns)


def test_nd_shops_receive_when_rp_column_absent():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=2, stock=0),
    ]).drop(columns=["RP Type"])
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"])
    assert set(plan["接收 Site Code"]) == {"S02"}
    assert stats["alloc_qty"] == 5
    assert not any("排除接收" in w for w in warns)


# 5. 轉貨單轉出店銷量欄與 ND 候選有銷售 SKU 數

def test_plan_includes_out_shop_sales_column():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=3, stock=0),
    ])
    plan, _, _, _, _, _, _ = transform_p90d_transfer(df, ["S01"])
    assert "轉出店 Sold Qty (P90D)" in plan.columns
    assert int(plan.iloc[0]["轉出店 Sold Qty (P90D)"]) == 0
    assert "接收店 14 日需求 (件)" in plan.columns


def test_nd_candidates_show_sales_counts():
    df = _df([
        _row("S01", sku=1, sales=8, stock=4),
        _row("S01", sku=2, sales=0, stock=6),
        _row("S03", sku=3, sales=0, stock=3),
    ])
    df["RP Type"] = "ND"
    cand = build_nd_transfer_candidates(df)
    s1 = cand[cand["Site Code"] == "S01"].iloc[0]
    assert int(s1["ND SKU 數"]) == 2
    assert int(s1["有銷售 ND SKU 數"]) == 1
    s3 = cand[cand["Site Code"] == "S03"].iloc[0]
    assert int(s3["有銷售 ND SKU 數"]) == 0


def test_nd_plan_out_sales_visible():
    df = _df([
        _row("S01", sku=1, sales=9, stock=5),
        _row("S02", sku=1, sales=2, stock=0),
    ])
    df.loc[df["Site Code"] == "S01", "RP Type"] = "ND"
    plan, _, _, _, _, _, _ = transform_nd_transfer(df, ["S01"])
    assert int(plan.iloc[0]["轉出店 Sold Qty (P90D)"]) == 9


# 6. 接收量「補到 14 日」封頂

def test_receiver_cap_limits_allocation_to_14d_need():
    # 接收店 S02：sales=90 → 14 日需求 = ceil(90÷90×14) − 0 = 14；轉出 30 件只接收 14 件
    df = _df([
        _row("S01", sku=1, sales=0, stock=30),
        _row("S02", sku=1, sales=90, stock=0),
    ])
    plan, _, _, sku_df, _, stats, warns = transform_p90d_transfer(df, ["S01"], receiver_cap=True)
    assert _lines(plan) == {("S01", "1", "S02"): 14}
    assert int(plan.iloc[0]["接收店 14 日需求 (件)"]) == 14
    assert stats["alloc_qty"] == 14 and stats["unalloc_qty"] == 16
    body = sku_df[sku_df["Brand"] != "總計"].iloc[0]
    assert body["狀態"] == "接收店 14 日需求已滿（保留原店）"
    assert any("補到 14 日」封頂" in w for w in warns)


def test_receiver_cap_redistributes_to_remaining_capacity():
    # S03 銷量高（14 日需求 ceil(100÷90×14)=16）先按比例取得近全數再封頂；
    # S02 銷量低（14 日需求 ceil(1÷90×14)=1）餘量重新分配，仍未派完者列未分配
    df = _df([
        _row("S01", sku=1, sales=0, stock=60),
        _row("S02", sku=1, sales=1, stock=0),
        _row("S03", sku=1, sales=100, stock=0),
    ])
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"], receiver_cap=True)
    lines = _lines(plan)
    assert lines[("S01", "1", "S03")] == 16
    assert lines[("S01", "1", "S02")] == 1
    assert stats["alloc_qty"] == 17 and stats["unalloc_qty"] == 43
    assert any("補到 14 日」封頂" in w for w in warns)


def test_receiver_cap_off_keeps_full_allocation():
    df = _df([
        _row("S01", sku=1, sales=0, stock=30),
        _row("S02", sku=1, sales=90, stock=0),
    ])
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 30}
    assert stats["alloc_qty"] == 30 and stats["unalloc_qty"] == 0
    assert stats["receiver_cap"] is False
    assert not any("封頂" in w for w in warns)
    # 轉貨單仍顯示接收店 14 日需求供稽核
    assert int(plan.iloc[0]["接收店 14 日需求 (件)"]) == 14


def test_receiver_cap_excludes_full_receiver_before_concentrating():
    # A01 銷量最高但已滿倉（14 日需求 0），集中選店不可只挑中它；
    # 應改為選尚有空間的 B01，令 6 件中的 1 件成功分配。
    df = _df([
        _row("S01", sku=1, sales=0, stock=6),
        _row("A01", sku=1, sales=90, stock=20),
        _row("B01", sku=1, sales=2, stock=0),
    ])
    plan, _, _, sku_df, _, stats, _ = transform_p90d_transfer(
        df, ["S01"], receiver_limit="auto", receiver_cap=True)
    assert _lines(plan) == {("S01", "1", "B01"): 1}
    assert stats["alloc_qty"] == 1 and stats["unalloc_qty"] == 5
    body = sku_df[sku_df["Brand"] != "總計"].iloc[0]
    assert body["狀態"] == "接收店 14 日需求已滿（保留原店）"


def test_receiver_cap_all_full_keeps_capped_status():
    # 全部候選店皆滿倉：仍按原集中規則選店，狀態應為「14 日需求已滿」而非「無接收店舖」
    df = _df([
        _row("S01", sku=1, sales=0, stock=6),
        _row("A01", sku=1, sales=90, stock=20),
        _row("B01", sku=1, sales=80, stock=20),
    ])
    _, _, _, sku_df, _, stats, _ = transform_p90d_transfer(
        df, ["S01"], receiver_limit="auto", receiver_cap=True)
    assert stats["alloc_qty"] == 0 and stats["unalloc_qty"] == 6
    body = sku_df[sku_df["Brand"] != "總計"].iloc[0]
    assert body["狀態"] == "接收店 14 日需求已滿（保留原店）"


def test_allocate_with_caps_invariants():
    from modes.transfer_p90d import _allocate_with_caps
    alloc, unalloc = _allocate_with_caps(60, [1.0, 100.0], [28, 2])
    assert alloc == [28, 2] and unalloc == 30
    alloc, unalloc = _allocate_with_caps(10, [3.0, 1.0], [99, 99])
    assert alloc == [8, 2] and unalloc == 0
    alloc, unalloc = _allocate_with_caps(10, [3.0, 1.0], [0, 0])
    assert alloc == [0, 0] and unalloc == 10
    alloc, unalloc = _allocate_with_caps(0, [1.0], [5])
    assert alloc == [0] and unalloc == 0


# 7. 接收店舖集中模式：按件數自動集中（"auto"）

def test_auto_receiver_count_formula():
    """≤9 件按每間 3 件（1／2／3 間）；10–30 件最多 5 間；30 件以上每 30 件加 1 間。"""
    assert _auto_receiver_count(0) == 0
    assert _auto_receiver_count(1) == 1
    assert _auto_receiver_count(3) == 1
    assert _auto_receiver_count(4) == 2
    assert _auto_receiver_count(6) == 2
    assert _auto_receiver_count(7) == 3
    assert _auto_receiver_count(9) == 3
    assert _auto_receiver_count(10) == 4
    assert _auto_receiver_count(13) == 5
    assert _auto_receiver_count(16) == 5       # 上限 5 間（非 ceil(16/3)=6）
    assert _auto_receiver_count(30) == 5
    assert _auto_receiver_count(31) == 6
    assert _auto_receiver_count(60) == 6
    assert _auto_receiver_count(61) == 7
    assert _auto_receiver_count(90) == 7
    assert _auto_receiver_count(91) == 8


def test_auto_receiver_cap_steps():
    """件數上限：10–30 件 5 間、30–60 件 6 間、61–90 件 7 間，之後每 30 件加 1 間。"""
    assert _auto_receiver_cap(9) == 9
    assert _auto_receiver_cap(10) == 5
    assert _auto_receiver_cap(30) == 5
    assert _auto_receiver_cap(31) == 6
    assert _auto_receiver_cap(60) == 6
    assert _auto_receiver_cap(61) == 7
    assert _auto_receiver_cap(90) == 7
    assert _auto_receiver_cap(91) == 8
    assert _auto_receiver_cap(120) == 8


def test_auto_receiver_target_by_mch2():
    """0302 - MINIATURE 每間 4 件；0303 - MINIATURE SET 及其他分類維持 3 件。"""
    assert _auto_receiver_target("0302 - MINIATURE") == 4
    assert _auto_receiver_target(" 0302 - MINIATURE ") == 4
    assert _auto_receiver_target("0303 - MINIATURE SET") == 3
    assert _auto_receiver_target("") == 3
    assert _auto_receiver_target(None) == 3


def test_auto_concentrate_miniature_0302_four_per_receiver():
    """0302 - MINIATURE：4 件集中 1 間、8 件 2 間、9 件 3 間、13 件 4 間（每間 4 件）。"""
    for qty, expected in (
        (4, {"S02": 4}),
        (8, {"S02": 4, "S03": 4}),
        (9, {"S02": 3, "S03": 3, "S04": 3}),
        (13, {"S02": 4, "S03": 3, "S04": 3, "S05": 3}),
    ):
        df = _df([
            _row("S01", sku=1, sales=0, stock=qty, mch2="0302 - MINIATURE"),
            _row("S02", sku=1, sales=9, stock=0, mch2="0302 - MINIATURE"),
            _row("S03", sku=1, sales=7, stock=0, mch2="0302 - MINIATURE"),
            _row("S04", sku=1, sales=5, stock=0, mch2="0302 - MINIATURE"),
            _row("S05", sku=1, sales=3, stock=0, mch2="0302 - MINIATURE"),
            _row("S06", sku=1, sales=1, stock=0, mch2="0302 - MINIATURE"),
        ])
        plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"], receiver_limit="auto")
        got = {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()}
        assert got == expected, (qty, got)
        assert stats["alloc_qty"] == qty and stats["unalloc_qty"] == 0


def test_auto_concentrate_miniature_set_0303_keeps_three_per_receiver():
    """0303 - MINIATURE SET 不在個別規則內：4 件仍分 2 間。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=4, mch2="0303 - MINIATURE SET"),
        _row("S02", sku=1, sales=9, stock=0, mch2="0303 - MINIATURE SET"),
        _row("S03", sku=1, sales=7, stock=0, mch2="0303 - MINIATURE SET"),
    ])
    plan, _, _, _, _, _, _ = transform_p90d_transfer(df, ["S01"], receiver_limit="auto")
    assert {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()} == {"S02": 2, "S03": 2}


def test_auto_concentrate_without_mch2_column_unchanged():
    """來源檔缺 MCH2 欄時，0302 規則不生效，沿用每間 3 件。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=4),
        _row("S02", sku=1, sales=9, stock=0),
        _row("S03", sku=1, sales=7, stock=0),
    ])
    plan, _, _, _, _, _, _ = transform_p90d_transfer(df, ["S01"], receiver_limit="auto")
    assert {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()} == {"S02": 2, "S03": 2}


def test_receiver_limit_label_auto():
    assert "按件數自動集中" in receiver_limit_label("auto")
    assert "3 件或以下" in receiver_limit_label("AUTO")
    assert receiver_limit_label(None) == "不限（原有：全數有銷售的接收店舖）"
    assert "集中 1–2 間" in receiver_limit_label(2)


def test_auto_concentrate_three_or_less_into_one_receiver():
    """3 件或以下集中 1 間（銷量最高那間），不再分散至多間。"""
    for qty in (2, 3):
        df = _df([
            _row("S01", sku=1, sales=0, stock=qty),
            _row("S02", sku=1, sales=9, stock=0),
            _row("S03", sku=1, sales=7, stock=0),
            _row("S04", sku=1, sales=5, stock=0),
        ])
        plan, _, _, sku_df, _, stats, warns = transform_p90d_transfer(
            df, ["S01"], receiver_limit="auto"
        )
        assert _lines(plan) == {("S01", "1", "S02"): qty}
        assert stats["alloc_qty"] == qty and stats["unalloc_qty"] == 0
        assert stats["receiver_limit"] == "auto"
        body = sku_df[sku_df["Brand"] != "總計"].iloc[0]
        assert int(body["實際接收店舖數"]) == 1
        # 自動集中為預期行為，不列「超出上限」warning
        assert not any("超出上限" in w for w in warns)


def test_auto_concentrate_four_to_six_into_two_receivers():
    """4–6 件分 2 間，平均每間 2–3 件。"""
    cases = {
        4: {"S02": 2, "S03": 2},
        5: {"S02": 3, "S03": 2},
        6: {"S02": 3, "S03": 3},
    }
    for qty, expected in cases.items():
        df = _df([
            _row("S01", sku=1, sales=0, stock=qty),
            _row("S02", sku=1, sales=9, stock=0),
            _row("S03", sku=1, sales=7, stock=0),
            _row("S04", sku=1, sales=5, stock=0),
        ])
        plan, _, _, _, _, stats, _ = transform_p90d_transfer(
            df, ["S01"], receiver_limit="auto"
        )
        got = {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()}
        assert got == expected, (qty, got)
        assert stats["alloc_qty"] == qty and stats["unalloc_qty"] == 0


def test_auto_concentrate_scales_with_quantity():
    """7–9 件 3 間、10–12 件 4 間；每間不少於 2 件，不出現 1 件碎片。"""
    cases = {7: 3, 9: 3, 10: 4, 12: 4}
    for qty, n_receivers in cases.items():
        df = _df(
            [_row("S01", sku=1, sales=0, stock=qty)]
            + [_row(f"R{i}", sku=1, sales=s, stock=0)
               for i, s in enumerate([9, 7, 5, 3, 1], 1)]
        )
        plan, _, _, _, _, stats, _ = transform_p90d_transfer(
            df, ["S01"], receiver_limit="auto"
        )
        qtys = [int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()]
        assert len(qtys) == n_receivers, (qty, qtys)
        assert min(qtys) >= 2, (qty, qtys)
        assert max(qtys) <= 4, (qty, qtys)
        assert stats["alloc_qty"] == qty and stats["unalloc_qty"] == 0


def test_auto_concentrate_limited_by_available_receivers():
    """有銷售的接收店不足時全數分配給實際可用的店舖。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=10),
        _row("S02", sku=1, sales=4, stock=0),
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"], receiver_limit="auto")
    assert _lines(plan) == {("S01", "1", "S02"): 10}
    assert stats["alloc_qty"] == 10 and stats["unalloc_qty"] == 0


def test_auto_concentrate_with_receiver_cap():
    """可與「補到 14 日」封頂併用：店數仍按件數集中，每店受 14 日需求限制。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=30),
        _row("S02", sku=1, sales=90, stock=0),
    ])
    plan, _, _, _, _, stats, warns = transform_p90d_transfer(
        df, ["S01"], receiver_limit="auto", receiver_cap=True
    )
    assert _lines(plan) == {("S01", "1", "S02"): 14}
    assert stats["unalloc_qty"] == 16
    assert any("補到 14 日」封頂" in w for w in warns)


def test_allocate_concentrated_invariants():
    assert _allocate_concentrated(10, [9.0, 7.0, 5.0, 3.0]) == [3, 3, 2, 2]
    assert _allocate_concentrated(7, [9.0, 7.0, 5.0]) == [3, 2, 2]
    assert _allocate_concentrated(6, [9.0, 7.0]) == [3, 3]
    assert _allocate_concentrated(3, [9.0]) == [3]
    assert _allocate_concentrated(1, [9.0]) == [1]
    assert _allocate_concentrated(0, [1.0, 2.0]) == [0, 0]
    # 極端銷量差距下仍不出現 1 件碎片
    assert _allocate_concentrated(10, [1000.0, 1.0, 1.0, 1.0]) == [4, 2, 2, 2]
    rng = random.Random(20261112)
    for _ in range(200):
        total = rng.randint(1, 300)
        n = rng.randint(1, min(8, max(1, total)))
        weights = [float(rng.randint(1, 80)) for _ in range(n)]
        alloc = _allocate_concentrated(total, weights)
        assert len(alloc) == n and sum(alloc) == total
        floor = min(2, total // n)
        assert min(alloc) >= floor, (total, n, alloc)


def test_invalid_receiver_limit_rejects_unknown_string():
    df = _df([_row("S01", sku=1, sales=0, stock=5), _row("S02", sku=1, sales=1, stock=0)])
    for bad in ("auto2", "concentrate", 0, -1):
        try:
            transform_p90d_transfer(df, ["S01"], receiver_limit=bad)
        except ValueError as exc:
            assert "集中上限" in str(exc)
        else:
            raise AssertionError(f"expected ValueError for receiver_limit={bad!r}")


def test_auto_concentrate_excel_guide_wording():
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=9, stock=0),
        _row("S03", sku=1, sales=7, stock=0),
    ])
    plan, out_df, in_df, sku_df, mch_df, stats, _ = transform_p90d_transfer(
        df, ["S01"], receiver_limit="auto"
    )
    buf = generate_excel_p90d_transfer(
        plan, out_df, in_df, sku_df, mch_df, stats, receiver_limit="auto"
    )
    wb = load_workbook(buf)
    texts = [
        str(cell.value) for row in wb["說明"].iter_rows() for cell in row if cell.value is not None
    ]
    assert any("接收店舖集中模式" in t for t in texts)
    assert any("按件數自動集中" in t for t in texts)
    assert any("3 件或以下集中 1 間" in t for t in texts)


# 8. 來源檔尾部合計列（Column A 寫 Total）不得計入

def test_total_footer_row_excluded_from_candidates_and_plan():
    """匯出檔的 Total 列（Column A 寫 Total，其餘欄位沿用最後一筆的 Site Code／SKU，
    庫存為全表合計）不得當成一間店舖或一個 SKU 計入候選與轉貨計畫。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=3, stock=0),
        _row("S02", sku=1, sales=0, stock=22471),  # Total 列：與 S02 同店同 SKU
    ])
    df.loc[df.index[-1], "Item_Shop"] = "Total"
    cand = build_transfer_candidates(df)
    assert list(cand["Site Code"]) == ["S01"]
    assert int(cand.iloc[0]["可轉出庫存 (件)"]) == 5
    # 若 Total 列未被剔除，會與 S02 真實列形成重複而停止計算
    plan, _, _, sku_df, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert stats["out_qty"] == 5 and stats["out_skus"] == 1
    assert len(sku_df[sku_df["Brand"] != "總計"]) == 1


def test_applied_filters_footer_row_excluded():
    """Applied filters 註腳列（只有 Item_Shop 有文字、Buyer 空白）亦不計入。"""
    df = _df([
        _row("S01", sku=1, sales=0, stock=5),
        _row("S02", sku=1, sales=3, stock=0),
        {"Item_Shop": "Applied filters: Brand is A", "Buyer": None, "Site Code": "S02",
         "SKU": 1, "Shop Stock Qty (CM)": 999, "Sold Qty (P90D)": 0},
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(df, ["S01"])
    assert _lines(plan) == {("S01", "1", "S02"): 5}
    assert stats["out_qty"] == 5


# 9. 均衡分攤接收店舖（receiver_limit="balanced"）

def test_balanced_receiver_distributes_evenly_despite_sales_gap():
    """銷量差距極大時，均衡分攤仍將貨量平均分派給所有有銷售的 RF 接收店，避免單一高銷店被罰。"""
    df = _df([
        {**_row("S01", sku=1, sales=0, stock=10), "RP Type": "ND"},
        _row("S02", sku=1, sales=100, stock=0),
        _row("S03", sku=1, sales=10, stock=0),
        _row("S04", sku=1, sales=1, stock=0),
        {**_row("S05", sku=1, sales=50, stock=0), "RP Type": "ND"},  # ND 店不得接收
        _row("S06", sku=1, sales=0, stock=0),   # 零銷售店不得接收
    ])
    plan, _, _, sku_df, _, stats, warns = transform_p90d_transfer(
        df, ["S01"], receiver_limit="balanced"
    )
    got = {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()}
    # 10 件分給 3 間有銷售 RF 店 → 4, 3, 3（差異最多 1 件，餘數給銷量最高者 S02）
    assert got == {"S02": 4, "S03": 3, "S04": 3}
    assert "S05" not in got and "S06" not in got
    assert stats["alloc_qty"] == 10 and stats["unalloc_qty"] == 0
    assert stats["receiver_limit"] == "balanced"
    assert not any("超出上限" in w for w in warns)


def test_balanced_receiver_with_14d_cap():
    """均衡分攤可與「補到 14 日」封頂併用：小店到頂後，餘量在尚有空間的店舖之間均分。"""
    df = _df([
        {**_row("S01", sku=1, sales=0, stock=10), "RP Type": "ND"},
        _row("S02", sku=1, sales=90, stock=0),  # 14日需求 = 14
        _row("S03", sku=1, sales=90, stock=0),  # 14日需求 = 14
        _row("S04", sku=1, sales=6, stock=0),   # 14日需求 = ceil(6/90*14) = 1
    ])
    plan, _, _, _, _, stats, _ = transform_p90d_transfer(
        df, ["S01"], receiver_limit="balanced", receiver_cap=True
    )
    got = {r["接收 Site Code"]: int(r["轉貨數量 (件)"]) for _, r in plan.iterrows()}
    assert got == {"S02": 5, "S03": 4, "S04": 1}
    assert stats["alloc_qty"] == 10 and stats["unalloc_qty"] == 0


def test_balanced_receiver_label():
    assert "均衡分攤" in receiver_limit_label("balanced")
