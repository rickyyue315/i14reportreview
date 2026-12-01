"""P90D 0 Sales Review(Shop回覆) 新增「Block 數統計」工作表的驗證測試。

覆蓋：待退明細只收 P90D 0 Sales 狀態、全數待退列會列於統計但被主表剔除、
按 SKU 彙總與排序、總計列、來源缺欄時不輸出工作表、Excel 多頁結構。
"""
import warnings
warnings.filterwarnings("ignore")
import pandas as pd
from openpyxl import load_workbook
from transformer import (
    transform_overstock_p90d,
    generate_excel_overstock_p90d,
    _build_op90d_blocked_by_sku,
    _build_op90d_by_sku,
    _OP90D_BLOCKED_COLUMNS,
    _OP90D_BLOCKED_SHEET,
)

BASE = {
    "Buyer": "B1", "Brand": "A", "SKU": 1,
    "Item_Shop": "Prod-S01-ShopHK", "Site Code": "S01", "OM": "OM1",
    "Shop Nature": "Mix", "RP Type": "RF", "Item Status": "正常",
    "Adj. SST": "SST1", "Vendor MC": "V1", "Adj. MCH1": "01 - SKIN CARE",
    "Shop Stock Status": "Overstock (P90D 0 Sales)",
    "Supply Source": "Warehouse",
    "Item Class": "D",
    "Adj. Safety Stock": 3.0,
    "Shop Stock Qty (CM)": 5.0, "Shop Stock Qty (LM)": 4.0,
    "Sold Qty (P90D)": 0.0, "Sold Qty (M-2)": 0.0,
    "Sold Qty (M-1)": 0.0, "Sold Qty (CM - MTD)": 0.0,
    "Excess Stock Qty": 2.0, "Shop On Order PO Qty (CM)": 0.0,
    "Shop Stock Value (CM)": 500.0, "Excess Stock Value": 100.0,
}


def _row(**kw):
    r = dict(BASE)
    r.update(kw)
    return r


def _df(rows):
    return pd.DataFrame([_row(**r) for r in rows])


def _transform(df):
    extra = {}
    raw, by_shop, top10, by_nature, by_om, warnings = transform_overstock_p90d(
        df, extra_outputs=extra
    )
    return raw, extra.get("blocked_by_sku"), warnings


def _data_rows(blocked):
    return blocked[blocked["SKU"].astype(str).str.strip() != "總計"]


# ── 1. 按 SKU 彙總 ──────────────────────────────────────────────────────
def test_blocked_by_sku_aggregates_shops_and_quantities():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 4.0},
        {"SKU": 1, "Site Code": "S01", "Item_Shop": "Prod-S01-ShopHK",
         "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 4.0},  # 同店同 SKU 另一列
        {"SKU": 1, "Site Code": "S02", "Item_Shop": "Prod-S02-ShopKL",
         "Shop Stock Qty (CM)": 5.0, "Shop Blocked Qty (CM)": 5.0},  # 全數待退
        {"SKU": 2, "Site Code": "S01", "Shop Stock Qty (CM)": 3.0, "Shop Blocked Qty (CM)": 1.0},
    ])
    _, blocked, _ = _transform(df)
    rows = _data_rows(blocked)
    assert list(rows["SKU"]) == ["1", "2"]
    sku1 = rows.iloc[0]
    assert int(sku1["出現店舖數"]) == 2
    assert int(sku1["P90D 0 Sales 行數"]) == 3
    assert int(sku1["Shop Blocked Qty (CM) 總數"]) == 13  # 4+4+5
    assert int(sku1["待退後 Shop Stock Qty (CM) 總數"]) == 6 + 6 + 0
    assert int(sku1["全數待退店舖數"]) == 1
    sku2 = rows.iloc[1]
    assert int(sku2["Shop Blocked Qty (CM) 總數"]) == 1
    assert int(sku2["全數待退店舖數"]) == 0
    assert list(blocked.columns) == _OP90D_BLOCKED_COLUMNS


def test_total_row_sums_all_blocked():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 4.0},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "Prod-S02-ShopKL",
         "Shop Stock Qty (CM)": 8.0, "Shop Blocked Qty (CM)": 3.0},
    ])
    _, blocked, _ = _transform(df)
    total = blocked.iloc[-1]
    assert total["SKU"] == "總計"
    assert int(total["Shop Blocked Qty (CM) 總數"]) == 7
    assert int(total["出現店舖數"]) == 2
    assert pd.isna(total["排名"])


def test_sorted_by_blocked_qty_desc():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 1.0},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "Prod-S02-ShopKL",
         "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 9.0},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "Prod-S03-ShopNT",
         "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 5.0},
    ])
    _, blocked, _ = _transform(df)
    assert list(_data_rows(blocked)["SKU"]) == ["2", "3", "1"]
    assert list(_data_rows(blocked)["排名"]) == [1, 2, 3]


# ── 2. 範圍：只計 P90D 0 Sales 狀態 ─────────────────────────────────────
def test_only_p90d_status_counted():
    df = _df([
        {"SKU": 1, "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 4.0},
        {"SKU": 2, "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 6.0,
         "Shop Stock Status": "Normal"},  # 非 P90D 0 Sales → 不計
        {"SKU": 3, "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 2.0,
         "Shop Stock Status": "Overstock (>2*Monthly Sold Qty & >2pcs)"},
    ])
    _, blocked, _ = _transform(df)
    assert list(_data_rows(blocked)["SKU"]) == ["1"]
    assert int(_data_rows(blocked).iloc[0]["Shop Blocked Qty (CM) 總數"]) == 4


def test_zero_blocked_not_listed():
    df = _df([
        {"SKU": 1, "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 0.0},
        {"SKU": 2, "Shop Stock Qty (CM)": 10.0},
    ])
    raw, blocked, _ = _transform(df)
    assert len(raw) == 2  # 主表照常收錄
    assert blocked.empty  # 沒有待退列 → 空表
    assert list(blocked.columns) == _OP90D_BLOCKED_COLUMNS


# ── 3. 全數待退：主表剔除、統計保留 ─────────────────────────────────────
def test_fully_blocked_listed_but_excluded_from_raw():
    df = _df([
        {"SKU": 1, "Shop Stock Qty (CM)": 5.0, "Shop Blocked Qty (CM)": 5.0},
    ])
    raw, blocked, warnings = _transform(df)
    assert raw.empty  # 扣減後 CM = 0 → 主表剔除
    rows = _data_rows(blocked)
    assert list(rows["SKU"]) == ["1"]
    assert int(rows.iloc[0]["Shop Blocked Qty (CM) 總數"]) == 5
    assert int(rows.iloc[0]["待退後 Shop Stock Qty (CM) 總數"]) == 0
    assert int(rows.iloc[0]["全數待退店舖數"]) == 1
    assert any("Block 數統計" in w for w in warnings)


def test_blocked_bigger_than_stock_clipped():
    df = _df([
        {"SKU": 1, "Shop Stock Qty (CM)": 3.0, "Shop Blocked Qty (CM)": 5.0},
    ])
    _, blocked, _ = _transform(df)
    row = _data_rows(blocked).iloc[0]
    assert int(row["Shop Blocked Qty (CM) 總數"]) == 5
    assert int(row["待退後 Shop Stock Qty (CM) 總數"]) == 0
    assert int(row["全數待退店舖數"]) == 1


# ── 4. 缺欄與相容性 ────────────────────────────────────────────────────
def test_missing_blocked_column_returns_empty():
    df = _df([{"SKU": 1, "Shop Stock Qty (CM)": 10.0}])
    assert "Shop Blocked Qty (CM)" not in df.columns
    raw, blocked, _ = _transform(df)
    assert len(raw) == 1
    assert blocked.empty
    assert list(blocked.columns) == _OP90D_BLOCKED_COLUMNS


def test_builder_accepts_none():
    assert _build_op90d_blocked_by_sku(None).empty
    assert list(_build_op90d_blocked_by_sku(None).columns) == _OP90D_BLOCKED_COLUMNS


def test_extra_outputs_keeps_six_return_values():
    df = _df([{"SKU": 1, "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 2.0}])
    result = transform_overstock_p90d(df)
    assert len(result) == 6
    assert not any(isinstance(v, dict) for v in result)


# ── 5. Excel 結構 ──────────────────────────────────────────────────────
def test_excel_has_blocked_sheet():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Stock Qty (CM)": 10.0, "Shop Blocked Qty (CM)": 4.0},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "Prod-S02-ShopKL",
         "Shop Stock Qty (CM)": 8.0, "Shop Blocked Qty (CM)": 3.0},
    ])
    extra = {}
    raw, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df, extra_outputs=extra)
    by_sku = _build_op90d_by_sku(raw)
    buf = generate_excel_overstock_p90d(
        by_shop, top10, by_nature, by_om,
        None, by_sku=by_sku, blocked_by_sku=extra["blocked_by_sku"],
    )
    wb = load_workbook(buf)
    assert _OP90D_BLOCKED_SHEET in wb.sheetnames
    ws = wb[_OP90D_BLOCKED_SHEET]
    headers = [c.value for c in ws[1]]
    assert headers == _OP90D_BLOCKED_COLUMNS
    assert ws.max_row == 4  # 表頭 + 兩個 SKU + 總計
    for h in headers:
        lowered = str(h).lower()
        assert "value" not in lowered and "cogs" not in lowered


def test_excel_omits_blocked_sheet_when_empty():
    df = _df([{"SKU": 1, "Shop Stock Qty (CM)": 10.0}])
    extra = {}
    raw, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df, extra_outputs=extra)
    buf = generate_excel_overstock_p90d(
        by_shop, top10, by_nature, by_om,
        None, blocked_by_sku=extra["blocked_by_sku"],
    )
    wb = load_workbook(buf)
    assert _OP90D_BLOCKED_SHEET not in wb.sheetnames
