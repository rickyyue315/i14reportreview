"""Validation tests for P90D 0 Sales Review(Shop回覆).

覆蓋：狀態篩選、MAKE UP 分類、店舖統計、Top 10、Nature／OM 分佈、
By SKU、By Buyer、不輸出 Value／COGS／GP 欄位、Excel 多頁結構。
"""
import warnings
warnings.filterwarnings("ignore")
import pandas as pd
from io import BytesIO
from openpyxl import load_workbook
from transformer import (
    transform_overstock_p90d,
    generate_excel_overstock_p90d,
    _build_op90d_by_sku,
    _build_op90d_top_no_sales_sku,
    _build_op90d_by_buyer,
    _OP90D_BY_BUYER_COLUMNS,
    _OP90D_BY_SKU_COLUMNS,
    _OP90D_TOP_NO_SALES_COLUMNS,
    _OP90D_TOP_NO_SALES_SHEET,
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


def _no_banned(df):
    import re
    for c in df.columns:
        lowered = str(c).lower()
        assert "value" not in lowered, c
        assert "cogs" not in lowered, c
        assert re.search(r"\bgp\b", lowered) is None, c


# ── 1. 狀態篩選 ──────────────────────────────────────────────────────────
def test_filter_only_overstock_p90d_status():
    df = _df([
        {"SKU": 1},  # 符合
        {"SKU": 2, "Shop Stock Status": " Overstock (P90D 0 Sales) "},  # 前後空格 → 符合
        {"SKU": 3, "Shop Stock Status": "Normal"},  # 排除
        {"SKU": 4, "Shop Stock Status": "Overstock (>2*Monthly Sold Qty & >2pcs)"},  # 排除
        {"SKU": 5, "Shop Stock Status": None},  # 排除
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    assert set(raw["SKU"].astype(str)) == {"1", "2"}


def test_filter_requires_lm_stock():
    import numpy as np
    df = _df([
        {"SKU": 1, "Shop Stock Qty (LM)": 4.0},  # 符合
        {"SKU": 2, "Shop Stock Qty (LM)": 0.0},  # LM 為 0 → 排除
        {"SKU": 3, "Shop Stock Qty (LM)": np.nan},  # LM 空白視為 0 → 排除
        {"SKU": 4, "Shop Stock Qty (LM)": -1.0},  # LM 負數 → 排除
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    assert list(raw["SKU"].astype(str)) == ["1"]


def test_empty_result_warning():
    df = _df([{"SKU": 1, "Shop Stock Status": "Normal"}])
    raw, by_shop, top10, by_nature, by_om, warnings = transform_overstock_p90d(df)
    assert raw.empty
    assert by_shop.empty and top10.empty and by_nature.empty and by_om.empty
    assert any("P90D 0 Sales" in w for w in warnings)


def test_missing_required_columns_rejected():
    for col in ("Site Code", "Shop Stock Qty (CM)", "Shop Stock Qty (LM)", "Adj. MCH1"):
        df = _df([{"SKU": 1}]).drop(columns=[col])
        try:
            transform_overstock_p90d(df)
        except ValueError as e:
            assert col in str(e)
        else:
            raise AssertionError(f"缺少 {col} 時應拋出 ValueError")


# ── 2. MAKE UP 分類 ──────────────────────────────────────────────────────
def test_makeup_classification():
    df = _df([
        {"SKU": 1, "Adj. MCH1": "02 - MAKE UP"},
        {"SKU": 2, "Adj. MCH1": " 02 - MAKE UP "},
        {"SKU": 3, "Adj. MCH1": "01 - SKIN CARE"},
        {"SKU": 4, "Adj. MCH1": None},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_sku = dict(zip(raw["SKU"].astype(str), raw["MAKE UP 分類"]))
    assert by_sku == {"1": "MAKE UP", "2": "MAKE UP", "3": "Non-MAKE UP", "4": "Non-MAKE UP"}


# ── 3. By Shop ───────────────────────────────────────────────────────────
def test_by_shop_counts_and_totals():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 1, "Site Code": "S01", "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 10.0},  # 同 SKU 重複列
        {"SKU": 2, "Site Code": "S01", "Adj. MCH1": "01 - SKIN CARE", "Shop Stock Qty (CM)": 5.0},
        {"SKU": 3, "Site Code": "S02", "Item_Shop": "Prod-S02-ShopKL",
         "OM": "OM2", "Shop Nature": "Tourist", "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 7.0},
    ])
    _, by_shop, _, _, _, _ = transform_overstock_p90d(df)
    assert list(by_shop.columns) == [
        "Site Code", "Shop Name", "OM", "Shop Nature", "P90D 0 Sales SKU 總數",
        "Shop Stock Qty (CM) 總數",
        "MAKE UP SKU 數", "MAKE UP Shop Stock Qty (CM) 總數",
        "Non-MAKE UP SKU 數", "Non-MAKE UP Shop Stock Qty (CM) 總數",
    ]
    s01 = by_shop[by_shop["Site Code"] == "S01"].iloc[0]
    assert int(s01["P90D 0 Sales SKU 總數"]) == 2  # SKU 1、2（已刪除重複）
    assert int(s01["MAKE UP SKU 數"]) == 1
    assert int(s01["Non-MAKE UP SKU 數"]) == 1
    assert int(s01["Shop Stock Qty (CM) 總數"]) == 25  # 未刪除重複加總
    assert int(s01["MAKE UP Shop Stock Qty (CM) 總數"]) == 20  # SKU 1 兩列
    assert int(s01["Non-MAKE UP Shop Stock Qty (CM) 總數"]) == 5
    total = by_shop[by_shop["Site Code"] == "總計"].iloc[0]
    assert int(total["P90D 0 Sales SKU 總數"]) == 3
    assert int(total["MAKE UP SKU 數"]) == 2
    assert int(total["Non-MAKE UP SKU 數"]) == 1
    assert int(total["Shop Stock Qty (CM) 總數"]) == 32
    assert int(total["MAKE UP Shop Stock Qty (CM) 總數"]) == 27
    assert int(total["Non-MAKE UP Shop Stock Qty (CM) 總數"]) == 5
    sites = list(by_shop["Site Code"])
    assert sites[-1] == "總計"
    _no_banned(by_shop)


# ── 4. Top 10 ────────────────────────────────────────────────────────────
def test_top10_per_shop_limit_and_rank():
    rows = [{"SKU": i, "Shop Stock Qty (CM)": float(i)} for i in range(1, 13)]
    df = _df(rows)
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    assert len(top10) == 10
    assert list(top10["店內庫存排名"]) == list(range(1, 11))
    assert list(top10["Shop Stock Qty (CM)"]) == [12.0, 11.0, 10.0, 9.0, 8.0, 7.0, 6.0, 5.0, 4.0, 3.0]
    assert (top10["店舖回覆"] == "").all()
    assert "MAKE UP 分類" in top10.columns and "Adj. MCH1" in top10.columns
    _no_banned(top10)


def test_top10_columns_supply_lm_no_status_excess():
    df = _df([{"SKU": 1}])
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    cols = list(top10.columns)
    assert "Supply Source" in cols
    assert "Shop Stock Status" not in cols  # 全表皆為 P90D 0 Sales 狀態，無需顯示
    assert "Excess Stock Qty" not in cols
    assert "Shop Stock Qty (LM)" in cols
    assert cols.index("Shop Stock Qty (LM)") < cols.index("Shop Stock Qty (CM)")
    assert "Shop Stock Qty (LLM)" not in cols  # 舊檔無 LLM 欄 → 不輸出
    assert list(top10["Supply Source"]) == ["Warehouse"]


def test_top10_shows_llm_before_lm_when_present():
    # 來源有 LLM 欄時輸出三個月快照，次序 LLM → LM → CM
    df = _df([{"SKU": 1, "Shop Stock Qty (LLM)": 7.0}])
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    cols = list(top10.columns)
    assert cols.index("Shop Stock Qty (LLM)") < cols.index("Shop Stock Qty (LM)") < cols.index("Shop Stock Qty (CM)")
    assert float(top10["Shop Stock Qty (LLM)"].iloc[0]) == 7.0


def test_top10_safety_after_rp_type():
    df = _df([{"SKU": 1}])
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    cols = list(top10.columns)
    assert "Adj. Safety Stock" in cols and "RP Type" in cols
    assert cols.index("Adj. Safety Stock") == cols.index("RP Type") + 1


def test_top10_multi_shop():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Stock Qty (CM)": 9.0},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "P-S02-KL", "Shop Stock Qty (CM)": 3.0},
    ])
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    assert len(top10) == 2
    assert set(top10["Site Code"]) == {"S01", "S02"}


def test_top10_excludes_makeup():
    rows = [{"SKU": i, "Shop Stock Qty (CM)": float(100 + i),
             "Adj. MCH1": "02 - MAKE UP"} for i in range(1, 6)]
    rows += [{"SKU": i, "Shop Stock Qty (CM)": float(i),
              "Adj. MCH1": "01 - SKIN CARE"} for i in range(6, 12)]
    df = _df(rows)
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    assert len(top10) == 6  # 只取 Non-MAKE UP（庫存較低的 6 列）
    assert (top10["MAKE UP 分類"] == "Non-MAKE UP").all()
    assert list(top10["Shop Stock Qty (CM)"]) == [11.0, 10.0, 9.0, 8.0, 7.0, 6.0]
    assert list(top10["店內庫存排名"]) == [1, 2, 3, 4, 5, 6]


def test_top10_all_makeup_returns_empty():
    df = _df([{"SKU": 1, "Adj. MCH1": "02 - MAKE UP"}])
    _, _, top10, _, _, _ = transform_overstock_p90d(df)
    assert top10.empty


def test_top10_include_makeup_option():
    rows = [{"SKU": i, "Shop Stock Qty (CM)": float(100 + i),
             "Adj. MCH1": "02 - MAKE UP"} for i in range(1, 6)]
    rows += [{"SKU": i, "Shop Stock Qty (CM)": float(i),
              "Adj. MCH1": "01 - SKIN CARE"} for i in range(6, 12)]
    df = _df(rows)
    _, _, top10, _, _, _ = transform_overstock_p90d(df, include_makeup=True)
    assert len(top10) == 10  # 勾選後一併計算 MAKE UP（庫存最高的 10 列）
    assert set(top10["MAKE UP 分類"]) == {"MAKE UP", "Non-MAKE UP"}
    assert list(top10["Shop Stock Qty (CM)"])[:5] == [105.0, 104.0, 103.0, 102.0, 101.0]
    assert list(top10["店內庫存排名"]) == list(range(1, 11))


# ── 5. Nature／OM 分佈 ───────────────────────────────────────────────────
def test_nature_and_om_distribution():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Nature": "Tourist", "OM": "OM1",
         "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 6.0},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "P-S02-KL", "Shop Nature": "Mix", "OM": "OM1",
         "Shop Stock Qty (CM)": 4.0},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "P-S03-NT", "Shop Nature": "Non Tourist", "OM": "OM2",
         "Shop Stock Qty (CM)": 2.0},
    ])
    _, _, _, by_nature, by_om, _ = transform_overstock_p90d(df)
    assert set(by_nature[by_nature["Shop Nature"] != "總計"]["Shop Nature"]) == {"Tourist", "Mix", "Non Tourist"}
    n_total = by_nature[by_nature["Shop Nature"] == "總計"].iloc[0]
    assert int(n_total["P90D 0 Sales 行數"]) == 3
    assert int(n_total["MAKE UP SKU 數"]) == 1
    assert int(n_total["Non-MAKE UP SKU 數"]) == 2
    assert int(n_total["涉及店舖數"]) == 3
    assert set(by_om[by_om["OM"] != "總計"]["OM"]) == {"OM1", "OM2"}
    o_total = by_om[by_om["OM"] == "總計"].iloc[0]
    assert int(o_total["P90D 0 Sales 行數"]) == 3
    assert int(o_total["Shop Stock Qty (CM) 總數"]) == 12
    _no_banned(by_nature)
    _no_banned(by_om)


# ── 5b. 分類維度：Item Class／MCH1 ─────────────────────────────────────────
def test_breakdown_item_class_by_shop():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Item Class": "A1", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 2, "Site Code": "S01", "Item Class": "B", "Shop Stock Qty (CM)": 5.0},
        {"SKU": 3, "Site Code": "S01", "Item Class": "B", "Shop Stock Qty (CM)": 4.0},
        {"SKU": 4, "Site Code": "S02", "Item_Shop": "P-S02-KL",
         "Item Class": "D", "Shop Stock Qty (CM)": 7.0},
    ])
    _, by_shop, _, by_nature, by_om, warnings = transform_overstock_p90d(df, breakdown="item_class")
    assert list(by_shop.columns) == [
        "Site Code", "Shop Name", "OM", "Shop Nature", "P90D 0 Sales SKU 總數",
        "Shop Stock Qty (CM) 總數",
        "A1 SKU 數", "A1 Shop Stock Qty (CM) 總數",
        "B SKU 數", "B Shop Stock Qty (CM) 總數",
        "D SKU 數", "D Shop Stock Qty (CM) 總數",
    ]
    s01 = by_shop[by_shop["Site Code"] == "S01"].iloc[0]
    assert int(s01["P90D 0 Sales SKU 總數"]) == 3
    assert int(s01["A1 SKU 數"]) == 1
    assert int(s01["B SKU 數"]) == 2
    assert int(s01["D SKU 數"]) == 0
    assert int(s01["A1 Shop Stock Qty (CM) 總數"]) == 10
    assert int(s01["B Shop Stock Qty (CM) 總數"]) == 9
    assert int(s01["D Shop Stock Qty (CM) 總數"]) == 0
    assert int(s01["Shop Stock Qty (CM) 總數"]) == 19
    total = by_shop[by_shop["Site Code"] == "總計"].iloc[0]
    assert int(total["P90D 0 Sales SKU 總數"]) == 4
    assert int(total["D SKU 數"]) == 1
    assert int(total["D Shop Stock Qty (CM) 總數"]) == 7
    assert "MAKE UP SKU 數" not in by_shop.columns
    assert list(by_nature.columns)[4:-1] == ["A1 SKU 數", "B SKU 數", "D SKU 數"]
    assert list(by_om.columns)[4:-1] == ["A1 SKU 數", "B SKU 數", "D SKU 數"]
    assert not warnings  # 無空白 Item Class，不應有提示
    _no_banned(by_shop)
    _no_banned(by_nature)
    _no_banned(by_om)


def test_breakdown_item_class_blank_group_and_warning():
    df = _df([
        {"SKU": 1, "Item Class": "C"},
        {"SKU": 2, "Item Class": None},
    ])
    _, by_shop, _, _, _, warnings = transform_overstock_p90d(df, breakdown="item_class")
    assert list(by_shop.columns)[6:] == [
        "C SKU 數", "C Shop Stock Qty (CM) 總數",
        "空白 SKU 數", "空白 Shop Stock Qty (CM) 總數",
    ]
    assert int(by_shop[by_shop["Site Code"] == "總計"]["空白 SKU 數"].iloc[0]) == 1
    assert any("空白" in w for w in warnings)


def test_breakdown_mch1_sorted_columns():
    df = _df([
        {"SKU": 1, "Adj. MCH1": "03 - FRAGRANCE"},
        {"SKU": 2, "Adj. MCH1": "01 - SKIN CARE"},
        {"SKU": 3, "Adj. MCH1": "02 - MAKE UP"},
    ])
    _, by_shop, _, by_nature, by_om, _ = transform_overstock_p90d(df, breakdown="mch1")
    assert list(by_shop.columns)[6:] == [
        "01 - SKIN CARE SKU 數", "01 - SKIN CARE Shop Stock Qty (CM) 總數",
        "02 - MAKE UP SKU 數", "02 - MAKE UP Shop Stock Qty (CM) 總數",
        "03 - FRAGRANCE SKU 數", "03 - FRAGRANCE Shop Stock Qty (CM) 總數",
    ]
    total = by_shop[by_shop["Site Code"] == "總計"].iloc[0]
    assert int(total["02 - MAKE UP SKU 數"]) == 1
    assert int(total["02 - MAKE UP Shop Stock Qty (CM) 總數"]) == 5
    assert int(total["Shop Stock Qty (CM) 總數"]) == 15
    assert int(total["P90D 0 Sales SKU 總數"]) == 3
    n_total = by_nature[by_nature["Shop Nature"] == "總計"].iloc[0]
    assert int(n_total["01 - SKIN CARE SKU 數"]) == 1
    o_total = by_om[by_om["OM"] == "總計"].iloc[0]
    assert int(o_total["03 - FRAGRANCE SKU 數"]) == 1
    _no_banned(by_shop)


def test_breakdown_invalid_falls_back_to_makeup():
    df = _df([{"SKU": 1, "Adj. MCH1": "02 - MAKE UP"}])
    _, by_shop, _, by_nature, _, _ = transform_overstock_p90d(df, breakdown="unknown_dim")
    assert "MAKE UP SKU 數" in by_shop.columns
    assert "Non-MAKE UP SKU 數" in by_nature.columns


def test_breakdown_item_class_missing_column_raises():
    df = _df([{"SKU": 1}]).drop(columns=["Item Class"])
    try:
        transform_overstock_p90d(df, breakdown="item_class")
    except ValueError as e:
        assert "Item Class" in str(e)
    else:
        raise AssertionError("缺少 Item Class 時應拋出 ValueError")


# ── 5d. 分類維度：MAKE UP × 次分類（交叉維度） ──────────────────────────────
def test_breakdown_makeup_item_by_shop():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Item Class": "A1", "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 2, "Site Code": "S01", "Item Class": "D", "Adj. MCH1": "01 - SKIN CARE", "Shop Stock Qty (CM)": 5.0},
        {"SKU": 3, "Site Code": "S02", "Item_Shop": "P-S02-KL", "Item Class": "B",
         "Adj. MCH1": "03 - FRAGRANCE", "Shop Stock Qty (CM)": 7.0},
    ])
    _, by_shop, _, by_nature, by_om, warnings = transform_overstock_p90d(df, breakdown="makeup_item")
    assert list(by_shop.columns) == [
        "Site Code", "Shop Name", "OM", "Shop Nature", "MAKE UP 分類", "P90D 0 Sales SKU 總數",
        "A1 SKU 數", "B SKU 數", "D SKU 數",
        "小計 SKU 數", "Shop Stock Qty (CM) 總數",
    ]
    # 每個店舖按 MAKE UP 在前、Non-MAKE UP 在後逐列
    s01 = by_shop[by_shop["Site Code"] == "S01"]
    assert list(s01["MAKE UP 分類"]) == ["MAKE UP", "Non-MAKE UP"]
    mk = s01.iloc[0]
    assert int(mk["A1 SKU 數"]) == 1
    assert int(mk["D SKU 數"]) == 0
    assert int(mk["小計 SKU 數"]) == 1
    nm = s01.iloc[1]
    assert int(nm["D SKU 數"]) == 1
    assert int(nm["小計 SKU 數"]) == 1
    # 店舖總數為店舖層級，兩列相同
    assert list(s01["P90D 0 Sales SKU 總數"]) == [2, 2]
    # S02 無 MAKE UP 資料 → 不列空列
    s02 = by_shop[by_shop["Site Code"] == "S02"]
    assert list(s02["MAKE UP 分類"]) == ["Non-MAKE UP"]
    assert int(s02.iloc[0]["B SKU 數"]) == 1
    # 總計按主分類兩列
    totals = by_shop[by_shop["Site Code"] == "總計"]
    assert list(totals["MAKE UP 分類"]) == ["MAKE UP", "Non-MAKE UP"]
    assert int(totals.iloc[0]["A1 SKU 數"]) == 1
    assert int(totals.iloc[1]["小計 SKU 數"]) == 2
    assert not warnings
    # 分佈表同為長表：主分類逐列
    assert list(by_nature.columns)[4:-2] == ["A1 SKU 數", "B SKU 數", "D SKU 數"]
    assert set(by_nature["MAKE UP 分類"]) == {"MAKE UP", "Non-MAKE UP"}
    assert list(by_om.columns)[4:-2] == ["A1 SKU 數", "B SKU 數", "D SKU 數"]
    _no_banned(by_shop)
    _no_banned(by_nature)
    _no_banned(by_om)


def test_breakdown_makeup_mch1_by_shop():
    df = _df([
        {"SKU": 1, "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 2, "Adj. MCH1": "03 - FRAGRANCE", "Shop Stock Qty (CM)": 5.0},
    ])
    _, by_shop, _, _, _, _ = transform_overstock_p90d(df, breakdown="makeup_mch1")
    assert list(by_shop.columns)[6:-2] == ["02 - MAKE UP SKU 數", "03 - FRAGRANCE SKU 數"]
    mk = by_shop[by_shop["MAKE UP 分類"] == "MAKE UP"].iloc[0]
    assert int(mk["02 - MAKE UP SKU 數"]) == 1
    assert int(mk["03 - FRAGRANCE SKU 數"]) == 0
    assert int(mk["小計 SKU 數"]) == 1
    nm = by_shop[by_shop["MAKE UP 分類"] == "Non-MAKE UP"].iloc[0]
    assert int(nm["03 - FRAGRANCE SKU 數"]) == 1
    assert int(nm["小計 SKU 數"]) == 1
    _no_banned(by_shop)


def test_breakdown_makeup_item_missing_item_class_raises():
    df = _df([{"SKU": 1}]).drop(columns=["Item Class"])
    try:
        transform_overstock_p90d(df, breakdown="makeup_item")
    except ValueError as e:
        assert "Item Class" in str(e)
    else:
        raise AssertionError("缺少 Item Class 時應拋出 ValueError")


def test_breakdown_makeup_mch1_blank_group_and_warning():
    df = _df([
        {"SKU": 1, "Adj. MCH1": None},
        {"SKU": 2, "Adj. MCH1": "01 - SKIN CARE"},
    ])
    _, by_shop, _, _, _, warnings = transform_overstock_p90d(df, breakdown="makeup_mch1")
    assert "空白 SKU 數" in by_shop.columns
    nm_total = by_shop[(by_shop["Site Code"] == "總計") & (by_shop["MAKE UP 分類"] == "Non-MAKE UP")].iloc[0]
    assert int(nm_total["空白 SKU 數"]) == 1
    assert int(nm_total["小計 SKU 數"]) == 2
    assert any("Adj. MCH1" in w for w in warnings)


def test_breakdown_makeup_item_single_primary_only_one_row():
    # 全部資料皆為 MAKE UP：每店一列＋總計一列，不產生全零的 Non-MAKE UP 列
    df = _df([{"SKU": 1, "Adj. MCH1": "02 - MAKE UP", "Item Class": "A1"}])
    _, by_shop, _, _, _, _ = transform_overstock_p90d(df, breakdown="makeup_item")
    assert list(by_shop["Site Code"]) == ["S01", "總計"]
    assert list(by_shop["MAKE UP 分類"]) == ["MAKE UP", "MAKE UP"]
    assert int(by_shop.iloc[0]["A1 SKU 數"]) == 1


def test_breakdown_makeup_item_excel_single_row_header():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Item Class": "A1", "Adj. MCH1": "02 - MAKE UP", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 2, "Site Code": "S01", "Item Class": "D", "Adj. MCH1": "01 - SKIN CARE", "Shop Stock Qty (CM)": 5.0},
    ])
    _, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df, breakdown="makeup_item")
    buf = generate_excel_overstock_p90d(by_shop, top10, by_nature, by_om, None)
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    ws = wb["By Shop"]
    # 單行表頭（樞紐長表），資料由第 2 行開始，無合併儲存格
    assert [c.value for c in ws[1]][:6] == [
        "Site Code", "Shop Name", "OM", "Shop Nature", "MAKE UP 分類", "P90D 0 Sales SKU 總數",
    ]
    assert "小計 SKU 數" in [c.value for c in ws[1]]
    assert ws.cell(row=2, column=1).value == "S01"
    assert len(list(ws.merged_cells.ranges)) == 0


# ── 6. Excel 結構 ────────────────────────────────────────────────────────
def test_excel_four_sheets_no_banned_headers():
    df = _df([
        {"SKU": 1, "Adj. MCH1": "02 - MAKE UP"},
        {"SKU": 2},
    ])
    _, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df)
    buf = generate_excel_overstock_p90d(by_shop, top10, by_nature, by_om, None)
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    assert wb.sheetnames == ["By Shop", "店舖90日零銷售Top 10 SKU回覆", "By Nature", "By OM"]
    import re
    for ws in wb.worksheets:
        for cell in ws[1]:
            if cell.value:
                lowered = str(cell.value).lower()
                assert "value" not in lowered, cell.value
                assert "cogs" not in lowered, cell.value
                assert re.search(r"\bgp\b", lowered) is None, cell.value


def test_excel_empty_result_still_four_sheets():
    df = _df([{"SKU": 1, "Shop Stock Status": "Normal"}])
    _, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df)
    buf = generate_excel_overstock_p90d(by_shop, top10, by_nature, by_om, None)
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    assert wb.sheetnames == ["By Shop", "店舖90日零銷售Top 10 SKU回覆", "By Nature", "By OM"]


def test_excel_breakdown_dynamic_headers():
    df = _df([
        {"SKU": 1, "Item Class": "A1", "Adj. MCH1": "02 - MAKE UP"},
        {"SKU": 2, "Item Class": "D", "Adj. MCH1": "01 - SKIN CARE"},
    ])
    _, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df, breakdown="item_class")
    buf = generate_excel_overstock_p90d(by_shop, top10, by_nature, by_om, None)
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    assert [c.value for c in wb["By Shop"][1]] == [
        "Site Code", "Shop Name", "OM", "Shop Nature", "P90D 0 Sales SKU 總數",
        "Shop Stock Qty (CM) 總數",
        "A1 SKU 數", "A1 Shop Stock Qty (CM) 總數",
        "D SKU 數", "D Shop Stock Qty (CM) 總數",
    ]
    assert [c.value for c in wb["By Nature"][1]][4:-1] == ["A1 SKU 數", "D SKU 數"]


# ── 7. By Buyer ──────────────────────────────────────────────────────────
def test_by_buyer_counts_sort_and_totals():
    df = _df([
        {"SKU": 1, "Buyer": "B1", "Site Code": "S01", "Shop Stock Qty (CM)": 10.0},
        {"SKU": 2, "Buyer": "B1", "Site Code": "S02", "Item_Shop": "P-S02-KL",
         "Shop Stock Qty (CM)": 5.0},
        {"SKU": 2, "Buyer": "B1", "Site Code": "S02", "Item_Shop": "P-S02-KL",
         "Shop Stock Qty (CM)": 5.0},  # 同 SKU 同店重複列
        {"SKU": 3, "Buyer": "B2", "Site Code": "S01", "Shop Stock Qty (CM)": 7.0},
        {"SKU": 4, "Buyer": "B2", "Site Code": "S01", "Shop Stock Qty (CM)": 3.0},
        {"SKU": 5, "Buyer": "B3", "Site Code": "S03", "Item_Shop": "P-S03-NT",
         "Shop Stock Qty (CM)": 100.0},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_buyer = _build_op90d_by_buyer(raw)
    assert list(by_buyer.columns) == list(_OP90D_BY_BUYER_COLUMNS)
    # B1（2 店）居首；B2 與 B3 同為 1 店，按庫存總數排序（B3 在前）
    assert list(by_buyer["Buyer"]) == ["B1", "B3", "B2", "總計"]
    b1 = by_buyer[by_buyer["Buyer"] == "B1"].iloc[0]
    assert int(b1["出現店舖數"]) == 2
    assert int(b1["P90D 0 Sales SKU 數"]) == 2  # SKU 1、2（已刪除重複）
    assert int(b1["P90D 0 Sales 行數"]) == 3
    assert int(b1["Shop Stock Qty (CM) 總數"]) == 20  # 未刪除重複加總
    b3 = by_buyer[by_buyer["Buyer"] == "B3"].iloc[0]
    assert int(b3["出現店舖數"]) == 1
    assert int(b3["Shop Stock Qty (CM) 總數"]) == 100
    total = by_buyer[by_buyer["Buyer"] == "總計"].iloc[0]
    assert int(total["出現店舖數"]) == 3
    assert int(total["P90D 0 Sales SKU 數"]) == 5
    assert int(total["P90D 0 Sales 行數"]) == 6
    assert int(total["Shop Stock Qty (CM) 總數"]) == 130
    _no_banned(by_buyer)


def test_by_buyer_blank_group():
    df = _df([
        {"SKU": 1, "Buyer": "   "},
        {"SKU": 2, "Buyer": "B1"},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_buyer = _build_op90d_by_buyer(raw)
    assert "空白" in list(by_buyer["Buyer"])
    blank = by_buyer[by_buyer["Buyer"] == "空白"].iloc[0]
    assert int(blank["P90D 0 Sales SKU 數"]) == 1
    assert int(by_buyer[by_buyer["Buyer"] == "總計"]["P90D 0 Sales 行數"].iloc[0]) == 2
    _no_banned(by_buyer)


def test_by_buyer_empty():
    df = _df([{"SKU": 1, "Shop Stock Status": "Normal"}])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_buyer = _build_op90d_by_buyer(raw)
    assert by_buyer.empty
    assert list(by_buyer.columns) == list(_OP90D_BY_BUYER_COLUMNS)


def test_by_sku_total_shops_denominator_and_pct():
    df = _df([
        {"SKU": 1, "Site Code": "S01"},
        {"SKU": 1, "Site Code": "S02", "Item_Shop": "P-S02-KL"},
        {"SKU": 2, "Site Code": "S01"},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "P-S03-NT", "Shop Stock Status": "Normal"},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    assert list(by_sku.columns) == list(_OP90D_BY_SKU_COLUMNS)
    assert list(by_sku["排名"])[:2] == [1, 2]
    top = by_sku[by_sku["SKU"] == "1"].iloc[0]
    assert int(top["出現店舖數"]) == 2
    assert int(top["店舖總數 (分母)"]) == 3  # S03 為 Normal，仍計入公司店舖總數
    assert abs(float(top["無銷售店舖佔比"]) - 2 / 3) < 1e-9
    second = by_sku[by_sku["SKU"] == "2"].iloc[0]
    assert abs(float(second["無銷售店舖佔比"]) - 1 / 3) < 1e-9
    total = by_sku[by_sku["SKU"] == "總計"].iloc[0]
    assert int(total["店舖總數 (分母)"]) == 3
    assert pd.isna(total["無銷售店舖佔比"])
    assert pd.isna(total["排名"])
    _no_banned(by_sku)


def test_by_sku_denominator_respects_shop_nature_filter():
    df = _df([
        {"SKU": 1, "Site Code": "S01", "Shop Nature": "Mix"},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "P-S02-KL", "Shop Nature": "Tourist"},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "P-S03-NT", "Shop Nature": "Mix",
         "Shop Stock Status": "Normal"},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df, shop_natures=["Mix"])
    by_sku = _build_op90d_by_sku(raw)
    top = by_sku[by_sku["SKU"] == "1"].iloc[0]
    assert int(top["店舖總數 (分母)"]) == 2  # S01、S03（S02 Tourist 被篩走）
    assert abs(float(top["無銷售店舖佔比"]) - 1 / 2) < 1e-9


def test_by_sku_total_shops_override():
    df = _df([
        {"SKU": 1, "Site Code": "S01"},
        {"SKU": 2, "Site Code": "S02", "Item_Shop": "P-S02-KL"},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw, total_shops=90)
    assert int(by_sku.iloc[0]["店舖總數 (分母)"]) == 90
    assert abs(float(by_sku.iloc[0]["無銷售店舖佔比"]) - 1 / 90) < 1e-9


def test_top_no_sales_sku_rank_and_columns():
    df = _df([
        {"SKU": 1, "Site Code": "S01"},
        {"SKU": 1, "Site Code": "S02", "Item_Shop": "P-S02-KL"},
        {"SKU": 2, "Site Code": "S01"},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "P-S03-NT", "Shop Stock Status": "Normal"},
    ])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    top = _build_op90d_top_no_sales_sku(by_sku=by_sku, top_n=1)
    assert list(top.columns) == list(_OP90D_TOP_NO_SALES_COLUMNS)
    assert len(top) == 1
    row = top.iloc[0]
    assert int(row["排名"]) == 1
    assert row["SKU"] == "1"
    assert int(row["無銷售店舖數"]) == 2
    assert int(row["店舖總數 (分母)"]) == 3
    assert abs(float(row["無銷售店舖佔比"]) - 2 / 3) < 1e-9
    assert "出現店舖數" not in top.columns
    _no_banned(top)


def test_top_no_sales_sku_empty_columns():
    df = _df([{"SKU": 1, "Shop Stock Status": "Normal"}])
    raw, _, _, _, _, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    top = _build_op90d_top_no_sales_sku(by_sku=by_sku)
    assert top.empty
    assert list(top.columns) == list(_OP90D_TOP_NO_SALES_COLUMNS)


def test_excel_top_no_sales_sku_sheet_and_pct_format():
    df = _df([
        {"SKU": 1, "Site Code": "S01"},
        {"SKU": 1, "Site Code": "S02", "Item_Shop": "P-S02-KL"},
        {"SKU": 2, "Site Code": "S01"},
        {"SKU": 3, "Site Code": "S03", "Item_Shop": "P-S03-NT", "Shop Stock Status": "Normal"},
    ])
    raw, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    top = _build_op90d_top_no_sales_sku(by_sku=by_sku)
    buf = generate_excel_overstock_p90d(
        by_shop, top10, by_nature, by_om, by_sku=by_sku, top_no_sales_sku=top,
    )
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    assert wb.sheetnames == [
        "By Shop", "店舖90日零銷售Top 10 SKU回覆", _OP90D_TOP_NO_SALES_SHEET,
        "By Nature", "By OM", "By SKU",
    ]
    ws = wb[_OP90D_TOP_NO_SALES_SHEET]
    assert [c.value for c in ws[1]] == list(_OP90D_TOP_NO_SALES_COLUMNS)
    pct_col = list(_OP90D_TOP_NO_SALES_COLUMNS).index("無銷售店舖佔比") + 1
    assert ws.cell(row=2, column=pct_col).number_format == "0.0%"
    assert ws.cell(row=2, column=pct_col).value == 2 / 3


def test_by_sku_launch_date_no_thousand_separator():
    # 來源 Launch Date 常為 YYYYMMDD 數字；Excel 不得套用千分位（否則 20260501 顯示為 20,260,501）
    df = _df([
        {"SKU": 1, "Launch Date": 20260501.0},
    ])
    raw, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    buf = generate_excel_overstock_p90d(by_shop, top10, by_nature, by_om, None, by_sku=by_sku)
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    hdr = [c.value for c in wb["By SKU"][1]]
    col = hdr.index("Launch Date") + 1
    assert wb["By SKU"].cell(row=2, column=col).value == 20260501.0
    for row in range(2, wb["By SKU"].max_row + 1):
        assert wb["By SKU"].cell(row=row, column=col).number_format != "#,##0"


def test_excel_with_by_buyer_six_sheets():
    df = _df([
        {"SKU": 1, "Buyer": "B1", "Adj. MCH1": "02 - MAKE UP"},
        {"SKU": 2, "Buyer": "B2", "Site Code": "S02", "Item_Shop": "P-S02-KL"},
    ])
    raw, by_shop, top10, by_nature, by_om, _ = transform_overstock_p90d(df)
    by_sku = _build_op90d_by_sku(raw)
    by_buyer = _build_op90d_by_buyer(raw)
    buf = generate_excel_overstock_p90d(
        by_shop, top10, by_nature, by_om, None, by_sku=by_sku, by_buyer=by_buyer,
    )
    wb = load_workbook(BytesIO(buf.getvalue()), data_only=True)
    assert wb.sheetnames == ["By Shop", "店舖90日零銷售Top 10 SKU回覆", "By Nature", "By OM", "By SKU", "By Buyer"]
    assert [c.value for c in wb["By Buyer"][1]] == list(_OP90D_BY_BUYER_COLUMNS)
    import re
    for cell in wb["By Buyer"][1]:
        if cell.value:
            lowered = str(cell.value).lower()
            assert "value" not in lowered, cell.value
            assert "cogs" not in lowered, cell.value
            assert re.search(r"\bgp\b", lowered) is None, cell.value


def test_build_op90d_top10_missing_is_makeup_column_no_crash():
    """raw 缺少 _is_makeup 欄時 _build_op90d_top10 不應拋 AttributeError。"""
    from modes.overstock_p90d import _build_op90d_top10

    df = _df([{"SKU": 1, "Site Code": "S01"}])
    raw, *_ = transform_overstock_p90d(df)
    raw_no_flag = raw.drop(columns=["_is_makeup"], errors="ignore")
    top10 = _build_op90d_top10(raw_no_flag, include_makeup=False)
    assert len(top10) == 1
    assert top10.iloc[0]["SKU"] == "1"
