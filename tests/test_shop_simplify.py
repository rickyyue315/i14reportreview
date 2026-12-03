"""店舖精簡SKU模式驗證測試。

核心契約：
- 過去90日有無賣過：Sold Qty (P90D) > 0 →「有」，其餘（0／負數／空白）→「無賣」；
- 過去90日有無存貨（v1.93.0 起；前名「過去60日有無存貨」）：Shop Stock Qty (LLM)／(LM)／(CM) 任一 > 0 →「有存貨」，三者同時為 0 →「無存貨」；
- SCT建議、Shop 回覆新的NDRF、如果RF的Safety Qty 一律留空；
- 是否該店的Top 80%：每間店以 MC（品類）分類為母體，每個分類各自一條 80% 線
  （缺 MC 時退回 Adj. SST；指定店舖變體改用「是否{店舖}的Top 80%」與「是否同Shop Nature的Top 80%」，不設本欄）；
- 不篩選列，保留來源欄序，六個輸出欄固定排最後；輸出 說明＋Summary＋Export 三個工作表，
  並依 Brand／SKU（文字）排序、套用範本欄寬／隱藏欄／數字格式與顏色標示。
"""
import warnings
warnings.filterwarnings("ignore")
import importlib
from datetime import date, datetime, timedelta, timezone
from io import BytesIO

import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook

import modes.shop_simplify as shop_simplify_mod
from modes import MODE_REGISTRY
from transformer import (
    transform_shop_simplify,
    generate_excel_shop_simplify,
    shop_simplify_stats,
    _SHOP_SIMPLIFY_SOLD_COLUMN,
    _SHOP_SIMPLIFY_STOCK_COLUMN,
    _SHOP_SIMPLIFY_SCT_COLUMN,
    _SHOP_SIMPLIFY_NDRF_COLUMN,
    _SHOP_SIMPLIFY_SAFETY_COLUMN,
    _SHOP_SIMPLIFY_REPLY_COLUMNS,
    _SHOP_SIMPLIFY_SOLD_YES,
    _SHOP_SIMPLIFY_SOLD_NO,
    _SHOP_SIMPLIFY_STOCK_YES,
    _SHOP_SIMPLIFY_STOCK_NO,
    transform_shop_simplify_site,
    shop_simplify_site_stats,
    shop_simplify_group_natures,
    _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN,
    _SHOP_SIMPLIFY_TOP80_YES,
    _SHOP_SIMPLIFY_TOP80_NO,
    _SHOP_SIMPLIFY_RED,
    _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN,
    _SHOP_SIMPLIFY_SHOP_VALUE_TOP80_COLUMN,
    _SHOP_SIMPLIFY_SHOP_COMPARE80_COLUMN,
    _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY,
    _SHOP_SIMPLIFY_MEASURE_COMPARE_VALUE_ONLY,
    _SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS,
    _shop_simplify_shop_qty_top_column,
    _shop_simplify_shop_value_top_column,
    _shop_simplify_shop_compare_column,
    _shop_simplify_site_top80_column,
    _shop_simplify_nature_top_column,
    _shop_simplify_value_site_top_column,
    _shop_simplify_value_nature_top_column,
    _shop_simplify_net_sales_window,
    _shop_simplify_now_hkt,
    _shop_simplify_top_share,
    _shop_simplify_ratio_percent,
    _shop_simplify_top80_mask,
    _shop_simplify_top80_keys,
    _shop_simplify_compare_column,
    _SHOP_SIMPLIFY_QTY_SUFFIX,
    _SHOP_SIMPLIFY_VALUE_SUFFIX,
    _SHOP_SIMPLIFY_COMPARE_BOTH,
    _SHOP_SIMPLIFY_COMPARE_SHOP_ONLY,
    _SHOP_SIMPLIFY_COMPARE_NATURE_ONLY,
    _SHOP_SIMPLIFY_COMPARE_NEITHER,
    _SHOP_SIMPLIFY_COMPARE_BOTH_FILL,
    _SHOP_SIMPLIFY_COMPARE_NEITHER_FILL,
    _SHOP_SIMPLIFY_SCT_PRESETS,
    _SHOP_SIMPLIFY_SCT_CASES,
    _SHOP_SIMPLIFY_SCT_DEFAULT_PRESET,
    _SHOP_SIMPLIFY_SCT_OPTIONS,
    _SHOP_SIMPLIFY_SCT_PREFERRED,
    _SHOP_SIMPLIFY_SCT_SECONDARY,
    _SHOP_SIMPLIFY_SCT_MUST_CARRY,
    _SHOP_SIMPLIFY_SCT_MUST_CARRY_FILL,
    _shop_simplify_sku_key,
    read_must_carry_skus,
    _SHOP_SIMPLIFY_MIXED_COUNT_COLUMN,
    _SHOP_SIMPLIFY_MIXED_SITES_COLUMN,
    _SHOP_SIMPLIFY_SOURCE_SITE_COLUMN,
    _shop_simplify_consolidate_sites,
    _shop_simplify_sct_series,
    _shop_simplify_sct_case_text,
    _shop_simplify_sct_case_compare,
    _SHOP_SIMPLIFY_PRIVATE_LABEL_FILL,
    _SHOP_SIMPLIFY_SCT_SHOP_CASES,
    _SHOP_SIMPLIFY_SCT_SHOP_DEFAULT,
    _SHOP_SIMPLIFY_SCT_SKIP_STATUS,
    _SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER,
    _SHOP_SIMPLIFY_SCT_BUYER_ND_VALUE,
    _SHOP_SIMPLIFY_SCT_BUYER_ND_FILL,
    _shop_simplify_buyer_nd_mask,
    _SHOP_SIMPLIFY_SCT_BLANK_LABEL,
    _SHOP_SIMPLIFY_SCT_FILLS,
    _shop_simplify_sct_shop_case_text,
)

BASE = {
    "Buyer": "127 - Grace Wong", "Brand": "SUI - SUISSE PROGRAMME", "SKU": 1103775,
    "Item_Shop": "(SUI) 1103775-CAV PRE LIFT ESSENCE WATERHA20-新香港仔",
    "Valuation Class": "Normal Trade Item", "Desc.": "CAV PRE LIFT ESSENCE WATER",
    "Shop Stock Status": "Normal", "Site Code": "HA20", "OM": "OM1",
    "Shop Nature": "Tourist", "RP Type": "RF", "Adj. Safety Stock": 6,
    "Sold Qty (P90D)": 40, "Shop Stock Qty (LM)": 28, "Shop Stock Qty (CM)": 18,
}


def _row(**kw):
    r = dict(BASE)
    r.update(kw)
    return r


def _df(rows):
    return pd.DataFrame([_row(**r) for r in rows])


def _status(df, column):
    return list(df[column])


# ──────────────────────────────────────────────────────────────────────────────
# 1. 註冊與基本行為
# ──────────────────────────────────────────────────────────────────────────────
def test_registry_entry_resolves_to_functions():
    entry = MODE_REGISTRY["店舖精簡SKU模式"]
    mod = importlib.import_module(entry["module"])
    assert callable(getattr(mod, entry["transform"]))
    assert callable(getattr(mod, entry["generate_excel"]))


def test_output_columns_contract_names():
    assert _SHOP_SIMPLIFY_SOLD_COLUMN == "過去90日有無賣過"
    assert _SHOP_SIMPLIFY_STOCK_COLUMN == "過去90日有無存貨"
    assert _SHOP_SIMPLIFY_SCT_COLUMN == "SCT建議"
    assert _SHOP_SIMPLIFY_NDRF_COLUMN == "Shop 回覆新的NDRF"
    assert _SHOP_SIMPLIFY_SAFETY_COLUMN == "如果RF的Safety Qty"
    assert _SHOP_SIMPLIFY_REPLY_COLUMNS == [
        "SCT建議", "Shop 回覆新的NDRF", "如果RF的Safety Qty",
    ]


def test_input_dataframe_not_mutated():
    df = _df([{"SKU": 1}, {"SKU": 2}])
    before = df.copy()
    transform_shop_simplify(df)
    pd.testing.assert_frame_equal(df, before)


# ──────────────────────────────────────────────────────────────────────────────
# 2. 過去90日有無賣過
# ──────────────────────────────────────────────────────────────────────────────
def test_sold_positive_is_yes():
    raw, _ = transform_shop_simplify(_df([{"Sold Qty (P90D)": 1}, {"Sold Qty (P90D)": 293.0}]))
    assert _status(raw, _SHOP_SIMPLIFY_SOLD_COLUMN) == [_SHOP_SIMPLIFY_SOLD_YES] * 2


def test_sold_zero_negative_and_blank_is_no_sale():
    raw, _ = transform_shop_simplify(_df([
        {"Sold Qty (P90D)": 0},
        {"Sold Qty (P90D)": -3},
        {"Sold Qty (P90D)": None},
        {"Sold Qty (P90D)": ""},
    ]))
    assert _status(raw, _SHOP_SIMPLIFY_SOLD_COLUMN) == [_SHOP_SIMPLIFY_SOLD_NO] * 4


# ──────────────────────────────────────────────────────────────────────────────
# 3. 過去90日有無存貨
# ──────────────────────────────────────────────────────────────────────────────
def test_stock_any_positive_is_in_stock():
    raw, _ = transform_shop_simplify(_df([
        {"Shop Stock Qty (LM)": 2, "Shop Stock Qty (CM)": 0},
        {"Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 1},
        {"Shop Stock Qty (LM)": 7, "Shop Stock Qty (CM)": 9},
    ]))
    assert _status(raw, _SHOP_SIMPLIFY_STOCK_COLUMN) == [_SHOP_SIMPLIFY_STOCK_YES] * 3


def test_stock_both_zero_is_no_stock():
    raw, _ = transform_shop_simplify(_df([
        {"Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
        {"Shop Stock Qty (LM)": None, "Shop Stock Qty (CM)": None},
        {"Shop Stock Qty (LM)": -2, "Shop Stock Qty (CM)": 0},
    ]))
    assert _status(raw, _SHOP_SIMPLIFY_STOCK_COLUMN) == [_SHOP_SIMPLIFY_STOCK_NO] * 3


# ──────────────────────────────────────────────────────────────────────────────
# 4. 三個回覆欄一律留空
# ──────────────────────────────────────────────────────────────────────────────
def test_reply_columns_are_blank():
    raw, _ = transform_shop_simplify(_df([{}, {}]))
    for col in _SHOP_SIMPLIFY_REPLY_COLUMNS:
        assert col in raw.columns
        assert list(raw[col]) == ["", ""]


def test_existing_reply_values_are_replaced_by_blank():
    df = _df([{
        "SCT建議": "需要keep",
        "Shop 回覆新的NDRF": "ND",
        "如果RF的Safety Qty": 99,
    }])
    raw, w = transform_shop_simplify(df)
    for col in _SHOP_SIMPLIFY_REPLY_COLUMNS:
        assert list(raw[col]) == [""]
    assert any("一律留空" in x for x in w)


def test_existing_output_columns_are_replaced_and_moved_to_end():
    df = _df([{
        _SHOP_SIMPLIFY_SOLD_COLUMN: "無賣",
        _SHOP_SIMPLIFY_STOCK_COLUMN: "無存貨",
        "SCT建議": "自行決定",
    }])
    raw, _ = transform_shop_simplify(df)
    # 六個輸出欄各只出現一次，且固定排最後
    assert list(raw.columns)[-6:] == [
        _SHOP_SIMPLIFY_SOLD_COLUMN,
        _SHOP_SIMPLIFY_STOCK_COLUMN,
        _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN,
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    assert sum(c == _SHOP_SIMPLIFY_SOLD_COLUMN for c in raw.columns) == 1
    # 舊值被本次計算覆蓋
    assert raw[_SHOP_SIMPLIFY_SOLD_COLUMN].iloc[0] == _SHOP_SIMPLIFY_SOLD_YES
    assert raw[_SHOP_SIMPLIFY_STOCK_COLUMN].iloc[0] == _SHOP_SIMPLIFY_STOCK_YES


# ──────────────────────────────────────────────────────────────────────────────
# 5. 欄序、清理與篩選
# ──────────────────────────────────────────────────────────────────────────────
def test_source_column_order_preserved():
    df = _df([{"SKU": 1}])
    raw, _ = transform_shop_simplify(df)
    cols = list(raw.columns)
    # 解析欄插入慣用位置：SKU Desc 於 Brand 後、Shop Name 於 Site Code 後
    assert cols[:4] == ["Buyer", "Brand", "SKU Desc", "SKU"]
    assert cols[cols.index("Site Code") + 1] == "Shop Name"
    # 其餘來源欄位相對順序不變，六個輸出欄固定排最後
    source_cols = [c for c in cols if c in df.columns and c not in ("SKU Desc", "Shop Name")]
    assert source_cols == list(df.columns)
    assert cols[-6:] == [
        _SHOP_SIMPLIFY_SOLD_COLUMN,
        _SHOP_SIMPLIFY_STOCK_COLUMN,
        _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN,
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]


def test_value_columns_removed_but_valuation_class_kept():
    df = _df([{
        "Shop Stock Value (LM)": 100.0,
        "Shop Stock Value (CM)": 50.0,
        "Excess Stock Value": 0.0,
        "Valuation Class": "Normal Trade Item",
    }])
    raw, _ = transform_shop_simplify(df)
    for col in ("Shop Stock Value (LM)", "Shop Stock Value (CM)", "Excess Stock Value"):
        assert col not in raw.columns
    # 大小寫敏感：Valuation Class 不含「Value」，必須保留
    assert "Valuation Class" in raw.columns
    assert "SKU Desc" in raw.columns and "Shop Name" in raw.columns
    assert list(raw.columns)[-6] == _SHOP_SIMPLIFY_SOLD_COLUMN

    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    assert not any(h and "Value" in str(h) for h in headers)
    assert "Valuation Class" in headers


def test_item_shop_parses_desc_and_shop_name():
    df = _df([
        {"SKU": 111186903002.0, "Site Code": "HB97",
         "Item_Shop": "(JDU) 111186903002-HAIR TREAMENT OIL, 01, 40PCHB97-新旺角文華"},
        {"SKU": 111188002003.0, "Site Code": "HB29",
         "Item_Shop": "(JDU) 111188002003-SILKY HAIR OIL, 02, 6PCHB29-重慶站"},
    ])
    raw, _ = transform_shop_simplify(df)
    by_site = raw.set_index("Site Code")
    assert by_site.loc["HB97", "Shop Name"] == "新旺角文華"
    assert by_site.loc["HB97", "SKU Desc"] == "HAIR TREAMENT OIL, 01, 40PC"
    assert by_site.loc["HB29", "Shop Name"] == "重慶站"
    assert by_site.loc["HB29", "SKU Desc"] == "SILKY HAIR OIL, 02, 6PC"


def test_missing_item_shop_warns_and_leaves_derived_columns_blank():
    df = _df([{"SKU": 1}]).drop(columns=["Item_Shop"])
    raw, w = transform_shop_simplify(df)
    assert raw["SKU Desc"].iloc[0] == ""
    assert raw["Shop Name"].iloc[0] == ""
    assert any("Item_Shop" in x for x in w)


def test_sku_normalized_to_text():
    raw, _ = transform_shop_simplify(_df([{"SKU": 1103775.0}]))
    assert raw["SKU"].iloc[0] == "1103775"


def test_footer_and_marketing_rows_removed():
    df = _df([
        {"SKU": 1},
        {"SKU": 2, "Buyer": "Total"},
        {"SKU": 3, "Buyer": "117 - Marketing"},
        {"SKU": 4, "Buyer": "Applied filters: x"},
    ])
    raw, _ = transform_shop_simplify(df)
    assert list(raw["SKU"]) == ["1"]


def test_shop_nature_filter_only_when_selected():
    df = _df([
        {"SKU": 1, "Shop Nature": "Tourist"},
        {"SKU": 2, "Shop Nature": "Mix", "Site Code": "HB29"},
        {"SKU": 3, "Shop Nature": "Non Tourist", "Site Code": "HB50"},
    ])
    raw_all, _ = transform_shop_simplify(df)
    assert len(raw_all) == 3
    raw_mix, _ = transform_shop_simplify(df, shop_natures=["Mix"])
    assert list(raw_mix["SKU"]) == ["2"]


# ──────────────────────────────────────────────────────────────────────────────
# 6. 必要欄位與警告
# ──────────────────────────────────────────────────────────────────────────────
def test_missing_sold_column_raises():
    df = _df([{"SKU": 1}]).drop(columns=["Sold Qty (P90D)"])
    with pytest.raises(ValueError, match="Sold Qty \\(P90D\\)"):
        transform_shop_simplify(df)


def test_missing_both_stock_columns_raises():
    df = _df([{"SKU": 1}]).drop(columns=["Shop Stock Qty (LM)", "Shop Stock Qty (CM)"])
    with pytest.raises(ValueError, match="Shop Stock Qty"):
        transform_shop_simplify(df)


def test_missing_lm_warns_and_uses_cm():
    df = _df([{"SKU": 1, "Shop Stock Qty (CM)": 3}]).drop(columns=["Shop Stock Qty (LM)"])
    raw, w = transform_shop_simplify(df)
    assert raw[_SHOP_SIMPLIFY_STOCK_COLUMN].iloc[0] == _SHOP_SIMPLIFY_STOCK_YES
    assert any("Shop Stock Qty (LM)" in x for x in w)


def test_missing_cm_warns_and_uses_lm():
    df = _df([{"SKU": 1, "Shop Stock Qty (LM)": 0}]).drop(columns=["Shop Stock Qty (CM)"])
    raw, w = transform_shop_simplify(df)
    assert raw[_SHOP_SIMPLIFY_STOCK_COLUMN].iloc[0] == _SHOP_SIMPLIFY_STOCK_NO
    assert any("Shop Stock Qty (CM)" in x for x in w)


def test_empty_after_filter_warns():
    df = _df([{"SKU": 1, "Shop Nature": "Tourist"}])
    raw, w = transform_shop_simplify(df, shop_natures=["Mix"])
    assert raw.empty
    assert any("沒有可輸出" in x for x in w)


# ──────────────────────────────────────────────────────────────────────────────
# 7. 統計與 Excel 輸出
# ──────────────────────────────────────────────────────────────────────────────
def test_stats_counts_sold_stock_both():
    df = _df([
        {"SKU": 1, "Sold Qty (P90D)": 5, "Shop Stock Qty (LM)": 1, "Shop Stock Qty (CM)": 1},
        {"SKU": 2, "Sold Qty (P90D)": 0, "Shop Stock Qty (LM)": 1, "Shop Stock Qty (CM)": 0},
        {"SKU": 3, "Sold Qty (P90D)": 2, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
        {"SKU": 4, "Sold Qty (P90D)": 0, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
    ])
    raw, _ = transform_shop_simplify(df)
    stats = shop_simplify_stats(raw)
    assert stats["rows"] == 4
    assert stats["sold_no"] == 2
    assert stats["stock_no"] == 2
    assert stats["both_no"] == 1
    assert stats["sites"] == 1
    assert stats["skus"] == 4


# ──────────────────────────────────────────────────────────────────────────────
# 7b. 原模式：每間店各自的 Top 80%（Adj. SST 分組、不設同 Nature 判定）
# ──────────────────────────────────────────────────────────────────────────────
def _top80_flags(raw):
    return dict(zip(zip(raw["Site Code"], raw["SKU"]), raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]))


def test_shop_top80_uses_each_shops_own_ball_line():
    """HA21 A70/B10/C10/D5/E5（合計 100）→ A、B、C；HA20 A100/B1/C1/D1/E1 → 只有 A。"""
    rows = [{"SKU": s, "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": q}
            for s, q in zip("ABCDE", (70, 10, 10, 5, 5))]
    rows += [{"SKU": s, "Site Code": "HA20", "Adj. SST": "01 - Local", "Sold Qty (P90D)": q}
             for s, q in zip("ABCDE", (100, 1, 1, 1, 1))]
    raw, _ = transform_shop_simplify(_df(rows))
    flags = _top80_flags(raw)
    assert [flags[("HA21", s)] for s in "ABCDE"] == ["是", "是", "是", "否", "否"]
    assert [flags[("HA20", s)] for s in "ABCDE"] == ["是", "否", "否", "否", "否"]


def test_shop_top80_fallback_sst_groups_do_not_crowd_each_other():
    """同一店兩個 Adj. SST 各自一條線：Local A100/B5 → 只有 A；Private Label C10/D9 → C、D。
    若不分類（全店合計 124、線 99.2）只會剩 A，故本測試同時驗證分類母體。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100},
        {"SKU": "B", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 5},
        {"SKU": "C", "Site Code": "HA21", "Adj. SST": "03 - Private Label", "Sold Qty (P90D)": 10},
        {"SKU": "D", "Site Code": "HA21", "Adj. SST": "03 - Private Label", "Sold Qty (P90D)": 9},
    ]
    raw, _ = transform_shop_simplify(_df(rows))
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否", "是", "是"]


def test_shop_top80_zero_sales_all_no():
    raw, _ = transform_shop_simplify(_df([
        {"SKU": "A", "Sold Qty (P90D)": 0},
        {"SKU": "B", "Sold Qty (P90D)": -3},
    ]))
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["否", "否"]


def test_shop_top80_missing_group_columns_falls_back_to_single_group():
    """MCH2／MC／Adj. SST 全缺時每店單一分組，並列 warning。"""
    df = _df([
        {"SKU": "A", "Site Code": "HA21", "Sold Qty (P90D)": 10},
        {"SKU": "B", "Site Code": "HA21", "Sold Qty (P90D)": 1},
    ])
    assert not {"Adj. SST", "MC", "MCH2"} & set(df.columns)
    raw, warnings = transform_shop_simplify(df)
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否"]
    assert any("缺少「MCH2」「MC」「Adj. SST」" in x and "Top 80%" in x for x in warnings)


def _group_rows():
    """同一 MCH2（0101）、同一 MC（0101004），Adj. SST 分兩類：
    A100／B5 屬 Local（80% 線 84 → A）；C10／D9 屬 Private Label（線 15.2 → C、D）。
    MCH2 單一母體（合計 124、線 99.2）→ 只有 A；MC 單一母體亦只有 A。"""
    def row(sku, sst, sold, mc="0101004 - AMPOULES & SERUM"):
        return {"SKU": sku, "Site Code": "HA21", "MCH2": "0101 - FACE & NECK",
                "MC": mc, "Adj. SST": sst, "Sold Qty (P90D)": sold}

    return [
        row("A", "01 - Local", 100),
        row("B", "01 - Local", 5),
        row("C", "03 - Private Label", 10),
        row("D", "03 - Private Label", 9),
    ]


def test_shop_top80_defaults_to_mch2():
    """預設母體為 MCH2：整組只有一條線（合計 124、線 99.2 → 只有 A）。"""
    raw, warnings = transform_shop_simplify(_df(_group_rows()))
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否", "否", "否"]
    assert not any("改以「" in x and "分類計算" in x for x in warnings)


def test_shop_top80_group_by_mc():
    """選 MC 時以 MC 為母體：同一份資料 MC 只有一個分類，結果與 MCH2 相同但走 MC 欄。"""
    rows = _group_rows()
    for r in rows:
        r["MC"] = "0101004 - AMPOULES & SERUM" if r["SKU"] in ("A", "B") else "0204003 - LIPSTICK"
    raw, warnings = transform_shop_simplify(_df(rows), group_by="MC")
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否", "是", "是"]
    assert not any("改以「" in x and "分類計算" in x for x in warnings)


def test_shop_top80_group_by_adj_sst():
    """選 Adj. SST 時按陳列分類分組：Local 只有 A、Private Label 有 C、D。"""
    raw, warnings = transform_shop_simplify(_df(_group_rows()), group_by="Adj. SST")
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否", "是", "是"]
    assert not any("改以「" in x and "分類計算" in x for x in warnings)


def test_shop_top80_missing_selected_group_falls_back_in_chain():
    """選 MCH2 但 MCH2 與 MC 都缺、只剩 Adj. SST：按 MCH2 → MC → Adj. SST 退回並列 warning。"""
    rows = [{k: v for k, v in r.items() if k not in ("MCH2", "MC")} for r in _group_rows()]
    raw, warnings = transform_shop_simplify(_df(rows))
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否", "是", "是"]
    assert any("缺少「MCH2」" in x and "改以「Adj. SST」分類計算" in x for x in warnings)


def test_group_column_selection_and_fallback_chain():
    from modes.shop_simplify import _shop_simplify_group_choice, _shop_simplify_group_column

    assert _shop_simplify_group_column(["MCH2", "MC", "Adj. SST"], "MCH2") == ("MCH2", "MCH2")
    assert _shop_simplify_group_column(["MCH2", "MC", "Adj. SST"], "MC") == ("MC", "MC")
    assert _shop_simplify_group_column(["MCH2", "MC", "Adj. SST"], "Adj. SST") == ("Adj. SST", "Adj. SST")
    assert _shop_simplify_group_column(["MC", "Adj. SST"], "MCH2") == ("MC", "MC")
    assert _shop_simplify_group_column(["Adj. SST"], "MC") == ("Adj. SST", "Adj. SST")
    assert _shop_simplify_group_column([], "MCH2") == (None, "MCH2")
    assert _shop_simplify_group_choice("mc") == "MC"
    assert _shop_simplify_group_choice(" Adj. SST ") == "Adj. SST"
    assert _shop_simplify_group_choice("unknown") == "MCH2"
    assert _shop_simplify_group_choice(None) == "MCH2"


def test_shop_top80_missing_site_code_falls_back_to_whole_table():
    df = _df([
        {"SKU": "A", "Sold Qty (P90D)": 10},
        {"SKU": "B", "Sold Qty (P90D)": 1},
    ]).drop(columns=["Site Code"])
    raw, warnings = transform_shop_simplify(df)
    assert list(raw[_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN]) == ["是", "否"]
    assert any("缺少「Site Code」" in x and "Top 80%" in x for x in warnings)


def test_shop_top80_column_export_width_and_no_nature_column():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify(_df([{
        "SKU": "A", "Sold Qty (P90D)": 3,
        "Net Sales (M-2)": 10, "Net Sales (M-1)": 10, "Net Sales (CM - MTD)": 10,
    }]), data_date=date(2026, 11, 12))
    assert _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN not in raw.columns
    # 件數、金額、對比三欄緊接存貨欄；回覆欄維持最後
    assert list(raw.columns[-6:]) == [
        _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN,
        _SHOP_SIMPLIFY_SHOP_VALUE_TOP80_COLUMN,
        _SHOP_SIMPLIFY_SHOP_COMPARE80_COLUMN,
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    for column, expected in [
        (_SHOP_SIMPLIFY_SHOP_TOP80_COLUMN, 22.0),
        (_SHOP_SIMPLIFY_SHOP_VALUE_TOP80_COLUMN, 22.0),
        (_SHOP_SIMPLIFY_SHOP_COMPARE80_COLUMN, 26.0),
    ]:
        letter = get_column_letter(headers.index(column) + 1)
        assert round(ws.column_dimensions[letter].width, 2) == expected


def test_excel_has_guide_summary_and_export_sheets():
    df = _df([
        {"SKU": 1, "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 10, "Net Sales (M-1)": 10, "Net Sales (CM - MTD)": 10},
        {"SKU": 2, "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Discontinued",
         "Net Sales (M-2)": 10, "Net Sales (M-1)": 10, "Net Sales (CM - MTD)": 10},
        {"SKU": 3, "Adj. MCH1": "02 - MAKE UP", "Item Status": "Active",
         "Net Sales (M-2)": 10, "Net Sales (M-1)": 10, "Net Sales (CM - MTD)": 10},
    ])
    raw, _ = transform_shop_simplify(df, data_date=date(2026, 11, 12))
    buf = generate_excel_shop_simplify(raw)
    wb = load_workbook(BytesIO(buf.getvalue()))
    assert wb.sheetnames == ["說明", "Summary", "Export"]
    assert wb.active.title == "Export"

    ws = wb["Export"]
    headers = [c.value for c in ws[1]]
    assert headers == list(raw.columns)
    assert "SKU Desc" in headers and "Shop Name" in headers
    assert headers[-8:] == [
        "過去90日有無賣過", "過去90日有無存貨",
        "是否該店的Top 80%（件數）", "是否該店的Top 80%（金額）",
        "該店 件數 vs 該店 金額 Top 80%",
        "SCT建議", "Shop 回覆新的NDRF", "如果RF的Safety Qty",
    ]
    assert ws.max_row == 1 + len(raw)
    # 來源表頭不改名（Adj. Safety Stock 不轉成 Safety Stock (現時)）
    assert "Adj. Safety Stock" in headers

    summary = wb["Summary"]
    assert summary["A3"].value == "計數 - SKU"
    assert summary["B3"].value == "欄標籤"
    assert summary["A4"].value == "列標籤"
    assert [summary.cell(row=4, column=c).value for c in range(2, 5)] == [
        "Active", "Discontinued", "總計",
    ]
    assert summary["A5"].value == "01 - SKIN CARE"
    assert [summary.cell(row=5, column=c).value for c in range(2, 5)] == [1, 1, 2]
    assert summary["A6"].value == "02 - MAKE UP"
    assert [summary.cell(row=6, column=c).value for c in range(2, 5)] == [1, None, 1]
    assert summary["A7"].value == "總計"
    assert [summary.cell(row=7, column=c).value for c in range(2, 5)] == [2, 1, 3]


def test_summary_blank_groups_sorted_last():
    df = _df([
        {"SKU": 1, "Adj. MCH1": None, "Item Status": "Active"},
        {"SKU": 2, "Adj. MCH1": "01 - SKIN CARE", "Item Status": ""},
        {"SKU": 3, "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active"},
    ])
    raw, _ = transform_shop_simplify(df)
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Summary"]
    assert summary["A5"].value == "01 - SKIN CARE"
    assert [summary.cell(row=5, column=c).value for c in range(2, 5)] == [1, 1, 2]
    assert summary["A6"].value == "(空白)"
    assert [summary.cell(row=6, column=c).value for c in range(2, 5)] == [1, None, 1]
    assert summary["A7"].value == "總計"
    assert [summary.cell(row=7, column=c).value for c in range(2, 5)] == [2, 1, 3]


def _summary_block(ws, title):
    """按區塊標題找出 (欄標籤, 第一列資料, 總計列) 三行值。"""
    for i in range(1, ws.max_row + 1):
        if ws.cell(row=i, column=1).value == title:
            header = [ws.cell(row=i + 1, column=c).value for c in range(1, ws.max_column + 1)]
            header = [h for h in header if h is not None]
            first = [ws.cell(row=i + 2, column=c).value for c in range(1, len(header) + 1)]
            total = [ws.cell(row=i + 3, column=c).value for c in range(1, len(header) + 1)]
            return header, first, total
    raise AssertionError(f"Summary 找不到區塊：{title}")


def test_summary_adds_rp_type_top_and_quadrant_blocks():
    """Summary 除原有 Item Status 外，另加 RP Type、四個 Top N% 判定欄與
    「RF／ND × 店舖 Top（件數）」四象限；各區塊 SKU 數加總一致。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "RF",
         "Item Status": "Active", "Sold Qty (P90D)": 100,
         "Net Sales (M-2)": 100, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "RF",
         "Item Status": "Active", "Sold Qty (P90D)": 5,
         "Net Sales (M-2)": 5, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "C", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "ND",
         "Item Status": "Discontinued", "Sold Qty (P90D)": 4,
         "Net Sales (M-2)": 4, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "D", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "ND",
         "Item Status": "Active", "Sold Qty (P90D)": 3,
         "Net Sales (M-2)": 3, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    # 原有 Item Status 區塊位置與內容不變
    assert summary["A3"].value == "計數 - SKU"
    assert summary["A4"].value == "列標籤"
    assert summary["A5"].value == "01 - SKIN CARE"

    # 新增：Item Status × RP Type（每個狀態再分 RF／ND）
    header, first, total = _summary_block(summary, "計數 - SKU：Item Status × RP Type")
    assert header == [
        "列標籤", "Active - RF", "Active - ND",
        "Discontinued - RF", "Discontinued - ND", "總計",
    ]
    assert first == ["01 - SKIN CARE", 2, 1, None, 1, 4]
    assert total == ["總計", 2, 1, None, 1, 4]

    header, first, total = _summary_block(summary, "計數 - SKU：RP Type")
    assert header == ["列標籤", "RF", "ND", "總計"]
    assert first == ["01 - SKIN CARE", 2, 2, 4]
    assert total == ["總計", 2, 2, 4]

    header, first, total = _summary_block(summary, "計數 - SKU：是否HA21的Top 80%（件數）")
    assert header == ["列標籤", "是", "否", "總計"]
    assert first == ["01 - SKIN CARE", 1, 3, 4]
    assert total == ["總計", 1, 3, 4]

    header, first, _ = _summary_block(summary, "計數 - SKU：是否HA21的Top 80%（金額）")
    assert header == ["列標籤", "是", "否", "總計"]
    assert first == ["01 - SKIN CARE", 1, 3, 4]

    # 四個 Top 判定欄各出一個四象限區塊（店舖件數／同Nature件數／店舖金額／同Nature金額）
    for name in (
        "是否HA21的Top 80%（件數）",
        "是否同Shop Nature的Top 80%（件數）",
        "是否HA21的Top 80%（金額）",
        "是否同Shop Nature的Top 80%（金額）",
    ):
        header, first, total = _summary_block(
            summary, f"計數 - SKU：RF／ND × {name}（非Top 含「否」及未判定）"
        )
        assert header == ["列標籤", "RF - Top", "RF - 非Top", "ND - Top", "ND - 非Top", "總計"]
        assert first == ["01 - SKIN CARE", 1, 1, None, 2, 4]
        assert total == ["總計", 1, 1, None, 2, 4]

    # 各區塊都應存在，且總計列的總數一致
    titles = [
        summary.cell(row=i, column=1).value
        for i in range(1, summary.max_row + 1)
        if isinstance(summary.cell(row=i, column=1).value, str)
        and summary.cell(row=i, column=1).value.startswith("計數 - SKU")
    ]
    assert titles[0] == "計數 - SKU"
    # Item Status＋Item Status × RP Type＋RP Type＋四個 Top 欄＋四個四象限
    assert len(titles) == 11


def test_summary_item_status_by_rp_type_other_column():
    """RP Type 出現 RF／ND 以外的值（含空白）時，交叉區塊加「其他」欄，
    且各欄相加等於該列總計（與 Item Status 區塊對得上）。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": "Active", "RP Type": "RF", "Sold Qty (P90D)": 10},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": "Active", "RP Type": "", "Sold Qty (P90D)": 5},
        {"SKU": "C", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": "Discontinued", "RP Type": "nd", "Sold Qty (P90D)": 1},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    header, first, total = _summary_block(summary, "計數 - SKU：Item Status × RP Type")
    assert header == [
        "列標籤", "Active - RF", "Active - ND", "Active - 其他",
        "Discontinued - RF", "Discontinued - ND", "Discontinued - 其他", "總計",
    ]
    assert first == ["01 - SKIN CARE", 1, None, 1, None, 1, None, 3]
    assert total == ["總計", 1, None, 1, None, 1, None, 3]


def test_summary_blocks_survive_missing_item_status():
    """來源無 Item Status 時仍輸出 RP Type 與 Top 判定區塊（不整張 Summary 空白）。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "RF",
         "Sold Qty (P90D)": 10},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "RP Type": "ND",
         "Sold Qty (P90D)": 1},
    ]
    df = _df(rows)  # BASE 本身沒有 Item Status 欄
    assert "Item Status" not in df.columns
    raw, _ = transform_shop_simplify_site(df, "HA21", data_date=date(2026, 11, 12))
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    assert summary["A3"].value is None  # 沒有 Item Status 就不寫原區塊
    header, first, total = _summary_block(summary, "計數 - SKU：RP Type")
    assert header == ["列標籤", "RF", "ND", "總計"]
    assert first == ["01 - SKIN CARE", 1, 1, 2]


def test_output_sorted_by_brand_then_sku_text():
    df = _df([
        {"Brand": "B - B", "SKU": 200},
        {"Brand": "A - A", "SKU": 1000},
        {"Brand": "A - A", "SKU": 999},
    ])
    raw, _ = transform_shop_simplify(df)
    # SKU 以文字排序："1000" < "999"
    assert list(zip(raw["Brand"], raw["SKU"])) == [
        ("A - A", "1000"), ("A - A", "999"), ("B - B", "200"),
    ]


def test_launch_date_converted_to_int():
    raw, _ = transform_shop_simplify(_df([
        {"Launch Date": 20120520.0},
        {"Launch Date": "2020-08-28"},
        {"Launch Date": None},
    ]))
    values = list(raw["Launch Date"])
    assert values[0] == 20120520 and isinstance(values[0], int)
    assert values[1] == 20200828 and isinstance(values[1], int)
    assert pd.isna(values[2])


def test_infinite_turnday_becomes_blank_in_excel():
    raw, _ = transform_shop_simplify(_df([
        {"Turnday (P90D Qty)": np.inf},
        {"Turnday (P90D Qty)": 12.5},
    ]))
    assert pd.isna(raw["Turnday (P90D Qty)"].iloc[0])
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    col = headers.index("Turnday (P90D Qty)") + 1
    assert ws.cell(row=2, column=col).value is None


def test_numeric_values_keep_full_precision():
    value = 7.455555555555556
    raw, _ = transform_shop_simplify(_df([{"Shop Monthly Sold Qty (P90D)": value}]))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    written = ws.cell(row=2, column=headers.index("Shop Monthly Sold Qty (P90D)") + 1).value
    assert abs(float(written) - value) < 1e-12


def test_excel_cell_values_and_blank_reply_cells():
    df = _df([
        {"SKU": 1103775, "Sold Qty (P90D)": 40, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
    ])
    raw, _ = transform_shop_simplify(df)
    buf = generate_excel_shop_simplify(raw)
    ws = load_workbook(BytesIO(buf.getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    row = [c.value for c in ws[2]]
    assert row[headers.index(_SHOP_SIMPLIFY_SOLD_COLUMN)] == "有"
    assert row[headers.index(_SHOP_SIMPLIFY_STOCK_COLUMN)] == "無存貨"
    for col in _SHOP_SIMPLIFY_REPLY_COLUMNS:
        assert row[headers.index(col)] is None


def test_excel_format_matches_template():
    df = pd.DataFrame([{
        "Item_Shop": "(SUI) 1103775-CAV PRE LIFT ESSENCE WATERHA20-新香港仔",
        "SKU": 1103775, "Valuation Class": "Normal Trade Item",
        "Brand": "SUI - SUISSE PROGRAMME", "Buyer": "127 - Grace Wong",
        "Shop Stock Status": "Normal", "Site Code": "HA20", "Shop Nature": "Tourist",
        "RP Type": "RF", "Adj. Safety Stock": 6,
        "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
        "Shop Monthly Sold Qty (P90D)": 7.455555555555556,
        "Safety VS Monthly Sold Qty": 0.94,
        "Sold Qty (P90D)": 40, "Shop Stock Qty (LM)": 28, "Shop Stock Qty (CM)": 18,
    }, {
        "Item_Shop": "(SUI) 1106553-THE RICH SERUM 50MLHA20-新香港仔",
        "SKU": 1106553, "Valuation Class": "Normal Trade Item",
        "Brand": "SUI - SUISSE PROGRAMME", "Buyer": "127 - Grace Wong",
        "Shop Stock Status": "Normal", "Site Code": "HA20", "Shop Nature": "Tourist",
        "RP Type": "RF", "Adj. Safety Stock": 6,
        "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
        "Shop Monthly Sold Qty (P90D)": 1.0, "Safety VS Monthly Sold Qty": 0.0,
        "Sold Qty (P90D)": 0, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0,
    }])
    raw, _ = transform_shop_simplify(df)
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    col = {name: i + 1 for i, name in enumerate(headers)}

    # 表頭：列高、換行、凍結 F2、縮放 85%
    assert ws.row_dimensions[1].height == 70.5
    assert ws.freeze_panes == "F2"
    assert ws.sheet_view.zoomScale == 85
    header = ws.cell(row=1, column=col["Item_Shop"])
    assert header.alignment.wrap_text is True
    assert header.alignment.horizontal == "center"
    assert header.alignment.vertical == "top"
    assert header.fill.fgColor.rgb[-6:] == "D9E2F3"
    assert ws.cell(row=1, column=col["RP Type"]).fill.fgColor.rgb[-6:] == "CCFF99"
    assert ws.cell(row=1, column=col["Sold Qty (P90D)"]).fill.fgColor.rgb[-6:] == "E4DFEC"
    assert ws.cell(row=1, column=col["Shop 回覆新的NDRF"]).fill.fgColor.rgb[-6:] == "CCFF99"

    # 資料格重點色
    assert ws.cell(row=2, column=col["RP Type"]).fill.fgColor.rgb[-6:] == "CCFF99"
    assert ws.cell(row=2, column=col["Shop Stock Qty (CM)"]).fill.fgColor.rgb[-6:] == "CCFF99"
    assert ws.cell(row=2, column=col["Sold Qty (P90D)"]).fill.fgColor.rgb[-6:] == "E4DFEC"
    # 第二列 Sold Qty = 0 → 無賣 → 淡紅
    sold_cell = ws.cell(row=3, column=col[_SHOP_SIMPLIFY_SOLD_COLUMN])
    assert sold_cell.value == "無賣"
    assert sold_cell.fill.fgColor.rgb[-6:] == "F2DCDB"

    # 欄寬與隱藏欄
    assert ws.column_dimensions["A"].hidden is True
    assert ws.column_dimensions["C"].hidden is True
    assert round(ws.column_dimensions["A"].width, 2) == 79.71
    assert round(ws.column_dimensions["E"].width, 2) == 46.43

    # 數字格式
    assert ws.cell(row=2, column=col["Shop Monthly Sold Qty (P90D)"]).number_format.startswith("_(* #,##0")
    assert ws.cell(row=2, column=col["Safety VS Monthly Sold Qty"]).number_format == "0%"


def test_excel_red_highlight_rules():
    """Item Status＝Discontinued、RP Type＝ND、過去90日有無存貨＝無存貨 → 紅色底；
    比對忽略前後空白與大小寫；RP Type 的紅色底蓋過該欄綠色；「無賣」淡紅不受影響。"""
    df = _df([
        {"SKU": 1, "Item Status": "Discontinued", "RP Type": "ND",
         "Sold Qty (P90D)": 0, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
        {"SKU": 2, "Item Status": "Active", "RP Type": "RF",
         "Sold Qty (P90D)": 5, "Shop Stock Qty (LM)": 3, "Shop Stock Qty (CM)": 1},
        {"SKU": 3, "Item Status": " discontinued ", "RP Type": "nd",
         "Sold Qty (P90D)": 1, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 2},
    ])
    raw, _ = transform_shop_simplify(df)
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    col = {name: i + 1 for i, name in enumerate([c.value for c in ws[1]])}

    def rgb(row, name):
        return str(ws.cell(row=row, column=col[name]).fill.start_color.rgb)[-6:]

    # 第一列：三個條件同時成立
    assert rgb(2, "Item Status") == _SHOP_SIMPLIFY_RED
    assert rgb(2, "RP Type") == _SHOP_SIMPLIFY_RED
    assert ws.cell(row=2, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).value == _SHOP_SIMPLIFY_STOCK_NO
    assert rgb(2, _SHOP_SIMPLIFY_STOCK_COLUMN) == _SHOP_SIMPLIFY_RED
    # 「無賣」淡紅與新紅色底各自獨立（同一列可同時出現）
    assert rgb(2, _SHOP_SIMPLIFY_SOLD_COLUMN) == "F2DCDB"

    # 第二列：沒有命中任何條件，RP Type 維持綠色、其餘無填色
    assert ws.cell(row=3, column=col["Item Status"]).fill.fill_type is None
    assert rgb(3, "RP Type") == "CCFF99"
    assert ws.cell(row=3, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).fill.fill_type is None

    # 第三列：來源值前後空白／小寫亦命中（Item Status、RP Type 紅底），有存貨不套紅底
    assert rgb(4, "Item Status") == _SHOP_SIMPLIFY_RED
    assert rgb(4, "RP Type") == _SHOP_SIMPLIFY_RED
    assert ws.cell(row=4, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).value == _SHOP_SIMPLIFY_STOCK_YES
    assert ws.cell(row=4, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).fill.fill_type is None


def test_excel_red_highlight_skips_missing_columns():
    """來源缺 Item Status 欄時該條件自動略過，其餘兩個條件照常標示。"""
    df = _df([
        {"SKU": 1, "RP Type": "ND", "Sold Qty (P90D)": 1,
         "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
    ])
    raw, _ = transform_shop_simplify(df)
    assert "Item Status" not in raw.columns
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    col = {name: i + 1 for i, name in enumerate([c.value for c in ws[1]])}
    assert str(ws.cell(row=2, column=col["RP Type"]).fill.start_color.rgb)[-6:] == _SHOP_SIMPLIFY_RED
    assert str(ws.cell(row=2, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).fill.start_color.rgb)[-6:] == _SHOP_SIMPLIFY_RED


def test_excel_freeze_panes_after_sku_desc():
    df = _df([{"SKU": 1}])
    raw, _ = transform_shop_simplify(df)
    buf = generate_excel_shop_simplify(raw)
    ws = load_workbook(BytesIO(buf.getvalue()))["Export"]
    from openpyxl.utils import get_column_letter
    headers = [c.value for c in ws[1]]
    expected = f"{get_column_letter(headers.index('SKU Desc') + 2)}2"
    assert ws.freeze_panes == expected
    assert ws.auto_filter.ref == ws.dimensions


def test_empty_dataframe_still_writes_header():
    raw = pd.DataFrame(columns=list(BASE) + [
        _SHOP_SIMPLIFY_SOLD_COLUMN, _SHOP_SIMPLIFY_STOCK_COLUMN, *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ])
    buf = generate_excel_shop_simplify(raw)
    wb = load_workbook(BytesIO(buf.getvalue()))
    ws = wb["Export"]
    assert ws.max_row == 1
    assert [c.value for c in ws[1]][-5] == _SHOP_SIMPLIFY_SOLD_COLUMN


# ──────────────────────────────────────────────────────────────────────────────
# 8. 指定店舖模式：只輸出該店、兩個 Top 80% 判定
# ──────────────────────────────────────────────────────────────────────────────
def _site_rows():
    """HA21（Non Tourist）A70／B10／C10／D5／E5；HA20 同 Nature 的 A 賣 1000；
    HA19（Tourist）的 E 賣 9999（不得計入 Non Tourist 的 Top 80% 母體）。"""
    return [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 70},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 10},
        {"SKU": "C", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 10},
        {"SKU": "D", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 5},
        {"SKU": "E", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 5},
        {"SKU": "A", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 1000},
        {"SKU": "E", "Site Code": "HA19", "Shop Nature": "Tourist", "Sold Qty (P90D)": 9999},
    ]


def test_site_mode_registry_entry_resolves_to_functions():
    entry = MODE_REGISTRY["店舖精簡SKU模式(指定店舖)"]
    mod = importlib.import_module(entry["module"])
    assert callable(getattr(mod, entry["transform"]))
    assert callable(getattr(mod, entry["generate_excel"]))


def test_site_mode_outputs_only_selected_shop():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    assert list(raw["Site Code"]) == ["HA21"] * 5
    assert sorted(raw["SKU"].tolist()) == ["A", "B", "C", "D", "E"]
    assert len(raw) == 5


def test_site_top80_uses_cumulative_80_with_tie_group():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    flags = dict(zip(raw["SKU"], raw[_shop_simplify_site_top80_column("HA21")]))
    # 70＋10 已達 100 的 80%；同為 10 件的 C 一併納入，5 件的 D／E 排除
    assert flags == {"A": _SHOP_SIMPLIFY_TOP80_YES, "B": _SHOP_SIMPLIFY_TOP80_YES,
                     "C": _SHOP_SIMPLIFY_TOP80_YES, "D": _SHOP_SIMPLIFY_TOP80_NO,
                     "E": _SHOP_SIMPLIFY_TOP80_NO}


def test_nature_top80_aggregates_same_nature_only():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    flags = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN]))
    # Non Tourist 合計：A 1070、B 10、C 10、D 5、E 5；80% 門檻 880 → 只有 A
    # HA19（Tourist）的 E 9999 不得計入，否則 E 會變成「是」
    assert flags == {"A": _SHOP_SIMPLIFY_TOP80_YES, "B": _SHOP_SIMPLIFY_TOP80_NO,
                     "C": _SHOP_SIMPLIFY_TOP80_NO, "D": _SHOP_SIMPLIFY_TOP80_NO,
                     "E": _SHOP_SIMPLIFY_TOP80_NO}


def test_top80_mask_zero_and_negative_sales_all_false():
    qty = pd.Series([0.0, 0.0, -5.0, np.nan], index=["A", "B", "C", "D"])
    assert list(_shop_simplify_top80_mask(qty)) == [False] * 4
    assert list(_shop_simplify_top80_mask(pd.Series(dtype=float))) == []


def test_top80_mask_long_tail_protection():
    # 全部 SKU 同為 1 件（沒有更高銷量者）→ 維持全組納入，不清空分類
    qty_same = pd.Series([1.0, 1.0, 1.0], index=["A", "B", "C"])
    assert list(_shop_simplify_top80_mask(qty_same)) == [True, True, True]
    # 有高銷量者且達標點落在 1 件長尾：只保留 > 1 件者，避免整個分類 100% 入選
    qty_tail = pd.Series([10.0, 1.0, 1.0, 1.0, 1.0, 1.0], index=list("ABCDEF"))
    assert list(_shop_simplify_top80_mask(qty_tail)) == [True, False, False, False, False, False]


def test_site_top80_column_name_and_order_before_reply_columns():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    site_col = _shop_simplify_site_top80_column("HA21")
    assert site_col == "是否HA21的Top 80%（件數）"
    cols = list(raw.columns)
    index = cols.index(_SHOP_SIMPLIFY_STOCK_COLUMN)
    assert cols[index + 1:index + 5] == [
        site_col,
        _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN,
        _shop_simplify_compare_column("HA21"),
        _SHOP_SIMPLIFY_SCT_COLUMN,
    ]
    assert cols[-3:] == _SHOP_SIMPLIFY_REPLY_COLUMNS
    for col in _SHOP_SIMPLIFY_REPLY_COLUMNS:
        assert list(raw[col]) == [""] * len(raw)


def test_site_mode_missing_shop_nature_leaves_column_blank_and_warns():
    df = _df(_site_rows()).drop(columns=["Shop Nature"])
    raw, warnings = transform_shop_simplify_site(df, "HA21")
    assert list(raw[_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN]) == [""] * len(raw)
    assert any("缺少「Shop Nature」" in x for x in warnings)


def test_site_mode_blank_shop_nature_leaves_column_blank_and_warns():
    rows = [dict(r, **{"Shop Nature": ""}) for r in _site_rows()]
    raw, warnings = transform_shop_simplify_site(_df(rows), "HA21")
    assert list(raw[_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN]) == [""] * len(raw)
    assert any("Shop Nature 空白" in x for x in warnings)


def test_site_mode_zero_total_sales_all_no_and_warns():
    rows = [dict(r, **{"Sold Qty (P90D)": 0}) for r in _site_rows()]
    raw, warnings = transform_shop_simplify_site(_df(rows), "HA21")
    site_col = _shop_simplify_site_top80_column("HA21")
    assert list(raw[site_col]) == [_SHOP_SIMPLIFY_TOP80_NO] * len(raw)
    assert list(raw[_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN]) == [_SHOP_SIMPLIFY_TOP80_NO] * len(raw)
    assert any("合計為 0" in x for x in warnings)


def test_site_mode_invalid_site_raises():
    with pytest.raises(ValueError, match="HA99"):
        transform_shop_simplify_site(_df(_site_rows()), "HA99")
    with pytest.raises(ValueError, match="未提供指定店舖"):
        transform_shop_simplify_site(_df(_site_rows()), "  ")


def test_site_mode_case_insensitive_site_match():
    raw, warnings = transform_shop_simplify_site(_df(_site_rows()), " ha21 ")
    assert set(raw["Site Code"]) == {"HA21"}
    assert _shop_simplify_site_top80_column("HA21") in raw.columns
    assert any("大小寫不敏感" in x for x in warnings)


def test_site_mode_single_shop_nature_warns_nature_equals_shop():
    df = _df([{"SKU": 1, "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 5}])
    _, warnings = transform_shop_simplify_site(df, "HA21")
    assert any("只有 1 間店舖" in x for x in warnings)


def test_site_mode_rerun_replaces_old_top80_columns():
    first, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    second, _ = transform_shop_simplify_site(first, "HA21")
    site_col = _shop_simplify_site_top80_column("HA21")
    assert list(second.columns).count(site_col) == 1
    assert list(second.columns).count(_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN) == 1


def test_site_mode_stats_counts():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    stats = shop_simplify_site_stats(raw, "HA21")
    assert stats["rows"] == 5
    assert stats["skus"] == 5
    assert stats["site_top80"] == 3
    assert stats["nature_top80"] == 1
    assert stats["neither"] == 2
    assert stats["sold_no"] == 0
    assert stats["stock_no"] == 0
    assert stats["site"] == "HA21"
    assert stats["nature"] == "Non Tourist"


def test_site_mode_excel_headers_widths_and_summary():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))
    ws = wb["Export"]
    headers = [c.value for c in ws[1]]
    site_col = _shop_simplify_site_top80_column("HA21")
    assert headers == list(raw.columns)
    assert headers[-6:] == [
        site_col, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN, _shop_simplify_compare_column("HA21"),
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    # 指定店舖變體不加原模式的「是否該店的Top 80%」，避免兩個同義欄並存
    assert _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN not in headers
    assert round(ws.column_dimensions[get_column_letter(headers.index(site_col) + 1)].width, 2) == 22.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN) + 1)].width, 2) == 26.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(_shop_simplify_compare_column("HA21")) + 1)].width, 2) == 26.0
    assert ws.freeze_panes == f"{get_column_letter(headers.index('SKU Desc') + 2)}2"
    assert wb.sheetnames == ["說明", "Summary", "Export"]


def test_top_judgement_yes_cells_are_green():
    """四個 Top 判定欄（店舖／同Nature × 件數／金額）值為「是」時綠色底，「否」不著色；
    比對忽略前後空白與大小寫。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Sold Qty (P90D)": 100,
         "Net Sales (M-2)": 100, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "B", "Site Code": "HA21", "Sold Qty (P90D)": 1,
         "Net Sales (M-2)": 1, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Export"]
    col = {name: i + 1 for i, name in enumerate([c.value for c in ws[1]])}

    def rgb(row, name):
        return str(ws.cell(row=row, column=col[name]).fill.start_color.rgb)[-6:]

    for name in (
        "是否HA21的Top 80%（件數）",
        "是否同Shop Nature的Top 80%（件數）",
        "是否HA21的Top 80%（金額）",
        "是否同Shop Nature的Top 80%（金額）",
    ):
        assert ws.cell(row=2, column=col[name]).value == _SHOP_SIMPLIFY_TOP80_YES
        assert rgb(2, name) == "CCFF99"          # 「是」→ 綠色底
        assert ws.cell(row=3, column=col[name]).value == _SHOP_SIMPLIFY_TOP80_NO
        assert ws.cell(row=3, column=col[name]).fill.fill_type is None   # 「否」不著色


def test_sct_presets_cover_all_sixteen_cases():
    """所有內建方案都覆蓋 16 種情況，值只可以是選項之一；
    情況鍵為（件數店舖、件數同Nature、金額店舖、金額同Nature），共 16 個且不重複。"""
    assert len(_SHOP_SIMPLIFY_SCT_CASES) == 16
    assert len(set(_SHOP_SIMPLIFY_SCT_CASES)) == 16
    for name, rules in _SHOP_SIMPLIFY_SCT_PRESETS.items():
        assert set(rules) == set(_SHOP_SIMPLIFY_SCT_CASES), name
        assert all(v in _SHOP_SIMPLIFY_SCT_OPTIONS for v in rules.values()), name
        assert any(v == _SHOP_SIMPLIFY_SCT_PREFERRED for v in rules.values()), name
    # 件數優先：任一件數 Top 即首選RF（12 種）
    qty_rules = _SHOP_SIMPLIFY_SCT_PRESETS["件數優先（任一件數 Top → 首選RF）"]
    assert qty_rules["YYYY"] == "首選RF"
    assert qty_rules["YNNN"] == "首選RF"
    assert qty_rules["NNYY"] == ""      # 只有金額 Top、件數全非 Top → 留空
    assert qty_rules["NNNN"] == ""


def test_sct_tier_preset_is_default_and_maps_three_levels():
    """預設「三級建議」：件數與金額各判一次，取較高的一級——
    兩者皆是 → 首選RF；僅同Nature → 次選RF；僅店舖 → 建議RF；兩者皆非 → 留空（由 Shop/OM 判斷）。"""
    assert "三級建議" in _SHOP_SIMPLIFY_SCT_DEFAULT_PRESET
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    expected = {
        "YYYY": "首選RF", "YYYN": "首選RF", "YYNY": "首選RF", "YYNN": "首選RF",
        "YNYY": "首選RF", "YNYN": "建議RF", "YNNY": "次選RF", "YNNN": "建議RF",
        "NYYY": "首選RF", "NYYN": "次選RF", "NYNY": "次選RF", "NYNN": "次選RF",
        "NNYY": "首選RF", "NNYN": "建議RF", "NNNY": "次選RF", "NNNN": "",
    }
    assert rules == expected
    assert "建議ND" not in _SHOP_SIMPLIFY_SCT_OPTIONS


def test_sct_case_text_and_compare_labels():
    """情況鍵可轉為人看的說明與兩個對比標籤（與 Export 的對比欄一致）。"""
    assert _shop_simplify_sct_case_text("YYYY") == "件數兩邊都是 Top；金額兩邊都是 Top"
    assert _shop_simplify_sct_case_text("YNNN") == "只有本店件數 Top；金額兩邊都不是 Top"
    assert _shop_simplify_sct_case_compare("YNYY") == (_SHOP_SIMPLIFY_COMPARE_SHOP_ONLY, _SHOP_SIMPLIFY_COMPARE_BOTH)
    assert _shop_simplify_sct_case_compare("NNNN") == (_SHOP_SIMPLIFY_COMPARE_NEITHER, _SHOP_SIMPLIFY_COMPARE_NEITHER)


def test_sct_series_maps_cases_and_ignores_unknown():
    """逐列按四個判定欄組出情況鍵；「是」容許前後空白，規則未涵蓋的情況留空。"""
    frame = pd.DataFrame({
        "q_site": ["是" if c[0] == "Y" else "否" for c in _SHOP_SIMPLIFY_SCT_CASES],
        "q_nature": ["是" if c[1] == "Y" else "否" for c in _SHOP_SIMPLIFY_SCT_CASES],
        "v_site": ["是" if c[2] == "Y" else "否" for c in _SHOP_SIMPLIFY_SCT_CASES],
        "v_nature": ["是" if c[3] == "Y" else "否" for c in _SHOP_SIMPLIFY_SCT_CASES],
    })
    rules = {case: f"建議-{case}" for case in _SHOP_SIMPLIFY_SCT_CASES}
    out = _shop_simplify_sct_series(frame, rules, ["q_site", "q_nature", "v_site", "v_nature"])
    assert list(out) == [f"建議-{case}" for case in _SHOP_SIMPLIFY_SCT_CASES]

    frame.loc[0, "q_site"] = " 是 "
    out2 = _shop_simplify_sct_series(frame.iloc[[0]], {"YYYY": _SHOP_SIMPLIFY_SCT_PREFERRED}, ["q_site", "q_nature", "v_site", "v_nature"])
    assert list(out2) == [_SHOP_SIMPLIFY_SCT_PREFERRED]

    out3 = _shop_simplify_sct_series(frame, {"YYYY": _SHOP_SIMPLIFY_SCT_PREFERRED}, ["q_site", "q_nature", "v_site", "v_nature"])
    assert out3.iloc[0] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert (out3.iloc[1:] == "").all()


def test_site_mode_sct_rules_fill_column_and_show_it():
    """指定店舖模式提供 sct_rules 時按情況填入 SCT建議；匯出時該欄保持顯示（不再隱藏）。"""
    rows = _site_rows_with_net()
    raw, warns = transform_shop_simplify_site(
        _df(rows), "HA21", data_date=date(2026, 11, 12),
        sct_rules=_SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET],
    )
    sct = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))
    # 件數 Top＝A、B、C（B／C 同銷量 10，整組納入）、金額 Top＝A → 預設四級建議：
    # A＝兩者皆是（首選RF）；B／C＝僅店舖（建議RF）；D／E＝兩者皆非（留空，由 Shop/OM 判斷）
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert sct["B"] == "建議RF"
    assert sct["C"] == "建議RF"
    assert sct["D"] == "" and sct["E"] == ""
    assert any("SCT建議" in w for w in warns)

    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    from openpyxl.utils import get_column_letter
    assert not ws.column_dimensions[get_column_letter(headers.index(_SHOP_SIMPLIFY_SCT_COLUMN) + 1)].hidden
    # 其餘兩個回覆欄仍然留空
    ndrf_idx = headers.index(_SHOP_SIMPLIFY_NDRF_COLUMN) + 1
    assert all(
        (ws.cell(row=r, column=ndrf_idx).value in (None, ""))
        for r in range(2, ws.max_row + 1)
    )


def test_summary_adds_sct_block_when_filled():
    """SCT建議 有值時 Summary 多一個分佈區塊；沒有值時不加（維持原有區塊數）。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active", "RP Type": "RF",
         "Sold Qty (P90D)": 100, "Net Sales (M-2)": 1000.0,
         "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active", "RP Type": "RF",
         "Sold Qty (P90D)": 1, "Net Sales (M-2)": 1.0,
         "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
    ]
    rules = {"YYYY": _SHOP_SIMPLIFY_SCT_PREFERRED}
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules)
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]
    header, first, total = _summary_block(summary, "計數 - SKU：SCT建議")
    assert header == ["列標籤", "首選RF", "總計"]
    assert first == ["01 - SKIN CARE", 1, 1]
    assert total == ["總計", 1, 1]

    raw_blank, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    summary_blank = load_workbook(BytesIO(generate_excel_shop_simplify(raw_blank, site_view=True).getvalue()))["Summary"]
    titles = [
        summary_blank.cell(row=i, column=1).value for i in range(1, summary_blank.max_row + 1)
        if isinstance(summary_blank.cell(row=i, column=1).value, str)
        and summary_blank.cell(row=i, column=1).value.startswith("計數 - SKU")
    ]
    assert all("SCT建議" not in str(x) for x in titles)


def test_adj_sst_private_label_cells_are_orange():
    """Adj. SST 含「03 - Private Label」（大小寫、前後空白不拘）的資料格填醒目橙色；
    其他 Adj. SST 值（01 - Local／04 - Sole Agent）不著色。"""
    def rgb(ws, row, name):
        col = {c.value: i + 1 for i, c in enumerate(ws[1])}[name]
        cell = ws.cell(row=row, column=col)
        return str(cell.fill.start_color.rgb)[-6:] if cell.fill.fill_type else None

    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. SST": "03 - Private Label -(1)Major", "Sold Qty (P90D)": 100},
        {"SKU": "B", "Site Code": "HA21", "Adj. SST": "  03 - PRIVATE LABEL  ", "Sold Qty (P90D)": 50},
        {"SKU": "C", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "D", "Site Code": "HA21", "Adj. SST": "04 - Sole Agent -(2)Perfume", "Sold Qty (P90D)": 5},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Export"]

    sku_col = {c.value: i + 1 for i, c in enumerate(ws[1])}["SKU"]
    order = [ws.cell(row=r, column=sku_col).value for r in range(2, ws.max_row + 1)]
    assert order == ["A", "B", "C", "D"]  # Brand／SKU 排序
    assert rgb(ws, 2, "Adj. SST") == _SHOP_SIMPLIFY_PRIVATE_LABEL_FILL
    assert rgb(ws, 3, "Adj. SST") == _SHOP_SIMPLIFY_PRIVATE_LABEL_FILL
    assert rgb(ws, 4, "Adj. SST") is None
    assert rgb(ws, 5, "Adj. SST") is None
    # 其他欄不受影響（例如 RP Type 仍按原規則著色）
    assert rgb(ws, 2, "RP Type") == "CCFF99"


def test_original_mode_sct_four_cases():
    """原模式（多店輸出）只有件數／金額兩個判定，4 種情況：
    兩者皆是→首選RF、只有件數→次選RF、只有金額→建議RF、兩者皆非→留空。"""
    assert _SHOP_SIMPLIFY_SCT_SHOP_CASES == ("YY", "YN", "NY", "NN")
    assert _shop_simplify_sct_shop_case_text("YN") == "只有件數 Top"

    rows = [
        # E：件數 200、金額 9000 → 兩邊都 Top（YY）
        {"SKU": "E", "Site Code": "HA21", "Sold Qty (P90D)": 200,
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 9000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        # A：件數 100（Top）、金額 1（非 Top）→ YN
        {"SKU": "A", "Site Code": "HA21", "Sold Qty (P90D)": 100,
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 1.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        # C：件數 10（非 Top）、金額 5000（Top）→ NY
        {"SKU": "C", "Site Code": "HA21", "Sold Qty (P90D)": 10,
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 5000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        # B、D：兩邊都非 Top → NN
        {"SKU": "B", "Site Code": "HA21", "Sold Qty (P90D)": 50,
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 1.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "D", "Site Code": "HA21", "Sold Qty (P90D)": 1,
         "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Net Sales (M-2)": 1.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
    ]
    raw, warns = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT)
    sct = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct == {"E": "首選RF", "A": "次選RF", "C": "建議RF", "B": "", "D": ""}
    assert any("SCT建議" in w for w in warns)

    # 自訂：把「只有金額 Top」也升為首選RF
    custom = dict(_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT, NY="首選RF")
    raw2, _ = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12), sct_rules=custom)
    assert dict(zip(raw2["SKU"], raw2[_SHOP_SIMPLIFY_SCT_COLUMN]))["C"] == "首選RF"

    # 不傳規則時維持原本行為（一律留空）
    raw3, _ = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12))
    assert (raw3[_SHOP_SIMPLIFY_SCT_COLUMN].fillna("").astype(str) == "").all()

    # Summary 出現 SCT建議 分佈區塊
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Summary"]
    titles = [
        summary.cell(row=i, column=1).value for i in range(1, summary.max_row + 1)
        if isinstance(summary.cell(row=i, column=1).value, str)
        and summary.cell(row=i, column=1).value.startswith("計數 - SKU：SCT")
    ]
    assert titles


def test_sct_leaves_discontinued_rows_blank_in_both_modes():
    """Item Status＝Discontinued（大小寫、前後空白不拘）的 SKU 一律留空，
    即使 Top 判定命中規則；warning 會註明被留空的列數。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "Sold Qty (P90D)": 400,
         "Net Sales (M-2)": 18000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Discontinued",
         "Sold Qty (P90D)": 300,
         "Net Sales (M-2)": 12000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "C", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "  discontinued  ",
         "Sold Qty (P90D)": 30,
         "Net Sales (M-2)": 1200.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
    ]
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, warns = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules)
    sct = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert sct["B"] == "" and sct["C"] == ""
    assert any(_SHOP_SIMPLIFY_SCT_SKIP_STATUS in w and "2 列" in w for w in warns)

    raw2, warns2 = transform_shop_simplify(
        _df(rows), data_date=date(2026, 11, 12), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT
    )
    sct2 = dict(zip(raw2["SKU"], raw2[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct2["A"] != "" and sct2["B"] == "" and sct2["C"] == ""
    assert any(_SHOP_SIMPLIFY_SCT_SKIP_STATUS in w for w in warns2)

    # Summary 的 SCT建議 分佈只計有值的列
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]
    _, first, total = _summary_block(summary, "計數 - SKU：SCT建議")
    assert total[-1] == 1


def test_sct_buyer_cara_tsoi_nd_marked_for_buyer_decision():
    """Buyer＝123 - Cara Tsoi 且 RP Type＝ND 的列不套用情況表，改標示「需由Buyer決定」；
    同一 Buyer 的 RF 貨品、其他 Buyer 的 ND 貨品照常套用；Discontinued 仍然優先留空。
    兩個模式都生效，Export 該格填淺黃底，Summary 多一行／一欄同名分類。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Buyer": _SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER,
         "RP Type": "ND", "Item Status": "Active", "Adj. MCH1": "01 - SKIN CARE",
         "Sold Qty (P90D)": 400,
         "Net Sales (M-2)": 18000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "B", "Site Code": "HA21", "Buyer": _SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER,
         "RP Type": "RF", "Item Status": "Active", "Adj. MCH1": "01 - SKIN CARE",
         "Sold Qty (P90D)": 300,
         "Net Sales (M-2)": 12000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "C", "Site Code": "HA21", "Buyer": "127 - Grace Wong",
         "RP Type": "ND", "Item Status": "Active", "Adj. MCH1": "01 - SKIN CARE",
         "Sold Qty (P90D)": 200,
         "Net Sales (M-2)": 6000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "D", "Site Code": "HA21", "Buyer": _SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER,
         "RP Type": "ND", "Item Status": "Discontinued", "Adj. MCH1": "01 - SKIN CARE",
         "Sold Qty (P90D)": 100,
         "Net Sales (M-2)": 3000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
    ]
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, warns = transform_shop_simplify_site(
        _df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules
    )
    sct = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_BUYER_ND_VALUE
    assert sct["B"] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert sct["C"] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert sct["D"] == ""                       # 停售品優先留空
    assert any(_SHOP_SIMPLIFY_SCT_BUYER_ND_BUYER in w and "1 列" in w for w in warns)

    raw2, _ = transform_shop_simplify(
        _df(rows), data_date=date(2026, 11, 12), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT
    )
    sct2 = dict(zip(raw2["SKU"], raw2[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct2["A"] == _SHOP_SIMPLIFY_SCT_BUYER_ND_VALUE
    assert sct2["D"] == ""

    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))
    ws = wb["Export"]
    cols = {c.value: i + 1 for i, c in enumerate(ws[1])}
    assert ws.cell(row=2, column=cols[_SHOP_SIMPLIFY_SCT_COLUMN]).fill.start_color.rgb[-6:] == _SHOP_SIMPLIFY_SCT_BUYER_ND_FILL
    assert ws.cell(row=3, column=cols[_SHOP_SIMPLIFY_SCT_COLUMN]).fill.fill_type is None

    header, _, total = _summary_block(wb["Summary"], "計數 - SKU：SCT建議")
    assert _SHOP_SIMPLIFY_SCT_BUYER_ND_VALUE in header
    assert total[-1] == 3                        # 首選RF 2＋需由Buyer決定 1（停售品不計）


def test_buyer_nd_mask_tolerates_spacing_and_case():
    """Buyer 比對忽略大小寫、前後空白與「-」兩側空白；RP Type 只認 ND。"""
    df = pd.DataFrame([
        {"Buyer": "123 - Cara Tsoi", "RP Type": "ND"},
        {"Buyer": "  123-Cara Tsoi ", "RP Type": "nd"},
        {"Buyer": "123 - Cara Tsoi", "RP Type": "RF"},
        {"Buyer": "127 - Grace Wong", "RP Type": "ND"},
        {"Buyer": None, "RP Type": "ND"},
    ])
    assert _shop_simplify_buyer_nd_mask(df).tolist() == [True, True, False, False, False]
    assert _shop_simplify_buyer_nd_mask(pd.DataFrame({"Buyer": ["123 - Cara Tsoi"]})).tolist() == [False]


def test_summary_adds_sct_by_status_and_rp_type_blocks():
    """SCT建議 有值時 Summary 另加兩個交叉區塊：SCT建議 × Item Status 與 × RP Type；
    列為各建議值（含「（留空）」），列名按建議值填色（首選RF 綠、留空 灰）。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "RP Type": "RF", "Sold Qty (P90D)": 400,
         "Net Sales (M-2)": 18000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "RP Type": "RF", "Sold Qty (P90D)": 300,
         "Net Sales (M-2)": 12000.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "C", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "RP Type": "RF", "Sold Qty (P90D)": 30,
         "Net Sales (M-2)": 1200.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "D", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active",
         "RP Type": "RF", "Sold Qty (P90D)": 6,
         "Net Sales (M-2)": 200.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "E", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Discontinued",
         "RP Type": "ND", "Sold Qty (P90D)": 5,
         "Net Sales (M-2)": 100.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
        {"SKU": "F", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Discontinued",
         "RP Type": "ND", "Sold Qty (P90D)": 4,
         "Net Sales (M-2)": 80.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0},
    ]
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules)
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    def read_block(title):
        """回傳 (欄標籤, {列標籤: 各欄值}, 總計列, 區塊起始列)。"""
        block_start = next(
            i for i in range(1, summary.max_row + 1)
            if summary.cell(row=i, column=1).value == title
        )
        header = []
        col = 2
        while summary.cell(row=block_start + 1, column=col).value is not None:
            header.append(summary.cell(row=block_start + 1, column=col).value)
            col += 1
        rows, r = {}, block_start + 2
        while summary.cell(row=r, column=1).value not in (None, "總計"):
            rows[summary.cell(row=r, column=1).value] = [
                summary.cell(row=r, column=c).value for c in range(2, 2 + len(header))
            ]
            r += 1
        total = [summary.cell(row=r, column=c).value for c in range(1, 2 + len(header))]
        return header, rows, total, block_start

    header, rows, total, _ = read_block("計數 - SKU：SCT建議 × Item Status")
    assert header == ["Active", "Discontinued", "總計"]
    assert rows[_SHOP_SIMPLIFY_SCT_PREFERRED] == [2, None, 2]
    assert rows[_SHOP_SIMPLIFY_SCT_BLANK_LABEL] == [2, 2, 4]
    assert total == ["總計", 4, 2, 6]

    header, rows, total, _ = read_block("計數 - SKU：SCT建議 × RP Type")
    assert header == ["RF", "ND", "總計"]
    assert rows[_SHOP_SIMPLIFY_SCT_PREFERRED] == [2, None, 2]
    assert rows[_SHOP_SIMPLIFY_SCT_BLANK_LABEL] == [2, 2, 4]
    assert total == ["總計", 4, 2, 6]

    # 顏色：首選RF 綠、留空 灰；「總計」列不填色
    def rgb(row):
        cell = summary.cell(row=row, column=1)
        return str(cell.fill.start_color.rgb)[-6:] if cell.fill.fill_type else None

    for title in ("計數 - SKU：SCT建議 × Item Status", "計數 - SKU：SCT建議 × RP Type"):
        _, _, _, block_start = read_block(title)
        row_no = block_start + 2
        seen = {}
        while summary.cell(row=row_no, column=1).value not in (None, "總計"):
            seen[summary.cell(row=row_no, column=1).value] = row_no
            row_no += 1
        assert rgb(seen[_SHOP_SIMPLIFY_SCT_PREFERRED]) == _SHOP_SIMPLIFY_SCT_FILLS[_SHOP_SIMPLIFY_SCT_PREFERRED]
        assert rgb(seen[_SHOP_SIMPLIFY_SCT_BLANK_LABEL]) == _SHOP_SIMPLIFY_SCT_FILLS[_SHOP_SIMPLIFY_SCT_BLANK_LABEL]
        assert rgb(row_no) is None  # 總計列

    # 原本的 × SCT建議 區塊欄名亦已按建議值填色
    header_row = next(
        r for r in range(1, summary.max_row + 1)
        if summary.cell(row=r, column=1).value == "計數 - SKU：SCT建議"
    )
    header_cell = summary.cell(row=header_row + 1, column=2)
    assert header_cell.value == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert str(header_cell.fill.start_color.rgb)[-6:] == _SHOP_SIMPLIFY_SCT_FILLS[_SHOP_SIMPLIFY_SCT_PREFERRED]


def test_summary_adds_percent_block_after_each_count_block():
    """每個計數區塊之後緊接「佔比 - SKU：…」區塊：欄名與版面相同，數值為佔該區塊總計的
    百分比（格式 0.0%），總計列各欄加起來為 100.0%；計數區塊本身不變。"""
    rows = [
        {"SKU": sku, "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": status, "RP Type": "RF", "Sold Qty (P90D)": qty,
         "Net Sales (M-2)": 100.0, "Net Sales (M-1)": 0.0, "Net Sales (CM - MTD)": 0.0}
        for sku, status, qty in (
            ("A", "Active", 40), ("B", "Active", 30), ("C", "Active", 20),
            ("D", "Discontinued", 10),
        )
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    summary = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    def find(title):
        return next(
            r for r in range(1, summary.max_row + 1)
            if summary.cell(row=r, column=1).value == title
        )

    count_row = find("計數 - SKU")
    pct_row = find("佔比 - SKU")
    # 兩個區塊的欄名完全相同（列標籤、Active、Discontinued、總計）
    assert [summary.cell(row=count_row + 1, column=c).value for c in range(1, 5)] == [
        summary.cell(row=pct_row + 1, column=c).value for c in range(1, 5)
    ]
    # 計數區塊維持原值
    assert [summary.cell(row=count_row + 2, column=c).value for c in range(1, 5)] == [
        "01 - SKIN CARE", 3, 1, 4,
    ]
    # 佔比區塊：3/4、1/4，右下角 100.0%，全部以 0.0% 顯示
    first = [summary.cell(row=pct_row + 2, column=c).value for c in range(1, 5)]
    assert first[0] == "01 - SKIN CARE"
    assert first[1] == pytest.approx(0.75) and first[2] == pytest.approx(0.25)
    assert first[3] == pytest.approx(1.0)
    assert all(
        summary.cell(row=pct_row + 2, column=c).number_format == "0.0%" for c in range(2, 5)
    )
    total = [summary.cell(row=pct_row + 3, column=c).value for c in range(1, 5)]
    assert total[0] == "總計" and total[1] == pytest.approx(0.75) and total[-1] == pytest.approx(1.0)

    # 其他計數區塊亦各有一個佔比版本
    for suffix in ("RP Type", "Item Status × RP Type"):
        assert find(f"計數 - SKU：{suffix}") and find(f"佔比 - SKU：{suffix}")


def test_guide_sheet_documents_sct_cases_and_colours():
    """「說明」為第一張工作表，並以店舖為讀者：先講店舖要填哪兩欄、SCT建議 只是參考，
    再列出本次輸出概況、16 種判定組合（含本檔 SKU 數與實際寫入的建議）、各值意思與顏色說明。"""
    rows = _site_rows_with_net()
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules)
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))
    assert wb.sheetnames == ["說明", "Summary", "Export"]
    ws = wb["說明"]

    assert ws["B1"].value == "店舖精簡SKU模式 — 輸出說明"
    assert str(ws["B2"].value).startswith("本次輸出：")
    assert "SCT建議 已填寫" in str(ws["B2"].value)

    header_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=2).value == "編號")
    assert [ws.cell(row=header_row, column=c).value for c in range(2, 9)] == [
        "編號", "件數－店舖", "件數－同 Shop Nature", "金額－店舖", "金額－同 Shop Nature",
        "本檔 SKU 數", "本檔 SCT建議",
    ]
    cases = [
        [ws.cell(row=r, column=c).value for c in range(2, 9)]
        for r in range(header_row + 1, header_row + 17)
    ]
    assert len(cases) == 16
    assert [row[0] for row in cases] == list(range(1, 17))
    # 情況鍵（是＝Y、否＝N），與 SCT 規則的情況鍵一致
    keys = ["".join("Y" if row[i] == "是" else "N" for i in (1, 2, 3, 4)) for row in cases]
    assert keys == list(_SHOP_SIMPLIFY_SCT_CASES)
    assert sum(row[5] for row in cases) == len(raw)
    for row in cases:
        assert row[6] in (
            _SHOP_SIMPLIFY_SCT_OPTIONS[1], _SHOP_SIMPLIFY_SCT_OPTIONS[2],
            _SHOP_SIMPLIFY_SCT_OPTIONS[3], "（留空）",
        )
    assert any(row[6] == _SHOP_SIMPLIFY_SCT_PREFERRED for row in cases)

    text = " ".join(
        str(ws.cell(row=r, column=c).value)
        for r in range(1, ws.max_row + 1)
        for c in range(2, 10)
        if ws.cell(row=r, column=c).value is not None
    )
    assert f"#{_SHOP_SIMPLIFY_PRIVATE_LABEL_FILL}" in text   # 顏色說明有列出 Private Label 橙色
    assert "Top N% 判定與對比欄" in text and "顏色說明" in text

    # 說明以店舖為讀者：SCT建議 是參考、回覆欄才是店舖要填的；留空由 Shop/OM 判斷
    assert "一、店舖要做甚麼" in text
    assert "參考，不是指令" in text
    assert "每列只填 RF 或 ND" in text
    assert "由 Shop/OM 按實際情況判斷" in text
    assert "由 SCT 按實際情況判斷" not in text


def test_guide_sheet_uses_four_cases_for_original_mode():
    """原模式只有件數／金額兩個判定，說明頁的判定組合為 4 種。"""
    rows = _site_rows_with_net()
    raw, _ = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT)
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))
    ws = wb["說明"]

    header_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=2).value == "編號")
    assert [ws.cell(row=header_row, column=c).value for c in range(2, 7)] == [
        "編號", "件數", "金額", "本檔 SKU 數", "本檔 SCT建議",
    ]
    keys = ["".join("Y" if ws.cell(row=r, column=c).value == "是" else "N" for c in (3, 4))
            for r in range(header_row + 1, header_row + 5)]
    assert keys == ["YY", "YN", "NY", "NN"]
    assert sum(ws.cell(row=r, column=5).value for r in range(header_row + 1, header_row + 5)) == len(raw)


def test_now_hkt_returns_utc_plus_8():
    """時間來源固定為香港時間：回傳值必須帶 +08:00 時區（部署環境的系統時區多為 UTC）。"""
    moment = _shop_simplify_now_hkt()
    assert moment.utcoffset() == timedelta(hours=8)
    expected = datetime.now(timezone.utc).astimezone(timezone(timedelta(hours=8)))
    assert abs((moment - expected).total_seconds()) < 60


def test_guide_stamp_and_default_data_date_use_hkt(monkeypatch):
    """說明頁頁尾與預設數據截止日一律用香港時間。

    測試把「現在」固定在 HKT 12 月 1 日 00:30（UTC 仍為 11 月 30 日 16:30）：若程式改用
    系統時區（容器／雲端為 UTC），頁尾會變成執行時的實際時間、數據截止日會退回 11 月 29 日，
    兩種情況都會令此測試失敗。
    """
    fixed = datetime(2026, 12, 1, 0, 30, tzinfo=timezone(timedelta(hours=8)))
    monkeypatch.setattr(shop_simplify_mod, "_shop_simplify_now_hkt", lambda: fixed)

    window = shop_simplify_mod._shop_simplify_net_sales_window()
    assert window["data_date"] == date(2026, 11, 30)
    assert window["label"] == "P91D"   # 30＋31＋30 日

    raw, _ = transform_shop_simplify(_df(_site_rows_with_net()), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT)
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))
    ws = wb["說明"]
    footer = next(
        str(ws.cell(row=r, column=2).value)
        for r in range(ws.max_row, 0, -1)
        if str(ws.cell(row=r, column=2).value or "").startswith("本頁由系統自動產生")
    )
    assert footer.startswith("本頁由系統自動產生：2026-12-01 00:30（HKT）")


def test_site_mode_default_view_hides_non_essential_columns():
    """指定店舖變體匯出（site_view=True）：只顯示使用者指定的回覆表欄位（23 個固定欄＋
    Net Sales (P{N}D) 與六個 Top 判定／對比欄，共 30 欄），其餘欄一律隱藏；欄名與欄序不變。"""
    from openpyxl.utils import get_column_letter

    extra = {
        "Adj. SST": "Local", "Vendor MC": "VMC-1", "Adj. MCH1": "MCH1 - TEST",
        "Item Status": "Active", "Launch Date": 20250101, "Item Class": "A",
        "Supply Source": "W", "Adj. Safety Stock": 6, "OM": "OM1",
        "Shop Name": "HA21", "D001 Stock Qty (CM)": 90, "D001 Net Stock Qty (CM)": 88,
        "Shop Stock Qty (LLM)": 12, "Shop Monthly Sold Qty (P90D)": 40,
        "Safety VS Monthly Sold Qty": 0.15, "Shop Stock Status": "Normal",
        "Sold Qty (CM - MTD)": 4, "Sold Qty (M-2)": 12, "Sold Qty (M-1)": 13,
        "Net Sales (M-2)": 100.0, "Net Sales (M-1)": 110.0, "Net Sales (CM - MTD)": 50.0,
    }
    rows = [dict(r, **extra) for r in _site_rows()]
    # 固定數據截止日（11 月 12 日 → 12＋31＋30＝73 日），令金額欄名固定為 Net Sales (P73D)
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    visible = {
        name for i, name in enumerate(headers, start=1)
        if not ws.column_dimensions[get_column_letter(i)].hidden
    }

    expected = {
        "SKU", "Brand", "SKU Desc", "Buyer", "Adj. SST", "Vendor MC", "Adj. MCH1",
        "Item Status", "Launch Date", "Item Class", "Supply Source", "Site Code",
        "RP Type", "Adj. Safety Stock", "D001 Net Stock Qty (CM)", "Shop Stock Qty (CM)",
        "Sold Qty (P90D)", "Net Sales (P73D)", "Sold Qty (CM - MTD)", "Net Sales (CM - MTD)",
        _SHOP_SIMPLIFY_SOLD_COLUMN, _SHOP_SIMPLIFY_STOCK_COLUMN,
        _shop_simplify_site_top80_column("HA21"),
        _shop_simplify_nature_top_column(),
        _shop_simplify_compare_column("HA21"),
        _shop_simplify_value_site_top_column("HA21"),
        _shop_simplify_value_nature_top_column(),
        _shop_simplify_compare_column("HA21", suffix=_SHOP_SIMPLIFY_VALUE_SUFFIX),
        _SHOP_SIMPLIFY_NDRF_COLUMN, _SHOP_SIMPLIFY_SAFETY_COLUMN,
    }
    assert visible == expected
    # 明細類欄位與 SCT建議 一律隱藏（SCT建議 不在使用者清單內）
    hidden_names = (
        "Item_Shop", "Valuation Class", "MCH2", "MC", "Shop Nature", "Shop Type",
        "Shop Name", "OM", "Shop Monthly Sold Qty (P90D)", "Safety VS Monthly Sold Qty",
        "D001 Stock Qty (CM)", "D001 Stock Qty (LM)", "Shop Stock Qty (LLM)",
        "Shop Stock Qty (LM)", "Sold Qty (M-2)", "Sold Qty (M-1)",
        "Net Sales (M-2)", "Net Sales (M-1)", "Shop Stock Status",
        _SHOP_SIMPLIFY_SCT_COLUMN,
    )
    assert set(hidden_names) - set(headers) <= {"MCH2", "MC", "Shop Type", "D001 Stock Qty (LM)"}
    for name in hidden_names:
        assert name not in visible
    # 欄名與欄序不變（只改顯示狀態）
    assert headers == list(raw.columns)


def test_original_mode_keeps_full_column_view():
    """原模式（多店輸出）不受預設顯示欄影響：只隱藏範本指定的欄，其餘照舊顯示。"""
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify(_df([{"SKU": 1}, {"SKU": 2}]))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    hidden = {
        name for i, name in enumerate(headers, start=1)
        if ws.column_dimensions[get_column_letter(i)].hidden
    }
    assert hidden == {n for n in headers if n in {
        "Item_Shop", "Valuation Class", "MCH2", "MC", "Shop Nature", "Shop Type",
        "D001 Stock Qty (LM)", "D001 Blocked Qty (CM)", "D001 QI Qty (CM)",
        "Turnday (P90D Qty)", "Net Sales (M-2)", "Excess Stock Qty",
        "D001 On Order PO Qty (CM)", "Shop On Order PO Qty (CM)", "Shop Pending Receive (±7 days)",
    }}
    assert _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN not in hidden


def test_site_mode_excel_red_highlight_rules():
    """指定店舖變體共用同一匯出引擎：Discontinued／ND／無存貨同樣以紅色底標示。"""
    df = _df([
        {"SKU": "A", "Site Code": "HA21", "Item Status": "Discontinued", "RP Type": "ND",
         "Sold Qty (P90D)": 5, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0},
        {"SKU": "B", "Site Code": "HA21", "Item Status": "Active", "RP Type": "RF",
         "Sold Qty (P90D)": 1, "Shop Stock Qty (LM)": 2, "Shop Stock Qty (CM)": 0},
    ])
    raw, _ = transform_shop_simplify_site(df, "HA21")
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    col = {name: i + 1 for i, name in enumerate([c.value for c in ws[1]])}

    def rgb(row, name):
        return str(ws.cell(row=row, column=col[name]).fill.start_color.rgb)[-6:]

    assert rgb(2, "Item Status") == _SHOP_SIMPLIFY_RED
    assert rgb(2, "RP Type") == _SHOP_SIMPLIFY_RED
    assert rgb(2, _SHOP_SIMPLIFY_STOCK_COLUMN) == _SHOP_SIMPLIFY_RED
    assert rgb(3, "RP Type") == "CCFF99"
    assert ws.cell(row=3, column=col[_SHOP_SIMPLIFY_STOCK_COLUMN]).fill.fill_type is None


# ──────────────────────────────────────────────────────────────────────────────
# 8b. 指定店舖模式：多店舖群組（視為同一區域）
# ──────────────────────────────────────────────────────────────────────────────
def _site_group_rows():
    """HA21 新舖（A40／C30／D20／E10）＋HA47 同區老舖（B100／C5）＋HA20 同 Nature 的 A500。

    單獨計 HA21：總量 100、80%＝80 → A40＋C30＋D20＝90 → A、C、D 入選；
    合併 HA21＋HA47：總量 205、80%＝164 → B100＋A40＋C35＝175 → 只有 A、B、C 入選（D 被擠出）。
    金額與件數同值（M-2 等於 Sold Qty、其餘月份 0），故金額判定與件數一致。
    """
    def row(sku, site, sold, nature="Non Tourist"):
        return {
            "SKU": sku, "Site Code": site, "Shop Nature": nature,
            "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active", "RP Type": "RF",
            "Sold Qty (P90D)": sold,
            "Net Sales (M-2)": sold, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0,
        }

    return [
        row("A", "HA21", 40), row("C", "HA21", 30),
        row("D", "HA21", 20), row("E", "HA21", 10),
        row("B", "HA47", 100), row("C", "HA47", 5),
        row("A", "HA20", 500),
    ]


def _group_flags(raw, column):
    return {
        (site, sku): flag
        for site, sku, flag in zip(raw["Site Code"], raw["SKU"], raw[column])
    }


def test_group_mode_pools_selected_shops_and_outputs_all_rows():
    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    assert sorted(raw["Site Code"].unique().tolist()) == ["HA21", "HA47"]
    assert len(raw) == 6
    flags = _group_flags(raw, _shop_simplify_site_top80_column("HA21+HA47"))
    # 合併後 B100＋A40＋C35＝175 ≥ 205×80%＝164；D20、E10 不入選
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA47", "B")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA47", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "D")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA21", "E")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_pool_differs_from_single_shop():
    """同一份資料：單店計 D 是 Top，合併後 D 被老舖的 B／C 擠出——證明分母真的合併。"""
    single, _ = transform_shop_simplify_site(_df(_site_group_rows()), "HA21")
    single_flags = dict(zip(single["SKU"], single[_shop_simplify_site_top80_column("HA21")]))
    assert single_flags["D"] == _SHOP_SIMPLIFY_TOP80_YES

    group, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    group_flags = _group_flags(group, _shop_simplify_site_top80_column("HA21+HA47"))
    assert group_flags[("HA21", "D")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_value_columns_use_same_pool():
    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    value_col = _shop_simplify_value_site_top_column("HA21+HA47")
    assert value_col in raw.columns
    flags = _group_flags(raw, value_col)
    assert flags[("HA47", "B")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "D")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_nature_top_uses_whole_nature_pool():
    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    flags = _group_flags(raw, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)
    # 同 Nature 合計：A540、B100、C35、D20、E10＝705；80%＝564 → A、B 入選
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA47", "B")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "C")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_custom_label_used_in_columns():
    raw, _ = transform_shop_simplify_site(
        _df(_site_group_rows()), ["HA21", "HA47"], group_label="柴灣區"
    )
    assert _shop_simplify_site_top80_column("柴灣區") in raw.columns
    assert _shop_simplify_value_site_top_column("柴灣區") in raw.columns
    assert _shop_simplify_compare_column("柴灣區") in raw.columns
    assert _shop_simplify_site_top80_column("HA21+HA47") not in raw.columns


def test_group_mode_single_shop_keeps_site_code_label():
    """只選一間（或清單只有一項）時，自訂群組名不生效，欄名仍用店碼——既有欄名契約不變。"""
    raw, _ = transform_shop_simplify_site(
        _df(_site_group_rows()), ["HA21"], group_label="柴灣區"
    )
    assert _shop_simplify_site_top80_column("HA21") in raw.columns
    assert "是否柴灣區的Top 80%（件數）" not in raw.columns


def test_group_mode_missing_shop_skipped_with_warning():
    raw, warnings = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA99"])
    assert set(raw["Site Code"]) == {"HA21"}
    # 只用實際存在的店碼作欄名，避免出現「HA21+HA99」這種與結果不符的名稱
    assert _shop_simplify_site_top80_column("HA21") in raw.columns
    assert any("已略過" in w and "HA99" in w for w in warnings)


def test_group_mode_all_shops_missing_raises():
    with pytest.raises(ValueError, match="HA98"):
        transform_shop_simplify_site(_df(_site_group_rows()), ["HA98", "HA99"])


def test_group_mode_dedupes_case_variants():
    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "ha21"])
    assert set(raw["Site Code"]) == {"HA21"}
    assert _shop_simplify_site_top80_column("HA21") in raw.columns


def test_group_mode_stats_dedupes_case_variants():
    """來源同時有 HA21／ha21 時視為同一間店：店舖數 1、欄名用首次出現的寫法。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 40},
        {"SKU": "B", "Site Code": "ha21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 10},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21")
    stats = shop_simplify_site_stats(raw, "HA21")
    assert stats["site"] == "HA21"
    assert stats["site_count"] == 1
    assert _shop_simplify_site_top80_column(stats["site"]) in raw.columns


def test_group_mode_nature_judged_per_row_nature():
    """群組跨兩個 Shop Nature：每列按自己的 Shop Nature 取同 Nature 判定，不會互相污染。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 40},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 10},
        {"SKU": "C", "Site Code": "HA47", "Shop Nature": "Tourist", "Sold Qty (P90D)": 100},
        {"SKU": "D", "Site Code": "HA47", "Shop Nature": "Tourist", "Sold Qty (P90D)": 1},
        {"SKU": "A", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 1000},
        {"SKU": "C", "Site Code": "HA19", "Shop Nature": "Tourist", "Sold Qty (P90D)": 500},
    ]
    raw, warnings = transform_shop_simplify_site(_df(rows), ["HA21", "HA47"])
    flags = _group_flags(raw, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)
    # Non Tourist：A1040、B10 → 80% 只有 A；Tourist：C600、D1 → 80% 只有 C
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "B")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA47", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA47", "D")] == _SHOP_SIMPLIFY_TOP80_NO
    assert any("跨 2 個 Shop Nature" in w for w in warnings)


def test_group_mode_blank_nature_rows_leave_columns_blank():
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Sold Qty (P90D)": 40},
        {"SKU": "B", "Site Code": "HA47", "Shop Nature": "", "Sold Qty (P90D)": 10},
    ]
    raw, warnings = transform_shop_simplify_site(_df(rows), ["HA21", "HA47"])
    flags = _group_flags(raw, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)
    compare = _group_flags(raw, _shop_simplify_compare_column("HA21+HA47"))
    assert flags[("HA47", "B")] == ""
    assert compare[("HA47", "B")] == ""
    assert any("Shop Nature 空白" in w for w in warnings)


def test_group_mode_stats_lists_sites_and_label():
    raw, _ = transform_shop_simplify_site(
        _df(_site_group_rows()), ["HA21", "HA47"], group_label="柴灣區"
    )
    stats = shop_simplify_site_stats(raw, ["HA21", "HA47"], group_label="柴灣區")
    assert stats["site"] == "柴灣區"
    assert stats["site_count"] == 2
    assert set(stats["sites"]) == {"HA21", "HA47"}
    assert stats["rows"] == 6
    assert stats["skus"] == 5


def test_group_mode_excel_keeps_judgement_columns_visible():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))
    ws = wb["Export"]
    headers = [c.value for c in ws[1]]
    for name in (
        _shop_simplify_site_top80_column("HA21+HA47"),
        _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN,
        _shop_simplify_compare_column("HA21+HA47"),
        _shop_simplify_value_site_top_column("HA21+HA47"),
    ):
        assert name in headers
        letter = get_column_letter(headers.index(name) + 1)
        assert not ws.column_dimensions[letter].hidden


def test_group_mode_summary_and_guide_list_shops():
    raw, _ = transform_shop_simplify_site(_df(_site_group_rows()), ["HA21", "HA47"])
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))
    assert "指定店舖 2 間" in wb["Summary"]["A2"].value
    assert "HA21" in wb["Summary"]["A2"].value and "HA47" in wb["Summary"]["A2"].value
    assert "2 間店舖" in wb["說明"]["B2"].value
    # 說明頁的分組口徑要講明是「所選店舖合併後的池」，不能沿用單店的 (Site Code, 分組) 寫法
    guide_text = "\n".join(
        str(wb["說明"].cell(row=i, column=2).value or "")
        for i in range(1, wb["說明"].max_row + 1)
    )
    assert "指定店舖群組模式" in guide_text


def _mixed_nature_group_rows():
    """群組 HA21（Tourist，新舖）＋HA47（Non Tourist，同區老舖）；同 Nature 池另有 HA20（Tourist）與 HA19（Non Tourist）。

    - 群組合併池（HA21＋HA47，總量 205）：B100、A40、C35 入選，D、E 不入選；
    - Tourist 池（HA21＋HA20）：A540 單獨即達 80%，只有 A 入選；
    - Non Tourist 池（HA47＋HA19）：C1005 單獨即達 80%，只有 C 入選。
    故每列按自己 Nature 判定時 HA21-A 為是、HA47-C 為是；統一以 Non Tourist 計則 HA21-A 為否、HA21-C 為是。
    """
    def row(sku, site, sold, nature):
        return {
            "SKU": sku, "Site Code": site, "Shop Nature": nature,
            "Adj. MCH1": "01 - SKIN CARE", "Item Status": "Active", "RP Type": "RF",
            "Sold Qty (P90D)": sold,
            "Net Sales (M-2)": sold, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0,
        }

    return [
        row("A", "HA21", 40, "Tourist"), row("C", "HA21", 30, "Tourist"),
        row("D", "HA21", 20, "Tourist"), row("E", "HA21", 10, "Tourist"),
        row("B", "HA47", 100, "Non Tourist"), row("C", "HA47", 5, "Non Tourist"),
        row("A", "HA20", 500, "Tourist"),
        row("C", "HA19", 1000, "Non Tourist"),
    ]


def test_group_mode_nature_basis_unifies_same_nature_flags():
    raw, warnings = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Non Tourist"
    )
    flags = _group_flags(raw, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA21", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA47", "B")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA47", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    value_flags = _group_flags(raw, _shop_simplify_value_nature_top_column())
    assert value_flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_NO
    assert value_flags[("HA21", "C")] == _SHOP_SIMPLIFY_TOP80_YES
    assert any("統一按所選 Shop Nature「Non Tourist」計算" in w for w in warnings)


def test_group_mode_nature_basis_keeps_group_flags_and_default_is_per_row():
    default, default_warnings = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"]
    )
    unified, _ = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Non Tourist"
    )
    qty_col = _shop_simplify_site_top80_column("HA21+HA47")
    assert _group_flags(default, qty_col) == _group_flags(unified, qty_col)
    assert _group_flags(default, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert not any("統一按所選" in w for w in default_warnings)


def test_group_mode_nature_basis_tourist_compares_against_tourist_pool():
    raw, _ = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Tourist"
    )
    flags = _group_flags(raw, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "C")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA47", "C")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA47", "B")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_nature_basis_compare_column_uses_unified_pool():
    raw, _ = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Non Tourist"
    )
    compare = _group_flags(raw, _shop_simplify_compare_column("HA21+HA47"))
    assert compare[("HA21", "A")] == _SHOP_SIMPLIFY_COMPARE_SHOP_ONLY
    assert compare[("HA21", "C")] == _SHOP_SIMPLIFY_COMPARE_BOTH
    assert compare[("HA21", "E")] == _SHOP_SIMPLIFY_COMPARE_NEITHER
    assert compare[("HA47", "B")] == _SHOP_SIMPLIFY_COMPARE_SHOP_ONLY


def test_group_mode_nature_basis_judges_blank_nature_rows():
    rows = _mixed_nature_group_rows() + [
        {"SKU": "Z", "Site Code": "HA47", "Shop Nature": "", "Sold Qty (P90D)": 1,
         "Net Sales (M-2)": 1, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
    ]
    default, _ = transform_shop_simplify_site(_df(rows), ["HA21", "HA47"])
    unified, _ = transform_shop_simplify_site(_df(rows), ["HA21", "HA47"], nature_basis="Non Tourist")
    assert _group_flags(default, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)[("HA47", "Z")] == ""
    assert _group_flags(unified, _SHOP_SIMPLIFY_NATURE_TOP80_COLUMN)[("HA47", "Z")] == _SHOP_SIMPLIFY_TOP80_NO


def test_group_mode_nature_basis_not_in_group_raises():
    with pytest.raises(ValueError, match="Mix"):
        transform_shop_simplify_site(
            _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Mix"
        )


def test_group_natures_lists_mixed_natures_in_order():
    df = _df(_mixed_nature_group_rows())
    assert shop_simplify_group_natures(df, ["HA47", "ha21"]) == ["Tourist", "Non Tourist"]
    assert shop_simplify_group_natures(df, ["HA21"]) == ["Tourist"]
    assert shop_simplify_group_natures(df, ["HA99"]) == []
    extra = _df([
        {"SKU": "A", "Site Code": "HA47", "Shop Nature": "Other"},
        {"SKU": "B", "Site Code": "HA47", "Shop Nature": " "},
        {"SKU": "C", "Site Code": "HA47", "Shop Nature": "Mix"},
    ])
    assert shop_simplify_group_natures(extra, ["HA47"]) == ["Mix", "Other"]


def test_group_natures_ignores_footer_and_marketing_rows():
    """候選清單與計算所見一致：合計／註腳列與 117 - Marketing 列剔除後不計入 Nature。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Tourist", "Buyer": "127 - Grace Wong"},
        {"SKU": "B", "Site Code": "HA47", "Shop Nature": "Non Tourist", "Buyer": "127 - Grace Wong"},
        {"SKU": "C", "Site Code": "HA47", "Shop Nature": "Mix", "Buyer": "Total"},
        {"SKU": "D", "Site Code": "HA21", "Shop Nature": "Mix", "Buyer": "117 - Marketing"},
    ]
    assert shop_simplify_group_natures(_df(rows), ["HA21", "HA47"]) == ["Tourist", "Non Tourist"]


def test_group_mode_stats_and_excel_record_nature_basis():
    raw, _ = transform_shop_simplify_site(
        _df(_mixed_nature_group_rows()), ["HA21", "HA47"], nature_basis="Non Tourist"
    )
    stats = shop_simplify_site_stats(raw, ["HA21", "HA47"], nature_basis="Non Tourist")
    assert stats["nature_basis"] == "Non Tourist"
    assert stats["nature_top80"] == 2
    default_raw, _ = transform_shop_simplify_site(_df(_mixed_nature_group_rows()), ["HA21", "HA47"])
    assert shop_simplify_site_stats(default_raw, ["HA21", "HA47"])["nature_basis"] == ""

    wb = load_workbook(BytesIO(generate_excel_shop_simplify(
        raw, site_view=True, nature_basis="Non Tourist"
    ).getvalue()))
    assert "同 Shop Nature 統一以「Non Tourist」計" in wb["Summary"]["A2"].value
    guide_text = "\n".join(
        str(wb["說明"].cell(row=i, column=2).value or "")
        for i in range(1, wb["說明"].max_row + 1)
    )
    assert "同 Shop Nature 統一以「Non Tourist」計" in guide_text
    wb_default = load_workbook(BytesIO(generate_excel_shop_simplify(default_raw, site_view=True).getvalue()))
    assert "統一以" not in wb_default["Summary"]["A2"].value


# ──────────────────────────────────────────────────────────────────────────────
# 9. 指定店舖模式：Top 80% 以 Adj. SST 分類為母體
# ──────────────────────────────────────────────────────────────────────────────
def _sst_rows():
    """HA21（Non Tourist）分兩個 Adj. SST；HA20 同 Nature 以跨店銷量影響 Nature 判定：
    - Local：HA21 A70／B10／C10／D5／H1；HA20 A1000、D5000
    - Private Label：HA21 E5／F3／G2；HA20 G1000
    """
    def row(sku, sst, sold, site="HA21"):
        return {"SKU": sku, "Site Code": site, "Shop Nature": "Non Tourist",
                "Adj. SST": sst, "Sold Qty (P90D)": sold}

    return [
        row("A", "01 - Local", 70),
        row("B", "01 - Local", 10),
        row("C", "01 - Local", 10),
        row("D", "01 - Local", 5),
        row("H", "01 - Local", 1),
        row("E", "03 - Private Label", 5),
        row("F", "03 - Private Label", 3),
        row("G", "03 - Private Label", 2),
        row("A", "01 - Local", 1000, site="HA20"),
        row("D", "01 - Local", 5000, site="HA20"),
        row("G", "03 - Private Label", 1000, site="HA20"),
    ]


def test_top80_keys_computed_within_each_adj_sst_group():
    keys = _shop_simplify_top80_keys(
        pd.Series(["L", "L", "L", "P", "P"]),
        pd.Series(["A", "B", "C", "D", "E"]),
        pd.Series([70, 10, 10, 5, 3]),
    )
    # L：A70＋B10 達 80，C 同為 10 件整組納入；P：D5＋E3 剛好 8（100%）全組納入
    assert keys == {("L", "A"), ("L", "B"), ("L", "C"), ("P", "D"), ("P", "E")}


def test_site_top80_isolated_per_adj_sst():
    raw, _ = transform_shop_simplify_site(_df(_sst_rows()), "HA21")
    flags = dict(zip(raw["SKU"], raw[_shop_simplify_site_top80_column("HA21")]))
    # Local：A70＋B10 達 95 的 80%，C 同為 10 件整組納入；D、H 排除
    # Private Label：E5＋F3 達 10 的 80%，G 排除
    assert flags == {
        "A": _SHOP_SIMPLIFY_TOP80_YES, "B": _SHOP_SIMPLIFY_TOP80_YES,
        "C": _SHOP_SIMPLIFY_TOP80_YES, "D": _SHOP_SIMPLIFY_TOP80_NO,
        "E": _SHOP_SIMPLIFY_TOP80_YES, "F": _SHOP_SIMPLIFY_TOP80_YES,
        "G": _SHOP_SIMPLIFY_TOP80_NO, "H": _SHOP_SIMPLIFY_TOP80_NO,
    }


def test_nature_top80_isolated_per_adj_sst_across_shops():
    raw, _ = transform_shop_simplify_site(_df(_sst_rows()), "HA21")
    flags = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_NATURE_TOP80_COLUMN]))
    # Nature Local 合計：D5005＋A1070＋B10＋C10＋H1；80% 門檻 4876.8 → 只有 D
    # Nature Private Label 合計：G1002＋E5＋F3；80% 門檻 808 → 只有 G
    assert flags == {
        "A": _SHOP_SIMPLIFY_TOP80_NO, "B": _SHOP_SIMPLIFY_TOP80_NO,
        "C": _SHOP_SIMPLIFY_TOP80_NO, "D": _SHOP_SIMPLIFY_TOP80_YES,
        "E": _SHOP_SIMPLIFY_TOP80_NO, "F": _SHOP_SIMPLIFY_TOP80_NO,
        "G": _SHOP_SIMPLIFY_TOP80_YES, "H": _SHOP_SIMPLIFY_TOP80_NO,
    }


def test_site_mode_stats_include_group_count():
    raw, _ = transform_shop_simplify_site(_df(_sst_rows()), "HA21")
    stats = shop_simplify_site_stats(raw, "HA21")
    assert stats["rows"] == 8
    assert stats["skus"] == 8
    assert stats["group_count"] == 2
    assert stats["group_column"] == "Adj. SST"  # 測試資料無 MC，屬退回舊口徑
    assert stats["site_top80"] == 5
    assert stats["nature_top80"] == 2
    assert stats["neither"] == 1


def test_site_mode_missing_group_columns_falls_back_and_warns():
    _, warnings = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    assert any("缺少「MCH2」「MC」「Adj. SST」" in x for x in warnings)


def test_site_mode_group_by_switch_changes_pool():
    """母體選擇直接影響判定：同一份資料用 MCH2（單一組）只有 E；改用 MC（兩組）則 C、D 亦入選。"""
    mc1, mc2 = "0101004 - AMPOULES & SERUM", "0204003 - LIPSTICK"
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 5},
        {"SKU": "E", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 500},
        {"SKU": "C", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc2, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "D", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc2, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 9},
    ]
    site_col = _shop_simplify_site_top80_column("HA21")
    raw_mch2, _ = transform_shop_simplify_site(_df(rows), "HA21", include_net_sales=False)
    assert list(raw_mch2[site_col]) == ["否", "否", "否", "否", "是"]
    raw_mc, _ = transform_shop_simplify_site(_df(rows), "HA21", include_net_sales=False, group_by="MC")
    assert list(raw_mc[site_col]) == ["否", "否", "是", "是", "是"]


def test_site_mode_uses_mc_groups_for_shop_and_nature_pools():
    """選 MC 時，店舖與同 Nature 兩組母體都以 MC 分組。

    HA21：MC1 A100／B5／E500、MC2 C10／D9；HA20（同 Nature）MC1 A1000；HA19（Tourist）MC1 B9999。
    店舖 MC1 合計 605、線 484 → 只有 E；MC2 合計 19、線 15.2 → C、D。
    同 Nature MC1（HA21＋HA20）A1100／E500／B5 合計 1605、線 1284 → A、E。
    """
    mc1, mc2 = "0101004 - AMPOULES & SERUM", "0204003 - LIPSTICK"
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 5},
        {"SKU": "E", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 500},
        {"SKU": "C", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc2, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "D", "Site Code": "HA21", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc2, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 9},
        {"SKU": "A", "Site Code": "HA20", "Shop Nature": "Non Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 1000},
        {"SKU": "B", "Site Code": "HA19", "Shop Nature": "Tourist", "MCH2": "0101 - FACE & NECK", "MC": mc1, "Adj. SST": "01 - Local", "Sold Qty (P90D)": 9999},
    ]
    raw, warnings = transform_shop_simplify_site(_df(rows), "HA21", include_net_sales=False, group_by="MC")
    site_col = _shop_simplify_site_top80_column("HA21")
    nature_col = _shop_simplify_nature_top_column(0.8)
    assert list(raw[site_col]) == ["否", "否", "是", "是", "是"]
    assert list(raw[nature_col]) == ["是", "否", "是", "是", "是"]
    assert not any("改以「" in x and "分類計算" in x for x in warnings)


def test_site_mode_only_parses_selected_shop_rows(monkeypatch):
    """大檔效能契約：全表只做向量化清理，Item_Shop 逐列解析只套用在指定店舖的列。"""
    import modes.shop_simplify as shop_simplify_module

    calls = []
    original = shop_simplify_module._compute_raw_extra_columns

    def counting(df):
        calls.append(len(df))
        return original(df)

    monkeypatch.setattr(shop_simplify_module, "_compute_raw_extra_columns", counting)
    rows = [
        {"SKU": f"X{i}", "Site Code": "HA20", "Shop Nature": "Non Tourist",
         "Adj. SST": "01 - Local", "Sold Qty (P90D)": 1}
        for i in range(50)
    ]
    rows += [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Adj. SST": "01 - Local", "Sold Qty (P90D)": 5},
    ]
    transform_shop_simplify_site(_df(rows), "HA21")
    assert calls == [2]


# ──────────────────────────────────────────────────────────────────────────────
# Top 比例可選（70%／80%）
# ──────────────────────────────────────────────────────────────────────────────

def test_top_ratio_accepts_ratio_percent_and_string_forms():
    assert _shop_simplify_top_share(None) == 0.8
    assert _shop_simplify_top_share(0.7) == 0.7
    assert _shop_simplify_top_share(70) == 0.7
    assert _shop_simplify_top_share("70%") == 0.7
    assert _shop_simplify_ratio_percent(0.75) == 75


@pytest.mark.parametrize("bad", [0, -0.2, 150, "abc", "0%"])
def test_top_ratio_invalid_raises(bad):
    with pytest.raises(ValueError):
        transform_shop_simplify_site(_df(_site_rows()), "HA21", top_ratio=bad)


def test_site_top_ratio_70_column_names_and_flags():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21", top_ratio=0.7)
    site_col = _shop_simplify_site_top80_column("HA21", 0.7)
    nature_col = _shop_simplify_nature_top_column(0.7)
    assert site_col == "是否HA21的Top 70%（件數）"
    assert nature_col == "是否同Shop Nature的Top 70%（件數）"
    assert site_col in raw.columns and nature_col in raw.columns
    assert "是否HA21的Top 80%（件數）" not in raw.columns
    assert "是否同Shop Nature的Top 80%（件數）" not in raw.columns
    # 全店 100 件：70% 門檻 70 → 只有 A；80% 時 A＋B 才達 80，C 同銷量一併納入
    flags = dict(zip(raw["SKU"], raw[site_col]))
    assert flags == {"A": _SHOP_SIMPLIFY_TOP80_YES, "B": _SHOP_SIMPLIFY_TOP80_NO,
                     "C": _SHOP_SIMPLIFY_TOP80_NO, "D": _SHOP_SIMPLIFY_TOP80_NO,
                     "E": _SHOP_SIMPLIFY_TOP80_NO}


def test_site_top_ratio_70_nature_aggregates_same_nature_only():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21", top_ratio=0.7)
    flags = dict(zip(raw["SKU"], raw[_shop_simplify_nature_top_column(0.7)]))
    # Non Tourist 合計 1100、70% 門檻 770 → 只有 A（HA19 的 E 9999 不得計入）
    assert flags == {"A": _SHOP_SIMPLIFY_TOP80_YES, "B": _SHOP_SIMPLIFY_TOP80_NO,
                     "C": _SHOP_SIMPLIFY_TOP80_NO, "D": _SHOP_SIMPLIFY_TOP80_NO,
                     "E": _SHOP_SIMPLIFY_TOP80_NO}


def test_top80_keys_share_parameter_per_group():
    groups = pd.Series(["G1", "G1", "G1", "G2", "G2"])
    skus = pd.Series(["A", "B", "C", "D", "E"])
    qty = pd.Series([70.0, 20.0, 10.0, 60.0, 40.0])
    keys80 = _shop_simplify_top80_keys(groups, skus, qty, share=0.8)
    keys70 = _shop_simplify_top80_keys(groups, skus, qty, share=0.7)
    assert keys80 == {("G1", "A"), ("G1", "B"), ("G2", "D"), ("G2", "E")}
    assert keys70 == {("G1", "A"), ("G2", "D"), ("G2", "E")}


def test_site_top_ratio_change_rerun_drops_old_columns():
    raw80, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    raw70, _ = transform_shop_simplify_site(raw80, "HA21", top_ratio=0.7)
    top_cols = [c for c in raw70.columns if str(c).startswith("是否") and "Top " in str(c)]
    assert top_cols == [
        _shop_simplify_site_top80_column("HA21", 0.7),
        _shop_simplify_nature_top_column(0.7),
    ]
    assert len(raw70) == 5


def test_site_stats_report_ratio_from_output_columns():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21", top_ratio=0.7)
    stats = shop_simplify_site_stats(raw, "HA21", 0.7)
    assert stats["ratio"] == 70
    assert stats["site_top80"] == 1
    assert stats["nature_top80"] == 1
    assert stats["neither"] == 4
    # 介面參數與結果檔不一致時，以結果檔的欄名為準
    assert shop_simplify_site_stats(raw, "HA21", 0.8)["ratio"] == 70


def test_site_mode_70_excel_headers_and_widths():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21", top_ratio=0.7)
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))
    ws = wb["Export"]
    headers = [c.value for c in ws[1]]
    site_col = _shop_simplify_site_top80_column("HA21", 0.7)
    nature_col = _shop_simplify_nature_top_column(0.7)
    compare_col = _shop_simplify_compare_column("HA21", 0.7)
    assert headers[-6:] == [site_col, nature_col, compare_col, *_SHOP_SIMPLIFY_REPLY_COLUMNS]
    assert round(ws.column_dimensions[get_column_letter(headers.index(site_col) + 1)].width, 2) == 22.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(nature_col) + 1)].width, 2) == 26.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(compare_col) + 1)].width, 2) == 26.0

# ──────────────────────────────────────────────────────────────────────────────
# 金額口徑（Net Sales MTD＋M-1＋M-2 → P{N}D）與四欄判定
# ──────────────────────────────────────────────────────────────────────────────

def _site_rows_with_net():
    """在 _site_rows 上加三個月 Net Sales：HA21 的 A 7,000、B/C 各 300、D/E 各 150；
    HA20 的 A 210,000（同 Nature 母體）；HA19（Tourist）不計入。"""
    rows = _site_rows()
    net = {
        ("HA21", "A"): (3000, 3000, 1000),
        ("HA21", "B"): (100, 100, 100),
        ("HA21", "C"): (100, 100, 100),
        ("HA21", "D"): (50, 50, 50),
        ("HA21", "E"): (50, 50, 50),
        ("HA20", "A"): (90000, 90000, 30000),
        ("HA19", "E"): (9999, 0, 0),
    }
    for r in rows:
        m2, m1, mtd = net[(r["Site Code"], r["SKU"])]
        r["Net Sales (M-2)"] = m2
        r["Net Sales (M-1)"] = m1
        r["Net Sales (CM - MTD)"] = mtd
    return rows


def test_net_sales_window_days_and_label():
    w = _shop_simplify_net_sales_window(date(2026, 11, 12))
    assert (w["mtd_days"], w["m1_days"], w["m2_days"], w["total_days"]) == (12, 31, 30, 73)
    assert w["label"] == "P73D" and w["m1"] == "2026-10" and w["m2"] == "2026-09"
    # 3 月 1 日：MTD 1 日＋2 月＋1 月；2026 非閏年 28 日、2024 閏年 29 日
    assert _shop_simplify_net_sales_window(date(2026, 3, 1))["label"] == "P60D"
    assert _shop_simplify_net_sales_window(date(2024, 3, 1))["label"] == "P61D"
    # 1 月 1 日：MTD 1＋上年 12 月 31＋11 月 30
    assert _shop_simplify_net_sales_window(date(2026, 1, 1))["label"] == "P62D"


def test_net_sales_window_rejects_non_date():
    with pytest.raises(ValueError):
        _shop_simplify_net_sales_window("2026-11-12")


def test_site_mode_net_sales_column_and_four_flags():
    raw, warnings = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    net_col = "Net Sales (P73D)"
    assert net_col in raw.columns
    cols = list(raw.columns)
    assert cols.index(net_col) == cols.index("Sold Qty (P90D)") + 1
    assert cols[-9:] == [
        _shop_simplify_site_top80_column("HA21"),
        _shop_simplify_nature_top_column(),
        _shop_simplify_compare_column("HA21"),
        _shop_simplify_value_site_top_column("HA21"),
        _shop_simplify_value_nature_top_column(),
        _shop_simplify_compare_column("HA21", suffix=_SHOP_SIMPLIFY_VALUE_SUFFIX),
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    assert dict(zip(raw["SKU"], raw[net_col]))["A"] == 7000.0
    # 金額：HA21 的 A 7,000 佔全店 7,900 的 88.6% → 只有 A；同 Nature（合計 217,900）
    # 80% 門檻 174,320 → 也只有 A（A 跨店合計 217,000）
    assert list(raw[_shop_simplify_value_site_top_column("HA21")]) == [
        _SHOP_SIMPLIFY_TOP80_YES, _SHOP_SIMPLIFY_TOP80_NO, _SHOP_SIMPLIFY_TOP80_NO,
        _SHOP_SIMPLIFY_TOP80_NO, _SHOP_SIMPLIFY_TOP80_NO,
    ]
    assert list(raw[_shop_simplify_value_nature_top_column()]) == [
        _SHOP_SIMPLIFY_TOP80_YES, _SHOP_SIMPLIFY_TOP80_NO, _SHOP_SIMPLIFY_TOP80_NO,
        _SHOP_SIMPLIFY_TOP80_NO, _SHOP_SIMPLIFY_TOP80_NO,
    ]
    assert not any("缺少「Net Sales" in x for x in warnings)


def test_site_mode_four_flag_columns_carry_measure_suffix():
    """四欄須明確標示口徑，避免同名混淆；且不得出現「（件數）（金額）」疊字。"""
    raw, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    assert list(raw.columns[-9:-3]) == [
        "是否HA21的Top 80%（件數）",
        "是否同Shop Nature的Top 80%（件數）",
        "HA21 vs 同Nature Top 80%（件數）",
        "是否HA21的Top 80%（金額）",
        "是否同Shop Nature的Top 80%（金額）",
        "HA21 vs 同Nature Top 80%（金額）",
    ]
    assert not [c for c in raw.columns if "（件數）（金額）" in str(c)]
    # 原模式（多店輸出）同樣有件數、金額兩個判定與一欄對比
    original, _ = transform_shop_simplify(
        _df(_site_rows_with_net()), data_date=date(2026, 11, 12)
    )
    assert _SHOP_SIMPLIFY_SHOP_TOP80_COLUMN in original.columns
    assert _SHOP_SIMPLIFY_SHOP_VALUE_TOP80_COLUMN in original.columns
    assert _SHOP_SIMPLIFY_SHOP_COMPARE80_COLUMN in original.columns


def test_site_mode_net_sales_negative_clipped_to_zero():
    rows = _site_rows_with_net()
    rows[0]["Net Sales (M-2)"] = -500  # A：跨月退貨抵銷：-500＋3000＋1000＝3500（總和下限 0）
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    assert dict(zip(raw["SKU"], raw["Net Sales (P73D)"]))["A"] == 3500.0


def test_site_mode_missing_net_sales_only_qty_columns_and_warning():
    raw, warnings = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    assert not [_c for _c in raw.columns if str(_c).startswith("Net Sales (P")]
    assert not [_c for _c in raw.columns if _is_value_top_column(_c)]
    assert list(raw.columns[-6:]) == [
        _shop_simplify_site_top80_column("HA21"),
        _shop_simplify_nature_top_column(),
        _shop_simplify_compare_column("HA21"),
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    assert any("未能計算金額口徑" in x for x in warnings)


def _is_value_top_column(name):
    return isinstance(name, str) and name.startswith("是否") and name.endswith("（金額）")


def test_site_mode_net_sales_zero_total_all_no_and_warning():
    rows = _site_rows_with_net()
    for r in rows:
        r["Net Sales (M-2)"] = r["Net Sales (M-1)"] = r["Net Sales (CM - MTD)"] = 0
    raw, warnings = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    assert list(raw[_shop_simplify_value_site_top_column("HA21")]) == [_SHOP_SIMPLIFY_TOP80_NO] * 5
    assert any("Net Sales (P73D) 合計為 0" in x for x in warnings)


def test_site_stats_value_counts_and_window():
    raw, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    stats = shop_simplify_site_stats(raw, "HA21")
    assert stats["value_available"] is True
    assert stats["window"] == "P73D"
    assert (stats["value_site_top80"], stats["value_nature_top80"], stats["value_neither"]) == (1, 1, 4)
    assert (stats["site_top80"], stats["nature_top80"], stats["neither"]) == (3, 1, 2)


def test_site_value_excel_headers_and_widths():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))
    ws = wb["Export"]
    headers = [c.value for c in ws[1]]
    value_site = _shop_simplify_value_site_top_column("HA21")
    value_nature = _shop_simplify_value_nature_top_column()
    compare_qty = _shop_simplify_compare_column("HA21")
    compare_value = _shop_simplify_compare_column("HA21", suffix=_SHOP_SIMPLIFY_VALUE_SUFFIX)
    assert headers[-9:] == [
        _shop_simplify_site_top80_column("HA21"),
        _shop_simplify_nature_top_column(),
        compare_qty,
        value_site,
        value_nature,
        compare_value,
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    assert round(ws.column_dimensions[get_column_letter(headers.index(value_site) + 1)].width, 1) == 22.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(value_nature) + 1)].width, 1) == 26.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(compare_qty) + 1)].width, 1) == 26.0
    assert round(ws.column_dimensions[get_column_letter(headers.index(compare_value) + 1)].width, 1) == 26.0
    assert round(ws.column_dimensions[get_column_letter(headers.index("Net Sales (P73D)") + 1)].width, 1) == 14.0


def test_site_mode_rerun_with_new_window_replaces_net_sales_column():
    first, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    second, _ = transform_shop_simplify_site(first, "HA21", data_date=date(2026, 11, 5))
    net_cols = [c for c in second.columns if str(c).startswith("Net Sales (P")]
    assert net_cols == ["Net Sales (P66D)"]
    value_cols = [c for c in second.columns if _is_value_top_column(c)]
    assert value_cols == [
        _shop_simplify_value_site_top_column("HA21"),
        _shop_simplify_value_nature_top_column(),
    ]

# ──────────────────────────────────────────────────────────────────────────────
# 店舖 vs 同 Nature 的四象限對比
# ──────────────────────────────────────────────────────────────────────────────

def _compare_rows():
    """HA21：A10／B10／C0／D0 → 店舖 Top 為 A、B；同 Nature 加 HA20 後
    A100／B1／C100／D1 → 同 Nature Top 為 A、C。故四態齊備：
    A 兩者皆是、B 僅店舖、C 僅同Nature、D 兩者皆非。"""
    return [
        {"SKU": "A", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "B", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10},
        {"SKU": "C", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 0},
        {"SKU": "D", "Site Code": "HA21", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 0},
        {"SKU": "A", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100},
        {"SKU": "B", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 1},
        {"SKU": "C", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100},
        {"SKU": "D", "Site Code": "HA20", "Shop Nature": "Non Tourist", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 1},
    ]


def test_site_compare_column_covers_four_states():
    raw, _ = transform_shop_simplify_site(_df(_compare_rows()), "HA21")
    column = _shop_simplify_compare_column("HA21")
    assert column in raw.columns
    flags = dict(zip(raw["SKU"], raw[column]))
    assert flags == {
        "A": _SHOP_SIMPLIFY_COMPARE_BOTH,
        "B": _SHOP_SIMPLIFY_COMPARE_SHOP_ONLY,
        "C": _SHOP_SIMPLIFY_COMPARE_NATURE_ONLY,
        "D": _SHOP_SIMPLIFY_COMPARE_NEITHER,
    }


def test_site_compare_column_uses_value_flags_for_value_measure():
    raw, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    column = _shop_simplify_compare_column("HA21", suffix=_SHOP_SIMPLIFY_VALUE_SUFFIX)
    flags = dict(zip(raw["SKU"], raw[column]))
    # 金額：HA21 只有 A 入選；同 Nature 亦只有 A（跨店 217,000）→ A 兩者皆是，其餘皆非
    assert flags["A"] == _SHOP_SIMPLIFY_COMPARE_BOTH
    assert {flags[k] for k in "BCDE"} == {_SHOP_SIMPLIFY_COMPARE_NEITHER}


def test_site_compare_column_blank_when_shop_nature_missing():
    df = _df(_compare_rows()).drop(columns=["Shop Nature"])
    raw, warnings = transform_shop_simplify_site(df, "HA21")
    column = _shop_simplify_compare_column("HA21")
    assert column in raw.columns
    assert list(raw[column]) == [""] * len(raw)
    assert any("缺少「Shop Nature」" in x for x in warnings)


def test_site_stats_compare_counts():
    raw, _ = transform_shop_simplify_site(_df(_compare_rows()), "HA21")
    stats = shop_simplify_site_stats(raw, "HA21")
    assert stats["compare_qty"] == {
        _SHOP_SIMPLIFY_COMPARE_BOTH: 1,
        _SHOP_SIMPLIFY_COMPARE_SHOP_ONLY: 1,
        _SHOP_SIMPLIFY_COMPARE_NATURE_ONLY: 1,
        _SHOP_SIMPLIFY_COMPARE_NEITHER: 1,
    }
    # 無金額欄時不提供金額對比
    assert stats["compare_value"] == {}


def test_site_compare_column_replaced_when_ratio_changes():
    raw80, _ = transform_shop_simplify_site(_df(_compare_rows()), "HA21")
    assert _shop_simplify_compare_column("HA21", 0.8) in raw80.columns
    raw70, _ = transform_shop_simplify_site(raw80, "HA21", top_ratio=0.7)
    compare_columns = [c for c in raw70.columns if " vs 同Nature Top " in str(c)]
    assert compare_columns == [_shop_simplify_compare_column("HA21", 0.7)]
    assert _shop_simplify_compare_column("HA21", 0.8) not in raw70.columns


def test_site_compare_missing_without_net_sales_only_qty():
    raw, _ = transform_shop_simplify_site(_df(_site_rows()), "HA21")
    compare_columns = [c for c in raw.columns if " vs 同Nature Top " in str(c)]
    assert compare_columns == [_shop_simplify_compare_column("HA21")]
    assert not [c for c in compare_columns if str(c).endswith(_SHOP_SIMPLIFY_VALUE_SUFFIX)]

def test_site_compare_fill_colors_in_export():
    """對比欄：兩者皆是＝青綠底、兩者皆非＝粉紅底；僅店舖／僅同Nature 不著色。"""
    raw, _ = transform_shop_simplify_site(_df(_compare_rows()), "HA21")
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    column = headers.index(_shop_simplify_compare_column("HA21")) + 1
    sku_column = headers.index("SKU") + 1
    rows = {ws.cell(row=r, column=sku_column).value: r for r in range(2, ws.max_row + 1)}

    def rgb(sku):
        return str(ws.cell(row=rows[sku], column=column).fill.start_color.rgb)[-6:]

    assert rgb("A") == _SHOP_SIMPLIFY_COMPARE_BOTH_FILL
    assert rgb("D") == _SHOP_SIMPLIFY_COMPARE_NEITHER_FILL
    for sku in ("B", "C"):
        assert rgb(sku) not in (
            _SHOP_SIMPLIFY_COMPARE_BOTH_FILL,
            _SHOP_SIMPLIFY_COMPARE_NEITHER_FILL,
        )


def test_site_compare_fill_colors_for_value_measure():
    raw, _ = transform_shop_simplify_site(
        _df(_site_rows_with_net()), "HA21", data_date=date(2026, 11, 12)
    )
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    column = headers.index(_shop_simplify_compare_column("HA21", suffix=_SHOP_SIMPLIFY_VALUE_SUFFIX)) + 1
    sku_column = headers.index("SKU") + 1
    rows = {ws.cell(row=r, column=sku_column).value: r for r in range(2, ws.max_row + 1)}

    def rgb(sku):
        return str(ws.cell(row=rows[sku], column=column).fill.start_color.rgb)[-6:]

    # 金額口徑：A 兩者皆是、其餘兩者皆非
    assert rgb("A") == _SHOP_SIMPLIFY_COMPARE_BOTH_FILL
    assert {rgb(k) for k in "BCDE"} == {_SHOP_SIMPLIFY_COMPARE_NEITHER_FILL}


# ──────────────────────────────────────────────────────────────────────────────
# 11. 原模式（多店輸出）：金額判定與「件數 vs 金額」對比
# ──────────────────────────────────────────────────────────────────────────────
def _shop_net_rows():
    """HA21：A 件數 100／金額 2,000；B 10／100；C 1／1,900；D 50／50。
    件數合計 161、80% 門檻 128.8 → A、D；金額合計 4,050、80% 門檻 3,240 → A、C。
    HA20 的 E 件數 100、三個月 Net Sales 全 0 → 件數「是」、金額全「否」。
    """
    return [
        {"SKU": "A", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100,
         "Net Sales (M-2)": 800, "Net Sales (M-1)": 700, "Net Sales (CM - MTD)": 500},
        {"SKU": "B", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 50, "Net Sales (M-1)": 50, "Net Sales (CM - MTD)": 0},
        {"SKU": "C", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 1,
         "Net Sales (M-2)": 600, "Net Sales (M-1)": 700, "Net Sales (CM - MTD)": 600},
        {"SKU": "D", "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 50,
         "Net Sales (M-2)": 0, "Net Sales (M-1)": 50, "Net Sales (CM - MTD)": 0},
        {"SKU": "E", "Site Code": "HA20", "Adj. SST": "01 - Local", "Sold Qty (P90D)": 100,
         "Net Sales (M-2)": 0, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
    ]


def test_shop_mode_value_flags_and_measure_compare_four_states():
    raw, warnings = transform_shop_simplify(_df(_shop_net_rows()), data_date=date(2026, 11, 12))
    qty_col = _shop_simplify_shop_qty_top_column()
    value_col = _shop_simplify_shop_value_top_column()
    compare_col = _shop_simplify_shop_compare_column()
    assert list(raw.columns[-6:]) == [qty_col, value_col, compare_col, *_SHOP_SIMPLIFY_REPLY_COLUMNS]

    flags = {
        (site, sku): (qty, value, compare)
        for site, sku, qty, value, compare in zip(
            raw["Site Code"], raw["SKU"], raw[qty_col], raw[value_col], raw[compare_col]
        )
    }
    assert flags[("HA21", "A")] == ("是", "是", _SHOP_SIMPLIFY_COMPARE_BOTH)
    assert flags[("HA21", "B")] == ("否", "否", _SHOP_SIMPLIFY_COMPARE_NEITHER)
    assert flags[("HA21", "C")] == ("否", "是", _SHOP_SIMPLIFY_MEASURE_COMPARE_VALUE_ONLY)
    assert flags[("HA21", "D")] == ("是", "否", _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY)
    # 每間店各自一條金額線：HA20 三個月全 0 → 全部「否」
    assert flags[("HA20", "E")] == ("是", "否", _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY)
    assert any("有 1 間店的 Net Sales (P73D) 合計為 0" in x for x in warnings)


def test_shop_mode_net_sales_column_after_sold_and_label_follows_window():
    raw, _ = transform_shop_simplify(_df(_shop_net_rows()), data_date=date(2026, 11, 5))
    net_col = "Net Sales (P66D)"
    assert net_col in raw.columns
    cols = list(raw.columns)
    assert cols.index(net_col) == cols.index("Sold Qty (P90D)") + 1


def test_shop_mode_net_sales_negative_clipped_to_zero():
    rows = _shop_net_rows()
    rows[0]["Net Sales (M-2)"] = -500  # A：跨月退貨抵銷：-500＋700＋500＝700（總和下限 0）
    raw, _ = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12))
    assert dict(zip(raw["SKU"], raw["Net Sales (P73D)"]))["A"] == 700.0


def test_shop_mode_missing_net_sales_only_qty_column_and_warning():
    raw, warnings = transform_shop_simplify(_df(_shop_net_rows()).drop(
        columns=["Net Sales (M-2)", "Net Sales (M-1)", "Net Sales (CM - MTD)"]
    ))
    qty_col = _shop_simplify_shop_qty_top_column()
    assert qty_col in raw.columns
    assert _shop_simplify_shop_value_top_column() not in raw.columns
    assert _shop_simplify_shop_compare_column() not in raw.columns
    assert not [c for c in raw.columns if str(c).startswith("Net Sales (P")]
    assert list(raw.columns[-6:]) == [
        _SHOP_SIMPLIFY_SOLD_COLUMN,
        _SHOP_SIMPLIFY_STOCK_COLUMN,
        qty_col,
        *_SHOP_SIMPLIFY_REPLY_COLUMNS,
    ]
    assert any("未能計算金額口徑" in x for x in warnings)


def test_shop_mode_top_ratio_70_changes_names_and_flags():
    rows = [{"SKU": s, "Site Code": "HA21", "Adj. SST": "01 - Local", "Sold Qty (P90D)": q}
            for s, q in zip("ABCDEFG", (50, 14, 10, 9, 8, 7, 2))]
    raw80, _ = transform_shop_simplify(_df(rows))
    assert list(raw80[_shop_simplify_shop_qty_top_column(0.8)]) == ["是", "是", "是", "是", "否", "否", "否"]
    raw70, _ = transform_shop_simplify(_df(rows), top_ratio=0.7)
    assert _shop_simplify_shop_qty_top_column(0.8) not in raw70.columns
    assert list(raw70[_shop_simplify_shop_qty_top_column(0.7)]) == ["是", "是", "是", "否", "否", "否", "否"]


def test_shop_mode_rerun_replaces_old_ratio_and_window_columns():
    first, _ = transform_shop_simplify(_df(_shop_net_rows()), data_date=date(2026, 11, 12))
    assert _shop_simplify_shop_compare_column(0.8) in first.columns
    second, _ = transform_shop_simplify(first, data_date=date(2026, 11, 5), top_ratio=0.7)
    assert [c for c in second.columns if str(c).startswith("Net Sales (P")] == ["Net Sales (P66D)"]
    assert _shop_simplify_shop_qty_top_column(0.8) not in second.columns
    assert _shop_simplify_shop_value_top_column(0.8) not in second.columns
    assert _shop_simplify_shop_compare_column(0.8) not in second.columns
    assert _shop_simplify_shop_qty_top_column(0.7) in second.columns
    assert _shop_simplify_shop_value_top_column(0.7) in second.columns
    assert _shop_simplify_shop_compare_column(0.7) in second.columns


def test_shop_stats_qty_value_and_compare_counts():
    raw, _ = transform_shop_simplify(_df(_shop_net_rows()), data_date=date(2026, 11, 12))
    stats = shop_simplify_stats(raw)
    assert stats["value_available"] is True
    assert stats["window"] == "P73D"
    assert stats["ratio"] == 80
    assert stats["qty_top80"] == 3          # HA21 A、D ＋ HA20 E
    assert stats["value_top80"] == 2        # HA21 A、C
    assert stats["compare"] == {
        _SHOP_SIMPLIFY_COMPARE_BOTH: 1,
        _SHOP_SIMPLIFY_MEASURE_COMPARE_QTY_ONLY: 2,
        _SHOP_SIMPLIFY_MEASURE_COMPARE_VALUE_ONLY: 1,
        _SHOP_SIMPLIFY_COMPARE_NEITHER: 1,
    }


def test_shop_compare_fill_colors_in_export():
    raw, _ = transform_shop_simplify(_df(_shop_net_rows()), data_date=date(2026, 11, 12))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw).getvalue()))["Export"]
    headers = [c.value for c in ws[1]]
    column = headers.index(_shop_simplify_shop_compare_column()) + 1
    sku_column = headers.index("SKU") + 1
    rows = {ws.cell(row=r, column=sku_column).value: r for r in range(2, ws.max_row + 1)}

    def rgb(sku):
        return str(ws.cell(row=rows[sku], column=column).fill.start_color.rgb)[-6:]

    assert rgb("A") == _SHOP_SIMPLIFY_COMPARE_BOTH_FILL
    assert rgb("B") == _SHOP_SIMPLIFY_COMPARE_NEITHER_FILL
    for sku in ("C", "D", "E"):
        assert rgb(sku) not in (
            _SHOP_SIMPLIFY_COMPARE_BOTH_FILL,
            _SHOP_SIMPLIFY_COMPARE_NEITHER_FILL,
        )


def test_shop_measure_compare_labels_contract():
    assert _SHOP_SIMPLIFY_MEASURE_COMPARE_LABELS == (
        "兩者皆是", "僅店舖件數", "僅店舖金額", "兩者皆非",
    )


def test_shop_mode_value_line_isolated_per_shop():
    """金額母體按每間店分開：HA21 A 1,000／B 100 → 只有 A；HA20 A 100／B 900 → 只有 B。
    若兩店合併累計（A 1,100、B 1,000、門檻 1,680）會兩者皆是，故本測試同時驗證逐店母體。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 500, "Net Sales (M-1)": 500, "Net Sales (CM - MTD)": 0},
        {"SKU": "B", "Site Code": "HA21", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 100, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "A", "Site Code": "HA20", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 100, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "B", "Site Code": "HA20", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 400, "Net Sales (M-1)": 500, "Net Sales (CM - MTD)": 0},
    ]
    raw, _ = transform_shop_simplify(_df(rows), data_date=date(2026, 11, 12))
    value_col = _shop_simplify_shop_value_top_column()
    flags = dict(zip(zip(raw["Site Code"], raw["SKU"]), raw[value_col]))
    assert flags[("HA21", "A")] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags[("HA21", "B")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA20", "A")] == _SHOP_SIMPLIFY_TOP80_NO
    assert flags[("HA20", "B")] == _SHOP_SIMPLIFY_TOP80_YES


def test_summary_layout_colours_borders_and_widths():
    """Summary 美化版面：A1 標題／A2 概況、表頭按分類填色、全表框線、數值置中、
    總計列加粗加上框線、欄寬按內容換算、凍結 A 欄並關閉預設格線。"""
    rows = [
        {"SKU": "A", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": "Active", "RP Type": "RF", "Sold Qty (P90D)": 70,
         "Net Sales (M-2)": 3000, "Net Sales (M-1)": 3000, "Net Sales (CM - MTD)": 1000},
        {"SKU": "B", "Site Code": "HA21", "Adj. MCH1": "01 - SKIN CARE",
         "Item Status": "Discontinued", "RP Type": "ND", "Sold Qty (P90D)": 10,
         "Net Sales (M-2)": 100, "Net Sales (M-1)": 100, "Net Sales (CM - MTD)": 100},
        {"SKU": "C", "Site Code": "HA21", "Adj. MCH1": "02 - MAKE UP",
         "Item Status": "Active", "RP Type": "RF", "Sold Qty (P90D)": 5,
         "Net Sales (M-2)": 50, "Net Sales (M-1)": 50, "Net Sales (CM - MTD)": 50},
    ]
    raw, _ = transform_shop_simplify_site(_df(rows), "HA21", data_date=date(2026, 11, 12))
    ws = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))["Summary"]

    # 標題與概況（A3／A4 的第一個區塊位置不變）
    assert ws["A1"].value == "店舖精簡SKU模式 — Summary"
    assert str(ws["A2"].value).startswith("共 3 列 SKU")
    assert "指定店舖 HA21" in ws["A2"].value
    assert ws["A3"].value == "計數 - SKU"
    assert ws["A4"].value == "列標籤"

    # 表頭分類填色：Active 用計數表頭藍、Discontinued 淡紅；全部表頭有細框線
    assert ws["B4"].value == "Active" and ws["C4"].value == "Discontinued"
    assert ws["B4"].fill.start_color.rgb[-6:] == "D9E2F3"
    assert ws["C4"].fill.start_color.rgb[-6:] == "FFC7CE"
    assert all(ws.cell(row=4, column=c).border.left.style == "thin" for c in range(1, 4))

    # 資料格：列標籤靠左、數值置中、千分位格式，零值留空的格亦有框線
    assert ws["A5"].alignment.horizontal == "left"
    assert ws["B5"].alignment.horizontal == "center"
    assert ws["B5"].number_format == "#,##0"
    assert ws["C6"].border.bottom.style == "thin"

    # 總計列：加粗、頂部較粗框線、不填色
    assert ws["A7"].value == "總計" and ws["A7"].font.bold is True
    assert ws["A7"].border.top.style == "medium"
    assert ws["A7"].fill.fill_type is None

    # 佔比區塊：表頭底色改灰，但分類欄（Discontinued）仍保留淡紅
    pct_row = next(
        r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "佔比 - SKU"
    )
    assert ws.cell(row=pct_row + 1, column=1).fill.start_color.rgb[-6:] == "E7E6E6"
    assert ws.cell(row=pct_row + 1, column=3).fill.start_color.rgb[-6:] == "FFC7CE"

    # 交叉區塊的複合欄名按結尾的 RF／ND 上色
    cross_row = next(
        r for r in range(1, ws.max_row + 1)
        if ws.cell(row=r, column=1).value == "計數 - SKU：Item Status × RP Type"
    )
    header = {
        ws.cell(row=cross_row + 1, column=c).value: ws.cell(row=cross_row + 1, column=c)
        for c in range(2, ws.max_column + 1)
        if ws.cell(row=cross_row + 1, column=c).value
    }
    assert header["Active - RF"].fill.start_color.rgb[-6:] == "CCFF99"
    assert header["Active - ND"].fill.start_color.rgb[-6:] == "FFC7CE"

    # 欄寬：A 欄 32–48、其餘 11–22；凍結 A 欄、關閉預設格線
    assert 32 <= ws.column_dimensions["A"].width <= 48
    assert all(
        11 <= ws.column_dimensions[letter].width <= 22
        for letter in ("B", "C", "D")
    )
    assert ws.freeze_panes == "B1"
    assert ws.sheet_view.showGridLines is False


# ──────────────────────────────────────────────────────────────────────────────
# 12. 指定店舖模式：Must Carry SKU List（非必須上載；清單內的 SKU 標示「必需RF」）
# ──────────────────────────────────────────────────────────────────────────────
def _must_carry_rows():
    """HA21 四列：A 高銷（情況表會給 首選RF）、B 低銷（情況表留空）、
    C 停售（Discontinued）、D 為 Buyer 123 的 ND 貨品。"""
    def row(sku, **kw):
        base = {
            "SKU": sku, "Site Code": "HA21", "Shop Nature": "Non Tourist",
            "Adj. MCH1": "01 - SKIN CARE",
            "Item Status": "Active", "RP Type": "RF", "Buyer": "127 - Grace Wong",
            "Sold Qty (P90D)": 10,
            "Net Sales (M-2)": 10, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0,
        }
        base.update(kw)
        return base

    return [
        row("A"),
        row("B", **{"Sold Qty (P90D)": 1, "Net Sales (M-2)": 1}),
        row("C", **{"Item Status": "Discontinued"}),
        row("D", **{"Buyer": "123 - Cara Tsoi", "RP Type": "ND"}),
    ]


def _sct_by_sku(raw):
    return dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))


def test_sku_key_normalises_float_spaces_and_apostrophe():
    assert _shop_simplify_sku_key(1103775) == "1103775"
    assert _shop_simplify_sku_key(1103775.0) == "1103775"
    assert _shop_simplify_sku_key(" 39865a ") == "39865A"
    assert _shop_simplify_sku_key("'0012") == "0012"
    assert _shop_simplify_sku_key("") == ""
    assert _shop_simplify_sku_key(None) == ""
    assert _shop_simplify_sku_key(float("nan")) == ""


def test_read_must_carry_skus_dataframe_normalises_and_warns():
    frame = pd.DataFrame({
        "SKU": [1103775, " 1103776 ", "1103775.0", 1103777.0, ""],
        "Brand": ["X", "X", "X", "Y", "Y"],
        "SST": ["01 - Local"] * 5,
        "MCH2": ["0602 - HEALTH"] * 5,
    })
    skus, warnings = read_must_carry_skus(frame)
    assert skus == {"1103775", "1103776", "1103777"}
    assert any("重複" in w for w in warnings)
    assert any("空白" in w for w in warnings)


def test_read_must_carry_skus_picks_sheet_with_sku_column():
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame({"備註": ["此頁沒有 SKU 欄"]}).to_excel(writer, sheet_name="備註", index=False)
        pd.DataFrame({
            "SKU": ["39865A", " 39865a ", 1103775],
            "Brand": ["X", "X", "Y"],
            "Item Class": ["A", "A", "B"],
            "SKU Desc": ["D1", "D2", "D3"],
            "SST": ["01 - Local"] * 3,
            "MCH1": ["0101 - FACE & NECK"] * 3,
            "MCH2": ["0101 - FACE"] * 3,
            "MCH": ["01 - SKIN CARE"] * 3,
            "Current Item Class": ["A", "A", "B"],
            "Status": ["Active"] * 3,
            "Launch Date": ["2020-01-01"] * 3,
        }).to_excel(writer, sheet_name="Must Carry", index=False)
    skus, warnings = read_must_carry_skus(buf.getvalue())
    assert skus == {"39865A", "1103775"}
    assert any("Must Carry" in w for w in warnings)
    assert any("重複" in w for w in warnings)


def test_read_must_carry_skus_accepts_adj_sku_and_rejects_missing_column():
    skus, _ = read_must_carry_skus(pd.DataFrame({"Adj. SKU": ["A1", "A2"]}))
    assert skus == {"A1", "A2"}
    with pytest.raises(ValueError, match="SKU"):
        read_must_carry_skus(pd.DataFrame({"Brand": ["X"]}))
    with pytest.raises(ValueError, match="SKU"):
        read_must_carry_skus(pd.DataFrame({"SKU": ["", None]}))


def test_site_mode_must_carry_overrides_case_table_and_reports_unmatched():
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, warnings = transform_shop_simplify_site(
        _df(_must_carry_rows()), "HA21", data_date=date(2026, 11, 12),
        sct_rules=rules, must_carry_skus={"B", "Z"},
    )
    sct = _sct_by_sku(raw)
    assert sct["B"] == _SHOP_SIMPLIFY_SCT_MUST_CARRY   # 清單指定，即使情況表原本留空
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_PREFERRED    # 清單外，按情況表
    assert any(
        "Must Carry SKU List" in w and "1 個 SKU 在今次輸出沒有對應列" in w
        for w in warnings
    )
    assert any("Must Carry SKU List 共 2 個 SKU" in w for w in warnings)


def test_site_mode_must_carry_without_rules_marks_only_listed_rows():
    raw, warnings = transform_shop_simplify_site(
        _df(_must_carry_rows()), "HA21", data_date=date(2026, 11, 12),
        must_carry_skus={"B"},
    )
    sct = _sct_by_sku(raw)
    assert sct["B"] == _SHOP_SIMPLIFY_SCT_MUST_CARRY
    assert sct["A"] == ""
    # Buyer 限制只影響清單內的列；未上載清單時 SCT建議 維持全空
    assert sct["D"] == ""
    assert any("已按 Must Carry SKU List 填寫" in w for w in warnings)
    assert not any("SCT建議規則沒有任何組合命中" in w for w in warnings)


def test_site_mode_must_carry_respects_discontinued_and_buyer_nd():
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, warnings = transform_shop_simplify_site(
        _df(_must_carry_rows()), "HA21", data_date=date(2026, 11, 12),
        sct_rules=rules, must_carry_skus={"A", "C", "D"},
    )
    sct = _sct_by_sku(raw)
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_MUST_CARRY
    assert sct["C"] == ""
    assert sct["D"] == _SHOP_SIMPLIFY_SCT_BUYER_ND_VALUE
    assert any("Discontinued 留空" in w and "Must Carry" in w for w in warnings)
    assert any("Buyer 限制" in w for w in warnings)


def test_site_mode_must_carry_matches_numeric_sku_with_float_text():
    rows = [{"SKU": 1103775, "Site Code": "HA21", "Shop Nature": "Non Tourist",
             "Sold Qty (P90D)": 10, "Net Sales (M-2)": 10, "Net Sales (M-1)": 0,
             "Net Sales (CM - MTD)": 0}]
    raw, warnings = transform_shop_simplify_site(
        _df(rows), "HA21", data_date=date(2026, 11, 12), must_carry_skus={" 1103775.0 "}
    )
    assert raw[_SHOP_SIMPLIFY_SCT_COLUMN].tolist() == [_SHOP_SIMPLIFY_SCT_MUST_CARRY]
    assert not any("沒有對應列" in w for w in warnings)


def test_must_carry_summary_and_guide_mark_required_rf():
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, _ = transform_shop_simplify_site(
        _df(_must_carry_rows()), "HA21", data_date=date(2026, 11, 12),
        sct_rules=rules, must_carry_skus={"A"},
    )
    wb = load_workbook(BytesIO(generate_excel_shop_simplify(raw, site_view=True).getvalue()))
    summary = wb["Summary"]
    assert "Must Carry 必需RF 1 列" in summary["A2"].value
    header_row = next(
        r for r in range(1, summary.max_row + 1)
        if summary.cell(row=r, column=1).value == "計數 - SKU：SCT建議"
    )
    headers = {
        summary.cell(row=header_row + 1, column=c).value: c
        for c in range(2, summary.max_column + 1)
        if summary.cell(row=header_row + 1, column=c).value
    }
    assert _SHOP_SIMPLIFY_SCT_MUST_CARRY in headers
    colour = summary.cell(row=header_row + 1, column=headers[_SHOP_SIMPLIFY_SCT_MUST_CARRY])
    assert str(colour.fill.start_color.rgb)[-6:] == _SHOP_SIMPLIFY_SCT_MUST_CARRY_FILL

    guide_text = "\n".join(
        str(wb["說明"].cell(row=i, column=c).value or "")
        for i in range(1, wb["說明"].max_row + 1)
        for c in range(2, 10)
    )
    assert "Must Carry SKU List" in guide_text
    assert _SHOP_SIMPLIFY_SCT_MUST_CARRY in guide_text
    assert "另有 1 列必需RF" in guide_text
    assert "不按組合分拆" in guide_text


# ──────────────────────────────────────────────────────────────────────────────
# 13. 多店舖群組：整合為每個 SKU 一列（數值平均、主打店舖、混合店舖標示）
# ──────────────────────────────────────────────────────────────────────────────
def _consolidate_rows():
    """A 在 HA21（主打）／HA47／HA20 三店，B 只在 HA47（主打店舖沒有 B）。"""
    def row(sku, site, sold, stock, safety, om, d001=100, launch=20120520):
        return {
            "SKU": sku, "Site Code": site, "Shop Nature": "Non Tourist",
            "Adj. MCH1": "01 - SKIN CARE", "MCH2": "0101 - FACE & NECK",
            "Item Status": "Active", "RP Type": "RF", "Buyer": "127 - Grace Wong",
            "OM": om, "Adj. Safety Stock": safety, "Shop Stock Qty (CM)": stock,
            "D001 Net Stock Qty (CM)": d001, "Launch Date": launch,
            "Sold Qty (P90D)": sold,
            "Net Sales (M-2)": sold * 10, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0,
        }

    return [
        row("A", "HA21", 10, 4, 2, "OM1", launch=20120520),
        row("A", "HA47", 20, 6, 4, "OM2", launch=20230101),
        row("A", "HA20", 30, 8, 6, "OM3", launch=20230101),
        row("B", "HA47", 5, 3, 1, "OM2", launch=20230101),
    ]


def test_consolidate_one_row_per_sku_and_uses_primary_shop_data():
    raw, warnings = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"],
        data_date=date(2026, 11, 12), consolidate=True, primary_site="HA21",
    )
    assert len(raw) == 2
    assert list(raw["SKU"]) == ["A", "B"]
    assert "__site" not in raw.columns and "__key" not in raw.columns
    a = raw.set_index("SKU").loc["A"]
    assert a["Site Code"] == "HA21" and a["OM"] == "OM1"
    assert a["Sold Qty (P90D)"] == 10          # 主打店舖 HA21 的數字（不是平均）
    assert a["Shop Stock Qty (CM)"] == 4
    assert a["Adj. Safety Stock"] == 2
    assert a["D001 Net Stock Qty (CM)"] == 100
    assert a["Net Sales (P73D)"] == 100
    assert a["Launch Date"] == 20120520
    assert a[_SHOP_SIMPLIFY_SOURCE_SITE_COLUMN] == "HA21"
    assert a[_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN] == 3
    assert set(str(a[_SHOP_SIMPLIFY_MIXED_SITES_COLUMN]).split("、")) == {"HA21", "HA47", "HA20"}
    b = raw.set_index("SKU").loc["B"]
    assert b["Site Code"] == "HA47"            # 主打店舖沒有 B → 用首間有資料的店舖
    assert b[_SHOP_SIMPLIFY_SOURCE_SITE_COLUMN] == "HA47"
    assert b[_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN] == 1
    assert b["Sold Qty (P90D)"] == 5
    assert any("已整合為每個 SKU 一列" in w for w in warnings)
    assert any("1 個 SKU 在主打店舖「HA21」沒有資料列" in w for w in warnings)


def test_consolidate_store_flags_use_primary_values():
    """過去90日有無賣過／有無存貨等店舖層旗標取主打店舖，不取其他店的數字。"""
    rows = [
        {"SKU": "C", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 0, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 5,
         "Net Sales (M-2)": 0, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
        {"SKU": "C", "Site Code": "HA47", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 50, "Shop Stock Qty (LM)": 0, "Shop Stock Qty (CM)": 0,
         "Net Sales (M-2)": 500, "Net Sales (M-1)": 0, "Net Sales (CM - MTD)": 0},
    ]
    raw, _ = transform_shop_simplify_site(
        _df(rows), ["HA21", "HA47"], consolidate=True, primary_site="HA21"
    )
    row = raw.set_index("SKU").loc["C"]
    assert row["Sold Qty (P90D)"] == 0
    assert row[_SHOP_SIMPLIFY_SOLD_COLUMN] == _SHOP_SIMPLIFY_SOLD_NO
    assert row[_SHOP_SIMPLIFY_STOCK_COLUMN] == _SHOP_SIMPLIFY_STOCK_YES
    assert row[_SHOP_SIMPLIFY_SOURCE_SITE_COLUMN] == "HA21"
    assert row[_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN] == 2


def test_consolidate_keeps_pooled_flags_and_sct_suggestion():
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]
    raw, _ = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"],
        data_date=date(2026, 11, 12), consolidate=True, primary_site="HA21",
        sct_rules=rules,
    )
    flags = dict(zip(raw["SKU"], raw[_shop_simplify_site_top80_column("HA21+HA47+HA20")]))
    assert flags["A"] == _SHOP_SIMPLIFY_TOP80_YES
    assert flags["B"] == _SHOP_SIMPLIFY_TOP80_NO
    sct = dict(zip(raw["SKU"], raw[_SHOP_SIMPLIFY_SCT_COLUMN]))
    assert sct["A"] == _SHOP_SIMPLIFY_SCT_PREFERRED
    assert sct["B"] == ""


def test_consolidate_default_off_keeps_per_shop_rows():
    raw, _ = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"], data_date=date(2026, 11, 12)
    )
    assert len(raw) == 4
    assert _SHOP_SIMPLIFY_MIXED_COUNT_COLUMN not in raw.columns
    assert _SHOP_SIMPLIFY_MIXED_SITES_COLUMN not in raw.columns


def test_consolidate_blank_sku_rows_not_merged():
    rows = _consolidate_rows() + [
        {"SKU": "", "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 1, "Net Sales (M-2)": 1, "Net Sales (M-1)": 0,
         "Net Sales (CM - MTD)": 0},
        {"SKU": "", "Site Code": "HA47", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 1, "Net Sales (M-2)": 1, "Net Sales (M-1)": 0,
         "Net Sales (CM - MTD)": 0},
    ]
    raw, warnings = transform_shop_simplify_site(
        _df(rows), ["HA21", "HA47", "HA20"], consolidate=True, primary_site="HA21"
    )
    assert len(raw) == 4
    blanks = raw[raw["SKU"].fillna("").astype(str).str.strip() == ""]
    assert len(blanks) == 2
    assert set(blanks[_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN].tolist()) == {1}
    assert any("SKU」空白，未有整合" in w for w in warnings)


def test_consolidate_numeric_sku_uses_primary_value():
    rows = [
        {"SKU": 1103775, "Site Code": "HA21", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 10, "Net Sales (M-2)": 10, "Net Sales (M-1)": 0,
         "Net Sales (CM - MTD)": 0},
        {"SKU": 1103775, "Site Code": "HA47", "Shop Nature": "Non Tourist",
         "Sold Qty (P90D)": 20, "Net Sales (M-2)": 20, "Net Sales (M-1)": 0,
         "Net Sales (CM - MTD)": 0},
    ]
    raw, _ = transform_shop_simplify_site(
        _df(rows), ["HA21", "HA47"], consolidate=True, primary_site="HA21"
    )
    assert len(raw) == 1
    assert str(raw.loc[0, "SKU"]) == "1103775"
    assert raw.loc[0, "Sold Qty (P90D)"] == 10


def test_consolidate_invalid_primary_falls_back_with_warning():
    raw, warnings = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"],
        consolidate=True, primary_site="HA99",
    )
    assert any("主打店舖「HA99」不在所選店舖的資料中" in w for w in warnings)
    assert raw.attrs["shop_simplify_consolidation"]["primary_site"] == "HA21"
    assert raw.set_index("SKU").loc["A", "Site Code"] == "HA21"


def test_consolidate_single_shop_no_effect():
    raw, _ = transform_shop_simplify_site(
        _df(_consolidate_rows()), "HA21", consolidate=True, primary_site="HA21"
    )
    assert len(raw) == 1
    assert _SHOP_SIMPLIFY_MIXED_COUNT_COLUMN not in raw.columns


def test_consolidate_stats_summary_and_guide():
    raw, _ = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"],
        data_date=date(2026, 11, 12), consolidate=True, primary_site="HA21",
    )
    stats = shop_simplify_site_stats(
        raw, ["HA21", "HA47", "HA20"], primary_site="HA21"
    )
    assert stats["consolidated"] is True
    assert stats["rows"] == 2 and stats["skus"] == 2
    assert stats["site"] == "HA21+HA47+HA20"
    assert stats["site_count"] == 3
    assert (stats["mixed_min"], stats["mixed_max"]) == (1, 3)

    wb = load_workbook(BytesIO(
        generate_excel_shop_simplify(raw, site_view=True, primary_site="HA21").getvalue()
    ))
    summary = wb["Summary"]
    a2 = summary["A2"].value
    assert "指定店舖 3 間" in a2
    assert "整合為每個 SKU 一列" in a2
    assert "主打店舖 HA21" in a2
    header_row = next(
        r for r in range(1, summary.max_row + 1)
        if summary.cell(row=r, column=1).value == "計數 - SKU：混合店舖數"
    )
    labels = [
        summary.cell(row=header_row + 1, column=c).value
        for c in range(2, summary.max_column + 1)
        if summary.cell(row=header_row + 1, column=c).value
    ]
    assert labels[:2] == ["1 間", "3 間"]

    guide_text = "\n".join(
        str(wb["說明"].cell(row=i, column=c).value or "")
        for i in range(1, wb["說明"].max_row + 1)
        for c in range(2, 10)
    )
    assert "整合：本檔已把所選 3 間店舖整合為每個 SKU 一列" in guide_text
    assert "主打店舖「HA21」" in guide_text


def test_consolidate_export_shows_mixed_columns():
    from openpyxl.utils import get_column_letter

    raw, _ = transform_shop_simplify_site(
        _df(_consolidate_rows()), ["HA21", "HA47", "HA20"],
        consolidate=True, primary_site="HA21",
    )
    ws = load_workbook(BytesIO(
        generate_excel_shop_simplify(raw, site_view=True, primary_site="HA21").getvalue()
    ))["Export"]
    headers = [c.value for c in ws[1]]
    for name in (
        _SHOP_SIMPLIFY_SOURCE_SITE_COLUMN,
        _SHOP_SIMPLIFY_MIXED_COUNT_COLUMN,
        _SHOP_SIMPLIFY_MIXED_SITES_COLUMN,
    ):
        assert name in headers
        letter = get_column_letter(headers.index(name) + 1)
        assert not ws.column_dimensions[letter].hidden


def test_consolidate_helper_uses_primary_row_and_counts_matching_rows():
    """混合店舖數只計實際有該 SKU 的店舖；數值取主打店舖的列。"""
    frame = pd.DataFrame({
        "SKU": ["A", "A", "B"],
        "Site Code": ["HA21", "HA47", "HA21"],
        "OM": ["OM1", "OM2", "OM1"],
        "Sold Qty (P90D)": [10.0, 30.0, 5.0],
    })
    out, info = _shop_simplify_consolidate_sites(frame, "SKU", "Site Code", "HA21")
    a = out.set_index("SKU").loc["A"]
    assert a["Sold Qty (P90D)"] == 10
    assert a[_SHOP_SIMPLIFY_SOURCE_SITE_COLUMN] == "HA21"
    assert a[_SHOP_SIMPLIFY_MIXED_COUNT_COLUMN] == 2
    assert info["rows_after"] == 2 and info["skus"] == 2


def test_guide_sheet_embeds_visual_store_guide_without_overlap():
    """指定店舖與原模式的「說明」工作表均在第一節後嵌入圖解，且第二節不與圖片重疊。"""
    rows = _site_rows_with_net()
    rules = _SHOP_SIMPLIFY_SCT_PRESETS[_SHOP_SIMPLIFY_SCT_DEFAULT_PRESET]

    raw_site, _ = transform_shop_simplify_site(
        _df(rows), "HA21", data_date=date(2026, 11, 12), sct_rules=rules
    )
    raw_base, _ = transform_shop_simplify(
        _df(rows), data_date=date(2026, 11, 12), sct_rules=_SHOP_SIMPLIFY_SCT_SHOP_DEFAULT
    )

    for raw, site_view in ((raw_site, True), (raw_base, False)):
        ws = load_workbook(
            BytesIO(generate_excel_shop_simplify(raw, site_view=site_view).getvalue())
        )["說明"]
        assert len(ws._images) == 1
        im = ws._images[0]
        # 圖片錨定於 B 欄（0-based col == 1）
        assert im.anchor._from.col == 1
        img_top_row = im.anchor._from.row + 1  # 轉為 1-based
        img_rows = round(im.anchor.ext.cy / 9525 / 15)

        sec2 = next(
            r for r in range(1, ws.max_row + 1)
            if "二、本檔「SCT建議」分佈速查表" in str(ws.cell(row=r, column=2).value or "")
        )
        assert sec2 >= img_top_row + img_rows

        sec4 = next(
            r for r in range(1, ws.max_row + 1)
            if "四、附錄：進階參考" in str(ws.cell(row=r, column=2).value or "")
        )
        assert sec4 > sec2


