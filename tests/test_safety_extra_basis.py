# -*- coding: utf-8 -*-
"""Safety Stock Review 新增計算邏輯測試（v1.124.0）。

覆蓋四項「新增、不取代」的選項：
- 雙基準包絡（envelope）：建議值 = max(月銷倍率建議值, 周轉所需量)
- 服務水平統計（service）：建議值 = ceil(日均銷 × 基準天數 + z × σ 日均 × √基準天數)
- 需求動能調整（demand_momentum）：月均 × clip(近兩個月 ÷ 前兩個月)
- 銷量帶分級保底（band_floor）：保底件數按同 SKU 銷量帶取值
並斷言四項全部關閉時，輸出與舊版逐格相同。
"""

import math

import numpy as np
import pandas as pd
from openpyxl import Workbook

import transformer as t
from modes.safety_review import (
    _SSR_BAND_FLOOR_DEFAULT,
    _SSR_SAFETY_BASIS_ENVELOPE,
    _SSR_SAFETY_BASIS_RATE,
    _SSR_SAFETY_BASIS_SERVICE,
    _SSR_SAFETY_BASIS_TURNDAY,
    _normalize_momentum_bounds,
    _normalize_ssr_band_floor,
    _normalize_ssr_safety_basis,
    _ssr_band_floor_array,
    _ssr_demand_sigma,
    _ssr_momentum_factor,
    _ssr_service_z,
    _write_combined_guide_sheet,
)

_RATES_O = {"default": 0.5, "tourist": 0.3, "mix": 0.4}
_RATES_P = {"default": 0.5, "tourist": 0.5, "mix": 0.5}
_DAYS = {"Tourist": 7, "Mix": 9, "Non Tourist": 10}


def _row(**kw):
    row = {
        "Buyer": "B1", "Brand": "BrandA", "SKU": "1001", "Site Code": "S01",
        "Item_Shop": "Some Product-S01", "Shop Stock Status": "Normal",
        "Adj. Safety Stock": 5, "Shop Monthly Sold Qty (P90D)": 30,
        "Sold Qty (P90D)": 90, "Sold Qty (CM - MTD)": 15.0,
        "Shop Nature": "Tourist", "RP Type": "RF", "Shop Stock Qty (CM)": 0,
        "Supply Source": "Warehouse", "OM": "OM1", "Adj. MCH1": "MchA", "Adj. SST": "SstA",
        "Sold Qty (M-2)": 20, "Sold Qty (M-1)": 30,
    }
    row.update(kw)
    return row


def _df(rows):
    return pd.DataFrame([_row(**r) for r in rows])


def _calc(df, **kw):
    params = dict(
        rates_overstock=_RATES_O, rates_oos=_RATES_P,
        mtd_days=15, month_total_days=30,
        safety_mode=kw.pop("safety_mode", "allow_both"),
        safety_days=_DAYS,
    )
    params.update(kw)
    return t._add_combined_recommendation_columns(df, **params)


# ── 基準正規化與 z 值 ────────────────────────────────────────────────────────

def test_normalize_new_bases():
    assert _normalize_ssr_safety_basis("envelope") == _SSR_SAFETY_BASIS_ENVELOPE
    assert _normalize_ssr_safety_basis("雙基準") == _SSR_SAFETY_BASIS_ENVELOPE
    assert _normalize_ssr_safety_basis("service") == _SSR_SAFETY_BASIS_SERVICE
    assert _normalize_ssr_safety_basis("服務水平") == _SSR_SAFETY_BASIS_SERVICE
    # 未知值仍退回月銷倍率（舊行為不變）
    assert _normalize_ssr_safety_basis("nonsense") == _SSR_SAFETY_BASIS_RATE


def test_service_z_mapping():
    assert _ssr_service_z(90) == 1.2816
    assert _ssr_service_z(95) == 1.6449
    assert _ssr_service_z(97.5) == 1.9600
    assert _ssr_service_z(99) == 2.3263
    # 取最接近檔位；直接傳 z 時原值採用；未知值退回 95%
    assert _ssr_service_z(94) == 1.6449
    assert _ssr_service_z(1.5) == 1.5
    assert _ssr_service_z(None) == 1.6449
    assert _ssr_service_z("abc") == 1.6449


def test_raw_columns_include_new_fields():
    for col in ("需求標準差 (月)", "服務水平 z", "變異緩衝 (件)", "月銷動能係數"):
        assert col in t.COMBINED_RAW_COLS


# ── 雙基準包絡 ──────────────────────────────────────────────────────────────

def test_envelope_is_max_of_two_bases():
    df = _df([
        {"SKU": "1", "Sold Qty (P90D)": 90, "Shop Monthly Sold Qty (P90D)": 30},
        {"SKU": "2", "Sold Qty (P90D)": 900, "Shop Monthly Sold Qty (P90D)": 300},
    ])
    rate = _calc(df, safety_basis="rate")
    turn = _calc(df, safety_basis="turnday")
    env = _calc(df, safety_basis="envelope")
    assert env["Recommend Safety Stock"].tolist() == [
        max(a, b) for a, b in zip(rate["Recommend Safety Stock"], turn["Recommend Safety Stock"])
    ]
    # 兩列均受 OOS 底線 Y 主導（Y＝15／83），包絡不會低於任何一條基準
    # 包絡不會低於任何一條基準
    assert (env["Recommend Safety Stock"] >= rate["Recommend Safety Stock"]).all()
    assert (env["Recommend Safety Stock"] >= turn["Recommend Safety Stock"]).all()


# ── 服務水平（統計） ────────────────────────────────────────────────────────

def test_demand_sigma_uses_three_months():
    df = _df([{"SKU": "1", "Sold Qty (P90D)": 90, "Shop Monthly Sold Qty (P90D)": 30,
               "Sold Qty (M-2)": 20, "Sold Qty (M-1)": 30, "Sold Qty (CM - MTD)": 15.0}])
    sigma, actual = _ssr_demand_sigma(df, mtd_days=15, month_total_days=30)
    assert actual is True
    expected = float(np.std([20.0, 30.0, 30.0], ddof=1))
    assert math.isclose(float(sigma[0]), expected, rel_tol=1e-9)


def test_demand_sigma_poisson_fallback_without_history():
    df = _df([{"SKU": "1", "Shop Monthly Sold Qty (P90D)": 25}]).drop(
        columns=["Sold Qty (M-2)", "Sold Qty (M-1)", "Sold Qty (CM - MTD)"]
    )
    sigma, actual = _ssr_demand_sigma(df, mtd_days=15, month_total_days=30)
    assert actual is False
    assert math.isclose(float(sigma[0]), 5.0, rel_tol=1e-9)  # √25


def test_service_basis_formula_and_monotonic():
    df = _df([{"SKU": "1", "Sold Qty (P90D)": 90, "Shop Monthly Sold Qty (P90D)": 30,
               "Sold Qty (M-2)": 20, "Sold Qty (M-1)": 30, "Sold Qty (CM - MTD)": 15.0}])
    out90 = _calc(df, safety_basis="service", service_level=90)
    out95 = _calc(df, safety_basis="service", service_level=95)
    out99 = _calc(df, safety_basis="service", service_level=99)

    sigma_m = float(np.std([20.0, 30.0, 30.0], ddof=1))
    sigma_lt = sigma_m / math.sqrt(30.5) * math.sqrt(7)
    mean_part = 90 / 90 * 7
    for level, out in ((90, out90), (95, out95), (99, out99)):
        expected = math.ceil(mean_part + _ssr_service_z(level) * sigma_lt)
        assert int(out["Recommend Safety Stock"].iloc[0]) == expected
        assert int(out["變異緩衝 (件)"].iloc[0]) == math.ceil(_ssr_service_z(level) * sigma_lt)
    assert out90["Recommend Safety Stock"].iloc[0] <= out95["Recommend Safety Stock"].iloc[0]
    assert out95["Recommend Safety Stock"].iloc[0] <= out99["Recommend Safety Stock"].iloc[0]
    # 服務水平基準不低於同一份資料的周轉天數基準（σ ≥ 0）
    turn = _calc(df, safety_basis="turnday")
    assert out95["Recommend Safety Stock"].iloc[0] >= turn["Recommend Safety Stock"].iloc[0]


def test_service_basis_audit_columns_only_when_used():
    df = _df([{}])
    rate = _calc(df, safety_basis="rate")
    for col in ("需求標準差 (月)", "服務水平 z", "變異緩衝 (件)"):
        assert col not in rate.columns
    svc = _calc(df, safety_basis="service")
    for col in ("需求標準差 (月)", "服務水平 z", "變異緩衝 (件)"):
        assert col in svc.columns


def test_service_basis_zero_sales_old_item_stays_zero():
    df = _df([{"SKU": "1", "Sold Qty (P90D)": 0, "Shop Monthly Sold Qty (P90D)": 0,
               "Sold Qty (M-2)": 0, "Sold Qty (M-1)": 0, "Sold Qty (CM - MTD)": 0,
               "Adj. Safety Stock": 4}])
    out = _calc(df, safety_basis="service")
    assert int(out["Recommend Safety Stock"].iloc[0]) == 0
    assert int(out["變異緩衝 (件)"].iloc[0]) == 0


# ── 需求動能調整 ────────────────────────────────────────────────────────────

def test_momentum_bounds_normalize():
    assert _normalize_momentum_bounds(None) == (0.7, 1.3)
    assert _normalize_momentum_bounds((0.8, 1.2)) == (0.8, 1.2)
    assert _normalize_momentum_bounds((1.3, 0.7)) == (0.7, 1.3)  # 上下限倒置 → 預設
    assert _normalize_momentum_bounds((0.0, 1.0)) == (0.7, 1.3)  # 下限不可為 0


def test_momentum_factor_and_clip():
    df = _df([
        # 上升：近兩個月 (30 + 30) / 2 = 30；前兩個月 (20 + 30) / 2 = 25 → 1.2
        {"SKU": "1", "Sold Qty (M-2)": 20, "Sold Qty (M-1)": 30, "Sold Qty (CM - MTD)": 15.0},
        # 急升：近 (30 + 150) / 2 = 90；前 (20 + 30) / 2 = 25 → 3.6 → 夾至 1.3
        {"SKU": "2", "Sold Qty (M-2)": 20, "Sold Qty (M-1)": 30, "Sold Qty (CM - MTD)": 75.0},
        # 無銷售：分母 0 → 不調整
        {"SKU": "3", "Sold Qty (M-2)": 0, "Sold Qty (M-1)": 0, "Sold Qty (CM - MTD)": 0},
    ])
    factor, ok = _ssr_momentum_factor(df, mtd_days=15, month_total_days=30, bounds=(0.7, 1.3))
    assert ok is True
    assert np.allclose(factor, [1.2, 1.3, 1.0])


def test_momentum_missing_columns_returns_one():
    df = _df([{}]).drop(columns=["Sold Qty (M-2)", "Sold Qty (M-1)"])
    factor, ok = _ssr_momentum_factor(df, mtd_days=15, month_total_days=30)
    assert ok is False
    assert np.allclose(factor, [1.0])


def test_momentum_changes_recommendation_and_writes_factor():
    df = _df([{}])
    base = _calc(df, safety_basis="turnday")
    up = _calc(df, safety_basis="turnday", demand_momentum=True)
    assert int(up["月銷動能係數"].iloc[0] * 100) == 120
    assert int(up["Recommend Safety Stock"].iloc[0]) == math.ceil(90 * 1.2 / 90 * 7)
    assert up["Recommend Safety Stock"].iloc[0] > base["Recommend Safety Stock"].iloc[0]
    # 關閉時不輸出該欄，且與基準完全相同
    assert "月銷動能係數" not in base.columns
    assert base["Recommend Safety Stock"].tolist() == _calc(df, safety_basis="turnday", demand_momentum=False)["Recommend Safety Stock"].tolist()


# ── 銷量帶分級保底 ──────────────────────────────────────────────────────────

def test_band_floor_normalize():
    assert _normalize_ssr_band_floor(None) == {}
    # 受貨倉 MOQ 2 件操作影響，有銷量帶（高／中／低銷）強制不少於 3 件，零銷可為 0
    assert _normalize_ssr_band_floor({"高銷": 6.4, "中銷": -3, "低銷": "2", "零銷": 0}) == {
        "高銷": 6, "中銷": 3, "低銷": 3, "零銷": 0,
    }
    assert _normalize_ssr_band_floor({"未知": 9}) == {}


def test_band_floor_array_maps_bands():
    df = _df([
        {"SKU": "1", "Site Code": "S01", "Sold Qty (P90D)": 100},
        {"SKU": "1", "Site Code": "S02", "Sold Qty (P90D)": 60},
        {"SKU": "1", "Site Code": "S03", "Sold Qty (P90D)": 30},
        {"SKU": "1", "Site Code": "S04", "Sold Qty (P90D)": 1},
    ])
    sold = df["Sold Qty (P90D)"].to_numpy(dtype=float)
    assert _ssr_band_floor_array(df, _SSR_BAND_FLOOR_DEFAULT, sold).tolist() == [5, 3, 3, 3]
    # 未提供分級時一律 3 件（現行行為）
    assert _ssr_band_floor_array(df, {}, sold).tolist() == [3, 3, 3, 3]


def test_band_floor_changes_floor_only_for_low_band():
    rows = [
        {"SKU": "1", "Site Code": "S01", "Sold Qty (P90D)": 100, "Shop Monthly Sold Qty (P90D)": 33},
        {"SKU": "1", "Site Code": "S02", "Sold Qty (P90D)": 60, "Shop Monthly Sold Qty (P90D)": 20},
        {"SKU": "1", "Site Code": "S03", "Sold Qty (P90D)": 30, "Shop Monthly Sold Qty (P90D)": 10},
        {"SKU": "1", "Site Code": "S04", "Sold Qty (P90D)": 1, "Shop Monthly Sold Qty (P90D)": 0.3},
    ]
    df = _df(rows)
    base = _calc(df, safety_basis="turnday")
    banded = _calc(df, safety_basis="turnday", band_floor=_SSR_BAND_FLOOR_DEFAULT)
    # 低銷店（S04，1 件）：受貨倉 MOQ 2 件影響，分級保底仍不少於 3 件
    assert int(base["Recommend Safety Stock"].iloc[3]) == 3
    assert int(banded["Recommend Safety Stock"].iloc[3]) == 3
    assert banded["_safety_floor_units"].tolist() == [5, 3, 3, 3]
    # 高銷店（S01）周轉所需量遠高於保底 → 建議值不受保底影響
    assert int(base["Recommend Safety Stock"].iloc[0]) == int(banded["Recommend Safety Stock"].iloc[0])


def test_band_floor_applies_to_overstock_cap():
    df = _df([{"SKU": "1", "Adj. Safety Stock": 10, "Shop Monthly Sold Qty (P90D)": 2,
               "Sold Qty (P90D)": 100}])
    base = _calc(df, safety_basis="rate")
    # 單店單 SKU 的有銷列不足 4 間 → 一律中銷帶，改設中銷保底 5 件
    raised = _calc(df, safety_basis="rate", band_floor={"中銷": 5})
    assert int(base["Overstock Cap (X)"].iloc[0]) == 3
    assert int(raised["Overstock Cap (X)"].iloc[0]) == 5


def test_band_floor_note_uses_actual_units():
    rows = [
        {"SKU": "1", "Site Code": "S01", "Sold Qty (P90D)": 100, "Shop Monthly Sold Qty (P90D)": 33},
        {"SKU": "1", "Site Code": "S02", "Sold Qty (P90D)": 60, "Shop Monthly Sold Qty (P90D)": 20},
        {"SKU": "1", "Site Code": "S03", "Sold Qty (P90D)": 30, "Shop Monthly Sold Qty (P90D)": 10},
        {"SKU": "1", "Site Code": "S04", "Sold Qty (P90D)": 1, "Shop Monthly Sold Qty (P90D)": 0.3},
    ]
    df = pd.DataFrame([_row(**r) for r in rows])
    _, raw, _, _ = t.transform_combined(
        df, rates_overstock=_RATES_O, rates_oos=_RATES_P,
        mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="turnday", safety_days=_DAYS, band_floor=_SSR_BAND_FLOOR_DEFAULT,
    )
    issues = t._build_combined_shop_issues(raw)
    notes = " ".join(str(v) for v in issues["建議方法"])
    # 受貨倉 MOQ 2 件操作影響，有銷量店舖保底不少於 3 件
    assert "最低建議設定為 3 件" in notes


# ── 預設不變（回歸）────────────────────────────────────────────────────────

def test_defaults_unchanged():
    df = pd.DataFrame([
        _row(),
        _row(**{"SKU": "1002", "Site Code": "S02", "Sold Qty (P90D)": 30, "Shop Monthly Sold Qty (P90D)": 10}),
    ])
    a = _calc(df)
    b = _calc(df, safety_basis="rate", demand_momentum=False, band_floor=None)
    pd.testing.assert_frame_equal(a, b)

    s1, r1, _, w1 = t.transform_combined(
        df, rates_overstock=_RATES_O, rates_oos=_RATES_P,
        mtd_days=15, month_total_days=30, safety_mode="allow_both",
    )
    s2, r2, _, w2 = t.transform_combined(
        df, rates_overstock=_RATES_O, rates_oos=_RATES_P,
        mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="rate", service_level=None, demand_momentum=False,
        momentum_bounds=None, band_floor=None,
    )
    pd.testing.assert_frame_equal(s1, s2)
    pd.testing.assert_frame_equal(r1, r2)
    assert w1 == w2


def test_transform_warns_when_service_history_missing():
    df = pd.DataFrame([_row()]).drop(columns=["Sold Qty (M-2)", "Sold Qty (M-1)"])
    _, raw, _, warnings = t.transform_combined(
        df, rates_overstock=_RATES_O, rates_oos=_RATES_P,
        mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="service",
    )
    assert any("服務水平" in str(w) for w in warnings)
    assert raw["需求標準差 (月)"].notna().all()  # 退回 Poisson 仍有值


def test_guide_sheet_echoes_new_params():
    wb = Workbook()
    ws = wb.active
    _write_combined_guide_sheet(ws, {
        "safety_basis": "service", "service_level": 97.5,
        "safety_mode": "allow_both", "safety_days": _DAYS,
        "demand_momentum": True, "momentum_bounds": (0.8, 1.2),
        "band_floor": {"高銷": 5, "中銷": 3, "低銷": 2, "零銷": 0},
        "rates_overstock": _RATES_O, "rates_oos": _RATES_P,
    }, "nature")
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)
    assert "服務水平 (統計)" in text
    assert "z = 1.9600" in text or "z = 1.96" in text
    assert "需求動能調整" in text and "0.8–1.2" in text
    assert "高銷 5 件" in text


def test_guide_sheet_has_two_images_and_sections():
    """說明頁要有 ⑤（X/Y 兩步圖）與 ⑥（四種基準與開關）兩節及兩張圖。"""
    wb = Workbook()
    ws = wb.active
    _write_combined_guide_sheet(ws, {"safety_basis": "service", "service_level": 95}, "nature")
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)
    assert "⑤ Safety 計算邏輯圖" in text
    assert "⑥ 四種計算基準與兩個選用開關" in text
    assert len(ws._images) == 2


def test_guide_sheet_explains_service_level_z():
    """服務水平的「意思」與 z 對照表要寫進 ① 參數表，不只是一個數值。"""
    wb = Workbook()
    ws = wb.active
    _write_combined_guide_sheet(ws, {"safety_basis": "service", "service_level": 97.5}, "nature")
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)
    assert "服務水平（統計基準用）" in text
    assert "缺貨風險約 2.5%" in text
    assert "本次已套用" in text
    assert "97.5% 1.9600" in text          # z 對照表（不只印選中那一個）
    assert "σ 日均 × √基準天數" in text      # z 只乘緩衝項
    assert "ddof=1" in text                # σ 估法

    # 未選用服務水平基準時，兩列仍照錄並標明「本次未套用」
    ws2 = Workbook().active
    _write_combined_guide_sheet(ws2, {"safety_basis": "rate"}, "nature")
    text2 = " ".join(str(c.value) for row in ws2.iter_rows() for c in row if c.value is not None)
    assert "本次未套用" in text2
