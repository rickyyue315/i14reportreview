# -*- coding: utf-8 -*-
"""Safety Stock Review 情景預設、放寬天數、月銷倍率預設、緩衝帶及單次下調上限測試。"""

import pandas as pd
from openpyxl import Workbook

import transformer as t
from modes.safety_review import (
    _SSR_BAND_FLOOR_MIN_ACTIVE,
    _SSR_DROP_CAP_NOTE_COLUMN,
    _SSR_RATES_OOS_DEFAULT,
    _SSR_RATES_OVERSTOCK_DEFAULT,
    _SSR_SAFETY_DAYS_MAX,
    _SSR_SAFETY_DAYS_MIN,
    _SSR_SCENARIO_PRESETS,
    _SSR_UNCAPPED_REC_COLUMN,
    _normalize_ssr_deadband_units,
    _normalize_ssr_max_drop_pct,
    _ssr_safety_days,
    _write_combined_guide_sheet,
)
from views.analyzer_helpers import (
    SSR_AUTO_PREVIEW_MAX_ROWS,
    ssr_build_logic_and_expectation,
    ssr_resolve_scenario_status,
    ssr_summarize_preview_raw,
)


def _row(**kw):
    row = {
        "Buyer": "B1",
        "Brand": "BrandA",
        "SKU": "1001",
        "Site Code": "S01",
        "Item_Shop": "Test Product-S01",
        "Shop Stock Status": "Normal",
        "Adj. Safety Stock": 10,
        "Shop Monthly Sold Qty (P90D)": 9,
        "Sold Qty (P90D)": 27,
        "Sold Qty (CM - MTD)": 4.5,
        "Shop Nature": "Tourist",
        "RP Type": "RF",
        "Shop Stock Qty (CM)": 10,
        "Supply Source": "Warehouse",
        "OM": "OM1",
        "Adj. MCH1": "MchA",
        "Adj. SST": "SstA",
        "Sold Qty (M-2)": 9,
        "Sold Qty (M-1)": 9,
    }
    row.update(kw)
    return row


def _df(rows):
    return pd.DataFrame([_row(**r) for r in rows])


def test_scenario_presets_invariants():
    assert set(_SSR_SCENARIO_PRESETS.keys()) == {
        "normal", "pre_promo", "post_promo", "pre_peak", "post_peak",
        "cautious", "hot_stock", "clearance",
    }
    for key, cfg in _SSR_SCENARIO_PRESETS.items():
        assert cfg.get("group") in ("regular", "special"), key
        assert str(cfg.get("when") or "").strip(), key
        assert str(cfg.get("expected") or "").strip(), key
        # 受貨倉 MOQ 2 件操作影響，所有情景的有銷量店舖保底一律 ≥ 3 件
        for band in ("高銷", "中銷", "低銷"):
            assert cfg["band_floor"][band] >= _SSR_BAND_FLOOR_MIN_ACTIVE, (key, band)
        assert cfg["band_floor"]["零銷"] == 0
        # 所有情景的 Overstock 上限比率必須 ≥ OOS 底線比率（不出現倒掛）
        for nat in ("tourist", "mix", "default"):
            assert cfg["rates_overstock"][nat] >= cfg["rates_oos"][nat], (key, nat)
        # 所有情景的周轉天數必須落在 5–21 日範圍內
        for nat, d in cfg["safety_days"].items():
            assert _SSR_SAFETY_DAYS_MIN <= d <= _SSR_SAFETY_DAYS_MAX, (key, nat, d)


def test_default_rates_no_longer_inverted():
    for nat in ("tourist", "mix", "default"):
        assert _SSR_RATES_OVERSTOCK_DEFAULT[nat] >= _SSR_RATES_OOS_DEFAULT[nat]
    assert _SSR_RATES_OVERSTOCK_DEFAULT == {"tourist": 0.35, "mix": 0.30, "default": 0.25}
    assert _SSR_RATES_OOS_DEFAULT == {"tourist": 0.30, "mix": 0.25, "default": 0.20}


def test_ssr_safety_days_widened_range():
    days, warns = _ssr_safety_days({"Tourist": 14, "Mix": 12, "Non Tourist": 5})
    assert days == {"Tourist": 14, "Mix": 12, "Non Tourist": 5}
    assert warns == []

    days2, warns2 = _ssr_safety_days({"Tourist": 25, "Mix": 3, "Non Tourist": 21})
    assert days2 == {"Tourist": 21, "Mix": 5, "Non Tourist": 21}
    assert len(warns2) == 2
    assert all("箝制" in w for w in warns2)


def test_deadband_normalizer_and_behavior():
    assert _normalize_ssr_deadband_units(None) == 0
    assert _normalize_ssr_deadband_units(-2) == 0
    assert _normalize_ssr_deadband_units(1) == 1
    assert _normalize_ssr_deadband_units(True) == 0

    df = _df([
        # S01: P90D=90, 10d -> 10 件, Z=9 -> delta=+1, 受 ±1 緩衝帶維持 9 件
        {"SKU": "1001", "Site Code": "S01", "Sold Qty (P90D)": 90, "Adj. Safety Stock": 9},
        # S02: P90D=90, 10d -> 10 件, Z=7 -> delta=+3, 超出緩衝帶照常調至 10 件
        {"SKU": "1001", "Site Code": "S02", "Sold Qty (P90D)": 90, "Adj. Safety Stock": 7},
        # S03: ND 列, Z=1 -> 即使 |0-1| <= 1，ND 退場不可受緩衝帶阻擋，必須歸零
        {"SKU": "1001", "Site Code": "S03", "RP Type": "ND", "Sold Qty (P90D)": 0, "Adj. Safety Stock": 1},
    ])
    _, raw, _, warnings = t.transform_combined(
        df, mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="turnday", safety_days={"Tourist": 10, "Mix": 9, "Non Tourist": 7},
        deadband_units=1,
    )
    assert raw["Recommend Safety Stock"].tolist() == [9, 10, 0]
    assert raw["Safety Qty Change"].tolist() == [0, 3, -1]
    assert any("變動緩衝帶" in str(w) for w in warnings)


def test_max_drop_pct_caps_reduction_and_preserves_uncapped_hint():
    assert _normalize_ssr_max_drop_pct(None) is None
    assert _normalize_ssr_max_drop_pct(0) is None
    assert _normalize_ssr_max_drop_pct(60) == 0.60
    assert _normalize_ssr_max_drop_pct(0.60) == 0.60

    df = _df([
        # S01: Z=10, P90D=27 (10d -> 3 件, 減幅 70% > 60%) -> 暫調至 4 件，原公式建議為 3 件
        {"SKU": "1001", "Site Code": "S01", "Sold Qty (P90D)": 27, "Adj. Safety Stock": 10},
        # S02: Z=10, P90D=45 (10d -> 5 件, 減幅 50% <= 60%) -> 不受限，直接調至 5 件
        {"SKU": "1001", "Site Code": "S02", "Sold Qty (P90D)": 45, "Adj. Safety Stock": 10},
        # S03: P90D 0 Sales 舊品退場 (Z=10 -> 0) -> 退場 override 不受單次下調上限限制
        {"SKU": "1001", "Site Code": "S03", "Shop Stock Status": "Overstock (P90D 0 Sales)",
         "Sold Qty (P90D)": 0, "Shop Monthly Sold Qty (P90D)": 0, "Adj. Safety Stock": 10},
    ])
    _, raw, _, warnings = t.transform_combined(
        df, mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="turnday", safety_days={"Tourist": 10, "Mix": 9, "Non Tourist": 7},
        max_drop_pct=0.60,
    )
    assert raw["Recommend Safety Stock"].tolist() == [4, 5, 0]
    assert raw[_SSR_UNCAPPED_REC_COLUMN].tolist() == [3, 5, 0]
    assert "60%" in str(raw[_SSR_DROP_CAP_NOTE_COLUMN].iloc[0])
    assert "3 件" in str(raw[_SSR_DROP_CAP_NOTE_COLUMN].iloc[0])
    assert "用家決定" in str(raw[_SSR_DROP_CAP_NOTE_COLUMN].iloc[0])
    assert raw[_SSR_DROP_CAP_NOTE_COLUMN].iloc[1] == ""
    assert raw[_SSR_DROP_CAP_NOTE_COLUMN].iloc[2] == ""
    assert any("單次下調上限 60%" in str(w) for w in warnings)

    # 店舖問題 SKU：建議方法註明原公式建議件數及由用家決定，問題說明不重複同一句提醒
    issues = t._build_combined_shop_issues(raw)
    s01 = issues[issues["Site Code"] == "S01"].iloc[0]
    assert "原公式建議為 3 件" in str(s01["建議方法"])
    assert "最終數字請由用家決定" in str(s01["建議方法"])
    assert "最終數字請由用家決定" not in str(s01["問題說明"])
    assert "受單次下調上限" not in str(s01["問題說明"])


def test_guide_sheet_echoes_scenario_deadband_and_drop_cap():
    wb = Workbook()
    ws = wb.active
    _write_combined_guide_sheet(
        ws,
        {
            "scenario_label": "推廣後（回落去庫）",
            "safety_mode": "allow_both",
            "safety_basis": "turnday",
            "safety_days": {"Tourist": 8, "Mix": 7, "Non Tourist": 6},
            "deadband_units": 1,
            "max_drop_pct": 0.60,
        },
        "nature",
    )
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)
    assert "推廣後（回落去庫）" in text
    assert "變動緩衝帶（Deadband）" in text
    assert "±1 件內視為不變" in text
    assert "單次下調上限 60%" in text
    assert "5–21 日" in text


def test_ssr_resolve_scenario_status_syncs_label_when_modified():
    normal_cfg = dict(_SSR_SCENARIO_PRESETS["normal"])
    st_exact = ssr_resolve_scenario_status(normal_cfg, "normal", _SSR_SCENARIO_PRESETS)
    assert st_exact["matched_key"] == "normal"
    assert st_exact["is_modified"] is False
    assert st_exact["label"] == "平季日常（基準）"

    # 修改 Tourist 天數後，標籤必須即時轉為「自訂（由……微調）」，不可停留在舊情境
    tweaked = dict(normal_cfg, safety_days={"Tourist": 14, "Mix": 9, "Non Tourist": 7})
    st_mod = ssr_resolve_scenario_status(tweaked, "normal", _SSR_SCENARIO_PRESETS)
    assert st_mod["matched_key"] is None
    assert st_mod["is_modified"] is True
    assert "目標周轉天數" in st_mod["changed_fields"]
    assert "平季日常（基準）" in st_mod["label"]
    assert "微調" in st_mod["label"]

    # 若修改為只可增加且關閉下調上限，恰好與 cautious 相同，應自動識別為 cautious
    to_cautious = dict(normal_cfg, safety_mode="increase_only", max_drop_on=False)
    st_auto = ssr_resolve_scenario_status(to_cautious, "normal", _SSR_SCENARIO_PRESETS)
    assert st_auto["matched_key"] == "cautious"
    assert st_auto["is_modified"] is False


def test_ssr_logic_and_preview_summary():
    assert SSR_AUTO_PREVIEW_MAX_ROWS == 30_000
    info = ssr_build_logic_and_expectation(_SSR_SCENARIO_PRESETS["hot_stock"])
    assert len(info["formula_steps"]) >= 5
    assert "97.5%" in info["formula_steps"][0]
    assert "Tourist 店" in info["worked_example"]
    assert any("只會上升" in s for s in info["rule_expectation"])

    df = _df([
        # S01: P90D=90 (10d -> 10), Z=5 -> +5
        {"SKU": "1001", "Site Code": "S01", "Shop Name": "店A", "Sold Qty (P90D)": 90, "Adj. Safety Stock": 5},
        # S02: P90D=27 (10d -> 3), Z=10 -> capped at 4 (-6), capped_rows=1
        {"SKU": "1001", "Site Code": "S02", "Shop Name": "店B", "Sold Qty (P90D)": 27, "Adj. Safety Stock": 10},
        # S03: ND 退場 Z=4 -> 0 (-4), zeroed_rows=1, zeroed_qty=4
        {"SKU": "1001", "Site Code": "S03", "Shop Name": "店C", "RP Type": "ND", "Sold Qty (P90D)": 0, "Adj. Safety Stock": 4},
    ])
    _, raw, _, warns = t.transform_combined(
        df, mtd_days=15, month_total_days=30, safety_mode="allow_both",
        safety_basis="turnday", safety_days={"Tourist": 10, "Mix": 9, "Non Tourist": 7},
        deadband_units=1, max_drop_pct=0.60,
    )
    ps = ssr_summarize_preview_raw(raw, warns)
    assert ps["total_rows"] == 3
    assert ps["up_rows"] == 1 and ps["up_qty"] == 5
    assert ps["down_rows"] == 2 and ps["down_qty"] == -10
    assert ps["unchanged_rows"] == 0
    assert ps["zeroed_rows"] == 1 and ps["zeroed_qty"] == 4
    assert ps["capped_rows"] == 1
    assert ps["cur_total"] == 19 and ps["rec_total"] == 14 and ps["net_change"] == -5
    assert ps["total_shops"] == 3 and ps["affected_shops"] == 3
    assert ps["top_down_shops"][0]["site_code"] == "S02"
    assert ps["top_up_shops"][0]["site_code"] == "S01"
