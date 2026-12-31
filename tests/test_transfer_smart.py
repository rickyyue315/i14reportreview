# -*- coding: utf-8 -*-
"""智能情景調撥模式（modes/transfer_smart.py）完整單元測試。"""
from __future__ import annotations

from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from transformer import (
    SMART_SCENARIO_S1,
    SMART_SCENARIO_S2,
    SMART_SCENARIO_S3,
    SMART_SCENARIO_S4,
    SMART_TRANSFER_MODE_NAME,
    generate_excel_smart_transfer,
    parse_priority_sites,
    parse_sku_list,
    transform_smart_transfer,
)


def _make_df(rows: list[dict]) -> pd.DataFrame:
    defaults = {
        "Buyer": "101 - Alice",
        "Brand": "BRAND_A",
        "SKU": "100000000001",
        "Shop Stock Status": "Normal",
        "Item_Shop": "",
        "Adj. MCH1": "01 - SKINCARE",
        "MCH2": "0101 - SERUM",
        "Supply Source": "Warehouse",
        "Site Code": "HA01",
        "OM": "IVY",
        "Shop Nature": "Tourist",
        "RP Type": "RF",
        "Adj. Safety Stock": 5,
        "D001 Net Stock Qty (CM)": 0,
        "D001 On Order PO Qty (CM)": 0,
        "Shop Stock Qty (LLM)": 5,
        "Shop Stock Qty (LM)": 5,
        "Shop Stock Qty (CM)": 5,
        "Shop Blocked Qty (CM)": 0,
        "Shop On Order PO Qty (CM)": 0,
        "Shop Pending Receive (±7 days)": 0,
        "Sold Qty (P90D)": 9,
        "Sold Qty (M-1)": 3,
        "Sold Qty (CM - MTD)": 1,
        "Launch Date": "20240101",
    }
    records = []
    for r in rows:
        rec = {**defaults, **r}
        if not rec["Item_Shop"]:
            rec["Item_Shop"] = f"({rec['Brand']}) {rec['SKU']}-TEST ITEM{rec['Site Code']}-店{rec['Site Code']}"
        records.append(rec)
    return pd.DataFrame(records)


# ─── 情景 1：D001 有貨 — 嚴守 Safety（在途計入底線）＋ 水位拉平 ───────────────

def test_s1_respects_safety_with_in_transit_floor():
    """情景 1：在途庫存計入底線，調後 (淨庫存 + 在途) 嚴格 >= Safety，且不超過淨庫存。"""
    df = _make_df([
        # 來源 A：淨 5 + 在途 4 = 總可用 9，Safety 6，低銷（90日賣 3 -> 14日需求 1）
        # 可轉出 = min(9 - 6, 5) = 3；調後淨 2 + 在途 4 = 6 == Safety（不觸發返貨）
        {
            "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 50,
            "Shop Stock Qty (CM)": 5, "Shop Pending Receive (±7 days)": 4,
            "Adj. Safety Stock": 6, "Sold Qty (P90D)": 3,
        },
        # 接收 B：淨 0，Safety 6，高銷（90日賣 90 -> 日均 1.0）
        {
            "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 50,
            "Shop Stock Qty (CM)": 0, "Shop Pending Receive (±7 days)": 0,
            "Adj. Safety Stock": 6, "Sold Qty (P90D)": 90,
        },
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="auto", d001_threshold=0)
    st = bundle["stats"]
    assert st["s1_skus"] == 1
    assert st["s1_safety_violations"] == 0
    same_df = bundle["plan_same_om_df"]
    assert len(same_df) == 1
    row = same_df.iloc[0]
    assert row["套用情景"] == SMART_SCENARIO_S1
    assert int(row["轉貨數量 (件)"]) == 3
    assert int(row["轉出店淨庫存 (調後)"]) == 2
    assert int(row["轉出店總可用庫存 (調後)"]) == 6
    assert int(row["轉出店總可用庫存 (調後)"]) >= int(row["轉出店 Safety Stock (現時)"])


def test_s1_never_dips_below_safety_even_with_post_processing():
    """情景 1：即使轉後剩 1 件，後處理也不可因 +1 而令總可用庫存低於 Safety。"""
    df = _make_df([
        # 淨 6，Safety 4 -> 最多轉 2（調後剩 4 >= 4）；不可 +1 轉 3！
        {
            "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 100,
            "Shop Stock Qty (CM)": 6, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 2,
        },
        # 淨 3，Safety 2 -> 最多轉 1（調後剩 2 >= 2）；不可 +1 轉 2！
        {
            "Site Code": "HA03", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 100,
            "Shop Stock Qty (CM)": 3, "Adj. Safety Stock": 2, "Sold Qty (P90D)": 0,
        },
        # 接收：緊急 0 貨高銷
        {
            "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 100,
            "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 180,
        },
    ])
    bundle, _ = transform_smart_transfer(df, avoid_single_piece=True, avoid_one_remainder=True)
    assert bundle["stats"]["s1_safety_violations"] == 0
    cross = bundle["plan_cross_om_df"]
    for _, r in cross.iterrows():
        if r["轉出店 RP Type"] == "RF":
            assert int(r["轉出店總可用庫存 (調後)"]) >= int(r["轉出店 Safety Stock (現時)"])
    # 90 日真零銷 RF 店 HA03 應進入待跟進清單提醒轉 ND
    fup = bundle["followup_df"]
    assert not fup.empty
    assert "HA03" in set(fup["Site Code"])


def test_s1_water_filling_balanced_allocation():
    """情景 1／2 水位拉平平均分配：兩間同等緊急缺貨店各收 5 件，而非 10 + 0。"""
    df = _make_df([
        # 來源：淨 15，Safety 5 -> 可轉出 10 件
        {
            "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 30,
            "Shop Stock Qty (CM)": 15, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 3,
        },
        # 接收 1 與 2：同等銷量 90、皆 0 庫存、皆需求 14 件
        {
            "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 30,
            "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 14, "Sold Qty (P90D)": 90,
        },
        {
            "Site Code": "HA03", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 30,
            "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 14, "Sold Qty (P90D)": 90,
        },
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s1")
    same = bundle["plan_same_om_df"].set_index("接收 Site Code")["轉貨數量 (件)"].to_dict()
    assert same == {"HA02": 5, "HA03": 5}


# ─── 情景 2：D001 無貨 — 破 Safety 均衡調撥（預設低銷留 2 件）────────────────

def test_s2_breaks_safety_and_keeps_default_2_pieces():
    """情景 2：D001 無貨時可跌破 Safety Stock，但有銷量低銷店預設保留 2 件。"""
    df = _make_df([
        # 低銷店：淨 10，Safety 8（若情景 1 只能轉 2；情景 2 破 Safety 但留 2 件 -> 最多轉 8 件！）
        {
            "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "D001 On Order PO Qty (CM)": 20,
            "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 9,
        },
        # 高銷 0 貨店（同 OM）
        {
            "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "D001 On Order PO Qty (CM)": 20,
            "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 90,
        },
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="auto", oos_strategy="balance", d001_threshold=0)
    st = bundle["stats"]
    assert st["s2_skus"] == 1
    same = bundle["plan_same_om_df"]
    assert len(same) == 1
    row = same.iloc[0]
    assert row["套用情景"] == SMART_SCENARIO_S2
    assert int(row["轉貨數量 (件)"]) == 8  # 10 - 2 = 8，成功突破 Safety=8！
    assert int(row["轉出店淨庫存 (調後)"]) == 2  # 嚴守預設 2 件陳列保底
    # D001 無貨但有在途 PO 應在待跟進清單提示
    assert any(bundle["followup_df"]["提醒類別"] == "D001無貨但有在途PO")


# ─── 情景 3：D001 無貨 — 集中銷售（預設標準集中）──────────────────────────────

def test_s3_standard_concentration_zero_all_out_and_low_sales_trimmed():
    """情景 3 標準集中：無銷全數轉出、極低銷全出、一般低銷按 Safety×50% 與 7 日銷量較小值保留，集中予高銷店。"""
    df = _make_df([
        # 零銷 RF（非新品）-> 全出 5 件
        {
            "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 5,
            "Adj. Safety Stock": 6, "Sold Qty (P90D)": 0,
        },
        # 極低銷 RF（銷量 2 <= 2）-> 全出 4 件
        {
            "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 4,
            "Adj. Safety Stock": 6, "Sold Qty (P90D)": 2,
        },
        # 一般低銷 RF（銷量 9 -> 7日需求 1，Safety 6 -> 50% 為 3，取較小 1）-> 保留 1 件，轉出 6 件
        {
            "Site Code": "HA03", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 7,
            "Adj. Safety Stock": 6, "Sold Qty (P90D)": 9,
        },
        # 高銷店 1（接收主力）
        {
            "Site Code": "HB01", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 2,
            "Adj. Safety Stock": 12, "Sold Qty (P90D)": 180,
        },
        # 高銷店 2（接收主力）
        {
            "Site Code": "HB02", "OM": "IVY", "RP Type": "RF",
            "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 1,
            "Adj. Safety Stock": 10, "Sold Qty (P90D)": 120,
        },
    ])
    bundle, _ = transform_smart_transfer(
        df,
        run_mode="auto",
        oos_strategy="concentrate",
        s3_intensity="standard",
        s3_receiver_mode=2,
        avoid_one_remainder=False,
    )
    st = bundle["stats"]
    assert st["s3_skus"] == 1
    same = bundle["plan_same_om_df"]
    out_by_site = same.groupby("轉出 Site Code")["轉貨數量 (件)"].sum().to_dict()
    assert out_by_site["HA01"] == 5  # 零銷全清
    assert out_by_site["HA02"] == 4  # 極低銷全清
    assert out_by_site["HA03"] == 6  # 一般低銷保留 1 件，轉出 6 件
    assert set(same["接收 Site Code"].unique()) == {"HB01", "HB02"}


# ─── D001 自訂門檻與同檔多情景自動分流 ────────────────────────────────────────

def test_d001_custom_threshold_and_auto_routing():
    """同一檔案內 SKU1 (D001=15) 與 SKU2 (D001=5)：門檻 0 時兩者皆 S1；門檻 10 時 SKU2 自動切為 S2。"""
    df = _make_df([
        {"SKU": "100000000001", "Site Code": "HA01", "D001 Net Stock Qty (CM)": 15, "Shop Stock Qty (CM)": 12, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 3},
        {"SKU": "100000000001", "Site Code": "HA02", "D001 Net Stock Qty (CM)": 15, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 90},
        {"SKU": "100000000002", "Site Code": "HA01", "D001 Net Stock Qty (CM)": 5, "Shop Stock Qty (CM)": 12, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 3},
        {"SKU": "100000000002", "Site Code": "HA02", "D001 Net Stock Qty (CM)": 5, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 90},
    ])
    b0, _ = transform_smart_transfer(df, run_mode="auto", d001_threshold=0)
    assert b0["stats"]["s1_skus"] == 2
    assert b0["stats"]["s2_skus"] == 0

    b10, _ = transform_smart_transfer(df, run_mode="auto", oos_strategy="balance", d001_threshold=10)
    assert b10["stats"]["s1_skus"] == 1
    assert b10["stats"]["s2_skus"] == 1
    sku_map = dict(zip(b10["sku_compare_df"]["SKU"], b10["sku_compare_df"]["套用情景"]))
    assert sku_map["100000000001"] == SMART_SCENARIO_S1
    assert sku_map["100000000002"] == SMART_SCENARIO_S2


# ─── 同 OM vs 跨 OM（同 OM 優先）雙軌同時計算 ────────────────────────────────

def test_dual_track_same_om_first_exact_additivity():
    """跨 OM 版 Phase 1 必與純同 OM 版完全一致，Phase 2 只補足同 OM 缺口。"""
    df = _make_df([
        # OM=IVY 有過剩 10 件（ND 全出）
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        # OM=IVY 需求店：只缺 4 件（均衡 14 日 -> 4）
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 25},
        # OM=EVA 缺貨店：缺 6 件（同 OM 無來源，只能靠跨 OM Phase 2 救）
        {"Site Code": "HB01", "OM": "EVA", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 38},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s1", avoid_one_remainder=False)
    same = bundle["plan_same_om_df"]
    cross = bundle["plan_cross_om_df"]
    delta = bundle["plan_cross_delta_df"]

    # Phase 1 先滿足同 OM（IVY HA01 -> HA02 4 件）
    assert len(same) == 1
    assert same.iloc[0]["接收 Site Code"] == "HA02"
    assert int(same.iloc[0]["轉貨數量 (件)"]) == 4

    # 跨 OM 版 Phase 1 必須與純同 OM 版完全一致
    cross_p1 = cross[cross["調撥階段"] == "同OM優先"].reset_index(drop=True)
    pd.testing.assert_frame_equal(same[["轉出 Site Code", "接收 Site Code", "轉貨數量 (件)"]],
                                  cross_p1[["轉出 Site Code", "接收 Site Code", "轉貨數量 (件)"]])

    # Phase 2 用剩餘 6 件跨 OM 補足 EVA HB01
    assert len(delta) == 1
    assert delta.iloc[0]["轉出 Site Code"] == "HA01"
    assert delta.iloc[0]["接收 Site Code"] == "HB01"
    assert int(delta.iloc[0]["轉貨數量 (件)"]) == 6

    st = bundle["stats"]
    assert st["same_om_qty"] + st["cross_delta_qty"] == st["cross_om_qty"]
    assert st["same_om_qty"] == 4
    assert st["cross_delta_qty"] == 6
    assert st["cross_om_qty"] == 10


# ─── 澳門 HD / Windy 不去香港硬性限制 ─────────────────────────────────────────

def test_hd_and_windy_blocked_from_transferring_to_hk():
    """澳門 HD 店舖與 Windy 來源不可調往香港（HA／HB／HC），但可在 Windy 內部互調。"""
    df = _make_df([
        # 澳門 HD02（Windy）有 20 件 ND 過剩
        {"Site Code": "HD02", "OM": "Windy", "RP Type": "ND", "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        # 澳門 HD03（Windy）缺 5 件（同 OM 應獲補 5 件）
        {"Site Code": "HD03", "OM": "Windy", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        # 香港 HA02（IVY）缺 15 件（絕對不可收到 HD02 的剩餘 15 件！）
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 15, "Sold Qty (P90D)": 90},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s2", avoid_one_remainder=False)
    cross = bundle["plan_cross_om_df"]
    delta = bundle["plan_cross_delta_df"]
    assert len(cross) == 1
    assert cross.iloc[0]["轉出 Site Code"] == "HD02"
    assert cross.iloc[0]["接收 Site Code"] == "HD03"
    assert delta.empty  # 跨往香港完全被攔截！


def test_allow_macau_to_hk_option_and_sku_whitelist():
    """選用「允許澳門調貨至香港」：預設阻擋；開啟後可放行全部或指定 SKU（其餘 SKU 仍阻擋）。"""
    assert parse_sku_list("110940603001, 110940604002\n110940605003") == {
        "110940603001", "110940604002", "110940605003",
    }

    df = _make_df([
        # SKU 1：澳門 HD02（Windy）ND 20 件；澳門 HD03 缺 5；香港 HA02 缺 15
        {"SKU": "110940603001", "Site Code": "HD02", "OM": "Windy", "RP Type": "ND", "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "110940603001", "Site Code": "HD03", "OM": "Windy", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"SKU": "110940603001", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 15, "Sold Qty (P90D)": 90},
        # SKU 2：相同結構，用作未被列入名單的對照
        {"SKU": "110940604002", "Site Code": "HD02", "OM": "Windy", "RP Type": "ND", "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "110940604002", "Site Code": "HD03", "OM": "Windy", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"SKU": "110940604002", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 15, "Sold Qty (P90D)": 90},
    ])

    # 預設關閉：即使提供 SKU 名單亦不放行
    b_default, _ = transform_smart_transfer(
        df, run_mode="s2", avoid_one_remainder=False, macau_to_hk_skus="110940603001",
    )
    assert b_default["stats"]["allow_macau_to_hk"] is False
    assert b_default["plan_cross_delta_df"].empty

    # 開啟但只限 SKU 1：SKU 1 可由 HD02 調往香港 HA02，SKU 2 仍被攔截
    b_white, warns = transform_smart_transfer(
        df, run_mode="s2", avoid_one_remainder=False,
        allow_macau_to_hk=True, macau_to_hk_skus="110940603001",
    )
    assert b_white["stats"]["allow_macau_to_hk"] is True
    assert b_white["stats"]["macau_to_hk_skus"] == ["110940603001"]
    assert int(b_white["stats"]["macau_to_hk_qty"]) == 15
    assert int(b_white["stats"]["macau_to_hk_lines"]) == 1
    assert int(b_white["stats"]["macau_source_qty"]) > 0
    assert int(b_default["stats"]["macau_to_hk_qty"]) == 0
    delta = b_white["plan_cross_delta_df"]
    assert set(delta["SKU"]) == {"110940603001"}
    hk_rows = delta[(delta["轉出 Site Code"] == "HD02") & (delta["接收 Site Code"] == "HA02")]
    assert len(hk_rows) == 1
    assert int(hk_rows.iloc[0]["轉貨數量 (件)"]) > 0
    # 同 OM 的澳門內部調撥（HD02→HD03）仍保留
    same = b_white["plan_same_om_df"]
    assert int(same[same["SKU"] == "110940603001"]["轉貨數量 (件)"].sum()) >= 5
    assert not warns or all("指定 SKU" not in w for w in warns)
    # Excel 說明頁反映選項
    buf = generate_excel_smart_transfer(b_white)
    wb = openpyxl.load_workbook(buf)
    guide_text = "\n".join(
        str(c.value) for row in wb["說明"].iter_rows() for c in row if c.value is not None
    )
    assert "允許澳門調貨至香港" in guide_text
    assert "110940603001" in guide_text

    # 開啟且不填名單：全部 SKU 均可澳門→香港
    b_all, _ = transform_smart_transfer(
        df, run_mode="s2", avoid_one_remainder=False, allow_macau_to_hk=True,
    )
    delta_all = b_all["plan_cross_delta_df"]
    assert set(delta_all["SKU"]) == {"110940603001", "110940604002"}
    assert ((delta_all["轉出 Site Code"] == "HD02") & (delta_all["接收 Site Code"] == "HA02")).any()
    # 指定不存在的 SKU 名單：不放行並提示
    b_missing, warns_missing = transform_smart_transfer(
        df, run_mode="s2", allow_macau_to_hk=True, macau_to_hk_skus="NON-EXISTENT",
    )
    assert b_missing["plan_cross_delta_df"].empty
    assert any("NON-EXISTENT" in w for w in warns_missing)


# ─── 共用守衛：Shop Blocked 扣減、重複停止、關注優先店、近月口徑 ─────────────

def test_blocked_qty_deducted_and_duplicate_raises():
    """Shop Blocked Qty (CM) 先扣減；Site Code × SKU 重複即拋出 ValueError。"""
    df = _make_df([
        # 帳面 10 件但 Blocked 8 件 -> 真實可用僅 2 件（ND 全出只能轉 2 件）
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "Shop Stock Qty (CM)": 10, "Shop Blocked Qty (CM)": 8, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 90},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s2")
    assert bundle["stats"]["same_om_qty"] == 2

    df_dup = pd.concat([df, df.iloc[[0]]], ignore_index=True)
    with pytest.raises(ValueError, match="重複列"):
        transform_smart_transfer(df_dup)


def test_priority_sites_protected_from_source_and_boosted_as_receiver():
    """關注優先店舖不作轉出，且在供不應求時優先獲滿額分配。"""
    assert parse_priority_sites("ha01, HB02\nhc03") == {"HA01", "HB02", "HC03"}
    df = _make_df([
        # HA01 本屬低銷多貨，但列入關注優先店 -> 不可轉出
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 15, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 3},
        # HA04 正常來源（ND 6 件）
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 6, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        # HA02 關注優先接收店（缺 6 件，銷量低於 HA03 但因關注應先拿滿）
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 45},
        # HA03 一般接收店
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 90},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s2", priority_sites="HA01, HA02")
    same = bundle["plan_same_om_df"]
    assert "HA01" not in set(same["轉出 Site Code"])
    assert same.set_index("接收 Site Code")["轉貨數量 (件)"].to_dict().get("HA02", 0) == 6


def test_recent_sales_basis_and_excel_export_9_sheets():
    """切換近月銷量口徑並驗證 Excel 匯出含完整 9 張工作表。"""
    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "Shop Stock Qty (CM)": 8, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0, "Sold Qty (M-1)": 0, "Sold Qty (CM - MTD)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 10, "Sold Qty (M-1)": 20, "Sold Qty (CM - MTD)": 10},
        {"Site Code": "HB01", "OM": "EVA", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 10, "Sold Qty (M-1)": 20, "Sold Qty (CM - MTD)": 10},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s2", sales_basis="recent", ref_date="2026-12-15")
    assert bundle["stats"]["sales_basis"] == "recent"
    assert bundle["stats"]["sales_days"] == 45  # 11月 30 日 + 12月 15 日

    buf = generate_excel_smart_transfer(bundle)
    wb = openpyxl.load_workbook(buf)
    expected_sheets = [
        "說明",
        "方案對比摘要",
        "SKU 情景與對比總表",
        "轉貨單（同OM版）",
        "轉貨單（跨OM版-同OM優先）",
        "跨OM增量明細",
        "店舖彙總",
        "MCH1 分類彙總",
        "待跟進清單",
    ]
    assert wb.sheetnames == expected_sheets
    assert wb.properties.title == SMART_TRANSFER_MODE_NAME


def test_smoke_on_real_i14_sample_excel():
    """使用倉庫現有真實 I14 樣本檔跑通全流程與 Excel 匯出。"""
    sample = Path(__file__).resolve().parents[1] / "By SKUxShop_110940603001_Blocked SKU_24Nov2026.xlsx"
    if not sample.exists():
        pytest.skip("真實樣本檔不存在")
    df_real = pd.read_excel(sample, sheet_name="Export")
    bundle, warnings = transform_smart_transfer(df_real, run_mode="auto", oos_strategy="balance")
    assert bundle["stats"]["total_skus"] >= 1
    assert bundle["stats"]["s1_safety_violations"] == 0
    buf = generate_excel_smart_transfer(bundle)
    assert len(buf.getvalue()) > 1000


def test_smart_transfer_guide_assets_tables_and_excel_embedded_images():
    """驗證 3 張教學圖檔存在、教學表齊全，且匯出 Excel 的「說明」頁實際嵌入 3 張圖解。"""
    from transformer import (
        SMART_GUIDE_IMG_AI,
        SMART_GUIDE_IMG_EXAMPLES,
        SMART_GUIDE_IMG_OVERVIEW,
        SMART_GUIDE_IMG_WATERFILL,
        get_smart_examples_df,
        get_smart_formula_df,
        get_smart_params_guide_df,
    )

    for img_path in (
        SMART_GUIDE_IMG_OVERVIEW,
        SMART_GUIDE_IMG_WATERFILL,
        SMART_GUIDE_IMG_EXAMPLES,
        SMART_GUIDE_IMG_AI,
    ):
        assert img_path.exists()
        assert img_path.stat().st_size > 10_000

    assert len(get_smart_formula_df()) >= 8
    assert len(get_smart_examples_df()) == 5
    assert len(get_smart_params_guide_df()) >= 5

    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "Shop Stock Qty (CM)": 6, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 90},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s2")
    buf = generate_excel_smart_transfer(bundle)
    wb = openpyxl.load_workbook(buf)
    assert len(wb["說明"]._images) == 4


# ─── OpenRouter AI Decision Model（脫敏、自動英文化、信心閘門、免費失效備援）──

def test_openrouter_deidentification_strips_all_sensitive_fields():
    """嚴格驗證送往 OpenRouter 的 state 不含任何 SKU／品牌／商品名稱／店舖／OM／金額。"""
    import json
    from transformer import (
        DEIDENTIFIED_ALLOWED_KEYS,
        build_deidentified_sku_state,
        build_english_decision_questions,
    )

    state = build_deidentified_sku_state(
        item_index=7,
        item_status="Discontinued",
        mch1="06 - HEALTH & FITNESS",
        d001_net=0,
        d001_po=0,
        rf_rows=[
            {"site": "HA15", "om_key": "IVY", "net_stock": 10, "total_avail": 10, "sales": 90.0, "daily_sales": 1.0, "is_new": False},
            {"site": "HB29", "om_key": "QUEENIE", "net_stock": 0, "total_avail": 0, "sales": 45.0, "daily_sales": 0.5, "is_new": False},
        ],
        nd_rows=[
            {"site": "HA20", "om_key": "QUEENIE", "net_stock": 5, "total_avail": 5, "sales": 0.0, "daily_sales": 0.0, "is_new": False},
        ],
        m2_total=60.0,
        m1_total=30.0,
        mtd_total=10.0,
    )
    assert set(state.keys()) <= DEIDENTIFIED_ALLOWED_KEYS
    dumped = json.dumps(state)
    for secret in ("HA15", "HB29", "HA20", "IVY", "QUEENIE", "110940603001", "Alice", "BRAND_A"):
        assert secret not in dumped
    assert state["item_ref"] == "ITEM_0007"
    assert state["item_status"] == "discontinued_or_clearance"
    assert state["category_bucket"] == "health_and_fitness"
    assert state["sales_trend_3m"] == "declining"

    qs = build_english_decision_questions()
    assert set(qs.keys()) == {"oos_strategy", "concentrate_intensity", "recommend_cross_om"}
    assert qs["oos_strategy"]["type"] == "choice"
    assert qs["recommend_cross_om"]["type"] == "noul"


def test_openrouter_ai_high_and_low_confidence_routing_and_s1_skipped():
    """高信心採納 AI 情景切換、低信心保留預設待覆核，且 D001 有貨 SKU 不浪費 AI 呼叫。"""
    df = _make_df([
        # SKU 1：D001=50（有貨）-> 走情景 1，絕不呼叫 AI
        {"SKU": "100000000001", "Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 50, "Shop Stock Qty (CM)": 15, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 3},
        {"SKU": "100000000001", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 50, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 90},
        # SKU 2：D001=0（高信心 AI 判定 concentrate -> 切為情景 3）
        {"SKU": "100000000002", "Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 8, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 0},
        {"SKU": "100000000002", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 1, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 120},
        # SKU 3：D001=0（低信心 0.55 < 0.70 -> 維持預設 balance 情景 2，標註待覆核）
        {"SKU": "100000000003", "Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 9},
        {"SKU": "100000000003", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 90},
    ])

    called_states = []

    def _fake_openrouter(*, api_key, model, state, questions, deny_data_collection, timeout_sec):
        called_states.append(state)
        # SKU 2 有 zero_sales_stores_with_stock == 1 -> 高信心選 concentrate
        if state["zero_sales_stores_with_stock"] > 0:
            return {
                "model": model,
                "usage": {"prompt_tokens": 410},
                "answers": {
                    "oos_strategy": {"type": "choice", "choice": "concentrate", "confidence": 0.91},
                    "concentrate_intensity": {"type": "choice", "choice": "standard", "confidence": 0.85},
                    "recommend_cross_om": {"type": "noul", "noul": 0.82, "confidence": 0.82},
                },
            }
        # SKU 3 低信心 -> 不應覆寫預設 balance
        return {
            "model": model,
            "usage": {"prompt_tokens": 400},
            "answers": {
                "oos_strategy": {"type": "choice", "choice": "concentrate", "confidence": 0.55},
                "concentrate_intensity": {"type": "choice", "choice": "standard", "confidence": 0.60},
                "recommend_cross_om": {"type": "noul", "noul": 0.30, "confidence": 0.70},
            },
        }

    bundle, _ = transform_smart_transfer(
        df,
        run_mode="auto",
        oos_strategy="balance",
        ai_enabled=True,
        ai_model="typesafe/jev-1.16",
        ai_confidence_threshold=0.70,
        ai_api_key="sk-or-test-key",
        ai_request_fn=_fake_openrouter,
    )
    assert len(called_states) == 2  # SKU 1（D001 有貨）完全不呼叫 AI！
    ai_st = bundle["stats"]["ai"]
    assert ai_st["evaluated_skus"] == 2
    assert ai_st["applied_skus"] == 1
    assert ai_st["low_confidence_skus"] == 1

    sku_df = bundle["sku_compare_df"].set_index("SKU")
    assert sku_df.loc["100000000001", "套用情景"] == SMART_SCENARIO_S1
    assert sku_df.loc["100000000001", "決策來源"] == "本機規則"
    assert sku_df.loc["100000000002", "套用情景"] == SMART_SCENARIO_S3
    assert "AI高信心採納" in sku_df.loc["100000000002", "決策來源"]
    assert sku_df.loc["100000000003", "套用情景"] == SMART_SCENARIO_S2
    assert "AI低信心待覆核" in sku_df.loc["100000000003", "決策來源"]


def test_openrouter_free_model_auto_fallback_to_gemini_decision_2():
    """免費模型 perplexity/pplx-decider-v1.3:free 遇 429 失效時，自動改用 google/gemini-decision-2。"""
    import urllib.error
    from transformer import DECISION_MODEL_FALLBACK, DECISION_MODEL_FREE_DEFAULT

    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 8, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 1, "Adj. Safety Stock": 10, "Sold Qty (P90D)": 120},
    ])
    tried_models = []

    def _fake_with_429(*, api_key, model, state, questions, deny_data_collection, timeout_sec):
        tried_models.append(model)
        if model == DECISION_MODEL_FREE_DEFAULT:
            raise urllib.error.HTTPError(
                url="https://openrouter.ai/api/alpha/decisions",
                code=429,
                msg="Rate limit exceeded",
                hdrs=None,
                fp=None,
            )
        return {
            "model": model,
            "usage": {"prompt_tokens": 420},
            "answers": {
                "oos_strategy": {"type": "choice", "choice": "concentrate", "confidence": 0.88},
                "concentrate_intensity": {"type": "choice", "choice": "standard", "confidence": 0.80},
                "recommend_cross_om": {"type": "noul", "noul": 0.75, "confidence": 0.75},
            },
        }

    bundle, warns = transform_smart_transfer(
        df,
        run_mode="auto",
        oos_strategy="balance",
        ai_enabled=True,
        ai_model=DECISION_MODEL_FREE_DEFAULT,
        ai_fallback_model=DECISION_MODEL_FALLBACK,
        ai_api_key="sk-or-test-key",
        ai_request_fn=_fake_with_429,
    )
    assert tried_models == [DECISION_MODEL_FREE_DEFAULT, DECISION_MODEL_FALLBACK]
    ai_st = bundle["stats"]["ai"]
    assert ai_st["fallback_triggered"] is True
    assert ai_st["models_used"].get(DECISION_MODEL_FALLBACK) == 1
    assert any("自動切換備援模型" in w for w in warns)
    assert bundle["sku_compare_df"].iloc[0]["套用情景"] == SMART_SCENARIO_S3


def test_openrouter_missing_api_key_gracefully_falls_back_to_rules(monkeypatch):
    """未設 API Key 時不中斷，發提示並無縫退回本機預設規則。"""
    monkeypatch.delenv("OPENROUTER_API_KEY", raising=False)
    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 8, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 6, "Sold Qty (P90D)": 90},
    ])
    bundle, warns = transform_smart_transfer(
        df,
        run_mode="auto",
        oos_strategy="balance",
        ai_enabled=True,
        ai_api_key="",
    )
    assert bundle["stats"]["same_om_qty"] > 0
    assert any("OPENROUTER_API_KEY" in w for w in warns)


def test_post_process_strategy_a_respects_receiver_needed_qty():
    """後處理策略 A（勻 1 件）須確認目標店仍有未滿足需求（needed_qty >= 1），不可令接收店超收。"""
    from modes.transfer_smart import _post_process_phase_lines

    src = {"site": "HA01", "site_key": "HA01", "net_stock": 10, "transferred_out": 4,
           "transferable_qty": 6, "total_avail": 10, "safety": 2, "safety_floor_strict": True}
    dst_full = {"site": "HA02", "site_key": "HA02", "sales": 30.0, "received_in": 1,
                "needed_qty": 0, "is_priority_site": False}
    dst_big = {"site": "HA03", "site_key": "HA03", "sales": 90.0, "received_in": 3,
               "needed_qty": 0, "is_priority_site": False}

    lines = [
        {"_src": src, "_dst": dst_full, "qty": 1},
        {"_src": src, "_dst": dst_big, "qty": 3},
    ]
    out = _post_process_phase_lines(lines, avoid_single_piece=True, avoid_one_remainder=False)
    by_dst = {ln["_dst"]["site"]: ln["qty"] for ln in out}
    # dst_full 已達需求上限（needed_qty == 0），不可被策略 A 強行加至 2 件
    assert by_dst == {"HA02": 1, "HA03": 3}
    assert dst_full["received_in"] == 1
    assert dst_full["needed_qty"] == 0

    # 當 dst_need 仍有需求（needed_qty >= 1）時，策略 A 應正常從 qty>=3 行勻 1 件湊成 2 件
    dst_need = {"site": "HA04", "site_key": "HA04", "sales": 30.0, "received_in": 1,
                "needed_qty": 2, "is_priority_site": False}
    dst_donor = {"site": "HA05", "site_key": "HA05", "sales": 90.0, "received_in": 3,
                 "needed_qty": 0, "is_priority_site": False}
    lines2 = [
        {"_src": src, "_dst": dst_need, "qty": 1},
        {"_src": src, "_dst": dst_donor, "qty": 3},
    ]
    out2 = _post_process_phase_lines(lines2, avoid_single_piece=True, avoid_one_remainder=False)
    by_dst2 = {ln["_dst"]["site"]: ln["qty"] for ln in out2}
    assert by_dst2 == {"HA04": 2, "HA05": 2}
    assert dst_need["received_in"] == 2
    assert dst_need["needed_qty"] == 1
    assert dst_donor["received_in"] == 2
    assert dst_donor["needed_qty"] == 1


# ─── 情景 4：D001 無貨 — 均分件數（不看銷量，達上限不接收）────────────────────

def test_s4_high_sales_over_cap_does_not_receive():
    """情景 4：即使高銷量店舖周轉天數極低，只要總可用庫存 >= 上限(10件)一律不接收；低於10件才補齊至目標件數。"""
    df = _make_df([
        # 高存貨 RF 店：30 件（低銷）→ 目標 10 件，可轉出 20 件（調後留 10 件）
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 30, "Adj. Safety Stock": 15, "Sold Qty (P90D)": 20},
        # 高銷量店但已有 12 件（>= 10 件）：Turnday 極低（3天），在情景 4 下絕對不能接收調貨
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 12, "Adj. Safety Stock": 60, "Sold Qty (P90D)": 360},
        # 剛好 10 件的高銷店：亦不可接收、不可轉出
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 30, "Sold Qty (P90D)": 200},
        # 0 貨缺貨店：應補滿至 10 件
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 40},
        # 低貨店（4 件）：應補 6 件至 10 件
        {"Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 4, "Adj. Safety Stock": 8, "Sold Qty (P90D)": 30},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="auto", oos_strategy="equal_qty", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    assert bundle["stats"]["s4_skus"] == 1
    assert (plan["套用情景"] == SMART_SCENARIO_S4).all()
    # 已有 >= 10 件的高銷店（HA02、HA03）絕對不在接收名單
    receivers = set(plan["接收 Site Code"])
    assert "HA02" not in receivers
    assert "HA03" not in receivers
    # HA04 (0->10) 應收 10 件、HA05 (4->10) 應收 6 件
    recv_qty = plan.groupby("接收 Site Code")["轉貨數量 (件)"].sum().to_dict()
    assert recv_qty == {"HA04": 10, "HA05": 6}
    # 來源 HA01 調後不跌破 10 件
    assert int(plan.loc[plan["轉出 Site Code"] == "HA01", "轉出店總可用庫存 (調後)"].min()) >= 10


def test_s4_dynamic_target_when_pool_below_cap():
    """情景 4：當全線總貨量不足以讓每間店達 10 件時，目標動態降為全線店均件數，避免少數店吃滿而其他店仍 0 貨。"""
    df = _make_df([
        # 4 間有銷 RF 店，總存貨 = 12 + 0 + 0 + 0 = 12 件 → 均分目標 = min(10, floor(12/4)) = 3 件
        # 注意 HA01 不可為最高銷量店（免觸發最高銷量保護）
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 12, "Sold Qty (P90D)": 10},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 90},
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 50},
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 20},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s4", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    recv_qty = plan.groupby("接收 Site Code")["轉貨數量 (件)"].sum().to_dict()
    assert recv_qty == {"HA02": 3, "HA03": 3, "HA04": 3}
    # 來源 HA01 轉出 9 件，調後保留 3 件
    assert int(plan["轉貨數量 (件)"].sum()) == 9
    assert int(plan["轉出店總可用庫存 (調後)"].min()) == 3


def test_s4_zero_sales_unopened_and_nd_rules():
    """情景 4：0 銷量 RF 不接收（<=10 件不抽，>10 件只轉超出部分）；未開業新店不參與；ND 全出不進。"""
    df = _make_df([
        # ND 店（6 件）：維持正常限制，全數轉出、永不接收
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 6, "Sold Qty (P90D)": 20},
        # 0 銷量 RF 店（6 件 <= 10 件）：不接收也不抽貨
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 6, "Sold Qty (P90D)": 0},
        # 0 銷量 RF 店（14 件 > 10 件）：不接收，只轉出超出 10 件的 4 件（保留 10 件）
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 14, "Sold Qty (P90D)": 0},
        # 未開業新店（12 件，Shop not yet opened）：不轉出亦不接收
        {"Site Code": "HA48", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 12, "Sold Qty (P90D)": 0, "Shop Stock Status": "Shop not yet opened"},
        # 接收店（0 貨有銷量）
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 50},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s4", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    src_qty = plan.groupby("轉出 Site Code")["轉貨數量 (件)"].sum().to_dict()
    assert src_qty.get("HA01") == 6     # ND 全出 6 件
    assert src_qty.get("HA03") == 4     # 0 銷量 RF 14 件只轉出 4 件（留 10 件）
    assert "HA02" not in src_qty        # 0 銷量 RF 6 件不抽貨
    assert "HA48" not in src_qty        # 未開業新店不轉出
    assert "HA48" not in set(plan["接收 Site Code"])
    assert "HA02" not in set(plan["接收 Site Code"])
    assert "HA01" not in set(plan["接收 Site Code"])
    assert plan.groupby("接收 Site Code")["轉貨數量 (件)"].sum().to_dict() == {"HA04": 10}


def test_s4_auto_routes_d001_in_stock_to_s1_and_oos_to_s4():
    """全自動分流 + oos_strategy='equal_qty'：D001 有貨走情景 1，D001 無貨走情景 4，且 Excel 說明頁含情景 4 參數。"""
    df = _make_df([
        # SKU 1：D001 有貨 -> 情景 1
        {"SKU": "100000000001", "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
         "D001 Net Stock Qty (CM)": 50, "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 5},
        {"SKU": "100000000001", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
         "D001 Net Stock Qty (CM)": 50, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 90},
        # SKU 2：D001 無貨 -> 情景 4
        {"SKU": "100000000002", "Site Code": "HA01", "OM": "IVY", "RP Type": "RF",
         "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 5},
        {"SKU": "100000000002", "Site Code": "HA02", "OM": "IVY", "RP Type": "RF",
         "D001 Net Stock Qty (CM)": 0, "Shop Stock Qty (CM)": 2, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 90},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="auto", oos_strategy="equal_qty", s4_max_qty=8)
    assert bundle["stats"]["s1_skus"] == 1
    assert bundle["stats"]["s4_skus"] == 1
    assert bundle["stats"]["s4_max_qty"] == 8

    buf = generate_excel_smart_transfer(bundle)
    wb = openpyxl.load_workbook(buf)
    assert "說明" in wb.sheetnames
    guide_text = "\n".join(
        str(c.value or "") for row in wb["說明"].iter_rows() for c in row
    )
    assert "情景 4 均分件數上限" in guide_text
    assert "8 件" in guide_text


def test_s4_donor_priority_by_turnday_not_stock_qty():
    """情景 4：同層級轉出店應由高 Turnday（慢轉）優先出貨，而非單純最多貨（可能最好賣）的店舖先出。"""
    df = _make_df([
        # HA01：存貨較多（30件），但銷量高（P90D=90，日均1件）→ Turnday = 30 日
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 30, "Sold Qty (P90D)": 90},
        # HA02：存貨較少（20件），但銷量低（P90D=9，日均0.1件）→ Turnday = 200 日（應先出貨）
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 20, "Sold Qty (P90D)": 9},
        # 最高銷量保護店（避免 HA01 觸發最高銷量保護，確保兩間皆在來源池內比較排序）
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 10, "Sold Qty (P90D)": 180},
        # 唯一接收店（0 貨），需要 10 件（目標上限 10 件）
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 30},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s4", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    assert list(plan["轉出 Site Code"]) == ["HA02"]
    assert list(plan["接收 Site Code"]) == ["HA04"]
    assert int(plan["轉貨數量 (件)"].iloc[0]) == 10


def test_s4_round_robin_max_2_dests_per_turn():
    """情景 4：同層級轉出店每輪最多出貨給 2 間接收店便輪到下一間出貨，不應單店連續包辦所有接收店。"""
    df = _make_df([
        # HA01：高 Turnday（25件，P90D=9 → Turnday=250日），可轉出 15 件（留 10 件）
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 25, "Sold Qty (P90D)": 9},
        # HA02：次高 Turnday（20件，P90D=18 → Turnday=100日），可轉出 10 件（留 10 件）
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 20, "Sold Qty (P90D)": 18},
        # 最高銷量保護店（10件，不進不出）
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 10, "Sold Qty (P90D)": 200},
        # 4 間接收店（各 5 件，缺口各 5 件，總需求 20 件 <= 總供給 25 件）
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 50},
        {"Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 40},
        {"Site Code": "HA06", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HA07", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 20},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s4", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    # HA01 出前 2 間（HA04, HA05）後輪到 HA02 出後 2 間（HA06, HA07）
    assert list(zip(plan["轉出 Site Code"], plan["接收 Site Code"])) == [
        ("HA01", "HA04"),
        ("HA01", "HA05"),
        ("HA02", "HA06"),
        ("HA02", "HA07"),
    ]
    assert int(plan["轉貨數量 (件)"].sum()) == 20


def test_s4_round_robin_wraps_back_for_second_round():
    """情景 4：若一輪後仍有接收需求與可轉出量，應輪回第一間轉出店繼續第二輪，且不產生重複配對行。"""
    df = _make_df([
        # HA01：高 Turnday（30件，P90D=9 → Turnday=300日），可轉出 20 件
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 30, "Sold Qty (P90D)": 9},
        # HA02：次高 Turnday（18件，P90D=18 → Turnday=90日），可轉出 8 件
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 18, "Sold Qty (P90D)": 18},
        # 最高銷量保護店（10件）
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 10, "Sold Qty (P90D)": 200},
        # 5 間接收店（各 5 件，缺口各 5 件，總需求 25 件 <= 總供給 28 件）
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 50},
        {"Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 40},
        {"Site Code": "HA06", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HA07", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 20},
        {"Site Code": "HA08", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 5, "Sold Qty (P90D)": 10},
    ])
    bundle, _ = transform_smart_transfer(df, run_mode="s4", s4_max_qty=10)
    plan = bundle["plan_same_om_df"]
    pairs = list(zip(plan["轉出 Site Code"], plan["接收 Site Code"], plan["轉貨數量 (件)"]))
    # Round 1: HA01 -> HA04(5), HA05(5); HA02 -> HA06(5), HA07(3)
    # Round 2: HA01 -> HA07(2), HA08(5)
    assert pairs == [
        ("HA01", "HA04", 5),
        ("HA01", "HA05", 5),
        ("HA02", "HA06", 5),
        ("HA02", "HA07", 3),
        ("HA01", "HA07", 2),
        ("HA01", "HA08", 5),
    ]
    recv_qty = plan.groupby("接收 Site Code")["轉貨數量 (件)"].sum().to_dict()
    assert recv_qty == {"HA04": 5, "HA05": 5, "HA06": 5, "HA07": 5, "HA08": 5}


def test_s4_auto_skips_openrouter_ai_and_keeps_scenario_4():
    """全自動分流 + oos_strategy='equal_qty' 時不可被 OpenRouter AI 靜默覆寫為情景 2／3，並更新說明頁文字。"""
    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 20, "Sold Qty (P90D)": 10},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 0,
         "Shop Stock Qty (CM)": 0, "Sold Qty (P90D)": 80},
    ])
    calls = []

    def _mock_ai(**kwargs):
        calls.append(kwargs)
        return {
            "model": kwargs.get("model", "mock"),
            "usage": {"prompt_tokens": 100},
            "answers": {
                "oos_strategy": {"choice": "concentrate", "confidence": 0.99},
                "concentrate_intensity": {"choice": "aggressive", "confidence": 0.99},
                "recommend_cross_om": {"noul": 0.99, "confidence": 0.99},
            },
        }

    bundle, warns = transform_smart_transfer(
        df,
        run_mode="auto",
        oos_strategy="equal_qty",
        s4_max_qty=10,
        ai_enabled=True,
        ai_api_key="sk-test",
        ai_request_fn=_mock_ai,
    )
    assert len(calls) == 0
    assert bundle["stats"]["ai"]["enabled"] is False
    assert bundle["stats"]["s4_skus"] == 1
    assert bundle["sku_compare_df"].iloc[0]["套用情景"] == SMART_SCENARIO_S4
    assert any("情景 4" in w and "未呼叫 AI" in w for w in warns)

    buf = generate_excel_smart_transfer(bundle)
    wb = openpyxl.load_workbook(buf, read_only=True, data_only=True)
    try:
        guide_texts = []
        ws = wb["說明"]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    guide_texts.append(val)
    finally:
        wb.close()
    joined = "\n".join(guide_texts)
    assert "有銷量 RF 店只抽高於目標件數部分" in joined
    assert "低於上限絕不抽貨" not in joined


# ─── 轉出店舖出貨次數硬上限（最多 N 間）＋ 多 SKU 併箱配對 ────────────────────

def test_max_receive_sites_per_source_hard_cap_same_and_cross_om():
    """max_receive_sites_per_source=2 在情景 1/2/3/4 皆為嚴格硬上限（同 OM＋跨 OM 合計 <= 2）。"""
    # 場景 A：同 OM 內 1 間大來源店足夠應付 3 間接收店，但因硬上限=2，剩餘由第 2 間來源店接手，達 100% 滿足
    df_two_src = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 20, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
    ])
    for rm in ("s1", "s2", "s3", "s4"):
        bundle, _ = transform_smart_transfer(
            df_two_src,
            run_mode=rm,
            max_receive_sites_per_source=2,
            avoid_one_remainder=False,
        )
        cross = bundle["plan_cross_om_df"]
        assert not cross.empty
        out_counts = cross.groupby("轉出 Site Code")["接收 Site Code"].nunique()
        assert int(out_counts.max()) <= 2
        assert bundle["stats"]["cross_om_max_dests_per_source_sku"] <= 2

    # 場景 B：單一來源店同時參與 Phase 1 (1 間) 與 Phase 2 (2 間缺口)，合計仍嚴格 <= 2 間
    df_cross = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 30, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HB01", "OM": "EVA", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
        {"Site Code": "HB02", "OM": "EVA", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 5, "Sold Qty (P90D)": 30},
    ])
    b_cross, _ = transform_smart_transfer(
        df_cross,
        run_mode="s1",
        max_receive_sites_per_source=2,
        avoid_one_remainder=False,
    )
    cross_df = b_cross["plan_cross_om_df"]
    assert cross_df[cross_df["轉出 Site Code"] == "HA01"]["接收 Site Code"].nunique() == 2
    assert len(b_cross["plan_same_om_df"]) == 1
    assert len(b_cross["plan_cross_delta_df"]) == 1


def test_post_process_removed_line_frees_source_dest_slot_for_phase2():
    """Phase 1 後處理合併移除 1 件行後，應同步釋放該來源店的配對名額，不殘留佔用上限。"""
    from modes.transfer_smart import _match_phase, _post_process_phase_lines

    src = {
        "sku": "100000000001", "brand": "B", "buyer": "U", "sku_desc": "D", "mch1": "M", "mch2": "M2",
        "supply_source": "Warehouse", "site": "HA01", "site_key": "HA01", "name": "店1",
        "nature": "Tourist", "nature_key": "tourist", "om": "IVY", "om_key": "IVY", "rp": "ND",
        "net_stock": 12, "in_transit": 0, "total_avail": 12, "safety": 0, "p90d": 0, "sales": 0.0,
        "daily_sales": 0.0, "d001_net": 0, "d001_po": 0, "is_true_zero": False, "is_new": False,
        "is_unopened": False, "tier": 0, "source_type": "ND零銷轉出", "initial_transferable": 12,
        "transferable_qty": 2, "safety_floor_strict": False, "floor_avail": 0, "transferred_out": 10,
    }
    dst_main = {
        "site": "HA02", "site_key": "HA02", "om": "IVY", "om_key": "IVY", "sales": 90.0,
        "received_in": 9, "needed_qty": 2, "is_priority_site": False,
    }
    dst_single = {
        "site": "HA03", "site_key": "HA03", "om": "IVY", "om_key": "IVY", "sales": 3.0,
        "received_in": 1, "needed_qty": 0, "is_priority_site": False,
    }
    dst_cross = {
        "sku": "100000000001", "brand": "B", "buyer": "U", "sku_desc": "D", "mch1": "M", "mch2": "M2",
        "supply_source": "Warehouse", "site": "HB01", "site_key": "HB01", "name": "店B1",
        "nature": "Tourist", "nature_key": "tourist", "om": "EVA", "om_key": "EVA", "rp": "RF",
        "net_stock": 0, "in_transit": 0, "total_avail": 0, "safety": 4, "p90d": 30, "sales": 30.0,
        "daily_sales": 30.0 / 90.0, "d001_net": 0, "d001_po": 0, "is_true_zero": False, "is_new": False,
        "is_unopened": False, "tier": 1, "dest_type": "緊急缺貨(0庫存)", "is_priority_site": False,
        "initial_needed": 2, "needed_qty": 2, "target_qty": 2, "received_in": 0,
    }
    p1_lines = [
        {"_src": src, "_dst": dst_main, "scenario_code": "s2", "scenario_label": SMART_SCENARIO_S2, "phase": "同OM優先", "qty": 9},
        {"_src": src, "_dst": dst_single, "scenario_code": "s2", "scenario_label": SMART_SCENARIO_S2, "phase": "同OM優先", "qty": 1},
    ]
    p1_lines = _post_process_phase_lines(p1_lines, avoid_single_piece=True, avoid_one_remainder=False)
    assert len(p1_lines) == 1
    assert p1_lines[0]["_dst"]["site"] == "HA02"

    # 重建 source_to_dests 後，HA01 僅佔用 1 個名額（HA02），Phase 2 應可再配給 HB01（合計 2 間 <= 上限 2）
    transfer_sites = {ln["_src"]["site_key"] for ln in p1_lines if ln["qty"] > 0}
    receive_sites = {ln["_dst"]["site_key"] for ln in p1_lines if ln["qty"] > 0}
    source_to_dests: dict[str, set[str]] = {}
    for ln in p1_lines:
        if ln["qty"] > 0:
            source_to_dests.setdefault(ln["_src"]["site_key"], set()).add(ln["_dst"]["site_key"])

    p2_lines = _match_phase(
        [src],
        [dst_cross],
        scenario_code="s2",
        scenario_label=SMART_SCENARIO_S2,
        same_om_only=False,
        transfer_sites=transfer_sites,
        receive_sites=receive_sites,
        source_to_dests=source_to_dests,
        max_receive_sites_per_source=2,
        avoid_single_piece=True,
    )
    assert len(p2_lines) == 1
    assert p2_lines[0]["_dst"]["site"] == "HB01"
    assert len(source_to_dests["HA01"]) == 2


def test_multi_sku_pair_consolidation_reuses_established_routes():
    """多 SKU 併箱配對：第 2 個 SKU 優先沿用第 1 個 SKU 的 (轉出店, 接收店) 路線，降低整批打包對象數。"""
    # 兩個 SKU 結構相同：2 間來源店（HA01, HA02）各可轉出 4 件；4 間同級接收店（HA03..HA06）各缺 2 件。
    # SKU 1（P90D=40..10）會建立 HA01->{HA03, HA04}、HA02->{HA05, HA06}；
    # SKU 2 若不併箱（把 HA05, HA06 銷量設高於 HA03, HA04），會改成 HA01->{HA05, HA06}、HA02->{HA03, HA04}（整批每店 4 間）；
    # 開啟併箱（consolidate_multi_sku_pairs=True）後，SKU 2 應優先複用 HA01->{HA03, HA04} 與 HA02->{HA05, HA06}（整批每店僅 2 間）。
    rows = [
        # SKU 1
        {"SKU": "200000000001", "Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 4, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "200000000001", "Site Code": "HA02", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 4, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "200000000001", "Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 45},
        {"SKU": "200000000001", "Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 40},
        {"SKU": "200000000001", "Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 35},
        {"SKU": "200000000001", "Site Code": "HA06", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 30},
        # SKU 2（接收店銷量順序反轉：HA05, HA06 較高，但均屬非緊急一般補貨同層級）
        {"SKU": "200000000002", "Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 4, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "200000000002", "Site Code": "HA02", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 4, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"SKU": "200000000002", "Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 30},
        {"SKU": "200000000002", "Site Code": "HA04", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 35},
        {"SKU": "200000000002", "Site Code": "HA05", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 45},
        {"SKU": "200000000002", "Site Code": "HA06", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 12, "Sold Qty (P90D)": 40},
    ]
    df = _make_df(rows)

    b_off, _ = transform_smart_transfer(
        df, run_mode="s1", max_receive_sites_per_source=2, consolidate_multi_sku_pairs=False,
    )
    b_on, _ = transform_smart_transfer(
        df, run_mode="s1", max_receive_sites_per_source=2, consolidate_multi_sku_pairs=True,
    )
    assert b_off["stats"]["same_om_max_dests_per_source_total"] == 4
    assert b_on["stats"]["same_om_max_dests_per_source_total"] == 2
    assert b_on["stats"]["same_om_qty"] == b_off["stats"]["same_om_qty"] == 16


def test_excel_guide_compare_and_shop_summary_show_max_dests_info():
    """報表「說明」、「方案對比摘要」與「店舖彙總」須顯示轉出上限與實際目標店數。"""
    df = _make_df([
        {"Site Code": "HA01", "OM": "IVY", "RP Type": "ND", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 10, "Adj. Safety Stock": 0, "Sold Qty (P90D)": 0},
        {"Site Code": "HA02", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 40},
        {"Site Code": "HA03", "OM": "IVY", "RP Type": "RF", "D001 Net Stock Qty (CM)": 30, "Shop Stock Qty (CM)": 0, "Adj. Safety Stock": 4, "Sold Qty (P90D)": 30},
    ])
    bundle, _ = transform_smart_transfer(
        df, run_mode="s1", max_receive_sites_per_source=2, consolidate_multi_sku_pairs=True,
    )
    shop_df = bundle["shop_summary_df"]
    assert "同OM轉出目標店數" in shop_df.columns
    assert "跨OM總轉出目標店數" in shop_df.columns
    ha01_row = shop_df[shop_df["Site Code"] == "HA01"].iloc[0]
    assert int(ha01_row["同OM轉出目標店數"]) == 2
    assert int(ha01_row["跨OM總轉出目標店數"]) == 2

    cmp_df = bundle["compare_df"]
    assert "轉出店最多寄往店數（防搬運工檢核）" in set(cmp_df["指標"])

    buf = generate_excel_smart_transfer(bundle)
    wb = openpyxl.load_workbook(buf, read_only=True, data_only=True)
    try:
        guide_text = "\n".join(
            str(c) for row in wb["說明"].iter_rows(values_only=True) for c in row if c is not None
        )
    finally:
        wb.close()
    assert "轉出店轉出上限（每 SKU）" in guide_text
    assert "最多 2 間接收店" in guide_text
    assert "多 SKU 併箱配對偏好" in guide_text
