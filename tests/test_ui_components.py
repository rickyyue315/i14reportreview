# -*- coding: utf-8 -*-
"""共用介面元件（views/ui_components.py）單元測試與 Streamlit AppTest 冒煙測試。"""
from __future__ import annotations

import ast
from pathlib import Path

from views.ui_components import (
    CAT_ALL,
    CAT_HEALTH,
    CAT_SAFETY,
    CAT_SIMPLIFY,
    CAT_TOOLS,
    CAT_TRANSFER,
    MODE_CATALOG,
    MODE_CATEGORIES,
    count_modes_by_category,
    current_workflow_stage,
    filter_modes,
    get_category_for_mode,
    get_mode_meta,
    harmonize_metric_color,
    is_mode_processed,
    params_snapshot_is_stale,
)


def _extract_mode_options_from_analyzer_page() -> list[str]:
    """從 views/analyzer_page.py 的 AST 擷取 mode_options，確保目錄與主頁完全同步。"""
    from modes.transfer_smart import SMART_TRANSFER_MODE_NAME

    page = Path(__file__).resolve().parents[1] / "views" / "analyzer_page.py"
    tree = ast.parse(page.read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for target in node.targets:
                if isinstance(target, ast.Name) and target.id == "mode_options":
                    assert isinstance(node.value, ast.List)
                    out = []
                    for elt in node.value.elts:
                        if isinstance(elt, ast.Constant) and isinstance(elt.value, str):
                            out.append(elt.value)
                        elif isinstance(elt, ast.Name) and elt.id == "SMART_TRANSFER_MODE_NAME":
                            out.append(SMART_TRANSFER_MODE_NAME)
                        else:
                            raise AssertionError(f"Unexpected AST element in mode_options: {ast.dump(elt)}")
                    return out
    raise AssertionError("mode_options not found in views/analyzer_page.py")


def test_every_mode_option_has_complete_catalog_metadata():
    modes = _extract_mode_options_from_analyzer_page()
    assert len(modes) == 25
    valid_cats = {c["id"] for c in MODE_CATEGORIES if c["id"] != CAT_ALL}
    for m in modes:
        assert m in MODE_CATALOG, f"模式 {m!r} 缺少 MODE_CATALOG 設定"
        meta = get_mode_meta(m)
        assert meta["category"] in valid_cats
        assert meta["tag"].strip()
        assert meta["desc"].strip()
        assert meta["first_sheet"].strip()
        assert meta["req_cols"].strip()


def test_category_counts_sum_to_total_modes():
    modes = _extract_mode_options_from_analyzer_page()
    counts = count_modes_by_category(modes)
    assert counts[CAT_ALL] == len(modes)
    subtotal = sum(counts[c] for c in (CAT_TRANSFER, CAT_SAFETY, CAT_SIMPLIFY, CAT_HEALTH, CAT_TOOLS))
    assert subtotal == len(modes)
    assert counts[CAT_TRANSFER] == 7
    assert counts[CAT_SAFETY] == 3
    assert counts[CAT_SIMPLIFY] == 4
    assert counts[CAT_HEALTH] == 8
    assert counts[CAT_TOOLS] == 3


def test_filter_modes_by_category_and_keyword():
    modes = _extract_mode_options_from_analyzer_page()
    safety_modes = filter_modes(modes, CAT_SAFETY)
    assert safety_modes == ["Safety Stock Review", "GMROI Safety Review", "Safety Stock 月度變化分析"]

    # 關鍵字跨全部分類搜尋（不限目前分類）
    gmroi_hits = filter_modes(modes, CAT_SAFETY, query="gmroi")
    assert gmroi_hits == ["Shop Nature SKU結構分析", "GMROI Safety Review"]

    om_hits = filter_modes(modes, CAT_HEALTH, query="OM")
    assert "智能情景調撥 (轉貨模式)" in om_hits
    assert "ND 清貨轉貨(同 OM) (轉貨模式)" in om_hits

    assert get_category_for_mode("Safety Stock Review") == CAT_SAFETY


def test_is_mode_processed_and_raw_convert_isolation():
    mode_keys = {
        "Safety Stock Review": {"prefix": "combined_"},
        "RAW 明細轉化": {"prefix": "rawc_"},
        "RAW 明細轉化 (不含 Value)": {"prefix": "rawc_"},
    }
    state = {"combined_processed": True, "rawc_processed": True, "rawc_output_mode": "RAW 明細轉化"}
    assert is_mode_processed("Safety Stock Review", state, mode_keys) is True
    assert is_mode_processed("RAW 明細轉化", state, mode_keys) is True
    assert is_mode_processed("RAW 明細轉化 (不含 Value)", state, mode_keys) is False


def test_workflow_stage_and_stale_snapshot():
    assert current_workflow_stage(False, False) == 1
    assert current_workflow_stage(True, False) == 2
    assert current_workflow_stage(True, True) == 3

    assert params_snapshot_is_stale(None, {"a": 1}) is False
    assert params_snapshot_is_stale({"a": 1}, {"a": 1}) is False
    assert params_snapshot_is_stale({"a": 1}, {"a": 2}) is True


def test_analyzer_page_boots_cleanly_with_apptest():
    """以 Streamlit AppTest 冒煙啟動 views/analyzer_page.py，確認無例外並可切換分類與搜尋。"""
    from streamlit.testing.v1 import AppTest

    page = Path(__file__).resolve().parents[1] / "views" / "analyzer_page.py"
    at = AppTest.from_file(str(page), default_timeout=20)
    at.run()
    assert not at.exception, f"啟動異常：{at.exception}"

    # 預設即進入「智能情景調撥 (轉貨模式)」與「調貨與轉貨」分類，並顯示已引入 AI 協助提示
    assert at.session_state["mode"] == "智能情景調撥 (轉貨模式)"
    assert at.session_state["ui_mode_category"] == CAT_TRANSFER
    init_mode_radio = at.radio(key="mode_selector")
    assert "已引入 AI 協助" in init_mode_radio.options[0]

    # 切換分類為「🔒 安全庫存 (3)」並確認模式清單只剩 3 個安全庫存模式
    cat_radio = at.radio(key="ui_mode_cat_radio")
    safety_opt = next(opt for opt in cat_radio.options if "安全庫存" in opt)
    cat_radio.set_value(safety_opt).run()
    assert not at.exception, f"切換分類異常：{at.exception}"
    mode_radio = at.radio(key="mode_selector")
    assert len(mode_radio.options) == 3
    assert any("Safety Stock Review" in o for o in mode_radio.options)
    assert any("GMROI Safety Review" in o for o in mode_radio.options)
    assert any("Safety Stock 月度變化分析" in o for o in mode_radio.options)
    assert at.session_state["mode"] == "Safety Stock Review"

    # 測試關鍵字快搜（跨分類搜尋 GMROI）
    at.text_input(key="ui_mode_search").set_value("GMROI").run()
    assert not at.exception, f"搜尋異常：{at.exception}"
    mode_radio = at.radio(key="mode_selector")
    assert len(mode_radio.options) == 2
    assert any("Shop Nature SKU結構分析" in o for o in mode_radio.options)
    assert any("GMROI Safety Review" in o for o in mode_radio.options)


def test_harmonize_metric_color_maps_low_contrast_palette():
    assert harmonize_metric_color("#f59e0b") == "#d97706"
    assert harmonize_metric_color("F59E0B") == "#d97706"
    assert harmonize_metric_color("#06b6d4") == "#0891b2"
    assert harmonize_metric_color("#10b981") == "#059669"
    assert harmonize_metric_color("#ef4444") == "#dc2626"
    assert harmonize_metric_color("#3b82f6") == "#0284c7"
    assert harmonize_metric_color("#c026d3") == "#9333ea"
    assert harmonize_metric_color("#0f766e") == "#0f766e"


def test_app_entrypoint_boots_cleanly_with_apptest():
    """以 Streamlit AppTest 冒煙啟動 app.py（含自訂 CSS 與多頁導航）。"""
    from streamlit.testing.v1 import AppTest

    app_file = Path(__file__).resolve().parents[1] / "app.py"
    at = AppTest.from_file(str(app_file), default_timeout=20)
    at.run()
    assert not at.exception, f"app.py 啟動異常：{at.exception}"


def test_usage_page_boots_cleanly_with_apptest():
    """以 Streamlit AppTest 冒煙啟動 views/usage_page.py，確認任務導向速選卡正常切換。"""
    from streamlit.testing.v1 import AppTest

    usage_file = Path(__file__).resolve().parents[1] / "views" / "usage_page.py"
    at = AppTest.from_file(str(usage_file), default_timeout=20)
    at.run()
    assert not at.exception, f"usage_page.py 啟動異常：{at.exception}"
    task_radio = at.radio(key="usage_task_selector")
    assert len(task_radio.options) >= 5
    task_radio.set_value(task_radio.options[1]).run()
    assert not at.exception, f"切換任務速選異常：{at.exception}"


def test_ui_stability_and_uniform_scenario_card_invariants():
    """確保全域 CSS 涵蓋五大情景卡與等高指標卡，且無動態收摺跳動或文字加長換行。"""
    root = Path(__file__).resolve().parents[1]
    app_css = (root / "app.py").read_text(encoding="utf-8")
    analyzer_src = (root / "views" / "analyzer_page.py").read_text(encoding="utf-8")

    # 五大情景卡家族均納入全域統一等高樣式
    for key_prefix in (
        "st-key-ss_sc_btn_",
        "st-key-smart_preset_btn_",
        "st-key-hy_sc_btn_",
        "st-key-shopslim_sc_btn_",
        "st-key-shopslimsite_sc_btn_",
    ):
        assert key_prefix in app_css, f"app.py 缺少情景卡統一選擇器：{key_prefix}"

    # 確保已移除會導致滑鼠移過或點擊時跳動的 translateY 與按鈕標題動態加字
    assert "translateY(" not in app_css
    assert "translateY(" not in analyzer_src
    assert "（已套用）\\n" not in analyzer_src
    assert "（已選）\\n" not in analyzer_src
    assert "expanded=not _has_any_prev_result" not in analyzer_src
    assert "expanded=not _is_curr_processed" not in analyzer_src
