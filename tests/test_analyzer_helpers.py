import ast
import os
from datetime import datetime
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import Workbook

from views.analyzer_helpers import (
    SSR_OM_CONSULT_NOTE,
    SSR_OM_CONSULT_SITES,
    app_last_updated_hkt,
    build_hybrid_params,
    canonical_site_codes,
    filter_by_site_code,
    hybrid_params_changed,
    pick_source_sheet,
    read_source_excel,
    ssr_om_consult_mask,
    ssr_om_consult_summary,
)


def test_pick_source_sheet_prefers_export():
    assert pick_source_sheet(["工作表1", "Export"]) == "Export"
    assert pick_source_sheet(["Export"]) == "Export"
    assert pick_source_sheet([" Export "]) == " Export "
    assert pick_source_sheet(["工作表1", "工作表2"]) == "工作表1"
    assert pick_source_sheet([]) == 0
    assert pick_source_sheet(None) == 0


def _workbook_bytes(named_sheets):
    wb = Workbook()
    first = True
    for name, rows in named_sheets:
        ws = wb.active if first else wb.create_sheet()
        ws.title = name
        first = False
        for row in rows:
            ws.append(row)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_read_source_excel_reads_export_sheet_when_not_first():
    data = _workbook_bytes([
        ("工作表1", [["樞紐"], [1]]),
        ("Export", [["SKU", "Sold Qty (P90D)"], ["A1", 0]]),
    ])
    df = read_source_excel(data)
    assert list(df.columns) == ["SKU", "Sold Qty (P90D)"]
    assert str(df.iloc[0]["SKU"]) == "A1"


def test_read_source_excel_falls_back_to_first_sheet():
    data = _workbook_bytes([("Summary", [["Market"], ["HK"]])])
    df = read_source_excel(data)
    assert list(df.columns) == ["Market"]
    assert df.iloc[0]["Market"] == "HK"


def test_hybrid_params_snapshot_and_stale_detection():
    params = build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False)
    assert not hybrid_params_changed(params, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False))
    assert hybrid_params_changed(params, build_hybrid_params(
        14, 100, {"Tourist": 8, "Mix": 9, "Non Tourist": 10}, False))
    assert hybrid_params_changed(params, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, True))
    assert hybrid_params_changed(params, build_hybrid_params(
        15, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False))


def test_hybrid_params_dimension_default_and_stale_detection():
    base = build_hybrid_params(14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False)
    assert base["dimension"] == "nature"  # 預設維度（舊呼叫未傳維度仍相容）
    assert base["ref_date"] == ""  # 未傳參考日期時為空字串
    assert not hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature"))
    assert hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "rp"))
    assert hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "both"))


def test_hybrid_params_ref_date_stale_detection():
    import datetime
    base = build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature",
        datetime.date(2026, 8, 3))
    assert base["ref_date"] == "2026-08-03"
    assert not hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature",
        datetime.date(2026, 8, 3)))
    assert hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature",
        datetime.date(2026, 8, 4)))
    # 舊快照缺 ref_date 鍵時不誤報（向後相容）
    legacy = {k: v for k, v in base.items() if k != "ref_date"}
    assert not hybrid_params_changed(legacy, dict(legacy))


def test_nd_priority_stale_detection_and_legacy_snapshot():
    base = build_hybrid_params(14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False)
    assert base["nd_priority"] is False  # 舊呼叫未傳開關仍相容
    assert not hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature", None, False))
    assert hybrid_params_changed(base, build_hybrid_params(
        14, 100, {"Tourist": 7, "Mix": 9, "Non Tourist": 10}, False, "nature", None, True))
    # 舊快照缺 nd_priority 鍵時不誤報（向後相容）
    legacy = {k: v for k, v in base.items() if k != "nd_priority"}
    assert not hybrid_params_changed(legacy, dict(legacy))
    legacy_no_ref = {k: v for k, v in base.items() if k not in {"nd_priority", "ref_date"}}
    assert not hybrid_params_changed(legacy_no_ref, dict(legacy_no_ref))


def test_site_code_options_are_canonical_strings():
    assert canonical_site_codes([1002, "1001", " 1002 ", None, "", " B01 "]) == ["1001", "1002", "B01"]


def test_site_code_filter_handles_numeric_and_string_values():
    frame = pd.DataFrame({"Site Code": [1001, "1002", " 1001 ", None], "SKU": [1, 2, 3, 4]})
    filtered = filter_by_site_code(frame, "1001")
    assert list(filtered["SKU"]) == [1, 3]
    assert len(filter_by_site_code(frame, "全部")) == 4
    assert filter_by_site_code(frame, "missing").empty


def test_top_download_button_respects_disabled_state():
    page = Path(__file__).resolve().parents[1] / "views" / "analyzer_page.py"
    tree = ast.parse(page.read_text(encoding="utf-8"))
    function = next(node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name == "_top_download_button")
    calls = []
    namespace = {
        "datetime": datetime, "ZoneInfo": ZoneInfo,
        "st": SimpleNamespace(download_button=lambda **kwargs: calls.append(kwargs)),
    }
    # 只載入下載函數，避免匯入頁面時執行 Streamlit 上傳與導覽流程。
    exec(compile(ast.Module(body=[function], type_ignores=[]), str(page), "exec"), namespace)
    button = namespace["_top_download_button"]
    for disabled in (False, True):
        button(b"report", "Hybrid", "dl_top_hybrid", disabled=disabled)
        assert calls[-1]["disabled"] is disabled
        assert calls[-1]["data"] == b"report"
    button(b"report", "Other", "dl_other")
    assert calls[-1]["disabled"] is False
    button(None, "Hybrid", "dl_top_hybrid", disabled=True)
    assert len(calls) == 3


def test_hybrid_download_entry_points_share_stale_guard():
    page = Path(__file__).resolve().parents[1] / "views" / "analyzer_page.py"
    tree = ast.parse(page.read_text(encoding="utf-8"))
    calls = [node for node in ast.walk(tree) if isinstance(node, ast.Call)]
    top = next(
        node for node in calls
        if isinstance(node.func, ast.Name) and node.func.id == "_top_download_button"
        and any(isinstance(arg, ast.Constant) and arg.value == "dl_top_hybrid" for arg in node.args)
    )
    bottom = next(
        node for node in calls
        if isinstance(node.func, ast.Attribute) and node.func.attr == "download_button"
        and any(keyword.arg == "label" and isinstance(keyword.value, ast.Constant)
                and "Safety Stock x NetStock Review" in str(keyword.value.value) for keyword in node.keywords)
    )
    for call in (top, bottom):
        disabled = next(keyword.value for keyword in call.keywords if keyword.arg == "disabled")
        assert isinstance(disabled, ast.Name) and disabled.id == "hybrid_is_stale"


def test_app_last_updated_hkt_uses_newest_python_mtime(tmp_path):
    """頁尾時間取根目錄／views／modes 內最新 .py 的修改時間，非程式碼檔案不計。"""
    (tmp_path / "views").mkdir()
    (tmp_path / "modes").mkdir()
    (tmp_path / "version.py").write_text("", encoding="utf-8")
    (tmp_path / "views" / "usage_page.py").write_text("", encoding="utf-8")
    (tmp_path / "modes" / "shop_simplify.py").write_text("", encoding="utf-8")
    (tmp_path / "RAW 明細.xlsx").write_text("", encoding="utf-8")
    os.utime(tmp_path / "version.py", (1_700_000_000, 1_700_000_000))
    os.utime(tmp_path / "modes" / "shop_simplify.py", (1_700_001_800, 1_700_001_800))
    os.utime(tmp_path / "views" / "usage_page.py", (1_700_003_600, 1_700_003_600))
    # 非 .py 檔更新也不影響：時間戳刻意設得最新
    os.utime(tmp_path / "RAW 明細.xlsx", (1_700_100_000, 1_700_100_000))

    assert app_last_updated_hkt(tmp_path) == "2023-11-15 07:13"


def test_app_last_updated_hkt_falls_back_to_now(tmp_path):
    """讀不到任何 .py 時退回傳入的目前時間（HKT），確保頁尾不會留空。"""
    moment = datetime(2026, 11, 24, 10, 46, tzinfo=ZoneInfo("Asia/Hong_Kong"))
    assert app_last_updated_hkt(tmp_path, now=moment) == "2026-11-24 10:46"


def test_read_source_excel_accepts_seekable_stream_without_closing():
    """read_source_excel 支援直接傳入檔案物件（如 Streamlit UploadedFile），
    無須先 .read() 複製 bytes，讀畢後保留原串流開啟且可重讀。"""
    data = _workbook_bytes([
        ("工作表1", [["樞紐"], [1]]),
        ("Export", [["SKU", "Buyer"], ["S001", "Alice"]]),
    ])
    stream = BytesIO(data)
    stream.seek(10)  # 刻意將游標移離起點，確認函式內部會 seek(0)
    df = read_source_excel(stream)
    assert list(df.columns) == ["SKU", "Buyer"]
    assert str(df.iloc[0]["SKU"]) == "S001"
    assert not stream.closed


def test_optimize_input_dtypes_interns_duplicate_strings_and_preserves_values():
    """字串駐留：重複字串共用同一 Python 物件以省記憶體，同時保留 NaN／None／數值與 dtype。"""
    from transformer import _optimize_input_dtypes

    # 以字串拼接建立不同 id 的等值字串，避免編譯期常數摺疊
    s1 = "".join(["Tour", "ist_Shop_A"])
    s2 = "".join(["Tour", "ist_Shop_A"])
    assert s1 is not s2
    df = pd.DataFrame({
        "Shop Nature": [s1, s2, None, float("nan")],
        "Qty": [1, 2, 3, 4],
    })
    out = _optimize_input_dtypes(df)
    assert out["Shop Nature"].dtype == object
    assert out["Shop Nature"].iloc[0] == "Tourist_Shop_A"
    assert out["Shop Nature"].iloc[0] is out["Shop Nature"].iloc[1]
    assert out["Shop Nature"].iloc[2] is None
    assert pd.isna(out["Shop Nature"].iloc[3])
    assert out["Qty"].dtype.kind == "i"


def test_clear_module_caches_clears_safe_sku_lru_cache():
    """_clear_module_caches 須清除 _safe_sku_cached 的 lru_cache。"""
    from modes.common import _clear_module_caches, _safe_sku, _safe_sku_cached

    _safe_sku("123456.0")
    assert _safe_sku_cached.cache_info().currsize >= 1
    _clear_module_caches()
    assert _safe_sku_cached.cache_info().currsize == 0


def test_is_low_memory_mode_env_var(monkeypatch):
    """LOW_MEMORY_MODE 未設時為 False（不影響 Railway／Streamlit Cloud），設為 1/true 時啟用。"""
    from modes.common import _is_low_memory_mode

    monkeypatch.delenv("LOW_MEMORY_MODE", raising=False)
    assert _is_low_memory_mode() is False
    for truthy in ("1", "true", "YES", " on "):
        monkeypatch.setenv("LOW_MEMORY_MODE", truthy)
        assert _is_low_memory_mode() is True
    for falsy in ("0", "false", "", "no"):
        monkeypatch.setenv("LOW_MEMORY_MODE", falsy)
        assert _is_low_memory_mode() is False


def test_ssr_om_consult_sites_constant():
    assert SSR_OM_CONSULT_SITES == ("HB87", "HC72", "HB41")
    assert "OM" in SSR_OM_CONSULT_NOTE


def test_ssr_om_consult_mask_only_flags_increase_at_target_sites():
    df = pd.DataFrame({
        "Site Code": ["HB87", " hb87 ", "HC72", "HB41", "HB41", "HC99", None],
        "Safety Qty Change": [5, 2, -3, 1, 0, 9, 4],
    })
    mask = ssr_om_consult_mask(df)
    assert mask.tolist() == [True, True, False, True, False, False, False]
    # 空表／缺欄／空名單一律全 False
    assert not ssr_om_consult_mask(pd.DataFrame()).any()
    assert not ssr_om_consult_mask(pd.DataFrame({"SKU": [1]})).any()
    assert not ssr_om_consult_mask(df, sites=()).any()
    assert not ssr_om_consult_mask(None).any()


def test_ssr_om_consult_summary_groups_by_site_in_configured_order():
    df = pd.DataFrame({
        "Site Code": ["HB41", "HB87", "hb87 ", "HC72", "HB87", "HB11"],
        "Shop Name": ["", "西九高鐵站", "西九高鐵站", "落馬洲2", "", "德福"],
        "OM": ["Hippo", "Hippo", "Hippo", "Candy", "Violet", "Hippo"],
        "SKU": ["A1", "A1", "A1", "B1", "A2", "C1"],
        "Safety Qty Change": [4, 2, 3, -1, 6, 8],
    })
    out = ssr_om_consult_summary(df)
    # 只收有增加（> 0）的指定店舖；按 SSR_OM_CONSULT_SITES 次序（HB87 → HB41；HC72 只有減少故不入表）
    assert out["Site Code"].tolist() == ["HB87", "HB41"]
    hb87 = out.iloc[0]
    assert hb87["Shop Name"] == "西九高鐵站"
    assert hb87["OM"] == "Hippo、Violet"
    assert int(hb87["增加 Safety SKU 數"]) == 2  # A1 重複列只計一次，A2 另計
    assert int(hb87["Safety Qty Change 合計"]) == 11
    hb41 = out.iloc[1]
    assert hb41["Shop Name"] == ""
    assert hb41["OM"] == "Hippo"
    assert int(hb41["增加 Safety SKU 數"]) == 1
    assert int(hb41["Safety Qty Change 合計"]) == 4


def test_ssr_om_consult_summary_empty_when_no_target_increase():
    df = pd.DataFrame({
        "Site Code": ["HB87", "HC72", "HC99"],
        "SKU": ["A1", "B1", "C1"],
        "Safety Qty Change": [0, -2, 9],
    })
    out = ssr_om_consult_summary(df)
    assert out.empty
    assert list(out.columns) == ["Site Code", "Shop Name", "OM", "增加 Safety SKU 數", "Safety Qty Change 合計"]
    assert ssr_om_consult_summary(None).empty
    assert ssr_om_consult_summary(pd.DataFrame({"SKU": ["A1"]})).empty


def test_safety_review_context_bar_and_typo_regression():
    page = Path(__file__).resolve().parents[1] / "views" / "analyzer_page.py"
    src = page.read_text(encoding="utf-8-sig")
    assert '"target": "目標總量重分配 (Target)"' in src
    assert src.count('"target_safety":') >= 2
    assert "如同別" not in src


def test_ssr_summarize_preview_raw_missing_columns_no_crash():
    """raw_df 缺少 Safety Qty Change／Recommend Safety Stock 欄時不應拋 AttributeError。"""
    from views.analyzer_helpers import ssr_summarize_preview_raw

    df = pd.DataFrame({"Site Code": ["HA01"], "SKU": ["1001"]})
    out = ssr_summarize_preview_raw(df)
    assert out["total_rows"] == 1
    assert out["net_change"] == 0
    assert out["up_rows"] == 0 and out["down_rows"] == 0


def test_hybrid_params_changed_legacy_snapshot_with_newer_defaults():
    """舊快照缺少新增的預設參數鍵時，若目前值皆為預設不應誤判為已變更。"""
    cur = build_hybrid_params(14, 10, {"Tourist": 10, "Mix": 9, "Non Tourist": 7}, True)
    legacy = {k: v for k, v in cur.items() if k not in (
        "donor_sort_by_excess", "min_transfer_qty", "rf_donor_min_keep",
        "same_om_first", "transfer_target_days",
    )}
    assert hybrid_params_changed(legacy, cur) is False


def test_openrouter_parse_decision_response_malformed_probabilities():
    """OpenRouter 回應 probabilities 含非數字或 None 時應安全略過而不崩潰。"""
    from modes.openrouter_decisions import parse_decision_response

    payload = {
        "model": "test-model",
        "answers": {
            "oos_strategy": {"probabilities": {"balance": None, "concentrate": 0.85}},
            "concentrate_intensity": {"choice": "standard", "confidence": "bad"},
            "recommend_cross_om": {"probabilities": {"true": "not-a-float"}},
        },
    }
    parsed = parse_decision_response(payload, "req-model")
    assert parsed["ok"] is True
    assert parsed["oos_strategy"] == "concentrate"
    assert parsed["oos_confidence"] == 0.85
    assert parsed["s3_intensity"] == "standard"
    assert parsed["s3_confidence"] == 0.0
    assert parsed["recommend_cross_om"] is None
