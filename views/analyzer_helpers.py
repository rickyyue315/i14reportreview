from __future__ import annotations

from datetime import datetime
from io import BytesIO
import math
from pathlib import Path
import tempfile
import time
import uuid
from zoneinfo import ZoneInfo

import pandas as pd

# 香港時間（UTC+8，無夏令時間）；容器與雲端平台預設為 UTC，顯示前須明確轉換
_HKT = ZoneInfo("Asia/Hong_Kong")

# 頁尾「最後更新」只計程式碼：專案根目錄、views、modes 三個資料夾的 .py
_APP_SOURCE_DIRS = ("", "views", "modes")


def build_hybrid_params(
    turnday_threshold: int,
    d001_threshold: int,
    safety_days: dict,
    bidirectional: bool,
    dimension: str = "nature",
    ref_date=None,
    nd_priority: bool = False,
    sales_rebalance: bool = False,
    sales_oos_days: int = 7,
    sales_overstock_days: int = 30,
    sales_overstock_min_units: int = 2,
    return_to_d001: bool = False,
    urgent_first: bool = False,
    pool_nd_exclude: bool = False,
    real_supply_gate: bool = False,
    donor_sort_by_excess: bool = False,
    min_transfer_qty: int = 1,
    rf_donor_min_keep: int = 0,
    same_om_first: bool = False,
    transfer_target_days: int = 14,
) -> dict:
    if ref_date is None:
        ref_text = ""
    else:
        try:
            ref_text = pd.to_datetime(ref_date).date().isoformat()
        except (TypeError, ValueError):
            ref_text = str(ref_date).strip()
    return {
        "turnday_threshold": int(turnday_threshold),
        "d001_threshold": int(d001_threshold),
        "safety_days": {str(key): int(value) for key, value in dict(safety_days).items()},
        "bidirectional": bool(bidirectional),
        "dimension": str(dimension),
        "ref_date": ref_text,
        "nd_priority": bool(nd_priority),
        "sales_rebalance": bool(sales_rebalance),
        "sales_oos_days": int(sales_oos_days),
        "sales_overstock_days": int(sales_overstock_days),
        "sales_overstock_min_units": int(sales_overstock_min_units),
        "return_to_d001": bool(return_to_d001),
        "urgent_first": bool(urgent_first),
        "pool_nd_exclude": bool(pool_nd_exclude),
        "real_supply_gate": bool(real_supply_gate),
        "donor_sort_by_excess": bool(donor_sort_by_excess),
        "min_transfer_qty": int(min_transfer_qty),
        "rf_donor_min_keep": int(rf_donor_min_keep),
        "same_om_first": bool(same_om_first),
        "transfer_target_days": int(transfer_target_days),
    }


def hybrid_params_changed(applied: dict | None, current: dict) -> bool:
    if applied is None:
        return False
    if set(applied) != set(current):
        # 舊快照缺新增鍵時以預設值補齊再比對（向後相容）
        defaults = {
            "ref_date": "",
            "nd_priority": False,
            "sales_rebalance": False,
            "sales_oos_days": 7,
            "sales_overstock_days": 30,
            "sales_overstock_min_units": 2,
            "return_to_d001": False,
            "urgent_first": False,
            "pool_nd_exclude": False,
            "real_supply_gate": False,
            "donor_sort_by_excess": False,
            "min_transfer_qty": 1,
            "rf_donor_min_keep": 0,
            "same_om_first": False,
            "transfer_target_days": 14,
        }
        applied = {**{k: applied.get(k, d) for k, d in defaults.items()}, **applied}
        current = {**{k: current.get(k, d) for k, d in defaults.items()}, **current}
    return applied != current


def canonical_site_codes(values) -> list[str]:
    codes = {
        str(value).strip()
        for value in values
        if pd.notna(value) and str(value).strip()
    }
    return sorted(codes)


def filter_by_site_code(df: pd.DataFrame, site_code: str) -> pd.DataFrame:
    if site_code == "全部" or "Site Code" not in df.columns:
        return df.copy()
    codes = df["Site Code"].fillna("").astype(str).str.strip()
    return df.loc[codes == str(site_code).strip()].copy()


# Safety Stock Review：建議加大 Safety 時須特別留意、宜先向相關 OM 查詢的店舖（Site Code）
SSR_OM_CONSULT_SITES = ("HB87", "HC72", "HB41")
SSR_OM_CONSULT_NOTE = "加大 Safety 前請先向相關 OM 查詢"


def ssr_om_consult_mask(df: pd.DataFrame, sites=SSR_OM_CONSULT_SITES) -> pd.Series:
    """逐列判定是否屬「指定店舖建議加大 Safety」：Site Code 屬 sites 且 Safety Qty Change > 0。

    Site Code 比對前去除前後空白並轉大寫；df 為空或缺 Site Code 欄時回傳全 False。
    """
    if df is None:
        return pd.Series(dtype=bool)
    if len(df) == 0 or "Site Code" not in df.columns:
        return pd.Series(False, index=df.index, dtype=bool)
    wanted = {str(s).strip().upper() for s in (sites or ()) if str(s).strip()}
    if not wanted:
        return pd.Series(False, index=df.index, dtype=bool)
    site = df["Site Code"].fillna("").astype(str).str.strip().str.upper()
    chg = pd.to_numeric(
        df.get("Safety Qty Change", pd.Series(0, index=df.index)), errors="coerce"
    ).fillna(0)
    return (site.isin(wanted) & (chg > 0)).astype(bool)


def ssr_om_consult_summary(df: pd.DataFrame, sites=SSR_OM_CONSULT_SITES) -> pd.DataFrame:
    """指定店舖（預設 HB87／HC72／HB41）在本批 Safety Stock Review 建議加大 Safety 的彙總。

    回傳欄位：Site Code、Shop Name、OM、增加 Safety SKU 數、Safety Qty Change 合計；
    只收 `ssr_om_consult_mask` 命中的列，按 sites 次序排列；無命中時回傳空 DataFrame
    （欄位不變）。OM 多於一個時以「、」連接。
    """
    cols = ["Site Code", "Shop Name", "OM", "增加 Safety SKU 數", "Safety Qty Change 合計"]
    empty = pd.DataFrame(columns=cols)
    if df is None:
        return empty
    mask = ssr_om_consult_mask(df, sites)
    if not bool(mask.any()):
        return empty
    order = {
        str(s).strip().upper(): i
        for i, s in enumerate(sites or ())
        if str(s).strip()
    }
    work = df.loc[mask]
    site = work["Site Code"].fillna("").astype(str).str.strip().str.upper()
    chg = pd.to_numeric(
        work.get("Safety Qty Change", pd.Series(0, index=work.index)), errors="coerce"
    ).fillna(0)

    def _text(col):
        if col not in work.columns:
            return pd.Series("", index=work.index)
        return work[col].fillna("").astype(str).str.strip()

    name = _text("Shop Name")
    om = _text("OM")
    has_sku = "SKU" in work.columns
    sku = _text("SKU") if has_sku else pd.Series("", index=work.index)

    records = []
    for code in sorted(site.unique(), key=lambda c: order.get(c, len(order))):
        sel = site == code
        names = [v for v in name[sel] if v]
        oms = list(dict.fromkeys(v for v in om[sel] if v))
        sku_count = len({v for v in sku[sel] if v}) if has_sku else int(sel.sum())
        records.append(
            {
                "Site Code": code,
                "Shop Name": names[0] if names else "",
                "OM": "、".join(oms),
                "增加 Safety SKU 數": int(sku_count),
                "Safety Qty Change 合計": int(round(float(chg[sel].sum()))),
            }
        )
    return pd.DataFrame(records, columns=cols)


def pick_source_sheet(sheet_names):
    """選擇來源資料工作表：By SKUxShop 匯出檔的資料表恆為 Export；
    多工作表檔案（例如另加樞紐／摘要的版本）優先讀 Export，避免誤讀第一個工作表。
    沒有 Export 時沿用第一個工作表（與原有行為一致）；空清單回傳 0。"""
    names = list(sheet_names) if sheet_names is not None else []
    if not names:
        return 0
    for name in names:
        if isinstance(name, str) and name.strip() == "Export":
            return name
    return names[0]


def read_source_excel(source):
    """讀取來源 Excel：優先 calamine（快 6 至 10 倍），失敗退回 openpyxl；
    工作表按 `pick_source_sheet` 選擇（多工作表時優先 Export）。

    同時接受 bytes／bytearray／memoryview 或可 seek 的檔案物件（如 Streamlit UploadedFile）：
    直接傳入檔案物件可免先 .read() 複製一整份原始位元組，降低讀檔峰值記憶體。"""
    is_raw_bytes = isinstance(source, (bytes, bytearray, memoryview))
    last_error = None
    for engine in ("calamine", "openpyxl"):
        try:
            if is_raw_bytes:
                stream = BytesIO(source)
            else:
                source.seek(0)
                stream = source
            book = pd.ExcelFile(stream, engine=engine)
            try:
                return book.parse(pick_source_sheet(book.sheet_names))
            finally:
                book.close()
        except Exception as exc:
            last_error = exc
    raise last_error


def app_last_updated_hkt(root=None, now=None) -> str:
    """回傳程式碼最後修改日期時間（HKT），格式 `YYYY-MM-DD HH:MM`。

    以專案根目錄、`views`、`modes` 內 `.py` 檔案最新的修改時間為準：
    容器映像經 `Dockerfile` 的 COPY 保留來源檔案時間，雲端部署則為 checkout 時間，
    兩者都貼近實際更新時間。完全不寫死日期，避免換版後頁尾顯示過期時間。

    `root` 可指定其他專案根目錄（測試用）；讀不到任何 `.py` 時退回 `now`
    （預設目前時間），確保頁尾不會留空。
    """
    base = Path(root) if root is not None else Path(__file__).resolve().parent.parent
    newest = None
    for sub in _APP_SOURCE_DIRS:
        folder = base / sub if sub else base
        for path in folder.glob("*.py"):
            try:
                mtime = path.stat().st_mtime
            except OSError:
                continue
            if newest is None or mtime > newest:
                newest = mtime
    moment = datetime.fromtimestamp(newest, _HKT) if newest is not None else (now or datetime.now(_HKT))
    return moment.strftime("%Y-%m-%d %H:%M")


# ── Safety Stock Review 情境卡、計算邏輯摘要與執行前試算輔助 ──

SSR_AUTO_PREVIEW_MAX_ROWS = 30_000

_SSR_SERVICE_Z_MAP = {90.0: 1.2816, 95.0: 1.6449, 97.5: 1.9600, 99.0: 2.3263}


def _ssr_diff_fields(current_params: dict, preset_cfg: dict) -> list[str]:
    """比對實際參數與指定情境預設，回傳實際有影響且不同的項目名稱清單。"""
    diffs: list[str] = []
    cur_mode = str(current_params.get("safety_mode") or "allow_both")
    pre_mode = str(preset_cfg.get("safety_mode") or "allow_both")
    if cur_mode != pre_mode:
        diffs.append("調整方向")

    cur_basis = str(current_params.get("safety_basis") or "turnday")
    pre_basis = str(preset_cfg.get("safety_basis") or "turnday")
    if cur_basis != pre_basis:
        diffs.append("計算方式")

    # 目標周轉天數在非純 rate 基準下影響建議值
    if cur_basis != "rate" or pre_basis != "rate":
        cur_days = current_params.get("safety_days") or {}
        pre_days = preset_cfg.get("safety_days") or {}
        if any(
            int(cur_days.get(k, 0)) != int(pre_days.get(k, 0))
            for k in ("Tourist", "Mix", "Non Tourist")
        ):
            diffs.append("目標周轉天數")

    if cur_basis == "service" and pre_basis == "service":
        if abs(float(current_params.get("service_level", 95.0)) - float(preset_cfg.get("service_level", 95.0))) > 1e-6:
            diffs.append("服務水平")

    if cur_basis in ("rate", "envelope") and pre_basis in ("rate", "envelope"):
        cur_os = current_params.get("rates_overstock") or {}
        pre_os = preset_cfg.get("rates_overstock") or {}
        cur_oos = current_params.get("rates_oos") or {}
        pre_oos = preset_cfg.get("rates_oos") or {}
        if any(
            abs(float(cur_os.get(k, 0.0)) - float(pre_os.get(k, 0.0))) > 1e-4
            or abs(float(cur_oos.get(k, 0.0)) - float(pre_oos.get(k, 0.0))) > 1e-4
            for k in ("tourist", "mix", "default")
        ):
            diffs.append("月銷倍率 (X/Y)")

    cur_mom = bool(current_params.get("demand_momentum", False))
    pre_mom = bool(preset_cfg.get("demand_momentum", False))
    if cur_mom != pre_mom:
        diffs.append("近期銷量趨勢微調")
    elif cur_mom:
        cb = tuple(round(float(x), 4) for x in (current_params.get("momentum_bounds") or (0.7, 1.3)))
        pb = tuple(round(float(x), 4) for x in (preset_cfg.get("momentum_bounds") or (0.7, 1.3)))
        if cb != pb:
            diffs.append("趨勢微調上下限")

    cur_bf_on = bool(current_params.get("band_floor_on", False))
    pre_bf_on = bool(preset_cfg.get("band_floor_on", False))
    if cur_bf_on != pre_bf_on:
        diffs.append("銷量帶分級保底")
    elif cur_bf_on:
        cbf = current_params.get("band_floor") or {}
        pbf = preset_cfg.get("band_floor") or {}
        if any(int(cbf.get(b, 0)) != int(pbf.get(b, 0)) for b in ("高銷", "中銷", "低銷")):
            diffs.append("分級保底件數")

    cur_db_on = bool(current_params.get("deadband_on", False))
    pre_db_on = bool(preset_cfg.get("deadband_on", False))
    if cur_db_on != pre_db_on:
        diffs.append("變動緩衝帶")
    elif cur_db_on:
        if int(current_params.get("deadband_units", 0)) != int(preset_cfg.get("deadband_units", 0)):
            diffs.append("緩衝帶件數")

    # 單次下調上限只於「可加可減」模式下生效
    cur_md_eff = (cur_mode == "allow_both") and bool(current_params.get("max_drop_on", False))
    pre_md_eff = (pre_mode == "allow_both") and bool(preset_cfg.get("max_drop_on", False))
    if cur_md_eff != pre_md_eff:
        diffs.append("單次下調上限")
    elif cur_md_eff:
        if int(current_params.get("max_drop_pct", 60)) != int(preset_cfg.get("max_drop_pct", 60)):
            diffs.append("單次最大下調幅度")

    return diffs


def ssr_resolve_scenario_status(
    current_params: dict,
    base_key: str | None,
    presets: dict,
) -> dict:
    """依實際參數反推目前情境狀態，確保介面摘要與匯出標籤不會與實際設定脫節。"""
    if base_key and base_key in presets:
        diffs = _ssr_diff_fields(current_params, presets[base_key])
        if not diffs:
            return {
                "matched_key": base_key,
                "base_key": base_key,
                "is_modified": False,
                "changed_fields": [],
                "label": presets[base_key]["label"],
            }
        # 若修改後剛好完全符合另一個預設，自動對應至該預設
        for k, cfg in presets.items():
            if k != base_key and not _ssr_diff_fields(current_params, cfg):
                return {
                    "matched_key": k,
                    "base_key": k,
                    "is_modified": False,
                    "changed_fields": [],
                    "label": cfg["label"],
                }
        return {
            "matched_key": None,
            "base_key": base_key,
            "is_modified": True,
            "changed_fields": diffs,
            "label": f"自訂（由「{presets[base_key]['label']}」微調）",
        }

    for k, cfg in presets.items():
        if not _ssr_diff_fields(current_params, cfg):
            return {
                "matched_key": k,
                "base_key": k,
                "is_modified": False,
                "changed_fields": [],
                "label": cfg["label"],
            }
    return {
        "matched_key": None,
        "base_key": None,
        "is_modified": False,
        "changed_fields": [],
        "label": "自訂參數",
    }


def ssr_build_logic_and_expectation(params: dict) -> dict:
    """根據實際參數動態產生清晰的「計算邏輯步驟」、「具體數字例子」及「規則層面預計結果」。"""
    mode = str(params.get("safety_mode") or "allow_both")
    basis = str(params.get("safety_basis") or "turnday")
    days = params.get("safety_days") or {"Tourist": 10, "Mix": 9, "Non Tourist": 7}
    d_t = int(days.get("Tourist", 10))
    d_m = int(days.get("Mix", 9))
    d_n = int(days.get("Non Tourist", 7))
    svc = float(params.get("service_level", 95.0))
    os_r = params.get("rates_overstock") or {"tourist": 0.35, "mix": 0.30, "default": 0.25}
    oos_r = params.get("rates_oos") or {"tourist": 0.30, "mix": 0.25, "default": 0.20}
    mom_on = bool(params.get("demand_momentum", False))
    mom_lo, mom_hi = params.get("momentum_bounds") or (0.7, 1.3)
    bf_on = bool(params.get("band_floor_on", False))
    bf = params.get("band_floor") or {"高銷": 5, "中銷": 3, "低銷": 3}
    db_on = bool(params.get("deadband_on", False))
    db_u = int(params.get("deadband_units", 1)) if db_on else 0
    md_on = (mode == "allow_both") and bool(params.get("max_drop_on", False))
    md_pct = int(params.get("max_drop_pct", 60)) if md_on else None
    target_count = int(params.get("target_sku_count", 0) or 0)
    target_total = int(params.get("target_total_qty", 0) or 0)

    steps: list[str] = []
    if basis == "turnday":
        steps.append(
            f"**基礎公式（周轉天數）**：`ceil(日均銷量 × 目標天數)`，三類店舖目標為 **Tourist {d_t} 日／Mix {d_m} 日／Non Tourist {d_n} 日**；"
            "日均銷量取過去 90 日銷量 ÷ 有效上架日數（未滿 90 日新品按實際上架日數，最少 3 日）。"
        )
    elif basis == "service":
        z_val = _SSR_SERVICE_Z_MAP.get(svc, 1.6449)
        steps.append(
            f"**基礎公式（服務水平 {svc:g}%）**：`ceil(日均銷量 × 目標天數 + {z_val:.2f} × 日均波動 σ × √目標天數)`；"
            f"基礎天數為 **Tourist {d_t} 日／Mix {d_m} 日／Non Tourist {d_n} 日**，再按近三個月銷量波動額外加上統計安全緩衝。"
        )
    elif basis == "rate":
        steps.append(
            f"**基礎公式（月銷倍率 X/Y）**：按 Overstock 上限比率（**{int(round(os_r['tourist']*100))}%／{int(round(os_r['mix']*100))}%／{int(round(os_r['default']*100))}%**）"
            f"與 OOS 底線比率（**{int(round(oos_r['tourist']*100))}%／{int(round(oos_r['mix']*100))}%／{int(round(oos_r['default']*100))}%**）推算合理上下限，取 `max(底線 Y, min(現有 Z, 上限 X))`。"
        )
    else:
        steps.append(
            f"**基礎公式（雙基準包絡）**：同時計算「周轉天數（**{d_t}／{d_m}／{d_n} 日**）」與「月銷倍率（X/Y）」，兩者取較高值以防缺貨。"
        )

    if mom_on:
        steps.append(
            f"**近期趨勢微調**：已啟用（夾限 **{mom_lo:g}–{mom_hi:g} 倍**），對比最近兩個月與前兩個月銷量走勢調整需求基準，避免 90 日平均滯後。"
        )
    else:
        steps.append("**近期趨勢微調**：未啟用，直接按過去 90 日穩定平均計算。")

    if bf_on:
        steps.append(
            f"**最低保底（配合貨倉 MOQ 2 件）**：按銷量分級保底 **高銷 {int(bf.get('高銷', 5))} 件／中銷 {int(bf.get('中銷', 3))} 件／低銷 {int(bf.get('低銷', 3))} 件**；舊品零銷量維持 0 件。"
        )
    else:
        steps.append("**最低保底（配合貨倉 MOQ 2 件）**：有銷量或 90 日內新品統一最少 **3 件**；過去 90 日零銷量舊品維持 0 件。")

    prot_parts: list[str] = []
    if db_u > 0:
        prot_parts.append(f"**變動緩衝帶 ±{db_u} 件**（差異在 {db_u} 件以內維持現值，減少細碎改動）")
    else:
        prot_parts.append("未設變動緩衝帶（按公式結果直接調整）")
    if mode == "increase_only":
        prot_parts.append("**調整方向：只可增加**（低於現有值時維持不變）")
    elif md_pct is not None:
        prot_parts.append(f"**單次下調上限 {md_pct}%**（超出幅度時暫調至封頂位，報表同時保留原公式建議供用家決定最終數字）")
    else:
        prot_parts.append("未設單次下調上限（可一步到位削減至公式建議值）")
    steps.append("**保護與調整幅度**：" + "；".join(prot_parts) + "。")

    if mode == "increase_only":
        steps.append("**退場與新品規則**：只加不減模式下，**不會**削減任何現有設定，亦**不會**將 ND 或 90 日零銷量舊品歸零；已是 ND 的店舖不會被調高。")
    else:
        steps.append("**退場與新品規則**：已停補貨（ND）及過去 90 日零銷量舊品會建議**歸零**（不受緩衝帶及下調上限限制）；上市未滿 90 日的新品受保護，不會被歸零或建議轉 ND。")

    if target_count > 0:
        steps.append(
            f"**公司指定全線總量（Target Safety）**：已指定 **{target_count:,} 個 SKU**（合計 **{target_total:,} 件**），"
            "將按「過去 90 日銷量 50% ＋ 現有安全庫存 50%」覆寫分配至各 RF 店舖（不受只可增加限制），其餘 SKU 依上述公式計算。"
        )

    # 具體算式例子（Tourist 店，日均售 1 件，月均 30 件；服務水平例：近三個月售 20/30/30 件）
    if basis == "turnday":
        base_rec = max(3, d_t)
        base_desc = f"1 件/日 × {d_t} 日 = {base_rec} 件"
    elif basis == "service":
        z_val = _SSR_SERVICE_Z_MAP.get(svc, 1.6449)
        sigma_m = math.sqrt(((20 - 80 / 3) ** 2 + (30 - 80 / 3) ** 2 + (30 - 80 / 3) ** 2) / 2)
        buf = z_val * (sigma_m / math.sqrt(30.5) * math.sqrt(d_t))
        base_rec = max(3, int(math.ceil(d_t + buf)))
        base_desc = f"基礎 {d_t} 件 + 波動緩衝約 {buf:.1f} 件 → 向上取整 {base_rec} 件"
    else:
        x0 = max(3, int(math.floor(30 * float(os_r.get("tourist", 0.35)))))
        y0 = max(3, int(math.ceil(30 * float(oos_r.get("tourist", 0.30)))))
        base_rec = max(y0, d_t) if basis == "envelope" else y0
        base_desc = (
            f"上限 {x0} 件／底線 {y0} 件，與周轉 {d_t} 件取較高"
            if basis == "envelope"
            else f"上限 {x0} 件／底線 {y0} 件"
        )

    def _apply_ex(cur_val: int) -> tuple[int, str]:
        if basis == "rate":
            x0 = max(3, int(math.floor(30 * float(os_r.get("tourist", 0.35)))))
            y0 = max(3, int(math.ceil(30 * float(oos_r.get("tourist", 0.30)))))
            raw_v = max(y0, min(x0, cur_val))
        elif basis == "envelope":
            x0 = max(3, int(math.floor(30 * float(os_r.get("tourist", 0.35)))))
            y0 = max(3, int(math.ceil(30 * float(oos_r.get("tourist", 0.30)))))
            raw_v = max(max(y0, min(x0, cur_val)), max(3, d_t))
        else:
            raw_v = base_rec

        if mode == "increase_only" and raw_v < cur_val:
            return cur_val, "只可增加，維持不變"
        if db_u > 0 and abs(raw_v - cur_val) <= db_u and raw_v != cur_val:
            return cur_val, f"差異 ≤ {db_u} 件緩衝帶，維持不變"
        if md_pct is not None and raw_v < cur_val:
            floor_cap = int(math.ceil(cur_val * (1.0 - md_pct / 100.0)))
            if raw_v < floor_cap:
                return floor_cap, f"受單次下調上限 {md_pct}% 封頂（原建議 {raw_v} 件）"
        diff = raw_v - cur_val
        if diff > 0:
            return raw_v, f"+{diff} 件"
        if diff < 0:
            return raw_v, f"{diff} 件"
        return raw_v, "不變"

    ex_low_v, ex_low_note = _apply_ex(5)
    ex_high_v, ex_high_note = _apply_ex(25)
    worked_example = (
        f"假設 **Tourist 店**某貨品日均售 1 件（過去 90 日售 90 件；{base_desc}）："
        f"若現有 Safety 為 **5 件** → 建議 **{ex_low_v} 件**（{ex_low_note}）；"
        f"若現有 Safety 為 **25 件** → 建議 **{ex_high_v} 件**（{ex_high_note}）。"
    )

    expectations: list[str] = []
    if mode == "increase_only":
        expectations.append("**整體走勢**：安全庫存總量只會上升或維持不變，優先補齊缺貨風險店舖，不會釋放多餘庫存。")
        expectations.append("**退場影響**：不會出現歸零削減，適合備貨、旺季前蓄水或初步觀察。")
    else:
        if basis == "turnday" and d_t <= 8:
            expectations.append("**整體走勢**：目標天數較緊，預期下調項目會多於上調，整體安全庫存將明顯回收。")
        else:
            expectations.append("**整體走勢**：同時上調不足與下調過高的項目，讓安全庫存向目標周轉天數收斂。")
        expectations.append("**退場影響**：ND 店舖及 90 日零銷量舊品會建議歸零；90 日內新品不受影響。")
        if md_pct is not None:
            expectations.append(f"**風險控管**：一般公式下調每次最多減 {md_pct}%，高庫存店舖若被封頂，可按報表內的「原公式建議 Safety」自行決定是否一次減足。")
        else:
            expectations.append("**風險留意**：未設單次下調上限，高庫存店舖可能一次出現較大減幅。")

    if basis == "service":
        expectations.append(f"**波動加厚**：以 {svc:g}% 服務水平運作，銷量起伏大的暢銷品會自動獲得較厚緩衝，庫存佔用高於純周轉天數。")

    return {
        "formula_steps": steps,
        "worked_example": worked_example,
        "rule_expectation": expectations,
    }


def ssr_summarize_preview_raw(raw_df: pd.DataFrame, warnings: list[str] | None = None) -> dict:
    """從 transform_combined() 產出的 raw_df 彙整執行前試算結果（結果語言指標）。"""
    if raw_df is None or len(raw_df) == 0:
        return {
            "total_rows": 0,
            "up_rows": 0,
            "up_qty": 0,
            "down_rows": 0,
            "down_qty": 0,
            "unchanged_rows": 0,
            "zeroed_rows": 0,
            "zeroed_qty": 0,
            "capped_rows": 0,
            "cur_total": 0,
            "rec_total": 0,
            "net_change": 0,
            "net_pct": 0.0,
            "by_nature": [],
            "total_shops": 0,
            "affected_shops": 0,
            "net_up_shops": 0,
            "net_down_shops": 0,
            "flat_shops": 0,
            "top_down_shops": [],
            "top_up_shops": [],
            "warnings": list(warnings or []),
        }

    chg = pd.to_numeric(
        raw_df.get("Safety Qty Change", pd.Series(0, index=raw_df.index)), errors="coerce"
    ).fillna(0)
    rec = pd.to_numeric(
        raw_df.get("Recommend Safety Stock", pd.Series(0, index=raw_df.index)), errors="coerce"
    ).fillna(0)
    cur_col = next((c for c in ("Safety Stock (現時)", "Adj. Safety Stock") if c in raw_df.columns), None)
    cur = pd.to_numeric(raw_df[cur_col], errors="coerce").fillna(0) if cur_col else (rec - chg)

    up_mask = chg > 0
    down_mask = chg < 0
    zero_mask = (cur > 0) & (rec <= 0) & (chg < 0)

    cap_col = "下調上限提示"
    if cap_col in raw_df.columns:
        capped_rows = int(raw_df[cap_col].fillna("").astype(str).str.strip().ne("").sum())
    else:
        capped_rows = 0

    cur_total = int(round(float(cur.sum())))
    rec_total = int(round(float(rec.sum())))
    net_change = int(round(float(chg.sum())))
    net_pct = (net_change / cur_total * 100.0) if cur_total > 0 else 0.0

    # 按店舖性質分組
    by_nature: list[dict] = []
    if "Shop Nature" in raw_df.columns:
        nat_raw = raw_df["Shop Nature"].fillna("").astype(str).str.strip()
        nat_norm = nat_raw.where(nat_raw.isin(["Tourist", "Mix"]), "Non Tourist")
        for nat in ("Tourist", "Mix", "Non Tourist"):
            m = nat_norm == nat
            if not bool(m.any()):
                continue
            c_sub = chg[m]
            by_nature.append({
                "nature": nat,
                "up_rows": int((c_sub > 0).sum()),
                "up_qty": int(round(float(c_sub[c_sub > 0].sum()))),
                "down_rows": int((c_sub < 0).sum()),
                "down_qty": int(round(float(c_sub[c_sub < 0].sum()))),
                "unchanged_rows": int((c_sub == 0).sum()),
                "net_change": int(round(float(c_sub.sum()))),
            })

    # 按店舖層級彙整
    total_shops = affected_shops = net_up_shops = net_down_shops = flat_shops = 0
    top_down_shops: list[dict] = []
    top_up_shops: list[dict] = []
    if "Site Code" in raw_df.columns:
        shop_df = pd.DataFrame({
            "Site Code": raw_df["Site Code"].fillna("").astype(str).str.strip(),
            "Shop Name": raw_df["Shop Name"].fillna("").astype(str).str.strip() if "Shop Name" in raw_df.columns else "",
            "chg": chg,
            "changed": chg != 0,
        })
        shop_df = shop_df[shop_df["Site Code"] != ""]
        if not shop_df.empty:
            grp = shop_df.groupby("Site Code", as_index=False).agg(
                shop_name=("Shop Name", "first"),
                net_change=("chg", "sum"),
                changed_skus=("changed", "sum"),
            )
            total_shops = int(len(grp))
            affected_shops = int((grp["changed_skus"] > 0).sum())
            net_up_shops = int((grp["net_change"] > 0).sum())
            net_down_shops = int((grp["net_change"] < 0).sum())
            flat_shops = int((grp["net_change"] == 0).sum())

            downs = grp[grp["net_change"] < 0].sort_values("net_change", ascending=True).head(3)
            for _, r in downs.iterrows():
                top_down_shops.append({
                    "site_code": r["Site Code"],
                    "shop_name": r["shop_name"],
                    "net_change": int(round(float(r["net_change"]))),
                    "changed_skus": int(r["changed_skus"]),
                })
            ups = grp[grp["net_change"] > 0].sort_values("net_change", ascending=False).head(3)
            for _, r in ups.iterrows():
                top_up_shops.append({
                    "site_code": r["Site Code"],
                    "shop_name": r["shop_name"],
                    "net_change": int(round(float(r["net_change"]))),
                    "changed_skus": int(r["changed_skus"]),
                })

    return {
        "total_rows": int(len(raw_df)),
        "up_rows": int(up_mask.sum()),
        "up_qty": int(round(float(chg[up_mask].sum()))),
        "down_rows": int(down_mask.sum()),
        "down_qty": int(round(float(chg[down_mask].sum()))),
        "unchanged_rows": int((chg == 0).sum()),
        "zeroed_rows": int(zero_mask.sum()),
        "zeroed_qty": int(round(float(cur[zero_mask].sum()))),
        "capped_rows": capped_rows,
        "cur_total": cur_total,
        "rec_total": rec_total,
        "net_change": net_change,
        "net_pct": round(net_pct, 1),
        "by_nature": by_nature,
        "total_shops": total_shops,
        "affected_shops": affected_shops,
        "net_up_shops": net_up_shops,
        "net_down_shops": net_down_shops,
        "flat_shops": flat_shops,
        "top_down_shops": top_down_shops,
        "top_up_shops": top_up_shops,
        "warnings": list(warnings or []),
    }


# ── 低記憶體模式輔助：Excel 暫存檔管理與表格預覽上限 ──

_TEMP_EXCEL_SUBDIR = "i14_excel_cache"
_TEMP_EXCEL_MAX_AGE_SECONDS = 7200  # 2 小時未清理之過期暫存檔自動清除


class TempExcelRef:
    """代表暫存於磁碟的 Excel 匯出結果（低記憶體模式用），避免數十 MB 留在 RAM。"""

    def __init__(self, path: Path | str):
        self.path = Path(path)

    def read_bytes(self) -> bytes:
        with open(self.path, "rb") as f:
            return f.read()

    def cleanup(self) -> None:
        try:
            self.path.unlink(missing_ok=True)
        except OSError:
            pass


def _prune_stale_temp_excels(cache_dir: Path, max_age_seconds: int = _TEMP_EXCEL_MAX_AGE_SECONDS) -> None:
    try:
        cutoff = time.time() - max_age_seconds
        for item in cache_dir.glob("*.xlsx"):
            try:
                if item.stat().st_mtime < cutoff:
                    item.unlink(missing_ok=True)
            except OSError:
                continue
    except OSError:
        pass


def store_excel_result(buf, *, low_memory: bool, temp_dir: Path | str | None = None):
    """依模式儲存 Excel 匯出結果：

    - ``low_memory=False``（Streamlit Cloud／Railway／本機）：原樣回傳 ``buf``，行為不變；
    - ``low_memory=True``（Render 低記憶體模式）：寫入暫存檔並關閉 ``buf``，回傳 ``TempExcelRef``；
      寫檔失敗（OSError）時安全退回原 ``buf``。
    """
    if buf is None or not low_memory:
        return buf
    if isinstance(buf, TempExcelRef):
        return buf
    try:
        base_dir = Path(temp_dir) if temp_dir is not None else Path(tempfile.gettempdir())
        cache_dir = base_dir / _TEMP_EXCEL_SUBDIR
        cache_dir.mkdir(parents=True, exist_ok=True)
        _prune_stale_temp_excels(cache_dir)
        out_path = cache_dir / f"{uuid.uuid4().hex}.xlsx"
        if isinstance(buf, (bytes, bytearray, memoryview)):
            raw_bytes = bytes(buf)
        else:
            buf.seek(0)
            raw_bytes = buf.read()
        with open(out_path, "wb") as f:
            f.write(raw_bytes)
        if hasattr(buf, "close") and not isinstance(buf, (bytes, bytearray, memoryview)):
            try:
                buf.close()
            except Exception:
                pass
        return TempExcelRef(out_path)
    except OSError:
        if hasattr(buf, "seek"):
            try:
                buf.seek(0)
            except Exception:
                pass
        return buf


def cleanup_excel_ref(obj) -> None:
    """安全清除 ``TempExcelRef`` 對應的磁碟暫存檔；其他型別忽略。"""
    if isinstance(obj, TempExcelRef):
        obj.cleanup()


def download_button_data(excel_data):
    """回傳供 ``st.download_button(data=...)`` 使用的資料：
    ``TempExcelRef`` 回傳延遲讀取函式 ``read_bytes``（按下載時才讀入），其餘原樣回傳。"""
    if isinstance(excel_data, TempExcelRef):
        return excel_data.read_bytes
    return excel_data


def preview_dataframe(df: pd.DataFrame | None, *, limit: int = 500, low_memory: bool = False):
    """低記憶體模式下限制介面表格預覽列數（減少 PyArrow 緩衝），一般模式原樣回傳。"""
    if not low_memory or df is None or len(df) <= limit:
        return df, False
    return df.head(limit), True
