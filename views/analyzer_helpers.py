from __future__ import annotations

from datetime import datetime
from io import BytesIO
from pathlib import Path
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
