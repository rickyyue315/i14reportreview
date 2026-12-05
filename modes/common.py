# -*- coding: utf-8 -*-
"""共用基礎（檢核／清理／Excel 原語）：由 transformer.py 拆分而來的共用核心。
transformer 以墊片 re-export，舊有 import 路徑不變。
"""
import datetime
import gc
import os
import re
import sys
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from functools import lru_cache
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


__all__ = [
    "M2_STOCK_LLM_COLUMNS",
    "M2_STOCK_LLM_EFFECTIVE_DATE",
    "RAW_COLUMN_ORDER_NAMES",
    "REQUIRED_COLUMNS",
    "_SHOP_BLOCKED_QTY_COLUMN",
    "_SHOP_STOCK_QTY_COLUMN",
    "_SHOP_STOCK_VALUE_COLUMN",
    "_apply_shop_blocked_qty",
    "shop_blocked_qty_summary",
    "available_m2_stock_columns",
    "_ADJ_SAFETY_DISPLAY_COL",
    "_ADJ_SAFETY_SOURCE_COL",
    "_SAFETY_DISPLAY_NAMES",
    "_auto_width",
    "_clean_dataframe",
    "count_valid_source_rows",
    "_compute_raw_extra_columns",
    "_compute_raw_extra_columns_impl",
    "_cached_shop_names",
    "_cached_safe_sku_series",
    "_clear_module_caches",
    "_intern_string_columns",
    "_is_low_memory_mode",
    "_iter_header_rows",
    "_display_safety_header",
    "_downcast_numeric_dtypes",
    "_drop_unnamed_empty_columns",
    "_ensure_list",
    "_extract_shop_name",
    "_extract_sku_desc",
    "_normalize_ref_date",
    "_optimize_input_dtypes",
    "_parse_launch_dates",
    "_reorder_raw_columns",
    "_resolve_column_name",
    "_safe_default_series",
    "_safe_numeric",
    "_safe_sku",
    "_standardize_safety_column",
    "_write_metric_cards",
    "_write_raw_placeholder",
    "_write_raw_sheet",
    "validate_input",
    "_nature_rate_arr",
    "_write_guide_sheet",
    "_add_guide_image",
]


REQUIRED_COLUMNS = ["Buyer", "Brand", "SKU", "Shop Stock Status"]


# 2026-10-26 起來源報表（By SKUxShop）新增的 M-2 庫存欄位（LLM = Last Last Month，上上月），
# 語意對照既有欄位：LLM = M-2（上上月）、LM = M-1（上月）、CM = 當月。
# 舊月份檔案沒有這些欄位，故一律為「選用欄位」：任何模式皆不檢核、不要求；
# 存在時完整保留（清理、RAW 欄序重排、無欄位過濾的模式輸出一概帶出）。
# 自 v1.93.0 起已納入相關計算（欄存在時生效，缺失時沿用 LM／CM 準則）：
# - P90D 0 Sales 相關篩選（p90d／overstock_p90d／framework 轉 ND 判定）另須
#   Shop Stock Qty (LLM) > 0——M-2 無貨者 90 日內非全程有貨，不算真坐貨；
# - 店舖精簡SKU模式存貨判定擴為「過去90日有無存貨」＝ LLM／LM／CM 任一 > 0。
# 後續各模式如需以 M-2 店舖庫存調整計算，
# 欄名一律經此定義取用，不得在各模式內重複寫死。
# 註：Shop Stock Value (LLM) 屬金額欄——「不含 Value」類輸出（RAW 明細轉化 (不含 Value)、
# 店舖精簡SKU模式、hybrid RAW 隱藏金額欄）依既有規則刪除／隱藏，與其他 Value 欄一致。
M2_STOCK_LLM_COLUMNS = [
    "D001 Stock Qty (LLM)",
    "Shop Stock Qty (LLM)",
    "Shop Stock Value (LLM)",
]

M2_STOCK_LLM_EFFECTIVE_DATE = "2026-10-26"


# 2026-11-24 起來源報表（By SKUxShop）加入「Shop Blocked Qty (CM)」＝店舖已安排退貨、
# 但 PowerBI／系統尚未由 Shop Stock Qty (CM) 扣減的件數。
# 所有以 Shop Stock Qty (CM) 計算的模式一律先扣走此欄（下限 0），
# Shop Stock Value (CM) 按「扣減後件數 ÷ 原件數」同一比例調減（來源 Value 不會自動扣減）；
# 欄位不存在或全為 0 時行為與舊檔完全相同。Shop Blocked Qty (CM) 欄原樣保留供核對。
_SHOP_BLOCKED_QTY_COLUMN = "Shop Blocked Qty (CM)"
_SHOP_STOCK_QTY_COLUMN = "Shop Stock Qty (CM)"
_SHOP_STOCK_VALUE_COLUMN = "Shop Stock Value (CM)"


def available_m2_stock_columns(df: pd.DataFrame) -> list[str]:
    """回傳上載檔案實際存在的 M-2（LLM）庫存欄位（依 M2_STOCK_LLM_COLUMNS 順序）。

    舊月份檔案回傳空列表。欄名比對沿用 _resolve_column_name（前後空格容許），
    回傳檔案內實際欄名，供 UI 提示與各模式取欄共用。
    """
    if df is None:
        return []
    try:
        available = set(df.columns)
    except Exception:
        return []
    found: list[str] = []
    for name in M2_STOCK_LLM_COLUMNS:
        resolved = _resolve_column_name(name, available)
        if resolved:
            found.append(resolved)
    return found



# Adj. Safety Stock 顯示／來源名稱契約：
# - 來源檔案欄名（內部運算一律沿用）：Adj. Safety Stock
# - 使用者可見輸出（Excel／UI，一律顯示）：Safety Stock (現時)
# - 輸入相容：同時接受上述兩名；Safety Stock (現時) 一律視為來源檔案的 Adj. Safety Stock。
_ADJ_SAFETY_SOURCE_COL = "Adj. Safety Stock"



_ADJ_SAFETY_DISPLAY_COL = "Safety Stock (現時)"



_SAFETY_DISPLAY_NAMES = {_ADJ_SAFETY_SOURCE_COL: _ADJ_SAFETY_DISPLAY_COL}



RAW_COLUMN_ORDER_NAMES = [
    "Item_Shop",
    "SKU",
    "Brand",
    "SKU Desc",
    "Buyer",
    "Adj. SST",
    "Vendor MC",
    "MCH2",
    "Item Status",
    "Launch Date",
    "Item Class",
    "Site Code",
    "Shop Name",
    "OM",
    "Shop Nature",
    "RP Type",
    "建議新RP Type",
    "Buyer 回覆 ND/RF",
    "保留RF原因",
    "Shop Stock Status",
    "Adj. Safety Stock",
    "Shop Monthly Sold Qty (P90D)",
    "Safety VS Monthly Sold Qty",
    "Projected Monthly Sold Qty",
    "Recommendation of new Safety Qty",
    "Safety Qty Increase",
    "Recommendation of new Safety Qty / ND",
    "After new Safety Qty / ND can transfer out of QTY",
    "Overstock Cap (X)",
    "OOS Floor (Y)",
    "Recommend Safety Stock",
    "Safety Qty Change",
    "Buyer reply",
    "D001 Net Stock Qty (CM)",
    "Shop Stock Qty (CM)",
    "Shop Blocked Qty (CM)",
    "Sold Qty (P90D)",
    "Turnday (P90D Qty)",
    "Sold Qty (M-2)",
    "Sold Qty (M-1)",
    "Sold Qty (CM - MTD)",
    "Net Sales (M-2)",
    "Net Sales (M-1)",
    "Net Sales (CM - MTD)",
    "Excess Stock Qty",
    "Excess Stock Value",
    "Shop On Order PO Qty (CM)",
    "Shop Pending Receive",
    "Is OOS (M-2)",
    "Is OOS (M-1)",
    "Is OOS (CM)",
    "OOS Periods Count",
    "OOS Pattern",
    "Max Sales Loss (M-2)",
    "Max Sales Loss (P90D)",
    "Total Sales Loss (M-2)",
    "Total Sales Loss (P90D)",
    "Is Stock Impacted",
    "Turnday (Days)",
    "Mix Turnday Band",
    "Mix Excess Stock",
    "Non Tourist Turnday Band",
]



def _resolve_column_name(name: str, available: set[str]) -> str | None:
    stripped = name.strip()
    for col in available:
        if isinstance(col, str) and col.strip() == stripped:
            return col
    # Adj. Safety Stock 別名相容：內部一律以來源名運算，但同時接受顯示名輸入
    #（Safety Stock (現時) ＝ 來源檔案的 Adj. Safety Stock）。
    if stripped == _ADJ_SAFETY_SOURCE_COL:
        for col in available:
            if isinstance(col, str) and col.strip() == _ADJ_SAFETY_DISPLAY_COL:
                return col
    return None



def _display_safety_header(name: str) -> str:
    """使用者可見表頭：內部來源名轉顯示名（避免誤會為系統建議值）。"""
    return _SAFETY_DISPLAY_NAMES.get(name, name)



def _standardize_safety_column(df: pd.DataFrame) -> pd.DataFrame:
    """輸入別名正規化：Safety Stock (現時) 視為來源檔案的 Adj. Safety Stock。

    內部運算一律以「Adj. Safety Stock」為正規欄名；顯示層才轉為「Safety Stock (現時)」。
    - 只有顯示名時：rename 為來源名，之後的任何讀取或變動皆沿用來源語意；
    - 兩者並存時：保留來源名，移除顯示名避免重複語意。
    """
    cols = list(df.columns)
    src_col = None
    disp_col = None
    for c in cols:
        if not isinstance(c, str):
            continue
        s = c.strip()
        if s == _ADJ_SAFETY_SOURCE_COL and src_col is None:
            src_col = c
        elif s == _ADJ_SAFETY_DISPLAY_COL and disp_col is None:
            disp_col = c
    if disp_col is not None and src_col is None:
        return df.rename(columns={disp_col: _ADJ_SAFETY_SOURCE_COL})
    if disp_col is not None and src_col is not None:
        return df.drop(columns=[disp_col])
    return df



def _drop_unnamed_empty_columns(df: pd.DataFrame) -> pd.DataFrame:
    """P0：移除 Excel 尾端全空的 Unnamed 欄，減少寬表記憶體與後續計算欄數。"""
    drop = [
        c for c in df.columns
        if isinstance(c, str) and c.strip().startswith("Unnamed")
        and pd.to_numeric(df[c], errors="coerce").isna().all()
        and df[c].fillna("").astype(str).str.strip().eq("").all()
    ]
    return df.drop(columns=drop) if drop else df



def _downcast_numeric_dtypes(df: pd.DataFrame) -> pd.DataFrame:
    """P0：整數欄降精度（int64→int8/16/32），不改值、不改欄名。

    刻意「不」降浮點精度：float64→float32 只有約 7 位有效數字，會靜默改值
    （例 43.85 → 43.849998），RAW 為稽核明細不容失真；整數降精度則為完全無損。
    """
    for col in df.columns:
        try:
            kind = df[col].dtype.kind
        except Exception:
            continue
        if kind == "i":
            df[col] = pd.to_numeric(df[col], downcast="integer")
    return df



def _is_low_memory_mode() -> bool:
    """是否啟用低記憶體模式（如 Render 免費版 512 MB 環境於後台設定 LOW_MEMORY_MODE=1）。
    未設定時為 False，維持 Railway／Streamlit Cloud／本機既有快取策略。"""
    return os.environ.get("LOW_MEMORY_MODE", "").strip().lower() in ("1", "true", "yes", "on")


def _intern_string_columns(df: pd.DataFrame) -> pd.DataFrame:
    """字串欄駐留（sys.intern）：讓重複字串共用同一 Python 物件以省記憶體。

    僅處理 dtype 為 object 且含字串的欄位，不改變 dtype、欄名與任何值（NaN／數字原樣保留），
    對既有計算與輸出完全透明。
    """
    if len(df) == 0:
        return df
    intern = sys.intern
    for col in df.columns:
        try:
            if df[col].dtype.kind != "O":
                continue
            arr = df[col].to_numpy(copy=False)
            # 先抽樣前 50 筆：不含任何 str（例如純日期物件或全空）即略過
            if not any(type(v) is str for v in arr[:50]):
                continue
            df[col] = pd.Series(
                [intern(v) if type(v) is str else v for v in arr],
                index=df.index,
                dtype=object,
            )
        except Exception:
            continue
    return df


def _optimize_input_dtypes(df: pd.DataFrame) -> pd.DataFrame:
    """P0：上傳後一次瘦身（去空欄＋整數降精度＋字串駐留），各模式共用，行為不變。"""
    df = _drop_unnamed_empty_columns(df)
    df = _downcast_numeric_dtypes(df)
    return _intern_string_columns(df)



def _reorder_raw_columns(df: pd.DataFrame) -> pd.DataFrame:
    available = set(df.columns)
    ordered: list[str] = []
    for name in RAW_COLUMN_ORDER_NAMES:
        resolved = _resolve_column_name(name, available)
        if resolved:
            ordered.append(resolved)
    trailing = [c for c in df.columns if c not in ordered]
    return df[ordered + trailing]



def validate_input(df: pd.DataFrame) -> list[str]:
    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    return missing



def _safe_sku_uncached(x):
    if pd.notna(x):
        try:
            return str(int(float(x)))
        except (ValueError, TypeError):
            return str(x)
    return x


_SAFE_SKU_CACHE_MAXSIZE = 30000 if _is_low_memory_mode() else 200000


@lru_cache(maxsize=_SAFE_SKU_CACHE_MAXSIZE)
def _safe_sku_cached(x):
    # lru_cache 要求參數可雜湊；SKU 正常為字串／數字／None，皆可雜湊。
    # 邏輯與 _safe_sku_uncached 完全一致，僅記憶化重複值。
    if pd.notna(x):
        try:
            return str(int(float(x)))
        except (ValueError, TypeError):
            return str(x)
    return x


def _clear_module_caches():
    """清除模組層級記憶體快取（供「🧹 釋放記憶體」按鈕呼叫）。"""
    _safe_sku_cached.cache_clear()


def _safe_sku(x):
    try:
        return _safe_sku_cached(x)
    except TypeError:
        # 不可雜湊輸入（如 list）退回非快取路徑，保證不中斷輸出
        return _safe_sku_uncached(x)



def _cached_safe_sku_series(s: pd.Series) -> pd.Series:
    """SKU 正規化快取版本：與 s.apply(_safe_sku) 完全等價，僅以不重複鍵減少重複轉換。

    同一 SKU 在多間店舖重複出現，快取命中率高；NaN 沿原值直接回傳，不入快取。
    """
    try:
        n = len(s)
    except Exception:
        return s
    if n == 0:
        return s
    try:
        arr = s.to_numpy(dtype=object, copy=False)
    except Exception:
        try:
            arr = list(s)
        except Exception:
            return s.apply(_safe_sku)
    cache: dict = {}
    out = [None] * n
    for i in range(n):
        v = arr[i]
        try:
            is_na = pd.isna(v)
        except Exception:
            is_na = False
        if is_na:
            out[i] = v
            continue
        try:
            key = v
            hash(key)
        except Exception:
            try:
                key = str(v)
            except Exception:
                out[i] = _safe_sku(v)
                continue
        hit = cache.get(key, None)
        if hit is None and key not in cache:
            hit = _safe_sku(v)
            cache[key] = hit
        out[i] = hit
    try:
        return pd.Series(out, index=s.index, dtype=object)
    except Exception:
        return pd.Series(out, index=s.index)



def _safe_numeric(series: pd.Series, default: float = 0.0) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(default)



def _safe_default_series(value, index):
    if len(index) == 0:
        return pd.Series(dtype='object')
    return pd.Series(value, index=index)


def _shop_blocked_qty_parts(df: pd.DataFrame) -> dict | None:
    """計算「Shop Blocked Qty (CM)」扣減所需的中間結果。

    回傳 None＝沒有此欄、缺少 Shop Stock Qty (CM)，或全部列皆無扣減（行為完全不變）。
    否則回傳 blocked／qty／net／value／new_value 等序列；只讀不修改 df。
    """
    if df is None or len(df) == 0:
        return None
    avail = set(df.columns)
    blocked_col = _resolve_column_name(_SHOP_BLOCKED_QTY_COLUMN, avail)
    qty_col = _resolve_column_name(_SHOP_STOCK_QTY_COLUMN, avail)
    if blocked_col is None or qty_col is None:
        return None

    blocked = pd.to_numeric(df[blocked_col], errors="coerce").fillna(0.0)
    blocked = blocked.where(blocked > 0, 0.0)
    if not bool((blocked > 0).any()):
        return None

    qty = pd.to_numeric(df[qty_col], errors="coerce").fillna(0.0)
    # 扣減後件數下限為 0；Blocked 大於現有件數屬來源資料異常，按 0 件計算（介面另行提示）
    net = (qty - blocked).clip(lower=0.0)

    value_col = _resolve_column_name(_SHOP_STOCK_VALUE_COLUMN, avail)
    value = None
    new_value = None
    if value_col is not None:
        value = pd.to_numeric(df[value_col], errors="coerce").fillna(0.0)
        positive = qty > 0
        ratio = pd.Series(1.0, index=df.index, dtype="float64")
        if bool(positive.any()):
            ratio.loc[positive] = (net.loc[positive] / qty.loc[positive]).clip(lower=0.0, upper=1.0)
        # 原件數為 0（或負數）時無法按比例分攤，Value 原樣保留，交由介面提示核對
        new_value = (value * ratio).where(positive, value)

    return {
        "blocked_col": blocked_col,
        "qty_col": qty_col,
        "value_col": value_col,
        "blocked": blocked,
        "qty": qty,
        "net": net,
        "value": value,
        "new_value": new_value,
    }


def _apply_shop_blocked_qty(df: pd.DataFrame) -> pd.DataFrame:
    """由 Shop Stock Qty (CM) 扣走 Shop Blocked Qty (CM)，並按比例調減 Shop Stock Value (CM)。

    直接修改傳入的 df（呼叫端須確保是本次計算專用的副本，例如清理後的新物件），
    避免 80 萬行寬表再複製一份。沒有可扣減的列時原樣回傳。
    Shop Blocked Qty (CM) 欄本身不改動，供使用者與 PowerBI 對帳。
    """
    parts = _shop_blocked_qty_parts(df)
    if parts is None:
        return df
    df[parts["qty_col"]] = parts["net"]
    if parts["value_col"] is not None:
        df[parts["value_col"]] = parts["new_value"]
    return df


def shop_blocked_qty_summary(df: pd.DataFrame) -> dict:
    """回傳 Shop Blocked Qty (CM) 的扣減概況，供上載後提示（只讀，不改動 df）。

    統計前先剔除尾部合計／註腳列、Buyer 空白與「117 - Marketing」列，
    與 `_clean_dataframe` 同一準則，避免 Total 列令件數與金額重複計算。

    - available：來源檔有 Shop Blocked Qty (CM) 欄（且有 Shop Stock Qty (CM)）；
    - rows：有安排退貨的列數；blocked_qty：待退件數合計；
    - value_available／value_deduction：有 Shop Stock Value (CM) 時，按比例調減的金額合計；
    - over_rows：Blocked 大於現有件數的異常列數（計算時按 0 件處理）。
    """
    info = {
        "available": False,
        "rows": 0,
        "blocked_qty": 0.0,
        "value_available": False,
        "value_deduction": 0.0,
        "over_rows": 0,
    }
    if df is None or len(df) == 0:
        return info
    if _resolve_column_name(_SHOP_BLOCKED_QTY_COLUMN, set(df.columns)) is None:
        return info
    info["available"] = True

    # 只統計明細列（與 _clean_dataframe 相同的剔除準則）
    df = df[~_footer_row_mask(df)]
    if "Buyer" in df.columns:
        df = df.dropna(subset=["Buyer"])
        df = df[df["Buyer"].astype(str).str.strip() != "117 - Marketing"]
    if len(df) == 0:
        return info

    parts = _shop_blocked_qty_parts(df)
    if parts is None:
        return info

    blocked = parts["blocked"]
    qty = parts["qty"]
    info["rows"] = int((blocked > 0).sum())
    info["blocked_qty"] = float(blocked.sum())
    info["over_rows"] = int(((blocked > qty) & (blocked > 0)).sum())
    if parts["value_col"] is not None:
        info["value_available"] = True
        diff = (parts["value"] - parts["new_value"]).clip(lower=0.0)
        info["value_deduction"] = float(diff[blocked > 0].sum())
    return info



def _normalize_ref_date(ref_date) -> datetime.date:
    """New SKU 參考日期正規化：None／缺值退回今天；datetime 取日期部分；
    字串經 `pd.to_datetime` 解析；其餘型別直接回傳錯誤。"""
    if ref_date is None:
        return datetime.date.today()
    if isinstance(ref_date, datetime.datetime):
        return ref_date.date()
    if isinstance(ref_date, datetime.date):
        return ref_date
    if isinstance(ref_date, pd.Timestamp):
        return ref_date.date()
    if isinstance(ref_date, str):
        parsed = pd.to_datetime(ref_date.strip(), errors="coerce")
        if pd.notna(parsed):
            return parsed.date()
    raise ValueError(f"參考日期「{ref_date}」無法解析為日期，請傳入 date 或 YYYY-MM-DD 字串。")



def _parse_launch_dates(launch_raw: pd.Series) -> pd.Series:
    """Launch Date 原始字串 → datetime（自動推斷 + 常見格式重試，無法解析為 NaT）。

    來源檔 Launch Date 常為 YYYYMMDD 數字（讀入後為 float，如 20260925.0）；
    第一輪解析維持原行為，未解析者再去除 float 尾綴以固定格式重試。
    """
    launch_txt = launch_raw.fillna("").astype(str).str.strip()
    launch_dt = pd.to_datetime(launch_txt, errors="coerce")
    if launch_dt.isna().any():
        still_na = launch_dt.isna()
        # 數字型 YYYYMMDD：去除 float 尾綴（'20260925.0' → '20260925'）後重試
        retry_txt = launch_txt.str.replace(r"^(\d{8})\.0+$", r"\1", regex=True)
        for fmt in ("%Y/%m/%d", "%d/%m/%Y", "%Y%m%d"):
            if not still_na.any():
                break
            retry = pd.to_datetime(retry_txt[still_na], errors="coerce", format=fmt)
            launch_dt[still_na] = retry
            still_na = launch_dt.isna()
    return launch_dt



def _ensure_list(val):
    if not isinstance(val, list):
        return [val]
    return val



def _extract_sku_desc(item_shop, site_code) -> str:
    if pd.isna(item_shop) or pd.isna(site_code):
        return ""

    item_text = str(item_shop).strip()
    site_text = str(site_code).strip()
    if not item_text or not site_text:
        return ""

    item_text = re.sub(r'^\([^)]+\)\s*', '', item_text)
    item_text = re.sub(r'^\d+\s*-\s*', '', item_text)

    marker = f"{site_text}-"
    idx = item_text.rfind(marker)
    if idx == -1:
        return ""

    return item_text[:idx].strip().strip(",，;；:： ")



def _compute_raw_extra_columns_impl(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    site_code = df.get("Site Code", _safe_default_series("", df.index)).fillna("").astype(str).str.strip()
    item_shop = df.get("Item_Shop", _safe_default_series("", df.index))
    # P0 全模式共用：以不重複鍵快取解析結果，避免同一店舖×品項重複執行正則；
    # 仍呼叫同一純量函數，輸出與逐列解析完全一致，僅減少重複計算。
    # 以 numpy 陣列一次性取值，避免逐列 .iloc 重建 Series。
    site_arr = site_code.to_numpy(dtype=object, copy=False)
    item_arr = item_shop.to_numpy(dtype=object, copy=False)
    cache_shop: dict[tuple, str] = {}
    cache_desc: dict[tuple, str] = {}
    shop_name: list[str] = ["" for _ in range(len(df))]
    sku_desc: list[str] = ["" for _ in range(len(df))]
    for i in range(len(df)):
        item_val = item_arr[i]
        site_val = site_arr[i]
        # 鍵以正規化字串計：_extract 內部一律 str(...).strip()，故等價字串可共用結果；
        # NaN 正規化為空字串，與 _extract 的 pd.isna→"" 語意一致。
        if pd.isna(item_val):
            item_key = ""
        else:
            try:
                item_key = str(item_val)
            except Exception:
                item_key = ""
        if pd.isna(site_val):
            site_key = ""
        else:
            site_key = str(site_val)
        key = (item_key, site_key)
        hit_shop = cache_shop.get(key)
        if hit_shop is None and key not in cache_shop:
            hit_shop = _extract_shop_name(item_val, site_val)
            cache_shop[key] = hit_shop
            hit_desc = _extract_sku_desc(item_val, site_val)
            cache_desc[key] = hit_desc
        else:
            hit_desc = cache_desc.get(key, "")
        shop_name[i] = hit_shop if hit_shop is not None else ""
        sku_desc[i] = hit_desc if hit_desc is not None else ""
    df["Shop Name"] = shop_name
    df["SKU Desc"] = sku_desc
    return df


def _cached_shop_names(item_shop: pd.Series, site_code: pd.Series) -> list[str]:
    """單欄 Shop Name 快取解析：與 _extract_shop_name 逐列呼叫完全等價，僅以不重複鍵減少正則次數。

    供各模式 By Shop／Top 明細等只須 Shop Name 的路徑共用，避免重複全表迴圈。
    """
    try:
        n = len(item_shop)
    except Exception:
        return []
    if n == 0:
        return []
    try:
        item_arr = item_shop.to_numpy(dtype=object, copy=False)
    except Exception:
        item_arr = list(item_shop)
    try:
        site_arr = site_code.to_numpy(dtype=object, copy=False)
    except Exception:
        site_arr = list(site_code)
    cache: dict[tuple, str] = {}
    out: list[str] = ["" for _ in range(n)]
    for i in range(n):
        item_val = item_arr[i]
        site_val = site_arr[i]
        if pd.isna(item_val):
            item_key = ""
        else:
            try:
                item_key = str(item_val)
            except Exception:
                item_key = ""
        if pd.isna(site_val):
            site_key = ""
        else:
            site_key = str(site_val)
        key = (item_key, site_key)
        hit = cache.get(key)
        if hit is None and key not in cache:
            hit = _extract_shop_name(item_val, site_val)
            cache[key] = hit
        out[i] = hit if hit is not None else ""
    return out



def _compute_raw_extra_columns(df: pd.DataFrame) -> pd.DataFrame:
    return _compute_raw_extra_columns_impl(df)



def _extract_shop_name(item_shop, site_code) -> str:
    if pd.isna(item_shop) or pd.isna(site_code):
        return ""

    item_text = str(item_shop).strip()
    site_text = str(site_code).strip()
    if not item_text or not site_text:
        return ""

    marker = f"{site_text}-"
    idx = item_text.rfind(marker)
    if idx == -1:
        pattern = rf"{re.escape(site_text)}-(.+)$"
        match = re.search(pattern, item_text)
        if not match:
            return ""
        shop_text = match.group(1)
    else:
        shop_text = item_text[idx + len(marker):]

    return shop_text.strip().strip(",，;；:：")



# 匯出工具在明細尾部追加的合計／註腳列：這些列的 Column A 通常是「Total」或「Applied filters: …」，
# 但其餘欄位仍可能帶有數值（例如全表庫存合計、最後一筆的 Site Code／SKU），
# 必須在任何統計前剔除，否則會被當成一間店舖／一個 SKU 計入。
# 品項欄只認純「Total」「Grand Total」（可帶冒號）與「Applied filters」，避免把
# 「Total Care 洗髮水」這類以 Total 開頭的商品名誤刪；Buyer 欄沿用原有寬鬆比對。
# 註：pandas Series.str.match 傳入已編譯正則時會忽略 IGNORECASE，
# 故此處以小寫比對實現不分大小寫，避免「Total」首字母大寫時漏剔除。
_FOOTER_TEXT_RE = r"^(?:grand\s+)?total\s*[:：]?\s*$|^applied\s+filters"


def _footer_row_mask(df: pd.DataFrame) -> pd.Series:
    """標記匯出檔尾部的合計／註腳列（True＝應剔除）。

    檢查 ``Buyer``、``Item_Shop`` 及表格第一欄（Excel Column A）：``Buyer`` 以
    「Total」／「Applied filters」開頭即剔除；品項欄與第一欄只認純合計值。
    第一欄的檢查不依賴欄名——匯出工具改掉第一欄標題（不再叫 Item_Shop）時
    仍能剔除；該欄為數值時不會命中。
    """
    mask = pd.Series(False, index=df.index, dtype=bool)
    if "Buyer" in df.columns:
        text = df["Buyer"].astype(str).str.strip().str.lower()
        mask = mask | text.str.startswith(("total", "applied filters"))
    _item_cols = ["Item_Shop"] if "Item_Shop" in df.columns else []
    if len(df.columns) and df.columns[0] not in set(_item_cols) | {"Buyer"}:
        _item_cols.append(df.columns[0])
    for col in _item_cols:
        text = df[col].astype(str).str.strip().str.lower()
        mask = mask | text.str.match(_FOOTER_TEXT_RE).fillna(False)
    return mask


def _valid_source_row_mask(df_input: pd.DataFrame) -> pd.Series:
    """有效明細列（True）：剔除尾部合計／註腳列、「117 - Marketing」列與 ``Buyer`` 空白列，
    與 ``_clean_dataframe`` 同一準則（不含使用者自選的 Shop Nature 篩選）。"""
    mask = _footer_row_mask(df_input)
    if "Buyer" in df_input.columns:
        buyer = df_input["Buyer"]
        mask = mask | buyer.isna()
        mask = mask | (buyer.astype(str).str.strip() == "117 - Marketing")
    return ~mask


def count_valid_source_rows(df_input: pd.DataFrame) -> tuple[int, int]:
    """回傳 (有效明細列數, 已剔除列數)，供介面顯示。

    有效＝剔除尾部合計／註腳列、「117 - Marketing」列與 ``Buyer`` 空白列後，
    與 ``_clean_dataframe`` 同一準則（不含使用者自選的 Shop Nature 篩選）。
    """
    total = len(df_input)
    if total == 0:
        return 0, 0
    valid = int(_valid_source_row_mask(df_input).sum())
    return valid, total - valid


def _clean_dataframe(
    df_input: pd.DataFrame,
    shop_natures: list[str] | None = None,
    progress_callback=None,
    apply_shop_blocked: bool = True,
) -> pd.DataFrame:
    """共用清理：剔除合計／註腳與 117 - Marketing 列，並按 Shop Nature 篩選。

    ``apply_shop_blocked=True``（預設）時，另由 Shop Stock Qty (CM) 扣走
    Shop Blocked Qty (CM) 並按比例調減 Shop Stock Value (CM)；
    已扣減過的資料再傳入時須設 False，避免重複扣減（見 transform_shop_simplify_site）。
    """
    df = _standardize_safety_column(df_input)
    # 先剔除尾部合計／註腳列，再處理 Buyer 空白列：Total 列的 Buyer 可能有值，
    # 只靠 dropna 不足以排除，且其餘欄位仍帶有全表合計數值
    df = df[~_footer_row_mask(df)]
    df = df.dropna(subset=["Buyer"])
    if progress_callback:
        progress_callback(0.1, "清理資料中...")
    df = df[df["Buyer"].astype(str).str.strip() != "117 - Marketing"]
    if shop_natures is not None and "Shop Nature" in df.columns:
        sn_col = df["Shop Nature"].fillna("").astype(str).str.strip().str.lower()
        mask = _safe_default_series(False, df.index)
        if "Tourist" in shop_natures:
            # 精確比對：'Non Tourist' 含 'tourist' 子字串，contains 會把 Non Tourist 誤當 Tourist
            mask |= sn_col == "tourist"
        if "Mix" in shop_natures:
            mask |= sn_col == "mix"
        if "Non Tourist" in shop_natures:
            # 非 Tourist/Mix 的其他值（如 'Other'）隨 Non Tourist 一併保留，
            # 與倍率邏輯一致（非 tourist/mix 一律套 default 倍率）
            is_tourist_or_mix = (sn_col == "tourist") | (sn_col == "mix")
            mask |= (sn_col != "") & ~is_tourist_or_mix
        df = df[mask]
    if apply_shop_blocked:
        # 此時 df 已由上述篩選成為新物件，可安全原地修改，無須再複製整張寬表
        df = _apply_shop_blocked_qty(df)
    return df



def _write_raw_sheet(ws, raw_df, progress_callback=None, progress_start=0.0, progress_end=0.3, columns=None):
    raw_df = _compute_raw_extra_columns(raw_df)
    raw_df = _reorder_raw_columns(raw_df)

    # 選擇性只輸出指定欄位（節省記憶體）
    if columns is not None:
        avail = [c for c in columns if c in raw_df.columns]
        raw_df = raw_df[avail]

    raw_cols = list(raw_df.columns)
    header_row = [_display_safety_header(c) for c in raw_cols]
    ws.append(header_row)

    total_raw = len(raw_df)
    if total_raw == 0:
        ws.auto_filter.ref = ws.dimensions
        _auto_width(ws)
        return
    # P0：數值欄預先四捨五入以減少逐格分支。
    # 註：必須用 Python 內建 round，不可改用 np.round／Series.round ——
    # numpy 採「縮放後 rint」法，於 .x5 進位邊界與 Python 的十進位正確捨入結果不同
    # （例 43.85、403.05），會使 RAW 輸出與拆分前不一致。
    # P0：只預處理 float 欄——整數欄 round(x, 1) 為恆等變換，交由下方逐列
    # append 迴圈統一處理即可，輸出完全不變。
    _round_cols = [
        c for c in raw_cols
        if pd.api.types.is_float_dtype(raw_df[c])
        and not pd.api.types.is_bool_dtype(raw_df[c])
    ]
    if _round_cols:
        raw_df = raw_df.copy()
        for c in _round_cols:
            try:
                raw_df[c] = pd.Series(
                    [None if pd.isna(v) else round(float(v), 1) for v in raw_df[c]],
                    index=raw_df.index, dtype="object",
                )
            except Exception:
                pass
    # P0：直接逐列 append，免除批次暫存串列的二次迴圈與峰值；
    # 仍保留非數值欄的逐格 isinstance 捨入與 pd.isna 判定，確保與原行為一致
    for i, row in enumerate(raw_df.itertuples(index=False, name=None)):
        ws.append([
            None if pd.isna(v)
            else (v if isinstance(v, str) or isinstance(v, bool)
                  else (round(float(v), 1) if isinstance(v, (int, float)) else v))
            for v in row
        ])
        if progress_callback and (i % 2000 == 0 or i == total_raw - 1):
            p = progress_start + (progress_end - progress_start) * ((i + 1) / total_raw)
            progress_callback(p, f"寫入 RAW ({i+1}/{total_raw})...")

    header_fill_raw = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    ncols = len(raw_cols)
    for col_idx in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True)
        cell.fill = header_fill_raw
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")

    ws.auto_filter.ref = ws.dimensions
    _auto_width(ws)



def _iter_header_rows(df: pd.DataFrame, headers: list[str]):
    """逐列回傳 header 順序的值（產生器），語意等價於 iterrows＋row.get(h)。

    P0 全模式共用：以 itertuples 取代 iterrows（後者每列重建 Series），
    缺欄回傳 None（與 Series.get 缺欄回 None＋後續 pd.isna→None 一致），
    值、順序、缺欄語意完全不變，僅減少逐列建造成本。
    """
    if df is None or len(df) == 0:
        return
    try:
        col_pos = {c: i for i, c in enumerate(df.columns)}
    except Exception:
        return
    idx_list = [col_pos.get(h, None) for h in headers]
    try:
        for tup in df.itertuples(index=False, name=None):
            yield tuple(tup[i] if i is not None else None for i in idx_list)
    except Exception:
        # 極端欄名導致 itertuples 失敗時退回 iterrows，保證不中斷輸出
        for _, row_data in df.iterrows():
            yield tuple(row_data.get(h) for h in headers)



def _write_raw_placeholder(ws, reason="已略過 RAW 明細（匯出選項：只匯出主表與摘要）"):
    """P0：略過 RAW 時仍保留同名工作表，維持表數契約，僅寫入一行說明。"""
    ws.append(["RAW"])
    ws.append([reason])
    ws.column_dimensions["A"].width = 60



def _write_metric_cards(ws, title, row1_metrics, row2_metrics, thin_border, desc_font, progress_callback=None, progress_pct=0.95, row3_metrics=None, row4_metrics=None, row5_metrics=None, row6_metrics=None, row7_metrics=None, row8_metrics=None):
    ws.merge_cells("A1:D1")
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = Font(bold=True, size=14, color="1E40AF")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    row_offsets = [(3, row1_metrics), (7, row2_metrics)]
    if row3_metrics:
        row_offsets.append((11, row3_metrics))
    if row4_metrics:
        row_offsets.append((15, row4_metrics))
    if row5_metrics:
        row_offsets.append((19, row5_metrics))
    if row6_metrics:
        row_offsets.append((23, row6_metrics))
    if row7_metrics:
        row_offsets.append((27, row7_metrics))
    if row8_metrics:
        row_offsets.append((31, row8_metrics))

    for row_offset, metrics in row_offsets:
        for i, (name, value, desc, color) in enumerate(metrics):
            col = i + 1
            tc = ws.cell(row=row_offset, column=col, value=name)
            tc.font = Font(bold=True, size=11, color="FFFFFF")
            tc.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            tc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            tc.border = thin_border
            vc = ws.cell(row=row_offset + 1, column=col, value=value)
            vc.font = Font(bold=True, size=20, color=color)
            vc.alignment = Alignment(horizontal="center", vertical="center")
            vc.number_format = "#,##0"
            vc.border = thin_border
            dc = ws.cell(row=row_offset + 2, column=col, value=desc)
            dc.font = desc_font
            dc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            dc.border = thin_border

    if progress_callback:
        progress_callback(progress_pct, "調整格式中...")
    _auto_width(ws)



def _auto_width(ws, min_width=8, max_width=50, sample_rows=200):
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0.0
        scan_end = min(ws.max_row, 1 + sample_rows)
        for row_idx in range(1, scan_end + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value is not None:
                s = str(cell.value)
                val_len = sum(2.0 if unicodedata.east_asian_width(c) in ("W", "F") else 1.0 for c in s)
                if val_len > max_len:
                    max_len = val_len
        adjusted = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[col_letter].width = adjusted



try:
    import streamlit as st
    # 必須限制快取大小與壽命 — 無 TTL/無 max_entries 時每次轉換都累積一份 DataFrame 拷貝，
    # 長時間運作的容器記憶體會持續增長且「釋放記憶體」按鈕前的執行間隔內無法自動回收
    # P0（單人使用）：由 4 份降為 1 份，TTL 縮短，減少常駐記憶體
    # v1.106.4：撤銷 v1.106.3 的 scope="session"，回復全域快取（行為同 v1.106.2）。原因：
    #   1) scope 由 Streamlit 1.53 起才提供，容器鎖在 1.52，import 時即以
    #      TypeError（CacheDataAPI.__call__() got an unexpected keyword argument）中斷，全站起不來；
    #   2) 即使版本支援，session-scoped 快取在 app 執行緒以外（單元測試、背景／非渲染流程）
    #      讀取會拋 StreamlitAPIException，風險遠大於多人先後上傳時互換該份快取的成本。
    # 多人同時使用如需減少重複計算，應改為調整 max_entries，而非改用 session scope。
    # v1.106.5：max_entries 由 1 調為 2 —— 只有一份時，兩位使用者先後上傳不同檔案會互相擠掉
    # 該份快取，令先後都要重算；兩份可讓最近兩個來源各自命中。代價是最多常駐兩份衍生欄位
    # 副本（每份以 pickled 大小計），故不再往上加：README 已記載 80 萬行 2 人同時執行約 5GB，
    # 三份以上容易觸發 OOM。大檔用完仍建議按「🧹 釋放記憶體」即時回收。
    _cache_max_entries = 1 if _is_low_memory_mode() else 2
    _cache_ttl = 300 if _is_low_memory_mode() else 1800
    _compute_raw_extra_columns_impl = st.cache_data(
        _compute_raw_extra_columns_impl,
        max_entries=_cache_max_entries,
        ttl=_cache_ttl,
    )
except ImportError:
    pass



def _nature_rate_arr(shop_nature, default_rate, tourist_rate, mix_rate):
    # Shop Nature → 每列 rate。必須精確比對：'Non Tourist' 含 'tourist' 子字串，
    # 用 contains 會把 Non Tourist 誤套 Tourist 倍率；其餘值（如 'Other'）歸 default。
    arr = np.full(len(shop_nature), default_rate)
    arr[shop_nature == "tourist"] = tourist_rate
    arr[shop_nature == "mix"] = mix_rate
    return arr



def _add_guide_image(ws, path, anchor="A1", width_px=900):
    """在「說明」工作表插入說明圖（錨點由呼叫端決定，一般放在文字段落之後）。

    缺檔、缺 Pillow 或任何繪圖錯誤時一律靜默略過並回傳 False，
    確保報告照常輸出（說明圖屬輔助資訊，不應令匯出失敗）。
    """
    try:
        from openpyxl.drawing.image import Image as XLImage
    except Exception:
        return False
    try:
        p = Path(path)
        if not p.is_absolute():
            p = Path(__file__).resolve().parent.parent / p
        if not p.is_file():
            return False
        img = XLImage(str(p))
        w0 = float(getattr(img, "width", 0) or 0)
        h0 = float(getattr(img, "height", 0) or 0)
        if w0 > 0 and h0 > 0:
            img.width = int(width_px)
            img.height = int(round(h0 * width_px / w0))
        ws.add_image(img, anchor)
        return True
    except Exception:
        return False


def _guide_image_rows(path, width_px, row_px=15.0):
    """估算說明圖佔用的列數（供多張圖順排；缺 Pillow 或讀不到尺寸時回 26 列）。"""
    try:
        from PIL import Image as _PILImage
        p = Path(path)
        if not p.is_absolute():
            p = Path(__file__).resolve().parent.parent / p
        with _PILImage.open(p) as im:
            w, h = im.size
        if not w:
            return 26
        return max(2, int(round(float(width_px) * (float(h) / float(w)) / float(row_px)))) + 2
    except Exception:
        return 26


def _write_guide_sheet(ws, *, title, subtitle, params, logic, sheet_rows, tips,
                       image=None, image_section=None, image_width_px=900,
                       images=None):
    """通用「說明」導讀表 writer：版面與 _write_hybrid_guide_sheet 相同。
    params: [(標籤, 內容)]；logic: [段落]；sheet_rows: [(工作表, 內容, 建議留意)]；tips: [段落]。
    image: 選填單張說明圖路徑（相對路徑以專案根目錄為基準），置於 ④ 之後另開一節；
    images: 選填多圖清單 [{"path", "section", "width_px"}]，排在 image 之後，
    每張圖之後按實際尺寸預留列高，令下一節標題不會壓在圖上。"""
    def _dw(text):
        # 顯示寬度估算（全形字元約 2、半形約 1），供換行高度估算
        return sum(2 if ord(ch) > 0x2E7F else 1 for ch in str(text))

    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 56
    ws.column_dimensions["C"].width = 66
    title_font = Font(size=15, bold=True, color="1A1A2E")
    sub_font = Font(size=9, color="6B7280", italic=True)
    section_fill = PatternFill("solid", start_color="0077A3")
    section_font = Font(size=11, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", start_color="E4EEF5")
    label_font = Font(size=10, bold=True)
    body_font = Font(size=10)
    wrap = Alignment(vertical="top", wrap_text=True)
    r = 1

    def _merged(text, font, height=None, fill=None):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(row=r, column=1, value=text)
        c.font = font
        c.alignment = Alignment(vertical="center", wrap_text=True)
        if fill:
            c.fill = fill
        ws.row_dimensions[r].height = height or 18
        r += 1

    def _sec(text):
        _merged(text, section_font, height=20, fill=section_fill)

    def _kv(label, value):
        nonlocal r
        ws.cell(row=r, column=1, value=label).font = label_font
        ws.cell(row=r, column=1).alignment = wrap
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c = ws.cell(row=r, column=2, value=value)
        c.font = body_font
        c.alignment = wrap
        lines = max(1, -(-_dw(value) // 110))
        ws.row_dimensions[r].height = 14 * lines + 6
        r += 1

    def _bullet(text):
        _kv("•", text)

    def _row3(a, b, c):
        nonlocal r
        for col, val, f in ((1, a, label_font), (2, b, body_font), (3, c, body_font)):
            cell = ws.cell(row=r, column=col, value=val)
            cell.font = f
            cell.alignment = wrap
        lines = max(1, -(-_dw(a) // 25), -(-_dw(b) // 54), -(-_dw(c) // 64))
        ws.row_dimensions[r].height = 14 * lines + 6
        r += 1

    _merged(title, title_font, height=26)
    _merged(subtitle, sub_font, height=16)

    _sec("① 本次執行參數（供核對）")
    for label, value in params:
        _kv(label, value)

    _sec("② 核心邏輯（這份報告怎樣算出來）")
    for text in logic:
        _bullet(text)

    _sec("③ 工作表導讀（先看哪一頁、應留意什麼）")
    for col, val in ((1, "工作表"), (2, "內容"), (3, "建議留意")):
        c = ws.cell(row=r, column=col, value=val)
        c.font = label_font
        c.fill = head_fill
        c.alignment = Alignment(vertical="center")
    ws.row_dimensions[r].height = 16
    r += 1
    for row in sheet_rows:
        _row3(*row)

    _sec("④ 實用提示")
    for text in tips:
        _bullet(text)

    _imgs = []
    if image:
        _imgs.append({
            "path": image,
            "section": image_section or "⑤ 計算邏輯圖",
            "width_px": image_width_px,
        })
    for _im in (images or []):
        if isinstance(_im, dict) and _im.get("path"):
            _imgs.append(_im)
    for _idx, _im in enumerate(_imgs):
        _sec(_im.get("section") or f"⑤ 說明圖（{_idx + 1}）")
        _w_px = int(_im.get("width_px", 900) or 900)
        _add_guide_image(ws, _im["path"], anchor=f"A{r}", width_px=_w_px)
        r += _guide_image_rows(_im["path"], _w_px)
