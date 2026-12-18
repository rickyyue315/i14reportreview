# -*- coding: utf-8 -*-
"""OpenRouter Decision Model（System One）客戶端與資料脫敏層。

定位與安全紅線（對齊 JEV_AI引入風險評估.md）：
1. **預設關閉（Opt-in）**：未勾選啟用時，本模組完全不被呼叫，0 資料外傳、0 費用。
2. **嚴格脫敏與自動英文化**：僅傳送純英文、匿名化之庫存與銷售比例摘要（如 ITEM_0001、
   純件數、周轉天數、走勢枚舉）；**絕不傳送** SKU 編號、品牌、商品名稱、Buyer、
   Site Code、店舖名稱、OM 姓名、金額／成本／毛利或供應商資料。
3. **只做策略路由、絕不做算數**：僅針對「D001 無貨且具可調供需」的 SKU 平行詢問
   3 條英文原子問題（情景 2 vs 情景 3、標準 vs 極致集中、是否推薦跨 OM），
   所有 Safety 底線、留 2 件、水位拉平、同 OM 優先與澳門 HD 守衛 100% 留在本機程式碼執行。
4. **免費失效自動備援與優雅降級**：
   - 預設模型：``perplexity/pplx-decider-v1.3:free``（首選免費）
   - 免費失效備援：``google/gemini-decision-1``（遇到 429 限速／404 下線／5xx 異常自動切換）
   - 其他支援：``perplexity/pplx-decider-flash-v1.2``、``typesafe/jev-1.14``、自訂 OpenRouter Model ID
   - 任何網路／金鑰／限速失敗一律自動降級回本機規則，絕不中斷報表產出。

零外部套件依賴（使用 Python 標準庫 ``urllib.request``），相容本機、Render.com 與 Streamlit Cloud。
"""
from __future__ import annotations

import hashlib
import json
import os
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Any

__all__ = [
    "OPENROUTER_DECISIONS_URL",
    "DECISION_MODEL_FREE_DEFAULT",
    "DECISION_MODEL_FALLBACK",
    "DECISION_MODEL_PPLX_FLASH",
    "DECISION_MODEL_JEV",
    "DECISION_MODEL_CUSTOM",
    "DECISION_MODEL_OPTIONS",
    "DECISION_MODEL_LABELS",
    "DECISION_MODEL_PRICING_PER_1M",
    "DEIDENTIFIED_ALLOWED_KEYS",
    "FORBIDDEN_SENSITIVE_KEYS",
    "resolve_openrouter_api_key",
    "has_openrouter_api_key",
    "build_deidentified_sku_state",
    "build_english_decision_questions",
    "parse_decision_response",
    "evaluate_skus_with_openrouter",
    "estimate_decision_cost_usd",
]

OPENROUTER_DECISIONS_URL = "https://openrouter.ai/api/alpha/decisions"

DECISION_MODEL_FREE_DEFAULT = "perplexity/pplx-decider-v1.3:free"
DECISION_MODEL_FALLBACK = "google/gemini-decision-1"
DECISION_MODEL_PPLX_FLASH = "perplexity/pplx-decider-flash-v1.2"
DECISION_MODEL_JEV = "typesafe/jev-1.14"
DECISION_MODEL_CUSTOM = "__custom__"

DECISION_MODEL_OPTIONS = [
    DECISION_MODEL_FREE_DEFAULT,
    DECISION_MODEL_FALLBACK,
    DECISION_MODEL_PPLX_FLASH,
    DECISION_MODEL_JEV,
    DECISION_MODEL_CUSTOM,
]

DECISION_MODEL_LABELS = {
    DECISION_MODEL_FREE_DEFAULT: "perplexity/pplx-decider-v1.3:free（首選免費・預設）",
    DECISION_MODEL_FALLBACK: "google/gemini-decision-1（免費失效自動改用／穩健備援）",
    DECISION_MODEL_PPLX_FLASH: "perplexity/pplx-decider-flash-v1.2（低成本高速）",
    DECISION_MODEL_JEV: "typesafe/jev-1.14（高精度信心校準）",
    DECISION_MODEL_CUSTOM: "自訂 OpenRouter Decision Model ID",
}

# 參考 Input 單價（USD / 1M input tokens；Output 皆為 $0）
DECISION_MODEL_PRICING_PER_1M = {
    DECISION_MODEL_FREE_DEFAULT: 0.0,
    DECISION_MODEL_FALLBACK: 0.02,
    DECISION_MODEL_PPLX_FLASH: 0.01,
    DECISION_MODEL_JEV: 0.042,
}

# 嚴格白名單：只允許下列匿名英文數值／枚舉欄位出境
DEIDENTIFIED_ALLOWED_KEYS = frozenset({
    "item_ref",
    "item_status",
    "category_bucket",
    "d001_net_stock_units",
    "d001_on_order_po_units",
    "has_d001_incoming_po",
    "total_rf_stock_units",
    "total_nd_stock_units",
    "total_rf_stores",
    "rf_stores_with_sales",
    "zero_sales_stores_with_stock",
    "zero_stock_active_demand_stores",
    "network_coverage_days",
    "sales_concentration_top3_pct",
    "sales_trend_3m",
    "has_new_launch_90d",
    "om_count_with_stock",
    "om_count_with_zero_stock_demand",
})

# 明確禁止外傳的敏感欄位（用於測試與自我稽核斷言）
FORBIDDEN_SENSITIVE_KEYS = frozenset({
    "SKU",
    "Brand",
    "Buyer",
    "SKU Desc",
    "Site Code",
    "Shop Name",
    "OM",
    "Vendor MC",
    "Supply Source",
    "Shop Stock Value (CM)",
    "Net Sales (CM - MTD)",
})


# ─── API Key 讀取（支援介面暫時輸入 → Render/環境變數 → Streamlit Secrets）────

def resolve_openrouter_api_key(explicit_key: str | None = None) -> str:
    """依序從介面輸入、環境變數（Render.com／本機）與 Streamlit Secrets 讀取 OpenRouter API Key。"""
    if explicit_key and str(explicit_key).strip():
        return str(explicit_key).strip()
    env_val = os.getenv("OPENROUTER_API_KEY", "").strip()
    if env_val:
        return env_val
    try:
        import streamlit as st

        if "OPENROUTER_API_KEY" in st.secrets:
            sec_val = str(st.secrets["OPENROUTER_API_KEY"]).strip()
            if sec_val:
                return sec_val
    except Exception:
        pass
    return ""


def has_openrouter_api_key(explicit_key: str | None = None) -> bool:
    return bool(resolve_openrouter_api_key(explicit_key))


# ─── 自動英文化與嚴格脫敏（零機密識別資料外傳）────────────────────────────────

def _normalize_item_status_en(raw_status: str) -> str:
    txt = str(raw_status or "").strip().lower()
    if not txt:
        return "unknown"
    if any(k in txt for k in ("discont", "phase", "obsolete", "clear", "stop", "delist", "停產", "清貨", "淘汰")):
        return "discontinued_or_clearance"
    if any(k in txt for k in ("season", "promo", "limit", "gift", "季節", "限定", "禮盒")):
        return "seasonal_or_limited"
    if any(k in txt for k in ("reg", "active", "normal", "carry", "常規", "正常")):
        return "regular_active"
    return "other"


def _normalize_category_bucket_en(raw_mch1: str) -> str:
    txt = str(raw_mch1 or "").strip().lower()
    if not txt:
        return "general"
    if any(k in txt for k in ("skin", "face", "mask", "護膚", "面部")):
        return "skincare"
    if any(k in txt for k in ("make", "cosmet", "lip", "eye", "彩妝")):
        return "makeup"
    if any(k in txt for k in ("frag", "perfum", "香氛", "香水")):
        return "fragrance"
    if any(k in txt for k in ("health", "suppl", "fit", "保健", "健康")):
        return "health_and_fitness"
    if any(k in txt for k in ("body", "hair", "personal", "bath", "身體", "頭髮", "個人護理")):
        return "personal_care"
    return "general"


def _compute_sales_trend_en(m2: float, m1: float, mtd: float) -> str:
    total = max(m2, 0.0) + max(m1, 0.0) + max(mtd, 0.0)
    if total <= 0:
        return "flat_or_zero"
    if m2 > 0 and m1 > 0:
        ratio = m1 / m2
        if ratio >= 1.25:
            return "growing"
        if ratio <= 0.75:
            return "declining"
        return "stable"
    if m2 <= 0 and (m1 > 0 or mtd > 0):
        return "growing"
    if m2 > 0 and m1 <= 0 and mtd <= 0:
        return "declining"
    return "stable"


def build_deidentified_sku_state(
    *,
    item_index: int,
    item_status: str = "",
    mch1: str = "",
    d001_net: int = 0,
    d001_po: int = 0,
    rf_rows: list[dict[str, Any]] | None = None,
    nd_rows: list[dict[str, Any]] | None = None,
    m2_total: float = 0.0,
    m1_total: float = 0.0,
    mtd_total: float = 0.0,
) -> dict[str, Any]:
    """將單個 SKU 轉化為 100% 脫敏、純英文之統計摘要 state（嚴格遵守白名單）。

    絕不包含 SKU 編號、品牌、商品名稱、Buyer、Site Code、店舖名稱、OM 姓名或任何金額／成本。
    """
    rf_rows = rf_rows or []
    nd_rows = nd_rows or []

    total_rf_stock = int(sum(int(r.get("net_stock", 0)) for r in rf_rows))
    total_rf_avail = int(sum(int(r.get("total_avail", 0)) for r in rf_rows))
    total_nd_stock = int(sum(int(r.get("net_stock", 0)) for r in nd_rows))
    total_daily = float(sum(float(r.get("daily_sales", 0.0)) for r in rf_rows))
    pool_avail = total_rf_avail + total_nd_stock
    cov_days = round(pool_avail / total_daily, 1) if total_daily > 0 else 999.0

    rf_with_sales = [r for r in rf_rows if float(r.get("sales", 0.0)) > 0]
    zero_sales_with_stock = sum(
        1 for r in (rf_rows + nd_rows)
        if float(r.get("sales", 0.0)) <= 0 and int(r.get("net_stock", 0)) > 0
    )
    zero_stock_demand = sum(
        1 for r in rf_rows
        if int(r.get("net_stock", 0)) == 0 and int(r.get("total_avail", 0)) == 0 and float(r.get("sales", 0.0)) > 0
    )

    # Top 3 店舖銷量集中度（%）
    total_sales = sum(float(r.get("sales", 0.0)) for r in rf_with_sales)
    if total_sales > 0:
        top3_sales = sum(sorted((float(r.get("sales", 0.0)) for r in rf_with_sales), reverse=True)[:3])
        top3_pct = round(top3_sales / total_sales * 100.0, 1)
    else:
        top3_pct = 0.0

    om_with_stock = len({
        r.get("om_key", "") for r in (rf_rows + nd_rows)
        if int(r.get("net_stock", 0)) > 0
    })
    om_with_zero_demand = len({
        r.get("om_key", "") for r in rf_rows
        if int(r.get("net_stock", 0)) == 0 and int(r.get("total_avail", 0)) == 0 and float(r.get("sales", 0.0)) > 0
    })
    has_new = any(bool(r.get("is_new", False)) for r in (rf_rows + nd_rows))

    state = {
        "item_ref": f"ITEM_{int(item_index):04d}",
        "item_status": _normalize_item_status_en(item_status),
        "category_bucket": _normalize_category_bucket_en(mch1),
        "d001_net_stock_units": int(max(0, d001_net)),
        "d001_on_order_po_units": int(max(0, d001_po)),
        "has_d001_incoming_po": bool(d001_po > 0),
        "total_rf_stock_units": total_rf_stock,
        "total_nd_stock_units": total_nd_stock,
        "total_rf_stores": len(rf_rows),
        "rf_stores_with_sales": len(rf_with_sales),
        "zero_sales_stores_with_stock": int(zero_sales_with_stock),
        "zero_stock_active_demand_stores": int(zero_stock_demand),
        "network_coverage_days": float(min(cov_days, 999.0)),
        "sales_concentration_top3_pct": float(top3_pct),
        "sales_trend_3m": _compute_sales_trend_en(m2_total, m1_total, mtd_total),
        "has_new_launch_90d": bool(has_new),
        "om_count_with_stock": int(om_with_stock),
        "om_count_with_zero_stock_demand": int(om_with_zero_demand),
    }
    # 白名單防呆：確保絕無多餘鍵流出
    return {k: state[k] for k in DEIDENTIFIED_ALLOWED_KEYS if k in state}


def build_english_decision_questions() -> dict[str, dict[str, Any]]:
    """建構三條英文原子化類型問題（英文準確度最高，對應 JEV 風險評估 R3 與 R6）。"""
    return {
        "oos_strategy": {
            "type": "choice",
            "instructions": (
                "The central warehouse (D001) is currently out of stock for this retail item. "
                "Decide whether store-to-store reallocation should balance stock evenly across active stores "
                "or concentrate inventory into top-selling stores."
            ),
            "criteria": {
                "balance": (
                    "Choose balanced redistribution when the item is regular/active, has incoming warehouse PO "
                    "or healthy network stock coverage (e.g. >= 10 days), and demand is spread across many stores."
                ),
                "concentrate": (
                    "Choose concentrated allocation when the item is discontinued/clearance/seasonal, "
                    "total remaining stock is scarce or low coverage (e.g. < 8 days), "
                    "or sales are heavily concentrated in top stores while many zero-sales stores hold stock."
                ),
            },
        },
        "concentrate_intensity": {
            "type": "choice",
            "instructions": (
                "If concentrated sales allocation is chosen, decide whether slow-moving stores should keep "
                "a small partial buffer (standard) or consolidate nearly all stock into core top stores (aggressive)."
            ),
            "criteria": {
                "standard": (
                    "Standard concentration: clear zero-sales and ultra-slow stores, while keeping a small "
                    "buffer in moderate slow-moving stores."
                ),
                "aggressive": (
                    "Aggressive concentration: severe scarcity, discontinued/end-of-life status, "
                    "or very high top-3 sales concentration (> 65%) requiring near-complete consolidation."
                ),
            },
        },
        "recommend_cross_om": {
            "type": "noul",
            "instructions": (
                "Is cross-region (cross-OM) transfer beyond same-OM strongly worthwhile for this item?"
            ),
            "criteria": {
                "true": (
                    "Multiple regions have zero-stock high-demand stores while surplus stock sits in other regions, "
                    "making cross-OM transfer high value."
                ),
                "false": (
                    "Demand and supply are mostly balanced locally or item velocity is too low to justify cross-OM logistics."
                ),
            },
        },
    }


# ─── 回應解析與 HTTP 呼叫 ──────────────────────────────────────────────────────

def _extract_choice(ans: dict[str, Any], valid_options: tuple[str, ...]) -> tuple[str | None, float]:
    probs = ans.get("probabilities") if isinstance(ans.get("probabilities"), dict) else {}
    chosen = ans.get("choice") or ans.get("value") or ans.get("answer")
    if chosen not in valid_options and probs:
        filtered: dict[str, float] = {}
        for k, v in probs.items():
            if k in valid_options:
                try:
                    filtered[k] = float(v)
                except (TypeError, ValueError):
                    continue
        if filtered:
            chosen = max(filtered, key=filtered.get)
    if chosen not in valid_options:
        return None, 0.0
    conf = ans.get("confidence")
    if conf is None and probs and chosen in probs:
        conf = probs[chosen]
    try:
        conf_f = max(0.0, min(1.0, float(conf))) if conf is not None else 0.0
    except (TypeError, ValueError):
        conf_f = 0.0
    return str(chosen), conf_f


def _extract_noul(ans: dict[str, Any]) -> tuple[bool | None, float]:
    raw_noul = ans.get("noul")
    probs = ans.get("probabilities") if isinstance(ans.get("probabilities"), dict) else {}
    prob_yes = None
    if isinstance(raw_noul, (int, float)) and not isinstance(raw_noul, bool):
        prob_yes = float(raw_noul)
    elif isinstance(raw_noul, bool):
        prob_yes = 1.0 if raw_noul else 0.0
    elif "true" in probs:
        try:
            prob_yes = float(probs["true"])
        except (TypeError, ValueError):
            prob_yes = None
    elif "yes" in probs:
        try:
            prob_yes = float(probs["yes"])
        except (TypeError, ValueError):
            prob_yes = None
    elif isinstance(ans.get("value"), bool):
        prob_yes = 1.0 if ans["value"] else 0.0
    if prob_yes is None:
        return None, 0.0
    prob_yes = max(0.0, min(1.0, prob_yes))
    conf = ans.get("confidence")
    if conf is None:
        conf_f = max(prob_yes, 1.0 - prob_yes)
    else:
        try:
            conf_f = max(0.0, min(1.0, float(conf)))
        except (TypeError, ValueError):
            conf_f = max(prob_yes, 1.0 - prob_yes)
    return bool(prob_yes >= 0.5), conf_f


def parse_decision_response(payload: dict[str, Any], requested_model: str) -> dict[str, Any]:
    """解析 OpenRouter /api/alpha/decisions 回應，統一正規化輸出結構。"""
    answers = payload.get("answers") or payload.get("results") or payload.get("decisions") or {}
    if not isinstance(answers, dict):
        answers = {}

    strat_ans = answers.get("oos_strategy") if isinstance(answers.get("oos_strategy"), dict) else {}
    int_ans = answers.get("concentrate_intensity") if isinstance(answers.get("concentrate_intensity"), dict) else {}
    cross_ans = answers.get("recommend_cross_om") if isinstance(answers.get("recommend_cross_om"), dict) else {}

    oos_strategy, oos_conf = _extract_choice(strat_ans, ("balance", "concentrate"))
    s3_intensity, s3_conf = _extract_choice(int_ans, ("standard", "aggressive"))
    cross_rec, cross_conf = _extract_noul(cross_ans)

    usage = payload.get("usage") if isinstance(payload.get("usage"), dict) else {}
    prompt_tokens = int(usage.get("prompt_tokens") or usage.get("input_tokens") or 0)
    actual_model = str(payload.get("model") or requested_model)

    return {
        "ok": oos_strategy is not None,
        "oos_strategy": oos_strategy,
        "oos_confidence": round(oos_conf, 4),
        "s3_intensity": s3_intensity,
        "s3_confidence": round(s3_conf, 4),
        "recommend_cross_om": cross_rec,
        "cross_om_confidence": round(cross_conf, 4),
        "model_used": actual_model,
        "prompt_tokens": prompt_tokens,
    }


def _post_openrouter_decision(
    *,
    api_key: str,
    model: str,
    state: dict[str, Any],
    questions: dict[str, dict[str, Any]],
    deny_data_collection: bool = True,
    timeout_sec: float = 20.0,
) -> dict[str, Any]:
    body: dict[str, Any] = {
        "model": model,
        "state": state,
        "questions": questions,
    }
    if deny_data_collection and not model.endswith(":free"):
        body["provider"] = {"data_collection": "deny"}

    data_bytes = json.dumps(body, ensure_ascii=True).encode("utf-8")
    req = urllib.request.Request(
        OPENROUTER_DECISIONS_URL,
        data=data_bytes,
        method="POST",
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://i14-report-review.local",
            "X-Title": "I14 Smart Reallocation",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout_sec) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
        return json.loads(raw)


def estimate_decision_cost_usd(prompt_tokens: int, model: str) -> float:
    price = DECISION_MODEL_PRICING_PER_1M.get(model, 0.02)
    return round((max(0, int(prompt_tokens)) / 1_000_000.0) * price, 6)


def evaluate_skus_with_openrouter(
    sku_states: dict[str, dict[str, Any]],
    *,
    api_key: str,
    model: str = DECISION_MODEL_FREE_DEFAULT,
    fallback_model: str | None = DECISION_MODEL_FALLBACK,
    confidence_threshold: float = 0.70,
    max_skus: int = 100,
    timeout_sec: float = 20.0,
    request_fn=None,
    progress_callback=None,
) -> tuple[dict[str, dict[str, Any]], dict[str, Any], list[str]]:
    """對指定 SKU 批次呼叫 OpenRouter Decision Model（含快取、節流、免費失效自動備援與降級）。

    ``request_fn`` 供單元測試注入 mock（簽名與 ``_post_openrouter_decision`` 相同）。
    回傳 ``(decisions_by_sku, ai_stats, warnings)``。
    """
    warnings: list[str] = []
    decisions: dict[str, dict[str, Any]] = {}
    ai_stats: dict[str, Any] = {
        "enabled": True,
        "requested_model": model,
        "fallback_model": fallback_model or "",
        "fallback_triggered": False,
        "evaluated_skus": 0,
        "applied_skus": 0,
        "low_confidence_skus": 0,
        "failed_skus": 0,
        "skipped_cap_skus": 0,
        "total_prompt_tokens": 0,
        "estimated_cost_usd": 0.0,
        "models_used": {},
    }

    if not sku_states:
        return decisions, ai_stats, warnings

    if not api_key or not str(api_key).strip():
        warnings.append("未偵測到 OPENROUTER_API_KEY（請於 Streamlit Secrets、Render 環境變數或介面填入）；本次已自動退回本機預設規則。")
        ai_stats["enabled"] = False
        return decisions, ai_stats, warnings

    cap = max(1, int(max_skus))
    ordered_skus = list(sku_states.keys())
    if len(ordered_skus) > cap:
        ai_stats["skipped_cap_skus"] = len(ordered_skus) - cap
        warnings.append(
            f"本次待評分之 D001 無貨 SKU 共 {len(ordered_skus):,} 個，已依單次上限只評分前 {cap:,} 個高影響 SKU，其餘沿用預設策略。"
        )
        ordered_skus = ordered_skus[:cap]

    questions = build_english_decision_questions()
    caller = request_fn or _post_openrouter_decision
    active_model = str(model).strip()
    is_free_primary = active_model.endswith(":free")
    can_fallback = bool(fallback_model and str(fallback_model).strip() and str(fallback_model).strip() != active_model)
    fallback_state = {"switched": False}
    cache: dict[str, dict[str, Any]] = {}

    def _call_one(sku: str) -> tuple[str, dict[str, Any] | None, str | None]:
        state = sku_states[sku]
        cur_model = str(fallback_model).strip() if (fallback_state["switched"] and can_fallback) else active_model
        def _make_cache_key(target_model: str) -> str:
            return hashlib.sha1(
                f"{target_model}:{json.dumps(state, sort_keys=True, ensure_ascii=True)}".encode("utf-8")
            ).hexdigest()

        cache_key = _make_cache_key(cur_model)
        if cache_key in cache:
            cached = dict(cache[cache_key])
            cached["from_cache"] = True
            return sku, cached, None

        def _attempt(target_model: str) -> dict[str, Any]:
            last_err: Exception | None = None
            for attempt_idx in range(2):
                try:
                    raw = caller(
                        api_key=api_key,
                        model=target_model,
                        state=state,
                        questions=questions,
                        deny_data_collection=True,
                        timeout_sec=timeout_sec,
                    )
                    return parse_decision_response(raw, target_model)
                except urllib.error.HTTPError as exc:
                    last_err = exc
                    # 429／5xx 短暫退避重試一次；401／402／404 直接拋出以便備援切換
                    if exc.code in (429, 500, 502, 503, 504) and attempt_idx == 0 and not target_model.endswith(":free"):
                        time.sleep(0.6)
                        continue
                    raise
                except Exception as exc:
                    last_err = exc
                    if attempt_idx == 0:
                        time.sleep(0.3)
                        continue
                    raise
            raise last_err or RuntimeError("Unknown OpenRouter error")

        try:
            parsed = _attempt(cur_model)
            cache[cache_key] = parsed
            return sku, parsed, None
        except Exception as err1:
            # 免費模型（或首選模型）失敗時自動切換至備援模型（預設 google/gemini-decision-1）
            if can_fallback and cur_model == active_model:
                fb_model = str(fallback_model).strip()
                fallback_state["switched"] = True
                try:
                    parsed_fb = _attempt(fb_model)
                    cache[_make_cache_key(fb_model)] = parsed_fb
                    return sku, parsed_fb, f"primary_failed_fallback:{err1}"
                except Exception as err2:
                    return sku, None, f"both_failed:{err1} / {err2}"
            return sku, None, str(err1)

    workers = 2 if is_free_primary else 5
    total_n = len(ordered_skus)
    done_n = 0
    error_samples: list[str] = []

    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(_call_one, sku): sku for sku in ordered_skus}
        for fut in as_completed(futures):
            sku, parsed, note = fut.result()
            done_n += 1
            if progress_callback and (done_n % 5 == 0 or done_n == total_n):
                progress_callback(done_n / max(total_n, 1), f"AI Decision Model 評分中（{done_n}/{total_n} SKU）...")

            if note and note.startswith("primary_failed_fallback:"):
                ai_stats["fallback_triggered"] = True

            if parsed and parsed.get("ok"):
                ai_stats["evaluated_skus"] += 1
                used_m = parsed["model_used"]
                ai_stats["models_used"][used_m] = ai_stats["models_used"].get(used_m, 0) + 1
                if not parsed.get("from_cache"):
                    pt = int(parsed.get("prompt_tokens", 0)) or 420
                    ai_stats["total_prompt_tokens"] += pt
                    ai_stats["estimated_cost_usd"] += estimate_decision_cost_usd(pt, used_m)

                applied = float(parsed["oos_confidence"]) >= float(confidence_threshold)
                parsed["applied"] = applied
                parsed["decision_source"] = (
                    f"AI高信心採納({used_m})" if applied else f"AI低信心待覆核({used_m})"
                )
                if applied:
                    ai_stats["applied_skus"] += 1
                else:
                    ai_stats["low_confidence_skus"] += 1
                decisions[sku] = parsed
            else:
                ai_stats["failed_skus"] += 1
                if note and len(error_samples) < 3:
                    error_samples.append(f"{sku}: {note}")

    ai_stats["estimated_cost_usd"] = round(float(ai_stats["estimated_cost_usd"]), 6)

    if ai_stats["fallback_triggered"]:
        warnings.append(
            f"免費／首選模型（{active_model}）遇限速或失效，已自動切換備援模型「{fallback_model}」繼續完成評分。"
        )
    if ai_stats["failed_skus"] > 0:
        sample_txt = "；".join(error_samples)
        warnings.append(
            f"有 {ai_stats['failed_skus']:,} 個 SKU 呼叫 OpenRouter 失敗，已自動降級沿用本機預設規則（例：{sample_txt}）。"
        )

    return decisions, ai_stats, warnings
