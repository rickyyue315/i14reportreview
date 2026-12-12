# -*- coding: utf-8 -*-
"""產生「智能情景調撥模式（Smart Reallocation）」三張教學圖解（輸出至 assets/）。

1. assets/smart_transfer_overview.png   — 共用基礎量、三大情景自動分流公式與雙軌（同 OM 優先）架構圖
2. assets/smart_transfer_waterfill.png  — 情景 1（守 Safety・在途計入底線）vs 情景 2（破 Safety・留 2 件）水位拉平視覺對比
3. assets/smart_transfer_examples.png   — 四大實戰虛擬範例（情景 1／情景 2／情景 3 標準集中／同跨 OM 與澳門 HD 限制）

所有範例均為 100% 虛擬示範數據，全部文字採香港書面語繁體中文。
執行方式：python scripts/make_smart_transfer_charts.py
"""
from __future__ import annotations

import os
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
from matplotlib import font_manager
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

for _f in ("msjh.ttc", "msjhbd.ttc", "mingliu.ttc"):
    _p = os.path.join(r"C:\Windows\Fonts", _f)
    if os.path.exists(_p):
        font_manager.fontManager.addfont(_p)
plt.rcParams["font.family"] = ["Microsoft JhengHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

REPO_ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = REPO_ROOT / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)

# 統一專業淺色配色
INK = "#0F172A"
SUB = "#475569"
MUTED = "#64748B"
LINE = "#CBD5E1"
BG = "#FFFFFF"

SKY = "#0284C7"
SKY_BG = "#F0F9FF"
SKY_BD = "#7DD3FC"

GREEN = "#059669"
GREEN_BG = "#ECFDF5"
GREEN_BD = "#6EE7B7"

PURPLE = "#7C3AED"
PURPLE_BG = "#F5F3FF"
PURPLE_BD = "#C4B5FD"

AMBER = "#D97706"
AMBER_BG = "#FFFBEB"
AMBER_BD = "#FCD34D"

RED = "#DC2626"
RED_BG = "#FEF2F2"
RED_BD = "#FCA5A5"

SLATE_BG = "#F8FAFC"


def _box(ax, x, y, w, h, fc, ec="none", lw=1.0, r=0.008, zorder=2):
    ax.add_patch(
        FancyBboxPatch(
            (x, y),
            w,
            h,
            boxstyle=f"round,pad=0,rounding_size={r}",
            facecolor=fc,
            edgecolor=ec,
            linewidth=lw,
            transform=ax.transAxes,
            zorder=zorder,
        )
    )


def _text(ax, x, y, s, size=10, color=INK, weight="normal", ha="left", va="center", ls=1.45, zorder=5):
    ax.text(
        x,
        y,
        s,
        fontsize=size,
        color=color,
        fontweight=weight,
        ha=ha,
        va=va,
        transform=ax.transAxes,
        linespacing=ls,
        zorder=zorder,
    )


def _arrow(ax, x1, y1, x2, y2, color="#64748B", lw=1.6, zorder=4):
    ax.add_patch(
        FancyArrowPatch(
            (x1, y1),
            (x2, y2),
            arrowstyle="-|>",
            mutation_scale=13,
            color=color,
            lw=lw,
            transform=ax.transAxes,
            shrinkA=0,
            shrinkB=0,
            zorder=zorder,
        )
    )


def _badge(ax, x, y, w, h, label, fc, tc="#FFFFFF", size=9.2, r=0.006):
    _box(ax, x, y, w, h, fc, r=r, zorder=4)
    _text(ax, x + w / 2, y + h / 2, label, size=size, color=tc, weight="bold", ha="center", va="center", zorder=6)


# ══════════════════════════════════════════════════════════════════════════════
# 圖 1：智能情景調撥總流程與公式一覽
# ══════════════════════════════════════════════════════════════════════════════

def build_overview_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 11.8), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor(BG)

    # 頂部標題帶
    _box(ax, 0.03, 0.915, 0.94, 0.068, SKY_BG, ec=SKY_BD, lw=1.2, r=0.01)
    _box(ax, 0.03, 0.915, 0.008, 0.068, SKY, r=0.004, zorder=3)
    _text(ax, 0.052, 0.960, "智能情景調撥模式（Smart Reallocation）— 總流程與核心公式圖解", size=18.5, color=INK, weight="bold")
    _text(
        ax,
        0.052,
        0.931,
        "按每個 SKU 的 D001 存量自動分流三大情景，並一次同步計算「純同 OM」與「跨 OM（同 OM 優先）」對照方案",
        size=10.2,
        color=SUB,
    )

    # ── 第一層：共用基礎量（5 個核心公式）────────────────────────────────────
    _badge(ax, 0.03, 0.870, 0.024, 0.028, "1", SKY, size=10.5)
    _text(ax, 0.062, 0.884, "共用基礎量定義（每個 Site Code × SKU 一列，預先自動扣減 Shop Blocked Qty）", size=12.0, weight="bold")

    cards_base = [
        ("可用淨庫存 N", "max(0, Shop Stock − Blocked)", "扣除已安排退貨鎖定件數", SKY, SKY_BG, SKY_BD),
        ("在途庫存 P", "On Order PO + Pending Receive", "納入在途補貨防重複調入", SKY, SKY_BG, SKY_BD),
        ("總可用庫存 A", "A = N + P", "情景 1 守 Safety 與接收缺口口徑", SKY, SKY_BG, SKY_BD),
        ("日均銷量 r", "Sold Qty (P90D) ÷ 90", "預設 90 日穩定口徑（可切近月）", AMBER, AMBER_BG, AMBER_BD),
        ("現時周轉天數 T", "T = A ÷ r", "r = 0 且 A > 0 視為無限大 (∞)", AMBER, AMBER_BG, AMBER_BD),
    ]
    cw = 0.180
    gap = 0.010
    for i, (title, formula, note, acc, bg, bd) in enumerate(cards_base):
        cx = 0.03 + i * (cw + gap)
        _box(ax, cx, 0.768, cw, 0.092, bg, ec=bd, lw=1.0, r=0.008)
        _box(ax, cx, 0.852, cw, 0.008, acc, r=0.003, zorder=3)
        _text(ax, cx + 0.010, 0.834, title, size=10.0, color=acc, weight="bold")
        _text(ax, cx + 0.010, 0.807, formula, size=8.8, color=INK, weight="bold")
        _text(ax, cx + 0.010, 0.783, note, size=7.8, color=SUB)

    # 分流閘門
    _arrow(ax, 0.50, 0.766, 0.50, 0.742, color=SKY, lw=1.8)
    _box(ax, 0.18, 0.692, 0.64, 0.048, "#EFF6FF", ec=SKY, lw=1.4, r=0.01)
    _text(
        ax,
        0.50,
        0.723,
        "步驟 2：按 SKU 檢視 D001 Net Stock Qty (CM) 與自訂門檻（預設 0 件）自動分流",
        size=10.6,
        color=SKY,
        weight="bold",
        ha="center",
    )
    _text(
        ax,
        0.50,
        0.703,
        "D001 > 門檻 → 情景 1（有貨）　｜　D001 ≤ 門檻 → 按用家策略進情景 2（平均分配）或情景 3（集中銷售）",
        size=8.9,
        color=SUB,
        ha="center",
    )

    # 三路箭頭
    _arrow(ax, 0.25, 0.690, 0.185, 0.658, color=SKY, lw=1.6)
    _arrow(ax, 0.50, 0.690, 0.500, 0.658, color=GREEN, lw=1.6)
    _arrow(ax, 0.75, 0.690, 0.815, 0.658, color=PURPLE, lw=1.6)

    # ── 第二層：三大情景詳解卡 ────────────────────────────────────────────────
    sc_w = 0.302
    sc_y = 0.312
    sc_h = 0.344

    # 情景 1 卡
    x1 = 0.03
    _box(ax, x1, sc_y, sc_w, sc_h, SKY_BG, ec=SKY_BD, lw=1.3, r=0.01)
    _badge(ax, x1 + 0.012, sc_y + sc_h - 0.038, sc_w - 0.024, 0.028, "情景 1：D001 有貨 — 嚴守 Safety 均衡調撥", SKY, size=9.6)
    _text(
        ax,
        x1 + 0.014,
        sc_y + sc_h - 0.058,
        "【目標】平抑店舖存貨落差，絕不觸發 SAP 自動返貨",
        size=8.6,
        color=SKY,
        weight="bold",
    )
    _text(
        ax,
        x1 + 0.014,
        sc_y + sc_h - 0.078,
        "• 均衡水位 Deq：\n"
        "  Deq = min(14 日, 全池可用庫存 ÷ 全池日均銷量)\n"
        "• ND 店（Tier 1）：Qout = N（全數轉出）\n"
        "• RF 來源（Tier 2，低銷多貨）：\n"
        "  保留底線 = max(Safety, ceil(r × Deq))\n"
        "  Qout = max(0, min(A − 保留底線, N))\n"
        "  ★ 在途計入底線：調後 (N + P − 轉出) ≥ Safety\n"
        "• 接收店（RF 有銷）：\n"
        "  Target = max(Safety, ceil(r × Deq))\n"
        "  Qneed = max(0, Target − A)\n"
        "• 分配：緊急 0 貨 → 周轉最短 → 水位拉平\n"
        "• 90 日零銷 RF：仍守 Safety，列待跟進建議轉 ND",
        size=8.4,
        color=INK,
        va="top",
        ls=1.56,
    )

    # 情景 2 卡
    x2 = 0.349
    _box(ax, x2, sc_y, sc_w, sc_h, GREEN_BG, ec=GREEN_BD, lw=1.3, r=0.01)
    _badge(ax, x2 + 0.012, sc_y + sc_h - 0.038, sc_w - 0.024, 0.028, "情景 2：D001 無貨 — 破 Safety 均衡調撥", GREEN, size=9.6)
    _text(
        ax,
        x2 + 0.014,
        sc_y + sc_h - 0.058,
        "【目標】倉庫無返貨來源，打破 Safety 水位拉平",
        size=8.6,
        color=GREEN,
        weight="bold",
    )
    _text(
        ax,
        x2 + 0.014,
        sc_y + sc_h - 0.078,
        "• 池內均衡水位 Deq：\n"
        "  Deq = min(30 日, 全池可用庫存 ÷ 全池日均銷量)\n"
        "• ND 店（Tier 1）：Qout = N（全數轉出）\n"
        "• 0 銷 RF（Tier 2，非新品）：預設全數轉出\n"
        "• 低銷多貨 RF（Tier 3，T > Deq × 1.2）：\n"
        "  保留底線 = max(2 件保底, ceil(r × Deq))\n"
        "  Qout = max(0, min(A − 保留底線, N))\n"
        "  ★ 容許跌破原 Safety，但預設保留 2 件陳列\n"
        "• 接收店（RF 有銷）：\n"
        "  Target = ceil(r × Deq)（0 貨店至少補 2 件）\n"
        "• 分配：緊急 0 貨 → 周轉最短 → 水位拉平\n"
        "• 若 D001 有在途 PO > 0：自動寫入風險提醒",
        size=8.4,
        color=INK,
        va="top",
        ls=1.56,
    )

    # 情景 3 卡
    x3 = 0.668
    _box(ax, x3, sc_y, sc_w, sc_h, PURPLE_BG, ec=PURPLE_BD, lw=1.3, r=0.01)
    _badge(ax, x3 + 0.012, sc_y + sc_h - 0.038, sc_w - 0.024, 0.028, "情景 3：D001 無貨 — 集中銷售調撥", PURPLE, size=9.6)
    _text(
        ax,
        x3 + 0.014,
        sc_y + sc_h - 0.058,
        "【目標】棄分散長尾，集中火力滿足高銷店舖",
        size=8.6,
        color=PURPLE,
        weight="bold",
    )
    _text(
        ax,
        x3 + 0.014,
        sc_y + sc_h - 0.078,
        "• 集中接收店數 K（銜接 transfer_rules）：\n"
        "  ≤3 件 1 間｜4-6 件 2 間｜10-30 件最多 5 間…\n"
        "• ND 店（Tier 1）：Qout = N（全數轉出）\n"
        "• 0 銷 RF（Tier 2，非新品）：全數轉出（留 0 件）\n"
        "• 低銷 RF（Tier 3，預設「標準集中」）：\n"
        "  - 極低銷 (銷量 ≤ 2 件)：全數轉出（留 0 件）\n"
        "  - 一般低銷：留 min(floor(Safety×50%), ceil(7r))\n"
        "  - 另可切換「極致集中」：非 Top K 一律全清\n"
        "• 接收店（Top K 高銷 RF）：\n"
        "  預設上限 max(Safety×2, ceil(30r), 3) − A\n"
        "• 可選 Tourist → Mix → Non Tourist 優先排序\n"
        "• 按銷量權重比例分配（大餘數法取整）",
        size=8.4,
        color=INK,
        va="top",
        ls=1.56,
    )

    # ── 第三層：雙軌同時計算（同 OM 優先）────────────────────────────────────
    _arrow(ax, 0.185, 0.310, 0.32, 0.278, color=SKY, lw=1.6)
    _arrow(ax, 0.500, 0.310, 0.50, 0.278, color=GREEN, lw=1.6)
    _arrow(ax, 0.815, 0.310, 0.68, 0.278, color=PURPLE, lw=1.6)

    _box(ax, 0.03, 0.118, 0.94, 0.158, SLATE_BG, ec=LINE, lw=1.2, r=0.01)
    _badge(ax, 0.044, 0.240, 0.024, 0.026, "3", INK, size=10.0)
    _text(ax, 0.076, 0.253, "雙軌同時計算引擎 — 方案 A（純同 OM）vs 方案 B（跨 OM・同 OM 優先）", size=11.5, weight="bold")

    # Phase 1 框
    _box(ax, 0.046, 0.132, 0.415, 0.096, "#E0F2FE", ec=SKY, lw=1.2, r=0.008)
    _text(ax, 0.060, 0.209, "方案 A：純同 OM 調撥（＝ 方案 B 的 Phase 1）", size=10.0, color=SKY, weight="bold")
    _text(
        ax,
        0.060,
        0.165,
        "• 只在同一個 SKU × 同一個 OM 內部配對（標記「同OM優先」）\n"
        "• 同 OM 能解決的需求一律於組內消化，不佔用其他 OM 資源\n"
        "• 計算出純同 OM 滿足率、每店剩餘缺口與剩餘可轉出量",
        size=8.3,
        color=INK,
        ls=1.48,
    )

    _arrow(ax, 0.464, 0.180, 0.505, 0.180, color=PURPLE, lw=2.0)
    _text(ax, 0.484, 0.200, "剩餘\n供需", size=7.8, color=PURPLE, weight="bold", ha="center")

    # Phase 2 框
    _box(ax, 0.508, 0.132, 0.446, 0.096, "#F3E8FF", ec=PURPLE, lw=1.2, r=0.008)
    _text(ax, 0.522, 0.209, "方案 B：跨 OM 調撥（Phase 1 ＋ Phase 2 跨組補足）", size=10.0, color=PURPLE, weight="bold")
    _text(
        ax,
        0.522,
        0.165,
        "• Phase 1 結果 100% 沿用方案 A（零衝突、完全可加總）\n"
        "• Phase 2 僅用剩餘可轉出量補足同 OM 缺口（標記「跨OM補足」）\n"
        "• 報表獨立抽出「跨OM增量明細」＋「OM 互調矩陣」方便審批",
        size=8.3,
        color=INK,
        ls=1.48,
    )

    # ── 第四層：五大硬性安全守衛 ──────────────────────────────────────────────
    _box(ax, 0.03, 0.026, 0.94, 0.078, RED_BG, ec=RED_BD, lw=1.2, r=0.01)
    _badge(ax, 0.044, 0.072, 0.135, 0.022, "五大硬性營運守衛", RED, size=8.8)
    _text(
        ax,
        0.190,
        0.083,
        "全程自動執行（含後處理單件／餘 1 件優化），確保零違規、零錯誤跨區搬運：",
        size=9.2,
        color=RED,
        weight="bold",
    )
    _text(
        ax,
        0.046,
        0.046,
        "① 澳門邊界：HD 店舖禁止調往香港（HA/HB/HC），Windy 只限 Windy 內部　｜　② 最高銷量保護：同 SKU 最高銷 RF 店不作轉出\n"
        "③ 單一角色守衛：同 SKU 不可同時轉出又接收；ND 與 0 銷店永不接收　｜　④ Cap Guard：情景 1 後處理絕不令總可用庫存跌破 Safety",
        size=8.3,
        color=INK,
        ls=1.55,
    )

    out_path = ASSETS_DIR / "smart_transfer_overview.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 2：情景 1（守 Safety・在途計入）vs 情景 2（破 Safety・留 2 件）水位拉平對比
# ══════════════════════════════════════════════════════════════════════════════

def build_waterfill_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 7.6), dpi=150)
    fig.patch.set_facecolor(BG)

    # 標題區
    ax_top = fig.add_axes([0, 0.87, 1, 0.13])
    ax_top.axis("off")
    _box(ax_top, 0.03, 0.14, 0.94, 0.76, SKY_BG, ec=SKY_BD, lw=1.2, r=0.04)
    _box(ax_top, 0.03, 0.14, 0.008, 0.76, SKY, r=0.02, zorder=3)
    _text(ax_top, 0.052, 0.66, "水位拉平（平均分配）視覺圖解：情景 1（D001 有貨）vs 情景 2（D001 無貨）", size=16.5, weight="bold")
    _text(
        ax_top,
        0.052,
        0.32,
        "左圖示範「在途計入底線＋平均分配」如何嚴防返貨；右圖示範「D001 無貨破 Safety 留 2 件」如何多釋放貨源救活缺貨高銷店",
        size=9.8,
        color=SUB,
    )

    # ── 左子圖：情景 1（D001 有貨：在途計入底線 ＋ 兩缺貨店平均分配）──────────
    ax1 = fig.add_axes([0.06, 0.16, 0.41, 0.62])
    stores1 = ["店 A（低銷）\nP90D=3｜Safety=6", "店 B（缺貨）\nP90D=90｜Safety=8", "店 C（缺貨）\nP90D=90｜Safety=8"]
    x_pos = [0, 1, 2]
    w = 0.34

    # 調前：店 A = 淨 11 + 在途 4 = 15 (Safety 6 -> 可轉 9；其中給 B 5 件、C 4 件或均分)
    # 為了與教學範例數字完全一致：店 A 淨 10 + 在途 4 = 總可用 14，Safety = 6 -> 可轉出 = 14 - 6 = 8 件 -> B 得 4、C 得 4！
    before_net = [10, 0, 0]
    before_pen = [4, 0, 0]
    after_net = [2, 4, 4]
    after_pen = [4, 0, 0]

    # 調前柱（疊加淨＋在途）
    b1_net = ax1.bar([p - w / 2 for p in x_pos], before_net, width=w, color="#93C5FD", edgecolor="#2563EB", linewidth=1.0, label="調前：可用淨庫存 N")
    b1_pen = ax1.bar([p - w / 2 for p in x_pos], before_pen, width=w, bottom=before_net, color="#FDE68A", edgecolor="#D97706", linewidth=1.0, hatch="//", label="在途庫存 P（計入底線）")
    # 調後柱（疊加淨＋在途）
    a1_net = ax1.bar([p + w / 2 for p in x_pos], after_net, width=w, color="#0284C7", edgecolor="#075985", linewidth=1.0, label="調後：可用淨庫存")
    ax1.bar([p + w / 2 for p in x_pos], after_pen, width=w, bottom=after_net, color="#FDE68A", edgecolor="#D97706", linewidth=1.0, hatch="//")

    # 店 A Safety 紅虛線（標籤放於右側空白處，零重疊）
    ax1.plot([-0.42, 0.44], [6, 6], color=RED, linestyle="--", linewidth=2.0, label="店 A Safety 底線 = 6 件")
    ax1.annotate(
        "Safety = 6\n(不可跌破)",
        xy=(0.43, 6.0),
        xytext=(0.56, 7.6),
        color=RED,
        fontsize=8.3,
        fontweight="bold",
        ha="left",
        va="center",
        arrowprops={"arrowstyle": "->", "color": RED, "lw": 1.2},
    )

    # 標註數值
    ax1.text(-w / 2, 14.35, "總 14\n(淨10+在途4)", ha="center", va="bottom", fontsize=8.3, color=INK, fontweight="bold")
    ax1.text(w / 2, 6.35, "總 6\n(淨2+在途4)", ha="center", va="bottom", fontsize=8.3, color=SKY, fontweight="bold")
    ax1.text(1 - w / 2, 0.3, "0", ha="center", va="bottom", fontsize=8.5, color=RED, fontweight="bold")
    ax1.text(1 + w / 2, 4.3, "+4 件\n(4 日)", ha="center", va="bottom", fontsize=8.6, color=SKY, fontweight="bold")
    ax1.text(2 - w / 2, 0.3, "0", ha="center", va="bottom", fontsize=8.5, color=RED, fontweight="bold")
    ax1.text(2 + w / 2, 4.3, "+4 件\n(4 日)", ha="center", va="bottom", fontsize=8.6, color=SKY, fontweight="bold")

    ax1.set_xticks(x_pos)
    ax1.set_xticklabels(stores1, fontsize=8.8)
    ax1.set_ylabel("庫存件數（件）", fontsize=9.5, color=INK, fontweight="bold")
    ax1.set_ylim(0, 17.8)
    ax1.set_title("情景 1：D001 有貨 — 嚴守 Safety（在途計入）＋ 水位拉平", fontsize=11.0, color=SKY, fontweight="bold", pad=10)
    ax1.grid(axis="y", linestyle=":", alpha=0.55)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper right", fontsize=8.0, frameon=True, facecolor="white", edgecolor=LINE)

    # 左下說明帶
    ax_note1 = fig.add_axes([0.04, 0.02, 0.44, 0.09])
    ax_note1.axis("off")
    _box(ax_note1, 0, 0, 1, 1, SKY_BG, ec=SKY_BD, lw=1.0, r=0.06)
    _text(
        ax_note1,
        0.025,
        0.52,
        "★ 重點：店 A 總可用 14 − Safety 6 = 轉出 8 件（調後淨 2 + 在途 4 = 6 ≥ Safety，不觸發返貨）。\n"
        "★ 水位拉平：轉出的 8 件平均分予同為 0 貨的店 B（+4 件）與店 C（+4 件），而非全塞給店 B。",
        size=8.4,
        color=INK,
    )

    # ── 右子圖：情景 2（D001 無貨：破 Safety 但保留 2 件保底）──────────────────
    ax2 = fig.add_axes([0.55, 0.16, 0.41, 0.62])
    stores2 = ["店 A（低銷）\nP90D=9｜原Safety=8", "店 B（缺貨高銷）\nP90D=90｜原Safety=8", "店 C（缺貨高銷）\nP90D=90｜原Safety=8"]
    b2 = [10, 0, 0]
    # 情景 1 只能轉 10-8=2 件；情景 2 破 Safety 但留 2 件保底 -> 轉出 8 件！平均給 B +4、C +4
    a2_s1 = [8, 2, 0]
    a2_s2 = [2, 4, 4]

    ax2.bar([p - w for p in x_pos], b2, width=w * 0.88, color="#CBD5E1", edgecolor="#64748B", linewidth=1.0, label="調前庫存")
    ax2.bar(x_pos, a2_s1, width=w * 0.88, color="#93C5FD", edgecolor="#2563EB", linewidth=1.0, alpha=0.75, label="若按情景 1（守 Safety=8，只釋出 2 件）")
    ax2.bar([p + w for p in x_pos], a2_s2, width=w * 0.88, color="#10B981", edgecolor="#065F46", linewidth=1.0, label="情景 2 破 Safety（留 2 件保底，釋出 8 件！）")

    # Safety 線與 2 件保底線（清晰分離，零重疊）
    ax2.plot([-0.46, 0.46], [8, 8], color=RED, linestyle="--", linewidth=1.7)
    ax2.annotate(
        "原 Safety = 8 (已解除)",
        xy=(0.44, 8.0),
        xytext=(0.54, 9.2),
        color=RED,
        fontsize=8.2,
        fontweight="bold",
        ha="left",
        va="center",
        arrowprops={"arrowstyle": "->", "color": RED, "lw": 1.2},
    )
    ax2.plot([-0.46, 0.46], [2, 2], color=GREEN, linestyle="-.", linewidth=1.8, label="最低陳列保底 = 2 件")

    ax2.text(-w, 10.3, "10", ha="center", va="bottom", fontsize=8.5, color=SUB, fontweight="bold")
    ax2.text(0, 8.3, "8", ha="center", va="bottom", fontsize=8.3, color="#2563EB", fontweight="bold")
    ax2.text(w, 2.35, "留 2 件\n(保底)", ha="center", va="bottom", fontsize=8.4, color=GREEN, fontweight="bold")
    ax2.text(1, 2.25, "+2", ha="center", va="bottom", fontsize=8.2, color="#2563EB")
    ax2.text(1 + w, 4.3, "+4 件\n(救活)", ha="center", va="bottom", fontsize=8.6, color=GREEN, fontweight="bold")
    ax2.text(2 + w, 4.3, "+4 件\n(救活)", ha="center", va="bottom", fontsize=8.6, color=GREEN, fontweight="bold")
    ax2.text(2, 0.3, "0", ha="center", va="bottom", fontsize=8.2, color="#2563EB")

    ax2.set_xticks(x_pos)
    ax2.set_xticklabels(stores2, fontsize=8.8)
    ax2.set_ylabel("庫存件數（件）", fontsize=9.5, color=INK, fontweight="bold")
    ax2.set_ylim(0, 14.5)
    ax2.set_title("情景 2：D001 無貨 — 破 Safety 留 2 件保底 vs 情景 1 對照", fontsize=11.0, color=GREEN, fontweight="bold", pad=10)
    ax2.grid(axis="y", linestyle=":", alpha=0.55)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper right", fontsize=7.9, frameon=True, facecolor="white", edgecolor=LINE)

    # 右下說明帶
    ax_note2 = fig.add_axes([0.52, 0.02, 0.45, 0.09])
    ax_note2.axis("off")
    _box(ax_note2, 0, 0, 1, 1, GREEN_BG, ec=GREEN_BD, lw=1.0, r=0.06)
    _text(
        ax_note2,
        0.025,
        0.52,
        "★ 對比成效：D001 無貨時不會返貨，打破 Safety=8 並保留 2 件陳列，釋放量由 2 件暴增至 8 件！\n"
        "★ 店 B 與店 C 同時由 0 貨救回至各 4 件（周轉同為 4 日），店 A 仍留 2 件維持正常陳列與銷售。",
        size=8.4,
        color=INK,
    )

    out_path = ASSETS_DIR / "smart_transfer_waterfill.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 3：四大實戰範例速查卡（含情景 1／2／3 及雙軌同跨 OM＋澳門 HD 邊界）
# ══════════════════════════════════════════════════════════════════════════════

def build_examples_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 10.6), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor(BG)

    # 頂部標題帶
    _box(ax, 0.03, 0.912, 0.94, 0.068, PURPLE_BG, ec=PURPLE_BD, lw=1.2, r=0.01)
    _box(ax, 0.03, 0.912, 0.008, 0.068, PURPLE, r=0.004, zorder=3)
    _text(ax, 0.052, 0.958, "四大實戰計算範例速查（100% 虛擬示範數據）", size=18.0, weight="bold")
    _text(
        ax,
        0.052,
        0.928,
        "逐個拆解情景 1（在途計入守 Safety）、情景 2（破 Safety 留 2 件）、情景 3（標準集中銷售）及「同 OM 優先 → 跨 OM → 澳門 HD 限制」",
        size=9.8,
        color=SUB,
    )

    def _draw_card(x, y, w, h, badge_txt, title, acc, bg, bd, body_lines, result_txt):
        _box(ax, x, y, w, h, bg, ec=bd, lw=1.3, r=0.01)
        _badge(ax, x + 0.012, y + h - 0.036, 0.125, 0.026, badge_txt, acc, size=8.8)
        _text(ax, x + 0.148, y + h - 0.023, title, size=10.5, color=INK, weight="bold")
        _text(
            ax,
            x + 0.014,
            y + h - 0.056,
            "\n".join(body_lines),
            size=8.45,
            color=INK,
            va="top",
            ls=1.52,
        )
        # 底部結論條
        _box(ax, x + 0.012, y + 0.012, w - 0.024, 0.056, "#FFFFFF", ec=acc, lw=1.1, r=0.007, zorder=3)
        _text(ax, x + 0.022, y + 0.040, result_txt, size=8.4, color=acc, weight="bold", ls=1.38)

    cw, ch = 0.458, 0.422

    # 範例 A：情景 1
    _draw_card(
        0.03,
        0.470,
        cw,
        ch,
        "範例 A｜情景 1",
        "D001 有貨（50 件）— 在途計入底線防返貨",
        SKY,
        SKY_BG,
        SKY_BD,
        [
            "【虛擬 SKU-101】D001 淨庫存 = 50 件（> 門檻 0 → 自動進情景 1）",
            "• 店 HA01（IVY｜RF 低銷）：淨 5 ＋ 在途 4 ＝ 總可用 9｜Safety = 6｜P90D = 3",
            "• 店 HA02（IVY｜RF 高銷）：淨 0 ＋ 在途 0 ＝ 總可用 0｜Safety = 6｜P90D = 90",
            "",
            "【逐步運算】",
            "1. 均衡水位 Deq = min(14, (9+0) ÷ (0.033+1.0)) = 8.7 日",
            "2. 店 HA01 保留底線 = max(Safety 6, ceil(0.033×8.7)=1) = 6 件",
            "3. 店 HA01 可轉出量 = min(總可用 9 − 底線 6, 淨庫存 5) = 3 件",
            "4. 店 HA02 需求目標 = max(Safety 6, ceil(1.0×8.7)=9) = 9 件",
            "5. 配對結果：HA01 → HA02 轉出 3 件（同OM優先）",
        ],
        "✓ 驗收：HA01 調後淨 2 + 在途 4 = 總可用 6 ≥ Safety 6（絕不觸發返貨！）\n"
        "✓ 若 HA01 另為 90 日 0 銷 RF，仍守 Safety=6，並自動列入待跟進建議轉 ND。",
    )

    # 範例 B：情景 2
    _draw_card(
        0.512,
        0.470,
        cw,
        ch,
        "範例 B｜情景 2",
        "D001 無貨（0 件）— 破 Safety 留 2 件均衡",
        GREEN,
        GREEN_BG,
        GREEN_BD,
        [
            "【虛擬 SKU-202】D001 = 0 件（在途 PO = 20 件）＋ 策略「平均分配」",
            "• 店 HA01（IVY｜RF 低銷）：淨 10｜Safety = 8｜P90D = 9（日均 0.1）",
            "• 店 HA02（IVY｜RF 高銷）：淨 0 ｜Safety = 10｜P90D = 90（日均 1.0）",
            "• 店 HA03（IVY｜RF 高銷）：淨 0 ｜Safety = 10｜P90D = 90（日均 1.0）",
            "",
            "【逐步運算】",
            "1. 全池均衡水位 Deq = min(30, 10 ÷ 2.1) = 4.76 日",
            "2. HA01 周轉 100 日 > 4.76×1.2 → 破 Safety！保留 = max(2 件, ceil(0.48)=1) = 2 件",
            "3. HA01 可轉出 = 10 − 2 = 8 件（比情景 1 守 Safety 的 2 件多釋放 4 倍！）",
            "4. 水位拉平分配：HA02 得 4 件（4 日）、HA03 得 4 件（4 日）",
        ],
        "✓ 驗收：HA01 調後留 2 件維持陳列；HA02 與 HA03 同時救活且周轉拉平！\n"
        "✓ 系統自動於「待跟進清單」加註 D001 有在途 PO 20 件，提醒到貨後留意。",
    )

    # 範例 C：情景 3
    _draw_card(
        0.03,
        0.026,
        cw,
        ch,
        "範例 C｜情景 3",
        "D001 無貨（0 件）— 標準集中銷售模式",
        PURPLE,
        PURPLE_BG,
        PURPLE_BD,
        [
            "【虛擬 SKU-303】D001 = 0 件 ＋ 策略「集中銷售（預設：標準集中）」",
            "• 店 HA01（RF 零銷）：淨 5｜P90D = 0（非新品）→ Tier 2 全數轉出 5 件",
            "• 店 HA02（RF 極低銷）：淨 4｜P90D = 2（≤2 件）→ Tier 3 全數轉出 4 件",
            "• 店 HA03（RF 一般低銷）：淨 7｜Safety = 6｜P90D = 9 → 留 min(3, 1)=1 件，轉出 6 件",
            "• 高銷接收主力：HB01（P90D=180，淨 2）、HB02（P90D=120，淨 1）",
            "",
            "【逐步運算】",
            "1. 合計動員可轉出 5 + 4 + 6 = 15 件（零散店全數集中釋放）",
            "2. 銜接 transfer_rules 選店集中予 Top 高銷店（避免 1 件碎片分散）",
            "3. 依銷量比例（180 : 120 = 60% : 40%）分配 → HB01 收 9 件、HB02 收 6 件",
        ],
        "✓ 驗收：無銷店 0 保留全清、低銷店大幅集中，高銷主力即時補滿衝刺銷量！\n"
        "✓ 如需更激進（除 Top K 外全部清零），介面可一鍵切換為「極致集中」。",
    )

    # 範例 D：雙軌同跨 OM + 澳門 HD 守衛
    _draw_card(
        0.512,
        0.026,
        cw,
        ch,
        "範例 D｜雙軌＋守衛",
        "同 OM 優先 → 跨 OM 補足 ＋ 澳門 HD 限制",
        AMBER,
        AMBER_BG,
        AMBER_BD,
        [
            "【虛擬 SKU-404】一次同步跑出方案 A（純同 OM）與方案 B（跨 OM・同 OM 優先）",
            "• 香港 HA01（IVY｜ND）：淨 10 件（可全出）",
            "• 香港 HA02（IVY｜RF）：缺 4 件　｜　香港 HB01（EVA｜RF）：缺 6 件",
            "• 澳門 HD02（Windy｜ND）：淨 20 件｜澳門 HD03（Windy｜RF）：缺 5 件",
            "• 香港 HC05（Candy｜RF）：缺 15 件（同 OM 無貨源）",
            "",
            "【兩階段水位配對結果】",
            "• Phase 1（＝方案 A 純同 OM）：HA01→HA02 4 件；HD02→HD03 5 件（合計 9 件）",
            "• Phase 2（跨 OM 增量）：HA01 餘 6 件 → 跨組補足 EVA HB01（+6 件）",
            "• 澳門守衛攔截：HD02 餘 15 件不可跨往香港 HC05（保留原店，0 違規跨關！）",
        ],
        "✓ 方案 A（純同 OM）= 9 件｜方案 B（跨 OM・同 OM 優先）= 15 件（跨 OM 增量 +6 件）\n"
        "✓ Phase 1 與方案 A 100% 一致；HD02 → 香港 HC05 被硬性守衛自動阻擋。",
    )

    out_path = ASSETS_DIR / "smart_transfer_examples.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 4：OpenRouter AI Decision Model 決策原理與「資料不外洩」五層防護圖解
# ══════════════════════════════════════════════════════════════════════════════

def build_ai_decision_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 11.4), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor(BG)

    # 頂部標題帶
    _box(ax, 0.03, 0.916, 0.94, 0.066, SKY_BG, ec=SKY_BD, lw=1.2, r=0.01)
    _box(ax, 0.03, 0.916, 0.008, 0.066, SKY, r=0.004, zorder=3)
    _text(ax, 0.052, 0.960, "OpenRouter AI Decision Model — 決策原理與「資料不外洩」架構圖解", size=18.0, weight="bold")
    _text(
        ax,
        0.052,
        0.931,
        "用家可自選開關（預設關閉）；開啟時全自動脫敏並轉成英文發問，AI 只做「策略選型」，全部算數與守衛 100% 留在本機",
        size=9.9,
        color=SUB,
    )

    # ── 區塊 ①：資料不外洩原理（本機保留 vs 出境匿名英文摘要）──────────────
    _badge(ax, 0.03, 0.874, 0.024, 0.026, "1", RED, size=10.2)
    _text(ax, 0.062, 0.887, "為何公司敏感資料不會外洩？—— 嚴格白名單脫敏與自動英文化隔離層", size=12.0, weight="bold")

    # 左框：絕不外傳（紅框）
    _box(ax, 0.03, 0.650, 0.445, 0.214, RED_BG, ec=RED_BD, lw=1.3, r=0.01)
    _badge(ax, 0.044, 0.830, 0.215, 0.024, "■ 100% 留在本機・絕不傳送", RED, size=8.9)
    _text(ax, 0.268, 0.842, "所有識別與商業機密欄位全面剝離", size=8.8, color=RED, weight="bold")
    _text(
        ax,
        0.046,
        0.812,
        "✗  SKU 編號（如 110940603001）— 以 ITEM_0001 匿名代號取代\n"
        "✗  品牌（Brand）與商品名稱（SKU Desc）— 完全不傳送\n"
        "✗  採購員姓名（Buyer）與供應商（Vendor MC / Supply Source）\n"
        "✗  店舖代號（Site Code）、店名（Shop Name）與 OM 主管姓名\n"
        "✗  任何金額、成本、售價、毛利（Shop Stock Value / Net Sales）\n"
        "✗  OpenRouter API Key 只存於 Streamlit Secrets／Render 環境變數\n"
        "★  即使有人攔截封包，也無法反推出公司、品牌、貨品或單價！",
        size=8.45,
        color=INK,
        va="top",
        ls=1.55,
    )

    # 中間箭頭：脫敏＋英文化
    _arrow(ax, 0.478, 0.758, 0.522, 0.758, color=GREEN, lw=2.2)
    _text(ax, 0.500, 0.790, "自動\n脫敏\n英文化", size=8.0, color=GREEN, weight="bold", ha="center", ls=1.25)

    # 右框：只送匿名英文摘要（綠框）
    _box(ax, 0.525, 0.650, 0.445, 0.214, GREEN_BG, ec=GREEN_BD, lw=1.3, r=0.01)
    _badge(ax, 0.539, 0.830, 0.235, 0.024, "✓ 僅送出匿名英文數值摘要", GREEN, size=8.9)
    _text(ax, 0.782, 0.842, "白名單鎖死＋英文最高準確度", size=8.8, color=GREEN, weight="bold")
    _text(
        ax,
        0.541,
        0.812,
        '{\n'
        '  "item_ref": "ITEM_0001",        "item_status": "discontinued_or_clearance",\n'
        '  "category_bucket": "skincare",  "d001_net_stock_units": 0,\n'
        '  "has_d001_incoming_po": false,  "total_rf_stock_units": 18,\n'
        '  "total_nd_stock_units": 4,      "rf_stores_with_sales": 9,\n'
        '  "zero_sales_stores_with_stock": 5,  "zero_stock_active_demand_stores": 3,\n'
        '  "network_coverage_days": 6.4,   "sales_concentration_top3_pct": 72.5,\n'
        '  "sales_trend_3m": "declining"   // 付費模型另加 data_collection: deny\n'
        '}',
        size=7.65,
        color=INK,
        va="top",
        ls=1.50,
    )

    # ── 區塊 ②：AI Decision Model 運作原理（System One 機率決策）─────────────
    _badge(ax, 0.03, 0.602, 0.024, 0.026, "2", PURPLE, size=10.2)
    _text(ax, 0.062, 0.615, "AI Decision Model 的決策原理（System One 結構化機率判斷，非聊天生成文字）", size=12.0, weight="bold")

    # 步驟 2A：三條英文原子問題
    _box(ax, 0.03, 0.348, 0.305, 0.242, PURPLE_BG, ec=PURPLE_BD, lw=1.2, r=0.01)
    _badge(ax, 0.044, 0.556, 0.277, 0.024, "A. 自動以英文平行提問（3 條原子問題）", PURPLE, size=8.6)
    _text(
        ax,
        0.044,
        0.542,
        "只針對「D001 無貨且有供需」的 SKU 提問\n"
        "（D001 有貨固定走情景 1，不浪費額度）：\n\n"
        "① choice｜情景選擇 (oos_strategy)\n"
        "   • balance（情景 2：平均分配）\n"
        "   • concentrate（情景 3：集中銷售）\n\n"
        "② choice｜集中強度 (concentrate_intensity)\n"
        "   • standard（標準集中）／ aggressive（極致）\n\n"
        "③ noul｜跨 OM 價值 (recommend_cross_om)\n"
        "   • true（建議跨 OM）／ false（同 OM 為主）",
        size=8.1,
        color=INK,
        va="top",
        ls=1.45,
    )

    _arrow(ax, 0.338, 0.468, 0.364, 0.468, color=PURPLE, lw=1.8)

    # 步驟 2B：模型備援鏈與機率輸出
    _box(ax, 0.367, 0.348, 0.296, 0.242, AMBER_BG, ec=AMBER_BD, lw=1.2, r=0.01)
    _badge(ax, 0.381, 0.556, 0.268, 0.024, "B. OpenRouter 模型路由與自動備援", AMBER, size=8.6)
    _text(
        ax,
        0.381,
        0.542,
        "呼叫 POST /api/alpha/decisions\n"
        "回傳已校準機率分佈（不生文字、輸出 $0）：\n\n"
        "1. 預設免費首選：\n"
        "   perplexity/pplx-decider-v1.3:free\n"
        "   ↓ 若遇 429 限速／額度用罄／失效\n"
        "2. 自動切換備援：\n"
        "   google/gemini-decision-1\n"
        "   ↓ 亦可手動改選其他付費高速模型\n"
        "   • perplexity/pplx-decider-flash-v1.2\n"
        "   • typesafe/jev-1.14  或  自訂 ID\n"
        "3. 全部不可用 → 無縫降級回本機規則",
        size=8.1,
        color=INK,
        va="top",
        ls=1.45,
    )

    _arrow(ax, 0.666, 0.468, 0.692, 0.468, color=SKY, lw=1.8)

    # 步驟 2C：信心閘門與審計輸出
    _box(ax, 0.695, 0.348, 0.275, 0.242, SKY_BG, ec=SKY_BD, lw=1.2, r=0.01)
    _badge(ax, 0.709, 0.556, 0.247, 0.024, "C. 信心閘門（Confidence Routing）", SKY, size=8.6)
    _text(
        ax,
        0.709,
        0.542,
        "以校準信心度控制是否自動採納\n"
        "（預設門檻 70%，介面可自調）：\n\n"
        "• Confidence ≥ 門檻（高信心）：\n"
        "  自動為該 SKU 套用 AI 判定情景\n"
        "  標記「AI高信心採納(模型名)」\n\n"
        "• Confidence < 門檻（中低信心）：\n"
        "  保留用家原本預設策略不亂改，\n"
        "  標記「AI低信心待覆核」供人確認\n\n"
        "• 逐 SKU 寫入：AI 建議情景、信心度、\n"
        "  AI 跨 OM 建議與實際使用模型供審計",
        size=8.1,
        color=INK,
        va="top",
        ls=1.45,
    )

    # ── 區塊 ③：AI 決策邊界（AI 做策略選型 vs 本機程式碼做 100% 算數與守衛）─
    _arrow(ax, 0.50, 0.346, 0.50, 0.314, color=INK, lw=1.8)
    _badge(ax, 0.03, 0.278, 0.024, 0.026, "3", INK, size=10.2)
    _text(ax, 0.062, 0.291, "明確分工邊界：AI 負責甚麼？本機規則引擎負責甚麼？", size=12.0, weight="bold")

    _box(ax, 0.03, 0.032, 0.455, 0.234, "#F5F3FF", ec=PURPLE_BD, lw=1.2, r=0.01)
    _badge(ax, 0.044, 0.232, 0.215, 0.024, "● AI Decision Model 負責", PURPLE, size=8.8)
    _text(
        ax,
        0.044,
        0.216,
        "1. 替每個 D001 無貨 SKU 獨立判定「情景 2 平均分配」\n"
        "   還是「情景 3 集中銷售」（同檔混雜常規暫缺與停產尾貨時\n"
        "   不用整批一刀切！）。\n"
        "2. 若選集中銷售，依稀缺與集中度自動選擇「標準集中」\n"
        "   或「極致集中」。\n"
        "3. 給出「是否值得跨 OM」的信心評分，輔助主管審批\n"
        "   跨組增量明細。",
        size=8.5,
        color=INK,
        va="top",
        ls=1.55,
    )

    _box(ax, 0.515, 0.032, 0.455, 0.234, "#ECFDF5", ec=GREEN_BD, lw=1.2, r=0.01)
    _badge(ax, 0.529, 0.232, 0.250, 0.024, "◆ 本機確定性規則引擎 100% 把關", GREEN, size=8.8)
    _text(
        ax,
        0.529,
        0.216,
        "1. 一切精確算術：可用淨庫存（扣 Blocked）、在途計入底線、\n"
        "   均衡水位 Deq、水位拉平配額、transfer_rules 選店件數。\n"
        "2. 情景 1 守 Safety 鐵律（0 違規）與情景 2 留 2 件保底。\n"
        "3. 雙軌同 OM 優先（Phase 1 ＝ 純同 OM，Phase 2 跨組補足）。\n"
        "4. 硬性營運守衛：澳門 HD／Windy 禁止去香港、最高銷店保護、\n"
        "   ND 與 0 銷店不接收、單一角色守衛與單件後處理。",
        size=8.5,
        color=INK,
        va="top",
        ls=1.55,
    )

    out_path = ASSETS_DIR / "smart_transfer_ai_decision.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


def main() -> None:
    p1 = build_overview_chart()
    p2 = build_waterfill_chart()
    p3 = build_examples_chart()
    p4 = build_ai_decision_chart()
    print("Generated:")
    for p in (p1, p2, p3, p4):
        print(f" - {p} ({p.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
