# -*- coding: utf-8 -*-
"""產生「智能情景調撥模式」4 張白話視覺教學圖解（輸出至 assets/）。

設計原則：當用家如新手般看圖就懂，零數學公式、零程式碼、以長條圖前後對比與實戰店舖案例說明
「甚麼情況用哪個模式、調完之後每間店會變成幾件、為何資料不會外洩」。

1. assets/smart_transfer_overview.png     — 圖 1：5 大情景按鈕 30 秒對號入座（甚麼情況按哪個）
2. assets/smart_transfer_waterfill.png    — 圖 2：倉庫有貨 vs 無貨「平均分配」長條圖前後對比範例
3. assets/smart_transfer_examples.png     — 圖 3：「集中銷售」長條圖範例 ＋「先同區再跨區・澳門不去香港」流向圖
4. assets/smart_transfer_ai_decision.png  — 圖 4：選用「AI 幫手」白話圖解（考卷比喻＋資料不外洩保證）

全部採用 100% 虛擬示範數據與香港書面語繁體中文。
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

# 統一淺色專業配色
INK = "#0F172A"
SUB = "#475569"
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


def _box(ax, x, y, w, h, fc, ec="none", lw=1.0, r=0.01, zorder=2):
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


def _text(ax, x, y, s, size=10, color=INK, weight="normal", ha="left", va="center", ls=1.48, zorder=5):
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


def _arrow(ax, x1, y1, x2, y2, color="#64748B", lw=1.8, zorder=4):
    ax.add_patch(
        FancyArrowPatch(
            (x1, y1),
            (x2, y2),
            arrowstyle="-|>",
            mutation_scale=14,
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
# 圖 1：甚麼情況按哪個按鈕？5 大營運情景 30 秒對號入座（零公式・白話指南）
# ══════════════════════════════════════════════════════════════════════════════

def build_overview_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 9.2), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor(BG)

    # 標題帶
    _box(ax, 0.03, 0.885, 0.94, 0.088, SKY_BG, ec=SKY_BD, lw=1.2, r=0.012)
    _box(ax, 0.03, 0.885, 0.008, 0.088, SKY, r=0.004, zorder=3)
    _text(ax, 0.052, 0.943, "不用背規則！30 秒看懂「甚麼情況，按哪個調貨情景按鈕」", size=18.5, weight="bold")
    _text(
        ax,
        0.052,
        0.906,
        "上載 I14 報表後，只需按日常情況點選以下 5 個按鈕之一，系統自動計算全部店舖調貨件數（無須人手逐間挑選轉出店舖）",
        size=10.2,
        color=SUB,
    )

    # 5 張直立情景卡（與系統 5 個一鍵按鈕 100% 一一對應）
    cards = [
        (
            "1. 日常智能均衡",
            "★ 預設・最常用",
            SKY,
            SKY_BG,
            SKY_BD,
            "平常每週安排調貨\n檔案內同時包含：\n• 倉庫有貨的產品\n• 倉庫無貨的產品",
            "• 倉庫有貨：守住 Safety\n  調後絕不觸發返貨\n• 倉庫無貨：可破 Safety\n  但慢銷店留 2 件陳列\n  平均分予缺貨店舖",
            "例：慢銷店現有 10 件\n• 倉有貨 → 只轉 2 件\n• 倉無貨 → 轉 8 件留 2 件",
        ),
        (
            "2. 斷貨集中衝銷",
            "倉庫無貨集中銷售",
            PURPLE,
            PURPLE_BG,
            PURPLE_BD,
            "倉庫已經無貨\n不想餘貨分散在慢店\n希望集中資源予\n高銷量主力店衝業績",
            "• 倉庫有貨：照守 Safety\n• 倉庫無貨：\n  - 無銷售店「全數轉出」\n  - 慢銷店「盡量轉出」\n  - 集中補滿高銷主力店",
            "例：3 間慢銷店共抽出\n15 件，集中配予 2 間\n主力店各收 9 件與 6 件",
        ),
        (
            "3. 遊客區重點搶貨",
            "旺季／優先遊客店",
            AMBER,
            AMBER_BG,
            AMBER_BD,
            "旺季貨源開始緊張\n倉庫只剩少量存貨\n想第一時間優先支援\n遊客區／混合區店舖",
            "• 倉存 10 件或以下\n  提早視作無貨啟動搶救\n• 接收優先次序：\n  遊客店 → 混合店\n  → 本地店（附防爆倉上限）",
            "例：倉存僅餘 8 件即啟動\n將慢銷本地店餘貨\n優先調往遊客區主力店",
        ),
        (
            "4. 保守防返貨",
            "全場嚴守 Safety",
            GREEN,
            GREEN_BG,
            GREEN_BD,
            "倉庫即將有大批新貨\n只想搬走多餘存貨\n絕不想任何店舖調後\n再次觸發自動補貨",
            "• 全場所有產品一律\n  嚴守 Safety 底線\n• 在途貨量一併計入\n• 絕不令任何正常店舖\n  跌破安全庫存",
            "例：現貨 5 件＋在途 4 件\nSafety 6 件 → 最多轉 3 件\n調後總數 6 件絕不返貨",
        ),
        (
            "5. 尾貨極致集中",
            "停產／收窄陳列店",
            RED,
            RED_BG,
            RED_BD,
            "產品即將停產或清尾\n全線剩餘件數不多\n只想保留最暢銷的\n前 5 間主力店售清",
            "• 鎖定銷量前 5 間店舖\n• 其餘非新品店舖\n  盡量全數清空集中\n• 不設單店接收上限，\n  一口氣完成尾貨集中",
            "例：30 間店散貨 25 件\n全部收回集中配予\n最暢銷的 Top 5 店舖",
        ),
    ]

    cw = 0.180
    gap = 0.010
    cy = 0.245
    ch = 0.612
    for i, (title, sub, acc, bg, bd, when_txt, how_txt, ex_txt) in enumerate(cards):
        cx = 0.03 + i * (cw + gap)
        _box(ax, cx, cy, cw, ch, bg, ec=bd, lw=1.3, r=0.01)
        _badge(ax, cx + 0.010, cy + ch - 0.056, cw - 0.020, 0.044, f"{title}\n{sub}", acc, size=8.6)

        _text(ax, cx + 0.012, cy + ch - 0.082, "【甚麼情況使用？】", size=8.8, color=acc, weight="bold")
        _text(ax, cx + 0.012, cy + ch - 0.105, when_txt, size=8.3, color=INK, va="top", ls=1.45)

        _text(ax, cx + 0.012, cy + ch - 0.265, "【系統怎樣調貨？】", size=8.8, color=acc, weight="bold")
        _text(ax, cx + 0.012, cy + ch - 0.288, how_txt, size=8.2, color=INK, va="top", ls=1.45)

        _box(ax, cx + 0.010, cy + 0.014, cw - 0.020, 0.116, "#FFFFFF", ec=acc, lw=1.0, r=0.008, zorder=3)
        _text(ax, cx + 0.018, cy + 0.112, "淺白小範例", size=8.0, color=acc, weight="bold")
        _text(ax, cx + 0.018, cy + 0.092, ex_txt, size=8.0, color=INK, va="top", ls=1.42)

    # 底部 3 個貼心自動保證
    _box(ax, 0.03, 0.035, 0.94, 0.182, SLATE_BG, ec=LINE, lw=1.2, r=0.012)
    _badge(ax, 0.046, 0.178, 0.235, 0.028, "無論選哪個按鈕，系統自動為你把關", INK, size=8.9)

    guarantees = [
        ("1. 一次輸出兩套方案供比較", "自動同時算好「不跨區（純同 OM）」\n與「跨區（先同 OM，不足才跨區）」\n一眼看清跨區能多救多少間缺貨店！", SKY),
        ("2. 澳門存貨絕不調往香港", "系統硬性限制：澳門店舖（HD／Windy）\n只於澳門區內互調，絕不會誤開\n跨境調貨單往香港店舖！", RED),
        ("3. 自動避開退倉貨與主力店", "已安排退貨的 Blocked 貨會預先扣減；\n銷量第 1 名的店舖不會被抽貨；\n已停補（ND）與無銷量店舖不會收貨！", GREEN),
    ]
    gw = 0.295
    for idx, (gt, gd, gc) in enumerate(guarantees):
        gx = 0.046 + idx * (gw + 0.012)
        _box(ax, gx, 0.048, gw, 0.118, "#FFFFFF", ec=LINE, lw=0.9, r=0.008, zorder=3)
        _box(ax, gx, 0.048, 0.006, 0.118, gc, r=0.003, zorder=4)
        _text(ax, gx + 0.016, 0.145, gt, size=9.5, color=gc, weight="bold")
        _text(ax, gx + 0.016, 0.120, gd, size=8.3, color=INK, va="top", ls=1.45)

    out_path = ASSETS_DIR / "smart_transfer_overview.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 2：看圖秒懂！倉庫「有貨」vs「無貨」怎樣平均分配？（視覺長條圖對比）
# ══════════════════════════════════════════════════════════════════════════════

def build_waterfill_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 7.6), dpi=150)
    fig.patch.set_facecolor(BG)

    ax_top = fig.add_axes([0, 0.87, 1, 0.13])
    ax_top.axis("off")
    _box(ax_top, 0.03, 0.14, 0.94, 0.76, SKY_BG, ec=SKY_BD, lw=1.2, r=0.04)
    _box(ax_top, 0.03, 0.14, 0.008, 0.76, SKY, r=0.02, zorder=3)
    _text(ax_top, 0.052, 0.66, "看圖秒懂範例 1：倉庫「有貨」vs「無貨」時，系統怎樣平均分配？", size=16.5, weight="bold")
    _text(
        ax_top,
        0.052,
        0.32,
        "左圖：倉庫有貨，計入在途貨量守住 Safety（防調後又返貨）＋ 兩間缺貨店平分；右圖：倉庫無貨，打破 Safety 留 2 件保底，多釋放 4 倍貨源！",
        size=9.7,
        color=SUB,
    )

    # ── 左圖：倉庫有貨（守 Safety ＋ 在途計入 ＋ 平均分）──────────────────────
    ax1 = fig.add_axes([0.06, 0.16, 0.41, 0.62])
    stores1 = ["店 A（慢銷店）\nSafety = 6 件", "店 B（暢銷・無貨）\n月銷約 30 件", "店 C（暢銷・無貨）\n月銷約 30 件"]
    x_pos = [0, 1, 2]
    w = 0.34

    before_net = [10, 0, 0]
    before_pen = [4, 0, 0]
    after_net = [2, 4, 4]
    after_pen = [4, 0, 0]

    ax1.bar([p - w / 2 for p in x_pos], before_net, width=w, color="#93C5FD", edgecolor="#2563EB", linewidth=1.0, label="調前：店舖現貨")
    ax1.bar([p - w / 2 for p in x_pos], before_pen, width=w, bottom=before_net, color="#FDE68A", edgecolor="#D97706", linewidth=1.0, hatch="//", label="在途未到貨（計入底線）")
    ax1.bar([p + w / 2 for p in x_pos], after_net, width=w, color="#0284C7", edgecolor="#075985", linewidth=1.0, label="調後：店舖現貨")
    ax1.bar([p + w / 2 for p in x_pos], after_pen, width=w, bottom=after_net, color="#FDE68A", edgecolor="#D97706", linewidth=1.0, hatch="//")

    ax1.plot([-0.42, 0.44], [6, 6], color=RED, linestyle="--", linewidth=2.0, label="店 A Safety 底線 = 6 件")
    ax1.annotate(
        "Safety = 6\n(絕不跌破)",
        xy=(0.43, 6.0),
        xytext=(0.56, 7.7),
        color=RED,
        fontsize=8.4,
        fontweight="bold",
        ha="left",
        va="center",
        arrowprops={"arrowstyle": "->", "color": RED, "lw": 1.2},
    )

    ax1.text(-w / 2, 14.35, "共 14 件\n(現貨10+在途4)", ha="center", va="bottom", fontsize=8.3, color=INK, fontweight="bold")
    ax1.text(w / 2, 6.35, "剩 6 件\n(現貨2+在途4)", ha="center", va="bottom", fontsize=8.3, color=SKY, fontweight="bold")
    ax1.text(1 - w / 2, 0.3, "0 件", ha="center", va="bottom", fontsize=8.4, color=RED, fontweight="bold")
    ax1.text(1 + w / 2, 4.3, "+4 件\n(平分)", ha="center", va="bottom", fontsize=8.6, color=SKY, fontweight="bold")
    ax1.text(2 - w / 2, 0.3, "0 件", ha="center", va="bottom", fontsize=8.4, color=RED, fontweight="bold")
    ax1.text(2 + w / 2, 4.3, "+4 件\n(平分)", ha="center", va="bottom", fontsize=8.6, color=SKY, fontweight="bold")

    ax1.set_xticks(x_pos)
    ax1.set_xticklabels(stores1, fontsize=8.8)
    ax1.set_ylabel("庫存件數（件）", fontsize=9.5, color=INK, fontweight="bold")
    ax1.set_ylim(0, 17.8)
    ax1.set_title("倉庫 D001 有貨：守住 Safety（防返貨）＋ 缺貨店平分", fontsize=11.0, color=SKY, fontweight="bold", pad=10)
    ax1.grid(axis="y", linestyle=":", alpha=0.55)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper right", fontsize=8.0, frameon=True, facecolor="white", edgecolor=LINE)

    ax_note1 = fig.add_axes([0.04, 0.02, 0.44, 0.09])
    ax_note1.axis("off")
    _box(ax_note1, 0, 0, 1, 1, SKY_BG, ec=SKY_BD, lw=1.0, r=0.06)
    _text(
        ax_note1,
        0.025,
        0.52,
        "✓ 店 A 連在途共有 14 件，守住 Safety 6 件 → 安心轉出 8 件（調後仍保留 6 件，絕不觸發自動返貨）\n"
        "✓ 轉出的 8 件平均分予兩間缺貨店（店 B +4 件、店 C +4 件），不會全部集中只給第一間店！",
        size=8.4,
        color=INK,
    )

    # ── 右圖：倉庫無貨（打破 Safety，慢銷店留 2 件陳列）───────────────────────
    ax2 = fig.add_axes([0.55, 0.16, 0.41, 0.62])
    stores2 = ["店 A（慢銷店）\n原 Safety = 8 件", "店 B（暢銷・無貨）\n月銷約 30 件", "店 C（暢銷・無貨）\n月銷約 30 件"]
    b2 = [10, 0, 0]
    a2_s1 = [8, 2, 0]
    a2_s2 = [2, 4, 4]

    ax2.bar([p - w for p in x_pos], b2, width=w * 0.88, color="#CBD5E1", edgecolor="#64748B", linewidth=1.0, label="調前庫存")
    ax2.bar(x_pos, a2_s1, width=w * 0.88, color="#93C5FD", edgecolor="#2563EB", linewidth=1.0, alpha=0.75, label="若硬守 Safety=8（只能調出 2 件）")
    ax2.bar([p + w for p in x_pos], a2_s2, width=w * 0.88, color="#10B981", edgecolor="#065F46", linewidth=1.0, label="倉庫無貨破 Safety（留 2 件，調出 8 件！）")

    ax2.plot([-0.46, 0.46], [8, 8], color=RED, linestyle="--", linewidth=1.7)
    ax2.annotate(
        "原 Safety = 8\n(無貨可打破)",
        xy=(0.44, 8.0),
        xytext=(0.54, 9.2),
        color=RED,
        fontsize=8.2,
        fontweight="bold",
        ha="left",
        va="center",
        arrowprops={"arrowstyle": "->", "color": RED, "lw": 1.2},
    )
    ax2.plot([-0.46, 0.46], [2, 2], color=GREEN, linestyle="-.", linewidth=1.8, label="慢銷店最低留 2 件陳列")

    ax2.text(-w, 10.3, "10 件", ha="center", va="bottom", fontsize=8.4, color=SUB, fontweight="bold")
    ax2.text(0, 8.3, "8", ha="center", va="bottom", fontsize=8.2, color="#2563EB", fontweight="bold")
    ax2.text(w, 2.35, "留 2 件\n(保底)", ha="center", va="bottom", fontsize=8.4, color=GREEN, fontweight="bold")
    ax2.text(1, 2.25, "+2", ha="center", va="bottom", fontsize=8.2, color="#2563EB")
    ax2.text(1 + w, 4.3, "+4 件\n(救活)", ha="center", va="bottom", fontsize=8.6, color=GREEN, fontweight="bold")
    ax2.text(2, 0.3, "0", ha="center", va="bottom", fontsize=8.2, color="#2563EB")
    ax2.text(2 + w, 4.3, "+4 件\n(救活)", ha="center", va="bottom", fontsize=8.6, color=GREEN, fontweight="bold")

    ax2.set_xticks(x_pos)
    ax2.set_xticklabels(stores2, fontsize=8.8)
    ax2.set_ylabel("庫存件數（件）", fontsize=9.5, color=INK, fontweight="bold")
    ax2.set_ylim(0, 14.5)
    ax2.set_title("倉庫 D001 無貨：打破 Safety 留 2 件保底（多救 4 倍貨！）", fontsize=11.0, color=GREEN, fontweight="bold", pad=10)
    ax2.grid(axis="y", linestyle=":", alpha=0.55)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper right", fontsize=7.9, frameon=True, facecolor="white", edgecolor=LINE)

    ax_note2 = fig.add_axes([0.52, 0.02, 0.45, 0.09])
    ax_note2.axis("off")
    _box(ax_note2, 0, 0, 1, 1, GREEN_BG, ec=GREEN_BD, lw=1.0, r=0.06)
    _text(
        ax_note2,
        0.025,
        0.52,
        "✓ 倉庫無貨不會返貨，打破原 Safety=8 並留 2 件陳列，店 A 釋放量由 2 件暴增至 8 件！\n"
        "✓ 店 B 與店 C 同時由 0 貨救活至各 4 件；若倉庫有在途 PO，報表會自動提醒到貨後留意。",
        size=8.4,
        color=INK,
    )

    out_path = ASSETS_DIR / "smart_transfer_waterfill.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 3：看圖秒懂範例 2！「集中銷售」長條圖 ＋「先同區再跨區・澳門不去香港」流向圖
# ══════════════════════════════════════════════════════════════════════════════

def build_examples_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 7.8), dpi=150)
    fig.patch.set_facecolor(BG)

    # 頂部標題帶
    ax_top = fig.add_axes([0, 0.87, 1, 0.13])
    ax_top.axis("off")
    _box(ax_top, 0.03, 0.14, 0.94, 0.76, PURPLE_BG, ec=PURPLE_BD, lw=1.2, r=0.04)
    _box(ax_top, 0.03, 0.14, 0.008, 0.76, PURPLE, r=0.02, zorder=3)
    _text(ax_top, 0.052, 0.66, "看圖秒懂範例 2：「斷貨集中銷售」前後變化 ＋「先同區再跨區・澳門不去香港」", size=16.0, weight="bold")
    _text(
        ax_top,
        0.052,
        0.32,
        "左圖：選「斷貨集中衝銷」時，零銷店與慢銷店如何將存貨集中予主力店；右圖：系統如何「先同 OM、不足才跨 OM」並攔截澳門調往香港",
        size=9.6,
        color=SUB,
    )

    # ── 左子圖：集中銷售長條圖（調前 vs 調後）─────────────────────────────────
    ax1 = fig.add_axes([0.055, 0.17, 0.425, 0.61])
    stores_c = ["店 A\n(90日零銷)", "店 B\n(極低銷量)", "店 C\n(慢銷店)", "主力店 D\n(最高銷量)", "主力店 E\n(次高銷量)"]
    xc = [0, 1, 2, 3, 4]
    wc = 0.36
    c_before = [5, 4, 7, 2, 1]
    c_after = [0, 0, 1, 11, 7]

    ax1.bar([p - wc / 2 for p in xc], c_before, width=wc, color="#DDD6FE", edgecolor="#7C3AED", linewidth=1.0, label="調前庫存（散落慢銷店）")
    ax1.bar([p + wc / 2 for p in xc], c_after, width=wc, color="#7C3AED", edgecolor="#4C1D95", linewidth=1.0, label="調後庫存（集中主力店！）")

    labels_after = ["0 件\n(全轉)", "0 件\n(全轉)", "留 1 件\n(轉 6)", "11 件\n(+9 件!)", "7 件\n(+6 件!)"]
    for i, (bv, av, albl) in enumerate(zip(c_before, c_after, labels_after)):
        ax1.text(i - wc / 2, bv + 0.28, f"{bv}", ha="center", va="bottom", fontsize=8.3, color=SUB, fontweight="bold")
        clr = RED if av == 0 else (AMBER if i == 2 else PURPLE)
        ax1.text(i + wc / 2, av + 0.32, albl, ha="center", va="bottom", fontsize=8.2, color=clr, fontweight="bold")

    ax1.axvline(2.5, color=LINE, linestyle="--", linewidth=1.3)
    ax1.text(1.0, 11.4, "← 抽調貨源區（共抽出 15 件）", ha="center", fontsize=8.6, color=RED, fontweight="bold")
    ax1.text(3.5, 13.4, "集中衝銷區 →", ha="center", fontsize=8.6, color=PURPLE, fontweight="bold")

    ax1.set_xticks(xc)
    ax1.set_xticklabels(stores_c, fontsize=8.4)
    ax1.set_ylabel("庫存件數（件）", fontsize=9.5, color=INK, fontweight="bold")
    ax1.set_ylim(0, 15.2)
    ax1.set_title("選「斷貨集中衝銷」：零銷全抽、慢店縮減 → 集中 2 間主力店", fontsize=10.6, color=PURPLE, fontweight="bold", pad=10)
    ax1.grid(axis="y", linestyle=":", alpha=0.55)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white", edgecolor=LINE)

    ax_n1 = fig.add_axes([0.04, 0.02, 0.445, 0.09])
    ax_n1.axis("off")
    _box(ax_n1, 0, 0, 1, 1, PURPLE_BG, ec=PURPLE_BD, lw=1.0, r=0.06)
    _text(
        ax_n1,
        0.025,
        0.52,
        "✓ 零銷店 A（5 件）與極低銷店 B（4 件）全數轉出；慢銷店 C 留 1 件轉出 6 件 → 共集中 15 件。\n"
        "✓ 按銷量比例集中配予主力店 D（+9 件）與店 E（+6 件），避免過度分散令每店僅得 1 件！",
        size=8.3,
        color=INK,
    )

    # ── 右子圖：視覺店舖流向圖（先同 OM → 再跨 OM → 澳門不去香港）────────────
    ax2 = fig.add_axes([0.52, 0.14, 0.45, 0.66])
    ax2.set_xlim(0, 1)
    ax2.set_ylim(0, 1)
    ax2.axis("off")
    _text(ax2, 0.50, 0.965, "系統自動「先同 OM，不足才跨 OM」＋ 澳門不調往香港", size=10.8, color=INK, weight="bold", ha="center")

    # 香港區域框
    _box(ax2, 0.02, 0.47, 0.96, 0.45, SKY_BG, ec=SKY_BD, lw=1.2, r=0.02)
    _badge(ax2, 0.04, 0.855, 0.44, 0.048, "香港區（先同組，不足才跨組）", SKY, size=8.4)

    # 來源 HA01
    _box(ax2, 0.05, 0.56, 0.28, 0.24, "#FFFFFF", ec=SKY, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.19, 0.745, "IVY 區・多貨店", size=8.4, color=SKY, weight="bold", ha="center")
    _text(ax2, 0.19, 0.675, "HA01（多出 10 件）", size=9.2, color=INK, weight="bold", ha="center")
    _text(ax2, 0.19, 0.605, "先補同區，餘額再跨區", size=7.8, color=SUB, ha="center")

    # 目標 1：同區 HA02
    _box(ax2, 0.64, 0.72, 0.31, 0.16, "#FFFFFF", ec=SKY, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.795, 0.835, "IVY 區・缺貨店 HA02", size=8.5, color=SKY, weight="bold", ha="center")
    _text(ax2, 0.795, 0.765, "缺 4 件 → 獲補 4 件（救活!）", size=8.3, color=INK, ha="center")

    # 目標 2：跨區 HB01
    _box(ax2, 0.64, 0.50, 0.31, 0.16, "#FFFFFF", ec=PURPLE, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.795, 0.615, "EVA 區・缺貨店 HB01", size=8.5, color=PURPLE, weight="bold", ha="center")
    _text(ax2, 0.795, 0.545, "缺 6 件 → 跨組補 6 件!", size=8.3, color=INK, ha="center")

    _arrow(ax2, 0.335, 0.73, 0.635, 0.80, color=SKY, lw=2.2)
    _text(ax2, 0.485, 0.815, "① 先同區補 4 件\n(方案 A＋B 皆含)", size=7.9, color=SKY, weight="bold", ha="center", ls=1.25)

    _arrow(ax2, 0.335, 0.62, 0.635, 0.58, color=PURPLE, lw=2.2)
    _text(ax2, 0.485, 0.545, "② 餘 6 件再跨區補\n(方案 B 跨組增量)", size=7.9, color=PURPLE, weight="bold", ha="center", ls=1.25)

    # 澳門區域框
    _box(ax2, 0.02, 0.02, 0.96, 0.41, AMBER_BG, ec=AMBER_BD, lw=1.2, r=0.02)
    _badge(ax2, 0.04, 0.365, 0.56, 0.048, "澳門區（僅限澳門內互調，不調往香港）", AMBER, size=8.4)

    # 澳門來源 HD02
    _box(ax2, 0.05, 0.08, 0.28, 0.23, "#FFFFFF", ec=AMBER, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.19, 0.260, "澳門 Windy・多貨店", size=8.4, color=AMBER, weight="bold", ha="center")
    _text(ax2, 0.19, 0.190, "HD02（多出 20 件）", size=9.2, color=INK, weight="bold", ha="center")
    _text(ax2, 0.19, 0.120, "補完澳門餘 15 件留原店", size=7.8, color=SUB, ha="center")

    # 澳門目標 HD03
    _box(ax2, 0.64, 0.23, 0.31, 0.14, "#FFFFFF", ec=GREEN, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.795, 0.330, "澳門 Windy・缺貨店 HD03", size=8.3, color=GREEN, weight="bold", ha="center")
    _text(ax2, 0.795, 0.268, "缺 5 件 → 同區補 5 件!", size=8.2, color=INK, ha="center")

    # 香港被攔截目標 HC05
    _box(ax2, 0.64, 0.05, 0.31, 0.14, RED_BG, ec=RED, lw=1.3, r=0.018, zorder=3)
    _text(ax2, 0.795, 0.148, "香港 Candy・缺貨店 HC05", size=8.3, color=RED, weight="bold", ha="center")
    _text(ax2, 0.795, 0.085, "禁止澳門調港 → 自動攔截", size=8.1, color=RED, weight="bold", ha="center")

    _arrow(ax2, 0.335, 0.24, 0.635, 0.30, color=GREEN, lw=2.2)
    _text(ax2, 0.485, 0.315, "① 澳門同區補 5 件", size=8.0, color=GREEN, weight="bold", ha="center")

    # 紅色攔截虛線
    ax2.plot([0.335, 0.635], [0.14, 0.12], color=RED, linestyle="--", linewidth=2.0, zorder=4)
    _badge(ax2, 0.385, 0.088, 0.21, 0.055, "✕ 禁止跨往香港", RED, size=8.2)

    ax_n2 = fig.add_axes([0.52, 0.02, 0.45, 0.09])
    ax_n2.axis("off")
    _box(ax_n2, 0, 0, 1, 1, AMBER_BG, ec=AMBER_BD, lw=1.0, r=0.06)
    _text(
        ax_n2,
        0.025,
        0.52,
        "✓ 方案 A（純同 OM）共調 9 件（僅 ①）；方案 B（跨 OM・同 OM 優先）共調 15 件（①＋② 多救 HB01）。\n"
        "✓ 澳門 HD02 餘下 15 件由系統自動攔截，絕不會錯調往香港 HC05，免去人手逐行核對！",
        size=8.3,
        color=INK,
    )

    out_path = ASSETS_DIR / "smart_transfer_examples.png"
    fig.savefig(out_path, dpi=150, facecolor=BG)
    plt.close(fig)
    return out_path


# ══════════════════════════════════════════════════════════════════════════════
# 圖 4：白話看懂「選用 AI 幫手」：AI 幫你做甚麼？為何不怕資料外洩？
# ══════════════════════════════════════════════════════════════════════════════

def build_ai_decision_chart() -> Path:
    fig = plt.figure(figsize=(14.0, 8.0), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor(BG)

    # 頂部標題帶
    _box(ax, 0.03, 0.885, 0.94, 0.085, SKY_BG, ec=SKY_BD, lw=1.2, r=0.012)
    _box(ax, 0.03, 0.885, 0.008, 0.085, SKY, r=0.004, zorder=3)
    _text(ax, 0.052, 0.942, "白話看懂「選用 AI 幫手」：AI 幫你做甚麼？為何公司資料不會外洩？", size=18.0, weight="bold")
    _text(
        ax,
        0.052,
        0.905,
        "平常不開 AI 已可完整使用（預設關閉）；當同一份檔案混雜「暫時斷貨」與「停產尾貨」時，開了 AI 就像多一位免費幫手逐件分類",
        size=10.0,
        color=SUB,
    )

    # ── 上半部：為何資料不會外洩？（左：鎖在公司電腦 vs 右：AI 收到的匿名考卷）──
    _text(ax, 0.032, 0.848, "一、為何完全不怕公司機密外洩？（只送「匿名數字考卷」，不送任何店名、貨名或金額）", size=12.0, color=INK, weight="bold")

    # 左盒：留在公司電腦（紅框）
    _box(ax, 0.03, 0.495, 0.435, 0.330, RED_BG, ec=RED_BD, lw=1.3, r=0.012)
    _badge(ax, 0.046, 0.780, 0.255, 0.032, "■ 100% 鎖在公司電腦・絕不送出", RED, size=9.1)
    _text(
        ax,
        0.048,
        0.755,
        "系統送出前會自動把以下資料全部抹走：\n\n"
        "  ✕  產品貨號（SKU）與商品名稱\n"
        "  ✕  品牌名稱（Brand）與供應商資料\n"
        "  ✕  買手姓名（Buyer）與主管姓名（OM）\n"
        "  ✕  所有店舖編號與店名（如 駱克／新中環）\n"
        "  ✕  所有價錢、成本、營業額與毛利（HK$）\n\n"
        "★ 就算有人偷看傳輸內容，也完全不知道\n"
        "   是哪間公司、哪個品牌、哪款貨或賣多少錢！",
        size=8.8,
        color=INK,
        va="top",
        ls=1.52,
    )

    # 中間大箭頭
    _arrow(ax, 0.470, 0.660, 0.525, 0.660, color=GREEN, lw=2.4)
    _text(ax, 0.497, 0.708, "系統自動\n去名＋轉英文", size=8.3, color=GREEN, weight="bold", ha="center", ls=1.25)

    # 右盒：AI 看到的只是「匿名選擇題考卷」（綠框）
    _box(ax, 0.530, 0.495, 0.440, 0.330, GREEN_BG, ec=GREEN_BD, lw=1.3, r=0.012)
    _badge(ax, 0.546, 0.780, 0.265, 0.032, "✓ AI 實際看到的只是「匿名選擇題」", GREEN, size=9.1)
    _box(ax, 0.548, 0.515, 0.404, 0.248, "#FFFFFF", ec=GREEN_BD, lw=1.0, r=0.01, zorder=3)
    _text(
        ax,
        0.564,
        0.742,
        "【系統自動轉成英文發問的考卷示範（中文翻譯）】\n\n"
        "• 匿名編號：貨品 #001（停產清貨・護膚類別）\n"
        "• 現況數字：倉庫 0 件（無在途新貨），全線店舖共剩 18 件\n"
        "• 銷售分佈：僅夠售 6 日，72% 銷量集中於前 3 間主力店，\n"
        "  另有 5 間店舖零銷售、3 間主力店已斷貨\n\n"
        "▶ 詢問 AI：此貨品應採「平均分配」還是「集中主力店銷售」？\n"
        "▶ AI 回覆：建議「集中主力店銷售」（信心度：91%！）",
        size=8.55,
        color=INK,
        va="top",
        ls=1.50,
    )

    # ── 下半部：AI 負責甚麼 vs 系統把關甚麼？（3 張橫卡，清晰易明）──────────
    _text(ax, 0.032, 0.448, "二、AI 幫手如何協助決策？（僅輔助選擇策略，全部件數與規矩仍由系統 100% 鎖定）", size=12.0, color=INK, weight="bold")

    bottom_cards = [
        (
            "① AI 只為「無貨商品」二選一",
            PURPLE,
            PURPLE_BG,
            PURPLE_BD,
            "• 倉庫有貨的產品：固定守住 Safety，\n  完全不呼叫 AI（節省 API 額度）\n"
            "• 倉庫無貨的產品：AI 逐項判斷：\n"
            "  - 常規暫缺 → 選「平均分配」\n"
            "  - 尾貨稀缺 → 選「集中主力店」\n"
            "• 同一份檔案從此毋須一刀切！",
        ),
        (
            "② 高信心才自動套用・低信心交人工",
            AMBER,
            AMBER_BG,
            AMBER_BD,
            "• 預設信心度 ≥ 70% 才自動切換，\n  不足 70% 則保留你原本設定，並於\n  報表標註「待買手覆核」\n"
            "• 預設採用免費模型；若限速或失效，\n  自動改用備援模型（若全不可用亦\n  無縫退回本機規則，絕不中斷！）",
        ),
        (
            "③ 所有件數與紅線由本機系統鎖死",
            SKY,
            SKY_BG,
            SKY_BD,
            "• AI 絕不計算數量，不可改動件數！\n"
            "• Safety 防返貨、低銷留 2 件保底、\n  水位拉平、先同區再跨區、\n  澳門不調往香港、扣減退倉貨……\n"
            "• 全部由本機程式碼 100% 嚴格執行，\n  每一筆調貨均可核對、透明可靠！",
        ),
    ]
    bw = 0.302
    bgap = 0.017
    for idx, (bt, bacc, bbg, bbd, bbody) in enumerate(bottom_cards):
        bx = 0.03 + idx * (bw + bgap)
        _box(ax, bx, 0.042, bw, 0.378, bbg, ec=bbd, lw=1.3, r=0.012)
        _badge(ax, bx + 0.014, 0.372, bw - 0.028, 0.034, bt, bacc, size=9.1)
        _text(ax, bx + 0.016, 0.346, bbody, size=9.1, color=INK, va="top", ls=1.68)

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
