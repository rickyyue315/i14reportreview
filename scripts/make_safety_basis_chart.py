# -*- coding: utf-8 -*-
"""Safety Stock 四種計算基準與兩個選用開關說明圖（v1.124.0）。

供使用說明頁與各報告「說明」工作表使用；非應用程式元件。
準則與 modes/safety_review.py 的 `_add_combined_recommendation_columns` 完全一致：
- 月銷倍率：建議值 = max(Y, min(Z, X0))（X0 封頂於 Z，故等價於原公式）
- 周轉天數：ceil(Sold Qty (P90D) ÷ 有效日數 × 基準天數)
- 雙基準包絡：max(月銷倍率建議值, 周轉所需量)
- 服務水平：ceil(日均銷 × 基準天數 + z × σ 日均 × √基準天數)，z = 1.2816/1.6449/1.96/2.3263
- 需求動能：月均 × clip(近兩月 ÷ 前兩月, 下限, 上限)，預設 0.7–1.3
- 銷量帶分級保底：高銷 5／中銷 3／低銷 2／零銷 0（可調）
圖片輸出：assets/safety_basis_guide.png
"""
import os

import matplotlib

matplotlib.use("Agg")
from matplotlib import font_manager
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

for _f in ("msjh.ttc", "msjhbd.ttc"):
    _p = os.path.join(r"C:\Windows\Fonts", _f)
    if os.path.exists(_p):
        font_manager.fontManager.addfont(_p)
plt.rcParams["font.family"] = ["Microsoft JhengHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

INK = "#1A1A2E"
SUB = "#5A6472"
LINE = "#D8DEE6"
TEAL = "#0077A3"
TEAL_BG = "#E3F1F7"
GREEN = "#22885A"
GREEN_BG = "#E4F3EB"
ORANGE = "#C05A11"
ORANGE_BG = "#FBF0E0"
INDIGO = "#3F4E9E"
INDIGO_BG = "#E8EAF6"
VIOLET = "#7B3F8F"
VIOLET_BG = "#F3EAF5"
GREY = "#5B6470"
HEAD_BG = "#E4EEF5"
ZEBRA = "#F6F9FB"

FIG_W, FIG_H = 12.5, 10.8
fig = plt.figure(figsize=(FIG_W, FIG_H), dpi=140)
ax = fig.add_axes([0, 0, 1, 1])
ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis("off")
fig.patch.set_facecolor("white")


def T(x, y, s, size=10, color=INK, weight="normal", ha="left", va="center", ls=1.5):
    ax.text(x, y, s, fontsize=size, color=color, fontweight=weight, ha=ha, va=va,
            transform=ax.transAxes, linespacing=ls)


def box(x, y, w, h, fc, ec="none", lw=0.9, r=0.006):
    ax.add_patch(FancyBboxPatch((x, y), w, h,
                                boxstyle=f"round,pad=0,rounding_size={r}",
                                facecolor=fc, edgecolor=ec, linewidth=lw,
                                transform=ax.transAxes))


def chip(x, y, num, color=TEAL, size=0.019):
    box(x, y - size / 2, size, size, color, r=0.004)
    T(x + size / 2, y, str(num), size=10.2, color="white", weight="bold", ha="center")


def section(x, y, num, title, color=TEAL):
    chip(x, y, num, color)
    T(x + 0.028, y, title, size=12.5, color=INK, weight="bold")


def card(x, y, w, h, accent, bg, title, formula, lines, f_size=9.5, l_size=8.3, step=0.0175):
    box(x, y, w, h, bg)
    box(x, y, 0.005, h, accent, r=0.0025)
    T(x + 0.018, y + h - 0.024, title, size=10.6, color=accent, weight="bold")
    T(x + 0.018, y + h - 0.052, formula, size=f_size, color=INK, weight="bold")
    _ly = y + h - 0.078
    for _ln in lines:
        T(x + 0.018, _ly, _ln, size=l_size, color=SUB)
        _ly -= step


# ── 標題 ──
T(0.05, 0.966, "Safety 計算基準：介面預設周轉天數 ＋ 進階選型", size=22.5, weight="bold")
T(0.05, 0.938,
  "Safety Stock Review｜介面預設「周轉天數」（主畫面設 3 個目標天數）；其餘基準與開關收於「進階設定」，切換只決定建議值用哪一條。",
  size=9.8, color=SUB)

# ── ① 四種基準 ──
section(0.05, 0.900, "1", "四種計算基準（介面預設周轉天數；其餘可於「進階設定」切換）")

_y1, _h1 = 0.735, 0.148
_y2 = 0.573
_w = 0.44

card(0.05, _y1, _w, _h1, GREEN, GREEN_BG,
     "周轉天數（按 Nature，介面預設）",
     "建議值 = ceil(P90D ÷ 有效日數 × 基準天數)",
     ["有效日數 = min(90, max(上市至參考日（含首尾）, 3))",
      "預設 Tourist 10／Mix 9／Non Tourist 7（可調 7–10）",
      "一條公式直觀易明，與 Safety Stock x NetStock Review 同口徑"])

card(0.510, _y1, _w, _h1, TEAL, TEAL_BG,
     "月銷倍率（進階／舊版相容）",
     "建議值 = max(Y, min(Z, X0))",
     ["X0 = floor(P90D 月均 × Overstock Rate)，上限不超過 Z",
      "Y = ceil(月銷預估 × OOS Rate)，有銷量或新品最少 3 件",
      "只可增加模式下不會出現「減少」；需可加可減才壓縮"])

card(0.05, _y2, _w, _h1, INDIGO, INDIGO_BG,
     "雙基準包絡（進階，取較嚴）",
     "建議值 = max(月銷倍率建議值, 周轉所需量)",
     ["同一列同時滿足「不低於缺貨底線」與「不少於 N 日周轉」",
      "零新資料需求：兩個口徑本來已並列計算",
      "代價：整體建議值較高、較保守"])

card(0.510, _y2, _w, _h1, VIOLET, VIOLET_BG,
     "服務水平（進階，統計緩衝）",
     "建議值 = ceil(日均銷 × LT + z × σ日均 × √LT)",
     ["z：90% 1.28／95% 1.64／97.5% 1.96／99% 2.33",
      "σ 由 M-2、M-1、CM-MTD 三個月銷量估（ddof=1）",
      "波動大／間歇爆量加緩衝；穩定貨品緩衝自然偏小"])

# ── ② 兩個開關 ──
section(0.05, 0.535, "2", "兩個選用開關（可套用於任何基準；預設關閉，未勾選時輸出與舊版相同)", ORANGE)

_ys, _hs = 0.392, 0.128

box(0.05, _ys, _w, _hs, ORANGE_BG)
box(0.05, _ys, 0.005, _hs, ORANGE, r=0.0025)
T(0.068, _ys + _hs - 0.023, "需求動能調整（修正 P90D 三個月滯後）", size=10.4, color=ORANGE, weight="bold")
T(0.068, _ys + _hs - 0.049, "月均 × m，m = clip（近兩月 ÷ 前兩月, 0.7, 1.3）", size=9.4, color=INK, weight="bold")
T(0.068, _ys + _hs - 0.075,
  "近兩月 = M-1 與 CM-MTD 折月的平均；前兩月 = M-2 與 M-1\n"
  "起飛上調、下滑下調；夾限可調 0.5–1.5（越窄越保守）",
  size=8.2, color=SUB, va="top", ls=1.6)
T(0.068, _ys + 0.012, "係數逐列寫入 RAW「月銷動能係數」；缺 M-2／M-1 時係數為 1 並列 warning",
  size=7.8, color=SUB)

box(0.510, _ys, _w, _hs, "#F4F1F6")
box(0.510, _ys, 0.005, _hs, VIOLET, r=0.0025)
T(0.528, _ys + _hs - 0.023, "銷量帶分級保底（取代一刀切 3 件）", size=10.4, color=VIOLET, weight="bold")

_chip_labels = [("高銷", "5 件", TEAL, TEAL_BG), ("中銷", "3 件", GREEN, GREEN_BG),
                ("低銷", "2 件", ORANGE, ORANGE_BG), ("零銷", "0 件", GREY, "#EDF0F3")]
_cx = 0.528
for _name, _qty, _fg, _bg in _chip_labels:
    box(_cx, _ys + 0.060, 0.096, 0.034, _bg, ec=_fg, lw=0.8, r=0.004)
    T(_cx + 0.010, _ys + 0.077, _name, size=9.0, color=_fg, weight="bold")
    T(_cx + 0.088, _ys + 0.077, _qty, size=9.0, color=_fg, weight="bold", ha="right")
    _cx += 0.103

T(0.528, _ys + 0.041,
  "帶的判定與 RAW「銷量帶」完全相同（同 SKU 排名；有銷店少於 4 間一律中銷）",
  size=8.2, color=SUB)
T(0.528, _ys + 0.023, "只影響原本撞保底的列；店舖問題 SKU 註記實際件數",
  size=8.2, color=SUB)
T(0.528, _ys + 0.007, "零銷帶固定 0 件；0–20 件可調", size=7.8, color=SUB)

# ── ③ 同一 SKU 四種結果 ──
section(0.05, 0.352, "3", "同一個 SKU 在四種基準下的結果（同一份資料，只換基準）", TEAL)
T(0.05, 0.329,
  "假設：Tourist 店、Sold Qty (P90D) 90 件（日均 1 件）、月均 30 件、M-2／M-1／CM 20／30／30、"
  "現時 Safety Z = 5 件、Overstock 30%／OOS 50%、基準天數 10 日",
  size=8.4, color=SUB)

_tx, _tw = 0.05, 0.90
_cols = [0.062, 0.212, 0.300, 0.408, 0.650]
_tbl_hdr = 0.300
box(_tx, _tbl_hdr, _tw, 0.021, HEAD_BG, r=0.0)
for _i, _h in enumerate(["基準", "建議值", "調整量（Z = 5）", "計算過程", "適合情況"]):
    T(_cols[_i], _tbl_hdr + 0.0105, _h, size=9.0, color=INK, weight="bold")

_rows = [
    ("周轉天數（預設）", "10 件", "+5 件", "ceil(90 ÷ 90 × 10) = 10", "日常補貨管理、與 NetStock 對齊", GREEN),
    ("月銷倍率（進階）", "15 件", "+10 件", "X0 = 9、X = min(9, 5) = 5、Y = 15", "沿用舊版口徑、以缺貨保護為主", TEAL),
    ("雙基準包絡", "15 件", "+10 件", "max(15, 10) = 15", "兩個口徑都不可低過（較保守）", INDIGO),
    ("服務水平 95%", "16 件", "+11 件", "10 + 1.64 × 3.31 ≈ 15.4 → 16", "波動大、間歇爆量", VIOLET),
]
_rh = 0.030
for _r, (_name, _val, _delta, _calc, _fit, _accent) in enumerate(_rows):
    _ry = _tbl_hdr - _rh * (_r + 1)
    if _r % 2 == 1:
        box(_tx, _ry, _tw, _rh, ZEBRA, r=0.0)
    box(_tx + 0.008, _ry + 0.008, 0.004, _rh - 0.016, _accent, r=0.002)
    T(_cols[0], _ry + _rh / 2, _name, size=8.9, color=INK, weight="bold")
    T(_cols[1], _ry + _rh / 2, _val, size=8.9, color=_accent, weight="bold")
    T(_cols[2], _ry + _rh / 2, _delta, size=8.9, color=INK)
    T(_cols[3], _ry + _rh / 2, _calc, size=8.4, color=SUB)
    T(_cols[4], _ry + _rh / 2, _fit, size=8.4, color=SUB)

# ── 注意事項 ──
_by = 0.088
box(0.05, _by, 0.90, 0.048, "#F7F9FB", ec=LINE, lw=0.9)
T(0.066, _by + 0.034,
  "σ 估法：三個月樣本標準差；可用月份少於兩個或三個月相同（σ = 0）時退回 Poisson √月均，令緩衝不會整批歸零。"
  "服務水平由 90% 起試較穩妥。", size=8.3, color=INK)
T(0.066, _by + 0.014,
  "介面預設為「周轉天數」且兩個選用開關預設關閉；進階設定可隨時切換「月銷倍率」或其他基準，用同一份檔比較差異。",
  size=8.3, color=SUB)

# ── 頁尾 ──
T(0.05, 0.062,
  "Z＝Safety Stock (現時)（來源檔 Adj. Safety Stock）｜X0＝floor(P90D 月均 × Overstock Rate)｜X＝min(X0, Z)（RAW「Overstock Cap (X)」）"
  "｜Y＝OOS Floor｜LT＝Safety 基準天數",
  size=7.6, color=SUB)
T(0.05, 0.045,
  "資料契約不變：RAW 欄名、工作表名稱與排序照舊；新增欄位只在對應選項啟用時輸出"
  "（需求標準差 (月)／服務水平 z／變異緩衝 (件)／月銷動能係數）。",
  size=7.9, color=SUB)

out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "assets", "safety_basis_guide.png")
fig.savefig(out, dpi=140, facecolor="white")
print(out)
