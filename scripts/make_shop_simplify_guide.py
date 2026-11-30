# -*- coding: utf-8 -*-
"""店舖精簡SKU模式（指定店舖）說明圖（供使用說明頁與對外講解用；非應用程式元件）。

內容與 modes/shop_simplify.py 完全一致：
- Top N%：在同一分類內按數值（Sold Qty (P90D)／Net Sales (P{N}D)）由高至低
  累計，首個「累計 >= 總量 × N%」的位置為達標點；達標點及其同值 SKU 整組納入。
- 比較池：指定店舖（可多店合併）／同 Shop Nature 全部店舖，各自計算件數與金額，
  共四個「是／否」判定欄 → 16 種情況。
- SCT建議（預設三級建議）：件數與金額各自判級
  （兩者皆是 3 > 僅同Nature 2 > 僅店舖 1 > 兩者皆非 0），最終取 max。
  級別 1 即「建議RF」。
圖片輸出：assets/shop_simplify_guide.png
"""
import os
import textwrap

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
GREY = "#5B6470"
GREY_BG = "#EAEDF1"
HEAD_BG = "#E4EEF5"
ZEBRA = "#F6F9FB"

FIG_W, FIG_H = 12.5, 16.8
fig = plt.figure(figsize=(FIG_W, FIG_H), dpi=140)
ax = fig.add_axes([0, 0, 1, 1])
ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis("off")
fig.patch.set_facecolor("white")


def T(x, y, s, size=10, color=INK, weight="normal", ha="left", va="center", ls=1.45):
    ax.text(x, y, s, fontsize=size, color=color, fontweight=weight, ha=ha, va=va,
            transform=ax.transAxes, linespacing=ls)


def box(x, y, w, h, fc, ec="none", lw=0.9, r=0.006):
    ax.add_patch(FancyBboxPatch((x, y), w, h,
                                boxstyle=f"round,pad=0,rounding_size={r}",
                                facecolor=fc, edgecolor=ec, linewidth=lw,
                                transform=ax.transAxes))


def rect(x, y, w, h, fc, ec="none", lw=0.7):
    ax.add_patch(plt.Rectangle((x, y), w, h, facecolor=fc, edgecolor=ec,
                               linewidth=lw, transform=ax.transAxes))


def chip(x, y, num, color=TEAL, size=0.019):
    box(x, y - size / 2, size, size, color, r=0.004)
    T(x + size / 2, y, str(num), size=10.2, color="white", weight="bold", ha="center")


def section(x, y, num, title, color=TEAL):
    chip(x, y, num, color)
    T(x + 0.028, y, title, size=12.3, color=INK, weight="bold")


def step_band(y, h, num, title, formula, lines, accent, accent_bg):
    """一步一條橫幅：左邊序號＋標題＋公式，右邊三行白話說明。"""
    box(0.05, y, 0.90, h, accent_bg)
    box(0.05, y, 0.006, h, accent, r=0.003)
    chip(0.066, y + h - 0.022, num, accent)
    T(0.096, y + h - 0.022, title, size=10.4, color=INK, weight="bold")
    T(0.096, y + 0.021, formula, size=10.0, color=INK, weight="bold")
    _ly = y + h - 0.028
    for _ln in lines:
        T(0.520, _ly, _ln, size=8.4, color=SUB)
        _ly -= 0.0145


def bullets(x, y_top, items, size=7.9, line_h=0.0115, gap=0.004):
    y = y_top
    for item in items:
        wrapped = textwrap.fill(item, width=36, break_long_words=True,
                                break_on_hyphens=False)
        ax.text(x, y, "•", fontsize=size, color=TEAL, ha="left", va="top",
                transform=ax.transAxes)
        ax.text(x + 0.016, y, wrapped, fontsize=size, color=INK,
                ha="left", va="top", transform=ax.transAxes, linespacing=1.35)
        y -= (wrapped.count("\n") + 1) * line_h + gap


# ── 標題 ──
T(0.05, 0.982, "店舖精簡SKU模式（指定店舖）說明", size=24, weight="bold")
T(0.05, 0.958,
  "Top 70%／80% SKU 的計算方法，以及 SCT建議（含「建議RF」）的劃分規則",
  size=10.6, color=SUB)

box(0.05, 0.912, 0.90, 0.034, HEAD_BG)
box(0.05, 0.912, 0.006, 0.034, TEAL, r=0.003)
T(0.068, 0.929,
  "一句話：在同一分類內按數值由高至低累計，首批達 70%／80% 的 SKU 屬「Top」；再將四個 Top 判定合成 SCT建議。",
  size=10.4, color=INK, weight="bold")

# ── ① 計算範圍與口徑 ──
section(0.05, 0.894, "1", "計算範圍與數據口徑")

_b1, _bh = 0.790, 0.096
box(0.05, _b1, 0.286, _bh, TEAL_BG)
T(0.064, _b1 + 0.076, "分組（每條線獨立計算）", size=10.4, color=TEAL, weight="bold")
T(0.064, _b1 + 0.055,
  "MCH2 中類（預設）\nMC 小類／Adj. SST 陳列分類",
  size=9.0, color=INK, va="top")
T(0.064, _b1 + 0.017, "每個分類各自一條 N% 線，互不擠佔", size=7.4, color=SUB)

box(0.357, _b1, 0.286, _bh, "#EAEDF1")
T(0.371, _b1 + 0.076, "兩個比較池（各算一次）", size=10.4, color=GREY, weight="bold")
T(0.371, _b1 + 0.055,
  "① 指定店舖：多店合併成一個池\n② 同 Shop Nature：全部同類店舖",
  size=8.8, color=INK, va="top")
T(0.371, _b1 + 0.017, "每池均輸出件數與金額兩欄", size=7.4, color=SUB)

box(0.664, _b1, 0.286, _bh, ORANGE_BG)
T(0.678, _b1 + 0.076, "兩種數值口徑", size=10.4, color=ORANGE, weight="bold")
T(0.678, _b1 + 0.055,
  "件數＝Sold Qty (P90D)（過去 90 日）\n金額＝Net Sales (P{N}D)",
  size=8.8, color=INK, va="top")
T(0.678, _b1 + 0.023, "＝M-2＋M-1＋(CM-MTD)，先加總後下限 0", size=7.2, color=SUB)
T(0.678, _b1 + 0.010, "Top 比例：80% 預設／70% 可選", size=7.2, color=SUB)

# ── ② Top 計算步驟 ──
section(0.05, 0.770, "2", "Top 70%／80% 如何計算（兩個池 × 兩個口徑，各算一次）")

step_band(0.686, 0.076, "1", "按數值由高至低排序（穩定排序）",
          "排序鍵＝數值本身（件數或金額）",
          ["同一分類內同名 SKU 先加總",
           "空白 SKU 不計入分母，判定「否」",
           "缺欄時按 MCH2 → MC → Adj. SST 退回"],
          TEAL, TEAL_BG)

step_band(0.602, 0.076, "2", "設定分母與分子",
          "分母＝池內全部 SKU 數值合計；分子＝逐 SKU 累加（cumsum）",
          ["總量 ≤ 0 → 該組全部「否」",
           "件數與金額各自獨立計算",
           "退貨跨月抵銷，總和下限 0"],
          GREY, "#EDF1F4")

step_band(0.518, 0.076, "3", "找達標點，同值整組納入",
          "首個「累計 ≥ 總量 × N%」的 SKU 即達標點（是 ≥，不是 >）",
          ["達標點數值為 cutoff，所有 ≥ cutoff 的 SKU 皆「是」",
           "實際覆蓋率可能略高於 N%",
           "長尾保護（件數）：cutoff ≤ 1 且會全數入選時，改留 > cutoff"],
          ORANGE, "#FDF6EE")

# ── 例子 ──
T(0.05, 0.500, "例子：同一分類 5 個 SKU，計算 Top 80%", size=11.2, weight="bold")
T(0.05, 0.484,
  "A 70、B 10、C 10、D 5、E 5（總和 100；門檻 80）→ B 累計達 80，C 與 B 同值 10 一併納入，實際覆蓋 90%。",
  size=8.6, color=SUB)

_rows = [
    ("A", "70", "70", "70%", "是"),
    ("B", "10", "80", "80%", "是（達標點）"),
    ("C", "10", "90", "90%", "是（同值納入）"),
    ("D", "5", "95", "95%", "否"),
    ("E", "5", "100", "100%", "否"),
]
_tx, _tw = 0.05, 0.520
_cols = [0.050, 0.118, 0.212, 0.316, 0.410]
_hdr = 0.468
rect(_tx, _hdr - 0.021, _tw, 0.021, HEAD_BG)
for _i, _h in enumerate(["SKU", "數值", "累計", "累計佔比"]):
    T(_cols[_i] + 0.006, _hdr - 0.0105, _h, size=9.0, color=INK, weight="bold")
T(_cols[4] + 0.070, _hdr - 0.0105, "Top 判定", size=9.0, color=INK,
  weight="bold", ha="center")
for _r, _row in enumerate(_rows):
    _ry = _hdr - 0.021 - 0.022 * (_r + 1)
    if _r % 2 == 1:
        rect(_tx, _ry, _tw, 0.022, ZEBRA)
    ax.plot([_tx, _tx + _tw], [_ry, _ry], color=LINE, lw=0.5, transform=ax.transAxes)
    for _i, _v in enumerate(_row[:4]):
        T(_cols[_i] + 0.006, _ry + 0.011, _v, size=8.8, color=INK)
    _yes = _r < 3
    _bg = GREEN_BG if _yes else GREY_BG
    _fg = GREEN if _yes else GREY
    rect(_cols[4] + 0.004, _ry + 0.002, 0.132, 0.018, _bg)
    T(_cols[4] + 0.070, _ry + 0.011, _row[4], size=8.4, color=_fg,
      weight="bold", ha="center")
ax.plot([_tx, _tx + _tw], [_hdr - 0.021 - 0.022 * 5] * 2,
        color=LINE, lw=0.7, transform=ax.transAxes)

# 右側例外卡
_rx, _rw, _ry0, _rh = 0.596, 0.354, 0.335, 0.133
box(_rx, _ry0, _rw, _rh, "#F7F9FB", ec=LINE, lw=0.9)
T(_rx + 0.012, _ry0 + _rh - 0.014, "優先於對照表的例外（依順序）",
  size=9.4, color=TEAL, weight="bold")
bullets(_rx + 0.012, _ry0 + _rh - 0.030, [
    "Item Status＝Discontinued → 留空",
    "Buyer＝123 - Cara Tsoi 且 RP Type＝ND → 需由Buyer決定",
    "Must Carry SKU List 命中 → 必需RF（優先於 16 情況表）",
    "金額口徑不可用 → 情況鍵末兩碼當 N",
    "取消自動填寫 → 一律留空（Must Carry 除外）",
])

# ── ③ 四個判定欄 ──
section(0.05, 0.320, "3", "四個 Top 判定欄 → 16 種情況")
box(0.05, 0.278, 0.90, 0.038, TEAL_BG)
box(0.05, 0.278, 0.006, 0.038, TEAL, r=0.003)
T(0.068, 0.306,
  "① 是否{店舖}的Top N%（件數）　② 是否同Shop Nature的Top N%（件數）　③ 是否{店舖}的Top N%（金額）　④ 是否同Shop Nature的Top N%（金額）",
  size=8.8, color=INK)
T(0.068, 0.291,
  "每欄只有「是／否」；情況鍵次序固定為 件數店舖 → 件數Nature → 金額店舖 → 金額Nature，Y＝是、N＝否（例：YNYN）",
  size=8.0, color=SUB)

# ── ④ 分級規則 ──
section(0.05, 0.262, "4", "SCT建議 分級：件數與金額各自判級，取較高者")
T(0.05, 0.244,
  "兩者皆是（3）＞僅同Nature（2）＞僅店舖（1）＞兩者皆非（0）　→　最終建議＝max（件數級別, 金額級別）",
  size=9.4, color=INK)

_tiers = [
    ("3　首選RF", "任一口徑「兩者皆是」", GREEN, GREEN_BG),
    ("2　次選RF", "較高級別為「僅同Nature」", TEAL, TEAL_BG),
    ("1　建議RF", "較高級別為「僅店舖」", ORANGE, ORANGE_BG),
    ("0　留空", "兩者皆非（由 Shop/OM 判斷）", GREY, "#EAEDF1"),
]
_cx = 0.05
for _name, _desc, _fg, _bg in _tiers:
    box(_cx, 0.192, 0.218, 0.044, _bg)
    box(_cx, 0.192, 0.005, 0.044, _fg, r=0.002)
    T(_cx + 0.012, 0.226, _name, size=10.2, color=_fg, weight="bold")
    T(_cx + 0.012, 0.207, _desc, size=8.0, color=INK)
    _cx += 0.227

# ── ⑤ 16 情況對照表 ──
section(0.05, 0.176, "5", "16 種情況對照表（預設「三級建議」；可逐格改）", ORANGE)

_gx, _gw = 0.05, 0.90
_col_ws = [0.16, 0.21, 0.21, 0.21, 0.21]
_xs = [_gx]
for _cw in _col_ws[:-1]:
    _xs.append(_xs[-1] + _cw * _gw)
_ghdr, _ghh, _grh = 0.156, 0.021, 0.021
rect(_gx, _ghdr - _ghh, _gw, _ghh, HEAD_BG)
_headers = ["件數＼金額", "YY 兩者皆是", "YN 僅店舖", "NY 僅同Nature", "NN 兩者皆非"]
for _i, _h in enumerate(_headers):
    T(_xs[_i] + 0.006, _ghdr - _ghh / 2, _h, size=8.8, color=INK, weight="bold")

_REC = {
    3: ("首選RF", GREEN, GREEN_BG),
    2: ("次選RF", TEAL, TEAL_BG),
    1: ("建議RF", ORANGE, ORANGE_BG),
    0: ("留空", GREY, GREY_BG),
}
_PAIR_LABEL = {"YY": "兩者皆是", "YN": "僅店舖", "NY": "僅同Nature", "NN": "兩者皆非"}


def _pair_tier(pair):
    site, nature = pair[0], pair[1]
    if site == "Y" and nature == "Y":
        return 3
    if nature == "Y":
        return 2
    if site == "Y":
        return 1
    return 0


_qty_pairs = ["YY", "YN", "NY", "NN"]
_val_pairs = ["YY", "YN", "NY", "NN"]
for _r, _qp in enumerate(_qty_pairs):
    _ry = _ghdr - _ghh - _grh * (_r + 1)
    rect(_xs[0], _ry, _col_ws[0] * _gw, _grh, ZEBRA)
    T(_xs[0] + 0.006, _ry + _grh / 2, f"{_qp} {_PAIR_LABEL[_qp]}",
      size=8.6, color=INK, weight="bold")
    for _j, _vp in enumerate(_val_pairs):
        _i = _j + 1
        _case = _qp + _vp
        _tier = max(_pair_tier(_qp), _pair_tier(_vp))
        _label, _fg, _bg = _REC[_tier]
        rect(_xs[_i], _ry, _col_ws[_i] * _gw, _grh, _bg, ec=LINE, lw=0.5)
        T(_xs[_i] + _col_ws[_i] * _gw / 2, _ry + _grh / 2,
          f"{_case}　{_label}", size=8.6, color=_fg, weight="bold", ha="center")

# ── 頁尾 ──
T(0.05, 0.040,
  "Y＝Top（是）、N＝非 Top（否）；情況鍵次序：件數店舖 → 件數同Nature → 金額店舖 → 金額同Nature。",
  size=7.9, color=SUB)
T(0.05, 0.026,
  "狹義「建議RF」只對應級別 1（僅店舖 Top）；廣義建議轉 RF 包括 首選RF／次選RF／建議RF／必需RF。SCT建議 只作參考，最終以「Shop 回覆新的NDRF」為準。",
  size=7.9, color=SUB)
T(0.05, 0.012,
  "切換 Top 70%／80% 或分組後須重新執行；重跑會移除舊比例的欄位。同 Nature 只有一間店時，Nature 判定與店舖判定結果相同。",
  size=7.9, color=SUB)

out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "assets", "shop_simplify_guide.png")
fig.savefig(out, dpi=140, facecolor="white")
print(out)
