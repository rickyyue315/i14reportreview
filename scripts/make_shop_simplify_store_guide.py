# -*- coding: utf-8 -*-
"""產生店舖精簡SKU模式（指定店舖／原模式）的店舖簡易圖解 PNG。

供 Excel「說明」工作表頂部嵌入使用，以店舖同事為主要讀者，
用 30 秒看懂回覆步驟、Export 填寫示範、SCT建議色卡與常見顏色。

輸出圖檔：
- assets/shop_simplify_store_guide_site.png（指定店舖模式）
- assets/shop_simplify_store_guide.png（原模式）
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

# 色盤（與 modes/shop_simplify.py 的 Excel 實際填色一致）
NAVY = "#1F3864"
INK = "#1E293B"
SUB = "#475569"
MUTED = "#64748B"
BORDER = "#CBD5E1"
BG_SOFT = "#F1F5F9"
BANNER_BG = "#E8F0FA"
TEAL = "#0F766E"
TEAL_BG = "#E6F4F1"
ACCENT_BLUE = "#1D4ED8"
ACCENT_BLUE_BG = "#EFF6FF"
REPLY_BORDER = "#0D9488"
REPLY_BG = "#F0FDFA"

# Excel 實際底色
XL_HEADER_BLUE = "#D9E2F3"
XL_GREEN = "#CCFF99"
XL_PURPLE = "#E4DFEC"
XL_PINK = "#F2DCDB"
XL_RED = "#FF9999"
XL_ORANGE = "#FFC000"
XL_COMPARE_BOTH = "#99E6CC"
XL_COMPARE_NEITHER = "#FFC7CE"

SCT_PREFERRED = "#CCFF99"
SCT_SECONDARY = "#FFEB9C"
SCT_RF = "#FFCC99"
SCT_MUST_CARRY = "#BDD7EE"
SCT_BUYER_ND = "#FFF2CC"
SCT_BLANK = "#D9D9D9"


def _render_guide(out_path: str, *, site_mode: bool) -> None:
    fig_w, fig_h = 12.6, 11.6
    fig = plt.figure(figsize=(fig_w, fig_h), dpi=150)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.patch.set_facecolor("white")

    def text(x, y, s, size=10, color=INK, weight="normal", ha="left", va="center", ls=1.38):
        ax.text(
            x, y, s, fontsize=size, color=color, fontweight=weight,
            ha=ha, va=va, transform=ax.transAxes, linespacing=ls,
        )

    def rbox(x, y, w, h, fc, ec="none", lw=0.9, r=0.008, ls_style="-"):
        ax.add_patch(
            FancyBboxPatch(
                (x, y), w, h,
                boxstyle=f"round,pad=0,rounding_size={r}",
                facecolor=fc, edgecolor=ec, linewidth=lw, linestyle=ls_style,
                transform=ax.transAxes,
            )
        )

    def rect(x, y, w, h, fc, ec="none", lw=0.6):
        ax.add_patch(
            plt.Rectangle(
                (x, y), w, h, facecolor=fc, edgecolor=ec,
                linewidth=lw, transform=ax.transAxes,
            )
        )

    def badge(x, y, label, bg=NAVY, fg="white", w=0.026, h=0.024, size=10.5):
        rbox(x, y - h / 2, w, h, bg, r=0.005)
        text(x + w / 2, y, label, size=size, color=fg, weight="bold", ha="center")

    def section_title(y, num, title, subtitle=""):
        badge(0.03, y, num, bg=NAVY, fg="white")
        text(0.066, y, title, size=12.5, color=NAVY, weight="bold")
        if subtitle:
            text(0.97, y, subtitle, size=8.8, color=MUTED, ha="right")

    # ── 頂部橫幅 ──
    rbox(0.03, 0.908, 0.94, 0.072, BANNER_BG, ec="#BFDBFE", lw=1.0, r=0.01)
    rbox(0.03, 0.908, 0.009, 0.072, NAVY, r=0.004)
    mode_tag = "店舖精簡SKU模式（指定店舖）" if site_mode else "店舖精簡SKU模式"
    text(0.055, 0.955, f"店舖回覆簡易圖解｜{mode_tag}", size=17.5, color=NAVY, weight="bold")
    text(
        0.055, 0.927,
        "無須研究複雜公式，只需在「Export」工作表填寫 2 欄；「SCT建議」僅作參考，最終以店舖回覆為準。",
        size=10.2, color=SUB, weight="bold",
    )

    # ── 第 1 區：三步完成回覆 ──
    section_title(0.876, "1", "三步完成回覆（30 秒速覽）", "其餘欄位均為參考資料，無須修改")

    steps = [
        (
            "步驟 ①", "打開「Export」工作表",
            "先看「SCT建議」與銷量作參考\n（建議不是指令，可按實際調整）",
            ACCENT_BLUE, ACCENT_BLUE_BG,
        ),
        (
            "步驟 ②", "填寫「Shop 回覆新的NDRF」",
            "每列只填 RF（繼續補貨）或 ND（不補貨）\n留空代表未回覆，交回前切勿漏填",
            TEAL, TEAL_BG,
        ),
        (
            "步驟 ③", "填寫「如果RF的Safety Qty」",
            "回覆 RF ➔ 填寫建議 Safety 數量\n回覆 ND ➔ 保持留空即可",
            "#B45309", "#FEF3C7",
        ),
    ]
    card_w = 0.288
    gap = 0.038
    y_step, h_step = 0.742, 0.112
    for i, (tag, head, desc, fg, bg) in enumerate(steps):
        cx = 0.03 + i * (card_w + gap)
        rbox(cx, y_step, card_w, h_step, bg, ec=fg, lw=1.1, r=0.01)
        rbox(cx + 0.014, y_step + h_step - 0.033, 0.068, 0.022, fg, r=0.005)
        text(cx + 0.048, y_step + h_step - 0.022, tag, size=8.8, color="white", weight="bold", ha="center")
        text(cx + 0.090, y_step + h_step - 0.022, head, size=10.2, color=INK, weight="bold")
        text(cx + 0.016, y_step + 0.040, desc, size=8.9, color=SUB, va="center", ls=1.48)
        if i < 2:
            ax.annotate(
                "", xy=(cx + card_w + gap - 0.005, y_step + h_step / 2),
                xytext=(cx + card_w + 0.005, y_step + h_step / 2),
                xycoords="axes fraction",
                arrowprops=dict(arrowstyle="-|>,head_width=0.35,head_length=0.5", color=NAVY, lw=2.0),
            )

    # ── 第 2 區：Export 填寫示範 ──
    section_title(0.706, "2", "「Export」工作表填寫示範", "只需填寫右側青色框內的 2 欄")

    # 表格欄位置
    tx, tw = 0.03, 0.94
    col_x = [0.030, 0.215, 0.295, 0.415, 0.575, 0.785]
    col_w = [0.185, 0.080, 0.120, 0.160, 0.210, 0.185]
    headers = [
        "SKU／貨品例子",
        "RP Type",
        "Sold Qty\n(P90D)",
        "SCT建議\n（系統參考）",
        "Shop 回覆新的NDRF",
        "如果RF的Safety Qty",
    ]
    header_bgs = [
        XL_HEADER_BLUE, XL_GREEN, XL_PURPLE, XL_HEADER_BLUE, "#CCFBF1", "#CCFBF1"
    ]

    # 右側兩欄頂部標示牌
    pill_x = col_x[4]
    pill_w = col_w[4] + col_w[5]
    rbox(pill_x, 0.658, pill_w, 0.026, TEAL, r=0.006)
    text(
        pill_x + pill_w / 2, 0.671,
        "▼ 店舖只需填寫這 2 欄（其餘欄位只供參考） ▼",
        size=9.2, color="white", weight="bold", ha="center",
    )

    # 表頭
    y_hdr = 0.614
    h_hdr = 0.042
    for i in range(6):
        rect(col_x[i], y_hdr, col_w[i], h_hdr, header_bgs[i], ec=BORDER, lw=0.8)
        text(
            col_x[i] + col_w[i] / 2, y_hdr + h_hdr / 2, headers[i],
            size=9.0, color=NAVY if i >= 4 else INK, weight="bold", ha="center", ls=1.22,
        )

    # 示範資料列
    demo_rows = [
        ("暢銷皇牌貨品", ("RF", XL_GREEN), ("45", XL_PURPLE), ("首選RF", SCT_PREFERRED), "RF", "6"),
        ("中低銷量貨品", ("RF", XL_GREEN), ("8", XL_PURPLE), ("次選RF／建議RF", SCT_SECONDARY), "RF 或 ND", "填數字／留空"),
        ("公司指定必賣", ("RF", XL_GREEN), ("5", XL_PURPLE), ("必需RF", SCT_MUST_CARRY), "RF（必賣）", "填數字"),
        ("過去 90 日無賣", ("ND", XL_RED), ("0", XL_PURPLE), ("（留空）", SCT_BLANK), "ND", "（留空）"),
        ("受限制貨品", ("ND", XL_RED), ("0", XL_PURPLE), ("需由Buyer決定", SCT_BUYER_ND), "先問 Buyer，勿自填 RF", "—"),
    ]
    row_h = 0.036
    for r_idx, (sku_label, rp, sold, sct, ans_ndrf, ans_safe) in enumerate(demo_rows):
        ry = y_hdr - (r_idx + 1) * row_h
        sku_bg = XL_PINK if r_idx == 3 else ("white" if r_idx % 2 == 0 else "#F8FAFC")
        rect(col_x[0], ry, col_w[0], row_h, sku_bg, ec=BORDER, lw=0.7)
        text(col_x[0] + 0.010, ry + row_h / 2, sku_label, size=8.8, color=INK, weight="bold")

        rect(col_x[1], ry, col_w[1], row_h, rp[1], ec=BORDER, lw=0.7)
        text(col_x[1] + col_w[1] / 2, ry + row_h / 2, rp[0], size=8.8, color=INK, weight="bold", ha="center")

        rect(col_x[2], ry, col_w[2], row_h, sold[1], ec=BORDER, lw=0.7)
        text(col_x[2] + col_w[2] / 2, ry + row_h / 2, sold[0], size=8.8, color=INK, ha="center")

        rect(col_x[3], ry, col_w[3], row_h, sct[1], ec=BORDER, lw=0.7)
        text(col_x[3] + col_w[3] / 2, ry + row_h / 2, sct[0], size=8.6, color=INK, weight="bold", ha="center")

        # 回覆兩欄
        reply_color = "#B91C1C" if r_idx == 4 else TEAL
        rect(col_x[4], ry, col_w[4], row_h, REPLY_BG, ec=BORDER, lw=0.7)
        text(col_x[4] + col_w[4] / 2, ry + row_h / 2, ans_ndrf, size=8.7, color=reply_color, weight="bold", ha="center")

        rect(col_x[5], ry, col_w[5], row_h, REPLY_BG, ec=BORDER, lw=0.7)
        text(col_x[5] + col_w[5] / 2, ry + row_h / 2, ans_safe, size=8.7, color=INK, weight="bold", ha="center")

    # 青色粗外框包圍需要填寫的 2 欄
    tbl_bottom = y_hdr - len(demo_rows) * row_h
    rect(pill_x, tbl_bottom, pill_w, h_hdr + len(demo_rows) * row_h, "none", ec=REPLY_BORDER, lw=2.0)

    # ── 第 3 區：一看就懂「SCT建議」 ──
    section_title(0.398, "3", "一看就懂「SCT建議」代表甚麼", "顏色與 Summary 工作表一致")

    if site_mode:
        sct_cards = [
            ("首選RF", SCT_PREFERRED, "本店及同類店舖均屬主力貨品", "建議做法：優先回覆 RF"),
            ("次選RF", SCT_SECONDARY, "同類店舖表現理想，具保留潛力", "建議做法：視陳列空間及客路回覆 RF"),
            ("建議RF", SCT_RF, "僅本店達標，同類店舖表現較弱", "建議做法：按店舖實際決定 RF 或 ND"),
            ("必需RF", SCT_MUST_CARRY, "公司指定必賣（Must Carry）", "建議做法：不論銷量一律回覆 RF"),
            ("需由Buyer決定", SCT_BUYER_ND, "Buyer 123 - Cara Tsoi 的 ND 貨品", "建議做法：先問 Buyer，勿自行填 RF"),
            ("（留空）", SCT_BLANK, "不預設建議（含停售品 Discontinued）", "建議做法：由 Shop／OM 自行決定"),
        ]
    else:
        sct_cards = [
            ("首選RF", SCT_PREFERRED, "件數及金額均屬本店主力貨品", "建議做法：優先回覆 RF"),
            ("次選RF", SCT_SECONDARY, "表現較首選略弱，具一定銷量", "建議做法：視陳列空間及客路回覆 RF"),
            ("建議RF", SCT_RF, "僅單一指標達標，表現較弱", "建議做法：按店舖實際決定 RF 或 ND"),
            ("必需RF", SCT_MUST_CARRY, "公司指定必賣（Must Carry）", "建議做法：不論銷量一律回覆 RF"),
            ("需由Buyer決定", SCT_BUYER_ND, "Buyer 123 - Cara Tsoi 的 ND 貨品", "建議做法：先問 Buyer，勿自行填 RF"),
            ("（留空）", SCT_BLANK, "不預設建議（含停售品 Discontinued）", "建議做法：由 Shop／OM 自行決定"),
        ]

    cw3 = 0.300
    cg3 = 0.020
    ch3 = 0.072
    for idx, (label, bg, desc, action) in enumerate(sct_cards):
        row_i = idx // 3
        col_i = idx % 3
        cx = 0.03 + col_i * (cw3 + cg3)
        cy = 0.304 - row_i * (ch3 + 0.014)
        rbox(cx, cy, cw3, ch3, "white", ec=BORDER, lw=0.9, r=0.008)
        # 左側實色色條
        rbox(cx, cy, 0.012, ch3, bg, r=0.004)
        # 標題膠囊
        pill_len = 0.118 if len(label) >= 6 else 0.086
        rbox(cx + 0.020, cy + ch3 - 0.028, pill_len, 0.021, bg, ec="#94A3B8", lw=0.5, r=0.005)
        text(cx + 0.020 + pill_len / 2, cy + ch3 - 0.0175, label, size=8.8, color=INK, weight="bold", ha="center")
        text(cx + 0.020, cy + 0.032, desc, size=8.4, color=INK)
        text(cx + 0.020, cy + 0.013, action, size=8.2, color=TEAL if label != "需由Buyer決定" else "#B91C1C", weight="bold")

    # ── 第 4 區：常見顏色速查 ──
    section_title(0.184, "4", "「Export」常見顏色速查", "一眼辨認重點貨品與異常狀態")

    colours = [
        (XL_RED, "紅底", "Discontinued／ND／無存貨"),
        (XL_PINK, "淡粉紅底", "過去 90 日無賣過"),
        (XL_GREEN, "綠底", "重點欄表頭／Top 主力（「是」）"),
        (XL_PURPLE, "紫底", "過去 90 日銷量（Sold Qty）"),
        (XL_ORANGE, "橙底", "Private Label 自家品牌"),
        (XL_COMPARE_BOTH, "青綠／粉紅", "對比欄：兩者皆是／兩者皆非"),
    ]
    ch4 = 0.042
    for idx, (swatch_bg, name, meaning) in enumerate(colours):
        row_i = idx // 3
        col_i = idx % 3
        cx = 0.03 + col_i * (cw3 + cg3)
        cy = 0.118 - row_i * (ch4 + 0.011)
        rbox(cx, cy, cw3, ch4, BG_SOFT, ec=BORDER, lw=0.7, r=0.007)
        if idx == 5:
            # 雙色塊：青綠＋粉紅
            rbox(cx + 0.010, cy + 0.009, 0.024, 0.024, XL_COMPARE_BOTH, ec="#94A3B8", lw=0.5, r=0.004)
            rbox(cx + 0.037, cy + 0.009, 0.024, 0.024, XL_COMPARE_NEITHER, ec="#94A3B8", lw=0.5, r=0.004)
            text(cx + 0.070, cy + 0.028, name, size=8.6, color=INK, weight="bold")
            text(cx + 0.070, cy + 0.012, meaning, size=8.0, color=SUB)
        else:
            rbox(cx + 0.010, cy + 0.009, 0.036, 0.024, swatch_bg, ec="#94A3B8", lw=0.5, r=0.004)
            text(cx + 0.055, cy + 0.028, name, size=8.6, color=INK, weight="bold")
            text(cx + 0.055, cy + 0.012, meaning, size=8.0, color=SUB)

    # ── 底部提示列 ──
    rbox(0.03, 0.016, 0.94, 0.034, "#F8FAFC", ec=BORDER, lw=0.8, r=0.006)
    tip = (
        "小提示：Export 預設只顯示回覆所需的 30 欄，其餘輔助欄已隱藏；如需核對 Top N% 計算或詳細組合，請向下捲動本頁附錄或查看「Summary」工作表。"
        if site_mode
        else "小提示：顏色與凍結窗格不影響篩選及排序；如需核對 Top N% 計算或詳細組合，請向下捲動本頁附錄或查看「Summary」工作表。"
    )
    text(0.046, 0.033, tip, size=8.5, color=SUB)

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    fig.savefig(out_path, dpi=150)
    plt.close(fig)


def main() -> None:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    site_out = os.path.join(root, "assets", "shop_simplify_store_guide_site.png")
    base_out = os.path.join(root, "assets", "shop_simplify_store_guide.png")
    _render_guide(site_out, site_mode=True)
    _render_guide(base_out, site_mode=False)
    print(f"已產生：{site_out}")
    print(f"已產生：{base_out}")


if __name__ == "__main__":
    main()
