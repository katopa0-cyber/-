#!/usr/bin/env python3
"""
日本のエチレンプラント再編状況 PowerPoint作成スクリプト
"""

import io
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import Polygon
from matplotlib.collections import PatchCollection
import matplotlib.patheffects as pe
from matplotlib.lines import Line2D
import matplotlib.ticker as ticker

from pptx import Presentation
from pptx.util import Inches, Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
import copy
import matplotlib
matplotlib.rcParams["font.family"] = "IPAGothic"
matplotlib.rcParams["axes.unicode_minus"] = False

# ============================================================
# データ定義
# ============================================================

STATUS_ACTIVE      = "稼働中・継続"
STATUS_STOP        = "停止予定"
STATUS_CONSOLIDATE = "集約先"
STATUS_REVIEW      = "停止検討中"
STATUS_SPINOFF     = "スピンオフ"

COLOR_HEX = {
    STATUS_ACTIVE:      "#27ae60",
    STATUS_STOP:        "#e74c3c",
    STATUS_CONSOLIDATE: "#2980b9",
    STATUS_REVIEW:      "#f39c12",
    STATUS_SPINOFF:     "#8e44ad",
}

def hex2rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))

PLANTS = [
    dict(
        name="三菱ケミカル\n鹿島",       short="三菱ケミカル 鹿島",
        location="茨城県鹿嶋市",         region="東日本",
        lon=140.65, lat=35.97,
        capacity=55, status=STATUS_ACTIVE,
        detail="55万トン/年\n稼働継続",   year=None,
        note="",
    ),
    dict(
        name="三井化学\n千葉(LLP集約先)", short="三井化学 千葉",
        location="千葉県市原市",          region="東日本",
        lon=140.08, lat=35.53,
        capacity=55, status=STATUS_CONSOLIDATE,
        detail="55万トン/年\n集約先（2027年度）", year=2027,
        note="出光興産側を停止し\n三井化学装置に集約\n（2025年12月 最終合意）",
    ),
    dict(
        name="出光興産\n千葉(LLP停止)",  short="出光興産 千葉",
        location="千葉県市原市",          region="東日本",
        lon=140.16, lat=35.57,
        capacity=37, status=STATUS_STOP,
        detail="37万トン/年\n2027年度 停止予定", year=2027,
        note="三井化学側(LLP)へ集約",
    ),
    dict(
        name="京葉エチレン\n(住友・丸善)",short="京葉エチレン",
        location="千葉県市原市",          region="東日本",
        lon=140.22, lat=35.45,
        capacity=69, status=STATUS_CONSOLIDATE,
        detail="69万トン/年\n集約先", year=2026,
        note="丸善石油化学の自社設備を停止し\n京葉エチレンに集約",
    ),
    dict(
        name="丸善石油化学\n千葉(停止)",  short="丸善石油化学",
        location="千葉県市原市",          region="東日本",
        lon=140.04, lat=35.43,
        capacity=48, status=STATUS_STOP,
        detail="48万トン/年\n2026年度 停止予定", year=2026,
        note="京葉エチレンへ集約\n（コスモ・丸善・住友）",
    ),
    dict(
        name="ENEOSマテリアルズ\n川崎",  short="ENEOS 川崎",
        location="神奈川県川崎市",        region="東日本",
        lon=139.72, lat=35.52,
        capacity=50, status=STATUS_REVIEW,
        detail="停止検討中",              year=None,
        note="一部停止を視野に\n生産体制再構築を検討",
    ),
    dict(
        name="東ソー\n四日市",            short="東ソー 四日市",
        location="三重県四日市市",        region="中部",
        lon=136.61, lat=34.97,
        capacity=45, status=STATUS_ACTIVE,
        detail="稼働継続方針\n（保持を明言）", year=None,
        note="四日市唯一のプラント\n国内最大のエチレンバイヤーへ供給",
    ),
    dict(
        name="三菱ケミカル・旭化成\n水島(AMEC)",short="水島 AMEC",
        location="岡山県倉敷市水島",      region="西日本",
        lon=133.77, lat=34.50,
        capacity=95, status=STATUS_STOP,
        detail="95.1万トン/年\n2030年度 停止予定", year=2030,
        note="三菱ケミカル・旭化成 共同運営\n大阪（三井化学）へ集約\n(2026年1月 発表)",
    ),
    dict(
        name="三井化学\n大阪(泉北)",      short="三井化学 大阪",
        location="大阪府高石市",          region="西日本",
        lon=135.44, lat=34.52,
        capacity=45, status=STATUS_CONSOLIDATE,
        detail="45.5万トン/年\n西日本集約先", year=2030,
        note="旭化成・三菱ケミカルGから集約受入\n投資規模212億円\n補助金104億円上限",
    ),
    dict(
        name="出光興産\n周南(徳山)",      short="出光 周南",
        location="山口県周南市",          region="西日本",
        lon=131.81, lat=34.05,
        capacity=50, status=STATUS_ACTIVE,
        detail="稼働継続",                year=None,
        note="",
    ),
    dict(
        name="クラサスケミカル\n大分",     short="クラサス 大分",
        location="大分県大分市",          region="九州",
        lon=131.55, lat=33.25,
        capacity=67, status=STATUS_SPINOFF,
        detail="67万トン/年\n2025年スピンオフ", year=2025,
        note="レゾナックから分社\n（クラサスケミカル設立）\n将来的な独立上場を目指す",
    ),
]

# ============================================================
# 日本地図：簡略ポリゴン座標 (lon, lat)
# ============================================================
HONSHU = np.array([
    [130.9, 33.9],[131.5, 34.0],[131.9, 34.3],[132.5, 34.2],
    [133.0, 34.4],[133.5, 34.4],[134.0, 34.5],[134.5, 34.6],
    [135.0, 34.3],[135.3, 33.9],[135.5, 34.3],[135.8, 34.6],
    [136.2, 34.8],[136.8, 34.7],[137.2, 34.6],[137.8, 34.8],
    [138.5, 34.9],[139.0, 34.9],[139.2, 35.1],[139.7, 35.3],
    [140.1, 35.5],[140.5, 35.7],[140.8, 36.0],[141.2, 36.8],
    [141.5, 37.5],[141.4, 38.5],[141.3, 39.0],[141.5, 39.7],
    [141.0, 40.2],[140.9, 40.5],[141.3, 41.0],[141.0, 41.3],
    [140.5, 41.0],[140.7, 40.5],[140.2, 40.0],[139.7, 39.8],
    [139.2, 39.2],[138.8, 38.5],[138.5, 38.0],[138.0, 37.5],
    [137.5, 37.0],[137.0, 36.8],[136.5, 36.6],[136.0, 36.2],
    [135.5, 35.8],[135.2, 35.6],[134.8, 35.5],[134.3, 35.5],
    [133.7, 35.5],[133.0, 35.4],[132.5, 35.3],[132.0, 34.9],
    [131.5, 34.8],[131.0, 34.5],[130.9, 33.9],
])

KYUSHU = np.array([
    [130.2, 31.5],[130.8, 31.3],[131.2, 31.4],[131.5, 31.6],
    [131.8, 32.0],[131.7, 32.5],[131.3, 32.8],[131.0, 33.2],
    [130.8, 33.5],[130.5, 33.8],[130.2, 33.7],[129.8, 33.5],
    [129.6, 33.0],[129.6, 32.5],[130.0, 32.0],[130.2, 31.5],
])

SHIKOKU = np.array([
    [132.4, 33.5],[133.0, 33.3],[133.5, 33.2],[134.0, 33.3],
    [134.5, 33.6],[134.8, 33.9],[134.7, 34.2],[134.2, 34.4],
    [133.5, 34.3],[132.8, 34.1],[132.4, 33.9],[132.2, 33.7],
    [132.4, 33.5],
])

HOKKAIDO = np.array([
    [140.0, 41.5],[141.0, 41.5],[141.5, 42.0],[142.0, 42.5],
    [143.0, 43.5],[144.5, 44.5],[145.0, 44.3],[145.3, 44.1],
    [144.5, 43.5],[143.8, 43.2],[143.0, 43.0],[142.5, 42.5],
    [141.5, 42.0],[141.0, 42.0],[141.0, 43.0],[141.5, 43.5],
    [141.5, 44.0],[140.7, 44.0],[140.3, 43.7],[140.0, 43.2],
    [139.5, 42.5],[140.0, 42.0],[140.0, 41.5],
])

# ============================================================
# ヘルパー関数
# ============================================================

def fig_to_image_bytes(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight",
                facecolor=fig.get_facecolor())
    buf.seek(0)
    return buf


def add_slide(prs, layout_idx=6):
    layout = prs.slide_layouts[layout_idx]
    return prs.slides.add_slide(layout)


def set_bg(slide, r, g, b):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(r, g, b)


def add_textbox(slide, text, left, top, width, height,
                font_size=14, bold=False, color=(255, 255, 255),
                align=PP_ALIGN.LEFT, font_name="Meiryo"):
    txBox = slide.shapes.add_textbox(
        Cm(left), Cm(top), Cm(width), Cm(height))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*color)
    run.font.name = font_name
    return txBox


def add_rect(slide, left, top, width, height, fill_rgb, line_rgb=None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Cm(left), Cm(top), Cm(width), Cm(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*fill_rgb)
    if line_rgb:
        shape.line.color.rgb = RGBColor(*line_rgb)
        shape.line.width = Pt(0.5)
    else:
        shape.line.fill.background()
    return shape


def add_image_from_buf(slide, buf, left, top, width, height):
    slide.shapes.add_picture(buf, Cm(left), Cm(top), Cm(width), Cm(height))


# ============================================================
# 地図画像を生成
# ============================================================

def make_map_figure(highlight_region=None, figsize=(12, 10)):
    """日本地図とプラントプロット"""
    OCEAN  = "#d6eaf8"
    LAND   = "#eaf5ea"
    BORDER = "#aab7b8"

    fig, ax = plt.subplots(figsize=figsize, facecolor=OCEAN)
    ax.set_facecolor(OCEAN)

    for coords in [HONSHU, KYUSHU, SHIKOKU, HOKKAIDO]:
        poly = Polygon(coords, closed=True,
                       facecolor=LAND, edgecolor=BORDER, linewidth=0.8)
        ax.add_patch(poly)

    # --- プロット ---
    plotted = set()
    for p in PLANTS:
        c = COLOR_HEX[p["status"]]
        size = max(120, p["capacity"] * 2.5)

        # 同一地点のオフセット処理（千葉は密集）
        key = (round(p["lon"], 1), round(p["lat"], 1))
        offset_x = {"三井化学 千葉": -0.12, "出光興産 千葉": 0.12,
                     "京葉エチレン": 0.06, "丸善石油化学": -0.06}.get(p["short"], 0)
        offset_y = {"三井化学 千葉":  0.08, "出光興産 千葉": 0.12,
                     "京葉エチレン": -0.08, "丸善石油化学": -0.12}.get(p["short"], 0)

        lx = p["lon"] + offset_x
        ly = p["lat"] + offset_y

        ax.scatter(lx, ly, s=size, c=c, zorder=5,
                   edgecolors="white", linewidths=1.2, alpha=0.92)

        # 停止予定は×マーカー追加
        if p["status"] in (STATUS_STOP, STATUS_REVIEW):
            ax.scatter(lx, ly, s=size * 0.35, c="white",
                       marker="x", zorder=6, linewidths=1.5)

        # ラベル
        short = p["short"]
        ha = "left"
        dx, dy = 0.08, 0.05
        if p["lon"] < 133:
            ha, dx = "right", -0.08
        ax.annotate(
            short,
            xy=(lx, ly), xytext=(lx + dx, ly + dy),
            fontsize=6.5, fontfamily="sans-serif",
            color="#1a1a1a", zorder=7,
            bbox=dict(boxstyle="round,pad=0.2", fc="white", alpha=0.75, ec="none"),
        )

    # --- 凡例 ---
    legend_items = [
        mpatches.Patch(color=COLOR_HEX[s], label=s)
        for s in [STATUS_ACTIVE, STATUS_CONSOLIDATE, STATUS_STOP,
                  STATUS_REVIEW, STATUS_SPINOFF]
    ]
    ax.legend(handles=legend_items, loc="lower right",
              fontsize=8, framealpha=0.9, title="ステータス",
              title_fontsize=8)

    # --- 目盛り・範囲 ---
    ax.set_xlim(128.5, 146)
    ax.set_ylim(30.5, 45.5)
    ax.set_xlabel("経度", fontsize=8, color="#555")
    ax.set_ylabel("緯度", fontsize=8, color="#555")
    ax.tick_params(labelsize=7, colors="#777")
    ax.set_title("日本のエチレンプラント再編マップ（2024〜2030年）",
                 fontsize=13, fontweight="bold", pad=10, color="#1a3a5c")

    # 円の大きさ凡例
    for cap, label in [(45, "〜45万t"), (70, "〜70万t"), (95, "〜95万t")]:
        ax.scatter([], [], s=cap * 2.5, c="#aaa", alpha=0.7,
                   edgecolors="white", linewidths=1,
                   label=f"生産能力 {label}")
    ax.legend(handles=legend_items + [
        Line2D([0],[0], marker='o', color='w', markerfacecolor='#aaa',
               markersize=ms, label=lbl)
        for ms, lbl in [(7,'〜45万t'),(9,'〜70万t'),(11,'〜95万t')]
    ], loc="lower right", fontsize=7.5, framealpha=0.92,
       title="ステータス / 生産能力", title_fontsize=7.5,
       ncol=1)

    fig.tight_layout(pad=0.5)
    return fig


# ============================================================
# タイムライン画像を生成
# ============================================================

def make_timeline_figure(figsize=(13, 4.5)):
    fig, ax = plt.subplots(figsize=figsize, facecolor="#f8f9fa")
    ax.set_facecolor("#f8f9fa")
    ax.axis("off")

    years = [2025, 2026, 2027, 2028, 2029, 2030, 2031, 2034]
    y_axis = 0.5

    # 軸線
    ax.axhline(y=y_axis, xmin=0.03, xmax=0.97,
               color="#2c3e50", linewidth=2, zorder=1)

    # 年マーカー
    for yr in years:
        x = (yr - 2024.5) / (2034.5 - 2024.5)
        ax.plot(x, y_axis, "o", color="#2c3e50", markersize=8, zorder=2)
        ax.text(x, y_axis - 0.12, str(yr), ha="center", va="top",
                fontsize=9, color="#2c3e50", fontweight="bold")

    events = [
        (2025,  0.80, "#8e44ad",
         "クラサスケミカル設立\n(レゾナックからスピンオフ)"),
        (2025,  0.75, "#f39c12",
         "千葉LLP集約の最終合意\n(三井化学×出光興産)"),
        (2026,  0.20, "#e74c3c",
         "丸善石油化学\nエチレン設備 停止\n→京葉エチレンへ集約"),
        (2027,  0.80, "#e74c3c",
         "出光興産 千葉LLP設備 停止\n→三井化学装置へ集約"),
        (2030,  0.20, "#e74c3c",
         "水島(AMEC) 停止\n→大阪(三井化学)へ集約\n(旭化成×三菱ケミカル×三井化学)"),
        (2034,  0.80, "#27ae60",
         "水島でRevolefin™\nグリーン化学品\n商用生産開始"),
    ]

    for i, (yr, y_off, color, label) in enumerate(events):
        x = (yr - 2024.5) / (2034.5 - 2024.5)
        above = y_off > 0.5
        ytext  = y_axis + (y_off - 0.5) * 2.2
        ystem  = y_axis + (0.18 if above else -0.18) * np.sign(y_off - 0.5)

        ax.annotate(
            label,
            xy=(x, y_axis),
            xytext=(x, ytext),
            ha="center",
            va="bottom" if above else "top",
            fontsize=7.8,
            color=color,
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.3", fc="white",
                      ec=color, linewidth=1.2, alpha=0.93),
            arrowprops=dict(arrowstyle="-", color=color, lw=1.2),
            zorder=5,
        )

    ax.set_xlim(0, 1)
    ax.set_ylim(-1.0, 1.8)
    ax.set_title("エチレンプラント再編 タイムライン",
                 fontsize=12, fontweight="bold", color="#1a3a5c", pad=6)
    fig.tight_layout(pad=0.5)
    return fig


# ============================================================
# 生産能力棒グラフを生成
# ============================================================

def make_capacity_bar(figsize=(10, 4)):
    fig, ax = plt.subplots(figsize=figsize, facecolor="#f8f9fa")
    ax.set_facecolor("#f8f9fa")

    categories = [
        ("現在\n（2024年）", 640, "#2980b9"),
        ("停止後\n（2028年頃）", 640 - 37 - 48, "#e74c3c"),
        ("西日本集約後\n（2031年頃）", 640 - 37 - 48 - (95 - 45), "#e67e22"),
        ("2050年\n需要予測", 350, "#27ae60"),
    ]

    labels = [c[0] for c in categories]
    values = [c[1] for c in categories]
    colors = [c[2] for c in categories]

    bars = ax.bar(labels, values, color=colors, alpha=0.85,
                  edgecolor="white", linewidth=1.2, width=0.55)

    for bar, val in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2,
                bar.get_height() + 5,
                f"{val}万t", ha="center", va="bottom",
                fontsize=10, fontweight="bold", color="#2c3e50")

    ax.axhline(y=350, color="#27ae60", linestyle="--",
               linewidth=1.5, alpha=0.6, label="2050年需要予測（300〜400万t）")
    ax.set_ylabel("エチレン生産能力（万トン/年）", fontsize=9)
    ax.set_ylim(0, 720)
    ax.set_title("エチレン生産能力の推移イメージ", fontsize=11,
                 fontweight="bold", color="#1a3a5c")
    ax.legend(fontsize=8, loc="upper right")
    ax.tick_params(axis="x", labelsize=9)
    ax.spines[["top", "right"]].set_visible(False)
    ax.yaxis.grid(True, alpha=0.3)
    ax.set_axisbelow(True)
    fig.tight_layout(pad=0.8)
    return fig


# ============================================================
# PowerPoint 作成
# ============================================================

DARK_BLUE  = (15,  55,  95)
MID_BLUE   = (41, 128, 185)
LIGHT_BLUE = (214, 234, 248)
WHITE      = (255, 255, 255)
DARK_GRAY  = (44,  62,  80)
ACCENT_RED = (231, 76,  60)
ACCENT_GRN = (39, 174,  96)
ACCENT_YLW = (241, 196,  15)

SLIDE_W = Cm(33.867)   # 16:9
SLIDE_H = Cm(19.05)


def build_pptx(output_path="japan_ethylene_plants.pptx"):
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    # ====================================================
    # Slide 1: タイトル
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, *DARK_BLUE)

    # 装飾帯
    add_rect(slide, 0, 5.5, 33.867, 8.0, MID_BLUE)
    add_rect(slide, 0, 5.3, 33.867, 0.35, ACCENT_YLW)
    add_rect(slide, 0, 13.4, 33.867, 0.35, ACCENT_YLW)

    add_textbox(slide,
                "日本のエチレンプラント 再編マップ",
                1.5, 6.2, 30.0, 3.5,
                font_size=34, bold=True,
                color=WHITE, align=PP_ALIGN.CENTER)

    add_textbox(slide,
                "〜 第4次再編の全体像と各拠点の動向 〜",
                1.5, 9.5, 30.0, 1.5,
                font_size=18, bold=False,
                color=(200, 220, 255), align=PP_ALIGN.CENTER)

    add_textbox(slide,
                "2024〜2030年 最新動向",
                1.5, 11.5, 30.0, 1.2,
                font_size=14, bold=False,
                color=(180, 200, 230), align=PP_ALIGN.CENTER)

    add_textbox(slide,
                "出所：各社プレスリリース、日本経済新聞、石油化学工業協会 等",
                1.5, 16.5, 30.0, 1.2,
                font_size=10, color=(160, 185, 210), align=PP_ALIGN.CENTER)

    # ====================================================
    # Slide 2: 業界背景
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, 248, 249, 250)

    add_rect(slide, 0, 0, 33.867, 2.4, DARK_BLUE)
    add_textbox(slide, "業界背景：なぜ今、再編が必要か",
                1.0, 0.3, 31.0, 1.8,
                font_size=22, bold=True, color=WHITE)

    cards = [
        ("📉 稼働率の低迷",
         "• 好調の目安90%を2年以上連続で下回る\n• 2024年平均稼働率は約80%前後\n• 過剰設備：約130万トン（2〜3基分）",
         (41, 128, 185)),
        ("🌏 中国の大増設",
         "• 中国で大型石化プラントが相次ぎ新増設\n• アジア市場で大幅な供給過剰が発生\n• 輸入品との価格競争が激化",
         (231, 76, 60)),
        ("🌿 脱炭素への対応",
         "• 2050年カーボンニュートラル目標\n• 老朽プラントの更新投資が必要\n• 集約によりグリーン投資を集中",
         (39, 174, 96)),
        ("📊 需要減少の見通し",
         "• 2023年国内エチレン生産：約532万トン\n• 2050年需要予測：300〜400万トン\n• 長期的な設備適正化が不可避",
         (142, 68, 173)),
    ]

    for i, (title, body, color) in enumerate(cards):
        col = i % 2
        row = i // 2
        lx = 1.0 + col * 16.4
        ty = 3.0 + row * 7.2

        add_rect(slide, lx, ty, 15.6, 6.5, color,
                 line_rgb=(255, 255, 255))
        add_textbox(slide, title,
                    lx + 0.4, ty + 0.3, 14.8, 1.5,
                    font_size=14, bold=True, color=WHITE)
        add_textbox(slide, body,
                    lx + 0.4, ty + 1.7, 14.8, 4.5,
                    font_size=11.5, color=WHITE)

    # ====================================================
    # Slide 3: 日本地図
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, *LIGHT_BLUE)

    add_rect(slide, 0, 0, 33.867, 2.2, DARK_BLUE)
    add_textbox(slide, "エチレンプラント位置マップ",
                1.0, 0.25, 31.0, 1.7,
                font_size=22, bold=True, color=WHITE)

    fig = make_map_figure(figsize=(13, 10))
    buf = fig_to_image_bytes(fig)
    plt.close(fig)
    add_image_from_buf(slide, buf, 0.5, 2.3, 22.5, 16.4)

    # 右側：凡例＋プラントリスト
    add_rect(slide, 23.4, 2.3, 10.0, 16.4, WHITE, line_rgb=DARK_BLUE)
    add_textbox(slide, "プラント一覧",
                23.6, 2.5, 9.6, 1.0,
                font_size=12, bold=True, color=DARK_BLUE)

    for i, p in enumerate(PLANTS):
        c_hex = COLOR_HEX[p["status"]]
        r, g, b = hex2rgb(c_hex)
        ty = 3.6 + i * 1.35
        add_rect(slide, 23.5, ty, 0.45, 0.7, (r, g, b))
        add_textbox(slide,
                    f"{p['short']}\n{p['detail'].splitlines()[0]}",
                    24.1, ty - 0.05, 9.0, 1.1,
                    font_size=8.5, color=DARK_GRAY)

    # ====================================================
    # Slide 4: 東日本（千葉地区）再編詳細
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, 248, 249, 250)

    add_rect(slide, 0, 0, 33.867, 2.2, (22, 60, 100))
    add_textbox(slide, "東日本の動向 ── 千葉地区を中心とした集約",
                1.0, 0.25, 31.0, 1.7,
                font_size=22, bold=True, color=WHITE)

    chiba_plants = [p for p in PLANTS if p["region"] == "東日本"]
    col_colors = {
        STATUS_CONSOLIDATE: (41, 128, 185),
        STATUS_STOP:        (192, 57, 43),
        STATUS_ACTIVE:      (39, 174, 96),
        STATUS_REVIEW:      (211, 84, 0),
    }

    for i, p in enumerate(chiba_plants):
        col = i % 3
        row = i // 3
        lx = 0.8 + col * 10.9
        ty = 2.5 + row * 8.2
        color = col_colors.get(p["status"], DARK_GRAY)
        add_rect(slide, lx, ty, 10.3, 7.7, color)

        # ステータスバッジ
        add_rect(slide, lx + 0.2, ty + 0.2, 9.9, 1.0,
                 (255, 255, 255))
        add_textbox(slide, f"【{p['status']}】",
                    lx + 0.3, ty + 0.2, 9.6, 1.0,
                    font_size=10, bold=True,
                    color=color, align=PP_ALIGN.CENTER)

        add_textbox(slide, p["short"],
                    lx + 0.3, ty + 1.4, 9.6, 1.3,
                    font_size=13, bold=True, color=WHITE)

        add_textbox(slide, f"📍 {p['location']}",
                    lx + 0.3, ty + 2.7, 9.6, 0.8,
                    font_size=9, color=(200, 230, 255))

        add_textbox(slide, p["detail"],
                    lx + 0.3, ty + 3.5, 9.6, 1.5,
                    font_size=10.5, bold=True, color=ACCENT_YLW)

        if p["note"]:
            add_textbox(slide, p["note"],
                        lx + 0.3, ty + 5.0, 9.6, 2.5,
                        font_size=9.5, color=WHITE)

    # ====================================================
    # Slide 5: 西日本 ── 水島→大阪集約
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, 248, 249, 250)

    add_rect(slide, 0, 0, 33.867, 2.2, (22, 90, 60))
    add_textbox(slide, "西日本の動向 ── 水島から大阪へ、旭化成・三菱ケミカル・三井化学",
                1.0, 0.25, 31.0, 1.7,
                font_size=20, bold=True, color=WHITE)

    # 左：停止（水島）
    add_rect(slide, 0.8, 2.5, 15.0, 14.0, (192, 57, 43))
    add_textbox(slide, "【停 止】水島コンビナート (AMEC)",
                1.2, 2.7, 14.2, 1.3, font_size=14, bold=True, color=WHITE)
    add_textbox(slide,
                "📍 岡山県倉敷市水島\n"
                "🏭 三菱ケミカル × 旭化成 共同運営\n"
                "⚡ 生産能力：95.1万トン/年\n\n"
                "▶ 2030年度をめどに操業停止\n\n"
                "• 旭化成・三菱ケミカルGが折半出資する\n"
                "  水島地区プラントを停止\n"
                "• 跡地は3社共同でグリーン化活用を検討\n"
                "• 旭化成の Revolefin™ 技術\n"
                "  （バイオエタノール→オレフィン）を\n"
                "  水島に設置→2034年商用生産開始",
                1.2, 4.2, 14.2, 12.0,
                font_size=11, color=WHITE)

    # 矢印
    add_textbox(slide, "→\n集約", 16.2, 8.5, 2.0, 3.0,
                font_size=20, bold=True,
                color=(241, 196, 15), align=PP_ALIGN.CENTER)

    # 右：集約先（大阪）
    add_rect(slide, 18.5, 2.5, 14.8, 14.0, (41, 128, 185))
    add_textbox(slide, "【集約先】大阪・泉北コンビナート",
                18.9, 2.7, 14.0, 1.3, font_size=14, bold=True, color=WHITE)
    add_textbox(slide,
                "📍 大阪府高石市\n"
                "🏭 三井化学（大阪石油化学）\n"
                "⚡ 生産能力：45.5万トン/年（集約後）\n\n"
                "▶ 2030年度集約完了目標\n\n"
                "• 旭化成・三菱ケミカルGの生産を受入\n"
                "• 3社の西日本エチレン能力が\n"
                "  95.1万t → 45.5万t（▲52%）\n\n"
                "【投資概要】\n"
                "• 総投資額：212億円\n"
                "• 補助金：上限104億円\n"
                "  （経産省 脱炭素支援事業）\n\n"
                "• 2026年1月 基本契約締結",
                18.9, 4.2, 14.0, 12.0,
                font_size=11, color=WHITE)

    # ====================================================
    # Slide 6: タイムライン
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, 248, 249, 250)

    add_rect(slide, 0, 0, 33.867, 2.2, DARK_BLUE)
    add_textbox(slide, "再編スケジュール タイムライン",
                1.0, 0.25, 31.0, 1.7,
                font_size=22, bold=True, color=WHITE)

    fig = make_timeline_figure(figsize=(14, 5))
    buf = fig_to_image_bytes(fig)
    plt.close(fig)
    add_image_from_buf(slide, buf, 0.5, 2.3, 32.8, 9.5)

    # 下部：要点テーブル
    add_rect(slide, 0.5, 12.0, 32.8, 6.8, WHITE, line_rgb=DARK_BLUE)
    headers = ["時期", "事案", "停止設備", "集約先"]
    col_ws  = [3.5, 10.0, 10.8, 8.0]
    col_xs  = [0.7]
    for w in col_ws[:-1]:
        col_xs.append(col_xs[-1] + w + 0.1)

    for j, (h, cx) in enumerate(zip(headers, col_xs)):
        add_rect(slide, cx, 12.1, col_ws[j], 0.95, DARK_BLUE)
        add_textbox(slide, h, cx + 0.1, 12.1, col_ws[j] - 0.1, 0.95,
                    font_size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    rows = [
        ("2025年1月",  "クラサスケミカル設立",      "レゾナック大分事業分社",   "独立運営（将来上場）"),
        ("2025年12月", "千葉LLP集約 最終合意",       "出光興産 千葉37万t",       "三井化学 千葉55万t"),
        ("2026年度",   "千葉①集約",                 "丸善石油化学 千葉48万t",   "京葉エチレン 69万t"),
        ("2027年度",   "千葉②集約",                 "出光興産 千葉LLP37万t",    "三井化学 千葉LLP55万t"),
        ("2030年度",   "西日本集約",                 "水島AMEC 95.1万t",         "三井化学 大阪 45.5万t"),
        ("2034年度",   "グリーン化学品商用化",       "—",                        "旭化成Revolefin™ 水島"),
    ]

    for ri, row_data in enumerate(rows):
        bg = (240, 245, 255) if ri % 2 == 0 else WHITE
        ty = 13.1 + ri * 0.95
        for j, (val, cx) in enumerate(zip(row_data, col_xs)):
            add_rect(slide, cx, ty, col_ws[j], 0.9, bg)
            add_textbox(slide, val, cx + 0.1, ty + 0.02, col_ws[j] - 0.1, 0.9,
                        font_size=8.8, color=DARK_GRAY)

    # ====================================================
    # Slide 7: 生産能力の変化（棒グラフ）
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, 248, 249, 250)

    add_rect(slide, 0, 0, 33.867, 2.2, (100, 50, 10))
    add_textbox(slide, "生産能力の変化イメージ",
                1.0, 0.25, 31.0, 1.7,
                font_size=22, bold=True, color=WHITE)

    fig = make_capacity_bar(figsize=(11, 5.5))
    buf = fig_to_image_bytes(fig)
    plt.close(fig)
    add_image_from_buf(slide, buf, 1.5, 2.5, 22.0, 13.5)

    # 右側コメント
    points = [
        ("現在（2024年）",    "•  12基稼働\n• 640万トン/年\n• 稼働率80%前後",          (41, 128, 185)),
        ("千葉2件集約後\n（2028年頃）",
         "• ▲85万トン削減\n• 丸善48万t+出光37万t停止\n• 555万トン/年に",             (231, 76, 60)),
        ("西日本集約後\n（2031年頃）",
         "• さらに▲50万トン削減\n• 水島停止・大阪集約\n• 505万トン/年に",            (230, 126, 34)),
        ("2050年\n需要予測",   "• 300〜400万トン\n• さらなる再編が必要\n• 脱炭素化が鍵",  (39, 174, 96)),
    ]
    for i, (ttl, body, color) in enumerate(points):
        ty = 2.8 + i * 4.0
        add_rect(slide, 24.0, ty, 9.3, 3.7, color)
        add_textbox(slide, ttl, 24.3, ty + 0.2, 8.8, 1.0,
                    font_size=10, bold=True, color=WHITE)
        add_textbox(slide, body, 24.3, ty + 1.2, 8.8, 2.3,
                    font_size=9.5, color=WHITE)

    # ====================================================
    # Slide 8: まとめ・今後の展望
    # ====================================================
    slide = add_slide(prs, 6)
    set_bg(slide, *DARK_BLUE)

    add_rect(slide, 0, 0, 33.867, 2.4, MID_BLUE)
    add_textbox(slide, "まとめ ── 第4次エチレン再編の全体像と今後の展望",
                1.0, 0.3, 31.0, 1.8,
                font_size=20, bold=True, color=WHITE)

    summary_items = [
        ("🏭 東日本（千葉）",
         "• 丸善石油化学 自社48万t停止 → 京葉エチレン集約（2026年度）\n"
         "• 出光興産 千葉37万t停止 → 三井化学LLP装置集約（2027年度）\n"
         "• 千葉コンビナートで計85万トンの能力削減が決定",
         MID_BLUE),
        ("🏭 西日本（水島→大阪）",
         "• 三菱ケミカル・旭化成の水島AMEC（95.1万t）を2030年度停止\n"
         "• 三井化学大阪拠点（45.5万t）に集約、3社でグリーン化推進\n"
         "• 2034年には旭化成Revolefin™でグリーン基礎化学品商用化",
         (22, 90, 60)),
        ("🔄 その他の動向",
         "• ENEOSマテリアルズ川崎：一部停止を視野に検討中\n"
         "• クラサスケミカル（大分）：レゾナックからスピンオフ、独立上場目指す\n"
         "• 東ソー四日市・出光興南(徳山)：保持・稼働継続の方針",
         (100, 50, 10)),
        ("📈 今後の展望",
         "• 2050年の国内エチレン需要：300〜400万トンが経産省予測\n"
         "• 現状の再編完了後でも500万トン超が残り、さらなる再編が不可避\n"
         "• 中国の供給過剰・脱炭素・DXが石化産業の将来を左右する",
         (70, 30, 120)),
    ]

    for i, (ttl, body, color) in enumerate(summary_items):
        col = i % 2
        row = i // 2
        lx = 0.8 + col * 16.4
        ty = 2.8 + row * 7.8
        r, g, b = color
        add_rect(slide, lx, ty, 15.8, 7.3, (r, g, b))
        add_textbox(slide, ttl, lx + 0.4, ty + 0.3, 15.0, 1.2,
                    font_size=13, bold=True, color=WHITE)
        add_textbox(slide, body, lx + 0.4, ty + 1.6, 15.0, 5.5,
                    font_size=10.5, color=WHITE)

    add_textbox(slide,
                "出所：各社プレスリリース、日本経済新聞、石油化学工業協会、経済産業省公表資料 等（2024〜2026年）",
                1.0, 17.8, 31.0, 1.0,
                font_size=8, color=(160, 185, 210), align=PP_ALIGN.CENTER)

    # ============================================================
    prs.save(output_path)
    print(f"✅ 保存完了: {output_path}")


if __name__ == "__main__":
    build_pptx("japan_ethylene_plants.pptx")
