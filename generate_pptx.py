#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate FH2R水素研究 調査提案書 PowerPoint"""

from pptx import Presentation
from pptx.util import Inches, Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
import pptx.oxml.ns as nsmap
from lxml import etree
import copy

# ─── Color Palette ───
C_DARK_BLUE   = RGBColor(0x1F, 0x4E, 0x79)
C_MID_BLUE    = RGBColor(0x44, 0x72, 0xC4)
C_LIGHT_BLUE  = RGBColor(0xD6, 0xE4, 0xF7)
C_GREEN       = RGBColor(0x37, 0x56, 0x23)
C_LIGHT_GREEN = RGBColor(0xD9, 0xEA, 0xD3)
C_BROWN       = RGBColor(0x7B, 0x3F, 0x00)
C_LIGHT_BROWN = RGBColor(0xF2, 0xE6, 0xD9)
C_PURPLE      = RGBColor(0x70, 0x30, 0xA0)
C_LIGHT_PURP  = RGBColor(0xEA, 0xD9, 0xF5)
C_RED         = RGBColor(0xC0, 0x00, 0x00)
C_GRAY        = RGBColor(0x59, 0x59, 0x59)
C_WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
C_ORANGE      = RGBColor(0xFF, 0x8C, 0x00)
C_YELLOW_BG   = RGBColor(0xFF, 0xF2, 0xCC)

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

def new_prs():
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs

def blank_slide(prs):
    blank_layout = prs.slide_layouts[6]  # completely blank
    return prs.slides.add_slide(blank_layout)

def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_width=Pt(0)):
    from pptx.util import Emu
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        x, y, w, h
    )
    shape.line.width = line_width
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape

def add_textbox(slide, x, y, w, h, text, font_size=Pt(14), bold=False, color=C_WHITE,
                align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txBox = slide.shapes.add_textbox(x, y, w, h)
    txBox.word_wrap = wrap
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = 'Meiryo'
    return txBox

def add_para_to_tf(tf, text, font_size=Pt(13), bold=False, color=C_GRAY,
                   align=PP_ALIGN.LEFT, italic=False, space_before=Pt(0)):
    from pptx.util import Pt as PT
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = space_before
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = 'Meiryo'
    return p

def slide_header(slide, title, subtitle=None, bg_color=C_DARK_BLUE, accent_color=C_MID_BLUE):
    """Add a consistent header bar to a slide"""
    # Top bar
    add_rect(slide, 0, 0, SLIDE_W, Inches(1.1), fill_color=bg_color)
    # Accent line
    add_rect(slide, 0, Inches(1.1), SLIDE_W, Pt(4), fill_color=accent_color)
    # Title text
    add_textbox(slide, Inches(0.4), Inches(0.1), Inches(12.0), Inches(0.85),
                title, font_size=Pt(28), bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_textbox(slide, Inches(0.4), Inches(0.75), Inches(12.0), Inches(0.4),
                    subtitle, font_size=Pt(14), bold=False, color=RGBColor(0xBD, 0xD7, 0xEE),
                    align=PP_ALIGN.LEFT)
    # Slide number will be done separately
    return

def add_number_badge(slide, number, x, y, size=Inches(0.45), color=C_DARK_BLUE):
    add_rect(slide, x, y, size, size, fill_color=color)
    add_textbox(slide, x, y, size, size, str(number),
                font_size=Pt(18), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

def add_tag(slide, text, x, y, w=Inches(2.2), h=Inches(0.38), color=C_MID_BLUE):
    add_rect(slide, x, y, w, h, fill_color=color)
    add_textbox(slide, x+Inches(0.05), y, w-Inches(0.1), h,
                text, font_size=Pt(13), bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)

def add_table(slide, headers, rows, x, y, w, h, header_color=C_DARK_BLUE):
    """Add a simple table"""
    cols = len(headers)
    total_rows = 1 + len(rows)
    table = slide.shapes.add_table(total_rows, cols, x, y, w, h).table

    col_w = w // cols
    for i in range(cols):
        table.columns[i].width = col_w

    def set_cell(cell, text, bg=None, bold=False, font_size=Pt(11), fg=C_GRAY, align=PP_ALIGN.LEFT):
        cell.text = text
        p = cell.text_frame.paragraphs[0]
        p.alignment = align
        if p.runs:
            run = p.runs[0]
            run.font.size = font_size
            run.font.bold = bold
            run.font.color.rgb = fg
            run.font.name = 'Meiryo'
        if bg:
            from pptx.oxml.ns import qn
            from lxml import etree
            tcPr = cell._tc.get_or_add_tcPr()
            solidFill = etree.SubElement(tcPr, qn('a:solidFill'))
            srgbClr = etree.SubElement(solidFill, qn('a:srgbClr'))
            srgbClr.set('val', f'{bg[0]:02X}{bg[1]:02X}{bg[2]:02X}')

    for ci, h_text in enumerate(headers):
        set_cell(table.cell(0, ci), h_text, bg=header_color, bold=True, fg=C_WHITE, align=PP_ALIGN.CENTER)

    for ri, row in enumerate(rows):
        bg = RGBColor(0xEB, 0xF3, 0xFB) if ri % 2 == 0 else C_WHITE
        for ci, val in enumerate(row):
            set_cell(table.cell(ri+1, ci), val, bg=bg, font_size=Pt(10))

    return table

# ═══════════════════════════════════════════════════════
#  BUILD SLIDES
# ═══════════════════════════════════════════════════════

def build_presentation():
    prs = new_prs()

    # ─── SLIDE 1: COVER ───
    sl = blank_slide(prs)
    # Full background
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=C_DARK_BLUE)
    # Accent band
    add_rect(sl, 0, Inches(4.8), SLIDE_W, Inches(0.08), fill_color=C_ORANGE)
    # Large decorative circle (top-right)
    sh = sl.shapes.add_shape(9, Inches(9.5), Inches(-1.5), Inches(5), Inches(5))
    sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0x2E, 0x64, 0x9A)
    sh.line.fill.background()
    sh2 = sl.shapes.add_shape(9, Inches(10.5), Inches(-0.8), Inches(3.5), Inches(3.5))
    sh2.fill.solid(); sh2.fill.fore_color.rgb = RGBColor(0x3A, 0x7B, 0xBF)
    sh2.line.fill.background()

    add_textbox(sl, Inches(0.7), Inches(1.5), Inches(10), Inches(0.7),
                'FH2R 水素研究フレームワーク', font_size=Pt(22), bold=False,
                color=RGBColor(0xBD, 0xD7, 0xEE), align=PP_ALIGN.LEFT)
    add_textbox(sl, Inches(0.7), Inches(2.1), Inches(11), Inches(1.2),
                '調査提案書', font_size=Pt(52), bold=True,
                color=C_WHITE, align=PP_ALIGN.LEFT)
    add_textbox(sl, Inches(0.7), Inches(3.5), Inches(10), Inches(0.6),
                '～ NEDOによるFH2R次期研究開発・地域水素ビジョン策定に向けた総合的調査計画 ～',
                font_size=Pt(14), color=RGBColor(0xBD, 0xD7, 0xEE), align=PP_ALIGN.LEFT)

    # Info box
    add_rect(sl, Inches(0.7), Inches(5.1), Inches(7), Inches(1.9),
             fill_color=RGBColor(0x16, 0x3C, 0x60))
    info_lines = [
        ('発注者', 'NEDO（新エネルギー・産業技術総合開発機構）'),
        ('対象地', '福島県浪江町・FH2R（福島水素エネルギー研究フィールド）'),
        ('提案者', '5エージェント調査チーム　｜　作成日：2026年3月14日'),
    ]
    for i, (k, v) in enumerate(info_lines):
        add_textbox(sl, Inches(0.9), Inches(5.2 + i*0.55), Inches(1.2), Inches(0.5),
                    k, font_size=Pt(11), bold=True, color=C_ORANGE)
        add_textbox(sl, Inches(2.1), Inches(5.2 + i*0.55), Inches(5.5), Inches(0.5),
                    v, font_size=Pt(11), color=C_WHITE)

    # ─── SLIDE 2: AGENDA ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '目次', 'Table of Contents')

    agenda = [
        ('01', 'チーム構成と役割', C_DARK_BLUE),
        ('02', '調査項目（１）　NEDOによる新規研究開発・実証内容の検討', C_DARK_BLUE),
        ('03', '調査項目（２）　FH2R周辺地域の水素需要調査', C_GREEN),
        ('04', '調査項目（３）　国内外の事例の実態調査', C_BROWN),
        ('05', '調査項目（４）　FH2Rを核とする水素ビジョンの策定', C_PURPLE),
        ('06', 'チーム間連携・統合方針', C_DARK_BLUE),
        ('07', 'スケジュール・マイルストーン', C_DARK_BLUE),
        ('08', '横断的留意事項', C_RED),
    ]
    for i, (num, text, color) in enumerate(agenda):
        row = i % 4
        col = i // 4
        x = Inches(0.5 + col * 6.4)
        y = Inches(1.4 + row * 1.4)
        add_rect(sl, x, y, Inches(0.55), Inches(0.55), fill_color=color)
        add_textbox(sl, x, y, Inches(0.55), Inches(0.55),
                    num, font_size=Pt(18), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_rect(sl, x+Inches(0.55), y, Inches(5.6), Inches(0.55),
                 fill_color=RGBColor(0xE8, 0xF0, 0xFE) if col==0 else RGBColor(0xF0, 0xF0, 0xF0))
        add_textbox(sl, x+Inches(0.65), y+Inches(0.05), Inches(5.4), Inches(0.5),
                    text, font_size=Pt(14), bold=False, color=C_GRAY)

    # ─── SLIDE 3: TEAM ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '01　チーム構成と役割', '5 Agents × 4 Research Items')

    agents = [
        ('Agent 1', 'PM（全体統括）', '全項目横断\nプロジェクト管理・合意形成・NEDO報告', C_DARK_BLUE),
        ('Agent 2', '技術R&D専門家', '調査項目（１）\n水素技術開発・電解・NEDOスキーム', C_MID_BLUE),
        ('Agent 3', '需要分析スペシャリスト', '調査項目（２）\n需要予測・事業性評価・コスト分析', C_GREEN),
        ('Agent 4', '事例リサーチャー', '調査項目（３）\nベンチマーキング・海外水素政策', C_BROWN),
        ('Agent 5', 'ビジョン策定専門家', '調査項目（４）\n地域水素戦略・政策設計・ロードマップ', C_PURPLE),
    ]
    for i, (agent, role, desc, color) in enumerate(agents):
        x = Inches(0.3 + i * 2.55)
        y = Inches(1.3)
        # Card
        add_rect(sl, x, y, Inches(2.4), Inches(5.6),
                 fill_color=RGBColor(0xFF,0xFF,0xFF),
                 line_color=RGBColor(0xCC, 0xCC, 0xCC), line_width=Pt(1))
        # Header
        add_rect(sl, x, y, Inches(2.4), Inches(0.85), fill_color=color)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.05), Inches(2.2), Inches(0.4),
                    agent, font_size=Pt(16), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.45), Inches(2.2), Inches(0.38),
                    role, font_size=Pt(11), color=RGBColor(0xDD, 0xEE, 0xFF), align=PP_ALIGN.CENTER)
        # Description
        add_textbox(sl, x+Inches(0.1), y+Inches(0.95), Inches(2.2), Inches(4.5),
                    desc, font_size=Pt(12), color=C_GRAY, wrap=True)

    # Flow arrow label
    add_textbox(sl, Inches(0.3), Inches(6.9), Inches(12), Inches(0.5),
                '情報連携フロー：Agent 4 → Agent 2 → Agent 3 → Agent 5 → Agent 1（全体統合・報告書取りまとめ）',
                font_size=Pt(11), color=C_GRAY, italic=True)

    # ─── SLIDE 4: ITEM 1 OVERVIEW ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '02　調査項目（１）　新規研究開発・実証内容の検討', '担当：Agent 2（NEDO技術・R&D専門家）', bg_color=C_DARK_BLUE)

    # 3 steps
    steps = [
        ('Step 1\n1〜2ヶ月', '現状把握・ベースライン設定',
         '・FH2R第1・2期実証の技術成果棚卸し\n・NEDO内部ヒアリング（5〜8回）\n・FH2R参画機関ヒアリング（10〜15機関）'),
        ('Step 2\n2〜4ヶ月', '技術ロードマップ・ギャップ分析',
         '・IEA/IRENA/Hydrogen Council文献調査\n・ALK・PEM・SOE各電解方式のTRLマッピング\n・2030/2050目標値とのギャップ特定'),
        ('Step 3\n3〜5ヶ月', '新規R&Dテーマ立案・検討',
         '・技術ワークショップ（NEDO・研究機関・メーカー）\n・TRL評価マトリクスによる優先順位評価\n・EU/米DOE/豪ARENAとの国際連携調査'),
    ]
    for i, (step, title, detail) in enumerate(steps):
        x = Inches(0.35 + i * 4.3)
        y = Inches(1.3)
        add_rect(sl, x, y, Inches(4.0), Inches(5.8),
                 fill_color=C_LIGHT_BLUE,
                 line_color=C_DARK_BLUE, line_width=Pt(1.5))
        add_rect(sl, x, y, Inches(4.0), Inches(0.75), fill_color=C_DARK_BLUE)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.05), Inches(3.8), Inches(0.65),
                    step, font_size=Pt(14), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.85), Inches(3.8), Inches(0.6),
                    title, font_size=Pt(15), bold=True, color=C_DARK_BLUE)
        add_textbox(sl, x+Inches(0.15), y+Inches(1.5), Inches(3.7), Inches(4.0),
                    detail, font_size=Pt(12), color=C_GRAY, wrap=True)
        # Arrow between cards
        if i < 2:
            add_textbox(sl, x+Inches(4.0), y+Inches(2.5), Inches(0.3), Inches(0.5),
                        '▶', font_size=Pt(22), color=C_DARK_BLUE, align=PP_ALIGN.CENTER)

    # ─── SLIDE 5: ITEM 1 OUTPUTS & CHALLENGES ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '02　調査項目（１）　アウトプットと課題', '担当：Agent 2', bg_color=C_DARK_BLUE)

    # Left: outputs
    add_tag(sl, '主要アウトプット', Inches(0.3), Inches(1.3), w=Inches(3.2))
    outputs = [
        '① 技術成熟度評価シート（TRLマッピング）',
        '② 技術ロードマップ（FH2R版）2026〜2040',
        '③ 新規R&Dテーマ提案書（優先5〜10件）',
        '④ LCOHシミュレーション資料（感度分析付）',
        '⑤ 国際連携オプション整理',
    ]
    for i, o in enumerate(outputs):
        add_rect(sl, Inches(0.3), Inches(1.85+i*0.92), Inches(6.0), Inches(0.75),
                 fill_color=C_LIGHT_BLUE, line_color=C_DARK_BLUE, line_width=Pt(0.75))
        add_textbox(sl, Inches(0.5), Inches(1.9+i*0.92), Inches(5.7), Inches(0.65),
                    o, font_size=Pt(12.5), color=C_DARK_BLUE)

    # Right: challenges
    add_tag(sl, '主要課題と解決方法', Inches(6.7), Inches(1.3), w=Inches(3.5))
    challenges = [
        ('データアクセス制限', 'NEDO経由の情報提供依頼＋NDA締結'),
        ('予算方針が未確定', '複数シナリオ（小中大）で候補を設計'),
        ('企業の利害バイアス', '独立有識者によるピアレビュー体制'),
        ('技術の急速な進化', 'Agent 4と協働した四半期モニタリング'),
        ('地域制約との整合', 'Agent 5と連携し地域ニーズ起点で検証'),
    ]
    for i, (prob, sol) in enumerate(challenges):
        add_rect(sl, Inches(6.7), Inches(1.85+i*0.92), Inches(6.3), Inches(0.75),
                 fill_color=C_YELLOW_BG, line_color=C_ORANGE, line_width=Pt(0.75))
        add_textbox(sl, Inches(6.8), Inches(1.87+i*0.92), Inches(2.1), Inches(0.38),
                    f'【{prob}】', font_size=Pt(11), bold=True, color=C_BROWN)
        add_textbox(sl, Inches(6.8), Inches(2.2+i*0.92), Inches(6.1), Inches(0.38),
                    f'→ {sol}', font_size=Pt(11), color=C_GRAY)

    # ─── SLIDE 6: ITEM 2 ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xFB, 0xF5))
    slide_header(sl, '03　調査項目（２）　FH2R周辺地域の水素需要調査', '担当：Agent 3（需要調査・事業性分析スペシャリスト）', bg_color=C_GREEN)

    # 4 steps in 2×2 grid
    steps2 = [
        ('Step 1 1〜2ヶ月', '需要セクター・対象範囲の確定',
         '浪江町・双葉郡〜いわき市圏域\n産業/モビリティ/民生/農業の4セクター分類\n既存統計データ収集（工業・農業・交通）'),
        ('Step 2 2〜4ヶ月', 'フィールド調査',
         '企業・事業者ヒアリング（50〜80件）\n廃炉作業現場（東電）の大口需要掘り起こし\n自治体・関連機関ヒアリング（20〜30件）'),
        ('Step 3 3〜5ヶ月', '需要量推計・モデル構築',
         'ボトムアップ需要推計（3層構造）\n需要シナリオ設計（楽観・中立・保守）\nGIS空間分析・需要分布地図'),
        ('Step 4 4〜5ヶ月', '事業性評価',
         '採算モデル構築（NPV・IRR分析）\n公的支援必要額の算定\nサプライチェーン最適化'),
    ]
    positions = [(0,0),(1,0),(0,1),(1,1)]
    for (ci, ri), (step, title, detail) in zip(positions, steps2):
        x = Inches(0.35 + ci * 6.4)
        y = Inches(1.3 + ri * 3.0)
        add_rect(sl, x, y, Inches(6.1), Inches(2.75),
                 fill_color=C_LIGHT_GREEN, line_color=C_GREEN, line_width=Pt(1.5))
        add_rect(sl, x, y, Inches(6.1), Inches(0.6), fill_color=C_GREEN)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.05), Inches(5.9), Inches(0.55),
                    step, font_size=Pt(13), bold=True, color=C_WHITE, align=PP_ALIGN.LEFT)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.68), Inches(5.9), Inches(0.5),
                    title, font_size=Pt(14), bold=True, color=C_GREEN)
        add_textbox(sl, x+Inches(0.15), y+Inches(1.2), Inches(5.8), Inches(1.4),
                    detail, font_size=Pt(11.5), color=C_GRAY, wrap=True)

    # ─── SLIDE 7: ITEM 2 OUTPUTS ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xFB, 0xF5))
    slide_header(sl, '03　調査項目（２）　アウトプットと課題', '担当：Agent 3', bg_color=C_GREEN)

    add_tag(sl, '主要アウトプット', Inches(0.3), Inches(1.3), w=Inches(3.2), color=C_GREEN)
    outputs2 = [
        '① 需要調査報告書（A4・100頁程度）',
        '② 需要マップ（GIS可視化）',
        '③ 需要予測モデル（感度分析対応Excel）',
        '④ 事業性評価書（NPV/IRR試算）',
        '⑤ ヒアリング結果集（匿名化処理済み）',
        '⑥ 需要開拓アクションプラン',
    ]
    for i, o in enumerate(outputs2):
        add_rect(sl, Inches(0.3), Inches(1.85+i*0.77), Inches(5.8), Inches(0.65),
                 fill_color=C_LIGHT_GREEN, line_color=C_GREEN, line_width=Pt(0.75))
        add_textbox(sl, Inches(0.5), Inches(1.9+i*0.77), Inches(5.5), Inches(0.58),
                    o, font_size=Pt(12), color=C_GREEN)

    add_tag(sl, '主要課題と解決方法', Inches(6.5), Inches(1.3), w=Inches(3.5), color=C_GREEN)
    challenges2 = [
        ('産業集積が薄い', '将来需要ポテンシャルを主軸に評価'),
        ('需要が具体化していない', '燃料・電力使用実態を起点に間接的ヒアリング'),
        ('廃炉需要の情報入手困難', '復興庁・経産省経由でNEDOから東電へ照会'),
        ('水素価格で需要が変動', '複数価格シナリオで感度分析表を作成'),
        ('インフラ未整備が前提条件', '「インフラ条件」を明示しシナリオに連動'),
    ]
    for i, (prob, sol) in enumerate(challenges2):
        add_rect(sl, Inches(6.5), Inches(1.85+i*0.88), Inches(6.5), Inches(0.75),
                 fill_color=C_LIGHT_GREEN, line_color=C_GREEN, line_width=Pt(0.75))
        add_textbox(sl, Inches(6.6), Inches(1.87+i*0.88), Inches(2.2), Inches(0.38),
                    f'【{prob}】', font_size=Pt(11), bold=True, color=C_GREEN)
        add_textbox(sl, Inches(6.6), Inches(2.2+i*0.88), Inches(6.3), Inches(0.35),
                    f'→ {sol}', font_size=Pt(11), color=C_GRAY)

    # ─── SLIDE 8: ITEM 3 ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xFB, 0xF7, 0xF3))
    slide_header(sl, '04　調査項目（３）　国内外の事例の実態調査', '担当：Agent 4（国内外事例リサーチャー）', bg_color=C_BROWN)

    # Case examples table
    add_tag(sl, '【国内】重点調査対象事例', Inches(0.3), Inches(1.3), w=Inches(3.5), color=C_BROWN)
    add_table(sl,
        ['事例名', '所在地', '注目ポイント'],
        [
            ['山梨県P2G実証（YS3）', '甲府市', '電力系統安定化×水素製造'],
            ['能代市グリーン水素', '秋田県', '洋上風力×水素（地方創生）'],
            ['川崎臨海部水素サプライチェーン', '神奈川県', '大規模需要側との連携'],
            ['北九州スマートコミュニティ', '福岡県', '水素をエネルギーシステムに統合'],
        ],
        Inches(0.3), Inches(1.75), Inches(6.2), Inches(2.0), header_color=C_BROWN
    )

    add_tag(sl, '【海外】重点調査対象事例', Inches(6.8), Inches(1.3), w=Inches(3.5), color=C_BROWN)
    add_table(sl,
        ['国・地域', '事例名', '注目ポイント'],
        [
            ['オーストラリア', 'Yara Pilbara / HyEnergy', 'グリーンアンモニア・大規模輸出'],
            ['ドイツ（NRW）', 'GET H2 / Duisburg水素ハブ', '脱工業化地域再生×水素'],
            ['ノルウェー', 'Ørsted水素', '洋上風力×水素・地方経済'],
            ['チリ', 'HIF Global合成燃料', '太陽光×グリーン水素輸出'],
            ['韓国（蔚山）', '蔚山水素経済自由区', '都市型水素エコシステム'],
        ],
        Inches(6.8), Inches(1.75), Inches(6.2), Inches(2.3), header_color=C_BROWN
    )

    # Analysis method
    add_tag(sl, '比較分析アプローチ', Inches(0.3), Inches(4.0), w=Inches(3.2), color=C_BROWN)
    methods = [
        '• クラスター分析：地域条件・規模・技術による事例グループ化',
        '• 成功要因の横断分析：複数事例に共通するKSFの抽出',
        '• FH2Rとの適合性評価：転用可能性スコアリング（5段階）',
        '• 失敗事例の明示的な分析（失敗から学ぶ）',
    ]
    for i, m in enumerate(methods):
        add_textbox(sl, Inches(0.3), Inches(4.5+i*0.5), Inches(12.7), Inches(0.45),
                    m, font_size=Pt(12.5), color=C_GRAY)

    # ─── SLIDE 9: ITEM 3 OUTPUTS ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xFB, 0xF7, 0xF3))
    slide_header(sl, '04　調査項目（３）　アウトプットと課題', '担当：Agent 4', bg_color=C_BROWN)

    add_tag(sl, '主要アウトプット', Inches(0.3), Inches(1.3), w=Inches(3.2), color=C_BROWN)
    outputs3 = [
        '① 国内外事例集（国内20件以上・海外15件以上）',
        '② 詳細事例レポート（優先10〜15件）',
        '③ 比較分析マトリクス（統一フォーマット）',
        '④ FH2R適用可能性評価書（30〜40頁）',
        '⑤ ベストプラクティス集（20〜30枚PPT）',
        '⑥ 国際連携候補リスト',
    ]
    for i, o in enumerate(outputs3):
        add_rect(sl, Inches(0.3), Inches(1.85+i*0.77), Inches(5.8), Inches(0.65),
                 fill_color=C_LIGHT_BROWN, line_color=C_BROWN, line_width=Pt(0.75))
        add_textbox(sl, Inches(0.5), Inches(1.9+i*0.77), Inches(5.5), Inches(0.58),
                    o, font_size=Pt(12), color=C_BROWN)

    add_tag(sl, '主要課題と解決方法', Inches(6.5), Inches(1.3), w=Inches(3.5), color=C_BROWN)
    challenges3 = [
        ('海外データが非公開', 'IEA/IRENA/FCH-JU・NEDO国際連携ルートを活用'),
        ('成否判断基準が不明確', '評価軸を事前定義し全事例に統一適用'),
        ('事例の急速な増加', '「2023年以降」を重点・提出前に最新更新'),
        ('FH2Rとの条件差が大きい', '類似度スコアリング・条件差分析シートを作成'),
    ]
    for i, (prob, sol) in enumerate(challenges3):
        add_rect(sl, Inches(6.5), Inches(1.85+i*1.05), Inches(6.5), Inches(0.9),
                 fill_color=C_LIGHT_BROWN, line_color=C_BROWN, line_width=Pt(0.75))
        add_textbox(sl, Inches(6.6), Inches(1.9+i*1.05), Inches(2.5), Inches(0.38),
                    f'【{prob}】', font_size=Pt(11.5), bold=True, color=C_BROWN)
        add_textbox(sl, Inches(6.6), Inches(2.28+i*1.05), Inches(6.3), Inches(0.42),
                    f'→ {sol}', font_size=Pt(11.5), color=C_GRAY)

    # ─── SLIDE 10: ITEM 4 APPROACH ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF8, 0xF3, 0xFD))
    slide_header(sl, '05　調査項目（４）　FH2Rを核とする水素ビジョンの策定', '担当：Agent 5（水素ビジョン・政策立案スペシャリスト）', bg_color=C_PURPLE)

    # Workshop flow
    add_tag(sl, '共創型ワークショップ（全4回）', Inches(0.3), Inches(1.3), w=Inches(4.0), color=C_PURPLE)
    ws = [
        ('WS①\n2〜3ヶ月', '現状共有・課題認識', '30〜50名\n浪江町・双葉郡\n関係者・企業・研究者'),
        ('WS②\n3〜4ヶ月', '将来像・バックキャスティング', '50〜80名\n福島県・首都圏\n関係者含む広域'),
        ('WS③\n5ヶ月', 'ビジョン素案\nレビュー・合意形成', '100名規模\n全ステークホルダー'),
        ('WS④\n6ヶ月', 'ビジョン発表・\n社会への発信', '広く一般参加\nNEDO報告会含む'),
    ]
    for i, (ws_num, title, part) in enumerate(ws):
        x = Inches(0.3 + i * 3.25)
        y = Inches(1.75)
        add_rect(sl, x, y, Inches(3.0), Inches(2.5),
                 fill_color=C_LIGHT_PURP, line_color=C_PURPLE, line_width=Pt(1.5))
        add_rect(sl, x, y, Inches(3.0), Inches(0.65), fill_color=C_PURPLE)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.05), Inches(2.8), Inches(0.6),
                    ws_num, font_size=Pt(14), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(sl, x+Inches(0.1), y+Inches(0.72), Inches(2.8), Inches(0.65),
                    title, font_size=Pt(13), bold=True, color=C_PURPLE)
        add_textbox(sl, x+Inches(0.1), y+Inches(1.4), Inches(2.8), Inches(1.0),
                    part, font_size=Pt(11), color=C_GRAY)
        if i < 3:
            add_textbox(sl, x+Inches(3.0), y+Inches(0.9), Inches(0.25), Inches(0.5),
                        '▶', font_size=Pt(20), color=C_PURPLE, align=PP_ALIGN.CENTER)

    # Step 4
    add_tag(sl, 'Step 4：ビジョン策定・ロードマップ設計（4〜5ヶ月）', Inches(0.3), Inches(4.45), w=Inches(6.0), color=C_PURPLE)
    items4 = [
        '• バックキャスティング・3シナリオ分析（楽観・中庸・保守）',
        '• ビジョンの構成要素定義：目指す姿（2030/2040/2050）・定量目標・ガバナンス設計',
        '• 国・県・市町村・民間の役割分担の明確化と政策・制度設計への落とし込み',
    ]
    for i, item in enumerate(items4):
        add_textbox(sl, Inches(0.3), Inches(4.95+i*0.55), Inches(12.7), Inches(0.5),
                    item, font_size=Pt(13), color=C_GRAY)

    # ─── SLIDE 11: ITEM 4 OUTPUTS ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF8, 0xF3, 0xFD))
    slide_header(sl, '05　調査項目（４）　アウトプットと課題', '担当：Agent 5', bg_color=C_PURPLE)

    add_tag(sl, '主要アウトプット', Inches(0.3), Inches(1.3), w=Inches(3.2), color=C_PURPLE)
    outputs4 = [
        '① FH2R水素ビジョン2050（Word 50〜70頁）',
        '② ビジョン概要版（A1ポスター・PPT1枚）',
        '③ 水素ロードマップ2026〜2050（ガントチャート）',
        '④ 政策提言書（NEDO・国・県・町向け）',
        '⑤ ガバナンス設計書（協議会・SPV・官民連携）',
        '⑥ シナリオ分析レポート・WS記録集',
    ]
    for i, o in enumerate(outputs4):
        add_rect(sl, Inches(0.3), Inches(1.85+i*0.77), Inches(5.8), Inches(0.65),
                 fill_color=C_LIGHT_PURP, line_color=C_PURPLE, line_width=Pt(0.75))
        add_textbox(sl, Inches(0.5), Inches(1.9+i*0.77), Inches(5.5), Inches(0.58),
                    o, font_size=Pt(12), color=C_PURPLE)

    add_tag(sl, '主要課題と解決方法', Inches(6.5), Inches(1.3), w=Inches(3.5), color=C_PURPLE)
    challenges4 = [
        ('地域の夢と現実の乖離', 'Agent 2・3の定量分析を前提として明示\n3シナリオで「最低限」と「理想」を分離'),
        ('多様なステークホルダーの\n利害調整', 'WSを利害調整の場として設計\n「共通の価値観」から議論をスタート'),
        ('帰還者が少なく\n住民合意形成が難しい', 'ふるさと住民票・オンライン参加\n浪江出身者コミュニティも対象'),
        ('「絵に描いた餅」に\nなるリスク', '推進体制設計書＋3年間アクションプランを同時作成\nクイックウィンを必ず特定'),
    ]
    for i, (prob, sol) in enumerate(challenges4):
        add_rect(sl, Inches(6.5), Inches(1.85+i*1.2), Inches(6.5), Inches(1.05),
                 fill_color=C_LIGHT_PURP, line_color=C_PURPLE, line_width=Pt(0.75))
        add_textbox(sl, Inches(6.6), Inches(1.9+i*1.2), Inches(2.5), Inches(0.45),
                    f'【{prob}】', font_size=Pt(11), bold=True, color=C_PURPLE)
        add_textbox(sl, Inches(6.6), Inches(2.3+i*1.2), Inches(6.3), Inches(0.55),
                    f'→ {sol}', font_size=Pt(11), color=C_GRAY)

    # ─── SLIDE 12: COLLABORATION ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '06　チーム間連携・統合方針', 'Cross-Agent Collaboration Framework')

    add_table(sl,
        ['連携ペア', '連携内容', 'タイミング'],
        [
            ['Agent 2 ↔ Agent 3', '技術能力（製造規模・コスト）と需要規模の需給マッチング', 'Step 3〜4で相互フィードバック'],
            ['Agent 2 ↔ Agent 5', '新規R&Dの方向性とビジョンの技術的裏付けの整合', 'Step 4で技術実現可能性の確認'],
            ['Agent 3 ↔ Agent 5', '需要予測・事業性評価をビジョンの定量目標として活用', 'Step 3〜4で数値の整合'],
            ['Agent 4 ↔ Agent 5', '国内外事例の成功要因をビジョン策定に反映', 'Step 3（ビジョン骨格検討時）'],
            ['Agent 2・3・4 → Agent 5', '全調査成果のビジョンへの統合', 'Step 4〜5'],
        ],
        Inches(0.3), Inches(1.35), Inches(12.7), Inches(2.8), header_color=C_DARK_BLUE
    )

    add_tag(sl, '情報共有・管理体制', Inches(0.3), Inches(4.4), w=Inches(3.2))
    mgmt = [
        '• 共有プラットフォーム：全エージェント共通のクラウドストレージ。機密情報の共有範囲を明示（NEDO内・チーム内・公開可）',
        '• 定例会議：月1回の全エージェント合同会議（Agent 1主宰）＋個別バイラテラル会議',
        '• 進捗報告：隔週でAgent 1に書面報告（1〜2頁のサマリー）',
    ]
    for i, m in enumerate(mgmt):
        add_textbox(sl, Inches(0.3), Inches(4.9+i*0.58), Inches(12.7), Inches(0.52),
                    m, font_size=Pt(13), color=C_GRAY)

    # ─── SLIDE 13: SCHEDULE ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF5, 0xF8, 0xFF))
    slide_header(sl, '07　スケジュール・マイルストーン', '標準6ヶ月スケジュール')

    add_table(sl,
        ['月', '調査項目①', '調査項目②', '調査項目③', '調査項目④', 'PM（Agent 1）'],
        [
            ['1ヶ月目', '文献調査・資料収集', '需要セクター確定・統計収集', '事例リスト・調査設計', '政策調査・ヒアリング準備', '▲キックオフ'],
            ['2ヶ月目', 'NEDOヒアリング実施', 'フィールド調査開始', '文献・オンライン調査', 'WS①実施', '▲1ヶ月報告'],
            ['3ヶ月目', '技術ギャップ分析', 'ヒアリング継続', '現地・ヒアリング調査', 'シナリオ分析開始', '★中間報告会'],
            ['4ヶ月目', 'R&Dテーマ立案', '需要量推計・モデル構築', '比較分析・示唆抽出', 'WS②実施', '▲3ヶ月報告'],
            ['5ヶ月目', '報告書ドラフト', '事業性評価', '報告書ドラフト', 'ビジョン素案・WS③', '▲最終調整'],
            ['6ヶ月目', '最終報告書', '最終報告書', '最終報告書', 'ビジョン最終化・WS④', '★成果報告会'],
        ],
        Inches(0.3), Inches(1.35), Inches(12.7), Inches(3.5), header_color=C_DARK_BLUE
    )

    add_tag(sl, 'クリティカルパス', Inches(0.3), Inches(5.1), w=Inches(3.0))
    cp = [
        '① ヒアリング対象企業・自治体との日程調整（早期着手必須）',
        '② NEDOとの情報共有・意見確認の機会設定',
        '③ ビジョンWSへのキーパーソン（浪江町長・関係省庁）参加確保',
        '④ 中間報告会（3ヶ月時点）でのNEDOによる方向性確認と早期フィードバック',
    ]
    for i, c in enumerate(cp):
        add_textbox(sl, Inches(0.3), Inches(5.55+i*0.45), Inches(12.7), Inches(0.42),
                    c, font_size=Pt(12), color=C_GRAY)

    # ─── SLIDE 14: CROSS-CUTTING ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xFF, 0xF5, 0xF5))
    slide_header(sl, '08　横断的留意事項', '浪江・FH2Rの特殊性への配慮', bg_color=C_RED)

    topics = [
        ('震災復興との整合', C_RED,
         '「水素」は手段であり、目的は「浪江・双葉地域の真の復興と住民の暮らしの再建」。'
         '水素ビジョンが復興の文脈から切り離された「技術展示」にならないよう、'
         '常に地域の現実に立脚した分析・提言を行う。'),
        ('廃炉との共存・活用', RGBColor(0xC0, 0x60, 0x00),
         '廃炉は2041〜51年まで続く長期プロセス。廃炉関連企業・作業員のエネルギー需要は無視できない要素。'
         '廃炉と水素が相互補完する構造を積極的に設計する。'),
        ('「復興のショーケース」としての発信', C_DARK_BLUE,
         '浪江・FH2Rの取り組みは「復興×脱炭素×水素」の先進事例として国内外から注目。'
         '国際水素サプライチェーン（日豪・日中東等）における「グリーン水素製造拠点」としての'
         '福島の位置づけを明確にすることは国家的意義を持つ。'),
    ]
    for i, (title, color, body) in enumerate(topics):
        y = Inches(1.3 + i * 1.95)
        add_rect(sl, Inches(0.3), y, Inches(12.7), Inches(1.8),
                 fill_color=RGBColor(0xFF, 0xFF, 0xFF),
                 line_color=color, line_width=Pt(2))
        add_rect(sl, Inches(0.3), y, Inches(0.25), Inches(1.8), fill_color=color)
        add_textbox(sl, Inches(0.7), y+Inches(0.08), Inches(12.1), Inches(0.5),
                    title, font_size=Pt(16), bold=True, color=color)
        add_textbox(sl, Inches(0.7), y+Inches(0.58), Inches(12.1), Inches(1.1),
                    body, font_size=Pt(12), color=C_GRAY, wrap=True)

    # ─── SLIDE 15: CLOSING ───
    sl = blank_slide(prs)
    add_rect(sl, 0, 0, SLIDE_W, SLIDE_H, fill_color=C_DARK_BLUE)
    add_rect(sl, 0, Inches(3.3), SLIDE_W, Inches(0.08), fill_color=C_ORANGE)

    add_textbox(sl, Inches(1.0), Inches(1.5), Inches(11), Inches(0.8),
                'ご清聴ありがとうございました', font_size=Pt(36), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(sl, Inches(1.0), Inches(2.5), Inches(11), Inches(0.6),
                '～ FH2R水素研究フレームワーク 調査提案書 ～', font_size=Pt(18),
                color=RGBColor(0xBD, 0xD7, 0xEE), align=PP_ALIGN.CENTER)

    summary = [
        '調査項目（１）　NEDOによる新規研究開発・実証内容の検討　　　　　　担当：Agent 2',
        '調査項目（２）　FH2R周辺地域の水素需要調査　　　　　　　　　　　　担当：Agent 3',
        '調査項目（３）　国内外の事例の実態調査　　　　　　　　　　　　　　担当：Agent 4',
        '調査項目（４）　FH2Rを核とする水素ビジョンの策定　　　　　　　　　担当：Agent 5',
    ]
    for i, s in enumerate(summary):
        add_textbox(sl, Inches(1.5), Inches(3.7+i*0.68), Inches(10), Inches(0.58),
                    s, font_size=Pt(13), color=RGBColor(0xBD, 0xD7, 0xEE))

    add_textbox(sl, Inches(1.0), Inches(6.5), Inches(11), Inches(0.5),
                '作成：5エージェントチーム（PM・技術R&D・需要分析・事例調査・ビジョン策定）　｜　2026年3月14日',
                font_size=Pt(11), color=RGBColor(0x88, 0xAA, 0xCC), align=PP_ALIGN.CENTER)

    output_path = '/home/user/-/FH2R_水素研究_調査提案書.pptx'
    prs.save(output_path)
    print(f'Saved: {output_path}')
    print(f'Slides: {len(prs.slides)}')

if __name__ == '__main__':
    build_presentation()
