#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate FH2R水素研究 提案書 in Word format"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

def set_cell_bg(cell, color_hex):
    """Set table cell background color"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)

def set_cell_borders(table):
    """Set thin borders for all cells in a table"""
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcBorders = OxmlElement('w:tcBorders')
            for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                border = OxmlElement(f'w:{border_name}')
                border.set(qn('w:val'), 'single')
                border.set(qn('w:sz'), '4')
                border.set(qn('w:space'), '0')
                border.set(qn('w:color'), '999999')
                tcBorders.append(border)
            tcPr.append(tcBorders)

def add_heading(doc, text, level, color_hex=None):
    p = doc.add_heading(text, level=level)
    if color_hex and p.runs:
        run = p.runs[0]
        r, g, b = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
        run.font.color.rgb = RGBColor(r, g, b)
    return p

def add_para(doc, text, bold=False, italic=False, size=10.5, indent=None, color_hex=None):
    p = doc.add_paragraph()
    if indent is not None:
        p.paragraph_format.left_indent = Cm(indent)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color_hex:
        r, g, b = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
        run.font.color.rgb = RGBColor(r, g, b)
    p.paragraph_format.space_after = Pt(4)
    return p

def add_bullet(doc, text, level=0, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.5)
    p.paragraph_format.space_after = Pt(2)
    if bold_prefix:
        run = p.add_run(bold_prefix)
        run.bold = True
        run.font.size = Pt(10)
        run2 = p.add_run(text)
        run2.font.size = Pt(10)
    else:
        run = p.add_run(text)
        run.font.size = Pt(10)
    return p

def make_table(doc, headers, rows, col_widths=None, header_bg='1F4E79', header_fg='FFFFFF'):
    table = doc.add_table(rows=1+len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr_row = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr_row.cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9.5)
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(
            int(header_fg[0:2], 16), int(header_fg[2:4], 16), int(header_fg[4:6], 16))
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_bg(cell, header_bg)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Data rows
    for ri, row_data in enumerate(rows):
        row = table.rows[ri + 1]
        bg = 'EBF3FB' if ri % 2 == 0 else 'FFFFFF'
        for ci, val in enumerate(row_data):
            cell = row.cells[ci]
            cell.text = val
            cell.paragraphs[0].runs[0].font.size = Pt(9)
            set_cell_bg(cell, bg)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)

    return table

def add_section_header(doc, number, title, agent, color_hex):
    """Add a colored section header for each research item"""
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    # Add a shaded block
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    pPr.append(shd)
    run = p.add_run(f'  調査項目（{number}）  {title}')
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = RGBColor(255, 255, 255)
    p2 = doc.add_paragraph()
    run2 = p2.add_run(f'  担当：{agent}')
    run2.italic = True
    run2.font.size = Pt(9.5)
    r, g, b = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
    run2.font.color.rgb = RGBColor(r, g, b)
    p2.paragraph_format.space_after = Pt(6)

def main():
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # Default font
    doc.styles['Normal'].font.name = 'MS Gothic'
    doc.styles['Normal'].font.size = Pt(10.5)

    # ====================== COVER PAGE ======================
    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_p.add_run('FH2R水素研究フレームワーク')
    run.bold = True
    run.font.size = Pt(22)
    run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    title_p.paragraph_format.space_after = Pt(6)

    title_p2 = doc.add_paragraph()
    title_p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = title_p2.add_run('調査提案書')
    run2.bold = True
    run2.font.size = Pt(26)
    run2.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    title_p2.paragraph_format.space_after = Pt(20)

    subtitle_p = doc.add_paragraph()
    subtitle_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run3 = subtitle_p.add_run('～ NEDOによるFH2R次期研究開発・地域水素ビジョン策定に向けた総合的調査計画 ～')
    run3.font.size = Pt(12)
    run3.font.color.rgb = RGBColor(0x44, 0x72, 0xC4)

    doc.add_paragraph()
    doc.add_paragraph()

    info_rows = [
        ('発注者', 'NEDO（新エネルギー・産業技術総合開発機構）'),
        ('対象地', '福島県浪江町・FH2R（福島水素エネルギー研究フィールド）'),
        ('提案者', '5エージェント調査チーム（PM統括）'),
        ('作成日', '2026年3月14日'),
        ('文書種別', '調査提案書（提出用）'),
    ]
    tbl = doc.add_table(rows=len(info_rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for ri, (key, val) in enumerate(info_rows):
        tbl.rows[ri].cells[0].text = key
        tbl.rows[ri].cells[0].paragraphs[0].runs[0].bold = True
        tbl.rows[ri].cells[0].paragraphs[0].runs[0].font.size = Pt(10)
        set_cell_bg(tbl.rows[ri].cells[0], 'D6E4F7')
        tbl.rows[ri].cells[1].text = val
        tbl.rows[ri].cells[1].paragraphs[0].runs[0].font.size = Pt(10)
        tbl.rows[ri].cells[0].width = Cm(4)
        tbl.rows[ri].cells[1].width = Cm(10)
    set_cell_borders(tbl)

    doc.add_page_break()

    # ====================== 1. はじめに ======================
    add_heading(doc, '1. 本提案書の目的と背景', 1)

    add_para(doc, '本提案書は、福島水素エネルギー研究フィールド（FH2R）を核として、NEDOが推進する次期研究開発・実証事業の企画立案および浪江町・双葉郡地域の水素ビジョン策定を支援するための調査計画を提示するものです。', size=10.5)
    add_para(doc, 'これまでの成果報告会・浪江での検討を踏まえ、以下の4つの調査項目について、5名の専門エージェントから成るチームが連携して調査・検討を実施します。各項目につき、アプローチ・手法、作成アウトプット、課題と解決方法を詳述します。', size=10.5)

    doc.add_paragraph()
    add_para(doc, '【調査項目一覧】', bold=True)
    items = [
        '（１） NEDOによる将来の新規研究開発・実証内容の検討',
        '（２） FH2R周辺地域の水素需要調査',
        '（３） 国内外の事例の実態調査',
        '（４） FH2Rを核とする水素ビジョンの策定',
    ]
    for item in items:
        add_bullet(doc, item)

    # ====================== 2. エージェントチーム構成 ======================
    doc.add_paragraph()
    add_heading(doc, '2. 調査チーム構成と役割', 1)

    add_para(doc, '本調査は、異なる専門性を持つ5名のエージェントがチームを組み、有機的に連携して実施します。', size=10.5)
    doc.add_paragraph()

    make_table(doc,
        ['エージェント', '役割', '担当調査項目', '専門領域'],
        [
            ['Agent 1（PM）', '全体統括・ステークホルダー調整・報告書統合', '全項目横断', 'プロジェクト管理・合意形成'],
            ['Agent 2（技術R&D）', 'NEDO技術政策・水素製造・貯蔵・燃料電池技術', '調査項目（１）', '水素技術開発・電解・NEDO事業スキーム'],
            ['Agent 3（需要分析）', '地域産業需要調査・事業性評価・サプライチェーン', '調査項目（２）', '需要予測・事業性評価・コスト分析'],
            ['Agent 4（事例調査）', '国内外政策・先行事例リサーチ・比較分析', '調査項目（３）', 'ベンチマーキング・海外水素政策・事例分析'],
            ['Agent 5（ビジョン策定）', '水素政策・地域ビジョン・官民連携・合意形成', '調査項目（４）', '地域水素戦略・政策設計・ロードマップ策定'],
        ],
        col_widths=[3.5, 5.5, 3.5, 5.0]
    )

    doc.add_paragraph()
    add_para(doc, '■ チーム間の情報連携フロー', bold=True)
    add_para(doc,
        'Agent 4（事例調査）が国内外の成功・失敗事例を提供 → Agent 2（技術R&D）が技術コスト・TRL・実証テーマを分析 → '
        'Agent 3（需要分析）が需要シナリオ・事業性を評価 → Agent 5（ビジョン策定）が全成果を統合してビジョンを構築 → '
        'Agent 1（PM）が全体統合・NEDO報告書を取りまとめ',
        size=10)

    doc.add_paragraph()
    add_para(doc, '■ 浪江・FH2Rの地域特性認識（チーム共有事項）', bold=True)
    make_table(doc,
        ['特性', '調査への影響と対応'],
        [
            ['震災・廃炉との関係', '水素プロジェクトが「復興の象徴」となる文脈を積極的に活用。地域への敬意を常に保つ'],
            ['再エネポテンシャル', '広大な土地・日照・風況を活かした太陽光・風力集積。FH2R最大20MWの電解槽実証済み'],
            ['人口回復途上', '震災前約21,000人→現在大幅減少。水素関連産業による雇用創出・定住促進が鍵'],
            ['廃炉作業との共存', '東電福島第一の廃炉作業（2041〜51年完了目標）への電力・熱・水素需要活用の可能性'],
            ['国家プロジェクト', '福島復興×水素社会実装のショーケースとして政治的・政策的注目度が極めて高い'],
        ],
        col_widths=[4.5, 13.0]
    )

    doc.add_page_break()

    # ====================== 3. 調査項目（１） ======================
    add_section_header(doc, '１', 'NEDOによる将来の新規研究開発・実証内容の検討', 'Agent 2（NEDO技術・R&D専門家）', '1F4E79')

    add_heading(doc, 'A. 調査・検討のアプローチ・手法', 2)

    add_para(doc, '【Step 1】現状把握・ベースライン設定（1〜2ヶ月）', bold=True, color_hex='1F4E79')
    bullets_1 = [
        ('FH2R既存成果の棚卸し：', 'FH2R第1・2期実証（2018〜2025年度）の技術成果報告書の系統的分析、製造コスト推移（電解槽CAPEX・OPEX）・稼働実績の精査、既存課題の体系的抽出'),
        ('NEDO内部ヒアリング（5〜8回）：', '次期実証テーマの優先度・予算方針の確認、経済産業省「水素基本戦略」改訂版（2023年）との整合確認'),
        ('FH2R参画機関ヒアリング（10〜15機関）：', '東芝エネルギーシステムズ・東北電力・岩谷産業等。NDA締結の上での技術データ共有'),
    ]
    for bold_part, text_part in bullets_1:
        add_bullet(doc, text_part, bold_prefix=bold_part)

    add_para(doc, '【Step 2】技術ロードマップ・ギャップ分析（2〜4ヶ月）', bold=True, color_hex='1F4E79')
    bullets_2 = [
        ('国際技術動向文献調査：', 'IEA・IRENA・Hydrogen Council等の最新レポート（2023〜2025年）。ALK・PEM・SOE各電解方式の技術成熟度比較。Power-to-X・大型電解槽（GWクラス）の商用化動向'),
        ('技術TRLマッピング：', 'バリューチェーン段階での成熟度評価。グリーン水素コスト低減ボトルネック特定（目標：2030年30円/Nm³、2050年20円/Nm³）'),
        ('NEDOロードマップとのギャップ分析：', '現状技術レベル vs 2030/2050目標値のギャップ特定。FH2Rで実施すべき技術実証テーマの優先順位付け'),
    ]
    for bold_part, text_part in bullets_2:
        add_bullet(doc, text_part, bold_prefix=bold_part)

    add_para(doc, '【Step 3】新規R&Dテーマ立案・検討（3〜5ヶ月）', bold=True, color_hex='1F4E79')
    bullets_3 = [
        ('技術ワークショップ開催：', 'NEDO・研究機関・メーカーによる候補テーマのプレゼン・討議。TRL評価マトリクスによる優先順位評価（技術インパクト・FH2R適合性・社会実装可能性・予算規模の多軸評価）'),
        ('国際連携可能性の調査：', 'EU・米国DOE・オーストラリアARENAとの共同R&D動向。ISO/IEC等の国際標準化作業へのFH2R貢献可能性'),
    ]
    for bold_part, text_part in bullets_3:
        add_bullet(doc, text_part, bold_prefix=bold_part)

    add_heading(doc, 'B. 作成するアウトプット', 2)
    make_table(doc,
        ['成果物', '内容', '形式'],
        [
            ['技術成熟度評価シート', 'FH2R既存成果のTRLマッピング（製造・貯蔵・輸送・利用）', 'Excelマトリクス＋説明資料'],
            ['技術ロードマップ（FH2R版）', '2026〜2040年のR&Dフェーズ・マイルストーン', 'ガントチャート・A3判'],
            ['新規R&Dテーマ提案書', '優先テーマ5〜10件の技術概要・実施期間・概算予算・期待成果', 'Word＋PowerPoint'],
            ['LCOHシミュレーション資料', '各技術・規模シナリオ別コスト試算（感度分析含む）', 'Excel（モデル）＋解説書'],
            ['国際連携オプション整理', '連携可能な海外機関・プロジェクト一覧と連携形態の選択肢', '一覧表＋概要書'],
        ],
        col_widths=[4.5, 8.0, 5.0]
    )
    add_para(doc, '※ TRLマッピングはEU Horizon基準に準拠。コスト試算は前提条件・感度分析を必ず付記。機密情報の取り扱い区分を明示（公開可・限定公開・非公開）。', size=9, italic=True)

    add_heading(doc, 'C. 課題と解決方法', 2)
    make_table(doc,
        ['課題', '解決方法'],
        [
            ['FH2R実証データへのアクセス制限（参画企業の知財制約）', 'NEDO経由の情報提供依頼＋NDA締結。公開済み報告書・特許情報を最大限活用。NEDO委員会メンバーとしての情報アクセス確保'],
            ['NEDOの次期予算方針が未確定で実証テーマが絞れない', '複数シナリオ（予算規模別：小・中・大）で候補を設計。アダプティブ形式のロードマップで「見直しトリガー条件」を明示'],
            ['参画企業の利害バイアス（自社技術優遇テーマの推奨）', '評価基準を事前に明確化。独立有識者（大学研究者等）によるピアレビュー体制の設置'],
            ['技術の急速な進化で調査時点の情報が陳腐化するリスク', '調査中間段階で国際動向アップデートのチェックポイント設定。Agent 4と協働した四半期モニタリング'],
            ['FH2R特有の地域制約との整合が不明確', 'Agent 5（ビジョン）と連携し、地域ニーズ起点でテーマを検証。「技術押し付け」を回避'],
        ],
        col_widths=[6.5, 11.0]
    )

    doc.add_page_break()

    # ====================== 4. 調査項目（２） ======================
    add_section_header(doc, '２', 'FH2R周辺地域の水素需要調査', 'Agent 3（需要調査・事業性分析スペシャリスト）', '375623')

    add_heading(doc, 'A. 調査・検討のアプローチ・手法', 2)

    add_para(doc, '【Step 1】需要セクター・対象範囲の確定（1〜2ヶ月）', bold=True, color_hex='375623')
    bullets = [
        ('対象エリア設定：', '浪江町・双葉郡を中心に、いわき市・南相馬市・相馬市圏域まで同心円的に拡張'),
        ('需要セクター分類：', '産業用（製造業・化学・農業・廃炉関連施設）／モビリティ（FCトラック・バス・農業機械・建設機械）／民生・公共（熱・コージェネ・非常用電源）／農業（グリーンアンモニア肥料）'),
        ('既存統計データ収集：', '工業統計・農業センサス・交通センサスの収集・整理'),
    ]
    for b, t in bullets:
        add_bullet(doc, t, bold_prefix=b)

    add_para(doc, '【Step 2】フィールド調査（2〜4ヶ月）', bold=True, color_hex='375623')
    bullets2 = [
        ('企業・事業者ヒアリング（延べ50〜80件）：', '現在のエネルギーコスト・使用量・CO2削減目標・水素導入への関心度・許容価格帯（WTP調査）'),
        ('特別重点ヒアリング：', '東京電力（廃炉作業現場）による大口需要の掘り起こし。福島イノベーション・コースト構想（FRIC）推進機構による進出予定企業リストの入手'),
        ('自治体・関連機関ヒアリング（延べ20〜30件）：', '浪江町・双葉郡8町村、福島県企業局・農業・商工労働部'),
    ]
    for b, t in bullets2:
        add_bullet(doc, t, bold_prefix=b)

    add_para(doc, '【Step 3】需要量推計・モデル構築（3〜5ヶ月）', bold=True, color_hex='375623')
    bullets3 = [
        ('ボトムアップ需要推計：', 'セクター別需要量の集計・推計。人口回帰予測による将来需要補正（浪江町人口：現状約3,000人→2030年目標10,000人）。「現状確認需要」「潜在需要」「政策誘導需要」の3層構造推計'),
        ('需要シナリオ設計（楽観・中立・保守の3シナリオ）：', '水素価格パリティ条件での需要量推計（50〜200円/Nm³の価格感度分析）'),
        ('GIS空間分析：', '需要地点・FH2R間の距離・輸送コスト分析・需要分布地図の作成'),
    ]
    for b, t in bullets3:
        add_bullet(doc, t, bold_prefix=b)

    add_para(doc, '【Step 4】事業性評価（4〜5ヶ月）', bold=True, color_hex='375623')
    bullets4 = [
        ('採算モデル構築：', 'NPV・IRR分析、感度分析±30%'),
        ('公的支援必要額の算定：', '補助金・税制優遇措置の活用シミュレーション'),
        ('サプライチェーン設計：', 'パイプライン・トレーラー・FCV輸送の最適化'),
    ]
    for b, t in bullets4:
        add_bullet(doc, t, bold_prefix=b)

    add_heading(doc, 'B. 作成するアウトプット', 2)
    make_table(doc,
        ['成果物', '内容', '形式'],
        [
            ['需要調査報告書（メイン）', 'セクター別・地域別需要量の現状と将来予測', 'Word（A4・100頁程度）'],
            ['需要マップ（GIS可視化）', 'FH2R周辺の水素需要分布・輸送ルート・コスト等高線', 'GISデータ＋PDF地図'],
            ['需要予測モデル', 'シナリオ別需要推計ツール（感度分析対応）', 'Excelモデル（パラメータ変更可能）'],
            ['事業性評価書', '採算モデル・NPV/IRR試算・公的支援必要額', 'Excel＋Word解説書'],
            ['ヒアリング結果集', '企業・自治体ヒアリング結果サマリー（匿名化処理済み）', 'Word（別冊付録）'],
            ['需要開拓アクションプラン', '潜在需要を顕在化させるための施策メニュー', 'PowerPoint（10〜15枚）'],
        ],
        col_widths=[4.5, 8.0, 5.0]
    )

    add_heading(doc, 'C. 課題と解決方法', 2)
    make_table(doc,
        ['課題', '解決方法'],
        [
            ['産業集積が薄い（震災・原発事故影響）ため現状需要が小さい', '「現在需要」だけでなく復興計画実現後の「将来需要ポテンシャル」を主軸に評価。FRICの立地予定企業リストを活用。廃炉関連大口需要を重点掘り起こし'],
            ['企業の水素需要が具体化していない段階でのヒアリング困難', '「現在の燃料・電力使用実態」を起点とした間接的アプローチ。Agent 4の成功事例を事前共有し、具体的イメージをもってもらった上でヒアリング'],
            ['廃炉関連需要の情報入手困難（東電の企業秘密・セキュリティ制約）', '経産省・復興庁経由でのNEDOから東電への照会ルートを活用。廃炉中長期ロードマップ公開資料から推計。NDF（原子力損害賠償・廃炉等支援機構）との意見交換'],
            ['水素価格次第で需要が大きく変動し推計精度が低い', '複数価格シナリオでの感度分析表を作成。Agent 2の技術コスト分析と連動させる'],
            ['輸送インフラ未整備が需要実現の前提条件となる', '需要実現の「インフラ条件」を明示し、パイプライン・トレーラー輸送の整備計画と連動したシナリオを作成'],
        ],
        col_widths=[6.5, 11.0]
    )

    doc.add_page_break()

    # ====================== 5. 調査項目（３） ======================
    add_section_header(doc, '３', '国内外の事例の実態調査', 'Agent 4（国内外事例リサーチャー）', '7B3F00')

    add_heading(doc, 'A. 調査・検討のアプローチ・手法', 2)

    add_para(doc, '【Step 1】事例リスト確定・調査設計（1ヶ月）', bold=True, color_hex='7B3F00')
    add_para(doc, '以下の条件を1つ以上満たす事例を選定し、統一調査フォーマット（基本情報・技術構成・需要・スキーム・成功/失敗要因・FH2Rへの示唆）を設計します。', size=10)
    selection_bullets = [
        '再生可能エネルギーと連携した水素製造・利用の実証・実装事例',
        '地域課題（過疎・震災復興・産業転換）と水素活用を組み合わせた事例',
        'FH2Rと規模・条件が比較可能な事例',
        'NEDOが支援した水素関連実証プロジェクト',
    ]
    for b in selection_bullets:
        add_bullet(doc, b)

    add_para(doc, '【Step 2】文献・オンライン調査（1〜3ヶ月）', bold=True, color_hex='7B3F00')
    for b in ['IRENA・IEA・HySTATSデータベースの活用',
              'Hydrogen Insight・Recharge・S&P Global Plattsの業界情報収集',
              '各国政府・研究機関の公開報告書・政策文書のレビュー']:
        add_bullet(doc, b)

    add_para(doc, '【Step 3】現地・ヒアリング調査（2〜4ヶ月）', bold=True, color_hex='7B3F00')
    for b in ['国内視察・ヒアリング（3〜5カ所）',
              '海外オンラインヒアリング（5〜10件）',
              '海外現地視察（1〜2カ国、必要に応じて）',
              'JETRO・在外公館を通じた現地情報収集支援']:
        add_bullet(doc, b)

    add_para(doc, '【Step 4】比較分析・示唆抽出（4〜5ヶ月）', bold=True, color_hex='7B3F00')
    for b in ['クラスター分析：地域条件・規模・技術による事例グループ化',
              '成功要因の横断分析：複数事例に共通するKSFの抽出',
              'FH2Rとの適合性評価：各事例のFH2Rへの転用可能性スコアリング（5段階）']:
        add_bullet(doc, b)

    add_para(doc, '■ 重点調査対象事例（候補）', bold=True)
    add_para(doc, '【国内】', bold=True, size=10)
    make_table(doc,
        ['事例名', '所在地', '注目ポイント'],
        [
            ['山梨県P2G実証（YS3）', '甲府市', '電力系統安定化×水素製造'],
            ['能代市グリーン水素', '秋田県', '洋上風力×水素（地方創生）'],
            ['川崎臨海部水素サプライチェーン', '神奈川県', '大規模需要側との連携'],
            ['北九州スマートコミュニティ', '福岡県', '水素をエネルギーシステムに統合'],
            ['九州・玄海水素タウン', '福岡県', '住宅・民生部門への水素導入'],
        ],
        col_widths=[5.5, 4.0, 8.0]
    )

    doc.add_paragraph()
    add_para(doc, '【海外】', bold=True, size=10)
    make_table(doc,
        ['国・地域', '事例名', '注目ポイント'],
        [
            ['オーストラリア（西オーストラリア）', 'Yara Pilbara / HyEnergy', 'グリーンアンモニア・大規模輸出'],
            ['ドイツ（NRW）', 'GET H2 Nucleus / Duisburg水素ハブ', '脱工業化地域再生×水素'],
            ['ノルウェー', 'Ørsted水素', '洋上風力×水素・地方経済'],
            ['チリ（アタカマ砂漠）', 'HIF Global合成燃料', '太陽光×グリーン水素輸出'],
            ['韓国（蔚山市）', '蔚山水素経済自由区', '都市型水素エコシステム'],
            ['EU', 'IPCEI Hydrogen', '大規模公的支援スキームの設計'],
        ],
        col_widths=[4.5, 5.5, 7.5]
    )

    add_heading(doc, 'B. 作成するアウトプット', 2)
    make_table(doc,
        ['成果物', '内容', '形式'],
        [
            ['国内外事例集', '全調査対象事例の基本データシート（国内20件以上・海外15件以上）', 'Word別冊＋データベース（Excel）'],
            ['詳細事例レポート', '優先10〜15件の深掘り分析（背景・成果・課題・教訓）', 'Word（各事例5〜10頁）'],
            ['比較分析マトリクス', '全事例の統一フォーマット比較・スコアリング', 'Excel＋PowerPoint可視化'],
            ['FH2R適用可能性評価書', '各事例の知見をFH2Rに適用する際の可能性・課題・条件', 'Word（30〜40頁）'],
            ['ベストプラクティス集', '水素社会実装に向けた成功要因・教訓のエッセンス', 'PowerPoint（20〜30枚）'],
            ['国際連携候補リスト', '連携可能な海外機関・プロジェクトと連携形態の提案', 'Word＋一覧表'],
        ],
        col_widths=[4.5, 8.0, 5.0]
    )

    add_heading(doc, 'C. 課題と解決方法', 2)
    make_table(doc,
        ['課題', '解決方法'],
        [
            ['海外事例の詳細データが入手困難（コスト・補助金額等は非公開が多い）', 'IEA/IRENA/FCH-JU等の国際機関レポートを活用。NEDO・経産省の国際連携ルート（協定締結機関への照会）を最大限活用。日本との水素協力MOU締結国（オーストラリア・UAE等）を優先'],
            ['事例の「成功・失敗」判断基準が不明確で比較が難しい', '評価軸を事前に定義（技術達成度・コスト目標達成・需要実現・事業継続性）し、全事例に統一適用。失敗事例分析を明示的に実施'],
            ['事例が急速に増加しており調査時点で陳腐化する', '「2023年以降の事例」を重点調査対象とし、データに「情報取得日」を付記。報告書最終取りまとめ直前（提出1ヶ月前）に最新情報アップデートを実施'],
            ['FH2Rとの条件差が大きく直接適用が難しい', '地域特性の類似度をスコアリングし、浪江との類似度を明示。「条件差分析シート」を作成し適用可能性と必要な条件変換を明記'],
        ],
        col_widths=[6.5, 11.0]
    )

    doc.add_page_break()

    # ====================== 6. 調査項目（４） ======================
    add_section_header(doc, '４', 'FH2Rを核とする水素ビジョンの策定', 'Agent 5（水素ビジョン・政策立案スペシャリスト）', '7030A0')

    add_heading(doc, 'A. 調査・検討のアプローチ・手法', 2)

    add_para(doc, '【Step 1】政策・制度環境の把握（1〜2ヶ月）', bold=True, color_hex='7030A0')
    for b in [
        '【国】水素基本戦略（2023改訂）・GX実現に向けた基本方針・第6次エネルギー基本計画',
        '【福島県】再生可能エネルギー推進ビジョン・福島イノベーション・コースト構想',
        '【浪江町】まちづくり復興計画・産業振興ビジョン',
        '【NEDO】水素・燃料電池技術開発ロードマップ',
        '政策整合マップの作成（FH2Rのポジションを国・県・町の3層で可視化）',
    ]:
        add_bullet(doc, b)

    add_para(doc, '【Step 2】ステークホルダーヒアリング・意向把握（1〜3ヶ月）', bold=True, color_hex='7030A0')
    for b in [
        '浪江町長・双葉郡8町村長（首長レベルの意向確認）',
        '復興庁（福島復興推進グループ）・経済産業省資源エネルギー庁',
        '福島イノベーション・コースト構想推進機構（FRIC）',
        '地元産業界代表（商工会議所・農業協同組合・漁業協同組合）',
        '地域住民・帰還者・若者世代',
    ]:
        add_bullet(doc, b)

    add_para(doc, '【Step 3】多段階ワークショップ・共創プロセス（2〜5ヶ月）', bold=True, color_hex='7030A0')
    add_para(doc, '本ビジョンは「外部専門家が作る」ものでなく「地域とともに作る」ことを基本原則とします。', size=10, italic=True)
    make_table(doc,
        ['WS回', 'テーマ', '参加者規模', '目的'],
        [
            ['WS①（2〜3ヶ月）', '現状共有・課題認識', '30〜50名（浪江町・双葉郡関係者・企業・研究者）', '現状認識の共有・課題の洗い出し'],
            ['WS②（3〜4ヶ月）', '将来像・バックキャスティング', '50〜80名（福島県・首都圏関係者含む広域）', '2050年の姿を描き、逆算でロードマップを検討'],
            ['WS③（5ヶ月）', 'ビジョン素案レビュー・合意形成', '100名規模（全ステークホルダー）', '素案へのフィードバック・合意形成'],
            ['WS④（6ヶ月）', 'ビジョン発表・社会への発信', '広く一般参加', '成果報告・対外発信（NEDO報告会含む）'],
        ],
        col_widths=[3.0, 4.5, 5.5, 4.5]
    )

    add_para(doc, '【Step 4】ビジョン策定・ロードマップ設計（4〜5ヶ月）', bold=True, color_hex='7030A0')
    for b, t in [
        ('バックキャスティング・シナリオ分析：', '楽観・中庸・保守の3シナリオ（技術進歩速度・政策支援規模・需要増加速度の組み合わせ）。各シナリオにおける「分岐点」と「意思決定タイミング」の特定。Agent 2・3・4の分析結果を定量的前提として活用'),
        ('ビジョンの構成要素定義：', '目指す姿（2030・2040・2050）、重点戦略領域（製造・利活用・輸送・人材育成）、定量目標（水素製造量・CO2削減量・雇用創出数）、推進体制・ガバナンス設計'),
        ('政策・制度設計への落とし込み：', '国・県・市町村・民間の役割分担の明確化。ビジョン実現に必要な規制緩和・補助制度・基盤整備の整理'),
    ]:
        add_bullet(doc, t, bold_prefix=b)

    add_heading(doc, 'B. 作成するアウトプット', 2)
    make_table(doc,
        ['成果物', '内容', '形式'],
        [
            ['FH2R水素ビジョン2050（メイン）', '目指す姿・戦略・定量目標・ロードマップ', 'Word（A4・50〜70頁）＋概要版（10頁）'],
            ['ビジョン概要版（概念図）', '市民・一般向けのわかりやすいビジョン図', 'A1ポスター・PowerPoint1枚'],
            ['水素ロードマップ（段階的実施計画）', '2026〜2050年の施策・マイルストーン・KPI', 'ガントチャート＋指標マトリクス'],
            ['政策提言書', 'NEDO・国・県・町への具体的政策提言（制度・支援・規制）', 'Word（A4・20〜30頁）'],
            ['役割分担・ガバナンス設計書', '推進体制の設計（協議会・SPV・官民連携）', 'Word＋組織図'],
            ['シナリオ分析レポート', '3シナリオの定量試算・前提条件整理', 'Word（A4・10〜15頁）'],
            ['ワークショップ記録', '全4回の議事録・参加者意見集約', 'Word別冊（各回10頁）'],
            ['広報・普及用コンテンツ', '一般向けビジョン解説資料（リーフレット等）', 'PDF・Web用'],
        ],
        col_widths=[4.5, 8.0, 5.0]
    )
    add_para(doc, '※ ビジョンは「定性的方向性」と「定量的目標（KPI）」をセットで記述。「誰が」「いつまでに」「何をするか」の責任と期限を明示。ステークホルダーWSでの合意形成プロセスを経ていることを明記。', size=9, italic=True)

    add_heading(doc, 'C. 課題と解決方法', 2)
    make_table(doc,
        ['課題', '解決方法'],
        [
            ['「地域の夢」と「技術・事業の現実」の乖離（過度に楽観的なビジョンが実現できずに地域の失望を招くリスク）', 'Agent 2・3の定量的分析（技術コスト・需要規模）をビジョンの定量的前提として明示。3シナリオで「最低限実現すべきこと」と「理想」を分けて示す。WSで「できないこと」も正直に共有し信頼関係を構築'],
            ['多様なステークホルダー間の利害調整（国・県・町・企業・環境団体等の意見相違）', 'WSを「利害調整の場」として設計。事前の個別関係者調整を徹底。全員が合意できる「共通の価値観」（復興・脱炭素・地域産業再生）から議論をスタート'],
            ['帰還者が限られており住民合意形成が難しい', '帰還者だけでなく「ふるさと住民票」・オンライン参加・浪江出身者コミュニティも対象にした参加型設計'],
            ['水素の経済性が不確実なためビジョンの数値目標が設定しにくい', '感度分析で「条件付き目標」を設定（例：水素価格XX円/Nm³達成時の需要量）。「適応的ビジョン」として設計し、「前提条件モニタリング指標」を定めた生きたロードマップとする'],
            ['ビジョンが「絵に描いた餅」になるリスク', 'ビジョンと同時に「推進体制設計書」と「最初の3年間のアクションプラン」を作成。クイックウィン（2〜3年以内に着手可能なプロジェクト）を必ず特定。ビジョン発表後のフォローアップ会議（年1回）の開催を合意事項として盛り込む'],
        ],
        col_widths=[6.5, 11.0]
    )

    doc.add_page_break()

    # ====================== 7. チーム間連携・統合方針 ======================
    add_heading(doc, '3. チーム間連携・統合方針', 1)

    add_para(doc, '■ 主要な連携インターフェース', bold=True)
    make_table(doc,
        ['連携ペア', '連携内容', 'タイミング'],
        [
            ['Agent 2 ↔ Agent 3', '技術能力（製造規模・コスト）と需要規模の需給マッチング', 'Step 3〜4で相互フィードバック'],
            ['Agent 2 ↔ Agent 5', '新規R&Dの方向性とビジョンの技術的裏付けの整合', 'Step 4で技術実現可能性の確認'],
            ['Agent 3 ↔ Agent 5', '需要予測・事業性評価をビジョンの定量目標として活用', 'Step 3〜4で数値の整合'],
            ['Agent 4 ↔ Agent 5', '国内外事例の成功要因をビジョン策定に反映', 'Step 3（ビジョン骨格検討時）'],
            ['Agent 2・3・4 → Agent 5', '全調査成果のビジョンへの統合', 'Step 4〜5'],
        ],
        col_widths=[4.5, 8.5, 4.5]
    )

    doc.add_paragraph()
    add_para(doc, '■ 情報共有・管理体制', bold=True)
    for b in [
        '共有プラットフォーム：全エージェント共通のクラウドストレージ。最新版を常時参照可能に。機密情報の共有範囲を明示（NEDO内・チーム内・公開可）',
        '定例会議：月1回の全エージェント合同会議（Agent 1主宰）＋必要に応じた個別バイラテラル会議',
        '進捗報告：隔週でAgent 1に書面報告（1〜2頁のサマリー）',
    ]:
        add_bullet(doc, b)

    doc.add_paragraph()
    add_para(doc, '■ Agent 1（PM）の統合的役割', bold=True)
    for b in [
        '全調査項目の進捗管理・ボトルネック解消',
        'NEDO・発注者への定期報告（月次）',
        'ステークホルダー調整の全体コーディネート',
        '最終成果物の統合・編集・品質確認・4調査項目間の整合性チェック',
    ]:
        add_bullet(doc, b)

    # ====================== 8. スケジュール ======================
    doc.add_page_break()
    add_heading(doc, '4. スケジュール・マイルストーン', 1)

    add_para(doc, '■ 全体スケジュール（標準6ヶ月想定）', bold=True)
    make_table(doc,
        ['月', '調査項目①', '調査項目②', '調査項目③', '調査項目④', 'Agent 1（PM）'],
        [
            ['1ヶ月目', '文献調査・資料収集', '需要セクター確定・統計収集', '事例リスト・調査設計', '政策調査・関係者ヒアリング準備', '▲キックオフ'],
            ['2ヶ月目', 'NEDOヒアリング実施', 'フィールド調査開始', '文献・オンライン調査', 'WS①実施', '▲1ヶ月報告'],
            ['3ヶ月目', '技術ギャップ分析', 'ヒアリング継続', '現地・ヒアリング調査', 'シナリオ分析開始', '★中間報告会'],
            ['4ヶ月目', 'R&Dテーマ立案', '需要量推計・モデル構築', '比較分析・示唆抽出', 'WS②実施', '▲3ヶ月報告'],
            ['5ヶ月目', '報告書ドラフト', '事業性評価', '報告書ドラフト', 'ビジョン素案・WS③', '▲最終調整'],
            ['6ヶ月目', '最終報告書', '最終報告書', '最終報告書', 'ビジョン最終化・WS④', '★成果報告会'],
        ],
        col_widths=[2.0, 3.5, 3.5, 3.5, 3.5, 2.5]
    )

    doc.add_paragraph()
    add_para(doc, '■ マイルストーン一覧', bold=True)
    make_table(doc,
        ['ID', '内容', '時期', '承認者'],
        [
            ['M0', 'キックオフ：調査方針・体制確定', '開始時', 'NEDO・Agent 1'],
            ['M1', '調査設計完了：全調査の詳細設計・対象確定', '1ヶ月', 'Agent 1'],
            ['M2', '中間報告会：全項目中間成果の報告・方向性確認', '3ヶ月', 'NEDO'],
            ['M3', '需給分析完了：Agent 2・3の主要分析完了・整合確認', '4ヶ月', 'Agent 1'],
            ['M4', 'ビジョン素案：Agent 5によるビジョン素案・ステークホルダーレビュー', '5ヶ月', 'NEDO・自治体'],
            ['M5', '成果報告会：全調査成果の最終報告・ビジョン発表', '6ヶ月', 'NEDO・経産省'],
        ],
        col_widths=[1.5, 8.0, 2.0, 4.0]
    )

    doc.add_paragraph()
    add_para(doc, '■ クリティカルパス（早期着手が必要な事項）', bold=True)
    for b in [
        'ヒアリング対象企業・自治体との日程調整（早期着手必須）',
        'NEDOとの情報共有・意見確認の機会設定',
        'ビジョンWSへのキーパーソン（浪江町長・関係省庁）参加確保',
        '中間報告会（3ヶ月時点）でのNEDOによる方向性確認と早期フィードバック',
    ]:
        add_bullet(doc, b)

    # ====================== 9. 横断的留意事項 ======================
    doc.add_page_break()
    add_heading(doc, '5. 横断的留意事項（浪江・FH2Rの特殊性）', 1)

    add_para(doc, '■ 震災復興との整合', bold=True, color_hex='C00000')
    add_para(doc,
        '本調査のあらゆる場面において、「水素」は手段であり、目的は「浪江・双葉地域の真の復興と住民の暮らしの再建」であることを忘れない。'
        '水素ビジョンが復興の文脈から切り離された「技術展示」にならないよう、常に地域の現実に立脚した分析・提言を行う。', size=10.5)

    doc.add_paragraph()
    add_para(doc, '■ 廃炉との共存・活用', bold=True, color_hex='C00000')
    add_para(doc,
        '廃炉は2041〜51年まで続く長期プロセスであり、廃炉関連企業・作業員のエネルギー需要は無視できない要素。'
        '廃炉と水素が相互補完する構造を積極的に設計する。', size=10.5)

    doc.add_paragraph()
    add_para(doc, '■ 「復興のショーケース」としての発信', bold=True, color_hex='C00000')
    add_para(doc,
        '浪江・FH2Rの取り組みは国内外から注目される「復興×脱炭素×水素」の先進事例。'
        '国際水素サプライチェーン（日豪・日中東等）における「グリーン水素製造拠点」としての福島の位置づけを明確にすることは国家的意義を持つ。', size=10.5)

    # ====================== FOOTER ======================
    doc.add_paragraph()
    doc.add_paragraph()
    footer_p = doc.add_paragraph()
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer_p.add_run('― 以上 ―')
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.add_paragraph()
    meta_p = doc.add_paragraph()
    meta_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run2 = meta_p.add_run('作成：5エージェントチーム（PM・技術R&D・需要分析・事例調査・ビジョン策定）\n作成日：2026年3月14日\n次回改訂：中間報告会（3ヶ月時点）後')
    run2.font.size = Pt(9)
    run2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

    output_path = '/home/user/-/FH2R_水素研究_調査提案書.docx'
    doc.save(output_path)
    print(f'Saved: {output_path}')

if __name__ == '__main__':
    main()
