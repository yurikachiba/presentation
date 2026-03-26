#!/usr/bin/env python3
"""
html_to_pptx.py
HTMLスライドをパースしてpptxに変換するスクリプト

使い方:
  python html_to_pptx.py input.html output.pptx
"""

import sys
import io
import re
from pathlib import Path

from bs4 import BeautifulSoup
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# ── 定数 ──────────────────────────────────────────────
SLIDE_W = Inches(13.33)   # 1280px / 96dpi * 1 inch
SLIDE_H = Inches(7.5)     # 720px  / 96dpi * 1 inch

BG_COLOR    = RGBColor(0x2c, 0x3e, 0x50)
BG_DARK     = RGBColor(0x1e, 0x2b, 0x3c)
TEXT_COLOR  = RGBColor(0xf8, 0xfa, 0xfc)
ACCENT      = RGBColor(0x3b, 0x82, 0xf6)
MUTED       = RGBColor(0x94, 0xa3, 0xb8)

KW_COLOR    = RGBColor(0xff, 0x79, 0xc6)
FN_COLOR    = RGBColor(0x50, 0xfa, 0x7b)
TY_COLOR    = RGBColor(0x8b, 0xe9, 0xfd)
ST_COLOR    = RGBColor(0xf1, 0xfa, 0x8c)
CM_COLOR    = RGBColor(0x62, 0x72, 0xa4)
NM_COLOR    = RGBColor(0xbd, 0x93, 0xf9)
AN_COLOR    = RGBColor(0xff, 0xb8, 0x6c)

SPAN_CLASS_COLOR = {
    'kw': KW_COLOR, 'fn': FN_COLOR, 'ty': TY_COLOR,
    'st': ST_COLOR, 'cm': CM_COLOR, 'nm': NM_COLOR, 'an': AN_COLOR,
}

# ── ユーティリティ ────────────────────────────────────

def px(pixels):
    """ピクセル → EMU (96dpi基準)"""
    return Emu(int(pixels * 914400 / 96))


def set_bg(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, line_color=None, line_width=Pt(0)):
    from pptx.util import Pt
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        x, y, w, h
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
        shape.line.width = line_width
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, x, y, w, h, text, font_size=Pt(14),
                color=TEXT_COLOR, bold=False, align=PP_ALIGN.LEFT,
                word_wrap=True):
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = 'Meiryo'
    return txBox


def inner_text(el) -> str:
    """BeautifulSoupの要素からプレーンテキストを取得"""
    return el.get_text(separator='', strip=False)


def rich_runs_from_pre(pre_el):
    """
    <pre>または<pre><code>要素からシンタックスハイライト付きのrunリストを返す
    戻り値: [(text, color_or_None), ...]
    """
    # pre > code 構造の場合は code 要素を対象にする
    code_el = pre_el.find('code')
    target = code_el if code_el else pre_el

    runs = []
    for node in target.children:
        if isinstance(node, str):
            runs.append((node, None))
        elif node.name == 'span':
            cls = node.get('class', [])
            color = None
            for c in cls:
                if c in SPAN_CLASS_COLOR:
                    color = SPAN_CLASS_COLOR[c]
                    break
            runs.append((node.get_text(), color))
        else:
            runs.append((node.get_text(), None))
    return runs


def add_code_block(slide, x, y, w, h, pre_el, title_bar=None, font_size=Pt(10)):
    """
    コードブロック（タイトルバー付き）をスライドに追加
    """
    from pptx.util import Pt

    # 背景
    add_rect(slide, x, y, w, h, BG_DARK, RGBColor(0x44, 0x55, 0x66), Pt(1))

    current_y = y

    # タイトルバー
    if title_bar:
        bar_h = px(40)
        add_rect(slide, x, current_y, w, bar_h, RGBColor(0x10, 0x18, 0x28))
        add_textbox(slide, x + px(12), current_y, w - px(24), bar_h,
                    title_bar, font_size=Pt(11), color=ACCENT, bold=True)
        current_y += bar_h

    # コードテキスト（リッチテキスト）
    code_h = h - (current_y - y)
    txBox = slide.shapes.add_textbox(x + px(12), current_y + px(8),
                                     w - px(24), code_h - px(16))
    tf = txBox.text_frame
    tf.word_wrap = False

    runs = rich_runs_from_pre(pre_el)
    # 行ごとに段落を分ける
    full_text = ''.join(r[0] for r in runs)
    lines = full_text.split('\n')

    # spanの色情報をキャラクタ位置でマップ
    char_colors = {}
    pos = 0
    for text, color in runs:
        for c in text:
            char_colors[pos] = color
            pos += 1

    char_pos = 0
    for i, line in enumerate(lines):
        if i == 0:
            para = tf.paragraphs[0]
        else:
            para = tf.add_paragraph()
        para.space_after = Pt(0)
        para.space_before = Pt(0)

        # 連続した同色文字をまとめてrun化
        if not line:
            run = para.add_run()
            run.text = ''
            run.font.size = font_size
            run.font.color.rgb = TEXT_COLOR
            char_pos += 1  # '\n'
            continue

        seg_text = ''
        seg_color = char_colors.get(char_pos)
        for ch in line:
            c_color = char_colors.get(char_pos)
            if c_color == seg_color:
                seg_text += ch
            else:
                if seg_text:
                    run = para.add_run()
                    run.text = seg_text
                    run.font.size = font_size
                    run.font.bold = False
                    run.font.color.rgb = seg_color if seg_color else TEXT_COLOR
                seg_text = ch
                seg_color = c_color
            char_pos += 1
        if seg_text:
            run = para.add_run()
            run.text = seg_text
            run.font.size = font_size
            run.font.bold = False
            run.font.name = 'Consolas'
            run.font.color.rgb = seg_color if seg_color else TEXT_COLOR
        char_pos += 1  # '\n'


def svg_to_image_bytes(svg_str: str) -> bytes | None:
    """SVGをPNG bytesに変換（cairosvg）"""
    try:
        import cairosvg
        return cairosvg.svg2png(bytestring=svg_str.encode(), output_width=900, output_height=500)
    except Exception as e:
        print(f"  SVG変換失敗: {e}", file=sys.stderr)
        return None


# ── スライド変換 ──────────────────────────────────────

def convert_title_slide(slide, container):
    set_bg(slide, BG_COLOR)
    h1 = container.find('h1')
    if not h1:
        return
    text = h1.get_text(strip=True)
    font_size = Pt(28) if len(text) > 50 else Pt(36) if len(text) > 40 else Pt(44)
    add_textbox(slide,
                px(60), px(280), px(1160), px(160),
                text, font_size=font_size, color=TEXT_COLOR,
                bold=True, align=PP_ALIGN.CENTER)


def convert_quote_slide(slide, container):
    set_bg(slide, BG_COLOR)
    quote_div = container.find(class_='quote-text')
    if not quote_div:
        return

    # クオーテーションマーク
    for txBox, x, y in [
        (None, px(60), px(60)),
        (None, px(1140), px(580)),
    ]:
        tb = slide.shapes.add_textbox(
            px(60) if x == px(60) else px(1100),
            px(50) if y == px(60) else px(560),
            px(120), px(120)
        )
        tf = tb.text_frame
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = '\u201c' if x == px(60) else '\u201d'
        run.font.size = Pt(100)
        run.font.color.rgb = RGBColor(0x3b, 0x82, 0xf6)
        run.font.bold = True

    # 引用テキスト
    spans = quote_div.find_all('span')
    lines = [s.get_text(strip=True) for s in spans] if spans else [quote_div.get_text(strip=True)]
    full = '\n'.join(lines)
    font_size = Pt(24) if len(full) > 40 else Pt(32)

    tb = slide.shapes.add_textbox(px(160), px(260), px(960), px(200))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = line
        run.font.size = font_size
        run.font.color.rgb = TEXT_COLOR
        run.font.bold = True


def convert_tiled_slide(slide, container):
    set_bg(slide, BG_COLOR)
    title_el = container.find(class_='slide-title')
    if title_el:
        add_textbox(slide, px(60), px(40), px(1160), px(60),
                    title_el.get_text(strip=True),
                    font_size=Pt(28), color=TEXT_COLOR, bold=True)

    tiles = container.find_all(class_='tile')
    n = len(tiles)
    cols = 2 if n <= 4 else 3
    rows = -(-n // cols)  # ceiling div

    tile_w = px((1280 - 120 - (cols - 1) * 20) / cols)
    tile_h = px((720 - 140 - (rows - 1) * 20) / rows)

    for i, tile in enumerate(tiles):
        col = i % cols
        row = i // cols
        x = px(60 + col * ((1280 - 120) / cols + 20 / cols))
        y = px(120 + row * (tile_h / (914400 / 96) + 20))

        # 背景
        add_rect(slide, x, y, tile_w, tile_h, BG_DARK, ACCENT, Pt(2))

        # テキスト
        tile_text_el = tile.find(class_='tile-text') or tile.find(class_='tile-label')
        text = tile_text_el.get_text(strip=True) if tile_text_el else tile.get_text(strip=True)
        add_textbox(slide, x + px(20), y + px(tile_h / (914400 / 96) * 0.5),
                    tile_w - px(40), tile_h // 2,
                    text, font_size=Pt(18), color=TEXT_COLOR,
                    bold=True, align=PP_ALIGN.CENTER)


def convert_list_slide(slide, container):
    set_bg(slide, BG_COLOR)
    title_el = container.find(class_='slide-title')
    if title_el:
        add_textbox(slide, px(60), px(40), px(1160), px(60),
                    title_el.get_text(strip=True),
                    font_size=Pt(28), color=TEXT_COLOR, bold=True)

    items = container.select('.bullet-list li, ul li')
    n = len(items)
    font_size = Pt(14) if n >= 5 else Pt(18)
    item_h = px(60) if n >= 5 else px(80)
    pad_y = px(8) if n >= 5 else px(12)

    total_h = n * item_h + (n - 1) * pad_y
    start_y = px(360) - total_h // 2

    for i, item in enumerate(items):
        y = start_y + i * (item_h + pad_y)
        # 背景バー
        add_rect(slide, px(60), y, px(1160), item_h, BG_DARK, ACCENT, Pt(0))
        add_rect(slide, px(60), y, px(6), item_h, ACCENT)
        text = item.get_text(strip=True)
        add_textbox(slide, px(90), y, px(1100), item_h,
                    text, font_size=font_size, color=TEXT_COLOR)


def convert_two_column_slide(slide, container):
    set_bg(slide, BG_COLOR)
    title_el = container.find(class_='slide-title')
    title_text = title_el.get_text(strip=True) if title_el else ''
    if title_text:
        add_textbox(slide, px(60), px(40), px(1160), px(55),
                    title_text, font_size=Pt(26), color=TEXT_COLOR, bold=True)

    columns = container.select('.two-column > .column')
    if len(columns) < 2:
        columns = container.find_all(class_='column')

    col_y = px(110)
    col_h = px(580)
    col_w = px(580)

    for i, col in enumerate(columns[:2]):
        col_x = px(30 + i * 630)

        # コードブロック
        pre = col.find('pre')
        if pre:
            code_title_el = col.find(class_='code-title-bar')
            code_title = code_title_el.get_text(strip=True) if code_title_el else None
            add_code_block(slide, col_x, col_y, col_w, col_h,
                           pre, title_bar=code_title, font_size=Pt(9.5))
        else:
            # テキストカラム
            add_rect(slide, col_x, col_y, col_w, col_h, BG_DARK, ACCENT, Pt(1))
            h3 = col.find('h3')
            if h3:
                add_textbox(slide, col_x + px(20), col_y + px(20),
                            col_w - px(40), px(50),
                            h3.get_text(strip=True),
                            font_size=Pt(20), color=ACCENT, bold=True)
            paras = col.find_all('p')
            text_y = col_y + px(80)
            for p_el in paras:
                text = p_el.get_text(strip=True)
                if text:
                    add_textbox(slide, col_x + px(20), text_y,
                                col_w - px(40), px(80),
                                text, font_size=Pt(14), color=TEXT_COLOR,
                                word_wrap=True)
                    text_y += px(90)

            # problem-box
            prob = col.find(class_='problem-box')
            if prob:
                add_rect(slide, col_x, col_y, col_w, col_h,
                         RGBColor(0x2a, 0x1a, 0x2e), KW_COLOR, Pt(1))
                h3 = prob.find('h3')
                if h3:
                    add_textbox(slide, col_x + px(20), col_y + px(20),
                                col_w - px(40), px(50),
                                h3.get_text(strip=True),
                                font_size=Pt(18), color=KW_COLOR, bold=True)
                paras = prob.find_all('p')
                p_y = col_y + px(80)
                for p_el in paras:
                    text = p_el.get_text(strip=True)
                    if text:
                        tb = add_textbox(slide, col_x + px(20), p_y,
                                         col_w - px(40), px(80),
                                         text, font_size=Pt(13), color=TEXT_COLOR,
                                         word_wrap=True)
                        p_y += px(90)


def convert_svg_slide(slide, container):
    """アーキテクチャ図 / チャートスライド"""
    set_bg(slide, BG_COLOR)
    title_el = container.find(class_='slide-title')
    if title_el:
        add_textbox(slide, px(60), px(40), px(1160), px(55),
                    title_el.get_text(strip=True),
                    font_size=Pt(26), color=TEXT_COLOR, bold=True)

    svg_container = container.find(class_='svg-container')
    if not svg_container:
        return

    svg_el = svg_container.find('svg')
    if not svg_el:
        return

    svg_str = str(svg_el)
    img_bytes = svg_to_image_bytes(svg_str)
    if img_bytes:
        img_stream = io.BytesIO(img_bytes)
        slide.shapes.add_picture(img_stream, px(90), px(110), px(1100), px(570))
    else:
        add_textbox(slide, px(90), px(300), px(1100), px(100),
                    "[アーキテクチャ図 / チャート]",
                    font_size=Pt(20), color=MUTED, align=PP_ALIGN.CENTER)


# ── メイン処理 ────────────────────────────────────────

def detect_slide_type(container):
    classes = container.get('class', [])
    if 'title-slide' in classes:
        return 'title'
    if container.find(class_='quote-slide') or container.find(class_='quote-text'):
        return 'quote'
    if container.find(class_='tiled-layout'):
        return 'tiled'
    if container.find(class_='svg-container'):
        return 'svg'
    if container.find(class_='two-column'):
        return 'two_column'
    if container.find(class_='list-container') or container.find(class_='bullet-list'):
        return 'list'
    return 'generic'


def html_to_pptx(html_path: str, output_path: str):
    html = Path(html_path).read_text(encoding='utf-8')
    soup = BeautifulSoup(html, 'html.parser')

    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H

    blank_layout = prs.slide_layouts[6]  # blank

    containers = soup.select('.slide-container')
    print(f"スライド数: {len(containers)}")

    for i, container in enumerate(containers):
        slide_type = detect_slide_type(container)
        print(f"  Slide {i+1}: {slide_type}")

        slide = prs.slides.add_slide(blank_layout)

        if slide_type == 'title':
            convert_title_slide(slide, container)
        elif slide_type == 'quote':
            convert_quote_slide(slide, container)
        elif slide_type == 'tiled':
            convert_tiled_slide(slide, container)
        elif slide_type == 'list':
            convert_list_slide(slide, container)
        elif slide_type == 'two_column':
            convert_two_column_slide(slide, container)
        elif slide_type == 'svg':
            convert_svg_slide(slide, container)
        else:
            # generic: タイトルとテキストだけ抽出
            set_bg(slide, BG_COLOR)
            text = container.get_text(separator='\n', strip=True)[:500]
            add_textbox(slide, px(60), px(60), px(1160), px(600),
                        text, font_size=Pt(14), color=TEXT_COLOR, word_wrap=True)

    prs.save(output_path)
    print(f"\n保存完了: {output_path}")


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print("使い方: python html_to_pptx.py input.html output.pptx")
        sys.exit(1)
    html_to_pptx(sys.argv[1], sys.argv[2])
