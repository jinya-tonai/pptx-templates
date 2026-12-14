#!/usr/bin/env python3
"""デッキJSON（型＋スロット）からネイティブ編集可能なPPTXを生成する。

使い方: python3 build_pptx.py deck.json out.pptx
型の一覧とスロット定義は ../templates/catalog.json が正本。
新しい型を足すときは render_<id>() を実装して RENDERERS に登録する。
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deck_spec import build_sources_workbook, resolve_deck, validate_deck  # noqa: E402

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

W, H = 13.333, 7.5
MARGIN = 0.6
CONTENT_W = W - MARGIN * 2

DEFAULT_THEME = {
    "primary": "0F2B46",
    "accent": "1B9AAA",
    "accent2": "F2A65A",
    "light": "EEF3F6",
    "text": "1C2733",
    "muted": "5A6B7A",
    "white": "FFFFFF",
    "font": "Yu Gothic",
    "font_en": "Arial",
    "mode": "handout",
}


def rgb(hexstr):
    return RGBColor.from_string(hexstr)


class Theme:
    def __init__(self, overrides=None):
        merged = dict(DEFAULT_THEME)
        merged.update(overrides or {})
        self.font = merged.pop("font")
        self.font_en = merged.pop("font_en")
        self.mode = merged.pop("mode")
        self.c = {k: rgb(v) for k, v in merged.items()}


def _set_run(run, theme, size, bold, color):
    f = run.font
    f.name = theme.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = color
    # 日本語フォントは east asian typeface にも設定しないと PowerPoint で効かない
    rpr = run._r.get_or_add_rPr()
    # 英数字は欧文フォント、和文は和文フォント（NG9・暗黙17）
    for tag, face in (("a:latin", theme.font_en), ("a:ea", theme.font), ("a:cs", theme.font_en)):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", face)


def add_text(slide, theme, x, y, w, h, text, size=16, bold=False, color=None,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.15):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        _set_run(run, theme, size, bold, color or theme.c["text"])
    return box


def add_rect(slide, theme, x, y, w, h, fill, rounded=False, line=None):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sp = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            sp.adjustments[0] = 0.06
        except Exception:
            pass
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(1)
    sp.shadow.inherit = False
    return sp


def add_circle(slide, theme, cx, cy, d, fill):
    sp = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def header(slide, theme, data):
    """本文スライド共通: 左バー＋タイトル（結論）＋任意の補足メッセージ。戻り値は本文開始Y。"""
    if data.get("section"):
        add_text(slide, theme, MARGIN, 0.18, 8, 0.3, f"■ {data['section']}",
                 size=11, bold=True, color=theme.c["muted"])
    if data.get("tag"):
        add_rect(slide, theme, W - MARGIN - 1.1, 0.14, 1.1, 0.34, None,
                 line=theme.c["muted"])
        add_text(slide, theme, W - MARGIN - 1.1, 0.14, 1.1, 0.34, data["tag"],
                 size=11, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
    title = data.get("title", "")
    lines = title.count("\n") + 1
    add_rect(slide, theme, MARGIN, 0.52, 0.09, 0.62 if lines == 1 else 1.02,
             theme.c["accent"])
    add_text(slide, theme, MARGIN + 0.28, 0.48, CONTENT_W - 0.3,
             0.75 if lines == 1 else 1.15, title,
             size=27 if lines == 1 else 23, bold=True, color=theme.c["primary"],
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
    rule_y = 1.28 if lines == 1 else 1.7
    add_rect(slide, theme, MARGIN, rule_y, CONTENT_W, 0.022, theme.c["primary"])
    y = rule_y + 0.14
    if data.get("message"):
        add_text(slide, theme, MARGIN + 0.28, y, CONTENT_W - 0.3, 0.45,
                 data["message"], size=15, color=theme.c["muted"])
        y += 0.55
    return y + 0.15


def footer(slide, theme, deck, page, data=None):
    data = data or {}
    lines = []
    if data.get("note"):
        lines.append(f"注：{data['note']}")
    if data.get("source"):
        lines.append(f"出所：{data['source']}")
    if lines:
        add_text(slide, theme, MARGIN, H - 0.78, 9.5, 0.62, "\n".join(lines),
                 size=10, color=theme.c["muted"], line_spacing=1.25)
    elif deck.get("footer"):
        add_text(slide, theme, MARGIN, H - 0.42, 8, 0.3, deck["footer"],
                 size=10, color=theme.c["muted"])
    add_text(slide, theme, W - MARGIN - 0.6, H - 0.42, 0.6, 0.3, str(page),
             size=10, color=theme.c["muted"], align=PP_ALIGN.RIGHT)


def bullet_block(slide, theme, x, y, w, bullets, gap=0.28, head_size=17, body_size=14.5,
                 head_h=0.44, body_h=0.62, head_color=None, body_color=None):
    """bullets: 文字列 or {head, body} の配列。描画後のYを返す。"""
    cy = y
    for b in bullets:
        if isinstance(b, str):
            head, body = b, ""
        else:
            head, body = b.get("head", ""), b.get("body", "")
        add_rect(slide, theme, x, cy + 0.09, 0.13, 0.13, theme.c["accent"])
        if head:
            add_text(slide, theme, x + 0.32, cy, w - 0.32, 0.42, head,
                     size=head_size, bold=True, color=head_color or theme.c["text"])
            cy += head_h
        if body:
            # 見出しなしのときは本文を主文として置く
            add_text(slide, theme, x + 0.32, cy, w - 0.32, 0.75, body,
                     size=body_size if head else head_size - 1.5,
                     color=body_color or (theme.c["muted"] if head else theme.c["text"]),
                     line_spacing=1.25)
            cy += body_h if head else 0.52
        cy += gap
    return cy


# --- 型レンダラー -----------------------------------------------------------

def render_cover(slide, theme, data, deck, page):
    set_bg(slide, theme.c["primary"])
    add_rect(slide, theme, MARGIN, 2.05, 0.9, 0.1, theme.c["accent"])
    add_text(slide, theme, MARGIN, 2.35, CONTENT_W, 1.9, data["title"],
             size=42, bold=True, color=theme.c["white"], line_spacing=1.2)
    if data.get("subtitle"):
        add_text(slide, theme, MARGIN, 4.35, CONTENT_W, 0.7, data["subtitle"],
                 size=19, color=theme.c["white"])
    if data.get("meta"):
        add_text(slide, theme, MARGIN, H - 0.95, CONTENT_W, 0.4, data["meta"],
                 size=13, color=theme.c["white"])


def render_agenda(slide, theme, data, deck, page):
    y = header(slide, theme, {"title": data.get("title", "アジェンダ")})
    items = data["items"]
    row_h = min(0.92, (H - y - 0.7) / max(len(items), 1))
    for i, item in enumerate(items):
        cy = y + i * row_h
        add_circle(slide, theme, MARGIN + 0.32, cy + row_h / 2, 0.52, theme.c["primary"])
        add_text(slide, theme, MARGIN + 0.06, cy + row_h / 2 - 0.21, 0.52, 0.42,
                 str(i + 1), size=17, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER)
        add_text(slide, theme, MARGIN + 0.95, cy, CONTENT_W - 1.0, row_h, item,
                 size=19, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        if i < len(items) - 1:
            add_rect(slide, theme, MARGIN + 0.95, cy + row_h - 0.01,
                     CONTENT_W - 1.0, 0.014, theme.c["light"])


def render_section(slide, theme, data, deck, page):
    set_bg(slide, theme.c["primary"])
    if data.get("number"):
        add_text(slide, theme, MARGIN, 1.7, CONTENT_W, 1.2, str(data["number"]),
                 size=54, bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN, 3.05, CONTENT_W, 1.2, data["title"],
             size=38, bold=True, color=theme.c["white"])
    if data.get("subtitle"):
        add_text(slide, theme, MARGIN, 4.3, CONTENT_W, 0.6, data["subtitle"],
                 size=17, color=theme.c["white"])


def render_message_bullets(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    bullet_block(slide, theme, MARGIN + 0.1, y + 0.15, CONTENT_W - 0.2, data["bullets"])


def render_comparison(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    col_w = (CONTENT_W - 0.4) / 2
    panel_h = H - y - (1.95 if data.get("verdict") else 0.95)
    for i, key in enumerate(("left", "right")):
        side = data[key]
        x = MARGIN + i * (col_w + 0.4)
        head_color = theme.c["muted"] if i == 0 else theme.c["accent"]
        add_rect(slide, theme, x, y, col_w, panel_h, theme.c["light"], rounded=True)
        add_rect(slide, theme, x, y, col_w, 0.68, head_color, rounded=True)
        add_rect(slide, theme, x, y + 0.34, col_w, 0.34, head_color)
        add_text(slide, theme, x + 0.3, y, col_w - 0.6, 0.68, side["head"],
                 size=18, bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
        bullet_block(slide, theme, x + 0.3, y + 0.95, col_w - 0.6,
                     side.get("bullets", []), gap=0.16, head_size=15.5, body_size=13.5)
    if data.get("verdict"):
        vy = y + panel_h + 0.25
        add_rect(slide, theme, MARGIN, vy, CONTENT_W, 0.62, theme.c["primary"], rounded=True)
        add_text(slide, theme, MARGIN + 0.3, vy, CONTENT_W - 0.6, 0.62, data["verdict"],
                 size=16, bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)


def render_three_cards(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    cards = data["cards"]
    gap = 0.35
    card_w = (CONTENT_W - gap * (len(cards) - 1)) / len(cards)
    card_h = H - y - 0.85
    for i, card in enumerate(cards):
        x = MARGIN + i * (card_w + gap)
        add_rect(slide, theme, x, y, card_w, card_h, theme.c["light"], rounded=True)
        add_rect(slide, theme, x, y, card_w, 0.12, theme.c["accent"])
        add_text(slide, theme, x + 0.3, y + 0.35, card_w - 0.6, 0.5, f"0{i + 1}",
                 size=15, bold=True, color=theme.c["accent"])
        add_text(slide, theme, x + 0.3, y + 0.85, card_w - 0.6, 0.95, card["head"],
                 size=20, bold=True, color=theme.c["primary"], line_spacing=1.2)
        add_text(slide, theme, x + 0.3, y + 1.62, card_w - 0.6, card_h - 1.85,
                 card.get("body", ""), size=14.5, color=theme.c["muted"], line_spacing=1.35)


def render_kpi(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    metrics = data["metrics"]
    gap = 0.35
    card_w = (CONTENT_W - gap * (len(metrics) - 1)) / len(metrics)
    card_h = 3.1
    cy = y + 0.55
    for i, m in enumerate(metrics):
        x = MARGIN + i * (card_w + gap)
        add_rect(slide, theme, x, cy, card_w, card_h, theme.c["light"], rounded=True)
        value = str(m["value"])
        value_size = 42 if len(value) <= 6 else 33 if len(value) <= 9 else 27
        add_text(slide, theme, x + 0.2, cy + 0.5, card_w - 0.4, 0.95, value,
                 size=value_size, bold=True, color=theme.c["accent"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, x + 0.25, cy + 1.6, card_w - 0.5, 0.6, m["label"],
                 size=16, bold=True, align=PP_ALIGN.CENTER)
        if m.get("note"):
            add_text(slide, theme, x + 0.25, cy + 2.25, card_w - 0.5, 0.7, m["note"],
                     size=12.5, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                     line_spacing=1.3)


def render_process(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    steps = data["steps"]
    gap = 0.55
    card_w = (CONTENT_W - gap * (len(steps) - 1)) / len(steps)
    card_h = 3.3
    cy = y + 0.6
    for i, step in enumerate(steps):
        x = MARGIN + i * (card_w + gap)
        add_rect(slide, theme, x, cy, card_w, card_h, theme.c["light"], rounded=True)
        add_circle(slide, theme, x + card_w / 2, cy + 0.62, 0.66, theme.c["accent"])
        add_text(slide, theme, x + card_w / 2 - 0.33, cy + 0.62 - 0.24, 0.66, 0.48,
                 str(i + 1), size=19, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER)
        add_text(slide, theme, x + 0.22, cy + 1.15, card_w - 0.44, 0.85, step["head"],
                 size=17, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 line_spacing=1.2)
        add_text(slide, theme, x + 0.22, cy + 2.0, card_w - 0.44, card_h - 2.15,
                 step.get("body", ""), size=13, color=theme.c["muted"],
                 align=PP_ALIGN.CENTER, line_spacing=1.3)
        if i < len(steps) - 1:
            add_text(slide, theme, x + card_w - 0.02, cy + card_h / 2 - 0.3, gap + 0.04,
                     0.6, "›", size=30, bold=True, color=theme.c["accent"],
                     align=PP_ALIGN.CENTER)


def render_timeline(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    events = data["events"]
    line_y = y + 1.55
    add_rect(slide, theme, MARGIN + 0.2, line_y, CONTENT_W - 0.4, 0.035, theme.c["light"])
    col_w = CONTENT_W / len(events)
    for i, ev in enumerate(events):
        cx = MARGIN + col_w * i + col_w / 2
        add_text(slide, theme, cx - col_w / 2 + 0.1, line_y - 0.95, col_w - 0.2, 0.5,
                 ev["when"], size=16, bold=True, color=theme.c["accent"],
                 align=PP_ALIGN.CENTER)
        add_circle(slide, theme, cx, line_y + 0.017, 0.24, theme.c["accent"])
        add_text(slide, theme, cx - col_w / 2 + 0.12, line_y + 0.45, col_w - 0.24, 0.8,
                 ev["head"], size=15.5, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.2)
        if ev.get("body"):
            add_text(slide, theme, cx - col_w / 2 + 0.12, line_y + 1.3, col_w - 0.24, 1.3,
                     ev["body"], size=12.5, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.3)


def _style_cell(cell, theme, text, size, bold, color, fill, align=PP_ALIGN.LEFT):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.16)
    cell.margin_right = Inches(0.12)
    cell.margin_top = Inches(0.04)
    cell.margin_bottom = Inches(0.04)
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    tf = cell.text_frame
    tf.word_wrap = True
    tf.text = ""
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.15
    run = p.add_run()
    run.text = str(text)
    _set_run(run, theme, size, bold, color)


def render_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    headers = data["headers"]
    rows = data["rows"]
    n_rows, n_cols = len(rows) + 1, len(headers)
    table_h = min(0.58 * n_rows, H - y - 1.0)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN), Inches(y + 0.1),
                                   Inches(CONTENT_W), Inches(table_h))
    table = shape.table
    widths = data.get("col_widths")
    if widths and len(widths) == n_cols:
        total = sum(widths)
        for i, wgt in enumerate(widths):
            table.columns[i].width = Inches(CONTENT_W * wgt / total)
    else:
        # 1列目は項目名として少し広く
        first = CONTENT_W * 0.26 if n_cols > 1 else CONTENT_W
        rest = (CONTENT_W - first) / max(n_cols - 1, 1)
        for i in range(n_cols):
            table.columns[i].width = Inches(first if i == 0 else rest)
    for j, htxt in enumerate(headers):
        _style_cell(table.cell(0, j), theme, htxt, 14.5, True,
                    theme.c["white"], theme.c["primary"])
    for i, row in enumerate(rows):
        fill = theme.c["white"] if i % 2 == 0 else theme.c["light"]
        for j, val in enumerate(row):
            _style_cell(table.cell(i + 1, j), theme, val, 13.5, j == 0,
                        theme.c["text"], fill)
    if data.get("note"):
        add_text(slide, theme, MARGIN, y + 0.1 + table_h + 0.18, CONTENT_W, 0.4,
                 data["note"], size=11.5, color=theme.c["muted"])


def render_bar_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    chart_data = CategoryChartData()
    chart_data.categories = data["categories"]
    for s in data["series"]:
        chart_data.add_series(s["name"], s["values"])
    chart_w = CONTENT_W - 4.35 if data.get("status") == "ghost" else CONTENT_W - 1.2
    shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGIN), Inches(y + 0.1),
        Inches(chart_w), Inches(H - y - 1.15), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = len(data["series"]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(12)
        chart.legend.font.name = theme.font
    palette = [theme.c["accent"], theme.c["primary"], theme.c["accent2"], theme.c["muted"]]
    for i, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = palette[i % len(palette)]
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
    chart.value_axis.has_major_gridlines = False  # 目盛線は削る（核心6・NG6）
    if data.get("note"):
        add_text(slide, theme, MARGIN, H - 0.85, CONTENT_W, 0.4, data["note"],
                 size=11.5, color=theme.c["muted"])


def render_layers(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    layers = data["layers"]
    gap = 0.22
    row_h = min(1.05, (H - y - 0.8 - gap * (len(layers) - 1)) / len(layers))
    label_w = 2.7
    for i, layer in enumerate(layers):
        cy = y + 0.1 + i * (row_h + gap)
        add_rect(slide, theme, MARGIN, cy, label_w, row_h, theme.c["primary"], rounded=True)
        add_text(slide, theme, MARGIN + 0.25, cy, label_w - 0.5, row_h, layer["head"],
                 size=16, bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.2)
        items = layer.get("items", [])
        if items:
            area_x = MARGIN + label_w + 0.3
            area_w = CONTENT_W - label_w - 0.3
            chip_gap = 0.22
            chip_w = (area_w - chip_gap * (len(items) - 1)) / len(items)
            for j, item in enumerate(items):
                cx = area_x + j * (chip_w + chip_gap)
                add_rect(slide, theme, cx, cy, chip_w, row_h, theme.c["light"],
                         rounded=True)
                add_text(slide, theme, cx + 0.15, cy, chip_w - 0.3, row_h, item,
                         size=14, bold=True, color=theme.c["primary"],
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


def render_matrix(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    quads = data["quadrants"]
    grid_x, grid_y = MARGIN + 0.75, y + 0.15
    grid_w, grid_h = CONTENT_W - 1.5, H - y - 1.35
    cell_w, cell_h = grid_w / 2 - 0.09, grid_h / 2 - 0.09
    fills = [theme.c["light"], theme.c["accent"], theme.c["light"], theme.c["light"]]
    for i, q in enumerate(quads):
        cx = grid_x + (i % 2) * (cell_w + 0.18)
        cy = grid_y + (i // 2) * (cell_h + 0.18)
        add_rect(slide, theme, cx, cy, cell_w, cell_h, fills[i], rounded=True)
        head_color = theme.c["white"] if i == 1 else theme.c["primary"]
        body_color = theme.c["white"] if i == 1 else theme.c["muted"]
        add_text(slide, theme, cx + 0.3, cy + 0.25, cell_w - 0.6, 0.5, q["head"],
                 size=18, bold=True, color=head_color)
        add_text(slide, theme, cx + 0.3, cy + 0.85, cell_w - 0.6, cell_h - 1.05,
                 q.get("body", ""), size=13.5, color=body_color, line_spacing=1.35)
    add_text(slide, theme, grid_x, grid_y + grid_h + 0.12, grid_w, 0.4,
             f"→ {data['x_label']}", size=13, bold=True, color=theme.c["muted"],
             align=PP_ALIGN.CENTER)
    # 縦軸ラベルは左に横書きで置く（回転テキストは編集時に扱いにくいため）
    add_text(slide, theme, MARGIN - 0.15, grid_y, 0.85, grid_h,
             f"↑\n{data['y_label']}", size=13, bold=True, color=theme.c["muted"],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)


def render_next_actions(slide, theme, data, deck, page):
    y = header(slide, theme, {**data, "title": data.get("title", "まとめと次アクション")})
    left_w = CONTENT_W * 0.46
    add_text(slide, theme, MARGIN, y, left_w, 0.45, "まとめ", size=17, bold=True,
             color=theme.c["accent"])
    summary = data["summary"]
    if isinstance(summary, str):
        summary = [summary]
    bullet_block(slide, theme, MARGIN, y + 0.55, left_w, summary,
                 gap=0.2, head_size=15.5, body_size=13.5)
    right_x = MARGIN + left_w + 0.55
    right_w = CONTENT_W - left_w - 0.55
    add_text(slide, theme, right_x, y, right_w, 0.45, "次アクション", size=17,
             bold=True, color=theme.c["accent"])
    cy = y + 0.55
    for a in data["actions"]:
        add_rect(slide, theme, right_x, cy, right_w, 0.92, theme.c["light"], rounded=True)
        add_text(slide, theme, right_x + 0.28, cy + 0.12, right_w - 0.56, 0.45,
                 a["what"], size=15.5, bold=True)
        add_text(slide, theme, right_x + 0.28, cy + 0.52, right_w - 0.56, 0.35,
                 f"{a.get('who', '')}　{a.get('when', '')}".strip(),
                 size=12.5, color=theme.c["muted"])
        cy += 1.08


# --- 追加型レンダラー（X投稿10件の取り込み、2026-12-07） -------------------
import math

from pptx.enum.shapes import MSO_CONNECTOR


def add_line(slide, theme, x1, y1, x2, y2, color=None, width=1.25, dash=None, arrow=False):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                      Inches(x2), Inches(y2))
    conn.line.color.rgb = color or theme.c["muted"]
    conn.line.width = Pt(width)
    conn.shadow.inherit = False
    if dash or arrow:
        ln = conn.line._get_or_add_ln()
        if dash:
            d = ln.makeelement(qn("a:prstDash"), {"val": dash})
            ln.append(d)
        if arrow:
            tail = ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"})
            ln.append(tail)
    return conn


def add_poly(slide, theme, points, fill, line=None):
    """points: [(x,y),...] inch座標の多角形（ネイティブ図形）"""
    builder = slide.shapes.build_freeform(Inches(points[0][0]), Inches(points[0][1]))
    builder.add_line_segments([(Inches(x), Inches(y)) for x, y in points[1:]], close=True)
    sp = builder.convert_to_shape()
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(1)
    sp.shadow.inherit = False
    return sp


def _arc_points(cx, cy, r, start_deg, end_deg, steps=24):
    return [(cx + r * math.cos(math.radians(start_deg + (end_deg - start_deg) * i / steps)),
             cy + r * math.sin(math.radians(start_deg + (end_deg - start_deg) * i / steps)))
            for i in range(steps + 1)]


def add_harvey(slide, theme, cx, cy, d, score, color=None):
    """ハーベイボール: score 0〜4 の塗り（0=白, 4=全塗り）"""
    color = color or theme.c["primary"]
    circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2),
                                  Inches(d), Inches(d))
    circ.shadow.inherit = False
    if score >= 4:
        circ.fill.solid(); circ.fill.fore_color.rgb = color
        circ.line.fill.background()
        return
    circ.fill.solid(); circ.fill.fore_color.rgb = theme.c["white"]
    circ.line.color.rgb = color; circ.line.width = Pt(1.25)
    if score > 0:
        frac = score / 4
        pts = [(cx, cy)] + _arc_points(cx, cy, d / 2, -90, -90 + frac * 360)
        add_poly(slide, theme, pts, color)


def _box(slide, theme, x, y, w, h, head, body="", fill=None, head_color=None,
         body_color=None, head_size=16, body_size=12.5, align=PP_ALIGN.LEFT, line=None):
    add_rect(slide, theme, x, y, w, h, fill if fill is not None else theme.c["light"],
             rounded=True, line=line)
    pad = 0.22
    add_text(slide, theme, x + pad, y + 0.14, w - pad * 2, 0.55, head, size=head_size,
             bold=True, color=head_color or theme.c["primary"], align=align, line_spacing=1.15)
    if body:
        add_text(slide, theme, x + pad, y + 0.68, w - pad * 2, h - 0.8, body,
                 size=body_size, color=body_color or theme.c["muted"], align=align,
                 line_spacing=1.3)


def render_exec_summary(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    row_h = min(1.18, (H - y - 0.85) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.1 + i * row_h
        if i:
            add_rect(slide, theme, MARGIN, cy - 0.04, CONTENT_W, 0.014, theme.c["light"])
        add_rect(slide, theme, MARGIN, cy + 0.08, 0.42, 0.42, theme.c["primary"])
        add_text(slide, theme, MARGIN, cy + 0.08, 0.42, 0.42, str(i + 1), size=15,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.62, cy + 0.08, 1.55, 0.45, r["label"], size=15,
                 bold=True, color=theme.c["muted"])
        is_last = i == len(rows) - 1
        add_text(slide, theme, MARGIN + 2.3, cy, CONTENT_W - 2.4, 0.55, r["head"], size=19,
                 bold=True, color=theme.c["accent"] if is_last else theme.c["text"])
        if r.get("body"):
            add_text(slide, theme, MARGIN + 2.3, cy + 0.52, CONTENT_W - 2.4, 0.45,
                     r["body"], size=13.5, color=theme.c["muted"])


def render_pyramid(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    add_rect(slide, theme, 3.4, y + 0.05, W - 6.8, 0.78, theme.c["primary"], rounded=True)
    add_text(slide, theme, 3.4, y + 0.05, W - 6.8, 0.78, data["conclusion"], size=20,
             bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(slide, theme, MARGIN, y + 0.2, 1.2, 0.4, "結論", size=12, bold=True,
             color=theme.c["muted"])
    reasons = data["reasons"]
    gap = 0.35
    col_w = (CONTENT_W - gap * (len(reasons) - 1)) / len(reasons)
    ry = y + 1.35
    add_line(slide, theme, W / 2, y + 0.83, W / 2, ry - 0.22, theme.c["muted"])
    centers = [MARGIN + i * (col_w + gap) + col_w / 2 for i in range(len(reasons))]
    add_line(slide, theme, centers[0], ry - 0.22, centers[-1], ry - 0.22, theme.c["muted"])
    add_text(slide, theme, MARGIN, ry + 0.15, 1.2, 0.4, "理由", size=12, bold=True,
             color=theme.c["muted"])
    for i, r in enumerate(reasons):
        x = MARGIN + i * (col_w + gap)
        add_line(slide, theme, centers[i], ry - 0.22, centers[i], ry, theme.c["muted"])
        add_rect(slide, theme, x, ry, col_w, 0.72, theme.c["white"], line=theme.c["primary"])
        add_text(slide, theme, x + 0.15, ry, col_w - 0.3, 0.72, r["head"], size=16.5,
                 bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        ey = ry + 0.95
        for ev in r.get("evidence", []):
            add_rect(slide, theme, x, ey, col_w, 1.02, theme.c["light"], rounded=True)
            add_text(slide, theme, x + 0.2, ey + 0.1, col_w - 0.4, 0.85, ev, size=13.5,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)
            ey += 1.16
    add_text(slide, theme, MARGIN, ry + 1.15, 1.2, 0.4, "根拠", size=12, bold=True,
             color=theme.c["muted"])


def _tree(slide, theme, data, root_fill=None):
    y = header(slide, theme, data)
    branches = data["branches"]
    root_w, root_h = 2.9, 1.5
    root_x, root_y = MARGIN, y + (H - y - 1.0) / 2 - root_h / 2
    add_rect(slide, theme, root_x, root_y, root_w, root_h,
             root_fill or theme.c["primary"], rounded=True)
    add_text(slide, theme, root_x + 0.25, root_y, root_w - 0.5, root_h, data["root"],
             size=17, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25)
    area_x = root_x + root_w + 0.85
    branch_w = 2.55
    child_x = area_x + branch_w + 0.75
    child_w = W - MARGIN - child_x - 1.85
    total_children = sum(max(len(b.get("children", [])), 1) for b in branches)
    avail = H - y - 0.95
    unit = avail / total_children
    cy = y + 0.1
    root_cy = root_y + root_h / 2
    add_line(slide, theme, root_x + root_w, root_cy, area_x - 0.42, root_cy, theme.c["muted"])
    branch_centers = []
    for b in branches:
        children = b.get("children", [])
        span = unit * max(len(children), 1)
        bcy = cy + span / 2
        branch_centers.append(bcy)
        add_rect(slide, theme, area_x, bcy - 0.42, branch_w, 0.84, theme.c["white"],
                 rounded=True, line=theme.c["primary"])
        add_text(slide, theme, area_x + 0.15, bcy - 0.42, branch_w - 0.3, 0.84, b["head"],
                 size=15.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        add_line(slide, theme, area_x - 0.42, bcy, area_x, bcy, theme.c["muted"])
        if children:
            add_line(slide, theme, area_x + branch_w, bcy, child_x - 0.38, bcy,
                     theme.c["muted"])
            child_centers = []
            for j, ch in enumerate(children):
                ccy = cy + unit * j + unit / 2
                child_centers.append(ccy)
                hi = ch.get("highlight")
                add_rect(slide, theme, child_x, ccy - 0.36, child_w, 0.72, theme.c["white"],
                         rounded=True,
                         line=theme.c["accent"] if hi else theme.c["muted"])
                add_text(slide, theme, child_x + 0.15, ccy - 0.36, child_w - 0.3, 0.72,
                         ch["head"], size=14.5, bold=bool(hi),
                         color=theme.c["accent"] if hi else theme.c["text"],
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
                add_line(slide, theme, child_x - 0.38, ccy, child_x, ccy, theme.c["muted"])
                eff = ch.get("effect") or ch.get("value") or ch.get("note")
                if eff:
                    add_text(slide, theme, child_x + child_w + 0.18, ccy - 0.3, 1.65, 0.6,
                             str(eff), size=14, bold=True,
                             color=theme.c["accent"] if hi else theme.c["muted"],
                             anchor=MSO_ANCHOR.MIDDLE)
            if len(child_centers) > 1:
                add_line(slide, theme, child_x - 0.38, child_centers[0],
                         child_x - 0.38, child_centers[-1], theme.c["muted"])
        cy += span
    if len(branch_centers) > 1:
        add_line(slide, theme, area_x - 0.42, branch_centers[0],
                 area_x - 0.42, branch_centers[-1], theme.c["muted"])


def render_issue_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data)


def render_kpi_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data, root_fill=theme.c["accent"])


def render_decomposition_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data)


def render_workflow_flow(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    steps = data["steps"]
    gap = 0.62
    box_w = (CONTENT_W - gap * (len(steps) - 1)) / len(steps)
    cy = y + 1.15
    for i, st in enumerate(steps):
        x = MARGIN + i * (box_w + gap)
        is_bn = data.get("bottleneck") == i
        add_rect(slide, theme, x, cy, box_w, 1.05,
                 theme.c["accent"] if is_bn else theme.c["white"], rounded=True,
                 line=None if is_bn else theme.c["primary"])
        add_text(slide, theme, x + 0.12, cy, box_w - 0.24, 1.05, st["head"], size=17,
                 bold=True, color=theme.c["white"] if is_bn else theme.c["primary"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        if st.get("note"):
            add_text(slide, theme, x, cy + 1.2, box_w, 0.9, st["note"], size=12.5,
                     color=theme.c["accent"] if is_bn else theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.3)
        if i < len(steps) - 1:
            add_line(slide, theme, x + box_w + 0.06, cy + 0.52, x + box_w + gap - 0.06,
                     cy + 0.52, theme.c["muted"], width=2, arrow=True)
    if data.get("bottleneck") is not None:
        bx = MARGIN + data["bottleneck"] * (box_w + gap) + box_w / 2
        add_text(slide, theme, bx - 1.0, cy + 2.25, 2.0, 0.45, "↑ ここで滞留", size=14,
                 bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)


def render_swimlane(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    lanes = data["lanes"]
    steps = data["steps"]
    label_w = 1.7
    lane_h = min(1.25, (H - y - 0.9) / len(lanes))
    area_x = MARGIN + label_w
    area_w = CONTENT_W - label_w
    col_w = area_w / max(len(steps), 1)
    for i, lane in enumerate(lanes):
        ly = y + 0.1 + i * lane_h
        add_rect(slide, theme, MARGIN, ly, CONTENT_W, lane_h - 0.06,
                 theme.c["light"] if i % 2 == 0 else theme.c["white"])
        add_text(slide, theme, MARGIN + 0.18, ly, label_w - 0.3, lane_h - 0.06, lane,
                 size=14.5, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
    prev = None
    for j, st in enumerate(steps):
        cx = area_x + col_w * j + col_w / 2
        ly = y + 0.1 + st["lane"] * lane_h
        cy = ly + (lane_h - 0.06) / 2
        bw = min(col_w - 0.28, 2.3)
        add_rect(slide, theme, cx - bw / 2, cy - 0.34, bw, 0.68, theme.c["white"],
                 rounded=True, line=theme.c["primary"])
        add_text(slide, theme, cx - bw / 2 + 0.08, cy - 0.34, bw - 0.16, 0.68, st["head"],
                 size=13.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
        if prev:
            add_line(slide, theme, prev[0] + prev[2] / 2, prev[1], cx - bw / 2, cy,
                     theme.c["accent"], width=1.75, arrow=True)
        prev = (cx, cy, bw)


def render_logic_model(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    stages = data["stages"]
    gap = 0.62
    box_w = (CONTENT_W - gap * (len(stages) - 1)) / len(stages)
    cy = y + 1.0
    for i, st in enumerate(stages):
        x = MARGIN + i * (box_w + gap)
        hi = data.get("highlight", len(stages) - 2) == i
        _box(slide, theme, x, cy, box_w, 1.9, st["head"], st.get("body", ""),
             fill=theme.c["accent"] if hi else theme.c["light"],
             head_color=theme.c["white"] if hi else theme.c["primary"],
             body_color=theme.c["white"] if hi else theme.c["muted"],
             align=PP_ALIGN.CENTER)
        if i < len(stages) - 1:
            add_line(slide, theme, x + box_w + 0.06, cy + 0.95, x + box_w + gap - 0.06,
                     cy + 0.95, theme.c["muted"], width=2, arrow=True)
    if data.get("caption"):
        add_text(slide, theme, MARGIN, cy + 2.35, CONTENT_W, 0.5, data["caption"],
                 size=15, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)


def render_causal_loop(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    nodes = data["nodes"]
    cx, cy, rx, ry = W / 2, y + 2.35, 3.1, 1.75
    positions = []
    for i, node in enumerate(nodes):
        ang = math.radians(-90 + i * 360 / len(nodes))
        nx, ny = cx + rx * math.cos(ang), cy + ry * math.sin(ang)
        positions.append((nx, ny))
    for i in range(len(nodes)):
        x1, y1 = positions[i]
        x2, y2 = positions[(i + 1) % len(nodes)]
        # 円弧に沿う矢印の近似として直線矢印（箱の下に描く）
        add_line(slide, theme, x1, y1, x2, y2, theme.c["accent"], width=2.25, arrow=True)
    for i, node in enumerate(nodes):
        nx, ny = positions[i]
        bw, bh = 2.5, 0.85
        fill = theme.c["accent"] if i == 0 else theme.c["white"]
        add_rect(slide, theme, nx - bw / 2, ny - bh / 2, bw, bh, fill, rounded=True,
                 line=None if i == 0 else theme.c["primary"])
        add_text(slide, theme, nx - bw / 2 + 0.12, ny - bh / 2, bw - 0.24, bh, node["head"],
                 size=15.5, bold=True,
                 color=theme.c["white"] if i == 0 else theme.c["primary"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
    if data.get("caption"):
        add_text(slide, theme, MARGIN, H - 1.25, CONTENT_W, 0.45, data["caption"],
                 size=14, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)


def render_venn(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    cy = y + 2.45
    r = 1.95
    for cx, side, fill in ((W / 2 - 1.35, data["left"], "F6C6B8"),
                           (W / 2 + 1.35, data["right"], "B9CFE4")):
        circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r),
                                      Inches(r * 2), Inches(r * 2))
        circ.fill.solid(); circ.fill.fore_color.rgb = rgb(fill)
        circ.line.fill.background(); circ.shadow.inherit = False
        # 半透明にして重なりを見せる
        solid = circ.fill._xPr.find(qn("a:solidFill"))
        srgb = solid.find(qn("a:srgbClr"))
        alpha = srgb.makeelement(qn("a:alpha"), {"val": "62000"})
        srgb.append(alpha)
    add_text(slide, theme, W / 2 - 3.55, cy - 0.75, 2.1, 1.5,
             f"{data['left']['head']}\n{data['left'].get('body','')}", size=15, bold=True,
             color=theme.c["primary"], align=PP_ALIGN.CENTER, line_spacing=1.3)
    add_text(slide, theme, W / 2 + 1.45, cy - 0.75, 2.1, 1.5,
             f"{data['right']['head']}\n{data['right'].get('body','')}", size=15, bold=True,
             color=theme.c["primary"], align=PP_ALIGN.CENTER, line_spacing=1.3)
    add_text(slide, theme, W / 2 - 1.0, cy - 0.55, 2.0, 1.1, data["common"], size=15,
             bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER, line_spacing=1.3)
    if data.get("caption"):
        add_text(slide, theme, MARGIN, cy + r + 0.25, CONTENT_W, 0.45, data["caption"],
                 size=14, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)


def render_funnel(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    stages = data["stages"]
    cx = W / 2 - 1.4
    top_w = 6.4
    row_h = min(0.92, (H - y - 1.0) / len(stages))
    shades = ["D7E3EE", "A9C3DC", "6E97BE", "35648F", "0F2B46"]
    for i, st in enumerate(stages):
        w_top = top_w * (1 - i * 0.16)
        w_bot = top_w * (1 - (i + 1) * 0.16)
        ty = y + 0.15 + i * row_h
        pts = [(cx - w_top / 2, ty), (cx + w_top / 2, ty),
               (cx + w_bot / 2, ty + row_h - 0.07), (cx - w_bot / 2, ty + row_h - 0.07)]
        fill = theme.c["accent"] if i == len(stages) - 1 else rgb(shades[min(i, 4)])
        add_poly(slide, theme, pts, fill)
        add_text(slide, theme, cx - w_top / 2, ty, w_top, row_h - 0.07, st["head"],
                 size=16, bold=True,
                 color=theme.c["white"] if i >= 2 else theme.c["primary"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if st.get("value"):
            add_text(slide, theme, cx + top_w / 2 + 0.35, ty, 2.6, row_h - 0.07,
                     str(st["value"]), size=15, bold=True, color=theme.c["muted"],
                     anchor=MSO_ANCHOR.MIDDLE)


def _side_box(slide, theme, x, y, w, h, head, bullets, head_fill):
    add_rect(slide, theme, x, y, w, h, theme.c["white"], line=theme.c["muted"])
    add_rect(slide, theme, x, y, w, 0.58, head_fill)
    add_text(slide, theme, x + 0.25, y, w - 0.5, 0.58, head, size=16, bold=True,
             color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
    bullet_block(slide, theme, x + 0.28, y + 0.66, w - 0.56, bullets,
                 gap=0.04, head_size=13.5, body_size=11.5,
                 head_h=0.3, body_h=0.34)


def render_three_c(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    box_w = 4.6
    _side_box(slide, theme, W / 2 - box_w / 2, y + 0.0, box_w, 1.95,
              data["customer"].get("head", "顧客"), data["customer"]["bullets"],
              theme.c["primary"])
    add_rect(slide, theme, W / 2 - 2.3, y + 2.02, 4.6, 0.7, theme.c["accent"], rounded=True)
    add_text(slide, theme, W / 2 - 2.3, y + 2.02, 4.6, 0.7,
             f"勝ち筋\n{data['win']}", size=16, bold=True, color=theme.c["white"],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
    _side_box(slide, theme, MARGIN, y + 2.86, 5.6, 1.9,
              data["competitor"].get("head", "競合"), data["competitor"]["bullets"],
              rgb("35648F"))
    _side_box(slide, theme, W - MARGIN - 5.6, y + 2.86, 5.6, 1.9,
              data["company"].get("head", "自社"), data["company"]["bullets"],
              theme.c["primary"])
    add_line(slide, theme, W / 2 - 1.2, y + 1.95, MARGIN + 2.8, y + 2.86, theme.c["muted"])
    add_line(slide, theme, W / 2 + 1.2, y + 1.95, W - MARGIN - 2.8, y + 2.86, theme.c["muted"])


def render_seven_s(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]  # 戦略・組織構造・仕組み・スキル・人材・スタイル の順
    cx, cy, r = W / 2, y + 2.5, 1.95
    positions = []
    for i in range(6):
        ang = math.radians(-90 + i * 60)
        positions.append((cx + r * 1.45 * math.cos(ang), cy + r * math.sin(ang)))
    for i in range(6):
        for j in range(i + 1, 6):
            add_line(slide, theme, positions[i][0], positions[i][1],
                     positions[j][0], positions[j][1], theme.c["light"], width=1)
    # 中央
    circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.95), Inches(cy - 0.95),
                                  Inches(1.9), Inches(1.9))
    circ.fill.solid(); circ.fill.fore_color.rgb = theme.c["white"]
    circ.line.color.rgb = theme.c["primary"]; circ.line.width = Pt(1.5)
    circ.shadow.inherit = False
    add_text(slide, theme, cx - 0.85, cy - 0.5, 1.7, 1.0,
             data.get("center", "共通の\n価値観"), size=15, bold=True,
             color=theme.c["primary"], align=PP_ALIGN.CENTER, line_spacing=1.25)
    for i, item in enumerate(items):
        nx, ny = positions[i]
        d = 1.45
        done = item.get("status") in ("見直し済み", "済", "done")
        partial = item.get("status") in ("一部", "partial")
        circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(nx - d / 2), Inches(ny - d / 2),
                                      Inches(d), Inches(d))
        circ.shadow.inherit = False
        if done:
            circ.fill.solid(); circ.fill.fore_color.rgb = theme.c["primary"]
            circ.line.fill.background()
            tcol = theme.c["white"]
        else:
            circ.fill.solid(); circ.fill.fore_color.rgb = theme.c["white"]
            circ.line.color.rgb = rgb("35648F") if partial else theme.c["accent"]
            circ.line.width = Pt(2)
            tcol = rgb("35648F") if partial else theme.c["accent"]
        add_text(slide, theme, nx - d / 2, ny - 0.3, d, 0.6, item["head"], size=14.5,
                 bold=True, color=tcol, align=PP_ALIGN.CENTER, line_spacing=1.1)
        if item.get("status"):
            add_text(slide, theme, nx - 0.9, min(ny + d / 2 + 0.04, H - 1.18), 1.8, 0.35, item["status"],
                     size=11.5, bold=True, color=tcol, align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN, y + 0.25, 2.2, 0.7, "ハード\n（変えやすい）", size=12.5,
             bold=True, color=theme.c["muted"], line_spacing=1.25)
    add_text(slide, theme, MARGIN, H - 1.35, 2.2, 0.7, "ソフト\n（変えにくい）", size=12.5,
             bold=True, color=theme.c["accent"], line_spacing=1.25)


def render_value_chain(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    support = data.get("support", [])
    primary = data["primary"]
    area_w = CONTENT_W - 1.1
    sy = y + 0.15
    for s in support:
        add_rect(slide, theme, MARGIN, sy, area_w, 0.4, theme.c["light"])
        add_text(slide, theme, MARGIN + 0.25, sy, area_w - 0.5, 0.4, s, size=13,
                 bold=True, color=theme.c["muted"], anchor=MSO_ANCHOR.MIDDLE)
        sy += 0.47
    # 利益の矢羽根
    add_poly(slide, theme, [(MARGIN + area_w, y + 0.15),
                            (MARGIN + area_w + 0.85, sy + 0.45),
                            (MARGIN + area_w, sy + 1.3)], theme.c["light"])
    add_text(slide, theme, MARGIN + area_w + 0.05, sy + 0.28, 0.8, 0.4, "利益", size=13,
             bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    gap = 0.14
    label_w = 1.45
    box_w = (area_w - label_w - gap * (len(primary) - 1)) / len(primary)
    py = sy + 0.18
    for i, p in enumerate(primary):
        x = MARGIN + label_w + i * (box_w + gap)
        hi = data.get("highlight") == i
        dark = p.get("dark")
        fill = theme.c["primary"] if dark else theme.c["white"]
        add_rect(slide, theme, x, py, box_w, 1.12, fill,
                 line=theme.c["accent"] if hi else (None if dark else theme.c["muted"]))
        add_text(slide, theme, x + 0.1, py, box_w - 0.2, 1.12, p["head"], size=15,
                 bold=True,
                 color=theme.c["white"] if dark else
                 (theme.c["accent"] if hi else theme.c["primary"]),
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if p.get("cost_pct") is not None:
            add_text(slide, theme, x, py + 1.3, box_w, 0.48, f"{p['cost_pct']}%",
                     size=19, bold=True, align=PP_ALIGN.CENTER)
        if p.get("strength") is not None:
            add_harvey(slide, theme, x + box_w / 2, py + 2.12, 0.42, p["strength"],
                       color=theme.c["accent"] if hi else theme.c["primary"])
    add_text(slide, theme, MARGIN, py + 1.08, 2.2, 0.32, "費用の割合", size=11,
             color=theme.c["muted"])
    add_text(slide, theme, MARGIN, py + 1.82, 2.6, 0.32, "競合と比べた強さ", size=11,
             color=theme.c["muted"])


def render_profile_card(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    if data.get("quote"):
        add_text(slide, theme, MARGIN, y + 0.05, CONTENT_W, 0.75, f"「{data['quote']}」",
                 size=22, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
        y += 0.95
    left_w = 4.2
    _box(slide, theme, MARGIN, y + 0.1, left_w, H - y - 1.0, data["left"]["head"],
         data["left"].get("body", ""), head_size=19, body_size=14.5)
    rx = MARGIN + left_w + 0.45
    rw = CONTENT_W - left_w - 0.45
    rows = data["right"]
    row_h = min(1.55, (H - y - 1.0) / len(rows))
    for i, r in enumerate(rows):
        _box(slide, theme, rx, y + 0.1 + i * row_h, rw, row_h - 0.18, r["head"],
             r.get("body", ""), head_size=16, body_size=13.5)


def render_customer_journey(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    steps = data["steps"]
    chart_x, chart_w = MARGIN + 0.4, CONTENT_W - 0.8
    mid_y = y + 2.15
    amp = 1.25
    add_line(slide, theme, chart_x, mid_y, chart_x + chart_w, mid_y, theme.c["light"],
             width=1.5)
    col_w = chart_w / len(steps)
    points = []
    for i, st in enumerate(steps):
        cx = chart_x + col_w * i + col_w / 2
        cy = mid_y - st.get("emotion", 0) / 2 * amp
        points.append((cx, cy))
    for i in range(len(points) - 1):
        add_line(slide, theme, points[i][0], points[i][1], points[i + 1][0],
                 points[i + 1][1], theme.c["accent"], width=2.5)
    for i, st in enumerate(steps):
        cx, cy = points[i]
        add_circle(slide, theme, cx, cy, 0.22, theme.c["accent"])
        add_text(slide, theme, cx - col_w / 2 + 0.08, y + 0.15, col_w - 0.16, 0.75,
                 st["head"], size=13.5, bold=True, color=theme.c["primary"],
                 align=PP_ALIGN.CENTER, line_spacing=1.2)
        if st.get("action"):
            add_rect(slide, theme, cx - col_w / 2 + 0.1, mid_y + amp + 0.45,
                     col_w - 0.2, 1.05, theme.c["light"], rounded=True)
            add_text(slide, theme, cx - col_w / 2 + 0.22, mid_y + amp + 0.55,
                     col_w - 0.44, 0.9, st["action"], size=12,
                     color=theme.c["muted"], align=PP_ALIGN.CENTER, line_spacing=1.25)
    add_text(slide, theme, MARGIN, mid_y - amp - 0.15, 1.4, 0.35, "気持ち ↑", size=11.5,
             bold=True, color=theme.c["muted"])


def render_as_is_to_be(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    col_w = (CONTENT_W - 0.9) / 2
    panel_h = H - y - (1.7 if data.get("actions") else 0.95)
    _side_box(slide, theme, MARGIN, y + 0.1, col_w, panel_h,
              data["left"].get("head", "現状"), data["left"]["bullets"], theme.c["muted"])
    _side_box(slide, theme, MARGIN + col_w + 0.9, y + 0.1, col_w, panel_h,
              data["right"].get("head", "あるべき姿"), data["right"]["bullets"],
              theme.c["accent"])
    add_line(slide, theme, MARGIN + col_w + 0.12, y + panel_h / 2,
             MARGIN + col_w + 0.78, y + panel_h / 2, theme.c["accent"], width=3, arrow=True)
    if data.get("actions"):
        ay = y + panel_h + 0.35
        acts = data["actions"]
        aw = (CONTENT_W - 0.3 * (len(acts) - 1)) / len(acts)
        for i, a in enumerate(acts):
            add_rect(slide, theme, MARGIN + i * (aw + 0.3), ay, aw, 0.68,
                     theme.c["primary"], rounded=True)
            add_text(slide, theme, MARGIN + i * (aw + 0.3) + 0.15, ay, aw - 0.3, 0.68, a,
                     size=14.5, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)


def render_survey_voices(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    cats, vals = data["categories"], data["values"]
    chart_w = CONTENT_W * 0.52
    max_v = max(vals) if vals else 1
    row_h = min(0.95, (H - y - 1.3) / len(cats))
    for i, (c, v) in enumerate(zip(cats, vals)):
        cy = y + 0.35 + i * row_h
        add_text(slide, theme, MARGIN, cy, 2.2, 0.5, c, size=14.5, bold=True,
                 anchor=MSO_ANCHOR.MIDDLE)
        bw = (chart_w - 2.4) * v / max_v
        add_rect(slide, theme, MARGIN + 2.35, cy + 0.06, bw, 0.52,
                 theme.c["accent"] if i == 0 else rgb("A9C3DC"))
        add_text(slide, theme, MARGIN + 2.45 + bw, cy, 1.4, 0.64, str(v), size=15,
                 bold=True, color=theme.c["primary"], anchor=MSO_ANCHOR.MIDDLE)
    if data.get("n"):
        add_text(slide, theme, MARGIN, y + 0.35 + len(cats) * row_h + 0.15, chart_w, 0.4,
                 f"回答数 {data['n']}", size=12, color=theme.c["muted"])
    vx = MARGIN + chart_w + 0.55
    vw = CONTENT_W - chart_w - 0.55
    voices = data.get("voices", [])
    vh = min(1.5, (H - y - 1.0) / max(len(voices), 1))
    for i, v in enumerate(voices):
        vy = y + 0.3 + i * vh
        add_rect(slide, theme, vx, vy, vw, vh - 0.22, theme.c["light"], rounded=True)
        add_text(slide, theme, vx + 0.28, vy + 0.12, vw - 0.56, vh - 0.42, f"「{v}」",
                 size=14, color=theme.c["text"], line_spacing=1.35)


def render_argument_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    headers, rows = data["headers"], data["rows"]
    n_rows, n_cols = len(rows) + 1, len(headers)
    table_h = min(0.72 * n_rows, H - y - 1.05)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN), Inches(y + 0.12),
                                   Inches(CONTENT_W), Inches(table_h))
    table = shape.table
    # 最後の列（意味合い）を広く
    last_w = CONTENT_W * 0.34
    rest = (CONTENT_W - last_w) / max(n_cols - 1, 1)
    for i in range(n_cols):
        table.columns[i].width = Inches(last_w if i == n_cols - 1 else rest)
    for j, htxt in enumerate(headers):
        _style_cell(table.cell(0, j), theme, htxt, 14, True, theme.c["white"],
                    theme.c["accent"] if j == n_cols - 1 else theme.c["primary"])
    for i, row in enumerate(rows):
        is_base = data.get("baseline_row") == i
        for j, val in enumerate(row):
            fill = rgb("E3E7EB") if is_base else (
                rgb("EAF4F5") if j == n_cols - 1 else theme.c["white"])
            _style_cell(table.cell(i + 1, j), theme, val, 13.5, j == 0 or j == n_cols - 1,
                        theme.c["muted"] if is_base else theme.c["text"], fill)


def render_hypothesis_validation(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    col_w = (CONTENT_W - 0.75) / 2
    add_rect(slide, theme, MARGIN, y + 0.08, col_w, 0.6, theme.c["light"], rounded=True)
    add_text(slide, theme, MARGIN + 0.25, y + 0.08, col_w - 0.5, 0.6, "仮説（調べる前）",
             size=15.5, bold=True, color=theme.c["muted"], anchor=MSO_ANCHOR.MIDDLE)
    add_rect(slide, theme, MARGIN + col_w + 0.75, y + 0.08, col_w, 0.6,
             theme.c["primary"], rounded=True)
    add_text(slide, theme, MARGIN + col_w + 1.0, y + 0.08, col_w - 0.5, 0.6,
             "分かったこと（調べた後）", size=15.5, bold=True, color=theme.c["white"],
             anchor=MSO_ANCHOR.MIDDLE)
    row_h = min(1.05, (H - y - 1.75) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.85 + i * row_h
        add_rect(slide, theme, MARGIN, cy, col_w, row_h - 0.16, theme.c["white"],
                 rounded=True, line=theme.c["light"])
        add_text(slide, theme, MARGIN + 0.25, cy + 0.08, col_w - 0.5, row_h - 0.3,
                 r["hypothesis"], size=14, color=theme.c["muted"], line_spacing=1.3)
        add_rect(slide, theme, MARGIN + col_w + 0.75, cy, col_w, row_h - 0.16,
                 rgb("EAF4F5"), rounded=True)
        add_text(slide, theme, MARGIN + col_w + 1.0, cy + 0.08, col_w - 0.5, row_h - 0.3,
                 r["finding"], size=14, bold=True, color=theme.c["primary"], line_spacing=1.3)
        add_circle(slide, theme, MARGIN + col_w + 0.375, cy + (row_h - 0.16) / 2, 0.34,
                   theme.c["accent"])


def render_evaluation_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    options = data["options"]
    criteria = data["criteria"]
    label_w = 3.4
    col_w = (CONTENT_W - label_w) / len(options)
    rec = data.get("recommended")
    if rec is not None:
        add_rect(slide, theme, MARGIN + label_w + rec * col_w, y + 0.02, col_w,
                 H - y - 1.15, rgb("EAF4F5"))
        add_rect(slide, theme, MARGIN + label_w + rec * col_w + col_w / 2 - 0.42,
                 y + 0.02, 0.84, 0.36, theme.c["primary"])
        add_text(slide, theme, MARGIN + label_w + rec * col_w + col_w / 2 - 0.42,
                 y + 0.02, 0.84, 0.36, "推奨", size=12, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    hy = y + 0.48
    for j, opt in enumerate(options):
        add_text(slide, theme, MARGIN + label_w + j * col_w, hy, col_w, 0.5, opt,
                 size=17, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
    add_rect(slide, theme, MARGIN, hy + 0.58, CONTENT_W, 0.028, theme.c["primary"])
    rows = list(criteria)
    if data.get("price_row"):
        rows = rows + [{"head": data["price_row"].get("head", "価格"),
                        "texts": data["price_row"]["values"]}]
    row_h = min(0.78, (H - hy - 1.75) / max(len(rows), 1))
    for i, crit in enumerate(rows):
        cy = hy + 0.72 + i * row_h
        if i:
            add_rect(slide, theme, MARGIN, cy - 0.05, CONTENT_W, 0.013, theme.c["light"])
        add_text(slide, theme, MARGIN + 0.1, cy, label_w - 0.2, row_h - 0.1, crit["head"],
                 size=15, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        for j in range(len(options)):
            cx = MARGIN + label_w + j * col_w + col_w / 2
            if crit.get("texts"):
                add_text(slide, theme, cx - col_w / 2, cy, col_w, row_h - 0.1,
                         str(crit["texts"][j]), size=15.5, bold=True,
                         color=theme.c["primary"], align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE)
            else:
                add_harvey(slide, theme, cx, cy + (row_h - 0.1) / 2, 0.44,
                           crit["scores"][j])
    ly = hy + 0.72 + len(rows) * row_h + 0.18
    add_text(slide, theme, W / 2 - 2.6, ly, 0.7, 0.4, "低い", size=11.5,
             color=theme.c["muted"], align=PP_ALIGN.RIGHT)
    for s in range(5):
        add_harvey(slide, theme, W / 2 - 1.55 + s * 0.62, ly + 0.2, 0.34, s)
    add_text(slide, theme, W / 2 + 1.55, ly, 0.7, 0.4, "高い", size=11.5,
             color=theme.c["muted"])


def render_heatmap(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows, cols, vals = data["row_labels"], data["col_labels"], data["values"]
    label_w = 2.6
    cell_w = (CONTENT_W - label_w) / len(cols)
    cell_h = min(0.85, (H - y - 1.45) / len(rows))
    flat = [v for row in vals for v in row]
    lo, hi = min(flat), max(flat)
    for j, c in enumerate(cols):
        add_text(slide, theme, MARGIN + label_w + j * cell_w, y + 0.12, cell_w, 0.45, c,
                 size=13.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    for i, r in enumerate(rows):
        cy = y + 0.65 + i * cell_h
        add_text(slide, theme, MARGIN, cy, label_w - 0.2, cell_h - 0.08, r, size=14,
                 bold=True, anchor=MSO_ANCHOR.MIDDLE)
        for j, v in enumerate(vals[i]):
            t = (v - lo) / (hi - lo) if hi > lo else 0.5
            # 薄い青灰 → 濃いアクセント
            base = (234, 244, 245)
            top = (15, 43, 70)
            col = tuple(int(base[k] + (top[k] - base[k]) * t) for k in range(3))
            add_rect(slide, theme, MARGIN + label_w + j * cell_w + 0.03, cy,
                     cell_w - 0.06, cell_h - 0.08,
                     RGBColor(*col), rounded=True)
            add_text(slide, theme, MARGIN + label_w + j * cell_w, cy, cell_w,
                     cell_h - 0.08, str(v), size=13.5, bold=True,
                     color=theme.c["white"] if t > 0.55 else theme.c["primary"],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def _plot_area(slide, theme, data, y):
    """プロット領域を描いて (x, y, w, h) を返す。軸ラベル付き。"""
    px, py = MARGIN + 0.95, y + 0.35
    pw, ph = CONTENT_W - 2.1, H - y - 1.75
    add_rect(slide, theme, px, py, pw, ph, theme.c["white"], line=theme.c["muted"])
    if data.get("y_label"):
        add_text(slide, theme, MARGIN - 0.1, py - 0.05, 1.0, 0.75, data["y_label"],
                 size=12, bold=True, color=theme.c["muted"], line_spacing=1.2)
    if data.get("x_label"):
        add_text(slide, theme, px, py + ph + 0.12, pw, 0.4, data["x_label"], size=12.5,
                 bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    return px, py, pw, ph


def render_matrix_plot(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    px, py, pw, ph = _plot_area(slide, theme, data, y)
    # 右上（すぐやる）を薄く塗る
    add_rect(slide, theme, px + pw / 2, py, pw / 2, ph / 2, rgb("EAF4F5"))
    add_line(slide, theme, px + pw / 2, py, px + pw / 2, py + ph, theme.c["muted"])
    add_line(slide, theme, px, py + ph / 2, px + pw, py + ph / 2, theme.c["muted"])
    labels = data.get("quadrant_labels", [])
    spots = [(px + 0.2, py + 0.12, PP_ALIGN.LEFT), (px + pw - 2.2, py + 0.12, PP_ALIGN.RIGHT),
             (px + 0.2, py + ph - 0.5, PP_ALIGN.LEFT),
             (px + pw - 2.2, py + ph - 0.5, PP_ALIGN.RIGHT)]
    for lab, (lx, ly, al) in zip(labels, spots):
        add_text(slide, theme, lx, ly, 2.0, 0.4, lab, size=13.5, bold=True,
                 color=theme.c["muted"], align=al)
    for i, item in enumerate(data["items"]):
        cx = px + item["x"] * pw
        cy = py + (1 - item["y"]) * ph
        hi = item["x"] >= 0.5 and item["y"] >= 0.5
        add_circle(slide, theme, cx, cy, 0.42,
                   theme.c["primary"] if hi else theme.c["white"])
        if not hi:
            ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.21),
                                          Inches(cy - 0.21), Inches(0.42), Inches(0.42))
            ring.fill.background(); ring.line.color.rgb = theme.c["muted"]
            ring.shadow.inherit = False
        add_text(slide, theme, cx - 0.21, cy - 0.19, 0.42, 0.38, str(i + 1), size=12.5,
                 bold=True, color=theme.c["white"] if hi else theme.c["muted"],
                 align=PP_ALIGN.CENTER)
        add_text(slide, theme, cx + 0.28, cy - 0.2, 2.6, 0.4, item["label"], size=12.5,
                 bold=hi, color=theme.c["primary"] if hi else theme.c["muted"])


def _bubble(slide, theme, data, quadrant_lines=False, quadrant_names=None):
    y = header(slide, theme, data)
    px, py, pw, ph = _plot_area(slide, theme, data, y)
    points = data["points"]
    xs = [p["x"] for p in points]
    ys = [p["y"] for p in points]
    x_lo, x_hi = data.get("x_range", [min(xs), max(xs)])
    y_lo, y_hi = data.get("y_range", [min(ys), max(ys)])
    if x_hi == x_lo:
        x_hi = x_lo + 1
    if y_hi == y_lo:
        y_hi = y_lo + 1
    if quadrant_lines:
        add_line(slide, theme, px + pw / 2, py, px + pw / 2, py + ph, theme.c["light"],
                 width=1.5)
        add_line(slide, theme, px, py + ph / 2, px + pw, py + ph / 2, theme.c["light"],
                 width=1.5)
    if quadrant_names:
        spots = [(px + 0.18, py + 0.1), (px + pw / 2 + 0.18, py + 0.1),
                 (px + pw / 2 - 1.85, py + ph - 0.48), (px + pw - 1.7, py + ph - 0.48)]
        for name, (lx, ly) in zip(quadrant_names, spots):
            add_text(slide, theme, lx, ly, 1.55, 0.4, name, size=12.5, bold=True,
                     color=theme.c["muted"])
    max_size = max(p.get("size", 1) for p in points)
    for p in points:
        cx = px + (p["x"] - x_lo) / (x_hi - x_lo) * pw
        cy = py + (1 - (p["y"] - y_lo) / (y_hi - y_lo)) * ph
        d = 0.35 + 0.85 * math.sqrt(p.get("size", 1) / max_size)
        hi = p.get("highlight")
        add_circle(slide, theme, cx, cy, d,
                   theme.c["accent"] if hi else theme.c["primary"])
        if p.get("size_label"):
            add_text(slide, theme, cx - d / 2, cy - 0.18, d, 0.36, str(p["size_label"]),
                     size=10.5, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
        add_text(slide, theme, min(max(cx - 1.1, px + 0.05), px + pw - 2.25),
                 max(cy - d / 2 - 0.42, py + 0.05), 2.2, 0.4, p["label"],
                 size=12.5, bold=True,
                 color=theme.c["accent"] if hi else theme.c["primary"],
                 align=PP_ALIGN.CENTER)


def render_bubble_chart(slide, theme, data, deck, page):
    _bubble(slide, theme, data)


def render_bcg_matrix(slide, theme, data, deck, page):
    data = dict(data)
    data.setdefault("x_label", "高い ← 相対シェア → 低い")
    data.setdefault("y_label", "市場成長率")
    _bubble(slide, theme, data, quadrant_lines=True,
            quadrant_names=["花形", "問題児", "金のなる木", "負け犬"])


def render_nine_box(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    px, py = MARGIN + 1.15, y + 0.3
    pw, ph = CONTENT_W - 3.6, H - y - 1.7
    cell_w, cell_h = pw / 3, ph / 3
    fills = [[rgb("D7E3EE"), rgb("D7E3EE"), rgb("EEF3F6")],
             [rgb("D7E3EE"), rgb("EEF3F6"), rgb("FBE9DE")],
             [rgb("EEF3F6"), rgb("FBE9DE"), rgb("FBE9DE")]]
    for r in range(3):
        for c in range(3):
            add_rect(slide, theme, px + c * cell_w, py + r * cell_h, cell_w - 0.04,
                     cell_h - 0.04, fills[r][c])
    for i, lab in enumerate(["高い", "中", "低い"]):
        add_text(slide, theme, px - 0.75, py + i * cell_h + cell_h / 2 - 0.2, 0.65, 0.4,
                 lab, size=12.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.RIGHT)
    for i, lab in enumerate(["強い", "中", "弱い"]):
        add_text(slide, theme, px + i * cell_w, py + ph + 0.1, cell_w, 0.4, lab,
                 size=12.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN - 0.1, py - 0.05, 1.15, 0.75, data.get("y_label", ""),
             size=12, bold=True, color=theme.c["muted"], line_spacing=1.2)
    add_text(slide, theme, px, py + ph + 0.48, pw, 0.4, data.get("x_label", ""),
             size=12.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    points = data["points"]
    max_size = max(p.get("size", 1) for p in points)
    for p in points:
        cx = px + (p["col"] + 0.5) * cell_w + p.get("dx", 0) * cell_w
        cy = py + (p["row"] + 0.42) * cell_h
        d = 0.32 + 0.62 * math.sqrt(p.get("size", 1) / max_size)
        hi = p.get("highlight")
        add_circle(slide, theme, cx, cy, d,
                   theme.c["accent"] if hi else theme.c["primary"])
        add_text(slide, theme, cx - 1.1, cy + d / 2 + 0.03, 2.2, 0.38, p["label"],
                 size=12, bold=True,
                 color=theme.c["accent"] if hi else theme.c["primary"],
                 align=PP_ALIGN.CENTER)
    lx = px + pw + 0.45
    for i, (lab, fill) in enumerate([("投資して伸ばす", rgb("D7E3EE")),
                                     ("選んで投資する", rgb("EEF3F6")),
                                     ("回収・撤退", rgb("FBE9DE"))]):
        add_rect(slide, theme, lx, py + 0.15 + i * 0.62, 0.34, 0.34, fill,
                 line=theme.c["muted"])
        add_text(slide, theme, lx + 0.48, py + 0.12 + i * 0.62, 1.75, 0.4, lab, size=12.5,
                 bold=True, color=theme.c["muted"])


def render_marimekko(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    cols = data["columns"]
    total = sum(c["total"] for c in cols)
    area_x, area_w = MARGIN + 0.55, CONTENT_W - 1.1
    top, height = y + 0.85, H - y - 2.15
    palette = [theme.c["accent"], theme.c["primary"], rgb("35648F"), rgb("C9D6E4")]
    cx = area_x
    for c in cols:
        cw = area_w * c["total"] / total
        add_text(slide, theme, cx, top - 0.78, cw, 0.72,
                 f"{c['head']}\n{c.get('total_label','')}", size=13.5, bold=True,
                 color=theme.c["primary"], align=PP_ALIGN.CENTER, line_spacing=1.2)
        sy = top + height
        for i, seg in enumerate(c["segments"]):
            sh = height * seg["pct"] / 100
            sy -= sh
            fill = palette[i % len(palette)]
            add_rect(slide, theme, cx + 0.03, sy, cw - 0.06, sh - 0.03, fill)
            if sh > 0.2:
                add_text(slide, theme, cx + 0.12, sy, cw - 0.24, sh - 0.03,
                         f"{seg['label']} {seg['pct']}%", size=12.5, bold=True,
                         color=theme.c["white"] if i < 3 else theme.c["primary"],
                         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        cx += cw
    add_text(slide, theme, area_x, top + height + 0.14, area_w, 0.4,
             "← 幅 = 市場の大きさ　　高さ = 各社のシェア", size=11.5,
             color=theme.c["muted"])


def _native_chart(slide, theme, data, chart_type, y, legend=False):
    chart_data = CategoryChartData()
    chart_data.categories = data["categories"]
    for s in data["series"]:
        chart_data.add_series(s["name"], s["values"])
    chart_w = CONTENT_W - 4.35 if data.get("status") == "ghost" else CONTENT_W - 0.6
    shape = slide.shapes.add_chart(chart_type, Inches(MARGIN), Inches(y + 0.1),
                                   Inches(chart_w), Inches(H - y - 1.25),
                                   chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(12)
        chart.legend.font.name = theme.font
    palette = [theme.c["accent"], theme.c["primary"], rgb("35648F"),
               rgb("A9C3DC"), theme.c["accent2"]]
    for i, series in enumerate(chart.series):
        try:
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = palette[i % len(palette)]
        except Exception:
            pass
        try:
            series.smooth = False
        except Exception:
            pass
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
    chart.value_axis.has_major_gridlines = False
    return chart


def render_line_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    chart = _native_chart(slide, theme, data, XL_CHART_TYPE.LINE_MARKERS, y)
    # 主役1本を太く濃く、他は灰（核心6）
    hi = data.get("highlight", 0)
    for i, series in enumerate(chart.series):
        line = series.format.line
        line.color.rgb = theme.c["accent"] if i == hi else rgb("B9C4CE")
        line.width = Pt(3.25 if i == hi else 1.5)


def render_stacked_bar(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    ctype = (XL_CHART_TYPE.COLUMN_STACKED_100 if data.get("percent")
             else XL_CHART_TYPE.COLUMN_STACKED)
    _native_chart(slide, theme, data, ctype, y, legend=True)
    if data.get("totals"):
        cats = data["categories"]
        col_w = (CONTENT_W - 0.6) / len(cats)
        for i, t in enumerate(data["totals"]):
            add_text(slide, theme, MARGIN + 0.55 + i * col_w, y + 0.02, col_w, 0.35,
                     str(t), size=12.5, bold=True, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER)


def render_pie_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    chart_data = CategoryChartData()
    chart_data.categories = [i["label"] for i in items]
    chart_data.add_series("割合", [i["value"] for i in items])
    shape = slide.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(2.6), Inches(y + 0.05),
                                   Inches(6.2), Inches(H - y - 1.15), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.RIGHT
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(13)
    chart.legend.font.name = theme.font
    palette = [theme.c["accent"], theme.c["primary"], rgb("35648F"),
               rgb("A9C3DC"), rgb("D7E3EE")]
    for i, point in enumerate(chart.series[0].points):
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = palette[i % len(palette)]


def render_scatter(slide, theme, data, deck, page):
    from pptx.chart.data import XyChartData
    y = header(slide, theme, data)
    chart_data = XyChartData()
    series = chart_data.add_series("点")
    for p in data["points"]:
        series.add_data_point(p["x"], p["y"])
    shape = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(MARGIN),
                                   Inches(y + 0.1), Inches(CONTENT_W - 0.6),
                                   Inches(H - y - 1.25), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = False
    for axis, lab in ((chart.category_axis, data.get("x_label", "")),
                      (chart.value_axis, data.get("y_label", ""))):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
        if lab:
            axis.has_title = True
            axis.axis_title.text_frame.text = lab
            for p in axis.axis_title.text_frame.paragraphs:
                for r in p.runs:
                    _set_run(r, theme, 12, True, theme.c["muted"])
    chart.value_axis.has_major_gridlines = False
    ser = chart.series[0]
    ser.marker.style = 8
    ser.marker.size = 11
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = theme.c["primary"]
    ser.format.line.fill.background()


def render_waterfall(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    start, deltas = data["start"], data["deltas"]
    end_value = start["value"] + sum(d["value"] for d in deltas)
    bars = [(start["label"], 0, start["value"], theme.c["primary"], start["value"])]
    running = start["value"]
    for d in deltas:
        lo = min(running, running + d["value"])
        bars.append((d["label"], lo, abs(d["value"]),
                     rgb("35648F") if d["value"] >= 0 else theme.c["accent"],
                     d["value"]))
        running += d["value"]
    bars.append((data["end_label"], 0, end_value, theme.c["primary"], end_value))
    max_v = max(b[1] + b[2] for b in bars) * 1.18
    chart_x, chart_w = MARGIN + 0.3, CONTENT_W - 0.6
    base_y, chart_h = H - 1.55, H - y - 2.5
    col_w = chart_w / len(bars)
    bar_w = col_w * 0.58
    prev_top = None
    for i, (label, lo, height, fill, val) in enumerate(bars):
        cx = chart_x + col_w * i + col_w / 2
        top = base_y - (lo + height) / max_v * chart_h
        bh = height / max_v * chart_h
        add_rect(slide, theme, cx - bar_w / 2, top, bar_w, bh, fill)
        label_val = f"{val:+g}" if 0 < i < len(bars) - 1 else f"{val:g}"
        add_text(slide, theme, cx - col_w / 2, top - 0.45, col_w, 0.4, label_val,
                 size=15, bold=True,
                 color=theme.c["accent"] if (0 < i < len(bars) - 1 and val < 0)
                 else theme.c["primary"], align=PP_ALIGN.CENTER)
        add_text(slide, theme, cx - col_w / 2, base_y + 0.12, col_w, 0.4, label,
                 size=13, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
        if prev_top is not None:
            add_line(slide, theme, cx - col_w + bar_w / 2, prev_top, cx - bar_w / 2,
                     prev_top, theme.c["muted"], width=1, dash="dash")
        prev_top = base_y - (lo + height if i == 0 or val >= 0 else lo) / max_v * chart_h \
            if i < len(bars) - 1 else None
        # 次の棒へつなぐ高さ = 現在の累計
        if i == 0:
            prev_top = base_y - start["value"] / max_v * chart_h
        elif i < len(bars) - 1:
            cum = start["value"] + sum(d["value"] for d in deltas[:i])
            prev_top = base_y - cum / max_v * chart_h
    add_line(slide, theme, chart_x, base_y, chart_x + chart_w, base_y, theme.c["muted"],
             width=1.5)


def render_pareto(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    total = sum(i["value"] for i in items)
    max_v = max(i["value"] for i in items) * 1.15
    chart_x, chart_w = MARGIN + 0.5, CONTENT_W - 1.4
    base_y, chart_h = H - 1.55, H - y - 2.6
    col_w = chart_w / len(items)
    bar_w = col_w * 0.55
    cum, points = 0, []
    for i, item in enumerate(items):
        cx = chart_x + col_w * i + col_w / 2
        bh = item["value"] / max_v * chart_h
        add_rect(slide, theme, cx - bar_w / 2, base_y - bh, bar_w, bh,
                 theme.c["accent"] if i < 2 else rgb("C9D6E4"))
        add_text(slide, theme, cx - col_w / 2, base_y - bh - 0.42, col_w, 0.38,
                 str(item["value"]), size=13.5, bold=True, color=theme.c["primary"],
                 align=PP_ALIGN.CENTER)
        add_text(slide, theme, cx - col_w / 2, base_y + 0.12, col_w, 0.55, item["label"],
                 size=12.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                 line_spacing=1.15)
        cum += item["value"]
        points.append((cx, base_y - cum / total * chart_h, cum / total))
    for i in range(len(points) - 1):
        add_line(slide, theme, points[i][0], points[i][1], points[i + 1][0],
                 points[i + 1][1], theme.c["primary"], width=2.25)
    for cx, cy, ratio in points:
        add_circle(slide, theme, cx, cy, 0.16, theme.c["primary"])
    add_text(slide, theme, points[1][0] - 0.6, points[1][1] - 0.55, 2.2, 0.4,
             f"上位2項目で{points[1][2]:.0%}", size=13, bold=True,
             color=theme.c["primary"])
    add_line(slide, theme, chart_x, base_y, chart_x + chart_w, base_y, theme.c["muted"],
             width=1.5)


def render_slope_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    lx, rx = 4.6, W - 4.6
    top, bottom = y + 0.95, H - 1.45
    vals = [i["left"] for i in items] + [i["right"] for i in items]
    lo, hi = min(vals), max(vals)
    span = (hi - lo) or 1
    lo -= span * 0.12
    hi += span * 0.12

    def yy(v):
        return bottom - (v - lo) / (hi - lo) * (bottom - top)
    add_text(slide, theme, lx - 1.0, y + 0.25, 2.0, 0.45, data["left_label"], size=16,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, rx - 1.0, y + 0.25, 2.0, 0.45, data["right_label"], size=16,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
    add_line(slide, theme, lx, top - 0.15, lx, bottom + 0.15, theme.c["light"], width=2)
    add_line(slide, theme, rx, top - 0.15, rx, bottom + 0.15, theme.c["light"], width=2)
    for item in items:
        hi_item = item.get("highlight")
        color = theme.c["accent"] if hi_item else rgb("A9B7C2")
        add_line(slide, theme, lx, yy(item["left"]), rx, yy(item["right"]), color,
                 width=3 if hi_item else 1.75)
        add_circle(slide, theme, lx, yy(item["left"]), 0.17, color)
        add_circle(slide, theme, rx, yy(item["right"]), 0.17, color)
        add_text(slide, theme, lx - 2.9, yy(item["left"]) - 0.22, 2.65, 0.44,
                 f"{item['label']} {item['left']}", size=14, bold=True,
                 color=theme.c["accent"] if hi_item else theme.c["primary"],
                 align=PP_ALIGN.RIGHT)
        add_text(slide, theme, rx + 0.25, yy(item["right"]) - 0.22, 2.65, 0.44,
                 f"{item['right']} {item['label']}", size=14, bold=True,
                 color=theme.c["accent"] if hi_item else theme.c["primary"])


def _range_bars(slide, theme, data, y, marker=None, base=None):
    rows = data["rows"]
    label_w = 3.1
    chart_x = MARGIN + label_w
    chart_w = CONTENT_W - label_w - 0.7
    vals = [r["low"] for r in rows] + [r["high"] for r in rows]
    if marker:
        vals.append(marker["value"])
    if base is not None:
        vals.append(base)
    lo, hi = min(vals), max(vals)
    pad = (hi - lo) * 0.08 or 1
    lo, hi = lo - pad, hi + pad

    def xx(v):
        return chart_x + (v - lo) / (hi - lo) * chart_w
    row_h = min(0.98, (H - y - 1.6) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.45 + i * row_h
        add_text(slide, theme, MARGIN, cy - 0.08, label_w - 0.25, 0.5, r["head"],
                 size=15, bold=True,
                 color=theme.c["accent"] if r.get("highlight") else theme.c["primary"])
        if r.get("note"):
            add_text(slide, theme, MARGIN, cy + 0.38, label_w - 0.25, 0.4, r["note"],
                     size=11.5, color=theme.c["muted"])
        x1, x2 = xx(r["low"]), xx(r["high"])
        if base is not None:
            # トルネード: 基準より左は淡色、右は濃色
            bx = xx(base)
            add_rect(slide, theme, x1, cy + 0.02, bx - x1, 0.52, rgb("A9C3DC"))
            add_rect(slide, theme, bx, cy + 0.02, x2 - bx, 0.52, theme.c["primary"])
        else:
            add_rect(slide, theme, x1, cy + 0.02, x2 - x1, 0.52,
                     theme.c["primary"] if i % 2 == 0 else rgb("9FB2C4"))
        add_text(slide, theme, x1 - 1.05, cy + 0.02, 0.95, 0.52, f"{r['low']:,g}",
                 size=13.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, x2 + 0.12, cy + 0.02, 1.1, 0.52, f"{r['high']:,g}",
                 size=13.5, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE)
    axis_y = y + 0.45 + len(rows) * row_h + 0.15
    add_line(slide, theme, chart_x, axis_y, chart_x + chart_w, axis_y, theme.c["muted"])
    for t in range(6):
        v = lo + (hi - lo) * t / 5
        add_text(slide, theme, xx(v) - 0.55, axis_y + 0.08, 1.1, 0.35, f"{v:,.0f}",
                 size=11, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    if marker:
        mx = xx(marker["value"])
        add_line(slide, theme, mx, y + 0.3, mx, axis_y, theme.c["accent"], width=2.25)
        add_rect(slide, theme, mx - 1.05, axis_y + 0.42, 2.1, 0.46, theme.c["accent"])
        add_text(slide, theme, mx - 1.05, axis_y + 0.42, 2.1, 0.46, marker["label"],
                 size=12.5, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
    if base is not None:
        bx = xx(base)
        add_line(slide, theme, bx, y + 0.3, bx, axis_y, theme.c["accent"], width=2.25)
        add_text(slide, theme, bx - 1.0, y - 0.02, 2.0, 0.4, f"基準 {base:,g}", size=13,
                 bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)


def render_football_field(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    _range_bars(slide, theme, data, y, marker=data.get("marker"))


def render_tornado(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    _range_bars(slide, theme, data, y, base=data["base"])


def render_cost_curve(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    total_w = sum(i["width"] for i in items)
    chart_x, chart_w = MARGIN + 0.7, CONTENT_W - 1.4
    base_y = y + 2.9
    max_c = max(abs(i["cost"]) for i in items) or 1
    scale = 2.15 / max_c
    cx = chart_x
    for item in items:
        bw = chart_w * item["width"] / total_w
        bh = abs(item["cost"]) * scale
        if item["cost"] < 0:
            add_rect(slide, theme, cx + 0.02, base_y, bw - 0.04, bh, theme.c["primary"])
            add_text(slide, theme, cx, base_y + bh + 0.1, bw, 0.4,
                     f"{item['cost']:+g}", size=14, bold=True, color=theme.c["primary"],
                     align=PP_ALIGN.CENTER)
            add_text(slide, theme, cx, base_y - 0.48, bw, 0.42, item["label"], size=12.5,
                     bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                     line_spacing=1.1)
        else:
            add_rect(slide, theme, cx + 0.02, base_y - bh, bw - 0.04, bh, rgb("9FB2C4"))
            add_text(slide, theme, cx, base_y - bh - 0.48, bw, 0.4,
                     f"+{item['cost']:g}", size=14, bold=True, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER)
            add_text(slide, theme, cx, base_y + 0.12, bw, 0.65, item["label"], size=12.5,
                     bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                     line_spacing=1.1)
        cx += bw
    add_line(slide, theme, chart_x, base_y, chart_x + chart_w, base_y, theme.c["muted"],
             width=1.5)
    # 損益分岐の位置
    neg_w = sum(i["width"] for i in items if i["cost"] < 0)
    bx = chart_x + chart_w * neg_w / total_w
    add_line(slide, theme, bx, y + 0.55, bx, base_y + 2.3, theme.c["accent"], width=1.5,
             dash="dash")
    add_text(slide, theme, bx - 3.2, y + 0.18, 3.0, 0.4, "← 節約の方が大きい", size=12.5,
             bold=True, color=theme.c["accent"], align=PP_ALIGN.RIGHT)
    add_text(slide, theme, bx + 0.2, y + 0.18, 3.0, 0.4, "費用の方が大きい →", size=12.5,
             bold=True, color=theme.c["muted"])


def render_roadmap_matrix(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    periods, rows = data["periods"], data["rows"]
    label_w = 3.0
    col_w = (CONTENT_W - label_w) / len(periods)
    # 時期の矢羽根
    for j, p in enumerate(periods):
        x = MARGIN + label_w + j * col_w
        pts = [(x + 0.03, y + 0.15), (x + col_w - 0.22, y + 0.15),
               (x + col_w - 0.03, y + 0.42), (x + col_w - 0.22, y + 0.69),
               (x + 0.03, y + 0.69)]
        add_poly(slide, theme, pts, theme.c["primary"] if j == len(periods) - 1
                 else rgb("35648F"))
        add_text(slide, theme, x, y + 0.15, col_w - 0.15, 0.54, p, size=13.5, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    row_h = min(0.92, (H - y - 1.75) / len(rows))
    shades = [theme.c["white"], rgb("D7E3EE"), rgb("7FA6C6"), theme.c["primary"]]
    for i, r in enumerate(rows):
        cy = y + 0.95 + i * row_h
        add_text(slide, theme, MARGIN, cy, label_w - 0.25, row_h - 0.1, r["head"],
                 size=14.5, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        for j, cell in enumerate(r["cells"]):
            level = cell if isinstance(cell, int) else 0
            label = "" if isinstance(cell, int) else str(cell)
            add_rect(slide, theme, MARGIN + label_w + j * col_w + 0.03, cy,
                     col_w - 0.06, row_h - 0.12, shades[min(level, 3)],
                     line=theme.c["light"] if level == 0 else None)
            if label:
                add_text(slide, theme, MARGIN + label_w + j * col_w + 0.1, cy,
                         col_w - 0.2, row_h - 0.12, label, size=12,
                         color=theme.c["white"] if level >= 2 else theme.c["primary"],
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                         line_spacing=1.2)


def render_gantt(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    periods, tasks = data["periods"], data["tasks"]
    label_w = 2.9
    chart_x = MARGIN + label_w
    chart_w = CONTENT_W - label_w
    col_w = chart_w / len(periods)
    for j, p in enumerate(periods):
        add_rect(slide, theme, chart_x + j * col_w, y + 0.12, col_w - 0.03, 0.5,
                 theme.c["light"])
        add_text(slide, theme, chart_x + j * col_w, y + 0.12, col_w, 0.5, p, size=13,
                 bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_line(slide, theme, chart_x + j * col_w, y + 0.62, chart_x + j * col_w,
                 H - 1.35, theme.c["light"])
    row_h = min(0.72, (H - y - 2.15) / len(tasks))
    fills = {"done": rgb("9FB2C4"), "doing": theme.c["primary"],
             "critical": theme.c["accent"]}
    for i, t in enumerate(tasks):
        cy = y + 0.82 + i * row_h
        is_crit = t.get("status") == "critical"
        add_text(slide, theme, MARGIN, cy, label_w - 0.25, row_h - 0.08, t["head"],
                 size=13.5, bold=True,
                 color=theme.c["accent"] if is_crit else theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        x1 = chart_x + t["start"] * col_w
        x2 = chart_x + t["end"] * col_w
        if t.get("milestone"):
            cx = x1
            add_poly(slide, theme, [(cx, cy + 0.05), (cx + 0.2, cy + row_h / 2 - 0.04),
                                    (cx, cy + row_h - 0.13), (cx - 0.2, cy + row_h / 2 - 0.04)],
                     theme.c["accent"])
            add_text(slide, theme, min(cx + 0.32, W - MARGIN - 1.7), cy, 1.7, row_h - 0.08, t.get("note", ""),
                     size=13, bold=True, color=theme.c["accent"],
                     anchor=MSO_ANCHOR.MIDDLE)
        else:
            add_rect(slide, theme, x1, cy + 0.08, max(x2 - x1, 0.25), row_h - 0.24,
                     fills.get(t.get("status", "doing"), theme.c["primary"]),
                     rounded=True)
    if data.get("today") is not None:
        tx = chart_x + data["today"] * col_w
        add_line(slide, theme, tx, y + 0.62, tx, H - 1.35, theme.c["accent"], width=1.75,
                 dash="dash")
        add_rect(slide, theme, tx - 0.5, H - 1.32, 1.0, 0.4, theme.c["accent"])
        add_text(slide, theme, tx - 0.5, H - 1.32, 1.0, 0.4, "今日", size=12, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    # 凡例
    ly = H - 1.02
    for i, (lab, fill) in enumerate([("終わった作業", rgb("9FB2C4")),
                                     ("これからの作業", theme.c["primary"]),
                                     ("遅れると全体が動く作業", theme.c["accent"])]):
        lx = MARGIN + 3.3 + i * 2.75
        add_rect(slide, theme, lx, ly + 0.05, 0.42, 0.24, fill)
        add_text(slide, theme, lx + 0.55, ly, 2.15, 0.38, lab, size=11,
                 color=theme.c["muted"])


def render_arrow_timeline(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    events = data["events"]
    arrow_y = y + 1.55
    # 大きな矢印
    pts = [(MARGIN, arrow_y), (W - MARGIN - 0.85, arrow_y),
           (W - MARGIN - 0.85, arrow_y - 0.32), (W - MARGIN, arrow_y + 0.3),
           (W - MARGIN - 0.85, arrow_y + 0.92), (W - MARGIN - 0.85, arrow_y + 0.6),
           (MARGIN, arrow_y + 0.6)]
    add_poly(slide, theme, pts, theme.c["light"])
    col_w = CONTENT_W / len(events)
    for i, ev in enumerate(events):
        cx = MARGIN + col_w * i + col_w / 2
        add_text(slide, theme, cx - col_w / 2 + 0.1, arrow_y - 0.95, col_w - 0.2, 0.45,
                 ev["when"], size=15, bold=True, color=theme.c["accent"],
                 align=PP_ALIGN.CENTER)
        add_line(slide, theme, cx, arrow_y - 0.5, cx, arrow_y + 0.3, theme.c["accent"],
                 width=2)
        add_circle(slide, theme, cx, arrow_y + 0.3, 0.3, theme.c["primary"])
        add_text(slide, theme, cx - col_w / 2 + 0.12, arrow_y + 0.95, col_w - 0.24, 0.6,
                 ev["head"], size=15.5, bold=True, color=theme.c["primary"],
                 align=PP_ALIGN.CENTER, line_spacing=1.2)
        if ev.get("body"):
            add_text(slide, theme, cx - col_w / 2 + 0.12, arrow_y + 1.6, col_w - 0.24,
                     1.5, ev["body"], size=12, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.3)


def render_vertical_timeline(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    events = data["events"]
    axis_x = MARGIN + 0.55
    row_h = min(1.28, (H - y - 0.95) / len(events))
    add_line(slide, theme, axis_x, y + 0.35, axis_x, y + 0.35 + row_h * len(events),
             theme.c["light"], width=5)
    for i, ev in enumerate(events):
        cy = y + 0.3 + i * row_h
        circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(axis_x - 0.24),
                                      Inches(cy + 0.08), Inches(0.48), Inches(0.48))
        circ.fill.solid(); circ.fill.fore_color.rgb = theme.c["white"]
        circ.line.color.rgb = theme.c["primary"]; circ.line.width = Pt(2.5)
        circ.shadow.inherit = False
        bx = axis_x + 0.65
        add_rect(slide, theme, bx, cy, CONTENT_W - 1.25, 0.58, theme.c["primary"])
        add_text(slide, theme, bx + 0.3, cy, 2.0, 0.58, ev["when"], size=14.5, bold=True,
                 color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, bx + 2.35, cy, CONTENT_W - 3.7, 0.58, ev["head"], size=15.5,
                 bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
        if ev.get("body"):
            add_text(slide, theme, bx + 0.3, cy + 0.66, CONTENT_W - 1.6, row_h - 0.7,
                     ev["body"], size=12.5, color=theme.c["muted"], line_spacing=1.3)


def render_phase_map(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    phases = data["phases"]
    cols = 2
    gap_x, gap_y = 0.85, 0.42
    box_w = (CONTENT_W - gap_x) / cols
    rows = math.ceil(len(phases) / cols)
    box_h = min(2.15, (H - y - 1.0 - gap_y * (rows - 1)) / rows)
    centers = []
    for i, ph in enumerate(phases):
        col, row = i % cols, i // cols
        x = MARGIN + col * (box_w + gap_x)
        cy = y + 0.15 + row * (box_h + gap_y)
        centers.append((x, cy))
        add_rect(slide, theme, x, cy, box_w, box_h, theme.c["white"],
                 line=theme.c["primary"])
        add_rect(slide, theme, x, cy, 0.95, box_h, theme.c["primary"])
        add_text(slide, theme, x, cy + 0.25, 0.95, 0.7, f"{i + 1:02d}", size=24, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER)
        add_text(slide, theme, x + 1.2, cy + 0.14, 1.7, 0.4, ph.get("when", ""), size=12,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
        add_rect(slide, theme, x + 1.2, cy + 0.14, 1.7, 0.4, theme.c["accent"])
        add_text(slide, theme, x + 1.2, cy + 0.14, 1.7, 0.4, ph.get("when", ""), size=12,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, x + 1.2, cy + 0.62, box_w - 1.45, 0.5, ph["head"], size=17,
                 bold=True, color=theme.c["primary"])
        add_text(slide, theme, x + 1.2, cy + 1.12, box_w - 1.45, box_h - 1.65,
                 ph.get("body", ""), size=12.5, color=theme.c["muted"], line_spacing=1.3)
        if ph.get("done"):
            add_rect(slide, theme, x + 0.95, cy + box_h - 0.48, box_w - 0.95, 0.48,
                     theme.c["light"])
            add_text(slide, theme, x + 1.2, cy + box_h - 0.48, box_w - 1.45, 0.48,
                     f"完了条件｜{ph['done']}", size=12, bold=True,
                     color=theme.c["primary"], anchor=MSO_ANCHOR.MIDDLE)
    for i in range(len(phases) - 1):
        x1, y1 = centers[i]
        x2, y2 = centers[i + 1]
        if i % cols == 0:
            add_line(slide, theme, x1 + box_w + 0.08, y1 + box_h / 2, x2 - 0.08,
                     y2 + box_h / 2, theme.c["accent"], width=2, arrow=True)
        else:
            add_line(slide, theme, x1 + 0.5, y1 + box_h + 0.05, x2 + box_w - 0.5,
                     y2 - 0.05, theme.c["accent"], width=2, arrow=True)


def render_stair_steps(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    steps = data["steps"]
    gap = 0.12
    col_w = (CONTENT_W - gap * (len(steps) - 1)) / len(steps)
    base_y = H - 1.85
    shades = ["C9D6E4", "7FA6C6", "35648F", "1D4A73", "0F2B46"]
    for i, st in enumerate(steps):
        x = MARGIN + i * (col_w + gap)
        step_h = 0.95 + i * 0.52
        top = base_y - step_h
        fill = rgb(shades[min(i, len(shades) - 1)])
        add_rect(slide, theme, x, top, col_w, step_h, fill)
        tcol = theme.c["white"] if i >= 2 else theme.c["primary"]
        add_text(slide, theme, x + 0.22, top + 0.14, col_w - 0.44, 0.45, f"{i + 1:02d}",
                 size=19, bold=True, color=tcol)
        add_text(slide, theme, x + 0.22, top + 0.58, col_w - 0.44, 0.75, st["head"],
                 size=16.5, bold=True, color=tcol, line_spacing=1.15)
        if st.get("en") and step_h > 1.35:
            add_text(slide, theme, x + 0.22, min(top + 1.28, base_y - 0.38), col_w - 0.44, 0.35, st["en"],
                     size=11, bold=True, color=tcol)
        if st.get("body"):
            add_text(slide, theme, x + 0.05, top - 1.12, col_w - 0.1, 1.05, st["body"],
                     size=12, color=theme.c["muted"], line_spacing=1.3)
        points = st.get("points", [])
        if points:
            add_text(slide, theme, x + 0.05, base_y + 0.14, col_w - 0.1, 0.35,
                     st.get("points_head", "整備のポイント"), size=11.5, bold=True,
                     color=theme.c["primary"])
            add_text(slide, theme, x + 0.05, base_y + 0.5, col_w - 0.1, 1.05,
                     "\n".join(f"■ {p}" for p in points), size=11,
                     color=theme.c["muted"], line_spacing=1.35)
        if st.get("when"):
            add_text(slide, theme, x, base_y + 1.52, col_w, 0.35, st["when"], size=11.5,
                     bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)


def render_cycle(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    phases = data["phases"]
    cx, cy, r_out, r_in = W / 2, y + 2.55, 2.05, 1.18
    shades = [rgb("35648F"), theme.c["primary"], rgb("1D4A73"), rgb("7FA6C6")]
    n = len(phases)
    for i in range(n):
        start = -90 + i * 360 / n + 2
        end = -90 + (i + 1) * 360 / n - 2
        pts = _arc_points(cx, cy, r_out, start, end) + \
            _arc_points(cx, cy, r_in, end, start)
        add_poly(slide, theme, pts, shades[i % len(shades)])
        mid = math.radians((start + end) / 2)
        lx = cx + (r_out + r_in) / 2 * math.cos(mid)
        ly = cy + (r_out + r_in) / 2 * math.sin(mid)
        add_text(slide, theme, lx - 0.55, ly - 0.42, 1.1, 0.85,
                 f"{i + 1:02d}\n{phases[i].get('when','')}", size=14, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, line_spacing=1.15)
    add_text(slide, theme, cx - 1.05, cy - 0.62, 2.1, 1.25, data["goal"], size=15.5,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER, line_spacing=1.3)
    # 左右に説明（左: 1と4、右: 2と3 を想定した4分割配置）
    # リングは右上→右下→左下→左上の時計回り。説明も同じ順に置く
    spots = [(W - MARGIN - 3.5, y + 0.55, PP_ALIGN.LEFT), (W - MARGIN - 3.5, y + 3.35, PP_ALIGN.LEFT),
             (MARGIN, y + 3.35, PP_ALIGN.LEFT), (MARGIN, y + 0.55, PP_ALIGN.LEFT)]
    for i, ph in enumerate(phases[:4]):
        sx, sy, _ = spots[i]
        add_text(slide, theme, sx, sy, 3.5, 0.45, ph["head"], size=16, bold=True,
                 color=theme.c["primary"])
        add_text(slide, theme, sx, sy + 0.48, 3.5, 0.85, ph.get("body", ""), size=12,
                 color=theme.c["muted"], line_spacing=1.3)
        if ph.get("output"):
            add_text(slide, theme, sx, sy + 1.32, 3.5, 0.4,
                     f"OUTPUT｜{ph['output']}", size=11.5, bold=True,
                     color=theme.c["accent"])



# --- コンサル型の追加（jinba-consulting-pptx-skill の考え方を参考に自前実装） ---

def render_issue_map(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    row_h = min(0.95, (H - y - 0.9) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.1 + i * row_h
        add_rect(slide, theme, MARGIN, cy, 0.62, row_h - 0.16, theme.c["primary"])
        add_text(slide, theme, MARGIN, cy, 0.62, row_h - 0.16, str(i + 1), size=17,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.9, cy, 6.4, row_h - 0.16, r["head"], size=17,
                 bold=True, color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.2)
        if r.get("body"):
            add_text(slide, theme, MARGIN + 7.5, cy, 3.6, row_h - 0.16, r["body"],
                     size=13, color=theme.c["muted"], anchor=MSO_ANCHOR.MIDDLE,
                     line_spacing=1.25)
        if r.get("page"):
            add_text(slide, theme, W - MARGIN - 1.1, cy, 1.1, row_h - 0.16,
                     f"P.{r['page']}", size=15, bold=True, color=theme.c["accent"],
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        if i < len(rows) - 1:
            add_rect(slide, theme, MARGIN + 0.9, cy + row_h - 0.09, CONTENT_W - 0.9,
                     0.014, theme.c["light"])


def render_section_agenda(slide, theme, data, deck, page):
    set_bg(slide, theme.c["primary"])
    if data.get("number"):
        add_text(slide, theme, MARGIN, 0.85, 3, 0.8, str(data["number"]), size=40,
                 bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN, 1.65, CONTENT_W, 0.9, data["title"], size=34,
             bold=True, color=theme.c["white"])
    chapters = data["chapters"]
    current = data.get("current", 0)
    cy = 2.95
    for i, ch in enumerate(chapters):
        is_cur = i == current
        add_text(slide, theme, MARGIN, cy, 0.85, 0.55, f"{i + 1:02d}", size=16,
                 bold=True, color=theme.c["accent"] if is_cur else rgb("8FA6BC"))
        add_text(slide, theme, MARGIN + 0.95, cy, CONTENT_W - 1.0, 0.55, ch,
                 size=20 if is_cur else 17, bold=is_cur,
                 color=theme.c["white"] if is_cur else rgb("8FA6BC"))
        cy += 0.68


def render_back_cover(slide, theme, data, deck, page):
    set_bg(slide, theme.c["primary"])
    add_rect(slide, theme, MARGIN, 2.6, 0.9, 0.1, theme.c["accent"])
    add_text(slide, theme, MARGIN, 2.9, CONTENT_W, 1.2, data.get("title", "以上です"),
             size=36, bold=True, color=theme.c["white"], line_spacing=1.25)
    if data.get("body"):
        add_text(slide, theme, MARGIN, 4.25, CONTENT_W, 0.9, data["body"], size=16,
                 color=theme.c["white"], line_spacing=1.4)
    if data.get("credit"):
        add_text(slide, theme, MARGIN, H - 0.75, CONTENT_W, 0.4, data["credit"],
                 size=11, color=rgb("8FA6BC"))


def render_chart_insight(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    chart_w = CONTENT_W * 0.62
    chart_data = CategoryChartData()
    chart_data.categories = data["categories"]
    for s in data["series"]:
        chart_data.add_series(s["name"], s["values"])
    shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGIN), Inches(y + 0.15),
        Inches(chart_w), Inches(H - y - 1.35), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = len(data["series"]) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(12)
        chart.legend.font.name = theme.font
    palette = [theme.c["primary"], rgb("9FB2C4"), theme.c["accent"]]
    for i, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = palette[i % len(palette)]
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.minimum_scale = 0
    rx = MARGIN + chart_w + 0.55
    add_text(slide, theme, rx, y + 0.15, CONTENT_W - chart_w - 0.55, 0.45,
             data.get("insight_head", "意味合い"), size=16, bold=True,
             color=theme.c["accent"])
    bullet_block(slide, theme, rx, y + 0.72, CONTENT_W - chart_w - 0.55,
                 data["insights"], gap=0.22, head_size=15, body_size=13)


def render_big_numbers(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    row_h = min(1.15, (H - y - 0.9) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.1 + i * row_h
        add_text(slide, theme, MARGIN, cy, 3.1, row_h - 0.15, r["label"], size=15,
                 bold=True, color=theme.c["muted"], anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.2)
        add_text(slide, theme, MARGIN + 3.3, cy, 2.9, row_h - 0.15, str(r["value"]),
                 size=34, bold=True,
                 color=theme.c["accent"] if r.get("highlight") else theme.c["primary"],
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
        if r.get("unit"):
            add_text(slide, theme, MARGIN + 6.3, cy + 0.32, 1.1, 0.5, r["unit"],
                     size=14, bold=True, color=theme.c["muted"])
        if r.get("body"):
            add_text(slide, theme, MARGIN + 7.55, cy, CONTENT_W - 7.55, row_h - 0.15,
                     r["body"], size=13.5, color=theme.c["text"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)
        if i < len(rows) - 1:
            add_rect(slide, theme, MARGIN, cy + row_h - 0.08, CONTENT_W, 0.014,
                     theme.c["light"])


def render_axis_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    headers, rows = data["headers"], data["rows"]
    axis_w = 2.7
    col_w = (CONTENT_W - axis_w) / len(headers)
    add_rect(slide, theme, MARGIN + axis_w, y + 0.1, CONTENT_W - axis_w, 0.58,
             theme.c["primary"])
    for j, htxt in enumerate(headers):
        add_text(slide, theme, MARGIN + axis_w + j * col_w + 0.2, y + 0.1,
                 col_w - 0.35, 0.58, htxt, size=15, bold=True, color=theme.c["white"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
    row_h = min(1.05, (H - y - 1.75) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.82 + i * row_h
        add_rect(slide, theme, MARGIN, cy, axis_w - 0.14, row_h - 0.14,
                 theme.c["accent"] if r.get("highlight") else theme.c["primary"])
        add_text(slide, theme, MARGIN + 0.22, cy, axis_w - 0.55, row_h - 0.14,
                 r["head"], size=15, bold=True, color=theme.c["white"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        for j, cell in enumerate(r["cells"]):
            add_text(slide, theme, MARGIN + axis_w + j * col_w + 0.2, cy,
                     col_w - 0.35, row_h - 0.14, str(cell), size=13.5,
                     color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)
        if i < len(rows) - 1:
            add_rect(slide, theme, MARGIN + axis_w, cy + row_h - 0.08,
                     CONTENT_W - axis_w, 0.014, theme.c["light"])


def _two_columns(slide, theme, data, triangle=False):
    y = header(slide, theme, data)
    col_w = (CONTENT_W - 0.95) / 2
    for i, key in enumerate(("left", "right")):
        side = data[key]
        x = MARGIN + i * (col_w + 0.95)
        add_text(slide, theme, x, y + 0.05, col_w, 0.5, side["head"], size=17,
                 bold=True, color=theme.c["primary"] if i == 0 else theme.c["accent"])
        add_rect(slide, theme, x, y + 0.58, col_w, 0.03,
                 theme.c["primary"] if i == 0 else theme.c["accent"])
        bullet_block(slide, theme, x + 0.05, y + 0.85, col_w - 0.1, side["bullets"],
                     gap=0.2, head_size=15, body_size=13)
    if triangle:
        cx = W / 2
        add_poly(slide, theme, [(cx - 0.32, y + 2.2), (cx + 0.32, y + 2.55),
                                (cx - 0.32, y + 2.9)], theme.c["accent"])


def render_premise_conclusion(slide, theme, data, deck, page):
    _two_columns(slide, theme, data, triangle=True)


def render_issue_action(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    col_w = (CONTENT_W - 0.95) / 2
    add_text(slide, theme, MARGIN, y + 0.05, col_w, 0.5,
             data.get("left_head", "課題"), size=17, bold=True, color=theme.c["primary"])
    add_text(slide, theme, MARGIN + col_w + 0.95, y + 0.05, col_w, 0.5,
             data.get("right_head", "打ち手"), size=17, bold=True,
             color=theme.c["accent"])
    row_h = min(1.1, (H - y - 1.55) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.75 + i * row_h
        add_text(slide, theme, MARGIN + 0.05, cy, col_w - 0.1, row_h - 0.12,
                 r["issue"], size=14.5, color=theme.c["text"], line_spacing=1.3)
        add_poly(slide, theme, [(W / 2 - 0.22, cy + 0.18), (W / 2 + 0.22, cy + 0.42),
                                (W / 2 - 0.22, cy + 0.66)], theme.c["accent"])
        add_text(slide, theme, MARGIN + col_w + 1.0, cy, col_w - 0.1, row_h - 0.12,
                 r["action"], size=14.5, bold=True, color=theme.c["text"],
                 line_spacing=1.3)
        if i < len(rows) - 1:
            add_rect(slide, theme, MARGIN, cy + row_h - 0.07, CONTENT_W, 0.014,
                     theme.c["light"])


def render_claim_panel(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    panel_w = 4.1
    add_rect(slide, theme, MARGIN, y + 0.1, panel_w, H - y - 1.05, theme.c["primary"])
    add_text(slide, theme, MARGIN + 0.35, y + 0.5, panel_w - 0.7, 1.8, data["claim"],
             size=21, bold=True, color=theme.c["white"], line_spacing=1.35)
    if data.get("claim_body"):
        add_text(slide, theme, MARGIN + 0.35, y + 2.5, panel_w - 0.7, 2.2,
                 data["claim_body"], size=13.5, color=rgb("C9D6E4"), line_spacing=1.45)
    rx = MARGIN + panel_w + 0.55
    bullet_block(slide, theme, rx, y + 0.25, CONTENT_W - panel_w - 0.55,
                 data["bullets"], gap=0.24, head_size=16, body_size=13.5)


def render_pillars(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    pillars = data["pillars"]
    gap = 0.35
    col_w = (CONTENT_W - gap * (len(pillars) - 1)) / len(pillars)
    for i, p in enumerate(pillars):
        x = MARGIN + i * (col_w + gap)
        add_rect(slide, theme, x, y + 0.1, col_w, 1.05, theme.c["primary"])
        add_text(slide, theme, x + 0.25, y + 0.22, col_w - 0.5, 0.4, f"柱 {i + 1}",
                 size=12.5, bold=True, color=theme.c["accent"])
        add_text(slide, theme, x + 0.25, y + 0.58, col_w - 0.5, 0.55, p["head"],
                 size=17, bold=True, color=theme.c["white"], line_spacing=1.2)
        bullet_block(slide, theme, x + 0.05, y + 1.45, col_w - 0.1, p["bullets"],
                     gap=0.16, head_size=14, body_size=12.5,
                     head_h=0.38, body_h=0.5)


def render_decision(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    add_rect(slide, theme, MARGIN, y + 0.1, CONTENT_W, 1.15, theme.c["light"])
    add_text(slide, theme, MARGIN + 0.35, y + 0.28, 2.2, 0.5, "決めること", size=14,
             bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN + 0.35, y + 0.68, CONTENT_W - 0.7, 0.55,
             data["decision"], size=19, bold=True, color=theme.c["text"])
    cols = [("options", "選択肢"), ("recommendation", "推奨と理由"),
            ("next", "決めた後の進め方")]
    col_w = (CONTENT_W - 0.7) / 3
    for i, (key, label) in enumerate(cols):
        x = MARGIN + i * (col_w + 0.35)
        add_text(slide, theme, x, y + 1.6, col_w, 0.45, label, size=15, bold=True,
                 color=theme.c["primary"])
        bullet_block(slide, theme, x + 0.05, y + 2.15, col_w - 0.1, data[key],
                     gap=0.16, head_size=14, body_size=12.5,
                     head_h=0.38, body_h=0.5)


def render_appendix_divider(slide, theme, data, deck, page):
    set_bg(slide, theme.c["light"])
    add_text(slide, theme, MARGIN, 2.7, CONTENT_W, 0.6, "APPENDIX", size=16,
             bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN, 3.3, CONTENT_W, 1.0,
             data.get("title", "付録"), size=36, bold=True, color=theme.c["primary"])
    if data.get("body"):
        add_text(slide, theme, MARGIN, 4.45, CONTENT_W, 0.6, data["body"], size=15,
                 color=theme.c["muted"])



# --- 外資コンサル公開資料と @taku_ppt 投稿画像から抽出した型（自前実装） ---

def _shades(theme, n):
    base = [theme.c["primary"], rgb("35648F"), rgb("5B84A8"), rgb("87A9C4"),
            rgb("B4C9DA"), rgb("D7E3EE")]
    return [base[min(i, len(base) - 1)] for i in range(n)]


def render_ring_framework(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    cx, cy, r_out, r_in = 3.6, y + 2.55, 2.05, 1.05
    shades = _shades(theme, len(items))
    import math as _m
    for i, it in enumerate(items):
        a1 = -90 + i * 360 / len(items) + 2
        a2 = -90 + (i + 1) * 360 / len(items) - 2
        pts = _arc_points(cx, cy, r_out, a1, a2) + _arc_points(cx, cy, r_in, a2, a1)
        add_poly(slide, theme, pts, shades[i])
        mid = _m.radians((a1 + a2) / 2)
        lx, ly = cx + (r_out + r_in) / 2 * _m.cos(mid), cy + (r_out + r_in) / 2 * _m.sin(mid)
        add_text(slide, theme, lx - 0.75, ly - 0.3, 1.5, 0.6, it["head"], size=13.5,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
    add_circle(slide, theme, cx, cy, r_in * 1.7, theme.c["white"])
    add_text(slide, theme, cx - 0.95, cy - 0.55, 1.9, 1.1, data["center"], size=17,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
    bullet_block(slide, theme, 6.6, y + 0.35, CONTENT_W - 6.0, items, gap=0.18,
                 head_size=15, body_size=12.5, head_h=0.38, body_h=0.48)


def render_hub_spoke(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    import math as _m
    cx, cy = 4.1, y + 2.6
    for i, it in enumerate(items):
        ang = _m.radians(-90 + i * 360 / len(items))
        nx, ny = cx + 2.35 * _m.cos(ang), cy + 1.95 * _m.sin(ang)
        add_line(slide, theme, cx, cy, nx, ny, rgb("9FB2C4"), width=1.5)
        add_circle(slide, theme, nx, ny, 1.25, _shades(theme, len(items))[i])
        add_text(slide, theme, nx - 0.62, ny - 0.4, 1.24, 0.8, it["head"], size=13,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
    add_circle(slide, theme, cx, cy, 1.9, theme.c["accent"])
    add_text(slide, theme, cx - 0.85, cy - 0.5, 1.7, 1.0, data["center"], size=16,
             bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
    bullet_block(slide, theme, 8.0, y + 0.35, CONTENT_W - 7.4, items, gap=0.18,
                 head_size=15, body_size=12.5, head_h=0.38, body_h=0.48)


def render_four_panel_grid(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"][:4]
    gap = 0.35
    cw = (CONTENT_W - gap) / 2
    ch = (H - y - 1.1 - gap) / 2
    for i, it in enumerate(items):
        x = MARGIN + (i % 2) * (cw + gap)
        cy = y + 0.1 + (i // 2) * (ch + gap)
        add_rect(slide, theme, x, cy, cw, ch, theme.c["light"], rounded=True)
        add_text(slide, theme, x + 0.3, cy + 0.18, 1.3, 0.8, f"{i + 1:02d}", size=30,
                 bold=True, color=theme.c["accent"])
        add_text(slide, theme, x + 1.55, cy + 0.3, cw - 1.85, 0.6, it["head"],
                 size=18, bold=True, color=theme.c["primary"], line_spacing=1.15)
        if it.get("body"):
            add_text(slide, theme, x + 1.55, cy + 0.95, cw - 1.85, ch - 1.1,
                     it["body"], size=13.5, color=theme.c["text"], line_spacing=1.4)


def render_mirrored_comparison(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    mid_w = 2.6
    side_w = (CONTENT_W - mid_w) / 2
    add_text(slide, theme, MARGIN, y + 0.05, side_w, 0.5, data["left_head"], size=18,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.RIGHT)
    add_text(slide, theme, MARGIN + side_w + mid_w, y + 0.05, side_w, 0.5,
             data["right_head"], size=18, bold=True, color=theme.c["accent"])
    row_h = min(0.95, (H - y - 1.7) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.75 + i * row_h
        add_rect(slide, theme, MARGIN + side_w, cy, mid_w, row_h - 0.14,
                 theme.c["primary"])
        add_text(slide, theme, MARGIN + side_w + 0.15, cy, mid_w - 0.3, row_h - 0.14,
                 r["head"], size=14, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        add_text(slide, theme, MARGIN, cy, side_w - 0.35, row_h - 0.14,
                 str(r["left"]), size=16, bold=True, color=theme.c["text"],
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        add_text(slide, theme, MARGIN + side_w + mid_w + 0.35, cy, side_w - 0.35,
                 row_h - 0.14, str(r["right"]), size=16, bold=True,
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


def render_pricing_plans(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    plans = data["plans"]
    gap = 0.35
    cw = (CONTENT_W - gap * (len(plans) - 1)) / len(plans)
    for i, p in enumerate(plans):
        x = MARGIN + i * (cw + gap)
        rec = p.get("recommended")
        add_rect(slide, theme, x, y + 0.35, cw, H - y - 1.5,
                 theme.c["primary"] if rec else theme.c["light"], rounded=True)
        if rec:
            add_text(slide, theme, x, y + 0.02, cw, 0.32, "おすすめ", size=12.5,
                     bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)
        tc = theme.c["white"] if rec else theme.c["text"]
        add_text(slide, theme, x + 0.3, y + 0.65, cw - 0.6, 0.5, p["head"], size=17,
                 bold=True, color=tc, align=PP_ALIGN.CENTER)
        add_text(slide, theme, x + 0.3, y + 1.2, cw - 0.6, 0.85, str(p["price"]),
                 size=34, bold=True, color=theme.c["accent"] if rec else theme.c["primary"],
                 align=PP_ALIGN.CENTER)
        if p.get("unit"):
            add_text(slide, theme, x + 0.3, y + 2.05, cw - 0.6, 0.4, p["unit"],
                     size=12.5, color=tc, align=PP_ALIGN.CENTER)
        feats = [{"head": f} for f in p.get("features", [])]
        bullet_block(slide, theme, x + 0.4, y + 2.65, cw - 0.8, feats, gap=0.08,
                     head_size=13, body_size=12, head_h=0.42, body_h=0.01,
                     head_color=tc)


def render_message_page(slide, theme, data, deck, page):
    set_bg(slide, theme.c["primary"])
    add_text(slide, theme, MARGIN, 0.7, 6, 0.5, data.get("label", "MESSAGE"),
             size=14, bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN, 1.7, CONTENT_W - 1.5, 1.8, data["title"], size=36,
             bold=True, color=theme.c["white"], line_spacing=1.3)
    if data.get("body"):
        add_text(slide, theme, MARGIN, 3.9, CONTENT_W - 3.2, 2.2, data["body"],
                 size=16, color=rgb("C9D6E4"), line_spacing=1.6)
    if data.get("name"):
        add_text(slide, theme, MARGIN, H - 1.25, CONTENT_W, 0.6, data["name"],
                 size=15, bold=True, color=theme.c["white"])


def render_photo_grid(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    cols = data.get("cols", 4)
    gap = 0.25
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    rows = (len(items) + cols - 1) // cols
    ch = (H - y - 1.15 - gap * (rows - 1)) / rows
    shades = _shades(theme, 6)
    for i, it in enumerate(items):
        x = MARGIN + (i % cols) * (cw + gap)
        cy = y + 0.1 + (i // cols) * (ch + gap)
        add_rect(slide, theme, x, cy, cw, ch, shades[i % 6], rounded=True)
        add_text(slide, theme, x + 0.25, cy + ch - 0.95, cw - 0.5, 0.85, it["head"],
                 size=15, bold=True, color=theme.c["white"], line_spacing=1.2)
        if it.get("body"):
            add_text(slide, theme, x + 0.25, cy + 0.22, cw - 0.5, 0.6, it["body"],
                     size=12, color=theme.c["white"], line_spacing=1.3)


def render_donut_ratio(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    cw = CONTENT_W / len(items)
    for i, it in enumerate(items):
        cx = MARGIN + cw * i + cw / 2
        cy = y + 2.35
        pct = max(0, min(100, it["value"]))
        add_circle(slide, theme, cx, cy, 3.1, theme.c["light"])
        pts = [(cx, cy)] + _arc_points(cx, cy, 1.55, -90, -90 + pct * 3.6)
        add_poly(slide, theme, pts, theme.c["accent"] if it.get("highlight")
                 else theme.c["primary"])
        add_circle(slide, theme, cx, cy, 2.15, theme.c["white"])
        add_text(slide, theme, cx - 1.1, cy - 0.55, 2.2, 0.9, f"{it['value']}%",
                 size=36, bold=True, color=theme.c["primary"],
                 align=PP_ALIGN.CENTER)
        add_text(slide, theme, cx - cw / 2 + 0.3, cy + 1.85, cw - 0.6, 0.9,
                 it["head"], size=16, bold=True, color=theme.c["text"],
                 align=PP_ALIGN.CENTER, line_spacing=1.25)
        if it.get("body"):
            add_text(slide, theme, cx - cw / 2 + 0.3, cy + 2.55, cw - 0.6, 0.7,
                     it["body"], size=12.5, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.3)


def render_kpi_dashboard(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    g = data["gauge"]
    cx, cy = MARGIN + 2.3, y + 2.5
    pct = max(0, min(100, g["value"]))
    add_circle(slide, theme, cx, cy, 3.4, theme.c["light"])
    pts = [(cx, cy)] + _arc_points(cx, cy, 1.7, -90, -90 + pct * 3.6)
    add_poly(slide, theme, pts, theme.c["accent"])
    add_circle(slide, theme, cx, cy, 2.4, theme.c["white"])
    add_text(slide, theme, cx - 1.2, cy - 0.65, 2.4, 0.95, f"{g['value']}%",
             size=40, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, cx - 1.6, cy + 1.95, 3.2, 0.6, g["head"], size=15,
             bold=True, color=theme.c["text"], align=PP_ALIGN.CENTER)
    chart_data = CategoryChartData()
    chart_data.categories = data["categories"]
    for s in data["series"]:
        chart_data.add_series(s["name"], s["values"])
    shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(MARGIN + 5.2), Inches(y + 0.2),
        Inches(CONTENT_W - 5.2), Inches(H - y - 1.5), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = len(data["series"]) > 1
    palette = [rgb("9FB2C4"), theme.c["primary"], theme.c["accent"]]
    for i, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = palette[min(i, 2)]
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.minimum_scale = 0


def render_segment_rows(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    row_h = min(1.35, (H - y - 1.0) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.12 + i * row_h
        add_circle(slide, theme, MARGIN + 0.55, cy + row_h / 2 - 0.06, 1.05,
                   _shades(theme, len(rows))[i])
        add_text(slide, theme, MARGIN, cy + row_h / 2 - 0.36, 1.1, 0.6,
                 r.get("label", str(i + 1)), size=15, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 1.45, cy + 0.08, 3.4, row_h - 0.2, r["head"],
                 size=17, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        add_text(slide, theme, MARGIN + 5.1, cy + 0.08, CONTENT_W - 5.1,
                 row_h - 0.2, r.get("body", ""), size=13.5, color=theme.c["text"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.4)
        if i < len(rows) - 1:
            add_rect(slide, theme, MARGIN + 1.45, cy + row_h - 0.05,
                     CONTENT_W - 1.45, 0.014, theme.c["light"])


def render_numbers_grid(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    cols = data.get("cols", 3)
    gap = 0.35
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    rows = (len(items) + cols - 1) // cols
    ch = (H - y - 1.1 - gap * (rows - 1)) / rows
    for i, it in enumerate(items):
        x = MARGIN + (i % cols) * (cw + gap)
        cy = y + 0.1 + (i // cols) * (ch + gap)
        add_rect(slide, theme, x, cy, cw, ch, theme.c["light"], rounded=True)
        add_text(slide, theme, x + 0.3, cy + 0.22, cw - 0.6, 0.95, str(it["value"]),
                 size=38, bold=True,
                 color=theme.c["accent"] if it.get("highlight") else theme.c["primary"])
        add_text(slide, theme, x + 0.3, cy + 1.22, cw - 0.6, ch - 1.35, it["head"],
                 size=13.5, color=theme.c["text"], line_spacing=1.35)


def render_contents_facts(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    chapters = data["chapters"]
    list_w = CONTENT_W * 0.58
    row_h = min(0.85, (H - y - 1.0) / len(chapters))
    for i, ch in enumerate(chapters):
        cy = y + 0.15 + i * row_h
        add_text(slide, theme, MARGIN, cy, 0.85, 0.55, f"{i + 1:02d}", size=16,
                 bold=True, color=theme.c["accent"])
        add_text(slide, theme, MARGIN + 0.95, cy, list_w - 1.9, 0.55, ch["head"],
                 size=17, bold=True, color=theme.c["text"])
        if ch.get("page"):
            add_text(slide, theme, MARGIN + list_w - 1.0, cy, 1.0, 0.55,
                     str(ch["page"]), size=14, color=theme.c["muted"],
                     align=PP_ALIGN.RIGHT)
    fx = MARGIN + list_w + 0.5
    add_rect(slide, theme, fx, y + 0.1, CONTENT_W - list_w - 0.5, H - y - 1.15,
             theme.c["primary"], rounded=True)
    add_text(slide, theme, fx + 0.35, y + 0.35, CONTENT_W - list_w - 1.2, 0.45,
             data.get("facts_head", "Fast facts"), size=14, bold=True,
             color=theme.c["accent"])
    fy = y + 0.95
    for f in data["facts"]:
        add_text(slide, theme, fx + 0.35, fy, CONTENT_W - list_w - 1.2, 0.75,
                 str(f["value"]), size=30, bold=True, color=theme.c["white"])
        add_text(slide, theme, fx + 0.35, fy + 0.72, CONTENT_W - list_w - 1.2, 0.55,
                 f["head"], size=12.5, color=rgb("C9D6E4"), line_spacing=1.3)
        fy += 1.42


def render_quote_page(slide, theme, data, deck, page):
    set_bg(slide, theme.c["light"])
    add_text(slide, theme, MARGIN, 0.85, 2.5, 1.2, "“", size=64, bold=True,
             color=theme.c["accent"])
    add_text(slide, theme, MARGIN + 0.15, 2.35, CONTENT_W - 1.2, 2.4, data["quote"],
             size=30, bold=True, color=theme.c["primary"], line_spacing=1.45)
    add_rect(slide, theme, MARGIN + 0.15, 5.15, 0.9, 0.07, theme.c["accent"])
    add_text(slide, theme, MARGIN + 0.15, 5.4, CONTENT_W, 0.55, data["name"],
             size=17, bold=True, color=theme.c["text"])
    if data.get("role"):
        add_text(slide, theme, MARGIN + 0.15, 5.95, CONTENT_W, 0.5, data["role"],
                 size=14, color=theme.c["muted"])


def render_methodology(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    add_text(slide, theme, MARGIN, y + 0.1, 5.2, 1.3, str(data["n"]), size=64,
             bold=True, color=theme.c["primary"])
    add_text(slide, theme, MARGIN + 0.05, y + 1.5, 5.2, 0.6, data.get("n_label", "回答者数"),
             size=15, bold=True, color=theme.c["muted"])
    if data.get("body"):
        add_text(slide, theme, MARGIN + 0.05, y + 2.25, 4.9, 2.4, data["body"],
                 size=13.5, color=theme.c["text"], line_spacing=1.5)
    attrs = data["attributes"]
    ax = MARGIN + 5.9
    aw = CONTENT_W - 5.9
    row_h = min(1.15, (H - y - 1.0) / len(attrs))
    for i, a in enumerate(attrs):
        cy = y + 0.15 + i * row_h
        add_text(slide, theme, ax, cy, aw, 0.45, a["head"], size=15, bold=True,
                 color=theme.c["primary"])
        add_text(slide, theme, ax, cy + 0.48, aw, row_h - 0.55, a.get("body", ""),
                 size=13, color=theme.c["text"], line_spacing=1.35)


def render_findings_columns(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    cw = CONTENT_W / len(items)
    shades = [rgb("7FB069"), rgb("2E7D5B"), rgb("14532D"), rgb("3A3A3A"),
              rgb("8A8D93"), rgb("C9CDD2")]
    for i, it in enumerate(items):
        x = MARGIN + i * cw
        fill = shades[min(i, len(shades) - 1)]
        add_rect(slide, theme, x, y + 0.1, cw - 0.06, H - y - 1.15, fill)
        tc = theme.c["white"] if i < 4 else theme.c["text"]
        add_text(slide, theme, x + 0.28, y + 0.4, cw - 0.6, 1.0, str(i + 1),
                 size=44, bold=True, color=tc)
        add_text(slide, theme, x + 0.28, y + 1.55, cw - 0.6, 1.9, it["head"],
                 size=16, bold=True, color=tc, line_spacing=1.35)
        if it.get("body"):
            add_text(slide, theme, x + 0.28, H - 2.35, cw - 0.6, 1.2, it["body"],
                     size=12.5, color=tc, line_spacing=1.4)


def render_panel_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    panel_w = 4.0
    add_rect(slide, theme, MARGIN, y + 0.1, panel_w, H - y - 1.05, rgb("1A1A1A"))
    add_text(slide, theme, MARGIN + 0.35, y + 0.5, panel_w - 0.7, 2.6, data["claim"],
             size=20, bold=True, color=theme.c["white"], line_spacing=1.4)
    if data.get("claim_body"):
        add_text(slide, theme, MARGIN + 0.35, y + 3.3, panel_w - 0.7, 1.8,
                 data["claim_body"], size=13, color=rgb("C9CDD2"), line_spacing=1.45)
    chart_data = CategoryChartData()
    chart_data.categories = data["categories"]
    for s in data["series"]:
        chart_data.add_series(s["name"], s["values"])
    shape = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED, Inches(MARGIN + panel_w + 0.5), Inches(y + 0.15),
        Inches(CONTENT_W - panel_w - 0.5), Inches(H - y - 1.3), chart_data)
    chart = shape.chart
    chart.has_title = False
    chart.has_legend = len(data["series"]) > 1
    palette = [theme.c["accent"], rgb("9FB2C4"), theme.c["primary"]]
    for i, series in enumerate(chart.series):
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = palette[min(i, 2)]
    for axis in (chart.category_axis, chart.value_axis):
        axis.tick_labels.font.size = Pt(12)
        axis.tick_labels.font.name = theme.font
        axis.tick_labels.font.color.rgb = theme.c["muted"]
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.minimum_scale = 0


def render_at_a_glance(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    if data.get("deck"):
        add_text(slide, theme, MARGIN + 0.28, y, CONTENT_W - 0.6, 0.6, data["deck"],
                 size=16, color=theme.c["muted"], line_spacing=1.35)
        y += 0.75
    add_text(slide, theme, MARGIN, y + 0.1, 6, 0.5, "At a Glance", size=15,
             bold=True, color=theme.c["accent"])
    cy = y + 0.75
    for b in data["bullets"]:
        add_poly(slide, theme, [(MARGIN + 0.05, cy + 0.12), (MARGIN + 0.35, cy + 0.32),
                                (MARGIN + 0.05, cy + 0.52)], theme.c["accent"])
        add_text(slide, theme, MARGIN + 0.65, cy, CONTENT_W - 1.3, 0.55, b["head"],
                 size=18, bold=True, color=theme.c["text"], line_spacing=1.25)
        cy += 0.62
        if b.get("body"):
            add_text(slide, theme, MARGIN + 0.65, cy, CONTENT_W - 1.3, 0.6,
                     b["body"], size=13.5, color=theme.c["muted"], line_spacing=1.4)
            cy += 0.72
        cy += 0.22


def render_dumbbell(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"]
    vmax = max(max(r["from"], r["to"]) for r in rows) * 1.12
    label_w, chart_w = 3.4, CONTENT_W - 3.4 - 1.3
    row_h = min(0.92, (H - y - 1.6) / len(rows))
    for i, r in enumerate(rows):
        cy = y + 0.35 + i * row_h + row_h / 2
        add_text(slide, theme, MARGIN, cy - 0.32, label_w - 0.3, 0.65, r["head"],
                 size=14.5, bold=True, color=theme.c["text"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        x1 = MARGIN + label_w + chart_w * r["from"] / vmax
        x2 = MARGIN + label_w + chart_w * r["to"] / vmax
        add_line(slide, theme, x1, cy, x2, cy, rgb("B4C9DA"), width=5)
        add_circle(slide, theme, x1, cy, 0.3, rgb("9FB2C4"))
        add_circle(slide, theme, x2, cy, 0.36, theme.c["accent"])
        add_text(slide, theme, x2 + 0.32, cy - 0.3, 1.5, 0.6,
                 r.get("label", str(r["to"])), size=15, bold=True,
                 color=theme.c["accent"], anchor=MSO_ANCHOR.MIDDLE)
    if data.get("legend"):
        add_text(slide, theme, MARGIN + label_w, H - 1.15, chart_w, 0.4,
                 data["legend"], size=12, color=theme.c["muted"])


def render_effect_arrow(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    add_rect(slide, theme, MARGIN, y + 0.3, 4.6, H - y - 1.6, theme.c["light"],
             rounded=True)
    add_text(slide, theme, MARGIN + 0.35, y + 0.6, 3.9, 0.55, data["before_head"],
             size=17, bold=True, color=theme.c["primary"])
    bullet_block(slide, theme, MARGIN + 0.4, y + 1.35, 3.9, data["before"],
                 gap=0.14, head_size=14, body_size=12.5, head_h=0.42, body_h=0.45)
    ax = MARGIN + 4.95
    add_poly(slide, theme, [(ax, y + 1.7), (ax + 1.55, y + 1.7), (ax + 1.55, y + 1.25),
                            (ax + 2.45, y + 2.35), (ax + 1.55, y + 3.45),
                            (ax + 1.55, y + 3.0), (ax, y + 3.0)], theme.c["accent"])
    add_text(slide, theme, ax + 0.1, y + 2.05, 1.9, 0.7, data["effect"], size=24,
             bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
    rx = MARGIN + 7.8
    add_rect(slide, theme, rx, y + 0.3, CONTENT_W - 7.8, H - y - 1.6,
             theme.c["primary"], rounded=True)
    add_text(slide, theme, rx + 0.35, y + 0.6, CONTENT_W - 8.5, 0.55,
             data["after_head"], size=17, bold=True, color=theme.c["white"])
    bullet_block(slide, theme, rx + 0.4, y + 1.35, CONTENT_W - 8.6, data["after"],
                 gap=0.14, head_size=14, body_size=12.5, head_h=0.42, body_h=0.45,
                 head_color=theme.c["white"], body_color=rgb("C9D6E4"))


def render_expanding_circles(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    base_y = H - 1.55
    slot = CONTENT_W / len(items)
    dmax = min(3.4, slot - 0.4)
    for i, it in enumerate(items):
        d = dmax * (0.45 + 0.55 * (i + 1) / len(items))
        cx = MARGIN + slot * i + slot / 2
        cy = base_y - d / 2
        add_circle(slide, theme, cx, cy, d, _shades(theme, len(items))[::-1][i])
        add_text(slide, theme, cx - d / 2, cy - 0.45, d, 0.9, str(it["value"]),
                 size=22, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, cx - slot / 2 + 0.2, base_y + 0.12, slot - 0.4, 0.6,
                 it["head"], size=14, bold=True, color=theme.c["text"],
                 align=PP_ALIGN.CENTER, line_spacing=1.2)


def render_team_grid(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    members = data["members"]
    cols = data.get("cols", 4)
    gap = 0.35
    cw = (CONTENT_W - gap * (cols - 1)) / cols
    rows = (len(members) + cols - 1) // cols
    ch = (H - y - 1.1 - gap * (rows - 1)) / rows
    for i, m in enumerate(members):
        x = MARGIN + (i % cols) * (cw + gap)
        cy = y + 0.1 + (i // cols) * (ch + gap)
        add_rect(slide, theme, x, cy, cw, ch, theme.c["light"], rounded=True)
        add_circle(slide, theme, x + cw / 2, cy + 0.75, 1.05, theme.c["primary"])
        add_text(slide, theme, x + 0.2, cy + 1.42, cw - 0.4, 0.5, m["name"], size=16,
                 bold=True, color=theme.c["text"], align=PP_ALIGN.CENTER)
        if m.get("role"):
            add_text(slide, theme, x + 0.2, cy + 1.92, cw - 0.4, 0.45, m["role"],
                     size=12.5, bold=True, color=theme.c["accent"],
                     align=PP_ALIGN.CENTER)
        if m.get("body"):
            add_text(slide, theme, x + 0.3, cy + 2.4, cw - 0.6, ch - 2.55, m["body"],
                     size=12, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                     line_spacing=1.35)


def render_screenshot_guide(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    img_w = CONTENT_W * 0.58
    add_rect(slide, theme, MARGIN, y + 0.15, img_w, H - y - 1.25, rgb("E8ECF0"),
             rounded=True)
    add_text(slide, theme, MARGIN + 0.4, y + 0.5, img_w - 0.8, 0.6,
             data.get("image_label", "画面キャプチャ"), size=14, bold=True,
             color=theme.c["muted"], align=PP_ALIGN.CENTER)
    for a in data.get("annotations", []):
        ax = MARGIN + img_w * a.get("x", 0.1)
        ay = y + 0.15 + (H - y - 1.25) * a.get("y", 0.2)
        add_rect(slide, theme, ax, ay, img_w * a.get("w", 0.35), 0.75, None,
                 line=theme.c["accent"])
        add_text(slide, theme, ax, ay - 0.38, img_w * 0.6, 0.35, a["head"], size=12,
                 bold=True, color=theme.c["accent"])
    sx = MARGIN + img_w + 0.55
    steps = [{"head": f"Step {i + 1}　{s['head']}", "body": s.get("body", "")}
             for i, s in enumerate(data["steps"])]
    bullet_block(slide, theme, sx, y + 0.3, CONTENT_W - img_w - 0.55, steps,
                 gap=0.2, head_size=15, body_size=12.5, head_h=0.42, body_h=0.55)


def render_phase_detail(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    add_rect(slide, theme, MARGIN, y + 0.15, 3.1, H - y - 1.25, theme.c["accent"],
             rounded=True)
    add_text(slide, theme, MARGIN, y + 0.7, 3.1, 1.6, data["letter"], size=84,
             bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN + 0.25, y + 2.55, 2.6, 0.9, data["phase_head"],
             size=19, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
             line_spacing=1.25)
    if data.get("position"):
        add_text(slide, theme, MARGIN + 0.25, H - 1.75, 2.6, 0.5, data["position"],
                 size=13, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
    bx = MARGIN + 3.65
    if data.get("body"):
        add_text(slide, theme, bx, y + 0.3, CONTENT_W - 3.65, 1.5, data["body"],
                 size=15, color=theme.c["text"], line_spacing=1.55)
    bullet_block(slide, theme, bx, y + 2.0, CONTENT_W - 3.65, data.get("points", []),
                 gap=0.18, head_size=15.5, body_size=13, head_h=0.42, body_h=0.5)

# --- 蓄積のみ5種の実装（2026-12-07） ---

def render_metaphor(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    parts = data["parts"]
    kind = data.get("metaphor", "iceberg")
    shades = _shades(theme, max(len(parts), 3))
    anchors = []
    if kind == "stairs":
        n = len(parts)
        base_y = H - 1.15
        step_w = 5.6 / n
        for i in range(n):
            step_h = 0.85 + i * (3.4 / max(n - 1, 1))
            x = MARGIN + 0.3 + i * step_w
            add_rect(slide, theme, x, base_y - step_h, step_w - 0.08, step_h,
                     shades[len(shades) - 1 - i] if i < len(shades) else shades[-1])
            anchors.append((x + step_w / 2, base_y - step_h))
    elif kind == "road":
        pts = [(MARGIN + 0.4, H - 1.3), (2.4, H - 2.2), (1.7, H - 3.3),
               (3.4, H - 4.1), (5.6, y + 0.55)]
        for i in range(len(pts) - 1):
            add_line(slide, theme, pts[i][0], pts[i][1], pts[i + 1][0], pts[i + 1][1],
                     rgb("B4C9DA"), width=16)
        for i in range(len(parts)):
            t = i / max(len(parts) - 1, 1)
            seg = min(int(t * (len(pts) - 1)), len(pts) - 2)
            f = t * (len(pts) - 1) - seg
            ax = pts[seg][0] + (pts[seg + 1][0] - pts[seg][0]) * f
            ay = pts[seg][1] + (pts[seg + 1][1] - pts[seg][1]) * f
            anchors.append((ax, ay))
            add_circle(slide, theme, ax, ay, 0.34, theme.c["accent"])
    else:  # iceberg
        water_y = y + 1.55
        add_rect(slide, theme, MARGIN, water_y, 6.0, 0.035, theme.c["accent"])
        add_text(slide, theme, MARGIN, water_y - 0.42, 2.5, 0.35, "見えている部分",
                 size=11.5, bold=True, color=theme.c["muted"])
        add_poly(slide, theme, [(2.2, water_y), (3.35, y + 0.25), (4.5, water_y)],
                 theme.c["accent"])
        add_poly(slide, theme, [(1.55, water_y + 0.05), (5.2, water_y + 0.05),
                                (4.45, H - 1.05), (2.35, H - 1.05)],
                 shades[1])
        add_poly(slide, theme, [(2.35, H - 1.05), (4.45, H - 1.05),
                                (3.9, H - 0.92), (2.9, H - 0.92)], shades[0])
        n = len(parts)
        for i in range(n):
            if i == 0:
                anchors.append((3.35, y + 0.85))
            else:
                t = (i - 1) / max(n - 2, 1)
                anchors.append((3.4 + (0.5 if i % 2 else -0.5),
                                water_y + 0.75 + t * (H - water_y - 2.1)))
    # 右側ラベル＋引き出し線
    lx = 7.35
    row_h = min(1.28, (H - y - 1.0) / len(parts))
    for i, p in enumerate(parts):
        ly = y + 0.25 + i * row_h
        if i < len(anchors):
            add_line(slide, theme, anchors[i][0], anchors[i][1], lx - 0.18, ly + 0.28,
                     rgb("9FB2C4"), width=1.1)
            add_circle(slide, theme, anchors[i][0], anchors[i][1], 0.16,
                       theme.c["white"])
        add_text(slide, theme, lx, ly, CONTENT_W - (lx - MARGIN), 0.45, p["label"],
                 size=16.5, bold=True, color=theme.c["primary"])
        if p.get("body"):
            add_text(slide, theme, lx, ly + 0.44, CONTENT_W - (lx - MARGIN), row_h - 0.45,
                     p["body"], size=12.5, color=theme.c["muted"], line_spacing=1.3)


def render_experience_curve(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    pts = sorted(data["points"], key=lambda p: p["x"])
    x0, x1 = MARGIN + 1.05, W - MARGIN - 2.6
    y0, y1 = y + 0.55, H - 1.55  # y0=上, y1=下
    lx_min = math.floor(math.log2(min(p["x"] for p in pts)))
    lx_max = math.ceil(math.log2(max(p["x"] for p in pts)))
    ly_min = math.floor(math.log2(min(p["y"] for p in pts)))
    ly_max = math.ceil(math.log2(max(p["y"] for p in pts)))
    if lx_max == lx_min:
        lx_max += 1
    if ly_max == ly_min:
        ly_max += 1

    def px(v):
        return x0 + (math.log2(v) - lx_min) / (lx_max - lx_min) * (x1 - x0)

    def py(v):
        return y1 - (math.log2(v) - ly_min) / (ly_max - ly_min) * (y1 - y0)

    # グリッド（2倍刻み＝等間隔が経験曲線の見せ方）
    for e in range(lx_min, lx_max + 1):
        gx = px(2 ** e)
        add_line(slide, theme, gx, y0, gx, y1, rgb("D7E3EE"), width=1)
        add_text(slide, theme, gx - 0.55, y1 + 0.12, 1.1, 0.32, f"{2 ** e:,}",
                 size=11, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    for e in range(ly_min, ly_max + 1):
        gy = py(2 ** e)
        add_line(slide, theme, x0, gy, x1, gy, rgb("D7E3EE"), width=1)
        add_text(slide, theme, x0 - 1.0, gy - 0.16, 0.9, 0.32, f"{2 ** e:,}",
                 size=11, color=theme.c["muted"], align=PP_ALIGN.RIGHT)
    add_line(slide, theme, x0, y1, x1, y1, theme.c["muted"], width=1.5)
    add_line(slide, theme, x0, y0, x0, y1, theme.c["muted"], width=1.5)
    add_text(slide, theme, x0, y1 + 0.48, x1 - x0, 0.35,
             data.get("x_label", "累積生産量（両対数）"), size=12, bold=True,
             color=theme.c["primary"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN, y0 - 0.42, 4.5, 0.35,
             data.get("y_label", "単位コスト（両対数）"), size=12, bold=True,
             color=theme.c["primary"])
    # 回帰直線（対数空間）
    xs = [math.log2(p["x"]) for p in pts]
    ys = [math.log2(p["y"]) for p in pts]
    mx, my = sum(xs) / len(xs), sum(ys) / len(ys)
    denom = sum((v - mx) ** 2 for v in xs) or 1
    slope = sum((a - mx) * (b - my) for a, b in zip(xs, ys)) / denom
    add_line(slide, theme, px(2 ** lx_min), py(2 ** (my + slope * (lx_min - mx))),
             px(2 ** lx_max), py(2 ** (my + slope * (lx_max - mx))),
             theme.c["accent"], width=2.75)
    for p in pts:
        add_circle(slide, theme, px(p["x"]), py(p["y"]), 0.19, theme.c["primary"])
        if p.get("label"):
            add_text(slide, theme, px(p["x"]) - 0.8, py(p["y"]) - 0.52, 1.6, 0.35,
                     p["label"], size=11.5, bold=True, color=theme.c["primary"],
                     align=PP_ALIGN.CENTER)
    rate = (1 - 2 ** slope) * 100
    bx = W - MARGIN - 2.35
    add_rect(slide, theme, bx, y + 0.55, 2.35, 1.85, theme.c["light"], rounded=True)
    add_text(slide, theme, bx + 0.22, y + 0.75, 1.95, 0.4, "習熟率", size=12.5,
             bold=True, color=theme.c["muted"])
    add_text(slide, theme, bx + 0.22, y + 1.1, 1.95, 0.65, f"−{rate:.0f}%",
             size=30, bold=True, color=theme.c["primary"])
    add_text(slide, theme, bx + 0.22, y + 1.82, 1.95, 0.5,
             "累積量が2倍になる\nたびの単価低下", size=11,
             color=theme.c["muted"], line_spacing=1.25)


def render_concentric_roadmap(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    phases = data["phases"]
    cx, cy = 3.55, y + 2.62
    radii = [0.85, 1.55, 2.25, 2.85]
    shades = [rgb("D7E3EE"), rgb("87A9C4"), rgb("35648F"), theme.c["primary"]]
    # 外側から描く
    for i in reversed(range(len(phases))):
        r = radii[min(i, len(radii) - 1)]
        add_circle(slide, theme, cx, cy, r * 2, shades[min(i, len(shades) - 1)])
    for i, ph in enumerate(phases):
        r = radii[min(i, len(radii) - 1)]
        ly = cy - r + 0.16
        tcol = theme.c["primary"] if i == 0 else theme.c["white"]
        add_text(slide, theme, cx - 1.15, ly, 2.3, 0.4, ph["when"], size=13,
                 bold=True, color=tcol, align=PP_ALIGN.CENTER)
    items = [{"head": f"{ph['when']}｜{ph['head']}",
              "body": "／".join(ph.get("bullets", []))} for ph in phases]
    bullet_block(slide, theme, 7.15, y + 0.45, CONTENT_W - 6.55, items, gap=0.3,
                 head_size=16, body_size=12.5, head_h=0.42, body_h=0.75)


def render_growth_curve_roadmap(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    phases = data["phases"]
    x0, x1 = MARGIN + 0.35, W - MARGIN - 0.35
    base_y, top_y = H - 1.35, y + 2.05
    # 成長曲線（指数カーブを折れ線で）
    curve = []
    for i in range(41):
        t = i / 40
        curve.append((x0 + t * (x1 - x0),
                      base_y - (math.exp(2.2 * t) - 1) / (math.exp(2.2) - 1) * (base_y - top_y)))
    for i in range(len(curve) - 1):
        add_line(slide, theme, curve[i][0], curve[i][1], curve[i + 1][0],
                 curve[i + 1][1], theme.c["accent"], width=3.5)
    add_line(slide, theme, x0, base_y, x1, base_y, rgb("9FB2C4"), width=1.5)
    n = len(phases)
    col_w = (x1 - x0) / n
    for i, ph in enumerate(phases):
        t = (i + 0.5) / n
        mx = x0 + t * (x1 - x0)
        my = base_y - (math.exp(2.2 * t) - 1) / (math.exp(2.2) - 1) * (base_y - top_y)
        add_circle(slide, theme, mx, my, 0.3, theme.c["primary"])
        add_text(slide, theme, mx - 0.15, my - 0.17, 0.3, 0.34, str(i + 1), size=13,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        card_x = x0 + i * col_w + 0.12
        card_y = y + 0.1
        add_line(slide, theme, mx, my - 0.2, card_x + col_w / 2 - 0.12, card_y + 1.62,
                 rgb("9FB2C4"), width=1.1, dash="dash")
        add_rect(slide, theme, card_x, card_y, col_w - 0.24, 1.62, theme.c["light"],
                 rounded=True)
        add_text(slide, theme, card_x + 0.2, card_y + 0.13, col_w - 0.64, 0.35,
                 ph["when"], size=12.5, bold=True, color=theme.c["accent"])
        add_text(slide, theme, card_x + 0.2, card_y + 0.47, col_w - 0.64, 0.5,
                 ph["head"], size=15.5, bold=True, color=theme.c["primary"],
                 line_spacing=1.15)
        if ph.get("bullets"):
            add_text(slide, theme, card_x + 0.2, card_y + 0.98, col_w - 0.64, 0.6,
                     "\n".join(f"・{b}" for b in ph["bullets"][:2]), size=11.5,
                     color=theme.c["muted"], line_spacing=1.3)


def render_growth_arrow(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    phases = data["phases"]
    n = len(phases)
    # 背景の上向き矢印
    add_line(slide, theme, 2.3, H - 1.0, 10.9, y + 0.95, rgb("D7E3EE"), width=34)
    add_poly(slide, theme,
             [(10.35, y + 0.25), (12.15, y + 0.55), (11.15, y + 2.15)],
             rgb("D7E3EE"))
    shades = _shades(theme, n)
    row_h = min(1.32, (H - y - 1.35) / n)
    for i, ph in enumerate(phases):
        # 下から上へ積層（i=0 が最下段）
        ry = H - 1.2 - (i + 1) * row_h
        rx = MARGIN + 0.5 + i * 1.55
        rw = 6.9 - i * 0.55
        add_rect(slide, theme, rx, ry, rw, row_h - 0.16,
                 shades[n - 1 - i], rounded=True)
        tcol = theme.c["white"] if i >= n - 2 else theme.c["primary"]
        add_text(slide, theme, rx + 0.28, ry + 0.14, 1.9, row_h - 0.3, ph["when"],
                 size=15, bold=True, color=tcol, anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.15)
        add_text(slide, theme, rx + 2.25, ry + 0.14, rw - 2.5, row_h - 0.3,
                 ph.get("body", ph.get("head", "")), size=13.5, color=tcol,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.3)


# --- @taku_ppt 2025-02〜06 分類からの新型（2026-12-07） ---

def render_decision_flow(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    steps = data["steps"]
    cx = 4.6
    top = y + 0.15
    avail = H - top - 1.0
    row_h = avail / (len(steps) + 1)
    # 開始
    sp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 1.15), Inches(top),
                                Inches(2.3), Inches(row_h * 0.72))
    sp.fill.solid(); sp.fill.fore_color.rgb = theme.c["primary"]
    sp.line.fill.background(); sp.shadow.inherit = False
    add_text(slide, theme, cx - 1.15, top, 2.3, row_h * 0.72, data.get("start", "判定開始"),
             size=14.5, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    tones = {"bad": rgb("C0392B"), "good": theme.c["accent"], "neutral": theme.c["muted"]}
    for i, st in enumerate(steps):
        dy = top + (i + 1) * row_h
        prev_y = top + i * row_h + row_h * 0.72
        add_line(slide, theme, cx, prev_y, cx, dy, theme.c["muted"], width=1.75, arrow=True)
        if i:
            add_text(slide, theme, cx + 0.14, prev_y + 0.02, 0.9, 0.32,
                     steps[i - 1].get("continue_label", "YES"), size=11.5, bold=True,
                     color=theme.c["accent"])
        dh = row_h * 0.78
        add_poly(slide, theme, [(cx, dy), (cx + 2.05, dy + dh / 2), (cx, dy + dh),
                                (cx - 2.05, dy + dh / 2)], theme.c["light"],
                 line=theme.c["primary"])
        add_text(slide, theme, cx - 1.55, dy + dh / 2 - 0.42, 3.1, 0.85, st["question"],
                 size=13.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        if st.get("exit"):
            ex = st["exit"]
            bx = 8.55
            add_line(slide, theme, cx + 2.05, dy + dh / 2, bx, dy + dh / 2,
                     theme.c["muted"], width=1.75, arrow=True)
            add_text(slide, theme, cx + 2.2, dy + dh / 2 - 0.38, 0.9, 0.32,
                     ex.get("label", "NO"), size=11.5, bold=True, color=tones.get(ex.get("tone"), theme.c["muted"]))
            col = tones.get(ex.get("tone"), theme.c["muted"])
            add_rect(slide, theme, bx, dy + dh / 2 - 0.34, 3.55, 0.68, theme.c["white"],
                     rounded=True, line=col)
            add_text(slide, theme, bx + 0.15, dy + dh / 2 - 0.34, 3.25, 0.68, ex["result"],
                     size=14, bold=True, color=col, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
    if data.get("final"):
        fy = top + (len(steps) + 1) * row_h - row_h * 0.28
        add_line(slide, theme, cx, top + len(steps) * row_h + row_h * 0.78, cx, fy,
                 theme.c["muted"], width=1.75, arrow=True)
        add_text(slide, theme, cx + 0.14, fy - 0.62, 0.9, 0.32,
                 steps[-1].get("continue_label", "YES"), size=11.5, bold=True,
                 color=theme.c["accent"])
        add_rect(slide, theme, cx - 1.5, fy, 3.0, 0.62, theme.c["accent"], rounded=True)
        add_text(slide, theme, cx - 1.5, fy, 3.0, 0.62, data["final"], size=14.5,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)


def render_do_dont_flow(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    rows = data["rows"][:2]
    axis_y = y + 2.55
    # 中央の太い軸矢印
    add_line(slide, theme, MARGIN + 2.2, axis_y, W - MARGIN - 0.7, axis_y,
             rgb("B4C9DA"), width=20)
    add_poly(slide, theme, [(W - MARGIN - 0.85, axis_y - 0.42),
                            (W - MARGIN - 0.1, axis_y),
                            (W - MARGIN - 0.85, axis_y + 0.42)], rgb("B4C9DA"))
    if data.get("axis_label"):
        add_text(slide, theme, MARGIN + 2.2, axis_y - 0.24, 4.5, 0.45,
                 data["axis_label"], size=13, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE)
    fills = [theme.c["accent"], rgb("C9D6E4")]
    tcols = [theme.c["white"], theme.c["primary"]]
    for r, row in enumerate(rows):
        ry = axis_y - 2.05 if r == 0 else axis_y + 0.75
        add_rect(slide, theme, MARGIN, ry + 0.18, 1.95, 0.95, fills[r], rounded=True)
        add_text(slide, theme, MARGIN + 0.1, ry + 0.18, 1.75, 0.95, row["label"],
                 size=16, bold=True, color=tcols[r], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        steps = row["steps"]
        sx = MARGIN + 2.35
        sw = (W - MARGIN - sx - 0.55 * (len(steps) - 1)) / len(steps)
        for i, st in enumerate(steps):
            x = sx + i * (sw + 0.55)
            add_rect(slide, theme, x, ry, sw, 1.3, theme.c["light"] if r else rgb("E4F2F3"),
                     rounded=True)
            add_text(slide, theme, x + 0.18, ry + 0.14, sw - 0.36, 1.05, st,
                     size=15, bold=True, color=theme.c["primary"],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25)
            if i < len(steps) - 1:
                add_text(slide, theme, x + sw + 0.02, ry + 0.42, 0.5, 0.45, "→",
                         size=20, bold=True, color=theme.c["muted"],
                         align=PP_ALIGN.CENTER)


def render_issue_evidence(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    issues = data["issues"]
    stats = data["stats"]
    lw = CONTENT_W * 0.62
    bullet_block(slide, theme, MARGIN, y + 0.3, lw, issues, gap=0.42,
                 head_size=17, body_size=13.5, head_h=0.48, body_h=0.85)
    sx = MARGIN + lw + 0.55
    sw = CONTENT_W - lw - 0.55
    card_h = min(1.72, (H - y - 1.15) / len(stats))
    for i, st in enumerate(stats):
        cy = y + 0.25 + i * card_h
        add_rect(slide, theme, sx, cy, sw, card_h - 0.22, theme.c["light"], rounded=True)
        add_text(slide, theme, sx + 0.28, cy + 0.16, sw - 0.56, 0.4, st["label"],
                 size=13, bold=True, color=theme.c["muted"])
        add_text(slide, theme, sx + 0.28, cy + 0.52, sw - 0.56, 0.75, st["value"],
                 size=32, bold=True, color=theme.c["primary"])
        if st.get("note"):
            add_text(slide, theme, sx + 0.28, cy + card_h - 0.62, sw - 0.56, 0.4,
                     st["note"], size=11.5, color=theme.c["muted"])


def render_question_page(slide, theme, data, deck, page):
    add_rect(slide, theme, 0, 0, W, H, theme.c["primary"])
    add_text(slide, theme, W - 5.6, 0.1, 5.2, 6.5, "?", size=300, bold=True,
             color=rgb("1D4A73"), align=PP_ALIGN.CENTER)
    if data.get("section"):
        add_text(slide, theme, MARGIN + 0.3, 0.85, 6, 0.4, f"■ {data['section']}",
                 size=12, bold=True, color=rgb("87A9C4"))
    add_text(slide, theme, MARGIN + 0.3, 2.15, 3.2, 0.5, data.get("label", "Question"),
             size=16, bold=True, color=theme.c["accent"])
    add_rect(slide, theme, MARGIN + 0.3, 2.72, 0.85, 0.05, theme.c["accent"])
    add_text(slide, theme, MARGIN + 0.3, 3.05, 8.6, 2.4, data["question"], size=34,
             bold=True, color=theme.c["white"], line_spacing=1.35)


def render_allocation_donuts(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    items = data["items"]
    n = len(items)
    col_w = CONTENT_W / n
    cy = y + 2.15
    d = min(2.5, col_w - 0.7)
    shades = _shades(theme, n)
    for i, it in enumerate(items):
        cx = MARGIN + col_w * i + col_w / 2
        pct = max(0.0, min(100.0, float(it["pct"])))
        # 背景リング＋割合アーク（ドーナツ）
        add_circle(slide, theme, cx, cy, d, rgb("D7E3EE"))
        if pct > 0:
            pts = [(cx, cy)] + _arc_points(cx, cy, d / 2, -90, -90 + pct / 100 * 360, steps=48)
            add_poly(slide, theme, pts, shades[i])
        add_circle(slide, theme, cx, cy, d * 0.62, theme.c["white"])
        add_text(slide, theme, cx - d / 2, cy - 0.42, d, 0.85, f"{pct:g}%",
                 size=27, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, cx - col_w / 2 + 0.25, cy + d / 2 + 0.3, col_w - 0.5, 0.5,
                 it["label"], size=16, bold=True, color=theme.c["primary"],
                 align=PP_ALIGN.CENTER, line_spacing=1.15)
        if it.get("body"):
            add_text(slide, theme, cx - col_w / 2 + 0.3, cy + d / 2 + 0.85, col_w - 0.6,
                     0.95, it["body"], size=12, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.3)
        if i < n - 1:
            add_text(slide, theme, MARGIN + col_w * (i + 1) - 0.28, cy - 0.3, 0.56, 0.6,
                     "→", size=22, bold=True, color=theme.c["muted"],
                     align=PP_ALIGN.CENTER)


# --- 自由描画（型に当てはめない核の1枚用、2026-12-07） ---

def render_freeform(slide, theme, data, deck, page):
    """shapes: [{kind: rect|circle|text|line|arrow, x,y,w,h, text, fill, color, size, bold, align, x2,y2}]
    座標はインチ。色はテーマキー名（primary/accent/light/muted/white/text）かHEX。
    核になる概念図は型に当てはめず、内容から図を設計してここに描く。"""
    y = header(slide, theme, data)

    def col(v, default=None):
        if v is None:
            return default
        return theme.c.get(v) or rgb(v)

    for sh in data["shapes"]:
        kind = sh["kind"]
        if kind in ("line", "arrow"):
            add_line(slide, theme, sh["x"], sh["y"], sh["x2"], sh["y2"],
                     col(sh.get("color"), theme.c["muted"]),
                     width=sh.get("width", 1.75), dash=sh.get("dash"),
                     arrow=(kind == "arrow"))
            continue
        x, yy, w, h = sh["x"], sh["y"], sh.get("w", 1), sh.get("h", 0.5)
        if kind == "rect":
            add_rect(slide, theme, x, yy, w, h, col(sh.get("fill"), theme.c["light"]),
                     rounded=sh.get("rounded", True),
                     line=col(sh.get("line")))
        elif kind == "circle":
            add_circle(slide, theme, x + w / 2, yy + h / 2, min(w, h),
                       col(sh.get("fill"), theme.c["accent"]))
        if sh.get("text"):
            align = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                     "right": PP_ALIGN.RIGHT}.get(sh.get("align", "center"), PP_ALIGN.CENTER)
            add_text(slide, theme, x + 0.08, yy, w - 0.16, h, sh["text"],
                     size=sh.get("size", 14), bold=sh.get("bold", False),
                     color=col(sh.get("color"), theme.c["text"]),
                     align=align, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


# --- コンサル任意機能: 構図・Ghost・新型 ---------------------------------

def _value_of(item, default=0):
    if isinstance(item, dict):
        return item.get("value", default)
    return item if isinstance(item, (int, float)) else default


def _display_of(item):
    if isinstance(item, dict):
        return str(item.get("display") or item.get("label") or item.get("value", ""))
    return str(item)


def render_bar_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    columns = data["columns"]  # [{head, unit?, low_is_better?}]
    rows = data["rows"]        # [{head, cells:[数値|{value,display}], highlight?, note?}]
    label_w = data.get("label_w", 3.0)
    note_w = 2.2 if any(r.get("note") for r in rows) else 0
    col_w = (CONTENT_W - label_w - note_w) / len(columns)
    add_text(slide, theme, MARGIN, y + 0.05, label_w - 0.2, 0.45,
             data.get("label_head", "項目"), size=13, bold=True, color=theme.c["muted"])
    for j, col in enumerate(columns):
        x = MARGIN + label_w + j * col_w
        add_text(slide, theme, x + 0.15, y + 0.05, col_w - 0.3, 0.45,
                 col["head"] + (f"（{col['unit']}）" if col.get("unit") else ""),
                 size=13.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
    maxima = []
    for j in range(len(columns)):
        vals = [abs(_value_of(r["cells"][j])) for r in rows if j < len(r.get("cells", []))]
        maxima.append(max(vals) or 1)
    row_h = min(1.18, (H - y - 1.35) / max(len(rows), 1))
    for i, row in enumerate(rows):
        cy = y + 0.62 + i * row_h
        if row.get("highlight"):
            add_rect(slide, theme, MARGIN - 0.08, cy - 0.04, CONTENT_W + 0.16,
                     row_h - 0.08, theme.c["light"])
        add_text(slide, theme, MARGIN, cy, label_w - 0.25, row_h - 0.1, row["head"],
                 size=14, bold=True,
                 color=theme.c["accent"] if row.get("highlight") else theme.c["text"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        for j, cell in enumerate(row.get("cells", [])):
            x = MARGIN + label_w + j * col_w
            value = _value_of(cell)
            bar_w = max(0.04, (col_w - 1.15) * abs(value) / maxima[j])
            add_rect(slide, theme, x + 0.15, cy + row_h / 2 - 0.17, bar_w, 0.34,
                     theme.c["accent"] if row.get("highlight") else theme.c["primary"])
            add_text(slide, theme, x + 0.22 + bar_w, cy, 1.0, row_h - 0.1,
                     _display_of(cell), size=13, bold=True, color=theme.c["text"],
                     anchor=MSO_ANCHOR.MIDDLE)
        if note_w and row.get("note"):
            add_text(slide, theme, W - MARGIN - note_w + 0.15, cy, note_w - 0.2,
                     row_h - 0.1, row["note"], size=12, color=theme.c["muted"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        add_rect(slide, theme, MARGIN, cy + row_h - 0.05, CONTENT_W, 0.012, theme.c["light"])


def render_calculation_bridge(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    terms = data["terms"]  # [{label, value/display, caption?, op?}] opはその項の前
    gap = 0.62
    card_w = (CONTENT_W - gap * (len(terms) - 1)) / len(terms)
    for i, term in enumerate(terms):
        x = MARGIN + i * (card_w + gap)
        if i:
            add_text(slide, theme, x - gap, y + 0.95, gap, 0.7, term.get("op", "×"),
                     size=28, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER)
        is_result = i == len(terms) - 1
        add_rect(slide, theme, x, y + 0.35, card_w, 2.05,
                 theme.c["primary"] if is_result else theme.c["light"], rounded=True)
        add_text(slide, theme, x + 0.18, y + 0.55, card_w - 0.36, 0.55, term["label"],
                 size=13.5, bold=True,
                 color=theme.c["white"] if is_result else theme.c["muted"],
                 align=PP_ALIGN.CENTER, line_spacing=1.15)
        add_text(slide, theme, x + 0.12, y + 1.12, card_w - 0.24, 0.75,
                 _display_of(term), size=27, bold=True,
                 color=theme.c["white"] if is_result else theme.c["primary"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        if term.get("caption"):
            add_text(slide, theme, x + 0.18, y + 1.88, card_w - 0.36, 0.45,
                     term["caption"], size=11.5,
                     color=theme.c["white"] if is_result else theme.c["muted"],
                     align=PP_ALIGN.CENTER, line_spacing=1.15)
    assumptions = data.get("assumptions", [])
    if assumptions:
        ay = y + 2.85
        add_text(slide, theme, MARGIN, ay, CONTENT_W, 0.45,
                 data.get("assumptions_head", "この推定が置いている前提"),
                 size=16, bold=True, color=theme.c["accent"])
        bullet_block(slide, theme, MARGIN, ay + 0.55, CONTENT_W - 0.4, assumptions,
                     gap=0.12, head_size=14.5, body_size=12.5, head_h=0.38, body_h=0.42)


def render_estimate_model(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    drivers = data["drivers"]  # [{head, value/display, basis, low, high}]
    left_w = CONTENT_W * 0.52
    add_text(slide, theme, MARGIN, y + 0.05, left_w, 0.45,
             data.get("drivers_head", "前提と根拠"), size=16, bold=True, color=theme.c["accent"])
    row_h = min(0.92, (H - y - 1.75) / max(len(drivers), 1))
    for i, driver in enumerate(drivers):
        cy = y + 0.62 + i * row_h
        add_rect(slide, theme, MARGIN, cy, left_w, row_h - 0.14,
                 theme.c["light"] if i % 2 == 0 else theme.c["white"], rounded=True)
        add_text(slide, theme, MARGIN + 0.22, cy + 0.08, left_w - 2.0, 0.42,
                 driver["head"], size=14.5, bold=True, color=theme.c["primary"])
        add_text(slide, theme, MARGIN + left_w - 1.75, cy + 0.05, 1.5, 0.45,
                 _display_of(driver), size=16, bold=True, color=theme.c["accent"],
                 align=PP_ALIGN.RIGHT)
        add_text(slide, theme, MARGIN + 0.22, cy + 0.48, left_w - 0.44, 0.38,
                 driver.get("basis", ""), size=11.5, color=theme.c["muted"])
    result = data.get("result") or {}
    if result:
        ry = y + 0.62 + len(drivers) * row_h + 0.08
        add_rect(slide, theme, MARGIN, ry, left_w, 0.78, theme.c["primary"], rounded=True)
        add_text(slide, theme, MARGIN + 0.25, ry, left_w - 2.2, 0.78,
                 result.get("label", "結果"), size=15, bold=True, color=theme.c["white"],
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + left_w - 2.0, ry, 1.75, 0.78,
                 _display_of(result), size=22, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    # 右: 感度トルネード（low/highは結果への影響値）
    rx = MARGIN + left_w + 0.55
    rw = CONTENT_W - left_w - 0.55
    add_text(slide, theme, rx, y + 0.05, rw, 0.45,
             data.get("sensitivity_head", "結果を動かす前提"), size=16, bold=True,
             color=theme.c["accent"])
    base = data.get("base", _value_of(result))
    vals = [base] + [d.get("low", base) for d in drivers] + [d.get("high", base) for d in drivers]
    lo, hi = min(vals), max(vals)
    pad = (hi - lo) * 0.1 or 1
    lo, hi = lo - pad, hi + pad

    def xx(v):
        return rx + 1.55 + (v - lo) / (hi - lo) * (rw - 2.15)

    for i, driver in enumerate(drivers):
        cy = y + 0.72 + i * row_h
        add_text(slide, theme, rx, cy, 1.45, row_h - 0.12, driver["head"], size=12,
                 bold=True, color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
        x1, x2, bx = xx(driver.get("low", base)), xx(driver.get("high", base)), xx(base)
        add_rect(slide, theme, min(x1, bx), cy + 0.12, abs(bx - x1), 0.42, rgb("A9C3DC"))
        add_rect(slide, theme, min(bx, x2), cy + 0.12, abs(x2 - bx), 0.42, theme.c["primary"])
        add_text(slide, theme, x1 - 0.75, cy + 0.08, 0.68, 0.42, f"{driver.get('low', base):g}",
                 size=11, bold=True, color=theme.c["muted"], align=PP_ALIGN.RIGHT)
        add_text(slide, theme, x2 + 0.07, cy + 0.08, 0.68, 0.42, f"{driver.get('high', base):g}",
                 size=11, bold=True, color=theme.c["primary"])
    add_line(slide, theme, xx(base), y + 0.58, xx(base),
             y + 0.72 + len(drivers) * row_h, theme.c["accent"], width=2)
    add_text(slide, theme, xx(base) - 1, y + 0.72 + len(drivers) * row_h + 0.05, 2, 0.4,
             f"基準 {base:g}", size=12, bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)


def render_initiative_one_pager(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    left_w = CONTENT_W * 0.34
    add_rect(slide, theme, MARGIN, y + 0.15, left_w, H - y - 1.25, theme.c["primary"], rounded=True)
    add_text(slide, theme, MARGIN + 0.35, y + 0.45, left_w - 0.7, 0.5,
             data.get("code", "施策"), size=15, bold=True, color=theme.c["accent2"])
    add_text(slide, theme, MARGIN + 0.35, y + 0.95, left_w - 0.7, 1.25, data["aim"],
             size=21, bold=True, color=theme.c["white"], line_spacing=1.3)
    if data.get("impact"):
        add_rect(slide, theme, MARGIN + 0.35, H - 2.25, left_w - 0.7, 0.85,
                 theme.c["accent"], rounded=True)
        add_text(slide, theme, MARGIN + 0.5, H - 2.25, left_w - 1.0, 0.85,
                 data["impact"], size=17, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
    rx = MARGIN + left_w + 0.55
    rw = CONTENT_W - left_w - 0.55
    rows = data["rows"]  # [{head, body?, result?, owner?, timing?}]
    row_h = min(1.08, (H - y - 1.35) / max(len(rows), 1))
    for i, row in enumerate(rows):
        cy = y + 0.15 + i * row_h
        add_circle(slide, theme, rx + 0.28, cy + 0.34, 0.52, theme.c["accent"])
        add_text(slide, theme, rx + 0.02, cy + 0.12, 0.52, 0.44, str(i + 1), size=16,
                 bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
        add_text(slide, theme, rx + 0.75, cy, rw - 2.85, 0.48, row["head"], size=16,
                 bold=True, color=theme.c["primary"], line_spacing=1.15)
        if row.get("body"):
            add_text(slide, theme, rx + 0.75, cy + 0.48, rw - 2.85, row_h - 0.52,
                     row["body"], size=12.5, color=theme.c["muted"], line_spacing=1.25)
        meta = " / ".join(x for x in [row.get("result"), row.get("owner"), row.get("timing")] if x)
        if meta:
            add_rect(slide, theme, rx + rw - 2.0, cy + 0.05, 2.0, row_h - 0.22,
                     theme.c["light"], rounded=True)
            add_text(slide, theme, rx + rw - 1.82, cy + 0.05, 1.64, row_h - 0.22, meta,
                     size=12.5, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.25)
        add_rect(slide, theme, rx + 0.75, cy + row_h - 0.08, rw - 0.75, 0.012, theme.c["light"])


def render_org_chart(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    nodes = data["nodes"]  # [{id,label,sub?,parent?,status?,count?}]
    by_id = {n["id"]: n for n in nodes}
    children = {}
    roots = []
    for node in nodes:
        if node.get("parent") and node["parent"] in by_id:
            children.setdefault(node["parent"], []).append(node)
        else:
            roots.append(node)
    levels = []

    def walk(node, depth):
        while len(levels) <= depth:
            levels.append([])
        levels[depth].append(node)
        for child in children.get(node["id"], []):
            walk(child, depth + 1)

    for root in roots:
        walk(root, 0)
    chart_w = CONTENT_W - (3.0 if data.get("roles") else 0)
    level_h = min(1.28, (H - y - 1.15) / max(len(levels), 1))
    positions = {}
    for depth, level in enumerate(levels):
        box_w = min(2.65, (chart_w - 0.25 * (len(level) - 1)) / max(len(level), 1))
        total_w = box_w * len(level) + 0.25 * (len(level) - 1)
        start_x = MARGIN + (chart_w - total_w) / 2
        cy = y + 0.2 + depth * level_h
        for i, node in enumerate(level):
            x = start_x + i * (box_w + 0.25)
            positions[node["id"]] = (x + box_w / 2, cy, box_w)
            status = node.get("status")
            fill = theme.c["accent"] if status == "new" else \
                theme.c["primary"] if depth == 0 else theme.c["light"]
            add_rect(slide, theme, x, cy, box_w, level_h - 0.38, fill, rounded=True)
            text_color = theme.c["white"] if fill != theme.c["light"] else theme.c["primary"]
            label = node["label"] + (f" ×{node['count']}" if node.get("count") else "")
            add_text(slide, theme, x + 0.15, cy + 0.08, box_w - 0.3, 0.48, label,
                     size=15, bold=True, color=text_color, align=PP_ALIGN.CENTER,
                     line_spacing=1.1)
            if node.get("sub") or status:
                add_text(slide, theme, x + 0.15, cy + 0.56, box_w - 0.3, 0.38,
                         node.get("sub") or ("新設" if status == "new" else "変更"),
                         size=11.5, color=text_color, align=PP_ALIGN.CENTER)
    for node in nodes:
        parent = node.get("parent")
        if parent in positions and node["id"] in positions:
            px, py, _ = positions[parent]
            cx, cy, _ = positions[node["id"]]
            mid_y = py + level_h - 0.38 + (cy - (py + level_h - 0.38)) / 2
            add_line(slide, theme, px, py + level_h - 0.38, px, mid_y, theme.c["muted"])
            add_line(slide, theme, px, mid_y, cx, mid_y, theme.c["muted"])
            add_line(slide, theme, cx, mid_y, cx, cy, theme.c["muted"])
    if data.get("roles"):
        rx = W - MARGIN - 2.75
        add_rect(slide, theme, rx, y + 0.2, 2.75, H - y - 1.35, theme.c["light"], rounded=True)
        add_text(slide, theme, rx + 0.25, y + 0.45, 2.25, 0.45, "主な役割", size=15,
                 bold=True, color=theme.c["accent"])
        bullet_block(slide, theme, rx + 0.25, y + 1.0, 2.3, data["roles"], gap=0.16,
                     head_size=13.5, body_size=11.5, head_h=0.36, body_h=0.42)


def render_landscape(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    segments = data["segments"]  # [{label, items:[], note?}]
    marked = set(data.get("marked", []))
    gap = 0.24
    col_w = (CONTENT_W - gap * (len(segments) - 1)) / len(segments)
    for i, segment in enumerate(segments):
        x = MARGIN + i * (col_w + gap)
        add_rect(slide, theme, x, y + 0.15, col_w, 0.68, theme.c["primary"], rounded=True)
        add_text(slide, theme, x + 0.15, y + 0.15, col_w - 0.3, 0.68, segment["label"],
                 size=15, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
        cy = y + 1.02
        for item in segment.get("items", [])[:12]:
            is_us = item == data.get("us")
            is_marked = item in marked
            add_rect(slide, theme, x, cy, col_w, 0.43,
                     theme.c["accent"] if is_us else theme.c["light"] if is_marked else theme.c["white"],
                     rounded=True,
                     line=theme.c["accent"] if is_marked and not is_us else rgb("D7E3EE"))
            add_text(slide, theme, x + 0.12, cy, col_w - 0.24, 0.43, item, size=12.5,
                     bold=is_us or is_marked,
                     color=theme.c["white"] if is_us else theme.c["text"],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            cy += 0.52
        if segment.get("note"):
            add_text(slide, theme, x + 0.1, H - 1.55, col_w - 0.2, 0.75, segment["note"],
                     size=11.5, color=theme.c["muted"], line_spacing=1.25)
    if data.get("hedge"):
        add_text(slide, theme, MARGIN, H - 0.95, CONTENT_W, 0.35, data["hedge"],
                 size=11.5, color=theme.c["muted"], align=PP_ALIGN.RIGHT)


# 都道府県タイル地図（位置関係を保った簡略図。境界の正確さより比較を優先）
PREFECTURE_TILES = {
    "北海道": (10, 0), "青森": (10, 1), "岩手": (10, 2), "宮城": (10, 3),
    "秋田": (9, 2), "山形": (9, 3), "福島": (10, 4), "茨城": (10, 5),
    "栃木": (9, 5), "群馬": (8, 5), "埼玉": (9, 6), "千葉": (10, 6),
    "東京": (9, 7), "神奈川": (9, 8), "新潟": (8, 4), "富山": (7, 4),
    "石川": (6, 4), "福井": (6, 5), "山梨": (8, 6), "長野": (8, 5.8),
    "岐阜": (7, 6), "静岡": (8, 7.5), "愛知": (7, 7.5), "三重": (6, 7.5),
    "滋賀": (6, 6.5), "京都": (5, 6.5), "大阪": (5, 7.5), "兵庫": (4, 6.5),
    "奈良": (5, 8.3), "和歌山": (5, 9.2), "鳥取": (4, 5.5), "島根": (3, 5.5),
    "岡山": (4, 6.8), "広島": (3, 6.8), "山口": (2, 6.8), "徳島": (4, 8.5),
    "香川": (4, 7.8), "愛媛": (3, 8.2), "高知": (3, 9.2), "福岡": (1, 7.5),
    "佐賀": (0, 7.5), "長崎": (0, 8.5), "熊本": (1, 8.7), "大分": (2, 7.8),
    "宮崎": (2, 9.2), "鹿児島": (1, 10), "沖縄": (0, 10.8),
}


def render_map_japan(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    values = {str(k).replace("県", "").replace("府", "").replace("都", ""): v
              for k, v in (data.get("values") or {}).items()}
    highlighted = {str(x).replace("県", "").replace("府", "").replace("都", "")
                   for x in data.get("highlight", [])}
    numeric = [_value_of(v) for v in values.values()]
    vmax = max(numeric) if numeric else 1
    vmin = min(numeric) if numeric else 0
    tile = 0.43
    origin_x, origin_y = MARGIN + 0.35, y + 0.12
    for name, (gx, gy) in PREFECTURE_TILES.items():
        x, yy = origin_x + gx * (tile + 0.045), origin_y + gy * (tile + 0.045)
        value = values.get(name)
        if name in highlighted:
            fill = theme.c["accent"]
        elif value is not None and vmax > vmin:
            ratio = (_value_of(value) - vmin) / (vmax - vmin)
            fill = rgb("D7E3EE") if ratio < 0.33 else rgb("7FA8C9") if ratio < 0.67 else theme.c["primary"]
        elif value is not None:
            fill = rgb("7FA8C9")
        else:
            fill = rgb("EEF3F6")
        add_rect(slide, theme, x, yy, tile, tile, fill, rounded=True)
        add_text(slide, theme, x - 0.08, yy + 0.08, tile + 0.16, 0.28, name, size=8.5,
                 bold=name in highlighted,
                 color=theme.c["white"] if fill in (theme.c["accent"], theme.c["primary"]) else theme.c["text"],
                 align=PP_ALIGN.CENTER)
    rx = MARGIN + 6.15
    if data.get("unit_line"):
        add_text(slide, theme, rx, y + 0.25, CONTENT_W - 6.15, 0.45, data["unit_line"],
                 size=13, bold=True, color=theme.c["muted"])
    if data.get("callouts"):
        bullet_block(slide, theme, rx, y + 0.95, CONTENT_W - 6.4, data["callouts"],
                     gap=0.22, head_size=16, body_size=13, head_h=0.44, body_h=0.58)
    if values:
        ranked = sorted(values.items(), key=lambda kv: _value_of(kv[1]), reverse=True)[:5]
        add_text(slide, theme, rx, H - 2.35, CONTENT_W - 6.15, 0.4, "上位", size=14,
                 bold=True, color=theme.c["accent"])
        for i, (name, value) in enumerate(ranked):
            add_text(slide, theme, rx, H - 1.92 + i * 0.34, CONTENT_W - 6.15, 0.32,
                     f"{i + 1}. {name}　{_display_of(value)}", size=12.5, color=theme.c["text"])


def render_stacked_area(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    _native_chart(slide, theme, data, XL_CHART_TYPE.AREA_STACKED, y, legend=True)


def render_survey_bars(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    if data.get("question"):
        add_rect(slide, theme, MARGIN, y + 0.05, CONTENT_W, 0.72, theme.c["light"], rounded=True)
        add_text(slide, theme, MARGIN + 0.3, y + 0.05, CONTENT_W - 0.6, 0.72,
                 f"設問：{data['question']}", size=15, bold=True, color=theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
        y += 0.92
    rows = data["rows"]  # [{head, value(pct), note?}]
    vmax = max(_value_of(r) for r in rows) or 100
    label_w, value_w = 3.6, 1.25
    chart_w = CONTENT_W - label_w - value_w - 0.4
    row_h = min(0.78, (H - y - 1.25) / max(len(rows), 1))
    for i, row in enumerate(rows):
        cy = y + 0.18 + i * row_h
        add_text(slide, theme, MARGIN, cy, label_w - 0.25, row_h - 0.12, row["head"],
                 size=14.5, bold=True, color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.15)
        value = _value_of(row)
        add_rect(slide, theme, MARGIN + label_w, cy + 0.08, chart_w, 0.42, theme.c["light"])
        add_rect(slide, theme, MARGIN + label_w, cy + 0.08,
                 chart_w * value / vmax, 0.42,
                 theme.c["accent"] if row.get("highlight") else theme.c["primary"])
        add_text(slide, theme, MARGIN + label_w + chart_w + 0.18, cy, value_w, row_h - 0.12,
                 _display_of(row) if isinstance(row, dict) and row.get("display") else f"{value:g}%",
                 size=16, bold=True, color=theme.c["accent"] if row.get("highlight") else theme.c["primary"],
                 anchor=MSO_ANCHOR.MIDDLE)
        if row.get("note"):
            add_text(slide, theme, MARGIN + label_w, cy + 0.52, chart_w, 0.3, row["note"],
                     size=11, color=theme.c["muted"])
    if data.get("n"):
        add_text(slide, theme, MARGIN, H - 2.42, CONTENT_W, 0.35, f"n = {data['n']}",
                 size=12, bold=True, color=theme.c["muted"], align=PP_ALIGN.RIGHT)


def render_panel_layout(slide, theme, data, deck, page):
    """同じ主張を支える2〜4パネル。widthsで幅比を指定できる。"""
    y = header(slide, theme, data)
    panels = data["panels"]
    widths = data.get("widths") or [1] * len(panels)
    gap = 0.35
    unit = (CONTENT_W - gap * (len(panels) - 1)) / sum(widths)
    x = MARGIN
    for panel, weight in zip(panels, widths):
        w = unit * weight
        add_rect(slide, theme, x, y + 0.15, w, H - y - 1.3, theme.c["light"], rounded=True)
        add_text(slide, theme, x + 0.28, y + 0.4, w - 0.56, 0.85, panel["head"],
                 size=16, bold=True, color=theme.c["primary"], line_spacing=1.25)
        if panel.get("unit_line"):
            add_text(slide, theme, x + 0.28, y + 1.22, w - 0.56, 0.38, panel["unit_line"],
                     size=11.5, bold=True, color=theme.c["muted"])
        if panel.get("big_value"):
            add_text(slide, theme, x + 0.28, y + 1.65, w - 0.56, 0.85, panel["big_value"],
                     size=34, bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)
        bullets = panel.get("bullets", [])
        if bullets:
            bullet_block(slide, theme, x + 0.28, y + (2.65 if panel.get("big_value") else 1.75),
                         w - 0.56, bullets, gap=0.14, head_size=14, body_size=12,
                         head_h=0.38, body_h=0.46)
        if panel.get("delta"):
            add_rect(slide, theme, x + w - 1.55, y + 0.35, 1.25, 0.48, theme.c["accent"], rounded=True)
            add_text(slide, theme, x + w - 1.55, y + 0.35, 1.25, 0.48, panel["delta"],
                     size=13, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE)
        x += w + gap


def apply_composition(slide, theme, data):
    """型に横断する構図修飾。sidebar/callout/so_what/basis/marks。"""
    layout = data.get("layout") or {}
    sidebar = data.get("sidebar") or layout.get("sidebar")
    if sidebar:
        style = sidebar.get("style", "box")
        x, w = W - MARGIN - 3.55, 3.55
        if style == "box":
            add_rect(slide, theme, x, 1.72, w, H - 2.72, theme.c["light"], rounded=True)
        else:
            add_rect(slide, theme, x, 1.72, w, 0.055, theme.c["accent"])
        add_text(slide, theme, x + 0.28, 1.95, w - 0.56, 0.75,
                 sidebar.get("head", "意味合い"), size=16, bold=True,
                 color=theme.c["accent"], line_spacing=1.2)
        cy = 2.78
        if sidebar.get("big_value"):
            add_text(slide, theme, x + 0.28, cy, w - 0.56, 0.8, sidebar["big_value"],
                     size=32, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
            cy += 0.92
        bullets = sidebar.get("bullets", [])
        if bullets:
            numbered = []
            for i, bullet in enumerate(bullets, 1):
                if sidebar.get("markers"):
                    if isinstance(bullet, dict):
                        bullet = dict(bullet)
                        bullet["head"] = f"{i}. {bullet.get('head', '')}"
                    else:
                        bullet = f"{i}. {bullet}"
                numbered.append(bullet)
            cy = bullet_block(slide, theme, x + 0.28, cy, w - 0.56, numbered,
                              gap=0.14, head_size=14, body_size=12, head_h=0.38, body_h=0.48)
        for row in sidebar.get("rows", []) or []:
            add_text(slide, theme, x + 0.28, cy + 0.08, w - 1.55, 0.55, row.get("label", ""),
                     size=12, bold=True, color=theme.c["text"], line_spacing=1.15)
            add_text(slide, theme, x + w - 1.35, cy + 0.08, 1.05, 0.45,
                     _display_of(row), size=15, bold=True, color=theme.c["accent"],
                     align=PP_ALIGN.RIGHT)
            cy += 0.68
        if sidebar.get("implication"):
            add_rect(slide, theme, x + 0.22, H - 1.72, w - 0.44, 0.78,
                     theme.c["primary"], rounded=True)
            add_text(slide, theme, x + 0.42, H - 1.72, w - 0.84, 0.78,
                     sidebar["implication"], size=12.5, bold=True, color=theme.c["white"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

    marks = data.get("marks") or layout.get("marks") or []
    for i, mark in enumerate(marks, 1):
        if not isinstance(mark, dict):
            continue
        x, y = mark.get("x", MARGIN + i), mark.get("y", 2.2)
        add_circle(slide, theme, x, y, 0.42, theme.c["accent"])
        add_text(slide, theme, x - 0.21, y - 0.2, 0.42, 0.4, str(mark.get("n", i)),
                 size=14, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
        if mark.get("note"):
            add_text(slide, theme, x + 0.3, y - 0.2, 2.2, 0.55, mark["note"],
                     size=12, bold=True, color=theme.c["accent"], line_spacing=1.15)

    callout = data.get("callout") or layout.get("callout")
    if callout:
        x, y = callout.get("x", W - MARGIN - 3.7), callout.get("y", H - 2.05)
        w, h = callout.get("w", 3.7), callout.get("h", 1.05)
        add_rect(slide, theme, x, y, w, h, theme.c["white"], rounded=True,
                 line=theme.c["accent"])
        add_text(slide, theme, x + 0.25, y + 0.14, w - 0.5, 0.42,
                 callout.get("head", "注目"), size=14.5, bold=True, color=theme.c["accent"])
        add_text(slide, theme, x + 0.25, y + 0.55, w - 0.5, h - 0.62,
                 callout.get("body", ""), size=12.5, color=theme.c["text"], line_spacing=1.25)

    basis = data.get("basis") or layout.get("basis")
    if basis:
        terms = basis.get("terms", []) if isinstance(basis, dict) else []
        head = basis.get("head", "根拠") if isinstance(basis, dict) else "根拠"
        text = basis.get("text", "") if isinstance(basis, dict) else str(basis)
        if terms:
            parts = []
            for term in terms:
                prefix = f"{term.get('op')} " if term.get("op") else ""
                caption = f"（{term['caption']}）" if term.get("caption") else ""
                parts.append(f"{prefix}{_display_of(term)}{caption}")
            text = " ".join(parts)
        add_rect(slide, theme, MARGIN, H - 1.62, CONTENT_W, 0.68, theme.c["light"], rounded=True)
        add_text(slide, theme, MARGIN + 0.25, H - 1.62, 1.0, 0.68, head, size=12.5,
                 bold=True, color=theme.c["accent"], anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 1.3, H - 1.62, CONTENT_W - 1.6, 0.68, text,
                 size=12.5, color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

    so_what = data.get("so_what") or layout.get("so_what")
    if so_what:
        style = data.get("so_what_style") or layout.get("so_what_style", "bar")
        if style == "line":
            add_rect(slide, theme, MARGIN, H - 1.28, CONTENT_W, 0.035, theme.c["accent"])
            add_text(slide, theme, MARGIN, H - 1.18, CONTENT_W, 0.52, so_what,
                     size=15, bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER)
        else:
            add_rect(slide, theme, MARGIN, H - 1.38, CONTENT_W, 0.72,
                     theme.c["primary"], rounded=True)
            add_text(slide, theme, MARGIN + 0.35, H - 1.38, CONTENT_W - 0.7, 0.72,
                     so_what, size=15.5, bold=True, color=theme.c["white"],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)


def apply_status_overlay(slide, theme, data):
    status = data.get("status")
    if status not in ("ghost", "drafted"):
        return
    label = "仮置き・データ要確認" if status == "ghost" else "作成中・未確定データあり"
    add_rect(slide, theme, W - MARGIN - 2.55, 0.14, 2.55, 0.36, theme.c["accent2"], rounded=True)
    add_text(slide, theme, W - MARGIN - 2.55, 0.14, 2.55, 0.36, label, size=11,
             bold=True, color=theme.c["primary"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)
    if status != "ghost":
        return
    x, w = W - MARGIN - 3.55, 3.55
    add_rect(slide, theme, x, 1.72, w, H - 2.72, rgb("FFF4E5"), rounded=True,
             line=theme.c["accent2"])
    add_text(slide, theme, x + 0.28, 1.95, w - 0.56, 0.45, "証明すべき結論",
             size=15, bold=True, color=theme.c["accent"])
    add_text(slide, theme, x + 0.28, 2.42, w - 0.56, 1.15,
             data.get("takeaway_to_prove") or data.get("so_what") or "未設定",
             size=13.5, color=theme.c["text"], line_spacing=1.3)
    add_text(slide, theme, x + 0.28, 3.72, w - 0.56, 0.45, "必要なデータ",
             size=15, bold=True, color=theme.c["accent"])
    bullets = []
    for req in data.get("data_requirements", []) or []:
        body = req.get("recommended_exhibit") or " / ".join(req.get("candidate_sources", []) or [])
        bullets.append({"head": req.get("description", ""), "body": body})
    if bullets:
        bullet_block(slide, theme, x + 0.28, 4.22, w - 0.56, bullets[:4], gap=0.1,
                     head_size=12.5, body_size=11, head_h=0.36, body_h=0.4)


# --- Slidelandカテゴリ一覧との照合で追加（2026-12-09） ---

def render_company_profile(slide, theme, data, deck, page):
    """会社概要：左に基本情報表、右に事業・数字。rows:[{label,value}]、facts:[{value,label}]任意"""
    y = header(slide, theme, data)
    rows = data["rows"][:8]
    rh = min(0.62, 4.6 / max(len(rows), 1))
    for i, r in enumerate(rows):
        yy = y + 0.15 + i * rh
        add_rect(slide, theme, MARGIN, yy, 1.9, rh - 0.06, theme.c["primary"], rounded=False)
        add_text(slide, theme, MARGIN + 0.15, yy, 1.65, rh - 0.06, r["label"], size=13,
                 bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
        add_rect(slide, theme, MARGIN + 1.92, yy, 5.1, rh - 0.06, theme.c["light"], rounded=False)
        add_text(slide, theme, MARGIN + 2.1, yy, 4.8, rh - 0.06, r["value"], size=13.5,
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.15)
    rx = MARGIN + 7.4
    if data.get("summary"):
        _box(slide, theme, rx, y + 0.15, CONTENT_W - 7.4, 1.9,
             data.get("summary_head", "事業内容"), data["summary"], head_size=15, body_size=13)
    facts = data.get("facts", [])[:4]
    fy = y + 2.3
    fw = (CONTENT_W - 7.4 - 0.25) / 2
    for i, f in enumerate(facts):
        fx = rx + (i % 2) * (fw + 0.25)
        fyy = fy + (i // 2) * 1.35
        add_rect(slide, theme, fx, fyy, fw, 1.2, theme.c["light"], rounded=True)
        add_text(slide, theme, fx + 0.15, fyy + 0.1, fw - 0.3, 0.6, f["value"], size=24,
                 bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)
        add_text(slide, theme, fx + 0.15, fyy + 0.75, fw - 0.3, 0.4, f["label"], size=12,
                 color=theme.c["muted"], align=PP_ALIGN.CENTER)


def render_case_study(slide, theme, data, deck, page):
    """導入事例：左に顧客情報、右に課題→施策→効果。client:{name,industry,scale}、challenge/actions/results"""
    y = header(slide, theme, data)
    c = data["client"]
    add_rect(slide, theme, MARGIN, y + 0.15, 3.1, 4.5, theme.c["primary"], rounded=True)
    add_text(slide, theme, MARGIN + 0.25, y + 0.45, 2.6, 1.1, c["name"], size=20, bold=True,
             color=theme.c["white"], line_spacing=1.2)
    meta = "\n".join(x for x in [c.get("industry", ""), c.get("scale", ""), c.get("period", "")] if x)
    add_text(slide, theme, MARGIN + 0.25, y + 1.7, 2.6, 1.2, meta, size=13,
             color=theme.c["white"], line_spacing=1.4)
    if c.get("voice"):
        add_text(slide, theme, MARGIN + 0.25, y + 3.1, 2.6, 1.4, "「" + c["voice"] + "」",
                 size=13, color=theme.c["white"], line_spacing=1.35)
    rx = MARGIN + 3.5
    rw = CONTENT_W - 3.5
    blocks = [("課題", data.get("challenge", ""), theme.c["light"], theme.c["primary"]),
              ("施策", data.get("actions", ""), theme.c["light"], theme.c["primary"])]
    for i, (head, body, fill, hc) in enumerate(blocks):
        _box(slide, theme, rx, y + 0.15 + i * 1.55, rw, 1.4, head, body,
             fill=fill, head_color=hc, head_size=15, body_size=13.5)
    results = data.get("results", [])[:3]
    if results:
        rw3 = (rw - 0.5) / max(len(results), 1)
        for i, r in enumerate(results):
            fx = rx + i * (rw3 + 0.25)
            add_rect(slide, theme, fx, y + 3.35, rw3, 1.3, theme.c["accent"], rounded=True)
            add_text(slide, theme, fx + 0.12, y + 3.45, rw3 - 0.24, 0.65, r["value"], size=23,
                     bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER)
            add_text(slide, theme, fx + 0.12, y + 4.12, rw3 - 0.24, 0.45, r["label"], size=12,
                     color=theme.c["white"], align=PP_ALIGN.CENTER)


def render_business_model(slide, theme, data, deck, page):
    """ビジネスモデル：提供側→自社→顧客の流れとお金の向き。left/center/right:{head,body}、flow/money任意"""
    y = header(slide, theme, data)
    boxes = [(data["left"], theme.c["light"], theme.c["primary"], theme.c["muted"]),
             (data["center"], theme.c["primary"], theme.c["white"], theme.c["white"]),
             (data["right"], theme.c["light"], theme.c["primary"], theme.c["muted"])]
    bw, bh, by = 3.55, 2.5, y + 0.7
    xs = [MARGIN, MARGIN + 4.3, MARGIN + 8.6]
    for (b, fill, hc, bc), x in zip(boxes, xs):
        _box(slide, theme, x, by, bw, bh, b["head"], b.get("body", ""), fill=fill,
             head_color=hc, body_color=bc, head_size=17, body_size=13.5, align=PP_ALIGN.CENTER)
    for x in (MARGIN + 3.62, MARGIN + 7.92):
        add_line(slide, theme, x, by + 0.85, x + 0.6, by + 0.85,
                 theme.c["accent"], width=2.5, arrow=True)
        add_line(slide, theme, x + 0.6, by + 1.7, x, by + 1.7,
                 theme.c["muted"], width=2.0, arrow=True)
    add_text(slide, theme, MARGIN + 3.3, by + 0.42, 1.25, 0.35, data.get("flow", "価値"),
             size=11.5, bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN + 7.6, by + 0.42, 1.25, 0.35, data.get("flow", "価値"),
             size=11.5, bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN + 3.3, by + 1.78, 1.25, 0.35, data.get("money", "対価"),
             size=11.5, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    add_text(slide, theme, MARGIN + 7.6, by + 1.78, 1.25, 0.35, data.get("money", "対価"),
             size=11.5, color=theme.c["muted"], align=PP_ALIGN.CENTER)
    if data.get("note_band"):
        add_rect(slide, theme, MARGIN, by + bh + 0.45, CONTENT_W, 0.62,
                 theme.c["primary"], rounded=True)
        add_text(slide, theme, MARGIN + 0.2, by + bh + 0.45, CONTENT_W - 0.4, 0.62,
                 data["note_band"], size=14.5, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def render_qa(slide, theme, data, deck, page):
    """Q&A：質問と回答の対。items:[{q,a}] 2〜4件"""
    y = header(slide, theme, data)
    items = data["items"][:4]
    ih = 4.6 / max(len(items), 1)
    for i, it in enumerate(items):
        yy = y + 0.15 + i * ih
        add_circle(slide, theme, MARGIN + 0.3, yy + 0.32, 0.56, theme.c["accent"])
        add_text(slide, theme, MARGIN, yy + 0.06, 0.6, 0.52, "Q", size=17, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.8, yy + 0.02, CONTENT_W - 0.8, 0.55, it["q"],
                 size=16, bold=True, color=theme.c["primary"], anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.8, yy + 0.58, CONTENT_W - 0.8, ih - 0.62,
                 "A. " + it["a"], size=13.5, color=theme.c["text"], line_spacing=1.3)


def render_ranking(slide, theme, data, deck, page):
    """ランキング：順位バッジ付き横棒。items:[{label,value}] valueは数値、unit任意、highlight任意（0始まり）"""
    y = header(slide, theme, data)
    items = data["items"][:7]
    vmax = max(it["value"] for it in items) or 1
    ih = 4.6 / max(len(items), 1)
    hl = data.get("highlight", 0)
    for i, it in enumerate(items):
        yy = y + 0.2 + i * ih
        bh = min(0.52, ih - 0.18)
        add_circle(slide, theme, MARGIN + 0.28, yy + bh / 2, 0.52,
                   theme.c["accent"] if i == hl else theme.c["muted"])
        add_text(slide, theme, MARGIN, yy, 0.56, bh, str(i + 1), size=15, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.75, yy, 3.1, bh, it["label"], size=14,
                 bold=(i == hl), color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE)
        bw = 6.6 * it["value"] / vmax
        add_rect(slide, theme, MARGIN + 4.0, yy + 0.04, bw, bh - 0.08,
                 theme.c["accent"] if i == hl else theme.c["light"], rounded=False)
        add_text(slide, theme, MARGIN + 4.1 + bw, yy, 1.6, bh,
                 f"{it['value']:,}{data.get('unit', '')}", size=14, bold=(i == hl),
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE)


def render_horizontal_bar(slide, theme, data, deck, page):
    """横棒グラフ：項目名が長い比較用。items:[{label,value}]、unit任意、highlight任意"""
    y = header(slide, theme, data)
    items = data["items"][:8]
    vmax = max(it["value"] for it in items) or 1
    ih = 4.6 / max(len(items), 1)
    hl = data.get("highlight")
    for i, it in enumerate(items):
        yy = y + 0.2 + i * ih
        bh = min(0.5, ih - 0.16)
        add_text(slide, theme, MARGIN, yy, 3.4, bh, it["label"], size=13.5,
                 bold=(i == hl), color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.1)
        bw = 7.3 * it["value"] / vmax
        add_rect(slide, theme, MARGIN + 3.55, yy + 0.03, bw, bh - 0.06,
                 theme.c["accent"] if i == hl else theme.c["primary"], rounded=False)
        add_text(slide, theme, MARGIN + 3.65 + bw, yy, 1.5, bh,
                 f"{it['value']:,}{data.get('unit', '')}", size=13.5, bold=(i == hl),
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE)


# --- IR・経営カテゴリの追加（Slideland照合の続き、2026-12-09） ---

def render_mid_term_plan(slide, theme, data, deck, page):
    """中期経営計画概要：左に期間と数値目標、右に戦略の柱。
    period、targets:[{value,label}]最大4、pillars:[{head,body}]最大4"""
    y = header(slide, theme, data)
    add_rect(slide, theme, MARGIN, y + 0.15, 4.6, 1.0, theme.c["primary"], rounded=True)
    add_text(slide, theme, MARGIN + 0.25, y + 0.15, 4.1, 1.0, data["period"], size=19,
             bold=True, color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.2)
    targets = data.get("targets", [])[:4]
    tw = (4.6 - 0.25) / 2
    for i, t in enumerate(targets):
        tx = MARGIN + (i % 2) * (tw + 0.25)
        ty = y + 1.4 + (i // 2) * 1.65
        add_rect(slide, theme, tx, ty, tw, 1.5, theme.c["light"], rounded=True)
        add_text(slide, theme, tx + 0.08, ty + 0.22, tw - 0.16, 0.62, t["value"], size=20,
                 bold=True, color=theme.c["accent"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, tx + 0.12, ty + 0.98, tw - 0.24, 0.45, t["label"], size=12.5,
                 color=theme.c["muted"], align=PP_ALIGN.CENTER, line_spacing=1.15)
    rx = MARGIN + 5.1
    rw = CONTENT_W - 5.1
    pillars = data.get("pillars", [])[:4]
    ph = 4.65 / max(len(pillars), 1)
    for i, p in enumerate(pillars):
        yy = y + 0.15 + i * ph
        add_circle(slide, theme, rx + 0.3, yy + 0.34, 0.56, theme.c["accent"])
        add_text(slide, theme, rx, yy + 0.08, 0.6, 0.52, str(i + 1), size=16, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        _box(slide, theme, rx + 0.8, yy, rw - 0.8, ph - 0.18, p["head"], p.get("body", ""),
             head_size=15.5, body_size=13)


def render_cash_allocation(slide, theme, data, deck, page):
    """キャッシュアロケーション：左に原資、右に配分先の横棒。
    sources:[{label,value}]、uses:[{label,value}]、unit任意"""
    y = header(slide, theme, data)
    unit = data.get("unit", "")
    add_text(slide, theme, MARGIN, y + 0.1, 4.6, 0.4, data.get("sources_head", "原資"),
             size=15, bold=True, color=theme.c["primary"])
    sources = data["sources"][:5]
    smax = max(s["value"] for s in sources) or 1
    for i, s in enumerate(sources):
        yy = y + 0.65 + i * 0.82
        add_text(slide, theme, MARGIN, yy, 2.2, 0.5, s["label"], size=13.5,
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE)
        bw = 1.9 * s["value"] / smax
        add_rect(slide, theme, MARGIN + 2.3, yy + 0.05, bw, 0.42,
                 theme.c["primary"], rounded=False)
        add_text(slide, theme, MARGIN + 2.4 + bw, yy, 1.3, 0.5,
                 f"{s['value']:,}{unit}", size=13, color=theme.c["text"],
                 anchor=MSO_ANCHOR.MIDDLE)
    add_line(slide, theme, MARGIN + 5.6, y + 2.3, MARGIN + 6.3, y + 2.3,
             theme.c["accent"], width=2.5, arrow=True)
    rx = MARGIN + 6.6
    add_text(slide, theme, rx, y + 0.1, 5.4, 0.4, data.get("uses_head", "配分先"),
             size=15, bold=True, color=theme.c["primary"])
    uses = data["uses"][:5]
    umax = max(u["value"] for u in uses) or 1
    for i, u in enumerate(uses):
        yy = y + 0.65 + i * 0.82
        add_text(slide, theme, rx, yy, 2.3, 0.5, u["label"], size=13.5,
                 color=theme.c["text"], anchor=MSO_ANCHOR.MIDDLE)
        bw = 2.2 * u["value"] / umax
        add_rect(slide, theme, rx + 2.4, yy + 0.05, bw, 0.42,
                 theme.c["accent"], rounded=False)
        add_text(slide, theme, rx + 2.5 + bw, yy, 1.3, 0.5,
                 f"{u['value']:,}{unit}", size=13, bold=True, color=theme.c["text"],
                 anchor=MSO_ANCHOR.MIDDLE)


def render_value_creation(slide, theme, data, deck, page):
    """価値創造プロセス：インプット→事業活動→アウトプット→アウトカムの4段。
    stages:[{head,items[]}] 4件"""
    y = header(slide, theme, data)
    stages = data["stages"][:4]
    bw = (CONTENT_W - 0.9) / 4
    fills = [theme.c["light"], theme.c["primary"], theme.c["light"], theme.c["accent"]]
    for i, st in enumerate(stages):
        x = MARGIN + i * (bw + 0.3)
        dark = i in (1, 3)
        add_rect(slide, theme, x, y + 0.35, bw, 3.9, fills[i], rounded=True)
        add_text(slide, theme, x + 0.18, y + 0.55, bw - 0.36, 0.6, st["head"], size=16,
                 bold=True, color=theme.c["white"] if dark else theme.c["primary"],
                 align=PP_ALIGN.CENTER, line_spacing=1.15)
        body = "\n".join("・" + it for it in st.get("items", [])[:5])
        add_text(slide, theme, x + 0.22, y + 1.35, bw - 0.44, 2.7, body, size=13,
                 color=theme.c["white"] if dark else theme.c["text"], line_spacing=1.45)
        if i < len(stages) - 1:
            add_line(slide, theme, x + bw + 0.03, y + 2.3, x + bw + 0.27, y + 2.3,
                     theme.c["accent"], width=2.5, arrow=True)


def render_materiality(slide, theme, data, deck, page):
    """マテリアリティ：左に重要課題リスト、右に2軸マップ。
    items:[{head,body?,x,y}] x=自社重要度0-1、y=社会重要度0-1。axis_x/axis_y任意"""
    y = header(slide, theme, data)
    items = data["items"][:6]
    ih = 4.65 / max(len(items), 1)
    for i, it in enumerate(items):
        yy = y + 0.15 + i * ih
        add_circle(slide, theme, MARGIN + 0.28, yy + 0.3, 0.52, theme.c["accent"])
        add_text(slide, theme, MARGIN, yy + 0.05, 0.56, 0.5, str(i + 1), size=15, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        add_text(slide, theme, MARGIN + 0.75, yy, 5.3, 0.5, it["head"], size=15, bold=True,
                 color=theme.c["primary"], anchor=MSO_ANCHOR.MIDDLE)
        if it.get("body"):
            add_text(slide, theme, MARGIN + 0.75, yy + 0.48, 5.3, ih - 0.5, it["body"],
                     size=12.5, color=theme.c["muted"], line_spacing=1.25)
    mx, my, mw, mh = MARGIN + 6.7, y + 0.45, 5.3, 3.9
    add_rect(slide, theme, mx, my, mw, mh, theme.c["light"], rounded=False)
    add_rect(slide, theme, mx + mw / 2, my, mw / 2, mh / 2, rgb("FBE9E2"), rounded=False)
    add_line(slide, theme, mx, my + mh, mx + mw, my + mh, theme.c["muted"], width=1.5, arrow=True)
    add_line(slide, theme, mx, my + mh, mx, my, theme.c["muted"], width=1.5, arrow=True)
    add_text(slide, theme, mx + mw - 2.6, my + mh + 0.08, 2.6, 0.35,
             data.get("axis_x", "自社にとっての重要度 →"), size=11.5,
             color=theme.c["muted"], align=PP_ALIGN.RIGHT)
    add_text(slide, theme, mx - 0.1, my - 0.38, 3.4, 0.35,
             data.get("axis_y", "社会にとっての重要度 ↑"), size=11.5, color=theme.c["muted"])
    for i, it in enumerate(items):
        cx = mx + 0.35 + it.get("x", 0.5) * (mw - 0.7)
        cy = my + mh - 0.35 - it.get("y", 0.5) * (mh - 0.7)
        add_circle(slide, theme, cx, cy, 0.44, theme.c["accent"])
        add_text(slide, theme, cx - 0.22, cy - 0.2, 0.44, 0.4, str(i + 1), size=13, bold=True,
                 color=theme.c["white"], align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def render_sequence_diagram(slide, theme, data, deck, page):
    """シーケンス図：登場人物・システム間のやり取りを時系列で示す。

    actors:[{name,sub?,tone?}|文字列] 2〜5件（tone: accent|accent2|muted、既定primary）
    messages:[{from,to,label,highlight?,kind?}] 2〜8件。from/toはindexまたはactor名。
    kind:"return"は応答として破線。from==toは自己メッセージのループ。
    result:{label,actor?}|文字列 任意。結末を該当actorの下にバッジで置く。
    スイムレーン（担当ごとの作業の流れ）と違い、主体間の通信・受け渡しの順序が主役。
    """
    y = header(slide, theme, data)
    actors = []
    for a in data["actors"][:5]:
        actors.append({"name": a} if isinstance(a, str) else a)
    messages = data["messages"][:8]

    def resolve(ref):
        if isinstance(ref, int):
            return ref
        for i, a in enumerate(actors):
            if a.get("name") == ref:
                return i
        raise ValueError(f"sequence_diagram: 未知のactor {ref!r}")

    n = len(actors)
    inset = 1.9 if n <= 3 else 1.15
    left, right = MARGIN + inset, W - MARGIN - inset
    centers = [W / 2] if n == 1 else [left + (right - left) * i / (n - 1) for i in range(n)]
    spacing = (right - left) / max(n - 1, 1)
    head_w = min(3.1, spacing - 0.25) if n > 1 else 3.1
    head_y, head_h = y + 0.05, 0.68
    result = data.get("result")
    life_top = head_y + head_h
    life_bottom = 5.92 if result else 6.52
    tones = {"accent": theme.c["accent"], "accent2": theme.c["accent2"],
             "muted": theme.c["muted"], "primary": theme.c["primary"]}

    for cx, actor in zip(centers, actors):
        # ライフライン（縦帯）を先に敷き、見出しを上に重ねる
        add_rect(slide, theme, cx - 0.18, life_top, 0.36, life_bottom - life_top,
                 theme.c["light"])
        fill = tones.get(actor.get("tone"), theme.c["primary"])
        add_rect(slide, theme, cx - head_w / 2, head_y, head_w, head_h, fill, rounded=True)
        if actor.get("sub"):
            add_text(slide, theme, cx - head_w / 2 + 0.1, head_y + 0.06, head_w - 0.2, 0.36,
                     actor["name"], size=15, bold=True, color=theme.c["white"],
                     align=PP_ALIGN.CENTER)
            add_text(slide, theme, cx - head_w / 2 + 0.1, head_y + 0.38, head_w - 0.2, 0.26,
                     actor["sub"], size=10.5, color=theme.c["white"], align=PP_ALIGN.CENTER)
        else:
            add_text(slide, theme, cx - head_w / 2 + 0.1, head_y, head_w - 0.2, head_h,
                     actor["name"], size=15.5, bold=True, color=theme.c["white"],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)

    area_top = life_top + 0.24
    area_h = life_bottom - 0.06 - area_top
    row_h = min(area_h / max(len(messages), 1), 0.9)
    # メッセージが少ないときは間延びさせず、ブロックごと中央に寄せる
    area_top += (area_h - row_h * len(messages)) / 2
    label_size = 13 if row_h >= 0.55 else 11.5
    for i, msg in enumerate(messages):
        src, dst = resolve(msg["from"]), resolve(msg["to"])
        x1, x2 = centers[src], centers[dst]
        row_top = area_top + i * row_h
        arrow_y = row_top + row_h - 0.13
        is_return = msg.get("kind") in ("return", "response")
        if msg.get("highlight"):
            color, width = theme.c["accent"], 2.5
        elif is_return:
            color, width = theme.c["muted"], 1.75
        else:
            color, width = theme.c["primary"], 2.0
        dash = "dash" if is_return else None
        label = msg.get("label", "")
        if src == dst:
            # 自己メッセージ：ライフラインの脇へ小さくループさせる
            direction = -1 if src == n - 1 and n > 1 else 1
            loop_x = x1 + direction * 0.85
            top_y = arrow_y - min(0.3, row_h * 0.55)
            add_line(slide, theme, x1, top_y, loop_x, top_y, color, width=width, dash=dash)
            add_line(slide, theme, loop_x, top_y, loop_x, arrow_y, color, width=width, dash=dash)
            add_line(slide, theme, loop_x, arrow_y, x1 + direction * 0.06, arrow_y,
                     color, width=width, dash=dash, arrow=True)
            label_w = 2.6
            label_x = loop_x + 0.12 if direction > 0 else loop_x - label_w - 0.12
            add_text(slide, theme, label_x, row_top, label_w, row_h - 0.08, label,
                     size=label_size, bold=bool(msg.get("highlight")), color=color,
                     align=PP_ALIGN.LEFT if direction > 0 else PP_ALIGN.RIGHT,
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.12)
        else:
            add_circle(slide, theme, x1, arrow_y, 0.13, color)
            add_line(slide, theme, x1, arrow_y, x2, arrow_y, color,
                     width=width, dash=dash, arrow=True)
            label_w = max(1.7, abs(x2 - x1) - 0.4)
            label_x = min(max((x1 + x2) / 2 - label_w / 2, MARGIN), W - MARGIN - label_w)
            # ラベルは矢印の直上に置く（線上に重ねると打ち消し線に見える）
            label_h = 0.3 * (label.count("\n") + 1)
            add_text(slide, theme, label_x, arrow_y - 0.05 - label_h, label_w, label_h,
                     label, size=label_size, bold=bool(msg.get("highlight")), color=color,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM, line_spacing=1.12)

    if result:
        if isinstance(result, str):
            result = {"label": result}
        actor_idx = resolve(result["actor"]) if "actor" in result else (
            resolve(messages[-1]["to"]) if messages else n - 1)
        cx = centers[actor_idx]
        badge_w = min(3.0, max(2.0, head_w))
        badge_x = min(max(cx - badge_w / 2, MARGIN), W - MARGIN - badge_w)
        add_rect(slide, theme, badge_x, life_bottom + 0.1, badge_w, 0.56,
                 theme.c["accent"], rounded=True)
        add_text(slide, theme, badge_x + 0.1, life_bottom + 0.1, badge_w - 0.2, 0.56,
                 result["label"], size=15, bold=True, color=theme.c["white"],
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)


# --- 構成系・範囲・時間割の追加型（2026-12-14） -----------------------------

def _arch_label(item):
    if isinstance(item, str):
        return item
    return item.get("label") or item.get("head") or item.get("name") or ""


def _arch_box(slide, theme, x, y, w, h, label, note="", fill=None, border=None,
              label_color=None):
    add_rect(slide, theme, x, y, w, h, fill if fill is not None else theme.c["white"],
             rounded=True, line=border if border is not None else theme.c["primary"])
    color = label_color or theme.c["primary"]
    if note:
        add_text(slide, theme, x + 0.12, y + 0.05, w - 0.24, h * 0.55, label,
                 size=13.5, bold=True, color=color, align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
        add_text(slide, theme, x + 0.12, y + h * 0.58, w - 0.24, h * 0.38, note,
                 size=10.5, color=theme.c["muted"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
    else:
        add_text(slide, theme, x + 0.12, y, w - 0.24, h, label, size=13.5, bold=True,
                 color=color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                 line_spacing=1.1)


def _chip_width(text):
    return min(2.3, max(0.7, 0.155 * len(str(text)) + 0.3))


def _link_chip(slide, theme, cx, cy, text):
    if not text:
        return
    w = _chip_width(text)
    add_rect(slide, theme, cx - w / 2, cy - 0.17, w, 0.34, theme.c["white"],
             rounded=True, line=theme.c["muted"])
    add_text(slide, theme, cx - w / 2 + 0.05, cy - 0.17, w - 0.1, 0.34, text,
             size=10.5, bold=True, color=theme.c["muted"], align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.0)


def _place_chips(slide, theme, drawn):
    """接続ラベルのチップ同士が重ならないよう、近いものを上下にずらして置く。"""
    items = [(cx, cy, text) for cx, cy, text in drawn if text]
    items.sort(key=lambda item: item[1])
    placed = []
    for cx, cy, text in items:
        w = _chip_width(text)
        moved = True
        while moved:
            moved = False
            for px, py, pw in placed:
                if abs(cx - px) < (w + pw) / 2 and abs(cy - py) < 0.375:
                    cy = py + 0.4
                    moved = True
        placed.append((cx, cy, w))
        _link_chip(slide, theme, cx, cy, text)


def _box_edge(src, dst):
    """src/dst: (x, y, w, h, group)。向きに応じた接続点（始点, 終点）を返す。"""
    sx, sy, sw, sh, sg = src
    tx, ty, tw, th, tg = dst
    if tg > sg:
        return (sx + sw, sy + sh / 2), (tx, ty + th / 2)
    if tg < sg:
        return (sx, sy + sh / 2), (tx + tw, ty + th / 2)
    if ty >= sy:
        return (sx + sw / 2, sy + sh), (tx + tw / 2, ty)
    return (sx + sw / 2, sy), (tx + tw / 2, ty + th)


def render_architecture_mesh(slide, theme, data, deck, page):
    """技術構成図: 区画ごとに箱を並べ、箱同士の接続で仕組みを示す。
    zones:[{label,boxes[{label,note?}]}], links:[{from,to,label?}]（from/toはboxのlabel）"""
    y = header(slide, theme, data)
    zones = data["zones"]
    links = data.get("links", [])
    top = y + 0.12
    avail_h = H - top - 0.85
    gap = 0.4
    zone_w = (CONTENT_W - gap * (len(zones) - 1)) / len(zones)
    band_h = 0.52
    max_boxes = max((len(z.get("boxes", [])) for z in zones), default=1) or 1
    box_gap = 0.22
    inner_h = avail_h - band_h - 0.38
    box_h = min(1.0, (inner_h - box_gap * (max_boxes - 1)) / max_boxes)
    positions = {}
    for i, zone in enumerate(zones):
        zx = MARGIN + i * (zone_w + gap)
        add_rect(slide, theme, zx, top, zone_w, avail_h, theme.c["light"], rounded=True)
        add_rect(slide, theme, zx, top, zone_w, band_h, theme.c["primary"], rounded=True)
        add_rect(slide, theme, zx, top + band_h - 0.12, zone_w, 0.12, theme.c["primary"])
        add_text(slide, theme, zx + 0.15, top, zone_w - 0.3, band_h, zone["label"],
                 size=14.5, bold=True, color=theme.c["white"], align=PP_ALIGN.CENTER,
                 anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
        for j, box in enumerate(zone.get("boxes", [])):
            bx = zx + 0.22
            by = top + band_h + 0.2 + j * (box_h + box_gap)
            positions[_arch_label(box)] = (bx, by, zone_w - 0.44, box_h, i, j)
    drawn = []
    for link in links:
        src = positions.get(link.get("from"))
        dst = positions.get(link.get("to"))
        if not src or not dst:
            continue
        if src[4] == dst[4] and abs(src[5] - dst[5]) > 1:
            # 同じ区画で離れた箱同士は、区画右側の余白を通してつなぐ（途中の箱を跨がない）
            zone_right = MARGIN + src[4] * (zone_w + gap) + zone_w
            channel_x = zone_right - 0.11
            y1 = src[1] + src[3] / 2
            y2 = dst[1] + dst[3] / 2
            add_line(slide, theme, src[0] + src[2], y1, channel_x, y1,
                     theme.c["accent"], width=1.75)
            add_line(slide, theme, channel_x, y1, channel_x, y2,
                     theme.c["accent"], width=1.75)
            add_line(slide, theme, channel_x, y2, dst[0] + dst[2], y2,
                     theme.c["accent"], width=1.75, arrow=True)
            drawn.append((channel_x, (y1 + y2) / 2, link.get("label", "")))
            continue
        (x1, y1), (x2, y2) = _box_edge(src[:5], dst[:5])
        add_line(slide, theme, x1, y1, x2, y2, theme.c["accent"], width=1.75, arrow=True)
        drawn.append(((x1 + x2) / 2, (y1 + y2) / 2, link.get("label", "")))
    for i, zone in enumerate(zones):
        for box in zone.get("boxes", []):
            bx, by, bw, bh = positions[_arch_label(box)][:4]
            _arch_box(slide, theme, bx, by, bw, bh, _arch_label(box),
                      box.get("note", "") if isinstance(box, dict) else "")
    _place_chips(slide, theme, drawn)


def render_architecture_bridge(slide, theme, data, deck, page):
    """上下連携図: 上段と下段の区画の要素が縦の連携でつながる。
    upper/lower:{label,items[]}, bridges:[{upper_item,lower_item,label}]"""
    y = header(slide, theme, data)
    top = y + 0.12
    avail_h = H - top - 0.85
    zone_h = 1.75
    channel_h = avail_h - zone_h * 2
    sides = []
    for side, key in enumerate(("upper", "lower")):
        zone = data[key]
        zy = top + side * (zone_h + channel_h)
        add_rect(slide, theme, MARGIN, zy, CONTENT_W, zone_h, theme.c["light"],
                 rounded=True)
        add_rect(slide, theme, MARGIN + 0.25, zy + 0.16, 0.13, 0.13, theme.c["accent"])
        add_text(slide, theme, MARGIN + 0.5, zy + 0.08, CONTENT_W - 0.8, 0.4,
                 zone["label"], size=14.5, bold=True, color=theme.c["primary"])
        sides.append((zy, [_arch_label(it) for it in zone.get("items", [])]))
    cols = max(len(sides[0][1]), len(sides[1][1]), 1)
    col_w = (CONTENT_W - 0.5) / cols
    box_w = min(2.5, col_w - 0.35)
    box_h = 0.88
    positions = {}
    for side, (zy, labels) in enumerate(sides):
        for j, label in enumerate(labels):
            cx = MARGIN + 0.25 + col_w * j + col_w / 2
            by = zy + 0.62
            positions[(side, label)] = (cx - box_w / 2, by, box_w, box_h)
    drawn = []
    for bridge in data.get("bridges", []):
        src = positions.get((0, bridge.get("upper_item")))
        dst = positions.get((1, bridge.get("lower_item")))
        if not src or not dst:
            continue
        x1, y1 = src[0] + src[2] / 2, src[1] + src[3]
        x2, y2 = dst[0] + dst[2] / 2, dst[1]
        add_line(slide, theme, x1, y1, x2, y2, theme.c["accent"], width=1.75, arrow=True)
        drawn.append(((x1 + x2) / 2, (y1 + y2) / 2, bridge.get("label", "")))
    for (side, label), (bx, by, bw, bh) in positions.items():
        _arch_box(slide, theme, bx, by, bw, bh, label)
    _place_chips(slide, theme, drawn)


def render_architecture_boundary(slide, theme, data, deck, page):
    """境界構成図: 自社の枠の中の部品と枠の外の相手、枠をまたぐ流れを示す。
    inside/outside:[{label,note?}], flows:[{from,to,label,kind?}]（kind: value|money）"""
    y = header(slide, theme, data)
    top = y + 0.12
    avail_h = H - top - 0.85
    frame_x, frame_w = MARGIN, 7.7
    add_rect(slide, theme, frame_x, top, frame_w, avail_h, theme.c["light"],
             rounded=True, line=theme.c["primary"])
    band_w = min(3.4, max(1.8, 0.22 * len(data["inside_label"]) + 0.6))
    add_rect(slide, theme, frame_x + 0.25, top + 0.22, band_w, 0.5,
             theme.c["primary"], rounded=True)
    add_text(slide, theme, frame_x + 0.35, top + 0.22, band_w - 0.2, 0.5,
             data["inside_label"], size=14.5, bold=True, color=theme.c["white"],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
    positions = {}
    inside = data.get("inside", [])
    cols = 2 if len(inside) >= 3 else max(1, len(inside))
    rows = max(1, math.ceil(len(inside) / cols))
    area_x, area_y = frame_x + 0.3, top + 0.95
    area_w, area_h = frame_w - 0.6, avail_h - 1.2
    gap = 0.25
    box_w = (area_w - gap * (cols - 1)) / cols
    box_h = min(1.05, (area_h - gap * (rows - 1)) / rows)
    for j, box in enumerate(inside):
        bx = area_x + (j % cols) * (box_w + gap)
        by = area_y + (j // cols) * (box_h + gap)
        positions[_arch_label(box)] = (bx, by, box_w, box_h, 0)
    outside = data.get("outside", [])
    out_x = frame_x + frame_w + 0.55
    out_w = CONTENT_W - frame_w - 0.55
    out_h = 0.95
    out_gap = 0.35
    total_h = len(outside) * out_h + max(0, len(outside) - 1) * out_gap
    out_y = top + max(0.0, (avail_h - total_h) / 2)
    for j, box in enumerate(outside):
        by = out_y + j * (out_h + out_gap)
        positions[_arch_label(box)] = (out_x, by, out_w, out_h, 1)
    flows = data.get("flows", [])
    pair_count = {}
    for flow in flows:
        key = tuple(sorted((flow.get("from"), flow.get("to"))))
        pair_count[key] = pair_count.get(key, 0) + 1
    pair_seen = {}
    drawn = []
    for flow in flows:
        src = positions.get(flow.get("from"))
        dst = positions.get(flow.get("to"))
        if not src or not dst:
            continue
        key = tuple(sorted((flow.get("from"), flow.get("to"))))
        idx = pair_seen.get(key, 0)
        pair_seen[key] = idx + 1
        offset = (idx - (pair_count[key] - 1) / 2) * 0.24
        money = flow.get("kind") == "money"
        color = theme.c["muted"] if money else theme.c["accent"]
        dash = "dash" if money else None
        if src[4] != dst[4]:
            # 枠をまたぐ流れは、枠と相手の間の余白を通して折る（枠内の箱を跨がない）
            channel_x = frame_x + frame_w + 0.275
            if src[4] == 0:
                x1, y1 = src[0] + src[2], src[1] + src[3] / 2 + offset
                x2, y2 = dst[0], dst[1] + dst[3] / 2 + offset
            else:
                x1, y1 = src[0], src[1] + src[3] / 2 + offset
                x2, y2 = dst[0] + dst[2], dst[1] + dst[3] / 2 + offset
            add_line(slide, theme, x1, y1, channel_x, y1, color, width=1.75, dash=dash)
            add_line(slide, theme, channel_x, y1, channel_x, y2, color, width=1.75,
                     dash=dash)
            add_line(slide, theme, channel_x, y2, x2, y2, color, width=1.75,
                     dash=dash, arrow=True)
            drawn.append((channel_x, (y1 + y2) / 2, flow.get("label", "")))
            continue
        (x1, y1), (x2, y2) = _box_edge(src, dst)
        y1 += offset
        y2 += offset
        add_line(slide, theme, x1, y1, x2, y2, color, width=1.75, dash=dash, arrow=True)
        drawn.append(((x1 + x2) / 2, (y1 + y2) / 2, flow.get("label", "")))
    for box in inside:
        bx, by, bw, bh, _ = positions[_arch_label(box)]
        _arch_box(slide, theme, bx, by, bw, bh, _arch_label(box),
                  box.get("note", "") if isinstance(box, dict) else "")
    for box in outside:
        bx, by, bw, bh, _ = positions[_arch_label(box)]
        _arch_box(slide, theme, bx, by, bw, bh, _arch_label(box),
                  box.get("note", "") if isinstance(box, dict) else "",
                  fill=theme.c["white"], border=theme.c["muted"])
    _place_chips(slide, theme, drawn)


def render_nested_boxes(slide, theme, data, deck, page):
    """入れ子範囲図: 四角の包含で範囲の絞り込みを示す。layers:[{label,value,note?}] 外側から内側の順"""
    y = header(slide, theme, data)
    layers = data["layers"]
    top = y + 0.15
    diag_w, diag_h = 6.9, H - top - 1.35
    n = len(layers)
    step_x = diag_w * 0.17
    step_y = diag_h * 0.2
    shades = _shades(theme, 6)
    for i, layer in enumerate(layers):
        x = MARGIN
        cy = top + i * step_y
        w = diag_w - i * step_x
        h = diag_h - i * step_y
        fill = shades[int(round((n - 1 - i) * 5 / max(n, 1)))] if n > 1 else theme.c["primary"]
        add_rect(slide, theme, x, cy, w, h, fill, rounded=True)
        dark = fill == theme.c["primary"] or i == n - 1
        text_color = theme.c["white"] if dark else theme.c["primary"]
        if i == n - 1:
            add_text(slide, theme, x + 0.2, cy + h / 2 - 0.55, w - 0.4, 0.45,
                     layer["label"], size=15, bold=True, color=text_color,
                     align=PP_ALIGN.CENTER)
            add_text(slide, theme, x + 0.2, cy + h / 2 - 0.05, w - 0.4, 0.6,
                     str(layer.get("value", "")), size=22, bold=True, color=text_color,
                     align=PP_ALIGN.CENTER)
        else:
            add_text(slide, theme, x + 0.25, cy + 0.08, w - 0.5, 0.4, layer["label"],
                     size=13.5, bold=True, color=text_color)
            add_text(slide, theme, x + 0.25, cy + 0.42, w - 0.5, 0.45,
                     str(layer.get("value", "")), size=17, bold=True, color=text_color)
    caption = data.get("caption", "面積は定量ではなく、範囲の包含関係を表す")
    add_text(slide, theme, MARGIN, top + diag_h + 0.08, diag_w, 0.35, caption,
             size=11, color=theme.c["muted"])
    lx = MARGIN + diag_w + 0.5
    lw = CONTENT_W - diag_w - 0.5
    row_h = min(1.25, diag_h / n)
    for i, layer in enumerate(layers):
        ry = top + i * row_h
        fill = shades[int(round((n - 1 - i) * 5 / max(n, 1)))] if n > 1 else theme.c["primary"]
        add_rect(slide, theme, lx, ry + 0.12, 0.3, 0.3, fill, rounded=True)
        add_text(slide, theme, lx + 0.5, ry, lw - 0.5, 0.42, layer["label"], size=15,
                 bold=True, color=theme.c["primary"])
        value_text = str(layer.get("value", ""))
        note_text = layer.get("note", "")
        add_text(slide, theme, lx + 0.5, ry + 0.44, lw - 0.5, 0.45, value_text,
                 size=15, bold=True, color=theme.c["accent"])
        if note_text:
            add_text(slide, theme, lx + 0.5, ry + 0.82, lw - 0.5, 0.4, note_text,
                     size=11.5, color=theme.c["muted"])


def render_timetable(slide, theme, data, deck, page):
    """時間割: 1日の時刻順の予定。events:[{time,label,note?}]"""
    y = header(slide, theme, data)
    events = data["events"]
    top = y + 0.15
    avail_h = H - top - 0.85
    row_h = avail_h / max(len(events), 1)
    axis_x = MARGIN + 1.6
    add_line(slide, theme, axis_x, top + row_h / 2, axis_x,
             top + row_h * (len(events) - 0.5), theme.c["light"], width=4.5)
    card_x = axis_x + 0.45
    card_w = CONTENT_W - (card_x - MARGIN)
    for i, ev in enumerate(events):
        cy = top + i * row_h
        center = cy + row_h / 2
        add_text(slide, theme, MARGIN, cy, 1.35, row_h, ev["time"], size=14, bold=True,
                 color=theme.c["primary"], align=PP_ALIGN.RIGHT,
                 anchor=MSO_ANCHOR.MIDDLE)
        add_circle(slide, theme, axis_x, center, 0.22, theme.c["primary"])
        add_rect(slide, theme, card_x, cy + 0.05, card_w, row_h - 0.1,
                 theme.c["light"] if i % 2 == 0 else theme.c["white"],
                 rounded=True, line=None if i % 2 == 0 else theme.c["muted"])
        note = ev.get("note", "")
        if note and row_h >= 0.62:
            add_text(slide, theme, card_x + 0.25, cy + 0.07, card_w - 0.5, row_h * 0.5,
                     ev["label"], size=14.5, bold=True, color=theme.c["text"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
            add_text(slide, theme, card_x + 0.25, cy + row_h * 0.52, card_w - 0.5,
                     row_h * 0.42, note, size=11.5, color=theme.c["muted"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
        else:
            add_text(slide, theme, card_x + 0.25, cy, card_w * 0.55, row_h, ev["label"],
                     size=14, bold=True, color=theme.c["text"],
                     anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)
            if note:
                add_text(slide, theme, card_x + card_w * 0.6, cy, card_w * 0.37, row_h,
                         note, size=11.5, color=theme.c["muted"],
                         anchor=MSO_ANCHOR.MIDDLE, line_spacing=1.1)


RENDERERS = {
    "cover": render_cover,
    "agenda": render_agenda,
    "section": render_section,
    "message_bullets": render_message_bullets,
    "comparison": render_comparison,
    "three_cards": render_three_cards,
    "kpi": render_kpi,
    "process": render_process,
    "timeline": render_timeline,
    "table": render_table,
    "bar_chart": render_bar_chart,
    "layers": render_layers,
    "matrix": render_matrix,
    "next_actions": render_next_actions,
    "exec_summary": render_exec_summary,
    "pyramid": render_pyramid,
    "issue_tree": render_issue_tree,
    "kpi_tree": render_kpi_tree,
    "decomposition_tree": render_decomposition_tree,
    "workflow_flow": render_workflow_flow,
    "swimlane": render_swimlane,
    "logic_model": render_logic_model,
    "causal_loop": render_causal_loop,
    "venn": render_venn,
    "funnel": render_funnel,
    "three_c": render_three_c,
    "seven_s": render_seven_s,
    "value_chain": render_value_chain,
    "profile_card": render_profile_card,
    "customer_journey": render_customer_journey,
    "as_is_to_be": render_as_is_to_be,
    "survey_voices": render_survey_voices,
    "argument_table": render_argument_table,
    "hypothesis_validation": render_hypothesis_validation,
    "evaluation_table": render_evaluation_table,
    "heatmap": render_heatmap,
    "matrix_plot": render_matrix_plot,
    "bubble_chart": render_bubble_chart,
    "bcg_matrix": render_bcg_matrix,
    "nine_box": render_nine_box,
    "marimekko": render_marimekko,
    "line_chart": render_line_chart,
    "slope_chart": render_slope_chart,
    "stacked_bar": render_stacked_bar,
    "pie_chart": render_pie_chart,
    "scatter": render_scatter,
    "waterfall": render_waterfall,
    "pareto": render_pareto,
    "football_field": render_football_field,
    "tornado": render_tornado,
    "cost_curve": render_cost_curve,
    "roadmap_matrix": render_roadmap_matrix,
    "gantt": render_gantt,
    "arrow_timeline": render_arrow_timeline,
    "vertical_timeline": render_vertical_timeline,
    "phase_map": render_phase_map,
    "stair_steps": render_stair_steps,
    "cycle": render_cycle,
    "issue_map": render_issue_map,
    "section_agenda": render_section_agenda,
    "back_cover": render_back_cover,
    "chart_insight": render_chart_insight,
    "big_numbers": render_big_numbers,
    "axis_table": render_axis_table,
    "premise_conclusion": render_premise_conclusion,
    "issue_action": render_issue_action,
    "claim_panel": render_claim_panel,
    "pillars": render_pillars,
    "decision": render_decision,
    "appendix_divider": render_appendix_divider,
    "ring_framework": render_ring_framework,
    "hub_spoke": render_hub_spoke,
    "four_panel_grid": render_four_panel_grid,
    "mirrored_comparison": render_mirrored_comparison,
    "pricing_plans": render_pricing_plans,
    "message_page": render_message_page,
    "photo_grid": render_photo_grid,
    "donut_ratio": render_donut_ratio,
    "kpi_dashboard": render_kpi_dashboard,
    "segment_rows": render_segment_rows,
    "numbers_grid": render_numbers_grid,
    "contents_facts": render_contents_facts,
    "quote_page": render_quote_page,
    "methodology": render_methodology,
    "findings_columns": render_findings_columns,
    "panel_chart": render_panel_chart,
    "at_a_glance": render_at_a_glance,
    "dumbbell": render_dumbbell,
    "effect_arrow": render_effect_arrow,
    "expanding_circles": render_expanding_circles,
    "team_grid": render_team_grid,
    "screenshot_guide": render_screenshot_guide,
    "phase_detail": render_phase_detail,
    "metaphor": render_metaphor,
    "experience_curve": render_experience_curve,
    "concentric_roadmap": render_concentric_roadmap,
    "growth_curve_roadmap": render_growth_curve_roadmap,
    "growth_arrow": render_growth_arrow,
    "decision_flow": render_decision_flow,
    "do_dont_flow": render_do_dont_flow,
    "issue_evidence": render_issue_evidence,
    "question_page": render_question_page,
    "allocation_donuts": render_allocation_donuts,
    "freeform": render_freeform,
    "bar_table": render_bar_table,
    "calculation_bridge": render_calculation_bridge,
    "estimate_model": render_estimate_model,
    "initiative_one_pager": render_initiative_one_pager,
    "org_chart": render_org_chart,
    "landscape": render_landscape,
    "map_japan": render_map_japan,
    "stacked_area": render_stacked_area,
    "survey_bars": render_survey_bars,
    "panel_layout": render_panel_layout,
    "company_profile": render_company_profile,
    "case_study": render_case_study,
    "business_model": render_business_model,
    "qa": render_qa,
    "ranking": render_ranking,
    "horizontal_bar": render_horizontal_bar,
    "mid_term_plan": render_mid_term_plan,
    "cash_allocation": render_cash_allocation,
    "value_creation": render_value_creation,
    "materiality": render_materiality,
    "sequence_diagram": render_sequence_diagram,
    "architecture_mesh": render_architecture_mesh,
    "architecture_bridge": render_architecture_bridge,
    "architecture_boundary": render_architecture_boundary,
    "nested_boxes": render_nested_boxes,
    "timetable": render_timetable,
}

NO_FOOTER = {"cover", "section", "section_agenda", "back_cover", "appendix_divider", "message_page", "quote_page", "question_page"}


def build(deck, out_path):
    resolved = resolve_deck(deck)
    theme = Theme(resolved.get("theme"))
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    for page, data in enumerate(resolved["slides"], start=1):
        tid = data["template"]
        if tid not in RENDERERS:
            raise SystemExit(f"未知のテンプレート: {tid}（catalog.json を確認）")
        slide = prs.slides.add_slide(blank)
        set_bg(slide, theme.c["white"])
        RENDERERS[tid](slide, theme, data, resolved, page)
        apply_composition(slide, theme, data)
        apply_status_overlay(slide, theme, data)
        if tid not in NO_FOOTER:
            footer(slide, theme, resolved, page, data)
        if data.get("notes"):
            slide.notes_slide.notes_text_frame.text = data["notes"]
    prs.save(out_path)


def main():
    parser = argparse.ArgumentParser(description="デッキJSONからPPTXを生成する")
    parser.add_argument("deck")
    parser.add_argument("out")
    parser.add_argument("--sources-out", help="出典ワークブック（xlsx）の出力先")
    parser.add_argument("--strict", action="store_true",
                        help="コンサル任意機能の検査エラーがあれば生成しない")
    args = parser.parse_args()
    with open(args.deck, encoding="utf-8") as f:
        deck = json.load(f)
    errors, warnings = validate_deck(deck)
    for warning in warnings:
        print(f"WARN: {warning}")
    if errors:
        for error in errors:
            print(f"ERROR: {error}")
        if args.strict or deck.get("mode") in ("consulting", "deep"):
            raise SystemExit(1)
    build(deck, args.out)
    print(f"生成完了: {args.out}（{len(deck['slides'])}枚）")
    if args.sources_out:
        build_sources_workbook(deck, args.sources_out)
        print(f"出典Excel生成完了: {args.sources_out}")


if __name__ == "__main__":
    main()
