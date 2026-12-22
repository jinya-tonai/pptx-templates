"""共通基盤：テーマ・定数・描画ヘルパー（旧 build_pptx.py の非レンダラー部）。"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from deck_spec import build_sources_workbook, resolve_deck, validate_deck  # noqa: E402,F401

from pptx import Presentation  # noqa: E402,F401
from pptx.chart.data import CategoryChartData  # noqa: E402,F401
from pptx.dml.color import RGBColor  # noqa: E402,F401
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION  # noqa: E402,F401
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE  # noqa: E402,F401
import math  # noqa: E402,F401
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402,F401
from pptx.oxml.ns import qn  # noqa: E402,F401
from pptx.util import Inches, Pt  # noqa: E402,F401

import json  # noqa: E402,F401

__all__ = ['CONTENT_W', 'CategoryChartData', 'DEFAULT_THEME', 'H', 'Inches', 'MARGIN', 'MSO_ANCHOR', 'MSO_CONNECTOR', 'MSO_SHAPE', 'NO_FOOTER', 'PP_ALIGN', 'PREFECTURE_TILES', 'Presentation', 'Pt', 'RGBColor', 'Theme', 'W', 'XL_CHART_TYPE', 'XL_LABEL_POSITION', 'XL_LEGEND_POSITION', '_arc_points', '_arch_box', '_arch_label', '_box', '_box_edge', '_bubble', '_chip_width', '_display_of', '_link_chip', '_native_chart', '_place_chips', '_plot_area', '_range_bars', '_set_run', '_shades', '_side_box', '_style_cell', '_tree', '_two_columns', '_value_of', 'add_circle', 'add_harvey', 'add_line', 'add_poly', 'add_rect', 'add_text', 'apply_composition', 'apply_status_overlay', 'build_sources_workbook', 'bullet_block', 'footer', 'header', 'json', 'math', 'os', 'qn', 'resolve_deck', 'rgb', 'set_bg', 'sys', 'validate_deck']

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
    "font": "Meiryo UI",
    "font_en": "Meiryo UI",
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
    # 英数字は欧文フォント、和文は和文フォント（既定は両方Meiryo UI。NG9・暗黙17）
    for tag, face in (("a:latin", theme.font_en), ("a:ea", theme.font), ("a:cs", theme.font_en)):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", face)

def add_text(slide, theme, x, y, w, h, text, size=16, bold=False, color=None,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.25):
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
    # RULES.md N.5.1: 角丸は高さ0.4in未満の小さなピルだけ。それ以外は直角にする
    rounded = rounded and h < 0.4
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
    # data["message"]（タイトル直下の説明行）は RULES.md N.3 により描画しない。lint_deck が警告する
    return y + 0.15

def footer(slide, theme, deck, page, data=None):
    data = data or {}
    lines = []
    # 入力に「注：」「出所：」が付いていても二重にしない
    for key, label in (("note", "注"), ("source", "出所")):
        text = str(data.get(key, "")).strip()
        if text:
            lines.append(text if text.startswith((label + "：", label + ":")) else f"{label}：{text}")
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

def _style_cell(cell, theme, text, size, bold, color, fill, align=PP_ALIGN.LEFT, rule=None):
    """fill=None で塗りなし。rule=(色, pt) で下罫線だけ引く（RULES.md N.6）。"""
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.16)
    cell.margin_right = Inches(0.12)
    cell.margin_top = Inches(0.04)
    cell.margin_bottom = Inches(0.04)
    if fill is None:
        cell.fill.background()
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    if rule is not None or fill is None:
        from lxml import etree
        from pptx.oxml.ns import qn
        tcPr = cell._tc.get_or_add_tcPr()
        for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
            for old in tcPr.findall(qn(tag)):
                tcPr.remove(old)
            ln = etree.Element(qn(tag))
            if tag == "a:lnB" and rule is not None:
                ln.set("w", str(int(rule[1] * 12700)))
                sf = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr")).set("val", str(rule[0]))
            else:
                ln.set("w", "0")
                etree.SubElement(ln, qn("a:noFill"))
            tcPr.insert(i, ln)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.text = ""
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.15
    run = p.add_run()
    run.text = str(text)
    _set_run(run, theme, size, bold, color)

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

def _side_box(slide, theme, x, y, w, h, head, bullets, head_fill):
    add_rect(slide, theme, x, y, w, h, theme.c["white"], line=theme.c["muted"])
    add_rect(slide, theme, x, y, w, 0.58, head_fill)
    add_text(slide, theme, x + 0.25, y, w - 0.5, 0.58, head, size=16, bold=True,
             color=theme.c["white"], anchor=MSO_ANCHOR.MIDDLE)
    bullet_block(slide, theme, x + 0.28, y + 0.66, w - 0.56, bullets,
                 gap=0.04, head_size=13.5, body_size=11.5,
                 head_h=0.3, body_h=0.34)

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
    # 値軸は桁区切りで出す（@taku_ppt 2026-12-20 積み上げ棒グラフ編集法）。
    # 100%積み上げだけは軸が割合表示なので 0% 形式にする（#,##0 にすると 0/1 表示になる）
    try:
        fmt = "0%" if chart_type == XL_CHART_TYPE.COLUMN_STACKED_100 else "#,##0"
        chart.value_axis.tick_labels.number_format = fmt
        chart.value_axis.tick_labels.number_format_is_linked = False
    except Exception:
        pass
    chart.value_axis.has_major_gridlines = False
    # 棒系は要素の間隔90%を既定とし、積み上げは重なり100%（同上。既定150%は間延びする）
    try:
        plot = chart.plots[0]
        plot.gap_width = 90
        if "STACKED" in str(chart_type):
            plot.overlap = 100
    except Exception:
        pass
    # 内訳データラベル（同上。積み上げ棒は render_stacked_bar が既定ONにする）
    if data.get("labels"):
        try:
            plot = chart.plots[0]
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format = "#,##0"
            dl.number_format_is_linked = False
            dl.font.size = Pt(11)
            dl.font.name = theme.font
            dl.font.color.rgb = theme.c["white"]
            dl.position = XL_LABEL_POSITION.INSIDE_END
        except Exception:
            pass
    return chart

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

def _shades(theme, n):
    base = [theme.c["primary"], rgb("35648F"), rgb("5B84A8"), rgb("87A9C4"),
            rgb("B4C9DA"), rgb("D7E3EE")]
    return [base[min(i, len(base) - 1)] for i in range(n)]

def _value_of(item, default=0):
    if isinstance(item, dict):
        return item.get("value", default)
    return item if isinstance(item, (int, float)) else default

def _display_of(item):
    if isinstance(item, dict):
        return str(item.get("display") or item.get("label") or item.get("value", ""))
    return str(item)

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

NO_FOOTER = {"cover", "section", "section_agenda", "back_cover", "appendix_divider", "message_page", "quote_page", "question_page"}
