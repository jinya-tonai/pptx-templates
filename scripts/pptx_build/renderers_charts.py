"""数値の型：グラフ・数値（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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

def render_table(slide, theme, data, deck, page):
    y = header(slide, theme, data)
    headers = data["headers"]
    rows = data["rows"]
    n_rows, n_cols = len(rows) + 1, len(headers)
    table_h = min(0.72 * n_rows, H - y - 1.0)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN), Inches(y + 0.1),
                                   Inches(CONTENT_W), Inches(table_h))
    table = shape.table
    table.first_row = False  # 見出しの塗り・縞は使わない（RULES.md N.6）
    table.horz_banding = False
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
        # 見出しは本文+2pt・太字・濃色、塗らずに下の太い濃色罫（本文13.5pt、軸は+4pt）
        _style_cell(table.cell(0, j), theme, htxt, 15.5, True,
                    theme.c["primary"], None, rule=(theme.c["primary"], 1.8))
    for i, row in enumerate(rows):
        last = i == len(rows) - 1
        for j, val in enumerate(row):
            _style_cell(table.cell(i + 1, j), theme, val, 17.5 if j == 0 else 13.5, j == 0,
                        theme.c["primary"] if j == 0 else theme.c["text"], None,
                        rule=None if last else (theme.c["light"], 0.75))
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
    # 値軸は桁区切り、要素の間隔は90%（@taku_ppt 2026-12-20、_native_chartと共通）
    try:
        chart.value_axis.tick_labels.number_format = "#,##0"
        chart.value_axis.tick_labels.number_format_is_linked = False
        chart.plots[0].gap_width = 90
    except Exception:
        pass
    # 値はデータラベルで直接示す（RULES.md F.3・F.5）。消すときだけ labels:false
    if data.get("labels", True):
        try:
            plot = chart.plots[0]
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format = "#,##0"
            dl.number_format_is_linked = False
            dl.font.size = Pt(12)
            dl.font.name = theme.font
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
        except Exception:
            pass
    # 注目カテゴリだけ主役色、ほかは薄いグレー（RULES.md D.2・F.1）。系列が1つのときだけ
    hi = data.get("highlight")
    if isinstance(hi, str) and hi in data["categories"]:
        hi = data["categories"].index(hi)
    if isinstance(hi, int) and len(data["series"]) == 1 and 0 <= hi < len(data["categories"]):
        for i in range(len(data["categories"])):
            pt = chart.series[0].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = theme.c["accent"] if i == hi else rgb("C5CCD3")
    # note は共通フッター（注：）が描くので、ここでは描かない（二重に重なっていた）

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

def render_bubble_chart(slide, theme, data, deck, page):
    _bubble(slide, theme, data)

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
    # 内訳ラベルは既定ON（@taku_ppt 2026-12-20）。消すときは "labels": false
    data = {**data, "labels": data.get("labels", True)}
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
