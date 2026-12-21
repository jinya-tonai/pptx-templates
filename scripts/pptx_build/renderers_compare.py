"""比較の型：比較・表（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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
