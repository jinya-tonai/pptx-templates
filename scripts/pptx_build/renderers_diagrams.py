"""図解の型（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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

def render_issue_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data)

def render_kpi_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data, root_fill=theme.c["accent"])

def render_decomposition_tree(slide, theme, data, deck, page):
    _tree(slide, theme, data)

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
