"""流れと因果の型：流れ・因果（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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
