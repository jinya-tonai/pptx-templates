"""領域別の型：IR・紹介・事業内容・提言・提案・求人情報（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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
