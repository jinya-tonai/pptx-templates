"""基本の型：資料の枠・導入・本文・要約・締め・構成（catalog.json の category で分類）。"""
from .core import *  # noqa: F401,F403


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

def render_appendix_divider(slide, theme, data, deck, page):
    set_bg(slide, theme.c["light"])
    add_text(slide, theme, MARGIN, 2.7, CONTENT_W, 0.6, "APPENDIX", size=16,
             bold=True, color=theme.c["accent"])
    add_text(slide, theme, MARGIN, 3.3, CONTENT_W, 1.0,
             data.get("title", "付録"), size=36, bold=True, color=theme.c["primary"])
    if data.get("body"):
        add_text(slide, theme, MARGIN, 4.45, CONTENT_W, 0.6, data["body"], size=15,
                 color=theme.c["muted"])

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
