#!/usr/bin/env python3
"""デッキJSONを rules/RULES.md の機械チェック可能な項目で検査する。

使い方: python3 lint_deck.py deck.json
終了コード: エラーがあれば1、警告のみなら0。
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deck_spec import validate_deck  # noqa: E402

# リード文で避ける表現（指摘メモ）
LEAD_NG = ["下記に示す", "以下の通り", "整理しました", "について", "に関して", "ついては"]
# 漢字で書く必要がない言葉（NG10）
KANJI_NG = {"尚": "なお", "等": "など", "全て": "すべて", "又": "また",
            "例えば": "たとえば", "所謂": "いわゆる"}
# AI臭ワード（高確度のものだけ。言い換えは rules/RULES.md K節）
AI_SMELL = ["まさに", "いわば", "圧倒的に", "画期的", "革新的", "次世代の",
            "と言っても過言ではない", "に他なりません", "シナジー", "シームレス",
            "エンドツーエンド", "ブラッシュアップ", "寄り添い", "伴走し",
            "さらなる高み", "変化の激しい時代", "現代において",
            "することが可能です", "と言えるでしょう", "と考えられます",
            "詳細は別途", "追ってご連絡", "今後検討してまいります",
            "いかがでしたでしょうか", "ぜひご検討ください", "鍵となる", "肝となる"]
PLACEHOLDER = ["Text ", "ラベル ", "TODO", "Lorem", "画像挿入予定"]


def _load_catalog():
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "..", "templates", "catalog.json")
    try:
        with open(path, encoding="utf-8") as f:
            return {t["id"]: t for t in json.load(f)["templates"]}
    except Exception:
        return {}


CATALOG = _load_catalog()


# カタログで body:{...} と書く型は、実データでは内側のキーを直接持つ。
# その場合は内側の必須キーを検査する（レンダラーの必須参照に対応）。
BODY_REQUIRED = {
    "bar_table": ["columns", "rows"],
    "calculation_bridge": ["terms"],
    "estimate_model": ["drivers"],
    "initiative_one_pager": ["aim", "rows"],
    "org_chart": ["nodes"],
    "landscape": ["segments"],
    "map_japan": ["values"],
    "stacked_area": ["categories", "series"],
    "survey_bars": ["question", "rows"],
    "panel_layout": ["panels"],
}


def _required_slots(tid):
    """カタログのslots定義から必須スロットを導く（must_haveの機械チェック分）。

    任意・既定値あり・末尾「?」のスロットは任意として扱う。titleは別途検査する。
    """
    template = CATALOG.get(tid)
    if not template:
        return []
    required = []
    for key, desc in template.get("slots", {}).items():
        if key == "title":
            continue
        if key == "body":
            required.extend(BODY_REQUIRED.get(tid, []))
            continue
        text = str(desc)
        if "任意" in text or text.rstrip().endswith("?"):
            continue
        if "既定" in text and "必須" not in text:
            continue
        required.append(key)
    return required


def _slot_value(slide, key):
    if key in slide:
        return slide[key]
    body = slide.get("body")
    if isinstance(body, dict):
        return body.get(key)
    return None


# 型ごとのスロット個数（catalog.json の count と対応。hiのみは上限チェック）
COUNT_CHECKS = [
    ("agenda", "items", 3, 6), ("message_bullets", "bullets", 2, 5),
    ("three_cards", "cards", 3, 3), ("kpi", "metrics", 2, 4),
    ("process", "steps", 3, 5), ("timeline", "events", 3, 6),
    ("stair_steps", "steps", 3, 5), ("phase_map", "phases", 4, 4),
    ("cycle", "phases", 4, 4), ("pie_chart", "items", 2, 5),
    ("sequence_diagram", "actors", 2, 5), ("sequence_diagram", "messages", 2, 8),
    ("exec_summary", "rows", 3, 4), ("pyramid", "reasons", 3, 3),
    ("survey_voices", "voices", 2, 3), ("logic_model", "stages", 4, 4),
    ("causal_loop", "nodes", 3, 4), ("funnel", "stages", 3, 5),
    ("seven_s", "items", 6, 6), ("arrow_timeline", "events", 3, 5),
    ("vertical_timeline", "events", 3, 5), ("concentric_roadmap", "phases", 3, 3),
    ("growth_curve_roadmap", "phases", 3, 4), ("growth_arrow", "phases", 3, 3),
    ("issue_map", "rows", 3, 6), ("chart_insight", "insights", 2, 4),
    ("big_numbers", "rows", 3, 5), ("issue_action", "rows", 3, 5),
    ("claim_panel", "bullets", 2, 4), ("pillars", "pillars", 2, 4),
    ("ring_framework", "items", 3, 6), ("hub_spoke", "items", 3, 6),
    ("four_panel_grid", "items", 4, 4), ("donut_ratio", "items", 1, 3),
    ("segment_rows", "rows", 3, 5), ("findings_columns", "items", 3, 6),
    ("at_a_glance", "bullets", 3, 4), ("expanding_circles", "items", 3, 4),
    ("allocation_donuts", "items", 3, 4), ("company_profile", "rows", 4, 8),
    ("company_profile", "facts", None, 4), ("case_study", "results", None, 3),
    ("qa", "items", 2, 4), ("ranking", "items", 2, 7),
    ("horizontal_bar", "items", 2, 8), ("mid_term_plan", "targets", None, 4),
    ("mid_term_plan", "pillars", None, 4), ("cash_allocation", "sources", None, 5),
    ("cash_allocation", "uses", None, 5), ("value_creation", "stages", 4, 4),
    ("materiality", "items", None, 6), ("layers", "layers", 2, 5),
    ("matrix", "quadrants", 4, 4), ("customer_journey", "steps", 4, 6),
    ("workflow_flow", "steps", 4, 7), ("swimlane", "lanes", 2, 4),
    ("swimlane", "steps", None, 8), ("bar_chart", "categories", None, 8),
    ("line_chart", "categories", None, 12), ("line_chart", "series", None, 4),
    ("stacked_bar", "categories", None, 8), ("stacked_bar", "series", None, 5),
    ("slope_chart", "items", None, 8), ("waterfall", "deltas", None, 7),
    ("pareto", "items", None, 10), ("scatter", "points", None, 20),
    ("bubble_chart", "points", None, 10), ("bcg_matrix", "points", None, 8),
    ("nine_box", "points", None, 10), ("marimekko", "columns", None, 6),
    ("heatmap", "row_labels", None, 8), ("heatmap", "col_labels", None, 8),
    ("matrix_plot", "items", None, 10), ("football_field", "rows", 3, 5),
    ("tornado", "rows", 3, 8), ("cost_curve", "items", None, 8),
    ("experience_curve", "points", None, 12), ("roadmap_matrix", "periods", 3, 5),
    ("roadmap_matrix", "rows", None, 6), ("gantt", "tasks", None, 10),
    ("evaluation_table", "options", 2, 4), ("evaluation_table", "criteria", None, 6),
    ("argument_table", "rows", None, 6), ("hypothesis_validation", "rows", 3, 5),
    ("mirrored_comparison", "rows", 3, 6), ("pricing_plans", "plans", 2, 4),
    ("panel_layout", "panels", 2, 4), ("survey_bars", "rows", None, 6),
    ("bar_table", "rows", None, 8), ("initiative_one_pager", "rows", None, 6),
    ("landscape", "segments", 3, 5), ("calculation_bridge", "terms", None, 5),
    ("estimate_model", "drivers", None, 5),
    ("photo_grid", "items", None, 8), ("numbers_grid", "items", None, 8),
    ("team_grid", "members", None, 8), ("screenshot_guide", "steps", None, 5),
    ("decision_flow", "steps", 3, 5), ("do_dont_flow", "rows", 2, 2),
    ("issue_evidence", "issues", None, 3), ("issue_evidence", "stats", None, 4),
    ("contents_facts", "chapters", None, 6), ("contents_facts", "facts", None, 4),
    ("methodology", "attributes", None, 4), ("dumbbell", "rows", 3, 8),
    ("architecture_mesh", "zones", 2, 4), ("architecture_mesh", "links", None, 8),
    ("architecture_bridge", "bridges", 1, 6),
    ("architecture_boundary", "inside", 2, 6), ("architecture_boundary", "outside", 1, 4),
    ("architecture_boundary", "flows", 1, 6), ("nested_boxes", "layers", 2, 4),
    ("timetable", "events", 5, 10),
]

# ネストしたスロットの個数チェック: (型, キーの経路, 下限, 上限)
NESTED_COUNT_CHECKS = [
    ("architecture_bridge", ("upper", "items"), 2, 5),
    ("architecture_bridge", ("lower", "items"), 2, 5),
]


def _label_of(item):
    if isinstance(item, str):
        return item
    if isinstance(item, dict):
        return item.get("label") or item.get("head") or item.get("name") or ""
    return ""


def _count_warning(idx, tid, key, lo, hi, actual):
    if lo is not None and actual < lo:
        return (f"p.{idx} [{tid}] {key}は{lo}〜{hi}個が目安（現在{actual}個）。"
                "型の選び分け基準（count）を確認")
    if hi is not None and actual > hi:
        return (f"p.{idx} [{tid}] {key}は{hi}個までが目安（現在{actual}個）。"
                "文字を小さくせず分割か型変更を検討")
    return None


def iter_texts(obj, path=""):
    if isinstance(obj, str):
        yield path, obj
    elif isinstance(obj, dict):
        for k, v in obj.items():
            yield from iter_texts(v, f"{path}.{k}" if path else k)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from iter_texts(v, f"{path}[{i}]")


def lint(deck):
    errors, warnings = [], []
    slides = deck.get("slides", [])
    titles = []
    for idx, slide in enumerate(slides, start=1):
        tid = slide.get("template", "?")
        title = slide.get("title", "")
        if tid not in ("cover", "section", "agenda", "quote_page", "section_agenda", "back_cover", "appendix_divider", "question_page") and not title:
            errors.append(f"p.{idx} [{tid}] リード文（title）がない。スライドは必ずリード文から書く")
        if title:
            titles.append(title)
            for ng in LEAD_NG:
                if ng in title:
                    warnings.append(f"p.{idx} リード文に「{ng}」が含まれる（冗長表現、指摘メモ）")
            if len(title) > 60:
                warnings.append(f"p.{idx} リード文が{len(title)}字。1〜2文・2行までに言い切る")
            if title.rstrip().endswith(("です", "ます", "でした", "ました")):
                warnings.append(f"p.{idx} タイトルは常体で言い切る（です・ますで終えない）")
            if re.search(r"\d+つの|\d+段|\d+個の", title):
                warnings.append(f"p.{idx} タイトルに中身の個数を入れない（数が軸になる）")
            if "：" in title.split("\n")[0][:14] or ":" in title.split("\n")[0][:14]:
                warnings.append(f"p.{idx} タイトルに「見出しラベル：」を前置きしない")
        # 箇条書き: 1ポチ1文・50字以内・句点なし（核心9）
        for path, text in iter_texts(slide):
            if "bullets" in path or path.endswith(".summary") or "summary[" in path:
                body = text.strip()
                if body.endswith("。"):
                    warnings.append(f"p.{idx} {path}: 箇条書きに句点がある「…{body[-14:]}」")
                if len(body) > 50:
                    warnings.append(f"p.{idx} {path}: 箇条書きが{len(body)}字（50字以内）")
        # 漢字の開き（NG10）
        for path, text in iter_texts(slide):
            for kanji, kana in KANJI_NG.items():
                if kanji in text:
                    warnings.append(f"p.{idx} {path}: 「{kanji}」は「{kana}」とひらがなに開く")
                    break
        # 数値と単位の半角スペース（暗黙4）: 30kg → 30 kg
        for path, text in iter_texts(slide):
            m = re.search(r"\d(kg|mg|ml|mL|cm|mm|km|g|m)(?![a-zA-Z])", text)
            if m:
                warnings.append(f"p.{idx} {path}: 数値と単位の間に半角スペース（例: 30 kg）")
                break
        # 範囲はエヌダッシュ（暗黙11）: 20-30歳
        for path, text in iter_texts(slide):
            cleaned = re.sub(r"\d{4}-\d{1,2}-\d{1,2}", "", text)
            if re.search(r"\d-\d", cleaned) and "template" not in path:
                warnings.append(f"p.{idx} {path}: 範囲はハイフンではなくエヌダッシュ（20–30）")
                break
        # グラフ・表には注/出所（パーツ20）
        if tid in ("bar_chart", "line_chart", "stacked_bar", "pie_chart", "scatter",
                   "waterfall", "pareto", "slope_chart", "bubble_chart", "marimekko",
                   "table", "argument_table", "evaluation_table", "heatmap",
                   "football_field", "tornado", "cost_curve", "survey_voices",
                   "nested_boxes"):
            if not slide.get("source"):
                warnings.append(f"p.{idx} [{tid}] 出所（source）がない")
        # AI臭ワード・伏せ字
        for path, text in iter_texts(slide):
            for word in AI_SMELL:
                if word in text:
                    warnings.append(f"p.{idx} {path}: AI臭ワード「{word}」を素の言葉に置き換える")
                    break
            for word in PLACEHOLDER:
                if word in text:
                    errors.append(f"p.{idx} {path}: 伏せ字・仮置き「{word}」が残っている")
                    break
        # 必須スロットの欠落（must_haveの機械チェック分）
        for key in _required_slots(tid):
            value = _slot_value(slide, key)
            if value is None or value == "" or value == [] or value == {}:
                errors.append(f"p.{idx} [{tid}] 必須スロット {key} がない"
                              "（型のmust_haveを満たさない）")
        # 型ごとのスロット個数（catalog.json の count に対応）
        for t, key, lo, hi in COUNT_CHECKS:
            if tid == t and isinstance(_slot_value(slide, key), list):
                warning = _count_warning(idx, tid, key, lo, hi, len(_slot_value(slide, key)))
                if warning:
                    warnings.append(warning)
        for t, path, lo, hi in NESTED_COUNT_CHECKS:
            if tid != t:
                continue
            node = slide
            for part in path:
                node = node.get(part) if isinstance(node, dict) else None
            if isinstance(node, list):
                warning = _count_warning(idx, tid, ".".join(path), lo, hi, len(node))
                if warning:
                    warnings.append(warning)
        if tid == "table" and len(slide.get("rows", [])) > 8:
            warnings.append(f"p.{idx} [table] 行数が{len(slide['rows'])}行（8行までが目安）。"
                            "文字を小さくせず分割か型変更を検討")
        # 構成系の型: 区画ごとの箱数と、接続の参照先
        if tid == "architecture_mesh":
            labels = []
            for zone in slide.get("zones", []):
                boxes = zone.get("boxes", []) if isinstance(zone, dict) else []
                warning = _count_warning(idx, tid, f"zones[{zone.get('label', '?')}].boxes",
                                         2, 5, len(boxes))
                if warning:
                    warnings.append(warning)
                labels.extend(_label_of(b) for b in boxes)
            if len(labels) != len(set(labels)):
                warnings.append(f"p.{idx} [{tid}] 箱のlabelが重複している（接続の参照が曖昧になる）")
            for link in slide.get("links", []):
                for side in ("from", "to"):
                    if link.get(side) not in labels:
                        errors.append(f"p.{idx} [{tid}] linksの{side}「{link.get(side)}」"
                                      "に対応する箱がない（接続が描画されない）")
        if tid == "architecture_bridge":
            upper_labels = [_label_of(it) for it in slide.get("upper", {}).get("items", [])]
            lower_labels = [_label_of(it) for it in slide.get("lower", {}).get("items", [])]
            for bridge in slide.get("bridges", []):
                if bridge.get("upper_item") not in upper_labels:
                    errors.append(f"p.{idx} [{tid}] bridgesのupper_item"
                                  f"「{bridge.get('upper_item')}」が上段にない")
                if bridge.get("lower_item") not in lower_labels:
                    errors.append(f"p.{idx} [{tid}] bridgesのlower_item"
                                  f"「{bridge.get('lower_item')}」が下段にない")
        if tid == "architecture_boundary":
            labels = [_label_of(b) for b in slide.get("inside", [])] + \
                     [_label_of(b) for b in slide.get("outside", [])]
            if len(labels) != len(set(labels)):
                warnings.append(f"p.{idx} [{tid}] 箱のlabelが重複している（流れの参照が曖昧になる）")
            for flow in slide.get("flows", []):
                for side in ("from", "to"):
                    if flow.get(side) not in labels:
                        errors.append(f"p.{idx} [{tid}] flowsの{side}「{flow.get(side)}」"
                                      "に対応する箱がない（流れが描画されない）")
    # 同じリード文を別ページで使い回さない（縦読みで話が進まない）
    seen = {}
    for idx, slide in enumerate(slides, start=1):
        title = slide.get("title", "").strip()
        if not title:
            continue
        if title in seen:
            warnings.append(f"p.{idx} リード文がp.{seen[title]}と同じ。ページごとに主張を変える")
        else:
            seen[title] = idx
    # タイトル直下の説明行（message）は描画しない（RULES.md N.3）
    for idx, slide in enumerate(slides, start=1):
        if slide.get("message"):
            warnings.append(f"p.{idx} message（タイトル直下の説明行）は描画されない。"
                            "意味合いはタイトルか右カラムに書く（RULES.md N.3）")
    # 同じ型を3枚以上続けない
    run = 1
    for i in range(1, len(slides)):
        run = run + 1 if slides[i].get("template") == slides[i - 1].get("template") else 1
        if run == 3:
            warnings.append(f"p.{i + 1} 同じ型（{slides[i].get('template')}）が3枚続いている。"
                            "中身の違いに合わせて見せ方を変える")
    # コンサル任意機能（データ台帳・監査・Compile・Deep・構図）
    advanced_errors, advanced_warnings = validate_deck(deck)
    errors.extend(advanced_errors)
    warnings.extend(advanced_warnings)
    return errors, warnings, titles


def main():
    if len(sys.argv) != 2:
        raise SystemExit("使い方: python3 lint_deck.py deck.json")
    deck = json.load(open(sys.argv[1], encoding="utf-8"))
    errors, warnings, titles = lint(deck)
    print("見出しの縦読み（つまり？なぜ？だから、でつながるか確認）:")
    for i, t in enumerate(titles, start=1):
        print(f"  {i}. {t}")
    for e in errors:
        print(f"ERROR: {e}")
    for w in warnings:
        print(f"WARN: {w}")
    print(f"結果: エラー{len(errors)}件 / 警告{len(warnings)}件")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
