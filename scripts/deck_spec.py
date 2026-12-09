#!/usr/bin/env python3
"""コンサル任意機能の共通基盤。

既存デッキJSONを壊さず、次を任意レイヤーとして扱う。
- data_points / sources による数字の台帳と data_ref 参照
- ghost / drafted / filled の状態と placeholder
- decision_audit / compile / deep deck の構造検査
- 出典ワークブック（xlsx）生成

通常モードではリテラル数字を許す。strict_sources=true、または
mode=consulting/deep のときだけ、出典・監査の欠落を強く検査する。
"""
import ast
import copy
import datetime as dt
import math
import re

NUMERIC_KEYS = {
    "value", "values", "pct", "percent", "x", "y", "amount", "score",
    "low", "high", "from", "to", "delta", "size", "width", "height",
    "count", "total", "result", "base", "min", "max",
}
KNOWN_MESSAGE_TYPES = {
    "ranking", "time_series", "mix", "component", "correlation",
    "frequency", "structure", "argument", "comparison", "process",
    "decision", "estimate", "navigation",
}
ROUTING = {
    "ranking": {"bar_chart", "chart_insight", "big_numbers", "kpi", "bar_table", "heatmap"},
    "time_series": {"line_chart", "stacked_bar", "stacked_area", "slope_chart", "chart_insight"},
    "mix": {"stacked_bar", "stacked_area", "marimekko", "pie_chart", "donut_ratio", "allocation_donuts"},
    "component": {"waterfall", "stacked_bar", "marimekko", "calculation_bridge", "decomposition_tree"},
    "correlation": {"scatter", "bubble_chart", "matrix_plot", "bcg_matrix", "nine_box"},
    "frequency": {"survey_bars", "survey_voices", "bar_chart", "heatmap"},
    "structure": {"framework", "pillars", "ring_framework", "hub_spoke", "layers", "issue_tree", "org_chart", "landscape"},
    "argument": {"message_bullets", "findings_columns", "argument_table", "premise_conclusion", "claim_panel", "panel_layout"},
    "comparison": {"comparison", "mirrored_comparison", "axis_table", "evaluation_table", "heatmap", "bar_table", "dumbbell", "map_japan"},
    "process": {"process", "timeline", "gantt", "roadmap_matrix", "workflow_flow", "swimlane", "phase_map"},
    "decision": {"decision", "decision_flow", "next_actions", "initiative_one_pager"},
    "estimate": {"calculation_bridge", "estimate_model", "tornado", "football_field", "cost_curve"},
}
SOURCE_TIERS = {"T1", "T2", "T3", "T4", "user", "derived"}


def slide_id(slide, index):
    return str(slide.get("id") or f"p{index}")


def points_by_id(deck):
    return {str(p.get("id")): p for p in deck.get("data_points", []) if p.get("id")}


def sources_by_id(deck):
    return {str(s.get("id")): s for s in deck.get("sources", []) if s.get("id")}


def is_strict(deck):
    quality = deck.get("quality") or {}
    return bool(deck.get("strict_sources") or quality.get("strict_sources")
                or deck.get("mode") in ("consulting", "deep"))


def format_number(value, decimals=None):
    if value is None:
        return "?"
    if isinstance(value, str):
        return value
    if decimals is None:
        decimals = 0 if float(value).is_integer() else 1
    return f"{float(value):,.{decimals}f}"


def format_point(point):
    """データポイントを表示文字列にする。%は0.047と4.7の両表記を許す。"""
    if not point or point.get("placeholder"):
        return "?"
    value = point.get("value")
    if value is None:
        return "?"
    unit = str(point.get("unit") or "")
    decimals = point.get("decimals")
    display_value = value
    if unit == "%" and isinstance(value, (int, float)) and abs(value) <= 1:
        display_value = value * 100
    if point.get("format"):
        try:
            text = format(display_value, point["format"])
        except Exception:
            text = format_number(display_value, decimals)
    else:
        text = format_number(display_value, decimals)
    if point.get("value_high") is not None:
        high = point["value_high"]
        if unit == "%" and isinstance(high, (int, float)) and abs(high) <= 1:
            high = high * 100
        text = f"{text}–{format_number(high, decimals)}"
    if not unit:
        return text
    if unit in ("%", "pp", "倍", "x"):
        return f"{text}{unit}"
    if unit.startswith(("円", "ドル", "ユーロ", "億", "万", "千")) \
            or unit in ("人", "社", "件", "年", "月", "日", "時間", "分", "台", "店舗", "回"):
        return f"{text}{unit}"
    return f"{text} {unit}"


def _resolve_value(obj, deck, key_hint=None):
    points = points_by_id(deck)
    if isinstance(obj, str):
        def repl(match):
            pid = match.group(1).strip()
            point = points.get(pid)
            return format_point(point) if point else f"{{{{data:{pid}}}}}"
        text = re.sub(r"\{\{\s*data:([^}]+)\}\}", repl, obj)
        return re.sub(r"\{\{\s*placeholder(?::([^}]*))?\}\}", "?", text)
    if isinstance(obj, list):
        return [_resolve_value(v, deck, key_hint) for v in obj]
    if not isinstance(obj, dict):
        return obj

    if obj.get("placeholder"):
        extra = {k: _resolve_value(v, deck, k) for k, v in obj.items()
                 if k not in ("placeholder", "label", "as")}
        if extra:
            extra.setdefault("value", 0)
            extra.setdefault("display", "?")
            extra.setdefault("label", obj.get("label", "必要なデータ"))
            extra["placeholder"] = True
            return extra
        return 0 if key_hint in NUMERIC_KEYS else "?"

    if obj.get("data_ref"):
        pid = str(obj["data_ref"])
        point = points.get(pid, {})
        extra = {k: _resolve_value(v, deck, k) for k, v in obj.items()
                 if k not in ("data_ref", "as")}
        mode = obj.get("as")
        if extra:
            extra.setdefault("value", point.get("value", 0))
            extra.setdefault("display", format_point(point))
            if point.get("label"):
                extra.setdefault("label", point["label"])
            extra["data_ref"] = pid
            return extra
        if mode == "value" or (mode is None and key_hint in NUMERIC_KEYS):
            return point.get("value", 0)
        if mode == "label":
            return point.get("label", pid)
        return format_point(point)

    return {k: _resolve_value(v, deck, k) for k, v in obj.items()}


def collect_refs(obj, refs=None, placeholders=None):
    refs = refs if refs is not None else []
    placeholders = placeholders if placeholders is not None else []
    if isinstance(obj, str):
        refs.extend(m.strip() for m in re.findall(r"\{\{\s*data:([^}]+)\}\}", obj))
        placeholders.extend(re.findall(r"\{\{\s*placeholder(?::([^}]*))?\}\}", obj))
    elif isinstance(obj, list):
        for value in obj:
            collect_refs(value, refs, placeholders)
    elif isinstance(obj, dict):
        if obj.get("data_ref"):
            refs.append(str(obj["data_ref"]))
        if obj.get("placeholder"):
            placeholders.append(str(obj.get("label") or "必要なデータ"))
        for key, value in obj.items():
            if key not in ("data_ref",):
                collect_refs(value, refs, placeholders)
    return refs, placeholders


def resolve_deck(deck):
    """data_ref / placeholder / {{data:id}} を描画用リテラルへ解決する。"""
    resolved = copy.deepcopy(deck)
    points = points_by_id(deck)
    sources = sources_by_id(deck)
    for slide in resolved.get("slides", []):
        refs, _ = collect_refs(slide)
        keep = {k: slide[k] for k in ("status", "data_requirements", "takeaway_to_prove")
                if k in slide}
        new_slide = _resolve_value(slide, deck)
        new_slide.update(keep)
        if refs and not new_slide.get("source"):
            names = []
            for pid in refs:
                point = points.get(pid) or {}
                source = sources.get(str(point.get("source_id"))) or {}
                name = source.get("name") or source.get("publisher")
                if name and name not in names:
                    names.append(name)
            if names:
                new_slide["source"] = "、".join(names[:4])
        slide.clear()
        slide.update(new_slide)
    return resolved


def eval_calc(calc, values):
    """calc式を安全に評価する。IDにハイフンがあっても使える。"""
    expr = str(calc)
    replacements = {}
    for i, pid in enumerate(sorted(values, key=len, reverse=True)):
        token = f"__v{i}__"
        pattern = r"(?<![A-Za-z0-9_])" + re.escape(str(pid)) + r"(?![A-Za-z0-9_])"
        if re.search(pattern, expr):
            expr = re.sub(pattern, token, expr)
            replacements[token] = values[pid]
    tree = ast.parse(expr, mode="eval")

    def ev(node):
        if isinstance(node, ast.Expression):
            return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.Name) and node.id in replacements:
            return float(replacements[node.id])
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            value = ev(node.operand)
            return value if isinstance(node.op, ast.UAdd) else -value
        if isinstance(node, ast.BinOp) and isinstance(
                node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div, ast.Pow)):
            left, right = ev(node.left), ev(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if isinstance(node.op, ast.Div):
                return left / right
            return left ** right
        raise ValueError(f"calcで使えない式: {calc}")

    return ev(tree)


def excerpt_has_value(point):
    excerpt = str(point.get("excerpt") or "")
    value = point.get("value")
    if not excerpt or not isinstance(value, (int, float)):
        return False
    normalized = (excerpt.replace(",", "").replace("，", "")
                  .replace("−", "-").replace("－", "-"))
    numbers = []
    for raw in re.findall(r"-?\d+(?:\.\d+)?", normalized):
        try:
            numbers.append(float(raw))
        except ValueError:
            pass
    candidates = {float(value)}
    if point.get("unit") == "%":
        candidates.add(float(value) * 100)
        candidates.add(float(value) / 100)
    # 1.2億円 / 120百万円のような桁違いは、引用側の単位語がある場合だけ許す。
    if any(word in excerpt for word in ("億", "百万", "万", "千", "billion", "million")):
        for factor in (10, 100, 1000, 10000, 1000000, 100000000):
            candidates.add(float(value) * factor)
            candidates.add(float(value) / factor)
    return any(abs(number - candidate) <= max(0.051, abs(candidate) * 0.005)
               for number in numbers for candidate in candidates)


def source_grade(point, source):
    if point.get("estimate"):
        return "E"
    if not source:
        return "C"
    tier = source.get("tier")
    verified = (point.get("verified") or {}).get("result")
    if tier == "T4" or verified in ("not_found", "unreachable"):
        return "C"
    if tier == "T3" and not source.get("cites"):
        return "C"
    if tier in ("T1", "T2", "user") and verified == "match":
        return "A"
    return "B"


def _ids(items):
    return [str(item.get("id")) for item in items if isinstance(item, dict) and item.get("id")]


def _check_unique(items, label, errors):
    seen = set()
    for item_id in _ids(items):
        if item_id in seen:
            errors.append(f"{label}のidが重複している: {item_id}")
        seen.add(item_id)


def _text_numbers(text):
    cleaned = re.sub(r"\d{4}[-/]\d{1,2}([-/]\d{1,2})?", "", str(text))
    cleaned = re.sub(r"(19|20)\d{2}年", "", cleaned)
    return re.findall(r"\d+(?:,\d{3})*(?:\.\d+)?\s*(?:%|pp|倍|円|億円|万円|人|社|件)?", cleaned)


def validate_deck(deck):
    """任意レイヤーの構造検査。(errors, warnings) を返す。"""
    errors, warnings = [], []
    strict = is_strict(deck)
    slides = deck.get("slides", [])
    points = points_by_id(deck)
    sources = sources_by_id(deck)
    _check_unique(deck.get("data_points", []), "data_points", errors)
    _check_unique(deck.get("sources", []), "sources", errors)
    _check_unique(slides, "slides", errors)
    slide_ids = {slide_id(s, i) for i, s in enumerate(slides, 1)}

    # --- データ台帳 ---
    values = {pid: p.get("value") for pid, p in points.items()
              if isinstance(p.get("value"), (int, float))}
    for pid, point in points.items():
        source_id = point.get("source_id")
        source = sources.get(str(source_id)) if source_id else None
        if source_id and not source:
            errors.append(f"data_point {pid}: source_id {source_id} がsourcesにない")
        if strict and not source_id and not point.get("derived_from"):
            errors.append(f"data_point {pid}: 出典もderived_fromもない")
        if point.get("derived_from"):
            for dep in point["derived_from"]:
                if str(dep) not in points:
                    errors.append(f"data_point {pid}: derived_from {dep} がない")
            if not point.get("formula"):
                warnings.append(f"data_point {pid}: 計算式（formula）がない")
        if point.get("calc"):
            try:
                computed = eval_calc(point["calc"], values)
                if isinstance(point.get("value"), (int, float)):
                    tolerance = max(0.051, abs(point["value"]) * 0.005)
                    if abs(computed - point["value"]) > tolerance:
                        errors.append(
                            f"data_point {pid}: calcの再計算 {computed:g} と値 {point['value']} が合わない")
            except Exception as exc:
                errors.append(f"data_point {pid}: calcを評価できない（{exc}）")
        if point.get("estimate"):
            if not point.get("assumptions"):
                errors.append(f"data_point {pid}: 推定値なのにassumptionsがない")
            if not point.get("calc"):
                warnings.append(f"data_point {pid}: 推定値なのにcalcがない")
        if source:
            tier = source.get("tier")
            if strict and tier not in SOURCE_TIERS:
                errors.append(f"source {source_id}: tier（T1〜T4/user/derived）がない")
            if tier == "T4":
                errors.append(f"data_point {pid}: T4出典は数字の根拠にしない")
            if tier == "T3" and not source.get("cites"):
                warnings.append(f"source {source_id}: T3出典は一次出典（cites）を明記する")
            if source.get("kind") == "web" or source.get("url"):
                if strict and not point.get("excerpt"):
                    errors.append(f"data_point {pid}: Web出典なのに引用（excerpt）がない")
                elif point.get("excerpt") and not excerpt_has_value(point):
                    errors.append(f"data_point {pid}: excerptの中に値 {point.get('value')} が見つからない")
                if not source.get("published"):
                    warnings.append(f"source {source_id}: 公開日（published）がない")
                else:
                    try:
                        published = dt.date.fromisoformat(str(source["published"])[:10])
                        if (dt.date.today() - published).days >= 365 * 4 and not source.get("recency_ok"):
                            warnings.append(f"source {source_id}: 4年以上前の出典。最新版かrecency_okを確認する")
                    except ValueError:
                        warnings.append(f"source {source_id}: publishedの日付形式を確認する")
            if source.get("kind") == "user_provided" and not (point.get("excerpt") or point.get("locator")):
                warnings.append(f"data_point {pid}: 利用者提供データの場所（locator）がない")
        verified = (point.get("verified") or {}).get("result")
        if verified in ("not_found", "unreachable"):
            warnings.append(f"data_point {pid}: 出典再確認が {verified}")
        for corr in point.get("corroboration", []) or []:
            if str(corr.get("source_id")) not in sources:
                errors.append(f"data_point {pid}: corroborationの出典がない")
            if corr.get("source_id") == source_id:
                errors.append(f"data_point {pid}: 第二出典が第一出典と同じ")
            if isinstance(corr.get("value"), (int, float)) and isinstance(point.get("value"), (int, float)):
                base = abs(point["value"]) or 1
                if abs(corr["value"] - point["value"]) / base > 0.02 and not corr.get("note"):
                    warnings.append(f"data_point {pid}: 第二出典と2%超違う。採用理由（note）を書く")

    # --- スライド、Ghost、構図 ---
    device_counts = {}
    template_counts = {}
    device_run = []
    for index, slide in enumerate(slides, 1):
        sid = slide_id(slide, index)
        refs, placeholders = collect_refs(slide)
        for ref in refs:
            if ref not in points:
                errors.append(f"p.{index} ({sid}): data_ref {ref} がdata_pointsにない")
        status = slide.get("status")
        if status not in (None, "ghost", "drafted", "filled"):
            errors.append(f"p.{index}: statusはghost/drafted/filledのいずれか")
        if status == "filled" and placeholders:
            errors.append(f"p.{index}: filledなのにplaceholderが残っている")
        if status == "ghost":
            if not slide.get("data_requirements"):
                warnings.append(f"p.{index}: Ghostなのにdata_requirementsがない")
            if not (slide.get("takeaway_to_prove") or slide.get("so_what")):
                warnings.append(f"p.{index}: Ghostなのに証明すべき結論がない")
        if deck.get("mode") in ("consulting", "deep") and placeholders and status == "filled":
            errors.append(f"p.{index}: 完成版に?を残さない")
        for req in slide.get("data_requirements", []) or []:
            if not req.get("description"):
                warnings.append(f"p.{index}: data_requirementsにdescriptionがない")
            if req.get("status") not in (None, "needed", "found_user", "found_web", "not_found"):
                warnings.append(f"p.{index}: data_requirements.statusを確認する")

        estimate_refs = [r for r in refs if (points.get(r) or {}).get("estimate")]
        has_basis = bool(slide.get("basis") or slide.get("template") in
                         ("calculation_bridge", "estimate_model")
                         or "basis" in str(slide.get("sidebar", ""))
                         or ("推定" in str(slide.get("note", ""))
                             and "前提" in str(slide.get("note", ""))))
        if estimate_refs and not has_basis:
            warnings.append(f"p.{index}: 推定値 {', '.join(estimate_refs)} の根拠が同じスライドに見えない")

        lead = slide.get("lead_message") or {}
        for number in lead.get("numbers", []) or []:
            if str(number.get("data_ref")) not in refs:
                errors.append(f"p.{index}: タイトルの数字 {number.get('text')} が本文に現れない")
        highlights = lead.get("highlights") or slide.get("highlights")
        chart_highlight = slide.get("highlight")
        if highlights and chart_highlight and set(map(str, highlights)) != set(map(str, chart_highlight)):
            warnings.append(f"p.{index}: タイトルが指す強調と図のhighlightが一致しない")

        message_type = slide.get("message_type")
        if message_type:
            if message_type not in KNOWN_MESSAGE_TYPES:
                warnings.append(f"p.{index}: 未知のmessage_type {message_type}")
            elif slide.get("template") not in ROUTING.get(message_type, set()):
                warnings.append(
                    f"p.{index}: message_type={message_type} に対して型 {slide.get('template')} は第一候補ではない。"
                    "rationaleに理由を残す")
        layout = slide.get("layout") or {}
        sidebar = slide.get("sidebar") or layout.get("sidebar") or {}
        callout = slide.get("callout") or layout.get("callout")
        so_what = slide.get("so_what") or layout.get("so_what")
        device = "sidebar" if sidebar else "callout" if callout else "so_what" if so_what else "none"
        if slide.get("template") not in ("cover", "section", "agenda", "back_cover", "appendix_divider"):
            device_counts[device] = device_counts.get(device, 0) + 1
            device_run.append(device)
            template_counts[slide.get("template")] = template_counts.get(slide.get("template"), 0) + 1
        marks = slide.get("marks") or layout.get("marks") or []
        if marks:
            mark_numbers = [m.get("n", i + 1) for i, m in enumerate(marks) if isinstance(m, dict)]
            bullets = sidebar.get("bullets", []) if isinstance(sidebar, dict) else []
            if bullets and len(bullets) != len(mark_numbers):
                warnings.append(f"p.{index}: 番号マーカーとサイドバー項目の数が合わない")
        if sidebar:
            sidebar_refs, _ = collect_refs(sidebar)
            body = {k: v for k, v in slide.items() if k not in ("sidebar", "layout", "title")}
            body_refs, _ = collect_refs(body)
            repeated = sorted(set(sidebar_refs) & set(body_refs))
            if repeated:
                warnings.append(f"p.{index}: サイドバーが本文と同じ数字を繰り返している（{', '.join(repeated)}）")
        if strict and slide.get("template") not in (
                "cover", "section", "agenda", "back_cover", "appendix_divider", "question_page"):
            title_numbers = _text_numbers(slide.get("title", ""))
            if title_numbers and not refs:
                warnings.append(f"p.{index}: タイトルに数字があるのにdata_refがない")

    content_count = sum(template_counts.values())
    if content_count >= 15:
        for template, count in template_counts.items():
            if count / content_count > 0.30:
                warnings.append(f"型 {template} が本文の{count / content_count:.0%}を占める。見せ方を分散する")
        if template_counts.get("table", 0) / content_count > 0.40:
            warnings.append("表が本文の40%を超える。図表への置き換えを検討する")
    for device, count in device_counts.items():
        if device != "none" and content_count and count / content_count > 0.40:
            warnings.append(f"結論装置 {device} が{count / content_count:.0%}。閉じ方を変える")
    run = 1
    for i in range(1, len(device_run)):
        run = run + 1 if device_run[i] == device_run[i - 1] and device_run[i] != "none" else 1
        if run == 3:
            warnings.append(f"同じ結論装置（{device_run[i]}）が3枚続いている")
            break

    # --- ストーリーライン ---
    storyline = deck.get("storyline") or {}
    exec_items = storyline.get("exec_summary") or []
    if exec_items:
        supported = []
        for item in exec_items:
            supports = [str(x) for x in item.get("supports", [])]
            if not supports:
                warnings.append(f"要約 {item.get('id')}: supports（根拠スライド）がない")
            for sid in supports:
                if sid not in slide_ids:
                    errors.append(f"要約 {item.get('id')}: supports {sid} がない")
            supported.extend(supports)
        duplicates = sorted({x for x in supported if supported.count(x) > 1})
        if duplicates:
            warnings.append(f"複数要約に属するスライドがある: {', '.join(duplicates)}")

    _validate_decision_audit(deck, slide_ids, errors, warnings)
    _validate_compile(deck, slide_ids, errors, warnings)
    _validate_deep(deck, slides, slide_ids, errors, warnings)
    return errors, warnings


def _validate_decision_audit(deck, slide_ids, errors, warnings):
    audit = deck.get("decision_audit")
    required = deck.get("mode") in ("consulting", "deep") or \
        (deck.get("quality") or {}).get("decision_audit")
    if not audit:
        if required:
            warnings.append("判断資料なのにdecision_auditがない")
        return
    for key in ("constraints", "alternatives", "failure_threshold", "cases", "gates"):
        if not audit.get(key):
            warnings.append(f"decision_audit.{key} がない")
    for item in audit.get("constraints", []) or []:
        if "reflected" not in item:
            warnings.append("decision_audit.constraints: reflected（見出し数字への反映有無）がない")
        if item.get("reflected") is False and not item.get("effect"):
            warnings.append("decision_audit.constraints: 未反映の制約はeffectを書く")
    for item in audit.get("alternatives", []) or []:
        if item.get("triage") not in ("body", "backup", "drop"):
            warnings.append("decision_audit.alternatives: triageはbody/backup/drop")
        if item.get("triage") in ("body", "backup") and not item.get("slide_ids"):
            warnings.append("decision_audit.alternatives: 載せたslide_idsがない")
    gates = audit.get("gates", []) or []
    if gates and not 2 <= len(gates) <= 5:
        warnings.append("decision_audit.gatesは2〜5件が目安")
    for gate in gates:
        for key in ("metric", "threshold", "when", "response"):
            if not gate.get(key):
                warnings.append(f"decision_audit.gates: {key} がない")
    for section in ("constraints", "alternatives", "gates"):
        for item in audit.get(section, []) or []:
            for sid in item.get("slide_ids", []) or []:
                if str(sid) not in slide_ids:
                    errors.append(f"decision_audit: slide_id {sid} がない")


def _validate_compile(deck, slide_ids, errors, warnings):
    compile_block = deck.get("compile")
    if deck.get("mode") == "compile" and not compile_block:
        warnings.append("Compileモードなのにcompileブロックがない")
        return
    if not compile_block:
        return
    if compile_block.get("variant") not in (None, "restyle", "restructure"):
        errors.append("compile.variantはrestyle/restructure")
    units = compile_block.get("units", []) or []
    if not units:
        warnings.append("compile.units（意思決定単位の棚卸し）がない")
    for unit in units:
        if unit.get("critical") and not unit.get("slide_ids"):
            errors.append(f"compile unit {unit.get('id')}: 重要単位なのに載せたスライドがない")
        for sid in unit.get("slide_ids", []) or []:
            if str(sid) not in slide_ids:
                errors.append(f"compile unit {unit.get('id')}: slide_id {sid} がない")
    for item in compile_block.get("untraceable", []) or []:
        if item.get("critical") and not item.get("ack"):
            errors.append("compile.untraceable: 重要数字はack（利用者の判断）なしに確定しない")
    for correction in compile_block.get("corrections", []) or []:
        for key in ("was", "now", "why", "evidence", "affects"):
            if not correction.get(key):
                warnings.append(f"compile.corrections: {key} がない")
        for sid in correction.get("affects", []) or []:
            if str(sid) not in slide_ids:
                errors.append(f"compile.corrections: affects {sid} がない")
    check = compile_block.get("check") or {}
    if units and check.get("preserved") is not True:
        warnings.append("compile.check.preservedがtrueでない。忠実度照合を終える")


def _validate_deep(deck, slides, slide_ids, errors, warnings):
    if deck.get("mode") != "deep" and not deck.get("issue_tree"):
        return
    problem = deck.get("problem") or {}
    for key in ("statement", "decision_maker", "success_criteria", "deadline"):
        if not problem.get(key):
            warnings.append(f"deep deck: problem.{key} がない")
    tree = deck.get("issue_tree", []) or []
    if not tree:
        warnings.append("deep deck: issue_treeがない")
        return
    _check_unique(tree, "issue_tree", errors)
    by_id = {str(n.get("id")): n for n in tree if n.get("id")}
    parents = {str(n.get("parent")) for n in tree if n.get("parent")}
    roots = [n for n in tree if not n.get("parent") and not n.get("cut_reason")]
    if roots and not 3 <= len(roots) <= 5:
        warnings.append("deep deck: 第1階層の枝は3〜5本が目安")
    codes = [str(n.get("code")) for n in tree if n.get("code") and not n.get("cut_reason")]
    if len(codes) != len(set(codes)):
        errors.append("deep deck: issue_treeのcodeが重複している")
    evidence = {}
    for slide in slides:
        node = slide.get("tree_node")
        if isinstance(node, list):
            for item in node:
                evidence.setdefault(str(item), []).append(slide)
        elif node:
            evidence.setdefault(str(node), []).append(slide)
    for node in tree:
        nid = str(node.get("id"))
        if node.get("cut_reason"):
            continue
        if not node.get("hypothesis"):
            warnings.append(f"issue_tree {nid}: 仮説文がない")
        if nid not in parents:  # leaf
            if not evidence.get(nid):
                warnings.append(f"issue_tree {nid}: 根拠スライドがない")
            if not node.get("workplan"):
                warnings.append(f"issue_tree {nid}: workplanがない")
            finding = node.get("finding") or {}
            if evidence.get(nid) and finding.get("verdict") not in ("confirmed", "revised", "refuted"):
                warnings.append(f"issue_tree {nid}: finding.verdictがない")
            if finding.get("verdict") in ("revised", "refuted"):
                for slide in evidence.get(nid, []):
                    if node.get("hypothesis") and node["hypothesis"] in str(slide.get("title", "")):
                        errors.append(f"issue_tree {nid}: 否定・修正された仮説がタイトルに残っている")
    if deck.get("mode") == "deep" and not 30 <= len(slides) <= 60:
        warnings.append(f"deep deck: 現在{len(slides)}枚。30〜60枚が目安")


def build_sources_workbook(deck, out_path):
    """出典ワークブックを生成する。openpyxlが必要。"""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise SystemExit("出典Excelにはopenpyxlが必要です: pip install openpyxl") from exc

    points = points_by_id(deck)
    sources = sources_by_id(deck)
    wb = Workbook()
    header_fill = PatternFill("solid", fgColor="0F2B46")
    header_font = Font(color="FFFFFF", bold=True)
    wrap = Alignment(wrap_text=True, vertical="top")

    def setup(ws, widths):
        ws.freeze_panes = "A2"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width

    def header(ws, values):
        ws.append(values)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = wrap

    def finish(ws):
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = wrap

    index = wb.active
    index.title = "Index"
    header(index, ["ページ", "スライドID", "タイトル", "状態", "数字", "出典付き", "未確定"])
    slide_refs = []
    for i, slide in enumerate(deck.get("slides", []), 1):
        refs, placeholders = collect_refs(slide)
        unique_refs = list(dict.fromkeys(refs))
        slide_refs.append((i, slide, unique_refs, placeholders))
        sourced = sum(1 for r in unique_refs
                      if (points.get(r) or {}).get("source_id") or (points.get(r) or {}).get("derived_from"))
        index.append([i, slide_id(slide, i), slide.get("title", ""), slide.get("status", ""),
                      len(unique_refs), sourced, len(placeholders)])
    setup(index, [8, 14, 72, 12, 10, 12, 10])
    finish(index)

    data_ws = wb.create_sheet("Data")
    header(data_ws, ["ID", "ラベル", "値", "表示", "単位", "期間", "出典ID", "グレード"])
    data_rows = {}
    for pid, point in points.items():
        source = sources.get(str(point.get("source_id")))
        data_ws.append([pid, point.get("label", ""), point.get("value"),
                        format_point(point), point.get("unit", ""), point.get("period", ""),
                        point.get("source_id", ""), source_grade(point, source)])
        data_rows[pid] = data_ws.max_row
    setup(data_ws, [18, 42, 16, 18, 12, 16, 14, 10])
    finish(data_ws)

    for i, slide, refs, placeholders in slide_refs:
        ws = wb.create_sheet(f"p{i}")
        header(ws, ["ID", "ラベル", "値", "表示", "単位", "期間", "地域・定義",
                    "出典", "URL", "引用", "ロケーター", "使用箇所", "グレード"])
        for pid in refs:
            point = points.get(pid) or {}
            source = sources.get(str(point.get("source_id"))) or {}
            ws.append([
                pid, point.get("label", ""), point.get("value"), format_point(point),
                point.get("unit", ""), point.get("period", ""),
                " / ".join(x for x in [point.get("geography"), point.get("definition")] if x),
                source.get("name") or source.get("publisher", ""), source.get("url", ""),
                point.get("excerpt", ""), point.get("locator", ""), point.get("used_in", ""),
                source_grade(point, source),
            ])
        for label in placeholders:
            ws.append(["MISSING", label, None, "?", "", "", "", "", "", "", "", "", ""])
        for req in slide.get("data_requirements", []) or []:
            ws.append(["REQUIRED", req.get("description", ""), None, "?", "", "", "",
                       " / ".join(req.get("candidate_sources", []) or []), "",
                       req.get("recommended_exhibit", ""), "", req.get("status", ""), ""])
        setup(ws, [16, 34, 14, 16, 10, 14, 28, 30, 42, 52, 24, 24, 10])
        finish(ws)

    calc_ws = wb.create_sheet("Calculations")
    header(calc_ws, ["ID", "ラベル", "値（数式）", "表示値", "単位", "計算式", "calc",
                     "入力", "前提", "低位", "高位", "範囲の根拠"])
    for pid, point in points.items():
        if not (point.get("derived_from") or point.get("calc") or point.get("estimate")):
            continue
        formula = None
        if point.get("calc"):
            expr = str(point["calc"])
            for dep in sorted(points, key=len, reverse=True):
                if dep in data_rows:
                    expr = re.sub(r"(?<![A-Za-z0-9_])" + re.escape(dep) + r"(?![A-Za-z0-9_])",
                                  f"Data!$C${data_rows[dep]}", expr)
            if re.fullmatch(r"[0-9A-Za-z_.$:!+\-*/() ]+", expr):
                formula = "=" + expr
        calc_ws.append([
            pid, point.get("label", ""), formula, point.get("value"), point.get("unit", ""),
            point.get("formula", ""), point.get("calc", ""),
            ", ".join(map(str, point.get("derived_from", []) or [])),
            "\n".join(map(str, point.get("assumptions", []) or [])),
            (point.get("range") or {}).get("low"), (point.get("range") or {}).get("high"),
            (point.get("range") or {}).get("basis", ""),
        ])
    setup(calc_ws, [18, 38, 18, 16, 12, 36, 36, 28, 52, 14, 14, 36])
    finish(calc_ws)

    source_ws = wb.create_sheet("Sources")
    header(source_ws, ["ID", "名称", "発行者", "種別", "信頼度", "URL", "公開日", "取得日",
                       "一次出典", "古い出典を使う理由"])
    for sid, source in sources.items():
        source_ws.append([sid, source.get("name", ""), source.get("publisher", ""),
                          source.get("kind", ""), source.get("tier", ""), source.get("url", ""),
                          source.get("published", ""), source.get("accessed", ""),
                          source.get("cites", ""), source.get("recency_ok", "")])
    setup(source_ws, [16, 42, 30, 16, 10, 58, 14, 14, 30, 36])
    finish(source_ws)

    audit_ws = wb.create_sheet("Audit")
    header(audit_ws, ["区分", "項目", "内容", "状態・判定", "関係スライド"])
    audit = deck.get("decision_audit") or {}
    for item in audit.get("constraints", []) or []:
        audit_ws.append(["制約", item.get("item", ""), item.get("effect", ""),
                         "反映済み" if item.get("reflected") else "未反映",
                         ", ".join(map(str, item.get("slide_ids", []) or []))])
    for item in audit.get("alternatives", []) or []:
        audit_ws.append(["代替案", item.get("option", ""), item.get("why", ""),
                         item.get("verdict", ""), ", ".join(map(str, item.get("slide_ids", []) or []))])
    threshold = audit.get("failure_threshold") or {}
    if threshold:
        audit_ws.append(["崩れる閾値", threshold.get("driver", ""), threshold.get("threshold", ""),
                         threshold.get("range", ""), ", ".join(map(str, threshold.get("slide_ids", []) or []))])
    for gate in audit.get("gates", []) or []:
        audit_ws.append(["判断ゲート", gate.get("metric", ""),
                         f"{gate.get('threshold', '')} / {gate.get('response', '')}",
                         gate.get("when", ""), ", ".join(map(str, gate.get("slide_ids", []) or []))])
    compile_block = deck.get("compile") or {}
    for unit in compile_block.get("units", []) or []:
        audit_ws.append(["Compile単位", unit.get("id", ""), unit.get("text", ""),
                         "重要" if unit.get("critical") else "",
                         ", ".join(map(str, unit.get("slide_ids", []) or []))])
    for item in compile_block.get("untraceable", []) or []:
        audit_ws.append(["追跡不能", item.get("id", ""), item.get("text", item.get("label", "")),
                         item.get("ack", "未承認"), ""])
    setup(audit_ws, [18, 42, 72, 18, 24])
    finish(audit_ws)

    wb.save(out_path)
    return out_path
