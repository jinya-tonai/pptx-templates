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
                   "football_field", "tornado", "cost_curve", "survey_voices"):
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
        # 型ごとのスロット個数
        checks = [
            ("agenda", "items", 3, 6), ("message_bullets", "bullets", 2, 5),
            ("three_cards", "cards", 3, 3), ("kpi", "metrics", 2, 4),
            ("process", "steps", 3, 5), ("timeline", "events", 3, 6),
            ("stair_steps", "steps", 3, 5), ("phase_map", "phases", 4, 4),
            ("cycle", "phases", 4, 4), ("pie_chart", "items", 2, 5),
            ("sequence_diagram", "actors", 2, 5),
            ("sequence_diagram", "messages", 2, 8),
        ]
        for t, key, lo, hi in checks:
            if tid == t and key in slide and not (lo <= len(slide[key]) <= hi):
                warnings.append(f"p.{idx} [{tid}] {key}は{lo}〜{hi}個が目安（現在{len(slide[key])}個）。"
                                "文字を小さくせず分割か型変更を検討")
        if tid == "table" and len(slide.get("rows", [])) > 8:
            warnings.append(f"p.{idx} [table] 行数が{len(slide['rows'])}行（8行までが目安）")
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
