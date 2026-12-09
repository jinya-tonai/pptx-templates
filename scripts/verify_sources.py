#!/usr/bin/env python3
"""Web出典を再取得し、excerptがまだ存在するか確認する。

使い方:
  python3 verify_sources.py deck.json
  python3 verify_sources.py deck.json --write deck.verified.json

PDFはPyMuPDF（fitz）があれば本文抽出する。なければunreachableとして記録する。
"""
import datetime as dt
import html
import json
import re
import sys
import urllib.request

from deck_spec import excerpt_has_value, points_by_id, sources_by_id


def normalize(text):
    text = html.unescape(str(text))
    text = re.sub(r"<script.*?</script>|<style.*?</style>", " ", text, flags=re.S | re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def fetch_text(url):
    request = urllib.request.Request(url, headers={"User-Agent": "pptx-templates/0.8 source verifier"})
    with urllib.request.urlopen(request, timeout=20) as response:
        content_type = response.headers.get_content_type()
        body = response.read(8_000_000)
    if content_type == "application/pdf" or url.lower().endswith(".pdf"):
        try:
            import fitz
        except ImportError as exc:
            raise RuntimeError("PDF確認にはPyMuPDFが必要です") from exc
        doc = fitz.open(stream=body, filetype="pdf")
        return "\n".join(page.get_text() for page in doc)
    return normalize(body.decode("utf-8", errors="ignore"))


def verify(deck):
    points = points_by_id(deck)
    sources = sources_by_id(deck)
    cache = {}
    results = []
    for pid, point in points.items():
        source = sources.get(str(point.get("source_id"))) or {}
        url = source.get("url")
        if not url or not point.get("excerpt"):
            continue
        if url not in cache:
            try:
                cache[url] = fetch_text(url)
            except Exception as exc:
                cache[url] = exc
        fetched = cache[url]
        if isinstance(fetched, Exception):
            result = "unreachable"
            detail = str(fetched)
        else:
            excerpt = normalize(point["excerpt"])
            if excerpt and excerpt in fetched:
                result, detail = "match", "excerpt一致"
            elif excerpt_has_value({**point, "excerpt": fetched[:200000]}):
                # 値だけ見つかる場合は引用文の更新が必要なのでmatchにしない。
                result, detail = "not_found", "値はあるがexcerptが一致しない"
            else:
                result, detail = "not_found", "excerptも値も見つからない"
        point["verified"] = {"result": result, "at": dt.date.today().isoformat(),
                             "by": "verify_sources.py"}
        results.append((pid, result, detail, url))
    return results


def main():
    args = sys.argv[1:]
    if not args:
        raise SystemExit("使い方: python3 verify_sources.py deck.json [--write out.json]")
    with open(args[0], encoding="utf-8") as f:
        deck = json.load(f)
    results = verify(deck)
    for pid, result, detail, url in results:
        print(f"{result:11} {pid}: {detail} ({url})")
    if not results:
        print("確認対象のWeb出典がありません")
    if "--write" in args:
        out = args[args.index("--write") + 1]
        with open(out, "w", encoding="utf-8") as f:
            json.dump(deck, f, ensure_ascii=False, indent=2)
        print(f"書き出し: {out}")
    if any(result != "match" for _, result, _, _ in results):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
