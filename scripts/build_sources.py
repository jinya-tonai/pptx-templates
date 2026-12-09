#!/usr/bin/env python3
"""デッキJSONから出典ワークブックを生成する。

使い方: python3 build_sources.py deck.json deck-sources.xlsx
"""
import json
import sys

from deck_spec import build_sources_workbook


def main():
    if len(sys.argv) != 3:
        raise SystemExit("使い方: python3 build_sources.py deck.json deck-sources.xlsx")
    with open(sys.argv[1], encoding="utf-8") as f:
        deck = json.load(f)
    build_sources_workbook(deck, sys.argv[2])
    print(f"生成完了: {sys.argv[2]}")


if __name__ == "__main__":
    main()
