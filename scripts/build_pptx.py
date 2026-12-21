#!/usr/bin/env python3
"""デッキJSON（型＋スロット）からネイティブ編集可能なPPTXを生成する（互換入口）。

実体は pptx_build パッケージ（core=共通基盤 / renderers_*=型レンダラー / engine=登録と生成）。
型の一覧とスロット定義は ../templates/catalog.json が正本。
新しい型を足すときは、カテゴリに対応する renderers_*.py に render_<id>() を実装し、
engine.py の RENDERERS に登録する。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_build import RENDERERS, Theme, build, main  # noqa: E402,F401

if __name__ == "__main__":
    main()
