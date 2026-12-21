---
name: pptx-templates
description: 蓄積したスライドテンプレート（型カタログ130種）とルール集から、PowerPoint上でテキスト・図形・表・グラフを直接編集できるネイティブPPTXを生成する。型（表紙/要約/ピラミッド/イシューツリー/3C/7S/バリューチェーン/マリメッコ/BCG/ウォーターフォール/トルネード/ガント/ロードマップ/シーケンス図/技術構成図/境界構成図/入れ子範囲図/時間割等130種実装済み）は templates/catalog.json、暗黙のルール（リード文・強調・グラフ・表・表記等）は rules/RULES.md に分けて蓄積し、デッキJSON（型＋スロット）から scripts/build_pptx.py で組み立て、scripts/lint_deck.py・scripts/lint_text.py（yomiyasu連携の文章点検）・scripts/check_layout.py で機械チェックする。参考スライドや新しい型・ルールを渡されたら出典付きで追加して蓄積する。PPTX・スライド・提案資料・報告資料の作成依頼で使う。
license: MIT
metadata:
  version: "0.12.0"
---

# PPTXテンプレート生成

「よくあるテンプレ（型）」と「ルール」を分けて溜める。生成時は型を選んでスロットを埋め、ルールで品質を担保する。
出力は画像貼り付けではなく、PowerPointで直接編集できるネイティブオブジェクトのPPTX。

## 構成

- `templates/catalog.json` — 型カタログ130種（id / 用途 / 選び分け基準 / スロット / 出典 / 実装状態）。**型の正本はここ**
  - 全130種レンダラー実装済み（自由描画freeform、バー表・計算ブリッジ・推定モデル・施策ワンページャー・組織図・勢力図・日本タイル地図・積み上げ面・調査バー・パネル構図・シーケンス図・技術構成図・上下連携図・境界構成図・入れ子範囲図・時間割を含む、2026-12-14）
  - 各型に選び分け基準を持つ：`use_when`（使う時）／`avoid_when`（使わない時）／`must_have`（型が成立するために欠かせない要素）／`count`（個数の目安）
- `rules/RULES.md` — ルール集（設計順序/リード文/箇条書き/強調と色/レイアウト/グラフ/表/表記/共通骨格/レビュー運用）。**ルールの正本はここ**。矛盾する出典は用途別に整理済み
- `scripts/build_pptx.py` — デッキJSON → PPTX の入口（互換シム）。実体は `scripts/pptx_build/` パッケージ（2026-12-21再構成、挙動不変を生成物バイト比較で検証済み）
  - `pptx_build/core.py` — テーマ・定数・描画ヘルパー（add_text/add_rect/bullet_block/header/footer等）
  - `pptx_build/renderers_*.py` — 型レンダラー130種を catalog の category で6ファイルに分類（basic/compare/charts/diagrams/flow/domain）
  - `pptx_build/engine.py` — RENDERERS登録と build/main。新しい型はカテゴリ対応の renderers_*.py に実装してここに登録する
- `scripts/lint_deck.py` — 機械チェック可能なルールの検査（箇条書き50字・句点・弱いリード文・漢字の開き・単位スペース・出所漏れ・スロット個数・見出しの縦読み表示）
- `scripts/lint_text.py` — デッキの文章を yomiyasu lint（--doc-type slides）で点検。候補は手がかりで、意味が変わる直しはしない。見出しは結論の言い切り文が指定形式のため「短い項目名に」の指摘は当てない
- `scripts/deck_spec.py` — コンサル任意機能の共通基盤（データ台帳・Ghost・監査・Compile・Deep・出典Excel）
- `scripts/build_sources.py` — 出典ワークブック生成、`scripts/verify_sources.py` — Web出典の再確認
- `examples/sample_deck.json` — 基本14型のサンプル、`examples/showcase_deck.json` — 106枚のショーケース（意味付きダミー表示）、`examples/consulting_deck.json` — コンサル任意機能のサンプル
- `references/workflow.md` — 作成の工程（定義→調査→ストーリーライン→組む→機械チェック→目視→フレッシュアイ・レビュー）
- `references/consulting-mode.md` — データ台帳、出典Excel、Ghost、意思決定監査、Compile、Deep deck、構図レイヤー
- `macros/PptxRules.bas` — ルールのうち整形操作で表せるものを、手作り・他人の資料にも適用するPowerPoint VBAマクロ集（行間/フォント/句点/下線/単位スペース/グラフ整形/フッタースタンプ）。使い方は `macros/README.md`。判断が要るルールはマクロ対象外
- `references/adding-templates.md` — 新しい型・ルールの蓄積ルール
- `research/x-posts/SOURCES.md` — 初期取り込みの出典（X投稿10件・画像80枚・長文記事1本）と抽出対応表

## 生成手順

1. 設計は逆算で：Goal → What → Why → Story → How。作る順序は「伝えたいこと → 事実・グラフ → 見た目」。
2. まずスケルトンを組む：全体の主張1行と、各ページの「結論タイトル／役割／見せ方（型 or 自由描画）」の一覧を文章で作り、タイトルだけ縦に読んで話が通るか確認する。核になる概念図のページはここで決める。スケルトンを依頼者に見せてから組む（任された場合も完成報告に併記）。`rules/RULES.md` の要点もここで確認する。
3. `templates/catalog.json` から構造（順序/比較/分類/問題解決/因果/ピラミッド）に合う型を選ぶ。型を選ぶときは `use_when` だけでなく `avoid_when`（使わない時）に当てはまらないか、`must_have`（必須要素）を材料が満たすか、`count`（個数の目安）に収まるかを必ず確認する。`avoid_when` に当てはまる型は選ばず、代替として挙がっている型に寄せる。個数が `count` を超える場合は文字を小さくせず、分割か型変更で吸収する。グラフは棒・折れ線・円・ウォーターフォール・ファネル・バブル・ヒートマップの7つから。
   判断資料・調査資料では `references/consulting-mode.md` を読み、`message_type` と `rationale` を残す。数字の厳密さが必要なときだけデータ台帳を有効にする。
4. デッキJSONを書く。全スライド共通スロット：`section`（章ラベル）/ `tag`（討議用・案・参考）/ `source`（出所）/ `note`（注）/ `notes`（スピーカーノート）。

```json
{
  "theme": {"primary": "0F2B46", "accent": "E4572E", "font": "Yu Gothic", "font_en": "Arial", "mode": "handout"},
  "footer": "資料名",
  "slides": [
    {"template": "cover", "title": "タイトル", "subtitle": "サブ", "meta": "2026-12-07"},
    {"template": "message_bullets", "section": "1. 現状", "title": "結論を1〜2文で言い切る",
     "bullets": [{"head": "見出し", "body": "説明"}], "source": "出所"}
  ]
}
```

5. lintしてから生成する（python-pptx が無ければ `python3 -m pip install --break-system-packages python-pptx`）：

```bash
python3 ~/workspace/custom-skills/pptx-templates/scripts/lint_deck.py deck.json
python3 ~/workspace/custom-skills/pptx-templates/scripts/lint_text.py deck.json
python3 ~/workspace/custom-skills/pptx-templates/scripts/build_pptx.py deck.json out.pptx
# 判断資料で出典Excelも出す場合
python3 ~/workspace/custom-skills/pptx-templates/scripts/build_pptx.py deck.json out.pptx --sources-out out-sources.xlsx --strict
```

6. 検証する：LibreOfficeでPDF化し、スライド画像を読んで文字溢れ・重なり・ラベル衝突を確認する。最後にスライドショー/印刷の形で通し読みする。

```bash
soffice --headless --convert-to pdf out.pptx --outdir /tmp
pdftoppm -png -r 80 /tmp/out.pdf /tmp/slide
```

## ルール

- 数字・日付・固有名詞・出所を捏造しない。不明な箇所は空欄にし、架空・推定は明記する。
- スロットの個数目安（catalog.json の `count`）を超えたら、文字を小さくせずスライドを分割するか型を変える。`must_have` を満たせない型は選ばない。
- 強調は「塗り > 枠 > 文字色 > 太字」の序列。メインカラー1色＋グレー、最重要の1か所だけ最も濃く。
- 色・フォントは `theme` で差し替える（日本語 `font` / 英数字 `font_en` を分ける）。型のレンダラーに色を直書きしない。
- フォントサイズは配布資料前提（タイトル23〜27pt・本文14pt前後・注/出所10pt台）。投影用は `theme.mode: "presentation"` として 32/24/18pt を目安にする。
- 最終ページを「ご清聴ありがとうございました」だけにしない。本筋から外れるページは消さず「参考）」を付ける。
- 新しい型・ルール・参考スライドを渡されたら `references/workflow.md` — 作成の工程（定義→調査→ストーリーライン→組む→機械チェック→目視→フレッシュアイ・レビュー）
- `references/adding-templates.md` の手順で、出典付きでカタログ/ルール集に追加する。
- 型と見本には実文を持たせない。見本（showcase）は意味付きダミー（実文相当の長さ）で示し、特定の題材に寄せない。使い方サンプル（sample_deck等）だけ架空の実文を使う。
- 会社テンプレート等の実ファイルは `templates/sources/` に置き、外部に送らない。
