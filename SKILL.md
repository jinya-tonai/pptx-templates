---
name: pptx-templates
description: チャットで話しかけるだけで、蓄積したスライドの型カタログ130種とルール集を使って、PowerPointでそのまま編集できるPPTX資料を作る・直すスキル。「提案資料を作って」「この内容でスライドにして」「3ページ目だけ直して」「手で作った資料を整えて」「この作り方を型として覚えて」「このルールを入れて」のような自然な依頼で使う。JSON作成・コマンド実行・自動チェック・目視確認はAI側が行い、依頼者にやらせない。
license: MIT
metadata:
  version: "0.14.0"
---

# PPTXテンプレート生成

「よくあるテンプレ（型）」と「ルール」を分けて溜める。生成時は型を選んで中身（スロット）を埋め、ルールで出来栄えを担保する。
出力は画像の貼り付けではなく、PowerPointでそのまま編集できる形（テキスト・図形・表・グラフが部品として入っている）のPPTX。

## 会話での使い方（本来の使い方）

依頼者はチャットで普通に話しかけるだけ。型選び・JSON作成・コマンド実行・自動チェック・目視確認はすべてAI側の仕事で、依頼者にやらせない。聞くのは、内容や判断で依頼者しか決められないことだけに絞る。

- 「この内容で提案資料を作って」→ まず設計図（主張1行＋ページごとの結論タイトルと型）を見せ、合意してから生成・検証して渡す
- 「3ページ目のグラフだけ棒グラフに変えて」→ 該当ページだけ直して再生成し、変更点だけ短く伝える
- 「手で作った資料をルールに合わせて整えて」→ マクロ集（`macros/`）の案内か、生成し直しのどちらが合うか判断して進める
- 「この作り方を型として覚えて」「このルールを入れて」→ 型／型の変種／ルール／追加しないに仕分けし、出典付きで蓄積する

## 構成

- `templates/catalog.json` — 型カタログ130種（id / 用途 / 選び分け基準 / スロット / 出典 / 実装状態）。**型の正本はここ**
  - 全130種とも描画プログラム実装済み（自由描画、組織図、日本地図タイル、シーケンス図、時間割などを含む、2026-12-14）
  - 各型に選び分け基準を持つ：`use_when`（使う時）／`avoid_when`（使わない時）／`must_have`（型が成立するために欠かせない要素）／`count`（個数の目安）
- `rules/RULES.md` — ルール集（設計順序/リード文/箇条書き/強調と色/レイアウト/グラフ/表/表記/共通骨格/レビュー運用）。**ルールの正本はここ**。矛盾する出典は用途別に整理済み
- `scripts/build_pptx.py` — 生成の入口。実体は `scripts/pptx_build/` パッケージ（2026-12-21に分割し、分割前後で生成物が一致することを確認済み）
  - `pptx_build/core.py` — テーマと共通の部品（文字・図形・箇条書き・見出し・脚注を置く関数）
  - `pptx_build/renderers_*.py` — 型ごとの描画プログラム130種を、型の種類ごとに6ファイルへ分類（basic/compare/charts/diagrams/flow/domain）
  - `pptx_build/engine.py` — 描画プログラムの一覧と生成の本体。新しい型は種類に対応する renderers_*.py に書いて、ここに登録する
- `scripts/lint_deck.py` — 機械チェック可能なルールの検査（箇条書き50字・句点・弱いリード文・漢字の開き・単位スペース・出所漏れ・スロット個数・見出しの縦読み表示）
- `scripts/lint_text.py` — デッキの文章を yomiyasu lint（--doc-type slides）で点検。候補は手がかりで、意味が変わる直しはしない。見出しは結論の言い切り文が指定形式のため「短い項目名に」の指摘は当てない
- `scripts/deck_spec.py` — コンサル向け追加機能の土台（データ台帳・Ghost・監査・Compile・Deep・出典Excel）
- `scripts/build_sources.py` — 出典ワークブック生成、`scripts/verify_sources.py` — Web出典の再確認
- `examples/sample_deck.json` — 基本14型のサンプル、`examples/showcase_deck.json` — 106枚のショーケース（意味付きダミー表示）、`examples/consulting_deck.json` — コンサル任意機能のサンプル
- `references/workflow.md` — 作成の工程（定義→調査→ストーリーライン→組む→機械チェック→目視→フレッシュアイ・レビュー）
- `references/consulting-mode.md` — データ台帳、出典Excel、Ghost、意思決定監査、Compile、Deep deck、構図レイヤー
- `macros/PptxRules.bas` — ルールのうち整形操作で表せるものを、手作り・他人の資料にも適用するPowerPoint VBAマクロ集（行間/フォント/句点/下線/単位スペース/グラフ整形/フッタースタンプ）。使い方は `macros/README.md`。判断が要るルールはマクロ対象外
- `macros/build_ppam.ps1` + `macros/customUI14.xml` + `macros/PptxRulesRibbon.bas` — マクロ集のリボン付きアドイン（.ppam）化。ビルドはWindows + PowerPointでスクリプト実行、読み込めば「整形ルール」タブが常駐する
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
  "theme": {"primary": "0F2B46", "accent": "E4572E", "font": "Meiryo UI", "font_en": "Meiryo UI", "mode": "handout"},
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
- 色・フォントは `theme` で差し替える（日本語 `font` / 英数字 `font_en` を分ける）。型の描画プログラムに色を直書きしない。
- フォントサイズは配布資料前提（タイトル23〜27pt・本文14pt前後・注/出所10pt台）。投影用は `theme.mode: "presentation"` として 32/24/18pt を目安にする。
- 最終ページを「ご清聴ありがとうございました」だけにしない。本筋から外れるページは消さず「参考）」を付ける。
- 新しい型・ルール・参考スライドを渡されたら、`references/adding-templates.md` の手順で、出典付きでカタログ／ルール集に追加する。作成の工程は `references/workflow.md`（定義→調査→ストーリーライン→組む→機械チェック→目視→レビュー）。
- 型と見本には実文を持たせない。見本（showcase）は意味付きダミー（実文相当の長さ）で示し、特定の題材に寄せない。使い方サンプル（sample_deck等）だけ架空の実文を使う。
- 会社テンプレート等の実ファイルは `templates/sources/` に置き、外部に送らない。
