# pptx-templates

スライドの「型（テンプレート）」と「ルール」を分けて蓄積し、PowerPointで直接編集できるネイティブPPTXを生成するスキルです。

> **これは完成済みスライドのテンプレート集ではありません。** AIに自由にデザインさせるためのものでもありません。AIがスライドを作るときに守るべき型とルールを明文化し、生成結果をlintで機械チェックする、「制約と検証の仕組み」です。生成されるカタログやサンプルは参照用で、そのまま完成品として使う前提ではありません（フォントは游ゴシック／Arial前提）。

## 何が入っているか

- **型カタログ** `templates/catalog.json` — よくあるスライドの型130種（全てレンダラー実装済み、自由描画含む）。各型に使う時／使わない時／必須要素／個数の目安つき
- **ルール集** `rules/RULES.md` — リード文・強調・グラフ・表・表記などの暗黙のルールを出典付きで整理
- **レンダラー** `scripts/build_pptx.py`（入口）＋ `scripts/pptx_build/` パッケージ — デッキJSON（型＋スロット）→ PPTX（python-pptx、テキスト・図形・表・グラフはすべてネイティブオブジェクト）。レンダラー本体はカテゴリ別6ファイル＋共通基盤core＋登録engineに分割
- **チェック** `scripts/lint_deck.py` / `scripts/lint_text.py` / `scripts/check_layout.py` — 箇条書きの長さ・句点・弱いリード文・出所漏れ・文字溢れなどを機械チェック
- **マクロ集** `macros/PptxRules.bas` — ルールのうち整形操作で表せるものを、手で作った資料にも適用するPowerPoint VBAマクロ
- **コンサル任意機能** `references/consulting-mode.md` — データ台帳、出典Excel、Ghost deck、意思決定監査、Compile忠実度、Deep deck、構図レイヤー。通常資料では使わなくてよい

## 使い方

### 0. セットアップ

```bash
pip install python-pptx openpyxl pillow
# 目視確認までやる場合は LibreOffice (soffice) と pdftoppm があるとよい
```

### 1. デッキを作る

作る順序は「伝えたいこと → 事実・グラフ → 見た目」です。いきなりJSONを書かず、まずスケルトン（全体の主張1行＋各ページの結論タイトル／役割／型の一覧）を文章で作り、タイトルだけ縦に読んで話が通るか確認します。

型は `templates/catalog.json` から選びます。`use_when` だけでなく `avoid_when` に当てはまらないか、`must_have` を材料が満たすか、`count`（個数の目安）に収まるかを確認してください。個数が超えたら文字を小さくせず、スライド分割か型変更で吸収します。

デッキJSONの最小例:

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

- `theme` で色とフォントを差し替えます（日本語 `font` / 英数字 `font_en`）。`mode` は配布資料前提の `"handout"`（タイトル23〜27pt・本文14pt前後）が既定、投影用は `"presentation"`（32/24/18pt目安）
- 全スライド共通スロット: `section`（章ラベル）/ `tag`（討議用・案・参考）/ `source`（出所）/ `note`（注）/ `notes`（スピーカーノート）
- 型ごとのスロットは catalog.json の `slots` が正本です

生成とチェック:

```bash
python3 scripts/lint_deck.py deck.json          # ルールの機械チェック
python3 scripts/lint_text.py deck.json          # 文章点検 (yomiyasu連携)
python3 scripts/build_pptx.py deck.json out.pptx
python3 scripts/check_layout.py out.pptx        # 文字溢れ・重なりの検査

# 目視確認 (PDF化して画像で見る)
soffice --headless --convert-to pdf out.pptx --outdir /tmp
pdftoppm -png -r 80 /tmp/out.pdf /tmp/slide
```

### 2. コンサル任意機能（判断資料・調査資料だけ）

数字の厳密さが要る資料では、データ台帳・出典Excel・Ghost・監査などの任意機能が使えます。通常資料に強制はしません。詳細は [references/consulting-mode.md](references/consulting-mode.md)。

```bash
python3 scripts/build_pptx.py examples/consulting_deck.json consulting.pptx \
  --sources-out consulting-sources.xlsx --strict
```

### 3. マクロで既存の資料を整形する

生成ではなく「手で作った資料・他人の資料をルールに寄せたい」ときは、PowerPoint VBAマクロ集が使えます。

1. 対象資料をPowerPointで開き、先に保存する
2. Alt+F11 →［ファイル］→［ファイルのインポート］で `macros/PptxRules.bas` を取り込む（リポジトリ版はUTF-8なので、日本語Windowsでインポートする場合はShift_JISに変換するか、標準モジュールへ直接貼り付ける）
3. Alt+F8 から実行（`ApplyAllFormatting` が一括版）

マクロ一覧と対応ルール、注意点は [macros/README.md](macros/README.md) を参照してください。

### 4. 型・ルールを増やす

育てる前提のスキルです。参考スライドや新しい知見を渡されたら、型／既存型の変種／ルール／蓄積不要に仕分け、出典付きで追加します。手順は [references/adding-templates.md](references/adding-templates.md)。
新しいレンダラーは、型のカテゴリに対応する `scripts/pptx_build/renderers_*.py` に `render_<id>` を実装し、`scripts/pptx_build/engine.py` の `RENDERERS` に登録します。

## リポジトリ構成

```
templates/catalog.json   型カタログ130種 (正本)
rules/RULES.md           ルール集 (正本)
scripts/
  build_pptx.py          生成の入口 (互換シム)
  pptx_build/            レンダラー本体 (core / renderers_* / engine)
  deck_spec.py           コンサル任意機能の基盤
  lint_deck.py / lint_text.py / check_layout.py   機械チェック
examples/                サンプルデッキJSON
macros/                  PowerPoint VBAマクロ集
references/              工程・コンサル機能・蓄積ルール
research/                出典対応表と分解メモ (生データは含めない)
```

## サンプル

- `examples/sample_deck.json` — 基本14型
- `examples/showcase_deck.json` — 106枚のショーケース（文言は意味付きダミー、数値は説明用の架空データ）
- `examples/consulting_deck.json` — データ台帳・推定・Ghost・監査・新型10種のサンプル（数値は説明用の架空データ）

## 出典について

初期の型とルールは、公開されているスライド作成の知見（X投稿10件）を調査して抽出・再構成したものです。出典と抽出対応表は `research/x-posts/SOURCES.md` にあります。投稿本文・画像そのものはリポジトリに含めていません。

## 参考にしたもの

コンサル型の型（全体マップ・章扉・軸ボックスの表・意思決定ページ等）と作成工程
（出典メモ・機械チェック・フレッシュアイ・レビュー）は
[carnot-tech/jinba-consulting-pptx-skill](https://github.com/carnot-tech/jinba-consulting-pptx-skill)
の考え方を参考に、自前で再構成・実装したものです。同リポジトリは PolyForm Noncommercial
ライセンスのため、コード・文章の転載はしていません。

外資コンサル各社（McKinsey / BCG / Bain / Big4 / Accenture 等）が公式公開している
レポートと、Xアカウント @taku_ppt の投稿画像も調査し、型の構造と作法を抽象化して
取り込んでいます。各社の文章・図・デザインの転載はしていません。
出典対応は `research/foreign-firms/SOURCES.md` と `research/taku-ppt/SOURCES.md`。

データ台帳・Ghost deck・意思決定監査・Compile・Deep deckなどの考え方は
[brianlee0113/hire-your-mck](https://github.com/brianlee0113/hire-your-mck)
を分解し、日本語の汎用資料向けに任意機能として自前実装したものです。
分解メモは `research/hire-your-mck/ANALYSIS.md` にあります。

## ライセンス

MIT（[LICENSE](LICENSE) を参照）
