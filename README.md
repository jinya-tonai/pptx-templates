# pptx-templates

スライドの「型（テンプレート）」と「ルール」を分けて蓄積し、PowerPointで直接編集できるネイティブPPTXを生成するスキルです。

> **これは完成済みスライドのテンプレート集ではありません。** AIに自由にデザインさせるためのものでもありません。AIがスライドを作るときに守るべき型とルールを明文化し、生成結果をlintで機械チェックする、「制約と検証の仕組み」です。生成されるカタログやサンプルは参照用で、そのまま完成品として使う前提ではありません（フォントは游ゴシック／Arial前提）。

## 何が入っているか

- **型カタログ130種** — スライドの「型」の一覧。各型に「どんな時に使うか／使わないか」「欠かせない要素」「個数の目安」が付いている
- **ルール集** — 行間の広さ、強調の仕方、グラフの見せ方など、資料作りの約束事をまとめたもの
- **生成プログラム** — 型と文章・数値（JSON）を渡すと、PowerPointでそのまま編集できるファイルを組み立てるプログラム
- **自動チェック** — 箇条書きの長さや句点、文字のはみ出し、出所の書き漏れなどを自動で点検する仕組み
- **マクロ集** — 手で作った資料にもルールを適用できる、PowerPoint用の整形マクロ
- **コンサル向け追加機能** — 出典管理など、数字の厳密さが要る資料向けの任意機能（通常資料では使わなくてよい）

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
新しい型を増やすときは、型のカテゴリに対応する `scripts/pptx_build/renderers_*.py` に描画関数を書き、`scripts/pptx_build/engine.py` の一覧に登録します。

## リポジトリ構成

```
templates/catalog.json   型カタログ130種 (正本)
rules/RULES.md           ルール集 (正本)
scripts/
  build_pptx.py          生成の入口
  pptx_build/            生成プログラム本体 (共通部品 / 型ごとの描画 / 登録)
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

## ライセンス

MIT（[LICENSE](LICENSE) を参照）
