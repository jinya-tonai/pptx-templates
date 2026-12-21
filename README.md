# pptx-templates

スライドの「型（テンプレート）」と「ルール」を分けて蓄積し、PowerPointで直接編集できるネイティブPPTXを生成するスキルです。

> **これは完成済みスライドのテンプレート集ではありません。** AIに自由にデザインさせるためのものでもありません。AIがスライドを作るときに守るべき型とルールを明文化し、生成結果をlintで機械チェックする、「制約と検証の仕組み」です。生成されるカタログやサンプルは参照用で、そのまま完成品として使う前提ではありません（フォントはMeiryo UI前提）。

## 何が入っているか

- **型カタログ130種** — スライドの「型」の一覧。各型に「どんな時に使うか／使わないか」「欠かせない要素」「個数の目安」が付いている
- **ルール集** — 行間の広さ、強調の仕方、グラフの見せ方など、資料作りの約束事をまとめたもの
- **生成プログラム** — 型と文章・数値（JSON）を渡すと、PowerPointでそのまま編集できるファイルを組み立てるプログラム
- **自動チェック** — 箇条書きの長さや句点、文字のはみ出し、出所の書き漏れなどを自動で点検する仕組み
- **マクロ集** — 手で作った資料にもルールを適用できる、PowerPoint用の整形マクロ
- **コンサル向け追加機能** — 出典管理など、数字の厳密さが要る資料向けの任意機能（通常資料では使わなくてよい）

## 使い方

### 会話で使う（本来の使い方）

このスキルは、Claude Code などのAIエージェントに読み込ませて、**チャットで話しかけて使う**ものです。JSONを書いたりコマンドを打ったりするのはAI側の仕事で、使う人がやることではありません。

導入: このリポジトリをスキルとして配置し、Pythonライブラリを用意します（初回のみ）。

```bash
pip install python-pptx openpyxl pillow
```

あとは普通に話しかけるだけです。たとえば:

- 「この内容で提案資料を作って。まず構成案を見せて」
  → AIが設計図（主張1行＋ページごとの結論タイトルと型）を見せてから、型を選んで生成し、自動チェックと目視確認まで済ませて渡します
- 「この前の資料、3ページ目のグラフだけ棒グラフに変えて」
  → 該当ページだけ直して再生成します
- 「手で作ったこの資料、行間とフォントをルールに合わせて整えて」
  → マクロ集で整形します（PowerPointで開いて使う場合）
- 「このスライドの作り方がよかった。型として覚えて」
  → 仕分けして、出典付きで型カタログかルール集に追加します
- 「行間は1.2〜1.3がいいらしい。ルールに入れて」
  → ルール集に反映し、生成側とマクロ側の両方に効かせます

使う人が意識するのは「何を伝えたい資料か」と「出来上がりの確認」だけです。

### コマンドで直接使う（中身を触る人向け）

仕組みの確認や保守のために、コマンドから直接動かすこともできます。まずサンプルをそのまま作ってみると動きが掴めます。

```bash
python3 scripts/build_pptx.py examples/sample_deck.json sample.pptx
```

#### 資料を作る流れ（AIが裏でやっている手順）

**1. 設計図を書く**
いきなり作り始めず、まず文章で2つだけ決めます。

- 資料全体で言いたいこと（1行）
- ページごとのタイトル一覧（タイトルは「項目名」ではなく、結論を言い切る文にする）

タイトルだけを上から読んで話が通ればOKです。

**2. ページごとに型を選ぶ**
`templates/catalog.json` が型の一覧です。各型に「使う時／使わない時」が書いてあるので、それを見て選びます。項目の数が型の目安を超えたら、文字を小さくせず、ページを分けるか別の型に変えます。

**3. 中身をJSONに書く**
1ページ＝1つの型＋その中身、という形で書きます。最小の例:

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

- `theme` で色とフォントを変えます。`mode` は配布資料向けの `"handout"` が既定で、画面に映して発表する資料は `"presentation"`（文字が大きめになります）
- どのページにも書ける共通項目: `section`（章の名前）/ `tag`（「討議用」などの印）/ `source`（出所）/ `note`（注釈）/ `notes`（発表者ノート）
- 型ごとに書ける項目は、型カタログの `slots` に書いてあります

**4. チェックして、生成する**

```bash
python3 scripts/lint_deck.py deck.json           # 書き方のルール違反を点検
python3 scripts/lint_text.py deck.json           # 文章の点検
python3 scripts/build_pptx.py deck.json out.pptx # 生成
python3 scripts/check_layout.py out.pptx         # 文字のはみ出し・重なりを点検
```

**5. 目で見る**
PDFにして画像で開き、崩れているページがないか確認します。

```bash
soffice --headless --convert-to pdf out.pptx --outdir /tmp
pdftoppm -png -r 80 /tmp/out.pdf /tmp/slide
```

### マクロで整形する（手で作った資料向け）

生成ではなく整形なら、PowerPoint用マクロ集（`macros/PptxRules.bas`）があります。手で作った資料や他人が作った資料を開いて実行すると、行間・フォント・句点・単位スペース・グラフの見た目をルールに合わせて一括で整えます。

1. 対象の資料をPowerPointで開き、**先に保存する**（マクロの処理はCtrl+Zで完全には戻らない）
2. Alt+F11 でVBAエディタを開く
3. ［ファイル］→［ファイルのインポート］で `macros/PptxRules.bas` を取り込む（日本語WindowsのVBAエディタでは、先にShift_JISへ変換してから取り込むこと。変換しないとコメントが文字化けする。標準モジュールへ直接貼り付ける場合は不要）
4. Alt+F8 でマクロ一覧を開き、実行したいものを選ぶ。通常は `ApplyAllFormatting`（整形を一括実行）だけで足りる

マクロは8本あり、行間だけ・フォントだけ、のように個別にも実行できます。一覧と注意事項は [macros/README.md](macros/README.md) を参照。

よく使う場合はアドイン化がおすすめです。`macros/build_ppam.ps1`（Windows + PowerPoint）を実行するとリボン付きアドイン `PptxRules.ppam` ができ、一度読み込めばどの資料でも「整形ルール」タブから実行できます。手順は [macros/README.md](macros/README.md) の「アドイン化」を参照。

### その他の使い方

- **数字の厳密さが要る資料**（判断資料・調査資料）: 出典の一覧表（Excel）を一緒に出すなどの追加機能があります。通常の資料では使いません。[references/consulting-mode.md](references/consulting-mode.md)
- **型やルールを増やしたい**: 参考スライドや新しい知見は、型／型の変種／ルール／追加しない、のどれかに仕分けて出典付きで足します。手順は [references/adding-templates.md](references/adding-templates.md)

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
