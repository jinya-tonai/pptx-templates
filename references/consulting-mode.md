# コンサル任意機能

汎用プラグインのまま、判断資料・調査資料で必要な厳密さを任意レイヤーとして足す。
通常の報告・営業・社内共有では使わなくてよい。`mode: "consulting"`、`mode: "deep"`、
または `strict_sources: true` のときだけ、出典と監査を強く検査する。

参考にした考え方は `research/hire-your-mck/ANALYSIS.md` に記録した。
文章・コードは転載せず、日本語資料向けに再構成している。

## モード

| mode | 用途 | 厳密さ |
|---|---|---|
| 省略 / `standard` | 通常資料 | リテラル数字可。出典は通常ルール |
| `consulting` | 判断を求める資料 | データ台帳と意思決定監査を推奨。検査エラーでは生成停止 |
| `deep` | 30〜60枚の診断・提案 | consulting＋問題定義・イシューツリー検査 |
| `ghost` | 骨格だけ先に作る | スライド状態と不足データを明示 |
| `compile` | 既存分析・既存デッキの整形 | 意味を変えない忠実度管理 |

## データ台帳

スライドへ数字を直接書く代わりに、デッキ直下へ `data_points` と `sources` を置ける。

```json
{
  "mode": "consulting",
  "strict_sources": true,
  "sources": [
    {
      "id": "estat",
      "kind": "web",
      "name": "統計表名",
      "publisher": "発行者",
      "tier": "T1",
      "url": "https://example.invalid/",
      "published": "2026-01-01",
      "accessed": "2026-12-09"
    }
  ],
  "data_points": [
    {
      "id": "adoption",
      "label": "導入率",
      "value": 0.18,
      "unit": "%",
      "period": "2026年",
      "geography": "日本",
      "definition": "対象企業のうち導入済みの割合",
      "source_id": "estat",
      "excerpt": "導入率は18%である",
      "locator": "表1",
      "used_in": "要約と計算ブリッジ"
    }
  ],
  "slides": [
    {
      "id": "summary",
      "template": "message_bullets",
      "title": "導入率は{{data:adoption}}にとどまり、未導入層が残る",
      "bullets": [{"head": "対象を絞る", "body": "既存顧客から始める"}]
    }
  ]
}
```

参照方法は3つ。

- 文字列中: `{{data:adoption}}`
- スロット値: `{"data_ref": "adoption"}`。数値スロットでは数値、文字スロットでは表示文字列になる
- 項目に埋め込む: `{"data_ref": "adoption", "head": "導入率"}`。`value` と `display` が補われる

未確定値は `{"placeholder": true, "label": "必要なデータ"}`。
数値スロットでは0、文字では「?」として描かれる。

### 計算値と推定値

```json
{
  "id": "uplift",
  "label": "年間売上増",
  "value": 0.648,
  "unit": "億円",
  "decimals": 2,
  "derived_from": ["customers", "adoption", "price"],
  "formula": "対象顧客数 × 導入率 × 年間単価 ÷ 1億円",
  "calc": "customers * adoption * price / 100000000",
  "estimate": true,
  "assumptions": ["導入率は試行前前提", "解約と値引きは含まない"],
  "range": {"low": 0.43, "high": 0.86, "basis": "導入率の低位・高位"}
}
```

`calc` は再計算され、値と合わなければエラーになる。
推定値を使うスライドでは、根拠帯、計算ブリッジ、推定モデル、または注で前提が見える形にする。

### 出典の信頼度

- `T1`: 公式統計、規制当局、有価証券報告書、論文、企業の自社開示
- `T2`: 調査会社、業界団体、信頼できる調査
- `T3`: 他者の数字を報じた記事。`cites` に一次出典を書き、原則として一次出典へ遡る
- `T4`: ブログ、ベンダーの市場主張、統計まとめサイト。数字の根拠にしない
- `user`: 利用者提供資料。`excerpt` または `locator` を残す
- `derived`: 自分の計算。`derived_from` と `formula` を残す

Web出典では、引用文の中に値があること、期間・地域・母集団・定義がラベルと合うことを確認する。
4年以上前の出典は、最新版である理由を `recency_ok` に書く。

生成直前の再確認:

```bash
python3 scripts/verify_sources.py deck.json --write deck.verified.json
```

PDF確認には PyMuPDF が必要。確認結果は `verified` に残り、出典Excelのグレードへ反映される。

### 出典Excel

```bash
python3 scripts/build_pptx.py deck.json out.pptx --sources-out out-sources.xlsx --strict
# または
python3 scripts/build_sources.py deck.json out-sources.xlsx
```

シートは Index、Data、ページ別、Calculations、Sources、Audit。
Calculations の値は Data シートへの生きたExcel数式になる。

## Ghost deck

スライドに `status` を付ける。

- `ghost`: 図表骨格と「?」値、証明すべき結論、必要なデータを表示
- `drafted`: 一部未確定。未確定表示だけ付ける
- `filled`: 完成。placeholderが残るとエラー

```json
{
  "id": "market",
  "template": "bar_chart",
  "status": "ghost",
  "title": "地域別需要は首都圏が突出する見込みである",
  "takeaway_to_prove": "首都圏から始める理由を需要の大きさで示す",
  "data_requirements": [
    {
      "description": "地域別需要指数",
      "recommended_exhibit": "横棒で順位を示す",
      "candidate_sources": ["顧客台帳", "地域別売上"],
      "status": "needed"
    }
  ],
  "categories": ["首都圏", "関西"],
  "series": [{"name": "需要指数", "values": [
    {"placeholder": true, "label": "首都圏の需要指数"},
    {"placeholder": true, "label": "関西の需要指数"}
  ]}]
}
```

同じJSONのまま placeholder を data_ref へ差し替え、`status: "filled"` にして完成版へ移る。

## 意思決定監査

判断資料では、本文を組む前に `decision_audit` を置く。

- `constraints`: 予算、期限、承認、契約、既知コスト。見出し数字へ反映したか
- `alternatives`: 懐疑派が推す最強の代替案。小規模・段階導入・安い代替策を含む
- `failure_threshold`: どの入力がどこまで動くと結論が崩れるか
- `cases`: ベースケースとストレスケース
- `gap`: 目標に届かない場合の不足と埋め方
- `gates`: 指標、閾値、確認時期、超えたときの対応

各指摘は `body` / `backup` / `drop` に仕分けし、載せた `slide_ids` を残す。
監査したこと自体を見せるスライドは作らず、結果だけを本文・付録・次アクションへ反映する。

## Compile / Restyle

既存分析や既存デッキを整える場合は `mode: "compile"` と `compile` ブロックを使う。

- `variant: "restyle"`: 順序と1枚1論点を保ち、見た目と言葉だけ整える
- `variant: "restructure"`: 結論と条件を保ち、並べ替え・分割・統合も行う
- `units`: 結論、条件、根拠、代替案、閾値、リスク、次アクションの棚卸し
- `critical: true`: 重要単位。付録だけに置かず、載せたスライドを記録する
- `untraceable`: 追跡できない数字。重要数字は利用者の判断 `ack` なしに確定しない
- `corrections`: 誤りを直した場合の変更前、変更後、理由、証拠、影響スライド
- `check.preserved`: 単位ごとに数字・条件・確信度・順位が保たれたか

見た目を良くするために、条件、順位、数字の意味を変えない。
誤りが疑われる場合は、同じ指標・定義・母集団・期間であることを確かめてから直す。

## Deep deck

30〜60枚の診断・提案では `mode: "deep"` とし、`problem` と `issue_tree` を置く。

- `problem`: 問題文、意思決定者、成功条件、期限、必要な精度、対象外
- 枝はラベルではなく、検証可能な仮説文にする
- 葉ごとに重要度、影響可能性、分析計画、想定図表、候補出典を残す
- 切った枝には `cut_reason` を残し、「追わなかった論点」として付録へ置く
- 調査後は `finding.verdict` を `confirmed` / `revised` / `refuted` とする
- 否定・修正された仮説をタイトルに残さない
- 枝番号を章、リードスライド、証拠スライド、付録の順序へ対応させる

## 構図レイヤー

型とは別に、結論の置き方を指定できる。

```json
{
  "template": "bar_chart",
  "title": "結論を言い切る",
  "categories": ["A", "B"],
  "series": [{"name": "値", "values": [10, 20]}],
  "sidebar": {
    "head": "意味合い",
    "bullets": [{"head": "Bが主因", "body": "差の大部分を説明する"}],
    "markers": true,
    "style": "box"
  },
  "marks": [{"n": 1, "x": 8.2, "y": 3.1, "note": "注目点"}],
  "basis": {"head": "根拠", "text": "前提と計算方法"},
  "so_what": "次に決めることを一文で置く"
}
```

- 図表全体への結論: `sidebar` または `so_what`
- 図表の一部への結論: `marks`、`callout`、強調色
- 同じ主張への複数証拠: `panel_layout` と `widths`
- 結論を置かない: タイトルだけで閉じる

同じ結論装置が3枚続く、1つの装置が4割を超える、同じ型が3割を超える場合はlintで警告する。
サイドバーが本文と同じ数字を繰り返す場合も警告する。

## メッセージから型を選ぶ

スライドに `message_type` と `rationale` を残す。

| message_type | 第一候補 |
|---|---|
| `ranking` | bar_chart、bar_table、big_numbers |
| `time_series` | line_chart、stacked_area、slope_chart |
| `mix` | stacked_bar、stacked_area、marimekko |
| `component` | waterfall、calculation_bridge、decomposition_tree |
| `correlation` | scatter、bubble_chart、matrix_plot |
| `frequency` | survey_bars、survey_voices、heatmap |
| `structure` | pillars、issue_tree、org_chart、landscape |
| `argument` | message_bullets、findings_columns、panel_layout |
| `comparison` | bar_table、axis_table、heatmap、dumbbell、map_japan |
| `process` | process、gantt、workflow_flow、swimlane |
| `decision` | decision、decision_flow、initiative_one_pager、next_actions |
| `estimate` | calculation_bridge、estimate_model、tornado、cost_curve |

第一候補でない型を使う場合は、`rationale` に理由を残す。

## チェックポイント

確認は次の3地点に絞る。既に決まっていることは聞き直さない。

1. ブリーフ: 作るもの、材料、読み手と判断、見た目
2. ストーリーライン: データ収集前に骨格を承認
3. 不足データ: 推奨値と根拠、材料提供、追加調査、仮置きの選択肢

質問は自由記述で返させるより、推奨案を先頭に置いた選択肢にする。

## 依存関係

```bash
pip install python-pptx openpyxl pillow
# PDF出典の再確認も行う場合
pip install pymupdf
```
