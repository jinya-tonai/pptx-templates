# フィードバック還元ログ

指摘を受けたら、原因と反映先をここへ残す。同じ指摘が繰り返されたら、
注意書きではなく lint・レンダラー・型のどれかへ寄せる。

| 日付 | 指摘 | 原因 | 反映先 | 検証 |
|---|---|---|---|---|
| 2026-12-09 | 数字の出典と計算過程を追える形にしたい | スライドへリテラル数字を書くと転記ずれと根拠不足が起きる | `scripts/deck_spec.py`、`references/consulting-mode.md` | `examples/consulting_deck.json` を lint・生成・出典Excel・レイアウト確認 |
| 2026-12-09 | 骨格だけ先に作って後から数字を入れたい | placeholder が通常の未完成と区別できなかった | Ghost状態とデータ要件 | consultingサンプルのGhostページを目視 |
| 2026-12-09 | 型は増えたが、結論の置き方が型ごとに固定されていた | 構図が型へ埋め込まれていた | sidebar / callout / so_what / basis / marks / panel_layout | consultingサンプルで目視、lintで反復警告 |
