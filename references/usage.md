# JSONと実行例

Python 3.11+ / openpyxl 3.1.5。ローカルまたは Python サンドボックスで実行。ネット接続や Excel のインストールは必須ではない。LibreOffice は任意。コマンドのパスは環境に合わせる。

`request.json`:

```json
{
  "recalculate": false,
  "changes": [
    {
      "sheet": "Sheet1", "cell": "C5",
      "after": {"type": "n", "value": 150},
      "reason": "確定した予算に更新", "impact": "C5を参照する集計式"
    },
    {
      "sheet": "Sheet1", "cell": "D5",
      "after": {"type": "f", "value": "=C5*1.1"},
      "reason": "計算式の修正", "impact": "D5を参照する集計式"
    }
  ]
}
```

変更前の値は request に書かず、plan コマンドが調査から取得する。文字列は `s` を指定し、`=ABC` も数式ではなく文字列として保存する。数式を固定値にする場合だけ、ユーザーが認めたうえで当該変更に `"allow_formula_overwrite": true` を追加する。重複セル指定、空の変更、同値変更は拒否する。

```bash
python scripts/inspect_and_edit.py inspect --source input.xlsx --out inspection.json
python scripts/inspect_and_edit.py plan --source input.xlsx --inspection inspection.json --request request.json --out plan.json
# Show plan.json and obtain user approval for its exact approval_sha256.
python scripts/inspect_and_edit.py apply --source input.xlsx --inspection inspection.json --plan plan.json --approve APPROVED_SHA256 --out edited.xlsx --report edit_report.json
python scripts/inspect_and_edit.py verify --source input.xlsx --inspection inspection.json --plan plan.json --result edited.xlsx --report verify.json
```

再計算を実行する場合は request の `recalculate` を true として計画を作り承認する。SKILL.md の recalc コマンドを実行し、成功時は recalculated.xlsx に対して verify も実行する。LibreOffice の変換ファイル自体は納品せず、全セルの値・数式が一致するときのみ通常の数式のスカラーキャッシュを移植する。移植後の構造比較で差分があれば拒否する。厳格な比較は誤検知を許容する安全側の設計である。

Patch Spec は plan.json の `changes`（sheet, cell, before, after, reason, impact, allow_formula_overwrite）である。ネイティブ操作前にも元ファイルのハッシュと before の照合を行う。外部操作で得たブックは verify で比較する。verify はネイティブ Excel での機能保持・見た目の一致・マクロ安全性を証明しない。

調査JSONは全保存セルと数式キャッシュ、参照トークン、部品ハッシュを含む。先頭20行の文字列数に基づくヘッダー候補は最大3件。max_row/max_column は書式を含む使用範囲の指標であり、実データ件数ではない。参照トークンは静的な字句抽出で、INDIRECT 等の参照先は確定しない。

保護・未知部品・拡張要素・配列/共有数式・マクロ・コメント・テーブル・条件付き書式等が見つかると保守的に patch_only となる。openpyxl がサポートする機能でも保持を優先して停止する。スクリプトはセル値・式・基本書式・代表的構造の比較を行うが、OOXML 全属性の意味的比較や画像レンダリングは行わない。必要に応じて別の検証手段を使う。

## 回帰テスト

```bash
python scripts/test_workflow.py
```

一時ディレクトリで合成ブックを作り、通常の編集、承認制御、元ファイル不変、結合セル、チャートの経路分岐、予定外の編集検出、再計算・新規エラーの拒否を確認する。LibreOffice がない環境では再計算テストをスキップする。実際のマクロ・スライサー・Power Query の機能保持は未検証であり、ネイティブ経路を優先する。
