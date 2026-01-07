# mog-mail-automation

Outlook の COM を使って TOML 設定からメール作成ウィンドウを開くシンプルなスクリプトです。送信はせず、件名・本文・宛先・添付を自動で入力した状態でウィンドウを表示します。ソースは `src/mail_automation` 配下に配置しています。

## セットアップ

1. 依存をインストール
	- `uv sync`
2. ツールとしてインストール（PATH に uv の bin が通っている前提）
	- `uv tool install .`
3. 設定ファイルを作成
	- `config.sample.toml` を `config.toml` にコピーして内容を編集

## 使い方

```bash
mog-mail-automation config.toml
# 文字コードを Shift_JIS で読みたい場合
mog-mail-automation config_sjis.toml --encoding shift_jis

# ドラッグ&ドロップ用バッチのテンプレートを表示
mog-mail-automation --print-batch
```

### TOML フォーマット例（テンプレート対応）

```toml
[vars]
user = "山田太郎"
receiver = "user@example.com"
report_month = "2026-01"
report_path = "./reports/summary.xlsx"

[mail]
to = ["{{ receiver }}"]
cc = []
bcc = []
subject = "{{ report_month }} レポート共有"
body = """
{{ user }} さん

{{ report_month }} のレポートを共有します。
"""
attachments = ["{{ report_path }}"]
```

`[vars]` に定義した値を Jinja2 テンプレートとして展開し、展開後の TOML を読み込みます。

- 使える変数は `[vars]` で定義したキーのみです（未定義はエラー）。
- `[vars]` 内でも相互参照できます（`receiver = "{{ user | lower }}@example.com"` など）。
- 日付は `{{ '' | today }}` で当日を挿入できます（デフォルト `YYYY-MM-DD`、`{{ '' | today("%Y/%m/%d") }}` のように書式指定も可）。
- テンプレート展開前後で TOML としてパース可能である必要があります（Jinja2 構文は文字列内に書く形を推奨）。

## 注意事項

- Windows 専用です（Outlook COM を利用）。
- スクリプトはメールを送信しません。開いたウィンドウで内容を確認の上、手動で送信してください。
