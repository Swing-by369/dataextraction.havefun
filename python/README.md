# Python版（ローカルPCでExcelに出力）

スプレッドシートではなく、手元のExcelファイルで動かしたい場合の版です。
`target_companies_list.xlsx` を読み込み、`sales_proposals.xlsx` を出力します。

> ふだんは **スプレッドシート版（自動）** がおすすめです（リポジトリ直下の [`README.md`](../README.md)）。
> こちらはPCで手動実行したい人向けの代替手段です。

## 使い方

### 1. 必要なものをインストール（初回のみ）

```bash
cd python
pip install -r requirements.txt
```

### 2. APIキーを設定

Anthropic の APIキー（`sk-ant-...`）を環境変数にセットします。

- macOS / Linux:
  ```bash
  export ANTHROPIC_API_KEY="sk-ant-ここにキー"
  ```
- Windows (PowerShell):
  ```powershell
  $env:ANTHROPIC_API_KEY="sk-ant-ここにキー"
  ```

> APIキーの取得方法は、リポジトリ直下 [`README.md`](../README.md) の「STEP 0」を参照してください。

### 3. 実行

```bash
python generate_proposals.py path/to/target_companies_list.xlsx
```

実行すると、同じフォルダに **`sales_proposals.xlsx`** が作成されます。
出力ファイル名を変えたい場合は2つ目の引数で指定できます:

```bash
python generate_proposals.py target_companies_list.xlsx 出力.xlsx
```

## 出力される列

元の表の右側に、次の列が自動で追加されます。

`想定されるIT課題` / `提案アイデア①` / `提案アイデア②` / `提案アイデア③` / `ステータス`

## 設定の変更

`generate_proposals.py` 冒頭の定数で調整できます。

| 定数 | 意味 |
|---|---|
| `SELF_HOMEPAGE_URL` | 自社ホームページ（提案の軸） |
| `SELF_COMPANY_PROFILE` | 自社サービスの説明文 |
| `CLAUDE_MODEL` | 使うモデル（高品質 `claude-opus-4-8` / バランス `claude-sonnet-4-6` / 低コスト `claude-haiku-4-5-20251001`） |
