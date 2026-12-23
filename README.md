# ledger-mcp

Excel(.xlsx)/CSV の台帳を、Claude などの AI から **読む・検索する・集計する(SUMIF・月別集計)・(設定すれば)1行追記する** ための MCP サーバーです。
売上台帳・経費台帳・仕入台帳のように「1行目が見出し、2行目からデータ」の表を想定しています。

- 公式 MCP Python SDK(`mcp` 2.x の `MCPServer`)で実装、stdio で動きます
- 書き込み(追記)ツールは **既定で無効**。有効にしない限り AI からは見えません
- 指定したフォルダの外のファイルは開きません

> 今回の版はローカル(stdio)専用です。Cloudflare Workers 版の計画は [MIGRATION_CLOUDFLARE.md](MIGRATION_CLOUDFLARE.md) を参照。

## できること(ツール一覧)

| ツール | 内容 | 書き込み |
|---|---|---|
| `list_ledgers` | 台帳フォルダ内の .xlsx / .csv を一覧 | なし |
| `describe_ledger` | 列名・行数・シート名・先頭3行・計算結果の無い数式セル数 | なし |
| `read_rows` | 指定位置から N 行読む(最大500) | なし |
| `search_rows` | 文字列を含む行を探す(列指定可・部分一致) | なし |
| `sum_if` | Excel の SUMIFS 相当。`{"状態": "入金済"}` `{"金額": ">=10000"}` `{"状態": "<>キャンセル"}` | なし |
| `monthly_summary` | 日付列の年月ごとに合計・件数。`group_by` で「年月×勘定科目」なども可 | なし |
| `append_row` | 末尾に1行追記(列名で指定・知らない列名はエラー・追記前に `.bak` を作成) | **あり(既定で無効)** |

値の解釈:
- 金額は `1,234` `¥5,000` `12円` `△300`(マイナス) `(20)`(マイナス) を数値として扱います
- 日付は Excel の日付セル、`2026/1/5` `2026-01-05` `2026年1月5日` を年月として扱います
- CSV は UTF-8(BOM有無)と Shift_JIS(cp932)を自動判別。追記も元の文字コードで書きます

## インストール

Python 3.10 以上が必要です。

```powershell
cd C:\path\to\ledger-mcp
python -m venv .venv
.venv\Scripts\python -m pip install -e .
# テストも動かす場合
.venv\Scripts\python -m pip install -e ".[dev]"
.venv\Scripts\python -m pytest
```

サンプル台帳(架空データ)は `samples/` にあります。作り直すときは `.venv\Scripts\python samples\make_samples.py`。

動作確認(サンプルを一時フォルダにコピーし、stdio でサーバーを起動して各ツールを呼ぶ):

```powershell
.venv\Scripts\python scripts\smoke_client.py
```

## 設定

| 環境変数 | 引数 | 意味 |
|---|---|---|
| `LEDGER_MCP_ROOT` | `--root` | 台帳を置くフォルダ(必須)。この外は開かない |
| `LEDGER_MCP_ALLOW_WRITE` | `--allow-write` | `1` / `true` で `append_row` を公開する |

## Claude Code への登録

起動コマンドは **`.venv\Scripts\python.exe -m ledger_mcp`** を推奨します
(Windows 11 の「スマート アプリ コントロール」が、pip が作る `ledger-mcp.exe` を初回にブロックすることがあったため)。
パスはすべて **絶対パス** で書いてください(Claude Code はプロジェクトのフォルダから起動するとは限りません)。

### 書き方

```
claude mcp add [--scope local|project|user] [-e 変数=値 ...] <名前> -- <起動コマンド> [引数 ...]
```

- `--` より前は `claude mcp add` 自身のオプション、`--` より後ろがサーバーの起動コマンドです。
  `--root` `--allow-write` は **`--` の後ろ** に書きます(前に書くと `claude` のオプション扱いになり失敗します)。
- `--scope`(`-s`)は登録先です。

  | scope | 保存先 | 使える範囲 |
  |---|---|---|
  | `local`(既定) | `~/.claude.json` の、そのプロジェクト用の欄 | 自分・そのプロジェクトだけ |
  | `project` | プロジェクト直下の `.mcp.json` | そのフォルダで Claude Code を開いた人全員(初回に承認を求められる) |
  | `user` | `~/.claude.json` | 自分・全プロジェクト |

  まず試すなら `project` で、試し用フォルダに `.mcp.json` を作るのが一番影響が小さいです(フォルダを消せば元通り)。
  この `.mcp.json` には個人のパスが入るので、`.gitignore` で除外してあります。

### Windows での例(PowerShell)

```powershell
# 試し用フォルダで、読み取り専用で登録(.mcp.json がこのフォルダに作られる)
cd C:\work\ledger-try
claude mcp add --scope project ledger -- C:\path\to\ledger-mcp\.venv\Scripts\python.exe -m ledger_mcp --root C:\path\to\台帳フォルダ

# 追記(append_row)も許可する場合
claude mcp add --scope project ledger -- C:\path\to\ledger-mcp\.venv\Scripts\python.exe -m ledger_mcp --root C:\path\to\台帳フォルダ --allow-write

# 環境変数で渡す書き方でも同じ(-e は名前より前)
claude mcp add --scope project -e LEDGER_MCP_ROOT=C:\path\to\台帳フォルダ ledger -- C:\path\to\ledger-mcp\.venv\Scripts\python.exe -m ledger_mcp

# 確認・削除
claude mcp list
claude mcp get ledger
claude mcp remove ledger --scope project
```

作られる `.mcp.json` はこの形です(手で書いても同じ):

```json
{
  "mcpServers": {
    "ledger": {
      "type": "stdio",
      "command": "C:\\path\\to\\ledger-mcp\\.venv\\Scripts\\python.exe",
      "args": ["-m", "ledger_mcp", "--root", "C:\\path\\to\\台帳フォルダ"],
      "env": {}
    }
  }
}
```

登録後、そのフォルダで Claude Code を起動して `/mcp` を開き、`ledger` が connected になっていれば使えます。
(`.mcp.json` のサーバーは初回に「使ってよいか」の確認が出ます。)

### `--allow-write` の意味

- **付けない(既定)**: 読み取り専用。`append_row` ツールはサーバーに登録されず、AI からは存在自体が見えません。台帳ファイルは一切書き換わりません。
- **付ける**(または `LEDGER_MCP_ALLOW_WRITE=1`): `append_row` が公開され、AI が台帳の末尾に1行追記できるようになります。
  追記前に `<ファイル名>.bak` を1世代だけ作ります。xlsx は数式の計算結果やグラフ等が消えることがあるので([制限事項](#制限事項))、
  **本番の台帳ではなくコピーで試してから** 付けてください。
- どちらの場合も `--root` の外のファイルは開けません。

### 登録前の動作確認

Claude Code に登録する前に、同じ stdio 方式でサーバーを起動して全ツールを呼ぶ確認ができます:

```powershell
.venv\Scripts\python scripts\verify_stdio.py   # 全ツール+異常系を判定し「結果: N/N 通過」を表示
```

## Claude Desktop への登録

`%APPDATA%\Claude\claude_desktop_config.json` に追記して、Claude Desktop を再起動します。

```json
{
  "mcpServers": {
    "ledger": {
      "command": "C:\\path\\to\\ledger-mcp\\.venv\\Scripts\\python.exe",
      "args": ["-m", "ledger_mcp"],
      "env": {
        "LEDGER_MCP_ROOT": "C:\\path\\to\\台帳フォルダ",
        "LEDGER_MCP_ALLOW_WRITE": "0"
      }
    }
  }
}
```

## 使い方の例(AIへの頼み方)

- 「売上台帳の列を教えて」→ `describe_ledger`
- 「2026年の経費を月別・勘定科目別に集計して」→ `monthly_summary(group_by="勘定科目", year=2026)`
- 「入金済の売上合計は?」→ `sum_if(sum_column="金額", criteria={"状態": "入金済"})`

## 制限事項

- **数式は計算しません。** .xlsx の数式セルは「最後に Excel で保存したときの計算結果」を読みます。
  openpyxl など Excel 以外で作った/保存したファイルは計算結果が空のことがあり、その場合 `describe_ledger` の
  `formula_cells_without_cached_value` が 0 より大きくなります。
- **追記すると、そのブックの数式セルの計算結果が消えます**(openpyxl の仕様)。Excel で一度開いて保存すると戻ります。
  `append_row` はその場合 `warning` を返します。数式の多いブックへの追記は、CSV への追記や別シートへの追記を検討してください。
- 追記時、グラフ・画像・ピボットテーブル・条件付き書式の一部など、openpyxl が扱えない要素が失われることがあります。
  **本番の台帳では必ずコピーで試してから** 有効にしてください(`.bak` は直前1世代だけ残ります)。
- 見出しは1行目固定です。結合セルや複数行見出しの表は想定していません。
- .xls(旧形式)・.xlsm・Google スプレッドシートは未対応です。
- Excel でファイルを開いたまま追記すると保存に失敗します(Windows のファイルロック)。
- 同時に複数のクライアントから追記することは想定していません。
- 1回の読み込みでファイル全体をメモリに読みます。数十万行の台帳は遅くなります。

## ライセンス

MIT(`LICENSE` を参照)
