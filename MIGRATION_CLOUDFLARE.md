# Cloudflare Workers 版への移行メモ

今回の版は「手元のPCで stdio で動く」版です。ロードマップの計画どおり Cloudflare Workers でリモートMCPサーバーとして動かすときに必要なことをまとめます。
(2026-12-22 時点のメモ。Cloudflare 側の仕様・料金は移行時に公式ドキュメントで必ず確認し直すこと)

## 何が変わるか

| 項目 | ローカル版(今) | Workers 版 |
|---|---|---|
| 通信 | stdio(Claude が子プロセスとして起動) | Streamable HTTP(URL で接続するリモートMCP) |
| 台帳の置き場所 | PC のフォルダ | **ファイルシステムが無い**ので R2(オブジェクトストレージ)か Google スプレッドシート/Microsoft 365(OneDrive)の API |
| 認証 | 不要(自分のPC) | **必須**。OAuth(Cloudflare の `workers-oauth-provider`)か、最低でもAPIトークン |
| 書き込み可否 | 環境変数 `LEDGER_MCP_ALLOW_WRITE` | 利用者ごと(OAuth のスコープ/権限)に持つ |
| 言語 | Python(公式SDK `mcp`) | TypeScript(公式SDK `@modelcontextprotocol/sdk` + Cloudflare の `agents` パッケージ `McpAgent`)が一番情報が多い。Python Workers もあるが、openpyxl 等の依存が動くかは要検証 |

## 移植の方針

1. `src/ledger_mcp/ledger.py` の「表を dict の配列として扱う処理」(search / sum_if / monthly_summary / 値の解釈)を TypeScript に移す。
   テストケース(`tests/test_ledger.py`)をそのまま TS のテストに書き写して、同じ結果になることを確認する。
2. ファイル読み込みを差し替える:
   - .xlsx は SheetJS(xlsx)や exceljs など Workers で動くライブラリで読む(CPU時間・メモリ制限に注意)
   - CSV は Shift_JIS の扱いに `TextDecoder("shift_jis")` を使う
   - 置き場所は R2 か、顧客の Google スプレッドシート/OneDrive(この場合は顧客側でのAPI許可が必要)
3. `append_row` は R2 の場合「読み込み→追記→全体を書き戻し」になる。同時書き込み対策に Durable Objects でロックするか、追記を別ログに溜める設計にする。
4. 承認が必要な書き込みは approval-gate-mcp と組み合わせる(リモート版では承認UIをWebで作る必要あり)。

## ユーザーが作るアカウント・準備するもの

| 必要なもの | 用途 | 費用の目安 |
|---|---|---|
| Cloudflare アカウント | Workers / R2 / KV / Durable Objects | Workers は無料枠あり。Durable Objects・R2 は使い方次第で有料プラン(Workers Paid)が必要になる可能性。移行時に料金ページで確認 |
| (任意)独自ドメイン | `mcp.example.jp` のようなURLで提供する場合 | ドメイン代 |
| GitHub アカウント | ソース公開・Workers への自動デプロイ | 無料 |
| OAuth の認可元(どれか1つ) | 利用者のログイン。GitHub OAuth App / Google Cloud の OAuth クライアント / Microsoft Entra のアプリ登録 | 無料枠で足りる想定 |
| (Sheets/Excel Online 連携する場合)Google Cloud プロジェクト または Microsoft Entra アプリ | 顧客の台帳APIを読むため | 無料枠で足りる想定 |

ローカルで必要になるもの: Node.js(LTS)と `wrangler`(Cloudflare の CLI。プロジェクトの `node_modules` に入れて `npx wrangler` で使う)。
※ 2026-12-22 時点のこのPCには Node.js が入っていなかったため、今回は Python で実装した。

## 移行時のチェックリスト

- [ ] Cloudflare アカウント作成・支払い方法の要否確認(ユーザー作業)
- [ ] OAuth の認可元を決めて、クライアントID/シークレットを発行(ユーザー作業。シークレットは `wrangler secret put` で登録し、ファイルに書かない)
- [ ] Node.js を入れ、`npm create cloudflare@latest` でリモートMCPのテンプレートから作る
- [ ] ledger.py のロジックとテストを TS に移植
- [ ] R2 のバケット作成、台帳のアップロード方法を決める
- [ ] `npx wrangler dev` でローカル確認 → MCP Inspector や Claude から URL 接続して確認
- [ ] `npx wrangler deploy`(公開。ここから外部に見える)
- [ ] 利用規約・データの扱い(顧客の台帳を預かる場合の説明)を用意
