"""ledger-mcp: Excel/CSV 台帳を読む・検索する・集計する(・設定で追記する) MCP サーバー(stdio)。

設定(環境変数 または コマンドライン引数):
  LEDGER_MCP_ROOT        / --root         台帳を置くフォルダ。この外のファイルは開かない(必須)
  LEDGER_MCP_ALLOW_WRITE / --allow-write  1/true のときだけ append_row ツールを公開する(既定: 無効)
"""

from __future__ import annotations

import argparse
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from . import ledger as L

MAX_LIMIT = 500


@dataclass
class Config:
    root: Path
    allow_write: bool = False


def _truthy(v: str | None) -> bool:
    return (v or "").strip().lower() in {"1", "true", "yes", "on"}


def create_server(config: Config) -> MCPServer:
    root = config.root.resolve()
    if not root.is_dir():
        raise SystemExit(f"[ledger-mcp] 台帳フォルダがありません: {root}")

    mcp = MCPServer(
        "ledger-mcp",
        version="0.1.0",
        instructions=(
            "Excel(.xlsx)/CSV の台帳を扱うサーバーです。まず list_ledgers でファイル名を確認し、"
            "describe_ledger で列名を確認してから検索・集計してください。"
            + ("append_row で行を追記できます。" if config.allow_write else "このサーバーは読み取り専用です。")
        ),
    )
    ro = ToolAnnotations(read_only_hint=True, destructive_hint=False, idempotent_hint=True, open_world_hint=False)

    def _open(file: str, sheet: str | None) -> L.Table:
        try:
            return L.load_table(L.resolve_ledger_path(root, file), sheet)
        except L.LedgerError as e:
            raise ToolError(str(e)) from e

    def _run(fn, *a, **kw):
        try:
            return fn(*a, **kw)
        except L.LedgerError as e:
            raise ToolError(str(e)) from e

    @mcp.tool(annotations=ro)
    def list_ledgers() -> dict[str, Any]:
        """台帳フォルダ内の .xlsx / .csv ファイルの一覧を返す。"""
        return {"write_enabled": config.allow_write, "files": L.list_ledgers(root)}

    @mcp.tool(annotations=ro)
    def describe_ledger(file: str, sheet: str | None = None) -> dict[str, Any]:
        """台帳の列名・行数・シート名・先頭3行を返す。file は list_ledgers の file 値。sheet 省略時は先頭シート。"""
        t = _open(file, sheet)
        path = L.resolve_ledger_path(root, file)
        return {
            "file": file,
            "sheets": _run(L.sheet_names, path),
            "sheet": t.sheet,
            "columns": t.headers,
            "row_count": len(t.rows),
            "sample_rows": t.rows[:3],
            "formula_cells_without_cached_value": _run(L.formula_cells_without_cache, path, t.sheet),
        }

    @mcp.tool(annotations=ro)
    def read_rows(file: str, sheet: str | None = None, offset: int = 0, limit: int = 50) -> dict[str, Any]:
        """台帳の行を offset 行目(0始まり・見出し除く)から limit 行返す(最大500)。"""
        t = _open(file, sheet)
        limit = max(1, min(limit, MAX_LIMIT))
        offset = max(0, offset)
        rows = [{"row_number": i + 2, **r} for i, r in enumerate(t.rows)][offset: offset + limit]
        return {"total_rows": len(t.rows), "offset": offset, "rows": rows}

    @mcp.tool(annotations=ro)
    def search_rows(
        file: str, query: str, column: str | None = None, sheet: str | None = None, limit: int = 50
    ) -> dict[str, Any]:
        """query を含む行を探す(部分一致・大文字小文字無視)。column を指定するとその列だけを見る。"""
        t = _open(file, sheet)
        return _run(L.search_rows, t, query, column, max(1, min(limit, MAX_LIMIT)))

    @mcp.tool(annotations=ro)
    def sum_if(
        file: str, sum_column: str, criteria: dict[str, Any] | None = None, sheet: str | None = None
    ) -> dict[str, Any]:
        """ExcelのSUMIFS相当。criteria={列名: 条件} をすべて満たす行の sum_column を合計する。
        条件は完全一致、または '>=10000' '<>キャンセル' のような比較演算子付き文字列。"""
        t = _open(file, sheet)
        return _run(L.sum_if, t, sum_column, criteria)

    @mcp.tool(annotations=ro)
    def monthly_summary(
        file: str,
        date_column: str,
        amount_column: str,
        group_by: str | None = None,
        year: int | None = None,
        sheet: str | None = None,
    ) -> dict[str, Any]:
        """date_column の年月ごとに amount_column を合計する。group_by を指定すると 年月×その列 で分ける。"""
        t = _open(file, sheet)
        return _run(L.monthly_summary, t, date_column, amount_column, group_by, year)

    if config.allow_write:

        @mcp.tool(
            annotations=ToolAnnotations(
                read_only_hint=False, destructive_hint=False, idempotent_hint=False, open_world_hint=False
            )
        )
        def append_row(file: str, values: dict[str, Any], sheet: str | None = None) -> dict[str, Any]:
            """台帳の末尾に1行追記する。values は {列名: 値}。台帳にない列名はエラー。
            日付は 'YYYY-MM-DD' で渡すとExcelの日付セルになる。追記前に <ファイル名>.bak を作る。"""
            path = _run(L.resolve_ledger_path, root, file)
            return _run(L.append_row, path, values, sheet)

    return mcp


def config_from_env_and_args(argv: list[str] | None = None) -> Config:
    p = argparse.ArgumentParser(prog="ledger-mcp", description="Excel/CSV台帳のMCPサーバー(stdio)")
    p.add_argument("--root", default=os.environ.get("LEDGER_MCP_ROOT"), help="台帳フォルダ")
    p.add_argument("--allow-write", action="store_true", default=_truthy(os.environ.get("LEDGER_MCP_ALLOW_WRITE")),
                   help="append_row を有効にする")
    a = p.parse_args(argv)
    if not a.root:
        p.error("--root か 環境変数 LEDGER_MCP_ROOT で台帳フォルダを指定してください")
    return Config(root=Path(a.root), allow_write=a.allow_write)


def main(argv: list[str] | None = None) -> None:
    create_server(config_from_env_and_args(argv)).run("stdio")


if __name__ == "__main__":
    main()
