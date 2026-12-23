"""ledger-mcp を実際の MCP クライアント(公式 Python SDK)から stdio で起動し、
ツール一覧の取得と「全ツール」の呼び出しが通るかを判定する確認スクリプト。

  .venv\\Scripts\\python scripts\\verify_stdio.py

確認内容:
  1. 読み取り専用モード(--allow-write なし)で起動 → append_row がツール一覧に出ないこと
  2. 書き込み許可モード(--allow-write)で起動 → 7ツールすべてを呼び、結果を検証
  3. 異常系(台帳フォルダ外のパス・存在しない列名)がエラーとして返ること
サンプル台帳は一時フォルダにコピーして使う(samples/ 自体は書き換えない)。
1件でも失敗すると終了コード 1。
"""
from __future__ import annotations

import asyncio
import shutil
import sys
import tempfile
from pathlib import Path

from mcp import Client, StdioServerParameters

HERE = Path(__file__).resolve().parents[1]
SALES = "売上台帳_サンプル.xlsx"
EXPENSE = "経費台帳_サンプル.csv"
READ_TOOLS = {"list_ledgers", "describe_ledger", "read_rows", "search_rows", "sum_if", "monthly_summary"}

results: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, info: str = "") -> None:
    results.append((name, ok, info))
    print(f"[{'OK' if ok else 'NG'}] {name}" + (f"  … {info}" if info else ""))


async def call(c: Client, name: str, args: dict):
    r = await c.call_tool(name, args)
    return r, (r.structured_content or {})


async def main() -> int:
    with tempfile.TemporaryDirectory() as d:
        for p in (HERE / "samples").glob("*_サンプル.*"):
            shutil.copy2(p, d)

        # 1. 読み取り専用
        params = StdioServerParameters(command=sys.executable, args=["-m", "ledger_mcp", "--root", d])
        async with Client(params) as c:
            names = {t.name for t in (await c.list_tools()).tools}
            check("読み取り専用: ツール一覧に読み取り6ツールがある", READ_TOOLS <= names, str(sorted(names)))
            check("読み取り専用: append_row が見えない", "append_row" not in names)

        # 2. 書き込み許可
        params = StdioServerParameters(command=sys.executable, args=["-m", "ledger_mcp", "--root", d, "--allow-write"])
        async with Client(params) as c:
            names = {t.name for t in (await c.list_tools()).tools}
            check("書き込み許可: 7ツールすべてが見える", names == READ_TOOLS | {"append_row"}, str(sorted(names)))

            r, s = await call(c, "list_ledgers", {})
            files = {f["file"] for f in s.get("files", [])}
            check("list_ledgers", not r.is_error and {SALES, EXPENSE} <= files and s.get("write_enabled") is True,
                  str(sorted(files)))

            r, s = await call(c, "describe_ledger", {"file": SALES})
            check("describe_ledger", not r.is_error and "金額" in s.get("columns", []) and s.get("row_count", 0) > 0,
                  f"columns={s.get('columns')} rows={s.get('row_count')}")

            r, s = await call(c, "read_rows", {"file": EXPENSE, "offset": 0, "limit": 3})
            check("read_rows", not r.is_error and len(s.get("rows", [])) == 3 and s["rows"][0].get("row_number") == 2,
                  f"total_rows={s.get('total_rows')}")

            r, s = await call(c, "search_rows", {"file": EXPENSE, "query": "通信費", "column": "勘定科目"})
            hits = s.get("rows") or s.get("matches") or []
            check("search_rows", not r.is_error and len(hits) > 0, f"hits={len(hits)}")

            r, s = await call(c, "sum_if", {"file": SALES, "sum_column": "金額", "criteria": {"状態": "入金済"}})
            check("sum_if", not r.is_error and s.get("sum", 0) > 0, f"sum={s.get('sum')} rows={s.get('matched_rows')}")

            r, s = await call(c, "monthly_summary", {"file": EXPENSE, "date_column": "日付", "amount_column": "金額",
                                                     "group_by": "勘定科目", "year": 2026})
            check("monthly_summary(group_by)", not r.is_error and len(s.get("months", s.get("groups", []))) > 0)

            before = (await call(c, "read_rows", {"file": EXPENSE, "limit": 1}))[1]["total_rows"]
            r, s = await call(c, "append_row", {"file": EXPENSE, "values": {"日付": "2026/12/31", "勘定科目": "通信費",
                                                                           "支払先": "テスト", "金額": 500}})
            after = (await call(c, "read_rows", {"file": EXPENSE, "limit": 1}))[1]["total_rows"]
            check("append_row(CSV)", not r.is_error and after == before + 1 and (Path(d) / f"{EXPENSE}.bak").exists(),
                  f"{before}→{after}行")

            r, s = await call(c, "append_row", {"file": SALES, "values": {"日付": "2026-12-31", "取引先": "テスト",
                                                                         "品目": "確認", "数量": 1, "単価": 1, "金額": 1,
                                                                         "状態": "請求済"}})
            check("append_row(xlsx)", not r.is_error, str(s)[:120])

            # 3. 異常系
            r, _ = await call(c, "describe_ledger", {"file": "../outside.csv"})
            check("異常系: フォルダ外は開かない", r.is_error, r.content[0].text[:80] if r.content else "")
            r, _ = await call(c, "append_row", {"file": EXPENSE, "values": {"存在しない列": 1}})
            check("異常系: 知らない列名で追記はエラー", r.is_error, r.content[0].text[:80] if r.content else "")

    ng = [n for n, ok, _ in results if not ok]
    print(f"\n結果: {len(results) - len(ng)}/{len(results)} 通過" + (f"  失敗: {ng}" if ng else ""))
    return 1 if ng else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(asyncio.run(main()))
