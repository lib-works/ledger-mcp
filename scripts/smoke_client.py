"""ledger-mcp を(.venv の python.exe -m ledger_mcp で)、Claude Code/Desktop と同じ
stdio 方式で起動して、公式SDKのクライアントからツールを呼んでみる動作確認スクリプト。

  .venv\\Scripts\\python scripts\\smoke_client.py
サンプル台帳は一時フォルダにコピーして使う(samples/ 自体は書き換えない)。
"""
import asyncio
import json
import shutil
import sys
import tempfile
from pathlib import Path

from mcp import Client, StdioServerParameters

HERE = Path(__file__).resolve().parents[1]


async def main() -> None:
    with tempfile.TemporaryDirectory() as d:
        for p in (HERE / "samples").glob("*_サンプル.*"):
            shutil.copy2(p, d)
        params = StdioServerParameters(command=sys.executable, args=["-m", "ledger_mcp", "--root", d, "--allow-write"])
        async with Client(params) as c:
            tools = [t.name for t in (await c.list_tools()).tools]
            print("tools:", tools)
            calls = [
                ("list_ledgers", {}),
                ("sum_if", {"file": "売上台帳_サンプル.xlsx", "sum_column": "金額", "criteria": {"状態": "入金済"}}),
                ("monthly_summary", {"file": "経費台帳_サンプル.csv", "date_column": "日付",
                                     "amount_column": "金額", "year": 2026}),
                ("append_row", {"file": "経費台帳_サンプル.csv",
                                "values": {"日付": "2026/12/31", "勘定科目": "通信費", "支払先": "テスト", "金額": 500}}),
            ]
            for name, args in calls:
                r = await c.call_tool(name, args)
                text = json.dumps(r.structured_content, ensure_ascii=False)
                print(f"\n# {name} (is_error={r.is_error})\n{text[:600]}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    asyncio.run(main())
