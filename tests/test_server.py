"""MCPプロトコル越しのテスト。
- in-process: 公式SDKの Client に MCPServer を直接渡す(SDKのテストガイドの方法)
- stdio: 実際にサーバーをサブプロセスで起動し、Claude Code/Desktop と同じ stdio で接続する
"""

import shutil
import sys
from pathlib import Path

import pytest
from mcp import Client, StdioServerParameters

from ledger_mcp.server import Config, create_server

SAMPLES = Path(__file__).resolve().parents[1] / "samples"
READ_TOOLS = {"list_ledgers", "describe_ledger", "read_rows", "search_rows", "sum_if", "monthly_summary"}


@pytest.fixture()
def root(tmp_path):
    for p in SAMPLES.glob("*_サンプル.*"):
        shutil.copy2(p, tmp_path / p.name)
    return tmp_path


async def _tool_names(client):
    return {t.name for t in (await client.list_tools()).tools}


async def test_write_tool_hidden_by_default(root):
    async with Client(create_server(Config(root=root))) as c:
        assert await _tool_names(c) == READ_TOOLS
        r = await c.call_tool("list_ledgers", {})
        assert r.structured_content["write_enabled"] is False


async def test_write_tool_enabled(root):
    async with Client(create_server(Config(root=root, allow_write=True))) as c:
        assert await _tool_names(c) == READ_TOOLS | {"append_row"}
        tools = {t.name: t for t in (await c.list_tools()).tools}
        assert tools["sum_if"].annotations.read_only_hint is True
        assert tools["append_row"].annotations.read_only_hint is False
        r = await c.call_tool("append_row", {"file": "経費台帳_サンプル.csv",
                                             "values": {"日付": "2026/12/31", "勘定科目": "通信費", "金額": "100"}})
        assert not r.is_error
        assert r.structured_content["appended_row_number"] == 62


async def test_sum_if_and_monthly_via_mcp(root):
    async with Client(create_server(Config(root=root))) as c:
        d = (await c.call_tool("describe_ledger", {"file": "売上台帳_サンプル.xlsx"})).structured_content
        assert d["columns"] == ["日付", "取引先", "品目", "数量", "単価", "金額", "状態"]
        assert d["sheets"] == ["売上", "取引先"]
        s = (await c.call_tool("sum_if", {"file": "売上台帳_サンプル.xlsx", "sum_column": "金額",
                                          "criteria": {"状態": "入金済"}})).structured_content
        m = (await c.call_tool("monthly_summary", {"file": "売上台帳_サンプル.xlsx", "date_column": "日付",
                                                   "amount_column": "金額", "group_by": "状態"})).structured_content
        paid = sum(x["total"] for x in m["months"] if x["状態"] == "入金済")
        assert s["sum"] == paid > 0


async def test_errors_are_tool_errors(root):
    async with Client(create_server(Config(root=root))) as c:
        r = await c.call_tool("read_rows", {"file": "../secret.csv"})
        assert r.is_error
        assert "台帳フォルダの外" in r.content[0].text
        r = await c.call_tool("sum_if", {"file": "売上台帳_サンプル.xlsx", "sum_column": "ない列"})
        assert r.is_error and "列がありません" in r.content[0].text


async def test_stdio_subprocess(root):
    params = StdioServerParameters(command=sys.executable, args=["-m", "ledger_mcp", "--root", str(root)])
    async with Client(params) as c:
        assert await _tool_names(c) == READ_TOOLS
        r = await c.call_tool("search_rows", {"file": "経費台帳_サンプル.csv", "query": "通信費", "column": "勘定科目"})
        assert r.structured_content["total_matches"] == 12
