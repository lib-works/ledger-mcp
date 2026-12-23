"""ledger.py(MCPを通さない処理)のテスト。期待値は openpyxl/csv で別途計算して突き合わせる。"""

import csv
import shutil
from pathlib import Path

import openpyxl
import pytest

from ledger_mcp import ledger as L

SAMPLES = Path(__file__).resolve().parents[1] / "samples"


@pytest.fixture()
def root(tmp_path):
    for p in SAMPLES.glob("*_サンプル.*"):
        shutil.copy2(p, tmp_path / p.name)
    return tmp_path


def _raw_sales():
    wb = openpyxl.load_workbook(SAMPLES / "売上台帳_サンプル.xlsx", data_only=True)
    ws = wb["売上"]
    rows = list(ws.iter_rows(values_only=True))
    return rows[0], rows[1:]


def test_list_ledgers(root):
    files = {f["file"] for f in L.list_ledgers(root)}
    assert files == {"売上台帳_サンプル.xlsx", "経費台帳_サンプル.csv"}


def test_path_traversal_rejected(root, tmp_path_factory):
    outside = tmp_path_factory.mktemp("outside") / "x.csv"
    outside.write_text("a\n1\n", encoding="utf-8")
    with pytest.raises(L.LedgerError):
        L.resolve_ledger_path(root, f"../{outside.parent.name}/x.csv")
    with pytest.raises(L.LedgerError):
        L.resolve_ledger_path(root, str(outside))  # 絶対パス
    with pytest.raises(L.LedgerError):
        L.resolve_ledger_path(root, "売上台帳_サンプル.txt")


def test_load_xlsx(root):
    t = L.load_table(root / "売上台帳_サンプル.xlsx")
    head, data = _raw_sales()
    assert t.headers == list(head)
    assert len(t.rows) == len(data) == 36
    assert t.rows[0]["日付"].count("-") == 2  # ISO日付文字列になっている


def test_other_sheet_and_missing_sheet(root):
    t = L.load_table(root / "売上台帳_サンプル.xlsx", "取引先")
    assert t.headers == ["取引先", "担当", "締め日"]
    with pytest.raises(L.LedgerError):
        L.load_table(root / "売上台帳_サンプル.xlsx", "ない")


def test_sum_if_matches_manual(root):
    t = L.load_table(root / "売上台帳_サンプル.xlsx")
    head, data = _raw_sales()
    i_amt, i_st = head.index("金額"), head.index("状態")
    expected = sum(r[i_amt] for r in data if r[i_st] == "入金済")
    assert L.sum_if(t, "金額", {"状態": "入金済"})["sum"] == expected
    expected_not_cancel = sum(r[i_amt] for r in data if r[i_st] != "キャンセル")
    assert L.sum_if(t, "金額", {"状態": "<>キャンセル"})["sum"] == expected_not_cancel
    expected_big = sum(r[i_amt] for r in data if r[i_amt] >= 100000)
    assert L.sum_if(t, "金額", {"金額": ">=100000"})["sum"] == expected_big
    assert L.sum_if(t, "金額")["sum"] == sum(r[i_amt] for r in data)


def test_sum_if_unknown_column(root):
    t = L.load_table(root / "売上台帳_サンプル.xlsx")
    with pytest.raises(L.LedgerError, match="列がありません"):
        L.sum_if(t, "売上", {"状態": "入金済"})


def test_csv_with_comma_amounts_and_monthly(root):
    t = L.load_table(root / "経費台帳_サンプル.csv")
    assert t.encoding == "utf-8-sig"
    with open(SAMPLES / "経費台帳_サンプル.csv", encoding="utf-8-sig") as f:
        raw = list(csv.DictReader(f))
    jan = sum(int(r["金額"].replace(",", "")) for r in raw if r["日付"].startswith("2026/1/"))
    s = L.monthly_summary(t, "日付", "金額")
    months = {m["month"]: m["total"] for m in s["months"]}
    assert len(months) == 12
    assert months["2026-01"] == jan
    assert s["grand_total"] == sum(int(r["金額"].replace(",", "")) for r in raw)


def test_monthly_group_by(root):
    t = L.load_table(root / "経費台帳_サンプル.csv")
    s = L.monthly_summary(t, "日付", "金額", group_by="勘定科目", year=2026)
    assert len(s["months"]) == 12 * 5
    assert {m["勘定科目"] for m in s["months"]} == {"通信費", "消耗品費", "旅費交通費", "支払手数料", "ソフトウェア"}
    assert L.monthly_summary(t, "日付", "金額", year=2025)["months"] == []


def test_search(root):
    t = L.load_table(root / "売上台帳_サンプル.xlsx")
    r = L.search_rows(t, "ロゴ", column="品目")
    assert r["total_matches"] == sum(1 for x in t.rows if x["品目"] == "ロゴ制作")
    assert all(x["品目"] == "ロゴ制作" for x in r["rows"])
    assert r["rows"][0]["row_number"] >= 2


@pytest.mark.parametrize("v,exp", [("1,234", 1234), ("¥5,000", 5000), ("△300", -300), ("(20)", -20),
                                   ("12円", 12), ("abc", None), (None, None), (7, 7)])
def test_to_number(v, exp):
    assert L.to_number(v) == exp


def test_cp932_csv(tmp_path):
    p = tmp_path / "sjis.csv"
    p.write_bytes("日付,金額\r\n2026/03/01,1000\r\n2026/03/05,\"2,000\"\r\n".encode("cp932"))
    t = L.load_table(p)
    assert t.encoding == "cp932"
    assert L.monthly_summary(t, "日付", "金額")["months"] == [{"month": "2026-03", "total": 3000, "count": 2}]
    L.append_row(p, {"日付": "2026/04/01", "金額": 500})
    t2 = L.load_table(p)
    assert t2.encoding == "cp932" and len(t2.rows) == 3 and t2.rows[-1]["金額"] == "500"


def test_append_csv(root):
    p = root / "経費台帳_サンプル.csv"
    before = len(L.load_table(p).rows)
    res = L.append_row(p, {"日付": "2026/12/31", "勘定科目": "通信費", "支払先": "テスト", "金額": 1000})
    assert res["appended_row_number"] == before + 2
    assert (root / "経費台帳_サンプル.csv.bak").exists()
    rows = L.load_table(p).rows
    assert len(rows) == before + 1 and rows[-1]["支払先"] == "テスト" and rows[-1]["メモ"] == ""
    # BOM が途中に入っていない
    assert p.read_bytes().count(b"\xef\xbb\xbf") == 1


def test_append_xlsx_keeps_other_sheets(root):
    p = root / "売上台帳_サンプル.xlsx"
    res = L.append_row(p, {"日付": "2026-12-31", "取引先": "テスト工房", "金額": 12345, "状態": "請求中"})
    assert res["appended_row_number"] == 38
    t = L.load_table(p)
    assert t.rows[-1]["日付"] == "2026-12-31" and t.rows[-1]["金額"] == 12345
    assert L.sheet_names(p) == ["売上", "取引先"]
    assert L.monthly_summary(t, "日付", "金額")["months"][-1]["month"] == "2026-12"


def test_append_rejects_unknown_column(root):
    with pytest.raises(L.LedgerError, match="台帳にない列名"):
        L.append_row(root / "売上台帳_サンプル.xlsx", {"存在しない列": 1})


def test_formula_cache_warning(tmp_path):
    p = tmp_path / "f.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["a", "b", "c"])
    ws.append([1, 2, "=A2+B2"])
    wb.save(p)
    assert L.formula_cells_without_cache(p) == 1
    res = L.append_row(p, {"a": 3, "b": 4})
    assert "warning" in res
