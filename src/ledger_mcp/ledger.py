"""台帳(.xlsx / .csv)の読み書きロジック。MCPに依存しない純粋な処理だけを置く。

将来 Cloudflare Workers 等へ移すときは、このモジュールの「表の行を dict で扱う」部分を
そのまま移植し、ファイルI/O部分(_load_table / append_row)だけを差し替える想定。
"""

from __future__ import annotations

import csv
import io
import os
import re
import shutil
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

SUPPORTED_EXTS = {".xlsx", ".csv"}
CSV_ENCODINGS = ("utf-8-sig", "cp932")


class LedgerError(Exception):
    """利用者に見せてよいエラー(パス不正・列名なし等)。"""


@dataclass
class Table:
    headers: list[str]
    rows: list[dict[str, Any]]
    sheet: str | None = None
    encoding: str | None = None  # CSVのみ


# ---------------------------------------------------------------- パス

def resolve_ledger_path(root: Path, name: str) -> Path:
    """root 配下の台帳ファイルだけを許可する(ディレクトリトラバーサル防止)。"""
    root = root.resolve()
    p = (root / name).resolve()
    if p != root and root not in p.parents:
        raise LedgerError(f"台帳フォルダの外は開けません: {name}")
    if p.suffix.lower() not in SUPPORTED_EXTS:
        raise LedgerError(f"対応していない拡張子です(.xlsx/.csv のみ): {name}")
    if not p.is_file():
        raise LedgerError(f"ファイルがありません: {name}")
    return p


def list_ledgers(root: Path) -> list[dict[str, Any]]:
    root = root.resolve()
    out = []
    for p in sorted(root.rglob("*")):
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTS and not p.name.startswith("~$"):
            out.append({"file": p.relative_to(root).as_posix(), "size_bytes": p.stat().st_size})
    return out


# ---------------------------------------------------------------- 読み込み

def _cell_to_json(v: Any) -> Any:
    if isinstance(v, datetime):
        return v.date().isoformat() if v.time() == datetime.min.time() else v.isoformat(sep=" ")
    if isinstance(v, date):
        return v.isoformat()
    return v


def _read_csv_text(path: Path) -> tuple[str, str]:
    raw = path.read_bytes()
    for enc in CSV_ENCODINGS:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise LedgerError(f"CSVの文字コードを判別できません(UTF-8/Shift_JISのみ対応): {path.name}")


def _normalize_headers(raw: list[Any]) -> list[str]:
    headers: list[str] = []
    for i, h in enumerate(raw):
        name = str(h).strip() if h not in (None, "") else f"列{i + 1}"
        base, n = name, 2
        while name in headers:
            name = f"{base}_{n}"
            n += 1
        headers.append(name)
    return headers


def load_table(path: Path, sheet: str | None = None) -> Table:
    if path.suffix.lower() == ".csv":
        text, enc = _read_csv_text(path)
        reader = csv.reader(io.StringIO(text))
        all_rows = [r for r in reader]
        if not all_rows:
            return Table([], [], None, enc)
        headers = _normalize_headers(all_rows[0])
        rows = []
        for r in all_rows[1:]:
            if not any(c.strip() for c in r):
                continue
            rows.append({h: (r[i] if i < len(r) else "") for i, h in enumerate(headers)})
        return Table(headers, rows, None, enc)

    import openpyxl

    # data_only=True: 数式セルは「最後にExcelで保存されたときの計算結果」を読む
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet is None:
            ws = wb.worksheets[0]
        elif sheet in wb.sheetnames:
            ws = wb[sheet]
        else:
            raise LedgerError(f"シートがありません: {sheet}(あるシート: {', '.join(wb.sheetnames)})")
        it = ws.iter_rows(values_only=True)
        first = next(it, None)
        if first is None:
            return Table([], [], ws.title)
        headers = _normalize_headers(list(first))
        rows = []
        for r in it:
            if r is None or all(c in (None, "") for c in r):
                continue
            rows.append({h: _cell_to_json(r[i] if i < len(r) else None) for i, h in enumerate(headers)})
        return Table(headers, rows, ws.title)
    finally:
        wb.close()


def sheet_names(path: Path) -> list[str]:
    if path.suffix.lower() == ".csv":
        return []
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def formula_cells_without_cache(path: Path, sheet: str | None = None) -> int:
    """数式なのに計算結果が保存されていないセルの数(openpyxl等で保存しExcelで開いていない状態)。
    このセルは読み取り・集計で空として扱われる。"""
    if path.suffix.lower() == ".csv":
        return 0
    import openpyxl

    wf = openpyxl.load_workbook(path, read_only=True, data_only=False)
    wv = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        name = sheet or wf.sheetnames[0]
        if name not in wf.sheetnames:
            return 0
        n = 0
        for rf, rv in zip(wf[name].iter_rows(values_only=True), wv[name].iter_rows(values_only=True)):
            for f, v in zip(rf, rv):
                if isinstance(f, str) and f.startswith("=") and v is None:
                    n += 1
        return n
    finally:
        wf.close()
        wv.close()


# ---------------------------------------------------------------- 値の解釈

_NUM_STRIP = re.compile(r"[,\s¥￥$円]")


def to_number(v: Any) -> float | None:
    """'1,234' '¥1,234' '△500'(マイナス) などを数値にする。数値でなければ None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = _NUM_STRIP.sub("", str(v))
    neg = False
    if s.startswith(("△", "▲")):
        neg, s = True, s[1:]
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


_DATE_RE = re.compile(r"^(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2}))?")


def to_month(v: Any) -> str | None:
    """日付らしい値を 'YYYY-MM' にする。"""
    if isinstance(v, (datetime, date)):
        return f"{v.year:04d}-{v.month:02d}"
    if v is None:
        return None
    m = _DATE_RE.match(str(v).strip())
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    if not 1 <= mo <= 12:
        return None
    return f"{y:04d}-{mo:02d}"


def _require_columns(table: Table, cols: list[str]) -> None:
    missing = [c for c in cols if c not in table.headers]
    if missing:
        raise LedgerError(f"列がありません: {', '.join(missing)}(ある列: {', '.join(table.headers)})")


def _matches(cell: Any, expected: Any) -> bool:
    """SUMIF の条件判定。数値は数値として、文字列は前後空白を無視して完全一致。
    '>=1000' '<>キャンセル' のような比較演算子付き文字列も受け付ける。"""
    if isinstance(expected, str):
        m = re.match(r"^(>=|<=|<>|>|<|=)(.*)$", expected.strip())
        if m:
            op, rhs = m.group(1), m.group(2).strip()
            a, b = to_number(cell), to_number(rhs)
            if a is not None and b is not None:
                return {
                    ">=": a >= b, "<=": a <= b, ">": a > b, "<": a < b, "=": a == b, "<>": a != b,
                }[op]
            left = "" if cell is None else str(cell).strip()
            if op == "=":
                return left == rhs
            if op == "<>":
                return left != rhs
            return False
    a, b = to_number(cell), to_number(expected)
    if a is not None and b is not None:
        return a == b
    left = "" if cell is None else str(_cell_to_json(cell)).strip()
    return left == str(expected).strip()


# ---------------------------------------------------------------- 操作

def search_rows(table: Table, query: str, column: str | None = None, limit: int = 50) -> dict[str, Any]:
    if column:
        _require_columns(table, [column])
    q = query.strip().lower()
    hits = []
    for idx, row in enumerate(table.rows):
        cells = [row.get(column)] if column else list(row.values())
        if any(q in str(c).lower() for c in cells if c is not None):
            hits.append({"row_number": idx + 2, **row})  # 見出し行=1行目なのでデータは2行目から
    return {"total_matches": len(hits), "returned": min(len(hits), limit), "rows": hits[:limit]}


def sum_if(table: Table, sum_column: str, criteria: dict[str, Any] | None = None) -> dict[str, Any]:
    criteria = criteria or {}
    _require_columns(table, [sum_column, *criteria.keys()])
    total, matched, skipped = 0.0, 0, 0
    for row in table.rows:
        if all(_matches(row.get(c), v) for c, v in criteria.items()):
            n = to_number(row.get(sum_column))
            if n is None:
                if row.get(sum_column) not in (None, ""):
                    skipped += 1
                continue
            total += n
            matched += 1
    return {"sum": _tidy(total), "matched_rows": matched, "non_numeric_skipped": skipped}


def monthly_summary(
    table: Table,
    date_column: str,
    amount_column: str,
    group_by: str | None = None,
    year: int | None = None,
) -> dict[str, Any]:
    cols = [date_column, amount_column] + ([group_by] if group_by else [])
    _require_columns(table, cols)
    buckets: dict[tuple[str, str | None], dict[str, float]] = {}
    unparsed = 0
    for row in table.rows:
        month = to_month(row.get(date_column))
        amount = to_number(row.get(amount_column))
        if month is None or amount is None:
            unparsed += 1
            continue
        if year is not None and not month.startswith(f"{year:04d}-"):
            continue
        key = (month, str(row.get(group_by)) if group_by else None)
        b = buckets.setdefault(key, {"total": 0.0, "count": 0})
        b["total"] += amount
        b["count"] += 1
    result = []
    for (month, group), b in sorted(buckets.items(), key=lambda kv: (kv[0][0], kv[0][1] or "")):
        item: dict[str, Any] = {"month": month}
        if group_by:
            item[group_by] = group
        item["total"] = _tidy(b["total"])
        item["count"] = int(b["count"])
        result.append(item)
    return {"months": result, "grand_total": _tidy(sum(b["total"] for b in buckets.values())),
            "rows_skipped_unparsed": unparsed}


def _tidy(x: float) -> float | int:
    return int(x) if float(x).is_integer() else round(x, 6)


def append_row(path: Path, values: dict[str, Any], sheet: str | None = None, backup: bool = True) -> dict[str, Any]:
    """見出しと同じ列名の dict を1行追記する。知らない列名があればエラー(列ずれ防止)。"""
    table = load_table(path, sheet)
    if not table.headers:
        raise LedgerError("見出し行がない台帳には追記できません")
    unknown = [k for k in values if k not in table.headers]
    if unknown:
        raise LedgerError(f"台帳にない列名です: {', '.join(unknown)}(ある列: {', '.join(table.headers)})")
    if not values:
        raise LedgerError("追記する値が空です")

    backup_path = None
    if backup:
        backup_path = path.with_name(path.name + ".bak")
        shutil.copy2(path, backup_path)

    if path.suffix.lower() == ".csv":
        enc = table.encoding or "utf-8-sig"
        write_enc = "utf-8" if enc == "utf-8-sig" else enc  # BOMは先頭にだけ必要
        raw = path.read_bytes()
        needs_newline = len(raw) > 0 and not raw.endswith(b"\n")
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\r\n").writerow(
            ["" if values.get(h) is None else values.get(h) for h in table.headers]
        )
        with open(path, "a", encoding=write_enc, newline="") as f:
            if needs_newline:
                f.write("\r\n")
            f.write(buf.getvalue())
        new_row_number = len(table.rows) + 2
    else:
        import openpyxl

        wb = openpyxl.load_workbook(path)  # 数式を残すため data_only=False
        ws = wb[table.sheet] if table.sheet else wb.worksheets[0]
        header_cells = [c.value for c in ws[1]]
        norm = _normalize_headers(header_cells)
        # 最後に値が入っている行の次へ書く(書式だけの空行は無視)
        last = 1
        for r in range(ws.max_row, 1, -1):
            if any(ws.cell(row=r, column=c).value not in (None, "") for c in range(1, len(norm) + 1)):
                last = r
                break
        target = last + 1
        for ci, h in enumerate(norm, start=1):
            if h in values:
                v = values[h]
                # 'YYYY-MM-DD' はExcelの日付セルとして書く(月別集計・Excelの並べ替えが効くように)
                if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
                    v = datetime.strptime(v.strip(), "%Y-%m-%d")
                ws.cell(row=target, column=ci, value=v)
        tmp = path.with_name(path.name + ".tmp")
        wb.save(tmp)
        wb.close()
        os.replace(tmp, path)
        new_row_number = target
    result: dict[str, Any] = {"appended_row_number": new_row_number,
                              "backup": backup_path.name if backup_path else None}
    if path.suffix.lower() == ".xlsx":
        stale = formula_cells_without_cache(path, table.sheet)
        if stale:
            result["warning"] = (
                f"数式セル {stale} 個の計算結果が空になりました。Excelで一度開いて保存するまで、"
                "それらのセルは読み取り・集計で空として扱われます。"
            )
    return result
