"""架空のサンプル台帳を作る(実在の取引・人物・会社とは無関係)。

  python samples/make_samples.py   → samples/ に 売上台帳_サンプル.xlsx と 経費台帳_サンプル.csv を作り直す
"""
import csv
import random
from datetime import date
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

HERE = Path(__file__).parent
random.seed(20261222)

CUSTOMERS = ["サンプル商事", "テスト工房", "架空デザイン", "例示ストア", "ダミー食堂"]
ITEMS = [("Webサイト保守", 30000), ("ロゴ制作", 55000), ("チラシデザイン", 22000),
         ("撮影代行", 40000), ("AI導入サポート", 88000)]


def make_sales():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上"
    ws.append(["日付", "取引先", "品目", "数量", "単価", "金額", "状態"])
    for c in ws[1]:
        c.font = Font(bold=True)
    r = 2
    for month in range(1, 13):
        for _ in range(3):
            d = date(2026, month, random.randint(1, 28))
            item, price = random.choice(ITEMS)
            qty = random.randint(1, 3)
            status = random.choice(["入金済", "入金済", "入金済", "請求中", "キャンセル"])
            # 金額は値で入れる(openpyxlは数式を計算しないため、数式だと Excel で開くまで値が空になる)
            ws.append([d, random.choice(CUSTOMERS), item, qty, price, qty * price, status])
            ws.cell(row=r, column=1).number_format = "yyyy/mm/dd"
            r += 1
    ws2 = wb.create_sheet("取引先")
    ws2.append(["取引先", "担当", "締め日"])
    for i, c in enumerate(CUSTOMERS):
        ws2.append([c, f"担当{i + 1}", "月末"])
    wb.save(HERE / "売上台帳_サンプル.xlsx")


def make_expenses():
    rows = [["日付", "勘定科目", "支払先", "金額", "メモ"]]
    cats = [("通信費", "架空モバイル", 4980), ("消耗品費", "例示文具店", 1200),
            ("旅費交通費", "サンプル交通", 860), ("支払手数料", "テスト決済", 330),
            ("ソフトウェア", "ダミーSaaS", 3300)]
    for month in range(1, 13):
        for cat, payee, base in cats:
            rows.append([f"2026/{month}/{random.randint(1, 28)}", cat, payee,
                         f"{base + random.randint(0, 5) * 100:,}", ""])
    with open(HERE / "経費台帳_サンプル.csv", "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f, lineterminator="\r\n").writerows(rows)


if __name__ == "__main__":
    make_sales()
    make_expenses()
    print("作成:", *(p.name for p in HERE.glob("*_サンプル.*")))
