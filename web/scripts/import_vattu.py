"""Sinh SQL chuyển sheet 'Vật tư' cũ sang expenses(category='supply').

Chạy: python scripts/import_vattu.py > scripts/vattu.sql
Rồi:  npx wrangler d1 execute vuonuom --local --file=scripts/vattu.sql
"""
import datetime
import pathlib
import sys

import openpyxl

SRC = pathlib.Path(__file__).resolve().parents[2] / "Phieu-giao-hang-v22.xlsm"


def q(v):
    return "NULL" if v is None else "'" + str(v).replace("'", "''") + "'"


def main():
    ws = openpyxl.load_workbook(SRC, read_only=True, data_only=True)["Vật tư"]
    out = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        _, date, item, price, unit, qty, total, paid, _, note = (list(row) + [None] * 10)[:10]
        if not item:
            continue
        if isinstance(date, datetime.datetime):
            date = date.date().isoformat()
        total = int(total or round((qty or 0) * (price or 0)))
        if total <= 0:
            continue
        out.append(
            "INSERT INTO expenses (category, date, item, qty, unit, price, total, note) VALUES "
            f"('supply', {q(date or '2026-01-01')}, {q(item)}, {q(qty)}, {q(unit or '')}, "
            f"{q(int(price) if price else None)}, {total}, {q(note or '')});"
        )
        if paid:
            out.append(
                "INSERT INTO expense_payments (expense_id, date, amount, note) VALUES "
                f"((SELECT max(id) FROM expenses), {q(date or '2026-01-01')}, {int(paid)}, 'Chuyển từ Excel');"
            )
    sys.stdout.reconfigure(encoding="utf-8")
    print("\n".join(out))


if __name__ == "__main__":
    main()
