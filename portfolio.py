"""Отчёт по портфелю рублёвых облигаций."""

import argparse
import csv
import math
import re
from pathlib import Path

from calculations import common_quote_date
from market import _KEY_RATE_CACHE, fetch_bond, fetch_fund, fetch_key_rate, load_comparison
from report import build_workbook
from settings import AVG_DEPOSIT_RATE, FUND_CODES, TAX_RATE


def position_input(isin, value):
    """Проверяет количество и необязательную среднюю цену без НКД."""
    if isinstance(value, (tuple, list)):
        if len(value) != 2:
            raise ValueError(f"{isin}: нужны два поля (количество, цена). Для дробей используйте точку.")
        qty, entry = value
    else:
        qty, entry = value, None
    if type(qty) is not int or qty < 0:
        raise ValueError(f"{isin}: количество должно быть целым и неотрицательным.")
    if entry is None or (isinstance(entry, str) and not entry.strip()):
        return qty, None
    if isinstance(entry, str):
        entry = entry.strip().removesuffix("%").strip().replace(",", ".")
    try:
        if isinstance(entry, bool):
            raise ValueError
        price = float(entry)
        if not math.isfinite(price) or price <= 0:
            raise ValueError
    except (ValueError, TypeError, OverflowError):
        raise ValueError(f"{isin}: укажите цену открытия в процентах, например 99.70, или None.") from None
    return qty, price


def load_positions(path):
    """Читает файл целиком до первого обращения к бирже."""
    positions = {}
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream, delimiter=";")
        if reader.fieldnames != ["isin", "quantity", "entry_pct"]:
            raise ValueError("Нужен заголовок isin;quantity;entry_pct")
        for row in reader:
            isin = row["isin"].strip().upper()
            if isin not in FUND_CODES and not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{9}[0-9]", isin):
                raise ValueError(f"Строка {reader.line_num}: проверьте ISIN")
            if isin in positions:
                raise ValueError(f"Повторный ISIN {isin}. Объедините позиции.")
            if None in row or row["entry_pct"] is None:
                raise ValueError(f"Строка {reader.line_num}: нужны три поля")
            try:
                quantity = int(row["quantity"])
            except ValueError:
                raise ValueError(f"{isin}: количество должно быть целым") from None
            if quantity < 1:
                raise ValueError(f"{isin}: количество должно быть положительным")
            positions[isin] = position_input(isin, (quantity, row["entry_pct"]))
    if not positions:
        raise ValueError("В файле нет позиций")
    return positions


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("positions", type=Path, help="CSV с позициями")
    parser.add_argument("-o", "--output", type=Path, default=Path("portfolio.xlsx"))
    args = parser.parse_args()
    if args.output.suffix != ".xlsx":
        parser.error("Укажите выходной файл .xlsx")
    try:
        positions = load_positions(args.positions)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))

    bonds = []
    funds = []
    for isin, (quantity, entry) in positions.items():
        if isin in FUND_CODES:
            funds.append(fetch_fund(isin, quantity, entry))
            continue
        bond = fetch_bond(isin.strip())
        bond["quantity"] = quantity
        bond["entry_pct"] = entry
        print(f"  {isin}: {bond['name']} | {quantity} шт | цена={bond['price']} | "
              f"YTM={bond['ytm']} | рейтинг={bond['rating']} | риск={bond['risk']}")
        bonds.append(bond)

    if not bonds:
        parser.error("Нужна хотя бы одна облигация")
    _KEY_RATE_CACHE.clear()
    key_rate = fetch_key_rate()
    if key_rate is None and any(b.get("benchmark") == "RREFKEYR" for b in bonds):
        raise ValueError("Книга не обновлена. ЦБ не вернул ставку для флоатеров.")
    quote_date = common_quote_date(bonds)
    ofz_curve = load_comparison(bonds, quote_date)
    print(f"Дата котировок: {quote_date} | Ключевая ставка: {key_rate}% | ОФЗ-ПД: {len(ofz_curve)} точек")

    saved = build_workbook(bonds, str(args.output), key_rate, AVG_DEPOSIT_RATE, TAX_RATE, ofz_curve, funds)
    print(f"\nГотово: {saved} ({len(bonds)} выпусков)")


if __name__ == "__main__":
    main()
