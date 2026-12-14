"""Проверки на синтетических данных, без запросов к бирже."""

import unittest
from datetime import date, timedelta

from io import StringIO
from unittest.mock import Mock

from openpyxl import Workbook

from portfolio import load_positions, position_input
from report import add_coupon_flow_sheet
from calculations import (
    _face_at,
    _xirr,
    common_quote_date,
    interp_ofz_yield,
    redemption_schedule,
)


class CashFlowTests(unittest.TestCase):
    def test_xirr_in_percent_with_intermediate_coupon(self):
        start = date(2025, 1, 1)
        flows = {
            start + timedelta(days=730): 1100,
            start: -1000,
            start + timedelta(days=365): 100,
        }
        self.assertEqual(_xirr(flows), 10.0)

    def test_xirr_uses_actual_days_and_allows_losses(self):
        start = date(2024, 1, 1)
        self.assertEqual(_xirr({start: -1000, start + timedelta(days=365): 940}), -6.0)
        self.assertEqual(_xirr({start: -1000, start + timedelta(days=182): 1050}), 10.28)

    def test_unsupported_cash_flows(self):
        start = date(2025, 1, 1)
        self.assertIsNone(_xirr({start: -1000}))
        self.assertIsNone(_xirr({start: -100, date(2026, 1, 1): 230, date(2027, 1, 1): -132}))

    def test_past_amortization_is_already_in_current_face(self):
        today = date.today()
        payment = today + timedelta(days=40)
        end = today + timedelta(days=90)
        bond = {
            "facevalue": 750,
            "maturity": end,
            "amortizations": [
                {"amortdate": payment.isoformat(), "value_rub": 200},
                {"amortdate": (today - timedelta(days=5)).isoformat(), "value_rub": 250},
            ],
        }
        self.assertEqual(_face_at(bond, payment - timedelta(days=1)), 750)
        self.assertEqual(_face_at(bond, payment), 550)
        self.assertEqual(redemption_schedule(bond), [(payment, 200), (end, 550)])

    def test_early_repayment_caps_principal(self):
        payment = date.today() + timedelta(days=20)
        bond = {
            "facevalue": 150,
            "maturity": payment + timedelta(days=60),
            "amortizations": [{"amortdate": payment.isoformat(), "value_rub": 200}],
        }
        self.assertEqual(redemption_schedule(bond), [(payment, 150)])
        self.assertEqual(_face_at(bond, payment), 0)


class PortfolioTests(unittest.TestCase):
    def test_optional_entry_price(self):
        self.assertEqual(position_input("DEMO", 5), (5, None))
        self.assertEqual(position_input("DEMO", (5, None)), (5, None))
        self.assertEqual(position_input("DEMO", (5, "98,25 %")), (5, 98.25))

    def test_invalid_position(self):
        for value in (-1, True, (1, 0), (2, "nan"), (2, float("inf")), (1, 98, 25)):
            with self.subTest(value=value), self.assertRaises(ValueError):
                position_input("DEMO", value)

    def test_ofz_interpolation_and_boundaries(self):
        curve = [(1.0, 15.0), (3.0, 14.0)]
        self.assertEqual(interp_ofz_yield(curve, 1.5), 14.75)
        self.assertEqual(interp_ofz_yield(curve, 0.5), 15.0)
        self.assertEqual(interp_ofz_yield(curve, 4.0), 14.0)
        self.assertIsNone(interp_ofz_yield([], 1.5))

    def test_only_open_positions_need_comparable_quotes(self):
        day = date.today() - timedelta(days=2)
        bond = {"quantity": 1, "quote_date": day, "prev_yield": 14.5}
        self.assertEqual(common_quote_date([bond, {"quantity": 0}]), day)
        self.assertIsNone(common_quote_date([bond, dict(bond, prev_yield=None)]))
        self.assertIsNone(common_quote_date([bond, dict(bond, quote_date=date.today())]))
        self.assertIsNone(common_quote_date([dict(bond, quote_date=day - timedelta(days=15))]))


class ReportTests(unittest.TestCase):
    def read_csv(self, data):
        path = Mock()
        path.open.return_value = StringIO("isin;quantity;entry_pct\n" + data)
        return load_positions(path)

    def test_decimal_comma_and_empty_price(self):
        data = "RU000A105TP1;5;98,50\nRU000A10F7R7;2;"
        self.assertEqual(self.read_csv(data), {"RU000A105TP1": (5, 98.5), "RU000A10F7R7": (2, None)})

    def test_reject_duplicate_or_incomplete_rows(self):
        row = "RU000A105TP1;5;"
        for data in ("", row + "\n" + row, "RU000A105TP1;0;", "RU000A105TP1;5"):
            with self.subTest(data=data), self.assertRaises(ValueError):
                self.read_csv(data)

    def test_no_payments_before_year_end(self):
        book = Workbook()
        count, total = add_coupon_flow_sheet(book, [], None)
        self.assertEqual(count, 0)
        sheet = book["Купонный поток"]
        for col in "GIJK":
            self.assertEqual(sheet[f"{col}{total}"].value, f"=SUM(${col}${total-1}:${col}${total-1})")


if __name__ == "__main__":
    unittest.main()
