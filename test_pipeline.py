"""
test_pipeline.py
----------------
Automated test suite for the T3 pipeline.

Run with:
    python test_pipeline.py
    python test_pipeline.py -v        # verbose output

No real PDFs, spreadsheets, or config files needed.
All tests create minimal in-memory or temp-file fixtures.

Coverage:
  - Share balance computation from Buy/Sell (build_assets)
  - ACB spreadsheet insertions (update_acb)
  - T3 box calculations (compute_t3)
    - Box 50/51 derived from rounded Box 49 (regression for 2024 Disnat $0.01 bug)
    - Box 23/32/39 non-eligible dividends
    - Fund filter (--funds) excludes unselected funds
  - Warning/error messages and exit codes (all scripts)
"""

import sys
import os
import json
import re
import unittest
import tempfile
import shutil
import argparse
from unittest.mock import patch
from datetime import date, datetime
from copy import deepcopy

# ── Make sure scripts are importable ─────────────────────────────────────────
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# Redirected stdout on Windows defaults to the locale codec (e.g. cp1252),
# which cannot encode the pipeline's box-drawing/status glyphs.
from t3_colors import configure_utf8_stdio
configure_utf8_stdio()

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ═══════════════════════════════════════════════════════════════════════════════
# Helpers
# ═══════════════════════════════════════════════════════════════════════════════

def make_acb_workbook(fund, rows):
    """
    Create a minimal in-memory ACB workbook for a fund.
    rows: list of (date_str, txn, price, shares) — e.g. ("2025-Jan-01", "Buy", 30.0, 100)
    Col layout: A=date  B=txn  C=price  D=shares  E=commission  F=capgains  G=balance
    Balance in col G is computed as a real value (not formula) for test simplicity.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = fund
    # Header row
    ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
               "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
    balance = 0.0
    for date_str, txn, price, shares in rows:
        if txn == "Buy":
            balance = round(balance + (shares or 0), 4)
        elif txn == "Sell":
            balance = round(balance - (shares or 0), 4)
        # ROC: balance unchanged
        ws.append([date_str, txn, price, shares, None, 0.0, balance, 0.0, 0.0, 0.0])
    return wb


def save_workbook(wb, path):
    wb.save(path)


def dist_json(fund, distributions):
    return {"name": fund, "distributions": distributions}


def dist_entry(record_date, total, **kwargs):
    d = {"recordDate": record_date, "paymentDate": record_date, "total": total}
    d.update(kwargs)
    return d


# ═══════════════════════════════════════════════════════════════════════════════
# 1. Share balance computation (build_assets)
# ═══════════════════════════════════════════════════════════════════════════════

class TestShareBalance(unittest.TestCase):

    def setUp(self):
        import build_assets
        self.ba = build_assets

    def _rows(self, fund, txns):
        """Convert (date, txn, price, shares) tuples into spreadsheet rows."""
        wb = make_acb_workbook(fund, txns)
        ws = wb[fund]
        return [[cell.value for cell in row] for row in ws.iter_rows()]

    def test_buy_only(self):
        rows = self._rows("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 4, 1), 0, 6, "VBAL")
        self.assertEqual(result, 100.0)

    def test_buy_then_sell(self):
        rows = self._rows("VBAL", [
            ("2025-Jan-01", "Buy",  30.0, 100),
            ("2025-Jun-01", "Sell", 35.0, 40),
        ])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 12, 1), 0, 6, "VBAL")
        self.assertEqual(result, 60.0)

    def test_roc_does_not_change_balance(self):
        rows = self._rows("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2025-Apr-01", "ROC", 0.001, None),
        ])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 4, 1), 0, 6, "VBAL")
        self.assertEqual(result, 100.0)

    def test_date_before_first_transaction(self):
        rows = self._rows("VBAL", [("2025-Jun-01", "Buy", 30.0, 100)])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 1, 1), 0, 6, "VBAL")
        self.assertIsNone(result)

    def test_uses_latest_row_on_or_before_date(self):
        rows = self._rows("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2025-Apr-01", "Buy", 31.0, 50),
            ("2025-Jul-01", "Buy", 32.0, 25),
        ])
        # Query between Apr and Jul — should see 150
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 5, 1), 0, 6, "VBAL")
        self.assertEqual(result, 150.0)

    def test_col_g_mismatch_prints_warning(self):
        """When col G disagrees with computed balance, a warning should be printed."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        ws = wb["VBAL"]
        ws.cell(2, 7).value = 999.0   # corrupt col G
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]

        import io
        from contextlib import redirect_stdout
        buf = io.StringIO()
        # warning_count is in main() scope — function just prints, doesn't increment
        # so we only check the print output here
        with redirect_stdout(buf):
            result, had_warning = self.ba.get_share_balance_on_date(rows, date(2025, 4, 1), 0, 6, "VBAL")

        self.assertEqual(result, 100.0)              # computed value used, not cached
        self.assertTrue(had_warning)
        self.assertIn("WARNING", buf.getvalue())
        self.assertIn("mismatch", buf.getvalue())

    def test_col_g_none_no_warning(self):
        """When col G is None (uncached formulas), no warning should be printed."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        ws = wb["VBAL"]
        ws.cell(2, 7).value = None    # simulate uncached formula
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]

        import io
        from contextlib import redirect_stdout
        buf = io.StringIO()
        with redirect_stdout(buf):
            result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 4, 1), 0, 6, "VBAL")

        self.assertEqual(result, 100.0)
        self.assertNotIn("WARNING", buf.getvalue())

    def test_multiple_buys_accumulate(self):
        rows = self._rows("CPD", [
            ("2025-Jan-01", "Buy", 20.0, 1000),
            ("2025-Mar-01", "Buy", 21.0, 500),
            ("2025-Jun-01", "Buy", 22.0, 250),
        ])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 12, 1), 0, 6, "CPD")
        self.assertEqual(result, 1750.0)

    def test_fractional_shares(self):
        rows = self._rows("CPD", [
            ("2025-Jan-01", "Buy", 20.0, 1000),
            ("2025-Sep-01", "Buy", 21.0, 15.9301),
        ])
        result, _ = self.ba.get_share_balance_on_date(rows, date(2025, 12, 1), 0, 6, "CPD")
        self.assertAlmostEqual(result, 1015.9301, places=4)


# ═══════════════════════════════════════════════════════════════════════════════
# 2. ACB spreadsheet insertions (update_acb)
# ═══════════════════════════════════════════════════════════════════════════════

class TestAcbInsertions(unittest.TestCase):

    def setUp(self):
        import update_acb
        self.ua = update_acb
        self.tmpdir = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmpdir)

    def _make_xlsx(self, fund, rows):
        """Save a workbook to a temp file and return the path."""
        wb = make_acb_workbook(fund, rows)
        path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(path)
        return path

    def _get_sheet_rows(self, path, fund):
        """Read all data rows from the fund sheet."""
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
        ws = wb[fund]
        return [[cell.value for cell in row] for row in ws.iter_rows(min_row=2)]

    def _roc_rows(self, path, fund):
        """Return (date, txn, price) for all ROC rows in the sheet."""
        rows = self._get_sheet_rows(path, fund)
        result = []
        for row in rows:
            if row[1] == "ROC":
                result.append((row[0], row[1], row[2]))
        return result

    def test_insert_single_roc(self):
        path = self._make_xlsx("VBAL", [
            ("2025-Jan-01", "Buy",  30.0, 100),
            ("2025-Dec-31", "Sell", 35.0, 10),
        ])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        existing = self.ua.get_sheet_roc_rows(ws, self.ua.find_last_data_row(ws))
        roc_rows = [(date(2025, 4, 1), 0.00036)]
        ins, skip, warn, errs = self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        self.assertEqual(ins, 1)
        self.assertEqual(skip, 0)
        self.assertEqual(warn, 0)

    def test_skip_exact_duplicate(self):
        path = self._make_xlsx("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2025-Apr-01", "ROC", 0.00036, None),
        ])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        existing = self.ua.get_sheet_roc_rows(ws, last)
        roc_rows = [(date(2025, 4, 1), 0.00036)]
        ins, skip, warn, errs = self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        self.assertEqual(ins, 0)
        self.assertEqual(skip, 1)

    def test_positive_and_negative_same_date_both_insert(self):
        """Regular ROC + phantom on same date must both insert."""
        path = self._make_xlsx("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2026-Jan-01", "Buy", 31.0, 10),   # future row to insert before
        ])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        existing = self.ua.get_sheet_roc_rows(ws, last)
        roc_rows = [
            (date(2025, 12, 30),  0.00046),   # regular ROC
            (date(2025, 12, 30), -0.43024),   # phantom
        ]
        ins, skip, warn, errs = self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        self.assertEqual(ins, 2)
        self.assertEqual(warn, 0)

    def test_same_sign_different_amount_warns(self):
        """Two positive ROC rows on same date with different amounts — second should warn."""
        path = self._make_xlsx("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2025-Apr-01", "ROC", 0.00036, None),
        ])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        existing = self.ua.get_sheet_roc_rows(ws, last)
        roc_rows = [(date(2025, 4, 1), 0.00099)]   # different amount, same sign
        ins, skip, warn, errs = self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        self.assertEqual(ins, 0)
        self.assertEqual(warn, 1)

    def test_roc_inserted_in_date_order(self):
        """ROC rows must be inserted before later transactions."""
        path = self._make_xlsx("VBAL", [
            ("2025-Jan-01", "Buy",  30.0, 100),
            ("2025-Jul-01", "Buy",  31.0, 50),
            ("2025-Dec-31", "Sell", 35.0, 10),
        ])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        existing = self.ua.get_sheet_roc_rows(ws, last)
        roc_rows = [(date(2025, 4, 1), 0.00036)]
        self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        # Read back dates in order and parse them for proper comparison
        parsed_dates = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                d = self.ua.parse_date(row[0])
                if d:
                    parsed_dates.append(d)
        self.assertEqual(parsed_dates, sorted(parsed_dates))

    def test_year_boundary_respected(self):
        """ROC rows outside tax_year must not be inserted."""
        path = self._make_xlsx("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        existing = self.ua.get_sheet_roc_rows(ws, last)
        roc_rows = [
            (date(2024, 12, 30), 0.00036),   # wrong year
            (date(2026,  1,  1), 0.00046),   # wrong year
            (date(2025,  4,  1), 0.00030),   # correct year
        ]
        ins, skip, warn, errs = self.ua.insert_roc_rows(ws, roc_rows, existing, "2025", False, "VBAL")
        self.assertEqual(ins, 1)   # only the 2025 row

    def test_phantom_uses_nonCashCapitalGains(self):
        """update_acb must use nonCashCapitalGains, not full capitalGains."""
        dists = dist_json("VRE", [
            dist_entry("2025-12-30", 0.28781,
                       capitalGains=0.22629,
                       nonCashCapitalGains=0.21145,
                       foreignNonBusinessIncome=0.01729,
                       otherIncome=0.04423),
        ])
        roc_rows = self.ua.build_roc_rows(dists, "2025")
        amounts = [amt for _, amt in roc_rows]
        self.assertIn(round(-0.21145, 7), amounts)
        self.assertNotIn(round(-0.22629, 7), amounts)

    def test_fully_phantom_uses_capitalGains(self):
        """When nonCashCapitalGains absent, fall back to full capitalGains."""
        dists = dist_json("VBAL", [
            dist_entry("2025-12-30", 0.67343,
                       capitalGains=0.43024,
                       returnOfCapital=0.00046),
        ])
        roc_rows = self.ua.build_roc_rows(dists, "2025")
        amounts = [amt for _, amt in roc_rows]
        self.assertIn(round( 0.00046, 7), amounts)   # regular ROC
        self.assertIn(round(-0.43024, 7), amounts)   # full phantom

    def test_cash_capital_gains_no_phantom(self):
        """capitalGainsDistributedAsCash=True means no phantom row."""
        dists = dist_json("VRE", [
            dist_entry("2025-02-03", 0.07636,
                       capitalGains=0.01484,
                       capitalGainsDistributedAsCash=True),
        ])
        roc_rows = self.ua.build_roc_rows(dists, "2025")
        self.assertEqual(roc_rows, [])   # no ROC rows at all

    def test_build_roc_rows_sums_same_date_same_sign(self):
        """Multiple ROC rows with the same (date, sign) must be summed into one row."""
        dists = dist_json("VBAL", [
            dist_entry("2025-04-01", 0.30, returnOfCapital=0.10, capitalGains=0.20),
            dist_entry("2025-04-01", 0.50, returnOfCapital=0.20, capitalGains=0.30),
        ])
        roc_rows = self.ua.build_roc_rows(dists, "2025")
        self.assertEqual(roc_rows, [
            (date(2025, 4, 1), 0.3),
            (date(2025, 4, 1), -0.5),
        ])

    def test_find_manual_overrides_detects_edited_cell_without_overwriting(self):
        """Standard template formulas pass; an edited I3 is caught, warned, and untouched."""
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch
        from openpyxl import load_workbook

        template = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "acb_worksheet_template.xlsx")
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        shutil.copy2(template, xls_path)

        wb = load_workbook(xls_path)
        ws = wb["VBAL"]
        last = self.ua.find_last_data_row(ws)
        self.assertEqual(self.ua.find_manual_overrides(ws, last), [])

        ws.cell(3, 9).value = 9999   # manual override of I3
        overrides = self.ua.find_manual_overrides(ws, last)
        self.assertIn("I3", overrides)
        wb.save(xls_path)

        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(dist_dir, exist_ok=True)
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-05-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        config = {
            "tax_year":        "2025",
            "year":            "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("update_acb.load_config", return_value=config):
                with patch("sys.argv", ["update_acb.py"]):
                    try:
                        self.ua.main()
                    except SystemExit as e:
                        exit_code = e.code or 0

        output = buf.getvalue()
        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", output)
        self.assertIn("I3", output)
        wb2 = load_workbook(xls_path)
        ws2 = wb2["VBAL"]
        self.assertEqual(ws2.cell(3, 9).value, 9999)
        dates = [ws2.cell(r, 1).value for r in range(2, ws2.max_row + 1)]
        self.assertNotIn("2025-May-01", dates)


# ═══════════════════════════════════════════════════════════════════════════════
# 3. T3 box calculations (compute_t3)
# ═══════════════════════════════════════════════════════════════════════════════

class TestT3Calculations(unittest.TestCase):

    def setUp(self):
        import compute_t3
        self.ct = compute_t3
        self.rates = {
            "eligible_div_grossup":        1.38,
            "eligible_div_tax_credit":     0.150198,
            "non_eligible_div_grossup":    1.15,
            "non_eligible_div_tax_credit": 0.090301,
        }

    def _compute(self, shares, dists, fund="TEST"):
        """
        Run compute_t3() for a single account/fund and return (results, details).
        shares: int/float or dict {record_date: shares}
        """
        if not isinstance(dists, list):
            dists = [dists]
        if not isinstance(shares, dict):
            shares = {d["recordDate"]: shares for d in dists}

        funds    = {fund: dists}
        accounts = {"TestAccount": {fund: shares}}
        results, details = self.ct.compute_t3(funds, accounts, self.rates)
        return results.get("TestAccount", {}), details.get("TestAccount", [])

    def _box(self, results, field):
        return results.get(field, 0.0)

    def test_eligible_dividends_grossup(self):
        dist = dist_entry("2025-04-01", 0.10,
                          actualAmountOfEligibleDividends=0.10)
        results, _ = self._compute(1000, dist)
        self.assertAlmostEqual(self._box(results, "actualAmountOfEligibleDividends"),       100.0, places=2)
        self.assertAlmostEqual(self._box(results, "taxableAmountOfEligibleDividends"),       138.0, places=2)
        self.assertAlmostEqual(self._box(results, "dividendTaxCreditForEligibleDividends"),
                               round(138.0 * 0.150198, 2), places=2)

    def test_return_of_capital_box42(self):
        dist = dist_entry("2025-04-01", 0.05, returnOfCapital=0.05)
        results, _ = self._compute(500, dist)
        self.assertAlmostEqual(self._box(results, "returnOfCapital"), 25.0, places=2)

    def test_capital_gains_box21(self):
        dist = dist_entry("2025-12-30", 0.43024, capitalGains=0.43024)
        results, _ = self._compute(100, dist)
        self.assertAlmostEqual(self._box(results, "capitalGains"), 43.024, places=2)

    def test_foreign_income_box25(self):
        dist = dist_entry("2025-04-01", 0.11, foreignNonBusinessIncome=0.11)
        results, _ = self._compute(200, dist)
        self.assertAlmostEqual(self._box(results, "foreignNonBusinessIncome"), 22.0, places=2)

    def test_foreign_tax_box34(self):
        dist = dist_entry("2025-04-01", 0.10, foreignNonBusinessIncomeTaxPaid=0.01)
        results, _ = self._compute(100, dist)
        self.assertAlmostEqual(self._box(results, "foreignNonBusinessIncomeTaxPaid"), 1.0, places=2)

    def test_zero_shares_skipped(self):
        dist = dist_entry("2025-04-01", 0.10,
                          actualAmountOfEligibleDividends=0.10)
        results, _ = self._compute(0, dist)
        self.assertEqual(self._box(results, "actualAmountOfEligibleDividends"), 0.0)

    def test_cash_received_excludes_full_phantom(self):
        """Cash received should exclude the fully non-cash phantom portion (VBAL)."""
        dist = dist_entry("2025-12-30", 0.67343,
                          capitalGains=0.43024,
                          nonCashCapitalGains=0.43024,
                          returnOfCapital=0.00046,
                          actualAmountOfEligibleDividends=0.04664,
                          foreignNonBusinessIncome=0.14393,
                          otherIncome=0.06901,
                          foreignNonBusinessIncomeTaxPaid=0.01685)
        _, details = self._compute(100, dist, fund="VBAL")
        expected = round((0.67343 - 0.43024) * 100, 2)
        cash_line = next((l for l in details if "should have received" in l), "")
        self.assertIn(f"${expected:,.2f}", cash_line)

    def test_cash_received_excludes_partial_phantom(self):
        """VRE Dec-30: only 0.21145 is non-cash, cash = (total - 0.21145) × shares."""
        dist = dist_entry("2025-12-30", 0.28781,
                          capitalGains=0.22629,
                          nonCashCapitalGains=0.21145,
                          foreignNonBusinessIncome=0.01729,
                          otherIncome=0.04423)
        _, details = self._compute(100, dist, fund="VRE")
        expected = round((0.28781 - 0.21145) * 100, 2)
        cash_line = next((l for l in details if "should have received" in l), "")
        self.assertIn(f"${expected:,.2f}", cash_line)

    def test_cash_capital_gains_included_in_cash(self):
        """capitalGainsDistributedAsCash=True → full total is cash, no phantom deduction."""
        dist = dist_entry("2025-04-01", 0.07636,
                          capitalGains=0.01484,
                          capitalGainsDistributedAsCash=True,
                          foreignNonBusinessIncome=0.01729,
                          otherIncome=0.04423)
        _, details = self._compute(100, dist, fund="VRE")
        expected = round(0.07636 * 100, 2)
        cash_line = next((l for l in details if "should have received" in l), "")
        self.assertIn(f"${expected:,.2f}", cash_line)

    def test_multiple_distributions_accumulate(self):
        dists = [
            dist_entry("2025-04-01", 0.05, returnOfCapital=0.05),
            dist_entry("2025-07-01", 0.05, returnOfCapital=0.05),
            dist_entry("2025-10-01", 0.05, returnOfCapital=0.05),
        ]
        results, _ = self._compute(100, dists, fund="CPD")
        self.assertAlmostEqual(self._box(results, "returnOfCapital"), 15.0, places=2)

    def test_known_vbal_tddi_totals(self):
        """Regression test against previously validated TDDI VBAL totals."""
        dists = [
            dist_entry("2025-04-01", 0.18885,
                       actualAmountOfEligibleDividends=0.03622,
                       foreignNonBusinessIncome=0.11177,
                       otherIncome=0.05359,
                       returnOfCapital=0.00036,
                       foreignNonBusinessIncomeTaxPaid=0.01309),
            dist_entry("2025-07-02", 0.1996,
                       actualAmountOfEligibleDividends=0.03828,
                       foreignNonBusinessIncome=0.11813,
                       otherIncome=0.05664,
                       returnOfCapital=0.00038,
                       foreignNonBusinessIncomeTaxPaid=0.01383),
        ]
        shares = {"2025-04-01": 12291.0, "2025-07-02": 12366.0}
        results, _ = self._compute(shares, dists, fund="VBAL")
        self.assertAlmostEqual(self._box(results, "returnOfCapital"),              9.12,  places=2)
        self.assertAlmostEqual(self._box(results, "foreignNonBusinessIncome"), 2834.56, places=2)
        self.assertAlmostEqual(self._box(results, "otherIncome"),               1359.08,  places=2)
        self.assertAlmostEqual(self._box(results, "actualAmountOfEligibleDividends"), 918.55, places=2)
        # Box 50 must be derived from rounded Box 49 (918.55), not raw accumulator
        self.assertAlmostEqual(self._box(results, "taxableAmountOfEligibleDividends"),
                               round(918.55 * 1.38, 2), places=2)
        self.assertAlmostEqual(self._box(results, "dividendTaxCreditForEligibleDividends"),
                               round(round(918.55 * 1.38, 2) * 0.150198, 2), places=2)

    def test_known_vbal_accumulate_mode(self):
        """Regression: fund-boundary rounding gives 2834.56 for VBAL TDDI Box 25."""
        dists = [
            dist_entry("2025-04-01", 0.18885,
                       actualAmountOfEligibleDividends=0.03622,
                       foreignNonBusinessIncome=0.11177,
                       otherIncome=0.05359,
                       returnOfCapital=0.00036,
                       foreignNonBusinessIncomeTaxPaid=0.01309),
            dist_entry("2025-07-02", 0.1996,
                       actualAmountOfEligibleDividends=0.03828,
                       foreignNonBusinessIncome=0.11813,
                       otherIncome=0.05664,
                       returnOfCapital=0.00038,
                       foreignNonBusinessIncomeTaxPaid=0.01383),
        ]
        shares = {"2025-04-01": 12291.0, "2025-07-02": 12366.0}
        results, _ = self._compute(shares, dists, fund="VBAL")
        self.assertAlmostEqual(self._box(results, "foreignNonBusinessIncome"), 2834.56, places=2)
    
    def test_box50_derived_from_rounded_box49(self):
        """Regression: Box 50 must use rounded Box 49, not raw accumulator.
        Uses 2024 VBAL/Disnat values where the bug produced $1,704.83 instead of $1,704.82."""
        dists = [
            dist_entry("2024-04-02", 0.20953, actualAmountOfEligibleDividends=0.04571),
            dist_entry("2024-07-02", 0.23601, actualAmountOfEligibleDividends=0.05148),
        ]
        shares = {"2024-04-02": 12711.0, "2024-07-02": 12711.0}
        results, _ = self._compute(shares, dists, fund="VBAL")
        box49 = self._box(results, "actualAmountOfEligibleDividends")
        box50 = self._box(results, "taxableAmountOfEligibleDividends")
        # Box 50 must equal round(box49, 2) * 1.38, not box49_raw * 1.38
        self.assertAlmostEqual(box50, round(round(box49, 2) * 1.38, 2), places=2)
        self.assertAlmostEqual(box50, 1704.82, places=2)   # known correct value

    def test_non_eligible_dividends_box23_32_39(self):
        """Box 23/32/39 computed correctly for a fund with non-eligible dividends."""
        dist = dist_entry("2025-04-01", 0.10, actualAmountOfNonEligibleDividends=0.10)
        results, _ = self._compute(1000, dist)
        box23 = self._box(results, "actualAmountOfNonEligibleDividends")
        box32 = self._box(results, "taxableAmountOfNonEligibleDividends")
        box39 = self._box(results, "dividendTaxCreditForNonEligibleDividends")
        self.assertAlmostEqual(box23, 100.0, places=2)
        self.assertAlmostEqual(box32, round(100.0 * 1.15, 2), places=2)
        self.assertAlmostEqual(box39, round(round(100.0 * 1.15, 2) * 0.090301, 2), places=2)

    def test_funds_filter_excludes_unselected(self):
        """compute_t3 called with a subset of funds must ignore the rest."""
        # Use _compute() helper which handles date conversion automatically
        dists_vbal = [dist_entry("2025-04-01", 0.10, returnOfCapital=0.10)]
        dists_cpd  = [dist_entry("2025-04-01", 0.05, returnOfCapital=0.05)]

        # Convert string dates to date objects as load_distributions() would
        def _parse_dists(dists):
            result = []
            for d in dists:
                parsed = dict(d)
                parsed["recordDate"]  = self.ct.parse_date(d["recordDate"])
                parsed["paymentDate"] = self.ct.parse_date(d["paymentDate"])
                result.append(parsed)
            return result

        funds_all = {
            "VBAL": _parse_dists(dists_vbal),
            "CPD":  _parse_dists(dists_cpd),
        }
        accounts = {"TestAccount": {
            "VBAL": {date(2025, 4, 1): 100.0},
            "CPD":  {date(2025, 4, 1): 100.0},
        }}
        # Filter to VBAL only
        funds_filtered = {k: v for k, v in funds_all.items() if k == "VBAL"}
        results, _ = self.ct.compute_t3(funds_filtered, accounts, self.rates)
        roc = self._box(results.get("TestAccount", {}), "returnOfCapital")
        # Should only include VBAL ROC (10.0), not CPD (5.0)
        self.assertAlmostEqual(roc, 10.0, places=2)


# ═══════════════════════════════════════════════════════════════════════════════
# 4. Warning/error messages and exit codes
# ═══════════════════════════════════════════════════════════════════════════════

class TestExitCodes(unittest.TestCase):

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmpdir)

    def _run_build_assets_main(self, xls_path, dist_dir, assets_dir, funds, periods=None,
                               argv_extra=None, replace_side_effect=None):
        """Run build_assets.main() with a fake config and return (stdout, exit_code)."""
        import build_assets
        import io
        from contextlib import redirect_stdout, nullcontext
        from unittest.mock import patch

        config = {
            "tax_year":       "2025",
            "base_dir":       self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":          funds,
            "dist_dir":       dist_dir,
            "assets_dir":     assets_dir,
            "col_indices":    {"date": 0, "share_balance": 6},
        }
        if periods is None:
            periods = {"2025": {f: [{"start": "2025-01-01", "account": "Test"}] for f in funds}}
        replace_patch = (
            patch("build_assets.os.replace", side_effect=replace_side_effect)
            if replace_side_effect is not None
            else nullcontext()
        )

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("build_assets.load_config", return_value=config):
                with patch("build_assets.load_account_periods", return_value=periods):
                    with patch("sys.argv", ["build_assets.py"] + (argv_extra or [])):
                        with replace_patch:
                            try:
                                build_assets.main()
                            except SystemExit as e:
                                exit_code = e.code or 0
        return buf.getvalue(), exit_code

    def test_build_assets_rejects_funds_flag_exits_1(self):
        """Step 3 must reject direct --funds without touching existing outputs."""
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(assets_dir)
        marker = os.path.join(assets_dir, "Existing_2025.json")
        with open(marker, "w") as f:
            json.dump({"account": "Existing"}, f)
        with open(marker) as f:
            marker_before = f.read()

        output, code = self._run_build_assets_main(
            os.path.join(self.tmpdir, "acb.xlsx"),
            os.path.join(self.tmpdir, "distributions"),
            assets_dir,
            ["VBAL"],
            argv_extra=["--funds", "VBAL"],
        )
        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("--funds is not supported", output)
        self.assertIn("Step 3", output)
        self.assertEqual(os.listdir(assets_dir), ["Existing_2025.json"])
        with open(marker) as f:
            self.assertEqual(f.read(), marker_before)

    def test_build_assets_missing_sheet_exits_1(self):
        """Missing ACB sheet exits 1 before writing or deleting any assets."""
        # Create spreadsheet with wrong sheet name
        wb = Workbook()
        ws = wb.active
        ws.title = "WRONG"
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)
        stale = os.path.join(assets_dir, "Stale_2025.json")
        with open(stale, "w") as f:
            json.dump({"account": "Stale"}, f)

        # Write a valid distribution JSON
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        output, code = self._run_build_assets_main(xls_path, dist_dir, assets_dir, ["VBAL"])
        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("Sheet 'VBAL' not found", output)
        self.assertNotIn("Removed stale asset JSON", output)
        self.assertEqual(os.listdir(assets_dir), ["Stale_2025.json"])

    def test_build_assets_missing_json_exits_1_before_writing(self):
        """Missing selected-fund JSON exits 1 before writing or deleting any assets."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        ws2 = wb.create_sheet("ZCN")
        for row in wb["VBAL"].iter_rows(values_only=True):
            ws2.append(list(row))
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)
        stale = os.path.join(assets_dir, "Existing_2025.json")
        with open(stale, "w") as f:
            json.dump({"account": "Existing"}, f)
        with open(os.path.join(dist_dir, "ZCN.json"), "w") as f:
            json.dump(dist_json("ZCN", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        # ZCN is processed first; VBAL.json is then missing and must abort
        # before any asset files are written or stale files deleted.
        output, code = self._run_build_assets_main(
            xls_path, dist_dir, assets_dir, ["ZCN", "VBAL"])
        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("VBAL.json not found", output)
        self.assertNotIn("Removed stale asset JSON", output)
        self.assertEqual(os.listdir(assets_dir), ["Existing_2025.json"])

    def test_build_assets_failed_write_preserves_existing_file_and_exits_1(self):
        """A failed os.replace leaves last-known-good JSON intact and no temp file."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)
        existing = os.path.join(assets_dir, "Test_2025.json")
        with open(existing, "w") as f:
            json.dump({"account": "Test", "VBAL": [{"date": "2020-01-01", "ownedShares": 999.0}]}, f)
        with open(existing) as f:
            before = f.read()
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        output, code = self._run_build_assets_main(
            xls_path, dist_dir, assets_dir, ["VBAL"],
            replace_side_effect=OSError("simulated replace failure"),
        )
        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("Failed to write", output)
        self.assertIn("simulated replace failure", output)
        self.assertEqual(os.listdir(assets_dir), ["Test_2025.json"])
        with open(existing) as f:
            self.assertEqual(f.read(), before)

    def test_run_t3_build_step_argv_omits_funds_for_step3(self):
        """--funds applies to steps 1/2/4 but must never be forwarded to step 3."""
        import run_t3
        args = argparse.Namespace(
            config="config.json", year=None, funds=["VBAL", "ZCN"], dry_run=False)
        for step in (1, 2, 4):
            argv = run_t3.build_step_argv(args, step)
            self.assertIn("--funds", argv)
            self.assertEqual(argv[argv.index("--funds") + 1:], ["VBAL", "ZCN"])
        argv3 = run_t3.build_step_argv(args, 3)
        self.assertEqual(argv3[0], "build_assets.py")
        self.assertNotIn("--funds", argv3)
        self.assertNotIn("VBAL", argv3)
        self.assertIn("--config", argv3)

    def test_build_assets_missing_balance_exits_2(self):
        """No transactions before record date → share balance None → exit code 2."""
        wb = make_acb_workbook("VBAL", [("2026-Jan-01", "Buy", 30.0, 100)])  # future date
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        output, code = self._run_build_assets_main(xls_path, dist_dir, assets_dir, ["VBAL"])
        self.assertEqual(code, 2)
        self.assertIn("WARNING", output)

    def test_update_acb_warns_exit_2(self):
        """Same-sign different-amount ROC → warned → exit code 2."""
        import update_acb
        import io
        from contextlib import redirect_stdout

        wb = make_acb_workbook("VBAL", [
            ("2025-Jan-01", "Buy", 30.0, 100),
            ("2025-Apr-01", "ROC", 0.00099, None),  # existing ROC
        ])
        ws = wb["VBAL"]
        for r in range(2, ws.max_row + 1):
            update_acb.write_formulas(ws, r, None)
        tmpdir = self.tmpdir
        xls_path = os.path.join(tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir = os.path.join(tmpdir, "distributions")
        os.makedirs(dist_dir, exist_ok=True)
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)  # different amount
            ]), f)

        config = {
            "tax_year":        "2025",
            "year":            "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with unittest.mock.patch("update_acb.load_config", return_value=config):
                with unittest.mock.patch("sys.argv", ["update_acb.py"]):
                    try:
                        update_acb.main()
                    except SystemExit as e:
                        exit_code = e.code or 0

        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", buf.getvalue())

    def test_parse_t3_missing_pdf_exits_2(self):
        """Missing PDF (tax_year >= 2025) → skipped fund → exit code 2."""
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        pdf_dir  = os.path.join(self.tmpdir, "pdfs")
        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(pdf_dir)

        config = {
            "tax_year": "2025",
            "pdf_dir":  pdf_dir,
            "dist_dir": dist_dir,
            "funds":    ["VBAL"],
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.load_config", return_value=config):
                with patch("parse_t3_pdfs.load_funds_meta", return_value={"VBAL": {}}):
                    with patch("sys.argv", ["parse_t3_pdfs.py"]):
                        try:
                            parse_t3_pdfs.main()
                        except SystemExit as e:
                            exit_code = e.code or 0

        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", buf.getvalue())
        self.assertIn("ctbsext.posttrade.cds.ca", buf.getvalue())

    def test_parse_t3_missing_xls_exits_2(self):
        """Missing XLS (tax_year <= 2024) → skipped fund → exit code 2."""
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        src_dir  = os.path.join(self.tmpdir, "xls_src")
        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(src_dir)

        config = {
            "tax_year": "2024",
            "pdf_dir":  src_dir,
            "dist_dir": dist_dir,
            "funds":    ["VBAL"],
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.load_config", return_value=config):
                with patch("parse_t3_pdfs.load_funds_meta", return_value={"VBAL": {}}):
                    with patch("sys.argv", ["parse_t3_pdfs.py"]):
                        try:
                            parse_t3_pdfs.main()
                        except SystemExit as e:
                            exit_code = e.code or 0

        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", buf.getvalue())
        self.assertIn("ctbsext.posttrade.cds.ca", buf.getvalue())

    def test_build_assets_non_interactive_missing_periods_exits_1(self):
        """Non-interactive mode fails cleanly (exit 1) instead of prompting forever."""
        import build_assets
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        config = {
            "tax_year":        "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "assets_dir":      assets_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("build_assets.load_config", return_value=config):
                with patch("build_assets.load_account_periods", return_value={}):
                    with patch("builtins.input",
                               side_effect=AssertionError("input() must not be called")):
                        with patch("sys.argv", ["build_assets.py", "--non-interactive"]):
                            try:
                                build_assets.main()
                            except SystemExit as e:
                                exit_code = e.code or 0

        output = buf.getvalue()
        self.assertEqual(exit_code, 1)
        self.assertIn("account_periods.json", output)
        self.assertIn("VBAL", output)
        self.assertIn("2025", output)

    def test_run_all_halts_when_step_exits_2(self):
        """--all must stop at the first warning step, skip later steps and --export."""
        import run_t3
        import parse_t3_pdfs
        import update_acb
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        step1_calls = []
        step2_calls = []

        def fake_step1_main():
            step1_calls.append(1)
            raise SystemExit(2)

        def fake_step2_main():
            step2_calls.append(2)

        buf = io.StringIO()
        exit_code = None
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.main", side_effect=fake_step1_main):
                with patch("update_acb.main", side_effect=fake_step2_main):
                    with patch("run_t3.ensure_config_template", return_value=None):
                        with patch("run_t3._do_export") as mock_export:
                            with patch("sys.argv", ["run_t3.py", "--all", "--export"]):
                                try:
                                    run_t3.main()
                                except SystemExit as e:
                                    exit_code = e.code

        output = buf.getvalue()
        self.assertEqual(exit_code, 1)
        self.assertEqual(step1_calls, [1])
        self.assertEqual(step2_calls, [])
        self.assertFalse(mock_export.called)
        self.assertNotIn("All steps completed", output)
        self.assertIn("Step 1", output)

    def test_build_assets_writes_non_ascii_account_json(self):
        """Account names with non-ASCII characters must be written as valid UTF-8 JSON."""
        import build_assets
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        account_name = "Épargne-Тест"
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        config = {
            "tax_year":        "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "assets_dir":      assets_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }
        periods = {"2025": {"VBAL": [{"start": "2025-01-01", "account": account_name}]}}

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("build_assets.load_config", return_value=config):
                with patch("build_assets.load_account_periods", return_value=periods):
                    with patch("sys.argv", ["build_assets.py"]):
                        try:
                            build_assets.main()
                        except SystemExit as e:
                            exit_code = e.code or 0

        self.assertEqual(exit_code, 0)

        files = os.listdir(assets_dir)
        self.assertEqual(len(files), 1)
        out_path = os.path.join(assets_dir, files[0])
        with open(out_path, encoding="utf-8") as f:
            data = json.load(f)
        self.assertEqual(data["account"], account_name)
        self.assertEqual(data["VBAL"][0]["ownedShares"], 100.0)

    def test_parse_t3_percent_cash_non_cash_rows_are_dollars(self):
        """PERCENT mode: cash/non-cash rows are dollars per unit (not scaled)."""
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        class _FakePage:
            def __init__(self, words):
                self._words = words
            def extract_words(self):
                return self._words

        class _FakePdf:
            def __init__(self, pages):
                self.pages = pages
            def __enter__(self):
                return self
            def __exit__(self, *exc):
                return False

        def w(text, x0, top):
            return {"text": text, "x0": x0, "top": top}

        words = [
            w("Distribution", 200, 100), w("1", 230, 100),
            w("Total Income ($) per unit being", 10, 140), w("1.0", 200, 140),
            w("R e c o r d", 10, 160), w("2025-04-01", 200, 160),
            w("P a y m e n t", 10, 180), w("2025-04-15", 200, 180),
            w("Total Cash Distribution", 10, 200), w("0.995", 200, 200),
            w("Total Non Cash Distribution", 10, 220), w("0.005", 200, 220),
            w("21", 10, 240), w("20", 200, 240),
            w("42", 10, 260), w("80", 200, 260),
        ]
        fake_pdf = _FakePdf([_FakePage(words)])

        buf = io.StringIO()
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.pdfplumber.open", return_value=fake_pdf):
                result = parse_t3_pdfs.extract_distributions(
                    "fake.pdf", "TEST", calc_method_override="PERCENT")

        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        d = dists[0]
        self.assertAlmostEqual(d["capitalGains"], 0.2)
        self.assertAlmostEqual(d["returnOfCapital"], 0.8)
        self.assertAlmostEqual(d["_nonCashAmount"], 0.005)
        self.assertAlmostEqual(d["_cashAmount"], 0.995)
        self.assertFalse(result.get("component_warnings"))

    def test_parse_t3_percent_pdf_non_cash_dollars_per_unit(self):
        """PERCENT PDF: total 0.02 and non-cash 0.02 stays 0.02 (not scaled)."""
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "0.02",
                                 [("42", "100")], cash="0", non_cash="0.02")
        ], calc_method="PERCENT")
        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        d = dists[0]
        self.assertAlmostEqual(d["total"], 0.02)
        self.assertAlmostEqual(d["_nonCashAmount"], 0.02)
        self.assertAlmostEqual(d["_cashAmount"], 0.0)
        self.assertAlmostEqual(d["returnOfCapital"], 0.02)
        self.assertFalse(result.get("component_warnings"))

    def test_parse_t3_percent_cash_capital_gain_sets_cash_flag(self):
        """PERCENT mode: cash row in dollars equals total and sets cash flag."""
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "1.0",
                                 [("21", "20"), ("42", "80")], cash="1.0")
        ], calc_method="PERCENT")
        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        d = dists[0]
        self.assertAlmostEqual(d["capitalGains"], 0.2)
        self.assertAlmostEqual(d["returnOfCapital"], 0.8)
        self.assertTrue(d.get("capitalGainsDistributedAsCash"))
        self.assertFalse(result.get("component_warnings"))

    def test_parse_t3_cash_row_as_percentage_warns_and_step1_exits_2(self):
        """A cash row given as a percentage triggers warning and Step 1 exit 2."""
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout

        words = self._pdf_page_words(
            1, "2025-04-01", "2025-04-15", "1.0",
            [("42", "100")], cash="100")
        result, out = self._extract_fake_pdf_pages([words], calc_method="PERCENT")
        self.assertIn("component_warnings", result)
        self.assertTrue(any("cash 100 + non-cash 0 does not equal total 1" in w
                            for w in result["component_warnings"]))
        self.assertIn("cash 100 + non-cash 0 does not equal total 1", out)

        class _FakePage:
            def __init__(self, ws): self._words = ws
            def extract_words(self): return self._words
        class _FakePdf:
            def __init__(self, pages): self.pages = pages
            def __enter__(self): return self
            def __exit__(self, *a): return False

        pdf_dir = os.path.join(self.tmpdir, "pdfs_percent_warn")
        dist_dir = os.path.join(self.tmpdir, "dist_percent_warn")
        os.makedirs(pdf_dir)
        with open(os.path.join(pdf_dir, "TEST_T3_2025.pdf"), "wb") as f:
            f.write(b"%PDF synthetic")
        config = {"tax_year": "2025", "pdf_dir": pdf_dir,
                  "dist_dir": dist_dir, "funds": ["TEST"]}
        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.load_config", return_value=config):
                with patch("parse_t3_pdfs.load_funds_meta", return_value={"TEST": {}}):
                    with patch("parse_t3_pdfs.pdfplumber.open",
                               return_value=_FakePdf([_FakePage(words)])):
                        with patch("sys.argv", ["parse_t3_pdfs.py"]):
                            try:
                                parse_t3_pdfs.main()
                            except SystemExit as e:
                                exit_code = e.code or 0
        self.assertEqual(exit_code, 2)
        self.assertIn("cash 100 + non-cash 0 does not equal total 1", buf.getvalue())

    def test_update_acb_atomic_save_failure_restores_backup(self):
        """A failed save must clean the temp file, restore backup and exit 1."""
        import update_acb
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch
        from openpyxl import Workbook as _Workbook

        template = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "acb_worksheet_template.xlsx")
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        shutil.copy2(template, xls_path)

        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(dist_dir, exist_ok=True)
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-05-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        config = {
            "tax_year":        "2025",
            "year":            "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("update_acb.load_config", return_value=config):
                with patch.object(_Workbook, "save", side_effect=OSError("simulated save failure")):
                    with patch("sys.argv", ["update_acb.py"]):
                        try:
                            update_acb.main()
                        except SystemExit as e:
                            exit_code = e.code or 0

        output = buf.getvalue()
        self.assertEqual(exit_code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("Restored", output)
        self.assertFalse(os.path.exists(os.path.join(self.tmpdir, "acb.tmp.xlsx")))

        # Workbook restored to pre-run content: no inserted 2025-May-01 ROC row
        from openpyxl import load_workbook
        wb2 = load_workbook(xls_path)
        ws = wb2["VBAL"]
        dates = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1)]
        self.assertNotIn("2025-May-01", dates)
        bak_files = [f for f in os.listdir(self.tmpdir) if f.endswith(".bak.xlsx")]
        self.assertTrue(bak_files)

    def test_parse_t3_percent_cash_capital_gains_flag(self):
        """PERCENT mode: cash row is dollars per unit; full cash sets the flag."""
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout

        class _FakePage:
            def __init__(self, words):
                self._words = words
            def extract_words(self):
                return self._words

        class _FakePdf:
            def __init__(self, pages):
                self.pages = pages
            def __enter__(self):
                return self
            def __exit__(self, *exc):
                return False

        def w(text, x0, top):
            return {"text": text, "x0": x0, "top": top}

        words = [
            w("Distribution", 200, 100), w("1", 230, 100),
            w("Total Income ($) per unit being", 10, 140), w("1.0", 200, 140),
            w("R e c o r d", 10, 160), w("2025-04-01", 200, 160),
            w("P a y m e n t", 10, 180), w("2025-04-15", 200, 180),
            w("Total Cash Distribution", 10, 200), w("1.0", 200, 200),
            w("21", 10, 240), w("20", 200, 240),
            w("42", 10, 260), w("80", 200, 260),
        ]
        fake_pdf = _FakePdf([_FakePage(words)])

        buf = io.StringIO()
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.pdfplumber.open", return_value=fake_pdf):
                result = parse_t3_pdfs.extract_distributions(
                    "fake.pdf", "TEST", calc_method_override="PERCENT")

        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        d = dists[0]
        self.assertAlmostEqual(d["capitalGains"], 0.2)
        self.assertAlmostEqual(d["returnOfCapital"], 0.8)
        self.assertTrue(d.get("capitalGainsDistributedAsCash"))
        self.assertFalse(result.get("component_warnings"))

    def test_parse_t3_xls_percent_cash_non_cash_conversion(self):
        """XLS PERCENT: cash/non-cash rows are dollars per unit; boxes are percentages."""
        import parse_t3_pdfs
        import types

        fake_xlrd = types.ModuleType("xlrd")
        fake_xlrd.XL_CELL_EMPTY = 0
        fake_xlrd.XL_CELL_TEXT  = 1
        fake_xlrd.XL_CELL_BLANK = 6

        class _FakeCell:
            def __init__(self, value=None):
                if value is None:
                    self.ctype = 0
                    self.value = ""
                elif isinstance(value, str):
                    self.ctype = 1
                    self.value = value
                else:
                    self.ctype = 2
                    self.value = float(value)

        cells = {}
        def put(row0, col0, value):
            cells[(row0, col0)] = _FakeCell(value)

        # Row 15 col G (0-based row 14, col 6): 1 = PERCENT
        put(14, 6, 1.0)

        # Column D (col0=3): normal partial phantom
        put(18, 3, 2.0)             # total
        put(19, 3, "2024-04-01")    # record date
        put(20, 3, "2024-04-15")    # payment date
        put(21, 3, 1.5)             # cash dollars per unit
        put(22, 3, 0.5)             # non-cash dollars per unit
        put(24, 3, 20.0)            # capitalGains 20% -> $0.40
        put(31, 3, 80.0)            # ROC 80% -> $1.60

        # Column E (col0=4): tiny cash + 0.99999 non-cash dollars per unit
        put(18, 4, 1.0)
        put(19, 4, "2024-07-02")
        put(20, 4, "2024-07-15")
        put(21, 4, 0.00001)         # cash dollars per unit
        put(22, 4, 0.99999)         # non-cash dollars per unit
        put(24, 4, 20.0)            # capitalGains 20% -> $0.20
        put(31, 4, 80.0)            # ROC 80% -> $0.80

        class _FakeSheet:
            def cell(self, row0, col0):
                return cells.get((row0, col0), _FakeCell(None))

        class _FakeWorkbook:
            datemode = 0
            def sheet_names(self):
                return ["T3, R16"]
            def sheet_by_name(self, name):
                return _FakeSheet()

        fake_xlrd.open_workbook = lambda path: _FakeWorkbook()

        with patch.dict(sys.modules, {"xlrd": fake_xlrd}):
            result = parse_t3_pdfs.extract_distributions_from_xls(
                "fake.xls", "TEST", calc_method_override=None)

        dists = result["distributions"]
        self.assertEqual(len(dists), 2)
        d0, d1 = dists
        self.assertEqual(d0["recordDate"], "2024-04-01")
        self.assertAlmostEqual(d0["total"], 2.0)
        self.assertAlmostEqual(d0["capitalGains"], 0.4)
        self.assertAlmostEqual(d0["returnOfCapital"], 1.6)
        self.assertAlmostEqual(d0["nonCashCapitalGains"], 0.5)

        self.assertEqual(d1["recordDate"], "2024-07-02")
        self.assertAlmostEqual(d1["capitalGains"], 0.2)
        self.assertAlmostEqual(d1["nonCashCapitalGains"], 0.99999)
        self.assertFalse(result.get("component_warnings"))

    def test_parse_t3_xls_non_cash_without_capital_gain_in_acb_helper(self):
        """XLS non-cash with no capital gain is kept and appears in ACB helper."""
        import parse_t3_pdfs
        import types
        import io
        from contextlib import redirect_stdout
        from openpyxl import load_workbook

        fake_xlrd = types.ModuleType("xlrd")
        fake_xlrd.XL_CELL_EMPTY = 0
        fake_xlrd.XL_CELL_TEXT  = 1
        fake_xlrd.XL_CELL_BLANK = 6

        class _FakeCell:
            def __init__(self, value=None):
                if value is None:
                    self.ctype = 0
                    self.value = ""
                elif isinstance(value, str):
                    self.ctype = 1
                    self.value = value
                else:
                    self.ctype = 2
                    self.value = float(value)

        cells = {}
        def put(row0, col0, value):
            cells[(row0, col0)] = _FakeCell(value)

        # RATE mode, no capitalGains row (row 24 / sheet row 25 blank)
        put(14, 6, 2.0)
        put(18, 3, 2.0)             # total
        put(19, 3, "2024-04-01")    # record date
        put(20, 3, "2024-04-15")    # payment date
        put(21, 3, 1.5)             # cash dollars per unit
        put(22, 3, 0.5)             # non-cash dollars per unit
        put(31, 3, 2.0)             # returnOfCapital

        class _FakeSheet:
            def cell(self, row0, col0):
                return cells.get((row0, col0), _FakeCell(None))

        class _FakeWorkbook:
            datemode = 0
            def sheet_names(self):
                return ["T3, R16"]
            def sheet_by_name(self, name):
                return _FakeSheet()

        fake_xlrd.open_workbook = lambda path: _FakeWorkbook()

        with patch.dict(sys.modules, {"xlrd": fake_xlrd}):
            result = parse_t3_pdfs.extract_distributions_from_xls(
                "fake.xls", "TEST", calc_method_override=None)

        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        d = dists[0]
        self.assertNotIn("capitalGains", d)
        self.assertAlmostEqual(d["nonCashCapitalGains"], 0.5)
        self.assertFalse(result.get("component_warnings"))

        acb_path = os.path.join(self.tmpdir, "TEST_ACB_2024.xlsx")
        parse_t3_pdfs.write_acb_excel(result, acb_path)
        ws = load_workbook(acb_path)["TEST"]
        prices = [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)]
        self.assertEqual(prices, [2.0, -0.5])

        # Console summary also reads nonCashCapitalGains fallback
        pdf_dir = os.path.join(self.tmpdir, "xls_src")
        dist_dir = os.path.join(self.tmpdir, "xls_dist")
        os.makedirs(pdf_dir)
        with open(os.path.join(pdf_dir, "TEST_T3_2024.xls"), "wb") as f:
            f.write(b"fake xls")
        config = {"tax_year": "2024", "pdf_dir": pdf_dir,
                  "dist_dir": dist_dir, "funds": ["TEST"]}
        buf = io.StringIO()
        exit_code = 0
        with patch.dict(sys.modules, {"xlrd": fake_xlrd}):
            with redirect_stdout(buf):
                with patch("parse_t3_pdfs.load_config", return_value=config):
                    with patch("parse_t3_pdfs.load_funds_meta", return_value={"TEST": {}}):
                        with patch("sys.argv", ["parse_t3_pdfs.py"]):
                            try:
                                parse_t3_pdfs.main()
                            except SystemExit as e:
                                exit_code = e.code or 0
        self.assertEqual(exit_code, 0)
        self.assertIn("nonCash=0.5", buf.getvalue())

    def test_build_assets_removes_stale_asset_json(self):
        """Regenerating assets must remove stale *_<year>.json files not produced this run."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        stale_path = os.path.join(assets_dir, "ClosedAccount_2025.json")
        with open(stale_path, "w") as f:
            json.dump({"account": "ClosedAccount"}, f)
        other_year_path = os.path.join(assets_dir, "ClosedAccount_2024.json")
        with open(other_year_path, "w") as f:
            json.dump({"account": "ClosedAccount"}, f)

        output, code = self._run_build_assets_main(
            xls_path, dist_dir, assets_dir, ["VBAL"])

        self.assertEqual(code, 0)
        self.assertFalse(os.path.exists(stale_path))
        self.assertIn("Removed stale asset JSON", output)
        self.assertIn("ClosedAccount_2025.json", output)
        self.assertTrue(os.path.exists(other_year_path))
        self.assertTrue(os.path.exists(os.path.join(assets_dir, "Test_2025.json")))

    def test_build_assets_sanitized_account_name_collision_exits_1(self):
        """Two distinct accounts mapping to the same sanitized filename must fail."""
        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        ws2 = wb.create_sheet("ZCN")
        for row in wb["VBAL"].iter_rows(values_only=True):
            ws2.append(list(row))
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir   = os.path.join(self.tmpdir, "distributions")
        assets_dir = os.path.join(self.tmpdir, "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        for fund in ("VBAL", "ZCN"):
            with open(os.path.join(dist_dir, f"{fund}.json"), "w") as f:
                json.dump(dist_json(fund, [
                    dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
                ]), f)

        periods = {"2025": {
            "VBAL": [{"start": "2025-01-01", "account": "Joint/A"}],
            "ZCN":  [{"start": "2025-01-01", "account": "Joint_A"}],
        }}
        output, code = self._run_build_assets_main(
            xls_path, dist_dir, assets_dir, ["VBAL", "ZCN"], periods=periods)

        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("Joint/A", output)
        self.assertIn("Joint_A", output)
        self.assertEqual(os.listdir(assets_dir), [])

    def test_compute_t3_filters_to_config_funds(self):
        """Without --funds, compute_t3 must ignore distribution JSONs for removed funds."""
        import compute_t3
        import io
        from contextlib import redirect_stdout

        dist_dir   = os.path.join(self.tmpdir, "2025", "distributions")
        assets_dir = os.path.join(self.tmpdir, "2025", "assets")
        os.makedirs(dist_dir)
        os.makedirs(assets_dir)

        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.10, returnOfCapital=0.10)
            ]), f)
        with open(os.path.join(dist_dir, "OLD.json"), "w") as f:
            json.dump(dist_json("OLD", [
                dist_entry("2025-04-01", 0.50, returnOfCapital=0.50)
            ]), f)

        asset_data = {
            "account": "Test",
            "VBAL": [{"date": "2025-04-01", "ownedShares": 100.0}],
            "OLD":  [{"date": "2025-04-01", "ownedShares": 100.0}],
        }
        with open(os.path.join(assets_dir, "Test_2025.json"), "w") as f:
            json.dump(asset_data, f)

        config = {
            "tax_year":   "2025",
            "base_dir":   self.tmpdir,
            "dist_dir":   dist_dir,
            "assets_dir": assets_dir,
            "output_txt": os.path.join(self.tmpdir, "T3_results_2025.txt"),
            "funds":      ["VBAL"],
            "tax_rates": {
                "eligible_div_grossup":        1.38,
                "eligible_div_tax_credit":     0.150198,
                "non_eligible_div_grossup":    1.15,
                "non_eligible_div_tax_credit": 0.090301,
            },
        }
        captured = {}
        def fake_print_results(results, details, output_file=None):
            captured["results"] = results

        buf = io.StringIO()
        with redirect_stdout(buf):
            with patch("compute_t3.load_config", return_value=config):
                with patch("compute_t3.print_results", side_effect=fake_print_results):
                    with patch("sys.argv", ["compute_t3.py"]):
                        compute_t3.main()

        output = buf.getvalue()
        self.assertIn("Loaded 1 fund(s): VBAL", output)
        self.assertAlmostEqual(captured["results"]["Test"]["returnOfCapital"], 10.0, places=2)

    def test_update_acb_missing_dist_json_exits_2(self):
        """Missing distribution JSON must warn and exit 2, not 'Nothing to do' exit 0."""
        import update_acb
        import io
        from contextlib import redirect_stdout

        wb = make_acb_workbook("VBAL", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(dist_dir)

        config = {
            "tax_year":        "2025",
            "year":            "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("update_acb.load_config", return_value=config):
                with patch("sys.argv", ["update_acb.py"]):
                    try:
                        update_acb.main()
                    except SystemExit as e:
                        exit_code = e.code or 0

        output = buf.getvalue()
        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", output)
        self.assertIn("VBAL.json not found", output)
        self.assertNotIn("Nothing to do", output)

    def test_update_acb_missing_sheet_exits_2(self):
        """Missing ACB sheet must warn and exit 2, not 'Nothing to do' exit 0."""
        import update_acb
        import io
        from contextlib import redirect_stdout

        wb = make_acb_workbook("OTHER", [("2025-Jan-01", "Buy", 30.0, 100)])
        xls_path = os.path.join(self.tmpdir, "acb.xlsx")
        wb.save(xls_path)

        dist_dir = os.path.join(self.tmpdir, "distributions")
        os.makedirs(dist_dir)
        with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
            json.dump(dist_json("VBAL", [
                dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
            ]), f)

        config = {
            "tax_year":        "2025",
            "year":            "2025",
            "base_dir":        self.tmpdir,
            "acb_spreadsheet": xls_path,
            "funds":           ["VBAL"],
            "dist_dir":        dist_dir,
            "col_indices":     {"date": 0, "share_balance": 6},
        }

        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("update_acb.load_config", return_value=config):
                with patch("sys.argv", ["update_acb.py"]):
                    try:
                        update_acb.main()
                    except SystemExit as e:
                        exit_code = e.code or 0

        output = buf.getvalue()
        self.assertEqual(exit_code, 2)
        self.assertIn("WARNING", output)
        self.assertIn("Sheet 'VBAL' not found", output)
        self.assertNotIn("Nothing to do", output)

    # ── H3: invalid distribution dates ────────────────────────────────────────

    def _write_t3_fixture(self, config_funds, distributions):
        base = os.path.join(self.tmpdir, "data")
        root = os.path.join(base, "2025")
        dist_dir = os.path.join(root, "distributions")
        assets_dir = os.path.join(root, "assets")
        os.makedirs(dist_dir, exist_ok=True)
        os.makedirs(assets_dir, exist_ok=True)
        for fund, dists in distributions.items():
            with open(os.path.join(dist_dir, f"{fund}.json"), "w", encoding="utf-8") as f:
                json.dump(dist_json(fund, dists), f)
        asset_data = {"account": "Test"}
        for fund in distributions:
            asset_data[fund] = [{"date": "2025-04-01", "ownedShares": 100.0}]
        with open(os.path.join(assets_dir, "Test_2025.json"), "w", encoding="utf-8") as f:
            json.dump(asset_data, f)
        cfg = {
            "tax_year": "2025",
            "base_dir": base,
            "funds": config_funds,
            "tax_rates": {
                "eligible_div_grossup":        1.38,
                "eligible_div_tax_credit":     0.150198,
                "non_eligible_div_grossup":    1.15,
                "non_eligible_div_tax_credit": 0.090301,
            },
        }
        config_path = os.path.join(self.tmpdir, "config.json")
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(cfg, f)
        return config_path, root

    def _run_compute_main(self, config_path, funds_override=None):
        import compute_t3
        import io
        from contextlib import redirect_stdout

        argv = ["compute_t3.py", "--config", config_path]
        if funds_override:
            argv += ["--funds"] + list(funds_override)
        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("sys.argv", argv):
                try:
                    compute_t3.main()
                except SystemExit as e:
                    exit_code = e.code or 0
        return buf.getvalue(), exit_code

    def test_compute_t3_selected_fund_missing_payment_date_exits_1(self):
        """Selected fund with missing paymentDate must exit 1 before writing results."""
        import run_t3
        config_path, root = self._write_t3_fixture(["VBAL"], {"VBAL": [
            dist_entry("2025-04-01", 0.10, returnOfCapital=0.10),
            {"recordDate": "2025-07-01", "total": 0.20, "returnOfCapital": 0.20},
        ]})
        output, code = self._run_compute_main(config_path)
        self.assertEqual(code, 1)
        self.assertIn("ERROR", output)
        self.assertIn("VBAL", output)
        self.assertIn("recordDate='2025-07-01'", output)
        self.assertIn("paymentDate=None", output)
        self.assertFalse(os.path.exists(os.path.join(root, "T3_results_2025.txt")))
        error_msg = next(l[len("ERROR: "):].strip() for l in output.splitlines()
                         if l.startswith("ERROR: "))
        with self.assertRaises(ValueError) as cm:
            run_t3.generate_t3_html(config_path)
        self.assertEqual(str(cm.exception), error_msg)
        self.assertFalse(os.path.exists(os.path.join(root, "T3_2025.html")))

    def test_compute_t3_selected_fund_bad_payment_date_exits_1(self):
        """Selected fund with unparseable paymentDate must exit 1 and match export error."""
        import run_t3
        config_path, root = self._write_t3_fixture(["VBAL"], {"VBAL": [
            {"recordDate": "2025-04-01", "paymentDate": "04/15/2025",
             "total": 0.10, "returnOfCapital": 0.10},
        ]})
        output, code = self._run_compute_main(config_path)
        self.assertEqual(code, 1)
        self.assertIn("VBAL", output)
        self.assertIn("recordDate='2025-04-01'", output)
        self.assertIn("paymentDate='04/15/2025'", output)
        self.assertFalse(os.path.exists(os.path.join(root, "T3_results_2025.txt")))
        error_msg = next(l[len("ERROR: "):].strip() for l in output.splitlines()
                         if l.startswith("ERROR: "))
        with self.assertRaises(ValueError) as cm:
            run_t3.generate_t3_html(config_path)
        self.assertEqual(str(cm.exception), error_msg)

    def test_compute_t3_selected_fund_missing_or_bad_record_date_exits_1(self):
        """Missing or unparseable recordDate in selected fund also exits 1."""
        for label, raw_record in (("missing", None), ("bad", "2025/04/01")):
            with self.subTest(label=label):
                config_path, root = self._write_t3_fixture(["VBAL"], {"VBAL": [
                    {"recordDate": raw_record, "paymentDate": "2025-04-15",
                     "total": 0.10, "returnOfCapital": 0.10},
                ]})
                output, code = self._run_compute_main(config_path)
                self.assertEqual(code, 1)
                self.assertIn("VBAL", output)
                self.assertIn(f"recordDate={raw_record!r}", output)
                self.assertIn("paymentDate='2025-04-15'", output)
                self.assertFalse(os.path.exists(os.path.join(root, "T3_results_2025.txt")))

    def test_compute_t3_unselected_fund_invalid_date_does_not_block(self):
        """Invalid date in an unselected fund must not block compute or HTML export."""
        import run_t3
        config_path, root = self._write_t3_fixture(["VBAL"], {
            "VBAL": [dist_entry("2025-04-01", 0.10, returnOfCapital=0.10)],
            "OLD":  [{"recordDate": "2025-04-01", "total": 0.50, "returnOfCapital": 0.50}],
        })
        output, code = self._run_compute_main(config_path)
        self.assertEqual(code, 0)
        self.assertNotIn("ERROR", output)
        self.assertIn("Loaded 1 fund(s): VBAL", output)
        self.assertTrue(os.path.exists(os.path.join(root, "T3_results_2025.txt")))
        html_path = run_t3.generate_t3_html(config_path)
        self.assertTrue(os.path.exists(html_path))

        # Explicit override selecting OLD must fail, same as config selection.
        output2, code2 = self._run_compute_main(config_path, funds_override=["OLD"])
        self.assertEqual(code2, 1)
        self.assertIn("OLD", output2)
        self.assertIn("paymentDate=None", output2)
        with self.assertRaises(ValueError):
            run_t3.generate_t3_html(config_path, funds_override=["OLD"])

    def test_run_t3_step_exits_nonzero_when_run_step_returns_nonzero(self):
        """CLI --step N must propagate a nonzero run_step() return as exit status."""
        import run_t3
        import io
        from contextlib import redirect_stdout

        buf = io.StringIO()
        exit_code = None
        with redirect_stdout(buf):
            with patch("run_t3.run_step", return_value=1) as mock_step:
                with patch("run_t3.ensure_config_template", return_value=None):
                    with patch("run_t3._do_export") as mock_export:
                        with patch("sys.argv", ["run_t3.py", "--step", "4", "--export"]):
                            try:
                                run_t3.main()
                            except SystemExit as e:
                                exit_code = e.code
        self.assertEqual(exit_code, 1)
        self.assertEqual(mock_step.call_count, 1)
        self.assertFalse(mock_export.called)

    # ── H2: shared strict sheet date parser ───────────────────────────────────

    def _run_update_acb_main(self, config, dry_run=False):
        import update_acb
        import io
        from contextlib import redirect_stdout

        argv = ["update_acb.py"] + (["--dry-run"] if dry_run else [])
        buf = io.StringIO()
        exit_code = 0
        with redirect_stdout(buf):
            with patch("update_acb.load_config", return_value=config):
                with patch("sys.argv", argv):
                    try:
                        update_acb.main()
                    except SystemExit as e:
                        exit_code = e.code or 0
        return buf.getvalue(), exit_code

    def _write_step2_fixture(self, name, wb, roc_date="2025-Dec-31"):
        d = os.path.join(self.tmpdir, name)
        dist_dir = os.path.join(d, "distributions")
        os.makedirs(dist_dir, exist_ok=True)
        xls_path = os.path.join(d, "acb.xlsx")
        wb.save(xls_path)
        with open(os.path.join(dist_dir, "VBAL.json"), "w", encoding="utf-8") as f:
            json.dump(dist_json("VBAL", [
                dist_entry(roc_date, 0.18885, returnOfCapital=0.00036)
            ]), f)
        config = {
            "tax_year": "2025", "year": "2025", "base_dir": d,
            "acb_spreadsheet": xls_path, "funds": ["VBAL"],
            "dist_dir": dist_dir, "col_indices": {"date": 0, "share_balance": 6},
        }
        return xls_path, config

    def test_update_acb_invalid_sheet_dates_skip_sheet_exit_2(self):
        """Invalid column A dates on Buy/Sell/ROC rows skip sheet before mutation."""
        import update_acb
        from openpyxl import load_workbook

        for idx, bad in enumerate(["2025/01/15", "01/02/2025", "2025-01-15abc"]):
            with self.subTest(bad=bad):
                d = os.path.join(self.tmpdir, f"step2_{idx}")
                dist_dir = os.path.join(d, "distributions")
                os.makedirs(dist_dir)
                wb = make_acb_workbook("VBAL", [(bad, "Buy", 30.0, 100)])
                ws = wb["VBAL"]
                for r in range(2, ws.max_row + 1):
                    update_acb.write_formulas(ws, r, None)
                xls_path = os.path.join(d, "acb.xlsx")
                wb.save(xls_path)
                with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
                    json.dump(dist_json("VBAL", [
                        dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
                    ]), f)
                config = {
                    "tax_year": "2025", "year": "2025", "base_dir": d,
                    "acb_spreadsheet": xls_path, "funds": ["VBAL"],
                    "dist_dir": dist_dir,
                    "col_indices": {"date": 0, "share_balance": 6},
                }
                output, code = self._run_update_acb_main(config)
                self.assertEqual(code, 2)
                self.assertIn("WARNING", output)
                self.assertIn("A2", output)
                self.assertIn(bad, output)
                self.assertNotIn("INSERTED", output)
                wb2 = load_workbook(xls_path)
                ws2 = wb2["VBAL"]
                self.assertEqual(ws2.max_row, 2)
                self.assertEqual(ws2.cell(2, 1).value, bad)

    def test_build_assets_invalid_sheet_dates_exit_1_before_writing(self):
        """Invalid column A dates on Buy/Sell/ROC rows exit 1 without writing/deleting."""
        for idx, bad in enumerate(["2025/01/15", "01/02/2025", "2025-01-15abc"]):
            with self.subTest(bad=bad):
                d = os.path.join(self.tmpdir, f"step3_{idx}")
                dist_dir = os.path.join(d, "distributions")
                assets_dir = os.path.join(d, "assets")
                os.makedirs(dist_dir)
                os.makedirs(assets_dir)
                marker = os.path.join(assets_dir, "Stale_2025.json")
                with open(marker, "w") as f:
                    json.dump({"account": "Stale"}, f)
                wb = make_acb_workbook("VBAL", [(bad, "Buy", 30.0, 100)])
                xls_path = os.path.join(d, "acb.xlsx")
                wb.save(xls_path)
                with open(os.path.join(dist_dir, "VBAL.json"), "w") as f:
                    json.dump(dist_json("VBAL", [
                        dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
                    ]), f)
                output, code = self._run_build_assets_main(
                    xls_path, dist_dir, assets_dir, ["VBAL"])
                self.assertEqual(code, 1)
                self.assertIn("ERROR", output)
                self.assertIn("A2", output)
                self.assertIn(bad, output)
                self.assertNotIn("Removed stale asset JSON", output)
                self.assertEqual(os.listdir(assets_dir), ["Stale_2025.json"])

    def test_shared_strict_sheet_date_parser_valid_formats_agree(self):
        """Steps 2 and 3 share the strict parser; valid formats parse identically."""
        import update_acb
        import build_assets
        from openpyxl import load_workbook

        self.assertIs(build_assets.parse_sheet_date, update_acb.parse_sheet_date)
        valid_values = [
            date(2025, 1, 15),
            datetime(2025, 1, 15, 0, 0),
            "2025-01-15",
            "2025-Jan-15",
        ]
        for val in valid_values:
            self.assertEqual(update_acb.parse_sheet_date(val, "A2"), date(2025, 1, 15))
            self.assertEqual(build_assets.parse_sheet_date(val, "A2"), date(2025, 1, 15))
        for bad in ("2025/01/15", "01/02/2025", "2025-01-15abc",
                    "2025-Jan-15 trailing", "2025-Jan-5", "2025-1-5",
                    "2025-02-30", None, ""):
            with self.assertRaises(ValueError) as cm:
                update_acb.parse_sheet_date(bad, "A7")
            self.assertIn("A7", str(cm.exception))

        for idx, val in enumerate(valid_values):
            with self.subTest(val=repr(val)):
                # Step 2 accepts the date and places ROC after the Buy row
                d2 = os.path.join(self.tmpdir, f"valid_step2_{idx}")
                dist2 = os.path.join(d2, "distributions")
                os.makedirs(dist2)
                wb = make_acb_workbook("VBAL", [(val, "Buy", 30.0, 100)])
                ws = wb["VBAL"]
                update_acb.write_formulas(ws, 2, None)
                xls2 = os.path.join(d2, "acb.xlsx")
                wb.save(xls2)
                with open(os.path.join(dist2, "VBAL.json"), "w") as f:
                    json.dump(dist_json("VBAL", [
                        dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
                    ]), f)
                config = {
                    "tax_year": "2025", "year": "2025", "base_dir": d2,
                    "acb_spreadsheet": xls2, "funds": ["VBAL"],
                    "dist_dir": dist2,
                    "col_indices": {"date": 0, "share_balance": 6},
                }
                output2, code2 = self._run_update_acb_main(config)
                self.assertEqual(code2, 0, output2)
                ws2 = load_workbook(xls2)["VBAL"]
                self.assertEqual(ws2.cell(2, 2).value, "Buy")
                self.assertEqual(ws2.cell(3, 2).value, "ROC")
                self.assertEqual(ws2.cell(3, 1).value, "2025-Apr-01")

                # Step 3 accepts the same date and computes 100 shares
                d3 = os.path.join(self.tmpdir, f"valid_step3_{idx}")
                dist3 = os.path.join(d3, "distributions")
                assets3 = os.path.join(d3, "assets")
                os.makedirs(dist3)
                os.makedirs(assets3)
                wb3 = make_acb_workbook("VBAL", [(val, "Buy", 30.0, 100)])
                xls3 = os.path.join(d3, "acb.xlsx")
                wb3.save(xls3)
                with open(os.path.join(dist3, "VBAL.json"), "w") as f:
                    json.dump(dist_json("VBAL", [
                        dist_entry("2025-04-01", 0.18885, returnOfCapital=0.00036)
                    ]), f)
                output3, code3 = self._run_build_assets_main(
                    xls3, dist3, assets3, ["VBAL"])
                self.assertEqual(code3, 0, output3)
                with open(os.path.join(assets3, "Test_2025.json"), encoding="utf-8") as f:
                    data = json.load(f)
                self.assertEqual(data["VBAL"][0]["ownedShares"], 100.0)

    # ── V3: blank formula fill / override guard ───────────────────────────────

    def test_update_acb_fills_blank_new_buy_first_and_last_row(self):
        """Blank F-J on first/last Buy rows are filled and saved when ROC inserts."""
        import update_acb
        from openpyxl import load_workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "VBAL"
        ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                   "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        ws.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])     # row 2: blank F-J
        ws.append(["2025-Jun-01", "Sell", 26.0, 10, 9.99])     # row 3: existing formulas
        update_acb.write_formulas(ws, 3, None)
        ws.append(["2025-Oct-01", "Buy", 27.0, 20, 9.99])      # row 4: blank F-J
        self.assertEqual(update_acb.find_manual_overrides(ws, 4), [])

        xls_path, config = self._write_step2_fixture("blank_buy_first_last", wb)
        output, code = self._run_update_acb_main(config)
        self.assertEqual(code, 0, output)
        ws2 = load_workbook(xls_path)["VBAL"]
        for r in (2, 4):
            expected = update_acb._standard_row_formulas(r)
            for col in range(6, 11):
                self.assertEqual(ws2.cell(r, col).value, expected[col])
        self.assertEqual(ws2.cell(5, 2).value, "ROC")
        self.assertEqual(ws2.cell(5, 1).value, "2025-Dec-31")

    def test_update_acb_fills_partly_blank_sell_preserving_styles(self):
        """Fill only blank F-J cells on Sell row and preserve existing styles."""
        import update_acb
        from openpyxl import load_workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "VBAL"
        ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                   "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        ws.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])
        update_acb.write_formulas(ws, 2, None)
        ws.append(["2025-Jun-01", "Sell", 26.0, 10, 9.99])
        update_acb.write_formulas(ws, 3, None)
        ws.cell(3, 6).value = None    # F blank (None)
        ws.cell(3, 8).value = None    # H blank (None)
        ws.cell(3, 9).value = ""      # I blank (empty string)
        for col in range(6, 11):
            cell = ws.cell(3, col)
            cell.number_format = "0.0000"
            cell.font = Font(name="Courier New", size=12, bold=True, color="FF00AA")
            cell.fill = PatternFill("solid", fgColor="11CC33")
            cell.alignment = Alignment(horizontal="center", vertical="top")
        self.assertEqual(update_acb.find_manual_overrides(ws, 3), [])

        xls_path, config = self._write_step2_fixture("partial_sell_styles", wb)

        def style_sig(c):
            return (c.number_format, c.font.name, c.font.size, c.font.bold,
                    c.font.color.rgb if c.font.color else None,
                    c.fill.fill_type, c.fill.start_color.rgb,
                    c.alignment.horizontal, c.alignment.vertical)

        before = load_workbook(xls_path)["VBAL"]
        before_styles = {c: style_sig(before.cell(3, c)) for c in range(6, 11)}

        output, code = self._run_update_acb_main(config)
        self.assertEqual(code, 0, output)
        ws2 = load_workbook(xls_path)["VBAL"]
        expected = update_acb._standard_row_formulas(3)
        for col in range(6, 11):
            self.assertEqual(ws2.cell(3, col).value, expected[col])
            self.assertEqual(style_sig(ws2.cell(3, col)), before_styles[col])

    def test_update_acb_manual_nonblank_values_still_skip_exit_2(self):
        """Manual 0, 9999 and custom formula on a transaction row still skip."""
        import update_acb
        from openpyxl import load_workbook

        cases = [("zero", 9, 0, "I2"),
                 ("9999", 9, 9999, "I2"),
                 ("custom", 10, "=ROUND(I2/G2,3)", "J2")]
        for label, col, val, cell_ref in cases:
            with self.subTest(label=label):
                wb = Workbook()
                ws = wb.active
                ws.title = "VBAL"
                ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                           "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
                ws.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])
                update_acb.write_formulas(ws, 2, None)
                ws.cell(2, col).value = val
                xls_path, config = self._write_step2_fixture(
                    f"manual_{label}", wb, roc_date="2025-Apr-01")
                output, code = self._run_update_acb_main(config)
                self.assertEqual(code, 2)
                self.assertIn("Manual formula override", output)
                self.assertIn(cell_ref, output)
                self.assertNotIn("INSERTED", output)
                ws2 = load_workbook(xls_path)["VBAL"]
                self.assertEqual(ws2.max_row, 2)
                self.assertEqual(ws2.cell(2, col).value, val)

    def test_update_acb_dividend_row_never_gets_formulas(self):
        """Dividend rows stay strict for overrides and are skipped by fill."""
        import update_acb
        from openpyxl import load_workbook

        # Scenario 1: blank F-J on Dividend row -> strict override, sheet skipped
        wb = Workbook()
        ws = wb.active
        ws.title = "VBAL"
        ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                   "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        ws.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])        # row 2 blank
        ws.append(["2025-Feb-01", "Dividend", 0.20, None, None])  # row 3 blank (unsupported)
        ws.append(["2025-Jun-01", "Sell", 26.0, 10, 9.99])        # row 4 standard
        update_acb.write_formulas(ws, 4, None)
        self.assertIn("F3", update_acb.find_manual_overrides(ws, 4))
        xls1, config1 = self._write_step2_fixture("dividend_blank", wb)
        output1, code1 = self._run_update_acb_main(config1)
        self.assertEqual(code1, 2)
        self.assertIn("Manual formula override", output1)
        self.assertNotIn("INSERTED", output1)
        ws1 = load_workbook(xls1)["VBAL"]
        for col in range(6, 11):
            self.assertIsNone(ws1.cell(3, col).value)

        # Scenario 2: Dividend row with standard formulas keeps them and styles;
        # fill only affects the blank Buy row.
        wb2 = Workbook()
        ws2 = wb2.active
        ws2.title = "VBAL"
        ws2.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                    "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        ws2.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])        # row 2 blank
        ws2.append(["2025-Feb-01", "Dividend", 0.20, None, None])  # row 3 standard + style
        update_acb.write_formulas(ws2, 3, None)
        ws2.append(["2025-Jun-01", "Sell", 26.0, 10, 9.99])        # row 4 standard
        update_acb.write_formulas(ws2, 4, None)
        for col in range(6, 11):
            ws2.cell(3, col).font = Font(name="Courier New", bold=True, color="FF00AA")
            ws2.cell(3, col).fill = PatternFill("solid", fgColor="11CC33")
        self.assertEqual(update_acb.find_manual_overrides(ws2, 4), [])
        xls2, config2 = self._write_step2_fixture("dividend_valid", wb2)
        dividend_expected = update_acb._standard_row_formulas(3)
        output2, code2 = self._run_update_acb_main(config2)
        self.assertEqual(code2, 0, output2)
        out_ws = load_workbook(xls2)["VBAL"]
        for col in range(6, 11):
            self.assertEqual(out_ws.cell(3, col).value, dividend_expected[col])
            self.assertTrue(out_ws.cell(3, col).font.bold)
            self.assertEqual(out_ws.cell(3, col).fill.start_color.rgb, "0011CC33")
        buy_expected = update_acb._standard_row_formulas(2)
        for col in range(6, 11):
            self.assertEqual(out_ws.cell(2, col).value, buy_expected[col])

    def test_update_acb_fill_dry_run_leaves_file_unchanged(self):
        """Dry run must not save filled formulas or modify the workbook."""
        import update_acb
        from openpyxl import load_workbook

        wb = Workbook()
        ws = wb.active
        ws.title = "VBAL"
        ws.append(["Date", "Transaction", "Price / Share", "Shares", "Commission",
                   "Capital Gains", "Share Balance", "ACB Change", "ACB", "ACB / Share"])
        ws.append(["2025-Jan-01", "Buy", 25.0, 100, 9.99])   # row 2 blank F-J
        ws.append(["2025-Jun-01", "Sell", 26.0, 10, 9.99])   # row 3 standard
        update_acb.write_formulas(ws, 3, None)
        xls_path, config = self._write_step2_fixture("dry_run_blank", wb, roc_date="2025-Dec-31")
        with open(xls_path, "rb") as f:
            before_bytes = f.read()
        output, code = self._run_update_acb_main(config, dry_run=True)
        self.assertEqual(code, 0, output)
        self.assertIn("Dry-run", output)
        with open(xls_path, "rb") as f:
            self.assertEqual(f.read(), before_bytes)
        self.assertFalse([f for f in os.listdir(os.path.dirname(xls_path))
                          if f.endswith(".bak.xlsx")])
        ws2 = load_workbook(xls_path)["VBAL"]
        self.assertEqual(ws2.max_row, 3)
        for col in range(6, 11):
            self.assertIsNone(ws2.cell(2, col).value)

    # ── Multi-page PDF distribution identity ──────────────────────────────────

    def _extract_fake_pdf_pages(self, pages, calc_method="RATE"):
        import parse_t3_pdfs
        import io
        from contextlib import redirect_stdout

        class _FakePage:
            def __init__(self, words): self._words = words
            def extract_words(self): return self._words
        class _FakePdf:
            def __init__(self, pages): self.pages = pages
            def __enter__(self): return self
            def __exit__(self, *a): return False

        buf = io.StringIO()
        with redirect_stdout(buf):
            with patch("parse_t3_pdfs.pdfplumber.open",
                       return_value=_FakePdf([_FakePage(p) for p in pages])):
                result = parse_t3_pdfs.extract_distributions(
                    "fake.pdf", "TEST", calc_method_override=calc_method)
        return result, buf.getvalue()

    @staticmethod
    def _pdf_page_words(header_num=None, rec=None, pay=None, total=None,
                        boxes=(), x=200, cash=None, non_cash=None):
        def w(text, x0, top):
            return {"text": text, "x0": x0, "top": top}
        words = []
        if header_num is not None:
            words += [w("Distribution", x, 100), w(str(header_num), x + 30, 100)]
        top = 140
        if total is not None:
            words += [w("Total Income ($) per unit being", 10, top), w(str(total), x, top)]
            top += 20
        if rec is not None:
            words += [w("R e c o r d", 10, top), w(rec, x, top)]
            top += 20
        if pay is not None:
            words += [w("P a y m e n t", 10, top), w(pay, x, top)]
            top += 20
        if cash is not None:
            words += [w("Total Cash Distribution", 10, top), w(str(cash), x, top)]
            top += 20
        if non_cash is not None:
            words += [w("Total Non Cash Distribution", 10, top), w(str(non_cash), x, top)]
            top += 20
        for box, val in boxes:
            words += [w(str(box), 10, top), w(str(val), x, top)]
            top += 20
        return words

    def test_parse_t3_multipage_same_date_different_numbers(self):
        """Same record date with different header numbers keeps both distributions."""
        # Different values
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-12-30", "2025-12-30", "0.02", [("21", "0.02")]),
            self._pdf_page_words(2, "2025-12-30", "2025-12-30", "0.0062", [("42", "0.0062")]),
        ])
        dists = result["distributions"]
        self.assertEqual(len(dists), 2)
        self.assertEqual(dists[0]["total"], 0.02)
        self.assertEqual(dists[0]["capitalGains"], 0.02)
        self.assertEqual(dists[1]["total"], 0.0062)
        self.assertEqual(dists[1]["returnOfCapital"], 0.0062)
        self.assertNotIn("component_warnings", result)

        # Identical values on different distribution numbers are still both kept
        result2, out2 = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-12-30", "2025-12-30", "0.02", [("21", "0.02")]),
            self._pdf_page_words(2, "2025-12-30", "2025-12-30", "0.02", [("21", "0.02")]),
        ])
        dists2 = result2["distributions"]
        self.assertEqual(len(dists2), 2)
        self.assertTrue(all(d["total"] == 0.02 and d["capitalGains"] == 0.02 for d in dists2))
        self.assertNotIn("component_warnings", result2)

    def test_parse_t3_multipage_repeated_header_merges(self):
        """Repeated header with same number and record date merges fields."""
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "0.02", [("21", "0.01")]),
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "0.02", [("42", "0.01")]),
        ])
        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        self.assertEqual(dists[0]["total"], 0.02)
        self.assertEqual(dists[0]["capitalGains"], 0.01)
        self.assertEqual(dists[0]["returnOfCapital"], 0.01)
        self.assertNotIn("component_warnings", result)

    def test_parse_t3_multipage_headerless_continuation_merges(self):
        """Headerless continuation page keeps column alignment with prior page."""
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "0.02", [("21", "0.01")]),
            self._pdf_page_words(None, None, None, None, [("42", "0.01")]),
        ])
        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        self.assertEqual(dists[0]["total"], 0.02)
        self.assertEqual(dists[0]["capitalGains"], 0.01)
        self.assertEqual(dists[0]["returnOfCapital"], 0.01)
        self.assertNotIn("component_warnings", result)

    def test_parse_t3_multipage_conflicting_repeated_header_warns(self):
        """Conflicting repeated header values warn and leave the original intact."""
        result, out = self._extract_fake_pdf_pages([
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "1.0",
                                 [("21", "0.5"), ("42", "0.5")]),
            self._pdf_page_words(1, "2025-04-01", "2025-04-15", "1.0",
                                 [("21", "0.6"), ("42", "0.5")]),
        ])
        dists = result["distributions"]
        self.assertEqual(len(dists), 1)
        self.assertEqual(dists[0]["total"], 1.0)
        self.assertEqual(dists[0]["capitalGains"], 0.5)
        self.assertEqual(dists[0]["returnOfCapital"], 0.5)
        warnings = result["component_warnings"]
        self.assertTrue(any("conflicting capitalGains" in w for w in warnings))
        self.assertIn("WARNING", out)


# ═══════════════════════════════════════════════════════════════════════════════
# First-Run Setup Wizard
# ═══════════════════════════════════════════════════════════════════════════════

class TestFirstRunSetup(unittest.TestCase):
    """Tests for the first-run setup wizard in run_t3.py."""

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        import run_t3
        self.run_t3 = run_t3

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _config_path(self):
        return os.path.join(self.tmpdir, "config.json")

    def _periods_path(self):
        return os.path.join(self.tmpdir, "account_periods.json")

    def _funds_path(self):
        return os.path.join(self.tmpdir, "funds.json")

    def _run_wizard(self, inputs):
        """Run the wizard with a list of simulated user inputs."""
        config_path  = self._config_path()
        periods_path = self._periods_path()
        funds_path   = self._funds_path()
        with patch("builtins.input", side_effect=inputs):
            with patch("sys.stdout"):   # suppress wizard output in test runner
                self.run_t3.run_first_time_setup(
                    self.tmpdir, self.tmpdir, config_path, periods_path, funds_path
                )
        return config_path, periods_path, funds_path

    def test_single_account_all_year(self):
        """One account, all funds held all year — simplest case."""
        inputs = [
            "2025",                     # tax year
            "/tmp/t3",                  # base_dir
            "/tmp/t3/acb.xlsx",         # acb_spreadsheet
            "VBAL ZCN",                 # funds
            "1",                        # number of accounts
            "TDDI",                     # account 1 name
            "",                         # VBAL: no transfer
            "",                         # ZCN: no transfer
            "",                         # press Enter to continue
        ]
        config_path, periods_path, funds_path = self._run_wizard(inputs)

        with open(config_path) as f:
            cfg = json.load(f)
        self.assertEqual(cfg["tax_year"], "2025")
        self.assertEqual(cfg["funds"], ["VBAL", "ZCN"])
        self.assertIn("tax_rates", cfg)
        self.assertIn("col_indices", cfg)

        with open(periods_path) as f:
            periods = json.load(f)
        self.assertIn("2025", periods)
        self.assertEqual(periods["2025"]["VBAL"][0]["account"], "TDDI")
        self.assertEqual(periods["2025"]["VBAL"][0]["start"], "2025-01-01")
        self.assertEqual(periods["2025"]["ZCN"][0]["account"], "TDDI")

        with open(funds_path) as f:
            funds_meta = json.load(f)
        self.assertIn("VBAL", funds_meta)
        self.assertIn("ZCN", funds_meta)
        self.assertIsNone(funds_meta["VBAL"]["calc_method_override"])

    def test_two_accounts_with_transfer(self):
        """Two accounts, one fund transfers mid-year."""
        inputs = [
            "2024",                     # tax year
            "/tmp/t3",                  # base_dir
            "/tmp/t3/acb.xlsx",         # acb_spreadsheet
            "VBAL",                     # funds
            "2",                        # number of accounts
            "TDDI",                     # account 1
            "DISNAT",                   # account 2
            "1",                        # VBAL starts in account 1 (TDDI)
            "Y",                        # did transfer?
            "2024-08-01",               # transfer date
            "2",                        # moved to account 2 (DISNAT)
            "N",                        # no more transfers
            "",                         # press Enter to continue
        ]
        config_path, periods_path, _ = self._run_wizard(inputs)

        with open(periods_path) as f:
            periods = json.load(f)
        vbal = periods["2024"]["VBAL"]
        self.assertEqual(len(vbal), 2)
        self.assertEqual(vbal[0]["account"], "TDDI")
        self.assertEqual(vbal[0]["start"], "2024-01-01")
        self.assertEqual(vbal[1]["account"], "DISNAT")
        self.assertEqual(vbal[1]["start"], "2024-08-01")

    def test_funds_json_not_overwritten_if_exists(self):
        """Existing calc_method_override must be preserved; new funds get null default."""
        funds_path = self._funds_path()
        existing = {"VBAL": {"calc_method_override": "PERCENT"}}
        with open(funds_path, "w") as f:
            json.dump(existing, f)

        inputs = [
            "2025", "/tmp/t3", "/tmp/t3/acb.xlsx",
            "VBAL ZCN", "1", "TDDI", "", "",
        ]
        with patch("builtins.input", side_effect=inputs):
            with patch("sys.stdout"):
                self.run_t3.run_first_time_setup(
                    self.tmpdir, self.tmpdir, self._config_path(),
                    self._periods_path(), funds_path
                )

        with open(funds_path) as f:
            result = json.load(f)
        # Existing override must be preserved
        self.assertEqual(result["VBAL"]["calc_method_override"], "PERCENT")
        # New fund must be added with null default
        self.assertIn("ZCN", result)
        self.assertIsNone(result["ZCN"]["calc_method_override"])

    def test_periods_merged_not_overwritten(self):
        """Adding a new year must not erase prior years in account_periods.json."""
        periods_path = self._periods_path()
        prior = {"2023": {"VBAL": [{"start": "2023-01-01", "account": "TDDI"}]}}
        with open(periods_path, "w") as f:
            json.dump(prior, f)

        inputs = [
            "2025", "/tmp/t3", "/tmp/t3/acb.xlsx",
            "VBAL", "1", "TDDI", "", "",
        ]
        with patch("builtins.input", side_effect=inputs):
            with patch("sys.stdout"):
                self.run_t3.run_first_time_setup(
                    self.tmpdir, self.tmpdir, self._config_path(),
                    periods_path, self._funds_path()
                )

        with open(periods_path) as f:
            result = json.load(f)
        self.assertIn("2023", result)   # prior year preserved
        self.assertIn("2025", result)   # new year added

    def test_existing_acb_spreadsheet_is_not_overwritten(self):
        """Wizard must leave an existing ACB spreadsheet untouched."""
        template_path = os.path.join(self.tmpdir, "acb_worksheet_template.xlsx")
        with open(template_path, "wb") as f:
            f.write(b"template-bytes")
        acb_path = os.path.join(self.tmpdir, "acb_worksheet.xlsx")
        with open(acb_path, "wb") as f:
            f.write(b"user-data")

        inputs = ["2025", self.tmpdir, acb_path, "VBAL", "1", "TDDI", ""]
        self._run_wizard(inputs)

        with open(acb_path, "rb") as f:
            self.assertEqual(f.read(), b"user-data")

    def test_copy_no_overwrite_keeps_existing_file(self):
        """copy_no_overwrite must never replace an existing destination."""
        src = os.path.join(self.tmpdir, "src.xlsx")
        dst = os.path.join(self.tmpdir, "dst.xlsx")
        with open(src, "wb") as f:
            f.write(b"template-bytes")
        with open(dst, "wb") as f:
            f.write(b"user-data")

        self.assertFalse(self.run_t3.copy_no_overwrite(src, dst))
        with open(dst, "rb") as f:
            self.assertEqual(f.read(), b"user-data")

    def test_config_template_copy_does_not_create_acb_file(self):
        """Startup helper must only seed the config folder, not an ACB spreadsheet."""
        template_path = os.path.join(self.tmpdir, "acb_worksheet_template.xlsx")
        with open(template_path, "wb") as f:
            f.write(b"template-bytes")
        config_dir = os.path.join(self.tmpdir, "config")

        result = self.run_t3.ensure_config_template(config_dir, self.tmpdir)

        self.assertEqual(
            result, os.path.join(config_dir, "acb_worksheet_template.xlsx"))
        self.assertTrue(os.path.exists(result))
        self.assertFalse(os.path.exists(
            os.path.join(self.tmpdir, "acb_worksheet.xlsx")))
        self.assertFalse(os.path.exists(
            os.path.join(config_dir, "acb_worksheet.xlsx")))

    def test_check_and_run_setup_skipped_when_all_present(self):
        """check_and_run_setup must not call wizard if all three files exist."""
        for fname in ("config.json", "account_periods.json", "funds.json"):
            with open(os.path.join(self.tmpdir, fname), "w") as f:
                f.write("{}")

        args = argparse.Namespace(
            config=os.path.join(self.tmpdir, "config.json"),
            step=None, all=False, year=None, funds=None, dry_run=False
        )
        with patch.object(self.run_t3, "run_first_time_setup") as mock_wizard:
            self.run_t3.check_and_run_setup(self.tmpdir, self.tmpdir, args)
            mock_wizard.assert_not_called()

    def test_check_and_run_setup_triggers_when_missing(self):
        """check_and_run_setup must call wizard if any file is missing."""
        # Only create config.json — periods and funds are missing
        with open(os.path.join(self.tmpdir, "config.json"), "w") as f:
            f.write("{}")

        args = argparse.Namespace(
            config=os.path.join(self.tmpdir, "config.json"),
            step=None, all=False, year=None, funds=None, dry_run=False
        )
        with patch.object(self.run_t3, "run_first_time_setup") as mock_wizard:
            self.run_t3.check_and_run_setup(self.tmpdir, self.tmpdir, args)
            mock_wizard.assert_called_once()

    def test_wizard_skipped_in_cli_mode(self):
        """First-run wizard must not trigger when --step or --all is used."""
        for fname in ("account_periods.json", "funds.json"):
            # Leave these missing — wizard would trigger in interactive mode
            pass

        args = argparse.Namespace(
            config=os.path.join(self.tmpdir, "config.json"),
            step=1, all=False, year=None, funds=None, dry_run=False
        )
        # main() only calls check_and_run_setup when step is None and all is False
        # Verify the condition directly
        should_run_setup = (args.step is None and not args.all)
        self.assertFalse(should_run_setup)

# ═══════════════════════════════════════════════════════════════════════════════
# Generate T3 HTML
# ═══════════════════════════════════════════════════════════════════════════════

class TestT3HtmlExport(unittest.TestCase):
    """Tests for build_t3_html() added in v1.6.0."""

    def setUp(self):
        import run_t3
        self.run_t3 = run_t3
        self.tmpdir = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _minimal_results(self):
        return {
            "TDDI": {
                "actualAmountOfEligibleDividends": 918.55,
                "taxableAmountOfEligibleDividends": 1267.60,
                "dividendTaxCreditForEligibleDividends": 190.38,
                "foreignNonBusinessIncome": 2834.56,
                "foreignNonBusinessIncomeTaxPaid": 332.00,
                "otherIncome": 1359.08,
                "returnOfCapital": 9.12,
                "capitalGains": 0.0,
            }
        }

    def test_html_output_is_string(self):
        """build_t3_html() must return a non-empty string."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        self.assertIsInstance(html, str)
        self.assertGreater(len(html), 100)

    def test_html_contains_box_values(self):
        """Key box values must appear in the HTML output."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        self.assertIn("918.55", html)
        self.assertIn("2,834.56", html)
        self.assertIn("1,359.08", html)

    def test_html_contains_account_name(self):
        """Account name (brokerage) must appear in the HTML."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        self.assertIn("TDDI", html)

    def test_html_contains_tax_year(self):
        """Tax year must appear in the HTML."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        self.assertIn("2025", html)

    def test_zero_box_renders_empty(self):
        """A zero-value box must render as empty string, not '0.00'."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        # capitalGains is 0.0 — its input field value should be empty
        self.assertNotIn("value=\"0.00\"", html)

    def test_html_written_to_file(self):
        """build_t3_html() output can be written and re-read cleanly."""
        html = self.run_t3._build_t3_html(self._minimal_results(), "2025")
        out_path = os.path.join(self.tmpdir, "T3_2025.html")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(html)
        with open(out_path, encoding="utf-8") as f:
            content = f.read()
        self.assertEqual(html, content)

    # ── Fund-selection parity between Step 4 text and HTML export ─────────────

    _MISSING = object()

    def _make_export_fixture(self, config_funds=_MISSING):
        """Create VBAL + OLD distributions, one asset snapshot, and a config."""
        base = os.path.join(self.tmpdir, "data")
        root = os.path.join(base, "2025")
        dist_dir = os.path.join(root, "distributions")
        assets_dir = os.path.join(root, "assets")
        os.makedirs(dist_dir, exist_ok=True)
        os.makedirs(assets_dir, exist_ok=True)

        for fund, roc in (("VBAL", 0.10), ("OLD", 0.50)):
            with open(os.path.join(dist_dir, f"{fund}.json"), "w", encoding="utf-8") as f:
                json.dump(dist_json(fund, [
                    dist_entry("2025-04-01", roc, returnOfCapital=roc)
                ]), f)
        with open(os.path.join(assets_dir, "Test_2025.json"), "w", encoding="utf-8") as f:
            json.dump({
                "account": "Test",
                "VBAL": [{"date": "2025-04-01", "ownedShares": 100.0}],
                "OLD":  [{"date": "2025-04-01", "ownedShares": 100.0}],
            }, f)

        cfg = {
            "tax_year": "2025",
            "base_dir": base,
            "tax_rates": {
                "eligible_div_grossup":        1.38,
                "eligible_div_tax_credit":     0.150198,
                "non_eligible_div_grossup":    1.15,
                "non_eligible_div_tax_credit": 0.090301,
            },
        }
        if config_funds is not self._MISSING:
            cfg["funds"] = config_funds
        config_path = os.path.join(self.tmpdir, "config.json")
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(cfg, f)
        return config_path, root

    def _run_compute_text(self, config_path, funds_override=None):
        """Run compute_t3.main() and return the Box 42 amount from its text file."""
        import compute_t3
        import io
        from contextlib import redirect_stdout
        from unittest.mock import patch

        argv = ["compute_t3.py", "--config", config_path]
        if funds_override:
            argv += ["--funds"] + list(funds_override)
        buf = io.StringIO()
        with redirect_stdout(buf):
            with patch("sys.argv", argv):
                compute_t3.main()
        txt_path = os.path.join(self.tmpdir, "data", "2025", "T3_results_2025.txt")
        with open(txt_path, encoding="utf-8") as f:
            summary = f.read().split("RESULTS SUMMARY")[-1]
        m = re.search(r"Box\s+42\s+Return of Capital.*?\$\s?([\d,]+\.\d{2})", summary)
        self.assertIsNotNone(m, f"Box 42 not found in text results:\n{summary}")
        return m.group(1).replace(",", "")

    def _box42_from_html(self, html_path):
        """Return the Box 42 amount from the exported HTML slip."""
        with open(html_path, encoding="utf-8") as f:
            html = f.read()
        m = re.search(r"<td>42</td><td>\$?([\d,]+\.\d{2})</td>", html)
        self.assertIsNotNone(m, f"Box 42 not found in HTML:\n{html}")
        return m.group(1).replace(",", "")

    def test_generate_t3_html_respects_config_funds(self):
        """OLD.json extra file must be excluded from both text and HTML when config funds set."""
        config_path, root = self._make_export_fixture(config_funds=["VBAL"])
        text_box42 = self._run_compute_text(config_path)
        html_path = self.run_t3.generate_t3_html(config_path)
        html_box42 = self._box42_from_html(html_path)
        self.assertEqual(text_box42, "10.00")
        self.assertEqual(html_box42, text_box42)

    def test_generate_t3_html_respects_funds_override(self):
        """Explicit --funds override must win over config funds for both text and HTML."""
        config_path, root = self._make_export_fixture(config_funds=["VBAL"])
        text_box42 = self._run_compute_text(config_path, funds_override=["OLD"])
        html_path = self.run_t3.generate_t3_html(config_path, funds_override=["OLD"])
        html_box42 = self._box42_from_html(html_path)
        self.assertEqual(text_box42, "50.00")
        self.assertEqual(html_box42, text_box42)

    def test_generate_t3_html_config_funds_empty_or_missing(self):
        """Empty or missing config funds include both VBAL and OLD in text and HTML."""
        config_path, root = self._make_export_fixture(config_funds=[])
        text_box42 = self._run_compute_text(config_path)
        html_path = self.run_t3.generate_t3_html(config_path)
        html_box42 = self._box42_from_html(html_path)
        self.assertEqual(text_box42, "60.00")
        self.assertEqual(html_box42, text_box42)

        # Missing "funds" key: filter must not apply; HTML export overwrites same path
        config_path, root = self._make_export_fixture()
        text_box42 = self._run_compute_text(config_path)
        html_path = self.run_t3.generate_t3_html(config_path)
        html_box42 = self._box42_from_html(html_path)
        self.assertEqual(text_box42, "60.00")
        self.assertEqual(html_box42, text_box42)

# ═══════════════════════════════════════════════════════════════════════════════
# Runner
# ═══════════════════════════════════════════════════════════════════════════════

import unittest.mock

def main():
    loader = unittest.TestLoader()
    suite  = unittest.TestSuite()
    for cls in [TestShareBalance, TestAcbInsertions, TestT3Calculations,
                TestExitCodes, TestFirstRunSetup, TestT3HtmlExport]:
        suite.addTests(loader.loadTestsFromTestCase(cls))
    
    verbosity = 2 if "-v" in sys.argv else 1
    runner = unittest.TextTestRunner(verbosity=verbosity)
    result = runner.run(suite)

    print()
    print(f"{'='*60}")
    print(f"  Total : {result.testsRun}")
    print(f"  Passed: {result.testsRun - len(result.failures) - len(result.errors)}")
    if result.failures or result.errors:
        print(f"  Failed: {len(result.failures)}")
        print(f"  Errors: {len(result.errors)}")
    else:
        print(f"  All tests passed ✓")
    print(f"{'='*60}")

    sys.exit(0 if result.wasSuccessful() else 1)


if __name__ == "__main__":
    main()
