"""Regression tests for three bugs found on a real FY 2025-26 working file.

Run:  python -m unittest discover -s tests -v
Synthetic workbooks only (no client data). Needs openpyxl.
"""
import sys
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import gstr9_9c_to_json as conv  # noqa: E402


class TestFinancialYearPeriod(unittest.TestCase):
    """Bug 1: '2025-2026' parsed as '2025-20', and fp built from the wrong
    digits (utility: '03' + Left(FY,2) + Right(FY,2) -> '032026')."""

    def test_normalize_fy_variants(self):
        for raw in ("2025-26", "2025-2026", "FY2025-26", "2025–26", "2025 - 2026",
                    "Financial Year: 2025-2026"):
            self.assertEqual(conv.normalize_fy(raw), "2025-26", raw)

    def test_rejects_non_consecutive_years(self):
        self.assertIsNone(conv.normalize_fy("2025-2027"))

    def test_fp_matches_utility_formula(self):
        self.assertEqual(conv.fp_of("2025-26"), "032026")
        self.assertEqual(conv.fp_of("2025-2026"), "032026")
        self.assertEqual(conv.fp_of("2017-18"), "032018")


def _table4_sheet():
    """Working layout: return block F..J with 'Taxable Value' one row above
    the tax heads, and a portal comparison block L..P whose 'Taxable Value'
    sits on the tax-head row."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "4 Outward"
    ws["B7"], ws["F7"], ws["L7"] = "Nature of Supplies", "Taxable Value (₹)", "AS PER PORTAL"
    for col, h in zip("GHIJ", ("Central Tax", "State Tax / UT Tax", "Integrated Tax", "Cess")):
        ws[f"{col}8"] = h
    ws["L8"] = "Taxable Value (₹)"
    for col, h in zip("MNOP", ("Central Tax", "State Tax / UT Tax", "Integrated Tax", "Cess")):
        ws[f"{col}8"] = h
    # 4C: nil in the return, non-nil on the portal
    ws["B13"], ws["F13"], ws["I13"], ws["L13"], ws["O13"] = "C", 0, 0, 3149753.36, 566955.62
    return ws


class TestTwoRowHeader(unittest.TestCase):
    """Bug 2: taxable value was read from the comparison block (L) while tax
    was read from the return block (G..J)."""

    def test_txval_taken_from_return_block(self):
        ws = _table4_sheet()
        cols, _ = conv.find_columns(ws)
        self.assertEqual(cols["txval"], 6)   # F, not L (12)
        self.assertEqual(cols["camt"], 7)
        self.assertEqual(cols["iamt"], 9)

    def test_merged_gap_left_alone(self):
        """Table 10 style: 'Taxable Value' merged far left of the tax heads."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["D8"] = "Taxable Value"
        for col, h in zip("KLM", ("Central Tax", "State Tax", "Integrated Tax")):
            ws[f"{col}8"] = h
        cols, _ = conv.find_columns(ws)
        self.assertEqual(cols["txval"], 4)


def _hsn_sheet():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "17 HSN Outward"
    hdr = ["HSN Code", "Description", "UQC", "Total quantity", "Taxable value",
           "Is supply eligible for concessional rate of tax", "Rate of Tax(%)",
           "Integrated Tax", "Central Tax", "State/UT Tax", "Cess"]
    ws["B7"] = "AS PER ANNUAL RETURN"
    for i, h in enumerate(hdr):
        ws.cell(8, 2 + i, h)
    rows = [
        ("85176290", "Router", "NOS", 10, 1000, None, 18, 180, 0, 0, 0),
        ("998736", "Installation", "NA", 0, 7838217.72, None, 18, 1410879.19, 0, 0, 0),
        (None, "Sub-total - as per GSTR-1", None, None, 7839217.72, None, None, 1411059.19, 0, 0, 0),
        ("Adjustments - invoices 27-36", None, None, None, None, None, None, None, None, None, None),
        ("998736", "Less: B2B tab", "NA", 0, -3149753.36, None, 18, -566955.61, 0, 0, 0),
        ("998736", "Less: B2C tab", "NA", 0, -3149753.36, None, 18, -566955.60, 0, 0, 0),
        ("998736", "Add: re-declared", "NA", 0, 3421270.36, None, 18, 0, 307914.34, 307914.34, 0),
        (None, "Total - Table 17 (adjusted)", None, None, 4960981.36, None, None, 277147.98, 307914.34, 307914.34, 0),
        (None, None, None, None, None, None, None, None, None, None, None),
        ("AS PER PORTAL", None, None, None, None, None, None, None, None, None, None),
    ]
    r = 9
    for row in rows:
        for i, v in enumerate(row):
            ws.cell(r, 2 + i, v)
        r += 1
    for i, h in enumerate(hdr):                      # second block header
        ws.cell(r, 2 + i, h)
    ws.cell(r + 1, 2, "998736")
    ws.cell(r + 1, 6, 3149753.36)
    ws.cell(r + 1, 8, 18)
    ws.cell(r + 1, 9, 566955.61)
    return wb, ws


class TestHsnBlocks(unittest.TestCase):
    """Bug 3: rows after the annual list (adjustments, a second portal block,
    a header row) were emitted as extra/duplicate HSN lines."""

    def test_one_line_per_hsn_and_adjustments_netted(self):
        wb, ws = _hsn_sheet()
        out = conv.build_hsn_table(wb, ws, "table17")
        items = out["items"]
        self.assertEqual([i["hsn_sc"] for i in items], ["85176290", "998736"])
        inst = items[1]
        self.assertAlmostEqual(inst["txval"], 4959981.36, places=2)
        self.assertAlmostEqual(inst["iamt"], 276967.98, places=2)
        self.assertAlmostEqual(inst["camt"], 307914.34, places=2)
        self.assertNotIn("uqc", inst)                 # services: no uqc/qty

    def test_no_header_text_as_uqc(self):
        wb, ws = _hsn_sheet()
        items = conv.build_hsn_table(wb, ws, "table17")["items"]
        self.assertFalse(any(i.get("uqc") == "UQC" for i in items))


if __name__ == "__main__":
    unittest.main()
