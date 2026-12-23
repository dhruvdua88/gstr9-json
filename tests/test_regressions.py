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


# ---------------------------------------------------------------- GSTR-9C
def _9c_sheet(name, sr_col, sign_header):
    """Minimal 9C working sheet. sr_col=1: Sr in A, desc B, amounts C..G,
    bare '+'/'-' signs in D. sr_col=2: reference Filing layout (Sr B,
    desc C, amounts D..H, '(+)'/'(-)' under 'Sign on portal' in I)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = name
    o = sr_col - 1  # offset so column numbers below are for sr_col=1

    def put(r, sr, desc, *amts, sign=None):
        ws.cell(r, 1 + o, sr)
        ws.cell(r, 2 + o, desc)
        for i, a in enumerate(amts):
            ws.cell(r, 3 + o + i, a)
        if sign is not None:
            ws.cell(r, sign_col, sign)

    if sign_header:
        sign_col = 9
        ws.cell(4, 9, "Sign on portal")
        mk = {"+": "(+)", "-": "(-)"}
    else:
        sign_col = 4
        mk = {"+": "+", "-": "-"}
    ws.cell(2, 1, "GSTIN 27AAAAA0000A1Z5 - DEMO PRIVATE LIMITED - FY 2025-2026")
    put(6, "5A", "Turnover as per audited financial statements", 1000.0)
    put(7, "5B", "Unbilled revenue at the beginning (+)", 0, sign=mk["+"])
    put(8, "5E", "Credit notes issued after year end (-)", 25.0, sign=mk["-"])
    put(9, "5P", "Annual turnover after adjustments", 975.0)
    put(10, "5Q", "Turnover as declared in Annual Return", 975.0)
    put(11, "5R", "Un-reconciled turnover", 0)
    put(12, "6A", "Rounding", 0.0)                      # nil reason -> dropped
    put(13, "6B", "Text-only reason line")              # no amounts -> kept
    put(20, "9E", "18%", 975.0, 0, 0, 175.5, 0)
    put(21, "9P", "Total amount to be paid", None, 0, 0, 175.5, 0)
    put(22, "9Q", "Total amount paid", None, 0, 0, 175.5, 0)
    put(23, "9R", "Un-reconciled payment", None, 0, 0, 0, 0)
    put(30, "11c", "18%", 100.0, 0, 0, 18.0, 0)
    put(31, "11f", "Others (please specify)", 0, 0, 0, 0, 0)
    put(40, "12A", "ITC as per audited statement", 500.0)
    put(41, "12F", "Un-reconciled ITC", 0)
    put(50, "16  Tax payable on un-reconciled ITC", None)
    put(51, None, "Integrated Tax", 7.0)
    put(52, "17  Additional amount", None)
    return wb


class TestGstr9cWorkingLayouts(unittest.TestCase):
    """9C working sheets that are not the reference 'GSTR-9C Filing' layout:
    sheet named 'GSTR-9C', Sr codes in column A, bare +/- signs, GSTIN in
    header text, Table 11 rows 11a..11f, Table 16 rows without Sr codes."""

    def _aud(self, wb):
        out, gstin, fy = conv.convert_gstr9c_working(wb, include_addliab=False)
        self.assertEqual((gstin, fy), ("27AAAAA0000A1Z5", "2025-26"))
        return out["gstr9cdata"]["audited_data"]

    def test_sr_in_column_a(self):
        wb = _9c_sheet("GSTR-9C", sr_col=1, sign_header=False)
        self.assertEqual(conv.detect_form(wb), "9c")
        aud = self._aud(wb)
        self.assertEqual(aud["fp"], "032026")
        self.assertEqual(aud["table5"]["turnovr"], 1000.0)
        self.assertEqual(aud["table5"]["crd_nts_issued"], 25.0)   # (-) row positive
        self.assertEqual([x["desc"] for x in aud["table6"]["rsn"]], ["Text-only reason line"])
        r18 = [x for x in aud["table9"]["rate"] if x["desc"] == "18"][0]
        self.assertEqual((r18["tax_val"], r18["igst"]), (975.0, 175.5))
        self.assertEqual(aud["table11"]["rate"][0]["igst"], 18.0)
        self.assertEqual(aud["table12"]["itc_avail"], 500.0)
        self.assertEqual(aud["table16"]["igst"], 7.0)

    def test_reference_filing_layout_unchanged(self):
        a = self._aud(_9c_sheet("GSTR-9C Filing", sr_col=2, sign_header=True))
        b = self._aud(_9c_sheet("GSTR-9C", sr_col=1, sign_header=False))
        self.assertEqual(a, b)


def _9c_utility_wb(added_expense=False, ptv_ecom_zero=False):
    """Minimal official-utility-layout workbook (synthetic, no client data).

    Blank cells vs explicit 0s are deliberate: the VBA writers include a
    row when its mapped cells are not ALL blank, and Export_JSON zero-fills
    Table 11 (ZeroRange2021/ZT) and Table 16 (ZeroRangeSxtn) before writing.
    """
    wb = openpyxl.Workbook()
    home = wb.active
    home.title = "Home"
    home["D9"] = "27AAAAA0000A1Z5"
    home["D10"] = "2025-26"
    home["D11"] = "DEMO PRIVATE LIMITED"
    home["D12"] = "DEMO PRIVATE LIMITED"
    home["D13"] = "Companies Act, 2013"

    def sheet(name):
        return wb.create_sheet(name)

    ws = sheet("PT II (5)")
    ws["H6"], ws["H22"] = 1000, 1000
    ws = sheet("PT II (6)")
    ws["C5"] = "Rs 0.17 rounding."
    ws = sheet("PT II (7)")
    ws["G6"], ws["G12"] = 1000, 1000
    ws = sheet("PT II (8)")
    ws["C5"] = "Rs 0.17 rounding."
    ws = sheet("PT III (9)")
    # row 7 (5%): explicit zeros -> included; row 10 (12%): blank -> omitted
    ws["B7"], ws["B12"], ws["B20"] = "5%", "18%", "0.10%"
    for c in "CEFGI":
        ws[f"{c}7"] = 0
        ws[f"{c}20"] = 0          # 0.10% explicit zeros -> desc "0.10"
    ws["C12"], ws["E12"], ws["F12"], ws["G12"], ws["I12"] = 1000, 0, 0, 180, 0
    for c, v in (("E", 0), ("F", 0), ("G", 180), ("I", 0)):
        ws[f"{c}27"] = v          # tot_amt_payable
        ws[f"{c}28"] = v          # tot_amt_paid
        ws[f"{c}29"] = 0          # unrec_amt
    ws = sheet("PT III (10)")
    ws["C5"] = "IGST rounding."
    ws = sheet("PT III (11)")     # amounts blank: utility zero-fills them
    for i, lab in enumerate(
            ["5%", "6%", "12%", "18%", "28%", "40%", "3%", "0.25%", "0.10%", "Others%"]):
        ws.cell(7 + i, 2, lab)
    ws = sheet("PT IV (12)")
    ws["H6"], ws["H10"] = 500, 500
    sheet("PT IV(13)")
    ws = sheet("PT IV (14)")
    ws["A6"], ws["B6"], ws["D6"], ws["F6"], ws["H6"] = "A", "Purchases", 400, 72, 72
    ws["A7"], ws["B7"], ws["D7"], ws["F7"], ws["H7"] = "B", "Freight / Carriage ", 0, 0, 0
    ws["A8"], ws["B8"] = "C", "Power and Fuel"   # blank amounts -> omitted
    if added_expense:
        ws["A23"], ws["B23"], ws["D23"], ws["F23"], ws["H23"] = \
            "Q3", "Any other expense 3", 10, 1.8, 1.8
        ws["A24"], ws["H24"] = "R", 73.8
        ws["A25"], ws["H25"] = "S", 73.8
        ws["A26"], ws["H26"] = "T", 0
    else:
        ws["A23"], ws["H23"] = "R", 72
        ws["A24"], ws["H24"] = "S", 72
        ws["A25"], ws["H25"] = "T", 0
    ws = sheet("PT IV (15)")
    ws["C5"] = "ROUNDING 0.71"
    sheet("PT IV (16)")           # blank: utility always emits table16
    ws = sheet("PT V")            # blank: utility emits add_liab {}
    if ptv_ecom_zero:
        ws["C6"] = "5%"
        for c in "DFGHJ":
            ws[f"{c}6"] = 0        # 5% row explicit zeros
        for c in "FGHJ":           # e-com row: D (val) stays blank
            ws[f"{c}16"] = 0
        ws["C16"] = ("Supplies on which e-commerce operator is required to pay "
                     "tax as per section 9(5) (including amendments, if any) "
                     "[E-commerce operator to report]")
    return wb


class TestGstr9cUtilitySchema(unittest.TestCase):
    """Portal schema RT-SCVU101 regressions (official utility v2.9):
    Table14 desc must be Master codes, Table11/Table16 always emitted,
    add_liab always present, blank-vs-zero writer inclusion."""

    def _aud(self, wb):
        out, gstin, fy = conv.convert_gstr9c_utility(wb)
        self.assertEqual((gstin, fy), ("27AAAAA0000A1Z5", "2025-26"))
        return out["gstr9cdata"]["audited_data"]

    def test_blank_vs_zero_and_always_emitted(self):
        aud = self._aud(_9c_utility_wb())
        descs9 = [r["desc"] for r in aud["table9"]["rate"]]
        self.assertIn("5", descs9)        # explicit-zero row kept
        self.assertIn("0.10", descs9)     # Table9 Master code is 0.10
        self.assertNotIn("12", descs9)    # blank row omitted
        self.assertEqual([i["desc"] for i in aud["table14"]["items"]],
                         ["PURCHS", "FRTCAR"])   # codes, blank Power row omitted
        self.assertEqual(len(aud["table11"]["rate"]), 10)
        self.assertEqual(aud["table11"]["rate"][-1]["desc"], "Others")
        self.assertEqual(aud["table11"]["oth_ecom"],
                         {"cgst": 0, "sgst": 0, "igst": 0, "cess": 0})
        self.assertEqual(aud["table16"],
                         {"cgst": 0, "sgst": 0, "igst": 0, "cess": 0,
                          "inter": 0, "pen": 0})
        self.assertEqual(aud["add_liab"], {})

    def test_added_expense_rows_and_addliab_ecom_val_omission(self):
        aud = self._aud(_9c_utility_wb(added_expense=True, ptv_ecom_zero=True))
        self.assertEqual(aud["table14"]["items"][-1]["desc"], "ANEXP3")
        self.assertEqual(aud["table14"]["tot_elig_itc"]["itc_avail"], 73.8)
        pay = aud["add_liab"]["tax_pay"]
        self.assertEqual(pay[0]["desc"], "5")
        ecom = [i for i in pay if i["desc"] == "oth_ecom"][0]
        self.assertNotIn("val", ecom)     # blank D cell: VBA skips Empty
