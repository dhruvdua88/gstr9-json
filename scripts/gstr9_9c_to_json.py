#!/usr/bin/env python3
"""
GSTR-9 / GSTR-9C Excel -> portal upload JSON converter.

Reverse-engineered from the official GST offline utilities:
  * GSTR-9  Offline Tool v2.2  (macro: Export_JSON -> Write_Table4..18)
  * GSTR-9C Offline Tool v2.9  (macro: Export_JSON -> Write_Table5/7/9/11/12/14/16,
                                Write_AddLiab, Write_PB1/PB2)
The VBA Write_* functions are the source of truth for JSON keys and cell feeds.
See ../references/mapping.md for the full derived maps.

Two Excel layouts are supported for GSTR-9:
  1. "utility"  - the filled official offline-utility .xlsm (Home!B7/D7,
                  fixed rows/cols from Variable_Initialize).
  2. "working"  - portal-style/working sheets (GSTIN header at row 4,
                  table data shifted down, extra recon blocks below).
Both are handled by one label+header driven reader, with the utility
fixed cell addresses as fallback.

GSTR-9C layouts:
  1. "utility"  - filled official 9C .xlsm (Home!D9/D10, PT II (5) ... PT V).
  2. "working"  - a 'GSTR-9C Filing' sheet with Sr codes 5A.., 7A.., 9A..,
                  Table 11 rows, 12A.., reasons 6/8/10/13, Table 16.
For FY 2020-21 onwards the 9C utility itself writes NO Part-B certificate
and NO audited_sign (PARTB_RESTRICTED_FY), so the JSON produced here is
upload-shaped for those years. For FY 2017-18..2019-20 certificate+signing
are NOT generated (needs auditor DSC via the utility on Windows) - the
tool warns loudly instead of faking a signature.

Usage:
  python3 gstr9_9c_to_json.py INPUT.xlsx [--form 9|9c|auto]
        [-o OUTPUT.json] [--layout auto|utility|working]
        [--strict] [--no-addliab] [--include-hsn-desc]
"""
import argparse
import json
import re
import sys
from collections import Counter
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import openpyxl

GSTIN_RE = re.compile(r"^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$")
FY_RE = re.compile(r"^(20\d\d)-(\d\d)$")

WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print(f"WARNING: {msg}", file=sys.stderr)


# ----------------------------------------------------------------- utilities
def norm(s):
    if s is None:
        return ""
    s = str(s).replace("\xa0", " ").strip().lower()
    s = re.sub(r"\(₹\)|\(rs\.?\)|\(inr\)", "", s)
    s = re.sub(r"\s+", " ", s)
    return s.rstrip(" *").strip()


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def to_num(v):
    """Return float or None. Handles commas, (), trailing %."""
    if is_blank(v):
        return None
    if isinstance(v, bool):
        return float(int(v))
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("₹", "").strip()
    if s in ("", "-", "—"):
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    s = s.rstrip("%")
    try:
        x = float(s)
    except ValueError:
        return None
    return -x if neg else x


def money(v):
    """Round to 2dp (half-up), int when integral. None stays None."""
    x = to_num(v)
    if x is None:
        return None
    d = Decimal(repr(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if d == d.to_integral_value():
        return int(d)
    return float(d)


def clean_num(v):
    x = to_num(v)
    if x is None:
        return None
    x = round(x, 6)
    return int(x) if float(x).is_integer() else x


def cell(ws, r, c):
    return ws.cell(row=r, column=c).value


def col_letters_to_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n


def find_sheet(wb, candidates):
    """candidates: list of substrings (normalized). Return worksheet or None."""
    names = wb.sheetnames
    norm_map = {norm(n): n for n in names}
    for cand in candidates:
        c = norm(cand)
        if c in norm_map:
            return wb[norm_map[c]]
        for nrm, orig in norm_map.items():
            if nrm.startswith(c) or c in nrm:
                return wb[orig]
    return None


def sheet_by_startswith(wb, prefix):
    p = norm(prefix)
    for n in wb.sheetnames:
        if norm(n).startswith(p):
            return wb[n]
    return None


def find_gstin_fy(wb, allowed_sheets):
    """Search allowed sheets' top area for taxpayer GSTIN + FY."""
    gstins, fys = Counter(), Counter()
    for ws in allowed_sheets:
        if ws is None:
            continue
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 25),
                                 max_col=min(ws.max_column or 1, 14)):
            for c in row:
                v = c.value
                if isinstance(v, str):
                    t = v.strip().upper()
                    if GSTIN_RE.match(t):
                        gstins[t] += 1
                    m = FY_RE.match(t)
                    if m:
                        fys[t] += 1
    if not gstins:
        return None, None
    gstin = gstins.most_common(1)[0][0]
    fy = fys.most_common(1)[0][0] if fys else None
    return gstin, fy


def fp_of(fy):
    """FY '2025-26' -> '032026' (utility formula: '03'+Left2+Right2)."""
    if not fy:
        return None
    m = FY_RE.match(str(fy).strip())
    if not m:
        return None
    return "03" + m.group(1)[-2:] + m.group(2)


# --------------------------------------------------------- header / row find
HEADER_MATCHES = {
    "txval": ("taxable value",),
    "camt": ("central tax",),
    "samt": ("state tax", "state/ut tax", "state or ut tax", "ut tax"),
    "iamt": ("integrated tax",),
    "csamt": ("cess",),
    "txpyble": ("tax payable",),
    "payable": ("payable",),
    "paid": ("paid",),
    "intr": ("interest",),
    "pen": ("penalty",),
    "fee": ("late fee",),
    "hsn": ("hsn code",),
    "uqc": ("uqc",),
    "qty": ("quantity",),
    "rate": ("rate of tax", "rate"),
    "concessional": ("concessional",),
    "action": ("action",),
}


def find_columns(ws, max_row=16, max_col=16):
    """Map field -> column index by scanning header rows near the top."""
    cols = {}
    header_row = {}
    for r in range(1, min(max_row, ws.max_row or 1) + 1):
        for c in range(1, min(max_col, ws.max_column or 1) + 1):
            t = norm(cell(ws, r, c))
            if not t:
                continue
            for field, needles in HEADER_MATCHES.items():
                if field in cols:
                    continue
                # exact-ish: header cell equals / starts with the needle.
                # (Substring matching is avoided: 'HSN wise summary...'
                #  title rows would otherwise hijack the hsn column.)
                for nd in needles:
                    if (t == nd or t.startswith(nd)
                            or (field in ("qty", "txval", "concessional") and nd in t)):
                        cols[field] = c
                        header_row[field] = r
                        break
    return cols, header_row


def find_label_row(ws, label, label_cols=(2, 1), max_row=None):
    """Find first row (>= header area) whose label col equals label."""
    lab = str(label).strip().upper()
    mr = max_row or ws.max_row or 1
    for r in range(1, mr + 1):
        for c in label_cols:
            v = cell(ws, r, c)
            if v is None:
                continue
            s = str(v).strip().upper()
            if s == lab:
                return r
            # numeric labels stored as 10.0
            if isinstance(v, float) and float(v).is_integer() and str(int(v)) == lab:
                return r
    return None


def row_values(ws, r, cols, fields):
    """fields: dict json_key -> header_field. Returns dict of raw values."""
    out = {}
    for jk, hf in fields.items():
        c = cols.get(hf)
        out[jk] = cell(ws, r, c) if c else None
    return out


def entry_from(ws, r, cols, fields):
    """Build entry {json_key: money}; drop blank keys. None if all blank/zero."""
    if r is None:
        return None
    raw = row_values(ws, r, cols, fields)
    vals = {k: money(v) for k, v in raw.items()}
    present = {k: v for k, v in vals.items() if v is not None}
    if not present:
        return None
    if all(v == 0 for v in present.values()):
        return None
    return present


# ------------------------------------------------------------------- GSTR-9
TAX4 = [("A", "b2c", ("txval", "iamt", "camt", "samt", "csamt")),
        ("B", "b2b", ("txval", "iamt", "camt", "samt", "csamt")),
        ("C", "exp", ("txval", "iamt", "csamt")),
        ("D", "sez", ("txval", "iamt", "csamt")),
        ("E", "deemed", ("txval", "iamt", "camt", "samt", "csamt")),
        ("F", "at", ("txval", "iamt", "camt", "samt", "csamt")),
        ("G", "rchrg", ("txval", "iamt", "camt", "samt", "csamt")),
        ("G1", "ecom", ("txval", "iamt", "camt", "samt", "csamt")),
        ("I", "cr_nt", ("txval", "iamt", "camt", "samt", "csamt")),
        ("J", "dr_nt", ("txval", "iamt", "camt", "samt", "csamt")),
        ("K", "amd_pos", ("txval", "iamt", "camt", "samt", "csamt")),
        ("L", "amd_neg", ("txval", "iamt", "camt", "samt", "csamt"))]

TAX5 = [("A", "zero_rtd"), ("B", "sez"), ("C", "rchrg"), ("C1", "ecom_14"),
        ("D", "exmt"), ("E", "nil"), ("F", "non_gst"),
        ("H", "cr_nt"), ("I", "dr_nt"), ("J", "amd_pos"), ("K", "amd_neg")]

TAX7 = [("A", "rule37"), ("A1", "rule37A"), ("A2", "rule38"), ("B", "rule39"),
        ("C", "rule42"), ("D", "rule43"), ("E", "sec17"),
        ("F", "revsl_tran1"), ("G", "revsl_tran2")]

TAX8 = [("C", "itc_inwd_supp"), ("E", "itc_nt_availd"), ("F", "itc_nt_eleg"),
        ("G", "iog_taxpaid"), ("H1", "iog_nxt_yr")]

TAX9 = [("A", "iamt"), ("B", "camt"), ("C", "samt"), ("D", "csamt"),
        ("E", "intr"), ("F", "fee"), ("G", "pen"), ("H", "other")]

HEADS = {"txval": "txval", "iamt": "iamt", "camt": "camt",
         "samt": "samt", "csamt": "csamt"}
HEADS_NO_TAXVAL = {"iamt": "iamt", "camt": "camt", "samt": "samt", "csamt": "csamt"}


def build_table_generic(ws, specs, cols):
    out = {}
    for label, key, fields in specs:
        r = find_label_row(ws, label)
        e = entry_from(ws, r, cols, {f: f for f in fields})
        if e:
            out[key] = e
    return out


def build_hsn_table(wb, ws, table_key, include_desc=False, master_uqc=None,
                    uqc_codes=None):
    if ws is None:
        return None
    cols, header_row = find_columns(ws, max_row=16, max_col=16)
    hsn_col = cols.get("hsn", 2)
    start = (header_row.get("hsn", 5) + 1)
    action_col = cols.get("action")
    items = []
    # Single streaming pass (read_only random cell() access on the utility's
    # 20,006-row HSN sheets is near-quadratic). Stop after 3 consecutive
    # blank HSN rows - mirrors VBA getLastRowt17/18, which stops at the
    # first all-blank row.
    raw = []  # list of (row_values_by_colidx, is_add)
    blank_run = 0
    max_col_scan = max(16, hsn_col + 2)
    for row in ws.iter_rows(min_row=start, max_col=max_col_scan):
        vals = [c.value for c in row]
        hsn_v = vals[hsn_col - 1] if len(vals) >= hsn_col else None
        if is_blank(hsn_v):
            blank_run += 1
            if blank_run >= 3:
                break
            continue
        blank_run = 0
        is_add = bool(action_col) and str(
            vals[action_col - 1] or "").strip() == "Add"
        raw.append((vals, is_add))
    any_add = any(a for _, a in raw)
    if action_col and raw and not any_add:
        warn(f"{table_key}: HSN rows present but no 'Add' in Action column; "
             "including them anyway (file was probably not saved via the utility macro).")
    if action_col and any_add:
        raw = [(v, a) for v, a in raw if a]

    def rc(vals, colidx):
        return vals[colidx - 1] if colidx and len(vals) >= colidx else None

    for vals, _is_add in raw:
        r = None  # row number unused below; values come from vals
        h = rc(vals, hsn_col)
        if isinstance(h, float) and h.is_integer():
            hsn = str(int(h))
        else:
            hsn = str(h).strip()
        item = {"hsn_sc": hsn}
        is_service = hsn.startswith("99")
        if not is_service:
            uqc_col = cols.get("uqc")
            uqc_v = rc(vals, uqc_col) if uqc_col else None
            if not is_blank(uqc_v):
                u = str(uqc_v).strip()
                if uqc_codes and u.upper() in uqc_codes:
                    item["uqc"] = u.upper()
                elif master_uqc and u in master_uqc:
                    item["uqc"] = master_uqc[u]
                else:
                    item["uqc"] = u
            qty_col = cols.get("qty")
            q = clean_num(rc(vals, qty_col)) if qty_col else None
            if q is not None:
                item["qty"] = q
        if include_desc:
            # desc is column right of HSN in both layouts
            d = rc(vals, hsn_col + 1)
            if not is_blank(d):
                item["desc"] = str(d).strip()
        for jk, hf in (("txval", "txval"), ("rt", "rate"), ("iamt", "iamt"),
                       ("camt", "camt"), ("samt", "samt"), ("csamt", "csamt")):
            c = cols.get(hf)
            v = clean_num(rc(vals, c)) if c else None
            if v is not None:
                item[jk] = v
        conc_col = cols.get("concessional")
        if conc_col:
            cv = str(rc(vals, conc_col) or "").strip()
            if cv == "Yes":
                item["isconcesstional"] = "Y"
            elif cv == "No":
                item["isconcesstional"] = "N"
        # skip placeholder rows carrying no information (all-zero txval/taxes/qty)
        if (item.get("txval") in (None, 0)
                and all(item.get(f) in (None, 0) for f in ("iamt", "camt", "samt", "csamt"))
                and item.get("qty") in (None, 0)):
            continue
        # order keys like the utility (hsn, uqc, qty, txval, isconc.., rt, taxes)
        ordered = {}
        for k in ("hsn_sc", "desc", "uqc", "qty", "txval", "isconcesstional",
                  "rt", "iamt", "camt", "samt", "csamt"):
            if k in item:
                ordered[k] = item[k]
        items.append(ordered)
    if not items:
        return None
    if action_col is None and "concessional" not in cols:
        warn(f"{table_key}: no concessional-rate column in this sheet; "
             "'isconcesstional' omitted (utility layout has it in column G).")
    return {"items": items}


def master_uqc_map(wb):
    ws = wb["Master"] if "Master" in wb.sheetnames else None
    codes, desc_map = set(), {}
    if ws is not None:
        for r in range(1, min(70, ws.max_row or 1) + 1):
            code = ws.cell(row=r, column=9).value  # I
            if not is_blank(code) and isinstance(code, str) and len(code.strip()) <= 4:
                codes.add(code.strip().upper())
            h = ws.cell(row=r, column=8).value  # H (cached concat desc)
            e = ws.cell(row=r, column=5).value
            f = ws.cell(row=r, column=6).value
            g = ws.cell(row=r, column=7).value
            desc = h if not is_blank(h) else "".join(str(x or "") for x in (e, f, g))
            if desc and not is_blank(code):
                desc_map[str(desc)] = str(code).strip()
    if not codes:
        codes = {"BAG","BAL","BDL","BKL","BOU","BOX","BTL","BUN","CAN","CBM","CCM",
                 "CMS","CTN","DOZ","DRM","GGK","GMS","GRS","GYD","KGS","KLR","KME",
                 "LTR","MLT","MTR","MTS","NOS","PAC","PCS","PRS","QTL","ROL","SET",
                 "SQF","SQM","SQY","TGM","THD","TON","TUB","UGS","UNT","YDS","OTH","TBS"}
    return desc_map, codes


def convert_gstr9(wb, layout, include_hsn_desc=False):
    # ---- sheets
    ws4 = sheet_by_startswith(wb, "4 outward") or find_sheet(wb, ["4 outward"])
    names9 = ["4 outward", "5 outward", "6 itc availed", "7 itc rev",
              "8 other itc", "9 tax paid", "10", "14 differential tax",
              "15 demand", "16 comp", "17 hsn outward", "18 hsn inward"]
    table_sheets = []
    for n in names9:
        table_sheets.append(sheet_by_startswith(wb, n))
    gstin, fy = find_gstin_fy(wb, [wb["Home"]] if "Home" in wb.sheetnames else [] + table_sheets)
    if "Home" in wb.sheetnames:
        home = wb["Home"]
        # utility layout: B7/D7 (value check, not label check)
        b7, d7 = home["B7"].value, home["D7"].value
        if isinstance(b7, str) and GSTIN_RE.match(b7.strip().upper()):
            gstin, fy = b7.strip().upper(), (str(d7).strip() if d7 else fy)
    if not gstin:
        warn("GSTIN not found in Home/table sheet headers; trying filename/any sheet.")
        gstin, fy2 = find_gstin_fy(wb, list(wb.worksheets))
        fy = fy or fy2
    if not gstin:
        raise SystemExit("ERROR: could not find taxpayer GSTIN (Home!B7 or sheet header).")
    if not fy:
        raise SystemExit("ERROR: could not find Financial Year (e.g. 2025-26).")

    data = {"gstin": gstin, "fp": fp_of(fy)}
    desc_map, uqc_codes = master_uqc_map(wb)

    def cols_for(ws):
        c, _ = find_columns(ws)
        return c

    # Table 4
    if ws4 is not None:
        t = build_table_generic(ws4, TAX4, cols_for(ws4))
        if t:
            data["table4"] = t
    # Table 5 (txval only)
    ws5 = sheet_by_startswith(wb, "5 outward")
    if ws5 is not None:
        t = build_table_generic(ws5, [(l, k, ("txval",)) for l, k in TAX5],
                                cols_for(ws5))
        if t:
            data["table5"] = t
    # Table 6 (first failure per sheet aborts its table, like the VBA)
    ws6 = sheet_by_startswith(wb, "6 itc availed") or find_sheet(wb, ["6 itc"])
    if ws6 is not None:
        cols = cols_for(ws6)
        type_col = cols.get("type", 4)  # D in both layouts
        t = {}
        # itc_otr = 6A1
        e = entry_from(ws6, find_label_row(ws6, "A1"), cols, HEADS_NO_TAXVAL)
        if e:
            t["itc_otr"] = e

        def section_array(label, typ_codes, fields):
            r0 = find_label_row(ws6, label)
            if r0 is None:
                return None
            arr = []
            # sub-rows: consecutive rows from r0 whose Type text matches, max 3
            rows = []
            for i in range(3):
                r = r0 + i
                tv = norm(cell(ws6, r, type_col))
                rows.append(r)
                if i == 0:
                    continue
                # next section starts when B label changes (handled by range cap)
            for code, r in zip(typ_codes, rows):
                e = entry_from(ws6, r, cols, fields)
                if e:
                    item = {"itc_typ": code}
                    item.update(e)
                    arr.append(item)
            return arr or None

        for label, key in (("B", "supp_non_rchrg"), ("C", "supp_rchrg_unreg"),
                           ("D", "supp_rchrg_reg")):
            arr = section_array(label, ["ip", "cg", "is"], HEADS_NO_TAXVAL)
            if arr:
                t[key] = arr
        arr = section_array("E", ["ip", "cg"], {"iamt": "iamt", "csamt": "csamt"})
        if arr:
            t["iog"] = arr
        for label, key, fields in (
                ("F", "ios", {"iamt": "iamt", "csamt": "csamt"}),
                ("G", "isd", HEADS_NO_TAXVAL),
                ("H", "itc_clmd", HEADS_NO_TAXVAL),
                ("K", "tran1", {"iamt": "iamt", "camt": "camt", "samt": "samt"}),
                ("L", "tran2", {"iamt": "iamt", "camt": "camt", "samt": "samt"}),
                ("M", "other", HEADS_NO_TAXVAL)):
            e = entry_from(ws6, find_label_row(ws6, label), cols, fields)
            if e:
                t[key] = e
        if t:
            data["table6"] = t
    # Table 7
    ws7 = sheet_by_startswith(wb, "7 itc rev") or find_sheet(wb, ["7 itc"])
    if ws7 is not None:
        cols = cols_for(ws7)
        t = build_table_generic(ws7, [(l, k, ("iamt", "camt", "samt", "csamt"))
                                      for l, k in TAX7], cols)
        # other reversals: H / H1.. rows
        r_start = find_label_row(ws7, "H1") or find_label_row(ws7, "H")
        if r_start:
            c_amt = cols.get("camt", 4)
            desc_col = c_amt - 1  # VBA: Chr(Asc(ccol)-1)
            others = []
            r = r_start
            while r <= (ws7.max_row or 1):
                blab = str(cell(ws7, r, 2) or "").strip().upper()
                if r > r_start and blab in ("I", "J"):
                    break
                if r > r_start and not re.match(r"^H\d*$", blab):
                    break
                e = entry_from(ws7, r, cols, HEADS_NO_TAXVAL)
                if e:
                    desc = cell(ws7, r, desc_col)
                    item = {}
                    if not is_blank(desc) and norm(desc) not in (
                            "other reversals(specify)", "other reversals (pl. specify)",
                            "other reversals (specify)"):
                        item["desc"] = str(desc).strip()
                    item.update(e)
                    others.append(item)
                r += 1
                if r - r_start > 20:
                    break
            if others:
                t["other"] = others
        if t:
            data["table7"] = t
    # Table 8
    ws8 = sheet_by_startswith(wb, "8 other itc")
    if ws8 is not None:
        t = build_table_generic(ws8, [(l, k, ("iamt", "camt", "samt", "csamt"))
                                      for l, k in TAX8], cols_for(ws8))
        if t:
            data["table8"] = t
    # Table 9 (txpyble from Tax Payable column only, per Write_Table9)
    ws9 = sheet_by_startswith(wb, "9 tax paid") or find_sheet(wb, ["9 tax"])
    if ws9 is not None:
        cols = cols_for(ws9)
        t = {}
        for label, key in TAX9:
            e = entry_from(ws9, find_label_row(ws9, label), cols,
                           {"txpyble": "txpyble"})
            if e:
                t[key] = e
        if t:
            data["table9"] = t
    # Tables 10-13
    ws10 = None
    for n in wb.sheetnames:
        if norm(n).startswith("10"):
            ws10 = wb[n]
            break
    if ws10 is not None:
        cols = cols_for(ws10)
        t = {}
        for label, key, fields in (
                ("10", "dbn_amd", HEADS), ("11", "cdn_amd", HEADS),
                ("12", "itc_rvsl", HEADS_NO_TAXVAL), ("13", "itc_availd", HEADS_NO_TAXVAL)):
            e = entry_from(ws10, find_label_row(ws10, label), cols, fields)
            if e:
                t[key] = e
        if t:
            data["table10"] = t
    # Table 14 (utility v2.2: txpaid only, except intr row txpyble+txpaid)
    ws14 = sheet_by_startswith(wb, "14 differential tax") or find_sheet(wb, ["14 diff"])
    if ws14 is not None:
        cols = cols_for(ws14)
        t = {}
        for label, key in (("A", "iamt"), ("B", "camt"), ("C", "samt"),
                           ("D", "csamt"), ("E", "intr")):
            r = find_label_row(ws14, label)
            if key == "intr":
                e = entry_from(ws14, r, cols,
                               {"txpyble": "payable", "txpaid": "paid"})
            else:
                e = entry_from(ws14, r, cols, {"txpaid": "paid"})
            if e:
                t[key] = e
        if t:
            data["table14"] = t
    # Table 15
    ws15 = sheet_by_startswith(wb, "15 demand") or find_sheet(wb, ["15 dem", "15 demand"])
    if ws15 is not None:
        cols = cols_for(ws15)
        heads = {"iamt": "iamt", "camt": "camt", "samt": "samt", "csamt": "csamt"}
        heads_full = dict(heads, intr="intr", fee="fee", pen="pen")
        # VBA dict order for tax rows: txval(omitted), iamt, camt, intr, fee, pen, samt, csamt
        t = {}
        for label, key in (("A", "rfd_clmd"), ("B", "rfd_sanc"), ("C", "rfd_rejt"),
                           ("D", "rfd_pend")):
            e = entry_from(ws15, find_label_row(ws15, label), cols, heads)
            if e:
                t[key] = e
        for label, key in (("E", "tax_dmnd"), ("F", "tax_paid"), ("G", "dmnd_pend")):
            e = entry_from(ws15, find_label_row(ws15, label), cols, heads_full)
            if e:
                t[key] = e
        if t:
            data["table15"] = t
    # Table 16
    ws16 = sheet_by_startswith(wb, "16 comp") or find_sheet(wb, ["16 comp", "16"])
    if ws16 is not None:
        cols = cols_for(ws16)
        t = {}
        e = entry_from(ws16, find_label_row(ws16, "A"), cols, {"txval": "txval"})
        if e:
            t["comp_supp"] = e
        for label, key in (("B", "deemed_supp"), ("C", "not_returned")):
            e = entry_from(ws16, find_label_row(ws16, label), cols, HEADS)
            if e:
                t[key] = e
        if t:
            data["table16"] = t
    # Tables 17/18
    for prefix, key in (("17 hsn outward", "table17"), ("18 hsn inward", "table18")):
        ws = sheet_by_startswith(wb, prefix)
        t = build_hsn_table(wb, ws, key, include_hsn_desc, desc_map, uqc_codes)
        if t:
            data[key] = t
    return data, gstin, fy


# ------------------------------------------------------------------ GSTR-9C
T9C_T5_KEYS = ["turnovr", "unbil_rev_beg", "unadj_adv_end", "dmd_sup",
               "crd_nts_issued", "trd_dis", "turnovr_apr_jun", "unbil_rev_end",
               "unadj_adv_beg", "crd_note_acc", "adj_dta", "turnovr_comp",
               "adj_turn_sec", "adj_turn_fef", "adj_turn_othrsn",
               "annul_turn_adj", "annul_turn_decl", "unrec_turnovr"]
T9C_T7_KEYS_OLD = ["annul_turn_adj", "othr_turnovr", "zero_sup", "rev_sup",
                   "tax_turn_adj", "tax_turn_annul", "unrec_tax_turn"]
T9C_T7_KEYS_NEW = ["annul_turn_adj", "othr_turnovr", "zero_sup", "rev_sup",
                   "rev_sup_ecom", "tax_turn_adj", "tax_turn_annul",
                   "unrec_tax_turn"]
T9C_T12_KEYS = ["itc_avail", "itc_book_earl", "itc_book_curr",
                "itc_avail_audited", "itc_claim", "unrec_itc"]
T9C_T16_KEYS = ["cgst", "sgst", "igst", "cess", "inter", "pen"]
PARTB_RESTRICTED_FY = {"2020-21", "2021-22", "2022-23", "2023-24", "2024-25", "2025-26"}

# desc -> JSON code (Master sheets of the 9C utility; builtin fallback)
RATE_CODE_T9 = {"5%": "5", "5% (RC)": "5RC", "5% (RCM)": "5RC", "6%": "6",
                "12%": "12", "12% (RC)": "12RC", "12% (RCM)": "12RC",
                "18%": "18", "18% (RC)": "18RC", "18% (RCM)": "18RC",
                "28%": "28", "28% (RC)": "28RC", "28% (RCM)": "28RC",
                "40%": "40", "40%(RC)": "40RC", "40% (RC)": "40RC",
                "3%": "3", "0.25%": "0.25", "0.10%": "0.1", "0.1%": "0.1",
                "Others%": "Others", "Others": "Others"}
RATE_CODE_T11 = {"5%": "5", "6%": "6", "12%": "12", "18%": "18", "28%": "28",
                 "40%": "40", "3%": "3", "0.25%": "0.25", "0.10%": "0.1",
                 "Others%": "Others"}
ADDLIB_CODE = {"5%": "5", "6%": "6", "12%": "12", "18%": "18", "28%": "28",
               "40%": "40", "3%": "3", "0.25%": "0.25", "0.10%": "0.1",
               "Others%": "Others", "Input Tax Credit": "INP",
               "Interest": "INT", "Late Fee": "LAT", "Penalty": "PEN",
               "Any other amount paid for supplies not included in Annual Return (GSTR-9)": "ANO",
               "Erroneous refund to be paid back": "ERP",
               "Outstanding demands to be settled": "OUD",
               "Other": "OTH", "Other (Pl. specify)": "OTH"}


def rate_code(text, table):
    t = str(text or "").strip()
    m = RATE_CODE_T9 if table == 9 else RATE_CODE_T11
    if t in m:
        return m[t]
    t2 = re.sub(r"\s+", " ", t)
    return m.get(t2, t)


def scalar_table(pairs):
    """pairs: [(key, raw)] -> {key: money or 0} (9C utility zero-fills blanks)."""
    out = {}
    for k, v in pairs:
        mv = money(v)
        out[k] = mv if mv is not None else 0
    return out


def taxhead_dict(tax_val, cgst, sgst, igst, cess, with_taxval=True):
    d = {}
    if with_taxval:
        d["tax_val"] = money(tax_val) or 0
    d["cgst"] = money(cgst) or 0
    d["sgst"] = money(sgst) or 0
    d["igst"] = money(igst) or 0
    d["cess"] = money(cess) or 0
    return d


def any_nonzero(*vals):
    return any((money(v) or 0) != 0 for v in vals)


def _ws(wb, name):
    return wb[name] if name in wb.sheetnames else None


def convert_gstr9c_utility(wb):
    home = wb["Home"]
    gstin = str(home["D9"].value or "").strip() or None
    fy = str(home["D10"].value or "").strip() or None
    act_name = str(home["D13"].value or "").strip()
    fy_new = bool(fy and fy[:4].isdigit() and int(fy[:4]) >= 2024)
    aud = {"gstin": gstin, "fp": fp_of(fy), "act_name": act_name}
    if fy not in PARTB_RESTRICTED_FY:
        warn(f"FY {fy} is outside PARTB_RESTRICTED_FY: the utility would add a "
             "Part-B certificate and DSC audited_sign. This tool does NOT sign; "
             "JSON will likely be rejected for this FY - use the official utility on Windows.")
    # Table 5: PT II (5), H6:H23
    ws = _ws(wb, "PT II (5)")
    if ws is not None:
        aud["table5"] = scalar_table([(k, cell(ws, 6 + i, 8))
                                      for i, k in enumerate(T9C_T5_KEYS)])

    def reasons(sheet, col=3):
        if sheet is None:
            return None
        items = []
        for r in range(5, (sheet.max_row or 5) + 1):
            v = cell(sheet, r, col)
            if not is_blank(v) and isinstance(v, str):
                items.append({"number": f"RSN{len(items)+1}", "desc": v.strip()})
        return {"rsn": items} if items else None

    r6 = reasons(_ws(wb, "PT II (6)"))
    if r6:
        aud["table6"] = r6
    # Table 7: PT II (7), G6..
    ws = _ws(wb, "PT II (7)")
    if ws is not None:
        keys = T9C_T7_KEYS_NEW if fy_new else T9C_T7_KEYS_OLD
        aud["table7"] = scalar_table([(k, cell(ws, 6 + i, 7))
                                      for i, k in enumerate(keys)])
    r8 = reasons(_ws(wb, "PT II (8)"))
    if r8:
        aud["table8"] = r8
    # Table 9: PT III (9), C/E/F/G/I, rows 7..29 (FY24+) / 7..28
    ws = _ws(wb, "PT III (9)")
    if ws is not None:
        end = 29 if fy_new else 28
        rate = []
        for r in range(7, 22):
            vals = [cell(ws, r, c) for c in (3, 5, 6, 7, 9)]
            if any_nonzero(*vals):
                d = taxhead_dict(*vals)
                d["desc"] = rate_code(cell(ws, r, 2), 9)
                rate.append(d)
        t9 = {}
        if rate:
            t9["rate"] = rate
        rows_map = ([(22, "oth_ecom"), (23, "inter"), (24, "late_fee"),
                     (25, "pen"), (26, "oth"), (27, "tot_amt_payable"),
                     (28, "tot_amt_paid"), (29, "unrec_amt")] if fy_new else
                    [(22, "inter"), (23, "late_fee"), (24, "pen"), (25, "oth"),
                     (26, "tot_amt_payable"), (27, "tot_amt_paid"),
                     (28, "unrec_amt")])
        for r, k in rows_map:
            if r > end:
                continue
            vals = [cell(ws, r, c) for c in (5, 6, 7, 9)]
            if any_nonzero(*vals) or k.startswith("tot_") or k == "unrec_amt":
                t9[k] = taxhead_dict(None, *vals, with_taxval=False)
        if t9:
            aud["table9"] = t9
    r10 = reasons(_ws(wb, "PT III (10)"))
    if r10:
        aud["table10"] = r10
    # Table 11: PT III (11)
    ws = _ws(wb, "PT III (11)")
    if ws is not None:
        rate = []
        for r in range(7, 17):
            vals = [cell(ws, r, c) for c in (3, 5, 6, 7, 9)]
            if any_nonzero(*vals):
                d = taxhead_dict(*vals)
                d["desc"] = rate_code(cell(ws, r, 2), 11)
                rate.append(d)
        t11 = {"rate": rate}
        rows_map = ([(17, "oth_ecom"), (18, "inter"), (19, "late_fee"),
                     (20, "pen"), (21, "oth")] if fy_new else
                    [(17, "inter"), (18, "late_fee"), (19, "pen"), (20, "oth")])
        for r, k in rows_map:
            vals = [cell(ws, r, c) for c in (5, 6, 7, 9)]
            if any_nonzero(*vals):
                t11[k] = taxhead_dict(None, *vals, with_taxval=False)
        aud["table11"] = t11
    # Table 12: PT IV (12), H6:H11
    ws = _ws(wb, "PT IV (12)")
    if ws is not None:
        aud["table12"] = scalar_table([(k, cell(ws, 6 + i, 8))
                                       for i, k in enumerate(T9C_T12_KEYS)])
    r13 = reasons(_ws(wb, "PT IV(13)") or _ws(wb, "PT IV (13)"))
    if r13:
        aud["table13"] = r13
    # Table 14: PT IV (14), D/F/H rows 6.. : items, tot_elig/itc_claim/unrec
    ws = _ws(wb, "PT IV (14)")
    if ws is not None:
        items = []
        for r in range(6, 23):
            vals = [cell(ws, r, c) for c in (4, 6, 8)]
            if any_nonzero(*vals):
                items.append({"val": money(vals[0]) or 0,
                              "itc_amt": money(vals[1]) or 0,
                              "itc_avail": money(vals[2]) or 0,
                              "desc": str(cell(ws, r, 2) or "").strip()})
        if items:
            t14 = {"items": items}
            for r, k in ((23, "tot_elig_itc"), (24, "itc_claim"), (25, "unrec_itc")):
                t14[k] = {"itc_avail": money(cell(ws, r, 8)) or 0}
            aud["table14"] = t14
    r15 = reasons(_ws(wb, "PT IV (15)"))
    if r15:
        aud["table15"] = r15
    # Table 16: PT IV (16), C6:C11
    ws = _ws(wb, "PT IV (16)")
    if ws is not None:
        vals = [(k, cell(ws, 6 + i, 3)) for i, k in enumerate(T9C_T16_KEYS)]
        if any_nonzero(*[v for _, v in vals]):
            aud["table16"] = scalar_table(vals)
    # add_liab: PT V rows 6..24/23, D val, F cgst, G sgst, H igst, J cess
    ws = _ws(wb, "PT V")
    if ws is not None:
        end = 24 if fy_new else 23
        items = []
        for r in range(6, end + 1):
            vals = [cell(ws, r, c) for c in (4, 6, 7, 8, 10)]  # val,cgst,sgst,igst,cess
            if any_nonzero(*vals):
                desc_text = str(cell(ws, r, 3) or "").strip()
                items.append({"val": money(vals[0]) or 0,
                              "igst": money(vals[3]) or 0,
                              "cgst": money(vals[1]) or 0,
                              "sgst": money(vals[2]) or 0,
                              "cess": money(vals[4]) or 0,
                              "desc": ADDLIB_CODE.get(desc_text, desc_text)})
        if items:
            al = {"tax_pay": items}
            word_col, wr = 5, 27
            ver = {}
            for off, k in ((0, "place"), (1, "signatory"), (2, "mem_no"),
                           (3, "date"), (9, "pan_no")):
                v = cell(ws, wr + off, word_col)
                if not is_blank(v) and str(v).strip() != "DD/MM/YYYY":
                    ver[k] = str(v).strip()
            addr = {}
            for off, k, cc in ((4, "bno", 5), (5, "building", 5), (6, "city", 5),
                               (7, "state", 5), (4, "fno", 7), (5, "road", 7),
                               (6, "district", 7), (7, "pin_code", 7)):
                v = cell(ws, wr + off, cc)
                if not is_blank(v):
                    addr[k] = str(v).strip()
            if ver:
                al.update(ver)
            if addr:
                al["audit_addr"] = addr
            aud["add_liab"] = al
    return {"gstr9cdata": {"audited_data": aud}}, gstin, fy


def convert_gstr9c_working(wb, include_addliab=True):
    ws = None
    for n in wb.sheetnames:
        if "9c filing" in norm(n):
            ws = wb[n]
            break
    if ws is None:
        for n in wb.sheetnames:
            if "9c reconciliation" in norm(n):
                ws = wb[n]
                warn("Using 'GSTR-9C Reconciliation' (signed workings) instead of "
                     "'GSTR-9C Filing' (value-to-enter). Signs converted by Sr row.")
                break
    if ws is None:
        raise SystemExit("ERROR: no 'GSTR-9C Filing' sheet found for working-layout 9C.")
    gstin, fy = None, None
    for row in ws.iter_rows(min_row=1, max_row=10, max_col=6):
        for c in row:
            v = c.value
            if isinstance(v, str) and GSTIN_RE.match(v.strip().upper()):
                gstin = v.strip().upper()
            if isinstance(v, str):
                m = FY_RE.match(v.strip())
                if m:
                    fy = v.strip()
    if not gstin:
        gstin, fy2 = find_gstin_fy(wb, [ws])
        fy = fy or fy2
    if not gstin or not fy:
        raise SystemExit("ERROR: GSTIN/FY not found on the 9C Filing sheet header.")

    def amt(v, sign):
        mv = money(v)
        if mv is None:
            return 0
        if sign in ("(+)", "(-)"):
            return abs(mv)
        return mv

    t5, t7, t12 = {}, {}, {}
    t9_rate, t9_rest = [], {}
    t11_rate, t11_rest = [], {}
    addlib = []
    t16 = {}
    rsn = {6: [], 8: [], 10: [], 13: []}
    t9_key = {"L": "inter", "M": "late_fee", "N": "pen", "O": "oth",
              "P": "tot_amt_payable", "Q": "tot_amt_paid", "R": "unrec_amt"}
    t16_head = {"central tax": "cgst", "state/ut tax": "sgst",
                "state /ut tax": "sgst", "integrated tax": "igst",
                "cess": "cess", "interest": "inter", "penalty": "pen"}
    in_t11 = False
    for r in range(1, (ws.max_row or 1) + 1):
        sr = cell(ws, r, 2)
        sr_s = "" if sr is None else str(sr).strip()
        desc = cell(ws, r, 3)
        d = cell(ws, r, 4)
        sign = str(cell(ws, r, 9) or "").strip()
        if norm(sr_s).startswith("table 11") or (sr_s == "Sr" and norm(desc or "").startswith("description") and r > 40):
            in_t11 = True
        if re.match(r"^Table 11", str(desc or "")):
            in_t11 = True
        m = re.match(r"^5([A-R])$", sr_s)
        if m:
            t5[T9C_T5_KEYS[ord(m.group(1)) - 65]] = amt(d, sign)
            continue
        m = re.match(r"^7([A-G])$", sr_s)
        if m:
            # Filing: 7E=tax_turn_adj (no rev_sup_ecom row; 0/absent)
            keys = ["annul_turn_adj", "othr_turnovr", "zero_sup", "rev_sup",
                    "tax_turn_adj", "tax_turn_annul", "unrec_tax_turn"]
            t7[keys[ord(m.group(1)) - 65]] = amt(d, sign)
            continue
        m = re.match(r"^9([A-R])$", sr_s)
        if m:
            letter = m.group(1)
            vals = [cell(ws, r, c) for c in (4, 5, 6, 7, 8)]  # taxval,cgst,sgst,igst,cess
            if letter <= "K":
                if any_nonzero(*vals):
                    item = taxhead_dict(*vals)
                    item["desc"] = rate_code(desc, 9)
                    t9_rate.append(item)
            else:
                key = t9_key.get(letter)
                if key:
                    if any_nonzero(*vals[1:]) or key.startswith("tot_") or key == "unrec_amt":
                        t9_rest[key] = taxhead_dict(None, *vals[1:], with_taxval=False)
            continue
        m = re.match(r"^12([A-F])$", sr_s)
        if m:
            t12[T9C_T12_KEYS[ord(m.group(1)) - 65]] = amt(d, sign)
            continue
        m = re.match(r"^6([A-Z])$", sr_s)
        if m and not is_blank(desc) and isinstance(desc, str):
            rsn[6].append(desc.strip())
            continue
        m = re.match(r"^8([A-Z])$", sr_s)
        if m and not is_blank(desc) and isinstance(desc, str):
            rsn[8].append(desc.strip())
            continue
        m = re.match(r"^10([A-Z])$", sr_s)
        if m and not is_blank(desc) and isinstance(desc, str):
            rsn[10].append(desc.strip())
            continue
        m = re.match(r"^13([A-Z])$", sr_s)
        if m and not is_blank(desc) and isinstance(desc, str):
            rsn[13].append(desc.strip())
            continue
        if sr_s == "11" and in_t11:
            vals = [cell(ws, r, c) for c in (4, 5, 6, 7, 8)]
            dn = norm(desc)
            if dn in ("interest", "late fee", "penalty") or dn.startswith("any other amount"):
                key = {"interest": "inter", "late fee": "late_fee",
                       "penalty": "pen"}.get(dn, "oth")
                if any_nonzero(*vals):
                    t11_rest[key] = taxhead_dict(None, *vals[1:], with_taxval=False)
                    if include_addliab:
                        code = {"interest": "INT", "late fee": "LAT",
                                "penalty": "PEN"}.get(dn, "ANO")
                        addlib.append({"val": money(vals[0]) or 0,
                                       "igst": money(vals[3]) or 0,
                                       "cgst": money(vals[1]) or 0,
                                       "sgst": money(vals[2]) or 0,
                                       "cess": money(vals[4]) or 0,
                                       "desc": code})
            else:
                if any_nonzero(*vals):
                    item = taxhead_dict(*vals)
                    item["desc"] = rate_code(desc, 11)
                    t11_rate.append(item)
                    if include_addliab:
                        addlib.append({"val": money(vals[0]) or 0,
                                       "igst": money(vals[3]) or 0,
                                       "cgst": money(vals[1]) or 0,
                                       "sgst": money(vals[2]) or 0,
                                       "cess": money(vals[4]) or 0,
                                       "desc": rate_code(desc, 11)})
            continue
        if sr_s == "16":
            hk = t16_head.get(norm(desc))
            if hk and money(d) is not None:
                t16[hk] = money(d)
            continue
        if sr_s in ("14/15",):
            warn("Filing sheet says Tables 14/15 optional/not furnished; omitted.")
            continue

    aud = {"gstin": gstin, "fp": fp_of(fy), "act_name": ""}
    if fy not in PARTB_RESTRICTED_FY:
        warn(f"FY {fy} outside PARTB_RESTRICTED_FY: portal/utility would require "
             "certificate + signing; not generated here.")
    if t5:
        aud["table5"] = {k: t5.get(k, 0) for k in T9C_T5_KEYS}
    if rsn[6]:
        aud["table6"] = {"rsn": [{"number": f"RSN{i+1}", "desc": t}
                                 for i, t in enumerate(rsn[6])]}
    if t7:
        aud["table7"] = {k: t7.get(k, 0) for k in T9C_T7_KEYS_OLD}
    if rsn[8]:
        aud["table8"] = {"rsn": [{"number": f"RSN{i+1}", "desc": t}
                                 for i, t in enumerate(rsn[8])]}
    t9 = {}
    if t9_rate:
        t9["rate"] = t9_rate
    t9.update(t9_rest)
    if t9:
        aud["table9"] = t9
    if rsn[10]:
        aud["table10"] = {"rsn": [{"number": f"RSN{i+1}", "desc": t}
                                  for i, t in enumerate(rsn[10])]}
    t11 = {"rate": t11_rate}
    t11.update(t11_rest)
    if t11_rate or t11_rest:
        aud["table11"] = t11
    if t12:
        aud["table12"] = {k: t12.get(k, 0) for k in T9C_T12_KEYS}
    if rsn[13]:
        aud["table13"] = {"rsn": [{"number": f"RSN{i+1}", "desc": t}
                                  for i, t in enumerate(rsn[13])]}
    if t16 and any_nonzero(*t16.values()):
        aud["table16"] = {k: t16.get(k, 0) for k in T9C_T16_KEYS if k in t16}
    if include_addliab and addlib:
        aud["add_liab"] = {"tax_pay": addlib}
        warn("Working-layout Table 11 rows were mapped to BOTH table11 and "
             "add_liab.tax_pay (the utility keeps both sections; the Filing sheet "
             "presents one table). Check the portal preview; use --no-addliab to drop add_liab.")
    warn("act_name is blank (not present on the Filing sheet); set it in the "
         "utility/portal if the portal demands it. No certificate/audited_sign "
         "is generated (not needed for PARTB_RESTRICTED_FY years).")
    return {"gstr9cdata": {"audited_data": aud}}, gstin, fy


# ---------------------------------------------------------------------- main
def detect_form(wb):
    names = [norm(n) for n in wb.sheetnames]
    has_9c_utility = any(n.startswith("pt ii (5)") for n in names)
    has_9c_working = any("9c filing" in n for n in names)
    has_9_tables = any(n.startswith("4 outward") for n in names)
    if has_9c_utility or has_9c_working:
        # A combined working file may contain both 9 tables and a 9C Filing
        # sheet; caller picks with --form. Default: 9 if 9 tables present
        # AND the 9C sheet is only a working (not PT sheets).
        if has_9_tables and not has_9c_utility:
            return "9"
        return "9c"
    if has_9_tables:
        return "9"
    return None


def detect_layout(wb, form):
    names = [norm(n) for n in wb.sheetnames]
    if form == "9c":
        if any(n.startswith("pt ii (5)") for n in names):
            return "utility"
        return "working"
    # GSTR-9: utility if a Home sheet with GSTIN at B7 exists
    if "Home" in wb.sheetnames:
        b7 = wb["Home"]["B7"].value
        if isinstance(b7, str) and GSTIN_RE.match(b7.strip().upper()):
            return "utility"
    return "working"


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", help="filled GSTR-9 / GSTR-9C .xlsx/.xlsm file")
    ap.add_argument("--form", choices=["9", "9c", "auto"], default="auto")
    ap.add_argument("--layout", choices=["auto", "utility", "working"], default="auto")
    ap.add_argument("-o", "--output", default=None)
    ap.add_argument("--strict", action="store_true",
                    help="exit non-zero if any warning was raised")
    ap.add_argument("--no-addliab", action="store_true",
                    help="9C working layout: do not duplicate Table 11 into add_liab")
    ap.add_argument("--include-hsn-desc", action="store_true",
                    help="GSTR-9: include HSN desc (utility omits it)")
    ap.add_argument("--both", action="store_true",
                    help="combined file: also emit the other form's JSON "
                         "(only for utility/working combos that contain both)")
    args = ap.parse_args()

    path = Path(args.input)
    if not path.exists():
        raise SystemExit(f"ERROR: input not found: {path}")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    forms = []
    if args.form == "auto":
        f = detect_form(wb)
        if not f:
            raise SystemExit("ERROR: could not detect GSTR-9 vs GSTR-9C from sheet names. "
                             "Pass --form 9 or --form 9c.")
        forms = [f]
        if args.both:
            other = "9c" if f == "9" else "9"
            # only if the other form's sheets exist
            if other == "9c" and any("9c filing" in norm(n) or norm(n).startswith("pt ii (5)")
                                     for n in wb.sheetnames):
                forms.append(other)
            elif other == "9" and any(norm(n).startswith("4 outward") for n in wb.sheetnames):
                forms.append(other)
    else:
        forms = [args.form]

    outputs = []
    for form in forms:
        layout = args.layout
        if layout == "auto":
            layout = detect_layout(wb, form)
        print(f"# form=GSTR-{form} layout={layout} sheets={wb.sheetnames}")
        if form == "9":
            data, gstin, fy = convert_gstr9(wb, layout, args.include_hsn_desc)
            default_name = f"{gstin}_{fy}_R9_Output_Json.json"
        else:
            if layout == "utility":
                data, gstin, fy = convert_gstr9c_utility(wb)
            else:
                data, gstin, fy = convert_gstr9c_working(wb, not args.no_addliab)
            default_name = f"{gstin}_{fy}_R9C_Output_JSON.json"
        outputs.append((form, data, gstin, fy, default_name))

    for form, data, gstin, fy, default_name in outputs:
        if args.output and len(outputs) == 1:
            out = Path(args.output)
        else:
            out = path.parent / default_name
        out.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n",
                       encoding="utf-8")
        tables = [k for k in data.keys()]
        if form == "9c":
            tables = list(data["gstr9cdata"]["audited_data"].keys())
        print(f"# GSTR-{form} gstin={gstin} fy={fy} fp={data.get('fp') if form=='9' else data['gstr9cdata']['audited_data'].get('fp')}")
        print(f"# sections: {tables}")
        if form == "9":
            for k in ("table17", "table18"):
                if k in data:
                    print(f"# {k}: {len(data[k]['items'])} items")
        print(f"# wrote {out} ({out.stat().st_size} bytes)")

    if WARNINGS:
        print(f"# {len(WARNINGS)} warning(s) - see above.")
        if args.strict:
            raise SystemExit(2)
    return 0


if __name__ == "__main__":
    sys.exit(main())
