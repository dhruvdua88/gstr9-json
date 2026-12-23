"""Extract the GSTR-9C v2.9 utility JSON schema into references/.

Source of truth (no client data involved):
  * the shipped official utility workbook (Master desc-code lookups and
    defined names such as ZeroRange2021 / ZeroRangeSxtn), inventoried with
    REA (`rea inspect-artifact`, evidence in references/rea-utility-inventory.json)
  * the VBA Write_Table* / Export_JSON functions (see references/mapping.md)

Usage:
    python scripts/extract_utility_schema.py <GSTR_9C_Offline_Utility.xlsm> \
        [--rea-xlsm rea_xlsm.json] [--rea-zip rea_zip.json]

Writes (next to ../references by default):
    utility-schema-9c-v2.9.json   machine-readable schema + writer rules
    master-desc-maps.csv          every Master label->code lookup, verbatim
    rea-utility-inventory.json    sanitized REA inventory (only with --rea-*)
"""
import argparse
import csv
import hashlib
import json
import sys
from pathlib import Path

import openpyxl

# VBA VLookup ranges (Write_Table9/11/14, Write_AddLiab in Export_JSON_Module)
DESC_RANGES = {
    "table9": ("Master!D14:E28", 4, 5),
    "table11": ("Master!H14:I23", 8, 9),
    "table14_pre_fy25": ("Master!P14:Q39", 16, 17),
    "table14_fy25": ("Master!U14:V39", 21, 22),
    "add_liab_pre_fy25": ("Master!L14:M32", 12, 13),
    "add_liab_fy25": ("Master!X14:Y32", 24, 25),
}
ZERO_FILL_RANGES = ["ZeroRange", "ZeroRange2021", "ZeroRangeTV",
                    "ZeroRangeTV2021", "ZeroRangeSxtn"]
PARTB_RESTRICTED_FY = ["2020-21", "2021-22", "2022-23", "2023-24", "2024-25", "2025-26"]


def master_map(ws, col_label, col_code, first=14, last=39):
    out = {}
    for r in range(first, last + 1):
        label = ws.cell(row=r, column=col_label).value
        code = ws.cell(row=r, column=col_code).value
        if label is not None and str(label).strip() != "" and code is not None:
            out[str(label).strip()] = str(code).strip()
    return out


def sanitize_rea(path):
    """REA inspect-artifact JSON -> client-free inventory summary."""
    try:
        data = json.loads(Path(path).read_text(encoding="utf-16"))
    except Exception:
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
        except Exception as e:  # noqa: BLE001
            print(f"warning: cannot parse REA file {path}: {e}", file=sys.stderr)
            return None
    subj = data.get("subject") or {}
    digest = (subj.get("digest") or {}).get("sha256")
    name = Path(subj.get("name") or "artifact").name
    members = []
    # REA archive graph: occurrences carry logical_path + artifact_id,
    # nodes carry sha256 by artifact_id. Join them; drop the "." root.
    try:
        inner = data["normalized_result"]["substeps"][0]["evidence"]["normalized_result"]
        node_sha = {n.get("artifact_id"): n.get("sha256")
                    for n in inner.get("nodes", []) if n.get("sha256")}
        for occ in inner.get("occurrences", []):
            lp = occ.get("logical_path")
            if lp and lp != "." and occ.get("artifact_id") in node_sha:
                members.append({"member": lp.replace("\\", "/"),
                                "sha256": node_sha[occ["artifact_id"]]})
    except Exception:  # noqa: BLE001 - fall back to a generic walk
        pass
    if not members:
        def collect(obj):
            if isinstance(obj, dict):
                nm = obj.get("name") or obj.get("path")
                dg = obj.get("sha256") or (obj.get("digest") or {}).get("sha256")
                if nm and dg and isinstance(nm, str) and "/" in nm:
                    members.append({"member": nm.replace("\\", "/"), "sha256": dg})
                for v in obj.values():
                    collect(v)
            elif isinstance(obj, list):
                for v in obj:
                    collect(v)

        collect(data.get("normalized_result") or {})
    seen, uniq = set(), []
    for m in members:
        if m["member"] not in seen:
            seen.add(m["member"])
            uniq.append(m)
    return {
        "artifact": name,
        "sha256": digest,
        "evidence_id": data.get("evidence_id"),
        "operation": (data.get("normalized_result") or {}).get("operation")
        or ((data.get("normalized_result") or {}).get("substeps") or [{}])[0].get("operation"),
        "members": sorted(uniq, key=lambda m: m["member"]),
        "member_count": len(uniq),
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("xlsm", help="official GSTR_9C_Offline_Utility.xlsm")
    ap.add_argument("--rea-xlsm", help="REA inspect-artifact JSON for the .xlsm")
    ap.add_argument("--rea-zip", help="REA inspect-artifact JSON for the utility .zip")
    ap.add_argument("-o", "--outdir", default=str(Path(__file__).resolve().parent.parent / "references"))
    a = ap.parse_args()

    raw = Path(a.xlsm).read_bytes()
    wb = openpyxl.load_workbook(a.xlsm, keep_vba=True, data_only=True, read_only=True)
    master = wb["Master"]
    desc_maps = {}
    ranges = {}
    # row spans per map (VBA VLookup ranges)
    spans = {"table9": 28, "table11": 23, "table14_pre_fy25": 39,
             "table14_fy25": 39, "add_liab_pre_fy25": 32, "add_liab_fy25": 32}
    for key, (rng, cl, cc) in DESC_RANGES.items():
        desc_maps[key] = master_map(master, cl, cc, 14, spans[key])
        ranges[key] = rng

    defined = {}
    for dn in wb.defined_names.values():
        if dn.name in ZERO_FILL_RANGES:
            defined[dn.name] = dn.attr_text

    outdir = Path(a.outdir)
    outdir.mkdir(parents=True, exist_ok=True)

    schema = {
        "utility": "GSTR-9C Offline Tool v2.9 (Export_JSON -> Write_Table*)",
        "artifact_xlsm_sha256": hashlib.sha256(raw).hexdigest(),
        "artifact_xlsm_bytes": len(raw),
        "root": {"gstr9cdata": {"audited_data": "AUDITED_DATA"}},
        "fp_format": "'0320' + Right(FY, 2)  (FY 2025-26 -> 032026)",
        "partb_restricted_fy": PARTB_RESTRICTED_FY,
        "partb_restricted_note": (
            "For these FYs the utility writes no Part-B certificate and no "
            "audited_sign; add_liab carries no place/signatory/audit_addr."),
        "audited_data_sections": {
            "always_present": ["gstin", "fp", "act_name", "table5", "table7",
                               "table11", "table12", "table16", "add_liab"],
            "present_when_filled": ["table6", "table8", "table9", "table10",
                                    "table13", "table14", "table15"],
            "table11_note": (
                "Export_JSON zero-fills PT III (11) (ZeroRange2021 / "
                "ZeroRangeTV2021) before writing, so table11 always carries "
                "all 10 rate rows plus oth_ecom/inter/late_fee/pen/oth, "
                "even when every amount is 0."),
            "table16_note": (
                "ZeroRangeSxtn zero-fills PT IV (16) C6:G11 before writing, "
                "so table16 is always present."),
            "add_liab_note": (
                "Write_AddLiab always writes the add_liab object. tax_pay "
                "items appear for rows whose mapped cells are not all blank; "
                "a blank val cell (e-com row) omits the val key entirely."),
        },
        "writer_inclusion_rule": (
            "A rate/item row is written unless every mapped cell is blank "
            "(VBA: Cells(...) = vbNullString). Explicit 0 is present and "
            "is written as 0. Blank-vs-zero is therefore significant - "
            "converters must not collapse explicit zeros to absent rows "
            "for the utility layout."),
        "zero_fill_defined_names": defined,
        "desc_code_master_ranges": ranges,
        "desc_codes": desc_maps,
        "json_converter_semantics": (
            "VBA JsonConverter skips Empty dictionary values: a blank cell "
            "omitted its key; an explicit 0 cell writes 0."),
        "reason_text_allowed_chars": (
            "HashChk* in Export_JSON: [A-Za-z0-9(),'.+-_&/=@?[] ] plus space; "
            "':' and ';' block generation in the utility."),
    }
    (outdir / "utility-schema-9c-v2.9.json").write_text(
        json.dumps(schema, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    with open(outdir / "master-desc-maps.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["map", "master_range", "label", "code"])
        for key in DESC_RANGES:
            for label, code in desc_maps[key].items():
                w.writerow([key, ranges[key], label, code])

    rea = {}
    for label, p in (("xlsm", a.rea_xlsm), ("zip", a.rea_zip)):
        if p:
            s = sanitize_rea(p)
            if s:
                rea[label] = s
    if rea:
        (outdir / "rea-utility-inventory.json").write_text(
            json.dumps(rea, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(f"wrote {outdir / 'utility-schema-9c-v2.9.json'}")
    print(f"wrote {outdir / 'master-desc-maps.csv'}")
    if rea:
        print(f"wrote {outdir / 'rea-utility-inventory.json'}")


if __name__ == "__main__":
    main()
