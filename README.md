# GSTR-9 JSON — Excel → portal upload JSON for GSTR-9 & GSTR-9C

![Python](https://img.shields.io/badge/python-3.9%2B-blue) ![Deps](https://img.shields.io/badge/deps-openpyxl%20only-green) ![License](https://img.shields.io/badge/license-MIT-lightgrey)

Convert a filled **GSTR-9** or **GSTR-9C** Excel workbook into the JSON you
upload on the GST portal (`R9_Output_Json` / `R9C_Output_JSON`) — without
opening the Windows offline utility.

The JSON key→cell mapping was reverse-engineered from the official
instrumentation: archives inventoried with [REA](https://github.com/morluto/rea)
(reverse-engineering agent) and the VBA `Export_JSON → Write_Table*`
functions of the GSTR-9 Offline Tool v2.2 and GSTR-9C Offline Tool v2.9 read
directly. Derived maps with VBA line references are in
[`references/mapping.md`](references/mapping.md). No utility code or binaries
are included — this is a clean-room reimplementation of the output format.

## Supported inputs

| Form | Layouts |
|---|---|
| GSTR-9 | Filled official utility `.xlsm` (Home sheet, GSTIN B7 / FY D7) **and** working/portal-style `.xlsx` (GSTIN/FY header per sheet, shifted rows) |
| GSTR-9C | Filled official 9C utility `.xlsm` (`PT II (5)` … `PT V`) **and** working files with a `GSTR-9C Filing` sheet (Sr codes 5A…, 7A…, 9A…, Table 11, 12A…) |

GSTR-9 reading is label+header driven (row labels in column B, tax columns by
header text), so both layouts — and future template row shifts — work.

## Usage

```bash
pip install openpyxl

# auto-detect form + layout; output lands next to the input
python3 scripts/gstr9_9c_to_json.py GSTR9.xlsx
python3 scripts/gstr9_9c_to_json.py GSTR9.xlsx --form 9
python3 scripts/gstr9_9c_to_json.py GSTR9C.xlsx --form 9c
python3 scripts/gstr9_9c_to_json.py combined.xlsx --both   # 9 + 9C in one file
```

Options: `-o out.json`, `--strict` (fail on warnings), `--no-addliab`,
`--include-hsn-desc`, `--layout utility|working`.

## Grill loops — verify every JSON (10 loops)

```bash
python3 scripts/grill_verify.py GSTR9.xlsx 07XXXXX0000X1Z5_2025-26_R9_Output_Json.json \
                               07XXXXX0000X1Z5_2025-26_R9C_Output_JSON.json
```

Exit code 1 if any loop FAILs. Loops recompute independently from source
cells: schema/GSTIN/fp validity · regeneration determinism · Tables 4/5
subtotal tie-outs · Tables 6/9/10 spot tie-outs · HSN row/column completeness ·
HSN validity (tax ≈ txval × rate, duplicate HSN+UQC+rate) · no dropped non-zero
entries or all-zero junk · number hygiene (≤2dp, <5 MB) · **cross-form 9↔9C
ties** (turnover, amount paid, ITC claim vs Table 6O) · 9C internal arithmetic
(5P/5R/7E/9P/9R/12D/12F) + reason numbering + rate codes. The verifier never
silently “fixes” source values — it reports them (it caught, on a real file,
a spreadsheet `SUM` spanning a TOTAL column and doubling an ITC total, and
5%-tax rows entered at an 18% HSN rate).

## Portal schema (RT-SCVU101) — raw schema files

The portal rejects schema-invalid 9C JSON with **RT-SCVU101**. The schema
authority is the official utility itself (VBA `Write_Table*` + Master
lookups + Export_JSON zero-fill ranges), inventoried with REA:

- `references/utility-schema-9c-v2.9.json` — machine-readable schema and
  writer inclusion rules (blank-vs-zero, always-emitted Table 11/16/add_liab)
- `references/master-desc-maps.csv` — every Master desc-code lookup verbatim
- `references/rea-utility-inventory.json` — sanitized REA inventory of the
  shipped utility zip/xlsm (SHA-256 `e86c7165…018a` / `b48f1c61…0b5`)
- `references/mapping.md` — VBA-derived maps + the 10-loop epic-grill
  post-mortem of every schema error caught and fixed

Regenerate the three raw files from a pristine utility copy:

```bash
rea inspect-artifact GSTR_9C_Offline_Utility.zip --format json > rea_zip.json
rea inspect-artifact GSTR_9C_Offline_Utility.xlsm --format json > rea_xlsm.json
python3 scripts/extract_utility_schema.py GSTR_9C_Offline_Utility.xlsm \
    --rea-zip rea_zip.json --rea-xlsm rea_xlsm.json
```

Key rules the portal enforces (all fixed in the converter): Table 14
`desc` values are Master **codes** (`PURCHS`, …) not label text; Table 11,
Table 16 and `add_liab` are always emitted for the utility layout
(zero-filled before writing); explicit `0` cells are present rows while
blank cells are absent rows; Table 9's 0.10% code is `0.10` (Table 11's
is `0.1`). The patched converter's output was verified **parsed-equal to
the official v2.9 macro JSON** generated from the same filled workbook,
and schema-accepted by the portal on upload. Data-level validation
against the filed GSTR-9 (Extract figures for 9Q/12E/…, Table 13/15
rounding reasons, supporting documents) remains the preparer's job —
preview the draft PDF before filing, and never file from an unverified
draft.

## Tests

```bash
python -m unittest discover -s tests -v
```

Regression tests (synthetic workbooks, no client data) cover: FY `2025-2026`
→ `fp` `032026`; two-row headers where a comparison block to the right also
has a "Taxable Value" column; and Table 17/18 sheets with adjustment rows,
sub-totals and a second (portal) block below the annual list — the list
stops at the first `Total` row or repeated `HSN Code` header, and rows with
the same HSN + UQC + rate are merged into one line (portal error EM21).
GSTR-9C working sheets need not follow the reference `GSTR-9C Filing`
layout: a sheet named like `GSTR-9C` with Sr codes in column A, bare `+`/`-`
signs, GSTIN inside header text, Table 11 rows `11a`…`11f` and uncoded
Table 16 rows is read the same way. The verifier ties 5Q/7F to GSTR-9
5N/(4N−4G) **plus Tables 10−11**, 12E to **7J** (6O less 7I), and 9Q to
Table 9 paid **plus Table 14** (CBIC instructions), and accepts 9R as Q−P or P−Q.

## Use as an agent skill

`SKILL.md` at the repo root is the skill definition. Install by cloning into
your skills directory, e.g.:

```bash
git clone https://github.com/<you>/gstr9-json ~/.agents/skills/gstr9-json
# or symlink: ln -s "$PWD/gstr9-json" ~/.claude/skills/gstr9-json
```

Then tell your agent “GSTR-9 JSON for this file” and attach the workbook.

## Limits (read before filing)

- **GSTR-9C signing:** FY2020-21…2025-26 needs no certificate/signature in
  JSON (utility `PARTB_RESTRICTED_FY`) — output is upload-shaped. FY2017-18…
  2019-20 requires the Part-B certificate + DSC `audited_sign` (IE + eMudhra
  signer on Windows); this tool warns and emits data sections only. It never
  fabricates signatures.
- **Cached values:** the workbook should have been saved by Excel/WPS/LibreOffice
  (formula cells need cached results). Library-generated files (openpyxl-only)
  read formula cells as blank — the converter detects this and warns by sheet;
  fix by opening + saving in a spreadsheet app, or rerun with `--recalc`
  (headless LibreOffice recalculation of a copy).
- Always preview the uploaded JSON on the GST portal before filing.

## Layout

- `scripts/gstr9_9c_to_json.py` — converter (9 + 9C, utility + working layouts)
- `scripts/grill_verify.py` — 10-loop independent verifier
- `scripts/extract_utility_schema.py` — regenerates the raw schema files from the official utility workbook
- `references/mapping.md` — VBA-derived key→cell maps for both utilities
- `references/utility-schema-9c-v2.9.json` — machine-readable 9C v2.9 schema + writer rules
- `references/master-desc-maps.csv` — verbatim Master desc-code lookups
- `references/rea-utility-inventory.json` — sanitized REA inventory of the shipped utility artifacts
- `SKILL.md` — agent skill definition

## License

MIT
