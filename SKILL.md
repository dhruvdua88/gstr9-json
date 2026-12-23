---
name: gstr9-9c-json
description: Convert a filled GSTR-9 or GSTR-9C Excel workbook into the portal upload JSON (R9_Output_Json / R9C_Output_JSON), without opening the Windows offline utility. Use when Dhruv says "GSTR-9 JSON", "9C JSON", "generate JSON for GSTR 9/9C", "convert this GSTR9 excel to JSON", "upload JSON for annual return", or hands over a filled GSTR-9/GSTR-9C workbook (official offline-utility .xlsm OR a working/portal-style .xlsx with sheets like '4 Outward', '17 HSN Outward', 'GSTR-9C Filing'). The mapping was reverse-engineered (REA + VBA extraction) from the official GSTR-9 Offline Tool v2.2 and GSTR-9C Offline Tool v2.9 macros (Export_JSON -> Write_Table*), so the JSON keys and cell feeds replicate the utility exactly. Prints a coverage/warning report; never invents a DSC signature.
---

# GSTR-9 / 9C Excel → JSON

One converter script, two forms, two layouts each:

| Input | Layouts supported |
|---|---|
| GSTR-9 | (a) filled official utility `.xlsm` (sheet `Home`, GSTIN at B7, FY at D7) · (b) working/portal-style `.xlsx` (GSTIN/FY header on each table sheet, data rows shifted, e.g. prepared working files) |
| GSTR-9C | (a) filled official 9C utility `.xlsm` (`Home!D9/D10`, sheets `PT II (5)` … `PT V`) · (b) working file with a `GSTR-9C Filing` sheet (Sr codes 5A…, 7A…, 9A…, Table 11, 12A…, reasons, Table 16) |

The converter is **label + header driven** for GSTR-9 (finds rows by the
B-column table label `A/B/C…/10/11/12/13` and columns by header text like
`Central Tax`, `Taxable Value`), so both layouts — and future template
row shifts — work. Fixed utility cell addresses are only a fallback.

## Run it

```bash
python3 ~/.agents/skills/gstr9-9c-json/scripts/gstr9_9c_to_json.py INPUT.xlsx
python3 ~/.agents/skills/gstr9-9c-json/scripts/gstr9_9c_to_json.py INPUT.xlsx --form 9
python3 ~/.agents/skills/gstr9-9c-json/scripts/gstr9_9c_to_json.py INPUT.xlsx --form 9c
python3 ~/.agents/skills/gstr9-9c-json/scripts/gstr9_9c_to_json.py INPUT.xlsx --both   # combined 9+9C working file
```

- Auto-detects form (9 vs 9C) and layout (utility vs working) from sheet names.
- Default output sits next to the input:
  `{GSTIN}_{FY}_R9_Output_Json.json` / `{GSTIN}_{FY}_R9C_Output_JSON.json`.
  Override with `-o out.json`.
- Prints `# sections: [...]`, HSN item counts, and every WARNING to stderr.
  Re-read the warnings before handing the JSON over — they are the
  "verify on the portal preview" list.
- Options: `--strict` (fail on warnings), `--no-addliab` (9C working layout:
  don't also emit `add_liab`), `--include-hsn-desc` (GSTR-9: emit HSN `desc`;
  the utility omits it), `--layout utility|working` (force), `--recalc`
  (recalculate uncached formula cells via LibreOffice headless — see Limits).

Requires `openpyxl` only. Read-only mode; the input is never modified.

## Grill every JSON (10 loops) — always run after converting

```bash
python3 ~/.agents/skills/gstr9-9c-json/scripts/grill_verify.py INPUT.xlsx R9.json R9C.json
# single form: grill_verify.py INPUT.xlsx R9.json
```

Exit 1 if any loop FAILs. Loops recompute from the source cells independently
of the converter, so converter bugs surface as mismatches:

1. **Parse + schema** — JSON parses; GSTIN regex, `fp` format, only utility keys.
2. **Determinism** — file on disk == fresh converter output (catches stale/hand-edited JSON).
3. **Tables 4/5 tie-out** — JSON A…G1 sums vs sheet H subtotal; Table 5 vs G/L.
4. **Tables 6/9/10 spot tie-outs** — per-head amounts vs sheet cells (6A1, T9 payable, T10 rows).
5. **HSN completeness** — sheet row count + txval/tax column sums vs JSON items.
6. **HSN validity** — HSN format, UQC codes, qty for goods, `tax ≈ txval × rt%`
   (the utility's EM9 check), duplicate (HSN,UQC,rate) rows (EM21).
7. **No drops / no junk** — no non-zero source entry missing from JSON; no all-zero entries.
8. **Number hygiene** — finite numbers, money ≤2dp, 9C size < 5 MB.
9. **Cross-form ties (9 ↔ 9C)** — 5Q turnover vs 4N+5M−4G−4G1; 9Q vs sheet Total Tax
   Paid; 12E ITC claim vs Table 6O total (catches doubled/halved ITC workings).
10. **9C internal arithmetic** — 5P/5R, 7E/7G, 9P rate sums, 9R=Q−P, 12D/12F;
    reason numbering `RSN1…n`; rate `desc` codes valid; unreconciled amounts
    must have reasons.

WARN = source-data suspicion worth a human look (e.g. 5% tax entered against an
18% HSN rate). FAIL = do not file until fixed. The verifier never silently
"fixes" source values — it reports them.

## Error-reduction hardening (10 improvement loops, v2)

Each loop targeted a concrete error mode found by adversarial testing;
all are now in the converter/verifier:

1. **Uncached-formula detector + `--recalc`** — counts formula cells lacking
   cached values (library-built files), warns by sheet, and can recalculate a
   copy headlessly via LibreOffice (seeded always-recalc profile).
2. **Header-row anchoring** — column mapping is anchored on the row matching
   the most header fields (title rows like “HSN wise summary…” can no longer
   hijack columns); neighbours ±1 row cover two-row headers.
3. **Label-search priority** — column-B labels win over column-A anywhere in
   the sheet (no stray `A` in col A above a table hijacking the real label).
4. **Table 6 sub-rows typed by their Type text** (Inputs/Capital Goods/Input
   Services), not by position — a section filled only on its last sub-row is
   no longer mislabelled `ip`.
5. **UQC normalization** — case/space-insensitive description→code lookup
   (workbook Master + embedded fallback map of all 45 UQC descriptions);
   unknown UQC values warn instead of passing silently.
6. **FY/GSTIN robustness** — FY variants normalized (`FY2025-26`, en-dash,
   `2025-2026`); multiple GSTINs in headers now warn instead of silently
   picking the most frequent.
7. **Header spelling variants** — `Tax Payable`/`Amount Paid` accepted for
   Table 14 payable/paid columns (substring match for `payable`).
8. **9C working-layout resilience** — sign column located by its
   “Sign on portal” header (not assumed column I); Table 7 handles a
   `rev_sup_ecom` (9(5)) row shifting 7E–7H correctly.
9. **Reason/add-liab hygiene (9C utility)** — reason sheets scanned as a
   contiguous block (stray notes below can't become RSN items);
   `add_liab` descriptions normalized to codes with a warning if unknown.
10. **Output safety + verifier depth** — atomic JSON writes (temp + rename,
    never a half-written file); ≥13-digit amounts warn (portal regex limit);
    unsupported extensions (.xls/.xlsb) fail with a clear message; grill now
    also checks the 19,000-item guidance and the 7F cross-form tie
    (4N−4G−4G1).

## What it produces

**GSTR-9** — `{"gstin": "...", "fp": "032526", "table4": {...}, ...}` exactly as
`Write_Table4…18` in the v2.2 utility builds it:
`table4` (b2c/b2b/exp/sez/deemed/at/rchrg/ecom/cr_nt/dr_nt/amd_pos/amd_neg),
`table5`, `table6` (incl. `supp_*`/`iog` arrays with `itc_typ` ip/cg/is,
`itc_otr` for 6A1, `ios/isd/itc_clmd/tran1/tran2/other`),
`table7` (rule37/37A/38/39/42/43/sec17/revsl_tran1/2/other[]),
`table8`, `table9` (txpyble only), `table10` (dbn_amd/cdn_amd/itc_rvsl/itc_availd),
`table14` (txpaid; `intr` also txpyble — v2.2 utility behaviour),
`table15`, `table16`, `table17/18` (`items[]`).

**GSTR-9C** — `{"gstr9cdata": {"audited_data": {"gstin", "fp", "act_name",
table5, table6?, table7, table8?, table9?, table10?, table11?, table12,
table13?, table14?, table15?, table16?, add_liab?}}}` as `Export_JSON` in the
v2.9 utility builds it, incl. rate `desc` codes (`5%→5`, `5% (RC)→5RC`, …).

Full key→cell maps: [references/mapping.md](references/mapping.md).

## Rules baked in (from the VBA, not guesses)

- **Money rounded to 2dp** (half-up); qty/rate cleaned of float noise.
  Excel formula noise like `19007429703.309975` becomes `19007429703.31`.
- **Blank vs zero (utility layout)**: a row is written unless every mapped
  cell is blank (`vbNullString` test in VBA) — explicit `0` is present and
  written. Collapsing explicit-zero rows to absent fails portal schema
  validation. **Working layout** is the opposite convention: 0-filled
  Filing sheets use zero = absent. Within an included entry, blank keys are
  dropped (the VBA JsonConverter skips `Empty` — e.g. a blank add_liab
  `val`), explicit `0` keys are kept.
- **Always-emitted 9C sections (utility layout)**: Table 11 (Export_JSON
  zero-fills PT III (11) via `ZeroRange2021`/`ZeroRangeTV2021` before
  writing) and Table 16 (`ZeroRangeSxtn`) are emitted in full even when
  all-zero; `add_liab` is always present (`{}` when PT V is entirely blank
  for PARTB_RESTRICTED FYs). Emitting `{"rate": []}`, omitting table16 or
  add_liab fails portal schema **RT-SCVU101** — proven against the official
  macro JSON (parsed equality) and a live portal upload.
- **Desc codes are Master VLookup codes, never label text**: Table 9
  (`Master!D14:E28`, note `0.10` for 0.10%), Table 11 (`H14:I23`, `0.1`),
  Table 14 (`U14:V39` FY2025-26+ / `P14:Q39`; `PURCHS`, `FRTCAR`, …),
  add_liab (`X14:Y32` FY25+ / `L14:M32`). Verbatim maps:
  `references/master-desc-maps.csv`, generated by
  `scripts/extract_utility_schema.py` from the shipped utility workbook.
- **Reason texts**: utility `HashChk*` allows only
  `[A-Za-z0-9(),'.+-_&/=@?[] ]` — `:`/`;` block Export_JSON. Converter and
  grill both warn/fail on offending reason text; sanitise before upload.
- **HSN (Tables 17/18)**: rows with HSN `99*` (services) omit `uqc`/`qty`
  (utility rule). UQC accepts a code (`NOS`, `SQF`) as-is or a description
  resolved via the workbook's `Master` sheet. `isconcesstional` is emitted
  only when the sheet has that column (utility layout, col G); working
  layouts without it are flagged with a WARNING. If an Action column exists
  and any row says `Add`, only `Add` rows are taken (utility behaviour);
  if none say `Add` but HSN rows exist, they're included with a WARNING
  (file likely not saved through the macro).
- **GSTR-9C signs**: `(+)/(-)` rows on the Filing sheet are emitted as
  positive amounts (portal entry convention); `(=)`/`(+/-)` rows keep their
  sign. Table 12C therefore flips sign correctly.
- **9C Table 11 / add_liab (working layout only)**: the Filing sheet presents
  one Table 11; the utility JSON keeps both `table11` and `add_liab.tax_pay`,
  so working-layout rows are mapped to both (WARNING printed; `--no-addliab`
  drops the duplicate).

## Hard limits — read before promising upload-readiness

1. **GSTR-9C signing**: for FY 2020-21…2025-26 the utility writes *no*
   certificate and *no* `audited_sign` (`PARTB_RESTRICTED_FY`) — this tool's
   9C JSON is upload-shaped for those years. For FY 2017-18…2019-20 the
   utility adds Part-B certificate text plus a DSC `audited_sign` obtained
   via Internet Explorer + eMudhra signer on Windows. **This tool does not
   replicate that** (no fake signatures, ever) — it warns and produces the
   data sections only. Use the official utility on Windows for those FYs.
2. **act_name (9C)**: utility layout reads `Home!D13`; the working Filing
   sheet has no Act field, so `act_name` is `""` with a WARNING. Fill it in
   the utility/portal if the portal demands it.
3. **Table 14 txpyble (GSTR-9)**: v2.2 utility emits only `txpaid` for
   IGST/CGST/SGST/Cess rows (txpyble is auto-computed by the portal from
   Tables 10–11) and both keys for Interest. Replicated as-is.
4. **Cached values**: normally the workbook was saved by an app that caches
   formula results (Excel/WPS/LibreOffice all do) and input cells are hard
   values. A file built/modified purely with libraries (openpyxl writes
   formulas *without* cached values) reads formula cells as blank, silently
   dropping entries. The converter now **detects** this (counts uncached
   formula cells in the table area and warns by sheet). Fix by opening +
   saving in Excel/WPS/LibreOffice, or rerun with `--recalc`, which
   recalculates a copy via headless LibreOffice (throwaway profile seeded
   with `OOXMLRecalcMode=0`; original file untouched).
5. Always preview on the GST portal (JSON upload → preview PDF) before
   filing; this tool replicates the utility, it does not re-validate the
   return (that's the utility's Validate_* macros / portal's job).
   **Working layout limitation:** the Filing-sheet converter omits Tables
   14/15 by design (the Filing sheet marks them optional/not furnished and
   the converter warns) — for a complete, portal-proven 9C use the filled
   official utility workbook, which carries every section.
6. **Epic grill (10 loops, ask what you didn't check):** after fixing any
   schema/validation error, rerun the full suite (unit tests + grill +
   parsed-equality diff against official-macro JSON where available) and
   explicitly name the next unchecked surface before declaring done.
   The 2026-12-23 RT-SCVU101 post-mortem loops were: (1) official-vs-repo
   JSON diff, (2) add_liab desc variants, (3) blank-vs-zero synthetics,
   (4) grill-on-stale-JSON must FAIL not crash, (5) synthetic-builder
   label completeness, (6) docs vs code drift, (7) REA inventory
   sanitisation (no local paths/client data), (8) working-layout
   regressions, (9) cross-form ties vs filed GSTR-9 Extract figures,
   (10) raw-schema regeneration from a pristine utility copy. Full
   findings: `references/mapping.md` → "Portal schema lessons (RT-SCVU101)".
7. **Raw schema files**: `references/utility-schema-9c-v2.9.json`,
   `references/master-desc-maps.csv`, `references/rea-utility-inventory.json`
   — regenerate from a fresh official utility copy with
   `scripts/extract_utility_schema.py <GSTR_9C_Offline_Utility.xlsm>
   [--rea-xlsm rea.json] [--rea-zip rea.json]`. Never commit client
   workbooks/JSON (`.gitignore` covers `*.xlsm` and `*_R9C_Output_JSON*.json`).

## Provenance (REA / reverse engineering)

- Both utilities opened with REA (`open_binary` + `inspect_artifact`):
  GSTR-9 xlsm sha256 `12041a3d…f90` (103 entries), GSTR-9C xlsm sha256
  `b48f1c61…0b5` (157 entries), no integrity contradictions.
- VBA source extracted (`olevba -c`) and read: `Export_JSON`, `Write_Table*`,
  `ImportJsonto*` (reverse maps used to cross-check), `Variable_Initialize`
  (sheet names / rows / columns). Derived maps are in
  [references/mapping.md](references/mapping.md) with VBA line references.
- Tested on a real FY2025-26 working file (both forms, all 10 grill loops)
  and on synthetic filled copies of both official utility templates. The
  grill loops pass on converter output; on the real file they flagged two
  genuine source-data issues (wrong spreadsheet SUM ranges doubling an ITC
  total; 5% tax entered against an 18% HSN rate), both diagnosable from the
  grill report alone.
