# Derived JSON maps — GSTR-9 v2.2 / GSTR-9C v2.9 offline utilities

Source of truth: VBA `Write_*` functions in the official utilities
(extracted with `olevba -c`; REA inventoried both `.xlsm` archives:
9 = sha256 `12041a3dc24d…`, 103 entries; 9C = sha256 `b48f1c61…`, 157 entries).
Line numbers refer to the extracted VBA text dumps.

## GSTR-9 (v2.2)

`Export_JSON` (VBA ~7335): writes `{"gstin":Home!B7, "fp":"03"+Left(FY,2)+Right(FY,2)}`
(FY at Home!D7, e.g. `2025-26` → `032026`), then each table only if its input
range is non-blank (CountA). `Variable_Initialize.initiali` (~3653) gives
sheet names/rows/cols; `Write_Table*` give keys. Converter reads by row label
(col B) + header text, which lands on the same cells in both layouts.

### table4 — sheet `4 Outward`, cols F=txval G=camt H=samt I=iamt J=csamt, from row 7
| row (label) | JSON key | fields |
|---|---|---|
| A (7) | `b2c` | txval,iamt,camt,samt,csamt |
| B (8) | `b2b` | same |
| C (9) | `exp` | txval,iamt,csamt |
| D (10) | `sez` | txval,iamt,csamt |
| E (11) | `deemed` | full |
| F (12) | `at` | full |
| G (13) | `rchrg` | full |
| G1 (14) | `ecom` | full |
| I (16) | `cr_nt` | full |
| J (17) | `dr_nt` | full |
| K (18) | `amd_pos` | full |
| L (19) | `amd_neg` | full |

Rows H/M/N are subtotals — not exported.

### table5 — sheet `5 Outward`, col D=txval, from row 7
A→`zero_rtd`, B→`sez`, C→`rchrg`, C1→`ecom_14`, D→`exmt`, E→`nil`, F→`non_gst`,
H→`cr_nt`, I→`dr_nt`, J→`amd_pos`, K→`amd_neg`. (G/L/M/N totals not exported.)

### table6 — sheet `6 ITC availed`, cols E=camt F=samt G=iamt H=csamt, from row 7 (FY24+: A1 row 8, A2 row 9 inserted)
| source | JSON |
|---|---|
| row A1 (only FY24+) | `itc_otr` {iamt,camt,samt,csamt} |
| section B rows +0/+1/+2 (D-type Inputs/Capital Goods/Input Services) | `supp_non_rchrg` [{itc_typ:ip/cg/is,…}] |
| section C +0/+1/+2 | `supp_rchrg_unreg` (same array shape) |
| section D +0/+1/+2 | `supp_rchrg_reg` (same) |
| section E +0/+1 (Inputs, Capital Goods) | `iog` [{itc_typ:ip/cg, iamt, csamt}] |
| row F | `ios` {iamt,csamt} |
| row G | `isd` {full} |
| row H | `itc_clmd` {full} |
| row K | `tran1` {iamt,camt,samt} (no cess in VBA) |
| row L | `tran2` {iamt,camt,samt} |
| row M | `other` {full} |

Rows A, A2, I, J, N, O not exported.

### table7 — sheet `7 ITC Rev`, cols D=camt E=samt F=iamt G=csamt, from row 7
A→`rule37`, A1→`rule37A`, A2→`rule38`, B→`rule39`, C→`rule42`, D→`rule43`,
E→`sec17`, F→`revsl_tran1`, G→`revsl_tran2` (each {iamt,camt,samt,csamt});
`other` = array from H1 rows (desc = col C, i.e. VBA `Chr(Asc(ccol)-1)`),
max 20, inserted dynamically by `add_reversal`.

### table8 — sheet `8 Other ITC`, from row 7, cols D–G as above
C→`itc_inwd_supp`, E→`itc_nt_availd`, F→`itc_nt_eleg`, G→`iog_taxpaid`,
H1→`iog_nxt_yr`. (A/B/D/H/I/J/K not exported.)

### table9 — sheet `9 Tax Paid`, col D only (`txpyble`), rows 7–14
A→`iamt`, B→`camt`, C→`samt`, D→`csamt`, E→`intr`, F→`fee`, G→`pen`, H→`other`.
Cash/ITC split columns are NOT in the upload JSON.

### table10 — sheet `10 to 13 PY trans in current FY` (pre-FY24 name `10 PY trans in current FY`), cols D=txval E=camt F=samt G=iamt H=csamt, rows 6–9
10→`dbn_amd` {txval+heads}, 11→`cdn_amd` {txval+heads},
12→`itc_rvsl` {heads}, 13→`itc_availd` {heads}.

### table14 — sheet `14 Differential tax`, D=payable E=paid (working layout: Paid in F), rows 6–10
A→`iamt`, B→`camt`, C→`samt`, D→`csamt`: **`txpaid` only** in v2.2
(`txpyble` lines commented out — portal auto-computes payable from 10−11);
E→`intr`: {txpyble, txpaid}.

### table15 — sheet `15 Demand & Refunds`, cols D=camt E=samt F=iamt G=csamt H=intr I=pen J=fee, from row 8
A→`rfd_clmd`, B→`rfd_sanc`, C→`rfd_rejt`, D→`rfd_pend` {iamt,camt,samt,csamt};
E→`tax_dmnd`, F→`tax_paid`, G→`dmnd_pend` {iamt,camt,samt,csamt,intr,fee,pen}
(`txval` commented out in v2.2).

### table16 — sheet `16 Comp DS & Goods sent on appr`, D=txval + heads, from row 8
A→`comp_supp` {txval}, B→`deemed_supp` {full}, C→`not_returned` {full}.

### table17/18 — sheets `17 HSN Outward` / `18 HSN Inward`
Utility cols: B=hsn_sc (as text), C=desc (**commented out in VBA — not exported**),
D=UQC description → VLookup `Master!H2:I45` → code, E=qty, F=txval,
G=concessional Yes/No → `isconcesstional` Y/N, H=rt, I=iamt, J=camt, K=samt, L=csamt;
row exported only if col M (Action) = `Add`. If HSN starts `99`, `uqc`/`qty` omitted.
Working layout cols: B/C/D(code)/E/F/G=rt/H=iamt/I=camt/J=samt/K=csamt, no Action/concessional.

JsonConverter semantics (VBA ~2721): Dictionary `Empty` values are skipped;
numbers written bare. Hence converter: blank cell → key omitted; explicit 0 → kept.

## GSTR-9C (v2.9)

`Export_JSON` (VBA ~5194): `{"gstr9cdata":{"audited_data":{"gstin":Home!D9,
"fp":"0320"+Right(FY,2) (FY Home!D10), "act_name":Home!D13,
["isauditor":Y/N only when FY∉PARTB_RESTRICTED], table5, [table6], table7, …,
add_liab, [certificate PB1/PB2 + audited_sign only when FY∉PARTB_RESTRICTED]}}}`.
`PARTB_RESTRICTED_FY = |2020-21|2021-22|2022-23|2023-24|2024-25|2025-26|`.
For restricted FYs the file ends `}}}` — no certificate, no DSC signing
(`Signing_Module.invokeSigning`, SHA256 of canonical string via `wsweb.html`
+ eMudhra signer — Windows/IE only, intentionally not replicated).
Home layout: D9 GSTIN, D10 FY, D11 legal name, D12 trade name, D13 act_name,
D14 auditor Yes/No.

Only the named zero-fill ranges are zero-filled before writing:
`ZeroRange2021`/`ZeroRangeTV2021` (PT III (11) Table 11) and
`ZeroRangeSxtn` (PT IV (16) Table 16) for FY2020-21+
(`ZeroRange`/`ZeroRangeTV` pre-2020-21 variants cover slightly smaller
ranges). Scalar tables (5/7/12) always carry all keys because their
writers read every cell; rate/item rows elsewhere follow the
blank-vs-present rule below.

### table5 — `PT II (5)`, col H, rows 6–23 (A–R)
turnovr, unbil_rev_beg, unadj_adv_end, dmd_sup, crd_nts_issued, trd_dis,
turnovr_apr_jun, unbil_rev_end, unadj_adv_beg, crd_note_acc, adj_dta,
turnovr_comp, adj_turn_sec, adj_turn_fef, adj_turn_othrsn, annul_turn_adj,
annul_turn_decl, unrec_turnovr.

### table6/table8/table10/table13/table15 — reason sheets
`PT II (6)`, `PT II (8)`, `PT III (10)`, `PT IV(13)`, `PT IV (15)`: col C texts →
`{"rsn":[{"number":"RSN1","desc":…},…]}` (amounts on working sheets are reference only).

### table7 — `PT II (7)`, col G, rows 6–13 (FY24+) / 6–12
FY24+: annul_turn_adj, othr_turnovr, zero_sup, rev_sup, **rev_sup_ecom**,
tax_turn_adj, tax_turn_annul, unrec_tax_turn. Older: same minus rev_sup_ecom.
(Working Filing sheet has no ecom row — 7E there is tax_turn_adj.)

### table9 — `PT III (9)`, cols C=tax_val E=cgst F=sgst G=igst I=cess
Rows 7–21 = `rate[]` (A…K1: 5%, 5%(RC), 6%, 12%, 12%(RC), 18%, 18%(RC), 28%,
28%(RC), 40%, 40%(RC), 3%, 0.25%, 0.10%, Others%) with `desc` = VLookup
`Master!D14:E28` codes (`5`, `5RC`, `6`, `12`, `12RC`, `18`, `18RC`, `28`,
`28RC`, `40`, `40RC`, `3`, `0.25`, `0.10`, `Others` — note `0.10` here;
Table 11/AddLiab Master maps use `0.1` for the same label).
FY24+ rows: 22 `oth_ecom`, 23 `inter`, 24 `late_fee`, 25 `pen`, 26 `oth`,
27 `tot_amt_payable`, 28 `tot_amt_paid` (declared in GSTR-9), 29 `unrec_amt`
— each {cgst,sgst,igst,cess}. Pre-FY24: no oth_ecom, rows shift up one.

### table11 — `PT III (11)`, same cols
Rows 7–16 = `rate[]` (5%, 6%, 12%, 18%, 28%, 40%, 3%, 0.25%, 0.10%, Others%;
codes via `Master!H14:I23`). FY24+: row17 `oth_ecom`, 18 `inter`, 19 `late_fee`,
20 `pen`, 21 `oth`. Older: 17–20 without oth_ecom.

### table12 — `PT IV (12)`, col H rows 6–11 (A–F)
itc_avail, itc_book_earl, itc_book_curr, itc_avail_audited, itc_claim, unrec_itc.

### table14 — `PT IV (14)`, D=val F=itc_amt H=itc_avail, rows 6–22 items
`items[]` {val,itc_amt,itc_avail,desc} (desc codes via `Master!U14:V39`
for FY2025-26+, `Master!P14:Q39` earlier: PURCHS, FRTCAR, … — codes, never
the B-label text), then `tot_elig_itc`/`itc_claim`/`unrec_itc` {itc_avail}
at the R/S/T rows (shifted down when `add_expense` rows ANEXP3… are
inserted). Working files usually omit (optional).

### table16 — `PT IV (16)`, col C rows 6–11 (A–F)
cgst, sgst, igst, cess, inter, pen.

### add_liab — `PT V`, D=val F=cgst G=sgst H=igst J=cess, rows 6–24 (FY24+) / 6–23
`{"tax_pay":[{val,igst,cgst,sgst,cess,desc},…]}` desc via `Master!X14:Y32`
(FY25+) / `L14:M32`: rates as above + oth_ecom, INP (Input Tax Credit), INT,
LAT, PEN, ANO, ERP, OUD, OTH, Others%.
Verification block (same object, VBA word rows 27+ col E): place, signatory,
mem_no, date, pan_no, audit_addr{bno,building,city,state,fno,road,district,pin_code}.
Emitted only if those cells are non-blank, and only for FYs outside
`PARTB_RESTRICTED_FY`. The `add_liab` object itself is always written
(`{"tax_pay":[…]}` when any mapped PT V cell is present, else `{}` for
restricted FYs); a blank `val` cell (e-com row) omits the `val` key.

## Portal schema lessons — RT-SCVU101 (epic grill, 2026-12-23)

A converter JSON that passed every internal grill loop was rejected by the
portal with `RT-SCVU101` (schema validation), while the same workbook run
through the official utility macro was schema-accepted. Diffing the two
JSONs (parsed equality) gave the ground-truth schema rules — each row is
one grill iteration asking "what did we not check?":

1. **Table 14 `desc` is a Master CODE** (`PURCHS`, `FRTCAR`, … via
   `Master!U14:V39` FY25+ / `P14:Q39` earlier), never the B-label text.
   *Unchecked before:* grill loop 10 never validated Table 14 descs.
2. **Table 11 is always fully emitted** — Export_JSON zero-fills
   PT III (11) (`ZeroRange2021`/`ZeroRangeTV2021`) and the template ships
   0s, so `{"rate": []}` can never be utility output.
3. **Table 16 is always emitted** (`ZeroRangeSxtn` zero-fill).
4. **`add_liab` is always present** (`Write_AddLiab` opens the object
   unconditionally); blank `val` keys are omitted (JsonConverter skips
   Empty), not emitted as 0.
5. **Blank ≠ zero.** Writers include a row unless every mapped cell is
   `vbNullString`; explicit 0 is present. Collapsing explicit-zero rows
   to absent (the working-layout convention) breaks utility-layout
   fidelity — the two layouts need opposite conventions.
6. **`0.10%` codes differ per table:** Table 9 `0.10` (Master D14:E28)
   vs Table 11/AddLiab `0.1` (Master H14:I23 / X14:Y32).
7. **AddLiab label variants:** `...(GSTR9)` (no hyphen) → `ANO`; the long
   e-commerce label → `oth_ecom` (Master X14:Y32 verbatim in
   `master-desc-maps.csv`).
8. **Reason texts:** utility `HashChk*` blocks characters outside
   `[A-Za-z0-9(),'.+-_&/=@?[] ]` (`:`/`;` fail Export_JSON generation).
9. **Table 14 added-expense rows** (`ANEXP3…`) shift the R/S/T totals —
   locate totals by col-A label, never by fixed row numbers.
10. **The grill itself must not crash** on stale/hand-edited JSON (the
    working-layout fallback in loop 2 called `sys.exit`); a verifier that
    dies silently is worse than no verifier.

Machine-readable schema: `utility-schema-9c-v2.9.json`; verbatim Master
lookups: `master-desc-maps.csv`; REA artifact inventory (zip SHA-256
`e86c7165…018a`, xlsm SHA-256 `b48f1c61…0b5`): `rea-utility-inventory.json`.
Regenerate all three with `scripts/extract_utility_schema.py` against a
fresh copy of the official utility.

## Working-layout (portal-style) differences handled

- GSTIN/FY in a header block on each sheet (C4/C5) instead of `Home`.
- Data offset +3/+4 rows vs utility; extra reconciliation/note blocks below
  the main table (ignored — first label occurrence wins).
- Table 14 Paid in col F (gap col E); HSN rate in G, taxes H–K, no
  concessional/Action columns; UQC already a code; 9C `GSTR-9C Filing`
  sheet with Sr codes and a portal Sign column.
