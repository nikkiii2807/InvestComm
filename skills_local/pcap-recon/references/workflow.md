# PCAP Reconciliation — Full Workflow

This document describes the end-to-end process for building a quarterly PCAP recon master file from Citco PCAP notices, a shadow workpaper, and a nav pack.

## Step 0 — Input detection

User uploads land in `/mnt/user-data/uploads/`. **All three of the following are required** for a complete run; if any are missing, ask the user for the remaining file(s) before invoking the orchestrator.

| File pattern | Type |
|---|---|
| `*PCAP*.pdf`, `*Combined*.pdf`, `*Capital*Account*.pdf`, anything ending `.pdf` with "Citco" branding | Citco PCAP PDF |
| `*Quarterly*Workpaper*.xlsx`, `*[QE date]*.xlsx`, file with tabs like `[date] PCAPs`, `QTD Allocation` | Shadow workpaper |
| `*NAV*Pack*.xlsx`, `*Investran*.xlsx`, file with tabs `Partners Allocation`, `Investran Allocation - QTD`, `Investran Allocation - YTD` | Nav pack |

If a tieout file from a prior turn exists in `/mnt/user-data/uploads/` (user is iterating on the existing recon, not building fresh), use it as the base instead of starting fresh.

## Step 1 — Extract Citco PDF to columnar Excel

Use `scripts/extract_pdf.py`. The PDF contains one or two PCAP statements per page, with this structure per investor:

- Header line: Fund name (`Apollo Navigator Aviation Fund I, L.P.` or `Apollo Navigator Aviation Offshore Fund I, L.P.`)
- "Limited Partner's Statement" / "Partner's Statement"
- Quarter end date
- Investor name (after "(Expressed in USD & Unaudited)" line)
- Capital Commitment block (Funded, ROC, Unfunded, Total)
- QTD/YTD activity table (Beginning Balance, Capital Contributions, Capital Distributions, Net Change from Operations, Carried Interest Allocation, Ending Balance)

The script returns a list of dicts, one per investor. Two structural notes:

1. **Same investor can appear in both funds** — e.g., `A-A SPN-4 (ANAF - AAA), L.P.` exists in both onshore and offshore PDFs. Track the fund alongside the name.
2. **Capital lines may have only one number** (when QTD = YTD in Q1). The script handles both 1-number and 2-number cases.
3. **Sign conventions**: ROC and Distributions are typically negative; Beginning Balance, Contributions, Ending Balance are positive; Net Change and Carried Interest are signed (can be either).

## Step 2 — Build the standalone Citco Extract Excel

A separate `Citco_PCAP_Extract_[Q# Year].xlsx` file is also delivered to the user as a backup/reference. It contains one tab `Citco Extract [Q# Year]` with these 22 columns:

| Col | Field |
|---|---|
| A | SF ID (XLOOKUP into `[Prior QE]_Alteryx Output` — col B → col A) |
| B | Investment ID (XLOOKUP into `[Prior QE]_Alteryx Output` — col M → col B) |
| C | Fund |
| D | Investor Name |
| E | Funded Commitment |
| F | Return of Capital (Recallable) |
| G | Unfunded Commitment |
| H | Total Commitment |
| I-N | QTD: Beg, Contributions, Distributions, Net Change (Ops), Carried Interest, Ending Balance |
| O-T | YTD: Beg, Contributions, Distributions, Net Change (Ops), Carried Interest, Ending Balance |
| U | PDF Page |
| V | Notes |

Apollo brand styling: green `#007B63` headers, white text, ecru `#CAC2BA` borders, light ecru `#FEF8F3` alt rows, "Segoe UI" 10pt body.

Section dividers in row 4: "Investor Info" (A-D), "Capital Commitment (ITD)" (E-H), "Quarter To Date (QTD)" (I-N), "Year To Date (YTD)" (O-T).

Sort: Fund first, then Investor Name. Onshore investors before offshore (if both present).

## Step 3 — Bring everything into one recon master file

Start by copying the user's workpaper to the output path. Then:

### 3a. Add Citco Extract tab

Insert as the FIRST tab. Same content/formatting as the standalone extract above.

### 3b. Add 12.31.[Prior Year]_Alteryx Output tab

Copy the `[Prior QE]_Alteryx Output` tab from the workpaper as **hardcoded values** (no formulas). Use `scripts/copy_tab.py` with `data_only=True`.

This tab is the source of truth for SF IDs and Investment IDs. The Citco Extract A & B columns reference it.

### 3c. Add the prior quarter PCAPs tab

Copy `[Prior QE] PCAPs` (e.g., `12.31.2025 PCAPs`) as hardcoded values. This is the **format reference** for the tie-out tab — cols AP onwards must mirror it exactly.

### 3d. Add QTD Allocation tab

Copy `QTD Allocation` from workpaper as hardcoded values.

### 3e. Add nav pack tabs (if available)

Copy these three from the nav pack as hardcoded values:
- `Partners Allocation`
- `Investran Allocation - QTD`
- `Investran Allocation - YTD`

If nav pack is not yet provided, **skip this step**. The tie-out tab will still build but with `[1]` placeholder refs in BT, BU, BV, CE, CH.

### 3f. Build the tie-out tab

This is the main deliverable. See `column_map.md` for the full column structure. Process:

1. Copy cols A-AO (1-41) from the workpaper's `[QE date] PCAPs` tab as **hardcoded values** including all shadow calcs, header rows, section labels.

2. Add new column headers in row 8 starting at col AP (42). Mirror the prior quarter's structure exactly.

3. For each investor data row, populate cols AP-CI with formulas (see `column_map.md` for exact formula per column).

## Step 4 — External reference cleanup

After all tabs are added and formulas written, scan the tie-out tab for any cells containing `[1]` or `[2]` external workbook references. Replace them:

- `'[1]Investran Allocation - QTD'` → `'Investran Allocation - QTD'`
- `'[1]Investran Allocation - YTD'` → `'Investran Allocation - YTD'`
- `'[1]Partners Allocation'` → `'Partners Allocation'`
- `'[2]12.31.25_Alteryx Output'` → `'12.31.25_Alteryx Output'` (note: prior-quarter date varies)

Also scan the Citco Extract tab — its A & B columns may have `[2]` refs to the Alteryx Output.

## Step 5 — Save WITHOUT recalc

**Critical**: Do NOT run `recalc.py` (LibreOffice) on the final file. LibreOffice does not understand `_xlfn.XLOOKUP` and will overwrite the cached values with `#NAME?`. Excel will recalculate cleanly on open.

If verification requires opening the file with `data_only=True`, do it on a *separate* copy, not the deliverable.

## Step 6 — Verify and report

Open the saved file with openpyxl (no recalc) and verify:

1. All 8 (or fewer if partial) tabs present in correct order
2. Tie-out tab has correct column count (max col should be CI = 87)
3. Investor count matches between Citco Extract and tie-out tab
4. Sample 3 rows: row 9, middle row, last data row. Confirm formulas at AP, AV, BD, BL, BQ, BX, CE, CH are properly written
5. No `[1]` or `[2]` references remain anywhere

Report findings to user:
- Tab count and names
- Investor row count
- Any unmatched investors (workpaper has them but PDF doesn't, or vice versa)
- Any rows where lookup will fail (name mismatches, missing SF IDs)

## Common pitfalls

### Name mismatches between workpaper and Citco PDF

The Citco PDF has formal names; the workpaper's col C (Investor Name) sometimes uses uppercase or simplified names. Common cases:

| Workpaper name | Citco PDF name |
|---|---|
| `APOLLO NAVIGATOR AVIATION ACCESS LLC` | `Apollo Navigator Aviation Access, LLC` |
| `REEM LTD` | `Reem Ltd.` |

Solution: when the Citco-side INDEX/MATCH formula fails for a row, fall back to direct cell reference using the row number in Citco Extract tab. E.g., for tie-out row 17 (workpaper name `APOLLO NAVIGATOR AVIATION ACCESS LLC`), if the Citco Extract has `Apollo Navigator Aviation Access, LLC` at row 9, use `=IFERROR('Citco Extract Q1 2026'!E9,"")` instead of an INDEX/MATCH.

### Dual-fund investors

`A-A SPN-4 (ANAF - AAA), L.P.` appears in **both** onshore (workpaper row 11) and offshore (workpaper row 23). The Citco Extract has it twice (one for each fund). Plain INDEX/MATCH on name will always pick the first occurrence (onshore).

Solution for the offshore row: use a direct cell reference to the offshore Citco Extract row. Identify the offshore row by sorting Citco Extract by Fund — offshore rows come after onshore.

### Same row counts but different orders

The workpaper's investor order may not match Citco's PDF page order. Always look up by name (or SF ID) — never by row position.

### Rows with no PCAP data

Sometimes the workpaper has investor rows for entities that don't get a Citco PCAP statement (internal entities, GP allocations). For these, the INDEX/MATCH returns "" and the IFERROR-wrapped footings handle it cleanly. Mark them in col V (Notes) of Citco Extract if needed.

## Standardization for future quarters

The skill is parameterized by date. To run for a new quarter:

1. Identify quarter end date (e.g., `06.30.2026`)
2. Determine prior quarter end (e.g., `03.31.2026`)
3. Determine year (e.g., `2026`)
4. Identify quarter number (e.g., Q2)

The script `build_recon.py` accepts these as args or infers them from the workpaper's tab names.

The output filename format: `[QE_date]_PCAPs_tieout_v1.xlsx` (e.g., `06_30_2026_PCAPs_tieout_v1.xlsx`).

The Citco Extract filename format: `Citco_PCAP_Extract_Q[N]_[Year].xlsx` (e.g., `Citco_PCAP_Extract_Q2_2026.xlsx`).

## What NOT to do

- Do not modify any cell on tabs other than the tie-out tab and the Citco Extract tab. The user explicitly asked for this multiple times.
- Do not change cols A-AO of the tie-out tab — these are hardcoded shadow values, not your work.
- Do not invent values when a lookup fails — let the formula return "" or "N/A". The user audits these manually.
- Do not collapse the prior quarter's column structure into a different layout. The user uses the prior quarter as a format template, and consistency matters across funds and quarters.
- Do not add columns beyond CI (87) without explicit user direction.
- Do not "improve" the formula style. Plain `=W9=AP9` is intentional. ABS+tolerance is reserved for AK and AL only.
