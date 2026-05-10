---
name: pcap-recon
description: "Build a quarterly PCAP (Partner Capital Account Statement) reconciliation file for Apollo Navigator-style funds — extracts Citco PCAP notices from PDF, ties out to a shadow workpaper, and adds nav pack lookups. Use this skill ANY time the user uploads a combination of: a Citco capital account statement PDF, a quarterly workpaper with shadow calcs, and a nav pack — or asks to 'do PCAP recon', 'tie out PCAPs', 'extract Citco notices', 'build the PCAP recon file', 'do my quarterly PCAP work', or 'next quarter PCAPs'. Each run requires all three files; if any are missing, ask the user for the missing ones rather than partial-building. Triggering phrases include PCAP, Citco notice, capital account statement, partner statement, NAV pack, Investran allocation, partners allocation, shadow calc, tie-out, recon master, quarterly workpaper, Apollo Navigator. If a Citco statement PDF is uploaded together with a quarterly workpaper, default to running this skill."
---

# Apollo PCAP Reconciliation Skill

Builds a single self-contained Excel "recon master" file that ties out a fund administrator's PCAP notices (typically Citco) against a shadow calculation workpaper and the fund's NAV pack. Pattern was developed for Apollo Navigator Aviation Fund I & Offshore Fund I, but the structure generalizes to any Apollo fund using the same quarterly process.

## When to use this skill

Use whenever the user provides all three inputs and asks for PCAP reconciliation:

1. **Combined Citco PCAP PDF** (multiple investor statements in one file, ~1-2 pages each)
2. **Quarterly workpaper Excel** with shadow calcs (typically has tabs like `[QE date] PCAPs`, `QTD Allocation`, `[prior QE]_Alteryx Output`, `[prior QE] PCAPs`)
3. **NAV pack Excel** with three tabs: `Partners Allocation`, `Investran Allocation - QTD`, `Investran Allocation - YTD`

**All three are required for a complete recon.** If the user uploads only some of them (or attempts to upload but a file is missing/failed):
- Acknowledge what arrived and what's missing
- Ask for the remaining file(s) rather than building partial output
- Wait for the full set before running the orchestrator

The user's workflow this quarter included a brief case where the nav pack was uploaded later. In that situation it is fine to extract and stage early work (e.g., extract the PDF to confirm the data parses cleanly, identify investor count) but do not produce a deliverable file until all three inputs are in hand.

## High-level workflow

The end deliverable is **one Excel file** named `[QE date]_PCAPs_tieout.xlsx` containing 8 tabs, ordered as:

1. `Citco Extract [Q# Year]` — extracted PCAP data, columnar
2. `[QE date] PCAP Tie-out` — main reconciliation tab (shadow + Citco-linked + checks)
3. `QTD Allocation` — hardcoded copy from workpaper
4. `[Prior QE] PCAPs` — hardcoded copy from workpaper (format reference)
5. `[Prior QE]_Alteryx Output` — hardcoded copy from workpaper (SF ID lookup source)
6. `Partners Allocation` — hardcoded copy from nav pack
7. `Investran Allocation - QTD` — hardcoded copy from nav pack
8. `Investran Allocation - YTD` — hardcoded copy from nav pack

## Step-by-step process

Read **`references/workflow.md`** first for the full step-by-step guide, including:
- File detection logic (which inputs were provided)
- Column mapping reference for each input
- The exact tab structure to mirror in the tie-out tab
- Formula style guide (the user prefers simple equality checks over complex IF/AND/ABS)
- Common pitfalls (e.g., LibreOffice recalc breaks `_xlfn.XLOOKUP`)

Read **`references/column_map.md`** for the canonical column letter mapping in the tie-out tab (cols A-CI), which mirrors the prior quarter's PCAP tab structure.

The bundled scripts handle the heavy lifting:

- **`scripts/extract_pdf.py`** — Extracts all investor PCAPs from a combined Citco PDF into a structured Python list. Handles both onshore (`Apollo Navigator Aviation Fund I, L.P.`) and offshore (`Apollo Navigator Aviation Offshore Fund I, L.P.`) fund variants on the same PDF.
- **`scripts/build_recon.py`** — Top-level orchestrator. Takes paths to whichever inputs were provided and produces the recon master file. Will partially build if some inputs are missing.
- **`scripts/copy_tab.py`** — Helper to copy a tab from a source workbook into the destination workbook as hardcoded values (resolves all formulas to cached values).

## Key principles

These are what the user explicitly asked for; do not deviate:

1. **Never edit the user's source files.** All work is done on a copy. The output is a new file in `/mnt/user-data/outputs/`.
2. **Bring referenced tabs IN, do not link out.** When a tab from the workpaper or nav pack is needed, copy it into the recon master file as hardcoded values, then update internal formulas to point to the local copy. This makes the file fully self-contained — no `[1]` or `[2]` external references.
3. **Use simple formula style.** The user prefers `=W9=AP9` over `=IF(AND(ISNUMBER(W9),ISNUMBER(AP9)),ABS(W9-AP9)<0.02,...)`. Excel's native equality returns TRUE/FALSE which is what they want. The only place where ABS+tolerance is justified is when comparing values that legitimately differ in rounding (Carried Interest Allocation typically). Default to plain equality unless told otherwise.
4. **Footing checks use equality, not subtraction.** Pattern: `=IFERROR(AP9,0)+IFERROR(AQ9,0)+IFERROR(AR9,0)=IFERROR(AS9,0)`. This returns TRUE/FALSE.
5. **Citco data flows via INDEX/MATCH on Investor Name (col D of Citco Extract) OR XLOOKUP on SF ID.** Both styles are acceptable; prior quarter's tab usually shows which the user prefers. Default to INDEX/MATCH on Investor Name for the Citco columns and XLOOKUP on SF ID for nav pack columns.
6. **Do NOT run LibreOffice recalc on the final file.** It does not recognize `_xlfn.XLOOKUP` and will write `#NAME?` into cached values. Excel will recalculate on open. State this to the user when handing back the file.
7. **Two checks justify ABS+tolerance:** Net Income (AK) and Carried Interest (AL), because the shadow flat-allocates while the Citco notice is rounded to cents. For these two only, use `=IF(AND(ISNUMBER(...),ISNUMBER(...)),ABS(...)<0.02,IF(AND(ISBLANK(...),ISBLANK(...)),TRUE(),"N/A"))`. All others use plain `=A9=B9`.

## Output and presentation

- Save the file to `/mnt/user-data/outputs/[QE_date]_PCAPs_tieout_v[N].xlsx`. Use `v1`, `v2`, etc. as iteration tags if the user gives feedback or adds inputs across turns.
- After building, **always** run a verification pass: count investor rows, sample 3 rows to confirm Citco-linked formulas resolve correctly, scan for any remaining `[1]` or `[2]` external references, and confirm the file opens (load with openpyxl).
- Surface any **real audit findings** that the checks reveal. The whole point of the recon is to find variances. Common ones:
  - Carried Interest Allocation differing $50-$100 between shadow and Citco (most common)
  - Offshore investors having small ($0.10-$15) differences that cascade through ending balances
  - Dual-fund investors (same name appearing in both onshore and offshore — e.g., `A-A SPN-4 (ANAF - AAA), L.P.`) where the lookup picks the wrong fund
- Tell the user when their checks return FALSE — flag rows by name and dollar amount. Do not just hand back the file silently.

## Handling missing inputs

This skill requires **all three** input files. If any are missing, do not produce a deliverable.

| Provided | Action |
|---|---|
| All 3 files | Build full 8-tab recon master file (the normal path) |
| Missing PDF | Ask user for the Citco combined PDF before proceeding |
| Missing workpaper | Ask user for the quarterly workpaper before proceeding |
| Missing nav pack | Ask user for the nav pack before proceeding |
| Missing 2+ files | Ask user for all missing files |

When acknowledging missing files, be specific: "I have the workpaper and the PDF. I still need the nav pack — it should have tabs `Partners Allocation`, `Investran Allocation - QTD`, and `Investran Allocation - YTD`." This gives the user the information they need to find and upload the right file.

It is acceptable to read a partially-uploaded PDF in advance to confirm extraction works (e.g., "I can see 22 investor statements parsed cleanly from the PDF"). But the deliverable file is produced only when all three inputs are present.

## Verification checklist

Before presenting the final file:

- [ ] All investor rows from the workpaper PCAPs tab exist in the tie-out tab
- [ ] All investor rows from the PDF appear in the Citco Extract tab
- [ ] Investor count matches between tabs (mismatches are usually dual-fund cases — handle explicitly)
- [ ] No `[1]` or `[2]` external references remain
- [ ] Footing formulas use equality (return TRUE/FALSE), not subtraction
- [ ] Section labels (row 7) match prior quarter's tab structure
- [ ] Column letters AP-CI in tie-out tab match the prior quarter's layout exactly
- [ ] Sample row check: pick row 9, verify all 6 sections (CAS, QTD, YTD, Unfunded Check, QTD Check, YTD Check) populated
