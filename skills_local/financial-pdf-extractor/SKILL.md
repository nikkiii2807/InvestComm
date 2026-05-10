---
name: financial-pdf-extractor
description: "Use this skill whenever a user uploads any PDF containing financial data — including but not limited to distribution notices, payment notices, loan notices, account statements, capital account statements, PCAP statements, investor reports, or any document with labeled numeric values per investor or entity. Also trigger when both a PDF and a support Excel file (.xlsx) are uploaded together, or when the user says 'tie out', 'reconcile', 'compare to support file', 'add to workbook', 'extract this', 'process this', 'pull the data', or 'convert to Excel'. Even if the user doesn't use these exact phrases, trigger whenever a financial PDF is present and the intent is clearly to get the data into a structured spreadsheet. This skill handles extraction, structuring, optional reconciliation, and Apollo-branded Excel output."
---

# Financial PDF Extractor

Extract structured financial data from PDFs into Apollo-branded Excel workbooks — with optional tie-out against a support file.

## When This Skill Applies

- A PDF containing financial data is uploaded (distribution notices, payment notices, loan notices, account statements, capital account statements, PCAP statements, investor reports, or any document with labeled numeric values per investor or entity)
- A PDF and an Excel support file are uploaded together
- The user says "tie out," "reconcile," "compare to support file," "add to workbook," "extract this," "process this," "pull the data," or "convert to Excel"

## Workflow Overview

```
PDF uploaded
  │
  ├─ PDF only ──────────► Extract → Structure → Apollo-branded .xlsx
  │
  └─ PDF + Excel ───────► Extract → Structure → Reconcile → Highlight variances → .xlsx
```

---

## Step 1 — Read and Classify the PDF

Before extracting, understand what you're working with.

```bash
pdfinfo /mnt/user-data/uploads/<filename>.pdf
pdftotext -layout -f 1 -l 2 /mnt/user-data/uploads/<filename>.pdf - | head -80
```

Use the layout-preserved text to identify the document type:

| Document type | Key signals |
|---|---|
| Distribution notice | "Distribution," investor names, amounts, dates, account numbers |
| Payment notice | "Payment," counterparty names, amounts, due dates |
| Loan notice | "Loan," principal, interest, borrower, lender |
| Capital account statement | "Capital account," beginning balance, contributions, distributions, ending balance |
| PCAP statement | "PCAP," partner capital, allocation percentages |
| Investor report | "NAV," "IRR," "MOIC," fund performance metrics |
| Generic financial table | Rows of entity names paired with dollar amounts |

If the text extraction is empty or garbled (scanned PDF), fall back to OCR:

```python
# Only if pdftotext returns empty/garbled output
from pdf2image import convert_from_path
import pytesseract

images = convert_from_path(pdf_path, dpi=300)
text = "\n".join(pytesseract.image_to_string(img) for img in images)
```

## Step 2 — Extract Structured Data

Use `pdfplumber` for table extraction — it handles the column alignment and cell boundaries that financial PDFs depend on.

```python
import pdfplumber
import pandas as pd
import re

with pdfplumber.open(pdf_path) as pdf:
    all_tables = []
    for page in pdf.pages:
        tables = page.extract_tables()
        for table in tables:
            if table and len(table) > 1:
                all_tables.append(table)
```

### Parsing guidelines

Financial PDFs vary wildly. Follow these principles:

1. **Preserve the original structure.** Don't rename columns or reorder rows unless the user asks. The output should feel like a faithful digital twin of the PDF, not a reinterpretation.

2. **Clean numbers, not labels.** Strip dollar signs, commas, and whitespace from numeric cells. Convert parenthesized negatives `(1,234.56)` to `-1234.56`. Leave entity names, dates, and labels as-is.

3. **Handle multi-line headers.** Financial PDFs often split headers across 2–3 rows. Detect this by checking if the first few rows contain no numeric data, then merge them into a single header row with ` — ` as separator.

4. **Detect subtotals and totals.** Rows labeled "Total," "Subtotal," "Grand Total," or similar should be preserved and flagged (they'll get special formatting in the output). Don't accidentally treat them as data rows during reconciliation.

5. **Multiple tables per page.** Some documents have distinct tables on the same page (e.g., a summary table and a detail table). Keep them as separate DataFrames — they'll become separate sections or sheets in the output.

6. **Page-spanning tables.** If the same table continues across pages (same column count, same header pattern), concatenate the data rows. Don't duplicate headers.

### Numeric cleaning helper

```python
def clean_numeric(val):
    """Convert financial string to float. Returns None if not numeric."""
    if val is None:
        return None
    s = str(val).strip()
    if not s or s == '-' or s == '—':
        return 0.0
    # Handle parenthesized negatives: (1,234.56) → -1234.56
    neg = False
    if s.startswith('(') and s.endswith(')'):
        neg = True
        s = s[1:-1]
    # Strip $, commas, spaces, %
    s = re.sub(r'[$,\s]', '', s)
    try:
        val = float(s)
        return -val if neg else val
    except ValueError:
        return None
```

## Step 3 — Build the Apollo-Branded Excel Workbook

Always produce an `.xlsx` workbook. Read the xlsx skill (`/mnt/skills/public/xlsx/SKILL.md`) for openpyxl mechanics, but override its default formatting with Apollo brand tokens below.

### Apollo Excel formatting tokens

These come from the Apollo brand guidelines and are non-negotiable for all output.

```python
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, numbers

# --- Fonts (Segoe UI is the Office fallback for Graphik) ---
FONT_HEADER = Font(name='Segoe UI', size=11, bold=True, color='FFFFFF')
FONT_BODY = Font(name='Segoe UI', size=11, color='333333')       # Soft Black
FONT_TOTAL = Font(name='Segoe UI', size=11, bold=True, color='333333')
FONT_TITLE = Font(name='Segoe UI', size=14, bold=True, color='007B63')  # Apollo Green
FONT_SUBTITLE = Font(name='Segoe UI', size=11, color='55585A')         # Grey

# --- Fills ---
FILL_HEADER = PatternFill('solid', fgColor='007B63')        # Apollo Green
FILL_ALT_ROW = PatternFill('solid', fgColor='FEF8F3')       # Light Ecru
FILL_TOTAL = PatternFill('solid', fgColor='CAC2BA')          # Ecru
FILL_POSITIVE = PatternFill('solid', fgColor='E0FFE5')       # Green 50 — positive highlight
FILL_NEGATIVE = PatternFill('solid', fgColor='FFE9DE')       # Coral 100 — negative highlight
FILL_VARIANCE = PatternFill('solid', fgColor='E3ECF6')       # Ice Blue — variance column highlight

# --- Borders ---
THIN_BORDER_SIDE = Side(style='thin', color='CAC2BA')        # Ecru borders
BORDER_ALL = Border(
    left=THIN_BORDER_SIDE, right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE, bottom=THIN_BORDER_SIDE
)

# --- Number formats ---
FMT_CURRENCY = '#,##0.00;(#,##0.00);"-"'
FMT_CURRENCY_NODEC = '#,##0;(#,##0);"-"'
FMT_PERCENT = '0.0%;(0.0%);"-"'
FMT_NUMBER = '#,##0.00;(#,##0.00);"-"'
```

### Workbook structure

| Sheet | Purpose | When created |
|---|---|---|
| **Extracted Data** | Raw structured data from PDF | Always |
| **Reconciliation** | Side-by-side comparison with variances | Only when support file provided |
| **Summary** | High-level totals and variance summary | Only when support file provided |

### Sheet layout rules

1. **Row 1** — Title row: document name and date, merged across columns, FONT_TITLE
2. **Row 2** — Subtitle: document type classification, FONT_SUBTITLE
3. **Row 3** — Blank spacer
4. **Row 4** — Column headers: FONT_HEADER on FILL_HEADER, center-aligned
5. **Row 5+** — Data rows: FONT_BODY, alternating white/FILL_ALT_ROW
6. **Total rows** — FONT_TOTAL on FILL_TOTAL, top border added for visual separation
7. **Freeze panes** at row 5 (below headers)
8. **Auto-fit column widths** with a minimum of 12 and maximum of 40 characters
9. **Right-align** all numeric columns; left-align text columns
10. **Apply number formats** — use FMT_CURRENCY for dollar amounts, FMT_PERCENT for percentages, FMT_NUMBER for other numerics

### Column width auto-fit helper

```python
def autofit_columns(ws, min_width=12, max_width=40):
    for col in ws.columns:
        max_len = max(
            len(str(cell.value or '')) for cell in col
        )
        adjusted = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[col[0].column_letter].width = adjusted
```

## Step 4 — Reconciliation (When Support File Provided)

When the user uploads both a PDF and an `.xlsx` support file, the skill enters reconciliation mode. The goal is to tie out the PDF values against the support file and surface any discrepancies.

### Reconciliation workflow

1. **Read the support file.** Use openpyxl or pandas to load it. Identify the sheet and column structure — the user may have data on any sheet, so scan sheet names for relevant ones (look for keywords like "detail," "support," "data," "schedule").

2. **Identify the join key.** Look for a shared identifier between PDF data and the support file: investor name, account number, entity name, loan ID, etc. If ambiguous, ask the user which column to match on.

3. **Match rows.** Use fuzzy matching if names don't align exactly (common in financial data — "ABC Fund, LP" vs "ABC Fund LP" vs "ABC Fund, L.P."). A simple normalization (lowercase, strip punctuation, collapse whitespace) often suffices. For stubborn cases, use `difflib.SequenceMatcher` with a threshold of 0.85.

4. **Compare values.** For each matched pair, compute:
   - `Variance = PDF value − Support value`
   - `Variance %` = variance / support value (if support value ≠ 0)
   - Flag as material if |variance| > $0.01 (penny-level tie-out is the default; the user can override this threshold)

5. **Build the Reconciliation sheet.** Layout:

   | Entity | PDF Amount | Support Amount | Variance ($) | Variance (%) | Status |
   |---|---|---|---|---|---|
   | ABC Fund LP | 1,234,567.89 | 1,234,567.89 | - | - | ✓ Tied |
   | XYZ Partners | 500,000.00 | 499,999.50 | 0.50 | 0.0% | ⚠ Variance |
   | DEF Capital | 750,000.00 | — | 750,000.00 | — | ✗ Unmatched |

6. **Highlight variances.** Apply conditional formatting:
   - Rows where `Status = ✓ Tied` → no special fill
   - Rows where `Status = ⚠ Variance` → FILL_NEGATIVE (Coral 100)
   - Rows where `Status = ✗ Unmatched` → FILL_NEGATIVE (Coral 100) for the entire row
   - The Variance ($) column always gets FILL_VARIANCE (Ice Blue) background
   - Positive variances (PDF > Support) get green font; negative get Coral `#F67A6D` font

7. **Build the Summary sheet.** Include:
   - Total PDF amount vs total Support amount
   - Net variance
   - Count of tied / variance / unmatched rows
   - Materiality threshold used

### Fuzzy matching helper

```python
import difflib

def normalize_name(name):
    """Normalize entity names for matching."""
    s = str(name).lower().strip()
    s = re.sub(r'[,.\-\'\"]+', ' ', s)
    s = re.sub(r'\s+', ' ', s)
    # Common legal suffix normalization
    for suffix in [' lp', ' llc', ' inc', ' ltd', ' co', ' corp']:
        s = s.replace(suffix, '')
    return s.strip()

def find_best_match(name, candidates, threshold=0.85):
    """Return the best matching candidate name, or None."""
    norm = normalize_name(name)
    best_score, best_match = 0, None
    for c in candidates:
        score = difflib.SequenceMatcher(None, norm, normalize_name(c)).ratio()
        if score > best_score:
            best_score, best_match = score, c
    return best_match if best_score >= threshold else None
```

## Step 5 — Save and Present

```python
output_path = '/mnt/user-data/outputs/extracted_data.xlsx'
wb.save(output_path)
```

Use `present_files` to share the workbook with the user.

### Naming convention

- PDF only: `<document_type>_extracted_<YYYYMMDD>.xlsx`
- PDF + support: `<document_type>_reconciliation_<YYYYMMDD>.xlsx`

Use the document date from the PDF if available; otherwise use today's date.

---

## Edge Cases and Troubleshooting

**PDF has no extractable tables.** Some financial PDFs use fixed-width text instead of real table structures. If `pdfplumber` returns no tables, fall back to `pdftotext -layout` and parse the fixed-width columns manually using character position analysis.

**Multiple document types in one PDF.** Some packages contain several notices stapled together. If you detect different document types across pages (different headers, different column structures), create a separate sheet for each document type in the output workbook.

**Currency ambiguity.** If the PDF contains amounts without explicit currency symbols, note this in the subtitle row and default to USD. If multiple currencies appear, add a Currency column.

**Percentage vs. decimal.** Some PDFs show "5.25" meaning 5.25%, others mean 0.0525. Use context from column headers to determine which. If the column header contains "%" or "rate" or "return," treat values as percentages. Apply FMT_PERCENT accordingly.

**Support file has multiple relevant sheets.** Ask the user which sheet to reconcile against rather than guessing. If the user doesn't specify, pick the sheet whose column headers most closely match the extracted PDF data.

---

## Checklist Before Delivering

- [ ] All numeric values cleaned and converted (no leftover `$` or `,` in cells)
- [ ] Totals in the output match totals in the source PDF (self-verify before presenting)
- [ ] Apollo formatting applied: Segoe UI font, Apollo Green headers, Light Ecru alternating rows, Ecru borders
- [ ] Freeze panes active at row 5
- [ ] Column widths auto-fitted
- [ ] If reconciliation: variance column highlighted in Ice Blue, material variances in Coral 100
- [ ] If reconciliation: summary sheet present with totals and tie-out status
- [ ] File saved to `/mnt/user-data/outputs/` and presented via `present_files`
