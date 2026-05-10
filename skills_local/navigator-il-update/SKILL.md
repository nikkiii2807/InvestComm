---
name: navigator-il-update
description: "Quarterly roll-forward of the Apollo Navigator Aviation Fund investor letter. Pulls financial data from a Marketing Support Excel workbook (Fund Summary, SOI, Fleet Metrics tabs) and updates 100+ data points in the prior quarter's Word document investor letter. Use this skill ANY time the user uploads a Navigator Marketing Support Excel alongside a prior-quarter Word investor letter and asks to 'update the investor letter', 'roll forward the IL', 'update the quarterly report', 'pull numbers into the letter', 'update from marketing support', or 'do the IL'. Also trigger when both a multi-tab .xlsx with tabs named Fund Summary / SOI / Fleet Metrics and a .docx investor letter are uploaded together. Triggering phrases include: investor letter, quarterly report, Navigator, IL update, roll forward, marketing support, fund summary, SOI, fleet metrics, update the letter, pull numbers, quarterly roll."
---

# Apollo Navigator Aviation Fund — Investor Letter Quarterly Update

Pulls all financial data from the **Navigator Update Deck and Investor Letter Marketing Support** Excel workbook and updates the prior quarter's Word document investor letter. Outputs a clean Word doc + PDF with all numbers updated.

## When to use this skill

Use when the user provides:
1. **Marketing Support Excel** — must contain tabs: `Fund Summary`, `SOI`, and a Fleet Metrics tab matching `Fleet Metrics*` (the current-quarter tab)
2. **Prior Quarter Word Document** — the `.docx` investor letter from the previous quarter (the "shell")

Optional third input:
3. **Prompt_for_IL.xlsx** — field mapping instructions (if not provided, use the built-in mapping from `references/field-mapping.md`)

**If either required file is missing, ask for it before proceeding.**

## High-level workflow

1. **Read the Prompt/Instructions** (if Prompt_for_IL.xlsx provided, or use built-in mapping)
2. **Extract data** from Marketing Support Excel (three source ranges)
3. **Update Page 4** — Key Statistics table
4. **Update SOI table** — pages 6-7, all transactions
5. **Update Transaction Overviews** — pages 9-30, each transaction's Investment Overview table + narrative IRR/MOIC
6. **Accept all tracked changes** and export clean Word + PDF

Read **`references/field-mapping.md`** for the complete field-by-field source mapping.
Read **`references/data-extraction.md`** for source range details and formatting rules.
Read **`references/replacement-rules.md`** for the replacement logic and known pitfalls.

## Step 1: Identify files and source tabs

```python
import openpyxl

wb = openpyxl.load_workbook('<marketing_support_file>', data_only=True)

# Find the correct Fleet Metrics tab (current quarter)
fleet_tab = None
for name in wb.sheetnames:
    if 'fleet metrics' in name.lower() and 'q3' not in name.lower():
        fleet_tab = name
        break

fund_summary = wb['Fund Summary']
soi = wb['SOI']
fleet = wb[fleet_tab]
```

## Step 2: Extract all source data

Read **`references/data-extraction.md`** for the complete extraction code. The three source ranges are:

| Source | Tab | Range | Fields |
|--------|-----|-------|--------|
| Fund Summary | Fund Summary | Column C, rows 10-18 | ITD Drawn, ITD Distributed, Net IRR, Portfolio Valuation, Unrealized count, Realized count, Aircraft Acquired, Aircraft in Portfolio, Acquired Asset Value |
| SOI | SOI | A13:P34 | Per-transaction: status, aircraft counts, invested capital, realized value, unrealized value, total value, IRR, MOIC |
| Fleet Metrics | Fleet Metrics_[date] | L136:O152 | Per-transaction: Weighted Average Age, WALT (match by Transaction number in column L) |

**Critical: Use `data_only=True`** when loading the Excel to get computed values, not formulas.

## Step 3: Update the Word document

Use `python-docx` for clean text replacements. **Do NOT use raw XML manipulation** — it causes run-splitting issues.

Read **`references/replacement-rules.md`** for the complete replacement logic. Key principles:

### Page 4 — Key Statistics

| Field | Source |
|-------|--------|
| ITD Drawn Capital | Fund Summary Col C → round to 1 decimal → "$X.X" |
| ITD Distributed Capital | Fund Summary Col C → round to 1 decimal → "$X.X" |
| Projected Net IRR | Fund Summary Col C → multiply by 100, round to 0 decimal → "X%" |
| Current Portfolio Valuation | Fund Summary Col C → round to 1 decimal → "$X.X" |
| No. of Unrealized Investments | Fund Summary Col C → integer |
| No. of Realized Investments | Fund Summary Col C → integer |
| No. of Aircraft Acquired | Fund Summary Col C → integer |
| No. of Aircraft in Current Portfolio | Fund Summary Col C → integer |
| Portfolio sentence amount | Fund Summary "Acquired Asset Value" → round to 1 decimal → "$X,XXX.X" |
| Unrealized transaction count | Fund Summary Col D → count "Unrealized" |

### Transaction Overview Tables (pages 9-30)

For each transaction listed in the SOI tab (rows 13-33):

| Field | Source | Format |
|-------|--------|--------|
| Weighted Average Age (yrs) | Fleet Metrics tab, column N, matched by Transaction number in column L | Round to 1 decimal. Use "N/A" if value is "N/A" or not found. |
| Weighted Average Remaining Lease Term (yrs) | Fleet Metrics tab, column O, matched by Transaction number in column L | Round to 1 decimal. Use "N/A" if value is "N/A". |
| No. of Current Aircraft / No. of Aircraft Acquired | SOI Col I / Col H | "X / Y" |
| No. of Different Lessees | Fleet Metrics tab, specific row per transaction | Integer or "N/A" |
| Total Invested Capital | SOI Col K | Round to 1 decimal → "$X.X million" |
| Realized Value | SOI Col L | Round to 1 decimal. Negative → "$(X.X) million" |
| Unrealized Value | SOI Col M | Round to 1 decimal → "$X.X million" |
| Total Value | SOI Col N | Round to 1 decimal. Negative → "$(X.X) million" |
| Gross IRR | SOI Col O | If numeric → multiply by 100, round to 1 decimal → "X.X%". If "–" → "–" |
| Gross MOIC | SOI Col P | Round to 1 decimal → "X.X" |

### Narrative IRR/MOIC text

Each transaction's "Recent Developments" paragraph contains a sentence like:
> "The investment has a projected transaction-level gross IRR and gross MOIC of X.X% and Y.Yx, respectively."

Update both values in this sentence. **Watch for format variations:**
- Some have a space before "x" (e.g., "1.6 x")
- Some omit "respectively" or the comma
- Some say "transaction-level gross MOIC of X.Xx." (no IRR, just MOIC)
- Realized transactions may say "transaction-level gross IRR and gross MOIC of X.X% and Y.Yx, respectively." (past tense implied)

### SOI Table (pages 6-7)

The SOI table on pages 6-7 contains the same data in tabular form. Update all values that changed. **Known challenge:** Values in the SOI table are often split across multiple XML runs with leading whitespace. Use `python-docx`'s paragraph/run API rather than string search to handle these.

## Step 4: Section-specific targeting

**CRITICAL**: When replacing values, always target within the correct transaction section to avoid cross-contamination. Common pitfalls:
- "3.8" for Txn 1 WALT could accidentally match Txn 3 WALT or Txn 17 WALT
- "12.6" for Txn 19 WALT could match a value in another transaction
- "$31.9" appears in both Txn 8 Realized and Txn 8 Total

**Solution:** Use `replace_in_txn_table()` which finds the value ONLY within the specific transaction's table (between "Transaction N:" and "Transaction N+1:").

```python
def replace_in_txn_table(doc, txn_marker, field_label, old_val, new_val):
    """Replace old_val ONLY within the table belonging to txn_marker."""
    found_txn = False
    for table in doc.tables:
        for row in table.rows:
            cells_text = ' '.join(c.text.strip() for c in row.cells)
            if txn_marker in cells_text:
                found_txn = True
            if found_txn:
                if field_label in cells_text:
                    for cell in row.cells:
                        for para in cell.paragraphs:
                            if old_val in para.text:
                                replace_in_paragraph(para, old_val, new_val)
                                return True
                if 'Transaction' in cells_text and txn_marker not in cells_text:
                    return False  # Passed into next transaction
    return False
```

## Step 5: Accept changes and export

After all replacements, accept any pre-existing tracked changes and export:

```python
from lxml import etree

body = doc.element.body
ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

# Accept insertions (keep content)
for ins in body.findall('.//w:ins', ns):
    parent = ins.getparent()
    idx = list(parent).index(ins)
    for child in list(ins):
        ins.remove(child)
        parent.insert(idx, child)
        idx += 1
    parent.remove(ins)

# Remove deletions
for d in body.findall('.//w:del', ns):
    d.getparent().remove(d)

# Clean change tracking metadata
for tag in ['rPrChange','pPrChange','sectPrChange','tblPrChange','tcPrChange','trPrChange']:
    for el in body.findall(f'.//w:{tag}', ns):
        el.getparent().remove(el)

doc.save('output.docx')
```

Then convert to PDF:
```bash
python3 /mnt/skills/public/docx/scripts/office/soffice.py --headless --convert-to pdf output.docx --outdir /mnt/user-data/outputs/
```

## Unrealized vs Realized transaction differences

**Unrealized transactions** (per prompt rows 36-50): Update ALL fields — WAA, WALT, Lessees, Invested, Realized, Unrealized, Total, IRR, MOIC, narrative.

**Realized transactions** (per prompt rows 55-60): Only update fields that EXIST in their overview table. Realized transactions typically do NOT have WAA, WALT, or Lessees fields. Only update: Invested, Realized, Unrealized (if present), Total, IRR, MOIC.

The list of unrealized transactions (from prompt): 1, 3, 7, 8, 9, 10, 13, 14, 15, 16, 17, 18, 19, 20, 21
The list of realized transactions (from prompt): 2, 4, 5, 6, 11, 12

**Note:** Status can change quarter to quarter (Unrealized→Realized). Always check the SOI tab's column C for current status.

## Formatting rules

| Value type | Format | Example |
|-----------|--------|---------|
| Dollar amounts | Round to 1 decimal, "$" prefix | $130.3 |
| Negative dollars | Parentheses | $(5.1) |
| IRR | Percentage with 1 decimal | 7.2% |
| IRR dash | Em-dash character | – |
| MOIC | 1 decimal with "x" suffix | 1.4x |
| WAA/WALT | 1 decimal | 13.3 |
| Aircraft counts | Integer | 7 / 9 |
| N/A fields | Literal "N/A" | N/A |

## Output

Deliver two files:
1. **Clean Word doc** (`.docx`) — all changes accepted, no tracked changes visible
2. **Clean PDF** (`.pdf`) — converted from the clean Word doc

Both saved to `/mnt/user-data/outputs/`.
