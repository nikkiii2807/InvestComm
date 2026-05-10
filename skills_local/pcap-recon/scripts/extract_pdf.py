"""
Citco PCAP PDF extractor.

Extracts all investor PCAP statements from a combined Citco PDF and returns
a list of dicts, one per investor. Handles both onshore and offshore funds
appearing in the same combined PDF.

USAGE:
    from extract_pdf import extract_pdf_data
    records = extract_pdf_data('/path/to/Combined_PCAPs.pdf')
    # records is a list of dicts with keys: Page, Fund, Investor Name,
    # Funded Commitment, Return of Capital - Recallable, Unfunded Commitment,
    # Total Commitment, QTD Beginning Balance, QTD Capital Contributions,
    # QTD Capital Distributions, QTD Net Change from Operations,
    # QTD Carried Interest Allocation, QTD Ending Balance,
    # YTD Beginning Balance, ... YTD Ending Balance

CLI:
    python extract_pdf.py /path/to/Combined_PCAPs.pdf
"""

import re
import sys
import json


def num(s):
    """Parse a financial string (e.g., '32,803,540.30' or '(4,304.35)') to float."""
    if s is None:
        return None
    s = str(s).strip()
    if not s or s in ('-', '—', ''):
        return None
    neg = s.startswith('(') and s.endswith(')')
    s = s[1:-1] if neg else s
    s = re.sub(r'[$,\s]', '', s)
    try:
        v = float(s)
        return -v if neg else v
    except ValueError:
        return None


def parse_page(page_text, page_num):
    """Parse one PCAP statement page and return a dict of fields.
    
    Returns None if the page doesn't look like a PCAP statement
    (e.g., title page, blank page).
    """
    lines = [l.strip() for l in page_text.split('\n') if l.strip()]
    
    if len(lines) < 5:
        return None
    
    record = {
        'Page': page_num,
        'Fund': None,
        'Investor Name': None,
        'Funded Commitment': None,
        'Return of Capital - Recallable': None,
        'Unfunded Commitment': None,
        'Total Commitment': None,
        'QTD Beginning Balance': None,
        'QTD Capital Contributions': None,
        'QTD Capital Distributions': None,
        'QTD Net Change from Operations': None,
        'QTD Carried Interest Allocation': None,
        'QTD Ending Balance': None,
        'YTD Beginning Balance': None,
        'YTD Capital Contributions': None,
        'YTD Capital Distributions': None,
        'YTD Net Change from Operations': None,
        'YTD Carried Interest Allocation': None,
        'YTD Ending Balance': None,
    }
    
    # Fund name is the first line (e.g., "Apollo Navigator Aviation Fund I, L.P.")
    record['Fund'] = lines[0]
    
    # Investor name appears after "(Expressed in USD & Unaudited)"
    for i, line in enumerate(lines):
        if 'Unaudited' in line and i + 1 < len(lines):
            record['Investor Name'] = lines[i + 1]
            break
    
    if not record['Investor Name']:
        return None
    
    def extract_nums(line):
        """Extract all numbers (positive or parenthesized-negative) from a line."""
        pattern = r'\([\d,]+\.?\d*\)|[\d,]+\.?\d+'
        matches = re.findall(pattern, line)
        return [num(m) for m in matches if num(m) is not None]
    
    for line in lines:
        low = line.lower()
        vals = extract_nums(line)
        
        # Capital commitment block — these have a single value (last on the line)
        if 'funded commitment' in low and 'unfunded' not in low and 'return' not in low:
            if vals:
                record['Funded Commitment'] = vals[-1]
        elif 'return of capital - recallable' in low or 'return of capital  - recallable' in low:
            if vals:
                record['Return of Capital - Recallable'] = vals[0]
        elif 'unfunded commitment' in low:
            if vals:
                record['Unfunded Commitment'] = vals[0]
        elif 'total commitment' in low:
            if vals:
                record['Total Commitment'] = vals[-1]
        # QTD/YTD activity table rows — typically have two numbers (QTD and YTD)
        elif 'beginning balance' in low:
            if len(vals) >= 2:
                record['QTD Beginning Balance'] = vals[0]
                record['YTD Beginning Balance'] = vals[1]
            elif len(vals) == 1:
                record['QTD Beginning Balance'] = vals[0]
                record['YTD Beginning Balance'] = vals[0]
        elif 'capital contributions' in low or 'contributions/' in low:
            if len(vals) >= 2:
                record['QTD Capital Contributions'] = vals[0]
                record['YTD Capital Contributions'] = vals[1]
            elif len(vals) == 1:
                record['QTD Capital Contributions'] = vals[0]
                record['YTD Capital Contributions'] = vals[0]
        elif 'capital distributions' in low:
            if len(vals) >= 2:
                record['QTD Capital Distributions'] = vals[0]
                record['YTD Capital Distributions'] = vals[1]
            elif len(vals) == 1:
                record['QTD Capital Distributions'] = vals[0]
                record['YTD Capital Distributions'] = vals[0]
        elif ('net increase' in low or 'net decrease' in low or
              "partner's capital resulting" in low):
            if len(vals) >= 2:
                record['QTD Net Change from Operations'] = vals[0]
                record['YTD Net Change from Operations'] = vals[1]
            elif len(vals) == 1:
                record['QTD Net Change from Operations'] = vals[0]
                record['YTD Net Change from Operations'] = vals[0]
        elif 'carried interest allocation' in low:
            if len(vals) >= 2:
                record['QTD Carried Interest Allocation'] = vals[0]
                record['YTD Carried Interest Allocation'] = vals[1]
            elif len(vals) == 1:
                record['QTD Carried Interest Allocation'] = vals[0]
                record['YTD Carried Interest Allocation'] = vals[0]
        elif 'ending balance' in low:
            if len(vals) >= 2:
                record['QTD Ending Balance'] = vals[0]
                record['YTD Ending Balance'] = vals[1]
            elif len(vals) == 1:
                record['QTD Ending Balance'] = vals[0]
                record['YTD Ending Balance'] = vals[0]
    
    return record


def extract_pdf_data(pdf_path):
    """Extract all PCAP records from a combined PDF.
    
    Returns a list of dicts, sorted by (Fund, Investor Name).
    Onshore investors come first, then offshore.
    """
    import pdfplumber
    
    records = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            if text and len(text.strip()) > 50:
                rec = parse_page(text, i + 1)
                if rec and rec['Investor Name']:
                    records.append(rec)
    
    # Sort: Fund first (alphabetical, which puts "Apollo Navigator Aviation Fund"
    # before "Apollo Navigator Aviation Offshore Fund"), then by Investor Name.
    records.sort(key=lambda r: (r['Fund'] or '', r['Investor Name'] or ''))
    
    return records


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print("Usage: python extract_pdf.py <pdf_path> [output_json]")
        sys.exit(1)
    
    pdf_path = sys.argv[1]
    records = extract_pdf_data(pdf_path)
    
    if len(sys.argv) >= 3:
        with open(sys.argv[2], 'w') as f:
            json.dump(records, f, indent=2)
        print(f"Extracted {len(records)} records to {sys.argv[2]}")
    else:
        print(f"Extracted {len(records)} records:")
        for r in records:
            print(f"  [Page {r['Page']}] {r['Fund']} | {r['Investor Name']} | End={r['QTD Ending Balance']}")
