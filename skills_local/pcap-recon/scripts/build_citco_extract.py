"""
Builds the 'Citco Extract Q[N] [Year]' sheet — the columnar extraction
of all PCAP records from the Citco PDF, formatted in Apollo brand styling.

This sheet has 22 columns:
  A: SF ID (XLOOKUP into Alteryx Output)
  B: Investment ID (XLOOKUP into Alteryx Output)
  C: Fund
  D: Investor Name
  E-H: Capital Commitment (Funded, ROC, Unfunded, Total)
  I-N: QTD activity
  O-T: YTD activity
  U: PDF Page
  V: Notes

USAGE:
    from build_citco_extract import build_citco_extract_sheet
    
    ws = wb.create_sheet('Citco Extract Q1 2026')
    build_citco_extract_sheet(ws, records, quarter_label='Q1 2026',
                              alteryx_tab_name='12.31.25_Alteryx Output')
"""

from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# Apollo brand tokens
GREEN       = "007B63"
WHITE       = "FFFFFF"
SOFT_BLACK  = "333333"
ECRU        = "CAC2BA"
LIGHT_ECRU  = "FEF8F3"
GREY        = "55585A"
DARK_GREY   = "4A4A4A"

THIN = Side(style='thin', color=ECRU)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT_CURR = '#,##0.00_);(#,##0.00);"-"'

FONT_TITLE    = Font(name='Segoe UI', size=13, bold=True, color=GREEN)
FONT_SUBTITLE = Font(name='Segoe UI', size=10, color=GREY)
FONT_HEADER   = Font(name='Segoe UI', size=10, bold=True, color=WHITE)
FONT_BODY     = Font(name='Segoe UI', size=10, color=SOFT_BLACK)
FONT_TOTAL    = Font(name='Segoe UI', size=10, bold=True, color=SOFT_BLACK)
FONT_GROUP    = Font(name='Segoe UI', size=10, bold=True, color=WHITE)

FILL_HEADER  = PatternFill('solid', fgColor=GREEN)
FILL_ALT     = PatternFill('solid', fgColor=LIGHT_ECRU)
FILL_TOTAL   = PatternFill('solid', fgColor=ECRU)
FILL_GROUP   = PatternFill('solid', fgColor=DARK_GREY)


def build_citco_extract_sheet(ws, records, quarter_label='Q1 2026',
                              fund_title=None,
                              alteryx_tab_name='12.31.25_Alteryx Output'):
    """Build the Citco Extract sheet with Apollo brand styling.
    
    Args:
        ws: openpyxl worksheet to populate (should be empty)
        records: list of PCAP record dicts from extract_pdf.py
        quarter_label: e.g., 'Q1 2026' (used in subtitle)
        fund_title: e.g., 'Apollo Navigator Aviation Fund I, L.P. & Offshore Fund I, L.P.'
                    If None, derives from records' Fund values
        alteryx_tab_name: the tab in the workbook that has SF IDs / Investment IDs
                         used for cross-reference XLOOKUPs in cols A & B
    """
    ws.sheet_view.showGridLines = False
    
    # Determine fund title if not given
    if fund_title is None:
        funds = sorted(set(r['Fund'] for r in records if r.get('Fund')))
        if len(funds) == 1:
            fund_title = funds[0]
        elif len(funds) == 2:
            fund_title = f'{funds[0]} & Offshore Fund I, L.P.'
        else:
            fund_title = ' / '.join(funds)
    
    # ── Title ────────────────────────────────────────────────────────────
    ws.merge_cells('A1:V1')
    c = ws['A1']
    c.value = fund_title
    c.font = FONT_TITLE
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 22
    
    ws.merge_cells('A2:V2')
    c = ws['A2']
    c.value = f'Citco PCAP Extract  |  Quarter Ending {quarter_label}  |  (USD, Unaudited)'
    c.font = FONT_SUBTITLE
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 16
    
    ws.row_dimensions[3].height = 14  # spacer
    
    # ── Section labels (row 4) ───────────────────────────────────────────
    sections = [
        ('A4', 'D4', 'Investor Info'),
        ('E4', 'H4', 'Capital Commitment (ITD)'),
        ('I4', 'N4', 'Quarter To Date (QTD)'),
        ('O4', 'T4', 'Year To Date (YTD)'),
    ]
    for start, end, label in sections:
        ws.merge_cells(f'{start}:{end}')
        c = ws[start]
        c.value = label
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = Alignment(horizontal='center', vertical='center')
        c.border = BORDER
    ws.row_dimensions[4].height = 18
    
    # ── Column headers (row 5) ───────────────────────────────────────────
    headers = [
        'SF ID', 'Investment ID', 'Fund', 'Investor Name',
        'Funded Commitment', 'Return of Capital\n(Recallable)',
        'Unfunded Commitment', 'Total Commitment',
        'QTD\nBeg Balance', 'QTD\nContributions', 'QTD\nDistributions',
        'QTD\nNet Change (Ops)', 'QTD\nCarried Interest', 'QTD\nEnding Balance',
        'YTD\nBeg Balance', 'YTD\nContributions', 'YTD\nDistributions',
        'YTD\nNet Change (Ops)', 'YTD\nCarried Interest', 'YTD\nEnding Balance',
        'PDF Page', 'Notes',
    ]
    for col_idx, hdr in enumerate(headers, 1):
        c = ws.cell(row=5, column=col_idx)
        c.value = hdr
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[5].height = 32
    
    # ── Data rows (starting at row 6) ────────────────────────────────────
    curr_fund = None
    row = 6
    
    for idx, rec in enumerate(records):
        alt = (idx % 2 == 1)
        
        # Fund group divider
        if rec.get('Fund') != curr_fund:
            curr_fund = rec.get('Fund')
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=22)
            c = ws.cell(row=row, column=1)
            c.value = f'  {curr_fund}'
            c.font = FONT_GROUP
            c.fill = FILL_GROUP
            c.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[row].height = 15
            row += 1
        
        # Col A: SF ID — XLOOKUP B (Investment ID) into Alteryx Output col M -> col A
        # But the user's pattern actually was: XLOOKUP B<row> against Alteryx col B -> col A
        # And col B is XLOOKUP D<row> (investor name) against Alteryx col M -> col B
        # So:
        ws.cell(row=row, column=1).value = (
            f"=_xlfn.XLOOKUP(B{row},'{alteryx_tab_name}'!$B:$B,'{alteryx_tab_name}'!$A:$A)"
        )
        ws.cell(row=row, column=2).value = (
            f"=_xlfn.XLOOKUP(D{row},'{alteryx_tab_name}'!$M:$M,'{alteryx_tab_name}'!$B:$B)"
        )
        
        # Cols C-V: data from record
        data = [
            None, None,  # A, B already set
            rec.get('Fund'), rec.get('Investor Name'),
            rec.get('Funded Commitment'), rec.get('Return of Capital - Recallable'),
            rec.get('Unfunded Commitment'), rec.get('Total Commitment'),
            rec.get('QTD Beginning Balance'), rec.get('QTD Capital Contributions'),
            rec.get('QTD Capital Distributions'), rec.get('QTD Net Change from Operations'),
            rec.get('QTD Carried Interest Allocation'), rec.get('QTD Ending Balance'),
            rec.get('YTD Beginning Balance'), rec.get('YTD Capital Contributions'),
            rec.get('YTD Capital Distributions'), rec.get('YTD Net Change from Operations'),
            rec.get('YTD Carried Interest Allocation'), rec.get('YTD Ending Balance'),
            rec.get('Page'), '',
        ]
        
        for col_idx, val in enumerate(data, 1):
            c = ws.cell(row=row, column=col_idx)
            if col_idx <= 2:
                # Already set as formula above; just style
                pass
            else:
                c.value = val
            c.font = FONT_BODY
            c.fill = FILL_ALT if alt else PatternFill()
            c.border = BORDER
            
            if col_idx in [3, 4, 22]:
                c.alignment = Alignment(horizontal='left', vertical='center')
            elif col_idx == 21:
                c.alignment = Alignment(horizontal='center', vertical='center')
            else:
                c.alignment = Alignment(horizontal='right', vertical='center')
            
            if col_idx >= 5 and col_idx <= 20 and isinstance(val, (int, float)):
                c.number_format = FMT_CURR
        
        ws.row_dimensions[row].height = 15
        row += 1
    
    # ── Total row ────────────────────────────────────────────────────────
    ws.cell(row=row, column=1).value = 'TOTAL'
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    for c_idx in range(1, 5):
        cell = ws.cell(row=row, column=c_idx)
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal='left', vertical='center')
    
    data_start = 6
    for c_idx in range(5, 21):  # E through T
        col_letter = get_column_letter(c_idx)
        cell = ws.cell(row=row, column=c_idx)
        cell.value = f'=SUM({col_letter}{data_start}:{col_letter}{row-1})'
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL
        cell.border = BORDER
        cell.number_format = FMT_CURR
        cell.alignment = Alignment(horizontal='right', vertical='center')
    
    # Freeze
    ws.freeze_panes = 'E6'
    
    # Column widths
    col_widths = [
        20,  # A SF ID
        18,  # B Investment ID
        38,  # C Fund
        50,  # D Investor Name
        18, 20, 18, 16,  # E-H commitments
        16, 16, 16, 18, 16, 16,  # I-N QTD
        16, 16, 16, 18, 16, 16,  # O-T YTD
        8,   # U PDF Page
        20,  # V Notes
    ]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    
    return row  # last row written
