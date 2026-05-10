"""
Builds the '[QE date] PCAP Tie-out' sheet — the main reconciliation tab.

This sheet has cols A-CI (1-87) following the exact column structure of the
prior quarter's PCAPs tab. Cols A-AO (1-41) are hardcoded shadow values
copied from the workpaper's [QE] PCAPs tab. Cols AP-CI (42-87) are added
with formulas that link to the Citco Extract tab and the nav pack tabs.

USAGE:
    from build_tieout import build_tieout_tab
    
    build_tieout_tab(
        dst_wb=wb,
        src_pcap_tab=wb['03.31.2026 PCAPs'],   # workpaper's PCAPs tab (data_only)
        citco_extract_tab_name='Citco Extract Q1 2026',
        qe_label='03.31.2026',
        nav_pack_present=True,    # if False, leave nav-pack-dependent cells blank
    )

See references/column_map.md for full column reference.
"""

from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from copy import copy as xcopy

# Brand
GREEN      = "007B63"
WHITE      = "FFFFFF"
SOFT_BLACK = "333333"
ECRU       = "CAC2BA"
LIGHT_ECRU = "FEF8F3"
ICE_BLUE   = "E3ECF6"
DARK_GREY  = "4A4A4A"
BROWN      = "5B3A29"

THIN = Side(style='thin', color=ECRU)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT_CURR = '#,##0.00_);(#,##0.00);"-"'

FONT_HEADER = Font(name='Segoe UI', size=10, bold=True, color=WHITE)
FONT_BODY   = Font(name='Segoe UI', size=10, color=SOFT_BLACK)
FONT_LINK   = Font(name='Segoe UI', size=10, color="008000")  # green = cross-sheet
FONT_TOTAL  = Font(name='Segoe UI', size=10, bold=True, color=SOFT_BLACK)


def _hdr(ws, row, col, text, bg=GREEN):
    c = ws.cell(row=row, column=col)
    c.value = text
    c.font = FONT_HEADER
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    c.border = BORDER


def _section_label(ws, row, start_col, end_col, text, bg=GREEN):
    if start_col < end_col:
        ws.merge_cells(start_row=row, start_column=start_col,
                       end_row=row, end_column=end_col)
    c = ws.cell(row=row, column=start_col)
    c.value = text
    c.font = FONT_HEADER
    c.fill = PatternFill('solid', fgColor=bg)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = BORDER


def _sep(ws, row, col):
    """Draw a small grey separator cell."""
    c = ws.cell(row=row, column=col)
    c.fill = PatternFill('solid', fgColor='D3D3D3')
    c.border = BORDER


def build_tieout_tab(dst_wb, src_pcap_tab, citco_extract_tab_name,
                     qe_label, nav_pack_present=True,
                     position=None, dst_name=None):
    """Build the tie-out tab and add it to dst_wb.
    
    Args:
        dst_wb: destination workbook
        src_pcap_tab: source worksheet object (the workpaper's [QE] PCAPs tab,
                      loaded with data_only=True so formulas resolve to values)
        citco_extract_tab_name: name of the Citco Extract tab in dst_wb
                                (e.g., 'Citco Extract Q1 2026')
        qe_label: quarter end date label (e.g., '03.31.2026')
        nav_pack_present: if True, write nav pack XLOOKUP formulas;
                          if False, leave those cells blank with placeholder
        position: 0-indexed sheet position (default: end)
        dst_name: name for the new tab (default: '[qe_label] PCAP Tie-out')
    
    Returns:
        Tuple of (worksheet, list_of_investor_rows).
        investor_rows is a list of (excel_row, investor_name, le_desc) tuples.
    """
    if dst_name is None:
        dst_name = f'{qe_label} PCAP Tie-out'
    
    if dst_name in dst_wb.sheetnames:
        del dst_wb[dst_name]
    
    if position is not None:
        ws = dst_wb.create_sheet(dst_name, position)
    else:
        ws = dst_wb.create_sheet(dst_name)
    ws.sheet_view.showGridLines = False
    
    # ── Step 1: Copy cols A-AO from src_pcap_tab as hardcoded values ─────
    MAX_SHADOW_COL = 41  # AO
    
    for row in src_pcap_tab.iter_rows(min_row=1, max_row=src_pcap_tab.max_row,
                                       max_col=MAX_SHADOW_COL):
        for sc in row:
            dc = ws.cell(row=sc.row, column=sc.column)
            dc.value = sc.value  # data_only=True → hardcoded values
            if sc.has_style:
                dc.font = xcopy(sc.font)
                dc.fill = xcopy(sc.fill)
                dc.border = xcopy(sc.border)
                dc.alignment = xcopy(sc.alignment)
                dc.number_format = sc.number_format
    
    # Merged cells in A-AO range
    for mc in src_pcap_tab.merged_cells.ranges:
        if mc.max_col <= MAX_SHADOW_COL:
            try:
                ws.merge_cells(str(mc))
            except Exception:
                pass
    
    # Row heights
    for rn, rd in src_pcap_tab.row_dimensions.items():
        if rd.height:
            ws.row_dimensions[rn].height = rd.height
    
    # Col widths for A-AO
    for cl, cd in src_pcap_tab.column_dimensions.items():
        from openpyxl.utils import column_index_from_string
        try:
            col_num = column_index_from_string(cl)
        except Exception:
            continue
        if col_num <= MAX_SHADOW_COL and cd.width:
            ws.column_dimensions[cl].width = cd.width
    
    ws.freeze_panes = 'E9'
    
    # ── Step 2: Identify investor data rows ──────────────────────────────
    HEADER_ROW = 8
    DATA_START = 9
    investor_rows = []
    total_row = None
    
    for r in range(DATA_START, src_pcap_tab.max_row + 1):
        nm = src_pcap_tab.cell(row=r, column=3).value
        le = src_pcap_tab.cell(row=r, column=2).value
        if nm and str(nm).strip() == 'Total':
            total_row = r
            break
        if nm and str(nm).strip() not in ('', 'Check'):
            sf_id = src_pcap_tab.cell(row=r, column=1).value
            if sf_id or nm:
                investor_rows.append((r, str(nm).strip(), str(le or '').strip()))
    
    # ── Step 3: Define column positions (mirroring 12.31.2025 structure) ─
    # Shadow column positions (already in cols 1-41):
    S_FUNDED, S_ROC, S_UNFUND, S_COMMIT = 23, 24, 26, 27
    S_BEG, S_CONT, S_DIST, S_NINC, S_CIA, S_END = 34, 35, 36, 37, 38, 39
    
    # New Citco section starts at AP=42
    C = 42
    CAS_FUNDED, CAS_ROC, CAS_UNFUND, CAS_COMMIT, CAS_FOOT = C, C+1, C+2, C+3, C+4
    SEP1 = C+5
    QTD_BEG, QTD_CONT, QTD_DIST, QTD_NINC, QTD_CIA, QTD_END, QTD_FOOT = (
        C+6, C+7, C+8, C+9, C+10, C+11, C+12)
    SEP2 = C+13
    YTD_BEG, YTD_CONT, YTD_DIST, YTD_NINC, YTD_CIA, YTD_END, YTD_FOOT = (
        C+14, C+15, C+16, C+17, C+18, C+19, C+20)
    SEP3 = C+21
    CHK_FUNDED, CHK_ROC, CHK_UNFUND, CHK_COMMIT = C+22, C+23, C+24, C+25
    SEP4 = C+26
    CHK_BEG, CHK_CONT, CHK_DIST, CHK_NINC, CHK_CIA, CHK_END = (
        C+27, C+28, C+29, C+30, C+31, C+32)
    SEP5 = C+33
    YCHK_BEG, YCHK_CONT, YCHK_DIST, YCHK_NINC, YCHK_CIA, YCHK_END = (
        C+34, C+35, C+36, C+37, C+38, C+39)
    SEP6 = C+40
    XCHK_NAVPACK, XCHK_CONSIST, XCHK_SHADOW, XCHK_CITCO_NAV, XCHK_FINAL = (
        C+41, C+42, C+43, C+44, C+45)
    
    # ── Step 4: Section labels (row 7) ───────────────────────────────────
    _section_label(ws, 7, CAS_FUNDED, CAS_FOOT, f'{qe_label} CAS - Per Citco PCAP')
    _sep(ws, 7, SEP1)
    _section_label(ws, 7, QTD_BEG, QTD_FOOT, 'QTD - Per Citco PCAP')
    _sep(ws, 7, SEP2)
    _section_label(ws, 7, YTD_BEG, YTD_FOOT, 'YTD - Per Citco PCAP')
    _sep(ws, 7, SEP3)
    _section_label(ws, 7, CHK_FUNDED, CHK_COMMIT, 'Unfunded Roll Check', bg=BROWN)
    _sep(ws, 7, SEP4)
    _section_label(ws, 7, CHK_BEG, CHK_END, 'QTD Check', bg=BROWN)
    _sep(ws, 7, SEP5)
    _section_label(ws, 7, YCHK_BEG, YCHK_END, 'YTD Check', bg=BROWN)
    _sep(ws, 7, SEP6)
    _section_label(ws, 7, XCHK_NAVPACK, XCHK_FINAL, 'Additional Checks', bg=DARK_GREY)
    
    # ── Step 5: Column headers (row 8) ───────────────────────────────────
    _hdr(ws, HEADER_ROW, CAS_FUNDED, 'Funded')
    _hdr(ws, HEADER_ROW, CAS_ROC, 'ROC')
    _hdr(ws, HEADER_ROW, CAS_UNFUND, 'Unfunded')
    _hdr(ws, HEADER_ROW, CAS_COMMIT, 'Commitments')
    _hdr(ws, HEADER_ROW, CAS_FOOT, 'Footing')
    _sep(ws, HEADER_ROW, SEP1)
    
    qtd_headers = ['Beg', 'Cont / (Return of prev contrib)', 'Distributions',
                   'Change in partners capital from ops',
                   'Carried interest allocation', 'Ending Balance (Ending NAV)',
                   'Footing']
    for col, txt in zip([QTD_BEG, QTD_CONT, QTD_DIST, QTD_NINC, QTD_CIA, QTD_END, QTD_FOOT],
                         qtd_headers):
        _hdr(ws, HEADER_ROW, col, txt)
    _sep(ws, HEADER_ROW, SEP2)
    
    for col, txt in zip([YTD_BEG, YTD_CONT, YTD_DIST, YTD_NINC, YTD_CIA, YTD_END, YTD_FOOT],
                         qtd_headers):  # same labels for YTD
        _hdr(ws, HEADER_ROW, col, txt)
    _sep(ws, HEADER_ROW, SEP3)
    
    for col, txt in zip([CHK_FUNDED, CHK_ROC, CHK_UNFUND, CHK_COMMIT],
                         ['Funded Check', 'ROC Check', 'Unfunded Check', 'Commitments Check']):
        _hdr(ws, HEADER_ROW, col, txt, bg=BROWN)
    _sep(ws, HEADER_ROW, SEP4)
    
    for col, txt in zip([CHK_BEG, CHK_CONT, CHK_DIST, CHK_NINC, CHK_CIA, CHK_END],
                         ['Beg Bal', 'Contribution Check', 'Distribution Check',
                          'Net Income check\n(Shadow vs Citco QTD)',
                          'QTD Carried Interest Check\n(Shadow vs Citco)',
                          'Ending Balance Check']):
        _hdr(ws, HEADER_ROW, col, txt, bg=BROWN)
    _sep(ws, HEADER_ROW, SEP5)
    
    for col, txt in zip([YCHK_BEG, YCHK_CONT, YCHK_DIST, YCHK_NINC, YCHK_CIA, YCHK_END],
                         ['Opening Bal Check', 'Contributions Check', 'Distributions Check',
                          'Change in partners capital check',
                          'Carried interest allocation check', 'Ending Balance Check']):
        _hdr(ws, HEADER_ROW, col, txt, bg=BROWN)
    _sep(ws, HEADER_ROW, SEP6)
    
    for col, txt in zip([XCHK_NAVPACK, XCHK_CONSIST, XCHK_SHADOW, XCHK_CITCO_NAV, XCHK_FINAL],
                         ['Ending Bal Check to NAV Pack', 'Ending Bal Consistency Check',
                          'Ending Bal Check to Shadow Calc',
                          'Ending NAV Per Citco Partners Allocation', 'Check']):
        _hdr(ws, HEADER_ROW, col, txt, bg=DARK_GREY)
    
    ws.row_dimensions[HEADER_ROW].height = 44
    
    # ── Step 6: Populate data rows ───────────────────────────────────────
    EXT = citco_extract_tab_name
    
    def index_match(field_letter, r):
        """INDEX/MATCH from Citco Extract using investor name in col D."""
        return (f"=IFERROR(INDEX('{EXT}'!${field_letter}:${field_letter},"
                f"MATCH(C{r},'{EXT}'!$D:$D,0)),\"\")")
    
    # Map citco extract field letters to source columns
    # E=Funded, F=ROC, G=Unfunded, H=Commit
    # I=QTD Beg, J=QTD Cont, K=QTD Dist, L=QTD NetCh, M=QTD CIA, N=QTD End
    # O=YTD Beg, P=YTD Cont, Q=YTD Dist, R=YTD NetCh, S=YTD CIA, T=YTD End
    
    def write_link(r, col, formula):
        c = ws.cell(row=r, column=col)
        c.value = formula
        c.font = FONT_LINK
        c.fill = PatternFill('solid', fgColor=LIGHT_ECRU) if r % 2 == 0 else PatternFill()
        c.border = BORDER
        c.alignment = Alignment(horizontal='right', vertical='center')
        c.number_format = FMT_CURR
    
    def write_formula(r, col, formula, fmt=FMT_CURR, fill_check=False):
        c = ws.cell(row=r, column=col)
        c.value = formula
        c.font = FONT_BODY
        if fill_check:
            c.fill = PatternFill('solid', fgColor=ICE_BLUE)
        else:
            c.fill = PatternFill('solid', fgColor=LIGHT_ECRU) if r % 2 == 0 else PatternFill()
        c.border = BORDER
        c.alignment = Alignment(horizontal='center' if fill_check else 'right',
                                 vertical='center')
        if fmt and not fill_check:
            c.number_format = fmt
    
    for (r, _name, _le) in investor_rows:
        # ── CAS section ──
        write_link(r, CAS_FUNDED, index_match('E', r))
        write_link(r, CAS_ROC, index_match('F', r))
        write_link(r, CAS_UNFUND, index_match('G', r))
        write_link(r, CAS_COMMIT, index_match('H', r))
        
        # CAS Footing: Funded + ROC + Unfunded = Commitments  (returns TRUE/FALSE)
        write_formula(r, CAS_FOOT,
            f"=IFERROR({get_column_letter(CAS_FUNDED)}{r},0)"
            f"+IFERROR({get_column_letter(CAS_ROC)}{r},0)"
            f"+IFERROR({get_column_letter(CAS_UNFUND)}{r},0)"
            f"=IFERROR({get_column_letter(CAS_COMMIT)}{r},0)",
            fmt=None)
        
        _sep(ws, r, SEP1)
        
        # ── QTD section ──
        write_link(r, QTD_BEG, index_match('I', r))
        write_link(r, QTD_CONT, index_match('J', r))
        write_link(r, QTD_DIST, index_match('K', r))
        write_link(r, QTD_NINC, index_match('L', r))
        write_link(r, QTD_CIA, index_match('M', r))
        write_link(r, QTD_END, index_match('N', r))
        
        # QTD Footing: Beg + Cont + Dist + NetCh + CIA = End
        ql = [get_column_letter(c) for c in [QTD_BEG, QTD_CONT, QTD_DIST, QTD_NINC, QTD_CIA]]
        qe = get_column_letter(QTD_END)
        foot_qtd = ('=' + '+'.join(f'IFERROR({l}{r},0)' for l in ql)
                    + f'=IFERROR({qe}{r},0)')
        write_formula(r, QTD_FOOT, foot_qtd, fmt=None)
        
        _sep(ws, r, SEP2)
        
        # ── YTD section ──
        write_link(r, YTD_BEG, index_match('O', r))
        write_link(r, YTD_CONT, index_match('P', r))
        write_link(r, YTD_DIST, index_match('Q', r))
        write_link(r, YTD_NINC, index_match('R', r))
        write_link(r, YTD_CIA, index_match('S', r))
        # User's pattern: BI uses XLOOKUP on SF ID rather than INDEX/MATCH on name
        write_link(r, YTD_END,
            f"=_xlfn.XLOOKUP(A{r},'{EXT}'!A:A,'{EXT}'!T:T)")
        
        yl = [get_column_letter(c) for c in [YTD_BEG, YTD_CONT, YTD_DIST, YTD_NINC, YTD_CIA]]
        ye = get_column_letter(YTD_END)
        foot_ytd = ('=' + '+'.join(f'IFERROR({l}{r},0)' for l in yl)
                    + f'=IFERROR({ye}{r},0)')
        write_formula(r, YTD_FOOT, foot_ytd, fmt=None)
        
        _sep(ws, r, SEP3)
        
        # ── Unfunded Roll Check ── (plain equality)
        write_formula(r, CHK_FUNDED, f'={get_column_letter(S_FUNDED)}{r}={get_column_letter(CAS_FUNDED)}{r}',
                       fill_check=True)
        write_formula(r, CHK_ROC,
                       f'={get_column_letter(CAS_ROC)}{r}=({get_column_letter(S_ROC)}{r}+{get_column_letter(25)}{r})',
                       fill_check=True)  # ROC = X + Y (Non-Recallable Distros)
        write_formula(r, CHK_UNFUND, f'={get_column_letter(S_UNFUND)}{r}={get_column_letter(CAS_UNFUND)}{r}',
                       fill_check=True)
        write_formula(r, CHK_COMMIT, f'={get_column_letter(S_COMMIT)}{r}={get_column_letter(CAS_COMMIT)}{r}',
                       fill_check=True)
        _sep(ws, r, SEP4)
        
        # ── QTD Check ──
        write_formula(r, CHK_BEG, f'={get_column_letter(QTD_BEG)}{r}=I{r}', fill_check=True)
        # Contribution check: AW = L + J + K (workpaper cols)
        write_formula(r, CHK_CONT,
                       f'={get_column_letter(QTD_CONT)}{r}=(L{r}+J{r}+K{r})',
                       fill_check=True)
        write_formula(r, CHK_DIST, f'={get_column_letter(QTD_DIST)}{r}=M{r}', fill_check=True)
        
        # NavPack-dependent checks: BT, BU, BV
        if nav_pack_present:
            write_formula(r, CHK_NINC,
                f"={get_column_letter(QTD_NINC)}{r}=_xlfn.XLOOKUP(A{r},"
                f"'Investran Allocation - QTD'!$D:$D,"
                f"'Investran Allocation - QTD'!$Y:$Y)",
                fill_check=True)
            write_formula(r, CHK_CIA,
                f"={get_column_letter(QTD_CIA)}{r}=_xlfn.XLOOKUP(A{r},"
                f"'Investran Allocation - QTD'!$D:$D,"
                f"'Investran Allocation - QTD'!$AA:$AA)",
                fill_check=True)
            write_formula(r, CHK_END,
                f"={get_column_letter(QTD_END)}{r}=_xlfn.XLOOKUP(A{r},"
                f"'Investran Allocation - QTD'!$D:$D,"
                f"'Investran Allocation - QTD'!$AB:$AB)",
                fill_check=True)
        else:
            write_formula(r, CHK_NINC, '"Pending Nav Pack"', fmt=None, fill_check=True)
            write_formula(r, CHK_CIA, '"Pending Nav Pack"', fmt=None, fill_check=True)
            write_formula(r, CHK_END, '"Pending Nav Pack"', fmt=None, fill_check=True)
        _sep(ws, r, SEP5)
        
        # ── YTD Check ──
        write_formula(r, YCHK_BEG, f'={get_column_letter(YTD_BEG)}{r}={get_column_letter(S_BEG)}{r}',
                       fill_check=True)
        write_formula(r, YCHK_CONT, f'={get_column_letter(YTD_CONT)}{r}={get_column_letter(S_CONT)}{r}',
                       fill_check=True)
        write_formula(r, YCHK_DIST, f'={get_column_letter(YTD_DIST)}{r}={get_column_letter(S_DIST)}{r}',
                       fill_check=True)
        write_formula(r, YCHK_NINC, f'={get_column_letter(YTD_NINC)}{r}={get_column_letter(S_NINC)}{r}',
                       fill_check=True)
        # CIA and Ending Bal use ABS+tolerance (rounding tolerance)
        write_formula(r, YCHK_CIA,
            f'=IF(AND(ISNUMBER({get_column_letter(S_CIA)}{r}),'
            f'ISNUMBER({get_column_letter(YTD_CIA)}{r})),'
            f'ABS({get_column_letter(S_CIA)}{r}-{get_column_letter(YTD_CIA)}{r})<0.02,'
            f'IF(AND(ISBLANK({get_column_letter(S_CIA)}{r}),'
            f'ISBLANK({get_column_letter(YTD_CIA)}{r})),TRUE(),"N/A"))',
            fill_check=True)
        write_formula(r, YCHK_END,
            f'=IF(AND(ISNUMBER({get_column_letter(S_END)}{r}),'
            f'ISNUMBER({get_column_letter(YTD_END)}{r})),'
            f'ABS({get_column_letter(S_END)}{r}-{get_column_letter(YTD_END)}{r})<0.02,'
            f'IF(AND(ISBLANK({get_column_letter(S_END)}{r}),'
            f'ISBLANK({get_column_letter(YTD_END)}{r})),TRUE(),"N/A"))',
            fill_check=True)
        _sep(ws, r, SEP6)
        
        # ── Additional Checks ──
        if nav_pack_present:
            write_formula(r, XCHK_NAVPACK,
                f"={get_column_letter(YTD_END)}{r}=_xlfn.XLOOKUP(A{r},"
                f"'Investran Allocation - YTD'!$D:$D,"
                f"'Investran Allocation - YTD'!$AC:$AC)",
                fill_check=True)
        else:
            write_formula(r, XCHK_NAVPACK, '"Pending Nav Pack"', fmt=None, fill_check=True)
        
        write_formula(r, XCHK_CONSIST,
            f'={get_column_letter(YTD_END)}{r}={get_column_letter(QTD_END)}{r}',
            fill_check=True)
        write_formula(r, XCHK_SHADOW,
            f"=_xlfn.XLOOKUP(A{r},'QTD Allocation'!A:A,'QTD Allocation'!U:U)"
            f"-{get_column_letter(YTD_END)}{r}",
            fmt=FMT_CURR)
        
        if nav_pack_present:
            write_link(r, XCHK_CITCO_NAV,
                f"=_xlfn.XLOOKUP(A{r},'Partners Allocation'!$D:$D,"
                f"'Partners Allocation'!$AG:$AG)")
            write_formula(r, XCHK_FINAL,
                f'={get_column_letter(XCHK_CITCO_NAV)}{r}-{get_column_letter(YTD_END)}{r}',
                fmt=FMT_CURR)
        else:
            write_formula(r, XCHK_CITCO_NAV, '"Pending Nav Pack"', fmt=None, fill_check=True)
            write_formula(r, XCHK_FINAL, '"Pending Nav Pack"', fmt=None, fill_check=True)
    
    # ── Step 7: Total row ────────────────────────────────────────────────
    if total_row and investor_rows:
        first_data = investor_rows[0][0]
        last_data = investor_rows[-1][0]
        for col in [CAS_FUNDED, CAS_ROC, CAS_UNFUND, CAS_COMMIT,
                    QTD_BEG, QTD_CONT, QTD_DIST, QTD_NINC, QTD_CIA, QTD_END,
                    YTD_BEG, YTD_CONT, YTD_DIST, YTD_NINC, YTD_CIA, YTD_END]:
            cl = get_column_letter(col)
            c = ws.cell(row=total_row, column=col)
            c.value = f'=SUM({cl}{first_data}:{cl}{last_data})'
            c.font = FONT_TOTAL
            c.fill = PatternFill('solid', fgColor=ECRU)
            c.border = Border(left=THIN, right=THIN,
                               top=Side(style='medium', color=SOFT_BLACK),
                               bottom=THIN)
            c.number_format = FMT_CURR
            c.alignment = Alignment(horizontal='right', vertical='center')
    
    # ── Step 8: Column widths for new cols ───────────────────────────────
    new_widths = {
        CAS_FUNDED: 14, CAS_ROC: 14, CAS_UNFUND: 14, CAS_COMMIT: 14, CAS_FOOT: 13,
        SEP1: 3,
        QTD_BEG: 15, QTD_CONT: 18, QTD_DIST: 15, QTD_NINC: 18, QTD_CIA: 16, QTD_END: 16, QTD_FOOT: 13,
        SEP2: 3,
        YTD_BEG: 15, YTD_CONT: 18, YTD_DIST: 15, YTD_NINC: 18, YTD_CIA: 16, YTD_END: 16, YTD_FOOT: 13,
        SEP3: 3,
        CHK_FUNDED: 12, CHK_ROC: 12, CHK_UNFUND: 12, CHK_COMMIT: 12,
        SEP4: 3,
        CHK_BEG: 10, CHK_CONT: 14, CHK_DIST: 13, CHK_NINC: 16, CHK_CIA: 16, CHK_END: 14,
        SEP5: 3,
        YCHK_BEG: 13, YCHK_CONT: 14, YCHK_DIST: 13, YCHK_NINC: 16, YCHK_CIA: 16, YCHK_END: 14,
        SEP6: 3,
        XCHK_NAVPACK: 16, XCHK_CONSIST: 16, XCHK_SHADOW: 16, XCHK_CITCO_NAV: 18, XCHK_FINAL: 12,
    }
    for col, w in new_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    
    return ws, investor_rows
