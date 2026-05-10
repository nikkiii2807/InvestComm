"""
Copy a tab from a source workbook into a destination workbook.

By default copies as hardcoded values (formulas resolved to their cached values).
This requires the source workbook to be loaded with data_only=True.

USAGE:
    from copy_tab import copy_tab_hardcoded
    
    src_wb = load_workbook('source.xlsx', data_only=True)
    dst_wb = load_workbook('dest.xlsx')
    copy_tab_hardcoded(src_wb, 'Source Tab Name', dst_wb, 'New Tab Name')
    dst_wb.save('dest.xlsx')
"""

from copy import copy as xcopy


def copy_tab_hardcoded(src_wb, src_name, dst_wb, dst_name, position=None):
    """Copy a sheet from src_wb to dst_wb as pure values (no formulas).
    
    Args:
        src_wb: Source openpyxl Workbook (load with data_only=True)
        src_name: Name of sheet to copy from src_wb
        dst_wb: Destination openpyxl Workbook
        dst_name: Name to give the new sheet in dst_wb
        position: Optional 0-indexed position to insert at; default = end
    
    If a sheet with dst_name already exists in dst_wb, it is deleted first.
    Preserves: cell values, font/fill/border/alignment/number_format,
    merged cell ranges, row heights, column widths, freeze panes.
    """
    src_ws = src_wb[src_name]
    
    if dst_name in dst_wb.sheetnames:
        del dst_wb[dst_name]
    
    if position is not None:
        dst_ws = dst_wb.create_sheet(dst_name, position)
    else:
        dst_ws = dst_wb.create_sheet(dst_name)
    
    dst_ws.sheet_view.showGridLines = False
    
    # Cell values + styles
    for row in src_ws.iter_rows():
        for sc in row:
            dc = dst_ws.cell(row=sc.row, column=sc.column)
            dc.value = sc.value  # data_only=True means this is the cached value
            if sc.has_style:
                dc.font = xcopy(sc.font)
                dc.fill = xcopy(sc.fill)
                dc.border = xcopy(sc.border)
                dc.alignment = xcopy(sc.alignment)
                dc.number_format = sc.number_format
    
    # Merged cells
    for mc in src_ws.merged_cells.ranges:
        try:
            dst_ws.merge_cells(str(mc))
        except Exception:
            pass
    
    # Row heights
    for rn, rd in src_ws.row_dimensions.items():
        if rd.height:
            dst_ws.row_dimensions[rn].height = rd.height
    
    # Column widths
    for cl, cd in src_ws.column_dimensions.items():
        if cd.width:
            dst_ws.column_dimensions[cl].width = cd.width
    
    # Freeze panes
    if src_ws.freeze_panes:
        dst_ws.freeze_panes = src_ws.freeze_panes
    
    return dst_ws


def copy_tab_with_formulas(src_wb, src_name, dst_wb, dst_name, position=None,
                           max_col=None, max_row=None):
    """Copy a sheet preserving formulas (load src_wb without data_only).
    
    Same as copy_tab_hardcoded but does NOT resolve formulas. Use this when
    you want to preserve a sheet's formulas (e.g., copying the shadow PCAPs
    tab into the tie-out tab where cols A-AO should be hardcoded but you want
    the original formulas — this is rarely what you want; typically use
    hardcoded for the shadow side).
    """
    src_ws = src_wb[src_name]
    
    if dst_name in dst_wb.sheetnames:
        del dst_wb[dst_name]
    
    if position is not None:
        dst_ws = dst_wb.create_sheet(dst_name, position)
    else:
        dst_ws = dst_wb.create_sheet(dst_name)
    
    dst_ws.sheet_view.showGridLines = False
    
    last_row = max_row or src_ws.max_row
    last_col = max_col or src_ws.max_column
    
    for row in src_ws.iter_rows(min_row=1, max_row=last_row, max_col=last_col):
        for sc in row:
            dc = dst_ws.cell(row=sc.row, column=sc.column)
            dc.value = sc.value
            if sc.has_style:
                dc.font = xcopy(sc.font)
                dc.fill = xcopy(sc.fill)
                dc.border = xcopy(sc.border)
                dc.alignment = xcopy(sc.alignment)
                dc.number_format = sc.number_format
    
    for mc in src_ws.merged_cells.ranges:
        if mc.max_col <= last_col and mc.max_row <= last_row:
            try:
                dst_ws.merge_cells(str(mc))
            except Exception:
                pass
    
    for rn, rd in src_ws.row_dimensions.items():
        if rn <= last_row and rd.height:
            dst_ws.row_dimensions[rn].height = rd.height
    
    for cl, cd in src_ws.column_dimensions.items():
        if cd.width:
            dst_ws.column_dimensions[cl].width = cd.width
    
    if src_ws.freeze_panes:
        dst_ws.freeze_panes = src_ws.freeze_panes
    
    return dst_ws
