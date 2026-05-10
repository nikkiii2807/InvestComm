"""
Main orchestrator for the PCAP recon master file.

Takes whichever of the 3 input files were provided and produces:
  1. A standalone Citco Extract Excel file (if PDF is provided)
  2. The recon master file (PDF + workpaper minimum)

The master file has 8 tabs when all 3 inputs are present, fewer if some
are missing. It will gracefully fill in nav pack tabs on a later run.

USAGE:
    python build_recon.py \\
        --pdf /path/to/Combined_PCAPs.pdf \\
        --workpaper /path/to/Quarterly_Workpaper.xlsx \\
        --navpack /path/to/Nav_Pack.xlsx \\
        --qe-date 03.31.2026 \\
        --output-dir /mnt/user-data/outputs

Args may be omitted to handle partial inputs:
  - PDF only: produces standalone Citco Extract
  - PDF + workpaper: produces 5-tab recon (no nav pack section populated)
  - PDF + workpaper + nav pack: produces full 8-tab recon

If --qe-date is not supplied, attempts to infer from workpaper tab names
(e.g., looking for tabs matching pattern '\\d{2}.\\d{2}.\\d{4} PCAPs').
"""

import argparse
import os
import re
import shutil
import sys
from pathlib import Path

# Make scripts importable when run from anywhere
sys.path.insert(0, str(Path(__file__).parent))

from openpyxl import load_workbook, Workbook

from extract_pdf import extract_pdf_data
from copy_tab import copy_tab_hardcoded
from build_citco_extract import build_citco_extract_sheet
from build_tieout import build_tieout_tab


def infer_qe_date(workpaper_path):
    """Try to determine the quarter end date from workpaper tab names.
    
    Looks for the LATEST tab matching pattern '\\d{2}.\\d{2}.\\d{4} PCAPs'.
    Returns date string in 'MM.DD.YYYY' format or None if not found.
    """
    wb = load_workbook(workpaper_path, read_only=True, data_only=True)
    pattern = re.compile(r'(\d{2}\.\d{2}\.\d{4})\s+PCAPs')
    
    matches = []
    for sn in wb.sheetnames:
        m = pattern.search(sn)
        if m:
            matches.append(m.group(1))
    
    wb.close()
    
    if not matches:
        return None
    
    # Sort by year-month-day to find the latest
    def date_key(s):
        mm, dd, yyyy = s.split('.')
        return (int(yyyy), int(mm), int(dd))
    
    return sorted(matches, key=date_key)[-1]


def infer_prior_qe(qe_date):
    """Given an MM.DD.YYYY string, return the prior quarter end."""
    mm, dd, yyyy = qe_date.split('.')
    mm, yyyy = int(mm), int(yyyy)
    
    quarters = {3: ('12', 31, yyyy - 1),
                6: ('03', 31, yyyy),
                9: ('06', 30, yyyy),
                12: ('09', 30, yyyy)}
    
    if mm not in quarters:
        return None
    pmm, pdd, pyyyy = quarters[mm]
    return f"{pmm}.{int(pdd):02d}.{pyyyy}"


def quarter_label_from_date(qe_date):
    """Convert MM.DD.YYYY to 'Q[N] [Year]' label."""
    mm, dd, yyyy = qe_date.split('.')
    mm, yyyy = int(mm), int(yyyy)
    q_map = {3: 'Q1', 6: 'Q2', 9: 'Q3', 12: 'Q4'}
    return f"{q_map.get(mm, f'Q?')} {yyyy}"


def find_alteryx_tab_name(wb, prior_qe_date):
    """Find the tab matching '[prior_qe]_Alteryx Output' pattern.
    
    User's pattern uses 'YY.MM.DD_Alteryx Output' (e.g., '12.31.25_Alteryx Output')
    not 'MM.DD.YYYY_Alteryx Output'. Try both.
    """
    if prior_qe_date:
        mm, dd, yyyy = prior_qe_date.split('.')
        yy = yyyy[-2:]
        candidates = [
            f"{mm}.{dd}.{yy}_Alteryx Output",
            f"{mm}.{dd}.{yyyy}_Alteryx Output",
            f"{prior_qe_date}_Alteryx Output",
        ]
        for c in candidates:
            if c in wb.sheetnames:
                return c
    
    # Fallback: any tab with 'Alteryx' in the name
    for sn in wb.sheetnames:
        if 'Alteryx' in sn:
            return sn
    return None


def main():
    parser = argparse.ArgumentParser(description='Build PCAP recon master file')
    parser.add_argument('--pdf', required=True,
                        help='Path to combined Citco PCAP PDF (REQUIRED)')
    parser.add_argument('--workpaper', required=True,
                        help='Path to quarterly workpaper Excel (REQUIRED)')
    parser.add_argument('--navpack', required=True,
                        help='Path to nav pack Excel (REQUIRED)')
    parser.add_argument('--qe-date', help='Quarter end date (MM.DD.YYYY); inferred if omitted')
    parser.add_argument('--output-dir', default='/mnt/user-data/outputs',
                        help='Output directory')
    parser.add_argument('--version', default='v1', help='Version tag for output filename')
    
    args = parser.parse_args()
    
    # All three inputs are required
    missing = []
    if not args.pdf or not os.path.exists(args.pdf):
        missing.append(f"--pdf ({args.pdf})")
    if not args.workpaper or not os.path.exists(args.workpaper):
        missing.append(f"--workpaper ({args.workpaper})")
    if not args.navpack or not os.path.exists(args.navpack):
        missing.append(f"--navpack ({args.navpack})")
    
    if missing:
        print(f"ERROR: Missing or invalid input file(s):")
        for m in missing:
            print(f"  - {m}")
        print(f"\nAll three inputs are required to build the recon master file.")
        sys.exit(1)
    
    os.makedirs(args.output_dir, exist_ok=True)
    
    # ── Determine QE date and labels ─────────────────────────────────────
    qe_date = args.qe_date
    if not qe_date and args.workpaper:
        qe_date = infer_qe_date(args.workpaper)
    if not qe_date:
        print("ERROR: Could not infer QE date. Provide --qe-date.")
        sys.exit(1)
    
    prior_qe = infer_prior_qe(qe_date)
    quarter_label = quarter_label_from_date(qe_date)
    
    qe_underscore = qe_date.replace('.', '_')
    
    print(f"\n{'='*60}")
    print(f"PCAP Recon Build")
    print(f"{'='*60}")
    print(f"Quarter end:  {qe_date} ({quarter_label})")
    print(f"Prior QE:     {prior_qe}")
    print(f"PDF:          {args.pdf or 'NOT PROVIDED'}")
    print(f"Workpaper:    {args.workpaper or 'NOT PROVIDED'}")
    print(f"Nav pack:     {args.navpack or 'NOT PROVIDED'}")
    print(f"Output dir:   {args.output_dir}")
    print()
    
    # ── Step 1: Extract PDF ──────────────────────────────────────────────
    records = []
    if args.pdf:
        print(f"[1/4] Extracting PDF...")
        records = extract_pdf_data(args.pdf)
        print(f"      → {len(records)} investor records extracted")
        for r in records:
            print(f"        • [Pg {r['Page']}] {r['Investor Name']} | End={r['QTD Ending Balance']}")
    
    # ── Step 2: Build standalone Citco Extract ──────────────────────────
    extract_path = None
    if records:
        print(f"\n[2/4] Building standalone Citco Extract file...")
        extract_path = os.path.join(args.output_dir,
                                     f'Citco_PCAP_Extract_{quarter_label.replace(" ", "_")}.xlsx')
        wb_ext = Workbook()
        wb_ext.remove(wb_ext.active)
        ws_ext = wb_ext.create_sheet(f'Citco Extract {quarter_label}')
        # Use a placeholder alteryx tab name; this standalone file doesn't have one
        build_citco_extract_sheet(ws_ext, records, quarter_label=quarter_label,
                                   alteryx_tab_name='12.31.25_Alteryx Output')
        wb_ext.save(extract_path)
        print(f"      → Saved: {extract_path}")
    
    # ── Step 3: Build recon master ──────────────────────────────────────
    print(f"\n[3/4] Building recon master file...")
    master_path = os.path.join(args.output_dir,
                                 f'{qe_underscore}_PCAPs_tieout_{args.version}.xlsx')
    shutil.copy2(args.workpaper, master_path)
    
    # Open workpaper data_only=True for hardcoded copies
    src_wb_data = load_workbook(args.workpaper, data_only=True)
    
    # Open destination as the workpaper itself (we'll modify it)
    # Actually: start fresh — create a new workbook to hold ONLY the recon tabs
    # so we don't carry forward the full workpaper. But user's pattern was to
    # extract specific tabs. Let's create a new wb.
    dst_wb = Workbook()
    dst_wb.remove(dst_wb.active)
    
    # Tab 1: Citco Extract Q[N] [Year]
    citco_tab_name = f'Citco Extract {quarter_label}'
    print(f"      → Building '{citco_tab_name}' tab...")
    ws_citco = dst_wb.create_sheet(citco_tab_name)
    
    # Determine alteryx tab name in the source
    alteryx_tab_name = find_alteryx_tab_name(src_wb_data, prior_qe)
    if not alteryx_tab_name:
        # Default to the convention
        if prior_qe:
            mm, dd, yyyy = prior_qe.split('.')
            alteryx_tab_name = f'{mm}.{dd}.{yyyy[-2:]}_Alteryx Output'
        else:
            alteryx_tab_name = '12.31.25_Alteryx Output'
    
    build_citco_extract_sheet(ws_citco, records, quarter_label=quarter_label,
                               alteryx_tab_name=alteryx_tab_name)
    
    # Tab 2: Tie-out tab
    qe_pcaps_tab = f'{qe_date} PCAPs'
    if qe_pcaps_tab not in src_wb_data.sheetnames:
        print(f"      ERROR: Workpaper has no tab '{qe_pcaps_tab}'")
        print(f"      Available tabs: {src_wb_data.sheetnames}")
        sys.exit(1)
    
    print(f"      → Building '{qe_date} PCAP Tie-out' tab...")
    src_pcap_tab = src_wb_data[qe_pcaps_tab]
    nav_pack_present = True  # Required input — always present
    build_tieout_tab(dst_wb, src_pcap_tab, citco_tab_name, qe_date,
                      nav_pack_present=nav_pack_present)
    
    # Tab 3: QTD Allocation (from workpaper)
    if 'QTD Allocation' in src_wb_data.sheetnames:
        print(f"      → Copying 'QTD Allocation' tab (hardcoded)...")
        copy_tab_hardcoded(src_wb_data, 'QTD Allocation', dst_wb, 'QTD Allocation')
    
    # Tab 4: Prior quarter PCAPs (format reference)
    prior_pcaps_tab = f'{prior_qe} PCAPs' if prior_qe else None
    if prior_pcaps_tab and prior_pcaps_tab in src_wb_data.sheetnames:
        print(f"      → Copying '{prior_pcaps_tab}' tab (format reference, hardcoded)...")
        copy_tab_hardcoded(src_wb_data, prior_pcaps_tab, dst_wb, prior_pcaps_tab)
    
    # Tab 5: Alteryx Output
    if alteryx_tab_name in src_wb_data.sheetnames:
        print(f"      → Copying '{alteryx_tab_name}' tab (hardcoded)...")
        copy_tab_hardcoded(src_wb_data, alteryx_tab_name, dst_wb, alteryx_tab_name)
    
    # ── Step 4: Add nav pack tabs ───────────────────────────────────────
    print(f"\n[4/4] Adding nav pack tabs...")
    nav_wb_data = load_workbook(args.navpack, data_only=True)
    missing_nav_tabs = []
    for tab in ['Partners Allocation', 'Investran Allocation - QTD',
                'Investran Allocation - YTD']:
        if tab in nav_wb_data.sheetnames:
            print(f"      → Copying '{tab}' tab (hardcoded)...")
            copy_tab_hardcoded(nav_wb_data, tab, dst_wb, tab)
        else:
            missing_nav_tabs.append(tab)
    
    if missing_nav_tabs:
        print(f"\n  WARNING: nav pack is missing required tab(s): {missing_nav_tabs}")
        print(f"  These nav-pack-dependent checks (BT, BU, BV, CE, CH) will not resolve.")
        print(f"  Available tabs in nav pack: {nav_wb_data.sheetnames}")
    
    # ── Save (NO recalc) ─────────────────────────────────────────────────
    dst_wb.save(master_path)
    
    # ── Summary ──────────────────────────────────────────────────────────
    print(f"\n{'='*60}")
    print(f"DONE")
    print(f"{'='*60}")
    print(f"Recon master:  {master_path}")
    if extract_path:
        print(f"Citco Extract: {extract_path}")
    print(f"Sheets:        {dst_wb.sheetnames}")
    print()
    print("⚠  Do NOT run LibreOffice recalc on this file — it breaks XLOOKUP.")
    print("    Excel will recalculate cleanly when opened.")
    
    return master_path


if __name__ == '__main__':
    main()
