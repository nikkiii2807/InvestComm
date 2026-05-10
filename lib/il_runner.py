"""Apollo Navigator Aviation Fund — Investor Letter Quarterly Update.

Replaces a prior-quarter .docx letter shell with the current-quarter
values pulled from a Marketing Support .xlsx.

Updates:
  - Page 4 Key Statistics table (Table 0)
  - Each of the 21 Transaction Overview tables (Tables 5-25)
  - Narrative "transaction-level gross IRR and gross MOIC" sentences
  - Date strings throughout the document
  - Tracked changes (accepted)

Cell positions are confirmed against a real Q4 2025 Marketing Support
file. They differ slightly from the SKILL.md spec — see the comments
on each constant block.
"""
from __future__ import annotations

import re
import shutil
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

import openpyxl

# ============================================================================
# CONSTANTS
# ============================================================================

UNREALIZED_TXNS = {1, 3, 7, 8, 9, 10, 13, 14, 15, 16, 17, 18, 19, 20, 21}
REALIZED_TXNS   = {2, 4, 5, 6, 11, 12}
ALL_TXNS        = sorted(UNREALIZED_TXNS | REALIZED_TXNS)

# ---------- Tracked-changes helpers ----------
# Author + revision-id state for <w:ins> / <w:del> elements emitted by code.
TRACKED_AUTHOR = "Claude"
_REV_COUNTER = [10000]   # starts high to avoid colliding with any human revision ids


def _next_rev_id() -> str:
    _REV_COUNTER[0] += 1
    return str(_REV_COUNTER[0])


def _now_iso() -> str:
    return datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")


def _make_ins_element(new_text: str, rPr_template=None,
                      author: str = TRACKED_AUTHOR):
    """Build  <w:ins w:id=.. w:author=.. w:date=..><w:r>[rPr]<w:t>new_text</w:t></w:r></w:ins>."""
    from copy import deepcopy
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    ins = OxmlElement("w:ins")
    ins.set(qn("w:id"), _next_rev_id())
    ins.set(qn("w:author"), author)
    ins.set(qn("w:date"), _now_iso())
    r = OxmlElement("w:r")
    if rPr_template is not None:
        r.append(deepcopy(rPr_template))
    t = OxmlElement("w:t")
    t.text = new_text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    ins.append(r)
    return ins


def _wrap_run_in_del(run_xml, author: str = TRACKED_AUTHOR):
    """Wrap an existing <w:r> in <w:del>, in place. Converts <w:t> children
    to <w:delText> per the Word spec. Returns the new <w:del> element."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    parent = run_xml.getparent()
    idx = list(parent).index(run_xml)
    # Convert <w:t> → <w:delText>
    for t in list(run_xml.findall(qn("w:t"))):
        del_t = OxmlElement("w:delText")
        del_t.text = t.text
        del_t.set(qn("xml:space"), "preserve")
        # Replace t with del_t inside the run, preserving attributes
        run_xml.replace(t, del_t)
    # Wrap in <w:del>
    del_el = OxmlElement("w:del")
    del_el.set(qn("w:id"), _next_rev_id())
    del_el.set(qn("w:author"), author)
    del_el.set(qn("w:date"), _now_iso())
    parent.remove(run_xml)
    del_el.append(run_xml)
    parent.insert(idx, del_el)
    return del_el


# ============================================================================
# CONSTANTS
# ============================================================================


# Fund Summary — Column C, rows 11-19 (CONFIRMED against real MS file).
# Format: (key, label_in_letter, row, formatter)
FUND_SUMMARY_FIELDS = [
    ("itd_drawn",            "ITD Drawn Capital",                   11, "money_M_1d"),
    ("itd_distributed",      "ITD Distributed Capital",             12, "money_M_1d"),
    ("net_irr",              "Projected Net IRR",                   13, "pct_0d"),
    ("portfolio_valuation",  "Current Portfolio Valuation",         14, "money_M_1d"),
    ("n_unrealized",         "No. of Unrealized Investments",       15, "int"),
    ("n_realized",           "No. of Realized Investments",         16, "int"),
    ("n_aircraft_acquired",  "No. of Aircraft Acquired",            17, "int"),
    ("n_aircraft_portfolio", "No. of Aircraft in Current Portfolio",18, "int"),
    ("acquired_asset_value", "Acquired Asset Value",                19, "money_thousands_1d"),
]

# SOI — rows 13..33, transaction label in COLUMN D (1-indexed col 4).
SOI_COLS = {
    "status":     3,   # C
    "txn_label":  4,   # D ("Transaction 1", etc.)
    "n_acquired": 8,   # H
    "n_current":  9,   # I
    "invested":  11,   # K
    "realized":  12,   # L
    "unrealized":13,   # M
    "total":     14,   # N
    "irr":       15,   # O
    "moic":      16,   # P
}

# Fleet Metrics: header row contains 'Wtd Avg Age', then per-txn rows
# with txn label in col L, WAA in col N, WALT in col O.
FLEET_HEADER_PATTERNS = ("wtd avg age", "weighted average age")
FLEET_COLS = {"L": 12, "M": 13, "N": 14, "O": 15}


# ============================================================================
# DATA CLASSES
# ============================================================================

@dataclass
class TxnData:
    txn_num: int
    status: str = ""
    n_current: Optional[int] = None
    n_acquired: Optional[int] = None
    invested: Optional[float] = None
    realized: Optional[float] = None
    unrealized: Optional[float] = None
    total_value: Optional[float] = None
    irr: Optional[float | str] = None      # decimal, or "–"
    moic: Optional[float] = None
    waa: Optional[float | str] = None      # may be "N/A"
    walt: Optional[float | str] = None


@dataclass
class MSData:
    page4: dict = field(default_factory=dict)
    txns:  dict[int, TxnData] = field(default_factory=dict)


@dataclass
class Replacement:
    location: str
    detail: str
    applied: bool = True


@dataclass
class ILResult:
    output_docx: Path
    replacements: list[Replacement] = field(default_factory=list)
    n_applied: int = 0


# ============================================================================
# FORMATTERS
# ============================================================================

def fmt_money_M_1d(v) -> str:
    if v is None or v == "": return ""
    try: f = float(v)
    except (TypeError, ValueError): return str(v)
    if f < 0: return f"$({abs(f):,.1f}) million"
    return f"${f:,.1f} million"


def fmt_money_thousands_1d(v) -> str:
    if v is None or v == "": return ""
    try: return f"${float(v):,.1f}"
    except (TypeError, ValueError): return str(v)


def fmt_pct_0d(v) -> str:
    if v is None or v == "": return ""
    try: f = float(v)
    except (TypeError, ValueError): return str(v)
    if abs(f) <= 1.0: return f"{f * 100:.0f}%"
    return f"{f:.0f}%"


def fmt_pct_1d(v) -> str:
    """0.075 → '7.5%'  ;  '–' → '–'  ;  None → ''"""
    if v is None or v == "": return ""
    if isinstance(v, str):
        s = v.strip()
        if s in ("–", "-", "—"): return "–"
        try: f = float(s)
        except ValueError: return s
    else:
        f = float(v)
    if abs(f) <= 1.0: return f"{f * 100:.1f}%"
    return f"{f:.1f}%"


def fmt_moic(v) -> str:
    if v is None or v == "": return ""
    try: return f"{float(v):.1f}x"
    except (TypeError, ValueError): return str(v)


def fmt_int(v) -> str:
    if v is None or v == "": return ""
    try: return f"{int(round(float(v)))}"
    except (TypeError, ValueError): return str(v)


def fmt_dec_1(v) -> str:
    if v is None or v == "": return ""
    if isinstance(v, str):
        s = v.strip()
        if s.upper() in ("N/A", "NA", "-", "–", "—"): return "N/A"
        try: return f"{float(s):.1f}"
        except ValueError: return s
    try: return f"{float(v):.1f}"
    except (TypeError, ValueError): return "N/A"


FORMATTERS = {
    "money_M_1d":         fmt_money_M_1d,
    "money_thousands_1d": fmt_money_thousands_1d,
    "pct_0d":             fmt_pct_0d,
    "pct_1d":             fmt_pct_1d,
    "moic_1d":            fmt_moic,
    "int":                fmt_int,
    "dec_1":              fmt_dec_1,
}


# ============================================================================
# MARKETING SUPPORT EXTRACTION
# ============================================================================

def _find_tab(wb, *patterns) -> Optional[str]:
    """Find first tab whose name (case-insensitive) contains any pattern.
    Prefers exact-match tabs over those with date suffixes."""
    candidates = [s for s in wb.sheetnames
                  if any(p.lower() in s.lower() for p in patterns)]
    if not candidates:
        return None
    # Prefer the shortest name (e.g. "Fleet Metrics" over "Fleet Metrics_12.31.23")
    return min(candidates, key=len)


def extract_ms(xlsx_path: Path,
               on_progress: Optional[Callable[[str, str], None]] = None
               ) -> MSData:
    def emit(s, m):
        if on_progress: on_progress(s, m)

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    data = MSData()

    # --- Fund Summary ---
    fs_name = _find_tab(wb, "fund summary")
    if fs_name is None:
        raise RuntimeError(f"No 'Fund Summary' tab. Tabs: {wb.sheetnames}")
    fs = wb[fs_name]
    emit("ms.fs", f"Reading {fs_name}")
    for key, _, row, _ in FUND_SUMMARY_FIELDS:
        data.page4[key] = fs.cell(row=row, column=3).value

    # --- SOI ---
    soi_name = _find_tab(wb, "soi")
    if soi_name is None:
        raise RuntimeError(f"No 'SOI' tab. Tabs: {wb.sheetnames}")
    soi = wb[soi_name]
    emit("ms.soi", f"Reading {soi_name}")
    for r in range(13, 35):
        label = soi.cell(row=r, column=SOI_COLS["txn_label"]).value
        if not label:
            continue
        m = re.search(r"Transaction\s*(\d+)", str(label))
        if not m:
            continue
        n = int(m.group(1))
        if n not in ALL_TXNS:
            continue
        t = data.txns.setdefault(n, TxnData(txn_num=n))
        t.status      = str(soi.cell(row=r, column=SOI_COLS["status"]).value or "").strip()
        t.n_acquired  = soi.cell(row=r, column=SOI_COLS["n_acquired"]).value
        t.n_current   = soi.cell(row=r, column=SOI_COLS["n_current"]).value
        t.invested    = soi.cell(row=r, column=SOI_COLS["invested"]).value
        t.realized    = soi.cell(row=r, column=SOI_COLS["realized"]).value
        t.unrealized  = soi.cell(row=r, column=SOI_COLS["unrealized"]).value
        t.total_value = soi.cell(row=r, column=SOI_COLS["total"]).value
        t.irr         = soi.cell(row=r, column=SOI_COLS["irr"]).value
        t.moic        = soi.cell(row=r, column=SOI_COLS["moic"]).value

    # --- Fleet Metrics (auto-detect rows by header) ---
    fm_name = _find_tab(wb, "fleet metrics")
    if fm_name:
        fm = wb[fm_name]
        emit("ms.fm", f"Reading {fm_name}")
        # Find the header row containing 'Wtd Avg Age' or similar
        header_row = None
        for r in range(100, 200):
            for c in range(11, 17):
                v = fm.cell(row=r, column=c).value
                if v and any(p in str(v).lower() for p in FLEET_HEADER_PATTERNS):
                    header_row = r
                    break
            if header_row:
                break
        if header_row:
            for r in range(header_row + 1, header_row + 30):
                label = fm.cell(row=r, column=FLEET_COLS["L"]).value
                if not label:
                    continue
                m = re.search(r"Transaction\s*(\d+)", str(label))
                if not m:
                    continue
                n = int(m.group(1))
                if n not in ALL_TXNS:
                    continue
                t = data.txns.setdefault(n, TxnData(txn_num=n))
                t.waa  = fm.cell(row=r, column=FLEET_COLS["N"]).value
                t.walt = fm.cell(row=r, column=FLEET_COLS["O"]).value
        else:
            emit("ms.fm.warn", "Could not locate Fleet Metrics header row")

    emit("ms.done", f"page4: {len(data.page4)} fields, txns: {len(data.txns)}")
    wb.close()
    return data


# ============================================================================
# DOCX MANIPULATION
# ============================================================================

def _set_cell_text(cell, new_text: str, tracked: bool = False,
                   author: str = TRACKED_AUTHOR):
    """Replace ALL cell content with `new_text`.

    `tracked=False` (default): direct overwrite, preserving cell+first-run
    formatting (XML wipe approach).

    `tracked=True`: emit a Word tracked-change pattern instead — wrap each
    existing run in <w:del>, then append a <w:ins> with the new text.
    Reviewer sees both the old (struck through) and new (underlined) when
    'Show Markup' is on; gets just the new value after Accept All Changes."""
    from copy import deepcopy
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    if tracked:
        # Tracked path: convert all existing runs to deletions, append insertion.
        if not cell.paragraphs:
            cell.add_paragraph()
        p0 = cell.paragraphs[0]
        # Save first run's rPr so the new inserted text matches formatting
        rPr_template = None
        if p0.runs:
            rPr_src = p0.runs[0]._r.find(qn("w:rPr"))
            if rPr_src is not None:
                rPr_template = deepcopy(rPr_src)
        # Wrap every <w:r> child of p0 in <w:del>
        # (Iterate over a static list because we're mutating the tree.)
        runs_to_del = list(p0._p.findall(qn("w:r")))
        for r in runs_to_del:
            _wrap_run_in_del(r, author=author)
        # Wrap any <w:r> children of OTHER paragraphs in this cell too,
        # then leave the paragraphs in place (Word requires every cell to
        # have at least one paragraph).
        for p in cell.paragraphs[1:]:
            for r in list(p._p.findall(qn("w:r"))):
                _wrap_run_in_del(r, author=author)
        # Append the insertion to p0
        ins = _make_ins_element(new_text, rPr_template=rPr_template, author=author)
        p0._p.append(ins)
        return

    # ----- Non-tracked path (existing behavior, unchanged) -----
    saved_pPr = None
    saved_rPr = None
    if cell.paragraphs:
        p0 = cell.paragraphs[0]
        pPr = p0._p.find(qn("w:pPr"))
        if pPr is not None:
            saved_pPr = deepcopy(pPr)
        if p0.runs:
            rPr = p0.runs[0]._r.find(qn("w:rPr"))
            if rPr is not None:
                saved_rPr = deepcopy(rPr)

    tc = cell._tc
    for p in tc.findall(qn("w:p")):
        tc.remove(p)

    new_p = OxmlElement("w:p")
    if saved_pPr is not None:
        new_p.append(saved_pPr)
    new_r = OxmlElement("w:r")
    if saved_rPr is not None:
        new_r.append(saved_rPr)
    new_t = OxmlElement("w:t")
    new_t.text = new_text
    new_t.set(qn("xml:space"), "preserve")
    new_r.append(new_t)
    new_p.append(new_r)
    tc.append(new_p)


def _replace_in_para(para, old: str, new: str, tracked: bool = False,
                     author: str = TRACKED_AUTHOR) -> bool:
    """Replace `old` with `new` in a paragraph.

    `tracked=False` (default): in-place text replacement, including across
    runs and into nested elements (hyperlinks, footnote refs).

    `tracked=True`: emit a tracked replacement — wrap the run(s) holding
    `old` in <w:del>, insert a new <w:ins> with `new` immediately after.
    For values living entirely inside one run we do a clean surgical
    replacement; for values spanning multiple runs we wrap all involved
    runs in <w:del> and emit one <w:ins>."""
    if old not in para.text:
        return False

    from copy import deepcopy
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    # ----- Tracked-changes path -----
    if tracked:
        # 1. Single-run case: split the run into [pre]<w:del>[old]</w:del><w:ins>[new]</w:ins>[post]
        for run in para.runs:
            if old in run.text:
                rPr_src = run._r.find(qn("w:rPr"))
                rPr_template = deepcopy(rPr_src) if rPr_src is not None else None

                pre, _, post = run.text.partition(old)
                # Mutate the original run's text to "pre"
                # (we'll add a new run for "post" after the ins)
                t_el = run._r.find(qn("w:t"))
                if t_el is not None:
                    t_el.text = pre
                    t_el.set(qn("xml:space"), "preserve")

                # Build a "deleted" run that contains the old text
                del_run = OxmlElement("w:r")
                if rPr_template is not None:
                    del_run.append(deepcopy(rPr_template))
                del_t = OxmlElement("w:delText")
                del_t.text = old
                del_t.set(qn("xml:space"), "preserve")
                del_run.append(del_t)
                del_el = OxmlElement("w:del")
                del_el.set(qn("w:id"), _next_rev_id())
                del_el.set(qn("w:author"), author)
                del_el.set(qn("w:date"), _now_iso())
                del_el.append(del_run)

                # Build the ins
                ins_el = _make_ins_element(new, rPr_template=rPr_template, author=author)

                # Build a "post" run if needed
                post_run = None
                if post:
                    post_run = OxmlElement("w:r")
                    if rPr_template is not None:
                        post_run.append(deepcopy(rPr_template))
                    post_t = OxmlElement("w:t")
                    post_t.text = post
                    post_t.set(qn("xml:space"), "preserve")
                    post_run.append(post_t)

                # Insert del, ins, (optional post) right after the original run
                parent = run._r.getparent()
                idx = list(parent).index(run._r)
                parent.insert(idx + 1, del_el)
                parent.insert(idx + 2, ins_el)
                if post_run is not None:
                    parent.insert(idx + 3, post_run)
                return True

        # 2. Multi-run case: walk t_elements, find which runs together hold `old`,
        #    wrap those runs in <w:del>, append <w:ins> with `new` after them.
        t_elements = para._p.findall(f'.//{qn("w:t")}')
        if not t_elements:
            return False
        # Build (start_index, length, t_element) so we can find which t_elements
        # span `old`.
        offsets = []
        cursor = 0
        for t in t_elements:
            txt = t.text or ""
            offsets.append((cursor, cursor + len(txt), t))
            cursor += len(txt)
        full_text = "".join((t.text or "") for t in t_elements)
        match_start = full_text.find(old)
        if match_start < 0:
            return False
        match_end = match_start + len(old)
        # Identify the run elements (parent <w:r>) covering [match_start, match_end)
        runs_to_del = []
        rPr_template = None
        for s, e, t in offsets:
            if e <= match_start or s >= match_end:
                continue
            r = t.getparent()
            if r is None or r.tag != qn("w:r"):
                continue
            if r not in runs_to_del:
                runs_to_del.append(r)
            if rPr_template is None:
                rPr_src = r.find(qn("w:rPr"))
                if rPr_src is not None:
                    rPr_template = deepcopy(rPr_src)
        if not runs_to_del:
            return False
        # Find the common parent and the position right after the last run
        last_run = runs_to_del[-1]
        parent = last_run.getparent()
        last_idx = list(parent).index(last_run)
        # Wrap each run in <w:del> (the wrap helper rewrites <w:t> → <w:delText>)
        for r in runs_to_del:
            _wrap_run_in_del(r, author=author)
        # Insert <w:ins> right after the wrapped last run
        # (positions shift after wrapping; recompute)
        # The last wrapped del element should be the (last_idx)th child now,
        # because each wrap replaces one child with one new <w:del>.
        # Find it again to be safe.
        ins_el = _make_ins_element(new, rPr_template=rPr_template, author=author)
        # Locate the new <w:del> that wraps last_run
        for i, child in enumerate(parent):
            if child.tag == qn("w:del") and last_run in list(child):
                parent.insert(i + 1, ins_el)
                return True
        # Fallback: just append at end
        parent.append(ins_el)
        return True

    # ----- Non-tracked path (existing behavior) -----
    for run in para.runs:
        if old in run.text:
            run.text = run.text.replace(old, new)
            return True
    t_elements = para._p.findall(f'.//{qn("w:t")}')
    if not t_elements:
        return False
    full_text = "".join((t.text or "") for t in t_elements)
    if old not in full_text:
        return False
    new_full = full_text.replace(old, new)
    t_elements[0].text = new_full
    t_elements[0].set(qn("xml:space"), "preserve")
    for t in t_elements[1:]:
        t.text = ""
    return True


def _value_cell_after_label(cells, label: str, search_range):
    """Find a cell containing `label` within search_range, return the next
    cell whose text differs (handles merged-cell duplication)."""
    label_idx = None
    for i in search_range:
        if i >= len(cells):
            continue
        if cells[i].text.strip() == label:
            label_idx = i
            break
    if label_idx is None:
        return None
    for j in range(label_idx + 1, len(cells)):
        if cells[j].text.strip() != label:
            return cells[j]
    return None


# ============================================================================
# UPDATE FUNCTIONS
# ============================================================================

def _update_page4(doc, data: MSData, tracked: bool = False) -> list[Replacement]:
    """Update Table 0: Page 4 Key Statistics."""
    reps = []
    if not doc.tables: return reps
    t0 = doc.tables[0]

    label_lookup = {f[1]: (f[0], f[3]) for f in FUND_SUMMARY_FIELDS}
    for row in t0.rows:
        cells = list(row.cells)
        if not cells: continue
        label_text = ""
        for c in cells:
            t = c.text.strip()
            if t:
                label_text = t
                break
        if not label_text: continue

        matched = None
        for label, (key, fmt) in label_lookup.items():
            if label in label_text:
                matched = (label, key, fmt)
                break
        if not matched: continue
        label, key, fmt = matched

        raw = data.page4.get(key)
        if raw is None: continue
        new_text = FORMATTERS[fmt](raw)
        if not new_text: continue

        old_text = cells[-1].text.strip()
        _set_cell_text(cells[-1], new_text, tracked=tracked)
        reps.append(Replacement(
            location=f"Page 4 · {label}",
            detail=f"{old_text or '(empty)'} → {new_text}",
        ))
    return reps


def _update_txn_table(tbl, txn_num: int, td: TxnData,
                      tracked: bool = False) -> list[Replacement]:
    """Update one Transaction Overview table. Returns the replacements applied."""
    reps = []
    is_realized = txn_num in REALIZED_TXNS
    aircraft_combo = f"{fmt_int(td.n_current)} / {fmt_int(td.n_acquired)}"

    fields = {
        "Weighted Average Age (yrs)":          ("L", fmt_dec_1(td.waa) or "N/A"),
        "Weighted Average Remaining Lease Term (yrs)":
                                                ("L", fmt_dec_1(td.walt) or "N/A"),
        "No. of Current Aircraft / No. of Aircraft Acquired":
                                                ("L", aircraft_combo),
        "Total Invested Capital":               ("R", fmt_money_M_1d(td.invested)),
        "Realized Value":                       ("R", fmt_money_M_1d(td.realized)),
        "Unrealized Value":                     ("R", fmt_money_M_1d(td.unrealized)),
        "Total Value":                          ("R", fmt_money_M_1d(td.total_value)),
    }

    for row in tbl.rows[1:]:
        cells = list(row.cells)
        if len(cells) < 3:
            continue
        half = len(cells) // 2
        left_range = range(0, half + 1)
        right_range = range(half, len(cells))

        for label, (side, new_text) in fields.items():
            if not new_text:
                continue
            if is_realized and label in (
                "Weighted Average Age (yrs)",
                "Weighted Average Remaining Lease Term (yrs)",
            ) and not td.waa and not td.walt:
                continue

            cell = _value_cell_after_label(
                cells, label, left_range if side == "L" else right_range
            )
            if cell is None:
                continue
            old_text = cell.text.strip()
            if old_text == new_text:
                continue
            _set_cell_text(cell, new_text, tracked=tracked)
            reps.append(Replacement(
                location=f"Txn {txn_num} · {label}",
                detail=f"{old_text or '(empty)'} → {new_text}",
            ))
    return reps


def _update_all_txn_tables(doc, data: MSData,
                           tracked: bool = False) -> list[Replacement]:
    reps = []
    for tbl in doc.tables[1:]:
        if not tbl.rows: continue
        first_row_text = " ".join(c.text for c in tbl.rows[0].cells)
        m = re.search(r"Transaction\s*(\d+)\s*:", first_row_text)
        if not m: continue
        n = int(m.group(1))
        if n not in data.txns: continue
        reps.extend(_update_txn_table(tbl, n, data.txns[n], tracked=tracked))
    return reps


# Narrative IRR/MOIC sentence — handles the variations the SKILL.md flagged.
NARRATIVE_RE = re.compile(
    r"(transaction[-‑]level\s+gross\s+IRR\s+and\s+gross\s+MOIC\s+of\s+)"
    r"([\d.]+\s*%|–|-|—|\s*%)"     # IRR ("7.5%", "–", or empty "%")
    r"(\s+and\s+)"
    r"([\d.]*\s*x)"                # MOIC ("1.4x" or "1.4 x", possibly "1.x")
    r"(\s*[,.]?\s*(?:respectively)?\.?)",
    re.IGNORECASE,
)


def _update_narrative(doc, data: MSData,
                      tracked: bool = False) -> list[Replacement]:
    """Update IRR/MOIC sentences in Recent Developments paragraphs."""
    reps = []
    paras = list(doc.paragraphs)
    txn_at = {}
    for i, p in enumerate(paras):
        m = re.search(r"Transaction\s*(\d+)\s*:", p.text)
        if m:
            txn_at[i] = int(m.group(1))
    starts = sorted(txn_at.keys())
    for j, start in enumerate(starts):
        n = txn_at[start]
        end = starts[j + 1] if j + 1 < len(starts) else len(paras)
        if n not in data.txns: continue
        td = data.txns[n]
        new_irr = fmt_pct_1d(td.irr)
        new_moic = fmt_moic(td.moic)
        if not new_moic: continue
        for k in range(start, end):
            p = paras[k]
            if "transaction-level" not in p.text.lower():
                continue
            m = NARRATIVE_RE.search(p.text)
            if not m: continue
            full_old = m.group(0)
            irr_str = new_irr if new_irr else m.group(2).strip()
            full_new = f"{m.group(1)}{irr_str}{m.group(3)}{new_moic}{m.group(5)}"
            if _replace_in_para(p, full_old, full_new, tracked=tracked):
                reps.append(Replacement(
                    location=f"Txn {n} · narrative",
                    detail=f"IRR/MOIC → {irr_str} / {new_moic}",
                ))
    return reps


def _update_dates(doc, prior_label: str, current_label: str,
                  tracked: bool = False) -> list[Replacement]:
    """Replace `prior_label` (e.g. 'December 31, 2025') with `current_label`."""
    reps = []
    if not prior_label: return reps
    n_paras = n_cells = 0
    for p in doc.paragraphs:
        if _replace_in_para(p, prior_label, current_label, tracked=tracked):
            n_paras += 1
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if _replace_in_para(p, prior_label, current_label, tracked=tracked):
                        n_cells += 1
    if n_paras + n_cells:
        reps.append(Replacement(
            location="Document-wide",
            detail=f"'{prior_label}' → '{current_label}' "
                   f"({n_paras} paras, {n_cells} cells)",
        ))
    return reps


def _update_portfolio_sentence(doc, data: MSData,
                               tracked: bool = False) -> list[Replacement]:
    """Update '$X,XXX.X million ... NN unrealized transactions' surgically."""
    reps = []
    aav = fmt_money_thousands_1d(data.page4.get("acquired_asset_value"))
    n_unr = fmt_int(data.page4.get("n_unrealized"))
    if not aav:
        return reps

    val_re   = re.compile(r"\$\s?[\d,]+\.?\d*(?=\s+million of acquired assets)")
    count_re = re.compile(r"(?<=valued across the\s)\d+")

    for p in doc.paragraphs:
        if "Fund has a portfolio of" not in p.text:
            continue
        m_val = val_re.search(p.text)
        if m_val:
            old_val = m_val.group(0)
            if old_val != aav:
                if _replace_in_para(p, old_val, aav, tracked=tracked):
                    reps.append(Replacement(
                        location="Portfolio sentence",
                        detail=f"value: {old_val} → {aav}",
                    ))
        if n_unr:
            m_cnt = count_re.search(p.text)
            if m_cnt:
                old_count = m_cnt.group(0)
                if old_count != n_unr:
                    if _replace_in_para(p, f"the {old_count} unrealized",
                                        f"the {n_unr} unrealized", tracked=tracked):
                        reps.append(Replacement(
                            location="Portfolio sentence",
                            detail=f"count: {old_count} → {n_unr}",
                        ))
        break
    return reps


def _accept_tracked_changes(doc):
    """Accept all tracked changes (insertions kept, deletions removed)."""
    body = doc.element.body
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    for ins in body.findall(".//w:ins", ns):
        parent = ins.getparent()
        idx = list(parent).index(ins)
        for child in list(ins):
            ins.remove(child)
            parent.insert(idx, child)
            idx += 1
        parent.remove(ins)
    for d in body.findall(".//w:del", ns):
        d.getparent().remove(d)
    for tag in ("rPrChange", "pPrChange", "sectPrChange",
                "tblPrChange", "tcPrChange", "trPrChange"):
        for el in body.findall(f".//w:{tag}", ns):
            el.getparent().remove(el)


# ============================================================================
# MAIN
# ============================================================================

QUARTER_END_LABELS = {
    "1Q25": ("March 31, 2025",     "December 31, 2024"),
    "2Q25": ("June 30, 2025",      "March 31, 2025"),
    "3Q25": ("September 30, 2025", "June 30, 2025"),
    "4Q25": ("December 31, 2025",  "September 30, 2025"),
    "1Q26": ("March 31, 2026",     "December 31, 2025"),
    "2Q26": ("June 30, 2026",      "March 31, 2026"),
    "3Q26": ("September 30, 2026", "June 30, 2026"),
    "4Q26": ("December 31, 2026",  "September 30, 2026"),
}


def run(
    docx_path: str | Path,
    xlsx_path: str | Path,
    output_dir: str | Path,
    quarter_label: str = "1Q26",
    on_progress: Optional[Callable[[str, str], None]] = None,
    accept_tracked_changes: bool = False,
    tracked_changes: bool = True,
    normalize_input: bool = True,
) -> ILResult:
    """Roll forward a prior-quarter Investor Letter using a Marketing
    Support workbook for the new quarter.

    `tracked_changes` (default True): every code-edit is written as a
    Word tracked change (<w:ins> / <w:del> with author='Claude'), so
    Controllers can review/accept/reject each value before the letter
    goes to LPs. Matches Apollo's audit-trail expectation.

    `accept_tracked_changes` (default False): if True, accepts the
    NEW tracked changes the code just made before saving. Set False
    when you want reviewers to see the diff.

    `normalize_input` (default True): before applying any edits, accept
    all PRE-EXISTING tracked changes in the prior letter. This wipes
    stale ins/del residue from previous workflows so the output only
    shows the changes THIS code run made. Critical for clean review."""
    def emit(s, m):
        if on_progress: on_progress(s, m)

    docx_path = Path(docx_path)
    xlsx_path = Path(xlsx_path)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    if quarter_label not in QUARTER_END_LABELS:
        raise ValueError(
            f"Unknown quarter '{quarter_label}'. Use 1Q25..4Q26."
        )
    current_label, prior_label = QUARTER_END_LABELS[quarter_label]

    qe_underscore = current_label.replace(", ", "_").replace(" ", "_")
    output_path = output_dir / f"{qe_underscore}_Navigator_IL_updated.docx"

    emit("extract", f"Reading Marketing Support: {xlsx_path.name}")
    data = extract_ms(xlsx_path, on_progress=on_progress)

    from docx import Document
    emit("open", f"Opening prior letter: {docx_path.name}")
    shutil.copy(docx_path, output_path)
    doc = Document(str(output_path))

    # CRITICAL: clean up any pre-existing tracked changes from prior workflows
    # before applying our own. Otherwise stale ins/del residue mixes with
    # ours and Accept All produces garbage like '734.8 $734.8 million'.
    if normalize_input:
        from docx.oxml.ns import qn
        ins_before = len(doc.element.body.findall(f'.//{qn("w:ins")}'))
        del_before = len(doc.element.body.findall(f'.//{qn("w:del")}'))
        if ins_before or del_before:
            emit("normalize", f"Accepting {ins_before} prior <w:ins> + "
                              f"{del_before} prior <w:del> from input shell")
            _accept_tracked_changes(doc)

    all_reps = []

    mode = "tracked" if tracked_changes else "direct"
    emit("page4", f"Updating Page 4 Key Statistics ({mode})")
    all_reps.extend(_update_page4(doc, data, tracked=tracked_changes))

    emit("portfolio", f"Updating portfolio sentence ({mode})")
    all_reps.extend(_update_portfolio_sentence(doc, data, tracked=tracked_changes))

    emit("txns", f"Updating 21 Transaction Overview tables ({mode})")
    all_reps.extend(_update_all_txn_tables(doc, data, tracked=tracked_changes))

    emit("narrative", f"Updating IRR/MOIC narrative sentences ({mode})")
    all_reps.extend(_update_narrative(doc, data, tracked=tracked_changes))

    emit("dates", f"Updating dates ({prior_label} → {current_label}) ({mode})")
    all_reps.extend(_update_dates(doc, prior_label, current_label,
                                  tracked=tracked_changes))

    if accept_tracked_changes:
        emit("changes", "Accepting all tracked changes")
        _accept_tracked_changes(doc)

    doc.save(str(output_path))
    emit("done", f"Saved: {output_path.name} ({len(all_reps)} updates)")

    return ILResult(
        output_docx=output_path,
        replacements=all_reps,
        n_applied=sum(1 for r in all_reps if r.applied),
    )
