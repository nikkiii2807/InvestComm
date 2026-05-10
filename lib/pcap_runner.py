"""PCAP runner — adapter around the pcap-recon skill scripts.

The skill at ./skills_local/pcap-recon/scripts/ provides build_recon.py,
a complete CLI orchestrator. This runner subprocesses it and streams
stdout into a progress callback so the UI can show live progress.
"""
from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path
from typing import Callable, Optional

# ---- Skill location resolution ----
SKILL_CANDIDATES = [
    Path(__file__).resolve().parent.parent / "skills_local" / "pcap-recon" / "scripts",
    Path("/mnt/skills/user/pcap-recon/scripts"),
]


def _resolve_skill_dir() -> Optional[Path]:
    for c in SKILL_CANDIDATES:
        if c.exists():
            return c
    return None


def is_available() -> bool:
    """Return True if the build_recon.py orchestrator is reachable."""
    sd = _resolve_skill_dir()
    return sd is not None and (sd / "build_recon.py").exists()


# ---- Quarter label conversion ----

def quarter_label_to_qe_date(label: str) -> str:
    """Convert '1Q26' → '03.31.2026', '4Q25' → '12.31.2025', etc.

    build_recon.py expects MM.DD.YYYY format for --qe-date.
    """
    label = label.strip().upper()
    digits = "".join(ch for ch in label if ch.isdigit())
    if len(digits) == 3:           # e.g. '126' → quarter=1, year=26
        q, yy = int(digits[0]), digits[1:]
    elif len(digits) == 5:         # e.g. '12026' → quarter=1, year=2026
        q, yy = int(digits[0]), digits[1:]
    else:
        raise ValueError(f"Cannot parse quarter label: {label}")
    yyyy = "20" + yy if len(yy) == 2 else yy
    qe_map = {1: "03.31", 2: "06.30", 3: "09.30", 4: "12.31"}
    if q not in qe_map:
        raise ValueError(f"Quarter must be 1-4, got {q}")
    return f"{qe_map[q]}.{yyyy}"


# ---- Main entry ----

def run(
    pdf_path: str | Path,
    workpaper_path: str | Path,
    nav_pack_path: str | Path,
    output_dir: str | Path,
    quarter_label: str = "1Q26",
    on_progress: Optional[Callable[[str, str], None]] = None,
) -> dict:
    """Run the full PCAP recon pipeline by subprocessing build_recon.py.

    Streams stdout line-by-line into the progress callback as the
    orchestrator runs through its [1/4]..[4/4] steps.

    Returns
    -------
    dict with keys:
        output_path : str  — path to the recon master xlsx
        extract_path: str  — path to the standalone Citco Extract xlsx
        sheets      : list — sheet names in the master file
        n_lps       : int  — number of LP records extracted
        log_lines   : list — full stdout from the orchestrator
    """
    def emit(step, msg):
        if on_progress:
            on_progress(step, msg)

    skill_dir = _resolve_skill_dir()
    if skill_dir is None or not (skill_dir / "build_recon.py").exists():
        raise RuntimeError(
            "pcap-recon scripts not found. Expected at "
            "./skills_local/pcap-recon/scripts/build_recon.py — "
            "see README - Connecting skills."
        )

    pdf_path = Path(pdf_path).resolve()
    workpaper_path = Path(workpaper_path).resolve()
    nav_pack_path = Path(nav_pack_path).resolve()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    qe_date = quarter_label_to_qe_date(quarter_label)
    emit("setup", f"Quarter end: {qe_date}")

    cmd = [
        sys.executable,
        str(skill_dir / "build_recon.py"),
        "--pdf", str(pdf_path),
        "--workpaper", str(workpaper_path),
        "--navpack", str(nav_pack_path),
        "--qe-date", qe_date,
        "--output-dir", str(output_dir),
    ]

    emit("launch", "Starting orchestrator")
    log_lines: list[str] = []

    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        bufsize=1,
        cwd=str(skill_dir),
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
    )

    current_step = "running"
    if proc.stdout is not None:
        for line in proc.stdout:
            line = line.rstrip()
            if not line:
                continue
            log_lines.append(line)

            if line.startswith("[1/4]"):
                current_step = "extract"
                emit("extract", "Extracting PDF")
            elif line.startswith("[2/4]"):
                current_step = "citco"
                emit("citco", "Building standalone Citco Extract")
            elif line.startswith("[3/4]"):
                current_step = "tieout"
                emit("tieout", "Building recon master file")
            elif line.startswith("[4/4]"):
                current_step = "navpack"
                emit("navpack", "Adding nav pack tabs")
            elif "->" in line or "\u2192" in line:
                emit(current_step, line.strip().lstrip("\u2192").lstrip("->").strip())
            elif line.startswith("ERROR"):
                emit("error", line)
            elif line.startswith("WARNING") or "WARNING" in line:
                emit("warning", line)

    rc = proc.wait()
    if rc != 0:
        raise RuntimeError(
            f"build_recon.py failed (exit {rc}). Last lines:\n"
            + "\n".join(log_lines[-12:])
        )

    # Find the produced files
    master_path = None
    extract_path = None
    qe_underscore = qe_date.replace(".", "_")
    for p in output_dir.glob(f"{qe_underscore}_PCAPs_tieout_*.xlsx"):
        master_path = p
        break
    for p in output_dir.glob("Citco_PCAP_Extract_*.xlsx"):
        extract_path = p
        break

    if master_path is None:
        raise RuntimeError(
            f"Orchestrator finished but no master file found in {output_dir}.\n"
            "Last lines:\n" + "\n".join(log_lines[-12:])
        )

    # Read summary info from the produced workbook
    sheets, n_lps = [], 0
    try:
        from openpyxl import load_workbook
        wb = load_workbook(master_path, read_only=True, data_only=True)
        sheets = list(wb.sheetnames)
        for sn in wb.sheetnames:
            if sn.startswith("Citco Extract"):
                ws = wb[sn]
                for row in ws.iter_rows(min_row=4, max_col=4, values_only=True):
                    if row and row[3]:
                        n_lps += 1
                break
        wb.close()
    except Exception as e:
        emit("warning", f"Could not read summary from output: {e}")

    emit("done", f"Master file: {master_path.name}")

    return {
        "output_path": str(master_path),
        "extract_path": str(extract_path) if extract_path else None,
        "sheets": sheets,
        "n_lps": n_lps,
        "log_lines": log_lines,
    }
