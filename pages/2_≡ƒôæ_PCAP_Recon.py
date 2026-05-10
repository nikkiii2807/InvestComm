"""Module 2 — PCAP Tie-Out.

Wraps the `pcap-recon` skill via lib/pcap_runner.py. Uploads three files
(PCAP PDF + Workpaper + NAV pack), runs build_recon.py end-to-end,
displays the produced workbook + download.
"""
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from lib import pcap_runner
from lib.apollo_theme import (
    APOLLO_GREEN_DK, APOLLO_GREEN_LT, CORAL, CORAL_LIGHT,
    apply_apollo_theme, page_header, status_pill, topbar,
)

st.set_page_config(page_title="PCAP Tie-Out - InvestComm by Apollo", page_icon="📑",
                   layout="wide")
apply_apollo_theme()
topbar()
page_header(
    title="PCAP Tie-Out",
    subtitle="Citco PCAP PDFs → extracted Excel · auto-tied to Workpaper + NAV pack · InvestComm by Apollo recon master output. Powered by pcap-recon skill.",
    backend_tag=True,
)

# Skill availability check
if not pcap_runner.is_available():
    st.error(
        "⚠️ pcap-recon skill scripts not found locally. Expected at "
        "`./skills_local/pcap-recon/scripts/build_recon.py`. See README → "
        "Connecting skills."
    )

# ---------- Inputs ----------
st.markdown("**Inputs**")
ic1, ic2, ic3 = st.columns(3, gap="medium")

with ic1, st.container(border=True):
    st.markdown("**📄 PCAP Notices**")
    st.caption("Citco PDF · single binder or per-LP")
    pdf_file = st.file_uploader("PDF", type=["pdf"], key="pcap_pdf",
                                label_visibility="collapsed")

with ic2, st.container(border=True):
    st.markdown("**📊 Quarterly Workpaper**")
    st.caption("Shadow calc spreadsheet")
    wp_file = st.file_uploader("Workpaper", type=["xlsx", "xlsm"], key="pcap_wp",
                               label_visibility="collapsed")

with ic3, st.container(border=True):
    st.markdown("**📦 NAV Package**")
    st.caption("Investran allocation export")
    nav_file = st.file_uploader("NAV pack", type=["xlsx"], key="pcap_nav",
                                label_visibility="collapsed")

# ---------- Run controls ----------
ctrl1, ctrl2, ctrl3 = st.columns([2, 2, 6])
with ctrl1:
    fund = st.selectbox(
        "Fund",
        ["Apollo Navigator Aviation Fund I",
         "Apollo Navigator Aviation Fund I (Offshore)"],
        key="pcap_fund",
    )
with ctrl2:
    quarter = st.selectbox("Quarter", ["1Q26", "2Q26", "4Q25", "3Q25"], key="pcap_q")
with ctrl3:
    st.markdown("&nbsp;")
    run_clicked = st.button(
        "▶ Run reconciliation",
        type="primary",
        disabled=not (pdf_file and wp_file and nav_file),
        use_container_width=True,
    )

st.markdown("---")


# ---------- Run pipeline ----------
def _save_to_temp(uploaded) -> Path:
    suffix = Path(uploaded.name).suffix
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded.getvalue())
    tmp.close()
    return Path(tmp.name)


if run_clicked:
    out_dir = Path(tempfile.mkdtemp(prefix="apollo_pcap_"))
    pdf_path = _save_to_temp(pdf_file)
    wp_path = _save_to_temp(wp_file)
    nav_path = _save_to_temp(nav_file)

    log_box = st.empty()
    log_lines = []

    def on_progress(step, msg):
        log_lines.append(f"**`{step}`** &nbsp;·&nbsp; {msg}")
        # Keep last 30 lines visible to avoid huge UI
        log_box.markdown("  \n".join(log_lines[-30:]))

    with st.spinner("Running PCAP recon (this can take 30-90 seconds for a full binder)…"):
        try:
            result = pcap_runner.run(
                pdf_path=pdf_path,
                workpaper_path=wp_path,
                nav_pack_path=nav_path,
                output_dir=out_dir,
                quarter_label=quarter,
                on_progress=on_progress,
            )
            st.session_state.pcap_result = result
            st.session_state.pcap_out_dir = out_dir
            st.success("Recon complete.")
        except Exception as e:
            st.error(f"Pipeline failed: {e}")
            with st.expander("Show full log"):
                st.code("\n".join(log_lines))
            st.stop()


# ---------- Display result ----------
result = st.session_state.get("pcap_result")
if not result:
    st.info("Upload all three inputs above and click **Run reconciliation**.")
    st.stop()

# Summary KPIs
st.markdown("### Summary")
kpi1, kpi2, kpi3, kpi4 = st.columns(4)
kpi1.metric("LPs extracted", result["n_lps"])
kpi2.metric("Sheets in master file", len(result["sheets"]))
kpi3.metric("Quarter", quarter)
kpi4.metric("Fund", "I-OS" if "Offshore" in fund else "I", help=fund)

# Sheet list
st.markdown("### Recon master — produced sheets")
st.caption(f"Output: `{Path(result['output_path']).name}`")
for sn in result["sheets"]:
    badge = ""
    if sn.startswith("Citco Extract"):
        badge = " " + status_pill("extracted", "green")
    elif "Tie-out" in sn:
        badge = " " + status_pill("formula-driven", "blue")
    elif sn in ("Partners Allocation", "Investran Allocation - QTD",
                "Investran Allocation - YTD"):
        badge = " " + status_pill("nav pack copy", "green")
    elif "Alteryx" in sn or "PCAPs" in sn or "Allocation" in sn:
        badge = " " + status_pill("workpaper copy", "green")
    st.markdown(f"- **{sn}**{badge}", unsafe_allow_html=True)

# Note about formula recalc
st.info(
    "ℹ️ The tie-out tab contains XLOOKUP/INDEX-MATCH formulas (cols AP-CI). "
    "These will resolve automatically when you open the file in Excel. "
    "**Do not** run LibreOffice recalc — it breaks XLOOKUP."
)

# ---------- Downloads ----------
st.markdown("### Downloads")
dc1, dc2 = st.columns(2)

master_path = Path(result["output_path"])
if master_path.exists():
    with open(master_path, "rb") as f:
        dc1.download_button(
            "⤓ Recon master workbook (8 tabs)",
            data=f.read(),
            file_name=master_path.name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

if result.get("extract_path"):
    extract_path = Path(result["extract_path"])
    if extract_path.exists():
        with open(extract_path, "rb") as f:
            dc2.download_button(
                "⤓ Standalone Citco Extract",
                data=f.read(),
                file_name=extract_path.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

# ---------- Full log ----------
with st.expander("Full orchestrator log"):
    st.code("\n".join(result.get("log_lines", [])))
