"""Module 3 — Investor Letter Roll-Forward.

Wraps lib/il_runner.py. Uploads the prior-quarter .docx + Marketing
Support .xlsx, runs the full roll-forward (Page 4, 21 transaction
tables, narrative IRR/MOIC, dates, tracked-changes), shows a grouped
diff preview, and offers the updated .docx for download.
"""
import tempfile
from collections import defaultdict
from pathlib import Path

import streamlit as st

from lib import il_runner
from lib.apollo_theme import (
    APOLLO_GREEN_DK, APOLLO_GREEN_LT, GREY,
    apply_apollo_theme, page_header, status_pill, topbar,
)

st.set_page_config(page_title="Investor Letter - InvestComm by Apollo", page_icon="📝",
                   layout="wide")
apply_apollo_theme()
topbar()
page_header(
    title="Investor Letter Roll-Forward",
    subtitle="Pull 100+ data points from Marketing Support workbook into prior-quarter letter. "
             "Updates Page 4, 21 Transaction Overviews, IRR/MOIC narratives, dates, and tracked changes.",
    backend_tag=True,
)

# ---------- Inputs ----------
st.markdown("**Inputs**")
ic1, ic2, ic3 = st.columns(3, gap="medium")

with ic1, st.container(border=True):
    st.markdown("**📝 Prior-quarter letter**")
    st.caption("Word document to update")
    docx_file = st.file_uploader("Letter (.docx)", type=["docx"], key="il_docx",
                                 label_visibility="collapsed")

with ic2, st.container(border=True):
    st.markdown("**📊 Marketing Support workbook**")
    st.caption("Fund Summary · SOI · Fleet Metrics tabs")
    xlsx_file = st.file_uploader("Workbook (.xlsx)", type=["xlsx"], key="il_xlsx",
                                 label_visibility="collapsed")

with ic3, st.container(border=True):
    st.markdown("**Quarter & options**")
    quarter = st.selectbox(
        "Quarter being produced",
        list(il_runner.QUARTER_END_LABELS.keys()),
        index=list(il_runner.QUARTER_END_LABELS.keys()).index("1Q26"),
        key="il_q",
    )
    tracked = st.checkbox(
        "Mark all code edits as tracked changes",
        value=True,
        key="il_tracked",
        help="Author='Claude'. Controllers can review/accept/reject each edit "
             "before the letter goes to LPs.",
    )
    normalize = st.checkbox(
        "Normalize prior letter (accept its existing tracked changes first)",
        value=True,
        key="il_normalize",
        help="Strongly recommended — strips stale ins/del residue from "
             "previous workflows so only THIS run's edits show as tracked.",
    )
    accept_changes = st.checkbox(
        "Accept all tracked changes after applying",
        value=False,
        key="il_accept",
        help="Leave OFF to send for Controllers' review. Turn ON to deliver "
             "a clean final letter directly.",
    )
    qe_curr, qe_prior = il_runner.QUARTER_END_LABELS[quarter]
    st.caption(f"Will write date **{qe_curr}** and replace **{qe_prior}** throughout.")

ctrl1, ctrl2 = st.columns([1, 5])
with ctrl1:
    run_clicked = st.button(
        "▶ Run roll-forward",
        type="primary",
        disabled=not (docx_file and xlsx_file),
        use_container_width=True,
    )

st.markdown("---")


# ---------- Pipeline ----------
def _save_temp(uploaded) -> Path:
    suffix = Path(uploaded.name).suffix
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded.getvalue())
    tmp.close()
    return Path(tmp.name)


if run_clicked:
    docx_path = _save_temp(docx_file)
    xlsx_path = _save_temp(xlsx_file)
    out_dir = Path(tempfile.mkdtemp(prefix="apollo_il_"))

    log_box = st.empty()
    log_lines = []

    def on_progress(step, msg):
        log_lines.append(f"**`{step}`** &nbsp;·&nbsp; {msg}")
        log_box.markdown("  \n".join(log_lines[-25:]))

    with st.spinner("Running roll-forward (10–30 seconds)…"):
        try:
            result = il_runner.run(
                docx_path=docx_path,
                xlsx_path=xlsx_path,
                output_dir=out_dir,
                quarter_label=quarter,
                on_progress=on_progress,
                tracked_changes=tracked,
                accept_tracked_changes=accept_changes,
                normalize_input=normalize,
            )
            st.session_state.il_result = result
            st.success(f"Roll-forward complete — {result.n_applied} updates applied.")
        except Exception as e:
            st.error(f"Pipeline failed: {e}")
            with st.expander("Show full log"):
                st.code("\n".join(log_lines))
            st.stop()


# ---------- Display ----------
result = st.session_state.get("il_result")
if not result:
    st.info("Upload prior letter + Marketing Support workbook above, then click **Run roll-forward**.")
    st.stop()

# Group replacements by section for the summary display
groups = defaultdict(list)
for r in result.replacements:
    if "·" in r.location:
        section = r.location.split("·")[0].strip()
    else:
        section = r.location
    groups[section].append(r)

# Summary KPIs
st.markdown("### Summary")
kpi1, kpi2, kpi3, kpi4 = st.columns(4)
kpi1.metric("Updates applied", result.n_applied)
kpi2.metric("Sections touched", len(groups))
kpi3.metric("Transactions",
            sum(1 for s in groups if s.startswith("Txn")))
kpi4.metric("Quarter", quarter)

# ---------- Download ----------
st.markdown("### Output")
out_path = Path(result.output_docx)
if out_path.exists():
    with open(out_path, "rb") as f:
        st.download_button(
            "⤓ Download updated Investor Letter (.docx)",
            data=f.read(),
            file_name=out_path.name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
else:
    st.warning("Output file not on disk — check pipeline log.")

st.markdown("---")

# ---------- Diff preview ----------
st.markdown("### Changes preview")
st.caption("Grouped by section. Open any section to see every replacement.")

section_order = ["Page 4", "Portfolio sentence"] + \
                [f"Txn {i}" for i in il_runner.ALL_TXNS] + \
                ["Document-wide"]
ordered = [s for s in section_order if s in groups] + \
          [s for s in groups if s not in section_order]

for section in ordered:
    reps = groups[section]
    with st.expander(f"**{section}** &nbsp;·&nbsp; {len(reps)} change"
                     f"{'s' if len(reps) != 1 else ''}",
                     expanded=(section in ("Page 4", "Portfolio sentence"))):
        for r in reps:
            label = r.location.replace(f"{section} · ", "") if "·" in r.location else r.location
            st.markdown(
                f"- **{label}** &nbsp; "
                f"<code style='background:{APOLLO_GREEN_LT};color:{APOLLO_GREEN_DK};"
                f"padding:1px 6px;border-radius:3px;'>{r.detail}</code>",
                unsafe_allow_html=True,
            )

st.markdown("---")

with st.expander("⚠️ Known limitations"):
    st.markdown("""
    - **Schedule of Investments (SOI) mega-table on pages 6-7** — this
      is a single 1-row Word table containing all transactions; cell-level
      surgical updates are unreliable. Currently left untouched. Update
      manually in Word, or wait for v2 which will rebuild the SOI table.
    - **No. of Different Lessees** — preserved from the prior letter
      since the source location varies. Update manually if it has changed.
    - **PDF export** — not yet wired (requires LibreOffice on the host).
      Save the updated `.docx` in Word with File → Export → PDF.
    """)
