"""InvestComm by Apollo - Streamlit entry point.

Run locally:
    streamlit run app.py
"""
import streamlit as st

from lib.apollo_theme import apply_apollo_theme, page_header, topbar

st.set_page_config(
    page_title="InvestComm by Apollo",
    page_icon="AP",
    layout="wide",
    initial_sidebar_state="expanded",
)

apply_apollo_theme()
topbar(user_name="Ami Mehta", team="Fund Controllers")

st.markdown(
    """
    <div class="apollo-home-hero">
      <h1>InvestComm by Apollo</h1>
      <p>One workspace for dashboards, PCAP tie-outs, and investor letter updates with Apollo-branded outputs ready for review.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

page_header(
    title="Workflows",
    subtitle="Choose a workflow below. The dashboard builder now supports slicer-style filters, multiple visuals, KPIs, and HTML export.",
)

col1, col2, col3 = st.columns(3, gap="medium")

with col1:
    st.markdown(
        """
        <div class="apollo-card">
          <h3>Financial Dashboard</h3>
          <p>Build an Apollo-branded report from Excel or CSV data.</p>
          <ul>
            <li>Power BI-style report filters</li>
            <li>Multiple charts, KPIs, and tables</li>
            <li>Downloadable Excel and HTML dashboard</li>
            <li>Auto-build option for fast first drafts</li>
          </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.page_link("pages/1_≡ƒôè_Dashboard_Builder.py", label="Open Dashboard Builder", icon="↗")

with col2:
    st.markdown(
        """
        <div class="apollo-card">
          <h3>PCAP Tie-Out</h3>
          <p>Reconcile Citco PCAP PDFs against workpaper and NAV support.</p>
          <ul>
            <li>PDF, workpaper, and NAV pack upload</li>
            <li>Skill-backed recon pipeline</li>
            <li>Apollo-branded recon master output</li>
            <li>Linked Excel cell references preserved</li>
          </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.page_link("pages/2_≡ƒôæ_PCAP_Recon.py", label="Open PCAP Tie-Out", icon="↗")

with col3:
    st.markdown(
        """
        <div class="apollo-card">
          <h3>Investor Letter</h3>
          <p>Update prior-period letters from Marketing Support workbooks.</p>
          <ul>
            <li>Prior letter and workbook upload</li>
            <li>Navigator mapping automation</li>
            <li>Diff preview before download</li>
            <li>Clean DOCX output for review</li>
          </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.page_link("pages/3_≡ƒô¥_Investor_Letter.py", label="Open Investor Letter", icon="↗")

st.markdown("---")

st.markdown("#### Platform status")
sc1, sc2, sc3, sc4 = st.columns(4)
sc1.metric("Active workflows", "3")
sc2.metric("Dashboard visuals", "KPIs + charts", help="Bar, line, area, scatter, pie, tables, KPI cards")
sc3.metric("Funds supported", "Navigator I + I-OS")
sc4.metric("Exports", "Excel + HTML")

with st.expander("About this platform", expanded=False):
    st.markdown(
        """
        This platform consolidates financial operations workflows into a single internal tool.
        It is built with Streamlit and Python adapters in `lib/`, and uses Apollo brand tokens
        for charts, UI accents, tables, and downloadable outputs.
        """
    )

st.caption("v0.2 prototype | dashboard filters, multi-visual canvas, and HTML export added")
