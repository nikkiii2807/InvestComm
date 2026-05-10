"""Apollo brand tokens + Streamlit styling helpers.

Single source of truth for colors, typography, and CSS overrides used
across the app. Mirrors apollo-brand-guidelines skill.
"""
import streamlit as st

# ---------- Brand tokens ----------
APOLLO_GREEN     = "#007B63"
APOLLO_GREEN_DK  = "#00604c"
APOLLO_GREEN_LT  = "#E0FFE5"
LIGHT_ECRU       = "#FEF8F3"
ECRU             = "#CAC2BA"
ECRU_LIGHT       = "#E0DBD4"
GREY             = "#55585A"
SOFT_BLACK       = "#333333"
HINT_OF_MINT     = "#BAFFC5"
SAXE_BLUE        = "#395878"
CORAL            = "#F67A6D"
CORAL_LIGHT      = "#FFE9DE"

# Apollo data-viz palette (positions 01-14, in fixed order)
DATAVIZ_PALETTE = [
    "#007B63",  # 01 Apollo Green
    "#BAFFC5",  # 02 Hint of Mint
    "#395878",  # 03 Saxe Blue
    "#ABC7E5",  # 04 Blue 200
    "#6B635C",  # 05 Ecru 600
    "#B8AEA5",  # 06 Ecru 300
    "#55585A",  # 07 Grey
    "#C6C8C9",  # 08 Grey 200
    "#F3864C",  # 09 Melon
    "#FFCFA7",  # 10 Light Melon
    "#373330",  # 11 Ecru 800
    "#E0DBD4",  # 12 Ecru 100
    "#376B83",  # 13 Ocean
    "#95D7E2",  # 14 Light Ocean
]

# ---------- CSS injection ----------
APOLLO_CSS = f"""
<style>
  /* Global typography — Apollo prefers Segoe UI in Office contexts */
  html, body, [class*="css"] {{
    font-family: "Segoe UI", "Graphik", -apple-system, BlinkMacSystemFont, sans-serif !important;
  }}
  .stApp {{
    background: linear-gradient(180deg, #FEF8F3 0%, #FFFFFF 32%, #FFFFFF 100%);
  }}
  .block-container {{
    padding-top: 2rem;
    padding-bottom: 3rem;
  }}

  /* Top header band */
  .apollo-topbar {{
    background: {APOLLO_GREEN};
    color: white;
    padding: 14px 28px;
    margin: -3rem -4rem 1.5rem -4rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
    border-bottom: 1px solid {APOLLO_GREEN_DK};
  }}
  .apollo-brand {{
    display: flex;
    align-items: center;
    gap: 14px;
  }}
  .apollo-wordmark {{
    font-size: 22px;
    font-weight: 600;
    letter-spacing: 0.5px;
  }}
  .apollo-platform {{
    font-size: 11px;
    opacity: 0.85;
    border-left: 1px solid rgba(255,255,255,0.3);
    padding-left: 14px;
    text-transform: uppercase;
    letter-spacing: 1.5px;
  }}
  .apollo-user {{
    display: flex;
    align-items: center;
    gap: 10px;
    font-size: 13px;
  }}
  .apollo-avatar {{
    width: 32px; height: 32px;
    border-radius: 50%;
    background: {HINT_OF_MINT};
    color: {APOLLO_GREEN_DK};
    display: flex; align-items: center; justify-content: center;
    font-weight: 600;
  }}

  /* Module heading */
  .apollo-h1 {{
    font-size: 26px;
    font-weight: 600;
    color: {SOFT_BLACK};
    margin: 0 0 4px 0;
  }}
  .apollo-h-sub {{
    font-size: 13px;
    color: {GREY};
    margin: 0 0 24px 0;
    padding-bottom: 16px;
    border-bottom: 1px solid {ECRU_LIGHT};
  }}

  .apollo-card {{
    background: white;
    border: 1px solid {ECRU_LIGHT};
    border-radius: 8px;
    padding: 22px;
    min-height: 245px;
    box-shadow: 0 10px 28px rgba(51,51,51,0.06);
  }}
  .apollo-card h3 {{
    color: {SOFT_BLACK};
    font-size: 18px;
    margin: 0 0 8px;
  }}
  .apollo-card p {{
    color: {GREY};
    font-size: 13px;
    margin: 0 0 14px;
  }}
  .apollo-card ul {{
    margin: 0 0 18px 18px;
    padding: 0;
    color: {SOFT_BLACK};
    font-size: 13px;
  }}
  .apollo-card li {{
    margin: 6px 0;
  }}
  .apollo-home-hero {{
    background: linear-gradient(110deg, {APOLLO_GREEN} 0%, {APOLLO_GREEN_DK} 48%, {SAXE_BLUE} 100%);
    color: white;
    padding: 28px 30px;
    border-radius: 8px;
    margin: 0 0 20px;
    box-shadow: 0 16px 36px rgba(0,96,76,0.18);
  }}
  .apollo-home-hero h1 {{
    font-size: 30px;
    margin: 0 0 8px;
    font-weight: 650;
  }}
  .apollo-home-hero p {{
    margin: 0;
    color: rgba(255,255,255,0.84);
    max-width: 840px;
  }}

  /* Pills (inline status tags) */
  .apollo-pill {{
    display: inline-block;
    padding: 3px 10px;
    border-radius: 100px;
    font-size: 11px;
    font-weight: 600;
  }}
  .apollo-pill-green {{ background: {APOLLO_GREEN_LT}; color: {APOLLO_GREEN_DK}; }}
  .apollo-pill-coral {{ background: {CORAL_LIGHT}; color: #8a3c30; }}
  .apollo-pill-blue  {{ background: #E3ECF6; color: {SAXE_BLUE}; }}

  /* Backend tag */
  .apollo-backend-tag {{
    display: inline-block;
    background: {SAXE_BLUE};
    color: white;
    padding: 3px 8px;
    border-radius: 4px;
    font-size: 10px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    margin-left: 8px;
    vertical-align: middle;
  }}

  /* Streamlit primary buttons — extra Apollo polish */
  div.stButton > button[kind="primary"] {{
    background: {APOLLO_GREEN} !important;
    border-color: {APOLLO_GREEN} !important;
    color: white !important;
    font-weight: 600 !important;
  }}
  div.stButton > button[kind="primary"]:hover {{
    background: {APOLLO_GREEN_DK} !important;
    border-color: {APOLLO_GREEN_DK} !important;
  }}

  /* Sidebar accents */
  section[data-testid="stSidebar"] {{
    background: white;
    border-right: 1px solid {ECRU_LIGHT};
  }}

  /* Metric cards */
  div[data-testid="stMetric"] {{
    background: white;
    padding: 16px 20px;
    border-radius: 8px;
    border: 1px solid {ECRU_LIGHT};
    box-shadow: 0 1px 2px rgba(51,51,51,0.05);
  }}
  div[data-testid="stMetricValue"] {{
    color: {APOLLO_GREEN} !important;
    font-weight: 600;
  }}

  /* Hide default Streamlit chrome */
  #MainMenu {{ visibility: hidden; }}
  footer {{ visibility: hidden; }}
  header[data-testid="stHeader"] {{ background: transparent; }}
</style>
"""


def apply_apollo_theme():
    """Inject Apollo CSS into the current page. Call at top of every page."""
    st.markdown(APOLLO_CSS, unsafe_allow_html=True)


def topbar(user_name: str = "Ami Mehta", team: str = "Fund Controllers"):
    """Render the green Apollo top bar (call after apply_apollo_theme)."""
    initials = "".join([p[0].upper() for p in user_name.split()[:2]])
    st.markdown(f"""
    <div class="apollo-topbar">
            <div class="apollo-brand">
                <div class="apollo-wordmark">InvestComm</div>
                <div class="apollo-platform">by Apollo</div>
            </div>
            <div class="apollo-user">
                <span>{user_name} · {team}</span>
                <div class="apollo-avatar">{initials}</div>
            </div>
        </div>
    """, unsafe_allow_html=True)


def page_header(title: str, subtitle: str = "", backend_tag: bool = False):
    """Render a standard module H1 + subtitle."""
    tag = '<span class="apollo-backend-tag">Python backend</span>' if backend_tag else ""
    st.markdown(f"""
        <h1 class="apollo-h1">{title}{tag}</h1>
        <p class="apollo-h-sub">{subtitle}</p>
    """, unsafe_allow_html=True)


def status_pill(label: str, kind: str = "green") -> str:
    """Return HTML for a status pill (call inside st.markdown unsafe_allow_html=True)."""
    return f'<span class="apollo-pill apollo-pill-{kind}">{label}</span>'
