"""Module 1 - Dashboard Builder.

Upload any .xlsx/.csv, build a filtered financial dashboard, and export a
standalone Apollo-branded HTML report.
"""
from __future__ import annotations

import html
import io
import re
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.io as pio
import streamlit as st

from lib.apollo_theme import (
    APOLLO_GREEN,
    APOLLO_GREEN_DK,
    CORAL,
    DATAVIZ_PALETTE,
    ECRU_LIGHT,
    GREY,
    HINT_OF_MINT,
    LIGHT_ECRU,
    SAXE_BLUE,
    SOFT_BLACK,
    apply_apollo_theme,
    page_header,
    topbar,
)


CHART_TYPES = ["Bar", "Line", "Area", "Pie / Doughnut", "Scatter", "KPI cards", "Table"]


def normalize_numeric_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Convert numeric-like object columns into actual numeric dtypes."""
    df = df.copy()
    for col in df.columns:
        if df[col].dtype == object:
            non_null = df[col].dropna().astype(str).str.strip()
            if non_null.empty:
                continue

            cleaned = non_null.str.replace(r"[\$,%()\s]", "", regex=True)
            numeric = pd.to_numeric(cleaned, errors="coerce")
            if numeric.notna().sum() >= max(2, int(len(non_null) * 0.6)):
                df[col] = numeric
    return df


def normalize_date_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Convert likely date columns while leaving IDs and text alone."""
    df = df.copy()
    for col in df.columns:
        name = str(col).lower()
        if any(token in name for token in ["date", "month", "quarter", "period", "year"]):
            converted = pd.to_datetime(df[col], errors="coerce")
            if converted.notna().sum() >= max(2, int(df[col].notna().sum() * 0.5)):
                df[col] = converted
    return df


@st.cache_data(show_spinner=False)
def get_workbook_sheet_names(file_name: str, file_bytes: bytes) -> list[str]:
    if file_name.lower().endswith(".csv"):
        return ["Sheet1"]
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return xls.sheet_names


@st.cache_data(show_spinner=False)
def read_uploaded_sheet(file_name: str, file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    buffer = io.BytesIO(file_bytes)
    if file_name.lower().endswith(".csv"):
        df = pd.read_csv(buffer)
    else:
        df = pd.read_excel(buffer, sheet_name=sheet_name)
    return normalize_date_columns(normalize_numeric_columns(df)).dropna(how="all")


def safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\[\]\*:/\\?]", "-", name)[:28] or "Dashboard"
    candidate = cleaned
    counter = 1
    while candidate in used:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1
    used.add(candidate)
    return candidate


def compact_number(value: float | int | None) -> str:
    if value is None or pd.isna(value):
        return "-"
    value = float(value)
    sign = "-" if value < 0 else ""
    value = abs(value)
    if value >= 1_000_000_000:
        return f"{sign}${value / 1_000_000_000:,.1f}B"
    if value >= 1_000_000:
        return f"{sign}${value / 1_000_000:,.1f}M"
    if value >= 1_000:
        return f"{sign}${value / 1_000:,.1f}K"
    return f"{sign}${value:,.0f}"


def is_temporal(series: pd.Series) -> bool:
    return pd.api.types.is_datetime64_any_dtype(series)


def get_columns(df: pd.DataFrame) -> tuple[list[str], list[str], list[str], list[str]]:
    all_cols = df.columns.tolist()
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    date_cols = [col for col in all_cols if is_temporal(df[col])]
    category_cols = [col for col in all_cols if col not in numeric_cols and col not in date_cols]
    return all_cols, numeric_cols, date_cols, category_cols


def apply_filters(df: pd.DataFrame, filters: dict[str, Any]) -> pd.DataFrame:
    filtered = df.copy()

    for col, values in filters.get("categories", {}).items():
        if values and col in filtered.columns:
            filtered = filtered[filtered[col].astype(str).isin(values)]

    for col, bounds in filters.get("numbers", {}).items():
        if col in filtered.columns and bounds:
            low, high = bounds
            filtered = filtered[filtered[col].between(low, high, inclusive="both")]

    for col, bounds in filters.get("dates", {}).items():
        if col in filtered.columns and bounds:
            start, end = bounds
            if start and end:
                filtered = filtered[
                    (filtered[col] >= pd.Timestamp(start)) & (filtered[col] <= pd.Timestamp(end))
                ]

    return filtered


def make_config(chart_type: str, x_col, y_cols, title: str, sheet: str, agg: str, color_col: str | None) -> dict:
    if not title:
        if chart_type == "KPI cards":
            title = "Headline KPIs"
        elif chart_type == "Table":
            title = f"{sheet} detail"
        elif chart_type == "Pie / Doughnut":
            title = f"{y_cols[0]} by {x_col}"
        else:
            title = f"{' & '.join(y_cols)} by {x_col}"

    return {
        "type": chart_type,
        "x_col": x_col,
        "y_cols": list(y_cols),
        "title": title,
        "sheet": sheet,
        "agg": agg,
        "color_col": color_col,
    }


def aggregate_for_chart(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    x_col = cfg.get("x_col")
    y_cols = [col for col in cfg.get("y_cols", []) if col in df.columns]
    agg = cfg.get("agg", "Sum")
    color_col = cfg.get("color_col")
    group_cols = [col for col in [x_col, color_col] if col and col in df.columns]

    if not group_cols or not y_cols:
        return df

    method = {
        "Sum": "sum",
        "Average": "mean",
        "Median": "median",
        "Min": "min",
        "Max": "max",
        "Count": "count",
    }.get(agg, "sum")

    grouped = df.groupby(group_cols, dropna=False)[y_cols].agg(method).reset_index()
    return grouped.sort_values(group_cols[0]).head(250)


def apollo_layout(fig, title: str):
    """Apply Apollo brand styling to a Plotly figure."""
    fig.update_layout(
        title=title,
        font=dict(family="Segoe UI, Graphik, sans-serif", size=12, color=SOFT_BLACK),
        plot_bgcolor="white",
        paper_bgcolor="white",
        margin=dict(l=24, r=18, t=48, b=38),
        title_font=dict(size=15, color=SOFT_BLACK),
        title_x=0.02,
        legend=dict(font=dict(size=11, color=GREY), orientation="h", y=-0.22),
        colorway=DATAVIZ_PALETTE,
    )
    fig.update_xaxes(gridcolor=ECRU_LIGHT, linecolor=ECRU_LIGHT, tickfont=dict(size=10, color=GREY))
    fig.update_yaxes(gridcolor=ECRU_LIGHT, linecolor=ECRU_LIGHT, tickfont=dict(size=10, color=GREY))
    return fig


def build_figure(df: pd.DataFrame, cfg: dict):
    t = cfg["type"]
    if t in ["KPI cards", "Table"]:
        return None

    chart_df = aggregate_for_chart(df, cfg)
    x_col = cfg.get("x_col")
    y_cols = cfg.get("y_cols", [])
    color_col = cfg.get("color_col") or None

    if t == "Bar":
        fig = px.bar(
            chart_df,
            x=x_col,
            y=y_cols,
            color=color_col if color_col else None,
            barmode="group",
            color_discrete_sequence=DATAVIZ_PALETTE,
        )
    elif t == "Line":
        fig = px.line(
            chart_df,
            x=x_col,
            y=y_cols,
            color=color_col if color_col else None,
            markers=True,
            color_discrete_sequence=DATAVIZ_PALETTE,
        )
    elif t == "Area":
        fig = px.area(
            chart_df,
            x=x_col,
            y=y_cols,
            color_discrete_sequence=DATAVIZ_PALETTE,
        )
    elif t == "Scatter":
        fig = px.scatter(
            chart_df,
            x=x_col,
            y=y_cols[0],
            color=color_col if color_col else None,
            size=y_cols[1] if len(y_cols) > 1 else None,
            color_discrete_sequence=DATAVIZ_PALETTE,
        )
    else:
        fig = px.pie(
            chart_df,
            names=x_col,
            values=y_cols[0],
            hole=0.45,
            color_discrete_sequence=DATAVIZ_PALETTE,
        )

    return apollo_layout(fig, cfg["title"])


def render_kpis(df: pd.DataFrame, cfg: dict):
    metrics = [col for col in cfg["y_cols"] if col in df.columns]
    cols = st.columns(min(max(len(metrics), 1), 4))
    for i, col in enumerate(metrics):
        series = df[col].dropna()
        total = series.sum()
        avg = series.mean() if len(series) else 0
        delta = None
        if len(series) >= 2:
            delta = series.iloc[-1] - series.iloc[0]
        cols[i % 4].metric(
            label=col,
            value=compact_number(total),
            delta=f"{delta:,.0f} vs first" if delta is not None else f"avg {avg:,.1f}",
            delta_color="normal",
        )


def dashboard_html(configs: list[dict], sheets: dict[str, pd.DataFrame], filters_by_sheet: dict[str, dict]) -> bytes:
    sections: list[str] = []

    for cfg in configs:
        df = sheets.get(cfg["sheet"])
        if df is None:
            continue
        filtered = apply_filters(df, filters_by_sheet.get(cfg["sheet"], {}))
        title = html.escape(cfg["title"])

        if cfg["type"] == "KPI cards":
            cards = []
            for col in cfg["y_cols"]:
                if col in filtered.columns:
                    series = filtered[col].dropna()
                    cards.append(
                        f"""
                        <div class="kpi-card">
                          <span>{html.escape(col)}</span>
                          <strong>{compact_number(series.sum() if len(series) else 0)}</strong>
                          <small>Average {series.mean():,.1f} | Rows {len(series):,}</small>
                        </div>
                        """
                    )
            sections.append(f"<section><h2>{title}</h2><div class='kpi-grid'>{''.join(cards)}</div></section>")
        elif cfg["type"] == "Table":
            cols = [col for col in cfg["y_cols"] if col in filtered.columns]
            table_html = filtered[cols].head(100).to_html(index=False, border=0, classes="apollo-table") if cols else ""
            sections.append(f"<section><h2>{title}</h2>{table_html}</section>")
        else:
            fig = build_figure(filtered, cfg)
            if fig is not None:
                sections.append(
                    "<section class='chart-section'>"
                    f"<h2>{title}</h2>"
                    f"{pio.to_html(fig, include_plotlyjs='cdn', full_html=False, config={'displayModeBar': False})}"
                    "</section>"
                )

    page = f"""
    <!doctype html>
    <html>
    <head>
      <meta charset="utf-8" />
      <meta name="viewport" content="width=device-width, initial-scale=1" />
      <title>InvestComm by Apollo Dashboard</title>
      <style>
        body {{
          margin: 0;
          background: {LIGHT_ECRU};
          color: {SOFT_BLACK};
          font-family: "Segoe UI", Arial, sans-serif;
        }}
        header {{
          background: {APOLLO_GREEN};
          color: white;
          padding: 24px 42px;
          border-bottom: 5px solid {HINT_OF_MINT};
        }}
        header strong {{ display: block; font-size: 28px; letter-spacing: .2px; }}
        header span {{ display: block; margin-top: 6px; color: rgba(255,255,255,.82); }}
        main {{ max-width: 1280px; margin: 26px auto; padding: 0 24px 48px; }}
        section {{
          background: white;
          border: 1px solid {ECRU_LIGHT};
          border-radius: 8px;
          margin-bottom: 18px;
          padding: 20px;
          box-shadow: 0 8px 24px rgba(51,51,51,.06);
        }}
        h2 {{ font-size: 17px; margin: 0 0 16px; color: {SOFT_BLACK}; }}
        .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 14px; }}
        .kpi-card {{ border-left: 4px solid {APOLLO_GREEN}; background: #fff; padding: 16px; border-radius: 6px; box-shadow: inset 0 0 0 1px {ECRU_LIGHT}; }}
        .kpi-card span {{ display: block; color: {GREY}; font-size: 12px; }}
        .kpi-card strong {{ display: block; color: {APOLLO_GREEN_DK}; font-size: 26px; margin: 7px 0 3px; }}
        .kpi-card small {{ color: {GREY}; }}
        table.apollo-table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
        table.apollo-table th {{ text-align: left; color: white; background: {SAXE_BLUE}; padding: 9px; }}
        table.apollo-table td {{ padding: 8px 9px; border-bottom: 1px solid {ECRU_LIGHT}; }}
        table.apollo-table tr:nth-child(even) td {{ background: {LIGHT_ECRU}; }}
      </style>
    </head>
    <body>
      <header>
        <strong>InvestComm by Apollo Dashboard</strong>
        <span>Filtered export generated from InvestComm by Apollo</span>
      </header>
      <main>{''.join(sections)}</main>
    </body>
    </html>
    """
    return page.encode("utf-8")


st.set_page_config(page_title="Dashboard Builder - InvestComm by Apollo", page_icon="AP", layout="wide")
apply_apollo_theme()
topbar()

st.markdown(
    """
    <style>
      .block-container { padding-top: 1.2rem; }
      div[data-testid="stVerticalBlockBorderWrapper"] {
        border-color: #E0DBD4;
        box-shadow: 0 8px 24px rgba(51,51,51,0.04);
      }
      .apollo-filter-title {
        font-size: 12px;
        text-transform: uppercase;
        letter-spacing: .08em;
        color: #55585A;
        font-weight: 700;
        margin-bottom: 4px;
      }
      .apollo-dashboard-band {
        background: linear-gradient(90deg, #007B63 0%, #00604c 55%, #395878 100%);
        color: white;
        padding: 18px 22px;
        border-radius: 8px;
        margin-bottom: 14px;
      }
      .apollo-dashboard-band h2 { margin: 0; font-size: 22px; }
      .apollo-dashboard-band p { margin: 5px 0 0; color: rgba(255,255,255,.82); font-size: 13px; }
    </style>
    """,
    unsafe_allow_html=True,
)

page_header(
    title="Financial Dashboard Builder",
    subtitle="Upload a workbook, build multiple charts and KPIs, apply Power BI-style report filters, then export the dashboard as HTML.",
)

if "dashboards" not in st.session_state:
    st.session_state.dashboards = []
if "sheets" not in st.session_state:
    st.session_state.sheets = {}
if "file_name" not in st.session_state:
    st.session_state.file_name = ""
if "file_bytes" not in st.session_state:
    st.session_state.file_bytes = None
if "sheet_names" not in st.session_state:
    st.session_state.sheet_names = []
if "file_signature" not in st.session_state:
    st.session_state.file_signature = ""

with st.container(border=True):
    up1, up2 = st.columns([2, 1])
    with up1:
        st.markdown("**Upload financial data**")
        st.caption("Supports .xlsx, .xls, and .csv with multiple sheets.")
        file = st.file_uploader("Drop workbook", type=["xlsx", "xls", "csv"], label_visibility="collapsed")
    with up2:
        st.markdown("**Dashboard output**")
        st.caption("Interactive in Streamlit. Standalone HTML for sharing.")

if file is not None:
    try:
        file_bytes = file.getvalue()
        file_signature = f"{file.name}:{len(file_bytes)}"
        if file_signature != st.session_state.file_signature:
            st.session_state.dashboards = []
            st.session_state.sheets = {}
            st.session_state.file_signature = file_signature
        st.session_state.file_bytes = file_bytes
        st.session_state.file_name = file.name
        with st.spinner("Reading workbook structure..."):
            st.session_state.sheet_names = get_workbook_sheet_names(file.name, file_bytes)
    except Exception as exc:
        st.error(f"Couldn't read the file: {exc}")
        st.stop()

sheets = st.session_state.sheets
sheet_names = st.session_state.sheet_names
if not st.session_state.file_bytes or not sheet_names:
    st.info("Upload a workbook above to start building a filtered Apollo dashboard.")
    st.stop()

sheet_name = st.sidebar.selectbox("Active sheet", sheet_names, key="sheet_selector")
if sheet_name not in st.session_state.sheets:
    with st.spinner(f"Loading {sheet_name}..."):
        st.session_state.sheets[sheet_name] = read_uploaded_sheet(
            st.session_state.file_name,
            st.session_state.file_bytes,
            sheet_name,
        )

sheets = st.session_state.sheets
df = sheets[sheet_name]
all_cols, numeric_cols, date_cols, category_cols = get_columns(df)

st.sidebar.markdown("### Report filters")
st.sidebar.caption("Filters apply to every visual built from the active sheet.")

filter_categories: dict[str, list[str]] = {}
filter_numbers: dict[str, tuple[float, float]] = {}
filter_dates: dict[str, tuple[Any, Any]] = {}

category_filter_cols = st.sidebar.multiselect(
    "Slicers",
    category_cols,
    default=[],
    help="Choose columns to use as slicers. Leaving this empty shows all rows.",
)
for col in category_filter_cols:
    unique_values = df[col].dropna().astype(str).unique().tolist()
    if len(unique_values) > 500:
        st.sidebar.caption(f"{col}: too many unique values for a slicer ({len(unique_values):,}).")
        continue
    values = sorted(unique_values)
    if values:
        filter_categories[col] = st.sidebar.multiselect(
            col,
            values,
            default=[],
            help="Select values to include. Empty means all values.",
        )

numeric_filter_cols = st.sidebar.multiselect("Numeric ranges", numeric_cols, default=[])
for col in numeric_filter_cols:
    low = float(df[col].min())
    high = float(df[col].max())
    if low != high:
        filter_numbers[col] = st.sidebar.slider(col, min_value=low, max_value=high, value=(low, high))

date_filter_cols = st.sidebar.multiselect("Date ranges", date_cols, default=[])
for col in date_filter_cols:
    min_date = df[col].dropna().min()
    max_date = df[col].dropna().max()
    if pd.notna(min_date) and pd.notna(max_date):
        filter_dates[col] = st.sidebar.date_input(
            col,
            value=(min_date.date(), max_date.date()),
            min_value=min_date.date(),
            max_value=max_date.date(),
        )

active_filters = {
    "categories": filter_categories,
    "numbers": filter_numbers,
    "dates": filter_dates,
}
filtered_df = apply_filters(df, active_filters)
filters_by_sheet = {sheet_name: active_filters}

st.markdown(
    f"""
    <div class="apollo-dashboard-band">
      <h2>{html.escape(st.session_state.file_name or sheet_name)}</h2>
      <p>{len(filtered_df):,} of {len(df):,} rows in view | {len(st.session_state.dashboards):,} visuals on canvas</p>
    </div>
    """,
    unsafe_allow_html=True,
)

summary_cols = st.columns(4)
summary_cols[0].metric("Rows in filter", f"{len(filtered_df):,}", f"{len(df) - len(filtered_df):,} excluded")
summary_cols[1].metric("Numeric fields", f"{len(numeric_cols):,}")
summary_cols[2].metric("Dimensions", f"{len(category_cols):,}")
summary_cols[3].metric("Sheets", f"{len(sheets):,}")

with st.expander(f"Data preview - {sheet_name}", expanded=False):
    st.dataframe(filtered_df.head(50), use_container_width=True, hide_index=True)

with st.container(border=True):
    st.markdown("**Add visual**")
    c1, c2, c3, c4 = st.columns([1.1, 1.2, 1.6, 1.1])

    with c1:
        chart_type = st.selectbox("Visual type", CHART_TYPES)
        agg = st.selectbox("Aggregation", ["Sum", "Average", "Median", "Min", "Max", "Count"])
    with c2:
        x_options = date_cols + category_cols + [col for col in all_cols if col not in date_cols + category_cols]
        x_col = st.selectbox("Axis / group", x_options, disabled=chart_type in ["KPI cards", "Table"])
        color_col = st.selectbox("Legend", ["None"] + category_cols, disabled=chart_type in ["KPI cards", "Table", "Pie / Doughnut"])
    with c3:
        if chart_type == "Table":
            y_cols = st.multiselect("Columns", all_cols, default=all_cols[:8])
        elif chart_type == "KPI cards":
            y_cols = st.multiselect("KPI metrics", numeric_cols, default=numeric_cols[:4])
        elif chart_type == "Scatter":
            y_cols = st.multiselect("Measures", numeric_cols, default=numeric_cols[:2], max_selections=2)
        else:
            y_cols = st.multiselect("Measures", numeric_cols, default=numeric_cols[:1])
    with c4:
        title = st.text_input("Title", placeholder="e.g., NAV by strategy")
        add_clicked = st.button("Add visual", type="primary", use_container_width=True)
        auto_clicked = st.button("Auto-build dashboard", use_container_width=True)

if add_clicked:
    if chart_type not in ["KPI cards", "Table"] and (not x_col or not y_cols):
        st.warning("Pick an axis/group and at least one measure.")
    elif chart_type in ["KPI cards", "Table"] and not y_cols:
        st.warning("Pick at least one field.")
    else:
        st.session_state.dashboards.append(
            make_config(chart_type, x_col, y_cols, title, sheet_name, agg, None if color_col == "None" else color_col)
        )
        st.success("Visual added to the dashboard.")

if auto_clicked:
    if not numeric_cols:
        st.warning("No numeric columns found to auto-build charts.")
    else:
        x_auto = date_cols[0] if date_cols else (category_cols[0] if category_cols else all_cols[0])
        legend_auto = category_cols[1] if len(category_cols) > 1 else None
        st.session_state.dashboards.extend(
            [
                make_config("KPI cards", None, numeric_cols[:4], "Executive KPI strip", sheet_name, "Sum", None),
                make_config("Bar", x_auto, numeric_cols[: min(3, len(numeric_cols))], f"{x_auto} performance", sheet_name, "Sum", legend_auto),
                make_config("Line", x_auto, numeric_cols[: min(2, len(numeric_cols))], "Trend analysis", sheet_name, "Sum", legend_auto),
                make_config("Pie / Doughnut", x_auto, [numeric_cols[0]], "Allocation mix", sheet_name, "Sum", None),
                make_config("Table", None, all_cols[: min(10, len(all_cols))], "Filtered financial detail", sheet_name, "Sum", None),
            ]
        )
        st.success("Auto-built a KPI strip, charts, allocation mix, and detail table.")

st.markdown("---")
head1, head2, head3 = st.columns([2.5, 1, 1])
head1.markdown(f"### Dashboard canvas ({len(st.session_state.dashboards)} visuals)")
if st.session_state.dashboards and head2.button("Clear canvas", use_container_width=True):
    st.session_state.dashboards = []
    st.rerun()
head3.caption("Filters are live across the canvas.")

if not st.session_state.dashboards:
    st.info("Add visuals manually or use Auto-build dashboard.")
    st.stop()


def render_chart(cfg: dict, idx: int):
    source_df = sheets.get(cfg["sheet"])
    if source_df is None:
        st.warning(f"Sheet '{cfg['sheet']}' is not in the current upload.")
        return

    local_filters = active_filters if cfg["sheet"] == sheet_name else {}
    chart_df = apply_filters(source_df, local_filters)

    h1, h2 = st.columns([5, 1])
    h1.markdown(f"**{cfg['title']}**")
    h1.caption(f"{cfg['type']} | {cfg['sheet']} | {len(chart_df):,} rows")
    if h2.button("Remove", key=f"remove_{idx}", use_container_width=True):
        st.session_state.dashboards.pop(idx)
        st.rerun()

    try:
        if cfg["type"] == "KPI cards":
            render_kpis(chart_df, cfg)
        elif cfg["type"] == "Table":
            cols = [col for col in cfg["y_cols"] if col in chart_df.columns]
            st.dataframe(chart_df[cols].head(100), use_container_width=True, hide_index=True)
        else:
            fig = build_figure(chart_df, cfg)
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
    except Exception as exc:
        st.error(f"Visual render failed: {exc}")


i = 0
while i < len(st.session_state.dashboards):
    cfg = st.session_state.dashboards[i]
    if cfg["type"] in ["KPI cards", "Table"]:
        with st.container(border=True):
            render_chart(cfg, i)
        i += 1
        continue

    nxt = st.session_state.dashboards[i + 1] if i + 1 < len(st.session_state.dashboards) else None
    if nxt and nxt["type"] not in ["KPI cards", "Table"]:
        c1, c2 = st.columns(2, gap="medium")
        with c1:
            with st.container(border=True):
                render_chart(cfg, i)
        with c2:
            with st.container(border=True):
                render_chart(nxt, i + 1)
        i += 2
    else:
        with st.container(border=True):
            render_chart(cfg, i)
        i += 1

st.markdown("---")
ex1, ex2, ex3 = st.columns([1, 1, 2])

with ex1:
    excel_buf = io.BytesIO()
    used_names: set[str] = set()
    wrote_sheet = False
    with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
        for cfg in st.session_state.dashboards:
            source_df = sheets.get(cfg["sheet"])
            if source_df is None or cfg["type"] == "KPI cards":
                continue
            local_filters = active_filters if cfg["sheet"] == sheet_name else {}
            export_df = apply_filters(source_df, local_filters)
            cols_to_keep = [col for col in [cfg.get("x_col")] + cfg.get("y_cols", []) if col and col in export_df.columns]
            if cols_to_keep:
                export_df[cols_to_keep].to_excel(
                    writer,
                    sheet_name=safe_sheet_name(cfg["title"], used_names),
                    index=False,
                )
                wrote_sheet = True
        if not wrote_sheet:
            pd.DataFrame(
                {
                    "dashboard_item": [cfg["title"] for cfg in st.session_state.dashboards],
                    "type": [cfg["type"] for cfg in st.session_state.dashboards],
                    "sheet": [cfg["sheet"] for cfg in st.session_state.dashboards],
                }
            ).to_excel(writer, sheet_name="Dashboard summary", index=False)
    st.download_button(
        "Download Excel",
        data=excel_buf.getvalue(),
        file_name="apollo_financial_dashboard.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

with ex2:
    html_bytes = dashboard_html(st.session_state.dashboards, sheets, filters_by_sheet)
    st.download_button(
        "Download HTML",
        data=html_bytes,
        file_name="apollo_financial_dashboard.html",
        mime="text/html",
        use_container_width=True,
    )

with ex3:
    st.caption(
        "HTML export includes the filtered KPIs, charts, and detail tables in an Apollo-branded standalone report."
    )
