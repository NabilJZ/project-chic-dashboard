"""
Project Chic — Outlier Analysis Dashboard
Streamlit app that reads the source Excel file, computes YoY / CAGR / Indexed / LFL
metrics in pandas, runs mean ± 2σ outlier detection, and displays interactive charts.
"""

import os
import streamlit as st
import pandas as pd
import numpy as np
import openpyxl
import plotly.express as px
import plotly.graph_objects as go

# ──────────────────────────────────────────────
# CONSTANTS
# ──────────────────────────────────────────────

SOURCE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "RawDataChicWithAnalysis.xlsx")

SHEET_NAME = "Restaurants list"
DATA_START_ROW = 9
DATA_END_ROW = 102  # inclusive
COL_NAME = 2        # B
COL_REGION = 3      # C
COL_OWNERSHIP = 6   # F
REV_COLS = [11, 12, 13, 14, 15]  # K–O

FY_LABELS = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A"]
YOY_LABELS = ["FY22/21", "FY23/22", "FY24/23", "FY25/24"]

OWNERSHIP_COLORS = {
    "Founders": "#4472C4",
    "Franchised": "#ED7D31",
    "Integrated": "#A9D18E",
}

MIN_REGION_SIZE_FOR_OUTLIERS = 3

# ──────────────────────────────────────────────
# DATA LOADING
# ──────────────────────────────────────────────

@st.cache_data
def load_raw_data():
    """Read source Excel and return a clean DataFrame."""
    wb = openpyxl.load_workbook(SOURCE_FILE, data_only=True)
    ws = wb[SHEET_NAME]

    rows = []
    for r in range(DATA_START_ROW, DATA_END_ROW + 1):
        name = ws.cell(row=r, column=COL_NAME).value
        region = ws.cell(row=r, column=COL_REGION).value
        ownership = ws.cell(row=r, column=COL_OWNERSHIP).value

        if not name:
            continue

        # Normalise region
        if region:
            region = region.strip()
            if region.lower() == "normandie":
                region = "Normandie"

        revs = {}
        for i, c in enumerate(REV_COLS):
            v = ws.cell(row=r, column=c).value
            revs[FY_LABELS[i]] = float(v) if isinstance(v, (int, float)) else 0.0

        rows.append({
            "name": name,
            "region": region,
            "ownership": ownership,
            **revs,
        })

    wb.close()
    return pd.DataFrame(rows)


# ──────────────────────────────────────────────
# METRIC COMPUTATION
# ──────────────────────────────────────────────

def compute_restaurant_metrics(df):
    """Add YoY, CAGR, Indexed columns to the restaurant DataFrame."""
    df = df.copy()

    # ── YoY Growth % ──
    for i in range(4):
        prior_col = FY_LABELS[i]
        curr_col = FY_LABELS[i + 1]
        col_name = "yoy_" + YOY_LABELS[i]
        df[col_name] = np.where(
            (df[prior_col] > 0) & (df[curr_col] > 0),
            (df[curr_col] - df[prior_col]) / df[prior_col],
            np.nan,
        )

    # ── First non-zero year & active years ──
    def _first_year(row):
        for fy in FY_LABELS:
            if row[fy] > 0:
                return fy
        return None

    df["first_year"] = df.apply(_first_year, axis=1)
    df["n_active_years"] = df[FY_LABELS].gt(0).sum(axis=1)

    # ── CAGR ──
    def _cagr(row):
        fy25 = row["FY25A"]
        if fy25 <= 0 or row["n_active_years"] < 2:
            return np.nan
        first = row["first_year"]
        if first is None:
            return np.nan
        base_idx = FY_LABELS.index(first)
        n = 4 - base_idx
        if n <= 0:
            return np.nan
        base_val = row[first]
        if base_val <= 0:
            return np.nan
        return (fy25 / base_val) ** (1.0 / n) - 1.0

    df["cagr"] = df.apply(_cagr, axis=1)

    # ── Indexed Revenue ──
    for i, fy in enumerate(FY_LABELS):
        col_name = "idx_" + fy
        def _idx(row, yr=fy):
            first = row["first_year"]
            if first is None:
                return np.nan
            base_val = row[first]
            if base_val <= 0:
                return np.nan
            yr_val = row[yr]
            if yr_val <= 0:
                return np.nan
            return yr_val / base_val * 100.0
        df[col_name] = df.apply(_idx, axis=1)

    return df


# ──────────────────────────────────────────────
# LFL AGGREGATES
# ──────────────────────────────────────────────

def compute_lfl_metrics(df):
    """
    Compute LFL YoY, CAGR, and Indexed per region plus an 'All Regions' row.
    Returns a DataFrame indexed by region.
    """
    regions = sorted(df["region"].dropna().unique())
    groups = [("All Regions", df)] + [(r, df[df["region"] == r]) for r in regions]

    records = []
    for region_label, gdf in groups:
        rec = {"region": region_label, "n_restaurants": len(gdf)}

        # ── LFL YoY ──
        for i in range(4):
            prior_fy = FY_LABELS[i]
            curr_fy = FY_LABELS[i + 1]
            mask = (gdf[prior_fy] > 0) & (gdf[curr_fy] > 0)
            cohort = gdf[mask]
            rec["lfl_cohort_" + YOY_LABELS[i]] = len(cohort)
            prior_sum = cohort[prior_fy].sum()
            curr_sum = cohort[curr_fy].sum()
            if prior_sum > 0:
                rec["lfl_yoy_" + YOY_LABELS[i]] = (curr_sum - prior_sum) / prior_sum
            else:
                rec["lfl_yoy_" + YOY_LABELS[i]] = np.nan

        # ── LFL CAGR ──
        # Find earliest year with any revenue
        base_fy = None
        base_idx = None
        for j, fy in enumerate(FY_LABELS[:-1]):
            if (gdf[fy] > 0).any():
                base_fy = fy
                base_idx = j
                break

        if base_fy is not None:
            n_years = 4 - base_idx
            cohort_cagr = gdf[(gdf[base_fy] > 0) & (gdf["FY25A"] > 0)]
            rec["lfl_cagr_cohort"] = len(cohort_cagr)
            base_sum = cohort_cagr[base_fy].sum()
            end_sum = cohort_cagr["FY25A"].sum()
            if base_sum > 0 and n_years > 0:
                rec["lfl_cagr"] = (end_sum / base_sum) ** (1.0 / n_years) - 1.0
            else:
                rec["lfl_cagr"] = np.nan

            # ── LFL Indexed ──
            for k, fy in enumerate(FY_LABELS):
                yr_sum = cohort_cagr[cohort_cagr[fy] > 0][fy].sum()
                if base_sum > 0 and yr_sum > 0:
                    rec["lfl_idx_" + fy] = yr_sum / base_sum * 100.0
                else:
                    rec["lfl_idx_" + fy] = np.nan
        else:
            rec["lfl_cagr_cohort"] = 0
            rec["lfl_cagr"] = np.nan
            for fy in FY_LABELS:
                rec["lfl_idx_" + fy] = np.nan

        records.append(rec)

    return pd.DataFrame(records)


# ──────────────────────────────────────────────
# OUTLIER DETECTION
# ──────────────────────────────────────────────

def outlier_bounds(series):
    """Return (mean, std, lower, upper) for non-NaN values. Uses ddof=1 (sample std)."""
    valid = series.dropna()
    if len(valid) < 2:
        return (np.nan, np.nan, np.nan, np.nan)
    mu = valid.mean()
    sig = valid.std(ddof=1)
    return (mu, sig, mu - 2 * sig, mu + 2 * sig)


def flag_outliers(df, metric_cols):
    """
    For each metric column, add:
      {col}_outlier_global   (bool)
      {col}_outlier_regional (bool)
      {col}_zscore           (float)
    """
    df = df.copy()
    for col in metric_cols:
        if col not in df.columns:
            continue

        # Global
        mu, sig, lo, hi = outlier_bounds(df[col])
        is_outlier = df[col].notna() & ((df[col] < lo) | (df[col] > hi))
        df[col + "_outlier_global"] = is_outlier
        df[col + "_mean_global"] = mu
        df[col + "_std_global"] = sig
        if sig > 0:
            df[col + "_zscore"] = (df[col] - mu) / sig
        else:
            df[col + "_zscore"] = np.nan

        # Per region
        def _regional_flag(group):
            mu_r, sig_r, lo_r, hi_r = outlier_bounds(group[col])
            if len(group[col].dropna()) < MIN_REGION_SIZE_FOR_OUTLIERS:
                return pd.Series(False, index=group.index)
            return group[col].notna() & ((group[col] < lo_r) | (group[col] > hi_r))

        df[col + "_outlier_regional"] = df.groupby("region", group_keys=False).apply(_regional_flag)

    return df


# ──────────────────────────────────────────────
# ALL METRIC COLUMN NAMES
# ──────────────────────────────────────────────

YOY_METRIC_COLS = ["yoy_" + l for l in YOY_LABELS]
IDX_METRIC_COLS = ["idx_" + l for l in FY_LABELS]
ALL_METRIC_COLS = YOY_METRIC_COLS + ["cagr"] + IDX_METRIC_COLS


# ──────────────────────────────────────────────
# PAGE CONFIG
# ──────────────────────────────────────────────

st.set_page_config(
    page_title="Project Chic - Outlier Analysis",
    page_icon="📊",
    layout="wide",
)


# ──────────────────────────────────────────────
# LOAD & COMPUTE
# ──────────────────────────────────────────────

df_raw = load_raw_data()
df_metrics = compute_restaurant_metrics(df_raw)
df_metrics = flag_outliers(df_metrics, ALL_METRIC_COLS)
df_lfl = compute_lfl_metrics(df_raw)

all_regions = sorted(df_metrics["region"].dropna().unique())
all_ownerships = sorted(df_metrics["ownership"].dropna().unique())


# ──────────────────────────────────────────────
# SIDEBAR
# ──────────────────────────────────────────────

with st.sidebar:
    st.title("Project Chic")
    st.subheader("Outlier Analysis Dashboard")
    st.markdown("---")

    selected_regions = st.multiselect(
        "Regions",
        options=all_regions,
        default=all_regions,
    )

    selected_ownership = st.multiselect(
        "Ownership Type",
        options=all_ownerships,
        default=all_ownerships,
    )

    outlier_scope = st.radio(
        "Outlier Detection Scope",
        options=["Global", "Per Region"],
        index=0,
    )
    scope_suffix = "_outlier_global" if outlier_scope == "Global" else "_outlier_regional"

    selected_yoy_period = st.selectbox(
        "YoY Period (for YoY tab)",
        options=YOY_LABELS,
        index=3,  # default FY25/24
    )

    st.markdown("---")

# Apply filters
mask = (
    df_metrics["region"].isin(selected_regions)
    & df_metrics["ownership"].isin(selected_ownership)
)
df_f = df_metrics[mask].copy()

with st.sidebar:
    st.metric("Restaurants shown", len(df_f))
    st.caption(
        "Outlier method: mean ± 2×std dev.  "
        "Regional outliers require ≥3 restaurants in the region."
    )


# ──────────────────────────────────────────────
# HELPER: count total outlier flags
# ──────────────────────────────────────────────

def count_outlier_flags(df, scope_suffix):
    total = 0
    for col in ALL_METRIC_COLS:
        flag_col = col + scope_suffix
        if flag_col in df.columns:
            total += df[flag_col].sum()
    return int(total)


# ──────────────────────────────────────────────
# TABS
# ──────────────────────────────────────────────

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "Overview",
    "YoY Growth",
    "CAGR",
    "Indexed Revenue",
    "LFL Analysis",
])

# ──────────────────────────────────────────────
# TAB 1 — OVERVIEW
# ──────────────────────────────────────────────

with tab1:
    st.header("Network Overview")

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Restaurants", len(df_f))
    c2.metric("FY25A Revenue (€k)", "{:,.0f}".format(df_f["FY25A"].sum()))
    avg_cagr = df_f["cagr"].dropna().mean()
    c3.metric("Avg CAGR", "{:.1%}".format(avg_cagr) if not np.isnan(avg_cagr) else "N/A")
    c4.metric("Outlier Flags", count_outlier_flags(df_f, scope_suffix))

    st.markdown("---")

    col_left, col_right = st.columns([3, 2])

    with col_left:
        # Stacked bar: restaurant count by region / ownership
        count_df = (
            df_f.groupby(["region", "ownership"])
            .size()
            .reset_index(name="count")
        )
        fig_bar = px.bar(
            count_df,
            x="region",
            y="count",
            color="ownership",
            barmode="stack",
            color_discrete_map=OWNERSHIP_COLORS,
            title="Restaurant Count by Region & Ownership",
            labels={"region": "Region", "count": "# Restaurants"},
        )
        fig_bar.update_layout(xaxis_tickangle=-45, height=420)
        st.plotly_chart(fig_bar, use_container_width=True)

    with col_right:
        # Pie: ownership breakdown
        own_counts = df_f["ownership"].value_counts().reset_index()
        own_counts.columns = ["ownership", "count"]
        fig_pie = px.pie(
            own_counts,
            names="ownership",
            values="count",
            color="ownership",
            color_discrete_map=OWNERSHIP_COLORS,
            title="Ownership Breakdown",
        )
        fig_pie.update_layout(height=420)
        st.plotly_chart(fig_pie, use_container_width=True)

    # Summary table per region
    st.subheader("Regional Summary")
    summary_rows = []
    for region in sorted(df_f["region"].unique()):
        rdf = df_f[df_f["region"] == region]
        n_flags = count_outlier_flags(rdf, scope_suffix)
        summary_rows.append({
            "Region": region,
            "# Restaurants": len(rdf),
            "# Founders": (rdf["ownership"] == "Founders").sum(),
            "# Franchised": (rdf["ownership"] == "Franchised").sum(),
            "FY21A Rev (€k)": rdf["FY21A"].sum(),
            "FY25A Rev (€k)": rdf["FY25A"].sum(),
            "Rev Growth (€k)": rdf["FY25A"].sum() - rdf["FY21A"].sum(),
            "Outlier Flags": n_flags,
        })
    summary_df = pd.DataFrame(summary_rows).sort_values("FY25A Rev (€k)", ascending=False)
    st.dataframe(
        summary_df.style.format({
            "FY21A Rev (€k)": "{:,.0f}",
            "FY25A Rev (€k)": "{:,.0f}",
            "Rev Growth (€k)": "{:,.0f}",
        }),
        use_container_width=True,
        hide_index=True,
    )


# ──────────────────────────────────────────────
# TAB 2 — YoY GROWTH
# ──────────────────────────────────────────────

with tab2:
    st.header("YoY Revenue Growth Analysis")
    yoy_col = "yoy_" + selected_yoy_period
    flag_col = yoy_col + scope_suffix

    # Only rows with a computable YoY value
    df_yoy = df_f[df_f[yoy_col].notna()].copy()

    if len(df_yoy) == 0:
        st.warning("No data available for the selected filters and period.")
    else:
        # Bounds display
        mu, sig, lo, hi = outlier_bounds(df_yoy[yoy_col])
        bc1, bc2, bc3, bc4 = st.columns(4)
        bc1.metric("Mean", "{:.1%}".format(mu))
        bc2.metric("Std Dev", "{:.1%}".format(sig))
        bc3.metric("Lower Bound (μ-2σ)", "{:.1%}".format(lo))
        bc4.metric("Upper Bound (μ+2σ)", "{:.1%}".format(hi))

        st.markdown("---")
        col_box, col_hist = st.columns(2)

        with col_box:
            fig_box = px.box(
                df_yoy,
                x="region",
                y=yoy_col,
                color="ownership",
                points="all",
                hover_name="name",
                color_discrete_map=OWNERSHIP_COLORS,
                title="YoY Growth Distribution by Region ({})".format(selected_yoy_period),
                labels={yoy_col: "YoY Growth %"},
            )
            fig_box.update_yaxes(tickformat=".0%")
            fig_box.add_hline(y=hi, line_dash="dash", line_color="red",
                              annotation_text="Upper bound ({:.0%})".format(hi))
            fig_box.add_hline(y=lo, line_dash="dash", line_color="orange",
                              annotation_text="Lower bound ({:.0%})".format(lo))
            fig_box.update_layout(xaxis_tickangle=-45, height=500)
            st.plotly_chart(fig_box, use_container_width=True)

        with col_hist:
            fig_hist = px.histogram(
                df_yoy,
                x=yoy_col,
                nbins=30,
                color_discrete_sequence=["#4472C4"],
                title="YoY Growth Distribution ({})".format(selected_yoy_period),
                labels={yoy_col: "YoY Growth %"},
            )
            fig_hist.update_xaxes(tickformat=".0%")
            fig_hist.add_vline(x=hi, line_dash="dash", line_color="red")
            fig_hist.add_vline(x=lo, line_dash="dash", line_color="orange")
            fig_hist.update_layout(height=500)
            st.plotly_chart(fig_hist, use_container_width=True)

        # Scatter: FY25 Revenue vs YoY Growth
        df_yoy["is_outlier"] = df_yoy[flag_col].fillna(False)
        fig_scatter = px.scatter(
            df_yoy,
            x="FY25A",
            y=yoy_col,
            color="is_outlier",
            color_discrete_map={True: "#C00000", False: "#4472C4"},
            hover_name="name",
            hover_data=["region", "ownership"],
            title="FY25A Revenue vs YoY Growth ({})".format(selected_yoy_period),
            labels={"FY25A": "FY25A Revenue (€k)", yoy_col: "YoY Growth %"},
        )
        fig_scatter.update_yaxes(tickformat=".0%")
        fig_scatter.update_layout(height=450)
        st.plotly_chart(fig_scatter, use_container_width=True)

        # Outlier table
        outliers_yoy = df_yoy[df_yoy[flag_col] == True]
        if len(outliers_yoy) > 0:
            st.subheader("Flagged Outliers ({})".format(outlier_scope))
            display_cols = ["name", "region", "ownership", yoy_col, yoy_col + "_zscore"]
            disp = outliers_yoy[display_cols].copy()
            disp.columns = ["Restaurant", "Region", "Ownership", "YoY Growth", "Z-Score (σ)"]
            disp = disp.sort_values("Z-Score (σ)", key=abs, ascending=False)
            st.dataframe(
                disp.style.format({"YoY Growth": "{:.1%}", "Z-Score (σ)": "{:.2f}"}),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.success("No outliers flagged for this period and scope.")


# ──────────────────────────────────────────────
# TAB 3 — CAGR
# ──────────────────────────────────────────────

with tab3:
    st.header("CAGR Analysis")
    cagr_flag = "cagr" + scope_suffix
    df_cagr = df_f[df_f["cagr"].notna()].copy()

    if len(df_cagr) == 0:
        st.warning("No restaurants with computable CAGR for the selected filters.")
    else:
        mu_c, sig_c, lo_c, hi_c = outlier_bounds(df_cagr["cagr"])
        mc1, mc2, mc3, mc4 = st.columns(4)
        mc1.metric("Restaurants with CAGR", len(df_cagr))
        mc2.metric("Mean CAGR", "{:.1%}".format(mu_c))
        mc3.metric("Median CAGR", "{:.1%}".format(df_cagr["cagr"].median()))
        n_outliers_cagr = df_cagr[cagr_flag].sum() if cagr_flag in df_cagr.columns else 0
        mc4.metric("Outliers", int(n_outliers_cagr))

        st.markdown("---")
        col_cbox, col_cbar = st.columns(2)

        with col_cbox:
            fig_cbox = px.box(
                df_cagr,
                x="region",
                y="cagr",
                color="ownership",
                points="all",
                hover_name="name",
                color_discrete_map=OWNERSHIP_COLORS,
                title="CAGR Distribution by Region",
                labels={"cagr": "CAGR"},
            )
            fig_cbox.update_yaxes(tickformat=".0%")
            fig_cbox.add_hline(y=hi_c, line_dash="dash", line_color="red",
                               annotation_text="Upper ({:.0%})".format(hi_c))
            fig_cbox.add_hline(y=lo_c, line_dash="dash", line_color="orange",
                               annotation_text="Lower ({:.0%})".format(lo_c))
            fig_cbox.update_layout(xaxis_tickangle=-45, height=500)
            st.plotly_chart(fig_cbox, use_container_width=True)

        with col_cbar:
            df_cagr_sorted = df_cagr.sort_values("cagr", ascending=True).copy()
            df_cagr_sorted["is_outlier"] = df_cagr_sorted[cagr_flag].fillna(False)
            df_cagr_sorted["color"] = df_cagr_sorted["is_outlier"].map(
                {True: "Outlier", False: "Normal"}
            )
            fig_cbar = px.bar(
                df_cagr_sorted,
                x="cagr",
                y="name",
                orientation="h",
                color="color",
                color_discrete_map={"Outlier": "#C00000", "Normal": "#4472C4"},
                hover_data=["region", "ownership", "first_year"],
                title="CAGR by Restaurant (ranked)",
                labels={"cagr": "CAGR", "name": "Restaurant"},
            )
            fig_cbar.update_xaxes(tickformat=".0%")
            fig_cbar.update_layout(
                height=max(450, len(df_cagr_sorted) * 16),
                showlegend=True,
                yaxis=dict(dtick=1),
            )
            st.plotly_chart(fig_cbar, use_container_width=True)

        # Outlier table
        outliers_cagr = df_cagr[df_cagr[cagr_flag] == True] if cagr_flag in df_cagr.columns else pd.DataFrame()
        if len(outliers_cagr) > 0:
            st.subheader("Flagged CAGR Outliers ({})".format(outlier_scope))
            disp_c = outliers_cagr[["name", "region", "ownership", "first_year", "cagr", "cagr_zscore"]].copy()
            disp_c.columns = ["Restaurant", "Region", "Ownership", "First Year", "CAGR", "Z-Score (σ)"]
            disp_c = disp_c.sort_values("Z-Score (σ)", key=abs, ascending=False)
            st.dataframe(
                disp_c.style.format({"CAGR": "{:.1%}", "Z-Score (σ)": "{:.2f}"}),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.success("No CAGR outliers flagged.")


# ──────────────────────────────────────────────
# TAB 4 — INDEXED REVENUE
# ──────────────────────────────────────────────

with tab4:
    st.header("Indexed Revenue Analysis")
    st.caption("Base = 100 at each restaurant's first year of revenue.")

    # Determine the last indexed year with outlier flag for the FY25A index
    idx_fy25_flag = "idx_FY25A" + scope_suffix

    # ── Multi-line chart ──
    # Reshape to long format for plotting
    idx_cols = ["idx_" + fy for fy in FY_LABELS]
    id_cols = ["name", "region", "ownership"]

    df_idx_wide = df_f[id_cols + idx_cols].copy()
    # Determine if any indexed year is an outlier
    df_idx_wide["is_outlier"] = False
    for ic in idx_cols:
        fc = ic + scope_suffix
        if fc in df_f.columns:
            df_idx_wide["is_outlier"] = df_idx_wide["is_outlier"] | df_f[fc].fillna(False)

    fig_lines = go.Figure()
    for _, row in df_idx_wide.iterrows():
        vals = [row[ic] for ic in idx_cols]
        is_out = row["is_outlier"]
        fig_lines.add_trace(go.Scatter(
            x=FY_LABELS,
            y=vals,
            mode="lines+markers",
            name=row["name"],
            opacity=1.0 if is_out else 0.2,
            line=dict(
                color="#C00000" if is_out else "#4472C4",
                width=2.5 if is_out else 1,
            ),
            hovertemplate="<b>{}</b><br>".format(row["name"])
                + "%{x}: %{y:.1f}<extra></extra>",
            showlegend=is_out,
        ))
    fig_lines.add_hline(y=100, line_dash="dot", line_color="grey",
                        annotation_text="Base = 100")
    fig_lines.update_layout(
        title="Indexed Revenue Trajectories (outliers highlighted)",
        yaxis_title="Indexed Revenue",
        xaxis_title="Fiscal Year",
        height=550,
    )
    st.plotly_chart(fig_lines, use_container_width=True)

    # ── Box plots per year ──
    idx_long = df_f[id_cols + idx_cols].melt(
        id_vars=id_cols, var_name="year", value_name="indexed"
    )
    idx_long["year"] = idx_long["year"].str.replace("idx_", "")
    idx_long = idx_long.dropna(subset=["indexed"])

    fig_idx_box = px.box(
        idx_long,
        x="year",
        y="indexed",
        color="ownership",
        points="all",
        hover_name="name",
        color_discrete_map=OWNERSHIP_COLORS,
        title="Indexed Revenue Distribution by Year",
        labels={"indexed": "Indexed Value", "year": "Fiscal Year"},
    )
    fig_idx_box.add_hline(y=100, line_dash="dot", line_color="grey")
    fig_idx_box.update_layout(height=450)
    st.plotly_chart(fig_idx_box, use_container_width=True)

    # ── Declining restaurants table ──
    st.subheader("Restaurants with FY25A Index < 90 (Revenue Decline)")
    df_decline = df_f[df_f["idx_FY25A"].notna() & (df_f["idx_FY25A"] < 90)].copy()
    if len(df_decline) > 0:
        disp_decline = df_decline[["name", "region", "ownership", "first_year",
                                    "idx_FY25A", "FY25A"]].copy()
        disp_decline.columns = ["Restaurant", "Region", "Ownership", "First Year",
                                "FY25A Index", "FY25A Revenue (€k)"]
        disp_decline = disp_decline.sort_values("FY25A Index")
        st.dataframe(
            disp_decline.style.format({
                "FY25A Index": "{:.1f}",
                "FY25A Revenue (€k)": "{:,.0f}",
            }),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.success("No restaurants with declining indexed revenue.")


# ──────────────────────────────────────────────
# TAB 5 — LFL ANALYSIS
# ──────────────────────────────────────────────

with tab5:
    st.header("Like-for-Like (LFL) Analysis")
    st.caption(
        "LFL metrics only include restaurants active in both the comparison period. "
        "Cohort size is shown on each chart."
    )

    # Filter LFL to selected regions + All Regions
    lfl_regions = ["All Regions"] + [r for r in sorted(df_lfl["region"].unique()) if r != "All Regions"]
    compare_regions = st.multiselect(
        "Compare regions",
        options=lfl_regions,
        default=["All Regions"] + selected_regions[:5] if len(selected_regions) <= 5 else ["All Regions"],
    )
    df_lfl_f = df_lfl[df_lfl["region"].isin(compare_regions)].copy()

    if len(df_lfl_f) == 0:
        st.warning("No LFL data for the selected regions.")
    else:
        # ── LFL YoY grouped bar ──
        lfl_yoy_cols = ["lfl_yoy_" + l for l in YOY_LABELS]
        lfl_yoy_long = df_lfl_f[["region"] + lfl_yoy_cols].melt(
            id_vars=["region"], var_name="period", value_name="lfl_yoy"
        )
        lfl_yoy_long["period"] = lfl_yoy_long["period"].str.replace("lfl_yoy_", "")
        lfl_yoy_long = lfl_yoy_long.dropna(subset=["lfl_yoy"])

        fig_lfl_yoy = px.bar(
            lfl_yoy_long,
            x="period",
            y="lfl_yoy",
            color="region",
            barmode="group",
            title="LFL YoY Growth by Region",
            labels={"lfl_yoy": "LFL YoY Growth %", "period": "Period"},
        )
        fig_lfl_yoy.update_yaxes(tickformat=".0%")
        fig_lfl_yoy.update_layout(height=450)
        st.plotly_chart(fig_lfl_yoy, use_container_width=True)

        col_lfl1, col_lfl2 = st.columns(2)

        with col_lfl1:
            # ── LFL CAGR bar ──
            df_lfl_cagr = df_lfl_f[df_lfl_f["lfl_cagr"].notna()].sort_values("lfl_cagr", ascending=True)
            fig_lfl_cagr = px.bar(
                df_lfl_cagr,
                x="lfl_cagr",
                y="region",
                orientation="h",
                color_discrete_sequence=["#4472C4"],
                hover_data=["lfl_cagr_cohort"],
                title="LFL CAGR by Region",
                labels={"lfl_cagr": "LFL CAGR", "region": "Region"},
            )
            fig_lfl_cagr.update_xaxes(tickformat=".0%")
            fig_lfl_cagr.update_layout(height=400)
            st.plotly_chart(fig_lfl_cagr, use_container_width=True)

        with col_lfl2:
            # ── LFL Indexed line chart ──
            lfl_idx_cols = ["lfl_idx_" + fy for fy in FY_LABELS]
            lfl_idx_long = df_lfl_f[["region"] + lfl_idx_cols].melt(
                id_vars=["region"], var_name="year", value_name="lfl_indexed"
            )
            lfl_idx_long["year"] = lfl_idx_long["year"].str.replace("lfl_idx_", "")
            lfl_idx_long = lfl_idx_long.dropna(subset=["lfl_indexed"])

            fig_lfl_idx = px.line(
                lfl_idx_long,
                x="year",
                y="lfl_indexed",
                color="region",
                markers=True,
                title="LFL Indexed Revenue by Region",
                labels={"lfl_indexed": "Indexed (Base=100)", "year": "Fiscal Year"},
            )
            fig_lfl_idx.add_hline(y=100, line_dash="dot", line_color="grey")
            fig_lfl_idx.update_layout(height=400)
            st.plotly_chart(fig_lfl_idx, use_container_width=True)

        # ── Full LFL data table ──
        st.subheader("LFL Data Table")
        display_lfl = df_lfl_f.copy()
        display_lfl = display_lfl.rename(columns={
            "region": "Region",
            "n_restaurants": "# Restaurants",
            "lfl_cagr": "LFL CAGR",
            "lfl_cagr_cohort": "CAGR Cohort",
        })
        for l in YOY_LABELS:
            display_lfl = display_lfl.rename(columns={
                "lfl_yoy_" + l: "LFL YoY " + l,
                "lfl_cohort_" + l: "Cohort " + l,
            })
        for fy in FY_LABELS:
            display_lfl = display_lfl.rename(columns={
                "lfl_idx_" + fy: "LFL Idx " + fy,
            })

        # Select display columns
        disp_cols = (
            ["Region", "# Restaurants"]
            + ["LFL YoY " + l for l in YOY_LABELS]
            + ["LFL CAGR"]
            + ["LFL Idx " + fy for fy in FY_LABELS]
        )
        disp_cols = [c for c in disp_cols if c in display_lfl.columns]

        fmt = {}
        for l in YOY_LABELS:
            col_n = "LFL YoY " + l
            if col_n in display_lfl.columns:
                fmt[col_n] = "{:.1%}"
        if "LFL CAGR" in display_lfl.columns:
            fmt["LFL CAGR"] = "{:.1%}"
        for fy in FY_LABELS:
            col_n = "LFL Idx " + fy
            if col_n in display_lfl.columns:
                fmt[col_n] = "{:.1f}"

        st.dataframe(
            display_lfl[disp_cols].style.format(fmt, na_rep="—"),
            use_container_width=True,
            hide_index=True,
        )
