"""
╔══════════════════════════════════════════════════════════════════╗
║          DataForge — Advanced Data Cleansing & Filtering Tool    ║
║          Built with Streamlit + Pandas                           ║
╚══════════════════════════════════════════════════════════════════╝

Run with:
    pip install streamlit pandas openpyxl xlsxwriter
    streamlit run data_cleaner_app.py
"""

import io
import re
import streamlit as st
import pandas as pd
import numpy as np

# ─────────────────────────────────────────────
#  PAGE CONFIG  (must be first Streamlit call)
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="DataForge",
    page_icon="⚙️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────
#  CUSTOM CSS  — dark industrial theme
# ─────────────────────────────────────────────
st.markdown("""
<style>
/* ── Google Fonts ── */
@import url('https://fonts.googleapis.com/css2?family=Space+Mono:wght@400;700&family=DM+Sans:wght@300;400;600&display=swap');

/* ── Root palette ── */
:root {
    --bg:        #0d0f12;
    --surface:   #161a20;
    --border:    #2a2f38;
    --accent:    #00e5a0;
    --accent2:   #ff6b35;
    --text:      #e4e8f0;
    --muted:     #6b7280;
    --danger:    #ff4757;
    --info:      #3b9eff;
}

/* ── Global resets ── */
html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
    color: var(--text);
    background-color: var(--bg);
}

/* ── App container ── */
.stApp { background-color: var(--bg); }

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: var(--surface);
    border-right: 1px solid var(--border);
}
[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    font-family: 'Space Mono', monospace;
    color: var(--accent);
    letter-spacing: -0.5px;
}

/* ── Metric cards ── */
[data-testid="stMetric"] {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 14px 18px;
}
[data-testid="stMetricLabel"] { color: var(--muted) !important; font-size: 0.78rem; }
[data-testid="stMetricValue"] { color: var(--accent) !important; font-family: 'Space Mono', monospace; }

/* ── Buttons ── */
.stButton > button {
    background: transparent;
    border: 1px solid var(--accent);
    color: var(--accent);
    font-family: 'Space Mono', monospace;
    font-size: 0.82rem;
    border-radius: 6px;
    padding: 8px 16px;
    transition: all 0.2s ease;
}
.stButton > button:hover {
    background: var(--accent);
    color: var(--bg);
    box-shadow: 0 0 16px rgba(0,229,160,0.35);
}

/* ── Download buttons ── */
.stDownloadButton > button {
    background: var(--accent2);
    border: none;
    color: white;
    font-family: 'Space Mono', monospace;
    border-radius: 6px;
    font-size: 0.82rem;
    padding: 8px 16px;
    transition: all 0.2s ease;
}
.stDownloadButton > button:hover {
    opacity: 0.85;
    box-shadow: 0 0 16px rgba(255,107,53,0.4);
}

/* ── Expanders ── */
[data-testid="stExpander"] {
    border: 1px solid var(--border) !important;
    border-radius: 8px !important;
    background: var(--surface) !important;
}
[data-testid="stExpander"] summary {
    font-family: 'Space Mono', monospace;
    font-size: 0.88rem;
    color: var(--text) !important;
}

/* ── DataFrames ── */
[data-testid="stDataFrame"] { border: 1px solid var(--border); border-radius: 8px; }

/* ── Inputs, selects, sliders ── */
.stTextInput input, .stTextArea textarea, .stSelectbox select {
    background: var(--bg) !important;
    border: 1px solid var(--border) !important;
    color: var(--text) !important;
    border-radius: 6px !important;
}
.stSlider [data-baseweb="slider"] { color: var(--accent); }

/* ── Section headings ── */
h1 { font-family: 'Space Mono', monospace; color: var(--accent); }
h2 { font-family: 'Space Mono', monospace; color: var(--text); border-bottom: 1px solid var(--border); padding-bottom: 6px; }
h3 { font-family: 'DM Sans', sans-serif; color: var(--muted); font-weight: 600; font-size: 1rem; text-transform: uppercase; letter-spacing: 1px; }

/* ── Alerts ── */
.stSuccess { background: rgba(0,229,160,0.08) !important; border-left: 3px solid var(--accent) !important; }
.stWarning { background: rgba(255,107,53,0.08) !important; border-left: 3px solid var(--accent2) !important; }
.stError   { background: rgba(255,71,87,0.08)  !important; border-left: 3px solid var(--danger)  !important; }
.stInfo    { background: rgba(59,158,255,0.08) !important; border-left: 3px solid var(--info)    !important; }

/* ── Tag badge ── */
.badge {
    display: inline-block;
    background: rgba(0,229,160,0.12);
    color: var(--accent);
    font-family: 'Space Mono', monospace;
    font-size: 0.72rem;
    border-radius: 4px;
    padding: 2px 8px;
    margin: 2px;
    border: 1px solid rgba(0,229,160,0.25);
}
.badge-orange {
    background: rgba(255,107,53,0.12);
    color: var(--accent2);
    border-color: rgba(255,107,53,0.25);
}

/* ── Hero banner ── */
.hero {
    background: linear-gradient(135deg, #0d1117 0%, #161a20 50%, #0d1117 100%);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 28px 32px;
    margin-bottom: 24px;
    position: relative;
    overflow: hidden;
}
.hero::before {
    content: '';
    position: absolute;
    top: -60px; right: -60px;
    width: 220px; height: 220px;
    border-radius: 50%;
    background: radial-gradient(circle, rgba(0,229,160,0.07) 0%, transparent 70%);
}
.hero h1 { margin: 0; font-size: 2.2rem; letter-spacing: -1px; }
.hero p  { color: var(--muted); margin: 6px 0 0; font-size: 0.95rem; }

/* ── Divider ── */
hr { border-color: var(--border); }

/* ── Code blocks ── */
code { background: var(--surface) !important; color: var(--accent) !important; border-radius: 4px; padding: 2px 6px; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
#  SESSION STATE HELPERS
# ─────────────────────────────────────────────
def init_state():
    """Initialise session-state keys on first run."""
    defaults = {
        "df_original": None,   # raw upload
        "df_working": None,    # after all cleaning ops
        "df_filtered": None,   # after filter panel
        "filename": "",
        "history": [],         # log of applied operations
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()


# ─────────────────────────────────────────────
#  UTILITY FUNCTIONS
# ─────────────────────────────────────────────
def log(msg: str):
    """Append a step to the operations history."""
    st.session_state.history.append(msg)


def df_info(df: pd.DataFrame) -> dict:
    """Return quick shape / dtype / null info."""
    return {
        "rows": df.shape[0],
        "cols": df.shape[1],
        "nulls": int(df.isnull().sum().sum()),
        "duplicates": int(df.duplicated().sum()),
    }


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    """Serialise a DataFrame to an in-memory Excel file."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="CleanedData")
    return buf.getvalue()


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    """Serialise a DataFrame to CSV bytes."""
    return df.to_csv(index=False).encode("utf-8")


def numeric_cols(df):   return df.select_dtypes(include="number").columns.tolist()
def category_cols(df):  return df.select_dtypes(exclude="number").columns.tolist()


# ─────────────────────────────────────────────
#  SIDEBAR — File upload + Operations
# ─────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ DataForge")
    st.markdown("---")

    # ── File Upload ──────────────────────────
    st.markdown("### 📂 Load Dataset")
    uploaded = st.file_uploader(
        "CSV or Excel",
        type=["csv", "xlsx", "xls"],
        help="Upload a CSV or Excel file to begin."
    )

    if uploaded:
        try:
            name = uploaded.name
            if name.endswith(".csv"):
                df = pd.read_csv(uploaded)
            else:
                sheet_names = pd.ExcelFile(uploaded).sheet_names
                sheet = st.selectbox("Select sheet", sheet_names)
                df = pd.read_excel(uploaded, sheet_name=sheet)

            # Only reset if it's a new file
            if st.session_state.filename != name:
                st.session_state.df_original = df.copy()
                st.session_state.df_working  = df.copy()
                st.session_state.df_filtered = df.copy()
                st.session_state.filename    = name
                st.session_state.history     = [f"✅ Loaded **{name}** — {df.shape[0]} rows × {df.shape[1]} cols"]
                st.success(f"Loaded: {name}")
        except Exception as e:
            st.error(f"Could not read file: {e}")

    # Guard: nothing loaded yet
    if st.session_state.df_working is None:
        st.info("Upload a file to unlock all tools.")
        st.stop()

    df_w = st.session_state.df_working   # shorthand alias

    st.markdown("---")
    # ── Reset button ─────────────────────────
    if st.button("🔄 Reset to Original"):
        st.session_state.df_working  = st.session_state.df_original.copy()
        st.session_state.df_filtered = st.session_state.df_original.copy()
        st.session_state.history     = ["🔄 Reset to original data."]
        st.rerun()

    # ── Section: Handle Missing Values ───────
    st.markdown("### 🩹 Missing Values")
    na_col = st.selectbox("Column (or ALL)", ["— ALL —"] + df_w.columns.tolist(), key="na_col")
    na_action = st.radio("Action", ["Drop rows with NA", "Fill NA"], key="na_action", horizontal=True)

    if na_action == "Fill NA":
        fill_method = st.selectbox(
            "Fill with",
            ["Custom value", "Mean", "Median", "Mode", "Forward fill", "Backward fill"],
            key="fill_method"
        )
        custom_val = ""
        if fill_method == "Custom value":
            custom_val = st.text_input("Fill value", key="fill_val")

    if st.button("▶ Apply NA Operation"):
        target = df_w.columns.tolist() if na_col == "— ALL —" else [na_col]
        before = df_w.isnull().sum().sum()

        if na_action == "Drop rows with NA":
            st.session_state.df_working = df_w.dropna(subset=target).reset_index(drop=True)
            msg = f"🩹 Dropped rows with NA in {na_col}"
        else:
            tmp = df_w.copy()
            for col in target:
                if fill_method == "Mean" and pd.api.types.is_numeric_dtype(tmp[col]):
                    tmp[col].fillna(tmp[col].mean(), inplace=True)
                elif fill_method == "Median" and pd.api.types.is_numeric_dtype(tmp[col]):
                    tmp[col].fillna(tmp[col].median(), inplace=True)
                elif fill_method == "Mode":
                    tmp[col].fillna(tmp[col].mode()[0] if not tmp[col].mode().empty else np.nan, inplace=True)
                elif fill_method == "Forward fill":
                    tmp[col].fillna(method="ffill", inplace=True)
                elif fill_method == "Backward fill":
                    tmp[col].fillna(method="bfill", inplace=True)
                elif fill_method == "Custom value" and custom_val != "":
                    try:
                        # try numeric coercion first
                        tmp[col].fillna(float(custom_val) if pd.api.types.is_numeric_dtype(tmp[col]) else custom_val, inplace=True)
                    except ValueError:
                        tmp[col].fillna(custom_val, inplace=True)
            st.session_state.df_working = tmp
            msg = f"🩹 Filled NA in {na_col} using {fill_method}"

        after = st.session_state.df_working.isnull().sum().sum()
        log(f"{msg} (nulls: {before} → {after})")
        st.session_state.df_filtered = st.session_state.df_working.copy()
        st.rerun()

    st.markdown("---")

    # ── Section: Drop Column ─────────────────
    st.markdown("### 🗑️ Drop Column")
    drop_col = st.selectbox("Column to drop", df_w.columns.tolist(), key="drop_col_sel")
    if st.button("▶ Drop Column"):
        st.session_state.df_working = df_w.drop(columns=[drop_col])
        st.session_state.df_filtered = st.session_state.df_working.copy()
        log(f"🗑️ Dropped column **{drop_col}**")
        st.rerun()

    st.markdown("---")

    # ── Section: Merge Two Columns ───────────
    st.markdown("### 🔗 Merge Two Columns")
    cols_list = df_w.columns.tolist()
    merge_c1  = st.selectbox("Column 1", cols_list, key="mc1")
    merge_c2  = st.selectbox("Column 2", cols_list, index=min(1, len(cols_list)-1), key="mc2")
    merge_sep = st.text_input("Separator", value=" ", key="msep")
    merge_name= st.text_input("New column name", value="merged_col", key="mname")

    if st.button("▶ Merge Columns"):
        if merge_c1 == merge_c2:
            st.warning("Select two different columns.")
        else:
            tmp = df_w.copy()
            tmp[merge_name] = tmp[merge_c1].astype(str) + merge_sep + tmp[merge_c2].astype(str)
            st.session_state.df_working  = tmp
            st.session_state.df_filtered = tmp.copy()
            log(f"🔗 Merged **{merge_c1}** + **{merge_c2}** → **{merge_name}**")
            st.rerun()

    st.markdown("---")

    # ── Section: Create New Column ───────────
    st.markdown("### ➕ New Column (Expression)")
    new_col_name = st.text_input("New column name", value="new_col", key="ncname")
    st.caption("Use `df['col']` syntax. E.g. `df['price'] * df['qty']`")
    expr = st.text_area("Expression", value="", height=80, key="expr")

    if st.button("▶ Create Column"):
        if not new_col_name.strip():
            st.warning("Enter a column name.")
        elif not expr.strip():
            st.warning("Enter an expression.")
        else:
            try:
                tmp = df_w.copy()
                # Evaluate expression with df as local variable
                tmp[new_col_name] = eval(expr, {"df": tmp, "pd": pd, "np": np})  # noqa: S307
                st.session_state.df_working  = tmp
                st.session_state.df_filtered = tmp.copy()
                log(f"➕ Created column **{new_col_name}** = `{expr}`")
                st.success("Column created!")
                st.rerun()
            except Exception as e:
                st.error(f"Expression error: {e}")

    st.markdown("---")

    # ── Section: Drop Duplicates ─────────────
    st.markdown("### 🧹 Duplicates")
    if st.button("▶ Drop Duplicate Rows"):
        before = len(df_w)
        st.session_state.df_working  = df_w.drop_duplicates().reset_index(drop=True)
        st.session_state.df_filtered = st.session_state.df_working.copy()
        after = len(st.session_state.df_working)
        log(f"🧹 Dropped {before - after} duplicate rows")
        st.rerun()


# ─────────────────────────────────────────────
#  MAIN AREA
# ─────────────────────────────────────────────
df_w = st.session_state.df_working   # refresh alias after sidebar ops

# ── Hero banner ───────────────────────────────
st.markdown(f"""
<div class="hero">
  <h1>⚙️ DataForge</h1>
  <p>Advanced Data Cleansing · Statistical Analysis · Real-Time Filtering · Export</p>
</div>
""", unsafe_allow_html=True)

# ── Top KPI row ───────────────────────────────
info = df_info(df_w)
c1, c2, c3, c4 = st.columns(4)
c1.metric("Rows",       f"{info['rows']:,}")
c2.metric("Columns",    f"{info['cols']:,}")
c3.metric("Null Values",f"{info['nulls']:,}")
c4.metric("Duplicates", f"{info['duplicates']:,}")

st.markdown("---")

# ─── TAB LAYOUT ───────────────────────────────
tab_data, tab_stats, tab_filter, tab_export, tab_log = st.tabs([
    "🗂️  Data Preview",
    "📊  Statistics",
    "🔍  Filter & Query",
    "💾  Export",
    "📋  Operation Log",
])


# ══════════════════════════════════════════════
#  TAB 1 — DATA PREVIEW
# ══════════════════════════════════════════════
with tab_data:
    st.markdown("## Data Preview")

    col_left, col_right = st.columns([3, 1])
    with col_left:
        show_rows = st.slider("Rows to display", 5, min(500, len(df_w)), 20, key="prev_rows")
    with col_right:
        show_all = st.checkbox("Show all rows", key="show_all")

    display_df = df_w if show_all else df_w.head(show_rows)
    st.dataframe(display_df, use_container_width=True, height=420)

    # Column types breakdown
    with st.expander("🔍 Column Info & Data Types"):
        dtype_df = pd.DataFrame({
            "Column":    df_w.columns,
            "Dtype":     df_w.dtypes.astype(str).values,
            "Non-Null":  df_w.notnull().sum().values,
            "Null":      df_w.isnull().sum().values,
            "Null %":    (df_w.isnull().mean() * 100).round(2).astype(str) + " %",
            "Unique":    df_w.nunique().values,
        })
        st.dataframe(dtype_df, use_container_width=True, hide_index=True)

    # Column type badges
    st.markdown("**Numeric columns:**  " + "".join(
        f'<span class="badge">{c}</span>' for c in numeric_cols(df_w)
    ), unsafe_allow_html=True)
    st.markdown("**Categorical columns:**  " + "".join(
        f'<span class="badge badge-orange">{c}</span>' for c in category_cols(df_w)
    ), unsafe_allow_html=True)


# ══════════════════════════════════════════════
#  TAB 2 — STATISTICS
# ══════════════════════════════════════════════
with tab_stats:
    st.markdown("## Statistical Summary")

    num_cols = numeric_cols(df_w)

    if not num_cols:
        st.warning("No numeric columns found in the current dataset.")
    else:
        # ── Aggregate stats table ─────────────
        with st.expander("📐 Aggregate Statistics (all numeric)", expanded=True):
            agg_functions = {
                "Count":  "count",
                "Sum":    "sum",
                "Mean":   "mean",
                "Median": "median",
                "Mode":   lambda x: x.mode().iloc[0] if not x.mode().empty else np.nan,
                "Std Dev":"std",
                "Variance":"var",
                "Min":    "min",
                "Max":    "max",
                "Range":  lambda x: x.max() - x.min(),
                "Skewness":"skew",
                "Kurtosis": pd.Series.kurt,
            }
            stats_rows = {}
            for label, fn in agg_functions.items():
                try:
                    if callable(fn):
                        stats_rows[label] = df_w[num_cols].apply(fn)
                    else:
                        stats_rows[label] = df_w[num_cols].agg(fn)
                except Exception:
                    pass

            stats_df = pd.DataFrame(stats_rows).T
            stats_df.columns = num_cols
            st.dataframe(stats_df.style.format("{:.4g}"), use_container_width=True)

        # ── Per-column deep dive ──────────────
        st.markdown("### 🔬 Column Deep Dive")
        sel_col = st.selectbox("Select numeric column", num_cols, key="stat_col")
        series  = df_w[sel_col].dropna()

        sc1, sc2, sc3, sc4, sc5 = st.columns(5)
        sc1.metric("Sum",    f"{series.sum():,.4g}")
        sc2.metric("Mean",   f"{series.mean():,.4g}")
        sc3.metric("Median", f"{series.median():,.4g}")
        sc4.metric("Std Dev",f"{series.std():,.4g}")
        sc5.metric("Mode",   f"{series.mode().iloc[0] if not series.mode().empty else 'N/A':,.4g}")

        sc6, sc7, sc8, sc9, sc10 = st.columns(5)
        sc6.metric("Min",      f"{series.min():,.4g}")
        sc7.metric("Max",      f"{series.max():,.4g}")
        sc8.metric("Range",    f"{series.max()-series.min():,.4g}")
        sc9.metric("Skewness", f"{series.skew():.4f}")
        sc10.metric("Kurtosis",f"{series.kurt():.4f}")

        # ── Percentile breakdown ──────────────
        with st.expander("📊 Percentile Breakdown"):
            pct_vals = [1, 5, 10, 25, 50, 75, 90, 95, 99]
            pct_df = pd.DataFrame({
                "Percentile": [f"P{p}" for p in pct_vals],
                "Value":      [series.quantile(p/100) for p in pct_vals]
            })
            st.dataframe(pct_df.style.format({"Value": "{:.4g}"}), use_container_width=True, hide_index=True)

        # ── Value counts for categoricals ─────
        st.markdown("### 🏷️ Categorical Value Counts")
        cat_cols = category_cols(df_w)
        if cat_cols:
            cat_sel = st.selectbox("Select categorical column", cat_cols, key="cat_vc")
            vc = df_w[cat_sel].value_counts().reset_index()
            vc.columns = [cat_sel, "Count"]
            vc["Percent"] = (vc["Count"] / len(df_w) * 100).round(2).astype(str) + " %"
            st.dataframe(vc.head(50), use_container_width=True, hide_index=True)
        else:
            st.info("No categorical columns in current dataset.")

        # ── Correlation matrix ────────────────
        if len(num_cols) > 1:
            with st.expander("🔗 Correlation Matrix"):
                corr = df_w[num_cols].corr().round(3)
                st.dataframe(
                    corr.style.background_gradient(cmap="RdYlGn", vmin=-1, vmax=1).format("{:.3f}"),
                    use_container_width=True
                )


# ══════════════════════════════════════════════
#  TAB 3 — FILTER & QUERY
# ══════════════════════════════════════════════
with tab_filter:
    st.markdown("## Filter & Query")
    st.caption("Filters apply on top of the cleaned working dataset and update the preview in real time.")

    df_filtered = df_w.copy()

    # ── Numeric sliders ───────────────────────
    num_cols = numeric_cols(df_w)
    if num_cols:
        st.markdown("### 🔢 Numeric Filters")
        filter_cols = st.multiselect(
            "Choose numeric columns to filter",
            num_cols,
            key="num_filter_cols"
        )
        for col in filter_cols:
            col_min = float(df_w[col].min())
            col_max = float(df_w[col].max())
            if col_min == col_max:
                st.markdown(f"**{col}** — constant value `{col_min}`")
                continue
            lo, hi = st.slider(
                f"**{col}** range",
                min_value=col_min,
                max_value=col_max,
                value=(col_min, col_max),
                key=f"slider_{col}",
                format="%.4g"
            )
            df_filtered = df_filtered[(df_filtered[col] >= lo) & (df_filtered[col] <= hi)]

    # ── Categorical multiselect ───────────────
    cat_cols = category_cols(df_w)
    if cat_cols:
        st.markdown("### 🏷️ Categorical Filters")
        cat_filter_cols = st.multiselect(
            "Choose categorical columns to filter",
            cat_cols,
            key="cat_filter_cols"
        )
        for col in cat_filter_cols:
            unique_vals = sorted(df_w[col].dropna().unique().tolist())
            selected = st.multiselect(
                f"**{col}** — include values",
                unique_vals,
                default=unique_vals,
                key=f"ms_{col}"
            )
            if selected:
                df_filtered = df_filtered[df_filtered[col].isin(selected)]

    # ── Free-text query ───────────────────────
    st.markdown("### 🔎 Pandas Query Expression")
    st.caption("E.g. `age > 30 and salary < 80000` or `city == 'London'`")
    query_str = st.text_input("Query string", value="", key="query_str")
    if query_str.strip():
        try:
            df_filtered = df_filtered.query(query_str)
            st.success(f"Query matched **{len(df_filtered):,}** rows.")
        except Exception as e:
            st.error(f"Query error: {e}")

    # ── Result summary ────────────────────────
    st.markdown("---")
    fc1, fc2, fc3 = st.columns(3)
    fc1.metric("Filtered Rows",   f"{len(df_filtered):,}")
    fc2.metric("Original Rows",   f"{len(df_w):,}")
    fc3.metric("Rows Excluded",   f"{len(df_w) - len(df_filtered):,}")

    # Save filtered result to session state
    st.session_state.df_filtered = df_filtered.copy()

    # Preview
    st.dataframe(df_filtered.head(200), use_container_width=True, height=380)

    # ── Apply filter to working set ───────────
    if st.button("✅ Promote Filtered Data as Working Dataset"):
        st.session_state.df_working  = df_filtered.copy()
        st.session_state.df_filtered = df_filtered.copy()
        log(f"🔍 Promoted filtered dataset ({len(df_filtered):,} rows) as working set")
        st.success("Working dataset updated!")
        st.rerun()


# ══════════════════════════════════════════════
#  TAB 4 — EXPORT
# ══════════════════════════════════════════════
with tab_export:
    st.markdown("## Export Dataset")

    export_choice = st.radio(
        "Which dataset to export?",
        ["Working (cleaned) dataset", "Filtered dataset"],
        horizontal=True,
        key="export_choice"
    )

    export_df = (
        st.session_state.df_filtered
        if export_choice == "Filtered dataset"
        else st.session_state.df_working
    )

    st.info(f"Ready to export **{len(export_df):,} rows × {export_df.shape[1]} cols**")
    st.dataframe(export_df.head(10), use_container_width=True)

    base_name = re.sub(r"\.(csv|xlsx|xls)$", "", st.session_state.filename, flags=re.I)

    ec1, ec2 = st.columns(2)

    with ec1:
        st.markdown("#### 📄 CSV Export")
        csv_bytes = to_csv_bytes(export_df)
        st.download_button(
            label="⬇️ Download as CSV",
            data=csv_bytes,
            file_name=f"{base_name}_cleaned.csv",
            mime="text/csv",
            key="dl_csv"
        )
        st.caption(f"Size: ~{len(csv_bytes)/1024:.1f} KB")

    with ec2:
        st.markdown("#### 📊 Excel Export")
        xlsx_bytes = to_excel_bytes(export_df)
        st.download_button(
            label="⬇️ Download as Excel",
            data=xlsx_bytes,
            file_name=f"{base_name}_cleaned.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_xlsx"
        )
        st.caption(f"Size: ~{len(xlsx_bytes)/1024:.1f} KB")


# ══════════════════════════════════════════════
#  TAB 5 — OPERATION LOG
# ══════════════════════════════════════════════
with tab_log:
    st.markdown("## Operations History")
    if st.session_state.history:
        for i, entry in enumerate(reversed(st.session_state.history), 1):
            st.markdown(f"`{len(st.session_state.history) - i + 1:02d}` {entry}")
    else:
        st.info("No operations recorded yet.")

    if st.button("🗑️ Clear Log"):
        st.session_state.history = []
        st.rerun()
