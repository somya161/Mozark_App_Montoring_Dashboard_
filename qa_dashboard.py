import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import warnings
warnings.filterwarnings("ignore")

st.set_page_config(
    page_title="QA Test Dashboard",
    layout="wide",
    page_icon="🧪",
    initial_sidebar_state="expanded"
)

# ──────────────────────────────────────────────
# TENANT COLUMN MAPPINGS
# canonical_name → actual column name in tenant file
# GPay columns confirmed from Gpay21Apr.csv
# Update PhonePe / JioHotstar once those files are shared.
# ──────────────────────────────────────────────
TENANT_COLUMN_MAP = {
    "GPay": {
        "test_status":      "test_status",
        "kpi_status":       "kpi_status",
        "start_date":       "test_start_date_time",
        "test_case_name":   "test_case_name",
        "device_location":  "device_location",
        "device_platform":  "device_platform",
        "device_model":     "device_model",
        "kpi_name":         "kpi_name",
        "kpi_value":        "kpi_value",
        "test_id":          "test_id",
    },
    "PhonePe": {
        # Update these once PhonePe file is shared
        "test_status":      "Test_Status",
        "kpi_status":       "KPI_Status",
        "start_date":       "Start_Date",
        "test_case_name":   "TestCase_Name",
        "device_location":  "Location",
        "device_platform":  "Platform",
        "device_model":     "Device_Model",
        "kpi_name":         "KPI_Name",
        "kpi_value":        "KPI_Value",
        "test_id":          "Test_ID",
    },
    "JioHotstar": {
        # Update these once JioHotstar file is shared
        "test_status":      "testStatus",
        "kpi_status":       "kpiStatus",
        "start_date":       "startDate",
        "test_case_name":   "testCaseName",
        "device_location":  "deviceLocation",
        "device_platform":  "devicePlatform",
        "device_model":     "deviceModel",
        "kpi_name":         "kpiName",
        "kpi_value":        "kpiValue",
        "test_id":          "testId",
    },
}

CANONICAL_COLS = list(next(iter(TENANT_COLUMN_MAP.values())).keys())

# ──────────────────────────────────────────────
# STATUS NORMALIZATION
# ──────────────────────────────────────────────
PASS_VALS  = {"pass", "passed", "completed"}
FAIL_VALS  = {"fail", "failed"}
ABORT_VALS = {"abort", "aborted"}

def norm_status(s: str) -> str:
    sl = str(s).strip().lower()
    if sl in PASS_VALS:  return "Pass"
    if sl in FAIL_VALS:  return "Fail"
    if sl in ABORT_VALS: return "Aborted"
    return str(s).strip()

# ──────────────────────────────────────────────
# STYLING
# ──────────────────────────────────────────────
st.markdown("""
<style>
    .main-title {
        font-size: 2rem; font-weight: 700;
        background: linear-gradient(90deg, #4F8EF7, #A259FF);
        -webkit-background-clip: text; -webkit-text-fill-color: transparent;
        margin-bottom: 0.2rem;
    }
    .kpi-card {
        border-radius: 12px; padding: 18px 20px;
        text-align: center; color: white;
        box-shadow: 0 4px 15px rgba(0,0,0,0.15);
        margin-bottom: 8px;
    }
    .kpi-value { font-size: 2.4rem; font-weight: 800; line-height: 1.1; }
    .kpi-label { font-size: 0.82rem; opacity: 0.9; margin-top: 4px; }
    .section-header {
        font-size: 1.15rem; font-weight: 600; color: #4F8EF7;
        border-left: 4px solid #4F8EF7; padding-left: 10px;
        margin: 1.5rem 0 0.8rem 0;
    }
</style>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────────
# HELPERS
# ──────────────────────────────────────────────
def map_columns(df: pd.DataFrame, tenant: str):
    raw_to_canon = {v: k for k, v in TENANT_COLUMN_MAP[tenant].items()}
    rename = {raw: canon for raw, canon in raw_to_canon.items() if raw in df.columns}
    mapped = df.rename(columns=rename)
    missing = [c for c in CANONICAL_COLS if c not in mapped.columns]
    mapping_rows = [
        {
            "Canonical Column":   canon,
            "Tenant Raw Column":  raw,
            "Status": "✅ Mapped" if raw in df.columns else "⚠️ Not Found in File"
        }
        for canon, raw in TENANT_COLUMN_MAP[tenant].items()
    ]
    return mapped, mapping_rows, missing


def read_file(uploaded) -> pd.DataFrame:
    name = uploaded.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded, low_memory=False)
    return pd.read_excel(uploaded, engine="openpyxl")


def kpi_card(label: str, value, color: str):
    st.markdown(f"""
    <div class="kpi-card" style="background:{color};">
        <div class="kpi-value">{value:,}</div>
        <div class="kpi-label">{label}</div>
    </div>""", unsafe_allow_html=True)


def multiselect_filter(label, col, df):
    opts = sorted(df[col].dropna().astype(str).unique().tolist()) if col in df.columns else []
    return st.sidebar.multiselect(label, opts, default=opts)


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Data")
    return buf.getvalue()


# ──────────────────────────────────────────────
# SESSION STATE
# ──────────────────────────────────────────────
for key, default in [("df_raw", None), ("df_mapped", None),
                     ("tenant", None), ("ready", False)]:
    if key not in st.session_state:
        st.session_state[key] = default


# ══════════════════════════════════════════════
# STEP 1 — TENANT SELECTION
# ══════════════════════════════════════════════
st.markdown('<div class="main-title">🧪 QA Test Analytics Dashboard</div>', unsafe_allow_html=True)
st.caption("Multi-tenant test result explorer · GPay · PhonePe · JioHotstar")
st.markdown("---")

st.markdown("### Step 1 — Select Tenant")
tenant_icons = {"GPay": "💳", "PhonePe": "📲", "JioHotstar": "🎬"}
cols_t = st.columns([1, 1, 1, 3])
for i, tenant in enumerate(["GPay", "PhonePe", "JioHotstar"]):
    with cols_t[i]:
        active = st.session_state.tenant == tenant
        if st.button(f"{tenant_icons[tenant]} {tenant}", key=f"btn_{tenant}",
                     use_container_width=True,
                     type="primary" if active else "secondary"):
            st.session_state.tenant   = tenant
            st.session_state.df_raw   = None
            st.session_state.df_mapped = None
            st.session_state.ready    = False
            st.rerun()

if st.session_state.tenant:
    st.success(f"✅ Tenant selected: **{st.session_state.tenant}**")


# ══════════════════════════════════════════════
# STEP 2 — FILE UPLOAD + COLUMN MAPPING PREVIEW
# ══════════════════════════════════════════════
if st.session_state.tenant:
    st.markdown("---")
    st.markdown("### Step 2 — Upload File & Preview Column Mapping")

    uploaded = st.file_uploader(
        f"Upload file for **{st.session_state.tenant}** — Excel (.xlsx / .xls) or CSV (.csv)  ·  max 1 GB",
        type=["xlsx", "xls", "csv"],
        key="file_upload"
    )

    if uploaded:
        with st.spinner("Reading file…"):
            try:
                df_raw = read_file(uploaded)
                st.session_state.df_raw = df_raw
                df_mapped, mapping_rows, missing = map_columns(df_raw, st.session_state.tenant)
                # Normalise statuses
                for col in ["test_status", "kpi_status"]:
                    if col in df_mapped.columns:
                        df_mapped[col] = df_mapped[col].astype(str).apply(norm_status)
                # Coerce date
                if "start_date" in df_mapped.columns:
                    df_mapped["start_date"] = pd.to_datetime(df_mapped["start_date"], errors="coerce")
                st.session_state.df_mapped = df_mapped
                st.session_state.ready = True
            except Exception as e:
                st.error(f"❌ Failed to read file: {e}")
                st.stop()

    if st.session_state.df_raw is not None:
        df_raw    = st.session_state.df_raw
        df_mapped = st.session_state.df_mapped
        _, mapping_rows, missing = map_columns(df_raw, st.session_state.tenant)

        st.markdown('<div class="section-header">Column Mapping Preview</div>', unsafe_allow_html=True)
        st.dataframe(
            pd.DataFrame(mapping_rows),
            use_container_width=True, hide_index=True,
            column_config={
                "Status":             st.column_config.TextColumn(width="medium"),
                "Canonical Column":   st.column_config.TextColumn(width="medium"),
                "Tenant Raw Column":  st.column_config.TextColumn(width="medium"),
            }
        )
        if missing:
            st.warning(f"⚠️ Unmapped canonical columns: `{'`, `'.join(missing)}`  \n"
                       "Update `TENANT_COLUMN_MAP` at the top of the script.")

        st.markdown('<div class="section-header">Data Preview (first 5 rows)</div>', unsafe_allow_html=True)
        preview_cols = [c for c in CANONICAL_COLS if c in df_mapped.columns]
        st.dataframe(df_mapped[preview_cols].head(5), use_container_width=True, hide_index=True)
        ext = "CSV" if uploaded.name.lower().endswith(".csv") else "Excel"
        st.caption(f"📂 **{uploaded.name}** ({ext}) · {len(df_mapped):,} rows · {len(df_raw.columns)} columns")


# ══════════════════════════════════════════════
# STEPS 3-6 — FILTERS + VISUALS
# ══════════════════════════════════════════════
if st.session_state.ready and st.session_state.df_mapped is not None:
    df = st.session_state.df_mapped.copy()

    # ── Sidebar filters ──
    with st.sidebar:
        st.markdown("## 🔧 Filters")
        st.caption(f"Tenant: **{st.session_state.tenant}**")
        f_test_status = multiselect_filter("Test Status",      "test_status",     df)
        f_kpi_status  = multiselect_filter("KPI Status",       "kpi_status",      df)
        f_test_case   = multiselect_filter("Test Case Name",   "test_case_name",  df)
        f_location    = multiselect_filter("Device Location",  "device_location", df)
        f_platform    = multiselect_filter("Device Platform",  "device_platform", df)
        f_model       = multiselect_filter("Device Model",     "device_model",    df)

        date_range = None
        if "start_date" in df.columns and df["start_date"].notna().any():
            mn = df["start_date"].min().date()
            mx = df["start_date"].max().date()
            date_range = st.date_input("Date Range", value=(mn, mx), min_value=mn, max_value=mx)

    # Apply filters
    def fmask(col, vals):
        if col in df.columns and vals:
            return df[col].astype(str).isin([str(v) for v in vals])
        return pd.Series([True] * len(df))

    mask = (fmask("test_status",    f_test_status)
          & fmask("kpi_status",     f_kpi_status)
          & fmask("test_case_name", f_test_case)
          & fmask("device_location",f_location)
          & fmask("device_platform",f_platform)
          & fmask("device_model",   f_model))

    if date_range and len(date_range) == 2 and "start_date" in df.columns:
        mask &= ((df["start_date"].dt.date >= date_range[0]) &
                 (df["start_date"].dt.date <= date_range[1]))

    dff = df[mask].copy()

    st.markdown("---")
    st.caption(f"🔍 Showing **{len(dff):,}** of **{len(df):,}** rows after filters.")

    # ══════════════════════════════════════════════
    # STEP 4 — KPI CARDS + CHARTS
    # ══════════════════════════════════════════════
    st.markdown("### 📊 Step 4 — Overview KPIs")

    # Exclude E2E aggregator rows for KPI-level counting
    kpi_rows = dff[dff["kpi_name"].astype(str).str.upper() != "E2E"] if "kpi_name" in dff.columns else dff

    # Total tests = unique test_ids overall
    total_tests = dff["test_id"].nunique() if "test_id" in dff.columns else len(dff)

    # Pass / Fail / Aborted based on test_status, counted per unique test_id
    if "test_status" in dff.columns and "test_id" in dff.columns:
        # One row per test_id (take first occurrence — test_status is same for all rows of a test)
        test_level = dff.drop_duplicates(subset="test_id")[["test_id", "test_status"]]
        test_status_counts = test_level["test_status"].value_counts()
    else:
        test_status_counts = pd.Series(dtype=int)

    passed  = int(test_status_counts.get("Pass",      0))
    failed  = int(test_status_counts.get("Fail",      0))
    aborted = int(test_status_counts.get("Aborted",   0))

    c1, c2, c3, c4 = st.columns(4)
    with c1: kpi_card("Tests Run",     total_tests, "#4F8EF7")
    with c2: kpi_card("Tests Passed",  passed,      "#22c55e")
    with c3: kpi_card("Tests Failed",  failed,      "#ef4444")
    with c4: kpi_card("Tests Aborted", aborted,     "#f59e0b")

    # Charts
    st.markdown('<div class="section-header">Drill-down Breakdown</div>', unsafe_allow_html=True)
    ch1, ch2 = st.columns(2)

    with ch1:
        if "kpi_status" in kpi_rows.columns:
            ks = kpi_rows["kpi_status"].value_counts().reset_index()
            ks.columns = ["KPI Status", "Count"]
            fig = px.pie(ks, names="KPI Status", values="Count",
                         title="KPI Status Distribution",
                         color="KPI Status",
                         color_discrete_map={"Pass":"#22c55e","Fail":"#ef4444","Aborted":"#f59e0b"},
                         hole=0.45)
            fig.update_traces(textinfo="percent+label")
            fig.update_layout(margin=dict(t=40,b=0,l=0,r=0), showlegend=False)
            st.plotly_chart(fig, use_container_width=True)

    with ch2:
        if all(c in kpi_rows.columns for c in ["test_case_name","kpi_status"]):
            fail_j = (kpi_rows[kpi_rows["kpi_status"] == "Fail"]
                      .groupby("test_case_name").size()
                      .reset_index(name="Failures")
                      .sort_values("Failures", ascending=True)
                      .tail(10))
            fig2 = px.bar(fail_j, x="Failures", y="test_case_name",
                          orientation="h", title="Top 10 Journeys by Failures",
                          color="Failures", color_continuous_scale="Reds", text_auto=True)
            fig2.update_layout(margin=dict(t=40,b=0,l=0,r=0),
                               yaxis_title="", coloraxis_showscale=False)
            st.plotly_chart(fig2, use_container_width=True)

    if all(c in kpi_rows.columns for c in ["device_location","device_platform","kpi_status"]):
        st.markdown('<div class="section-header">Failures by Location & Platform</div>',
                    unsafe_allow_html=True)
        fail_loc = (kpi_rows[kpi_rows["kpi_status"] == "Fail"]
                    .groupby(["device_location","device_platform"]).size()
                    .reset_index(name="Failures"))
        fig3 = px.bar(fail_loc, x="device_location", y="Failures",
                      color="device_platform", barmode="group",
                      title="Failures by Location (grouped by Platform)", text_auto=True)
        fig3.update_layout(margin=dict(t=40,b=0,l=0,r=0))
        st.plotly_chart(fig3, use_container_width=True)

    # ══════════════════════════════════════════════
    # STEP 5 — PIVOT TABLE
    # ══════════════════════════════════════════════
    st.markdown("---")
    st.markdown("### 🔬 Step 5 — Pivot: Test Case × KPI × Location × Model")

    pivot_need = ["test_case_name","kpi_name","kpi_value","device_location","device_model"]
    pivot_ok   = all(c in dff.columns for c in pivot_need)

    if pivot_ok:
        piv_df = dff[dff["kpi_name"].astype(str).str.upper() != "E2E"].copy()
        try:
            pivot = pd.pivot_table(
                piv_df,
                values="kpi_value",
                index=["test_case_name","kpi_name"],
                columns=["device_location","device_model"],
                aggfunc="count",
                fill_value=0
            )
            pivot.columns = [f"{loc} | {mdl}" for loc, mdl in pivot.columns]
            pivot = pivot.reset_index()
            pivot.columns.name = None

            st.dataframe(pivot, use_container_width=True, hide_index=True)

            dl1, _ = st.columns([1,5])
            with dl1:
                st.download_button(
                    "⬇️ Download Pivot (Excel)",
                    to_excel_bytes(pivot),
                    file_name=f"{st.session_state.tenant}_pivot.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
        except Exception as e:
            st.warning(f"Could not build pivot: {e}")
    else:
        miss = [c for c in pivot_need if c not in dff.columns]
        st.info(f"Pivot needs these unmapped columns: `{'`, `'.join(miss)}`")

    # ══════════════════════════════════════════════
    # STEP 6 — FAILURE DETAILS + DOWNLOAD
    # ══════════════════════════════════════════════
    st.markdown("---")
    st.markdown("### 🚨 Step 6 — Failure Details")
    st.caption("KPI-level failures · User Journey · KPI Name · Test ID · downloadable for sharing.")

    fail_req = ["test_case_name","kpi_name","test_id"]
    fail_ok  = all(c in dff.columns for c in fail_req)

    if fail_ok:
        fail_mask = pd.Series([False] * len(dff))
        if "kpi_status" in dff.columns:
            fail_mask = ((dff["kpi_status"] == "Fail") &
                         (dff["kpi_name"].astype(str).str.upper() != "E2E"))
        elif "test_status" in dff.columns:
            fail_mask = dff["test_status"] == "Fail"

        optional = ["device_platform","device_location","device_model",
                    "kpi_value","kpi_status","test_status","start_date"]
        extra        = [c for c in optional if c in dff.columns]
        display_cols = fail_req + extra

        df_fail = dff[fail_mask][display_cols].drop_duplicates().reset_index(drop=True)

        if df_fail.empty:
            st.success("🎉 No KPI failures found with the current filters!")
        else:
            # Sunburst
            if all(c in df_fail.columns for c in ["device_platform","test_case_name","kpi_name"]):
                st.markdown('<div class="section-header">Failure Map — Platform → Journey → KPI</div>',
                            unsafe_allow_html=True)
                grp = (df_fail.groupby(["device_platform","test_case_name","kpi_name"])
                       .size().reset_index(name="Count"))
                fig_sun = px.sunburst(
                    grp, path=["device_platform","test_case_name","kpi_name"],
                    values="Count", color="Count",
                    color_continuous_scale="OrRd",
                    title="Click segments to drill in"
                )
                fig_sun.update_layout(margin=dict(t=40,b=0,l=0,r=0))
                st.plotly_chart(fig_sun, use_container_width=True)

            st.markdown('<div class="section-header">Detailed Failure Table</div>',
                        unsafe_allow_html=True)
            st.dataframe(
                df_fail,
                use_container_width=True, hide_index=True,
                column_config={
                    "test_case_name": st.column_config.TextColumn("User Journey"),
                    "kpi_name":       st.column_config.TextColumn("KPI Name"),
                    "test_id":        st.column_config.TextColumn("Test ID"),
                    "kpi_value":      st.column_config.NumberColumn("KPI Value", format="%.3f"),
                    "start_date":     st.column_config.DatetimeColumn("Start Date",
                                                                      format="DD MMM YYYY HH:mm"),
                }
            )
            st.markdown(f"**{len(df_fail):,}** failure records found.")

            dl1, dl2, _ = st.columns([1, 1, 4])
            with dl1:
                st.download_button(
                    "⬇️ Download Excel",
                    to_excel_bytes(df_fail),
                    file_name=f"{st.session_state.tenant}_failures.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary"
                )
            with dl2:
                st.download_button(
                    "⬇️ Download CSV",
                    df_fail.to_csv(index=False).encode("utf-8"),
                    file_name=f"{st.session_state.tenant}_failures.csv",
                    mime="text/csv"
                )

        # ── KPI Pass but Test Failed / Aborted ──────────────────────────────
        st.markdown('<div class="section-header">⚠️ KPI Passed but Test Failed / Aborted</div>',
                    unsafe_allow_html=True)
        st.caption("Rows where the individual KPI passed, but the overall test was marked Failed or Aborted.")

        anomaly_possible = all(c in dff.columns for c in ["kpi_status", "test_status"])
        if anomaly_possible:
            anomaly_mask = (
                (dff["kpi_status"] == "Pass") &
                (dff["test_status"].isin(["Fail", "Aborted"])) &
                (dff["kpi_name"].astype(str).str.upper() != "E2E")
            )
            anom_optional = ["device_platform", "device_location", "device_model",
                             "kpi_value", "test_status", "start_date"]
            anom_extra = [c for c in anom_optional if c in dff.columns]
            anom_cols  = ["test_case_name", "kpi_name", "test_id"] + anom_extra

            df_anom = (dff[anomaly_mask][[c for c in anom_cols if c in dff.columns]]
                       .drop_duplicates().reset_index(drop=True))

            if df_anom.empty:
                st.success("✅ No such records found with current filters.")
            else:
                st.dataframe(
                    df_anom,
                    use_container_width=True, hide_index=True,
                    column_config={
                        "test_case_name": st.column_config.TextColumn("User Journey"),
                        "kpi_name":       st.column_config.TextColumn("KPI Name"),
                        "test_id":        st.column_config.TextColumn("Test ID"),
                        "test_status":    st.column_config.TextColumn("Test Status"),
                        "kpi_value":      st.column_config.NumberColumn("KPI Value", format="%.3f"),
                        "start_date":     st.column_config.DatetimeColumn("Start Date",
                                                                          format="DD MMM YYYY HH:mm"),
                    }
                )
                st.markdown(f"**{len(df_anom):,}** records found.")

                adl1, adl2, _ = st.columns([1, 1, 4])
                with adl1:
                    st.download_button(
                        "⬇️ Download Excel",
                        to_excel_bytes(df_anom),
                        file_name=f"{st.session_state.tenant}_kpi_pass_test_fail.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                with adl2:
                    st.download_button(
                        "⬇️ Download CSV",
                        df_anom.to_csv(index=False).encode("utf-8"),
                        file_name=f"{st.session_state.tenant}_kpi_pass_test_fail.csv",
                        mime="text/csv"
                    )
        else:
            st.info("Both `kpi_status` and `test_status` columns are needed for this view.")

    else:
        miss = [c for c in fail_req if c not in dff.columns]
        st.info(f"Failure detail needs these unmapped columns: `{'`, `'.join(miss)}`")

else:
    if st.session_state.tenant is None:
        st.info("👆 Select a tenant above to get started.")
    elif not st.session_state.ready:
        st.info("👆 Upload a file (Excel or CSV) to proceed.")
