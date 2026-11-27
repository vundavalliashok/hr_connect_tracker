import streamlit as st
import pandas as pd
from database import init_db, import_tracker, load_records, dashboard_metrics, get_sources, export_records


# =====================================
# HR TRACKER - STATUS COLOR PALETTE
# =====================================

STATUS_COLORS = {
    "New": "#3498DB",
    "Contacted": "#9B59B6",
    "Interested": "#27AE60",
    "Not Interested": "#E74C3C",
    "Assessment Sent": "#F39C12",
    "Assessment Received": "#16A085",
    "Interview Scheduled": "#2E86C1",
    "Selected": "#1E8449",
    "Rejected": "#922B21",
    "On Hold": "#7F8C8D",
    "No Response": "#BDC3C7",
}

DEFAULT_STATUS_COLOR = "#95A5A6"


st.set_page_config(page_title="HR Applicant Tracker", page_icon="👥", layout="wide")
init_db()

st.title("👥 HR Applicant & Interview Tracker")
st.caption("Track applicants across sourcing channels, cold calls, assessments and video interviews.")

with st.sidebar:
    st.header("Navigation")
    page = st.radio("Open", ["Dashboard", "Applicant Tracker", "Import / Sync Excel", "Reports"])
    st.divider()
    st.caption("Workbook structure: HR_Tracker.xlsx")
    st.caption("Local SQLite database")

if page == "Dashboard":
    st.subheader("Recruitment pipeline")
    m = dashboard_metrics()
    cols = st.columns(5)
    cols[0].metric("Applicants", m["total"])
    cols[1].metric("Cold calls logged", m["calls"])
    cols[2].metric("LR assessments sent", m["lr_sent"])
    cols[3].metric("Video interviews", m["interviews"])
    cols[4].metric("Follow-ups", m["followups"])

    left, right = st.columns([1.2, 1])
    with left:
        st.markdown("#### Applicant status")
        if m["status_counts"]:
            status_df = pd.DataFrame(list(m["status_counts"].items()), columns=["Status", "Applicants"]).set_index("Status")
            st.bar_chart(status_df)
        else:
            st.info("Import your HR_Tracker.xlsx workbook to populate the dashboard.")
    with right:
        st.markdown("#### Sourcing channels")
        if m["source_counts"]:
            source_df = pd.DataFrame(list(m["source_counts"].items()), columns=["Source", "Applicants"]).set_index("Source")
            st.bar_chart(source_df)
        else:
            st.info("No source data yet.")

    st.markdown("#### Recent applicants")
    df = load_records()
    if df.empty:
        st.info("No applicants imported yet.")
    else:
        st.dataframe(df.head(15), use_container_width=True, hide_index=True)

elif page == "Applicant Tracker":
    st.subheader("Search and filter applicants")
    df = load_records()
    if df.empty:
        st.info("Import your Excel workbook to get started.")
    else:
        a, b, c = st.columns(3)
        search = a.text_input("Search name, phone, email or interviewer")
        sources = ["All"] + sorted(df["Source"].dropna().unique().tolist())
        source = b.selectbox("Source sheet", sources)
        statuses = ["All"] + sorted(df["Status"].dropna().astype(str).unique().tolist())
        status = c.selectbox("Applicant status", statuses)
        filtered = df.copy()
        if search:
            mask = filtered.astype(str).apply(lambda col: col.str.contains(search, case=False, na=False)).any(axis=1)
            filtered = filtered[mask]
        if source != "All":
            filtered = filtered[filtered["Source"] == source]
        if status != "All":
            filtered = filtered[filtered["Status"].astype(str) == status]
        st.caption(f"{len(filtered)} applicant(s)")
        st.dataframe(filtered, use_container_width=True, hide_index=True)
        st.download_button("Download filtered applicants (CSV)", filtered.to_csv(index=False).encode("utf-8-sig"),
                           "filtered_applicants.csv", "text/csv")

elif page == "Import / Sync Excel":
    st.subheader("Import your existing HR_Tracker.xlsx")
    st.write("This app uses the same five worksheets and column headings as your workbook: Applicants, Unstop, EMAIL, SABUR and LinkedIn.")
    st.info("Importing again updates matching applicants from the same source sheet and adds new applicants. Existing records from other source sheets remain separate.")
    uploaded = st.file_uploader("Upload HR_Tracker.xlsx or another workbook with the same layout", type=["xlsx"])
    if uploaded:
        try:
            sheets = pd.read_excel(uploaded, sheet_name=None, dtype=object, engine="openpyxl")
            expected = ["Applicants", "Unstop", "EMAIL", "SABUR", "LinkedIn"]
            present = [s for s in sheets if s in expected]
            if not present:
                st.error("No recognized worksheet found. Expected one or more of: " + ", ".join(expected))
            else:
                st.success(f"Recognized {len(present)} worksheet(s): {', '.join(present)}")
                for name in present:
                    st.markdown(f"**{name}** — {len(sheets[name].dropna(how='all'))} row(s)")
                    st.dataframe(sheets[name].head(5), use_container_width=True, hide_index=True)
                uploaded.seek(0)
                if st.button("Import / update applicants", type="primary"):
                    result = import_tracker(uploaded)
                    st.success(f"Sync complete: {result['added']} new, {result['updated']} updated, {result['skipped']} blank rows skipped.")
                    st.dataframe(pd.DataFrame(result["details"]), use_container_width=True, hide_index=True)
        except Exception as e:
            st.error(f"Unable to read workbook: {e}")

    st.markdown("---")
    st.markdown("#### Download the matching Excel template")
    with open("HR_Tracker.xlsx", "rb") as f:
        st.download_button("Download HR_Tracker.xlsx template", f, "HR_Tracker.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

else:
    st.subheader("Recruitment reports")
    df = load_records()
    if df.empty:
        st.info("Import your workbook to generate reports.")
    else:
        a, b = st.columns(2)
        with a:
            st.markdown("#### Applicants by source")
            st.bar_chart(df.groupby("Source").size())
        with b:
            st.markdown("#### Applicants by status")
            counts = df["Status"].fillna("Not set").value_counts()
            st.bar_chart(counts)
        st.markdown("#### Full export")
        st.download_button("Download all applicants (CSV)", df.to_csv(index=False).encode("utf-8-sig"),
                           "hr_applicants_export.csv", "text/csv")
