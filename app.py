# employee_attendance_app.py
# Streamlit app for attendance analytics with Excel upload (Date & Time punches)
# Cloud-ready (Streamlit Community Cloud). Includes charts, KPIs, and Excel export with row highlights.

import io
from datetime import datetime, date

import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Employee Attendance Tracker", layout="wide")
st.title("🕒 Employee Attendance Tracker")

# ----------------------------- Sidebar: Upload & Options -----------------------------
uploaded_file = st.sidebar.file_uploader("📂 Upload Excel File", type=["xlsx", "xls"])  # openpyxl/xlrd handled via engines

st.sidebar.markdown("---")
# Fiscal year controls (default: FY 2024-25)
fy_start_default = date(2024, 4, 1)
fy_start = st.sidebar.date_input("📅 Fiscal Year Start", value=fy_start_default)
# define FY end = start + 1 year - 1 day
try:
    fy_end = date(fy_start.year + 1, fy_start.month, fy_start.day) - pd.Timedelta(days=1)
except Exception:
    fy_end = date(fy_start.year + 1, 3, 31)  # sensible fallback

st.sidebar.write(f"**Period:** {fy_start.strftime('%d-%b-%Y')} → {fy_end.strftime('%d-%b-%Y')}")

# ----------------------------- Helper functions -----------------------------
REQUIRED_COLS = {"User Id", "Name", "Date", "Time"}

@st.cache_data(show_spinner=False)
def read_excel_df(file) -> pd.DataFrame:
    df = pd.read_excel(file)
    # Normalize columns for robust matching
    df.columns = [str(col).strip().title() for col in df.columns]
    return df


def compute_work_hours(punch_datetimes: list[datetime]) -> float:
    """Hours between first and last valid punch. 1 punch => 4.0 hrs (policy)."""
    times = [t for t in punch_datetimes if pd.notnull(t)]
    times.sort()
    if len(times) >= 2:
        return round((times[-1] - times[0]).total_seconds() / 3600, 2)
    if len(times) == 1:
        return 4.0
    return 0.0


def tag_attendance(present_days: int, avg_daily_hrs: float) -> str:
    if present_days >= 300 and avg_daily_hrs >= 9.6:
        return "🔥 Excellent"
    elif present_days >= 240 and avg_daily_hrs >= 8:
        return "✅ Good"
    else:
        return "⚠ Low"


def generate_excel(summary_df: pd.DataFrame) -> io.BytesIO:
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        summary_df.to_excel(writer, index=False, sheet_name="Summary")
        wb = writer.book
        ws = writer.sheets["Summary"]
        fmt_excellent = wb.add_format({"bg_color": "#d9ead3"})
        fmt_good = wb.add_format({"bg_color": "#fff2cc"})
        fmt_low = wb.add_format({"bg_color": "#f4cccc"})
        # Color data rows based on Status (row 0 is header)
        status_col_idx = summary_df.columns.get_loc("Status")
        for r in range(len(summary_df)):
            status = summary_df.iloc[r, status_col_idx]
            if status == "🔥 Excellent":
                ws.set_row(r + 1, cell_format=fmt_excellent)
            elif status == "✅ Good":
                ws.set_row(r + 1, cell_format=fmt_good)
            elif status == "⚠ Low":
                ws.set_row(r + 1, cell_format=fmt_low)
    out.seek(0)
    return out

# ----------------------------- Main processing -----------------------------
if not uploaded_file:
    st.info("Please upload an Excel file with columns: **User Id, Name, Date, Time**")
    st.stop()

# Read & validate
try:
    df = read_excel_df(uploaded_file)
except Exception as e:
    st.error(f"Failed to read Excel file: {e}")
    st.stop()

missing = REQUIRED_COLS - set(df.columns)
if missing:
    st.error("❌ Required columns missing: " + ", ".join(sorted(missing)))
    st.stop()

# Parse types
df["Date"] = pd.to_datetime(df["Date"], errors="coerce").dt.date
# Try strict HH:MM:SS first, fallback to flexible parsing
_time_strict = pd.to_datetime(df["Time"], format="%H:%M:%S", errors="coerce")
_time_flex = pd.to_datetime(df["Time"], errors="coerce")
_time_final = _time_strict.fillna(_time_flex)

# Combine date + time into full datetime for punch calculations
_df_ok = df.dropna(subset=["Date"]).copy()
_df_ok["Time"] = _time_final.dt.time
_df_ok["Datetime"] = _df_ok.apply(
    lambda r: datetime.combine(r["Date"], r["Time"]) if pd.notnull(r["Time"]) else pd.NaT,
    axis=1,
)

# Filter by FY period for all downstream analytics
mask_period = (pd.to_datetime(_df_ok["Date"]) >= pd.to_datetime(fy_start)) & (pd.to_datetime(_df_ok["Date"]) <= pd.to_datetime(fy_end))
_df_ok = _df_ok.loc[mask_period]

if _df_ok.empty:
    st.warning("No rows fall within the selected period. Adjust the fiscal year range.")
    st.stop()

# Group to daily punches per employee
punches = _df_ok.groupby(["User Id", "Name", "Date"], as_index=False)["Datetime"].apply(list)
# Compute daily work hours
punches["Work Hours"] = punches["Datetime"].apply(compute_work_hours)

# Summaries per employee
summary = (
    punches.groupby(["User Id", "Name"], as_index=False)["Work Hours"]
    .agg(Total_Hours="sum", Avg_Daily_Hrs="mean", Present_Days="count")
)
summary = summary.sort_values("Total_Hours", ascending=False).reset_index(drop=True)
summary["Status"] = summary.apply(lambda r: tag_attendance(r["Present_Days"], r["Avg_Daily_Hrs"]), axis=1)

# Round for display
disp = summary.copy()
disp["Total Hours"] = disp["Total_Hours"].round(2)
disp["Avg Daily Hrs"] = disp["Avg_Daily_Hrs"].round(2)
# Keep neat column order for UI/export
disp = disp[["Name", "Total Hours", "Avg Daily Hrs", "Present_Days", "Status", "User Id"]]

# ----------------------------- Summary Table + Download -----------------------------
st.subheader("📊 Attendance Summary Table")
st.dataframe(disp, use_container_width=True)

excel_blob = generate_excel(disp.drop(columns=["User Id"]))
st.download_button(
    "📥 Download as Excel",
    data=excel_blob,
    file_name="attendance_summary.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="dl_excel",
)

# ----------------------------- Charts: Top N -----------------------------
max_n = max(1, min(100, len(summary)))
N = st.sidebar.slider("Top N Employees by Hours", 1, max_n, min(20, max_n))
top = summary.head(N).copy()

with st.expander(f"🏆 Top {N} Employees by Total Working Hours", expanded=False):
    fig1 = px.bar(
        top,
        x="Total_Hours",
        y="Name",
        orientation="h",
        text="Total_Hours",
        title="Total Hours Worked",
        labels={"Total_Hours": "Hours Worked", "Name": "Employee"},
    )
    fig1.update_traces(texttemplate="%{text:.1f} hrs", textposition="outside")
    fig1.update_layout(yaxis=dict(autorange="reversed"), height=600, plot_bgcolor="#f9f9f9")
    st.plotly_chart(fig1, use_container_width=True)

    fig2 = px.scatter(
        top,
        x="Avg_Daily_Hrs",
        y="Total_Hours",
        size="Total_Hours",
        color="Name",
        title="Total Hours vs Avg Daily Hours",
        labels={"Avg_Daily_Hrs": "Avg Hours/Day", "Total_Hours": "Total Hours"},
    )
    fig2.update_layout(height=500)
    st.plotly_chart(fig2, use_container_width=True)

# ----------------------------- Individual Employee Metrics -----------------------------
st.subheader("📈 Individual Employee Metrics")
emp = st.selectbox("Select Employee", summary["Name"].unique())
emp_daily = punches[punches["Name"] == emp].sort_values("Date").copy()

if emp_daily.empty:
    st.warning("No data available for selected employee.")
else:
    # KPI calculations within FY window
    full_range = pd.date_range(start=fy_start, end=fy_end, freq="D").date
    present_dates = set(emp_daily["Date"])  # unique dates with at least one punch
    absent_days = len(set(full_range) - present_dates)
    one_punch_days = emp_daily["Datetime"].apply(lambda lst: sum(pd.notnull(t) for t in lst) == 1).sum()
    present_days = len(present_dates)
    avg_hr = emp_daily["Work Hours"].mean()
    total_hr = emp_daily["Work Hours"].sum()

    st.markdown(f"🗓️ Data Period: {fy_start.strftime('%d-%b-%Y')} to {fy_end.strftime('%d-%b-%Y')}")

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("✅ Present Days", f"{present_days} / {len(full_range)}")
    c2.metric("☝️ One-Punch Days", f"{one_punch_days} / {len(full_range)}")
    c3.metric("❌ Absent Days", f"{absent_days} / {len(full_range)}")
    delta_msg = tag_attendance(present_days, avg_hr)
    c4.metric("📉 Avg Daily Hours", f"{avg_hr:.2f} hrs", delta=delta_msg)
    c5.metric("⏱️ Total Hours Worked", f"{total_hr:.2f} hrs")

    # Optional: daily hours line chart for the employee
    with st.expander("📅 Daily Hours (Selected Employee)", expanded=False):
        daily_fig = px.line(emp_daily, x="Date", y="Work Hours", markers=True, title=f"Daily Hours: {emp}")
        st.plotly_chart(daily_fig, use_container_width=True)

# ----------------------------- Footer -----------------------------
st.caption(
    """
    Notes:
    • Assumes 1 punch day = 4.0 hrs; 0 punches = 0 hrs. Adjust policy in `compute_work_hours` if needed.
    • Styles inside `st.dataframe` are rendered via Excel export instead (row highlighting in download).
    • Use the sidebar to change the fiscal year window.
    """
)







