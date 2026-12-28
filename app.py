# import io
# from datetime import datetime, time, timedelta
# import pandas as pd
# import streamlit as st
# from openpyxl.styles import Font, PatternFill, Alignment
# from openpyxl.utils import get_column_letter

# st.set_page_config(page_title="Attendance & Overtime Dashboard", page_icon="📊", layout="wide")

# NAVY = "17365D"
# LIGHT = "F3F6FA"
# WHITE = "FFFFFF"

# st.markdown("""
# <style>
# .block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
# h1, h2, h3 {color: #17365D;}
# div[data-testid="stMetric"] {background:#f3f6fa; border:1px solid #dce3eb; padding:14px; border-radius:10px;}
# </style>
# """, unsafe_allow_html=True)

# st.title("Attendance & Overtime Reporting Dashboard")
# st.caption("Upload the daily SAP attendance Excel file, review attendance and both overtime measures, then export a formatted workbook.")

# REQUIRED = ["Code", "Name", "Date", "Attendance Status", "Cost Center", "Department"]

# def time_value_to_hours(value):
#     """Convert SAP Excel time/duration values to decimal hours without changing source data."""
#     if pd.isna(value):
#         return 0.0
#     if isinstance(value, timedelta):
#         return value.total_seconds() / 3600
#     if isinstance(value, time):
#         return (value.hour * 3600 + value.minute * 60 + value.second) / 3600
#     if isinstance(value, pd.Timestamp):
#         return (value.hour * 3600 + value.minute * 60 + value.second) / 3600
#     if isinstance(value, (int, float)):
#         # Excel time fractions are fractions of a day.
#         return float(value) * 24
#     text = str(value).strip()
#     if not text:
#         return 0.0
#     try:
#         parts = text.split(":")
#         if len(parts) == 3:
#             h, m, s = parts
#             return int(h) + int(m) / 60 + float(s) / 3600
#         if len(parts) == 2:
#             h, m = parts
#             return int(h) + int(m) / 60
#         return float(text)
#     except (ValueError, TypeError):
#         return 0.0

# def clean_data(source):
#     df = pd.read_excel(source)
#     df.columns = [str(c).strip() for c in df.columns]
#     missing = [c for c in REQUIRED if c not in df.columns]
#     if missing:
#         raise ValueError("Missing required columns: " + ", ".join(missing))

#     df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
#     df = df.dropna(subset=["Date"]).copy()

#     # Use SAP's existing numeric Overstay HRs as the only overtime measure.
#     # Keep the original Extra Hours column unchanged in Attendance Details.
#     if "Overstay HRs" not in df.columns:
#         df["Overstay HRs"] = 0
#     df["Overstay HRs"] = pd.to_numeric(df["Overstay HRs"], errors="coerce").fillna(0)

#     if "Extra Hours" not in df.columns:
#         df["Extra Hours"] = 0

#     for col in ["Overstay Gazet HRs", "Gazet Days", "Late Hours Deduction",
#                 "Gazet OT Approved HRs", "Normal OT Approved HRs", "Less Hours"]:
#         if col not in df.columns:
#             df[col] = 0

#     for col in ["Attendance Status", "Cost Center", "Department", "Name"]:
#         df[col] = df[col].fillna("Not specified").astype(str).str.strip()

#     return df

# def percentage(numerator, denominator):
#     """Series-safe percentage calculation; avoids ambiguous Series truth-value errors."""
#     if isinstance(denominator, pd.Series):
#         den = denominator.replace(0, pd.NA)
#         return (numerator.div(den).fillna(0) * 100).round(1)
#     if denominator == 0:
#         return numerator * 0
#     return (numerator / denominator * 100).round(1)

# def make_overtime_summary(df):
#     grouped = df.groupby("Cost Center", dropna=False).agg(
#         **{
#             "Overstay HRs": ("Overstay HRs", "sum"),
#             "Employees": ("Code", "count")
#         }
#     ).reset_index()
#     overtime_total = grouped["Overstay HRs"].sum()
#     grouped["Percentage"] = percentage(grouped["Overstay HRs"], overtime_total)
#     return grouped.sort_values("Overstay HRs", ascending=False)

# def build_report(df):
#     output = io.BytesIO()
#     total = len(df)

#     attendance = (df.groupby("Attendance Status", dropna=False)
#                     .size().reset_index(name="Strength")
#                     .sort_values("Strength", ascending=False))
#     attendance["Percentage"] = percentage(attendance["Strength"], total)

#     overtime = make_overtime_summary(df)

#     dept = (df.groupby("Department", dropna=False)
#               .agg(**{
#                   "Total Employees": ("Code", "count"),
#                   "Present": ("Attendance Status", lambda s: (s == "Present").sum()),
#                   "Absent": ("Attendance Status", lambda s: (s == "Absent").sum()),
#                   "Week Off": ("Attendance Status", lambda s: (s == "Week Off").sum()),
#                   "Overstay HRs": ("Overstay HRs", "sum")
#               }).reset_index())
#     dept["Present %"] = percentage(dept["Present"], dept["Total Employees"])

#     emp_ot_cols = ["Code", "Name", "Department", "Cost Center", "Overstay HRs",
#                    "Overstay Gazet HRs", "Gazet OT Approved HRs", "Normal OT Approved HRs"]
#     emp_ot = df[[c for c in emp_ot_cols if c in df.columns]].copy()
#     emp_ot = emp_ot.sort_values("Overstay HRs", ascending=False)

#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         df.to_excel(writer, sheet_name="Attendance Details", index=False)
#         attendance.to_excel(writer, sheet_name="Attendance Summary", index=False, startrow=2)
#         overtime.to_excel(writer, sheet_name="Overtime by Cost Center", index=False, startrow=2)
#         emp_ot.to_excel(writer, sheet_name="Employee Overtime", index=False)
#         dept.to_excel(writer, sheet_name="Department Summary", index=False)

#         wb = writer.book
#         for ws in wb.worksheets:
#             ws.freeze_panes = "A2"
#             for cell in ws[1]:
#                 cell.font = Font(bold=True, color=WHITE)
#                 cell.fill = PatternFill("solid", fgColor=NAVY)
#                 cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
#             ws.row_dimensions[1].height = 30
#             for col in ws.columns:
#                 letter = get_column_letter(col[0].column)
#                 max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col[:300])
#                 ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 42)
#             for row in ws.iter_rows(min_row=2):
#                 for cell in row:
#                     cell.alignment = Alignment(vertical="center")
#                     if cell.row % 2 == 0:
#                         cell.fill = PatternFill("solid", fgColor=LIGHT)

#         for sheet_name, title in [
#             ("Attendance Summary", "ATTENDANCE REPORT"),
#             ("Overtime by Cost Center", "OVERTIME REPORT BY COST CENTER")
#         ]:
#             ws = wb[sheet_name]
#             ws.insert_rows(1, 2)
#             ws["A1"] = title
#             ws["A1"].font = Font(bold=True, size=14, color=WHITE)
#             ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
#             ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
#             ws["A2"] = "Generated: " + datetime.now().strftime("%d-%b-%Y %I:%M %p")
#             ws["A2"].font = Font(italic=True, color="666666")
#             ws.freeze_panes = "A4"
#             ws.auto_filter.ref = f"A3:{get_column_letter(ws.max_column)}{ws.max_row}"
#             for cell in ws[3]:
#                 cell.font = Font(bold=True, color=WHITE)
#                 cell.fill = PatternFill("solid", fgColor=NAVY)
#                 cell.alignment = Alignment(horizontal="center", wrap_text=True)
#             for col in ws.columns:
#                 letter = get_column_letter(col[0].column)
#                 max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col[:300])
#                 ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 42)

#         output.seek(0)
#     return output.getvalue()

# uploaded = st.file_uploader("Upload SAP attendance Excel file (.xlsx or .xls)", type=["xlsx", "xls"])
# if uploaded:
#     try:
#         data = clean_data(uploaded)
#         min_date, max_date = data["Date"].min().date(), data["Date"].max().date()
#         st.success(f"File loaded successfully: {len(data):,} employee records | {min_date:%d-%b-%Y} to {max_date:%d-%b-%Y}")

#         with st.sidebar:
#             st.header("Report Filters")
#             date_range = st.date_input("Attendance date range", value=(min_date, max_date),
#                                        min_value=min_date, max_value=max_date)
#             departments = sorted(data["Department"].unique().tolist())
#             selected_depts = st.multiselect("Department", departments, default=departments)
#             statuses = sorted(data["Attendance Status"].unique().tolist())
#             selected_status = st.multiselect("Attendance status", statuses, default=statuses)

#         filtered = data.copy()
#         if isinstance(date_range, (tuple, list)) and len(date_range) == 2:
#             start, end = date_range
#             filtered = filtered[(filtered["Date"].dt.date >= start) & (filtered["Date"].dt.date <= end)]
#         if selected_depts:
#             filtered = filtered[filtered["Department"].isin(selected_depts)]
#         if selected_status:
#             filtered = filtered[filtered["Attendance Status"].isin(selected_status)]

#         if filtered.empty:
#             st.warning("No records match the selected filters.")
#             st.stop()

#         total = len(filtered)
#         present = int((filtered["Attendance Status"] == "Present").sum())
#         absent = int((filtered["Attendance Status"] == "Absent").sum())
#         weekoff = int((filtered["Attendance Status"] == "Week Off").sum())
#         leave_other = int(filtered["Attendance Status"].str.contains(
#             "leave|half day|official|compensatory", case=False, na=False
#         ).sum())
#         sap_overstay = float(filtered["Overstay HRs"].sum())

#         c1, c2, c3, c4, c5, c6 = st.columns(6)
#         c1.metric("Total Records", f"{total:,}")
#         c2.metric("Present", f"{present:,}")
#         c3.metric("Absent", f"{absent:,}")
#         c4.metric("Week Off", f"{weekoff:,}")
#         c5.metric("Leave / Other", f"{leave_other:,}")
#         c6.metric("Overstay Hours", f"{sap_overstay:,.2f} hrs")

#         tab1, tab2, tab3, tab4 = st.tabs(["Overview", "Attendance", "Overtime", "Employee Records"])
#         with tab1:
#             left, right = st.columns(2)
#             with left:
#                 st.subheader("Attendance Status")
#                 status_summary = filtered["Attendance Status"].value_counts().rename_axis("Status").reset_index(name="Employees")
#                 st.bar_chart(status_summary.set_index("Status"))
#             with right:
#                 st.subheader("Overtime by Cost Center")
#                 ot_summary = make_overtime_summary(filtered).set_index("Cost Center")
#                 st.bar_chart(ot_summary["Overstay HRs"])
#             st.subheader("Department Summary")
#             dept_view = filtered.groupby("Department").agg(
#                 Employees=("Code", "count"),
#                 Present=("Attendance Status", lambda s: (s == "Present").sum()),
#                 Absent=("Attendance Status", lambda s: (s == "Absent").sum()),
#                 Overstay_Hours=("Overstay HRs", "sum")
#             ).reset_index()
#             st.dataframe(dept_view, use_container_width=True, hide_index=True)

#         with tab2:
#             st.subheader("Attendance Summary")
#             summary = filtered["Attendance Status"].value_counts().rename_axis("Attendance Status").reset_index(name="Strength")
#             summary["Percentage"] = percentage(summary["Strength"], total)
#             st.dataframe(summary, use_container_width=True, hide_index=True)
#             st.subheader("Attendance Details")
#             st.dataframe(filtered, use_container_width=True, hide_index=True)

#         with tab3:
#             st.subheader("Overtime by Cost Center")
#             st.caption("Overtime is taken directly from the SAP-provided Overstay HRs column. Extra Hours is not used in the overtime calculation.")
#             ot = make_overtime_summary(filtered)
#             st.dataframe(ot, use_container_width=True, hide_index=True)
#             st.subheader("Overtime by Employee")
#             emp_cols = ["Code", "Name", "Department", "Cost Center", "Overstay HRs",
#                         "Overstay Gazet HRs", "Gazet OT Approved HRs", "Normal OT Approved HRs"]
#             emp = filtered[[c for c in emp_cols if c in filtered.columns]]
#             st.dataframe(emp.sort_values("Overstay HRs", ascending=False),
#                          use_container_width=True, hide_index=True)

#         with tab4:
#             st.dataframe(filtered, use_container_width=True, hide_index=True)

#         report_bytes = build_report(filtered)
#         st.divider()
#         st.subheader("Download Excel Report")
#         st.write("Includes original attendance records, attendance summary, overtime by cost center, employee overtime, and department summary. Overtime is calculated only from the SAP-provided Overstay HRs column.")
#         filename = f"Attendance_Overtime_Report_{filtered['Date'].min():%Y%m%d}_{filtered['Date'].max():%Y%m%d}.xlsx"
#         st.download_button("Download Excel Report", data=report_bytes, file_name=filename,
#                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#                            type="primary")
#     except Exception as exc:
#         st.error(f"Could not process this file: {exc}")
#         st.info("Please check that the uploaded SAP Excel export has its column headers in the first row.")
# else:
#     st.info("Upload your SAP attendance Excel file to begin.")
#     st.markdown("**Expected columns include:** Code, Name, Day, Daily Work Schedule, Date, Time In, Time Out, Attendance Status, Extra Hours, Overstay HRs, Cost Center, Department, and overtime approval fields.")


import io
from datetime import datetime, time, timedelta
import pandas as pd
import streamlit as st
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Attendance & Overtime Dashboard", page_icon="📊", layout="wide")

NAVY = "17365D"
LIGHT = "F3F6FA"
WHITE = "FFFFFF"

st.markdown("""
<style>
.block-container {padding-top: 1.5rem; padding-bottom: 2rem;}
h1, h2, h3 {color: #17365D;}
div[data-testid="stMetric"] {background:#f3f6fa; border:1px solid #dce3eb; padding:14px; border-radius:10px;}
</style>
""", unsafe_allow_html=True)

st.title("Attendance & Overtime Reporting Dashboard")
st.caption("Upload the daily SAP attendance Excel file, review attendance and both overtime measures, then export a formatted workbook.")

REQUIRED = ["Code", "Name", "Date", "Attendance Status", "Cost Center", "Department"]

def time_value_to_hours(value):
    """Convert SAP Excel time/duration values to decimal hours without changing source data."""
    if pd.isna(value):
        return 0.0
    if isinstance(value, timedelta):
        return value.total_seconds() / 3600
    if isinstance(value, time):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 3600
    if isinstance(value, pd.Timestamp):
        return (value.hour * 3600 + value.minute * 60 + value.second) / 3600
    if isinstance(value, (int, float)):
        # Excel time fractions are fractions of a day.
        return float(value) * 24
    text = str(value).strip()
    if not text:
        return 0.0
    try:
        parts = text.split(":")
        if len(parts) == 3:
            h, m, s = parts
            return int(h) + int(m) / 60 + float(s) / 3600
        if len(parts) == 2:
            h, m = parts
            return int(h) + int(m) / 60
        return float(text)
    except (ValueError, TypeError):
        return 0.0

def clean_data(source):
    df = pd.read_excel(source)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))

    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"]).copy()

    # Use SAP's existing numeric Overstay HRs as the only overtime measure.
    # Keep the original Extra Hours column unchanged in Attendance Details.
    if "Overstay HRs" not in df.columns:
        df["Overstay HRs"] = 0
    df["Overstay HRs"] = pd.to_numeric(df["Overstay HRs"], errors="coerce").fillna(0)

    if "Extra Hours" not in df.columns:
        df["Extra Hours"] = 0

    for col in ["Overstay Gazet HRs", "Gazet Days", "Late Hours Deduction",
                "Gazet OT Approved HRs", "Normal OT Approved HRs", "Less Hours"]:
        if col not in df.columns:
            df[col] = 0

    for col in ["Attendance Status", "Cost Center", "Department", "Name"]:
        df[col] = df[col].fillna("Not specified").astype(str).str.strip()

    return df

def percentage(numerator, denominator):
    """Series-safe percentage calculation; avoids ambiguous Series truth-value errors."""
    if isinstance(denominator, pd.Series):
        den = denominator.replace(0, pd.NA)
        return (numerator.div(den).fillna(0) * 100).round(1)
    if denominator == 0:
        return numerator * 0
    return (numerator / denominator * 100).round(1)

def make_overtime_summary(df):
    grouped = df.groupby("Cost Center", dropna=False).agg(
        **{
            "Overstay HRs": ("Overstay HRs", "sum"),
            "Employees": ("Code", "count")
        }
    ).reset_index()
    overtime_total = grouped["Overstay HRs"].sum()
    grouped["Percentage"] = percentage(grouped["Overstay HRs"], overtime_total)
    return grouped.sort_values("Overstay HRs", ascending=False)

def build_report(df):
    output = io.BytesIO()
    total = len(df)

    attendance = (df.groupby("Attendance Status", dropna=False)
                    .size().reset_index(name="Strength")
                    .sort_values("Strength", ascending=False))
    attendance["Percentage"] = percentage(attendance["Strength"], total)
    attendance_total = pd.DataFrame([{
        "Attendance Status": "Grand Total",
        "Strength": int(attendance["Strength"].sum()),
        "Percentage": 100.0 if total else 0.0
    }])
    attendance = pd.concat([attendance, attendance_total], ignore_index=True)

    overtime = make_overtime_summary(df)
    overtime_total_row = pd.DataFrame([{
        "Cost Center": "Grand Total",
        "Overstay HRs": float(overtime["Overstay HRs"].sum()),
        "Employees": int(overtime["Employees"].sum()),
        "Percentage": 100.0 if overtime["Overstay HRs"].sum() else 0.0
    }])
    overtime = pd.concat([overtime, overtime_total_row], ignore_index=True)

    dept = (df.groupby("Department", dropna=False)
              .agg(**{
                  "Total Employees": ("Code", "count"),
                  "Present": ("Attendance Status", lambda s: (s == "Present").sum()),
                  "Absent": ("Attendance Status", lambda s: (s == "Absent").sum()),
                  "Week Off": ("Attendance Status", lambda s: (s == "Week Off").sum()),
                  "Overstay HRs": ("Overstay HRs", "sum")
              }).reset_index())
    dept["Present %"] = percentage(dept["Present"], dept["Total Employees"])

    emp_ot_cols = ["Code", "Name", "Department", "Cost Center", "Overstay HRs",
                   "Overstay Gazet HRs", "Gazet OT Approved HRs", "Normal OT Approved HRs"]
    emp_ot = df[[c for c in emp_ot_cols if c in df.columns]].copy()
    emp_ot = emp_ot.sort_values("Overstay HRs", ascending=False)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Attendance Details", index=False)
        attendance.to_excel(writer, sheet_name="Attendance Summary", index=False)
        overtime.to_excel(writer, sheet_name="Overtime by Cost Center", index=False)
        emp_ot.to_excel(writer, sheet_name="Employee Overtime", index=False)
        dept.to_excel(writer, sheet_name="Department Summary", index=False)

        wb = writer.book
        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True, color=WHITE)
                cell.fill = PatternFill("solid", fgColor=NAVY)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.row_dimensions[1].height = 30
            for col in ws.columns:
                letter = get_column_letter(col[0].column)
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col[:300])
                ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 42)
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="center")
                    if cell.row % 2 == 0:
                        cell.fill = PatternFill("solid", fgColor=LIGHT)

        for sheet_name, title in [
            ("Attendance Summary", "ATTENDANCE REPORT"),
            ("Overtime by Cost Center", "OVERTIME REPORT BY COST CENTER")
        ]:
            ws = wb[sheet_name]
            ws.insert_rows(1, 2)
            ws["A1"] = title
            ws["A1"].font = Font(bold=True, size=14, color=WHITE)
            ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
            ws["A2"] = "Generated: " + datetime.now().strftime("%d-%b-%Y %I:%M %p")
            ws["A2"].font = Font(italic=True, color="666666")
            # The pandas table header moves to row 3 after inserting the title rows.
            header_row = 3
            total_row = ws.max_row
            detail_last_row = total_row - 1
            ws.freeze_panes = "A4"
            ws.auto_filter.ref = f"A{header_row}:{get_column_letter(ws.max_column)}{detail_last_row}"
            for cell in ws[header_row]:
                cell.font = Font(bold=True, color=WHITE)
                cell.fill = PatternFill("solid", fgColor=NAVY)
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
            for cell in ws[total_row]:
                cell.font = Font(bold=True, color=NAVY)
                cell.fill = PatternFill("solid", fgColor="D9EAF7")
                cell.alignment = Alignment(vertical="center")
            for col in ws.columns:
                letter = get_column_letter(col[0].column)
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col[:300])
                ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 42)

        output.seek(0)
    return output.getvalue()

uploaded = st.file_uploader("Upload SAP attendance Excel file (.xlsx or .xls)", type=["xlsx", "xls"])
if uploaded:
    try:
        data = clean_data(uploaded)
        min_date, max_date = data["Date"].min().date(), data["Date"].max().date()
        st.success(f"File loaded successfully: {len(data):,} employee records | {min_date:%d-%b-%Y} to {max_date:%d-%b-%Y}")

        with st.sidebar:
            st.header("Report Filters")
            date_range = st.date_input("Attendance date range", value=(min_date, max_date),
                                       min_value=min_date, max_value=max_date)
            departments = sorted(data["Department"].unique().tolist())
            selected_depts = st.multiselect("Department", departments, default=departments)
            statuses = sorted(data["Attendance Status"].unique().tolist())
            selected_status = st.multiselect("Attendance status", statuses, default=statuses)

        filtered = data.copy()
        if isinstance(date_range, (tuple, list)) and len(date_range) == 2:
            start, end = date_range
            filtered = filtered[(filtered["Date"].dt.date >= start) & (filtered["Date"].dt.date <= end)]
        if selected_depts:
            filtered = filtered[filtered["Department"].isin(selected_depts)]
        if selected_status:
            filtered = filtered[filtered["Attendance Status"].isin(selected_status)]

        if filtered.empty:
            st.warning("No records match the selected filters.")
            st.stop()

        total = len(filtered)
        present = int((filtered["Attendance Status"] == "Present").sum())
        absent = int((filtered["Attendance Status"] == "Absent").sum())
        weekoff = int((filtered["Attendance Status"] == "Week Off").sum())
        leave_other = int(filtered["Attendance Status"].str.contains(
            "leave|half day|official|compensatory", case=False, na=False
        ).sum())
        sap_overstay = float(filtered["Overstay HRs"].sum())

        c1, c2, c3, c4, c5, c6 = st.columns(6)
        c1.metric("Total Records", f"{total:,}")
        c2.metric("Present", f"{present:,}")
        c3.metric("Absent", f"{absent:,}")
        c4.metric("Week Off", f"{weekoff:,}")
        c5.metric("Leave / Other", f"{leave_other:,}")
        c6.metric("Overstay Hours", f"{sap_overstay:,.2f} hrs")

        tab1, tab2, tab3, tab4 = st.tabs(["Overview", "Attendance", "Overtime", "Employee Records"])
        with tab1:
            left, right = st.columns(2)
            with left:
                st.subheader("Attendance Status")
                status_summary = filtered["Attendance Status"].value_counts().rename_axis("Status").reset_index(name="Employees")
                st.bar_chart(status_summary.set_index("Status"))
            with right:
                st.subheader("Overtime by Cost Center")
                ot_summary = make_overtime_summary(filtered).set_index("Cost Center")
                st.bar_chart(ot_summary["Overstay HRs"])
            st.subheader("Department Summary")
            dept_view = filtered.groupby("Department").agg(
                Employees=("Code", "count"),
                Present=("Attendance Status", lambda s: (s == "Present").sum()),
                Absent=("Attendance Status", lambda s: (s == "Absent").sum()),
                Overstay_Hours=("Overstay HRs", "sum")
            ).reset_index()
            st.dataframe(dept_view, use_container_width=True, hide_index=True)

        with tab2:
            st.subheader("Attendance Summary")
            summary = filtered["Attendance Status"].value_counts().rename_axis("Attendance Status").reset_index(name="Strength")
            summary["Percentage"] = percentage(summary["Strength"], total)
            summary = pd.concat([summary, pd.DataFrame([{
                "Attendance Status": "Grand Total",
                "Strength": int(summary["Strength"].sum()),
                "Percentage": 100.0
            }])], ignore_index=True)
            st.dataframe(summary, use_container_width=True, hide_index=True)
            st.subheader("Attendance Details")
            st.dataframe(filtered, use_container_width=True, hide_index=True)

        with tab3:
            st.subheader("Overtime by Cost Center")
            st.caption("Overtime is taken directly from the SAP-provided Overstay HRs column. Extra Hours is not used in the overtime calculation.")
            ot = make_overtime_summary(filtered)
            ot = pd.concat([ot, pd.DataFrame([{
                "Cost Center": "Grand Total",
                "Overstay HRs": float(ot["Overstay HRs"].sum()),
                "Employees": int(ot["Employees"].sum()),
                "Percentage": 100.0 if ot["Overstay HRs"].sum() else 0.0
            }])], ignore_index=True)
            st.dataframe(ot, use_container_width=True, hide_index=True)
            st.subheader("Overtime by Employee")
            emp_cols = ["Code", "Name", "Department", "Cost Center", "Overstay HRs",
                        "Overstay Gazet HRs", "Gazet OT Approved HRs", "Normal OT Approved HRs"]
            emp = filtered[[c for c in emp_cols if c in filtered.columns]]
            st.dataframe(emp.sort_values("Overstay HRs", ascending=False),
                         use_container_width=True, hide_index=True)

        with tab4:
            st.dataframe(filtered, use_container_width=True, hide_index=True)

        report_bytes = build_report(filtered)
        st.divider()
        st.subheader("Download Excel Report")
        st.write("Includes original attendance records, attendance summary, overtime by cost center, employee overtime, and department summary. Overtime is calculated only from the SAP-provided Overstay HRs column.")
        filename = f"Attendance_Overtime_Report_{filtered['Date'].min():%Y%m%d}_{filtered['Date'].max():%Y%m%d}.xlsx"
        st.download_button("Download Excel Report", data=report_bytes, file_name=filename,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary")
    except Exception as exc:
        st.error(f"Could not process this file: {exc}")
        st.info("Please check that the uploaded SAP Excel export has its column headers in the first row.")
else:
    st.info("Upload your SAP attendance Excel file to begin.")
    st.markdown("**Expected columns include:** Code, Name, Day, Daily Work Schedule, Date, Time In, Time Out, Attendance Status, Extra Hours, Overstay HRs, Cost Center, Department, and overtime approval fields.")
