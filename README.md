# Attendance & Overtime Reporting Dashboard

## Run on Windows PowerShell
Install dependencies:
`.\.venv\Scripts\python.exe -m pip install --no-cache-dir -r requirements.txt`

Run:
`.\.venv\Scripts\python.exe -m streamlit run app.py`

## Overtime calculation
Only the SAP-provided `Overstay HRs` column is used for overtime totals. The original `Extra Hours` field remains in Attendance Details and is not used for overtime.

## Grand totals
- Attendance Summary includes a Grand Total row: total employee records and 100% of attendance records.
- Overtime by Cost Center includes a Grand Total row: total Overstay HRs and 100% of overtime hours (or 0% if there are no overtime hours).
- The Excel summary tables have correctly aligned column headers, filters, and highlighted total rows.

## Export sheets
- Attendance Details
- Attendance Summary
- Overtime by Cost Center
- Employee Overtime
- Department Summary
