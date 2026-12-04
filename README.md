# Employee Goals & KPI Excel Validator

A starter Streamlit app for quarterly employee-goal/KPI spreadsheet validation.

## Features
- Upload multiple Excel (`.xlsx`) or CSV files in one run
- Check required columns and missing values
- Detect duplicate Employee_ID + KPI + Period combinations
- Check numeric, non-negative KPI targets
- Check quarter format (`YYYY-Q1` to `YYYY-Q4`)
- Optional master-data checks for employee, team and KPI mappings
- Optional KPI minimum/maximum target validation
- Export an error report and a valid-records workbook

## Run locally
1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Run:
   ```bash
   pip install -r requirements.txt
   streamlit run app.py
   ```

## Expected input columns
`Employee_ID, Employee_Name, Team, Department, KPI, KPI_Target, KPI_Unit, Period`

Optional: `Manager_ID`

Use the included `input_template.xlsx` as a starting template.

## Optional master-data workbook
Upload one workbook with any of these sheets:
- `employees`: `Employee_ID`, `Employee_Name`, `Team`, `Department`
- `teams`: `Team`
- `kpis`: `KPI`; optionally add `Min_Target` and `Max_Target`

The master workbook should be maintained by an authorized business owner. Adjust validation rules to match the organization's actual KPI definitions and exceptions.

## Important production considerations
- Confirm the real column names and duplicate-record business key with stakeholders.
- Add KPI-specific units, directionality, decimal precision, allowed ranges and effective dates.
- Add authentication, role-based access, audit logs and secure storage before production use.
- Do not automatically upload data until a human reviewer approves the clean output.
- This is a working prototype, not a connection to any company's HR system.
