import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Employee KPI Validator", page_icon="📊", layout="wide")

REQUIRED = ["Employee_ID", "Employee_Name", "Team", "Department",
            "KPI", "KPI_Target", "KPI_Unit", "Period"]
ISSUE_COLUMNS = ["Source_File", "Source_Row", "Employee_ID", "Column", "Issue", "Value"]

st.title("Employee Goals & KPI Excel Validator")
st.caption("Validate quarterly employee-goal files, correct exceptions, and export approved records.")

def normalize_columns(df):
    df = df.copy()
    df.columns = [str(c).strip().replace(" ", "_") for c in df.columns]
    return df

def read_master(upload):
    if upload is None:
        return {}
    book = pd.ExcelFile(upload)
    return {name.lower(): normalize_columns(pd.read_excel(book, sheet_name=name))
            for name in book.sheet_names}

def read_team_file(upload):
    """Read the worksheet containing the required goal columns, not blindly the first sheet."""
    upload.seek(0)
    if upload.name.lower().endswith(".csv"):
        return normalize_columns(pd.read_csv(upload))
    book = pd.ExcelFile(upload)
    matching_empty = None
    for sheet_name in book.sheet_names:
        candidate = normalize_columns(pd.read_excel(book, sheet_name=sheet_name))
        if set(REQUIRED).issubset(candidate.columns):
            if not candidate.empty:
                return candidate
            if matching_empty is None:
                matching_empty = candidate
    if matching_empty is not None:
        return matching_empty
    return normalize_columns(pd.read_excel(book, sheet_name=book.sheet_names[0]))


def make_issue(source, row_num, employee_id, column, issue, value=""):
    return {"Source_File": source, "Source_Row": row_num,
            "Employee_ID": str(employee_id) if pd.notna(employee_id) else "",
            "Column": column, "Issue": issue, "Value": "" if pd.isna(value) else str(value)}

def validate_frame(raw, source, master):
    df = normalize_columns(raw)
    issues = []
    missing_cols = [c for c in REQUIRED if c not in df.columns]
    if missing_cols:
        for col in missing_cols:
            issues.append(make_issue(source, "All", "", col, "Required column is missing"))
        return df.iloc[0:0].copy(), pd.DataFrame(issues, columns=ISSUE_COLUMNS), missing_cols

    if df.empty:
        issues.append(make_issue(source, "All", "", "Rows", "No employee-goal records found"))
        return df.copy(), pd.DataFrame(issues, columns=ISSUE_COLUMNS), []

    # Required fields: blank values are flagged once, and excluded from later type checks.
    blank_masks = {}
    for col in REQUIRED:
        blank_masks[col] = df[col].isna() | df[col].astype(str).str.strip().eq("")
        for idx in df.index[blank_masks[col]]:
            issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                     col, "Mandatory value is missing", df.at[idx, col]))

    # Duplicate business key: Employee_ID + KPI + Period.
    dup_mask = df.duplicated(subset=["Employee_ID", "KPI", "Period"], keep=False)
    for idx in df.index[dup_mask]:
        issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                 "Employee_ID", "Duplicate Employee_ID + KPI + Period record",
                                 df.at[idx, "Employee_ID"]))

    # Numeric target checks; don't double-report blank targets as non-numeric.
    target = pd.to_numeric(df["KPI_Target"], errors="coerce")
    non_numeric = target.isna() & ~blank_masks["KPI_Target"]
    for idx in df.index[non_numeric]:
        issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                 "KPI_Target", "KPI target must be numeric", df.at[idx, "KPI_Target"]))
    negative = target.lt(0) & target.notna()
    for idx in df.index[negative]:
        issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                 "KPI_Target", "KPI target cannot be negative", df.at[idx, "KPI_Target"]))

    # Quarter format.
    valid_period = df["Period"].astype(str).str.match(r"^\d{4}-Q[1-4]$", na=False)
    for idx in df.index[~valid_period]:
        if not blank_masks["Period"].loc[idx]:
            issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                     "Period", "Period must use YYYY-Q1 format (example: 2026-Q4)",
                                     df.at[idx, "Period"]))

    # Master-data checks are optional.
    if "employees" in master and "Employee_ID" in master["employees"].columns:
        emp = master["employees"].copy()
        emp["Employee_ID"] = emp["Employee_ID"].astype(str).str.strip()
        valid_ids = set(emp["Employee_ID"].dropna())
        for idx in df.index:
            eid = str(df.at[idx, "Employee_ID"]).strip()
            if eid and eid not in valid_ids:
                issues.append(make_issue(source, int(idx) + 2, eid, "Employee_ID",
                                         "Employee_ID not found in employee master", eid))
        for field in ["Employee_Name", "Team", "Department"]:
            if field in emp.columns:
                lookup = emp.dropna(subset=["Employee_ID"]).drop_duplicates("Employee_ID").set_index("Employee_ID")[field].astype(str).to_dict()
                for idx in df.index:
                    eid = str(df.at[idx, "Employee_ID"]).strip()
                    if eid in lookup and str(df.at[idx, field]).strip() != lookup[eid].strip():
                        issues.append(make_issue(source, int(idx) + 2, eid, field,
                                                 f"{field} does not match employee master", df.at[idx, field]))

    if "teams" in master and "Team" in master["teams"].columns:
        allowed = set(master["teams"]["Team"].dropna().astype(str).str.strip())
        for idx in df.index:
            team = str(df.at[idx, "Team"]).strip()
            if team and team not in allowed:
                issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                         "Team", "Team not found in team master", team))

    if "kpis" in master and "KPI" in master["kpis"].columns:
        kpis = master["kpis"].copy()
        allowed = set(kpis["KPI"].dropna().astype(str).str.strip())
        for idx in df.index:
            kpi = str(df.at[idx, "KPI"]).strip()
            if kpi and kpi not in allowed:
                issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                         "KPI", "KPI not found in KPI master", kpi))
        if {"Min_Target", "Max_Target"}.issubset(kpis.columns):
            limits = kpis.drop_duplicates("KPI").set_index("KPI")[["Min_Target", "Max_Target"]].to_dict("index")
            for idx in df.index:
                kpi = str(df.at[idx, "KPI"]).strip()
                val = target.loc[idx]
                if kpi in limits and pd.notna(val):
                    lo, hi = limits[kpi]["Min_Target"], limits[kpi]["Max_Target"]
                    if pd.notna(lo) and val < lo:
                        issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                                 "KPI_Target", f"Target is below allowed minimum ({lo})",
                                                 df.at[idx, "KPI_Target"]))
                    if pd.notna(hi) and val > hi:
                        issues.append(make_issue(source, int(idx) + 2, df.at[idx, "Employee_ID"],
                                                 "KPI_Target", f"Target is above allowed maximum ({hi})",
                                                 df.at[idx, "KPI_Target"]))

    issue_df = pd.DataFrame(issues, columns=ISSUE_COLUMNS)
    if issue_df.empty:
        bad_rows = set()
    else:
        numeric_rows = pd.to_numeric(issue_df["Source_Row"], errors="coerce").dropna()
        bad_rows = {int(x) - 2 for x in numeric_rows if int(x) >= 2}
    valid_df = df.loc[~df.index.isin(bad_rows)].copy()
    return valid_df, issue_df, []

def excel_bytes(sheets):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for name, data in sheets.items():
            data.to_excel(writer, sheet_name=name[:31], index=False)
    buffer.seek(0)
    return buffer.getvalue()

st.sidebar.header("Validation setup")
st.sidebar.write("Use the standard column names in the input template. Master data enables mapping and KPI-range checks.")
master_upload = st.sidebar.file_uploader("Upload master data workbook (optional)", type=["xlsx"], key="master")
try:
    master = read_master(master_upload) if master_upload else {}
except Exception as exc:
    st.sidebar.error(f"Could not read master workbook: {exc}")
    master = {}

st.subheader("1. Upload quarterly team files")
uploads = st.file_uploader("Select one or more Excel or CSV files",
                           type=["xlsx", "csv"], accept_multiple_files=True, key="team_files")

if uploads:
    valid_parts, issue_parts, summaries = [], [], []
    for upload in uploads:
        try:
            raw = read_team_file(upload)
            valid, issues, missing_cols = validate_frame(raw, upload.name, master)
            if not valid.empty:
                valid.insert(0, "Source_File", upload.name)
                valid_parts.append(valid)
            if not issues.empty:
                issue_parts.append(issues)
            affected = issues.loc[pd.to_numeric(issues["Source_Row"], errors="coerce").notna(), "Source_Row"].nunique() if not issues.empty else 0
            summaries.append({"File": upload.name, "Total rows": len(raw),
                              "Rows ready": len(valid), "Rows needing correction": int(affected),
                              "Missing required columns": ", ".join(missing_cols) if missing_cols else "None"})
        except Exception as exc:
            summaries.append({"File": upload.name, "Total rows": 0, "Rows ready": 0,
                              "Rows needing correction": 0, "Missing required columns": f"Read error: {exc}"})

    summary_df = pd.DataFrame(summaries)
    issues_df = pd.concat(issue_parts, ignore_index=True) if issue_parts else pd.DataFrame(columns=ISSUE_COLUMNS)
    valid_df = pd.concat(valid_parts, ignore_index=True) if valid_parts else pd.DataFrame()

    total_rows = int(summary_df["Total rows"].sum())
    valid_rows = int(summary_df["Rows ready"].sum())
    affected_rows = int(summary_df["Rows needing correction"].sum())
    c1, c2, c3 = st.columns(3)
    c1.metric("Files processed", len(uploads))
    c2.metric("Rows ready", valid_rows)
    c3.metric("Rows needing correction", affected_rows)

    st.subheader("2. Validation summary")
    st.dataframe(summary_df, width="stretch", hide_index=True)

    st.subheader("3. Issues to fix")
    if issues_df.empty and total_rows > 0:
        st.success("No validation issues found. All uploaded records passed the configured checks.")
    elif total_rows == 0:
        st.warning("No employee-goal data rows were found. Check that your upload contains populated rows and the required goal columns.")
    else:
        st.dataframe(issues_df, width="stretch", hide_index=True)
        st.download_button("Download detailed error report",
                           excel_bytes({"Validation_Errors": issues_df, "Summary": summary_df}),
                           "validation_errors.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.caption("Fix the listed cells in your original Excel file, then upload the corrected file below to run validation again.")

    st.subheader("4. Re-upload corrected files")
    corrected_uploads = st.file_uploader(
        "Upload corrected Excel/CSV files after fixing the errors",
        type=["xlsx", "csv"], accept_multiple_files=True, key="corrected_files"
    )
    if corrected_uploads:
        corrected_valid_parts, corrected_issue_parts = [], []
        corrected_summaries = []
        for corrected in corrected_uploads:
            try:
                corrected_raw = read_team_file(corrected)
                corrected_valid, corrected_issues, corrected_missing = validate_frame(
                    corrected_raw, corrected.name, master
                )
                if not corrected_valid.empty:
                    corrected_valid.insert(0, "Source_File", corrected.name)
                    corrected_valid_parts.append(corrected_valid)
                if not corrected_issues.empty:
                    corrected_issue_parts.append(corrected_issues)
                corrected_affected = (
                    corrected_issues.loc[
                        pd.to_numeric(corrected_issues["Source_Row"], errors="coerce").notna(),
                        "Source_Row"
                    ].nunique() if not corrected_issues.empty else 0
                )
                corrected_summaries.append({
                    "File": corrected.name, "Total rows": len(corrected_raw),
                    "Rows ready": len(corrected_valid),
                    "Rows needing correction": int(corrected_affected),
                    "Missing required columns": ", ".join(corrected_missing) if corrected_missing else "None"
                })
            except Exception as exc:
                corrected_summaries.append({
                    "File": corrected.name, "Total rows": 0, "Rows ready": 0,
                    "Rows needing correction": 0, "Missing required columns": f"Read error: {exc}"
                })
        corrected_summary_df = pd.DataFrame(corrected_summaries)
        corrected_issues_df = (pd.concat(corrected_issue_parts, ignore_index=True)
                                if corrected_issue_parts else pd.DataFrame(columns=ISSUE_COLUMNS))
        corrected_valid_df = (pd.concat(corrected_valid_parts, ignore_index=True)
                              if corrected_valid_parts else pd.DataFrame())
        st.markdown("**Corrected-file validation results**")
        st.dataframe(corrected_summary_df, width="stretch", hide_index=True)
        if corrected_issues_df.empty and int(corrected_summary_df["Total rows"].sum()) > 0:
            st.success("All corrected-file records passed the configured checks.")
        elif int(corrected_summary_df["Total rows"].sum()) == 0:
            st.warning("The corrected upload contains no employee-goal data rows. Check the selected worksheet and populate the required columns.")
        else:
            st.warning("Some issues remain in the corrected files.")
            st.dataframe(corrected_issues_df, width="stretch", hide_index=True)
            st.download_button(
                "Download remaining correction issues",
                excel_bytes({"Validation_Errors": corrected_issues_df,
                             "Summary": corrected_summary_df}),
                "remaining_validation_errors.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_corrected_errors"
            )
        if not corrected_valid_df.empty:
            st.dataframe(corrected_valid_df, width="stretch", hide_index=True)
            st.download_button(
                "Download corrected valid records",
                excel_bytes({"Valid_Records": corrected_valid_df}),
                "corrected_validated_records.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_corrected_valid"
            )

        review_valid_df = corrected_valid_df

    st.subheader("5. Valid records ready for review")
    if (review_valid_df if corrected_uploads else valid_df).empty:
        st.warning("No records are currently ready for approval. Correct the flagged rows and upload the revised team file.")
    else:
        review_df = review_valid_df if corrected_uploads else valid_df
        st.dataframe(review_df, width="stretch", hide_index=True)
        st.download_button("Download valid records for approval",
                           excel_bytes({"Valid_Records": review_df}),
                           "validated_records.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.checkbox("I have reviewed these records and approve this export", key="approval")
        if st.session_state.get("approval", False):
            st.success("Review approval recorded for this session. Download the valid-records workbook above.")

    st.info("This app prepares clean exports; it does not connect to or upload into an HR system. Keep human approval before any production upload.")
else:
    st.info("Upload one or more team files to begin. You can also download the template from the project repository.")
