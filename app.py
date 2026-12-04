import streamlit as st
import pandas as pd
from io import BytesIO
from pathlib import Path

st.set_page_config(page_title="Employee KPI Excel Validator", page_icon="📊", layout="wide")
st.title("Employee Goals & KPI Excel Validator")
st.caption("Upload quarterly files, validate records, review exceptions, and export clean data.")

REQUIRED = ["Employee_ID", "Employee_Name", "Team", "Department", "KPI", "KPI_Target", "KPI_Unit", "Period"]
OPTIONAL = ["Manager_ID"]

def norm_columns(df):
    df = df.copy()
    df.columns = [str(c).strip().replace(" ", "_") for c in df.columns]
    return df

def load_master(upload):
    if upload is None:
        return None
    xls = pd.ExcelFile(upload)
    data = {}
    for sheet in xls.sheet_names:
        data[sheet.lower()] = pd.read_excel(xls, sheet_name=sheet)
    return data

def validate(df, master):
    df = norm_columns(df)
    issues = []
    missing_cols = [c for c in REQUIRED if c not in df.columns]
    if missing_cols:
        return df, pd.DataFrame([{
            "Source_Row": "All", "Employee_ID": "", "Column": c,
            "Issue": "Required column is missing", "Value": ""
        } for c in missing_cols]), missing_cols

    def add(mask, col, issue):
        for idx in df.index[mask.fillna(False)]:
            issues.append({
                "Source_Row": int(idx)+2,
                "Employee_ID": str(df.at[idx, "Employee_ID"]),
                "Column": col,
                "Issue": issue,
                "Value": str(df.at[idx, col]) if col in df.columns else ""
            })

    # Required values
    for col in REQUIRED:
        s = df[col]
        add(s.isna() | s.astype(str).str.strip().eq(""), col, "Mandatory value is missing")

    # Duplicate employee + KPI + period combinations
    key = ["Employee_ID", "KPI", "Period"]
    dup = df.duplicated(subset=key, keep=False)
    add(dup, "Employee_ID", "Duplicate Employee_ID + KPI + Period record")

    # Target must be numeric and non-negative
    numeric_target = pd.to_numeric(df["KPI_Target"], errors="coerce")
    add(numeric_target.isna(), "KPI_Target", "KPI target must be numeric")
    add(numeric_target.lt(0), "KPI_Target", "KPI target cannot be negative")

    # Period format: YYYY-Q1 through YYYY-Q4
    period_ok = df["Period"].astype(str).str.match(r"^\d{4}-Q[1-4]$", na=False)
    add(~period_ok, "Period", "Period must use format YYYY-Q1 (example: 2026-Q4)")

    # Optional master-data checks. Expected sheet names: employees, teams, kpis
    if master:
        if "employees" in master:
            emp = norm_columns(master["employees"])
            if "Employee_ID" in emp.columns:
                valid_ids = set(emp["Employee_ID"].dropna().astype(str).str.strip())
                bad = ~df["Employee_ID"].astype(str).str.strip().isin(valid_ids)
                add(bad, "Employee_ID", "Employee_ID not found in employee master")
                # Check employee name, team and department mappings when available
                for field in ["Employee_Name", "Team", "Department"]:
                    if field in emp.columns:
                        lookup = emp.dropna(subset=["Employee_ID"]).copy()
                        lookup["Employee_ID"] = lookup["Employee_ID"].astype(str).str.strip()
                        mapping = lookup.set_index("Employee_ID")[field].astype(str).to_dict()
                        for idx in df.index:
                            eid = str(df.at[idx, "Employee_ID"]).strip()
                            if eid in mapping and str(df.at[idx, field]).strip() != mapping[eid].strip():
                                issues.append({"Source_Row": int(idx)+2, "Employee_ID": eid,
                                    "Column": field, "Issue": f"{field} does not match employee master",
                                    "Value": str(df.at[idx, field])})
        if "teams" in master and "Team" in norm_columns(master["teams"]).columns:
            allowed = set(norm_columns(master["teams"])["Team"].dropna().astype(str).str.strip())
            bad = ~df["Team"].astype(str).str.strip().isin(allowed)
            add(bad, "Team", "Team not found in team master")
        if "kpis" in master:
            kp = norm_columns(master["kpis"])
            if "KPI" in kp.columns:
                allowed = set(kp["KPI"].dropna().astype(str).str.strip())
                bad = ~df["KPI"].astype(str).str.strip().isin(allowed)
                add(bad, "KPI", "KPI not found in KPI master")
            # Optional KPI min/max target validation
            if {"KPI", "Min_Target", "Max_Target"}.issubset(kp.columns):
                limits = kp.drop_duplicates("KPI").set_index("KPI")[["Min_Target","Max_Target"]].to_dict("index")
                for idx, row in df.iterrows():
                    kpi = str(row["KPI"]).strip()
                    target = numeric_target.loc[idx]
                    if kpi in limits and pd.notna(target):
                        lo, hi = limits[kpi]["Min_Target"], limits[kpi]["Max_Target"]
                        if pd.notna(lo) and target < lo:
                            issues.append({"Source_Row": int(idx)+2, "Employee_ID": str(row["Employee_ID"]),
                                "Column":"KPI_Target","Issue":f"Target is below allowed minimum ({lo})","Value":str(row["KPI_Target"])})
                        if pd.notna(hi) and target > hi:
                            issues.append({"Source_Row": int(idx)+2, "Employee_ID": str(row["Employee_ID"]),
                                "Column":"KPI_Target","Issue":f"Target is above allowed maximum ({hi})","Value":str(row["KPI_Target"])})

    issue_df = pd.DataFrame(issues, columns=["Source_Row","Employee_ID","Column","Issue","Value"])
    bad_rows = set()
    if not issue_df.empty:
        bad_rows = {int(x)-2 for x in issue_df["Source_Row"] if str(x).isdigit() and int(x) >= 2}
    valid_df = df.loc[~df.index.isin(bad_rows)].copy()
    return valid_df, issue_df, []

def excel_bytes(sheets):
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for name, data in sheets.items():
            data.to_excel(writer, sheet_name=name[:31], index=False)
    out.seek(0)
    return out.getvalue()

st.sidebar.header("Validation setup")
st.sidebar.write("Use the standard column names shown in the template. Master data is optional but enables mapping checks.")
master_file = st.sidebar.file_uploader("Upload master data workbook (optional)", type=["xlsx"])
master = load_master(master_file) if master_file else None

st.subheader("1. Upload team Excel files")
files = st.file_uploader("Select one or more .xlsx or .csv files", type=["xlsx","csv"], accept_multiple_files=True)
if files:
    all_valid, all_issues, summaries = [], [], []
    for f in files:
        try:
            if f.name.lower().endswith(".csv"):
                raw = pd.read_csv(f)
            else:
                raw = pd.read_excel(f)
            valid, issues, missing = validate(raw, master)
            source = f.name
            if not issues.empty:
                issues.insert(0, "Source_File", source)
                all_issues.append(issues)
            if not valid.empty:
                valid.insert(0, "Source_File", source)
                all_valid.append(valid)
            summaries.append({"File":source,"Rows":len(raw),"Valid rows":len(valid),
                              "Rows with issues":len(set(issues["Source_Row"])) if not issues.empty else 0,
                              "Missing columns":", ".join(missing) if missing else "None"})
        except Exception as e:
            summaries.append({"File":f.name,"Rows":0,"Valid rows":0,"Rows with issues":0,
                              "Missing columns":f"Could not read file: {e}"})
    summary_df = pd.DataFrame(summaries)
    issues_df = pd.concat(all_issues, ignore_index=True) if all_issues else pd.DataFrame(columns=["Source_File","Source_Row","Employee_ID","Column","Issue","Value"])
    valid_df = pd.concat(all_valid, ignore_index=True) if all_valid else pd.DataFrame()
    c1,c2,c3 = st.columns(3)
    c1.metric("Files processed",len(files))
    c2.metric("Valid rows",int(summary_df["Valid rows"].sum()))
    c3.metric("Rows with issues",int(summary_df["Rows with issues"].sum()))
    st.subheader("2. Validation summary")
    st.dataframe(summary_df, use_container_width=True, hide_index=True)
    st.subheader("3. Issues to fix")
    if issues_df.empty:
        st.success("No validation issues found.")
    else:
        st.dataframe(issues_df, use_container_width=True, hide_index=True)
        st.download_button("Download error report", excel_bytes({"Validation_Errors":issues_df,"Summary":summary_df}),
                           "validation_errors.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.subheader("4. Valid records ready for review")
    if not valid_df.empty:
        st.dataframe(valid_df, use_container_width=True, hide_index=True)
        st.download_button("Download valid records", excel_bytes({"Valid_Records":valid_df}),
                           "validated_records.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.info("This starter app exports validated records for human review. Connect the final approved export to your organization's upload API/database only after testing and approval.")
else:
    st.info("Upload one or more team files to start validation.")
