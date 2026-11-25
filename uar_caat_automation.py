import pandas as pd

# 1. Load source populations (IPE) from WP_ITGC_LA02_User_Access_Review.xlsx
WORKBOOK = "WP_ITGC_LA02_User_Access_Review.xlsx"
hr_df = pd.read_excel(WORKBOOK, sheet_name="01_HR_Roster")
erp_df = pd.read_excel(WORKBOOK, sheet_name="02_ERP_Dump")
excel_ref = pd.read_excel(WORKBOOK, sheet_name="03_Exception_Testing").dropna(subset=["ERP User ID"])

# 2. Left-join ERP accounts against HR master roster on Employee ID
uar = erp_df.merge(hr_df, on="Employee ID", how="left", indicator=True)
uar["Last Login Date"] = pd.to_datetime(uar["Last Login Date"], errors="coerce")
uar["Termination Date"] = pd.to_datetime(uar["Termination Date"], errors="coerce")

CUTOFF_DATE = pd.to_datetime("2026-07-03")
is_active = uar["Account Status"].astype(str).str.strip() == "Active"

# 3. Replicate exact SOX 404 ITGC Exception Rules from WP_ITGC_LA02_User_Access_Review.xlsx
is_orphan = is_active & (uar["_merge"] == "left_only")
is_separated = is_active & (uar["Employment Status"].astype(str).str.strip() == "Separated")
uar["Test 1: Deprovisioning"] = "OK"
uar.loc[is_orphan, "Test 1: Deprovisioning"] = "EXCEPTION: Active Orphan"
uar.loc[is_separated, "Test 1: Deprovisioning"] = "EXCEPTION: Terminated Yet Active"

is_no_mfa = is_active & (uar["MFA Enforced"].astype(str).str.strip() == "No")
uar["Test 2: MFA Compliance"] = is_no_mfa.map({True: "EXCEPTION: MFA Not Enforced", False: "OK"})

is_stale = is_active & (uar["Last Login Date"] < CUTOFF_DATE)
uar["Test 3: Stale Account (>90d)"] = is_stale.map({True: "EXCEPTION: Dormant Account", False: "OK"})

is_priv_role = uar["Assigned Role"].astype(str).str.strip().isin(["SysAdmin", "SuperUser"])
is_non_it = uar["Department"].fillna("").astype(str).str.strip() != "Information Technology"
uar["Test 4: Privileged Access"] = (is_priv_role & is_non_it).map(
    {True: "EXCEPTION: Non-IT Privileged Access", False: "OK"}
)

test_cols = [
    "Test 1: Deprovisioning",
    "Test 2: MFA Compliance",
    "Test 3: Stale Account (>90d)",
    "Test 4: Privileged Access",
]
has_exception = (uar[test_cols] != "OK").any(axis=1)
uar["Audit Finding Flag"] = has_exception.map({True: "DEFICIENCY IDENTIFIED", False: "CONFORMS"})
exceptions_df = uar[has_exception].drop(columns=["_merge"])

# 4. Build IPE & Control Reconciliation Summary (Python CAATs vs. Excel Workpaper)
summary_df = pd.DataFrame({
    "Control / Population Metric": [
        "Total ERP Accounts Tested (02_ERP_Dump)",
        "Total HR Roster Records (01_HR_Roster)",
        "Test 1a: Active Orphan Accounts",
        "Test 1b: Terminated Yet Active Accounts",
        "Test 2: MFA Not Enforced",
        "Test 3: Dormant Account (>90d)",
        "Test 4: Non-IT Privileged Access",
        "Total DEFICIENCY IDENTIFIED Accounts",
    ],
    "Python_CAAT_Count": [
        len(uar),
        len(hr_df),
        int((uar["Test 1: Deprovisioning"] == "EXCEPTION: Active Orphan").sum()),
        int((uar["Test 1: Deprovisioning"] == "EXCEPTION: Terminated Yet Active").sum()),
        int((uar["Test 2: MFA Compliance"] == "EXCEPTION: MFA Not Enforced").sum()),
        int((uar["Test 3: Stale Account (>90d)"] == "EXCEPTION: Dormant Account").sum()),
        int((uar["Test 4: Privileged Access"] == "EXCEPTION: Non-IT Privileged Access").sum()),
        int((uar["Audit Finding Flag"] == "DEFICIENCY IDENTIFIED").sum()),
    ],
    "Excel_Workpaper_Count": [
        len(excel_ref),
        len(hr_df),
        int((excel_ref["Test 1: Deprovisioning"] == "EXCEPTION: Active Orphan").sum()),
        int((excel_ref["Test 1: Deprovisioning"] == "EXCEPTION: Terminated Yet Active").sum()),
        int((excel_ref["Test 2: MFA Compliance"] == "EXCEPTION: MFA Not Enforced").sum()),
        int((excel_ref["Test 3: Stale Account (>90d)"] == "EXCEPTION: Dormant Account").sum()),
        int((excel_ref["Test 4: Privileged Access"] == "EXCEPTION: Non-IT Privileged Access").sum()),
        int((excel_ref["Audit Finding Flag"] == "DEFICIENCY IDENTIFIED").sum()),
    ],
})
summary_df["Variance"] = summary_df["Python_CAAT_Count"] - summary_df["Excel_Workpaper_Count"]

# 5. Export formatted audit workpaper
with pd.ExcelWriter("audit_exceptions.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="IPE_&_Summary", index=False)
    exceptions_df.to_excel(writer, sheet_name="UAR_Exceptions", index=False)

print(summary_df.to_string(index=False))