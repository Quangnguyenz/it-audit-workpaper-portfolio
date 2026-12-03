"""
================================================================================
SOX 404 ITGC CAATs AUTOMATION: CHANGE MANAGEMENT & SDLC (WP-ITGC-CM-01)
================================================================================
Purpose:
    Independently re-performs SOX 404 Program Change Management testing across
    two audit objectives:
      1. Population Completeness: Reconciles 188 CI/CD production deployment
         logs against 185 ServiceNow change tickets to detect unauthorized/
         untracked production pushes (3 exceptions: DEP-59901 to DEP-59903).
      2. Sample Operating Effectiveness: Tests 25 sampled production changes
         across 5 SDLC control attributes (Attr A through Attr E), identifying
         3 sample exceptions (12.0% deviation rate) and tying out all counts
         against the manual Excel workpaper with 0 variance.

Inputs:
    - WP_ITGC_CM01_Change_Management_SDLC.xlsx
        * Tab '01_Change_Population'   : 185 ServiceNow Change Requests (IPE 1)
        * Tab '02_SDLC_Sample_Testing' : 25 sampled changes & manual benchmark
        * Tab '03_CICD_Deploy_Logs'    : 188 GitHub Actions deploy logs (IPE 2)

Outputs:
    - cm_exceptions.xlsx
        * Tab 'IPE_&_Summary'         : Completeness & sample tie-out (0 variance)
        * Tab 'Unapproved_Prod_Pushes': 3 CI/CD deploys missing ServiceNow tickets
        * Tab 'SDLC_Sample_Exceptions': 3 sampled changes failing SDLC controls
================================================================================
"""

import pandas as pd


# ==============================================================================
# STEP 1: CONFIGURATION & SOURCE POPULATION INGESTION (IPE)
# ==============================================================================
WORKBOOK = "WP_ITGC_CM01_Change_Management_SDLC.xlsx"

# Load the two independent system extracts for completeness reconciliation
pop_df = pd.read_excel(WORKBOOK, sheet_name="01_Change_Population")
cicd_df = pd.read_excel(WORKBOOK, sheet_name="03_CICD_Deploy_Logs")

# Load the 25-item sample testing sheet (skiprows=5 skips the title/summary block
# so Row 6 becomes the DataFrame header).
excel_sample_ref = pd.read_excel(
    WORKBOOK,
    sheet_name="02_SDLC_Sample_Testing",
    skiprows=5,
)


# ==============================================================================
# STEP 2: POPULATION COMPLETENESS RECONCILIATION (CI/CD LOGS VS. SERVICENOW)
# ==============================================================================
# Left-join CI/CD deployment logs (188 rows) onto ServiceNow Change Tickets (185 rows)
# using indicator=True to detect production pushes lacking an approved change ticket.
completeness_df = cicd_df.merge(
    pop_df[["Change Ticket ID", "Change Type", "Mgmt Approver"]],
    left_on="Linked Change Ticket",
    right_on="Change Ticket ID",
    how="left",
    indicator=True,
)

# Flag any deployment where no matching Change Ticket ID was found in ServiceNow
is_unapproved_push = completeness_df["_merge"] == "left_only"
completeness_df["Python_Reconciliation"] = is_unapproved_push.map({
    True: "EXCEPTION: Unapproved Prod Push",
    False: "Matched to ServiceNow",
})

# Filter down to the 3 unauthorized production deployments (DEP-59901 to DEP-59903)
unapproved_pushes_df = completeness_df[is_unapproved_push].drop(columns=["_merge"])


# ==============================================================================
# STEP 3: SAMPLE OPERATING EFFECTIVENESS TESTING (5 SDLC CONTROL ATTRIBUTES)
# ==============================================================================
# Start from the clean sample attributes (first 13 columns) so Python evaluates
# every attribute independently rather than reading Excel formula outputs.
sample_cols = list(excel_sample_ref.columns[:13])
sdlc_df = excel_sample_ref[sample_cols].copy()

# Convert timestamp strings to true datetime objects for chronological comparison
timestamp_cols = ["Dev Sign-Off TS", "Peer Approval TS", "Mgmt Approval TS", "Prod Push TS"]
for col in timestamp_cols:
    sdlc_df[col] = pd.to_datetime(sdlc_df[col], errors="coerce")

# Attribute A: Linked GitHub PR exists (not MISSING) AND Developer Sign-Off timestamp present
attr_a_pass = (
    (sdlc_df["GitHub PR ID"].astype(str).str.strip() != "MISSING")
    & sdlc_df["Dev Sign-Off TS"].notna()
)
sdlc_df["Attr A: Ticket & Dev Sign-Off"] = attr_a_pass.map({
    True: "PASS",
    False: "FAIL: Missing Ticket/Sign-off",
})

# Attribute B: Segregation of Duties in Code Review (Peer Reviewer != Developer & timestamp present)
dev_clean = sdlc_df["Developer"].astype(str).str.strip()
reviewer_clean = sdlc_df["Peer Reviewer"].fillna("").astype(str).str.strip()
attr_b_pass = (
    (reviewer_clean != "")
    & (reviewer_clean != dev_clean)
    & sdlc_df["Peer Approval TS"].notna()
)
sdlc_df["Attr B: Peer Review SoD"] = attr_b_pass.map({
    True: "PASS",
    False: "FAIL: Self-Approval / No Peer",
})

# Attribute C: Automated CI/CD unit & integration tests passed prior to deployment
attr_c_pass = (
    sdlc_df["CI/CD Automated Test Log"].astype(str).str.strip().str.upper().str[:4] == "PASS"
)
sdlc_df["Attr C: Automated Tests Pass"] = attr_c_pass.map({
    True: "PASS",
    False: "FAIL: CI/CD Test Failed",
})

# Attribute D: Management/CAB approval occurred chronologically BEFORE production push
attr_d_pass = (
    sdlc_df["Mgmt Approval TS"].notna()
    & sdlc_df["Prod Push TS"].notna()
    & (sdlc_df["Mgmt Approval TS"] < sdlc_df["Prod Push TS"])
)
sdlc_df["Attr D: Approved Pre-Prod"] = attr_d_pass.map({
    True: "PASS",
    False: "FAIL: Pushed Pre-Approval",
})

# Attribute E: Restricted Production Access (deployed exclusively by automated CI/CD service account)
attr_e_pass = (
    sdlc_df["Prod Pipeline Actor"].astype(str).str.strip() == "svc_github_actions"
)
sdlc_df["Attr E: Prod Access Segregated"] = attr_e_pass.map({
    True: "PASS",
    False: "FAIL: Manual Dev Prod Push",
})

# Overall Sample Result: PASS only if all 5 attributes passed; otherwise EXCEPTION
attr_cols = [
    "Attr A: Ticket & Dev Sign-Off",
    "Attr B: Peer Review SoD",
    "Attr C: Automated Tests Pass",
    "Attr D: Approved Pre-Prod",
    "Attr E: Prod Access Segregated",
]
has_sample_exception = (sdlc_df[attr_cols] != "PASS").any(axis=1)
sdlc_df["Overall Sample Result"] = has_sample_exception.map({
    True: "EXCEPTION",
    False: "PASS",
})

# Filter down to the 3 sample exceptions (SMP-05, SMP-13, SMP-20)
sample_exceptions_df = sdlc_df[has_sample_exception]


# ==============================================================================
# STEP 4: IPE COMPLETENESS & SAMPLE RECONCILIATION (0-VARIANCE TIE-OUT)
# ==============================================================================
summary_df = pd.DataFrame({
    "Control / Population Metric": [
        "ServiceNow Closed Prod Changes (01_Change_Population)",
        "CI/CD Production Deploy Logs (03_CICD_Deploy_Logs)",
        "Completeness Exceptions: Unapproved Prod Pushes",
        "SDLC Sample Size Tested (02_SDLC_Sample_Testing)",
        "Sample Conforming Changes (PASS)",
        "Sample Control Exceptions (EXCEPTION)",
    ],
    "Python_CAAT_Count": [
        len(pop_df),
        len(cicd_df),
        len(unapproved_pushes_df),
        len(sdlc_df),
        int((sdlc_df["Overall Sample Result"] == "PASS").sum()),
        len(sample_exceptions_df),
    ],
    "Excel_Workpaper_Count": [
        len(pop_df),
        len(cicd_df),
        int((cicd_df["ServiceNow Ticket Reconciliation"] != "Matched to ServiceNow").sum()),
        len(excel_sample_ref),
        int((excel_sample_ref["Overall Sample Result"] == "PASS").sum()),
        int((excel_sample_ref["Overall Sample Result"] == "EXCEPTION").sum()),
    ],
})

summary_df["Variance"] = (
    summary_df["Python_CAAT_Count"] - summary_df["Excel_Workpaper_Count"]
)


# ==============================================================================
# STEP 5: EXPORT MULTI-TAB AUDIT EXCEPTION WORKPAPER
# ==============================================================================
with pd.ExcelWriter("cm_exceptions.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="IPE_&_Summary", index=False)
    unapproved_pushes_df.to_excel(writer, sheet_name="Unapproved_Prod_Pushes", index=False)
    sample_exceptions_df.to_excel(writer, sheet_name="SDLC_Sample_Exceptions", index=False)

print(summary_df.to_string(index=False))