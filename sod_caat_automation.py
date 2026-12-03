"""
================================================================================
SOX 404 ITGC CAATs AUTOMATION: SEGREGATION OF DUTIES (WP-ITGC-LA-04)
================================================================================
Purpose:
    Independently re-performs SAP transaction-code Segregation of Duties (SoD)
    testing across 45 ERP users and 8 incompatible privilege pairs, classifies
    mitigated vs. unmitigated exceptions, reconciles counts against the manual
    Excel workpaper (0 variance), and exports a two-tab exception report.

Inputs:
    - WP_ITGC_LA04_Segregation_of_Duties.xlsx
        * Tab '02_User_Role_Assignments' : Raw ERP user-to-T-code access matrix
        * Tab '03_SoD_Conflict_Testing'  : Manual benchmark & compensating controls

Outputs:
    - sod_exceptions.xlsx
        * Tab 'IPE_&_Summary' : Population completeness & 0-variance tie-out
        * Tab 'SoD_Conflicts' : Filtered list of 7 users with SoD conflicts
================================================================================
"""

import pandas as pd


# ==============================================================================
# STEP 1: CONFIGURATION & SOURCE POPULATION INGESTION (IPE)
# ==============================================================================
# Store the source workbook name as a constant so future period updates only
# require changing one line.
WORKBOOK = "WP_ITGC_LA04_Segregation_of_Duties.xlsx"

# Load the raw SAP user access dump (45 rows x 17 columns).
# Treating this as our primary Information Produced by the Entity (IPE) ensures
# we test raw access assignments directly rather than relying on Excel formulas.
user_role = pd.read_excel(WORKBOOK, sheet_name="02_User_Role_Assignments")

# Load the manual testing tab as our reconciliation benchmark and lookup source
# for verified compensating controls.
# skiprows=6 ignores the top 6 title/summary rows so Row 7 becomes the header.
excel_ref = pd.read_excel(
    WORKBOOK,
    sheet_name="03_SoD_Conflict_Testing",
    skiprows=6,
)


# ==============================================================================
# STEP 2: DEFINE THE SAP SEGREGATION OF DUTIES (SoD) CONFLICT MATRIX
# ==============================================================================
# Decouple audit rules from testing logic using a dictionary:
#   Key   -> Output column name matching the manual workpaper header
#   Value -> Tuple of two incompatible SAP T-codes (Authorization vs. Custody/Execution)
sod_rules = {
    "SoD-01: Vendor + Pay": ("Create Vendor (XK01)", "Release Payment (F110)"),
    "SoD-02: PO + Receipt": ("Create PO (ME21N)", "Goods Receipt (MIGO)"),
    "SoD-03: Vendor + Invoice": ("Create Vendor (XK01)", "Approve Invoice (MIRO)"),
    "SoD-04: Post + Approve JE": ("Post JE (FB50)", "Approve JE (FV50)"),
    "SoD-05: Cust + Credit": ("Create Customer (XD01)", "Issue Credit Memo (VF01)"),
    "SoD-06: Cash + Credit": ("Apply Cash (F-28)", "Issue Credit Memo (VF01)"),
    "SoD-07: Edit + Run Pay": ("Edit Payroll (PA30)", "Run Payroll (PC00)"),
    "SoD-08: IT Admin + JE": ("Admin Security (PFCG)", "Post JE (FB50)"),
}


# ==============================================================================
# STEP 3: VECTORIZED SoD CONFLICT TESTING
# ==============================================================================
# Loop through all 8 rules and evaluate all 45 users simultaneously (vectorized).
for rule_name, (col_a, col_b) in sod_rules.items():
    # Defensive string cleaning (.astype(str).str.strip()) prevents silent false
    # negatives caused by blank cells (NaN) or trailing spaces (e.g., "Yes ").
    # Both sides must be wrapped in parentheses because '&' binds tighter than '=='.
    is_conflict = (
        (user_role[col_a].astype(str).str.strip() == "Yes")
        & (user_role[col_b].astype(str).str.strip() == "Yes")
    )

    # Translate the True/False Boolean mask into human-readable audit labels.
    user_role[rule_name] = is_conflict.map({
        True: "CONFLICT",
        False: "OK",
    })

# Capture the 8 newly created result column names in a list.
sod_cols = list(sod_rules.keys())

# Scan horizontally across each user's row (axis=1) to flag any user who
# triggered at least one "CONFLICT" across the 8 rules (7 users total).
has_conflict = (user_role[sod_cols] == "CONFLICT").any(axis=1)


# ==============================================================================
# STEP 4: COMPENSATING CONTROL LOOKUP & FINAL AUDIT DISPOSITION
# ==============================================================================
# Extract only the join key and compensating control status from excel_ref
# (similar to an XLOOKUP) so we don't duplicate descriptive columns.
mitigation_lookup = excel_ref[["ERP User ID", "Compensating Control Verified?"]]

# Left-join onto user_role so all 45 ERP users remain in the population.
sod_tested = user_role.merge(mitigation_lookup, on="ERP User ID", how="left")

# Mask 1: User has an SoD conflict AND management's compensating control starts
# with "YES" (e.g., "Yes" or "Yes - Secondary Review").
# Note: '.str[:3]' slices the first 3 characters of each cell's string;
# omitting '.str' would slice the first 3 rows of the DataFrame instead.
is_mitigated = has_conflict & (
    sod_tested["Compensating Control Verified?"]
    .astype(str)
    .str.strip()
    .str.upper()
    .str[:3]
    == "YES"
)

# Mask 2: User has an SoD conflict AND is NOT ('~') mitigated (6 users total).
is_unmitigated = has_conflict & ~is_mitigated

# Assign the 3-tier Final Audit Disposition using targeted .loc[] filtering:
#   1. Default all 45 rows to clean ("No Action Required").
#   2. Overwrite mitigated conflict rows (1 user).
#   3. Overwrite unmitigated conflict rows requiring remediation (6 users).
sod_tested["Final Audit Disposition"] = "No Action Required"
sod_tested.loc[is_mitigated, "Final Audit Disposition"] = "MITIGATED (Compensating Control)"
sod_tested.loc[is_unmitigated, "Final Audit Disposition"] = "DEFICIENCY - REMEDIATE"

# Filter the 45-user table down to just the 7 users with SoD conflicts for
# exception reporting (must run AFTER adding Final Audit Disposition).
conflict_df = sod_tested[has_conflict]


# ==============================================================================
# STEP 5: IPE COMPLETENESS TIE-OUT & EXCEL WORKPAPER EXPORT
# ==============================================================================
# Build a reconciliation table comparing independent Python counts against the
# manual Excel workpaper to satisfy PCAOB / SOX 404 re-performance standards.
summary_df = pd.DataFrame({
    "Control / Population Metric": [
        "Total ERP Users Tested (02_User_Role_Assignments)",
        "Total Raw SoD Conflict Users",
        "Mitigated Conflicts (Compensating Control)",
        "Unmitigated Control Deficiencies (Remediate)",
    ],
    "Python_CAAT_Count": [
        len(sod_tested),
        len(conflict_df),
        int(is_mitigated.sum()),
        int(is_unmitigated.sum()),
    ],
    "Excel_Workpaper_Count": [
        len(excel_ref),
        int((excel_ref["Final Audit Disposition"] != "No Action Required").sum()),
        int((excel_ref["Final Audit Disposition"] == "MITIGATED (Compensating Control)").sum()),
        int((excel_ref["Final Audit Disposition"] == "DEFICIENCY - REMEDIATE").sum()),
    ],
})

# Calculate row-by-row variance (must equal 0 across all four metrics).
summary_df["Variance"] = (
    summary_df["Python_CAAT_Count"] - summary_df["Excel_Workpaper_Count"]
)

# Export both the reconciliation summary and the filtered exception schedule into
# a single two-tab Excel workbook. index=False omits pandas's 0..N row numbers.
with pd.ExcelWriter("sod_exceptions.xlsx", engine="openpyxl") as writer:
    summary_df.to_excel(writer, sheet_name="IPE_&_Summary", index=False)
    conflict_df.to_excel(writer, sheet_name="SoD_Conflicts", index=False)

# Print the tie-out table to the terminal for immediate visual verification.
print(summary_df.to_string(index=False))