import pandas as pd
WORKBOOK = "WP_ITGC_LA04_Segregation_of_Duties.xlsx"
user_role = pd.read_excel(WORKBOOK, sheet_name="02_User_Role_Assignments")
excel_ref = pd.read_excel(WORKBOOK, sheet_name="03_SoD_Conflict_Testing", skiprows=6)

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

for rule_name, (col_a, col_b) in sod_rules.items():
    is_conflict = (user_role[col_a].astype(str).str.strip() == "Yes") & (user_role[col_b].astype(str).str.strip() == "Yes")
    user_role[rule_name] = is_conflict.map({
        True: "CONFLICT",
        False: "OK"
    })

sod_cols = list(sod_rules.keys())

has_conflict = (user_role[sod_cols] == "CONFLICT").any(axis=1)
conflict_df = user_role[has_conflict]

mitigation_lookup = excel_ref[["ERP User ID", "Compensating Control Verified?"]]
sod_tested = user_role.merge(mitigation_lookup, on="ERP User ID", how="left")

is_mitigated = has_conflict & (
    sod_tested["Compensating Control Verified?"].astype(str).str.strip().str.upper() == "YES"
)

is_unmitigated = has_conflict & ~is_mitigated

sod_tested["Compensating Control Verified?"] = "No Action Required"
sod_tested.loc[is_mitigated, "Final Audit Disposition"] = "MITIGATED (Compensating Control)"
sod_tested.loc[is_unmitigated, "Final Audit Disposition"] = "DEFICIENCY - REMEDIATE"

print("is mitigated: ", len(is_mitigated))
print("is unmitigated: ", len(is_unmitigated))
print("excel reference deficiencies: ", sum(excel_ref["Final Audit Disposition"].astype(str).str.strip()=="DEFICIENCY - REMEDIATE"))