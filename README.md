# SOX 404 IT General Controls (ITGC) & Application Controls Workpaper Portfolio

A collection of standardized public accounting audit workpapers and Python Computer-Assisted Audit Techniques (CAATs) demonstrating end-to-end ITGC walkthroughs, Information Produced by the Entity (IPE) completeness validation, automated population testing, and SOX 404 deficiency evaluation across enterprise financial systems (SAP S/4HANA, Workday HRIS, ServiceNow, and GitHub Actions CI/CD).

---

## Portfolio Index

| Workpaper Ref       | Control Area                                                                    | In-Scope Systems                                                    | Methodology & Sample Size                                                                                | Key Exceptions & Conclusion                                                                                                                                                                          | Files                                                                                                                                       |
| :------------------ | :------------------------------------------------------------------------------ | :------------------------------------------------------------------ | :------------------------------------------------------------------------------------------------------- | :--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | :------------------------------------------------------------------------------------------------------------------------------------------ |
| **`WP-LA-02-UAR`**  | **Logical Access:** Periodic User Access Review & Deprovisioning (`ITGC-LA-02`) | SAP S/4HANA (`SUIM`), Workday HRIS                                  | **100% Population CAATs** (150 ERP extract rows / 148 unique user IDs reconciled against 140 HR records) | **Ineffective:** Flagged 4 separated employees still active in ERP, active accounts bypassing MFA, dormant accounts (>90 days), and unauthorized non-IT `SuperUser` access (17 unique deficiencies). | [Excel](WP_ITGC_LA02_User_Access_Review.xlsx) \| [Memo PDF](WP_ITGC_LA02_User_Access_Review.pdf) \| [Python](uar_caat_automation.py)        |
| **`WP-CM-01-SDLC`** | **Change Management:** SDLC Pipeline & Release Controls (`ITGC-CM-01`)          | ServiceNow Change Mgmt, GitHub Actions CI/CD, SAP, Billing, Payroll | **Completeness Reconciliation** (188 CI/CD logs vs. 185 tickets) + **25-Item Attribute Sample**          | **Ineffective:** Identified 3 untracked direct-to-prod pushes (`DEP-59901`–`59903`) and 3 sample deviations (pre-approval deployment, self-approved PR, and manual override of failed unit tests).   | [Excel](WP_ITGC_CM01_Change_Management_SDLC.xlsx) \| [Memo PDF](WP_ITGC_CM01_Change_Management_SDLC.pdf) \| [Python](cm_caat_automation.py) |
| **`WP-LA-04-SOD`**  | **Application Access:** ERP Segregation of Duties Matrix (`ITGC-LA-04`)         | SAP S/4HANA (`USR02`, `AGR_USERS`, `AGR_1251`)                      | **10×10 Pairwise Conflict Matrix** across 8 toxic T-code pairs tested over 45 active ERP users           | **Ineffective:** Flagged 7 users with toxic combinations—1 mitigated via monthly CFO review of JEs >$5,000, and 6 unmitigated deficiencies across P2P, O2C, Payroll, and IT Security.                | [Excel](WP_ITGC_LA04_Segregation_of_Duties.xlsx) \| [Memo PDF](WP_ITGC_LA04_Segregation_of_Duties.pdf) \| [Python](sod_caat_automation.py)  |

---

## Workpaper Architecture & Audit Methodology

Every workbook follows a consistent four-tab public accounting documentation standard:

1. **`Audit_Memo`:** Documents control objectives, walkthrough narratives, IPE completeness and accuracy procedures, AICPA/PCAOB sampling rationale, root-cause exception write-ups (Condition, Criteria, Cause, Risk), and operating effectiveness conclusions.
2. **`01_Source_Population / Ruleset`:** Baseline system extracts or audit criteria (Workday census, ServiceNow ticket log, or 10×10 SAP T-code SoD matrix).
3. **`02_Target_Population / Sample`:** Granular ERP user dumps, sampled change tickets, or flattened binary (`Yes`/`No`) user-to-T-code entitlement tables.
4. **`03_Automated_Testing_Schedule`:** Dynamic CAATs schedules utilizing `XLOOKUP`, nested `IF/AND` attribute logic, ISO timestamp sequencing, and `COUNTIF` executive roll-up summaries to eliminate manual ticking-and-tying errors.

---

## Python CAAT Automation Suite (`pandas` & `openpyxl`)

To complement the Excel workpapers and eliminate manual sampling risk, each ITGC domain includes a standalone Python CAAT script that ingests the raw system exports, enforces IPE completeness tie-outs, executes control logic, and exports formatted exception workbooks with **0 variance** against the manual schedules:

| Script                                                 | Target Workpaper | Automated Control Logic & Tie-Out Summary                                                                                                                                                                                  | Exception Output        |
| :----------------------------------------------------- | :--------------- | :------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | :---------------------- |
| **[`uar_caat_automation.py`](uar_caat_automation.py)** | `WP-LA-02-UAR`   | Reconciles ERP accounts against 140 HR records; flags orphan accounts (8), post-termination access (4), MFA bypasses (4), dormant accounts >90d (6), and non-IT privileged roles (6) across **17 unique deficiencies**.    | `audit_exceptions.xlsx` |
| **[`cm_caat_automation.py`](cm_caat_automation.py)**   | `WP-CM-01-SDLC`  | Performs left-join completeness check across 188 GitHub Actions deploy logs vs. 185 ServiceNow tickets (flagging 3 untracked pushes `DEP-59901`–`DEP-59903`) and tests 5 SDLC attributes across 25 samples (3 exceptions). | `cm_exceptions.xlsx`    |
| **[`sod_caat_automation.py`](sod_caat_automation.py)** | `WP-LA-04-SOD`   | Evaluates 45 SAP users against 8 toxic T-code conflict pairs (`XK01/F110`, `FB50/FV50`, `PFCG/FB50`, etc.), verifies documented compensating controls, and reconciles 1 mitigated vs. 6 unmitigated conflicts.             | `sod_exceptions.xlsx`   |

---

## Core Technical & Audit Competencies Demonstrated

- **SOX 404 & PCAOB AS 2201 / AICPA AU-C 330:** Risk-based scoping, IPE source validation, attribute sampling vs. 100% population analytics, compensating control evaluation, and linking ITGC deficiencies to substantive year-end audit procedures.
- **ERP & DevOps Environments:** SAP S/4HANA financial transaction codes (`XK01`, `ME21N`, `MIGO`, `MIRO`, `F110`, `FB50`, `FV50`, `VF01`, `F-28`, `PA30`, `PC00`, `PFCG`), ServiceNow Change Management workflows, and GitHub branch protection / CI/CD pipeline segregation (`svc_github_actions`).
- **Audit Analytics (CAATs):** Automated exception flagging, cross-system reconciliation, and dynamic summary reporting implemented in both dynamic Excel schedules and Python (`pandas`, `openpyxl`) CAAT scripts with automated zero-variance reconciliation.

---

## Author

**Tran Dang Quang (Thomas) Nguyen**

- Passed all 4 sections of the Uniform CPA Examination
- M.A.S. in Computer Science Candidate, University of Pennsylvania | B.S. in Accounting, Western Governors University
- Certifications: CompTIA Security+, Network+, A+
- [LinkedIn](https://www.linkedin.com/in/thomas-nguyen-bio)
