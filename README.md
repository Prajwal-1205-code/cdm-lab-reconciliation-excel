# Clinical Trial CDM & Bidirectional Lab Reconciliation (Excel)

End-to-end **Clinical Data Management (CDM)** quality-review, edit-check, query-management, and **bidirectional lab vendor reconciliation** workbook built in Microsoft Excel on a simulated multi-site clinical trial dataset (**72,889 EDC rows** vs. **56,612 central lab vendor rows**).

> **Note:** All datasets, subject IDs, query responses, and AE coding mappings in this repository are **simulated** for educational and portfolio demonstration purposes. No real patient, site, or sponsor data is included.

![Dashboard](dashboard.png)

## Key Metrics (Post-Cleaning)

| Metric | Value | Notes |
| :--- | :---: | :--- |
| **Unique Subjects** | `1,700` | `1,706` total rows (`6` duplicate rows flagged) |
| **Active Sites** | `24` | Multi-site screening window: Feb 3 – Nov 29, 2025 |
| **Total EDC Rows** | `72,889` | `1,706` Subjects · `11,129` Visits · `3,212` AE · `56,842` Labs |
| **Vendor Lab Rows** | `56,612` | Reconciled bidirectionally against EDC `Labs` |
| **Lab Match Rate** | `99.1%` | `56,104` exact matches across `56,622` unique non-duplicate EDC labs |
| **AE Coding Rate** | `100%` | `3,212 / 3,212` coded (simulated dictionary) |
| **Demonstration Queries** | `11` | `5` Open · `3` Closed · `3` Answered |

## Bidirectional Lab Reconciliation (`Labs` vs. `VendorLabs`)

Before matching, `680` text-stored collection dates were standardized, `94` Creatinine values reported in `umol/L` were normalized to `mg/dL`, `220` appended duplicate lab records (`159` exact + `61` conflicting values) were excluded, and `7` case/whitespace `SubjectID` mismatches were fixed with `TRIM`/`UPPER`.

| Reconciliation Result | Count | Breakdown |
| :--- | :---: | :--- |
| **Exact Match** | `56,104` | `99.1%` of non-duplicate EDC lab records |
| **Value Mismatch** | `320` | `120` true value differences + `160` EDC blanks + `40` impossible values |
| **Missing in EDC** | `108` | `90` missing records + `18` true orphan EDC `SubjectID`s (vendor holds correct ID) |
| **Missing in Vendor** | `100` | Excludes the `18` true orphan EDC `SubjectID`s already counted above |
| **Date Mismatch** | `80` | Exact collection date discrepancies between EDC and vendor extract |

## Edit Checks & Data Quality Summary

Every check below is live formula-driven in the `Receipt` tab.

| Domain | Check | Count | Notes |
| :--- | :--- | :---: | :--- |
| **Subjects** | Duplicate Subjects | `6` | Flagged prior to unique subject checks |
| **Subjects** | Age Outside 18–75 / Missing | `11` / `6` | Protocol inclusion range: 18–75 years |
| **Subjects** | ICF Date Missing / After Screening | `8` / `22` | Consent must precede screening |
| **Subjects** | Screening Window Fail (`>14` Days) | `45` | Day 1 beyond 14 days from screening |
| **Subjects** | Sex Coded Inconsistently | `17` | Case/spacing variants of `M` / `F` |
| **Subjects** | SubjectID Trailing Space | `15` | Caught via `LEN` vs. `LEN(TRIM(...))` |
| **Visits** | Text Visit Dates Cleaned | `133` | `0` text dates & `0` conversion errors left |
| **Visits** | Impossible SBP (`<70` or `>250`) / Missing | `30` / `40` | Observed SBP Range `12 / 300 mmHg` |
| **Visits** | DBP > SBP (excl. Impossible SBP) | `24` | `20` seeded + `4` natural (`17` Impossible SBP overlaps excluded) |
| **Visits** | Visits Out of Window | `270` | CDISC no-Day-0 logic (`7,459` in window) |
| **AE** | AE Start Before ICF Date | `25` | Cross-sheet check vs. `Subjects` ICF date |
| **AE** | AE End Before Start Date | `30` | `472` ongoing AEs (blank end date) excluded from errors |
| **AE** | AE for Subject Not in Subjects | `12` | Unmatched subject reference |
| **AE** | AE Severity Missing | `20` | Mandatory field per protocol rules |
| **AE** | Serious Coded Yes/No (not `Y`/`N`) | `64` | Non-standard coding format |
| **AE** | Serious = `Y` & Mild Severity | `36` | `15` seeded + `21` natural simulated review cases |
| **Labs** | Lab SubjectID Mismatch (Raw) | `25` | `7` fixed by `TRIM`/`UPPER` + `18` true orphans |
| **Labs** | Lab Duplicates (incl. 61 Conflicts) | `220` | Excluded from reconciliation match rate |
| **Labs** | Lab Date Stored as Text | `680` | Standardized before matching |
| **Labs** | Creatinine Reported in `umol/L` | `94` | Unit-harmonized prior to value comparison |
| **Labs** | Impossible Lab Value | `40` | Negative, `0`, `9999`, or WBC `150` |
| **Labs** | Lab Result Blank (Missing) | `160` | Included in `320` Value Mismatch total |

## Query Management & Representative Workflows

The `Queries` tab demonstrates end-to-end CDM query tracking (`QueryID`, `Subject`, `Sheet`, `RecordID`, `SentTo`, `Issue`, `QueryText`, `DateSent`, `Status`, `Priority`, `Response`, `Outcome`, `DaysOpen`,`As_of_Date` ) across **11 representative queries** (`5` Open, `3` Closed, `3` Answered):

- **Data discrepancy examples:** Missing ICF date (`IN-102-034`), orphan lab `SubjectID` typo (`L005200` / `IN-124-O11`), ICF after screening (`IN-102-050`), age outside range (`IN-105-096`), impossible SBP (`V007292`), DBP > SBP (`V011009`), out-of-window visit (`V010920`), AE date inversion (`AE02462`), AE before ICF (`AE00681`), conflicting duplicate lab (`L056633`), and EDC vs. vendor hemoglobin mismatch (`L008388`).
- Days open is calculated against a fixed As_of_Date (Queries!N2), so the values do not change when the file is opened.

## Excel Techniques & CDM Concepts Demonstrated

- **Data cleaning & standardization:** `TRIM`, `UPPER`, `EXACT`, `ISTEXT`/`ISERROR` date conversion, unit normalization (`umol/L` → `mg/dL`).
- **Cross-sheet edit checks:** `COUNTIFS`, `SUMPRODUCT`, `MATCH`/`ISNUMBER`, duplicate detection, CDISC **no-Day-0** Study Day window calculations.
- **Bidirectional reconciliation:** Composite key matching (`SubjectID|VisitName|TestName`) in both directions (`Labs → VendorLabs` and `VendorLabs → Labs`).
- **Reporting & auditability:** Structured Excel Tables, formula-driven `Receipt` summary, `Dashboard Data` chart source, executive KPI Dashboard, and simulated Query Log.

## Repository Contents

- `clinical_trial_cdm_workbook.xlsx` — Complete Excel workbook (`Sites`, `Subjects`, `Visits`, `AE`, `Labs`, `VendorLabs`, `AE_Coding_Dictionary`, `Protocol_Rules`, `Data_Dictionary`, `Queries`, `Receipt`, `Dashboard Data`, `Dashboard`).
- `Dashboard.pdf` — Exported PDF snapshot of the CDM Dashboard.
- `dashboard.png` — Dashboard preview image embedded above.
- `README.md` — Project documentation and verified reconciliation summary.

> **Note:** Excel version: Requires Microsoft 365 or Excel 2021 or later (uses XLOOKUP and UNIQUE).

## Contact

- **Author:** Prajwal Acharya (Pharm.D, 2026)
- **Portfolio:** [prajwal-1205-code.github.io](https://prajwal-1205-code.github.io)
- **LinkedIn:** [linkedin.com/in/prajwalacharya1205](https://www.linkedin.com/in/prajwalacharya1205)
