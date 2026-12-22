# Clinical Trial CDM Workbook: Edit Checks, Query Tracking and Lab Reconciliation (Excel)

A Microsoft Excel workbook that practices core Clinical Data Management (CDM) tasks on a **simulated multi-site clinical trial**: cleaning raw EDC-style data, running edit checks, tracking queries, and reconciling EDC lab results against a central lab vendor file in both directions.

> **Simulated data only.** Every subject ID, site, visit, adverse event, lab result, query and AE coding mapping in this repository is invented for learning and portfolio purposes. No real patient, site or sponsor data is included. This is a self-learning project and not experience with a commercial EDC system.

![Dashboard](dashboard.png)

## What this project shows

| CDM task | What I built |
|---|---|
| Data cleaning | Standardized text dates, harmonized units, fixed ID case and spacing, flagged duplicates |
| Edit checks | Live-formula checks across Subjects, Visits, AEs and Labs, summarized in a Receipt tab |
| Query management | A query log with status, priority, response, outcome and days open |
| Vendor reconciliation | Bidirectional EDC vs lab vendor matching on a composite key |
| Reporting | A KPI dashboard and a PDF snapshot |

## Dataset at a glance

| Metric | Value | Notes |
|---|---|---|
| Unique subjects | 1,700 | 1,706 rows, 6 duplicate rows flagged |
| Sites | 24 | Screening window 3 Feb to 29 Nov 2025 |
| EDC records | 72,889 | 1,706 subjects, 11,129 visits, 3,212 AEs, 56,842 labs |
| Vendor lab records | 56,612 | Reconciled against EDC labs |
| Lab match rate | 99.1% | 56,104 exact matches out of 56,622 non-duplicate EDC labs |
| AE coding | 3,212 of 3,212 | Coded against a simulated dictionary, not MedDRA |
| Demonstration queries | 11 | 5 open, 3 closed, 3 answered |

**Errors are seeded on purpose.** The dataset contains deliberately inserted errors (for example, 20 seeded plus 4 natural DBP > SBP cases) so the checks have something to find. The counts below are not realistic error rates for a real study.

## Protocol rules used for the checks

The `Protocol_Rules` tab lists the simulated rules:

1. Age 18 to 75 at screening
2. ICF date on or before the screening date
3. Day 1 within 14 days after screening
4. Visit windows from Day 1 with no Day 0: Week 2 = Day 15 ±3, Week 4 = Day 29 ±3, Week 8 = Day 57 ±3, Week 12 = Day 85 ±5, Follow-up = Day 113 ±7
5. Lab values outside limits are flagged, and impossible values (negative, 9999, zero haemoglobin) are queried
6. AE start on or after ICF date, and AE end not before start
7. Seriousness coded Y or N, and severity (Mild, Moderate, Severe) mandatory
8. Every lab, visit and AE record must link to a subject

## Bidirectional lab reconciliation

**Cleaning before matching**

- 680 text-stored collection dates standardized
- 94 creatinine values in umol/L converted to mg/dL
- 220 appended duplicate lab records excluded (159 exact and 61 with conflicting values)
- 7 case or whitespace SubjectID mismatches fixed with `TRIM` and `UPPER`

**Matching.** Records are matched on a composite key, `SubjectID|VisitName|TestName`, in both directions (Labs to VendorLabs, and VendorLabs to Labs).

| Result | Count | Breakdown |
|---|---|---|
| Exact match | 56,104 | 99.1% of non-duplicate EDC lab records |
| Value mismatch | 320 | 120 true differences, 160 blank EDC results, 40 impossible values |
| Missing in EDC | 108 | 90 missing records and 18 orphan EDC SubjectIDs (vendor holds the correct ID) |
| Missing in vendor | 100 | Excludes the 18 orphan EDC SubjectIDs counted above |
| Date mismatch | 80 | Collection date differs between EDC and vendor |

## Edit checks

The `Receipt` tab computes 49 metrics with live formulas. Main checks:

| Domain | Check | Count | Note |
|---|---|---|---|
| Subjects | Duplicate subjects | 6 | Flagged before unique counts |
| Subjects | Age outside 18 to 75 / missing | 12 / 6 | |
| Subjects | ICF date missing / after screening | 8 / 22 | Consent must come first |
| Subjects | Day 1 more than 14 days after screening | 45 | |
| Subjects | Sex coded inconsistently | 17 | Case and spacing variants of M and F |
| Subjects | SubjectID with trailing space | 15 | Found by comparing `LEN` with `LEN(TRIM())` |
| Visits | Text visit dates cleaned | 133 | 0 text dates left afterward |
| Visits | Impossible SBP (below 70 or above 250) / missing | 30 / 40 | Observed SBP range 12 to 300 |
| Visits | DBP greater than SBP (excluding impossible SBP) | 24 | |
| Visits | Visits out of window | 270 | 7,459 in window, no-Day-0 logic |
| AE | AE start before ICF date | 25 | Cross-sheet check |
| AE | AE end before start | 30 | 472 ongoing AEs (blank end) not counted |
| AE | AE for subject not in Subjects | 12 | |
| AE | Severity missing | 20 | Mandatory field |
| AE | Serious coded Yes/No instead of Y/N | 64 | |
| AE | Serious = Y with Mild severity | 36 | Flagged for review |
| Labs | Lab SubjectID mismatch (raw) | 25 | 7 fixed by `TRIM`/`UPPER`, 18 true orphans |
| Labs | Duplicate lab records | 220 | Includes 61 conflicts, excluded from match rate |
| Labs | Lab date stored as text | 680 | Standardized before matching |
| Labs | Creatinine reported in umol/L | 94 | Converted before comparing values |
| Labs | Impossible lab value | 40 | Negative, 0, 9999, or WBC 150 |
| Labs | Lab result blank | 160 | Included in the 320 value mismatches |

## Query management

The `Queries` tab logs 11 representative queries with these columns: QueryID, Subject, Sheet, RecordID, SentTo, Issue, QueryText, DateSent, Status, Priority, Response, Outcome, DaysOpen.

Examples cover a missing ICF date, an ICF after screening, age outside range, an impossible SBP, DBP greater than SBP, an out-of-window visit, an AE date inversion, an AE before ICF, an orphan lab SubjectID, a conflicting duplicate lab and an EDC vs vendor haemoglobin mismatch.

## Excel techniques used

- **Cleaning:** `TRIM`, `UPPER`, `EXACT`, `ISTEXT`, `DATEVALUE`, unit conversion
- **Edit checks:** `COUNTIFS`, `SUMPRODUCT`, `MATCH`, `ISNUMBER`, duplicate detection, no-Day-0 study day windows
- **Reconciliation:** composite-key lookups in both directions with `XLOOKUP`
- **Reporting:** structured Excel Tables, a formula-driven Receipt tab, chart source data and a KPI dashboard

## Requirements and notes

- **Excel version:** Uses `XLOOKUP` and `UNIQUE`, so it needs Microsoft 365 or Excel 2021 or later. Older versions and some other spreadsheet apps may not calculate it correctly.
- **Size:** About 15 MB with roughly 800,000 formulas, so it can take a moment to open and recalculate. `Dashboard.pdf` gives a quick view without opening the workbook.
- **Days open:** `DaysOpen` in the `Queries` tab uses `TODAY()`, so those values change each day.
- **AE coding:** Uses a simulated dictionary and is not MedDRA coding.

## Limitations

- Simulated data with seeded errors, so counts do not represent real trial error rates
- Built in Excel, which is not a validated clinical data system
- No commercial EDC (such as Rave, Oracle or Veeva) was used
- A real study would add audit trails, role-based access and a validated query workflow

## Repository contents

| File | Description |
|---|---|
| `clinical_trial_cdm_workbook.xlsx` | Full workbook: Sites, Subjects, Visits, AE, Labs, VendorLabs, AE_Coding_Dictionary, Protocol_Rules, Data_Dictionary, Queries, Receipt, Dashboard Data, Dashboard |
| `Dashboard.pdf` | PDF snapshot of the dashboard |
| `dashboard.png` | Dashboard preview image used above |
| `README.md` | Project documentation |

## Contact

**Prajwal Acharya**, Pharm.D (2026)
Portfolio: [prajwal-1205-code.github.io](https://prajwal-1205-code.github.io) | LinkedIn: [linkedin.com/in/prajwalacharya1205](https://linkedin.com/in/prajwalacharya1205)
