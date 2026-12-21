# Clinical Data Management (CDM), Discrepancy Management & Lab Reconciliation

A hands-on **Clinical Data Management (CDM)** portfolio project executing end-to-end **data cleaning, validation, external data reconciliation, AE dictionary coding, query management, and KPI reporting** across a simulated clinical trial dataset of **72,889 EDC records** (**1,700 unique subjects**, **24 sites**) in **Microsoft Excel**.

![Dashboard](dashboard.png)

> *Simulated training dataset used for portfolio demonstration of ICH-GCP E6(R3)-aligned CDM workflows. Contains no real patient or sponsor data.*

## What I Did

- **Data Receipt & Data Quality Review:** Verified control totals, active sites, enrollment date range, duplicate subject records (`6`), blank critical fields (`ICFDate`, `Age`), `133` mixed text-formatted visit dates, and `18` true orphan lab records (isolating `7` spacing/case mismatches).
- **Edit Check Execution & Discrepancy Management:** Built automated edit checks across four domains:
  - `Subjects` — Age eligibility, missing/out-of-order informed consent dates, and screening window checks.
  - `Visits` — Vital-sign plausibility (`SBP`/`DBP`), locale-proof date standardization, **CDISC Study Day** logic (no Day 0), and **protocol visit-window compliance** (`270` breaches).
  - `AE` — `AEStartDate` vs. `ICFDate` validation, end-before-start date checks, and separation of `472` ongoing AEs.
  - `Labs` — Duplicate detection (`220` dupes: `159` exact + `61` value conflicts) and reference-range classification (`56,842` rows).
- **External Data Reconciliation (Central Lab Vendor):** Performed bidirectional reconciliation between **56,842 EDC** and **56,612 Vendor lab** records (`97.6%` match rate; `760` date mismatches, `475` value mismatches, `118` missing in Vendor, `108` missing in EDC).
- **Adverse Event (AE) Coding:** Standardized `3,212` verbatim AE terms to **Preferred Term (PT)** and **System Organ Class (SOC)** via dictionary lookup (`AE_Coding_Dictionary`).
- **Query Management & Tracking:** Drafted neutral, source-referenced queries for **site and vendor resolution** (*Missing ICF Date*, *Orphan Lab*, *Lab Unit Mismatch*) with automated **query status** and **query aging** buckets.
- **Metrics & KPI Reporting:** Designed an executive **study dashboard** tracking data quality exceptions, reconciliation discrepancies, AE coding completeness, and live open queries to support **database lock readiness**.

## Skills I Gained

- **Clinical Data Validation & Data Integrity:** Caught and fixed real spreadsheet edge cases — blank-first logic (`DBP > SBP`), off-by-one and truncated `COUNTIF` ranges, and a 4-part vs. 3-part key that hid `61` conflicting lab values.
- **Data Standardization & Clinical Judgment:** Recognized that Creatinine `88` (EDC, `µmol/L`) vs. `0.99` (Vendor, `mg/dL`) were clinically identical (`× 88.4`), showing why unit verification belongs inside lab reconciliation.
- **ICH-GCP E6(R3) Query Writing:** Learned non-leading discrepancy wording, source-document referencing, and owner-specific IDs (`LabRecordID` for sites vs. `VendorSampleID` for central lab vendors).
- **Stakeholder Reporting:** Excluded ongoing AEs (`472`) from error bars and separated exact matches (`55,489`) from exception charts to keep critical issues visible.
- **Technical Tools:** Microsoft Excel (`XLOOKUP`, `COUNTIF`, `SUMPRODUCT`, PivotTables, Data Validation, linked KPI charts), CDISC Study Day convention.

## Workbook Structure

- `Receipt` — Study control totals, baseline health check, and verified summary metrics
- `Subjects`, `Visits`, `AE`, `Labs` — Validated domains with edit-check flags
- `VendorLabs` — External central-lab transfer reconciled against EDC
- `AE_Coding_Dictionary` — Verbatim-to-PT/SOC coding reference table
- `Queries` — Representative query log with automated status and aging tracking
- `Dashboard` — Executive KPI cards, data quality chart, reconciliation exceptions, and query status
