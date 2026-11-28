# Changelog

All notable changes to this project are documented here.
Versioning follows [Semantic Versioning](https://semver.org/): **MAJOR.MINOR.PATCH**.

---

## [Unreleased]

Planned for **v1.1.0**:

- Add more realistic payers: state Medicaid fee-for-service, VA, hospice, workers' compensation, motor vehicle accident (MVA) and out-of-state plans.
- Add denial scenarios specific to those payers (for example, "claim not approved as compensable" or "other insurance is primary").
- Keep Self-Pay as `P11` and use new IDs (`P12`, `P13`, ...) so existing DAX measures keep working.
- Review DAX measures that depend on hard-coded values; filter Self-Pay by `Dim_Payer[Payer_Type]` instead of by ID.

---

## [1.0.0] - YYYY-MM-DD

First public release: a clean synthetic dataset and a complete Power BI dashboard.

### Added
- **Synthetic claims dataset:** 6,000 claims, Jan 2025 - Oct 2026, reporting cut-off date 2026-10-31.
- **Star schema:** `Claims` fact table plus 9 dimensions (payer, facility, department, provider, procedure, diagnosis, denial, member, date).
- **Python generator** (`scripts/rcm_dataset.py`), reproducible through a fixed random seed.
- **Validation sheet** in the workbook with live formulas: money reconciliation on every claim, integrity checks and KPI sanity checks.
- **DAX measures:** Denial Rate, Preventable Denial %, Appeal Success Rate, Net Collection Rate, Gross Collection Rate, Avg Days to Payment, Open A/R, % A/R Over 90 Days, A/R at Timely-Filing Risk, Write-Offs.
- **Power BI dashboard (4 pages):** Executive Summary, Denials, A/R Aging, Recommendations.
- **Documentation:** README, data dictionary and lessons learned.

### Fixed during development
- **Currency columns were loaded as whole numbers** (`Int64.Type`), which rounded every claim and shifted A/R totals by a few dollars. Fixed by setting all `*_USD` columns to `Currency.Type` and reconciling Power BI against the Excel Validation sheet.
- **Aging buckets sorted alphabetically.** Added an `Aging_Sort` helper column and used "Sort by column".
- **Accidental relationship between two dimensions** (`Dim_Department` and `Dim_Provider`) that deactivated another relationship. Removed it to keep a pure star schema.
- **Date table:** marked `Dim_Date[Date]` as the date table (unique values required).

### Known limitations
- All data is synthetic. Patterns such as payer-specific denial behavior were built into the simulation on purpose, so findings are practice analysis and not real-world results.
- Payer mix, timely-filing days and payment delays are simplified assumptions.

---

## Pre-release history (internal iterations)

These versions were not published. They are listed to show how the dataset evolved.

### Dataset v7 - basis of release 1.0.0
Rebuilt the dataset from scratch, in English, as a star schema. Changes compared with the earlier draft (internal v6):

- Realistic claim lifecycle: most older claims are closed and open A/R is mostly recent (the earlier draft had 96% of open claims over 90 days old).
- Self-Pay treated as a patient-pay account: no payer denials, no CARC codes, no timely filing (the earlier draft had 65 Self-Pay claims with payer denials).
- 10 denial reasons with payer- and department-specific mixes (the earlier draft had a single reason on all denied claims).
- Added allowed amount, patient responsibility, patient paid, write-offs and payment, denial and appeal dates.
- Weighted payer mix with 11 payers, weighted departments and inpatient stays only at hospitals.
- Steady monthly volume (the earlier draft volume dropped about 70% in 2026).
- Removed artificial fields (patient names, sequential postal codes, all-"OK" check columns).
- Language standardized to English.

### Datasets v1 - v6 - early drafts
Single wide table of 680 claims, mixed Spanish/English labels and simplified financials. Used to learn the data structure and to identify the issues listed above.
