# Dataset Change Log

This document records how the synthetic claims dataset (Excel workbook) evolved before the project's first official release, **v1.0.0**.

## Purpose of the iterations

Every iteration of the Excel workbook (internally numbered v1 to v7) was done with one goal: **to develop the first version (v1.0.0) of the database and the dashboard.**

All files generated along the way (workbooks, CSV, Python generator and documentation) were created to build that first release. The internal numbers (v1-v7) are working drafts and are not separate public versions. The release that matters is **v1.0.0**, which is built on the final iteration (internal v7).

| Internal iteration | Role in the project |
|---|---|
| Datasets v1 - v6 | Early drafts used to learn the data structure and find problems. |
| Dataset v7 | Rebuilt, validated dataset that is the basis of **release v1.0.0**. |

## From the earlier draft to the v1.0.0 dataset

The last draft (internal v6) was analyzed, its problems were listed, and the dataset was rebuilt. The table shows each problem found, what changed and why it matters.

| # | Problem found in the earlier draft | What changed | Why it matters |
|---|---|---|---|
| 1 | 96% of open claims were >90 days old (average 413 days); only 150 of 680 claims were closed. | Claims now follow a time-based lifecycle: most older claims are closed (paid, written off or resolved) and open A/R is mostly recent. | A/R aging and collection KPIs become meaningful instead of showing a collapse. |
| 2 | Self-Pay claims had payer denials (65), CARC codes and payer resubmission deadlines; Medicare/Medicaid had few or none. | Self-Pay is a patient-pay account: no denials, no CARC, no timely filing. All insured payers can deny. | Denial analysis by payer is now logical. |
| 3 | All 68 Denied claims had one reason (Authorization missing). | 10 denial reasons with payer/department-specific mixes; 3 reasons added (50 medical necessity, 18 duplicate, 96 non-covered). | Pareto and root-cause analysis now work. |
| 4 | Only CO/OA groups; no patient responsibility; adjustments only on Paid claims. | `Patient_Responsibility_USD`, `Patient_Paid_USD`, `Contractual_Adjustment_USD` and `WriteOff_USD` added to every claim. | A/R is split into payer vs. patient balances, as in real RCM. |
| 5 | No payment, denial or appeal dates, no allowed amount. | Added `Payment_Date`, `Days_to_Payment`, `Denial_Date`, `Appeal_Date`, `Appeal_Outcome` and `Allowed_USD`. | Enables Days to Payment, Net Collection Rate and Appeal Success Rate. |
| 6 | Uniform distributions (25% per payer, equal departments, uniform Length of Stay); 12 providers; 4 payer types only. | Weighted payer mix (11 named payers), weighted departments, realistic length of stay (hospitals only), 18 providers. | Charts show real differences between payers and departments. |
| 7 | Encounter volume fell ~70% in 2026 (about 15/month vs. 49/month in 2025). | Steady monthly volume with a weekday pattern, a mild winter peak and slow growth. | Trend charts are no longer misleading. |
| 8 | Artificial fields: 407 follow-ups exactly 14 days after submission, sequential postal codes, 35 names reused across IDs. | Follow-up dates reflect account activity; ZIP-style codes per member; patient names removed. | No fake patterns and no name-like data. |
| 9 | 8 check columns were "OK" on every row; `Data_Quality_Notes` repeated other columns. | Removed; replaced by the `Validation` sheet with live formulas. | Smaller, cleaner model. |
| 10 | Spanish and English mixed (Cerrado, Vencido, Vigente, sheet names). | Everything is in English (Closed, Open, Overdue, Active...). | Portfolio-ready for English-speaking recruiters. |
| 11 | One wide table, 680 rows. | Star schema: `Claims` fact (6,000 rows) + 9 dimension tables, plus a flat CSV. | Best practice for Power BI modeling. |

## Result for v1.0.0

| Metric | Earlier draft | v1.0.0 dataset |
|---|---|---|
| Claims | 680 | 6,000 |
| Structure | One wide table | Star schema (1 fact + 9 dimensions) |
| Open claims older than 90 days | 95.8% | Mostly recent open A/R |
| Self-Pay claims with payer denial | 65 | 0 |
| Distinct denial reasons on denied claims | 1 | 10 |
| Appeal and payment dates | Not available | Available |

## Files generated for the first release

All of these exist to support the first version of the database and dashboard:

| File | Purpose |
|---|---|
| `RCM_Claims_Dataset.xlsx` | Main workbook: fact table, dimensions, data dictionary, validation and change log. |
| `claims_flat.csv` | Claims already joined to the dimensions, for quick pivots. |
| `rcm_dataset.py` | Python generator (reproducible through a fixed random seed). |
| `data_dictionary.md` | Description of every table and column. |
| `README.md` | Project overview, KPIs, findings and recommendations. |
| `CHANGELOG.md` | Release history of the project. |
| `dataset_changelog.md` | This file: how the dataset evolved before v1.0.0. |

## Validation

The workbook includes a `Validation` sheet with live formulas that check, among other things:

- Every claim reconciles: `Billed = Payer Paid + Patient Paid + Contractual Adjustment + Write-Off + Outstanding A/R`.
- Outstanding A/R equals payer balance plus patient balance.
- No claim is submitted before its encounter date.
- No Pediatrics claim has a patient aged 18 or older.
- No Self-Pay claim carries a payer denial reason.

The Power BI model was reconciled against this sheet before building the visuals.
