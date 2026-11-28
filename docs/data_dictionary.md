# Data Dictionary

Describes every table and column in the synthetic RCM claims dataset. All data is **synthetic**; payer and facility names are labels only.

- **Grain of the fact table:** one row per claim (`Invoice_Number`).
- **Rows:** 6,000 claims, encounters from Jan 2025 to Oct 2026.
- **Reporting cut-off date:** 2026-10-31 (set in the `Config` sheet, cell `B1`).
- **Currency:** USD.

## Contents
1. [Model overview](#1-model-overview)
2. [Fact table: Claims](#2-fact-table-claims)
3. [Dimension tables](#3-dimension-tables)
4. [Reference values](#4-reference-values)
5. [Calculation rules](#5-calculation-rules)

---

## 1. Model overview

Star schema: `Claims` (fact) at the center, with 9 dimensions related many-to-one, single direction, from each dimension to `Claims`.

| Claims column | Dimension | Dimension key |
|---|---|---|
| `Payer_ID` | `Dim_Payer` | `Payer_ID` |
| `Facility_ID` | `Dim_Facility` | `Facility_ID` |
| `Department` | `Dim_Department` | `Department` |
| `Provider_ID` | `Dim_Provider` | `Provider_ID` |
| `Procedure_Code` | `Dim_Procedure` | `Procedure_Code` |
| `Diagnosis_Code` | `Dim_Diagnosis` | `Diagnosis_Code` |
| `Denial_Reason` | `Dim_Denial` | `Denial_Reason` |
| `Member_ID` | `Dim_Member` | `Member_ID` |
| `Encounter_Date` | `Dim_Date` | `Date` |

> `Dim_Provider` also has a `Department` column. Do **not** relate it to `Dim_Department`; dimensions are only connected through the fact table.

---

## 2. Fact table: Claims

| # | Column | Type | Description | Origin |
|---|---|---|---|---|
| 1 | `Invoice_Number` | Text | Unique claim/invoice ID (primary key). | Generated |
| 2 | `Member_ID` | Text | Patient/member ID. Links to `Dim_Member`. | Generated |
| 3 | `Encounter_Date` | Date | Date of service. | Generated |
| 4 | `Age_at_Encounter` | Integer | Patient age on the encounter date. | Generated |
| 5 | `Facility_ID` | Text | Links to `Dim_Facility`. | Generated |
| 6 | `Department` | Text | Clinical department. Links to `Dim_Department`. | Generated |
| 7 | `Provider_ID` | Text | Rendering provider. Links to `Dim_Provider`. | Generated |
| 8 | `Diagnosis_Code` | Text | ICD-10 code. Links to `Dim_Diagnosis`. | Generated |
| 9 | `Procedure_Code` | Integer | CPT code. Links to `Dim_Procedure`. | Generated |
| 10 | `Payer_ID` | Text | Payer. Links to `Dim_Payer` (`P11` = Self-Pay). | Generated |
| 11 | `Plan_Type` | Text | HMO / PPO / HDHP / POS / EPO, Medicare Advantage, Original Medicare, Medicaid Managed Care or Self-Pay. | Generated |
| 12 | `Length_of_Stay_Days` | Integer | 0 = outpatient; 1-8 = inpatient days (hospitals only; adds a daily facility charge). | Generated |
| 13 | `Claim_Submission_Date` | Date | Date the claim was sent to the payer (Self-Pay: first patient statement). | Generated |
| 14 | `Claim_Status` | Text | Payer-side status. See [reference values](#claim_status). | Generated |
| 15 | `Denial_Reason` | Text | First-pass denial reason (blank = not denied). Kept even if the denial was later overturned. Links to `Dim_Denial`. | Generated |
| 16 | `Denial_Date` | Date | Date of the first-pass denial. | Generated |
| 17 | `Appeal_Date` | Date | Date the appeal was filed (blank = no appeal filed). | Generated |
| 18 | `Appeal_Outcome` | Text | Overturned / Upheld / Pending (blank = no appeal). | Generated |
| 19 | `Billed_USD` | Currency | Gross charges (CPT base charge ±10%, plus a daily facility charge for inpatient days). | Generated |
| 20 | `Allowed_USD` | Currency | Expected contractual reimbursement (known at billing). | Generated |
| 21 | `Payer_Paid_USD` | Currency | Cash received from the payer. | Generated |
| 22 | `Patient_Paid_USD` | Currency | Cash received from the patient. | Generated |
| 23 | `Contractual_Adjustment_USD` | Currency | Billed minus Allowed, booked when the claim is adjudicated or written off (Self-Pay: discount at billing). | Generated |
| 24 | `WriteOff_USD` | Currency | Amount written off (unrecovered denials, underpayments, patient bad debt). | Generated |
| 25 | `WriteOff_Reason` | Text | Why the write-off happened (blank = none). | Generated |
| 26 | `Payer_Balance_USD` | Currency | Open balance owed by the payer (gross charges until the claim is adjudicated). | Generated |
| 27 | `Patient_Balance_USD` | Currency | Open balance owed by the patient. | Generated |
| 28 | `Outstanding_AR_USD` | Currency | `Payer_Balance_USD` + `Patient_Balance_USD`. This is the A/R. | Generated |
| 29 | `Patient_Responsibility_USD` | Currency | Patient's share of the allowed amount (deductible / coinsurance / copay; 100% for Self-Pay). | Generated |
| 30 | `Payment_Date` | Date | Date of the first payer payment (blank = no payer payment). | Generated |
| 31 | `Days_to_Payment` | Integer | `Payment_Date` minus `Claim_Submission_Date` (blank if no payer payment). | Derived at generation |
| 32 | `Last_Follow_Up_Date` | Date | Last work/activity date on the account (closure date for closed accounts). | Generated |
| 33 | `Timely_Filing_Deadline` | Date | Submission date + the payer's timely-filing days (blank for Self-Pay). | Generated |
| 34 | `Days_Since_Submission` | Integer | Cut-off date minus `Claim_Submission_Date`. | Excel formula (uses `Config!B1`) |
| 35 | `Account_Status` | Text | `Open` if `Outstanding_AR_USD` > 0, otherwise `Closed`. | Excel formula |
| 36 | `Aging_Bucket` | Text | 0-30 / 31-60 / 61-90 / 91-120 / 120+ days for open accounts; `Closed` otherwise. | Excel formula |
| 37 | `Timely_Filing_Status` | Text | `Active` / `Overdue` for open payer claims; `Closed`; `N/A` for Self-Pay. | Excel formula |

**Helper column added in Power BI:** `Aging_Sort` (whole number 1-6) is used only to sort `Aging_Bucket` in visuals (0-30 = 1, 31-60 = 2, 61-90 = 3, 91-120 = 4, 120+ = 5, Closed = 6).

---

## 3. Dimension tables

### Dim_Payer
| Column | Type | Description |
|---|---|---|
| `Payer_ID` | Text | Primary key (`P01`-`P11`). |
| `Payer_Name` | Text | Payer label. |
| `Payer_Type` | Text | Commercial, Medicare, Medicaid or Self-pay. |
| `Timely_Filing_Days` | Integer | Days allowed to file a claim (blank for Self-Pay). |

### Dim_Facility
| Column | Type | Description |
|---|---|---|
| `Facility_ID` | Text | Primary key (`F01`-`F04`). |
| `Facility_Name` | Text | Facility name. |
| `Facility_Type` | Text | Hospital or Clinic. |

### Dim_Department
| Column | Type | Description |
|---|---|---|
| `Department` | Text | Primary key. |
| `Service_Line` | Text | Ambulatory, Acute or Specialty. |
| `Hospital_Only` | Text | `Yes` if the department exists only at hospitals. |

### Dim_Provider
| Column | Type | Description |
|---|---|---|
| `Provider_ID` | Text | Primary key (`DR01`-`DR18`). |
| `Provider_Name` | Text | Provider name (synthetic). |
| `Credential` | Text | MD, DO or NP. |
| `Department` | Text | Department of practice (do not relate to `Dim_Department`). |

### Dim_Procedure
| Column | Type | Description |
|---|---|---|
| `Procedure_Code` | Integer | CPT code (primary key). |
| `Procedure_Description` | Text | Plain-language description. |
| `Base_Charge_USD` | Currency | Base charge used to build `Billed_USD`. |

### Dim_Diagnosis
| Column | Type | Description |
|---|---|---|
| `Diagnosis_Code` | Text | ICD-10 code (primary key). |
| `Diagnosis_Description` | Text | Plain-language description. |

### Dim_Denial
| Column | Type | Description |
|---|---|---|
| `Denial_Reason` | Text | Primary key. |
| `CARC_Code` | Integer | Claim Adjustment Reason Code. |
| `Denial_Group_Code` | Text | `CO` or `OA`. |
| `Denial_Group` | Text | Group label (CO - Contractual Obligation, OA - Other Adjustment). |
| `Denial_Category` | Text | Front-end / Access, Billing / Data quality, Coding, Clinical or Coverage. |
| `Preventable` | Text | `Yes` / `No`: whether the denial is generally avoidable with better front-end or billing processes. |

### Dim_Member
| Column | Type | Description |
|---|---|---|
| `Member_ID` | Text | Primary key (synthetic). |
| `Sex` | Text | `M` or `F`. |
| `Date_of_Birth` | Date | Synthetic date of birth. |
| `Postal_Code` | Text | Synthetic ZIP code. |

### Dim_Date
| Column | Type | Description |
|---|---|---|
| `Date` | Date | Primary key (2025-01-01 to 2026-12-31). Mark as the date table in Power BI. |
| `Year` | Integer | Calendar year. |
| `Quarter` | Text | Q1-Q4. |
| `Month_Number` | Integer | 1-12. Use to sort `Month_Name`. |
| `Month_Name` | Text | Jan-Dec. |
| `Year_Month` | Text | `YYYY-MM`. |
| `Day_of_Week` | Text | Mon-Sun. |

---

## 4. Reference values

### Claim_Status
| Value | Meaning |
|---|---|
| Submitted | Sent to the payer, no response yet. |
| In Process | Payer is reviewing. |
| Pending | Payer requested information or action. |
| No Response | Payer has not responded after a long time. |
| Denied | First-pass denial, not yet appealed or resolved. |
| Appealed | Appeal filed, decision pending. |
| Partially Paid | Payer paid less than expected. |
| Paid | Payer paid in full (a patient balance may remain open). |
| Written Off | Closed with no collection; balance written off. |
| Patient Billed | Self-Pay only: statement sent, nothing paid yet. |

### Aging_Bucket
`0-30 days`, `31-60 days`, `61-90 days`, `91-120 days`, `120+ days` (open accounts) and `Closed`.

### Plan_Type
`PPO`, `HMO`, `HDHP`, `POS`, `EPO`, `Medicare Advantage`, `Original Medicare`, `Medicaid Managed Care`, `Self-Pay`.

### Appeal_Outcome
`Overturned` (claim paid after appeal), `Upheld` (denial stands, written off), `Pending` (decision not reached by the cut-off date).

### WriteOff_Reason
`Denial not appealed`, `Denial upheld on appeal`, `Underpayment write-off`, `Bad debt (patient balance)`, `No response from payer`, `Multiple`.

### Denial reasons
| Denial reason | CARC | Group | Category | Preventable |
|---|---|---|---|---|
| Authorization missing | 197 | CO | Front-end / Access | Yes |
| Eligibility inactive on date of service | 27 | CO | Front-end / Access | Yes |
| Provider data mismatch | 16 | CO | Billing / Data quality | Yes |
| Timely filing limit exceeded | 29 | CO | Billing / Data quality | Yes |
| Diagnosis does not support service | 11 | CO | Coding | Yes |
| Coordination of benefits information needed | 22 | OA | Front-end / Access | Yes |
| Missing or invalid modifier | 4 | CO | Coding | Yes |
| Medical necessity not established | 50 | CO | Clinical | No |
| Duplicate claim or service | 18 | OA | Billing / Data quality | Yes |
| Non-covered service | 96 | CO | Coverage | No |

### Payers
| Payer_ID | Payer_Name | Payer_Type | Timely filing days |
|---|---|---|---|
| P01 | UnitedHealthcare | Commercial | 90 |
| P02 | HCSC / Blue Cross Blue Shield | Commercial | 180 |
| P03 | Elevance Health / Anthem Blue Cross Blue Shield | Commercial | 180 |
| P04 | Aetna | Commercial | 120 |
| P05 | Cigna Healthcare | Commercial | 90 |
| P06 | Centene / Ambetter | Commercial | 180 |
| P07 | Kaiser Permanente | Commercial | 365 |
| P08 | Medicare Advantage | Medicare | 365 |
| P09 | Original Medicare | Medicare | 365 |
| P10 | Managed Medicaid | Medicaid | 365 |
| P11 | Self-Pay | Self-pay | n/a |

Timely-filing days are simplified assumptions, not real payer contract terms.

---

## 5. Calculation rules

**Money identity (holds for every claim):**

```
Billed_USD = Payer_Paid_USD + Patient_Paid_USD + Contractual_Adjustment_USD
           + WriteOff_USD + Outstanding_AR_USD
```

**A/R:** `Outstanding_AR_USD = Payer_Balance_USD + Patient_Balance_USD`. Until a claim is adjudicated, the payer balance carries gross charges.

**Insured claims** are all claims where `Payer_Type` is not `Self-pay`. Self-Pay accounts have no payer denials, no CARC codes and no timely-filing deadline.

**Data types in Power BI:** set all `*_USD` columns to `Currency.Type` (Fixed decimal number). Loading them as whole numbers rounds every claim and distorts totals.
