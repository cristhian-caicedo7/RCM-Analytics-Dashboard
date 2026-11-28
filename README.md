# Revenue Cycle Analytics Dashboard (Power BI)

An end-to-end Revenue Cycle Management (RCM) analytics project built in **Power BI, DAX, Excel and Python**. It analyzes 6,000 synthetic healthcare claims to answer a practical question: **where do we lose revenue, and what should we fix first?**

> **Data disclaimer:** All data in this repository is **fully synthetic**. No real patients, claims, payers' contracts or employer data are used. Payer names are labels only. Some patterns were built into the simulation on purpose (see [Data](#data)).

---

## Dashboard preview

| Executive Summary | Denials |
|---|---|
| ![Executive Summary](docs/screenshots/01_executive_summary.png) | ![Denials](docs/screenshots/02_denials.png) |

| A/R Aging | Recommendations |
|---|---|
| ![A/R Aging](docs/screenshots/03_ar_aging.png) | ![Recommendations](docs/screenshots/04_recommendations.png) |

*(Replace these screenshots as you finish each page.)*

---

## Business problem

Revenue cycle teams need to know, quickly:

- How much are we billing, collecting and writing off?
- Why are claims denied, and which payers deny the most?
- How long does it take to get paid?
- Where is money stuck in A/R, and how much is at risk of missing the timely filing deadline?
- Which denials were preventable, and how well do appeals recover revenue?

This dashboard answers those questions across four pages.

---

## Data

The dataset covers **6,000 claims** with encounter dates from **Jan 2025 to Oct 2026** and a reporting cut-off date of **2026-10-31**. It is organized as a **star schema**:

```mermaid
erDiagram
    CLAIMS }o--|| DIM_PAYER : Payer_ID
    CLAIMS }o--|| DIM_FACILITY : Facility_ID
    CLAIMS }o--|| DIM_DEPARTMENT : Department
    CLAIMS }o--|| DIM_PROVIDER : Provider_ID
    CLAIMS }o--|| DIM_PROCEDURE : Procedure_Code
    CLAIMS }o--|| DIM_DIAGNOSIS : Diagnosis_Code
    CLAIMS }o--|| DIM_DENIAL : Denial_Reason
    CLAIMS }o--|| DIM_MEMBER : Member_ID
    CLAIMS }o--|| DIM_DATE : Encounter_Date
```

- **Fact table:** `Claims` (one row per claim) with billed, allowed, paid, adjustment, write-off and open A/R amounts, plus status, denial, appeal and date fields.
- **Dimensions:** payer, facility, department, provider, procedure (CPT), diagnosis (ICD-10), denial reason (with CARC code, category and preventable flag), member and date.
- **Money always reconciles:**
  `Billed = Payer Paid + Patient Paid + Contractual Adjustment + Write-Off + Outstanding A/R`

**Built-in scenarios (by design, to practice finding root causes):**
1. A large commercial payer starts denying more authorizations for Oncology and Orthopedics from March 2026.
2. One clinic has weaker eligibility verification.
3. Some payers pay more slowly than others.
4. One payer challenges medical necessity on Emergency visits.

The full column list is in [`docs/data_dictionary.md`](docs/data_dictionary.md).

---

## Key metrics (KPIs)

| KPI | Definition |
|---|---|
| **Denial Rate** | Claims with a first-pass denial ÷ insured claims |
| **Preventable Denial %** | Denials flagged as preventable ÷ all denials |
| **Appeal Success Rate** | Overturned ÷ (Overturned + Upheld) |
| **Net Collection Rate** | Paid ÷ (Billed − Contractual Adjustments), closed accounts only |
| **Gross Collection Rate** | Paid ÷ Billed |
| **Avg Days to Payment** | Average days from submission to first payer payment |
| **Open A/R** | Sum of outstanding balances (payer + patient) |
| **% A/R Over 90 Days** | A/R in the 91-120 and 120+ buckets ÷ Open A/R |
| **A/R at Timely-Filing Risk** | Open A/R on claims past the payer's filing deadline |
| **Write-Offs** | Revenue lost to unrecovered denials, underpayments and bad debt |

Example DAX:

```DAX
Denial Rate =
DIVIDE(
    CALCULATE(COUNTROWS(Claims), Claims[Denial_Reason] <> BLANK()),
    CALCULATE(COUNTROWS(Claims), Dim_Payer[Payer_Type] <> "Self-pay")
)

Net Collection Rate =
CALCULATE(
    DIVIDE(
        SUM(Claims[Payer_Paid_USD]) + SUM(Claims[Patient_Paid_USD]),
        SUM(Claims[Billed_USD]) - SUM(Claims[Contractual_Adjustment_USD])
    ),
    Claims[Account_Status] = "Closed"
)

Appeal Success Rate =
DIVIDE(
    CALCULATE(COUNTROWS(Claims), Claims[Appeal_Outcome] = "Overturned"),
    CALCULATE(COUNTROWS(Claims), Claims[Appeal_Outcome] IN {"Overturned", "Upheld"})
)
```

**Headline results (v1.0.0 dataset):**

| Metric | Value |
|---|---|
| Total claims | 6,000 |
| Total billed | $3.18M |
| Open A/R | $211,868.70 |
| Write-offs | $155,689.83 |
| Denial rate | 11.3% |
| Net collection rate | 90.4% |
| Appeal success rate | 63.3% |
| Avg days to payment | 26.8 |
| % A/R over 90 days | 13.8% |

---

## Dashboard pages

1. **Executive Summary:** KPI cards, monthly trend, payer comparison and filters (year, payer type, facility).
2. **Denials:** Pareto of denial reasons, denial rate by payer, payer × reason matrix, appeal outcomes.
3. **A/R Aging:** open A/R by age bucket and by payer, top accounts, timely-filing risk.
4. **Recommendations:** findings and recommended actions.

---

## Key findings

> *Fill this section in after building the pages. Use concrete numbers.*

1. **[Finding 1]**, e.g. "Payer X has a denial rate of __%, vs. __% overall, driven by authorization denials in Oncology."
2. **[Finding 2]**
3. **[Finding 3]**

## Recommendations

> *Link each recommendation to a finding.*

1. **[Action]:** [what to do, who owns it, expected impact].
2. **[Action]**
3. **[Action]**

---

## Tools

- **Power BI Desktop:** data modeling, DAX, visuals
- **Excel:** source workbook and validation sheet with live formulas
- **Python (pandas, numpy, openpyxl):** synthetic data generator
- **Git / GitHub:** version control and documentation

---

## Repository structure

```
rcm-analytics-dashboard/
├── README.md
├── CHANGELOG.md
├── data/
│   ├── RCM_Claims_Dataset.xlsx
│   └── claims_flat.csv
├── scripts/
│   └── rcm_dataset.py
├── powerbi/
│   └── RCM_Dashboard.pbip
└── docs/
    ├── screenshots/
    ├── data_dictionary.md
    └── lessons_learned.md
```

---

## How to reproduce

1. Install Python 3 and run `pip install pandas numpy openpyxl`.
2. Generate the data: `python scripts/rcm_dataset.py out`
3. Open the generated workbook in Excel and save it once, so the formula columns store their values.
4. Open `powerbi/RCM_Dashboard.pbip` in Power BI Desktop and point the data source to the workbook.
5. Compare the dashboard cards with the **Validation** sheet in the workbook.

---

## Lessons learned

- **Data types matter.** Power BI auto-detected the money columns as whole numbers (`Int64.Type`) because the first rows were zeros, which silently rounded every claim and shifted A/R totals by a few dollars. I found it by reconciling Power BI against the Excel Validation sheet and fixed it by setting the columns to `Currency.Type`.
- **Validate every layer.** Totals in the visuals were checked against the source file before building any chart.
- **Avoid hard-coded IDs in measures.** Filtering Self-Pay by payer type is safer than using a specific payer ID.

---

## Roadmap

- **v1.1:** more realistic payer mix (state Medicaid fee-for-service, VA, hospice, workers' compensation, motor vehicle accident, out-of-state plans) and additional denial scenarios.

---

## About

Built by **Cristhian Caicedo**, Revenue Cycle Management specialist.
[LinkedIn](https://www.linkedin.com/in/your-profile) · [Email](mailto:your@email.com)
