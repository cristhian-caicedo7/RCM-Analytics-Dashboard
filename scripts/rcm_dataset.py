#!/usr/bin/env python3
"""
rcm_dataset.py  --  Synthetic healthcare claims (RCM) dataset, v1.0.0 (first release)

Builds a fully synthetic, English-language claims dataset organised as a star schema
(1 fact table + dimension tables) for a Power BI / Excel portfolio project.
NO real patient data is used or required.

This script creates the FIRST VERSION (v1.0.0) of the RCM analytics project: the database
and the dashboard it feeds. Earlier iterations of the workbook were working drafts built
to reach this first release.

Usage:   python rcm_dataset.py [output_dir]
Outputs: RCM_Claims_Dataset.xlsx      (workbook with fact + dimensions + documentation)
         claims_flat.csv              (fact table already joined to the dimensions)

Everything is driven by SEED, so the same seed always produces the same file.
Money is simulated in integer cents so every claim reconciles to the cent:
    Billed = Payer paid + Patient paid + Contractual adj + Write-off + Open balance
"""
import os
import sys
from datetime import date, timedelta

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------------------
# Settings
# ----------------------------------------------------------------------------------------
VERSION = "1.0.0"                 # first release of the project (database + dashboard)
SEED = 2026
N_CLAIMS = 6000
N_MEMBERS = 2800
START = date(2025, 1, 1)          # first encounter date
CUTOFF = date(2026, 10, 31)       # reporting / aging cut-off date (editable in the Config sheet)
LAST_ENC = date(2026, 10, 28)     # last possible encounter date
OUT_DIR = sys.argv[1] if len(sys.argv) > 1 else "."
XLSX_NAME = "RCM_Claims_Dataset.xlsx"
CSV_NAME = "claims_flat.csv"

rng = np.random.default_rng(SEED)


def add(d, n):
    return d + timedelta(days=int(n))


# ----------------------------------------------------------------------------------------
# Dimension definitions
# ----------------------------------------------------------------------------------------
# (id, name, type, timely_filing_days, mean_days_to_adjudicate, allowed_ratio, base_denial_rate, claim_mix_weight)
PAYERS = [
    ("P01", "UnitedHealthcare", "Commercial", 90, 26, 0.66, 0.16, 8),
    ("P02", "HCSC / Blue Cross Blue Shield", "Commercial", 180, 18, 0.74, 0.08, 8),
    ("P03", "Elevance Health / Anthem Blue Cross Blue Shield", "Commercial", 180, 19, 0.72, 0.09, 6),
    ("P04", "Aetna", "Commercial", 120, 21, 0.70, 0.11, 6),
    ("P05", "Cigna Healthcare", "Commercial", 90, 22, 0.70, 0.12, 5),
    ("P06", "Centene / Ambetter", "Commercial", 180, 28, 0.62, 0.14, 4),
    ("P07", "Kaiser Permanente", "Commercial", 365, 15, 0.75, 0.06, 3),
    ("P08", "Medicare Advantage", "Medicare", 365, 18, 0.52, 0.12, 17),
    ("P09", "Original Medicare", "Medicare", 365, 15, 0.48, 0.07, 11),
    ("P10", "Managed Medicaid", "Medicaid", 365, 32, 0.40, 0.15, 20),
    ("P11", "Self-Pay", "Self-pay", None, None, 0.75, 0.0, 12),
]
PAYER_BY_ID = {p[0]: p for p in PAYERS}
SELF_PAY_ID = "P11"

COMMERCIAL_PLANS = ["PPO", "HMO", "HDHP", "POS", "EPO"]
COMMERCIAL_PLAN_W = [35, 25, 15, 15, 10]
# share of the allowed amount that is the patient's responsibility (deductible / coinsurance / copay)
PR_RATE = {"HMO": 0.10, "PPO": 0.18, "HDHP": 0.40, "POS": 0.15, "EPO": 0.15,
           "Medicare Advantage": 0.15, "Original Medicare": 0.20,
           "Medicaid Managed Care": 0.02, "Self-Pay": 1.00}

FACILITIES = [
    ("F01", "Central Hospital", "Hospital"),
    ("F02", "Northside Medical Center", "Hospital"),
    ("F03", "Riverside Clinic", "Clinic"),
    ("F04", "Lakeside Health", "Clinic"),
]
FACILITY_NAME = {f[0]: f[1] for f in FACILITIES}
FAC_WEIGHT = {"F01": 30, "F02": 30, "F03": 20, "F04": 20}

DEPARTMENTS = [  # name, service line, hospital_only
    ("Primary Care", "Ambulatory", "No"),
    ("Pediatrics", "Ambulatory", "No"),
    ("Emergency", "Acute", "Yes"),
    ("Cardiology", "Specialty", "No"),
    ("Orthopedics", "Specialty", "No"),
    ("Oncology", "Specialty", "Yes"),
]
HOSPITAL_ONLY = {d[0] for d in DEPARTMENTS if d[2] == "Yes"}

PROVIDERS = [  # id, name, credential, department
    ("DR01", "Avery Patel", "MD", "Primary Care"), ("DR02", "Casey Brown", "NP", "Primary Care"),
    ("DR03", "Quinn Anderson", "NP", "Primary Care"),
    ("DR04", "Morgan Johnson", "DO", "Pediatrics"), ("DR05", "Jamie Martinez", "MD", "Pediatrics"),
    ("DR06", "Sam Rivera", "MD", "Pediatrics"),
    ("DR07", "Taylor Garcia", "MD", "Emergency"), ("DR08", "Riley Davis", "MD", "Emergency"),
    ("DR09", "Drew Campbell", "NP", "Emergency"),
    ("DR10", "Cameron Wilson", "DO", "Cardiology"), ("DR11", "Alex Thompson", "MD", "Cardiology"),
    ("DR12", "Skyler Brooks", "MD", "Cardiology"),
    ("DR13", "Reese Miller", "DO", "Orthopedics"), ("DR14", "Parker Thomas", "MD", "Orthopedics"),
    ("DR15", "Hayden Reed", "DO", "Orthopedics"),
    ("DR16", "Jordan Lee", "MD", "Oncology"), ("DR17", "Rowan Bailey", "MD", "Oncology"),
    ("DR18", "Sasha Morgan", "NP", "Oncology"),
]

# CPT, description, base charge (USD) -- base charges defined for the first version (v1.0.0)
PROCEDURES = [
    (20610, "Arthrocentesis, major joint", 420), (36415, "Venipuncture (blood draw)", 30),
    (71046, "Chest X-ray, 2 views", 260), (73560, "Knee X-ray, 1-2 views", 240),
    (80053, "Comprehensive metabolic panel", 95), (80061, "Lipid panel", 85),
    (83036, "Hemoglobin A1c", 70), (85025, "Complete blood count with differential", 60),
    (87880, "Rapid strep A test", 75), (93000, "Electrocardiogram with interpretation", 120),
    (93015, "Cardiovascular stress test", 650), (93306, "Echocardiogram, complete", 980),
    (96413, "Chemotherapy IV infusion, up to 1 hour", 2400), (97110, "Therapeutic exercise (physical therapy)", 140),
    (99213, "Office visit, established patient, low complexity", 210),
    (99214, "Office visit, established patient, moderate complexity", 320),
    (99215, "Office visit, established patient, high complexity", 450),
    (99283, "Emergency visit, moderate severity", 780), (99284, "Emergency visit, moderate-high severity", 1250),
    (99285, "Emergency visit, high severity", 1900),
]
BASE_CHARGE = {p[0]: p[2] for p in PROCEDURES}
DAILY_FACILITY_CHARGE = 850       # added per inpatient day (Length_of_Stay_Days > 0)

DIAGNOSES = [
    ("I10", "Essential (primary) hypertension"), ("E11.9", "Type 2 diabetes mellitus without complications"),
    ("J06.9", "Acute upper respiratory infection, unspecified"), ("E78.5", "Hyperlipidemia, unspecified"),
    ("N39.0", "Urinary tract infection, site not specified"), ("M54.50", "Low back pain, unspecified"),
    ("J02.0", "Streptococcal pharyngitis"), ("J18.9", "Pneumonia, unspecified organism"),
    ("R05.9", "Cough, unspecified"), ("J02.9", "Acute pharyngitis, unspecified"),
    ("H66.90", "Otitis media, unspecified"), ("D64.9", "Anemia, unspecified"),
    ("R10.9", "Unspecified abdominal pain"), ("R51.9", "Headache, unspecified"),
    ("R07.9", "Chest pain, unspecified"), ("R55", "Syncope and collapse"),
    ("I50.9", "Heart failure, unspecified"), ("I25.10", "Coronary artery disease without angina"),
    ("M25.561", "Pain in right knee"), ("M17.11", "Primary osteoarthritis, right knee"),
    ("C34.90", "Malignant neoplasm of lung, unspecified"), ("C18.9", "Malignant neoplasm of colon, unspecified"),
]

# Allowed department -> (CPT, ICD-10) combinations (defined for the first version, v1.0.0)
DEPT_PAIRS = {
    "Primary Care": [(99213, "I10"), (99213, "E11.9"), (99213, "J06.9"), (99213, "E78.5"), (99214, "E11.9"),
                     (99214, "I10"), (99214, "N39.0"), (99214, "M54.50"), (99215, "E11.9"), (36415, "E11.9"),
                     (80053, "E11.9"), (80053, "I10"), (83036, "E11.9"), (80061, "E78.5"), (87880, "J02.0"),
                     (71046, "J18.9"), (71046, "R05.9")],
    "Pediatrics": [(99213, "J06.9"), (99213, "H66.90"), (99214, "J18.9"), (99213, "J02.9"), (87880, "J02.0"),
                   (71046, "J18.9"), (71046, "R05.9"), (85025, "D64.9"), (36415, "D64.9"), (99214, "R10.9"),
                   (99213, "R51.9")],
    "Emergency": [(99283, "R07.9"), (99284, "R07.9"), (99284, "R10.9"), (99285, "R07.9"), (99283, "R55"),
                  (99284, "R51.9"), (99283, "N39.0"), (99284, "J18.9"), (93000, "R07.9"), (71046, "R07.9"),
                  (71046, "J18.9"), (36415, "R07.9"), (80053, "R10.9"), (85025, "R55"), (99285, "I50.9")],
    "Cardiology": [(99213, "I10"), (99214, "I50.9"), (99214, "I25.10"), (99215, "I50.9"), (93000, "I10"),
                   (93000, "I25.10"), (93000, "R07.9"), (93306, "I50.9"), (93015, "I25.10"), (80061, "E78.5"),
                   (80053, "I50.9"), (36415, "I50.9"), (99213, "E78.5")],
    "Orthopedics": [(99213, "M25.561"), (99214, "M17.11"), (73560, "M25.561"), (73560, "M17.11"),
                    (20610, "M17.11"), (20610, "M25.561"), (97110, "M54.50"), (97110, "M25.561"),
                    (99213, "M54.50"), (99214, "M54.50")],
    "Oncology": [(99214, "C34.90"), (99214, "C18.9"), (99215, "C34.90"), (96413, "C34.90"), (96413, "C18.9"),
                 (85025, "C34.90"), (85025, "D64.9"), (80053, "C18.9"), (36415, "C34.90"), (71046, "C34.90"),
                 (99213, "C18.9")],
}
CPT_WEIGHT = {99213: 4, 99214: 3, 99215: 1.5, 99283: 3, 99284: 3, 99285: 1.5}   # others = 1

# Denial catalogue: name, CARC, group, category, preventable, base weight, P(appeal), P(overturn | appeal)
DENIALS = [
    ("Authorization missing", 197, "CO", "Front-end / Access", "Yes", 22, 0.75, 0.60),
    ("Eligibility inactive on date of service", 27, "CO", "Front-end / Access", "Yes", 10, 0.35, 0.35),
    ("Provider data mismatch", 16, "CO", "Billing / Data quality", "Yes", 8, 0.95, 0.88),
    ("Timely filing limit exceeded", 29, "CO", "Billing / Data quality", "Yes", 6, 0.30, 0.20),
    ("Diagnosis does not support service", 11, "CO", "Coding", "Yes", 12, 0.85, 0.70),
    ("Coordination of benefits information needed", 22, "OA", "Front-end / Access", "Yes", 7, 0.90, 0.85),
    ("Missing or invalid modifier", 4, "CO", "Coding", "Yes", 9, 0.95, 0.88),
    ("Medical necessity not established", 50, "CO", "Clinical", "No", 10, 0.75, 0.55),
    ("Duplicate claim or service", 18, "OA", "Billing / Data quality", "Yes", 5, 0.50, 0.55),
    ("Non-covered service", 96, "CO", "Coverage", "No", 5, 0.30, 0.20),
]
DENIAL_NAMES = [d[0] for d in DENIALS]
GROUP_LABEL = {"CO": "CO - Contractual Obligation", "OA": "OA - Other Adjustment", "PR": "PR - Patient Responsibility"}

# Postal codes (member-level) and their relative weights
ZIPS = ["60601", "60608", "60612", "60614", "60618", "60622", "60625", "60629", "60632", "60640", "60647",
        "60651", "60655", "60657", "60660", "60007", "60201", "60302", "60521", "60187", "60540", "60565",
        "60103", "60443"]
ZIP_W = rng.dirichlet(np.ones(len(ZIPS)) * 2.0)

# ----------------------------------------------------------------------------------------
# Members (patients)
# ----------------------------------------------------------------------------------------
payer_ids = [p[0] for p in PAYERS]
payer_w = np.array([p[7] for p in PAYERS], dtype=float)
payer_w /= payer_w.sum()

members = []
for i in range(N_MEMBERS):
    pid = rng.choice(payer_ids, p=payer_w)
    ptype = PAYER_BY_ID[pid][2]
    p_kid = {"Commercial": 0.22, "Medicaid": 0.40, "Self-pay": 0.10, "Medicare": 0.0}[ptype]
    kid = rng.random() < p_kid
    if ptype == "Medicare":
        age0 = int(rng.integers(65, 91))
    elif kid:
        age0 = int(rng.integers(0, 16))       # <= 15 at START, so still <= 17 at the last encounter
    else:
        age0 = int(rng.integers(18, 65))
    dob = add(START, -int(age0 * 365.25 + rng.integers(0, 365)))
    if pid in ("P08",):
        plan = "Medicare Advantage"
    elif pid == "P09":
        plan = "Original Medicare"
    elif pid == "P10":
        plan = "Medicaid Managed Care"
    elif pid == SELF_PAY_ID:
        plan = "Self-Pay"
    else:
        plan = rng.choice(COMMERCIAL_PLANS, p=np.array(COMMERCIAL_PLAN_W) / 100)
    members.append({
        "Member_ID": f"PT{1001 + i}", "Sex": "M" if rng.random() < 0.5 else "F", "Date_of_Birth": dob,
        "Postal_Code": str(rng.choice(ZIPS, p=ZIP_W)), "payer_id": pid, "plan": str(plan), "kid": kid,
        "age0": age0,
    })
visit_w = rng.lognormal(0, 0.9, N_MEMBERS) * np.array([1.4 if m["age0"] >= 60 else 1.0 for m in members])
visit_w /= visit_w.sum()

# ----------------------------------------------------------------------------------------
# Encounter dates: steady volume, weekday-heavy, mild winter peak and slow growth
# ----------------------------------------------------------------------------------------
all_days = [add(START, i) for i in range((LAST_ENC - START).days + 1)]
dw = []
for i, d0 in enumerate(all_days):
    w = {5: 0.45, 6: 0.35}.get(d0.weekday(), 1.0)
    w *= 1.12 if d0.month in (1, 2, 3) else 1.0
    w *= 1 + 0.15 * i / len(all_days)
    dw.append(w)
dw = np.array(dw) / np.sum(dw)
enc_dates = sorted(all_days[i] for i in rng.choice(len(all_days), size=N_CLAIMS, p=dw))

# ----------------------------------------------------------------------------------------
# Helper functions for the claim simulation
# ----------------------------------------------------------------------------------------
def pick_department(age, kid):
    if kid:
        names, w = ["Pediatrics", "Emergency", "Orthopedics"], [80, 14, 6]
    else:
        base = {"Primary Care": 33, "Emergency": 17, "Cardiology": 15, "Orthopedics": 14, "Oncology": 12}
        if age >= 60:
            base["Cardiology"] *= 1.5
            base["Oncology"] *= 2.0
            base["Orthopedics"] *= 1.2
        if age < 35:
            base["Emergency"] *= 1.3
            base["Cardiology"] *= 0.4
            base["Oncology"] *= 0.1
        names, w = list(base.keys()), list(base.values())
    w = np.array(w, dtype=float)
    return str(rng.choice(names, p=w / w.sum()))


def pick_facility(dept):
    ids = [f[0] for f in FACILITIES if not (dept in HOSPITAL_ONLY and f[2] == "Clinic")]
    w = np.array([FAC_WEIGHT[i] for i in ids], dtype=float)
    return str(rng.choice(ids, p=w / w.sum()))


def pick_pair(dept):
    pairs = DEPT_PAIRS[dept]
    w = np.array([CPT_WEIGHT.get(c, 1.0) for c, _ in pairs], dtype=float)
    return pairs[int(rng.choice(len(pairs), p=w / w.sum()))]


def pick_los(dept, facility_type):
    if facility_type != "Hospital":
        return 0
    p_admit = {"Emergency": 0.18, "Cardiology": 0.05, "Oncology": 0.08, "Orthopedics": 0.06}.get(dept, 0.0)
    if rng.random() < p_admit:
        return int(rng.choice(range(1, 9), p=np.array([30, 25, 15, 10, 8, 6, 4, 2]) / 100))
    return 0


DEPT_DENIAL_MULT = {"Oncology": 1.5, "Orthopedics": 1.2, "Cardiology": 1.1, "Emergency": 0.8,
                    "Primary Care": 0.9, "Pediatrics": 0.9}


def denial_probability(payer_id, dept, facility_id, submit_date):
    p = PAYER_BY_ID[payer_id][6] * DEPT_DENIAL_MULT[dept]
    # Built-in pattern 1: UnitedHealthcare starts requiring authorisation for Oncology / Orthopedics (Mar-2026)
    if payer_id == "P01" and dept in ("Oncology", "Orthopedics") and submit_date >= date(2026, 3, 1):
        p *= 2.2
    # Built-in pattern 2: Riverside Clinic has weaker front-desk eligibility checks
    if facility_id == "F03":
        p *= 1.25
    # Built-in pattern 4: Cigna challenges Emergency medical necessity
    if payer_id == "P05" and dept == "Emergency":
        p *= 1.4
    return min(p, 0.6)


def pick_denial(payer_id, dept, facility_id, submit_date):
    ptype = PAYER_BY_ID[payer_id][2]
    w = {d[0]: float(d[5]) for d in DENIALS}
    if dept == "Oncology":
        w["Authorization missing"] *= 2.5
        w["Medical necessity not established"] *= 2.0
    elif dept == "Orthopedics":
        w["Authorization missing"] *= 1.8
        w["Missing or invalid modifier"] *= 1.5
    elif dept == "Emergency":
        w["Eligibility inactive on date of service"] *= 1.8
        w["Coordination of benefits information needed"] *= 1.5
        w["Authorization missing"] *= 0.2
    elif dept == "Primary Care":
        w["Diagnosis does not support service"] *= 1.5
        w["Duplicate claim or service"] *= 1.5
    elif dept == "Cardiology":
        w["Authorization missing"] *= 1.5
        w["Medical necessity not established"] *= 1.5
    if ptype == "Medicaid":
        w["Eligibility inactive on date of service"] *= 2.5
        w["Timely filing limit exceeded"] *= 2.0
    elif ptype == "Medicare":
        w["Missing or invalid modifier"] *= 1.8
        w["Medical necessity not established"] *= 1.5
    elif ptype == "Commercial":
        w["Coordination of benefits information needed"] *= 1.8
        w["Authorization missing"] *= 1.3
    if payer_id == "P01" and dept in ("Oncology", "Orthopedics") and submit_date >= date(2026, 3, 1):
        w["Authorization missing"] *= 4.0
    if facility_id == "F03":
        w["Eligibility inactive on date of service"] *= 3.0
    if payer_id == "P05" and dept == "Emergency":
        w["Medical necessity not established"] *= 3.0
    names = list(w.keys())
    arr = np.array([w[n] for n in names])
    return str(rng.choice(names, p=arr / arr.sum()))


DENIAL_INFO = {d[0]: d for d in DENIALS}


def settle_insured(st, pay_date, billed, allowed, pr, pay_prob, allow_short):
    """Payer pays on pay_date; patient share, short-pays and bad debt are resolved as of CUTOFF."""
    st["contr"] = billed - allowed
    st["payment_date"] = pay_date
    st["events"].append(pay_date)
    expected = allowed - pr
    if allow_short and expected > 0 and rng.random() < 0.08:
        paid = int(round(expected * rng.uniform(0.55, 0.90)))
        short = expected - paid
        follow_up = add(pay_date, rng.integers(30, 101))
        if follow_up <= CUTOFF:
            st["events"].append(follow_up)
            if rng.random() < 0.6:          # underpayment recovered on follow-up
                paid += short
                short = 0
            else:                           # underpayment written off
                st["wo"] += short
                st["wo_reasons"].append("Underpayment write-off")
                short = 0
                st["partial"] = True
        else:
            st["partial"] = True
        st["payer_paid"], st["payer_bal"] = paid, short
    else:
        st["payer_paid"] = expected
    if pr > 0:
        pays = rng.random() < pay_prob
        pat_date = add(pay_date, 5 + int(rng.gamma(3, 13)))
        if pays and pat_date <= CUTOFF:
            st["pat_paid"] = pr
            st["events"].append(pat_date)
        elif (not pays) and (CUTOFF - pay_date).days > 150:
            st["wo"] += pr
            st["wo_reasons"].append("Bad debt (patient balance)")
            st["events"].append(add(pay_date, 150))
        else:
            st["pat_bal"] = pr


def write_off_denied(st, billed, allowed, when, reason):
    st["contr"] = billed - allowed
    st["wo"] = allowed
    st["wo_reasons"].append(reason)
    st["events"].append(when)


# ----------------------------------------------------------------------------------------
# Simulate the claims
# ----------------------------------------------------------------------------------------
rows = []
member_idx = rng.choice(N_MEMBERS, size=N_CLAIMS, p=visit_w)
for n in range(N_CLAIMS):
    enc = enc_dates[n]
    m = members[int(member_idx[n])]
    age = enc.year - m["Date_of_Birth"].year - ((enc.month, enc.day) < (m["Date_of_Birth"].month, m["Date_of_Birth"].day))
    dept = pick_department(age, m["kid"])
    fac = pick_facility(dept)
    fac_type = [f[2] for f in FACILITIES if f[0] == fac][0]
    prov = str(rng.choice([p[0] for p in PROVIDERS if p[3] == dept]))
    cpt, icd = pick_pair(dept)
    los = pick_los(dept, fac_type)
    payer_id, plan = m["payer_id"], m["plan"]
    payer = PAYER_BY_ID[payer_id]
    is_self = payer_id == SELF_PAY_ID

    submit = min(add(enc, int(np.clip(rng.gamma(3, 2.2), 1, 21))), add(CUTOFF, -1))
    age_days = (CUTOFF - submit).days

    billed = int(round((BASE_CHARGE[cpt] * rng.uniform(0.90, 1.10) + los * DAILY_FACILITY_CHARGE) * 100))
    allowed = int(round(billed * payer[5] * rng.uniform(0.96, 1.04)))
    allowed = min(allowed, billed - 1)
    pr = allowed if is_self else int(round(min(allowed, allowed * PR_RATE[plan] * rng.uniform(0.8, 1.2))))
    pay_prob = 0.85 if payer[2] == "Medicaid" else 0.96

    st = dict(payer_paid=0, pat_paid=0, contr=0, wo=0, payer_bal=0, pat_bal=0, events=[], wo_reasons=[],
              payment_date=None, partial=False, status=None)
    denial_reason = denial_date = appeal_date = appeal_outcome = None

    if is_self:
        # Patient-pay account: discount posted at billing; patient pays in full / half / nothing
        st["contr"] = billed - allowed
        r = rng.random()
        pay_amt = allowed if r < 0.72 else (allowed // 2 if r < 0.80 else 0)
        pay_date = add(submit, int(rng.gamma(2.5, 22)))
        if pay_amt > 0 and pay_date <= CUTOFF:
            st["pat_paid"] = pay_amt
            st["events"].append(pay_date)
            rest = allowed - pay_amt
        else:
            rest = allowed
        if rest > 0:
            if age_days > 180:
                st["wo"] += rest
                st["wo_reasons"].append("Bad debt (patient balance)")
                st["events"].append(add(submit, 180))
            else:
                st["pat_bal"] = rest
        if st["pat_paid"] == allowed:
            st["status"] = "Paid"
        elif st["pat_paid"] > 0:
            st["status"] = "Partially Paid"
        elif st["pat_bal"] > 0:
            st["status"] = "Patient Billed"
        else:
            st["status"] = "Written Off"
    else:
        lag = int(max(14 if payer_id == "P09" else 5, round(rng.gamma(4, payer[4] / 4))))
        lost = rng.random() < 0.025                       # claim "lost" by the payer
        rescued = lost and rng.random() < 0.5
        if lost and rescued:
            lag += int(rng.integers(60, 150))
        adjud = None if (lost and not rescued) else add(submit, lag)

        if adjud is None or adjud > CUTOFF:               # not yet adjudicated
            if lost and not rescued and age_days > 200:
                write_off_denied(st, billed, allowed, add(submit, 200), "No response from payer")
                st["status"] = "Written Off"
            else:
                st["payer_bal"] = billed
                if lost and age_days > 45:
                    st["status"] = "No Response"
                elif age_days < 10:
                    st["status"] = "Submitted"
                else:
                    st["status"] = "In Process" if rng.random() < 0.55 else "Pending"
        else:
            p_den = denial_probability(payer_id, dept, fac, submit)
            if rng.random() < p_den:                       # claim denied at first pass
                denial_reason = pick_denial(payer_id, dept, fac, submit)
                info = DENIAL_INFO[denial_reason]
                denial_date = adjud
                st["events"].append(denial_date)
                if rng.random() < info[6]:                 # appeal filed?
                    ap = add(adjud, rng.integers(5, 26))
                    if ap > CUTOFF:
                        st["payer_bal"], st["status"] = billed, "Denied"
                    else:
                        appeal_date = ap
                        st["events"].append(ap)
                        decision = add(ap, rng.integers(25, 71))
                        overturn = rng.random() < info[7]
                        paid_on = add(decision, rng.integers(7, 22))
                        if overturn and paid_on <= CUTOFF:
                            appeal_outcome, st["status"] = "Overturned", "Paid"
                            settle_insured(st, paid_on, billed, allowed, pr, pay_prob, allow_short=False)
                        elif (not overturn) and add(decision, 3) <= CUTOFF:
                            appeal_outcome, st["status"] = "Upheld", "Written Off"
                            write_off_denied(st, billed, allowed, add(decision, 3), "Denial upheld on appeal")
                        else:
                            appeal_outcome, st["status"] = "Pending", "Appealed"
                            st["payer_bal"] = billed
                else:                                      # no appeal
                    wo_date = add(adjud, rng.integers(45, 91))
                    if wo_date <= CUTOFF:
                        write_off_denied(st, billed, allowed, wo_date, "Denial not appealed")
                        st["status"] = "Written Off"
                    else:
                        st["payer_bal"], st["status"] = billed, "Denied"
            else:
                settle_insured(st, adjud, billed, allowed, pr, pay_prob, allow_short=True)
                st["status"] = "Partially Paid" if st["partial"] or st["payer_bal"] > 0 else "Paid"

    outstanding = st["payer_bal"] + st["pat_bal"]
    assert billed == st["payer_paid"] + st["pat_paid"] + st["contr"] + st["wo"] + outstanding, "reconciliation"

    reasons = sorted(set(st["wo_reasons"]))
    wo_reason = None if not reasons else (reasons[0] if len(reasons) == 1 else "Multiple")

    if outstanding == 0:
        last_fu = max(st["events"]) if st["events"] else submit
    else:
        last_fu = add(submit, int(rng.uniform(0.4, 1.0) * age_days))
        for extra in [denial_date, appeal_date, st["payment_date"]]:
            if extra and extra > last_fu:
                last_fu = extra
        last_fu = min(last_fu, CUTOFF)

    rows.append({
        "Invoice_Number": f"INV-{n + 1:06d}", "Member_ID": m["Member_ID"], "Encounter_Date": enc,
        "Age_at_Encounter": age, "Facility_ID": fac, "Department": dept, "Provider_ID": prov,
        "Diagnosis_Code": icd, "Procedure_Code": cpt, "Payer_ID": payer_id, "Plan_Type": plan,
        "Length_of_Stay_Days": los, "Claim_Submission_Date": submit, "Claim_Status": st["status"],
        "Denial_Reason": denial_reason, "Denial_Date": denial_date, "Appeal_Date": appeal_date,
        "Appeal_Outcome": appeal_outcome,
        "Billed_USD": billed / 100, "Allowed_USD": allowed / 100, "Payer_Paid_USD": st["payer_paid"] / 100,
        "Patient_Paid_USD": st["pat_paid"] / 100, "Contractual_Adjustment_USD": st["contr"] / 100,
        "WriteOff_USD": st["wo"] / 100, "WriteOff_Reason": wo_reason,
        "Payer_Balance_USD": st["payer_bal"] / 100, "Patient_Balance_USD": st["pat_bal"] / 100,
        "Outstanding_AR_USD": outstanding / 100, "Patient_Responsibility_USD": pr / 100,
        "Payment_Date": st["payment_date"],
        "Days_to_Payment": (st["payment_date"] - submit).days if st["payment_date"] else None,
        "Last_Follow_Up_Date": last_fu,
        "Timely_Filing_Deadline": add(submit, payer[3]) if payer[3] else None,
    })

claims = pd.DataFrame(rows)

# ----------------------------------------------------------------------------------------
# Derived columns (also written to Excel as live formulas that depend on the cut-off date)
# ----------------------------------------------------------------------------------------
BUCKETS = [(30, "0-30 days"), (60, "31-60 days"), (90, "61-90 days"), (120, "91-120 days")]


def bucket(days):
    for limit, label in BUCKETS:
        if days <= limit:
            return label
    return "120+ days"


claims["Days_Since_Submission"] = [(CUTOFF - d0).days for d0 in claims["Claim_Submission_Date"]]
claims["Account_Status"] = np.where(claims["Outstanding_AR_USD"] > 0.004, "Open", "Closed")
claims["Aging_Bucket"] = [("Closed" if a == "Closed" else bucket(dd))
                          for a, dd in zip(claims["Account_Status"], claims["Days_Since_Submission"])]


def tf_status(acct, deadline):
    if acct == "Closed":
        return "Closed"
    if deadline is None or pd.isna(deadline):
        return "N/A"
    return "Active" if CUTOFF <= deadline else "Overdue"


claims["Timely_Filing_Status"] = [tf_status(a, dl) for a, dl in zip(claims["Account_Status"],
                                                                    claims["Timely_Filing_Deadline"])]

# ----------------------------------------------------------------------------------------
# Python-side sanity checks
# ----------------------------------------------------------------------------------------
recon = (claims.Billed_USD - claims.Payer_Paid_USD - claims.Patient_Paid_USD - claims.Contractual_Adjustment_USD
         - claims.WriteOff_USD - claims.Outstanding_AR_USD).abs().max()
assert recon < 0.005
assert (claims.Claim_Submission_Date >= claims.Encounter_Date).all()
assert (claims[claims.Department == "Pediatrics"].Age_at_Encounter < 18).all()
assert claims[claims.Payer_ID == SELF_PAY_ID].Denial_Reason.isna().all()
for c in ["Payment_Date", "Denial_Date", "Appeal_Date", "Last_Follow_Up_Date"]:
    assert (claims[c].dropna() <= CUTOFF).all(), c

# ----------------------------------------------------------------------------------------
# Dimension DataFrames
# ----------------------------------------------------------------------------------------
dim_payer = pd.DataFrame([(p[0], p[1], p[2], p[3]) for p in PAYERS],
                         columns=["Payer_ID", "Payer_Name", "Payer_Type", "Timely_Filing_Days"])
dim_facility = pd.DataFrame(FACILITIES, columns=["Facility_ID", "Facility_Name", "Facility_Type"])
dim_department = pd.DataFrame(DEPARTMENTS, columns=["Department", "Service_Line", "Hospital_Only"])
dim_provider = pd.DataFrame(PROVIDERS, columns=["Provider_ID", "Provider_Name", "Credential", "Department"])
dim_procedure = pd.DataFrame([(c, ds, b) for c, ds, b in PROCEDURES],
                             columns=["Procedure_Code", "Procedure_Description", "Base_Charge_USD"])
dim_diagnosis = pd.DataFrame(DIAGNOSES, columns=["Diagnosis_Code", "Diagnosis_Description"])
dim_denial = pd.DataFrame([(d[0], d[1], d[2], GROUP_LABEL[d[2]], d[3], d[4]) for d in DENIALS],
                          columns=["Denial_Reason", "CARC_Code", "Denial_Group_Code", "Denial_Group",
                                   "Denial_Category", "Preventable"])
used_members = set(claims.Member_ID)
dim_member = pd.DataFrame([{k: m[k] for k in ("Member_ID", "Sex", "Date_of_Birth", "Postal_Code")}
                           for m in members if m["Member_ID"] in used_members])
cal_days = pd.date_range("2025-01-01", "2026-12-31")
dim_date = pd.DataFrame({
    "Date": [d0.date() for d0 in cal_days], "Year": cal_days.year, "Quarter": ["Q%d" % q for q in cal_days.quarter],
    "Month_Number": cal_days.month, "Month_Name": cal_days.strftime("%b"),
    "Year_Month": cal_days.strftime("%Y-%m"), "Day_of_Week": cal_days.strftime("%a"),
})

# Flat CSV (fact joined to dimensions) for quick Excel / pivot use
flat = (claims.merge(dim_payer[["Payer_ID", "Payer_Name", "Payer_Type"]], on="Payer_ID", how="left")
        .merge(dim_facility[["Facility_ID", "Facility_Name", "Facility_Type"]], on="Facility_ID", how="left")
        .merge(dim_provider[["Provider_ID", "Provider_Name"]], on="Provider_ID", how="left")
        .merge(dim_procedure[["Procedure_Code", "Procedure_Description"]], on="Procedure_Code", how="left")
        .merge(dim_denial[["Denial_Reason", "CARC_Code", "Denial_Group", "Denial_Category", "Preventable"]],
               on="Denial_Reason", how="left")
        .merge(dim_member[["Member_ID", "Sex", "Postal_Code"]], on="Member_ID", how="left"))

# ----------------------------------------------------------------------------------------
# Workbook helpers
# ----------------------------------------------------------------------------------------
FONT = "Arial"
F_BODY = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=14, bold=True)
F_INPUT = Font(name=FONT, size=10, color="0000FF", bold=True)
FILL_HEAD = PatternFill("solid", fgColor="1F3864")
FILL_INPUT = PatternFill("solid", fgColor="FFFF00")
FILL_SECTION = PatternFill("solid", fgColor="D9E2F3")
WRAP = Alignment(wrap_text=True, vertical="top")

DATE_COLS = {"Encounter_Date", "Claim_Submission_Date", "Denial_Date", "Appeal_Date", "Payment_Date",
             "Last_Follow_Up_Date", "Timely_Filing_Deadline", "Date_of_Birth", "Date"}
MONEY_COLS = {c for c in claims.columns if c.endswith("_USD")}


def write_table(ws, df, widths=None, start_row=1, text_cols=()):
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=start_row, column=j, value=col)
        c.font, c.fill = F_HEAD, FILL_HEAD
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, rec in enumerate(df.itertuples(index=False), start=start_row + 1):
        for j, v in enumerate(rec, start=1):
            if v is None or (isinstance(v, float) and np.isnan(v)):
                v = None
            elif isinstance(v, (np.integer,)):
                v = int(v)
            elif isinstance(v, (np.floating,)):
                v = float(v)
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = F_BODY
            name = df.columns[j - 1]
            if name in DATE_COLS:
                cell.number_format = "yyyy-mm-dd"
            elif name in MONEY_COLS or name == "Base_Charge_USD":
                cell.number_format = "#,##0.00"
    for j, col in enumerate(df.columns, start=1):
        w = (widths or {}).get(col)
        if w is None:
            sample = [len(str(x)) for x in df[col].head(200).tolist()]
            w = min(max([len(col)] + sample) + 2, 46)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(df.columns))}{start_row + len(df)}"


def write_text_rows(ws, rows, widths, header=True):
    for i, rec in enumerate(rows, start=1):
        for j, v in enumerate(rec, start=1):
            c = ws.cell(row=i, column=j, value=v)
            c.font = F_BODY
            c.alignment = WRAP
            if header and i == 1:
                c.font, c.fill = F_HEAD, FILL_HEAD
    for j, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(j)].width = w


# ----------------------------------------------------------------------------------------
# Build the workbook
# ----------------------------------------------------------------------------------------
wb = Workbook()
ws_readme = wb.active
ws_readme.title = "README"
ws_dict = wb.create_sheet("Data_Dictionary")
ws_val = wb.create_sheet("Validation")
ws_log = wb.create_sheet("Change_Log")
ws_cfg = wb.create_sheet("Config")
ws_claims = wb.create_sheet("Claims")
dim_sheets = {}
for name in ["Dim_Payer", "Dim_Facility", "Dim_Department", "Dim_Provider", "Dim_Procedure", "Dim_Diagnosis",
             "Dim_Denial", "Dim_Member", "Dim_Date"]:
    dim_sheets[name] = wb.create_sheet(name)

# ---- Config -------------------------------------------------------------------------
ws_cfg["A1"], ws_cfg["B1"] = "Cut-off date (aging)", CUTOFF
ws_cfg["A1"].font = F_BOLD
ws_cfg["B1"].font, ws_cfg["B1"].fill, ws_cfg["B1"].number_format = F_INPUT, FILL_INPUT, "yyyy-mm-dd"
notes = [
    "Legend: yellow cell with blue text = editable input.",
    "B1 drives Days_Since_Submission, Account_Status, Aging_Bucket and Timely_Filing_Status in the Claims sheet "
    "(they are live formulas). It replaces TODAY(), so the report is reproducible.",
    "The claims were simulated up to 2026-10-31. Only move the cut-off date FORWARD for what-if aging; moving it "
    "backwards would put some events (payments, appeals) after the cut-off.",
    "Timely-filing days per payer live in Dim_Payer (used when the data was generated; "
    "Timely_Filing_Deadline in Claims is stored as a value).",
]
for i, t in enumerate(notes, start=3):
    c = ws_cfg.cell(row=i, column=1, value=t)
    c.font, c.alignment = F_BODY, WRAP
    ws_cfg.merge_cells(start_row=i, start_column=1, end_row=i, end_column=4)
    ws_cfg.row_dimensions[i].height = 44
ws_cfg.column_dimensions["A"].width = 30
ws_cfg.column_dimensions["B"].width = 16
ws_cfg.column_dimensions["C"].width = 30
ws_cfg.column_dimensions["D"].width = 40

# ---- Claims (fact table) ------------------------------------------------------------
FORMULA_COLS = ["Days_Since_Submission", "Account_Status", "Aging_Bucket", "Timely_Filing_Status"]
fact_cols = [c for c in claims.columns if c not in FORMULA_COLS] + FORMULA_COLS
claims = claims[fact_cols]
col_letter = {c: get_column_letter(i + 1) for i, c in enumerate(fact_cols)}
n = len(claims)
write_table(ws_claims, claims.drop(columns=FORMULA_COLS), widths={"Denial_Reason": 40, "WriteOff_Reason": 28})
for r in range(2, n + 2):
    L = col_letter
    formulas = {
        "Days_Since_Submission": f"=Config!$B$1-{L['Claim_Submission_Date']}{r}",
        "Account_Status": f'=IF({L["Outstanding_AR_USD"]}{r}>0.004,"Open","Closed")',
        "Aging_Bucket": (f'=IF({L["Account_Status"]}{r}="Closed","Closed",IF({L["Days_Since_Submission"]}{r}<=30,'
                         f'"0-30 days",IF({L["Days_Since_Submission"]}{r}<=60,"31-60 days",'
                         f'IF({L["Days_Since_Submission"]}{r}<=90,"61-90 days",'
                         f'IF({L["Days_Since_Submission"]}{r}<=120,"91-120 days","120+ days")))))'),
        "Timely_Filing_Status": (f'=IF({L["Account_Status"]}{r}="Closed","Closed",'
                                 f'IF({L["Timely_Filing_Deadline"]}{r}="","N/A",'
                                 f'IF(Config!$B$1<={L["Timely_Filing_Deadline"]}{r},"Active","Overdue")))'),
    }
    for c in FORMULA_COLS:
        cell = ws_claims[f"{L[c]}{r}"]
        cell.value, cell.font = formulas[c], F_BODY
for c in FORMULA_COLS:
    j = fact_cols.index(c) + 1
    ws_claims.cell(row=1, column=j, value=c).font = F_HEAD
    ws_claims.cell(row=1, column=j).fill = PatternFill("solid", fgColor="2E75B6")
    ws_claims.column_dimensions[get_column_letter(j)].width = 22
ws_claims.auto_filter.ref = f"A1:{get_column_letter(len(fact_cols))}{n + 1}"

# ---- Dimensions ---------------------------------------------------------------------
write_table(dim_sheets["Dim_Payer"], dim_payer, widths={"Payer_Name": 48})
write_table(dim_sheets["Dim_Facility"], dim_facility)
write_table(dim_sheets["Dim_Department"], dim_department)
write_table(dim_sheets["Dim_Provider"], dim_provider)
write_table(dim_sheets["Dim_Procedure"], dim_procedure, widths={"Procedure_Description": 52})
write_table(dim_sheets["Dim_Diagnosis"], dim_diagnosis, widths={"Diagnosis_Description": 52})
write_table(dim_sheets["Dim_Denial"], dim_denial, widths={"Denial_Reason": 46, "Denial_Group": 30})
write_table(dim_sheets["Dim_Member"], dim_member)
write_table(dim_sheets["Dim_Date"], dim_date)

# ---- Data dictionary ----------------------------------------------------------------
DICT = [
    ("Invoice_Number", "Text", "Unique claim/invoice ID (primary key of Claims).", "Generated"),
    ("Member_ID", "Text", "Patient/member ID. Links to Dim_Member.", "Generated"),
    ("Encounter_Date", "Date", "Date of service.", "Generated"),
    ("Age_at_Encounter", "Integer", "Patient age on the encounter date.", "Generated"),
    ("Facility_ID", "Text", "Links to Dim_Facility.", "Generated"),
    ("Department", "Text", "Clinical department. Links to Dim_Department.", "Generated"),
    ("Provider_ID", "Text", "Rendering provider. Links to Dim_Provider.", "Generated"),
    ("Diagnosis_Code", "Text", "ICD-10 code. Links to Dim_Diagnosis.", "Generated"),
    ("Procedure_Code", "Integer", "CPT code. Links to Dim_Procedure.", "Generated"),
    ("Payer_ID", "Text", "Payer. Links to Dim_Payer (P11 = Self-Pay).", "Generated"),
    ("Plan_Type", "Text", "HMO / PPO / HDHP / POS / EPO, Medicare Advantage, Original Medicare, Medicaid Managed Care or Self-Pay.", "Generated"),
    ("Length_of_Stay_Days", "Integer", "0 = outpatient; 1-8 = inpatient days (hospitals only; adds a daily facility charge).", "Generated"),
    ("Claim_Submission_Date", "Date", "Date the claim was sent to the payer (for Self-Pay: first patient statement).", "Generated"),
    ("Claim_Status", "Text", "Payer-side status: Submitted, In Process, Pending, No Response, Denied, Appealed, Partially Paid, Paid, Written Off, Patient Billed (self-pay only).", "Generated"),
    ("Denial_Reason", "Text", "First-pass denial reason (blank = not denied). Kept even if the denial was later overturned. Links to Dim_Denial.", "Generated"),
    ("Denial_Date", "Date", "Date of the first-pass denial.", "Generated"),
    ("Appeal_Date", "Date", "Date the appeal was filed (blank = no appeal filed).", "Generated"),
    ("Appeal_Outcome", "Text", "Overturned / Upheld / Pending (blank = no appeal).", "Generated"),
    ("Billed_USD", "Currency", "Gross charges (CPT base charge +/-10%, plus daily facility charge for inpatient days).", "Generated"),
    ("Allowed_USD", "Currency", "Expected contractual reimbursement (known at billing).", "Generated"),
    ("Payer_Paid_USD", "Currency", "Cash received from the payer.", "Generated"),
    ("Patient_Paid_USD", "Currency", "Cash received from the patient.", "Generated"),
    ("Contractual_Adjustment_USD", "Currency", "Billed minus Allowed, booked when the claim is adjudicated or written off (Self-Pay: discount at billing).", "Generated"),
    ("WriteOff_USD", "Currency", "Amount written off (denials not recovered, underpayments, patient bad debt).", "Generated"),
    ("WriteOff_Reason", "Text", "Why the write-off happened (blank = none).", "Generated"),
    ("Payer_Balance_USD", "Currency", "Open balance owed by the payer (gross charges until the claim is adjudicated).", "Generated"),
    ("Patient_Balance_USD", "Currency", "Open balance owed by the patient.", "Generated"),
    ("Outstanding_AR_USD", "Currency", "Payer_Balance + Patient_Balance. This is the A/R.", "Generated"),
    ("Patient_Responsibility_USD", "Currency", "Patient's share of the allowed amount (deductible / coinsurance / copay; 100% for Self-Pay).", "Generated"),
    ("Payment_Date", "Date", "Date of the first payer payment (blank = no payer payment).", "Generated"),
    ("Days_to_Payment", "Integer", "Payment_Date minus Claim_Submission_Date (blank if no payer payment).", "Derived at generation"),
    ("Last_Follow_Up_Date", "Date", "Last work/activity date on the account (closure date for closed accounts).", "Generated"),
    ("Timely_Filing_Deadline", "Date", "Submission date + the payer's timely-filing days (blank for Self-Pay).", "Generated"),
    ("Days_Since_Submission", "Integer", "Cut-off date minus Claim_Submission_Date.", "FORMULA (uses Config!B1)"),
    ("Account_Status", "Text", "Open if Outstanding_AR_USD > 0, otherwise Closed.", "FORMULA"),
    ("Aging_Bucket", "Text", "0-30 / 31-60 / 61-90 / 91-120 / 120+ days for open accounts; Closed otherwise.", "FORMULA"),
    ("Timely_Filing_Status", "Text", "Active / Overdue for open payer claims; Closed; N/A for Self-Pay.", "FORMULA"),
]
assert [d[0] for d in DICT] == fact_cols, "dictionary out of sync with Claims columns"
write_text_rows(ws_dict, [("Column (Claims)", "Type", "Description", "Origin")] + DICT, [30, 12, 100, 26])

# ---- Validation (live formulas) -----------------------------------------------------
def R(col):
    return f"Claims!${col_letter[col]}$2:${col_letter[col]}${n + 1}"


ws_val["A1"] = f"Validation & KPI sanity checks (v{VERSION}: all values are live formulas)"
ws_val["A1"].font = F_TITLE
checks = [
    ("A. Integrity checks", None, None, None),
    ("Claim rows", f"=COUNTA({R('Invoice_Number')})", f"{N_CLAIMS:,}", "Row count"),
    ("Rows where Billed <> Paid + Adjustments + Write-off + A/R",
     f"=SUMPRODUCT(--(ABS({R('Billed_USD')}-{R('Payer_Paid_USD')}-{R('Patient_Paid_USD')}-{R('Contractual_Adjustment_USD')}-{R('WriteOff_USD')}-{R('Outstanding_AR_USD')})>0.01))",
     "0", "Money reconciles to the cent"),
    ("Rows where A/R <> Payer balance + Patient balance",
     f"=SUMPRODUCT(--(ABS({R('Outstanding_AR_USD')}-{R('Payer_Balance_USD')}-{R('Patient_Balance_USD')})>0.01))", "0", ""),
    ("Rows submitted before the encounter date",
     f"=SUMPRODUCT(--({R('Claim_Submission_Date')}<{R('Encounter_Date')}))", "0", ""),
    ("Pediatrics claims with patient age >= 18",
     f'=COUNTIFS({R("Department")},"Pediatrics",{R("Age_at_Encounter")},">=18")', "0", ""),
    ("Self-Pay claims carrying a payer denial reason",
     f'=COUNTIFS({R("Payer_ID")},"{SELF_PAY_ID}",{R("Denial_Reason")},"<>")', "0", "Self-pay cannot be denied by a payer"),
    ("B. KPIs (compare with the earlier draft file)", None, None, None),
    ("Total billed (USD)", f"=SUM({R('Billed_USD')})", "", ""),
    ("Payer paid (USD)", f"=SUM({R('Payer_Paid_USD')})", "", ""),
    ("Patient paid (USD)", f"=SUM({R('Patient_Paid_USD')})", "", ""),
    ("Contractual adjustments (USD)", f"=SUM({R('Contractual_Adjustment_USD')})", "", ""),
    ("Write-offs (USD)", f"=SUM({R('WriteOff_USD')})", "", ""),
    ("Open A/R (USD)", f"=SUM({R('Outstanding_AR_USD')})", "", ""),
    ("Gross collection rate = Paid / Billed (all claims)",
     f"=(SUM({R('Payer_Paid_USD')})+SUM({R('Patient_Paid_USD')}))/SUM({R('Billed_USD')})", "17.7%", "Lower than net because contractual discounts and open A/R are included"),
    ("Net collection rate, closed accounts = Paid / (Billed - Contractual adj.)",
     f'=(SUMIFS({R("Payer_Paid_USD")},{R("Account_Status")},"Closed")+SUMIFS({R("Patient_Paid_USD")},{R("Account_Status")},"Closed"))/(SUMIFS({R("Billed_USD")},{R("Account_Status")},"Closed")-SUMIFS({R("Contractual_Adjustment_USD")},{R("Account_Status")},"Closed"))',
     "18.9% (all claims)", "Rule of thumb: ~90-96%. Open A/R is excluded because it is not yet resolved"),
    ("Initial denial rate (insured claims)",
     f'=COUNTIFS({R("Denial_Reason")},"<>")/COUNTIFS({R("Payer_ID")},"<>{SELF_PAY_ID}")', "n/a", "Rule of thumb: ~5-15%"),
    ("Appeal success rate",
     f'=COUNTIFS({R("Appeal_Outcome")},"Overturned")/(COUNTIFS({R("Appeal_Outcome")},"Overturned")+COUNTIFS({R("Appeal_Outcome")},"Upheld"))',
     "n/a (no appeal data)", ""),
    ("Open claims (count)", f'=COUNTIFS({R("Account_Status")},"Open")', "530", ""),
    ("% of open claims older than 90 days",
     f'=(COUNTIFS({R("Aging_Bucket")},"91-120 days")+COUNTIFS({R("Aging_Bucket")},"120+ days"))/COUNTIFS({R("Account_Status")},"Open")',
     "95.8%", "Healthy A/R is mostly under 60 days"),
    ("Average days from submission to payer payment", f"=AVERAGE({R('Days_to_Payment')})", "n/a (no payment date)", ""),
    ("Open payer claims past timely-filing deadline",
     f'=COUNTIFS({R("Timely_Filing_Status")},"Overdue")', "n/a", "Revenue at risk"),
    ("Self-Pay claims carrying a payer denial reason (the earlier draft had 65)",
     f'=COUNTIFS({R("Payer_ID")},"{SELF_PAY_ID}",{R("Denial_Reason")},"<>")', "65", ""),
    ("C. Open A/R by aging bucket (USD)", None, None, None),
]
for b in ["0-30 days", "31-60 days", "61-90 days", "91-120 days", "120+ days"]:
    checks.append((b, f'=SUMIFS({R("Outstanding_AR_USD")},{R("Aging_Bucket")},"{b}")', "", ""))

hdr = ["Check / KPI", f"v{VERSION} (live formula)", "Earlier draft", "Note"]
for j, h in enumerate(hdr, start=1):
    c = ws_val.cell(row=3, column=j, value=h)
    c.font, c.fill = F_HEAD, FILL_HEAD
row = 4
pct_labels = ("rate", "% of open")
for label, formula, old, note in checks:
    if formula is None:
        c = ws_val.cell(row=row, column=1, value=label)
        c.font = F_BOLD
        for j in range(1, 5):
            ws_val.cell(row=row, column=j).fill = FILL_SECTION
    else:
        ws_val.cell(row=row, column=1, value=label).font = F_BODY
        v = ws_val.cell(row=row, column=2, value=formula)
        v.font = F_BODY
        if any(k in label.lower() for k in pct_labels):
            v.number_format = "0.0%"
        elif "(usd)" in label.lower() or label.endswith("days"):
            v.number_format = "#,##0"
        elif "average days" in label.lower():
            v.number_format = "0.0"
        else:
            v.number_format = "#,##0"
        o = ws_val.cell(row=row, column=3, value=old)
        o.font = F_BODY
        o.alignment = Alignment(horizontal="right")
        ws_val.cell(row=row, column=4, value=note).font = F_BODY
    row += 1
note_row = row + 1
ws_val.cell(row=note_row, column=1,
            value="'Earlier draft' column = values measured on the last draft workbook before this first release (typed in, not formulas). "
                  "'Rule of thumb' ranges are general guidance for synthetic-data realism, not targets for any real organisation."
            ).font = F_BODY
ws_val.column_dimensions["A"].width = 62
ws_val.column_dimensions["B"].width = 20
ws_val.column_dimensions["C"].width = 24
ws_val.column_dimensions["D"].width = 44

# ---- Change log ---------------------------------------------------------------------
LOG = [
    ("#", "Problem found in the earlier draft", f"What changed in v{VERSION}", "Why it matters"),
    (1, "96% of open claims were >90 days old (average 413 days); only 150 of 680 claims were closed.",
     "Claims now follow a time-based lifecycle: most older claims are closed (paid, written off or resolved) and open A/R is mostly recent.",
     "A/R aging and collection KPIs become meaningful instead of showing a collapse."),
    (2, "Self-Pay claims had payer denials (65), CARC codes and payer resubmission deadlines; Medicare/Medicaid had few or none.",
     "Self-Pay is a patient-pay account: no denials, no CARC, no timely filing. All insured payers can deny.",
     "Denial analysis by payer is now logical."),
    (3, "All 68 Denied claims had one reason (Authorization missing).",
     "10 denial reasons with payer/department-specific mixes; 3 reasons added (50 medical necessity, 18 duplicate, 96 non-covered).",
     "Pareto and root-cause analysis now work."),
    (4, "Only CO/OA groups; no patient responsibility; adjustments only on Paid claims.",
     "Patient_Responsibility_USD, Patient_Paid_USD, Contractual_Adjustment_USD and WriteOff_USD added to every claim.",
     "A/R is split into payer vs patient balances, as in real RCM."),
    (5, "No payment, denial or appeal dates, no allowed amount.",
     "Added Payment_Date, Days_to_Payment, Denial_Date, Appeal_Date, Appeal_Outcome and Allowed_USD.",
     "Enables Days to Payment, Net Collection Rate and Appeal Success Rate."),
    (6, "Uniform distributions (25% per payer, equal departments, uniform Length of Stay); 12 providers; 4 payer types only.",
     "Weighted payer mix (11 named payers), weighted departments, realistic LOS (hospitals only), 18 providers.",
     "Charts show real differences between payers and departments."),
    (7, "Encounter volume fell ~70% in 2026 (about 15/month vs 49/month in 2025).",
     "Steady monthly volume with weekday pattern, a mild winter peak and slow growth.",
     "Trend charts are no longer misleading."),
    (8, "Artificial fields: 407 follow-ups exactly 14 days after submission, sequential postal codes, 35 names reused across IDs.",
     "Follow-up dates reflect account activity; real ZIP-style codes per member; patient names removed.",
     "No fake patterns and no name-like data."),
    (9, "8 check columns were 'OK' on every row; Data_Quality_Notes repeated other columns.",
     "Removed; replaced by the Validation sheet with live formulas.",
     "Smaller, cleaner model."),
    (10, "Spanish and English mixed (Cerrado, Vencido, Vigente, sheet names).",
     "Everything is in English (Closed, Open, Overdue, Active...).",
     "Portfolio-ready for English-speaking recruiters."),
    (11, "One wide table, 680 rows.",
     "Star schema: Claims fact (6,000 rows) + 9 dimension tables, plus a flat CSV.",
     "Best practice for Power BI modelling."),
]
write_text_rows(ws_log, LOG, [5, 62, 70, 52])

# ---- README -------------------------------------------------------------------------
README = [
    (f"RCM Claims Dataset v{VERSION} - first release - synthetic data for a Power BI portfolio project",),
    ("",),
    ("IMPORTANT: all data is synthetic. No real patients, claims or payer data are included. Payer and facility names are used only as labels.",),
    ("",),
    ("What is inside",),
    ("Claims = fact table (6,000 claims, Jan-2025 to Oct-2026). Dim_* sheets = dimensions. Data_Dictionary = every column. Validation = live checks and KPIs. Change_Log = what was fixed versus the earlier draft. Config = cut-off date.",),
    ("",),
    ("Power BI relationships (all many-to-one from Claims, single direction)",),
    ("Claims[Payer_ID] > Dim_Payer | Claims[Facility_ID] > Dim_Facility | Claims[Department] > Dim_Department | Claims[Provider_ID] > Dim_Provider | Claims[Procedure_Code] > Dim_Procedure | Claims[Diagnosis_Code] > Dim_Diagnosis | Claims[Denial_Reason] > Dim_Denial | Claims[Member_ID] > Dim_Member | Claims[Encounter_Date] > Dim_Date[Date]",),
    ("",),
    ("Suggested measures (DAX ideas)",),
    ("Denial Rate = DIVIDE(COUNTROWS(FILTER(Claims, NOT ISBLANK(Claims[Denial_Reason]))), COUNTROWS(FILTER(Claims, Claims[Payer_ID] <> \"P11\")))",),
    ("Net Collection Rate (closed accounts) = CALCULATE(DIVIDE(SUM(Claims[Payer_Paid_USD]) + SUM(Claims[Patient_Paid_USD]), SUM(Claims[Billed_USD]) - SUM(Claims[Contractual_Adjustment_USD])), Claims[Account_Status] = \"Closed\")",),
    ("Open A/R = SUM(Claims[Outstanding_AR_USD])   |   Appeal Success Rate = Overturned / (Overturned + Upheld)   |   Avg Days to Payment = AVERAGE(Claims[Days_to_Payment])",),
    ("",),
    ("How the data behaves (simulation rules)",),
    ("Each claim is simulated as of the cut-off date (Config!B1 = 2026-10-31): payers adjudicate after a payer-specific delay, ~12% of insured claims are denied at first pass, some denials are appealed, denials not recovered are written off, 8% of payments are short-paid, and patient balances are collected or become bad debt after 150 days. Self-Pay accounts have no payer and no denials.",),
    ("",),
    ("Built-in patterns to discover (remove this block before publishing if you want findings to be discovered)",),
    ("1) UnitedHealthcare authorisation denials jump for Oncology and Orthopedics from March 2026.  2) Riverside Clinic has more 'Eligibility inactive' denials.  3) Managed Medicaid and Centene/Ambetter pay more slowly.  4) Cigna questions medical necessity on Emergency visits.",),
    ("",),
    ("Re-generate or change the data: run rcm_dataset.py (Python 3, pandas, numpy, openpyxl). Change SEED, N_CLAIMS or the payer assumptions at the top of the script.",),
]
for i, (t,) in enumerate(README, start=1):
    c = ws_readme.cell(row=i, column=1, value=t)
    c.font = F_TITLE if i == 1 else (F_BOLD if t and len(t) < 110 and not t.startswith(("Claims", "Each", "1)", "Denial", "Net", "Open", "Re-gen")) else F_BODY)
    c.alignment = WRAP
ws_readme.column_dimensions["A"].width = 150
for i in (6, 9, 12, 13, 14, 15, 17, 19, 21):
    ws_readme.row_dimensions[i].height = 44
ws_readme.row_dimensions[9].height = 60

os.makedirs(OUT_DIR, exist_ok=True)
xlsx_path = os.path.join(OUT_DIR, XLSX_NAME)
wb.save(xlsx_path)
flat.to_csv(os.path.join(OUT_DIR, CSV_NAME), index=False)

# ---- Console summary (for the author) -------------------------------------------------
ins = claims[claims.Payer_ID != SELF_PAY_ID]
paid_tot = claims.Payer_Paid_USD.sum() + claims.Patient_Paid_USD.sum()
print("Saved:", xlsx_path)
print("Claims:", len(claims), "| Billed $%.0f | Outstanding $%.0f" % (claims.Billed_USD.sum(), claims.Outstanding_AR_USD.sum()))
cl = claims[claims.Account_Status == "Closed"]
print("Net collection rate (closed): %.1f%%" % (100 * (cl.Payer_Paid_USD.sum() + cl.Patient_Paid_USD.sum()) / (cl.Billed_USD.sum() - cl.Contractual_Adjustment_USD.sum())))
print("Initial denial rate (insured): %.1f%%" % (100 * ins.Denial_Reason.notna().mean()))
print("Open accounts:", (claims.Account_Status == "Open").sum())
print(claims.Claim_Status.value_counts().to_string())
print(claims.Aging_Bucket.value_counts().to_string())
print(claims.WriteOff_Reason.value_counts().to_string())
