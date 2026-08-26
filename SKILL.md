---
name: itr-computation
description: >
  Generate Computation of Income & Tax Liability Excel statements from Indian Income Tax Return
  (ITR) forms. ALWAYS use this skill when: the user mentions "computation of income", "computation
  sheet", "ITR form to Excel", wants to process Form_pdf_*.pdf or JSON files from AY folders, is a
  CA or tax practitioner extracting data from client ITR forms, asks about "assessment year"
  folders, mentions ITR-4, ITR-2, ITR-U, ITR-1, 44AD presumptive income, or wants income tax
  workings from filed returns. Also trigger when the user says "make computation from ITR form",
  "extract data from the ITR", "generate the statement from the filed return", or refers to
  challan payments, TDS schedules, or Part B/C/D of an ITR. Handles both the raw JSON export from
  the e-filing portal (preferred source when present) and Java-serialized PDF wrappers downloaded
  from India's Income Tax portal.
---

# ITR Computation of Income Skill

## Overview

Automates generating **Computation of Income & Tax Liability** Excel files from ITR forms filed on
India's Income Tax portal. Read the filed ITR, extract income/deduction/tax figures, and produce a
client-ready computation statement saved alongside the ITR in each AY folder.

Two possible sources per AY folder, in preference order:

1. **JSON export** (`*.json`, usually the ack number as filename) — the government's own
   structured schema, with every figure the portal computed already as a plain number. Far more
   reliable than PDF text extraction. **Use this whenever present.**
2. **`Form_pdf_*.pdf`** — a Java-serialized wrapper around the filed PDF. Fall back to this only
   when no JSON file exists for that AY, or to fill in a detail the JSON doesn't carry (e.g. an
   itemised salary allowance breakup).

---

## Typical Folder Structure

```
Client_Name/
├── AY 2023-24/
│   ├── Form_pdf_XXXXXXXXX.pdf    ← ITR form (Java-serialized wrapper — NOT a real PDF)
│   ├── ACK*.pdf                  ← Acknowledgement (same wrapper format)
│   └── Computation_of_Income_2023_24.xlsx   ← OUTPUT goes here
├── AY 2024-25/
│   ├── XXXXXXXXXXXXXXX.json      ← Raw ITR JSON export (preferred source, if saved)
│   ├── Form_pdf_XXXXXXXXX.pdf
│   ├── ACK*.pdf
│   └── Computation_of_Income_2024_25.xlsx
```

---

## Route A — JSON export present (preferred)

### Step A1 — Locate and identify the file
Scan each `AY YYYY-YY` subfolder for a `*.json` file (commonly named after the acknowledgement
number, e.g. `123456789012345.json`). Currently only **ITR-4** JSON (top-level key `"ITR"."ITR4"`)
is auto-parsed — check the top-level key under `"ITR"` to confirm before running the script.
If it's ITR-1/2/3, fall back to Route B (PDF) or build the data dict manually per
`references/itr_json_fields.md`.

### Step A2 — Get the acknowledgement number and filed date
The JSON body itself does **not** contain the ack number — it lives in the filename and/or the
`ACK*.pdf` in the same folder. Read the ack number off the filename (or the ACK pdf name), and
let the filed date default to the JSON's own `CreationInfo.JSONCreationDate` unless the ACK pdf
shows a different actual filing date.

### Step A3 — Run the parser
```bash
python scripts/parse_itr_json.py \
  --json "/path/to/AY 2024-25/123456789012345.json" \
  --ack "123456789012345" \
  --preparer "Your Name | Your Firm" \
  --output /tmp/computation_data.json
```
This maps the raw ITR-4 JSON straight into the data dict `create_computation.py` expects —
business income (44AD, with the correct 6%/8% blended minimum), other sources, Chapter VI-A
deductions, and, critically, **the portal's own computed tax figures** (basic tax, rebate, cess)
rather than a re-derived calculation, so the Excel always agrees with what was actually filed.

It prints `WARNING:` lines to stderr whenever it had to guess (e.g. a salary block present with
no itemised exemption breakup in the JSON, or a Capital Gains/VDA schedule it doesn't parse yet).
**Read these warnings and cross-check the flagged section against the PDF or Form 16 before
sending the computation on** — everything else in the output can be trusted directly from source.

Then build the Excel exactly as in Step 5 below, passing `/tmp/computation_data.json`.

Skip straight to **Step 5** — Steps B1–B4 (PDF extraction) are not needed when this route succeeds.

---

## Route B — PDF only (no JSON saved for this AY)

### Step B1 — Locate ITR Forms

Scan each `AY YYYY-YY` subfolder for `Form_pdf_*.pdf` files. If multiple exist, use the one
with the highest acknowledgement number (latest filing).

---

## Step B2 — Extract the Embedded PDF

Files from the IT portal are Java-serialized objects containing an embedded PDF — they cannot
be read directly by pdfplumber. Use the bundled script:

```bash
python scripts/extract_pdf.py "/path/to/Form_pdf_123456.pdf" "/tmp/itr_extracted.pdf"
```

This locates the `%PDF-` byte marker and extracts everything from that point as a real PDF.
Then read with pdfplumber to get text from all pages.

---

## Step B3 — Parse ITR Fields

Refer to `references/itr_fields.md` for a complete field-by-field guide. Key fields:

### Form Type (page 1 header)
- `FORM ITR4 SUGAM` — Presumptive business income (44AD/44ADA/44AE)
- `FORM ITR-2` — Salary + Capital Gains + Other Sources (no business)
- `FORM ITR-U` — Updated return; skip cover pages and parse the underlying ITR-4/ITR-1
- `FORM ITR-1` — Simple salary + one house property

### Filing Section
- `139(1)` = Original, on time
- `139(5)` = Revised
- `139(8A)` = Updated (ITR-U) — original was never filed or was defective

### Tax Regime (CRITICAL)
**ITR-4 (AY 2024-25+):** Field A23 — "Have you exercised option to opt out of new regime?"
- "No" (didn't opt out) → **New Tax Regime**

**ITR-2 (AY 2026-27+):** Field (a2) — "Do you wish to opt out?" — "No" = **New Regime**

**AY 2022-23 and earlier:** Look for "Not opting out" / "Opting out" language.

### Critical Fields to Extract

| Field | Description |
|-------|-------------|
| B1 | Business income (= E8 from Sch BP) |
| B2(v) | Income from Salaries |
| B4 | Other Sources |
| B5 | Gross Total Income |
| E1a/E1b | Digital / cash receipts (Sch BP) |
| E2a/E2b | Presumptive income 6%/8% (Sch BP) |
| C20 | Total Chapter VI-A deductions |
| C21 | Net Taxable Income |
| D1 | Basic tax on NTI |
| D2 | Rebate u/s 87A (may include marginal relief) |
| D3 | Tax after rebate |
| D4 | Health & Education Cess @ 4% |
| D5 | Total tax |
| D11 | Fee u/s 234F |
| D12 | Total tax + fee + interest |
| D13-D17 | Taxes paid (advance, TDS, TCS) |
| D18 | Amount payable |

Also extract employer name/TAN from Schedule TDS1, challan details from Schedule IT.

---

## Step B4 — Handle Special Cases

### Marginal Relief u/s 87A
When NTI is just above the 87A threshold, tax after rebate is capped at the excess income.
Check: if D2 ≠ standard max rebate amount, marginal relief was applied.
Formula: D3 = NTI − threshold; D2 = D1 − D3. Document this explicitly.

### ITR-U (Updated Returns)
- 234F fee always applies (₹1,000 if income ≤ ₹5L, else ₹5,000)
- Section 140B additional tax may apply — check Part D
- Note: "UPDATED RETURN — original return was not filed for this AY"

### Business Income > Minimum
The assessee may declare higher than the 44AD minimum (6%/8%). This is valid.
Note it: "Declared ₹X,XX,XXX (minimum at 6% was ₹Y,YY,YYY)."

### VDA (Virtual Digital Assets — crypto/NFT)
Schedule VDA gains are taxed at 30% flat u/s 115BBH.
TDS u/s 194S is deducted by the exchange. Show separately in Capital Gains section.

---

## Step 5 — Build the Data Dict and Create Excel

Coming from Route A, `/tmp/computation_data.json` is already built — just run the command below
on it. Coming from Route B, assemble a Python dict matching the structure below by hand, then run:

```bash
python scripts/create_computation.py \
  --data-file /tmp/computation_data.json \
  --output "/path/to/AY 2024-25/Computation_of_Income_2024_25.xlsx"
```

Or use as a module:
```python
import json, sys
sys.path.insert(0, '/path/to/skill/scripts')
from create_computation import create_excel
create_excel(data_dict, output_path)
```

### Data Structure

```python
{
    "assessee": {
        "name": "Ramesh Kumar",
        "pan": "ABCDE1234F",
        "ay": "2024-25",
        "fy": "2023-24",
        "status": "Individual – Resident",
        "itr_form": "ITR-4 SUGAM (Updated Return u/s 139(8A))",
        "tax_regime": "New Tax Regime (Default – u/s 115BAC)",
        "date_of_filing": "22-Oct-2025",
        "ack_no": "987654321098765",
        "original_ack": ""      # blank if not revised/updated
    },
    "income": {
        "business": {           # omit key if no business income (ITR-2)
            "name": "Sunrise General Traders",
            "code": "16019",
            "section": "44AD",
            "gross_receipts": 913030,
            "digital_receipts": 913030,
            "cash_receipts": 0,
            "min_presumptive": 54782,
            "declared_income": 351303
        },
        "salary": {
            "employer": "Acme Technologies Pvt. Ltd.",
            "tan": "ABCD12345E",
            "gross_salary": 600000,
            "exempt_allowances": [
                {"section": "Sec 10(14)(i) – Rule 2BB", "amount": 228100}
            ],
            "net_salary": 371900,
            "standard_deduction": 50000,
            "professional_tax": 0,
            "income_from_salary": 321900
        },
        "capital_gains": {      # omit entirely if no capital gains
            "stcg": 0,
            "ltcg": 0,
            "vda": {            # omit if no VDA
                "gain": 177, "consideration": 5327, "cost": 5150,
                "date": "07/01/2026", "tds_tan": "MUMX12345Y", "tds_amount": 53
            }
        },
        "other_sources": {
            "sb_interest": 15438,
            "dividends": 32,
            "others": [],
            "total": 15470
        }
    },
    "gti": 688673,
    "deductions": {"total": 0},   # use {"total": 0} for new regime
    "nti": 688670,
    "tax_computation": {
        "regime": "new",          # "new" or "old"
        "slabs": [
            {"label": "Nil upto ₹3,00,000", "amount": 0},
            {"label": "5% on ₹3,00,001 – ₹6,00,000", "amount": 15000},
            {"label": "10% on ₹6,00,001 – ₹6,88,670", "amount": 8868}
        ],
        "basic_tax": 23868,
        "rebate_87a": 23868,
        "rebate_threshold": 700000,  # optional — drives the "NTI ≤ ₹X" label next to D2; omit to default to ₹7L(new)/₹5L(old)
        "marginal_relief": false,
        "tax_after_rebate": 0,
        "cess": 0,
        "total_tax": 0,
        "fee_234f": 5000,
        "interest_234a": 0, "interest_234b": 0, "interest_234c": 0,
        "total_payable": 5000,
        "advance_tax": 0,
        "self_assessment_tax": 0,
        "tds_salary": 0, "tds_others": 0, "tcs": 0,
        "total_taxes_paid": 0,
        "amount_payable": 5000,
        "refund": 0
    },
    "challans": [
        {"bsr": "6390009", "date": "22/10/2025", "serial": "52",
         "amount": 5000, "section": "140B"}
    ],
    "notes": [],        # auto-generated if empty list
    "preparer": "Your Name | Your Firm"
}
```

---

## Quick Reference Table

| AY | Default Regime | 87A Limit | Max 87A Rebate | Std Deduction |
|----|---------------|-----------|----------------|---------------|
| 2022-23 | Old | ₹5L | ₹12,500 | ₹50,000 |
| 2023-24 | Old | ₹5L | ₹12,500 | ₹50,000 |
| 2024-25 | New | ₹7L | ₹25,000 | ₹50,000 |
| 2025-26 | New | ₹7L | ₹25,000 | ₹75,000 |
| 2026-27 | New | ₹12L | Full | ₹75,000 |

See `references/tax_slabs.md` for complete slab tables and `references/itr_json_fields.md` for the
JSON field map used by `scripts/parse_itr_json.py`.

## Output Naming

Save as: `Computation_of_Income_YYYY_YY.xlsx` inside the respective AY folder.
Example: `Computation_of_Income_2024_25.xlsx` in `AY 2024-25/`.
