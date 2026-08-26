# ITR JSON Export — Field Map (ITR-4)

The e-filing portal lets a filer/practitioner save the exact JSON that was submitted. It's the
same structured schema the portal itself uses, so every figure below is a plain number the
portal already computed — no text-position guessing like the PDF route requires.

`scripts/parse_itr_json.py` implements this mapping for **ITR-4 (SUGAM)** only. This file exists
so the mapping can be extended to ITR-1/2/3 later, and so you can sanity-check or hand-build a
data dict when the parser's auto-detection isn't enough (e.g. a form type it doesn't cover yet,
or a field that needs verifying against the PDF).

Top-level shape: `{"ITR": {"ITR4": {...}}}`. Everything below is a path under `ITR.ITR4` unless
noted otherwise.

## Identity / filing

| JSON path | Meaning |
|---|---|
| `Form_ITR4.AssessmentYear` | e.g. `"2026"` → AY **2026-27**, FY **2025-26**. Always the *start* year of the AY. |
| `PersonalInfo.AssesseeName.FirstName` / `.SurNameOrOrgName` | Name (comes back ALL CAPS — title-case it) |
| `PersonalInfo.PAN`, `.DOB`, `.Status` (`"I"` = Individual) | |
| `FilingStatus.ReturnFileSec` | Numeric filing-section code. **Only code `11` (= 139(1), original/on-time) is confirmed** against real filings so far — treat any other code as unverified and flag it for manual check rather than asserting a section. Extend `_KNOWN_FILE_SECTIONS` in the script as more codes are confirmed. |
| `CreationInfo.JSONCreationDate` | Best default for "date of filing" if the ACK pdf isn't checked separately. |

## Tax regime — field names change every year the opt-out mechanics changed

The JSON does **not** carry a single `"regime": "old"/"new"` flag — it has to be derived from
which opt-out fields are present and set to `"Y"`:

| AY | Field(s) | Logic |
|---|---|---|
| ≤ 2023-24 | `OptForNewTaxRegime` / `NewTaxRegime` | `"Y"` → new regime (had to actively opt IN); default old |
| 2024-25 | `OptOutNewTaxRegime` (+ `Form10IEADate`, `Form10IEAAckNo`) | `"Y"` → **old** regime (opted OUT); default new |
| 2025-26 | `Yes_ContOptOutNewTaxReg`, `OptOutNewTaxRegime_Form10IEA_AY24_25` (+ `Form10IEADate_AY24_25`, `Form10IEAAckNo_AY24_25`) | `"Y"` on either → **old** (continuing a prior opt-out); default new |
| 2026-27+ | `F10IEACurrAYOldRegime` / `OptForOldTaxRegime` | `"Y"` → **old**; default new |

Always show the Form 10-IEA ack/date in the computation's "Tax Regime" line when opting out — it's
the audit trail for why the assessee isn't on the (now-default) new regime.

## Presumptive business income — Schedule BP

| JSON path | Meaning |
|---|---|
| `ScheduleBP.NatOfBus44AD[]` | List of `{NameOfBusiness, CodeAD, Description}` — usually one entry |
| `ScheduleBP.PersumptiveInc44AD.GrsTotalTrnOver` | Total turnover (E1) |
| `.GrsTotalTrnOverInCash` | Cash portion (E1b) |
| `.GrsTrnOverBank` (or `.GrsTrnOverAnyOthMode`) | Digital/bank portion (E1a) — sometimes absent when the whole turnover is cash; derive as `GrsTotalTrnOver - GrsTotalTrnOverInCash` if so |
| `.PersumptiveInc44AD6Per` / `.PersumptiveInc44AD8Per` | Declared income split by rate category — may have only one key present |
| `.TotPersumptiveInc44AD` | **Total declared business income** — this is `declared_income` |
| Minimum presumptive | Not a JSON field — compute as `0.06 × digital + 0.08 × cash`, and compare against the declared total to decide whether the "declared higher than minimum" note applies |
| `44ADA` variant | `ScheduleBP.PersumptiveInc44ADA` — professionals, minimum is 50% of gross receipts |
| `44AE` variant | `ScheduleBP.PersumptiveInc44AE` — transporters, no percentage-of-turnover minimum (per-vehicle presumptive) |

## Salary (when present — uncommon for ITR-4 filers)

`IncomeDeductions.GrossSalary`, `.NetSalary`, `.DeductionUs16ia` (standard deduction),
`.ProfessionalTaxUs16iii`, `.IncomeFromSal`, `.AllwncExemptUs10.TotalAllwncExemptUs10`. **The
JSON only gives the exemption total, not an itemised Sec 10 breakup** — pull the itemised list
from the PDF if the client needs it shown. Employer name/TAN typically only shows up under a TDS
schedule (`ScheduleTDS1` when present) — verify against Form 16 rather than assuming.

## Other sources

`IncomeDeductions.OthersInc.OthersIncDtlsOthSrc[]` — each item has `OthSrcNatureDesc` (seen so
far: `"SAV"` = savings bank interest) and `OthSrcOthAmount`. `IncomeDeductions.IncomeOthSrc` is
the pre-computed total — use it as the authoritative total even if the itemised list doesn't
obviously sum to it.

## Deductions — Chapter VI-A

`IncomeDeductions.DeductUndChapVIA` holds the **actually-allowed** (capped) amounts per section
— use this one, not `UsrDeductUndChapVIA` (the assessee's raw entered amounts before caps, e.g.
80TTA capped at actual interest or ₹10,000, 80C capped at ₹1.5L). `.TotalChapVIADeductions` is
the total.

## Tax computation — trust the portal's own figures

`TaxComputation.TotalTaxPayable` (basic tax before rebate), `.Rebate87A`, `.TaxPayableOnRebate`
(after rebate), `.EducationCess`, `.IntrstPay.LateFilingFee234F` / `.IntrstPayUs234A/B/C`. These
are what the portal itself calculated at filing time — always prefer them over re-deriving tax
from slabs. The slab breakdown shown in the Excel is for readability only; if it doesn't sum to
`TotalTaxPayable`, the script flags a note but still uses the portal's figure as the actual value.

`TaxPaid.TaxesPaid.TotalTaxesPaid`, `Refund.RefundDue`, `TaxPaid.BalTaxPayable` — used to derive
amount payable / refund (recomputed deterministically from total tax+fee+interest minus taxes
paid, rather than trusted blindly, since these fields have been seen as `0` even when nothing was
actually due).

## Not yet auto-parsed

`ScheduleCG` (capital gains) and `ScheduleVDA` (crypto/NFT) schedules aren't mapped by the script
yet — if present, it prints a warning and leaves `capital_gains` out of the data dict. Build that
block manually from the PDF (see `references/itr_fields.md` for the VDA fields) until the parser
is extended.

ITR-1/2/3 JSON use a different top-level key (`"ITR1"`, `"ITR2"`, `"ITR3"`) and different field
names for salary/house-property/capital-gains schedules (since those forms carry income types
ITR-4 mostly doesn't). Not implemented — extend `build_computation_data()` with a sibling
`_build_itr2()` etc. following the same pattern once a real sample is available to verify field
names against, the same way this file was built from three real ITR-4 exports.
