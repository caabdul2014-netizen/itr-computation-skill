# ITR Field Reference Guide

## Part A — General Information

| Field | Location | Description |
|-------|----------|-------------|
| A1–A3 | Page 1 | First / Middle / Last Name |
| A4 | Page 1 | PAN |
| A5 | Page 1 | Date of Birth (DD/MM/YYYY) |
| A20(a) | Page 1 | Filing section: 139(1)=Original, 139(5)=Revised, 139(8A)=Updated |
| A21 | Page 1 | Original return ACK (if revised) |
| A23 | Page 1 | Tax regime option — NEW/OLD |

### A23 Tax Regime Logic (ITR-4, AY 2024-25+)

```
"Have you exercised option u/s 115BAC(6) to opt out in AY 2024-25?"
  → Yes/No/Not Applicable (prior year)
"Do you wish to opt out of New Tax Regime for current AY?"
  → Yes = Old regime; No = New regime (DEFAULT)
```

If A23 shows "No" for "opt out?" → **New Tax Regime**.

---

## Part B — Gross Total Income (ITR-4)

| Field | Description |
|-------|-------------|
| B1 | Business/Profession (= E8 from Sch BP) |
| B2(i) | Gross Salary |
| B2(ii) | Less: Exempt allowances u/s 10 |
| B2(iii) | Net Salary (i − ii) |
| B2(iv) | Deductions u/s 16 (iva = Std Deduction, ivc = Prof Tax) |
| B2(v) | Income from Salaries (iii − iv) |
| B3 | House Property income |
| B4 | Other Sources |
| B5 | Gross Total Income (B1+B2+B3+B4) |

### Exempt Allowances u/s 10 (B2ii)

Common allowance exemptions in ITR-4 and ITR-2:

| Section | Description |
|---------|-------------|
| Sec 10(14)(i) Rule 2BB | Special allowances (CEA, uniform, transport, HRA components) |
| Sec 10(14)(ii) | Transport allowance for disabled employees (₹3,200/month = ₹38,400/yr) |
| Sec 10(5) | LTA |
| Sec 10(13A) | HRA exemption (usually not present if ITR-4, since salaried with business) |

---

## Schedule BP — Business/Profession (ITR-4 only)

| Field | Description |
|-------|-------------|
| E1 | Total Gross Receipts/Turnover |
| E1a | Digital/A/c payee/bank receipts |
| E1b | Cash receipts |
| E1c | Other modes |
| E2a | Presumptive income @ 6% of E1a (or declared higher) |
| E2b | Presumptive income @ 8% of (E1b + E1c) |
| E2c | E2a + E2b = total business income |
| E8 | Income chargeable (= E2c for 44AD businesses) |

---

## Schedule Salary (ITR-2) — vs B2 in ITR-4

In **ITR-2**, salary details are in "SCHEDULE SALARY":

| Field | Description |
|-------|-------------|
| 1a | Salary u/s 17(1) with component breakdown (basic, HRA, other) |
| 1b | Value of perquisites u/s 17(2) |
| 1c | Profit in lieu of salary u/s 17(3) |
| 2 | Total gross salary |
| 3 | Less: Exempt allowances u/s 10 |
| 4 | Net salary (2 − 3) |
| 5a | Standard deduction u/s 16(ia) |
| 5c | Professional tax u/s 16(iii) |
| 6 | Income chargeable under salaries (4 − 5) |

---

## Part C — Deductions (Chapter VI-A)

| Field | Section | Common Limit |
|-------|---------|--------------|
| C1 | 80C | ₹1,50,000 |
| C2 | 80CCC | ₹1,50,000 (combined with 80C) |
| C3 | 80CCD(1) | ₹1,50,000 (combined) |
| C4 | 80CCD(1B) | ₹50,000 additional NPS |
| C5 | 80CCD(2) | Employer NPS (no limit under new regime — but not available in new regime generally) |
| C6 | 80D | ₹25,000 (self+family) / ₹50,000 (senior citizens) |
| C9 | 80E | Interest on education loan |
| C13 | 80G | Donations |
| C16 | 80TTA | SB interest ₹10,000 (old regime) |
| C17 | 80TTB | Deposit interest ₹50,000 (senior citizens) |
| C20 | Total deductions | |
| C21 | NTI = B5 − C20 | |

**Under New Tax Regime:** C1–C19 are all NIL. C20 = 0. C21 = B5.

---

## Part D — Tax Computation (ITR-4)

| Field | Description |
|-------|-------------|
| D1 | Basic tax on NTI |
| D2 | Rebate u/s 87A (may include marginal relief) |
| D3 | Tax after rebate (D1 − D2) |
| D4 | Health & Education Cess @ 4% on D3 |
| D5 | Total Tax = D3 + D4 |
| D6 | Relief u/s 89 |
| D7 | Balance tax (D5 − D6) |
| D8 | Interest u/s 234A |
| D9 | Interest u/s 234B |
| D10 | Interest u/s 234C |
| D11 | Fee u/s 234F |
| D12 | Total (D7 + D8 + D9 + D10 + D11) |
| D13 | Advance tax |
| D14 | Self-assessment tax |
| D15 | Total TDS (from Sch TDS1 + TDS2) |
| D16 | TCS |
| D17 | Total taxes paid (D13+D14+D15+D16) |
| D18 | Amount payable (D12 − D17 if positive) |
| D19 | Refund (D17 − D12 if positive) |

### Part B-TTI (ITR-2 equivalent)

| Field | Description |
|-------|-------------|
| 2a | Tax at normal rates on Item 15 |
| 2b | Tax at special rates (VDA, winnings etc.) |
| 2d | Total tax (2a + 2b) |
| 3 | Rebate u/s 87A |
| 4 | Tax after rebate (2d − 3) |
| 5 | Surcharge (if applicable) |
| 6 | Cess @ 4% |
| 7 | Gross tax liability |
| 12 | Net tax liability |
| 13d | Fee u/s 234F |
| 14 | Aggregate liability (12 + 13e) |
| 15b | TDS claimed |
| 16 | Amount payable |
| 17 | Refund |

---

## Schedule IT — Challan Details

| Column | Description |
|--------|-------------|
| BSR Code | Bank BSR code (e.g. 6390009 = ICICI) |
| Date of Deposit | DD/MM/YYYY |
| Challan No. | Serial number |
| Tax Paid | Amount |

---

## Schedule TDS1 — TDS from Salary

| Column | Description |
|--------|-------------|
| TAN | Employer Tax Account Number |
| Name of Employer | Full name |
| Income under Salary | Total salary offered |
| Tax Deducted | TDS from salary |

---

## Schedule VDA — Virtual Digital Assets (AY 2026-27+)

| Column | Description |
|--------|-------------|
| Date of Acquisition | When bought |
| Date of Transfer | When sold |
| Consideration | Sale price |
| Cost | Purchase cost |
| Income (Col 7) | Gain = Consideration − Cost |

Taxed @ 30% u/s 115BBH. TDS u/s 194S deducted by exchange.

---

## Common Parsing Pitfalls

1. **ITR-U wrapping**: The first 1-3 pages are the ITR-U cover. Skip to "FORM ITR4" heading.
2. **A23 vs opt-out**: Carefully read which question is being answered. "Not Applicable" for
   prior year opt-out + "No" for current year = New Regime.
3. **Business income rounding**: C21 may differ from B5 by ₹1-3 due to portal rounding.
4. **D18 = 0 despite gap**: When tax paid ≠ tax due by a few rupees (₹2-4), CPC accepts it.
5. **Multiple TDS entries**: In AY 2023-24, two ₹10 TDS entries = ₹20 total TDS.
6. **Standard deduction history**: ₹50,000 up to FY 2023-24; ₹75,000 from FY 2024-25 (new regime).
