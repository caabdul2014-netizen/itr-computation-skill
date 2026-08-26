#!/usr/bin/env python3
"""
parse_itr_json.py — Parse an Income-Tax-Department ITR JSON export (currently: ITR-4)
into the data dict consumed by create_computation.py.

WHY THIS EXISTS
----------------
The e-filing portal lets you save/download the JSON that was actually submitted for a
filed return (practitioners often keep this alongside the acknowledgement + Form_pdf_*.pdf
in each AY folder). That JSON is the government's own structured schema — every figure
the portal itself computed (business income, GTI, deductions, rebate, cess...) is already
present as a plain number. That makes it a far more reliable source than re-parsing the
wrapped PDF with pdfplumber, where numbers must be located by nearby label text and are
prone to OCR/layout misses.

Preference order when both exist for an AY: JSON first, PDF only to fill gaps the JSON
doesn't cover (e.g. an itemised salary breakup the JSON only summarises).

SCOPE
-----
Fully tested against real ITR-4 (SUGAM) JSON exports — presumptive business income
(44AD/44ADA/44AE) + other sources + Chapter VI-A deductions + the portal's own tax
figures. Salary and Capital Gains blocks are extracted best-effort (ITR-4's JSON is
usually terse there since most ITR-4 filers have no salary/CG); a console warning is
printed when those blocks are populated so the preparer double-checks them against the
PDF/Form 16 before sending the computation to the client.

ITR-1/2/3 JSON follow a similar but different schema (top-level "ITR1"/"ITR2"/"ITR3" key
instead of "ITR4", different field names for HP/salary/CG schedules). Not implemented yet
— extend `_build_itr4()` style function for those forms following the same pattern; see
references/itr_json_fields.md for the field map this script relies on.

Usage as CLI:
    python parse_itr_json.py --json /path/to/return.json --ack 123456789012345 \\
        --preparer "Your Name | Your Firm" --output /tmp/computation_data.json

Usage as module:
    from parse_itr_json import build_computation_data
    data = build_computation_data(itr_json_dict, ack_no="123456789012345",
                                   preparer="Your Name | Your Firm")
"""

import argparse
import json
import sys
from datetime import datetime


def _fmt_date(iso: str) -> str:
    """'2026-07-30' -> '30-Jul-2026'. Returns the input unchanged if it doesn't parse."""
    if not iso:
        return iso
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%b-%Y")
    except ValueError:
        return iso


# ── Known ITRFileSec codes (only codes actually confirmed against real filings) ────
# Extend this as new codes are seen in the wild — do NOT guess an unconfirmed code as
# fact; fall back to a "please verify" label instead (see _filing_section_label).
_KNOWN_FILE_SECTIONS = {
    11: "139(1)",   # Original return, on/before due date (incl. any CBDT-extended date)
}


def _filing_section_label(code):
    if code in _KNOWN_FILE_SECTIONS:
        return _KNOWN_FILE_SECTIONS[code]
    return f"[filing section code {code} — verify against ITR schema before use]"


# ── Tax slab tables (mirrors references/tax_slabs.md) ──────────────────────────────
_OLD_REGIME_SLABS = [(0, 250000, 0.0), (250000, 500000, 0.05), (500000, 1000000, 0.20), (1000000, None, 0.30)]
_OLD_87A = {"threshold": 500000, "max_rebate": 12500}

_NEW_REGIME_SLABS_BY_AY = {
    2023: [(0, 250000, 0.0), (250000, 500000, 0.05), (500000, 750000, 0.10), (750000, 1000000, 0.15),
           (1000000, 1250000, 0.20), (1250000, 1500000, 0.25), (1500000, None, 0.30)],
    2024: [(0, 300000, 0.0), (300000, 600000, 0.05), (600000, 900000, 0.10), (900000, 1200000, 0.15),
           (1200000, 1500000, 0.20), (1500000, None, 0.30)],
    2025: [(0, 300000, 0.0), (300000, 700000, 0.05), (700000, 1000000, 0.10), (1000000, 1200000, 0.15),
           (1200000, 1500000, 0.20), (1500000, None, 0.30)],
    2026: [(0, 400000, 0.0), (400000, 800000, 0.05), (800000, 1200000, 0.10), (1200000, 1600000, 0.15),
           (1600000, 2000000, 0.20), (2000000, 2400000, 0.25), (2400000, None, 0.30)],
}
_NEW_87A_BY_AY = {
    2023: {"threshold": 500000, "max_rebate": 12500},
    2024: {"threshold": 700000, "max_rebate": 25000},
    2025: {"threshold": 700000, "max_rebate": 25000},
    2026: {"threshold": 1200000, "max_rebate": None},  # None = full rebate on normal-rate tax, no fixed cap
}


def _slab_breakup(nti, regime, ay_start):
    """Return (slabs_list, computed_basic_tax) for display purposes only.
    The authoritative basic_tax always comes from the JSON's own TaxComputation block —
    this is purely to render a human-readable bracket breakdown in the Excel."""
    table = _OLD_REGIME_SLABS if regime == "old" else _NEW_REGIME_SLABS_BY_AY.get(ay_start)
    if not table:
        return [], None
    slabs = []
    computed = 0
    for lo, hi, rate in table:
        if nti <= lo:
            continue
        top = min(nti, hi) if hi else nti
        amt_in_slab = max(0, top - lo)
        tax = round(amt_in_slab * rate)
        computed += tax
        if rate == 0:
            label = f"Nil upto ₹{hi:,.0f}" if hi else f"Nil upto ₹{lo:,.0f}"
        else:
            # Show the actual income reached in this bracket (not the fixed bracket
            # ceiling) so a partial top bracket reads correctly, e.g. "10% on
            # ₹8,00,001 – ₹11,32,880" when NTI falls inside that bracket.
            label = f"{int(rate*100)}% on ₹{lo+1:,.0f} – ₹{top:,.0f}"
        slabs.append({"label": label, "amount": tax})
        if hi and nti <= hi:
            break
    return slabs, computed


def _ay_string(ay_start):
    return f"{ay_start}-{str(ay_start+1)[-2:]}"


def _fy_string(ay_start):
    fy_start = ay_start - 1
    return f"{fy_start}-{str(ay_start)[-2:]}"


def detect_regime_itr4(fs: dict, ay_start: int) -> str:
    """Detect old/new regime from ITR-4 FilingStatus fields. Field names differ by AY
    because the portal renamed them each year the opt-out mechanics changed."""
    if ay_start <= 2023:
        # New regime was optional and had to be actively chosen pre-AY2024-25.
        opt_in = fs.get("OptForNewTaxRegime") or fs.get("NewTaxRegime")
        return "new" if opt_in == "Y" else "old"
    if ay_start == 2024:
        return "old" if fs.get("OptOutNewTaxRegime") == "Y" else "new"
    if ay_start == 2025:
        if fs.get("Yes_ContOptOutNewTaxReg") == "Y":
            return "old"
        if fs.get("OptOutNewTaxRegime_Form10IEA_AY24_25") == "Y" and fs.get("Yes_ContOptOutNewTaxReg") != "N":
            return "old"
        if fs.get("OptOutNewTaxRegime") == "Y":
            return "old"
        return "new"
    # AY 2026-27 onward: ITR-4 asks whether you want to opt for the OLD regime.
    if fs.get("F10IEACurrAYOldRegime") == "Y" or fs.get("OptForOldTaxRegime") == "Y":
        return "old"
    return "new"


def _presumptive_business(schedule_bp: dict):
    """Extract a single 44AD business block. Handles the digital/cash split and multiple
    NatOfBus44AD entries (name joined, figures summed at PersumptiveInc44AD level, which
    the portal already aggregates across businesses)."""
    nat = schedule_bp.get("NatOfBus44AD", [])
    if not nat:
        return None
    names = ", ".join(n.get("NameOfBusiness", "") for n in nat)
    codes = ", ".join(n.get("CodeAD", "") for n in nat)

    p44ad = schedule_bp.get("PersumptiveInc44AD", {})
    gross = p44ad.get("GrsTotalTrnOver", 0)
    cash = p44ad.get("GrsTotalTrnOverInCash", 0)
    bank = p44ad.get("GrsTrnOverBank", 0) or p44ad.get("GrsTrnOverAnyOthMode", 0)
    digital = bank if bank else max(0, gross - cash)
    declared = p44ad.get("TotPersumptiveInc44AD", 0)
    min_presumptive = round(digital * 0.06 + cash * 0.08)

    return {
        "name": names, "code": codes, "section": "44AD",
        "gross_receipts": gross, "digital_receipts": digital, "cash_receipts": cash,
        "min_presumptive": min_presumptive, "declared_income": declared,
    }


def _other_sources(inc: dict):
    total = inc.get("IncomeOthSrc", 0)
    items = inc.get("OthersInc", {}).get("OthersIncDtlsOthSrc", [])
    sb_interest = 0
    dividends = 0
    others = []
    for item in items:
        nature = (item.get("OthSrcNatureDesc") or "").upper()
        amt = item.get("OthSrcOthAmount", 0)
        if nature == "SAV":
            sb_interest += amt
        elif "DIV" in nature:
            dividends += amt
        elif amt:
            others.append({"name": nature or "Other", "amount": amt})
    # Fallback: if nothing itemised but a total exists, book it as SB interest (the most
    # common ITR-4 "other sources" line for small presumptive-income filers).
    if not items and total:
        sb_interest = total
    return {"sb_interest": sb_interest, "dividends": dividends, "others": others, "total": total}


def _deductions(inc: dict):
    ded = inc.get("DeductUndChapVIA", {})
    key_map = {
        "Section80C": "80c", "Section80CCC": "80ccc", "Section80CCDEmployeeOrSE": "80ccd1",
        "Section80CCD1B": "80ccd1b", "Section80CCDEmployer": "80ccd2", "Section80D": "80d",
        "Section80DD": "80dd", "Section80DDB": "80ddb", "Section80E": "80e", "Section80EE": "80ee",
        "Section80EEA": "80eea", "Section80EEB": "80eeb", "Section80G": "80g", "Section80GG": "80gg",
        "Section80GGC": "80ggc", "Section80TTA": "80tta", "Section80TTB": "80ttb", "Section80U": "80u",
    }
    out = {}
    for k, short in key_map.items():
        v = ded.get(k, 0)
        if v:
            out[short] = v
    out["total"] = ded.get("TotalChapVIADeductions", sum(out.values()))
    return out


def _tax_computation(itr4: dict, nti: int, regime: str, ay_start: int, income: dict):
    tc = itr4.get("TaxComputation", {})
    tax_paid = itr4.get("TaxPaid", {}).get("TaxesPaid", {})

    basic_tax = tc.get("TotalTaxPayable", 0)
    rebate = tc.get("Rebate87A", 0)
    after_rebate = tc.get("TaxPayableOnRebate", max(0, basic_tax - rebate))
    cess = tc.get("EducationCess", 0)
    if after_rebate and not cess:
        cess = round(after_rebate * 0.04)  # portal sometimes leaves this 0 when NIL overall
    total_tax = after_rebate + cess

    fee_234f = tc.get("IntrstPay", {}).get("LateFilingFee234F", 0)
    int_a = tc.get("IntrstPay", {}).get("IntrstPayUs234A", 0)
    int_b = tc.get("IntrstPay", {}).get("IntrstPayUs234B", 0)
    int_c = tc.get("IntrstPay", {}).get("IntrstPayUs234C", 0)
    total_payable = total_tax + fee_234f + int_a + int_b + int_c

    total_paid = tax_paid.get("TotalTaxesPaid", 0)
    amount_payable = max(0, total_payable - total_paid)
    refund = max(0, total_paid - total_payable)

    threshold_tbl = _OLD_87A if regime == "old" else _NEW_87A_BY_AY.get(ay_start, {})
    threshold = threshold_tbl.get("threshold", 500000)
    marginal_relief = bool(rebate and nti > threshold and after_rebate > 0)

    slabs, computed_basic = _slab_breakup(nti, regime, ay_start)
    slab_note = None
    if computed_basic is not None and computed_basic != basic_tax:
        slab_note = (f"Slab bracket total (₹{computed_basic:,}) computed for display differs from the "
                     f"portal's own basic tax (₹{basic_tax:,}) — using the portal figure; verify manually.")

    return {
        "regime": regime, "slabs": slabs, "basic_tax": basic_tax, "rebate_87a": rebate,
        "marginal_relief": marginal_relief, "tax_after_rebate": after_rebate, "cess": cess,
        "total_tax": total_tax, "fee_234f": fee_234f, "interest_234a": int_a,
        "interest_234b": int_b, "interest_234c": int_c, "total_payable": total_payable,
        "advance_tax": tax_paid.get("AdvanceTax", 0), "self_assessment_tax": tax_paid.get("SelfAssessmentTax", 0),
        "tds_salary": itr4.get("TDSonSalaries", {}).get("TotalTDSonSalaries", 0),
        "tds_others": itr4.get("TDSonOthThanSals", {}).get("TotalTDSonOthThanSals", 0),
        "tcs": itr4.get("ScheduleTCS", {}).get("TotalSchTCS", 0),
        "total_taxes_paid": total_paid, "amount_payable": amount_payable, "refund": refund,
        "rebate_threshold": threshold,
    }, slab_note


def build_computation_data(raw: dict, ack_no: str = "", filed_date: str = "",
                            preparer: str = "", original_ack: str = "") -> dict:
    """Build the data dict expected by create_computation.py's create_excel(), from a
    raw ITR-4 JSON export (top-level {"ITR": {"ITR4": {...}}})."""
    if "ITR4" not in raw.get("ITR", {}):
        raise NotImplementedError(
            "Only ITR-4 JSON is currently supported by this parser. Found top-level key(s): "
            f"{list(raw.get('ITR', {}).keys())}. Build the data dict manually per SKILL.md, "
            "or extend build_computation_data() for this form — see references/itr_json_fields.md."
        )
    itr4 = raw["ITR"]["ITR4"]
    pi = itr4.get("PersonalInfo", {})
    fs = itr4.get("FilingStatus", {})
    inc = itr4.get("IncomeDeductions", {})

    ay_start = int(itr4.get("Form_ITR4", {}).get("AssessmentYear"))
    regime = detect_regime_itr4(fs, ay_start)

    name = f"{pi.get('AssesseeName', {}).get('FirstName','')} {pi.get('AssesseeName', {}).get('SurNameOrOrgName','')}".strip().title()

    biz = _presumptive_business(itr4.get("ScheduleBP", {}))
    oth = _other_sources(inc)

    warnings = []
    salary = None
    if inc.get("GrossSalary", 0):
        warnings.append("Salary figures present in JSON — verify employer name/TAN and exemption "
                         "breakup against Form 16 / the PDF; JSON only gives aggregate figures.")
        salary = {
            "employer": "", "tan": "",
            "gross_salary": inc.get("GrossSalary", 0),
            "exempt_allowances": ([{"section": "Sec 10 (aggregate, see PDF for breakup)",
                                     "amount": inc.get("AllwncExemptUs10", {}).get("TotalAllwncExemptUs10", 0)}]
                                   if inc.get("AllwncExemptUs10", {}).get("TotalAllwncExemptUs10", 0) else []),
            "net_salary": inc.get("NetSalary", 0),
            "standard_deduction": inc.get("DeductionUs16ia", 0),
            "professional_tax": inc.get("ProfessionalTaxUs16iii", 0),
            "income_from_salary": inc.get("IncomeFromSal", 0),
        }

    capital_gains = None
    if "ScheduleCG" in itr4 or "ScheduleVDA" in itr4:
        warnings.append("Capital Gains / VDA schedule present in JSON but not auto-parsed by this "
                         "script yet — build the capital_gains block manually from the PDF/Schedule CG.")

    gti = inc.get("GrossTotIncome", 0)
    nti = inc.get("TotalIncome", 0)
    deductions = _deductions(inc)
    tax_computation, slab_note = _tax_computation(itr4, nti, regime, ay_start, inc)

    filing_sec_code = fs.get("ReturnFileSec")
    filing_sec_label = _filing_section_label(filing_sec_code) if filing_sec_code is not None else ""
    itr_form = f"ITR-4 SUGAM (Original Return u/s {filing_sec_label})" if filing_sec_label == "139(1)" \
        else f"ITR-4 SUGAM (Return filed u/s {filing_sec_label})"

    regime_note = "New Tax Regime (Default u/s 115BAC)"
    if regime == "old":
        if ay_start == 2024:
            f10iea_date = _fmt_date(fs.get("Form10IEADate", ""))
            f10iea_ack = fs.get("Form10IEAAckNo", "")
            regime_note = f"Old Tax Regime (Opted out via Form 10-IEA{', Ack ' + str(f10iea_ack) if f10iea_ack else ''}{' dt. ' + f10iea_date if f10iea_date else ''})"
        elif ay_start == 2025:
            f10iea_ack = fs.get("Form10IEAAckNo_AY24_25", "")
            f10iea_date = _fmt_date(fs.get("Form10IEADate_AY24_25", ""))
            regime_note = f"Old Tax Regime (Continued opt-out via Form 10-IEA{', Ack ' + str(f10iea_ack) if f10iea_ack else ''}{' filed ' + f10iea_date if f10iea_date else ''} for AY 2024-25)"
        else:
            regime_note = "Old Tax Regime (Opted for old regime per Form 10-IEA)"

    data = {
        "assessee": {
            "name": name, "pan": pi.get("PAN", ""), "ay": _ay_string(ay_start), "fy": _fy_string(ay_start),
            "status": "Individual – Resident" if pi.get("Status") == "I" else pi.get("Status", ""),
            "itr_form": itr_form, "tax_regime": regime_note,
            "date_of_filing": _fmt_date(filed_date) if filed_date else _fmt_date(itr4.get("CreationInfo", {}).get("JSONCreationDate", "")),
            "ack_no": ack_no, "original_ack": original_ack,
        },
        "income": {k: v for k, v in {"business": biz, "salary": salary, "capital_gains": capital_gains,
                                      "other_sources": oth}.items() if v},
        "gti": gti, "deductions": deductions, "nti": nti,
        "tax_computation": tax_computation,
        "challans": [], "notes": [], "preparer": preparer,
    }
    if slab_note:
        warnings.append(slab_note)
    for w in warnings:
        print(f"WARNING: {w}", file=sys.stderr)
    return data


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Parse an ITR-4 JSON export into computation data dict")
    parser.add_argument("--json", required=True, help="Path to the ITR JSON export")
    parser.add_argument("--ack", default="", help="Acknowledgement number (not present in the JSON body itself)")
    parser.add_argument("--filed-date", default="", help="Date of filing, e.g. 30-Jul-2026 (defaults to JSON creation date)")
    parser.add_argument("--original-ack", default="", help="Original ACK number, if this is a revised/updated return")
    parser.add_argument("--preparer", default="", help="Preparer credit line")
    parser.add_argument("--output", required=True, help="Path to write the resulting data dict JSON")
    args = parser.parse_args()

    with open(args.json, "r", encoding="utf-8") as f:
        raw = json.load(f)

    data = build_computation_data(raw, ack_no=args.ack, filed_date=args.filed_date,
                                   preparer=args.preparer, original_ack=args.original_ack)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    print(f"Wrote: {args.output}")
