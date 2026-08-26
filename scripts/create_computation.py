#!/usr/bin/env python3
"""
create_computation.py — Create a formatted Computation of Income & Tax Liability Excel file.

Accepts a structured data dictionary (or JSON file) describing all income, deduction,
and tax fields extracted from a filed ITR form, and produces a professional .xlsx file.

Usage as CLI:
    python create_computation.py --data-file /tmp/data.json --output /path/to/output.xlsx
    python create_computation.py --data '{"assessee": {...}, ...}' --output /path/to/output.xlsx

Usage as module:
    from create_computation import create_excel
    create_excel(data_dict, "/path/to/output.xlsx")
"""

import argparse
import json
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# ── Colour palette ─────────────────────────────────────────────────────────────
DARK_BLUE   = "1F3864"
MED_BLUE    = "2E75B6"
LIGHT_BLUE  = "D6E4F7"
SECTION_BG  = "BDD7EE"
TOTAL_BG    = "DDEBF7"
GREEN_BG    = "E2EFDA"
RED_BG      = "FCE4D6"
WHITE       = "FFFFFF"

_thin  = Side(style='thin',   color='000000')
_thick = Side(style='medium', color='000000')
THIN_BORDER  = Border(top=_thin,  bottom=_thin,  left=_thin,  right=_thin)
THICK_BORDER = Border(top=_thick, bottom=_thick, left=_thick, right=_thick)
BOT_THICK    = Border(top=_thin,  bottom=_thick, left=_thin,  right=_thin)

AMT_FMT = '#,##0;(#,##0);"-"'


# ── Low-level cell helpers ─────────────────────────────────────────────────────
def _cell(ws, r, c, v, bold=False, italic=False, fc="000000", bg=None,
          hz='left', nf=None, ind=0, border=None, sz=10):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name='Arial', bold=bold, italic=italic, color=fc, size=sz)
    if bg:
        cell.fill = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal=hz, vertical='center', indent=ind, wrap_text=True)
    if nf:
        cell.number_format = nf
    cell.border = border or THIN_BORDER
    return cell

def _amt(ws, r, c, v, bold=False, bg=None):
    return _cell(ws, r, c, v, bold=bold, bg=bg, hz='right', nf=AMT_FMT)

def _blank(ws, r):
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = Border()
    ws.row_dimensions[r].height = 6

def _heading(ws, r, txt):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=txt)
    c.font = Font(name='Arial', bold=True, color=WHITE, size=11)
    c.fill = PatternFill('solid', start_color=DARK_BLUE)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = THICK_BORDER
    ws.row_dimensions[r].height = 30

def _subhead(ws, r, txt, bg=MED_BLUE):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=txt)
    c.font = Font(name='Arial', bold=True, color=WHITE, size=10)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    c.border = THIN_BORDER
    ws.row_dimensions[r].height = 18

def _datarow(ws, r, lbl, val, ref=None, ind=1, bold=False, bg=None):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    _cell(ws, r, 1, lbl, bold=bold, ind=ind, bg=bg)
    _cell(ws, r, 3, ref, italic=True, fc="595959", hz='center', bg=bg) if ref \
        else _cell(ws, r, 3, '', bg=bg)
    _amt(ws, r, 4, val, bold=bold, bg=bg)
    ws.row_dimensions[r].height = 16

def _totalrow(ws, r, lbl, val, bg=TOTAL_BG):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value=lbl)
    c.font = Font(name='Arial', bold=True, size=10)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    c.border = BOT_THICK
    a = ws.cell(row=r, column=4, value=val)
    a.font = Font(name='Arial', bold=True, size=10)
    a.fill = PatternFill('solid', start_color=bg)
    a.alignment = Alignment(horizontal='right', vertical='center')
    a.number_format = AMT_FMT
    a.border = BOT_THICK
    ws.row_dimensions[r].height = 18

def _bigrow(ws, r, lbl, val, bg=DARK_BLUE):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    c = ws.cell(row=r, column=1, value=lbl)
    c.font = Font(name='Arial', bold=True, color=WHITE, size=10)
    c.fill = PatternFill('solid', start_color=bg)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    c.border = THICK_BORDER
    a = ws.cell(row=r, column=4, value=val)
    a.font = Font(name='Arial', bold=True, color=WHITE, size=10)
    a.fill = PatternFill('solid', start_color=bg)
    a.alignment = Alignment(horizontal='right', vertical='center')
    a.number_format = AMT_FMT
    a.border = THICK_BORDER
    ws.row_dimensions[r].height = 20

def _note(ws, r, txt):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=txt)
    c.font = Font(name='Arial', size=8, italic=True)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1, wrap_text=True)
    c.border = THIN_BORDER
    ws.row_dimensions[r].height = 14


# ── Auto note generation ───────────────────────────────────────────────────────
def _auto_notes(d: dict) -> list:
    a  = d.get('assessee', {})
    tc = d.get('tax_computation', {})
    inc= d.get('income', {})
    notes = []

    notes.append(
        f"1. All amounts in Indian Rupees (₹). Source: {a.get('itr_form','')} "
        f"(ACK {a.get('ack_no','')}) filed on {a.get('date_of_filing','')}."
    )

    itr_form = a.get('itr_form', '').lower()
    if '139(8a)' in itr_form or 'updated' in itr_form:
        notes.append(
            "2. UPDATED RETURN u/s 139(8A) – original return was NOT filed for this AY. "
            "Late filing fee u/s 234F applies."
        )
    elif '139(5)' in itr_form or 'revised' in itr_form:
        orig = a.get('original_ack', '')
        notes.append(
            f"2. REVISED RETURN u/s 139(5). " +
            (f"Original ACK: {orig}." if orig else "")
        )
    else:
        notes.append("2. Original return filed u/s 139(1) on or before due date.")

    regime = tc.get('regime', 'new').lower()
    if regime == 'new':
        notes.append(
            "3. New Tax Regime (Default u/s 115BAC) – no Chapter VI-A deductions (80C, 80D etc.) allowed."
        )
    else:
        notes.append(
            "3. Old Tax Regime – Chapter VI-A deductions applicable."
        )

    if tc.get('marginal_relief'):
        nti = d.get('nti', 0)
        notes.append(
            f"4. Marginal Relief u/s 87A applied: NTI ₹{nti:,} marginally exceeds threshold. "
            "Tax after rebate is capped at excess income above threshold."
        )

    biz = inc.get('business', {})
    if biz:
        min_p = biz.get('min_presumptive', 0)
        decl  = biz.get('declared_income', 0)
        pct   = biz.get('section', '44AD')
        if decl > min_p and min_p > 0:
            notes.append(
                f"5. Business ({biz.get('name','')}): Declared income ₹{decl:,} exceeds "
                f"minimum presumptive (₹{min_p:,}). Declaration is valid u/s {pct}."
            )

    vda = inc.get('capital_gains', {}).get('vda', {})
    if vda and vda.get('gain', 0) > 0:
        notes.append(
            f"6. VDA (Virtual Digital Asset) gain ₹{vda['gain']:,} taxed @ 30% u/s 115BBH. "
            f"TDS u/s 194S = ₹{vda.get('tds_amount', 0):,} deducted by exchange."
        )

    notes.append(
        f"7. PAN: {a.get('pan','')} | Status: {a.get('status','')} | AY: {a.get('ay','')} (FY {a.get('fy','')})."
    )

    return notes


# ── Main Excel builder ─────────────────────────────────────────────────────────
def create_excel(data: dict, output_path: str):
    """
    Build the Computation of Income Excel file from the data dictionary.

    Args:
        data:        Structured dict with assessee, income, gti, deductions,
                     nti, tax_computation, challans, notes, preparer fields.
        output_path: Full path for the output .xlsx file.
    """
    a   = data.get('assessee', {})
    inc = data.get('income', {})
    tc  = data.get('tax_computation', {})
    challans = data.get('challans', [])
    custom_notes = data.get('notes', [])
    preparer = data.get('preparer', '')
    gti  = data.get('gti', 0)
    nti  = data.get('nti', 0)
    ded  = data.get('deductions', {})
    ded_total = ded.get('total', 0) if isinstance(ded, dict) else (ded or 0)

    biz  = inc.get('business')
    sal  = inc.get('salary', {})
    cg   = inc.get('capital_gains', {})
    oth  = inc.get('other_sources', {})

    wb = Workbook()
    ws = wb.active
    ws.title = "Computation of Income"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 2
    ws.column_dimensions['B'].width = 40
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 16

    r = 1
    _heading(ws, r, "COMPUTATION OF INCOME & TAX LIABILITY"); r += 1

    # ── Assessee Details ───────────────────────────────────────────────────────
    info_rows = [
        ("Name of Assessee",    a.get('name', '')),
        ("PAN",                 a.get('pan', '')),
        ("Assessment Year",     a.get('ay', '')),
        ("Financial Year",      a.get('fy', '')),
        ("Status",              a.get('status', '')),
        ("ITR Form Filed",      a.get('itr_form', '')),
        ("Tax Regime",          a.get('tax_regime', '')),
        ("Date of Filing",      a.get('date_of_filing', '')),
        ("Acknowledgement No.", a.get('ack_no', '')),
    ]
    if a.get('original_ack'):
        info_rows.append(("Original Return ACK No.", a['original_ack']))

    for lbl, val in info_rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        _cell(ws, r, 1, lbl, bold=True, sz=9, bg=LIGHT_BLUE, ind=1)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        _cell(ws, r, 3, val, sz=9, ind=1)
        ws.row_dimensions[r].height = 15
        r += 1

    _blank(ws, r); r += 1

    # Column headers
    for ci, h in enumerate(["", "Particulars", "Ref / Source", "Amount (₹)"], 1):
        c = ws.cell(row=r, column=ci, value=h)
        c.font = Font(name='Arial', bold=True, color=WHITE, size=10)
        c.fill = PatternFill('solid', start_color=MED_BLUE)
        c.alignment = Alignment(
            horizontal='left' if ci == 2 else 'center',
            vertical='center', indent=1 if ci == 2 else 0
        )
        c.border = THIN_BORDER
    ws.row_dimensions[r].height = 18; r += 1

    # ── A. Business Income (only if business exists) ───────────────────────────
    if biz:
        section_char = 'A'
        _subhead(ws, r, f"{section_char}.  INCOME FROM BUSINESS / PROFESSION  (Schedule BP – u/s {biz.get('section','44AD')})"); r += 1
        _datarow(ws, r, f"Name of Business: {biz.get('name','')}", None, ind=1); r += 1
        _datarow(ws, r, f"Business Code: {biz.get('code','')}", None, ind=2); r += 1
        _datarow(ws, r, "Gross Turnover / Receipts (E1)", biz.get('gross_receipts', 0), ref="Sch BP E1"); r += 1
        _datarow(ws, r, "   – Through A/c Payee / Digital modes (E1a)", biz.get('digital_receipts', 0), ref="E1a"); r += 1
        _datarow(ws, r, "   – Cash Receipts (E1b)", biz.get('cash_receipts', 0), ref="E1b"); r += 1
        min_p = biz.get('min_presumptive', 0)
        decl  = biz.get('declared_income', 0)
        digital_r = biz.get('digital_receipts', 0)
        cash_r    = biz.get('cash_receipts', 0)
        if digital_r and cash_r:
            min_lbl, min_ref = "Minimum Presumptive (6% of Digital + 8% of Cash Receipts)", "44AD minimum"
        elif cash_r and not digital_r:
            min_lbl, min_ref = "Minimum Presumptive @ 8% of Cash Receipts (E1b)", "8% minimum"
        else:
            min_lbl, min_ref = "Minimum Presumptive @ 6% of Digital Receipts (E1a)", "6% minimum"
        if min_p and decl > min_p:
            _datarow(ws, r, min_lbl, min_p, ref=min_ref); r += 1
            _datarow(ws, r, "Income Declared u/s 44AD (E2) – Higher than minimum", decl, ref="E2 Declared"); r += 1
        else:
            _datarow(ws, r, "Presumptive Income u/s 44AD (E2)", decl, ref="E2"); r += 1
        _totalrow(ws, r, f"Income from Business/Profession  [B1 / E8]", decl); r += 1
        _blank(ws, r); r += 1
        next_char = chr(ord(section_char) + 1)
    else:
        next_char = 'A'

    # ── Salary ─────────────────────────────────────────────────────────────────
    if sal:
        _subhead(ws, r, f"{next_char}.  INCOME FROM SALARIES  [Schedule Salary / B2]"); r += 1
        employer_line = sal.get('employer', '')
        if sal.get('tan'):
            employer_line += f"  (TAN: {sal['tan']})"
        _datarow(ws, r, f"Employer: {employer_line}", None, ind=1); r += 1
        _datarow(ws, r, "Gross Salary u/s 17(1)", sal.get('gross_salary', 0), ref="Form 16"); r += 1

        exemptions = sal.get('exempt_allowances', [])
        if exemptions:
            total_exempt = sum(e.get('amount', 0) for e in exemptions)
            _datarow(ws, r, "Less: Exempt Allowances u/s 10", None, bold=True); r += 1
            for ex in exemptions:
                _datarow(ws, r, f"   – {ex.get('section','')}", -ex.get('amount', 0),
                         ref=ex.get('section','').split('–')[0].strip(), ind=2); r += 1
            _datarow(ws, r, "Net Salary after Exemptions", sal.get('net_salary', 0), bold=True, ref="After u/s 10"); r += 1
        else:
            _datarow(ws, r, "Net Salary (no exemptions)", sal.get('gross_salary', 0)); r += 1

        std_ded = sal.get('standard_deduction', 0)
        if std_ded:
            _datarow(ws, r, f"Less: Standard Deduction u/s 16(ia)", -std_ded, ref="Sec 16(ia)"); r += 1
        pt = sal.get('professional_tax', 0)
        if pt:
            _datarow(ws, r, "Less: Professional Tax u/s 16(iii)", -pt, ref="Sec 16(iii)"); r += 1
        else:
            _datarow(ws, r, "Less: Professional Tax u/s 16(iii)", 0, ref="Sec 16(iii)"); r += 1

        _totalrow(ws, r, f"Income Chargeable under Salaries ({next_char})  [B2(v)]",
                  sal.get('income_from_salary', 0)); r += 1
        _blank(ws, r); r += 1
        next_char = chr(ord(next_char) + 1)

    # ── Capital Gains ──────────────────────────────────────────────────────────
    cg_total = 0
    if cg:
        stcg = cg.get('stcg', 0)
        ltcg = cg.get('ltcg', 0)
        vda  = cg.get('vda', {})
        vda_gain = vda.get('gain', 0) if vda else 0
        cg_total = stcg + ltcg + vda_gain
        if cg_total > 0:
            _subhead(ws, r, f"{next_char}.  CAPITAL GAINS  [Schedule CG]"); r += 1
            _datarow(ws, r, "Short-Term Capital Gains  [Sch CG A9]", stcg, ref="Nil" if not stcg else None); r += 1
            _datarow(ws, r, "Long-Term Capital Gains  [Sch CG B12]", ltcg, ref="Nil" if not ltcg else None); r += 1
            if vda_gain:
                _datarow(ws, r, "Income from Virtual Digital Assets (VDA)  [Sch VDA]",
                         vda_gain, ref="Sec 115BBH @ 30%"); r += 1
                _datarow(ws, r,
                         f"   – Consideration: ₹{vda.get('consideration',0):,}  |  "
                         f"Cost: ₹{vda.get('cost',0):,}  |  Date: {vda.get('date','')}",
                         None, ind=2); r += 1
            _totalrow(ws, r, f"Income from Capital Gains ({next_char})  [Part B-TI 3e]", cg_total); r += 1
            _blank(ws, r); r += 1
            next_char = chr(ord(next_char) + 1)

    # ── Other Sources ──────────────────────────────────────────────────────────
    if oth and oth.get('total', 0):
        _subhead(ws, r, f"{next_char}.  INCOME FROM OTHER SOURCES  [B4 / Schedule OS]"); r += 1
        if oth.get('sb_interest'):
            _datarow(ws, r, "Interest from Savings Bank Account", oth['sb_interest'], ref="26AS / AIS"); r += 1
        if oth.get('dividends'):
            _datarow(ws, r, "Dividend Income", oth['dividends'], ref="Sec 194"); r += 1
        for item in oth.get('others', []):
            _datarow(ws, r, item.get('name', 'Other'), item.get('amount', 0)); r += 1
        _totalrow(ws, r, f"Income from Other Sources ({next_char})  [B4]", oth.get('total', 0)); r += 1
        _blank(ws, r); r += 1

    # ── GTI ────────────────────────────────────────────────────────────────────
    _bigrow(ws, r, "GROSS TOTAL INCOME  [GTI = B5 / Part B-TI Item 9]", gti); r += 1
    _blank(ws, r); r += 1

    # ── Deductions ─────────────────────────────────────────────────────────────
    _subhead(ws, r, "DEDUCTIONS UNDER CHAPTER VI-A  [Part C / Schedule VI-A]"); r += 1
    regime = tc.get('regime', 'new').lower()
    if regime == 'new' or ded_total == 0:
        lbl = "NIL – New Tax Regime: No Chapter VI-A deductions permissible" if regime == 'new' \
              else "No deductions claimed"
        _datarow(ws, r, lbl, 0, ref="115BAC" if regime == 'new' else None); r += 1
    else:
        if isinstance(ded, dict):
            for k, v in ded.items():
                if k != 'total' and v:
                    _datarow(ws, r, k.upper(), v, ref=f"Sec {k.upper()}"); r += 1
    _totalrow(ws, r, "Total Deductions  [C20]", ded_total, bg=RED_BG if ded_total == 0 else TOTAL_BG); r += 1
    _blank(ws, r); r += 1

    # ── NTI ────────────────────────────────────────────────────────────────────
    _bigrow(ws, r, "NET TAXABLE INCOME (NTI)  [C21 / Part B-TI Item 12]", nti); r += 1
    _blank(ws, r); r += 1

    # ── Tax Computation ────────────────────────────────────────────────────────
    regime_label = "New Tax Regime u/s 115BAC" if regime == 'new' else "Old Tax Regime"
    _subhead(ws, r, f"TAX COMPUTATION  [Part D / Part B-TTI] – {regime_label}", bg=DARK_BLUE); r += 1

    for slab in tc.get('slabs', []):
        _datarow(ws, r, slab.get('label', ''), slab.get('amount', 0)); r += 1

    basic = tc.get('basic_tax', 0)
    rebate = tc.get('rebate_87a', 0)
    after_rebate = tc.get('tax_after_rebate', 0)
    cess = tc.get('cess', 0)
    total_tax = tc.get('total_tax', 0)
    marginal = tc.get('marginal_relief', False)

    _datarow(ws, r, "Basic Tax on Total Income  [D1]", basic, bold=True); r += 1
    default_threshold = "NTI ≤ ₹7,00,000" if regime == 'new' else "NTI ≤ ₹5,00,000"
    rebate_threshold_amt = tc.get('rebate_threshold')
    threshold_lbl = f"NTI ≤ ₹{rebate_threshold_amt:,.0f}" if rebate_threshold_amt else default_threshold
    rebate_ref = "Marginal Relief" if marginal else threshold_lbl
    _datarow(ws, r, "Less: Rebate u/s 87A  [D2]", -rebate, ref=rebate_ref); r += 1
    if marginal:
        _datarow(ws, r, "  [Marginal Relief: Tax after rebate capped at excess income above threshold]",
                 None, ind=2); r += 1
    _datarow(ws, r, "Tax after Rebate  [D3]", after_rebate, bold=True); r += 1
    _datarow(ws, r, "Add: Health & Education Cess @ 4%  [D4]", cess, ref="4% on D3"); r += 1
    _totalrow(ws, r, "Total Tax Liability  [D5]", total_tax, bg=SECTION_BG); r += 1

    # VDA special rate (if present)
    vda_tax = (cg.get('vda', {}) or {}).get('gain', 0) * 0.3 if cg else 0
    if vda_tax:
        _blank(ws, r); r += 1
        _datarow(ws, r, "Add: VDA Tax @ 30% u/s 115BBH  [D2b]", int(round(vda_tax)), ref="30% × VDA gain"); r += 1
        _datarow(ws, r, "Add: Cess on VDA Tax @ 4%", int(round(vda_tax * 0.04)), ref="4% on VDA tax"); r += 1

    _blank(ws, r); r += 1

    fee234f = tc.get('fee_234f', 0)
    int_234a = tc.get('interest_234a', 0)
    int_234b = tc.get('interest_234b', 0)
    int_234c = tc.get('interest_234c', 0)
    total_payable = tc.get('total_payable', 0)

    _datarow(ws, r, "Add: Late Filing Fee u/s 234F  [D11]", fee234f, ref="Sec 234F"); r += 1
    if int_234a: _datarow(ws, r, "Add: Interest u/s 234A  [D8]", int_234a, ref="Sec 234A"); r += 1
    if int_234b: _datarow(ws, r, "Add: Interest u/s 234B  [D9]", int_234b, ref="Sec 234B"); r += 1
    if int_234c: _datarow(ws, r, "Add: Interest u/s 234C  [D10]", int_234c, ref="Sec 234C"); r += 1
    _totalrow(ws, r, "Total Tax, Fee & Interest  [D12]", total_payable, bg=TOTAL_BG); r += 1
    _blank(ws, r); r += 1

    # ── Tax Paid ───────────────────────────────────────────────────────────────
    _subhead(ws, r, "TAX PAID / DEDUCTED AT SOURCE  [D13–D17]"); r += 1
    adv = tc.get('advance_tax', 0)
    sat = tc.get('self_assessment_tax', 0)
    tds_sal = tc.get('tds_salary', 0)
    tds_oth = tc.get('tds_others', 0)
    tcs = tc.get('tcs', 0)
    total_paid = tc.get('total_taxes_paid', 0)

    _datarow(ws, r, "Advance Tax Paid  [D13]", adv, ref="Nil" if not adv else None); r += 1

    if sat:
        challan_desc = ""
        if challans:
            ch = challans[0]
            challan_desc = f"BSR: {ch.get('bsr','')} | {ch.get('date','')} | Sl: {ch.get('serial','')}"
        _datarow(ws, r, f"Self-Assessment Tax  [D14]  – {challan_desc}", sat, ref="u/s 140A"); r += 1
    else:
        _datarow(ws, r, "Self-Assessment Tax  [D14]", 0, ref="Nil"); r += 1

    _datarow(ws, r, "TDS on Salary  [D15 / Sch TDS1]", tds_sal, ref="Nil" if not tds_sal else "Form 16"); r += 1
    _datarow(ws, r, "TDS on Other Income  [D15 / Sch TDS2]", tds_oth, ref="Nil" if not tds_oth else "TDS Cert"); r += 1
    if tcs:
        _datarow(ws, r, "TCS Collected  [D16]", tcs, ref="Form 27D"); r += 1
    _totalrow(ws, r, "Total Taxes Paid  [D17]", total_paid, bg=GREEN_BG); r += 1
    _blank(ws, r); r += 1

    # ── Challan Details (for ITR-U / 140B) ────────────────────────────────────
    if challans and any(ch.get('section', '') == '140B' for ch in challans):
        _subhead(ws, r, "AMOUNT PAID U/S 140B (Updated Return)"); r += 1
        for ch in challans:
            desc = f"BSR: {ch.get('bsr','')} | Date: {ch.get('date','')} | Sl.No.: {ch.get('serial','')}"
            _datarow(ws, r, desc, ch.get('amount', 0), ref=f"u/s {ch.get('section','140B')}"); r += 1
        _blank(ws, r); r += 1

    # ── Net Payable / Refund ───────────────────────────────────────────────────
    amount_payable = tc.get('amount_payable', 0)
    refund = tc.get('refund', 0)

    _subhead(ws, r, "NET TAX PAYABLE / REFUND"); r += 1
    _datarow(ws, r, "Amount Payable  [D18 = D12 – D17]", amount_payable, ref="Nil" if not amount_payable else None); r += 1
    _datarow(ws, r, "Refund  [D19]", refund, ref="Nil" if not refund else None); r += 1
    net = refund if refund else amount_payable
    net_lbl = "NET REFUND  [D19]" if refund else "NET TAX DUE  [D18]"
    _bigrow(ws, r, net_lbl, refund if refund else amount_payable); r += 1
    _blank(ws, r); r += 1

    # ── Notes ──────────────────────────────────────────────────────────────────
    _subhead(ws, r, "NOTES", bg=DARK_BLUE); r += 1
    notes = custom_notes if custom_notes else _auto_notes(data)
    for n in notes:
        _note(ws, r, n); r += 1

    # Footer
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value=f"Prepared by: {preparer}")
    c.font = Font(name='Arial', size=8, italic=True, color="595959")
    c.alignment = Alignment(horizontal='right', vertical='center')
    ws.row_dimensions[r].height = 14

    ws.freeze_panes = ws['A11']

    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)
    wb.save(output_path)
    print(f"Saved: {output_path}")
    return output_path


# ── CLI entry point ────────────────────────────────────────────────────────────
if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Create Computation of Income Excel')
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument('--data', type=str, help='JSON string of data dict')
    group.add_argument('--data-file', type=str, help='Path to JSON file')
    parser.add_argument('--output', required=True, help='Output .xlsx path')
    args = parser.parse_args()

    if args.data_file:
        with open(args.data_file, 'r', encoding='utf-8') as f:
            data = json.load(f)
    else:
        data = json.loads(args.data)

    create_excel(data, args.output)
