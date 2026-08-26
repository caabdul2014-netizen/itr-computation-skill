# itr-computation

A [Claude Code / Claude Cowork](https://claude.com/claude-code) skill that turns a filed Indian
Income Tax Return (ITR-4 SUGAM, presumptive income under 44AD/44ADA/44AE) into a client-ready
**Computation of Income & Tax Liability** Excel workbook — pulling the numbers straight from
either the e-filing portal's own JSON export (preferred) or the wrapped PDF the portal issues.

Built by and for tax practitioners who process the same handful of ITR fields for many clients
every filing season, and would rather not re-type them into a spreadsheet by hand.

## What it does

- Reads a filed return — the raw JSON export saved from the e-filing portal, or the
  `Form_pdf_*.pdf` wrapper the portal downloads (a Java-serialized object, not a plain PDF).
- Extracts business income (44AD presumptive, with the 6%/8% digital-vs-cash minimum check),
  other sources, Chapter VI-A deductions, and the portal's own computed tax figures (basic tax,
  87A rebate, marginal relief, cess, 234F fee).
- Detects old vs. new tax regime per assessment year (the opt-out mechanics and field names
  changed across AY 2023-24 through 2026-27 — see `references/itr_json_fields.md`).
- Generates a formatted, print-ready `.xlsx` computation statement.

## Status

Solid and tested for **ITR-4 (SUGAM)** — presumptive business income filers, which is the bulk of
individual/HUF returns without salary or capital gains. Salary and Capital Gains blocks are
extracted best-effort with an explicit warning when a figure needs manual verification. **ITR-1/2/3
are not yet auto-parsed** — see "Contributing" below, this is exactly the kind of gap a wider set
of real filers/practitioners can help close quickly.

## Usage

This is a [Claude Code skill](https://docs.claude.com/en/docs/claude-code/skills) — drop the
`itr-computation/` folder into your skills directory (or install the packaged `.skill` file) and
Claude will invoke it automatically when you ask it to build a computation of income from a
client's filed ITR.

You can also run the scripts directly:

```bash
# Preferred: from the portal's JSON export
python scripts/parse_itr_json.py \
  --json "/path/to/return.json" \
  --ack "123456789012345" \
  --preparer "Your Name | Your Firm" \
  --output /tmp/computation_data.json

python scripts/create_computation.py \
  --data-file /tmp/computation_data.json \
  --output "Computation_of_Income_2026_27.xlsx"
```

```bash
# Fallback: extract the wrapped PDF, then build the data dict by hand per SKILL.md
python scripts/extract_pdf.py "/path/to/Form_pdf_123456.pdf" "/tmp/itr_extracted.pdf"
```

See `SKILL.md` for the full workflow Claude follows, `references/itr_json_fields.md` for the JSON
field map, and `references/tax_slabs.md` / `references/itr_fields.md` for the underlying tax rules
and PDF field references.

## ⚠️ Disclaimer

This tool assembles a computation statement from figures already present in a filed return — it
does not give tax advice and is not a substitute for review by a qualified Chartered Accountant or
tax professional. Always verify the generated output against the source return before relying on
it or sending it to a client. Tax rules and slab rates change; the tables in `references/` are
believed accurate as of the assessment years they list but are not authoritative — always confirm
against the current Income Tax Act / CBDT notifications for the relevant year.

No real client data is included in this repository — all example figures in the documentation are
fictional placeholders.

## Contributing

Pull requests welcome, especially:
- ITR-1 / ITR-2 / ITR-3 JSON field mappings (following the pattern in
  `scripts/parse_itr_json.py` and `references/itr_json_fields.md`) — needs a real (redacted) JSON
  sample to verify field names against.
- Additional confirmed `ReturnFileSec` filing-section codes.
- Salary itemised-exemption parsing once a real sample JSON with `ScheduleS` is available.
- Capital Gains / VDA schedule parsing.

Please redact PAN, Aadhaar, bank account, and other personal details from any sample JSON/PDF you
share in an issue or PR.

## License

MIT — see [LICENSE](LICENSE).
