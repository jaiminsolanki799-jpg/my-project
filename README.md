# IBC SFA Valuation Kit (Regulation 35, CIRP Regulations, 2016)

Structured Python + GitHub Pages toolkit for drafting **IBBI Circular No. IBBI/RV/103/2026** and **IVS (IBBI/RV/93/2026)** compliant Securities & Financial Assets (SFA) Valuation Reports for **CA Dharmendra Takhatmal Dhelariya** (`IBBI/RV/06/2019/11555`).

## Core Audit-Trail Rule Enforced

Every asset in the report follows the mandatory three-step evidentiary chain:

1. **Balance Adopted:** Records the exact balance as on the CIRP Date (or the latest available Audited/Provisional Balance Sheet furnished by the RP, with an explicit footnote).
2. **Documents Demanded vs. Received:** Logs every document requested from the RP (with email dates) alongside what was actually received, missing, or confirmed unavailable, plus MCA/portal checks.
3. **Valuation Conclusion & NIL-Value Compliance:** Applies recoverable Fair Value (FV) and Liquidation Value (LV) under the Summation Method (Cost Approach), enforces `LV <= FV`, reconciles totals automatically, and generates the mandatory **Reasons in respect of assets assigned NIL value** section (item (xx) of Part I(b)).

## 3 Supported Valuation Modes

- **Rule-Based Defaults (`config/recovery_rules.json`):** Distilled from firm precedents (`Areli`, `Millennia`, `Ozone`, `Eurocoin`) with instant manual overrides.
- **Two-Step Review (`review` command):** Generates `review_matrix.md` and an editable formula-driven `working_sheet.xlsx` so you can confirm every asset's Docs Demanded vs. Received and FV/LV % before building the Word file.
- **Manual Working Sheet (`--excel` flag):** Reads your final approved `working_sheet.xlsx` numbers and populates the formatted `.docx` report with zero copy-paste errors.

## Quick Start

```bash
pip install -r requirements.txt

# Step 1: Generate Two-Step Review Matrix + Editable Excel Working Sheet
PYTHONPATH=src python3 -m ibc_sfa.cli review examples/sample_company_case.json --out-dir output/review

# Step 2: Validate arithmetic & IBBI 103/2026 NIL-value rules
PYTHONPATH=src python3 -m ibc_sfa.cli validate examples/sample_company_case.json --excel output/review/working_sheet.xlsx

# Step 3: Build formatted IBBI SFA Valuation Report (.docx)
PYTHONPATH=src python3 -m ibc_sfa.cli build examples/sample_company_case.json --excel output/review/working_sheet.xlsx --out output/SFA_Valuation_Report.docx
```

## GitHub Pages Workbench (`docs/index.html`)

Enable GitHub Pages from the `/docs` folder to use the 100% browser-local intake workbench (client data never leaves your browser). It exports `ibc_sfa_case.json` for the CLI or copies a ready-to-paste prompt for your Gemini `ibc-sfa-valuation-drafter` skill.

## Run Tests

```bash
PYTHONPATH=src pytest -v
```
