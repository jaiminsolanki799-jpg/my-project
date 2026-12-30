"""Core IBC SFA valuation engine: rules, Excel working sheet, review pack, and compliance validator."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill


ROOT_DIR = Path(__file__).resolve().parents[2]
DEFAULT_VALUER_PATH = ROOT_DIR / "config" / "valuer_profile.json"
DEFAULT_RULES_PATH = ROOT_DIR / "config" / "recovery_rules.json"


def load_json(path: str | Path) -> dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def load_valuer_profile(path: str | Path | None = None) -> dict[str, Any]:
    return load_json(path or DEFAULT_VALUER_PATH)


def load_recovery_rules(path: str | Path | None = None) -> dict[str, dict[str, Any]]:
    data = load_json(path or DEFAULT_RULES_PATH)
    return {r["id"]: r for r in data.get("rules", [])}


def round2(val: float | None) -> float | None:
    if val is None:
        return None
    return round(float(val) + 1e-9, 2)


def apply_valuation_logic(
    case: dict[str, Any],
    rules_map: dict[str, dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Resolve FV and LV for every asset using rule defaults unless overridden manually."""
    rules_map = rules_map or load_recovery_rules()
    result = json.loads(json.dumps(case))

    total_bv = 0.0
    total_fv = 0.0
    total_lv = 0.0
    nil_reasons: list[dict[str, str]] = []

    for asset in result.get("assets", []):
        if asset.get("outside_class"):
            asset["fair_value"] = None
            asset["liquidation_value"] = None
            asset["display_fv"] = "Outside the class"
            asset["display_lv"] = "Outside the class"
            continue

        bv = float(asset.get("book_value", 0.0))
        valuation_base = float(asset.get("valuation_base_value", bv))
        rule_id = asset.get("rule_id")
        rule = rules_map.get(rule_id, {}) if rule_id else {}

        # Priority: explicit manual amount > explicit manual % > rule default %
        if asset.get("manual_fv") is not None:
            fv = round2(float(asset["manual_fv"]))
        elif asset.get("fv_pct") is not None:
            fv = round2(valuation_base * float(asset["fv_pct"]) / 100.0)
        elif rule.get("fv_pct") is not None:
            asset["fv_pct"] = rule["fv_pct"]
            fv = round2(valuation_base * float(rule["fv_pct"]) / 100.0)
        else:
            fv = 0.0

        if asset.get("manual_lv") is not None:
            lv = round2(float(asset["manual_lv"]))
        elif asset.get("lv_pct_of_bv") is not None:
            lv = round2(valuation_base * float(asset["lv_pct_of_bv"]) / 100.0)
        elif asset.get("lv_pct_of_fv") is not None:
            lv = round2((fv or 0.0) * float(asset["lv_pct_of_fv"]) / 100.0)
        elif rule.get("lv_pct_of_fv") is not None:
            asset["lv_pct_of_fv"] = rule["lv_pct_of_fv"]
            lv = round2((fv or 0.0) * float(rule["lv_pct_of_fv"]) / 100.0)
        else:
            lv = 0.0

        asset["fair_value"] = fv
        asset["liquidation_value"] = lv
        asset["display_fv"] = "NIL" if fv == 0 else f"{fv:,.2f}"
        asset["display_lv"] = "NIL" if lv == 0 else f"{lv:,.2f}"

        if not asset.get("premise_fv") and rule.get("premise_fv"):
            asset["premise_fv"] = rule["premise_fv"]
        if not asset.get("premise_lv") and rule.get("premise_lv"):
            asset["premise_lv"] = rule["premise_lv"]
        if not asset.get("conclusion_rationale") and rule.get("rationale"):
            asset["conclusion_rationale"] = rule["rationale"]

        include_in_total = asset.get("include_in_conclusion_total", True)
        if include_in_total:
            total_bv += bv
            total_fv += fv or 0.0
            total_lv += lv or 0.0

        if (fv == 0 or lv == 0) and not asset.get("outside_class"):
            scope_note = ""
            if fv > 0 and lv == 0:
                scope_note = " (Liquidation Value only)"
            reason = asset.get("nil_reason") or asset.get("conclusion_rationale") or ""
            nil_reasons.append(
                {
                    "asset": f"{asset['name']}{scope_note}",
                    "book_value": f"{bv:,.2f}",
                    "reason": reason,
                }
            )

    result["totals"] = {
        "book_value": round2(total_bv),
        "fair_value": round2(total_fv),
        "liquidation_value": round2(total_lv),
    }
    result["nil_reasons"] = nil_reasons
    return result


@dataclass
class ValidationReport:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return len(self.errors) == 0


def validate_case(case: dict[str, Any]) -> ValidationReport:
    """Run IBBI Circular No. IBBI/RV/103/2026 & arithmetic QA checks."""
    report = ValidationReport()
    entity = case.get("entity", {})
    engagement = case.get("engagement", {})

    required_entity = ["name", "entity_type", "id_number", "registered_office"]
    for k in required_entity:
        if not entity.get(k):
            report.errors.append(f"Missing entity.{k}")

    if entity.get("entity_type") not in ("Company", "LLP"):
        report.errors.append("entity.entity_type must be 'Company' or 'LLP'")

    for k in ["rp_name", "cirp_date", "appointment_date", "nclt_bench", "case_number"]:
        if not engagement.get(k):
            report.errors.append(f"Missing engagement.{k}")

    if not engagement.get("report_date"):
        report.warnings.append("engagement.report_date is blank (will highlight in yellow as draft).")
    if not engagement.get("vrin"):
        report.warnings.append("engagement.vrin is blank (will highlight in yellow as draft).")
    if not engagement.get("udin"):
        report.warnings.append("engagement.udin is blank (will highlight in yellow as draft).")

    bs_source = case.get("balance_sheet_basis", {})
    if not bs_source.get("as_on_date") or not bs_source.get("source_description"):
        report.errors.append(
            "Missing balance_sheet_basis.as_on_date or source_description (must record CIRP date or latest available FS)."
        )

    assets = case.get("assets", [])
    if not assets:
        report.errors.append("No assets provided in case.assets.")

    for idx, asset in enumerate(assets, start=1):
        name = asset.get("name", f"Asset #{idx}")
        if asset.get("outside_class"):
            continue

        fv = asset.get("fair_value")
        lv = asset.get("liquidation_value")
        if fv is None or lv is None:
            report.errors.append(f"[{name}] fair_value or liquidation_value not computed.")
            continue

        if lv > fv + 1e-6:
            report.errors.append(f"[{name}] Liquidation Value ({lv}) exceeds Fair Value ({fv}).")

        if not asset.get("docs_demanded"):
            report.warnings.append(f"[{name}] No 'docs_demanded' recorded (core audit-trail rule).")
        if not asset.get("docs_received_status"):
            report.warnings.append(f"[{name}] No 'docs_received_status' recorded.")

        if (fv == 0 or lv == 0) and not (asset.get("nil_reason") or asset.get("conclusion_rationale")):
            report.errors.append(
                f"[{name}] Assigned NIL value without mandatory reason (item (xx) of Part I(b), IBBI Circular 103/2026)."
            )

    # Arithmetic check against totals
    calc_bv = round2(sum(float(a.get("book_value", 0)) for a in assets if not a.get("outside_class") and a.get("include_in_conclusion_total", True)))
    calc_fv = round2(sum(float(a.get("fair_value", 0)) for a in assets if not a.get("outside_class") and a.get("include_in_conclusion_total", True)))
    calc_lv = round2(sum(float(a.get("liquidation_value", 0)) for a in assets if not a.get("outside_class") and a.get("include_in_conclusion_total", True)))
    totals = case.get("totals", {})
    if totals:
        if abs((totals.get("book_value") or 0) - (calc_bv or 0)) > 0.02:
            report.errors.append(f"Book value total mismatch: {totals.get('book_value')} vs {calc_bv}")
        if abs((totals.get("fair_value") or 0) - (calc_fv or 0)) > 0.02:
            report.errors.append(f"Fair value total mismatch: {totals.get('fair_value')} vs {calc_fv}")
        if abs((totals.get("liquidation_value") or 0) - (calc_lv or 0)) > 0.02:
            report.errors.append(f"Liquidation value total mismatch: {totals.get('liquidation_value')} vs {calc_lv}")

    return report


def export_review_pack(case: dict[str, Any], out_dir: str | Path) -> tuple[Path, Path]:
    """Generate Two-Step Review outputs: review_matrix.md and working_sheet.xlsx."""
    out_path = Path(out_dir)
    out_path.mkdir(parents=True, exist_ok=True)
    resolved = apply_valuation_logic(case)

    # 1. Markdown Review Matrix
    md_lines = [
        f"# IBC SFA Valuation Review Matrix - {resolved['entity']['name']}",
        "",
        f"- **Entity Type:** {resolved['entity']['entity_type']} ({resolved['entity']['id_number']})",
        f"- **CIRP / Valuation Date:** {resolved['engagement']['cirp_date']}",
        f"- **Balance Sheet Basis Adopted:** {resolved['balance_sheet_basis']['source_description']} (as on {resolved['balance_sheet_basis']['as_on_date']})",
        f"- **RP:** {resolved['engagement']['rp_name']}",
        "",
        "## Asset-Wise Audit Trail (Balance Adopted -> Docs Demanded vs. Received -> Suggested FV/LV)",
        "",
        "| # | Head | Asset / Counterparty | Book Value (Lakhs) | Docs Demanded | Docs Received / Gap | Rule / Basis | FV % | FV (Lakhs) | LV (Lakhs) |",
        "|---|---|---|---:|---|---|---|---:|---:|---:|",
    ]
    for i, a in enumerate(resolved.get("assets", []), start=1):
        bv = f"{float(a.get('book_value', 0)):,.2f}"
        demanded = "; ".join(a.get("docs_demanded", [])) or "-"
        received = a.get("docs_received_status", "-")
        rule = a.get("rule_id") or "manual"
        fv_pct = "-" if a.get("outside_class") else (f"{a.get('fv_pct', '')}%" if a.get("fv_pct") is not None else "manual")
        md_lines.append(
            f"| {i} | {a.get('bs_head', '')} | {a['name']} | {bv} | {demanded} | {received} | {rule} | {fv_pct} | {a.get('display_fv')} | {a.get('display_lv')} |"
        )

    t = resolved["totals"]
    md_lines.extend(
        [
            f"| | **TOTAL** | | **{t['book_value']:,.2f}** | | | | | **{t['fair_value']:,.2f}** | **{t['liquidation_value']:,.2f}** |",
            "",
            "## Mandatory NIL-Value Reasons (IBBI Circular No. IBBI/RV/103/2026)",
            "",
        ]
    )
    for nr in resolved.get("nil_reasons", []):
        md_lines.append(f"- **{nr['asset']}** (BV Rs. {nr['book_value']} Lakhs): {nr['reason']}")

    md_file = out_path / "review_matrix.md"
    md_file.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    # 2. Editable Excel Working Sheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SFA_Working_Sheet"

    headers = [
        "Asset ID",
        "BS Head",
        "Asset / Counterparty",
        "Book Value (Lakhs)",
        "Valuation Base (Lakhs)",
        "Rule ID",
        "FV %",
        "LV % of FV",
        "Manual FV (Override)",
        "Manual LV (Override)",
        "Computed FV (Lakhs)",
        "Computed LV (Lakhs)",
        "Docs Demanded",
        "Docs Received / Gap",
        "NIL Reason / Remarks",
    ]
    ws.append(headers)
    hdr_fill = PatternFill("solid", fgColor="1B5E9E")
    hdr_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for idx, a in enumerate(resolved.get("assets", []), start=2):
        ws.append(
            [
                a.get("id", f"A{idx-1:02d}"),
                a.get("bs_head", ""),
                a.get("name", ""),
                float(a.get("book_value", 0)),
                float(a.get("valuation_base_value", a.get("book_value", 0))),
                a.get("rule_id", ""),
                a.get("fv_pct"),
                a.get("lv_pct_of_fv"),
                a.get("manual_fv"),
                a.get("manual_lv"),
                f'=IF(I{idx}<>"",I{idx},ROUND(E{idx}*IF(G{idx}="",0,G{idx})/100,2))' if not a.get("outside_class") else "Outside the class",
                f'=IF(J{idx}<>"",J{idx},ROUND(K{idx}*IF(H{idx}="",0,H{idx})/100,2))' if not a.get("outside_class") else "Outside the class",
                "; ".join(a.get("docs_demanded", [])),
                a.get("docs_received_status", ""),
                a.get("nil_reason") or a.get("conclusion_rationale", ""),
            ]
        )

    last_row = len(resolved.get("assets", [])) + 1
    ws.append(
        [
            "",
            "",
            "TOTAL",
            f"=SUM(D2:D{last_row})",
            "",
            "",
            "",
            "",
            "",
            "",
            f"=SUM(K2:K{last_row})",
            f"=SUM(L2:L{last_row})",
            "",
            "",
            "",
        ]
    )
    for cell in ws[last_row + 1]:
        cell.font = Font(bold=True)

    for col in ws.columns:
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = 18
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["M"].width = 34
    ws.column_dimensions["N"].width = 34
    ws.column_dimensions["O"].width = 38

    xlsx_file = out_path / "working_sheet.xlsx"
    wb.save(xlsx_file)
    return md_file, xlsx_file


def merge_excel_overrides(case: dict[str, Any], xlsx_path: str | Path) -> dict[str, Any]:
    """Import approved FV/LV % or manual overrides from working_sheet.xlsx back into case dict."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["SFA_Working_Sheet"]
    updated = json.loads(json.dumps(case))
    by_name = {a["name"]: a for a in updated.get("assets", [])}
    by_id = {a.get("id"): a for a in updated.get("assets", []) if a.get("id")}

    for row in ws.iter_rows(min_row=2, values_only=True):
        asset_id, _head, name, _bv, val_base, rule_id, fv_pct, lv_pct_fv, man_fv, man_lv, _cfv, _clv, _dem, rec, nil_r = row[:15]
        if not name or str(name).strip().upper() == "TOTAL":
            continue
        target = by_id.get(asset_id) or by_name.get(name)
        if not target or target.get("outside_class"):
            continue
        if val_base is not None:
            target["valuation_base_value"] = float(val_base)
        if rule_id:
            target["rule_id"] = str(rule_id).strip()
        if fv_pct is not None and fv_pct != "":
            target["fv_pct"] = float(fv_pct)
        if lv_pct_fv is not None and lv_pct_fv != "":
            target["lv_pct_of_fv"] = float(lv_pct_fv)
        if man_fv is not None and man_fv != "":
            target["manual_fv"] = float(man_fv)
        if man_lv is not None and man_lv != "":
            target["manual_lv"] = float(man_lv)
        if rec:
            target["docs_received_status"] = str(rec).strip()
        if nil_r:
            target["nil_reason"] = str(nil_r).strip()

    return apply_valuation_logic(updated)
