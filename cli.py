"""Command-line interface for the IBC SFA Valuation Kit."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .docx_builder import build_sfa_report
from .engine import (
    apply_valuation_logic,
    export_review_pack,
    load_json,
    merge_excel_overrides,
    validate_case,
)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="ibc-sfa",
        description="IBC Regulation 35 Securities & Financial Assets (SFA) Valuation Report Builder",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_rev = sub.add_parser("review", help="Step 1: Generate review_matrix.md and editable working_sheet.xlsx")
    p_rev.add_argument("case_json", help="Path to input case JSON")
    p_rev.add_argument("--out-dir", default="output/review", help="Directory for review pack")

    p_val = sub.add_parser("validate", help="Run IBBI 103/2026 & arithmetic QA checks")
    p_val.add_argument("case_json", help="Path to input case JSON")
    p_val.add_argument("--excel", help="Optional approved working_sheet.xlsx with manual overrides")

    p_bld = sub.add_parser("build", help="Step 2: Generate formatted IBBI SFA Valuation Report (.docx)")
    p_bld.add_argument("case_json", help="Path to input case JSON")
    p_bld.add_argument("--excel", help="Optional approved working_sheet.xlsx with manual overrides")
    p_bld.add_argument("--out", required=True, help="Output .docx file path")

    args = parser.parse_args(argv)
    case = load_json(args.case_json)

    if args.command == "review":
        md_path, xlsx_path = export_review_pack(case, args.out_dir)
        print(f"Review Matrix : {md_path}")
        print(f"Working Sheet : {xlsx_path}")
        return 0

    if getattr(args, "excel", None):
        resolved = merge_excel_overrides(case, args.excel)
    else:
        resolved = apply_valuation_logic(case)

    qa = validate_case(resolved)
    for w in qa.warnings:
        print(f"[WARN]  {w}")
    for e in qa.errors:
        print(f"[ERROR] {e}", file=sys.stderr)

    if args.command == "validate":
        if qa.ok:
            t = resolved["totals"]
            print(
                f"QA PASSED | BV: {t['book_value']:,.2f} | FV: {t['fair_value']:,.2f} | "
                f"LV: {t['liquidation_value']:,.2f} (Rs. in Lakhs)"
            )
            return 0
        return 1

    if args.command == "build":
        if not qa.ok:
            print("Aborting build due to QA errors.", file=sys.stderr)
            return 1
        out_path = build_sfa_report(resolved, Path(args.out))
        print(f"Generated IBBI SFA Report: {out_path}")
        return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
