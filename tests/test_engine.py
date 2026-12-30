"""Offline pytest suite for IBC SFA Valuation Kit."""

from pathlib import Path
from docx import Document

from ibc_sfa.docx_builder import build_sfa_report
from ibc_sfa.engine import (
    apply_valuation_logic,
    export_review_pack,
    load_json,
    merge_excel_overrides,
    validate_case,
)

ROOT = Path(__file__).resolve().parents[1]


def test_company_case_rules_and_docx(tmp_path: Path):
    case = load_json(ROOT / "examples" / "sample_company_case.json")
    resolved = apply_valuation_logic(case)
    qa = validate_case(resolved)
    assert qa.ok, qa.errors

    # Verify totals exclude DTA (include_in_conclusion_total=False)
    assert resolved["totals"]["book_value"] == 146.36
    # Subsidiary 0.10 + Debtors 28.67 + Bank 1.64 + Cash 0.00 = 30.41
    assert resolved["totals"]["fair_value"] == 30.41
    # Subsidiary 0.05 + Debtors 14.34 + Bank 1.64 + Cash 0.00 = 16.03
    assert resolved["totals"]["liquidation_value"] == 16.03

    out_docx = build_sfa_report(resolved, tmp_path / "company_report.docx")
    assert out_docx.exists()
    doc = Document(out_docx)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "CA Dharmendra Takhatmal Dhelariya" in full_text
    assert "IBBI/RV/06/2019/11555" in full_text
    assert "Sample Trading Private Limited" in full_text
    assert "Reasons in respect of assets assigned NIL value" in full_text
    assert "Perpendicular Construction" not in full_text


def test_llp_case_and_excel_roundtrip(tmp_path: Path):
    case = load_json(ROOT / "examples" / "sample_llp_case.json")
    md_path, xlsx_path = export_review_pack(case, tmp_path / "review")
    assert md_path.exists()
    assert xlsx_path.exists()

    merged = merge_excel_overrides(case, xlsx_path)
    qa = validate_case(merged)
    assert qa.ok, qa.errors

    out_docx = build_sfa_report(merged, tmp_path / "llp_report.docx")
    doc = Document(out_docx)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "Brief of the LLP" in full_text
    assert "Outside the class" not in full_text or "Inventories" in full_text
    assert "Sample Buildworth LLP" in full_text


def test_validation_catches_lv_greater_than_fv():
    case = load_json(ROOT / "examples" / "sample_company_case.json")
    case["assets"][0]["manual_fv"] = 0.10
    case["assets"][0]["manual_lv"] = 0.50
    resolved = apply_valuation_logic(case)
    qa = validate_case(resolved)
    assert not qa.ok
    assert any("exceeds Fair Value" in e for e in qa.errors)
