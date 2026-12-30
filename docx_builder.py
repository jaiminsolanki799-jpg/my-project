"""IBBI Circular No. IBBI/RV/103/2026 compliant Word (.docx) generator for CA Dharmendra Dhelariya."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from .engine import apply_valuation_logic, load_valuer_profile, validate_case


BLUE_HEX = "0F62A4"
BLUE_RGB = RGBColor(0x0F, 0x62, 0xA4)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x4A, 0x4A, 0x4A)
ALT_ROW_HEX = "F4F7FA"


def _set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=60, bottom=60, left=100, right=100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def _add_field(run, field_text: str) -> None:
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = field_text
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    lvl = OxmlElement("w:outlineLvl")
    lvl.set(qn("w:val"), str(level - 1))
    pPr.append(lvl)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(14 if level == 1 else 12)
    r.font.color.rgb = BLUE_RGB if level == 1 else DARK_RGB


def _add_body(doc: Document, text: str, bold_prefix: str = "", italic: bool = False, space_after: int = 6) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Calibri"
        rb.font.size = Pt(11)
        rb.font.color.rgb = DARK_RGB
    r = p.add_run(text)
    r.italic = italic
    r.font.name = "Calibri"
    r.font.size = Pt(11)
    r.font.color.rgb = DARK_RGB


def _add_bullet(doc: Document, text: str, bold_prefix: str = "") -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Calibri"
        rb.font.size = Pt(11)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11)


def _add_spacer(doc: Document, pts: int = 6) -> None:
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(pts)


def _add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_last_row: bool = False,
) -> None:
    right_align_cols = right_align_cols or set()
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    _set_row_header(hdr_row)
    _set_row_cant_split(hdr_row)
    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        if col_widths:
            cell.width = Inches(col_widths[c_idx])
        _set_cell_shading(cell, "E8EFF7")
        _set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(str(h_text))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.color.rgb = DARK_RGB

    for r_idx, row_vals in enumerate(rows):
        row = table.rows[r_idx + 1]
        _set_row_cant_split(row)
        is_last = bold_last_row and r_idx == len(rows) - 1
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if col_widths:
                cell.width = Inches(col_widths[c_idx])
            if is_last:
                _set_cell_shading(cell, "E8EFF7")
            elif r_idx % 2 == 1:
                _set_cell_shading(cell, ALT_ROW_HEX)
            _set_cell_margins(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val))
            r.bold = is_last
            r.font.name = "Calibri"
            r.font.size = Pt(10)
            r.font.color.rgb = DARK_RGB
            if str(val).startswith("[PENDING"):
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW

    _add_spacer(doc, 6)


def build_sfa_report(
    case: dict[str, Any],
    output_docx: str | Path,
    valuer_profile: dict[str, Any] | None = None,
) -> Path:
    """Build a complete IBBI Circular 103/2026 compliant SFA Valuation Report (.docx)."""
    valuer = valuer_profile or load_valuer_profile()
    resolved = apply_valuation_logic(case)
    qa = validate_case(resolved)
    if not qa.ok:
        raise ValueError("Case failed QA validation:\n- " + "\n- ".join(qa.errors))

    entity = resolved["entity"]
    eng = resolved["engagement"]
    bs_basis = resolved["balance_sheet_basis"]
    is_llp = entity["entity_type"] == "LLP"
    ent_noun = "LLP" if is_llp else "Company"
    id_label = "LLPIN" if is_llp else "CIN"
    report_date = eng.get("report_date") or "[PENDING REPORT DATE]"
    vrin = eng.get("vrin") or "[PENDING VRIN]"
    udin = eng.get("udin") or "[PENDING UDIN]"

    doc = Document()

    # Page margins
    section = doc.sections[0]
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.85)
    section.left_margin = Inches(0.95)
    section.right_margin = Inches(0.95)
    section.different_first_page_header_footer = True

    # Running Header (blue bar matching CA Dharmendra Dhelariya master reports)
    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pPr = hp._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{BLUE_HEX}"/>'))
    hr = hp.add_run(
        f"  {valuer['header_name']} | Registered Valuer | {valuer['ibbi_reg_no']} | Valuation Opinion | Strictly Private and Confidential  "
    )
    hr.bold = True
    hr.font.name = "Calibri"
    hr.font.size = Pt(9.5)
    hr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Running Footer
    ftr = section.footer
    fp = ftr.paragraphs[0]
    fp.paragraph_format.space_before = Pt(4)
    fr1 = fp.add_run(
        f"Valuation Report of Securities and Financial Assets of {entity['name']}\n"
        f"VRIN: {vrin}    UDIN: {udin}\t\tPage "
    )
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(9.5)
    fr1.font.color.rgb = MUTED_RGB
    _add_field(fp.add_run(), "PAGE")
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(9.5)
    fr2.font.color.rgb = MUTED_RGB
    _add_field(fp.add_run(), "NUMPAGES")

    # ---------------- COVER PAGE ----------------
    _add_spacer(doc, 48)
    for txt, sz, bold in [
        ("Valuation Report on Securities & Financial Assets of", 16, True),
        (f"{entity['name']} (Under CIRP)", 15, False),
        (
            "As per Regulation 35 of Insolvency and Bankruptcy Board of India "
            "(Insolvency Resolution Process for Corporate Persons) Regulations, 2016",
            12,
            False,
        ),
    ]:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_after = Pt(10)
        cr = cp.add_run(txt)
        cr.bold = bold
        cr.font.name = "Calibri"
        cr.font.size = Pt(sz)
        cr.font.color.rgb = DARK_RGB

    _add_spacer(doc, 180)
    iss_lines = [
        ("Issued By:", True),
        (valuer["short_name"], True),
        (f"Registered Valuer: {valuer['ibbi_reg_no']}", False),
        *[(q, False) for q in valuer.get("qualifications", [])],
        (f"E-mail: {valuer['email']}", False),
        (f"(M): {valuer['mobile']}", False),
    ]
    for line, is_b in iss_lines:
        ip = doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        ip.paragraph_format.space_after = Pt(2)
        ir = ip.add_run(line)
        ir.bold = is_b
        ir.font.name = "Calibri"
        ir.font.size = Pt(11)
        ir.font.color.rgb = DARK_RGB

    doc.add_page_break()

    # ---------------- COVERING LETTER ----------------
    dp = doc.add_paragraph()
    dp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    dr = dp.add_run(f"Date: {report_date}")
    dr.font.name = "Calibri"
    dr.font.size = Pt(11)
    if report_date.startswith("[PENDING"):
        dr.font.highlight_color = WD_COLOR_INDEX.YELLOW

    _add_body(
        doc,
        f"To,\n{eng['rp_name']}\n{eng.get('rp_designation', 'Resolution Professional')}\n"
        f"{entity['name']} (Undergoing CIRP)\n{eng.get('rp_address', entity['registered_office'])}",
    )
    _add_body(
        doc,
        f"Fair Value and Liquidation Value of Securities and Financial Assets of {entity['name']} (Under CIRP).",
        bold_prefix="Sub: ",
    )
    _add_body(
        doc,
        f"I {valuer['valuer_name']} (\"My Self\") (hereinafter referred to as \"RV\"), {valuer['designation']}, "
        f"have been appointed by the Resolution Professional, {eng['rp_name']} (\"RP\"), under Regulation 27 of the "
        f"IBBI (Insolvency Resolution Process for Corporate Persons) Regulations, 2016, to determine the fair value "
        f"and liquidation value of the Securities and Financial Assets of the Corporate Debtor.",
    )
    _add_body(
        doc,
        f"With reference to my appointment, I am pleased to submit the estimated fair value and liquidation value "
        f"of Securities & Financial Assets of {entity['name']} (In CIRP) as on the Insolvency Commencement Date, "
        f"i.e. {eng['cirp_date']}. The valuation has been carried out as per Regulation 35 of the said Regulations, "
        f"in accordance with the International Valuation Standards notified vide Circular No. IBBI/RV/93/2026 dated "
        f"April 1, 2026, and in the format prescribed by the Guidelines notified vide Circular No. IBBI/RV/103/2026 "
        f"dated June 15, 2026.",
    )
    _add_body(
        doc,
        "It may be noted that in carrying out my work I have relied on the completeness of the information provided "
        "to me. Other than reviewing such information for consistency, I have not carried out an audit or a due "
        "diligence thereof.",
    )
    _add_body(doc, "The Registered Valuer (RV) declares that:")
    for dec in [
        "1. The RV is competent to undertake the Valuation.",
        "2. The RV is independent and has prepared the report on a fair and unbiased basis.",
        f"3. The RV has valued the {ent_noun} based on internationally accepted Valuation Standards (IVS).",
    ]:
        _add_body(doc, dec, space_after=2)

    _add_body(
        doc,
        f"\nYours Faithfully,\n\n{valuer['valuer_name']}\n{valuer['designation']}\n"
        f"IBBI Reg No: {valuer['ibbi_reg_no']}\nUDIN: {udin}\nVRIN: {vrin}",
    )
    doc.add_page_break()

    # ---------------- EXECUTIVE SUMMARY ----------------
    _add_heading(doc, "EXECUTIVE SUMMARY", level=1)
    id_line = f"({id_label}: {entity['id_number']}"
    if entity.get("gstin"):
        id_line += f"; GSTIN: {entity['gstin']}"
    id_line += ")"
    totals = resolved["totals"]
    exec_rows = [
        [f"Name of {ent_noun}", f"{entity['name'].upper()}\n{id_line}"],
        ["Asset being Valued", f"Securities and Financial Assets of {entity['name']}"],
        ["Intended Users", f"{eng['rp_name']} (\"RP - {entity['name']}\") and/or Committee of Creditors"],
        ["Valuation Currency", "Indian Rupee (INR)"],
        ["Purpose of Valuation", "Assess the Fair Value (FV) and Liquidation Value (LV) under CIRP Process"],
        ["Basis of Value", "Fair Value & Liquidation Value"],
        ["COP", valuer.get("cop_status", "Active")],
        ["Premises for Fair Value", "Existing and Current Use"],
        ["Premises for Liquidation Value", "Orderly Liquidation"],
        ["Insolvency Commencement Date", eng["cirp_date"]],
        ["Valuation Date", eng["cirp_date"]],
        ["Report Date", report_date],
        ["Valuation Approach", "Cost Approach"],
        [
            "Valuation Methodology",
            "Summation Method under the Cost Approach (ICAI Valuation Standard 103 / IVS 105) - "
            "the realisable value of each asset within the class assessed asset-wise and aggregated, "
            "using recoverability-based net realisable value at the component level",
        ],
        ["Fair Value (FV)", f"Rs. {totals['fair_value']:,.2f} Lakhs"],
        ["Liquidation Value (LV)", f"Rs. {totals['liquidation_value']:,.2f} Lakhs"],
        ["VRIN", vrin],
    ]
    _add_styled_table(doc, ["Particulars", "Details"], exec_rows, col_widths=[2.2, 4.4])

    # ---------------- BRIEF OF ENTITY ----------------
    _add_heading(doc, f"Brief of the {ent_noun}", level=1)
    _add_body(
        doc,
        entity.get(
            "brief",
            f"M/s. {entity['name']} (\"{ent_noun}\" or \"Corporate Debtor\") bears {id_label} {entity['id_number']} "
            f"with registered office at {entity['registered_office']}.",
        ),
    )
    _add_body(
        doc,
        f"Pursuant to an application filed under {eng.get('ibc_section', 'Section 7')} of the Insolvency and "
        f"Bankruptcy Code, 2016 in {eng['case_number']}, the Hon'ble National Company Law Tribunal, "
        f"{eng['nclt_bench']}, by its order dated {eng['cirp_date']}, admitted the {ent_noun} into the Corporate "
        f"Insolvency Resolution Process (CIRP) and appointed {eng['rp_name']} as the Interim Resolution Professional / "
        f"Resolution Professional. The Insolvency Commencement Date, being {eng['cirp_date']}, has been adopted as "
        f"the Valuation Date for the purpose of this Report.",
    )

    # ---------------- VALUATION CONCLUSION ----------------
    _add_heading(doc, "Valuation Conclusion", level=1)
    _add_body(
        doc,
        f"An overview of estimated Fair Value and Liquidation Value of Securities and Financial Assets of "
        f"M/s {entity['name']} (In CIRP) is tabulated below (Rs. in Lakhs):",
    )
    conc_rows = []
    for a in resolved["assets"]:
        if a.get("outside_class") or not a.get("include_in_conclusion_total", True):
            continue
        conc_rows.append(
            [
                f"{a.get('bs_head', '')} - {a['name']}" if a.get("bs_head") else a["name"],
                f"{float(a['book_value']):,.2f}",
                a["display_fv"],
                a["display_lv"],
            ]
        )
    conc_rows.append(
        [
            "Total",
            f"{totals['book_value']:,.2f}",
            f"{totals['fair_value']:,.2f}",
            f"{totals['liquidation_value']:,.2f}",
        ]
    )
    _add_styled_table(
        doc,
        ["Particulars", "Book Value*", "Fair Value", "Liquidation Value"],
        conc_rows,
        col_widths=[3.1, 1.15, 1.15, 1.2],
        right_align_cols={1, 2, 3},
        bold_last_row=True,
    )
    _add_body(
        doc,
        f"* Source: {bs_basis['source_description']} as on {bs_basis['as_on_date']}. "
        f"{bs_basis.get('fallback_note', '')}".strip(),
        italic=True,
    )

    # ---------------- ENGAGEMENT & STATUTORY SECTIONS ----------------
    _add_heading(doc, "Term Of Engagement & Appointment Dates", level=1)
    _add_body(
        doc,
        f"I have been appointed by {eng['rp_name']} (\"RP\") vide engagement communication dated "
        f"{eng['appointment_date']} under Regulation 27 read with Regulation 35 of the CIRP Regulations, 2016 "
        f"to estimate the Fair Value and Liquidation Value of Securities or Financial Assets of {entity['name']} "
        f"as on {eng['cirp_date']}.",
    )
    _add_styled_table(
        doc,
        ["Milestone", "Date"],
        [
            ["Appointment Date", eng["appointment_date"]],
            ["Insolvency Commencement / Valuation Date", eng["cirp_date"]],
            ["Balance Sheet Basis Adopted", bs_basis["as_on_date"]],
            ["Report Date", report_date],
        ],
        col_widths=[3.3, 3.3],
    )

    _add_heading(doc, "Identity of Valuer, Conflicts & Confidentiality", level=1)
    for b in [
        f"Name of Valuer: {valuer['valuer_name']} (IBBI Reg No: {valuer['ibbi_reg_no']})",
        f"Asset Class: {valuer['asset_class']} | Certificate of Practice: {valuer.get('cop_status', 'Active')}",
        "Disclosures of Interest and Conflicts: Nil. The RV is independent of the Corporate Debtor and the RP.",
        "Confidentiality: Maintained strictly under Regulation 35(2) and 35(3) of the CIRP Regulations, 2016.",
    ]:
        _add_bullet(doc, b)

    _add_heading(doc, "Scope, Valuation Standards & Methodology", level=1)
    _add_body(
        doc,
        "Fair Value (Regulation 2(1)(hb)) and Liquidation Value (Regulation 2(1)(k)) have been determined under "
        "Regulation 35 of the IBBI (CIRP) Regulations, 2016 (as amended by IBBI (CIRP) (Amendment) Regulations, 2026) "
        "and in accordance with International Valuation Standards (IVS 101, 102, 103, 104, 105, 200 and 500) notified "
        "vide Circular No. IBBI/RV/93/2026 dated April 1, 2026, and the format prescribed under Circular No. "
        "IBBI/RV/103/2026 dated June 15, 2026.",
    )
    _add_body(
        doc,
        "Market Approach and Income Approach were evaluated and not adopted due to absence of quoted securities, "
        "observable transactions, active operations, or reliable future cash flow projections. The Summation Method "
        "under the Cost Approach (ICAI VS 103 / IVS 105) has been adopted, assessing each financial asset on a "
        "recoverability-based net realisable value basis.",
    )

    # Premise adopted asset-wise table
    _add_heading(doc, "Financial Bases & Premise Adopted Asset-Wise", level=2)
    prem_rows = [
        [
            a["name"],
            f"FV - {a.get('premise_fv', 'Existing Use')}; LV - {a.get('premise_lv', 'Orderly Liquidation')}",
            a.get("conclusion_rationale", "")[:220],
        ]
        for a in resolved["assets"]
    ]
    _add_styled_table(
        doc,
        ["Asset Type / Line Item", "Premise Adopted", "Remarks / Justification"],
        prem_rows,
        col_widths=[1.8, 1.7, 3.1],
    )

    # ---------------- SOURCES OF INFORMATION ----------------
    _add_heading(doc, "Sources of Information", level=1)
    for src in resolved.get("sources_of_information", []):
        _add_bullet(doc, src)

    # ---------------- FINANCIAL STATEMENTS ----------------
    if resolved.get("financial_summary"):
        _add_heading(doc, "Financial Statements Summary", level=1)
        fs = resolved["financial_summary"]
        if fs.get("balance_sheet_headers") and fs.get("balance_sheet_rows"):
            _add_styled_table(
                doc,
                fs["balance_sheet_headers"],
                fs["balance_sheet_rows"],
                right_align_cols=set(range(1, len(fs["balance_sheet_headers"]))),
                bold_last_row=True,
            )

    # ---------------- OBSERVATION ON VALUATION (CORE AUDIT TRAIL) ----------------
    _add_heading(doc, "Observation on Valuation", level=1)
    for a in resolved["assets"]:
        _add_heading(doc, f"{a.get('bs_head', 'Asset')}: {a['name']}", level=2)
        _add_body(
            doc,
            f"As per {bs_basis['source_description']} as on {bs_basis['as_on_date']}, the book balance of "
            f"{a['name']} stands at Rs. {float(a['book_value']):,.2f} Lakhs.",
        )
        _add_styled_table(
            doc,
            ["Particular", "Book Value (Lakhs)", "Fair Value (Lakhs)", "Liquidation Value (Lakhs)"],
            [
                [
                    a["name"],
                    f"{float(a['book_value']):,.2f}",
                    a["display_fv"],
                    a["display_lv"],
                ]
            ],
            col_widths=[2.7, 1.3, 1.3, 1.3],
            right_align_cols={1, 2, 3},
            bold_last_row=False,
        )
        if a.get("docs_demanded"):
            _add_body(
                doc,
                "; ".join(a["docs_demanded"]) + ".",
                bold_prefix=f"Documents called for ({a.get('demand_email_date', 'from RP')}): ",
            )
        if a.get("docs_received_status"):
            _add_body(doc, a["docs_received_status"], bold_prefix="Documents received / Verification status: ")
        if a.get("counterparty_mca_note"):
            _add_body(doc, a["counterparty_mca_note"], bold_prefix="MCA / Public Domain Check: ")
        if a.get("conclusion_rationale"):
            _add_body(doc, a["conclusion_rationale"], bold_prefix="Valuation Basis & Conclusion: ")

        if a.get("receivables_7_params"):
            p7_rows = [[k, v] for k, v in a["receivables_7_params"].items()]
            _add_styled_table(
                doc,
                ["Parameter (IBBI Part II Guidelines)", "Consideration"],
                p7_rows,
                col_widths=[2.2, 4.4],
            )

    # ---------------- MANDATORY NIL VALUE REASONS ----------------
    _add_heading(doc, "Reasons in respect of assets assigned NIL value", level=1)
    _add_body(
        doc,
        "In terms of item (xx) of Part I(b) of the Guidelines annexed to IBBI Circular No. IBBI/RV/103/2026, "
        "specific reasons are recorded for each asset assigned NIL value:",
    )
    if resolved["nil_reasons"]:
        for nr in resolved["nil_reasons"]:
            _add_bullet(doc, f"Rs. {nr['book_value']} Lakhs - {nr['reason']}", bold_prefix=f"{nr['asset']}: ")
    else:
        _add_body(doc, "No assets within the Securities and Financial Assets class have been assigned NIL value.")

    _add_heading(doc, "Duties towards the Coordinating Valuer", level=1)
    _add_body(
        doc,
        "In terms of Part I(d) of the Guidelines, the Registered Valuer shall cooperate fully with the Coordinating "
        "Valuer - sharing inputs, data and clarifications in the manner and within the time required, attending the "
        "CoC methodology meeting under the proviso to Regulation 35(1), and furnishing such further information as "
        "required to determine the fair value and liquidation value of the Corporate Debtor as a whole.",
    )

    # ---------------- ASSUMPTIONS, CAVEATS, ESG, DECLARATION ----------------
    _add_heading(doc, "Assumption for Valuation Report", level=1)
    for asm in resolved.get(
        "assumptions",
        [
            f"The valuation relies on {bs_basis['source_description']} as on {bs_basis['as_on_date']} furnished by the RP.",
            f"The moratorium under Section 14 of the IBC, 2016 is assumed to be in operation on and from {eng['cirp_date']}.",
            "No view has been taken on avoidance transactions under Sections 43, 45, 49, or 66 of the Code; no value has been attributed to potential avoidance recoveries.",
        ],
    ):
        _add_bullet(doc, asm)

    _add_heading(doc, "Caveats, Limitations and Disclaimers", level=1)
    _add_body(
        doc,
        "This Report is subject to the caveats, limitations, and disclaimers drawn in conformity with the IBBI "
        "(Use of Caveats, Limitations, and Disclaimers in Valuation Reports) Guidelines, 2020. The engagement does "
        "not constitute an audit, review, or legal/forensic due diligence. The value recommendation is strictly as "
        f"on the Valuation Date ({eng['cirp_date']}) for {entity['name']} and is not intended for any other purpose.",
    )

    _add_heading(doc, "Environmental, Social and Governance (ESG) Considerations", level=1)
    _add_body(
        doc,
        resolved.get(
            "esg_note",
            "In accordance with IVS and Part II of the IBBI Valuation Guidelines, material Environmental, Social, and "
            "Governance (ESG) factors were reviewed. Where operations have ceased under CIRP, governance observations "
            "(such as pending audits, related-party exposures, and documentation gaps) have been factored into the "
            "asset-wise recovery rates adopted.",
        ),
    )

    _add_heading(doc, "Declaration of Report", level=1)
    _add_body(
        doc,
        f"I declare that I hold a valid Certificate of Practice issued by IBBI for the asset class "
        f"'{valuer['asset_class']}', I am independent of {entity['name']} and the RP, I have no pecuniary interest "
        f"in the assets valued, I have complied with the Code of Conduct under the Companies (Registered Valuers and "
        f"Valuation) Rules, 2017, and I have maintained working papers in support of the estimates contained herein.",
    )
    _add_body(
        doc,
        f"\nCertified Valuation Report\n{valuer['city']}\nDate: {report_date}\n\nYours Faithfully,\n\n"
        f"{valuer['valuer_name']}\n{valuer['designation']}\nIBBI Reg No: {valuer['ibbi_reg_no']}\n"
        f"UDIN: {udin}\nVRIN: {vrin}",
    )

    out_path = Path(output_docx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return out_path
