from __future__ import annotations

import io
from pathlib import Path
from typing import Optional

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

from backend.models import GeneratedSet, PaperHeaderMeta


FONT_NAME = "Times New Roman"
FONT_SIZE_PT = 12
RIGHT_TAB_INCHES = 7.27
TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "assets" / "output_template.docx"


def _set_run_font(run, bold: bool = False) -> None:
    run.bold = bold
    run.font.name = FONT_NAME
    run.font.size = Pt(FONT_SIZE_PT)
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)


def _replace_header_para(
    p,
    left_text: str,
    *,
    bold: bool = True,
    right_text: Optional[str] = None,
) -> None:
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    if right_text is not None:
        pf = p.paragraph_format
        pf.tab_stops.clear_all()
        pf.tab_stops.add_tab_stop(Inches(RIGHT_TAB_INCHES), WD_TAB_ALIGNMENT.RIGHT)
        r_l = p.add_run(left_text)
        _set_run_font(r_l, bold=bold)
        r_t = p.add_run("\t")
        _set_run_font(r_t, bold=bold)
        r_r = p.add_run(right_text)
        _set_run_font(r_r, bold=bold)
    else:
        r = p.add_run(left_text)
        _set_run_font(r, bold=bold)


def _apply_header_metadata(doc: Document, meta: PaperHeaderMeta) -> None:
    if not doc.sections:
        return
    hdr = doc.sections[0].header
    paras = hdr.paragraphs
    # Template header layout: HP0=Logo, HP1=NTTF, HP2=Course, HP3=XXXX, HP4=Exam Title, HP5=Subject/Marks, HP6=Code/Time
    if len(paras) >= 7:
        course_val = (meta.course or "DIPLOMA IN MECHATRONICS ENGINEERING").strip()
        _replace_header_para(paras[2], course_val, bold=True)

        sub_val = (meta.subtitle or "").strip()
        if sub_val:
            _replace_header_para(paras[3], sub_val, bold=True)
        else:
            # Remove placeholder 'XXXX' paragraph cleanly if no subtitle specified
            paras[3]._element.getparent().remove(paras[3]._element)
            paras = hdr.paragraphs  # refresh after removal

        # Now indices after optional HP3 removal:
        exam_idx = 3 if not sub_val else 4
        subj_idx = exam_idx + 1
        code_idx = exam_idx + 2

        exam_val = (meta.exam_title or "X SEMESTER EXAMINATION").strip()
        _replace_header_para(paras[exam_idx], exam_val, bold=True)

        subj_str = (meta.subject or "____________________").strip()
        marks_str = (meta.total_marks or "70 Marks").strip()
        _replace_header_para(
            paras[subj_idx],
            f"SUBJECT: {subj_str}",
            bold=True,
            right_text=f"TOTAL MARKS: {marks_str}",
        )

        code_str = (meta.subject_code or "____________").strip()
        time_str = (meta.total_time or "2Hr 30 Min").strip()
        _replace_header_para(
            paras[code_idx],
            f"SUBJECT CODE: {code_str}",
            bold=True,
            right_text=f"TOTAL TIME: {time_str}",
        )


def _configure_document_base(
    use_template: bool = True,
    header_meta: Optional[PaperHeaderMeta] = None,
) -> Document:
    if use_template and TEMPLATE_PATH.exists():
        doc = Document(str(TEMPLATE_PATH))
        for p in list(doc.paragraphs):
            p._element.getparent().remove(p._element)
        _apply_header_metadata(doc, header_meta or PaperHeaderMeta())
    else:
        doc = Document()

    # Configure A4 page size (8.27" x 11.69") and 0.50" margins on all four sides
    for section in doc.sections:
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.top_margin = Inches(0.50)
        section.bottom_margin = Inches(0.50)
        section.left_margin = Inches(0.50)
        section.right_margin = Inches(0.50)

    # Configure Normal style strictly
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(FONT_SIZE_PT)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    rPr = normal.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)

    pf = normal.paragraph_format
    pf.line_spacing = 1.15
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)

    return doc


def _add_paragraph(
    doc: Document,
    text: str = "",
    *,
    bold: bool = False,
    align: Optional[WD_ALIGN_PARAGRAPH] = None,
    right_tab: bool = False,
    page_break_before: bool = False,
):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.15
    pf.space_before = Pt(0)
    pf.space_after = Pt(6)
    if page_break_before:
        pf.page_break_before = True
    if align is not None:
        p.alignment = align
    if right_tab:
        pf.tab_stops.add_tab_stop(Inches(RIGHT_TAB_INCHES), WD_TAB_ALIGNMENT.RIGHT)

    if text:
        run = p.add_run(text)
        _set_run_font(run, bold=bold)
    return p


def _add_section_header(doc: Document, left_title: str, right_marks: str) -> None:
    p = _add_paragraph(doc, right_tab=True)
    r_left = p.add_run(left_title)
    _set_run_font(r_left, bold=True)
    r_tab = p.add_run("\t")
    _set_run_font(r_tab, bold=True)
    r_right = p.add_run(right_marks)
    _set_run_font(r_right, bold=True)


def _set_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
    )
    tblPr.append(borders)


def _add_match_grid_table(
    doc: Document,
    bottom_row_values: Optional[list[str]] = None,
) -> None:
    table = doc.add_table(rows=2, cols=6)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_borders(table)

    col_width = Inches(RIGHT_TAB_INCHES / 6.0)
    row1 = ["A", "3.1", "3.2", "3.3", "3.4", "3.5"]
    row2 = ["B"] + (bottom_row_values if bottom_row_values else ["", "", "", "", ""])

    for r_idx, row_vals in enumerate((row1, row2)):
        row = table.rows[r_idx]
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            cell.width = col_width
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = p.paragraph_format
            pf.line_spacing = 1.15
            pf.space_before = Pt(0)
            pf.space_after = Pt(6)
            run = p.add_run(val)
            _set_run_font(run, bold=False)


def export_question_paper_docx(
    sets: list[GeneratedSet],
    include_set_label: bool = True,
    use_template: bool = True,
    header_meta: Optional[PaperHeaderMeta] = None,
) -> bytes:
    doc = _configure_document_base(use_template=use_template, header_meta=header_meta)

    for set_idx, qset in enumerate(sets):
        need_break = set_idx > 0

        if include_set_label:
            label = qset.set_name.upper().replace("SET ", "SET - ")
            _add_paragraph(
                doc,
                label,
                bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                page_break_before=need_break,
            )
            _add_paragraph(
                doc,
                "PART-A (25 Marks - 20 Min.)",
                bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )
        else:
            _add_paragraph(
                doc,
                "PART-A (25 Marks - 20 Min.)",
                bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                page_break_before=need_break,
            )

        # 1.0 CHOOSE THE CORRECT ANSWER
        _add_section_header(
            doc, "1.0 CHOOSE THE CORRECT ANSWER:", "(15 X 01 =15 Marks)"
        )
        for i, mcq in enumerate(qset.mcqs, start=1):
            p_q = _add_paragraph(doc, right_tab=True)
            r_q = p_q.add_run(f"1.{i} {mcq.question}\t(    )")
            _set_run_font(r_q, bold=False)

            opts = mcq.options if len(mcq.options) == 4 else (mcq.options + ["", "", "", ""])[:4]
            opt_line = (
                f"a) {opts[0]}    b) {opts[1]}    c) {opts[2]}    d) {opts[3]}"
            )
            _add_paragraph(doc, opt_line, bold=False)

        # 2.0 FILL IN THE BLANKS
        _add_section_header(
            doc, "2.0 FILL IN THE BLANKS:", "(05 X 01 = 05 Marks)"
        )
        for i, fib in enumerate(qset.fill_blanks, start=1):
            _add_paragraph(doc, f"2.{i} {fib.question}", bold=False)

        # 3.0 MATCH THE FOLLOWING
        _add_section_header(
            doc, "3.0 MATCH THE FOLLOWING:", "(05 X 01 = 05 Marks)"
        )
        _add_paragraph(doc, "Column A    Column B", bold=True)
        for item in qset.match_items:
            _add_paragraph(
                doc,
                f"{item.number} {item.column_a} - {item.display_letter}. {item.display_column_b}",
                bold=False,
            )

        _add_match_grid_table(doc)

        # PART-B
        _add_paragraph(
            doc,
            "PART-B (45 Marks \u2013 02 Hrs. 10 Min)",
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

        # 1.0 ANSWER ANY TEN OF THE FOLLOWING
        _add_section_header(
            doc, "1.0 ANSWER ANY TEN OF THE FOLLOWING:", "(10 X 02 =20 Marks)"
        )
        for i, q in enumerate(qset.two_marks, start=1):
            _add_paragraph(doc, f"1.{i} {q.question}", bold=False)

        # 2.0 ANSWER ANY FIVE OF THE FOLLOWING
        _add_section_header(
            doc, "2.0 ANSWER ANY FIVE OF THE FOLLOWING:", "(05 X 03 =15 Marks)"
        )
        for i, q in enumerate(qset.three_marks, start=1):
            _add_paragraph(doc, f"2.{i} {q.question}", bold=False)

        # 3.0 ANSWER THE FOLLOWING
        _add_section_header(
            doc, "3.0 ANSWER THE FOLLOWING:", "(02 X 05 =10 Marks)"
        )
        for i, q in enumerate(qset.five_marks, start=1):
            _add_paragraph(doc, f"3.{i} {q.question}", bold=False)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def export_answer_key_docx(
    sets: list[GeneratedSet],
    use_template: bool = True,
    header_meta: Optional[PaperHeaderMeta] = None,
) -> bytes:
    doc = _configure_document_base(use_template=use_template, header_meta=header_meta)

    for set_idx, qset in enumerate(sets):
        need_break = set_idx > 0
        set_title = qset.set_name.upper().replace("SET ", "SET - ")

        _add_paragraph(
            doc,
            f"ANSWER KEY \u2014 {set_title}",
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            page_break_before=need_break,
        )
        _add_paragraph(
            doc,
            "PART-A (25 Marks)",
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

        _add_paragraph(doc, "1.0 CHOOSE THE CORRECT ANSWER:", bold=True)
        for i, mcq in enumerate(qset.mcqs, start=1):
            if mcq.answer_letter and mcq.answer:
                ans_text = f"{mcq.answer_letter}) {mcq.answer}"
            elif mcq.answer:
                ans_text = mcq.answer
            else:
                ans_text = "(Answer not provided in Question Bank)"
            _add_paragraph(doc, f"1.{i} {ans_text}", bold=False)

        _add_paragraph(doc, "2.0 FILL IN THE BLANKS:", bold=True)
        for i, fib in enumerate(qset.fill_blanks, start=1):
            ans_text = fib.answer or "(Answer not provided in Question Bank)"
            _add_paragraph(doc, f"2.{i} {ans_text}", bold=False)

        _add_paragraph(doc, "3.0 MATCH THE FOLLOWING:", bold=True)
        if all(item.correct_letter for item in qset.match_items):
            letters = [item.correct_letter for item in qset.match_items]
            _add_match_grid_table(doc, bottom_row_values=letters)
            for item in qset.match_items:
                _add_paragraph(
                    doc,
                    f"{item.number} {item.column_a} - {item.correct_letter}. {item.correct_column_b}",
                    bold=False,
                )
        else:
            _add_match_grid_table(doc)
            _add_paragraph(
                doc,
                "(Match answer keys were not included in the uploaded Word/PDF source bank.)",
                bold=False,
            )

        _add_paragraph(
            doc,
            "PART-B (45 Marks)",
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

        _add_paragraph(doc, "1.0 TWO-MARK QUESTIONS (ANSWER KEY / POINTS):", bold=True)
        for i, q in enumerate(qset.two_marks, start=1):
            ans = q.answer or "(Descriptive — refer to subject marking scheme)"
            _add_paragraph(doc, f"1.{i} {ans}", bold=False)

        _add_paragraph(doc, "2.0 THREE-MARK QUESTIONS (ANSWER KEY / POINTS):", bold=True)
        for i, q in enumerate(qset.three_marks, start=1):
            ans = q.answer or "(Descriptive — refer to subject marking scheme)"
            _add_paragraph(doc, f"2.{i} {ans}", bold=False)

        _add_paragraph(doc, "3.0 FIVE-MARK QUESTIONS (ANSWER KEY / POINTS):", bold=True)
        for i, q in enumerate(qset.five_marks, start=1):
            ans = q.answer or "(Descriptive — refer to subject marking scheme)"
            _add_paragraph(doc, f"3.{i} {ans}", bold=False)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
