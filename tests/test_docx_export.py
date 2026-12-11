from __future__ import annotations

import asyncio
import io
import zipfile
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.shared import Pt

from app import (
    ExportAnswerKeyRequest,
    ExportPaperRequest,
    GenerateRequest,
    download_excel_template,
    download_word_template,
    export_answer_key,
    export_paper,
    generate_sets,
    index,
    load_sample_bank,
)
from backend.docx_exporter import export_answer_key_docx, export_question_paper_docx
from backend.generator import generate_three_sets
from backend.models import PaperHeaderMeta
from backend.parsers import parse_uploaded_files
from backend.templates import build_excel_template


def _generate_sample_sets():
    xlsx = build_excel_template(populated_full_sample=True)
    bank, _ = parse_uploaded_files([("sample.xlsx", xlsx)])
    return generate_three_sets(bank, seed=123)


def test_docx_strict_page_setup_typography_and_layout():
    sets = _generate_sample_sets()
    raw_docx = export_question_paper_docx(sets, include_set_label=False)
    doc = Document(io.BytesIO(raw_docx))

    # 1. A4 page size (8.27" x 11.69") and 0.50" margins
    sec = doc.sections[0]
    assert abs(sec.page_width.inches - 8.27) < 0.01
    assert abs(sec.page_height.inches - 11.69) < 0.01
    assert abs(sec.top_margin.inches - 0.50) < 0.01
    assert abs(sec.bottom_margin.inches - 0.50) < 0.01
    assert abs(sec.left_margin.inches - 0.50) < 0.01
    assert abs(sec.right_margin.inches - 0.50) < 0.01

    # 2. Only 3 tables in total (the three 2x6 Match answer grid tables; no boxed header tables)
    assert len(doc.tables) == 3
    for tbl in doc.tables:
        assert len(tbl.rows) == 2
        assert len(tbl.columns) == 6
        assert [c.text.strip() for c in tbl.rows[0].cells] == ["A", "3.1", "3.2", "3.3", "3.4", "3.5"]
        assert [c.text.strip() for c in tbl.rows[1].cells] == ["B", "", "", "", "", ""]
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        assert run.font.name == "Times New Roman"
                        assert run.font.size == Pt(12)

    # 3. Font (Times New Roman, 12pt) and spacing (1.15, 0pt before, 6pt after) everywhere
    page_break_paras = []
    mcq_tab_paras = []
    inline_option_paras = []
    for p in doc.paragraphs:
        pf = p.paragraph_format
        assert abs(pf.line_spacing - 1.15) < 0.01
        assert pf.space_before == Pt(0)
        assert pf.space_after == Pt(6)
        if pf.page_break_before:
            page_break_paras.append(p.text)
        if "\t(    )" in p.text:
            mcq_tab_paras.append(p)
            stops = pf.tab_stops
            assert len(stops) == 1
            assert stops[0].alignment == WD_TAB_ALIGNMENT.RIGHT
            assert abs(stops[0].position.inches - 7.27) < 0.01
        if p.text.startswith("a) ") and "    b) " in p.text and "    c) " in p.text and "    d) " in p.text:
            inline_option_paras.append(p.text)

        for run in p.runs:
            assert run.font.name == "Times New Roman"
            assert run.font.size == Pt(12)

    # 2 page breaks (before Set B and before Set C)
    assert len(page_break_paras) == 2
    assert all("PART-A (25 Marks - 20 Min.)" in t for t in page_break_paras)

    # 45 MCQ question lines with right-aligned `(    )` and 45 inline option lines
    assert len(mcq_tab_paras) == 45
    assert len(inline_option_paras) == 45


def test_answer_key_docx_export():
    sets = _generate_sample_sets()
    raw_key = export_answer_key_docx(sets)
    doc = Document(io.BytesIO(raw_key))

    assert len(doc.tables) == 3
    for idx, tbl in enumerate(doc.tables):
        row2 = [c.text.strip() for c in tbl.rows[1].cells]
        assert row2[0] == "B"
        assert row2[1:] == [m.correct_letter for m in sets[idx].match_items]


def test_official_template_header_and_metadata():
    sets = _generate_sample_sets()
    meta = PaperHeaderMeta(
        course="DIPLOMA IN MANUFACTURING TECHNOLOGY",
        subtitle="",
        exam_title="IV SEMESTER EXAMINATION – JULY 2026",
        subject="METROLOGY & INSTRUMENTATION",
        subject_code="CP35301T",
        total_marks="70 Marks",
        total_time="2Hr 30 Min",
    )
    raw_docx = export_question_paper_docx(
        sets, include_set_label=True, use_template=True, header_meta=meta
    )
    with zipfile.ZipFile(io.BytesIO(raw_docx)) as zf:
        names = zf.namelist()
        assert any(n.startswith("word/media/image") for n in names)

    doc = Document(io.BytesIO(raw_docx))
    hdr_text = "\n".join(p.text for p in doc.sections[0].header.paragraphs)
    assert "NETTUR TECHNICAL TRAINING FOUNDATION" in hdr_text
    assert "DIPLOMA IN MANUFACTURING TECHNOLOGY" in hdr_text
    assert "IV SEMESTER EXAMINATION" in hdr_text
    assert "SUBJECT: METROLOGY & INSTRUMENTATION" in hdr_text
    assert "SUBJECT CODE: CP35301T" in hdr_text
    assert "TOTAL MARKS: 70 Marks" in hdr_text
    assert "TOTAL TIME: 2Hr 30 Min" in hdr_text
    assert "XXXX" not in hdr_text

    # Also verify blank/non-template export works cleanly
    blank_docx = export_question_paper_docx(sets, include_set_label=False, use_template=False)
    blank_doc = Document(io.BytesIO(blank_docx))
    blank_hdr = "\n".join(p.text for p in blank_doc.sections[0].header.paragraphs).strip()
    assert blank_hdr == ""


def test_fastapi_end_to_end():
    async def _run():
        r_home = await index()
        assert "index.html" in str(r_home.path)

        sample = await load_sample_bank()
        assert sample.report.can_generate is True

        gen_data = await generate_sets(GenerateRequest(bank=sample.bank, seed=99))
        assert sum(gen_data.overlap_summary.values()) == 0

        r_paper = await export_paper(
            ExportPaperRequest(
                sets=gen_data.sets,
                include_set_label=True,
                use_template=True,
                header_meta=PaperHeaderMeta(subject="INDUSTRIAL ELECTRICAL", subject_code="CP35301T"),
            )
        )
        assert r_paper.body[:2] == b"PK"  # Valid .docx zip header

        r_key = await export_answer_key(
            ExportAnswerKeyRequest(sets=gen_data.sets, use_template=True)
        )
        assert r_key.body[:2] == b"PK"

        r_xls = await download_excel_template()
        assert r_xls.body[:2] == b"PK"

        r_doc = await download_word_template()
        assert r_doc.body[:2] == b"PK"

    asyncio.run(_run())
