from __future__ import annotations

import io
import zipfile
import openpyxl
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from backend.parsers import parse_uploaded_files
from backend.templates import build_excel_template


def test_parse_full_sample_excel():
    xlsx_bytes = build_excel_template(populated_full_sample=True)
    bank, dedup = parse_uploaded_files([("sample.xlsx", xlsx_bytes)])

    assert len(bank.mcqs) == 45
    assert len(bank.fill_blanks) == 15
    assert len(bank.match_pairs) == 15
    assert len(bank.two_marks) == 36
    assert len(bank.three_marks) == 18
    assert len(bank.five_marks) == 6
    assert all(m.answer_letter in ("a", "b", "c", "d") for m in bank.mcqs)
    assert all(len(m.options) == 4 for m in bank.mcqs)


def test_parse_single_sheet_excel_with_type_and_inline_options():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AllQuestions"
    ws.append(["Type", "Question", "Option A", "Option B", "Option C", "Option D", "Answer"])
    ws.append(["MCQ", "1. Capital of France?", "Berlin", "Madrid", "Paris", "Rome", "Paris"])
    ws.append(["MCQ", "2. 2+2=? a) 3 b) 4 c) 5 d) 6", "", "", "", "", "b"])
    ws.append(["FIB", "Water freezes at [blank] C.", "", "", "", "", "0"])
    ws.append(["Match", "CPU - Brain of computer", "", "", "", "", ""])
    ws.append(["2 Marks", "Define voltage.", "", "", "", "", "Potential difference"])
    ws.append(["3 Marks", "Explain resonance.", "", "", "", "", ""])
    ws.append(["5 Marks", "Derive transformer EMF equation.", "", "", "", "", ""])

    buf = io.BytesIO()
    wb.save(buf)

    bank, _ = parse_uploaded_files([("single.xlsx", buf.getvalue())])
    assert len(bank.mcqs) == 2
    assert bank.mcqs[0].question == "Capital of France?"
    assert bank.mcqs[0].answer_letter == "c"
    assert bank.mcqs[1].options == ["3", "4", "5", "6"]
    assert bank.mcqs[1].answer == "4"
    assert len(bank.fill_blanks) == 1
    assert "________" in bank.fill_blanks[0].question
    assert len(bank.match_pairs) == 1
    assert bank.match_pairs[0].column_a == "CPU"
    assert bank.match_pairs[0].column_b == "Brain of computer"
    assert len(bank.two_marks) == 1
    assert len(bank.three_marks) == 1
    assert len(bank.five_marks) == 1


def test_parse_word_docx_and_deduplicate_across_files():
    doc = Document()
    doc.add_heading("1.0 CHOOSE THE CORRECT ANSWER", level=2)
    doc.add_paragraph("1. Which gas do plants absorb?")
    doc.add_paragraph("a) Oxygen    b) Carbon Dioxide    c) Nitrogen    d) Argon")
    doc.add_paragraph("Ans: Carbon Dioxide")

    doc.add_heading("2.0 FILL IN THE BLANKS", level=2)
    doc.add_paragraph("1. The chemical symbol for Gold is ___. (Ans: Au)")

    doc.add_heading("3.0 MATCH THE FOLLOWING", level=2)
    tbl = doc.add_table(rows=3, cols=2)
    tbl.rows[0].cells[0].text = "Column A"
    tbl.rows[0].cells[1].text = "Column B"
    tbl.rows[1].cells[0].text = "H2O"
    tbl.rows[1].cells[1].text = "Water"
    tbl.rows[2].cells[0].text = "NaCl"
    tbl.rows[2].cells[1].text = "Salt"

    doc.add_heading("PART-B", level=1)
    doc.add_heading("1.0 ANSWER ANY TEN OF THE FOLLOWING", level=2)
    doc.add_paragraph("1. What is inertia?")
    doc.add_heading("2.0 ANSWER ANY FIVE OF THE FOLLOWING", level=2)
    doc.add_paragraph("1. State Newton's three laws.")
    doc.add_heading("3.0 ANSWER THE FOLLOWING", level=2)
    doc.add_paragraph("1. Explain conservation of momentum.")

    buf = io.BytesIO()
    doc.save(buf)
    data = buf.getvalue()

    # Upload same file twice -> deduplication should remove duplicates
    bank, dedup = parse_uploaded_files([("a.docx", data), ("b.docx", data)])
    assert len(bank.mcqs) == 1
    assert bank.mcqs[0].answer_letter == "b"
    assert len(bank.fill_blanks) == 1
    assert "________" in bank.fill_blanks[0].question
    assert bank.fill_blanks[0].answer == "Au"
    assert len(bank.match_pairs) == 2
    assert len(bank.two_marks) == 1
    assert len(bank.three_marks) == 1
    assert len(bank.five_marks) == 1
    assert dedup["MCQ"] == 1
    assert dedup["Match the Following"] == 2


def test_parse_nttf_excel_schema_with_category_choice_and_crossref_match():
    wb = openpyxl.Workbook()
    ws_mcq = wb.active
    ws_mcq.title = "MCQ"
    ws_mcq.append(["Sr. No.", "Chapter", "Category", "Questions", "Choice 1", "Choice 2", "Choice 3", "Choice 4", "Key"])
    ws_mcq.append([1, 1, "A", "In single phase circuit?", "One", "Two", "Three", "Four", "1-(A)"])
    ws_mcq.append([2, 1, "B", "Unit of current?", "Volt", "Ampere", "Ohm", "Watt", "2"])

    ws_tf = wb.create_sheet("TRUE OR FALSE")
    ws_tf.append(["Questions", "Answers(TRUE/FALSE)"])
    ws_tf.append(["AC reverses direction.", "True"])

    ws_match = wb.create_sheet("MATCH THE FOLLOWING")
    ws_match.append(["Sr. No.", "Category", "A", "B", "KEY ANSWER"])
    ws_match.append([1, "A", "1. int A[10];", "A. Char array", "1-B"])
    ws_match.append([2, "B", "2. char B[10];", "B. Int array", "2-A"])

    ws_partb = wb.create_sheet("Part B")
    ws_partb.append(["SL. NO.", "Question", "Marks", "Answers"])
    ws_partb.append([1, "Define current.", 2, "Flow of charge."])
    ws_partb.append([2, "Explain Faraday law.", 3, "Induced EMF."])
    ws_partb.append([3, "Derive RMS value.", 5, "Full derivation."])

    buf = io.BytesIO()
    wb.save(buf)

    # Wrap inside a .zip to test archive ingestion too
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w") as zf:
        zf.writestr("NTTF_QB.xlsx", buf.getvalue())

    bank, _ = parse_uploaded_files([("bundle.zip", zbuf.getvalue())])
    assert len(bank.mcqs) == 2
    assert bank.mcqs[0].answer_letter == "a"
    assert bank.mcqs[0].answer == "One"
    assert bank.mcqs[1].answer_letter == "b"
    assert len(bank.fill_blanks) == 0  # TRUE OR FALSE skipped
    assert len(bank.match_pairs) == 2
    assert bank.match_pairs[0].column_a == "int A[10];"
    assert bank.match_pairs[0].column_b == "Int array"
    assert bank.match_pairs[1].column_b == "Char array"
    assert len(bank.two_marks) == 1
    assert len(bank.three_marks) == 1
    assert len(bank.five_marks) == 1


def _set_numpr(p, num_id: int, ilvl: int) -> None:
    pPr = p._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl")
    il.set(qn("w:val"), str(ilvl))
    ni = OxmlElement("w:numId")
    ni.set(qn("w:val"), str(num_id))
    numPr.append(il)
    numPr.append(ni)
    pPr.append(numPr)


def test_parse_word_numpr_two_col_and_multiline_mcqs():
    doc = Document()
    doc.add_paragraph("PART-A")
    doc.add_paragraph("1.0 CHOOSE THE BEST ANSWER")

    # Style 1: numId=12 ilvl=1 question, ilvl=2 options including "(a) or (b)"
    q1 = doc.add_paragraph("In radial drilling, workpiece is clamped on       .")
    _set_numpr(q1, 12, 1)
    for opt in ["Bed", "Table", "Both (a) and (b)", "(a) or (b)"]:
        po = doc.add_paragraph(opt)
        _set_numpr(po, 12, 2)

    # Style 2: 2-column tab-separated with omitted left labels
    q2 = doc.add_paragraph("1.2 Tool used for data collection is ________.")
    doc.add_paragraph("Scatter diagram\t\tc) Control chart")
    doc.add_paragraph("Pareto chart\t\td) Check sheet")

    # Style 3: Shift+Enter newline inside single paragraph
    doc.add_paragraph(
        "1.3 Costing is done ______ production.\na) Before\t\tb) During\tc) After\td) End"
    )

    buf = io.BytesIO()
    doc.save(buf)
    bank, _ = parse_uploaded_files([("styles.docx", buf.getvalue())])
    assert len(bank.mcqs) == 3
    assert "________" in bank.mcqs[0].question
    assert bank.mcqs[0].options == ["Bed", "Table", "Both (a) and (b)", "(a) or (b)"]
    assert bank.mcqs[1].options == ["Scatter diagram", "Pareto chart", "Control chart", "Check sheet"]
    assert bank.mcqs[2].options == ["Before", "During", "After", "End"]


def test_parse_stacked_csv_and_tricky_excel_headers():
    # Stacked multi-section CSV matching C Programming format
    csv_text = (
        "PART A,,\n"
        "MULTIPLE CHOICE QUESTION,,\n"
        "Qustion No.,Questions,Answers\n"
        "1,Father of C?,A. Jobs  B. Gosling  C. Dennis Ritchie  D. Lerdorf\n"
        "2,Rules for variable?,a) First rule\n"
        ",,b) Second rule\n"
        ",,c) Third rule\n"
        ",,d) All of the above\n"
        "FILL IN THE BLANKS,,\n"
        "Qustion No.,Questions,Answers\n"
        "1,____ statements repeat.,loop\n"
        "MATCH THE FOLLOWING,,\n"
        "Chapter,Topic Name,Question No.,SET A,Answer\n"
        ",,1,FUNCTION,Perform specific task\n"
        "2 Marks,,\n"
        "Chapters Name,Category,Qustion No.,QUESTION,ANSWER\n"
        ",B,1,What is C?,A programming language.\n"
        ",,,,It was created in 1972.\n"
    ).encode("utf-8")

    # Excel with Choice-2/Choice 2 typo and '2' marks header typo
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "MCQ"
    ws1.append(["Chapter", "Questions", "Choice-2", "Choice 2", "Choice 3", "Choice 4", "Key"])
    ws1.append([1, "Who invented battery?", "Volta", "Bell", "Tesla", "Watt", "A"])
    ws2 = wb.create_sheet("Part B")
    ws2.append(["SL. NO.", "Question", "2", "Answers"])
    ws2.append([1, "Define velocity?", "2", "Rate of change of displacement."])
    xbuf = io.BytesIO()
    wb.save(xbuf)

    bank, _ = parse_uploaded_files([("c_prog.csv", csv_text), ("ev.xlsx", xbuf.getvalue())])
    assert len(bank.mcqs) == 3
    assert bank.mcqs[0].options == ["Jobs", "Gosling", "Dennis Ritchie", "Lerdorf"]
    assert bank.mcqs[1].options == ["First rule", "Second rule", "Third rule", "All of the above"]
    assert bank.mcqs[2].options == ["Volta", "Bell", "Tesla", "Watt"]
    assert bank.mcqs[2].answer_letter == "a"
    assert len(bank.fill_blanks) == 1
    assert len(bank.match_pairs) == 1
    assert len(bank.two_marks) == 2
    assert "created in 1972" in bank.two_marks[0].answer


def test_section_classification_edge_cases():
    wb = openpyxl.Workbook()

    # 1. Mixed "3 & 5 Marks" sheet -> Marks column (3 vs 5) must decide section
    ws35 = wb.active
    ws35.title = "3 & 5 Marks"
    ws35.append(["SL.NO.", "QUESTION", "MARKS", "Answers"])
    ws35.append([1, "Explain thermometer?", 3, "Expands liquid"])
    ws35.append([2, "Explain strain gauge?", 5, "Wheatstone bridge"])

    # 2. "Part B - 3 Marks" with generic "PART B" banner row -> stays 3m
    ws3b = wb.create_sheet("Part B - 3 Marks")
    ws3b.append(["", "PART B", ""])
    ws3b.append(["SL.NO.", "Question", "Answers"])
    ws3b.append([1, "Explain battery management system?", "Controls charging"])

    # 3. MCQ sheet with "A." cell and single-cell option containing word "blanks"
    ws_mcq = wb.create_sheet("MULTIPLE CHOICE QUESTION")
    ws_mcq.append(["Qustion No.", "Questions", "Answers"])
    ws_mcq.append([1, "Rules for naming a variable?", "a) First rule"])
    ws_mcq.append(["", "", "b) Second rule"])
    ws_mcq.append(["", "", "c) No spaces or blanks allowed"])
    ws_mcq.append(["", "", "d) All of the above"])
    ws_mcq.append([2, "", "A."])
    ws_mcq.append([3, "Which one is primitive?", "a) int  b) struct  c) array  d) union"])

    # 4. Stacked Match sheet where ANSWER KEYS pairs with COLUMN-B
    ws_m = wb.create_sheet("Part A")
    ws_m.append(["", "MATCH THE FOLLOWINGS", ""])
    ws_m.append(["COLUMN-A", "COLUMN-B", "ANSWER KEYS"])
    ws_m.append(["Unsafe condition", "Injury", "IOW"])
    ws_m.append(["IOW", "Approximately 5%", "Unsafe condition"])

    buf = io.BytesIO()
    wb.save(buf)

    bank, _ = parse_uploaded_files([("edge_sections.xlsx", buf.getvalue())])
    assert len(bank.three_marks) == 2
    assert len(bank.five_marks) == 1
    assert len(bank.mcqs) == 2
    assert len(bank.fill_blanks) == 0
    assert len(bank.match_pairs) == 2
    assert {(m.column_a, m.column_b) for m in bank.match_pairs} == {
        ("IOW", "Injury"),
        ("Unsafe condition", "Approximately 5%"),
    }
