from __future__ import annotations

import io
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from docx import Document
from docx.shared import Pt


def build_excel_template(populated_full_sample: bool = False) -> bytes:
    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

    def style_sheet(ws, headers: list[str], col_widths: list[int]):
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for idx, width in enumerate(col_widths, start=1):
            col_letter = openpyxl.utils.get_column_letter(idx)
            ws.column_dimensions[col_letter].width = width
        ws.freeze_panes = "A2"

    # 1. MCQ sheet
    ws_mcq = wb.active
    ws_mcq.title = "MCQ"
    style_sheet(
        ws_mcq,
        ["Question", "Option A", "Option B", "Option C", "Option D", "Answer"],
        [52, 22, 22, 22, 22, 22],
    )
    if populated_full_sample:
        for i in range(1, 46):
            ws_mcq.append(
                [
                    f"Sample MCQ Question {i}: Which value corresponds to item {i}?",
                    f"Alpha-{i}",
                    f"Beta-{i}",
                    f"Gamma-{i}",
                    f"Delta-{i}",
                    ["A", "B", "C", "D"][(i - 1) % 4],
                ]
            )
    else:
        ws_mcq.append(
            [
                "Which unit is used to measure electrical resistance?",
                "Volt",
                "Ampere",
                "Ohm",
                "Watt",
                "Ohm",
            ]
        )
        ws_mcq.append(
            [
                "What is the SI unit of frequency?",
                "Hertz",
                "Joule",
                "Newton",
                "Pascal",
                "A",
            ]
        )

    # 2. Fill in the Blanks sheet
    ws_fib = wb.create_sheet("Fill in the Blanks")
    style_sheet(ws_fib, ["Question", "Answer"], [65, 30])
    if populated_full_sample:
        for i in range(1, 16):
            ws_fib.append(
                [
                    f"Sample Fill-in-the-Blank {i}: The fundamental constant for case {i} is ________.",
                    f"Constant-{i}",
                ]
            )
    else:
        ws_fib.append(["The SI unit of electric current is ________.", "Ampere"])
        ws_fib.append(["Water boils at ________ degrees Celsius at sea level.", "100"])

    # 3. Match the Following sheet
    ws_match = wb.create_sheet("Match the Following")
    style_sheet(ws_match, ["Column A", "Column B"], [40, 40])
    if populated_full_sample:
        for i in range(1, 16):
            ws_match.append([f"Term-{i}", f"Definition-{i}"])
    else:
        ws_match.append(["Ohm's Law", "V = I x R"])
        ws_match.append(["Transformer", "Mutual Induction"])

    # 4. 2 Marks
    ws_2m = wb.create_sheet("2 Marks")
    style_sheet(ws_2m, ["Question", "Answer"], [68, 45])
    if populated_full_sample:
        for i in range(1, 37):
            ws_2m.append(
                [
                    f"Define and briefly explain short-answer concept {i}.",
                    f"Key points for 2-mark concept {i}.",
                ]
            )
    else:
        ws_2m.append(["Define Ohm's Law and state its formula.", "V = I * R at constant temperature."])

    # 5. 3 Marks
    ws_3m = wb.create_sheet("3 Marks")
    style_sheet(ws_3m, ["Question", "Answer"], [68, 45])
    if populated_full_sample:
        for i in range(1, 19):
            ws_3m.append(
                [
                    f"Explain the working principle and applications of topic {i}.",
                    f"Principle, diagram note, and 2 applications for topic {i}.",
                ]
            )
    else:
        ws_3m.append(["List three advantages of AC over DC transmission.", "Step-up/down ease, lower line loss, simpler generation."])

    # 6. 5 Marks
    ws_5m = wb.create_sheet("5 Marks")
    style_sheet(ws_5m, ["Question", "Answer"], [68, 45])
    if populated_full_sample:
        for i in range(1, 7):
            ws_5m.append(
                [
                    f"Discuss in detail the architecture, derivation, and use-cases of system {i}.",
                    f"Detailed derivation and block explanation for system {i}.",
                ]
            )
    else:
        ws_5m.append(["Explain the construction and working of a single-phase transformer with a neat sketch.", "Core, primary/secondary windings, Faraday's law of mutual induction."])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_word_template() -> bytes:
    doc = Document()
    title = doc.add_heading("QUESTION BANK TEMPLATE (MS WORD)", level=1)
    for r in title.runs:
        r.font.name = "Times New Roman"

    intro = doc.add_paragraph(
        "Instructions: Keep section headings clear. You may list questions as numbered paragraphs or in tables. "
        "For 3 unique sets without repetition, include at least: 45 MCQs, 15 Fill in the Blanks, "
        "15 Match pairs, 36 Two-Mark, 18 Three-Mark, and 6 Five-Mark questions."
    )
    for r in intro.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)

    doc.add_heading("1.0 CHOOSE THE CORRECT ANSWER (MCQ)", level=2)
    doc.add_paragraph("1. Which unit measures electrical resistance?")
    doc.add_paragraph("a) Volt    b) Ampere    c) Ohm    d) Watt")
    doc.add_paragraph("Ans: Ohm")

    doc.add_heading("2.0 FILL IN THE BLANKS", level=2)
    doc.add_paragraph("1. The SI unit of electric current is ________. (Ans: Ampere)")

    doc.add_heading("3.0 MATCH THE FOLLOWING", level=2)
    doc.add_paragraph("1. Ohm's Law - V = I x R")
    doc.add_paragraph("2. Transformer - Mutual Induction")

    doc.add_heading("2 MARKS QUESTIONS", level=2)
    doc.add_paragraph("1. Define Ohm's Law.")
    doc.add_paragraph("Ans: Current is directly proportional to voltage across a conductor at constant temperature.")

    doc.add_heading("3 MARKS QUESTIONS", level=2)
    doc.add_paragraph("1. Explain three advantages of AC over DC transmission.")

    doc.add_heading("5 MARKS QUESTIONS", level=2)
    doc.add_paragraph("1. Explain the construction and working of a single-phase transformer.")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
