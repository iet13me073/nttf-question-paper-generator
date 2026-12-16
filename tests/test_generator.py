from __future__ import annotations

import io
import openpyxl

from backend.generator import (
    generate_three_sets,
    summarize_set_syllabus_coverage,
    verify_question_bank,
)
from backend.models import MCQQuestion, QuestionBank
from backend.parsers import norm_key, parse_uploaded_files
from backend.templates import build_excel_template


def _load_full_sample() -> QuestionBank:
    xlsx = build_excel_template(populated_full_sample=True)
    bank, _ = parse_uploaded_files([("sample.xlsx", xlsx)])
    return bank


def test_zero_repetition_and_match_derangement():
    bank = _load_full_sample()
    report = verify_question_bank(bank)
    assert report.can_generate is True
    assert report.errors == []

    sets = generate_three_sets(bank, seed=42)
    assert len(sets) == 3

    # Check exact counts per set
    for s in sets:
        assert len(s.mcqs) == 15
        assert len(s.fill_blanks) == 5
        assert len(s.match_items) == 5
        assert len(s.two_marks) == 12
        assert len(s.three_marks) == 6
        assert len(s.five_marks) == 2

    # Zero repetition across all 3 sets
    all_mcq_keys = [norm_key(m.question) for s in sets for m in s.mcqs]
    assert len(set(all_mcq_keys)) == 45

    all_fib_keys = [norm_key(f.question) for s in sets for f in s.fill_blanks]
    assert len(set(all_fib_keys)) == 15

    all_match_keys = [norm_key(m.column_a) for s in sets for m in s.match_items]
    assert len(set(all_match_keys)) == 15

    all_2m_keys = [norm_key(q.question) for s in sets for q in s.two_marks]
    assert len(set(all_2m_keys)) == 36

    all_3m_keys = [norm_key(q.question) for s in sets for q in s.three_marks]
    assert len(set(all_3m_keys)) == 18

    all_5m_keys = [norm_key(q.question) for s in sets for q in s.five_marks]
    assert len(set(all_5m_keys)) == 6

    # Match derangement & valid answer key mapping
    for s in sets:
        letters_seen = []
        for item in s.match_items:
            assert item.display_letter != item.correct_letter
            letters_seen.append(item.correct_letter)
            # Verify correct_letter actually points to the displayed item matching correct_column_b
            pointed = [x for x in s.match_items if x.display_letter == item.correct_letter][0]
            assert pointed.display_column_b == item.correct_column_b
        assert sorted(letters_seen) == ["A", "B", "C", "D", "E"]


def test_partial_bank_minimizes_overlap_and_never_repeats_within_set():
    bank = _load_full_sample()
    bank.mcqs = bank.mcqs[:20]  # Only 20 MCQs instead of 45
    report = verify_question_bank(bank)
    assert report.can_generate is True
    assert any("20 available / 45 ideal" in w for w in report.warnings)

    sets = generate_three_sets(bank, seed=7)
    for s in sets:
        assert len({norm_key(m.question) for m in s.mcqs}) == 15

    # All 20 MCQs should be used across the 3 sets (maximum spread)
    used_unique = {norm_key(m.question) for s in sets for m in s.mcqs}
    assert len(used_unique) == 20


def test_insufficient_bank_blocks_generation():
    bank = _load_full_sample()
    bank.mcqs = bank.mcqs[:10]
    report = verify_question_bank(bank)
    assert report.can_generate is False
    assert any("MCQ" in e for e in report.errors)


def test_mcq_mismatch_flagged():
    bank = _load_full_sample()
    bank.mcqs[0] = MCQQuestion(
        id="bad-1",
        question="Bad question?",
        options=["One", "Two", "Three", "Four"],
        answer="Five",
        answer_letter=None,
    )
    report = verify_question_bank(bank)
    assert any("MCQ mismatch" in c for c in report.mcq_checks)


def test_full_syllabus_coverage_and_reshuffle_across_chapters():
    wb = openpyxl.Workbook()
    ws_mcq = wb.active
    ws_mcq.title = "MCQS"
    ws_mcq.append(["Chapter", "Chapter Name", "Questions", "Choice 1", "Choice 2", "Choice 3", "Choice 4", "Key"])
    chapters = ["Basics", "Motors", "Transformers", "Drives", "Protection"]
    for ch_idx, ch_name in enumerate(chapters, start=1):
        for q_idx in range(9):
            ws_mcq.append([
                str(ch_idx) if q_idx == 0 else "",  # Test merged/blank chapter forward-fill
                ch_name if q_idx == 0 else "",
                f"MCQ Ch{ch_idx} Q{q_idx+1}?",
                "OptA", "OptB", "OptC", "OptD", "a",
            ])

    ws_fib = wb.create_sheet("FILL IN THE BLANKS")
    ws_fib.append(["Chapter", "Chapter Name", "Questions", "Answer"])
    for ch_idx, ch_name in enumerate(chapters, start=1):
        for q_idx in range(3):
            ws_fib.append([str(ch_idx), ch_name, f"FIB Ch{ch_idx} Q{q_idx+1} ____.", f"Ans{ch_idx}"])

    ws_match = wb.create_sheet("MATCH THE FOLLOWING")
    ws_match.append(["Chapter", "Chapter Name", "Column A", "Column B"])
    for ch_idx, ch_name in enumerate(chapters, start=1):
        for q_idx in range(3):
            ws_match.append([str(ch_idx), ch_name, f"Term Ch{ch_idx}-{q_idx}", f"Def Ch{ch_idx}-{q_idx}"])

    ws_pb = wb.create_sheet("Part B")
    ws_pb.append(["Chapter No", "Chapter name", "Marks", "Questions", "Answers"])
    for ch_idx, ch_name in enumerate(chapters, start=1):
        for q_idx in range(8):
            ws_pb.append([str(ch_idx), ch_name, 2, f"Two-mark Ch{ch_idx} Q{q_idx+1}?", "Ans"])
        for q_idx in range(4):
            ws_pb.append([str(ch_idx), ch_name, 3, f"Three-mark Ch{ch_idx} Q{q_idx+1}?", "Ans"])
        for q_idx in range(2):
            ws_pb.append([str(ch_idx), ch_name, 5, f"Five-mark Ch{ch_idx} Q{q_idx+1}?", "Ans"])

    buf = io.BytesIO()
    wb.save(buf)
    bank, _ = parse_uploaded_files([("chapters.xlsx", buf.getvalue())])
    report = verify_question_bank(bank)
    assert report.can_generate is True
    assert len(report.syllabus_units) == 5

    # Forward-fill worked for MCQ row 2..9 of Ch 1
    assert bank.mcqs[1].topic.startswith("Ch 1:")

    sets_1 = generate_three_sets(bank)
    sets_2 = generate_three_sets(bank)

    # Every set covers all 5 chapters in MCQs, FIB, Match, 2-mark, and 3-mark (and 2 distinct chapters in 5-mark)
    for qset in sets_1:
        assert len({m.topic for m in qset.mcqs}) == 5
        assert len({f.topic for f in qset.fill_blanks}) == 5
        assert len({q.topic for q in qset.two_marks}) == 5
        assert len({q.topic for q in qset.three_marks}) == 5
        assert len({q.topic for q in qset.five_marks}) == 2

    cov = summarize_set_syllabus_coverage(sets_1, bank)
    for name in ("Set A", "Set B", "Set C"):
        assert len(cov[name]) == 5

    # Reshuffling produces a different Set A sequence on repeated generation
    seq_1 = [m.id for m in sets_1[0].mcqs]
    seq_2 = [m.id for m in sets_2[0].mcqs]
    assert seq_1 != seq_2


def test_positional_syllabus_coverage_without_unit_headers():
    bank = _load_full_sample()
    # Strip any topics to verify positional syllabus slicing across 0%..100% of each pool
    for attr in ("mcqs", "fill_blanks", "match_pairs", "two_marks", "three_marks", "five_marks"):
        for item in getattr(bank, attr):
            item.topic = ""

    sets = generate_three_sets(bank, seed=101)
    # 45 MCQs -> 5 contiguous strata (9 items each: 0..8, 9..17, 18..26, 27..35, 36..44)
    id_to_pos = {m.id: idx for idx, m in enumerate(bank.mcqs)}
    for qset in sets:
        strata_hit = {id_to_pos[m.id] * 5 // len(bank.mcqs) for m in qset.mcqs}
        assert strata_hit == {0, 1, 2, 3, 4}

    # 6 Five-marks -> 2 halves (0..2, 3..5): each set gets 1 from first half and 1 from second half
    fm_pos = {q.id: idx for idx, q in enumerate(bank.five_marks)}
    for qset in sets:
        halves_hit = {fm_pos[q.id] * 2 // len(bank.five_marks) for q in qset.five_marks}
        assert halves_hit == {0, 1}
