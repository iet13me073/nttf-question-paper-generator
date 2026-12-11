from __future__ import annotations

from backend.generator import generate_three_sets, verify_question_bank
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
