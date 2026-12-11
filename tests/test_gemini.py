from __future__ import annotations

import asyncio
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from app import get_config
from backend.gemini_service import (
    GeminiDescItem,
    GeminiExtractedBank,
    GeminiFIBItem,
    GeminiMCQItem,
    GeminiMatchItem,
    GeminiSingleSetSelection,
    GeminiThreeSetsResponse,
    extract_questions_with_gemini,
    generate_sets_with_gemini,
    resolve_api_key,
)
from backend.parsers import parse_uploaded_files
from backend.templates import build_excel_template


def test_resolve_api_key_checks_input_and_env(monkeypatch):
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    with pytest.raises(ValueError, match="Gemini API key is required"):
        resolve_api_key("")

    assert resolve_api_key("test-key-123") == "test-key-123"
    monkeypatch.setenv("GEMINI_API_KEY", "env-key-456")
    assert resolve_api_key(None) == "env-key-456"


def test_extract_questions_with_gemini_mocked():
    fake_extracted = GeminiExtractedBank(
        mcqs=[
            GeminiMCQItem(
                question="1. What is the unit of resistance?",
                options=["a) Volt", "b) Ampere", "c) Ohm", "d) Watt"],
                answer="c",
            ),
            # Duplicate question should be deduplicated
            GeminiMCQItem(
                question="What is the unit of resistance?",
                options=["Volt", "Ampere", "Ohm", "Watt"],
                answer="Ohm",
            ),
        ],
        fill_blanks=[
            GeminiFIBItem(question="2.1 Current is measured in ___.", answer="Ampere")
        ],
        match_pairs=[
            GeminiMatchItem(column_a="Transformer", column_b="Mutual Induction")
        ],
        two_marks=[GeminiDescItem(question="Define Ohm's law.", answer="V = I * R")],
        three_marks=[GeminiDescItem(question="List 3 advantages of AC.")],
        five_marks=[GeminiDescItem(question="Explain single-phase transformer.")],
        extraction_notes=["Extracted cleanly from text."],
    )

    fake_resp = SimpleNamespace(parsed=fake_extracted, text="")
    with patch("backend.gemini_service.genai.Client") as mock_client_cls:
        mock_client = mock_client_cls.return_value
        mock_client.models.generate_content.return_value = fake_resp

        bank, dedup = extract_questions_with_gemini(
            [("notes.csv", b"raw question text")],
            api_key="fake-key",
        )

    assert len(bank.mcqs) == 1
    assert bank.mcqs[0].answer_letter == "c"
    assert bank.mcqs[0].options == ["Volt", "Ampere", "Ohm", "Watt"]
    assert dedup["MCQ"] == 1
    assert len(bank.fill_blanks) == 1
    assert "________" in bank.fill_blanks[0].question
    assert len(bank.match_pairs) == 1
    assert len(bank.two_marks) == 1
    assert len(bank.three_marks) == 1
    assert len(bank.five_marks) == 1


def test_generate_sets_with_gemini_mocked_and_backfill():
    xlsx = build_excel_template(populated_full_sample=True)
    bank, _ = parse_uploaded_files([("sample.xlsx", xlsx)])

    # Intentionally provide partial + duplicate IDs to verify backfill & strict count guarantees
    fake_selection = GeminiThreeSetsResponse(
        set_a=GeminiSingleSetSelection(
            mcq_ids=[m.id for m in bank.mcqs[:14]] + [bank.mcqs[0].id],
            fill_blank_ids=[f.id for f in bank.fill_blanks[:5]],
            match_pair_ids=[mp.id for mp in bank.match_pairs[:5]],
            two_mark_ids=[q.id for q in bank.two_marks[:12]],
            three_mark_ids=[q.id for q in bank.three_marks[:6]],
            five_mark_ids=[q.id for q in bank.five_marks[:2]],
        ),
        set_b=GeminiSingleSetSelection(
            mcq_ids=[m.id for m in bank.mcqs[15:30]],
            fill_blank_ids=[f.id for f in bank.fill_blanks[5:10]],
            match_pair_ids=[mp.id for mp in bank.match_pairs[5:10]],
            two_mark_ids=[q.id for q in bank.two_marks[12:24]],
            three_mark_ids=[q.id for q in bank.three_marks[6:12]],
            five_mark_ids=[q.id for q in bank.five_marks[2:4]],
        ),
        set_c=GeminiSingleSetSelection(
            mcq_ids=[m.id for m in bank.mcqs[30:45]],
            fill_blank_ids=[f.id for f in bank.fill_blanks[10:15]],
            match_pair_ids=[mp.id for mp in bank.match_pairs[10:15]],
            two_mark_ids=[q.id for q in bank.two_marks[24:36]],
            three_mark_ids=[q.id for q in bank.three_marks[12:18]],
            five_mark_ids=[q.id for q in bank.five_marks[4:6]],
        ),
        quality_notes=["All 45 MCQs verified; zero overlap across sets."],
    )

    fake_resp = SimpleNamespace(parsed=fake_selection, text="")
    with patch("backend.gemini_service.genai.Client") as mock_client_cls:
        mock_client = mock_client_cls.return_value
        mock_client.models.generate_content.return_value = fake_resp

        sets, notes = generate_sets_with_gemini(bank, api_key="fake-key", seed=42)

    assert len(sets) == 3
    for s in sets:
        assert len(s.mcqs) == 15
        assert len({m.id for m in s.mcqs}) == 15  # Duplicate ID backfilled cleanly!
        assert len(s.fill_blanks) == 5
        assert len(s.match_items) == 5
        assert len(s.two_marks) == 12
        assert len(s.three_marks) == 6
        assert len(s.five_marks) == 2
        for item in s.match_items:
            assert item.display_letter != item.correct_letter
    assert notes == ["All 45 MCQs verified; zero overlap across sets."]


def test_api_config_endpoint():
    cfg = asyncio.run(get_config())
    assert "has_env_key" in cfg
    assert cfg["default_model"] == "gemini-3.5-flash-lite"
