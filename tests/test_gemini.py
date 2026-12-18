from __future__ import annotations

import asyncio
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from app import GenerateRequest, cross_check_bank, generate_sets, get_config
from backend.gemini_service import (
    GeminiBankCrossCheckResponse,
    GeminiDescItem,
    GeminiExtractedBank,
    GeminiFIBItem,
    GeminiMCQCrossCheckItem,
    GeminiMCQItem,
    GeminiMatchCrossCheckItem,
    GeminiMatchItem,
    GeminiSingleSetSelection,
    GeminiThreeSetsResponse,
    cross_check_bank_with_ai,
    extract_questions_with_gemini,
    generate_sets_with_gemini,
    resolve_api_key,
)
from backend.generator import generate_three_sets
from backend.models import MCQQuestion, MatchPair
from backend.parsers import norm_key, parse_uploaded_files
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


def test_cross_check_bank_with_ai_resolves_preshuffled_match_and_repairs_option():
    xlsx = build_excel_template(populated_full_sample=True)
    bank, _ = parse_uploaded_files([("sample.xlsx", xlsx)])

    # Replace match_pairs with a 5-item pre-shuffled Word Match block (shuffled right column)
    bank.match_pairs = [
        MatchPair(id="m-1", column_a="Open-die forging", column_b="Spark arrester", is_pre_shuffled=True, group_id="doc::g1"),
        MatchPair(id="m-2", column_a="Closed-die forging", column_b="Welding", is_pre_shuffled=True, group_id="doc::g1"),
        MatchPair(id="m-3", column_a="Butt Joint", column_b="Molding pattern", is_pre_shuffled=True, group_id="doc::g1"),
        MatchPair(id="m-4", column_a="Wood", column_b="Impression die drop forging", is_pre_shuffled=True, group_id="doc::g1"),
        MatchPair(id="m-5", column_a="CUPOLA furnace", column_b="Smith forging", is_pre_shuffled=True, group_id="doc::g1"),
        MatchPair(id="m-6", column_a="Ohmmeter", column_b="Wrong text", is_pre_shuffled=False),
    ]
    bank.mcqs[0] = MCQQuestion(
        id="mcq-unresolved",
        question="Unit of electrical power?",
        options=["Volt", "Ampere", "Watt", "Ohm"],
        answer="",
        answer_letter=None,
    )

    fake_check = GeminiBankCrossCheckResponse(
        match_results=[
            GeminiMatchCrossCheckItem(id="m-1", verified_column_b="Smith forging", option_available_in_bank=True, is_valid=True),
            GeminiMatchCrossCheckItem(id="m-2", verified_column_b="Impression die drop forging", option_available_in_bank=True, is_valid=True),
            GeminiMatchCrossCheckItem(id="m-3", verified_column_b="Welding", option_available_in_bank=True, is_valid=True),
            GeminiMatchCrossCheckItem(id="m-4", verified_column_b="Molding pattern", option_available_in_bank=True, is_valid=True),
            GeminiMatchCrossCheckItem(id="m-5", verified_column_b="Spark arrester", option_available_in_bank=True, is_valid=True),
            GeminiMatchCrossCheckItem(
                id="m-6",
                verified_column_b="Measures electrical resistance",
                option_available_in_bank=False,
                is_valid=True,
                issue_note="Replaced incorrect Column B with accurate definition.",
            ),
        ],
        mcq_results=[
            GeminiMCQCrossCheckItem(id="mcq-unresolved", answer_letter="c", is_valid=True),
        ],
        summary_notes=["Verified all Match options and repaired 1 mismatched answer."],
    )
    fake_resp = SimpleNamespace(parsed=fake_check, text="")

    with patch("backend.gemini_service.genai.Client") as mock_client_cls:
        mock_client_cls.return_value.models.generate_content.return_value = fake_resp
        verified_bank, notes = cross_check_bank_with_ai(bank, api_key="fake-key")

    assert all(not mp.is_pre_shuffled for mp in verified_bank.match_pairs)
    by_id = {mp.id: mp for mp in verified_bank.match_pairs}
    assert by_id["m-1"].column_b == "Smith forging"
    assert by_id["m-6"].column_b == "Measures electrical resistance"
    assert verified_bank.mcqs[0].answer_letter == "c"
    assert verified_bank.mcqs[0].answer == "Watt"
    assert any("repaired 1 missing/mismatched Column B option" in n for n in notes)

    # Every generated set MUST now contain the exact verified correct option in Column B (A..E)
    sets = generate_three_sets(verified_bank, seed=12)
    expected_map = {norm_key(mp.column_a): mp.column_b for mp in verified_bank.match_pairs}
    for s in sets:
        for item in s.match_items:
            assert item.correct_letter in ("A", "B", "C", "D", "E")
            assert item.correct_column_b == expected_map[norm_key(item.column_a)]
            displayed_target = [x for x in s.match_items if x.display_letter == item.correct_letter][0]
            assert displayed_target.display_column_b == expected_map[norm_key(item.column_a)]

    # Verify /api/generate runs cross_check_bank_with_ai BEFORE deterministic generation when ai_cross_check=True
    with patch("backend.gemini_service.genai.Client") as mock_client_cls:
        mock_client_cls.return_value.models.generate_content.return_value = fake_resp
        gen_resp = asyncio.run(
            generate_sets(
                GenerateRequest(
                    bank=bank,
                    seed=12,
                    use_gemini=False,
                    ai_cross_check=True,
                    gemini_api_key="fake-key",
                )
            )
        )
    assert gen_resp.verified_bank is not None
    assert gen_resp.verified_bank.metadata.get("_ai_checked") == "1"
    assert all(item.correct_letter in ("A", "B", "C", "D", "E") for s in gen_resp.sets for item in s.match_items)


def test_504_deadline_exceeded_triggers_model_fallback_and_compact_direct_match():
    xlsx = build_excel_template(populated_full_sample=True)
    bank, _ = parse_uploaded_files([("sample.xlsx", xlsx)])
    orig_col_b = bank.match_pairs[0].column_b

    # Simulate 504 DEADLINE_EXCEEDED on first model call, followed by compact valid response on fallback model
    compact_ok = GeminiBankCrossCheckResponse(
        match_results=[
            GeminiMatchCrossCheckItem(
                id=mp.id,
                verified_column_b="",  # Empty when already valid in direct pair
                option_available_in_bank=True,
                is_valid=True,
            )
            for mp in bank.match_pairs
        ],
        summary_notes=["All direct pairs verified quickly."],
    )
    ok_resp = SimpleNamespace(parsed=compact_ok, text="")

    call_models = []

    def side_effect(model, contents, config):
        call_models.append(model)
        if len(call_models) == 1:
            raise RuntimeError("504 DEADLINE_EXCEEDED. Deadline expired before operation could complete.")
        return ok_resp

    with patch("backend.gemini_service.genai.Client") as mock_client_cls:
        mock_client_cls.return_value.models.generate_content.side_effect = side_effect
        vbank, notes = cross_check_bank_with_ai(bank, api_key="fake-key", model_name="gemini-3.5-flash-lite")

    assert call_models[0] == "gemini-3.5-flash-lite"
    assert call_models[1] == "gemini-3.1-flash-lite"
    assert vbank.match_pairs[0].column_b == orig_col_b
    assert vbank.metadata.get("_ai_checked") == "1"
