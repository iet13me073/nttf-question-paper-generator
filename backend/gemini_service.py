from __future__ import annotations

import concurrent.futures
import io
import os
import random
import re
import zipfile
from typing import Literal, Optional

import openpyxl
import xlrd
from docx import Document
from google import genai
from google.genai import types
from pydantic import BaseModel, Field
from pypdf import PdfReader

from backend.generator import (
    _assign_syllabus_strata,
    _build_match_items,
    _distribute_across_sets,
    _pick_unambiguous_match_sets,
)
from backend.models import (
    DescriptiveQuestion,
    FillBlankQuestion,
    GeneratedSet,
    MCQQuestion,
    MatchPair,
    QuestionBank,
)
from backend.parsers import (
    _LEADING_ALPHA_RE,
    _load_openpyxl_safe,
    _make_desc,
    _make_fib,
    _make_mcq,
    _make_match,
    clean_space,
    convert_doc_to_docx_bytes,
    norm_key,
    resolve_mcq_answer,
)


# ---------------------------------------------------------------------------
# Structured Output Schemas for Gemini API
# ---------------------------------------------------------------------------

class GeminiMCQItem(BaseModel):
    question: str
    options: list[str] = Field(description="Exactly 4 answer choices in order a, b, c, d")
    answer: str = Field(description="Correct option letter (a/b/c/d) or exact matching option text, or empty if unknown")
    topic: str = Field(default="", description="Chapter, Unit, Module, or Topic label if shown")


class GeminiFIBItem(BaseModel):
    question: str = Field(description="Sentence containing ________ for the blank")
    answer: str = ""
    topic: str = ""


class GeminiMatchItem(BaseModel):
    column_a: str
    column_b: str
    topic: str = ""


class GeminiDescItem(BaseModel):
    question: str
    answer: str = ""
    topic: str = ""


class GeminiExtractedBank(BaseModel):
    mcqs: list[GeminiMCQItem] = Field(default_factory=list)
    fill_blanks: list[GeminiFIBItem] = Field(default_factory=list)
    match_pairs: list[GeminiMatchItem] = Field(default_factory=list)
    two_marks: list[GeminiDescItem] = Field(default_factory=list)
    three_marks: list[GeminiDescItem] = Field(default_factory=list)
    five_marks: list[GeminiDescItem] = Field(default_factory=list)
    extraction_notes: list[str] = Field(default_factory=list)


class GeminiSingleSetSelection(BaseModel):
    mcq_ids: list[str] = Field(description="15 distinct MCQ IDs from the bank")
    fill_blank_ids: list[str] = Field(description="5 distinct Fill-in-the-Blank IDs from the bank")
    match_pair_ids: list[str] = Field(description="5 distinct unambiguous Match pair IDs from the bank")
    two_mark_ids: list[str] = Field(description="12 distinct 2-mark question IDs from the bank")
    three_mark_ids: list[str] = Field(description="6 distinct 3-mark question IDs from the bank")
    five_mark_ids: list[str] = Field(description="2 distinct 5-mark question IDs from the bank")


class GeminiThreeSetsResponse(BaseModel):
    set_a: GeminiSingleSetSelection
    set_b: GeminiSingleSetSelection
    set_c: GeminiSingleSetSelection
    quality_notes: list[str] = Field(
        default_factory=list,
        description="Notes on MCQ option/answer cross-checks, repetition avoidance, and Match pair unambiguity",
    )


class GeminiMatchCrossCheckItem(BaseModel):
    id: str
    verified_column_b: str = Field(
        default="",
        description="The true matching Column B answer text (without a)/A. prefix) for this item's Column A",
    )
    option_available_in_bank: bool = Field(
        default=True,
        description="True if the correct Column B answer already existed in the block/pair; False if it was missing, swapped, or needed correction",
    )
    is_valid: bool = Field(
        default=True,
        description="True if verified_column_b is an accurate, unambiguous match for Column A",
    )
    issue_note: str = ""


class GeminiMCQCrossCheckItem(BaseModel):
    id: str
    answer_letter: Optional[Literal["a", "b", "c", "d"]] = None
    is_valid: bool = True
    issue_note: str = ""


class GeminiBankCrossCheckResponse(BaseModel):
    match_results: list[GeminiMatchCrossCheckItem] = Field(default_factory=list)
    mcq_results: list[GeminiMCQCrossCheckItem] = Field(default_factory=list)
    summary_notes: list[str] = Field(default_factory=list)


def resolve_api_key(provided_key: Optional[str]) -> str:
    key = (provided_key or "").strip() or os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        raise ValueError(
            "Gemini API key is required. Enter your API key in the Gemini settings panel or set the GEMINI_API_KEY environment variable."
        )
    return key


def _generate_content_with_env_fallback(
    api_key: Optional[str],
    model_name: str,
    contents,
    config: types.GenerateContentConfig,
):
    primary_key = resolve_api_key(api_key)
    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    fallback_models = [model_name] + [
        m for m in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite") if m != model_name
    ]

    def _call_with_key(key: str):
        client = genai.Client(
            api_key=key,
            http_options=types.HttpOptions(
                timeout=25000,
                retry_options=types.HttpRetryOptions(attempts=2),
            ),
        )
        last_exc: Optional[Exception] = None
        for idx, m in enumerate(fallback_models):
            try:
                return client.models.generate_content(model=m, contents=contents, config=config)
            except Exception as exc:
                last_exc = exc
                err_txt = str(exc)
                if idx < len(fallback_models) - 1 and any(
                    tok in err_txt
                    for tok in (
                        "503",
                        "504",
                        "UNAVAILABLE",
                        "DEADLINE_EXCEEDED",
                        "429",
                        "RESOURCE_EXHAUSTED",
                        "timeout",
                        "Timeout",
                    )
                ):
                    continue
                raise
        assert last_exc is not None
        raise last_exc

    try:
        return _call_with_key(primary_key)
    except Exception as exc:
        if "API_KEY_INVALID" in str(exc) and env_key and primary_key != env_key:
            return _call_with_key(env_key)
        raise


def _excel_to_text(data: bytes, filename: str) -> str:
    wb = _load_openpyxl_safe(data)
    parts: list[str] = [f"=== EXCEL FILE: {filename} ==="]
    for sn in wb.sheetnames:
        ws = wb[sn]
        parts.append(f"--- Sheet: {sn} ---")
        for row in ws.iter_rows(values_only=True):
            vals = [clean_space(c) if c is not None else "" for c in row]
            if any(vals):
                parts.append(" | ".join(vals))
    return "\n".join(parts)


def _xls_to_text(data: bytes, filename: str) -> str:
    wb = xlrd.open_workbook(file_contents=data)
    parts: list[str] = [f"=== XLS FILE: {filename} ==="]
    for sn in wb.sheet_names():
        sh = wb.sheet_by_name(sn)
        parts.append(f"--- Sheet: {sn} ---")
        for r in range(sh.nrows):
            vals = [clean_space(v) if v is not None else "" for v in sh.row_values(r)]
            if any(vals):
                parts.append(" | ".join(vals))
    return "\n".join(parts)


def _docx_to_text(data: bytes, filename: str) -> str:
    doc = Document(io.BytesIO(data))
    parts: list[str] = [f"=== WORD FILE: {filename} ==="]
    for p in doc.paragraphs:
        t = clean_space(p.text)
        if t:
            parts.append(t)
    for ti, tbl in enumerate(doc.tables):
        parts.append(f"--- Table {ti + 1} ---")
        for row in tbl.rows:
            vals = [clean_space(c.text) for c in row.cells]
            if any(vals):
                parts.append(" | ".join(vals))
    return "\n".join(parts)


def _build_gemini_file_parts(files: list[tuple[str, bytes]]) -> list[types.Part]:
    parts: list[types.Part] = []

    def handle(name: str, content: bytes):
        low = name.lower()
        if low.endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(content)) as zf:
                for m in zf.namelist():
                    if m.endswith("/") or "syllabus" in m.lower():
                        continue
                    handle(m, zf.read(m))
        elif low.endswith(".pdf"):
            # Send PDF bytes directly so Gemini can read both text and scanned/image PDFs!
            parts.append(types.Part.from_bytes(data=content, mime_type="application/pdf"))
            parts.append(types.Part.from_text(text=f"[PDF filename: {name}]"))
        elif low.endswith((".xlsx", ".xlsm")):
            parts.append(types.Part.from_text(text=_excel_to_text(content, name)))
        elif low.endswith(".xls"):
            parts.append(types.Part.from_text(text=_xls_to_text(content, name)))
        elif low.endswith(".csv"):
            parts.append(
                types.Part.from_text(
                    text=f"=== CSV FILE: {name} ===\n" + content.decode("utf-8-sig", errors="replace")
                )
            )
        elif low.endswith(".docx"):
            parts.append(types.Part.from_text(text=_docx_to_text(content, name)))
        elif low.endswith(".doc"):
            docx_bytes = convert_doc_to_docx_bytes(content, name)
            parts.append(types.Part.from_text(text=_docx_to_text(docx_bytes, name)))

    for fname, raw in files:
        handle(fname, raw)
    return parts


def extract_questions_with_gemini(
    files: list[tuple[str, bytes]],
    api_key: Optional[str] = None,
    model_name: str = "gemini-3.5-flash-lite",
) -> tuple[QuestionBank, dict[str, int]]:
    content_parts = _build_gemini_file_parts(files)
    if not content_parts:
        raise ValueError("No readable Question Bank files were provided.")

    system_prompt = (
        "You are an expert academic examination question bank extractor. "
        "Extract ALL questions and answers strictly from the uploaded Question Bank content without inventing new questions. "
        "Classify every item accurately into: mcqs (with 4 options), fill_blanks (use '________' for blanks), "
        "match_pairs (true Column A to Column B pair), two_marks, three_marks, and five_marks. "
        "Skip True/False questions, syllabus metadata, page headers/footers, and empty rows. "
        "Strip original numbering prefixes (like '1.1', 'Q1.') from question stems and strip 'a)'/'b)' prefixes from MCQ options."
    )

    response = _generate_content_with_env_fallback(
        api_key,
        model_name,
        [
            types.Part.from_text(
                text="Extract all questions and answers from the attached Question Bank(s) into the structured schema."
            ),
            *content_parts,
        ],
        types.GenerateContentConfig(
            system_instruction=system_prompt,
            response_mime_type="application/json",
            response_schema=GeminiExtractedBank,
            temperature=0.1,
        ),
    )

    extracted: GeminiExtractedBank = response.parsed
    if extracted is None:
        extracted = GeminiExtractedBank.model_validate_json(response.text)

    raw_bank = QuestionBank(parse_notes=list(extracted.extraction_notes))
    for i, m in enumerate(extracted.mcqs, start=1):
        if clean_space(m.question):
            raw_bank.mcqs.append(_make_mcq(i, m.question, m.options, m.answer, "Gemini AI", topic=m.topic))
    for i, f in enumerate(extracted.fill_blanks, start=1):
        if clean_space(f.question):
            raw_bank.fill_blanks.append(_make_fib(i, f.question, f.answer, "Gemini AI", topic=f.topic))
    for i, mp in enumerate(extracted.match_pairs, start=1):
        if clean_space(mp.column_a) and clean_space(mp.column_b):
            raw_bank.match_pairs.append(_make_match(i, mp.column_a, mp.column_b, "Gemini AI", topic=mp.topic))
    for i, q2 in enumerate(extracted.two_marks, start=1):
        if clean_space(q2.question):
            raw_bank.two_marks.append(_make_desc(i, q2.question, 2, q2.answer, "Gemini AI", topic=q2.topic))
    for i, q3 in enumerate(extracted.three_marks, start=1):
        if clean_space(q3.question):
            raw_bank.three_marks.append(_make_desc(i, q3.question, 3, q3.answer, "Gemini AI", topic=q3.topic))
    for i, q5 in enumerate(extracted.five_marks, start=1):
        if clean_space(q5.question):
            raw_bank.five_marks.append(_make_desc(i, q5.question, 5, q5.answer, "Gemini AI", topic=q5.topic))

    dedup_counts: dict[str, int] = {}

    def dedup(items, key_fn, label: str):
        seen: set[str] = set()
        kept = []
        removed = 0
        for item in items:
            k = key_fn(item)
            if not k or k in seen:
                removed += 1
                continue
            seen.add(k)
            kept.append(item)
        dedup_counts[label] = removed
        return kept

    clean_bank = QuestionBank(
        mcqs=dedup(raw_bank.mcqs, lambda x: norm_key(x.question), "MCQ"),
        fill_blanks=dedup(raw_bank.fill_blanks, lambda x: norm_key(x.question), "Fill in the Blanks"),
        match_pairs=dedup(
            raw_bank.match_pairs,
            lambda x: norm_key(x.column_a) + "::" + norm_key(x.column_b),
            "Match the Following",
        ),
        two_marks=dedup(raw_bank.two_marks, lambda x: norm_key(x.question), "2-Mark Questions"),
        three_marks=dedup(raw_bank.three_marks, lambda x: norm_key(x.question), "3-Mark Questions"),
        five_marks=dedup(raw_bank.five_marks, lambda x: norm_key(x.question), "5-Mark Questions"),
        parse_notes=raw_bank.parse_notes,
    )
    return clean_bank, dedup_counts


def _format_bank_for_prompt(bank: QuestionBank, rng: Optional[random.Random] = None) -> str:
    lines: list[str] = []
    rnd = rng or random.Random()

    def sample_stratified_shuffled(items: list, per_set: int, limit: int) -> list[tuple[object, str]]:
        if not items:
            return []
        strata = _assign_syllabus_strata(items, per_set)
        buckets: dict[str, list[tuple[object, str]]] = {}
        for item, st in zip(items, strata):
            label = getattr(item, "topic", "") or st
            buckets.setdefault(st, []).append((item, label))
        bucket_keys = list(buckets.keys())
        for k in bucket_keys:
            rnd.shuffle(buckets[k])
        rnd.shuffle(bucket_keys)

        selected: list[tuple[object, str]] = []
        while len(selected) < limit and any(buckets[k] for k in bucket_keys):
            for k in bucket_keys:
                if buckets[k]:
                    selected.append(buckets[k].pop())
                    if len(selected) >= limit:
                        break
        rnd.shuffle(selected)
        return selected

    lines.append("=== MCQS (Select 15 per set across ALL units/parts) ===")
    for m, lbl in sample_stratified_shuffled(bank.mcqs, 15, 90):
        opts = " | ".join(f"{chr(97+i)}) {o}" for i, o in enumerate(m.options[:4]))  # type: ignore[attr-defined]
        lines.append(f"[{m.id}] ({lbl}) Q: {m.question[:170]} || Opts: {opts[:170]} || Ans: {m.answer or '?'}")  # type: ignore[attr-defined]

    lines.append("\n=== FILL IN THE BLANKS (Select 5 per set across ALL units/parts) ===")
    for f, lbl in sample_stratified_shuffled(bank.fill_blanks, 5, 45):
        lines.append(f"[{f.id}] ({lbl}) Q: {f.question[:170]} || Ans: {f.answer or '?'}")  # type: ignore[attr-defined]

    lines.append("\n=== MATCH THE FOLLOWING (Select 5 unambiguous pairs per set across ALL units/parts) ===")
    match_candidates = [
        mp
        for mp in bank.match_pairs
        if mp.column_a.strip()
        and mp.column_b.strip()
        and not any("flagged" in w.lower() for w in mp.warnings)
    ] or bank.match_pairs
    for mp, lbl in sample_stratified_shuffled(match_candidates, 5, 45):
        lines.append(f"[{mp.id}] ({lbl}) A: {mp.column_a[:95]} <-> B: {mp.column_b[:95]}")  # type: ignore[attr-defined]

    lines.append("\n=== 2-MARK QUESTIONS (Select 12 per set across ALL units/parts) ===")
    for q, lbl in sample_stratified_shuffled(bank.two_marks, 12, 72):
        lines.append(f"[{q.id}] ({lbl}) {q.question[:170]}")  # type: ignore[attr-defined]

    lines.append("\n=== 3-MARK QUESTIONS (Select 6 per set across ALL units/parts) ===")
    for q, lbl in sample_stratified_shuffled(bank.three_marks, 6, 40):
        lines.append(f"[{q.id}] ({lbl}) {q.question[:170]}")  # type: ignore[attr-defined]

    lines.append("\n=== 5-MARK QUESTIONS (Select 2 per set across different halves/units) ===")
    for q, lbl in sample_stratified_shuffled(bank.five_marks, 2, 20):
        lines.append(f"[{q.id}] ({lbl}) {q.question[:170]}")  # type: ignore[attr-defined]

    return "\n".join(lines)


def _resolve_picked_ids(
    picked_ids: list[str],
    pool: list,
    required: int,
    fallback_sets: tuple[list, list, list],
    set_index: int,
):
    by_id = {item.id: item for item in pool}
    chosen = []
    seen_ids: set[str] = set()

    for qid in picked_ids:
        if qid in by_id and qid not in seen_ids:
            chosen.append(by_id[qid])
            seen_ids.add(qid)
            if len(chosen) == required:
                return chosen

    # Backfill from deterministic fallback if Gemini returned fewer or duplicate IDs
    for item in fallback_sets[set_index]:
        if item.id not in seen_ids:
            chosen.append(item)
            seen_ids.add(item.id)
            if len(chosen) == required:
                return chosen

    for item in pool:
        if item.id not in seen_ids:
            chosen.append(item)
            seen_ids.add(item.id)
            if len(chosen) == required:
                return chosen

    return chosen


def cross_check_bank_with_ai(
    bank: QuestionBank,
    api_key: Optional[str] = None,
    model_name: str = "gemini-3.5-flash-lite",
) -> tuple[QuestionBank, list[str]]:
    """
    Cross-check Match the Following pairs (resolving pre-shuffled Word blocks and verifying/fixing
    missing or mismatched Column B answers) and unverified MCQs via Gemini before preparing sets.
    """
    verified_bank = bank.model_copy(deep=True)
    unverified_mcqs = [
        m
        for m in verified_bank.mcqs
        if len(m.options) == 4 and (m.answer_letter is None or not clean_space(m.answer))
    ]
    if not verified_bank.match_pairs and not unverified_mcqs:
        return verified_bank, []

    pre_groups: dict[str, list[MatchPair]] = {}
    direct_items: list[MatchPair] = []
    for mp in verified_bank.match_pairs:
        if mp.is_pre_shuffled and mp.group_id:
            pre_groups.setdefault(mp.group_id, []).append(mp)
        else:
            direct_items.append(mp)

    # Build small, fast prompt batches so Gemini finishes quickly without hitting 504 DEADLINE_EXCEEDED
    batch_prompts: list[str] = []

    pre_group_list = list(pre_groups.items())
    for i in range(0, len(pre_group_list), 2):
        lines = ["=== MATCH THE FOLLOWING ITEMS TO VERIFY (PRE-SHUFFLED BLOCKS) ==="]
        for gid, grp in pre_group_list[i : i + 2]:
            opts_pool = [clean_space(g.column_b) for g in grp if clean_space(g.column_b)]
            lines.append(f"\n[Pre-Shuffled Word Block {gid}]")
            for g in grp:
                lines.append(f"  [{g.id}] Column A: {g.column_a}")
            lines.append(f"Available shuffled Column B options in this block: {opts_pool}")
        batch_prompts.append("\n".join(lines))

    for i in range(0, len(direct_items), 20):
        chunk = direct_items[i : i + 20]
        lines = ["=== DIRECT MATCH PAIRS TO VERIFY (Column A -> Bank Column B) ==="]
        for mp in chunk:
            lines.append(f"[{mp.id}] A: {mp.column_a} || Bank B: {mp.column_b}")
        batch_prompts.append("\n".join(lines))

    for i in range(0, len(unverified_mcqs), 15):
        chunk = unverified_mcqs[i : i + 15]
        lines = ["=== MCQS NEEDING ANSWER CROSS-CHECK ==="]
        for m in chunk:
            opts = " | ".join(f"{chr(97+j)}) {o}" for j, o in enumerate(m.options[:4]))
            lines.append(f"[{m.id}] Q: {m.question[:180]} || {opts} || BankAns: {m.answer or '(missing)'}")
        batch_prompts.append("\n".join(lines))

    system_prompt = (
        "You are an academic subject-matter reviewer verifying a Question Bank BEFORE exam papers are prepared.\n"
        "For Match the Following items:\n"
        "1. In Pre-Shuffled Word Blocks, determine which option in 'Available shuffled Column B options' "
        "truly answers each Column A prompt, and return that exact option text in `verified_column_b`.\n"
        "2. If none of the options in a block is valid for that item, set `option_available_in_bank = false`, "
        "provide the accurate short Column B answer in `verified_column_b`, and explain briefly in `issue_note`.\n"
        "3. In Direct Pairs, verify `Bank B` accurately answers `A`. When `Bank B` is ALREADY valid, set "
        "`is_valid = true`, `option_available_in_bank = true`, and leave `verified_column_b` and `issue_note` empty to keep output compact. "
        "ONLY fill `verified_column_b` and set `option_available_in_bank = false` if `Bank B` is empty, swapped, truncated, or factually wrong.\n"
        "4. Strip any leading 'a)' / 'A.' option letters from `verified_column_b`.\n"
        "For MCQs needing answer cross-check, return the matching `answer_letter` (a, b, c, or d)."
    )

    def _run_batch(batch_text: str) -> GeminiBankCrossCheckResponse:
        resp = _generate_content_with_env_fallback(
            api_key,
            model_name,
            batch_text,
            types.GenerateContentConfig(
                system_instruction=system_prompt,
                response_mime_type="application/json",
                response_schema=GeminiBankCrossCheckResponse,
                temperature=0.1,
            ),
        )
        parsed_resp = resp.parsed
        if parsed_resp is None:
            parsed_resp = GeminiBankCrossCheckResponse.model_validate_json(resp.text)
        return parsed_resp

    batch_responses: list[GeminiBankCrossCheckResponse] = []
    if len(batch_prompts) == 1:
        batch_responses.append(_run_batch(batch_prompts[0]))
    else:
        with concurrent.futures.ThreadPoolExecutor(max_workers=min(4, len(batch_prompts))) as executor:
            futures = [executor.submit(_run_batch, bp) for bp in batch_prompts]
            for fut in futures:
                batch_responses.append(fut.result())

    match_by_id = {mp.id: mp for mp in verified_bank.match_pairs}
    processed_match_ids: set[str] = set()
    preshuffled_resolved = 0
    repaired_count = 0
    flagged_count = 0
    verified_direct = 0
    summary_notes_all: list[str] = []

    mcq_by_id = {m.id: m for m in verified_bank.mcqs}
    processed_mcq_ids: set[str] = set()
    mcq_fixed = 0

    for parsed in batch_responses:
        summary_notes_all.extend(parsed.summary_notes)
        for item in parsed.match_results:
            if item.id in processed_match_ids:
                continue
            mp = match_by_id.get(item.id)
            if mp is None:
                continue
            processed_match_ids.add(item.id)
            cleaned_b = _LEADING_ALPHA_RE.sub("", clean_space(item.verified_column_b)).strip()
            was_pre = mp.is_pre_shuffled
            effective_b = cleaned_b if cleaned_b else ("" if was_pre else clean_space(mp.column_b))
            if item.is_valid and effective_b:
                mp.column_b = effective_b
                mp.is_pre_shuffled = False
                mp.group_id = ""
                mp.warnings = []
                if was_pre:
                    preshuffled_resolved += 1
                elif not item.option_available_in_bank:
                    repaired_count += 1
                else:
                    verified_direct += 1
            else:
                flagged_count += 1
                note = clean_space(item.issue_note) or "No valid matching Column B option found."
                if not any("flagged" in w.lower() for w in mp.warnings):
                    mp.warnings.append(f"AI Cross-Check flagged: {note}")

        for m_res in parsed.mcq_results:
            if m_res.id in processed_mcq_ids:
                continue
            mcq = mcq_by_id.get(m_res.id)
            if mcq is None:
                continue
            processed_mcq_ids.add(m_res.id)
            if m_res.answer_letter and m_res.answer_letter in ("a", "b", "c", "d"):
                resolved_ans, resolved_ltr, warns = resolve_mcq_answer(mcq.options, m_res.answer_letter)
                if resolved_ltr:
                    mcq.answer_letter = resolved_ltr  # type: ignore[assignment]
                    mcq.answer = resolved_ans
                    mcq.warnings = warns
                    mcq_fixed += 1

    # Deduplicate verified Match pairs whose (Column A, Column B) matched after un-shuffling
    deduped_matches: list[MatchPair] = []
    seen_match_keys: set[str] = set()
    for mp in verified_bank.match_pairs:
        if mp.is_pre_shuffled:
            deduped_matches.append(mp)
            continue
        mk = f"{norm_key(mp.column_a)}::{norm_key(mp.column_b)}"
        if mk not in seen_match_keys:
            seen_match_keys.add(mk)
            deduped_matches.append(mp)
    verified_bank.match_pairs = deduped_matches
    verified_bank.metadata["_ai_checked"] = "1"

    notes: list[str] = []
    if verified_bank.match_pairs:
        parts = []
        if preshuffled_resolved:
            parts.append(f"resolved {preshuffled_resolved} pre-shuffled Word Match item(s) to true answers")
        if verified_direct:
            parts.append(f"verified {verified_direct} direct Match pair(s)")
        if repaired_count:
            parts.append(f"repaired {repaired_count} missing/mismatched Column B option(s)")
        if flagged_count:
            parts.append(f"flagged {flagged_count} ambiguous pair(s)")
        if parts:
            notes.append("AI Match Cross-Check before generation: " + "; ".join(parts) + ".")
    if mcq_fixed:
        notes.append(f"AI MCQ Cross-Check resolved correct option letters for {mcq_fixed} MCQ(s).")
    for sn in summary_notes_all[:3]:
        if clean_space(sn) and clean_space(sn) not in notes:
            notes.append(clean_space(sn))

    return verified_bank, notes


def generate_sets_with_gemini(
    bank: QuestionBank,
    api_key: Optional[str] = None,
    model_name: str = "gemini-3.5-flash-lite",
    seed: Optional[int] = None,
) -> tuple[list[GeneratedSet], list[str]]:
    system_prompt = (
        "Role: You are an academic examination setter.\n"
        "Task: Select questions for 3 sets of Question Papers (Set A, Set B, and Set C) "
        "using strictly the question IDs from the provided Question Bank.\n"
        "Required counts PER SET:\n"
        "- mcq_ids: 15 distinct MCQs\n"
        "- fill_blank_ids: 5 distinct Fill in the Blanks\n"
        "- match_pair_ids: 5 distinct, unambiguous Match the Following pairs (avoid pairs with duplicate/ambiguous Column B values in the same set)\n"
        "- two_mark_ids: 12 distinct 2-mark questions\n"
        "- three_mark_ids: 6 distinct 3-mark questions\n"
        "- five_mark_ids: 2 distinct 5-mark questions\n"
        "Quality & Verification Rules:\n"
        "- Eliminate question repetition across Set A, Set B, and Set C whenever enough unique questions exist; if a pool is smaller than 3x the per-set count, minimize and balance overlap.\n"
        "- FULL SYLLABUS COVERAGE: In EACH set (Set A, Set B, and Set C), spread questions evenly across ALL units/chapters/syllabus parts shown in parentheses so every set covers the entire syllabus.\n"
        "- RESHUFFLE FRESHLY: Pick a varied random selection and question ordering on every generation rather than reusing sequential runs.\n"
        "- Cross-check all selected MCQ options against their answers and report any data quality observations in quality_notes."
    )

    rng = random.Random(seed)
    nonce = rng.randint(100000, 999999)
    bank_prompt = _format_bank_for_prompt(bank, rng=rng)
    response = _generate_content_with_env_fallback(
        api_key,
        model_name,
        f"Generation shuffle nonce: {nonce}\nSelect Set A, Set B, and Set C covering the entire syllabus from this Question Bank:\n\n{bank_prompt}",
        types.GenerateContentConfig(
            system_instruction=system_prompt,
            response_mime_type="application/json",
            response_schema=GeminiThreeSetsResponse,
            temperature=0.7,
        ),
    )

    parsed: GeminiThreeSetsResponse = response.parsed
    if parsed is None:
        parsed = GeminiThreeSetsResponse.model_validate_json(response.text)

    valid_mcqs = [m for m in bank.mcqs if len(m.options) == 4]
    mcq_pool = valid_mcqs if len(valid_mcqs) >= 15 else bank.mcqs

    fb_mcq = _distribute_across_sets(mcq_pool, 15, rng)
    fb_fib = _distribute_across_sets(bank.fill_blanks, 5, rng)
    fb_match = _pick_unambiguous_match_sets(bank.match_pairs, 5, rng)
    fb_2m = _distribute_across_sets(bank.two_marks, 12, rng)
    fb_3m = _distribute_across_sets(bank.three_marks, 6, rng)
    fb_5m = _distribute_across_sets(bank.five_marks, 2, rng)

    selections = [parsed.set_a, parsed.set_b, parsed.set_c]
    set_names = ["Set A", "Set B", "Set C"]
    generated: list[GeneratedSet] = []

    for idx, sel in enumerate(selections):
        mcqs = _resolve_picked_ids(sel.mcq_ids, mcq_pool, 15, fb_mcq, idx)
        fibs = _resolve_picked_ids(sel.fill_blank_ids, bank.fill_blanks, 5, fb_fib, idx)
        matches = _resolve_picked_ids(sel.match_pair_ids, bank.match_pairs, 5, fb_match, idx)
        # Never mix items across unverified pre-shuffled Word blocks or pick empty/incomplete Match rows
        if (
            any(not m.column_a.strip() or not m.column_b.strip() for m in matches)
            or (
                all(m.is_pre_shuffled for m in fb_match[idx])
                and (
                    not all(m.is_pre_shuffled for m in matches)
                    or len({m.group_id for m in matches}) > 1
                )
            )
        ):
            matches = list(fb_match[idx])
        for lst in (mcqs, fibs, twos := _resolve_picked_ids(sel.two_mark_ids, bank.two_marks, 12, fb_2m, idx), threes := _resolve_picked_ids(sel.three_mark_ids, bank.three_marks, 6, fb_3m, idx), fives := _resolve_picked_ids(sel.five_mark_ids, bank.five_marks, 2, fb_5m, idx)):
            rng.shuffle(lst)
        if not all(m.is_pre_shuffled for m in matches):
            rng.shuffle(matches)

        generated.append(
            GeneratedSet(
                set_name=set_names[idx],
                mcqs=mcqs,
                fill_blanks=fibs,
                match_items=_build_match_items(matches, rng),
                two_marks=twos,
                three_marks=threes,
                five_marks=fives,
            )
        )

    return generated, list(parsed.quality_notes)
