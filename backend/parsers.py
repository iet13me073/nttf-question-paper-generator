from __future__ import annotations

import csv
import io
import os
import re
import subprocess
import tempfile
import zipfile
from typing import Optional

import openpyxl
import xlrd
from docx import Document
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from pypdf import PdfReader

from backend.models import (
    DescriptiveQuestion,
    FillBlankQuestion,
    MCQQuestion,
    MatchPair,
    QuestionBank,
)

# Regex patterns for cleaning and extraction
_LEADING_QNUM_RE = re.compile(
    r"^\s*(?:Q(?:uestion)?\s*\.?\s*)?(?:\d+\.\d+\s*[\.\):\-]?|\(\d+\)\s*[\.\):\-]?|\d+\s*[\.\):\-])\s*",
    re.IGNORECASE,
)
_LEADING_ALPHA_RE = re.compile(r"^\s*(?:\([A-Ea-e]\)|[A-Ea-e][\.\)])\s*")
_OPT_PREFIX_CHECK_RE = re.compile(
    r"^\s*(?:\([a-dA-D]\)|[a-dA-D][\.\)])\s+(?!(?:or|and|&)\s*\()"
    , re.IGNORECASE,
)
_BLANK_RE = re.compile(
    r"(?:¬+_*|_+¬+|`|_{2,}|\[blank\]|\(\s*blank\s*\)|\.{4,}|\u2026+|-{5,})",
    re.IGNORECASE,
)
_MULTI_SPACE_BLANK_RE = re.compile(r"(?<=[A-Za-z0-9,]) {6,}(?=[A-Za-z0-9.?])")
_ANS_INLINE_RE = re.compile(
    r"\s*[\(\[]?\s*(?:ans(?:wer)?|key|correct)\s*[:=\-]\s*([^\)\]]+?)\s*[\)\]]?\s*$",
    re.IGNORECASE,
)
_ANS_LINE_RE = re.compile(
    r"^\s*(?:ans(?:wer)?|correct\s*answer|key)\s*[:=\-]\s*(.+?)\s*$",
    re.IGNORECASE,
)
_NOISE_LINE_RE = re.compile(
    r"^(?:"
    r"nettur technical training foundation|"
    r"diploma in manufacturing technology|"
    r"[ivx]+\s+semester\s+question\s+bank|"
    r"subject(?:\s*name)?\s*:|"
    r"subject\s*code\s*:|"
    r"roll\s*no\.?|"
    r"page\s*\d+(?:\s*of\s*\d+)?|"
    r"\*+\s*all\s+the\s+best\s*\*+|"
    r"ip\s+rings\s+ltd\.?|"
    r"column\s*a\s+column\s*b|"
    r"i\s+ii"
    r")\b",
    re.IGNORECASE,
)


def clean_space(text: str) -> str:
    return " ".join(str(text or "").replace("\xa0", " ").split()).strip()


def strip_question_number(text: str) -> str:
    cleaned = clean_space(text)
    cleaned = _LEADING_QNUM_RE.sub("", cleaned)
    cleaned = re.sub(r"\s*\(\s*\)\s*$", "", cleaned)
    return cleaned.strip()


def normalize_blanks(text: str, allow_space_blanks: bool = True) -> str:
    t = str(text or "").replace("\xa0", " ")
    if allow_space_blanks:
        if "\t" not in t:
            t = _MULTI_SPACE_BLANK_RE.sub(" ________ ", t)
        else:
            # Handle tab-as-blank like "substitute for\t." or "is\t used"
            t = re.sub(r"(?<=[A-Za-z0-9,])\t+(?=[A-Za-z0-9.?])", " ________ ", t)
    t = _BLANK_RE.sub("________", t)
    return clean_space(t)


def norm_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(text or "").lower())


def clean_header(val: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(val or "").replace("\xa0", " ").lower())


def parse_inline_options(text: str, allow_missing_a: bool = False) -> tuple[str, list[str]]:
    """
    If `text` contains inline options like `a) Foo  b) Bar  c) Baz  d) Qux`,
    split and return `(question_stem, [opt_a, opt_b, opt_c, opt_d])`.
    Also handles missing punctuation like `c int main;` when `a.`, `b.`, `d.` are present.
    """
    matches = list(
        re.finditer(
            r"(?:^|\s)(?:\(([a-dA-D])\)|([a-dA-D])[\.\)])\s*",
            text,
        )
    )
    if len(matches) >= 4:
        letters = [(m.group(1) or m.group(2)).lower() for m in matches]
        for start_idx in range(len(letters) - 3):
            window = letters[start_idx : start_idx + 4]
            if window == ["a", "b", "c", "d"] or (
                window[0] == "a" and window[3] == "d" and len(set(window)) >= 3
            ):
                selected = matches[start_idx : start_idx + 4]
                stem = text[: selected[0].start()].strip()
                opts: list[str] = []
                for i in range(4):
                    seg_start = selected[i].end()
                    seg_end = selected[i + 1].start() if i < 3 else len(text)
                    opts.append(clean_space(text[seg_start:seg_end]))
                return stem, opts

    # Handle 3 markers: a, b, d (missing punctuation on 'c ', e.g. 'A. int a; B. int lion; c int main; d. None')
    if len(matches) == 3:
        letters = [(m.group(1) or m.group(2)).lower() for m in matches]
        if letters == ["a", "b", "d"]:
            between_bd = text[matches[1].end() : matches[2].start()]
            m_c = re.search(r"\s+([cC])\s+", between_bd)
            if m_c:
                stem = text[: matches[0].start()].strip()
                opt_a = clean_space(text[matches[0].end() : matches[1].start()])
                opt_b = clean_space(between_bd[: m_c.start()])
                opt_c = clean_space(between_bd[m_c.end() :])
                opt_d = clean_space(text[matches[2].end() :])
                return stem, [opt_a, opt_b, opt_c, opt_d]
        if allow_missing_a and letters == ["b", "c", "d"] and matches[0].start() > 0:
            opt_a = clean_space(text[: matches[0].start()])
            opt_b = clean_space(text[matches[0].end() : matches[1].start()])
            opt_c = clean_space(text[matches[1].end() : matches[2].start()])
            opt_d = clean_space(text[matches[2].end() :])
            if opt_a:
                return "", [opt_a, opt_b, opt_c, opt_d]

    return text, []


def resolve_mcq_answer(
    options: list[str], raw_answer: str
) -> tuple[str, Optional[str], list[str]]:
    warnings: list[str] = []
    cleaned_opts = [clean_space(o) for o in options if clean_space(o)]
    if len(cleaned_opts) != 4:
        warnings.append(f"Expected 4 options, found {len(cleaned_opts)}.")
    if len({o.lower() for o in cleaned_opts}) < len(cleaned_opts):
        warnings.append("Duplicate MCQ options detected.")

    ans = clean_space(raw_answer)
    if not ans:
        warnings.append("Missing correct answer.")
        return "", None, warnings

    # Patterns: "A", "b)", "(C)", "1", "2", "Choice 1", "Option B", "1-(A)", "10-(D)"
    idx_map = {"a": 0, "b": 1, "c": 2, "d": 3, "1": 0, "2": 1, "3": 2, "4": 3}

    m_numbered_letter = re.fullmatch(r"\d+\s*[-:]\s*\(?([a-dA-D])\)?", ans)
    if m_numbered_letter and len(cleaned_opts) == 4:
        idx = idx_map[m_numbered_letter.group(1).lower()]
        return cleaned_opts[idx], ["a", "b", "c", "d"][idx], warnings

    letter_match = re.fullmatch(
        r"(?:option|choice)?\s*\(?([a-dA-D1-4])\)?[\.\)]?", ans, re.IGNORECASE
    )
    if letter_match and len(cleaned_opts) == 4:
        idx = idx_map[letter_match.group(1).lower()]
        return cleaned_opts[idx], ["a", "b", "c", "d"][idx], warnings

    # Strip leading letter like "b) Paris" or "A) 5" and compare text
    ans_stripped = _LEADING_ALPHA_RE.sub("", ans).strip()
    for idx, opt in enumerate(cleaned_opts):
        opt_stripped = _LEADING_ALPHA_RE.sub("", opt).strip()
        if (
            ans.lower() == opt.lower()
            or ans_stripped.lower() == opt_stripped.lower()
            or norm_key(ans_stripped) == norm_key(opt_stripped)
        ):
            return opt, ["a", "b", "c", "d"][idx], warnings

    # Last fallback: if answer starts with "A) ..." and letter matches option A
    m_lead = re.match(r"^\(?([a-dA-D])\)?[\.\)]\s+", ans)
    if m_lead and len(cleaned_opts) == 4:
        idx = idx_map[m_lead.group(1).lower()]
        return cleaned_opts[idx], ["a", "b", "c", "d"][idx], warnings

    warnings.append(f"Answer '{ans}' does not match any of the 4 options.")
    return ans, None, warnings


def detect_sheet_category(sheet_name: str) -> Optional[str]:
    low = clean_space(sheet_name).lower()
    if not low:
        return None
    if any(k in low for k in ("true or false", "true false", "true and false", "truefalse", "t/f")):
        return "skip"
    if any(k in low for k in ("mcq", "mcqs", "objective", "multiple choice", "choose the correct", "choose the best")):
        return "mcq"
    if any(
        k in low
        for k in (
            "fill in the blank",
            "fill in blank",
            "fill the blank",
            "fill the black",
            "feel in the blank",
        )
    ) or re.search(r"\b(?:fib|blanks)\b", low):
        return "fib"
    if any(k in low for k in ("match the following", "match following", "match type", "mfb")) or re.search(
        r"\bmatch\b", low
    ):
        return "match"

    has_2 = bool(re.search(r"(?:\b2\s*(?:-|&|and)?\s*marks?\b|\btwo\s*marks?\b|\b2m\b|\bpart\s*b\s*\(?2\)?)", low))
    has_3 = bool(re.search(r"(?:\b3\s*(?:-|&|and)?\s*marks?\b|\bthree\s*marks?\b|\b3m\b|\bpart\s*b\s*\(?3\)?)", low))
    has_5 = bool(re.search(r"(?:\b5\s*(?:-|&|and)?\s*marks?\b|\bfive\s*marks?\b|\b5m\b|\bpart\s*b\s*\(?5\)?)", low))
    if sum((has_2, has_3, has_5)) > 1 or re.search(r"\b(?:3\s*&\s*5|2\s*&\s*3|2\s*&\s*5)\s*marks?\b", low):
        return "partb"
    if has_2 or re.search(r"\b2\s*marks?\b|\btwo\s*marks?\b|\b2m\b|\bpart\s*b\s*\(?2\)?", low):
        return "2m"
    if has_3 or re.search(r"\b3\s*marks?\b|\bthree\s*marks?\b|\b3m\b|\bpart\s*b\s*\(?3\)?", low):
        return "3m"
    if has_5 or re.search(r"\b5\s*marks?\b|\bfive\s*marks?\b|\b5m\b|\bpart\s*b\s*\(?5\)?", low):
        return "5m"
    if "part b" in low:
        return "partb"
    return None


def detect_section_heading(line: str, current_part: str = "") -> Optional[str]:
    """Strict section heading detection for Word/PDF documents."""
    low = clean_space(line).lower()
    if not low or len(low) > 120:
        return None
    if any(k in low for k in ("true or false", "true and false")):
        return "skip"
    if any(k in low for k in ("choose the correct", "choose the best", "multiple choice", "objective")):
        return "mcq"
    if re.search(r"\bmcq(?:s)?\b", low):
        return "mcq"
    if any(k in low for k in ("fill in the blank", "fill the blank", "fill in blanks")):
        return "fib"
    if any(k in low for k in ("match the following", "match following")):
        return "match"
    if any(k in low for k in ("two mark", "2 mark", "2-mark", "answer any ten")):
        return "2m"
    if any(k in low for k in ("three mark", "3 mark", "3-mark", "answer any five")):
        return "3m"
    if any(k in low for k in ("five mark", "fivee mark", "5 mark", "5-mark")):
        return "5m"
    if current_part == "B":
        if re.match(r"^1\.0\s*answer\b", low):
            return "2m"
        if re.match(r"^2\.0\s*answer\b", low):
            return "3m"
        if re.match(r"^(?:3\.0\s*)?answer\s+the\s+following\b", low):
            return "5m"
    return None


def detect_type_cell(val: str) -> Optional[str]:
    low = clean_space(val).lower()
    if not low:
        return None
    if any(k in low for k in ("true", "t/f")):
        return "skip"
    if any(k in low for k in ("mcq", "objective", "multiple")):
        return "mcq"
    if any(k in low for k in ("fib", "fill", "blank")):
        return "fib"
    if "match" in low or low == "mfb":
        return "match"
    if re.search(r"\b2\b|two\s*mark|2m", low):
        return "2m"
    if re.search(r"\b3\b|three\s*mark|3m", low):
        return "3m"
    if re.search(r"\b5\b|five\s*mark|5m", low):
        return "5m"
    return None


def _make_mcq(
    idx: int, question: str, options: list[str], answer: str, source_file: str, topic: str = ""
) -> MCQQuestion:
    q_text = normalize_blanks(strip_question_number(question), allow_space_blanks=True)
    if not options:
        q_text, extracted_opts = parse_inline_options(q_text)
        options = extracted_opts
    cleaned_opts = [
        _LEADING_ALPHA_RE.sub("", clean_space(o)).strip()
        if _OPT_PREFIX_CHECK_RE.match(clean_space(o))
        else clean_space(o)
        for o in options
    ]
    resolved_ans, ans_letter, warnings = resolve_mcq_answer(cleaned_opts, answer)
    return MCQQuestion(
        id=f"mcq-{idx}",
        question=q_text,
        options=cleaned_opts,
        answer=resolved_ans,
        answer_letter=ans_letter,  # type: ignore[arg-type]
        topic=clean_space(topic),
        source_file=source_file,
        warnings=warnings,
    )


def _make_fib(
    idx: int, question: str, answer: str, source_file: str, topic: str = ""
) -> FillBlankQuestion:
    q_text = normalize_blanks(strip_question_number(question), allow_space_blanks=True)
    warnings: list[str] = []
    if "________" not in q_text:
        warnings.append("No blank placeholder ('________') detected in question.")
    ans = clean_space(answer)
    if not ans:
        warnings.append("Missing answer.")
    return FillBlankQuestion(
        id=f"fib-{idx}",
        question=q_text,
        answer=ans,
        topic=clean_space(topic),
        source_file=source_file,
        warnings=warnings,
    )


def _make_match(
    idx: int,
    col_a: str,
    col_b: str,
    source_file: str,
    is_pre_shuffled: bool = False,
    group_id: str = "",
    topic: str = "",
) -> MatchPair:
    a_clean = strip_question_number(col_a)
    b_clean = _LEADING_ALPHA_RE.sub("", clean_space(col_b)).strip()
    warnings: list[str] = []
    if not a_clean or not b_clean:
        warnings.append("Incomplete match pair (Column A or Column B is empty).")
    return MatchPair(
        id=f"match-{idx}",
        column_a=a_clean,
        column_b=b_clean,
        is_pre_shuffled=is_pre_shuffled,
        group_id=group_id,
        topic=clean_space(topic),
        source_file=source_file,
        warnings=warnings,
    )


def _make_desc(
    idx: int, question: str, marks: int, answer: str, source_file: str, topic: str = ""
) -> DescriptiveQuestion:
    q_text = strip_question_number(question)
    return DescriptiveQuestion(
        id=f"{marks}m-{idx}",
        question=q_text,
        marks=marks,  # type: ignore[arg-type]
        answer=clean_space(answer),
        topic=clean_space(topic),
        source_file=source_file,
        warnings=[],
    )


def _format_unit_label(unit_no: str, unit_name: str, topic_name: str) -> str:
    u_no = clean_space(unit_no)
    u_name = clean_space(unit_name)
    t_name = clean_space(topic_name)

    prefix = ""
    if u_no:
        stripped = re.sub(
            r"^(?:ch(?:apter)?|unit|module|lesson)\.?\s*",
            "",
            u_no,
            flags=re.IGNORECASE,
        ).strip()
        stripped = re.sub(r"\.0+$", "", stripped)
        if re.fullmatch(r"\d+(?:\.\d+)?|[IVXLCDM]+", stripped, re.IGNORECASE):
            prefix = f"Ch {stripped.upper()}"
        else:
            prefix = u_no[:35]

    if prefix and u_name:
        return f"{prefix}: {u_name[:50]}"
    if prefix:
        return prefix
    if u_name:
        return u_name[:55]
    if t_name:
        return t_name[:55]
    return ""


# ---------------------------------------------------------------------------
# Tabular parser (shared by Excel .xlsx/.xls sheets & Word tables)
# ---------------------------------------------------------------------------

def _capture_metadata_line(line: str, bank: QuestionBank) -> None:
    cleaned = clean_space(line)
    if not cleaned:
        return
    m_subj = re.search(
        r"SUBJECT(?:\s*NAME)?\s*:\s*(.+?)(?=\s+SUBJECT\s*CODE\s*:|\s+PART[\s\-]*[AB]\b|$)",
        cleaned,
        re.IGNORECASE,
    )
    if m_subj and "subject" not in bank.metadata:
        val = clean_space(m_subj.group(1)).strip("-:")
        if val:
            bank.metadata["subject"] = val
    m_code = re.search(
        r"SUB?JECT\s*CODE\s*:\s*([A-Za-z0-9.\-]+)",
        cleaned,
        re.IGNORECASE,
    )
    if m_code and "subject_code" not in bank.metadata:
        bank.metadata["subject_code"] = m_code.group(1).strip()
    if re.match(r"^(?:DIPLOMA|POST\s+DIPLOMA)\s+IN\s+.+$", cleaned, re.IGNORECASE) and "course" not in bank.metadata:
        bank.metadata["course"] = cleaned.upper()
    m_sem = re.search(r"\b([IVX]+\s+SEMESTER)\b", cleaned, re.IGNORECASE)
    if m_sem and "semester" not in bank.metadata:
        bank.metadata["semester"] = m_sem.group(1).upper()


def _capture_metadata_from_filename(filename: str, bank: QuestionBank) -> None:
    stem = os.path.splitext(os.path.basename(filename))[0]
    m_code = re.search(r"\b([A-Z]{2,6}\d{3,4}[A-Z]?)\b", stem, re.IGNORECASE)
    if m_code and "subject_code" not in bank.metadata:
        bank.metadata["subject_code"] = m_code.group(1).upper()


def _map_headers(
    row_vals: list[str],
    sheet_hint: Optional[str] = None,
    next_row: Optional[list[str]] = None,
) -> dict[str, int]:
    col_map: dict[str, int] = {}
    cleaned = [clean_header(v) for v in row_vals]

    for idx, h in enumerate(cleaned):
        if not h:
            continue
        # Note: Do NOT map "category" to type — in NTTF/NAPS sheets, "Category" is difficulty (A/B/C)!
        if h in ("type", "questiontype", "qtype", "section", "part") and "type" not in col_map:
            col_map["type"] = idx
        elif h in ("marks", "mark", "points", "score") and "marks" not in col_map:
            col_map["marks"] = idx
        elif h in ("2", "3", "5") and "question" in col_map and "marks" not in col_map:
            # Handle header typo where first question's mark ('2') was typed into Marks header cell
            col_map["marks"] = idx
        elif h in ("question", "questiontext", "q", "prompt", "statement", "questions") and "question" not in col_map:
            col_map["question"] = idx
        elif h.startswith("columna") or h in ("cola", "left", "term", "itema", "matcha", "column1", "seta", "aquestions", "aquestion", "columni"):
            if "col_a" not in col_map:
                col_map["col_a"] = idx
        elif h.startswith("columnb") or h in ("colb", "right", "definition", "itemb", "matchb", "column2", "setb", "banswers", "banswer", "columnii"):
            if "col_b" not in col_map:
                col_map["col_b"] = idx
        elif h in ("matchthefollowing",) and "col_a" not in col_map:
            col_map["col_a"] = idx
        elif h in ("optiona", "opta", "choicea", "choice1", "opt1", "option1") and "opt_a" not in col_map:
            col_map["opt_a"] = idx
        elif h in ("optionb", "optb", "choiceb", "choice2", "opt2", "option2"):
            if "opt_b" not in col_map:
                col_map["opt_b"] = idx
            elif "opt_a" not in col_map and col_map["opt_b"] == idx - 1:
                # Handle typo like ['Choice-2', 'Choice 2', 'Choice 3', 'Choice 4']
                col_map["opt_a"] = col_map["opt_b"]
                col_map["opt_b"] = idx
        elif h in ("optionc", "optc", "choicec", "choice3", "opt3", "option3") and "opt_c" not in col_map:
            col_map["opt_c"] = idx
        elif h in ("optiond", "optd", "choiced", "choice4", "opt4", "option4") and "opt_d" not in col_map:
            col_map["opt_d"] = idx
        elif h in ("options", "choices") and "options" not in col_map:
            col_map["options"] = idx
        elif h in ("key", "keyanswer", "keyanswers", "correctmatch", "correctanswer", "answerkey", "answerkeys") and "key" not in col_map:
            col_map["key"] = idx
        elif h in ("answer", "answers", "ans", "correct", "solution", "expectedanswerfrompdf", "correctedanswer") and "answer" not in col_map:
            col_map["answer"] = idx
        elif h in ("subject",) and "meta_subject" not in col_map:
            col_map["meta_subject"] = idx
        elif h in ("subjectcode", "sujectcode") and "meta_code" not in col_map:
            col_map["meta_code"] = idx
        elif h in ("course",) and "meta_course" not in col_map:
            col_map["meta_course"] = idx
        elif h in ("chapter", "chapters", "chapterno", "chaptersno", "unit", "unitno", "module", "moduleno") and "unit_no" not in col_map:
            col_map["unit_no"] = idx
        elif h in ("chaptername", "chaptersname", "unitname", "modulename") and "unit_name" not in col_map:
            col_map["unit_name"] = idx
        elif h in ("topic", "topicname", "subtopic") and "topic_name" not in col_map:
            col_map["topic_name"] = idx

    # Handle typo like ['Choice-2', 'Choice 2', 'Choice 3', 'Choice 4'] where opt_b was matched twice and opt_a is missing
    if "opt_b" in col_map and "opt_a" not in col_map:
        prev_idx = col_map["opt_b"] - 1
        if prev_idx >= 0 and ("choice" in cleaned[prev_idx] or "opt" in cleaned[prev_idx]):
            col_map["opt_a"] = prev_idx

    # Disambiguate standalone 'a', 'b', 'c', 'd' headers
    has_c_and_d = "c" in cleaned and "d" in cleaned
    if sheet_hint == "match" or (
        (("a" in cleaned and "b" in cleaned) or "col_a" in col_map)
        and not has_c_and_d
        and ("opt_c" not in col_map)
    ):
        if "a" in cleaned and "col_a" not in col_map:
            col_map["col_a"] = cleaned.index("a")
        if "b" in cleaned and "col_b" not in col_map:
            col_map["col_b"] = cleaned.index("b")
        if "col_a" in col_map and "col_b" not in col_map:
            # Handle header with ['A', 'KEY ANSWER'] or ['A', ''] (no 'B' header!)
            if "key" in col_map:
                col_map["col_b"] = col_map["key"]
            elif "answer" in col_map:
                col_map["col_b"] = col_map["answer"]
            else:
                next_col = col_map["col_a"] + 1
                if next_col < len(cleaned) and not cleaned[next_col]:
                    col_map["col_b"] = next_col
        if "col_a" not in col_map and "question" in col_map:
            col_map["col_a"] = col_map["question"]
        if "col_b" not in col_map and "answer" in col_map:
            col_map["col_b"] = col_map["answer"]
    else:
        for letter, target in (("a", "opt_a"), ("b", "opt_b"), ("c", "opt_c"), ("d", "opt_d")):
            if letter in cleaned and target not in col_map:
                col_map[target] = cleaned.index(letter)

    # Handle sheets like ['Chapter', 'Chapter Name', 'Topic', '', ''] where Question & Answer headers are blank
    if "question" not in col_map and "col_a" not in col_map and any(
        h in cleaned for h in ("chapter", "chaptername", "topic", "topicname", "slno", "srno", "qustionno", "questionno")
    ):
        # Find last metadata column index
        meta_keys = {
            "chapter", "chaptername", "chapters", "chaptersname", "subtopic", "subtopicno",
            "topic", "topicname", "category", "slno", "srno", "sno", "qustionno", "questionno",
            "course", "semester", "subject", "subjectcode", "sujectcode",
        }
        last_meta = -1
        for idx, h in enumerate(cleaned):
            if h in meta_keys:
                last_meta = idx
        # Look for non-empty columns after last_meta in next_row
        candidate_cols: list[int] = []
        if next_row:
            for c_idx in range(last_meta + 1, len(next_row)):
                if clean_space(next_row[c_idx]) and not re.fullmatch(r"\d+(?:\.\d+)?", clean_space(next_row[c_idx])):
                    candidate_cols.append(c_idx)
        elif last_meta + 1 < len(cleaned):
            candidate_cols = [c_idx for c_idx in range(last_meta + 1, len(cleaned)) if not cleaned[c_idx]]
        if candidate_cols:
            if sheet_hint == "match" and len(candidate_cols) >= 2:
                col_map["col_a"] = candidate_cols[0]
                col_map["col_b"] = candidate_cols[1]
            else:
                col_map["question"] = candidate_cols[0]
                if len(candidate_cols) >= 2 and "answer" not in col_map:
                    col_map["answer"] = candidate_cols[1]

    # Unify answer fallback
    if "answer" not in col_map and "key" in col_map:
        col_map["answer"] = col_map["key"]

    return col_map


def _resolve_match_rows(
    raw_match_rows: list[tuple[str, str, str]],
    bank: QuestionBank,
    source_file: str,
    topics: Optional[list[str]] = None,
) -> None:
    """
    Resolve Match the Following rows supporting:
    1) Direct pair: (A, B) with empty/metadata key ('A', 'B', 'A-2', 'Match')
    2) Cross-referenced block: A='1. int A[10];', B='A. Syntax...', Key='1-C' or 'C'
    3) Explicit text answer in Key: A='Length', B='Kilogram', Key='Metre'
    """
    # Process in 5-row chunks when lettered prefixes exist on B
    letter_prefix_re = re.compile(r"^\s*\(?([a-eA-E])\)?[\.\)]\s*(.+)$")

    # Build chunk letter map for every 5 rows
    chunk_maps: list[dict[str, str]] = []
    for start in range(0, len(raw_match_rows), 5):
        cmap: dict[str, str] = {}
        for _, b_val, _ in raw_match_rows[start : start + 5]:
            m = letter_prefix_re.match(b_val)
            if m:
                cmap[m.group(1).lower()] = clean_space(m.group(2))
        chunk_maps.append(cmap)

    # Check if KEY ANSWER column actually holds a permutation of Column A (e.g., CP35604T: KEY ANSWER pairs with Column B!)
    a_norm_set = {norm_key(strip_question_number(a)) for a, _, _ in raw_match_rows if clean_space(a)}
    non_empty_keys = [
        clean_space(k)
        for _, _, k in raw_match_rows
        if clean_space(k) and not re.fullmatch(r"(?:\d+\s*[-:]\s*)?[A-Za-z](?:-\d+)?", clean_space(k))
    ]
    key_matches_a_count = sum(1 for k in non_empty_keys if norm_key(_LEADING_ALPHA_RE.sub("", k)) in a_norm_set)
    keys_pair_with_b = bool(non_empty_keys) and key_matches_a_count >= max(2, len(non_empty_keys) // 2)

    for idx, (a_val, b_val, key_val) in enumerate(raw_match_rows):
        a_clean = strip_question_number(a_val)
        # Handle packed "1) 1 kilometer (km)   a) 1000m" in column A when B already has answer
        m_packed_tail = re.match(r"^(.+?)\s+[a-eA-E][\.\)]\s+.*$", a_clean)
        if m_packed_tail and b_val:
            a_clean = clean_space(m_packed_tail.group(1))

        if not a_clean or b_val.lower() in (".not required", "not required"):
            continue

        cmap = chunk_maps[idx // 5] if (idx // 5) < len(chunk_maps) else {}
        b_stripped = _LEADING_ALPHA_RE.sub("", b_val).strip()
        resolved_b = b_stripped

        row_topic = topics[idx] if topics and idx < len(topics) else ""
        k = clean_space(key_val)
        if keys_pair_with_b and k:
            # KEY ANSWER identifies which Column A item matches this row's Column B!
            k_term = strip_question_number(_LEADING_ALPHA_RE.sub("", k).strip())
            if k_term and b_stripped:
                bank.match_pairs.append(
                    _make_match(
                        len(bank.match_pairs) + 1, k_term, b_stripped, source_file, topic=row_topic
                    )
                )
            continue

        if k:
            # Case 1: Key is "1-C" or "C" pointing into lettered Column B
            m_cross = re.fullmatch(r"(?:\d+\s*[-:]\s*)?([a-eA-E])", k)
            if m_cross and cmap:
                target_letter = m_cross.group(1).lower()
                if target_letter in cmap:
                    resolved_b = cmap[target_letter]
            # Case 2: Ignore metadata markers like "A", "B", "A-2", "H", "Match"
            elif re.fullmatch(r"(?:[A-Za-z](?:-\d+)?|match)", k, re.IGNORECASE):
                resolved_b = b_stripped
            # Case 3: Key contains explicit answer text (e.g. "Metre", "c)AC to DC converter")
            else:
                k_stripped = _LEADING_ALPHA_RE.sub("", k).strip()
                if k_stripped:
                    resolved_b = k_stripped

        if a_clean and resolved_b:
            bank.match_pairs.append(
                _make_match(
                    len(bank.match_pairs) + 1, a_clean, resolved_b, source_file, topic=row_topic
                )
            )


_EXCEL_FOOTER_NOISE_RE = re.compile(
    r"^(?:\*\s*note\s*:|very\s+important|important|moderate|\*\s*category\s*:|\*\s*complete\s+and\s+relevant|part\s*[ab]\b|semester\s*:)",
    re.IGNORECASE,
)


def _is_banner_hint(row: list[str]) -> Optional[str]:
    non_empty = [clean_space(c) for c in row if clean_space(c)]
    if not non_empty:
        return None
    if len(non_empty) == 1:
        text = non_empty[0]
    elif len(non_empty) <= 3 and all(len(x) < 45 for x in non_empty):
        text = " ".join(non_empty)
    else:
        return None

    if len(text) > 55 or "?" in text or "_" in text or re.match(r"^\(?[a-dA-D][\.\)]", text):
        return None
    low = text.lower()
    if re.fullmatch(
        r"(?:\d+\.0\s*)?(?:"
        r"part\s*[ab]|"
        r"mcqs?|multiple\s*choice\s*questions?|choose\s*the\s*(?:correct|best)\s*answers?(?:\s*\(mcq\))?|"
        r"fill\s*(?:in\s*)?(?:the\s*)?blanks?|fib|"
        r"match\s*(?:the\s*)?followings?|"
        r"true\s*(?:or|and)\s*false|"
        r"(?:part\s*b\s*[-:]?\s*)?(?:2|two|3|three|5|five)\s*marks?(?:\s*questions?)?"
        r")",
        low,
    ):
        return detect_sheet_category(text)
    return None


def _is_header_row(row: list[str], sheet_hint: Optional[str], next_row: Optional[list[str]]) -> Optional[dict[str, int]]:
    candidate = _map_headers(row, sheet_hint=sheet_hint, next_row=next_row)
    if (
        "question" in candidate
        or ("col_a" in candidate and "col_b" in candidate)
        or ("opt_a" in candidate and "opt_b" in candidate)
    ):
        return candidate
    return None


def _parse_rows_into_bank(
    rows: list[list[str]],
    bank: QuestionBank,
    source_file: str,
    sheet_hint: Optional[str] = None,
) -> None:
    if not rows or sheet_hint == "skip":
        return

    # Skip generated/template 2x6 Match grid tables: ['A'/'I', '3.1'/'4.1', ...]
    if (
        len(rows) == 2
        and len(rows[0]) == 6
        and clean_space(rows[0][0]).upper() in ("A", "I")
        and re.fullmatch(r"\d+\.\d+", clean_space(rows[0][1]))
    ):
        return

    current_hint = sheet_hint
    header_idx: Optional[int] = None
    col_map: dict[str, int] = {}

    for idx in range(min(15, len(rows))):
        for cell_val in rows[idx]:
            if clean_space(cell_val):
                _capture_metadata_line(cell_val, bank)
        b_hint = _is_banner_hint(rows[idx])
        if b_hint:
            # Do not let generic 'PART B' banner overwrite a specific '2m'/'3m'/'5m' sheet hint
            if not (b_hint == "partb" and current_hint in ("2m", "3m", "5m")):
                current_hint = b_hint
            if current_hint == "skip":
                return
            continue
        nxt = rows[idx + 1] if idx + 1 < len(rows) else None
        candidate = _is_header_row(rows[idx], current_hint, nxt)
        if candidate is not None:
            header_idx = idx
            col_map = candidate
            break

    start_idx = header_idx + 1 if header_idx is not None else 0

    if header_idx is None:
        if current_hint == "match" and len(rows[0]) >= 2:
            raw_pairs = [
                (
                    clean_space(r[0]) if len(r) > 0 else "",
                    clean_space(r[1]) if len(r) > 1 else "",
                    clean_space(r[2]) if len(r) > 2 else "",
                )
                for r in rows
            ]
            _resolve_match_rows(raw_pairs, bank, source_file)
            return
        col_map = {"question": 0}
        if len(rows[0]) >= 2:
            col_map["answer"] = 1

    def cell(r: list[str], key: str) -> str:
        c_idx = col_map.get(key)
        if c_idx is None or c_idx >= len(r):
            return ""
        return clean_space(r[c_idx])

    pending_match_rows: list[tuple[str, str, str]] = []
    pending_match_topics: list[str] = []
    active_unit_no = ""
    active_unit_name = ""
    active_topic = ""
    # State for multi-row MCQ options where options b/c/d continue in `Answers` column on subsequent rows
    pending_mcq: Optional[dict[str, object]] = None

    def flush_pending_mcq() -> None:
        nonlocal pending_mcq
        if pending_mcq is None:
            return
        q_val = str(pending_mcq["q"])
        opts_val = list(pending_mcq["opts"])  # type: ignore[arg-type]
        ans_val = str(pending_mcq["ans"])
        topic_val = str(pending_mcq.get("topic", ""))
        bank.mcqs.append(
            _make_mcq(len(bank.mcqs) + 1, q_val, opts_val, ans_val, source_file, topic=topic_val)
        )
        pending_mcq = None

    def flush_pending_match() -> None:
        nonlocal pending_match_rows, pending_match_topics
        if pending_match_rows:
            _resolve_match_rows(pending_match_rows, bank, source_file, topics=pending_match_topics)
            pending_match_rows = []
            pending_match_topics = []

    for r_idx in range(start_idx, len(rows)):
        r = rows[r_idx]
        if not any(clean_space(x) for x in r):
            continue

        # Check for stacked section banner mid-sheet
        b_hint = _is_banner_hint(r)
        if b_hint:
            flush_pending_mcq()
            flush_pending_match()
            active_unit_no = ""
            active_unit_name = ""
            active_topic = ""
            if not (b_hint == "partb" and current_hint in ("2m", "3m", "5m")):
                current_hint = b_hint
            continue

        # Check for new stacked header row mid-sheet
        nxt = rows[r_idx + 1] if r_idx + 1 < len(rows) else None
        if header_idx is not None:
            new_hdr = _is_header_row(r, current_hint, nxt)
            if new_hdr is not None:
                q_hdr = clean_header(r[new_hdr["question"]]) if "question" in new_hdr and new_hdr["question"] < len(r) else ""
                a_hdr = clean_header(r[new_hdr["col_a"]]) if "col_a" in new_hdr and new_hdr["col_a"] < len(r) else ""
                if (
                    q_hdr in ("question", "questions")
                    or a_hdr in ("seta", "aquestions", "columna", "column1")
                    or (current_hint == "match" and a_hdr == "a")
                    or any(clean_header(x) in ("questions", "question", "choice1", "qustionno", "questionno", "columna", "columnb") for x in r)
                ):
                    flush_pending_mcq()
                    flush_pending_match()
                    active_unit_no = ""
                    active_unit_name = ""
                    active_topic = ""
                    col_map = new_hdr
                    continue

        if current_hint == "skip":
            continue

        # Skip legend/footer rows
        non_empty_cells = [clean_space(x) for x in r if clean_space(x)]
        if non_empty_cells and _EXCEL_FOOTER_NOISE_RE.match(non_empty_cells[0]) and len(non_empty_cells) <= 2:
            continue

        type_raw = cell(r, "type")
        marks_raw = cell(r, "marks")
        if "subject" not in bank.metadata and cell(r, "meta_subject"):
            bank.metadata["subject"] = cell(r, "meta_subject")
        if "subject_code" not in bank.metadata and cell(r, "meta_code"):
            bank.metadata["subject_code"] = cell(r, "meta_code")
        if "course" not in bank.metadata and cell(r, "meta_course"):
            bank.metadata["course"] = cell(r, "meta_course")
        raw_unit_no = cell(r, "unit_no")
        raw_unit_name = cell(r, "unit_name")
        raw_topic_name = cell(r, "topic_name")
        if raw_unit_no:
            if raw_unit_no != active_unit_no:
                active_unit_no = raw_unit_no
                active_unit_name = raw_unit_name
            elif raw_unit_name:
                active_unit_name = raw_unit_name
        elif raw_unit_name:
            active_unit_name = raw_unit_name
        if raw_topic_name:
            active_topic = raw_topic_name
        row_topic = _format_unit_label(active_unit_no, active_unit_name, active_topic)
        q_raw = cell(r, "question")
        col_a = cell(r, "col_a")
        col_b = cell(r, "col_b")
        opt_a = cell(r, "opt_a")
        opt_b = cell(r, "opt_b")
        opt_c = cell(r, "opt_c")
        opt_d = cell(r, "opt_d")
        opts_packed = cell(r, "options")
        ans_raw = cell(r, "answer")
        key_raw = cell(r, "key") or ans_raw

        # Continuation row for multi-row MCQ (e.g., CP35401T rows 41, 47 where Questions is empty and b), c), d) are in Answers)
        if pending_mcq is not None and not q_raw and ans_raw and not col_a:
            m_cont = re.match(r"^\(?([a-dA-D])\)?[\.\)]\s*(.+)$", ans_raw)
            if m_cont:
                pending_mcq["opts"].append(clean_space(m_cont.group(2)))  # type: ignore[attr-defined]
                if len(pending_mcq["opts"]) >= 4:  # type: ignore[arg-type]
                    flush_pending_mcq()
                continue
        if q_raw or col_a:
            flush_pending_mcq()

        # Continuation row for multi-row descriptive Answer (empty Question, non-empty Answer)
        if not q_raw and not col_a and ans_raw and current_hint in ("partb", "2m", "3m", "5m"):
            target_prev = (
                bank.five_marks[-1]
                if current_hint == "5m" and bank.five_marks
                else bank.three_marks[-1]
                if current_hint == "3m" and bank.three_marks
                else bank.two_marks[-1]
                if bank.two_marks
                else None
            )
            if target_prev is not None:
                target_prev.answer = clean_space(f"{target_prev.answer} {ans_raw}")
            continue

        # Stray Part B question placed in col 0 (outside Answer column) without table columns
        ans_col_idx = col_map.get("answer")
        if not q_raw and not col_a and len(non_empty_cells) == 1 and current_hint in ("partb", "2m", "3m", "5m"):
            non_empty_idx = next((i for i, x in enumerate(r) if clean_space(x)), -1)
            if non_empty_idx != ans_col_idx:
                cand_q = non_empty_cells[0]
                if len(cand_q) > 15 and not _EXCEL_FOOTER_NOISE_RE.match(cand_q):
                    q_raw = cand_q

        cat = detect_type_cell(type_raw)
        if cat == "skip":
            continue

        # On Part B sheets, an explicit Marks column (2, 3, 5) takes precedence over sheet hint
        if not cat and marks_raw and current_hint in (None, "partb", "2m", "3m", "5m"):
            m_match = re.search(r"\d+", marks_raw)
            if m_match:
                m_val = int(m_match.group(0))
                if m_val in (2, 3, 5):
                    cat = f"{m_val}m"

        if not cat and current_hint and current_hint != "partb":
            cat = current_hint

        if not cat and current_hint == "partb" and q_raw:
            # Part B row with blank Marks cell -> default to 2m so valid questions are never silently dropped
            cat = "2m"

        if not cat:
            if col_a and col_b:
                cat = "match"
            elif opt_a and opt_b:
                cat = "mcq"
            elif opts_packed:
                cat = "mcq"
            elif q_raw:
                _, inline_opts = parse_inline_options(q_raw)
                _, ans_inline_opts = parse_inline_options("Q " + ans_raw, allow_missing_a=True) if ans_raw else ("", [])
                if len(inline_opts) == 4 or len(ans_inline_opts) == 4:
                    cat = "mcq"
                elif _BLANK_RE.search(q_raw):
                    cat = "fib"

        if not cat:
            if q_raw:
                bank.parse_notes.append(
                    f"Skipped row with unrecognized type in '{source_file}': {q_raw[:60]}"
                )
            continue

        if cat == "match":
            left = col_a or q_raw
            right = col_b or ans_raw
            if not right and " - " in left:
                left, right = left.split(" - ", 1)
            if left or right:
                pending_match_rows.append((left, right, key_raw))
                pending_match_topics.append(row_topic)
        elif cat == "mcq":
            opts = [o for o in (opt_a, opt_b, opt_c, opt_d) if o]
            effective_key = key_raw or ans_raw
            if not opts and opts_packed:
                _, opts = parse_inline_options("Q " + opts_packed)
                if not opts:
                    opts = [
                        clean_space(x)
                        for x in re.split(r"[|;\n]+", opts_packed)
                        if clean_space(x)
                    ]
            # Check if all 4 options are packed in `ans_raw` (e.g., C PROGRAMMING: Questions | Answers='A. ... B. ... C. ... D. ...')
            if not opts and ans_raw:
                _, ans_opts = parse_inline_options("Q " + ans_raw, allow_missing_a=True)
                if len(ans_opts) == 4:
                    opts = ans_opts
                    effective_key = ""  # Answers column held options, not key
                else:
                    # Check if this is row 1 of a multi-row option block ("a) ...")
                    m_first_opt = re.match(r"^\(?[aA]\)?[\.\)]\s*(.+)$", ans_raw)
                    if m_first_opt and q_raw:
                        pending_mcq = {
                            "q": q_raw,
                            "opts": [clean_space(m_first_opt.group(1))],
                            "ans": "",
                            "topic": row_topic,
                        }
                        continue
            if q_raw:
                bank.mcqs.append(
                    _make_mcq(len(bank.mcqs) + 1, q_raw, opts, effective_key, source_file, topic=row_topic)
                )
        elif cat == "fib":
            if q_raw:
                bank.fill_blanks.append(
                    _make_fib(len(bank.fill_blanks) + 1, q_raw, ans_raw, source_file, topic=row_topic)
                )
        elif cat in ("2m", "3m", "5m"):
            marks_int = int(cat[0])
            if q_raw:
                target_list = (
                    bank.two_marks
                    if marks_int == 2
                    else bank.three_marks
                    if marks_int == 3
                    else bank.five_marks
                )
                target_list.append(
                    _make_desc(len(target_list) + 1, q_raw, marks_int, ans_raw, source_file, topic=row_topic)
                )

    flush_pending_mcq()
    flush_pending_match()


def _load_openpyxl_safe(data: bytes):
    try:
        return openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    except ValueError:
        # Fix invalid <family val=">14"/> in xl/sharedStrings.xml or xl/styles.xml
        out_buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(data), "r") as zin, zipfile.ZipFile(out_buf, "w") as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename in ("xl/sharedStrings.xml", "xl/styles.xml"):
                    txt = raw.decode("utf-8", errors="replace")
                    txt = re.sub(
                        r'<family\s+val="(\d+)"\s*/?>',
                        lambda m: '<family val="0"/>' if int(m.group(1)) > 14 else m.group(0),
                        txt,
                    )
                    raw = txt.encode("utf-8")
                zout.writestr(item, raw)
        return openpyxl.load_workbook(io.BytesIO(out_buf.getvalue()), data_only=True)


def parse_excel_bytes(data: bytes, filename: str, bank: QuestionBank) -> None:
    wb = _load_openpyxl_safe(data)
    for sheet_name in wb.sheetnames:
        sheet_hint = detect_sheet_category(sheet_name)
        if sheet_hint == "skip":
            continue
        ws = wb[sheet_name]
        rows: list[list[str]] = []
        for row in ws.iter_rows(values_only=True):
            str_row = []
            for v in row:
                if v is None:
                    str_row.append("")
                elif isinstance(v, float) and v.is_integer():
                    str_row.append(str(int(v)))
                else:
                    str_row.append(clean_space(v))
            if any(str_row):
                rows.append(str_row)
        _parse_rows_into_bank(rows, bank, filename, sheet_hint=sheet_hint)


def parse_csv_bytes(data: bytes, filename: str, bank: QuestionBank) -> None:
    text = data.decode("utf-8-sig", errors="replace")
    rows: list[list[str]] = []
    for row in csv.reader(io.StringIO(text)):
        str_row = [clean_space(c) for c in row]
        if any(str_row):
            rows.append(str_row)
    _parse_rows_into_bank(rows, bank, filename, sheet_hint=None)


def parse_xls_bytes(data: bytes, filename: str, bank: QuestionBank) -> None:
    wb = xlrd.open_workbook(file_contents=data)
    for sheet_name in wb.sheet_names():
        sheet_hint = detect_sheet_category(sheet_name)
        if sheet_hint == "skip":
            continue
        sh = wb.sheet_by_name(sheet_name)
        rows: list[list[str]] = []
        for r_idx in range(sh.nrows):
            str_row = []
            for v in sh.row_values(r_idx):
                if v is None or v == "":
                    str_row.append("")
                elif isinstance(v, float) and v.is_integer():
                    str_row.append(str(int(v)))
                else:
                    str_row.append(clean_space(v))
            if any(str_row):
                rows.append(str_row)
        _parse_rows_into_bank(rows, bank, filename, sheet_hint=sheet_hint)


# ---------------------------------------------------------------------------
# Unified Document Line Parser (handles Word .docx/.doc and PDF .pdf)
# ---------------------------------------------------------------------------

def _iter_block_items(doc: Document):
    body = doc.element.body
    for child in body.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc)
        elif isinstance(child, CT_Tbl):
            yield Table(child, doc)


def _get_list_key(paragraph: Paragraph) -> Optional[tuple[int, int]]:
    pPr = paragraph._p.pPr
    if pPr is not None and pPr.numPr is not None and pPr.numPr.numId is not None:
        num_id = pPr.numPr.numId.val
        ilvl = pPr.numPr.ilvl.val if pPr.numPr.ilvl is not None else 0
        return (num_id, ilvl)
    return None


def _split_two_col_option_line(raw_line: str) -> Optional[list[tuple[Optional[str], str]]]:
    """
    Detect 2-column MCQ option lines such as:
      'a) 40     c) 45'
      'Scatter diagram \t\t c) Control chart'
      'Jigs \t c) Vices'
    Returns list of (letter_or_none, option_text) if matched, else None.
    """
    m = re.match(
        r"^(.*?)(?:\t+|\s{3,})\(?([b-dB-D])\)?[\.\)]\s*(.+)$",
        raw_line.strip(),
    )
    if not m:
        return None
    left_raw = clean_space(m.group(1))
    right_letter = m.group(2).lower()
    right_text = clean_space(m.group(3))

    if not left_raw or not right_text:
        return None

    m_left = re.match(r"^\(?([a-dA-D])\)?[\.\)]\s*(.+)$", left_raw)
    if m_left:
        left_letter: Optional[str] = m_left.group(1).lower()
        left_text = clean_space(m_left.group(2))
    else:
        left_letter = None
        left_text = left_raw

    return [(left_letter, left_text), (right_letter, right_text)]


def _looks_like_mcq_stem(text: str) -> bool:
    t = clean_space(text)
    if not t:
        return False
    if _LEADING_QNUM_RE.match(t):
        return True
    if "?" in t or "________" in normalize_blanks(t) or "____" in t:
        return True
    if len(t) > 55:
        return True
    return False


def _process_structured_blocks(
    items: list[tuple[str, object]],
    bank: QuestionBank,
    filename: str,
) -> None:
    """
    items: sequence of ("para", (raw_text, is_heading, all_bold, num_id))
        or ("table", rows_2d)
    """
    current_part = ""
    current_section: Optional[str] = None
    current_unit = ""

    buf_question = ""
    buf_q_list_key: Optional[tuple[int, int]] = None
    buf_opts_map: dict[str, str] = {}
    buf_opts_seq: list[str] = []
    buf_opt_list_key: Optional[tuple[int, int]] = None
    buf_answer = ""

    match_group_counter = 0
    current_match_group_count = 0

    def reset_buf() -> None:
        nonlocal buf_question, buf_q_list_key, buf_opts_map, buf_opts_seq, buf_opt_list_key, buf_answer
        buf_question = ""
        buf_q_list_key = None
        buf_opts_map = {}
        buf_opts_seq = []
        buf_opt_list_key = None
        buf_answer = ""

    def collected_options() -> list[str]:
        if buf_opts_map:
            return [buf_opts_map.get(k, "") for k in ("a", "b", "c", "d") if buf_opts_map.get(k)]
        return list(buf_opts_seq)

    def add_lettered_option(letter: Optional[str], text: str) -> None:
        val = clean_space(text)
        if not val:
            return
        if letter and letter in ("a", "b", "c", "d"):
            if letter not in buf_opts_map:
                buf_opts_map[letter] = val
            else:
                # Handle author letter typo (e.g., two 'b)' lines) by picking next empty slot
                for slot in ("a", "b", "c", "d"):
                    if slot not in buf_opts_map:
                        buf_opts_map[slot] = val
                        break
        else:
            # Unlabeled left column when c) or d) is on right: assign 'a' then 'b'
            for slot in ("a", "b", "c", "d"):
                if slot not in buf_opts_map:
                    buf_opts_map[slot] = val
                    break

    def flush_buffer() -> None:
        q = normalize_blanks(buf_question, allow_space_blanks=True)
        if not q:
            reset_buf()
            return
        if current_section == "skip":
            reset_buf()
            return

        ans = clean_space(buf_answer)
        if not ans:
            m_ans = _ANS_INLINE_RE.search(q)
            if m_ans:
                ans = clean_space(m_ans.group(1))
                q = q[: m_ans.start()].strip()

        opts = collected_options()
        sec = current_section
        if not sec:
            if len(opts) == 4 or parse_inline_options(q)[1]:
                sec = "mcq"
            elif "________" in q:
                sec = "fib"

        if sec == "mcq":
            bank.mcqs.append(_make_mcq(len(bank.mcqs) + 1, q, opts, ans, filename, topic=current_unit))
        elif sec == "fib":
            bank.fill_blanks.append(_make_fib(len(bank.fill_blanks) + 1, q, ans, filename, topic=current_unit))
        elif sec in ("2m", "3m", "5m"):
            marks_int = int(sec[0])
            target = (
                bank.two_marks
                if marks_int == 2
                else bank.three_marks
                if marks_int == 3
                else bank.five_marks
            )
            target.append(_make_desc(len(target) + 1, q, marks_int, ans, filename, topic=current_unit))

        reset_buf()

    def parse_match_line(raw_line: str) -> None:
        nonlocal match_group_counter, current_match_group_count
        line = raw_line.strip()
        if not line:
            return
        # Match: "3.1 Open-die forging   -a) Spark arrester" or "3.1 Small ...   a) Investment..."
        m_alpha = re.match(
            r"^(.+?)(?:\t+|\s{2,}|\s+-)\s*-?\(?([a-eA-E])\)?[\.\)]\s*(.+)$",
            line,
        )
        if m_alpha:
            left = strip_question_number(m_alpha.group(1))
            right = clean_space(m_alpha.group(3))
            is_pre_shuffled = True
        elif "\t" in line:
            parts = [clean_space(p) for p in re.split(r"\t+", line) if clean_space(p)]
            if len(parts) >= 2:
                left = strip_question_number(parts[0])
                right = _LEADING_ALPHA_RE.sub("", parts[-1]).strip()
                is_pre_shuffled = False
            else:
                return
        elif " - " in line:
            left_raw, right_raw = line.split(" - ", 1)
            left = strip_question_number(left_raw)
            right = _LEADING_ALPHA_RE.sub("", clean_space(right_raw)).strip()
            is_pre_shuffled = False
        elif " -> " in line:
            left_raw, right_raw = line.split(" -> ", 1)
            left = strip_question_number(left_raw)
            right = _LEADING_ALPHA_RE.sub("", clean_space(right_raw)).strip()
            is_pre_shuffled = False
        elif re.search(r" {4,}", line):
            parts = [clean_space(p) for p in re.split(r" {4,}", line) if clean_space(p)]
            if len(parts) >= 2:
                left = strip_question_number(parts[0])
                right = _LEADING_ALPHA_RE.sub("", parts[-1]).strip()
                is_pre_shuffled = False
            else:
                return
        else:
            return

        if left and right:
            if current_match_group_count % 5 == 0:
                match_group_counter += 1
            current_match_group_count += 1
            gid = f"{filename}::g{match_group_counter}" if is_pre_shuffled else ""
            bank.match_pairs.append(
                _make_match(
                    len(bank.match_pairs) + 1,
                    left,
                    right,
                    filename,
                    is_pre_shuffled=is_pre_shuffled,
                    group_id=gid,
                    topic=current_unit,
                )
            )

    for kind, payload in items:
        if kind == "table":
            flush_buffer()
            _parse_rows_into_bank(payload, bank, filename, sheet_hint=current_section)  # type: ignore[arg-type]
            continue

        raw_text, is_heading, all_bold, list_key = payload  # type: ignore[misc]
        cleaned = clean_space(raw_text)
        if not cleaned:
            continue
        _capture_metadata_line(cleaned, bank)
        if _NOISE_LINE_RE.match(cleaned):
            continue

        # Handle combined line like "SUBJECT: ... PART A"
        if re.search(r"\bpart[\s\-]*a\b", cleaned, re.IGNORECASE) and len(cleaned) < 120:
            flush_buffer()
            current_part = "A"
            continue
        if re.search(r"\bpart[\s\-]*b\b", cleaned, re.IGNORECASE) and len(cleaned) < 120:
            flush_buffer()
            current_part = "B"
            continue

        detected_sec = detect_section_heading(cleaned, current_part=current_part)
        if detected_sec is not None and (
            is_heading
            or all_bold
            or re.match(r"^\d+\.0\s*", cleaned)
            or "QUESTIONS)" in cleaned.upper()
            or "CHOOSE THE CORRECT" in cleaned.upper()
            or "FILL IN THE BLANK" in cleaned.upper()
            or "MATCH THE FOLLOWING" in cleaned.upper()
        ):
            flush_buffer()
            current_section = detected_sec
            current_unit = ""
            continue

        if (
            (is_heading or all_bold)
            and len(cleaned) < 100
            and "?" not in cleaned
            and re.match(r"^(?:UNIT|MODULE|CHAPTER)\s*[-–:\.]?\s*(?:[IVXLCDM]+|\d+)\b", cleaned, re.IGNORECASE)
        ):
            flush_buffer()
            current_unit = cleaned
            continue

        if current_section == "skip":
            continue

        # Answer line
        m_ans_line = _ANS_LINE_RE.match(cleaned)
        if m_ans_line and buf_question:
            buf_answer = clean_space(m_ans_line.group(1))
            continue

        # Match the Following lines
        if current_section == "match":
            flush_buffer()
            parse_match_line(raw_text)
            continue

        # MCQ section parsing (all 4 formats!)
        if current_section == "mcq" or (current_section is None and buf_question):
            # 1) Inline 4 options on one line: "a) ... b) ... c) ... d) ..."
            _, inline_four = parse_inline_options("Q " + cleaned)
            if buf_question and len(inline_four) == 4:
                for idx_l, opt_val in enumerate(inline_four):
                    add_lettered_option(["a", "b", "c", "d"][idx_l], opt_val)
                continue

            # 2) Two-column option line: "a) 40 \t c) 45" or "Jigs \t c) Vices"
            if buf_question:
                two_col = _split_two_col_option_line(raw_text)
                if two_col is not None:
                    for ltr, txt in two_col:
                        add_lettered_option(ltr, txt)
                    continue

            # 3) Single option line with explicit letter: "a) Surface features", "(b) ..."
            # Guard against option text like "(a) or (b)" or "(a) and (b)"
            m_single_opt = re.match(r"^(?:\(([a-dA-D])\)|([a-dA-D])[\.\)])\s*(.+)$", cleaned)
            if (
                buf_question
                and m_single_opt
                and not re.match(r"^(?:or|and|&)\s*\(", m_single_opt.group(3), re.IGNORECASE)
                and not (buf_opts_seq and not buf_opts_map)
            ):
                ltr = (m_single_opt.group(1) or m_single_opt.group(2)).lower()
                add_lettered_option(ltr, m_single_opt.group(3))
                continue

            # 4) Word auto-numbered options (separate (numId, ilvl) from question's list_key)
            if (
                buf_question
                and list_key is not None
                and buf_q_list_key is not None
                and list_key != buf_q_list_key
                and len(collected_options()) < 4
            ):
                if buf_opt_list_key is None or list_key == buf_opt_list_key:
                    buf_opt_list_key = list_key
                    buf_opts_seq.append(cleaned)
                    continue

            # 5) Plain unlabeled 4-line options in MCQ section (like IPR401T / CATD301T)
            if (
                current_section == "mcq"
                and buf_question
                and not buf_opts_map
                and len(buf_opts_seq) < 4
                and not _LEADING_QNUM_RE.match(cleaned)
                and not (list_key is not None and buf_q_list_key is not None and list_key == buf_q_list_key)
                and not _looks_like_mcq_stem(cleaned)
            ):
                buf_opts_seq.append(cleaned)
                continue

        # New question detection
        starts_with_qnum = bool(_LEADING_QNUM_RE.match(cleaned))
        same_q_list = (
            buf_question
            and list_key is not None
            and buf_q_list_key is not None
            and list_key == buf_q_list_key
        )
        new_mcq_stem = (
            current_section == "mcq"
            and buf_question
            and len(collected_options()) >= 1
            and _looks_like_mcq_stem(cleaned)
        )
        opts_count = len(collected_options())
        if (
            starts_with_qnum
            or same_q_list
            or new_mcq_stem
            or (buf_question and (opts_count >= 4 or buf_answer))
            or (buf_question and current_section in ("fib", "2m", "3m", "5m"))
        ):
            # In descriptive 5m passage sections, allow multi-paragraph passage continuation if not numbered
            if (
                current_section in ("2m", "3m", "5m")
                and buf_question
                and not starts_with_qnum
                and not buf_question.endswith("?")
                and len(cleaned) > 60
            ):
                buf_question = f"{buf_question} {cleaned}"
            else:
                flush_buffer()
                buf_question = raw_text
                buf_q_list_key = list_key
        elif not buf_question:
            buf_question = raw_text
            buf_q_list_key = list_key
        else:
            buf_question = f"{buf_question} {raw_text}"

    flush_buffer()


def parse_docx_bytes(data: bytes, filename: str, bank: QuestionBank) -> None:
    doc = Document(io.BytesIO(data))
    items: list[tuple[str, object]] = []

    for block in _iter_block_items(doc):
        if isinstance(block, Table):
            t_rows: list[list[str]] = []
            for row in block.rows:
                vals = [clean_space(c.text) for c in row.cells]
                if any(vals):
                    t_rows.append(vals)
            if t_rows:
                items.append(("table", t_rows))
        else:
            raw_block = block.text.replace("\xa0", " ")
            if not clean_space(raw_block):
                continue
            is_heading = (
                block.style is not None
                and block.style.name is not None
                and "heading" in block.style.name.lower()
            )
            all_bold = bool(block.runs) and all(
                r.bold for r in block.runs if clean_space(r.text)
            )
            list_key = _get_list_key(block)
            sublines = [ln for ln in raw_block.splitlines() if clean_space(ln)]
            for s_idx, subline in enumerate(sublines):
                items.append(
                    (
                        "para",
                        (
                            subline,
                            is_heading if s_idx == 0 else False,
                            all_bold if s_idx == 0 else False,
                            list_key if s_idx == 0 else None,
                        ),
                    )
                )

    _process_structured_blocks(items, bank, filename)


def parse_pdf_bytes(data: bytes, filename: str, bank: QuestionBank) -> None:
    reader = PdfReader(io.BytesIO(data))
    items: list[tuple[str, object]] = []
    for page in reader.pages:
        text = page.extract_text() or ""
        for raw_line in text.splitlines():
            if not clean_space(raw_line):
                continue
            items.append(("para", (raw_line, False, False, None)))
    _process_structured_blocks(items, bank, filename)


def convert_doc_to_docx_bytes(data: bytes, filename: str) -> bytes:
    """Convert legacy .doc binary to .docx using Microsoft Word COM automation on Windows."""
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = os.path.join(tmpdir, "input.doc")
        out_path = os.path.join(tmpdir, "output.docx")
        with open(in_path, "wb") as f:
            f.write(data)

        ps_script = (
            "$word = New-Object -ComObject Word.Application; "
            "$word.Visible = $false; "
            "$word.DisplayAlerts = 0; "
            "try { "
            f"$doc = $word.Documents.Open('{in_path}', $false, $true); "
            f"$doc.SaveAs2('{out_path}', 16); "
            "$doc.Close($false); "
            "} finally { $word.Quit() }"
        )
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=45,
        )
        if proc.returncode != 0 or not os.path.exists(out_path):
            raise RuntimeError(proc.stderr.strip() or f"Failed to convert legacy .doc '{filename}'.")
        with open(out_path, "rb") as f:
            return f.read()


# ---------------------------------------------------------------------------
# Public multi-file loader (supports .xlsx, .xls, .docx, .doc, .pdf, .zip)
# ---------------------------------------------------------------------------

def _dispatch_file(filename: str, content: bytes, bank: QuestionBank) -> None:
    lower = filename.lower()
    if lower.endswith(".zip"):
        try:
            with zipfile.ZipFile(io.BytesIO(content)) as zf:
                for member in zf.namelist():
                    if member.endswith("/"):
                        continue
                    # Skip syllabus-only files inside archives
                    if "syllabus" in member.lower():
                        continue
                    _dispatch_file(member, zf.read(member), bank)
        except Exception as exc:
            bank.parse_notes.append(f"Could not read zip '{filename}': {exc}")
    elif lower.endswith((".xlsx", ".xlsm")):
        try:
            parse_excel_bytes(content, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(f"Failed to parse Excel '{filename}': {exc}")
    elif lower.endswith(".xls"):
        try:
            parse_xls_bytes(content, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(f"Failed to parse legacy Excel '{filename}': {exc}")
    elif lower.endswith(".csv"):
        try:
            parse_csv_bytes(content, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(f"Failed to parse CSV '{filename}': {exc}")
    elif lower.endswith(".docx"):
        try:
            parse_docx_bytes(content, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(f"Failed to parse Word '{filename}': {exc}")
    elif lower.endswith(".doc"):
        try:
            docx_bytes = convert_doc_to_docx_bytes(content, filename)
            parse_docx_bytes(docx_bytes, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(
                f"Legacy .doc '{filename}' could not be converted automatically ({exc}). Save as .docx or run locally with MS Word installed."
            )
    elif lower.endswith(".pdf"):
        try:
            parse_pdf_bytes(content, filename, bank)
        except Exception as exc:
            bank.parse_notes.append(f"Failed to parse PDF '{filename}': {exc}")
    else:
        bank.parse_notes.append(
            f"Unsupported file '{filename}'. Supported: .xlsx, .xls, .docx, .doc, .pdf, .zip."
        )


def parse_uploaded_files(files: list[tuple[str, bytes]]) -> tuple[QuestionBank, dict[str, int]]:
    raw_bank = QuestionBank()
    for filename, content in files:
        _capture_metadata_from_filename(filename, raw_bank)
        _dispatch_file(filename, content, raw_bank)

    dedup_counts: dict[str, int] = {}

    def dedup_list(items, key_fn, label: str):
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

    def dedup_match_list(items: list[MatchPair]) -> list[MatchPair]:
        group_sizes: dict[str, int] = {}
        for mp in items:
            if mp.is_pre_shuffled and mp.group_id:
                group_sizes[mp.group_id] = group_sizes.get(mp.group_id, 0) + 1

        seen: set[str] = set()
        seen_groups: set[str] = set()
        kept: list[MatchPair] = []
        removed = 0
        idx = 0
        while idx < len(items):
            mp = items[idx]
            if mp.is_pre_shuffled and mp.group_id and group_sizes.get(mp.group_id, 0) == 5:
                gid = mp.group_id
                block = []
                while idx < len(items) and items[idx].group_id == gid:
                    block.append(items[idx])
                    idx += 1
                sig = "|".join(
                    sorted(norm_key(b.column_a) + "::" + norm_key(b.column_b) for b in block)
                )
                if sig in seen_groups:
                    removed += len(block)
                    continue
                seen_groups.add(sig)
                kept.extend(block)
                continue

            idx += 1
            k = norm_key(mp.column_a) + "::" + norm_key(mp.column_b)
            if not norm_key(mp.column_a) or not norm_key(mp.column_b) or k in seen:
                removed += 1
                continue
            seen.add(k)
            kept.append(mp)

        dedup_counts["Match the Following"] = removed
        return kept

    clean_bank = QuestionBank(
        mcqs=dedup_list(raw_bank.mcqs, lambda x: norm_key(x.question), "MCQ"),
        fill_blanks=dedup_list(raw_bank.fill_blanks, lambda x: norm_key(x.question), "Fill in the Blanks"),
        match_pairs=dedup_match_list(raw_bank.match_pairs),
        two_marks=dedup_list(raw_bank.two_marks, lambda x: norm_key(x.question), "2-Mark Questions"),
        three_marks=dedup_list(raw_bank.three_marks, lambda x: norm_key(x.question), "3-Mark Questions"),
        five_marks=dedup_list(raw_bank.five_marks, lambda x: norm_key(x.question), "5-Mark Questions"),
        parse_notes=raw_bank.parse_notes,
        metadata=raw_bank.metadata,
    )
    return clean_bank, dedup_counts
