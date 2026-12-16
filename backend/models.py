from __future__ import annotations

from typing import Literal, Optional
from pydantic import BaseModel, Field


class MCQQuestion(BaseModel):
    id: str
    question: str
    options: list[str] = Field(default_factory=list)  # Expected 4 options [a, b, c, d]
    answer: str = ""  # Resolved answer text or letter
    answer_letter: Optional[Literal["a", "b", "c", "d"]] = None
    topic: str = ""  # Chapter / Unit / Module / Syllabus topic
    source_file: str = ""
    warnings: list[str] = Field(default_factory=list)


class FillBlankQuestion(BaseModel):
    id: str
    question: str
    answer: str = ""
    topic: str = ""
    source_file: str = ""
    warnings: list[str] = Field(default_factory=list)


class MatchPair(BaseModel):
    id: str
    column_a: str
    column_b: str
    is_pre_shuffled: bool = False
    group_id: str = ""
    topic: str = ""
    source_file: str = ""
    warnings: list[str] = Field(default_factory=list)


class DescriptiveQuestion(BaseModel):
    id: str
    question: str
    marks: Literal[2, 3, 5]
    answer: str = ""
    topic: str = ""
    source_file: str = ""
    warnings: list[str] = Field(default_factory=list)


class QuestionBank(BaseModel):
    mcqs: list[MCQQuestion] = Field(default_factory=list)
    fill_blanks: list[FillBlankQuestion] = Field(default_factory=list)
    match_pairs: list[MatchPair] = Field(default_factory=list)
    two_marks: list[DescriptiveQuestion] = Field(default_factory=list)
    three_marks: list[DescriptiveQuestion] = Field(default_factory=list)
    five_marks: list[DescriptiveQuestion] = Field(default_factory=list)
    parse_notes: list[str] = Field(default_factory=list)
    metadata: dict[str, str] = Field(default_factory=dict)


class PaperHeaderMeta(BaseModel):
    course: str = "DIPLOMA IN MECHATRONICS ENGINEERING"
    subtitle: str = ""
    exam_title: str = "X SEMESTER EXAMINATION"
    subject: str = ""
    subject_code: str = ""
    total_marks: str = "70 Marks"
    total_time: str = "2Hr 30 Min"


class GeneratedMatchItem(BaseModel):
    number: str  # "3.1" .. "3.5"
    column_a: str
    display_letter: str  # "A" .. "E"
    display_column_b: str  # Shuffled Column B item placed beside this row
    correct_letter: str  # Which letter A..E matches column_a ("" if pre-shuffled without key)
    correct_column_b: str  # Actual matching Column B text for answer key ("" if unknown)


class GeneratedSet(BaseModel):
    set_name: str  # "Set A", "Set B", "Set C"
    mcqs: list[MCQQuestion]
    fill_blanks: list[FillBlankQuestion]
    match_items: list[GeneratedMatchItem]
    two_marks: list[DescriptiveQuestion]
    three_marks: list[DescriptiveQuestion]
    five_marks: list[DescriptiveQuestion]


class CategoryReport(BaseModel):
    category: str
    required_per_set: int
    required_total_unique: int
    available_unique: int
    duplicates_removed_from_bank: int = 0
    repeated_across_sets: int = 0
    status: Literal["ok", "warning", "error"]
    message: str


class VerificationReport(BaseModel):
    can_generate: bool
    errors: list[str] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    mcq_checks: list[str] = Field(default_factory=list)
    categories: list[CategoryReport] = Field(default_factory=list)
    total_available: int = 0
    syllabus_units: list[str] = Field(default_factory=list)
