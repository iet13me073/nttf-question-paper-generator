from __future__ import annotations

import random
from typing import Optional, TypeVar

from backend.models import (
    CategoryReport,
    GeneratedMatchItem,
    GeneratedSet,
    MatchPair,
    QuestionBank,
    VerificationReport,
)
from backend.parsers import norm_key

T = TypeVar("T")

SECTION_REQUIREMENTS = [
    ("MCQ (1 Mark)", "mcqs", 15),
    ("Fill in the Blanks (1 Mark)", "fill_blanks", 5),
    ("Match the Following (1 Mark)", "match_pairs", 5),
    ("2-Mark Questions", "two_marks", 12),
    ("3-Mark Questions", "three_marks", 6),
    ("5-Mark Questions", "five_marks", 2),
]


def _count_repeats(sets: list[list[T]], key_fn) -> int:
    seen: set[str] = set()
    repeats = 0
    for s in sets:
        for item in s:
            k = key_fn(item)
            if k in seen:
                repeats += 1
            else:
                seen.add(k)
    return repeats


def verify_question_bank(
    bank: QuestionBank,
    dedup_counts: Optional[dict[str, int]] = None,
) -> VerificationReport:
    dedup_counts = dedup_counts or {}
    errors: list[str] = []
    warnings: list[str] = []
    mcq_checks: list[str] = []
    categories: list[CategoryReport] = []

    # Validate MCQs
    valid_mcqs = [m for m in bank.mcqs if len(m.options) == 4]
    invalid_opt_count = len(bank.mcqs) - len(valid_mcqs)
    if invalid_opt_count:
        warnings.append(
            f"{invalid_opt_count} MCQ(s) do not have exactly 4 options and will be skipped if invalid."
        )
    missing_ans_mcqs = [m for m in bank.mcqs if not m.answer]
    mismatched_mcqs = [
        m for m in bank.mcqs if m.answer and m.answer_letter is None
    ]
    if missing_ans_mcqs:
        warnings.append(
            f"{len(missing_ans_mcqs)} MCQ(s) have no answer specified in the Question Bank."
        )
    if mismatched_mcqs:
        for m in mismatched_mcqs[:5]:
            mcq_checks.append(
                f"MCQ mismatch: '{m.question[:55]}...' -> Answer '{m.answer}' not found in options {m.options}."
            )
        warnings.append(
            f"{len(mismatched_mcqs)} MCQ(s) have answers that could not be matched to their 4 options."
        )
    else:
        if bank.mcqs and not missing_ans_mcqs:
            mcq_checks.append(
                f"All {len(bank.mcqs)} MCQs verified: 4 options present and correct answer matches an option."
            )

    # Validate Match pairs for ambiguity (duplicate Column B or Column A)
    col_a_keys = [norm_key(p.column_a) for p in bank.match_pairs]
    col_b_keys = [norm_key(p.column_b) for p in bank.match_pairs]
    if len(set(col_b_keys)) < len(col_b_keys):
        warnings.append(
            "Some Match the Following pairs share identical Column B values; the generator will avoid placing ambiguous pairs in the same set."
        )
    if len(set(col_a_keys)) < len(col_a_keys):
        warnings.append(
            "Some Match the Following pairs share identical Column A values."
        )

    # Check FIB blanks and answers
    fib_no_blank = [f for f in bank.fill_blanks if "________" not in f.question]
    if fib_no_blank:
        warnings.append(
            f"{len(fib_no_blank)} Fill-in-the-Blank question(s) did not contain a blank marker ('________')."
        )

    dedup_label_map = {
        "mcqs": "MCQ",
        "fill_blanks": "Fill in the Blanks",
        "match_pairs": "Match the Following",
        "two_marks": "2-Mark Questions",
        "three_marks": "3-Mark Questions",
        "five_marks": "5-Mark Questions",
    }

    can_generate = True
    total_available = 0

    for label, attr, per_set in SECTION_REQUIREMENTS:
        items = getattr(bank, attr)
        avail = len(items)
        total_available += avail
        needed_total = per_set * 3
        removed_dups = dedup_counts.get(dedup_label_map[attr], 0)

        if avail < per_set:
            can_generate = False
            status = "error"
            msg = (
                f"Need at least {per_set} unique items per set ({needed_total} for 0-repeat 3 sets), "
                f"but only {avail} found."
            )
            errors.append(f"{label}: {msg}")
        elif avail < needed_total:
            status = "warning"
            shortfall = needed_total - avail
            msg = (
                f"{avail} available / {needed_total} ideal for 3 unique sets "
                f"({shortfall} slot(s) will reuse questions across sets with minimized overlap)."
            )
            warnings.append(f"{label}: {msg}")
        else:
            status = "ok"
            msg = f"{avail} unique available (0 repetition across Set A, B, C)."

        categories.append(
            CategoryReport(
                category=label,
                required_per_set=per_set,
                required_total_unique=needed_total,
                available_unique=avail,
                duplicates_removed_from_bank=removed_dups,
                repeated_across_sets=max(0, needed_total - avail) if avail >= per_set else 0,
                status=status,  # type: ignore[arg-type]
                message=msg,
            )
        )

    return VerificationReport(
        can_generate=can_generate,
        errors=errors,
        warnings=warnings,
        mcq_checks=mcq_checks,
        categories=categories,
        total_available=total_available,
    )


def _distribute_across_sets(
    items: list[T], per_set: int, rng: random.Random
) -> tuple[list[T], list[T], list[T]]:
    if len(items) < per_set:
        raise ValueError(
            f"Not enough unique items ({len(items)}) to pick {per_set} for a single set."
        )

    pool = list(items)
    rng.shuffle(pool)

    if len(pool) >= per_set * 3:
        return (
            pool[:per_set],
            pool[per_set : per_set * 2],
            pool[per_set * 2 : per_set * 3],
        )

    # Track usage count per index in `pool` so overlap is minimized and balanced
    use_count = [0] * len(pool)
    sets: list[list[T]] = []

    for _ in range(3):
        chosen_indices: list[int] = []
        used_in_this_set: set[int] = set()

        # Sort candidate indices by (use_count, random tie-breaker)
        candidates = list(range(len(pool)))
        rng.shuffle(candidates)
        candidates.sort(key=lambda idx: use_count[idx])

        for idx in candidates:
            if idx not in used_in_this_set:
                chosen_indices.append(idx)
                used_in_this_set.add(idx)
                use_count[idx] += 1
                if len(chosen_indices) == per_set:
                    break

        rng.shuffle(chosen_indices)
        sets.append([pool[i] for i in chosen_indices])

    return sets[0], sets[1], sets[2]


def _pick_unambiguous_match_sets(
    pairs: list[MatchPair], per_set: int, rng: random.Random
) -> tuple[list[MatchPair], list[MatchPair], list[MatchPair]]:
    if len(pairs) < per_set:
        raise ValueError(
            f"Not enough Match pairs ({len(pairs)}) to pick {per_set} for a set."
        )

    # Check if we have full 5-item pre-shuffled Word groups (no answer keys)
    grouped: dict[str, list[MatchPair]] = {}
    true_pairs: list[MatchPair] = []
    for p in pairs:
        if p.is_pre_shuffled and p.group_id:
            grouped.setdefault(p.group_id, []).append(p)
        else:
            true_pairs.append(p)

    full_groups = [g for g in grouped.values() if len(g) == per_set]
    if len(true_pairs) < per_set and full_groups:
        rng.shuffle(full_groups)
        picked: list[list[MatchPair]] = []
        for idx in range(3):
            picked.append(full_groups[idx % len(full_groups)])
        return picked[0], picked[1], picked[2]

    pool = true_pairs if len(true_pairs) >= per_set else list(pairs)
    rng.shuffle(pool)
    use_count = [0] * len(pool)
    sets: list[list[MatchPair]] = []

    for _ in range(3):
        chosen_indices: list[int] = []
        seen_a: set[str] = set()
        seen_b: set[str] = set()

        candidates = list(range(len(pool)))
        rng.shuffle(candidates)
        candidates.sort(key=lambda idx: use_count[idx])

        # First pass: avoid duplicate Column A / Column B within the same set
        for idx in candidates:
            ka = norm_key(pool[idx].column_a)
            kb = norm_key(pool[idx].column_b)
            if ka not in seen_a and kb not in seen_b:
                chosen_indices.append(idx)
                seen_a.add(ka)
                seen_b.add(kb)
                use_count[idx] += 1
                if len(chosen_indices) == per_set:
                    break

        # Fallback pass if bank has fewer than `per_set` distinct Column B values
        if len(chosen_indices) < per_set:
            used_set = set(chosen_indices)
            for idx in candidates:
                if idx not in used_set:
                    chosen_indices.append(idx)
                    used_set.add(idx)
                    use_count[idx] += 1
                    if len(chosen_indices) == per_set:
                        break

        rng.shuffle(chosen_indices)
        sets.append([pool[i] for i in chosen_indices])

    return sets[0], sets[1], sets[2]


def _derangement(n: int, rng: random.Random) -> list[int]:
    """Return a permutation of 0..n-1 where perm[i] != i for all i."""
    if n <= 1:
        return list(range(n))
    indices = list(range(n))
    for _ in range(100):
        rng.shuffle(indices)
        if all(indices[i] != i for i in range(n)):
            return indices
    # Guaranteed cyclic shift fallback
    return [(i + 1) % n for i in range(n)]


def _build_match_items(pairs: list[MatchPair], rng: random.Random) -> list[GeneratedMatchItem]:
    n = len(pairs)
    letters = ["A", "B", "C", "D", "E"]

    # If pairs came from a pre-shuffled Word block without an answer key, keep their original display order
    if all(p.is_pre_shuffled for p in pairs):
        items: list[GeneratedMatchItem] = []
        for row_idx in range(n):
            items.append(
                GeneratedMatchItem(
                    number=f"3.{row_idx + 1}",
                    column_a=pairs[row_idx].column_a,
                    display_letter=letters[row_idx],
                    display_column_b=pairs[row_idx].column_b,
                    correct_letter="",
                    correct_column_b="",
                )
            )
        return items

    perm = _derangement(n, rng)
    pair_idx_to_letter = {perm[row_idx]: letters[row_idx] for row_idx in range(n)}

    items = []
    for row_idx in range(n):
        items.append(
            GeneratedMatchItem(
                number=f"3.{row_idx + 1}",
                column_a=pairs[row_idx].column_a,
                display_letter=letters[row_idx],
                display_column_b=pairs[perm[row_idx]].column_b,
                correct_letter=pair_idx_to_letter[row_idx],
                correct_column_b=pairs[row_idx].column_b,
            )
        )
    return items


def generate_three_sets(
    bank: QuestionBank, seed: Optional[int] = None
) -> list[GeneratedSet]:
    rng = random.Random(seed)

    # Prefer valid 4-option MCQs first if any invalid MCQs exist
    valid_mcqs = [m for m in bank.mcqs if len(m.options) == 4]
    mcq_pool = valid_mcqs if len(valid_mcqs) >= 15 else bank.mcqs

    mcq_sets = _distribute_across_sets(mcq_pool, 15, rng)
    fib_sets = _distribute_across_sets(bank.fill_blanks, 5, rng)
    match_pair_sets = _pick_unambiguous_match_sets(bank.match_pairs, 5, rng)
    two_sets = _distribute_across_sets(bank.two_marks, 12, rng)
    three_sets = _distribute_across_sets(bank.three_marks, 6, rng)
    five_sets = _distribute_across_sets(bank.five_marks, 2, rng)

    set_names = ["Set A", "Set B", "Set C"]
    generated: list[GeneratedSet] = []
    for i, name in enumerate(set_names):
        generated.append(
            GeneratedSet(
                set_name=name,
                mcqs=mcq_sets[i],
                fill_blanks=fib_sets[i],
                match_items=_build_match_items(match_pair_sets[i], rng),
                two_marks=two_sets[i],
                three_marks=three_sets[i],
                five_marks=five_sets[i],
            )
        )
    return generated
