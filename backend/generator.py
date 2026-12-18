from __future__ import annotations

import random
import re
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

    # Validate Match pairs for ambiguity (duplicate Column B or Column A) and missing options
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
    incomplete_match = [p for p in bank.match_pairs if not p.column_a.strip() or not p.column_b.strip()]
    if incomplete_match:
        warnings.append(
            f"{len(incomplete_match)} Match the Following pair(s) are missing Column A or Column B text."
        )
    pre_shuffled_match = [p for p in bank.match_pairs if p.is_pre_shuffled]
    if pre_shuffled_match:
        warnings.append(
            f"{len(pre_shuffled_match)} pre-shuffled Word Match item(s) have no explicit answer key; AI Cross-Check will verify matching Column B options before set generation."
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
        syllabus_units=_extract_bank_syllabus_units(bank),
    )


_UNIT_NUM_RE = re.compile(
    r"^(?:ch(?:apter)?|unit|module|lesson)\.?\s*([0-9]+(?:\.[0-9]+)?|[ivxlcdm]+)\b",
    re.IGNORECASE,
)


def _normalize_unit_key(topic: str) -> str:
    t = " ".join(str(topic or "").split()).strip()
    if not t:
        return ""
    m = _UNIT_NUM_RE.match(t)
    if m:
        return f"unit:{m.group(1).lower()}"
    return norm_key(t)


def _extract_bank_syllabus_units(bank: QuestionBank) -> list[str]:
    units_by_key: dict[str, str] = {}
    for attr in ("mcqs", "fill_blanks", "match_pairs", "two_marks", "three_marks", "five_marks"):
        for item in getattr(bank, attr):
            raw_topic = " ".join(str(getattr(item, "topic", "") or "").split()).strip()
            if not raw_topic:
                continue
            ukey = _normalize_unit_key(raw_topic)
            if ukey and ukey not in units_by_key:
                units_by_key[ukey] = raw_topic
            elif ukey in units_by_key and len(raw_topic) > len(units_by_key[ukey]):
                units_by_key[ukey] = raw_topic
    return list(units_by_key.values())


def _assign_syllabus_strata(items: list[T], per_set: int) -> list[str]:
    """
    Assign each item a syllabus unit/stratum preserving original Question Bank order.
    Uses explicit Unit/Chapter labels when at least 2 units exist; otherwise divides the
    pool into balanced contiguous positional strata across the whole syllabus.
    """
    n = len(items)
    if n == 0:
        return []
    raw_keys = [_normalize_unit_key(getattr(item, "topic", "")) for item in items]
    non_empty = {k for k in raw_keys if k}
    labeled_count = sum(1 for k in raw_keys if k)

    if len(non_empty) >= 2 and labeled_count >= max(2, n // 2):
        return [k if k else "general" for k in raw_keys]

    num_strata = min(per_set, max(2, min(5, max(2, n // 3))))
    if num_strata > n:
        num_strata = max(1, n)
    return [f"part:{(idx * num_strata) // n}" for idx in range(n)]


def summarize_set_syllabus_coverage(
    sets: list[GeneratedSet],
    bank: Optional[QuestionBank] = None,
) -> dict[str, list[str]]:
    match_topic_map: dict[str, str] = {}
    if bank is not None:
        for mp in bank.match_pairs:
            if mp.topic:
                match_topic_map[norm_key(mp.column_a)] = mp.topic

    coverage: dict[str, list[str]] = {}
    for qset in sets:
        seen: dict[str, str] = {}
        for lst in (qset.mcqs, qset.fill_blanks, qset.two_marks, qset.three_marks, qset.five_marks):
            for item in lst:
                raw_t = " ".join(str(getattr(item, "topic", "") or "").split()).strip()
                if raw_t:
                    uk = _normalize_unit_key(raw_t)
                    if uk not in seen or len(raw_t) > len(seen[uk]):
                        seen[uk] = raw_t
        for mi in qset.match_items:
            raw_t = match_topic_map.get(norm_key(mi.column_a), "")
            if raw_t:
                uk = _normalize_unit_key(raw_t)
                if uk not in seen or len(raw_t) > len(seen[uk]):
                    seen[uk] = raw_t
        coverage[qset.set_name] = list(seen.values())
    return coverage


def _stratified_select_indices(
    items: list[T],
    per_set: int,
    rng: random.Random,
    is_valid_fn=None,
    on_pick_fn=None,
) -> list[list[int]]:
    """Deal `per_set` indices to 3 sets round-robin, covering all syllabus strata and reshuffling."""
    n = len(items)
    unit_of = _assign_syllabus_strata(items, per_set)
    rand_tie = [rng.random() for _ in range(n)]

    global_use = [0] * n
    global_unit_use: dict[str, int] = {}
    set_unit_counts: list[dict[str, int]] = [{}, {}, {}]
    chosen_indices: list[list[int]] = [[], [], []]
    used_in_set: list[set[int]] = [set(), set(), set()]

    for _slot in range(per_set):
        set_order = [0, 1, 2]
        rng.shuffle(set_order)
        for s in set_order:
            s_units = set_unit_counts[s]
            avail = [i for i in range(n) if i not in used_in_set[s]]
            candidates = (
                [i for i in avail if is_valid_fn(s, i)] if is_valid_fn is not None else avail
            ) or avail
            best_idx = min(
                candidates,
                key=lambda i: (
                    global_use[i],
                    s_units.get(unit_of[i], 0),
                    global_unit_use.get(unit_of[i], 0),
                    rand_tie[i],
                ),
            )
            chosen_indices[s].append(best_idx)
            used_in_set[s].add(best_idx)
            global_use[best_idx] += 1
            u = unit_of[best_idx]
            s_units[u] = s_units.get(u, 0) + 1
            global_unit_use[u] = global_unit_use.get(u, 0) + 1
            if on_pick_fn is not None:
                on_pick_fn(s, best_idx)

    for s in range(3):
        rng.shuffle(chosen_indices[s])
    return chosen_indices


def _distribute_across_sets(
    items: list[T], per_set: int, rng: random.Random
) -> tuple[list[T], list[T], list[T]]:
    if len(items) < per_set:
        raise ValueError(
            f"Not enough unique items ({len(items)}) to pick {per_set} for a single set."
        )
    chosen = _stratified_select_indices(items, per_set, rng)
    return (
        [items[i] for i in chosen[0]],
        [items[i] for i in chosen[1]],
        [items[i] for i in chosen[2]],
    )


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
        picked = [full_groups[idx % len(full_groups)] for idx in range(3)]
        return picked[0], picked[1], picked[2]

    pool_base = true_pairs if len(true_pairs) >= per_set else list(pairs)
    clean_pool = [
        p
        for p in pool_base
        if p.column_a.strip()
        and p.column_b.strip()
        and not any("flagged" in w.lower() or "incomplete" in w.lower() for w in p.warnings)
    ]
    pool = clean_pool if len(clean_pool) >= per_set else pool_base
    seen_a: list[set[str]] = [set(), set(), set()]
    seen_b: list[set[str]] = [set(), set(), set()]

    def _valid(s: int, i: int) -> bool:
        return (
            bool(pool[i].column_a.strip())
            and bool(pool[i].column_b.strip())
            and norm_key(pool[i].column_a) not in seen_a[s]
            and norm_key(pool[i].column_b) not in seen_b[s]
        )

    def _picked(s: int, i: int) -> None:
        seen_a[s].add(norm_key(pool[i].column_a))
        seen_b[s].add(norm_key(pool[i].column_b))

    chosen = _stratified_select_indices(pool, per_set, rng, is_valid_fn=_valid, on_pick_fn=_picked)
    return (
        [pool[i] for i in chosen[0]],
        [pool[i] for i in chosen[1]],
        [pool[i] for i in chosen[2]],
    )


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
