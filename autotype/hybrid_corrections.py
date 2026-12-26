"""Hybrid-only semantic typo planning and delayed-correction steps.

The keyboard target keeps its historical navigation-based ``mixed`` policy.
Hybrid instead plans bounded corrections as data and lets the Word adapter own
selection positioning.  No correction step carries keyboard navigation keys.
"""

from __future__ import annotations

import random
from dataclasses import dataclass
from typing import Literal

from .actions import Pause
from .behaviour.profiles import BehaviourProfile, get_profile
from .behaviour.typos import TypoMutation, _choose_typo_mutation


@dataclass(frozen=True, slots=True)
class TypeSegment:
    text: str


@dataclass(frozen=True, slots=True)
class LocalCorrection:
    wrong_text: str
    correct_text: str


@dataclass(frozen=True, slots=True)
class DelayedCorrection:
    """A correction target expressed only in offsets owned by one HybridRun."""

    run_id: str
    target_start: int
    target_end: int
    expected_wrong_text: str
    correct_text: str
    return_offset: int
    delay_words: int


@dataclass(frozen=True, slots=True)
class HybridRunPlan:
    run_id: str
    intended_text: str
    events: tuple[TypeSegment | Pause | LocalCorrection | DelayedCorrection, ...]


@dataclass(frozen=True, slots=True)
class HybridCorrectionStep:
    """One controller-checkpointed phase of a delayed correction."""

    phase: Literal["select", "delete", "prepare", "restore"]
    correction: DelayedCorrection

    def execute(self, executor: object) -> None:
        method = getattr(executor, "execute_hybrid_correction_step", None)
        if method is None:
            raise RuntimeError("Hybrid correction step requires a Hybrid correction executor.")
        method(self)


def build_hybrid_run_plan(
    text: str,
    *,
    run_id: str,
    profile: str,
    typo_rate: float,
    seed: int | None,
    recognition_words: int = 4,
) -> HybridRunPlan:
    """Plan deterministic local and delayed fixes without emitting navigation.

    A delayed fix is scheduled only when a later word exists in this run.  Its
    final event is placed before the run boundary; otherwise the existing local
    suffix rewrite is used.  This guarantees the final rendered text equals
    ``text`` and no correction needs to leave the active run.
    """

    selected = get_profile(profile)
    rng = random.Random(seed)
    chunks = _split_chunks(text)
    word_indices = [index for index, (_, is_word) in enumerate(chunks) if is_word]
    word_number_by_chunk = {chunk_index: number for number, chunk_index in enumerate(word_indices)}
    events: list[TypeSegment | Pause | LocalCorrection | DelayedCorrection] = []
    pending: list[tuple[int, DelayedCorrection]] = []
    rendered_offset = 0

    for chunk_index, (chunk, is_word) in enumerate(chunks):
        if not is_word:
            events.append(TypeSegment(chunk))
            rendered_offset += len(chunk)
            continue

        word_number = word_number_by_chunk[chunk_index]
        mutation = _mutation_for_word(chunk, selected, typo_rate, rng)
        if mutation is None:
            events.append(TypeSegment(chunk))
            rendered_offset += len(chunk)
        elif _may_delay(word_number, len(word_indices), selected, rng):
            delay = rng.randint(1, min(recognition_words, len(word_indices) - word_number - 1))
            wrong_start = rendered_offset
            events.append(TypeSegment(mutation.mutated_word))
            rendered_offset += len(mutation.mutated_word)
            pending.append(
                (
                    word_number + delay,
                    DelayedCorrection(
                        run_id=run_id,
                        target_start=wrong_start,
                        target_end=wrong_start + len(mutation.mutated_word),
                        expected_wrong_text=mutation.mutated_word,
                        correct_text=mutation.word,
                        return_offset=0,
                        delay_words=delay,
                    ),
                )
            )
        else:
            events.append(LocalCorrection(mutation.mutated_word, mutation.word))
            # After the local repair the stream contains the intended word.
            rendered_offset += len(mutation.word)

        due = [item for item in pending if item[0] == word_number]
        pending = [item for item in pending if item[0] != word_number]
        for _, correction in due:
            # A short deterministic proofreading pause makes realization visible.
            events.append(Pause(rng.uniform(selected.thinking_pause_min, selected.thinking_pause_max)))
            events.append(
                DelayedCorrection(
                    run_id=correction.run_id,
                    target_start=correction.target_start,
                    target_end=correction.target_end,
                    expected_wrong_text=correction.expected_wrong_text,
                    correct_text=correction.correct_text,
                    return_offset=rendered_offset,
                    delay_words=correction.delay_words,
                )
            )

    if pending:
        # Appending a local rewrite here would duplicate an already typed word.
        raise RuntimeError("A delayed correction was scheduled beyond its run.")

    return HybridRunPlan(run_id=run_id, intended_text=text, events=tuple(events))


def _mutation_for_word(
    word: str,
    profile: BehaviourProfile,
    typo_rate: float,
    rng: random.Random,
) -> TypoMutation | None:
    effective_rate = min(0.10, max(0.0, typo_rate) * profile.typo_rate_multiplier)
    if len(word) < 2 or rng.random() >= effective_rate:
        return None
    mutation = _choose_typo_mutation(word, rng)
    # Transposing two identical letters does not create a typo.
    return mutation if mutation and mutation.mutated_word != word else None


def _may_delay(word_number: int, total_words: int, profile: BehaviourProfile, rng: random.Random) -> bool:
    # Preserve an immediate/local majority for careful and precise profiles;
    # delayed behavior is only possible when another word remains in this run.
    return word_number < total_words - 1 and rng.random() >= profile.immediate_correction_probability


def _split_chunks(text: str) -> list[tuple[str, bool]]:
    if not text:
        return []
    chunks: list[tuple[str, bool]] = []
    current = [text[0]]
    current_is_word = text[0].isalpha()
    for character in text[1:]:
        is_word = character.isalpha()
        if is_word == current_is_word:
            current.append(character)
            continue
        chunks.append(("".join(current), current_is_word))
        current, current_is_word = [character], is_word
    chunks.append(("".join(current), current_is_word))
    return chunks


__all__ = [
    "DelayedCorrection",
    "HybridCorrectionStep",
    "HybridRunPlan",
    "LocalCorrection",
    "TypeSegment",
    "build_hybrid_run_plan",
]
