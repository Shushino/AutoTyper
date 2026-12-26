"""Hybrid timing. Only the semantic planner may introduce typing mistakes."""

from __future__ import annotations

import random
from dataclasses import dataclass, field, replace
from os.path import commonprefix

from .actions import KeyPress, Pause, TypeText
from .behaviour.profiles import get_profile
from .behaviour.timing import clamp, punctuation_delay, sample_word_boundary_delay
from .hybrid_corrections import (
    DelayedCorrection, HybridCorrectionStep, HybridRunPlan, LocalCorrection, TypeSegment,
)


@dataclass(frozen=True)
class Personality:
    fatigue: float = 0.20
    break_chance: float = 0.012
    recognition_words: int = 7
    early_fix: float = 0.65
    review_chance: float = 0.04

    def __post_init__(self):
        if not all(0 <= x <= 1 for x in (self.fatigue, self.break_chance, self.early_fix, self.review_chance)):
            raise ValueError("Fatigue, break chance and early fix must be between 0 and 1")
        if not 1 <= self.recognition_words <= 20:
            raise ValueError("Recognition distance must be between 1 and 20 words")


@dataclass
class Rhythm:
    personality: Personality
    characters: int = 0
    vocabulary: set[str] = field(default_factory=set)

    def factor(self, text):
        fatigue = 1 + self.personality.fatigue * min(1, self.characters / 6000)
        self.characters += len(text)
        if text.isalpha():
            word = text.casefold()
            familiar = word in self.vocabulary or word in {"the", "and", "for", "to", "of", "in", "a"}
            self.vocabulary.add(word)
            return fatigue * (0.90 if familiar else 1 + min(0.35, max(0, len(word) - 5) * 0.05))
        return fatigue * (1.25 if any(c.isdigit() or c in "=+*/^%" for c in text) else 1)


def render_run_plan(plan: HybridRunPlan, profile: str, wpm: float, seed: int | None, *,
                    boundary=False, rhythm: Rhythm | None = None, context=None) -> list[object]:
    """Render one owned run, keeping timing randomness independent of typo selection."""
    rng = random.Random(seed)
    style = get_profile(profile)
    baseline = 12.0 * style.speed_multiplier / wpm
    # Keep the fast safety floor. At slow speeds the requested baseline must
    # still be possible, even if it exceeds the ordinary profile ceiling.
    ceiling = max(style.max_character_delay, baseline * 1.5)
    actions: list[object] = []
    pace = 1.0

    def type_text(text: str, following: str = "") -> None:
        nonlocal pace
        factor = rhythm.factor(text) if rhythm else 1
        if rhythm and context:
            factor *= {"heading": 1.14, "table": 1.10, "reference": 1.18,
                       "equation": 1.4, "url": 1.25, "title": 1.18,
                       "slide": 1.06, "notes": .96, "chart": 1.15, "diagramData": 1.12,
                       "formula": 1.45, "cell": 1.08}.get(context, 1)
            factor *= 1 + 0.15 * max(0, 1 - rhythm.characters / 200)
        if rhythm and text.isalpha() and rng.random() < rhythm.personality.break_chance:
            actions.append(Pause(rng.uniform(1.2, 4.8)))
            if context:
                rhythm.characters = max(0, rhythm.characters - 80)
        if text.isalpha():
            # Nearby words share a tempo, with modest bursts and hesitations.
            pace = clamp(1 + 0.55 * (pace - 1) + rng.gauss(0, style.jitter_stddev), 0.65, 1.55)
        for i, char in enumerate(text):
            next_char = text[i + 1:i + 2] or following
            delay = clamp(baseline * factor * rng.gauss(pace, style.jitter_stddev),
                          style.min_character_delay, ceiling * max(1, factor))
            if char == " ":
                delay += sample_word_boundary_delay(rng, style)
            elif char in ".?!,;:":
                # A decimal point, URL separator or middle of an ellipsis
                # isn't a sentence boundary.
                if not next_char or next_char.isspace() or next_char in "'’”)]\"":
                    delay += punctuation_delay(char, style) * rng.uniform(0.75, 1.25)
                    if char in ".?!" and rng.random() < style.thinking_pause_probability:
                        delay += rng.uniform(style.thinking_pause_min, style.thinking_pause_max)
            actions.extend((TypeText(char), Pause(delay)))

    # Coordinates use the uncorrected stream. Shift only later regions, but
    # account for every completed length change when returning to the tail.
    executed_regions: list[tuple[int, int]] = []
    total_length_delta = 0
    for index, event in enumerate(plan.events):
        if isinstance(event, TypeSegment):
            following = plan.events[index + 1] if index + 1 < len(plan.events) else None
            next_char = following.text[:1] if isinstance(following, TypeSegment) else ""
            type_text(event.text, next_char)
        elif isinstance(event, Pause):
            actions.append(event)
        elif isinstance(event, LocalCorrection):
            shared = len(commonprefix((event.wrong_text, event.correct_text)))
            wrong = event.wrong_text
            if rhythm and rng.random() < rhythm.personality.early_fix:
                wrong = wrong[:shared + 1]
            type_text(wrong)
            actions.append(Pause(rng.uniform(style.thinking_pause_min, style.thinking_pause_max)))
            for _ in wrong[shared:]:
                actions.extend((KeyPress("BACKSPACE"), Pause(rng.uniform(0.045, 0.105))))
            type_text(event.correct_text[shared:])
        elif isinstance(event, DelayedCorrection):
            shift = sum(delta for end, delta in executed_regions if end <= event.target_start)
            correction = replace(
                event,
                target_start=event.target_start + shift,
                target_end=event.target_end + shift,
                return_offset=event.return_offset + total_length_delta,
            )
            actions.append(HybridCorrectionStep("select", correction))
            actions.append(HybridCorrectionStep("delete", correction))
            actions.append(HybridCorrectionStep("prepare", correction))
            type_text(correction.correct_text)
            actions.append(HybridCorrectionStep("restore", correction))
            delta = len(correction.correct_text) - len(correction.expected_wrong_text)
            executed_regions.append((event.target_end, delta))
            total_length_delta += delta
        else:
            raise TypeError(f"Unknown Hybrid plan event: {type(event)!r}")
    if boundary and actions:
        actions.append(Pause(style.newline_pause * rng.uniform(0.65, 1.35)))
        if context and rhythm and rng.random() < rhythm.personality.review_chance:
            actions.append(Pause(rng.uniform(3, 12)))
            rhythm.characters = max(0, rhythm.characters - 250)
    return actions
