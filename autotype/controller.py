from __future__ import annotations

import math
import threading
import time
from dataclasses import dataclass
from enum import Enum, auto
from typing import Callable, Iterable

from .actions import Action, KeyPress, Pause, TypeText
from .config import TypingConfig
from .executors import ActionExecutor


class RunState(Enum):
    IDLE = auto()
    COUNTDOWN = auto()
    RUNNING = auto()
    PAUSED = auto()
    STOPPED = auto()


@dataclass(frozen=True, slots=True)
class RunResult:
    state: RunState
    actions_executed: int
    characters_typed: int


StatusCallback = Callable[[RunState, str], None]


class RunController:
    def __init__(
        self,
        executor: ActionExecutor,
        config: TypingConfig | None = None,
        sleep_fn: Callable[[float], None] = time.sleep,
        monotonic_fn: Callable[[], float] = time.monotonic,
        status_callback: StatusCallback | None = None,
    ) -> None:
        self._executor = executor
        self._config = config or TypingConfig()
        self._sleep = sleep_fn
        self._monotonic = monotonic_fn
        self._status_callback = status_callback

        self._state_lock = threading.Lock()
        self._state = RunState.IDLE
        self._stop_event = threading.Event()
        self._run_gate = threading.Event()
        self._run_gate.set()

    @property
    def state(self) -> RunState:
        with self._state_lock:
            return self._state

    @property
    def config(self) -> TypingConfig:
        return self._config

    def toggle_pause(self) -> None:
        self._transition(None, {RunState.RUNNING, RunState.PAUSED})

    def request_pause(self) -> None:
        self._transition(RunState.PAUSED, {RunState.RUNNING})

    def request_resume(self) -> None:
        self._transition(RunState.RUNNING, {RunState.PAUSED})

    def request_stop(self) -> None:
        self._transition(RunState.STOPPED, {RunState.COUNTDOWN, RunState.RUNNING, RunState.PAUSED})

    def reset(self) -> None:
        with self._state_lock:
            if self._state != RunState.STOPPED:
                raise RuntimeError("reset() is only allowed after STOPPED")
            self._state = RunState.IDLE
            self._stop_event.clear()
            self._run_gate.set()

    def run(self, actions: Iterable[Action | object], countdown_seconds: float | None = None) -> RunResult:
        executed_actions = 0
        typed_characters = 0
        countdown = self._config.countdown_seconds if countdown_seconds is None else countdown_seconds
        initial = RunState.COUNTDOWN if countdown > 0 else RunState.RUNNING
        if not self._transition(initial, {RunState.IDLE}):
            raise RuntimeError("run() requires the controller to be IDLE")
        if countdown > 0:
            if not self._countdown(countdown) or not self._transition(RunState.RUNNING, {RunState.COUNTDOWN}):
                return RunResult(self.state, 0, 0)

        for action in actions:
            if self._stop_event.is_set():
                break
            if not self._wait_until_runnable():
                break

            if isinstance(action, TypeText):
                typed_characters += self._type_text(action.text)
            elif isinstance(action, Pause):
                if not self._sleep_with_checks(action.seconds):
                    break
            elif isinstance(action, KeyPress):
                self._executor.press_key(action.key)
            elif callable(getattr(action, "execute", None)):
                # Target-specific semantic steps are intentionally scheduled at
                # the same pause/stop boundary as ordinary actions.  The
                # controller never needs to know about Word or Hybrid.
                action.execute(self._executor)
            else:  # pragma: no cover - defensive guard
                raise TypeError(f"Unsupported action: {type(action)!r}")

            executed_actions += 1

        self._transition(RunState.IDLE, {RunState.RUNNING, RunState.PAUSED})

        return RunResult(state=self.state, actions_executed=executed_actions, characters_typed=typed_characters)

    def _type_text(self, text: str) -> int:
        typed = 0
        for character in text:
            if self._stop_event.is_set():
                break
            if not self._wait_until_runnable():
                break

            self._executor.type_text(character)
            typed += 1

        return typed

    def _sleep_with_checks(self, seconds: float) -> bool:
        if seconds <= 0:
            return not self._stop_event.is_set()

        deadline = self._monotonic() + seconds
        while self._monotonic() < deadline:
            if self._stop_event.is_set():
                return False
            if self.state == RunState.PAUSED and not self._wait_for_resume():
                return False

            remaining = deadline - self._monotonic()
            if remaining <= 0:
                break
            self._sleep(min(self._config.poll_interval_seconds, remaining))

        return not self._stop_event.is_set()

    def _wait_until_runnable(self) -> bool:
        if self._stop_event.is_set():
            return False
        if self.state == RunState.PAUSED:
            return self._wait_for_resume()
        return self.state == RunState.RUNNING and not self._stop_event.is_set()

    def _countdown(self, seconds: float) -> bool:
        deadline = self._monotonic() + seconds
        next_notice = max(1, math.ceil(seconds))
        self._emit_status(RunState.COUNTDOWN, f"Starting in {next_notice}...")

        while self._monotonic() < deadline:
            if self._stop_event.is_set():
                return False
            if self.state == RunState.PAUSED and not self._wait_for_resume():
                return False

            remaining = deadline - self._monotonic()
            if remaining <= 0:
                break

            whole_seconds = math.ceil(remaining)
            if whole_seconds != next_notice and whole_seconds > 0:
                next_notice = whole_seconds
                self._emit_status(RunState.COUNTDOWN, f"Starting in {next_notice}...")

            self._sleep(min(self._config.poll_interval_seconds, remaining))

        return not self._stop_event.is_set()

    def _wait_for_resume(self) -> bool:
        while self.state == RunState.PAUSED and not self._stop_event.is_set():
            self._run_gate.wait(timeout=self._config.poll_interval_seconds)
        return not self._stop_event.is_set()

    def _transition(self, new_state: RunState | None, allowed_from: set[RunState]) -> bool:
        with self._state_lock:
            if self._state not in allowed_from:
                return False
            if new_state is None:
                new_state = RunState.PAUSED if self._state == RunState.RUNNING else RunState.RUNNING
            self._state = new_state
            if new_state == RunState.STOPPED:
                self._stop_event.set()
            if new_state == RunState.PAUSED:
                self._run_gate.clear()
            else:
                self._run_gate.set()
        self._emit_status(new_state, _friendly_state_message(new_state))
        return True

    def _emit_status(self, state: RunState, message: str) -> None:
        if self._status_callback is not None:
            self._status_callback(state, message)


def _friendly_state_message(state: RunState) -> str:
    if state == RunState.IDLE:
        return "Idle"
    if state == RunState.COUNTDOWN:
        return "Countdown"
    if state == RunState.RUNNING:
        return "Running"
    if state == RunState.PAUSED:
        return "Paused"
    if state == RunState.STOPPED:
        return "Stopped"
    return state.name
