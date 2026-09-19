# Delayed Hybrid correction architecture

Hybrid can make a typo inside one formatted source run, type additional text,
then visibly correct that earlier word without using keyboard navigation. This
remains experimental Word automation; it is not evidence of human authorship
and does not provide arbitrary-DOCX fidelity.

## Ownership model

Each typed Hybrid run owns a ledger containing its document start, logical text
caret, validated Word boundary map, rendered text, and table-cell identity when applicable. Delayed fixes
are semantic events, not `LEFT`, `END`, `CTRL+SHIFT+LEFT`, or other navigation
keypresses. An event records the run identity, wrong-text span, expected wrong
text, intended replacement, realization delay, and continuation position.

Before a correction, Hybrid verifies the active document, editability, main
story, foreground focus, collapsed owned caret, rendered run prefix, target
range text, and (for cells) the cell content bounds excluding Word's end marker.
It builds a fresh Word range only for the verified target. A mismatch stops the
run; Hybrid never guesses a new location.

## Visible correction sequence

1. Hybrid selects the exact wrong word through Word COM.
2. It sends one visible `BACKSPACE` to delete that selection.
3. It reapplies the source run's direct formatting and visibly retypes the
   intended word with the configured timing.
4. It validates the updated ledger and returns the collapsed caret to the
   continuation position through COM.

The keyboard executor never receives navigation, selection, clipboard, or
generic delete actions for a delayed correction. Corrections cannot leave the
current run, paragraph, or supported table cell.

## Behaviour and timing

The planner uses the configured profile, typo rate, and deterministic seed. It
retains local immediate whole-word rewrites and may schedule an adjacent-key,
transposition, or duplicate-character mistake for realization after one to four
later words in the same run. The realization pause is profile-derived. If a
correction cannot be realized before the run ends, it falls back to local
correction; Hybrid never intentionally leaves source text incorrect.

Variable-length replacements rebase later planned correction offsets. The lease
maps those logical offsets to fresh Word story positions after every visible
mutation. It accepts only line-break normalization and the explicit Word
AutoFormat projection of source `--` to one `U+2013` or `U+2014` dash. Any other
raw-text, selection, story, document, or ownership mismatch fails closed rather
than attempting keyboard navigation or applying a caret tolerance.

## Pause, stop, and recovery

Selection, deletion, formatting, retyping, and caret restoration are separate
controller steps. `PAUSE` and the configured pause binding can stop at those
boundaries; after resume the owned run is revalidated. `CTRL+PAUSE` and the
configured stop binding halt before the next step. A stop or failure may leave a
partially modified document. Inspect it and use Word's Undo (`Ctrl+Z`) manually
if desired; AutoTyper never saves, rolls back, or performs automated Undo.

## Boundaries

Delayed corrections are supported only inside one non-empty Hybrid run in the
main document story. They do not support cross-run, cross-paragraph,
cross-cell, merged-table, nested-table, or navigation-based correction. A
disposable live Word test remains required for any Word-version, keyboard-layout,
or complex-Unicode scenario before relying on this experimental feature.
