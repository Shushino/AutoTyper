# Hybrid mode (experimental)

Hybrid mode is the experimental third AutoType target:

```text
DOCX source → Word COM creates supported structure → keyboard types text visibly
```

It is neither a clipboard paste nor proof that a human authored the document.
It is a constrained automation workflow for Windows and an already-running
desktop Microsoft Word instance.

## Prerequisites and safe workflow

1. Open Word normally, without Administrator elevation.
2. Open an editable, unprotected destination document and place a collapsed
   caret in its main document body, outside a table.
3. Open AutoType from a normal, non-Administrator terminal under the same user.
4. During the countdown, switch back to the same Word document with Alt+Tab.
   Leave the caret where you placed it. Hybrid checks the destination again
   before making changes, even when the first item is an image or table.
   With `--countdown 0`, Word must already be in the foreground.
5. Keep Word in the foreground throughout visible typing. Hybrid does not
   activate arbitrary windows when focus is lost.
6. Review the DOCX source without contacting Word:

   ```text
   autotype --file source.docx --target hybrid --dry-run
   ```

7. Run the experimental workflow:

   ```text
   autotype --file source.docx --target hybrid
   ```

If Word is open but attachment fails, a privilege-level mismatch is a likely
possibility. Reopen both Word and AutoType normally before retrying.

## What it supports

- normal paragraphs and built-in Heading styles where available;
- paragraph alignment, basic indentation, point and multiple line spacing;
- manual page and line breaks, page-break-before, paragraph spacing and keep settings;
- supported character and paragraph properties inherited through base styles.
  Direct settings, including false and zero, take precedence. The result uses
  effective formatting without installing custom styles in the destination;
- page dimensions and margins from a single section when the destination is
  new, empty and unsaved. Existing documents retain their own page setup;
- single-section headers and footers with formatted text, tabs, first-page
  and odd/even variants, header/footer distances, and native Word fields
  (`PAGE`, `NUMPAGES`, `SECTIONPAGES`). Hybrid reads the field instructions,
  discards cached results and lets Word calculate numbers for the output.
  Decimal, Roman and alphabetic section numbering and explicit starting
  numbers are supported. Use a fresh blank, unsaved Word document for these
  files. Hybrid refuses to overwrite existing header or footer content;
- native heading-based tables of contents, generated after typing from the
  destination's headings. Use a blank document to avoid including unrelated
  existing headings. Word recalculates pages and links for the destination.
  Cached entries and custom TOC layouts are not copied;
- direct run-level bold, italic, underline, font name, point size, explicit RGB
  colour, superscript, subscript, and strikethrough. Hybrid also reads
  kerning thresholds and common ligature settings from runs and styles,
  including explicit settings that turn these features off. To reduce
  changes in justified text when Word merges adjacent runs, Hybrid can
  apply two neutral character styles (`AutoTyper Span 1` and
  `AutoTyper Span 2`) to matching typed ranges before generating the
  contents. Source editing identifiers are never copied. Existing styles
  with these names are left alone.
- single-level native bullet and numbered lists, with logical list isolation:
  direct Word numbering (`numPr`/`numId`) is recognised alongside classic
  `List Bullet`/`List Number` styles; every numbered `numPr` paragraph is
  applied with an explicit, verified start value (Word's nearest-list
  continuation is never relied upon), so a `numId` group keeps its logical
  numbering across interruptions; style-based groups restart at 1;
- rectangular, unmerged tables with one paragraph per cell, supported source
  widths, fixed layout, table alignment, cell vertical alignment, rows
  marked to stay on one page, and visible borders;
- internal inline pictures in paragraphs and supported table cells, in source
  order and with their OOXML display dimensions;
- floating body pictures with numeric horizontal and vertical offsets. Horizontal
  references include page, margin, column and character. Vertical references
  include page, margin, paragraph and line. Supported wrapping includes square,
  top and bottom, behind text, and in front of text;
- visible character-by-character typing with configured profile, speed, seed,
  pauses, `PAUSE`/`CTRL+PAUSE` controls, and persistent custom hotkeys;
- bounded-local typo correction, including delayed realization within one
  active Hybrid run. A wrong word can be typed, followed by later text, then
  selected and visibly corrected with Backspace and retyping.

## What it does not support

Hybrid rejects a source before modifying Word when it finds unsupported fields,
graphics or tables inside headers and footers, multi-section headers or
numbering, nested or merged tables, multi-paragraph table
cells, nested numbering levels, or paragraph numbering it cannot resolve.
Aligned or tightly wrapped floating images, anchored pictures inside tables,
externally linked, malformed, and otherwise unsupported pictures
are skipped with a warning while neighboring text continues.
It does not promise custom styles/templates, theme or automatic font
colours, advanced typography, nested/custom lists, multiple sections, image
effects, arbitrary shapes,
text boxes, comments, tracked changes, macros, bookmarks, or arbitrary-DOCX/
pixel-perfect fidelity. Every numbered list is applied with Word's default
decimal markers: source numbering formats such as `lowerLetter` are
approximated as decimal numbers, and custom `lvlText` markers are not
replicated.

### Timing and corrections

Try a repeatable preview before giving Word the keyboard.

```powershell
python -m autotype --target hybrid --file .\report.docx --profile natural --speed 55 --typo-rate 0.035 --seed 42 --dry-run
```

The preview reports planned pauses and immediate and delayed corrections.
Review both image and content warnings. Skipped equations, footnotes,
endnotes and tracked insertions can leave gaps even when typing completes.
For legacy `.doc` input, close the source document before conversion.
Hybrid checks the running Word instance for an open source and temporarily
disables macros for the automated open, restoring the previous setting afterward.
Keep the same seed, source and settings for the live run. Actual elapsed
time includes the countdown, keyboard dispatch, Word synchronization and
layout work. WPM sets a baseline of five characters per word. Profile speed
multipliers, minimum delays, punctuation and corrections affect the result.
High WPM values eventually reach the minimum delay for the chosen profile.

Adjacent words share a changing pace. Sentence pauses vary, and a decimal
point inside a number does not trigger a sentence pause. A line or paragraph
ending adds a pause. An immediate correction keeps the matching prefix,
pauses briefly, then backspaces and retypes the differing suffix.

Hybrid delayed corrections use Word COM only to select an already-verified
wrong word, then use visible keyboard Backspace and retyping. They never send
keyboard navigation or selection shortcuts, and cannot cross a run, paragraph,
or table-cell boundary. If the expected text, owned caret, range, cell, or
document state cannot be verified, Hybrid stops safely. See
[Delayed correction architecture](delayed-correction-architecture.md).
With typos enabled or a sync trace active, Hybrid checks Word after each
visible mutation and checks focus before typing or correcting. For
typo-free runs on Word windows with a usable handle,
Hybrid checks the foreground window before every character and verifies the
owned text and caret at most every 16 characters, at run boundaries and on
resume. A change within the same window may take up to 16 characters to detect.
Use a sync trace for per-character checking. The only additional text projection allowed is source
`--` becoming one Word typographic dash (`U+2013` or `U+2014`); other text or
ownership drift remains fail-closed.

When investigating a live synchronization stop, an opt-in trace can be written
to a new JSONL file:

```text
autotype --file source.docx --target hybrid --hybrid-sync-trace sync.jsonl
```

The trace is live-Hybrid only, is not persisted in configuration, keeps at most
512 bounded state records, and never overwrites an existing file. It records
logical/Word boundary windows, selection and story positions, projection
classification, text lengths/hashes, and short excerpts needed to diagnose the
current run. Trace-write failures never replace the original Hybrid failure.
The trace is diagnostic evidence, not permission to accept another Word
AutoCorrect or automatic-numbering transformation.

Inside a projected double hyphen, the boundary before the first logical `-`
and the boundary after the second logical `-` map to physical Word positions.
The boundary between the two logical characters is explicitly unaddressable;
selection, deletion, backspace, and caret restoration through it stop safely.

Hybrid accepts legacy `.doc` input by opening it read-only in an already-running
Word instance, converting it to a private temporary `.docx`, and deleting the
temporary copy after parsing/execution. The original `.doc` is never modified.
Hybrid dry-runs of `.doc` therefore require Word; ordinary `.docx` dry-runs do
not contact Word.

The default controls are `PAUSE` for pause/resume and `CTRL+PAUSE` for
emergency stop. Values can be persisted as `hotkeys.pause` and `hotkeys.stop`
in configuration schema version 2 or overridden per invocation with
`--pause-key` and `--stop-key`; precedence is CLI, then config, then defaults.
For laptops without a dedicated Pause/Break key, an example is `F9` and
`CTRL+SHIFT+F9`. Risky bindings remain allowed but produce a warning because
keyboard polling cannot distinguish matching generated input. F8 and F12 are
not the defaults because Word uses them for useful editing commands.

## Safety and recovery

Hybrid attaches only to Word already running. It never launches, closes, quits,
or saves Word; it does not permanently modify global Word settings, use the clipboard,
automate Undo, use mouse coordinates, click the ribbon, or use image/UI
automation for targeting.

For the duration of a live Hybrid session only, AutoTyper temporarily disables
Word's `AutoFormatAsYouTypeApplyNumberedLists` and
`AutoFormatAsYouTypeReplaceQuotes` and
`AutoFormatAsYouTypeApplyInternetFormatting` options and the text-replacement
switches `Application.AutoCorrect.ReplaceText` and
`Application.AutoCorrect.ReplaceTextFromSpellingChecker`. It also temporarily
disables `Application.AutoCorrect.CorrectSentenceCaps` so Word does not rewrite
the first character of a typed sentence. This prevents literal source text such
as `1. Plain paragraphs`, intentional typos, and other owned text from being
rewritten while it is typed. Each guarded value is captured before any Hybrid
document mutation and restored exactly once after the complete session,
including pause, emergency stop, and failure paths. Missing optional AutoCorrect
members are recorded diagnostically; required option I/O failures fail safely.
These settings are a temporary Hybrid safety measure, not supported Word
automatic-rewrite behavior.

If COM fails, the destination changes, or Word loses foreground focus, Hybrid
stops before the next typing segment where possible and reports its last target.
The document may be partially modified. Inspect it and use Word's **Undo**
(`Ctrl+Z`) manually if needed; AutoType never performs automatic rollback.

Dry-run builds and summarizes the hybrid plan only. It does not import or
contact pywin32/COM and cannot change any Word document.
