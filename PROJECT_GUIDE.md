# AutoTyper Studio 0.26.1

## What the program does

AutoTyper is a Windows Python application for playing back text with adjustable
timing, deliberate mistakes and corrections. It can type into an active window,
drive Microsoft Word, or create a separate Office file while the user works in
another application. Studio is the Tk desktop interface for background jobs.

The key distinction for reviewers is where typing happens. Studio simulates
the edits in memory. Its preview shows progress. It does not send keystrokes
to Word, Excel or PowerPoint, record a video or create a human editing history.
The foreground engines have different capabilities and risks.

## Choose an execution mode

| Mode | Input and destination | What happens |
| --- | --- | --- |
| Keyboard | Text or supported document text into the focused app | Sends real keyboard actions. Tables and lists are simplified. |
| Native Word | DOCX into an open Word document | Uses Word's native insertion. No paced typing. |
| Foreground Hybrid | Word content into an editable Word document | COM builds supported structures. Keyboard events type visible text. Keep Word focused. |
| Studio or Hybrid background | Supported Office file to a new file | Replays text inside an Office package, verifies the result and publishes a new copy. |

Use a disposable document for foreground tests. The active application may be
modified before a run stops. Never run a keyboard test against a real message,
terminal or document containing unsaved work.

## A first run

1. Launch the Windows executable, or follow the source setup below.
2. Browse for one or more trusted files. Studio suggests a new name ending
   in `_typed`. Check the destination folder and use **Jobs** to inspect the queue.
3. Choose a typing profile, speed in words per minute, typo percentage and
   random seed. The same settings apply to the queue. A fixed seed makes
   comparisons within the same engine and version repeatable.
4. Click **Dry run**. This skips timing waits and verifies a temporary copy.
   It does not test the actual elapsed time or the rendered page layout.
5. Click **Start typing**. The preview shows current text, progress and
   correction statistics. **Open copy** opens the latest completed output.

The GUI uses percentages. A typo setting of 3.5 corresponds to 0.035 on the
CLI. It is a probability, so a short document may have no mistakes. Profiles,
punctuation, vocabulary, technical content, fatigue and optional review pauses
all affect the time estimate. Pausing is distinct from stopping a job.

## How background playback works

1. `autotype/office.py` maps extensions to Word, PowerPoint or Excel.
   Modern Office files are ZIP packages containing XML, relationships and media.
   Legacy inputs are converted from a temporary snapshot with desktop Office.
2. `background.Package` records the source digest, validates the archive,
   and asks the adapter to identify editable text in playback order. Adapters
   retain the original XML nodes and lengths. Shared strings can be played
   multiple times without allocating a new source entry for each occurrence.
3. `hybrid_corrections.py` plans text, local corrections and delayed corrections.
   `hybrid_timing.py` assigns delays and renders actions. A private buffer
   checks the selected text, edits and final caret position. Formula segments
   disable deliberate typos.
4. Verified text is written back into its original nodes. Images, formatting,
   relationships and embedded objects stay in the package. An unchanged
   object in the output does not imply that Studio independently recreated it.
5. The engine checks the source again and saves to a temporary candidate.
   It compares part names, normalized editable XML and remaining part bytes
   against the input package. It publishes only after verification and a
   final stop check. Existing output files are never intentionally replaced.

### Format-specific behaviour

| Format | Played content | Important boundaries |
| --- | --- | --- |
| DOCX, including Strict | Paragraphs, tables, headers, footers, notes, equations and supported text boxes | Formatting fragments can be joined for timing. Objects and breaks separate regions. Alternate drawing representations should play only once. |
| PPTX | Titles, nested groups, ordinary shape text, tables, notes, supported SmartArt and chart labels | Follows presentation relationships and stored order with title priority. Does not execute animations or embedded objects. |
| XLSX | Sheets, cells, shared and inline strings, numbers, stored formulas, supported table and validation expressions | Cached results are preserved. Studio does not calculate formulas, refresh data or act as a spreadsheet editor. |
| DOC, PPT, XLS | Converted to DOCX, PPTX or XLSX before playback | Requires the corresponding installed Windows Office app even during dry runs. Verification uses the converted snapshot. Legacy layout can change. |

Use trusted inputs. This is not a document sanitizer. Macro-enabled and signed
packages are unsupported. Office can recalculate fields, change pagination or
render differently depending on available fonts, printer settings and version.

## Recovery after closing Studio

For a planned shutdown, close Studio and let it finish stopping, or press
**Stop** and wait for **Stopped**. Keep the original files and output paths
unchanged. On the same Windows profile, open the updated Studio and click
**Resume**. Nothing starts automatically.

| State | Where it lives | What it restores |
| --- | --- | --- |
| Queue journal | `%APPDATA%/AutoTyper/studio-queue.json` | Ordered source and destination paths, completed job position, typing settings, preset name and publication receipt |
| Active checkpoint | `.atstate` beside the destination | Source and settings identity, completed segment count and prefix digest |
| Presets | `%APPDATA%/AutoTyper/studio-presets.json` | Named typing preferences |

The unfinished segment restarts. Completed files are skipped. When a crash
occurs between publication and recording completion, a matching output digest
allows the queue to advance. A process lock prevents two windows from running
the same saved queue. The journal contains private paths. Exclude it, presets,
checkpoints and real documents from shared review bundles.

**Jobs → Forget saved queue** removes the journal while retaining individual
checkpoints and files. For a compatible checkpoint created without a journal,
select the same input, destination and settings, then use **Resume checkpoint**.
Version 1 checkpoints require an older compatible build.

## Source map

| Start here | Responsibility |
| --- | --- |
| `AutoTyper Studio.pyw`, `autotype/gui.py`, `studio_view.py` | Windows launcher, queue transitions, worker messages, controls and layout |
| `session.py`, `background.py` | Persistent queue, process lock, checkpoint identity, playback buffer, verification and publication |
| `office_*.py`, `relationships.py` | Format traversal, drawing objects, package relationships and legacy conversion |
| `actions.py`, `behaviour/`, `hybrid_corrections.py`, `hybrid_timing.py` | Action model, profiles, typing mistakes, correction coordinates and timing |
| `cli.py`, `config.py`, `input.py`, `planner.py` | CLI validation, configuration and keyboard input preparation |
| `controller.py`, `executors.py`, `focus.py`, `hotkeys.py` | Foreground execution, cancellation, focus and input safety |
| `word.py`, `hybrid_input.py`, `hybrid_runner.py`, `hybrid_word.py` | Native insertion and foreground Word reconstruction |
| `compare.py`, `tests/`, `build-studio.ps1` | Visual comparison, automated checks and standalone build |

## Reproduce locally

Use Windows and Python 3.11 or newer. From the extracted project root in
PowerShell, install into a virtual environment.

```powershell
python -m venv .venv
& .\.venv\Scripts\python.exe -m pip install -e '.[dev,compare,build]'
& .\.venv\Scripts\python.exe -m pytest -ra
& .\.venv\Scripts\python.exe -m autotype --gui
```

For a background check, provide your own trusted fixture. The source ZIP
does not contain personal Office files.

```powershell
& .\.venv\Scripts\python.exe -m autotype --target hybrid --background --file .\sample.docx --dry-run
& .\.venv\Scripts\python.exe -m autotype --target hybrid --background --file .\sample.docx --output .\sample_copy.docx --advanced --seed 42
```

To build the EXE, activate the environment so the build script resolves the
correct Python. Output goes outside the checkout.

```powershell
. .\.venv\Scripts\Activate.ps1
.\build-studio.ps1 -OutputDirectory "$env:TEMP\AutoTyper-release"
```

The Windows EXE includes Python and Tk. Its unattended `--dry-run` accepts
multiple file arguments and returns an exit code. See [Studio](docs/studio.md)
for detailed usage, [Hybrid](docs/hybrid-mode.md) and [Word](docs/word-mode.md)
for foreground limitations, and [corrections](docs/delayed-correction-architecture.md)
for the design history.

## Verification and review priorities

The recovery build passed 325 automated tests on Windows. Three opt-in Word
integration checks were skipped. The restart tests used distinct processes,
including an abrupt termination, rather than a physical power cut. Earlier
Office comparisons found a small chart-height difference converting a legacy
DOC. Render original and output to PDF on the same machine and compare them
with `python -m autotype.compare original.pdf copy.pdf --dpi 120` using Poppler
on PATH. A matching raster cannot establish formula correctness or editability.

For an independent review, start with `tests/test_studio_session.py`,
`test_studio.py`, `test_recovery.py`, `test_background.py` and `test_office.py`.
Prioritize reproducible cases where an interruption loses work, changes a
destination, repeats a completed job or affects a user's Office session.
Check malformed package handling, repeated relationships, very large files,
formula caches and ordering across nested objects. Separate verified defects
from untested hypotheses. For each finding, include the file and function,
reproduction steps, expected and observed results and a regression test.
