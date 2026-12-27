# AutoTyper Studio

See [compatibility and release checks](compatibility.md) for measured results and limitations.

## Windows release

Download **AutoTyperStudio.exe** from [GitHub Releases](https://github.com/Shushino/AutoTyper/releases).
It includes Python and Tk. Run the EXE directly or drop supported files onto
the executable to preselect them. For an unattended input check use
`AutoTyperStudio.exe --dry-run file1.docx file2.xlsx` and wait for exit.
Code 0 means all verified, 1 means validation failed and 2 indicates missing
arguments or an unsupported extension. This check creates no destination file.
The executable is unsigned. A SHA-256 checksum accompanies each build.

## Resume after restarting

Close Studio and let it finish stopping before shutting down. Alternatively
click **Stop** and wait for **Stopped**. After restarting, open the updated
Studio and click **Resume**. Studio shows the current file, the number of
remaining files and saved segment progress before it starts. Completed files
are skipped. An unfinished segment starts again. Studio never starts typing
automatically on launch.

Keep the source files, output folders and .atstate file in place. Studio
records the ordered paths, current position, typing settings, preset name and
review option under `%APPDATA%/AutoTyper/studio-queue.json`. The journal contains
paths and settings but no document text. It is removed after the queue finishes.
Only one Studio window can run the queue at once. **Jobs → Forget saved queue**
clears the journal without deleting documents or individual checkpoints.
An unstarted selection is saved when you close Studio normally.

To build locally on Windows, install `python -m pip install -e ".[build]"`
and run `.\build-studio.ps1 -OutputDirectory "$env:TEMP\AutoTyper-release"`.

## Running from source

Double-click **AutoTyper Studio.pyw** in the project folder or run
`python -m autotype --gui`. The Windows Python installation needs Tk.
The installed shortcut command `autotype-studio` becomes available after
`python -m pip install -e .`.

## Type while using another app

Studio accepts DOCX (including Strict), PPTX and XLSX, plus trusted legacy
DOC, PPT and XLS. Legacy import needs the corresponding desktop app even
for dry runs. Studio converts a read-only snapshot in a hidden instance.
If PowerPoint is already open, Studio may be unable to isolate it. Save your
work and close PowerPoint before retrying. Use modern files where possible.

**PowerPoint M2–M6** follows presentation order. Title placeholders come
first, followed by other shapes in stored order, including nested groups.
Studio replays text in shapes and tables, supported chart titles, literal
labels, SmartArt data paragraphs and speaker notes. It preserves formatting.
The status shows the slide number. Advanced timing adds slide review pauses.
Fields, masters, layouts, transitions, embedded charts and media are preserved
as package content. It does not click through slides or execute animations.

**Excel M2–M6** follows workbook sheet order and stored row and cell order.
It replays shared strings at each use, inline rich text and literal numbers or
dates in their stored representation. Studio displays cell addresses and
replays stored formula text without simulated typos. It includes validation
expressions and calculated table columns. Advanced timing varies by cell,
sheet change and formula. Cached results, boolean and error cells, shared
formula followers, charts, images and styles are preserved. Studio does
not calculate formulas, interpret number formats or refresh linked data.
Excel may recalculate when the file is opened.

Macro-enabled files are unsupported. Embedded objects stay opaque and are
verified as package parts. Legacy output uses DOCX, PPTX or XLSX respectively.
Verification uses the converted snapshot. Legacy rendering may change.
Foreground Word and keyboard modes do not use these adapters.

1. Browse for one or several supported files. Studio suggests a new name ending
   in `_typed` beside each source.
   **Jobs** lists the queue and session history. The destination field edits
   the first job. Later jobs use their suggested names.
2. Choose a profile and click **Dry run**. This runs the actions without
   sleeping, checks a temporary output against the original and displays a
   text excerpt. It leaves the destination and recovery file untouched.
3. Click **Start typing**. Switch apps whenever you like. Studio shows the
   text in progress. Use Pause, Resume or Stop inside the window.
4. Wait for **Saved and verified**. **Open copy** and **Folder** use the
   most recent successful live result. Stopping or encountering an error halts
   the queue. Click **Resume** to continue.

Studio never uses the desktop keyboard. DOCX playback runs independently of Word.
For DOC, even a dry run needs desktop Word installed. Studio opens a temporary
copy read-only in a separate hidden Word instance with macros disabled, converts
it to DOCX and closes Word before playback. Verification compares the output to
that conversion. Legacy layout may change during conversion. Its text view
does not show page layout. Foreground Hybrid still uses Word COM and Windows
keyboard input, so leave Word focused for those runs. Keyboard hotkeys and
the foreground countdown do not apply in Studio.

## Behaviour

The GUI uses percentages. Its initial 3.5% typo rate is 0.035 on the CLI.
Profiles also scale the probability. Adjust the maximum slowdown over the
first 6,000 typed characters, chance of a 1.2–4.8 second thinking break,
chance of noticing a local typo early and maximum recognition distance in
words. Repetition, technical words, numbers and arithmetic symbols affect
timing. A fixed seed makes a plan repeatable in the same mode. Background
and foreground engines may segment the document differently. Studio joins
formatting fragments within a paragraph for timing and restores each original
text node when saving. Objects, fields and breaks separate typing regions.
Studio starts slightly slower, varies timing for headings, references, tables,
URLs and equations and recovers some speed after breaks. **Review pauses**
adds a 4% chance of a 3–12 second pause at a paragraph boundary.

Net WPM measures five characters per word. Planned pauses exclude processing,
filesystem time and manual pauses. ETA uses measured progress. Saved GUI
profiles are in `%APPDATA%/AutoTyper/studio-presets.json`.

## Recovery and output

Studio writes an `.atstate` file beside the destination after each completed
text segment. For an older checkpoint without a queue journal, keep the
original unchanged and choose the same output name, settings and seed.
Select **Resume checkpoint** for that single file. The engine verifies the
source and settings, rebuilds the completed prefix without delays, checks
its digest and starts at the first unfinished segment. A partial segment
starts over. A checkpoint contains settings and hashes, not document text.
Studio removes its checkpoint after successful publication. Explicit CLI
checkpoints remain available. Version 1 checkpoints predate the new segment
boundaries and require the earlier release to resume. Existing documents
are never replaced. Stop is honored until the final atomic publication.

Background mode types Word and equation text nodes in the main document,
headers, footers, footnotes and endnotes into an in-memory package. It
preserves section properties, merged and nested tables, numbering, style
definitions, wrapping, relationships and media. Remaining parts, including
metadata, comments, links, embedded objects and cached fields, carry over.
Use trusted sources. It does not sanitize input or refresh Word fields.
Before publishing, the engine checks the rebuilt XML and compares remaining
part contents byte for byte. Word may repaginate when fonts or settings change.
Signed and macro-enabled packages are unsupported. For alternate drawing
representations, playback uses the first choice with text or the fallback,
preserving the other branches. Background recovery cannot recover a foreground Word session.

## PowerShell

```powershell
$job = @(
  '--target', 'hybrid', '--background', '--advanced',
  '--file', '.\report.docx', '--output', '.\report_typed.docx',
  '--checkpoint', '.\report_typed.atstate', '--profile', 'natural',
  '--speed', '55', '--typo-rate', '0.035', '--seed', '42', '--progress'
)
python -m autotype @job --dry-run
python -m autotype @job
# Only after an interruption
python -m autotype @job --resume
```

Optional advanced flags are `--fatigue 0.2 --break-chance 0.012 --early-fix
0.65 --recognition-words 7`. They also work with foreground Hybrid.
Background CLI runs can write a new JSON failure report with
`--error-report .\failure.json`. Reports may contain local paths. For
background CLI jobs use Ctrl+C to stop. Recovery requires a checkpoint.

## Optional visual verification

Export both files to PDF with the same Office application and print settings.
Install Pillow with `python -m pip install -e ".[compare]"` and put Poppler's
`pdftoppm` on PATH. Run `python -m autotype.compare original.pdf copy.pdf`.
The command compares all pages at 120 DPI by default. Use `--dpi 300` for
fine image differences. Exit code 0 means the rendered pixels match, 1 means
some differ, and 2 means the comparison could not complete. Matching pixels
at one resolution cannot establish identical geometry or formula behaviour.
