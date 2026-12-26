# AutoTyper Studio

Double-click **AutoTyper Studio.pyw** in the project folder or run
`python -m autotype --gui`. The Windows Python installation needs Tk.
The installed shortcut command `autotype-studio` becomes available after
`python -m pip install -e .`.

## Type while using another app

1. Choose a DOCX (including Strict) or a trusted legacy DOC. Studio suggests a new file ending in `_typed.docx`.
2. Choose a profile and click **Dry run**. This runs the actions without
   sleeping, checks a temporary output against the original and displays a
   text excerpt. It leaves the destination and recovery file untouched.
3. Click **Start typing**. Switch apps whenever you like. Studio shows the
   text in progress. Use Pause, Resume or Stop inside the window.
4. Wait for **Saved and verified**. Open the new file in Word to see the layout.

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
and foreground engines may segment the document differently.

Net WPM measures five characters per word. Planned pauses exclude processing,
filesystem time and manual pauses. ETA uses measured progress. Saved GUI
profiles are in `%APPDATA%/AutoTyper/studio-presets.json`.

## Recovery and output

Studio writes an `.atstate` file beside the destination after each completed
text segment. Keep the original unchanged and choose the same output name,
settings and seed. Select **Resume checkpoint**. The engine verifies the
source and settings, rebuilds the completed prefix without delays, checks
its digest and starts at the first unfinished segment. A partial segment
starts over. A checkpoint contains settings and hashes, not document text.
After a successful run the checkpoint remains available. Use a different
new name for a new job. Existing documents are never replaced.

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
