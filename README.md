# AutoTyper Studio

AutoTyper Studio is a Windows app that replays typing in Word documents, PowerPoint presentations and Excel workbooks. Choose a typing pace, add optional typos and corrections, and watch the text preview while you work in another app. Studio saves a verified copy and leaves the original unchanged.

**[Download AutoTyper Studio for Windows x64](https://github.com/Shushino/AutoTyper/releases/latest/download/AutoTyperStudio.exe)** · [Release notes and checksum](https://github.com/Shushino/AutoTyper/releases/latest) · [Studio guide](docs/studio.md)

The standalone executable includes Python and Tk. It is unsigned. Modern Office files work without Microsoft Office installed. Older binary files require the corresponding desktop Office app, even for a dry run.

## What's new in 0.30.0

- **Editable drafts.** Close Studio before starting a queue and reopen it to adjust settings or run a dry check. If a dry run fails midway, the full queue stays available.
- **Recovery guidance.** If Studio cannot read a saved checkpoint, it explains how to recover the queue. Restore the original `.atstate` file before resuming, or use **Jobs → Forget saved queue** to start over.
- **Foreground controls.** Keyboard mode checks the destination window before sending each key down. Hybrid tracks Word positions across emoji and other characters that occupy two UTF-16 units.

## Your first background job

1. Open `AutoTyperStudio.exe` and click **Browse**. Select one or more trusted Office files. You can also drop files onto the executable.
2. Check **New copy**. Studio suggests a filename ending in `_typed` beside each original. The field edits the first destination. Open **Jobs** to review the queue.
3. Choose a profile and speed in words per minute. Set **Typo rate (%)** to `0` for a run without simulated mistakes.
4. Click **Dry run** to check the queue without waiting through typing delays or saving final copies.
5. Click **Start typing**. You can switch apps while Studio works. When you see **Saved and verified**, use **Open copy** or **Folder** to inspect the result.

Studio replays edits in memory. The preview shows text progress. To see characters appear inside a live Word window, use [foreground Hybrid](docs/hybrid-mode.md).

### Resume after a shutdown

Close Studio and wait for it to finish stopping before shutting down. You can also click **Stop** and wait for **Stopped**. Leave the originals, destination folders and `.atstate` file in place.

Reopen Studio under the same Windows account and click **Resume**. Studio restores the file order, destinations, typing settings and saved progress. It skips completed files, restarts the unfinished text segment and continues through the queue. Playback only starts when you click the button.

- **Jobs → Forget saved queue** clears the saved session and keeps your documents and individual checkpoints.
- **Resume checkpoint** is for a compatible single-file checkpoint without a saved queue. See [recovery instructions](docs/studio.md#recovery-and-output).
- The queue journal in `%APPDATA%\AutoTyper\studio-queue.json` contains file paths and settings. Keep it and your checkpoints private.

## Supported Office files

| Application | Input | Output | What Studio replays |
| --- | --- | --- | --- |
| Word | `.docx` including Strict, `.doc` | `.docx` | Paragraphs, tables, headers, footers, notes, equations and supported text boxes |
| PowerPoint | `.pptx`, `.ppt` | `.pptx` | Slide titles, grouped shapes, tables, speaker notes, supported SmartArt text and chart labels |
| Excel | `.xlsx`, `.xls` | `.xlsx` | Cell text, shared strings, stored numbers and dates, formulas, calculated columns and validation expressions |

Studio preserves the Office package around the replayed text, including images, styles and embedded objects. It keeps deliberate typos out of Excel formulas. It does not recalculate workbooks, refresh linked data or run slide animations.

**What verification means.** Studio checks the replayed text and compares the rebuilt package with its source before publishing a new file. For legacy inputs, the comparison uses a temporary Office conversion. Conversion can change layout. Fonts, printer settings and Office versions can also affect rendering. For a page-by-page check, see [visual verification](docs/studio.md#optional-visual-verification).

Use trusted files only. Signed and macro-enabled packages are unsupported. Studio rejects packages above 20,000 entries, 128 MiB per uncompressed part or 512 MiB total uncompressed. Studio does not sanitize Office documents.

In the [Windows compatibility tests](docs/compatibility.md), Studio verified 15 copies and left all originals unchanged. At 120 DPI, 51 of 52 printed pages matched exactly. The remaining page contained a legacy DOC picture that also rendered differently after Word's own DOCX conversion.

## Choose how to run AutoTyper

| Goal | Mode | Where the result goes |
| --- | --- | --- |
| Keep using your computer during playback | Studio or `--target hybrid --background` | A new Office file |
| Type text into the focused application | `--target keyboard` (CLI default) | The active window. Lists and tables become text, and images are omitted. |
| Insert a DOCX using Word's native import | [`--target word`](docs/word-mode.md) | An open Word document, without typing delays or simulated mistakes |
| Watch text appear in Word with supported formatting and structures | [`--target hybrid`](docs/hybrid-mode.md) | An open Word document using Word automation and real keyboard input |

**Foreground safety.** Test with a disposable destination. Keyboard and foreground Hybrid send actual keystrokes, so keep the intended window focused. The default controls are **Pause/Break** to pause or resume and **Ctrl+Pause/Break** to stop. Studio uses its own buttons. Native Word insertion does not use typing hotkeys.

For either foreground Word mode, open desktop Word and place a collapsed caret in the editable document body. Inspect and save the result yourself. A stop can leave partial edits. Studio's queue recovery applies only to background jobs.

## Run from source

Use Python 3.11 or newer on Windows. From the repository root in PowerShell, create an isolated environment and launch Studio.

```powershell
python -m venv .venv
$python = ".\.venv\Scripts\python.exe"
& $python -m pip install -e ".[dev]"
& $python -m autotype --gui
```

### Command-line examples

These examples use the same PowerShell session. Replace the sample filenames with your own. The first two commands are dry runs. The third creates a new workbook and requires an unused output path.

```powershell
& $python -m autotype "Hello world" --dry-run --profile natural --seed 42

& $python -m autotype --target hybrid --background --file .\slides.pptx --dry-run

& $python -m autotype --target hybrid --background --advanced `
    --file .\hours.xlsx --output .\hours_typed.xlsx `
    --profile careful --speed 55 --typo-rate 0.035 --seed 42 --progress
```

For a live keyboard run, start the countdown and switch to a blank text editor before it ends.

```powershell
& $python -m autotype "Hello world" --target keyboard --countdown 5 --speed 40
```

### Timing and settings

- Choose `precise`, `natural` (default), `careful` or `fast`. Pauses, corrections and profile settings affect actual duration.
- Studio uses percentages. **3.5%** in Studio corresponds to `--typo-rate 0.035` on the CLI. Set a fixed `--seed` for repeatable plans with the same input, settings and engine version.
- `--advanced` enables session-aware Hybrid timing. The [Studio guide](docs/studio.md) covers fatigue, breaks, correction distance and CLI checkpoints.
- CLI flags override saved settings in `%APPDATA%\AutoTyper\config.json`, which override built-in defaults. Use `--show-config` to inspect them, `--save-config` to persist changes or `--config` to choose another file. Studio presets are stored separately.
- Run `& $python -m autotype --help` for all options, including custom foreground hotkeys.

## Development and testing

```powershell
& $python -m pytest -ra
```

Live Word integration tests are opt-in because they interact with a running Word instance. Start with the automated suite and read the [Hybrid guide](docs/hybrid-mode.md) before enabling live tests.

With PyInstaller installed, you can test the packaged executable as part of a build. Supply a folder of trusted Office files. The script runs the EXE in dry-run mode and writes the checksum after the check succeeds.

```powershell
.\build-studio.ps1 -OutputDirectory .\dist -FixtureDirectory C:\Test\OfficeOriginals
```

- [Project guide](PROJECT_GUIDE.md) — architecture, source map, verification and review priorities
- [Studio guide](docs/studio.md) — background playback, recovery, executable builds and PDF comparison
- [Native Word insertion](docs/word-mode.md) and [foreground Hybrid](docs/hybrid-mode.md) — setup, supported structures and limitations
- [Delayed correction architecture](docs/delayed-correction-architecture.md) — how corrections track text positions
