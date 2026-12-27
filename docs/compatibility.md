# Studio compatibility and release checks

## M27–M30 local validation

Windows 11 build 26300, Python 3.12.4, PyInstaller 6.20.0, desktop Word,
Excel and PowerPoint reporting 16.0. These results cover this machine.
No clean Windows image, older Office release or physical keyboard test was used.

| Input | Fixtures | PDF pages matching at 120 DPI |
|---|---:|---:|
| DOCX including Strict, sections, tables, pictures, multilingual text and a 33-page report | 6 | 40 / 40 |
| DOC converted by Word | 1 | 0 / 1 |
| PPTX including grouped shapes and SmartArt | 3 | 5 / 5 |
| PPT converted by PowerPoint | 1 | 1 / 1 |
| XLSX including tables and diagrams | 3 | 4 / 4 |
| XLS converted by Excel | 1 | 1 / 1 |

Studio ran in a hidden Tk window with separate application data. The first job
used 1,000 WPM. The harness accelerated subsequent waits by 50 and batched
small delays. All 15 jobs published verified copies. Source SHA-256 hashes
were unchanged. Office exported both sides to PDF. Poppler rendered each
page and Pillow compared RGB pixels. Rendering equality covers printed
content only. It cannot establish identical formulas, interactions or metadata.

One DOC picture differed by 14,219 pixels. Word's own DOCX conversion had
the same differences and matched Studio pixel for pixel. The original JPEG
bytes and 342 × 111 point size survived conversion. Inspect legacy copies
before relying on precise printed appearance.

An initial packaged dry run over all 15 files took 27.6 seconds and peaked
at about 52 MiB of sampled combined EXE process working sets. Office processes
are excluded. A missing DOCX returned exit status 1. The benchmark includes
startup and conversion, with no simulated typing delays.

## Repeat a release check

Use a dedicated folder of trusted originals. Legacy imports need the
corresponding installed Office applications. Close those applications before
testing legacy files so isolation checks can succeed.

```powershell
python -m pytest -ra
.\build-studio.ps1 -OutputDirectory .\dist -FixtureDirectory C:\Test\OfficeOriginals
Get-FileHash .\dist\AutoTyperStudio.exe -Algorithm SHA256
```

The optional fixture check runs the built EXE against all six supported
extensions at the folder root. Check the build exit status before sharing.
Use a new output directory per release. Studio rejects duplicate entries,
signed or macro-enabled packages and packages above 20,000 entries, 128 MiB
per part or 512 MiB total uncompressed. These limits do not sandbox Office.

On a fresh Windows VM without Python, repeat the modern-format dry runs,
launch the GUI, verify a writable destination and a denied destination,
pause a multi-file job, restart Windows and resume. Check existing outputs
stay untouched. Repeat with Office installed for legacy conversion.

## Foreground checks

The Windows hook installed and closed locally. Automated tests exercise
modifier release, Ctrl+Break events, target changes and concurrent stop.
An isolated Word instance confirmed that B in A😀B spans positions 3–4
and that independent numbered lists retain their start values.
Before foreground release, use disposable windows to test physical pause
and stop, dialogs, switching documents, focus loss, and typing after resume.
Keep keyboard and live Word tests separate from the Studio background suite.
