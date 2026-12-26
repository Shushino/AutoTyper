param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
$stage = Join-Path $out 'build'
New-Item -ItemType Directory -Force -Path $stage | Out-Null
Push-Location $PSScriptRoot
try {
    python -m PyInstaller --noconfirm --onefile --windowed --noupx --name AutoTyperStudio --distpath $out --workpath $stage --specpath $stage --collect-data docx --hidden-import win32timezone 'AutoTyper Studio.pyw'
    if ($LASTEXITCODE) { throw 'PyInstaller failed' }
    python -c "import hashlib, pathlib, sys; p=pathlib.Path(sys.argv[1]); d=hashlib.sha256(p.read_bytes()).hexdigest(); p.with_suffix('.exe.sha256').write_text(d+'  '+p.name+'\n', encoding='ascii'); print(d)" (Join-Path $out 'AutoTyperStudio.exe')
    if ($LASTEXITCODE) { throw 'Checksum generation failed' }
} finally {
    Pop-Location
}
