param(
    [Parameter(Mandatory = $true)][string]$OutputDirectory,
    [string]$FixtureDirectory
)
$ErrorActionPreference = 'Stop'
$out = [IO.Path]::GetFullPath($OutputDirectory)
if ($FixtureDirectory) {
    $fixtures = @(Get-ChildItem -LiteralPath $FixtureDirectory -File |
        Where-Object { $_.Extension -in '.docx','.doc','.pptx','.ppt','.xlsx','.xls' -and
                       -not $_.Name.StartsWith('~$') } |
        Sort-Object Name | Select-Object -ExpandProperty FullName)
    if (-not $fixtures.Count) { throw 'No Office fixtures found' }
}
$stage = Join-Path $out 'build'
New-Item -ItemType Directory -Force -Path $stage | Out-Null
Push-Location $PSScriptRoot
try {
    python -m PyInstaller --noconfirm --onefile --windowed --noupx --name AutoTyperStudio --distpath $out --workpath $stage --specpath $stage --collect-data docx --hidden-import win32timezone 'AutoTyper Studio.pyw'
    if ($LASTEXITCODE) { throw 'PyInstaller failed' }
    if ($FixtureDirectory) {
        $exe = Join-Path $out 'AutoTyperStudio.exe'
        $watch = [Diagnostics.Stopwatch]::StartNew()
        python -c "import subprocess, sys; sys.exit(subprocess.run([sys.argv[1], '--dry-run', *sys.argv[2:]], timeout=600).returncode)" $exe @fixtures
        if ($LASTEXITCODE) { throw 'Packaged Studio dry run failed' }
        Write-Host "Verified $($fixtures.Count) files in $($watch.Elapsed.TotalSeconds) seconds"
    }
    python -c "import hashlib, pathlib, sys; p=pathlib.Path(sys.argv[1]); d=hashlib.sha256(p.read_bytes()).hexdigest(); p.with_suffix('.exe.sha256').write_text(d+'  '+p.name+'\n', encoding='ascii'); print(d)" (Join-Path $out 'AutoTyperStudio.exe')
    if ($LASTEXITCODE) { throw 'Checksum generation failed' }
} finally {
    Pop-Location
}
