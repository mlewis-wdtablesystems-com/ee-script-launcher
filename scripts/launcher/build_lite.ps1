<#
.SYNOPSIS
  Build the Electronics Engineering Assistant Lite executable.
#>
param()

$ErrorActionPreference = 'Stop'

$launcher = Split-Path -Parent $MyInvocation.MyCommand.Path
$repo = (Resolve-Path (Join-Path $launcher '..\..')).Path
$venv = Join-Path $launcher '.venv'
$venvPython = Join-Path $venv 'Scripts\python.exe'
$dist = Join-Path $repo 'dist'
$work = Join-Path $repo 'build'
$outName = 'Electronics Engineering Assistant Lite'
$out = Join-Path $dist $outName
$credentials = Join-Path $launcher 'lite_credentials.py'

if (-not (Test-Path -LiteralPath $credentials)) {
  throw "Missing $credentials. Create it locally; it is not committed."
}

if (-not (Test-Path -LiteralPath $venvPython)) {
  Write-Host 'Creating build virtual environment...'
  & python -m venv $venv
  if ($LASTEXITCODE -ne 0) { throw 'venv creation failed.' }
}

Write-Host 'Installing launcher dependencies and PyInstaller...'
& $venvPython -m pip install --upgrade pip
& $venvPython -m pip install -r (Join-Path $launcher 'requirements.txt') pyinstaller
if ($LASTEXITCODE -ne 0) { throw 'pip install failed.' }

if (Test-Path -LiteralPath $out) {
  Remove-Item -LiteralPath $out -Recurse -Force
}

Write-Host 'Building Lite executable...'
& $venvPython -m PyInstaller --noconfirm --clean `
  --distpath $dist `
  --workpath $work `
  (Join-Path $launcher 'ee-assistant-lite.spec')
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller failed.' }

$scriptsOut = Join-Path $out 'scripts'
New-Item -ItemType Directory -Force -Path $scriptsOut | Out-Null
$needed = @(
  'Open-AltiumPartFolder.ps1',
  'Check-AndUploadAltiumBomExport.ps1',
  'Check-PickPlaceFileWithArenaBom.ps1',
  'Convert-AltiumBomAuto.ps1',
  'Bom-ArenaAltiumDescriptionChecks.ps1',
  'AltiumRevisionHelpers.ps1',
  'AltiumZipHelpers.ps1',
  'ExplorerWindowHelpers.ps1'
)
foreach ($name in $needed) {
  Copy-Item -LiteralPath (Join-Path $repo "scripts\$name") -Destination (Join-Path $scriptsOut $name)
}
Copy-Item -LiteralPath (Join-Path $launcher 'START-LITE.txt') -Destination (Join-Path $out 'START.txt')

Push-Location $launcher
& $venvPython -c @"
import lite_credentials
from pathlib import Path
dest = Path(r'$out') / 'arena.env'
dest.write_text(
    'ARENA_EMAIL=' + lite_credentials.EMAIL + '\n'
    + 'ARENA_PASSWORD=' + lite_credentials.PASSWORD + '\n',
    encoding='utf-8',
)
"@
Pop-Location
if ($LASTEXITCODE -ne 0) { throw 'Could not write arena.env for the Lite build.' }

$zip = Join-Path $dist "$outName.zip"
if (Test-Path -LiteralPath $zip) {
  Remove-Item -LiteralPath $zip -Force
}
Compress-Archive -Path (Join-Path $out '*') -DestinationPath $zip

Write-Host "Built $out\$outName.exe"
Write-Host "Zip: $zip"
