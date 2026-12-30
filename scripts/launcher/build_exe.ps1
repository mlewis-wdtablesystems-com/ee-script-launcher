<#
.SYNOPSIS
  Build dist\EE-Assistant\EE-Assistant.exe (no Python required to run it).
#>
param()

$ErrorActionPreference = 'Stop'

$launcher = Split-Path -Parent $MyInvocation.MyCommand.Path
$repo = (Resolve-Path (Join-Path $launcher '..\..')).Path
$venv = Join-Path $launcher '.venv'
$venvPython = Join-Path $venv 'Scripts\python.exe'
$dist = Join-Path $repo 'dist'
$work = Join-Path $repo 'build'
$out = Join-Path $dist 'EE-Assistant'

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

Write-Host 'Building executable...'
& $venvPython -m PyInstaller --noconfirm --clean `
  --distpath $dist `
  --workpath $work `
  (Join-Path $launcher 'ee-assistant.spec')
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller failed.' }

$scriptsOut = Join-Path $out 'scripts'
New-Item -ItemType Directory -Force -Path $scriptsOut | Out-Null
Copy-Item -Path (Join-Path $repo 'scripts\*.ps1') -Destination $scriptsOut
Copy-Item -LiteralPath (Join-Path $launcher 'arena.env.example') -Destination (Join-Path $out 'arena.env.example')
Copy-Item -LiteralPath (Join-Path $launcher 'START.txt') -Destination (Join-Path $out 'START.txt')

$zip = Join-Path $dist 'EE-Assistant.zip'
if (Test-Path -LiteralPath $zip) {
  Remove-Item -LiteralPath $zip -Force
}
Compress-Archive -Path (Join-Path $out '*') -DestinationPath $zip

Write-Host "Built $out\EE-Assistant.exe"
Write-Host "Zip: $zip"
