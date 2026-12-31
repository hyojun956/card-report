# Usage: .\release.ps1 1.0.0 "what changed"   (build CardReport.exe and upload it as a GitHub Release)
param([Parameter(Mandatory = $true)][string]$Version, [string]$Notes = "Update", [switch]$BuildOnly)
$ErrorActionPreference = "Continue"  # native tools log to stderr; failures are checked via $LASTEXITCODE
Set-Location $PSScriptRoot
if (-not $BuildOnly -and (Select-String -Path sync.js, web\index.html -Pattern "127.0.0.1" -Quiet)) { throw "sync server address is still local" }
$work = Join-Path $env:TEMP "cardreport-build"
$py = Join-Path $work "venv\Scripts\python.exe"
if (-not (Test-Path $py)) { python -m venv (Join-Path $work "venv") }
& $py -m pip install -q --disable-pip-version-check -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw "pip failed" }
$rules = (Get-ChildItem -Path $PSScriptRoot -Filter *.csv | Select-Object -First 1).FullName
$icon = Join-Path $work "icon.ico"
& $py card.py --icon $icon
& $py -m PyInstaller --onefile --windowed --name CardReport --icon $icon --distpath dist --workpath $work --specpath $work --noconfirm --add-data "$rules;." --add-data "$PSScriptRoot\ui.html;." --add-data "$PSScriptRoot\common.js;." --add-data "$PSScriptRoot\sync.js;." card.py
if ($LASTEXITCODE -ne 0) { throw "build failed" }
$out = Join-Path $work "version.txt"
Start-Process .\dist\CardReport.exe "--version", "`"$out`"" -Wait
if ((Get-Content $out) -ne $Version) { throw "VERSION in card.py is not $Version" }
$test = Start-Process .\dist\CardReport.exe --test -Wait -PassThru
if ($test.ExitCode -ne 0) { throw "exe self-test failed" }
if ($BuildOnly) { return }
gh release create "v$Version" "dist\CardReport.exe" --repo hyojun956/card-report --title "v$Version" --notes $Notes
if ($LASTEXITCODE -ne 0) { throw "release upload failed" }
