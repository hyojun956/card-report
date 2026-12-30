# Usage: .\release.ps1 1.0.0 "what changed"   (build CardReport.exe and upload it as a GitHub Release)
param([Parameter(Mandatory = $true)][string]$Version, [string]$Notes = "Update")
$ErrorActionPreference = "Continue"  # native tools log to stderr; failures are checked via $LASTEXITCODE
Set-Location $PSScriptRoot
$work = Join-Path $env:TEMP "cardreport-build"
$rules = (Get-ChildItem -Path $PSScriptRoot -Filter *.csv | Select-Object -First 1).FullName
python -m PyInstaller --onefile --console --name CardReport --distpath dist --workpath $work --specpath $work --noconfirm --add-data "$rules;." card.py
if ($LASTEXITCODE -ne 0) { throw "build failed" }
& .\dist\CardReport.exe --test
if ($LASTEXITCODE -ne 0) { throw "exe self-test failed" }
gh release create "v$Version" "dist\CardReport.exe" --repo hyojun956/card-report --title "v$Version" --notes $Notes
if ($LASTEXITCODE -ne 0) { throw "release upload failed" }
