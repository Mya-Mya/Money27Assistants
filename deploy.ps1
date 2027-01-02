# Build Page.html from src/, then push the GAS project with clasp.
# Usage: pwsh ./deploy.ps1

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

Write-Host "[Building] Page.html from src/"
uv run build.py
if ($LASTEXITCODE -ne 0) { throw "build.py failed" }

Write-Host "[Pushing] GAS project with clasp"
bun x clasp push --force
if ($LASTEXITCODE -ne 0) { throw "clasp push failed" }

Write-Host "[Pushed] GAS project"
