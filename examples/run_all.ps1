# run_all.ps1 - Build, vet, format-check, and run all examples

$ErrorActionPreference = "Stop"

# Anchor at the repository root so the script behaves the same whether it is
# launched from the module root, from examples/, or from anywhere else.
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$originalLocation = (Get-Location).Path
Set-Location (Join-Path $scriptDir "..")

Write-Host "=== 1. Build project ===" -ForegroundColor Cyan
go build ./...
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "=== 2. Vet code ===" -ForegroundColor Cyan
go vet ./...
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "=== 3. Format check ===" -ForegroundColor Cyan
# Check only packages in this module; ignored/generated trees such as
# agent/ResultOutput are outside the module and would fail gofmt -l .
$packageDirs = go list -f '{{.Dir}}' ./...
# List each package's .go files explicitly: gofmt recurses when handed a
# directory, which would pull in trees outside the module.
$goFiles = $packageDirs | ForEach-Object {
    Get-ChildItem -LiteralPath $_ -Filter '*.go' -File
} | ForEach-Object { $_.FullName }
$unformatted = gofmt -l $goFiles
if ($unformatted) {
    Write-Host "Unformatted files:" -ForegroundColor Red
    Write-Host $unformatted
    exit 1
}
Write-Host "Format check passed" -ForegroundColor Green

Write-Host "=== 4. Native libraries ===" -ForegroundColor Cyan
# Engine v26.12.0+ downloads its native libraries into the user cache on first
# use (or reuses the directory named by ASPOSE_CELLS_LIB_DIR). Nothing to
# resolve here.
Write-Host "Native libraries: engine-managed (auto-download on first run)" -ForegroundColor Green

Write-Host "=== 5. Run examples ===" -ForegroundColor Cyan
Write-Host "Running chart example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") chart

Write-Host "Running chart-export example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") chart-export

Write-Host "Running convert example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") convert

Write-Host "Running edit example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") edit

Write-Host "Running features example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") features

Write-Host "Running merge-split example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") merge-split

Write-Host "Running query example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") query

Write-Host "Running transfer example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") transfer

Write-Host "Running validation-cf example..." -ForegroundColor Yellow
& (Join-Path $scriptDir "run.ps1") validation-cf

Write-Host "=== All examples completed ===" -ForegroundColor Green
Set-Location $originalLocation
