param(
    [switch]$SkipTests,
    [int]$RunId = 0,
    [switch]$AllRuns,
    [string]$ExportDir = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path

if (-not $SkipTests) {
    Write-Host "=== [1/2] Запуск всех автотестов бэкенда (36 тестов) ===" -ForegroundColor Cyan
    docker run --rm `
        -v "$RepoRoot\backend\tests:/app/backend/tests:ro" `
        -v "$RepoRoot\docs:/app/docs:ro" `
        hahaton2026-gov-backend `
        uv run --no-sync python -m unittest discover -s /app/backend/tests -v
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

Write-Host "`n=== [2/2] Аудит сгенерированных документов на загруженных прогонах БД ===" -ForegroundColor Cyan
$auditArgs = @("/app/backend/scripts/verify_documents.py")
if ($RunId -gt 0) {
    $auditArgs += @("--run-id", "$RunId")
} elseif ($AllRuns) {
    $auditArgs += "--all"
}

$dockerVols = @(
    "-v", "$RepoRoot\backend\scripts:/app/backend/scripts:ro",
    "-v", "$RepoRoot\storage\database:/app/storage/db:ro",
    "-v", "$RepoRoot\storage\files:/app/storage/files:ro",
    "-v", "$RepoRoot\docs:/app/docs:ro"
)

if ($ExportDir -ne "") {
    if (-not (Test-Path $ExportDir)) {
        New-Item -ItemType Directory -Path $ExportDir -Force | Out-Null
    }
    $resolvedExport = (Resolve-Path $ExportDir).Path
    $dockerVols += @("-v", "${resolvedExport}:/tmp/audit_export")
    $auditArgs += @("--export-dir", "/tmp/audit_export")
}

docker run --rm @dockerVols hahaton2026-gov-backend uv run --no-sync python @auditArgs
exit $LASTEXITCODE
