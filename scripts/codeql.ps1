param(
    [string[]]$Queries = @("codeql/cpp-queries:codeql-suites/cpp-code-scanning.qls"),
    [switch]$OpenResults
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

# Define CodeQL workspace under repo root
$scriptroot = $PSScriptRoot
# src root is parent of scripts root
$srcRoot = Join-Path -Path $scriptroot -ChildPath ".."
$codeqlRoot = Join-Path -Path $srcRoot -ChildPath "codeql"
$codeqlBin = Join-Path $env:LOCALAPPDATA "MFCMAPI\CodeQL\bin"
$codeqlDbRoot = Join-Path $codeqlRoot "db"
$codeqlSarifRoot = Join-Path $codeqlRoot ".sarif"
$codeql = Join-Path $codeqlBin "codeql.exe"
$db = Join-Path $codeqlDbRoot "database"
$sarif = Join-Path $codeqlSarifRoot "codeql.sarif"

$legacyBin = Join-Path $codeqlRoot "bin"
if (Test-Path -LiteralPath $legacyBin) {
    if (Test-Path -LiteralPath $codeqlBin) {
        throw "Both '$legacyBin' and '$codeqlBin' exist. Move the old bundle outside the workspace before scanning so VS Code does not discover its internal queries as tests."
    }

    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $codeqlBin) | Out-Null
    Write-Host "Moving the CodeQL bundle outside the workspace: $codeqlBin"
    Move-Item -LiteralPath $legacyBin -Destination $codeqlBin
}

Write-Host "CodeQL root: $codeqlRoot"
Write-Host "CodeQL bin: $codeqlBin"
Write-Host "CodeQL db: $db"
Write-Host "CodeQL sarif: $sarif"
Write-Host "Source root: $srcRoot"
Write-Host "CodeQL: $codeql"

if (-not (Test-Path -Path $codeqlRoot)) {
    New-Item -ItemType Directory -Force -Path $codeqlRoot | Out-Null
}
if (-not (Test-Path -Path $codeqlBin)) {
    New-Item -ItemType Directory -Force -Path $codeqlBin | Out-Null
}
if (-not (Test-Path -Path $codeqlDbRoot)) {
    New-Item -ItemType Directory -Force -Path $codeqlDbRoot | Out-Null
}
if (-not (Test-Path -Path $codeqlSarifRoot)) {
    New-Item -ItemType Directory -Force -Path $codeqlSarifRoot | Out-Null
}

# if codeql.exe does not exist, install it by running install-codeql.ps1
if (-not (Test-Path -Path $codeql)) {
    Write-Host "CodeQL is not installed. Installing..."
    & $scriptroot\install-codeql.ps1 -InstallDir $codeqlBin
    if ($LASTEXITCODE -ne 0) {
        throw "CodeQL installation failed with exit code $LASTEXITCODE."
    }
}

# Verify installation by displaying the CodeQL version
& $codeql --version
if ($LASTEXITCODE -ne 0) {
    throw "CodeQL version check failed with exit code $LASTEXITCODE."
}

Write-Host "Creating database..."
$buildScript = Join-Path $scriptroot "build.ps1"
$buildCommand = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "{0}" MFCMapi.sln /t:Rebuild /m:4 /p:Configuration=Release_Unicode /p:Platform=x64' -f $buildScript
Write-Host "CodeQL build command: $buildCommand"
& $codeql database create $db --overwrite --language=cpp --source-root=$srcRoot --threads=4 --command=$buildCommand
if ($LASTEXITCODE -ne 0) {
    throw "CodeQL database creation failed with exit code $LASTEXITCODE."
}

Write-Host "Running analysis..."
& $codeql database analyze $db @Queries --threads=4 --format=sarif-latest --output=$sarif
if ($LASTEXITCODE -ne 0) {
    throw "CodeQL analysis failed with exit code $LASTEXITCODE."
}

$report = Get-Content -LiteralPath $sarif -Raw | ConvertFrom-Json
$findings = @($report.runs | ForEach-Object {
    if ($_.PSObject.Properties["results"]) {
        $_.results
    }
})
Write-Host "CodeQL findings: $($findings.Count)"
$findings | Group-Object ruleId | Sort-Object Name | ForEach-Object {
    Write-Host "  $($_.Name): $($_.Count)"
}
Write-Host "CodeQL results: $sarif"

if ($OpenResults) {
    & code --reuse-window $sarif
    if ($LASTEXITCODE -ne 0) {
        throw "Opening CodeQL results in VS Code failed with exit code $LASTEXITCODE."
    }
}