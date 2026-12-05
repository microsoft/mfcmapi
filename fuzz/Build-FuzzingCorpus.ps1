param(
    [string]$InputDir = "$PSScriptRoot\..\UnitTest\SmartViewTestData\In",
    [string]$OutputDir = "$PSScriptRoot\corpus"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $InputDir -PathType Container)) {
    throw "Input directory not found: '$InputDir'."
}

$files = @(Get-ChildItem -LiteralPath $InputDir -Filter *.dat -File)
if ($files.Count -eq 0) {
    throw "No .dat seed files found in '$InputDir'."
}

New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
foreach ($file in $files) {
    $hexData = (Get-Content -LiteralPath $file.FullName -Raw) ?? ""
    # Match the filtering and optional prefix used by strings::HexStringToBin.
    $hexData = $hexData -replace '[\s.,\\/''{}`"\-]', '' -replace '^(0[xX]|[xX])', ''
    if ($hexData.Length % 2 -ne 0 -or $hexData -match '[^0-9a-fA-F]') {
        throw "Invalid hex data in '$($file.FullName)': expected complete hexadecimal byte pairs."
    }

    $outputFilePath = Join-Path $OutputDir ($file.BaseName + ".bin")
    [System.IO.File]::WriteAllBytes($outputFilePath, [Convert]::FromHexString($hexData))
    Write-Host "Converted $($file.Name) to $outputFilePath"
}
