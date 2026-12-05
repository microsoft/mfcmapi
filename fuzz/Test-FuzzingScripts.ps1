Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Assert-Throws {
    param([scriptblock]$Action, [string]$Message)

    try {
        & $Action
    }
    catch {
        if ($_.ToString() -notlike "*$Message*") {
            throw
        }

        return
    }

    throw "Expected an error containing '$Message'."
}

$testRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("mfcmapi-fuzz-tests-" + [guid]::NewGuid())
$inputDir = Join-Path $testRoot "input"
$outputDir = Join-Path $testRoot "output"
$builder = Join-Path $PSScriptRoot "Build-FuzzingCorpus.ps1"
$runner = Join-Path $PSScriptRoot "..\scripts\run-fuzz.ps1"
New-Item -ItemType Directory -Path $inputDir | Out-Null
try {
    Assert-Throws { & $builder -InputDir $inputDir -OutputDir $outputDir } "No .dat seed files"
    Assert-Throws { & $builder -InputDir "$testRoot\missing" -OutputDir $outputDir } "Input directory not found"

    Set-Content -LiteralPath "$inputDir\valid.dat" -Value ' {0x00-AB, cd.ef} ' -NoNewline
    Set-Content -LiteralPath "$inputDir\empty.dat" -Value '' -NoNewline
    & $builder -InputDir $inputDir -OutputDir $outputDir
    if ([Convert]::ToHexString([System.IO.File]::ReadAllBytes("$outputDir\valid.bin")) -cne "00ABCDEF") {
        throw "Corpus conversion did not preserve the expected bytes."
    }

    if ((Get-Item -LiteralPath "$outputDir\empty.bin").Length -ne 0) {
        throw "Empty seed did not produce an empty file."
    }

    [System.IO.File]::WriteAllBytes("$outputDir\mutation", [byte[]]@(1, 2, 3))
    & $builder -InputDir $inputDir -OutputDir $outputDir
    if ([Convert]::ToHexString([System.IO.File]::ReadAllBytes("$outputDir\mutation")) -cne "010203") {
        throw "Regenerating seeds changed a retained corpus entry."
    }

    foreach ($invalidHex in @('001', '00GG')) {
        Set-Content -LiteralPath "$inputDir\invalid.dat" -Value $invalidHex -NoNewline
        Assert-Throws { & $builder -InputDir $inputDir -OutputDir $outputDir } "Invalid hex data"
        if (Test-Path -LiteralPath "$outputDir\invalid.bin") {
            throw "Malformed seed produced a partial corpus file."
        }
    }

    Assert-Throws { & $runner -CorpusPath "$testRoot\missing" } "Corpus path not found"
    $emptyCorpus = Join-Path $testRoot "empty-corpus"
    New-Item -ItemType Directory -Path $emptyCorpus | Out-Null
    Assert-Throws { & $runner -CorpusPath $emptyCorpus } "Corpus directory is empty"
    Assert-Throws { & $runner -MaxTotalTime -1 } "MaxTotalTime"
    Write-Host "Fuzzing script tests passed."
}
finally {
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
