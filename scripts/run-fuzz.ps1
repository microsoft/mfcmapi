param(
    [ValidateSet("x64", "x86")]
    [string]$Arch = "x64",
    [ValidateRange(0, 2147483647)]
    [int]$MaxTotalTime = 60,
    [string]$CorpusPath = "fuzz\corpus",
    [string]$ArtifactPrefix = "fuzz\artifacts\",
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$AdditionalArgs
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$srcRoot = Join-Path -Path $PSScriptRoot -ChildPath ".."
$fullCorpusPath = [System.IO.Path]::GetFullPath($CorpusPath, $srcRoot)
$fullArtifactPrefix = [System.IO.Path]::GetFullPath($ArtifactPrefix, $srcRoot)

if (-not $fullArtifactPrefix.EndsWith("\") -and -not $fullArtifactPrefix.EndsWith("/")) {
    $fullArtifactPrefix = "$fullArtifactPrefix\"
}

if (-not (Test-Path -LiteralPath $fullCorpusPath)) {
    throw "Corpus path not found: '$fullCorpusPath'. Run 'npm run fuzz:corpus' first."
}

if ((Test-Path -LiteralPath $fullCorpusPath -PathType Container) -and
    -not (Get-ChildItem -LiteralPath $fullCorpusPath -File | Select-Object -First 1)) {
    throw "Corpus directory is empty: '$fullCorpusPath'. Run 'npm run fuzz:corpus' first."
}

$pf86 = ${env:ProgramFiles(x86)}
$vswhere = Join-Path $pf86 "Microsoft Visual Studio\Installer\vswhere.exe"
if (-not (Test-Path -Path $vswhere)) {
    throw "vswhere.exe not found at '$vswhere'. Install Visual Studio Build Tools or Visual Studio."
}

$vsPath = & $vswhere -latest -prerelease -version "[18.0,19.0)" `
    -requires Microsoft.Component.MSBuild Microsoft.VisualStudio.Component.VC.ATLMFC.Spectre Microsoft.VisualStudio.Component.VC.ASAN `
    -property installationPath
if (-not $vsPath) {
    throw "Visual Studio 2026 with MSBuild, Spectre-mitigated MFC, and AddressSanitizer was not found via vswhere."
}

$msvcRoot = Join-Path $vsPath "VC\Tools\MSVC"
if (-not (Test-Path -Path $msvcRoot)) {
    throw "MSVC tools directory not found at '$msvcRoot'."
}

$toolVersion = (Get-Content -LiteralPath (Join-Path $vsPath "VC\Auxiliary\Build\Microsoft.VCToolsVersion.default.txt") -Raw).Trim()
if (-not $toolVersion) {
    throw "No MSVC toolset version found under '$msvcRoot'."
}

$runtimeArch = if ($Arch -eq "x64") { "x64" } else { "x86" }
$sanitizerRuntimePath = Join-Path $msvcRoot "$toolVersion\bin\Hostx64\$runtimeArch"
if (-not (Test-Path -Path $sanitizerRuntimePath)) {
    throw "MSVC runtime directory not found at '$sanitizerRuntimePath'."
}

$binPlatform = if ($Arch -eq "x64") { "x64" } else { "Win32" }
$fuzzExe = Join-Path $srcRoot "bin\$binPlatform\Fuzz\MFCMapi.exe"
if (-not (Test-Path -Path $fuzzExe)) {
    throw "Fuzz binary not found at '$fuzzExe'. Run 'npm run build:fuzz:$Arch' first."
}

New-Item -ItemType Directory -Path $fullArtifactPrefix -Force | Out-Null

$originalPath = $env:Path
Push-Location $srcRoot
try {
    $env:Path = "$sanitizerRuntimePath;$originalPath"
    & $fuzzExe $fullCorpusPath "-artifact_prefix=$fullArtifactPrefix" "-max_total_time=$MaxTotalTime" "-print_final_stats=1" @AdditionalArgs
    if ($LASTEXITCODE -ne 0) {
        exit $LASTEXITCODE
    }
}
finally {
    $env:Path = $originalPath
    Pop-Location
}