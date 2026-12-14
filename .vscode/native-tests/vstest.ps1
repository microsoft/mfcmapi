param(
    [Parameter(Mandatory = $true)]
    [string]$RequestPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$request = Get-Content -LiteralPath $RequestPath -Raw | ConvertFrom-Json
$directory = Split-Path -Parent $RequestPath
$wrapper = Join-Path $request.repository 'scripts\vstest.ps1'
$powershell = (Get-Process -Id $PID).Path
if (-not (Test-Path -LiteralPath $request.testDll -PathType Leaf)) {
    throw "Test DLL not found: $($request.testDll). Build the selected UnitTest and MrMAPI targets first."
}

if ($request.operation -eq 'discover') {
    $list = Join-Path $directory 'tests.txt'
    & $powershell -NoProfile -File $wrapper $request.testDll /ListFullyQualifiedTests "/ListTestsTargetPath:$list"
    if ($LASTEXITCODE -ne 0) { throw "VSTest discovery failed with exit code $LASTEXITCODE." }
    $tests = @(Get-Content -LiteralPath $list | Where-Object { $_.Trim().Length })
    if (-not $tests.Count) { throw 'VSTest discovered no native tests.' }
    $result = @{ tests = $tests }
} elseif ($request.operation -eq 'run') {
    # Runsettings avoids Windows' command-line length limit for large selections.
    $settings = [System.Xml.XmlDocument]::new()
    $runSettings = $settings.CreateElement('RunSettings')
    $null = $settings.AppendChild($runSettings)
    $configuration = $settings.CreateElement('RunConfiguration')
    $null = $runSettings.AppendChild($configuration)
    $filter = $settings.CreateElement('TestCaseFilter')
    $filter.InnerText = $request.filter
    $null = $configuration.AppendChild($filter)
    $settingsPath = Join-Path $directory 'selection.runsettings'
    $settings.Save($settingsPath)
    & $powershell -NoProfile -File $wrapper $request.testDll "/Settings:$settingsPath" `
        '/Logger:trx;LogFileName=results.trx' "/ResultsDirectory:$directory" /logger:console
    $nativeExitCode = $LASTEXITCODE
    $trxPath = Join-Path $directory 'results.trx'
    if (-not (Test-Path -LiteralPath $trxPath)) {
        throw "VSTest produced no TRX results (exit code $nativeExitCode)."
    }

    $document = [System.Xml.XmlDocument]::new()
    $document.XmlResolver = $null
    $document.Load($trxPath)
    $names = @{}
    foreach ($definition in $document.SelectNodes("//*[local-name()='TestDefinitions']/*[local-name()='UnitTest']")) {
        $method = $definition.SelectSingleNode("*[local-name()='TestMethod']")
        $names[$definition.GetAttribute('id')] = $method.GetAttribute('name')
    }

    $results = @(
        foreach ($test in $document.SelectNodes("//*[local-name()='Results']/*[local-name()='UnitTestResult']")) {
            $errorInfo = $test.SelectSingleNode("*[local-name()='Output']/*[local-name()='ErrorInfo']")
            $message = ''
            if ($errorInfo) { $message = ($errorInfo.ChildNodes | ForEach-Object InnerText) -join [Environment]::NewLine }
            $diagnostics = @(
                foreach ($entry in $test.SelectNodes("*[local-name()='Output']/*[local-name()!='ErrorInfo']")) {
                    @{ stream = $entry.LocalName; text = $entry.InnerText }
                }
            )
            @{
                name = $names[$test.GetAttribute('testId')]
                outcome = $test.GetAttribute('outcome')
                duration = [TimeSpan]::Parse($test.GetAttribute('duration'), [Globalization.CultureInfo]::InvariantCulture).TotalMilliseconds
                message = $message
                diagnostics = $diagnostics
            }
        }
    )
    $diagnostics = @(
        foreach ($entry in $document.SelectNodes("/*[local-name()='TestRun']/*[local-name()='ResultSummary']/*[local-name()='Output']/*")) {
            @{ stream = $entry.LocalName; text = $entry.InnerText }
        }
    )
    $runMessages = @(
        foreach ($entry in $document.SelectNodes("/*[local-name()='TestRun']/*[local-name()='ResultSummary']/*[local-name()='RunInfos']/*")) {
            @{ level = $entry.GetAttribute('outcome'); text = $entry.InnerText }
        }
    )
    $summary = $document.SelectSingleNode("/*[local-name()='TestRun']/*[local-name()='ResultSummary']")
    if (-not $summary) { throw 'VSTest produced no run summary.' }
    $result = @{
        results = $results
        exitCode = $nativeExitCode
        diagnostics = $diagnostics
        runMessages = $runMessages
        outcome = $summary.GetAttribute('outcome')
    }
} else {
    throw "Unsupported native test operation: $($request.operation)"
}

$result | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $directory 'result.json') -Encoding utf8NoBOM
