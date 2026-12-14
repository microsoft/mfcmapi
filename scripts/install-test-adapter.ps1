Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
$source = Join-Path $PSScriptRoot '..\.vscode\native-tests'
$package = Get-Content -LiteralPath (Join-Path $source 'package.json') -Raw | ConvertFrom-Json
$temporary = Join-Path ([IO.Path]::GetTempPath()) ('mfcmapi-test-adapter-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $temporary
$vsix = Join-Path $temporary 'native-tests.vsix'
try {
    $archive = [IO.Compression.ZipFile]::Open($vsix, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $metadata = @{
            '[Content_Types].xml' = '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="json" ContentType="application/json"/><Default Extension="js" ContentType="application/javascript"/><Default Extension="ps1" ContentType="text/plain"/><Default Extension="vsixmanifest" ContentType="text/xml"/></Types>'
            'extension.vsixmanifest' = @"
<?xml version="1.0" encoding="utf-8"?>
<PackageManifest Version="2.0.0" xmlns="http://schemas.microsoft.com/developer/vsx-schema/2011">
  <Metadata><Identity Language="en-US" Id="$($package.name)" Version="$($package.version)" Publisher="$($package.publisher)"/><DisplayName>$($package.displayName)</DisplayName><Description xml:space="preserve">$($package.description)</Description></Metadata>
  <Installation><InstallationTarget Id="Microsoft.VisualStudio.Code"/></Installation>
  <Dependencies/><Assets><Asset Type="Microsoft.VisualStudio.Code.Manifest" Path="extension/package.json" Addressable="true"/></Assets>
</PackageManifest>
"@
        }
        foreach ($name in $metadata.Keys) {
            $writer = [IO.StreamWriter]::new($archive.CreateEntry($name).Open(), [Text.UTF8Encoding]::new($false))
            try { $writer.Write($metadata[$name]) } finally { $writer.Dispose() }
        }

        foreach ($name in @('package.json', 'extension.js', 'vstest.js', 'vstest.ps1')) {
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, (Join-Path $source $name), "extension/$name")
        }
    } finally {
        $archive.Dispose()
    }

    & code --install-extension $vsix --force
    if ($LASTEXITCODE -ne 0) { throw "Native test adapter installation failed with exit code $LASTEXITCODE." }
} finally {
    Remove-Item -LiteralPath $temporary -Recurse -Force
}
