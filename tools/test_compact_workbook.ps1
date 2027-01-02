[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$BuildDirectory,
    [Parameter(Mandatory)][string]$ReleaseDirectory,
    [Parameter(Mandatory)][string]$Output
)
$ErrorActionPreference = 'Stop'
$build = (Resolve-Path -LiteralPath $BuildDirectory).Path
$release = (Resolve-Path -LiteralPath $ReleaseDirectory).Path
if (Test-Path -LiteralPath $Output) { throw 'Use a new fixture directory.' }
$fixture = (New-Item -ItemType Directory -Path $Output).FullName
$assembly = Join-Path $build 'build/bin/Nadabas.ExcelStartup/release/Nadabas.ExcelStartup.dll'
$baseline = Join-Path $build 'payload/NADABAS.xlam'
$record = Get-Content -Raw -LiteralPath (Join-Path $build 'build-record.json') | ConvertFrom-Json
$mode = 'original'
if ($record.packageVersion -eq '6.2.14.5') {
    $mode = if ($record.signed) { 'signed' } else { 'unsigned' }
    $helper = Join-Path $build 'payload/Nadabas.PackageUpdate.exe'
    if ((Get-FileHash -LiteralPath $helper).Hash -ne $record.updateHelperSha256) { throw 'Unexpected helper bytes.' }
    $approved = & $helper verify-approved-workbook $fixture (Join-Path $release 'NADABAS.xlam') | Out-String
    if ($LASTEXITCODE -ne 0 -or $approved.Trim() -ne 'pilot-workbook-approved') { throw 'The 6.02.015 file was not recognized.' }
    $rejected = & $helper verify-approved-workbook $fixture $baseline | Out-String
    if ($LASTEXITCODE -eq 0 -or $rejected.Trim()) { throw 'The 6.02.014 baseline was accepted as the pilot update.' }
    Write-Output 'The repair helper recognized the published 6.02.015 file and rejected 6.02.014.'
}
$compiler = Join-Path $env:SystemRoot 'Microsoft.NET/Framework/v4.0.30319/csc.exe'
$source = Join-Path $PSScriptRoot 'compact_workbook_probe.cs'
$architectures = if ([Environment]::Is64BitOperatingSystem) { 'x86','x64' } else { 'x86' }
foreach ($arch in $architectures) {
    $probe = Join-Path $fixture "probe-$arch.exe"
    & $compiler /nologo /target:exe "/platform:$arch" "/out:$probe" $source
    if ($LASTEXITCODE) { throw "Building the $arch verification host failed." }
    & $probe $assembly $baseline $release (Join-Path $fixture $arch) $mode
    if ($LASTEXITCODE) { throw "The $arch signed-workbook rehearsal failed." }
}
