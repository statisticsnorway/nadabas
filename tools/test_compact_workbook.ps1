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
$compiler = Join-Path $env:SystemRoot 'Microsoft.NET/Framework/v4.0.30319/csc.exe'
$source = Join-Path $PSScriptRoot 'compact_workbook_probe.cs'
$architectures = if ([Environment]::Is64BitOperatingSystem) { 'x86','x64' } else { 'x86' }
foreach ($arch in $architectures) {
    $probe = Join-Path $fixture "probe-$arch.exe"
    & $compiler /nologo /target:exe "/platform:$arch" "/out:$probe" $source
    if ($LASTEXITCODE) { throw "Building the $arch verification host failed." }
    & $probe $assembly $baseline $release (Join-Path $fixture $arch)
    if ($LASTEXITCODE) { throw "The $arch signed-workbook rehearsal failed." }
}
