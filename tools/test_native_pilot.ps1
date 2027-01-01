[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$BuildDirectory,
    [Parameter(Mandatory)][string]$WorkbookReleaseDirectory,
    [Parameter(Mandatory)][string]$PreviousWorkbookReleaseDirectory,
    [Parameter(Mandatory)][string]$PreviousSignedPayload,
    [Parameter(Mandatory)][string]$PreviousNativePayload,
    [Parameter(Mandatory)][string]$Previous016Payload
)
$ErrorActionPreference = 'Stop'
$dir = (Resolve-Path -LiteralPath $BuildDirectory).Path
$release = (Resolve-Path -LiteralPath $WorkbookReleaseDirectory).Path
$record = Get-Content -Raw -LiteralPath (Join-Path $dir 'build-record.json') | ConvertFrom-Json
$installer = @($record.installers | Where-Object variant -eq 'smoke')
$testProfile = Join-Path $dir 'test-profile'
$root = Join-Path $testProfile 'installation'
$scope = 'HKCU:\Software\NADABAS\NativePilotSmoke'
$uninstall = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\NadabasNativePilotSmoke_is1'
if ($record.packageVersion -ne '6.2.16.3' -or $record.vbaVersion -ne '6.02.016' -or $installer.Count -ne 1 -or
    $record.smokeRoot -ne $root -or (Test-Path -LiteralPath $testProfile) -or
    (Test-Path -LiteralPath $scope) -or (Test-Path -LiteralPath $uninstall) -or
    @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue).Count) { throw 'Use a fresh isolated test build with Excel closed.' }
$setup = $installer[0].file
if ((Get-FileHash -LiteralPath $setup).Hash -ne $installer[0].sha256 -or
    (Get-Item -LiteralPath $setup).VersionInfo.ProductName.Trim() -ne 'NADABAS Native Installer Smoke') {
    throw 'Expected the matching isolated installer.'
}
$probe = Join-Path $dir 'NativeWorkbookProbe.exe'
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /platform:anycpu /reference:System.Net.Http.dll /reference:System.Windows.Forms.dll "/out:$probe" (Join-Path $PSScriptRoot 'native_workbook_probe.cs')
if ($LASTEXITCODE) { throw 'Probe compilation failed.' }
function Invoke-NativeFixture([string]$File, [string[]]$Extra, [bool]$Expected) {
    $log = Join-Path $dir ("setup-" + [guid]::NewGuid().ToString('N') + '.log')
    $parameters = @('/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART',('/LOG="' + $log + '"')) + $Extra
    $process = Start-Process -FilePath $File -ArgumentList $parameters -WindowStyle Hidden -Wait -PassThru
    if (($process.ExitCode -eq 0) -ne $Expected) { throw "Unexpected installer result. See $log" }
}
$options = "$scope\Excel\Options"
$direct = '/R "' + $root + '\AddIn\NADABAS.xlam"'
$old = '/R "' + $root + '\Nadabas.Startup.xll"'
$legacy = '"NADABAS.XLAM"'
$remove = Join-Path $root 'unins000.exe'
$legacyFolder = New-Item -ItemType Directory -Path (Join-Path $testProfile 'profile\AddIns') -Force
Copy-Item -LiteralPath (Join-Path $dir 'payload\NADABAS.xlam') -Destination $legacyFolder.FullName
New-Item -Path $options -Force | Out-Null
New-ItemProperty -LiteralPath $options -Name OPEN -Value 'unrelated.xll' | Out-Null
New-ItemProperty -LiteralPath $options -Name OPEN1 -Value $legacy | Out-Null
Invoke-NativeFixture $setup @('/TESTEXCELARCH=x64','/TESTEXCELSTATE=open','/NADABASLANG=3') $false
foreach ($arch in 'x64','x86') {
    $flags = @("/TESTEXCELARCH=$arch",'/TESTEXCELSTATE=closed','/NADABASLANG=3')
    if ($arch -eq 'x86') {
        # Simulate the signed compact pilot with an already activated update.
        $updater = New-Item -ItemType Directory -Path (Join-Path $root 'updater') -Force
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload 'x86.xll') -Destination (Join-Path $root 'Nadabas.Startup.xll')
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload 'NADABAS.xlam') -Destination $root
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload 'Nadabas.PackageUpdate.exe') -Destination $updater.FullName
        [IO.File]::WriteAllText((Join-Path $root 'excel-architecture.txt'), 'x86')
        [IO.File]::WriteAllText((Join-Path $root 'legacy-migration.required'), '1')
        $slot = New-Item -ItemType Directory -Path (Join-Path $root 'workbook-updates\6.02.015') -Force
        foreach ($asset in 'NADABAS.xlam','workbook-v1.txt') {
            Copy-Item -LiteralPath (Join-Path $PreviousWorkbookReleaseDirectory $asset) -Destination $slot.FullName
        }
        [IO.File]::WriteAllText((Join-Path $root 'workbook-updates\state'),'6.02.015|6.02.014||||0')
        New-Item -Path $uninstall | Out-Null
        New-ItemProperty -LiteralPath $uninstall -Name InstallLocation -Value ($root + '\') | Out-Null
        Set-ItemProperty -LiteralPath $options -Name OPEN1 -Value $old
    }
    Invoke-NativeFixture $setup $flags $true
    if ((Get-FileHash -LiteralPath (Join-Path $root 'AddIn\NADABAS.xlam')).Hash -ne $record.workbookSha256) {
        throw 'The bundled signed 6.02.016 workbook was not activated.'
    }
    $entry = Get-ItemProperty -LiteralPath $options
    if ($entry.OPEN -ne 'unrelated.xll' -or $entry.OPEN1 -ne $direct -or $entry.OPEN2) { throw 'Unexpected Excel registration.' }
    if ($arch -eq 'x64') {
        & $probe $root $release
        if ($LASTEXITCODE) { throw 'Native updater probe failed.' }
        # A signed 6.2.16.1 installation with the supervised 017 trial already active.
        foreach ($item in 'Nadabas.NativeUpdate.exe','Nadabas.NativeUpdate.exe.config','Chaos.NaCl.dll') {
            Copy-Item -LiteralPath (Join-Path $Previous016Payload $item) -Destination (Join-Path $root "native\$item") -Force
        }
        $journal = Join-Path $root 'workbook-updates\state'
        $previousState = '6.02.017|6.02.014|||6.02.015|0'
        [IO.File]::WriteAllText($journal, $previousState)
        Invoke-NativeFixture $setup $flags $true
        if ((Get-FileHash -LiteralPath (Join-Path $root 'AddIn\NADABAS.xlam')).Hash -ne
            (Get-FileHash -LiteralPath (Join-Path $release 'NADABAS.xlam')).Hash -or
            [IO.File]::ReadAllText($journal) -ne $previousState) {
            throw 'Setup downgraded the supervised trial.'
        }
        Write-Output 'Verified migration from signed 6.2.16.1 with 6.02.017 already installed.'
        # Reproduce the 6.2.14.6 native installation with the previous prerelease blocked.
        foreach ($item in 'Nadabas.NativeUpdate.exe','Nadabas.NativeUpdate.exe.config','Chaos.NaCl.dll') {
            Copy-Item -LiteralPath (Join-Path $PreviousNativePayload $item) -Destination (Join-Path $root "native\$item") -Force
        }
        Remove-Item -LiteralPath (Join-Path $root 'native\NADABAS.xlam')
        Copy-Item -LiteralPath (Join-Path $root 'NADABAS.xlam') -Destination (Join-Path $root 'AddIn\NADABAS.xlam') -Force
        [IO.File]::WriteAllText((Join-Path $root 'workbook-updates\state'),'6.02.014||||6.02.015|0')
        Invoke-NativeFixture $setup $flags $true
        if ((Get-FileHash -LiteralPath (Join-Path $root 'AddIn\NADABAS.xlam')).Hash -ne $record.workbookSha256 -or
            [IO.File]::ReadAllText((Join-Path $root 'workbook-updates\state')) -ne '6.02.016|6.02.014|||6.02.015|0') {
            throw 'The native upgrade failed.'
        }
        Invoke-NativeFixture $setup $flags $true
        Write-Output 'Verified native 6.2.14.6 upgrade, block retention and repair.'
    }
    Invoke-NativeFixture $remove @('/TESTEXCELSTATE=closed') $true
    $entry = Get-ItemProperty -LiteralPath $options
    if ($entry.OPEN -ne 'unrelated.xll' -or $entry.OPEN1 -ne $legacy) { throw 'Uninstall did not restore Excel registration.' }
    Write-Output "$arch isolated registration, update preservation and uninstall passed."
}
if (Test-Path -LiteralPath $uninstall) { throw 'Test uninstall entry remains.' }
Remove-Item -LiteralPath 'HKCU:\Software\NADABAS\NativePilotSmoke' -Recurse
Write-Output 'Native pilot rehearsal passed.'
