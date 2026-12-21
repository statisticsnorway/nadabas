[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$BuildDirectory,
    [Parameter(Mandatory)][string]$LegacyWorkbook,
    [switch]$CheckInstalledExcel,
    [switch]$SimulateExcelState,
    [string]$PreviousSignedPayload,
    [switch]$ExercisePackageUpdater
)
$ErrorActionPreference = 'Stop'
$dir = (Resolve-Path -LiteralPath $BuildDirectory).Path
$record = Get-Content -Raw -LiteralPath (Join-Path $dir 'build-record.json') | ConvertFrom-Json
$smoke = @($record.installers | Where-Object variant -eq 'smoke')
if ($smoke.Count -ne 1 -or (Get-FileHash $smoke[0].file).Hash -ne $smoke[0].sha256 -or
    (Get-Item $smoke[0].file).VersionInfo.ProductName.Trim() -ne 'NADABAS Framework Installer Smoke') {
    throw 'Use the matching isolated Framework smoke build.'
}
if (-not $SimulateExcelState -and @(Get-Process EXCEL -ErrorAction SilentlyContinue).Count) { throw 'An Excel session is open. Retry the rehearsal after it closes.' }
$root = Join-Path $dir 'test-profile/installation'
if ([IO.Path]::GetFullPath($record.smokeRoot) -ne [IO.Path]::GetFullPath($root) -or
    (Test-Path -LiteralPath (Split-Path $root))) { throw 'Use a fresh isolated build directory.' }
$legacyHash = '79F8942227815F0B47BC99AEE6BF82417D94C25C32EB6657CCF0B08B7514FC40'
if ((Get-FileHash -LiteralPath $LegacyWorkbook).Hash -ne $legacyHash) { throw 'Use the approved 6.02.012 workbook as the starting point.' }
$scope = 'HKCU:\Software\NADABAS\FrameworkPilotSmoke'
$uninstall = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\NadabasFrameworkPilotSmoke_is1'
if ((Test-Path $scope) -or (Test-Path $uninstall)) { throw 'An earlier isolated installation requires review.' }
$options = "$scope\Excel\Options"
$active = '/R "' + $root + '\Nadabas.Startup.xll"'
$legacy = '"NADABAS.XLAM"'
$profile = Join-Path (Split-Path $root) 'profile/AddIns'
$copy = Join-Path $profile 'NADABAS.XLAM'
$checks = [Collections.Generic.List[string]]::new()
function Check([string]$Label, [bool]$Success) {
    if (-not $Success) { throw "Failed $Label" }
    $checks.Add($Label)
}
function Invoke-TestSetup([string]$Program, [string[]]$Extra, [bool]$Success) {
    $log = Join-Path $dir ("rehearsal-" + [guid]::NewGuid().ToString('N') + '.log')
    $argsList = @('/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART',('/LOG="' + $log + '"')) + $Extra
    if ($SimulateExcelState -and -not ($Extra -like '/TESTEXCELSTATE=*')) { $argsList += '/TESTEXCELSTATE=closed' }
    $process = Start-Process -FilePath $Program -ArgumentList $argsList -WindowStyle Hidden -Wait -PassThru
    if (($process.ExitCode -eq 0) -ne $Success) { throw "Unexpected Setup result $($process.ExitCode). See $log" }
}
$setup = $smoke[0].file
$otherFolder = New-Item -ItemType Directory -Path (Join-Path $dir 'second-source')
$movedSetup = Join-Path $otherFolder.FullName (Split-Path $setup -Leaf)
Copy-Item -LiteralPath $setup -Destination $movedSetup
New-Item -ItemType Directory -Path $profile -Force | Out-Null
New-Item -Path $options -Force | Out-Null
New-ItemProperty $options OPEN -Value 'unrelated.xll' | Out-Null
$remove = Join-Path $root 'unins000.exe'
if ($record.packageVersion -in @('6.2.13.1','6.2.14.1','6.2.14.2','6.2.14.4','6.2.14.5','6.2.15.1')) {
    $public = @($record.installers | Where-Object variant -eq 'package')[0]
    $metadata = (Get-Item -LiteralPath $public.file).VersionInfo
    Check 'public product name, version and installer filename' (
        $metadata.ProductName.Trim() -ceq 'NADABAS for Excel' -and
        $metadata.ProductVersion.Trim() -ceq $record.packageVersion -and
        (Split-Path $public.file -Leaf) -cin @("NADABAS-$($record.packageVersion)-Setup.exe","UNSIGNED-NADABAS-$($record.packageVersion)-Setup.exe") -and
        (Get-FileHash -LiteralPath $public.file).Hash -eq $public.sha256)
    $prior = Join-Path (Split-Path $root) 'NADABAS-Loader-Test'
    New-Item -ItemType Directory -Path $prior | Out-Null
    $managedMarker = Join-Path $prior '.nadabas-version-store'
    [IO.File]::WriteAllText($managedMarker, 'isolated managed installation')
    Invoke-TestSetup $setup @('/TESTEXCELARCH=x86','/NADABASLANG=3') $false
    Check 'managed installation in earlier directory preserved' ((Test-Path $managedMarker) -and -not (Test-Path $remove))
    Remove-Item -LiteralPath $managedMarker
    # Recreate the previous internal installer's per-user location and active entry.
    New-Item -Path $uninstall | Out-Null
    Invoke-TestSetup $setup @('/TESTEXCELARCH=x64','/NADABASLANG=3') $false
    Check 'incomplete existing install registration left intact' ((Test-Path $uninstall) -and -not (Test-Path $remove))
    New-ItemProperty $uninstall InstallLocation -Value ($prior + '\') | Out-Null
    New-ItemProperty $uninstall DisplayVersion -Value '1.1.3' | Out-Null
    Copy-Item -LiteralPath (Join-Path $dir 'payload/x64.xll') -Destination (Join-Path $prior 'Nadabas.Startup.xll')
    Copy-Item -LiteralPath (Join-Path $dir 'payload/NADABAS.xlam') -Destination $prior
    if ($record.updateHelperSha256) {
        $oldTools = New-Item -ItemType Directory -Path (Join-Path $prior 'updater')
        Copy-Item -LiteralPath (Join-Path $dir 'payload/Nadabas.PackageUpdate.exe') -Destination $oldTools.FullName
    }
    [IO.File]::WriteAllText((Join-Path $prior 'excel-architecture.txt'), 'x64')
    $oldEntry = '/R "' + $prior + '\Nadabas.Startup.xll"'
    New-ItemProperty $options OPEN1 -Value $oldEntry | Out-Null
    Invoke-TestSetup $setup @('/TESTEXCELARCH=x64','/NADABASLANG=3') $true
    Check 'internal install upgraded in the registered directory with one NADABAS entry' (
        (Get-ItemPropertyValue $uninstall DisplayVersion) -ceq $record.packageVersion -and
        (Get-ItemPropertyValue $options OPEN1) -ceq $oldEntry -and
        (Get-Item $options).GetValueNames().Count -eq 2 -and -not (Test-Path $remove))
    Invoke-TestSetup (Join-Path $prior 'unins000.exe') @() $true
    Check 'upgraded internal installation unregistered cleanly' (
        -not (Test-Path $uninstall) -and (Get-Item $options).GetValueNames().Count -eq 1)
}
if ($SimulateExcelState) {
    Invoke-TestSetup $setup @('/TESTEXCELARCH=x64','/NADABASLANG=3','/TESTEXCELSTATE=open') $false
    Check 'setup refused while Excel was open' (-not (Test-Path $remove))
}
if ($CheckInstalledExcel) {
    Invoke-TestSetup $setup @('/NADABASLANG=3') $true
    $discovered = Get-Content -Raw -LiteralPath (Join-Path $root 'excel-architecture.txt')
    Check "installed Excel discovered as $discovered" ($discovered -in @('x86','x64') -and
        (Get-FileHash (Join-Path $root 'Nadabas.Startup.xll')).Hash -eq (Get-FileHash (Join-Path $dir "payload/$discovered.xll")).Hash)
    Invoke-TestSetup $remove @() $true
}
foreach ($arch in @('x86','x64')) {
    $first = @("/TESTEXCELARCH=$arch", '/NADABASLANG=4')
    Invoke-TestSetup $setup $first $true
    if ($record.packageVersion -in @('6.2.13.1','6.2.14.1','6.2.14.2','6.2.14.4','6.2.14.5','6.2.15.1')) {
        Check "$arch new install uses new directory, retains license and reports the package version" (
            (Get-ItemPropertyValue $uninstall InstallLocation).TrimEnd('\') -eq $root -and
            (Get-ItemPropertyValue $uninstall DisplayVersion) -ceq $record.packageVersion -and
            (Get-FileHash -LiteralPath (Join-Path $root 'LICENSE.md')).Hash -eq
                (Get-FileHash -LiteralPath (Join-Path (Split-Path $PSScriptRoot) 'LICENSE.md')).Hash)
    }
    Check "$arch fresh startup registration" ((Get-ItemPropertyValue $options OPEN1) -ceq $active)
    $xll = Join-Path $root 'Nadabas.Startup.xll'
    Check "$arch correct startup bytes" ((Get-FileHash $xll).Hash -eq (Get-FileHash (Join-Path $dir "payload/$arch.xll")).Hash)
    Check "$arch approved workbook" ((Get-FileHash (Join-Path $root 'NADABAS.xlam')).Hash -eq $record.workbookSha256)
    if ($PreviousSignedPayload) {
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload 'NADABAS.xlam') -Destination (Join-Path $root 'NADABAS.xlam') -Force
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload "$arch.xll") -Destination $xll -Force
        $earlierHelper = Join-Path $PreviousSignedPayload 'Nadabas.PackageUpdate.exe'
        $installedHelper = Join-Path $root 'updater/Nadabas.PackageUpdate.exe'
        if (Test-Path -LiteralPath $earlierHelper) { Copy-Item -LiteralPath $earlierHelper -Destination $installedHelper -Force }
        [IO.File]::AppendAllText($xll, 'modified upgrade fixture')
        $changed = (Get-FileHash $xll).Hash
        Invoke-TestSetup $setup $first $false
        Check "$arch modified earlier pilot preserved" ((Get-FileHash $xll).Hash -eq $changed)
        Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload "$arch.xll") -Destination $xll -Force
        if ($ExercisePackageUpdater -and $arch -eq 'x64') {
            $earlier = Get-Content -Raw -LiteralPath (Join-Path (Split-Path $PreviousSignedPayload) 'build-record.json') | ConvertFrom-Json
            if (-not $earlier.signed -or -not $record.signed -or -not (Test-Path -LiteralPath $earlierHelper)) { throw 'Use two signed automatic-update packages.' }
            Set-ItemProperty $uninstall DisplayVersion -Value $earlier.packageVersion
            $job = & $installedHelper stage-for-excel $root $setup --smoke | ConvertFrom-Json
            if ($LASTEXITCODE -or $job.Version -ne $record.packageVersion) { throw 'The earlier updater could not stage the signed test package.' }
            $jobCache = Join-Path ($root + '-package-cache') $job.Id
            $cachedHelper = Join-Path $jobCache 'Nadabas.PackageUpdate.exe'
            $result = & $cachedHelper apply $jobCache | ConvertFrom-Json
            if ($LASTEXITCODE -or $result.status -ne 'installed') { throw 'The signed cached updater did not complete Setup.' }
            Check 'signed updater applied the newer package in the isolated installation' ((Get-ItemPropertyValue $uninstall DisplayVersion) -eq $record.packageVersion)
            # The restart waiter normally clears this pointer after Apply succeeds.
            Remove-Item -LiteralPath (Join-Path $root 'pending-platform-update')
        } else {
            Invoke-TestSetup $setup $first $true
        }
        Check "$arch earlier signed pilot upgraded in place" ((Get-FileHash $xll).Hash -eq (Get-FileHash (Join-Path $dir "payload/$arch.xll")).Hash -and
            (Get-FileHash (Join-Path $root 'NADABAS.xlam')).Hash -eq $record.workbookSha256)
        if ($record.packageVersion -eq '6.2.14.5' -and
            (Get-FileHash -LiteralPath $earlierHelper).Hash -eq '3BF4C20FEFCA93C32F0020978B05D3B766E5019306BE24BE0F072CFCF9CBFF4E') {
            Copy-Item -LiteralPath (Join-Path $PreviousSignedPayload "$arch.xll") -Destination $xll -Force
            Copy-Item -LiteralPath $earlierHelper -Destination $installedHelper -Force
            Remove-Item -LiteralPath $uninstall
            [IO.File]::AppendAllText($installedHelper, 'changed helper fixture')
            Invoke-TestSetup $setup $first $false
            Check "$arch missing registration and changed helper refused" (-not (Test-Path $uninstall))
            Copy-Item -LiteralPath $earlierHelper -Destination $installedHelper -Force
            Set-ItemProperty $options OPEN1 -Value 'unrelated-other.xll'
            Invoke-TestSetup $setup $first $false
            Check "$arch missing registration requires matching Excel entry" ((Get-ItemPropertyValue $options OPEN1) -eq 'unrelated-other.xll')
            Set-ItemProperty $options OPEN1 -Value $active
            Invoke-TestSetup $setup $first $true
            Check "$arch original pilot registration repaired" ((Get-ItemPropertyValue $uninstall DisplayVersion) -eq '6.2.14.5' -and
                (Get-FileHash $installedHelper).Hash -eq $record.updateHelperSha256 -and (Get-ItemPropertyValue $options OPEN1) -eq $active)
        }
    }
    $other = if ($arch -eq 'x86') { 'x64' } else { 'x86' }
    Invoke-TestSetup $movedSetup @("/TESTEXCELARCH=$other") $false
    Invoke-TestSetup $movedSetup @("/TESTEXCELARCH=$arch") $true
    Check "$arch repair from another folder" ((Get-Item $options).GetValueNames().Count -eq 2 -and
        (Get-ItemPropertyValue "$scope\Language" Code) -eq '4')
    Invoke-TestSetup $remove @() $true
    Check "$arch clean uninstall" ((Get-Item $options).GetValueNames().Count -eq 1 -and -not (Test-Path $xll))
}
Copy-Item -LiteralPath $LegacyWorkbook -Destination $copy
New-ItemProperty $options OPEN1 -Value $legacy | Out-Null
$first = @('/TESTEXCELARCH=x86','/NADABASLANG=6')
New-ItemProperty $options OPEN2 -Value $legacy | Out-Null
Invoke-TestSetup $setup $first $false
Check 'duplicate legacy refused' (-not (Test-Path $remove) -and (Get-ItemPropertyValue $options OPEN1) -ceq $legacy)
Remove-ItemProperty $options OPEN2
$manager = New-Item "$scope\Excel\Add-in Manager" -Force
$custom = Join-Path $dir 'custom/NADABAS.xlam'
New-ItemProperty $manager.PSPath -Name $custom -Value '' | Out-Null
Invoke-TestSetup $setup $first $false
Check 'ambiguous relative library refused' (-not (Test-Path $remove))
Remove-ItemProperty $manager.PSPath -Name $custom
Set-ItemProperty $options OPEN1 -Value ('/R "' + $custom + '"')
Invoke-TestSetup $setup $first $false
Check 'custom registration preserved' ((Get-ItemPropertyValue $options OPEN1) -ceq ('/R "' + $custom + '"'))
[IO.File]::AppendAllText($copy, 'modified test fixture')
$customHash = (Get-FileHash -LiteralPath $copy).Hash
$customFixture = Join-Path $dir 'original-local-fixture.xlam'
Copy-Item -LiteralPath $copy -Destination $customFixture
$backup = $root + '-legacy-backup'
$backupWorkbook = Join-Path $backup 'NADABAS.XLAM'
$journal = Join-Path $backup 'registration.txt'
# A file at the intended directory name prevents the final backup rename.
# Silent Setup must report that failure and leave the user's original entry intact.
Set-ItemProperty $options OPEN1 -Value $legacy
New-Item -ItemType File -Path $backup -Value 'test backup name conflict' -ErrorAction Stop | Out-Null
Invoke-TestSetup $setup @('/TESTEXCELARCH=x64','/NADABASLANG=6') $false
Check 'failed backup commit reported before changing Excel startup' (
    (Get-ItemPropertyValue $options OPEN1) -ceq $legacy -and
    (Get-FileHash $copy).Hash -eq $customHash -and
    [IO.File]::ReadAllText($backup) -ceq 'test backup name conflict')
Remove-Item -LiteralPath $backup
foreach ($arch in @('x64','x86')) {
    $original = if ($arch -eq 'x64') { $legacy } else { '/R "' + $copy + '"' }
    Set-ItemProperty $options OPEN1 -Value $original
    $install = @("/TESTEXCELARCH=$arch", '/NADABASLANG=6')
    Invoke-TestSetup $setup $install $true
    Check "$arch active unlisted workbook switched automatically" ((Get-ItemPropertyValue $options OPEN1) -ceq $active -and
        (Get-Item $options).GetValueNames().Count -eq 2 -and (Get-ItemPropertyValue $options OPEN) -ceq 'unrelated.xll' -and
        (Get-FileHash (Join-Path $root 'NADABAS.xlam')).Hash -eq $record.workbookSha256)
    $saved = Get-Content -LiteralPath $journal
    Check "$arch original backed up and left in place" ((Get-FileHash $copy).Hash -eq $customHash -and
        (Get-FileHash $backupWorkbook).Hash -eq $customHash -and $saved[0] -ceq 'NADABAS legacy registration v3 REG_SZ local original' -and
        $saved[1] -ceq 'OPEN1' -and $saved[2] -ceq $original -and $saved[3] -ceq $customHash)
    Invoke-TestSetup $movedSetup $install $true
    if ($arch -eq 'x64') {
        $marker = Join-Path $root 'legacy-migration.required'
        # Replay an interruption after the backup commit and before the OPEN switch.
        Set-ItemProperty $options OPEN1 -Value $original
        [IO.File]::Delete($marker)
        [IO.File]::WriteAllText((Join-Path $backup 'marker-1.preparing'), 'interrupted marker')
        Invoke-TestSetup $movedSetup $install $true
        Check 'interrupted local handoff resumed' ((Get-ItemPropertyValue $options OPEN1) -ceq $active -and
            (Get-Content -Raw $marker) -ceq ('3 ' + (Get-FileHash $journal).Hash))
        [IO.File]::AppendAllText($backupWorkbook,'changed backup')
        Invoke-TestSetup $remove @() $false
        Check 'damaged local backup blocks rollback' ((Get-ItemPropertyValue $options OPEN1) -ceq $active -and (Get-FileHash $copy).Hash -eq $customHash)
        Copy-Item $customFixture $backupWorkbook -Force
        # A valid-looking alternate spelling still differs from the committed journal.
        $journalBytes = [IO.File]::ReadAllBytes($journal)
        $saved[2] = 'NADABAS.xlam'
        [IO.File]::WriteAllLines($journal, [string[]]$saved)
        Invoke-TestSetup $remove @() $false
        Check 'changed journal blocks rollback' ((Get-ItemPropertyValue $options OPEN1) -ceq $active)
        [IO.File]::WriteAllBytes($journal, $journalBytes)
        [IO.File]::AppendAllText($copy,'changed since installation')
        Invoke-TestSetup $remove @() $false
        Check 'changed local original preserved' ((Get-FileHash $copy).Hash -ne $customHash -and (Get-ItemPropertyValue $options OPEN1) -ceq $active)
        [IO.File]::Delete($copy)
        Invoke-TestSetup $remove @() $false
        Check 'missing local original never silently recreated' (-not (Test-Path $copy) -and (Get-ItemPropertyValue $options OPEN1) -ceq $active)
        Copy-Item $customFixture $copy
    }
    Invoke-TestSetup $remove @() $true
    Check "$arch exact original startup restored" ((Get-ItemPropertyValue $options OPEN1) -ceq $original -and
        (Get-FileHash $copy).Hash -eq $customHash -and (Get-ItemPropertyValue $options OPEN) -ceq 'unrelated.xll')
}
# A new installation must respect the current inactive state even when a
# previous uninstall retained a journal for this same workbook.
Remove-ItemProperty $options OPEN1
New-ItemProperty $manager.PSPath -Name $copy -Value '' | Out-Null
Invoke-TestSetup $setup $first $true
Check 'inactive custom workbook preserved during install' ((Get-FileHash -LiteralPath $copy).Hash -eq $customHash -and
    (Get-ItemPropertyValue $options OPEN1) -ceq $active -and
    (Get-FileHash -LiteralPath (Join-Path $root 'NADABAS.xlam')).Hash -eq $record.workbookSha256 -and
    -not (Test-Path -LiteralPath $backup) -and (Test-Path -LiteralPath ($backup + '.retained-1/registration.txt')))
Invoke-TestSetup $remove @() $true
Check 'inactive custom add-in remains available after uninstall' ((Get-FileHash -LiteralPath $copy).Hash -eq $customHash -and
    (Get-Item $manager.PSPath).GetValueNames() -contains $copy -and
    (Get-Item $options).GetValueNames().Count -eq 1 -and (Get-ItemPropertyValue $options OPEN) -ceq 'unrelated.xll')
Remove-ItemProperty $manager.PSPath -Name $copy
New-ItemProperty $options OPEN1 -Value $legacy | Out-Null
Copy-Item -LiteralPath $LegacyWorkbook -Destination $copy -Force
# The failed commit fixture can already have left this staging directory.
New-Item -ItemType Directory -Path ($root + '-legacy-backup.preparing') -Force | Out-Null
Invoke-TestSetup $setup $first $true
Check 'resumed interrupted backup and switched' ((Get-FileHash (Join-Path $backup 'NADABAS.XLAM')).Hash -eq $legacyHash -and
    (Get-ItemPropertyValue $options OPEN1) -ceq $active)
Invoke-TestSetup $movedSetup @('/TESTEXCELARCH=x86') $true
New-ItemProperty $manager.PSPath -Name $custom -Value '' | Out-Null
Invoke-TestSetup $remove @() $false
Check 'ambiguous relative rollback refused' ((Get-ItemPropertyValue $options OPEN1) -ceq $active -and (Test-Path $remove))
Remove-ItemProperty $manager.PSPath -Name $custom
Set-ItemProperty $options OPEN1 -Value 'later-addin.xll'
Invoke-TestSetup $remove @() $false
Check 'rollback conflict preserved' ((Get-ItemPropertyValue $options OPEN1) -ceq 'later-addin.xll' -and (Test-Path $remove))
Set-ItemProperty $options OPEN1 -Value $active
Invoke-TestSetup $remove @() $true
Check '6.02.012 exact startup restored' ((Get-ItemPropertyValue $options OPEN1) -ceq $legacy -and
    (Get-FileHash $copy).Hash -eq $legacyHash -and (Get-ItemPropertyValue $options OPEN) -ceq 'unrelated.xll' -and
    (Get-Item $options).GetValueNames().Count -eq 2)
# The fixed synthetic key was absent before this rehearsal.
Remove-Item -LiteralPath $scope -Recurse
[ordered]@{ scope='Isolated compiled Setup and Uninstall, simulated Excel architectures'; passed=$true
    checks=$checks.ToArray(); installerSha256=$smoke[0].sha256 } |
    ConvertTo-Json | Set-Content -LiteralPath (Join-Path $dir 'rehearsal.json') -Encoding utf8
Write-Output "Passed $($checks.Count) checks."
