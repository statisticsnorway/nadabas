[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Workbook,
    [Parameter(Mandatory)][string]$Compiler,
    [Parameter(Mandatory)][string]$Output,
    [ValidateSet('1.1.1','1.1.3','6.2.13.1','6.2.14.1','6.2.14.2','6.2.14.4','6.2.14.5','6.2.19.2','6.2.15.1')][string]$PackageVersion = '6.2.19.2',
    [string]$BundledWorkbook,
    [string]$WorkbookReleaseDirectory,
    [string]$Pilot110Payload,
    [string]$Pilot113Payload,
    [string]$AllowedSigners,
    [string]$SignTool
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot
$publisher = 'A70F7882B2F9F5C6D23A22C8AEC70211854B9EAF'
$digest = 'B51B3689F3391A6951DCB01533D93636BB9EC860FC6ECBE785C070E55EE6789A'
$native = $PackageVersion -eq '6.2.19.2'
if ($native -ne [bool]$BundledWorkbook) { throw 'Only Setup 6.2.19.2 requires -BundledWorkbook with the approved 6.02.019 file.' }
$repair = $native -or $PackageVersion -eq '6.2.14.5'
$compact = $repair -or $PackageVersion -eq '6.2.14.4'
$passwordFix = $compact -or $PackageVersion -in @('6.2.14.1','6.2.14.2')
$automatic = $compact -or $PackageVersion -in @('6.2.14.2','6.2.15.1')
$workbook015 = $PackageVersion -eq '6.2.15.1'
$workbookVersion = if ($passwordFix) { '6.02.014' } else { '6.02.013' }
if ($passwordFix) { $digest = 'ECF7EC366ED57DAD04B5B1B2A8BBD7FF1B8AED7ED8876A14A2545352DEB34A08' }
if ($native) {
    $workbookVersion = '6.02.018'
    $digest = '6F74863A94D30CF1AFDB843D978C40A0AF245383F783AD16039FFF533B9F3A65'
}
if ($workbook015) {
    $workbookVersion = '6.02.015'
    $digest = 'B7C2C0CF38EC66BFCF8220CE86DDB06D3870D6149DE7EA63A3281FED4756402F'
}
$distribution = $automatic -or $PackageVersion -in @('6.2.13.1','6.2.14.1')
if (($PackageVersion -eq '6.2.13.1') -and -not $Pilot113Payload) { $Pilot113Payload = Split-Path (Resolve-Path -LiteralPath $Workbook).Path }
if ($Pilot113Payload -and $PackageVersion -ne '6.2.13.1') { throw 'Use the signed 1.1.3 payload for 6.2.13.1 only.' }
if (($PackageVersion -eq '1.1.1') -ne [bool]$Pilot110Payload) {
    throw 'Use the pinned previous XLLs only for 1.1.1. Version 1.1.3 builds the background release checker.'
}
$approvedRevision = $null
if ($distribution -and $SignTool) {
    $changes = & git -C $repo status --porcelain
    if ($LASTEXITCODE -or $changes) { throw 'Build the signed distribution from a clean source checkout.' }
    if (-not $AllowedSigners) { $AllowedSigners = & git -C $repo config --path --get gpg.ssh.allowedSignersFile }
    if (-not $AllowedSigners) { throw 'Supply the independently approved SSH allowed_signers file.' }
    $check = & python (Join-Path $PSScriptRoot 'verify_release_source.py') --repository $repo --revision HEAD --allowed-signers $AllowedSigners
    if ($LASTEXITCODE) { throw 'Release source approval failed.' }
    $approvedRevision = ($check | ConvertFrom-Json).commit
}
function Assert-Publisher([string]$Path, [switch]$Timestamped) {
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Thumbprint -ne $publisher -or
        ($Timestamped -and -not $signature.TimeStamperCertificate)) { throw "SSB publisher verification failed for $Path" }
}
if (-not [IO.Path]::IsPathFullyQualified($Output) -or (Test-Path -LiteralPath $Output)) {
    throw 'Use a new absolute output directory.'
}
if ((Get-FileHash -LiteralPath $Workbook).Hash -ne $digest) { throw "Use the approved $workbookVersion NADABAS.xlam." }
Assert-Publisher $Workbook
if ($native) {
    $deployment = Get-Content -Raw -LiteralPath (Join-Path $repo 'dotnet/src/Nadabas.NativeUpdate/NativeDeployment.cs')
    if ($deployment -notmatch 'const string BundledDigest = "([A-F0-9]{64})";') { throw 'Missing native workbook approval.' }
    $bundledDigest = $Matches[1]
    if ((Get-FileHash -LiteralPath $BundledWorkbook).Hash -ne $bundledDigest) { throw 'Unapproved 6.02.019 workbook.' }
    Assert-Publisher $BundledWorkbook
    if ($deployment -notmatch 'const string BundledVersion = "6\.02\.019";' -or
        -not $deployment.Contains('const string BaselineDigest = "' + $digest + '";')) {
        throw 'Installer and update helper do not agree on the workbook versions.'
    }
}
if ($repair -and -not $native) {
    if (-not $WorkbookReleaseDirectory) { throw 'This Setup requires the published compact pilot release directory.' }
    $releasePath = (Resolve-Path -LiteralPath $WorkbookReleaseDirectory).Path
    & dotnet run --project (Join-Path $repo 'dotnet/tools/Nadabas.FeedSigning') -c Release -p:RestoreLockedMode=true "-p:WorkbookTrial017=$native" -- verify-pilot-approval $releasePath
    if ($LASTEXITCODE) { throw 'The approved pilot workbook and its publisher must verify before signing Setup.' }
}
$outputDir = (New-Item -ItemType Directory -Path $Output).FullName
$payload = (New-Item -ItemType Directory -Path (Join-Path $outputDir 'payload')).FullName
$build = Join-Path $outputDir 'build'
$timestamp = 'http://timestamp.globalsign.com/tsa/r45standard'
$helperHash = ''
if ($automatic) {
    $helperProject = Join-Path $repo 'dotnet/src/Nadabas.PackageUpdate'
    $helperOutput = Join-Path $build 'updater'
    if ($native) {
        & dotnet build (Join-Path $repo 'dotnet/src/Nadabas.NativeUpdate') -c Release -p:RestoreLockedMode=true -o $helperOutput
    } elseif ($compact) {
        & dotnet build (Join-Path $repo 'dotnet/src/Nadabas.WorkbookRestart') -c Release -p:RestoreLockedMode=true "-p:WorkbookPilotRepair=$repair" -o $helperOutput
    } else {
        & dotnet publish $helperProject -c Release -r win-x86 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:DebugType=None -p:FrameworkPackageUpdater=true -o $helperOutput
    }
    if ($LASTEXITCODE) { throw 'Building the independent update process failed.' }
    $helperName = if ($native) { 'Nadabas.NativeUpdate.exe' } else { 'Nadabas.PackageUpdate.exe' }
    $helper = Join-Path $payload $helperName
    $helperFile = if ($compact -and -not $native) { 'Nadabas.WorkbookRestart.exe' } else { $helperName }
    if ($native) {
        foreach ($item in 'Chaos.NaCl.dll','Nadabas.NativeUpdate.exe.config') {
            Copy-Item -LiteralPath (Join-Path $helperOutput $item) -Destination $payload
        }
    }
    Copy-Item (Join-Path $helperOutput $helperFile) $helper
    if ($SignTool) {
        & $SignTool sign /sha1 $publisher /s My /fd SHA256 /tr $timestamp /td SHA256 $helper
        if ($LASTEXITCODE) { throw 'Signing the update helper failed.' }
        Assert-Publisher $helper -Timestamped
    }
    $helperLease = [IO.File]::OpenRead($helper)
    try {
        if ($repair -and -not $native) {
            $approval = & $helper verify-approved-workbook $outputDir (Join-Path $releasePath 'NADABAS.xlam') | Out-String
            if ($LASTEXITCODE -ne 0 -or $approval.Trim() -ne 'pilot-workbook-approved') {
                throw 'The restart helper and the approved pilot release do not agree.'
            }
        }
        $helperHash = (Get-FileHash -InputStream $helperLease -Algorithm SHA256).Hash
    } finally { $helperLease.Dispose() }
}
if (-not ($Pilot110Payload -or $Pilot113Payload -or $native)) {
    & dotnet build (Join-Path $repo 'dotnet/src/Nadabas.ExcelStartup') -c Release -p:FrameworkVbaPrototype=true "-p:FrameworkWorkbook602014=$passwordFix" "-p:FrameworkWorkbook602015=$workbook015" "-p:UpdateHelperHash=$helperHash" "-p:CompactWorkbookPilot=$compact" "-p:WorkbookPilotRepair=$repair" -p:RestoreLockedMode=true --artifacts-path $build
    if ($LASTEXITCODE) { throw 'Framework startup build failed.' }
}
$book = Join-Path $payload 'NADABAS.xlam'
Copy-Item -LiteralPath $Workbook -Destination $book
if ((Get-FileHash -LiteralPath $book).Hash -ne $digest) { throw 'Unexpected staged workbook.' }
$options = @("/DPayloadDir=$payload", "/DPackageVersion=$PackageVersion")
if ($automatic) { $options += "/DUpdateHelperHash=$helperHash" }
$pilot110Hashes = @{
    x86='E8BF70C4E0843FD97559FF7D42CC34B5C48D5146819694615A7825714BDD7E64'
    x64='73F02E427BE230E0D4FE1BCEFCB9400D66DF3BDB7A5123D7F48BF08C60B16A59'
}
$pilot113Hashes = @{
    x86='BA7966D332BDD21F489B4182D8A93EFF0DA3D08DB85B9E352FBD6F47721E007E'
    x64='A3552A3BE07C8F86D4B69142D311F01A26BF82D54CB96D8CB6E1D126C3F3C39C'
}
if ($native) {
    $bundled = New-Item -ItemType Directory -Path (Join-Path $payload 'bundled')
    $current = Join-Path $bundled.FullName 'NADABAS.xlam'
    Copy-Item -LiteralPath $BundledWorkbook -Destination $current
    if ((Get-FileHash -LiteralPath $current).Hash -ne $bundledDigest) { throw 'Bundled workbook changed.' }
    $options += "/DBundledHash=$bundledDigest"
    $options += '/DChaosHash=' + (Get-FileHash -LiteralPath (Join-Path $payload 'Chaos.NaCl.dll')).Hash
    $options += '/DConfigHash=' + (Get-FileHash -LiteralPath (Join-Path $payload 'Nadabas.NativeUpdate.exe.config')).Hash
}
foreach ($arch in @('x86','x64')) {
    if ($native) {
        [IO.File]::WriteAllText((Join-Path $payload "$arch.txt"), $arch)
        continue
    }
    $xll = Join-Path $payload "$arch.xll"
    if ($Pilot110Payload -or $Pilot113Payload) {
        $previous = if ($distribution) { $Pilot113Payload } else { $Pilot110Payload }
        $expected = if ($distribution) { $pilot113Hashes[$arch] } else { $pilot110Hashes[$arch] }
        Copy-Item -LiteralPath (Join-Path $previous "$arch.xll") -Destination $xll
        if ((Get-FileHash -LiteralPath $xll).Hash -ne $expected) { throw "Unexpected signed component for $arch." }
        Assert-Publisher $xll -Timestamped
    } else {
        $suffix = if ($arch -eq 'x64') { '64' } else { '' }
        Copy-Item -LiteralPath (Join-Path $build "bin/Nadabas.ExcelStartup/release/publish/Nadabas.ExcelStartup-AddIn$suffix-packed.xll") -Destination $xll
    }
    if ($SignTool -and -not ($Pilot110Payload -or $Pilot113Payload)) {
        & $SignTool sign /sha1 $publisher /s My /fd SHA256 /tr $timestamp /td SHA256 $xll
        if ($LASTEXITCODE) { throw "Signing $arch startup failed." }
        Assert-Publisher $xll -Timestamped
    }
    $options += "/D${arch}Hash=" + (Get-FileHash -LiteralPath $xll).Hash
    [IO.File]::WriteAllText((Join-Path $payload "$arch.txt"), $arch)
}
$smokeRoot = Join-Path $outputDir 'test-profile/installation'
$records = foreach ($variant in @('smoke','package')) {
    $dest = Join-Path $outputDir $variant
    $variantOptions = @("/DPackageOutput=$dest")
    if ($variant -eq 'smoke') { $variantOptions += @('/DSmokeTest', "/DSmokeRoot=$smokeRoot") }
    $signedSetup = $SignTool -and ($variant -eq 'package' -or $automatic)
    $prefix = if ($signedSetup) { '' } else { 'UNSIGNED-' }
    $product = if ($distribution) { 'NADABAS' } else { 'NADABAS-Framework' }
    $file = "${prefix}$product-$PackageVersion-Setup.exe"
    if ($signedSetup) {
        $variantOptions += '/Snadabas_setup=$q' + (Resolve-Path -LiteralPath $SignTool).Path + '$q sign /sha1 ' + $publisher + ' /s My /fd SHA256 /tr ' + $timestamp + ' /td SHA256 $f'
    } else { $variantOptions += '/DUnsignedBuild' }
    & $Compiler @options @variantOptions (Join-Path $repo 'dotnet/packaging/framework-pilot.iss') | Tee-Object -Variable compilerLog | Out-Host
    if ($LASTEXITCODE) { throw "Inno compilation failed ($variant)." }
    $banner = $compilerLog | Select-String -Pattern '^Compiler engine version: Inno Setup ([0-9.]+)' | Select-Object -First 1
    if (-not $banner) { throw 'Could not identify the Inno Setup compiler version.' }
    $compilerVersion = $banner.Matches[0].Groups[1].Value
    $installer = Join-Path $dest $file
    if ($signedSetup) { Assert-Publisher $installer -Timestamped }
    [pscustomobject]@{ variant=$variant; file=$installer; sha256=(Get-FileHash $installer).Hash; bytes=(Get-Item $installer).Length }
}
[ordered]@{ packageVersion=$PackageVersion
    vbaVersion=if ($native) { '6.02.019' } else { $workbookVersion }
    workbookSha256=if ($native) { $bundledDigest } else { $digest }
    recoverySha256=if ($native) { $digest }
    updateHelperSha256=$helperHash; sourceCommit=$approvedRevision; compilerVersion=$compilerVersion
    x86Sha256=if (-not $native) { (Get-FileHash -LiteralPath (Join-Path $payload 'x86.xll')).Hash }
    x64Sha256=if (-not $native) { (Get-FileHash -LiteralPath (Join-Path $payload 'x64.xll')).Hash }
    signed=[bool]$SignTool; smokeRoot=$smokeRoot; installers=@($records) } |
    ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $outputDir 'build-record.json') -Encoding utf8
Write-Output "NADABAS Setup and isolated test installer prepared in $outputDir"
