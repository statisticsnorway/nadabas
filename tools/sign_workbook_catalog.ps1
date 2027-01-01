[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ReleaseDirectory,
    [Parameter(Mandatory)][string]$SignTool
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath $ReleaseDirectory).Path
$publisher = 'A70F7882B2F9F5C6D23A22C8AEC70211854B9EAF'
$proof = Join-Path $root 'workbook-v1.txt'
$book = Join-Path $root 'NADABAS.xlam'
$catalog = Join-Path $root 'workbook-v1.cat'
if (Test-Path -LiteralPath $catalog) { throw 'A catalog already exists in this directory.' }
$lease = [IO.File]::OpenRead($proof)
try {
    $bookLease = [IO.File]::OpenRead($book)
    try {
        # Verify the pinned Office publisher and both Ed25519 signatures before approval.
        $project = Join-Path (Split-Path $PSScriptRoot) 'dotnet\tools\Nadabas.FeedSigning'
        & dotnet run --project $project -c Release -p:RestoreLockedMode=true -- verify-workbook $root
        if ($LASTEXITCODE) { throw 'Workbook release verification failed.' }
        New-FileCatalog -Path $proof -CatalogFilePath $catalog -CatalogVersion 2.0 | Out-Null
        & $SignTool sign /sha1 $publisher /s My /fd SHA256 /tr 'http://timestamp.globalsign.com/tsa/r45standard' /td SHA256 $catalog
        if ($LASTEXITCODE) { throw 'Signing the release catalog failed.' }
        $signed = Get-AuthenticodeSignature -LiteralPath $catalog
        if ($signed.Status -ne 'Valid' -or $signed.SignerCertificate.Thumbprint -ne $publisher -or
            -not $signed.TimeStamperCertificate) { throw 'The catalog signature or timestamp is invalid.' }
        & $SignTool verify /pa /c $catalog $proof
        if ($LASTEXITCODE) { throw 'Release receipt membership check failed.' }
    } finally { $bookLease.Dispose() }
} finally { $lease.Dispose() }
