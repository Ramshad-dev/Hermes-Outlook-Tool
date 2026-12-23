[CmdletBinding()]
param(
    [string]$OutDir = (Join-Path (Get-Location) "certs"),
    [string]$BaseName = "graph-prod",
    [string]$Subject = "CN=Hermes Outlook Graph",
    [int]$YearsValid = 2,
    [SecureString]$Password
)

$ErrorActionPreference = "Stop"

if (-not $Password) {
    $Password = Read-Host -AsSecureString "PFX passphrase"
}

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$stamp = Get-Date -Format "yyyyMMddTHHmmss"
$pfxPath = Join-Path $OutDir "$BaseName-$stamp.pfx"
$cerPath = Join-Path $OutDir "$BaseName-$stamp.cer"

$certificate = New-SelfSignedCertificate `
    -Subject $Subject `
    -CertStoreLocation "Cert:\CurrentUser\My" `
    -KeyExportPolicy Exportable `
    -KeySpec Signature `
    -KeyUsage DigitalSignature `
    -KeyAlgorithm RSA `
    -KeyLength 2048 `
    -NotAfter (Get-Date).AddYears($YearsValid) `
    -TextExtension @("2.5.29.37={text}1.3.6.1.5.5.7.3.2")

try {
    Export-PfxCertificate -Cert $certificate -FilePath $pfxPath -Password $Password | Out-Null
    Export-Certificate -Cert $certificate -FilePath $cerPath | Out-Null
}
finally {
    Remove-Item -Path "Cert:\CurrentUser\My\$($certificate.Thumbprint)" -Force -ErrorAction SilentlyContinue
}

[pscustomobject]@{
    thumbprint = $certificate.Thumbprint
    not_after  = $certificate.NotAfter.ToUniversalTime().ToString("o")
    pfx        = $pfxPath
    cer        = $cerPath
} | ConvertTo-Json

Write-Host ""
Write-Host "Next steps:"
Write-Host "1. Upload the .cer file to the Entra app registration."
Write-Host "2. Store the .pfx on the server with restricted file permissions."
Write-Host "3. Write the PFX passphrase to a protected file and set GRAPH_CERT_PASSPHRASE_FILE."
Write-Host "4. Add the new PFX to GRAPH_CERT_PATHS (comma-separated) before removing the old certificate."
Write-Host "5. Run: hermes outlook cert status"
