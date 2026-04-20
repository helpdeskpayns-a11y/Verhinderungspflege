param(
    [string]$Subject = "CN=Christian Payns",
    [string]$FriendlyName = "Verhinderungspflege Desktop Local Code Signing",
    [string]$ExportPath = ".\\signing\\ChristianPayns-CodeSigning.cer"
)

$ErrorActionPreference = "Stop"

function Get-CodeSigningCertificate {
    param(
        [string]$Subject,
        [string]$FriendlyName
    )

    $certs = Get-ChildItem Cert:\CurrentUser\My |
        Where-Object {
            $_.HasPrivateKey -and
            $_.EnhancedKeyUsageList.ObjectId -contains "1.3.6.1.5.5.7.3.3" -and
            ($_.Subject -eq $Subject -or $_.FriendlyName -eq $FriendlyName)
        } |
        Sort-Object NotAfter -Descending

    return $certs | Select-Object -First 1
}

$cert = Get-CodeSigningCertificate -Subject $Subject -FriendlyName $FriendlyName

if (-not $cert) {
    $cert = New-SelfSignedCertificate `
        -Type CodeSigningCert `
        -Subject $Subject `
        -FriendlyName $FriendlyName `
        -CertStoreLocation "Cert:\CurrentUser\My" `
        -KeyAlgorithm RSA `
        -KeyLength 3072 `
        -HashAlgorithm SHA256 `
        -KeyExportPolicy Exportable `
        -NotAfter (Get-Date).AddYears(3)
}

$exportFile = [System.IO.Path]::GetFullPath($ExportPath)
$exportDir = Split-Path -Parent $exportFile
if (-not (Test-Path $exportDir)) {
    New-Item -ItemType Directory -Path $exportDir | Out-Null
}

Export-Certificate -Cert $cert -FilePath $exportFile -Force | Out-Null

$rootExists = Get-ChildItem Cert:\CurrentUser\Root | Where-Object Thumbprint -eq $cert.Thumbprint
if (-not $rootExists) {
    Import-Certificate -FilePath $exportFile -CertStoreLocation "Cert:\CurrentUser\Root" | Out-Null
}

$publisherExists = Get-ChildItem Cert:\CurrentUser\TrustedPublisher | Where-Object Thumbprint -eq $cert.Thumbprint
if (-not $publisherExists) {
    Import-Certificate -FilePath $exportFile -CertStoreLocation "Cert:\CurrentUser\TrustedPublisher" | Out-Null
}

Write-Output ("CERTIFICATE_THUMBPRINT=" + $cert.Thumbprint)
Write-Output ("CERTIFICATE_SUBJECT=" + $cert.Subject)
Write-Output ("CERTIFICATE_EXPORTED_TO=" + $exportFile)
