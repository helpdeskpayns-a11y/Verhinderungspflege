param(
    [string]$Subject = "CN=Christian Payns",
    [string]$FriendlyName = "Verhinderungspflege Desktop Local Code Signing",
    [string[]]$Targets = @(
        ".\\dist\\VerhinderungspflegeDesktop.exe",
        ".\\installer_output\\VerhinderungspflegeDesktopSetup.exe"
    )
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
    throw "Kein passendes Code-Signing-Zertifikat gefunden. Bitte zuerst setup_local_signing.ps1 ausführen."
}

foreach ($target in $Targets) {
    $resolved = [System.IO.Path]::GetFullPath($target)
    if (-not (Test-Path $resolved)) {
        continue
    }

    $result = Set-AuthenticodeSignature -FilePath $resolved -Certificate $cert -HashAlgorithm SHA256
    if ($result.Status -notin @("Valid", "UnknownError")) {
        throw "Signieren fehlgeschlagen für $resolved : $($result.StatusMessage)"
    }

    $verification = Get-AuthenticodeSignature -FilePath $resolved
    Write-Output ("SIGNED_FILE=" + $resolved)
    Write-Output ("SIGNER_CERTIFICATE=" + $verification.SignerCertificate.Subject)
    Write-Output ("SIGNATURE_STATUS=" + $verification.Status)
}
