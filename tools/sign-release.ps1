# Authenticode for the Windows executable and detached CMS for binary ZIP/JSON files.
param(
    [Parameter(Mandatory)][ValidateSet("Exe", "Sign", "Verify")][string]$Action,
    [Parameter(Mandatory)][string]$Path,
    [string]$Thumbprint = $env:MOS_SIGN_THUMBPRINT,
    [string]$Receipt
)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Security
$codeSigning = "1.3.6.1.5.5.7.3.3"

function Assert-CodeSigner($Certificate) {
    $usage = $Certificate.Extensions | Where-Object { $_.Oid.Value -eq "2.5.29.37" }
    if ($codeSigning -notin $usage.EnhancedKeyUsages.Value) { throw "Expected code-signing EKU" }
    if ($Thumbprint -and $Certificate.Thumbprint -ne $Thumbprint) { throw "Unexpected signing identity" }
}

if ($Action -eq "Verify") {
    $content = [Security.Cryptography.Pkcs.ContentInfo]::new([IO.File]::ReadAllBytes($Path))
    $cms = [Security.Cryptography.Pkcs.SignedCms]::new($content, $true)
    $cms.Decode([IO.File]::ReadAllBytes("$Path.p7s"))
    if ($cms.SignerInfos.Count -ne 1) { throw "Expected one CMS signer" }
    $cms.CheckSignature($false)
    Assert-CodeSigner $cms.SignerInfos[0].Certificate
    exit 0
}

$cert = $null
try {
    if ($env:MOS_SIGN_PFX_BASE64) {
        $bytes = [Convert]::FromBase64String($env:MOS_SIGN_PFX_BASE64)
        $cert = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $bytes, [string]$env:MOS_SIGN_PASSWORD,
            [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::DefaultKeySet)
    } elseif ($Thumbprint -match '^[0-9a-f]{40}$') {
        $cert = Get-Item -LiteralPath "Cert:\CurrentUser\My\$Thumbprint"
    } else {
        throw "Provide a PFX or a code-signing certificate thumbprint"
    }
    if (!$cert.HasPrivateKey) { throw "Signing key missing" }
    Assert-CodeSigner $cert
    if ($Action -eq "Exe") {
        $options = @{}
        if ($env:MOS_SIGN_TIMESTAMP_URL) { $options.TimeStampServer = $env:MOS_SIGN_TIMESTAMP_URL }
        $signature = Set-AuthenticodeSignature -LiteralPath $Path -Certificate $cert -HashAlgorithm SHA256 @options
        $readBack = Get-AuthenticodeSignature -LiteralPath $Path
        if ($signature.Status -ne "Valid" -or $readBack.Status -ne "Valid" -or
            $readBack.SignerCertificate.Thumbprint -ne $cert.Thumbprint) {
            throw "Authenticode validation failed ($($readBack.Status))"
        }
        Set-Content -LiteralPath $Receipt -Value $cert.Thumbprint -Encoding ASCII
    } else {
        $content = [Security.Cryptography.Pkcs.ContentInfo]::new([IO.File]::ReadAllBytes($Path))
        $cms = [Security.Cryptography.Pkcs.SignedCms]::new($content, $true)
        $signer = [Security.Cryptography.Pkcs.CmsSigner]::new($cert)
        $signer.DigestAlgorithm = [Security.Cryptography.Oid]::new("2.16.840.1.101.3.4.2.1")
        $cms.ComputeSignature($signer, $true)
        [IO.File]::WriteAllBytes("$Path.p7s", $cms.Encode())
    }
} finally {
    if ($cert) { $cert.Dispose() }
    if ($bytes) { [Array]::Clear($bytes, 0, $bytes.Length) }
}
