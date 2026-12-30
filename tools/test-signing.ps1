# Exercise both formats without installing a root or importing a persistent key.
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Security
$scriptPath = Join-Path $PSScriptRoot "sign-release.ps1"
$work = Join-Path $env:MOS_BUILD_ROOT "signature-test"
New-Item -ItemType Directory -Path $work -ErrorAction Stop | Out-Null
$rsa = [Security.Cryptography.RSACng]::new(2048)
try {
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
        "CN=MosTrainer Disposable Test", $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $usage = [Security.Cryptography.OidCollection]::new()
    [void]$usage.Add([Security.Cryptography.Oid]::new("1.3.6.1.5.5.7.3.3"))
    $request.CertificateExtensions.Add(
        [Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($usage, $false))
    $cert = $request.CreateSelfSigned([DateTimeOffset]::Now.AddMinutes(-5), [DateTimeOffset]::Now.AddMinutes(10))
    $env:MOS_SIGN_PASSWORD = [guid]::NewGuid().ToString()
    $env:MOS_SIGN_PFX_BASE64 = [Convert]::ToBase64String($cert.Export(
        [Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $env:MOS_SIGN_PASSWORD))
    $file = Join-Path $work "sample.zip"
    [IO.File]::WriteAllBytes($file, [byte[]](80,75,5,6) + [byte[]]::new(18))
    & $scriptPath Sign $file $cert.Thumbprint
    $content = [Security.Cryptography.Pkcs.ContentInfo]::new([IO.File]::ReadAllBytes($file))
    $cms = [Security.Cryptography.Pkcs.SignedCms]::new($content, $true)
    $cms.Decode([IO.File]::ReadAllBytes("$file.p7s"))
    $cms.CheckSignature($true)
    if ($cms.SignerInfos[0].Certificate.Thumbprint -ne $cert.Thumbprint) { throw "Wrong test signer" }
    $trusted = $true
    try { & $scriptPath Verify $file $cert.Thumbprint }
    catch [System.Security.Cryptography.CryptographicException] { $trusted = $false }
    if ($trusted) { throw "Unexpected trust in disposable key" }

    $exe = Join-Path $work "sample.exe"
    Copy-Item -LiteralPath "$env:MOS_BUILD_ROOT/bin/MosTrainer.Legacy/release/MosTrainer.exe" -Destination $exe
    try { & $scriptPath Exe $exe $cert.Thumbprint -Receipt "$work/signer.txt" }
    catch { if ($_.Exception.Message -notlike "Authenticode validation failed*") { throw } }
    $signature = Get-AuthenticodeSignature -LiteralPath $exe
    if ($signature.SignerCertificate.Thumbprint -ne $cert.Thumbprint -or (Test-Path "$work/signer.txt")) {
        throw "Expected an Authenticode signature with an untrusted signer"
    }
    Write-Host "PASS: Authenticode and detached CMS created. Untrusted signer rejected."
} finally {
    if ($cert) { $cert.Dispose() }
    $rsa.Dispose()
}
