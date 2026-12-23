# 更新の情報（update.txt）を作って署名する。形は src\Update\UpdateInfo.cs を参照。
# 使い方: tools\sign_update.ps1 -Zip out\dist\pptxeps-1.0.1.zip -PrivateKey <秘密鍵の xml> -Out out\dist\update.txt
param([Parameter(Mandatory = $true)][string]$Zip, [Parameter(Mandatory = $true)][string]$PrivateKey, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$name = [IO.Path]::GetFileName($Zip)
if ($name -notmatch '^pptxeps-(\d+\.\d+\.\d+)\.zip$') { throw "zip の名前がおかしい: $name" }
$version = $Matches[1]
$rsa = New-Object Security.Cryptography.RSACryptoServiceProvider
$rsa.PersistKeyInCsp = $false
try {
    $rsa.FromXmlString([IO.File]::ReadAllText($PrivateKey))
    if ($rsa.PublicOnly) { throw '秘密鍵ではありません' }
    if ($rsa.KeySize -lt 3072) { throw '鍵が短すぎます' }
    $h = [Security.Cryptography.SHA256]::Create()
    $keyId = [BitConverter]::ToString($h.ComputeHash($rsa.ExportParameters($false).Modulus)).Replace('-', '').ToLowerInvariant().Substring(0, 16)
    $body = "product=pptxeps`nversion=$version`nzip=$name`nsize=$((Get-Item -LiteralPath $Zip).Length)`n" +
        "sha256=$((Get-FileHash -LiteralPath $Zip -Algorithm SHA256).Hash.ToLowerInvariant())`nkeyId=$keyId`n"
    $b = [Text.Encoding]::ASCII.GetBytes($body)
    $sig = [Convert]::ToBase64String($rsa.SignData($b, [Security.Cryptography.CryptoConfig]::MapNameToOID('SHA256')))
    [IO.File]::WriteAllBytes($Out, [Text.Encoding]::ASCII.GetBytes($sig + "`n") + $b)
}
finally { $rsa.Dispose() }
Write-Host "署名した: $Out（$version、鍵 $keyId）"
