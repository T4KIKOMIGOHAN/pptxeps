# 更新の署名に使う鍵の組を 1 つ作る。
# 使い方: tools\new_key.ps1 -Name main -PrivateDir <リポジトリの外のフォルダ>
#   秘密鍵: <PrivateDir>\<Name>.private.xml   人に渡さない。GitHub にも、この PC 以外の共有の場所にも置かない
#   公開鍵: keys\<Name>.pub.xml               リポジトリに入れる（組み立てのとき、更新の exe に入る）
param([Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][string]$PrivateDir, [string]$PublicDir)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if ($Name -notmatch '^[A-Za-z0-9-]+$') { throw '名前は半角の英数字と - だけにしてください' }
$PrivateDir = [IO.Path]::GetFullPath($PrivateDir)
if (($PrivateDir + '\').StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw '秘密鍵をリポジトリの中に置くことはできません。外のフォルダを指定してください。' }
if (-not $PublicDir) { $PublicDir = Join-Path $root 'keys' }
New-Item -ItemType Directory -Force $PrivateDir, $PublicDir | Out-Null
$priv = Join-Path $PrivateDir "$Name.private.xml"; $pub = Join-Path $PublicDir "$Name.pub.xml"
foreach ($p in $priv, $pub) { if (Test-Path -LiteralPath $p) { throw "もうあります（上書きしません）: $p" } }
$rsa = New-Object Security.Cryptography.RSACryptoServiceProvider(3072)
$rsa.PersistKeyInCsp = $false
$utf8 = New-Object Text.UTF8Encoding($false)
[IO.File]::WriteAllText($priv, $rsa.ToXmlString($true), $utf8)
[IO.File]::WriteAllText($pub, $rsa.ToXmlString($false) + "`n", $utf8)
$rsa.Dispose()
Write-Host "秘密鍵: $priv"
Write-Host "公開鍵: $pub"
