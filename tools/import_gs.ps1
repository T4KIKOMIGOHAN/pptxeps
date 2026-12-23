# 同梱する Ghostscript を、インストール済みのフォルダから third_party\cache へ写す（このフォルダは git に入れない）。
#
# ふだん（third_party\ghostscript.json に書いてある版を写す。sha256 が違えば止まる）:
#   tools\import_gs.ps1 -From "C:\Program Files\gs\gs10.08.0"
# 版を替えるとき（写す元の sha256 で third_party\ghostscript.json を書き直してから写す）:
#   tools\import_gs.ps1 -From "C:\Program Files\gs\gs10.08.1" -NewVersion 10.08.1 -Installer <落としたインストーラ>
#   インストーラの sha256 は、公式の配布元に書いてある値と同じかを、先に自分の目で確かめること。
param([Parameter(Mandatory = $true)][string]$From, [string]$NewVersion, [string]$Installer)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$jsonPath = Join-Path $root 'third_party\ghostscript.json'
# 同梱するのはこの 3 つだけ（初期化のファイル、CMap、フォント、ICC は gsdll64.dll の中に入っている）
$src = [ordered]@{ 'gswin64c.exe' = 'bin\gswin64c.exe'; 'gsdll64.dll' = 'bin\gsdll64.dll'; 'COPYING' = 'doc\COPYING' }

function Get-Sha([string]$p) { (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash.ToLowerInvariant() }

foreach ($f in $src.Keys) { if (-not (Test-Path (Join-Path $From $src[$f]))) { throw "見つかりません: $(Join-Path $From $src[$f])" } }

if ($NewVersion) {
    if ($NewVersion -notmatch '^\d+\.\d+\.\d+$') { throw "版の形がおかしい: $NewVersion" }
    $tag = 'gs' + $NewVersion.Replace('.', '')
    $instName = $tag + 'w64.exe'
    $instSha = 'null'
    if ($Installer) { $instSha = '"' + (Get-Sha $Installer) + '"' }
    $lines = @('{',
        "  `"version`": `"$NewVersion`",",
        "  `"url`": `"https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/$tag/$instName`",",
        "  `"installerSha256`": $instSha,",
        "  `"source`": `"https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/$tag/ghostscript-$NewVersion.tar.gz`",",
        '  "files": {')
    $n = 0
    foreach ($f in $src.Keys) {
        $n++
        $comma = if ($n -lt $src.Count) { ',' } else { '' }
        $lines += "    `"$f`": `"$(Get-Sha (Join-Path $From $src[$f]))`"$comma"
    }
    $lines += @('  }', '}')
    [IO.File]::WriteAllText($jsonPath, ($lines -join "`n") + "`n", (New-Object Text.UTF8Encoding($false)))
    Write-Host "書き直した: $jsonPath（中身を確かめてからコミットする）"
}

$json = [IO.File]::ReadAllText($jsonPath) | ConvertFrom-Json
$real = (Get-Item (Join-Path $From $src['gsdll64.dll'])).VersionInfo.ProductVersion
if ("$real".Trim() -ne $json.version) { throw "版が違います。json は $($json.version)、写す元は $real" }
$cache = Join-Path $root 'third_party\cache'
New-Item -ItemType Directory -Force $cache | Out-Null
foreach ($f in $src.Keys) {
    $p = Join-Path $From $src[$f]
    $sha = Get-Sha $p
    if ($sha -ne $json.files.$f) { throw "sha256 が third_party\ghostscript.json と違います: $p`n  json: $($json.files.$f)`n  実物: $sha" }
    Copy-Item -LiteralPath $p (Join-Path $cache $f) -Force
}
Write-Host "Ghostscript $($json.version) を写した: $cache"
