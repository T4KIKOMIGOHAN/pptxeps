# 公開するファイル 4 つを out\dist に作る。GitHub には何も送らない（送るのは人がする）。
#   pptXeps-Setup-（版）.exe、pptxeps-（版）.zip、update.txt、SHA256SUMS.txt
# 使い方: tools\release.ps1 -PrivateKey <署名の秘密鍵> -Words <探す語のファイル>
#   -PrivateKey  tools\new_key.ps1 で作った秘密鍵（リポジトリの外）
#   -Words       tools\check_public.ps1 が探す語のファイル（リポジトリの外）
#   -Draft       練習。持ち主の名前・作者・鍵などが仮のままでも、注意だけ出して続ける（できたものは配らない）
#   -Keys        練習で使う公開鍵のフォルダ（-Draft のときだけ）
param([Parameter(Mandatory = $true)][string]$PrivateKey, [Parameter(Mandatory = $true)][string]$Words, [switch]$Draft, [string]$Keys)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$out = Join-Path $root 'out'; $dist = Join-Path $out 'dist'
if ($Keys -and -not $Draft) { throw '-Keys は、-Draft のときだけ使えます。' }
if (-not $Keys) { $Keys = Join-Path $root 'keys' }
$PrivateKey = [IO.Path]::GetFullPath($PrivateKey)
if ($PrivateKey.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw '秘密鍵がリポジトリの中にあります。外へ移してください。' }

# ===== 1) 決まっていない・そろっていないものがないか =====
$problems = @()
if ([IO.File]::ReadAllText("$root\src\Update\UpdateConfig.cs") -notmatch 'const string Owner = "[A-Za-z0-9-]+";') { $problems += 'GitHub の持ち主の名前が決まっていない（src\Update\UpdateConfig.cs の Owner）' }
if ([IO.File]::ReadAllText("$root\author.txt", [Text.Encoding]::UTF8).Trim() -eq 'pptXeps の作者') { $problems += '作者の名前が仮のまま（author.txt）' }
$gs = [IO.File]::ReadAllText("$root\third_party\ghostscript.json") | ConvertFrom-Json
if ([version]$gs.version -lt [version]'10.08.1') { $problems += "同梱の Ghostscript が古い（$($gs.version)。安全上の問題が直っている 10.08.1 以降にする）" }
if (-not $gs.installerSha256) { $problems += 'Ghostscript のインストーラの sha256 が書かれていない（third_party\ghostscript.json）' }
$pub = @(Get-ChildItem $Keys -Filter '*.pub.xml')
if ($pub.Count -lt 2) { $problems += "更新の公開鍵が 2 本ない（ふだん用と予備。$($pub.Count) 本）" }
Push-Location $root
try {
    $dirty = if (Get-Command git -ErrorAction SilentlyContinue) { git status --porcelain } else { wsl git status --porcelain }
    $gitCode = $LASTEXITCODE
}
finally { Pop-Location }
# git が失敗したときも出力は空なので、終了コードを見ないと「変更なし」に見えてしまう
if ($gitCode -ne 0) { $problems += "git が失敗したので、コミットしていない変更がないかを確かめられない（終了コード $gitCode）" }
elseif ($dirty) { $problems += 'コミットしていない変更がある' }
foreach ($p in $problems) { Write-Host "注意: $p" }
if ($problems.Count -gt 0 -and -not $Draft) { throw '上の点を直してから、もう一度動かしてください。練習なら -Draft を付けます。' }

# ===== 2) 組み立てと試験 =====
& "$root\build.ps1" -Tests -Keys $Keys
$old = $env:PPTXEPS_TEST, $env:PPTXEPS_TEST_ROOT, $env:PPTXEPS_TEST_REG
$work = Join-Path ([IO.Path]::GetTempPath()) ('pptxeps-release-' + [Guid]::NewGuid().ToString('N'))
try {
    # 試験は、ふだん使っている設定や記録に触らない場所で動かす
    $env:PPTXEPS_TEST = '1'; $env:PPTXEPS_TEST_ROOT = $work; $env:PPTXEPS_TEST_REG = 'Software\pptxeps-test\release'
    $r = & "$out\CoreTests.exe"; $code = $LASTEXITCODE
    Write-Host ($r | Select-Object -Last 1)
    if ($code -ne 0) { throw 'CoreTests が通りません。' }
}
finally {
    $env:PPTXEPS_TEST = $old[0]; $env:PPTXEPS_TEST_ROOT = $old[1]; $env:PPTXEPS_TEST_REG = $old[2]
    if (Test-Path $work) { Remove-Item $work -Recurse -Force }
    $hkcu = [Microsoft.Win32.Registry]::CurrentUser
    $hkcu.DeleteSubKeyTree('Software\pptxeps-test\release', $false)
    $k = $hkcu.OpenSubKey('Software\pptxeps-test')
    if ($k) { $empty = $k.SubKeyCount -eq 0; $k.Close(); if ($empty) { $hkcu.DeleteSubKey('Software\pptxeps-test', $false) } }
}
# 配るものに、このソフト自身のソースの場所が書いてあるか（AGPL-3.0 で必要）
if (-not $Draft -and [IO.File]::ReadAllText("$out\THIRD-PARTY.txt", [Text.Encoding]::UTF8) -notmatch 'https://github\.com/[A-Za-z0-9-]+/pptxeps/tree/v\d+\.\d+\.\d+') { throw 'THIRD-PARTY.txt に、ソースの場所が入っていません。' }
$zip = @(Get-ChildItem $dist -Filter 'pptxeps-*.zip'); $setup = @(Get-ChildItem $dist -Filter 'pptXeps-Setup-*.exe')
if ($zip.Count -ne 1 -or $setup.Count -ne 1) { throw 'zip か Setup が 1 つずつできていません。' }

# ===== 3) 署名して、配る exe に入っている公開鍵と、配る exe の中の処理そのもので確かめる =====
$update = Join-Path $dist 'update.txt'
& "$PSScriptRoot\sign_update.ps1" -Zip $zip[0].FullName -PrivateKey $PrivateKey -Out $update
$asm = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$out\pptXepsUpdate.exe"))
$static = [Reflection.BindingFlags]'Static,Public,NonPublic'
$trusted = $asm.GetType('PptxEps.Update.UpdateConfig').GetMethod('Keys', $static).Invoke($null, @())
if ($trusted.Count -ne $pub.Count) { throw "exe に入っている公開鍵の数が違います: $($trusted.Count)" }
$read = $asm.GetType('PptxEps.Update.UpdateInfo').GetMethod('Read', $static)
$info = $read.Invoke($null, @([IO.File]::ReadAllBytes($update), $trusted))   # 署名が合わなければ、ここで止まる
$sha = (Get-FileHash -LiteralPath $zip[0].FullName -Algorithm SHA256).Hash.ToLowerInvariant()
if ($info.Sha256 -ne $sha -or $info.Size -ne $zip[0].Length -or $zip[0].Name -ne "pptxeps-$($info.Version).zip") { throw 'update.txt の中身が zip と合いません。' }
Write-Host "署名を確かめた: 版 $($info.Version)"

# ===== 4) sha256 の一覧と、個人の情報の点検 =====
$sum = ''
foreach ($f in $setup[0], $zip[0], (Get-Item $update)) { $sum += (Get-FileHash -LiteralPath $f.FullName -Algorithm SHA256).Hash.ToLowerInvariant() + '  ' + $f.Name + "`n" }
[IO.File]::WriteAllText((Join-Path $dist 'SHA256SUMS.txt'), $sum, (New-Object Text.UTF8Encoding($false)))
& "$PSScriptRoot\check_public.ps1" -Words $Words -Dist $out
if ($LASTEXITCODE -ne 0) { throw '個人の情報らしいものが見つかりました。直してから、もう一度動かしてください。' }

Write-Host ''
Get-ChildItem $dist | ForEach-Object { Write-Host ('{0}  {1:N0} バイト' -f $_.Name, $_.Length) }
if ($Draft) { Write-Host '練習（-Draft）で作ったものです。配らないでください。' }
else { Write-Host "GitHub で v$($info.Version) のリリースを作り、$dist の 4 つを添えてください。下書き（Draft）や Pre-release のままだと、自動更新には届きません。" }
