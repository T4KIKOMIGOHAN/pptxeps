# 公開する前の点検。リポジトリの追跡ファイルと、配るもの（exe、dll、zip の中身、PDF）に、個人の情報や秘密鍵が入っていないかを探す。
# 使い方: tools\check_public.ps1 -Words <探す語のファイル> [-Dist out]
#   -Words  探す語を 1 行に 1 つ書いた UTF-8 のファイル（名前、メールアドレス、学籍番号、学校名など）。# で始まる行は説明。
#           このファイル自体が個人の情報なので、リポジトリの外に置く。
#   -Dist   組み立ての出力のフォルダ（ふだんは out）
# 利用者名、PC 名、利用者のフォルダのパス、クラウドの同期フォルダの名前、秘密鍵の印は、書かなくても探す。
# 見つかったら終了コード 1。見つかった語そのものは画面に出さない（番号だけ。画面を人に見せることがあるため）
param([Parameter(Mandatory = $true)][string]$Words, [string]$Dist)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $Dist) { $Dist = Join-Path $root 'out' }
$Words = [IO.Path]::GetFullPath($Words)
if ($Words.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw '探す語のファイルは、リポジトリの外に置いてください。' }
Add-Type -AssemblyName System.IO.Compression
$latin = [Text.Encoding]::GetEncoding(28591)

# ===== 探す語 =====
$list = New-Object Collections.ArrayList
function Add-Word([string]$label, [string]$w, [switch]$general) { if ($w) { [void]$list.Add(@{ Label = $label; Word = $w; General = [bool]$general }) } }
$n = 0
foreach ($line in [IO.File]::ReadAllLines($Words, [Text.Encoding]::UTF8)) {
    $n++; $w = $line.Trim()
    if ($w -eq '' -or $w.StartsWith('#')) { continue }
    if ($w.Length -lt 3) { Write-Host "注意: $n 行目は短いので、関係のないところにも当たるかもしれません" }
    Add-Word "探す語のファイルの $n 行目" $w
}
if ($list.Count -eq 0) { throw '探す語のファイルに、語が 1 つもありません。' }
Add-Word '利用者名' $env:USERNAME
Add-Word 'PC 名' $env:COMPUTERNAME
# 下の語は、このスクリプト自身や README に当たらないように、つないで作る
Add-Word '利用者のフォルダ' ('C:\Us' + 'ers\') -general
Add-Word '利用者のフォルダ（/ の形）' ('C:/Us' + 'ers/') -general
Add-Word 'クラウドの同期フォルダ 1' ('マイ' + 'ドライブ') -general
Add-Word 'クラウドの同期フォルダ 2' ('One' + 'Drive') -general
Add-Word '秘密鍵（PEM）' ('PRIVATE' + ' KEY-----')
Add-Word '秘密鍵（XML）' ('<' + 'InverseQ>')

# 同梱の Ghostscript には、作った会社の PC のフォルダ名が元から入っている。公式のものと sha256 が同じなら、
# 一般の語（General）だけは見逃す。名前などの語は、ほかと同じに探す
$gsFiles = ([IO.File]::ReadAllText((Join-Path $root 'third_party\ghostscript.json')) | ConvertFrom-Json).files
$official = @($gsFiles.PSObject.Properties | ForEach-Object { $_.Value })
$sha = [Security.Cryptography.SHA256]::Create()

# 語ごとに、文字コード別のバイトの並び（1 バイト＝1 文字の文字列にして探す）
$encs = @([Text.Encoding]::UTF8, [Text.Encoding]::Unicode, [Text.Encoding]::BigEndianUnicode, [Text.Encoding]::GetEncoding(932))
$needles = foreach ($x in $list) {
    $ascii = $x.Word -match '^[\x20-\x7e]+$'
    foreach ($s in @($encs | ForEach-Object { $latin.GetString($_.GetBytes($x.Word)) } | Select-Object -Unique)) {
        @{ Label = $x.Label; Text = $s; General = $x.General; Mode = $(if ($ascii) { [StringComparison]::OrdinalIgnoreCase } else { [StringComparison]::Ordinal }) }
    }
}

$script:hits = 0; $script:count = 0
function Test-Bytes([string]$name, [byte[]]$bytes) {
    $script:count++
    $text = $latin.GetString($bytes)
    $seen = @{}
    $isGs = $official -contains [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '').ToLowerInvariant()
    foreach ($k in $needles) {
        if ($isGs -and $k.General) { continue }
        $i = $text.IndexOf($k.Text, $k.Mode)
        if ($i -ge 0 -and -not $seen[$k.Label]) {
            $seen[$k.Label] = $true; $script:hits++
            Write-Host "見つかった: $name（$i バイト目）: $($k.Label)"
        }
    }
    if ($name -match '\.zip$') { Test-Zip $name $bytes }
    if ($name -match '\.pdf$') { Test-Pdf $name $text }
}
function Test-Zip([string]$name, [byte[]]$bytes) {
    $za = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(, $bytes)))
    foreach ($e in $za.Entries) {
        $m = New-Object IO.MemoryStream; $s = $e.Open(); $s.CopyTo($m); $s.Dispose()
        Test-Bytes "$name > $($e.FullName)" $m.ToArray()
    }
    $za.Dispose()
}
# PDF は、圧縮してある部分も戻して探す（作者の名前などは、ここに入ることがある）
function Test-Pdf([string]$name, [string]$text) {
    $part = 0
    foreach ($mt in [regex]::Matches($text, 'stream\r?\n')) {
        if ($mt.Index -ge 3 -and $text.Substring($mt.Index - 3, 3) -eq 'end') { continue }
        $from = $mt.Index + $mt.Length
        $to = $text.IndexOf('endstream', $from); if ($to -le $from + 2) { continue }
        $raw = $latin.GetBytes($text.Substring($from + 2, $to - $from - 2))  # 先頭の 2 バイトは zlib の見出し
        $m = New-Object IO.MemoryStream
        try {
            $d = New-Object IO.Compression.DeflateStream((New-Object IO.MemoryStream(, $raw)), [IO.Compression.CompressionMode]::Decompress)
            $d.CopyTo($m); $d.Dispose()
        } catch { continue }  # 圧縮していない部分。そのままの形で、もう探してある
        $part++
        Test-Bytes "$name > 圧縮部分 $part" $m.ToArray()
    }
}

# ===== 追跡ファイル =====
Push-Location $root
try {
    if (Get-Command git -ErrorAction SilentlyContinue) { $files = git -c core.quotepath=off ls-files } else { $files = wsl git -c core.quotepath=off ls-files }
    if ($LASTEXITCODE -ne 0 -or -not $files) { throw '追跡ファイルの一覧が取れません。' }
}
finally { Pop-Location }
foreach ($f in $files) {
    if ($f -match '\.private\.xml$') { $script:hits++; Write-Host "見つかった: ${f}: 秘密鍵のファイル名" }
    $p = Join-Path $root $f.Replace('/', '\')
    if (Test-Path -LiteralPath $p) { Test-Bytes $f ([IO.File]::ReadAllBytes($p)) }
}
$tracked = $script:count

# ===== 配るもの =====
if (-not (Test-Path -LiteralPath (Join-Path $Dist 'dist'))) { throw "組み立ての出力がありません: $Dist" }
foreach ($f in Get-ChildItem -LiteralPath (Join-Path $Dist 'dist') -File) {
    $b = [IO.File]::ReadAllBytes($f.FullName)
    Test-Bytes "dist\$($f.Name)" $b
    # Setup の中に入っている zip も開いて探す
    if ($f.Extension -eq '.exe') {
        $s = [Reflection.Assembly]::Load($b).GetManifestResourceStream('payload.zip')
        if (-not $s) { throw "$($f.Name) の中に payload.zip がありません。" }
        $m = New-Object IO.MemoryStream; $s.CopyTo($m); $s.Dispose()
        Test-Zip "dist\$($f.Name)" $m.ToArray()
    }
}
Write-Host "調べたもの: 追跡ファイル $tracked 個、配るもの $($script:count - $tracked) 個 / 見つかった数: $($script:hits)"
Write-Host '（過去のコミットと、コミットの作者の名前・メールアドレスは調べていません。公開は、新しいリポジトリで行ってください）'
if ($script:hits) { exit 1 }
exit 0
