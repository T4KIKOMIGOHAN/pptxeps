# pptXeps を組み立てる（Visual Studio は要らない。Windows に入っている C# の翻訳機を使う）
# 使い方: powershell -ExecutionPolicy Bypass -File build.ps1 [-Tests]
#   -Tests          試験のプログラム（CoreTests.exe など）も作る
#   -Out            出力先（ふだんは out）
# 次の 3 つは、更新の試験で使う（配るものには使わない）
#   -Version        版を version.txt と変える
#   -Keys           更新の公開鍵のフォルダを keys と変える
#   -TestUpdate     更新と Microsoft の部品を、環境変数の場所（この PC の中だけ）から取る作りにする。Microsoft の部品は、実行せずに記録だけをする
param([switch]$Tests, [string]$Out, [string]$Version, [string]$Keys, [switch]$TestUpdate)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$fw = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$csc = Join-Path $fw 'csc.exe'
if (-not (Test-Path $csc)) { throw "C# の翻訳機が見つかりません: $csc" }
$wpf = Join-Path $fw 'WPF'
$gac = Join-Path $env:WINDIR 'assembly\GAC_MSIL'
$officeDll = Get-ChildItem (Join-Path $gac 'office') -Recurse -Filter 'office.dll' | Sort-Object FullName -Descending | Select-Object -First 1
$pptDll = Get-ChildItem (Join-Path $gac 'Microsoft.Office.Interop.PowerPoint') -Recurse -Filter '*.dll' | Sort-Object FullName -Descending | Select-Object -First 1
if (-not $officeDll -or -not $pptDll) { throw 'Office の部品（office.dll / Microsoft.Office.Interop.PowerPoint.dll）が見つかりません。' }
$utf8 = New-Object Text.UTF8Encoding($false)

# 前の組み立ての残りを混ぜないよう、毎回空から作る。印のファイルがあるフォルダだけを空にする（ほかのフォルダを消さないため）
if (-not $Out) { $Out = Join-Path $root 'out' }
$Out = [IO.Path]::GetFullPath($Out)
$mark = Join-Path $Out '.pptxeps-out'
if ((Test-Path $Out) -and @(Get-ChildItem $Out -Force).Count -gt 0) {
    if (-not (Test-Path $mark)) { throw "$Out は、このスクリプトが作ったフォルダではないので使いません。中身を確かめて、消すか名前を変えてください。" }
    Remove-Item $Out -Recurse -Force
}
$obj = Join-Path $Out 'obj'        # 途中のもの（最後に消す）
$launcher = Join-Path $Out 'launcher'
$dist = Join-Path $Out 'dist'      # 配るもの
New-Item -ItemType Directory -Force $obj, $launcher, $dist | Out-Null
[IO.File]::WriteAllText($mark, '')

# 版は version.txt、作者は author.txt の 1 か所で決める
if (-not $Version) { $Version = [IO.File]::ReadAllText((Join-Path $root 'version.txt')).Trim() }
if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw "版の形がおかしい: $Version" }
$author = [IO.File]::ReadAllText((Join-Path $root 'author.txt'), $utf8).Trim()
if (-not $author -or $author -match '["\\\r\n]') { throw 'author.txt の中身がおかしい' }

# このソフト自身のソースの場所（版ごとのタグ）。GitHub の持ち主の名前は、更新の取り先と同じ 1 か所（UpdateConfig.cs の Owner）から取る
if ([IO.File]::ReadAllText((Join-Path $root 'src\Update\UpdateConfig.cs'), $utf8) -notmatch 'const string Owner = "([A-Za-z0-9-]*)";') { throw 'UpdateConfig.cs の Owner の形がおかしい' }
$sourceUrl = if ($Matches[1]) { "https://github.com/$($Matches[1])/pptxeps/tree/v$Version" } else { '' }
if (-not $sourceUrl) { Write-Host '注意: GitHub の持ち主の名前が決まっていないので、ソースの場所は入りません（配らないでください。tools\release.ps1 も止まります）' }

# 同梱の Ghostscript。third_party\ghostscript.json に書いてある sha256 と 1 つでも違えば組み立てない
$gs = [IO.File]::ReadAllText((Join-Path $root 'third_party\ghostscript.json')) | ConvertFrom-Json
if ($gs.version -notmatch '^\d+\.\d+\.\d+$') { throw "Ghostscript の版の形がおかしい: $($gs.version)" }
$gsBin = Join-Path $Out 'gs\bin'
New-Item -ItemType Directory -Force $gsBin | Out-Null
foreach ($f in @('gswin64c.exe', 'gsdll64.dll', 'COPYING')) {
    $p = Join-Path $root "third_party\cache\$f"
    if (-not (Test-Path $p)) { throw "$p がありません。先に tools\import_gs.ps1 で Ghostscript $($gs.version) を写してください。" }
    $to = if ($f -eq 'COPYING') { Join-Path $Out 'gs\COPYING' } else { Join-Path $gsBin $f }
    Copy-Item $p $to
    # 写したあとのものを確かめる（これを配るので）
    $sha = (Get-FileHash -LiteralPath $to -Algorithm SHA256).Hash.ToLowerInvariant()
    if (-not $gs.files.$f -or $sha -ne $gs.files.$f) { throw "Ghostscript の sha256 が third_party\ghostscript.json と違います: $p" }
}

function Invoke-Csc([string[]]$cscArgs, [string]$what) {
    $rsp = Join-Path $obj ($what + '.rsp')
    # 応答ファイルに書いて渡す（パスに空白や日本語があっても安全）
    [IO.File]::WriteAllLines($rsp, $cscArgs, $utf8)
    $o = & $csc /nologo /noconfig "@$rsp" 2>&1
    $code = $LASTEXITCODE
    $o | ForEach-Object { "$_" } | Where-Object { $_ -match 'error|warning' } | ForEach-Object { Write-Host "  $_" }
    if ($code -ne 0) { throw "$what の翻訳に失敗しました。" }
    Write-Host "ok: $what"
}

function Get-Sources([string]$dir) {
    Get-ChildItem (Join-Path $root $dir) -Filter *.cs -Recurse | ForEach-Object { '"' + $_.FullName + '"' }
}

# 版・作者・題を書いた小さなソース。$net472 は、通信や長いパスの扱いを .NET 4.7.2 のものにする印
# （アドインとビューアには付けない。画面の描き方まで変わってしまうため）
function Get-Info([string]$name, [string]$title, [switch]$net472) {
    $t = "[assembly: System.Reflection.AssemblyTitle(`"$title`")]`n" +
        "[assembly: System.Reflection.AssemblyFileVersion(`"$Version.0`")]`n" +
        "[assembly: System.Reflection.AssemblyCopyright(`"Copyright (C) 2026 $author / AGPL-3.0`")]`n"
    if ($net472) { $t += "[assembly: System.Runtime.Versioning.TargetFramework(`".NETFramework,Version=v4.7.2`")]`n" }
    $t += "namespace PptxEps.Core { static class BuildInfo { public const string GhostscriptVersion = `"$($gs.version)`", Author = `"$author`", SourceUrl = `"$sourceUrl`"; } }`n"
    $p = Join-Path $obj "$name.Info.cs"
    [IO.File]::WriteAllText($p, $t, $utf8)
    '"' + $p + '"'
    '"' + (Join-Path $root 'src\AssemblyInfo.cs') + '"'
}

# /debug- にするのは、pdb の場所（組み立てた人の名前の入ったパス）が exe と dll に書き込まれるのを防ぐため
$common = @('/codepage:65001', '/optimize+', '/debug-', '/warn:4', '/nowarn:1591', '/platform:anycpu',
    '/r:System.dll', '/r:System.Core.dll', '/r:System.IO.Compression.dll', '/r:System.Xml.dll', '/r:System.Drawing.dll', '/r:System.Windows.Forms.dll', '/r:Microsoft.CSharp.dll')
$wpfRefs = @(('/r:"' + (Join-Path $wpf 'PresentationCore.dll') + '"'), ('/r:"' + (Join-Path $wpf 'WindowsBase.dll') + '"'), '/r:System.Xaml.dll')

# アイコン（ビューアの exe とファイルの関連付けに使う）
$ico = Join-Path $Out 'pptxeps.ico'
& (Join-Path $root 'tools\make_icon.ps1') -Out $ico
$icon = '/win32icon:"' + $ico + '"'
$manifest = '/win32manifest:"' + (Join-Path $root 'src\app.manifest') + '"'

# 1) PowerPoint のアドイン
$a = $common + @('/target:library', ('/out:"' + (Join-Path $Out 'pptxeps.AddIn.dll') + '"'),
    ('/link:"' + $officeDll.FullName + '"'), ('/link:"' + $pptDll.FullName + '"')) +
    (Get-Sources 'src\Core') + (Get-Sources 'src\AddIn') + (Get-Info 'AddIn' 'pptXeps（PowerPoint のアドイン）')
Invoke-Csc $a 'AddIn'

# 2) ビューア
$v = $common + $wpfRefs + @('/target:winexe', ('/out:"' + (Join-Path $Out 'pptXepsViewer.exe') + '"'), $icon,
    ('/r:"' + (Join-Path $wpf 'PresentationFramework.dll') + '"')) +
    (Get-Sources 'src\Core') + (Get-Sources 'src\Viewer') + (Get-Info 'Viewer' 'pptXeps ビューア')
Invoke-Csc $v 'Viewer'
Copy-Item (Join-Path $root 'src\Viewer\pptXepsViewer.exe.config') (Join-Path $Out 'pptXepsViewer.exe.config')

# 3) 更新・自己試験、起動役、アンインストーラ（入れる処理は src\Setup を共有する）
$setupBase = $common + @('/target:winexe', $icon, $manifest)
$shared = (Get-Sources 'src\Core') + (Get-Sources 'src\Setup')
# 更新で信じる公開鍵（keys フォルダの *.pub.xml）を、更新の exe に入れる
if (-not $Keys) { $Keys = Join-Path $root 'keys' }
$pub = @(Get-ChildItem $Keys -Filter '*.pub.xml')
foreach ($k in $pub) { if ([IO.File]::ReadAllText($k.FullName) -notmatch '^\s*<RSAKeyValue><Modulus>[^<]+</Modulus><Exponent>[^<]+</Exponent></RSAKeyValue>\s*$') { throw "公開鍵の形ではありません（秘密鍵を入れていませんか）: $($k.FullName)" } }
if ($pub.Count -eq 0) { Write-Host '注意: 更新の公開鍵がないので、自動更新は動きません（keys\README.txt）' }
$u = $setupBase + @('/out:"' + (Join-Path $Out 'pptXepsUpdate.exe') + '"') + @($pub | ForEach-Object { '/resource:"' + $_.FullName + '",' + $_.Name }) + $(if ($TestUpdate) { '/define:TEST_UPDATE' }) + $shared + (Get-Sources 'src\Update') + (Get-Info 'Update' 'pptXeps の更新' -net472)
Invoke-Csc $u 'Update'
$l = $setupBase + @('/out:"' + (Join-Path $launcher 'pptXepsViewer.exe') + '"') + $shared + (Get-Sources 'src\Launcher') + (Get-Info 'Launcher' 'pptXeps ビューア' -net472)
Invoke-Csc $l 'Launcher'
$n = $setupBase + @('/out:"' + (Join-Path $launcher 'pptXepsUninstall.exe') + '"') + $shared + (Get-Sources 'src\UninstallApp') + (Get-Info 'Uninstall' 'pptXeps のアンインストーラ' -net472)
Invoke-Csc $n 'Uninstall'

# 4) ライセンスの文
Copy-Item (Join-Path $root 'LICENSE') (Join-Path $Out 'LICENSE.txt')
$third = [IO.File]::ReadAllText((Join-Path $root 'THIRD-PARTY.txt'), $utf8)
$sourceText = if ($sourceUrl) { $sourceUrl } else { '（まだ公開していません。これは練習の組み立てなので、配らないでください）' }
foreach ($k in @(@('{AUTHOR}', $author), @('{SOURCE_URL}', $sourceText), @('{VERSION}', $Version), @('{GS_VERSION}', $gs.version), @('{GS_URL}', $gs.url), @('{GS_SOURCE}', $gs.source))) { $third = $third.Replace($k[0], $k[1]) }
[IO.File]::WriteAllText((Join-Path $Out 'THIRD-PARTY.txt'), $third.Replace("`r`n", "`n").Replace("`n", "`r`n"), (New-Object Text.UTF8Encoding($true)))

# 5) 配る zip（自動更新が取りに行くもの。Setup の中身も同じ）。入れるのは、ここに書いたものだけ
$files = @('pptxeps.AddIn.dll', 'pptXepsViewer.exe', 'pptXepsViewer.exe.config', 'pptXepsUpdate.exe', 'pptxeps.ico',
    'launcher/pptXepsViewer.exe', 'launcher/pptXepsUninstall.exe',
    'gs/bin/gswin64c.exe', 'gs/bin/gsdll64.dll', 'gs/COPYING', 'LICENSE.txt', 'THIRD-PARTY.txt')
$list = "# pptxeps $Version`n"
foreach ($f in $files) { $list += (Get-FileHash -LiteralPath (Join-Path $Out $f) -Algorithm SHA256).Hash.ToLowerInvariant() + '  ' + $f + "`n" }
[IO.File]::WriteAllText((Join-Path $Out 'files.sha256'), $list, $utf8)
Add-Type -AssemblyName System.IO.Compression
$zip = Join-Path $dist "pptxeps-$Version.zip"
$fs = [IO.File]::Create($zip)
$za = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
foreach ($f in @('files.sha256') + $files) {
    $e = $za.CreateEntry($f, [IO.Compression.CompressionLevel]::Optimal)
    $e.LastWriteTime = New-Object DateTimeOffset(2026, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
    $es = $e.Open()
    $b = [IO.File]::ReadAllBytes((Join-Path $Out $f))
    $es.Write($b, 0, $b.Length)
    $es.Dispose()
}
$za.Dispose(); $fs.Dispose()

# 6) インストーラ（zip を中に入れた 1 つの exe）
$setup = Join-Path $dist "pptXeps-Setup-$Version.exe"
$s = $setupBase + @(('/out:"' + $setup + '"'), ('/resource:"' + $zip + '",payload.zip')) + $(if ($TestUpdate) { '/define:TEST_UPDATE' }) + $shared + (Get-Sources 'src\SetupApp') + (Get-Info 'Setup' 'pptXeps のインストーラ' -net472)
Invoke-Csc $s 'Setup'

# 7) 試験
if ($Tests) {
    $t = $common + $wpfRefs + @('/target:exe', ('/out:"' + (Join-Path $Out 'CoreTests.exe') + '"')) +
        (Get-Sources 'src\Core') + (Get-Sources 'src\Setup') + (Get-Sources 'tests\CoreTests') +
        (Get-ChildItem (Join-Path $root 'tests\CoreTests\pdf') -Filter *.pdf | ForEach-Object { '/resource:"' + $_.FullName + '",' + $_.Name }) +
        @(('"' + (Join-Path $root 'src\Viewer\ViewMath.cs') + '"'), ('"' + (Join-Path $root 'src\Viewer\EpsDocument.cs') + '"'),
            ('"' + (Join-Path $root 'src\Update\UpdateInfo.cs') + '"'), ('"' + (Join-Path $root 'src\Update\UpdateConfig.cs') + '"'),
            ('"' + (Join-Path $root 'src\SetupApp\Authenticode.cs') + '"'), ('"' + (Join-Path $root 'src\SetupApp\VcRedist.cs') + '"')) + (Get-Info 'CoreTests' 'CoreTests')
    Invoke-Csc $t 'CoreTests'
    # Office と同じく vtable 経由で OnConnection を呼ぶ試験（入れたあとに動かす）。64 ビット版と 32 ビット版の Office の分
    # （アドインの DLL と同じフォルダに置くと、登録を通さずに隣の DLL を読んでしまうので、別のフォルダに作る）
    $ccw = New-Item -ItemType Directory -Force (Join-Path $Out 'ccw')
    foreach ($bits in @('x64', 'x86')) {
        $c = ($common | Where-Object { $_ -notlike '/platform:*' }) + @("/platform:$bits", '/target:exe', ('/out:"' + (Join-Path $ccw.FullName "CcwTest-$bits.exe") + '"')) +
            (Get-Sources 'src\Core') + (Get-Sources 'tests\CcwTest') + (Get-Info 'CcwTest' 'CcwTest')
        Invoke-Csc $c "CcwTest-$bits"
    }
}
Remove-Item $obj -Recurse -Force
Get-ChildItem $dist | ForEach-Object { Write-Host ('{0}  {1:N0} バイト' -f $_.Name, $_.Length) }
Write-Host "できたもの: $Out"
