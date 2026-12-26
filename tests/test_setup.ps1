# インストーラの試験：入れる、入れ直す、外す、SlideEps からの移行、途中の失敗と強制終了。
# 使い方: build.ps1 -Tests のあとで  tests\test_setup.ps1 [-Work 作業用のフォルダ] [-NewSetup もっと新しい版の Setup] [-Out 組み立ての出力先]
param([string]$Work, [string]$NewSetup, [string]$Out)
. (Join-Path $PSScriptRoot 'setup_lib.ps1')
if (-not $Work) { $Work = Join-Path $PSScriptRoot 'work\setup' }
$ver = [IO.File]::ReadAllText("$repo\version.txt").Trim()
$setup = "$Out\dist\pptXeps-Setup-$ver.exe"
$oldClsid = '{6C1B2E4A-7F3D-4B8E-9A51-2D7E0C93F4A1}'

# ほかのソフトの登録（変えてはいけないもの）
function Add-Others {
    Set-Reg 'Software\Classes\.eps\OpenWithProgids' 'Other.Eps' ''
    Set-Reg 'Software\Microsoft\Office\PowerPoint\Addins\Other.AddIn' 'LoadBehavior' 3
}

# SlideEps 1.0.1 の install.ps1 が作るものを、試験用の場所にまねて作る。$prev は、入れる前の .eps の既定
function Add-SlideEps([string]$prev, [string]$epsNow = 'SlideEps.EpsFile') {
    $c = 'Software\Classes'
    Set-Reg "$c\CLSID\$oldClsid" '' 'SlideEps.Connect'
    Set-Reg "$c\CLSID\$oldClsid\InprocServer32" 'CodeBase' 'file:///x/SlideEps.AddIn.dll'
    Set-Reg "$c\CLSID\$oldClsid\InprocServer32\1.0.1.0" 'Class' 'SlideEps.AddIn.Connect'
    Set-Reg "$c\SlideEps.Connect\CLSID" '' $oldClsid
    Set-Reg "$c\SlideEps.EpsFile\shell\open\command" '' 'x'
    Set-Reg "$c\Applications\SlideEpsViewer.exe\SupportedTypes" '.eps' ''
    foreach ($e in '.eps', '.epsf', '.epsi') { Set-Reg "$c\$e\OpenWithProgids" 'SlideEps.EpsFile' '' }
    Set-Reg "$c\.eps" '' $epsNow
    $k = 'Software\Microsoft\Office\PowerPoint\Addins\SlideEps.Connect'
    Set-Reg $k 'LoadBehavior' 3
    if ($prev) { Set-Reg $k 'PreviousEpsProgId' $prev }
    $s = @{ FrameMode = 'Figure'; MarginMm = '1.5'; LastFolder = 'C:\図'; AfterExport = 'Open'; ViewerShowFrame = '0'; ViewerWindow = '1,2,3,4'; GhostscriptPath = 'C:\x.exe' }
    foreach ($n in $s.Keys) { Set-Reg 'Software\SlideEps' $n $s[$n] }
    foreach ($d in 'Programs\SlideEps', 'SlideEps\tmp', 'victim') { New-Item -ItemType Directory -Force (Join-Path $place $d) | Out-Null }
    [IO.File]::WriteAllText((Join-Path $place 'Programs\SlideEps\SlideEps.AddIn.dll'), 'x')
    [IO.File]::WriteAllText((Join-Path $place 'SlideEps\log.txt'), 'x')
    # データのフォルダの中のリンク。先にあるものを消してはいけない
    [IO.File]::WriteAllText((Join-Path $place 'victim\keep.txt'), 'x')
    New-Item -ItemType Junction -Path (Join-Path $place 'SlideEps\tmp\link') -Value (Join-Path $place 'victim') | Out-Null
}
function Test-NoSlideEps([string]$what) {
    $d = @(Get-RegDump $reg | Where-Object { $_.Replace($place, '') -match 'SlideEps(?!-deps)|6C1B2E4A' })
    Check ($d.Count -eq 0) "${what}：SlideEps の登録が残った: $($d -join ' / ')"
    foreach ($f in 'Programs\SlideEps', 'SlideEps') { Check (-not [IO.Directory]::Exists((Join-Path $place $f))) "${what}：$f が残った" }
    Check ([IO.File]::Exists((Join-Path $place 'victim\keep.txt'))) "${what}：リンクの先は消さない"
}
$eps = 'Software\Classes\.eps'; $set = 'Software\pptxeps'
$unKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\pptxeps'
$addin = 'Software\Microsoft\Office\PowerPoint\Addins\pptxeps.Connect'

try {
    Write-Host '--- 入れる、もう一度入れる、外す'
    New-Place 'basic'; Add-Others; Set-Reg $eps '' 'Other.Eps'
    $before = Get-State
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる'
    Test-Works $ver '入れた'
    Check ((Get-Reg $eps '') -eq 'Other.Eps') '.eps の既定は変えない'
    Check ((Get-Reg $addin 'LoadBehavior') -eq 3) 'アドインの登録'
    Check ([IO.File]::Exists((Join-Path $place 'StartMenu\pptXeps ビューア.lnk'))) 'スタートメニュー'
    $s1 = Get-State
    Check ((Invoke-Exe $setup '/quiet') -eq 0) 'もう一度入れる'
    Compare-State $s1 (Get-State) '2 回目'
    # アドインが切られていても、入っているものが壊れていても、もう一度入れれば直る
    Set-Reg $addin 'LoadBehavior' 2
    [IO.File]::AppendAllText((Join-Path $app "versions\$ver\pptxeps.AddIn.dll"), 'x')
    [IO.File]::Delete((Join-Path $app 'pptXepsViewer.exe'))
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '壊れたものに入れる'
    Compare-State $s1 (Get-State) '直したあと'
    Set-Reg $set 'FrameMode' 'Figure'
    Check ((Invoke-Exe (Join-Path $app 'pptXepsUninstall.exe') '/quiet') -eq 0) '外す'
    Check (-not [IO.Directory]::Exists($app) -and -not (Test-Reg $unKey)) '/quiet は、外し終わってから返る'
    Check ((Get-Reg $set 'FrameMode') -eq 'Figure') '設定は残る'
    $tmp = Join-Path $place 'pptxeps\tmp'
    Check (Wait-Until { -not [IO.Directory]::Exists($tmp) -or [IO.Directory]::GetFileSystemEntries($tmp).Length -eq 0 }) 'アンインストーラの写しも消える'
    $hkcu.DeleteSubKeyTree("$reg\$set", $false)
    foreach ($d in 'StartMenu', 'Programs') {
        $p = Join-Path $place $d
        if ([IO.Directory]::Exists($p)) { Check ([IO.Directory]::GetFileSystemEntries($p).Length -eq 0) "$d は空"; [IO.Directory]::Delete($p, $true) }
    }
    # 元からなかった空の親のキー（Uninstall など）は残ってよい
    $diff = @(Compare-Object ($before -split "`n") ((Get-State) -split "`n") | Where-Object { $_.SideIndicator -eq '<=' -or $_.InputObject -notmatch '^\[' })
    Check ($diff.Count -eq 0) "外すと、ほかのソフトの登録だけが残る: $($diff.InputObject -join ' / ')"

    Write-Host '--- 設定と記録も消す'
    New-Place 'removedata'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる'
    Check ((Invoke-Exe (Join-Path $app 'pptXepsUninstall.exe') @('/quiet', '/removedata')) -eq 0) '外す'
    Check (Wait-Until { -not [IO.Directory]::Exists((Join-Path $place 'pptxeps')) -and -not [IO.Directory]::Exists($app) }) 'データのフォルダも消える'
    Check (-not (Test-Reg $set)) '設定も消える'

    Write-Host '--- 外す途中の失敗（もう一度外せる）'
    New-Place 'unfail'; Add-Others
    $before = Get-State
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる'
    $un = Join-Path $app 'pptXepsUninstall.exe'
    $env:PPTXEPS_TEST_BUSY = (Get-Process -Id $PID).ProcessName; $s1 = Get-State
    Check ((Invoke-Exe $un '/quiet') -eq 2) '開いているソフトがあれば、終了コード 2'
    Clear-Fault
    Compare-State $s1 (Get-State) '外せない場面'
    $held = [IO.File]::Open((Join-Path $app "versions\$ver\LICENSE.txt"), 'Open', 'Read', 'Read')
    Check ((Invoke-Exe $un '/quiet') -eq 1) '消せないファイルがあれば、終了コード 1'
    $held.Dispose()
    Check ([IO.File]::Exists($un) -and (Get-Reg $unKey 'UninstallString') -eq "`"$un`"") 'アンインストーラと「アプリ」の一覧は残る'
    Check (-not (Test-Reg $addin) -and -not [IO.File]::Exists((Join-Path $app 'pptXepsViewer.exe'))) '消せるものは消えている'
    $env:PPTXEPS_TEST_FAIL = 'un-assoc'
    Check ((Invoke-Exe $un '/quiet') -eq 1) '登録を消せないときも、終了コード 1'
    Clear-Fault
    Check ([IO.File]::Exists($un) -and (Test-Reg $unKey) -and -not [IO.Directory]::Exists((Join-Path $app 'versions'))) '登録が残ったときも、もう一度外せる'
    Check ((Invoke-Exe $un '/quiet') -eq 0) 'もう一度外す'
    Check (-not [IO.Directory]::Exists($app) -and -not (Test-Reg $unKey) -and $null -eq (Get-Reg "$eps\OpenWithProgids" 'pptxeps.EpsFile') -and (Get-Reg "$eps\OpenWithProgids" 'Other.Eps') -eq '') '全部消える'

    Write-Host '--- 自動更新が終わるのを待てないとき'
    New-Place 'waitupd'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる'
    $s1 = Get-State
    # 更新の代わりに、順番待ちの印と合図をここで持つ
    $h = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([Text.Encoding]::UTF8.GetBytes($place.ToLowerInvariant()))).Replace('-', '').ToLowerInvariant().Substring(0, 12)
    $gate = New-Object Threading.Mutex($false, "Local\pptxeps-update-$h"); [void]$gate.WaitOne(0)
    $sig = New-Object Threading.EventWaitHandle($false, 'ManualReset', "Local\pptxeps-update-stop-$h")
    try {
        Check ((Invoke-Exe $setup '/quiet') -eq 2) '入れるほうは、終了コード 2'
        Check ($sig.WaitOne(0)) '合図は、更新が終わるまで立ったまま'
        [void]$sig.Reset()
        Check ((Invoke-Exe (Join-Path $app 'pptXepsUninstall.exe') '/quiet') -eq 2) '外すほうも、終了コード 2'
        Check ($sig.WaitOne(0)) '合図は立ったまま（外す）'
    }
    finally { $gate.ReleaseMutex(); $gate.Dispose(); $sig.Dispose() }
    Compare-State $s1 (Get-State) '待てなかったとき'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '更新が終われば入る'

    Write-Host '--- 相対パスで開く。開いたあとは、EPS のあるフォルダをつかまない'
    $dir = Join-Path $place '図 フォルダ'; New-Item -ItemType Directory -Force $dir | Out-Null
    [IO.File]::WriteAllText((Join-Path $dir '図 a.eps'), "%!PS-Adobe-3.0 EPSF-3.0`n%%BoundingBox: 0 0 60 40`n%%EndComments`n10 10 30 20 rectfill`nshowpage`n%%EOF`n")
    $env:PPTXEPS_TEST_WAIT = '1'
    $psi = New-Object Diagnostics.ProcessStartInfo((Join-Path $app 'pptXepsViewer.exe'), '"図 a.eps"')
    $psi.UseShellExecute = $false; $psi.WorkingDirectory = $dir
    $p = [Diagnostics.Process]::Start($psi)
    $env:PPTXEPS_TEST_WAIT = $null
    try {
        Check (Wait-Until { [IO.File]::ReadAllText((Join-Path $place 'pptxeps\log.txt')).Contains('起動から表示まで') }) '相対パスの EPS を表示する'
        $moved = try { [IO.Directory]::Move($dir, "$dir 2"); $true } catch { $false }
        Check ($moved -and -not $p.HasExited) '開いたまま、EPS のあるフォルダの名前を変えられる'
    }
    finally {
        # ここで起動したビューアだけを閉じる
        Get-CimInstance Win32_Process -Filter "ParentProcessId=$($p.Id) AND Name='pptXepsViewer.exe'" | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
        if (-not $p.WaitForExit(10000)) { $p.Kill() }
    }

    Write-Host '--- SlideEps からの移行'
    New-Place 'migrate'; Add-Others; Add-SlideEps 'Other.Eps'
    Set-Reg $set 'MarginMm' '3'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる'
    Test-Works $ver '移行'
    Test-NoSlideEps '移行'
    Check ((Get-Reg $eps '') -eq 'Other.Eps') '.eps の既定は、SlideEps の前のものに戻る'
    Check ((Get-Reg "$eps\OpenWithProgids" 'Other.Eps') -eq '') 'ほかのソフトの候補は残る'
    Check ((Get-Reg $set 'FrameMode') -eq 'Figure' -and (Get-Reg $set 'LastFolder') -eq 'C:\図' -and (Get-Reg $set 'ViewerWindow') -eq '1,2,3,4') '設定を写す'
    Check ((Get-Reg $set 'MarginMm') -eq '3') '新しい側にある設定は変えない'
    Check ($null -eq (Get-Reg $set 'GhostscriptPath')) 'いらない設定は写さない'

    New-Place 'migrate2'; Add-SlideEps $null
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる（前の既定なし）'
    Test-NoSlideEps '前の既定なし'
    Check ($null -eq (Get-Reg $eps '')) '前の既定がなければ、既定を消す'
    New-Place 'migrate4'; Add-SlideEps 'SlideEps.EpsFile'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる（前の既定が SlideEps 自身）'
    Test-NoSlideEps '前の既定が SlideEps 自身'
    Check ($null -eq (Get-Reg $eps '')) '前の既定が SlideEps 自身なら、既定を消す（消した登録を指さない）'
    New-Place 'migrate3'; Add-SlideEps 'Other.Eps' 'Third.Eps'
    Check ((Invoke-Exe $setup '/quiet') -eq 0) '入れる（既定が別のソフト）'
    Test-NoSlideEps '既定が別のソフト'
    Check ((Get-Reg $eps '') -eq 'Third.Eps') '既定が SlideEps でなければ変えない'

    Write-Host '--- 移行の途中の失敗（新しい版は使え、次にやり直す）'
    foreach ($f in 'migrate-settings', 'migrate-eps', 'migrate-keys', 'migrate-dirs') {
        New-Place 'migfail'; Add-SlideEps 'Other.Eps'
        $env:PPTXEPS_TEST_FAIL = $f
        Check ((Invoke-Exe $setup '/quiet') -eq 0) "${f}：入れるのは成功する"
        Clear-Fault
        Test-Works $ver $f -quick
        Check (@(Get-RegDump $reg | Where-Object { $_ -match 'SlideEps(?!-deps)' }).Count -gt 0) "${f}：やり残しがある"
        Check ((Invoke-Exe $setup '/quiet') -eq 0) "${f}：やり直し"
        Test-NoSlideEps "${f}：やり直し"
        Check ((Get-Reg $eps '') -eq 'Other.Eps' -and (Get-Reg $set 'FrameMode') -eq 'Figure') "${f}：やり直しで、既定と設定が正しい"
    }

    $steps = 'extracting', 'extracted', 'beforeselftest', 'selftest', 'renamed', 'launcher', 'com32', 'com64', 'assoc', 'uninstallkey', 'shortcut', 'addin'
    Write-Host '--- 途中の失敗（元に戻る）'
    New-Place 'fail'; Add-Others; Add-SlideEps 'Other.Eps'
    foreach ($d in 'Programs', 'StartMenu') { New-Item -ItemType Directory -Force (Join-Path $place $d) | Out-Null }
    $before = Get-State
    foreach ($f in $steps) {
        $env:PPTXEPS_TEST_FAIL = $f
        Check ((Invoke-Exe $setup '/quiet') -eq 1) "${f}：失敗の終了コード"
        Clear-Fault
        Compare-State $before (Get-State) "失敗 $f"
    }
    Write-Host '--- 途中の強制終了（もう一度入れれば直る）'
    foreach ($f in $steps) {
        New-Place 'kill'; Add-SlideEps 'Other.Eps'
        $env:PPTXEPS_TEST_KILL = $f
        Check ((Invoke-Exe $setup '/quiet') -ne 0) "${f}：強制終了した"
        Clear-Fault
        Check ((Invoke-Exe $setup '/quiet') -eq 0) "${f}：もう一度入れる"
        Test-Works $ver "強制終了 $f" -quick
        Test-NoSlideEps "強制終了 $f"
    }

    Write-Host '--- 入れない場面'
    New-Place 'refuse'; $before = Get-State
    $env:PPTXEPS_TEST_BUSY = (Get-Process -Id $PID).ProcessName
    Check ((Invoke-Exe $setup '/quiet') -eq 2) '開いているソフトがある'
    Clear-Fault; $env:PPTXEPS_TEST_NOVC = '1'
    Check ((Invoke-Exe $setup '/quiet') -eq 4) 'Visual C++ の部品がない'
    Clear-Fault
    Compare-State $before (Get-State) '入れない場面'
    $env:PPTXEPS_TEST_ROOT = $null; $env:PPTXEPS_TEST_REG = $null
    Check ((Invoke-Exe $setup '/quiet') -eq 1) '試験なのに場所を替えていなければ、動かない'
    $env:PPTXEPS_TEST_ROOT = $place; $env:PPTXEPS_TEST_REG = 'Software\Classes'
    Check ((Invoke-Exe $setup '/quiet') -eq 1) 'レジストリの根が試験用でなければ、動かない'
    $env:PPTXEPS_TEST_ROOT = $null; $env:PPTXEPS_TEST_REG = $null
    Check ((Invoke-Exe $setup @('/quiet', "`"/testroot:$place`"", "/testreg:$reg")) -eq 0) '場所を引数で替える'
    $env:PPTXEPS_TEST_ROOT = $place; $env:PPTXEPS_TEST_REG = $reg
    Test-Works $ver '引数' -quick

    Write-Host '--- 配る組み立てには、試験用の取り先と、実行の差し替えが入っていない'
    $latin = [Text.Encoding]::GetEncoding(28591)
    $bytes = [IO.File]::ReadAllBytes($setup); $text = $latin.GetString($bytes)
    foreach ($w in 'PPTXEPS_TEST_VCURL', 'PPTXEPS_TEST_VCRUN', '127.0.0.1') { Check ($text.IndexOf($latin.GetString([Text.Encoding]::Unicode.GetBytes($w))) -lt 0) "Setup に $w が入っている" }
    $static = [Reflection.BindingFlags]'Static,Public,NonPublic'
    $src = [Reflection.Assembly]::Load($bytes).GetType('PptxEps.Setup.VcRedistSource')
    $env:PPTXEPS_TEST_VCURL = 'http://127.0.0.1:1/vc'
    Check ($src.GetField('Start', $static).IsLiteral -and $src.GetField('Start', $static).GetRawConstantValue() -eq 'https://aka.ms/vs/17/release/vc_redist.x64.exe') '取りに行く場所は、書き換えられない定数'
    Check (-not $src.GetMethod('Allowed', $static).Invoke($null, @([Uri]$env:PPTXEPS_TEST_VCURL))) '環境変数を付けても、試験用の場所は断る'
    Clear-Fault
    # 自動更新は、取りに行く処理そのものを持っていない
    Check ($null -eq [Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$Out\pptXepsUpdate.exe")).GetType('PptxEps.Setup.VcRedist')) '更新の exe に、取りに行く処理が入っている'

    if ($NewSetup) {
        $newVer = [regex]::Match($NewSetup, '(\d+\.\d+\.\d+)\.exe$').Groups[1].Value
        Write-Host "--- $ver の上に $newVer"
        New-Place 'over'; Add-Others
        Check ((Invoke-Exe $setup '/quiet') -eq 0) '古い版を入れる'
        $before = Get-State
        foreach ($f in $steps) {
            $env:PPTXEPS_TEST_FAIL = $f
            Check ((Invoke-Exe $NewSetup '/quiet') -eq 1) "${f}：失敗の終了コード"
            Clear-Fault
            Compare-State $before (Get-State) "上書きの失敗 $f"
        }
        Test-Works $ver '失敗のあとも、古い版が使える'
        Check ((Invoke-Exe $NewSetup '/quiet') -eq 0) '新しい版を入れる'
        Test-Works $newVer '新しい版'
        Check ([IO.Directory]::Exists((Join-Path $app "versions\$ver"))) '1 つ前の版は残す'
        $before = Get-State
        Check ((Invoke-Exe $setup '/quiet') -eq 5) '古い Setup は、新しい版を戻さない'
        Compare-State $before (Get-State) '古い Setup'
    }
}
finally { if (-not $env:PPTXEPS_KEEP) { Remove-AllPlaces } }
Write-Host "OK $okCount / NG $ng"
exit $ng
