# インストーラとアンインストーラの画面を、1 ページずつ撮る（目で確かめる用）。本物の環境には触らない（setup_lib.ps1 の試験用の場所を使う）。
# 使い方: build.ps1 のあとで  tests\shoot_setup.ps1 -Work <作業フォルダ> -Shots <画像を置くフォルダ> [-Out 組み立ての出力先] [-Zoom 1.5]
#   -Zoom  画面の拡大率をまねる（1.5 = 150 %）。Setup をこのスクリプトの側から読み込み、画面の部品が使う拡大率だけを替える。
#          題の行やチェックの印など、Windows が描くものの大きさは変わらない
param([Parameter(Mandatory = $true)][string]$Work, [Parameter(Mandatory = $true)][string]$Shots, [string]$Out, [double]$Zoom = 1)
. (Join-Path $PSScriptRoot 'setup_lib.ps1')
$Work = [IO.Path]::GetFullPath($Work); $Shots = [IO.Path]::GetFullPath($Shots)
New-Item -ItemType Directory -Force $Work, $Shots | Out-Null
$ver = [IO.File]::ReadAllText("$repo\version.txt").Trim()
$setup = "$Out\dist\pptXeps-Setup-$ver.exe"
Initialize-Uia
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System; using System.Collections.Generic; using System.Runtime.InteropServices; using System.Text;
public static class ShotWin {
  public struct R { public int L, T, Rt, B; }
  delegate bool Each(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(Each f, IntPtr l);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out R r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
  [DllImport("ntdll.dll")] public static extern int NtSuspendProcess(IntPtr h);
  [DllImport("ntdll.dll")] public static extern int NtResumeProcess(IntPtr h);
  [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr h, int a, out R r, int size);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowTextW(IntPtr h, StringBuilder s, int n);
  // そのプロセスの、見えている窓。手前のものから
  public static IntPtr[] Of(int pid) {
    List<IntPtr> a = new List<IntPtr>();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h) && Title(h).Length > 0) a.Add(h); return true; }, IntPtr.Zero);
    return a.ToArray();
  }
  public static string Title(IntPtr h) { StringBuilder s = new StringBuilder(200); GetWindowTextW(h, s, 200); return s.ToString(); }
}
"@

# 1 つのプロセスの窓を、後ろから順に重ねて 1 枚にする
function Save-Shot([string]$name) {
    $hs = @([ShotWin]::Of($script:procId)); [array]::Reverse($hs)
    $rects = foreach ($h in $hs) { $r = New-Object ShotWin+R; [void][ShotWin]::DwmGetWindowAttribute($h, 9, [ref]$r, 16); $r }
    $l = ($rects | ForEach-Object { $_.L } | Measure-Object -Minimum).Minimum; $t = ($rects | ForEach-Object { $_.T } | Measure-Object -Minimum).Minimum
    $rt = ($rects | ForEach-Object { $_.Rt } | Measure-Object -Maximum).Maximum; $b = ($rects | ForEach-Object { $_.B } | Measure-Object -Maximum).Maximum
    $bmp = New-Object Drawing.Bitmap([int]($rt - $l), [int]($b - $t)); $g = [Drawing.Graphics]::FromImage($bmp)
    for ($i = 0; $i -lt $hs.Count; $i++) {
        $w = New-Object ShotWin+R; [void][ShotWin]::GetWindowRect($hs[$i], [ref]$w); $f = @($rects)[$i]
        $one = New-Object Drawing.Bitmap(($w.Rt - $w.L), ($w.B - $w.T)); $og = [Drawing.Graphics]::FromImage($one)
        $dc = $og.GetHdc(); [void][ShotWin]::PrintWindow($hs[$i], $dc, 2); $og.ReleaseHdc($dc); $og.Dispose()
        # 窓のまわりの、見えない枠を除いて写す
        $src = New-Object Drawing.Rectangle(($f.L - $w.L), ($f.T - $w.T), ($f.Rt - $f.L), ($f.B - $f.T))
        $g.DrawImage($one, (New-Object Drawing.Rectangle(($f.L - $l), ($f.T - $t), $src.Width, $src.Height)), $src, [Drawing.GraphicsUnit]::Pixel)
        $one.Dispose()
    }
    $g.Dispose(); $bmp.Save((Join-Path $Shots "$name.png"), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    Write-Host "撮った: $name.png"
}

function Get-All([string]$type) {
    $c = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::$type)
    foreach ($h in [ShotWin]::Of($script:procId)) { try { [Windows.Automation.AutomationElement]::FromHandle($h).FindAll('Descendants', $c) } catch { } } # ページが替わる途中
}
# 画面にその文が出るまで待つ
function Wait-Text([string]$text) {
    if (-not (Wait-Until { @(Get-All 'Text' | Where-Object { try { $_.Current.Name.Contains($text) } catch { $false } }).Count -gt 0 } 90)) { throw "「$text」が出ない" }
    Start-Sleep -Milliseconds 300
}
function Press([string]$name) {
    $script:b = $null
    if (-not (Wait-Until { $script:b = Get-All 'Button' | Where-Object { try { $_.Current.Name -eq $name -and $_.Current.IsEnabled } catch { $false } } | Select-Object -First 1; $script:b })) { throw "ボタン「$name」が出ない" }
    $script:b.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
}
function Open-Wizard([string]$exe) {
    if ($Zoom -eq 1) { $script:p = Start-Exe $exe @() }
    else {
        $code = "Add-Type -AssemblyName System.Windows.Forms; [Windows.Forms.Application]::EnableVisualStyles(); [Windows.Forms.Application]::SetCompatibleTextRenderingDefault(`$false)
            `$a = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes('$exe')); `$any = [Reflection.BindingFlags]'Instance,Static,Public,NonPublic'
            `$t = `$a.GetType('PptxEps.Setup.WizardForm'); `$t.GetField('zoom', `$any).SetValue(`$null, [single]$Zoom)
            `$f = [Activator]::CreateInstance(`$t, @('pptXeps $ver セットアップ')); [void][Activator]::CreateInstance(`$a.GetType('PptxEps.Setup.Pages'), @(`$f)); [Windows.Forms.Application]::Run(`$f)"
        $script:p = Start-Exe "$PSHOME\powershell.exe" @('-NoProfile', '-Sta', '-EncodedCommand', [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($code)))
    }
    $script:procId = $script:p.Id; $script:mine += $script:p
}
function Close-Wizard { if (-not $script:p.WaitForExit(20000)) { throw '画面が閉じない' } }
# 中止して閉じる（「中止しますか？」に「はい」）
function Stop-Wizard { Press 'キャンセル'; Wait-Text '中止しますか'; Press 'はい(Y)'; Close-Wizard }
function Step-ToReady { Wait-Text 'ようこそ'; Press '次へ(N) >'; Wait-Text 'AGPL'; Press '次へ(N) >'; Wait-Text '必要な空き容量' }

$mine = @(); $fake = $null
try {
    New-Place 'shots'
    Open-Wizard $setup
    Wait-Text 'ようこそ'; Save-Shot '01_welcome'
    Press 'キャンセル'; Wait-Text '中止しますか'; Save-Shot '08_cancel_confirm'; Press 'いいえ(N)'
    Press '次へ(N) >'; Wait-Text 'AGPL'; Save-Shot '02_license'
    Press '次へ(N) >'; Wait-Text '必要な空き容量'; Save-Shot '03_ready'

    # 開いているソフト：「PowerPoint」という名前の、何もしないプログラムを動かしておく（本物の PowerPoint は見ない）
    $copy = Join-Path $Work 'PowerPoint.exe'; Copy-Item "$env:SystemRoot\System32\PING.EXE" $copy -Force
    $fake = Start-Exe $copy @('-n', '600', '127.0.0.1')
    [void][Environment]::SetEnvironmentVariable('PPTXEPS_TEST_BUSY', 'PowerPoint')
    Stop-Wizard
    Open-Wizard $setup; Step-ToReady; Press 'インストール(I)'; Wait-Text '開いています'; Save-Shot '06_busy'
    $fake.Kill(); [void]$fake.WaitForExit(5000); $fake = $null

    # 「再試行」から、そのままインストールする
    Press '再試行(R)'
    # すぐに終わるので、途中で Setup が動かす自己試験のプログラムを、撮る間だけ止めておく
    $w = [Diagnostics.Stopwatch]::StartNew(); $test = $null
    while (-not $test -and $w.Elapsed.TotalSeconds -lt 30) { foreach ($x in [Diagnostics.Process]::GetProcessesByName('pptXepsUpdate')) { try { if ($x.MainModule.FileName.StartsWith($place)) { $test = $x; $held = $x.Handle; [void][ShotWin]::NtSuspendProcess($held); break } } catch { } } }
    if ($test) { try { Start-Sleep 1; Save-Shot '04_installing' } finally { [void][ShotWin]::NtResumeProcess($held) } } else { Write-Host '注意: インストール中の画面を撮れなかった' }
    Wait-Text '完了'; Save-Shot '05_finish'
    # PowerPoint は起動しない
    $c = Get-All 'CheckBox' | Select-Object -First 1
    if ($c) { $c.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle() }
    Press '完了(F)'; Close-Wizard; Clear-Fault

    # いちばん文の多いとき：もう入っていて、前の SlideEps もある
    Set-Reg 'Software\SlideEps' 'FrameMode' 'Figure'
    Open-Wizard $setup; Wait-Text 'ようこそ'; Save-Shot '11_welcome_reinstall'
    Press '次へ(N) >'; Press '次へ(N) >'; Wait-Text '必要な空き容量'; Save-Shot '12_ready_replace'; Stop-Wizard

    # Microsoft の部品がないとき
    $env:PPTXEPS_TEST_NOVC = '1'
    Open-Wizard $setup; Step-ToReady; Press 'インストール(I)'; Wait-Text '管理者の確認が 1 回'; Save-Shot '07_vcruntime'
    Press 'いいえ(N)'; Wait-Text '足りないもの'; Save-Shot '07b_vcruntime_guide'; Stop-Wizard; Clear-Fault

    # 失敗
    $env:PPTXEPS_TEST_FAIL = 'assoc'
    Open-Wizard $setup; Step-ToReady; Press 'インストール(I)'; Wait-Text '記録の場所'; Save-Shot '09_failed'
    Press '完了(F)'; Close-Wizard; Clear-Fault

    # もっと新しい版が入っているとき
    $inproc = 'Software\Classes\CLSID\{B7E4D2F1-93A6-4C5D-8E27-5F10A9C46D38}\InprocServer32'; $now = Get-Reg $inproc 'CodeBase'
    $newer = Join-Path $app 'versions\99.0.0'; New-Item -ItemType Directory -Force $newer | Out-Null
    [IO.File]::WriteAllText("$newer\pptxeps.AddIn.dll", ''); Set-Reg $inproc 'CodeBase' $now.Replace("/$ver/", '/99.0.0/')
    Open-Wizard $setup; Step-ToReady; Press 'インストール(I)'; Wait-Text 'もっと新しい版'; Save-Shot '09b_newer'
    Press '完了(F)'; Close-Wizard; Set-Reg $inproc 'CodeBase' $now; [IO.Directory]::Delete($newer, $true)

    if ($Zoom -eq 1) {
        # アンインストーラは、自分の写しを動かして終わるので、写しのほうの窓を探す
        $first = Start-Exe (Join-Path $app 'pptXepsUninstall.exe') @()
        $script:p = $null
        if (-not (Wait-Until { $script:p = Get-Process pptXepsUninstall -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path.StartsWith($place) -and $_.Id -ne $first.Id -and @([ShotWin]::Of($_.Id)).Count } | Select-Object -First 1; $script:p })) { throw 'アンインストーラの画面が出ない' }
        $script:procId = $p.Id; $mine += $p
        Wait-Text 'アンインストールします'; Save-Shot '10_uninstall'
        # ファイルを 1 つ開いておくと、消せるまで待つ（5 秒まで）ので、その間に撮る
        $held = [IO.File]::Open((Join-Path $app "versions\$ver\LICENSE.txt"), 'Open', 'Read', 'Read')
        try { Press 'アンインストール(U)'; Start-Sleep -Milliseconds 1500; Save-Shot '10b_uninstalling' } finally { $held.Dispose() }
        Wait-Text '完了しました'; Save-Shot '10c_uninstalled'
        Press '完了(F)'; Close-Wizard
    }
}
finally {
    # ここで起動したものだけを閉じる
    foreach ($x in @($mine) + @($fake)) { if ($x -and -not $x.HasExited) { $x.Kill(); [void]$x.WaitForExit(5000) } }
    Start-Sleep 2
    Remove-AllPlaces
    if ($copy) { try { [IO.File]::Delete($copy) } catch { } }
}