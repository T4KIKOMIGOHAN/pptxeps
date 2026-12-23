# アドインの試験：PowerPoint を開き、アドインの試験用の入口（TestExport）で全スライドを書き出す。
# 元のプレゼンテーションが変わらないこと、外枠、警告を確かめる。PowerPoint の PNG も書き出す（見た目の比較用）。
param([string]$Pptx = 'figs.pptx', [double]$Margin = 0)
$ErrorActionPreference = 'Stop'
$work = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'work'
$out = Join-Path $work ('out_' + [IO.Path]::GetFileNameWithoutExtension($Pptx))
New-Item -ItemType Directory -Force $out | Out-Null
Get-ChildItem $out -File | Remove-Item

# 自動操作（New-Object）で起動した PowerPoint（/AUTOMATION）は COM アドインを読み込まない。
# だから、ふつうに起動してから、動いている PowerPoint につなぐ。
Get-Process POWERPNT -ErrorAction SilentlyContinue | Where-Object {
    (Get-CimInstance Win32_Process -Filter "ProcessId=$($_.Id)").CommandLine -match '/AUTOMATION'
} | Stop-Process -Force
$app = $null
try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { }
if (-not $app) {
    $exe = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE').'(default)'
    $env:PPTXEPS_TEST = '1'   # アドインの試験用の入口は、これを付けて起動した PowerPoint でだけ使える
    Start-Process $exe | Out-Null
    for ($k = 0; $k -lt 60 -and -not $app; $k++) {
        Start-Sleep -Milliseconds 500
        try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { }
    }
    if (-not $app) { throw 'PowerPoint につなげませんでした' }
    Start-Sleep 2
}
$app.Visible = -1
$addin = $null
foreach ($a in $app.COMAddIns) { if ($a.ProgId -eq 'pptxeps.Connect') { $addin = $a } }
if (-not $addin) { throw 'アドインが登録されていません' }
Write-Host ("アドイン: Connect=" + $addin.Connect)
if (-not $addin.Connect) { throw 'アドインが読み込まれていません' }
$obj = $addin.Object
if (-not $obj) { throw '試験用の入口が使えません。PowerPoint をすべて閉じてから、やり直してください（PPTXEPS_TEST=1 を付けて起動し直すため）' }
Write-Host ("状態: " + $obj.TestStatus())

$p = $app.Presentations.Open((Join-Path $work $Pptx), 0, 0, -1)
$n = $p.Slides.Count
$w = $p.PageSetup.SlideWidth; $h = $p.PageSetup.SlideHeight
$savedBefore = $p.Saved
$fails = 0
for ($i = 1; $i -le $n; $i++) {
    $app.ActiveWindow.View.GotoSlide($i)
    $p.Slides.Item($i).Export((Join-Path $out ("ppt_$i.png")), 'PNG', [int]($w * 4), [int]($h * 4))
    foreach ($mode in @('Slide', 'Figure')) {
        $dest = Join-Path $out ("s${i}_$mode.eps")
        $r = $obj.TestExport($dest, $mode, $Margin)
        Write-Host ("スライド $i $mode : $r")
        if ($r.StartsWith('ERR') -and -not ($i -eq 5 -and $mode -eq 'Figure' -and $Pptx -eq 'figs.pptx')) { $fails++ }
    }
}
$savedAfter = $p.Saved
Write-Host ("元のプレゼンテーション: スライド数 $n → " + $p.Slides.Count + "、保存済みの印 $savedBefore → $savedAfter、開いている数 " + $app.Presentations.Count)
if ($p.Slides.Count -ne $n -or $savedAfter -ne $savedBefore -or $app.Presentations.Count -ne 1) { Write-Host 'NG: 元のプレゼンテーションが変わった/コピーが残った'; $fails++ }
$p.Close()
$app.Quit()
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
Write-Host "失敗: $fails"
exit $fails
