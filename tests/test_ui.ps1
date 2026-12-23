# 画面の試験：PowerPoint の「EPS」タブと、書き出しの結果の画面を撮る（目で確かめる用）。
# 使い方: test_ui.ps1 [-Pptx figs.pptx] [-Slide 6]
param([string]$Pptx = 'figs.pptx', [int]$Slide = 6, [string]$Mode = 'Figure')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type @'
using System; using System.Runtime.InteropServices;
public static class W {
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindow(string cls, string title);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
}
'@
$work = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'work'
$out = Join-Path $work 'ui'
New-Item -ItemType Directory -Force $out | Out-Null

function Save-Screen([string]$path) {
    $b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
    $bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.CopyFromScreen($b.Location, [System.Drawing.Point]::Empty, $b.Size)
    $g.Dispose(); $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
}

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
    Start-Sleep 2
}
$app.Visible = -1
$obj = $null
foreach ($a in $app.COMAddIns) { if ($a.ProgId -eq 'pptxeps.Connect' -and $a.Connect) { $obj = $a.Object } }
if (-not $obj) { throw 'アドインが読み込まれていないか、試験用の入口が使えません。PowerPoint をすべて閉じてから、やり直してください（PPTXEPS_TEST=1 を付けて起動し直すため）' }
Write-Host ("状態: " + $obj.TestStatus())

$p = $app.Presentations.Open((Join-Path $work $Pptx), -1, 0, -1)
$app.WindowState = 3   # 最大化
$app.ActiveWindow.View.GotoSlide($Slide)
$h = (Get-Process POWERPNT | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1).MainWindowHandle
[W]::ShowWindow($h, 3) | Out-Null
[W]::SetForegroundWindow($h) | Out-Null
Start-Sleep 1
Write-Host ("タブ: " + $obj.TestActivateTab())
Start-Sleep 2
Save-Screen (Join-Path $out 'ribbon.png')
Write-Host ("結果の画面: " + $obj.TestShowResult((Join-Path $out "ui_s$Slide.eps"), $Mode, 0))
$dlg = [IntPtr]::Zero
for ($k = 0; $k -lt 60 -and $dlg -eq [IntPtr]::Zero; $k++) { Start-Sleep -Milliseconds 500; $dlg = [W]::FindWindow([NullString]::Value, 'EPS を書き出しました') }
Start-Sleep 1
Save-Screen (Join-Path $out 'result.png')
# 結果の画面（モーダル）を閉じる。開いている間は PowerPoint が COM の呼び出しを断ることがあるので、ウィンドウに WM_CLOSE を送る
if ($dlg -ne [IntPtr]::Zero) { [W]::PostMessage($dlg, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null; Write-Host '結果の画面を閉じた' } else { Write-Host '結果の画面が見つからない' }
Start-Sleep 1
$p.Saved = -1
$p.Close()
Write-Host "撮った: $out"
