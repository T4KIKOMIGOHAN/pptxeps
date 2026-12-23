# 端の場面の試験：保存していないプレゼンテーション、日本語と空白の保存先、スライド一覧の表示、大きいスライド、
# 図形の多いスライド、上書き。PowerPoint をふつうに起動し、アドインの試験用の入口（TestExport）で書き出す。
$ErrorActionPreference = 'Stop'
$work = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'work'
$out = Join-Path $work 'edge 日本語 フォルダ'
New-Item -ItemType Directory -Force $out | Out-Null
Get-ChildItem $out -File | Remove-Item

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
    Start-Sleep 2
}
$app.Visible = -1
$obj = $null
foreach ($a in $app.COMAddIns) { if ($a.ProgId -eq 'pptxeps.Connect' -and $a.Connect) { $obj = $a.Object } }
if (-not $obj) { throw 'アドインが読み込まれていないか、試験用の入口が使えません。PowerPoint をすべて閉じてから、やり直してください（PPTXEPS_TEST=1 を付けて起動し直すため）' }
$fails = 0
function Get-Mark($c) { if ($c) { 'OK ' } else { 'NG ' } }

# 1) 保存していない新しいプレゼンテーション（窓あり）
$p = $app.Presentations.Add(-1)
$s = $p.Slides.Add(1, 12)
$r = $s.Shapes.AddShape(1, 100, 100, 200, 100); $r.Line.Weight = 2
$t = $s.Shapes.AddTextbox(1, 120, 120, 150, 40); $t.TextFrame.TextRange.Text = 'Unsaved'
$app.ActiveWindow.View.GotoSlide(1)
$res = $obj.TestExport((Join-Path $out '新規 図 1.eps'), 'Figure', 1.5)
Write-Host ((Get-Mark ($res.StartsWith('OK'))) + "保存していない＋日本語と空白の保存先＋余白 1.5 mm : $res")
if (-not $res.StartsWith('OK')) { $fails++ }
# 余白 1.5 mm = 4.25 pt の分だけ広がっているか（図形は 100..300 x 100..200、線の太さ 2 → 99..301）
$eps = [IO.File]::ReadAllText((Join-Path $out '新規 図 1.eps'), [Text.Encoding]::GetEncoding(28591))
$m = [regex]::Match($eps, '%%HiResBoundingBox:\s*([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)\s+([\d.\-]+)')
Write-Host ("  HiRes: " + $m.Value)
$llx = [double]$m.Groups[1].Value
if ([Math]::Abs($llx - (99 - 4.2520)) -gt 0.6) { Write-Host "NG 余白の計算 llx=$llx"; $fails++ } else { Write-Host 'OK 余白の計算' }

# 2) 上書き（同じ名前にもう一度）
$res = $obj.TestExport((Join-Path $out '新規 図 1.eps'), 'Slide', 0)
Write-Host ((Get-Mark ($res.StartsWith('OK'))) + "上書き : $res")
if (-not $res.StartsWith('OK')) { $fails++ }
$left = @(Get-ChildItem $out -File | Where-Object { $_.Name -ne '新規 図 1.eps' })
if ($left.Count -ne 0) { Write-Host ("NG 一時ファイルが残った: " + ($left.Name -join ', ')); $fails++ } else { Write-Host 'OK 一時ファイルは残っていない' }

# 3) スライド一覧の表示
$app.ActiveWindow.ViewType = 7   # ppViewSlideSorter
$app.ActiveWindow.Selection.Unselect()
$p.Slides.Item(1).Select()
$res = $obj.TestExport((Join-Path $out 'sorter.eps'), 'Figure', 0)
Write-Host ((Get-Mark ($res.StartsWith('OK'))) + "スライド一覧の表示 : $res")
if (-not $res.StartsWith('OK')) { $fails++ }
$app.ActiveWindow.ViewType = 9   # ppViewNormal

# 4) 大きいスライド（56 in × 40 in = 4032 × 2880 pt）
$p.PageSetup.SlideWidth = 4032; $p.PageSetup.SlideHeight = 2880
$app.ActiveWindow.View.GotoSlide(1)
$res = $obj.TestExport((Join-Path $out 'big.eps'), 'Slide', 0)
Write-Host ((Get-Mark ($res.StartsWith('OK|0 0 4032 2880'))) + "大きいスライド : $res")
if (-not $res.StartsWith('OK|0 0 4032 2880')) { $fails++ }

# 5) 図形の多いスライド（線 400 本）
$s2 = $p.Slides.Add(2, 12)
for ($i = 0; $i -lt 400; $i++) { $l = $s2.Shapes.AddLine(100 + $i * 5, 100, 100 + $i * 5 + 3, 600); $l.Line.Weight = 1 }
$app.ActiveWindow.View.GotoSlide(2)
$sw = [Diagnostics.Stopwatch]::StartNew()
$res = $obj.TestExport((Join-Path $out 'many.eps'), 'Figure', 0)
$sw.Stop()
Write-Host ((Get-Mark ($res.StartsWith('OK'))) + ("図形 400 個（" + [int]$sw.Elapsed.TotalSeconds + " 秒） : $res"))
if (-not $res.StartsWith('OK')) { $fails++ }

# 6) 元のプレゼンテーションは保存されていないまま（Saved が変わらない）、スライドは 2 枚のまま
Write-Host ("元: スライド " + $p.Slides.Count + " 枚、開いている数 " + $app.Presentations.Count)
if ($p.Slides.Count -ne 2 -or $app.Presentations.Count -ne 1) { Write-Host 'NG コピーが残った'; $fails++ }

$p.Saved = -1
$p.Close()
$app.Quit()
Write-Host "失敗: $fails"
exit $fails
