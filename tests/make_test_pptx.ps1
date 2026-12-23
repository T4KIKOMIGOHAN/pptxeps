# 試験用のプレゼンテーションを作る（PowerPoint をプログラムから動かす）
# 出力: tests\work\figs.pptx（10 cm × 6 cm のスライド）、tests\work\wide.pptx（16:9）
$ErrorActionPreference = 'Stop'
$work = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'work'
New-Item -ItemType Directory -Force $work | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, System.Drawing

$cm = 72 / 2.54
$app = New-Object -ComObject PowerPoint.Application
$app.Visible = -1

function New-Text($slide, [double]$x, [double]$y, [string]$text, [double]$size = 16, [bool]$italic = $true, [string]$font = 'Times New Roman') {
    $tb = $slide.Shapes.AddTextbox(1, $x, $y, 40, 24)
    $tb.TextFrame.WordWrap = 0
    $tb.TextFrame.AutoSize = 1
    $tb.TextFrame.TextRange.Text = $text
    $tb.TextFrame.TextRange.Font.Name = $font
    $tb.TextFrame.TextRange.Font.Size = $size
    $tb.TextFrame.TextRange.Font.Italic = $(if ($italic) { -1 } else { 0 })
    $tb.TextFrame.TextRange.Font.Color.RGB = 0
    return $tb
}
function New-Line($slide, [double]$x1, [double]$y1, [double]$x2, [double]$y2, [double]$w = 1.5) {
    $l = $slide.Shapes.AddLine($x1, $y1, $x2, $y2)
    $l.Line.Weight = $w
    $l.Line.ForeColor.RGB = 0
    return $l
}
function New-Poly($slide, [double[]]$xy, [double]$w = 1.5) {
    $n = $xy.Length / 2
    $pts = New-Object 'single[,]' $n, 2
    for ($i = 0; $i -lt $n; $i++) { $pts[$i, 0] = [single]$xy[2 * $i]; $pts[$i, 1] = [single]$xy[2 * $i + 1] }
    $p = $slide.Shapes.AddPolyline($pts)
    $p.Fill.Visible = 0
    $p.Line.Weight = $w
    $p.Line.ForeColor.RGB = 0
    return $p
}

# ---------- figs.pptx ----------
$p = $app.Presentations.Add(-1)
$p.PageSetup.SlideWidth = 10 * $cm
$p.PageSetup.SlideHeight = 6 * $cm
$W = $p.PageSetup.SlideWidth; $H = $p.PageSetup.SlideHeight

# 1: 回路図（電源、抵抗（ジグザグ）、インダクタ（半円の連なり）、斜体の R と L、矢印）
$s = $p.Slides.Add(1, 12)
$src = $s.Shapes.AddShape(9, 30, 60, 40, 40); $src.Fill.Visible = 0; $src.Line.Weight = 1.5; $src.Line.ForeColor.RGB = 0
New-Line $s 50 60 50 30 | Out-Null
New-Line $s 50 30 100 30 | Out-Null
New-Poly $s @(100, 30, 105, 22, 115, 38, 125, 22, 135, 38, 145, 22, 150, 30) | Out-Null
New-Line $s 150 30 170 30 | Out-Null
for ($k = 0; $k -lt 4; $k++) {
    $arc = $s.Shapes.AddShape(25, 170 + 12 * $k, 24, 12, 12)  # msoShapeArc
    try { $arc.Adjustments.Item(1) = -180; $arc.Adjustments.Item(2) = 0 } catch { }
    $arc.Line.Weight = 1.5; $arc.Line.ForeColor.RGB = 0; $arc.Fill.Visible = 0
}
New-Line $s 218 30 240 30 | Out-Null
New-Line $s 240 30 240 130 | Out-Null
New-Line $s 240 130 50 130 | Out-Null
New-Line $s 50 130 50 100 | Out-Null
New-Text $s 115 40 'R' 18 | Out-Null
New-Text $s 185 40 'L' 18 | Out-Null
New-Text $s 75 65 'v' 18 | Out-Null
$t = New-Text $s 120 135 'i(t) = I sin ωt' 14
$t.TextFrame.TextRange.Characters(1, 1).Font.Italic = -1
$arrow = New-Line $s 60 45 60 115 1.0
$arrow.Line.EndArrowheadStyle = 2

# 2: 数式（あとで XML を書き換えて入れる。ここでは目印の文字だけ）
$s = $p.Slides.Add(2, 12)
New-Text $s 20 20 'Equation slide:' 12 $false 'Arial' | Out-Null

# 3: スライドの端にかかる太い線（外枠で切れる確認）
$s = $p.Slides.Add(3, 12)
$r = $s.Shapes.AddShape(1, -10, 20, 120, 80); $r.Fill.Visible = 0; $r.Line.Weight = 6; $r.Line.ForeColor.RGB = 0
New-Line $s 150 0 $W 100 3 | Out-Null

# 4: 非表示のスライド
$s = $p.Slides.Add(4, 12)
$r = $s.Shapes.AddShape(5, 60, 40, 120, 60); $r.Fill.ForeColor.RGB = 0xF0B060; $r.Line.ForeColor.RGB = 0
New-Text $s 90 55 'hidden' 16 $false 'Arial' | Out-Null
$s.SlideShowTransition.Hidden = -1

# 5: 空のスライド
$s = $p.Slides.Add(5, 12)

# 6: 透明度と影（画像になる部分ができる）
$s = $p.Slides.Add(6, 12)
$r = $s.Shapes.AddShape(1, 40, 40, 100, 60); $r.Fill.ForeColor.RGB = 0x0000FF; $r.Fill.Transparency = 0.5; $r.Shadow.Visible = -1
$r2 = $s.Shapes.AddShape(9, 110, 60, 80, 60); $r2.Fill.ForeColor.RGB = 0xFF0000; $r2.Fill.Transparency = 0.4

# 7: 白い塗りの図形だけ＋文字（白は数えない）
$s = $p.Slides.Add(7, 12)
$r = $s.Shapes.AddShape(1, 10, 10, 200, 120); $r.Fill.ForeColor.RGB = 0xFFFFFF; $r.Line.Visible = 0
New-Text $s 90 60 'C' 20 | Out-Null

# 8: 縦書き（上向き）の文字がたくさん（ページが回らないことの確認）
$s = $p.Slides.Add(8, 12)
for ($k = 0; $k -lt 5; $k++) {
    $tb = $s.Shapes.AddTextbox(2, 30 + 40 * $k, 20, 24, 120)
    $tb.TextFrame.TextRange.Text = 'Vertical text ' + $k
    $tb.TextFrame.TextRange.Font.Size = 12
}

# 9: グラデーション
$s = $p.Slides.Add(9, 12)
$r = $s.Shapes.AddShape(1, 40, 30, 180, 100); $r.Fill.TwoColorGradient(1, 1); $r.Fill.ForeColor.RGB = 0xFFFFFF; $r.Fill.BackColor.RGB = 0x804000

# 10: 写真（画像）
$s = $p.Slides.Add(10, 12)
$bmp = New-Object System.Drawing.Bitmap(64, 48)
for ($x = 0; $x -lt 64; $x++) { for ($y = 0; $y -lt 48; $y++) { $bmp.SetPixel($x, $y, [System.Drawing.Color]::FromArgb(($x * 4) % 256, ($y * 5) % 256, 128)) } }
$img = Join-Path $work 'photo.png'
$bmp.Save($img, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
$s.Shapes.AddPicture($img, 0, -1, 60, 30, 128, 96) | Out-Null

# 11: 色付きの背景（背景は入れない＝透明になることの確認）
$s = $p.Slides.Add(11, 12)
$s.FollowMasterBackground = 0
$s.Background.Fill.Solid()
$s.Background.Fill.ForeColor.RGB = 0x40C0FF
New-Line $s 40 40 200 120 2 | Out-Null
New-Text $s 150 40 'BG' 16 $false 'Arial' | Out-Null

# 12: グループの中に影のある図形＋スライド番号を表示（グループの中まで調べるか、番号が図に入らないかの確認）
$s = $p.Slides.Add(12, 12)
$g1 = $s.Shapes.AddShape(1, 30, 30, 60, 40); $g1.Fill.ForeColor.RGB = 0x808080; $g1.Name = 'GroupPlain'
$g2 = $s.Shapes.AddShape(1, 100, 30, 60, 40); $g2.Fill.ForeColor.RGB = 0x008000; $g2.Shadow.Visible = -1; $g2.Name = 'GroupShadow'
$grp = $s.Shapes.Range([object[]]@('GroupPlain', 'GroupShadow')).Group(); $grp.Name = 'MyGroup'
$s.HeadersFooters.SlideNumber.Visible = -1

$figs = Join-Path $work 'figs.pptx'
if (Test-Path $figs) { Remove-Item $figs }
$p.SaveAs($figs)
$p.Close()

# ---------- 数式を XML で入れる ----------
$m = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
function New-MathRun([string]$t) { return '<m:r><a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr><m:t>' + $t + '</m:t></m:r>' }
$ctrl = '<m:ctrlPr><a:rPr lang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr></m:ctrlPr>'
$math = '<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>' +
  '<m:sSub><m:sSubPr>' + $ctrl + '</m:sSubPr><m:e>' + (New-MathRun 'V') + '</m:e><m:sub>' + (New-MathRun 'dc') + '</m:sub></m:sSub>' +
  (New-MathRun '=') +
  '<m:f><m:fPr>' + $ctrl + '</m:fPr><m:num>' + (New-MathRun ([string][char]0x03C9 + 'L')) + '</m:num><m:den>' + (New-MathRun 'R') + '</m:den></m:f>' +
  '<m:sSup><m:sSupPr>' + $ctrl + '</m:sSupPr><m:e>' + (New-MathRun 'e') + '</m:e><m:sup>' + (New-MathRun ('-t/' + [char]0x03C4)) + '</m:sup></m:sSup>' +
  '</m:oMath></m:oMathPara>'
$sp = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">' +
  '<p:sp><p:nvSpPr><p:cNvPr id="100" name="Equation 99"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="360000" y="700000"/><a:ext cx="2880000" cy="700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
  '<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a14:m xmlns:m="' + $m + '">' + $math + '</a14:m><a:endParaRPr lang="en-US" sz="2400" dirty="0"/></a:p></p:txBody></p:sp>' +
  '</mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="100" name="Equation 99"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="360000" y="700000"/><a:ext cx="2880000" cy="700000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>(equation)</a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>'

$zip = [System.IO.Compression.ZipFile]::Open($figs, 'Update')
try {
    $entry = $zip.GetEntry('ppt/slides/slide2.xml')
    $sr = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
    $xml = $sr.ReadToEnd(); $sr.Close()
    if ($xml.IndexOf('</p:spTree>') -lt 0) { throw 'slide2.xml の形が想定と違います' }
    $xml = $xml.Replace('</p:spTree>', $sp + '</p:spTree>')
    $entry.Delete()
    $ne = $zip.CreateEntry('ppt/slides/slide2.xml')
    $sw = New-Object IO.StreamWriter($ne.Open(), (New-Object Text.UTF8Encoding($false)))
    $sw.Write($xml); $sw.Close()
} finally { $zip.Dispose() }

# ---------- wide.pptx（16:9、真ん中に小さい図） ----------
$p = $app.Presentations.Add(-1)
$s = $p.Slides.Add(1, 12)
$r = $s.Shapes.AddShape(1, 380, 220, 200, 100); $r.Fill.Visible = 0; $r.Line.Weight = 2; $r.Line.ForeColor.RGB = 0
New-Text $s 440 250 'G(s)' 20 | Out-Null
New-Line $s 300 270 380 270 2 | Out-Null
New-Line $s 580 270 660 270 2 | Out-Null
$wide = Join-Path $work 'wide.pptx'
if (Test-Path $wide) { Remove-Item $wide }
$p.SaveAs($wide)
$p.Close()
$app.Quit()
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
Write-Host "作った: $figs, $wide"
