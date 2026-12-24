# 日本語の文字の試験用のプレゼンテーションを作る（1 枚に 1 つの項目。スライドの名前が項目の名前）
# 使い方: powershell -ExecutionPolicy Bypass -File tests\make_japanese_pptx.ps1 [-Out 出力先]
# 出力: japanese.pptx と、その PC にない書体の一覧（標準出力）
# 利用者がすでに PowerPoint を開いているときは、それを閉じない（自分で作ったものだけを閉じる）
param([string]$Out)
$ErrorActionPreference = 'Stop'
if (-not $Out) { $Out = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) 'work' }
New-Item -ItemType Directory -Force $Out | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, PresentationCore

$cm = 72 / 2.54
$have = @{}
foreach ($f in [Windows.Media.Fonts]::SystemFontFamilies) { foreach ($n in $f.FamilyNames.Values) { $have[$n] = $true } }

$wasRunning = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject PowerPoint.Application
$p = $null
try {
    $p = $app.Presentations.Add(0)
    $p.PageSetup.SlideWidth = 16 * $cm
    $p.PageSetup.SlideHeight = 9 * $cm
    $W = $p.PageSetup.SlideWidth; $H = $p.PageSetup.SlideHeight

    function Add-Page([string]$name) {
        $s = $p.Slides.Add($p.Slides.Count + 1, 12)
        $s.Name = $name
        return $s
    }
    # 書体を決めないとき（$font が空）は、テーマの書体のまま
    function Add-Text($s, [double]$x, [double]$y, [string]$text, [double]$size = 20, [string]$font = '', [int]$orientation = 1, [double]$w = 0, [double]$h = 30) {
        $tb = $s.Shapes.AddTextbox($orientation, $x, $y, $(if ($w) { $w } else { 40 }), $h)
        $tb.TextFrame2.WordWrap = $(if ($w) { -1 } else { 0 })
        $r = $tb.TextFrame2.TextRange
        $r.Text = $text
        if ($font) { $r.Font.Name = $font; $r.Font.NameFarEast = $font; $r.Font.NameAscii = $font }
        $r.Font.Size = $size
        $r.Font.Fill.ForeColor.RGB = 0
        return $tb
    }

    # ---------- 書体ごと（標準、太字、斜体と下線） ----------
    $sample = '日本語の図：誘導モータの電圧 V=100 μs'
    $fonts = @('游ゴシック', '游ゴシック Light', '游ゴシック Medium', '游明朝', '游明朝 Demibold', 'ＭＳ ゴシック', 'ＭＳ 明朝', 'ＭＳ Ｐゴシック', 'ＭＳ Ｐ明朝', 'MS UI Gothic',
        'メイリオ', 'Meiryo UI', 'Yu Gothic UI', 'BIZ UDゴシック', 'BIZ UDPゴシック', 'BIZ UD明朝 Medium', 'BIZ UDP明朝 Medium',
        'UD デジタル 教科書体 N', 'UD デジタル 教科書体 NP', 'UD デジタル 教科書体 NK', 'UD デジタル 教科書体 N-R', 'UD デジタル 教科書体 NP-R', 'UD デジタル 教科書体 NK-R',
        'HGｺﾞｼｯｸE', 'HGｺﾞｼｯｸM', 'HG明朝B', 'HG明朝E', 'HG教科書体', 'HG行書体', 'HG正楷書体-PRO', 'HG丸ｺﾞｼｯｸM-PRO', 'HGP創英角ﾎﾟｯﾌﾟ体', 'HG創英角ｺﾞｼｯｸUB', 'HGS創英ﾌﾟﾚｾﾞﾝｽEB',
        'Noto Sans JP', 'Noto Serif JP', 'Noto Sans CJK JP', '源ノ角ゴシック')
    foreach ($f in @('') + $fonts) {
        if ($f -and -not $have[$f]) { Write-Host "この PC にない（または別の名前の）書体: $f"; if ($f -notmatch '^(游|BIZ|UD)') { continue } }
        $s = Add-Page ('font_' + $(if ($f) { $f } else { 'テーマの書体' }))
        Add-Text $s 20 20 $sample 20 $f | Out-Null
        $t = Add-Text $s 20 70 $sample 20 $f; $t.TextFrame2.TextRange.Font.Bold = -1
        $t = Add-Text $s 20 120 $sample 20 $f; $t.TextFrame2.TextRange.Font.Italic = -1; $t.TextFrame2.TextRange.Font.UnderlineStyle = 2
        Add-Text $s 20 180 $(if ($f) { $f } else { 'テーマの書体' }) 12 $f | Out-Null
    }

    # ---------- 飾りと大きさ ----------
    $s = Add-Page 'deco'
    $t = Add-Text $s 15 10 '赤い字 緑の字 青い字' 20
    $t.TextFrame2.TextRange.Characters(1, 3).Font.Fill.ForeColor.RGB = 0x0000FF
    $t.TextFrame2.TextRange.Characters(5, 3).Font.Fill.ForeColor.RGB = 0x008000
    $t.TextFrame2.TextRange.Characters(9, 3).Font.Fill.ForeColor.RGB = 0xFF0000
    $t = Add-Text $s 15 45 '太字と斜体と取り消し線' 20
    $t.TextFrame2.TextRange.Font.Bold = -1; $t.TextFrame2.TextRange.Font.Italic = -1; $t.TextFrame2.TextRange.Font.Strike = 1
    $t = Add-Text $s 15 80 '二重下線' 20; $t.TextFrame2.TextRange.Font.UnderlineStyle = 3
    $t = Add-Text $s 130 80 '蛍光ペン' 20; try { $t.TextFrame2.TextRange.Font.Highlight.RGB = 0x00FFFF } catch { Write-Host '蛍光ペンは付けられない' }
    Add-Text $s 250 80 '6 pt の小さい字：圧縮機の吐出温度（℃）' 6 | Out-Null
    Add-Text $s 250 95 '6 pt の明朝：圧縮機の吐出温度（℃）' 6 '游明朝' | Out-Null
    Add-Text $s 15 120 '大きい鬱' 60 | Out-Null

    # ---------- 欧文の書体（PowerPoint が PDF に埋め込まないものがある）と、太さを変えられる書体 ----------
    $s = Add-Page 'latin'
    $y = 5
    foreach ($f in 'Times New Roman', 'Arial', 'Courier New', 'Symbol', 'Calibri', 'Cambria', 'Century') {
        $t = Add-Text $s 10 $y ('電圧 Rag QJ 125 & fit, {0} ω' -f $f) 13 $f
        $t.TextFrame2.TextRange.Font.NameFarEast = 'ＭＳ 明朝'
        $t = Add-Text $s 245 $y 'BIag 1' 13 $f; $t.TextFrame2.TextRange.Font.Bold = -1; $t.TextFrame2.TextRange.Font.Italic = -1
        $t = Add-Text $s 315 $y 'Bag 1' 13 $f; $t.TextFrame2.TextRange.Font.Bold = -1
        $t = Add-Text $s 380 $y 'v(t) ag' 13 $f; $t.TextFrame2.TextRange.Font.Italic = -1
        $y += 33
    }
    $s = Add-Page 'variable'
    $y = 5
    foreach ($f in 'Noto Sans JP', 'Noto Sans JP Medium', 'Noto Sans JP Black', 'Noto Serif JP', 'Bahnschrift', 'Bahnschrift Light', 'Segoe UI Variable Text') {
        Add-Text $s 10 $y "図 Ragω $f" 14 $f | Out-Null
        $t = Add-Text $s 270 $y "図 Ragω 太字" 14 $f; $t.TextFrame2.TextRange.Font.Bold = -1
        $y += 33
    }
    # ---------- 字の種類 ----------
    $s = Add-Page 'mixed'
    Add-Text $s 15 15 '角周波数 ω = 2πf、抵抗 R [Ω]、磁束 Φ' 18 | Out-Null
    Add-Text $s 15 50 '半角ｶﾅ：ｺﾝﾌﾟﾚｯｻ ﾋｰﾄﾎﾟﾝﾌﾟ ﾊﾞﾙﾌﾞ｡' 18 | Out-Null
    Add-Text $s 15 85 '全角ＡＢＣ１２３と半角ABC123' 18 'ＭＳ Ｐゴシック' | Out-Null
    $t = Add-Text $s 15 120 '電圧Vと電流iの積（明朝と Times）' 18 'ＭＳ 明朝'; $t.TextFrame2.TextRange.Font.NameAscii = 'Times New Roman'; $t.TextFrame2.TextRange.Font.Name = 'Times New Roman'; $t.TextFrame2.TextRange.Font.NameFarEast = 'ＭＳ 明朝'
    $t = Add-Text $s 15 160 '吐出温度Tdと面積m2とH2O' 20
    $t.TextFrame2.TextRange.Characters(6, 1).Font.Subscript = -1
    $t.TextFrame2.TextRange.Characters(11, 1).Font.Superscript = -1
    $t.TextFrame2.TextRange.Characters(14, 1).Font.Subscript = -1
    $t = Add-Text $s 15 195 '効率圧縮機と体積外部' 20
    $t.TextFrame2.TextRange.Characters(3, 3).Font.Subscript = -1
    $t.TextFrame2.TextRange.Characters(9, 2).Font.Superscript = -1

    $symbols = '①②⑳Ⅲⅳ㈱㈲℃‰→⇒⇔↑×÷±∞∴∫√≒≦' + "`r" + '㎜㎡㎏㍉№℡〒♪〜～ー―…‥「」『』【】〔〕《》※★◎●△▽'
    $s = Add-Page 'symbols'
    $y = 10
    foreach ($f in @('', '游明朝', 'ＭＳ ゴシック', 'メイリオ')) { Add-Text $s 15 $y $symbols 13 $f | Out-Null; $y += 55 }

    # 𠮷 𩸽 𠮟 はサロゲートペア。ヴ・が を「う＋濁点」に分けた書き方と、異体字セレクタ（葛󠄀）も入れる
    $yoshi = [char]::ConvertFromUtf32(0x20BB7); $hokke = [char]::ConvertFromUtf32(0x29E3D); $shikaru = [char]::ConvertFromUtf32(0x20B9F)
    $kanji = "髙橋 﨑 濵 齋藤 渡邉 渡邊 鷗 圖學國櫻 堊淼 ${yoshi}野家 ${hokke} ${shikaru}る"
    $s = Add-Page 'kanji'
    $y = 10
    foreach ($f in @('', '游明朝', 'ＭＳ 明朝', 'メイリオ')) { Add-Text $s 15 $y $kanji 15 $f | Out-Null; $y += 32 }
    Add-Text $s 15 $y 'がぎぱぴヴゎゐゑヰヱヵヶぁぃぅっゃゅょ゛゜ゞヾ々〆〇' 15 | Out-Null; $y += 32
    Add-Text $s 15 $y ('分けた濁点：か' + [char]0x3099 + 'は' + [char]0x309A + 'ウ' + [char]0x3099 + '　異体字：葛' + [char]::ConvertFromUtf32(0xE0100) + '城 辻' + [char]::ConvertFromUtf32(0xE0101)) 15 '游明朝' | Out-Null

    $s = Add-Page 'emoji'
    Add-Text $s 15 20 ('絵文字：' + [char]::ConvertFromUtf32(0x1F600) + [char]::ConvertFromUtf32(0x1F44D) + ' ' + [char]0x2764 + [char]0xFE0F + ' ☺ ☀ ⚡ ♨') 28 | Out-Null
    Add-Text $s 15 90 'この行はふつうの文字' 20 | Out-Null

    # ---------- 向き（6 = 縦書き、1 = 横、2 = 270 度、3 = 90 度、5 = 積み重ね） ----------
    $s = Add-Page 'vertical'
    Add-Text $s 330 15 '縦書きの文字。「かぎ」（括弧）、ー長音ー、図12とABC…' 18 '游明朝' 6 100 220 | Out-Null
    Add-Text $s 200 15 '縦書きゴシック、っゃゅょ「あ」～：＝①' 18 'ＭＳ ゴシック' 6 100 220 | Out-Null
    Add-Text $s 130 15 '縦書きメイリオ。ー（あ）' 18 'メイリオ' 6 60 220 | Out-Null
    Add-Text $s 90 15 '温度（℃）上向き' 18 '' 2 30 160 | Out-Null
    Add-Text $s 50 15 '温度（℃）下向き' 18 '' 3 30 160 | Out-Null
    Add-Text $s 10 15 '積重ね' 18 '' 5 30 160 | Out-Null

    # 縦書きを書体ごとに 1 行ずつ
    $s = Add-Page 'vertical_1line'
    $x = 20
    foreach ($f in @('', '游明朝', 'ＭＳ ゴシック', 'ＭＳ Ｐゴシック', 'ＭＳ 明朝', 'メイリオ', 'BIZ UDPゴシック', 'HG丸ｺﾞｼｯｸM-PRO')) {
        Add-Text $s $x 10 '圧縮機（ー）、「あ」っ。' 14 $f 6 35 230 | Out-Null; $x += 52
    }
    $s = Add-Page 'rotated'
    $x = 20
    foreach ($a in 30, 90, 180, 315) { $t = Add-Text $s $x 100 "回転${a}度の文字" 16; $t.Rotation = $a; $x += 100 }
    $t = Add-Text $s 40 200 '斜体を回転した明朝' 16 '游明朝'; $t.TextFrame2.TextRange.Font.Italic = -1; $t.Rotation = 10
    $t = Add-Text $s 250 180 '左右反転' 16; $t.Flip(0)

    # ---------- 入れ物 ----------
    $s = Add-Page 'shapes'
    $x = 20
    foreach ($k in 1, 5, 9, 4) {
        $r = $s.Shapes.AddShape($k, $x, 30, 95, 70); $r.Fill.ForeColor.RGB = 0xF0D8C0; $r.Line.ForeColor.RGB = 0
        $r.TextFrame2.TextRange.Text = "圧縮機`r凝縮器"; $r.TextFrame2.TextRange.Font.Size = 14; $r.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0; $x += 107
    }
    $r = $s.Shapes.AddShape(1, 20, 130, 180, 80); $r.Fill.ForeColor.RGB = 0x804000; $r.TextFrame2.TextRange.Text = '濃い塗りに白い文字'; $r.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF
    $r = $s.Shapes.AddShape(1, 230, 130, 190, 80); $r.Fill.Visible = 0; $r.Line.ForeColor.RGB = 0; $r.TextFrame2.TextRange.Text = "・箇条書き`r・膨張弁`r・蒸発器"; $r.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0
    $r.TextFrame2.TextRange.ParagraphFormat.Alignment = 1; $r.TextFrame2.TextRange.Font.Size = 14

    $s = Add-Page 'table'
    $tbl = $s.Shapes.AddTable(4, 3, 20, 20, 400, 160).Table
    $cells = @('項目', '記号', '値', '吐出温度', 'Td', '85 ℃', '周波数', 'ｆ', '60 Hz', '効率', 'η', '０．７')
    for ($i = 0; $i -lt 12; $i++) { $c = $tbl.Cell([int][Math]::Floor($i / 3) + 1, $i % 3 + 1).Shape.TextFrame2.TextRange; $c.Text = $cells[$i]; $c.Font.Size = 16 }

    $s = Add-Page 'wordart'
    $t = Add-Text $s 15 10 '輪郭だけ' 48 '游ゴシック'; $t.TextFrame2.TextRange.Font.Bold = -1; $t.TextFrame2.TextRange.Font.Line.Visible = -1; $t.TextFrame2.TextRange.Font.Line.ForeColor.RGB = 0xC00000; $t.TextFrame2.TextRange.Font.Line.Weight = 1; $t.TextFrame2.TextRange.Font.Fill.Visible = 0
    $t = Add-Text $s 230 10 '塗りと線' 48 'ＭＳ 明朝'; $t.TextFrame2.TextRange.Font.Line.Visible = -1; $t.TextFrame2.TextRange.Font.Line.ForeColor.RGB = 0x0000C0; $t.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0x80FFFF
    $t = Add-Text $s 40 120 '変形した文字' 40 '游明朝'; $t.TextFrame2.WarpFormat = 20

    $s = Add-Page 'text_gradient'
    $t = Add-Text $s 15 20 '色の変わる字' 40 '游ゴシック'; $t.TextFrame2.TextRange.Font.Fill.TwoColorGradient(1, 1); $t.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 0x0000FF; $t.TextFrame2.TextRange.Font.Fill.BackColor.RGB = 0xFF0000
    Add-Text $s 15 100 'この行はふつうの文字' 20 | Out-Null

    $s = Add-Page 'text_shadow'
    $t = Add-Text $s 15 20 '影のある字' 40 '游ゴシック'; $t.TextFrame2.TextRange.Font.Shadow.Visible = -1
    Add-Text $s 15 100 'この行はふつうの文字' 20 | Out-Null

    # ---------- 数式（あとで XML を書き換えて入れる） ----------
    $s = Add-Page 'equation'
    Add-Text $s 20 20 '数式の中の日本語：' 16 | Out-Null
    $eqIndex = $s.SlideIndex

    # ---------- 文字の多いスライド（約 900 字） ----------
    $para = '圧縮機から吐き出された高温高圧の冷媒は、凝縮器で周りに熱を渡して液体になり、膨張弁で圧力を下げられ、蒸発器で周りから熱を受け取って気体に戻る。この流れを繰り返すことで、低い温度の側から高い温度の側へ熱を運ぶ。運べる熱の量は、圧縮機の回転の速さで変えられるため、インバータで周波数を変える。'
    $s = Add-Page 'long'
    Add-Text $s 10 5 (($para + "`r") * 6).TrimEnd() 9 '' 1 ($W - 20) 240 | Out-Null
    $s = Add-Page 'long_mincho_vertical'
    Add-Text $s 10 5 (($para + "`r") * 5).TrimEnd() 9 '游明朝' 6 ($W - 20) ($H - 10) | Out-Null

    $file = Join-Path $Out 'japanese.pptx'
    if (Test-Path $file) { Remove-Item $file }
    $p.SaveAs($file)
}
finally {
    if ($p) { $p.Saved = -1; $p.Close() }
    if (-not $wasRunning -and $app.Presentations.Count -eq 0) { $app.Quit() }
    $p = $null; $app = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# ---------- 数式を XML で入れる ----------
function New-MathRun([string]$t, [bool]$normal) {
    return '<m:r>' + $(if ($normal) { '<m:rPr><m:nor/></m:rPr>' } else { '' }) + '<a:rPr lang="ja-JP" altLang="en-US" sz="2400"' + $(if ($normal) { '' } else { ' i="1"' }) + '><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr><m:t>' + $t + '</m:t></m:r>'
}
$ctrl = '<m:ctrlPr><a:rPr lang="ja-JP" altLang="en-US" sz="2400" i="1"><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr></m:ctrlPr>'
$math = '<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>' +
    '<m:sSub><m:sSubPr>' + $ctrl + '</m:sSubPr><m:e>' + (New-MathRun 'V') + '</m:e><m:sub>' + (New-MathRun '直流') + '</m:sub></m:sSub>' + (New-MathRun '=') +
    '<m:f><m:fPr>' + $ctrl + '</m:fPr><m:num>' + (New-MathRun '入力' $true) + '</m:num><m:den>' + (New-MathRun '出力' $true) + '</m:den></m:f>' + (New-MathRun '×効率') + '</m:oMath></m:oMathPara>'
$sp = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">' +
    '<p:sp><p:nvSpPr><p:cNvPr id="100" name="Equation 99"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="360000" y="900000"/><a:ext cx="4500000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a14:m xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' + $math + '</a14:m><a:endParaRPr lang="ja-JP" sz="2400"/></a:p></p:txBody></p:sp>' +
    '</mc:Choice></mc:AlternateContent>'
$zip = [System.IO.Compression.ZipFile]::Open($file, 'Update')
try {
    $name = "ppt/slides/slide$eqIndex.xml"
    $entry = $zip.GetEntry($name)
    $sr = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
    $xml = $sr.ReadToEnd(); $sr.Close()
    if ($xml.IndexOf('</p:spTree>') -lt 0 -or $xml.IndexOf('数式の中の日本語') -lt 0) { throw "$name の形が想定と違います" }
    $xml = $xml.Replace('</p:spTree>', $sp + '</p:spTree>')
    $entry.Delete()
    $sw = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
    $sw.Write($xml); $sw.Close()
} finally { $zip.Dispose() }
Write-Host "作った: $file"
