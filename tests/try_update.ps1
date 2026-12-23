# 自動更新を、実際の PowerPoint で確かめる準備をする。試験用の 0.9.0 と 0.9.1 を作り、この PC の中だけの試験サーバーを動かす。
# 使い方: tests\try_update.ps1 -Work <リポジトリの外のフォルダ>    （止めるときは Ctrl＋C）
#   tests\test_update.ps1 と違い、あなたが Setup を動かすと、ふだんの場所に本当に入る。
#   終わったら、ふつうの Setup（1.0.0 以降）を上から入れれば、試験用の作りは残らない。
param([Parameter(Mandatory = $true)][string]$Work, [int]$Port = 18080)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$Work = [IO.Path]::GetFullPath($Work)
if (($Work + '\').StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'リポジトリの外のフォルダを指定してください。' }
$www = Join-Path $Work 'www'; $info = Join-Path $www 'latest\update.txt'
if (-not (Test-Path $info)) {
    & "$root\tools\new_key.ps1" -Name test -PrivateDir "$Work\key" -PublicDir "$Work\pub"
    foreach ($v in '0.9.0', '0.9.1') { & "$root\build.ps1" -Version $v -Out "$Work\b$v" -Keys "$Work\pub" -TestUpdate }
    New-Item -ItemType Directory -Force "$www\latest", "$www\v0.9.1" | Out-Null
    Copy-Item "$Work\b0.9.1\dist\pptxeps-0.9.1.zip" "$www\v0.9.1"
    & "$root\tools\sign_update.ps1" -Zip "$www\v0.9.1\pptxeps-0.9.1.zip" -PrivateKey "$Work\key\test.private.xml" -Out $info
}
$files = @{ '/latest/update.txt' = $info; '/v0.9.1/pptxeps-0.9.1.zip' = "$www\v0.9.1\pptxeps-0.9.1.zip" }

$l = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, $Port)
$l.Start()
Write-Host @"

試験サーバーを動かしています（http://127.0.0.1:$Port/）。この窓は開いたままにして、別の PowerShell で次を行ってください。
  1. PowerPoint を閉じて、  & '$Work\b0.9.0\dist\pptXeps-Setup-0.9.0.exe'
  2. `$env:PPTXEPS_TEST_URL = 'http://127.0.0.1:$Port/'; Start-Process POWERPNT
  3. この窓に「GET /v0.9.1/…」が出てから少し待ち、PowerPoint を閉じて、もう一度 2 を行う
"@
try {
    while ($true) {
        while (-not $l.Pending()) { Start-Sleep -Milliseconds 100 }
        $c = $l.AcceptTcpClient()
        try {
            $c.ReceiveTimeout = 5000; $s = $c.GetStream()
            $r = New-Object IO.StreamReader($s, [Text.Encoding]::ASCII)
            $first = $r.ReadLine(); while ($r.ReadLine()) { }
            $path = "$first".Split(' ')[1]
            Write-Host ('{0:HH:mm:ss}  GET {1}' -f (Get-Date), $path)
            $body = [byte[]]@(); $status = '404 Not Found'
            if ($path -and $files.ContainsKey($path)) { $body = [IO.File]::ReadAllBytes($files[$path]); $status = '200 OK' }
            $h = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 $status`r`nContent-Length: $($body.Length)`r`nConnection: close`r`n`r`n")
            $s.Write($h, 0, $h.Length); $s.Write($body, 0, $body.Length); $s.Flush()
        }
        catch { Write-Host "  $_" }
        finally { $c.Close() }
    }
}
finally { $l.Stop() }
