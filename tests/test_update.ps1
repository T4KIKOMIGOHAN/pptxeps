# 自動更新と、Setup が Microsoft の部品を取って入れる流れの試験。この PC の中（127.0.0.1）に試験サーバーを立て、
# 試験用の鍵で署名した更新を取らせる。外へは通信しない。Microsoft のインストーラは実行せず、実行のかわりに記録だけをする組み立てを使う。
# Setup の画面が何度か出る（試験がボタンを押すので、触らない）。
# 使い方: build.ps1 -Tests のあとで  tests\test_update.ps1 -Work <リポジトリの外のフォルダ> [-Out 組み立ての出力先]
#   試験用の組み立て（1.0.0、1.0.1、1.0.2）と鍵は、Work の中に作る。-Reuse なら、前に作ったものを使う
param([Parameter(Mandatory = $true)][string]$Work, [switch]$Reuse, [string]$Out)
. (Join-Path $PSScriptRoot 'setup_lib.ps1')
$ErrorActionPreference = 'Stop'
$Work = [IO.Path]::GetFullPath($Work)
$keys = Join-Path $Work 'keys'; $pub = Join-Path $Work 'pub'

if (-not $Reuse) {
    foreach ($d in $keys, $pub, (Join-Path $Work 'otherpub')) { if (Test-Path $d) { Remove-Item $d -Recurse -Force } }
    foreach ($n in 'main', 'spare') { & "$repo\tools\new_key.ps1" -Name $n -PrivateDir $keys -PublicDir $pub }
    & "$repo\tools\new_key.ps1" -Name other -PrivateDir $keys -PublicDir (Join-Path $Work 'otherpub')
    foreach ($v in '1.0.0', '1.0.1', '1.0.2') { & "$repo\build.ps1" -Version $v -Out (Join-Path $Work "b$v") -Keys $pub -TestUpdate | Out-Null }
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -TypeDefinition @'
using System; using System.Collections.Generic; using System.IO; using System.Net; using System.Net.Sockets; using System.Text; using System.Threading;
public class Reply { public byte[] Body; public int CutAt = -1; public int SlowMs; public string Redirect; public bool NoLength; public bool Reset; public ManualResetEvent Hold; }
public class TestServer {
  readonly TcpListener l = new TcpListener(IPAddress.Loopback, 0);
  public readonly Dictionary<string, Reply> Files = new Dictionary<string, Reply>();
  public readonly List<string> Requests = new List<string>();
  volatile bool stop;
  public int Port { get { return ((IPEndPoint)l.LocalEndpoint).Port; } }
  public void Start() { l.Start(); new Thread(Loop) { IsBackground = true }.Start(); }
  public void Stop() { stop = true; l.Stop(); }
  void Loop() { while (!stop) { TcpClient c; try { c = l.AcceptTcpClient(); } catch (Exception) { return; } new Thread(() => { try { Serve(c); } catch (Exception) { } finally { c.Close(); } }) { IsBackground = true }.Start(); } }
  void Serve(TcpClient c) {
    NetworkStream s = c.GetStream(); StringBuilder sb = new StringBuilder(); int b;
    while ((b = s.ReadByte()) >= 0) { sb.Append((char)b); if (sb.Length > 3 && sb.ToString(sb.Length - 4, 4) == "\r\n\r\n") break; }
    string req = sb.ToString(); lock (Requests) Requests.Add(req);
    string path = req.Split(' ')[1]; Reply r; lock (Files) Files.TryGetValue(path, out r);
    if (r == null) { Head(s, "HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n"); return; }
    if (r.Redirect != null) { Head(s, "HTTP/1.1 302 Found\r\nLocation: " + r.Redirect + "\r\nContent-Length: 0\r\nConnection: close\r\n\r\n"); return; }
    Head(s, "HTTP/1.1 200 OK\r\n" + (r.NoLength ? "" : "Content-Length: " + r.Body.Length + "\r\n") + "Connection: close\r\n\r\n");
    int n = r.CutAt >= 0 ? r.CutAt : r.Body.Length;
    for (int i = 0; i < n; ) { int k = Math.Min(65536, n - i); s.Write(r.Body, i, k); i += k; if (r.SlowMs > 0) Thread.Sleep(r.SlowMs); }
    s.Flush();
    if (r.Reset) { Thread.Sleep(300); c.LingerState = new LingerOption(true, 0); c.Close(); }
  }
  static void Head(Stream s, string h) { byte[] b = Encoding.ASCII.GetBytes(h); s.Write(b, 0, b.Length); }
}
'@
$server = New-Object TestServer
$server.Start()
$url = "http://127.0.0.1:$($server.Port)/"
$set = 'Software\pptxeps'
$latin = [Text.Encoding]::GetEncoding(28591)

function New-Reply([byte[]]$body) { $r = New-Object Reply; $r.Body = $body; $r }
function Get-Zip([string]$v) { [IO.File]::ReadAllBytes((Join-Path $Work "b$v\dist\pptxeps-$v.zip")) }
# zip の中身を署名した update.txt のバイト列にする
function Get-Info([byte[]]$zip, [string]$v, [string]$key = 'main') {
    $d = Join-Path $Work 'sign'; New-Item -ItemType Directory -Force $d | Out-Null
    $z = Join-Path $d "pptxeps-$v.zip"; [IO.File]::WriteAllBytes($z, $zip)
    & "$repo\tools\sign_update.ps1" -Zip $z -PrivateKey (Join-Path $keys "$key.private.xml") -Out (Join-Path $d 'update.txt') 6>$null | Out-Null
    , [IO.File]::ReadAllBytes((Join-Path $d 'update.txt'))
}
# サーバーに版 $v を置く
function Publish([string]$v, [byte[]]$zip = (Get-Zip $v), [byte[]]$info = (Get-Info $zip $v)) {
    $server.Files.Clear(); $server.Requests.Clear()
    $server.Files['/latest/update.txt'] = New-Reply $info
    $server.Files["/v$v/pptxeps-$v.zip"] = New-Reply $zip
}
function Install-Base([string]$name, [string]$v = '1.0.0') {
    New-Place $name
    $rc = Invoke-Exe (Join-Path $Work "b$v\dist\pptXeps-Setup-$v.exe") '/quiet'
    if ($rc -ne 0) { throw "元の版を入れられない: $rc" }
    $env:PPTXEPS_TEST_URL = $url
}
function Get-Updater([string]$v = '1.0.0') { Join-Path $app "versions\$v\pptXepsUpdate.exe" }
function Invoke-Update([string]$v = '1.0.0') { Invoke-Exe (Get-Updater $v) '--auto' }
function Get-LogText { [IO.File]::ReadAllText((Join-Path $place 'pptxeps\log.txt')) }
# 失敗する更新：終了コードは 0（黙って終わる）、入っているものは変わらない、記録に理由が出る、一時ファイルが残らない
function Test-Refused([string]$what, [string]$reason, [bool]$checked = $true, [string]$v = '1.0.0') {
    $hkcu.DeleteSubKeyTree("$reg\$set", $false)
    $before = Get-State; $len = (Get-LogText).Length
    Check ((Invoke-Update $v) -eq 0) "${what}：黙って終わる"
    $new = (Get-LogText).Substring($len)
    Check ($new.Contains($reason)) "${what}：理由「$reason」が記録にない: $new"
    Check (($null -ne (Get-Reg $set 'LastUpdateCheck')) -eq $checked) "${what}：確認した時刻の記録"
    $hkcu.DeleteSubKeyTree("$reg\$set", $false)
    Compare-State $before (Get-State) $what
    $tmp = Join-Path $place 'pptxeps\tmp'
    Check (-not [IO.Directory]::Exists($tmp) -or [IO.Directory]::GetFileSystemEntries($tmp).Length -eq 0) "${what}：一時ファイルが残った"
}
# zip を作り直す（$edit は、名前 → バイト列の表を書き換える。$list が真なら files.sha256 を中身に合わせて作り直す）
function New-Zip([string]$v, [scriptblock]$edit, [bool]$list = $true, [string]$listVersion = $v) {
    $ms = New-Object IO.MemoryStream(, (Get-Zip $v)); $za = New-Object IO.Compression.ZipArchive($ms)
    $e = [ordered]@{}
    foreach ($x in $za.Entries) { $m = New-Object IO.MemoryStream; $s = $x.Open(); $s.CopyTo($m); $s.Dispose(); $e[$x.FullName] = $m.ToArray() }
    $za.Dispose()
    & $edit $e
    if ($list) {
        $h = [Security.Cryptography.SHA256]::Create(); $t = "# pptxeps $listVersion`n"
        foreach ($k in @($e.Keys)) { if ($k -ne 'files.sha256') { $t += [BitConverter]::ToString($h.ComputeHash($e[$k])).Replace('-', '').ToLowerInvariant() + "  $k`n" } }
        $e['files.sha256'] = [Text.Encoding]::UTF8.GetBytes($t)
    }
    $o = New-Object IO.MemoryStream; $zo = New-Object IO.Compression.ZipArchive($o, [IO.Compression.ZipArchiveMode]::Create, $true)
    foreach ($k in $e.Keys) { $s = $zo.CreateEntry($k, 'Fastest').Open(); $s.Write($e[$k], 0, $e[$k].Length); $s.Dispose() }
    $zo.Dispose()
    , $o.ToArray()
}

# ===== Setup の画面を動かす =====
Initialize-Uia
function Get-Elements($w, [string]$type) {
    $c = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::$type)
    @($w.FindAll('Descendants', $c))
}
function Open-Setup {
    $p = Start-Exe (Join-Path $Work 'b1.0.0\dist\pptXeps-Setup-1.0.0.exe') @()
    $c = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, $p.Id)
    $script:win = $null
    if (-not (Wait-Until { $script:win = [Windows.Automation.AutomationElement]::RootElement.FindFirst('Children', $c); $script:win })) { $p.Kill(); throw 'Setup の画面が出ない' }
    $p
}
# ページが替わる途中で読むと、もうない部品に当たることがあるので、それは飛ばす
function Get-PageText { (@(try { Get-Elements $script:win 'Text' } catch { }) | ForEach-Object { try { $_.Current.Name } catch { } }) -join "`n" }
# ボタンが出るのを待って押す
function Press([string]$name, [string]$what) {
    $script:button = $null
    $ok = Wait-Until { $script:button = Get-Elements $script:win 'Button' | Where-Object { try { $_.Current.Name -eq $name -and $_.Current.IsEnabled } catch { $false } } | Select-Object -First 1; $script:button } 90
    Check $ok "${what}：ボタン「$name」が出ない"
    if ($ok) { $script:button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke() }
}
function Test-Page([string]$text, [string]$what) { Check (Wait-Until { (Get-PageText).Contains($text) } 90) "${what}：画面に「$text」が出ない: $(Get-PageText)" }
# 最初のページから「インストール」までを進む
function Step-ToInstall([string]$what) { Press '次へ(N) >' $what; Test-Page 'AGPL' $what; Press '次へ(N) >' $what; Press 'インストール(I)' $what }
# 完了のページでは、PowerPoint を開くチェックを外す。途中のページの「キャンセル」では、中止してよいかの確認に「はい」と答える
function Close-Setup($p, [string]$button, [int]$code, [string]$what) {
    if ($button -eq '完了(F)') {
        foreach ($c in Get-Elements $script:win 'CheckBox') { $c.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle(); Check ($c.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Current.ToggleState -eq 'Off') "${what}：チェックが外れない" }
    }
    Press $button $what
    if ($button -eq 'キャンセル') { Test-Page '中止しますか' $what; Press 'はい(Y)' $what }
    if (-not $p.WaitForExit(20000)) { $p.Kill(); Check $false "${what}：Setup が終わらない" } else { Check ($p.ExitCode -eq $code) "${what}：終了コード $($p.ExitCode)" }
    $tmp = Join-Path $place 'pptxeps\tmp'
    Check (-not [IO.Directory]::Exists($tmp) -or [IO.Directory]::GetFileSystemEntries($tmp).Length -eq 0) "${what}：取ったファイルが残った"
}
$question = 'Microsoft の部品（Visual C++ ランタイム）がありません。Microsoft の公式の場所からダウンロードして、インストールしますか？ 管理者の確認が 1 回出ます。'
# Microsoft の部品がない、新しい場所。$run は、実行のかわりの記録が返す終了コード
function New-VcPlace([string]$name, [string]$run) {
    New-Place $name
    $server.Files.Clear(); $server.Requests.Clear()
    $server.Files['/vc'] = New-Reply $msExe
    $env:PPTXEPS_TEST_NOVC = '1'; $env:PPTXEPS_TEST_VCURL = $url + 'vc'; $env:PPTXEPS_TEST_VCRUN = $run
}
function Get-VcRun { $f = Join-Path $place 'vcrun.txt'; if ([IO.File]::Exists($f)) { [IO.File]::ReadAllText($f).Trim() } }

$ps = @()
try {
    Write-Host '--- Microsoft の部品がないときの Setup'
    # 本物の代わりに、Windows に入っている、Microsoft の署名つきの exe を取らせる（実行はしない）
    $msFile = Get-ChildItem "$env:SystemRoot\System32" -Filter *.exe | Where-Object { $_.Length -gt 100KB -and $_.Length -lt 5MB } | Where-Object {
        try { [Security.Cryptography.X509Certificates.X509Certificate]::CreateFromSignedFile($_.FullName).Subject.Contains('O=Microsoft Corporation') } catch { $false } } | Select-Object -First 1
    $msExe = [IO.File]::ReadAllBytes($msFile.FullName)
    $msSha = (Get-FileHash -LiteralPath $msFile.FullName).Hash.ToLowerInvariant()

    New-VcPlace 'vcyes' '0'
    $server.Files['/vc'].Redirect = '/real/vc'; $server.Files['/real/vc'] = New-Reply $msExe
    $ps += $p = Open-Setup; Step-ToInstall 'はい'; Test-Page $question 'はい'
    Check ($server.Requests.Count -eq 0) '聞く前には取りに行かない'
    Press 'はい(Y)' 'はい'; Test-Page 'セットアップの完了' 'はい'
    Check (-not (Get-PageText).Contains('再起動')) '終了コード 0 なら、再起動の話はしない'
    Close-Setup $p '完了(F)' 0 'はい'
    Test-Works '1.0.0' 'はい' -quick
    $run = @("$(Get-VcRun)" -split '\|')
    Check ($run.Count -eq 4 -and $run[1] -eq '/install /quiet /norestart' -and $run[2] -eq $msSha) "取ったものを、決まった引数で 1 回だけ実行する: $run"
    Check ($run[0].StartsWith((Join-Path $place 'pptxeps\tmp\vc-'))) "自分のフォルダに置く: $($run[0])"
    Check ($run[3] -eq 'locked') '実行している間、書き換え・移動・削除ができない'
    $req = $server.Requests -join "`n"
    Check ($server.Requests.Count -eq 2 -and $req.Contains('User-Agent: pptXeps/1.0.0')) "通信は、転送を入れて 2 回だけ: $($server.Requests.Count)"
    foreach ($w in $env:USERNAME, $env:COMPUTERNAME, 'Cookie', 'Referer') { Check ($req.IndexOf($w, [StringComparison]::OrdinalIgnoreCase) -lt 0) '余計なことを送らない（Microsoft の部品）' }

    New-VcPlace 'vcrestart' '3010'
    $ps += $p = Open-Setup; Step-ToInstall '3010'; Press 'はい(Y)' '3010'; Test-Page 'セットアップの完了' '3010'
    Check ((Get-PageText).Contains('Windows を再起動してください')) '3010：最後に、再起動が要ることを伝える'
    Close-Setup $p '完了(F)' 0 '3010'
    Test-Works '1.0.0' '3010' -quick

    # 入れられなかったとき：理由と案内が出て、何も変わらない
    foreach ($c in @('1223', '管理者の確認が取り消された'), @('1603', '終了コード 1603'), @('0:still', '部品が見つかりません'), @('3010:still', '再起動してから')) {
        New-VcPlace 'vcfail' $c[0]; $before = Get-State; $what = "実行 $($c[0])"
        $ps += $p = Open-Setup; Step-ToInstall $what; Press 'はい(Y)' $what; Test-Page $c[1] $what
        Check ((Get-PageText).Contains('https://aka.ms/vs/17/release/vc_redist.x64.exe')) "${what}：案内に戻る"
        Press '再試行(R)' $what; Test-Page $question "${what}：再試行"
        Press 'いいえ(N)' $what
        Close-Setup $p 'キャンセル' 4 $what
        Check (@("$(Get-VcRun)" -split "`n").Count -eq 1) "${what}：実行は 1 回だけ"
        [IO.File]::Delete((Join-Path $place 'vcrun.txt'))
        Compare-State $before (Get-State) $what
    }

    # 名前だけ Microsoft をまねた、自分で作った証明書の署名
    $rsa = New-Object Security.Cryptography.RSACryptoServiceProvider(2048)
    $cr = New-Object Security.Cryptography.X509Certificates.CertificateRequest('CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US', $rsa, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $oids = New-Object Security.Cryptography.OidCollection; [void]$oids.Add((New-Object Security.Cryptography.Oid('1.3.6.1.5.5.7.3.3')))
    $cr.CertificateExtensions.Add((New-Object Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension($oids, $false)))
    $cert = $cr.CreateSelfSigned([DateTimeOffset]::Now.AddDays(-1), [DateTimeOffset]::Now.AddDays(1))
    $fake = Join-Path $Work 'fake.exe'; [IO.File]::Copy("$Out\CoreTests.exe", $fake, $true)
    [void](Set-AuthenticodeSignature -LiteralPath $fake -Certificate $cert -HashAlgorithm SHA256)
    Check ((Get-AuthenticodeSignature -LiteralPath $fake).SignerCertificate.Subject -match 'O=Microsoft Corporation') 'にせの署名を作れた'
    $fakeExe = [IO.File]::ReadAllBytes($fake); [IO.File]::Delete($fake); $cert.Dispose(); $rsa.Dispose()

    # 署名が合わない・取れないとき：実行しない。1 つの画面で「再試行」を繰り返す
    $bad = [byte[]]$msExe.Clone(); $bad[$bad.Length / 2] = $bad[$bad.Length / 2] -bxor 1
    $noSign = 'Microsoft の正しい署名がなかった'; $noGet = '公式の場所から取れませんでした'
    New-VcPlace 'vcrefuse' '0'; $before = Get-State
    $cases = @(
        @('1 バイトの改ざん', $noSign, { $server.Files['/vc'].Body = $bad }),
        @('署名なし', $noSign, { $server.Files['/vc'].Body = [IO.File]::ReadAllBytes("$Out\CoreTests.exe") }),
        @('にせの Microsoft', $noSign, { $server.Files['/vc'].Body = $fakeExe }),
        @('別のページ', $noSign, { $server.Files['/vc'].Body = [Text.Encoding]::ASCII.GetBytes('<html></html>') }),
        @('途中で切れる', $noGet, { $server.Files['/vc'].CutAt = 50000 }),
        @('途中で切れる（長さを言わない）', $noSign, { $server.Files['/vc'].CutAt = 50000; $server.Files['/vc'].NoLength = $true }),
        @('途中で、相手が接続を切る', $noGet, { $server.Files['/vc'].CutAt = 50000; $server.Files['/vc'].Reset = $true }),
        @('大きすぎる', $noGet, { $server.Files['/vc'].Body = New-Object byte[] (101MB) }),
        @('大きすぎる（長さを言わない）', $noGet, { $server.Files['/vc'].Body = New-Object byte[] (101MB); $server.Files['/vc'].NoLength = $true }),
        @('ない', $noGet, { $server.Files.Clear() }),
        @('ほかの場所への転送', $noGet, { $server.Files['/vc'].Redirect = "http://localhost:$($server.Port)/other" }),
        @('終わらない転送', $noGet, { $server.Files['/vc'].Redirect = '/vc' }))
    $ps += $p = Open-Setup; Step-ToInstall '受け付けない'
    foreach ($c in $cases) {
        $server.Files.Clear(); $server.Requests.Clear(); $server.Files['/vc'] = New-Reply $msExe
        & $c[2]
        Press 'はい(Y)' $c[0]; Test-Page $c[1] $c[0]
        Check ($server.Requests.Count -ge 1 -and @($server.Requests | Where-Object { $_ -match '/other' }).Count -eq 0) "$($c[0])：取りに行った先"
        Check ($null -eq (Get-VcRun)) "$($c[0])：実行しない"
        $tmp = Join-Path $place 'pptxeps\tmp'
        Check ([IO.Directory]::GetFileSystemEntries($tmp).Length -eq 0) "$($c[0])：取ったものを消す"
        Press '再試行(R)' $c[0]
    }
    Test-Page $question '受け付けない'; $server.Requests.Clear()
    Press 'いいえ(N)' 'いいえ'; Test-Page '（足りないもの：' 'いいえ'
    Check ((Get-PageText).Contains('から取って入れてから') -and $server.Requests.Count -eq 0) 'いいえ：これまでと同じ案内で、通信しない'
    Close-Setup $p 'キャンセル' 4 'いいえ'
    Compare-State $before (Get-State) '受け付けないものと「いいえ」'

    New-VcPlace 'vcquiet' '0'; $before = Get-State
    Check ((Invoke-Exe (Join-Path $Work 'b1.0.0\dist\pptXeps-Setup-1.0.0.exe') '/quiet') -eq 4) '/quiet：終了コード 4'
    Check ($server.Requests.Count -eq 0 -and $null -eq (Get-VcRun)) '/quiet：取りに行かない'
    Compare-State $before (Get-State) '/quiet'
    Clear-Fault

    Write-Host '--- 正しい更新'
    Install-Base 'good'
    Set-Reg 'Software\Microsoft\Office\PowerPoint\Addins\pptxeps.Connect' 'LoadBehavior' 2
    Publish '1.0.1'
    Check ((Invoke-Update) -eq 0) '更新する'
    Test-Works '1.0.1' '更新のあと'
    Check ((Get-Reg 'Software\Microsoft\Office\PowerPoint\Addins\pptxeps.Connect' 'LoadBehavior') -eq 2) '切ってあるアドインを、更新で勝手に入れない'
    Check ($server.Requests.Count -eq 2) "通信は 2 回だけ: $($server.Requests.Count)"
    $req = $server.Requests -join "`n"
    Check ($req.Contains('User-Agent: pptXeps/1.0.0')) 'User-Agent は名前と版'
    foreach ($w in $env:USERNAME, $env:COMPUTERNAME, 'Cookie', 'Referer') { Check ($req.IndexOf($w, [StringComparison]::OrdinalIgnoreCase) -lt 0) '余計なことを送らない' }
    # 前の版のフォルダのものが、そのまま動く（開いたままの PowerPoint とビューア）
    Check ((Invoke-Exe (Get-Updater) '--selftest') -eq 0) '前の版のフォルダのものも動く'
    $server.Requests.Clear()
    Check ((Invoke-Update) -eq 0 -and (Invoke-Update '1.0.1') -eq 0 -and $server.Requests.Count -eq 0) '切り替えたあとの前の版と、24 時間以内の確認は、通信しない'

    Write-Host '--- 次の更新と、古い版の片付け'
    Publish '1.0.2'
    Set-Reg $set 'LastUpdateCheck' ([DateTime]::UtcNow.AddHours(-25).ToString('o'))
    # 1.0.0 のファイルを使っている人がいる間は、1.0.0 を消さない
    $held = [IO.File]::Open((Join-Path $app 'versions\1.0.0\pptXepsViewer.exe'), 'Open', 'Read', 'Read')
    Check ((Invoke-Update '1.0.1') -eq 0) '1.0.2 に更新する'
    Test-Works '1.0.2' '2 回目の更新'
    Check ([IO.File]::Exists((Join-Path $app 'versions\1.0.0\gs\bin\gsdll64.dll'))) '使用中の版は、1 つも欠けずに残る'
    $held.Dispose()
    Check ((Invoke-Exe (Join-Path $Work 'b1.0.2\dist\pptXeps-Setup-1.0.2.exe') '/quiet') -eq 0) '入れ直す'
    Check (((Get-ChildItem -LiteralPath (Join-Path $app 'versions')).Name -join ',') -eq '1.0.1,1.0.2') '今の版と 1 つ前だけが残る'

    Write-Host '--- 確認しない場面'
    Install-Base 'skip'; Publish '1.0.1'
    Set-Reg $set 'AutoUpdate' '0'
    Check ((Invoke-Update) -eq 0 -and $server.Requests.Count -eq 0) '切ってあれば通信しない'
    Set-Reg $set 'AutoUpdate' '1'
    Set-Reg $set 'LastUpdateCheck' ([DateTime]::UtcNow.AddHours(-23).ToString('o'))
    Check ((Invoke-Update) -eq 0 -and $server.Requests.Count -eq 0) '24 時間以内は通信しない'
    Set-Reg $set 'LastUpdateCheck' ([DateTime]::UtcNow.AddDays(400).ToString('o'))
    Check ((Invoke-Update) -eq 0) '未来の記録は無視する'
    Test-Works '1.0.1' '未来の記録' -quick

    Write-Host '--- 受け付けない情報'
    Install-Base 'refuse'
    $zip = Get-Zip '1.0.1'; $info = Get-Info $zip '1.0.1'
    $text = $latin.GetString($info)
    Publish '1.0.1' $zip $latin.GetBytes($text.Replace('version=1.0.1', 'version=1.0.2')); Test-Refused '本文の改ざん' '署名が合わない'
    Publish '1.0.1' $zip $latin.GetBytes($text + "x=1`n"); Test-Refused '本文に足す' '署名が合わない'
    Publish '1.0.1' $zip $latin.GetBytes($(if ($text[0] -eq 'A') { 'B' } else { 'A' }) + $text.Substring(1)); Test-Refused '署名の改ざん' '署名が合わない'
    Publish '1.0.1' $zip $latin.GetBytes($text.Substring($text.IndexOf("`n") + 1)); Test-Refused '署名なし' '署名の形がおかしい'
    Publish '1.0.1' $zip $latin.GetBytes('<html><body>ログインしてください</body></html>'); Test-Refused '別のページ' '形がおかしい'
    Publish '1.0.1' $zip (New-Object byte[] 100000); Test-Refused '大きすぎる情報' '大きすぎる'
    Publish '1.0.1' $zip (Get-Info $zip '1.0.1' 'other'); Test-Refused '別の鍵' '署名が合わない'
    Publish '1.0.0' (Get-Zip '1.0.0'); Test-Refused '同じ版' '更新はない'
    Publish '0.9.9' $zip; Test-Refused '古い版（署名は正しい）' '更新はない'
    $server.Files.Clear(); Test-Refused '配っていない' '更新を確認できなかった'
    $bad = [byte[]]$zip.Clone(); $bad[$bad.Length / 2] = $bad[$bad.Length / 2] -bxor 1
    Publish '1.0.1' $bad $info; Test-Refused 'zip の改ざん' 'zip の sha256 が違う'
    Publish '1.0.1' ($zip + [byte[]](1, 2, 3)) $info; Test-Refused 'zip が大きい' '大きさが違う'
    $server.Files['/v1.0.1/pptxeps-1.0.1.zip'].NoLength = $true; Test-Refused 'zip が大きい（長さを言わない）' '大きすぎる'
    Set-Reg $set 'HighestVersion' '1.0.5'; Publish '1.0.1'
    $b = Get-State; Check ((Invoke-Update) -eq 0) 'もっと新しい版を入れたことがある'; Test-Works '1.0.0' 'もっと新しい版を入れたことがある' -quick
    Set-Reg $set 'HighestVersion' '1.0.0'

    Write-Host '--- 途中で切れる、つながらない'
    Publish '1.0.1'; $server.Files['/latest/update.txt'].CutAt = 200; Test-Refused '情報の途中で切れる' '更新' $false
    Publish '1.0.1'; $server.Files['/v1.0.1/pptxeps-1.0.1.zip'].CutAt = 5000000; Test-Refused 'zip の途中で切れる' '更新' $false
    $server.Files['/v1.0.1/pptxeps-1.0.1.zip'].NoLength = $true; Test-Refused 'zip の途中で切れる（長さを言わない）' '途中で切れた' $false
    Publish '1.0.1'; $r = $server.Files['/v1.0.1/pptxeps-1.0.1.zip']; $r.CutAt = 5000000; $r.Reset = $true; Test-Refused 'zip の途中で、相手が接続を切る' '途中で切れた' $false
    $env:PPTXEPS_TEST_URL = 'http://127.0.0.1:1/'; Test-Refused 'オフライン' '更新を確認できなかった' $false
    $env:PPTXEPS_TEST_URL = $url

    Write-Host '--- 一時的な原因の失敗は、何回あっても、その版をあきらめない'
    Install-Base 'transient'; Publish '1.0.1'
    $r = $server.Files['/v1.0.1/pptxeps-1.0.1.zip']; $r.CutAt = 5000000; $r.Reset = $true
    foreach ($i in 1..4) { Set-Reg $set 'LastUpdateCheck' ''; Check ((Invoke-Update) -eq 0) "切断 $i 回目" }
    Check (@($server.Requests | Where-Object { $_ -match '\.zip' }).Count -eq 4) '4 回とも取りに行く'
    Check ($null -eq (Get-Reg $set 'UpdateFailures')) '切断は数えない'
    $env:PPTXEPS_TEST_NOVC = '1'; $env:PPTXEPS_TEST_VCURL = $url + 'vc'; $env:PPTXEPS_TEST_VCRUN = '0'; $server.Files['/vc'] = New-Reply $msExe; $server.Requests.Clear()
    foreach ($i in 1..4) { Set-Reg $set 'LastUpdateCheck' ''; Check ((Invoke-Update) -eq 0) "必要なものがない $i 回目" }
    foreach ($v in 'NOVC', 'VCURL', 'VCRUN') { [Environment]::SetEnvironmentVariable("PPTXEPS_TEST_$v", $null) }
    Check ($server.Requests.Count -eq 4 -and @($server.Requests | Where-Object { $_ -notmatch '^GET /latest/update\.txt ' }).Count -eq 0 -and $null -eq (Get-VcRun)) '自動更新は、Microsoft の部品を取りに行かない'
    Check ((Get-LogText).Contains('更新を入れられなかった') -and $null -eq (Get-Reg $set 'UpdateFailures')) '必要なものがないのは数えない'
    $r.CutAt = -1; $r.Reset = $false; Set-Reg $set 'LastUpdateCheck' ''
    Check ((Invoke-Update) -eq 0) '直ったあとの更新'
    Test-Works '1.0.1' '一時的な原因が直ったあと' -quick
    Install-Base 'refuse2'

    Write-Host '--- 署名は正しいが、中身がおかしい zip'
    $evil = [Text.Encoding]::ASCII.GetBytes('evil')
    foreach ($n in '../evil.txt', '..\evil.txt', 'gs/../../evil.txt', '/evil.txt', 'C:/evil.txt', 'a.txt:stream', 'gs//evil.txt', 'nul.txt', 'evil.txt.', './evil.txt', '日本.txt') {
        Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e[$n] = $evil }); Test-Refused "名前 $n" '一覧がおかしい'
        Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e[$n] = $evil } $false); Test-Refused "一覧にない名前 $n" '一覧にないもの'
    }
    Check (@(Get-ChildItem -LiteralPath $Work -Recurse -Filter 'evil*').Count -eq 0) '外に書いていない'
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e.Remove('gs/COPYING') } $false); Test-Refused '足りない' '入っていない'
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e.Remove('pptxeps.AddIn.dll') }); Test-Refused '必要なものがない' '足りない'
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e['LICENSE.txt'] = $evil } $false); Test-Refused '中身が一覧と違う' 'sha256 が違う'
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) } $true '1.0.2'); Test-Refused '中の版が違う' '中の版が違う'
    Publish '1.0.1' ([byte[]](1..200)); Test-Refused 'zip ではない' '配布物が壊れています'
    # 一覧も署名も正しいが、動かない版（自己試験で見つかる）
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) $e['pptxeps.AddIn.dll'] = $evil }); Test-Refused '動かないアドイン' '動きませんでした'
    Publish '1.0.1' (New-Zip '1.0.1' { param($e) $d = [byte[]]$e['gs/bin/gsdll64.dll'].Clone(); for ($i = 4096; $i -lt 12000000; $i += 7) { $d[$i] = 0xCC }; $e['gs/bin/gsdll64.dll'] = $d }); Test-Refused '動かない Ghostscript' '動きませんでした'
    # 何度やっても入らない版は、3 回であきらめて、もう落とさない
    foreach ($i in 1..4) { Set-Reg $set 'LastUpdateCheck' ''; $server.Requests.Clear(); [void](Invoke-Update) }
    Check ($server.Requests.Count -eq 1) "4 回目は情報を読むだけ: $($server.Requests.Count)"
    Test-Works '1.0.0' '受け付けなかったあと'

    Write-Host '--- 予備の鍵、転送'
    Install-Base 'spare'; Publish '1.0.1' $zip (Get-Info $zip '1.0.1' 'spare')
    $server.Files['/v1.0.1/pptxeps-1.0.1.zip'].Redirect = $url + 'store/abc'; $server.Files['/store/abc'] = New-Reply $zip
    Check ((Invoke-Update) -eq 0) '予備の鍵で更新する'
    Test-Works '1.0.1' '予備の鍵' -quick

    $steps = 'extracting', 'extracted', 'beforeselftest', 'selftest', 'renamed', 'launcher', 'com32', 'com64', 'assoc', 'uninstallkey', 'shortcut', 'addin'
    Write-Host '--- 入れる途中の失敗（元に戻る）と、強制終了（前の版か新しい版のどちらかで動き、次の起動で終わる）'
    Install-Base 'fault'; Publish '1.0.1'
    foreach ($f in $steps) { $env:PPTXEPS_TEST_FAIL = $f; Test-Refused "失敗 $f" '試験用の失敗' $false; $env:PPTXEPS_TEST_FAIL = $null }
    foreach ($f in $steps) {
        Install-Base 'killed'; Publish '1.0.1'
        $env:PPTXEPS_TEST_KILL = $f
        Check ((Invoke-Update) -ne 0) "${f}：強制終了した"
        $env:PPTXEPS_TEST_KILL = $null
        $now = if ('com64', 'assoc', 'uninstallkey', 'shortcut', 'addin' -contains $f) { '1.0.1' } else { '1.0.0' }
        $o = & "$Out\ccw\CcwTest-x64.exe" empty; Check ($LASTEXITCODE -eq 0 -and ($o -join '').Contains("versions\$now\")) "${f}：強制終了のすぐあとも、アドインは $now で動く: $o"
        $o = & "$Out\ccw\CcwTest-x86.exe" empty; Check ($LASTEXITCODE -eq 0) "${f}：32 ビット版でも動く: $o"
        Check ((Invoke-Update $now) -eq 0) "${f}：次の起動"
        Set-Reg $set 'LastUpdateCheck' ''
        Check ((Invoke-Update $now) -eq 0) "${f}：その次の起動"
        Test-Works '1.0.1' "強制終了 $f" -quick
    }

    Write-Host '--- 32 ビット用の登録だけを書いたところで強制終了（32 ビット版の Office では、新しい版の更新が動く）'
    Install-Base 'bit32'; Publish '1.0.1'
    $env:PPTXEPS_TEST_KILL = 'com32'
    Check ((Invoke-Update) -ne 0) '強制終了した'
    $env:PPTXEPS_TEST_KILL = $null
    $o = & "$Out\ccw\CcwTest-x86.exe" empty; Check ($LASTEXITCODE -eq 0 -and ($o -join '').Contains('versions\1.0.1\')) "32 ビット版の Office では 1.0.1 が動く: $o"
    $o = & "$Out\ccw\CcwTest-x64.exe" empty; Check ($LASTEXITCODE -eq 0 -and ($o -join '').Contains('versions\1.0.0\')) "64 ビット版の Office では 1.0.0 が動く: $o"
    $server.Requests.Clear(); Set-Reg $set 'AutoUpdate' '0'
    Check ((Invoke-Update '1.0.1') -eq 0) '次の起動（1.0.1 の更新）'
    Test-Works '1.0.1' '両方の登録がそろう'
    Check ($server.Requests.Count -eq 0) '自動更新を切っていても、通信せずにそろえる'
    Set-Reg $set 'AutoUpdate' '1'; Set-Reg $set 'LastUpdateCheck' ''
    Publish '1.0.2'
    Check ((Invoke-Update '1.0.1') -eq 0) 'その次の更新'
    Test-Works '1.0.2' 'その次の更新' -quick

    Write-Host '--- 同時に起動する'
    Install-Base 'both'; Publish '1.0.1'
    $ps = 1..4 | ForEach-Object { Start-Exe (Get-Updater) '--auto' }
    foreach ($p in $ps) { Check ($p.WaitForExit(120000) -and $p.ExitCode -eq 0) '4 つ同時：どれも黙って終わる' }
    Check (@($server.Requests | Where-Object { $_ -match '\.zip' }).Count -eq 1) '落とすのは 1 つだけ'
    Test-Works '1.0.1' '4 つ同時' -quick

    Write-Host '--- 更新の途中で、Setup を動かす・外す'
    Install-Base 'setup'; Publish '1.0.1'; $server.Files['/v1.0.1/pptxeps-1.0.1.zip'].SlowMs = 100
    $p = Start-Exe (Get-Updater) '--auto'
    Check (Wait-Until { $server.Requests.Count -ge 2 }) 'ダウンロードが始まる'
    Check ((Invoke-Exe (Join-Path $Work 'b1.0.0\dist\pptXeps-Setup-1.0.0.exe') '/quiet') -eq 0) '途中で Setup'
    Check ($p.WaitForExit(20000) -and $p.ExitCode -eq 0) '更新はやめる'
    Test-Works '1.0.0' '途中で Setup' -quick
    Set-Reg $set 'LastUpdateCheck' ''; $server.Requests.Clear()
    $p = Start-Exe (Get-Updater) '--auto'
    Check (Wait-Until { $server.Requests.Count -ge 2 }) 'ダウンロードが始まる（2）'
    Check ((Invoke-Exe (Join-Path $app 'pptXepsUninstall.exe') '/quiet') -eq 0) '途中で外す'
    Check ($p.WaitForExit(20000)) '更新は終わる'
    Check (Wait-Until { -not [IO.Directory]::Exists($app) }) '外れる'
    Start-Sleep 3
    Check (-not [IO.Directory]::Exists($app) -and -not (Test-Reg 'Software\Classes\CLSID\{B7E4D2F1-93A6-4C5D-8E27-5F10A9C46D38}')) '外したあとに、更新が入れ直さない'

    Write-Host '--- 移行のやり直し'
    Install-Base 'mig'; Publish '1.0.0' (Get-Zip '1.0.0')
    Set-Reg 'Software\SlideEps' 'FrameMode' 'Figure'; Set-Reg 'Software\Microsoft\Office\PowerPoint\Addins\SlideEps.Connect' 'LoadBehavior' 3
    Set-Reg $set 'AutoUpdate' '0'
    Check ((Invoke-Update) -eq 0) '次の起動'
    Check (-not (Test-Reg 'Software\SlideEps') -and (Get-Reg $set 'FrameMode') -eq 'Figure') '自動更新を切っていても、移行の残りは終わらせる'
}
finally {
    foreach ($p in $ps) { if ($p -is [Diagnostics.Process] -and -not $p.HasExited) { $p.Kill() } } # 途中で止まったときに、開いたままの Setup を閉じる
    $server.Stop()
    if (-not $env:PPTXEPS_KEEP) { Remove-AllPlaces }
    $s = Join-Path $Work 'sign'; if (Test-Path $s) { Remove-Item $s -Recurse -Force }
}
Write-Host "OK $okCount / NG $ng"
exit $ng
