# インストーラと更新の試験で共通の部品。どれも、PPTXEPS_TEST=1 と試験用の場所（フォルダとレジストリの根）で動かすので、
# 本物の環境（%LOCALAPPDATA%\Programs、HKCU の登録）には触らない。
$ErrorActionPreference = 'Stop'
$script:repo = Split-Path -Parent $PSScriptRoot
# 試すものは、ふだんは out。呼ぶ側が -Out で、ほかの出力先（build.ps1 -Out）に替えられる
if (-not $script:Out) { $script:Out = Join-Path $script:repo 'out' }
$script:ng = 0; $script:okCount = 0
function Check($cond, [string]$what) { if ($cond) { $script:okCount++ } else { $script:ng++; Write-Host "NG: $what" } }

$script:regBase = 'Software\pptxeps-test'
$script:hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', 'Registry64')
$script:madeKeys = @()
$script:madeDirs = @()

function Clear-Fault { foreach ($v in 'FAIL', 'KILL', 'BUSY', 'NOVC', 'WAIT', 'URL', 'DELAY', 'VCURL', 'VCRUN') { [Environment]::SetEnvironmentVariable("PPTXEPS_TEST_$v", $null) } }

function Remove-Place([string]$r, [string]$d) {
    if ($r -notlike "$script:regBase\?*") { throw "試験用の場所ではない: $r" }
    $script:hkcu.DeleteSubKeyTree($r, $false)
    if ([IO.Directory]::Exists($d)) {
        # リンクは、先をたどらずにそれだけを先に消す
        Get-ChildItem -LiteralPath $d -Recurse -Force -Attributes ReparsePoint | ForEach-Object { [IO.Directory]::Delete($_.FullName, $false) }
        [IO.Directory]::Delete($d, $true)
    }
}

# 新しい、空の試験用の場所にする。フォルダ名には、パスの扱いで間違えやすい字（日本語、空白、#、%）を入れる
function New-Place([string]$name) {
    $script:reg = "$script:regBase\$name"
    $script:place = Join-Path $script:Work "$name 利用者 #1 %41é"
    Remove-Place $script:reg $script:place
    New-Item -ItemType Directory -Force $script:place | Out-Null
    $script:madeKeys += $script:reg; $script:madeDirs += $script:place
    $env:PPTXEPS_TEST = '1'; $env:PPTXEPS_TEST_ROOT = $script:place; $env:PPTXEPS_TEST_REG = $script:reg
    Clear-Fault
    $script:app = Join-Path $script:place 'Programs\pptxeps'
}

function Remove-AllPlaces {
    for ($i = 0; $i -lt $script:madeKeys.Count; $i++) {
        try { Remove-Place $script:madeKeys[$i] $script:madeDirs[$i] } catch { Write-Host "片付けられない: $($script:madeDirs[$i]) $_" }
    }
    $k = $script:hkcu.OpenSubKey($script:regBase)
    if ($k) { $n = $k.SubKeyCount; $k.Close(); if ($n -eq 0) { $script:hkcu.DeleteSubKey($script:regBase, $false) } }
    foreach ($v in 'PPTXEPS_TEST', 'PPTXEPS_TEST_ROOT', 'PPTXEPS_TEST_REG') { [Environment]::SetEnvironmentVariable($v, $null) }
    Clear-Fault
}

function Get-Reg([string]$path, [string]$name) {
    $k = $script:hkcu.OpenSubKey("$script:reg\$path")
    if (-not $k) { return $null }
    $v = $k.GetValue($name); $k.Close(); $v
}
function Test-Reg([string]$path) { $k = $script:hkcu.OpenSubKey("$script:reg\$path"); if ($k) { $k.Close(); $true } else { $false } }
function Set-Reg([string]$path, [string]$name, $value) {
    $k = $script:hkcu.CreateSubKey("$script:reg\$path")
    if ($value -is [int]) { $k.SetValue($name, $value, 'DWord') } else { $k.SetValue($name, $value) }
    $k.Close()
}

function Get-RegDump([string]$path) {
    $k = $script:hkcu.OpenSubKey($path)
    if (-not $k) { return }
    "[$path]"
    foreach ($n in ($k.GetValueNames() | Sort-Object)) { "  $n = $($k.GetValue($n, $null, 'DoNotExpandEnvironmentNames')) ($($k.GetValueKind($n)))" }
    foreach ($s in ($k.GetSubKeyNames() | Sort-Object)) { Get-RegDump "$path\$s" }
    $k.Close()
}

# 今の状態（レジストリと、データのフォルダ以外のファイル）を、比べられる文にする
function Get-State {
    $data = Join-Path $script:place 'pptxeps'
    # データのフォルダの中は見ない（一時フォルダが、数えている間に消えることがあるため、入口で外す）
    $tops = @(Get-ChildItem -LiteralPath $script:place -Force | Where-Object { $_.FullName -ne $data })
    $files = @($tops) + @($tops | Where-Object { $_.PSIsContainer } | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -Recurse -Force }) | ForEach-Object {
        $what = if ($_.PSIsContainer) { 'dir' } else { "$($_.Length) $((Get-FileHash -LiteralPath $_.FullName).Hash)" }
        $_.FullName.Substring($script:place.Length) + ' ' + $what
    } | Sort-Object
    ((@(Get-RegDump $script:reg) + $files) -join "`n")
}
function Compare-State([string]$a, [string]$b, [string]$what) {
    Check ($a -eq $b) "${what}：元の状態と違う"
    if ($a -ne $b) { Compare-Object ($a -split "`n") ($b -split "`n") | Select-Object -First 12 | ForEach-Object { Write-Host "    $($_.SideIndicator) $($_.InputObject)" } }
}

# 画面の部品を読む準備（UI Automation）。PowerShell から直に使い始めると、ボタンや文の種類を見分ける部品の読み込みに失敗して、
# どれも Pane になることがある（呼び出し元をたどる所で、PowerShell の作る関数に当たるため）。C# の別のスレッドから、先に読み込んでおく
function Initialize-Uia {
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    Add-Type -ReferencedAssemblies UIAutomationClient, UIAutomationTypes -TypeDefinition @"
using System; using System.Reflection; using System.Threading; using System.Windows.Automation;
public static class UiaStart {
  public static string Run() {
    string error = null;
    Thread t = new Thread(() => { try {
      AssemblyName n = typeof(AutomationElement).Assembly.GetName(); n.Name = "UIAutomationClientsideProviders";
      ClientSettings.RegisterClientSideProviderAssembly(n);
    } catch (Exception ex) { error = ex.ToString(); } });
    t.Start(); t.Join(); return error;
  }
}
"@
    $e = [UiaStart]::Run()
    if ($e) { throw "UI Automation の準備に失敗: $e" }
}

function Start-Exe([string]$exe, [string[]]$a) {
    $psi = New-Object Diagnostics.ProcessStartInfo($exe, ($a -join ' '))
    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
    $psi.WorkingDirectory = $env:SystemRoot
    [Diagnostics.Process]::Start($psi)
}
function Invoke-Exe([string]$exe, [string[]]$a, [int]$sec = 180) {
    $p = Start-Exe $exe $a
    if (-not $p.WaitForExit($sec * 1000)) { $p.Kill(); throw "終わらない: $exe $a" }
    $p.ExitCode
}
function Wait-Until([scriptblock]$cond, [int]$sec = 30) {
    $w = [Diagnostics.Stopwatch]::StartNew()
    while ($w.Elapsed.TotalSeconds -lt $sec) { if (& $cond) { return $true }; Start-Sleep -Milliseconds 200 }
    $false
}

# 入ったものが本当に使えるか：登録の値、COM で作れる（64・32 ビット）、起動役からビューアが開いて描ける
function Test-Works([string]$ver, [string]$what, [switch]$quick) {
    $dir = Join-Path $script:app "versions\$ver"
    $dll = Join-Path $dir 'pptxeps.AddIn.dll'
    # 使う側（mscoree.dll）が読む値
    foreach ($c in 'CLSID', 'Wow6432Node\CLSID') {
        $cb = Get-Reg "Software\Classes\$c\{B7E4D2F1-93A6-4C5D-8E27-5F10A9C46D38}\InprocServer32" 'CodeBase'
        Check ($cb -and $cb -eq ("file:///" + $dll.Replace("\", "/"))) "${what}：$c の CodeBase $cb"
    }
    Check ((Get-Reg 'Software\Microsoft\Windows\CurrentVersion\Uninstall\pptxeps' 'DisplayVersion') -eq $ver) "${what}：アプリの一覧の版"
    Check ([IO.File]::Exists((Join-Path $dir 'files.sha256'))) "${what}：版のフォルダ"
    foreach ($f in 'pptXepsViewer.exe', 'pptXepsUninstall.exe') { Check ([IO.File]::Exists((Join-Path $script:app $f))) "${what}：$f" }
    $left = @(Get-ChildItem -LiteralPath $script:app, (Join-Path $script:app 'versions') -Force | Where-Object { $_.Name -like '.*' })
    Check ($left.Count -eq 0) "${what}：途中のものが残っている: $($left.Name)"
    foreach ($b in 'x64', 'x86') {
        $o = & "$script:Out\ccw\CcwTest-$b.exe" empty; $rc = $LASTEXITCODE
        Check ($rc -eq 0 -and ($o -join "`n").Contains($dll)) "${what}：COM（$b）: $($o -join ' / ')"
        if ($quick) { return }
    }
    $eps = Join-Path $script:place '図 a.eps'; $png = Join-Path $script:place 'v.png'
    [IO.File]::WriteAllText($eps, "%!PS-Adobe-3.0 EPSF-3.0`n%%BoundingBox: 0 0 60 40`n%%EndComments`n10 10 30 20 rectfill`nshowpage`n%%EOF`n")
    $env:PPTXEPS_TEST_WAIT = '1'
    $rc = Invoke-Exe (Join-Path $script:app 'pptXepsViewer.exe') @('--snapshot', "`"$eps`"", "`"$png`"", 'fit', '500', '400')
    $env:PPTXEPS_TEST_WAIT = $null
    Check ($rc -eq 0 -and [IO.File]::Exists($png)) "${what}：起動役からビューアで描ける（$rc）"
    [IO.File]::Delete($eps); [IO.File]::Delete($png)
}
