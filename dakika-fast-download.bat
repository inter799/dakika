@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$src = [System.IO.File]::ReadAllText('%~f0', [System.Text.Encoding]::UTF8); $m = '#===PS==='; $i = $src.LastIndexOf($m); & ([ScriptBlock]::Create($src.Substring($i + $m.Length)))"
set "RC=%ERRORLEVEL%"
if not defined DAKIKA_NOPAUSE pause
exit /b %RC%
#===PS===
$ErrorActionPreference = 'Stop'
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch { }

$Url    = 'https://github.com/inter799/dakika/releases/download/v1.2.1/dakika.exe'
$Size   = [int64]42281309
$Sha256 = '4e3302742a53611a09017c790a709f0e84a0b973c8447edb7c0a8da26d1b57e1'
$Parts  = 16
$Out    = Join-Path (Get-Location).Path 'dakika.exe'
$Chunk  = [int64][math]::Ceiling($Size / $Parts)

Write-Host ''
Write-Host "  dakika v1.2.1 快速下载（约 40.3 MB，$Parts 个并发连接分块）"
Write-Host "  保存到: $Out"
Write-Host ''

Add-Type -AssemblyName System.Net.Http
$client = New-Object System.Net.Http.HttpClient
$client.Timeout = [TimeSpan]::FromMinutes(15)
$clock = [System.Diagnostics.Stopwatch]::StartNew()

$starts = @()
$ends   = @()
$tasks  = @()
for ($i = 0; $i -lt $Parts; $i++) {
    $s = [int64]($i * $Chunk)
    $e = [math]::Min($Size - 1, $s + $Chunk - 1)
    $starts += $s
    $ends   += $e
    $req = New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::Get, $Url)
    $req.Headers.Range = New-Object System.Net.Http.Headers.RangeHeaderValue($s, $e)
    $tasks += $client.SendAsync($req)
}

$lastDone = -1
while ($true) {
    $done = 0
    foreach ($t in $tasks) { if ($t.IsCompleted) { $done++ } }
    if ($done -ne $lastDone) {
        $lastDone = $done
        $pct = [int]($done * 100 / $Parts)
        Write-Host ("  进度: {0}%  (已完成分块 {1}/{2})" -f $pct, $done, $Parts)
    }
    if ($done -ge $Parts) { break }
    Start-Sleep -Milliseconds 800
}

$buffers = New-Object 'object[]' $Parts
for ($i = 0; $i -lt $Parts; $i++) {
    $expLen = $ends[$i] - $starts[$i] + 1
    $data = $null
    for ($try = 1; $try -le 3 -and $null -eq $data; $try++) {
        try {
            $t = $tasks[$i]
            if ($t.IsCompleted -and -not $t.IsFaulted -and -not $t.IsCanceled) {
                $resp = $t.Result
                if ($resp.IsSuccessStatusCode) {
                    $bytes = $resp.Content.ReadAsByteArrayAsync().Result
                    if ($bytes.Length -eq $expLen) { $data = $bytes; break }
                }
            }
        } catch { }
        if ($null -eq $data) {
            try {
                $req = New-Object System.Net.Http.HttpRequestMessage([System.Net.Http.HttpMethod]::Get, $Url)
                $req.Headers.Range = New-Object System.Net.Http.Headers.RangeHeaderValue($starts[$i], $ends[$i])
                $resp = $client.SendAsync($req).Result
                if ($resp.IsSuccessStatusCode) {
                    $bytes = $resp.Content.ReadAsByteArrayAsync().Result
                    if ($bytes.Length -eq $expLen) { $data = $bytes }
                }
            } catch { }
        }
    }
    if ($null -eq $data) {
        Write-Host "[失败] 分块 $($i + 1)/$Parts 下载失败，请检查网络后重新运行本脚本。"
        exit 1
    }
    $buffers[$i] = $data
}

Write-Host ''
Write-Host '  分块下载完成，正在合并...'
$fs = [System.IO.File]::Create($Out)
try {
    foreach ($b in $buffers) { $fs.Write($b, 0, $b.Length) }
} finally { $fs.Close() }

$fi = Get-Item -LiteralPath $Out
if ($fi.Length -ne $Size) {
    Write-Host "[失败] 文件大小不符: $($fi.Length) / $Size 字节"
    exit 1
}
Write-Host '  正在校验 SHA-256...'
$actual = (Get-FileHash -LiteralPath $Out -Algorithm SHA256).Hash.ToLower()
if ($actual -ne $Sha256) {
    Write-Host "[失败] SHA-256 校验不通过: $actual"
    exit 1
}
$sec = [math]::Max(1, [int]$clock.Elapsed.TotalSeconds)
$kbps = [math]::Round($Size / 1024 / $sec, 1)
Write-Host ''
Write-Host "  [成功] 下载完成并通过校验（耗时 $sec 秒，平均 $kbps KB/s）"
Write-Host "  文件: $Out"
Write-Host "  SHA-256: $actual"
Write-Host '  双击 dakika.exe 即可运行（首次运行若出现 SmartScreen 提示，点「更多信息 - 仍要运行」）。'
Write-Host ''
exit 0
