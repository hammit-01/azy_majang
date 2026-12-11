# 마장 재고 사이트 외부 주소 (Cloudflare Quick Tunnel, 계정 불필요)
#  - cloudflared tunnel --url http://127.0.0.1:8000
#  - 시작할 때마다 https://xxxx.trycloudflare.com 주소가 새로 정해짐
#  - 현재 주소를 이 폴더의 외부주소.txt 에 기록 (이 PC의 http://localhost:8000 화면 위쪽에도 표시)
#  - cloudflared가 꺼지면 30초 뒤 다시 시작 (그때 주소가 바뀜)
$ErrorActionPreference = 'Stop'
$Cf      = @('C:\Program Files (x86)\cloudflared\cloudflared.exe', 'C:\Program Files\cloudflared\cloudflared.exe') | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $Cf) { $Cf = (Get-Command cloudflared -ErrorAction Stop).Source }
$Dir     = $PSScriptRoot
$UrlFile = Join-Path $Dir '외부주소.txt'
$Log     = Join-Path $Dir '터널.log'
$Hist    = Join-Path $Dir '외부주소_기록.log'

while ($true) {
    if (Test-Path $UrlFile) { Remove-Item $UrlFile -Force }
    if (Test-Path $Log) { Move-Item $Log "$Log.old" -Force }
    $p = Start-Process -FilePath $Cf -ArgumentList 'tunnel', '--no-autoupdate', '--url', 'http://127.0.0.1:8000' `
         -RedirectStandardError $Log -RedirectStandardOutput "$Log.out" -WindowStyle Hidden -PassThru
    $url = $null
    for ($i = 0; $i -lt 120 -and -not $p.HasExited -and -not $url; $i++) {
        Start-Sleep -Seconds 1
        try {
            $m = Select-String -Path $Log -Pattern 'https://[a-z0-9-]+\.trycloudflare\.com' -AllMatches -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($m) { $url = $m.Matches[0].Value }
        } catch {}
    }
    if ($url) {
        [IO.File]::WriteAllText($UrlFile, $url, (New-Object Text.UTF8Encoding $false))
        Add-Content -Path $Hist -Value ('{0} {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $url) -Encoding UTF8
    }
    $p.WaitForExit()
    if (Test-Path $UrlFile) { Remove-Item $UrlFile -Force }
    Add-Content -Path $Hist -Value ('{0} 터널 종료(코드 {1}), 30초 뒤 다시 시작' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $p.ExitCode) -Encoding UTF8
    Start-Sleep -Seconds 30
}
