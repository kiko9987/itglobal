# 슬랙 대기 수신기 설치 (반드시 "관리자 권한" PowerShell 에서, 한 번만)
#
# 사용:  cd 프로젝트폴더 후  ->  .\install_slack_standby.ps1
#
# 하는 일 (2026-11-30 부장님 — 재시작 중 누른 [승인] 이어서 처리):
#   1) tools\slack_standby.py 를 nssm 서비스 ITGSlackStandby 로 등록·시작 (PC 켜지면 자동 시작, 127.0.0.1:5009)
#   2) Caddyfile 의 /slack/* 을 "5000 먼저, 안 받으면 5009" 로 바꾸고 Caddy 설정 다시 읽기
#      (바꾸기 전 Caddyfile.bak-20261130-before-standby 로 백업, 문법 검사가 틀리면 되돌림)
#   다시 실행해도 괜찮다 — 이미 된 단계는 건너뛴다.

$ErrorActionPreference = 'Continue'   # 'Stop' 이면 caddy·nssm 의 stderr 안내가 오류로 멈춤(PS 5.1)
$Root   = Split-Path -Parent $MyInvocation.MyCommand.Path
$Nssm   = 'C:\Users\SECOM\AppData\Local\Microsoft\WinGet\Links\nssm.exe'
$Caddy  = 'C:\Users\SECOM\AppData\Local\Microsoft\WinGet\Links\caddy.exe'
$CaddyF = 'C:\Users\SECOM\caddy\Caddyfile'
$Py     = Join-Path $Root '.venv\Scripts\python.exe'
$Svc    = 'ITGSlackStandby'
$Log    = Join-Path $Root 'dashboard\logs\slack_standby.log'

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { Write-Host "관리자 권한 PowerShell 에서 실행해 주세요." -ForegroundColor Red; return }

Write-Host "== 1) 대기 수신기 서비스 ==" -ForegroundColor Cyan
if (-not (Get-Service $Svc -ErrorAction SilentlyContinue)) {
    & $Nssm install $Svc $Py 'tools\slack_standby.py' | Out-Null
    & $Nssm set $Svc AppDirectory $Root | Out-Null
    & $Nssm set $Svc AppStdout $Log | Out-Null
    & $Nssm set $Svc AppStderr $Log | Out-Null
    & $Nssm set $Svc AppRotateFiles 1 | Out-Null
    & $Nssm set $Svc AppRotateBytes 5242880 | Out-Null
    & $Nssm set $Svc AppEnvironmentExtra 'PYTHONIOENCODING=utf-8' | Out-Null
    & $Nssm set $Svc Start SERVICE_AUTO_START | Out-Null
    & $Nssm set $Svc Description '슬랙 대기 수신기 - ITGFlask 재시작 중 누른 버튼을 받아 둠 (127.0.0.1:5009)' | Out-Null
    Write-Host "   서비스 등록함"
} else { Write-Host "   이미 등록돼 있음" }
Restart-Service $Svc -Force
$ok = $false
for ($i = 0; $i -lt 10; $i++) {
    Start-Sleep -Seconds 1
    try { if ((Invoke-WebRequest -UseBasicParsing 'http://127.0.0.1:5009/standby-health' -TimeoutSec 2).StatusCode -eq 200) { $ok = $true; break } } catch {}
}
if (-not $ok) { Write-Host "   대기 수신기가 뜨지 않았어요 — $Log 확인. Caddy 는 건드리지 않고 멈춥니다." -ForegroundColor Red; return }
Write-Host "   ✅ 대기 수신기 응답 확인 (5009)" -ForegroundColor Green

Write-Host "== 2) Caddy 설정 ==" -ForegroundColor Cyan
$text = [IO.File]::ReadAllText($CaddyF)
if ($text -match 'localhost:5009') {
    Write-Host "   이미 바뀌어 있음"
} else {
    $old = "    handle @slack {`n        reverse_proxy localhost:5000 {`n            header_up X-Real-IP {remote_host}`n            header_up X-Forwarded-Proto {scheme}`n        }`n    }"
    $new = "    # 2026-11-30 재시작 중 슬랙 버튼 받아 두기: 5000 이 안 받으면 대기 수신기(5009, tools/slack_standby.py)로`n" +
           "    handle @slack {`n        reverse_proxy localhost:5000 localhost:5009 {`n            lb_policy first`n" +
           "            lb_try_duration 3s`n            lb_try_interval 250ms`n            fail_duration 3s`n" +
           "            header_up X-Real-IP {remote_host}`n            header_up X-Forwarded-Proto {scheme}`n        }`n    }"
    $norm = $text.Replace("`r`n", "`n")
    if (-not $norm.Contains($old)) { Write-Host "   Caddyfile 의 슬랙 부분이 예상과 달라요 — 바꾸지 않았어요. Claude 에게 알려 주세요." -ForegroundColor Red; return }
    $bak = "$CaddyF.bak-20261130-before-standby"
    Copy-Item $CaddyF $bak -Force
    $utf8 = New-Object System.Text.UTF8Encoding($true)
    [IO.File]::WriteAllText($CaddyF, $norm.Replace($old, $new), $utf8)
    & $Caddy validate --config $CaddyF --adapter caddyfile 2>$null | Out-Null
    if ($LASTEXITCODE -ne 0) {
        Copy-Item $bak $CaddyF -Force
        Write-Host "   새 설정 문법 검사 실패 — 원래대로 되돌렸어요." -ForegroundColor Red; return
    }
    Write-Host "   Caddyfile 바꿈 (백업: $bak)"
}
& $Caddy reload --config $CaddyF --adapter caddyfile 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) { Write-Host "   Caddy 다시 읽기 실패 — Restart-Service Caddy 로 다시 시작해 주세요." -ForegroundColor Yellow }
else { Write-Host "   ✅ Caddy 설정 다시 읽음" -ForegroundColor Green }

Write-Host "`n완료. 이제 ITGFlask 재시작 중 누른 슬랙 버튼은 $Root\instance\slack_standby\inbox 에 받아 두고," -ForegroundColor Green
Write-Host "서버가 켜지면 전자결재 승인은 이어서 처리, 나머지는 '한 번 더 눌러 주세요'로 알려요." -ForegroundColor Green
