# 재부팅 뒤 자동 복구 보강 — 반드시 "관리자 권한" PowerShell 에서 1회 실행 (2026-11-28 재부팅 시험 결과)
#
# 사용:  cd 프로젝트폴더  ->  .\fix_boot_order.ps1
#
# 11-28 22:43 재부팅 시험에서 본 것
#   - 자동 로그인·화면 잠금은 정상. 그런데 도커 데스크톱이 로그인 3분 뒤에야 켜져 Redis 가 늦었다.
#   - 워치독이 도커를 재시작하자, ITGFlask 가 com.docker.service 에 '의존'으로 묶여 있어 윈도우가 ITGFlask 까지 꺼 버렸다.
#   - 워치독은 재시작 쿨다운(10분) 동안 기다려 22:56 에야 다시 켰다.
#
# 하는 일
#   1) ITGFlask 의 com.docker.service 의존을 뺀다 — 도커를 재시작해도 서버가 같이 꺼지지 않게.
#      (도커 서비스만으로는 Redis 가 뜨지 않아 의존이 하는 일이 없었다. Redis 가 늦으면 워치독이 앱을 재시작해 맞춘다.)
#   2) 예약 작업 'ITG-로그인시-도커': SECOM 로그인 때 도커 데스크톱을 바로 켬(시작 프로그램은 몇 분 늦게 뜸).
#   3) 고친 watchdog.ps1 을 다시 설치 — 서비스가 '중지' 상태로 1분 넘으면 쿨다운 없이 바로 켬.

$ErrorActionPreference = 'Stop'
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltinRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "⚠️ 관리자 권한이 아닙니다. '관리자 권한으로 실행'한 PowerShell 에서 다시 실행하세요." -ForegroundColor Red
    return
}

$User   = 'SECOM'
$Domain = $env:COMPUTERNAME
$DockerExe = 'C:\Program Files\Docker\Docker\Docker Desktop.exe'
$DockerTask = 'ITG-로그인시-도커'

# ── 1) 의존 빼기 ─────────────────────────────────────────────────
$out = & sc.exe config ITGFlask depend= / 2>&1
$deps = (Get-Service ITGFlask).ServicesDependedOn.Name -join ', '
if ($deps) { Write-Host "❌ ITGFlask 의존이 아직 남아 있어요: $deps / $out" -ForegroundColor Red; return }
Write-Host '1) ITGFlask 의 도커 서비스 의존을 뺐어요.' -ForegroundColor Green

# ── 2) 로그인 때 도커 바로 켜기 ─────────────────────────────────
if (-not (Test-Path $DockerExe)) { Write-Host "❌ 도커 데스크톱 실행 파일이 없어요: $DockerExe" -ForegroundColor Red; return }
$action    = New-ScheduledTaskAction -Execute $DockerExe
$trigger   = New-ScheduledTaskTrigger -AtLogOn -User "$Domain\$User"
$principal = New-ScheduledTaskPrincipal -UserId "$Domain\$User" -LogonType Interactive -RunLevel Limited
# ⚠️ 실행 시간 제한 없음(0) — 11-28 첫 판은 5분 제한이라 5분 뒤 작업 스케줄러가 도커 데스크톱을 강제 종료했다(결과 0x41306).
$settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $DockerTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
    -Description 'ITG 서버 PC — 로그인하자마자 도커 데스크톱(Redis) 켜기. 시작 프로그램보다 빠름. fix_boot_order.ps1 이 만듦' -Force | Out-Null
Write-Host "2) 예약 작업 '$DockerTask' 를 만들었어요." -ForegroundColor Green

# ── 3) 워치독 다시 설치 ─────────────────────────────────────────
Write-Host '3) 워치독 다시 설치...' -ForegroundColor Cyan
& (Join-Path $PSScriptRoot 'install_watchdog.ps1')

Write-Host ''
Write-Host '✅ 끝. 다음 재부팅 때는 로그인 직후 도커가 켜지고, 도커를 재시작해도 서버가 꺼지지 않습니다.' -ForegroundColor Green
