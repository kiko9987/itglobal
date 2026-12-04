# socket_monitor.ps1 — 프로세스별 통신 포트(UDP/TCP)·핸들·메모리 기록
#
# 왜: 2026-12-04 세콤 PC 가 CPU 100% 로 멈춤. 직전에 UDP 임시 포트 고갈(Tcpip 4266)과
#     가상 메모리 부족(2004)이 남았고, 4266 은 11-23 부터 이틀마다 반복됐다.
#     재부팅하면 어느 프로그램이 포트를 잡았는지 흔적이 사라지므로 미리 기록해 둔다.
# 어떻게: 예약 작업 'ITG-소켓기록' 이 10분마다 + 4266/4227/2004 이벤트가 뜨는 순간 실행.
#     dashboard/logs/socket_monitor/sockets_YYYY-MM-DD.log 에 한 줄씩. 30일 지난 파일은 지움.
# 설치: .\socket_monitor.ps1 -Install   (지우기: -Uninstall)
param(
    [string]$Reason = 'interval',
    [switch]$Install,
    [switch]$Uninstall
)

$TaskName = 'ITG-소켓기록'

if ($Uninstall) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    "예약 작업 '$TaskName' 을 지웠습니다."
    return
}

if ($Install) {
    $self = $MyInvocation.MyCommand.Path
    $args1 = "--headless powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$self`""
    $actInterval = New-ScheduledTaskAction -Execute 'conhost.exe' -Argument $args1
    $trigInterval = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 10)
    # 포트 고갈·메모리 부족 이벤트가 뜨는 순간 한 번 더 기록 (몇 분짜리 폭주는 10분 간격으로 놓칠 수 있음)
    $cls = Get-CimClass -Namespace ROOT\Microsoft\Windows\TaskScheduler -ClassName MSFT_TaskEventTrigger
    $q = '<QueryList><Query Id="0" Path="System"><Select Path="System">*[System[(EventID=4266 or EventID=4227 or EventID=2004)]]</Select></Query></QueryList>'
    $trigEvent = New-CimInstance -CimClass $cls -ClientOnly -Property @{ Enabled = $true; Subscription = $q }
    $settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 2) `
        -MultipleInstances IgnoreNew -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    Register-ScheduledTask -TaskName $TaskName -Action $actInterval -Trigger @($trigInterval, $trigEvent) `
        -Settings $settings -Description '프로세스별 UDP/TCP·핸들·메모리 기록 (12-04 PC 멈춤 원인 추적)' -Force | Out-Null
    "예약 작업 '$TaskName' 등록: 10분마다 + 포트 고갈/메모리 부족 이벤트 때."
    return
}

$ErrorActionPreference = 'SilentlyContinue'
$dir = Join-Path $PSScriptRoot 'dashboard\logs\socket_monitor'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$now = Get-Date
$file = Join-Path $dir ('sockets_{0:yyyy-MM-dd}.log' -f $now)

# 이벤트로 깨어났으면 그 이벤트를 이유로 적음
if ($Reason -eq 'interval') {
    $ev = Get-WinEvent -FilterHashtable @{ LogName = 'System'; Id = 4266, 4227, 2004; StartTime = $now.AddMinutes(-1) } -MaxEvents 1
    if ($ev) { $Reason = "event$($ev.Id)" }
}

$names = @{}
$procs = Get-Process
foreach ($p in $procs) { $names[[int]$p.Id] = $p.Name }
function Format-Top($items, [int]$n) {
    ($items | Group-Object OwningProcess | Sort-Object Count -Descending | Select-Object -First $n |
        ForEach-Object { '{0}({1})={2}' -f $names[[int]$_.Name], $_.Name, $_.Count }) -join ' '
}

$udp = @(Get-NetUDPEndpoint)
$tcp = @(Get-NetTCPConnection)
$tw = @($tcp | Where-Object { $_.State -eq 'TimeWait' }).Count
$os = Get-CimInstance Win32_OperatingSystem
$mem = Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
$cpu = (Get-CimInstance Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'").PercentProcessorTime
$topCpu = (Get-CimInstance Win32_PerfFormattedData_PerfProc_Process |
    Where-Object { $_.Name -notin '_Total', 'Idle' } | Sort-Object PercentProcessorTime -Descending |
    Select-Object -First 4 | ForEach-Object { '{0}={1}%' -f $_.Name, $_.PercentProcessorTime }) -join ' '
$topHandles = ($procs | Sort-Object HandleCount -Descending | Select-Object -First 4 |
    ForEach-Object { '{0}({1})={2}' -f $_.Name, $_.Id, $_.HandleCount }) -join ' '
$topPriv = ($procs | Sort-Object PrivateMemorySize64 -Descending | Select-Object -First 4 |
    ForEach-Object { '{0}({1})={2}MB' -f $_.Name, $_.Id, [int]($_.PrivateMemorySize64 / 1MB) }) -join ' '

$line = '{0:yyyy-MM-dd HH:mm:ss} [{1}] UDP {2} [{3}] | TCP {4} TW {5} [{6}] | CPU {7}% [{8}] | commit {9:N1}/{10:N1}GB free {11:N1}GB npPool {12}MB | handles [{13}] | priv [{14}]' -f `
    $now, $Reason, $udp.Count, (Format-Top $udp 4), $tcp.Count, $tw, (Format-Top $tcp 4), $cpu, $topCpu,
    (($os.TotalVirtualMemorySize - $os.FreeVirtualMemory) / 1MB), ($os.TotalVirtualMemorySize / 1MB),
    ($os.FreePhysicalMemory / 1MB), [int]($mem.PoolNonpagedBytes / 1MB), $topHandles, $topPriv
Add-Content -Path $file -Value $line -Encoding UTF8

Get-ChildItem $dir -Filter 'sockets_*.log' | Where-Object { $_.LastWriteTime -lt $now.AddDays(-30) } | Remove-Item -Force
