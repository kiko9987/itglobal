# 서버 PC 자동 로그인 + 로그인 직후 화면 잠금 — 반드시 "관리자 권한" PowerShell 에서 1회 실행 (2026-11-28)
#
# 왜: 서버 프로그램·Caddy·워치독은 윈도우 서비스라 로그인 없이 켜지지만, Redis 가 든 도커 데스크톱은
#     SECOM 계정에 로그인해야 켜진다. 정전·재부팅 뒤 "PC 전원만 눌러 주세요"로 복구되게 하려고.
#
# 사용:  cd 프로젝트폴더  ->  .\setup_autologon.ps1          (비밀번호를 물으면 SECOM 계정 비밀번호 입력, 화면에 안 보임)
# 되돌리기:                   .\setup_autologon.ps1 -Undo
#
# 하는 일
#   1) 자동 로그인: Winlogon AutoAdminLogon=1, DefaultUserName=SECOM.
#      비밀번호는 레지스트리 글자가 아니라 윈도우 LSA 비밀 저장소(DefaultPassword)에 넣는다(Sysinternals Autologon 과 같은 방식).
#      넣기 전에 비밀번호가 맞는지 확인하고, 틀리면 아무것도 바꾸지 않는다.
#   2) 예약 작업 'ITG-로그인시-화면잠금': SECOM 로그인 때마다 바로 화면 잠금.
#      화면이 잠겨도 도커·Redis 는 계속 돈다. 잠금을 풀 때는 평소 비밀번호.

param([switch]$Undo)

$ErrorActionPreference = 'Stop'
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltinRole]::Administrator)
if (-not $isAdmin) {
    Write-Host "⚠️ 관리자 권한이 아닙니다. '관리자 권한으로 실행'한 PowerShell 에서 다시 실행하세요." -ForegroundColor Red
    return
}

$User     = 'SECOM'
$Domain   = $env:COMPUTERNAME
$Winlogon = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon'
$LockTask = 'ITG-로그인시-화면잠금'

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ItgLsaSecret {
    [StructLayout(LayoutKind.Sequential)] struct LSA_UNICODE_STRING { public ushort Length; public ushort MaximumLength; public IntPtr Buffer; }
    [StructLayout(LayoutKind.Sequential)] struct LSA_OBJECT_ATTRIBUTES { public int Length; public IntPtr RootDirectory; public IntPtr ObjectName; public uint Attributes; public IntPtr SecurityDescriptor; public IntPtr SecurityQualityOfService; }
    [DllImport("advapi32.dll")] static extern uint LsaOpenPolicy(IntPtr systemName, ref LSA_OBJECT_ATTRIBUTES attrs, uint access, out IntPtr handle);
    [DllImport("advapi32.dll")] static extern uint LsaStorePrivateData(IntPtr handle, ref LSA_UNICODE_STRING key, ref LSA_UNICODE_STRING data);
    [DllImport("advapi32.dll", EntryPoint = "LsaStorePrivateData")] static extern uint LsaDeletePrivateData(IntPtr handle, ref LSA_UNICODE_STRING key, IntPtr data);
    [DllImport("advapi32.dll")] static extern uint LsaClose(IntPtr handle);
    [DllImport("advapi32.dll")] static extern int LsaNtStatusToWinError(uint status);
    static LSA_UNICODE_STRING Make(string s) {
        LSA_UNICODE_STRING u = new LSA_UNICODE_STRING();
        u.Buffer = Marshal.StringToHGlobalUni(s);
        u.Length = (ushort)(s.Length * 2);
        u.MaximumLength = (ushort)(s.Length * 2 + 2);
        return u;
    }
    // value == null 이면 지움. 반환값 0 = 성공, 그 밖 = 윈도우 오류 번호
    public static int Set(string key, string value) {
        LSA_OBJECT_ATTRIBUTES oa = new LSA_OBJECT_ATTRIBUTES();
        oa.Length = Marshal.SizeOf(typeof(LSA_OBJECT_ATTRIBUTES));
        IntPtr h;
        uint st = LsaOpenPolicy(IntPtr.Zero, ref oa, 0x000F0FFF, out h);
        if (st != 0) return LsaNtStatusToWinError(st);
        LSA_UNICODE_STRING k = Make(key);
        try {
            if (value == null) {
                st = LsaDeletePrivateData(h, ref k, IntPtr.Zero);
            } else {
                LSA_UNICODE_STRING v = Make(value);
                try { st = LsaStorePrivateData(h, ref k, ref v); }
                finally { Marshal.ZeroFreeGlobalAllocUnicode(v.Buffer); }
            }
        } finally { Marshal.FreeHGlobal(k.Buffer); LsaClose(h); }
        return LsaNtStatusToWinError(st);
    }
}
"@

if ($Undo) {
    Set-ItemProperty -Path $Winlogon -Name AutoAdminLogon -Value '0' -Type String
    Remove-ItemProperty -Path $Winlogon -Name DefaultPassword -ErrorAction SilentlyContinue
    $r = [ItgLsaSecret]::Set('DefaultPassword', [NullString]::Value)   # $null 을 그냥 넘기면 PowerShell 이 '' 로 바꿈
    if ($r -ne 0 -and $r -ne 2) { Write-Host "⚠️ 저장해 둔 비밀번호 지우기 오류(윈도우 오류 $r)" -ForegroundColor Yellow }
    Unregister-ScheduledTask -TaskName $LockTask -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host '✅ 자동 로그인을 끄고 화면 잠금 작업을 지웠어요. 다음 부팅부터는 직접 로그인해야 합니다.' -ForegroundColor Green
    return
}

# ── 1) 비밀번호 받기·확인 ─────────────────────────────────────────────
$sec = Read-Host -AsSecureString "SECOM 계정 비밀번호 (화면에 안 보임, 비밀번호가 없으면 그냥 Enter)"
$bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
try {
    $pw = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
} finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }

if ($pw.Length -gt 0) {
    Add-Type -AssemblyName System.DirectoryServices.AccountManagement
    $ctx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext('Machine')
    $ok = $ctx.ValidateCredentials($User, $pw)
    $ctx.Dispose()
    if (-not $ok) {
        $pw = $null
        Write-Host '❌ 비밀번호가 맞지 않아요. 아무것도 바꾸지 않았습니다. 다시 실행해 주세요.' -ForegroundColor Red
        return
    }
} else {
    Write-Host '⚠️ 비밀번호 없이 진행합니다. 이 경우 화면 잠금은 Enter 만 눌러도 풀려서 잠그는 의미가 없어요.' -ForegroundColor Yellow
}

# ── 2) 자동 로그인 ───────────────────────────────────────────────────
$r = [ItgLsaSecret]::Set('DefaultPassword', $pw)
$pw = $null
if ($r -ne 0) {
    Write-Host "❌ 비밀번호를 윈도우 저장소에 넣지 못했어요(윈도우 오류 $r). 아무것도 바꾸지 않았습니다." -ForegroundColor Red
    return
}
Remove-ItemProperty -Path $Winlogon -Name DefaultPassword -ErrorAction SilentlyContinue   # 글자로 남은 옛 값이 있으면 지움
Remove-ItemProperty -Path $Winlogon -Name AutoLogonCount -ErrorAction SilentlyContinue    # 횟수 제한이 있으면 몇 번 뒤 꺼지므로
Set-ItemProperty -Path $Winlogon -Name DefaultUserName   -Value $User   -Type String
Set-ItemProperty -Path $Winlogon -Name DefaultDomainName -Value $Domain -Type String
Set-ItemProperty -Path $Winlogon -Name AutoAdminLogon    -Value '1'     -Type String

# ── 3) 로그인 직후 화면 잠금 ─────────────────────────────────────────
$action    = New-ScheduledTaskAction -Execute 'rundll32.exe' -Argument 'user32.dll,LockWorkStation'
$trigger   = New-ScheduledTaskTrigger -AtLogOn -User "$Domain\$User"
$principal = New-ScheduledTaskPrincipal -UserId "$Domain\$User" -LogonType Interactive -RunLevel Limited
$settings  = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 1)
Register-ScheduledTask -TaskName $LockTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
    -Description 'ITG 서버 PC — 자동 로그인 뒤 바로 화면 잠금 (도커·Redis 는 계속 돎). setup_autologon.ps1 이 만듦' -Force | Out-Null

# ── 확인 ────────────────────────────────────────────────────────────
$w = Get-ItemProperty $Winlogon
$t = Get-ScheduledTask -TaskName $LockTask -ErrorAction SilentlyContinue
Write-Host ''
Write-Host ("자동 로그인: AutoAdminLogon={0}, 사용자={1}\{2}" -f $w.AutoAdminLogon, $w.DefaultDomainName, $w.DefaultUserName)
Write-Host ("화면 잠금 작업: {0}" -f $(if ($t) { $t.State } else { '없음' }))
Write-Host '✅ 설정 끝. 한가한 시간에 재부팅해 보면 로그인 화면 없이 들어갔다가 바로 잠겨야 정상입니다.' -ForegroundColor Green
