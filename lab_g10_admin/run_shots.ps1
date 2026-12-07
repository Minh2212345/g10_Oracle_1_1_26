$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System;
using System.Text;
using System.Runtime.InteropServices;
public class G10Cap {
  public delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc lpEnumFunc, IntPtr lParam);
  [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
  public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
  public static IntPtr Found;
  public static bool Callback(IntPtr hWnd, IntPtr lParam) {
    if (!IsWindowVisible(hWnd)) return true;
    var sb = new StringBuilder(512);
    GetWindowText(hWnd, sb, 512);
    if (sb.ToString().IndexOf("G10_SQLPLUS", StringComparison.OrdinalIgnoreCase) >= 0) {
      Found = hWnd;
      return false;
    }
    return true;
  }
}
"@
[void][G10Cap]::SetProcessDPIAware()

$shot = "C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\screenshots"
$sqlplus = "C:\app\ducmi\product\26ai\dbhomeFree\bin\sqlplus.exe"
$sqldir = "C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\sql"
New-Item -ItemType Directory -Force -Path $shot | Out-Null

function Find-LabWindow {
  [G10Cap]::Found = [IntPtr]::Zero
  [void][G10Cap]::EnumWindows([G10Cap+EnumProc]{ param($h,$l) [G10Cap]::Callback($h,$l) }, [IntPtr]::Zero)
  return [G10Cap]::Found
}

function Save-Window([IntPtr]$hwnd, [string]$path) {
  [void][G10Cap]::SetWindowPos($hwnd, [IntPtr](-1), 24, 16, 0, 0, 0x0041)
  Start-Sleep -Milliseconds 450
  $rect = New-Object G10Cap+RECT
  [void][G10Cap]::GetWindowRect($hwnd, [ref]$rect)
  $w = $rect.Right - $rect.Left
  $h = $rect.Bottom - $rect.Top
  if ($w -lt 200 -or $h -lt 120) { throw "Cua so qua nho: $w x $h" }
  $bmp = New-Object System.Drawing.Bitmap $w, $h
  $g = [System.Drawing.Graphics]::FromImage($bmp)
  $g.CopyFromScreen($rect.Left, $rect.Top, 0, 0, (New-Object System.Drawing.Size($w, $h)))
  $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
  $g.Dispose()
  $bmp.Dispose()
  [void][G10Cap]::SetWindowPos($hwnd, [IntPtr](-2), 0, 0, 0, 0, 0x0003)
  Write-Host "SAVED $path ($w x $h)"
}

function Invoke-LabStep([string]$name, [string]$connect, [string]$script, [int]$timeoutSec) {
  $flag = Join-Path $shot "$name.flag"
  $png = Join-Path $shot "$name.png"
  $bat = Join-Path $shot "$name.bat"
  Remove-Item $flag -ErrorAction SilentlyContinue
  $invoke = "`"$sqlplus`" -L `"$connect`""
  if ($script) { $invoke += " @$script" }
  @"
@echo off
set ORACLE_SID=FREE
title G10_SQLPLUS
mode con: cols=108 lines=44
$invoke
title G10_SQLPLUS
echo DONE> "$flag"
"@ | Set-Content -Path $bat -Encoding ASCII
  Write-Host "RUN $name"
  $shell = New-Object -ComObject WScript.Shell
  [void]$shell.Run("cmd.exe /c start `"G10_SQLPLUS`" conhost.exe cmd.exe /k `"$bat`"", 1, $false)
  $deadline = (Get-Date).AddSeconds($timeoutSec)
  while (-not (Test-Path $flag)) {
    if ((Get-Date) -gt $deadline) { throw "TIMEOUT $name" }
    Start-Sleep -Milliseconds 400
  }
  Start-Sleep -Milliseconds 700
  $hwnd = Find-LabWindow
  if ($hwnd -eq [IntPtr]::Zero) { throw "Khong thay cua so $name" }
  Save-Window $hwnd $png
  $proc = Get-CimInstance Win32_Process -Filter "Name='cmd.exe'" |
    Where-Object { $_.CommandLine -like "*$name.bat*" }
  foreach ($p in $proc) {
    cmd /c "taskkill /T /F /PID $($p.ProcessId) >nul 2>&1"
  }
  Start-Sleep -Milliseconds 400
}

$steps = @(
  @{ n = "01_trang_thai"; c = "/ as sysdba"; s = "$sqldir\01_trang_thai.sql"; t = 90 },
  @{ n = "31_app_truoc"; c = "/ as sysdba"; s = "$sqldir\31_app_truoc.sql"; t = 90 },
  @{ n = "02_startup_instance"; c = "/ as sysdba"; s = "$sqldir\02_startup_instance.sql"; t = 90 },
  @{ n = "03_tao_pdb"; c = "/ as sysdba"; s = "$sqldir\03_tao_pdb.sql"; t = 180 },
  @{ n = "04_mo_pdb"; c = "/ as sysdba"; s = "$sqldir\04_mo_pdb.sql"; t = 120 },
  @{ n = "05_shutdown_transactional"; c = "/ as sysdba"; s = "$sqldir\05_shutdown_transactional.sql"; t = 120 },
  @{ n = "06_shutdown_immediate"; c = "/ as sysdba"; s = "$sqldir\06_shutdown_immediate.sql"; t = 120 },
  @{ n = "07_shutdown_abort"; c = "/ as sysdba"; s = "$sqldir\07_shutdown_abort.sql"; t = 120 },
  @{ n = "08_read_only"; c = "/ as sysdba"; s = "$sqldir\08_read_only.sql"; t = 120 },
  @{ n = "09_read_only_dml"; c = "/ as sysdba"; s = "$sqldir\09_read_only_dml.sql"; t = 120 },
  @{ n = "10_restricted_on"; c = "/ as sysdba"; s = "$sqldir\10_restricted_on.sql"; t = 120 },
  @{ n = "11_restricted_login"; c = "g10_staff/G10lab_2026@//127.0.0.1:1521/g10_lab"; s = ""; t = 90 },
  @{ n = "12_restricted_off"; c = "/ as sysdba"; s = "$sqldir\12_restricted_off.sql"; t = 120 },
  @{ n = "13_tao_tablespace"; c = "/ as sysdba"; s = "$sqldir\13_tao_tablespace.sql"; t = 90 },
  @{ n = "14_sua_datafile"; c = "/ as sysdba"; s = "$sqldir\14_sua_datafile.sql"; t = 90 },
  @{ n = "15_truy_van_ts"; c = "/ as sysdba"; s = "$sqldir\15_truy_van_ts.sql"; t = 90 },
  @{ n = "15b_auto_rename"; c = "/ as sysdba"; s = "$sqldir\15b_auto_rename.sql"; t = 90 },
  @{ n = "16_tao_ts_move"; c = "/ as sysdba"; s = "$sqldir\16_tao_ts_move.sql"; t = 90 },
  @{ n = "17_chuyen_datafile"; c = "/ as sysdba"; s = "$sqldir\17_chuyen_datafile.sql"; t = 90 },
  @{ n = "18_backup_datafile"; c = "/ as sysdba"; s = "$sqldir\18_backup_datafile.sql"; t = 90 },
  @{ n = "19_mat_datafile"; c = "/ as sysdba"; s = "$sqldir\19_mat_datafile.sql"; t = 90 },
  @{ n = "20_khoi_phuc_datafile"; c = "/ as sysdba"; s = "$sqldir\20_khoi_phuc_datafile.sql"; t = 90 },
  @{ n = "21_xoa_tablespace"; c = "/ as sysdba"; s = "$sqldir\21_xoa_tablespace.sql"; t = 90 },
  @{ n = "22_user_role"; c = "/ as sysdba"; s = "$sqldir\22_user_role.sql"; t = 90 },
  @{ n = "23_owner_tao_bang"; c = "g10_owner/G10lab_2026@//127.0.0.1:1521/g10_lab"; s = "$sqldir\23_owner_tao_bang.sql"; t = 90 },
  @{ n = "24_staff_quyen"; c = "g10_staff/G10lab_2026@//127.0.0.1:1521/g10_lab"; s = "$sqldir\24_staff_quyen.sql"; t = 90 },
  @{ n = "25_revoke"; c = "/ as sysdba"; s = "$sqldir\25_revoke.sql"; t = 90 },
  @{ n = "26_directory"; c = "/ as sysdba"; s = "$sqldir\26_directory.sql"; t = 90 },
  @{ n = "27_expdp"; c = "/ as sysdba"; s = "$sqldir\27_expdp.sql"; t = 300 },
  @{ n = "28_drop_user"; c = "/ as sysdba"; s = "$sqldir\28_drop_user.sql"; t = 90 },
  @{ n = "29_impdp"; c = "/ as sysdba"; s = "$sqldir\29_impdp.sql"; t = 240 },
  @{ n = "30_kiem_tra_import"; c = "g10_owner/G10lab_2026@//127.0.0.1:1521/g10_lab"; s = "$sqldir\30_kiem_tra_import.sql"; t = 90 },
  @{ n = "32_app_sau"; c = "/ as sysdba"; s = "$sqldir\32_app_sau.sql"; t = 90 }
)

$only = $args[0]
foreach ($step in $steps) {
  if ($only -and $step.n -ne $only) { continue }
  Invoke-LabStep $step.n $step.c $step.s $step.t
}
Write-Host "ALL_DONE"
