param(
  [string]$Text = "",
  [switch]$Enter,
  [switch]$Launch,
  [int]$ClickX = -1,
  [int]$ClickY = -1,
  [switch]$DoubleClick
)
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class KS2 {
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
  [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
}
"@
$p = Get-Process Xshell -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
if (-not $p) { Write-Output '{"ok":false}'; exit 0 }
$h = $p.MainWindowHandle
if ([KS2]::IsIconic($h)) { [KS2]::ShowWindow($h, 9) | Out-Null; Start-Sleep -Milliseconds 400 }
[KS2]::SetForegroundWindow($h) | Out-Null
Start-Sleep -Milliseconds 400

if ($ClickX -ge 0 -and $ClickY -ge 0) {
  $r = New-Object KS2+RECT
  [KS2]::GetWindowRect($h, [ref]$r) | Out-Null
  [KS2]::SetCursorPos($r.Left + $ClickX, $r.Top + $ClickY) | Out-Null
  Start-Sleep -Milliseconds 200
  $times = if ($DoubleClick) { 2 } else { 1 }
  for ($i = 0; $i -lt $times; $i++) {
    [KS2]::mouse_event(0x0002, 0, 0, 0, [UIntPtr]::Zero)
    [KS2]::mouse_event(0x0004, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 80
  }
  Start-Sleep -Milliseconds 500
}

if ($Text) {
  Set-Clipboard -Value $Text
  Start-Sleep -Milliseconds 200
  [KS2]::keybd_event(0x11, 0, 0, [UIntPtr]::Zero)
  [KS2]::keybd_event(0x56, 0, 0, [UIntPtr]::Zero)
  [KS2]::keybd_event(0x56, 0, 2, [UIntPtr]::Zero)
  [KS2]::keybd_event(0x11, 0, 2, [UIntPtr]::Zero)
  Start-Sleep -Milliseconds 400
}
if ($Enter) {
  [KS2]::keybd_event(0x0D, 0, 0, [UIntPtr]::Zero)
  [KS2]::keybd_event(0x0D, 0, 2, [UIntPtr]::Zero)
  Start-Sleep -Milliseconds 300
}
Write-Output ('{"ok":true,"title":"' + ($p.MainWindowTitle -replace '"','\"') + '"}')
