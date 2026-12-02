param(
  [string]$Out = "$env:TEMP\window-shot.png",
  [string]$ProcessName = "Xshell"
)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System;
using System.Runtime.InteropServices;
public class WCap {
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int c);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
}
"@
# 不开 DPI 感知时，125%/150% 缩放下窗口坐标会被缩放，截出来区域不对
[WCap]::SetProcessDPIAware() | Out-Null
function Emit($o) { Write-Output ($o | ConvertTo-Json -Compress) }
$p = Get-Process -Name $ProcessName -ErrorAction SilentlyContinue |
     Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
if (-not $p) { Emit @{ found = $false }; exit 0 }
$h = $p.MainWindowHandle
if ([WCap]::IsIconic($h)) { [WCap]::ShowWindow($h, 9) | Out-Null; Start-Sleep -Milliseconds 350 }
[WCap]::SetForegroundWindow($h) | Out-Null
Start-Sleep -Milliseconds 450
$r = New-Object WCap+RECT
[WCap]::GetWindowRect($h, [ref]$r) | Out-Null
$w = $r.Right - $r.Left
$hh = $r.Bottom - $r.Top
if ($w -lt 50 -or $hh -lt 50) { Emit @{ found = $false }; exit 0 }
$bmp = New-Object System.Drawing.Bitmap $w, $hh
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.CopyFromScreen($r.Left, $r.Top, 0, 0, $bmp.Size)
$dir = Split-Path -Parent $Out
if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
$bmp.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
Emit @{ found = $true; pid = $p.Id; title = $p.MainWindowTitle; file = $Out; width = $w; height = $hh }
