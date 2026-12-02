param([string]$Out,[string]$ProcessName="Xshell")
Add-Type -AssemblyName System.Drawing
Add-Type @"
using System;using System.Runtime.InteropServices;
public class PW{[DllImport("user32.dll")]public static extern bool PrintWindow(IntPtr h,IntPtr dc,uint f);
[DllImport("user32.dll")]public static extern bool GetWindowRect(IntPtr h,out RECT r);
[DllImport("user32.dll")]public static extern bool IsIconic(IntPtr h);
[DllImport("user32.dll")]public static extern bool ShowWindow(IntPtr h,int c);
[DllImport("user32.dll")]public static extern bool SetProcessDPIAware();
[DllImport("user32.dll")]public static extern bool RedrawWindow(IntPtr h,IntPtr r,IntPtr rgn,uint f);
[StructLayout(LayoutKind.Sequential)]public struct RECT{public int L,T,R,B;}}
"@
[PW]::SetProcessDPIAware()|Out-Null
$p=Get-Process -Name $ProcessName -ErrorAction SilentlyContinue|?{$_.MainWindowHandle -ne 0}|select -First 1
if(-not $p){'{"found":false}';exit 0}
$h=$p.MainWindowHandle
if([PW]::IsIconic($h)){[PW]::ShowWindow($h,4)|Out-Null;Start-Sleep -m 600}   # 4=不激活地还原
[PW]::RedrawWindow($h,[IntPtr]::Zero,[IntPtr]::Zero,0x185)|Out-Null;Start-Sleep -m 250
$r=New-Object PW+RECT;[PW]::GetWindowRect($h,[ref]$r)|Out-Null
$w=$r.R-$r.L;$hh=$r.B-$r.T
$bmp=New-Object System.Drawing.Bitmap $w,$hh
$g=[System.Drawing.Graphics]::FromImage($bmp);$dc=$g.GetHdc()
[PW]::PrintWindow($h,$dc,2)|Out-Null
$g.ReleaseHdc($dc);$g.Dispose()
$bmp.Save($Out,[System.Drawing.Imaging.ImageFormat]::Png);$bmp.Dispose()
"{`"found`":true,`"w`":$w,`"h`":$hh}"
