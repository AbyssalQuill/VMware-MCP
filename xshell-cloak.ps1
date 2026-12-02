param([ValidateSet("on","off")][string]$Mode)
Add-Type @"
using System;using System.Runtime.InteropServices;
public class CK{
[DllImport("user32.dll",EntryPoint="GetWindowLongPtrW")]public static extern IntPtr GetL(IntPtr h,int i);
[DllImport("user32.dll",EntryPoint="SetWindowLongPtrW")]public static extern IntPtr SetL(IntPtr h,int i,IntPtr v);
[DllImport("user32.dll")]public static extern bool SetLayeredWindowAttributes(IntPtr h,uint k,byte a,uint f);
[DllImport("user32.dll")]public static extern bool SetWindowPos(IntPtr h,IntPtr after,int x,int y,int w,int hh,uint f);
[DllImport("user32.dll")]public static extern IntPtr GetWindow(IntPtr h,uint c);
[DllImport("user32.dll")]public static extern bool IsWindowVisible(IntPtr h);[DllImport("user32.dll")]public static extern bool IsIconic(IntPtr h);
[DllImport("user32.dll")]public static extern int GetWindowTextLength(IntPtr h);
[DllImport("user32.dll")]public static extern bool ShowWindow(IntPtr h,int c);}
"@
$GWL=-20;$LAYERED=0x80000;$TRANSP=0x20;$NOACT=0x08000000
$p=Get-Process Xshell|?{$_.MainWindowHandle -ne 0}|select -First 1;$h=$p.MainWindowHandle
$st="$env:TEMP\cloak_state.json"
if($Mode -eq "on"){
  # 记录原扩展样式，以及 Xshell 正上方的窗口（还原时放回它后面）
  $ex=[CK]::GetL($h,$GWL).ToInt64();$wasIcon=[CK]::IsIconic($h)
  $above=[IntPtr]::Zero;$w=[CK]::GetWindow($h,3);$n=0
  while($w -ne [IntPtr]::Zero -and $n -lt 80){ if([CK]::IsWindowVisible($w) -and -not [CK]::IsIconic($w) -and [CK]::GetWindowTextLength($w) -gt 0){$above=$w}; $w=[CK]::GetWindow($w,3);$n++}   # 取 z 序最顶的可见窗口不合适，改取紧邻上方
  $w=[CK]::GetWindow($h,3);$near=[IntPtr]::Zero
  while($w -ne [IntPtr]::Zero){ if([CK]::IsWindowVisible($w) -and [CK]::GetWindowTextLength($w) -gt 0){$near=$w;break}; $w=[CK]::GetWindow($w,3)}
  @{ex=$ex;near=$near.ToInt64();icon=[bool]$wasIcon}|ConvertTo-Json|Set-Content $st
  [CK]::SetL($h,$GWL,[IntPtr]($ex -bor $LAYERED -bor $TRANSP -bor $NOACT))|Out-Null
  [CK]::SetLayeredWindowAttributes($h,0,1,2)|Out-Null
  if($wasIcon){[CK]::ShowWindow($h,4)|Out-Null;Start-Sleep -m 800}   # 已透明，再不激活地还原
  [CK]::SetWindowPos($h,[IntPtr]::Zero,0,0,0,0,0x0001 -bor 0x0002 -bor 0x0010)|Out-Null
  "cloaked"
}else{
  $s=Get-Content $st -Raw|ConvertFrom-Json
  [CK]::SetL($h,$GWL,[IntPtr][int64]$s.ex)|Out-Null
  $after=[IntPtr][int64]$s.near
  if($s.icon){[CK]::ShowWindow($h,7)|Out-Null}   # 原本最小化：不激活地重新最小化
  elseif($after -ne [IntPtr]::Zero){[CK]::SetWindowPos($h,$after,0,0,0,0,0x0001 -bor 0x0002 -bor 0x0010 -bor 0x0020)|Out-Null}
  "restored"
}
