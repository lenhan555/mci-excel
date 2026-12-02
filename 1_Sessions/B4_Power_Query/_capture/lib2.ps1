Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
public static class MX { [DllImport("user32.dll")] public static extern bool SetCursorPos(int x,int y);
 [DllImport("user32.dll")] public static extern void mouse_event(uint f,uint dx,uint dy,uint d,UIntPtr e); }
'@ -ErrorAction SilentlyContinue
function Click([int]$x,[int]$y){ [void][MX]::SetCursorPos($x,$y); Start-Sleep -Milliseconds 150; [MX]::mouse_event(2,0,0,0,[UIntPtr]::Zero); Start-Sleep -Milliseconds 60; [MX]::mouse_event(4,0,0,0,[UIntPtr]::Zero); Start-Sleep -Milliseconds 700 }
function Park(){ [void][MX]::SetCursorPos(1500,1000) }
