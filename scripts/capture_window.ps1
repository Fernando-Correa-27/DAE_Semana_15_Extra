param(
    [Parameter(Mandatory = $true)][string]$ProcessId,
    [Parameter(Mandatory = $true)][string]$OutFile,
    [int]$X = 40,
    [int]$Y = 40,
    [int]$Width = 1200,
    [int]$Height = 760
)

Add-Type @"
using System;
using System.Runtime.InteropServices;
public class Win32Cap {
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr hWnd, int X, int Y, int nWidth, int nHeight, bool bRepaint);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }
}
"@
Add-Type -AssemblyName System.Drawing

$proc = Get-Process -Id $ProcessId
$handle = $proc.MainWindowHandle
if ($handle -eq 0) { throw "Process $ProcessId has no main window" }
[Win32Cap]::ShowWindow($handle, 9) | Out-Null
[Win32Cap]::SetWindowPos($handle, [IntPtr](-1), $X, $Y, $Width, $Height, 0x0040) | Out-Null
[Win32Cap]::SetForegroundWindow($handle) | Out-Null
Start-Sleep -Milliseconds 800
[Win32Cap]::MoveWindow($handle, $X, $Y, $Width, $Height, $true) | Out-Null
Start-Sleep -Milliseconds 800

$rect = New-Object Win32Cap+RECT
[Win32Cap]::GetWindowRect($handle, [ref]$rect) | Out-Null
$w = $rect.Right - $rect.Left
$h = $rect.Bottom - $rect.Top
$bmp = New-Object System.Drawing.Bitmap $w, $h
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.CopyFromScreen($rect.Left, $rect.Top, 0, 0, $bmp.Size)
$dir = Split-Path -Parent $OutFile
if ($dir) { New-Item -ItemType Directory -Force $dir | Out-Null }
$bmp.Save($OutFile, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose()
$bmp.Dispose()
Write-Output "saved $OutFile ($w x $h)"
