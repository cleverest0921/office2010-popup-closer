[CmdletBinding()]
param(
    [string[]]$ProcessNames = @('WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'VISIO', 'ONENOTE', 'MSPUB')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$ScriptRoot = if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
    $PSScriptRoot
}
elseif (-not [string]::IsNullOrWhiteSpace($MyInvocation.MyCommand.Path)) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
}
else {
    (Get-Location).Path
}

$JsonOut = Join-Path $ScriptRoot 'office-window-snapshot.json'
$TextOut = Join-Path $ScriptRoot 'office-window-snapshot.txt'

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeWindowInspector {
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    public static class NativeMethods {
        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern int GetWindowTextLength(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    }
}
"@

function Get-WindowTitle {
    param([System.IntPtr]$Handle)

    $length = [OfficeWindowInspector.NativeMethods]::GetWindowTextLength($Handle)
    if ($length -le 0) {
        return ''
    }

    $buffer = New-Object System.Text.StringBuilder ($length + 1)
    [void][OfficeWindowInspector.NativeMethods]::GetWindowText($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

function Get-WindowClassName {
    param([System.IntPtr]$Handle)

    $buffer = New-Object System.Text.StringBuilder 256
    [void][OfficeWindowInspector.NativeMethods]::GetClassName($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

$windows = New-Object System.Collections.Generic.List[object]
$callback = [OfficeWindowInspector.EnumWindowsProc]{
    param([System.IntPtr]$Handle, [System.IntPtr]$LParam)

    if (-not [OfficeWindowInspector.NativeMethods]::IsWindowVisible($Handle)) {
        return $true
    }

    $windowProcessId = 0
    [void][OfficeWindowInspector.NativeMethods]::GetWindowThreadProcessId($Handle, [ref]$windowProcessId)
    if ($windowProcessId -le 0) {
        return $true
    }

    try {
        $process = Get-Process -Id $windowProcessId -ErrorAction Stop
    }
    catch {
        return $true
    }

    if ($process.ProcessName -notin $ProcessNames) {
        return $true
    }

    $title = Get-WindowTitle -Handle $Handle
    if ([string]::IsNullOrWhiteSpace($title)) {
        return $true
    }

    $windows.Add([pscustomobject]@{
            Handle      = ('0x{0:X}' -f $Handle.ToInt64())
            ProcessName = $process.ProcessName
            ProcessId   = $process.Id
            ClassName   = Get-WindowClassName -Handle $Handle
            Title       = $title
        })

    return $true
}

[void][OfficeWindowInspector.NativeMethods]::EnumWindows($callback, [System.IntPtr]::Zero)

$sorted = $windows | Sort-Object ProcessName, ProcessId, Title
$table = $sorted | Format-Table -AutoSize | Out-String

Set-Content -LiteralPath $TextOut -Value $table -Encoding UTF8
$sorted | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $JsonOut -Encoding UTF8

Write-Host $table
Write-Host "Saved: $TextOut"
Write-Host "Saved: $JsonOut"
