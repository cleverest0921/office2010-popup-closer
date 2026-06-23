[CmdletBinding()]
param()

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

$PidFile = Join-Path $ScriptRoot 'office-popup-closer.pid'

if (-not (Test-Path -LiteralPath $PidFile)) {
    Write-Host 'No running popup closer instance was found.'
    exit 0
}

$rawPid = (Get-Content -LiteralPath $PidFile | Select-Object -First 1).Trim()
if ([string]::IsNullOrWhiteSpace($rawPid)) {
    Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
    Write-Host 'Removed an empty pid file.'
    exit 0
}

$processInfo = Get-CimInstance Win32_Process -Filter "ProcessId = $rawPid" -ErrorAction SilentlyContinue
if ($null -eq $processInfo) {
    Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
    Write-Host 'The recorded process was already gone. Removed stale pid file.'
    exit 0
}

if ($processInfo.CommandLine -notlike '*close-office-popup.ps1*') {
    Write-Host "Refused to stop PID $rawPid because it does not look like this tool."
    exit 1
}

Stop-Process -Id $rawPid -Force
Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
Write-Host "Stopped popup closer PID $rawPid."
