[CmdletBinding()]
param(
    [string]$ConfigPath,
    [switch]$Once,
    [switch]$DryRun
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

if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
    $ConfigPath = Join-Path $ScriptRoot 'office-popup-rules.json'
}

$PidFile = Join-Path $ScriptRoot 'office-popup-closer.pid'
$LogFile = Join-Path $ScriptRoot 'office-popup-closer.log'
$DefaultOfficeProcesses = @('MSACCESS', 'WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'VISIO', 'ONENOTE', 'INFOPATH', 'WINPROJ', 'MSPUB', 'GROOVE')
$AttemptedHandles = @{}
$HandledProcesses = @{}
$WmClose = 0x0010

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = 'INFO'
    )

    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level.ToUpperInvariant(), $Message
    Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8
    Write-Host $line
}

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficePopupCloser {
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

        [DllImport("user32.dll")]
        public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    }
}
"@

function Get-StringList {
    param($Value)

    if ($null -eq $Value) {
        return @()
    }

    if ($Value -is [System.Array]) {
        return @(
            $Value |
                Where-Object { $null -ne $_ -and -not [string]::IsNullOrWhiteSpace([string]$_) } |
                ForEach-Object { [string]$_ }
        )
    }

    if ([string]::IsNullOrWhiteSpace([string]$Value)) {
        return @()
    }

    return @([string]$Value)
}

function Get-ObjectPropertyValue {
    param(
        $InputObject,
        [string]$Name
    )

    if ($null -eq $InputObject) {
        return $null
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $null
    }

    return $property.Value
}

function Test-Match {
    param(
        [string]$Text,
        [string[]]$Candidates,
        [switch]$Exact
    )

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $false
    }

    foreach ($candidate in $Candidates) {
        if ([string]::IsNullOrWhiteSpace($candidate)) {
            continue
        }

        if ($Exact) {
            if ($Text.Equals($candidate, [System.StringComparison]::OrdinalIgnoreCase)) {
                return $true
            }
            continue
        }

        if ($Text.IndexOf($candidate, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) {
            return $true
        }
    }

    return $false
}

function Get-WindowTitle {
    param([System.IntPtr]$Handle)

    $length = [OfficePopupCloser.NativeMethods]::GetWindowTextLength($Handle)
    if ($length -le 0) {
        return ''
    }

    $buffer = New-Object System.Text.StringBuilder ($length + 1)
    [void][OfficePopupCloser.NativeMethods]::GetWindowText($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

function Get-WindowClassName {
    param([System.IntPtr]$Handle)

    $buffer = New-Object System.Text.StringBuilder 256
    [void][OfficePopupCloser.NativeMethods]::GetClassName($Handle, $buffer, $buffer.Capacity)
    return $buffer.ToString()
}

function Get-TopLevelWindows {
    $windows = New-Object System.Collections.Generic.List[object]

    $callback = [OfficePopupCloser.EnumWindowsProc]{
        param([System.IntPtr]$Handle, [System.IntPtr]$LParam)

        if (-not [OfficePopupCloser.NativeMethods]::IsWindowVisible($Handle)) {
            return $true
        }

        $windowProcessId = 0
        [void][OfficePopupCloser.NativeMethods]::GetWindowThreadProcessId($Handle, [ref]$windowProcessId)
        if ($windowProcessId -le 0) {
            return $true
        }

        try {
            $process = Get-Process -Id $windowProcessId -ErrorAction Stop
        }
        catch {
            return $true
        }

        $title = Get-WindowTitle -Handle $Handle
        if ([string]::IsNullOrWhiteSpace($title)) {
            return $true
        }

        $windows.Add([pscustomobject]@{
                Handle      = $Handle
                HandleHex   = ('0x{0:X}' -f $Handle.ToInt64())
                ProcessName = $process.ProcessName
                ProcessId   = $process.Id
                Title       = $title
                ClassName   = Get-WindowClassName -Handle $Handle
            })

        return $true
    }

    [void][OfficePopupCloser.NativeMethods]::EnumWindows($callback, [System.IntPtr]::Zero)
    return $windows
}

function Test-Rule {
    param(
        [pscustomobject]$Window,
        [pscustomobject]$Rule
    )

    $enabled = Get-ObjectPropertyValue -InputObject $Rule -Name 'enabled'
    if ($enabled -eq $false) {
        return $false
    }

    $processNames = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $Rule -Name 'processNames'))
    if ($processNames.Count -eq 0) {
        $processNames = $DefaultOfficeProcesses
    }

    if (-not (Test-Match -Text $Window.ProcessName -Candidates $processNames -Exact)) {
        return $false
    }

    $titleEquals = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $Rule -Name 'titleEquals'))
    $titleContains = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $Rule -Name 'titleContains'))
    $excludeTitleContains = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $Rule -Name 'excludeTitleContains'))
    $classNames = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $Rule -Name 'classNames'))

    $hasPositiveMatcher = ($titleEquals.Count -gt 0) -or ($titleContains.Count -gt 0) -or ($classNames.Count -gt 0)
    if (-not $hasPositiveMatcher) {
        return $false
    }

    if ($excludeTitleContains.Count -gt 0 -and (Test-Match -Text $Window.Title -Candidates $excludeTitleContains)) {
        return $false
    }

    $titleMatched = $true
    if ($titleEquals.Count -gt 0 -or $titleContains.Count -gt 0) {
        $titleMatched = (Test-Match -Text $Window.Title -Candidates $titleEquals -Exact) -or
            (Test-Match -Text $Window.Title -Candidates $titleContains)
    }

    $classMatched = $true
    if ($classNames.Count -gt 0) {
        $classMatched = Test-Match -Text $Window.ClassName -Candidates $classNames -Exact
    }

    return $titleMatched -and $classMatched
}

function Invoke-CloseWindow {
    param(
        [pscustomobject]$Window,
        [pscustomobject]$Rule
    )

    $handleKey = $Window.Handle.ToInt64().ToString()
    $now = Get-Date

    if ($AttemptedHandles.ContainsKey($handleKey)) {
        $elapsed = $now - $AttemptedHandles[$handleKey]
        if ($elapsed.TotalSeconds -lt 10) {
            return
        }
    }

    $AttemptedHandles[$handleKey] = $now
    $ruleNameValue = Get-ObjectPropertyValue -InputObject $Rule -Name 'name'
    $ruleName = if ([string]::IsNullOrWhiteSpace([string]$ruleNameValue)) { 'unnamed-rule' } else { [string]$ruleNameValue }

    if ($DryRun) {
        Write-Log -Message ("DryRun matched rule '{0}' -> {1} [{2}]" -f $ruleName, $Window.Title, $Window.ProcessName)
        return
    }

    [void][OfficePopupCloser.NativeMethods]::PostMessage($Window.Handle, $WmClose, [System.IntPtr]::Zero, [System.IntPtr]::Zero)
    Write-Log -Message ("Closed window with rule '{0}' -> {1} [{2}]" -f $ruleName, $Window.Title, $Window.ProcessName)
}

function Test-AlreadyRunning {
    if (-not (Test-Path -LiteralPath $PidFile)) {
        return $false
    }

    $rawPid = (Get-Content -LiteralPath $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim()
    if ([string]::IsNullOrWhiteSpace($rawPid)) {
        Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
        return $false
    }

    $existing = Get-Process -Id $rawPid -ErrorAction SilentlyContinue
    if ($null -eq $existing) {
        Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
        return $false
    }

    return $existing.Id -ne $PID
}

function Get-ActiveRules {
    param([pscustomobject]$Config)

    if ($null -eq $Config) {
        return @()
    }

    $rulesValue = Get-ObjectPropertyValue -InputObject $Config -Name 'rules'
    return @($rulesValue | Where-Object { (Get-ObjectPropertyValue -InputObject $_ -Name 'enabled') -ne $false })
}

function Get-TargetProcessNames {
    param([object[]]$Rules)

    $allProcessNames = @()

    foreach ($rule in @($Rules)) {
        $processNames = @(Get-StringList -Value (Get-ObjectPropertyValue -InputObject $rule -Name 'processNames'))
        if ($processNames.Count -eq 0) {
            $processNames = $DefaultOfficeProcesses
        }

        $allProcessNames += $processNames
    }

    return @(
        $allProcessNames |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            Sort-Object -Unique
    )
}

function Test-AnyTargetProcessRunning {
    param([string[]]$ProcessNames)

    if ($null -eq $ProcessNames -or $ProcessNames.Count -eq 0) {
        return $false
    }

    return $null -ne (Get-Process -Name $ProcessNames -ErrorAction SilentlyContinue | Select-Object -First 1)
}

function Get-RunningTargetProcesses {
    param([string[]]$ProcessNames)

    if ($null -eq $ProcessNames -or $ProcessNames.Count -eq 0) {
        return @()
    }

    return @(
        Get-Process -Name $ProcessNames -ErrorAction SilentlyContinue |
            Sort-Object Id -Unique
    )
}

function Get-UnhandledTargetProcesses {
    param([string[]]$ProcessNames)

    $runningProcesses = @(Get-RunningTargetProcesses -ProcessNames $ProcessNames)
    $runningProcessIds = @{}

    foreach ($process in $runningProcesses) {
        $runningProcessIds[[string]$process.Id] = $true
    }

    foreach ($knownProcessId in @($HandledProcesses.Keys)) {
        if (-not $runningProcessIds.ContainsKey([string]$knownProcessId)) {
            $HandledProcesses.Remove([string]$knownProcessId)
        }
    }

    return @(
        $runningProcesses |
            Where-Object { -not $HandledProcesses.ContainsKey([string]$_.Id) }
    )
}

function Import-ConfigState {
    param([string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Config file not found: $Path"
    }

    $config = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    $rules = @(Get-ActiveRules -Config $config)
    if ($rules.Count -eq 0) {
        throw 'No enabled rules were found in office-popup-rules.json.'
    }

    $pollIntervalMs = 800
    $pollIntervalValue = Get-ObjectPropertyValue -InputObject $config -Name 'pollIntervalMs'
    if ($null -ne $pollIntervalValue) {
        $pollIntervalMs = [int]$pollIntervalValue
    }
    if ($pollIntervalMs -lt 200) {
        $pollIntervalMs = 200
    }

    return [pscustomobject]@{
        Config         = $config
        Rules          = $rules
        TargetProcesses = @(Get-TargetProcessNames -Rules $rules)
        PollIntervalMs = $pollIntervalMs
        LastWriteTime  = (Get-Item -LiteralPath $Path).LastWriteTimeUtc
    }
}

try {
    if (-not $Once -and (Test-AlreadyRunning)) {
        Write-Log -Message 'Another popup closer instance is already running.' -Level 'WARN'
        return
    }

    if (-not $Once) {
        Set-Content -LiteralPath $PidFile -Value $PID -Encoding ASCII
    }

    $configState = Import-ConfigState -Path $ConfigPath
    $rules = $configState.Rules
    $targetProcesses = $configState.TargetProcesses
    $pollIntervalMs = $configState.PollIntervalMs

    Write-Log -Message ("Watcher started. Config: {0}" -f $ConfigPath)

    do {
        $currentConfigTimestamp = (Get-Item -LiteralPath $ConfigPath).LastWriteTimeUtc
        if ($currentConfigTimestamp -ne $configState.LastWriteTime) {
            $configState = Import-ConfigState -Path $ConfigPath
            $rules = $configState.Rules
            $targetProcesses = $configState.TargetProcesses
            $pollIntervalMs = $configState.PollIntervalMs
            Write-Log -Message ("Reloaded config: {0}" -f $ConfigPath)
        }

        $unhandledProcesses = @(Get-UnhandledTargetProcesses -ProcessNames $targetProcesses)
        if ($unhandledProcesses.Count -gt 0) {
            $unhandledProcessIds = @{}
            foreach ($process in $unhandledProcesses) {
                $unhandledProcessIds[[int]$process.Id] = $true
            }

            foreach ($window in Get-TopLevelWindows) {
                if (-not $unhandledProcessIds.ContainsKey([int]$window.ProcessId)) {
                    continue
                }

                foreach ($rule in $rules) {
                    if (Test-Rule -Window $window -Rule $rule) {
                        Invoke-CloseWindow -Window $window -Rule $rule
                        $HandledProcesses[[string]$window.ProcessId] = $true
                        break
                    }
                }
            }
        }

        if ($Once) {
            break
        }

        Start-Sleep -Milliseconds $pollIntervalMs
    } while ($true)
}
catch {
    Write-Log -Message $_.Exception.Message -Level 'ERROR'
    throw
}
finally {
    if (-not $Once -and (Test-Path -LiteralPath $PidFile)) {
        $currentPid = (Get-Content -LiteralPath $PidFile -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($currentPid -eq [string]$PID) {
            Remove-Item -LiteralPath $PidFile -Force -ErrorAction SilentlyContinue
        }
    }
}
