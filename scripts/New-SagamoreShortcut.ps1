#Requires -Version 7.4
<#
.SYNOPSIS
    Puts a "Sagamore Dashboard" shortcut on the desktop that starts the dashboard without a PowerShell window.

.DESCRIPTION
    Run once, as the Windows user who will use the dashboard (e.g. Joe), from the repo folder:
        ./scripts/New-SagamoreShortcut.ps1

    The shortcut runs:
        pwsh -NoProfile -WindowStyle Hidden -File <repo>\scripts\Start-SagamoreDashboard.ps1 -Hidden

    What the user then sees:
      - double-click: the dashboard opens in the browser; no PowerShell window stays on screen
      - double-click again while it runs: the same dashboard opens again (no "port in use" error)
      - "Stop dashboard" in the page stops it; it also stops by itself about 10 minutes after the page is closed
      - a problem at start-up is shown in a message box; full output is in logs/dashboard-server-*.log

    Changes nothing in Microsoft 365. Re-running it just overwrites the shortcut (e.g. after moving the repo).

.PARAMETER Widget
    Make the "Sagamore Save" shortcut instead: the always-on-top save-to-client window
    (scripts/Start-SagamoreWidget.ps1). Run the script twice, once with -Widget, to get both shortcuts.

.PARAMETER Startup
    With -Widget: put the shortcut in the Windows Startup folder instead of on the desktop, so Sagamore Save starts
    in the tray at every logon and its hotkey always works. Run it once with -Widget (desktop) and once with
    -Widget -Startup (logon). To stop it starting with Windows, delete 'Sagamore Save' from shell:startup.

.PARAMETER ConfigPath
    Optional: a config other than config/sagamore.config.json for the shortcut to open.

.PARAMETER Folder
    Where to put the shortcut. Defaults to the current user's desktop (follows OneDrive desktop backup).
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [switch]$Widget,
    [switch]$Startup,
    [string]$Name = $(if ($Widget) { 'Sagamore Save' } else { 'Sagamore Dashboard' }),
    [string]$Folder = $(if ($Startup) { [Environment]::GetFolderPath('Startup') } else { [Environment]::GetFolderPath('Desktop') }),
    [string]$ConfigPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Desktop shortcuts can only be made on Windows.' }
if ($Startup -and -not $Widget) { throw '-Startup is for the Sagamore Save widget (use -Widget -Startup). The dashboard starts on demand.' }

$repo   = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$script = Join-Path $repo 'scripts' $(if ($Widget) { 'Start-SagamoreWidget.ps1' } else { 'Start-SagamoreDashboard.ps1' })
# The shortcut must start PowerShell 7 (pwsh), not the built-in Windows PowerShell 5.1, which cannot run the scripts.
$pwsh = (Get-Command pwsh -ErrorAction SilentlyContinue).Source
if (-not $pwsh) { throw 'PowerShell 7 (pwsh) was not found. Install it with: winget install Microsoft.PowerShell' }

# The widget is a window of its own and needs an STA thread (WPF); the dashboard runs hidden with -Hidden.
$argsList = if ($Widget) { @('-NoProfile', '-STA', '-WindowStyle', 'Hidden', '-File', "`"$script`"") + $(if ($Startup) { @('-Tray') } else { @() }) }
            else { @('-NoProfile', '-WindowStyle', 'Hidden', '-File', "`"$script`"", '-Hidden') }
if ($ConfigPath) { $argsList += @('-ConfigPath', "`"$([IO.Path]::GetFullPath($ConfigPath))`"") }
$lnk = Join-Path $Folder "$Name.lnk"

if ($PSCmdlet.ShouldProcess($lnk, 'Create shortcut')) {
    $s = (New-Object -ComObject WScript.Shell).CreateShortcut($lnk)
    $s.TargetPath       = $pwsh
    $s.Arguments        = $argsList -join ' '
    $s.WorkingDirectory = $repo
    $s.WindowStyle      = 7          # start minimised, so the console does not flash up before it hides
    $s.IconLocation     = "$pwsh,0"
    $s.Description      = $(if ($Widget) { 'Sagamore Save: save the open Excel workbook, or drop files, into a client folder' }
                            else { 'Sagamore Alliance Permission Manager (stops by itself when the page is closed)' })
    $s.Save()
    Write-Host "Shortcut created: $lnk" -ForegroundColor Green
    Write-Host "  Runs: $pwsh $($s.Arguments)"
}
