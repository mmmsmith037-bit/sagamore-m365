#Requires -Version 7.4
<#
.SYNOPSIS
    Used by Start-SagamoreDashboard.ps1 only: runs the installer, the audit or the drop upload and writes all
    output as plain text.

.DESCRIPTION
    The dashboard starts this file with `pwsh -File` (no -EncodedCommand, which endpoint security tools often flag).
    It can only run the scripts in the ValidateSet, with the parameters below.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Install-Sagamore.ps1', 'Test-SagamoreInstall.ps1', 'Send-SagamoreDrop.ps1', 'Copy-SagamoreSetup.ps1')][string]$ScriptName,
    [Parameter(Mandatory)][string]$ConfigPath,
    [Parameter(Mandatory)][string]$LogDirectory,
    [switch]$PlanOnly,
    [switch]$PermissionsOnly,
    [switch]$Preview,         # passed to the installer / setup copy as -WhatIf
    [string]$RequestPath,     # Send-SagamoreDrop.ps1 only: the request file the dashboard server wrote
    [string]$DropFolder,      # Send-SagamoreDrop.ps1 only
    [string]$PlanPath         # Copy-SagamoreSetup.ps1 only: the setup plan the dashboard server wrote
)

$PSStyle.OutputRendering = 'PlainText'
$p = @{ ConfigPath = $ConfigPath; LogDirectory = $LogDirectory }
if ($PlanOnly) { $p.PlanOnly = $true }
if ($PermissionsOnly) { $p.PermissionsOnly = $true }
if ($Preview) { $p.WhatIf = $true }
if ($RequestPath) { $p.RequestPath = $RequestPath }
if ($DropFolder) { $p.DropFolder = $DropFolder }
if ($PlanPath) { $p.PlanPath = $PlanPath }

$global:LASTEXITCODE = 0
try { & (Join-Path $PSScriptRoot $ScriptName) @p *>&1 | Out-String -Stream -Width 300 }
catch { Write-Output ($_ | Out-String); exit 1 }
exit $LASTEXITCODE
