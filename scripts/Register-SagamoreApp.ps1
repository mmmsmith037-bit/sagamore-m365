#Requires -Version 7.4
<#
.SYNOPSIS
    One-time: creates the Entra ID app registration the installer signs in with, and writes its
    Client ID into config/sagamore.config.json.

.DESCRIPTION
    PnP.PowerShell no longer ships a shared multi-tenant app, so every tenant needs its own.
    Must be run once by a Cloud Application Administrator (the least-privileged built-in role that can create
    an app and grant tenant-wide consent to DELEGATED permissions) or a Global Administrator. The tenant's own
    app consent policies can require a higher role.

    Delegated permissions requested (the app can only ever do what the signed-in user can do):
      SharePoint: AllSites.FullControl
      Graph:      Group.ReadWrite.All, User.Read.All,
                  Team.Create, TeamSettings.ReadWrite.All, TeamMember.ReadWrite.All,
                  Channel.Create, Channel.ReadBasic.All, ChannelMember.ReadWrite.All, TeamsTab.ReadWrite.All
    (Directory.Read.All was removed: nothing the scripts call needs it.)

    AFTER registering, lock the app down in Entra ID (Enterprise applications > Sagamore M365 Installer):
      - Properties > Assignment required = Yes; Users and groups > assign ONLY the installer admin(s).
        Staff never sign in to this app; they only use Teams/SharePoint.
      - Conditional Access: require MFA (and ideally a compliant device) for this app.

.EXAMPLE
    ./scripts/Register-SagamoreApp.ps1
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot '..' 'config' 'sagamore.config.json'),
    [string]$ApplicationName = 'Sagamore M365 Installer',
    [switch]$DeviceLogin
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '..' 'src' 'Sagamore.Common.psm1') -Force
Assert-SagamoreModules

$cfg = Read-SagamoreConfig -Path $ConfigPath
$tenant = "$($cfg.tenant.name).onmicrosoft.com"

$graph = @(
    'Group.ReadWrite.All', 'User.Read.All',
    'Team.Create', 'TeamSettings.ReadWrite.All', 'TeamMember.ReadWrite.All',
    'Channel.Create', 'Channel.ReadBasic.All', 'ChannelMember.ReadWrite.All', 'TeamsTab.ReadWrite.All'
)

Write-Host "Registering '$ApplicationName' in $tenant ..." -ForegroundColor Cyan
Write-Host 'A browser window will open. Sign in as a Cloud Application Administrator (or Global Administrator) and accept the consent prompt.' -ForegroundColor Cyan

if (-not $PSCmdlet.ShouldProcess($tenant, "Register Entra ID app '$ApplicationName'")) { return }

$params = @{
    ApplicationName               = $ApplicationName
    Tenant                        = $tenant
    GraphDelegatePermissions      = $graph
    SharePointDelegatePermissions = @('AllSites.FullControl')
}
if ($DeviceLogin) { $params.DeviceLogin = $true }

$result = Register-PnPEntraIDAppForInteractiveLogin @params

$clientId = $null
foreach ($name in 'AzureAppId/ClientId', 'AzureAppId', 'ClientId', 'AppId') {
    if ($result -and $result.PSObject.Properties[$name]) { $clientId = $result.$name; break }
    if ($result -is [System.Collections.IDictionary] -and $result.Contains($name)) { $clientId = $result[$name]; break }
}
if (-not $clientId) {
    Write-Host ($result | Out-String)
    throw 'App was registered but its Client ID could not be read from the output above. Copy it into tenant.clientId in the config manually.'
}

$cfg.tenant.clientId = [string]$clientId
Save-SagamoreConfig -Config $cfg -Path $ConfigPath
Write-Host "Client ID $clientId saved to $ConfigPath" -ForegroundColor Green

# Owner and purpose note. Writing it into the app needs Application.ReadWrite.All, which this app deliberately does not
# request, so the text is saved and shown for the admin to paste into Entra ID.
$notes = Get-SagamoreAppNotes -Config $cfg -ClientId ([string]$clientId)
$notesDir = Join-Path $PSScriptRoot '..' 'logs'
New-Item -ItemType Directory -Force $notesDir | Out-Null
$notesFile = Join-Path $notesDir 'app-registration-notes.txt'
Set-Content -Path $notesFile -Value $notes -Encoding utf8
try { Set-Clipboard -Value $notes; $copied = ' (also copied to the clipboard)' } catch { $copied = '' }
Write-Host ''
Write-Host "Paste this into Entra ID > App registrations > $ApplicationName > Branding & properties > Internal notes$copied," -ForegroundColor Yellow
Write-Host "and add the business owner under Owners. Saved in $notesFile" -ForegroundColor Yellow
Write-Host $notes
Write-Host ''
Write-Host 'Next: in Entra ID > Enterprise applications > this app, set Assignment required = Yes and assign only the installer admin(s).' -ForegroundColor Yellow
Write-Host 'Then: ./scripts/Install-Sagamore.ps1 -WhatIf' -ForegroundColor Green
