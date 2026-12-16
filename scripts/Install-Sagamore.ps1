#Requires -Version 7.4
<#
.SYNOPSIS
    Installs (or re-applies) the Sagamore Alliance SharePoint + Teams environment from config.

.DESCRIPTION
    Idempotent: safe to run again at any time. Each run makes the tenant match the config:
      1. Entra ID security groups (Sagamore-Owner / -Member / -Support) and their members
      2. The Microsoft 365 group-connected team site
      3. Site settings: external sharing, versioning, "Add Only" permission level
      4. Library-level permissions (replaces the default "everyone in the Team can edit")
      5. Folder tree + per-folder permissions, including Invoices lock-down at any depth
      6. Microsoft Teams: team, owners/members, one PRIVATE channel per client whose members are exactly the
         people invited to that client (missing invited, uninvited removed) + Client Files tab
      7. Permission report (CSV) written locally and to _Admin/Permissions-Log

.PARAMETER ConfigPath
    Path to sagamore.config.json (default: ../config/sagamore.config.json).

.PARAMETER PlanOnly
    Do not connect to Microsoft 365. Validate config and print the folder/permission/channel plan.

.PARAMETER PermissionsOnly
    Skip group/site/Teams creation. Re-stamp library + folder permissions and channels only.
    Use after importing clients or editing permissions in the dashboard.

.PARAMETER SkipTeams
    Do not create or update the Team, members, channels or tabs.

.EXAMPLE
    ./scripts/Install-Sagamore.ps1 -PlanOnly
.EXAMPLE
    ./scripts/Install-Sagamore.ps1 -WhatIf
.EXAMPLE
    ./scripts/Install-Sagamore.ps1
.EXAMPLE
    ./scripts/Install-Sagamore.ps1 -PermissionsOnly
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot '..' 'config' 'sagamore.config.json'),
    [switch]$PlanOnly,
    [switch]$PermissionsOnly,
    [switch]$SkipTeams,
    [string]$LogDirectory = (Join-Path $PSScriptRoot '..' 'logs')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot '..' 'src' 'Sagamore.Common.psm1') -Force
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
Initialize-SagamoreLog -Path (Join-Path $LogDirectory "install-$stamp.log")

$script:Config   = Read-SagamoreConfig -Path $ConfigPath
$script:Problems = @(Test-SagamoreConfig -Config $script:Config -AllowPlaceholderClientId:$PlanOnly)
if ($script:Problems.Count) {
    Write-SagamoreLog "Config has $($script:Problems.Count) problem(s):" -Level ERROR
    $script:Problems | ForEach-Object { Write-SagamoreLog "  - $_" -Level ERROR }
    exit 2
}

$cfg      = $script:Config
$siteUrl  = Get-SagamoreSiteUrl -Config $cfg
$rootUrl  = "https://$($cfg.tenant.name).sharepoint.com"
$libUrl   = $cfg.site.library
$teamsCfg = Get-OrDefault $cfg 'teams' @{}
$doTeams  = (Get-OrDefault $teamsCfg 'enabled' $true) -and -not $SkipTeams
$warnings = [System.Collections.Generic.List[string]]::new()
$adminUpns = @(Get-OrDefault $cfg.site 'adminUpns' @() | ForEach-Object { $_.ToLower() })

function Add-Warning([string]$Message) { $warnings.Add($Message); Write-SagamoreLog $Message -Level WARN }

function Show-AccessRemovalPreview {
    <# -WhatIf only: lists who would LOSE or CHANGE access when this folder's permissions are replaced. #>
    param([string]$Path, $Access)
    try { $f = Get-PnPFolder -Url "$libUrl/$Path" -ErrorAction Stop } catch { return }   # new folder: nobody loses anything
    $item = Get-PnPProperty -ClientObject $f -Property ListItemAllFields
    $actual = Get-SagamoreRoleAssignments -Securable $item          # inherited assignments when the folder still inherits
    $desired = @{ $ownerSpGroup.LoginName.ToLower() = 'Full Control' }
    foreach ($k in $Access.Keys) { $desired[(ConvertTo-SagamoreLogin (Resolve-SagamorePrincipal -Key $k -GroupIds $groupIds))] = $Access[$k] }
    $diffs = Compare-SagamoreAccess -Desired $desired -Actual $actual -IgnoreLogins $ignoreLogins
    foreach ($d in $diffs) {
        if ($d.Issue -eq 'Unexpected') { Write-SagamoreLog "  WOULD REMOVE: $($actual[$d.Login].Title) ($($d.Actual)) from $Path" -Level PLAN }
        elseif ($d.Issue -eq 'WrongRole') { Write-SagamoreLog "  WOULD CHANGE: $($actual[$d.Login].Title) from $($d.Actual) to $($d.Expected) on $Path" -Level PLAN }
    }
}

function Sync-SagamoreFolderAccess {
    <#
        Makes one folder's permissions match $Access (site owners always keep Full Control).
        - Folder already has its own permissions and they match: nothing is touched (no access gap, sharing links stay).
        - Folder has its own permissions that differ: missing access and role changes are granted FIRST, then anything
          unexpected is removed, so people who keep access never lose it mid-run.
        - Folder still inherits (first run for this folder): permissions are replaced in one go (-ClearExisting).
        Returns 'Unchanged', 'Updated' or 'Replaced'.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$Access, [string]$What = 'Replace permissions')
    $sitePath = "$libUrl/$Path"
    $ownerLogin = $ownerSpGroup.LoginName.ToLower()
    $desired = @{ $ownerLogin = 'Full Control' }
    $who = @{ $ownerLogin = @{ Key = 'site owners'; Args = @{ Group = $ownerSpGroup } } }
    foreach ($k in $Access.Keys) {
        $principal = Resolve-SagamorePrincipal -Key $k -GroupIds $groupIds
        $login = ConvertTo-SagamoreLogin $principal
        $desired[$login] = $Access[$k]
        $who[$login] = @{ Key = $k; Args = @{ User = $principal } }
    }

    $item = $null; $unique = $false
    try {
        $f = Get-PnPFolder -Url $sitePath -ErrorAction Stop
        $item = Get-PnPProperty -ClientObject $f -Property ListItemAllFields
        $unique = [bool](Get-PnPProperty -ClientObject $item -Property HasUniqueRoleAssignments)
    } catch { }                                                     # not created yet (only possible under -WhatIf)

    if ($item -and $unique) {
        $actual = Get-SagamoreRoleAssignments -Securable $item
        $diffs = Compare-SagamoreAccess -Desired $desired -Actual $actual -IgnoreLogins $ignoreLogins
        if (@($diffs).Count -eq 0) { return 'Unchanged' }
        foreach ($d in $diffs) {
            if ($d.Issue -eq 'Unexpected') { continue }
            $w = $who[$d.Login]
            $wArgs = $w.Args
            $has = if ($d.Issue -eq 'WrongRole') { @($actual[$d.Login].Roles) } else { @() }
            if ($d.Expected -notin $has) {
                if ($PSCmdlet.ShouldProcess($Path, "Grant $($w.Key) $($d.Expected)")) {
                    Set-PnPFolderPermission -List $list -Identity $sitePath @wArgs -AddRole $d.Expected | Out-Null
                } else { Write-SagamoreLog "  WOULD GRANT: $($w.Key) $($d.Expected) on $Path" -Level PLAN }
            }
            foreach ($r in @($has | Where-Object { $_ -ne $d.Expected })) {
                if ($PSCmdlet.ShouldProcess($Path, "Remove $r from $($w.Key)")) {
                    Set-PnPFolderPermission -List $list -Identity $sitePath @wArgs -RemoveRole $r | Out-Null
                } else { Write-SagamoreLog "  WOULD CHANGE: $($w.Key) from $($d.Actual) to $($d.Expected) on $Path" -Level PLAN }
            }
        }
        Remove-SagamoreUnexpectedAssignments -Securable $item -KeepLogins (@($desired.Keys) + $ignoreLogins) -Label $Path -WhatIf:$WhatIfPreference | Out-Null
        return 'Updated'
    }

    if ($WhatIfPreference -and $item) { Show-AccessRemovalPreview -Path $Path -Access $Access | Out-Null }
    if ($PSCmdlet.ShouldProcess($Path, "$What (site owners keep Full Control)")) {
        Set-PnPFolderPermission -List $list -Identity $sitePath -Group $ownerSpGroup -AddRole 'Full Control' -ClearExisting | Out-Null
    }
    foreach ($k in $Access.Keys) {
        $principal = Resolve-SagamorePrincipal -Key $k -GroupIds $groupIds
        if ($PSCmdlet.ShouldProcess($Path, "Grant $k $($Access[$k])")) {
            Set-PnPFolderPermission -List $list -Identity $sitePath -User $principal -AddRole $Access[$k] | Out-Null
        }
    }
    return 'Replaced'
}

function Show-Plan {
    param([object[]]$Plan, [object[]]$Channels)
    Write-SagamoreSection 'Plan: folders and permissions'
    Write-SagamoreLog "Library root ($libUrl): $((($cfg.libraryAccess.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join '; '))" -Level PLAN
    foreach ($p in $Plan) {
        $acc = if ($p.Access) { ($p.Access.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join '; ' } else { '(inherits)' }
        Write-SagamoreLog ("{0,-55} {1}" -f $p.Path, $acc) -Level PLAN
    }
    if ($doTeams) {
        Write-SagamoreSection 'Plan: Teams channels'
        foreach ($c in $Channels) {
            if ($c.Type -eq 'Private') {
                $inv = if ($c.Members) { $c.Members -join ', ' } else { '(nobody invited yet)' }
                Write-SagamoreLog ("{0,-30} private  owners: {1} | invited: {2}" -f $c.Channel, ($c.Owners -join ', '), $inv) -Level PLAN
            } else {
                Write-SagamoreLog ("{0,-30} standard (whole Team)" -f $c.Channel) -Level PLAN
            }
        }
    }
}

# ------------------------------------------------------------------
# PLAN ONLY
# ------------------------------------------------------------------
if ($PlanOnly) {
    Show-Plan -Plan (Get-SagamoreFolderPlan -Config $cfg) -Channels (Get-SagamoreChannelPlan -Config $cfg)
    Write-SagamoreLog ''
    Write-SagamoreLog 'Plan only -- nothing was changed. Config is valid.' -Level SUCCESS
    exit 0
}

Assert-SagamoreModules
Import-Module (Join-Path $PSScriptRoot '..' 'src' 'Sagamore.Tenant.psm1') -Force
$wi = @{ WhatIf = $WhatIfPreference }

Write-SagamoreLog ('=' * 60)
Write-SagamoreLog "  Sagamore Alliance installer"
Write-SagamoreLog "  Mode:   $(if ($PermissionsOnly) { 'PERMISSIONS ONLY' } else { 'FULL' })$(if ($WhatIfPreference) { ' (WHATIF - no changes)' })"
Write-SagamoreLog "  Site:   $siteUrl"
Write-SagamoreLog "  Config: $((Resolve-Path $ConfigPath).Path)"
Write-SagamoreLog ('=' * 60)

try {
    # --------------------------------------------------------------
    # 1. SIGN IN
    # --------------------------------------------------------------
    Write-SagamoreSection 'Signing in'
    Connect-SagamoreTenant -Config $cfg -Url $rootUrl
    $me = (Get-SagamoreProp (Invoke-PnPGraphMethod -Url 'me?$select=userPrincipalName') 'userPrincipalName').ToLower()
    $allOwners = @($cfg.people | Where-Object { $_.role -eq 'Owner' } | ForEach-Object { $_.upn.ToLower() }) + $adminUpns
    Write-SagamoreLog "Signed in as: $me" -Level INFO
    if ($me -notin $allOwners) {
        throw "You are signed in as $me, who is not an Owner in config and not in site.adminUpns. Add $me to site.adminUpns (so the installer keeps access to every folder) and re-run."
    }
    # SharePoint leaves the account that breaks inheritance on the folder; installer admins have Full Control anyway.
    $ignoreLogins = @(@($adminUpns) + @($me) | Where-Object { $_ } | ForEach-Object { ConvertTo-SagamoreLogin $_ })

    # --------------------------------------------------------------
    # 2. SECURITY GROUPS (needed even in PermissionsOnly to resolve ids)
    # --------------------------------------------------------------
    Write-SagamoreSection 'Entra ID security groups'
    $groupIds = @{}
    foreach ($key in 'Owner', 'Member', 'Support') {
        $name  = $cfg.groups[$key]
        $group = Find-SagamoreSecurityGroup -DisplayName $name
        if ($group) {
            $groupIds[$key] = Get-SagamoreProp $group 'id'
            Write-SagamoreLog "Group exists: $name" -Level SKIP
        } elseif ($PermissionsOnly) {
            throw "Group '$name' does not exist. Run a full install first."
        } elseif ($PSCmdlet.ShouldProcess($name, 'Create Entra ID security group')) {
            $nick    = ($name -replace '[^A-Za-z0-9-]', '').ToLower()
            $created = New-PnPEntraIDGroup -DisplayName $name -Description "Sagamore Alliance $key -- managed by sagamore-m365" -MailNickname $nick -IsSecurityEnabled
            $groupIds[$key] = Get-SagamoreProp $created 'Id'
            if (-not $groupIds[$key]) { $groupIds[$key] = Get-SagamoreProp (Invoke-SagamoreRetry -What "find $name" -Action { Find-SagamoreSecurityGroup -DisplayName $name } ) 'id' }
            Write-SagamoreLog "Created group: $name" -Level SUCCESS
        } else {
            $groupIds[$key] = [guid]::NewGuid().ToString()   # placeholder so -WhatIf can continue
        }

        if (-not $PermissionsOnly) {
            $wanted  = @($cfg.people | Where-Object { $_.role -eq $key } | ForEach-Object { $_.upn.ToLower() })
            $current = if ($group) { Get-SagamoreGroupMemberUpns -GroupId $groupIds[$key] } else { @() }
            foreach ($upn in $wanted | Where-Object { $_ -notin $current }) {
                if (-not (Test-SagamoreUserExists -Upn $upn)) { Add-Warning "User not found in tenant, skipped: $upn"; continue }
                if ($PSCmdlet.ShouldProcess($upn, "Add to $name")) {
                    Add-PnPEntraIDGroupMember -Identity $groupIds[$key] -Users $upn
                    Write-SagamoreLog "Added $upn to $name" -Level SUCCESS
                }
            }
            foreach ($upn in $current | Where-Object { $_ -notin $wanted }) {
                Add-Warning "$upn is in $name but not in config with role $key. Remove them in Entra ID or add them to config."
            }
        }
    }

    # --------------------------------------------------------------
    # 3. SITE
    # --------------------------------------------------------------
    $m365 = Find-SagamoreM365Group -Alias $cfg.site.alias
    if (-not $PermissionsOnly) {
        Write-SagamoreSection 'Team site'
        if ($m365) {
            Write-SagamoreLog "Microsoft 365 group/site exists: $($cfg.site.alias)" -Level SKIP
        } elseif ($PSCmdlet.ShouldProcess($siteUrl, 'Create Microsoft 365 group-connected team site')) {
            $owners  = @($cfg.people | Where-Object { $_.role -eq 'Owner' } | ForEach-Object { $_.upn }) + $adminUpns
            $newUrl  = New-PnPSite -Type TeamSite -Title $cfg.site.title -Alias $cfg.site.alias -Owners $owners -Wait
            Write-SagamoreLog "Site created: $newUrl" -Level SUCCESS
            if ($newUrl -and $newUrl.TrimEnd('/') -ne $siteUrl) {
                throw "SharePoint created the site at $newUrl instead of $siteUrl (alias taken?). Set site.alias in config to match, then re-run."
            }
            $m365 = Invoke-SagamoreRetry -What 'find new Microsoft 365 group' -Action {
                $g = Find-SagamoreM365Group -Alias $cfg.site.alias; if (-not $g) { throw 'not visible yet' }; $g
            }
        } else {
            Write-SagamoreLog 'WhatIf: site does not exist yet, so folder/permission steps cannot be previewed against it.' -Level PLAN
            Show-Plan -Plan (Get-SagamoreFolderPlan -Config $cfg) -Channels (Get-SagamoreChannelPlan -Config $cfg)
            exit 0
        }
    } elseif (-not $m365) {
        throw "Site $siteUrl does not exist. Run a full install first."
    }
    $groupId = Get-SagamoreProp $m365 'id'

    Connect-SagamoreTenant -Config $cfg -Url $siteUrl
    $list = Get-SagamoreLibrary -LibraryUrl $libUrl
    # The site's own Owners group (= Microsoft 365 group owners: the Owner people + site.adminUpns)
    # keeps Full Control everywhere so the installer and Team owners are never locked out.
    $ownerSpGroup = Get-PnPGroup -AssociatedOwnerGroup

    # --------------------------------------------------------------
    # 4. SITE SETTINGS
    # --------------------------------------------------------------
    if (-not $PermissionsOnly) {
        Write-SagamoreSection 'Site settings'
        $sharing = Get-OrDefault $cfg.site 'externalSharing' 'ExistingExternalUserSharingOnly'
        if ($PSCmdlet.ShouldProcess($siteUrl, "Set external sharing to $sharing")) {
            try {
                Set-PnPSite -SharingCapability $sharing -DisableSharingForNonOwners
                Write-SagamoreLog "External sharing: $sharing (only owners can share)" -Level SUCCESS
            } catch { Add-Warning "Could not set sharing (needs SharePoint admin role): $($_.Exception.Message)" }
        }
        $versions = [int](Get-OrDefault $cfg.site 'versionLimit' 50)
        if ($PSCmdlet.ShouldProcess($libUrl, "Enable versioning ($versions major versions)")) {
            Set-PnPList -Identity $list -EnableVersioning $true -MajorVersions $versions | Out-Null
            Write-SagamoreLog "Versioning: $versions major versions" -Level SUCCESS
        }
    }

    $addOnly = Get-SagamoreAddOnlyRole
    $existingRole = $null
    try { $existingRole = Get-PnPRoleDefinition -Identity $addOnly.Name -ErrorAction Stop } catch { }
    if ($existingRole) {
        Write-SagamoreLog "Permission level exists: $($addOnly.Name)" -Level SKIP
    } elseif ($PSCmdlet.ShouldProcess($siteUrl, "Create permission level '$($addOnly.Name)'")) {
        Add-PnPRoleDefinition -RoleName $addOnly.Name -Clone $addOnly.Clone -Exclude $addOnly.Exclude -Description $addOnly.Description | Out-Null
        Write-SagamoreLog "Created permission level: $($addOnly.Name) (Contribute without delete)" -Level SUCCESS
    }

    # --------------------------------------------------------------
    # 5. LIBRARY PERMISSIONS
    # --------------------------------------------------------------
    Write-SagamoreSection 'Library permissions'
    $keep = [System.Collections.Generic.List[string]]::new()
    $keep.Add($ownerSpGroup.LoginName.ToLower())

    $hasUnique = Get-PnPProperty -ClientObject $list -Property HasUniqueRoleAssignments
    if (-not $hasUnique -and $PSCmdlet.ShouldProcess($libUrl, 'Break permission inheritance')) {
        # Copy first so nobody (incl. the installer) loses access mid-run; extras are trimmed below.
        # -ClearSubscopes is deliberately NOT used: folder-level permissions are preserved.
        Set-PnPList -Identity $list -BreakRoleInheritance -CopyRoleAssignments | Out-Null
        Write-SagamoreLog 'Library now has unique permissions' -Level SUCCESS
    }
    if ($PSCmdlet.ShouldProcess($libUrl, 'Grant site owners Full Control')) {
        Set-PnPListPermission -Identity $list -Group $ownerSpGroup -AddRole 'Full Control'
    }
    foreach ($k in $cfg.libraryAccess.Keys) {
        $principal = Resolve-SagamorePrincipal -Key $k -GroupIds $groupIds
        $keep.Add((ConvertTo-SagamoreLogin $principal))
        if ($PSCmdlet.ShouldProcess($libUrl, "Grant $k $($cfg.libraryAccess[$k])")) {
            Set-PnPListPermission -Identity $list -User $principal -AddRole $cfg.libraryAccess[$k]
            Write-SagamoreLog "Library: $k -> $($cfg.libraryAccess[$k])" -Level SUCCESS
        }
    }
    # Under -WhatIf this lists (as WOULD REMOVE) everything the real run takes away, e.g. the site's default Members group.
    Remove-SagamoreUnexpectedAssignments -Securable $list -KeepLogins ($keep.ToArray() + $ignoreLogins) -Label "library $libUrl" @wi

    # --------------------------------------------------------------
    # 6. FOLDERS + FOLDER PERMISSIONS
    # --------------------------------------------------------------
    Write-SagamoreSection 'Folders and permissions'
    $siteClients = @()
    try {
        $siteClients = @(Get-PnPFolderItem -FolderSiteRelativeUrl "$libUrl/Clients" -ItemType Folder -ErrorAction Stop |
                         Where-Object { $_.Name -ne 'Forms' } | ForEach-Object Name)
    } catch { }
    $configClients = @($cfg.clients | ForEach-Object { $_.name.ToLower() })
    $extra = @($siteClients | Where-Object { $_.ToLower() -notin $configClients })
    foreach ($x in $extra) { Add-Warning "Client folder '$x' exists on the site but not in config -- applying client template. Add it to config to customise." }

    $plan = Get-SagamoreFolderPlan -Config $cfg -ExtraClients $extra
    $report = [System.Collections.Generic.List[object]]::new()

    foreach ($p in $plan) {
        $sitePath = "$libUrl/$($p.Path)"
        $folder = $null
        if ($PSCmdlet.ShouldProcess($p.Path, 'Ensure folder exists')) {
            $folder = Resolve-PnPFolder -SiteRelativePath $sitePath
        }

        if ($p.Access) {
            $result = Sync-SagamoreFolderAccess -Path $p.Path -Access $p.Access
            foreach ($k in $p.Access.Keys) {
                $report.Add([pscustomobject]@{ Folder = $p.Path; Principal = $k; Role = $p.Access[$k]; Mode = 'Unique' })
            }
            $summary = (($p.Access.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join '; ')
            if ($result -eq 'Unchanged') { Write-SagamoreLog "$($p.Path): unchanged ($summary)" -Level SKIP }
            else { Write-SagamoreLog "$($p.Path): $summary$(if ($result -eq 'Updated') { ' (changed access only)' })" -Level SUCCESS }
        } else {
            $isUnique = $folder -and (Test-SagamoreFolderUnique -Folder $folder)
            if ($isUnique -and $PSCmdlet.ShouldProcess($p.Path, 'Reset to inherit permissions (config says inherit)')) {
                Set-PnPFolderPermission -List $list -Identity $sitePath -InheritPermissions
                Write-SagamoreLog "$($p.Path): reset to inherit" -Level SUCCESS
            } else {
                Write-SagamoreLog "$($p.Path): inherits" -Level SKIP
            }
            $report.Add([pscustomobject]@{ Folder = $p.Path; Principal = '(inherits)'; Role = ''; Mode = 'Inherit' })
        }
    }

    # Locked folders (Invoices) at any depth that the config doesn't mention, e.g. created by staff or by import
    Write-SagamoreSection 'Locked folder sweep'
    $planned = @($plan | ForEach-Object { $_.Path.ToLower() })
    $rootRel = (Get-PnPProperty -ClientObject $list -Property RootFolder).ServerRelativeUrl.TrimEnd('/')
    try {
        $all = @(Get-PnPFolderItem -FolderSiteRelativeUrl "$libUrl/Clients" -ItemType Folder -Recursive -ErrorAction Stop)
    } catch { $all = @() }
    $swept = 0
    foreach ($f in $all) {
        $locked = Get-SagamoreLockedAccess -Config $cfg -FolderName $f.Name
        if (-not $locked) { continue }
        $rel = $f.ServerRelativeUrl.Substring($rootRel.Length).TrimStart('/')
        if ($rel.ToLower() -in $planned) { continue }
        $result = Sync-SagamoreFolderAccess -Path $rel -Access $locked -What 'Lock: replace permissions'
        foreach ($k in $locked.Keys) {
            $report.Add([pscustomobject]@{ Folder = $rel; Principal = $k; Role = $locked[$k]; Mode = 'Locked' })
        }
        $swept++
        if ($result -eq 'Unchanged') { Write-SagamoreLog "Locked (unchanged): $rel" -Level SKIP }
        else { Write-SagamoreLog "Locked: $rel" -Level SUCCESS }
    }
    Write-SagamoreLog "Locked folder sweep complete ($swept extra folder(s))" -Level INFO

    # --------------------------------------------------------------
    # 7. TEAMS
    # --------------------------------------------------------------
    if ($doTeams) {
        Write-SagamoreSection 'Microsoft Teams'
        $isTeam = @(Get-SagamoreProp $m365 'resourceProvisioningOptions') -contains 'Team'
        if (-not $isTeam -and -not $PermissionsOnly) {
            if ($PSCmdlet.ShouldProcess($cfg.site.title, 'Enable Microsoft Teams on the group')) {
                Invoke-SagamoreRetry -What 'Teamify group' -Attempts 8 -DelaySeconds 30 -Action { New-PnPTeamsTeam -GroupId $groupId | Out-Null }
                Write-SagamoreLog 'Team created' -Level SUCCESS
                $isTeam = $true
            }
        } elseif ($isTeam) {
            Write-SagamoreLog 'Team exists' -Level SKIP
        }

        if (-not $PermissionsOnly) {
            $owners  = @($cfg.people | Where-Object { $_.role -eq 'Owner' } | ForEach-Object { $_.upn.ToLower() }) + $adminUpns
            $roles   = @('Member') + $(if (Get-OrDefault $teamsCfg 'supportAsTeamMembers' $true) { 'Support' } else { @() })
            $members = @($cfg.people | Where-Object { $_.role -in $roles } | ForEach-Object { $_.upn.ToLower() })
            $curOwners  = Get-SagamoreGroupOwnerUpns  -GroupId $groupId
            $curMembers = Get-SagamoreGroupMemberUpns -GroupId $groupId
            foreach ($u in $owners | Where-Object { $_ -notin $curOwners }) {
                if ($PSCmdlet.ShouldProcess($u, 'Add as Team owner')) { Add-PnPMicrosoft365GroupOwner -Identity $groupId -Users $u; Write-SagamoreLog "Team owner: $u" -Level SUCCESS }
            }
            foreach ($u in ($owners + $members) | Where-Object { $_ -notin $curMembers }) {
                if (-not (Test-SagamoreUserExists -Upn $u)) { continue }
                if ($PSCmdlet.ShouldProcess($u, 'Add as Team member')) { Add-PnPMicrosoft365GroupMember -Identity $groupId -Users $u; Write-SagamoreLog "Team member: $u" -Level SUCCESS }
            }
            foreach ($u in $curMembers | Where-Object { $_ -notin ($owners + $members) }) {
                Add-Warning "$u is a Team member but not in config. Remove them from the Team if they should not be there."
            }
        }

        if ($isTeam) {
            $channels = Get-SagamoreChannelPlan -Config $cfg -ExtraClients $extra
            $existing = @{}
            foreach ($ch in @(Get-PnPTeamsChannel -Team $groupId)) { $existing[$ch.DisplayName.ToLower()] = $ch }
            $keepIds = @(@($adminUpns) + @($me) | Where-Object { $_ } | ForEach-Object { Get-SagamoreUserId -Upn $_ } | Where-Object { $_ } | ForEach-Object { $_.ToLower() })
            foreach ($c in $channels) {
                $ch = $existing[$c.Channel.ToLower()]
                if ($ch) {
                    if ($c.Type -eq 'Private' -and "$($ch.MembershipType)" -ine 'private') {
                        Add-Warning ("SILO BREACH: '$($c.Channel)' is a $($ch.MembershipType) channel, so every Team member can read it. " +
                            'Teams cannot convert it to private. Move anything needed out of it, delete the channel in Teams, then re-run this script.')
                        $report.Add([pscustomobject]@{ Folder = "Teams: $($c.Channel)"; Principal = '(all Team members)'; Role = 'SILO BREACH'; Mode = "$($ch.MembershipType)" })
                        continue
                    }
                    Write-SagamoreLog "Channel exists: $($c.Channel) ($($ch.MembershipType))" -Level SKIP
                } elseif ($PSCmdlet.ShouldProcess($c.Channel, "Create $($c.Type.ToLower()) Teams channel")) {
                    try {
                        if ($c.Type -eq 'Private') {
                            $firstOwner = @($c.Owners | Where-Object { Get-SagamoreUserId -Upn $_ })[0]
                            if (-not $firstOwner) { throw 'no Owner person exists in Entra ID to own the private channel' }
                            $ch = Invoke-SagamoreRetry -What "Create private channel $($c.Channel)" -Attempts 4 -DelaySeconds 15 -Action {
                                Add-PnPTeamsChannel -Team $groupId -DisplayName $c.Channel -ChannelType Private -OwnerUPN $firstOwner -Description "Private client channel. Only invited people can see it."
                            }
                        } else {
                            $ch = Add-PnPTeamsChannel -Team $groupId -DisplayName $c.Channel
                        }
                        Write-SagamoreLog "Created $($c.Type.ToLower()) channel: $($c.Channel)" -Level SUCCESS
                    } catch { Add-Warning "Could not create channel $($c.Channel): $($_.Exception.Message)"; continue }
                } else {
                    if ($c.Type -eq 'Private') {
                        Write-SagamoreLog "would invite to $($c.Channel): owners $($c.Owners -join ', '); members $(if ($c.Members) { $c.Members -join ', ' } else { '(none)' })" -Level PLAN
                    }
                    continue
                }

                # Private channel membership = exactly the people invited in config (installer admins are left alone).
                if ($c.Type -eq 'Private') {
                    $desired = @{}; $upnById = @{}
                    foreach ($u in @($c.Owners) + @($c.Members)) {
                        $id = Get-SagamoreUserId -Upn $u
                        if (-not $id) { Add-Warning "$u is invited to $($c.Channel) but does not exist in Entra ID."; continue }
                        $id = $id.ToLower(); $upnById[$id] = $u
                        $desired[$id] = if ($u -in $c.Owners) { 'owner' } else { 'member' }
                    }
                    try {
                        $chId = $ch.Id
                        $actual = Invoke-SagamoreRetry -What "Read members of $($c.Channel)" -Attempts 4 -DelaySeconds 15 -Action { Get-SagamoreChannelMembers -TeamId $groupId -Channel $chId }
                    } catch { Add-Warning "Could not read members of $($c.Channel): $($_.Exception.Message)"; continue }
                    # Assign first: the function returns its rows as ONE array object, so a direct `foreach (... in Compare-...)`
                    # would loop once over the whole array (or crash under StrictMode when it is empty).
                    $diffs = Compare-SagamoreChannelMembers -Desired $desired -Actual $actual -KeepIds $keepIds
                    foreach ($d in $diffs) {
                        $who = if ($upnById[$d.UserId]) { $upnById[$d.UserId] } else { $actual[$d.UserId].Name }
                        $role = if ($d.Expected -eq 'owner') { 'Owner' } else { 'Member' }
                        try {
                            switch ($d.Issue) {
                                'Missing' {
                                    if ($PSCmdlet.ShouldProcess($c.Channel, "Invite $who as $role")) {
                                        Add-PnPTeamsChannelUser -Team $groupId -Channel $ch.Id -User $who -Role $role
                                        Write-SagamoreLog "  invited $who to $($c.Channel) ($role)" -Level SUCCESS
                                    } else { Write-SagamoreLog "  WOULD INVITE: $who to $($c.Channel) ($role)" -Level PLAN }
                                }
                                'WrongRole' {
                                    if ($PSCmdlet.ShouldProcess($c.Channel, "Change $who to $role")) {
                                        Set-PnPTeamsChannelUser -Team $groupId -Channel $ch.Id -Identity $actual[$d.UserId].Member -Role $role
                                        Write-SagamoreLog "  $who is now $role in $($c.Channel)" -Level SUCCESS
                                    } else { Write-SagamoreLog "  WOULD CHANGE: $who to $role in $($c.Channel)" -Level PLAN }
                                }
                                'Unexpected' {
                                    if ($PSCmdlet.ShouldProcess($c.Channel, "Remove $who (not invited in config)")) {
                                        Remove-PnPTeamsChannelUser -Team $groupId -Channel $ch.Id -Identity $actual[$d.UserId].Member -Force
                                        Write-SagamoreLog "  removed $who from $($c.Channel) (not invited)" -Level SUCCESS
                                    } else { Write-SagamoreLog "  WOULD REMOVE: $who from private channel $($c.Channel) (not invited in config)" -Level PLAN }
                                }
                            }
                        } catch { Add-Warning "$($d.Issue) $who in $($c.Channel): $($_.Exception.Message)" }
                    }
                    foreach ($id in $desired.Keys) {
                        $report.Add([pscustomobject]@{ Folder = "Teams: $($c.Channel)"; Principal = $upnById[$id]; Role = $desired[$id]; Mode = 'Private channel' })
                    }
                }

                if ($c.Folder) {
                    $tabName = 'Client Files'
                    try {
                        $tabs = @(Get-PnPTeamsTab -Team $groupId -Channel $ch.Id | ForEach-Object DisplayName)
                        if ($tabName -in $tabs) { continue }
                        $url = "$siteUrl/" + (((@($libUrl) + ($c.Folder -split '/')) | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/')
                        if ($PSCmdlet.ShouldProcess($c.Channel, "Add '$tabName' tab -> $($c.Folder)")) {
                            Add-PnPTeamsTab -Team $groupId -Channel $ch.Id -DisplayName $tabName -Type DocumentLibrary -ContentUrl $url | Out-Null
                            Write-SagamoreLog "Tab added: $($c.Channel) -> $($c.Folder)" -Level SUCCESS
                        }
                    } catch { Add-Warning "Could not add Files tab to $($c.Channel): $($_.Exception.Message)" }
                }
            }
        }
    }

    # --------------------------------------------------------------
    # 8. REPORT
    # --------------------------------------------------------------
    Write-SagamoreSection 'Permission report'
    $csv = Join-Path $LogDirectory "permissions-$stamp.csv"
    $report | Export-Csv -Path $csv -NoTypeInformation -Encoding utf8
    Write-SagamoreLog "Report: $csv" -Level SUCCESS
    if (-not $WhatIfPreference) {
        try {
            Add-PnPFile -Path $csv -Folder "$libUrl/_Admin/Permissions-Log" | Out-Null
            Write-SagamoreLog 'Report uploaded to _Admin/Permissions-Log' -Level SUCCESS
        } catch { Add-Warning "Could not upload report: $($_.Exception.Message)" }
    }

    Write-SagamoreSection 'Done'
    if ($warnings.Count) {
        Write-SagamoreLog "$($warnings.Count) warning(s):" -Level WARN
        $warnings | ForEach-Object { Write-SagamoreLog "  - $_" -Level WARN }
    }
    Write-SagamoreLog 'Next: run ./scripts/Test-SagamoreInstall.ps1 to audit the result.' -Level INFO
    exit 0
}
catch {
    Write-SagamoreLog "FATAL: $($_.Exception.Message)" -Level ERROR
    Write-SagamoreLog $_.ScriptStackTrace -Level ERROR
    exit 1
}
