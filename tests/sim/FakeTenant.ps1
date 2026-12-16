# In-memory simulation of the parts of SharePoint Online / Entra ID / Teams that the Sagamore scripts touch.
# Defines GLOBAL functions with the same names as the PnP cmdlets; PowerShell resolves functions before cmdlets,
# so the real scripts run unchanged against this fake. Every write is recorded in $global:T.Ops.
Set-StrictMode -Version Latest

function global:New-FakeTenant {
    param([string[]]$Users, [string]$Me, [string]$TenantName = 'sagamorealliance')
    $u = [ordered]@{}; foreach ($x in $Users) { $u[$x.ToLower()] = [guid]::NewGuid().ToString() }
    $global:T = @{
        Name = $TenantName; Me = $Me.ToLower(); Users = $u
        SecGroups = [ordered]@{}            # displayName -> @{ id; nick; members = List[upn] }
        M365 = $null                         # @{ id; alias; owners; members; isTeam }
        SiteUrl = $null; Lib = $null; Folders = [ordered]@{}; RoleDefs = @('Full Control', 'Design', 'Edit', 'Contribute', 'Read')
        Channels = [ordered]@{}; Files = [ordered]@{}; Sharing = $null; Versions = $null
        Ops = [System.Collections.Generic.List[string]]::new()
        AddCurrentUserOnBreak = $false       # simulate SharePoint adding the caller when inheritance is broken without copy
        Connected = $null
    }
}
function global:Add-Op([string]$s) { $global:T.Ops.Add($s) }
function global:New-RA { [ordered]@{} }
function global:Add-RARole($ra, [string]$login, [string]$title, [string]$role) {
    $k = $login.ToLower()
    if (-not $ra.Contains($k)) { $ra[$k] = @{ Title = $title; Roles = [System.Collections.Generic.List[string]]::new() } }
    if ($role -notin $ra[$k].Roles) { $ra[$k].Roles.Add($role) }
}
function global:Copy-RA($ra) { $n = New-RA; foreach ($k in $ra.Keys) { foreach ($r in $ra[$k].Roles) { Add-RARole $n $k $ra[$k].Title $r } }; $n }
function global:Get-UserByUpn([string]$upn) { $k = $upn.ToLower(); if ($global:T.Users.Contains($k)) { $global:T.Users[$k] } else { $null } }
function global:Get-UpnById([string]$id) { foreach ($k in $global:T.Users.Keys) { if ($global:T.Users[$k] -eq $id) { return $k } }; $null }

# ---------- securable objects ----------
function global:New-Securable([hashtable]$S) {
    $o = [pscustomobject]@{ S = $S }
    $o | Add-Member -MemberType ScriptProperty -Name HasUniqueRoleAssignments -Value { $this.S.Unique }
    $o
}
function global:Get-EffectiveRA([string]$path) {
    # walk up from a folder path (lower, library-relative) to the nearest unique securable
    $cur = $path
    while ($cur) {
        if ($global:T.Folders.Contains($cur) -and $global:T.Folders[$cur].Item.Unique) { return $global:T.Folders[$cur].Item.RA }
        $i = $cur.LastIndexOf('/'); $cur = if ($i -lt 0) { '' } else { $cur.Substring(0, $i) }
    }
    if ($global:T.Lib.Unique) { return $global:T.Lib.RA }
    return $global:T.SiteRA
}
function global:Resolve-LoginForPrincipal([string]$p) {
    if ($p -like 'c:0t.c|tenant|*') {
        $id = $p.Split('|')[-1]
        $g = $global:T.SecGroups.Values | Where-Object { $_.id -eq $id }
        if (-not $g) { throw "The specified user $p could not be found." }
        return @{ Login = $p.ToLower(); Title = $g.name }
    }
    if (-not (Get-UserByUpn $p)) { throw "The specified user $p could not be found." }
    return @{ Login = "i:0#.f|membership|$($p.ToLower())"; Title = $p }
}
function global:ConvertTo-LibRel([string]$siteRel) {
    # 'Shared Documents/Clients/X' -> 'clients/x'
    $p = ($siteRel -replace '\\', '/').Trim('/')
    if (-not $p.StartsWith('Shared Documents', 'OrdinalIgnoreCase')) { throw "Folder $siteRel is not in the library" }
    $p.Substring('Shared Documents'.Length).Trim('/').ToLower()
}
function global:New-FolderObject([string]$rel) {
    $f = $global:T.Folders[$rel]
    $o = [pscustomobject]@{ Name = $f.Name; ServerRelativeUrl = "/sites/$($global:T.M365.alias)/Shared Documents/$($f.Path)"; ListItemAllFields = (New-Securable $f.Item) }
    $o
}
function global:Ensure-Folder([string]$rel, [string]$display) {
    $parts = $display.Split('/')
    for ($i = 0; $i -lt $parts.Count; $i++) {
        $d = ($parts[0..$i]) -join '/'; $k = $d.ToLower()
        if (-not $global:T.Folders.Contains($k)) {
            $global:T.Folders[$k] = @{ Name = $parts[$i]; Path = $d; Item = @{ Unique = $false; RA = (New-RA); Rel = $k } }
            Add-Op "folder+ $d"
        }
    }
}

# ---------- Connect ----------
function global:Connect-PnPOnline { [CmdletBinding()] param([string]$Url, [string]$ClientId, [string]$Tenant, [switch]$Interactive)
    if ($ClientId -notmatch '^[0-9a-f-]{36}$') { throw 'bad client id' }
    $global:T.Connected = $Url
}
function global:Invoke-PnPQuery { [CmdletBinding()] param() }

# ---------- Graph ----------
function global:Invoke-PnPGraphMethod { [CmdletBinding()] param([string]$Url, [switch]$All)
    $T = $global:T
    if ($Url -like 'me?*') { return @{ userPrincipalName = $T.Me } }
    if ($Url -match "^users/([^?]+)\?") {
        $upn = [uri]::UnescapeDataString($Matches[1]); $id = Get-UserByUpn $upn
        if (-not $id) { throw "Resource '$upn' does not exist or one of its queried reference-property objects are not present." }
        return @{ id = $id }
    }
    if ($Url -match "^groups\?\`$filter=displayName eq '(.+?)'&") {
        $n = $Matches[1].Replace("''", "'")
        $v = @($T.SecGroups.Values | Where-Object { $_.name -eq $n } | ForEach-Object { @{ id = $_.id; displayName = $_.name; securityEnabled = $true; mailEnabled = $false; groupTypes = @() } })
        return @{ value = $v }
    }
    if ($Url -match "^groups\?\`$filter=mailNickname eq '(.+?)'&") {
        $n = $Matches[1].Replace("''", "'")
        $v = @()
        if ($T.M365 -and $T.M365.alias -eq $n) { $v += @{ id = $T.M365.id; displayName = $T.M365.title; mailNickname = $T.M365.alias; groupTypes = @('Unified'); resourceProvisioningOptions = @(if ($T.M365.isTeam) { 'Team' }) } }
        $v += @($T.SecGroups.Values | Where-Object { $_.nick -eq $n } | ForEach-Object { @{ id = $_.id; displayName = $_.name; mailNickname = $_.nick; groupTypes = @(); resourceProvisioningOptions = @() } })
        return @{ value = $v }
    }
    if ($Url -match '^groups/([^/]+)/(members|owners)\?') {
        $id = $Matches[1]; $kind = $Matches[2]
        $list = if ($T.M365 -and $T.M365.id -eq $id) { $T.M365[$kind] } else { ($T.SecGroups.Values | Where-Object { $_.id -eq $id }).members }
        return @{ value = @($list | ForEach-Object { @{ id = (Get-UserByUpn $_); userPrincipalName = $_ } }) }
    }
    throw "FAKE: unhandled Graph URL $Url"
}

# ---------- Entra groups ----------
function global:New-PnPEntraIDGroup { [CmdletBinding()] param([string]$DisplayName, [string]$Description, [string]$MailNickname, [switch]$IsSecurityEnabled)
    $g = @{ id = [guid]::NewGuid().ToString(); name = $DisplayName; nick = $MailNickname; members = [System.Collections.Generic.List[string]]::new() }
    $global:T.SecGroups[$DisplayName] = $g; Add-Op "secgroup+ $DisplayName"
    [pscustomobject]@{ Id = $g.id; DisplayName = $DisplayName }
}
function global:Add-PnPEntraIDGroupMember { [CmdletBinding()] param($Identity, [string[]]$Users)
    $g = $global:T.SecGroups.Values | Where-Object { $_.id -eq $Identity }
    foreach ($u in $Users) { if (-not (Get-UserByUpn $u)) { throw "user $u not found" }; if ($u.ToLower() -notin $g.members) { $g.members.Add($u.ToLower()); Add-Op "secmember+ $($g.name) $u" } }
}
function global:Remove-PnPEntraIDGroup { [CmdletBinding()] param($Identity)
    $k = @($global:T.SecGroups.Keys | Where-Object { $global:T.SecGroups[$_].id -eq $Identity })[0]; $global:T.SecGroups.Remove($k); Add-Op "secgroup- $k"
}

# ---------- Site ----------
function global:New-PnPSite { [CmdletBinding()] param([string]$Type, [string]$Title, [string]$Alias, [string[]]$Owners, [switch]$Wait)
    foreach ($o in $Owners) { if (-not (Get-UserByUpn $o)) { throw "Owner $o not found" } }
    $global:T.M365 = @{ id = [guid]::NewGuid().ToString(); alias = $Alias; title = $Title; isTeam = $false
        owners = [System.Collections.Generic.List[string]]::new(); members = [System.Collections.Generic.List[string]]::new() }
    foreach ($o in $Owners) { $global:T.M365.owners.Add($o.ToLower()); $global:T.M365.members.Add($o.ToLower()) }
    $global:T.SiteRA = New-RA
    Add-RARole $global:T.SiteRA "$Alias Owners" "$Alias Owners" 'Full Control'
    Add-RARole $global:T.SiteRA "$Alias Members" "$Alias Members" 'Edit'
    Add-RARole $global:T.SiteRA "$Alias Visitors" "$Alias Visitors" 'Read'
    $global:T.Lib = @{ Unique = $false; RA = (New-RA) }
    Add-Op "site+ $Alias"
    "https://$($global:T.Name).sharepoint.com/sites/$Alias"
}
function global:Set-PnPSite { [CmdletBinding()] param($SharingCapability, [switch]$DisableSharingForNonOwners)
    $global:T.Sharing = "$SharingCapability"; Add-Op "sharing $SharingCapability"
}
function global:Get-PnPList { [CmdletBinding()] param([string[]]$Includes)
    $l = New-Securable $global:T.Lib
    $l | Add-Member NoteProperty BaseTemplate 101
    $l | Add-Member NoteProperty RootFolder ([pscustomobject]@{ ServerRelativeUrl = "/sites/$($global:T.M365.alias)/Shared Documents" })
    $l | Add-Member NoteProperty Title 'Documents'
    $form = [pscustomobject]@{ BaseTemplate = 101; Title = 'Form Templates'; RootFolder = [pscustomobject]@{ ServerRelativeUrl = "/sites/$($global:T.M365.alias)/FormServerTemplates" } }
    @($l, $form)
}
function global:Set-PnPList { [CmdletBinding()] param($Identity, $EnableVersioning, $MajorVersions, [switch]$BreakRoleInheritance, [switch]$CopyRoleAssignments)
    if ($BreakRoleInheritance) {
        $global:T.Lib.Unique = $true
        $global:T.Lib.RA = if ($CopyRoleAssignments) { Copy-RA $global:T.SiteRA } else { New-RA }
        Add-Op 'lib break'
    }
    if ($null -ne $MajorVersions) { $global:T.Versions = $MajorVersions; Add-Op "versions $MajorVersions" }
}
function global:Get-PnPGroup { [CmdletBinding()] param([switch]$AssociatedOwnerGroup)
    $n = "$($global:T.M365.alias) Owners"; [pscustomobject]@{ LoginName = $n; Title = $n }
}
function global:Get-PnPRoleDefinition { [CmdletBinding()] param($Identity)
    if ($Identity -notin $global:T.RoleDefs) { throw "Role definition $Identity not found" }; [pscustomobject]@{ Name = $Identity }
}
function global:Add-PnPRoleDefinition { [CmdletBinding()] param($RoleName, $Clone, $Exclude, $Description)
    $global:T.RoleDefs += $RoleName; Add-Op "roledef+ $RoleName"
}
function global:Get-PnPProperty { [CmdletBinding()] param($ClientObject, [string[]]$Property)
    if ($Property.Count -gt 1) { return }
    switch ($Property[0]) {
        'RoleAssignments' {
            $S = $ClientObject.S
            # Like SharePoint: an object that inherits reports the role assignments it inherits.
            $src = if ($S.Unique) { $S.RA } elseif ($S.Contains('Rel')) { Get-EffectiveRA $S.Rel } elseif ($global:T.Lib -and $S -eq $global:T.Lib) { $global:T.SiteRA } else { New-RA }
            foreach ($k in @($src.Keys)) {
                $ra = [pscustomobject]@{ Member = [pscustomobject]@{ LoginName = $k; Title = $src[$k].Title }
                    RoleDefinitionBindings = @($src[$k].Roles | ForEach-Object { [pscustomobject]@{ Name = $_ } }); PrincipalId = 1; _S = $S; _K = $k }
                $ra | Add-Member ScriptMethod DeleteObject { $this._S.RA.Remove($this._K); Add-Op "ra- $($this._K)" }
                $ra
            }
        }
        default { $ClientObject.$($Property[0]) }
    }
}
function global:Set-PnPListPermission { [CmdletBinding()] param($Identity, $Group, $User, $AddRole)
    if ($AddRole -notin $global:T.RoleDefs) { throw "role $AddRole missing" }
    if (-not $global:T.Lib.Unique) { $global:T.Lib.Unique = $true; $global:T.Lib.RA = Copy-RA $global:T.SiteRA }
    if ($Group) { Add-RARole $global:T.Lib.RA $Group.LoginName $Group.Title $AddRole; Add-Op "lib ra+ $($Group.LoginName)=$AddRole" }
    else { $p = Resolve-LoginForPrincipal $User; Add-RARole $global:T.Lib.RA $p.Login $p.Title $AddRole; Add-Op "lib ra+ $($p.Login)=$AddRole" }
}

# ---------- Folders ----------
function global:Resolve-PnPFolder { [CmdletBinding()] param([string]$SiteRelativePath)
    $rel = ConvertTo-LibRel $SiteRelativePath
    $display = ($SiteRelativePath -replace '\\', '/').Trim('/').Substring('Shared Documents'.Length).Trim('/')
    Ensure-Folder $rel $display
    New-FolderObject $rel
}
function global:Get-PnPFolder { [CmdletBinding()] param([string]$Url)
    $rel = ConvertTo-LibRel $Url
    if (-not $global:T.Folders.Contains($rel)) { throw "File Not Found: $Url" }
    New-FolderObject $rel
}
function global:Get-PnPFolderItem { [CmdletBinding()] param([string]$FolderSiteRelativeUrl, [string]$ItemType, [switch]$Recursive)
    $rel = ConvertTo-LibRel $FolderSiteRelativeUrl
    if (-not $global:T.Folders.Contains($rel)) { throw "File Not Found: $FolderSiteRelativeUrl" }
    $depth = $rel.Split('/').Count
    foreach ($k in @($global:T.Folders.Keys)) {
        if (-not $k.StartsWith("$rel/")) { continue }
        $d = $k.Split('/').Count
        if ($Recursive -or $d -eq $depth + 1) { New-FolderObject $k }
    }
}
function global:Set-PnPFolderPermission { [CmdletBinding()] param($List, $Identity, $Group, $User, $AddRole, $RemoveRole, [switch]$ClearExisting, [switch]$InheritPermissions)
    $rel = ConvertTo-LibRel $Identity
    if (-not $global:T.Folders.Contains($rel)) { throw "File Not Found: $Identity" }
    $it = $global:T.Folders[$rel].Item
    if ($InheritPermissions) { $it.Unique = $false; $it.RA = New-RA; Add-Op "folder inherit $rel"; return }
    if ($RemoveRole) {
        if (-not $it.Unique) { throw "FAKE: RemoveRole on a folder that inherits ($rel)" }
        $login = (& { if ($Group) { $Group.LoginName } else { (Resolve-LoginForPrincipal $User).Login } }).ToLower()
        if ($it.RA.Contains($login)) {
            $null = $it.RA[$login].Roles.Remove($RemoveRole)
            if ($it.RA[$login].Roles.Count -eq 0) { $it.RA.Remove($login) }
        }
        Add-Op "folder ra- $rel $login=$RemoveRole"
        if (-not $AddRole) { return }
    }
    if ($AddRole -notin $global:T.RoleDefs) { throw "role $AddRole missing" }
    if (-not $it.Unique -or $ClearExisting) {
        $parentRel = if ($rel.Contains('/')) { $rel.Substring(0, $rel.LastIndexOf('/')) } else { '' }
        $it.RA = if ($ClearExisting) { New-RA } else { Copy-RA (Get-EffectiveRA $parentRel) }
        Add-Op "folder $(if ($ClearExisting) { 'clear' } else { 'break' }) $rel"
        $it.Unique = $true
        if ($ClearExisting -and $global:T.AddCurrentUserOnBreak) { Add-RARole $it.RA "i:0#.f|membership|$($global:T.Me)" $global:T.Me 'Full Control' }
    }
    if ($Group) { Add-RARole $it.RA $Group.LoginName $Group.Title $AddRole; Add-Op "folder ra+ $rel $($Group.LoginName)=$AddRole" }
    else { $p = Resolve-LoginForPrincipal $User; Add-RARole $it.RA $p.Login $p.Title $AddRole; Add-Op "folder ra+ $rel $($p.Login)=$AddRole" }
}
function global:Add-PnPFile { [CmdletBinding()] param([string]$Path, [string]$Folder)
    $rel = ConvertTo-LibRel $Folder
    if (-not $global:T.Folders.Contains($rel)) { throw "Folder not found: $Folder" }
    $name = Split-Path $Path -Leaf
    $global:T.Files["$rel/$($name.ToLower())"] = (Get-Item $Path).Length; Add-Op "file+ $rel/$name"
    [pscustomobject]@{ Name = $name }
}
function global:Get-PnPFile { [CmdletBinding()] param([string]$Url, [switch]$AsListItem)
    $p = ($Url -replace '\\', '/').Trim('/'); $i = $p.LastIndexOf('/')
    $k = (ConvertTo-LibRel $p.Substring(0, $i)) + '/' + $p.Substring($i + 1).ToLower()
    if ($global:T.Files.Contains($k)) { return @{ File_x0020_Size = $global:T.Files[$k] } }
    return $null
}

# ---------- Microsoft 365 group / Teams ----------
function global:Add-PnPMicrosoft365GroupOwner { [CmdletBinding()] param($Identity, [string[]]$Users)
    foreach ($u in $Users) { if (-not (Get-UserByUpn $u)) { throw "Owner $u not found in directory" }; if ($u.ToLower() -notin $global:T.M365.owners) { $global:T.M365.owners.Add($u.ToLower()); Add-Op "m365owner+ $u" } }
}
function global:Add-PnPMicrosoft365GroupMember { [CmdletBinding()] param($Identity, [string[]]$Users)
    foreach ($u in $Users) { if (-not (Get-UserByUpn $u)) { throw "Member $u not found" }; if ($u.ToLower() -notin $global:T.M365.members) { $global:T.M365.members.Add($u.ToLower()); Add-Op "m365member+ $u" } }
}
function global:Remove-PnPMicrosoft365Group { [CmdletBinding()] param($Identity)
    $global:T.M365 = $null; $global:T.Folders.Clear(); $global:T.Channels.Clear(); Add-Op 'm365-'
}
function global:New-PnPTeamsTeam { [CmdletBinding()] param($GroupId)
    $global:T.M365.isTeam = $true
    $global:T.Channels['general'] = @{ Id = '19:general'; DisplayName = 'General'; MembershipType = 'standard'; Members = [ordered]@{}; Tabs = @() }
    Add-Op 'team+'
}
function global:New-ChannelObject($c) { [pscustomobject]@{ Id = $c.Id; DisplayName = $c.DisplayName; MembershipType = $c.MembershipType } }
function global:Get-ChannelState($Channel) { $id = if ($Channel -is [string]) { $Channel } else { $Channel.Id }; $global:T.Channels.Values | Where-Object { $_.Id -eq $id } }
function global:Get-PnPTeamsChannel { [CmdletBinding()] param($Team)
    foreach ($c in $global:T.Channels.Values) { New-ChannelObject $c }
}
function global:Add-PnPTeamsChannel { [CmdletBinding()] param($Team, [string]$DisplayName, $ChannelType = 'Standard', [string]$OwnerUPN, [string]$Description)
    if (-not $global:T.M365.isTeam) { throw 'Not a team' }
    if ($global:T.Channels.Contains($DisplayName.ToLower())) { throw 'Channel name already existed' }
    $c = @{ Id = "19:$([guid]::NewGuid().ToString('n'))"; DisplayName = $DisplayName; MembershipType = "$ChannelType".ToLower(); Members = [ordered]@{}; Tabs = [System.Collections.Generic.List[string]]::new() }
    if ($c.MembershipType -eq 'private') {
        $id = Get-UserByUpn $OwnerUPN; if (-not $id) { throw "Owner $OwnerUPN not found" }
        if ($OwnerUPN.ToLower() -notin $global:T.M365.members) { throw "Owner $OwnerUPN is not a member of the team" }
        $c.Members[$id] = 'owner'
    } else {
        Ensure-Folder $DisplayName.ToLower() $DisplayName   # standard channels get a folder at the library root
    }
    $global:T.Channels[$DisplayName.ToLower()] = $c; Add-Op "channel+ $DisplayName ($($c.MembershipType))"
    New-ChannelObject $c
}
function global:Get-PnPTeamsChannelUser { [CmdletBinding()] param($Team, $Channel)
    $c = Get-ChannelState $Channel
    foreach ($id in @($c.Members.Keys)) {
        $upn = Get-UpnById $id
        [pscustomobject]@{ Id = "m-$id"; UserId = $id; Email = $upn; DisplayName = $upn; Roles = @(if ($c.Members[$id] -eq 'owner') { 'owner' }) }
    }
}
function global:Add-PnPTeamsChannelUser { [CmdletBinding()] param($Team, $Channel, [string]$User, [string]$Role)
    $c = Get-ChannelState $Channel; $id = Get-UserByUpn $User
    if (-not $id) { throw "User $User not found" }
    if ($User.ToLower() -notin $global:T.M365.members) { throw "User $User is not a member of the team, so cannot be added to a private channel" }
    $c.Members[$id] = $Role.ToLower(); Add-Op "chanmember+ $($c.DisplayName) $User $Role"
}
function global:Set-PnPTeamsChannelUser { [CmdletBinding()] param($Team, $Channel, $Identity, [string]$Role)
    $c = Get-ChannelState $Channel; $c.Members[$Identity.UserId] = $Role.ToLower(); Add-Op "chanrole $($c.DisplayName) $($Identity.Email) $Role"
}
function global:Remove-PnPTeamsChannelUser { [CmdletBinding()] param($Team, $Channel, $Identity, [switch]$Force)
    $c = Get-ChannelState $Channel; $c.Members.Remove($Identity.UserId); Add-Op "chanmember- $($c.DisplayName) $($Identity.Email)"
}
function global:Get-PnPTeamsTab { [CmdletBinding()] param($Team, $Channel)
    $c = Get-ChannelState $Channel; foreach ($t in $c.Tabs) { [pscustomobject]@{ DisplayName = $t } }
}
function global:Add-PnPTeamsTab { [CmdletBinding()] param($Team, $Channel, [string]$DisplayName, $Type, [string]$ContentUrl)
    $c = Get-ChannelState $Channel; $c.Tabs.Add($DisplayName); $c.TabUrl = $ContentUrl; Add-Op "tab+ $($c.DisplayName) -> $ContentUrl"
}
