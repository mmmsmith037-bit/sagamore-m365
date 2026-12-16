# Drives the REAL Sagamore scripts against the in-memory fake tenant (FakeTenant.ps1), end to end. No tenant, no sign-in.
# Exit code 0 = every check passed. Run by tests/Simulation.Tests.ps1, or directly: pwsh -File tests/sim/Run-Scenarios.ps1
param([string]$Repo = (Join-Path $PSScriptRoot '..' '..'))
$Repo = (Resolve-Path $Repo).Path
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'FakeTenant.ps1')
Set-StrictMode -Off

$work = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-sim-' + [guid]::NewGuid().ToString('n'))
New-Item -ItemType Directory $work | Out-Null
$logs = Join-Path $work 'logs'
$cfgPath = Join-Path $work 'sagamore.config.json'
$cfg = Get-Content (Join-Path $Repo 'config/sagamore.config.example.json') -Raw | ConvertFrom-Json -AsHashtable
$cfg.tenant.clientId = '11111111-2222-3333-4444-555555555555'
$cfg | ConvertTo-Json -Depth 20 | Set-Content $cfgPath -Encoding utf8
$people = @($cfg.people | ForEach-Object upn) + 'marshall@sagamorealliance.com'
New-FakeTenant -Users $people -Me 'marshall@sagamorealliance.com'

$script:pass = 0; $script:fail = 0
function Check([string]$Label, [scriptblock]$Cond) {
    $ok = $false; try { $ok = [bool](& $Cond) } catch { $ok = $false; $Label += " (threw: $($_.Exception.Message))" }
    if ($ok) { $script:pass++; Write-Host "    PASS $Label" -ForegroundColor Green } else { $script:fail++; Write-Host "    FAIL $Label" -ForegroundColor Red }
}
function Step([string]$Title, [string]$Script, [hashtable]$Params = @{}) {
    $global:T.Ops.Clear()
    $out = Join-Path $work ("step-{0:D2}.txt" -f (++$script:n))
    $global:LASTEXITCODE = 0
    $p = @{ ConfigPath = $cfgPath }; foreach ($k in $Params.Keys) { $p[$k] = $Params[$k] }
    try { & (Join-Path $Repo "scripts/$Script") @p *> $out } catch { "UNCAUGHT: $($_.Exception.Message)" | Add-Content $out; $global:LASTEXITCODE = 1 }
    $code = $LASTEXITCODE
    $text = Get-Content $out -Raw
    Write-Host ("[{0:D2}] {1}  -> exit {2}, {3} tenant change(s)   ({4})" -f $script:n, $Title, $code, $global:T.Ops.Count, $out) -ForegroundColor Cyan
    [pscustomobject]@{ Code = $code; Text = $text; Ops = @($global:T.Ops) }
}
function Save-Cfg { $cfg | ConvertTo-Json -Depth 20 | Set-Content $cfgPath -Encoding utf8 }
function FolderRA([string]$p) { $f = $global:T.Folders[$p.ToLower()]; if ($f.Item.Unique) { $f.Item.RA } else { $null } }
function RoleOf($ra, [string]$login) { $k = $login.ToLower(); if ($ra -and $ra.Contains($k)) { ($ra[$k].Roles -join ',') } else { $null } }
function ChanMembers([string]$name) { $c = $global:T.Channels[$name.ToLower()]; $h = @{}; foreach ($id in $c.Members.Keys) { $h[(Get-UpnById $id)] = $c.Members[$id] }; $h }
$gid = { param($k) $global:T.SecGroups[$cfg.groups[$k]].id }
$claim = { param($k) "c:0t.c|tenant|$(& $gid $k)" }
$u = { param($upn) "i:0#.f|membership|$upn" }
$ownersSp = 'SagamoreAlliance Owners'

# ---------------------------------------------------------------- 1. WhatIf on an empty tenant
$r = Step 'Install -WhatIf on an empty tenant' 'Install-Sagamore.ps1' @{ WhatIf = $true; LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'no tenant changes' { $r.Ops.Count -eq 0 }
Check 'explains the site does not exist yet' { $r.Text -match 'site does not exist yet' }

# ---------------------------------------------------------------- 2. Full install
$r = Step 'Full install' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'three security groups with the right members' {
    (($global:T.SecGroups['Sagamore-Owner'].members) -join ',') -eq 'joe@sagamorealliance.com' -and
    (($global:T.SecGroups['Sagamore-Member'].members | Sort-Object) -join ',') -eq 'jacquelin@sagamorealliance.com,laci@sagamorealliance.com' -and
    (($global:T.SecGroups['Sagamore-Support'].members | Sort-Object) -join ',') -eq 'support1@sagamorealliance.com,support2@sagamorealliance.com' }
Check 'site + Team created, admin is a group owner' { $global:T.M365.isTeam -and 'marshall@sagamorealliance.com' -in $global:T.M365.owners -and 'joe@sagamorealliance.com' -in $global:T.M365.owners }
Check 'all people are Team members' { -not @($people | Where-Object { $_ -notin $global:T.M365.members }).Count }
Check 'sharing + versioning set' { $global:T.Sharing -eq 'ExistingExternalUserSharingOnly' -and $global:T.Versions -eq 50 }
Check 'Add Only permission level created' { 'Add Only' -in $global:T.RoleDefs }
Check 'library: exactly site owners FC, Owner FC, Member Edit, Support Read (site Members/Visitors removed)' {
    $ra = $global:T.Lib.RA
    $ra.Count -eq 4 -and (RoleOf $ra $ownersSp) -eq 'Full Control' -and (RoleOf $ra (& $claim 'Owner')) -eq 'Full Control' -and
    (RoleOf $ra (& $claim 'Member')) -eq 'Edit' -and (RoleOf $ra (& $claim 'Support')) -eq 'Read' }
Check '_Admin is Owner only' { $ra = FolderRA '_Admin'; $ra.Count -eq 2 -and (RoleOf $ra (& $claim 'Owner')) -eq 'Full Control' }
Check 'Internal/HR has no Support' { $ra = FolderRA 'Internal/HR'; (RoleOf $ra (& $claim 'Support')) -eq $null -and (RoleOf $ra (& $claim 'Member')) -eq 'Edit' }
Check 'Clients/Meridian-Group: Owner + Jacquelin Edit + Support1 Read only' {
    $ra = FolderRA 'Clients/Meridian-Group'
    $ra.Count -eq 4 -and (RoleOf $ra (& $u 'jacquelin@sagamorealliance.com')) -eq 'Edit' -and (RoleOf $ra (& $u 'support1@sagamorealliance.com')) -eq 'Read' -and
    (RoleOf $ra (& $claim 'Member')) -eq $null -and (RoleOf $ra (& $claim 'Support')) -eq $null }
Check 'every client Invoices folder is Owner-only' {
    foreach ($c in 'Meridian-Group', 'Hartwell-Inc') { $ra = FolderRA "Clients/$c/Invoices"; if ($ra.Count -ne 2 -or (RoleOf $ra (& $claim 'Owner')) -ne 'Full Control') { return $false } }; $true }
Check 'Deliverables: Laci Add Only' { (RoleOf (FolderRA 'Clients/Meridian-Group/Project-BrandRefresh/Deliverables') (& $u 'laci@sagamorealliance.com')) -eq 'Add Only' }
Check '_ClientShared inherits' { $null -eq (FolderRA 'Clients/Meridian-Group/_ClientShared') }
Check 'Internal standard channel + private client channels' {
    $global:T.Channels['internal'].MembershipType -eq 'standard' -and $global:T.Channels['meridian-group'].MembershipType -eq 'private' -and $global:T.Channels['hartwell-inc'].MembershipType -eq 'private' }
Check 'Meridian channel = joe owner, jacquelin + support1 members' {
    $m = ChanMembers 'Meridian-Group'; $m.Count -eq 3 -and $m['joe@sagamorealliance.com'] -eq 'owner' -and $m['jacquelin@sagamorealliance.com'] -eq 'member' -and $m['support1@sagamorealliance.com'] -eq 'member' }
Check 'Laci (subfolder only) NOT in Meridian channel' { -not (ChanMembers 'Meridian-Group').ContainsKey('laci@sagamorealliance.com') }
Check 'Client Files tabs point at the client folders' { $global:T.Channels['hartwell-inc'].TabUrl -eq 'https://sagamorealliance.sharepoint.com/sites/SagamoreAlliance/Shared%20Documents/Clients/Hartwell-Inc' }
Check 'permission CSV written + uploaded' { (Get-ChildItem $logs -Filter 'permissions-*.csv').Count -ge 1 -and @($global:T.Files.Keys | Where-Object { $_ -like '_admin/permissions-log/*' }).Count -eq 1 }
Check 'no warnings' { $r.Text -notmatch '\[WARN' }
if ($r.Text -match '\[WARN|\[ERROR') { ($r.Text -split "`n" | Where-Object { $_ -match '\[WARN|\[ERROR' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }

# ---------------------------------------------------------------- 3. Audit
$r = Step 'Audit after install' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0 (tenant matches config)' { $r.Code -eq 0 }
Check 'audit made no changes' { $r.Ops.Count -eq 0 }
if ($r.Code -ne 0) { ($r.Text -split "`n" | Where-Object { $_ -match 'FAIL' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }

# ---------------------------------------------------------------- 4. Idempotent re-run
$before = ($global:T.Lib.RA | ConvertTo-Json -Depth 5)
$r = Step 'Full install again (idempotent)' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'no new groups/channels/members/tabs' { -not @($r.Ops | Where-Object { $_ -match '^(secgroup\+|site\+|team\+|channel\+|chanmember|m365|tab\+|roledef\+)' }).Count }
Check 'library permissions unchanged' { ($global:T.Lib.RA | ConvertTo-Json -Depth 5) -eq $before }
Check 'folders that already match are not touched at all (no access gap)' { -not @($r.Ops | Where-Object { $_ -match '^(folder |ra- )' }).Count }
if (@($r.Ops | Where-Object { $_ -match '^(folder |ra- )' }).Count) { $r.Ops | Where-Object { $_ -match '^(folder |ra- )' } | Select-Object -First 5 | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }
Check 'log says the folders were unchanged' { $r.Text -match 'SKIP.*Clients/Meridian-Group: unchanged' }
$r = Step 'Audit after re-run' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0' { $r.Code -eq 0 }
$r = Step 'Preview when everything already matches' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; WhatIf = $true; LogDirectory = $logs }
Check 'Preview lists no removals, changes or invites (no noise)' { $r.Code -eq 0 -and $r.Text -notmatch 'WOULD (REMOVE|CHANGE|INVITE)' }
if ($r.Text -match 'WOULD') { ($r.Text -split "`n" | Where-Object { $_ -match 'WOULD' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }

# ---------------------------------------------------------------- 5. Drift
$global:T.Channels['meridian-group'].Members[(Get-UserByUpn 'laci@sagamorealliance.com')] = 'member'        # someone added Laci by hand
Add-RARole $global:T.Folders['clients/hartwell-inc'].Item.RA (& $claim 'Member') 'Sagamore-Member' 'Read'       # whole Member group on a client
Ensure-Folder 'clients/meridian-group/project-brandrefresh/invoices' 'Clients/Meridian-Group/Project-BrandRefresh/Invoices'  # staff-made Invoices folder
Ensure-Folder 'clients/blue-ridge' 'Clients/Blue-Ridge'                                                         # client folder made by hand, not in config
Add-RARole $global:T.Lib.RA (& $u 'laci@sagamorealliance.com') 'laci@sagamorealliance.com' 'Full Control'      # hand-granted library access
$r = Step 'Audit with drift' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 1' { $r.Code -eq 1 }
Check 'reports Laci unexpected in Meridian channel' { $r.Text -match 'Meridian-Group.*Unexpected laci' }
Check 'reports Member group on Hartwell' { $r.Text -match 'FAIL.*Clients/Hartwell-Inc .*Unexpected' }
Check 'reports unlocked staff Invoices folder' { $r.Text -match 'FAIL.*Project-BrandRefresh/Invoices' }
Check 'warns about Blue-Ridge' { $r.Text -match 'WARN.*Clients/Blue-Ridge' }

$snap = $global:T.Ops.Count
$r = Step 'PermissionsOnly -WhatIf with drift' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; WhatIf = $true; LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'WhatIf changed nothing in the tenant (folders included)' { $r.Ops.Count -eq 0 }
if ($r.Ops.Count) { $r.Ops | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }
Check 'Preview lists the hand-granted library access it would remove' { $r.Text -match 'WOULD REMOVE: laci@sagamorealliance.com \(Full Control\) from library' }
Check 'Preview lists the Member group it would remove from a client folder' { $r.Text -match 'WOULD REMOVE: Sagamore-Member \(Read\) from Clients/Hartwell-Inc' }
Check 'Preview lists who loses access when the staff Invoices folder is locked' { $r.Text -match 'WOULD REMOVE: .*jacquelin.* from Clients/Meridian-Group/Project-BrandRefresh/Invoices' }
Check 'Preview lists the channel member it would remove' { $r.Text -match 'WOULD REMOVE: laci@sagamorealliance.com from private channel Meridian-Group' }
Check 'Preview does not flag the installer account' { $r.Text -notmatch 'WOULD REMOVE: marshall' }
if ($env:SAG_SIM_SHOW) { ($r.Text -split "`n" | Where-Object { $_ -match 'WOULD' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor DarkCyan } }


$r = Step 'PermissionsOnly (fix drift)' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'Laci removed from Meridian channel' { -not (ChanMembers 'Meridian-Group').ContainsKey('laci@sagamorealliance.com') }
Check 'hand-granted library access removed' { (RoleOf $global:T.Lib.RA (& $u 'laci@sagamorealliance.com')) -eq $null }
Check 'Member group gone from Hartwell' { (RoleOf (FolderRA 'Clients/Hartwell-Inc') (& $claim 'Member')) -eq $null }
Check 'staff Invoices folder locked' { $ra = FolderRA 'Clients/Meridian-Group/Project-BrandRefresh/Invoices'; $ra -and $ra.Count -eq 2 }
Check 'Blue-Ridge gets template: Owner-only + locked Invoices + private channel with nobody invited' {
    $ra = FolderRA 'Clients/Blue-Ridge'; $ra.Count -eq 2 -and (FolderRA 'Clients/Blue-Ridge/Invoices').Count -eq 2 -and
    $global:T.Channels['blue-ridge'].MembershipType -eq 'private' -and (ChanMembers 'Blue-Ridge').Count -eq 1 }
$r = Step 'Audit after fix' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0 (only a WARN for Blue-Ridge)' { $r.Code -eq 0 }
if ($r.Code -ne 0) { ($r.Text -split "`n" | Where-Object { $_ -match 'FAIL' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }

# ---------------------------------------------------------------- 6. Dashboard-style edit: uninvite + invite
$cfg.clients[0].access.Remove('support1@sagamorealliance.com')
$cfg.clients[1].access['jacquelin@sagamorealliance.com'] = 'Read'
Save-Cfg
$r = Step 'PermissionsOnly after uninvite/invite' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'support1 lost Meridian folder and channel' { (RoleOf (FolderRA 'Clients/Meridian-Group') (& $u 'support1@sagamorealliance.com')) -eq $null -and -not (ChanMembers 'Meridian-Group').ContainsKey('support1@sagamorealliance.com') }
Check 'support1 keeps Deliverables (explicit subfolder grant)' { (RoleOf (FolderRA 'Clients/Meridian-Group/Project-BrandRefresh/Deliverables') (& $u 'support1@sagamorealliance.com')) -eq 'Read' }
Check 'jacquelin gets Hartwell folder + channel' { (RoleOf (FolderRA 'Clients/Hartwell-Inc') (& $u 'jacquelin@sagamorealliance.com')) -eq 'Read' -and (ChanMembers 'Hartwell-Inc')['jacquelin@sagamorealliance.com'] -eq 'member' }
Check 'only the changed folders were written (Hartwell grant, Meridian entry deleted), none cleared' {
    $touched = @($r.Ops | Where-Object { $_ -match '^folder (ra[+-]|clear|break) (\S+)' } | ForEach-Object { ($_ -split ' ')[2] } | Sort-Object -Unique)
    ($touched -join ',') -eq 'clients/hartwell-inc' -and -not @($r.Ops | Where-Object { $_ -match '^folder clear' }).Count }
Check 'support1 removed from Meridian by deleting just that entry' { @($r.Ops | Where-Object { $_ -match '^ra- i:0#\.f\|membership\|support1' }).Count -ge 1 }
$r = Step 'Audit' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0' { $r.Code -eq 0 }

# ---------------------------------------------------------------- 6b. Role change: new role granted BEFORE the old one is removed
$cfg.clients[1].access['jacquelin@sagamorealliance.com'] = 'Edit'
Save-Cfg
$r = Step 'Preview a role change' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; WhatIf = $true; LogDirectory = $logs }
Check 'Preview lists the role change and changes nothing' { $r.Code -eq 0 -and $r.Ops.Count -eq 0 -and $r.Text -match 'WOULD CHANGE: jacquelin@sagamorealliance.com from Read to Edit on Clients/Hartwell-Inc' }
$r = Step 'Apply a role change' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
$jac = 'i:0#.f|membership|jacquelin@sagamorealliance.com'
$addAt = [array]::IndexOf($r.Ops, "folder ra+ clients/hartwell-inc $jac=Edit")
$remAt = [array]::IndexOf($r.Ops, "folder ra- clients/hartwell-inc $jac=Read")
Check 'Edit granted first, then Read removed; folder never cleared' { $addAt -ge 0 -and $remAt -gt $addAt -and -not @($r.Ops | Where-Object { $_ -match '^folder clear' }).Count }
Check 'jacquelin ends with Edit only on Hartwell' { (RoleOf (FolderRA 'Clients/Hartwell-Inc') $jac) -eq 'Edit' }
$r = Step 'Audit after role change' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0' { $r.Code -eq 0 }

# ---------------------------------------------------------------- 7. New person added, PermissionsOnly only (common mistake)
$cfg.people += @{ upn = 'newbie@sagamorealliance.com'; displayName = 'New Person'; role = 'Support' }
$cfg.clients[0].access['newbie@sagamorealliance.com'] = 'Read'
Save-Cfg
$global:T.Users['newbie@sagamorealliance.com'] = [guid]::NewGuid().ToString()
$r = Step 'PermissionsOnly after adding a person (no full install)' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'run completes (exit 0)' { $r.Code -eq 0 }
Check 'channel invite fails with a clear warning (not a crash)' { $r.Text -match 'WARN.*newbie' }
$r = Step 'Full install picks the new person up' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'newbie now in Support group, Team, Meridian folder + channel' {
    'newbie@sagamorealliance.com' -in $global:T.SecGroups['Sagamore-Support'].members -and 'newbie@sagamorealliance.com' -in $global:T.M365.members -and
    (ChanMembers 'Meridian-Group')['newbie@sagamorealliance.com'] -eq 'member' }

# ---------------------------------------------------------------- 8. Person in config who does not exist in Entra
$cfg.people += @{ upn = 'typo@sagamorealliance.com'; displayName = 'Typo'; role = 'Member' }
Save-Cfg
$r = Step 'Full install with a UPN missing from Entra' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'completes with exit 0 and warns' { $r.Code -eq 0 -and $r.Text -match 'User not found in tenant, skipped: typo@' }
$cfg.people = @($cfg.people | Where-Object { $_.upn -ne 'typo@sagamorealliance.com' }); Save-Cfg

# ---------------------------------------------------------------- 9. SILO BREACH: client channel exists as standard
$global:T.Channels['acme'] = @{ Id = '19:acme'; DisplayName = 'Acme'; MembershipType = 'standard'; Members = [ordered]@{}; Tabs = [System.Collections.Generic.List[string]]::new() }
$cfg.clients += @{ name = 'Acme'; access = @{ Owner = 'Full Control' } }; Save-Cfg
$r = Step 'PermissionsOnly with a pre-existing STANDARD client channel' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'warns SILO BREACH and leaves it' { $r.Code -eq 0 -and $r.Text -match 'SILO BREACH' -and $global:T.Channels['acme'].MembershipType -eq 'standard' }
$r = Step 'Audit' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit fails on the breach' { $r.Code -eq 1 -and $r.Text -match 'SILO BREACH' }
$global:T.Channels.Remove('acme')
$r = Step 'Re-run after channel deleted' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'Acme recreated as private' { $global:T.Channels['acme'].MembershipType -eq 'private' }

# ---------------------------------------------------------------- 10. Installer signed in as someone not allowed
$global:T.Me = 'jacquelin@sagamorealliance.com'
$r = Step 'Install signed in as a Member' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
Check 'refuses with exit 1 and makes no changes' { $r.Code -eq 1 -and $r.Ops.Count -eq 0 -and $r.Text -match 'not an Owner in config' }
$global:T.Me = 'marshall@sagamorealliance.com'

# ---------------------------------------------------------------- 11. Bad configs
$good = Get-Content $cfgPath -Raw
'{ not json' | Set-Content $cfgPath
$r = Step 'Install with broken JSON' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'fails (non-zero) with a clear message, no changes' { $r.Code -ne 0 -and $r.Ops.Count -eq 0 -and $r.Text -match 'not valid JSON' }
$c2 = $good | ConvertFrom-Json -AsHashtable; $c2.tenant.clientId = '00000000-0000-0000-0000-000000000000'; $c2 | ConvertTo-Json -Depth 20 | Set-Content $cfgPath
$r = Step 'Install with placeholder clientId' 'Install-Sagamore.ps1' @{ LogDirectory = $logs }
Check 'exit 2 asking to register the app' { $r.Code -eq 2 -and $r.Text -match 'Register-SagamoreApp' }
$r = Step 'PlanOnly with placeholder clientId' 'Install-Sagamore.ps1' @{ PlanOnly = $true; LogDirectory = $logs }
Check 'PlanOnly still works before registration' { $r.Code -eq 0 }
$good | Set-Content $cfgPath -NoNewline
$r = Step 'Install with missing config file' 'Install-Sagamore.ps1' @{ ConfigPath = (Join-Path $work 'nope.json'); LogDirectory = $logs }
Check 'fails with copy instructions' { $r.Code -ne 0 -and $r.Text -match 'Copy config/sagamore.config.example.json' }

# ---------------------------------------------------------------- 12. Import of Joe's local client folders
$src = Join-Path $work 'JoeClients'
foreach ($d in 'Meridian Group\Project X\Drafts', 'Meridian Group\Invoices', 'Smith & Sons\Invoices\2025', 'Smith & Sons\Contracts', "O'Neil #2 Ltd\Notes", '.hidden') { New-Item -ItemType Directory -Force (Join-Path $src $d) | Out-Null }
'a' | Set-Content (Join-Path $src 'Meridian Group\Project X\brief.txt'); 'inv' | Set-Content (Join-Path $src 'Smith & Sons\Invoices\2025\inv-1.txt'); 'n' | Set-Content (Join-Path $src "O'Neil #2 Ltd\Notes\n.txt"); 'root' | Set-Content (Join-Path $src 'Smith & Sons\readme.txt')
$cfgBefore = Get-Content $cfgPath -Raw
$r = Step 'Import -WhatIf' 'Import-SagamoreClients.ps1' @{ SourcePath = $src; WhatIf = $true; LogDirectory = $logs }
Check 'exit 0, no tenant changes, config untouched' { $r.Code -eq 0 -and $r.Ops.Count -eq 0 -and (Get-Content $cfgPath -Raw) -eq $cfgBefore }
Check 'maps names (Meridian Group -> existing Meridian-Group; Smith-&-Sons; ONeil-2-Ltd NEW)' { $r.Text -match 'existing\s+Clients/Meridian-Group' -and $r.Text -match 'NEW\s+Clients/Smith-&-Sons' -and $r.Text -match "NEW\s+Clients/O'Neil-2-Ltd" }
Check 'ignores .hidden' { $r.Text -notmatch '\.hidden' }
$r = Step 'Import folders + upload' 'Import-SagamoreClients.ps1' @{ SourcePath = $src; UploadFiles = $true; LogDirectory = $logs }
Check 'exit 0' { $r.Code -eq 0 }
Check 'new clients added to config' { $c = Get-Content $cfgPath -Raw | ConvertFrom-Json -AsHashtable; @($c.clients.name) -contains 'Smith-&-Sons' -and @($c.clients.name) -contains "O'Neil-2-Ltd" }
Check 'Smith-&-Sons Invoices locked + nested 2025 under it' { (FolderRA 'Clients/Smith-&-Sons/Invoices').Count -eq 2 -and $global:T.Folders.Contains('clients/smith-&-sons/invoices/2025') }
Check 'files uploaded to the mapped folders' { $global:T.Files.Contains('clients/smith-&-sons/invoices/2025/inv-1.txt') -and $global:T.Files.Contains('clients/meridian-group/project-x/brief.txt') -and $global:T.Files.Contains('clients/smith-&-sons/readme.txt') }
Check 'private channels for imported clients' { $global:T.Channels['smith--sons'].MembershipType -eq 'private' }
Check "O'Neil channel name sanitised" { $global:T.Channels.Contains('oneil-2-ltd') }
$r = Step 'Import upload again (unchanged files skipped)' 'Import-SagamoreClients.ps1' @{ SourcePath = $src; UploadFiles = $true; LogDirectory = $logs }
Check 'skips all 4 unchanged files' { $r.Code -eq 0 -and $r.Text -match 'Uploaded 0, skipped 4' }
$r = Step 'Audit after import' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit exit 0' { $r.Code -eq 0 }
if ($r.Code -ne 0) { ($r.Text -split "`n" | Where-Object { $_ -match 'FAIL' }) | ForEach-Object { Write-Host "      $_" -ForegroundColor Yellow } }

# ---------------------------------------------------------------- 13. SharePoint adds the caller on broken inheritance (real-world quirk)
$global:T.AddCurrentUserOnBreak = $true
$r = Step 'PermissionsOnly where SharePoint adds the caller to every locked folder' 'Install-Sagamore.ps1' @{ PermissionsOnly = $true; LogDirectory = $logs }
$r = Step 'Audit in that case' 'Test-SagamoreInstall.ps1' @{ LogDirectory = $logs }
Check 'audit does not flag the installer account SharePoint adds when breaking inheritance' { $r.Code -eq 0 -and $r.Text -notmatch 'Unexpected i:0#.f\|membership\|marshall' }
$global:T.AddCurrentUserOnBreak = $false

# ---------------------------------------------------------------- 14. Uninstall
$r = Step 'Uninstall with wrong alias' 'Uninstall-Sagamore.ps1' @{ ConfirmAlias = 'sagamorealliance' }
Check 'refuses (case-sensitive), nothing removed' { $r.Ops.Count -eq 0 -and $global:T.M365 -and $r.Text -match 'does not match' }
$r = Step 'Uninstall -WhatIf' 'Uninstall-Sagamore.ps1' @{ ConfirmAlias = 'SagamoreAlliance'; RemoveSecurityGroups = $true; WhatIf = $true }
Check 'WhatIf removes nothing' { $r.Ops.Count -eq 0 -and $global:T.M365 }
$r = Step 'Uninstall (confirmed)' 'Uninstall-Sagamore.ps1' @{ ConfirmAlias = 'SagamoreAlliance'; RemoveSecurityGroups = $true; Confirm = $false }
Check 'group/site/team + security groups removed' { -not $global:T.M365 -and $global:T.SecGroups.Count -eq 0 }
Check 'reminds to remove the app registration, naming its client ID' { $r.Text -match 'also remove the app registration' -and $r.Text -match [regex]::Escape($cfg.tenant.clientId) }

Write-Host ''
Write-Host "SIMULATION: $script:pass passed, $script:fail failed" -ForegroundColor $(if ($script:fail) { 'Red' } else { 'Green' })
if (-not $script:fail) { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "Step output kept in $work" }
exit ([int]($script:fail -gt 0))

