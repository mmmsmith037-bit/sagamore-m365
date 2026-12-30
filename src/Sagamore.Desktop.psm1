#Requires -Version 7.4
<#
    Sagamore.Desktop -- things that happen on the computer running the dashboard, not in the tenant:

      * OneDrive health: is the sync app installed, running, signed in to the Sagamore tenant, and is the
        Sagamore document library synced to this PC?
      * The desktop drop folder: files dragged into it are offered for upload to a Teams channel the next
        time the dashboard is opened (see scripts/Send-SagamoreDrop.ps1).

    Design: everything that reads the machine (registry, processes, the file system) is kept in small
    "Get-...Facts" / "Get-...Items" functions. Everything that DECIDES something (is OneDrive healthy? which
    files can be sent?) is a pure function over those facts, so it is covered by offline tests on any OS.

    Requires Sagamore.Common.psm1 to be imported first (uses Get-SagamoreSiteUrl, Get-SagamoreDropDestinations,
    Get-OrDefault, ConvertTo-SagamorePath).
#>

Set-StrictMode -Version Latest

# ------------------------------------------------------------------
# OneDrive
# ------------------------------------------------------------------

function Get-SagamoreOneDriveFacts {
    <#
        Reads raw OneDrive state for the CURRENT Windows user. Changes nothing.
        Returns a hashtable the pure evaluator (Test-SagamoreOneDriveState) understands:
          IsWindows   - $false on macOS/Linux (tests, CI); everything else is then empty
          ExePath     - path of OneDrive.exe, or $null when not installed
          Running     - OneDrive.exe is running in THIS logon session (another user's copy does not count)
          Accounts    - work/school accounts signed in to OneDrive: @{ Email; SpoResourceId; UserFolder }
          Libraries   - SharePoint libraries the sync app syncs: @{ Url; MountPoint }
        Sources (all HKCU, so no admin rights are needed):
          HKCU\Software\Microsoft\OneDrive\Accounts\Business<N>   -> UserEmail, SPOResourceId, UserFolder
          HKCU\Software\SyncEngines\Providers\OneDrive\<id>       -> UrlNamespace, MountPoint
        These keys are written by the OneDrive sync app itself; they are not a documented API, so every read
        is defensive and a missing value simply means "not known".
    #>
    [CmdletBinding()]
    param()

    $facts = @{ IsWindows = [bool]$IsWindows; ExePath = $null; Running = $false; Accounts = @(); Libraries = @() }
    if (-not $IsWindows) { return $facts }

    # --- installed? Per-user install is the default; per-machine installs live under Program Files. ---
    $candidates = @(
        (Join-Path $env:LOCALAPPDATA 'Microsoft\OneDrive\OneDrive.exe'),
        (Join-Path $env:ProgramFiles 'Microsoft OneDrive\OneDrive.exe'),
        (Join-Path ${env:ProgramFiles(x86)} 'Microsoft OneDrive\OneDrive.exe')
    ) | Where-Object { $_ }
    $facts.ExePath = $candidates | Where-Object { Test-Path $_ } | Select-Object -First 1

    # --- running in this session? (On a shared PC other users' OneDrive processes are visible too.) ---
    $mySession = [Diagnostics.Process]::GetCurrentProcess().SessionId
    $facts.Running = [bool](Get-Process -Name OneDrive -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $mySession })

    # --- signed-in work/school accounts ("Personal" is the consumer account and never the Sagamore one) ---
    $acctRoot = 'HKCU:\Software\Microsoft\OneDrive\Accounts'
    if (Test-Path $acctRoot) {
        $facts.Accounts = @(Get-ChildItem $acctRoot -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -like 'Business*' } | ForEach-Object {
            $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            $email = if ($p -and $p.PSObject.Properties['UserEmail']) { [string]$p.UserEmail } else { '' }
            if (-not $email) { return }   # an empty BusinessN key = an account slot that was signed out
            @{
                Email         = $email
                SpoResourceId = if ($p.PSObject.Properties['SPOResourceId']) { [string]$p.SPOResourceId } else { '' }
                UserFolder    = if ($p.PSObject.Properties['UserFolder']) { [string]$p.UserFolder } else { '' }
            }
        })
    }

    # --- libraries being synced (Teams/SharePoint libraries and "Add shortcut to My files" both appear here) ---
    $provRoot = 'HKCU:\Software\SyncEngines\Providers\OneDrive'
    if (Test-Path $provRoot) {
        $facts.Libraries = @(Get-ChildItem $provRoot -ErrorAction SilentlyContinue | ForEach-Object {
            $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if (-not $p -or -not $p.PSObject.Properties['UrlNamespace']) { return }
            @{ Url = [string]$p.UrlNamespace; MountPoint = if ($p.PSObject.Properties['MountPoint']) { [string]$p.MountPoint } else { '' } }
        })
    }
    return $facts
}

function Test-SagamoreOneDriveState {
    <#
        PURE. Turns Get-SagamoreOneDriveFacts output into a status the dashboard can show:
          @{ Overall = 'ok'|'warn'|'fail'|'unsupported'; Checks = @( @{ Id; Label; Status; Detail; Fix } ); SyncedPath }
        Status per check: ok / warn / fail. Fix is a plain-English next step ('' when nothing to do).

        Signed in = a work account whose SharePoint host is <tenant>-my.sharepoint.<cloud> (the tenant in config),
        or, when OneDrive did not record the host, whose e-mail domain is used by the people in config.
        A Sagamore e-mail connected to a DIFFERENT SharePoint host is a warning that names both values, because
        the likely cause is a wrong tenant.name in config (see the signed-in check below).
        Library synced = the sync app syncs a URL under the Sagamore site (https://<tenant>.sharepoint.com/sites/<alias>/...).
        A missing library sync is only a WARNING: uploads from the drop folder and the dashboard work without it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Facts, [Parameter(Mandatory)][hashtable]$Config)

    if (-not $Facts.IsWindows) {
        return @{
            Overall = 'unsupported'; SyncedPath = $null
            Checks  = @(@{ Id = 'platform'; Label = 'OneDrive check'; Status = 'warn'; Detail = 'OneDrive can only be checked on Windows.'; Fix = '' })
        }
    }

    $tenant  = [string]$Config.tenant.name
    $siteUrl = (Get-SagamoreSiteUrl -Config $Config).TrimEnd('/').ToLower()
    $libUrl  = "$siteUrl/" + ([string]$Config.site.library).ToLower()
    $myHost  = "$tenant-my.sharepoint.com".ToLower()
    $domains = @(@($Config.people | ForEach-Object { ([string]$_.upn).Split('@')[-1].ToLower() }) +
                 @(@(Get-OrDefault $Config.site 'adminUpns' @()) | ForEach-Object { ([string]$_).Split('@')[-1].ToLower() }) | Select-Object -Unique)

    $checks = [System.Collections.Generic.List[hashtable]]::new()

    # 1. installed
    $installed = [bool]$Facts.ExePath
    $checks.Add(@{ Id = 'installed'; Label = 'OneDrive installed'; Status = $(if ($installed) { 'ok' } else { 'fail' })
        Detail = $(if ($installed) { $Facts.ExePath } else { 'OneDrive.exe was not found for this Windows user.' })
        Fix    = $(if ($installed) { '' } else { 'Install OneDrive from https://www.microsoft.com/microsoft-365/onedrive/download and sign in with your Sagamore account.' }) })

    # 2. running
    $running = [bool]$Facts.Running
    $checks.Add(@{ Id = 'running'; Label = 'OneDrive running'; Status = $(if ($running) { 'ok' } else { 'fail' })
        Detail = $(if ($running) { 'The sync app is running.' } else { 'The sync app is not running, so nothing on this computer is syncing.' })
        Fix    = $(if ($running -or -not $installed) { '' } else { 'Click "Start OneDrive".' }) })

    # 3. signed in to THIS tenant (a personal account or another company's account does not count)
    #
    # Two independent signals per signed-in work account:
    #   host   - the SharePoint address OneDrive is connected to (SPOResourceId, e.g. https://contoso-my.sharepoint.com/).
    #            Its first label, minus "-my", is the tenant name. Any SharePoint cloud suffix counts
    #            (.sharepoint.com, .sharepoint.us for GCC High, .sharepoint.de, .sharepoint.cn).
    #   domain - the account's e-mail domain is one used by people/adminUpns in config.
    # Outcomes:
    #   host matches tenant.name                -> ok
    #   no host recorded, domain matches        -> ok (older OneDrive builds do not record the host)
    #   host differs but domain matches         -> WARN. The account is clearly a Sagamore one, so the likelier
    #                                              problem is tenant.name in config, which the installer also
    #                                              uses for every sign-in and site address. Name both values.
    #   neither                                 -> fail (personal / other company's account, or none at all)
    $accounts = @($Facts.Accounts)
    $tenantOf = {
        param([string]$Res)
        if (-not $Res) { return '' }
        try { $h = ([uri]$Res).Host.ToLower() } catch { return '' }
        if ($h -notmatch '^([a-z0-9-]+?)(-my)?\.sharepoint\.[a-z.]+$') { return '' }
        $Matches[1]
    }
    $rows = @($accounts | ForEach-Object {
        $res = [string]$_.SpoResourceId
        $t = & $tenantOf $res
        [pscustomobject]@{
            Email       = [string]$_.Email
            Host        = $(if ($res) { try { ([uri]$res).Host.ToLower() } catch { $res } } else { '' })
            HostTenant  = $t
            HostMatch   = [bool]($t -and $t -eq $tenant.ToLower())
            DomainMatch = ([string]$_.Email).Split('@')[-1].ToLower() -in $domains
        }
    })
    $exact   = @($rows | Where-Object { $_.HostMatch -or (-not $_.Host -and $_.DomainMatch) })
    $mismatch = @($rows | Where-Object { -not $_.HostMatch -and $_.Host -and $_.DomainMatch })
    $others  = @($rows | Where-Object { -not $_.DomainMatch -and -not $_.HostMatch } | ForEach-Object Email)

    if ($exact.Count) {
        $status = 'ok'
        $detail = "Signed in as $($exact[0].Email)$(if ($exact[0].Host) { " ($($exact[0].Host))" })."
        $fix = ''
    } elseif ($mismatch.Count) {
        $m = $mismatch[0]
        $status = 'warn'
        $detail = "Signed in as $($m.Email), but OneDrive is connected to $($m.Host), while config tenant.name is '$tenant' ($myHost)."
        $fix = $(if ($m.HostTenant) {
            "If '$tenant' is wrong, the installer will not find the site either: set tenant.name to '$($m.HostTenant)' in config. If '$tenant' is right, this account is in a different tenant."
        } else {
            "OneDrive reports an unusual SharePoint address. Check tenant.name in config against the address in the SharePoint admin center."
        })
    } else {
        $status = 'fail'
        $detail = $(if ($others.Count) { "Signed in only as $($others -join ', '), which is not an account of the people in config." }
                    else { 'No work or school account is signed in to OneDrive.' })
        $fix = 'Open OneDrive (cloud icon by the clock) > Settings > Account > Add an account, and sign in with your Sagamore e-mail.'
    }
    $checks.Add(@{ Id = 'signedIn'; Label = 'Signed in to Sagamore'; Status = $status; Detail = $detail; Fix = $fix })

    # 4. Sagamore library synced to this PC (warning only)
    $lib = @($Facts.Libraries | Where-Object {
        $u = [uri]::UnescapeDataString([string]$_.Url).TrimEnd('/').ToLower()
        $u -eq $libUrl -or $u.StartsWith("$libUrl/") -or $u -eq $siteUrl -or $u.StartsWith("$siteUrl/")
    } | Select-Object -First 1)
    $synced = $lib.Count -gt 0
    $checks.Add(@{ Id = 'library'; Label = 'Sagamore files synced to this PC'; Status = $(if ($synced) { 'ok' } else { 'warn' })
        Detail = $(if ($synced) { "Synced to $($lib[0].MountPoint)" } else { 'The Sagamore document library is not synced to this computer.' })
        Fix    = $(if ($synced) { '' } else { 'Click "Open library", then "Sync" (or "Add shortcut to My files") in the toolbar. Only the folders you can open will sync.' }) })

    $statuses = @($checks | ForEach-Object { $_.Status })
    $overall = if ('fail' -in $statuses) { 'fail' } elseif ('warn' -in $statuses) { 'warn' } else { 'ok' }
    return @{ Overall = $overall; Checks = $checks.ToArray(); SyncedPath = $(if ($synced) { $lib[0].MountPoint } else { $null }) }
}

function Start-SagamoreOneDrive {
    <# Starts the OneDrive sync app for this user (it shows its own sign-in window if needed). Returns $true if started. #>
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][hashtable]$Facts)
    if (-not $Facts.IsWindows -or -not $Facts.ExePath -or $Facts.Running) { return $false }
    if ($PSCmdlet.ShouldProcess($Facts.ExePath, 'Start OneDrive')) {
        # /background starts it to the tray without opening a File Explorer window.
        Start-Process -FilePath $Facts.ExePath -ArgumentList '/background'
        return $true
    }
    return $false
}

# ------------------------------------------------------------------
# Drop folder
# ------------------------------------------------------------------

# Never offered for upload: OS/Office litter and files still being written by a browser download.
$script:DropIgnore = @('desktop.ini', 'thumbs.db', '.ds_store')
$script:DropIgnoreLike = @('~$*', '*.tmp', '*.crdownload', '*.part', '*.partial', '*.download')
$script:DropSentName = '_Sent'

function Get-SagamoreDefaultDropFolder {
    <# "Sagamore Drop" on the user's desktop. Follows OneDrive "Desktop backup" if it has moved the desktop. #>
    $desktop = [Environment]::GetFolderPath('Desktop')
    if (-not $desktop) { $desktop = Join-Path $HOME 'Desktop' }
    Join-Path $desktop 'Sagamore Drop'
}

function Initialize-SagamoreDropFolder {
    <#
        Creates the drop folder (and its _Sent archive) if missing. Returns the full path.
        Puts a short "How this works" note in _Sent rather than the drop folder itself, so the note is never
        mistaken for a file to upload.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][string]$Path)
    $full = [IO.Path]::GetFullPath($Path)
    $sent = Join-Path $full $script:DropSentName
    if (-not (Test-Path $sent) -and $PSCmdlet.ShouldProcess($full, 'Create drop folder')) {
        New-Item -ItemType Directory -Path $sent -Force | Out-Null
        $note = @(
            'Sagamore Drop'
            '============='
            'Drag files into the "Sagamore Drop" folder. The next time the Sagamore dashboard is opened it asks'
            'which Teams channel each batch belongs in, shows who will be able to open it, and uploads it.'
            'Uploaded files take the permissions of the channel folder they land in.'
            ''
            'After a successful upload the local copy is moved here, into _Sent\<date>. You can delete it once you'
            'have checked the file in Teams.'
            ''
            'Folders are not uploaded (a folder named "Invoices" would be open to everyone in the channel until'
            'the next permissions run). Drop the files themselves, or zip the folder first.'
        ) -join [Environment]::NewLine
        Set-Content -Path (Join-Path $sent 'README.txt') -Value $note -Encoding utf8
    }
    return $full
}

function Test-SagamoreDropIgnored {
    <# PURE. True for names the drop folder silently skips (our own _Sent archive, hidden/temp/Office lock files). #>
    param([Parameter(Mandatory)][string]$Name)
    $n = $Name.ToLower()
    if ($n.StartsWith('_') -or $n.StartsWith('.')) { return $true }
    if ($n -in $script:DropIgnore) { return $true }
    foreach ($p in $script:DropIgnoreLike) { if ($n -like $p) { return $true } }
    return $false
}

function Test-SagamoreFileBusy {
    <# True when another program still has the file open for writing (e.g. a download or a save in progress). #>
    param([Parameter(Mandatory)][string]$Path)
    try {
        $fs = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $fs.Dispose()
        return $false
    } catch [IO.IOException] { return $true }
    catch [UnauthorizedAccessException] { return $true }
}

function Get-SagamoreDropItems {
    <#
        Lists what is waiting in the drop folder. Top level only.
          @{ Name; Kind = 'file'|'folder'|'busy'; Size; Modified; Sendable; Reason }
        Only Kind 'file' is Sendable. Folders are listed (so the user is told why they were not offered)
        but never uploaded; see Initialize-SagamoreDropFolder for the reason.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path $Path -PathType Container)) { return @() }
    $items = foreach ($i in Get-ChildItem -LiteralPath $Path -Force -ErrorAction SilentlyContinue) {
        if (Test-SagamoreDropIgnored $i.Name) { continue }
        if ($i.Attributes -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) { continue }
        if ($i.PSIsContainer) {
            @{ Name = $i.Name; Kind = 'folder'; Size = 0; Modified = $i.LastWriteTime.ToString('o'); Sendable = $false
               Reason = 'Folders are not uploaded. Drop the files inside it, or zip it first.' }
        } elseif (Test-SagamoreFileBusy $i.FullName) {
            @{ Name = $i.Name; Kind = 'busy'; Size = $i.Length; Modified = $i.LastWriteTime.ToString('o'); Sendable = $false
               Reason = 'Still open in another program (or still downloading). Close it and try again.' }
        } else {
            @{ Name = $i.Name; Kind = 'file'; Size = $i.Length; Modified = $i.LastWriteTime.ToString('o'); Sendable = $true; Reason = '' }
        }
    }
    return @($items | Sort-Object { $_.Name })
}

function Move-SagamoreDropItemToSent {
    <#
        After a successful upload: moves the local file to <drop>\_Sent\<yyyy-MM-dd>\, adding " (2)", " (3)"...
        if that name is already there. Returns the new path. Never deletes anything.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][string]$DropFolder, [Parameter(Mandatory)][string]$Name, [datetime]$When = (Get-Date))
    $src = Join-Path $DropFolder $Name
    $dir = Join-Path (Join-Path $DropFolder $script:DropSentName) ($When.ToString('yyyy-MM-dd'))
    $base = [IO.Path]::GetFileNameWithoutExtension($Name); $ext = [IO.Path]::GetExtension($Name)
    $dest = Join-Path $dir $Name
    for ($n = 2; Test-Path -LiteralPath $dest; $n++) { $dest = Join-Path $dir "$base ($n)$ext" }
    if ($PSCmdlet.ShouldProcess($src, "Move to $dest")) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        Move-Item -LiteralPath $src -Destination $dest
    }
    return $dest
}

function Test-SagamoreDropRequest {
    <#
        PURE (apart from looking at the drop folder listing it is given). Validates an upload request before
        anything signs in. Used by the dashboard server (to refuse bad requests at once) AND by
        Send-SagamoreDrop.ps1 (defence in depth: the script trusts nothing it is handed).

        Request: @{ destination = 'Clients/Meridian-Group/Invoices'; files = @('a.pdf'); overwrite = $false; acknowledged = $true }
        Items:   output of Get-SagamoreDropItems
        Returns: @{ Errors = [string[]]; Destination = <entry from Get-SagamoreDropDestinations> or $null; Files = [string[]] }
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [Parameter(Mandatory)]$Request, [AllowEmptyCollection()][object[]]$Items = @())

    $errs = [System.Collections.Generic.List[string]]::new()
    $dest = ConvertTo-SagamorePath ([string](Get-OrDefault $Request 'destination' ''))
    $match = $null
    foreach ($d in Get-SagamoreDropDestinations -Config $Config) {
        if (@($d.Folders | Where-Object { $_ -ieq $dest }).Count) { $match = $d; break }
    }
    if (-not $dest) { $errs.Add('Pick a channel to send the files to.') }
    elseif (-not $match) { $errs.Add("'$dest' is not a Teams channel folder managed by the Sagamore config.") }

    # Must be the boolean true. PowerShell's -eq would also accept 'true', 'yes'-ish strings and 1.
    $ack = Get-OrDefault $Request 'acknowledged' $false
    if (-not ($ack -is [bool] -and $ack)) {
        $errs.Add('Confirm that the files will take the permissions of the channel folder.')
    }

    $byName = @{}
    foreach ($i in $Items) { $byName[$i.Name.ToLower()] = $i }
    $files = @(@(Get-OrDefault $Request 'files' @()) | ForEach-Object { [string]$_ } | Select-Object -Unique)
    if (-not $files.Count) { $errs.Add('Pick at least one file.') }
    foreach ($f in $files) {
        # Names only: anything with a path separator could point outside the drop folder.
        if ($f -match '[\\/]' -or $f -in @('.', '..')) { $errs.Add("'$f' is not a file name."); continue }
        $i = $byName[$f.ToLower()]
        if (-not $i) { $errs.Add("'$f' is not in the drop folder any more."); continue }
        if (-not $i.Sendable) { $errs.Add("'$f': $($i.Reason)") }
    }
    return @{ Errors = $errs.ToArray(); Destination = $match; Files = $files }
}

# ------------------------------------------------------------------
# Filing into the synced library (one copy: the file lives in SharePoint, OneDrive shows it locally)
# ------------------------------------------------------------------
#
# Why: AutoSave and version history only work for files stored in OneDrive/SharePoint. Uploading a COPY (and
# leaving the original on the desktop) creates two files that drift apart. So, wherever possible, files are
# MOVED (or Office "save as") into the client's folder inside the OneDrive-synced Sagamore library. OneDrive
# uploads them; they inherit that folder's permissions; Teams shows them in the channel's Client Files tab.

function Resolve-SagamoreLocalFolder {
    <#
        PURE. Where does library folder <Path> (e.g. 'Clients/Meridian-Group/Invoices') live on THIS PC?
        Libraries: the Libraries list from Get-SagamoreOneDriveFacts: @{ Url = <SharePoint URL>; MountPoint = <local> }.
        The sync app can sync the whole library (Url = .../Shared Documents) or, with "Add shortcut to My files"
        or a folder sync, only a subfolder (Url = .../Shared Documents/Clients). The most specific mapping that
        contains <Path> wins. Returns the local folder path (it may not exist yet), or $null if <Path> is not
        under anything synced here.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [AllowEmptyCollection()][object[]]$Libraries = @(), [Parameter(Mandatory)][string]$Path)

    $rel = ConvertTo-SagamorePath $Path
    $base = ((Get-SagamoreSiteUrl -Config $Config).TrimEnd('/') + '/' + [string]$Config.site.library).ToLower()
    $target = ($base + $(if ($rel) { "/$rel" } else { '' })).ToLower()

    # Pick the most specific synced URL that is the library itself or a folder inside it, and contains <Path>.
    $best = $null; $bestUrl = ''
    foreach ($l in $Libraries) {
        if (-not $l.MountPoint) { continue }
        $u = [uri]::UnescapeDataString([string]$l.Url).TrimEnd('/').ToLower()
        $inLibrary = $u -eq $base -or $u.StartsWith("$base/")
        $containsTarget = $target -eq $u -or $target.StartsWith("$u/")
        if ($inLibrary -and $containsTarget -and $u.Length -gt $bestUrl.Length) { $best = $l; $bestUrl = $u }
    }
    if (-not $best) { return $null }

    # e.g. synced URL = .../Shared Documents/Clients, Path = Clients/Meridian-Group/Invoices
    #   -> synced folder covers 'clients', so the part to add below MountPoint is 'Meridian-Group/Invoices'.
    # Taken from <Path> (config spelling); only its length is matched against the lower-cased URL.
    $coveredLen = if ($bestUrl -eq $base) { 0 } else { $bestUrl.Length - $base.Length - 1 }
    $below = $rel.Substring([math]::Min($coveredLen, $rel.Length)).TrimStart('/')
    $local = $best.MountPoint
    # [IO.Path]::Combine, not Join-Path: Join-Path insists the drive exists, which fails for paths that are not
    # on this machine (and in tests on other operating systems).
    foreach ($part in @($below.Split('/') | Where-Object { $_ })) { $local = [IO.Path]::Combine($local, $part) }
    return $local
}

function Get-SagamoreFolderAudience {
    <#
        PURE. Who can open files in library folder <Path>, according to the config.
        Permissions are set on folders and files inherit them, so the answer is the access map of <Path> itself,
        or of its nearest ancestor that has one (a folder with its own map does NOT add to its parent's: the
        installer breaks inheritance there). Owner/Member/Support expand to the people with that role.
        Installer admins (site.adminUpns) always have Full Control.
          @{ From = 'Clients/Meridian-Group' or $null; Entries = @( @{ Name; Upn; Level; Via } ) }   strongest first
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [Parameter(Mandatory)][string]$Path)

    $plan = @(Get-SagamoreFolderPlan -Config $Config)
    $cur = ConvertTo-SagamorePath $Path; $src = $null
    while ($cur) {
        $e = $plan | Where-Object { $_.Path -ieq $cur } | Select-Object -First 1
        if ($e -and $e.Access) { $src = $e; break }
        $cur = if ($cur.Contains('/')) { $cur.Substring(0, $cur.LastIndexOf('/')) } else { '' }
    }
    $rank = @{ 'Full Control' = 4; 'Edit' = 3; 'Add Only' = 2; 'Read' = 1 }
    $byUpn = [ordered]@{}
    $add = {
        param($upn, $name, $level, $via)
        $k = ([string]$upn).ToLower()
        if (-not $byUpn.Contains($k) -or $rank[$level] -gt $rank[$byUpn[$k].Level]) {
            $byUpn[$k] = @{ Name = $name; Upn = $upn; Level = $level; Via = $via }
        }
    }
    if ($src) {
        foreach ($key in $src.Access.Keys) {
            $level = [string]$src.Access[$key]
            if ($key -in @('Owner', 'Member', 'Support')) {
                foreach ($p in @($Config.people | Where-Object { $_.role -eq $key })) { & $add $p.upn ([string](Get-OrDefault $p 'displayName' $p.upn)) $level "$key group" }
            } else {
                $p = @($Config.people | Where-Object { $_.upn -ieq $key }) | Select-Object -First 1
                & $add $key $(if ($p) { [string](Get-OrDefault $p 'displayName' $key) } else { $key }) $level 'invited'
            }
        }
    }
    foreach ($a in @(Get-OrDefault $Config.site 'adminUpns' @())) { & $add $a $a 'Full Control' 'installer admin' }
    $entries = @($byUpn.Values | Sort-Object @{ e = { $rank[$_.Level] }; Descending = $true }, @{ e = { $_.Name } })
    return @{ From = $(if ($src) { $src.Path } else { $null }); Entries = $entries }
}

function Get-SagamoreClientTerms {
    <#
        PURE. The words that identify each client in a file's name or text, from the client names in config:
          'Meridian-Group' -> 'Meridian-Group', 'Meridian Group', 'MeridianGroup', and 'Meridian'
        The first word is used on its own only if it is at least 5 letters and no other client starts with it
        (so 'Hartwell' counts, but a short or shared word like 'Blue' or 'Group' does not).
        Returns @{ <client name> = [string[]] terms }.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config)
    $names = @($Config.clients | ForEach-Object { [string]$_.name })
    $first = @{}
    foreach ($n in $names) { $w = ($n -split '[-_\s]+')[0].ToLower(); $first[$w] = 1 + [int]$first[$w] }
    $terms = [ordered]@{}
    foreach ($n in $names) {
        $words = @($n -split '[-_\s]+' | Where-Object { $_ })
        $t = [System.Collections.Generic.List[string]]::new()
        foreach ($v in @($n, ($words -join ' '), ($words -join ''))) { if ($v -and -not $t.Contains($v)) { $t.Add($v) } }
        $w0 = $words[0]
        if ($words.Count -gt 1 -and $w0.Length -ge 5 -and $first[$w0.ToLower()] -eq 1) { $t.Add($w0) }
        $terms[$n] = $t.ToArray()
    }
    return $terms
}

function Find-SagamoreClientMentions {
    <#
        PURE. How often each client is mentioned in <Text>: whole words only, any case.
        Returns @{ <client> = <count> } for clients mentioned at least once.
        A client's terms overlap (e.g. 'Meridian Group' also contains 'Meridian'), so only the best-matching
        term per client is counted, not the sum.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [AllowEmptyString()][string]$Text)
    $out = @{}
    if (-not $Text) { return $out }
    $terms = Get-SagamoreClientTerms -Config $Config
    foreach ($client in $terms.Keys) {
        $best = 0
        foreach ($term in $terms[$client]) {
            # \b does not work next to '-', so use explicit "not a letter or digit" boundaries.
            $rx = '(?<![\p{L}\p{N}])' + [regex]::Escape($term) + '(?![\p{L}\p{N}])'
            $n = [regex]::Matches($Text, $rx, 'IgnoreCase').Count
            if ($n -gt $best) { $best = $n }
        }
        if ($best -gt 0) { $out[$client] = $best }
    }
    return $out
}

function Test-SagamoreFilingCheck {
    <#
        PURE. Before filing a file under <Client>: does its name or text point at a DIFFERENT client?
          Status 'warn'    - another client is mentioned (whether or not the chosen one is too)
                 'ok'      - only the chosen client is mentioned
                 'unknown' - no client is mentioned, or the text could not be read (TextRead = $false)
          Message - one plain sentence for the confirmation dialog
          Others  - @( @{ Client; Count } ) other clients mentioned, most first
        This is a safety net, not proof: a file can be right for a client and still mention another one
        (a comparison, an introduction), so 'warn' asks for a second confirmation rather than blocking.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Config,
        [Parameter(Mandatory)][string]$Client,
        [string]$FileName = '',
        [AllowEmptyString()][string]$Text = '',
        [bool]$TextRead = $true
    )
    $m = Find-SagamoreClientMentions -Config $Config -Text ($FileName + "`n" + $Text)
    $chosen = [int]$m[$Client]
    $others = @($m.Keys | Where-Object { $_ -ne $Client } | ForEach-Object { @{ Client = $_; Count = $m[$_] } } | Sort-Object { -$_.Count })
    if ($others.Count) {
        $list = ($others | ForEach-Object { "$($_.Client) ($($_.Count)x)" }) -join ', '
        $msg = if ($chosen) { "It mentions $list as well as $Client ($($chosen)x). Make sure it belongs to $Client." }
               else { "It mentions $list but never $Client. It may belong to another client." }
        return @{ Status = 'warn'; Message = $msg; Others = $others; Chosen = $chosen }
    }
    if ($chosen) { return @{ Status = 'ok'; Message = "It mentions $Client and no other client."; Others = @(); Chosen = $chosen } }
    $why = if ($TextRead) { 'It does not mention any client by name.' } else { 'Its contents could not be read (only the file name was checked).' }
    return @{ Status = 'unknown'; Message = $why; Others = @(); Chosen = 0 }
}

function Get-SagamoreFileText {
    <#
        Reads the searchable text of a file for the filing check. Changes nothing.
          Word/Excel/PowerPoint (.docx .docm .xlsx .xlsm .pptx .pptm): text from the XML inside the file
          plain text (.txt .csv .md .eml .json .xml .htm .html .rtf): the file itself
          anything else (PDF, images, old .doc/.xls): not read -> Read = $false
        Returns @{ Text; Read }. Stops after ~2 MB of text: plenty to recognise a client, cheap on big files.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $max = 2MB
    $ext = [IO.Path]::GetExtension($Path).ToLower()
    $zipParts = @{
        '.docx' = '^word/(document|header\d*|footer\d*)\.xml$'; '.docm' = '^word/(document|header\d*|footer\d*)\.xml$'
        '.xlsx' = '^xl/(sharedStrings|worksheets/sheet\d+)\.xml$'; '.xlsm' = '^xl/(sharedStrings|worksheets/sheet\d+)\.xml$'
        '.pptx' = '^ppt/(slides/slide\d+|notesSlides/notesSlide\d+)\.xml$'; '.pptm' = '^ppt/(slides/slide\d+|notesSlides/notesSlide\d+)\.xml$'
    }
    try {
        if ($zipParts.ContainsKey($ext)) {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $sb = [Text.StringBuilder]::new()
            $zip = [IO.Compression.ZipFile]::OpenRead($Path)
            try {
                foreach ($entry in $zip.Entries | Where-Object { $_.FullName -match $zipParts[$ext] -or $_.FullName -eq 'docProps/core.xml' }) {
                    $r = [IO.StreamReader]::new($entry.Open())
                    try { $xml = $r.ReadToEnd() } finally { $r.Dispose() }
                    # Tags become spaces so words in neighbouring cells/runs do not run together.
                    [void]$sb.Append([Net.WebUtility]::HtmlDecode(($xml -replace '<[^>]+>', ' '))).Append(' ')
                    if ($sb.Length -gt $max) { break }
                }
            } finally { $zip.Dispose() }
            return @{ Text = $sb.ToString(); Read = $true }
        }
        if ($ext -in @('.txt', '.csv', '.md', '.eml', '.json', '.xml', '.htm', '.html', '.rtf')) {
            $fs = [IO.File]::OpenRead($Path)
            try {
                $buf = [byte[]]::new([math]::Min($fs.Length, $max)); [void]$fs.Read($buf, 0, $buf.Length)
            } finally { $fs.Dispose() }
            return @{ Text = [Text.Encoding]::UTF8.GetString($buf); Read = $true }
        }
    } catch {
        return @{ Text = ''; Read = $false }   # damaged or password-protected: fall back to the file name
    }
    return @{ Text = ''; Read = $false }
}

function Get-SagamoreFreeName {
    <# PURE apart from Test-Path. 'Report.xlsx' -> 'Report (2).xlsx', 'Report (3).xlsx'... first name not taken in <Folder>. #>
    param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Name)
    $base = [IO.Path]::GetFileNameWithoutExtension($Name); $ext = [IO.Path]::GetExtension($Name)
    $candidate = $Name
    for ($n = 2; Test-Path -LiteralPath (Join-Path $Folder $candidate); $n++) { $candidate = "$base ($n)$ext" }
    return $candidate
}

function Move-SagamoreFileToFolder {
    <#
        Moves (or copies) one file into a folder, normally a client folder inside the synced library.
          -OnConflict Fail     : a same-named file there -> nothing happens, returns @{ Moved = $false; Reason }
          -OnConflict KeepBoth : the file is renamed 'Name (2).ext' and both are kept
        Never overwrites: replacing a file in a client folder would keep that file's own sharing settings, which
        only a signed-in upload (Send-SagamoreDrop.ps1 with Replace) can reset.
        Returns @{ Moved; Path; Reason }.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Source,
        [Parameter(Mandatory)][string]$Folder,
        [ValidateSet('Move', 'Copy')][string]$Mode = 'Move',
        [ValidateSet('Fail', 'KeepBoth')][string]$OnConflict = 'Fail'
    )
    if (-not (Test-Path -LiteralPath $Source -PathType Leaf)) { return @{ Moved = $false; Path = $null; Reason = 'The file is not there any more.' } }
    $name = Split-Path $Source -Leaf
    if (Test-Path -LiteralPath (Join-Path $Folder $name)) {
        if ($OnConflict -eq 'Fail') { return @{ Moved = $false; Path = (Join-Path $Folder $name); Reason = "A file called '$name' is already in that folder." } }
        $name = Get-SagamoreFreeName -Folder $Folder -Name $name
    }
    $dest = Join-Path $Folder $name
    if ($PSCmdlet.ShouldProcess($Source, "$Mode to $dest")) {
        New-Item -ItemType Directory -Path $Folder -Force | Out-Null
        if ($Mode -eq 'Move') { Move-Item -LiteralPath $Source -Destination $dest } else { Copy-Item -LiteralPath $Source -Destination $dest }
    }
    return @{ Moved = $true; Path = $dest; Reason = '' }
}

# ------------------------------------------------------------------
# Global hotkey text (for the Sagamore Save widget)
# ------------------------------------------------------------------

function ConvertTo-SagamoreHotKey {
    <#
        PURE. 'Ctrl+Alt+S' -> @{ Modifiers = 3; Key = 0x53; Text = 'Ctrl+Alt+S' } for Windows' RegisterHotKey.
        Modifiers: Alt=1, Ctrl=2, Shift=4, Win=8. Keys: A-Z, 0-9, F1-F24.
        At least one of Ctrl/Alt/Win is required, so a plain letter can never be stolen from normal typing.
        Throws a plain-English error for anything else.
    #>
    param([Parameter(Mandatory)][string]$Text)
    $mods = 0; $key = $null; $parts = @($Text -split '\+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    foreach ($p in $parts) {
        switch -Regex ($p.ToLower()) {
            '^(ctrl|control)$' { $mods = $mods -bor 2; continue }
            '^alt$'            { $mods = $mods -bor 1; continue }
            '^shift$'          { $mods = $mods -bor 4; continue }
            '^(win|windows)$'  { $mods = $mods -bor 8; continue }
            '^[a-z0-9]$'       { if ($null -ne $key) { throw "Hotkey '$Text' has more than one key." }; $key = [int][char]$p.ToUpper(); continue }
            '^f([1-9]|1[0-9]|2[0-4])$' { if ($null -ne $key) { throw "Hotkey '$Text' has more than one key." }; $key = 0x6F + [int]$Matches[1]; continue }
            default            { throw "Hotkey '$Text': '$p' is not a key I know (use letters, digits or F1-F24 with Ctrl/Alt/Shift/Win)." }
        }
    }
    if ($null -eq $key) { throw "Hotkey '$Text' has no key (e.g. Ctrl+Alt+S)." }
    if (-not ($mods -band (1 -bor 2 -bor 8))) { throw "Hotkey '$Text' needs Ctrl, Alt or Win, or it would fire while typing." }
    $names = @(); if ($mods -band 2) { $names += 'Ctrl' }; if ($mods -band 1) { $names += 'Alt' }; if ($mods -band 4) { $names += 'Shift' }; if ($mods -band 8) { $names += 'Win' }
    $keyName = if ($key -ge 0x70) { "F$($key - 0x6F)" } else { [string][char]$key }
    return @{ Modifiers = $mods; Key = $key; Text = (($names + $keyName) -join '+') }
}

Export-ModuleMember -Function *-Sagamore*
