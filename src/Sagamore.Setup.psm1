#Requires -Version 7.4
<#
    Sagamore.Setup -- the owner's one-time "set up from my folders" stage (dashboard page + scripts/Copy-SagamoreSetup.ps1).

    The flow, so nothing is ever visible to the wrong people and nothing is lost:
      1. SCAN    Joe points at a local folder (e.g. D:\Joe\Clients). Each top-level folder is listed with its size,
                 file count and newest change, and a suggested client (an existing one if the name matches).
      2. CHOOSE  Per folder: include or skip, which client (new or existing; two folders on one client = merged),
                 who can see that client, and which subfolders/files to leave out.
      3. CONFIG  The choices are written into the config like any manual edit. Preview + Apply then create each
                 client's folder, Teams channel and permissions. Subfolders whose names must be owner-only
                 (clientTemplate.lockedFolderNames, e.g. Invoices) are added to the client's folders so Apply creates
                 and locks them BEFORE any file arrives.
      4. COPY    Copy-SagamoreSetup.ps1 -WhatIf reports exactly what will happen; only after that preview passes can
                 the real copy run. Files are copied into the client's folder in the OneDrive-SYNCED library (one copy
                 in SharePoint; OneDrive uploads it), each copy is checked against its original (size + SHA-256), and
                 only then are the originals moved into a dated archive folder next to the source. Nothing is deleted.

    The plan (logs/setup-plan.json) is plain JSON:
      { "source": "D:\\Joe\\Clients",
        "items": [ { "folder": "Meridian Group", "client": "Meridian-Group", "exclude": ["Old stuff", "Admin/notes.txt"] } ] }
    'folder' is a top-level folder name under source; 'exclude' entries are paths relative to that folder (a folder
    excludes everything under it).

    Requires Sagamore.Common.psm1 (ConvertTo-SagamoreFolderName, Get-OrDefault) and Sagamore.Desktop.psm1
    (Get-SagamoreClientTerms) to be imported first.
#>

Set-StrictMode -Version Latest

# The archive folder this stage creates inside the source folder. Never scanned or offered again.
$script:ArchivePrefix = '_Sagamore archive'
# Files never copied: OS/Office litter and unfinished downloads (a real file starting with '_' IS copied).
$script:SkipFiles = @('desktop.ini', 'thumbs.db', '.ds_store')
$script:SkipLike = @('~$*', '*.tmp', '*.crdownload', '*.part', '*.partial')

function Test-SagamoreSetupSkipFile {
    <# PURE. True for files the setup copy never takes (they are left where they are, not archived). #>
    param([Parameter(Mandatory)][string]$Name)
    $n = $Name.ToLower()
    if ($n -in $script:SkipFiles) { return $true }
    foreach ($p in $script:SkipLike) { if ($n -like $p) { return $true } }
    return $false
}

function ConvertTo-SagamoreSetupDestPath {
    <#
        PURE. Local relative path (any separator) -> the SharePoint-safe relative path it gets under Clients/<client>:
        every FOLDER segment goes through ConvertTo-SagamoreFolderName (same rule as Import-SagamoreClients.ps1);
        a file name is kept as it is (Windows already rejects the characters SharePoint does).
          'Project X\Drafts\a b.docx' -IsFile -> 'Project-X/Drafts/a b.docx'
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Rel, [switch]$IsFile)
    $parts = @($Rel -split '[\\/]' | Where-Object { $_ })
    if (-not $parts.Count) { return '' }
    $out = for ($i = 0; $i -lt $parts.Count; $i++) {
        if ($IsFile -and $i -eq $parts.Count - 1) { $parts[$i] } else { ConvertTo-SagamoreFolderName $parts[$i] }
    }
    return ($out -join '/')
}

function Get-SagamoreSetupScan {
    <#
        Reads a local folder tree for the setup page. Changes nothing.
          @{ Root; Truncated; Folders = @( @{ Rel; Name; Depth; Files; Bytes; Newest } ); Locked = @{ <top> = [rel...] } }
        Folders: every folder down to -MaxDepth (top level = depth 1) with totals that INCLUDE everything below it.
        Locked:  per top-level folder, every subfolder at ANY depth whose name is in lockedFolderNames
                 (as SharePoint-safe relative paths), so the page can have Apply create and lock them first.
        Hidden/system items and this stage's own archive folder are skipped. Stops listing folders after
        -MaxFolders (Truncated = $true); totals stay correct because they come from the file list.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path, [string[]]$LockedNames = @(), [int]$MaxDepth = 3, [int]$MaxFolders = 3000)

    $root = [IO.Path]::GetFullPath($Path).TrimEnd('\', '/')
    $sep = [IO.Path]::DirectorySeparatorChar
    $relOf = { param($full) $full.Substring($root.Length).TrimStart('\', '/') -replace '\\', '/' }
    $skipItem = { param($i) ($i.Attributes -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System)) -or $i.Name.StartsWith($script:ArchivePrefix) }

    $folders = [ordered]@{}
    $locked = @{}
    $lockedSet = @($LockedNames | ForEach-Object { $_.ToLower() })
    $truncated = $false

    # Walk folders ourselves (not -Recurse) so hidden folders and the archive are pruned, not just filtered.
    $stack = [System.Collections.Generic.Stack[object]]::new()
    foreach ($d in @(Get-ChildItem -LiteralPath $root -Directory -Force -ErrorAction SilentlyContinue | Where-Object { -not (& $skipItem $_) })) { $stack.Push($d) }
    # Loose files directly in the root belong to no client folder, so they are not listed or copied.
    $files = [System.Collections.Generic.List[object]]::new()
    while ($stack.Count) {
        $d = $stack.Pop()
        $rel = & $relOf $d.FullName
        $parts = $rel.Split('/')
        $depth = $parts.Count
        if ($depth -le $MaxDepth) {
            if ($folders.Count -lt $MaxFolders) {
                $folders[$rel] = @{ Rel = $rel; Name = $d.Name; Depth = $depth; Files = 0; Bytes = [long]0; Newest = $null }
            } else { $truncated = $true }
        }
        if ($depth -gt 1 -and $d.Name.ToLower() -in $lockedSet) {
            $top = $parts[0]
            if (-not $locked.ContainsKey($top)) { $locked[$top] = [System.Collections.Generic.List[string]]::new() }
            $locked[$top].Add((ConvertTo-SagamoreSetupDestPath ($parts[1..($parts.Count - 1)] -join '/')))
        }
        foreach ($c in @(Get-ChildItem -LiteralPath $d.FullName -Directory -Force -ErrorAction SilentlyContinue | Where-Object { -not (& $skipItem $_) })) { $stack.Push($c) }
        foreach ($f in @(Get-ChildItem -LiteralPath $d.FullName -File -Force -ErrorAction SilentlyContinue | Where-Object { -not (& $skipItem $_) -and -not (Test-SagamoreSetupSkipFile $_.Name) })) { $files.Add($f) }
    }

    # Totals: each file counts toward every listed ancestor folder.
    foreach ($f in $files) {
        $parts = (& $relOf (Split-Path $f.FullName -Parent)).Split('/')
        for ($i = 1; $i -le [math]::Min($parts.Count, $MaxDepth); $i++) {
            $key = ($parts[0..($i - 1)] -join '/')
            $node = $folders[$key]
            if (-not $node) { continue }
            $node.Files++; $node.Bytes += $f.Length
            if (-not $node.Newest -or $f.LastWriteTime -gt $node.Newest) { $node.Newest = $f.LastWriteTime }
        }
    }
    $list = @($folders.Values | Sort-Object { $_.Rel } | ForEach-Object {
        @{ Rel = $_.Rel; Name = $_.Name; Depth = $_.Depth; Files = $_.Files; Bytes = $_.Bytes
           Newest = $(if ($_.Newest) { $_.Newest.ToString('yyyy-MM-dd') } else { $null }) }
    })
    $lockedOut = @{}; foreach ($k in $locked.Keys) { $lockedOut[$k] = @($locked[$k] | Sort-Object -Unique) }
    return @{ Root = $root; Truncated = $truncated; Folders = $list; Locked = $lockedOut; Separator = [string]$sep }
}

function Get-SagamoreSetupSuggestion {
    <#
        PURE. Which client a local folder probably belongs to:
          @{ Client; IsNew; Close = [string[]] }
        Exact = same name once both are made SharePoint-safe and compared without case, spaces or punctuation
                ('Meridian Group' = 'Meridian-Group')  -> that existing client.
        Otherwise a NEW client named ConvertTo-SagamoreFolderName(folder), plus Close: existing clients whose
        identifying words appear in the folder name ('Meridian old' -> Meridian-Group), for Joe to consider merging.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [Parameter(Mandatory)][string]$FolderName)
    $norm = { param($s) ((ConvertTo-SagamoreFolderName $s) -replace '[^\p{L}\p{N}]', '').ToLower() }
    $mine = & $norm $FolderName
    foreach ($c in @($Config.clients)) {
        if ((& $norm ([string]$c.name)) -eq $mine) { return @{ Client = [string]$c.name; IsNew = $false; Close = @() } }
    }
    $terms = Get-SagamoreClientTerms -Config $Config
    $close = @(foreach ($name in $terms.Keys) {
        foreach ($t in $terms[$name]) {
            if ([regex]::IsMatch($FolderName, '(?<![\p{L}\p{N}])' + [regex]::Escape($t) + '(?![\p{L}\p{N}])', 'IgnoreCase')) { $name; break }
        }
    })
    return @{ Client = (ConvertTo-SagamoreFolderName $FolderName); IsNew = $true; Close = $close }
}

function Test-SagamoreSetupExcluded {
    <# PURE. Is <Rel> (relative to the item's folder) excluded? An excluded folder excludes everything under it. #>
    param([Parameter(Mandatory)][string]$Rel, [string[]]$Exclude = @())
    $r = ($Rel -replace '\\', '/').Trim('/').ToLower()
    foreach ($e in $Exclude) {
        $x = ([string]$e -replace '\\', '/').Trim('/').ToLower()
        if ($x -and ($r -eq $x -or $r.StartsWith("$x/"))) { return $true }
    }
    return $false
}

function Test-SagamoreSetupPlan {
    <#
        Checks a setup plan against the SAVED config and the disk before anything runs. Returns error strings.
        Every item's client must already be in config (the page saves the config first), folders must be plain
        names of existing top-level folders, used once, and exclusions must be relative paths inside them.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][hashtable]$Config, [Parameter(Mandatory)]$Plan)
    $errs = [System.Collections.Generic.List[string]]::new()
    $source = [string](Get-OrDefault $Plan 'source' '')
    if (-not $source -or -not (Test-Path -LiteralPath $source -PathType Container)) { $errs.Add("The source folder '$source' does not exist."); return $errs.ToArray() }
    $items = @(Get-OrDefault $Plan 'items' @())
    if (-not $items.Count) { $errs.Add('Nothing is included.') }
    $clients = @($Config.clients | ForEach-Object { ([string]$_.name).ToLower() })
    $seen = @{}
    foreach ($it in $items) {
        $folder = [string](Get-OrDefault $it 'folder' '')
        $client = [string](Get-OrDefault $it 'client' '')
        if (-not $folder -or $folder -match '[\\/]' -or $folder -in @('.', '..')) { $errs.Add("'$folder' is not a folder name."); continue }
        if ($seen.ContainsKey($folder.ToLower())) { $errs.Add("'$folder' is included twice.") }
        $seen[$folder.ToLower()] = $true
        if (-not (Test-Path -LiteralPath (Join-Path $source $folder) -PathType Container)) { $errs.Add("'$folder' is not in $source any more.") }
        if ($client.ToLower() -notin $clients) { $errs.Add("'$folder' is set to client '$client', which is not in the saved config. Save the config first.") }
        foreach ($x in @(Get-OrDefault $it 'exclude' @())) {
            $xs = [string]$x
            if (-not $xs -or [IO.Path]::IsPathRooted($xs) -or @($xs -split '[\\/]') -contains '..') { $errs.Add("'$folder': '$xs' is not a path inside the folder.") }
        }
    }
    return $errs.ToArray()
}

function Get-SagamoreSetupCopyList {
    <#
        Every file one plan item would copy:
          @( @{ Source; Rel; DestRel; Bytes } )   Rel = path inside the item folder, DestRel = SharePoint-safe path
        Plus the files left out: @{ Files = ...; Excluded = <count>; Skipped = <count of litter files> }.
        Changes nothing.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Plan, [Parameter(Mandatory)]$Item)
    $base = Join-Path ([string]$Plan.source) ([string]$Item.folder)
    $exclude = @(Get-OrDefault $Item 'exclude' @() | ForEach-Object { [string]$_ })
    $out = [System.Collections.Generic.List[object]]::new(); $excluded = 0; $skipped = 0
    $stack = [System.Collections.Generic.Stack[string]]::new(); $stack.Push($base)
    while ($stack.Count) {
        $dir = $stack.Pop()
        foreach ($d in @(Get-ChildItem -LiteralPath $dir -Directory -Force -ErrorAction SilentlyContinue)) {
            if ($d.Name.StartsWith($script:ArchivePrefix) -or ($d.Attributes -band [IO.FileAttributes]::Hidden)) { continue }
            $rel = $d.FullName.Substring($base.Length).TrimStart('\', '/')
            if (Test-SagamoreSetupExcluded -Rel $rel -Exclude $exclude) { $excluded += @(Get-ChildItem -LiteralPath $d.FullName -File -Recurse -Force -ErrorAction SilentlyContinue).Count; continue }
            $stack.Push($d.FullName)
        }
        foreach ($f in @(Get-ChildItem -LiteralPath $dir -File -Force -ErrorAction SilentlyContinue)) {
            if ((Test-SagamoreSetupSkipFile $f.Name) -or ($f.Attributes -band ([IO.FileAttributes]::Hidden -bor [IO.FileAttributes]::System))) { $skipped++; continue }
            $rel = $f.FullName.Substring($base.Length).TrimStart('\', '/')
            if (Test-SagamoreSetupExcluded -Rel $rel -Exclude $exclude) { $excluded++; continue }
            $out.Add(@{ Source = $f.FullName; Rel = ($rel -replace '\\', '/'); DestRel = (ConvertTo-SagamoreSetupDestPath $rel -IsFile); Bytes = $f.Length })
        }
    }
    return @{ Files = @($out | Sort-Object { $_.Rel }); Excluded = $excluded; Skipped = $skipped }
}

function Get-SagamoreSetupArchivePath {
    <# PURE. Where an original goes after its copy is verified: <source>\_Sagamore archive <yyyy-MM-dd HHmm>\<folder>\<rel>. #>
    param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Rel, [datetime]$When = (Get-Date))
    $p = [IO.Path]::Combine($Source, "$script:ArchivePrefix $($When.ToString('yyyy-MM-dd HHmm'))", $Folder)
    foreach ($part in @($Rel -split '[\\/]' | Where-Object { $_ })) { $p = [IO.Path]::Combine($p, $part) }
    return $p
}

Export-ModuleMember -Function *-Sagamore*
