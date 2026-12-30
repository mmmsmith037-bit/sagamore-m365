#Requires -Version 7.4
<#
.SYNOPSIS
    Setup stage, last step: copies Joe's chosen folders into their clients' folders in the OneDrive-synced
    Sagamore library, checks every copy, then archives the originals. Always run with -WhatIf first.

.DESCRIPTION
    Reads a setup plan (JSON; format in src/Sagamore.Setup.psm1 and README "Setup from Joe's folders"). The
    dashboard page that writes it is not built yet, so for now the plan is written by hand. Never signs in and never changes permissions: files go into the client's folder in
    the synced library on this PC, OneDrive uploads them, and they take that folder's permissions.

    Refuses the WHOLE run (exit 2, nothing copied) if any included folder is not safe yet:
      - the client's folder (Clients/<client>) is not synced to this PC, or does not exist yet
        -> run Preview + Apply in the dashboard (tick Full install for new clients), let OneDrive sync, preview again
      - a subfolder with an owner-only name (clientTemplate.lockedFolderNames, e.g. Invoices) has not been created
        and locked by Apply yet. Copying would create it unlocked, i.e. visible to everyone on that client.

    Per file:
      COPY     not there yet                         -> copied
      SAME     already there, identical (SHA-256)    -> nothing copied (safe to re-run after an interruption)
      RENAME   a DIFFERENT file has that name        -> copied as 'Name (2).ext'; nothing is overwritten
    Each copy is compared with its original (size + SHA-256). Only verified files (COPY, RENAME, SAME) have their
    originals moved into <source>\_Sagamore archive <date time>\<folder>\..., keeping the folder structure.
    A file that fails stays exactly where it was. Folders left empty by the move are removed; nothing else is.
    Every file is recorded in logs/setup-history.csv.

    Exit code: 0 = all done (or preview passed), 1 = some files failed, 2 = refused (nothing copied).

.PARAMETER LibraryMountPoint
    Treat this folder as the synced root of the Sagamore library instead of reading OneDrive's own records
    (tests, or a sync OneDrive does not record).

.EXAMPLE
    ./scripts/Copy-SagamoreSetup.ps1 -PlanPath logs/setup-plan.json -WhatIf
    ./scripts/Copy-SagamoreSetup.ps1 -PlanPath logs/setup-plan.json
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$PlanPath,
    [string]$ConfigPath = (Join-Path $PSScriptRoot '..' 'config' 'sagamore.config.json'),
    [string]$LogDirectory = (Join-Path $PSScriptRoot '..' 'logs'),
    [string]$LibraryMountPoint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
foreach ($m in 'Common', 'Desktop', 'Setup') { Import-Module (Join-Path $PSScriptRoot '..' 'src' "Sagamore.$m.psm1") -Force }
$stamp = Get-Date
Initialize-SagamoreLog -Path (Join-Path $LogDirectory ('setup-copy-{0:yyyyMMdd-HHmmss}.log' -f $stamp))
$preview = [bool]$WhatIfPreference

# ------------------------------------------------------------------
# Plan and config
# ------------------------------------------------------------------
$cfg = Read-SagamoreConfig -Path $ConfigPath
$problems = @(Test-SagamoreConfig -Config $cfg -AllowPlaceholderClientId)   # never signs in, so no app id needed
if ($problems.Count) { $problems | ForEach-Object { Write-SagamoreLog $_ -Level ERROR }; exit 2 }
try { $plan = Get-Content -LiteralPath $PlanPath -Raw | ConvertFrom-Json -AsHashtable }
catch { Write-SagamoreLog "The setup plan is missing or not valid JSON: $PlanPath" -Level ERROR; exit 2 }
$planErrors = @(Test-SagamoreSetupPlan -Config $cfg -Plan $plan)
if ($planErrors.Count) { $planErrors | ForEach-Object { Write-SagamoreLog $_ -Level ERROR }; exit 2 }

$libraries = if ($LibraryMountPoint) {
    @(@{ Url = (Get-SagamoreSiteUrl -Config $cfg) + '/' + $cfg.site.library; MountPoint = [IO.Path]::GetFullPath($LibraryMountPoint) })
} else { @((Get-SagamoreOneDriveFacts).Libraries) }
$lockedNames = @(@(Get-OrDefault (Get-OrDefault $cfg 'clientTemplate' @{}) 'lockedFolderNames' @()) | ForEach-Object { ([string]$_).ToLower() })
$source = [string]$plan.source

Write-SagamoreLog ('=' * 60)
Write-SagamoreLog "  Sagamore setup copy$(if ($preview) { ' -- PREVIEW (nothing will be copied or moved)' })"
Write-SagamoreLog "  From: $source"
Write-SagamoreLog "  Folders: $(@($plan.items).Count)"
Write-SagamoreLog ('=' * 60)

# ------------------------------------------------------------------
# 1. Work out every file's fate, and refuse if anything is unsafe
# ------------------------------------------------------------------
$work = [System.Collections.Generic.List[object]]::new()
$blocked = [System.Collections.Generic.List[string]]::new()
foreach ($it in @($plan.items)) {
    $client = [string]$it.client
    $folder = [string]$it.folder
    $clientCfg = @($cfg.clients | Where-Object { $_.name -ieq $client })[0]
    $localRoot = Resolve-SagamoreLocalFolder -Config $cfg -Libraries $libraries -Path "Clients/$($clientCfg.name)"
    Write-SagamoreSection "$folder  ->  Clients/$($clientCfg.name)"

    if (-not $localRoot) {
        $blocked.Add("$folder -> $($clientCfg.name): the Sagamore library (Clients/$($clientCfg.name)) is not synced to this PC. Dashboard > OneDrive card > Open library > Sync, then preview again.")
        continue
    }
    if (-not (Test-Path -LiteralPath $localRoot -PathType Container)) {
        $blocked.Add("$folder -> $($clientCfg.name): Clients/$($clientCfg.name) is not on this PC yet ($localRoot). Run Preview + Apply in the dashboard (tick Full install for a new client), wait for OneDrive to sync, then preview again.")
        continue
    }

    # Owner-only subfolders must exist (created + locked by Apply) before anything is copied into them.
    $exclude = @(Get-OrDefault $it 'exclude' @() | ForEach-Object { [string]$_ })
    $itemPath = Join-Path $source $folder
    $configured = @(@(Get-OrDefault $clientCfg 'folders' @()) | ForEach-Object { ([string]$_.path).ToLower() }) +
                  @(@(Get-OrDefault (Get-OrDefault $cfg 'clientTemplate' @{}) 'subfolders' @()) | ForEach-Object { ([string]$_.path).ToLower() })
    foreach ($d in @(Get-ChildItem -LiteralPath $itemPath -Directory -Recurse -Force -ErrorAction SilentlyContinue | Where-Object { $_.Name.ToLower() -in $lockedNames })) {
        $rel = $d.FullName.Substring($itemPath.Length).TrimStart('\', '/')
        if (Test-SagamoreSetupExcluded -Rel $rel -Exclude $exclude) { continue }
        if (-not @(Get-ChildItem -LiteralPath $d.FullName -File -Recurse -Force -ErrorAction SilentlyContinue).Count) { continue }   # empty: nothing to protect
        $destRel = ConvertTo-SagamoreSetupDestPath $rel
        $destLocal = $localRoot; foreach ($p in $destRel.Split('/')) { $destLocal = [IO.Path]::Combine($destLocal, $p) }
        if ($destRel.ToLower() -notin $configured) {
            $blocked.Add("$folder -> $($clientCfg.name): '$destRel' must be owner-only but is not in the config. In the dashboard add it under that client as a folder with Owner-only access, save, then Preview + Apply.")
        } elseif (-not (Test-Path -LiteralPath $destLocal -PathType Container)) {
            $blocked.Add("$folder -> $($clientCfg.name): '$destRel' must be owner-only and has not been created by Apply yet. Run Preview + Apply, let OneDrive sync, then preview again.")
        }
    }

    $list = Get-SagamoreSetupCopyList -Plan $plan -Item $it
    $counts = @{ COPY = 0; SAME = 0; RENAME = 0 }; $bytes = [long]0
    foreach ($f in $list.Files) {
        $target = $localRoot; foreach ($p in $f.DestRel.Split('/')) { $target = [IO.Path]::Combine($target, $p) }
        $fate = 'COPY'
        if (Test-Path -LiteralPath $target -PathType Leaf) {
            $same = (Get-Item -LiteralPath $target).Length -eq $f.Bytes -and
                    (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $f.Source -Algorithm SHA256).Hash
            $fate = if ($same) { 'SAME' } else { 'RENAME' }
        }
        $counts[$fate]++
        if ($fate -ne 'SAME') { $bytes += $f.Bytes }
        if ($fate -eq 'RENAME') { Write-SagamoreLog "  RENAME $($f.Rel): a different file with that name is already there; this one will be kept as '... (2)'." -Level WARN }
        $work.Add(@{ Item = $it; Client = $clientCfg.name; File = $f; Target = $target; Fate = $fate
                     Archive = (Get-SagamoreSetupArchivePath -Source $source -Folder $folder -Rel $f.Rel -When $stamp) })
    }
    Write-SagamoreLog ("  {0} to copy ({1:N1} MB), {2} already there, {3} renamed, {4} left out, {5} system/temp files ignored" -f `
        $counts.COPY, ($bytes / 1MB), $counts.SAME, $counts.RENAME, $list.Excluded, $list.Skipped) -Level PLAN
    Write-SagamoreLog "  Into:      $localRoot" -Level PLAN
    Write-SagamoreLog "  Originals: archived to $(Join-Path $source "_Sagamore archive $($stamp.ToString('yyyy-MM-dd HHmm'))") after each copy is checked" -Level PLAN
}

if ($blocked.Count) {
    Write-SagamoreSection 'Not safe to copy yet'
    $blocked | ForEach-Object { Write-SagamoreLog $_ -Level ERROR }
    Write-SagamoreLog 'Nothing was copied or moved.' -Level ERROR
    exit 2
}
if ($preview) {
    Write-SagamoreLog ''
    Write-SagamoreLog "Preview passed: $($work.Count) file(s) checked. Nothing was copied or moved. Run the copy to go ahead." -Level SUCCESS
    exit 0
}

# ------------------------------------------------------------------
# 2. Copy, verify, archive
# ------------------------------------------------------------------
Write-SagamoreSection 'Copying'
$history = Join-Path $LogDirectory 'setup-history.csv'
$rows = [System.Collections.Generic.List[object]]::new()
$failed = 0; $done = 0
foreach ($w in $work) {
    $f = $w.File; $result = ''; $detail = ''; $dest = $w.Target
    try {
        if ($w.Fate -ne 'SAME') {
            $dir = Split-Path $dest -Parent
            if ($w.Fate -eq 'RENAME' -or (Test-Path -LiteralPath $dest)) { $dest = Join-Path $dir (Get-SagamoreFreeName -Folder $dir -Name (Split-Path $dest -Leaf)) }
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            Copy-Item -LiteralPath $f.Source -Destination $dest
            $okSize = (Get-Item -LiteralPath $dest).Length -eq $f.Bytes
            $okHash = $okSize -and (Get-FileHash -LiteralPath $dest -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $f.Source -Algorithm SHA256).Hash
            if (-not $okHash) { throw 'the copy does not match the original (size or SHA-256); the original was left in place' }
        }
        New-Item -ItemType Directory -Path (Split-Path $w.Archive -Parent) -Force | Out-Null
        Move-Item -LiteralPath $f.Source -Destination $w.Archive
        $result = $(if ($w.Fate -eq 'SAME') { 'Same' } else { 'Copied' }); $detail = $(if ($w.Fate -eq 'RENAME') { "renamed: $(Split-Path $dest -Leaf)" } else { '' })
        $done++
        if ($done % 50 -eq 0) { Write-SagamoreLog "  $done done..." -Level INFO }
    } catch {
        $failed++; $result = 'Failed'; $detail = $_.Exception.Message
        Write-SagamoreLog "FAILED $($w.Item.folder)/$($f.Rel): $detail" -Level ERROR
    }
    $rows.Add([pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); WindowsUser = [Environment]::UserName; Client = $w.Client
                                 Source = $f.Source; Destination = $dest; Bytes = $f.Bytes; Result = $result; Detail = $detail })
}
if ($rows.Count) { $rows | Export-Csv -Path $history -Append -Encoding utf8 }

# Remove folders the move left empty (deepest first). A folder with anything left in it is kept.
foreach ($it in @($plan.items)) {
    $itemPath = Join-Path $source ([string]$it.folder)
    $dirs = @(Get-ChildItem -LiteralPath $itemPath -Directory -Recurse -Force -ErrorAction SilentlyContinue | Sort-Object { $_.FullName.Length } -Descending) + @(Get-Item -LiteralPath $itemPath)
    foreach ($d in $dirs) { if (-not @(Get-ChildItem -LiteralPath $d.FullName -Force -ErrorAction SilentlyContinue).Count) { Remove-Item -LiteralPath $d.FullName -Force } }
}

Write-SagamoreLog ''
Write-SagamoreLog "Done: $done file(s) in place (copied or already identical), $failed failed. History: $history" -Level $(if ($failed) { 'WARN' } else { 'SUCCESS' })
Write-SagamoreLog 'OneDrive is uploading the copies; they appear in each client''s Teams channel (Client Files tab) as they finish.' -Level INFO
exit ($failed -gt 0 ? 1 : 0)
