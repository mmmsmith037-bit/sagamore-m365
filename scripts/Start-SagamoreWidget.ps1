#Requires -Version 7.4
<#
.SYNOPSIS
    Sagamore Save: a small always-on-top window for saving work into the right client's folder.

.DESCRIPTION
    For the owner (Joe) on his own PC. Windows only. Needs the Sagamore library synced by OneDrive
    (dashboard > OneDrive card > Open library > Sync), because everything is saved INTO the synced folder:
    one copy, OneDrive uploads it, it takes the folder's permissions and keeps AutoSave and version history.
    Nothing here signs in to Microsoft 365 or changes permissions.

    The window:
      1. Client  - the Teams channels from config (each client's private channel, plus standard channels).
      2. Folder  - that channel's folders from config (Invoices etc.).
         Below: who can open files there (from config), and where that folder is on this PC.
      3. "Save open Excel workbook here" - checks the workbook's contents for OTHER clients' names, shows who will
         be able to open it, asks to confirm (twice if another client is mentioned), then does Excel's Save As
         into the synced folder. Excel keeps the workbook open there, so AutoSave continues in the new place.
         The old copy (if it had been saved somewhere else before) is left where it was, and the window says where.
      4. Drop zone - drag files from anywhere (desktop, Downloads, an e-mail saved to disk). Same check and
         confirmation, then each file is MOVED into the folder. Folders are not accepted (see README).
      5. "Open folder" - opens that folder in File Explorer.
      Pin - keep the window on top of other windows (on by default).

    Always at hand:
      - Tray icon (by the clock): double-click shows/hides the window. Right-click: Show, Open dashboard, Exit.
        Closing or minimising the window only hides it to the tray; Exit (tray menu) really quits.
      - Global hotkey, Ctrl+Alt+S by default (-HotKey to change): brings the window up from any program with the
        open Excel workbook's name filled in. If another program already owns that key, the window says so.
      - One copy only: starting it again shows the running one instead of adding a second tray icon.
      - Start with Windows: ./scripts/New-SagamoreShortcut.ps1 -Widget -Startup  (starts in the tray, -Tray).

    Never overwrites: if the name is taken, it offers "Name (2)" or cancel. Every save/move is added to
    logs/drop-history.csv, like the drop folder's sends.

.PARAMETER LibraryMountPoint
    Treat this folder as the synced root of the Sagamore library instead of reading OneDrive's own records.

.PARAMETER HotKey
    Global hotkey that brings the window up, e.g. 'Ctrl+Alt+S' (default), 'Ctrl+Shift+F9', 'Win+Alt+S'.

.PARAMETER Tray
    Start hidden in the tray (used by the start-with-Windows shortcut). The hotkey or the tray icon shows it.

.PARAMETER SelfTest
    Build the window, the tray icon and the hotkey helper and check every control exists, without showing
    anything or registering the hotkey. Used by the tests.

.EXAMPLE
    ./scripts/Start-SagamoreWidget.ps1
    ./scripts/New-SagamoreShortcut.ps1 -Widget      # desktop shortcut "Sagamore Save", no console window
#>
[CmdletBinding()]
param(
    # Both default to the repo's config/ and logs/ (worked out below, not here: see $here).
    [string]$ConfigPath,
    [string]$LogDirectory,
    [string]$LibraryMountPoint,
    [string]$HotKey = 'Ctrl+Alt+S',
    [switch]$Tray,
    [switch]$SelfTest
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { throw 'Sagamore Save is a Windows program.' }

# This script's folder. $PSScriptRoot is empty when the script is not started as a file (e.g. pasted into the
# console or run from an editor selection), which on Joe's PC made the default config path fail. Fall back to the
# command path, then to a 'scripts' folder under the current folder (i.e. started from the repo folder).
$here = if ($PSScriptRoot) { $PSScriptRoot }
        elseif ($PSCommandPath) { Split-Path $PSCommandPath -Parent }
        elseif (Test-Path (Join-Path (Get-Location).Path 'scripts' 'Start-SagamoreWidget.ps1')) { Join-Path (Get-Location).Path 'scripts' }
        elseif (Test-Path (Join-Path (Get-Location).Path 'Start-SagamoreWidget.ps1')) { (Get-Location).Path }
        else { throw 'Start Sagamore Save from its folder: cd to the sagamore-m365 folder, then run  pwsh -sta -File scripts\Start-SagamoreWidget.ps1' }
if (-not $ConfigPath) { $ConfigPath = Join-Path $here '..' 'config' 'sagamore.config.json' }
if (-not $LogDirectory) { $LogDirectory = Join-Path $here '..' 'logs' }

# WPF only works on a single-threaded-apartment thread. Start again with -STA if this one is not.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $again = @('-NoProfile', '-STA', '-File', (Join-Path $here 'Start-SagamoreWidget.ps1')) + @($PSBoundParameters.GetEnumerator() | ForEach-Object {
        if ($_.Value -is [switch]) { if ($_.Value) { "-$($_.Key)" } } else { "-$($_.Key)"; [string]$_.Value }
    })
    & (Get-Process -Id $PID).Path @again
    exit $LASTEXITCODE
}

Import-Module (Join-Path $here '..' 'src' 'Sagamore.Common.psm1') -Force
Import-Module (Join-Path $here '..' 'src' 'Sagamore.Desktop.psm1') -Force
Import-Module (Join-Path $here '..' 'src' 'Sagamore.Office.psm1') -Force
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms, System.Drawing

$hk = ConvertTo-SagamoreHotKey -Text $HotKey    # throws a plain-English error for a bad -HotKey

# ------------------------------------------------------------------
# One copy per Windows user. A second start just asks the running one to show itself, then exits.
#   Mutex      Local\SagamoreSave.Running : held while the widget runs
#   Event      Local\SagamoreSave.Show    : set by a second start; the running one polls it (every 0.5 s)
# ------------------------------------------------------------------
$showSignal = [Threading.EventWaitHandle]::new($false, 'AutoReset', 'Local\SagamoreSave.Show')
$created = $false
$script:Running = if ($SelfTest) { $null } else { [Threading.Mutex]::new($true, 'Local\SagamoreSave.Running', [ref]$created) }
if (-not $SelfTest -and -not $created) {
    [void]$showSignal.Set()
    exit 0
}

# Global hotkey helper. RegisterHotKey delivers WM_HOTKEY to a window; this hooks the widget's window and
# raises a .NET event that PowerShell handles on the UI thread. (A PowerShell scriptblock cannot be the
# window hook itself: the hook has a 'ref bool handled' parameter.)
if (-not ('SagamoreHotKey' -as [type])) { try {
    $refs = @([Windows.Interop.HwndSource].Assembly.Location, [Windows.Threading.Dispatcher].Assembly.Location,
              [System.ComponentModel.Component].Assembly.Location)
    Add-Type -ReferencedAssemblies $refs -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Windows.Interop;
public sealed class SagamoreHotKey : IDisposable {
    [DllImport("user32.dll", SetLastError = true)] static extern bool RegisterHotKey(IntPtr hWnd, int id, uint mods, uint vk);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr hWnd, int id);
    const int WM_HOTKEY = 0x0312, Id = 0x5A65;
    const uint MOD_NOREPEAT = 0x4000;   // holding the keys down fires once, not repeatedly
    readonly HwndSource _src;
    public event EventHandler Pressed;
    public bool Registered { get; private set; }
    public int Error { get; private set; }
    public SagamoreHotKey(IntPtr hwnd, uint modifiers, uint key) {
        _src = HwndSource.FromHwnd(hwnd);
        _src.AddHook(Hook);
        Registered = RegisterHotKey(hwnd, Id, modifiers | MOD_NOREPEAT, key);
        if (!Registered) Error = Marshal.GetLastWin32Error();   // 1409 = already taken by another program
    }
    IntPtr Hook(IntPtr h, int msg, IntPtr w, IntPtr l, ref bool handled) {
        if (msg == WM_HOTKEY && w.ToInt32() == Id) { handled = true; var p = Pressed; if (p != null) p(this, EventArgs.Empty); }
        return IntPtr.Zero;
    }
    public void Dispose() { if (Registered) UnregisterHotKey(_src.Handle, Id); _src.RemoveHook(Hook); }
}
'@
} catch {
    # Compiling the helper failed (e.g. a .NET difference on this PC). Carry on without the hotkey; the window
    # and tray icon still work. The reason is shown in the window's status line.
    $script:HotKeyBuildError = $_.Exception.Message
} }

function Show-Box([string]$Text, [string]$Buttons = 'OK', [string]$Icon = 'Information') {
    # Owned by the widget so the box appears on top of it, not behind other windows.
    $owner = if ($script:Win -and $script:Win.IsVisible) { $script:Win } else { $null }
    if ($owner) { [Windows.MessageBox]::Show($owner, $Text, 'Sagamore Save', $Buttons, $Icon) }
    else { [Windows.MessageBox]::Show($Text, 'Sagamore Save', $Buttons, $Icon) }
}

# ------------------------------------------------------------------
# Config and destinations (the same list the drop folder offers)
# ------------------------------------------------------------------
try {
    $cfg = Read-SagamoreConfig -Path $ConfigPath
    $problems = @(Test-SagamoreConfig -Config $cfg -AllowPlaceholderClientId)
    if ($problems.Count) { throw ($problems -join "`n") }
} catch {
    if ($SelfTest) { throw }
    Show-Box "Sagamore Save could not read the config:`n`n$($_.Exception.Message)" 'OK' 'Error' | Out-Null
    exit 1
}
$dests = @(Get-SagamoreDropDestinations -Config $cfg)
New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
$history = Join-Path $LogDirectory 'drop-history.csv'

function Get-Libraries {
    if ($LibraryMountPoint) { return @(@{ Url = (Get-SagamoreSiteUrl -Config $cfg) + '/' + $cfg.site.library; MountPoint = [IO.Path]::GetFullPath($LibraryMountPoint) }) }
    return @((Get-SagamoreOneDriveFacts).Libraries)
}
$script:Libraries = Get-Libraries

# ------------------------------------------------------------------
# Window
# ------------------------------------------------------------------
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Sagamore Save" Width="340" SizeToContent="Height" ResizeMode="CanMinimize"
        Topmost="True" WindowStartupLocation="Manual" FontFamily="Segoe UI" FontSize="12">
  <StackPanel Margin="10">
    <DockPanel>
      <CheckBox x:Name="Pin" DockPanel.Dock="Right" IsChecked="True" Content="Pin on top" VerticalAlignment="Center"/>
      <TextBlock Text="Save to a client" FontWeight="SemiBold" FontSize="14"/>
    </DockPanel>
    <TextBlock Text="Client" Margin="0,8,0,2" Foreground="#555"/>
    <ComboBox x:Name="Client" IsEditable="True" IsTextSearchEnabled="True"/>
    <TextBlock Text="Folder" Margin="0,6,0,2" Foreground="#555"/>
    <ComboBox x:Name="Folder"/>
    <Border Margin="0,8,0,0" Padding="6" Background="#F4F6F8" CornerRadius="4">
      <StackPanel>
        <TextBlock x:Name="Audience" TextWrapping="Wrap"/>
        <TextBlock x:Name="Where" TextWrapping="Wrap" Margin="0,4,0,0" Foreground="#555"/>
      </StackPanel>
    </Border>
    <TextBlock Text="Name for the Excel file" Margin="0,8,0,2" Foreground="#555"/>
    <TextBox x:Name="FileName"/>
    <Button x:Name="SaveExcel" Content="Save open Excel workbook here" Margin="0,6,0,0" Padding="6" FontWeight="SemiBold"/>
    <Border x:Name="Drop" AllowDrop="True" Margin="0,8,0,0" Padding="14" BorderBrush="#8A9BB0" BorderThickness="1.5"
            CornerRadius="6" Background="#FAFBFC">
      <TextBlock x:Name="DropText" Text="Drop files here to move them into this folder" TextAlignment="Center" TextWrapping="Wrap" Foreground="#555"/>
    </Border>
    <DockPanel Margin="0,8,0,0">
      <Button x:Name="Refresh" DockPanel.Dock="Right" Content="Check sync" Padding="6,2" Margin="6,0,0,0"/>
      <Button x:Name="OpenDashboard" DockPanel.Dock="Right" Content="Dashboard" Padding="6,2" Margin="6,0,0,0"
              ToolTip="Open the Sagamore dashboard: who can see what, setup from your folders, Preview/Apply"/>
      <Button x:Name="OpenFolder" Content="Open folder" Padding="6,2"/>
    </DockPanel>
    <TextBlock x:Name="Status" TextWrapping="Wrap" Margin="0,8,0,0"/>
  </StackPanel>
</Window>
'@
$script:Win = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xaml))
$ui = @{}
foreach ($n in 'Pin', 'Client', 'Folder', 'Audience', 'Where', 'FileName', 'SaveExcel', 'Drop', 'DropText', 'Refresh', 'OpenFolder', 'OpenDashboard', 'Status') {
    $ui[$n] = $script:Win.FindName($n)
    if (-not $ui[$n]) { throw "Widget layout is missing control '$n'." }
}
if ($SelfTest) {
    # Tray icon and hotkey helper can be built without showing anything; the hotkey itself is not registered.
    $ni = [Windows.Forms.NotifyIcon]::new(); $ni.Dispose()
    $null = [Windows.Interop.WindowInteropHelper]::new($script:Win).EnsureHandle()
    Write-Output "SELFTEST OK: $($ui.Count) controls, $($dests.Count) destinations, hotkey $($hk.Text), helper $([bool]('SagamoreHotKey' -as [type]))"
    exit 0
}

# Bottom-right of the main screen, above the taskbar.
$wa = [Windows.SystemParameters]::WorkArea
$script:Win.Left = $wa.Right - 360; $script:Win.Top = $wa.Bottom - 560

foreach ($d in $dests) { [void]$ui.Client.Items.Add($d.Channel) }

# ------------------------------------------------------------------
# State: what is selected, and where it is on this PC
# ------------------------------------------------------------------
function Get-Selection {
    $d = $dests | Where-Object { $_.Channel -eq [string]$ui.Client.SelectedItem } | Select-Object -First 1
    if (-not $d) { return $null }
    $folder = [string]$ui.Folder.SelectedItem
    if (-not $folder) { $folder = $d.Root }
    $local = Resolve-SagamoreLocalFolder -Config $cfg -Libraries $script:Libraries -Path $folder
    $ready = [bool]($local -and (Test-Path -LiteralPath $local -PathType Container))
    $client = if ($d.Type -eq 'Private') { ($d.Root -split '/')[-1] } else { $d.Channel }
    return @{ Dest = $d; Folder = $folder; Local = $local; Ready = $ready; Client = $client }
}

function Format-Audience($Folder) {
    $a = Get-SagamoreFolderAudience -Config $cfg -Path $Folder
    $lines = @($a.Entries | ForEach-Object { "  - $($_.Name): $($_.Level)" })
    return "Who can open files here ($($a.Entries.Count)):`n" + ($lines -join "`n")
}

function Update-View {
    $s = Get-Selection
    if (-not $s) {
        $ui.Audience.Text = 'Pick a client.'; $ui.Where.Text = ''
        $ui.SaveExcel.IsEnabled = $false; $ui.Drop.IsEnabled = $false; $ui.OpenFolder.IsEnabled = $false
        return
    }
    $ui.Audience.Text = Format-Audience $s.Folder
    if ($s.Ready) {
        $ui.Where.Text = "On this PC: $($s.Local)"
        $ui.DropText.Text = "Drop files here to move them into $($s.Folder.Split('/')[-1])"
    } elseif ($s.Local) {
        $ui.Where.Text = "Not on this PC yet: $($s.Local). Wait for OneDrive to finish syncing, then click Check sync."
    } else {
        $ui.Where.Text = 'This folder is not synced to this PC. In the dashboard: OneDrive card > Open library > Sync. Then click Check sync.'
    }
    $ui.SaveExcel.IsEnabled = $s.Ready; $ui.Drop.IsEnabled = $s.Ready; $ui.OpenFolder.IsEnabled = $s.Ready
}

function Set-Status([string]$Text, [string]$Kind = 'info') {
    $ui.Status.Text = $Text
    $hex = switch ($Kind) { 'ok' { '#1B7F3B' } 'warn' { '#A35A00' } 'error' { '#B42318' } default { '#333333' } }
    $ui.Status.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString($hex)
}

function Add-History([string]$File, [long]$Bytes, $Sel, [string]$Result, [string]$Detail) {
    [pscustomobject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); WindowsUser = [Environment]::UserName; File = $File; Bytes = $Bytes
                       Channel = $Sel.Dest.Channel; Folder = $Sel.Folder; Result = $Result; Detail = "Sagamore Save: $Detail" } |
        Export-Csv -Path $history -Append -Encoding utf8
}

function Confirm-Filing($Sel, [string[]]$Names, $Checks) {
    <#
        One confirmation for everything about to be filed: where, who can open it, and the contents check.
        If any file mentions another client, a second, explicit question follows. Returns $true to go ahead.
    #>
    $files = ($Names | ForEach-Object { "  - $_" }) -join "`n"
    $checkLines = @()
    $warn = $false
    for ($i = 0; $i -lt $Names.Count; $i++) {
        $c = $Checks[$i]
        $mark = switch ($c.Status) { 'ok' { 'OK' } 'warn' { 'CHECK' } default { '?' } }
        if ($c.Status -eq 'warn') { $warn = $true }
        $checkLines += "  [$mark] $($Names[$i]): $($c.Message)"
    }
    $msg = "File into  # $($Sel.Dest.Channel)  >  $($Sel.Folder)`n`n$files`n`n$(Format-Audience $Sel.Folder)`n`nContents check:`n$($checkLines -join "`n")`n`nGo ahead?"
    $r = Show-Box $msg 'YesNo' $(if ($warn) { 'Warning' } else { 'Question' })
    if ($r -ne 'Yes') { return $false }
    if ($warn) {
        $r = Show-Box "At least one file mentions a different client.`n`nAre you sure it belongs to $($Sel.Client)? Everyone listed for this folder will be able to open it." 'YesNo' 'Warning'
        if ($r -ne 'Yes') { return $false }
    }
    return $true
}

# ------------------------------------------------------------------
# Events
# ------------------------------------------------------------------
$ui.Pin.Add_Click({ $script:Win.Topmost = [bool]$ui.Pin.IsChecked })

$ui.Client.Add_SelectionChanged({
    $ui.Folder.Items.Clear()
    $d = $dests | Where-Object { $_.Channel -eq [string]$ui.Client.SelectedItem } | Select-Object -First 1
    if ($d) {
        foreach ($f in $d.Folders) { [void]$ui.Folder.Items.Add($f) }
        $ui.Folder.SelectedIndex = 0
    }
    Update-View
})
$ui.Folder.Add_SelectionChanged({ Update-View })

$ui.Refresh.Add_Click({
    $script:Libraries = Get-Libraries
    Update-View
    Set-Status $(if ($script:Libraries.Count) { "OneDrive syncs $($script:Libraries.Count) SharePoint location(s) on this PC." } else { 'OneDrive is not syncing any SharePoint library on this PC.' }) 'info'
})

function Open-Dashboard {
    # Starts the dashboard hidden, or reopens the running one (Start-SagamoreDashboard.ps1 handles that itself).
    Start-Process (Get-Process -Id $PID).Path -ArgumentList @('-NoProfile', '-WindowStyle', 'Hidden', '-File', "`"$(Join-Path $here 'Start-SagamoreDashboard.ps1')`"", '-Hidden') -WindowStyle Hidden
    Set-Status 'Opening the dashboard in your browser...' 'info'
}
$ui.OpenDashboard.Add_Click({ Open-Dashboard })

$ui.OpenFolder.Add_Click({ $s = Get-Selection; if ($s -and $s.Ready) { Invoke-Item -LiteralPath $s.Local } })

# Pre-fill the name with the open workbook's name when the window gets focus (cheap, and only if the box is empty).
$script:Win.Add_Activated({
    if ($ui.FileName.Text) { return }
    try { $info = Get-SagamoreExcelWorkbook; if (-not $info.Error) { $ui.FileName.Text = $info.BaseName } } catch { }
})

$ui.SaveExcel.Add_Click({
    $s = Get-Selection
    if (-not ($s -and $s.Ready)) { return }
    $info = Get-SagamoreExcelWorkbook
    if ($info.Error) { Set-Status $info.Error 'warn'; return }

    $base = ConvertTo-SagamoreSafeFileName $(if ($ui.FileName.Text) { $ui.FileName.Text } else { $info.BaseName })
    if (-not $base) { Set-Status 'Type a file name first (letters and numbers; not  " * : < > ? / \ |).' 'warn'; return }
    $name = "$base$($info.Extension)"
    $target = Join-Path $s.Local $name
    if ($info.FullName -ieq $target) { Set-Status "It is already saved there. AutoSave keeps it up to date." 'ok'; return }
    if (Test-Path -LiteralPath $target) {
        $alt = Get-SagamoreFreeName -Folder $s.Local -Name $name
        if ((Show-Box "A file called '$name' is already in $($s.Folder).`n`nSave this one as '$alt' instead?`n(The existing file is never replaced from here.)" 'YesNo' 'Question') -ne 'Yes') { return }
        $name = $alt; $target = Join-Path $s.Local $name
    }

    # Check the workbook's contents via a temporary copy (the open workbook itself is not touched).
    $tmp = $null
    try {
        $tmp = Export-SagamoreWorkbookSnapshot -Info $info
        $t = Get-SagamoreFileText -Path $tmp
    } catch {
        $t = @{ Text = ''; Read = $false }
    } finally { if ($tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } }
    $check = Test-SagamoreFilingCheck -Config $cfg -Client $s.Client -FileName $name -Text $t.Text -TextRead $t.Read
    if (-not (Confirm-Filing $s @($name) @($check))) { Set-Status 'Not saved.' 'info'; return }

    $before = $info.FullName
    $err = Save-SagamoreWorkbookAs -Info $info -Path $target
    if ($err) { Set-Status $err 'error'; Add-History $name 0 $s 'Failed' $err; return }
    $size = (Get-Item -LiteralPath $target -ErrorAction SilentlyContinue).Length
    Add-History $name ([long]$size) $s 'Sent' "Excel Save As into synced folder (was: $(if ($info.IsNew) { 'new, unsaved' } else { $before }))"
    $note = if ($info.IsNew) { '' } else { "`nThe earlier copy is still at $before (it no longer changes)." }
    Set-Status "Saved to $($s.Folder)/$name. OneDrive is uploading it; Excel now works on this copy with AutoSave.$note" 'ok'
    $ui.FileName.Text = ''
})

$ui.Drop.Add_DragOver({
    param($src, $e)
    $e.Effects = if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { 'Move' } else { 'None' }
    $e.Handled = $true
})

$ui.Drop.Add_Drop({
    param($src, $e)
    $s = Get-Selection
    if (-not ($s -and $s.Ready)) { return }
    $paths = @($e.Data.GetData([Windows.DataFormats]::FileDrop))
    $folders = @($paths | Where-Object { Test-Path -LiteralPath $_ -PathType Container })
    $files = @($paths | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf })
    if ($folders.Count) {
        Show-Box "Folders are not moved from here ($(($folders | Split-Path -Leaf) -join ', ')).`n`nA dropped folder could carry a name like 'Invoices' that is meant to be owner-only. Drop the files inside it instead." 'OK' 'Information' | Out-Null
    }
    $busy = @($files | Where-Object { Test-SagamoreFileBusy $_ })
    $files = @($files | Where-Object { $_ -notin $busy })
    if ($busy.Count) { Set-Status "Still open in another program, close first: $(($busy | Split-Path -Leaf) -join ', ')" 'warn' }
    if (-not $files.Count) { return }

    $names = @($files | Split-Path -Leaf)
    $checks = @($files | ForEach-Object {
        $t = Get-SagamoreFileText -Path $_
        Test-SagamoreFilingCheck -Config $cfg -Client $s.Client -FileName (Split-Path $_ -Leaf) -Text $t.Text -TextRead $t.Read
    })
    if (-not (Confirm-Filing $s $names $checks)) { Set-Status 'Nothing moved.' 'info'; return }

    $taken = @($names | Where-Object { Test-Path -LiteralPath (Join-Path $s.Local $_) })
    $onConflict = 'Fail'
    if ($taken.Count) {
        $r = Show-Box "Already in $($s.Folder): $($taken -join ', ').`n`nYes = keep both (the new one gets ' (2)')`nNo = skip those files" 'YesNoCancel' 'Question'
        if ($r -eq 'Cancel') { Set-Status 'Nothing moved.' 'info'; return }
        if ($r -eq 'Yes') { $onConflict = 'KeepBoth' }
    }
    $done = 0; $skipped = @()
    foreach ($f in $files) {
        $size = (Get-Item -LiteralPath $f).Length
        $r = Move-SagamoreFileToFolder -Source $f -Folder $s.Local -OnConflict $onConflict
        if ($r.Moved) { $done++; Add-History (Split-Path $r.Path -Leaf) $size $s 'Sent' "moved from $f" }
        else { $skipped += (Split-Path $f -Leaf); Add-History (Split-Path $f -Leaf) $size $s 'Skipped' $r.Reason }
    }
    $msg = "Moved $done file(s) into $($s.Folder). OneDrive is uploading them."
    if ($skipped.Count) { $msg += " Skipped: $($skipped -join ', ')." }
    Set-Status $msg $(if ($skipped.Count) { 'warn' } else { 'ok' })
})

Update-View
Set-Status $(if ($script:Libraries.Count) { 'Pick a client.' } else { 'The Sagamore library is not synced to this PC yet (dashboard > OneDrive card > Open library > Sync).' }) $(if ($script:Libraries.Count) { 'info' } else { 'warn' })

# ------------------------------------------------------------------
# Tray icon, hotkey, and staying alive while hidden
# (The icon is $trayIcon, NOT $tray: PowerShell names ignore case, so $tray IS the [switch] parameter -Tray.)
# ------------------------------------------------------------------
function Show-Widget {
    # Fill the name from Excel each time it is called up (that is what the hotkey is for). A problem talking to
    # Excel must never stop the window from opening, so it is only reported.
    try {
        $info = Get-SagamoreExcelWorkbook
        if (-not $info.Error) { $ui.FileName.Text = $info.BaseName }
    } catch { Set-Status "Could not read the open workbook's name: $($_.Exception.Message)" 'warn' }
    $script:Win.Show()
    if ($script:Win.WindowState -eq 'Minimized') { $script:Win.WindowState = 'Normal' }
    $script:Win.Topmost = $true; [void]$script:Win.Activate(); $script:Win.Topmost = [bool]$ui.Pin.IsChecked
    [void]$ui.Client.Focus()
}
function Hide-Widget([switch]$Explain) {
    $script:Win.Hide()
    if ($Explain -and -not $script:Explained) {
        $script:Explained = $true
        $trayIcon.ShowBalloonTip(4000, 'Sagamore Save is still running', "Bring it back with $($hk.Text), or double-click this icon. Exit from the icon's menu.", 'Info')
    }
}
$script:Quitting = $false
function Exit-Widget {
    $script:Quitting = $true
    if ($script:HotKeyHelper) { try { $script:HotKeyHelper.Dispose() } catch { } }
    $trayIcon.Visible = $false; $trayIcon.Dispose()
    $script:Win.Close()
    if ($script:Running) { $script:Running.ReleaseMutex(); $script:Running.Dispose() }
    [Windows.Threading.Dispatcher]::CurrentDispatcher.InvokeShutdown()
}

$trayIcon = [Windows.Forms.NotifyIcon]::new()
$trayIcon.Icon = [Drawing.Icon]::ExtractAssociatedIcon((Get-Process -Id $PID).Path)
$trayIcon.Text = "Sagamore Save ($($hk.Text))"
$menu = [Windows.Forms.ContextMenuStrip]::new()
[void]$menu.Items.Add('Show Sagamore Save', $null, { Show-Widget })
[void]$menu.Items.Add('Open dashboard', $null, { Open-Dashboard })
[void]$menu.Items.Add('-')
[void]$menu.Items.Add('Exit', $null, { Exit-Widget })
$trayIcon.ContextMenuStrip = $menu
$trayIcon.Add_MouseDoubleClick({ if ($script:Win.IsVisible) { Hide-Widget } else { Show-Widget } })
$trayIcon.Visible = $true

# Close (X) and minimise hide to the tray; only Exit quits.
$script:Win.Add_Closing({ param($src, $e) if (-not $script:Quitting) { $e.Cancel = $true; Hide-Widget -Explain } })
$script:Win.Add_StateChanged({ if ($script:Win.WindowState -eq 'Minimized') { $script:Win.WindowState = 'Normal'; Hide-Widget -Explain } })

# The hotkey needs the window's handle, which exists before the window is ever shown.
# If the helper cannot be built or registered, the widget still runs (tray icon only) and says why.
$hwnd = [Windows.Interop.WindowInteropHelper]::new($script:Win).EnsureHandle()
$script:HotKeyHelper = $null
try {
    if (-not ('SagamoreHotKey' -as [type])) { throw "the hotkey helper did not compile: $($script:HotKeyBuildError)" }
    $script:HotKeyHelper = [SagamoreHotKey]::new($hwnd, [uint32]$hk.Modifiers, [uint32]$hk.Key)
}
catch { Set-Status "The hotkey could not be set up ($($_.Exception.Message)). Use the tray icon." 'warn' }
if (-not $script:HotKeyHelper) {
    # already reported above
} elseif ($script:HotKeyHelper.Registered) {
    $script:HotKeyHelper.add_Pressed({ Show-Widget })
} else {
    $why = if ($script:HotKeyHelper.Error -eq 1409) { 'another program already uses it' } else { "Windows error $($script:HotKeyHelper.Error)" }
    Set-Status "The hotkey $($hk.Text) could not be set up ($why). Use the tray icon, or start with -HotKey, e.g. Ctrl+Shift+F9." 'warn'
    $trayIcon.ShowBalloonTip(6000, 'Sagamore Save', "Hotkey $($hk.Text) is not available ($why). Use the tray icon instead.", 'Warning')
}

# A second start of the widget sets this signal: show ourselves.
$poll = [Windows.Threading.DispatcherTimer]::new()
$poll.Interval = [TimeSpan]::FromMilliseconds(500)
$poll.Add_Tick({ if ($showSignal.WaitOne(0)) { Show-Widget } })
$poll.Start()

if ($Tray) {
    $trayIcon.ShowBalloonTip(3000, 'Sagamore Save', "Ready. Press $($hk.Text) to save to a client.", 'Info')
} else {
    Show-Widget
}
# Runs until Exit-Widget. (Not ShowDialog: that would end as soon as the window is hidden to the tray.)
[Windows.Threading.Dispatcher]::Run()
