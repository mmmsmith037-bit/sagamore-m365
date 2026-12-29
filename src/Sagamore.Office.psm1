#Requires -Version 7.4
<#
    Sagamore.Office -- talks to the Office apps the user already has open, for the Sagamore Save widget
    (scripts/Start-SagamoreWidget.ps1). Excel only for now; Word and PowerPoint follow the same pattern.

    How: Office registers each running app with Windows ("running object table"). PowerShell 7 runs on .NET,
    which no longer offers Marshal.GetActiveObject, so a three-line C# helper calls the same Windows functions
    (CLSIDFromProgID + GetActiveObject) directly. The returned object is Excel's own automation interface:
    the same one VBA uses, e.g. $excel.ActiveWorkbook.SaveAs(...).

    Nothing here starts Office, closes a workbook or discards changes. It only reads what is open and saves
    where the user confirmed.

    Pure helpers (file formats, file names, error messages) are tested on any OS; the COM parts need Windows
    with Office and are exercised by hand (see README "Sagamore Save widget").
#>

Set-StrictMode -Version Latest

# ------------------------------------------------------------------
# Pure helpers
# ------------------------------------------------------------------

# Excel's XlFileFormat numbers -> the extension Excel uses for them. Anything else keeps its current extension.
$script:ExcelExt = @{ 51 = '.xlsx'; 52 = '.xlsm'; 50 = '.xlsb'; 56 = '.xls'; 6 = '.csv'; 62 = '.csv'; 23 = '.csv'; 60 = '.ods' }

function Get-SagamoreExcelExtension {
    <# PURE. Extension for an Excel file format number; a brand-new workbook (no format yet) gets .xlsx. #>
    param([int]$FileFormat, [string]$CurrentName = '')
    if ($script:ExcelExt.ContainsKey($FileFormat)) { return $script:ExcelExt[$FileFormat] }
    $e = [IO.Path]::GetExtension($CurrentName)
    if ($e) { return $e.ToLower() }
    return '.xlsx'
}

function ConvertTo-SagamoreSafeFileName {
    <#
        PURE. Makes a name SharePoint and Windows both accept: removes  " * : < > ? / \ |  and control characters,
        trims spaces and trailing dots (SharePoint rejects those), and refuses names that end up empty or are
        reserved by Windows (CON, PRN, NUL, COM1...). Returns '' when nothing usable is left.
    #>
    param([AllowEmptyString()][string]$Name)
    $n = ($Name -replace '[\x00-\x1f"*:<>?/\\|]', ' ' -replace '\s{2,}', ' ').Trim().TrimEnd('.').Trim()
    if ($n -match '^(con|prn|aux|nul|com\d|lpt\d)(\..*)?$') { return '' }
    return $n
}

function Get-SagamoreComErrorMessage {
    <#
        PURE. Plain-English reason for the COM errors Excel gives when it cannot take a command right now.
        $HResult is the exception's HResult. Returns '' for errors that are not one of these.
    #>
    param([int]$HResult)
    switch ($HResult) {
        -2147418111 { return 'Excel is busy: you are probably typing in a cell or a dialog is open. Press Enter or Esc in Excel, then try again.' }  # RPC_E_CALL_REJECTED
        -2147417846 { return 'Excel is busy: you are probably typing in a cell or a dialog is open. Press Enter or Esc in Excel, then try again.' }  # RPC_E_SERVERCALL_RETRYLATER
        -2147417848 { return 'Excel was closed while saving. Open the workbook again and retry.' }                                               # RPC_E_DISCONNECTED
        -2146827284 { return 'Excel refused the save (the file may be open elsewhere or read-only).' }                                           # generic Excel 1004
    }
    return ''
}

# ------------------------------------------------------------------
# Running Office apps (Windows)
# ------------------------------------------------------------------

function Initialize-SagamoreComHelper {
    if ('SagamoreRunningObjects' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class SagamoreRunningObjects {
    [DllImport("ole32.dll")]    static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);
    [DllImport("oleaut32.dll")] static extern int GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)] out object obj);
    // The running app registered under progId (e.g. "Excel.Application"), or null if it is not installed or not running.
    public static object Get(string progId) {
        Guid g;
        if (CLSIDFromProgID(progId, out g) != 0) return null;
        object o;
        return GetActiveObject(ref g, IntPtr.Zero, out o) == 0 ? o : null;
    }
}
'@
}

function Get-SagamoreRunningExcel {
    <# The running Excel, or $null (not installed, not running, or not Windows). Never starts Excel. #>
    if (-not $IsWindows) { return $null }
    Initialize-SagamoreComHelper
    return [SagamoreRunningObjects]::Get('Excel.Application')
}

function Get-SagamoreExcelWorkbook {
    <#
        The workbook the user is looking at in Excel, plus what the widget needs to know about it:
          @{ Workbook; Name; BaseName; FullName; IsNew; IsCloud; FileFormat; Extension; Error }
        Error is a plain sentence when there is nothing usable (Excel closed, no workbook, Protected View, busy);
        then Workbook is $null.
    #>
    $none = { param($msg) @{ Workbook = $null; Error = $msg } }
    $xl = Get-SagamoreRunningExcel
    if (-not $xl) { return & $none 'Excel is not open. Open the workbook in Excel first.' }
    try {
        $wb = $xl.ActiveWorkbook
        if (-not $wb) {
            # Downloaded/e-mailed files open in Protected View, where they are not a workbook yet.
            $pv = $null; try { $pv = $xl.ActiveProtectedViewWindow } catch { $pv = $null }
            if ($pv) { return & $none 'The workbook is in Protected View. Click "Enable Editing" in Excel first.' }
            return & $none 'No workbook is open in Excel.'
        }
        $full = [string]$wb.FullName
        $isNew = -not [string]$wb.Path               # never saved: Path is empty, FullName is just "Book1"
        $fmt = if ($isNew) { 51 } else { [int]$wb.FileFormat }
        $name = [string]$wb.Name
        return @{
            Workbook = $wb; Name = $name; BaseName = [IO.Path]::GetFileNameWithoutExtension($name); FullName = $full
            IsNew = $isNew; IsCloud = $full -match '^https?://'; FileFormat = $fmt
            Extension = Get-SagamoreExcelExtension -FileFormat $fmt -CurrentName $name; Error = $null
        }
    } catch {
        $m = Get-SagamoreComErrorMessage -HResult $_.Exception.HResult
        return & $none $(if ($m) { $m } else { "Could not read the workbook from Excel: $($_.Exception.Message)" })
    }
}

function Export-SagamoreWorkbookSnapshot {
    <#
        Saves a COPY of the workbook to a temp file (Excel's SaveCopyAs), so its contents can be checked before
        the real save. The open workbook, its name and its unsaved state are unchanged. Returns the temp path;
        the caller deletes it.
    #>
    param([Parameter(Mandatory)]$Info)
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-check-' + [guid]::NewGuid().ToString('n') + $Info.Extension)
    $Info.Workbook.SaveCopyAs($tmp)
    return $tmp
}

function Save-SagamoreWorkbookAs {
    <#
        Excel "Save As" to <Path>, keeping the workbook's file format. After this the open workbook IS the file at
        <Path>: inside the synced library, so OneDrive uploads it and AutoSave carries on there.
        The caller has already made sure nothing is overwritten. Returns '' or a plain error sentence.
    #>
    param([Parameter(Mandatory)]$Info, [Parameter(Mandatory)][string]$Path)
    try {
        $Info.Workbook.SaveAs($Path, $Info.FileFormat)
        return ''
    } catch {
        $m = Get-SagamoreComErrorMessage -HResult $_.Exception.HResult
        return $(if ($m) { $m } else { "Excel could not save it: $($_.Exception.Message)" })
    }
}

Export-ModuleMember -Function *-Sagamore*
