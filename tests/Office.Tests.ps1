# Offline tests for src/Sagamore.Office.psm1 and scripts/Start-SagamoreWidget.ps1.
# The pure helpers run on any OS. On Windows (CI) the widget builds its real window without showing it
# (-SelfTest), and talking to a not-running Excel must fail politely. Saving a real workbook needs Excel
# and a person, so that part is checked by hand (README "Sagamore Save widget").
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $Root 'src' 'Sagamore.Office.psm1') -Force
    $script:Example = Join-Path $Root 'config' 'sagamore.config.example.json'
}

Describe 'Office helpers' {
    It 'maps Excel file formats to extensions, defaulting new workbooks to .xlsx' {
        Get-SagamoreExcelExtension -FileFormat 51 | Should -Be '.xlsx'
        Get-SagamoreExcelExtension -FileFormat 52 | Should -Be '.xlsm'
        Get-SagamoreExcelExtension -FileFormat 999 -CurrentName 'Odd.XLT' | Should -Be '.xlt'
        Get-SagamoreExcelExtension -FileFormat 999 | Should -Be '.xlsx'
    }

    It 'makes file names that SharePoint and Windows accept' {
        ConvertTo-SagamoreSafeFileName 'Q3: budget / "final"?' | Should -Be 'Q3 budget final'
        ConvertTo-SagamoreSafeFileName '  Report...  ' | Should -Be 'Report'
        ConvertTo-SagamoreSafeFileName 'CON' | Should -Be ''
        ConvertTo-SagamoreSafeFileName '???' | Should -Be ''
    }

    It 'explains Excel''s "busy" errors in plain English' {
        Get-SagamoreComErrorMessage -HResult -2147418111 | Should -Match 'typing in a cell'
        Get-SagamoreComErrorMessage -HResult 0 | Should -Be ''
    }
}

Describe 'Running Office apps' {
    It 'finds no Excel off Windows, or when Excel is not running, and says so' -Skip:($IsWindows -and (Get-Process EXCEL -ErrorAction SilentlyContinue)) {
        Get-SagamoreRunningExcel | Should -BeNullOrEmpty
        $w = Get-SagamoreExcelWorkbook
        $w.Workbook | Should -BeNullOrEmpty
        $w.Error | Should -Match 'Excel is not open'
    }
}

Describe 'Sagamore Save widget' {
    It 'builds its window with every control (without showing it)' -Skip:(-not $IsWindows) {
        $out = & (Get-Process -Id $PID).Path -NoProfile -STA -File (Join-Path $Root 'scripts' 'Start-SagamoreWidget.ps1') -ConfigPath $Example -SelfTest 2>&1 | Out-String
        $LASTEXITCODE | Should -Be 0 -Because $out
        $out | Should -Match 'SELFTEST OK: 12 controls, 3 destinations'
    }

    It 'refuses to run off Windows' -Skip:$IsWindows {
        $out = & (Get-Process -Id $PID).Path -NoProfile -File (Join-Path $Root 'scripts' 'Start-SagamoreWidget.ps1') -ConfigPath $Example -SelfTest 2>&1 | Out-String
        $out | Should -Match 'Windows program'
    }
}
