# Offline tests for src/Sagamore.Setup.psm1 (the owner's "set up from my folders" stage). Any OS.
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    foreach ($m in 'Common', 'Desktop', 'Setup') { Import-Module (Join-Path $Root 'src' "Sagamore.$m.psm1") -Force }
    $script:ExamplePath = Join-Path $Root 'config' 'sagamore.config.example.json'
    function script:New-Cfg { Read-SagamoreConfig -Path $ExamplePath }
    # A small "D:\Joe\Clients" with the kinds of things real folders have.
    function script:New-Source {
        $r = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-setup-' + [guid]::NewGuid().ToString('n'))
        foreach ($d in 'Meridian Group/Project X/Drafts', 'Meridian Group/2023/Invoices', 'Hartwell old/Admin', 'Brand New Co') {
            New-Item -ItemType Directory ([IO.Path]::Combine($r, $d)) -Force | Out-Null
        }
        ('a' * 100) | Set-Content ([IO.Path]::Combine($r, 'Meridian Group', 'Project X', 'Drafts', 'a b.docx'))
        'inv' | Set-Content ([IO.Path]::Combine($r, 'Meridian Group', '2023', 'Invoices', 'inv.pdf'))
        'lock' | Set-Content ([IO.Path]::Combine($r, 'Meridian Group', '~$lock.docx'))
        'n' | Set-Content ([IO.Path]::Combine($r, 'Hartwell old', 'Admin', 'notes.txt'))
        'loose' | Set-Content (Join-Path $r 'loose.txt')
        $r
    }
}

Describe 'Setup scan' {
    BeforeAll { $script:Src = New-Source; $script:Scan = Get-SagamoreSetupScan -Path $Src -LockedNames @('Invoices') }
    AfterAll { Remove-Item $Src -Recurse -Force -ErrorAction SilentlyContinue }

    It 'lists folders with totals that include everything below them' {
        $m = $Scan.Folders | Where-Object Rel -eq 'Meridian Group'
        $m.Files | Should -Be 2           # the Office lock file is not counted
        $m.Depth | Should -Be 1
        ($Scan.Folders | Where-Object Rel -eq 'Brand New Co').Files | Should -Be 0
    }

    It 'finds owner-only folder names at any depth, as SharePoint-safe paths' {
        $Scan.Locked['Meridian Group'] | Should -Be @('2023/Invoices')
        $Scan.Locked.ContainsKey('Hartwell old') | Should -BeFalse
    }

    It 'never lists its own archive folder' {
        New-Item -ItemType Directory (Join-Path $Src '_Sagamore archive 2026-12-30 1200' 'Meridian Group') -Force | Out-Null
        @((Get-SagamoreSetupScan -Path $Src).Folders | Where-Object { $_.Rel -like '_Sagamore archive*' }).Count | Should -Be 0
    }

    It 'stops listing folders at the limit but says so' {
        (Get-SagamoreSetupScan -Path $Src -MaxFolders 2).Truncated | Should -BeTrue
    }
}

Describe 'Setup suggestions' {
    It 'matches an existing client regardless of spaces, dashes and case' {
        $s = Get-SagamoreSetupSuggestion -Config (New-Cfg) -FolderName 'meridian group'
        $s.Client | Should -Be 'Meridian-Group'; $s.IsNew | Should -BeFalse
    }

    It 'proposes a new, SharePoint-safe client, and names close existing ones to consider merging' {
        $s = Get-SagamoreSetupSuggestion -Config (New-Cfg) -FolderName 'Hartwell old'
        $s.IsNew | Should -BeTrue
        $s.Client | Should -Be 'Hartwell-old'
        $s.Close | Should -Be @('Hartwell-Inc')
        (Get-SagamoreSetupSuggestion -Config (New-Cfg) -FolderName 'Brand New Co').Close | Should -BeNullOrEmpty
    }
}

Describe 'Setup plan' {
    BeforeAll { $script:Src = New-Source }
    AfterAll { Remove-Item $Src -Recurse -Force -ErrorAction SilentlyContinue }

    It 'accepts a plan whose clients are in the saved config' {
        $p = @{ source = $Src; items = @(@{ folder = 'Meridian Group'; client = 'Meridian-Group'; exclude = @('2023') }) }
        Test-SagamoreSetupPlan -Config (New-Cfg) -Plan $p | Should -BeNullOrEmpty
    }

    It 'refuses unknown clients, paths instead of names, duplicates, and exclusions outside the folder' {
        $p = @{ source = $Src; items = @(
            @{ folder = 'Brand New Co'; client = 'Brand-New-Co' }
            @{ folder = '..\Windows'; client = 'Meridian-Group' }
            @{ folder = 'Meridian Group'; client = 'Meridian-Group'; exclude = @('..\..\secret', 'C:\x') }
            @{ folder = 'meridian group'; client = 'Meridian-Group' }
        ) }
        $e = (Test-SagamoreSetupPlan -Config (New-Cfg) -Plan $p) -join "`n"
        $e | Should -Match "Brand-New-Co', which is not in the saved config"
        $e | Should -Match "'\.\.\\Windows' is not a folder name"
        $e | Should -Match 'is not a path inside the folder'
        $e | Should -Match 'included twice'
    }

    It 'refuses a source folder that is gone' {
        Test-SagamoreSetupPlan -Config (New-Cfg) -Plan @{ source = (Join-Path $Src 'nope'); items = @() } | Should -Match 'does not exist'
    }
}

Describe 'Setup copy list' {
    BeforeAll { $script:Src = New-Source }
    AfterAll { Remove-Item $Src -Recurse -Force -ErrorAction SilentlyContinue }

    It 'lists files with SharePoint-safe folder names, leaving out exclusions and litter' {
        $p = @{ source = $Src; items = @(@{ folder = 'Meridian Group'; client = 'Meridian-Group'; exclude = @('2023') }) }
        $l = Get-SagamoreSetupCopyList -Plan $p -Item $p.items[0]
        @($l.Files | ForEach-Object DestRel) | Should -Be @('Project-X/Drafts/a b.docx')
        $l.Excluded | Should -Be 1
        $l.Skipped | Should -Be 1
    }

    It 'treats an excluded folder as excluding everything below it, in any case and separator' {
        Test-SagamoreSetupExcluded -Rel 'Project X\Drafts\a.docx' -Exclude @('project x/') | Should -BeTrue
        Test-SagamoreSetupExcluded -Rel 'Project XY\a.docx' -Exclude @('Project X') | Should -BeFalse
    }

    It 'archives originals under a dated folder that mirrors the source' {
        Get-SagamoreSetupArchivePath -Source 'D:\J' -Folder 'Meridian Group' -Rel 'Project X/a.docx' -When ([datetime]'2026-12-30 13:05') |
            Should -Be ([IO.Path]::Combine('D:\J', '_Sagamore archive 2026-12-30 1305', 'Meridian Group', 'Project X', 'a.docx'))
    }
}
