# Offline tests for src/Sagamore.Desktop.psm1 (OneDrive evaluation, drop folder) and the drop destinations
# in src/Sagamore.Common.psm1. OneDrive is tested through its pure evaluator with hand-made "facts", so these
# run on any OS. Send-SagamoreDrop.ps1 is exercised in -PlanOnly mode (no sign-in).
BeforeAll {
    $script:Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
    Import-Module (Join-Path $Root 'src' 'Sagamore.Common.psm1') -Force
    Import-Module (Join-Path $Root 'src' 'Sagamore.Desktop.psm1') -Force
    $script:ExamplePath = Join-Path $Root 'config' 'sagamore.config.example.json'
    function script:New-Cfg { Read-SagamoreConfig -Path $ExamplePath }

    # A healthy Windows machine; each test breaks one thing.
    function script:New-Facts {
        @{
            IsWindows = $true
            ExePath   = 'C:\Users\joe\AppData\Local\Microsoft\OneDrive\OneDrive.exe'
            Running   = $true
            Accounts  = @(@{ Email = 'joe@sagamorealliance.com'; SpoResourceId = 'https://sagamorealliance-my.sharepoint.com/'; UserFolder = 'C:\Users\joe\OneDrive - Sagamore' })
            Libraries = @(@{ Url = 'https://sagamorealliance.sharepoint.com/sites/SagamoreAlliance/Shared%20Documents'; MountPoint = 'C:\Users\joe\Sagamore Alliance' })
        }
    }
    function script:Status($State, $Id) { ($State.Checks | Where-Object { $_.Id -eq $Id }).Status }

    function script:New-Drop {
        $d = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-drop-' + [guid]::NewGuid().ToString('n'))
        Initialize-SagamoreDropFolder -Path $d
    }
}

Describe 'OneDrive evaluation' {
    It 'is ok when installed, running, signed in to the tenant and syncing the library' {
        $s = Test-SagamoreOneDriveState -Facts (New-Facts) -Config (New-Cfg)
        $s.Overall | Should -Be 'ok'
        $s.SyncedPath | Should -Be 'C:\Users\joe\Sagamore Alliance'
    }

    It 'fails when OneDrive is not installed, and does not suggest starting it' {
        $f = New-Facts; $f.ExePath = $null; $f.Running = $false
        $s = Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)
        $s.Overall | Should -Be 'fail'
        Status $s 'installed' | Should -Be 'fail'
        ($s.Checks | Where-Object Id -eq 'running').Fix | Should -BeNullOrEmpty
    }

    It 'fails when installed but not running' {
        $f = New-Facts; $f.Running = $false
        $s = Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)
        Status $s 'running' | Should -Be 'fail'
        ($s.Checks | Where-Object Id -eq 'running').Fix | Should -Match 'Start OneDrive'
    }

    It 'fails when signed in only to another company''s tenant' {
        $f = New-Facts
        $f.Accounts = @(@{ Email = 'joe@othercorp.com'; SpoResourceId = 'https://othercorp-my.sharepoint.com/'; UserFolder = '' })
        $s = Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)
        Status $s 'signedIn' | Should -Be 'fail'
        ($s.Checks | Where-Object Id -eq 'signedIn').Detail | Should -Match 'othercorp'
    }

    It 'fails when no work account is signed in' {
        $f = New-Facts; $f.Accounts = @()
        Status (Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)) 'signedIn' | Should -Be 'fail'
    }

    It 'warns (not fails) for a Sagamore e-mail on a different SharePoint host, and names both values' {
        # Real case 2026-12-28: joe.evans@sagamorealliance.com was reported as "not a Sagamore account".
        $f = New-Facts
        $f.Accounts = @(@{ Email = 'joe.evans@sagamorealliance.com'; SpoResourceId = 'https://sagamoreallianceinc-my.sharepoint.com/'; UserFolder = '' })
        $s = Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)
        $c = $s.Checks | Where-Object Id -eq 'signedIn'
        $c.Status | Should -Be 'warn'
        $c.Detail | Should -Match 'joe\.evans@sagamorealliance\.com'
        $c.Detail | Should -Match 'sagamoreallianceinc-my\.sharepoint\.com'
        $c.Detail | Should -Match "tenant\.name is 'sagamorealliance'"
        $c.Detail | Should -Not -Match 'not a'
        $c.Fix | Should -Match "set tenant\.name to 'sagamoreallianceinc'"
        $s.Overall | Should -Be 'warn'
    }

    It 'accepts the tenant on any SharePoint cloud (e.g. GCC High .sharepoint.us)' {
        $f = New-Facts
        $f.Accounts = @(@{ Email = 'joe@sagamorealliance.com'; SpoResourceId = 'https://sagamorealliance-my.sharepoint.us/'; UserFolder = '' })
        Status (Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)) 'signedIn' | Should -Be 'ok'
    }

    It 'still fails for another company''s e-mail even if it looks similar' {
        $f = New-Facts
        $f.Accounts = @(@{ Email = 'joe@sagamore-alliance.net'; SpoResourceId = 'https://sagamorealliancenet-my.sharepoint.com/'; UserFolder = '' })
        Status (Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)) 'signedIn' | Should -Be 'fail'
    }

    It 'accepts an account by e-mail domain when OneDrive did not record the SharePoint host' {
        $f = New-Facts; $f.Accounts = @(@{ Email = 'laci@sagamorealliance.com'; SpoResourceId = ''; UserFolder = '' })
        Status (Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)) 'signedIn' | Should -Be 'ok'
    }

    It 'only warns when the Sagamore library is not synced (uploads still work)' {
        $f = New-Facts
        $f.Libraries = @(@{ Url = 'https://sagamorealliance.sharepoint.com/sites/SomethingElse/Shared%20Documents'; MountPoint = 'C:\x' })
        $s = Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)
        $s.Overall | Should -Be 'warn'
        Status $s 'library' | Should -Be 'warn'
        $s.SyncedPath | Should -BeNullOrEmpty
    }

    It 'counts a synced subfolder or shortcut of the Sagamore site as synced' {
        $f = New-Facts
        $f.Libraries = @(@{ Url = 'https://sagamorealliance.sharepoint.com/sites/SagamoreAlliance/Shared Documents/Clients/Meridian-Group'; MountPoint = 'C:\m' })
        Status (Test-SagamoreOneDriveState -Facts $f -Config (New-Cfg)) 'library' | Should -Be 'ok'
    }

    It 'reports unsupported (not a failure) off Windows' {
        (Test-SagamoreOneDriveState -Facts @{ IsWindows = $false } -Config (New-Cfg)).Overall | Should -Be 'unsupported'
    }

    It 'never starts OneDrive when it is already running, missing, or off Windows' {
        $f = New-Facts
        Start-SagamoreOneDrive -Facts $f | Should -BeFalse
        $f.Running = $false; $f.ExePath = $null
        Start-SagamoreOneDrive -Facts $f | Should -BeFalse
        Start-SagamoreOneDrive -Facts @{ IsWindows = $false; ExePath = 'x'; Running = $false } | Should -BeFalse
    }
}

Describe 'Drop destinations' {
    It 'offers one entry per Teams channel, private client channels rooted at Clients/<client>' {
        $d = @(Get-SagamoreDropDestinations -Config (New-Cfg))
        @($d | ForEach-Object Channel) | Should -Be @('Internal', 'Meridian-Group', 'Hartwell-Inc')
        ($d | Where-Object Channel -eq 'Meridian-Group').Root | Should -Be 'Clients/Meridian-Group'
        ($d | Where-Object Channel -eq 'Meridian-Group').Type | Should -Be 'Private'
        ($d | Where-Object Channel -eq 'Internal').Root | Should -Be 'Internal'
    }

    It 'lists the root first and only folders managed by the plan under it' {
        $m = Get-SagamoreDropDestinations -Config (New-Cfg) | Where-Object Channel -eq 'Meridian-Group'
        $m.Folders[0] | Should -Be 'Clients/Meridian-Group'
        $m.Folders | Should -Contain 'Clients/Meridian-Group/Invoices'
        $m.Folders | Should -Contain 'Clients/Meridian-Group/Project-BrandRefresh/Deliverables'
        @($m.Folders | Where-Object { $_ -like 'Clients/Hartwell-Inc*' }).Count | Should -Be 0
    }

    It 'offers nothing when Teams is disabled' {
        $c = New-Cfg; $c.teams.enabled = $false
        @(Get-SagamoreDropDestinations -Config $c).Count | Should -Be 0
    }

    It 'offers a standard channel even when its folder is not in the plan' {
        $c = New-Cfg; $c.teams.extraChannels = @('Announcements')
        (Get-SagamoreDropDestinations -Config $c | Where-Object Channel -eq 'Announcements').Folders | Should -Be @('Announcements')
    }
}

Describe 'Drop folder' {
    BeforeEach { $script:D = New-Drop }
    AfterEach { Remove-Item $D -Recurse -Force -ErrorAction SilentlyContinue }

    It 'creates _Sent with a README, and never offers it' {
        Join-Path $D '_Sent' 'README.txt' | Should -Exist
        @(Get-SagamoreDropItems -Path $D).Count | Should -Be 0
    }

    It 'ignores Office lock files, temp files and unfinished downloads' {
        foreach ($n in '~$Report.docx', 'x.tmp', 'big.zip.crdownload', 'desktop.ini', '.hidden') { 'x' | Set-Content (Join-Path $D $n) }
        'x' | Set-Content (Join-Path $D 'Report.docx')
        @(Get-SagamoreDropItems -Path $D | ForEach-Object Name) | Should -Be @('Report.docx')
    }

    It 'lists folders but never makes them sendable' {
        New-Item -ItemType Directory (Join-Path $D 'Invoices') | Out-Null
        $i = Get-SagamoreDropItems -Path $D
        $i.Kind | Should -Be 'folder'
        $i.Sendable | Should -BeFalse
        $i.Reason | Should -Match 'zip'
    }

    It 'marks a file that another program is still writing as busy' -Skip:(-not $IsWindows) {
        # Exclusive locks are only enforced like this on Windows.
        $p = Join-Path $D 'open.xlsx'; 'x' | Set-Content $p
        $fs = [IO.File]::Open($p, 'Open', 'ReadWrite', 'None')
        try { (Get-SagamoreDropItems -Path $D).Kind | Should -Be 'busy' } finally { $fs.Dispose() }
    }

    It 'moves a sent file into _Sent/<date> without overwriting an earlier one' {
        'a' | Set-Content (Join-Path $D 'a.pdf')
        $first = Move-SagamoreDropItemToSent -DropFolder $D -Name 'a.pdf' -When ([datetime]'2026-11-16')
        'b' | Set-Content (Join-Path $D 'a.pdf')
        $second = Move-SagamoreDropItemToSent -DropFolder $D -Name 'a.pdf' -When ([datetime]'2026-11-16')
        $first | Should -Be (Join-Path $D '_Sent' '2026-11-16' 'a.pdf')
        $second | Should -Be (Join-Path $D '_Sent' '2026-11-16' 'a (2).pdf')
        Join-Path $D 'a.pdf' | Should -Not -Exist
        Get-Content $first | Should -Be 'a'
    }
}

Describe 'Drop request validation' {
    BeforeAll {
        $script:Items = @(
            @{ Name = 'a.pdf'; Kind = 'file'; Sendable = $true; Reason = '' }
            @{ Name = 'Invoices'; Kind = 'folder'; Sendable = $false; Reason = 'Folders are not uploaded.' }
        )
    }

    It 'accepts a channel subfolder regardless of case, and returns the channel' {
        $r = Test-SagamoreDropRequest -Config (New-Cfg) -Items $Items -Request @{ destination = 'clients/MERIDIAN-group/invoices'; files = @('a.pdf'); acknowledged = $true }
        $r.Errors | Should -BeNullOrEmpty
        $r.Destination.Channel | Should -Be 'Meridian-Group'
    }

    It 'requires the permission acknowledgement to be exactly true' {
        foreach ($ack in $false, 'true', 1, $null) {
            $r = Test-SagamoreDropRequest -Config (New-Cfg) -Items $Items -Request @{ destination = 'Internal'; files = @('a.pdf'); acknowledged = $ack }
            ($r.Errors -join ' ') | Should -Match 'permissions'
        }
    }

    It 'refuses folders the channels do not own, including Owner-only areas' {
        foreach ($d in '_Admin', 'Clients', '_Templates/SOW', 'Clients/Unknown-Client', '') {
            $r = Test-SagamoreDropRequest -Config (New-Cfg) -Items $Items -Request @{ destination = $d; files = @('a.pdf'); acknowledged = $true }
            $r.Errors.Count | Should -BeGreaterThan 0 -Because "'$d' must be refused"
        }
    }

    It 'refuses paths, folders, missing files and empty selections' {
        $r = Test-SagamoreDropRequest -Config (New-Cfg) -Items $Items -Request @{ destination = 'Internal'; files = @('..\x', 'sub/a.pdf', 'Invoices', 'gone.pdf'); acknowledged = $true }
        $e = $r.Errors -join "`n"
        $e | Should -Match "'\.\.\\x' is not a file name"
        $e | Should -Match "'sub/a.pdf' is not a file name"
        $e | Should -Match 'Folders are not uploaded'
        $e | Should -Match 'gone.pdf.*not in the drop folder'
        (Test-SagamoreDropRequest -Config (New-Cfg) -Items $Items -Request @{ destination = 'Internal'; files = @(); acknowledged = $true }).Errors | Should -Contain 'Pick at least one file.'
    }
}

Describe 'Send-SagamoreDrop.ps1 -PlanOnly' {
    BeforeAll {
        $script:D = New-Drop
        'x' | Set-Content (Join-Path $D 'Invoice 104.pdf')
        $script:Logs = Join-Path $D '_Sent' 'logs'   # inside _Sent so it is never listed as a drop item
        $script:Send = Join-Path $Root 'scripts' 'Send-SagamoreDrop.ps1'
        function script:Invoke-Send($Request) {
            $req = Join-Path $Logs ('req-' + [guid]::NewGuid().ToString('n') + '.json')
            New-Item -ItemType Directory $Logs -Force | Out-Null
            $Request | ConvertTo-Json | Set-Content $req
            $out = & pwsh -NoProfile -File $Send -RequestPath $req -ConfigPath $ExamplePath -DropFolder $D -LogDirectory $Logs -PlanOnly 2>&1 | Out-String
            [pscustomobject]@{ Exit = $LASTEXITCODE; Out = $out }
        }
    }
    AfterAll { Remove-Item $D -Recurse -Force -ErrorAction SilentlyContinue }

    It 'plans an upload and names the folder the permissions come from' {
        $r = Invoke-Send @{ destination = 'Clients/Meridian-Group/Project-BrandRefresh'; files = @('Invoice 104.pdf'); acknowledged = $true }
        $r.Exit | Should -Be 0
        $r.Out | Should -Match 'Channel:\s+Meridian-Group \(private\)'
        # Project-BrandRefresh has no custom access, so it inherits from the client folder
        $r.Out | Should -Match 'inherited from Clients/Meridian-Group ->.*jacquelin@sagamorealliance.com \(Edit\)'
        $r.Out | Should -Match 'nothing was uploaded or moved'
        Join-Path $D 'Invoice 104.pdf' | Should -Exist
    }

    It 'shows that a locked Invoices folder stays Owner-only' {
        $r = Invoke-Send @{ destination = 'Clients/Meridian-Group/Invoices'; files = @('Invoice 104.pdf'); acknowledged = $true }
        $r.Out | Should -Match 'inherited from Clients/Meridian-Group/Invoices -> Owner \(Full Control\)$|inherited from Clients/Meridian-Group/Invoices -> Owner \(Full Control\)\s'
    }

    It 'exits 2 without doing anything for an unacknowledged or out-of-channel request' {
        (Invoke-Send @{ destination = 'Internal'; files = @('Invoice 104.pdf'); acknowledged = $false }).Exit | Should -Be 2
        (Invoke-Send @{ destination = '_Admin'; files = @('Invoice 104.pdf'); acknowledged = $true }).Exit | Should -Be 2
        Join-Path $D 'Invoice 104.pdf' | Should -Exist
    }
}

Describe 'Filing into the synced library' {
    BeforeAll {
        $script:Lib = 'https://sagamorealliance.sharepoint.com/sites/SagamoreAlliance/Shared%20Documents'
        # Builds a minimal Office file (a zip with one XML part) so the text reader is tested on real archives.
        function script:New-OfficeFile([string]$Path, [string]$Part, [string]$Xml) {
            Add-Type -AssemblyName System.IO.Compression.FileSystem
            $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
            try {
                $w = [IO.StreamWriter]::new($zip.CreateEntry($Part).Open())
                try { $w.Write($Xml) } finally { $w.Dispose() }
            } finally { $zip.Dispose() }
        }
    }

    Context 'Resolve-SagamoreLocalFolder' {
        It 'maps a folder under a whole-library sync' {
            $l = @(@{ Url = $Lib; MountPoint = 'C:\Sag' })
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries $l -Path 'Clients/Meridian-Group/Invoices' |
                Should -Be ([IO.Path]::Combine('C:\Sag', 'Clients', 'Meridian-Group', 'Invoices'))
        }

        It 'prefers the most specific sync (a shortcut to one client folder)' {
            $l = @(@{ Url = $Lib; MountPoint = 'C:\Sag' }, @{ Url = "$Lib/Clients/Meridian-Group"; MountPoint = 'C:\Mer' })
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries $l -Path 'Clients/Meridian-Group/Invoices' | Should -Be ([IO.Path]::Combine('C:\Mer', 'Invoices'))
        }

        It 'matches regardless of case and URL encoding' {
            $l = @(@{ Url = 'https://SAGAMOREALLIANCE.sharepoint.com/sites/sagamorealliance/shared documents/clients/'; MountPoint = 'C:\C' })
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries $l -Path 'Clients/Hartwell-Inc' | Should -Be ([IO.Path]::Combine('C:\C', 'Hartwell-Inc'))
        }

        It 'returns nothing when the folder is not synced on this PC' {
            $l = @(@{ Url = "$Lib/Clients/Meridian-Group"; MountPoint = 'C:\Mer' })
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries $l -Path 'Clients/Hartwell-Inc' | Should -BeNullOrEmpty
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries @() -Path 'Clients/Hartwell-Inc' | Should -BeNullOrEmpty
        }

        It 'ignores syncs of other sites, even ones whose URL starts the same' {
            $l = @(@{ Url = 'https://sagamorealliance.sharepoint.com/sites/SagamoreAlliance-Old/Shared Documents'; MountPoint = 'C:\Old' })
            Resolve-SagamoreLocalFolder -Config (New-Cfg) -Libraries $l -Path 'Clients/Hartwell-Inc' | Should -BeNullOrEmpty
        }
    }

    Context 'Get-SagamoreFolderAudience' {
        It 'uses the client folder''s own access for an inheriting subfolder, expanding roles to people' {
            $a = Get-SagamoreFolderAudience -Config (New-Cfg) -Path 'Clients/Meridian-Group/Project-BrandRefresh'
            $a.From | Should -Be 'Clients/Meridian-Group'
            $upns = @($a.Entries | ForEach-Object Upn)
            $upns | Should -Contain 'jacquelin@sagamorealliance.com'
            $upns | Should -Not -Contain 'laci@sagamorealliance.com'          # Hartwell only
            ($a.Entries | Where-Object Upn -eq 'jacquelin@sagamorealliance.com').Level | Should -Be 'Edit'
            $a.Entries[0].Level | Should -Be 'Full Control'                      # strongest first
        }

        It 'keeps a locked Invoices folder to Owners and installer admins' {
            $a = Get-SagamoreFolderAudience -Config (New-Cfg) -Path 'Clients/Meridian-Group/Invoices'
            $a.From | Should -Be 'Clients/Meridian-Group/Invoices'
            @($a.Entries | Where-Object Level -ne 'Full Control').Count | Should -Be 0
        }

        It 'does not add the parent''s people to a folder with its own access' {
            # Deliverables adds laci (Add Only) but is a fresh map, not parent + extra
            $a = Get-SagamoreFolderAudience -Config (New-Cfg) -Path 'Clients/Meridian-Group/Project-BrandRefresh/Deliverables'
            ($a.Entries | Where-Object Upn -eq 'laci@sagamorealliance.com').Level | Should -Be 'Add Only'
        }
    }

    Context 'Client mentions and the filing check' {
        It 'builds name variants, and uses a first word alone only when it is distinctive' {
            $t = Get-SagamoreClientTerms -Config (New-Cfg)
            $t['Meridian-Group'] | Should -Contain 'Meridian Group'
            $t['Meridian-Group'] | Should -Contain 'Meridian'
            $c = New-Cfg; $c.clients += @{ name = 'Meridian-Labs'; access = @{ Owner = 'Full Control' } }
            (Get-SagamoreClientTerms -Config $c)['Meridian-Group'] | Should -Not -Contain 'Meridian'
        }

        It 'counts whole words only, in any case' {
            $m = Find-SagamoreClientMentions -Config (New-Cfg) -Text 'HARTWELL inc. ... hartwell-inc; Hartwellson is someone else'
            $m['Hartwell-Inc'] | Should -Be 2
        }

        It 'warns when the file points at another client' {
            $r = Test-SagamoreFilingCheck -Config (New-Cfg) -Client 'Meridian-Group' -FileName 'Hartwell Q3 invoice.xlsx'
            $r.Status | Should -Be 'warn'
            $r.Message | Should -Match 'never Meridian-Group'
            $r.Others[0].Client | Should -Be 'Hartwell-Inc'
        }

        It 'still warns, more gently, when both clients are mentioned' {
            $r = Test-SagamoreFilingCheck -Config (New-Cfg) -Client 'Meridian-Group' -Text 'Meridian Group vs Hartwell: Meridian wins'
            $r.Status | Should -Be 'warn'
            $r.Message | Should -Match 'as well as Meridian-Group'
        }

        It 'is ok when only the chosen client is mentioned, and unknown when nobody is' {
            (Test-SagamoreFilingCheck -Config (New-Cfg) -Client 'Hartwell-Inc' -Text 'Prepared for Hartwell Inc').Status | Should -Be 'ok'
            (Test-SagamoreFilingCheck -Config (New-Cfg) -Client 'Hartwell-Inc' -Text 'Meeting notes').Status | Should -Be 'unknown'
            (Test-SagamoreFilingCheck -Config (New-Cfg) -Client 'Hartwell-Inc' -FileName 'scan.pdf' -TextRead $false).Message | Should -Match 'could not be read'
        }
    }

    Context 'Get-SagamoreFileText' {
        BeforeEach { $script:T = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-text-' + [guid]::NewGuid().ToString('n')); New-Item -ItemType Directory $T | Out-Null }
        AfterEach { Remove-Item $T -Recurse -Force -ErrorAction SilentlyContinue }

        It 'reads Word, Excel and PowerPoint text from inside the file' {
            New-OfficeFile (Join-Path $T 'a.docx') 'word/document.xml' '<w:document><w:t>Statement of work for </w:t><w:t>Hartwell</w:t><w:t>Inc</w:t></w:document>'
            New-OfficeFile (Join-Path $T 'b.xlsx') 'xl/sharedStrings.xml' '<sst><si><t>Meridian Group &amp; partners</t></si></sst>'
            New-OfficeFile (Join-Path $T 'c.pptx') 'ppt/slides/slide1.xml' '<p:sld><a:t>Hartwell kickoff</a:t></p:sld>'
            (Get-SagamoreFileText (Join-Path $T 'a.docx')).Text | Should -Match 'Hartwell\s+Inc'
            (Get-SagamoreFileText (Join-Path $T 'b.xlsx')).Text | Should -Match 'Meridian Group & partners'
            (Get-SagamoreFileText (Join-Path $T 'c.pptx')).Read | Should -BeTrue
        }

        It 'reads plain text, and reports PDFs and damaged files as not read' {
            'To: billing@meridian' | Set-Content (Join-Path $T 'm.eml')
            (Get-SagamoreFileText (Join-Path $T 'm.eml')).Text | Should -Match 'meridian'
            '%PDF-1.7' | Set-Content (Join-Path $T 's.pdf')
            (Get-SagamoreFileText (Join-Path $T 's.pdf')).Read | Should -BeFalse
            'not a zip' | Set-Content (Join-Path $T 'broken.docx')
            (Get-SagamoreFileText (Join-Path $T 'broken.docx')).Read | Should -BeFalse
        }
    }

    Context 'Move-SagamoreFileToFolder' {
        BeforeEach {
            $script:T = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-mv-' + [guid]::NewGuid().ToString('n'))
            New-Item -ItemType Directory (Join-Path $T 'src'), (Join-Path $T 'dest') | Out-Null
        }
        AfterEach { Remove-Item $T -Recurse -Force -ErrorAction SilentlyContinue }

        It 'moves the file, leaving a single copy' {
            $s = Join-Path $T 'src' 'a.pdf'; 'a' | Set-Content $s
            $r = Move-SagamoreFileToFolder -Source $s -Folder (Join-Path $T 'dest' 'Invoices')
            $r.Moved | Should -BeTrue
            $r.Path | Should -Exist
            $s | Should -Not -Exist
        }

        It 'never overwrites: refuses by default, or keeps both with a new name' {
            $d = Join-Path $T 'dest'; 'old' | Set-Content (Join-Path $d 'a.pdf')
            $s = Join-Path $T 'src' 'a.pdf'; 'new' | Set-Content $s
            $r = Move-SagamoreFileToFolder -Source $s -Folder $d
            $r.Moved | Should -BeFalse
            $r.Reason | Should -Match 'already in that folder'
            Get-Content (Join-Path $d 'a.pdf') | Should -Be 'old'
            $r = Move-SagamoreFileToFolder -Source $s -Folder $d -OnConflict KeepBoth
            $r.Path | Should -Be (Join-Path $d 'a (2).pdf')
            Get-Content (Join-Path $d 'a.pdf') | Should -Be 'old'
        }
    }
}

Describe 'Send-SagamoreDrop.ps1 MOVE into the synced library (no sign-in)' {
    BeforeAll {
        $script:Send2 = Join-Path $Root 'scripts' 'Send-SagamoreDrop.ps1'
        # Each test gets a fresh drop folder, logs folder and a fake "synced library" folder tree.
        function script:New-MoveRig {
            $base = Join-Path ([IO.Path]::GetTempPath()) ('sagamore-move-' + [guid]::NewGuid().ToString('n'))
            $rig = @{ Base = $base; Drop = (Initialize-SagamoreDropFolder -Path (Join-Path $base 'drop')); Logs = Join-Path $base 'logs'; Lib = Join-Path $base 'Sagamore Alliance - Documents' }
            New-Item -ItemType Directory $rig.Logs, ([IO.Path]::Combine($rig.Lib, 'Clients', 'Meridian-Group', 'Invoices')) -Force | Out-Null
            $rig
        }
        function script:Invoke-Move($Rig, $Request, [switch]$NoMount, [switch]$PlanOnly) {
            $req = Join-Path $Rig.Logs ('req-' + [guid]::NewGuid().ToString('n') + '.json')
            $Request | ConvertTo-Json | Set-Content $req
            $a = @('-NoProfile', '-File', $Send2, '-RequestPath', $req, '-ConfigPath', $ExamplePath, '-DropFolder', $Rig.Drop, '-LogDirectory', $Rig.Logs)
            if (-not $NoMount) { $a += @('-LibraryMountPoint', $Rig.Lib) }
            if ($PlanOnly) { $a += '-PlanOnly' }
            $out = & pwsh @a 2>&1 | Out-String
            [pscustomobject]@{ Exit = $LASTEXITCODE; Out = $out }
        }
    }
    AfterEach { if ($script:Rig) { Remove-Item $Rig.Base -Recurse -Force -ErrorAction SilentlyContinue } }

    It 'moves the file into the client folder: one copy, no _Sent copy, history written' {
        $script:Rig = New-MoveRig
        'pdf' | Set-Content (Join-Path $Rig.Drop 'Invoice 104.pdf')
        $r = Invoke-Move $Rig @{ destination = 'Clients/Meridian-Group/Invoices'; files = @('Invoice 104.pdf'); acknowledged = $true }
        $r.Exit | Should -Be 0
        $r.Out | Should -Match 'Delivery:\s+MOVE'
        $r.Out | Should -Not -Match 'Signing in'
        [IO.Path]::Combine($Rig.Lib, 'Clients', 'Meridian-Group', 'Invoices', 'Invoice 104.pdf') | Should -Exist
        Join-Path $Rig.Drop 'Invoice 104.pdf' | Should -Not -Exist
        @(Get-ChildItem (Join-Path $Rig.Drop '_Sent') -Recurse -File | Where-Object Name -ne 'README.txt').Count | Should -Be 0
        (Import-Csv (Join-Path $Rig.Logs 'drop-history.csv')).Result | Should -Be 'Sent'
    }

    It 'skips (never overwrites) a same-named file already in the client folder' {
        $script:Rig = New-MoveRig
        $existing = [IO.Path]::Combine($Rig.Lib, 'Clients', 'Meridian-Group', 'Invoices', 'a.pdf'); 'old' | Set-Content $existing
        'new' | Set-Content (Join-Path $Rig.Drop 'a.pdf')
        $r = Invoke-Move $Rig @{ destination = 'Clients/Meridian-Group/Invoices'; files = @('a.pdf'); acknowledged = $true }
        $r.Exit | Should -Be 1
        $r.Out | Should -Match 'SKIPPED a.pdf'
        Get-Content $existing | Should -Be 'old'
        Join-Path $Rig.Drop 'a.pdf' | Should -Exist
    }

    It 'falls back to UPLOAD when the folder is not synced here, and needs the registered app for it' {
        $script:Rig = New-MoveRig
        'x' | Set-Content (Join-Path $Rig.Drop 'b.pdf')
        $r = Invoke-Move $Rig @{ destination = 'Clients/Hartwell-Inc'; files = @('b.pdf'); acknowledged = $true }   # Hartwell folder not created locally
        $r.Out | Should -Match 'Delivery:\s+UPLOAD -- the synced folder .* is not on this PC yet'
        $r.Exit | Should -Be 2                          # example config: placeholder app id, so it stops before any sign-in
        $r.Out | Should -Match 'clientId is still the placeholder'
        Join-Path $Rig.Drop 'b.pdf' | Should -Exist
    }

    It 'uses UPLOAD when Replace is ticked, because only a signed-in upload can reset sharing' {
        $script:Rig = New-MoveRig
        'x' | Set-Content (Join-Path $Rig.Drop 'c.pdf')
        $r = Invoke-Move $Rig @{ destination = 'Clients/Meridian-Group/Invoices'; files = @('c.pdf'); overwrite = $true; acknowledged = $true } -PlanOnly
        $r.Out | Should -Match 'Delivery:\s+UPLOAD -- Replace was ticked'
    }

    It 'reports UPLOAD in the plan when nothing is synced on this PC' {
        $script:Rig = New-MoveRig
        'x' | Set-Content (Join-Path $Rig.Drop 'd.pdf')
        $r = Invoke-Move $Rig @{ destination = 'Internal'; files = @('d.pdf'); acknowledged = $true } -NoMount -PlanOnly
        $r.Exit | Should -Be 0
        $r.Out | Should -Match 'Delivery:\s+UPLOAD -- this folder is not synced to this PC'
    }
}
