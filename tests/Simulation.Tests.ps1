# End-to-end: runs the real Install / Audit / Import / Uninstall scripts against an in-memory fake tenant
# (tests/sim/FakeTenant.ps1) through ~30 scenarios: fresh install, re-run, drift and repair, invite/uninvite,
# new person, SILO BREACH, wrong account, bad config, client import, uninstall.
# The fake encodes how we expect SharePoint/Teams to behave; it does not replace a first run against the real tenant.
Describe 'Fake-tenant simulation' {
    It 'passes every scenario' {
        $pwsh = (Get-Process -Id $PID).Path
        $out = & $pwsh -NoProfile -NonInteractive -File (Join-Path $PSScriptRoot 'sim' 'Run-Scenarios.ps1') 6>&1 2>&1 | Out-String
        $failed = ($out -split "`n" | Where-Object { $_ -match '^\s+FAIL ' }) -join "`n"
        $failed | Should -BeNullOrEmpty
        $out | Should -Match 'SIMULATION: \d+ passed, 0 failed'
        $LASTEXITCODE | Should -Be 0
    }
}
