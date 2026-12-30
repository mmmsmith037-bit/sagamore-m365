# Static checks on the dashboard page (dashboard/index.html), offline, any OS.
BeforeAll { $script:Html = Get-Content (Join-Path $PSScriptRoot '..' 'dashboard' 'index.html') -Raw }

Describe 'Dashboard page' {
    It 'uses every element id only once' {
        # getElementById returns the FIRST match, so a duplicate silently wires a handler to the wrong button
        # (2026-12-30: "Stop dashboard" and the run's "Stop" shared an id, so stopping a run did not work).
        $ids = [regex]::Matches($Html, '\sid="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
        $dupes = @($ids | Group-Object | Where-Object Count -gt 1 | ForEach-Object Name)
        $dupes | Should -BeNullOrEmpty
    }

    It 'only looks up ids that exist in the page' {
        # $('x') on a missing id returns null and the next .onclick throws, breaking everything after it.
        $ids = @([regex]::Matches($Html, '\sid="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
        $made = @([regex]::Matches($Html, "id:'([^']+)'") | ForEach-Object { $_.Groups[1].Value })   # created by script
        $used = @([regex]::Matches($Html, "\`$\('([a-z0-9-]+)'\)") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
        @($used | Where-Object { $_ -notin $ids -and $_ -notin $made }) | Should -BeNullOrEmpty
    }
}
