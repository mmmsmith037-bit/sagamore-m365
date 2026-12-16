# sagamore-m365: notes for Claude

PowerShell 7.4 + PnP.PowerShell 3.x installer, audit and Permission Manager dashboard for the Sagamore Alliance
SharePoint/Teams tenant. Read README.md first; it is the source of truth for behaviour.

## Rules
- Run `./tests/Invoke-Tests.ps1` after every change. All tests are offline and must stay green.
- Plan logic exists twice: `src/Sagamore.Common.psm1` (PowerShell) and `dashboard/plan.js` (JS). Any change to
  validation, folder plan or channel plan must be made in **both**. `tests/Parity.Tests.ps1` enforces this.
- Every PnP cmdlet/parameter must exist in the installed module (`tests/Contract.Tests.ps1`).
- `config/sagamore.config.json` is the real tenant config: git-ignored, never commit it.
- Never run anything that signs in to or changes the tenant (`Install-Sagamore.ps1` without `-PlanOnly`,
  `Test-SagamoreInstall.ps1`, `Register-SagamoreApp.ps1`, `Import-SagamoreClients.ps1`, `Uninstall-Sagamore.ps1`)
  unless Marshall asks for it in the conversation. `-PlanOnly` is offline and always safe.
- Git for Windows is installed (2026-12-16) at `C:\Program Files\Git\cmd\git.exe`. D: does not record file ownership,
  so run git as `git -c safe.directory=D:/Sagamore/sagamore-m365 ...`.

- Desktop-side code (OneDrive, drop folder) lives in `src/Sagamore.Desktop.psm1`: machine reads in `Get-*Facts` /
  `Get-*Items`, decisions in pure functions so they test on any OS. Drop destinations come from
  `Get-SagamoreDropDestinations` (PowerShell only; the server hands them to the page, so there is no JS copy).
- `Send-SagamoreDrop.ps1` without `-PlanOnly` signs in and uploads: same rule as the installer, only when Marshall asks.

## Status (2026-11-16)
Code complete: installer, audit, client import, uninstall, dashboard, and the one-click local runner
(`scripts/Start-SagamoreDashboard.ps1`).
Added 2026-11-16: desktop drop folder -> Teams channel upload (`Send-SagamoreDrop.ps1`) and OneDrive health/auto-start
in the dashboard. Never run against a tenant yet. The first real send should be a
test file into a test client. `Set-PnPListItemPermission -InheritPermissions` is new to this repo: Contract.Tests checks it.
Added 2026-12-16: 125 offline tests pass (PowerShell 7.7.1, PnP.PowerShell 3.5.0, Pester 6.3; one Windows-only),
including `tests/Simulation.Tests.ps1`, which runs the real installer/audit/import/uninstall against a fake tenant
(`tests/sim/`). If you change how a script talks to the tenant, update `tests/sim/FakeTenant.ps1` to match.
2026-12-16 AmShot security review changes: Directory.Read.All dropped; -WhatIf lists every WOULD REMOVE/CHANGE;
dashboard launches `scripts/Invoke-SagamoreRun.ps1` with -File (never -EncodedCommand); README has app lockdown,
rehearsal and folder-protection steps. Registration needs Cloud Application Administrator, not Global Admin.
Also 2026-12-16: managed folders are synced by diff (`Sync-SagamoreFolderAccess` in Install-Sagamore.ps1): unchanged
folders are not written, changes grant before they remove, only first-time folders use -ClearExisting. The register
script prints/saves an Internal notes text (`Get-SagamoreAppNotes`); uninstall names the app to delete. Neither can
write to the app itself (no Application.ReadWrite.All, on purpose).
Not done yet (needs Marshall / tenant access, can't be done offline):
1. Create `config/sagamore.config.json` with real UPNs, roles and clients.
2. `Register-SagamoreApp.ps1` (Cloud Application Administrator, AmShot), then lock the app down (README step 2).
3. First install: `-WhatIf`, then for real, then the audit.
4. Import Joe's existing client folders.
5. Hand the dashboard over to Joe and train staff.
