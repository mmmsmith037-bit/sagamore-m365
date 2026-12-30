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
2026-12-28: INSTALLED for real; the audit matches the config. Facts learned on install day:
- The tenant is GoDaddy-created: `tenant.name` is `netorgft6773043` (SharePoint `netorgft6773043.sharepoint.com`), while
  e-mail/UPNs are `@sagamorealliance.com`. It is NOT GoDaddy-federated (admin.microsoft.com opens normally).
- The site took over an EXISTING Microsoft 365 group `sagamorealliance` (it holds Planner/calendar "Tres Mgmt Calendar",
  which Joe uses). Its library's default Visitors/Members grants were removed by design; the calendar is untouched.
  `admin@netorgft6773043.onmicrosoft.com` and `amshot@sagamorealliance.com` are Team members not in config: the
  installer only warns about them (they keep calendar/General, no file access).
- First run failed with "the specified user c:0t.c|tenant|<id> could not be found": new security groups were not yet
  visible to SharePoint. A rerun ~15 min later succeeded. TODO: wait for/retry group resolution before library and
  folder grants (update tests/sim/FakeTenant.ps1 with it).
- The rehearsal (README 2b) was skipped; the drop folder has not yet been tested against the live site.
Added 2026-12-28: dashboard can run without a window (`New-SagamoreShortcut.ps1`, `-Hidden`, Stop button, `-IdleMinutes`,
`logs/dashboard-session.json` so a second start reopens the first). `-NoTypeInformation` removed (no-op since PS 6).
Added 2026-12-29 (branch save-to-client-widget): ONE COPY rule. Files are moved / Excel-saved INTO the OneDrive-synced
library, never uploaded as a copy, whenever the folder is synced on the PC (AutoSave, version history, no duplicates).
- Send-SagamoreDrop.ps1: MOVE mode (no sign-in) when synced; UPLOAD only as fallback or for Replace.
- Sagamore Save widget (`scripts/Start-SagamoreWidget.ps1`, WPF, Windows/owner only) + `src/Sagamore.Office.psm1`
  (Excel via COM: a P/Invoke GetActiveObject helper, because .NET has no Marshal.GetActiveObject).
- Contents check: Test-SagamoreFilingCheck warns when a file mentions another client's name (config client names only;
  no alias field yet -- adding one means validation in BOTH Common.psm1 and plan.js).
- The WPF/COM parts are not covered by automated tests beyond -SelfTest (window builds) and "Excel not running":
  README has a hand checklist. Word/PowerPoint and a staff version are not built.
- Widget tray icon (WinForms NotifyIcon), global hotkey (C# SagamoreHotKey: RegisterHotKey + HwndSource hook, because a
  scriptblock cannot be a hook with a ref parameter), single instance (mutex Local\SagamoreSave.Running + event
  Local\SagamoreSave.Show), runs on Dispatcher.Run() (ShowDialog would end when hidden to the tray).
  `New-SagamoreShortcut.ps1 -Widget -Startup` starts it in the tray at logon (-Tray).
- SETUP STAGE (2026-12-30): built = src/Sagamore.Setup.psm1 (scan, suggestions, plan checks, copy list) and
  scripts/Copy-SagamoreSetup.ps1 (-WhatIf, copy into synced library, SHA-256 verify, archive originals to
  '<source>\_Sagamore archive <date time>', refuses if not synced or owner-only subfolders not locked yet).
  Marshall's choices: copy then ARCHIVE originals; setup lives in the DASHBOARD (widget only links to it); Joe decides
  include/skip, which client (merge = same client), who can see it, which subfolders to leave out.
  Dashboard page (2026-12-30): header "Set up from my folders" -> dialog (scan, folders/clients/subfolders, who can see)
  -> writes clients/access/owner-only subfolders into cfg + normal Save -> POST /api/setup/plan. Setup card: Preview copy
  (/api/setup/preview) then Copy (/api/setup/copy), gated on a passing preview of the same plan hash + config hash.
  Clicked through in headless Chrome on Linux; never run on Windows or against real folders.
Not done yet:
1. Test one drop-folder send on the live site, then check the file's Manage access in Teams.
2. Import Joe's existing client folders.
3. Hand the dashboard over to Joe (desktop shortcut) and train staff.
