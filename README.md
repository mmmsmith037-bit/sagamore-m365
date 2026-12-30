# sagamore-m365

Installs and manages the Sagamore Alliance SharePoint + Microsoft Teams environment: security groups,
the team site, a locked-down folder structure, one **private** Teams channel per client, and a local
**Permission Manager** dashboard for changing who can see what.

**Clients are silos.** Nobody but the Owners can see a client until they are invited to it by name. An invitation
opens that client's folder *and* adds them to its private Teams channel; removing it takes both away. Client
Invoices folders stay Owner-only even for invited people.

One file drives everything: `config/sagamore.config.json`. The dashboard edits it; the installer makes the
tenant match it; the audit proves the tenant matches it.

```
dashboard/index.html  ──edits──▶  config/sagamore.config.json  ──Install-Sagamore.ps1──▶  SharePoint + Teams
                                                     ▲                                          │
                                                     └──────── Test-SagamoreInstall.ps1 ◀───────┘ (audit)
```

## Requirements

| What | Why |
|---|---|
| PowerShell **7.4+** (`pwsh`, not the built-in Windows PowerShell 5.1): `winget install Microsoft.PowerShell` | PnP.PowerShell 3.x requires it |
| `Install-Module PnP.PowerShell -Scope CurrentUser` | The only module used |
| A **Cloud Application Administrator** (or Global Administrator) of the Sagamore tenant, **once** | To register the app and grant consent to its delegated permissions (step 2). Global Admin is not required. |
| The person running the installer must be an Owner in config or listed in `site.adminUpns` | So they never lose access to a folder they are locking down |
| SharePoint Administrator role for the installer account | For setting the site's external-sharing level (warns and continues otherwise) |
| Possibly Groups Administrator for the installer account | Only if the tenant stops normal users creating security groups / changing their members |

Staff never sign in to the app. They only use Teams and SharePoint as usual.

## Install day runbook

```powershell
# Copy the sagamore-m365 folder to the install computer (e.g. D:\sagamore-m365), then in PowerShell 7 (pwsh):
cd D:\sagamore-m365
./tests/Invoke-Tests.ps1                     # offline tests: must be all green
```

**1. Create the config**

```powershell
Copy-Item config/sagamore.config.example.json config/sagamore.config.json
```

Edit `config/sagamore.config.json`:
- `tenant.name` — the part before `.sharepoint.com`
- `people` — every staff member's real UPN and role (`Owner`, `Member`, `Support`)
- `site.adminUpns` — your own admin UPN (the account that will run the installer)
- `clients` — client folder names, and under each client's `access` the people invited to it by UPN
  (or import the clients later with step 6 and invite people in the dashboard)

The real config is git-ignored; it never gets committed.

**2. Register the app (once per tenant, Global Admin)**

```powershell
./scripts/Register-SagamoreApp.ps1
```

This creates the Entra ID app "Sagamore M365 Installer" with delegated permissions only. It can never do more
than the signed-in user is allowed to do. The script saves the Client ID into the config. A Cloud Application
Administrator (e.g. the AmShot MSP) runs this one step.

Then lock the app down (Entra admin center > Enterprise applications > Sagamore M365 Installer):
- **Properties > Assignment required = Yes**, and under **Users and groups** assign only the installer admin(s)
  (and Joe if he will use the dashboard). Nobody else can then sign in to the app.
- A **Conditional Access** policy requiring MFA for this app.
- **App registrations > Sagamore M365 Installer > Branding & properties > Internal notes:** paste the note the script
  printed (purpose, business owner, Client ID, when to remove it; also saved in `logs/app-registration-notes.txt`), and
  add the business owner under **Owners**. The script cannot write this itself: that needs Application.ReadWrite.All,
  which the app deliberately does not request.

**2b. Rehearsal (recommended for the first install)**

Copy the config to `config/sagamore.rehearsal.json` and change `site.alias`/`site.title` (e.g. `SagamoreAlliance-Test`),
the three `groups` names (e.g. `Sagamore-Test-Owner`), and `people` to just the installer admin and Joe (so staff get no
Teams notifications; drop the client `access` entries for removed people). Then:

```powershell
./scripts/Install-Sagamore.ps1 -ConfigPath config/sagamore.rehearsal.json
./scripts/Test-SagamoreInstall.ps1 -ConfigPath config/sagamore.rehearsal.json
./scripts/Uninstall-Sagamore.ps1 -ConfigPath config/sagamore.rehearsal.json -ConfirmAlias SagamoreAlliance-Test -RemoveSecurityGroups
```

**3. Preview**

```powershell
./scripts/Install-Sagamore.ps1 -PlanOnly      # no sign-in: shows every folder and permission
./scripts/Install-Sagamore.ps1 -WhatIf        # signs in, reads the tenant, changes nothing
```

The `-WhatIf` preview lists every access the real run would take away, as `WOULD REMOVE` / `WOULD CHANGE` lines
(library, folders, Invoices locks and private-channel members). Read them before applying.

**4. Install**

```powershell
./scripts/Install-Sagamore.ps1
```

Takes a few minutes. A new Microsoft 365 group can take several minutes before Teams accepts it; the script
retries automatically. A log and a permissions CSV are written to `logs/`, and the CSV is also uploaded to
`_Admin/Permissions-Log`.

**5. Audit**

```powershell
./scripts/Test-SagamoreInstall.ps1            # read-only; exit code 0 = tenant matches config
```

**6. Import Joe's existing client folders (optional)**

```powershell
./scripts/Import-SagamoreClients.ps1 -SourcePath 'D:\Joe\Clients' -WhatIf    # preview the mapping
./scripts/Import-SagamoreClients.ps1 -SourcePath 'D:\Joe\Clients'            # folders + permissions
./scripts/Import-SagamoreClients.ps1 -SourcePath 'D:\Joe\Clients' -UploadFiles
```

Folders are created and **locked before any file is uploaded**, so an Invoices file is never briefly visible to staff.

## Changing permissions later (dashboard)

**One-click (recommended):**

```powershell
./scripts/Start-SagamoreDashboard.ps1
```

This opens the dashboard in your browser, already loaded with `config/sagamore.config.json`. Make changes, then:

1. **Save config**: validated first, and the previous file is backed up to `logs/config-backups/`.
2. **1. Preview**: runs the installer with `-WhatIf`. A Microsoft sign-in window opens. Nothing is changed.
3. **2. Apply**: unlocks only after a Preview of that exact config succeeds. Runs `-PermissionsOnly` (or the
   full install when **Full install** is ticked, which is needed after adding a person).
4. **Audit**: confirms SharePoint and Teams match the config.

Output streams into the page and is saved to `logs/dashboard-*.txt`. The server only listens on `localhost`,
needs a random per-start token (in the link it opens), and can only run that fixed list of commands.

**Desktop shortcut (no PowerShell window).** Once, as the Windows user who will use the dashboard, from the repo folder:

```powershell
./scripts/New-SagamoreShortcut.ps1
```

This puts **Sagamore Dashboard** on the desktop. Double-clicking it opens the dashboard with no console window
(`pwsh -WindowStyle Hidden ... -Hidden`).
- **Stopping:** **Stop dashboard** in the page stops it. It also stops by itself 10 minutes after the page is
  closed (`-IdleMinutes`; 0 = never), but never while a Preview, Apply, Audit or Send is still running. Stop is
  refused during a run too.
- **Double-clicking again** while it runs reopens the same dashboard. The running server's address and token are
  in `logs/dashboard-session.json`, which is why `logs/` must stay admin-only (see Security notes).
- **Errors:** a start-up problem (e.g. the port taken by another program) is shown in a message box. Everything
  the server prints goes to `logs/dashboard-server-*.log`.
- **After waking from sleep:** if the page was left open while the PC slept for longer than the idle time, the
  page shows "Dashboard stopped". Double-click the shortcut again.

Started from a PowerShell window instead, it behaves the same, and Ctrl+C also stops it.

**Manual:** open `dashboard/index.html` in Edge or Chrome → **Open config…** → pick `config/sagamore.config.json`.

- Click a **person** to see exactly what they can open in every folder.
- Click a **folder** to switch between "same as parent" and custom access, add/remove people or groups, or add subfolders.
- **Save config** writes straight back to the file (Edge/Chrome). Other browsers download it instead.
- Then run `./scripts/Install-Sagamore.ps1 -PermissionsOnly` (the dashboard shows the command).

The dashboard never signs in to Microsoft 365. It only edits the config file, and the installer applies it.
To preview with sample data, run `python -m http.server` in the repo and open `http://localhost:8000/dashboard/#example`.

## Desktop: drop folder and OneDrive

`Start-SagamoreDashboard.ps1` also looks after the computer it runs on.

**Drop folder.** On start it creates **`Sagamore Drop`** on the desktop (`-DropFolder` to put it elsewhere).
Drag files into it at any time. When the dashboard is opened (and every 15 seconds while it is open), it pops up
**Send files to Teams**:

1. **Where:** pick the files, the Teams channel and a folder in that channel. Only folders managed by the config
   are offered: a client's folder tree for its private channel (files show in the channel's **Client Files** tab), and
   the channel folder for standard channels. The dialog lists exactly who can open that folder.
2. **Confirm:** the files will take the folder's permissions and keep nothing they had before. Send stays
   disabled until the user ticks *I understand*.
3. **Send:** `scripts/Send-SagamoreDrop.ps1` runs and its output streams under *Apply changes*. It delivers in one
   of two ways (the output says which, on the `Delivery:` line):
   - **MOVE (preferred, no sign-in).** If that folder is synced to this PC by OneDrive, each file is **moved** into
     the local synced folder. OneDrive uploads it, it inherits the folder's permissions, and from then on it keeps
     AutoSave and version history. There is one copy, so nobody ends up editing a stale duplicate. A same-named file
     already there is skipped, never overwritten. The file shows in Teams once OneDrive has uploaded it (a green tick
     in File Explorer).
   - **UPLOAD (fallback).** If the folder is not synced here, or *Replace* was ticked, a Microsoft sign-in window
     opens (as with Preview/Apply). The uploader then:
     - refuses to upload at all if the destination is missing or its permissions have never been applied (run Apply first)
     - skips a same-named file unless *Replace* was ticked (a replace keeps the old version in version history)
     - after each upload, removes any unique permissions or sharing links on the file so it **inherits**, then reads it back to verify
     - moves the local copy to `Sagamore Drop\_Sent\<date>\` (nothing is deleted)
   Either way every file is recorded in `logs/drop-history.csv`.

   To get MOVE, sync the library once: OneDrive card > **Open library** > **Sync** (or **Add shortcut to My files**).

Folders dropped into it are listed but **not uploaded**: a dropped folder named `Invoices` would be open to the
whole channel until the next permissions run. Drop the files, or zip the folder.
Files still open in another program, Office lock files (`~$…`) and unfinished downloads are skipped.

**OneDrive.** On start, and every minute while the page is open, the dashboard checks that the OneDrive sync
app is installed, running, signed in to the Sagamore tenant, and syncing the Sagamore library. If OneDrive is
installed but not running it is started (at most once every 5 minutes; `-NoOneDriveStart` turns this off). The
result shows in the header and the **OneDrive** card with the fix for each problem. Library sync is a warning
only: uploads and the dashboard do not need it.

What "kept in sync" means here: Teams channel files **are** the SharePoint library, so Teams and SharePoint
cannot drift apart on content. Who can see what is kept in step by Apply (channel members = folder invitations)
and proven by Audit. OneDrive keeps this PC's copy in step with SharePoint, and the dashboard keeps OneDrive running and signed in.
The dashboard does not sync files itself.

## Security notes

- **The config is the access list.** Whoever can edit `config/` (or reach the running dashboard) can change who sees
  what on the next Apply. Restrict the folder to the installer admins on the install computer, in pwsh:
  `icacls D:\sagamore-m365 /inheritance:r /grant:r "Administrators:(OI)(CI)F" "SYSTEM:(OI)(CI)F" "${env:USERNAME}:(OI)(CI)M"`.
  Keep it out of OneDrive/shared folders. Always read the Preview before Apply; previous configs are kept in `logs/config-backups/`.
- **Logs are sensitive.** `logs/` holds staff UPNs, permission reports, config backups and import history. Same folder
  protection applies; delete old logs when no longer needed.
- **The installer enforces the config.** Access granted by hand (library, managed folders, client channels) is
  removed on the next run. The Preview lists each removal first.
- **Apply only touches folders that changed.** A managed folder whose permissions already match the config is left
  alone (no access gap, its sharing links stay). Where access changed, new access is granted first and old access
  removed after, so people who keep access never lose it mid-run. Only a folder getting its own permissions for the
  first time is cleared and re-granted in one go.
- **Uninstall** deletes the group, Team and site with all files (restorable for 30 days). It needs the exact alias
  and confirmation. Leave it out of the copy handed to staff if it is not needed. It ends by naming the app
  registration (Client ID) to delete if this was the final uninstall; the scripts cannot delete it themselves.
- **Endpoint security:** the dashboard runs only `pwsh -File scripts/Invoke-SagamoreRun.ps1` with fixed arguments
  (no encoded commands). If EDR still flags it, allow-list that script path.

## Sagamore Save widget (save to a client from Excel, or drop files)

A small window that stays on top, for the owner's PC. It saves work into the right client's folder **inside the
OneDrive-synced library**, so there is one copy: OneDrive uploads it, it takes that folder's permissions, it
shows in the channel's Client Files tab, and AutoSave and version history keep working.

**Set up once** (Windows, as Joe):
1. Sync the library: dashboard > OneDrive card > **Open library** > **Sync**.
2. `./scripts/New-SagamoreShortcut.ps1 -Widget` puts **Sagamore Save** on the desktop.
3. `./scripts/New-SagamoreShortcut.ps1 -Widget -Startup` makes it start quietly in the tray at every logon, so the
   hotkey always works. To undo, delete **Sagamore Save** from `shell:startup`.

**Always at hand:**
- **Tray icon** by the clock. Double-click it to show or hide the window. Right-click it for **Show**, **Open
  dashboard** and **Exit**. Closing or minimising the window only hides it to the tray (a one-time balloon says
  so). **Exit** really quits.
- **Hotkey Ctrl+Alt+S**, from any program. It brings the window up with the open Excel workbook's name filled in. To
  use another key: `Start-SagamoreWidget.ps1 -HotKey 'Ctrl+Shift+F9'` (letters, digits or F1-F24, with Ctrl, Alt or
  Win). If another program already owns the key, the window and a tray balloon say so, and the tray icon still works.
- **One copy:** starting it again (desktop shortcut, or a second logon start) shows the running window instead of
  adding another tray icon.

**Using it:**
1. Pick the **Client** (type to search) and the **Folder**. The window lists who can open files there (from config)
   and where that folder is on this PC.
2. To save from Excel: type a name, then **Save open Excel workbook here**. It checks the workbook's contents for
   *other* clients' names, shows the folder and who can open it, and asks to confirm, twice if another client
   is mentioned. Then it does Excel's Save As into the synced folder, and Excel carries on with that copy, with
   AutoSave. If the workbook had been saved somewhere else before, that old copy stays where it was and the window
   says where.
3. To file other files, drag them onto the drop area. The same check and confirmation run, then each file is
   **moved** in.
4. **Open folder** shows the folder in File Explorer. **Dashboard** opens the dashboard (or the one already running).

**Rules it keeps:**
- It never overwrites. If a name is taken it offers `Name (2)` or skips it.
- Folders are not accepted. Drop the files inside them (a folder called `Invoices` is meant to be owner-only).
- Files still open in another program are skipped until closed.
- Nothing signs in to Microsoft 365, and nothing changes permissions.
- Every save and move is added to `logs/drop-history.csv`.

**The contents check** reads names from the config's clients (e.g. `Meridian-Group` -> "Meridian-Group",
"Meridian Group", "MeridianGroup", and "Meridian" when no other client starts with it) in the file name and in the
text of Word/Excel/PowerPoint and plain-text files. PDFs and pictures are checked by file name only. It is a
safety net, not a block: a file can rightly mention another client.

**Not yet:** Word and PowerPoint (Excel only for now), and a staff version (staff PCs have no config; their list
would come from their own synced folder).

**First-use check (by hand, needs Excel):**
1. A new, unsaved workbook saves into a client folder, and its AutoSave switch turns on.
2. A workbook typed with another client's name triggers the second warning.
3. Saving while typing in a cell gives the "Excel is busy" message, not a crash.
4. A file dropped from Downloads moves (it is gone from Downloads) and shows a green tick in File Explorer, then
   appears in Teams.
5. A same-named file is offered as `Name (2)`.
6. Ctrl+Alt+S from inside Excel brings the window up with the workbook's name filled in.
7. Closing the window leaves the tray icon; double-click brings it back; tray > Exit removes the icon.
8. After a restart (with the `-Startup` shortcut), the tray icon is there and the hotkey works without opening anything.

## Setup from Joe's folders

Brings chosen local folders (e.g. `D:\Joe\Clients\Meridian Group`) into their clients' folders **through the
synced library**: each file is copied in and checked against its original (size + SHA-256), then the originals are
moved to a dated archive folder next to the source. Nothing is deleted, and nothing signs in.

In the dashboard, click **Set up from my folders** (header; the widget's **Dashboard** button opens the dashboard):
1. **Where:** the folder whose subfolders are the client folders. Looking changes nothing.
2. **Which folders, for which client:** tick the folders to include. Each one gets a client: a matching existing
   client is suggested, otherwise **New client** with a SharePoint-safe name, plus a hint when an existing client has
   a similar name. Two folders on one client are merged. **Choose subfolders** lets you untick any subfolder to leave
   it out (it stays where it is). Owner-only names found anywhere inside (e.g. `2023/Invoices`) are flagged.
3. **Who can see each client:** Owners always have Full Control. Every other person gets No access, Read, Add Only
   or Edit per client. Existing clients start with their current people.
4. **Save setup:** this writes the clients, people and owner-only subfolders into the config (a normal Save) and
   stores the plan in `logs/setup-plan.json`. **Full install** is ticked automatically when there are new clients.

Then, in the **Setup from my folders** card:
1. Under **Apply changes**: Preview, then Apply. This creates the client folders, Teams channels and permissions,
   and the owner-only subfolders, locked.
2. Let OneDrive sync them (green ticks).
3. **Preview copy** lists every file: copy / already there / renamed, plus what is left out. It moves nothing, and
   refuses if a folder is not synced yet or an owner-only subfolder is not locked yet.
4. **Copy and archive** unlocks only after a preview of this exact plan and config passes, and again after any change.
   Same-content files already there are skipped (safe to rerun). A different file with the same name is kept as
   `Name (2)`. Originals go to `<source>\_Sagamore archive <date time>\...`. The log is `logs/setup-history.csv`.

From the command line, the same copy is `./scripts/Copy-SagamoreSetup.ps1 -PlanPath logs/setup-plan.json -WhatIf`
(then without `-WhatIf`).

## Permission model

| Where | Owner | Member | Support |
|---|---|---|---|
| Library root | Full Control | Edit | Read |
| `_Admin` | Full Control | — | — |
| `Internal` | Full Control | Edit | Read |
| `Internal/HR` | Full Control | Edit | — |
| `_Templates` | Full Control | Read | Read |
| `Clients` | Full Control | Read | Read |
| `Clients/<client>` | Full Control | invited only* | invited only* |
| `Clients/<client>/Invoices` (any depth) | Full Control | — | — |
| Teams channel per client | channel owner | invited only* | invited only* |

\* Each client's `access` lists the invited people by UPN and their level, for example
`"jacquelin@sagamorealliance.com": "Edit"`. A client with no `access` is Owner-only. Whole groups
("all Members", "all Support") are rejected anywhere under a client, so a silo can't be opened by accident.

## Client silos and Teams channels

- Every client channel is a **private** channel. Standard channels are only used for `teams.extraChannels` (e.g. Internal).
- Channel owners are the Owner people. Channel members are exactly the people in that client's `access`.
  Every run invites anyone missing and **removes anyone who isn't invited**. Installer admins (`site.adminUpns`)
  are never removed.
- To invite someone: dashboard → click the client folder → pick the person → **Invite** → Save, then run
  `./scripts/Install-Sagamore.ps1 -PermissionsOnly`. To uninvite, click × next to them and do the same.
- Someone given access only to a client *subfolder* (e.g. Laci "Add Only" on Meridian Deliverables) gets that
  folder but is **not** in the channel. The dashboard warns that they can only reach it by link.
- Each client channel has a **Client Files** tab pointing at `Clients/<client>`. Files dropped in the channel's
  chat go to the private channel's own SharePoint site instead. Teams limits that site to channel members, so the silo still
  holds, but invoices belong in the Client Files tab's `Invoices` folder.
- If a client channel already exists as a *standard* channel (for example created by hand), Teams can't
  convert it. The installer reports **SILO BREACH** and leaves it alone, and the audit fails. Move anything you need out of it, delete it in Teams, and re-run.

Rules the code enforces:
- The **Owner** group always keeps Full Control wherever permissions are customised. It can't be removed by config or dashboard.
- The site's own Owners group (Microsoft 365 group owners = Owner people + `site.adminUpns`) keeps Full Control everywhere, so admins are never locked out.
- Any folder named **Invoices** anywhere under a client is forced to Owner-only, including folders staff create later. Re-run `-PermissionsOnly` or schedule it.
- The library no longer inherits the site's "Team members can edit" default, so Support really is read-only.
- **Add Only** is a custom SharePoint permission level: Contribute without delete.
- External sharing defaults to *existing guests only*, and only owners can share.
- Re-running is safe. Each run makes SharePoint match the config exactly for every folder the config manages. Folders not in config are left alone, except the Invoices sweep.

## Scripts

| Script | Purpose |
|---|---|
| `scripts/Register-SagamoreApp.ps1` | One-time app registration; writes Client ID to config |
| `scripts/Install-Sagamore.ps1` | Install / re-apply. `-PlanOnly`, `-WhatIf`, `-PermissionsOnly`, `-SkipTeams` |
| `scripts/Start-SagamoreDashboard.ps1` | Local dashboard server: one-click Save / Preview / Apply / Audit, drop folder, OneDrive check. Stops from the page or when idle |
| `scripts/New-SagamoreShortcut.ps1` | Desktop shortcut that starts the dashboard without a PowerShell window (`-Widget`: the Sagamore Save shortcut) |
| `scripts/Copy-SagamoreSetup.ps1` | Setup: copy chosen folders into the synced library, verify, archive originals (`-WhatIf` first) |
| `scripts/Start-SagamoreWidget.ps1` | Sagamore Save: always-on-top window to save the open Excel workbook, or drop files, into a client folder |
| `scripts/Send-SagamoreDrop.ps1` | Upload drop-folder files to a channel folder and force them to inherit. Started by the dashboard; `-PlanOnly` is offline |
| `scripts/Invoke-SagamoreRun.ps1` | Used by the dashboard only: runs the installer, audit or drop upload with plain-text output |
| `scripts/Test-SagamoreInstall.ps1` | Read-only audit with CSV report |
| `scripts/Import-SagamoreClients.ps1` | Import local client folders (+ files with `-UploadFiles`) |
| `scripts/Uninstall-Sagamore.ps1` | Remove the group, site and Team (30-day restore). Requires `-ConfirmAlias` |

## Known behaviour

- **Standard channel folders**: standard channels (Internal) create a folder at the library root. That's how Teams works.
  Private client channels don't. Each gets its own small SharePoint site instead.
- **Team membership**: everyone in config is a member of the Team itself (needed before they can be invited
  to a private channel). That only shows them the standard channels. Client channels stay invisible until invited.
- **Access below a hidden parent**: someone with access to a subfolder but not its parent can only reach it from a
  link or "Shared with me". The dashboard warns when that happens.
- **Removing people**: the installer warns about extra members in the security groups or Team but never removes
  them from those automatically. Remove them in Entra ID / Teams. Client channel membership *is* enforced (see above).

## Tests

`./tests/Invoke-Tests.ps1` runs offline (no tenant):
- config validation and folder-plan logic (Invoices lock, Owner protection, client-silo rule, ordering, name sanitising)
- private-channel plan: who is invited to which client channel, and the invite/remove comparison
- **parity**: the dashboard's JavaScript and the installer's PowerShell produce the identical folder plan, channel invitations and validation errors
- **server**: starts the real dashboard server and checks the token/origin guard, config validation and backup,
  the command whitelist, the Preview-before-Apply rule and live output (runs only the offline plan)
- **desktop**: OneDrive health rules (from simulated machine state, so they run on any OS), drop-folder listing and
  archiving, which destinations are allowed, request validation, and `Send-SagamoreDrop.ps1 -PlanOnly`
- **server** (drop folder): unacknowledged, out-of-channel and path-traversal requests are refused; a valid one starts the uploader
- **contract**: every PnP cmdlet and parameter the scripts use exists in the installed PnP.PowerShell
- **simulation**: the real Install / Audit / Import / Uninstall scripts run end to end against an in-memory fake
  tenant (`tests/sim/`): fresh install, re-run, drift and repair, invite/uninvite, new person, SILO BREACH,
  wrong account, bad config, client import and uninstall
- PSScriptAnalyzer (errors) and parse checks

These tests do not replace a first run against a real tenant. Do the first install with `-WhatIf`, then for real,
then run the audit.
