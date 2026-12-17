# Apple VPP: MDM to DDM migration tool

A PowerShell 7 tool for a **staged** move of Intune Apple volume-purchased (VPP) apps from
MDM delivery to declarative device management (DDM) delivery. It finds and reports on every
Apple VPP app, creates the DDM connector, and changes app assignments in stages, with a
backup taken before every change.

It follows the same approach as [IntuneAppAssigner](https://github.com/ennnbeee/IntuneAppAssigner):
Microsoft Graph beta through `Invoke-MgGraphRequest`. It's built for one job, though: running the
MDM-to-DDM move for VPP apps.

## How DDM VPP apps work in Intune

From Microsoft Learn ([Manage Apple volume-purchased apps](https://learn.microsoft.com/intune/app-management/deployment/manage-vpp-apple)):

* The management type is a property of the **VPP (location) token**: **Management type = MDM or DDM**
  (Graph: `vppToken.appleDeviceAppDeliveryProtocolType` = `mobileDeviceManagement` / `declarativeDeviceManagement`).
* DDM app delivery needs **iOS/iPadOS 18 or later**. Earlier devices must stay on MDM.
* **You can't convert an existing token.** Re-uploading a token already in use loses existing
  Available assignments. Create a **new location** in Apple Business Manager for DDM, give it
  licences, and upload its token as a DDM token.
* Each app then appears twice in Intune: once per token, with the same bundle ID and a different app ID.
  This tool calls the DDM copy the app's **DDM twin**.
* **App configuration policies only apply to MDM-managed apps.** Apps that depend on them, such as
  Intune App SDK apps with `IntuneMAMUPN`, must stay on MDM.
* **Company Portal must itself be a DDM-managed app** before Available DDM apps show up in it.
* Available intent only supports user groups.

## Migration runbook

| Stage | What you do | Tool action |
|---|---|---|
| 0. Baseline | Report on every VPP app and device OS version | `-Action Report -IncludeDeviceReadiness` |
| 1. Connector | In ABM, create a new location for DDM and download its token. Upload it as a DDM token | `-Action NewDdmToken` |
| 2. Licences | In ABM, move or buy licences for the DDM location, then sync. DDM twins appear in Intune | `Sync-VddVppToken`, then `-Action Report` |
| 3. Company Portal | Assign Company Portal from the DDM token to your iOS users (do this in the admin center). The tool also learns the DDM assignment-settings shape from this assignment | admin center |
| 4. Pilot | DDM twin → pilot group; pilot group excluded from the MDM app | `-Action StagePilot` |
| 5. Widen | Add more groups to the pilot group, or stage further groups | `-Action StagePilot` |
| 6. Cutover | Copy every MDM assignment to the DDM twin, then remove the MDM assignments | `-Action Cutover` |
| 7. Licences | When Intune shows no installs from the MDM token, revoke and reclaim old-token licences | admin center / ABM |

Use the device report to make sure pilot and cutover groups only contain iOS/iPadOS 18+ devices.
An assignment filter on `osVersion` (passed with `-FilterId`) works well for this.

## Readiness categories (report)

| Readiness | Meaning |
|---|---|
| **Ready to move** | iOS/iPadOS app on an MDM token, DDM twin exists, no app config, every assignment setting carries over |
| **Review before moving** | Some assignment settings have no DDM equivalent (e.g. per-app VPN `vpnConfigurationId`, `isRemovable=false`, `preventAutoAppUpdate`, user licensing). Or Available assignments exist but Company Portal isn't DDM-managed yet. Or the app is assigned on both tokens with no exclusion (**CONFLICT**) |
| **Eligible - needs licences on DDM token** | Nothing blocks it, but no copy exists on a DDM token yet. Move licences in ABM and sync |
| **Blocked - stay on MDM** | An **assigned** iOS app configuration policy targets the app (flagged if it is Intune App SDK `IntuneMAMUPN` config) |
| **Out of scope - stay on MDM** | macOS VPP apps (DDM app delivery is documented for iOS/iPadOS only) |
| **Already DDM** | App is on a DDM token |

`MigrationState` shows the stage for each MDM app: `Not started`, `Staged (pilot)`, `Migrated`, or
`CONFLICT: assigned on both tokens without exclusion`.

Output files (written to `./reports`): `*-apps.csv`, `*-devices.csv`, `*.json` (full data),
and `*.html` (colour-coded summary).

## Usage

```powershell
# Prerequisite
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

# 0. Report (interactive sign-in, or reuses an existing Connect-MgGraph session)
./Invoke-AppleVppDdmMigration.ps1 -Action Report -IncludeDeviceReadiness

# 1. New DDM connector (a NEW location token from Apple Business Manager)
./Invoke-AppleVppDdmMigration.ps1 -Action NewDdmToken -TokenFilePath ./ddm-location.vpptoken `
    -TokenDisplayName 'ABM - DDM' -AppleId 'vpp-admin@contoso.com' -CountryOrRegion gb -GrantDataSharingConsent

# 4. Stage a pilot. Preview first with -WhatIf (prints the before/after assignment JSON)
./Invoke-AppleVppDdmMigration.ps1 -Action StagePilot -BundleId com.microsoft.Office.Outlook `
    -PilotGroupName 'iOS DDM Pilot' -Intent required -FilterId <iOS18-filter-id> -WhatIf
./Invoke-AppleVppDdmMigration.ps1 -Action StagePilot -BundleId com.microsoft.Office.Outlook `
    -PilotGroupName 'iOS DDM Pilot' -Intent required -FilterId <iOS18-filter-id>

# No -BundleId: choose apps from a grid (needs Microsoft.PowerShell.ConsoleGuiTools or Out-GridView)
./Invoke-AppleVppDdmMigration.ps1 -Action StagePilot -PilotGroupName 'iOS DDM Pilot'

# 6. Cutover
./Invoke-AppleVppDdmMigration.ps1 -Action Cutover -BundleId com.microsoft.Office.Outlook -WhatIf
./Invoke-AppleVppDdmMigration.ps1 -Action Cutover -BundleId com.microsoft.Office.Outlook

# Roll back any change
./Invoke-AppleVppDdmMigration.ps1 -Action Restore -BackupPath ./backups/VppDdmAssignments-Stage-Outlook-<timestamp>.json
```

App-only authentication: `-TenantId <id> -ClientId <appId> -ClientSecret (Read-Host -AsSecureString)`.

You can also import the module and call its functions directly
(`Import-Module ./AppleVppDdmMigrator.psm1`), for example
`New-VddStagePlan` / `New-VddCutoverPlan` to build plans without changing anything.

### Safety

* `StagePilot` and `Cutover` **skip** apps that are *Blocked* or *Review*, and apps with no DDM twin.
  `-Force` overrides the first two and also skips the confirmation prompt.
* Before every change, both apps' current assignments are saved to `./backups/*.json`.
  `-Action Restore` puts them back.
* The **DDM twin is updated before the MDM app**, so targeted users are never without an assignment.
* Assignments are written the way IntuneAppAssigner writes VPP assignments: existing assignments
  are deleted, then the full list is posted to `/assign`. Removing a VPP assignment doesn't
  uninstall the app or reclaim its licence.
* `-WhatIf` makes no changes in Graph.

### What staging changes

* **DDM twin:** the pilot group is added with the chosen intent (and optional filter). Settings
  are copied from the MDM app's assignment for that intent, where DDM supports them.
* **MDM app:** an **exclusion** of the pilot group is added for every Required/Available intent
  it uses, so pilot devices are targeted from one token only. Uninstall assignments stay as they are.
* **Cutover** copies includes, exclusions and Uninstall assignments, but leaves out the pilot
  exclusions (groups the DDM twin already includes). It then empties the MDM app, unless you use
  `-KeepMdmAssignments`.

## Graph permissions

`DeviceManagementApps.ReadWrite.All`, `DeviceManagementServiceConfig.ReadWrite.All` (token create/sync),
`DeviceManagementManagedDevices.Read.All` (device report), `Group.Read.All`.

## Assumptions to check in a test tenant first

* **DDM assignment settings type.** Microsoft hasn't published a separate settings type for
  DDM VPP assignments. The DDM LOB type is `iosDdmLobAppAssignmentSettings`. So the tool **learns**
  the type and its properties from an existing DDM app assignment in your tenant (stage 3,
  Company Portal). Without that, it falls back to `iosVppAppAssignmentSettings` (licensing and
  iCloud backup only) and marks any other settings as *unverified*.
* **Apps already installed on a device.** Microsoft doesn't document what happens on a device
  when an installed app moves from the MDM-token copy to the DDM-token copy (management
  handover, prompts, licence use). Pilot on a few devices first. Check app install status and
  licence counts on both tokens.
* **Licences.** While both tokens hold licences for a device, it may use one from each. Check
  `DdmTwinFreeLicences` in the report, and reclaim old-token licences after cutover.
* Group-membership counts aren't checked against licence counts. Paid apps with fixed licence
  counts need enough licences on the DDM location.

## Tests

```powershell
Invoke-Pester ./tests -Output Detailed
```

The Pester tests replace Graph with mocks. They cover the assessment rules, settings translation,
stage and cutover plans, migration-state detection, paging, assignment writes, `-WhatIf`,
DDM token creation, backup, and report export.
