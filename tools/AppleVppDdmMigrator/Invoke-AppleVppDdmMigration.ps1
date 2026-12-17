#Requires -Version 7
<#
.SYNOPSIS
    Staged migration of Intune Apple VPP apps from MDM to DDM delivery.

.DESCRIPTION
    Actions:
      Report       Find every Apple VPP app and report its management type (MDM/DDM),
                   whether it can move to DDM now, needs review, needs licences on
                   the DDM token, or must stay on MDM (app configuration policies).
      NewDdmToken  Upload a new location token as a DDM-managed Apple VPP connector.
      StagePilot   Assign the DDM copy of each selected app to a pilot group and
                   exclude that group from the MDM copy's assignments.
      Cutover      Copy all MDM assignments to the DDM copy and remove them from
                   the MDM copy.
      Restore      Put assignments back from a backup file.

    Every change backs up both apps' assignments first. Use -WhatIf to preview.

.EXAMPLE
    ./Invoke-AppleVppDdmMigration.ps1 -Action Report -IncludeDeviceReadiness

.EXAMPLE
    ./Invoke-AppleVppDdmMigration.ps1 -Action NewDdmToken -TokenFilePath ./ddm.vpptoken `
        -TokenDisplayName 'ABM - DDM' -AppleId 'vpp@contoso.appleid.com' -CountryOrRegion gb -GrantDataSharingConsent

.EXAMPLE
    ./Invoke-AppleVppDdmMigration.ps1 -Action StagePilot -BundleId com.microsoft.Office.Outlook `
        -PilotGroupName 'DDM Pilot - iOS' -Intent required -WhatIf

.EXAMPLE
    ./Invoke-AppleVppDdmMigration.ps1 -Action Cutover -BundleId com.microsoft.skype.teams

.EXAMPLE
    ./Invoke-AppleVppDdmMigration.ps1 -Action Restore -BackupPath ./backups/VppDdmAssignments-Stage-Outlook-20261217-101500.json
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Report')]
param(
    [Parameter(Mandatory)]
    [ValidateSet('Report', 'NewDdmToken', 'StagePilot', 'Cutover', 'Restore')]
    [string]$Action,

    # Authentication: omit all three to reuse an existing Connect-MgGraph session or sign in interactively.
    [string]$TenantId,
    [string]$ClientId,
    [securestring]$ClientSecret,

    # Report
    [string]$OutputFolder = (Join-Path (Get-Location) 'reports'),
    [switch]$IncludeDeviceReadiness,

    # NewDdmToken
    [string]$TokenFilePath,
    [string]$TokenDisplayName,
    [string]$AppleId,
    [string]$CountryOrRegion,
    [ValidateSet('business', 'education')][string]$AccountType = 'business',
    [bool]$AutomaticallyUpdateApps = $true,
    [switch]$GrantDataSharingConsent,

    # StagePilot / Cutover
    [string[]]$BundleId,
    [string]$PilotGroupId,
    [string]$PilotGroupName,
    [ValidateSet('required', 'available')][string]$Intent = 'required',
    [string]$FilterId,
    [ValidateSet('include', 'exclude')][string]$FilterMode = 'include',
    [switch]$KeepMdmAssignments,
    [switch]$Force,
    [string]$BackupFolder = (Join-Path (Get-Location) 'backups'),

    # Restore
    [string]$BackupPath
)

$ErrorActionPreference = 'Stop'

# Module functions don't inherit -WhatIf/-Confirm from this script, so forward them explicitly.
$shouldProcessArgs = @{ WhatIf = [bool]$WhatIfPreference }
if ($Force -or ($PSBoundParameters.ContainsKey('Confirm') -and -not $PSBoundParameters['Confirm'])) { $shouldProcessArgs.Confirm = $false }
Import-Module (Join-Path $PSScriptRoot 'AppleVppDdmMigrator.psm1') -Force

#region Connect
$scopes = @(
    'DeviceManagementApps.ReadWrite.All',
    'DeviceManagementServiceConfig.ReadWrite.All',
    'DeviceManagementManagedDevices.Read.All',
    'Group.Read.All'
)
if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    throw 'Microsoft.Graph.Authentication is required: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
}
Import-Module Microsoft.Graph.Authentication
$context = Get-MgContext
if ($ClientId) {
    if (-not $TenantId -or -not $ClientSecret) { throw '-ClientId needs -TenantId and -ClientSecret.' }
    $cred = [pscredential]::new($ClientId, $ClientSecret)
    Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $cred -NoWelcome
}
elseif (-not $context -or ($TenantId -and $context.TenantId -ne $TenantId)) {
    $connect = @{ Scopes = $scopes; NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect
}
$context = Get-MgContext
Write-Host "Connected to tenant $($context.TenantId) as $($context.Account ?? $context.AppName)" -ForegroundColor Cyan
#endregion

function Resolve-PilotGroup {
    if ($PilotGroupId) { return $PilotGroupId }
    if (-not $PilotGroupName) { throw 'StagePilot needs -PilotGroupId or -PilotGroupName.' }
    $name = $PilotGroupName.Replace("'", "''")
    $groups = @(Invoke-VddGraphRequest -All -Uri "groups?`$filter=displayName eq '$name'&`$select=id,displayName")
    if ($groups.Count -ne 1) { throw "Expected exactly one group named '$PilotGroupName', found $($groups.Count)." }
    return $groups[0].id
}

function Select-MigrationApp {
    param($Assessment, $AppsById)
    $candidates = @($Assessment | Where-Object { $_.ManagementType -eq 'MDM' -and $_.Platform -eq 'iOS/iPadOS' })
    if ($BundleId) {
        $candidates = @($candidates | Where-Object { $_.BundleId -in $BundleId })
        $missing = @($BundleId | Where-Object { $_ -notin $candidates.BundleId })
        foreach ($m in $missing) { Write-Warning "No MDM-managed iOS/iPadOS VPP app found with bundle id '$m'." }
    }
    else {
        $picker = Get-Command Out-ConsoleGridView -ErrorAction SilentlyContinue
        if (-not $picker) { $picker = Get-Command Out-GridView -ErrorAction SilentlyContinue }
        if (-not $picker) { throw 'Specify -BundleId (no Out-ConsoleGridView/Out-GridView available for interactive selection).' }
        $candidates = @($candidates | Select-Object AppName, BundleId, TokenName, Readiness, MigrationState, Assignments, DdmTwinToken, AppId, DdmTwinAppId |
                & $picker -Title 'Select apps to migrate' -OutputMode Multiple)
        $candidates = @($Assessment | Where-Object { $_.AppId -in $candidates.AppId })
    }

    foreach ($row in $candidates) {
        if (-not $row.DdmTwinAppId) {
            Write-Warning "$($row.AppName): no copy of this app on a DDM token yet. Move licences to the DDM location in Apple Business Manager and sync the token."
            continue
        }
        if ($row.Readiness -like 'Blocked*' -and -not $Force) {
            Write-Warning "$($row.AppName): skipped - $($row.Blockers). Use -Force to override."
            continue
        }
        if ($row.Readiness -like 'Review*' -and -not $Force) {
            Write-Warning "$($row.AppName): skipped - review needed: $($row.ReviewItems). Use -Force to proceed."
            continue
        }
        [pscustomobject]@{ Row = $row; MdmApp = $AppsById[$row.AppId]; DdmApp = $AppsById[$row.DdmTwinAppId] }
    }
}

switch ($Action) {
    'Report' {
        $report = Get-VddMigrationReport -IncludeDeviceReadiness:$IncludeDeviceReadiness
        $report.Prerequisites | Format-List | Out-String -Width 250 | Write-Host
        $report.Apps | Group-Object Readiness | Select-Object Count, Name | Format-Table -AutoSize | Out-String -Width 250 | Write-Host
        $report.Apps | Sort-Object Readiness, AppName | Format-Table AppName, TokenName, ManagementType, Readiness, MigrationState -AutoSize | Out-String -Width 250 | Write-Host
        Export-VddMigrationReport -Report $report -OutputFolder $OutputFolder | ForEach-Object { Write-Host "Wrote $($_.FullName)" -ForegroundColor Green }
    }

    'NewDdmToken' {
        foreach ($p in 'TokenFilePath', 'TokenDisplayName', 'AppleId', 'CountryOrRegion') {
            if (-not $PSBoundParameters.ContainsKey($p)) { throw "NewDdmToken needs -$p." }
        }
        Write-Warning 'Use a NEW location token from Apple Business Manager. Re-uploading a token already used for MDM loses existing Available assignments.'
        New-VddDdmVppToken -TokenFilePath $TokenFilePath -DisplayName $TokenDisplayName -AppleId $AppleId -CountryOrRegion $CountryOrRegion `
            -AccountType $AccountType -AutomaticallyUpdateApps $AutomaticallyUpdateApps -GrantDataSharingConsent:$GrantDataSharingConsent `
            @shouldProcessArgs
    }

    { $_ -in 'StagePilot', 'Cutover' } {
        $tokens = @(Get-VddVppToken)
        if (-not ($tokens | Where-Object ManagementType -EQ 'DDM')) { throw 'No DDM VPP token found. Run -Action NewDdmToken first.' }
        $apps = @(Get-VddVppApp)
        $configs = @(Get-VddIosAppConfiguration)
        $appsById = @{}; foreach ($a in $apps) { $appsById[[string]$a.id] = $a }
        $assessment = @(New-VddMigrationAssessment -Tokens $tokens -Apps $apps -AppConfigurations $configs)
        $ddmTokenIds = @($tokens | Where-Object ManagementType -EQ 'DDM' | ForEach-Object { [string]$_.id })
        $template = Get-VddDdmSettingsTemplate -DdmApps @($apps | Where-Object { [string]$_.vppTokenId -in $ddmTokenIds })
        if (-not $template) {
            Write-Warning ('No existing DDM app assignment found to learn DDM assignment settings from. ' +
                'Assign one DDM app (e.g. Company Portal) in the admin center first, or settings other than licensing/backup will not be carried.')
        }
        $pilot = if ($Action -eq 'StagePilot') { Resolve-PilotGroup } else { $null }

        $selected = @(Select-MigrationApp -Assessment $assessment -AppsById $appsById)
        if ($selected.Count -eq 0) { Write-Warning 'Nothing to do.'; return }

        $results = foreach ($s in $selected) {
            $plan = if ($Action -eq 'StagePilot') {
                New-VddStagePlan -MdmApp $s.MdmApp -DdmApp $s.DdmApp -PilotGroupId $pilot -Intent $Intent -FilterId $FilterId -FilterMode $FilterMode -SettingsTemplate $template
            }
            else {
                New-VddCutoverPlan -MdmApp $s.MdmApp -DdmApp $s.DdmApp -SettingsTemplate $template -KeepMdmAssignments:$KeepMdmAssignments
            }
            if ($WhatIfPreference) {
                Write-Host "`n=== $($plan.Mode): $($plan.AppName) ===" -ForegroundColor Cyan
                foreach ($w in $plan.Warnings) { Write-Warning $w }
                Write-Host 'DDM app assignments after change:'; ConvertTo-Json -InputObject @($plan.DdmAssignments) -Depth 10 | Write-Host
                Write-Host 'MDM app assignments after change:'; ConvertTo-Json -InputObject @($plan.MdmAssignments) -Depth 10 | Write-Host
                continue
            }
            Invoke-VddMigrationPlan -Plan $plan -BackupFolder $BackupFolder @shouldProcessArgs
        }
        $results | Format-Table -AutoSize | Out-String -Width 250 | Write-Host
    }

    'Restore' {
        if (-not $BackupPath) { throw 'Restore needs -BackupPath.' }
        Restore-VddAppAssignment -BackupPath $BackupPath @shouldProcessArgs
    }
}
