#Requires -Version 7
<#
.SYNOPSIS
    Find, report on and change Intune Apple VPP app assignments to support a
    staged migration from MDM-delivered VPP apps to DDM-delivered VPP apps.

.DESCRIPTION
    In Intune, the management type (MDM or DDM) of a volume-purchased app is set
    on the Apple VPP (location) token: vppToken.appleDeviceAppDeliveryProtocolType.
    An existing token can't be switched to DDM. Instead you upload a NEW location
    token with Management type = DDM, move licences to that location in Apple
    Business Manager, and the same app then appears a second time in Intune
    under the DDM token (same bundleId, different app id).

    This module:
      * reports every Apple VPP app, which token and management type it uses,
        whether it has a DDM "twin", and whether it can move now, needs
        review, or must stay on MDM (for example because an app configuration
        policy targets it);
      * creates the DDM connector (VPP token) and syncs it;
      * stages a pilot: assigns the DDM twin to a pilot group and excludes that
        group from the MDM app's assignments;
      * cuts over: copies all MDM assignments to the DDM twin and removes them
        from the MDM app;
      * backs up assignments before every change and can restore them.

    All Graph calls go through Invoke-MgGraphRequest (Microsoft.Graph.Authentication).
#>

Set-StrictMode -Version Latest

$script:GraphBase = 'https://graph.microsoft.com/beta'
$script:DdmProtocol = 'declarativeDeviceManagement'
$script:CompanyPortalBundleId = 'com.microsoft.CompanyPortal'
$script:UnlimitedLicenceCount = 2147483647
$script:DdmMinimumIosVersion = [version]'18.0'

#region Helpers

function Get-VddProperty {
    <# Safe property read for PSCustomObject / hashtable under StrictMode. #>
    param($InputObject, [string]$Name, $Default = $null)
    if ($null -eq $InputObject) { return $Default }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $Default
    }
    $prop = $InputObject.PSObject.Properties[$Name]
    if ($null -ne $prop) { return $prop.Value }
    return $Default
}

function Invoke-VddGraphRequest {
    <#
    .SYNOPSIS
        Wrapper around Invoke-MgGraphRequest that follows @odata.nextLink.
    .PARAMETER Uri
        Relative (to /beta) or absolute Graph URI.
    .PARAMETER All
        Follow paging and return the combined 'value' collection.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Uri,
        [ValidateSet('GET', 'POST', 'PATCH', 'DELETE')][string]$Method = 'GET',
        $Body,
        [hashtable]$Headers,
        [switch]$All
    )

    if ($Uri -notmatch '^https://') {
        $Uri = "$script:GraphBase/$($Uri.TrimStart('/'))"
    }

    $params = @{ Uri = $Uri; Method = $Method; OutputType = 'PSObject'; ErrorAction = 'Stop' }
    if ($Headers) { $params.Headers = $Headers }
    if ($null -ne $Body) {
        $params.Body = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 20 }
        $params.ContentType = 'application/json'
    }

    if (-not $All) {
        return Invoke-MgGraphRequest @params
    }

    $results = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        $params.Uri = $next
        $page = Invoke-MgGraphRequest @params
        foreach ($item in @(Get-VddProperty $page 'value' @())) { $results.Add($item) }
        $next = Get-VddProperty $page '@odata.nextLink'
    }
    # Unrolled on purpose so callers can pipe items; wrap calls in @() for arrays.
    return $results.ToArray()
}

function Invoke-VddGraphBatchGet {
    <#
    .SYNOPSIS
        Runs many GET requests through /$batch (20 per call). Returns a hashtable
        keyed by the supplied request id holding the response body.
    .PARAMETER Requests
        Array of @{ id = '<key>'; url = '<relative url>' }.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Requests)

    $responses = @{}
    for ($i = 0; $i -lt $Requests.Count; $i += 20) {
        $chunk = $Requests[$i..([Math]::Min($i + 19, $Requests.Count - 1))]
        $batchBody = @{
            requests = @($chunk | ForEach-Object { @{ id = $_.id; method = 'GET'; url = $_.url } })
        }
        $result = Invoke-VddGraphRequest -Uri '$batch' -Method POST -Body $batchBody
        foreach ($r in @(Get-VddProperty $result 'responses' @())) {
            $status = [int](Get-VddProperty $r 'status' 0)
            if ($status -ge 200 -and $status -lt 300) {
                $responses[[string]$r.id] = Get-VddProperty $r 'body'
            }
            else {
                Write-Warning "Batch request '$($r.id)' failed with status $status."
                $responses[[string]$r.id] = $null
            }
        }
    }
    return $responses
}

function Get-VddTargetKey {
    <# Stable identity for an assignment target: type + groupId. #>
    param($Target)
    $type = [string](Get-VddProperty $Target '@odata.type' '')
    $group = [string](Get-VddProperty $Target 'groupId' '')
    return "$($type.ToLowerInvariant())|$($group.ToLowerInvariant())"
}

function Test-VddExclusionTarget {
    param($Target)
    return ([string](Get-VddProperty $Target '@odata.type' '')) -eq '#microsoft.graph.exclusionGroupAssignmentTarget'
}

function Get-VddAssignmentKey {
    param($Assignment)
    $intent = ([string](Get-VddProperty $Assignment 'intent' '')).ToLowerInvariant()
    return "$intent|$(Get-VddTargetKey (Get-VddProperty $Assignment 'target'))"
}

function ConvertTo-VddAssignmentBody {
    <#
    .SYNOPSIS
        Strips read-only properties so an assignment can be posted back to Graph.
    #>
    param([Parameter(Mandatory)]$Assignment)

    $target = Get-VddProperty $Assignment 'target'
    $newTarget = [ordered]@{ '@odata.type' = Get-VddProperty $target '@odata.type' }
    foreach ($name in 'groupId', 'deviceAndAppManagementAssignmentFilterId', 'deviceAndAppManagementAssignmentFilterType') {
        $value = Get-VddProperty $target $name
        if ($null -ne $value -and -not ($name -eq 'deviceAndAppManagementAssignmentFilterType' -and $value -eq 'none')) {
            $newTarget[$name] = $value
        }
    }

    $body = [ordered]@{
        '@odata.type' = '#microsoft.graph.mobileAppAssignment'
        intent        = Get-VddProperty $Assignment 'intent'
        target        = $newTarget
    }
    $settings = Get-VddProperty $Assignment 'settings'
    if ($null -ne $settings) {
        $copy = [ordered]@{}
        if ($settings -is [System.Collections.IDictionary]) {
            foreach ($k in $settings.Keys) { $copy[$k] = $settings[$k] }
        }
        else {
            foreach ($p in $settings.PSObject.Properties) { $copy[$p.Name] = $p.Value }
        }
        $body.settings = $copy
    }
    return [pscustomobject]$body
}

#endregion Helpers

#region Data collection

function Get-VddVppToken {
    <#
    .SYNOPSIS
        Returns all Apple VPP tokens with a computed ManagementType (MDM/DDM).
    #>
    [CmdletBinding()]
    param()
    $tokens = @(Invoke-VddGraphRequest -Uri 'deviceAppManagement/vppTokens' -All)
    foreach ($t in $tokens) {
        $protocol = [string](Get-VddProperty $t 'appleDeviceAppDeliveryProtocolType' 'default')
        $t | Add-Member -NotePropertyName ManagementType -NotePropertyValue $(if ($protocol -eq $script:DdmProtocol) { 'DDM' } else { 'MDM' }) -Force
        $t
    }
}

function Get-VddVppApp {
    <#
    .SYNOPSIS
        Returns all iOS/iPadOS and macOS VPP apps, each with an 'assignments' array.
    #>
    [CmdletBinding()]
    param()
    $filter = "isof('microsoft.graph.iosVppApp') or isof('microsoft.graph.macOsVppApp')"
    $apps = @(Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps?`$filter=$([uri]::EscapeDataString($filter))" -All)
    if ($apps.Count -eq 0) { return @() }

    $requests = @($apps | ForEach-Object { @{ id = $_.id; url = "/deviceAppManagement/mobileApps/$($_.id)/assignments" } })
    $assignments = Invoke-VddGraphBatchGet -Requests $requests
    foreach ($app in $apps) {
        $a = $assignments[[string]$app.id]
        $app | Add-Member -NotePropertyName assignments -NotePropertyValue @(Get-VddProperty $a 'value' @()) -Force
        $app
    }
}

function Get-VddIosAppConfiguration {
    <#
    .SYNOPSIS
        Returns managed-device app configuration policies for iOS/iPadOS, with assignments.
    #>
    [CmdletBinding()]
    param()
    $configs = @(Invoke-VddGraphRequest -Uri 'deviceAppManagement/mobileAppConfigurations' -All)
    $configs = @($configs | Where-Object { (Get-VddProperty $_ '@odata.type') -eq '#microsoft.graph.iosMobileAppConfiguration' })
    if ($configs.Count -eq 0) { return @() }

    $requests = @($configs | ForEach-Object { @{ id = $_.id; url = "/deviceAppManagement/mobileAppConfigurations/$($_.id)/assignments" } })
    $assignments = Invoke-VddGraphBatchGet -Requests $requests
    foreach ($c in $configs) {
        $c | Add-Member -NotePropertyName assignments -NotePropertyValue @(Get-VddProperty $assignments[[string]$c.id] 'value' @()) -Force
        $c
    }
}

function Get-VddDeviceReadiness {
    <#
    .SYNOPSIS
        Summarises Intune-managed iOS/iPadOS devices by whether they meet the
        DDM app minimum OS version (iOS/iPadOS 18).
    #>
    [CmdletBinding()]
    param()
    $filter = "operatingSystem eq 'iOS' or operatingSystem eq 'iPadOS'"
    $devices = @(Invoke-VddGraphRequest -All -Uri ("deviceManagement/managedDevices?`$filter=$([uri]::EscapeDataString($filter))" +
            '&$select=id,deviceName,operatingSystem,osVersion,managedDeviceOwnerType,userPrincipalName'))

    $rows = foreach ($d in $devices) {
        $ver = $null
        $verText = ([string](Get-VddProperty $d 'osVersion' '')) -replace '^(\d+)$', '$1.0'
        [void][version]::TryParse($verText, [ref]$ver)
        [pscustomobject]@{
            DeviceName        = Get-VddProperty $d 'deviceName'
            UserPrincipalName = Get-VddProperty $d 'userPrincipalName'
            OperatingSystem   = Get-VddProperty $d 'operatingSystem'
            OsVersion         = Get-VddProperty $d 'osVersion'
            Ownership         = Get-VddProperty $d 'managedDeviceOwnerType'
            DdmAppCapable     = ($null -ne $ver -and $ver -ge $script:DdmMinimumIosVersion)
        }
    }
    return @($rows)
}

function Resolve-VddGroupName {
    <#
    .SYNOPSIS
        Resolves group ids to display names using directoryObjects/getByIds.
    #>
    [CmdletBinding()]
    param([string[]]$GroupId)
    $map = @{}
    $ids = @($GroupId | Where-Object { $_ } | Sort-Object -Unique)
    for ($i = 0; $i -lt $ids.Count; $i += 1000) {
        $chunk = $ids[$i..([Math]::Min($i + 999, $ids.Count - 1))]
        $result = Invoke-VddGraphRequest -Uri 'directoryObjects/getByIds' -Method POST -Body @{ ids = @($chunk); types = @('group') }
        foreach ($g in @(Get-VddProperty $result 'value' @())) { $map[[string]$g.id] = $g.displayName }
    }
    return $map
}

#endregion Data collection

#region Assessment

function Get-VddDdmSettingsTemplate {
    <#
    .SYNOPSIS
        Learns the assignment-settings shape Intune uses for DDM VPP apps from an
        existing DDM app assignment in the tenant. Returns $null if none exist yet.
    .DESCRIPTION
        Microsoft hasn't published a separate settings type for DDM VPP app
        assignments, so the tool doesn't hard-code one. Create one DDM assignment in
        the admin center (for example, Company Portal on the DDM token to a test
        group) and the tool copies its @odata.type and property names.
    #>
    param([object[]]$DdmApps)
    foreach ($app in @($DdmApps)) {
        foreach ($a in @(Get-VddProperty $app 'assignments' @())) {
            $s = Get-VddProperty $a 'settings'
            if ($null -ne $s -and (Get-VddProperty $s '@odata.type')) {
                $names = if ($s -is [System.Collections.IDictionary]) { @($s.Keys) } else { @($s.PSObject.Properties.Name) }
                return [pscustomobject]@{
                    ODataType     = Get-VddProperty $s '@odata.type'
                    PropertyNames = @($names | Where-Object { $_ -ne '@odata.type' })
                    SourceAppId   = $app.id
                }
            }
        }
    }
    return $null
}

function Get-VddMeaningfulMdmSetting {
    <#
    .SYNOPSIS
        Returns the MDM assignment settings that change behaviour (non-default),
        as name/value pairs, so we can check they survive the move to DDM.
    #>
    param($Settings)
    $out = [ordered]@{}
    if ($null -eq $Settings) { return $out }
    $checks = [ordered]@{
        useDeviceLicensing       = { param($v) $v -eq $false }
        vpnConfigurationId       = { param($v) -not [string]::IsNullOrEmpty($v) }
        isRemovable              = { param($v) $v -eq $false }
        uninstallOnDeviceRemoval = { param($v) $v -eq $true }
        preventAutoAppUpdate     = { param($v) $v -eq $true }
        preventManagedAppBackup  = { param($v) $v -eq $true }
    }
    foreach ($name in $checks.Keys) {
        $value = Get-VddProperty $Settings $name
        if ($null -ne $value -and (& $checks[$name] $value)) { $out[$name] = $value }
    }
    return $out
}

function ConvertTo-VddDdmAssignmentSetting {
    <#
    .SYNOPSIS
        Translates MDM VPP assignment settings into DDM settings.
    .OUTPUTS
        @{ Settings = <ordered dictionary or $null>; Dropped = <string[]> }
    #>
    param($MdmSettings, $Template)

    $dropped = [System.Collections.Generic.List[string]]::new()
    $meaningful = Get-VddMeaningfulMdmSetting $MdmSettings

    if ($null -eq $Template) {
        # No DDM example in the tenant yet: keep the VPP settings type, carry
        # licensing + backup settings, and report the rest as unverified.
        $settings = [ordered]@{
            '@odata.type'      = '#microsoft.graph.iosVppAppAssignmentSettings'
            useDeviceLicensing = [bool](Get-VddProperty $MdmSettings 'useDeviceLicensing' $true)
        }
        foreach ($name in $meaningful.Keys) {
            if ($name -eq 'useDeviceLicensing') {
                $dropped.Add('useDeviceLicensing=False (carried, but user licensing is unverified for DDM - no DDM assignment template in tenant)')
                continue
            }
            if ($name -eq 'preventManagedAppBackup') { $settings[$name] = $meaningful[$name]; continue }
            $dropped.Add("$name=$($meaningful[$name]) (unverified for DDM - no DDM assignment template in tenant)")
        }
        return @{ Settings = $settings; Dropped = $dropped.ToArray() }
    }

    $settings = [ordered]@{ '@odata.type' = $Template.ODataType }
    if ($null -ne $MdmSettings) {
        $names = if ($MdmSettings -is [System.Collections.IDictionary]) { @($MdmSettings.Keys) } else { @($MdmSettings.PSObject.Properties.Name) }
        foreach ($name in $names) {
            if ($name -eq '@odata.type') { continue }
            if ($name -in $Template.PropertyNames) { $settings[$name] = Get-VddProperty $MdmSettings $name }
        }
    }
    if ('useDeviceLicensing' -in $Template.PropertyNames -and -not $settings.Contains('useDeviceLicensing')) {
        $settings['useDeviceLicensing'] = $true
    }
    foreach ($name in $meaningful.Keys) {
        if ($name -notin $Template.PropertyNames) { $dropped.Add("$name=$($meaningful[$name]) (no DDM equivalent)") }
    }
    return @{ Settings = $settings; Dropped = $dropped.ToArray() }
}

function Get-VddAppPlatform {
    param($App)
    switch ([string](Get-VddProperty $App '@odata.type')) {
        '#microsoft.graph.iosVppApp' { 'iOS/iPadOS' }
        '#microsoft.graph.macOsVppApp' { 'macOS' }
        default { 'Other' }
    }
}

function Format-VddAssignmentSummary {
    param([object[]]$Assignments, [hashtable]$GroupNames = @{})
    $parts = foreach ($a in @($Assignments)) {
        $t = Get-VddProperty $a 'target'
        $type = [string](Get-VddProperty $t '@odata.type')
        $name = switch ($type) {
            '#microsoft.graph.allLicensedUsersAssignmentTarget' { 'All users' }
            '#microsoft.graph.allDevicesAssignmentTarget' { 'All devices' }
            default {
                $gid = [string](Get-VddProperty $t 'groupId')
                $n = if ($GroupNames.ContainsKey($gid)) { $GroupNames[$gid] } else { $gid }
                if (Test-VddExclusionTarget $t) { "EXCLUDE $n" } else { $n }
            }
        }
        $filterType = Get-VddProperty $t 'deviceAndAppManagementAssignmentFilterType'
        $filter = if ($filterType -and $filterType -ne 'none') { " [filter:$filterType]" } else { '' }
        $lic = ''
        $s = Get-VddProperty $a 'settings'
        if ($null -ne $s -and $null -ne (Get-VddProperty $s 'useDeviceLicensing')) {
            $lic = if (Get-VddProperty $s 'useDeviceLicensing') { ' (device lic)' } else { ' (user lic)' }
        }
        "$(Get-VddProperty $a 'intent'): $name$filter$lic"
    }
    return ($parts -join '; ')
}

function Get-VddMigrationState {
    <#
    .SYNOPSIS
        Works out where an MDM app / DDM twin pair is in the migration.
    #>
    param($MdmApp, $DdmApp)
    $mdmAssign = @(Get-VddProperty $MdmApp 'assignments' @())
    $ddmAssign = @(Get-VddProperty $DdmApp 'assignments' @())
    $mdmIncludes = @($mdmAssign | Where-Object { -not (Test-VddExclusionTarget $_.target) -and $_.intent -ne 'uninstall' })
    $ddmIncludes = @($ddmAssign | Where-Object { -not (Test-VddExclusionTarget $_.target) -and $_.intent -ne 'uninstall' })
    $mdmExcludedGroups = @($mdmAssign | Where-Object { Test-VddExclusionTarget $_.target } | ForEach-Object { [string]$_.target.groupId })

    if ($null -eq $DdmApp) { return 'Not started (no DDM twin)' }
    if ($ddmIncludes.Count -eq 0) { return 'Not started' }
    if ($mdmIncludes.Count -eq 0) { return 'Migrated' }

    $unexcludedOverlap = @($ddmIncludes | Where-Object {
            $gid = [string](Get-VddProperty $_.target 'groupId')
            -not $gid -or $gid -notin $mdmExcludedGroups
        })
    if ($unexcludedOverlap.Count -gt 0) { return 'CONFLICT: assigned on both tokens without exclusion' }
    return 'Staged (pilot)'
}

function New-VddMigrationAssessment {
    <#
    .SYNOPSIS
        Pure assessment function: classifies every VPP app. No Graph calls.
    .PARAMETER Tokens
        Output of Get-VddVppToken.
    .PARAMETER Apps
        Output of Get-VddVppApp.
    .PARAMETER AppConfigurations
        Output of Get-VddIosAppConfiguration.
    .PARAMETER GroupNames
        Optional map of group id -> display name.
    #>
    [CmdletBinding()]
    param(
        [object[]]$Tokens = @(),
        [object[]]$Apps = @(),
        [object[]]$AppConfigurations = @(),
        [hashtable]$GroupNames = @{}
    )

    $tokenById = @{}
    foreach ($t in $Tokens) { $tokenById[[string]$t.id] = $t }
    $isDdmApp = {
        param($app)
        $tok = $tokenById[[string](Get-VddProperty $app 'vppTokenId')]
        $null -ne $tok -and $tok.ManagementType -eq 'DDM'
    }

    $ddmApps = @($Apps | Where-Object { & $isDdmApp $_ })
    $template = Get-VddDdmSettingsTemplate -DdmApps $ddmApps

    $ddmByBundle = @{}
    foreach ($d in $ddmApps) {
        $key = "$(Get-VddAppPlatform $d)|$(([string](Get-VddProperty $d 'bundleId')).ToLowerInvariant())"
        if (-not $ddmByBundle.ContainsKey($key)) { $ddmByBundle[$key] = $d }
    }

    $cpDdm = @($ddmApps | Where-Object { (Get-VddProperty $_ 'bundleId') -eq $script:CompanyPortalBundleId })
    $companyPortalReady = $cpDdm.Count -gt 0 -and @($cpDdm | Where-Object { @(Get-VddProperty $_ 'assignments' @()).Count -gt 0 }).Count -gt 0

    $configsByApp = @{}
    foreach ($c in $AppConfigurations) {
        foreach ($appId in @(Get-VddProperty $c 'targetedMobileApps' @())) {
            if (-not $configsByApp.ContainsKey([string]$appId)) { $configsByApp[[string]$appId] = [System.Collections.Generic.List[object]]::new() }
            $configsByApp[[string]$appId].Add($c)
        }
    }

    foreach ($app in $Apps) {
        $platform = Get-VddAppPlatform $app
        $token = $tokenById[[string](Get-VddProperty $app 'vppTokenId')]
        $mgmt = if (& $isDdmApp $app) { 'DDM' } else { 'MDM' }
        $assignments = @(Get-VddProperty $app 'assignments' @())
        $blockers = [System.Collections.Generic.List[string]]::new()
        $review = [System.Collections.Generic.List[string]]::new()
        $info = [System.Collections.Generic.List[string]]::new()
        $twin = $null

        $configs = @(if ($configsByApp.ContainsKey([string]$app.id)) { $configsByApp[[string]$app.id] })
        $configNames = @($configs | ForEach-Object {
                $assigned = @(Get-VddProperty $_ 'assignments' @()).Count -gt 0
                "$($_.displayName)$(if (-not $assigned) { ' (unassigned)' })"
            })

        if ($mgmt -eq 'DDM') {
            $readiness = 'Already DDM'
            if ($configs.Count -gt 0) { $blockers.Add('App configuration policy targets a DDM app - app config only applies to MDM-managed apps') }
        }
        elseif ($platform -ne 'iOS/iPadOS') {
            $readiness = 'Out of scope - stay on MDM'
            $info.Add('DDM app management in Intune is documented for iOS/iPadOS 18+ only')
        }
        else {
            $twin = $ddmByBundle["$platform|$(([string](Get-VddProperty $app 'bundleId')).ToLowerInvariant())"]

            foreach ($c in $configs) {
                $assigned = @(Get-VddProperty $c 'assignments' @()).Count -gt 0
                $keys = @(Get-VddProperty $c 'settings' @() | ForEach-Object { Get-VddProperty $_ 'appConfigKey' })
                $sdkHint = if ($keys | Where-Object { "$_".Trim() -eq 'IntuneMAMUPN' }) { ' (IntuneMAMUPN - Intune App SDK app)' } else { '' }
                if ($assigned) {
                    $blockers.Add("Assigned app configuration policy '$($c.displayName)'$sdkHint")
                }
                else {
                    $info.Add("Unassigned app configuration policy '$($c.displayName)'$sdkHint - delete or keep app on MDM")
                }
            }

            $includes = @($assignments | Where-Object { -not (Test-VddExclusionTarget $_.target) })
            foreach ($a in $includes) {
                $conv = ConvertTo-VddDdmAssignmentSetting -MdmSettings (Get-VddProperty $a 'settings') -Template $template
                foreach ($d in $conv.Dropped) { $review.Add("$($a.intent): $d") }
                if ($a.intent -eq 'available' -and -not $companyPortalReady) {
                    $review.Add('Available assignment: Company Portal must be a DDM-managed (and assigned) app before DDM Available apps show in Company Portal')
                }
            }

            if ($blockers.Count -gt 0) { $readiness = 'Blocked - stay on MDM' }
            elseif ($null -eq $twin) { $readiness = 'Eligible - needs licences on DDM token' }
            elseif ($review.Count -gt 0) { $readiness = 'Review before moving' }
            else { $readiness = 'Ready to move' }
        }

        $state = if ($mgmt -eq 'MDM' -and $platform -eq 'iOS/iPadOS') { Get-VddMigrationState -MdmApp $app -DdmApp $twin } else { '' }
        if ($state -like 'CONFLICT*') { $review.Add($state) }

        $licTotal = Get-VddProperty $twin 'totalLicenseCount'
        $licUsed = Get-VddProperty $twin 'usedLicenseCount'
        $licFree = if ($null -eq $licTotal) { $null } elseif ($licTotal -ge $script:UnlimitedLicenceCount) { 'Unlimited' } else { [int]$licTotal - [int]$licUsed }

        [pscustomobject][ordered]@{
            AppName              = Get-VddProperty $app 'displayName'
            BundleId             = Get-VddProperty $app 'bundleId'
            Platform             = $platform
            ManagementType       = $mgmt
            TokenName            = if ($token) { Get-VddProperty $token 'displayName' (Get-VddProperty $token 'appleId') } else { Get-VddProperty $app 'vppTokenDisplayName' }
            Readiness            = $readiness
            MigrationState       = $state
            Assigned             = $assignments.Count -gt 0
            Assignments          = Format-VddAssignmentSummary -Assignments $assignments -GroupNames $GroupNames
            AppConfigPolicies    = $configNames -join '; '
            Blockers             = $blockers -join ' | '
            ReviewItems          = (@($review | Select-Object -Unique)) -join ' | '
            Notes                = $info -join ' | '
            DdmTwinAppId         = Get-VddProperty $twin 'id'
            DdmTwinToken         = Get-VddProperty $twin 'vppTokenDisplayName'
            DdmTwinAssignments   = if ($twin) { Format-VddAssignmentSummary -Assignments @(Get-VddProperty $twin 'assignments' @()) -GroupNames $GroupNames } else { '' }
            DdmTwinFreeLicences  = $licFree
            AppId                = $app.id
            UsedLicences         = Get-VddProperty $app 'usedLicenseCount'
            TotalLicences        = Get-VddProperty $app 'totalLicenseCount'
        }
    }
}

function Get-VddMigrationReport {
    <#
    .SYNOPSIS
        Collects data from Graph and returns the assessment, plus prerequisite
        and device readiness summaries.
    #>
    [CmdletBinding()]
    param([switch]$IncludeDeviceReadiness)

    Write-Verbose 'Getting VPP tokens'
    $tokens = @(Get-VddVppToken)
    Write-Verbose 'Getting VPP apps and assignments'
    $apps = @(Get-VddVppApp)
    Write-Verbose 'Getting iOS app configuration policies'
    $configs = @(Get-VddIosAppConfiguration)

    $groupIds = @($apps | ForEach-Object { @(Get-VddProperty $_ 'assignments' @()) } |
            ForEach-Object { Get-VddProperty $_.target 'groupId' } | Where-Object { $_ })
    $groupNames = if ($groupIds.Count) { Resolve-VddGroupName -GroupId $groupIds } else { @{} }

    $assessment = @(New-VddMigrationAssessment -Tokens $tokens -Apps $apps -AppConfigurations $configs -GroupNames $groupNames)

    $ddmTokens = @($tokens | Where-Object ManagementType -EQ 'DDM')
    $cp = @($assessment | Where-Object { $_.BundleId -eq $script:CompanyPortalBundleId -and $_.ManagementType -eq 'DDM' })
    $ddmTokenIds = @($ddmTokens | ForEach-Object { [string]$_.id })
    $template = Get-VddDdmSettingsTemplate -DdmApps @($apps | Where-Object { [string](Get-VddProperty $_ 'vppTokenId') -in $ddmTokenIds })
    $prereqs = [pscustomobject][ordered]@{
        DdmTokenPresent              = $ddmTokens.Count -gt 0
        DdmTokens                    = ($ddmTokens | ForEach-Object { "$($_.displayName) [$($_.state)]" }) -join '; '
        CompanyPortalOnDdmToken      = $cp.Count -gt 0
        CompanyPortalDdmAssigned     = @($cp | Where-Object Assigned).Count -gt 0
        DdmAssignmentSettingsLearned = $null -ne $template
        DdmAssignmentSettingsType    = if ($template) { $template.ODataType } else { '' }
    }

    $devices = @(if ($IncludeDeviceReadiness) { Get-VddDeviceReadiness })

    [pscustomobject]@{
        GeneratedAt   = (Get-Date).ToString('s')
        Prerequisites = $prereqs
        Apps          = $assessment
        Devices       = $devices
        Tokens        = @($tokens | Select-Object id, displayName, appleId, locationName, state, ManagementType, countryOrRegion, expirationDateTime, lastSyncDateTime, automaticallyUpdateApps)
    }
}

function Export-VddMigrationReport {
    <#
    .SYNOPSIS
        Writes the report to CSV (apps, devices), JSON (everything) and HTML.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Report,
        [Parameter(Mandatory)][string]$OutputFolder
    )
    if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $base = Join-Path $OutputFolder "VppDdmReport-$stamp"

    $Report.Apps | Export-Csv -Path "$base-apps.csv" -Encoding utf8
    if (@($Report.Devices).Count) { $Report.Devices | Export-Csv -Path "$base-devices.csv" -Encoding utf8 }
    $Report | ConvertTo-Json -Depth 10 | Set-Content -Path "$base.json" -Encoding utf8

    $enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
    $counts = $Report.Apps | Group-Object Readiness | Sort-Object Name
    $summaryRows = ($counts | ForEach-Object { "<tr><td>$(& $enc $_.Name)</td><td>$($_.Count)</td></tr>" }) -join ''
    $prereqRows = ($Report.Prerequisites.PSObject.Properties | ForEach-Object { "<tr><td>$(& $enc $_.Name)</td><td>$(& $enc $_.Value)</td></tr>" }) -join ''
    $cols = 'AppName', 'BundleId', 'Platform', 'ManagementType', 'TokenName', 'Readiness', 'MigrationState', 'Assignments', 'AppConfigPolicies', 'Blockers', 'ReviewItems', 'DdmTwinToken', 'DdmTwinAssignments', 'DdmTwinFreeLicences'
    $header = ($cols | ForEach-Object { "<th>$_</th>" }) -join ''
    $appRows = ($Report.Apps | Sort-Object Readiness, AppName | ForEach-Object {
            $row = $_
            $cls = switch -Wildcard ($row.Readiness) { 'Ready*' { 'ok' } 'Blocked*' { 'bad' } 'Review*' { 'warn' } 'Eligible*' { 'warn' } default { '' } }
            "<tr class='$cls'>" + (($cols | ForEach-Object { "<td>$(& $enc $row.$_)</td>" }) -join '') + '</tr>'
        }) -join "`n"
    $deviceSummary = ''
    if (@($Report.Devices).Count) {
        $capable = @($Report.Devices | Where-Object DdmAppCapable).Count
        $deviceSummary = "<h2>Devices</h2><p>$capable of $(@($Report.Devices).Count) iOS/iPadOS devices run 18.0 or later and can receive DDM apps.</p>"
    }

    @"
<!DOCTYPE html><html><head><meta charset="utf-8"><title>Apple VPP MDM to DDM readiness</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px}table{border-collapse:collapse;margin-bottom:24px}
td,th{border:1px solid #ccc;padding:4px 8px;font-size:12px;vertical-align:top}th{background:#f3f3f3}
tr.ok td{background:#e8f5e9}tr.warn td{background:#fff8e1}tr.bad td{background:#fdecea}</style></head><body>
<h1>Apple VPP MDM to DDM readiness</h1><p>Generated $(& $enc $Report.GeneratedAt)</p>
<h2>Prerequisites</h2><table>$prereqRows</table>
<h2>Summary</h2><table><tr><th>Readiness</th><th>Apps</th></tr>$summaryRows</table>
$deviceSummary
<h2>Apps</h2><table><tr>$header</tr>
$appRows
</table></body></html>
"@ | Set-Content -Path "$base.html" -Encoding utf8

    Get-Item "$base*"
}

#endregion Assessment

#region Connector (DDM VPP token)

function New-VddDdmVppToken {
    <#
    .SYNOPSIS
        Uploads a NEW Apple Business/School Manager location token to Intune with
        Management type = DDM, then starts a sync.
    .DESCRIPTION
        Don't re-upload a location token that Intune already uses for MDM:
        Microsoft documents that this loses existing Available assignments. Create
        a separate location in Apple Business Manager for DDM.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$TokenFilePath,
        [Parameter(Mandatory)][string]$DisplayName,
        [Parameter(Mandatory)][string]$AppleId,
        [Parameter(Mandatory)][ValidatePattern('^[A-Za-z]{2}$')][string]$CountryOrRegion,
        [ValidateSet('business', 'education')][string]$AccountType = 'business',
        [bool]$AutomaticallyUpdateApps = $true,
        [string[]]$RoleScopeTagIds,
        [switch]$GrantDataSharingConsent
    )

    if (-not $GrantDataSharingConsent) {
        throw 'Intune requires consent to send user and device information to Apple. Re-run with -GrantDataSharingConsent after reviewing https://learn.microsoft.com/intune/privacy/data-sharing/ref-intune-to-apple'
    }

    $tokenString = (Get-Content -Path $TokenFilePath -Raw).Trim()
    $existing = @(Get-VddVppToken)
    $sameName = @($existing | Where-Object { $_.displayName -eq $DisplayName })
    if ($sameName.Count) { throw "A VPP token named '$DisplayName' already exists (id $($sameName[0].id))." }

    $body = [ordered]@{
        '@odata.type'                      = '#microsoft.graph.vppToken'
        displayName                        = $DisplayName
        appleId                            = $AppleId
        token                              = $tokenString
        countryOrRegion                    = $CountryOrRegion.ToLowerInvariant()
        vppTokenAccountType                = $AccountType
        automaticallyUpdateApps            = $AutomaticallyUpdateApps
        dataSharingConsentGranted          = $true
        claimTokenManagementFromExternalMdm = $false
        appleDeviceAppDeliveryProtocolType = $script:DdmProtocol
    }
    if ($RoleScopeTagIds) { $body.roleScopeTagIds = @($RoleScopeTagIds) }

    if (-not $PSCmdlet.ShouldProcess($DisplayName, 'Create DDM Apple VPP token')) { return }

    $created = Invoke-VddGraphRequest -Uri 'deviceAppManagement/vppTokens' -Method POST -Body $body
    Write-Host "Created DDM VPP token '$DisplayName' ($($created.id)), state: $(Get-VddProperty $created 'state')" -ForegroundColor Green
    if ((Get-VddProperty $created 'state') -eq 'duplicateLocationId') {
        Write-Warning 'Intune reports this location is already used by another token. Use a new location in Apple Business Manager for DDM.'
    }
    Sync-VddVppToken -TokenId $created.id -Confirm:$false
    return $created
}

function Sync-VddVppToken {
    [CmdletBinding(SupportsShouldProcess)]
    param([Parameter(Mandatory)][string]$TokenId)
    if ($PSCmdlet.ShouldProcess($TokenId, 'Sync VPP token')) {
        Invoke-VddGraphRequest -Uri "deviceAppManagement/vppTokens/$TokenId/syncLicenses" -Method POST | Out-Null
        Write-Host "Sync started for VPP token $TokenId" -ForegroundColor Green
    }
}

#endregion Connector

#region Migration plans (pure)

function New-VddStagePlan {
    <#
    .SYNOPSIS
        Builds the desired assignment lists for a pilot stage. No Graph calls.
    .DESCRIPTION
        DDM twin: existing assignments + the pilot group with the chosen intent,
        carrying the MDM app's settings for that intent where DDM supports them.
        MDM app: existing assignments + an exclusion of the pilot group for every
        Required/Available intent the MDM app uses, so the pilot gets the app from
        one token only.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$MdmApp,
        [Parameter(Mandatory)]$DdmApp,
        [Parameter(Mandatory)][string]$PilotGroupId,
        [ValidateSet('required', 'available')][string]$Intent = 'required',
        [string]$FilterId,
        [ValidateSet('include', 'exclude')][string]$FilterMode = 'include',
        $SettingsTemplate
    )

    $warnings = [System.Collections.Generic.List[string]]::new()
    $mdmAssign = @(Get-VddProperty $MdmApp 'assignments' @())
    $ddmAssign = @(Get-VddProperty $DdmApp 'assignments' @())

    # DDM side
    $ddmDesired = [System.Collections.Generic.List[object]]::new()
    foreach ($a in $ddmAssign) { $ddmDesired.Add((ConvertTo-VddAssignmentBody $a)) }

    $pilotTarget = [ordered]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = $PilotGroupId }
    if ($FilterId) {
        $pilotTarget.deviceAndAppManagementAssignmentFilterId = $FilterId
        $pilotTarget.deviceAndAppManagementAssignmentFilterType = $FilterMode
    }
    $pilotKey = Get-VddAssignmentKey @{ intent = $Intent; target = $pilotTarget }
    if ($ddmDesired | Where-Object { (Get-VddAssignmentKey $_) -eq $pilotKey }) {
        $warnings.Add("DDM app already has a $Intent assignment for the pilot group.")
    }
    else {
        $source = @($mdmAssign | Where-Object { $_.intent -eq $Intent -and -not (Test-VddExclusionTarget $_.target) -and $null -ne (Get-VddProperty $_ 'settings') } | Select-Object -First 1)
        $conv = ConvertTo-VddDdmAssignmentSetting -MdmSettings $(if ($source) { $source[0].settings } else { $null }) -Template $SettingsTemplate
        foreach ($d in $conv.Dropped) { $warnings.Add("Setting not carried to DDM: $d") }
        $ddmDesired.Add([pscustomobject][ordered]@{
                '@odata.type' = '#microsoft.graph.mobileAppAssignment'
                intent        = $Intent
                target        = $pilotTarget
                settings      = $conv.Settings
            })
    }

    # MDM side
    $mdmDesired = [System.Collections.Generic.List[object]]::new()
    foreach ($a in $mdmAssign) { $mdmDesired.Add((ConvertTo-VddAssignmentBody $a)) }
    $intentsInUse = @($mdmAssign | Where-Object { -not (Test-VddExclusionTarget $_.target) -and $_.intent -in 'required', 'available' } |
            ForEach-Object { $_.intent } | Sort-Object -Unique)
    if ($intentsInUse.Count -eq 0) { $warnings.Add('MDM app has no Required/Available assignments - nothing to exclude.') }
    foreach ($i in $intentsInUse) {
        $excl = [pscustomobject][ordered]@{
            '@odata.type' = '#microsoft.graph.mobileAppAssignment'
            intent        = $i
            target        = [ordered]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = $PilotGroupId }
        }
        if (-not ($mdmDesired | Where-Object { (Get-VddAssignmentKey $_) -eq (Get-VddAssignmentKey $excl) })) { $mdmDesired.Add($excl) }
    }
    if ($mdmAssign | Where-Object { (Get-VddProperty $_.target 'groupId') -eq $PilotGroupId -and -not (Test-VddExclusionTarget $_.target) }) {
        $warnings.Add('The pilot group is also directly included on the MDM app; the exclusion takes precedence.')
    }
    if ($mdmAssign | Where-Object { $_.intent -eq 'uninstall' }) {
        $warnings.Add('MDM app has Uninstall assignments; they are left unchanged.')
    }

    [pscustomobject]@{
        Mode           = 'Stage'
        MdmAppId       = $MdmApp.id
        DdmAppId       = $DdmApp.id
        AppName        = $MdmApp.displayName
        DdmAssignments = $ddmDesired.ToArray()
        MdmAssignments = $mdmDesired.ToArray()
        Warnings       = $warnings.ToArray()
    }
}

function New-VddCutoverPlan {
    <#
    .SYNOPSIS
        Builds the desired assignment lists for a full cutover. No Graph calls.
    .DESCRIPTION
        Every MDM assignment (includes, exclusions, uninstall) is copied to the
        DDM twin with translated settings. Pilot exclusions on the MDM app (groups
        the DDM twin already includes) aren't copied. The MDM app's assignments
        are removed unless -KeepMdmAssignments is used.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$MdmApp,
        [Parameter(Mandatory)]$DdmApp,
        $SettingsTemplate,
        [switch]$KeepMdmAssignments
    )

    $warnings = [System.Collections.Generic.List[string]]::new()
    $mdmAssign = @(Get-VddProperty $MdmApp 'assignments' @())
    $ddmAssign = @(Get-VddProperty $DdmApp 'assignments' @())

    $ddmDesired = [System.Collections.Generic.List[object]]::new()
    foreach ($a in $ddmAssign) { $ddmDesired.Add((ConvertTo-VddAssignmentBody $a)) }
    $ddmIncludedGroups = @($ddmAssign | Where-Object { -not (Test-VddExclusionTarget $_.target) } | ForEach-Object { [string](Get-VddProperty $_.target 'groupId') } | Where-Object { $_ })

    foreach ($a in $mdmAssign) {
        $body = ConvertTo-VddAssignmentBody $a
        if (Test-VddExclusionTarget $a.target) {
            if ([string]$a.target.groupId -in $ddmIncludedGroups) { continue } # pilot artefact
            $body.PSObject.Properties.Remove('settings')
        }
        elseif ($null -ne (Get-VddProperty $a 'settings') -or $a.intent -ne 'uninstall') {
            $conv = ConvertTo-VddDdmAssignmentSetting -MdmSettings (Get-VddProperty $a 'settings') -Template $SettingsTemplate
            foreach ($d in $conv.Dropped) { $warnings.Add("$($a.intent) $(Get-VddTargetKey $a.target): not carried to DDM: $d") }
            $body | Add-Member -NotePropertyName settings -NotePropertyValue $conv.Settings -Force
        }
        $key = Get-VddAssignmentKey $body
        if ($ddmDesired | Where-Object { (Get-VddAssignmentKey $_) -eq $key }) { continue }
        $conflict = @($ddmDesired | Where-Object { (Get-VddTargetKey $_.target) -eq (Get-VddTargetKey $body.target) })
        if ($conflict) {
            $warnings.Add("DDM app already targets $(Get-VddTargetKey $body.target) with intent '$($conflict[0].intent)'; MDM '$($body.intent)' assignment not copied.")
            continue
        }
        $ddmDesired.Add($body)
    }

    $mdmDesired = if ($KeepMdmAssignments) {
        $warnings.Add('MDM assignments kept: devices in both scopes will be targeted from both tokens.')
        @($mdmAssign | ForEach-Object { ConvertTo-VddAssignmentBody $_ })
    }
    else { @() }

    [pscustomobject]@{
        Mode           = 'Cutover'
        MdmAppId       = $MdmApp.id
        DdmAppId       = $DdmApp.id
        AppName        = $MdmApp.displayName
        DdmAssignments = $ddmDesired.ToArray()
        MdmAssignments = @($mdmDesired)
        Warnings       = $warnings.ToArray()
    }
}

#endregion Migration plans

#region Apply / backup / restore

function Set-VddAppAssignment {
    <#
    .SYNOPSIS
        Replaces all assignments on an app with the supplied list.
    .DESCRIPTION
        For VPP apps the existing assignments are deleted first and the full list
        is then posted to /assign (the same approach IntuneAppAssigner uses for
        VPP apps). Removing a VPP assignment doesn't uninstall the app or reclaim
        the licence.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$AppId,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Assignments,
        [string]$AppName = $AppId
    )
    if (-not $PSCmdlet.ShouldProcess("$AppName ($AppId)", "Set $($Assignments.Count) assignment(s)")) { return }

    $current = @(Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps/$AppId/assignments" -All)
    foreach ($a in $current) {
        Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps/$AppId/assignments/$($a.id)" -Method DELETE | Out-Null
    }
    if ($Assignments.Count -gt 0) {
        Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps/$AppId/assign" -Method POST -Body @{ mobileAppAssignments = @($Assignments) } | Out-Null
    }
    Write-Host "Updated assignments on $AppName" -ForegroundColor Green
}

function Backup-VddAppAssignment {
    <#
    .SYNOPSIS
        Saves the current assignments of the given apps to a JSON file.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string[]]$AppId,
        [Parameter(Mandatory)][string]$BackupFolder,
        [string]$Label = 'backup'
    )
    if (-not (Test-Path $BackupFolder)) { New-Item -ItemType Directory -Path $BackupFolder | Out-Null }
    $entries = foreach ($id in ($AppId | Sort-Object -Unique)) {
        $app = Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps/$id`?`$select=id,displayName,bundleId,vppTokenId"
        [pscustomobject]@{
            id          = $id
            displayName = Get-VddProperty $app 'displayName'
            bundleId    = Get-VddProperty $app 'bundleId'
            vppTokenId  = Get-VddProperty $app 'vppTokenId'
            assignments = @(Invoke-VddGraphRequest -Uri "deviceAppManagement/mobileApps/$id/assignments" -All | ForEach-Object { ConvertTo-VddAssignmentBody $_ })
        }
    }
    $path = Join-Path $BackupFolder ("VppDdmAssignments-{0}-{1}.json" -f ($Label -replace '[^\w\-]', '_'), (Get-Date -Format 'yyyyMMdd-HHmmss'))
    [pscustomobject]@{ createdAt = (Get-Date).ToString('s'); apps = @($entries) } | ConvertTo-Json -Depth 20 | Set-Content -Path $path -Encoding utf8
    Write-Host "Backed up assignments to $path" -ForegroundColor Cyan
    return $path
}

function Restore-VddAppAssignment {
    <#
    .SYNOPSIS
        Restores assignments from a backup created by Backup-VddAppAssignment.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param([Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$BackupPath)
    $backup = Get-Content -Path $BackupPath -Raw | ConvertFrom-Json
    foreach ($app in $backup.apps) {
        Set-VddAppAssignment -AppId $app.id -AppName $app.displayName -Assignments @($app.assignments)
    }
}

function Invoke-VddMigrationPlan {
    <#
    .SYNOPSIS
        Backs up both apps, then applies a plan: DDM twin first, MDM app second,
        so targeted devices always keep at least one assignment.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory)]$Plan,
        [Parameter(Mandatory)][string]$BackupFolder
    )
    foreach ($w in $Plan.Warnings) { Write-Warning "$($Plan.AppName): $w" }
    if (-not $PSCmdlet.ShouldProcess($Plan.AppName, "$($Plan.Mode): DDM twin -> $($Plan.DdmAssignments.Count) assignment(s), MDM app -> $($Plan.MdmAssignments.Count) assignment(s)")) {
        return
    }
    $backup = Backup-VddAppAssignment -AppId $Plan.MdmAppId, $Plan.DdmAppId -BackupFolder $BackupFolder -Label "$($Plan.Mode)-$($Plan.AppName)"
    try {
        Set-VddAppAssignment -AppId $Plan.DdmAppId -AppName "$($Plan.AppName) [DDM]" -Assignments $Plan.DdmAssignments -Confirm:$false
        Set-VddAppAssignment -AppId $Plan.MdmAppId -AppName "$($Plan.AppName) [MDM]" -Assignments $Plan.MdmAssignments -Confirm:$false
    }
    catch {
        Write-Error "Failed applying plan for $($Plan.AppName): $_. Restore with: Restore-VddAppAssignment -BackupPath '$backup'"
        throw
    }
    [pscustomobject]@{ AppName = $Plan.AppName; Mode = $Plan.Mode; BackupPath = $backup }
}

#endregion Apply

Export-ModuleMember -Function @(
    'Invoke-VddGraphRequest', 'Get-VddVppToken', 'Get-VddVppApp', 'Get-VddIosAppConfiguration', 'Get-VddDeviceReadiness',
    'Resolve-VddGroupName', 'Get-VddDdmSettingsTemplate', 'ConvertTo-VddDdmAssignmentSetting', 'New-VddMigrationAssessment',
    'Get-VddMigrationReport', 'Export-VddMigrationReport', 'New-VddDdmVppToken', 'Sync-VddVppToken',
    'New-VddStagePlan', 'New-VddCutoverPlan', 'Set-VddAppAssignment', 'Backup-VddAppAssignment',
    'Restore-VddAppAssignment', 'Invoke-VddMigrationPlan', 'ConvertTo-VddAssignmentBody', 'Get-VddMigrationState'
)
