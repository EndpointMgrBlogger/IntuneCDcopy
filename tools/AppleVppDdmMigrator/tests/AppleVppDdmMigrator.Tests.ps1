#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }

BeforeAll {
    if (-not (Get-Command Invoke-MgGraphRequest -ErrorAction SilentlyContinue)) {
        # Stub so Pester can mock it when Microsoft.Graph.Authentication isn't installed.
        function global:Invoke-MgGraphRequest {
            [CmdletBinding()]
            param($Uri, $Method, $Body, $OutputType, $ContentType, $Headers)
        }
    }
    Import-Module (Join-Path $PSScriptRoot '..' 'AppleVppDdmMigrator.psm1') -Force

    function New-Assignment($Intent, $GroupId, $Settings, [switch]$Exclude, [switch]$AllUsers) {
        $target = if ($AllUsers) {
            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget'; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' }
        }
        elseif ($Exclude) {
            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.exclusionGroupAssignmentTarget'; groupId = $GroupId }
        }
        else {
            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = $GroupId; deviceAndAppManagementAssignmentFilterId = $null; deviceAndAppManagementAssignmentFilterType = 'none' }
        }
        [pscustomobject]@{ id = [guid]::NewGuid().ToString(); intent = $Intent; target = $target; settings = $Settings }
    }
    function New-VppSettings([bool]$Device = $true, $Vpn = $null, $Backup = $null) {
        [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppAppAssignmentSettings'; useDeviceLicensing = $Device; vpnConfigurationId = $Vpn; preventManagedAppBackup = $Backup; isRemovable = $null; uninstallOnDeviceRemoval = $null; preventAutoAppUpdate = $null }
    }
    function New-App($Id, $Name, $Bundle, $TokenId, [object[]]$Assignments = @(), $Type = '#microsoft.graph.iosVppApp', $Total = 100, $Used = 10) {
        [pscustomobject]@{
            '@odata.type' = $Type; id = $Id; displayName = $Name; bundleId = $Bundle; vppTokenId = $TokenId
            vppTokenDisplayName = "token-$TokenId"; totalLicenseCount = $Total; usedLicenseCount = $Used; assignments = @($Assignments)
        }
    }

    $script:tokens = @(
        [pscustomobject]@{ id = 'tok-mdm'; displayName = 'ABM - MDM'; ManagementType = 'MDM' }
        [pscustomobject]@{ id = 'tok-ddm'; displayName = 'ABM - DDM'; ManagementType = 'DDM' }
    )
    $ddmTemplateSettings = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppAppAssignmentSettings'; useDeviceLicensing = $true; preventManagedAppBackup = $false; preventAutoAppUpdate = $false }
    $script:apps = @(
        New-App 'cp-ddm' 'Company Portal' 'com.microsoft.CompanyPortal' 'tok-ddm' @((New-Assignment 'required' 'g-all-ios' $ddmTemplateSettings))
        New-App 'outlook-mdm' 'Outlook' 'com.microsoft.Office.Outlook' 'tok-mdm' @((New-Assignment 'required' 'g-sales' (New-VppSettings)))
        New-App 'outlook-ddm' 'Outlook' 'com.microsoft.Office.Outlook' 'tok-ddm'
        New-App 'teams-mdm' 'Teams' 'com.microsoft.skype.teams' 'tok-mdm' @((New-Assignment 'required' 'g-sales' (New-VppSettings)))
        New-App 'teams-ddm' 'Teams' 'com.microsoft.skype.teams' 'tok-ddm'
        New-App 'zoom-mdm' 'Zoom' 'us.zoom.videomeetings' 'tok-mdm' @((New-Assignment 'available' $null (New-VppSettings) -AllUsers))
        New-App 'vpnapp-mdm' 'VPN App' 'com.contoso.vpnapp' 'tok-mdm' @((New-Assignment 'required' 'g-sales' (New-VppSettings -Vpn 'vpn-1')))
        New-App 'vpnapp-ddm' 'VPN App' 'com.contoso.vpnapp' 'tok-ddm'
        New-App 'mac-mdm' 'Pages' 'com.apple.iWork.Pages' 'tok-mdm' @() '#microsoft.graph.macOsVppApp'
    )
    $script:configs = @(
        [pscustomobject]@{
            id = 'cfg-1'; displayName = 'iOS-COPE-Teams'; targetedMobileApps = @('teams-mdm')
            settings = @([pscustomobject]@{ appConfigKey = 'IntuneMAMUPN '; appConfigKeyType = 'stringType'; appConfigKeyValue = '{{userprincipalname}}' })
            assignments = @([pscustomobject]@{ id = 'x'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'g-sales' } })
        }
    )
}

Describe 'New-VddMigrationAssessment' {
    BeforeAll {
        $script:result = @(New-VddMigrationAssessment -Tokens $tokens -Apps $apps -AppConfigurations $configs -GroupNames @{ 'g-sales' = 'Sales iOS' })
        $script:byId = @{}; foreach ($r in $result) { $byId[$r.AppId] = $r }
    }

    It 'returns one row per app' { $result.Count | Should -Be $apps.Count }
    It 'marks apps on the DDM token as Already DDM' { $byId['cp-ddm'].Readiness | Should -Be 'Already DDM' }
    It 'marks a clean app with a DDM twin as Ready to move' {
        $byId['outlook-mdm'].Readiness | Should -Be 'Ready to move'
        $byId['outlook-mdm'].DdmTwinAppId | Should -Be 'outlook-ddm'
        $byId['outlook-mdm'].Assignments | Should -Match 'required: Sales iOS'
    }
    It 'blocks apps with an assigned app configuration policy and flags Intune App SDK config' {
        $byId['teams-mdm'].Readiness | Should -Be 'Blocked - stay on MDM'
        $byId['teams-mdm'].Blockers | Should -Match 'IntuneMAMUPN'
    }
    It 'flags apps with no DDM copy as needing licences on the DDM token' {
        $byId['zoom-mdm'].Readiness | Should -Be 'Eligible - needs licences on DDM token'
    }
    It 'flags settings with no DDM equivalent for review' {
        $byId['vpnapp-mdm'].Readiness | Should -Be 'Review before moving'
        $byId['vpnapp-mdm'].ReviewItems | Should -Match 'vpnConfigurationId'
    }
    It 'treats macOS VPP apps as out of scope' { $byId['mac-mdm'].Readiness | Should -Be 'Out of scope - stay on MDM' }
    It 'reports free licences on the DDM twin' { $byId['outlook-mdm'].DdmTwinFreeLicences | Should -Be 90 }

    It 'flags Available assignments when Company Portal is not DDM-managed' {
        $noCp = @($apps | Where-Object id -NE 'cp-ddm') + (New-App 'zoom-ddm' 'Zoom' 'us.zoom.videomeetings' 'tok-ddm')
        $r = @(New-VddMigrationAssessment -Tokens $tokens -Apps $noCp) | Where-Object AppId -EQ 'zoom-mdm'
        $r.Readiness | Should -Be 'Review before moving'
        $r.ReviewItems | Should -Match 'Company Portal'
    }
}

Describe 'ConvertTo-VddDdmAssignmentSetting' {
    It 'uses the learned DDM template and reports dropped settings' {
        $template = [pscustomobject]@{ ODataType = '#microsoft.graph.iosDdmTest'; PropertyNames = @('useDeviceLicensing', 'preventManagedAppBackup') }
        $r = ConvertTo-VddDdmAssignmentSetting -MdmSettings (New-VppSettings -Vpn 'v1' -Backup $true) -Template $template
        $r.Settings['@odata.type'] | Should -Be '#microsoft.graph.iosDdmTest'
        $r.Settings['preventManagedAppBackup'] | Should -BeTrue
        $r.Settings.Contains('vpnConfigurationId') | Should -BeFalse
        $r.Dropped | Should -HaveCount 1
        $r.Dropped[0] | Should -Match 'vpnConfigurationId'
    }
    It 'falls back to VPP settings and marks extras unverified without a template' {
        $r = ConvertTo-VddDdmAssignmentSetting -MdmSettings (New-VppSettings -Device $false -Vpn 'v1') -Template $null
        $r.Settings['useDeviceLicensing'] | Should -BeFalse
        ($r.Dropped -join ' ') | Should -Match 'unverified'
    }
}

Describe 'New-VddStagePlan' {
    It 'adds the pilot to the DDM app and excludes it from every MDM intent' {
        $mdm = New-App 'm' 'App' 'b' 'tok-mdm' @(
            (New-Assignment 'required' 'g1' (New-VppSettings))
            (New-Assignment 'available' $null (New-VppSettings) -AllUsers)
        )
        $ddm = New-App 'd' 'App' 'b' 'tok-ddm'
        $plan = New-VddStagePlan -MdmApp $mdm -DdmApp $ddm -PilotGroupId 'pilot' -Intent required -FilterId 'f1' -FilterMode include

        $plan.DdmAssignments | Should -HaveCount 1
        $plan.DdmAssignments[0].target.groupId | Should -Be 'pilot'
        $plan.DdmAssignments[0].target.deviceAndAppManagementAssignmentFilterId | Should -Be 'f1'
        $plan.DdmAssignments[0].settings['useDeviceLicensing'] | Should -BeTrue

        $excl = @($plan.MdmAssignments | Where-Object { $_.target.'@odata.type' -eq '#microsoft.graph.exclusionGroupAssignmentTarget' })
        $excl | Should -HaveCount 2
        ($excl.intent | Sort-Object) | Should -Be @('available', 'required')
        $plan.MdmAssignments | Should -HaveCount 4
        @($plan.MdmAssignments | Where-Object { $_.PSObject.Properties['id'] }) | Should -HaveCount 0
    }
    It 'is idempotent when run twice' {
        $mdm = New-App 'm' 'App' 'b' 'tok-mdm' @((New-Assignment 'required' 'g1' (New-VppSettings)), (New-Assignment 'required' 'pilot' $null -Exclude))
        $ddm = New-App 'd' 'App' 'b' 'tok-ddm' @((New-Assignment 'required' 'pilot' (New-VppSettings)))
        $plan = New-VddStagePlan -MdmApp $mdm -DdmApp $ddm -PilotGroupId 'pilot'
        $plan.DdmAssignments | Should -HaveCount 1
        $plan.MdmAssignments | Should -HaveCount 2
        $plan.Warnings | Should -Contain 'DDM app already has a required assignment for the pilot group.'
    }
}

Describe 'New-VddCutoverPlan' {
    It 'copies MDM assignments to DDM, skips pilot exclusions and empties the MDM app' {
        $mdm = New-App 'm' 'App' 'b' 'tok-mdm' @(
            (New-Assignment 'required' 'g1' (New-VppSettings))
            (New-Assignment 'required' 'pilot' $null -Exclude)
            (New-Assignment 'required' 'g-excluded' $null -Exclude)
            (New-Assignment 'uninstall' 'g-leavers' $null)
        )
        $ddm = New-App 'd' 'App' 'b' 'tok-ddm' @((New-Assignment 'required' 'pilot' (New-VppSettings)))
        $plan = New-VddCutoverPlan -MdmApp $mdm -DdmApp $ddm

        $groups = @($plan.DdmAssignments | ForEach-Object { "$($_.intent):$($_.target.groupId)" }) | Sort-Object
        $groups | Should -Be @('required:g-excluded', 'required:g1', 'required:pilot', 'uninstall:g-leavers')
        $plan.MdmAssignments | Should -HaveCount 0
    }
    It 'keeps MDM assignments when asked and warns' {
        $mdm = New-App 'm' 'App' 'b' 'tok-mdm' @((New-Assignment 'required' 'g1' (New-VppSettings)))
        $ddm = New-App 'd' 'App' 'b' 'tok-ddm'
        $plan = New-VddCutoverPlan -MdmApp $mdm -DdmApp $ddm -KeepMdmAssignments
        $plan.MdmAssignments | Should -HaveCount 1
        $plan.Warnings | Should -Match 'both tokens'
    }
}

Describe 'Get-VddMigrationState' {
    It 'detects staged, migrated and conflict states' {
        $ddm = New-App 'd' 'App' 'b' 'tok-ddm' @((New-Assignment 'required' 'pilot' $null))
        $staged = New-App 'm' 'App' 'b' 'tok-mdm' @((New-Assignment 'required' 'g1' $null), (New-Assignment 'required' 'pilot' $null -Exclude))
        $conflict = New-App 'm' 'App' 'b' 'tok-mdm' @((New-Assignment 'required' 'g1' $null))
        $migrated = New-App 'm' 'App' 'b' 'tok-mdm'
        Get-VddMigrationState -MdmApp $staged -DdmApp $ddm | Should -Be 'Staged (pilot)'
        Get-VddMigrationState -MdmApp $conflict -DdmApp $ddm | Should -BeLike 'CONFLICT*'
        Get-VddMigrationState -MdmApp $migrated -DdmApp $ddm | Should -Be 'Migrated'
        Get-VddMigrationState -MdmApp $conflict -DdmApp $null | Should -Be 'Not started (no DDM twin)'
    }
}

Describe 'Graph interaction' {
    It 'follows @odata.nextLink when -All is used' {
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            if ($Uri -like '*page2*') { [pscustomobject]@{ value = @(@{ id = 3 }) } }
            else { [pscustomobject]@{ value = @(@{ id = 1 }, @{ id = 2 }); '@odata.nextLink' = 'https://graph.microsoft.com/beta/x?page2' } }
        }
        $r = Invoke-VddGraphRequest -Uri 'x' -All
        $r | Should -HaveCount 3
        Should -Invoke -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest -Times 2 -Exactly
    }

    It 'derives ManagementType from appleDeviceAppDeliveryProtocolType' {
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            [pscustomobject]@{ value = @(
                    [pscustomobject]@{ id = 'a'; appleDeviceAppDeliveryProtocolType = 'declarativeDeviceManagement' }
                    [pscustomobject]@{ id = 'b'; appleDeviceAppDeliveryProtocolType = 'mobileDeviceManagement' }
                    [pscustomobject]@{ id = 'c' }
                )
            }
        }
        $t = @(Get-VddVppToken)
        ($t | ForEach-Object ManagementType) | Should -Be @('DDM', 'MDM', 'MDM')
    }

    It 'Set-VddAppAssignment deletes existing assignments and then posts the full list' {
        $script:calls = [System.Collections.Generic.List[string]]::new()
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            $script:calls.Add("$Method $Uri")
            if ($Method -eq 'GET') { [pscustomobject]@{ value = @([pscustomobject]@{ id = 'old1' }) } }
        }
        Set-VddAppAssignment -AppId 'app1' -Assignments @([pscustomobject]@{ intent = 'required' }) -Confirm:$false
        $script:calls[0] | Should -BeLike 'GET */mobileApps/app1/assignments'
        $script:calls[1] | Should -BeLike 'DELETE */mobileApps/app1/assignments/old1'
        $script:calls[2] | Should -BeLike 'POST */mobileApps/app1/assign'
    }

    It 'Set-VddAppAssignment makes no calls with -WhatIf' {
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest { }
        Set-VddAppAssignment -AppId 'app1' -Assignments @() -WhatIf
        Should -Invoke -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest -Times 0 -Exactly
    }
}

Describe 'New-VddDdmVppToken' {
    BeforeAll {
        $script:tokenFile = Join-Path $TestDrive 'ddm.vpptoken'
        Set-Content -Path $tokenFile -Value 'eyJ0b2tlbiI6ImZha2UifQ=='
    }
    It 'refuses to run without data sharing consent' {
        { New-VddDdmVppToken -TokenFilePath $tokenFile -DisplayName 'DDM' -AppleId 'a@b.c' -CountryOrRegion gb -Confirm:$false } | Should -Throw '*consent*'
    }
    It 'creates the token with the DDM delivery protocol and starts a sync' {
        $script:bodies = @{}
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            if ($Method -eq 'GET') { return [pscustomobject]@{ value = @() } }
            $script:bodies[$Uri] = $Body
            if ($Uri -like '*vppTokens') { return [pscustomobject]@{ id = 'new-tok'; state = 'valid' } }
        }
        $t = New-VddDdmVppToken -TokenFilePath $tokenFile -DisplayName 'DDM' -AppleId 'a@b.c' -CountryOrRegion GB -GrantDataSharingConsent -Confirm:$false
        $t.id | Should -Be 'new-tok'
        $sent = $script:bodies['https://graph.microsoft.com/beta/deviceAppManagement/vppTokens'] | ConvertFrom-Json
        $sent.appleDeviceAppDeliveryProtocolType | Should -Be 'declarativeDeviceManagement'
        $sent.countryOrRegion | Should -Be 'gb'
        $sent.dataSharingConsentGranted | Should -BeTrue
        $script:bodies.Keys | Should -Contain 'https://graph.microsoft.com/beta/deviceAppManagement/vppTokens/new-tok/syncLicenses'
    }
}

Describe 'Export-VddMigrationReport' {
    It 'writes CSV, JSON and HTML files' {
        $report = [pscustomobject]@{
            GeneratedAt   = '2026-12-17T10:00:00'
            Prerequisites = [pscustomobject]@{ DdmTokenPresent = $true }
            Apps          = @(New-VddMigrationAssessment -Tokens $tokens -Apps $apps -AppConfigurations $configs)
            Devices       = @([pscustomobject]@{ DeviceName = 'ipad1'; DdmAppCapable = $true })
            Tokens        = @()
        }
        $files = @(Export-VddMigrationReport -Report $report -OutputFolder (Join-Path $TestDrive 'out'))
        ($files.Extension | Sort-Object -Unique) | Should -Be @('.csv', '.html', '.json')
        $html = Get-Content ($files | Where-Object Extension -EQ '.html').FullName -Raw
        $html | Should -Match 'Blocked - stay on MDM'
        $html | Should -Match '1 of 1 iOS/iPadOS devices'
    }
}

Describe 'Get-VddMigrationReport (end to end with mocked Graph)' {
    It 'collects tokens, apps, assignments, configs, groups and devices' {
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            $u = [uri]::UnescapeDataString($Uri)
            switch -Wildcard ($u) {
                '*/vppTokens' {
                    return [pscustomobject]@{ value = @(
                            [pscustomobject]@{ id = 'tok-mdm'; displayName = 'ABM - MDM'; appleDeviceAppDeliveryProtocolType = 'mobileDeviceManagement'; state = 'valid' }
                            [pscustomobject]@{ id = 'tok-ddm'; displayName = 'ABM - DDM'; appleDeviceAppDeliveryProtocolType = 'declarativeDeviceManagement'; state = 'valid' }
                        )
                    }
                }
                "*/mobileApps?`$filter=isof(*" {
                    return [pscustomobject]@{ value = @(
                            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppApp'; id = 'o-mdm'; displayName = 'Outlook'; bundleId = 'com.microsoft.Office.Outlook'; vppTokenId = 'tok-mdm'; totalLicenseCount = 10; usedLicenseCount = 1 }
                            [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppApp'; id = 'o-ddm'; displayName = 'Outlook'; bundleId = 'com.microsoft.Office.Outlook'; vppTokenId = 'tok-ddm'; vppTokenDisplayName = 'ABM - DDM'; totalLicenseCount = 2147483647; usedLicenseCount = 0 }
                        )
                    }
                }
                '*/$batch' {
                    $req = ($Body | ConvertFrom-Json).requests
                    return [pscustomobject]@{ responses = @($req | ForEach-Object {
                                $val = if ($_.id -eq 'o-mdm') {
                                    @([pscustomobject]@{ id = 'a1'; intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'g1' }; settings = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.iosVppAppAssignmentSettings'; useDeviceLicensing = $true } })
                                }
                                else { @() }
                                [pscustomobject]@{ id = $_.id; status = 200; body = [pscustomobject]@{ value = $val } }
                            })
                    }
                }
                '*/mobileAppConfigurations' { return [pscustomobject]@{ value = @() } }
                '*/directoryObjects/getByIds' { return [pscustomobject]@{ value = @([pscustomobject]@{ id = 'g1'; displayName = 'Sales iOS' }) } }
                '*/managedDevices*' {
                    return [pscustomobject]@{ value = @(
                            [pscustomobject]@{ deviceName = 'a'; operatingSystem = 'iOS'; osVersion = '18.2'; managedDeviceOwnerType = 'company'; userPrincipalName = 'u' }
                            [pscustomobject]@{ deviceName = 'b'; operatingSystem = 'iPadOS'; osVersion = '17.7.1'; managedDeviceOwnerType = 'company'; userPrincipalName = 'u' }
                            [pscustomobject]@{ deviceName = 'c'; operatingSystem = 'iOS'; osVersion = '26'; managedDeviceOwnerType = 'personal'; userPrincipalName = 'u' }
                        )
                    }
                }
                default { throw "Unexpected Graph call: $Method $u" }
            }
        }
        $r = Get-VddMigrationReport -IncludeDeviceReadiness
        $r.Prerequisites.DdmTokenPresent | Should -BeTrue
        $r.Prerequisites.CompanyPortalOnDdmToken | Should -BeFalse
        $o = $r.Apps | Where-Object AppId -EQ 'o-mdm'
        $o.Readiness | Should -Be 'Ready to move'
        $o.Assignments | Should -Be 'required: Sales iOS (device lic)'
        $o.DdmTwinFreeLicences | Should -Be 'Unlimited'
        ($r.Devices | ForEach-Object DdmAppCapable) | Should -Be @($true, $false, $true)
    }
}

Describe 'Backup-VddAppAssignment' {
    It 'writes each assignment separately and an empty list for unassigned apps' {
        Mock -ModuleName AppleVppDdmMigrator Invoke-MgGraphRequest {
            $u = [uri]::UnescapeDataString($Uri)
            if ($u -like '*/assignments') {
                if ($u -like '*/app-a/*') {
                    return [pscustomobject]@{ value = @(
                            [pscustomobject]@{ id = '1'; intent = 'required'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.groupAssignmentTarget'; groupId = 'g1' }; settings = $null }
                            [pscustomobject]@{ id = '2'; intent = 'available'; target = [pscustomobject]@{ '@odata.type' = '#microsoft.graph.allLicensedUsersAssignmentTarget' }; settings = $null }
                        )
                    }
                }
                return [pscustomobject]@{ value = @() }
            }
            $id = (($u -split '/')[-1] -split '\?')[0]
            [pscustomobject]@{ id = $id; displayName = "App $id"; bundleId = 'b'; vppTokenId = 't' }
        }
        $path = Backup-VddAppAssignment -AppId 'app-a', 'app-b' -BackupFolder (Join-Path $TestDrive 'bk') -Label 'test'
        $backup = Get-Content $path -Raw | ConvertFrom-Json
        ($backup.apps | Where-Object id -EQ 'app-a').assignments | Should -HaveCount 2
        ($backup.apps | Where-Object id -EQ 'app-a').assignments[0].target.groupId | Should -Be 'g1'
        @(($backup.apps | Where-Object id -EQ 'app-b').assignments) | Should -HaveCount 0
    }
}
