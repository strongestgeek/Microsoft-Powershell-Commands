#Requires -Version 5.1
#Requires -Modules ExchangeOnlineManagement, Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement

<#
.SYNOPSIS
    Microsoft 365 license policy audit. Read-only.
.DESCRIPTION
    Standard users require Microsoft 365 E5 and Microsoft Defender Vulnerability
    Management Add-on. E5 variants without Teams are accepted; use -RequireTeams
    to enforce an enabled Teams service plan as well.
    Contractors are identified independently of their licenses, using EmployeeType
    or an explicit UPN list. Their existing Exchange Plan 1 / Office 365 E1 policy
    is retained. Shared mailboxes are audited even if sign-in is disabled.
    Room and equipment mailboxes require Microsoft Teams Rooms Pro with the
    Microsoft Teams service plan enabled. This is an internal policy requirement.
    No licenses, mailbox settings, or directory objects are changed.
.NOTES
    Version: 5.1
    Review findings before making any license changes. This is an internal policy
    audit, not a complete Microsoft licensing or Purview retention assessment.
.EXAMPLE
    .\Get_LicenseAudit.ps1
.EXAMPLE
    .\Get_LicenseAudit.ps1 -ContractorEmployeeTypes Contractor,Consultant -RequireTeams
#>
[CmdletBinding()]
param(
    [string]$OutputPath = ".\M365_License_Compliance_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv",
    [switch]$SkipSharedMailboxCheck,
    [ValidateRange(1, 50)][int]$SharedMailboxThresholdGB = 50,
    [string[]]$ContractorEmployeeTypes = @('Contractor'),
    [string[]]$ContractorUPNs = @(),
    [string[]]$ExcludedUPNs = @(),
    [switch]$RequireTeams,
    [switch]$DisconnectWhenFinished
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# Central policy and SKU mapping. IDs, not display names, drive the rules.
$e5Skus = @('SPE_E5', 'Microsoft_365_E5_(no_Teams)', 'O365_w/o_Teams_Bundle_M5')
$e3Skus = @('SPE_E3', 'Microsoft_365_E3_(no_Teams)', 'O365_w/o Teams Bundle_M3')
$vmSku = 'TVM_Premium_Add_on'
$vmPlan = 'TVM_PREMIUM_1'
$roomsProSkus = @('Microsoft_Teams_Rooms_Pro', 'Microsoft_Teams_Rooms_Pro_without_Audio_Conferencing')
$contractorSkus = @('EXCHANGESTANDARD', 'STANDARDPACK')
$ignoredSkus = @('VISIOCLIENT', 'PROJECTPROFESSIONAL', 'FLOW_FREE', 'STREAM', 'POWERAPPS_VIRAL',
    'POWER_BI_STANDARD', 'Microsoft_Intune_Advanced_Analytics',
    'CCIBOTS_PRIVPREV_VIRAL', 'FLOW_PER_USER', 'POWERAPPS_DEV')
# Ignored means outside the compliance policy; it does NOT mean free of charge.
$skuMap = @{
    SPE_E5 = 'Microsoft 365 E5'
    'Microsoft_365_E5_(no_Teams)' = 'Microsoft 365 E5 (No Teams)'
    'O365_w/o_Teams_Bundle_M5' = 'Microsoft 365 E5 EEA (No Teams)'
    SPE_E3 = 'Microsoft 365 E3'
    'Microsoft_365_E3_(no_Teams)' = 'Microsoft 365 E3 (No Teams)'
    'O365_w/o Teams Bundle_M3' = 'Microsoft 365 E3 EEA (No Teams)'
    ENTERPRISEPACK = 'Office 365 E3'
    ENTERPRISEPREMIUM = 'Office 365 E5'
    STANDARDPACK = 'Office 365 E1'
    EXCHANGESTANDARD = 'Exchange Online Plan 1'
    EXCHANGEENTERPRISE = 'Exchange Online Plan 2'
    EXCHANGEARCHIVE_ADDON = 'Exchange Online Archiving'
    ATP_ENTERPRISE = 'Microsoft Defender for Office 365 Plan 1'
    THREAT_INTELLIGENCE = 'Microsoft Defender for Office 365 Plan 2'
    IDENTITY_THREAT_PROTECTION = 'Microsoft Defender Suite'
    TVM_Premium_Add_on = 'Microsoft Defender Vulnerability Management Add-on'
    TVM_Premium_Standalone = 'Microsoft Defender Vulnerability Management (Standalone)'
    Microsoft_Teams_Enterprise_New = 'Microsoft Teams Enterprise'
    VISIOCLIENT = 'Visio Plan 2'
    PROJECTPROFESSIONAL = 'Project Plan 3'
    FLOW_FREE = 'Microsoft Power Automate Free'
    STREAM = 'Microsoft Stream'
    POWERAPPS_VIRAL = 'Microsoft Power Apps Plan 2 Trial'
    POWER_BI_STANDARD = 'Microsoft Fabric (Free)'
    Microsoft_Teams_Rooms_Pro = 'Microsoft Teams Rooms Pro'
    Microsoft_Teams_Rooms_Pro_without_Audio_Conferencing = 'Microsoft Teams Rooms Pro (without Audio Conferencing)'
    Microsoft_Teams_Rooms_Basic = 'Microsoft Teams Rooms Basic'
    Microsoft_Teams_Rooms_Basic_without_Audio_Conferencing = 'Microsoft Teams Rooms Basic (without Audio Conferencing)'
    Microsoft_Intune_Advanced_Analytics = 'Microsoft Intune Advanced Analytics'
    CCIBOTS_PRIVPREV_VIRAL = 'Microsoft Copilot Studio Viral Trial'
    FLOW_PER_USER = 'Power Automate per user plan'
    POWERAPPS_DEV = 'Microsoft PowerApps for Developer'
}

function Get-SkuName {
    param([string]$PartNumber)
    if ($skuMap.ContainsKey($PartNumber)) { return $skuMap[$PartNumber] }
    return "$PartNumber (unmapped)"
}

function Get-MailboxBytes {
    param([string]$Identity, [switch]$Archive)
    $stats = Get-EXOMailboxStatistics -Identity $Identity -Archive:$Archive -ErrorAction Stop
    if ($null -eq $stats -or $null -eq $stats.TotalItemSize) {
        throw 'Mailbox size was not returned.'
    }
    # Exchange can return a deserialized string, or a ByteQuantifiedSize value.
    $size = $stats.TotalItemSize
    if ($size.PSObject.Properties.Name -contains 'Value') { $size = $size.Value }
    if ($null -eq $size) { throw 'Mailbox size was empty.' }
    if ($size.PSObject.Methods.Name -contains 'ToBytes') { return [long]$size.ToBytes() }
    if ([string]$size -match '\(([0-9,\.\s\u00a0\u202f]+)\s+bytes\)') {
        return [long]($Matches[1] -replace '[^0-9]', '')
    }
    throw "Unrecognized mailbox size format: $size"
}

function Get-LicenseData {
    param($User, [hashtable]$SkuById)
    $assigned = @( $User.AssignedLicenses | Where-Object { $null -ne $_ } )
    $states = @( $User.LicenseAssignmentStates | Where-Object { $null -ne $_ } )
    $parts = @()
    $unknown = @()
    $disabled = @()
    $enabledPlans = @{}
    $sources = @()
    $errors = @()
    $incomplete = $false
    foreach ($license in $assigned) {
        $key = [string]$license.SkuId
        if (-not $SkuById.ContainsKey($key)) {
            $part = "UNKNOWN-SKU:$key"
            $unknown += $part
            $parts += $part
            $incomplete = $true
            continue
        }
        $sku = $SkuById[$key]
        $part = [string]$sku.SkuPartNumber
        $parts += $part
        if (-not $skuMap.ContainsKey($part)) { $unknown += $part }
        $disabledIds = @($license.DisabledPlans | ForEach-Object { [string]$_ })
        $enabledPlans[$part] = @($sku.ServicePlans | Where-Object {
            [string]$_.ServicePlanId -notin $disabledIds
        } | ForEach-Object { $_.ServicePlanName } | Sort-Object -Unique)
        $disabled += @($sku.ServicePlans | Where-Object {
            [string]$_.ServicePlanId -in $disabledIds
        } | ForEach-Object { "$part/$($_.ServicePlanName)" })
        if (@($states | Where-Object { [string]$_.SkuId -eq $key }).Count -eq 0) { $incomplete = $true }
    }
    $direct = $false
    $group = $false
    foreach ($state in $states) {
        $key = [string]$state.SkuId
        $part = if ($SkuById.ContainsKey($key)) { $SkuById[$key].SkuPartNumber } else { "UNKNOWN-SKU:$key" }
        $origin = if ([string]::IsNullOrWhiteSpace($state.AssignedByGroup)) { $direct = $true; 'Direct' }
                  else { $group = $true; "Group:$($state.AssignedByGroup)" }
        $sources += "$part=$origin [$($state.State)]"
        if ($state.State -ne 'Active' -or ($state.Error -and $state.Error -ne 'None')) {
            $errors += "$part ($origin): $($state.State) $($state.Error)"
        }
    }
    $method = if ($assigned.Count -eq 0 -and $states.Count -eq 0) { 'Unlicensed' }
              elseif ($incomplete -or $states.Count -eq 0) { 'Unknown' }
              elseif ($direct -and $group) { 'Mixed' }
              elseif ($group) { 'Group-Based' }
              elseif ($direct) { 'Direct' }
              else { 'Unknown' }
    return @{
        Parts = @($parts | Sort-Object -Unique); Unknown = @($unknown | Sort-Object -Unique)
        EnabledPlans = $enabledPlans; DisabledPlans = @($disabled | Sort-Object -Unique)
        Method = $method; Sources = @($sources); Errors = @($errors)
    }
}

function Test-LicenseCompliance {
    param([string]$Category, [hashtable]$LicenseData, $MailboxSizeBytes,
        [string]$HasArchive, $ArchiveSizeBytes, [bool]$LitigationHold,
        [bool]$OtherHold, [string[]]$DataErrors)
    $parts = @($LicenseData.Parts)
    $relevant = @($parts | Where-Object { $_ -notin $ignoredSkus })
    $e5 = @($parts | Where-Object { $_ -in $e5Skus })
    $e3 = @($parts | Where-Object { $_ -in $e3Skus })
    $plans = @($LicenseData.EnabledPlans.Values | ForEach-Object { $_ } | Sort-Object -Unique)
    $issues = @()
    $warnings = @()
    $review = $false
    if ($DataErrors.Count -gt 0) { $warnings += $DataErrors; $review = $true }
    if ($LicenseData.Unknown.Count -gt 0) {
        $warnings += "Unmapped SKU(s): $($LicenseData.Unknown -join ', ')"; $review = $true
    }
    if ($LicenseData.Method -eq 'Unknown') { $warnings += 'License assignment source unavailable.'; $review = $true }
    if ($LicenseData.Errors.Count -gt 0) { $issues += 'License assignment state requires correction.' }
    if ($LitigationHold -or $OtherHold) {
        $warnings += 'HOLD DETECTED: Do not remove licenses until Exchange/Purview entitlement and retention are verified.'
    }
    if ($HasArchive -eq 'Yes' -and $null -ne $ArchiveSizeBytes -and $ArchiveSizeBytes -lt 1GB) {
        $warnings += 'Archive is below 1 GB; review its purpose and retention requirements before making changes.'
    }

    switch ($Category) {
        'Standard User' {
            if ($e5.Count -eq 0) { $issues += 'Missing Microsoft 365 E5 license.' }
            if ($vmSku -notin $parts) { $issues += 'Missing Microsoft Defender Vulnerability Management Add-on.' }
            elseif ($vmPlan -notin @($LicenseData.EnabledPlans[$vmSku])) {
                $issues += 'Defender Vulnerability Management Add-on service plan is disabled or unavailable.'
            }
            if ($e3.Count -gt 0) {
                $issues += 'Legacy Microsoft 365 E3 assigned; review migration to E5 and service plan coverage.'
            }
            if ($e5.Count -gt 1) { $issues += 'Multiple Microsoft 365 E5 base licenses assigned.' }
            if ($e5.Count -gt 0 -and 'TEAMS1' -notin $plans) {
                if ($RequireTeams) { $issues += 'No enabled Teams service plan.' }
                else { $warnings += 'No enabled Teams service plan; verify whether Teams is required.' }
            }
            if ($e5.Count -gt 0) {
                $e5Plans = @($e5 | ForEach-Object { $LicenseData.EnabledPlans[$_] } | Sort-Object -Unique)
                foreach ($extra in @('EXCHANGESTANDARD','EXCHANGEENTERPRISE','IDENTITY_THREAT_PROTECTION',
                    'ATP_ENTERPRISE','THREAT_INTELLIGENCE','ENTERPRISEPACK','ENTERPRISEPREMIUM')) {
                    if ($extra -notin $parts) { continue }
                    $extraPlans = @($LicenseData.EnabledPlans[$extra])
                    $covered = @($extraPlans | Where-Object { $_ -notin $e5Plans }).Count -eq 0
                    if ($extraPlans.Count -gt 0 -and $covered) {
                        $issues += "Potential redundant license: $(Get-SkuName $extra). Enabled plan names overlap with E5. Verify service entitlement before changing licenses."
                    } else {
                        $warnings += "Additional license: $(Get-SkuName $extra). Check disabled or different service plans before making changes."
                        $review = $true
                    }
                }
            }
            if (@($parts | Where-Object { $_ -in $contractorSkus }).Count -gt 0 -and $e5.Count -eq 0) {
                $warnings += 'Contractor-style license detected. Verify EmployeeType or ContractorUPNs if this is an approved contractor.'
            }
        }
        'Contractor' {
            if (@($parts | Where-Object { $_ -in $contractorSkus }).Count -eq 0) {
                $issues += 'Missing contractor base license (Exchange Online Plan 1 or Office 365 E1).'
            }
            if ($e5.Count -gt 0 -or $e3.Count -gt 0) {
                $warnings += 'Contractor has an enterprise base license; verify approved exception.'; $review = $true
            }
            if ($null -ne $MailboxSizeBytes -and $MailboxSizeBytes -gt 50GB -and 'EXCHANGE_S_ENTERPRISE' -notin $plans) {
                $issues += 'Contractor mailbox exceeds 50 GB without an enabled Exchange Online Plan 2 service plan.'
            }
        }
        'Shared Mailbox' {
            $large = $null -ne $MailboxSizeBytes -and $MailboxSizeBytes -gt ($SharedMailboxThresholdGB * 1GB)
            $needsArchiveOrHold = $HasArchive -eq 'Yes' -or $LitigationHold
            $plan2 = 'EXCHANGE_S_ENTERPRISE' -in $plans
            $plan1Archive = ('EXCHANGE_S_STANDARD' -in $plans) -and ('EXCHANGEARCHIVE_ADDON' -in $parts) -and
                ('EXCHANGE_S_ARCHIVE_ADDON' -in $plans)
            if ($large -and -not $plan2) { $issues += 'Shared mailbox exceeds the configured size limit without an enabled Exchange Online Plan 2 service plan.' }
            if ($needsArchiveOrHold -and -not ($plan2 -or $plan1Archive)) {
                $issues += 'Shared mailbox archive or Litigation Hold requires Exchange Plan 2 or Plan 1 with Exchange Online Archiving.'
            }
            if ($e5.Count -gt 0 -or $e3.Count -gt 0) {
                $warnings += 'Shared mailbox has an enterprise suite; review whether standalone Exchange licensing is sufficient.'; $review = $true
            }
            if (-not $large -and -not $needsArchiveOrHold -and -not $OtherHold -and $null -ne $MailboxSizeBytes -and
                $HasArchive -eq 'No' -and $DataErrors.Count -eq 0 -and $relevant.Count -gt 0) {
                $warnings += 'Shared mailbox has licenses below the size limit without a detected archive or hold. Verify all Purview and service requirements before any change.'
                $review = $true
            }
            if ($OtherHold) { $review = $true }
        }
        'Disabled Account' {
            if ($parts.Count -gt 0) { $warnings += 'Disabled account retains licenses. Verify offboarding and retention requirements.'; $review = $true }
        }
        'Resource Mailbox' {
            $roomsPro = @($parts | Where-Object { $_ -in $roomsProSkus })
            if ($roomsPro.Count -eq 0) {
                if (@($parts | Where-Object { $_ -like 'UNKNOWN-SKU:*' }).Count -gt 0) {
                    $warnings += 'Cannot confirm Teams Rooms Pro assignment because a SKU could not be resolved.'
                    $review = $true
                } else {
                    $issues += 'Missing Microsoft Teams Rooms Pro license.'
                }
            } else {
                $roomsPlans = @($roomsPro | ForEach-Object { $LicenseData.EnabledPlans[$_] })
                if ('TEAMS1' -notin $roomsPlans) {
                    $issues += 'Microsoft Teams service plan is disabled or unavailable within Teams Rooms Pro.'
                }
                if ($roomsPro.Count -gt 1) { $issues += 'Multiple Teams Rooms Pro base licenses assigned.' }
            }
            $extra = @($relevant | Where-Object { $_ -notin $roomsProSkus })
            if ($extra.Count -gt 0) {
                $warnings += "Additional resource mailbox licenses: $($extra -join ', '). Verify business and retention requirements."
                $review = $true
            }
        }
        'Guest' {
            if ($parts.Count -gt 0) { $warnings += 'Licensed guest; verify approved business requirement.'; $review = $true }
        }
        'Excluded Account' { $warnings += 'Account is on the supplied exception list.'; $review = $true }
    }
    if ($Category -in @('Standard User','Contractor') -and $LitigationHold) {
        $holdEntitlement = ('EXCHANGE_S_ENTERPRISE' -in $plans) -or
            (('EXCHANGE_S_STANDARD' -in $plans) -and ('EXCHANGE_S_ARCHIVE_ADDON' -in $plans))
        if (-not $holdEntitlement) { $issues += 'Litigation Hold entitlement not detected; verify Exchange licensing.' }
    }
    $status = if ($issues.Count -gt 0) { 'Non-Compliant' } elseif ($review) { 'Review Required' } else { 'Compliant' }
    return @{ Status = $status; Issues = @($issues); Warnings = @($warnings) }
}

$graphConnected = $false
$exchangeConnected = $false
try {
    Write-Host '=== Microsoft 365 License Compliance Audit v5.1 ===' -ForegroundColor Cyan
    Connect-MgGraph -Scopes 'User.Read.All','Directory.Read.All' -NoWelcome -ErrorAction Stop | Out-Null
    $graphConnected = $true
    Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop | Out-Null
    $exchangeConnected = $true

    Write-Host 'Retrieving tenant SKUs, users and mailbox properties...' -ForegroundColor Yellow
    $tenantSkus = @(Get-MgSubscribedSku -All -ErrorAction Stop)
    $skuById = @{}
    foreach ($sku in $tenantSkus) { $skuById[[string]$sku.SkuId] = $sku }
    $allUsers = @(Get-MgUser -All -Property Id,UserPrincipalName,DisplayName,AssignedLicenses,LicenseAssignmentStates,UserType,AccountEnabled,EmployeeType -ErrorAction Stop)
    $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -PropertySets Minimum,Archive,Hold -ErrorAction Stop)
    $mailboxById = @{}
    $mailboxByUpn = @{}
    foreach ($mailbox in $mailboxes) {
        if ($mailbox.ExternalDirectoryObjectId) { $mailboxById[[string]$mailbox.ExternalDirectoryObjectId] = $mailbox }
        if ($mailbox.UserPrincipalName) { $mailboxByUpn[[string]$mailbox.UserPrincipalName] = $mailbox }
    }
    $results = [System.Collections.Generic.List[PSCustomObject]]::new()
    $counter = 0
    $matchedResourceMailboxes = @{}
    foreach ($user in $allUsers) {
        $counter++
        $upn = [string]$user.UserPrincipalName
        Write-Progress -Activity 'Auditing License Compliance' -Status "$counter of $($allUsers.Count): $upn" -PercentComplete (100 * $counter / $allUsers.Count)
        $mailbox = $null
        if ($mailboxById.ContainsKey([string]$user.Id)) { $mailbox = $mailboxById[[string]$user.Id] }
        elseif ($mailboxByUpn.ContainsKey($upn)) { $mailbox = $mailboxByUpn[$upn] }
        $recipientType = if ($null -ne $mailbox) { [string]$mailbox.RecipientTypeDetails } else { '' }
        if ($recipientType -in @('SharedMailbox','RoomMailbox','EquipmentMailbox')) {
            $matchedResourceMailboxes[[string]$mailbox.UserPrincipalName] = $true
            if ($recipientType -eq 'SharedMailbox' -and $SkipSharedMailboxCheck) { continue }
        }
        $data = Get-LicenseData -User $user -SkuById $skuById
        # Mailbox type takes priority over account sign-in state.
        $category = if ($recipientType -eq 'SharedMailbox') { 'Shared Mailbox' }
            elseif ($upn -in $ExcludedUPNs) { 'Excluded Account' }
            elseif ($recipientType -in @('RoomMailbox','EquipmentMailbox')) { 'Resource Mailbox' }
            elseif ($user.UserType -eq 'Guest') { 'Guest' }
            elseif ($user.AccountEnabled -eq $false) { 'Disabled Account' }
            elseif ($upn -in $ContractorUPNs -or $user.EmployeeType -in $ContractorEmployeeTypes) { 'Contractor' }
            else { 'Standard User' }
        if ($category -in @('Guest','Resource Mailbox','Disabled Account') -and $data.Parts.Count -eq 0 -and $data.Errors.Count -eq 0 -and $data.Method -eq 'Unlicensed' -and $null -eq $mailbox) { continue }
        $errors = @()
        $sizeBytes = $null
        $archiveBytes = $null
        $hasArchive = 'No'
        $litigationHold = $false
        $otherHold = $false
        if ($null -eq $user.AccountEnabled) { $errors += 'Account sign-in status unavailable.' }
        if ($null -ne $mailbox) {
            $litigationHold = $mailbox.LitigationHoldEnabled -eq $true
            $otherHold = ($mailbox.ComplianceTagHoldApplied -eq $true) -or ($mailbox.DelayHoldApplied -eq $true) -or
                (@($mailbox.InPlaceHolds | Where-Object { $_ }).Count -gt 0)
            if ($null -eq $mailbox.LitigationHoldEnabled) { $errors += 'Litigation Hold status unavailable.' }
            if ($null -eq $mailbox.ArchiveGuid) {
                $hasArchive = 'Unknown'
                $errors += 'Archive status unavailable.'
            } else {
                $hasArchive = if ([string]$mailbox.ArchiveGuid -ne '' -and [string]$mailbox.ArchiveGuid -ne [string][guid]::Empty) { 'Yes' } else { 'No' }
            }
            try { $sizeBytes = Get-MailboxBytes -Identity $upn }
            catch { $errors += "Primary mailbox statistics unavailable: $($_.Exception.Message)" }
            if ($hasArchive -eq 'Yes') {
                try { $archiveBytes = Get-MailboxBytes -Identity $upn -Archive }
                catch { $errors += "Archive statistics unavailable: $($_.Exception.Message)" }
            }
        }
        $compliance = Test-LicenseCompliance -Category $category -LicenseData $data -MailboxSizeBytes $sizeBytes -HasArchive $hasArchive -ArchiveSizeBytes $archiveBytes -LitigationHold $litigationHold -OtherHold $otherHold -DataErrors $errors
        $relevant = @($data.Parts | Where-Object { $_ -notin $ignoredSkus })
        $results.Add([PSCustomObject]@{
            UserPrincipalName = $upn
            DisplayName = $user.DisplayName
            UserType = $category
            HasMailbox = ($null -ne $mailbox)
            MailboxSizeGB = if ($null -ne $sizeBytes) { [math]::Round($sizeBytes / 1GB, 2) } else { $null }
            HasArchive = $hasArchive
            ArchiveSizeGB = if ($null -ne $archiveBytes) { [math]::Round($archiveBytes / 1GB, 2) } else { $null }
            LitigationHold = $litigationHold
            LicenseAssignment = $data.Method
            Licenses = (@($relevant | ForEach-Object { Get-SkuName $_ }) -join '; ')
            AllLicenses = (@($data.Parts | ForEach-Object { Get-SkuName $_ }) -join '; ')
            Status = $compliance.Status
            Issues = ($compliance.Issues -join ' | ')
            Warnings = ($compliance.Warnings -join ' | ')
            AccountEnabled = $user.AccountEnabled
            EmployeeType = $user.EmployeeType
            RecipientTypeDetails = $recipientType
            OtherHold = $otherHold
            SkuPartNumbers = ($data.Parts -join '; ')
            LicenseAssignmentSources = ($data.Sources -join ' | ')
            LicenseAssignmentErrors = ($data.Errors -join ' | ')
            DisabledServicePlans = ($data.DisabledPlans -join '; ')
            DataErrors = ($errors -join ' | ')
        })
    }
    Write-Progress -Activity 'Auditing License Compliance' -Completed
    foreach ($mailbox in @($mailboxes | Where-Object { $_.RecipientTypeDetails -in @('SharedMailbox','RoomMailbox','EquipmentMailbox') })) {
        if ($mailbox.RecipientTypeDetails -eq 'SharedMailbox' -and $SkipSharedMailboxCheck) { continue }
        if (-not $matchedResourceMailboxes.ContainsKey([string]$mailbox.UserPrincipalName)) {
                $unmatchedCategory = if ($mailbox.RecipientTypeDetails -eq 'SharedMailbox') { 'Shared Mailbox' } else { 'Resource Mailbox' }
                $results.Add([PSCustomObject]@{
                    UserPrincipalName = $mailbox.UserPrincipalName; DisplayName = $mailbox.DisplayName
                    UserType = $unmatchedCategory; HasMailbox = $true; MailboxSizeGB = $null; HasArchive = 'Unknown'
                    ArchiveSizeGB = $null; LitigationHold = $null; LicenseAssignment = 'Unknown'; Licenses = ''; AllLicenses = ''
                    Status = 'Review Required'; Issues = ''; Warnings = 'No matching Graph user; verify mailbox and license details.'
                    AccountEnabled = $null; EmployeeType = ''; RecipientTypeDetails = [string]$mailbox.RecipientTypeDetails; OtherHold = $null
                    SkuPartNumbers = ''; LicenseAssignmentSources = ''; LicenseAssignmentErrors = ''; DisabledServicePlans = ''
                    DataErrors = 'No matching Graph user.'
                })
        }
    }
    if ($results.Count -eq 0) { Write-Warning 'No accounts matched the audit; no CSV was written.'; return }
    $results | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Host "Audit complete. Accounts: $($results.Count)" -ForegroundColor Cyan
    $results | Group-Object Status | Select-Object Name,Count | Format-Table -AutoSize | Out-Host
    $results | Group-Object UserType | Select-Object Name,Count | Format-Table -AutoSize | Out-Host
    $results | Group-Object LicenseAssignment | Select-Object Name,Count | Format-Table -AutoSize | Out-Host
    $results | Where-Object { $_.Status -ne 'Compliant' } | Select-Object -First 10 UserPrincipalName,UserType,Status,Issues,Warnings | Format-Table -Wrap | Out-Host
    Write-Host "Report saved to: $OutputPath" -ForegroundColor Green
    Write-Host 'Read-only audit. Verify service entitlement and retention before any license changes.' -ForegroundColor Yellow
}
catch {
    Write-Error -ErrorRecord $_
    throw
}
finally {
    if ($DisconnectWhenFinished) {
        if ($graphConnected) { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null }
        if ($exchangeConnected) { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue }
    }
}
