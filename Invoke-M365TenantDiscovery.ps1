#Requires -Version 5.1
<#
.SYNOPSIS
    Comprehensive interactive M365 tenant discovery script for M&A projects.

.DESCRIPTION
    Performs deep discovery across all M365 workloads and services including:
    Azure AD/Entra ID, Exchange Online, SharePoint Online, Microsoft Teams,
    Security & Compliance, Intune/Endpoint Manager, and Licensing.
    Generates HTML and CSV reports suitable for M&A due diligence.

.PARAMETER TenantName
    Display name for the tenant (used in report headers).

.PARAMETER OutputPath
    Path to save reports. Defaults to .\M365Discovery_<date>.

.PARAMETER SkipModuleCheck
    Skip prerequisite module validation (faster startup if modules already present).

.EXAMPLE
    .\Invoke-M365TenantDiscovery.ps1
    .\Invoke-M365TenantDiscovery.ps1 -TenantName "Contoso" -OutputPath "C:\Reports\Contoso"

.NOTES
    Required modules: Microsoft.Graph, ExchangeOnlineManagement,
                      MicrosoftTeams, PnP.PowerShell, Microsoft.Online.SharePoint.PowerShell
    Author: M365 Discovery Tool
    Version: 2.0
#>

[CmdletBinding()]
param(
    [string]$TenantName = "",
    [string]$OutputPath = "",
    [switch]$SkipModuleCheck
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Continue"
$script:DiscoveryVersion = "2.0"
$script:StartTime = Get-Date
$script:ReportDate = Get-Date -Format "yyyy-MM-dd HH:mm"
$script:ReportDateFile = Get-Date -Format "yyyyMMdd_HHmm"

#region ── COLOUR HELPERS ──────────────────────────────────────────────────────
function Write-Header {
    param([string]$Text)
    $line = "=" * 72
    Write-Host "`n$line" -ForegroundColor Cyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host "$line" -ForegroundColor Cyan
}
function Write-Section {
    param([string]$Text)
    Write-Host "`n  >> $Text" -ForegroundColor Yellow
}
function Write-OK   { param([string]$Text) Write-Host "  [OK]   $Text" -ForegroundColor Green }
function Write-WARN { param([string]$Text) Write-Host "  [WARN] $Text" -ForegroundColor Yellow }
function Write-FAIL { param([string]$Text) Write-Host "  [FAIL] $Text" -ForegroundColor Red }
function Write-INFO { param([string]$Text) Write-Host "  [INFO] $Text" -ForegroundColor Gray }
function Write-SKIP { param([string]$Text) Write-Host "  [SKIP] $Text" -ForegroundColor DarkGray }
#endregion

#region ── MODULE MANAGEMENT ──────────────────────────────────────────────────
$script:RequiredModules = @(
    @{ Name = "Microsoft.Graph";                              MinVersion = "2.0.0" }
    @{ Name = "ExchangeOnlineManagement";                     MinVersion = "3.0.0" }
    @{ Name = "MicrosoftTeams";                               MinVersion = "5.0.0" }
    @{ Name = "PnP.PowerShell";                               MinVersion = "2.0.0" }
    @{ Name = "Microsoft.Online.SharePoint.PowerShell";        MinVersion = "16.0.0" }
)

function Test-RequiredModules {
    Write-Header "Prerequisite Module Check"
    $missing = @()
    foreach ($mod in $script:RequiredModules) {
        $installed = Get-Module -Name $mod.Name -ListAvailable |
                     Sort-Object Version -Descending | Select-Object -First 1
        if ($installed -and $installed.Version -ge [version]$mod.MinVersion) {
            Write-OK "$($mod.Name) v$($installed.Version)"
        } else {
            Write-WARN "$($mod.Name) not found or below v$($mod.MinVersion)"
            $missing += $mod.Name
        }
    }
    if ($missing.Count -gt 0) {
        Write-Host "`n  Missing modules: $($missing -join ', ')" -ForegroundColor Red
        $install = Read-Host "`n  Install missing modules now? (Y/N)"
        if ($install -eq 'Y') {
            foreach ($m in $missing) {
                Write-INFO "Installing $m ..."
                try {
                    Install-Module -Name $m -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                    Write-OK "$m installed."
                } catch {
                    Write-FAIL "Failed to install $m : $_"
                }
            }
        } else {
            Write-WARN "Proceeding without all modules — some workloads may be skipped."
        }
    } else {
        Write-OK "All prerequisite modules satisfied."
    }
}
#endregion

#region ── CONNECTION MANAGEMENT ──────────────────────────────────────────────
$script:Connections = @{
    Graph       = $false
    EXO         = $false
    Teams       = $false
    SPO         = $false
    SCC         = $false
}

function Connect-AllServices {
    param([string]$AdminUPN)
    Write-Header "Connecting to M365 Services"

    # Microsoft Graph (covers Entra ID, Intune, etc.)
    Write-Section "Microsoft Graph"
    try {
        $graphScopes = @(
            "Organization.Read.All", "User.Read.All", "Group.Read.All",
            "Directory.Read.All", "Policy.Read.All", "RoleManagement.Read.All",
            "AuditLog.Read.All", "Reports.Read.All", "SecurityEvents.Read.All",
            "DeviceManagementConfiguration.Read.All", "DeviceManagementManagedDevices.Read.All",
            "Application.Read.All", "IdentityRiskyUser.Read.All",
            "PrivilegedAccess.Read.AzureAD", "EntitlementManagement.Read.All",
            "TeamsAppInstallation.ReadForUser.All", "InformationProtectionPolicy.Read.All"
        )
        Connect-MgGraph -Scopes $graphScopes -NoWelcome -ErrorAction Stop
        $script:Connections.Graph = $true
        $org = Get-MgOrganization
        $script:TenantId   = $org.Id
        $script:TenantDisplayName = $org.DisplayName
        if ($script:ReportTenantName -eq "") { $script:ReportTenantName = $org.DisplayName }
        Write-OK "Graph connected — Tenant: $($org.DisplayName) ($($org.Id))"
    } catch {
        Write-FAIL "Graph connection failed: $_"
    }

    # Exchange Online
    Write-Section "Exchange Online"
    try {
        Connect-ExchangeOnline -UserPrincipalName $AdminUPN -ShowBanner:$false -ErrorAction Stop
        $script:Connections.EXO = $true
        Write-OK "Exchange Online connected."
    } catch {
        Write-FAIL "Exchange Online connection failed: $_"
    }

    # Security & Compliance Center
    Write-Section "Security & Compliance Center"
    try {
        Connect-IPPSSession -UserPrincipalName $AdminUPN -ShowBanner:$false -ErrorAction Stop
        $script:Connections.SCC = $true
        Write-OK "Security & Compliance Center connected."
    } catch {
        Write-FAIL "Security & Compliance connection failed: $_"
    }

    # Microsoft Teams
    Write-Section "Microsoft Teams"
    try {
        Connect-MicrosoftTeams -ErrorAction Stop | Out-Null
        $script:Connections.Teams = $true
        Write-OK "Teams connected."
    } catch {
        Write-FAIL "Teams connection failed: $_"
    }

    # SharePoint Online
    Write-Section "SharePoint Online"
    try {
        $spAdminUrl = "https://$($script:ReportTenantName.ToLower() -replace '\s','').sharepoint.com"
        $spAdminUrl = Read-Host "  Enter SharePoint Admin URL (e.g. https://contoso-admin.sharepoint.com)"
        Connect-SPOService -Url $spAdminUrl -ErrorAction Stop
        $script:Connections.SPO = $true
        Write-OK "SharePoint Online connected."
    } catch {
        Write-FAIL "SharePoint Online connection failed: $_"
    }

    # Summary
    Write-Host "`n  Connection Summary:" -ForegroundColor Cyan
    foreach ($svc in $script:Connections.GetEnumerator()) {
        if ($svc.Value) { Write-OK $svc.Key } else { Write-WARN "$($svc.Key) - NOT connected" }
    }
}
#endregion

#region ── OUTPUT SETUP ───────────────────────────────────────────────────────
$script:ReportData    = [ordered]@{}   # section => array of PSCustomObjects
$script:HTMLSections  = [System.Collections.Generic.List[string]]::new()
$script:ReportTenantName = $TenantName

function Initialize-OutputPath {
    if ($OutputPath -eq "") {
        $OutputPath = Join-Path $PSScriptRoot "M365Discovery_$script:ReportDateFile"
    }
    if (-not (Test-Path $OutputPath)) {
        New-Item -Path $OutputPath -ItemType Directory | Out-Null
    }
    $script:OutputPath = $OutputPath
    Write-OK "Output path: $script:OutputPath"
}

function Export-SectionCSV {
    param([string]$Section, [array]$Data)
    if ($Data -and $Data.Count -gt 0) {
        $safe = $Section -replace '[^\w]', '_'
        $Data | Export-Csv -Path "$script:OutputPath\$safe.csv" -NoTypeInformation -Force
    }
}

function ConvertTo-HtmlTable {
    param([array]$Data, [string]$Caption = "")
    if (-not $Data -or $Data.Count -eq 0) { return "<p><em>No data found.</em></p>" }
    $frag = $Data | ConvertTo-Html -Fragment -PreContent $(if ($Caption) { "<h4>$Caption</h4>" } else { "" })
    # Zebra stripe via inline style on odd rows — simple approach
    return ($frag | Out-String)
}

function Add-HTMLSection {
    param(
        [string]$SectionId,
        [string]$Title,
        [string]$Icon,
        [string]$BodyHtml
    )
    $nav = "<li><a href='#$SectionId'>$Icon $Title</a></li>"
    $script:HTMLNav += $nav
    $block = @"
<section id="$SectionId" class="discovery-section">
  <h2>$Icon $Title</h2>
  $BodyHtml
</section>
"@
    $script:HTMLSections.Add($block)
}
$script:HTMLNav = ""
#endregion

#region ── DISCOVERY FUNCTIONS ────────────────────────────────────────────────

# ── 1. TENANT OVERVIEW ───────────────────────────────────────────────────────
function Get-TenantOverview {
    Write-Header "1 · Tenant Overview"
    $body = ""

    if (-not $script:Connections.Graph) { Write-SKIP "Graph not connected"; return }

    try {
        Write-Section "Organization Details"
        $org = Get-MgOrganization
        $verifiedDomains = $org.VerifiedDomains | Select-Object Name, IsDefault, IsInitial,
            @{N='Types';E={$_.Capabilities}}
        $tenantInfo = [PSCustomObject][ordered]@{
            'Tenant Name'         = $org.DisplayName
            'Tenant ID'          = $org.Id
            'Country'            = $org.CountryLetterCode
            'Created Date'       = $org.CreatedDateTime
            'Technical Notification' = ($org.TechnicalNotificationMails -join "; ")
            'On-Premises Sync'   = $org.OnPremisesSyncEnabled
            'Directory Size Quota Used' = "$([math]::Round($org.DirectorySizeQuota.Used/1000,1))K / $([math]::Round($org.DirectorySizeQuota.Total/1000,1))K"
        }
        Write-OK "Org: $($org.DisplayName) | Tenant: $($org.Id)"

        # Verified Domains
        Write-Section "Verified Domains ($($verifiedDomains.Count))"
        $verifiedDomains | ForEach-Object { Write-INFO "$($_.Name) $(if($_.IsDefault){'[DEFAULT]'}) $(if($_.IsInitial){'[INITIAL]'})" }

        Export-SectionCSV "01_TenantOverview"   @($tenantInfo)
        Export-SectionCSV "01_VerifiedDomains"  $verifiedDomains

        $body += "<h3>Organization Details</h3>"
        $body += ConvertTo-HtmlTable @($tenantInfo)
        $body += "<h3>Verified Domains</h3>"
        $body += ConvertTo-HtmlTable $verifiedDomains
        $script:ReportData['TenantOverview'] = @($tenantInfo)
        $script:ReportData['VerifiedDomains'] = $verifiedDomains
    } catch { Write-FAIL "Tenant overview error: $_" }

    # Subscriptions / Licenses
    try {
        Write-Section "Subscriptions & Licenses"
        $subs = Get-MgSubscribedSku | Select-Object SkuPartNumber,
            @{N='FriendlyName';E={$_.SkuPartNumber}},
            @{N='Assigned';E={$_.ConsumedUnits}},
            @{N='Available';E={$_.PrepaidUnits.Enabled - $_.ConsumedUnits}},
            @{N='Total';E={$_.PrepaidUnits.Enabled}},
            @{N='Suspended';E={$_.PrepaidUnits.Suspended}},
            @{N='AppliesTo';E={$_.AppliesTo}},
            @{N='CapabilityStatus';E={$_.CapabilityStatus}}
        $subs | ForEach-Object {
            Write-INFO "$($_.SkuPartNumber): $($_.Assigned)/$($_.Total) assigned"
        }
        Export-SectionCSV "01_Licenses" $subs
        $body += "<h3>Subscriptions &amp; Licenses</h3>"
        $body += ConvertTo-HtmlTable $subs
        $script:ReportData['Licenses'] = $subs
    } catch { Write-FAIL "License retrieval error: $_" }

    Add-HTMLSection -SectionId "tenant-overview" -Title "Tenant Overview" -Icon "&#127968;" -BodyHtml $body
}

# ── 2. AZURE AD / ENTRA ID ───────────────────────────────────────────────────
function Get-EntraIDDiscovery {
    Write-Header "2 · Azure AD / Entra ID"
    $body = ""
    if (-not $script:Connections.Graph) { Write-SKIP "Graph not connected"; return }

    # Users
    try {
        Write-Section "Users"
        $users = Get-MgUser -All -Property Id,DisplayName,UserPrincipalName,AccountEnabled,
            UserType,CreatedDateTime,LastPasswordChangeDateTime,
            OnPremisesSyncEnabled,OnPremisesDistinguishedName,
            AssignedLicenses,Department,JobTitle,UsageLocation,Mail,
            SignInActivity -ErrorAction SilentlyContinue |
            Select-Object DisplayName, UserPrincipalName,
                @{N='AccountEnabled';E={$_.AccountEnabled}},
                @{N='UserType';E={$_.UserType}},
                @{N='LicenseCount';E={$_.AssignedLicenses.Count}},
                Department, JobTitle, UsageLocation,
                @{N='OnPremSync';E={$_.OnPremisesSyncEnabled}},
                CreatedDateTime,
                @{N='LastPwdChange';E={$_.LastPasswordChangeDateTime}},
                @{N='LastSignIn';E={try{$_.SignInActivity.LastSignInDateTime}catch{''}}},
                Mail

        $total    = $users.Count
        $enabled  = ($users | Where-Object { $_.AccountEnabled }).Count
        $disabled = $total - $enabled
        $guests   = ($users | Where-Object { $_.UserType -eq 'Guest' }).Count
        $members  = ($users | Where-Object { $_.UserType -eq 'Member' }).Count
        $synced   = ($users | Where-Object { $_.OnPremSync }).Count
        $licensed = ($users | Where-Object { $_.LicenseCount -gt 0 }).Count

        Write-OK "Total Users: $total | Enabled: $enabled | Disabled: $disabled"
        Write-INFO "Members: $members | Guests: $guests | On-Prem Synced: $synced | Licensed: $licensed"

        $userSummary = [PSCustomObject][ordered]@{
            'Total Users'      = $total
            'Enabled'          = $enabled
            'Disabled'         = $disabled
            'Members'          = $members
            'Guests'           = $guests
            'On-Premises Synced' = $synced
            'Licensed Users'   = $licensed
        }
        Export-SectionCSV "02_Users"       $users
        Export-SectionCSV "02_UserSummary" @($userSummary)
        $body += "<h3>User Summary</h3>"
        $body += ConvertTo-HtmlTable @($userSummary)
        $body += "<h3>All Users ($total)</h3>"
        $body += ConvertTo-HtmlTable ($users | Select-Object -First 500)
        if ($users.Count -gt 500) { $body += "<p><em>Showing first 500 of $($users.Count). See CSV for full list.</em></p>" }
        $script:ReportData['Users'] = $users
    } catch { Write-FAIL "User discovery error: $_" }

    # Groups
    try {
        Write-Section "Groups"
        $groups = Get-MgGroup -All -Property Id,DisplayName,GroupTypes,
            SecurityEnabled,MailEnabled,Mail,
            OnPremisesSyncEnabled,MembershipRule,Description,
            CreatedDateTime,Visibility |
            Select-Object DisplayName, Mail,
                @{N='Type';E={
                    if ($_.GroupTypes -contains 'Unified') { 'Microsoft 365' }
                    elseif ($_.SecurityEnabled -and -not $_.MailEnabled) { 'Security' }
                    elseif ($_.SecurityEnabled -and $_.MailEnabled) { 'Mail-Enabled Security' }
                    else { 'Distribution' }
                }},
                @{N='Dynamic';E={$_.GroupTypes -contains 'DynamicMembership'}},
                @{N='OnPremSync';E={$_.OnPremisesSyncEnabled}},
                Visibility, CreatedDateTime, Description

        $grpSummary = $groups | Group-Object Type | Select-Object Name, Count |
                      Sort-Object Count -Descending
        Write-OK "Total Groups: $($groups.Count)"
        $grpSummary | ForEach-Object { Write-INFO "$($_.Name): $($_.Count)" }

        Export-SectionCSV "02_Groups"        $groups
        Export-SectionCSV "02_GroupSummary"  $grpSummary
        $body += "<h3>Group Summary</h3>"
        $body += ConvertTo-HtmlTable $grpSummary
        $body += "<h3>All Groups ($($groups.Count))</h3>"
        $body += ConvertTo-HtmlTable ($groups | Select-Object -First 300)
        $script:ReportData['Groups'] = $groups
    } catch { Write-FAIL "Group discovery error: $_" }

    # Conditional Access Policies
    try {
        Write-Section "Conditional Access Policies"
        $caPolicies = Get-MgIdentityConditionalAccessPolicy -All |
            Select-Object DisplayName, State,
                @{N='Users';E={
                    $u = $_.Conditions.Users
                    "Incl:$($u.IncludeUsers -join ',') Excl:$($u.ExcludeUsers -join ',')"
                }},
                @{N='Applications';E={
                    $a = $_.Conditions.Applications
                    "Incl:$($a.IncludeApplications -join ',')"
                }},
                @{N='GrantControls';E={$_.GrantControls.BuiltInControls -join ', '}},
                @{N='SessionControls';E={
                    $s = $_.SessionControls
                    $parts = @()
                    if ($s.SignInFrequency) { $parts += "SIF:$($s.SignInFrequency.Value)$($s.SignInFrequency.Type)" }
                    if ($s.PersistentBrowser) { $parts += "Browser:$($s.PersistentBrowser.Mode)" }
                    $parts -join '; '
                }},
                CreatedDateTime, ModifiedDateTime

        Write-OK "Conditional Access Policies: $($caPolicies.Count)"
        $caPolicies | ForEach-Object { Write-INFO "$($_.DisplayName) [$($_.State)]" }

        Export-SectionCSV "02_ConditionalAccess" $caPolicies
        $body += "<h3>Conditional Access Policies ($($caPolicies.Count))</h3>"
        $body += ConvertTo-HtmlTable $caPolicies
        $script:ReportData['ConditionalAccess'] = $caPolicies
    } catch { Write-FAIL "Conditional Access error: $_" }

    # MFA Status via Registration Details
    try {
        Write-Section "MFA / Authentication Methods Registration"
        $mfaRegs = Get-MgReportAuthenticationMethodUserRegistrationDetail -All |
            Select-Object UserDisplayName, UserPrincipalName, UserType,
                @{N='MFARegistered';E={$_.IsMfaRegistered}},
                @{N='MFACapable';E={$_.IsMfaCapable}},
                @{N='SSPRRegistered';E={$_.IsSsprRegistered}},
                @{N='MethodsRegistered';E={$_.MethodsRegistered -join '; '}}

        $mfaRegistered  = ($mfaRegs | Where-Object { $_.MFARegistered }).Count
        $mfaNotReg      = ($mfaRegs | Where-Object { -not $_.MFARegistered }).Count
        $mfaSummary = [PSCustomObject][ordered]@{
            'Total Users Reported' = $mfaRegs.Count
            'MFA Registered'       = $mfaRegistered
            'MFA NOT Registered'   = $mfaNotReg
            'SSPR Registered'      = ($mfaRegs | Where-Object { $_.SSPRRegistered }).Count
        }
        Write-OK "MFA Registered: $mfaRegistered | NOT Registered: $mfaNotReg"

        Export-SectionCSV "02_MFARegistration" $mfaRegs
        $body += "<h3>MFA Registration Summary</h3>"
        $body += ConvertTo-HtmlTable @($mfaSummary)
        $body += "<h3>User MFA Details (first 500)</h3>"
        $body += ConvertTo-HtmlTable ($mfaRegs | Select-Object -First 500)
        $script:ReportData['MFARegistration'] = $mfaRegs
    } catch { Write-WARN "MFA registration details: $_" }

    # App Registrations
    try {
        Write-Section "App Registrations"
        $apps = Get-MgApplication -All |
            Select-Object DisplayName, AppId, CreatedDateTime,
                @{N='SignInAudience';E={$_.SignInAudience}},
                @{N='ExpiringCreds';E={
                    $expired = ($_.PasswordCredentials | Where-Object {$_.EndDateTime -lt (Get-Date)}).Count
                    $expiring90 = ($_.PasswordCredentials | Where-Object {$_.EndDateTime -lt (Get-Date).AddDays(90) -and $_.EndDateTime -gt (Get-Date)}).Count
                    "Expired:$expired Expiring90d:$expiring90"
                }},
                @{N='PasswordCredCount';E={$_.PasswordCredentials.Count}},
                @{N='CertCredCount';E={$_.KeyCredentials.Count}}

        Write-OK "App Registrations: $($apps.Count)"
        Export-SectionCSV "02_AppRegistrations" $apps
        $body += "<h3>App Registrations ($($apps.Count))</h3>"
        $body += ConvertTo-HtmlTable $apps
        $script:ReportData['AppRegistrations'] = $apps
    } catch { Write-FAIL "App registration error: $_" }

    # Directory Roles
    try {
        Write-Section "Privileged Directory Roles"
        $roleAssignments = @()
        $roles = Get-MgDirectoryRole -All
        foreach ($role in $roles) {
            try {
                $members = Get-MgDirectoryRoleMember -DirectoryRoleId $role.Id -All
                foreach ($m in $members) {
                    $roleAssignments += [PSCustomObject][ordered]@{
                        'Role'        = $role.DisplayName
                        'MemberName'  = $m.AdditionalProperties['displayName']
                        'MemberUPN'   = $m.AdditionalProperties['userPrincipalName']
                        'MemberType'  = $m.AdditionalProperties['@odata.type']
                    }
                }
            } catch {}
        }
        Write-OK "Role Assignments: $($roleAssignments.Count) across $($roles.Count) roles"

        Export-SectionCSV "02_DirectoryRoles" $roleAssignments
        $body += "<h3>Privileged Directory Role Assignments ($($roleAssignments.Count))</h3>"
        $body += ConvertTo-HtmlTable $roleAssignments
        $script:ReportData['DirectoryRoles'] = $roleAssignments
    } catch { Write-FAIL "Directory roles error: $_" }

    Add-HTMLSection -SectionId "entra-id" -Title "Azure AD / Entra ID" -Icon "&#128100;" -BodyHtml $body
}

# ── 3. EXCHANGE ONLINE ───────────────────────────────────────────────────────
function Get-ExchangeOnlineDiscovery {
    Write-Header "3 · Exchange Online"
    $body = ""
    if (-not $script:Connections.EXO) { Write-SKIP "Exchange Online not connected"; return }

    # Mailbox Summary
    try {
        Write-Section "Mailboxes"
        $mailboxes = Get-Mailbox -ResultSize Unlimited |
            Select-Object DisplayName, UserPrincipalName, PrimarySmtpAddress,
                RecipientTypeDetails, ArchiveStatus,
                @{N='TotalItemSizeMB';E={
                    try {
                        $stats = Get-MailboxStatistics $_.Identity -ErrorAction SilentlyContinue
                        [math]::Round($stats.TotalItemSize.Value.ToMB(), 1)
                    } catch { 0 }
                }},
                ProhibitSendReceiveQuota, RetainDeletedItemsFor,
                LitigationHoldEnabled, SingleItemRecoveryEnabled,
                @{N='ForwardingAddress';E={if($_.ForwardingSmtpAddress){$_.ForwardingSmtpAddress}else{$_.ForwardingAddress}}},
                HiddenFromAddressListsEnabled, Languages

        $mbSummary = $mailboxes | Group-Object RecipientTypeDetails |
                     Select-Object Name, Count | Sort-Object Count -Descending

        $litHold     = ($mailboxes | Where-Object { $_.LitigationHoldEnabled }).Count
        $archEnabled = ($mailboxes | Where-Object { $_.ArchiveStatus -eq 'Active' }).Count
        $forwarding  = ($mailboxes | Where-Object { $_.ForwardingAddress -ne $null }).Count
        $hidden      = ($mailboxes | Where-Object { $_.HiddenFromAddressListsEnabled }).Count

        Write-OK "Total Mailboxes: $($mailboxes.Count)"
        $mbSummary | ForEach-Object { Write-INFO "$($_.Name): $($_.Count)" }
        Write-INFO "Litigation Hold: $litHold | Archive Active: $archEnabled | Forwarding: $forwarding | Hidden: $hidden"

        Export-SectionCSV "03_Mailboxes"       $mailboxes
        Export-SectionCSV "03_MailboxSummary"  $mbSummary
        $body += "<h3>Mailbox Summary</h3>"
        $body += ConvertTo-HtmlTable $mbSummary
        $body += "<h3>Mailbox Details ($($mailboxes.Count))</h3>"
        $body += ConvertTo-HtmlTable ($mailboxes | Select-Object -First 500)
        if ($mailboxes.Count -gt 500) { $body += "<p><em>Showing first 500. See CSV for full list.</em></p>" }
        $script:ReportData['Mailboxes'] = $mailboxes
    } catch { Write-FAIL "Mailbox discovery error: $_" }

    # Distribution & Mail-Enabled Groups
    try {
        Write-Section "Distribution & Mail-Enabled Groups"
        $distGroups = Get-DistributionGroup -ResultSize Unlimited |
            Select-Object DisplayName, PrimarySmtpAddress, RecipientTypeDetails,
                @{N='MemberCount';E={ (Get-DistributionGroupMember -Identity $_.Identity -ResultSize Unlimited).Count }},
                ManagedBy, HiddenFromAddressListsEnabled, RequireSenderAuthenticationEnabled

        Write-OK "Distribution Groups: $($distGroups.Count)"
        Export-SectionCSV "03_DistributionGroups" $distGroups
        $body += "<h3>Distribution Groups ($($distGroups.Count))</h3>"
        $body += ConvertTo-HtmlTable $distGroups
        $script:ReportData['DistributionGroups'] = $distGroups
    } catch { Write-FAIL "Distribution group error: $_" }

    # Mail Flow / Transport Rules
    try {
        Write-Section "Transport Rules"
        $transportRules = Get-TransportRule |
            Select-Object Name, State, Priority, Description,
                @{N='Conditions';E={($_.Conditions | ForEach-Object {$_.GetType().Name}) -join ', '}},
                @{N='Actions';E={($_.Actions | ForEach-Object {$_.GetType().Name}) -join ', '}},
                @{N='Exceptions';E={($_.Exceptions | ForEach-Object {$_.GetType().Name}) -join ', '}}

        Write-OK "Transport Rules: $($transportRules.Count)"
        Export-SectionCSV "03_TransportRules" $transportRules
        $body += "<h3>Transport Rules ($($transportRules.Count))</h3>"
        $body += ConvertTo-HtmlTable $transportRules
        $script:ReportData['TransportRules'] = $transportRules
    } catch { Write-FAIL "Transport rules error: $_" }

    # Connectors
    try {
        Write-Section "Mail Connectors"
        $inbound  = Get-InboundConnector  | Select-Object Name, Enabled, ConnectorType, ConnectorSource, SenderDomains, TlsSenderCertificateName, Comment
        $outbound = Get-OutboundConnector | Select-Object Name, Enabled, ConnectorType, ConnectorSource, RecipientDomains, TlsDomain, Comment

        Write-OK "Inbound Connectors: $($inbound.Count) | Outbound: $($outbound.Count)"
        Export-SectionCSV "03_InboundConnectors"  $inbound
        Export-SectionCSV "03_OutboundConnectors" $outbound
        $body += "<h3>Inbound Connectors ($($inbound.Count))</h3>"
        $body += ConvertTo-HtmlTable $inbound
        $body += "<h3>Outbound Connectors ($($outbound.Count))</h3>"
        $body += ConvertTo-HtmlTable $outbound
    } catch { Write-FAIL "Connector error: $_" }

    # Anti-Spam / Anti-Phishing Policies
    try {
        Write-Section "Anti-Spam & Anti-Phishing Policies"
        $antiSpam   = Get-HostedContentFilterPolicy | Select-Object Name, IsDefault, SpamAction, HighConfidenceSpamAction, BulkSpamAction, BulkThreshold, PhishSpamAction, ZapEnabled
        $antiPhish  = Get-AntiPhishPolicy           | Select-Object Name, IsDefault, Enabled, PhishThresholdLevel, EnableMailboxIntelligence, EnableSpoofIntelligence, EnableFirstContactSafetyTips
        $antiMalware = Get-MalwareFilterPolicy      | Select-Object Name, IsDefault, EnableFileFilter, Action, EnableInternalSenderAdminNotifications

        Write-OK "Anti-spam: $($antiSpam.Count) | Anti-phish: $($antiPhish.Count) | Malware: $($antiMalware.Count)"
        Export-SectionCSV "03_AntiSpamPolicies"    $antiSpam
        Export-SectionCSV "03_AntiPhishPolicies"   $antiPhish
        Export-SectionCSV "03_MalwarePolicies"     $antiMalware
        $body += "<h3>Anti-Spam Policies</h3>"  + (ConvertTo-HtmlTable $antiSpam)
        $body += "<h3>Anti-Phishing Policies</h3>" + (ConvertTo-HtmlTable $antiPhish)
        $body += "<h3>Malware Filter Policies</h3>" + (ConvertTo-HtmlTable $antiMalware)
    } catch { Write-FAIL "Security policy error: $_" }

    # Safe Attachments / Safe Links (Defender for O365)
    try {
        Write-Section "Defender for O365 - Safe Attachments / Safe Links"
        $safeAtt   = Get-SafeAttachmentPolicy  | Select-Object Name, IsDefault, Enable, Action, ActionOnError, RedirectAddress
        $safeLinks = Get-SafeLinksPolicy       | Select-Object Name, IsDefault, EnableSafeLinksForEmail, EnableSafeLinksForTeams, ScanUrls, TrackClicks, AllowClickThrough

        Export-SectionCSV "03_SafeAttachments" $safeAtt
        Export-SectionCSV "03_SafeLinks"       $safeLinks
        $body += "<h3>Safe Attachments Policies</h3>" + (ConvertTo-HtmlTable $safeAtt)
        $body += "<h3>Safe Links Policies</h3>"       + (ConvertTo-HtmlTable $safeLinks)
    } catch { Write-WARN "Defender for O365 policies: $_" }

    # DKIM
    try {
        Write-Section "DKIM Configuration"
        $dkim = Get-DkimSigningConfig | Select-Object Domain, Enabled, Status, Selector1CNAME, Selector2CNAME
        Write-OK "DKIM domains: $($dkim.Count)"
        Export-SectionCSV "03_DKIM" $dkim
        $body += "<h3>DKIM Signing Configuration</h3>" + (ConvertTo-HtmlTable $dkim)
    } catch { Write-WARN "DKIM error: $_" }

    # Journaling
    try {
        $journalRules = Get-JournalRule | Select-Object Name, Enabled, JournalEmailAddress, Scope, Recipient
        Write-OK "Journal Rules: $($journalRules.Count)"
        Export-SectionCSV "03_JournalRules" $journalRules
        $body += "<h3>Journal Rules ($($journalRules.Count))</h3>" + (ConvertTo-HtmlTable $journalRules)
    } catch { Write-WARN "Journal rules: $_" }

    # Mobile Device Policies
    try {
        Write-Section "Mobile Device / ActiveSync Policies"
        $activeSyncPolicies = Get-MobileDeviceMailboxPolicy | Select-Object Name, IsDefault, PasswordEnabled, PasswordHistoryCount, MaxPasswordFailedAttempts, DeviceEncryptionEnabled, AllowSimplePassword
        Export-SectionCSV "03_ActiveSyncPolicies" $activeSyncPolicies
        $body += "<h3>Mobile Device (ActiveSync) Policies</h3>" + (ConvertTo-HtmlTable $activeSyncPolicies)
    } catch { Write-WARN "ActiveSync policies: $_" }

    Add-HTMLSection -SectionId "exchange-online" -Title "Exchange Online" -Icon "&#128231;" -BodyHtml $body
}

# ── 4. SHAREPOINT ONLINE ─────────────────────────────────────────────────────
function Get-SharePointDiscovery {
    Write-Header "4 · SharePoint Online"
    $body = ""
    if (-not $script:Connections.SPO) { Write-SKIP "SharePoint Online not connected"; return }

    try {
        Write-Section "Site Collections"
        $sites = Get-SPOSite -Limit All -IncludePersonalSite $false |
            Select-Object Title, Url, Template, Status,
                @{N='StorageUsedMB';E={$_.StorageUsageCurrent}},
                @{N='StorageLimitMB';E={$_.StorageQuota}},
                StorageWarningLevel, Owner, LastContentModifiedDate,
                SharingCapability, LockState, IsHubSite

        $totalStorage = ($sites | Measure-Object StorageUsedMB -Sum).Sum
        $hubSites     = ($sites | Where-Object { $_.IsHubSite }).Count
        Write-OK "Site Collections: $($sites.Count) | Total Storage: $([math]::Round($totalStorage/1024,1)) GB"

        $templateSummary = $sites | Group-Object Template |
                           Select-Object Name, Count | Sort-Object Count -Descending

        Export-SectionCSV "04_SPOSites"           $sites
        Export-SectionCSV "04_SPOTemplateSummary" $templateSummary
        $body += "<h3>Site Collection Summary ($($sites.Count) sites | $([math]::Round($totalStorage/1024,1)) GB total)</h3>"
        $body += ConvertTo-HtmlTable $templateSummary
        $body += "<h3>Site Collections (first 500)</h3>"
        $body += ConvertTo-HtmlTable ($sites | Select-Object -First 500)
        if ($sites.Count -gt 500) { $body += "<p><em>Showing first 500. See CSV for full list.</em></p>" }
        $script:ReportData['SPOSites'] = $sites
    } catch { Write-FAIL "SPO site error: $_" }

    try {
        Write-Section "OneDrive Sites"
        $onedriveSites = Get-SPOSite -Limit All -IncludePersonalSite $true -Filter "Url -like '-my.sharepoint.com/personal'" |
            Select-Object Title, Url, Owner,
                @{N='StorageUsedMB';E={$_.StorageUsageCurrent}},
                @{N='StorageLimitGB';E={$_.StorageQuota/1024}},
                LastContentModifiedDate, Status

        $odTotalMB = ($onedriveSites | Measure-Object StorageUsedMB -Sum).Sum
        Write-OK "OneDrive sites: $($onedriveSites.Count) | Total Storage: $([math]::Round($odTotalMB/1024,1)) GB"

        Export-SectionCSV "04_OneDriveSites" $onedriveSites
        $body += "<h3>OneDrive Sites ($($onedriveSites.Count))</h3>"
        $body += ConvertTo-HtmlTable ($onedriveSites | Select-Object -First 300)
        $script:ReportData['OneDriveSites'] = $onedriveSites
    } catch { Write-WARN "OneDrive enumeration: $_" }

    try {
        Write-Section "Tenant Sharing & External Access Settings"
        $spoTenant = Get-SPOTenant | Select-Object SharingCapability, DefaultSharingLinkType,
            PreventExternalUsersFromResharing, ExternalServicesEnabled,
            AllowGuestUserShareToUsersNotInSiteCollection, ShowEveryoneClaim,
            ShowAllUsersClaim, NotifyOwnersWhenItemsReshared,
            RequireAcceptingAccountMatchInvitedAccount,
            SharingAllowedDomainList, SharingBlockedDomainList, SharingDomainRestrictionMode,
            LegacyAuthProtocolsEnabled, ConditionalAccessPolicy,
            OneDriveStorageQuota, StorageQuota

        Export-SectionCSV "04_SPOTenantSettings" @($spoTenant)
        $body += "<h3>Tenant Sharing &amp; Settings</h3>"
        $body += ConvertTo-HtmlTable @($spoTenant)
    } catch { Write-WARN "SPO tenant settings: $_" }

    Add-HTMLSection -SectionId "sharepoint" -Title "SharePoint Online" -Icon "&#128196;" -BodyHtml $body
}

# ── 5. MICROSOFT TEAMS ───────────────────────────────────────────────────────
function Get-TeamsDiscovery {
    Write-Header "5 · Microsoft Teams"
    $body = ""
    if (-not $script:Connections.Teams) { Write-SKIP "Teams not connected"; return }

    try {
        Write-Section "Teams"
        $allTeams = Get-Team |
            Select-Object DisplayName, Description, Visibility, Archived,
                MailNickName, GroupId

        # Get member counts per team
        $teamsWithCounts = foreach ($team in $allTeams) {
            $memberCount = 0
            $ownerCount  = 0
            try {
                $members = Get-TeamUser -GroupId $team.GroupId -ErrorAction SilentlyContinue
                $memberCount = ($members | Where-Object { $_.Role -eq 'member' }).Count
                $ownerCount  = ($members | Where-Object { $_.Role -eq 'owner' }).Count
            } catch {}
            [PSCustomObject][ordered]@{
                'DisplayName' = $team.DisplayName
                'Visibility'  = $team.Visibility
                'Archived'    = $team.Archived
                'Owners'      = $ownerCount
                'Members'     = $memberCount
                'GroupId'     = $team.GroupId
                'Description' = $team.Description
            }
        }

        $archived = ($allTeams | Where-Object { $_.Archived }).Count
        $public   = ($allTeams | Where-Object { $_.Visibility -eq 'Public' }).Count
        $private  = ($allTeams | Where-Object { $_.Visibility -eq 'Private' }).Count

        Write-OK "Teams: $($allTeams.Count) | Archived: $archived | Public: $public | Private: $private"

        Export-SectionCSV "05_Teams" $teamsWithCounts
        $body += "<h3>Teams ($($allTeams.Count))</h3>"
        $body += "<p>Archived: $archived | Public: $public | Private: $private</p>"
        $body += ConvertTo-HtmlTable ($teamsWithCounts | Select-Object -First 300)
        $script:ReportData['Teams'] = $teamsWithCounts
    } catch { Write-FAIL "Teams discovery error: $_" }

    try {
        Write-Section "Teams Policies"
        $meetingPolicies  = Get-CsTeamsMeetingPolicy  | Select-Object Identity, AllowMeetNow, AllowPrivateMeetNow, AllowTranscription, AllowRecordingStorageOutsideRegion, AllowCloudRecording, ScreenSharingMode, AllowPSTNUsersToBypassLobby
        $messagingPolicies = Get-CsTeamsMessagingPolicy | Select-Object Identity, AllowGiphy, AllowStickers, AllowMemes, AllowImmersiveReader, AllowUserDeleteMessage, AllowUserEditMessage, AllowExternalNonEnterpriseUserEnabled
        $callingPolicies  = Get-CsTeamsCallingPolicy  | Select-Object Identity, AllowPrivateCalling, AllowWebPSTNCalling, AllowVoicemail, AllowCallGroups, AllowDelegation
        $appPolicies      = Get-CsTeamsAppPermissionPolicy | Select-Object Identity, GlobalCatalogAppsType, HMSAppsType, PrivateCatalogAppsType

        Export-SectionCSV "05_TeamsMeetingPolicies"   $meetingPolicies
        Export-SectionCSV "05_TeamsMessagingPolicies" $messagingPolicies
        Export-SectionCSV "05_TeamsCallingPolicies"   $callingPolicies
        Export-SectionCSV "05_TeamsAppPolicies"       $appPolicies

        $body += "<h3>Meeting Policies</h3>"   + (ConvertTo-HtmlTable $meetingPolicies)
        $body += "<h3>Messaging Policies</h3>" + (ConvertTo-HtmlTable $messagingPolicies)
        $body += "<h3>Calling Policies</h3>"   + (ConvertTo-HtmlTable $callingPolicies)
        $body += "<h3>App Permission Policies</h3>" + (ConvertTo-HtmlTable $appPolicies)
    } catch { Write-WARN "Teams policies: $_" }

    try {
        Write-Section "Teams Tenant Settings"
        $teamsSettings = Get-CsTeamsClientConfiguration | Select-Object Identity, AllowBox, AllowDropBox, AllowGoogleDrive, AllowShareFile, AllowOrganizationTab, AllowSkypeBusinessInterop, AllowTeleHealthClient
        $guestSettings = Get-CsTeamsGuestMeetingConfiguration | Select-Object Identity, AllowMeetNow, AllowIPVideo, ScreenSharingMode
        $fedSettings   = Get-CsTenantFederationConfiguration  | Select-Object Identity, AllowPublicUsers, AllowFederatedUsers, AllowedDomains, BlockedDomains

        Export-SectionCSV "05_TeamsClientConfig" @($teamsSettings)
        Export-SectionCSV "05_TeamsFederation"   @($fedSettings)
        $body += "<h3>Teams Client Configuration</h3>" + (ConvertTo-HtmlTable @($teamsSettings))
        $body += "<h3>Guest Meeting Configuration</h3>" + (ConvertTo-HtmlTable @($guestSettings))
        $body += "<h3>Federation Configuration</h3>"   + (ConvertTo-HtmlTable @($fedSettings))
    } catch { Write-WARN "Teams tenant settings: $_" }

    Add-HTMLSection -SectionId "teams" -Title "Microsoft Teams" -Icon "&#128483;" -BodyHtml $body
}

# ── 6. SECURITY & COMPLIANCE ─────────────────────────────────────────────────
function Get-SecurityComplianceDiscovery {
    Write-Header "6 · Security & Compliance"
    $body = ""
    if (-not $script:Connections.SCC) { Write-SKIP "Security & Compliance not connected"; return }

    # DLP Policies
    try {
        Write-Section "DLP Policies"
        $dlpPolicies = Get-DlpCompliancePolicy |
            Select-Object Name, Mode, IsValid, ExchangeLocation, SharePointLocation, TeamsLocation, Comment
        $dlpRules = Get-DlpComplianceRule |
            Select-Object Name, ParentPolicyName, Disabled,
                @{N='SensitiveInfoTypes';E={($_.ContentContainsSensitiveInformation | ForEach-Object {$_.Name}) -join '; '}},
                @{N='Actions';E={($_.BlockAccess, $_.NotifyUser, $_.GenerateIncidentReport | Where-Object {$_}) -join '; '}}

        Write-OK "DLP Policies: $($dlpPolicies.Count) | Rules: $($dlpRules.Count)"
        Export-SectionCSV "06_DLPPolicies" $dlpPolicies
        Export-SectionCSV "06_DLPRules"    $dlpRules
        $body += "<h3>DLP Policies ($($dlpPolicies.Count))</h3>" + (ConvertTo-HtmlTable $dlpPolicies)
        $body += "<h3>DLP Rules ($($dlpRules.Count))</h3>"       + (ConvertTo-HtmlTable $dlpRules)
        $script:ReportData['DLPPolicies'] = $dlpPolicies
    } catch { Write-FAIL "DLP error: $_" }

    # Retention Policies & Labels
    try {
        Write-Section "Retention Policies & Labels"
        $retentionPolicies = Get-RetentionCompliancePolicy |
            Select-Object Name, Mode, IsValid, RetentionDuration, RetentionAction, Enabled,
                ExchangeLocation, SharePointLocation, OneDriveLocation, TeamsChannelLocation
        $retentionLabels = Get-ComplianceTag |
            Select-Object Name, RetentionDays, RetentionAction, IsRecordLabel, IsRegulatoryLabel,
                RetentionType, FilePlanMetadata

        Write-OK "Retention Policies: $($retentionPolicies.Count) | Labels: $($retentionLabels.Count)"
        Export-SectionCSV "06_RetentionPolicies" $retentionPolicies
        Export-SectionCSV "06_RetentionLabels"   $retentionLabels
        $body += "<h3>Retention Policies ($($retentionPolicies.Count))</h3>" + (ConvertTo-HtmlTable $retentionPolicies)
        $body += "<h3>Retention Labels ($($retentionLabels.Count))</h3>"     + (ConvertTo-HtmlTable $retentionLabels)
    } catch { Write-WARN "Retention policies: $_" }

    # Sensitivity Labels
    try {
        Write-Section "Sensitivity Labels"
        $sensitivityLabels = Get-Label |
            Select-Object Name, DisplayName, IsParent, Priority, Disabled,
                @{N='EncryptionEnabled';E={$_.EncryptionEnabled}},
                @{N='ContentMarkingEnabled';E={$_.ContentMarkingEnabled}},
                @{N='SiteAndGroupEnabled';E={$_.SiteAndGroupProtectionEnabled}}

        Write-OK "Sensitivity Labels: $($sensitivityLabels.Count)"
        Export-SectionCSV "06_SensitivityLabels" $sensitivityLabels
        $body += "<h3>Sensitivity Labels ($($sensitivityLabels.Count))</h3>" + (ConvertTo-HtmlTable $sensitivityLabels)
    } catch { Write-WARN "Sensitivity labels: $_" }

    # Audit Settings
    try {
        Write-Section "Audit Configuration"
        $auditConfig = Get-AdminAuditLogConfig |
            Select-Object UnifiedAuditLogIngestionEnabled, AdminAuditLogEnabled,
                AdminAuditLogAgeLimit, AdminAuditLogCmdlets

        Export-SectionCSV "06_AuditConfig" @($auditConfig)
        $body += "<h3>Audit Log Configuration</h3>" + (ConvertTo-HtmlTable @($auditConfig))
    } catch { Write-WARN "Audit config: $_" }

    # Communication Compliance
    try {
        Write-Section "Communication Compliance Policies"
        $commCompliance = Get-SupervisoryReviewPolicyV2 |
            Select-Object Name, Enabled, PolicyType, SamplingRate
        Export-SectionCSV "06_CommCompliance" $commCompliance
        $body += "<h3>Communication Compliance Policies ($($commCompliance.Count))</h3>" + (ConvertTo-HtmlTable $commCompliance)
    } catch { Write-WARN "Communication compliance: $_" }

    # eDiscovery Cases
    try {
        Write-Section "eDiscovery"
        $edisCases = Get-ComplianceCase | Select-Object Name, Status, CaseType, CreatedDateTime, ClosedDateTime, ClosedBy
        Write-OK "eDiscovery Cases: $($edisCases.Count)"
        Export-SectionCSV "06_eDiscoveryCases" $edisCases
        $body += "<h3>eDiscovery Cases ($($edisCases.Count))</h3>" + (ConvertTo-HtmlTable $edisCases)
    } catch { Write-WARN "eDiscovery: $_" }

    Add-HTMLSection -SectionId "security-compliance" -Title "Security &amp; Compliance" -Icon "&#128737;" -BodyHtml $body
}

# ── 7. INTUNE / ENDPOINT MANAGER ─────────────────────────────────────────────
function Get-IntuneDiscovery {
    Write-Header "7 · Intune / Endpoint Manager"
    $body = ""
    if (-not $script:Connections.Graph) { Write-SKIP "Graph not connected"; return }

    try {
        Write-Section "Managed Devices"
        $devices = Get-MgDeviceManagementManagedDevice -All |
            Select-Object DeviceName, OperatingSystem, OsVersion,
                @{N='Platform';E={$_.OperatingSystem}},
                ComplianceState, ManagementAgent, EnrolledDateTime,
                LastSyncDateTime, UserPrincipalName, Manufacturer, Model,
                SerialNumber, IsEncrypted, JailBroken,
                @{N='AzureADRegistered';E={$_.AzureAdRegistered}}

        $deviceSummary = $devices | Group-Object OperatingSystem |
                         Select-Object Name, Count | Sort-Object Count -Descending

        $compliant    = ($devices | Where-Object { $_.ComplianceState -eq 'compliant' }).Count
        $noncompliant = ($devices | Where-Object { $_.ComplianceState -eq 'noncompliant' }).Count
        $unknown      = ($devices | Where-Object { $_.ComplianceState -eq 'unknown' }).Count

        Write-OK "Managed Devices: $($devices.Count) | Compliant: $compliant | Non-compliant: $noncompliant | Unknown: $unknown"
        $deviceSummary | ForEach-Object { Write-INFO "$($_.Name): $($_.Count)" }

        Export-SectionCSV "07_ManagedDevices"      $devices
        Export-SectionCSV "07_DevicePlatformSummary" $deviceSummary
        $body += "<h3>Device Summary ($($devices.Count) total)</h3>"
        $body += "<p>Compliant: $compliant | Non-compliant: $noncompliant | Unknown: $unknown</p>"
        $body += ConvertTo-HtmlTable $deviceSummary
        $body += "<h3>Managed Devices (first 500)</h3>"
        $body += ConvertTo-HtmlTable ($devices | Select-Object -First 500)
        $script:ReportData['ManagedDevices'] = $devices
    } catch { Write-FAIL "Intune device error: $_" }

    try {
        Write-Section "Device Compliance Policies"
        $compliancePolicies = Get-MgDeviceManagementDeviceCompliancePolicy -All |
            Select-Object DisplayName, OdataType, CreatedDateTime, LastModifiedDateTime,
                @{N='Platform';E={($_.OdataType -replace '#microsoft.graph.','') -replace 'CompliancePolicy',''}}

        Write-OK "Compliance Policies: $($compliancePolicies.Count)"
        Export-SectionCSV "07_CompliancePolicies" $compliancePolicies
        $body += "<h3>Device Compliance Policies ($($compliancePolicies.Count))</h3>"
        $body += ConvertTo-HtmlTable $compliancePolicies
    } catch { Write-WARN "Compliance policies: $_" }

    try {
        Write-Section "Device Configuration Profiles"
        $configProfiles = Get-MgDeviceManagementDeviceConfiguration -All |
            Select-Object DisplayName, OdataType, CreatedDateTime, LastModifiedDateTime,
                @{N='Platform';E={($_.OdataType -replace '#microsoft.graph.','') -replace 'Configuration',''}}

        Write-OK "Configuration Profiles: $($configProfiles.Count)"
        Export-SectionCSV "07_ConfigProfiles" $configProfiles
        $body += "<h3>Device Configuration Profiles ($($configProfiles.Count))</h3>"
        $body += ConvertTo-HtmlTable $configProfiles
    } catch { Write-WARN "Config profiles: $_" }

    try {
        Write-Section "Intune App Protection Policies"
        $appProtect = Get-MgDeviceAppManagementManagedAppPolicy -All |
            Select-Object DisplayName, OdataType, CreatedDateTime, LastModifiedDateTime
        Write-OK "App Protection Policies: $($appProtect.Count)"
        Export-SectionCSV "07_AppProtectionPolicies" $appProtect
        $body += "<h3>App Protection Policies ($($appProtect.Count))</h3>"
        $body += ConvertTo-HtmlTable $appProtect
    } catch { Write-WARN "App protection policies: $_" }

    Add-HTMLSection -SectionId "intune" -Title "Intune / Endpoint Manager" -Icon "&#128187;" -BodyHtml $body
}

# ── 8. SECURE SCORE & RISK ───────────────────────────────────────────────────
function Get-SecureScoreDiscovery {
    Write-Header "8 · Secure Score & Identity Risk"
    $body = ""
    if (-not $script:Connections.Graph) { Write-SKIP "Graph not connected"; return }

    try {
        Write-Section "Microsoft Secure Score"
        $scores = Get-MgSecuritySecureScore -Top 1
        if ($scores) {
            $score = $scores[0]
            $scoreInfo = [PSCustomObject][ordered]@{
                'Current Score'          = $score.CurrentScore
                'Max Score'              = $score.MaxScore
                'Percentage'             = "$([math]::Round(($score.CurrentScore/$score.MaxScore)*100,1))%"
                'Active User Count'      = $score.ActiveUserCount
                'Enabled Services'       = $score.EnabledServices -join ', '
                'Created Date'           = $score.CreatedDateTime
            }
            Write-OK "Secure Score: $($score.CurrentScore)/$($score.MaxScore)"

            $controlScores = $score.ControlScores | Select-Object ControlName,
                @{N='Score';E={$_.Score}},
                @{N='Total';E={$_.Total}},
                @{N='Description';E={$_.Description}} |
                Sort-Object -Property @{E={$_.Total - $_.Score}} -Descending

            Export-SectionCSV "08_SecureScore"         @($scoreInfo)
            Export-SectionCSV "08_SecureScoreControls" $controlScores
            $body += "<h3>Secure Score Overview</h3>" + (ConvertTo-HtmlTable @($scoreInfo))
            $body += "<h3>Control Scores (sorted by gap)</h3>" + (ConvertTo-HtmlTable $controlScores)
        }
    } catch { Write-WARN "Secure Score: $_" }

    try {
        Write-Section "Risky Users"
        $riskyUsers = Get-MgRiskyUser -All |
            Select-Object UserDisplayName, UserPrincipalName, RiskLevel, RiskState, RiskLastUpdatedDateTime, RiskDetail
        Write-OK "Risky Users: $($riskyUsers.Count)"
        Export-SectionCSV "08_RiskyUsers" $riskyUsers
        $body += "<h3>Risky Users ($($riskyUsers.Count))</h3>" + (ConvertTo-HtmlTable $riskyUsers)
    } catch { Write-WARN "Risky users: $_" }

    try {
        Write-Section "Recent Sign-In Risk Detections"
        $riskDetections = Get-MgRiskDetection -Top 100 |
            Select-Object UserDisplayName, UserPrincipalName, RiskLevel, RiskState,
                DetectionTimingType, ActivityDateTime, RiskType, IpAddress, City, CountryOrRegion
        Write-OK "Recent Risk Detections (last 100): $($riskDetections.Count)"
        Export-SectionCSV "08_RiskDetections" $riskDetections
        $body += "<h3>Recent Risk Detections (last 100)</h3>" + (ConvertTo-HtmlTable $riskDetections)
    } catch { Write-WARN "Risk detections: $_" }

    Add-HTMLSection -SectionId "secure-score" -Title "Secure Score &amp; Risk" -Icon "&#128274;" -BodyHtml $body
}

# ── 9. POWER PLATFORM & OTHER SERVICES ───────────────────────────────────────
function Get-AdditionalServicesDiscovery {
    Write-Header "9 · Additional Services (via Graph)"
    $body = ""
    if (-not $script:Connections.Graph) { Write-SKIP "Graph not connected"; return }

    # Planner presence check
    try {
        Write-Section "Microsoft 365 Service Plans Check"
        $subs = Get-MgSubscribedSku
        $serviceMap = @{
            'FLOW_FREE'       = 'Power Automate Free'
            'POWERAPPS_VIRAL' = 'Power Apps (Viral)'
            'POWERBI_PRO'     = 'Power BI Pro'
            'POWERBI_PREMIUM_PER_USER' = 'Power BI Premium Per User'
            'PROJECTPROFESSIONAL' = 'Project Professional'
            'VISIOCLIENT'     = 'Visio Plan 2'
            'DEFENDER_ENDPOINT_P1' = 'Defender for Endpoint P1'
            'DEFENDER_ENDPOINT_P2' = 'Defender for Endpoint P2'
            'MDATP_Server'    = 'Defender for Servers'
            'CRMSTANDARD'     = 'Dynamics 365'
            'MEETING_ROOM'    = 'Teams Meeting Room'
            'PHONESYSTEM_VIRTUALUSER' = 'Teams Phone Resource Account'
            'MCOCAP'          = 'Teams Calling Plan'
        }
        $activeServices = foreach ($sub in $subs) {
            if ($serviceMap.ContainsKey($sub.SkuPartNumber)) {
                [PSCustomObject]@{
                    Service  = $serviceMap[$sub.SkuPartNumber]
                    SKU      = $sub.SkuPartNumber
                    Assigned = $sub.ConsumedUnits
                    Total    = $sub.PrepaidUnits.Enabled
                }
            }
        }
        if ($activeServices) {
            Write-OK "Additional licensed services found: $($activeServices.Count)"
            $activeServices | ForEach-Object { Write-INFO "$($_.Service): $($_.Assigned)/$($_.Total)" }
            Export-SectionCSV "09_AdditionalServices" $activeServices
            $body += "<h3>Additional Licensed Services</h3>" + (ConvertTo-HtmlTable $activeServices)
        }
    } catch { Write-WARN "Additional services check: $_" }

    # Named locations (for CA awareness)
    try {
        Write-Section "Named Locations (Conditional Access)"
        $namedLocations = Get-MgIdentityConditionalAccessNamedLocation -All |
            Select-Object DisplayName, CreatedDateTime, ModifiedDateTime,
                @{N='Type';E={$_.OdataType -replace '#microsoft.graph.',''}},
                @{N='IsTrusted';E={$_.AdditionalProperties['isTrusted']}},
                @{N='IPRanges';E={($_.AdditionalProperties['ipRanges'] | ForEach-Object {$_.cidrAddress}) -join '; '}}

        Write-OK "Named Locations: $($namedLocations.Count)"
        Export-SectionCSV "09_NamedLocations" $namedLocations
        $body += "<h3>Named Locations ($($namedLocations.Count))</h3>" + (ConvertTo-HtmlTable $namedLocations)
    } catch { Write-WARN "Named locations: $_" }

    # Authentication Methods Policy
    try {
        Write-Section "Authentication Methods Policy"
        $authMethodsPolicy = Get-MgPolicyAuthenticationMethodPolicy
        $methodsEnabled = $authMethodsPolicy.AuthenticationMethodConfigurations |
            Where-Object { $_.State -eq 'enabled' } |
            Select-Object Id, State,
                @{N='IncludeUsers';E={($_.IncludeTargets | Where-Object {$_.TargetType -eq 'user'}).Id -join '; '}},
                @{N='IncludeGroups';E={($_.IncludeTargets | Where-Object {$_.TargetType -eq 'group'}).Id -join '; '}}

        Export-SectionCSV "09_AuthMethodsPolicy" $methodsEnabled
        $body += "<h3>Enabled Authentication Methods</h3>" + (ConvertTo-HtmlTable $methodsEnabled)
    } catch { Write-WARN "Auth methods policy: $_" }

    Add-HTMLSection -SectionId "additional-services" -Title "Additional Services" -Icon "&#9881;" -BodyHtml $body
}

#endregion

#region ── HTML REPORT GENERATOR ──────────────────────────────────────────────
function Export-HTMLReport {
    Write-Header "Generating HTML Report"

    $elapsed = [math]::Round(((Get-Date) - $script:StartTime).TotalMinutes, 1)

    $connStatus = foreach ($svc in $script:Connections.GetEnumerator()) {
        $icon  = if ($svc.Value) { "&#10003;" } else { "&#10007;" }
        $color = if ($svc.Value) { "#28a745" }  else { "#dc3545" }
        "<span style='color:$color; margin-right:12px'>$icon $($svc.Key)</span>"
    }

    $navHtml = "<ul>$($script:HTMLNav)</ul>"
    $sectionsHtml = $script:HTMLSections -join "`n"

    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>M365 Tenant Discovery - $($script:ReportTenantName) - $script:ReportDate</title>
<style>
  :root {
    --primary:#0078d4; --secondary:#106ebe; --accent:#00b4d8;
    --bg:#f3f4f6; --card:#ffffff; --border:#d1d5db;
    --text:#1f2937; --muted:#6b7280; --success:#16a34a;
    --warn:#d97706; --danger:#dc2626; --radius:8px;
  }
  * { box-sizing:border-box; margin:0; padding:0; }
  body { font-family:'Segoe UI',Arial,sans-serif; background:var(--bg); color:var(--text); display:flex; min-height:100vh; }

  /* Sidebar */
  nav#sidebar {
    width:260px; min-width:220px; background:var(--primary); color:#fff;
    position:sticky; top:0; height:100vh; overflow-y:auto; padding:16px 0; flex-shrink:0;
  }
  nav#sidebar h1 { font-size:1rem; padding:12px 20px; border-bottom:1px solid rgba(255,255,255,.2); margin-bottom:8px; }
  nav#sidebar ul { list-style:none; }
  nav#sidebar ul li a {
    display:block; padding:9px 20px; color:rgba(255,255,255,.85); text-decoration:none;
    font-size:.85rem; border-left:3px solid transparent; transition:all .2s;
  }
  nav#sidebar ul li a:hover { background:rgba(255,255,255,.12); border-left-color:#fff; color:#fff; }

  /* Main content */
  main { flex:1; padding:24px; overflow:auto; max-width:1400px; }

  /* Report header */
  header.report-header {
    background:var(--card); border-radius:var(--radius); padding:24px 28px;
    border-left:5px solid var(--primary); margin-bottom:24px;
    box-shadow:0 1px 4px rgba(0,0,0,.08);
  }
  header.report-header h1 { font-size:1.6rem; color:var(--primary); }
  header.report-header .meta { font-size:.85rem; color:var(--muted); margin-top:6px; }
  header.report-header .conn { margin-top:12px; font-size:.9rem; }

  /* Sections */
  .discovery-section {
    background:var(--card); border-radius:var(--radius); padding:22px 26px;
    margin-bottom:24px; box-shadow:0 1px 4px rgba(0,0,0,.07);
  }
  .discovery-section h2 {
    font-size:1.2rem; color:var(--primary); border-bottom:2px solid var(--border);
    padding-bottom:10px; margin-bottom:16px;
  }
  .discovery-section h3 { font-size:1rem; color:var(--secondary); margin:18px 0 8px; }
  .discovery-section h4 { font-size:.9rem; color:var(--muted); margin:10px 0 4px; }

  /* Tables */
  table { width:100%; border-collapse:collapse; font-size:.82rem; margin-bottom:12px; }
  th { background:var(--primary); color:#fff; padding:8px 10px; text-align:left; font-weight:600; }
  td { padding:7px 10px; border-bottom:1px solid var(--border); vertical-align:top; word-break:break-word; }
  tr:nth-child(even) td { background:#f9fafb; }
  tr:hover td { background:#eff6ff; }
  table caption { font-size:.8rem; color:var(--muted); text-align:left; margin-bottom:4px; }

  /* Misc */
  p em { color:var(--muted); font-size:.82rem; }
  .stat-chip {
    display:inline-block; background:var(--primary); color:#fff;
    border-radius:99px; padding:3px 12px; font-size:.78rem; margin:2px;
  }
  @media print { nav#sidebar { display:none; } main { padding:0; } }
</style>
</head>
<body>
<nav id="sidebar">
  <h1>&#128269; M365 Discovery</h1>
  $navHtml
</nav>
<main>
  <header class="report-header">
    <h1>&#127968; M365 Tenant Discovery Report</h1>
    <div class="meta">
      <strong>Tenant:</strong> $($script:ReportTenantName) &nbsp;|&nbsp;
      <strong>Tenant ID:</strong> $($script:TenantId) &nbsp;|&nbsp;
      <strong>Generated:</strong> $script:ReportDate &nbsp;|&nbsp;
      <strong>Duration:</strong> ${elapsed} min &nbsp;|&nbsp;
      <strong>Tool Version:</strong> $script:DiscoveryVersion
    </div>
    <div class="conn"><strong>Services Connected:</strong> $($connStatus -join '')</div>
    <p style="margin-top:10px;font-size:.82rem;color:var(--muted)">
      &#9888; This report is intended for authorised M&amp;A due diligence use only.
      Handle in accordance with your data classification policy.
    </p>
  </header>
  $sectionsHtml
  <footer style="text-align:center;padding:20px;color:var(--muted);font-size:.78rem;">
    Generated by M365 Tenant Discovery Tool v$script:DiscoveryVersion on $script:ReportDate
  </footer>
</main>
</body>
</html>
"@

    $reportPath = "$script:OutputPath\M365_TenantDiscovery_Report_$script:ReportDateFile.html"
    $html | Out-File -FilePath $reportPath -Encoding UTF8 -Force
    Write-OK "HTML report saved: $reportPath"
    return $reportPath
}
#endregion

#region ── INTERACTIVE MENU ────────────────────────────────────────────────────
function Show-InteractiveMenu {
    $menuItems = [ordered]@{
        '1' = 'Tenant Overview'
        '2' = 'Azure AD / Entra ID'
        '3' = 'Exchange Online'
        '4' = 'SharePoint Online'
        '5' = 'Microsoft Teams'
        '6' = 'Security & Compliance'
        '7' = 'Intune / Endpoint Manager'
        '8' = 'Secure Score & Identity Risk'
        '9' = 'Additional Services'
        'A' = 'Run ALL workloads (full discovery)'
        'Q' = 'Quit'
    }

    Write-Host "`n" -NoNewline
    Write-Host "  ╔══════════════════════════════════════════════════════╗" -ForegroundColor Cyan
    Write-Host "  ║    M365 Tenant Discovery Tool — M&A Edition          ║" -ForegroundColor Cyan
    Write-Host "  ║    Version $script:DiscoveryVersion   |   $script:ReportDate             ║" -ForegroundColor Cyan
    Write-Host "  ╚══════════════════════════════════════════════════════╝" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  Select workloads to discover (outputs: CSV + HTML report)" -ForegroundColor White
    Write-Host ""
    foreach ($item in $menuItems.GetEnumerator()) {
        $color = switch ($item.Key) {
            'A' { 'Green' } 'Q' { 'Red' } default { 'White' }
        }
        Write-Host "    [$($item.Key)] $($item.Value)" -ForegroundColor $color
    }
    Write-Host ""

    $selected = @()
    do {
        $choice = (Read-Host "  Enter selection").Trim().ToUpper()
        switch ($choice) {
            'Q' { return $null }
            'A' { return @('1','2','3','4','5','6','7','8','9') }
            { $menuItems.Contains($_) } { $selected += $choice }
            default { Write-WARN "Invalid selection: $choice" }
        }
    } while ($true)
}
#endregion

#region ── MAIN ENTRY POINT ────────────────────────────────────────────────────
function Main {
    Clear-Host
    Write-Header "M365 Tenant Discovery Tool — M&A Edition v$script:DiscoveryVersion"

    # Module check
    if (-not $SkipModuleCheck) { Test-RequiredModules }

    Initialize-OutputPath

    # Get admin UPN for EXO/SCC connections
    $adminUPN = Read-Host "`n  Enter Global/Exchange Admin UPN (for EXO/SCC connections)"
    if ($script:ReportTenantName -eq "") {
        $script:ReportTenantName = Read-Host "  Enter a display name for this tenant (used in reports)"
    }
    $script:TenantId = ""

    # Connect to services
    Connect-AllServices -AdminUPN $adminUPN

    # Workload selection loop
    $continueDiscovery = $true
    while ($continueDiscovery) {
        $selections = Show-InteractiveMenu

        if ($null -eq $selections) {
            Write-WARN "Exiting without additional discovery."
            break
        }

        $workloadMap = @{
            '1' = { Get-TenantOverview }
            '2' = { Get-EntraIDDiscovery }
            '3' = { Get-ExchangeOnlineDiscovery }
            '4' = { Get-SharePointDiscovery }
            '5' = { Get-TeamsDiscovery }
            '6' = { Get-SecurityComplianceDiscovery }
            '7' = { Get-IntuneDiscovery }
            '8' = { Get-SecureScoreDiscovery }
            '9' = { Get-AdditionalServicesDiscovery }
        }

        foreach ($sel in ($selections | Select-Object -Unique | Sort-Object)) {
            if ($workloadMap.ContainsKey($sel)) {
                & $workloadMap[$sel]
            }
        }

        # Generate report after each run
        if ($script:HTMLSections.Count -gt 0) {
            $reportFile = Export-HTMLReport
            Write-Host "`n  Reports saved to: $script:OutputPath" -ForegroundColor Green
            Write-Host "  HTML Report:       $reportFile" -ForegroundColor Green
        }

        $again = Read-Host "`n  Run additional workloads? (Y/N)"
        $continueDiscovery = ($again.ToUpper() -eq 'Y')
    }

    # Final summary
    $elapsed = [math]::Round(((Get-Date) - $script:StartTime).TotalMinutes, 1)
    Write-Header "Discovery Complete"
    Write-OK "Total runtime: ${elapsed} minutes"
    Write-OK "Output path:   $script:OutputPath"

    $csvFiles = Get-ChildItem $script:OutputPath -Filter "*.csv"
    Write-INFO "CSV files generated: $($csvFiles.Count)"

    # Disconnect services
    Write-Section "Disconnecting from services"
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
    try { Disconnect-MicrosoftTeams -ErrorAction SilentlyContinue } catch {}
    try { Disconnect-SPOService -ErrorAction SilentlyContinue } catch {}
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue } catch {}
    Write-OK "All sessions disconnected."
}

Main
#endregion
