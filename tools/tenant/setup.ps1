#Requires -Version 7.2
<#
.SYNOPSIS
Prepares a Microsoft 365 test tenant for ewsgraph's live tests and writes .env.live. Safe to run again.

.DESCRIPTION
Signs in twice as the tenant's Global Administrator (Microsoft Graph, then Exchange Online) and:
  1. creates or reuses the app registration "ewsgraph-test" with the Microsoft Graph application
     permissions Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, MailboxSettings.ReadWrite, Contacts.ReadWrite,
     Place.Read.All (rooms) and the
     Exchange application permission full_access_as_app (for the exchangelib comparison over EWS), and
     grants admin consent for them (app role assignments);
  2. creates or reuses "ewsgraph-test-nosend" with only Mail.ReadWrite (permission test);
  3. creates or reuses "ewsgraph-test-delegated" for signing in as a user: Microsoft Graph delegated
     permissions (User.Read, Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, MailboxSettings.ReadWrite, Contacts.ReadWrite,
     offline_access) and EWS.AccessAsUser.All, with admin consent for all users, and the redirect URIs of
     tools/tenant/delegated_login.py (web) and of the interactive sign-in (http://localhost);
  4. gives each app a client secret with a short expiry (kept on a re-run while it is valid);
  5. Exchange Online: checks the mailboxes, keeps EWS allowed for the main app (EwsEnabled and the
     EWS app allow list) and, with -OutOfScopeMailbox, sets up RBAC for Applications for the 403 test;
  6. writes .env.live (every EWSGRAPH_* variable of src/ewsgraph/testing/live.py, mode 600) and prints
     only the non-secret values.
Step by step, with what each sign-in window means: docs/TENANT_SETUP.md.

.PARAMETER Mailbox
The licensed test mailbox. Default: the value in .env.live, else the signed-in administrator.

.PARAMETER Mailbox2
Optional second mailbox (EWSGRAPH_MAILBOX_2). Kept from .env.live on a re-run; -NoMailbox2 clears it.

.PARAMETER OutOfScopeMailbox
Optional mailbox the main app must NOT reach (403 test). Switches the main app to RBAC for Applications
limited to -Mailbox and -Mailbox2: its tenant-wide Graph mail permissions are revoked, because Entra ID
grants and RBAC grants add up (PLAN.md, "Вход и права"). Kept on a re-run; -NoOutOfScopeMailbox goes back.

.PARAMETER CreateSharedMailboxes
Create -Mailbox2 / -OutOfScopeMailbox as shared mailboxes (no licence) when they do not exist.

.PARAMETER CreateRooms
Create a room mailbox (ewsgraph-room-1) and a room list (ewsgraph-rooms) with it, for the room tests
(account.protocol.get_roomlists() / get_rooms()); teardown.ps1 removes them.

.PARAMETER CreateDistributionLists
Create the distribution lists ewsgraph-dl-nested (the mailbox) and ewsgraph-dl (the mailbox, the room
and ewsgraph-dl-nested), for account.protocol.expand_dl() / resolve_names(); teardown.ps1 removes them.
.PARAMETER SecretDays
Lifetime of new client secrets, in days (1-180, default 30).

.PARAMETER RotateSecrets
Create new client secrets even when the ones in .env.live are still valid.

.PARAMETER SkipEws
No EWS: revoke full_access_as_app and leave the Exchange EWS settings alone (EWSGRAPH_EWS_ENABLED=0).

.PARAMETER TenantId
Tenant ID or domain to sign in to, if the account can reach several tenants.

.PARAMETER UseDeviceCode
Sign in with a device code (a code to type at microsoft.com/devicelogin) instead of a browser window.

.PARAMETER EnvFile
Where to write the configuration. Default: .env.live in the project root.

.EXAMPLE
pwsh ./tools/tenant/setup.ps1

.EXAMPLE
pwsh ./tools/tenant/setup.ps1 -OutOfScopeMailbox ewsgraph-outside@contoso.onmicrosoft.com -CreateSharedMailboxes
#>
[CmdletBinding()]
param(
    [string]$Mailbox,
    [string]$Mailbox2,
    [switch]$NoMailbox2,
    [string]$OutOfScopeMailbox,
    [switch]$NoOutOfScopeMailbox,
    [switch]$CreateSharedMailboxes,
    [switch]$CreateRooms,
    [switch]$CreateDistributionLists,
    [ValidateRange(1, 180)][int]$SecretDays = 30,
    [switch]$RotateSecrets,
    [switch]$SkipEws,
    [string]$TenantId,
    [switch]$UseDeviceCode,
    [string]$EnvFile
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'common.ps1')

# --- helpers -------------------------------------------------------------------------------------------

function Assert-Address([string]$Label, [string]$Value) {
    if ($Value -and $Value -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "$Label '$Value' is not an e-mail address." }
}

function Get-ResourceServicePrincipal([string]$AppId, [string]$ExpectedName, [switch]$Optional) {
    $principal = Get-ServicePrincipalByAppId -AppId $AppId -Select 'id,appId,displayName,appRoles,oauth2PermissionScopes'
    if (-not $principal) {
        if ($Optional) { return $null }
        throw ("The service principal of '$ExpectedName' ($AppId) is not in this tenant. For Exchange Online this " +
            'usually means no Exchange licence has been assigned yet, or it was assigned minutes ago: wait an hour ' +
            'and run the script again, or add -SkipEws.')
    }
    if ($principal.displayName -ne $ExpectedName) {
        Write-Warn "The resource app $AppId is called '$($principal.displayName)', expected '$ExpectedName'."
    }
    $principal
}

function Resolve-AppRole($ResourceSp, [string]$Value) {
    $roles = @($ResourceSp.appRoles | Where-Object { $_.value -eq $Value -and @($_.allowedMemberTypes) -contains 'Application' })
    if ($roles.Count -ne 1) {
        throw "Application permission '$Value' not found on '$($ResourceSp.displayName)' ($($roles.Count) matches)."
    }
    $roles[0]
}

function Resolve-DelegatedScope($ResourceSp, [string]$Value) {
    $scopes = @($ResourceSp.oauth2PermissionScopes | Where-Object { $_.value -eq $Value })
    if ($scopes.Count -ne 1) {
        throw "Delegated permission '$Value' not found on '$($ResourceSp.displayName)' ($($scopes.Count) matches)."
    }
    $scopes[0]
}

# Admin consent for delegated permissions, for every user (an oauth2PermissionGrant with consentType
# AllPrincipals): afterwards the grant holds exactly -Values; with no -Values it is removed.
function Sync-DelegatedGrant {
    param([Parameter(Mandatory)]$ClientSp, [Parameter(Mandatory)]$ResourceSp, [string[]]$Values = @())
    foreach ($value in $Values) { Resolve-DelegatedScope $ResourceSp $value | Out-Null }
    $wanted = (@($Values | Sort-Object -Unique) -join ' ')
    $filter = "clientId eq '$($ClientSp.id)' and resourceId eq '$($ResourceSp.id)' and consentType eq 'AllPrincipals'"
    $current = @(Get-GraphAll -Path 'oauth2PermissionGrants' -Query @{ '$filter' = $filter })
    $grant = $current | Select-Object -First 1
    foreach ($extra in @($current | Select-Object -Skip 1)) {
        Invoke-Graph -Method DELETE -Path "oauth2PermissionGrants/$($extra.id)" | Out-Null
    }
    if (-not $wanted) {
        if ($grant) {
            Write-Step "Revoking the delegated permissions ($($ResourceSp.displayName)) of '$($ClientSp.displayName)'"
            Invoke-Graph -Method DELETE -Path "oauth2PermissionGrants/$($grant.id)" | Out-Null
        }
        return
    }
    $have = (@(([string]$grant.scope) -split ' ' | Where-Object { $_ } | Sort-Object -Unique) -join ' ')
    if ($grant -and $have -eq $wanted) {
        Write-Note "Already granted (delegated, all users): $wanted ($($ResourceSp.displayName))"
    } elseif ($grant) {
        Write-Step "Granting delegated $wanted ($($ResourceSp.displayName)) to '$($ClientSp.displayName)': admin consent"
        Invoke-Graph -Method PATCH -Path "oauth2PermissionGrants/$($grant.id)" -Body @{ scope = $wanted } | Out-Null
    } else {
        Write-Step "Granting delegated $wanted ($($ResourceSp.displayName)) to '$($ClientSp.displayName)': admin consent"
        Invoke-WithRetry -What 'delegated grant' -RetryBlock {
            Invoke-Graph -Method POST -Path 'oauth2PermissionGrants' -Body @{
                clientId = $ClientSp.id
                consentType = 'AllPrincipals'
                resourceId = $ResourceSp.id
                scope = $wanted
            }
        } | Out-Null
    }
}

# The delegated app's API permissions list, redirect URIs and token settings, set on every run.
function Set-DelegatedAppSettings($App, [object[]]$Scopes) {
    $access = [System.Collections.Generic.List[object]]::new()
    foreach ($entry in $Scopes) {
        if (-not $entry.Resource -or -not @($entry.Values).Count) { continue }
        $access.Add(@{
            resourceAppId = $entry.Resource.appId
            resourceAccess = @($entry.Values | ForEach-Object { @{ id = (Resolve-DelegatedScope $entry.Resource $_).id; type = 'Scope' } })
        })
    }
    Invoke-Graph -Method PATCH -Path "applications/$($App.id)" -Body @{
        requiredResourceAccess = $access.ToArray()
        web = @{ redirectUris = @($script:DelegatedWebRedirectUri) }
        publicClient = @{ redirectUris = @($script:DelegatedPublicRedirectUri) }
        isFallbackPublicClient = $false
    } | Out-Null
    Write-Note "Redirect URIs: $script:DelegatedWebRedirectUri (web), $script:DelegatedPublicRedirectUri (mobile and desktop)"
}

function Get-RoleValue($ResourceSp, [string]$RoleId) {
    $role = @($ResourceSp.appRoles | Where-Object { $_.id -eq $RoleId }) | Select-Object -First 1
    if ($role) { $role.value } else { $RoleId }
}

function Set-TestApp([string]$Name) {
    $apps = @(Get-AppsByName $Name)
    if ($apps.Count -gt 1) {
        throw ("There are $($apps.Count) app registrations named '$Name'. Run tools/tenant/teardown.ps1 " +
            '(it removes all of them), then this script again.')
    }
    if ($apps.Count -eq 1) {
        Write-Step "Using the existing app registration '$Name' (client id $($apps[0].appId))"
        return $apps[0]
    }
    Write-Step "Creating the app registration '$Name'"
    Invoke-Graph -Method POST -Path 'applications' -Body @{
        displayName = $Name
        signInAudience = 'AzureADMyOrg'
        description = $script:AppDescription
    }
}

function Set-AppServicePrincipal($App) {
    $principal = Get-ServicePrincipalByAppId -AppId $App.appId
    if ($principal) { return $principal }
    Write-Step "Creating the service principal (enterprise application) of '$($App.displayName)'"
    Invoke-WithRetry -What 'create service principal' -RetryBlock {
        Invoke-Graph -Method POST -Path 'servicePrincipals' -Body @{ appId = $App.appId }
    }
}

# Grants each permission in -Values (admin consent = an app role assignment on the resource); with -Exact
# also revokes every other permission of that resource. Returns the role ids granted afterwards.
function Sync-Grants {
    param([Parameter(Mandatory)]$ClientSp, [Parameter(Mandatory)]$ResourceSp, [string[]]$Values = @(), [switch]$Exact)
    $wanted = @{}
    foreach ($value in $Values) { $wanted[(Resolve-AppRole $ResourceSp $value).id] = $value }
    $current = @(Get-GraphAll -Path "servicePrincipals/$($ClientSp.id)/appRoleAssignments" |
        Where-Object { $_.resourceId -eq $ResourceSp.id })
    $granted = [System.Collections.Generic.List[string]]::new()
    foreach ($assignment in $current) {
        $roleName = Get-RoleValue $ResourceSp $assignment.appRoleId
        if ($wanted.ContainsKey($assignment.appRoleId)) {
            Write-Note "Already granted: $roleName ($($ResourceSp.displayName))"
            $granted.Add($assignment.appRoleId)
        } elseif (-not $Exact) {
            $granted.Add($assignment.appRoleId)
        } else {
            Write-Step "Revoking $roleName ($($ResourceSp.displayName)) from '$($ClientSp.displayName)'"
            Invoke-Graph -Method DELETE -Path "servicePrincipals/$($ClientSp.id)/appRoleAssignments/$($assignment.id)" | Out-Null
        }
    }
    foreach ($roleId in @($wanted.Keys)) {
        if ($granted -contains $roleId) { continue }
        Write-Step "Granting $($wanted[$roleId]) ($($ResourceSp.displayName)) to '$($ClientSp.displayName)': admin consent"
        Invoke-WithRetry -What 'grant' -RetryBlock {
            Invoke-Graph -Method POST -Path "servicePrincipals/$($ClientSp.id)/appRoleAssignments" -Body @{
                principalId = $ClientSp.id
                resourceId = $ResourceSp.id
                appRoleId = $roleId
            }
        } | Out-Null
        $granted.Add($roleId)
    }
    $granted | Sort-Object -Unique
}

# The app's "API permissions" list (requiredResourceAccess) mirrors what is granted, so the portal shows
# no "not granted" rows and nobody re-adds a tenant-wide grant with the portal's consent button.
function Set-RequiredResourceAccess($App, [object[]]$Grants) {
    $access = [System.Collections.Generic.List[object]]::new()
    foreach ($grant in $Grants) {
        $roleIds = @($grant.RoleIds | Where-Object { $_ })
        if (-not $grant.Resource -or $roleIds.Count -eq 0) { continue }
        $access.Add(@{
            resourceAppId = $grant.Resource.appId
            resourceAccess = @($roleIds | ForEach-Object { @{ id = $_; type = 'Role' } })
        })
    }
    Invoke-Graph -Method PATCH -Path "applications/$($App.id)" -Body @{ requiredResourceAccess = $access.ToArray() } | Out-Null
}

# Keeps the secret in .env.live while Entra ID still has it and it is valid for 2 more days; otherwise
# adds a new one and removes the older secrets this script made (display name prefix ewsgraph-setup).
function Sync-Secret {
    param([Parameter(Mandatory)]$App, [string]$ExistingSecret, [string]$KnownKeyId, [int]$Days, [switch]$Rotate)
    $current = Invoke-Graph -Method GET -Path "applications/$($App.id)" -Query @{ '$select' = 'id,passwordCredentials' }
    $credentials = @($current.passwordCredentials | Where-Object { $_ })
    if (-not $Rotate -and $ExistingSecret -and $KnownKeyId) {
        $known = @($credentials | Where-Object { $_.keyId -eq $KnownKeyId }) | Select-Object -First 1
        if ($known) {
            $knownEnd = ConvertTo-UtcDate $known.endDateTime
            if ($knownEnd -gt [datetime]::UtcNow.AddDays(2)) {
                Write-Note "Keeping the client secret of '$($App.displayName)' (expires $(Format-Utc $knownEnd))"
                return @{ Secret = $ExistingSecret; KeyId = $KnownKeyId; End = $knownEnd; Reused = $true }
            }
        }
    }
    Write-Step "Creating a client secret for '$($App.displayName)', valid $Days days"
    $secretBody = @{
        passwordCredential = @{
            displayName = "$script:SecretPrefix $([datetime]::UtcNow.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture))"
            endDateTime = Format-Utc ([datetime]::UtcNow.AddDays($Days))
        }
    }
    $created = Invoke-WithRetry -What 'create secret' -RetryBlock {
        Invoke-Graph -Method POST -Path "applications/$($App.id)/addPassword" -Body $secretBody
    }
    if (-not $created.secretText) { throw "Graph returned no secret for '$($App.displayName)'." }
    foreach ($old in $credentials) {
        if ($old.displayName -like "$script:SecretPrefix*" -and $old.keyId -ne $created.keyId) {
            Write-Note "Removing an older setup secret of '$($App.displayName)' (key id $($old.keyId))"
            Invoke-Graph -Method POST -Path "applications/$($App.id)/removePassword" -Body @{ keyId = $old.keyId } | Out-Null
        }
    }
    @{ Secret = $created.secretText; KeyId = $created.keyId; End = (ConvertTo-UtcDate $created.endDateTime); Reused = $false }
}

# --- inputs --------------------------------------------------------------------------------------------

$envPath = Resolve-EnvPath $EnvFile
$existing = Read-EnvFile $envPath
$state = Read-Json $script:StateFile

if ($NoMailbox2) { $Mailbox2 = '' }
elseif (-not $PSBoundParameters.ContainsKey('Mailbox2')) { $Mailbox2 = [string]$existing['EWSGRAPH_MAILBOX_2'] }
if ($NoOutOfScopeMailbox) { $OutOfScopeMailbox = '' }
elseif (-not $PSBoundParameters.ContainsKey('OutOfScopeMailbox')) { $OutOfScopeMailbox = [string]$existing['EWSGRAPH_OUT_OF_SCOPE_MAILBOX'] }
if (-not $Mailbox) { $Mailbox = [string]$existing['EWSGRAPH_MAILBOX'] }
Assert-Address 'Mailbox2' $Mailbox2
Assert-Address 'OutOfScopeMailbox' $OutOfScopeMailbox
$scoped = -not [string]::IsNullOrWhiteSpace($OutOfScopeMailbox)

Write-Host ''
Write-Step 'Checking PowerShell modules'
Assert-Modules

Write-Step 'Signing in to Microsoft Graph: a browser window opens; use the Global Administrator account'
$context = Connect-GraphAdmin -Scopes $script:SetupGraphScopes -TenantId $TenantId -UseDeviceCode:$UseDeviceCode
$adminUpn = [string]$context.Account
$tenantGuid = [string]$context.TenantId
if (-not $Mailbox) { $Mailbox = $adminUpn }
Assert-Address 'Mailbox' $Mailbox
if ($scoped -and ($OutOfScopeMailbox -eq $Mailbox -or $OutOfScopeMailbox -eq $Mailbox2)) {
    throw 'OutOfScopeMailbox must differ from Mailbox and Mailbox2.'
}

$failures = [System.Collections.Generic.List[string]]::new()
$fatal = $false
$mainMailboxMissing = $false
try {
    $tenantDomain = ''
    try {
        $organization = @((Invoke-Graph -Method GET -Path 'organization' -Query @{ '$select' = 'id,verifiedDomains' }).value)[0]
        $tenantDomain = [string](@($organization.verifiedDomains | Where-Object { $_.isInitial }) | Select-Object -First 1).name
    } catch {
        Write-Warn "Could not read the tenant's domains: $($_.Exception.Message)"
    }
    if (-not $tenantDomain) { $tenantDomain = ($adminUpn -split '@')[-1] }

    Write-Step 'Looking up Microsoft Graph and Office 365 Exchange Online and their application permissions'
    $graphSp = Get-ResourceServicePrincipal -AppId $script:GraphResourceAppId -ExpectedName 'Microsoft Graph'
    $exchangeSp = Get-ResourceServicePrincipal -AppId $script:ExchangeResourceAppId -ExpectedName 'Office 365 Exchange Online' -Optional:$SkipEws
    foreach ($value in $script:GraphRoles) { Resolve-AppRole $graphSp $value | Out-Null }
    if (-not $SkipEws) { Resolve-AppRole $exchangeSp $script:EwsRole | Out-Null }
    Write-Note "Found: $($script:GraphRoles -join ', ')$(if (-not $SkipEws) { ", $script:EwsRole" })"

    # Main app. In scoped mode its Graph grants are left as they are here and revoked only after the
    # RBAC scope exists (below), so a failed Exchange step never leaves the app with no access at all.
    $main = Set-TestApp $script:MainAppName
    $mainSp = Set-AppServicePrincipal $main
    if ($scoped) {
        $mainGraph = @(Sync-Grants -ClientSp $mainSp -ResourceSp $graphSp)
    } else {
        $mainGraph = @(Sync-Grants -ClientSp $mainSp -ResourceSp $graphSp -Values $script:GraphRoles -Exact)
    }
    $mainExchange = @()
    if ($exchangeSp) {
        $ewsValues = if ($SkipEws) { @() } else { @($script:EwsRole) }
        $mainExchange = @(Sync-Grants -ClientSp $mainSp -ResourceSp $exchangeSp -Values $ewsValues -Exact)
    }
    Set-RequiredResourceAccess $main @(@{ Resource = $graphSp; RoleIds = $mainGraph }, @{ Resource = $exchangeSp; RoleIds = $mainExchange })

    # App without Mail.Send: exactly Mail.ReadWrite, nothing else.
    $nosend = Set-TestApp $script:NoSendAppName
    $nosendSp = Set-AppServicePrincipal $nosend
    $nosendGraph = @(Sync-Grants -ClientSp $nosendSp -ResourceSp $graphSp -Values $script:NoSendGraphRoles -Exact)
    if ($exchangeSp) { Sync-Grants -ClientSp $nosendSp -ResourceSp $exchangeSp -Exact | Out-Null }
    Set-RequiredResourceAccess $nosend @(@{ Resource = $graphSp; RoleIds = $nosendGraph })

    # App for signing in as a user: delegated permissions only, no application permissions.
    $delegated = Set-TestApp $script:DelegatedAppName
    $delegatedSp = Set-AppServicePrincipal $delegated
    Sync-Grants -ClientSp $delegatedSp -ResourceSp $graphSp -Exact | Out-Null
    Sync-DelegatedGrant -ClientSp $delegatedSp -ResourceSp $graphSp -Values $script:DelegatedGraphScopes
    $delegatedEws = @()
    if ($exchangeSp) {
        Sync-Grants -ClientSp $delegatedSp -ResourceSp $exchangeSp -Exact | Out-Null
        $delegatedEws = if ($SkipEws) { @() } else { @($script:DelegatedEwsScope) }
        Sync-DelegatedGrant -ClientSp $delegatedSp -ResourceSp $exchangeSp -Values $delegatedEws
    }
    Set-DelegatedAppSettings $delegated @(
        @{ Resource = $graphSp; Values = $script:DelegatedGraphScopes },
        @{ Resource = $exchangeSp; Values = $delegatedEws }
    )

    $mainKnownSecret = if ($existing['EWSGRAPH_CLIENT_ID'] -eq $main.appId) { [string]$existing['EWSGRAPH_CLIENT_SECRET'] } else { '' }
    $nosendKnownSecret = if ($existing['EWSGRAPH_NOSEND_CLIENT_ID'] -eq $nosend.appId) { [string]$existing['EWSGRAPH_NOSEND_CLIENT_SECRET'] } else { '' }
    $mainSecret = Sync-Secret -App $main -ExistingSecret $mainKnownSecret -KnownKeyId ([string]$state.apps.main.secretKeyId) -Days $SecretDays -Rotate:$RotateSecrets
    $nosendSecret = Sync-Secret -App $nosend -ExistingSecret $nosendKnownSecret -KnownKeyId ([string]$state.apps.nosend.secretKeyId) -Days $SecretDays -Rotate:$RotateSecrets
    $delegatedKnownSecret = if ($existing['EWSGRAPH_DELEGATED_CLIENT_ID'] -eq $delegated.appId) { [string]$existing['EWSGRAPH_DELEGATED_CLIENT_SECRET'] } else { '' }
    $delegatedSecret = Sync-Secret -App $delegated -ExistingSecret $delegatedKnownSecret -KnownKeyId ([string]$state.apps.delegated.secretKeyId) -Days $SecretDays -Rotate:$RotateSecrets

    # Exchange Online, in its own pwsh process. If it cannot even start, .env.live is still written below.
    $exchangeInput = @{
        adminUpn = $adminUpn
        useDeviceCode = [bool]$UseDeviceCode
        mainAppId = $main.appId
        mainSpId = $mainSp.id
        mainName = $script:MainAppName
        mailbox = $Mailbox
        mailbox2 = $Mailbox2
        outOfScopeMailbox = $OutOfScopeMailbox
        createSharedMailboxes = [bool]$CreateSharedMailboxes
        createRooms = [bool]$CreateRooms
        createDistributionLists = [bool]$CreateDistributionLists
        configureEws = (-not $SkipEws)
        scoped = $scoped
    }
    try {
        $exchange = Invoke-ExchangeStep -Step Setup -Data $exchangeInput
    } catch {
        $exchange = [pscustomobject]@{
            ok = $false; mailboxes = @(); createdMailboxes = @(); ews = 'failed'; ewsAllowList = 'failed'
            ewsParameters = ''; rbac = 'failed'; rbacChecks = @(); warnings = @(); errors = @("$($_.Exception.Message)")
        }
    }
    foreach ($text in @($exchange.errors | Where-Object { $_ })) { $failures.Add("Exchange Online: $text") }

    $outOfScopeReady = $false
    if ($scoped) {
        if ($exchange.rbac -eq 'configured') {
            Write-Step 'Revoking the tenant-wide Graph mail permissions of the main app (RBAC scope now gives the access)'
            $mainGraph = @(Sync-Grants -ClientSp $mainSp -ResourceSp $graphSp -Exact)
            Set-RequiredResourceAccess $main @(@{ Resource = $graphSp; RoleIds = $mainGraph }, @{ Resource = $exchangeSp; RoleIds = $mainExchange })
            $outOfScopeReady = $true
        } else {
            $failures.Add('The RBAC scope was not set up, so the main app keeps its tenant-wide permissions and the 403 test stays off.')
        }
    }

    $mailbox2Value = $Mailbox2
    if ($Mailbox2 -and @($exchange.mailboxes | Where-Object { $_.address -eq $Mailbox2 -and $_.status -ne 'missing' }).Count -eq 0) {
        $mailbox2Value = ''
    }
    $mainMailboxMissing = @($exchange.mailboxes | Where-Object { $_.address -eq $Mailbox -and $_.status -eq 'missing' }).Count -gt 0
    $ewsReady = (-not $SkipEws) -and ($mainExchange.Count -gt 0) -and ($exchange.ews -eq 'configured')

    # --- .env.live -------------------------------------------------------------------------------------
    $values = [ordered]@{
        'EWSGRAPH_LIVE' = '1'
        'EWSGRAPH_TENANT_ID' = $tenantGuid
        'EWSGRAPH_CLIENT_ID' = [string]$main.appId
        'EWSGRAPH_CLIENT_SECRET' = [string]$mainSecret.Secret
        'EWSGRAPH_CERTIFICATE_PATH' = [string]$existing['EWSGRAPH_CERTIFICATE_PATH']
        'EWSGRAPH_CERTIFICATE_THUMBPRINT' = [string]$existing['EWSGRAPH_CERTIFICATE_THUMBPRINT']
        'EWSGRAPH_CERTIFICATE_PASSPHRASE' = [string]$existing['EWSGRAPH_CERTIFICATE_PASSPHRASE']
        'EWSGRAPH_MAILBOX' = $Mailbox
        'EWSGRAPH_MAILBOX_2' = $mailbox2Value
        'EWSGRAPH_OUT_OF_SCOPE_MAILBOX' = $(if ($outOfScopeReady) { $OutOfScopeMailbox } else { '' })
        'EWSGRAPH_NOSEND_CLIENT_ID' = [string]$nosend.appId
        'EWSGRAPH_NOSEND_CLIENT_SECRET' = [string]$nosendSecret.Secret
        'EWSGRAPH_DELEGATED_CLIENT_ID' = [string]$delegated.appId
        'EWSGRAPH_DELEGATED_CLIENT_SECRET' = [string]$delegatedSecret.Secret
        'EWSGRAPH_EWS_ENABLED' = $(if ($ewsReady) { '1' } else { '0' })
    }
    $comments = @{
        'EWSGRAPH_CLIENT_SECRET' = "# EWSGRAPH_CLIENT_SECRET expires $(Format-Utc $mainSecret.End)"
        'EWSGRAPH_NOSEND_CLIENT_SECRET' = "# EWSGRAPH_NOSEND_CLIENT_SECRET expires $(Format-Utc $nosendSecret.End)"
        'EWSGRAPH_DELEGATED_CLIENT_SECRET' = "# EWSGRAPH_DELEGATED_CLIENT_SECRET expires $(Format-Utc $delegatedSecret.End)"
    }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("# Written by tools/tenant/setup.ps1 at $(Format-Utc ([datetime]::UtcNow)). Contains secrets: never commit or send it.")
    $lines.Add('# Check it: .venv/bin/python tools/tenant/check_env.py    Remove everything: pwsh ./tools/tenant/teardown.ps1')
    foreach ($key in $values.Keys) {
        if ($comments.ContainsKey($key)) { $lines.Add($comments[$key]) }
        $lines.Add((Format-EnvLine $key $values[$key]))
    }
    $kept = @($existing.Keys | Where-Object { $script:EnvKeys -notcontains $_ })
    if ($kept.Count) {
        $lines.Add('# Kept from the previous file:')
        foreach ($key in $kept) { $lines.Add((Format-EnvLine $key ([string]$existing[$key]))) }
    }
    Write-EnvFile $envPath $lines.ToArray()

    $created = @(@($state.createdMailboxes) + @($exchange.createdMailboxes) | Where-Object { $_ } | Sort-Object -Unique)
    $createdRooms = @(@($state.createdRooms) + @($exchange.createdRooms) | Where-Object { $_ } | Sort-Object -Unique)
    $createdLists = @(@($state.createdDistributionLists) + @($exchange.createdDistributionLists) | Where-Object { $_ } | Sort-Object -Unique)
    Save-Json ([ordered]@{
        updated = Format-Utc ([datetime]::UtcNow)
        tenantId = $tenantGuid
        tenantDomain = $tenantDomain
        adminUpn = $adminUpn
        mode = $(if ($outOfScopeReady) { 'rbac-scope' } else { 'entra-grants' })
        apps = [ordered]@{
            main = [ordered]@{ displayName = $script:MainAppName; appId = $main.appId; objectId = $main.id; spId = $mainSp.id
                secretKeyId = $mainSecret.KeyId; secretEnd = Format-Utc $mainSecret.End }
            nosend = [ordered]@{ displayName = $script:NoSendAppName; appId = $nosend.appId; objectId = $nosend.id; spId = $nosendSp.id
                secretKeyId = $nosendSecret.KeyId; secretEnd = Format-Utc $nosendSecret.End }
            delegated = [ordered]@{ displayName = $script:DelegatedAppName; appId = $delegated.appId; objectId = $delegated.id; spId = $delegatedSp.id
                secretKeyId = $delegatedSecret.KeyId; secretEnd = Format-Utc $delegatedSecret.End }
        }
        createdMailboxes = $created
        createdRooms = $createdRooms
        createdDistributionLists = $createdLists
        ewsAllowList = [string]$exchange.ewsAllowList
    }) $script:StateFile

    # --- summary (no secrets) --------------------------------------------------------------------------
    $none = '(none)'
    Write-Host ''
    Write-Host '==================== Send these lines back (none of them is secret) ====================' -ForegroundColor Green
    Write-Host "Tenant domain:          $tenantDomain"
    Write-Host "Tenant ID:              $tenantGuid"
    Write-Host "Client ID (main):       $($main.appId)"
    Write-Host "Client ID (no send):    $($nosend.appId)"
    Write-Host "Client ID (delegated):  $($delegated.appId)"
    Write-Host "Mailbox:                $Mailbox$(if ($mainMailboxMissing) { '   (NOT FOUND in Exchange Online)' })"
    Write-Host "Mailbox 2:              $(if ($mailbox2Value) { $mailbox2Value } else { $none })"
    Write-Host "Out-of-scope mailbox:   $(if ($outOfScopeReady) { $OutOfScopeMailbox } else { $none })"
    Write-Host "Permissions mode:       $(if ($outOfScopeReady) { 'RBAC for Applications scope (403 test on)' } else { 'Entra ID grants, tenant-wide' })"
    Write-Host "EWS for exchangelib:    $(if ($ewsReady) { 'allowed' } else { 'off' }) (allow list: $($exchange.ewsAllowList))"
    if ($exchange.ewsParameters) { Write-Host "Ews* parameters:        $($exchange.ewsParameters)" }
    Write-Host "Secrets expire:         $(Format-Utc $mainSecret.End) (main), $(Format-Utc $nosendSecret.End) (no send), $(Format-Utc $delegatedSecret.End) (delegated)"
    foreach ($check in @($exchange.rbacChecks | Where-Object { $_ })) {
        Write-Host "RBAC check:             $($check.mailbox) $($check.role) InScope=$($check.inScope)"
    }
    foreach ($text in @($exchange.warnings | Where-Object { $_ })) { Write-Host "Warning:                $text" }
    foreach ($text in $failures) { Write-Host "Error:                  $text" }
    Write-Host '=========================================================================================' -ForegroundColor Green
    Write-Host ".env.live (holds the secrets: never send it): $envPath"
    Write-Host ''
    Write-Host 'Next (from the project folder; wait 2-5 minutes after a first run, new apps need it):'
    Write-Host '  .venv/bin/python tools/tenant/check_env.py --doctor'
    Write-Host '  .venv/bin/python tools/tenant/delegated_login.py   (signs in as the mailbox user for the delegated tests)'
    Write-Host '  .venv/bin/pytest -m live tests/live'
    if ($outOfScopeReady) { Write-Host '  (RBAC scope changes reach Exchange in 30 minutes to 2 hours: run the 403 test after that.)' }
} catch {
    Write-Host ''
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host 'Fix the cause and run the script again: it reuses everything already done.'
    $fatal = $true
} finally {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}
if ($fatal) { exit 1 }

if ($mainMailboxMissing) { $failures.Add("The mailbox $Mailbox was not found.") }
if ($failures.Count) {
    Write-Host ''
    Write-Host "Finished with $($failures.Count) problem(s), listed above. Fix them and run this script again: it reuses what is done." -ForegroundColor Yellow
    exit 1
}
Write-Host 'Done.' -ForegroundColor Green
exit 0
