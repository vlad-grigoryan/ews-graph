#Requires -Version 7.2
<#
.SYNOPSIS
Removes what tools/tenant/setup.ps1 created: both app registrations, the EWS allow-list entries, the RBAC
scope and the shared mailboxes it made. Safe to run again.

.DESCRIPTION
Signs in as the tenant's Global Administrator (Microsoft Graph, then Exchange Online) and removes:
  - in Exchange Online: the RBAC for Applications role assignments (ewsgraph-test-*), the management scope
    ewsgraph-test-scope, the apps' Exchange service principals, the apps' client ids from the EWS app allow
    list, and the shared mailboxes that setup.ps1 created (recorded in tools/tenant/out/state.json);
  - in Entra ID: the service principals and the app registrations "ewsgraph-test", "ewsgraph-test-nosend"
    and "ewsgraph-test-delegated" (every app with these names), then purges them from the deleted items;
  - locally: .env.live and tools/tenant/out/ (unless -KeepEnvFile).
It does not change EwsEnabled settings and does not cancel the trial: see docs/TENANT_SETUP.md, step 8.

.PARAMETER KeepMailboxes
Leave the shared mailboxes that setup.ps1 created.

.PARAMETER KeepEnvFile
Leave .env.live and tools/tenant/out/ in place.

.PARAMETER SkipExchange
Only remove the Entra ID apps (no Exchange Online sign-in). Exchange leftovers stay.

.PARAMETER Yes
Do not ask for confirmation.

.PARAMETER TenantId
Tenant ID or domain to sign in to.

.PARAMETER UseDeviceCode
Sign in with a device code instead of a browser window.

.PARAMETER EnvFile
The .env.live to remove. Default: .env.live in the project root.
#>
[CmdletBinding()]
param(
    [switch]$KeepMailboxes,
    [switch]$KeepEnvFile,
    [switch]$SkipExchange,
    [switch]$Yes,
    [string]$TenantId,
    [switch]$UseDeviceCode,
    [string]$EnvFile
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'common.ps1')

$envPath = Resolve-EnvPath $EnvFile
$state = Read-Json $script:StateFile
$existing = Read-EnvFile $envPath

Write-Step 'Checking PowerShell modules'
if ($SkipExchange) { Assert-Modules -Names 'Microsoft.Graph.Authentication' } else { Assert-Modules }

Write-Step 'Signing in to Microsoft Graph: a browser window opens; use the Global Administrator account'
$context = Connect-GraphAdmin -Scopes $script:TeardownGraphScopes -TenantId $TenantId -UseDeviceCode:$UseDeviceCode

$problems = [System.Collections.Generic.List[string]]::new()
$fatal = $false
try {
    # Every app with one of the three names, plus app ids known from an earlier run (state, .env.live)
    # whose apps may already be gone: their Exchange leftovers are still removed.
    $apps = @(@(Get-AppsByName $script:MainAppName) + @(Get-AppsByName $script:NoSendAppName) +
        @(Get-AppsByName $script:DelegatedAppName) | Where-Object { $_ })
    $knownIds = @(
        [string]$state.apps.main.appId, [string]$state.apps.nosend.appId, [string]$state.apps.delegated.appId,
        [string]$existing['EWSGRAPH_CLIENT_ID'], [string]$existing['EWSGRAPH_NOSEND_CLIENT_ID'],
        [string]$existing['EWSGRAPH_DELEGATED_CLIENT_ID']
    ) | Where-Object { $_ }
    $appIds = @(@($apps | ForEach-Object { [string]$_.appId }) + @($knownIds) | Sort-Object -Unique)
    $mailboxes = @()
    $rooms = @()
    $lists = @()
    if (-not $KeepMailboxes) {
        $mailboxes = @(@($state.createdMailboxes) | Where-Object { $_ })
        $rooms = @(@($state.createdRooms) | Where-Object { $_ })
        $lists = @(@($state.createdDistributionLists) | Where-Object { $_ })
    }

    Write-Host ''
    Write-Host 'This removes:'
    foreach ($app in $apps) { Write-Host "  app registration '$($app.displayName)' (client id $($app.appId))" }
    if (-not $apps.Count) { Write-Host '  (no app registration named ewsgraph-test, ewsgraph-test-nosend or ewsgraph-test-delegated was found)' }
    if (-not $SkipExchange) {
        Write-Host "  Exchange Online: RBAC scope and role assignments, EWS allow-list entries for: $(if ($appIds.Count) { $appIds -join ', ' } else { '(none known)' })"
        foreach ($address in $mailboxes) { Write-Host "  shared mailbox $address (created by setup.ps1)" }
        foreach ($address in $rooms) { Write-Host "  room or room list $address (created by setup.ps1 -CreateRooms)" }
        foreach ($address in $lists) { Write-Host "  distribution list $address (created by setup.ps1 -CreateDistributionLists)" }
    }
    if (-not $KeepEnvFile) { Write-Host "  local files: $envPath and $script:OutDir" }
    if (-not $Yes) {
        $answer = Read-Host 'Type yes to continue'
        if ($answer -ne 'yes') { Write-Host 'Nothing was changed.'; exit 0 }
    }

    $exchangeOk = $true
    if (-not $SkipExchange) {
        try {
            $exchange = Invoke-ExchangeStep -Step Teardown -Data @{
                adminUpn = [string]$context.Account
                useDeviceCode = [bool]$UseDeviceCode
                appIds = $appIds
                removeMailboxes = $mailboxes
                removeRooms = $rooms
                removeDistributionLists = $lists
            }
            foreach ($text in @($exchange.errors | Where-Object { $_ })) { $problems.Add("Exchange Online: $text") }
            foreach ($text in @($exchange.warnings | Where-Object { $_ })) { Write-Warn $text }
            $exchangeOk = [bool]$exchange.ok
            Write-Note "EWS allow list: $($exchange.ewsAllowList); RBAC: $($exchange.rbac); removed mailboxes: $(@($exchange.removedMailboxes) -join ', '); removed rooms: $(@($exchange.removedRooms) -join ', '); removed distribution lists: $(@($exchange.removedDistributionLists) -join ', ')"
        } catch {
            $exchangeOk = $false
            $problems.Add("Exchange Online step: $($_.Exception.Message)")
        }
    }

    foreach ($app in $apps) {
        try {
            $principal = Get-ServicePrincipalByAppId -AppId $app.appId
            if ($principal) {
                Write-Step "Deleting the service principal of '$($app.displayName)'"
                Invoke-Graph -Method DELETE -Path "servicePrincipals/$($principal.id)" | Out-Null
            }
            Write-Step "Deleting the app registration '$($app.displayName)' (client id $($app.appId))"
            Invoke-Graph -Method DELETE -Path "applications/$($app.id)" | Out-Null
            # Deleted apps stay restorable for 30 days; purge so nothing of the test is left.
            try {
                Invoke-WithRetry -What 'purge' -Attempts 4 -RetryBlock {
                    Invoke-Graph -Method DELETE -Path "directory/deletedItems/$($app.id)"
                } | Out-Null
                Write-Note 'Purged from deleted items'
            } catch {
                Write-Warn "Could not purge it from deleted items (it is deleted; Entra ID removes it after 30 days): $($_.Exception.Message)"
            }
        } catch {
            $problems.Add("Deleting '$($app.displayName)': $($_.Exception.Message)")
        }
    }

    if ($problems.Count -eq 0 -and $exchangeOk -and -not $KeepEnvFile) {
        if (Test-Path -LiteralPath $envPath) { Remove-Item -LiteralPath $envPath; Write-Note "Removed $envPath" }
        if (Test-Path -LiteralPath $script:OutDir) { Remove-Item -LiteralPath $script:OutDir -Recurse; Write-Note "Removed $script:OutDir" }
    } elseif (-not $KeepEnvFile) {
        Write-Note 'Local files are kept (something was not removed), so a second run can finish the job.'
    }
} catch {
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    $fatal = $true
} finally {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}

if ($fatal -or $problems.Count) {
    foreach ($text in $problems) { Write-Host "Problem: $text" -ForegroundColor Yellow }
    Write-Host 'Run this script again; it removes only what is still there.' -ForegroundColor Yellow
    exit 1
}
Write-Host ''
Write-Host 'Done. Still to do by hand: cancel the trial before it bills (docs/TENANT_SETUP.md, step 8).' -ForegroundColor Green
exit 0
