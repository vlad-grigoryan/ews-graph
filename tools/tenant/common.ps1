# Shared helpers for setup.ps1, teardown.ps1 and exchange.ps1 (dot-sourced, PowerShell 7).
#
# Microsoft Graph is called through Invoke-MgGraphRequest (module Microsoft.Graph.Authentication) with
# plain v1.0 REST paths, so only that one Graph module is needed and every call matches the Graph REST
# reference one to one. Secrets pass through here only in Write-EnvFile, which writes them to .env.live.

# --- names and fixed IDs -------------------------------------------------------------------------------

$script:MainAppName = 'ewsgraph-test'
$script:NoSendAppName = 'ewsgraph-test-nosend'
$script:DelegatedAppName = 'ewsgraph-test-delegated'
$script:AppDescription = 'ewsgraph live tests. Created by tools/tenant/setup.ps1; remove with tools/tenant/teardown.ps1.'
# Client secrets created by setup.ps1 carry this display-name prefix; older ones with it are removed.
$script:SecretPrefix = 'ewsgraph-setup'

# Application (client) IDs of Microsoft's own resource apps. They are the same in every tenant:
# Microsoft Learn, "Verify first-party Microsoft applications in sign-in reports" lists them, and the
# Entra admin center shows them under Enterprise applications (filter "Microsoft Applications").
# setup.ps1 checks the display name it finds for each one at run time.
# Permission (app role) IDs are NOT hard-coded: they are looked up by value in each resource's appRoles.
$script:GraphResourceAppId = '00000003-0000-0000-c000-000000000000'     # Microsoft Graph
$script:ExchangeResourceAppId = '00000002-0000-0ff1-ce00-000000000000'  # Office 365 Exchange Online

$script:GraphRoles = @('Mail.ReadWrite', 'Mail.Send', 'Calendars.ReadWrite', 'MailboxSettings.ReadWrite', 'Contacts.ReadWrite',
    'Place.Read.All',        # account.protocol.get_roomlists() / get_rooms() (Graph /places)
    'User.Read.All',         # account.protocol.resolve_names() (Graph /users)
    'GroupMember.Read.All',  # account.protocol.expand_dl() and groups in resolve_names() (Graph /groups)
    'Tasks.ReadWrite.All')   # account.tasks (Microsoft To Do)
$script:NoSendGraphRoles = @('Mail.ReadWrite')
$script:EwsRole = 'full_access_as_app'

# The app for signing in as a user (delegated permissions, admin consent for all users of the tenant).
# EWS.AccessAsUser.All lets the live test get an EWS token, as an exchangelib app has, and check that
# ewsgraph swaps it for a Graph token. The web redirect URI is tools/tenant/delegated_login.py's local
# listener; http://localhost (Mobile and desktop) is for O365InteractiveConfiguration (MSAL).
$script:DelegatedGraphScopes = @('User.Read', 'Mail.ReadWrite', 'Mail.Send', 'Calendars.ReadWrite', 'MailboxSettings.ReadWrite',
    'Contacts.ReadWrite', 'User.ReadBasic.All', 'GroupMember.Read.All', 'Tasks.ReadWrite', 'offline_access', 'openid', 'profile')
$script:DelegatedEwsScope = 'EWS.AccessAsUser.All'
$script:DelegatedWebRedirectUri = 'http://localhost:8400/ewsgraph-callback'
$script:DelegatedPublicRedirectUri = 'http://localhost'

# RBAC for Applications (Exchange Online), used only for the out-of-scope (403) test.
$script:RbacScopeName = 'ewsgraph-test-scope'
$script:RbacRoles = @(
    'Application Mail.ReadWrite', 'Application Mail.Send',
    'Application Calendars.ReadWrite', 'Application MailboxSettings.ReadWrite', 'Application Contacts.ReadWrite'
)

$script:SetupGraphScopes = @('Application.ReadWrite.All', 'AppRoleAssignment.ReadWrite.All', 'DelegatedPermissionGrant.ReadWrite.All',
    'Organization.Read.All')
$script:TeardownGraphScopes = @('Application.ReadWrite.All')

$script:RequiredModules = @(
    @{ Name = 'Microsoft.Graph.Authentication'; Min = '2.0.0' },
    @{ Name = 'ExchangeOnlineManagement'; Min = '3.2.0' }
)

$script:GraphBase = 'https://graph.microsoft.com/v1.0'
$script:ProjectRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..' '..'))
$script:OutDir = Join-Path $PSScriptRoot 'out'   # git-ignored
$script:StateFile = Join-Path $script:OutDir 'state.json'
$script:DefaultEnvFile = Join-Path $script:ProjectRoot '.env.live'

# Every variable of src/ewsgraph/testing/live.py, in the order .env.live lists them.
$script:EnvKeys = @(
    'EWSGRAPH_LIVE', 'EWSGRAPH_TENANT_ID', 'EWSGRAPH_CLIENT_ID', 'EWSGRAPH_CLIENT_SECRET',
    'EWSGRAPH_CERTIFICATE_PATH', 'EWSGRAPH_CERTIFICATE_THUMBPRINT', 'EWSGRAPH_CERTIFICATE_PASSPHRASE', 'EWSGRAPH_MAILBOX', 'EWSGRAPH_MAILBOX_2',
    'EWSGRAPH_OUT_OF_SCOPE_MAILBOX', 'EWSGRAPH_NOSEND_CLIENT_ID', 'EWSGRAPH_NOSEND_CLIENT_SECRET',
    'EWSGRAPH_DELEGATED_CLIENT_ID', 'EWSGRAPH_DELEGATED_CLIENT_SECRET', 'EWSGRAPH_EWS_ENABLED'
)

# --- output --------------------------------------------------------------------------------------------

function Write-Step([string]$Text) { Write-Host "==> $Text" -ForegroundColor Cyan }
function Write-Note([string]$Text) { Write-Host "    $Text" }
function Write-Warn([string]$Text) { Write-Host "WARNING: $Text" -ForegroundColor Yellow }

function Format-Utc([datetime]$Value) {
    $Value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", [cultureinfo]::InvariantCulture)
}

function ConvertTo-UtcDate($Value) {
    if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
    [datetimeoffset]::Parse([string]$Value, [cultureinfo]::InvariantCulture).UtcDateTime
}

# --- modules and sign-in -------------------------------------------------------------------------------

function Assert-Modules([string[]]$Names) {
    $problems = @()
    foreach ($module in $script:RequiredModules) {
        if ($Names -and $Names -notcontains $module.Name) { continue }
        $found = Get-Module -ListAvailable -Name $module.Name | Sort-Object Version -Descending | Select-Object -First 1
        if (-not $found) {
            $problems += "Install-Module $($module.Name) -Scope CurrentUser"
            continue
        }
        if ($found.Version -lt [version]$module.Min) {
            $problems += "Update-Module $($module.Name)    (installed $($found.Version), need $($module.Min) or later)"
            continue
        }
        Write-Note "$($module.Name) $($found.Version)"
    }
    if ($problems.Count) {
        throw ("PowerShell modules are missing or too old. In pwsh, run:`n  " + ($problems -join "`n  ") +
            "`nThen start this script again. docs/TENANT_SETUP.md, step 2, has the details.")
    }
}

function Connect-GraphAdmin {
    param([Parameter(Mandatory)][string[]]$Scopes, [string]$TenantId, [switch]$UseDeviceCode)
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $connect = @{ Scopes = $Scopes; ContextScope = 'Process' }
    if ((Get-Command Connect-MgGraph).Parameters.ContainsKey('NoWelcome')) { $connect.NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    if ($UseDeviceCode) { $connect.UseDeviceCode = $true }
    Connect-MgGraph @connect | Out-Null
    $context = Get-MgContext
    if (-not $context -or -not $context.Account) { throw 'The sign-in to Microsoft Graph did not complete.' }
    $missing = @($Scopes | Where-Object { @($context.Scopes) -notcontains $_ })
    if ($missing.Count) {
        throw ("The sign-in did not grant: $($missing -join ', '). Sign in with the Global Administrator " +
            'of the tenant and accept the requested permissions.')
    }
    Write-Note "Signed in as $($context.Account), tenant $($context.TenantId)"
    $context
}

# --- Microsoft Graph -----------------------------------------------------------------------------------

function Invoke-Graph {
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST', 'PATCH', 'DELETE')][string]$Method,
        [Parameter(Mandatory)][string]$Path,
        [hashtable]$Query,
        $Body
    )
    $uri = if ($Path -like 'https://*') { $Path } else { $script:GraphBase + '/' + $Path }
    if ($Query) {
        $pairs = foreach ($key in $Query.Keys) { $key + '=' + [uri]::EscapeDataString([string]$Query[$key]) }
        $uri = $uri + '?' + ($pairs -join '&')
    }
    $request = @{ Method = $Method; Uri = $uri; OutputType = 'PSObject' }
    if ($PSBoundParameters.ContainsKey('Body')) {
        $request.Body = ConvertTo-Json -InputObject $Body -Depth 20 -Compress
        $request.ContentType = 'application/json'
    }
    try {
        Invoke-MgGraphRequest @request
    } catch {
        $detail = [string]$_.ErrorDetails.Message
        if ($detail.Length -gt 400) { $detail = $detail.Substring(0, 400) + '...' }
        $hint = ''
        if ("$($_.Exception.Message) $detail" -match 'Authorization_RequestDenied|Insufficient privileges') {
            $hint = ' Sign in with the Global Administrator account of the tenant.'
        }
        $where = ($uri -split '\?')[0]
        throw "Graph $Method $where failed: $($_.Exception.Message) $detail$hint"
    }
}

# Every item of a Graph collection, following @odata.nextLink. Callers wrap the call in @(...).
function Get-GraphAll {
    param([Parameter(Mandatory)][string]$Path, [hashtable]$Query)
    $page = Invoke-Graph -Method GET -Path $Path -Query $Query
    while ($null -ne $page) {
        foreach ($item in @($page.value)) { if ($null -ne $item) { $item } }
        $next = $page.'@odata.nextLink'
        if (-not $next) { break }
        $page = Invoke-Graph -Method GET -Path $next
    }
}

# Entra ID replicates new objects with a delay: a service principal or grant right after its app was
# created can fail for a few seconds. Variables used inside RetryBlock must not be named like the locals here.
function Invoke-WithRetry {
    param([Parameter(Mandatory)][scriptblock]$RetryBlock, [string]$What = 'request', [int]$Attempts = 8,
        [int]$DelaySeconds = 5)
    for ($retryAttempt = 1; ; $retryAttempt++) {
        try {
            return & $RetryBlock
        } catch {
            if ($retryAttempt -ge $Attempts) { throw }
            $first = ([string]$_.Exception.Message -split "`n")[0]
            Write-Note "($What failed, attempt $retryAttempt of $Attempts; retrying in $DelaySeconds s: $first)"
            Start-Sleep -Seconds $DelaySeconds
        }
    }
}

function Get-AppsByName([string]$Name) {
    Get-GraphAll -Path 'applications' -Query @{
        '$filter' = "displayName eq '$Name'"
        '$select' = 'id,appId,displayName,passwordCredentials'
    }
}

function Get-ServicePrincipalByAppId([string]$AppId, [string]$Select = 'id,appId,displayName') {
    @(Get-GraphAll -Path 'servicePrincipals' -Query @{ '$filter' = "appId eq '$AppId'"; '$select' = $Select }) |
        Select-Object -First 1
}

# --- files ---------------------------------------------------------------------------------------------

function Resolve-EnvPath([string]$EnvFile) {
    # Relative to the PowerShell location (not .NET's working directory, which can differ).
    if ($EnvFile) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($EnvFile) }
    $script:DefaultEnvFile
}

function New-OutDir {
    if (-not (Test-Path -LiteralPath $script:OutDir)) {
        New-Item -ItemType Directory -Path $script:OutDir | Out-Null
        if (-not $IsWindows) { & chmod 700 $script:OutDir }
    }
}

function Save-Json($Object, [string]$Path) {
    New-OutDir
    ConvertTo-Json -InputObject $Object -Depth 10 | Set-Content -LiteralPath $Path -Encoding utf8
}

function Read-Json([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $null }
    Get-Content -Raw -LiteralPath $Path | ConvertFrom-Json
}

# Reads KEY=VALUE lines exactly like ewsgraph.testing.live._read_env_file.
function Read-EnvFile([string]$Path) {
    $values = [ordered]@{}
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $values }
    foreach ($raw in [System.IO.File]::ReadAllLines($Path)) {
        $line = $raw.Trim()
        if (-not $line -or $line.StartsWith('#') -or -not $line.Contains('=')) { continue }
        $at = $line.IndexOf('=')
        $values[$line.Substring(0, $at).Trim()] = $line.Substring($at + 1).Trim().Trim('"').Trim("'")
    }
    $values
}

# Writes the file with mode 600 from the start (owner only), replacing the old one in one move.
function Write-EnvFile([string]$Path, [string[]]$Lines) {
    $temporary = "$Path.tmp-$PID"
    New-Item -ItemType File -Path $temporary -Force | Out-Null
    if (-not $IsWindows) { & chmod 600 $temporary }
    [System.IO.File]::WriteAllLines($temporary, $Lines)
    Move-Item -LiteralPath $temporary -Destination $Path -Force
}

# One KEY='value' line. Single quotes keep `source .env.live` in zsh/bash literal; live.py strips them.
function Format-EnvLine([string]$Key, [string]$Value) {
    if (-not $Value) { return "$Key=" }
    if ($Value -match "['`r`n]") { throw "The value for $Key contains a quote or a line break; it cannot go into .env.live." }
    "$Key='$Value'"
}

# --- Exchange Online step (a separate pwsh process) ----------------------------------------------------

# ExchangeOnlineManagement and the Microsoft.Graph modules ship different builds of the same identity
# libraries and can fail when loaded into one session, so exchange.ps1 runs in its own pwsh process.
# Its input and result are JSON files in tools/tenant/out/ and hold no secrets.
function Invoke-ExchangeStep {
    param([Parameter(Mandatory)][ValidateSet('Setup', 'Teardown')][string]$Step, [Parameter(Mandatory)][hashtable]$Data)
    $name = $Step.ToLowerInvariant()
    $inputFile = Join-Path $script:OutDir "exchange-$name-input.json"
    $resultFile = Join-Path $script:OutDir "exchange-$name-result.json"
    Save-Json $Data $inputFile
    if (Test-Path -LiteralPath $resultFile) { Remove-Item -LiteralPath $resultFile }
    $pwsh = [Environment]::ProcessPath
    & $pwsh -NoProfile -NoLogo -File (Join-Path $PSScriptRoot 'exchange.ps1') -Action $Step -InputFile $inputFile -ResultFile $resultFile
    $code = $LASTEXITCODE
    $result = Read-Json $resultFile
    if (-not $result) { throw "The Exchange Online step ($Step) ended with exit code $code and wrote no result." }
    $result
}
