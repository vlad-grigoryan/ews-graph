#Requires -Version 7.2
<#
.SYNOPSIS
Exchange Online part of setup.ps1 and teardown.ps1. Do not run it by hand: they start it in a separate
pwsh process (see Invoke-ExchangeStep in common.ps1) with a JSON input file, and read its JSON result.

.DESCRIPTION
Setup:
  1. Checks the test mailboxes exist; with createSharedMailboxes, creates missing optional ones
     (second mailbox, out-of-scope mailbox) as shared mailboxes (no licence needed).
  2. EWS for the exchangelib comparison (unless configureEws is false): EwsEnabled=True for the
     organization and the in-scope mailboxes, and the main app's client id in the organization's EWS
     allow list (parameter EWSAllowedAppIDs of Set-OrganizationConfig, PLAN.md "Тестовый тенант").
  3. Scoped mode (an out-of-scope mailbox is set): RBAC for Applications. The main app gets the roles
     "Application Mail.ReadWrite", "... Mail.Send", "... Calendars.ReadWrite", "... MailboxSettings.ReadWrite", "... Contacts.ReadWrite"
     limited to a management scope with the in-scope mailboxes only. Default mode: removes them.
  4. With createRooms: a room mailbox ewsgraph-room-1 and a room list ewsgraph-rooms with it, for
     account.protocol.get_roomlists() / get_rooms() (no licence needed).
  5. With createDistributionLists: distribution lists ewsgraph-dl-nested (the mailbox) and ewsgraph-dl
     (the mailbox, the room and ewsgraph-dl-nested), for account.protocol.expand_dl() / resolve_names().
Teardown: removes the role assignments, the scope, the apps' Exchange service principals, the apps'
client ids from the EWS allow list, and the shared mailboxes, room, room list and distribution lists
setup.ps1 created.
The input holds no secrets; nothing here reads or prints one.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateSet('Setup', 'Teardown')][string]$Action,
    [Parameter(Mandatory)][string]$InputFile,
    [Parameter(Mandatory)][string]$ResultFile
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'common.ps1')

$in = Read-Json $InputFile
if (-not $in) { throw "No input file: $InputFile" }

$result = [ordered]@{
    action = $Action
    ok = $false
    mailboxes = [System.Collections.Generic.List[object]]::new()   # { address, primarySmtp, type, status }
    createdMailboxes = [System.Collections.Generic.List[string]]::new()
    removedMailboxes = [System.Collections.Generic.List[string]]::new()
    createdRooms = [System.Collections.Generic.List[string]]::new()   # room mailboxes and room lists setup.ps1 created
    removedRooms = [System.Collections.Generic.List[string]]::new()
    createdDistributionLists = [System.Collections.Generic.List[string]]::new()
    removedDistributionLists = [System.Collections.Generic.List[string]]::new()
    ews = 'skipped'            # configured | skipped | failed
    ewsAllowList = 'skipped'   # added | present | unsupported | removed | absent | failed | skipped
    ewsParameters = ''         # the Ews* parameters Set-OrganizationConfig has, when the allow list is unsupported
    rbac = 'none'              # configured | removed | none | failed
    rbacChecks = [System.Collections.Generic.List[object]]::new()   # Test-ServicePrincipalAuthorization rows
    warnings = [System.Collections.Generic.List[string]]::new()
    errors = [System.Collections.Generic.List[string]]::new()
}

function Add-Warning([string]$Text) { Write-Warn $Text; $result.warnings.Add($Text) }
function Add-Error([string]$Text) { Write-Host "ERROR: $Text" -ForegroundColor Red; $result.errors.Add($Text) }
function Get-OrNull([scriptblock]$OrNullBlock) { try { & $OrNullBlock } catch { $null } }
function Get-Values($Value) { @($Value | Where-Object { $_ }) }   # JSON arrays without $null entries

# A new tenant is "dehydrated": some cmdlets then ask for Enable-OrganizationCustomization first.
# It is a one-time, one-way switch; run it only when Exchange asks for it, then repeat the call once.
$script:CustomizationTried = $false
function Invoke-Exo([scriptblock]$ExoBlock) {
    try {
        & $ExoBlock
    } catch {
        if ($script:CustomizationTried -or "$($_.Exception.Message)" -notmatch 'Enable-OrganizationCustomization') { throw }
        $script:CustomizationTried = $true
        Write-Step 'Exchange Online asks for Enable-OrganizationCustomization (one time, for new tenants); running it'
        Enable-OrganizationCustomization
        & $ExoBlock
    }
}

function Connect-Exo {
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    $connect = @{ ShowBanner = $false }
    if ($in.useDeviceCode) { $connect.Device = $true } elseif ($in.adminUpn) { $connect.UserPrincipalName = $in.adminUpn }
    Write-Step 'Signing in to Exchange Online: a second browser sign-in; use the same administrator account'
    Connect-ExchangeOnline @connect
}

# --- mailboxes -----------------------------------------------------------------------------------------

function Resolve-TestMailbox([string]$Address, [switch]$Create) {
    $mailbox = Get-OrNull { Get-EXOMailbox -Identity $Address -ErrorAction Stop }
    $status = 'found'
    if (-not $mailbox -and $Create) {
        $alias = ($Address -split '@')[0]
        Write-Step "Creating the shared mailbox $Address (no licence needed)"
        Invoke-Exo { New-Mailbox -Shared -Name $alias -Alias $alias -DisplayName "ewsgraph test $alias" -PrimarySmtpAddress $Address | Out-Null }
        $result.createdMailboxes.Add($Address)
        $status = 'created'
        for ($wait = 0; $wait -lt 6 -and -not $mailbox; $wait++) {   # a new mailbox shows up with a delay
            Start-Sleep -Seconds 10
            $mailbox = Get-OrNull { Get-EXOMailbox -Identity $Address -ErrorAction Stop }
        }
    }
    if (-not $mailbox -and $status -eq 'created') {
        Add-Warning "The new shared mailbox $Address is not visible yet; Graph may need a few minutes for it."
        $entry = [ordered]@{ address = $Address; primarySmtp = $Address; type = 'SharedMailbox'; status = 'created' }
    } elseif (-not $mailbox) {
        $entry = [ordered]@{ address = $Address; primarySmtp = $Address; type = ''; status = 'missing' }
    } else {
        $entry = [ordered]@{
            address = $Address; primarySmtp = [string]$mailbox.PrimarySmtpAddress
            type = [string]$mailbox.RecipientTypeDetails; status = $status
        }
        Write-Note "Mailbox $Address`: $($entry.type), $status"
        if ($entry.primarySmtp -and $entry.primarySmtp -ne $Address) {
            Add-Warning "$Address is an alias; its primary address is $($entry.primarySmtp). Prefer the primary address."
        }
    }
    $result.mailboxes.Add($entry)
    [pscustomobject]$entry
}

# --- rooms (account.protocol.get_roomlists() / get_rooms(): Graph /places) -----------------------------

$script:RoomAlias = 'ewsgraph-room-1'
$script:RoomListAlias = 'ewsgraph-rooms'

function Set-TestRooms([string]$Domain) {
    $roomAddress = "$($script:RoomAlias)@$Domain"
    $listAddress = "$($script:RoomListAlias)@$Domain"
    $room = Get-OrNull { Get-EXOMailbox -Identity $roomAddress -ErrorAction Stop }
    if (-not $room) {
        Write-Step "Creating the room mailbox $roomAddress (no licence needed)"
        Invoke-Exo { New-Mailbox -Room -Name $script:RoomAlias -Alias $script:RoomAlias -DisplayName 'ewsgraph test room 1' -PrimarySmtpAddress $roomAddress | Out-Null }
        $result.createdRooms.Add($roomAddress)
    } else {
        Write-Note "Room mailbox $roomAddress`: found"
    }
    $list = Get-OrNull { Get-DistributionGroup -Identity $listAddress -ErrorAction Stop }
    if (-not $list) {
        Write-Step "Creating the room list $listAddress with $roomAddress in it"
        for ($attempt = 1; $attempt -le 6; $attempt++) {   # a new room mailbox shows up with a delay
            try {
                Invoke-Exo { New-DistributionGroup -RoomList -Name $script:RoomListAlias -Alias $script:RoomListAlias -DisplayName 'ewsgraph test rooms' -PrimarySmtpAddress $listAddress -Members $roomAddress | Out-Null }
                break
            } catch {
                if ($attempt -eq 6) { throw }
                Start-Sleep -Seconds 10
            }
        }
        $result.createdRooms.Add($listAddress)
    } else {
        $members = @(Get-DistributionGroupMember -Identity $listAddress | ForEach-Object { [string]$_.PrimarySmtpAddress })
        if ($members -notcontains $roomAddress) {
            Write-Note "Adding $roomAddress to the room list $listAddress"
            Add-DistributionGroupMember -Identity $listAddress -Member $roomAddress
        } else {
            Write-Note "Room list $listAddress`: found, with $roomAddress"
        }
    }
}

# --- distribution lists (account.protocol.expand_dl(), resolve_names(): Graph /groups) ---------------------

$script:DlAlias = 'ewsgraph-dl'
$script:NestedDlAlias = 'ewsgraph-dl-nested'

function Set-TestDistributionList([string]$Alias, [string]$DisplayName, [string[]]$Members) {
    $address = "$Alias@$(($in.mailbox -split '@')[1])"
    $group = Get-OrNull { Get-DistributionGroup -Identity $address -ErrorAction Stop }
    if (-not $group) {
        Write-Step "Creating the distribution list $address with $($Members -join ', ')"
        for ($attempt = 1; $attempt -le 6; $attempt++) {   # a new member shows up with a delay
            try {
                Invoke-Exo { New-DistributionGroup -Name $Alias -Alias $Alias -DisplayName $DisplayName -PrimarySmtpAddress $address -Members $Members | Out-Null }
                break
            } catch {
                if ($attempt -eq 6) { throw }
                Start-Sleep -Seconds 10
            }
        }
        $result.createdDistributionLists.Add($address)
        return $address
    }
    $present = @(Get-DistributionGroupMember -Identity $address | ForEach-Object { [string]$_.PrimarySmtpAddress })
    foreach ($member in $Members) {
        if ($present -notcontains $member) {
            Write-Note "Adding $member to the distribution list $address"
            Add-DistributionGroupMember -Identity $address -Member $member
        }
    }
    Write-Note "Distribution list $address`: found"
    return $address
}

function Set-TestDistributionLists([string]$Mailbox) {
    $domain = ($Mailbox -split '@')[1]
    $members = @($Mailbox)
    $room = "$($script:RoomAlias)@$domain"
    if (Get-OrNull { Get-EXOMailbox -Identity $room -ErrorAction Stop }) { $members += $room }
    $nested = Set-TestDistributionList -Alias $script:NestedDlAlias -DisplayName 'ewsgraph test list nested' -Members @($Mailbox)
    Set-TestDistributionList -Alias $script:DlAlias -DisplayName 'ewsgraph test list' -Members (@($members) + @($nested)) | Out-Null
}

function Remove-TestDistributionLists([string[]]$Addresses) {
    foreach ($address in $Addresses) {
        $group = Get-OrNull { Get-DistributionGroup -Identity $address -ErrorAction Stop }
        if (-not $group) { Write-Note "$address is already gone"; continue }
        if ([string]$group.RecipientTypeDetails -ne 'MailUniversalDistributionGroup') {
            Add-Warning "$address is a $($group.RecipientTypeDetails), not a distribution list; left in place."; continue
        }
        Write-Step "Removing the distribution list $address (created by setup.ps1)"
        Remove-DistributionGroup -Identity $address -Confirm:$false
        $result.removedDistributionLists.Add($address)
    }
}

function Remove-TestRooms([string[]]$Addresses) {
    foreach ($address in $Addresses) {
        $list = Get-OrNull { Get-DistributionGroup -Identity $address -ErrorAction Stop }
        if ($list) {
            if (-not $list.RecipientTypeDetails -or [string]$list.RecipientTypeDetails -ne 'RoomList') {
                Add-Warning "$address is a $($list.RecipientTypeDetails), not a room list; left in place."; continue
            }
            Write-Step "Removing the room list $address (created by setup.ps1)"
            Remove-DistributionGroup -Identity $address -Confirm:$false
            $result.removedRooms.Add($address); continue
        }
        $mailbox = Get-OrNull { Get-EXOMailbox -Identity $address -ErrorAction Stop }
        if (-not $mailbox) { Write-Note "$address is already gone"; continue }
        if ([string]$mailbox.RecipientTypeDetails -ne 'RoomMailbox') {
            Add-Warning "$address is a $($mailbox.RecipientTypeDetails), not a room mailbox; left in place."; continue
        }
        Write-Step "Removing the room mailbox $address (created by setup.ps1)"
        Remove-Mailbox -Identity $address -Confirm:$false
        $result.removedRooms.Add($address)
    }
}

# --- EWS -----------------------------------------------------------------------------------------------

function ConvertTo-IdList($Value) {
    foreach ($item in @($Value)) {
        if ($null -eq $item) { continue }
        foreach ($part in ([string]$item -split '[,;\s]+')) { if ($part) { $part } }
    }
}

# The parameter of Set-OrganizationConfig that holds the EWS app allow list, or $null (not verified:
# PLAN.md names it EWSAllowedAppIDs; the script looks it up instead of assuming it).
function Get-AllowListParameter {
    $parameters = (Get-Command Set-OrganizationConfig).Parameters
    $name = @($parameters.Keys | Where-Object { $_ -ieq 'EWSAllowedAppIDs' }) | Select-Object -First 1
    if (-not $name) {
        $result.ewsParameters = (@($parameters.Keys | Where-Object { $_ -like 'Ews*' } | Sort-Object) -join ', ')
    }
    $name
}

function Set-AllowList([string]$Parameter, [string[]]$Ids) {
    $type = (Get-Command Set-OrganizationConfig).Parameters[$Parameter].ParameterType
    $value = if ($Ids.Count -eq 0) { $null } elseif ($type -eq [string]) { $Ids -join ',' } else { [string[]]$Ids }
    $arguments = @{ $Parameter = $value }
    Invoke-Exo { Set-OrganizationConfig @arguments }
}

function Set-EwsAccess([string]$AppId, [object[]]$Mailboxes) {
    Write-Step 'EWS for the exchangelib comparison'
    $org = Get-OrganizationConfig
    if ($org.EwsEnabled -ne $true) {
        Write-Note "Organization EwsEnabled is '$($org.EwsEnabled)'; setting it to True"
        Invoke-Exo { Set-OrganizationConfig -EwsEnabled $true }
    } else {
        Write-Note 'Organization EwsEnabled is already True'
    }
    if ($org.EwsApplicationAccessPolicy) {
        Add-Warning ("EwsApplicationAccessPolicy is '$($org.EwsApplicationAccessPolicy)': EWS clients are filtered by " +
            'user agent (EwsAllowList/EwsBlockList). exchangelib may be blocked by it.')
    }

    $parameter = Get-AllowListParameter
    if (-not $parameter) {
        $result.ewsAllowList = 'unsupported'
        Add-Warning ('Set-OrganizationConfig has no EWSAllowedAppIDs parameter, so the app could not be added to an ' +
            "EWS allow list. Its Ews* parameters are: $($result.ewsParameters). Send this line back.")
    } else {
        $current = @(ConvertTo-IdList $org.PSObject.Properties[$parameter].Value)
        if ($current -contains $AppId) {
            Write-Note "The client id is already in $parameter"
            $result.ewsAllowList = 'present'
        } else {
            Write-Note "Adding the client id to $parameter"
            Set-AllowList -Parameter $parameter -Ids (@($current) + $AppId)
            $result.ewsAllowList = 'added'
        }
    }

    foreach ($mailbox in $Mailboxes) {
        $cas = Get-CASMailbox -Identity $mailbox.primarySmtp
        if ($cas.EwsEnabled -ne $true) {
            Write-Note "Setting EwsEnabled=True on $($mailbox.primarySmtp)"
            Set-CASMailbox -Identity $mailbox.primarySmtp -EwsEnabled $true
        }
    }
    $result.ews = 'configured'
}

function Remove-AllowListEntries([string[]]$AppIds) {
    $parameter = Get-AllowListParameter
    if (-not $parameter) { $result.ewsAllowList = 'unsupported'; return }
    $org = Get-OrganizationConfig
    $current = @(ConvertTo-IdList $org.PSObject.Properties[$parameter].Value)
    $keep = @($current | Where-Object { $AppIds -notcontains $_ })
    if ($keep.Count -eq $current.Count) { $result.ewsAllowList = 'absent'; return }
    Write-Step "Removing the test apps' client ids from the EWS allow list ($parameter)"
    Set-AllowList -Parameter $parameter -Ids $keep
    $result.ewsAllowList = 'removed'
}

# --- RBAC for Applications -----------------------------------------------------------------------------

function Get-RbacAssignmentName([string]$Role) {
    'ewsgraph-test-' + (($Role -replace '^Application ', '') -replace '[^A-Za-z0-9]', '')
}

function Get-ExoServicePrincipal([string]$AppId) {
    @(Get-ServicePrincipal) | Where-Object { $_.AppId -eq $AppId } | Select-Object -First 1
}

function New-ExoServicePrincipal([string]$AppId, [string]$ServicePrincipalId, [string]$Name) {
    # Microsoft Learn (RBAC for Applications) shows -ObjectId; the property it fills is called ServiceId.
    $parameters = (Get-Command New-ServicePrincipal).Parameters
    $idParameter = @('ObjectId', 'ServiceId') | Where-Object { $parameters.ContainsKey($_) } | Select-Object -First 1
    if (-not $idParameter) { throw 'New-ServicePrincipal has neither -ObjectId nor -ServiceId (see docs/TENANT_SETUP.md).' }
    $arguments = @{ AppId = $AppId; DisplayName = $Name; $idParameter = $ServicePrincipalId }
    Write-Step "Registering the app in Exchange Online (New-ServicePrincipal -$idParameter)"
    Invoke-Exo { New-ServicePrincipal @arguments | Out-Null }
}

function New-RbacAssignment([string]$Name, [string]$Role, [string[]]$Identities) {
    $failures = @()
    foreach ($identity in $Identities) {
        try {
            Invoke-Exo { New-ManagementRoleAssignment -Name $Name -App $identity -Role $Role -CustomResourceScope $script:RbacScopeName | Out-Null }
            Write-Note "Assigned '$Role' (scope $script:RbacScopeName)"
            return
        } catch {
            $failures += "-App ${identity}: $($_.Exception.Message)"
        }
    }
    throw "New-ManagementRoleAssignment failed for '$Role'. $($failures -join ' | ')"
}

function Set-RbacScope([object[]]$InScope, $OutOfScope) {
    Write-Step 'RBAC for Applications: limiting the main app to the test mailboxes (out-of-scope test)'
    if (-not (Get-ExoServicePrincipal -AppId $in.mainAppId)) {
        New-ExoServicePrincipal -AppId $in.mainAppId -ServicePrincipalId $in.mainSpId -Name $in.mainName
    }
    $filter = @($InScope | ForEach-Object { "PrimarySmtpAddress -eq '$($_.primarySmtp)'" }) -join ' -or '
    $scope = Get-OrNull { Get-ManagementScope -Identity $script:RbacScopeName -ErrorAction Stop }
    if ($scope) {
        Write-Note "Updating the management scope $script:RbacScopeName"
        Invoke-Exo { Set-ManagementScope -Identity $script:RbacScopeName -RecipientRestrictionFilter $filter }
    } else {
        Write-Note "Creating the management scope $script:RbacScopeName"
        Invoke-Exo { New-ManagementScope -Name $script:RbacScopeName -RecipientRestrictionFilter $filter | Out-Null }
    }
    Write-Note "Scope filter: $filter"
    foreach ($role in $script:RbacRoles) {
        $name = Get-RbacAssignmentName $role
        if (Get-OrNull { Get-ManagementRoleAssignment -Identity $name -ErrorAction Stop }) {
            Write-Note "'$role' is already assigned ($name)"
            continue
        }
        # -App takes the service principal; which identifier it accepts is not verified, so try both.
        New-RbacAssignment -Name $name -Role $role -Identities @($in.mainSpId, $in.mainAppId)
    }
    $result.rbac = 'configured'

    Write-Step 'Test-ServicePrincipalAuthorization (what Exchange has stored; enforcement can lag 30 min to 2 h)'
    $targets = @($InScope | ForEach-Object { @{ mailbox = $_.primarySmtp; expected = $true } }) +
        @(@{ mailbox = $OutOfScope.primarySmtp; expected = $false })
    foreach ($target in $targets) {
        try {
            $rows = @(Test-ServicePrincipalAuthorization -Identity $in.mainAppId -Resource $target.mailbox -ErrorAction Stop)
            foreach ($row in $rows) {
                $inScopeText = [string]$row.InScope
                $result.rbacChecks.Add([ordered]@{ mailbox = $target.mailbox; role = [string]$row.RoleName; inScope = $inScopeText })
                Write-Note ("{0}: {1} InScope={2} (expected {3})" -f $target.mailbox, $row.RoleName, $inScopeText, $target.expected)
            }
        } catch {
            Add-Warning "Test-ServicePrincipalAuthorization for $($target.mailbox) failed: $($_.Exception.Message)"
        }
    }
}

function Remove-Rbac([string[]]$AppIds) {
    $removed = $false
    foreach ($role in $script:RbacRoles) {
        $name = Get-RbacAssignmentName $role
        if (Get-OrNull { Get-ManagementRoleAssignment -Identity $name -ErrorAction Stop }) {
            Write-Note "Removing the role assignment $name"
            Remove-ManagementRoleAssignment -Identity $name -Confirm:$false
            $removed = $true
        }
    }
    if (Get-OrNull { Get-ManagementScope -Identity $script:RbacScopeName -ErrorAction Stop }) {
        Write-Note "Removing the management scope $script:RbacScopeName"
        Remove-ManagementScope -Identity $script:RbacScopeName -Confirm:$false
        $removed = $true
    }
    foreach ($appId in $AppIds) {
        $principal = Get-ExoServicePrincipal -AppId $appId
        if ($principal) {
            Write-Note "Removing the Exchange service principal of $appId"
            $identity = if ($principal.Identity) { [string]$principal.Identity } else { $appId }
            Remove-ServicePrincipal -Identity $identity -Confirm:$false
            $removed = $true
        }
    }
    if ($removed) { $result.rbac = 'removed' }
}

# --- actions -------------------------------------------------------------------------------------------

function Invoke-Setup {
    Write-Step 'Checking the test mailboxes'
    $main = Resolve-TestMailbox -Address $in.mailbox
    if ($main.status -eq 'missing') {
        Add-Error ("The mailbox $($in.mailbox) was not found. Check in the Microsoft 365 admin center that this " +
            'user has a licence with Exchange Online (a new mailbox can take up to an hour), then run setup.ps1 again.')
        return
    }
    $inScope = @($main)
    if ($in.mailbox2) {
        $second = Resolve-TestMailbox -Address $in.mailbox2 -Create:([bool]$in.createSharedMailboxes)
        if ($second.status -eq 'missing') {
            Add-Warning "The second mailbox $($in.mailbox2) was not found (add -CreateSharedMailboxes to create it); it is left out."
        } else {
            $inScope += $second
        }
    }
    $outside = $null
    if ($in.scoped) {
        $outside = Resolve-TestMailbox -Address $in.outOfScopeMailbox -Create:([bool]$in.createSharedMailboxes)
    }

    if ($in.createRooms) {
        try { Set-TestRooms -Domain (($in.mailbox -split '@')[1]) }
        catch { Add-Error "Creating the test room or room list failed: $($_.Exception.Message)" }
    }

    if ($in.createDistributionLists) {
        try { Set-TestDistributionLists -Mailbox $in.mailbox }
        catch { Add-Error "Creating the test distribution lists failed: $($_.Exception.Message)" }
    }

    if ($in.configureEws) {
        try { Set-EwsAccess -AppId $in.mainAppId -Mailboxes $inScope }
        catch { $result.ews = 'failed'; Add-Error "EWS settings failed: $($_.Exception.Message)" }
    }

    if ($in.scoped) {
        if ($outside.status -eq 'missing') {
            $result.rbac = 'failed'
            Add-Error ("The out-of-scope mailbox $($in.outOfScopeMailbox) was not found. Add -CreateSharedMailboxes " +
                'to create it as a shared mailbox, or give an existing one.')
        } else {
            try { Set-RbacScope -InScope $inScope -OutOfScope $outside }
            catch { $result.rbac = 'failed'; Add-Error "RBAC for Applications failed: $($_.Exception.Message)" }
        }
    } else {
        try { Remove-Rbac -AppIds @($in.mainAppId) }
        catch { Add-Warning "Could not remove an earlier RBAC scope: $($_.Exception.Message)" }
    }
}

function Invoke-Teardown {
    $appIds = @(Get-Values $in.appIds)
    try { Remove-Rbac -AppIds $appIds } catch { Add-Error "RBAC cleanup failed: $($_.Exception.Message)" }
    if ($appIds.Count) {
        try { Remove-AllowListEntries -AppIds $appIds } catch { $result.ewsAllowList = 'failed'; Add-Error "EWS allow list cleanup failed: $($_.Exception.Message)" }
    }
    $lists = @(Get-Values $in.removeDistributionLists)
    if ($lists.Count) {   # the outer list first: it holds the nested one
        $outer = @($lists | Where-Object { $_ -like "$($script:DlAlias)@*" })
        try { Remove-TestDistributionLists -Addresses (@($outer) + @($lists | Where-Object { $outer -notcontains $_ })) }
        catch { Add-Error "Removing the test distribution lists failed: $($_.Exception.Message)" }
    }
    $rooms = @(Get-Values $in.removeRooms)
    if ($rooms.Count) {   # the room list first: it holds the room
        $lists = @($rooms | Where-Object { $_ -like "$($script:RoomListAlias)@*" })
        try { Remove-TestRooms -Addresses (@($lists) + @($rooms | Where-Object { $lists -notcontains $_ })) }
        catch { Add-Error "Removing the test rooms failed: $($_.Exception.Message)" }
    }
    foreach ($address in @(Get-Values $in.removeMailboxes)) {
        $mailbox = Get-OrNull { Get-EXOMailbox -Identity $address -ErrorAction Stop }
        if (-not $mailbox) { Write-Note "Mailbox $address is already gone"; continue }
        if ([string]$mailbox.RecipientTypeDetails -ne 'SharedMailbox') {
            Add-Warning "$address is a $($mailbox.RecipientTypeDetails), not a shared mailbox; left in place."
            continue
        }
        try {
            Write-Step "Removing the shared mailbox $address (created by setup.ps1)"
            Remove-Mailbox -Identity $address -Confirm:$false
            $result.removedMailboxes.Add($address)
        } catch {
            Add-Error "Removing $address failed: $($_.Exception.Message)"
        }
    }
}

$exitCode = 1
try {
    Connect-Exo
    if ($Action -eq 'Setup') { Invoke-Setup } else { Invoke-Teardown }
    $result.ok = ($result.errors.Count -eq 0)
    if ($result.ok) { $exitCode = 0 }
} catch {
    Add-Error "$($_.Exception.Message)"
} finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { $null = $_ }
    Save-Json $result $ResultFile
}
exit $exitCode
