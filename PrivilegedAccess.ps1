function getRjRbMemberValue($InputObject, [string]$Name) {
    # Value of a key or property, $null when it is missing: Graph answers are hashtables or PSCustomObjects, and the
    # module's StrictMode throws on a missing one
    if ($null -eq $InputObject) { return $null }
    if ($InputObject -is [System.Collections.IDictionary]) {
        if ($InputObject.Contains($Name)) { return $InputObject[$Name] }
        return $null
    }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($property) { return $property.Value }
    return $null
}

function newRjRbPrivilegedLookupError([string]$What, $ErrorRecord, [string]$Permission) {
    # Exception for a lookup the admin or operator check could not complete; it keeps the original exception inside
    $text = "$What. $(Get-RjRbGraphError $ErrorRecord)"
    if ($Permission) { $text = "$text The managed identity needs the Graph permission $Permission." }
    $innerException = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $null }
    return [System.InvalidOperationException]::new($text, $innerException)
}

function testRjRbLicenseError($ErrorRecord) {
    # True when Graph refused a PIM request because the tenant has no Entra ID P2 license; without it no eligible
    # assignment can exist
    $graphError = Get-RjRbGraphError $ErrorRecord
    return ("$($graphError.Code) $($graphError.Message) $($graphError.Text)" -match 'AadPremiumLicenseRequired|licen[cs]e|premium')
}

function getRjRbRoleDefinitionName([string]$RoleDefinitionId, [hashtable]$Cache) {
    # Display name of an Entra ID role definition, or its ID when the name cannot be read
    if (-not $Cache.ContainsKey($RoleDefinitionId)) {
        try {
            $definition = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleDefinitions/$($RoleDefinitionId)?`$select=displayName" -Method GET -ErrorAction Stop
            $name = [string](getRjRbMemberValue $definition 'displayName')
            $Cache[$RoleDefinitionId] = if ($name) { $name } else { $RoleDefinitionId }
        }
        catch {
            # The name is only for the output; the role counts in any case
            Write-RjRbLog -Message "Could not read the name of role definition '$RoleDefinitionId': $(Get-RjRbGraphError $_)" -Verbose
            $Cache[$RoleDefinitionId] = $RoleDefinitionId
        }
    }
    return $Cache[$RoleDefinitionId]
}

function Get-RjRbPrivilegedAccountReason {
    <#
        .SYNOPSIS
        Lists why a user counts as an admin account: Entra ID roles and role-assignable groups.

        .DESCRIPTION
        Runbooks that act on a user's sign-in (Temporary Access Pass, MFA methods, mailbox
        access and similar) use their managed identity's application permissions, which apply
        to every user. Entra ID itself only lets a delegated admin change these settings on
        accounts with fewer privileges. This function gives runbooks the same distinction.

        A user counts as an admin account when any of the following applies:
        an Entra ID role assigned to the user, active (also activated through PIM) or eligible
        through PIM, in any scope; membership in a role-assignable group, also through nested
        groups; ownership of a role-assignable group (an owner can add themselves); an eligible
        membership or ownership of a role-assignable group through PIM for Groups.
        Every role-assignable group counts, also one without an assigned role, because only a
        Privileged Role Administrator or Global Administrator can change its members. Such a
        group can therefore also protect VIP accounts that hold no admin role.

        The function returns one text per reason, for example
        "Entra ID role Global Administrator (active)" or
        "member of the role-assignable group 'Tier 0 Admins'". No output means no reason
        applies.

        Every lookup must succeed: when one fails, the function throws with the Graph error and
        the permission the managed identity needs, so an admin account is never treated as a
        regular user. Only a Graph refusal for a missing Entra ID P2 license is accepted for the
        PIM lookups, because without P2 no eligible assignment can exist.

        The owners of the role-assignable groups are read with Invoke-RjRbGraphBatch, which
        retries throttled (429) and temporarily unavailable (503, 504) requests. PIM for Groups
        is read for the user, which Graph allows only with an application permission: with a
        delegated sign-in it refuses this lookup for other users, so the check stops there.

        Requires an active Microsoft.Graph session (Connect-MgGraph) with the application
        permissions User.Read.All, RoleManagement.Read.Directory, GroupMember.Read.All and
        PrivilegedEligibilitySchedule.Read.AzureADGroup; declare the
        Microsoft.Graph.Authentication module in the consuming runbook via #Requires.

        .PARAMETER UserId
        Object ID or user principal name of the user to check.

        .OUTPUTS
        System.String. One text per reason; nothing when the user is no admin account. Wrap
        the call in @() to count the reasons.

        .EXAMPLE
        $reasons = @(Get-RjRbPrivilegedAccountReason -UserId $targetUser.id)
        if ($reasons.Count -gt 0) {
            Write-Output "'$UserName' counts as an admin account:"
            $reasons | ForEach-Object { Write-Output "- $_" }
            throw "'$UserName' counts as an admin account."
        }
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserId
    )

    $userLabel = $UserId.Trim()
    $parsedUserId = [guid]::Empty
    if ([guid]::TryParse($userLabel, [ref]$parsedUserId)) {
        $objectId = $parsedUserId.ToString()
    }
    else {
        try {
            $user = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($userLabel))?`$select=id" -Method GET -ErrorAction Stop
        }
        catch {
            throw (newRjRbPrivilegedLookupError "Failed to read the user '$userLabel'" $_ 'User.Read.All')
        }
        $objectId = [string](getRjRbMemberValue $user 'id')
    }

    $reasons = [System.Collections.Generic.List[string]]::new()
    $roleNameCache = @{}

    # Active role assignments, including roles activated through PIM. The pager's own error record is dropped
    # (2>$null): the exception thrown here names the lookup and the permission instead.
    try {
        $activeAssignments = @(Get-RjRbGraphPagedResult -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleAssignments?`$filter=principalId eq '$objectId'&`$select=roleDefinitionId" 2>$null)
    }
    catch {
        throw (newRjRbPrivilegedLookupError "Failed to read the Entra ID role assignments of '$userLabel'" $_ 'RoleManagement.Read.Directory')
    }
    $activeRoleIds = @($activeAssignments | ForEach-Object { getRjRbMemberValue $_ 'roleDefinitionId' } | Where-Object { $_ } | Sort-Object -Unique)
    foreach ($roleDefinitionId in $activeRoleIds) {
        $reasons.Add("Entra ID role $(getRjRbRoleDefinitionName $roleDefinitionId $roleNameCache) (active)")
    }

    # Eligible role assignments (PIM)
    $eligibleAssignments = @()
    try {
        $eligibleAssignments = @(Get-RjRbGraphPagedResult -Uri "https://graph.microsoft.com/v1.0/roleManagement/directory/roleEligibilityScheduleInstances?`$filter=principalId eq '$objectId'&`$select=roleDefinitionId" 2>$null)
    }
    catch {
        if (-not (testRjRbLicenseError $_)) {
            throw (newRjRbPrivilegedLookupError "Failed to read the eligible Entra ID role assignments of '$userLabel'" $_ 'RoleManagement.Read.Directory')
        }
        Write-RjRbLog -Message "Eligible role assignments are not available in this tenant (no Entra ID P2): $(Get-RjRbGraphError $_)" -Verbose
    }
    $eligibleRoleIds = @($eligibleAssignments | ForEach-Object { getRjRbMemberValue $_ 'roleDefinitionId' } | Where-Object { $_ -and $_ -notin $activeRoleIds } | Sort-Object -Unique)
    foreach ($roleDefinitionId in $eligibleRoleIds) {
        $reasons.Add("Entra ID role $(getRjRbRoleDefinitionName $roleDefinitionId $roleNameCache) (eligible)")
    }

    # Role-assignable groups: only a Privileged Role Administrator or Global Administrator can change their members, so
    # membership or ownership counts whether or not a role is assigned to the group
    try {
        $roleAssignableGroups = @(Get-RjRbGraphPagedResult -Uri "https://graph.microsoft.com/v1.0/groups?`$filter=isAssignableToRole eq true&`$select=id,displayName&`$top=999" 2>$null)
    }
    catch {
        throw (newRjRbPrivilegedLookupError "Failed to list the role-assignable groups" $_ 'GroupMember.Read.All')
    }
    $groupIds = [System.Collections.Generic.List[string]]::new()
    $groupNames = @{}
    foreach ($group in $roleAssignableGroups) {
        $groupId = [string](getRjRbMemberValue $group 'id')
        if (-not $groupId -or $groupNames.ContainsKey($groupId)) { continue }
        $groupIds.Add($groupId)
        $groupNames[$groupId] = [string](getRjRbMemberValue $group 'displayName')
    }

    if ($groupIds.Count -gt 0) {
        # Membership, also through nested groups; checkMemberGroups takes at most 20 group IDs per call
        for ($offset = 0; $offset -lt $groupIds.Count; $offset += 20) {
            $groupIdChunk = @($groupIds.GetRange($offset, [Math]::Min(20, $groupIds.Count - $offset)))
            try {
                $memberCheck = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/users/$objectId/checkMemberGroups" -Method POST -Body (@{ groupIds = $groupIdChunk } | ConvertTo-Json -Depth 3) -ContentType 'application/json' -ErrorAction Stop
            }
            catch {
                throw (newRjRbPrivilegedLookupError "Failed to check the membership of '$userLabel' in role-assignable groups" $_ 'GroupMember.Read.All and User.Read.All')
            }
            foreach ($memberGroupId in @(getRjRbMemberValue $memberCheck 'value')) {
                if ($memberGroupId -and $groupNames.ContainsKey([string]$memberGroupId)) {
                    $reasons.Add("member of the role-assignable group '$($groupNames[[string]$memberGroupId])'")
                }
            }
        }

        # Owners of every role-assignable group in one batch run: an owner can add themselves as a member. A lookup the
        # batch could not answer after its retries stops the check.
        $ownerRequests = [System.Collections.Generic.List[object]]::new()
        for ($index = 0; $index -lt $groupIds.Count; $index++) {
            $ownerRequests.Add(@{ id = "owners-$($index + 1)"; method = 'GET'; url = "/groups/$($groupIds[$index])/owners?`$select=id" })
        }
        try {
            $ownerResponses = @(Invoke-RjRbGraphBatch -Requests $ownerRequests.ToArray() -ProgressLabel 'role-assignable group owners')
        }
        catch {
            throw (newRjRbPrivilegedLookupError "Failed to read the owners of the role-assignable groups" $_ 'GroupMember.Read.All')
        }
        $ownedGroups = @{}
        $answeredGroups = @{}
        $failedGroups = [System.Collections.Generic.List[string]]::new()
        foreach ($response in $ownerResponses) {
            if ([string](getRjRbMemberValue $response 'id') -notmatch '^owners-(\d+)$') { continue }
            $requestNumber = [int]$Matches[1]
            if ($requestNumber -lt 1 -or $requestNumber -gt $groupIds.Count) { continue }
            $groupId = $groupIds[$requestNumber - 1]
            $answeredGroups[$groupId] = $true
            $status = [int](getRjRbMemberValue $response 'status')
            $body = getRjRbMemberValue $response 'body'
            if ($status -ne 200) {
                $errorCode = [string](getRjRbMemberValue (getRjRbMemberValue $body 'error') 'code')
                $failedGroups.Add("'$($groupNames[$groupId])' (status $status$(if ($errorCode) { " $errorCode" }))")
                continue
            }
            $owners = [System.Collections.Generic.List[object]]::new()
            foreach ($owner in @(getRjRbMemberValue $body 'value')) {
                if ($null -ne $owner) { $owners.Add($owner) }
            }
            $nextLink = [string](getRjRbMemberValue $body '@odata.nextLink')
            if ($nextLink) {
                try {
                    foreach ($owner in @(Get-RjRbGraphPagedResult -Uri $nextLink 2>$null)) { $owners.Add($owner) }
                }
                catch {
                    $failedGroups.Add("'$($groupNames[$groupId])' ($(Get-RjRbGraphError $_))")
                    continue
                }
            }
            if (@($owners | Where-Object { [string](getRjRbMemberValue $_ 'id') -eq $objectId }).Count -gt 0) {
                $ownedGroups[$groupId] = $true
            }
        }
        foreach ($groupId in $groupIds) {
            if (-not $answeredGroups.ContainsKey($groupId)) { $failedGroups.Add("'$($groupNames[$groupId])' (no answer)") }
        }
        if ($failedGroups.Count -gt 0) {
            throw [System.InvalidOperationException]::new("Failed to read the owners of the role-assignable group(s) $($failedGroups -join ', '). The managed identity needs the Graph permission GroupMember.Read.All.")
        }
        foreach ($groupId in $groupIds) {
            if ($ownedGroups.ContainsKey($groupId)) { $reasons.Add("owner of the role-assignable group '$($groupNames[$groupId])'") }
        }

        # Eligible membership or ownership through PIM for Groups, read for this user (filter principalId): an eligible
        # member or owner can activate the access. Without the permission Graph refuses this query (403), while it
        # answered the query per group (filter groupId) with an empty list for a managed identity without the
        # permission. With a delegated sign-in Graph refuses the filter by principalId for other users, also for a
        # Global Administrator.
        $groupEligibilities = @()
        try {
            $groupEligibilities = @(Get-RjRbGraphPagedResult -Uri "https://graph.microsoft.com/v1.0/identityGovernance/privilegedAccess/group/eligibilityScheduleInstances?`$filter=principalId eq '$objectId'&`$select=groupId,accessId" 2>$null)
        }
        catch {
            if (-not (testRjRbLicenseError $_)) {
                throw (newRjRbPrivilegedLookupError "Failed to read the PIM for Groups eligibilities of '$userLabel'" $_ 'PrivilegedEligibilitySchedule.Read.AzureADGroup')
            }
            Write-RjRbLog -Message "PIM for Groups is not available in this tenant (no Entra ID P2): $(Get-RjRbGraphError $_)" -Verbose
        }
        $eligibleAccess = @{}
        foreach ($eligibility in $groupEligibilities) {
            $eligibleGroupId = [string](getRjRbMemberValue $eligibility 'groupId')
            $accessId = [string](getRjRbMemberValue $eligibility 'accessId')
            # Only role-assignable groups count; PIM for Groups also manages other groups
            if (-not $eligibleGroupId -or -not $accessId -or -not $groupNames.ContainsKey($eligibleGroupId)) { continue }
            if (-not $eligibleAccess.ContainsKey($eligibleGroupId)) { $eligibleAccess[$eligibleGroupId] = [System.Collections.Generic.List[string]]::new() }
            $eligibleAccess[$eligibleGroupId].Add($accessId)
        }
        foreach ($groupId in $groupIds) {
            if (-not $eligibleAccess.ContainsKey($groupId)) { continue }
            foreach ($accessId in @($eligibleAccess[$groupId] | Sort-Object -Unique)) {
                $reasons.Add("eligible $accessId of the role-assignable group '$($groupNames[$groupId])'")
            }
        }
    }

    $uniqueReasons = @($reasons | Select-Object -Unique)
    Write-RjRbLog -Message "Admin account check of '$userLabel': $(if ($uniqueReasons.Count -gt 0) { $uniqueReasons -join '; ' } else { 'no reason found' })" -Verbose
    $uniqueReasons
}

function Assert-RjRbPrivilegedOperator {
    <#
        .SYNOPSIS
        Stops a privileged runbook unless the caller is a member of the operator group.

        .DESCRIPTION
        Privileged runbooks act on admin accounts (see Get-RjRbPrivilegedAccountReason) and
        must only run for the people who may do so. Runbook Permissions in the RealmJoin
        portal only decide who sees a runbook, and in a tenant without them every runbook user
        would see a new privileged runbook. This function therefore checks the caller itself:
        it throws unless CallerName is a member of the operator group, also through nested
        groups.

        It also throws when no operator group is set, when the value is no object ID, when the
        group does not exist, when the caller is no user of the tenant and when a lookup fails,
        so a privileged runbook runs for nobody until the tenant has set up its operator group.
        The messages name the tenant setting RJPrivileged.OperatorGroupId, through which the
        runbooks receive the group.

        Requires an active Microsoft.Graph session (Connect-MgGraph) with the application
        permissions GroupMember.Read.All and User.Read.All.

        .PARAMETER OperatorGroupId
        Object ID of the group whose members may run privileged runbooks, normally from the
        tenant setting RJPrivileged.OperatorGroupId. Empty means nobody may run them.

        .PARAMETER CallerName
        User principal name of the person who started the runbook (the CallerName parameter
        the portal passes).

        .OUTPUTS
        PSCustomObject with Id and DisplayName of the operator group, when the caller is a
        member.

        .EXAMPLE
        $operatorGroup = Assert-RjRbPrivilegedOperator -OperatorGroupId $OperatorGroupId -CallerName $CallerName
        Write-Output "'$CallerName' is a member of '$($operatorGroup.DisplayName)'."
    #>
    param(
        [AllowNull()]
        [AllowEmptyString()]
        [string]$OperatorGroupId,

        [Parameter(Mandatory = $true)]
        [string]$CallerName
    )

    $settingName = 'RJPrivileged.OperatorGroupId'
    $groupValue = "$OperatorGroupId".Trim()
    $caller = $CallerName.Trim()

    if (-not $groupValue) {
        throw [System.InvalidOperationException]::new("No group is set whose members may run privileged runbooks. Set the object ID of that group in the tenant setting $settingName.")
    }
    $parsedGroupId = [guid]::Empty
    if (-not [guid]::TryParse($groupValue, [ref]$parsedGroupId)) {
        throw [System.InvalidOperationException]::new("The tenant setting $settingName must hold the object ID of a group, not '$groupValue'.")
    }

    try {
        $group = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/groups/$($parsedGroupId)?`$select=id,displayName" -Method GET -ErrorAction Stop
    }
    catch {
        if ((Get-RjRbGraphError $_).StatusCode -eq 404) {
            throw [System.InvalidOperationException]::new("The group '$groupValue' from the tenant setting $settingName does not exist.")
        }
        throw (newRjRbPrivilegedLookupError "Failed to read the group '$groupValue' from the tenant setting $settingName" $_ 'GroupMember.Read.All')
    }
    $groupId = [string](getRjRbMemberValue $group 'id')
    $groupName = [string](getRjRbMemberValue $group 'displayName')

    # checkMemberGroups includes nested groups
    try {
        $memberCheck = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($caller))/checkMemberGroups" -Method POST -Body (@{ groupIds = @($groupId) } | ConvertTo-Json -Depth 3) -ContentType 'application/json' -ErrorAction Stop
    }
    catch {
        if ((Get-RjRbGraphError $_).StatusCode -eq 404) {
            throw [System.InvalidOperationException]::new("'$caller' is not a user of this tenant, so the membership in '$groupName' cannot be checked. Only members of this group may run privileged runbooks.")
        }
        throw (newRjRbPrivilegedLookupError "Failed to check whether '$caller' is a member of '$groupName'" $_ 'GroupMember.Read.All and User.Read.All')
    }
    if (@(getRjRbMemberValue $memberCheck 'value') -notcontains $groupId) {
        throw [System.InvalidOperationException]::new("'$caller' is not a member of '$groupName', the group whose members may run privileged runbooks.")
    }

    Write-RjRbLog -Message "'$caller' is a member of the operator group '$groupName'." -Verbose
    [PSCustomObject]@{
        Id          = $groupId
        DisplayName = $groupName
    }
}
