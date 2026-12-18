<#
.SYNOPSIS
    Full lifecycle test of the Entra ID connector scripts on the test tenant: creates test accounts, groups and a team
    with the connector scripts, runs every account and permission script on them, and deletes them again with the
    connector scripts. Everything this run created is removed at the end (also after an error) and purged from the
    recycle bin. Existing accounts are never deleted: only accounts created in this run may be deleted.

      P1  Account without Exchange integration (Graph): uniquenessCheck, create (DryRun, real, again = correlate),
          manager on create, update (change, no changes, DryRun), import, disable (revoke sessions) / enable,
          groups grant/revoke, email and phone method grant/revoke, perUserMfaState grant/revoke, Temporary Access Pass,
          resources/groups + groups/subPermissions (grant/revoke), resources/teams, delete (deleteAccount true), delete again
      P2  Account with Exchange integration (New-Mailbox): create (DryRun, real; a failed first try is retried as
          HelloID does, via the givenName fallback), update mailbox + email addresses, disable/enable with hidden,
          delete with deleteAccount false and true
      P4  Account with an Exchange license (as group-based licensing): created without mailbox, create with Exchange
          integration gives a clear error, update skips Exchange; then the test assigns a free license with Exchange
          Online, waits for the mailbox (at most 30 minutes), and runs create (correlate), update, disable/enable
          and delete with Exchange integration. The license is released when the account is deleted.
      E   educationalGroups: a standard team named as a class team (<prefix>_<code>_<school year>), members and owners:
          permissions, grant (twice), import, importSubPermissions, revoke, subPermissions grant/revoke from a contract;
          resources with and without activation button (SKIP when the tenant has no educationClass template)
      P3  correlateOnly: create, disable and delete per origin (enforcement skipped, reconciliation executed)
      G   guestInvite/create (DryRun, real, again = correlate) and delete

    Status per check: PASS, FAIL, SKIP (not available in this tenant) or NOPERM (the app registration misses an API
    permission). Writes results\<timestamp>_EntraLifecycle\lifecycle.log and checks.csv.
#>
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json')
)

. (Join-Path $PSScriptRoot 'EntraTestCommon.ps1') -RunName 'EntraLifecycle' -LogName 'lifecycle.log' -AllowLifecycle

#region setup
$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$managerId = "$(@($testInput.Users)[0].Id)".Trim()
$manager = Invoke-Graph "/users/$($managerId)?`$select=id,userPrincipalName"
$domain = ($manager.userPrincipalName -split '@')[1]
$stamp = Get-Date -Format 'MMddHHmmss'
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | prefix of the test objects: hlc*$stamp | manager $($manager.userPrincipalName)" 'Cyan'
function New-TestPassword { "Hl!$([guid]::NewGuid().ToString('N').Substring(0, 12))#A9z" }
function Get-UserOrNull([string]$Id, [string]$Select = 'id,accountEnabled,employeeId,givenName,jobTitle,department,userPrincipalName') {
    try { Invoke-Graph "/users/$($Id)?`$select=$Select" } catch { if ((Get-StatusCode $_) -eq 404) { $null } else { throw } }
}
function Test-IsGroupMember([string]$GroupId, [string]$UserId) { @((Get-GraphAll "/groups/$GroupId/members?`$select=id&`$top=999") | ForEach-Object id) -contains $UserId }
# Not piped into Select-Object -First: when Select-Object stops the pipeline, Get-EXOMailbox ends with a flow control
# exception ("System error.") that stops the whole test script
function Get-Mailbox-OrNull([string]$Id) { @(Get-EXOMailbox -Filter "ExternalDirectoryObjectId -eq '$Id'" -Properties HiddenFromAddressListsEnabled, CustomAttribute10, EmailAddresses -ErrorAction SilentlyContinue)[0] }
$teamName = $null
$p1EmployeeId = "lc1$stamp"; $p2EmployeeId = "lc2$stamp"; $p3EmployeeId = "lc3$stamp"; $p4EmployeeId = "lc4$stamp"; $gEmployeeId = "lcg$stamp"
# Runs a create script again after a failure, as HelloID retries a failed create action (e.g. replication right after creating)
function Invoke-CreateWithRetry([scriptblock]$Run, [int]$Max = 3, [int]$WaitSeconds = 60) {
    $first = & $Run; $r = $first; $attempts = 1
    # A refusal (403, e.g. guest invitations disabled in the tenant) is not retried
    while (-not $r.Success -and $attempts -lt $Max -and "$($r.Audit)" -notmatch 'Forbidden|403') {
        Write-Log "      attempt $attempts failed ($(Get-FirstLine $r.Audit)), retry in $WaitSeconds s" 'DarkYellow'
        Write-Detail $r
        Start-Sleep -Seconds $WaitSeconds; $attempts++
        $r = & $Run
    }
    $r | Add-Member -NotePropertyName Attempts -NotePropertyValue $attempts -Force
    $r
}
#endregion

try {
    #region P1. Account without Exchange integration
    try {
        Write-Log '--- P1. account without Exchange integration' 'Cyan'
        $noExo = @{ exchangeOnlineIntegration = $false; setManagerOnCreate = $true; updateManagerOnUpdate = $true; revokeSignInSessionsOnDisable = $true; deleteAccount = $true }
        $p1Upn = "hlc1.$stamp@$domain"
        $p1Data = @{ accountEnabled = $true; displayName = "HelloID LC $stamp P1"; givenName = 'HelloID'; surname = "LC $stamp P1 $([char]0xE9)"; mailNickname = "hlc1.$stamp"
            userPrincipalName = $p1Upn; employeeId = $p1EmployeeId; jobTitle = 'Tester'; department = 'HelloID lifecycle'; usageLocation = 'NL'
            passwordProfile = @{ password = (New-TestPassword); forceChangePasswordNextSignIn = $true } }
        $p1Person = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $p1EmployeeId } }

        $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = @{ userPrincipalName = $p1Upn; mail = $p1Upn; mailNickname = "hlc1.$stamp" } } $p1Person
        Write-Check 'P1 uniquenessCheck: new values = unique' ($r.Success -and $r.NonUniqueFields.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $p1EmployeeId; ManagerAccount = $managerId; Data = $p1Data } -Config $noExo
        Write-Check 'P1 create DryRun: would create, writes nothing' ($r.Success -and $r.Actions -match 'CreateAccountEntra' -and $r.GraphWrites.Count -eq 0) "actions [$($r.Actions)]" $r; Write-Detail $r
        $r = Invoke-CreateWithRetry { Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p1EmployeeId; ManagerAccount = $managerId; Data = $p1Data } -Config $noExo }
        $p1Id = "$($r.AccountReference)"
        $ok = $r.Success -and $p1Id -match '^[0-9a-f-]{36}$' -and (Wait-Until { $null -ne (Get-UserOrNull $p1Id) })
        $null = Wait-Findable "/users?`$filter=userPrincipalName eq '$p1Upn'&`$select=id"
        $p1Count = @((Invoke-Graph "/users?`$filter=userPrincipalName eq '$p1Upn'&`$select=id" -Plain).value).Count
        Write-Check 'P1 create: account created (once)' ($ok -and $p1Count -eq 1) "reference [$p1Id], attempts $($r.Attempts), accounts with this UPN $p1Count, actions [$($r.Actions)]" $r; Write-Detail $r
        if (-not $ok) { throw 'P1 was not created, the rest of P1 is skipped' }
        $ok = Wait-Until { (Invoke-Graph "/users/$p1Id/manager?`$select=id").id -eq $managerId }
        Write-Check 'P1 create: manager set' $ok "manager $managerId"
        # Non-ASCII in a request body: Windows PowerShell 5.1 sends a string body as ISO-8859-1 without charset
        $u = Get-UserOrNull $p1Id 'id,surname'
        Write-Check 'P1 create: non-ASCII characters kept (e acute)' ($u.surname -ceq $p1Data.surname) "surname [$($u.surname)]"
        $found = Wait-Findable "/users?`$filter=employeeId eq '$p1EmployeeId'&`$select=id"
        $r = Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p1EmployeeId; ManagerAccount = $managerId; Data = $p1Data } -Config $noExo
        Write-Check 'P1 create again: correlates to the same account, no new account' ($r.Success -and $r.Correlated -and "$($r.AccountReference)" -eq $p1Id -and @($r.GraphWrites | Where-Object { $_ -match '^POST .*/users' }).Count -eq 0) "searchable $found, actions [$($r.Actions)]" $r; Write-Detail $r

        $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'update'; Account = $p1Id; Data = @{ userPrincipalName = $p1Upn; mailNickname = "hlc1.$stamp" } } $p1Person
        Write-Check 'P1 uniquenessCheck: own values on update = unique' ($r.Success -and $r.NonUniqueFields.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = @{ userPrincipalName = $p1Upn; mailNickname = "hlc1.$stamp" } } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = "other$stamp" } })
        Write-Check 'P1 uniquenessCheck: same values for another person = not unique' ($r.Success -and $r.NonUniqueFields -contains 'userPrincipalName') "non-unique: [$($r.NonUniqueFields -join ', ')]" $r; Write-Detail $r

        $upd = @{ jobTitle = 'Tester 2'; department = 'HelloID lifecycle 2' }
        $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p1Id; ManagerAccount = $managerId; Data = $upd; DryRun = $true } -Config $noExo
        Write-Check 'P1 update DryRun: writes nothing' ($r.Success -and $r.GraphWrites.Count -eq 0 -and $r.Actions -match 'UpdateAccountEntra') "actions [$($r.Actions)]" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p1Id; ManagerAccount = $managerId; Data = $upd } -Config $noExo
        $ok = Wait-Until { $u = Get-UserOrNull $p1Id; $u.jobTitle -eq 'Tester 2' -and $u.department -eq 'HelloID lifecycle 2' }
        Write-Check 'P1 update: jobTitle and department changed' ($r.Success -and $ok) "actions [$($r.Actions)]" $r; Write-Detail $r
        # Directly after a change Graph can still return the old values: repeat a few times until "No changes"
        for ($attempt = 1; $attempt -le 4; $attempt++) {
            $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p1Id; ManagerAccount = $managerId; Data = $upd } -Config $noExo
            if ($r.Actions -eq 'NoChanges') { break }
            Start-Sleep -Seconds 20
        }
        $changed = ($r.Info | Where-Object { $_ -like 'Entra Account property(s) required to update*' }) -join ' '
        Write-Check 'P1 update again: "No changes"' ($r.Success -and $r.Actions -eq 'NoChanges' -and $r.GraphWrites.Count -eq 0) "actions [$($r.Actions)], attempt $attempt $changed" $r; Write-Detail $r

        $inImport = Wait-Until { $script:imp = Invoke-ConnectorScript 'import.ps1'; @($script:imp.Output | Where-Object { "$($_.AccountReference)" -eq $p1Id }).Count -eq 1 } 120
        Write-Check 'P1 import.ps1: account in the import' $inImport "$(@($script:imp.Output).Count) accounts" $script:imp

        $r = Invoke-ConnectorScript 'disable.ps1' @{ Operation = 'disable'; Account = $p1Id; Data = @{ accountEnabled = $false } } -Config $noExo
        $ok = Wait-Until { -not (Get-UserOrNull $p1Id).accountEnabled }
        Write-Check 'P1 disable: disabled, sign-in sessions revoked' ($r.Success -and $ok -and $r.Actions -match 'RevokeSignInSessions') "actions [$($r.Actions)]" $r; Write-Detail $r
        # Pause between two changes of accountEnabled: a change within seconds of the previous one was seen to be lost (Entra ID)
        Start-Sleep -Seconds 60
        $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $p1Id; Data = @{ accountEnabled = $true } } -Config $noExo
        $ok = Wait-Until { (Get-UserOrNull $p1Id).accountEnabled } 180
        Write-Check 'P1 enable: enabled' ($r.Success -and $ok) "accountEnabled in Graph: $((Get-UserOrNull $p1Id).accountEnabled) | $($r.Audit)" $r; Write-Detail $r

        # Permissions on the new account
        $testGroup = @((Invoke-Graph "/groups?`$filter=displayName eq 'HelloID Entra live test'&`$select=id,displayName").value) | Select-Object -First 1
        if (-not $testGroup) { $testGroup = Invoke-Graph '/groups' 'POST' @{ displayName = 'HelloID Entra live test'; mailEnabled = $false; mailNickname = 'helloid-entra-live-test'; securityEnabled = $true } }
        $perm = @{ Id = $testGroup.id }
        $r = Invoke-ConnectorScript 'permissions\groups\grantPermission.ps1' @{ Account = $p1Id; Permission = $perm; PermissionDisplayName = $testGroup.displayName }
        $ok = Wait-Until { Test-IsGroupMember $testGroup.id $p1Id }
        Write-Check 'P1 groups grant' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        # A revoke seconds after the grant can still see the old membership (Graph replication); in practice there is time in between
        Start-Sleep -Seconds 60
        $r = Invoke-ConnectorScript 'permissions\groups\revokePermission.ps1' @{ Account = $p1Id; Permission = $perm; PermissionDisplayName = $testGroup.displayName }
        $ok = Wait-Until { -not (Test-IsGroupMember $testGroup.id $p1Id) }
        Write-Check 'P1 groups revoke' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r

        $removeTrue = @{ '$removeWhenRevokingEntitlement = $false' = '$removeWhenRevokingEntitlement = $true' }
        $mailPerson = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $p1EmployeeId; Contact = [pscustomobject]@{ Personal = [pscustomobject]@{ Email = "hlc1.$stamp@example.com"; Phone = [pscustomobject]@{ Mobile = '0611223344' } }; Business = [pscustomobject]@{ Phone = [pscustomobject]@{ Mobile = $null; Fixed = $null } } } } }
        $emailPerm = @{ Reference = '3ddfcfc8-9383-446f-83cc-3ab9be4be18f' }
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\grantPermission.ps1' @{ Account = $p1Id; Permission = $emailPerm } $mailPerson
        $ok = Wait-Until { @((Invoke-Graph "/users/$p1Id/authentication/emailMethods").value).Count -eq 1 }
        Write-Check 'P1 email method grant' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\revokePermission.ps1' @{ Account = $p1Id; Permission = $emailPerm } $mailPerson -Patch $removeTrue
        $ok = Wait-Until { @((Invoke-Graph "/users/$p1Id/authentication/emailMethods").value).Count -eq 0 }
        Write-Check 'P1 email method revoke (delete)' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $phonePerm = @{ Reference = '3179e48a-750b-4051-897c-87b9720928f7'; Type = 'mobile' }
        $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\grantPermission.ps1' @{ Account = $p1Id; Permission = $phonePerm } $mailPerson
        $ok = Wait-Until { @((Invoke-Graph "/users/$p1Id/authentication/phoneMethods").value | Where-Object { ($_.phoneNumber -replace '\s', '') -eq '+31611223344' }).Count -eq 1 }
        Write-Check 'P1 phone method grant (mobile +31611223344)' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\revokePermission.ps1' @{ Account = $p1Id; Permission = $phonePerm } $mailPerson -Patch $removeTrue
        $ok = Wait-Until { @((Invoke-Graph "/users/$p1Id/authentication/phoneMethods").value).Count -eq 0 }
        Write-Check 'P1 phone method revoke (delete)' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r

        $mfaPerm = @{ Id = 'perUserMFAStateEnabled' }
        $r = Invoke-ConnectorScript 'permissions\perUserMfaState\grantPermission.ps1' @{ Account = $p1Id; Permission = $mfaPerm }
        $ok = $r.Success -and (Wait-Until { (Invoke-Graph "https://graph.microsoft.com/beta/users/$p1Id/authentication/requirements").perUserMfaState -eq 'enabled' })
        Write-Check 'P1 perUserMfaState grant: enabled' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\perUserMfaState\revokePermission.ps1' @{ Account = $p1Id; Permission = $mfaPerm }
        $ok = $r.Success -and (Wait-Until { (Invoke-Graph "https://graph.microsoft.com/beta/users/$p1Id/authentication/requirements").perUserMfaState -eq 'disabled' })
        Write-Check 'P1 perUserMfaState revoke: disabled' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r

        $r = Invoke-ConnectorScript 'temporaryAccessPass\enable.ps1' @{ Operation = 'enable'; Account = $p1Id; Data = @{ temporaryAccessPass = $null; validUntil = $null } } -Config @{ TemporaryAccessPassLifetime = '4320' }
        $tapMethods = try { @((Invoke-Graph "/users/$p1Id/authentication/temporaryAccessPassMethods").value).Count } catch { -1 }
        # The pass itself is never logged
        Write-Check 'P1 temporaryAccessPass/enable: pass created and returned' ($r.Success -and -not [string]::IsNullOrEmpty($r.OutputData.temporaryAccessPass) -and $tapMethods -ge 1) "valid until [$($r.OutputData.validUntil)], TAP methods in Graph: $tapMethods | $(Get-FirstLine $r.Audit)" $r; Write-Detail $r

        # resources/groups + groups/subPermissions
        $resourceName = "HelloIDLC$stamp"; $groupName = "department_$resourceName"
        $resources = @(@{ ExternalId = "lc$stamp"; DisplayName = $resourceName })
        $r = Invoke-ConnectorScript 'resources\groups\resources.ps1' @{ Resources = $resources; DryRun = $true }
        Write-Check 'resources/groups DryRun: would create, writes nothing' ($r.Success -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'resources\groups\resources.ps1' @{ Resources = $resources }
        $resourceGroup = $null
        $ok = Wait-Until { $script:rg = @((Invoke-Graph "/groups?`$filter=displayName eq '$groupName'&`$select=id,displayName").value); $script:rg.Count -eq 1 } 120
        if ($ok) { $resourceGroup = $script:rg[0]; if ($resourceGroup.id -notin $script:createdGroupIds) { $script:createdGroupIds.Add($resourceGroup.id) } }
        Write-Check "resources/groups: group [$groupName] created" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        # The group list of the script does not contain the group created seconds ago yet (Graph replication)
        Start-Sleep -Seconds 60
        $r = Invoke-ConnectorScript 'resources\groups\resources.ps1' @{ Resources = $resources }
        Write-Check 'resources/groups again: correlates, no second group' ($r.Success -and @($r.GraphWrites | Where-Object { $_ -match '^POST' }).Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        if ($resourceGroup) {
            # subPermissions looks the group up by displayName without ConsistencyLevel
            $null = Wait-Findable "/groups?`$filter=displayName eq '$groupName'&`$select=id"
            $contractPerson = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $p1EmployeeId; Contracts = @([pscustomobject]@{ ExternalId = "c$stamp"; Context = [pscustomobject]@{ InConditions = $true }; Department = [pscustomobject]@{ DisplayName = $resourceName } }) } }
            $r = Invoke-ConnectorScript 'permissions\groups\subPermissions.ps1' @{ Operation = 'grant'; Account = $p1Id; Permission = @{ Id = 'department' }; CurrentPermissions = @() } $contractPerson
            $ok = Wait-Until { Test-IsGroupMember $resourceGroup.id $p1Id }
            Write-Check 'groups/subPermissions grant: member of the department group' ($r.Success -and $ok -and @($r.SubPermissions | Where-Object { $_.Reference.Id -eq $resourceGroup.id }).Count -eq 1) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
            $current = @(@{ Reference = @{ Id = $resourceGroup.id }; DisplayName = $groupName })
            $r = Invoke-ConnectorScript 'permissions\groups\subPermissions.ps1' @{ Operation = 'update'; Account = $p1Id; Permission = @{ Id = 'department' }; CurrentPermissions = $current } $contractPerson
            Write-Check 'groups/subPermissions update, same contract: no changes' ($r.Success -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
            # The group was created seconds ago: give Graph time, as with the groups revoke above
            Start-Sleep -Seconds 60
            $r = Invoke-ConnectorScript 'permissions\groups\subPermissions.ps1' @{ Operation = 'revoke'; Account = $p1Id; Permission = @{ Id = 'department' }; CurrentPermissions = $current } $contractPerson
            $ok = Wait-Until { -not (Test-IsGroupMember $resourceGroup.id $p1Id) }
            Write-Check 'groups/subPermissions revoke: member removed' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        }

        # resources/teams (owner = the manager test user)
        $teamResource = "HelloIDLCT$stamp"; $teamName = "department_$teamResource"
        $r = Invoke-ConnectorScript 'resources\teams\resources.ps1' @{ Resources = @(@{ ExternalId = "lct$stamp"; DisplayName = $teamResource }) } -Patch @{ '$ownerAccountId = "7dcbb7e7-ae5f-499e-b9d4-ad80c6eb097c"' = "`$ownerAccountId = `"$managerId`"" }
        $ok = Wait-Until { @((Invoke-Graph "/groups?`$filter=displayName eq '$teamName'&`$select=id,resourceProvisioningOptions").value | Where-Object { $_.resourceProvisioningOptions -contains 'Team' }).Count -eq 1 } 180
        Write-Check "resources/teams: team [$teamName] created" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r

        $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $p1Id; Data = @{ accountEnabled = $false } } -Config $noExo
        $ok = Wait-Until { $null -eq (Get-UserOrNull $p1Id) }
        Write-Check 'P1 delete (deleteAccount true): account deleted' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
        # Directly after the delete a replica can still return the account: repeat until the script sees it as not found
        for ($attempt = 1; $attempt -le 4; $attempt++) {
            Start-Sleep -Seconds 20
            $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $p1Id; Data = @{ accountEnabled = $false } } -Config $noExo
            if ($r.Audit -match 'could not be found') { break }
        }
        Write-Check "P1 delete again: not found = success (attempt $attempt)" ($r.Success -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
    } catch { Write-SectionError 'P1' $_ }
    #endregion

    #region P2. Account with Exchange integration
    try {
        Write-Log '--- P2. account with Exchange integration' 'Cyan'
        $exo = @{ exchangeOnlineIntegration = $true; setManagerOnCreate = $false; updateManagerOnUpdate = $false; revokeSignInSessionsOnDisable = $false; deleteAccount = $false }
        $p2Upn = "hlc2.$stamp@$domain"
        $p2Data = @{ accountEnabled = $true; displayName = "HelloID LC $stamp P2"; givenName = 'HelloID'; surname = "LC $stamp P2 $([char]0xE9)"; mailNickname = "hlc2.$stamp"
            userPrincipalName = $p2Upn; mail = $p2Upn; employeeId = $p2EmployeeId; jobTitle = 'Tester'; usageLocation = 'NL'
            passwordProfile = @{ password = (New-TestPassword); forceChangePasswordNextSignIn = $true }
            exchangeOnline = @{ EmailAddresses = @("SMTP:$p2Upn"); CustomAttribute10 = 'lifecycle'; HiddenFromAddressListsEnabled = 'FALSE' } }
        $r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $p2EmployeeId; Data = $p2Data } -Config $exo
        Write-Check 'P2 create DryRun: would create mailbox, writes nothing' ($r.Success -and $r.Actions -match 'CreateAccountExo' -and $r.GraphWrites.Count -eq 0 -and $r.ExoCalls.Count -eq 0) "actions [$($r.Actions)]" $r; Write-Detail $r
        # A failed first try is retried as HelloID does: the givenName fallback then finds the account New-Mailbox created
        $r = Invoke-CreateWithRetry { Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p2EmployeeId; Data = $p2Data } -Config $exo }
        $p2Id = "$($r.AccountReference)"
        $ok = $r.Success -and $p2Id -match '^[0-9a-f-]{36}$' -and (Wait-Until { $null -ne (Get-Mailbox-OrNull $p2Id) -and (Get-UserOrNull $p2Id).employeeId -eq $p2EmployeeId } 180)
        $newMailboxCalls = @($script:exoCalls | Where-Object { $_ -like "New-Mailbox $p2Upn" }).Count
        Write-Check 'P2 create: mailbox and account created, correlation value set' ($ok -and $newMailboxCalls -eq 1) "reference [$p2Id], attempts $($r.Attempts), New-Mailbox calls $newMailboxCalls, actions [$($r.Actions)]" $r; Write-Detail $r
        if (-not $ok) { throw 'P2 was not created, the rest of P2 is skipped' }
        $ok = Wait-Until { $m = Get-Mailbox-OrNull $p2Id; $m.CustomAttribute10 -eq 'lifecycle' -and -not $m.HiddenFromAddressListsEnabled }
        $m = Get-Mailbox-OrNull $p2Id
        Write-Check 'P2 create: mailbox properties set' $ok "CA10 [$($m.CustomAttribute10)], hidden $($m.HiddenFromAddressListsEnabled)"
        $u = Get-UserOrNull $p2Id 'id,surname'
        Write-Check 'P2 create: non-ASCII characters kept (e acute)' ($u.surname -ceq $p2Data.surname) "surname [$($u.surname)]"
        # A mailbox account is found by a Graph filter only after replication (seconds to a minute): wait for it
        [void](Wait-Until { @((Invoke-Graph "/users?`$filter=userPrincipalName eq '$p2Upn'&`$select=id").value).Count -ge 1 } 120)
        $sameUpn = @((Invoke-Graph "/users?`$filter=userPrincipalName eq '$p2Upn'&`$select=id").value).Count
        Write-Check 'P2 create: exactly one account' ($sameUpn -eq 1) "$sameUpn account(s) with $p2Upn"

        $alias = "smtp:hlc2.alias.$stamp@$domain"
        $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p2Id; Data = @{ jobTitle = 'Tester 2'; exchangeOnline = @{ CustomAttribute10 = 'lifecycle 2'; EmailAddresses = @("SMTP:$p2Upn", $alias) } } } -Config $exo
        $ok = Wait-Until { $m = Get-Mailbox-OrNull $p2Id; $m.CustomAttribute10 -eq 'lifecycle 2' -and @($m.EmailAddresses) -contains $alias }
        Write-Check 'P2 update: mailbox property and alias, UpdateAccountExo once' ($r.Success -and $ok -and $r.ExoCalls.Count -eq 1) "actions [$($r.Actions)]" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'disable.ps1' @{ Operation = 'disable'; Account = $p2Id; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } } } -Config $exo
        $ok = Wait-Until { -not (Get-UserOrNull $p2Id).accountEnabled -and (Get-Mailbox-OrNull $p2Id).HiddenFromAddressListsEnabled }
        Write-Check 'P2 disable: disabled and hidden' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
        # Pause after a disable: a disable and enable within seconds can race with the sync between Entra ID and Exchange Online (seen: accountEnabled stayed false)
        Start-Sleep -Seconds 60
        $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $p2Id; Data = @{ accountEnabled = $true; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'FALSE' } } } -Config $exo
        $ok = Wait-Until { (Get-UserOrNull $p2Id).accountEnabled -and -not (Get-Mailbox-OrNull $p2Id).HiddenFromAddressListsEnabled } 240
        Write-Check 'P2 enable: enabled and visible' ($r.Success -and $ok) "state: enabled $((Get-UserOrNull $p2Id).accountEnabled), hidden $((Get-Mailbox-OrNull $p2Id).HiddenFromAddressListsEnabled) | $($r.Audit)" $r; Write-Detail $r
        # Pause between two changes of accountEnabled: a change within seconds of the previous one was seen to be lost (Entra ID)
        Start-Sleep -Seconds 60
        $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $p2Id; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } } } -Config $exo
        $ok = Wait-Until { $u = Get-UserOrNull $p2Id; $u -and -not $u.accountEnabled -and (Get-Mailbox-OrNull $p2Id).HiddenFromAddressListsEnabled }
        Write-Check 'P2 delete (deleteAccount false): disabled and hidden, not deleted' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
        $exo.deleteAccount = $true
        $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $p2Id; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } } } -Config $exo
        $ok = Wait-Until { $null -eq (Get-UserOrNull $p2Id) }
        Write-Check 'P2 delete (deleteAccount true): account deleted' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
    } catch { Write-SectionError 'P2' $_ }
    #endregion

    #region P4. Account with a license: mailbox provisioned by Exchange Online
    try {
        Write-Log '--- P4. account with an Exchange license (mailbox created by the license, as with group-based licensing)' 'Cyan'
        $exoLic = @{ exchangeOnlineIntegration = $true; setManagerOnCreate = $false; updateManagerOnUpdate = $false; revokeSignInSessionsOnDisable = $false; deleteAccount = $true }
        $p4Upn = "hlc4.$stamp@$domain"
        $p4Data = @{ accountEnabled = $true; displayName = "HelloID LC $stamp P4"; givenName = 'HelloID'; surname = "LC $stamp P4"; mailNickname = "hlc4.$stamp"
            userPrincipalName = $p4Upn; employeeId = $p4EmployeeId; jobTitle = 'Tester'; usageLocation = 'NL'
            passwordProfile = @{ password = (New-TestPassword); forceChangePasswordNextSignIn = $true } }
        # The account is created without Exchange integration (as an account that exists before the mailbox)
        $r = Invoke-CreateWithRetry { Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p4EmployeeId; Data = $p4Data } -Config @{ exchangeOnlineIntegration = $false; setManagerOnCreate = $false } }
        $p4Id = "$($r.AccountReference)"
        if (-not ($r.Success -and $p4Id -match '^[0-9a-f-]{36}$')) { Write-Detail $r; throw "P4 could not be created: $(Get-FirstLine $r.Audit)" }
        $null = Wait-Findable "/users?`$filter=employeeId eq '$p4EmployeeId'&`$select=id"
        $p4DataExo = $p4Data.Clone(); $p4DataExo.exchangeOnline = @{ EmailAddresses = @("SMTP:$p4Upn"); CustomAttribute10 = 'license'; HiddenFromAddressListsEnabled = 'FALSE' }

        $r = Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p4EmployeeId; Data = $p4DataExo } -Config $exoLic
        Write-Check 'P4 create with Exchange, account without mailbox: clear error (assign a license)' (-not $r.Success -and $r.Audit -match 'no mailbox is associated' -and @($script:exoCalls | Where-Object { $_ -like "New-Mailbox $p4Upn" }).Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p4Id; Data = @{ jobTitle = 'Tester 2'; exchangeOnline = @{ CustomAttribute10 = 'license' } } } -Config $exoLic
        $ok = Wait-Until { (Get-UserOrNull $p4Id).jobTitle -eq 'Tester 2' }
        Write-Check 'P4 update without mailbox: Entra updated, Exchange skipped with a warning' ($r.Success -and $ok -and $r.Audit -match 'Updating Exchange Online skipped' -and $r.ExoCalls.Count -eq 0) "$($r.Audit)" $r; Write-Detail $r

        # Assign a license with Exchange Online (as group-based licensing does) and wait for the mailbox
        $sku = $null
        try {
            $sku = @((Invoke-Graph '/subscribedSkus').value | Where-Object { $_.capabilityStatus -eq 'Enabled' -and ($_.prepaidUnits.enabled - $_.consumedUnits) -gt 0 -and (@($_.servicePlans.servicePlanName) -match '^EXCHANGE_S_').Count -gt 0 } | Sort-Object { $_.prepaidUnits.enabled - $_.consumedUnits } -Descending)[0]
        }
        catch { Write-Check 'P4 read the licenses of the tenant (subscribedSkus)' $false "$(Get-FirstLine $_.Exception.Message)" ([pscustomobject]@{ Audit = "$($_.Exception.Message)"; Errors = @() }) }
        if (-not $sku) { Write-Skip 'P4 mailbox actions' 'no free license with Exchange Online in the tenant' }
        else {
            Invoke-Graph "/users/$p4Id/assignLicense" 'POST' @{ addLicenses = @(@{ skuId = $sku.skuId; disabledPlans = @() }); removeLicenses = @() } | Out-Null
            Write-Log "License [$($sku.skuPartNumber)] assigned to P4, waiting for the mailbox (at most 30 minutes)"
            $waitStart = Get-Date
            $ok = Wait-Until { $null -ne (Get-Mailbox-OrNull $p4Id) } 1800 30
            Write-Check 'P4 mailbox created by the license' $ok "after $([math]::Round(((Get-Date) - $waitStart).TotalMinutes, 1)) minutes, license $($sku.skuPartNumber)"
            if ($ok) {
                $r = Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p4EmployeeId; Data = $p4DataExo } -Config $exoLic
                Write-Check 'P4 create with Exchange: correlates to the account with mailbox' ($r.Success -and $r.Correlated -and "$($r.AccountReference)" -eq $p4Id -and @($r.GraphWrites | Where-Object { $_ -match '^POST' }).Count -eq 0) "actions [$($r.Actions)]" $r; Write-Detail $r
                $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $p4Id; Data = @{ jobTitle = 'Tester 2'; exchangeOnline = @{ CustomAttribute10 = 'license 2' } } } -Config $exoLic
                $ok = Wait-Until { (Get-Mailbox-OrNull $p4Id).CustomAttribute10 -eq 'license 2' }
                Write-Check 'P4 update with mailbox: mailbox property set' ($r.Success -and $ok -and $r.ExoCalls.Count -eq 1) "actions [$($r.Actions)]" $r; Write-Detail $r
                $r = Invoke-ConnectorScript 'disable.ps1' @{ Operation = 'disable'; Account = $p4Id; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } } } -Config $exoLic
                $ok = Wait-Until { -not (Get-UserOrNull $p4Id).accountEnabled -and (Get-Mailbox-OrNull $p4Id).HiddenFromAddressListsEnabled }
                Write-Check 'P4 disable: disabled and hidden' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
                # Pause after a disable: a disable and enable within seconds can race with the sync between Entra ID and Exchange Online (seen: accountEnabled stayed false)
                Start-Sleep -Seconds 60
                $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $p4Id; Data = @{ accountEnabled = $true; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'FALSE' } } } -Config $exoLic
                $ok = Wait-Until { (Get-UserOrNull $p4Id).accountEnabled -and -not (Get-Mailbox-OrNull $p4Id).HiddenFromAddressListsEnabled } 240
                Write-Check 'P4 enable: enabled and visible' ($r.Success -and $ok) "state: enabled $((Get-UserOrNull $p4Id).accountEnabled), hidden $((Get-Mailbox-OrNull $p4Id).HiddenFromAddressListsEnabled) | $($r.Audit)" $r; Write-Detail $r
            }
        }
        $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $p4Id; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } } } -Config $exoLic
        $ok = Wait-Until { $null -eq (Get-UserOrNull $p4Id) }
        Write-Check 'P4 delete (deleteAccount true): account deleted, license released' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
    } catch { Write-SectionError 'P4' $_ }
    #endregion

    #region E. educationalGroups (teams named by the convention <prefix>_<code>_<school year>)
    try {
        Write-Log '--- E. educationalGroups: permissions, grant/revoke, imports, sub permissions, resources' 'Cyan'
        # Same calculation as Get-SchoolYear in the scripts (2 digits, no separator, new school year from August)
        $now = Get-Date; $yy = [int]$now.ToString('yy')
        $schoolYear = if ($now.Month -ge 8) { "$yy$($yy + 1)" } else { "$($yy - 1)$yy" }
        $eduConfig = @{ classTeamPrefix = 'Klas'; lessonTeamPrefix = 'Les'; subjectTeamPrefix = 'Vak'; ownerGuid = $managerId }
        $eduCode = "HLC$stamp"
        $eduTeamName = "Klas_$($eduCode)_$schoolYear"
        $eduUserId = "$(@($testInput.Users)[1].Id)".Trim()
        # A standard team with the name of a class team (the educationClass template needs an education tenant)
        Invoke-Graph '/teams' 'POST' @{ 'template@odata.bind' = "https://graph.microsoft.com/v1.0/teamsTemplates('standard')"; displayName = $eduTeamName; description = 'HelloID lifecycle test'
            members = @(@{ '@odata.type' = '#microsoft.graph.aadUserConversationMember'; roles = @('owner'); 'user@odata.bind' = "https://graph.microsoft.com/v1.0/users('$managerId')" }) } | Out-Null
        $ok = Wait-Until { $script:eduTeam = @((Invoke-Graph "/groups?`$filter=displayName eq '$eduTeamName'&`$select=id,displayName,resourceProvisioningOptions").value | Where-Object { $_.resourceProvisioningOptions -contains 'Team' })[0]; $null -ne $script:eduTeam } 300 10
        if (-not $ok) { throw "Test team [$eduTeamName] was not created within 5 minutes" }
        $eduTeamId = $script:eduTeam.id
        if ($eduTeamId -notin $script:createdGroupIds) { $script:createdGroupIds.Add($eduTeamId) }
        $null = Wait-Findable "/groups?`$filter=displayName eq '$eduTeamName'&`$select=id"
        Write-Log "Test team [$eduTeamName] created, account [$eduUserId]"
        function Test-IsOwner([string]$GroupId, [string]$UserId) { @((Get-GraphAll "/groups/$GroupId/owners?`$select=id") | ForEach-Object id) -contains $UserId }
        $eduPerm = @{ Id = $eduTeamId }

        foreach ($kind in 'members', 'owners') {
            $isIn = if ($kind -eq 'members') { { Test-IsGroupMember $eduTeamId $eduUserId } } else { { Test-IsOwner $eduTeamId $eduUserId } }
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\permissions.ps1" -Config $eduConfig
            Write-Check "edu $kind/permissions: test team listed" (@($r.Permissions | Where-Object { $_.Identification.Id -eq $eduTeamId }).Count -eq 1 -and $r.Errors.Count -eq 0) "$($r.Permissions.Count) teams of school year $schoolYear" $r; Write-Detail $r
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\grantPermission.ps1" @{ Account = $eduUserId; Permission = $eduPerm; PermissionDisplayName = $eduTeamName } -Config $eduConfig
            $ok = Wait-Until $isIn
            Write-Check "edu $kind/grant" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\grantPermission.ps1" @{ Account = $eduUserId; Permission = $eduPerm; PermissionDisplayName = $eduTeamName } -Config $eduConfig
            Write-Check "edu $kind/grant again: success" $r.Success "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
            $inImport = Wait-Until { $script:eduImp = Invoke-ConnectorScript "permissions\educationalGroups\$kind\import.ps1" -Config $eduConfig; @($script:eduImp.Output | Where-Object { $_.PermissionReference.Id -eq $eduTeamId -and @($_.AccountReferences) -contains $eduUserId -and @($_.AccountReferences) -notcontains $managerId }).Count -eq 1 } 120 15
            Write-Check "edu $kind/import: account in the import, ownerGuid left out" $inImport "$(@($script:eduImp.Output).Count) teams" $script:eduImp
            $inSubImport = Wait-Until { $script:eduSub = Invoke-ConnectorScript "permissions\educationalGroups\$kind\importSubPermissions.ps1" -Config $eduConfig; @($script:eduSub.Output | Where-Object { $_.SubPermissionReference.Id -eq $eduTeamId -and @($_.AccountReferences) -contains $eduUserId }).Count -eq 1 } 180 15
            Write-Check "edu $kind/importSubPermissions: account in the import" $inSubImport "$(@($script:eduSub.Output).Count) items" $script:eduSub
            Start-Sleep -Seconds 60
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\revokePermission.ps1" @{ Account = $eduUserId; Permission = $eduPerm; PermissionDisplayName = $eduTeamName } -Config $eduConfig
            $ok = Wait-Until { -not (& $isIn) }
            Write-Check "edu $kind/revoke" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r

            # Dynamic: the contract of the person points to the class (Department.ExternalId)
            $eduPerson = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'edu'; Contracts = @([pscustomobject]@{ ExternalId = "c$stamp"; Context = [pscustomobject]@{ InConditions = $true }; Department = [pscustomobject]@{ ExternalId = $eduCode; DisplayName = $eduCode } }) } }
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\subPermissions.ps1" @{ Operation = 'grant'; Account = $eduUserId; Permission = @{ Id = "EDU-Teams-$kind" }; CurrentPermissions = @() } $eduPerson -Config $eduConfig
            $ok = Wait-Until $isIn
            Write-Check "edu $kind/subPermissions grant: team of the class from the contract" ($r.Success -and $ok -and @($r.SubPermissions | Where-Object { $_.Reference.Id -eq $eduTeamId }).Count -eq 1) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
            Start-Sleep -Seconds 60
            $eduCurrent = @(@{ Reference = @{ Id = $eduTeamId }; DisplayName = $eduTeamName })
            $r = Invoke-ConnectorScript "permissions\educationalGroups\$kind\subPermissions.ps1" @{ Operation = 'revoke'; Account = $eduUserId; Permission = @{ Id = "EDU-Teams-$kind" }; CurrentPermissions = $eduCurrent } $eduPerson -Config $eduConfig
            $ok = Wait-Until { -not (& $isIn) }
            Write-Check "edu $kind/subPermissions revoke" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        }

        # Resources: need the educationClass template (education tenant only)
        foreach ($variant in 'withoutActivationButton', 'withActivationButton') {
            $resCode = "HLCR$($variant.Substring(0, 4))$stamp"
            $prefix = if ($variant -eq 'withoutActivationButton') { 'Les' } else { 'Vak' }
            $resName = "$($prefix)_$($resCode)_$schoolYear"
            $r = Invoke-ConnectorScript "resources\educationalGroups\$variant\resources.ps1" @{ Resources = @(@{ ExternalId = $resCode; DisplayName = $resCode }) } -Config $eduConfig
            Start-Sleep -Seconds 20
            @((Invoke-Graph "/groups?`$filter=displayName eq '$resName'&`$select=id").value) | ForEach-Object { if ($_.id -notin $script:createdGroupIds) { $script:createdGroupIds.Add($_.id) } }
            if (-not $r.Success -and "$($r.Audit) $($r.Errors -join ' ')" -match 'Education_ObjectType|educationClass|[Tt]emplate') {
                Write-Skip "resources/educationalGroups/$variant" "needs an education tenant (education properties or template not available)"
            }
            else {
                $ok = $r.Success -and (Wait-Until { @((Invoke-Graph "/groups?`$filter=displayName eq '$resName'&`$select=id,resourceProvisioningOptions").value | Where-Object { $_.resourceProvisioningOptions -contains 'Team' }).Count -eq 1 } 300 15)
                @((Invoke-Graph "/groups?`$filter=displayName eq '$resName'&`$select=id").value) | ForEach-Object { if ($_.id -notin $script:createdGroupIds) { $script:createdGroupIds.Add($_.id) } }
                Write-Check "resources/educationalGroups/${variant}: team [$resName] created, counted as 1" ($ok -and $r.Audit -match 'Created \[1\]') "$($r.Audit)" $r; Write-Detail $r
            }
        }
    } catch { Write-SectionError 'E' $_ }
    #endregion

    #region P3. correlateOnly
    try {
        Write-Log '--- P3. correlateOnly' 'Cyan'
        $p3Data = @{ accountEnabled = $true; displayName = "HelloID LC $stamp P3"; mailNickname = "hlc3.$stamp"; userPrincipalName = "hlc3.$stamp@$domain"; employeeId = $p3EmployeeId
            usageLocation = 'NL'; passwordProfile = @{ password = (New-TestPassword); forceChangePasswordNextSignIn = $true } }
        $r = Invoke-CreateWithRetry { Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $p3EmployeeId; Data = $p3Data } -Config @{ exchangeOnlineIntegration = $false; setManagerOnCreate = $false } }
        $p3Id = "$($r.AccountReference)"
        if (-not ($r.Success -and $p3Id -match '^[0-9a-f-]{36}$')) { Write-Detail $r; throw "P3 could not be created: $(Get-FirstLine $r.Audit)" }
        $null = Wait-Findable "/users?`$filter=employeeId eq '$p3EmployeeId'&`$select=id"
        $r = Invoke-ConnectorScript 'correlateOnly\create.ps1' @{ CorrelationValue = $p3EmployeeId; Data = @{ displayName = $null } }
        Write-Check 'correlateOnly/create: correlates' ($r.Success -and "$($r.AccountReference)" -eq $p3Id -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'correlateOnly\disable.ps1' @{ Operation = 'disable'; Account = $p3Id; Origin = 'enforcement' } -Config @{ revokeSignInSessionsOnDisable = $true }
        Start-Sleep -Seconds 5
        Write-Check 'correlateOnly/disable (enforcement): sessions revoked, not disabled' ($r.Success -and (Get-UserOrNull $p3Id).accountEnabled -and @($r.GraphWrites | Where-Object { $_ -match 'revokeSignInSessions' }).Count -eq 1) "$($r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'correlateOnly\disable.ps1' @{ Operation = 'disable'; Account = $p3Id; Origin = 'reconciliation' } -Config @{ revokeSignInSessionsOnDisable = $false }
        $ok = Wait-Until { -not (Get-UserOrNull $p3Id).accountEnabled }
        Write-Check 'correlateOnly/disable (reconciliation): disabled' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'correlateOnly\delete.ps1' @{ Operation = 'delete'; Account = $p3Id; Origin = 'enforcement' }
        Write-Check 'correlateOnly/delete (enforcement): skipped, account still there' ($r.Success -and $r.GraphWrites.Count -eq 0 -and $null -ne (Get-UserOrNull $p3Id)) "$($r.Audit)" $r; Write-Detail $r
        $r = Invoke-ConnectorScript 'correlateOnly\delete.ps1' @{ Operation = 'delete'; Account = $p3Id; Origin = 'reconciliation' }
        $ok = Wait-Until { $null -eq (Get-UserOrNull $p3Id) }
        Write-Check 'correlateOnly/delete (reconciliation): deleted' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
    } catch { Write-SectionError 'P3' $_ }
    #endregion

    #region G. guestInvite
    try {
        Write-Log '--- G. guestInvite' 'Cyan'
        # Microsoft refuses invitations to reserved domains such as example.com ("Guest invitations not allowed for your
        # company") and addresses with + ("The Primary SMTP Address is an invalid value"), so the real address from
        # testinput.json is used. No invitation e-mail is sent (sendInvitationMessage = false).
        if ([string]::IsNullOrWhiteSpace($testInput.GuestInviteAddress)) { throw 'GuestInviteAddress is missing in testinput.json' }
        $guestAddress = "$($testInput.GuestInviteAddress)".Trim()
        $gData = @{ invitedUserEmailAddress = $guestAddress; invitedUserDisplayName = "HelloID LC $stamp Guest"; inviteRedirectUrl = 'https://myapps.microsoft.com'
            sendInvitationMessage = $false; employeeId = $gEmployeeId; jobTitle = 'Guest tester' }
        $gPerson = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $gEmployeeId }; Manager = [pscustomobject]@{ ExternalId = $null } }
        # A guest with this address that already exists (e.g. invited by hand) is not touched by the test
        $existingGuest = @((Invoke-Graph "/users?`$filter=mail eq '$guestAddress' or otherMails/any(m:m eq '$guestAddress')&`$count=true&`$select=id,userPrincipalName").value)
        if ($existingGuest.Count -gt 0) { Write-Skip 'guestInvite/create (real), again and delete' "a guest with $guestAddress already exists ($($existingGuest[0].userPrincipalName)); delete it to test the invitation" }
        $r = Invoke-ConnectorScript 'guestInvite\create.ps1' @{ DryRun = $true; CorrelationValue = $gEmployeeId; Data = $gData } $gPerson -Config @{ setManagerOnCreate = $false }
        Write-Check 'guestInvite/create DryRun: writes nothing, no manager audit with setManagerOnCreate off' ($r.Success -and $r.GraphWrites.Count -eq 0 -and $r.Actions -match 'GuestInvite' -and $r.Audit -notmatch 'Set Manager on create is enabled') "actions [$($r.Actions)]" $r; Write-Detail $r
        if ($existingGuest.Count -eq 0) {
            $r = Invoke-CreateWithRetry { Invoke-ConnectorScript 'guestInvite\create.ps1' @{ CorrelationValue = $gEmployeeId; Data = $gData } $gPerson -Config @{ setManagerOnCreate = $false } }
            $gId = "$($r.AccountReference)"
            $ok = $r.Success -and $gId -match '^[0-9a-f-]{36}$' -and (Wait-Until { (Get-UserOrNull $gId 'id,employeeId,userType').employeeId -eq $gEmployeeId } 120)
            Write-Check 'guestInvite/create: guest invited, employeeId set' $ok "reference [$gId], attempts $($r.Attempts) | $($r.Audit)" $r; Write-Detail $r
            if ($ok) {
                $null = Wait-Findable "/users?`$filter=employeeId eq '$gEmployeeId'&`$select=id"
                $r = Invoke-ConnectorScript 'guestInvite\create.ps1' @{ CorrelationValue = $gEmployeeId; Data = $gData } $gPerson -Config @{ setManagerOnCreate = $false }
                Write-Check 'guestInvite/create again: correlates, no new invitation' ($r.Success -and "$($r.AccountReference)" -eq $gId -and @($r.GraphWrites | Where-Object { $_ -like '*invitations*' }).Count -eq 0) "actions [$($r.Actions)]" $r; Write-Detail $r
                $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $gId; Data = @{ accountEnabled = $false } } -Config @{ exchangeOnlineIntegration = $false; deleteAccount = $true }
                $ok = Wait-Until { $null -eq (Get-UserOrNull $gId) }
                Write-Check 'guest delete: deleted' ($r.Success -and $ok) "$($r.Audit)" $r; Write-Detail $r
            }
        }
    } catch { Write-SectionError 'G' $_ }
    #endregion
}
catch {
    Write-Log "FATAL: $(Get-FirstLine $_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    $script:verdicts.Add([pscustomobject]@{ Check = 'test run'; Result = 'FAIL'; Detail = "stopped: $(Get-FirstLine $_.Exception.Message)" })
}
finally {
    #region cleanup: everything this run created
    Write-Log '--- cleanup' 'Cyan'
    $cleanupErrors = [System.Collections.Generic.List[string]]::new()
    if ($teamName) {
        try { @((Invoke-Graph "/groups?`$filter=displayName eq '$teamName'&`$select=id").value) | ForEach-Object { if ($_.id -notin $script:createdGroupIds) { $script:createdGroupIds.Add($_.id) } } } catch { }
    }
    foreach ($id in @($script:createdUserIds | Select-Object -Unique)) {
        try { Invoke-Graph "/users/$id" 'DELETE' | Out-Null; Write-Log "Deleted leftover account $id" 'Yellow' } catch { if ((Get-StatusCode $_) -ne 404) { $cleanupErrors.Add("delete user ${id}: $(Get-FirstLine $_.Exception.Message)") } }
    }
    foreach ($id in @($script:createdGroupIds | Select-Object -Unique)) {
        try { Invoke-Graph "/groups/$id" 'DELETE' | Out-Null; Write-Log "Deleted group $id" } catch { if ((Get-StatusCode $_) -ne 404) { $cleanupErrors.Add("delete group ${id}: $(Get-FirstLine $_.Exception.Message)") } }
    }
    # Purge from the recycle bin (deleted users and Microsoft 365 groups stay there for 30 days otherwise)
    Start-Sleep -Seconds 10
    $purged = 0
    foreach ($id in @(@($script:createdUserIds) + @($script:createdGroupIds) | Select-Object -Unique)) {
        $done = $false; $lastError = 'not found in the recycle bin'
        for ($try = 1; $try -le 6 -and -not $done; $try++) {
            try { Invoke-Graph "/directory/deletedItems/$id" 'DELETE' | Out-Null; $done = $true }
            catch { $lastError = "$(Get-StatusCode $_) $(Get-FirstLine $_.Exception.Message)"; if ((Get-StatusCode $_) -eq 403) { break }; Start-Sleep -Seconds 10 }
        }
        if ($done) { $purged++ } else { $cleanupErrors.Add("purge ${id}: $lastError (stays in the recycle bin for 30 days)") }
    }
    $leftUsers = @((Invoke-Graph "/users?`$filter=startswith(userPrincipalName,'hlc')&`$select=id,userPrincipalName&`$top=999").value | Where-Object { $_.userPrincipalName -like "*$stamp*" })
    $leftGuests = @((Invoke-Graph "/users?`$filter=employeeId eq '$gEmployeeId'&`$count=true&`$select=id").value)
    $leftGroups = @((Invoke-Graph "/groups?`$filter=startswith(displayName,'department_HelloIDLC')&`$select=id,displayName").value | Where-Object { $_.displayName -like "*$stamp" })
    Write-Log "Created in this run: $(@($script:createdUserIds | Select-Object -Unique).Count) account(s), $(@($script:createdGroupIds | Select-Object -Unique).Count) group(s)/team(s); purged $purged"
    Write-Check 'cleanup: no test accounts or groups left' ($leftUsers.Count -eq 0 -and $leftGuests.Count -eq 0 -and $leftGroups.Count -eq 0) "left: $($leftUsers.Count) accounts, $($leftGuests.Count) guests, $($leftGroups.Count) groups"
    Write-Check 'cleanup: purged from the recycle bin' ($cleanupErrors.Count -eq 0) "$(if ($cleanupErrors.Count) { $cleanupErrors -join '; ' } else { 'all purged' })" ([pscustomobject]@{ Audit = ($cleanupErrors -join ' '); Errors = @() })
    #endregion
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
    Write-Summary
}
